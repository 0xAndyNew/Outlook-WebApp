use crate::models::{
    AttachmentData, AttachmentMeta, CalendarFields, MailFields, OutlookItemDetail, OutlookItemKind,
    ParsedDocument, PersonAddress,
};
use crate::parsers::{guess_mime_from_filename, msg, rewrite_cid_to_data_uri};
use anyhow::{Context, Result};
use chrono::{DateTime, TimeZone, Utc};
use mail_parser::{AddressList, HeaderValue, MessageParser};
use std::collections::HashMap;

const MAX_NESTED_DEPTH: usize = 4;

fn extract_addresses(addr: Option<AddressList<'_>>) -> Vec<PersonAddress> {
    let mut out = Vec::new();
    let Some(a) = addr else {
        return out;
    };
    for item in a.mailboxes() {
        out.push(PersonAddress {
            name: item.name().unwrap_or_default().to_string(),
            email: item.address().unwrap_or_default().to_string(),
        });
    }
    out
}

fn format_headers_raw(bytes: &[u8]) -> String {
    // Extract raw RFC 5322 header section before the first blank line
    let split = bytes
        .windows(4)
        .position(|w| w == b"\r\n\r\n")
        .or_else(|| bytes.windows(2).position(|w| w == b"\n\n"));
    match split {
        Some(pos) => String::from_utf8_lossy(&bytes[..pos]).into_owned(),
        None => {
            let limit = bytes.len().min(8192);
            String::from_utf8_lossy(&bytes[..limit]).into_owned()
        }
    }
}

fn parse_ics_calendar_hint(ics_text: &str) -> Option<CalendarFields> {
    if !ics_text.contains("BEGIN:VEVENT") {
        return None;
    }
    let mut cal = CalendarFields::default();
    for line in ics_text.lines() {
        let l = line.trim();
        if let Some(v) = l.strip_prefix("LOCATION:") {
            cal.location = v.replace("\\,", ",").replace("\\n", "\n");
        } else if l.starts_with("DTSTART")
            && let Some((_, val)) = l.split_once(':')
        {
            cal.start_time = Some(val.to_string());
        } else if l.starts_with("DTEND")
            && let Some((_, val)) = l.split_once(':')
        {
            cal.end_time = Some(val.to_string());
        } else if l.starts_with("RRULE:") {
            cal.recurrence_summary = l.trim_start_matches("RRULE:").to_string();
        } else if l.starts_with("ORGANIZER")
            && let Some((_, val)) = l.split_once(':')
        {
            cal.organizer.email = val.trim_start_matches("mailto:").to_string();
        }
    }
    Some(cal)
}

pub fn parse_eml_bytes(bytes: &[u8], depth: usize) -> Result<ParsedDocument> {
    let message = MessageParser::default()
        .parse(bytes)
        .context("Không thể phân tích cấu trúc MIME của file .eml")?;

    let from_list = extract_addresses(message.from());
    let from = from_list.into_iter().next().unwrap_or_default();
    let to = extract_addresses(message.to());
    let cc = extract_addresses(message.cc());
    let bcc = extract_addresses(message.bcc());
    let reply_to = extract_addresses(message.reply_to())
        .into_iter()
        .map(|p| p.display())
        .collect::<Vec<_>>()
        .join(", ");

    let delivered_at = message.date().and_then(|d| {
        let ts = d.to_timestamp();
        let dt: DateTime<Utc> = Utc.timestamp_opt(ts, 0).single()?;
        Some(dt.to_rfc3339())
    });

    let message_id = message.message_id().unwrap_or_default().to_string();
    let subject = message.subject().unwrap_or("(Không có tiêu đề)").to_string();

    let importance = match message.headers().get("Importance").map(|h| h.value()) {
        Some(HeaderValue::Text(t)) if t.trim().eq_ignore_ascii_case("high") => 2,
        Some(HeaderValue::Text(t)) if t.trim().eq_ignore_ascii_case("low") => 0,
        _ => 1,
    };

    let mut attachments_map: HashMap<String, AttachmentData> = HashMap::new();
    let mut attachments_meta: Vec<AttachmentMeta> = Vec::new();
    let mut calendar_hint: Option<CalendarFields> = None;

    for (idx, part) in message.attachments().enumerate() {
        let att_id = format!("att_{idx}");
        let raw_bytes = part.decoded().into_owned();
        let mime_type = part
            .content_type()
            .map(|ct| match ct.subtype() {
                Some(sub) => format!("{}/{}", ct.ctype(), sub),
                None => ct.ctype().to_string(),
            })
            .unwrap_or_default();

        let filename = part
            .attachment_name()
            .map(|s| s.to_string())
            .unwrap_or_else(|| {
                if mime_type.eq_ignore_ascii_case("message/rfc822") {
                    format!("embedded_email_{}.eml", idx + 1)
                } else if mime_type.eq_ignore_ascii_case("text/calendar") {
                    "invite.ics".to_string()
                } else {
                    format!("attachment_{}", idx + 1)
                }
            });

        let mime_final = if mime_type.is_empty() {
            guess_mime_from_filename(&filename).to_string()
        } else {
            mime_type
        };

        let content_id = part.content_id().map(|s| {
            s.trim()
                .trim_start_matches('<')
                .trim_end_matches('>')
                .to_string()
        });
        let is_inline = content_id.is_some()
            || part
                .content_disposition()
                .map(|d| d.ctype().eq_ignore_ascii_case("inline"))
                .unwrap_or(false);

        if mime_final.eq_ignore_ascii_case("text/calendar")
            && calendar_hint.is_none()
            && let Ok(ics) = std::str::from_utf8(&raw_bytes)
        {
            calendar_hint = parse_ics_calendar_hint(ics);
        }

        // Recursively parse nested .eml or .msg attachments
        let mut embedded_doc = None;
        let mut is_embedded_message = false;
        if depth < MAX_NESTED_DEPTH {
            if mime_final.eq_ignore_ascii_case("message/rfc822")
                || filename.to_ascii_lowercase().ends_with(".eml")
            {
                if let Ok(doc) = parse_eml_bytes(&raw_bytes, depth + 1) {
                    is_embedded_message = true;
                    embedded_doc = Some(Box::new(doc));
                }
            } else if filename.to_ascii_lowercase().ends_with(".msg")
                && let Ok(doc) = msg::parse_msg_bytes(&raw_bytes, depth + 1)
            {
                is_embedded_message = true;
                embedded_doc = Some(Box::new(doc));
            }
        }

        let meta = AttachmentMeta {
            id: att_id.clone(),
            filename,
            mime_type: mime_final,
            size: raw_bytes.len(),
            content_id,
            is_inline,
            is_embedded_message,
        };
        attachments_meta.push(meta.clone());
        attachments_map.insert(
            att_id,
            AttachmentData {
                meta,
                bytes: raw_bytes,
                embedded_doc,
            },
        );
    }

    let body_html = message
        .body_html(0)
        .map(|h| rewrite_cid_to_data_uri(h.as_ref(), &attachments_map));
    let body_text = message.body_text(0).map(|t| t.into_owned());

    let detail = OutlookItemDetail {
        id: uuid::Uuid::new_v4().to_string(),
        source_format: "EML".to_string(),
        kind: if calendar_hint.is_some() {
            OutlookItemKind::Calendar
        } else {
            OutlookItemKind::Mail
        },
        message_class: if calendar_hint.is_some() {
            "IPM.Schedule.Meeting.Request".to_string()
        } else {
            "IPM.Note".to_string()
        },
        subject,
        body_html,
        body_text,
        headers_raw: format_headers_raw(bytes),
        created_at: delivered_at.clone(),
        modified_at: delivered_at.clone(),
        attachments: attachments_meta,
        mail: Some(MailFields {
            from,
            to,
            cc,
            bcc,
            reply_to,
            delivered_at: delivered_at.clone(),
            submitted_at: delivered_at,
            message_id,
            importance,
            is_read: true,
        }),
        calendar: calendar_hint,
        contact: None,
        task_note: None,
    };

    Ok(ParsedDocument {
        detail,
        attachments: attachments_map,
    })
}
