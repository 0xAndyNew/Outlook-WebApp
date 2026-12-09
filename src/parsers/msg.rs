use crate::models::{
    AttachmentData, AttachmentMeta, CalendarFields, ContactFields, LabeledValue, MailFields,
    OutlookItemDetail, OutlookItemKind, ParsedDocument, PersonAddress, TaskNoteFields,
};
use crate::parsers::mapi_props::{
    busy_status_label, decode_utf16le, decompress_and_extract_rtf, sticky_note_color_label,
    task_status_label,
};
use crate::parsers::{eml, guess_mime_from_filename, rewrite_cid_to_data_uri};
use anyhow::{Context, Result};
use std::collections::HashMap;
use std::io::{Cursor, Read};

const MAX_NESTED_DEPTH: usize = 4;

fn read_cfb_string_prop<R: Read + std::io::Seek>(
    comp: &mut cfb::CompoundFile<R>,
    tag_hex_upper: &str,
) -> Option<String> {
    // Try Unicode (001F) first, then ANSI (001E)
    let path_uni = format!("/__substg1.0_{tag_hex_upper}001F");
    if let Ok(mut stream) = comp.open_stream(&path_uni) {
        let mut buf = Vec::new();
        if stream.read_to_end(&mut buf).is_ok() {
            let s = decode_utf16le(&buf);
            if !s.is_empty() {
                return Some(s);
            }
        }
    }
    let path_ansi = format!("/__substg1.0_{tag_hex_upper}001E");
    if let Ok(mut stream) = comp.open_stream(&path_ansi) {
        let mut buf = Vec::new();
        if stream.read_to_end(&mut buf).is_ok() {
            let s = String::from_utf8_lossy(&buf)
                .trim_end_matches('\0')
                .to_string();
            if !s.is_empty() {
                return Some(s);
            }
        }
    }
    None
}

fn read_cfb_binary_prop<R: Read + std::io::Seek>(
    comp: &mut cfb::CompoundFile<R>,
    tag_hex_upper: &str,
) -> Option<Vec<u8>> {
    let path_bin = format!("/__substg1.0_{tag_hex_upper}0102");
    if let Ok(mut stream) = comp.open_stream(&path_bin) {
        let mut buf = Vec::new();
        if stream.read_to_end(&mut buf).is_ok() && !buf.is_empty() {
            return Some(buf);
        }
    }
    None
}

fn extract_contact_fields_from_msg(
    bytes: &[u8],
    named: &HashMap<String, String>,
) -> ContactFields {
    let mut contact = ContactFields::default();
    if let Ok(mut comp) = cfb::CompoundFile::open(Cursor::new(bytes)) {
        contact.full_name = read_cfb_string_prop(&mut comp, "3001").unwrap_or_default();
        contact.given_name = read_cfb_string_prop(&mut comp, "3A06").unwrap_or_default();
        contact.surname = read_cfb_string_prop(&mut comp, "3A11").unwrap_or_default();
        contact.company = read_cfb_string_prop(&mut comp, "3A16").unwrap_or_default();
        contact.job_title = read_cfb_string_prop(&mut comp, "3A17").unwrap_or_default();
        contact.department = read_cfb_string_prop(&mut comp, "3A18").unwrap_or_default();
        contact.webpage = read_cfb_string_prop(&mut comp, "3A2B").unwrap_or_default();

        let phone_tags = [
            ("Business", "3A08"),
            ("Mobile", "3A1C"),
            ("Home", "3A09"),
            ("Primary", "3A1A"),
            ("Fax", "3A24"),
        ];
        for (label, tag) in phone_tags {
            if let Some(val) = read_cfb_string_prop(&mut comp, tag) {
                contact.phones.push(LabeledValue {
                    label: label.to_string(),
                    value: val,
                });
            }
        }

        let street = read_cfb_string_prop(&mut comp, "3A29").unwrap_or_default();
        let city = read_cfb_string_prop(&mut comp, "3A27").unwrap_or_default();
        let state = read_cfb_string_prop(&mut comp, "3A28").unwrap_or_default();
        let country = read_cfb_string_prop(&mut comp, "3A26").unwrap_or_default();
        contact.business_address = [street, city, state, country]
            .into_iter()
            .filter(|s| !s.is_empty())
            .collect::<Vec<_>>()
            .join(", ");
    }

    // Named email fields from msg_parser named_properties
    for (k, v) in named {
        let kl = k.to_ascii_lowercase();
        if v.contains('@') && (kl.contains("email") || kl.contains("8083") || kl.contains("8093")) {
            contact.emails.push(LabeledValue {
                label: k.clone(),
                value: v.clone(),
            });
        }
    }
    contact
}

fn extract_calendar_fields_from_msg(
    outlook: &msg_parser::Outlook,
) -> CalendarFields {
    let mut cal = CalendarFields {
        organizer: PersonAddress {
            name: outlook.sender.name.clone(),
            email: outlook.sender.email.clone(),
        },
        required_attendees: outlook
            .to
            .iter()
            .map(|p| PersonAddress {
                name: p.name.clone(),
                email: p.email.clone(),
            })
            .collect(),
        optional_attendees: outlook
            .cc
            .iter()
            .map(|p| PersonAddress {
                name: p.name.clone(),
                email: p.email.clone(),
            })
            .collect(),
        ..Default::default()
    };

    for (k, v) in &outlook.named_properties {
        let kl = k.to_ascii_lowercase();
        if kl.contains("location") && cal.location.is_empty() {
            cal.location = v.clone();
        } else if (kl.contains("appointmentstart") || kl.contains("commonstart"))
            && cal.start_time.is_none()
        {
            cal.start_time = Some(v.clone());
        } else if (kl.contains("appointmentend") || kl.contains("commonend"))
            && cal.end_time.is_none()
        {
            cal.end_time = Some(v.clone());
        } else if kl.contains("subtyping") || kl.contains("allday") {
            cal.is_all_day = v.eq_ignore_ascii_case("true") || v == "1";
        } else if kl.contains("recurrencepattern") {
            cal.recurrence_summary = v.clone();
        } else if kl.contains("busystatus")
            && let Ok(code) = v.parse::<i32>()
        {
            cal.busy_status = busy_status_label(code).to_string();
        }
    }
    cal
}

fn extract_task_note_fields_from_msg(
    outlook: &msg_parser::Outlook,
) -> TaskNoteFields {
    let mut tn = TaskNoteFields::default();
    for (k, v) in &outlook.named_properties {
        let kl = k.to_ascii_lowercase();
        if kl.contains("taskstatus")
            && let Ok(code) = v.parse::<i32>()
        {
            tn.status_label = task_status_label(code).to_string();
        } else if kl.contains("percentcomplete")
            && let Ok(pct) = v.parse::<f64>()
        {
            tn.percent_complete = Some(pct * 100.0);
        } else if kl.contains("taskduedate") || kl.contains("commonend") {
            tn.due_date = Some(v.clone());
        } else if kl.contains("taskstartdate") || kl.contains("commonstart") {
            tn.start_date = Some(v.clone());
        } else if kl.contains("taskcomplete") {
            tn.is_complete = v.eq_ignore_ascii_case("true") || v == "1";
        } else if kl.contains("notecolor")
            && let Ok(code) = v.parse::<i32>()
        {
            tn.note_color = sticky_note_color_label(code).to_string();
        }
    }
    tn
}

pub fn parse_msg_bytes(bytes: &[u8], depth: usize) -> Result<ParsedDocument> {
    let outlook = match msg_parser::Outlook::from_slice(bytes) {
        Ok(o) => o,
        Err(primary_err) => {
            // Fallback for CFB v4 or non-standard OLE2 .msg containers using the `cfb` crate
            return parse_msg_via_cfb_fallback(bytes, depth).with_context(|| {
                format!("Không thể phân tích file .msg (msg_parser: {primary_err})")
            });
        }
    };

    let mut attachments_map: HashMap<String, AttachmentData> = HashMap::new();
    let mut attachments_meta: Vec<AttachmentMeta> = Vec::new();

    for (idx, att) in outlook.attachments.iter().enumerate() {
        let att_id = format!("att_{idx}");
        let filename = if !att.long_file_name.is_empty() {
            att.long_file_name.clone()
        } else if !att.file_name.is_empty() {
            att.file_name.clone()
        } else if !att.display_name.is_empty() {
            att.display_name.clone()
        } else if att.is_embedded_message() {
            format!("embedded_message_{}.msg", idx + 1)
        } else {
            format!("attachment_{}{}", idx + 1, att.extension)
        };

        let mime_type = if !att.mime_tag.is_empty() {
            att.mime_tag.clone()
        } else {
            guess_mime_from_filename(&filename).to_string()
        };

        let content_id = if att.content_id.trim().is_empty() {
            None
        } else {
            Some(
                att.content_id
                    .trim()
                    .trim_start_matches('<')
                    .trim_end_matches('>')
                    .to_string(),
            )
        };
        let is_inline = content_id.is_some();

        let mut embedded_doc = None;
        let mut is_embedded_message = att.is_embedded_message();
        if depth < MAX_NESTED_DEPTH {
            if att.is_embedded_message() {
                if let Some(Ok(nested_msg)) = att.as_message() {
                    if let Ok(doc) = parsed_doc_from_outlook(&nested_msg, &att.payload_bytes, depth + 1) {
                        embedded_doc = Some(Box::new(doc));
                    }
                } else if !att.payload_bytes.is_empty()
                    && let Ok(doc) = parse_msg_bytes(&att.payload_bytes, depth + 1)
                {
                    embedded_doc = Some(Box::new(doc));
                }
            } else if filename.to_ascii_lowercase().ends_with(".eml")
                && !att.payload_bytes.is_empty()
                && let Ok(doc) = eml::parse_eml_bytes(&att.payload_bytes, depth + 1)
            {
                is_embedded_message = true;
                embedded_doc = Some(Box::new(doc));
            }
        }

        let meta = AttachmentMeta {
            id: att_id.clone(),
            filename,
            mime_type,
            size: att.payload_bytes.len(),
            content_id,
            is_inline,
            is_embedded_message,
        };
        attachments_meta.push(meta.clone());
        attachments_map.insert(
            att_id,
            AttachmentData {
                meta,
                bytes: att.payload_bytes.clone(),
                embedded_doc,
            },
        );
    }

    build_doc_with_attachments(&outlook, bytes, attachments_meta, attachments_map)
}

fn parsed_doc_from_outlook(
    outlook: &msg_parser::Outlook,
    raw_bytes: &[u8],
    depth: usize,
) -> Result<ParsedDocument> {
    let mut attachments_map: HashMap<String, AttachmentData> = HashMap::new();
    let mut attachments_meta: Vec<AttachmentMeta> = Vec::new();
    for (idx, att) in outlook.attachments.iter().enumerate() {
        let att_id = format!("att_{idx}");
        let filename = if !att.long_file_name.is_empty() {
            att.long_file_name.clone()
        } else if !att.file_name.is_empty() {
            att.file_name.clone()
        } else if !att.display_name.is_empty() {
            att.display_name.clone()
        } else {
            format!("attachment_{}", idx + 1)
        };
        let mime_type = if !att.mime_tag.is_empty() {
            att.mime_tag.clone()
        } else {
            guess_mime_from_filename(&filename).to_string()
        };
        let content_id = if att.content_id.trim().is_empty() {
            None
        } else {
            Some(
                att.content_id
                    .trim()
                    .trim_start_matches('<')
                    .trim_end_matches('>')
                    .to_string(),
            )
        };
        let embedded_doc = if depth < MAX_NESTED_DEPTH && att.is_embedded_message() {
            att.as_message()
                .and_then(|r| r.ok())
                .and_then(|nested| parsed_doc_from_outlook(&nested, &att.payload_bytes, depth + 1).ok())
                .map(Box::new)
        } else {
            None
        };
        let meta = AttachmentMeta {
            id: att_id.clone(),
            filename,
            mime_type,
            size: att.payload_bytes.len(),
            content_id: content_id.clone(),
            is_inline: content_id.is_some(),
            is_embedded_message: att.is_embedded_message(),
        };
        attachments_meta.push(meta.clone());
        attachments_map.insert(
            att_id,
            AttachmentData {
                meta,
                bytes: att.payload_bytes.clone(),
                embedded_doc,
            },
        );
    }
    build_doc_with_attachments(outlook, raw_bytes, attachments_meta, attachments_map)
}

fn build_doc_with_attachments(
    outlook: &msg_parser::Outlook,
    raw_bytes: &[u8],
    attachments_meta: Vec<AttachmentMeta>,
    attachments_map: HashMap<String, AttachmentData>,
) -> Result<ParsedDocument> {
    let mut body_html = if !outlook.html.trim().is_empty() {
        Some(outlook.html.clone())
    } else {
        None
    };
    let mut body_text = if !outlook.body.trim().is_empty() {
        Some(outlook.body.clone())
    } else {
        None
    };

    // Prefer our clean [MS-OXRTFCP] HTML-from-RTF extractor first; fall back to msg_parser::html_from_rtf()
    if body_html.is_none()
        && let Ok(mut comp) = cfb::CompoundFile::open(Cursor::new(raw_bytes))
        && let Some(rtf_comp) = read_cfb_binary_prop(&mut comp, "1009")
    {
        let (h, t) = decompress_and_extract_rtf(&rtf_comp);
        if body_html.is_none() {
            body_html = h;
        }
        if body_text.is_none() {
            body_text = t;
        }
    }
    if body_html.is_none() {
        body_html = outlook.html_from_rtf().filter(|s| !s.trim().is_empty());
    }

    let body_html = body_html.map(|h| rewrite_cid_to_data_uri(&h, &attachments_map));

    let msg_class = if outlook.message_class.is_empty() {
        "IPM.Note".to_string()
    } else {
        outlook.message_class.clone()
    };
    let kind = OutlookItemKind::from_message_class(&msg_class);

    let to_opt = |s: &str| {
        if s.trim().is_empty() {
            None
        } else {
            Some(s.to_string())
        }
    };

    let calendar = if kind == OutlookItemKind::Calendar {
        Some(extract_calendar_fields_from_msg(outlook))
    } else {
        None
    };
    let contact = if kind == OutlookItemKind::Contact {
        Some(extract_contact_fields_from_msg(raw_bytes, &outlook.named_properties))
    } else {
        None
    };
    let task_note = if matches!(kind, OutlookItemKind::Task | OutlookItemKind::Note) {
        Some(extract_task_note_fields_from_msg(outlook))
    } else {
        None
    };

    let mail = Some(MailFields {
        from: PersonAddress {
            name: outlook.sender.name.clone(),
            email: outlook.sender.email.clone(),
        },
        to: outlook
            .to
            .iter()
            .map(|p| PersonAddress {
                name: p.name.clone(),
                email: p.email.clone(),
            })
            .collect(),
        cc: outlook
            .cc
            .iter()
            .map(|p| PersonAddress {
                name: p.name.clone(),
                email: p.email.clone(),
            })
            .collect(),
        bcc: outlook
            .bcc
            .iter()
            .map(|p| PersonAddress {
                name: p.name.clone(),
                email: p.email.clone(),
            })
            .collect(),
        reply_to: outlook.headers.reply_to.clone(),
        delivered_at: to_opt(&outlook.message_delivery_time),
        submitted_at: to_opt(&outlook.client_submit_time),
        message_id: outlook.headers.message_id.clone(),
        importance: outlook.importance,
        is_read: true,
    });

    let subject = if outlook.subject.trim().is_empty() {
        if let Some(c) = &contact
            && !c.full_name.is_empty()
        {
            c.full_name.clone()
        } else {
            "(Không có tiêu đề)".to_string()
        }
    } else {
        outlook.subject.clone()
    };

    let detail = OutlookItemDetail {
        id: uuid::Uuid::new_v4().to_string(),
        source_format: "MSG".to_string(),
        kind,
        message_class: msg_class,
        subject,
        body_html,
        body_text,
        headers_raw: outlook.headers.raw.clone(),
        created_at: to_opt(&outlook.creation_time),
        modified_at: to_opt(&outlook.last_modification_time),
        attachments: attachments_meta,
        mail,
        calendar,
        contact,
        task_note,
    };

    Ok(ParsedDocument {
        detail,
        attachments: attachments_map,
    })
}

pub fn parse_msg_path(path: &std::path::Path) -> Result<ParsedDocument> {
    let bytes = std::fs::read(path)
        .with_context(|| format!("Không thể đọc file .msg: {}", path.display()))?;
    parse_msg_bytes(&bytes, 0)
}

/// Resilient fallback `.msg` parser backed directly by the `cfb` crate (supports both OLE2 CFB v3 and v4).
fn parse_msg_via_cfb_fallback(bytes: &[u8], depth: usize) -> Result<ParsedDocument> {
    let mut comp = cfb::CompoundFile::open(Cursor::new(bytes))
        .context("Không thể mở container OLE2 CFB")?;

    let read_str_in = |c: &mut cfb::CompoundFile<Cursor<&[u8]>>, prefix: &str, tag: &str| -> Option<String> {
        let p_uni = format!("{prefix}/__substg1.0_{tag}001F");
        if let Ok(mut s) = c.open_stream(&p_uni) {
            let mut b = Vec::new();
            if s.read_to_end(&mut b).is_ok() {
                let text = decode_utf16le(&b);
                if !text.is_empty() {
                    return Some(text);
                }
            }
        }
        let p_ansi = format!("{prefix}/__substg1.0_{tag}001E");
        if let Ok(mut s) = c.open_stream(&p_ansi) {
            let mut b = Vec::new();
            if s.read_to_end(&mut b).is_ok() {
                let text = String::from_utf8_lossy(&b).trim_end_matches('\0').to_string();
                if !text.is_empty() {
                    return Some(text);
                }
            }
        }
        None
    };

    let read_bin_in = |c: &mut cfb::CompoundFile<Cursor<&[u8]>>, prefix: &str, tag: &str| -> Option<Vec<u8>> {
        let p = format!("{prefix}/__substg1.0_{tag}0102");
        if let Ok(mut s) = c.open_stream(&p) {
            let mut b = Vec::new();
            if s.read_to_end(&mut b).is_ok() && !b.is_empty() {
                return Some(b);
            }
        }
        None
    };

    let msg_class = read_str_in(&mut comp, "", "001A").unwrap_or_else(|| "IPM.Note".to_string());
    let kind = OutlookItemKind::from_message_class(&msg_class);
    let subject = read_str_in(&mut comp, "", "0037").unwrap_or_else(|| "(Không có tiêu đề)".to_string());
    let sender_name = read_str_in(&mut comp, "", "0C1A").unwrap_or_default();
    let sender_email = read_str_in(&mut comp, "", "5D01")
        .or_else(|| read_str_in(&mut comp, "", "0C1F"))
        .or_else(|| read_str_in(&mut comp, "", "0065"))
        .unwrap_or_default();
    let headers_raw = read_str_in(&mut comp, "", "007D").unwrap_or_default();

    let mut body_text = read_str_in(&mut comp, "", "1000");
    let mut body_html = read_str_in(&mut comp, "", "1013").or_else(|| {
        read_bin_in(&mut comp, "", "1013").map(|b| String::from_utf8_lossy(&b).into_owned())
    });

    if body_html.is_none()
        && let Some(rtf_comp) = read_bin_in(&mut comp, "", "1009")
    {
        let (h, t) = decompress_and_extract_rtf(&rtf_comp);
        if body_html.is_none() {
            body_html = h;
        }
        if body_text.is_none() {
            body_text = t;
        }
    }

    // Enumerate recipient & attachment storages
    let entries: Vec<String> = comp
        .read_root_storage()
        .map(|e| e.name().to_string())
        .collect();

    let mut to = Vec::new();
    for name in entries.iter().filter(|n| n.starts_with("__recip_version1.0_")) {
        let prefix = format!("/{name}");
        let r_name = read_str_in(&mut comp, &prefix, "3001").unwrap_or_default();
        let r_email = read_str_in(&mut comp, &prefix, "39FE")
            .or_else(|| read_str_in(&mut comp, &prefix, "3003"))
            .unwrap_or_default();
        if !r_name.is_empty() || !r_email.is_empty() {
            to.push(PersonAddress {
                name: r_name,
                email: r_email,
            });
        }
    }

    let mut attachments_map = HashMap::new();
    let mut attachments_meta = Vec::new();
    for (idx, name) in entries
        .iter()
        .filter(|n| n.starts_with("__attach_version1.0_"))
        .enumerate()
    {
        let prefix = format!("/{name}");
        let att_id = format!("att_{idx}");
        let filename = read_str_in(&mut comp, &prefix, "3707")
            .or_else(|| read_str_in(&mut comp, &prefix, "3704"))
            .or_else(|| read_str_in(&mut comp, &prefix, "3001"))
            .unwrap_or_else(|| format!("attachment_{}", idx + 1));
        let mime_type = read_str_in(&mut comp, &prefix, "370E")
            .unwrap_or_else(|| guess_mime_from_filename(&filename).to_string());
        let content_id = read_str_in(&mut comp, &prefix, "3712")
            .map(|s| s.trim().trim_start_matches('<').trim_end_matches('>').to_string())
            .filter(|s| !s.is_empty());
        let payload = read_bin_in(&mut comp, &prefix, "3701").unwrap_or_default();
        let embedded_doc = if depth < MAX_NESTED_DEPTH
            && filename.to_ascii_lowercase().ends_with(".eml")
            && !payload.is_empty()
        {
            eml::parse_eml_bytes(&payload, depth + 1).ok().map(Box::new)
        } else {
            None
        };
        let meta = AttachmentMeta {
            id: att_id.clone(),
            filename,
            mime_type,
            size: payload.len(),
            content_id: content_id.clone(),
            is_inline: content_id.is_some(),
            is_embedded_message: embedded_doc.is_some(),
        };
        attachments_meta.push(meta.clone());
        attachments_map.insert(
            att_id,
            AttachmentData {
                meta,
                bytes: payload,
                embedded_doc,
            },
        );
    }

    let body_html = body_html.map(|h| rewrite_cid_to_data_uri(&h, &attachments_map));
    let contact = if kind == OutlookItemKind::Contact {
        Some(extract_contact_fields_from_msg(bytes, &HashMap::new()))
    } else {
        None
    };

    let detail = OutlookItemDetail {
        id: uuid::Uuid::new_v4().to_string(),
        source_format: "MSG".to_string(),
        kind,
        message_class: msg_class,
        subject,
        body_html,
        body_text,
        headers_raw,
        created_at: None,
        modified_at: None,
        attachments: attachments_meta,
        mail: Some(MailFields {
            from: PersonAddress {
                name: sender_name,
                email: sender_email,
            },
            to,
            cc: Vec::new(),
            bcc: Vec::new(),
            reply_to: String::new(),
            delivered_at: None,
            submitted_at: None,
            message_id: String::new(),
            importance: 1,
            is_read: true,
        }),
        calendar: None,
        contact,
        task_note: None,
    };

    Ok(ParsedDocument {
        detail,
        attachments: attachments_map,
    })
}
