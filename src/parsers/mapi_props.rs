use crate::models::{AttachmentData, OutlookItemDetail};
use base64::Engine;
use chrono::{DateTime, TimeZone, Utc};
use encoding_rs::Encoding;

/// 100-nanosecond ticks between 1601-01-01T00:00:00Z (Windows FILETIME epoch) and 1970-01-01T00:00:00Z (Unix epoch).
const FILETIME_UNIX_DIFF_TICKS: i64 = 116_444_736_000_000_000;
const TICKS_PER_SECOND: i64 = 10_000_000;

/// Converts a Windows FILETIME (100ns ticks since 1601-01-01 UTC) into an ISO-8601 UTC timestamp.
pub fn filetime_to_iso(ticks: i64) -> Option<String> {
    if ticks <= 0 {
        return None;
    }
    let unix_ticks = ticks.checked_sub(FILETIME_UNIX_DIFF_TICKS)?;
    let secs = unix_ticks.div_euclid(TICKS_PER_SECOND);
    let nanos = (unix_ticks.rem_euclid(TICKS_PER_SECOND) * 100) as u32;
    let dt: DateTime<Utc> = Utc.timestamp_opt(secs, nanos).single()?;
    // Filter out sentinel dates like 4501-01-01 (Outlook "None" date)
    let year = dt.format("%Y").to_string().parse::<i32>().unwrap_or(0);
    if !(1900..=2200).contains(&year) {
        return None;
    }
    Some(dt.to_rfc3339())
}

/// Decodes raw MAPI binary HTML/string bytes using an optional Windows codepage identifier.
pub fn decode_codepage_bytes(bytes: &[u8], codepage: Option<u32>) -> String {
    if bytes.is_empty() {
        return String::new();
    }
    // Trim trailing NUL bytes often found in MAPI buffers
    let trimmed = match bytes.iter().rposition(|&b| b != 0) {
        Some(pos) => &bytes[..=pos],
        None => return String::new(),
    };

    if matches!(codepage, None | Some(65001))
        && let Ok(s) = std::str::from_utf8(trimmed)
    {
        return s.to_string();
    }

    let encoding: &'static Encoding = match codepage {
        Some(65001) => encoding_rs::UTF_8,
        Some(1200) => encoding_rs::UTF_16LE,
        Some(1201) => encoding_rs::UTF_16BE,
        Some(1258) => encoding_rs::WINDOWS_1258, // Vietnamese
        Some(1252) | Some(28591) => encoding_rs::WINDOWS_1252,
        Some(1250) => encoding_rs::WINDOWS_1250,
        Some(1251) => encoding_rs::WINDOWS_1251,
        Some(1253) => encoding_rs::WINDOWS_1253,
        Some(1254) => encoding_rs::WINDOWS_1254,
        Some(1255) => encoding_rs::WINDOWS_1255,
        Some(1256) => encoding_rs::WINDOWS_1256,
        Some(1257) => encoding_rs::WINDOWS_1257,
        Some(932) => encoding_rs::SHIFT_JIS,
        Some(936) => encoding_rs::GBK,
        Some(949) => encoding_rs::EUC_KR,
        Some(950) => encoding_rs::BIG5,
        Some(874) => encoding_rs::WINDOWS_874,
        _ => {
            if let Ok(s) = std::str::from_utf8(trimmed) {
                return s.to_string();
            }
            encoding_rs::WINDOWS_1252
        }
    };
    let (decoded, _, _) = encoding.decode(trimmed);
    decoded.into_owned()
}

/// Decodes a UTF-16LE byte slice (used in OLE2 `.msg` Unicode streams) into a Rust `String`.
pub fn decode_utf16le(bytes: &[u8]) -> String {
    let mut u16s = Vec::with_capacity(bytes.len() / 2);
    for chunk in bytes.chunks_exact(2) {
        let code = u16::from_le_bytes([chunk[0], chunk[1]]);
        if code == 0 {
            break;
        }
        u16s.push(code);
    }
    String::from_utf16_lossy(&u16s)
}

/// Decompresses an `[MS-OXRTFCP]` compressed RTF stream and extracts either encapsulated HTML
/// (`\fromhtml1`) or plain text fallback.
pub fn decompress_and_extract_rtf(compressed: &[u8]) -> (Option<String>, Option<String>) {
    if compressed.is_empty() {
        return (None, None);
    }
    let rtf_str = match compressed_rtf::decompress_rtf(compressed) {
        Ok(s) => s,
        Err(_) => return (None, None),
    };
    if rtf_str.contains("\\fromhtml") {
        let html = extract_encapsulated_html_from_rtf(&rtf_str);
        if !html.trim().is_empty() {
            return (Some(html), None);
        }
    }
    let plain = rtf_to_plain_text(&rtf_str);
    if !plain.trim().is_empty() {
        (None, Some(plain))
    } else {
        (None, None)
    }
}

/// Extracts original HTML embedded in Outlook's `\fromhtml1` RTF wrapper.
pub fn extract_encapsulated_html_from_rtf(rtf: &str) -> String {
    let bytes = rtf.as_bytes();
    let len = bytes.len();
    let mut i = 0usize;
    let mut out = String::with_capacity(len / 2);
    let mut in_html_rtf_skip = false;
    let mut ignore_group_depth = 0usize;
    let mut group_depth = 0usize;
    let mut in_htmltag = false;
    let mut htmltag_depth = 0usize;

    while i < len {
        let b = bytes[i];
        match b {
            b'{' => {
                group_depth += 1;
                // Check for {\*\htmltag...} or {\*\mhtmltag...} vs other ignorable destinations
                if i + 2 < len && bytes[i + 1] == b'\\' && bytes[i + 2] == b'*' {
                    let rest = &rtf[i + 3..];
                    if rest.starts_with("\\htmltag") {
                        in_htmltag = true;
                        htmltag_depth = group_depth;
                        i += 3 + "\\htmltag".len();
                        // Skip numeric parameter after \htmltag and optional single space
                        while i < len && (bytes[i].is_ascii_digit() || bytes[i] == b'-') {
                            i += 1;
                        }
                        if i < len && bytes[i] == b' ' {
                            i += 1;
                        }
                        continue;
                    } else if ignore_group_depth == 0 {
                        ignore_group_depth = group_depth;
                    }
                } else if ignore_group_depth == 0 {
                    // Skip fonttbl, colortbl, stylesheet, info, etc.
                    let rest = &rtf[i + 1..];
                    if rest.starts_with("\\fonttbl")
                        || rest.starts_with("\\colortbl")
                        || rest.starts_with("\\stylesheet")
                        || rest.starts_with("\\info")
                        || rest.starts_with("\\pntext")
                        || rest.starts_with("\\listtable")
                        || rest.starts_with("\\listoverridetable")
                    {
                        ignore_group_depth = group_depth;
                    }
                }
                i += 1;
            }
            b'}' => {
                if in_htmltag && group_depth == htmltag_depth {
                    in_htmltag = false;
                }
                if ignore_group_depth > 0 && group_depth == ignore_group_depth {
                    ignore_group_depth = 0;
                }
                group_depth = group_depth.saturating_sub(1);
                i += 1;
            }
            b'\\' => {
                if i + 1 >= len {
                    break;
                }
                let next = bytes[i + 1];
                if next == b'\\' || next == b'{' || next == b'}' {
                    if ignore_group_depth == 0 && (!in_html_rtf_skip || in_htmltag) {
                        out.push(next as char);
                    }
                    i += 2;
                    continue;
                }
                if next == b'\'' && i + 3 < len {
                    // Hex escape \'xx
                    if let Ok(hex_byte) = u8::from_str_radix(&rtf[i + 2..i + 4], 16)
                        && ignore_group_depth == 0
                        && (!in_html_rtf_skip || in_htmltag)
                    {
                        let single = [hex_byte];
                        let (s, _, _) = encoding_rs::WINDOWS_1252.decode(&single);
                        out.push_str(&s);
                    }
                    i += 4;
                    continue;
                }
                if next == b'~' {
                    if ignore_group_depth == 0 && (!in_html_rtf_skip || in_htmltag) {
                        out.push('\u{00A0}');
                    }
                    i += 2;
                    continue;
                }
                if next == b'\r' || next == b'\n' {
                    if ignore_group_depth == 0 && (!in_html_rtf_skip || in_htmltag) {
                        out.push('\n');
                    }
                    i += 2;
                    continue;
                }

                // Parse control word
                let word_start = i + 1;
                let mut j = word_start;
                while j < len && bytes[j].is_ascii_alphabetic() {
                    j += 1;
                }
                let word = &rtf[word_start..j];
                let param_start = j;
                if j < len && bytes[j] == b'-' {
                    j += 1;
                }
                while j < len && bytes[j].is_ascii_digit() {
                    j += 1;
                }
                let param = &rtf[param_start..j];
                if j < len && bytes[j] == b' ' {
                    j += 1;
                }

                if ignore_group_depth == 0 {
                    match word {
                        "htmlrtf" => {
                            in_html_rtf_skip = param != "0";
                        }
                        "par" => {
                            if !in_html_rtf_skip || in_htmltag {
                                out.push('\n');
                            }
                        }
                        "tab" => {
                            if !in_html_rtf_skip || in_htmltag {
                                out.push('\t');
                            }
                        }
                        "u" => {
                            if (!in_html_rtf_skip || in_htmltag)
                                && let Ok(code) = param.parse::<i32>()
                            {
                                let u_val = if code < 0 {
                                    (code + 65536) as u32
                                } else {
                                    code as u32
                                };
                                if let Some(ch) = char::from_u32(u_val) {
                                    out.push(ch);
                                }
                                // Skip single replacement char (often '?')
                                if j < len && bytes[j] == b'?' {
                                    j += 1;
                                }
                            }
                        }
                        _ => {}
                    }
                }
                i = j;
            }
            b'\r' | b'\n' => {
                i += 1;
            }
            _ => {
                if ignore_group_depth == 0 && (!in_html_rtf_skip || in_htmltag) {
                    out.push(b as char);
                }
                i += 1;
            }
        }
    }
    out
}

/// Converts a plain RTF document into readable plain text.
pub fn rtf_to_plain_text(rtf: &str) -> String {
    let bytes = rtf.as_bytes();
    let len = bytes.len();
    let mut i = 0usize;
    let mut out = String::new();
    let mut depth = 0usize;
    let mut skip_depth = 0usize;

    while i < len {
        match bytes[i] {
            b'{' => {
                depth += 1;
                if skip_depth == 0 {
                    let rest = &rtf[i + 1..];
                    if rest.starts_with("\\*")
                        || rest.starts_with("\\fonttbl")
                        || rest.starts_with("\\colortbl")
                        || rest.starts_with("\\stylesheet")
                        || rest.starts_with("\\info")
                        || rest.starts_with("\\pict")
                    {
                        skip_depth = depth;
                    }
                }
                i += 1;
            }
            b'}' => {
                if skip_depth > 0 && depth == skip_depth {
                    skip_depth = 0;
                }
                depth = depth.saturating_sub(1);
                i += 1;
            }
            b'\\' => {
                if i + 1 >= len {
                    break;
                }
                let next = bytes[i + 1];
                if next == b'\\' || next == b'{' || next == b'}' {
                    if skip_depth == 0 {
                        out.push(next as char);
                    }
                    i += 2;
                    continue;
                }
                if next == b'\'' && i + 3 < len {
                    if skip_depth == 0
                        && let Ok(val) = u8::from_str_radix(&rtf[i + 2..i + 4], 16)
                    {
                        let single = [val];
                        let (s, _, _) = encoding_rs::WINDOWS_1252.decode(&single);
                        out.push_str(&s);
                    }
                    i += 4;
                    continue;
                }
                let ws = i + 1;
                let mut j = ws;
                while j < len && bytes[j].is_ascii_alphabetic() {
                    j += 1;
                }
                let word = &rtf[ws..j];
                let ps = j;
                if j < len && bytes[j] == b'-' {
                    j += 1;
                }
                while j < len && bytes[j].is_ascii_digit() {
                    j += 1;
                }
                let param = &rtf[ps..j];
                if j < len && bytes[j] == b' ' {
                    j += 1;
                }
                if skip_depth == 0 {
                    match word {
                        "par" | "line" => out.push('\n'),
                        "tab" => out.push('\t'),
                        "u" => {
                            if let Ok(code) = param.parse::<i32>() {
                                let u = if code < 0 { (code + 65536) as u32 } else { code as u32 };
                                if let Some(ch) = char::from_u32(u) {
                                    out.push(ch);
                                }
                                if j < len && bytes[j] == b'?' {
                                    j += 1;
                                }
                            }
                        }
                        _ => {}
                    }
                }
                i = j;
            }
            b'\r' | b'\n' => i += 1,
            b => {
                if skip_depth == 0 {
                    out.push(b as char);
                }
                i += 1;
            }
        }
    }
    out.trim().to_string()
}

/// Maps Outlook StickyNote color integer (`PidLidNoteColor`) to a human-readable CSS hex/name.
pub fn sticky_note_color_label(code: i32) -> &'static str {
    match code {
        0 => "Blue",
        1 => "Green",
        2 => "Pink",
        3 => "Yellow",
        4 => "White",
        _ => "Yellow",
    }
}

/// Maps Outlook Task status integer (`PidLidTaskStatus`) to readable label.
pub fn task_status_label(code: i32) -> &'static str {
    match code {
        0 => "Not Started",
        1 => "In Progress",
        2 => "Completed",
        3 => "Waiting on Someone Else",
        4 => "Deferred",
        _ => "Not Started",
    }
}

/// Maps Outlook Busy Status (`PidLidBusyStatus`) to readable label.
pub fn busy_status_label(code: i32) -> &'static str {
    match code {
        0 => "Free",
        1 => "Tentative",
        2 => "Busy",
        3 => "Out of Office",
        4 => "Working Elsewhere",
        _ => "Busy",
    }
}

/// Exports a Calendar item to RFC 5545 `.ics` format.
pub fn export_item_to_ics(detail: &OutlookItemDetail) -> String {
    let cal = detail.calendar.as_ref();
    let uid = if detail.id.is_empty() {
        uuid::Uuid::new_v4().to_string()
    } else {
        detail.id.clone()
    };

    let fmt_ics_dt = |iso: Option<&String>| -> String {
        iso.and_then(|s| DateTime::parse_from_rfc3339(s).ok())
            .map(|dt| dt.with_timezone(&Utc).format("%Y%m%dT%H%M%SZ").to_string())
            .unwrap_or_else(|| Utc::now().format("%Y%m%dT%H%M%SZ").to_string())
    };

    let escape_ics = |s: &str| -> String {
        s.replace('\\', "\\\\")
            .replace('\n', "\\n")
            .replace('\r', "")
            .replace(',', "\\,")
            .replace(';', "\\;")
    };

    let mut lines = vec![
        "BEGIN:VCALENDAR".to_string(),
        "VERSION:2.0".to_string(),
        "PRODID:-//OutlookWeb Rust//Calendar Export//VN".to_string(),
        "BEGIN:VEVENT".to_string(),
        format!("UID:{uid}@outlookweb.local"),
        format!("DTSTAMP:{}", Utc::now().format("%Y%m%dT%H%M%SZ")),
        format!("SUMMARY:{}", escape_ics(&detail.subject)),
    ];

    if let Some(c) = cal {
        lines.push(format!("DTSTART:{}", fmt_ics_dt(c.start_time.as_ref())));
        lines.push(format!("DTEND:{}", fmt_ics_dt(c.end_time.as_ref())));
        if !c.location.is_empty() {
            lines.push(format!("LOCATION:{}", escape_ics(&c.location)));
        }
        if !c.organizer.email.is_empty() {
            lines.push(format!(
                "ORGANIZER;CN={}:mailto:{}",
                escape_ics(&c.organizer.name),
                c.organizer.email
            ));
        }
        for att in &c.required_attendees {
            if !att.email.is_empty() {
                lines.push(format!(
                    "ATTENDEE;ROLE=REQ-PARTICIPANT;CN={}:mailto:{}",
                    escape_ics(&att.name),
                    att.email
                ));
            }
        }
        for att in &c.optional_attendees {
            if !att.email.is_empty() {
                lines.push(format!(
                    "ATTENDEE;ROLE=OPT-PARTICIPANT;CN={}:mailto:{}",
                    escape_ics(&att.name),
                    att.email
                ));
            }
        }
    }

    if let Some(txt) = &detail.body_text
        && !txt.trim().is_empty()
    {
        lines.push(format!("DESCRIPTION:{}", escape_ics(txt.trim())));
    }

    lines.push("END:VEVENT".to_string());
    lines.push("END:VCALENDAR".to_string());
    lines.join("\r\n")
}

/// Exports a Contact item to vCard 3.0 `.vcf` format.
pub fn export_item_to_vcf(detail: &OutlookItemDetail) -> String {
    let mut lines = vec![
        "BEGIN:VCARD".to_string(),
        "VERSION:3.0".to_string(),
    ];
    if let Some(c) = &detail.contact {
        let full = if c.full_name.is_empty() {
            detail.subject.as_str()
        } else {
            c.full_name.as_str()
        };
        lines.push(format!("FN:{full}"));
        lines.push(format!("N:{};{};;;", c.surname, c.given_name));
        if !c.company.is_empty() || !c.department.is_empty() {
            lines.push(format!("ORG:{};{}", c.company, c.department));
        }
        if !c.job_title.is_empty() {
            lines.push(format!("TITLE:{}", c.job_title));
        }
        for em in &c.emails {
            lines.push(format!("EMAIL;TYPE=INTERNET:{}", em.value));
        }
        for ph in &c.phones {
            let ptype = ph.label.to_ascii_uppercase();
            lines.push(format!("TEL;TYPE={ptype}:{}", ph.value));
        }
        if !c.business_address.is_empty() {
            lines.push(format!(
                "ADR;TYPE=WORK:;;{};;;;",
                c.business_address.replace('\n', ", ").replace('\r', "")
            ));
        }
        if !c.webpage.is_empty() {
            lines.push(format!("URL:{}", c.webpage));
        }
    } else {
        lines.push(format!("FN:{}", detail.subject));
    }
    if let Some(note) = &detail.body_text
        && !note.trim().is_empty()
    {
        lines.push(format!(
            "NOTE:{}",
            note.trim().replace('\n', "\\n").replace('\r', "")
        ));
    }
    lines.push("END:VCARD".to_string());
    lines.join("\r\n")
}

/// Exports an item (Mail / Msg / PST message) to a valid RFC 5322 `.eml` string.
pub fn export_item_to_eml(
    detail: &OutlookItemDetail,
    attachments: &[&AttachmentData],
) -> String {
    let boundary = format!("----=_OutlookWeb_{}", uuid::Uuid::new_v4().simple());
    let mut out = String::new();

    if let Some(m) = &detail.mail {
        out.push_str(&format!("From: {}\r\n", m.from.display()));
        if !m.to.is_empty() {
            let to_str = m.to.iter().map(|p| p.display()).collect::<Vec<_>>().join(", ");
            out.push_str(&format!("To: {to_str}\r\n"));
        }
        if !m.cc.is_empty() {
            let cc_str = m.cc.iter().map(|p| p.display()).collect::<Vec<_>>().join(", ");
            out.push_str(&format!("Cc: {cc_str}\r\n"));
        }
        if let Some(dt) = m.delivered_at.as_ref().or(m.submitted_at.as_ref()) {
            out.push_str(&format!("Date: {dt}\r\n"));
        }
        if !m.message_id.is_empty() {
            out.push_str(&format!("Message-ID: {}\r\n", m.message_id));
        }
    }
    out.push_str(&format!("Subject: {}\r\n", detail.subject));
    out.push_str("MIME-Version: 1.0\r\n");
    out.push_str(&format!(
        "Content-Type: multipart/mixed; boundary=\"{boundary}\"\r\n\r\n"
    ));

    if let Some(html) = &detail.body_html {
        out.push_str(&format!("--{boundary}\r\n"));
        out.push_str("Content-Type: text/html; charset=\"utf-8\"\r\n");
        out.push_str("Content-Transfer-Encoding: base64\r\n\r\n");
        out.push_str(&base64::engine::general_purpose::STANDARD.encode(html.as_bytes()));
        out.push_str("\r\n");
    } else if let Some(text) = &detail.body_text {
        out.push_str(&format!("--{boundary}\r\n"));
        out.push_str("Content-Type: text/plain; charset=\"utf-8\"\r\n");
        out.push_str("Content-Transfer-Encoding: base64\r\n\r\n");
        out.push_str(&base64::engine::general_purpose::STANDARD.encode(text.as_bytes()));
        out.push_str("\r\n");
    }

    for att in attachments {
        if att.bytes.is_empty() {
            continue;
        }
        let mime = if att.meta.mime_type.is_empty() {
            "application/octet-stream"
        } else {
            att.meta.mime_type.as_str()
        };
        out.push_str(&format!("--{boundary}\r\n"));
        out.push_str(&format!(
            "Content-Type: {mime}; name=\"{}\"\r\n",
            att.meta.filename
        ));
        out.push_str("Content-Transfer-Encoding: base64\r\n");
        out.push_str(&format!(
            "Content-Disposition: attachment; filename=\"{}\"\r\n\r\n",
            att.meta.filename
        ));
        out.push_str(&base64::engine::general_purpose::STANDARD.encode(&att.bytes));
        out.push_str("\r\n");
    }

    out.push_str(&format!("--{boundary}--\r\n"));
    out
}
