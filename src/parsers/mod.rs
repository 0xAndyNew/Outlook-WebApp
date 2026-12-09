pub mod eml;
pub mod mapi_props;
pub mod msg;
pub mod pst_worker;

use crate::models::{AttachmentData, ParsedDocument};
use anyhow::{Context, Result};
use base64::Engine;
use std::collections::HashMap;
use std::fs;
use std::path::Path;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FileFormat {
    Eml,
    Msg,
    PstOst,
}

const PST_MAGIC: &[u8; 4] = b"!BDN";
const OLE2_MAGIC: &[u8; 8] = &[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

pub fn detect_format_from_bytes(bytes: &[u8], path: Option<&Path>) -> FileFormat {
    if bytes.len() >= 4 && &bytes[..4] == PST_MAGIC {
        return FileFormat::PstOst;
    }
    if bytes.len() >= 8 && &bytes[..8] == OLE2_MAGIC {
        return FileFormat::Msg;
    }
    if let Some(p) = path
        && let Some(ext) = p.extension().and_then(|e| e.to_str())
    {
        match ext.to_ascii_lowercase().as_str() {
            "pst" | "ost" => return FileFormat::PstOst,
            "msg" => return FileFormat::Msg,
            "eml" => return FileFormat::Eml,
            _ => {}
        }
    }
    FileFormat::Eml
}

pub fn detect_format_from_path(path: &Path) -> Result<FileFormat> {
    use std::io::Read;
    let mut file = fs::File::open(path)
        .with_context(|| format!("Không thể mở file: {}", path.display()))?;
    let mut header = [0u8; 16];
    let n = file.read(&mut header)?;
    Ok(detect_format_from_bytes(&header[..n], Some(path)))
}

pub fn parse_single_file(path: &Path) -> Result<ParsedDocument> {
    let bytes = fs::read(path)
        .with_context(|| format!("Không thể đọc nội dung file: {}", path.display()))?;
    let format = detect_format_from_bytes(&bytes, Some(path));
    match format {
        FileFormat::Msg => msg::parse_msg_bytes(&bytes, 0),
        FileFormat::Eml => eml::parse_eml_bytes(&bytes, 0),
        FileFormat::PstOst => anyhow::bail!(
            "File {} là Outlook Data File (.pst/.ost), cần mở qua PST/OST Archive Engine",
            path.display()
        ),
    }
}

/// Replaces `cid:...` references inside an HTML email body with inline `data:<mime>;base64,...`
/// URIs so that sandboxed `srcdoc` iframes render embedded images reliably offline.
pub fn rewrite_cid_to_data_uri(
    html: &str,
    attachments: &HashMap<String, AttachmentData>,
) -> String {
    let mut cid_map: Vec<(String, String)> = Vec::new();
    for att in attachments.values() {
        if let Some(raw_cid) = &att.meta.content_id {
            let clean = raw_cid.trim().trim_start_matches('<').trim_end_matches('>');
            if clean.is_empty() || att.bytes.is_empty() {
                continue;
            }
            let mime = if att.meta.mime_type.is_empty() {
                guess_mime_from_filename(&att.meta.filename)
            } else {
                att.meta.mime_type.as_str()
            };
            let b64 = base64::engine::general_purpose::STANDARD.encode(&att.bytes);
            let data_uri = format!("data:{mime};base64,{b64}");
            cid_map.push((clean.to_string(), data_uri));
        }
    }

    if cid_map.is_empty() {
        return html.to_string();
    }

    let mut result = html.to_string();
    for (cid, data_uri) in &cid_map {
        // Case-insensitive match for cid:<id>
        let pattern = format!("cid:{cid}");
        result = replace_ascii_case_insensitive(&result, &pattern, data_uri);

        // Also handle percent-encoded cid variants (e.g. cid:image%40domain)
        let encoded = percent_encoding::utf8_percent_encode(
            cid,
            percent_encoding::NON_ALPHANUMERIC,
        )
        .to_string();
        if encoded != *cid {
            let enc_pattern = format!("cid:{encoded}");
            result = replace_ascii_case_insensitive(&result, &enc_pattern, data_uri);
        }
    }
    result
}

fn replace_ascii_case_insensitive(haystack: &str, needle: &str, replacement: &str) -> String {
    if needle.is_empty() {
        return haystack.to_string();
    }
    let hay_lower = haystack.to_ascii_lowercase();
    let needle_lower = needle.to_ascii_lowercase();
    let mut out = String::with_capacity(haystack.len());
    let mut last = 0usize;

    for (idx, _) in hay_lower.match_indices(&needle_lower) {
        out.push_str(&haystack[last..idx]);
        out.push_str(replacement);
        last = idx + needle.len();
    }
    out.push_str(&haystack[last..]);
    out
}

pub fn guess_mime_from_filename(filename: &str) -> &'static str {
    let ext = Path::new(filename)
        .extension()
        .and_then(|e| e.to_str())
        .map(|s| s.to_ascii_lowercase());
    match ext.as_deref() {
        Some("png") => "image/png",
        Some("jpg") | Some("jpeg") => "image/jpeg",
        Some("gif") => "image/gif",
        Some("webp") => "image/webp",
        Some("svg") => "image/svg+xml",
        Some("bmp") => "image/bmp",
        Some("ico") => "image/x-icon",
        Some("pdf") => "application/pdf",
        Some("txt") | Some("log") => "text/plain",
        Some("html") | Some("htm") => "text/html",
        Some("css") => "text/css",
        Some("json") => "application/json",
        Some("xml") => "application/xml",
        Some("csv") => "text/csv",
        Some("ics") => "text/calendar",
        Some("vcf") => "text/vcard",
        Some("eml") => "message/rfc822",
        Some("msg") => "application/vnd.ms-outlook",
        Some("doc") => "application/msword",
        Some("docx") => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        Some("xls") => "application/vnd.ms-excel",
        Some("xlsx") => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        Some("ppt") => "application/vnd.ms-powerpoint",
        Some("pptx") => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        Some("zip") => "application/zip",
        _ => "application/octet-stream",
    }
}
