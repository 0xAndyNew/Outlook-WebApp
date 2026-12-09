use serde::{Deserialize, Serialize};
use std::collections::HashMap;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum OutlookItemKind {
    Mail,
    Calendar,
    Contact,
    Task,
    Note,
    Unknown,
}

impl OutlookItemKind {
    pub fn from_message_class(class: &str) -> Self {
        let upper = class.trim().to_ascii_uppercase();
        if upper.starts_with("IPM.APPOINTMENT") || upper.starts_with("IPM.SCHEDULE.MEETING") {
            Self::Calendar
        } else if upper.starts_with("IPM.CONTACT") || upper.starts_with("IPM.DISTLIST") {
            Self::Contact
        } else if upper.starts_with("IPM.TASK") {
            Self::Task
        } else if upper.starts_with("IPM.STICKYNOTE") {
            Self::Note
        } else if upper.is_empty()
            || upper.starts_with("IPM.NOTE")
            || upper.starts_with("IPM.POST")
            || upper.starts_with("REPORT.")
        {
            Self::Mail
        } else {
            Self::Unknown
        }
    }

    pub fn from_container_class(class: &str) -> Self {
        let upper = class.trim().to_ascii_uppercase();
        if upper.starts_with("IPF.APPOINTMENT") {
            Self::Calendar
        } else if upper.starts_with("IPF.CONTACT") {
            Self::Contact
        } else if upper.starts_with("IPF.TASK") {
            Self::Task
        } else if upper.starts_with("IPF.STICKYNOTE") {
            Self::Note
        } else if upper.starts_with("IPF.NOTE") || upper.is_empty() {
            Self::Mail
        } else {
            Self::Unknown
        }
    }
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct PersonAddress {
    pub name: String,
    pub email: String,
}

impl PersonAddress {
    pub fn display(&self) -> String {
        match (self.name.trim(), self.email.trim()) {
            ("", "") => String::new(),
            (n, "") => n.to_string(),
            ("", e) => e.to_string(),
            (n, e) if n.eq_ignore_ascii_case(e) => e.to_string(),
            (n, e) => format!("{n} <{e}>"),
        }
    }
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct LabeledValue {
    pub label: String,
    pub value: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AttachmentMeta {
    pub id: String,
    pub filename: String,
    pub mime_type: String,
    pub size: usize,
    pub content_id: Option<String>,
    pub is_inline: bool,
    pub is_embedded_message: bool,
}

#[derive(Debug, Clone)]
pub struct AttachmentData {
    pub meta: AttachmentMeta,
    pub bytes: Vec<u8>,
    pub embedded_doc: Option<Box<ParsedDocument>>,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct MailFields {
    pub from: PersonAddress,
    pub to: Vec<PersonAddress>,
    pub cc: Vec<PersonAddress>,
    pub bcc: Vec<PersonAddress>,
    pub reply_to: String,
    pub delivered_at: Option<String>,
    pub submitted_at: Option<String>,
    pub message_id: String,
    pub importance: u32,
    pub is_read: bool,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct CalendarFields {
    pub location: String,
    pub start_time: Option<String>,
    pub end_time: Option<String>,
    pub is_all_day: bool,
    pub organizer: PersonAddress,
    pub required_attendees: Vec<PersonAddress>,
    pub optional_attendees: Vec<PersonAddress>,
    pub recurrence_summary: String,
    pub busy_status: String,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct ContactFields {
    pub full_name: String,
    pub given_name: String,
    pub surname: String,
    pub company: String,
    pub job_title: String,
    pub department: String,
    pub emails: Vec<LabeledValue>,
    pub phones: Vec<LabeledValue>,
    pub business_address: String,
    pub home_address: String,
    pub birthday: Option<String>,
    pub webpage: String,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct TaskNoteFields {
    pub status_label: String,
    pub percent_complete: Option<f64>,
    pub start_date: Option<String>,
    pub due_date: Option<String>,
    pub is_complete: bool,
    pub priority: String,
    pub note_color: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct OutlookItemDetail {
    pub id: String,
    pub source_format: String,
    pub kind: OutlookItemKind,
    pub message_class: String,
    pub subject: String,
    pub body_html: Option<String>,
    pub body_text: Option<String>,
    pub headers_raw: String,
    pub created_at: Option<String>,
    pub modified_at: Option<String>,
    pub attachments: Vec<AttachmentMeta>,
    pub mail: Option<MailFields>,
    pub calendar: Option<CalendarFields>,
    pub contact: Option<ContactFields>,
    pub task_note: Option<TaskNoteFields>,
}

#[derive(Debug, Clone)]
pub struct ParsedDocument {
    pub detail: OutlookItemDetail,
    pub attachments: HashMap<String, AttachmentData>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct FolderNode {
    pub id: String,
    pub name: String,
    pub container_class: String,
    pub kind: OutlookItemKind,
    pub total_count: i32,
    pub unread_count: i32,
    pub children: Vec<FolderNode>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ItemSummary {
    pub id: String,
    pub folder_id: String,
    pub kind: OutlookItemKind,
    pub message_class: String,
    pub subject: String,
    pub sender_or_subtitle: String,
    pub date_iso: Option<String>,
    pub size: i32,
    pub has_attachments: bool,
    pub is_read: bool,
    pub importance: u32,
    pub extra_badge: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ArchiveInfo {
    pub store_id: String,
    pub display_name: String,
    pub file_path: String,
    pub file_format: String,
    pub folders: Vec<FolderNode>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum TabKind {
    SingleFile,
    Archive,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct LocalTabSummary {
    pub tab_id: String,
    pub title: String,
    pub file_path: String,
    pub extension: String,
    pub kind: TabKind,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct WindowsRegStatus {
    pub is_registered: bool,
    pub registered_exe: Option<String>,
    pub current_exe: String,
    pub exe_matches: bool,
    pub extensions: Vec<ExtensionStatus>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct ExtensionStatus {
    pub ext: String,
    pub prog_id_registered: bool,
    pub in_open_with: bool,
    pub is_default: bool,
}
