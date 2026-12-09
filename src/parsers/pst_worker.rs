use crate::models::{
    ArchiveInfo, AttachmentData, AttachmentMeta, CalendarFields, ContactFields, FolderNode,
    ItemSummary, LabeledValue, MailFields, OutlookItemDetail, OutlookItemKind, ParsedDocument,
    PersonAddress, TaskNoteFields,
};
use crate::parsers::mapi_props::{
    busy_status_label, decode_codepage_bytes, decompress_and_extract_rtf, filetime_to_iso,
    sticky_note_color_label, task_status_label,
};
use crate::parsers::{guess_mime_from_filename, rewrite_cid_to_data_uri};
use anyhow::{Context, Result};
use outlook_pst::{
    AnsiPstFile, PstFile, UnicodePstFile,
    ltp::{
        prop_context::{GuidValue, PropertyValue},
        table_context::{TableContext, TableRowColumnValue, TableRowData},
    },
    messaging::{
        attachment::{AnsiAttachment, Attachment, AttachmentData as PstAttData, UnicodeAttachment},
        folder::Folder,
        message::{AnsiMessage, Message, MessageProperties, UnicodeMessage},
        named_prop::{NamedPropertyGuid, NamedPropertyId, PS_MAPI, PS_PUBLIC_STRINGS},
        store::{AnsiStore, EntryId, Store, UnicodeStore},
    },
    ndb::{header::Header, node_id::NodeId},
};
use std::collections::{HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::rc::Rc;
use std::sync::mpsc::{self, Receiver, Sender};
use std::thread;

// Standard MAPI Property Set GUIDs for Outlook Named Properties
const PSETID_APPOINTMENT: GuidValue = GuidValue::new(
    0x00062002,
    0x0000,
    0x0000,
    [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
);
const PSETID_TASK: GuidValue = GuidValue::new(
    0x00062003,
    0x0000,
    0x0000,
    [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
);
const PSETID_ADDRESS: GuidValue = GuidValue::new(
    0x00062004,
    0x0000,
    0x0000,
    [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
);
const PSETID_COMMON: GuidValue = GuidValue::new(
    0x00062008,
    0x0000,
    0x0000,
    [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
);
const PSETID_NOTE: GuidValue = GuidValue::new(
    0x0006200E,
    0x0000,
    0x0000,
    [0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46],
);

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
struct NamedPropKey {
    guid_tag: u32,
    lid: u32,
}

#[derive(Default)]
struct NamedPropLookup {
    /// Maps (PSETID data1, lid) -> concrete MAPI prop_id (0x8000+)
    by_lid: HashMap<NamedPropKey, u16>,
}

impl NamedPropLookup {
    fn from_store(store: &dyn Store) -> Self {
        let mut lookup = Self::default();
        let Ok(npm) = store.named_property_map() else {
            return lookup;
        };
        let props = npm.properties();
        let guids = props.stream_guid().unwrap_or_default();
        let entries = props.stream_entry().unwrap_or_default();

        for entry in entries {
            let resolved_guid = match entry.guid() {
                NamedPropertyGuid::None => continue,
                NamedPropertyGuid::Mapi => PS_MAPI,
                NamedPropertyGuid::PublicStrings => PS_PUBLIC_STRINGS,
                NamedPropertyGuid::GuidIndex(idx) => match guids.get(idx as usize) {
                    Some(g) => *g,
                    None => continue,
                },
            };
            let guid_tag = match_psetid_tag(&resolved_guid);
            if guid_tag == 0 {
                continue;
            }
            if let NamedPropertyId::Number(lid) = entry.id() {
                lookup.by_lid.insert(
                    NamedPropKey { guid_tag, lid },
                    entry.prop_id(),
                );
            }
        }
        lookup
    }

    fn prop_id(&self, guid_tag: u32, lid: u32) -> Option<u16> {
        self.by_lid.get(&NamedPropKey { guid_tag, lid }).copied()
    }
}

fn match_psetid_tag(g: &GuidValue) -> u32 {
    // GuidValue does not implement PartialEq in all versions; compare debug/formatted representation safely
    let s = format!("{g:?}");
    let cmp = |target: &GuidValue| format!("{target:?}") == s;
    if cmp(&PSETID_APPOINTMENT) {
        0x00062002
    } else if cmp(&PSETID_TASK) {
        0x00062003
    } else if cmp(&PSETID_ADDRESS) {
        0x00062004
    } else if cmp(&PSETID_COMMON) {
        0x00062008
    } else if cmp(&PSETID_NOTE) {
        0x0006200E
    } else {
        0
    }
}

enum ConcreteStore {
    Unicode(Rc<UnicodeStore>, String),
    Ansi(Rc<AnsiStore>, String),
}

impl ConcreteStore {
    fn open(path: &Path) -> Result<Self> {
        match UnicodePstFile::open(path) {
            Ok(pst) => {
                let version_label = format!("{:?}", pst.header().version());
                let store = UnicodeStore::read(Rc::new(pst))
                    .map_err(|e| anyhow::anyhow!("Lỗi đọc Unicode PST/OST Store: {e}"))?;
                Ok(Self::Unicode(store, version_label))
            }
            Err(uni_err) => match AnsiPstFile::open(path) {
                Ok(pst) => {
                    let version_label = format!("{:?}", pst.header().version());
                    let store = AnsiStore::read(Rc::new(pst))
                        .map_err(|e| anyhow::anyhow!("Lỗi đọc ANSI PST Store: {e}"))?;
                    Ok(Self::Ansi(store, version_label))
                }
                Err(ansi_err) => anyhow::bail!(
                    "Không thể mở Outlook Data File '{}'. Unicode error: {uni_err}; ANSI error: {ansi_err}",
                    path.display()
                ),
            },
        }
    }

    fn as_store(&self) -> Rc<dyn Store> {
        match self {
            Self::Unicode(s, _) => s.clone(),
            Self::Ansi(s, _) => s.clone(),
        }
    }

    fn format_label(&self) -> &str {
        match self {
            Self::Unicode(_, l) | Self::Ansi(_, l) => l.as_str(),
        }
    }
}

struct OpenedArchive {
    store: ConcreteStore,
    named_props: NamedPropLookup,
    file_path: PathBuf,
    /// Cache of parsed items (detail + attachments) for quick attachment access/export
    last_item_cache: HashMap<String, ParsedDocument>,
}

enum WorkerRequest {
    OpenArchive {
        path: PathBuf,
        reply: Sender<Result<ArchiveInfo>>,
    },
    ListFolderItems {
        store_id: String,
        folder_id: String,
        query: Option<String>,
        kind_filter: Option<OutlookItemKind>,
        reply: Sender<Result<Vec<ItemSummary>>>,
    },
    SearchArchive {
        store_id: String,
        query: String,
        kind_filter: Option<OutlookItemKind>,
        limit: usize,
        reply: Sender<Result<Vec<ItemSummary>>>,
    },
    GetItemDetail {
        store_id: String,
        item_id: String,
        reply: Sender<Result<OutlookItemDetail>>,
    },
    GetAttachment {
        store_id: String,
        item_id: String,
        att_id: String,
        reply: Sender<Result<AttachmentData>>,
    },
    GetFullDocument {
        store_id: String,
        item_id: String,
        reply: Sender<Result<ParsedDocument>>,
    },
    CloseArchive {
        store_id: String,
        reply: Sender<()>,
    },
}

#[derive(Clone)]
pub struct PstWorkerHandle {
    tx: Sender<WorkerRequest>,
}

impl PstWorkerHandle {
    pub fn spawn() -> Self {
        let (tx, rx) = mpsc::channel::<WorkerRequest>();
        thread::Builder::new()
            .name("outlook-pst-worker".to_string())
            .spawn(move || worker_loop(rx))
            .expect("Không thể khởi tạo luồng đọc PST/OST");
        Self { tx }
    }

    pub fn open_archive(&self, path: PathBuf) -> Result<ArchiveInfo> {
        let (reply_tx, reply_rx) = mpsc::channel();
        self.tx
            .send(WorkerRequest::OpenArchive {
                path,
                reply: reply_tx,
            })
            .context("PST worker đã dừng")?;
        reply_rx.recv().context("Không nhận được phản hồi từ PST worker")?
    }

    pub fn list_folder_items(
        &self,
        store_id: String,
        folder_id: String,
        query: Option<String>,
        kind_filter: Option<OutlookItemKind>,
    ) -> Result<Vec<ItemSummary>> {
        let (reply_tx, reply_rx) = mpsc::channel();
        self.tx
            .send(WorkerRequest::ListFolderItems {
                store_id,
                folder_id,
                query,
                kind_filter,
                reply: reply_tx,
            })
            .context("PST worker đã dừng")?;
        reply_rx.recv().context("Không nhận được phản hồi từ PST worker")?
    }

    pub fn search_archive(
        &self,
        store_id: String,
        query: String,
        kind_filter: Option<OutlookItemKind>,
        limit: usize,
    ) -> Result<Vec<ItemSummary>> {
        let (reply_tx, reply_rx) = mpsc::channel();
        self.tx
            .send(WorkerRequest::SearchArchive {
                store_id,
                query,
                kind_filter,
                limit,
                reply: reply_tx,
            })
            .context("PST worker đã dừng")?;
        reply_rx.recv().context("Không nhận được phản hồi từ PST worker")?
    }

    pub fn get_item_detail(&self, store_id: String, item_id: String) -> Result<OutlookItemDetail> {
        let (reply_tx, reply_rx) = mpsc::channel();
        self.tx
            .send(WorkerRequest::GetItemDetail {
                store_id,
                item_id,
                reply: reply_tx,
            })
            .context("PST worker đã dừng")?;
        reply_rx.recv().context("Không nhận được phản hồi từ PST worker")?
    }

    pub fn get_attachment(
        &self,
        store_id: String,
        item_id: String,
        att_id: String,
    ) -> Result<AttachmentData> {
        let (reply_tx, reply_rx) = mpsc::channel();
        self.tx
            .send(WorkerRequest::GetAttachment {
                store_id,
                item_id,
                att_id,
                reply: reply_tx,
            })
            .context("PST worker đã dừng")?;
        reply_rx.recv().context("Không nhận được phản hồi từ PST worker")?
    }

    pub fn get_full_document(&self, store_id: String, item_id: String) -> Result<ParsedDocument> {
        let (reply_tx, reply_rx) = mpsc::channel();
        self.tx
            .send(WorkerRequest::GetFullDocument {
                store_id,
                item_id,
                reply: reply_tx,
            })
            .context("PST worker đã dừng")?;
        reply_rx.recv().context("Không nhận được phản hồi từ PST worker")?
    }

    pub fn close_archive(&self, store_id: String) {
        let (reply_tx, reply_rx) = mpsc::channel();
        let _ = self.tx.send(WorkerRequest::CloseArchive {
            store_id,
            reply: reply_tx,
        });
        let _ = reply_rx.recv();
    }
}

fn worker_loop(rx: Receiver<WorkerRequest>) {
    let mut archives: HashMap<String, OpenedArchive> = HashMap::new();

    while let Ok(req) = rx.recv() {
        match req {
            WorkerRequest::OpenArchive { path, reply } => {
                let res = handle_open_archive(&path).map(|(info, opened)| {
                    archives.insert(info.store_id.clone(), opened);
                    info
                });
                let _ = reply.send(res);
            }
            WorkerRequest::ListFolderItems {
                store_id,
                folder_id,
                query,
                kind_filter,
                reply,
            } => {
                let res = match archives.get(&store_id) {
                    Some(arch) => list_folder_items_impl(
                        arch.store.as_store().as_ref(),
                        &folder_id,
                        query.as_deref(),
                        kind_filter,
                    ),
                    None => Err(anyhow::anyhow!("Store không tồn tại hoặc đã đóng")),
                };
                let _ = reply.send(res);
            }
            WorkerRequest::SearchArchive {
                store_id,
                query,
                kind_filter,
                limit,
                reply,
            } => {
                let res = match archives.get(&store_id) {
                    Some(arch) => search_archive_impl(
                        arch.store.as_store().as_ref(),
                        &query,
                        kind_filter,
                        limit,
                    ),
                    None => Err(anyhow::anyhow!("Store không tồn tại hoặc đã đóng")),
                };
                let _ = reply.send(res);
            }
            WorkerRequest::GetItemDetail {
                store_id,
                item_id,
                reply,
            } => {
                let res = match archives.get_mut(&store_id) {
                    Some(arch) => {
                        if let Some(cached) = arch.last_item_cache.get(&item_id) {
                            Ok(cached.detail.clone())
                        } else {
                            read_full_item(arch, &item_id).map(|doc| {
                                let detail = doc.detail.clone();
                                if arch.last_item_cache.len() > 32 {
                                    arch.last_item_cache.clear();
                                }
                                arch.last_item_cache.insert(item_id, doc);
                                detail
                            })
                        }
                    }
                    None => Err(anyhow::anyhow!("Store không tồn tại hoặc đã đóng")),
                };
                let _ = reply.send(res);
            }
            WorkerRequest::GetAttachment {
                store_id,
                item_id,
                att_id,
                reply,
            } => {
                let res = match archives.get_mut(&store_id) {
                    Some(arch) => {
                        if !arch.last_item_cache.contains_key(&item_id) {
                            match read_full_item(arch, &item_id) {
                                Ok(doc) => {
                                    arch.last_item_cache.insert(item_id.clone(), doc);
                                }
                                Err(e) => {
                                    let _ = reply.send(Err(e));
                                    continue;
                                }
                            }
                        }
                        arch.last_item_cache
                            .get(&item_id)
                            .and_then(|d| d.attachments.get(&att_id))
                            .cloned()
                            .ok_or_else(|| anyhow::anyhow!("Không tìm thấy file đính kèm"))
                    }
                    None => Err(anyhow::anyhow!("Store không tồn tại hoặc đã đóng")),
                };
                let _ = reply.send(res);
            }
            WorkerRequest::GetFullDocument {
                store_id,
                item_id,
                reply,
            } => {
                let res = match archives.get_mut(&store_id) {
                    Some(arch) => {
                        if let Some(cached) = arch.last_item_cache.get(&item_id) {
                            Ok(cached.clone())
                        } else {
                            read_full_item(arch, &item_id)
                        }
                    }
                    None => Err(anyhow::anyhow!("Store không tồn tại hoặc đã đóng")),
                };
                let _ = reply.send(res);
            }
            WorkerRequest::CloseArchive { store_id, reply } => {
                archives.remove(&store_id);
                let _ = reply.send(());
            }
        }
    }
}

fn entry_id_to_hex(entry_id: &EntryId) -> String {
    let bytes: Vec<u8> = entry_id.try_into().unwrap_or_default();
    let mut s = String::with_capacity(bytes.len() * 2);
    for b in bytes {
        s.push_str(&format!("{b:02x}"));
    }
    s
}

fn hex_to_entry_id(hex_str: &str) -> Result<EntryId> {
    if hex_str.len() % 2 != 0 {
        anyhow::bail!("EntryId hex không hợp lệ");
    }
    let mut bytes = Vec::with_capacity(hex_str.len() / 2);
    for i in (0..hex_str.len()).step_by(2) {
        let byte = u8::from_str_radix(&hex_str[i..i + 2], 16)
            .context("Lỗi giải mã hex EntryId")?;
        bytes.push(byte);
    }
    EntryId::try_from(bytes.as_slice()).map_err(|e| anyhow::anyhow!("EntryId không hợp lệ: {e}"))
}

fn handle_open_archive(path: &Path) -> Result<(ArchiveInfo, OpenedArchive)> {
    let concrete = ConcreteStore::open(path)?;
    let store_rc = concrete.as_store();
    let store = store_rc.as_ref();

    let display_name = store
        .properties()
        .display_name()
        .ok()
        .filter(|s| !s.trim().is_empty())
        .unwrap_or_else(|| {
            path.file_name()
                .and_then(|n| n.to_str())
                .unwrap_or("Outlook Data File")
                .to_string()
        });

    let named_props = NamedPropLookup::from_store(store);

    let mut visited = HashSet::new();
    let mut folders = Vec::new();
    if let Ok(ipm_root_id) = store.properties().ipm_sub_tree_entry_id() {
        if let Ok(root_folder) = store.open_folder(&ipm_root_id) {
            folders = build_child_folders(store, root_folder.as_ref(), &mut visited, 0);
        }
    }

    // Fallback: if IPM subtree was empty, walk root hierarchy table
    if folders.is_empty()
        && let Ok(root_ht) = store.root_hierarchy_table()
    {
        folders = build_folders_from_table(store, root_ht.as_ref(), &mut visited, 0);
    }

    let store_id = uuid::Uuid::new_v4().to_string();
    let ext_upper = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("PST")
        .to_ascii_uppercase();
    let file_format = format!("{ext_upper} ({})", concrete.format_label());

    let info = ArchiveInfo {
        store_id,
        display_name,
        file_path: path.display().to_string(),
        file_format,
        folders,
    };

    let opened = OpenedArchive {
        store: concrete,
        named_props,
        file_path: path.to_path_buf(),
        last_item_cache: HashMap::new(),
    };

    Ok((info, opened))
}

fn build_child_folders(
    store: &dyn Store,
    parent: &dyn Folder,
    visited: &mut HashSet<u32>,
    depth: usize,
) -> Vec<FolderNode> {
    if depth > 24 {
        return Vec::new();
    }
    let Some(ht) = parent.hierarchy_table() else {
        return Vec::new();
    };
    build_folders_from_table(store, ht.as_ref(), visited, depth)
}

fn build_folders_from_table(
    store: &dyn Store,
    table: &dyn TableContext,
    visited: &mut HashSet<u32>,
    depth: usize,
) -> Vec<FolderNode> {
    let mut out = Vec::new();
    for row in table.rows_matrix() {
        let raw_nid = u32::from(row.id());
        if !visited.insert(raw_nid) {
            continue;
        }
        let node_id = NodeId::from(raw_nid);
        let Ok(entry_id) = store.properties().make_entry_id(node_id) else {
            continue;
        };
        let Ok(folder) = store.open_folder(&entry_id) else {
            continue;
        };
        let props = folder.properties();
        let name = props
            .display_name()
            .unwrap_or_else(|_| format!("Folder 0x{raw_nid:X}"));
        let container_class = props
            .get(0x3613)
            .and_then(prop_to_string)
            .unwrap_or_else(|| infer_container_class_by_name(&name));
        let kind = OutlookItemKind::from_container_class(&container_class);
        let total_count = props.content_count().unwrap_or(0);
        let unread_count = props.unread_count().unwrap_or(0);

        let children = build_child_folders(store, folder.as_ref(), visited, depth + 1);
        out.push(FolderNode {
            id: entry_id_to_hex(&entry_id),
            name,
            container_class,
            kind,
            total_count,
            unread_count,
            children,
        });
    }
    out
}

fn infer_container_class_by_name(name: &str) -> String {
    let lower = name.to_ascii_lowercase();
    if lower.contains("calendar") || lower.contains("lịch") {
        "IPF.Appointment".to_string()
    } else if lower.contains("contact") || lower.contains("danh bạ") || lower.contains("people") {
        "IPF.Contact".to_string()
    } else if lower.contains("task") || lower.contains("công việc") || lower.contains("to-do") {
        "IPF.Task".to_string()
    } else if lower.contains("note") || lower.contains("ghi chú") {
        "IPF.StickyNote".to_string()
    } else {
        "IPF.Note".to_string()
    }
}

fn read_table_row_props(
    table: &dyn TableContext,
    row: &TableRowData,
    wanted: &[u16],
) -> HashMap<u16, PropertyValue> {
    let mut map = HashMap::new();
    let ctx = table.context();
    let Ok(col_vals) = row.columns(ctx) else {
        return map;
    };
    for (desc, maybe_val) in ctx.columns().iter().zip(col_vals.iter()) {
        if !wanted.contains(&desc.prop_id()) {
            continue;
        }
        let Some(val) = maybe_val else {
            continue;
        };
        let resolved = match val {
            TableRowColumnValue::Small(pv) => Ok(pv.clone()),
            _ => table.read_column(val, desc.prop_type()),
        };
        if let Ok(pv) = resolved {
            map.insert(desc.prop_id(), pv);
        }
    }
    map
}

fn list_folder_items_impl(
    store: &dyn Store,
    folder_id_hex: &str,
    query: Option<&str>,
    kind_filter: Option<OutlookItemKind>,
) -> Result<Vec<ItemSummary>> {
    let folder_entry_id = hex_to_entry_id(folder_id_hex)?;
    let folder = store
        .open_folder(&folder_entry_id)
        .map_err(|e| anyhow::anyhow!("Không mở được thư mục: {e}"))?;
    let Some(contents) = folder.contents_table() else {
        return Ok(Vec::new());
    };

    let folder_class = folder
        .properties()
        .get(0x3613)
        .and_then(prop_to_string)
        .unwrap_or_default();
    let fallback_kind = OutlookItemKind::from_container_class(&folder_class);

    let wanted = [
        0x001A, // PidTagMessageClass
        0x0037, // PidTagSubject
        0x3001, // PidTagDisplayName (contacts)
        0x0C1A, // PidTagSenderName
        0x0E04, // PidTagDisplayTo
        0x0E06, // PidTagMessageDeliveryTime
        0x0039, // PidTagClientSubmitTime
        0x3007, // PidTagCreationTime
        0x3008, // PidTagLastModificationTime
        0x0E07, // PidTagMessageFlags
        0x0E08, // PidTagMessageSize
        0x0017, // PidTagImportance
        0x3A16, // PidTagCompanyName (contacts)
    ];

    let q_lower = query
        .map(|s| s.trim().to_ascii_lowercase())
        .filter(|s| !s.is_empty());

    let mut items = Vec::new();
    for row in contents.rows_matrix() {
        let node_id = NodeId::from(u32::from(row.id()));
        let Ok(entry_id) = store.properties().make_entry_id(node_id) else {
            continue;
        };

        let row_props = read_table_row_props(contents.as_ref(), row, &wanted);

        let message_class = row_props
            .get(&0x001A)
            .and_then(prop_to_string)
            .unwrap_or_default();
        let kind = if message_class.is_empty() {
            fallback_kind
        } else {
            OutlookItemKind::from_message_class(&message_class)
        };

        if let Some(kf) = kind_filter
            && kind != kf
        {
            continue;
        }

        let subject = row_props
            .get(&0x0037)
            .and_then(prop_to_string)
            .filter(|s| !s.trim().is_empty())
            .or_else(|| row_props.get(&0x3001).and_then(prop_to_string))
            .unwrap_or_else(|| "(Không có tiêu đề)".to_string());

        let sender_or_subtitle = match kind {
            OutlookItemKind::Contact => row_props
                .get(&0x3A16)
                .and_then(prop_to_string)
                .unwrap_or_else(|| "Contact".to_string()),
            _ => row_props
                .get(&0x0C1A)
                .and_then(prop_to_string)
                .filter(|s| !s.trim().is_empty())
                .or_else(|| row_props.get(&0x0E04).and_then(prop_to_string))
                .unwrap_or_default(),
        };

        if let Some(q) = &q_lower {
            let hit = subject.to_ascii_lowercase().contains(q)
                || sender_or_subtitle.to_ascii_lowercase().contains(q)
                || message_class.to_ascii_lowercase().contains(q);
            if !hit {
                continue;
            }
        }

        let date_iso = row_props
            .get(&0x0E06)
            .and_then(prop_to_time)
            .or_else(|| row_props.get(&0x0039).and_then(prop_to_time))
            .or_else(|| row_props.get(&0x3007).and_then(prop_to_time))
            .or_else(|| row_props.get(&0x3008).and_then(prop_to_time));

        let flags = row_props.get(&0x0E07).and_then(prop_to_i32).unwrap_or(1);
        let is_read = (flags & 0x01) != 0;
        let has_attachments = (flags & 0x10) != 0;
        let size = row_props.get(&0x0E08).and_then(prop_to_i32).unwrap_or(0);
        let importance = row_props
            .get(&0x0017)
            .and_then(prop_to_i32)
            .unwrap_or(1)
            .clamp(0, 2) as u32;

        let extra_badge = match kind {
            OutlookItemKind::Calendar => "Lịch".to_string(),
            OutlookItemKind::Contact => "Danh bạ".to_string(),
            OutlookItemKind::Task => "Công việc".to_string(),
            OutlookItemKind::Note => "Ghi chú".to_string(),
            _ => String::new(),
        };

        items.push(ItemSummary {
            id: entry_id_to_hex(&entry_id),
            folder_id: folder_id_hex.to_string(),
            kind,
            message_class,
            subject,
            sender_or_subtitle,
            date_iso,
            size,
            has_attachments,
            is_read,
            importance,
            extra_badge,
        });
    }

    // Sort newest first
    items.sort_by(|a, b| b.date_iso.cmp(&a.date_iso));
    Ok(items)
}

fn search_archive_impl(
    store: &dyn Store,
    query: &str,
    kind_filter: Option<OutlookItemKind>,
    limit: usize,
) -> Result<Vec<ItemSummary>> {
    let mut visited = HashSet::new();
    let mut results = Vec::new();
    let mut folders = Vec::new();
    if let Ok(ipm_root_id) = store.properties().ipm_sub_tree_entry_id()
        && let Ok(root_folder) = store.open_folder(&ipm_root_id)
    {
        folders = build_child_folders(store, root_folder.as_ref(), &mut visited, 0);
    }

    fn walk(
        store: &dyn Store,
        nodes: &[FolderNode],
        query: &str,
        kind_filter: Option<OutlookItemKind>,
        limit: usize,
        out: &mut Vec<ItemSummary>,
    ) {
        for f in nodes {
            if out.len() >= limit {
                return;
            }
            if f.total_count > 0
                && let Ok(mut hits) =
                    list_folder_items_impl(store, &f.id, Some(query), kind_filter)
            {
                let remaining = limit.saturating_sub(out.len());
                hits.truncate(remaining);
                out.extend(hits);
            }
            walk(store, &f.children, query, kind_filter, limit, out);
        }
    }

    walk(store, &folders, query, kind_filter, limit, &mut results);
    results.sort_by(|a, b| b.date_iso.cmp(&a.date_iso));
    Ok(results)
}

fn read_full_item(arch: &OpenedArchive, item_id_hex: &str) -> Result<ParsedDocument> {
    let entry_id = hex_to_entry_id(item_id_hex)?;
    match &arch.store {
        ConcreteStore::Unicode(store, _) => {
            let msg = UnicodeMessage::read(store.clone(), &entry_id, None)
                .map_err(|e| anyhow::anyhow!("Không đọc được mục Unicode MAPI: {e}"))?;
            let attachments = read_unicode_attachments(msg.clone());
            build_parsed_doc_from_message(
                msg.as_ref(),
                item_id_hex,
                &arch.named_props,
                &arch.file_path,
                attachments,
            )
        }
        ConcreteStore::Ansi(store, _) => {
            let msg = AnsiMessage::read(store.clone(), &entry_id, None)
                .map_err(|e| anyhow::anyhow!("Không đọc được mục ANSI MAPI: {e}"))?;
            let attachments = read_ansi_attachments(msg.clone());
            build_parsed_doc_from_message(
                msg.as_ref(),
                item_id_hex,
                &arch.named_props,
                &arch.file_path,
                attachments,
            )
        }
    }
}

fn read_unicode_attachments(msg: Rc<UnicodeMessage>) -> Vec<AttachmentData> {
    let mut out = Vec::new();
    let Some(att_table) = msg.attachment_table() else {
        return out;
    };
    for (idx, row) in att_table.rows_matrix().enumerate() {
        let sub_node = NodeId::from(u32::from(row.id()));
        if let Ok(att) = UnicodeAttachment::read(msg.clone(), sub_node, None) {
            out.push(convert_pst_attachment(idx, att.as_ref()));
        }
    }
    out
}

fn read_ansi_attachments(msg: Rc<AnsiMessage>) -> Vec<AttachmentData> {
    let mut out = Vec::new();
    let Some(att_table) = msg.attachment_table() else {
        return out;
    };
    for (idx, row) in att_table.rows_matrix().enumerate() {
        let sub_node = NodeId::from(u32::from(row.id()));
        if let Ok(att) = AnsiAttachment::read(msg.clone(), sub_node, None) {
            out.push(convert_pst_attachment(idx, att.as_ref()));
        }
    }
    out
}

fn convert_pst_attachment(idx: usize, att: &dyn Attachment) -> AttachmentData {
    let props = att.properties();
    let att_id = format!("att_{idx}");

    let long_name = props.get(0x3707).and_then(prop_to_string).unwrap_or_default();
    let short_name = props.get(0x3704).and_then(prop_to_string).unwrap_or_default();
    let display_name = props.get(0x3001).and_then(prop_to_string).unwrap_or_default();
    let ext = props.get(0x3703).and_then(prop_to_string).unwrap_or_default();

    let filename = if !long_name.is_empty() {
        long_name
    } else if !short_name.is_empty() {
        short_name
    } else if !display_name.is_empty() {
        display_name
    } else {
        format!("attachment_{}{}", idx + 1, ext)
    };

    let mime_raw = props.get(0x370E).and_then(prop_to_string).unwrap_or_default();
    let mime_type = if mime_raw.is_empty() {
        guess_mime_from_filename(&filename).to_string()
    } else {
        mime_raw
    };

    let content_id = props
        .get(0x3712)
        .and_then(prop_to_string)
        .map(|s| s.trim().trim_start_matches('<').trim_end_matches('>').to_string())
        .filter(|s| !s.is_empty());

    let mut bytes = Vec::new();
    let mut embedded_doc = None;
    let mut is_embedded_message = false;

    match att.data() {
        Some(PstAttData::Binary(bin)) => {
            bytes = bin.buffer().to_vec();
        }
        Some(PstAttData::Message(nested_msg)) => {
            is_embedded_message = true;
            let empty_lookup = NamedPropLookup::default();
            if let Ok(doc) = build_parsed_doc_from_message(
                nested_msg.as_ref(),
                &format!("embedded_{idx}"),
                &empty_lookup,
                Path::new("embedded.msg"),
                Vec::new(),
            ) {
                embedded_doc = Some(Box::new(doc));
            }
        }
        None => {
            if let Some(PropertyValue::Binary(bin)) = props.get(0x3701) {
                bytes = bin.buffer().to_vec();
            }
        }
    }

    let size = if !bytes.is_empty() {
        bytes.len()
    } else {
        props.attachment_size().unwrap_or(0).max(0) as usize
    };

    let meta = AttachmentMeta {
        id: att_id,
        filename,
        mime_type,
        size,
        content_id: content_id.clone(),
        is_inline: content_id.is_some(),
        is_embedded_message,
    };

    AttachmentData {
        meta,
        bytes,
        embedded_doc,
    }
}

fn read_recipients(msg: &dyn Message) -> (Vec<PersonAddress>, Vec<PersonAddress>, Vec<PersonAddress>) {
    let mut to = Vec::new();
    let mut cc = Vec::new();
    let mut bcc = Vec::new();

    let Some(table) = msg.recipient_table() else {
        return (to, cc, bcc);
    };
    let wanted = [
        0x0C15, // PidTagRecipientType (1=To, 2=Cc, 3=Bcc)
        0x3001, // PidTagDisplayName
        0x39FE, // PidTagSmtpAddress
        0x3003, // PidTagEmailAddress
    ];

    for row in table.rows_matrix() {
        let rp = read_table_row_props(table.as_ref(), row, &wanted);
        let name = rp.get(&0x3001).and_then(prop_to_string).unwrap_or_default();
        let email = rp
            .get(&0x39FE)
            .and_then(prop_to_string)
            .filter(|s| !s.is_empty())
            .or_else(|| rp.get(&0x3003).and_then(prop_to_string))
            .unwrap_or_default();
        if name.is_empty() && email.is_empty() {
            continue;
        }
        let person = PersonAddress { name, email };
        match rp.get(&0x0C15).and_then(prop_to_i32).unwrap_or(1) {
            2 => cc.push(person),
            3 => bcc.push(person),
            _ => to.push(person),
        }
    }

    (to, cc, bcc)
}

fn build_parsed_doc_from_message(
    msg: &dyn Message,
    item_id: &str,
    named: &NamedPropLookup,
    file_path: &Path,
    att_list: Vec<AttachmentData>,
) -> Result<ParsedDocument> {
    let props = msg.properties();
    let codepage = props
        .get(0x3FDE)
        .and_then(prop_to_i32)
        .map(|c| c as u32);

    let message_class = props
        .message_class()
        .unwrap_or_else(|_| "IPM.Note".to_string());
    let kind = OutlookItemKind::from_message_class(&message_class);

    let mut attachments_map = HashMap::new();
    let mut attachments_meta = Vec::new();
    for att in att_list {
        attachments_meta.push(att.meta.clone());
        attachments_map.insert(att.meta.id.clone(), att);
    }

    // Body extraction: HTML (0x1013) -> Compressed RTF (0x1009) -> Plain Text (0x1000)
    let mut body_html = props.get(0x1013).and_then(|v| match v {
        PropertyValue::Binary(b) => {
            let s = decode_codepage_bytes(b.buffer(), codepage);
            if s.trim().is_empty() { None } else { Some(s) }
        }
        PropertyValue::Unicode(u) => {
            let s = u.to_string();
            if s.trim().is_empty() { None } else { Some(s) }
        }
        PropertyValue::String8(s8) => {
            let s = decode_codepage_bytes(s8.buffer(), codepage);
            if s.trim().is_empty() { None } else { Some(s) }
        }
        _ => None,
    });

    let mut body_text = props.get(0x1000).and_then(|v| prop_to_string_cp(v, codepage));

    if body_html.is_none()
        && let Some(PropertyValue::Binary(rtf_bin)) = props.get(0x1009)
    {
        let (rtf_html, rtf_plain) = decompress_and_extract_rtf(rtf_bin.buffer());
        if body_html.is_none() {
            body_html = rtf_html;
        }
        if body_text.is_none() {
            body_text = rtf_plain;
        }
    }

    let body_html = body_html.map(|h| rewrite_cid_to_data_uri(&h, &attachments_map));

    let headers_raw = props
        .get(0x007D)
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_default();

    let (to, cc, bcc) = read_recipients(msg);

    let sender_name = props
        .get(0x0C1A)
        .or_else(|| props.get(0x0042))
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_default();
    let sender_email = props
        .get(0x5D01)
        .or_else(|| props.get(0x0C1F))
        .or_else(|| props.get(0x0065))
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_default();

    let created_at = props.creation_time().ok().and_then(filetime_to_iso);
    let modified_at = props.last_modification_time().ok().and_then(filetime_to_iso);
    let delivered_at = props.get(0x0E06).and_then(prop_to_time);
    let submitted_at = props.get(0x0039).and_then(prop_to_time);
    let message_id = props
        .get(0x1035)
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_default();
    let flags = props.message_flags().unwrap_or(1);
    let importance = props
        .get(0x0017)
        .and_then(prop_to_i32)
        .unwrap_or(1)
        .clamp(0, 2) as u32;

    let calendar = if kind == OutlookItemKind::Calendar {
        Some(extract_pst_calendar(
            props,
            named,
            codepage,
            PersonAddress {
                name: sender_name.clone(),
                email: sender_email.clone(),
            },
            to.clone(),
            cc.clone(),
        ))
    } else {
        None
    };

    let contact = if kind == OutlookItemKind::Contact {
        Some(extract_pst_contact(props, named, codepage))
    } else {
        None
    };

    let task_note = if matches!(kind, OutlookItemKind::Task | OutlookItemKind::Note) {
        Some(extract_pst_task_note(props, named, importance))
    } else {
        None
    };

    let subject = props
        .get(0x0037)
        .and_then(|v| prop_to_string_cp(v, codepage))
        .filter(|s| !s.trim().is_empty())
        .or_else(|| {
            contact
                .as_ref()
                .map(|c| c.full_name.clone())
                .filter(|s| !s.trim().is_empty())
        })
        .or_else(|| props.get(0x3001).and_then(|v| prop_to_string_cp(v, codepage)))
        .unwrap_or_else(|| "(Không có tiêu đề)".to_string());

    let ext_upper = file_path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("PST")
        .to_ascii_uppercase();

    let detail = OutlookItemDetail {
        id: item_id.to_string(),
        source_format: ext_upper,
        kind,
        message_class,
        subject,
        body_html,
        body_text,
        headers_raw,
        created_at,
        modified_at,
        attachments: attachments_meta,
        mail: Some(MailFields {
            from: PersonAddress {
                name: sender_name,
                email: sender_email,
            },
            to,
            cc,
            bcc,
            reply_to: String::new(),
            delivered_at,
            submitted_at,
            message_id,
            importance,
            is_read: (flags & 0x01) != 0,
        }),
        calendar,
        contact,
        task_note,
    };

    Ok(ParsedDocument {
        detail,
        attachments: attachments_map,
    })
}

fn get_named_prop<'a>(
    props: &'a MessageProperties,
    named: &NamedPropLookup,
    guid_tag: u32,
    lid: u32,
) -> Option<&'a PropertyValue> {
    let pid = named.prop_id(guid_tag, lid)?;
    props.get(pid)
}

fn extract_pst_calendar(
    props: &MessageProperties,
    named: &NamedPropLookup,
    codepage: Option<u32>,
    organizer: PersonAddress,
    required_attendees: Vec<PersonAddress>,
    optional_attendees: Vec<PersonAddress>,
) -> CalendarFields {
    let location = get_named_prop(props, named, 0x00062002, 0x8208)
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_default();
    let start_time = get_named_prop(props, named, 0x00062002, 0x820D)
        .or_else(|| get_named_prop(props, named, 0x00062008, 0x8516))
        .and_then(prop_to_time);
    let end_time = get_named_prop(props, named, 0x00062002, 0x820E)
        .or_else(|| get_named_prop(props, named, 0x00062008, 0x8517))
        .and_then(prop_to_time);
    let is_all_day = get_named_prop(props, named, 0x00062002, 0x8215)
        .and_then(prop_to_bool)
        .unwrap_or(false);
    let recurrence_summary = get_named_prop(props, named, 0x00062002, 0x8232)
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_default();
    let busy_status = get_named_prop(props, named, 0x00062002, 0x8205)
        .and_then(prop_to_i32)
        .map(|c| busy_status_label(c).to_string())
        .unwrap_or_default();

    CalendarFields {
        location,
        start_time,
        end_time,
        is_all_day,
        organizer,
        required_attendees,
        optional_attendees,
        recurrence_summary,
        busy_status,
    }
}

fn extract_pst_contact(
    props: &MessageProperties,
    named: &NamedPropLookup,
    codepage: Option<u32>,
) -> ContactFields {
    let s = |pid: u16| -> String {
        props
            .get(pid)
            .and_then(|v| prop_to_string_cp(v, codepage))
            .unwrap_or_default()
    };

    let full_name = {
        let dn = s(0x3001);
        if !dn.is_empty() {
            dn
        } else {
            get_named_prop(props, named, 0x00062004, 0x8005)
                .and_then(|v| prop_to_string_cp(v, codepage))
                .unwrap_or_default()
        }
    };

    let mut emails = Vec::new();
    for (label, lid) in [("Email 1", 0x8083u32), ("Email 2", 0x8093), ("Email 3", 0x80A3)] {
        if let Some(val) = get_named_prop(props, named, 0x00062004, lid)
            .and_then(|v| prop_to_string_cp(v, codepage))
            .filter(|x| !x.trim().is_empty())
        {
            emails.push(LabeledValue {
                label: label.to_string(),
                value: val,
            });
        }
    }

    let mut phones = Vec::new();
    for (label, pid) in [
        ("Business", 0x3A08u16),
        ("Mobile", 0x3A1C),
        ("Home", 0x3A09),
        ("Primary", 0x3A1A),
        ("Business 2", 0x3A1B),
        ("Fax", 0x3A24),
    ] {
        let val = s(pid);
        if !val.trim().is_empty() {
            phones.push(LabeledValue {
                label: label.to_string(),
                value: val,
            });
        }
    }

    let business_address = get_named_prop(props, named, 0x00062004, 0x801B)
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_else(|| {
            [s(0x3A29), s(0x3A27), s(0x3A28), s(0x3A26)]
                .into_iter()
                .filter(|x| !x.is_empty())
                .collect::<Vec<_>>()
                .join(", ")
        });
    let home_address = get_named_prop(props, named, 0x00062004, 0x801A)
        .and_then(|v| prop_to_string_cp(v, codepage))
        .unwrap_or_default();

    ContactFields {
        full_name,
        given_name: s(0x3A06),
        surname: s(0x3A11),
        company: s(0x3A16),
        job_title: s(0x3A17),
        department: s(0x3A18),
        emails,
        phones,
        business_address,
        home_address,
        birthday: props.get(0x3A42).and_then(prop_to_time),
        webpage: s(0x3A2B),
    }
}

fn extract_pst_task_note(
    props: &MessageProperties,
    named: &NamedPropLookup,
    importance: u32,
) -> TaskNoteFields {
    let status_code = get_named_prop(props, named, 0x00062003, 0x8101)
        .and_then(prop_to_i32)
        .unwrap_or(0);
    let percent_complete = get_named_prop(props, named, 0x00062003, 0x8102).and_then(|v| match v {
        PropertyValue::Floating64(f) => Some((*f * 100.0).clamp(0.0, 100.0)),
        PropertyValue::Floating32(f) => Some((*f as f64 * 100.0).clamp(0.0, 100.0)),
        _ => None,
    });
    let start_date = get_named_prop(props, named, 0x00062003, 0x8104).and_then(prop_to_time);
    let due_date = get_named_prop(props, named, 0x00062003, 0x8105).and_then(prop_to_time);
    let is_complete = get_named_prop(props, named, 0x00062003, 0x811C)
        .and_then(prop_to_bool)
        .unwrap_or(status_code == 2);
    let note_color = get_named_prop(props, named, 0x0006200E, 0x8B00)
        .and_then(prop_to_i32)
        .map(|c| sticky_note_color_label(c).to_string())
        .unwrap_or_else(|| "Yellow".to_string());

    let priority = match importance {
        2 => "High".to_string(),
        0 => "Low".to_string(),
        _ => "Normal".to_string(),
    };

    TaskNoteFields {
        status_label: task_status_label(status_code).to_string(),
        percent_complete,
        start_date,
        due_date,
        is_complete,
        priority,
        note_color,
    }
}

fn prop_to_string(v: &PropertyValue) -> Option<String> {
    prop_to_string_cp(v, None)
}

fn prop_to_string_cp(v: &PropertyValue, codepage: Option<u32>) -> Option<String> {
    match v {
        PropertyValue::Unicode(u) => Some(u.to_string().trim_end_matches('\0').to_string()),
        PropertyValue::String8(s) => Some(decode_codepage_bytes(s.buffer(), codepage)),
        _ => None,
    }
}

fn prop_to_i32(v: &PropertyValue) -> Option<i32> {
    match v {
        PropertyValue::Integer32(n) => Some(*n),
        PropertyValue::Integer16(n) => Some(i32::from(*n)),
        PropertyValue::Integer64(n) => i32::try_from(*n).ok(),
        _ => None,
    }
}

fn prop_to_bool(v: &PropertyValue) -> Option<bool> {
    match v {
        PropertyValue::Boolean(b) => Some(*b),
        PropertyValue::Integer32(n) => Some(*n != 0),
        _ => None,
    }
}

fn prop_to_time(v: &PropertyValue) -> Option<String> {
    match v {
        PropertyValue::Time(ticks) => filetime_to_iso(*ticks),
        _ => None,
    }
}
