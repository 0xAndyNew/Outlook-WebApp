#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use outlook_web::models::{
    ArchiveInfo, LocalTabSummary, OutlookItemKind, ParsedDocument, TabKind,
};
use outlook_web::notifications;
use outlook_web::parsers::mapi_props::{export_item_to_eml, export_item_to_ics, export_item_to_vcf};
use outlook_web::parsers::pst_worker::PstWorkerHandle;
use outlook_web::parsers::{FileFormat, detect_format_from_path, parse_single_file};
use outlook_web::single_instance::{self, InstanceState, app_data_dir};
use outlook_web::ui;
use outlook_web::windows_integration;

use serde::Deserialize;
use std::path::{Path, PathBuf};
use tao::dpi::{LogicalPosition, LogicalSize, PhysicalSize};
use tao::event::{Event, WindowEvent};
use tao::event_loop::{ControlFlow, EventLoopBuilder, EventLoopProxy};
#[cfg(windows)]
use tao::platform::windows::WindowBuilderExtWindows;
use tao::window::{Icon, ResizeDirection, WindowBuilder};
use tray_icon::menu::{Menu, MenuEvent, MenuId, MenuItem, PredefinedMenuItem};
use tray_icon::{MouseButton, MouseButtonState, TrayIconBuilder, TrayIconEvent};
use wry::{DragDropEvent, NewWindowResponse, Rect, WebContext, WebView, WebViewBuilder};

const TOPBAR_HEIGHT: f64 = 34.0;
const RESIZE_BORDER: f64 = 4.0;
const OFFICE365_URL: &str = "https://outlook.office.com/mail/";
const OUTLOOK_LIVE_URL: &str = "https://outlook.live.com/mail/";

#[derive(Debug, Deserialize)]
#[serde(tag = "cmd", rename_all = "snake_case")]
enum IpcCommand {
    TopbarReady,
    ReaderReady,
    SelectTab {
        tab_id: String,
    },
    CloseTab {
        tab_id: String,
    },
    SwitchMs365Portal {
        portal: String,
    },
    ReloadMs365,
    OpenFileDialog,
    WinDrag,
    WinResizeNorth,
    WinMinimize,
    WinToggleMaximize,
    WinClose,
    PstListFolder {
        tab_id: String,
        folder_id: String,
        query: Option<String>,
        kind_filter: Option<OutlookItemKind>,
    },
    PstSearchArchive {
        tab_id: String,
        query: String,
        kind_filter: Option<OutlookItemKind>,
    },
    PstGetItem {
        tab_id: String,
        item_id: String,
    },
    SaveAttachment {
        tab_id: String,
        item_id: Option<String>,
        att_id: String,
    },
    OpenEmbeddedAttachment {
        tab_id: String,
        item_id: Option<String>,
        att_id: String,
    },
    ExportItem {
        tab_id: String,
        item_id: Option<String>,
        format: String,
    },
}

#[derive(Debug, Deserialize)]
#[serde(tag = "cmd", rename_all = "snake_case")]
enum Ms365WebIpc {
    Ms365Notify {
        title: String,
        #[serde(default)]
        subject: String,
        #[serde(default)]
        body: String,
    },
}

enum UserEvent {
    Ipc(IpcCommand),
    OpenFiles(Vec<PathBuf>),
    TrayIcon(TrayIconEvent),
    TrayMenu(MenuEvent),
    NativeNotification {
        title: String,
        subject: String,
        body: String,
    },
    FocusFromNotification,
}

enum OpenTabData {
    SingleFile(ParsedDocument),
    Archive(ArchiveInfo),
}

struct OpenTab {
    summary: LocalTabSummary,
    data: OpenTabData,
}

struct AppState {
    active_tab: String, // "ms365" | tab_id
    ms365_portal: String,
    tabs: Vec<OpenTab>,
    pst_worker: PstWorkerHandle,
    reader_ready: bool,
    pending_files: Vec<PathBuf>,
}

impl AppState {
    fn new(initial_files: Vec<PathBuf>) -> Self {
        Self {
            active_tab: "ms365".to_string(),
            ms365_portal: "office365".to_string(),
            tabs: Vec::new(),
            pst_worker: PstWorkerHandle::spawn(),
            reader_ready: false,
            pending_files: initial_files,
        }
    }

    fn find_tab(&self, tab_id: &str) -> Option<&OpenTab> {
        self.tabs.iter().find(|t| t.summary.tab_id == tab_id)
    }
}

fn is_supported_outlook_file(path: &Path) -> bool {
    path.extension()
        .and_then(|e| e.to_str())
        .map(|s| matches!(s.to_ascii_lowercase().as_str(), "msg" | "eml" | "pst" | "ost"))
        .unwrap_or(false)
}

fn is_microsoft_internal_url(url: &str) -> bool {
    let low = url.to_ascii_lowercase();
    if low.starts_with("about:") || low.starts_with("blob:") || low.starts_with("javascript:") {
        return true;
    }
    let hosts = [
        "outlook.office.com",
        "outlook.office365.com",
        "outlook.live.com",
        "outlook.cloud.microsoft",
        "login.microsoftonline.com",
        "login.live.com",
        "login.microsoft.com",
        "account.microsoft.com",
        "account.live.com",
        "aadcdn.msauth.net",
        "m365.cloud.microsoft",
        "www.office.com",
        "office.com",
    ];
    hosts.iter().any(|h| low.contains(h))
}

fn load_window_icon() -> Option<Icon> {
    Icon::from_rgba(ui::ICON_32_RGBA.to_vec(), 32, 32).ok()
}

fn load_taskbar_icon() -> Option<Icon> {
    Icon::from_rgba(ui::ICON_128_RGBA.to_vec(), 128, 128).ok()
}

fn calc_bounds(inner_size: PhysicalSize<u32>, scale_factor: f64, is_maximized: bool) -> (Rect, Rect) {
    let logical_w = (inner_size.width as f64 / scale_factor).max(320.0);
    let logical_h = (inner_size.height as f64 / scale_factor).max(240.0);
    // Leave a 4px inset on left/right/bottom when windowed so native Windows edge resize works cleanly
    let edge = if is_maximized { 0.0 } else { RESIZE_BORDER };
    let usable_w = (logical_w - edge * 2.0).max(300.0);
    let content_h = (logical_h - TOPBAR_HEIGHT - edge).max(100.0);

    let topbar_rect = Rect {
        position: LogicalPosition::new(edge, 0.0).into(),
        size: LogicalSize::new(usable_w, TOPBAR_HEIGHT).into(),
    };
    let content_rect = Rect {
        position: LogicalPosition::new(edge, TOPBAR_HEIGHT).into(),
        size: LogicalSize::new(usable_w, content_h).into(),
    };
    (topbar_rect, content_rect)
}

fn sync_topbar(topbar_wv: &WebView, state: &AppState, is_maximized: bool) {
    let payload = serde_json::json!({
        "activeTab": state.active_tab,
        "tabs": state.tabs.iter().map(|t| &t.summary).collect::<Vec<_>>(),
        "ms365Portal": state.ms365_portal,
        "isMaximized": is_maximized,
    });
    let js = format!(
        "window.__updateTopBar && window.__updateTopBar({});",
        payload
    );
    let _ = topbar_wv.evaluate_script(&js);
}

fn push_toast(reader_wv: &WebView, message: &str, is_error: bool) {
    let msg_json = serde_json::to_string(message).unwrap_or_else(|_| "\"\"".to_string());
    let js = format!(
        "window.__showToast && window.__showToast({}, {});",
        msg_json, is_error
    );
    let _ = reader_wv.evaluate_script(&js);
}

fn show_active_view(
    window: &tao::window::Window,
    ms365_wv: &WebView,
    reader_wv: &WebView,
    topbar_wv: &WebView,
    state: &AppState,
) {
    sync_topbar(topbar_wv, state, window.is_maximized());
    if state.active_tab == "ms365" {
        let _ = reader_wv.set_visible(false);
        let _ = ms365_wv.set_visible(true);
        return;
    }

    let _ = ms365_wv.set_visible(false);
    let _ = reader_wv.set_visible(true);

    if let Some(tab) = state.find_tab(&state.active_tab) {
        let tab_id_json = serde_json::to_string(&tab.summary.tab_id).unwrap();
        match &tab.data {
            OpenTabData::SingleFile(doc) => {
                if let Ok(detail_json) = serde_json::to_string(&doc.detail) {
                    let _ = reader_wv.evaluate_script(&format!(
                        "window.__showSingleFile && window.__showSingleFile({}, {});",
                        tab_id_json, detail_json
                    ));
                }
            }
            OpenTabData::Archive(arch) => {
                if let Ok(arch_json) = serde_json::to_string(arch) {
                    let _ = reader_wv.evaluate_script(&format!(
                        "window.__showArchive && window.__showArchive({}, {});",
                        tab_id_json, arch_json
                    ));
                }
            }
        }
    } else {
        let _ = reader_wv.evaluate_script("window.__showEmpty && window.__showEmpty();");
    }
}

fn open_paths_in_app(
    paths: Vec<PathBuf>,
    state: &mut AppState,
    window: &tao::window::Window,
    ms365_wv: &WebView,
    reader_wv: &WebView,
    topbar_wv: &WebView,
) {
    let mut last_opened_tab: Option<String> = None;

    for path in paths {
        if !path.exists() {
            push_toast(reader_wv, &format!("Không tìm thấy file: {}", path.display()), true);
            continue;
        }

        // Reuse existing tab if the exact same file path is already open
        let canonical_str = path.display().to_string();
        if let Some(existing) = state
            .tabs
            .iter()
            .find(|t| t.summary.file_path.eq_ignore_ascii_case(&canonical_str))
        {
            last_opened_tab = Some(existing.summary.tab_id.clone());
            continue;
        }

        let format = match detect_format_from_path(&path) {
            Ok(f) => f,
            Err(e) => {
                push_toast(reader_wv, &format!("Lỗi mở file: {e}"), true);
                continue;
            }
        };

        let ext = path
            .extension()
            .and_then(|e| e.to_str())
            .unwrap_or(match format {
                FileFormat::PstOst => "pst",
                FileFormat::Msg => "msg",
                FileFormat::Eml => "eml",
            })
            .to_ascii_lowercase();

        let fallback_title = path
            .file_name()
            .and_then(|n| n.to_str())
            .unwrap_or("File")
            .to_string();

        match format {
            FileFormat::PstOst => match state.pst_worker.open_archive(path.clone()) {
                Ok(arch) => {
                    let tab_id = format!("tab_{}", uuid::Uuid::new_v4().simple());
                    let title = if arch.display_name.trim().is_empty() {
                        fallback_title
                    } else {
                        arch.display_name.clone()
                    };
                    state.tabs.push(OpenTab {
                        summary: LocalTabSummary {
                            tab_id: tab_id.clone(),
                            title,
                            file_path: canonical_str,
                            extension: ext,
                            kind: TabKind::Archive,
                        },
                        data: OpenTabData::Archive(arch),
                    });
                    last_opened_tab = Some(tab_id);
                }
                Err(e) => {
                    state.active_tab = state
                        .tabs
                        .last()
                        .map(|t| t.summary.tab_id.clone())
                        .unwrap_or_else(|| "empty".to_string());
                    show_active_view(window, ms365_wv, reader_wv, topbar_wv, state);
                    push_toast(reader_wv, &format!("Không đọc được file PST/OST: {e}"), true);
                }
            },
            FileFormat::Msg | FileFormat::Eml => match parse_single_file(&path) {
                Ok(doc) => {
                    let tab_id = format!("tab_{}", uuid::Uuid::new_v4().simple());
                    let title = if !doc.detail.subject.trim().is_empty()
                        && doc.detail.subject != "(Không có tiêu đề)"
                    {
                        doc.detail.subject.clone()
                    } else {
                        fallback_title
                    };
                    state.tabs.push(OpenTab {
                        summary: LocalTabSummary {
                            tab_id: tab_id.clone(),
                            title,
                            file_path: canonical_str,
                            extension: ext,
                            kind: TabKind::SingleFile,
                        },
                        data: OpenTabData::SingleFile(doc),
                    });
                    last_opened_tab = Some(tab_id);
                }
                Err(e) => {
                    push_toast(reader_wv, &format!("Không đọc được file: {e}"), true);
                }
            },
        }
    }

    if let Some(tab_id) = last_opened_tab {
        state.active_tab = tab_id;
        show_active_view(window, ms365_wv, reader_wv, topbar_wv, state);
    } else {
        sync_topbar(topbar_wv, state, window.is_maximized());
    }
}

fn attach_ipc_handler(proxy: EventLoopProxy<UserEvent>) -> impl Fn(http::Request<String>) + 'static {
    move |req: http::Request<String>| {
        if let Ok(cmd) = serde_json::from_str::<IpcCommand>(req.body()) {
            let _ = proxy.send_event(UserEvent::Ipc(cmd));
        }
    }
}

fn build_local_protocol_handler(
) -> impl Fn(wry::WebViewId, http::Request<Vec<u8>>) -> http::Response<std::borrow::Cow<'static, [u8]>>
+ 'static {
    move |_id, req| {
        let path = req.uri().path();
        let (mime, bytes) = ui::serve_asset(path);
        http::Response::builder()
            .header("Content-Type", mime)
            .header("Cache-Control", "no-store")
            .body(std::borrow::Cow::Borrowed(bytes))
            .unwrap()
    }
}

const MS365_HIDE_LEFT_RAIL_JS: &str = r#"
(function() {
  const OUTLOOK_HOSTS = [
    'outlook.office.com',
    'outlook.office365.com',
    'outlook.live.com',
    'outlook.cloud.microsoft'
  ];
  if (!OUTLOOK_HOSTS.some(h => location.hostname === h || location.hostname.endsWith('.' + h))) {
    return;
  }

  // ---- 1. Native Windows Toast Notification Bridge (Rich Email Summary ONLY: Sender + Subject + Preview) ----
  const recentNotifies = new Map();

  function cleanText(s, maxLen) {
    return String(s || '')
      .replace(/[\uE000-\uF8FF]/g, '') // strip Fluent Private Use Area icon font glyphs
      .replace(/[\r\n\t]+/g, ' ')
      .replace(/\s{2,}/g, ' ')
      .trim()
      .slice(0, maxLen);
  }

  function postNativeNotify(title, subject, body) {
    const t = cleanText(title || '', 140);
    let sub = cleanText(subject || '', 180);
    let b = cleanText(body || '', 260);
    if (sub && b && b.toLowerCase() === sub.toLowerCase()) b = '';
    if (!t && !sub && !b) return;

    // Strong 15-second deduplication by Sender + Subject so Layer 0 (JSON), Layer 1 (Notification),
    // and Layer 2 (DOM) never fire twice for the same incoming email!
    const now = Date.now();
    const dedupKey = (t + '|' + (sub || b.slice(0, 60))).toLowerCase();
    const prevAt = recentNotifies.get(dedupKey);
    if (prevAt && (now - prevAt) < 15000) return;
    recentNotifies.set(dedupKey, now);
    if (recentNotifies.size > 100) {
      for (const [k, ts] of recentNotifies) {
        if (now - ts > 30000) recentNotifies.delete(k);
      }
    }

    try {
      const payload = JSON.stringify({
        cmd: 'ms365_notify',
        title: t || 'OutlookWeb',
        subject: sub,
        body: b
      });
      if (window.ipc && window.ipc.postMessage) {
        window.ipc.postMessage(payload);
      } else if (window.chrome && window.chrome.webview && window.chrome.webview.postMessage) {
        window.chrome.webview.postMessage(payload);
      }
    } catch (_) {}
  }

  // Folders that must NEVER trigger new-email notifications (Deleted Items, Junk, Drafts, Sent...)
  const EXCLUDED_FOLDER_KEYWORDS = [
    'deleted', 'deleteditems', 'mục đã xóa', 'đã xóa', 'thùng rác', 'trash', 'recoverable',
    'junk', 'junkemail', 'spam', 'email rác', 'thư rác',
    'draft', 'drafts', 'bản nháp', 'thư nháp',
    'sent', 'sentitems', 'đã gửi', 'mục đã gửi',
    'outbox', 'hộp thư đi', 'archive', 'lưu trữ', 'conversation history'
  ];

  function isExcludedFolderName(name) {
    const low = String(name || '').toLowerCase().trim();
    if (!low) return false;
    return EXCLUDED_FOLDER_KEYWORDS.some(kw => low === kw || low.includes(kw));
  }

  function isViewingExcludedFolder() {
    const pathLow = (location.pathname + location.search).toLowerCase();
    if (/\/(deleteditems|junkemail|drafts|sentitems|outbox|archive|recoverableitems)/i.test(pathLow)) {
      return true;
    }
    const sel = document.querySelector('[role="treeitem"][aria-selected="true"]');
    if (sel) {
      const label = (
        sel.getAttribute('data-folder-name') ||
        sel.getAttribute('title') ||
        sel.getAttribute('aria-label') ||
        (sel.innerText || '').split('\n')[0] ||
        ''
      );
      if (isExcludedFolderName(label)) return true;
    }
    return false;
  }

  // Track recent Delete or UI navigation/filter clicks so moving/filtering/switching tabs never notifies
  let lastDeleteActionAt = 0;
  let lastUiNavClickAt = 0;
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Delete' || e.key === 'Backspace') lastDeleteActionAt = Date.now();
  }, true);
  window.addEventListener('click', (e) => {
    try {
      const btn = e.target && e.target.closest ? e.target.closest('button, [role="menuitem"], [role="treeitem"], [role="tab"]') : null;
      if (!btn) return;
      const role = (btn.getAttribute('role') || '').toLowerCase();
      const lbl = ((btn.getAttribute('aria-label') || btn.getAttribute('title') || btn.textContent || '')).toLowerCase();
      if (lbl.includes('delete') || lbl.includes('xóa') || lbl.includes('junk') || lbl.includes('spam') || lbl.includes('archive')) {
        lastDeleteActionAt = Date.now();
      }
      if (
        role === 'treeitem' ||
        role === 'tab' ||
        lbl.includes('focused') ||
        lbl.includes('other') ||
        lbl.includes('filter') ||
        lbl.includes('unread') ||
        lbl.includes('chưa đọc') ||
        lbl.includes('bộ lọc') ||
        lbl.includes('search')
      ) {
        lastUiNavClickAt = Date.now();
      }
    } catch (_) {}
  }, true);

  // Layer 0 (Passive Read-Only Network/Push Summary Extractor):
  // STRICTLY notifies ONLY for genuinely newly-arrived emails received AFTER OutlookWeb launched
  // and within the last 90 seconds (never existing/older unread emails!).
  const appStartedAt = Date.now();
  const seenNetIds = new Set();
  const excludedFolderIds = new Set();
  const netWarmupUntil = appStartedAt + 7000;
  const MAX_NEW_AGE_MS = 90 * 1000; // strictly <= 90 seconds old
  let highestSeenTs = appStartedAt - 10000;

  function rememberNetId(id) {
    seenNetIds.add(id);
    if (seenNetIds.size > 2500) {
      // Evict oldest 500 entries (FIFO) instead of clearing everything
      let n = 0;
      for (const k of seenNetIds) {
        seenNetIds.delete(k);
        if (++n >= 500) break;
      }
    }
  }

  function extractSenderName(obj) {
    if (!obj || typeof obj !== 'object') return '';
    if (typeof obj.From === 'string') return obj.From;
    if (obj.From && obj.From.Mailbox && obj.From.Mailbox.Name) return obj.From.Mailbox.Name;
    if (obj.From && obj.From.EmailAddress && obj.From.EmailAddress.Name) return obj.From.EmailAddress.Name;
    if (obj.Sender && obj.Sender.Mailbox && obj.Sender.Mailbox.Name) return obj.Sender.Mailbox.Name;
    if (obj.Sender && obj.Sender.EmailAddress && obj.Sender.EmailAddress.Name) return obj.Sender.EmailAddress.Name;
    if (Array.isArray(obj.UniqueSenders) && obj.UniqueSenders.length > 0) return String(obj.UniqueSenders[0]);
    if (Array.isArray(obj.From) && obj.From.length > 0) return extractSenderName({ From: obj.From[0] });
    if (typeof obj.SenderName === 'string') return obj.SenderName;
    return '';
  }

  function extractTimestampMs(obj) {
    const raw =
      obj.DateTimeReceived ||
      obj.LastDeliveryTime ||
      obj.LastDeliveryOrRenewTime ||
      obj.ReceivedDateTime ||
      obj.DateTimeCreated ||
      null;
    if (!raw) return 0;
    const ms = Date.parse(raw);
    return isNaN(ms) ? 0 : ms;
  }

  function inspectOwaJsonObject(node, depth) {
    if (!node || typeof node !== 'object' || depth > 7) return;
    if (Array.isArray(node)) {
      const lim = Math.min(node.length, 40);
      for (let i = 0; i < lim; i++) inspectOwaJsonObject(node[i], depth + 1);
      return;
    }

    // Collect FolderId of Deleted Items / Junk / Drafts / Sent from OWA folder metadata
    if (typeof node.DisplayName === 'string' && node.FolderId && node.FolderId.Id) {
      if (isExcludedFolderName(node.DisplayName)) {
        excludedFolderIds.add(String(node.FolderId.Id));
      }
    }
    if (typeof node.DistinguishedFolderId === 'string' && node.FolderId && node.FolderId.Id) {
      if (isExcludedFolderName(node.DistinguishedFolderId)) {
        excludedFolderIds.add(String(node.FolderId.Id));
      }
    }

    // Ignore delete / move-to-trash events and items inside excluded folders
    if (
      node.EventType === 'RowDeleted' ||
      node.EventType === 'Deleted' ||
      node.EventType === 'Moved'
    ) {
      return;
    }
    const parentFid = (node.ParentFolderId && node.ParentFolderId.Id) || node.FolderId?.Id || '';
    if (parentFid && excludedFolderIds.has(String(parentFid))) return;
    if (typeof node.ParentFolderName === 'string' && isExcludedFolderName(node.ParentFolderName)) return;
    if (typeof node.FolderName === 'string' && isExcludedFolderName(node.FolderName)) return;

    // Detect OWA Message / Conversation / RowNotification payload with Subject + Preview
    const subj = node.Subject || node.ConversationTopic || '';
    const prev = node.Preview || node.BodyPreview || '';
    const sender = extractSenderName(node);

    if (typeof subj === 'string' && subj.trim() && (typeof prev === 'string' || sender)) {
      const rawId =
        (node.ItemId && node.ItemId.Id) ||
        (node.ConversationId && node.ConversationId.Id) ||
        node.Id ||
        (sender + '|' + subj + '|' + String(prev).slice(0, 40));

      const isExplicitUnread =
        node.IsRead === false ||
        (typeof node.UnreadCount === 'number' && node.UnreadCount > 0) ||
        node.EventType === 'NewMail';

      const isDraft = node.IsDraft === true;
      const now = Date.now();
      const ts = extractTimestampMs(node);

      if (rawId) {
        if (now < netWarmupUntil) {
          rememberNetId(rawId);
          if (ts > highestSeenTs && ts <= now + 60000) highestSeenTs = ts;
        } else if (!seenNetIds.has(rawId)) {
          rememberNetId(rawId);
          // Require EITHER an explicit Exchange NewMail push event OR a real timestamp that is:
          //   1) received AFTER this app started (ts >= appStartedAt - 10s),
          //   2) received within the last 90 seconds (now - ts <= 90s),
          //   3) not significantly older than the newest mail we already saw (ts >= highestSeenTs - 30s).
          const isExplicitNewPush = node.EventType === 'NewMail';
          const isTrulyFreshTs =
            ts > 0 &&
            ts >= (appStartedAt - 10000) &&
            (now - ts) <= MAX_NEW_AGE_MS &&
            ts <= (now + 120000) &&
            ts >= (highestSeenTs - 30000);

          if (ts > highestSeenTs && ts <= now + 120000) highestSeenTs = ts;

          const recentlyDeleted = (now - lastDeleteActionAt) < 3000;
          if (
            isExplicitUnread &&
            !isDraft &&
            (isExplicitNewPush || isTrulyFreshTs) &&
            !recentlyDeleted &&
            !isViewingExcludedFolder()
          ) {
            postNativeNotify(
              sender || 'OutlookWeb',
              subj,
              typeof prev === 'string' ? prev : ''
            );
          }
        }
      }
    }

    // Recurse into common OWA envelope fields
    const keys = ['Body', 'ResponseMessages', 'Items', 'Conversations', 'Folders', 'Row', 'Payload', 'Events', 'Notifications', 'value', 'RootFolder', 'Changes', 'Item'];
    for (const k of keys) {
      if (node[k] && typeof node[k] === 'object') {
        inspectOwaJsonObject(node[k], depth + 1);
      }
    }
  }

  function tryInspectJsonText(text) {
    if (!text || typeof text !== 'string' || text.length < 30 || text.length > 600000) return;
    if (
      !text.includes('Preview') &&
      !text.includes('ConversationTopic') &&
      !text.includes('NewMail') &&
      !text.includes('FolderId')
    ) return;
    try {
      const start = text.indexOf('{');
      const arrStart = text.indexOf('[');
      let idx = -1;
      if (start >= 0 && arrStart >= 0) idx = Math.min(start, arrStart);
      else idx = Math.max(start, arrStart);
      if (idx < 0) return;
      const parsed = JSON.parse(text.slice(idx));
      inspectOwaJsonObject(parsed, 0);
    } catch (_) {}
  }

  try {
    if (typeof window.fetch === 'function') {
      const origFetch = window.fetch.bind(window);
      window.fetch = function(input, init) {
        const url = typeof input === 'string' ? input : (input && input.url) || '';
        const p = origFetch(input, init);
        if (/service\.svc|\/owa\/|\/api\/|sync|finditem|findconversation/i.test(url)) {
          p.then(res => {
            try {
              const ct = (res && res.headers && res.headers.get('content-type')) || '';
              if (res && res.ok && ct.includes('json')) {
                res.clone().text().then(tryInspectJsonText).catch(() => {});
              }
            } catch (_) {}
          }).catch(() => {});
        }
        return p;
      };
    }

    if (typeof window.WebSocket === 'function') {
      const OrigWS = window.WebSocket;
      window.WebSocket = new Proxy(OrigWS, {
        construct(target, args) {
          const ws = new target(...args);
          try {
            ws.addEventListener('message', ev => {
              if (typeof ev.data === 'string') tryInspectJsonText(ev.data);
            });
          } catch (_) {}
          return ws;
        }
      });
    }
  } catch (_) {}

  // Layer 1: Intercept Web Notification API & ServiceWorker showNotification
  try {
    const NativeNotificationShim = function(title, options) {
      const opts = options || {};
      this.title = String(title || '');
      this.body = String(opts.body || '');
      this.tag = String(opts.tag || '');
      this.onclick = null;
      this.onclose = null;
      this.onerror = null;
      this.onshow = null;
      const bodyParts = this.body.split('\n').map(s => s.trim()).filter(Boolean);
      const sub = bodyParts.length >= 2 ? bodyParts[0] : '';
      const snippet = bodyParts.length >= 2 ? bodyParts.slice(1).join(' ') : this.body;
      postNativeNotify(this.title, sub, snippet);
      setTimeout(() => {
        try { if (typeof this.onshow === 'function') this.onshow(new Event('show')); } catch (_) {}
      }, 0);
    };
    NativeNotificationShim.prototype.close = function() {};
    NativeNotificationShim.prototype.addEventListener = function() {};
    NativeNotificationShim.prototype.removeEventListener = function() {};
    Object.defineProperty(NativeNotificationShim, 'permission', {
      get: function() { return 'granted'; },
      configurable: true
    });
    NativeNotificationShim.requestPermission = function(cb) {
      if (typeof cb === 'function') {
        try { cb('granted'); } catch (_) {}
      }
      return Promise.resolve('granted');
    };
    Object.defineProperty(window, 'Notification', {
      value: NativeNotificationShim,
      writable: true,
      configurable: true
    });

    if (window.ServiceWorkerRegistration && ServiceWorkerRegistration.prototype) {
      ServiceWorkerRegistration.prototype.showNotification = function(title, options) {
        const opts = options || {};
        const bodyParts = String(opts.body || '').split('\n').map(s => s.trim()).filter(Boolean);
        const sub = bodyParts.length >= 2 ? bodyParts[0] : '';
        const snippet = bodyParts.length >= 2 ? bodyParts.slice(1).join(' ') : String(opts.body || '');
        postNativeNotify(title, sub, snippet);
        return Promise.resolve();
      };
    }

    if (navigator.permissions && navigator.permissions.query) {
      const origQuery = navigator.permissions.query.bind(navigator.permissions);
      navigator.permissions.query = function(desc) {
        if (desc && desc.name === 'notifications') {
          return Promise.resolve({
            state: 'granted',
            name: 'notifications',
            onchange: null,
            addEventListener: function() {},
            removeEventListener: function() {},
            dispatchEvent: function() { return false; }
          });
        }
        return origQuery(desc);
      };
    }
  } catch (_) {}

  // Layer 2: Watch ONLY the #1 topmost row ([data-convid]) when scrolled to the very top,
  // and ONLY if its displayed clock time is within ±2 minutes of NOW (rejects all older unread emails!).
  const knownConvIds = new Set();
  let lastRouteKey = '';
  let routeStabilizeUntil = Date.now() + 7000;

  function isClockTimeJustNow(rawText) {
    if (!rawText) return false;
    // Reject rows with explicit past-day/date labels (Mon/Tue/12/10/Yesterday/Hôm qua...)
    if (/\b(yesterday|hôm qua|mon|tue|wed|thu|fri|sat|sun|t2|t3|t4|t5|t6|t7|cn)\b/i.test(rawText)) {
      return false;
    }
    if (/\b\d{1,2}[\/\-]\d{1,2}([\/\-]\d{2,4})?\b/.test(rawText)) {
      return false;
    }
    // Extract HH:MM (with optional AM/PM or SA/CH) and verify it is within ±2 minutes of local clock
    const m = rawText.match(/\b(\d{1,2}):(\d{2})\s*(AM|PM|SA|CH)?\b/i);
    if (!m) return false;
    let hh = parseInt(m[1], 10);
    const mm = parseInt(m[2], 10);
    const ampm = (m[3] || '').toUpperCase();
    if (ampm === 'PM' || ampm === 'CH') {
      if (hh < 12) hh += 12;
    } else if (ampm === 'AM' || ampm === 'SA') {
      if (hh === 12) hh = 0;
    }
    const now = new Date();
    const rowMins = hh * 60 + mm;
    const nowMins = now.getHours() * 60 + now.getMinutes();
    let diff = Math.abs(nowMins - rowMins);
    if (diff > 720) diff = 1440 - diff; // midnight wrap-around
    return diff <= 2;
  }

  function isListScrolledToTop(rowEl) {
    let cur = rowEl ? rowEl.parentElement : null;
    while (cur && cur !== document.body) {
      if (cur.scrollHeight > cur.clientHeight + 20 && cur.scrollTop > 12) {
        return false;
      }
      cur = cur.parentElement;
    }
    return true;
  }

  function isNoiseLine(s) {
    if (!s || s.length <= 2) return true; // avatar initials like "HD", "AN"
    if (/^\d{1,2}:\d{2}(\s*(AM|PM|SA|CH))?$/i.test(s)) return true; // pure time
    if (/^(Mon|Tue|Wed|Thu|Fri|Sat|Sun|T2|T3|T4|T5|T6|T7|CN)\s+\d{1,2}:\d{2}/i.test(s)) return true;
    if (/^(External|Bên ngoài|Draft|Nháp)$/i.test(s)) return true;
    return false;
  }

  function parseOwaRowInfo(el) {
    const aria = (el.getAttribute('aria-label') || '').trim();
    const lower = aria.toLowerCase();
    const isUnread =
      lower.startsWith('unread') ||
      lower.startsWith('chưa đọc') ||
      lower.includes(' unread ') ||
      lower.includes(' chưa đọc ') ||
      !!el.querySelector('[aria-label*="Unread"], [aria-label*="Chưa đọc"], [title*="Mark as read"], [title*="Đánh dấu là đã đọc"]');

    const rawLines = (el.innerText || '').split('\n').map(s => s.trim()).filter(Boolean);
    // Find the timestamp line on the row (or in ARIA label) to verify it arrived JUST NOW (±2 min)
    let timeCandidate = rawLines.find(l => /\b\d{1,2}:\d{2}\b/.test(l)) || '';
    if (!timeCandidate && aria) {
      const tm = aria.match(/\b((?:yesterday|hôm qua|mon|tue|wed|thu|fri|sat|sun|t2|t3|t4|t5|t6|t7|cn)\s+)?\d{1,2}:\d{2}(\s*(?:AM|PM|SA|CH))?\b/i);
      if (tm) timeCandidate = tm[0];
    }
    const isJustNow = isClockTimeJustNow(timeCandidate);

    const lines = rawLines.filter(s => !isNoiseLine(s));

    let sender = '';
    let subject = '';
    let preview = '';

    const senderEl = el.querySelector('span[title*="@"], span[title]');
    if (senderEl && senderEl.textContent && !isNoiseLine(senderEl.textContent.trim())) {
      sender = senderEl.textContent.trim();
    }

    if (lines.length >= 1) {
      if (!sender) {
        sender = lines[0];
        subject = lines[1] || '';
        preview = lines.slice(2, 4).join(' ');
      } else {
        const rest = lines.filter(l => l !== sender);
        subject = rest[0] || '';
        preview = rest.slice(1, 3).join(' ');
      }
    }

    if (!subject && aria) {
      let cleaned = aria
        .replace(/^(Unread|Collapsed|Expanded|Flagged|Pinned|Has attachments|Chưa đọc|Đã thu gọn|Đã ghim)\s+/gi, '')
        .replace(/^(Unread|Collapsed|Expanded|Flagged|Pinned|Has attachments|Chưa đọc|Đã thu gọn|Đã ghim)\s+/gi, '')
        .trim();
      if (sender && cleaned.startsWith(sender)) {
        cleaned = cleaned.slice(sender.length).trim();
      }
      subject = cleaned.slice(0, 120);
      preview = cleaned.slice(120, 320);
    }

    return {
      isUnread,
      isJustNow,
      sender: sender || 'OutlookWeb',
      subject,
      preview
    };
  }

  function scanNewMessages() {
    const routeKey = location.pathname + location.search;
    if (routeKey !== lastRouteKey) {
      lastRouteKey = routeKey;
      routeStabilizeUntil = Date.now() + 4000;
      knownConvIds.clear();
    }

    const rows = document.querySelectorAll('[data-convid]');
    if (!rows.length) return;

    const now = Date.now();
    // Suppress while viewing excluded folders, right after delete, right after clicking folders/tabs/filters, or during warmup
    if (
      isViewingExcludedFolder() ||
      (now - lastDeleteActionAt) < 3500 ||
      (now - lastUiNavClickAt) < 3500 ||
      now < routeStabilizeUntil ||
      knownConvIds.size === 0
    ) {
      for (const r of rows) {
        const id = r.getAttribute('data-convid');
        if (id) knownConvIds.add(id);
      }
      return;
    }

    // Check ONLY the #1 topmost row AND only when the message list is scrolled to the very top
    const topRow = rows[0];
    const topId = topRow ? topRow.getAttribute('data-convid') : null;
    if (topId && !knownConvIds.has(topId)) {
      knownConvIds.add(topId);
      if (isListScrolledToTop(topRow)) {
        const info = parseOwaRowInfo(topRow);
        if (info.isUnread && info.isJustNow) {
          postNativeNotify(info.sender, info.subject, info.preview);
        }
      }
    }

    // Record all other visible rows without notifying (never notify on scrolled/older rows)
    for (let i = 1; i < rows.length; i++) {
      const id = rows[i].getAttribute('data-convid');
      if (id) knownConvIds.add(id);
    }
    if (knownConvIds.size > 2500) {
      let n = 0;
      for (const k of knownConvIds) {
        knownConvIds.delete(k);
        if (++n >= 500) break;
      }
    }
  }

  // ---- 2. Hide MS365 Left Navigation Rail ----
  let isHidden = true;
  let railEl = null;
  let railParent = null;
  let origGridCols = null;

  function findLeftRail() {
    const direct = document.querySelector(
      '#LeftRail, [data-app-section="NavigationBar"], [data-testid="LeftRail"]'
    );
    if (direct) {
      const r = direct.getBoundingClientRect();
      if (r.width <= 84) return direct;
    }

    const anchors = document.querySelectorAll(
      'button[aria-label="More apps"], button[aria-label="Ứng dụng khác"], ' +
      'button[aria-label="Calendar"], button[aria-label="Lịch"], ' +
      'a[aria-label="OneDrive"], button[aria-label="OneDrive"], ' +
      'button[aria-label="Mail"], button[aria-label="Thư"], ' +
      '[role="navigation"] button[aria-label]'
    );

    for (const btn of anchors) {
      const br = btn.getBoundingClientRect();
      if (br.width === 0 || br.left > 60) continue;
      let el = btn.parentElement;
      let candidate = null;
      while (el && el !== document.body && el !== document.documentElement) {
        const r = el.getBoundingClientRect();
        if (r.left <= 8 && r.width >= 36 && r.width <= 76 && r.height >= 240) {
          candidate = el;
        } else if (r.width > 120) {
          break;
        }
        el = el.parentElement;
      }
      if (candidate) return candidate;
    }
    return null;
  }

  function applyRailState() {
    if (!railEl || !document.contains(railEl)) {
      railEl = findLeftRail();
      railParent = railEl ? railEl.parentElement : null;
      origGridCols = null;
    }
    if (!railEl) return;

    if (isHidden) {
      railEl.style.setProperty('display', 'none', 'important');
      if (railParent) {
        const cs = getComputedStyle(railParent);
        if (cs.display === 'grid' && cs.gridTemplateColumns) {
          const cols = cs.gridTemplateColumns.trim().split(/\s+/);
          const firstPx = parseFloat(cols[0]);
          if (cols.length >= 2 && firstPx >= 36 && firstPx <= 76) {
            if (origGridCols === null) origGridCols = railParent.style.gridTemplateColumns || '';
            cols[0] = '0px';
            railParent.style.setProperty('grid-template-columns', cols.join(' '), 'important');
          }
        }
      }
    } else {
      railEl.style.removeProperty('display');
      if (railParent && origGridCols !== null) {
        if (origGridCols) {
          railParent.style.gridTemplateColumns = origGridCols;
        } else {
          railParent.style.removeProperty('grid-template-columns');
        }
      }
    }
  }

  function runAllChecks() {
    applyRailState();
    scanNewMessages();
  }

  let debounceTimer = null;
  function scheduleChecks() {
    if (debounceTimer) return;
    debounceTimer = setTimeout(() => {
      debounceTimer = null;
      runAllChecks();
    }, 250);
  }

  function boot() {
    runAllChecks();
    if (document.body) {
      const obs = new MutationObserver(() => scheduleChecks());
      obs.observe(document.body, { childList: true, subtree: true, characterData: true });
    }
  }

  if (document.readyState === 'loading') {
    window.addEventListener('DOMContentLoaded', boot);
  } else {
    boot();
  }
  setInterval(runAllChecks, 2000);
})();
"#;

fn restore_window_from_tray(window: &tao::window::Window) {
    window.set_visible(true);
    window.set_minimized(false);
    window.set_focus();
}

fn hide_window_to_tray(window: &tao::window::Window) {
    window.set_visible(false);
}

fn main() -> wry::Result<()> {
    // Handle Windows standard Uninstall command (`OutlookWeb.exe --uninstall [--quiet]`)
    #[cfg(windows)]
    {
        let args_lower: Vec<String> = std::env::args()
            .skip(1)
            .map(|a| a.to_ascii_lowercase())
            .collect();
        if args_lower.iter().any(|a| a == "--uninstall" || a == "/uninstall") {
            let quiet = args_lower
                .iter()
                .any(|a| a == "--quiet" || a == "/s" || a == "--silent");
            let _ = windows_integration::run_uninstaller(quiet);
            return Ok(());
        }
        if args_lower.iter().any(|a| a == "--test-notify") {
            notifications::init_windows_notifications();
            let _ = notifications::show_windows_toast(
                "Nguyễn Văn A",
                "Báo cáo tiến độ tuần này",
                "Chào anh, em gửi anh bản tóm tắt nội dung email hiển thị chuẩn 3 dòng trên Windows 11.",
                || {},
            );
            std::thread::sleep(std::time::Duration::from_millis(600));
            return Ok(());
        }
    }

    let start_in_tray = std::env::args().skip(1).any(|a| {
        let low = a.to_ascii_lowercase();
        low == "--tray" || low == "--minimized"
    });

    // Collect any files passed via CLI (e.g. double-clicking a .msg/.eml/.pst/.ost in Explorer)
    let cli_files: Vec<PathBuf> = std::env::args_os()
        .skip(1)
        .filter(|a| {
            let s = a.to_string_lossy();
            !s.starts_with("--")
        })
        .map(PathBuf::from)
        .filter(|p| p.exists())
        .collect();

    let event_loop = EventLoopBuilder::<UserEvent>::with_user_event().build();
    let proxy_ipc = event_loop.create_proxy();

    // Enforce Single-Instance: forward files to existing window if already running
    let _single_instance_guard = match single_instance::acquire_or_forward(&cli_files, move |paths| {
        let _ = proxy_ipc.send_event(UserEvent::OpenFiles(paths));
    }) {
        InstanceState::ForwardedToExisting => {
            return Ok(());
        }
        InstanceState::Primary(guard) => guard,
    };

    // Auto-register silently with Windows Registry (HKCU, no Admin required) on startup
    let _ = windows_integration::ensure_registered_on_startup();
    // Initialize native Windows 10/11 AppUserModelID + Fluent 3D icon for Action Center Toast Notifications
    notifications::init_windows_notifications();

    // Setup Windows System Tray icon & context menu
    let menu_id_show = MenuId::new("tray_show");
    let menu_id_open = MenuId::new("tray_open_file");
    let menu_id_hide = MenuId::new("tray_hide");
    let menu_id_quit = MenuId::new("tray_quit");

    let tray_menu = Menu::new();
    let item_show = MenuItem::with_id(menu_id_show.clone(), "Mở OutlookWeb", true, None);
    let item_open = MenuItem::with_id(
        menu_id_open.clone(),
        "Mở file (.msg, .eml, .pst, .ost)...",
        true,
        None,
    );
    let item_hide = MenuItem::with_id(menu_id_hide.clone(), "Ẩn xuống khay hệ thống", true, None);
    let item_quit = MenuItem::with_id(menu_id_quit.clone(), "Thoát hẳn OutlookWeb", true, None);
    let _ = tray_menu.append_items(&[
        &item_show,
        &item_open,
        &PredefinedMenuItem::separator(),
        &item_hide,
        &PredefinedMenuItem::separator(),
        &item_quit,
    ]);

    let proxy_tray = event_loop.create_proxy();
    TrayIconEvent::set_event_handler(Some(move |ev| {
        let _ = proxy_tray.send_event(UserEvent::TrayIcon(ev));
    }));
    let proxy_menu = event_loop.create_proxy();
    MenuEvent::set_event_handler(Some(std::sync::Arc::new(move |ev| {
        let _ = proxy_menu.send_event(UserEvent::TrayMenu(ev));
    })));

    let tray_icon_img = tray_icon::Icon::from_rgba(ui::ICON_32_RGBA.to_vec(), 32, 32).ok();
    let mut tray_builder = TrayIconBuilder::new()
        .with_menu(Box::new(tray_menu))
        .with_menu_on_left_click(false)
        .with_tooltip("OutlookWeb — Microsoft 365 & Outlook Reader");
    if let Some(icon) = tray_icon_img {
        tray_builder = tray_builder.with_icon(icon);
    }
    let mut tray_icon = tray_builder.build().ok();

    let mut wb = WindowBuilder::new()
        .with_title("OutlookWeb")
        .with_decorations(false)
        .with_visible(!start_in_tray || !cli_files.is_empty())
        .with_inner_size(LogicalSize::new(1380.0, 860.0))
        .with_min_inner_size(LogicalSize::new(900.0, 600.0));
    if let Some(icon) = load_window_icon() {
        wb = wb.with_window_icon(Some(icon));
    }
    #[cfg(windows)]
    {
        wb = wb.with_undecorated_shadow(true);
        if let Some(tb_icon) = load_taskbar_icon() {
            wb = wb.with_taskbar_icon(Some(tb_icon));
        }
    }
    let window = wb.build(&event_loop).expect("Không tạo được cửa sổ chính");

    let profile_dir = app_data_dir().join("webview2_profile");
    let mut web_context = WebContext::new(Some(profile_dir));

    let (topbar_rect, content_rect) =
        calc_bounds(window.inner_size(), window.scale_factor(), window.is_maximized());

    // 1. Top Shell Bar WebView (44px)
    let topbar_wv = WebViewBuilder::new_with_web_context(&mut web_context)
        .with_custom_protocol("outlooklocal".into(), build_local_protocol_handler())
        .with_url("http://outlooklocal.localhost/topbar.html")
        .with_bounds(topbar_rect)
        .with_ipc_handler(attach_ipc_handler(event_loop.create_proxy()))
        .build_as_child(&window)?;

    // 2. Microsoft 365 Outlook Web (Real Outlook Office 365 UI)
    let proxy_ms365_drop = event_loop.create_proxy();
    let proxy_ms365_notify = event_loop.create_proxy();
    let ms365_wv = WebViewBuilder::new_with_web_context(&mut web_context)
        .with_url(OFFICE365_URL)
        .with_initialization_script(MS365_HIDE_LEFT_RAIL_JS)
        .with_bounds(content_rect)
        .with_ipc_handler(move |req: http::Request<String>| {
            if let Ok(Ms365WebIpc::Ms365Notify {
                title,
                subject,
                body,
            }) = serde_json::from_str::<Ms365WebIpc>(req.body())
            {
                let _ = proxy_ms365_notify.send_event(UserEvent::NativeNotification {
                    title,
                    subject,
                    body,
                });
            }
        })
        .with_new_window_req_handler(|url, _features| {
            if is_microsoft_internal_url(&url) {
                NewWindowResponse::Allow
            } else {
                let _ = windows_integration::open_external_url(&url);
                NewWindowResponse::Deny
            }
        })
        .with_drag_drop_handler(move |ev| {
            if let DragDropEvent::Drop { paths, .. } = ev {
                let outlook_files: Vec<PathBuf> = paths
                    .into_iter()
                    .filter(|p| is_supported_outlook_file(p))
                    .collect();
                if !outlook_files.is_empty() {
                    let _ = proxy_ms365_drop.send_event(UserEvent::OpenFiles(outlook_files));
                    return true;
                }
            }
            false
        })
        .build_as_child(&window)?;

    // 3. Offline Outlook Reader WebView (.msg, .eml, .pst, .ost + Settings)
    let proxy_reader_drop = event_loop.create_proxy();
    let reader_wv = WebViewBuilder::new_with_web_context(&mut web_context)
        .with_custom_protocol("outlooklocal".into(), build_local_protocol_handler())
        .with_url("http://outlooklocal.localhost/reader.html")
        .with_bounds(content_rect)
        .with_visible(false)
        .with_ipc_handler(attach_ipc_handler(event_loop.create_proxy()))
        .with_new_window_req_handler(|url, _features| {
            if url.starts_with("http://") || url.starts_with("https://") || url.starts_with("mailto:") {
                let _ = windows_integration::open_external_url(&url);
            }
            NewWindowResponse::Deny
        })
        .with_drag_drop_handler(move |ev| {
            if let DragDropEvent::Drop { paths, .. } = ev {
                let outlook_files: Vec<PathBuf> = paths
                    .into_iter()
                    .filter(|p| is_supported_outlook_file(p))
                    .collect();
                if !outlook_files.is_empty() {
                    let _ = proxy_reader_drop.send_event(UserEvent::OpenFiles(outlook_files));
                    return true;
                }
            }
            false
        })
        .build_as_child(&window)?;

    let mut state = AppState::new(cli_files);
    let proxy_toast_click = event_loop.create_proxy();

    event_loop.run(move |event, _, control_flow| {
        *control_flow = ControlFlow::Wait;

        match event {
            Event::WindowEvent {
                event: WindowEvent::CloseRequested,
                ..
            } => {
                // Hide to Windows System Tray instead of quitting so MS365 stays active in background
                hide_window_to_tray(&window);
            }
            Event::WindowEvent {
                event: WindowEvent::Resized(new_size),
                ..
            } => {
                let is_max = window.is_maximized();
                let (tb, ct) = calc_bounds(new_size, window.scale_factor(), is_max);
                let _ = topbar_wv.set_bounds(tb);
                let _ = ms365_wv.set_bounds(ct);
                let _ = reader_wv.set_bounds(ct);
                sync_topbar(&topbar_wv, &state, is_max);
            }
            Event::UserEvent(UserEvent::OpenFiles(paths)) => {
                restore_window_from_tray(&window);
                if !paths.is_empty() {
                    if state.reader_ready {
                        open_paths_in_app(
                            paths,
                            &mut state,
                            &window,
                            &ms365_wv,
                            &reader_wv,
                            &topbar_wv,
                        );
                    } else {
                        state.pending_files.extend(paths);
                    }
                }
            }
            Event::UserEvent(UserEvent::TrayIcon(ev)) => match ev {
                TrayIconEvent::Click {
                    button: MouseButton::Left,
                    button_state: MouseButtonState::Up,
                    ..
                }
                | TrayIconEvent::DoubleClick {
                    button: MouseButton::Left,
                    ..
                } => {
                    if window.is_visible() && !window.is_minimized() {
                        hide_window_to_tray(&window);
                    } else {
                        restore_window_from_tray(&window);
                    }
                }
                _ => {}
            },
            Event::UserEvent(UserEvent::TrayMenu(ev)) => {
                if ev.id == menu_id_show {
                    restore_window_from_tray(&window);
                } else if ev.id == menu_id_hide {
                    hide_window_to_tray(&window);
                } else if ev.id == menu_id_open {
                    restore_window_from_tray(&window);
                    handle_ipc_command(
                        IpcCommand::OpenFileDialog,
                        &mut state,
                        &window,
                        &ms365_wv,
                        &reader_wv,
                        &topbar_wv,
                    );
                } else if ev.id == menu_id_quit {
                    // Drop tray icon cleanly so Windows removes it immediately on exit
                    tray_icon.take();
                    *control_flow = ControlFlow::Exit;
                }
            }
            Event::UserEvent(UserEvent::NativeNotification {
                title,
                subject,
                body,
            }) => {
                let proxy = proxy_toast_click.clone();
                let _ = notifications::show_windows_toast(&title, &subject, &body, move || {
                    let _ = proxy.send_event(UserEvent::FocusFromNotification);
                });
            }
            Event::UserEvent(UserEvent::FocusFromNotification) => {
                restore_window_from_tray(&window);
                state.active_tab = "ms365".to_string();
                show_active_view(&window, &ms365_wv, &reader_wv, &topbar_wv, &state);
            }
            Event::UserEvent(UserEvent::Ipc(cmd)) => {
                if matches!(cmd, IpcCommand::WinClose) {
                    hide_window_to_tray(&window);
                } else {
                    handle_ipc_command(
                        cmd,
                        &mut state,
                        &window,
                        &ms365_wv,
                        &reader_wv,
                        &topbar_wv,
                    );
                }
            }
            _ => {}
        }
    });
}

fn handle_ipc_command(
    cmd: IpcCommand,
    state: &mut AppState,
    window: &tao::window::Window,
    ms365_wv: &WebView,
    reader_wv: &WebView,
    topbar_wv: &WebView,
) {
    match cmd {
        IpcCommand::TopbarReady => {
            sync_topbar(topbar_wv, state, window.is_maximized());
        }
        IpcCommand::ReaderReady => {
            state.reader_ready = true;
            if !state.pending_files.is_empty() {
                let queued = std::mem::take(&mut state.pending_files);
                open_paths_in_app(queued, state, window, ms365_wv, reader_wv, topbar_wv);
            }
        }
        IpcCommand::SelectTab { tab_id } => {
            state.active_tab = tab_id;
            show_active_view(window, ms365_wv, reader_wv, topbar_wv, state);
        }
        IpcCommand::CloseTab { tab_id } => {
            if let Some(pos) = state.tabs.iter().position(|t| t.summary.tab_id == tab_id) {
                let removed = state.tabs.remove(pos);
                if let OpenTabData::Archive(arch) = removed.data {
                    state.pst_worker.close_archive(arch.store_id);
                }
                if state.active_tab == tab_id {
                    state.active_tab = state
                        .tabs
                        .last()
                        .map(|t| t.summary.tab_id.clone())
                        .unwrap_or_else(|| "ms365".to_string());
                }
                show_active_view(window, ms365_wv, reader_wv, topbar_wv, state);
            }
        }
        IpcCommand::SwitchMs365Portal { portal } => {
            let url = if portal == "outlook_live" {
                state.ms365_portal = "outlook_live".to_string();
                OUTLOOK_LIVE_URL
            } else {
                state.ms365_portal = "office365".to_string();
                OFFICE365_URL
            };
            let _ = ms365_wv.load_url(url);
            state.active_tab = "ms365".to_string();
            show_active_view(window, ms365_wv, reader_wv, topbar_wv, state);
        }
        IpcCommand::ReloadMs365 => {
            let _ = ms365_wv.reload();
        }
        IpcCommand::WinDrag => {
            let _ = window.drag_window();
        }
        IpcCommand::WinResizeNorth => {
            let _ = window.drag_resize_window(ResizeDirection::North);
        }
        IpcCommand::WinMinimize => {
            window.set_minimized(true);
        }
        IpcCommand::WinToggleMaximize => {
            let next = !window.is_maximized();
            window.set_maximized(next);
            let (tb, ct) = calc_bounds(window.inner_size(), window.scale_factor(), next);
            let _ = topbar_wv.set_bounds(tb);
            let _ = ms365_wv.set_bounds(ct);
            let _ = reader_wv.set_bounds(ct);
            sync_topbar(topbar_wv, state, next);
        }
        IpcCommand::WinClose => {}
        IpcCommand::OpenFileDialog => {
            if let Some(files) = rfd::FileDialog::new()
                .set_title("Mở file Outlook (.msg, .eml, .pst, .ost)")
                .add_filter("Tất cả file Outlook & Email", &["msg", "eml", "pst", "ost"])
                .add_filter("Outlook Data Files (.pst, .ost)", &["pst", "ost"])
                .add_filter("Outlook Messages (.msg)", &["msg"])
                .add_filter("Email Messages (.eml)", &["eml"])
                .pick_files()
            {
                open_paths_in_app(files, state, window, ms365_wv, reader_wv, topbar_wv);
            }
        }
        IpcCommand::PstListFolder {
            tab_id,
            folder_id,
            query,
            kind_filter,
        } => {
            if let Some(OpenTab {
                data: OpenTabData::Archive(arch),
                ..
            }) = state.find_tab(&tab_id)
            {
                match state.pst_worker.list_folder_items(
                    arch.store_id.clone(),
                    folder_id.clone(),
                    query,
                    kind_filter,
                ) {
                    Ok(items) => {
                        if let Ok(items_json) = serde_json::to_string(&items) {
                            let fid_json = serde_json::to_string(&folder_id).unwrap();
                            let _ = reader_wv.evaluate_script(&format!(
                                "window.__setFolderItems && window.__setFolderItems({}, {});",
                                fid_json, items_json
                            ));
                        }
                    }
                    Err(e) => push_toast(reader_wv, &format!("Lỗi đọc thư mục: {e}"), true),
                }
            }
        }
        IpcCommand::PstSearchArchive {
            tab_id,
            query,
            kind_filter,
        } => {
            if let Some(OpenTab {
                data: OpenTabData::Archive(arch),
                ..
            }) = state.find_tab(&tab_id)
            {
                match state
                    .pst_worker
                    .search_archive(arch.store_id.clone(), query, kind_filter, 500)
                {
                    Ok(items) => {
                        if let Ok(items_json) = serde_json::to_string(&items) {
                            let _ = reader_wv.evaluate_script(&format!(
                                "window.__setFolderItems && window.__setFolderItems(null, {});",
                                items_json
                            ));
                        }
                    }
                    Err(e) => push_toast(reader_wv, &format!("Lỗi tìm kiếm: {e}"), true),
                }
            }
        }
        IpcCommand::PstGetItem { tab_id, item_id } => {
            if let Some(OpenTab {
                data: OpenTabData::Archive(arch),
                ..
            }) = state.find_tab(&tab_id)
            {
                match state
                    .pst_worker
                    .get_item_detail(arch.store_id.clone(), item_id)
                {
                    Ok(detail) => {
                        if let Ok(json) = serde_json::to_string(&detail) {
                            let _ = reader_wv.evaluate_script(&format!(
                                "window.__setArchiveItemDetail && window.__setArchiveItemDetail({});",
                                json
                            ));
                        }
                    }
                    Err(e) => push_toast(reader_wv, &format!("Lỗi đọc nội dung mục: {e}"), true),
                }
            }
        }
        IpcCommand::SaveAttachment {
            tab_id,
            item_id,
            att_id,
        } => {
            let att_res = resolve_attachment(state, &tab_id, item_id.as_deref(), &att_id);
            match att_res {
                Ok(att) => {
                    if let Some(dest) = rfd::FileDialog::new()
                        .set_title("Lưu file đính kèm")
                        .set_file_name(&att.meta.filename)
                        .save_file()
                    {
                        match std::fs::write(&dest, &att.bytes) {
                            Ok(_) => push_toast(
                                reader_wv,
                                &format!("Đã lưu file đính kèm: {}", dest.display()),
                                false,
                            ),
                            Err(e) => push_toast(reader_wv, &format!("Lỗi ghi file: {e}"), true),
                        }
                    }
                }
                Err(e) => push_toast(reader_wv, &format!("Không thể lấy file đính kèm: {e}"), true),
            }
        }
        IpcCommand::OpenEmbeddedAttachment {
            tab_id,
            item_id,
            att_id,
        } => {
            match resolve_attachment(state, &tab_id, item_id.as_deref(), &att_id) {
                Ok(att) => {
                    if let Some(doc) = att.embedded_doc {
                        let new_tab_id = format!("tab_{}", uuid::Uuid::new_v4().simple());
                        let title = if doc.detail.subject.trim().is_empty() {
                            att.meta.filename.clone()
                        } else {
                            doc.detail.subject.clone()
                        };
                        state.tabs.push(OpenTab {
                            summary: LocalTabSummary {
                                tab_id: new_tab_id.clone(),
                                title,
                                file_path: format!("embedded://{}", att.meta.filename),
                                extension: "msg".to_string(),
                                kind: TabKind::SingleFile,
                            },
                            data: OpenTabData::SingleFile(*doc),
                        });
                        state.active_tab = new_tab_id;
                        show_active_view(window, ms365_wv, reader_wv, topbar_wv, state);
                    } else {
                        push_toast(
                            reader_wv,
                            "File đính kèm này không phải email lồng nhau hợp lệ.",
                            true,
                        );
                    }
                }
                Err(e) => push_toast(reader_wv, &format!("Lỗi mở email đính kèm: {e}"), true),
            }
        }
        IpcCommand::ExportItem {
            tab_id,
            item_id,
            format,
        } => {
            match resolve_full_document(state, &tab_id, item_id.as_deref()) {
                Ok(doc) => {
                    let safe_name = sanitize_filename(&doc.detail.subject);
                    let (ext, content) = match format.as_str() {
                        "ics" => ("ics", export_item_to_ics(&doc.detail)),
                        "vcf" => ("vcf", export_item_to_vcf(&doc.detail)),
                        _ => {
                            let atts: Vec<_> = doc.attachments.values().collect();
                            ("eml", export_item_to_eml(&doc.detail, &atts))
                        }
                    };
                    if let Some(dest) = rfd::FileDialog::new()
                        .set_title("Xuất mục Outlook")
                        .set_file_name(format!("{safe_name}.{ext}"))
                        .save_file()
                    {
                        match std::fs::write(&dest, content.as_bytes()) {
                            Ok(_) => push_toast(
                                reader_wv,
                                &format!("Đã xuất file thành công: {}", dest.display()),
                                false,
                            ),
                            Err(e) => push_toast(reader_wv, &format!("Lỗi xuất file: {e}"), true),
                        }
                    }
                }
                Err(e) => push_toast(reader_wv, &format!("Không thể xuất mục: {e}"), true),
            }
        }
    }
}

fn resolve_attachment(
    state: &AppState,
    tab_id: &str,
    item_id: Option<&str>,
    att_id: &str,
) -> anyhow::Result<outlook_web::models::AttachmentData> {
    let tab = state
        .find_tab(tab_id)
        .ok_or_else(|| anyhow::anyhow!("Không tìm thấy tab đang mở"))?;
    match &tab.data {
        OpenTabData::SingleFile(doc) => doc
            .attachments
            .get(att_id)
            .cloned()
            .ok_or_else(|| anyhow::anyhow!("Không tìm thấy đính kèm {att_id}")),
        OpenTabData::Archive(arch) => {
            let iid = item_id.ok_or_else(|| anyhow::anyhow!("Thiếu item_id"))?;
            state
                .pst_worker
                .get_attachment(arch.store_id.clone(), iid.to_string(), att_id.to_string())
        }
    }
}

fn resolve_full_document(
    state: &AppState,
    tab_id: &str,
    item_id: Option<&str>,
) -> anyhow::Result<ParsedDocument> {
    let tab = state
        .find_tab(tab_id)
        .ok_or_else(|| anyhow::anyhow!("Không tìm thấy tab đang mở"))?;
    match &tab.data {
        OpenTabData::SingleFile(doc) => Ok(doc.clone()),
        OpenTabData::Archive(arch) => {
            let iid = item_id.ok_or_else(|| anyhow::anyhow!("Thiếu item_id"))?;
            state
                .pst_worker
                .get_full_document(arch.store_id.clone(), iid.to_string())
        }
    }
}

fn sanitize_filename(name: &str) -> String {
    let cleaned: String = name
        .chars()
        .map(|c| match c {
            '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*' => '_',
            c if c.is_control() => '_',
            c => c,
        })
        .collect();
    let trimmed = cleaned.trim().trim_matches('.');
    if trimmed.is_empty() {
        "outlook_export".to_string()
    } else {
        trimmed.chars().take(80).collect()
    }
}
