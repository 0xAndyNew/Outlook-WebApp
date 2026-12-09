function send(msg) {
  if (window.ipc && window.ipc.postMessage) {
    window.ipc.postMessage(JSON.stringify(msg));
  }
}

let state = {
  mode: 'empty', // 'empty' | 'single' | 'archive'
  activeTabId: null,
  archive: null,
  selectedFolderId: null,
  kindFilter: 'all',
  listFilter: 'all',
  items: [],
  selectedItemId: null,
  currentDetail: null,
  bodyViewMode: 'html', // 'html' | 'text'
};

function showToast(text, isError = false) {
  const el = document.getElementById('toast');
  el.textContent = text;
  el.className = 'toast' + (isError ? ' error' : '');
  clearTimeout(window.__toastTimer);
  window.__toastTimer = setTimeout(() => el.classList.add('hidden'), 3800);
}

function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (m) => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;',
  }[m]));
}

function formatDate(iso) {
  if (!iso) return '';
  try {
    const d = new Date(iso);
    if (isNaN(d.getTime())) return iso;
    return d.toLocaleString('vi-VN', {
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
    });
  } catch {
    return iso;
  }
}

function formatBytes(bytes) {
  if (!bytes || bytes <= 0) return '0 B';
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / (1024 * 1024)).toFixed(2) + ' MB';
}

function initials(name) {
  const s = (name || '?').trim();
  const parts = s.split(/\s+/).filter(Boolean);
  if (parts.length >= 2) return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  return s.slice(0, 2).toUpperCase() || '?';
}

function openFileDialog() {
  send({ cmd: 'open_file_dialog' });
}

/* ---------- Events pushed from Rust ---------- */

window.__showToast = function (text, isError) {
  showToast(text, !!isError);
};

window.__showEmpty = function () {
  state.mode = 'empty';
  document.getElementById('workspaceView').classList.remove('hidden');
  document.getElementById('appRail').classList.add('hidden');
  document.getElementById('folderPane').classList.add('hidden');
  document.getElementById('listPane').classList.add('hidden');
  document.getElementById('readingContent').classList.add('hidden');
  document.getElementById('readingEmpty').classList.remove('hidden');
};

window.__showSingleFile = function (tabId, detail) {
  state.mode = 'single';
  state.activeTabId = tabId;
  state.currentDetail = detail;
  state.bodyViewMode = detail.body_html ? 'html' : 'text';

  document.getElementById('workspaceView').classList.remove('hidden');
  document.getElementById('appRail').classList.add('hidden');
  document.getElementById('folderPane').classList.add('hidden');
  document.getElementById('listPane').classList.add('hidden');
  document.getElementById('readingEmpty').classList.add('hidden');
  document.getElementById('readingContent').classList.remove('hidden');

  renderItemDetail(detail);
};

window.__showArchive = function (tabId, archiveInfo) {
  state.mode = 'archive';
  state.activeTabId = tabId;
  state.archive = archiveInfo;
  state.selectedFolderId = null;
  state.selectedItemId = null;
  state.items = [];
  state.currentDetail = null;
  state.kindFilter = 'all';
  state.listFilter = 'all';

  document.getElementById('workspaceView').classList.remove('hidden');
  document.getElementById('appRail').classList.remove('hidden');
  document.getElementById('folderPane').classList.remove('hidden');
  document.getElementById('listPane').classList.remove('hidden');

  document.getElementById('archiveTitle').textContent = archiveInfo.display_name || 'Outlook Archive';
  document.getElementById('archiveBadge').textContent = archiveInfo.file_format || 'PST';
  document.getElementById('searchInput').value = '';
  updateRailUI();
  renderFolderTree();

  // Auto-select Inbox or first non-empty folder
  const firstFolder = findBestInitialFolder(archiveInfo.folders || []);
  if (firstFolder) {
    selectFolder(firstFolder.id);
  } else {
    renderItemList();
    document.getElementById('readingContent').classList.add('hidden');
    document.getElementById('readingEmpty').classList.remove('hidden');
  }
};

window.__setFolderItems = function (folderId, items) {
  state.items = items || [];
  if (folderId) state.selectedFolderId = folderId;
  renderItemList();
  if (state.items.length > 0) {
    selectArchiveItem(state.items[0].id);
  } else {
    state.currentDetail = null;
    document.getElementById('readingContent').classList.add('hidden');
    document.getElementById('readingEmpty').classList.remove('hidden');
  }
};

window.__setArchiveItemDetail = function (detail) {
  state.currentDetail = detail;
  state.bodyViewMode = detail.body_html ? 'html' : 'text';
  document.getElementById('readingEmpty').classList.add('hidden');
  document.getElementById('readingContent').classList.remove('hidden');
  renderItemDetail(detail);
};

/* ---------- Archive Folder & List ---------- */

function findBestInitialFolder(nodes) {
  let firstNonEmpty = null;
  let inbox = null;
  function walk(arr) {
    for (const n of arr) {
      const low = (n.name || '').toLowerCase();
      if (!inbox && (low === 'inbox' || low.includes('hộp thư đến'))) {
        inbox = n;
      }
      if (!firstNonEmpty && n.total_count > 0) {
        firstNonEmpty = n;
      }
      if (n.children && n.children.length) walk(n.children);
    }
  }
  walk(nodes);
  return inbox || firstNonEmpty || (nodes[0] || null);
}

function folderIcon(node) {
  const n = (node.name || '').toLowerCase();
  if (node.kind === 'calendar' || n.includes('calendar')) return '📅';
  if (node.kind === 'contact' || n.includes('contact')) return '👤';
  if (node.kind === 'task' || n.includes('task')) return '☑️';
  if (node.kind === 'note' || n.includes('note')) return '📝';
  if (n.includes('inbox') || n.includes('hộp thư đến')) return '📥';
  if (n.includes('sent') || n.includes('đã gửi')) return '📤';
  if (n.includes('draft') || n.includes('nháp')) return '✏️';
  if (n.includes('deleted') || n.includes('trash') || n.includes('đã xóa')) return '🗑️';
  if (n.includes('junk') || n.includes('spam')) return '🚫';
  return '📁';
}

function renderFolderTree() {
  const el = document.getElementById('folderTree');
  const roots = (state.archive && state.archive.folders) || [];
  let html = '';

  function renderNodes(nodes, depth) {
    for (const f of nodes) {
      if (state.kindFilter !== 'all' && f.kind !== state.kindFilter && (!f.children || f.children.length === 0)) {
        // Still allow walking children, only hide leaf folders of other kinds
        continue;
      }
      const active = state.selectedFolderId === f.id ? 'active' : '';
      const pad = 8 + depth * 14;
      const badge = f.unread_count > 0
        ? `<span class="f-unread">${f.unread_count}</span>`
        : (f.total_count > 0 ? `<span class="f-count">${f.total_count}</span>` : '');
      html += `
        <div class="folder-row ${active}" style="padding-left:${pad}px" onclick="selectFolder('${f.id}')">
          <span>${folderIcon(f)}</span>
          <span class="f-name" title="${escapeHtml(f.name)}">${escapeHtml(f.name)}</span>
          ${badge}
        </div>
      `;
      if (f.children && f.children.length) {
        renderNodes(f.children, depth + 1);
      }
    }
  }

  renderNodes(roots, 0);
  el.innerHTML = html || '<div class="muted" style="padding:12px;">Không có thư mục phù hợp.</div>';
}

function selectFolder(folderId) {
  state.selectedFolderId = folderId;
  renderFolderTree();
  const q = document.getElementById('searchInput').value.trim();
  send({
    cmd: 'pst_list_folder',
    tab_id: state.activeTabId,
    folder_id: folderId,
    query: q || null,
    kind_filter: state.kindFilter === 'all' ? null : state.kindFilter,
  });
}

function setKindFilter(kind) {
  state.kindFilter = kind;
  updateRailUI();
  renderFolderTree();
  if (!state.archive) return;

  // Pick a matching folder automatically when switching between Calendar / Contacts / Tasks / Notes
  if (kind !== 'all') {
    const match = findFolderByKind(state.archive.folders || [], kind);
    if (match) {
      selectFolder(match.id);
      return;
    }
    // Otherwise run global search for that item kind
    send({
      cmd: 'pst_search_archive',
      tab_id: state.activeTabId,
      query: document.getElementById('searchInput').value.trim(),
      kind_filter: kind,
    });
  } else if (state.selectedFolderId) {
    selectFolder(state.selectedFolderId);
  }
}

function findFolderByKind(nodes, kind) {
  for (const n of nodes) {
    if (n.kind === kind && n.total_count > 0) return n;
    if (n.children && n.children.length) {
      const found = findFolderByKind(n.children, kind);
      if (found) return found;
    }
  }
  for (const n of nodes) {
    if (n.kind === kind) return n;
    if (n.children && n.children.length) {
      const found = findFolderByKind(n.children, kind);
      if (found) return found;
    }
  }
  return null;
}

function updateRailUI() {
  document.querySelectorAll('.rail-btn').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.kind === state.kindFilter);
  });
}

function runSearch() {
  if (!state.archive) return;
  const q = document.getElementById('searchInput').value.trim();
  const isGlobal = document.getElementById('chkGlobalSearch').checked;
  if (isGlobal || !state.selectedFolderId) {
    send({
      cmd: 'pst_search_archive',
      tab_id: state.activeTabId,
      query: q,
      kind_filter: state.kindFilter === 'all' ? null : state.kindFilter,
    });
  } else {
    selectFolder(state.selectedFolderId);
  }
}

function setListFilter(mode) {
  state.listFilter = mode;
  document.getElementById('chipAll').classList.toggle('active', mode === 'all');
  document.getElementById('chipUnread').classList.toggle('active', mode === 'unread');
  document.getElementById('chipAtt').classList.toggle('active', mode === 'att');
  renderItemList();
}

function renderItemList() {
  const el = document.getElementById('itemList');
  const filtered = state.items.filter((it) => {
    if (state.listFilter === 'unread') return !it.is_read;
    if (state.listFilter === 'att') return it.has_attachments;
    return true;
  });

  document.getElementById('listCount').textContent = `${filtered.length} mục`;

  if (filtered.length === 0) {
    el.innerHTML = '<div class="muted" style="padding:18px;text-align:center;">Không có mục nào trong thư mục này.</div>';
    return;
  }

  let html = '';
  for (const it of filtered) {
    const active = state.selectedItemId === it.id ? 'active' : '';
    const unread = !it.is_read ? 'unread' : '';
    const sender = it.sender_or_subtitle || it.extra_badge || '(Không rõ)';
    html += `
      <div class="item-row ${active} ${unread}" onclick="selectArchiveItem('${it.id}')">
        <div class="avatar-sm">${escapeHtml(initials(sender))}</div>
        <div class="item-meta">
          <div class="item-top">
            <span class="item-sender">${escapeHtml(sender)}</span>
            <span class="item-date">${escapeHtml(formatDate(it.date_iso))}</span>
          </div>
          <div class="item-subject">${escapeHtml(it.subject)}</div>
          <div class="item-tags">
            ${it.extra_badge ? `<span class="mini-badge">${escapeHtml(it.extra_badge)}</span>` : ''}
            ${it.importance === 2 ? '<span class="mini-badge high">! Quan trọng</span>' : ''}
            ${it.has_attachments ? '<span title="Có file đính kèm">📎</span>' : ''}
          </div>
        </div>
      </div>
    `;
  }
  el.innerHTML = html;
}

function selectArchiveItem(itemId) {
  state.selectedItemId = itemId;
  renderItemList();
  send({
    cmd: 'pst_get_item',
    tab_id: state.activeTabId,
    item_id: itemId,
  });
}

/* ---------- Reading Pane Renderer ---------- */

function renderItemDetail(d) {
  const container = document.getElementById('readingContent');
  if (!d) return;

  const exportButtons = [];
  if (d.kind === 'calendar') {
    exportButtons.push(`<button class="f-btn sm primary" onclick="exportItem('ics')">Xuất lịch (.ics)</button>`);
  }
  if (d.kind === 'contact') {
    exportButtons.push(`<button class="f-btn sm primary" onclick="exportItem('vcf')">Xuất danh bạ (.vcf)</button>`);
  }
  exportButtons.push(`<button class="f-btn sm" onclick="exportItem('eml')">Xuất .eml</button>`);
  if (d.headers_raw && d.headers_raw.trim().length > 0) {
    exportButtons.push(`<button class="f-btn sm" onclick="openHeadersModal()">Headers gốc</button>`);
  }

  let specializedHtml = '';
  if (d.kind === 'calendar' && d.calendar) {
    specializedHtml = renderCalendarHeader(d.calendar);
  } else if (d.kind === 'contact' && d.contact) {
    specializedHtml = renderContactHeader(d.contact);
  } else if ((d.kind === 'task' || d.kind === 'note') && d.task_note) {
    specializedHtml = renderTaskNoteHeader(d.kind, d.task_note);
  }

  const mailHeaderHtml = d.mail && d.kind !== 'contact' ? renderMailHeader(d.mail) : '';
  const attHtml = renderAttachmentsBar(d.attachments || []);

  let bodySection = '';
  if (d.kind === 'note') {
    const color = (d.task_note && d.task_note.note_color) || 'Yellow';
    const text = d.body_text || stripTags(d.body_html || '');
    bodySection = `<div class="sticky-note-card note-${escapeHtml(color)}">${escapeHtml(text || '(Ghi chú trống)')}</div>`;
  } else if (d.body_html || d.body_text) {
    const hasHtml = !!d.body_html;
    const hasText = !!d.body_text;
    const mode = state.bodyViewMode === 'html' && hasHtml ? 'html' : (hasText ? 'text' : 'html');
    bodySection = `
      <div class="body-card">
        <div class="body-tabs">
          <span class="muted">Nội dung (${mode === 'html' ? 'HTML' : 'Văn bản thuần'})</span>
          <div style="display:flex;gap:6px;">
            ${hasHtml ? `<button class="chip ${mode === 'html' ? 'active' : ''}" onclick="switchBodyMode('html')">HTML</button>` : ''}
            ${hasText ? `<button class="chip ${mode === 'text' ? 'active' : ''}" onclick="switchBodyMode('text')">Plain Text</button>` : ''}
          </div>
        </div>
        ${mode === 'html'
          ? `<iframe id="emailIframe" class="body-frame" sandbox="allow-popups allow-popups-to-escape-sandbox"></iframe>`
          : `<div class="plain-body">${escapeHtml(d.body_text || '')}</div>`}
      </div>
    `;
  }

  container.innerHTML = `
    <div class="ribbon-bar">
      <div class="ribbon-left">
        <span class="format-pill">${escapeHtml(d.source_format)}</span>
        <span class="mini-badge">${escapeHtml(d.message_class || d.kind)}</span>
      </div>
      <div class="ribbon-right">
        ${exportButtons.join('')}
      </div>
    </div>

    <div class="detail-card">
      <div class="detail-subject-row">
        <div class="detail-subject">${escapeHtml(d.subject)}</div>
        ${d.mail && d.mail.importance === 2 ? '<span class="mini-badge high">Độ ưu tiên cao</span>' : ''}
      </div>
      ${mailHeaderHtml}
      ${specializedHtml}
      ${attHtml}
    </div>

    ${bodySection}
  `;

  if (d.kind !== 'note' && state.bodyViewMode === 'html' && d.body_html) {
    const iframe = document.getElementById('emailIframe');
    if (iframe) {
      iframe.srcdoc = wrapEmailHtml(d.body_html);
    }
  }
}

function wrapEmailHtml(rawHtml) {
  const baseStyle = `<style>
    body { font-family: "Segoe UI", -apple-system, sans-serif; font-size: 14px; line-height: 1.55; color: #242424; margin: 16px; word-wrap: break-word; }
    img { max-width: 100%; height: auto; }
    table { max-width: 100%; }
    a { color: #0f6cbd; }
  </style>`;
  if (/<html/i.test(rawHtml)) {
    return rawHtml.replace(/<head([^>]*)>/i, `<head$1><base target="_blank">${baseStyle}`);
  }
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><base target="_blank">${baseStyle}</head><body>${rawHtml}</body></html>`;
}

function renderMailHeader(m) {
  const fmtList = (arr) => (arr || []).map((p) => {
    if (p.name && p.email && p.name.toLowerCase() !== p.email.toLowerCase()) {
      return `${escapeHtml(p.name)} &lt;${escapeHtml(p.email)}&gt;`;
    }
    return escapeHtml(p.email || p.name);
  }).join(', ');

  const fromDisplay = m.from ? fmtList([m.from]) : '(Không rõ người gửi)';
  const dt = formatDate(m.delivered_at || m.submitted_at);
  return `
    <div class="sender-block">
      <div class="avatar-lg">${escapeHtml(initials((m.from && (m.from.name || m.from.email)) || '?'))}</div>
      <div class="addr-lines">
        <div><span class="addr-label">Từ:</span> ${fromDisplay}</div>
        ${m.to && m.to.length ? `<div><span class="addr-label">Đến:</span> ${fmtList(m.to)}</div>` : ''}
        ${m.cc && m.cc.length ? `<div><span class="addr-label">CC:</span> ${fmtList(m.cc)}</div>` : ''}
        ${m.bcc && m.bcc.length ? `<div><span class="addr-label">BCC:</span> ${fmtList(m.bcc)}</div>` : ''}
        ${dt ? `<div><span class="addr-label">Thời gian:</span> ${escapeHtml(dt)}</div>` : ''}
      </div>
    </div>
  `;
}

function renderCalendarHeader(c) {
  const fmtPeople = (arr) => (arr || []).map((p) => escapeHtml(p.name || p.email)).join(', ');
  return `
    <div class="meta-grid">
      <div class="meta-kv"><span class="k">Bắt đầu</span><span class="v">${escapeHtml(formatDate(c.start_time) || '—')} ${c.is_all_day ? '(Cả ngày)' : ''}</span></div>
      <div class="meta-kv"><span class="k">Kết thúc</span><span class="v">${escapeHtml(formatDate(c.end_time) || '—')}</span></div>
      <div class="meta-kv"><span class="k">Địa điểm</span><span class="v">${escapeHtml(c.location || '—')}</span></div>
      <div class="meta-kv"><span class="k">Trạng thái</span><span class="v">${escapeHtml(c.busy_status || 'Busy')}</span></div>
      ${c.recurrence_summary ? `<div class="meta-kv"><span class="k">Lặp lại</span><span class="v">${escapeHtml(c.recurrence_summary)}</span></div>` : ''}
      ${c.required_attendees && c.required_attendees.length ? `<div class="meta-kv"><span class="k">Người tham dự</span><span class="v">${fmtPeople(c.required_attendees)}</span></div>` : ''}
      ${c.optional_attendees && c.optional_attendees.length ? `<div class="meta-kv"><span class="k">Tùy chọn</span><span class="v">${fmtPeople(c.optional_attendees)}</span></div>` : ''}
    </div>
  `;
}

function renderContactHeader(c) {
  const emails = (c.emails || []).map((e) => `<div><strong>${escapeHtml(e.label)}:</strong> ${escapeHtml(e.value)}</div>`).join('');
  const phones = (c.phones || []).map((p) => `<div><strong>${escapeHtml(p.label)}:</strong> ${escapeHtml(p.value)}</div>`).join('');
  return `
    <div class="meta-grid">
      <div class="meta-kv"><span class="k">Họ và tên</span><span class="v">${escapeHtml(c.full_name || '—')}</span></div>
      <div class="meta-kv"><span class="k">Công ty</span><span class="v">${escapeHtml(c.company || '—')}</span></div>
      <div class="meta-kv"><span class="k">Chức danh / Phòng ban</span><span class="v">${escapeHtml([c.job_title, c.department].filter(Boolean).join(' · ') || '—')}</span></div>
      <div class="meta-kv"><span class="k">Email</span><span class="v">${emails || '—'}</span></div>
      <div class="meta-kv"><span class="k">Điện thoại</span><span class="v">${phones || '—'}</span></div>
      ${c.business_address ? `<div class="meta-kv"><span class="k">Địa chỉ công ty</span><span class="v">${escapeHtml(c.business_address)}</span></div>` : ''}
      ${c.home_address ? `<div class="meta-kv"><span class="k">Địa chỉ nhà</span><span class="v">${escapeHtml(c.home_address)}</span></div>` : ''}
      ${c.webpage ? `<div class="meta-kv"><span class="k">Website</span><span class="v">${escapeHtml(c.webpage)}</span></div>` : ''}
    </div>
  `;
}

function renderTaskNoteHeader(kind, tn) {
  if (kind === 'note') {
    return `<div class="muted" style="margin-top:4px;">Màu ghi chú Outlook: <strong>${escapeHtml(tn.note_color || 'Yellow')}</strong></div>`;
  }
  const pct = Math.round(tn.percent_complete ?? (tn.is_complete ? 100 : 0));
  return `
    <div class="meta-grid">
      <div class="meta-kv"><span class="k">Trạng thái</span><span class="v">${escapeHtml(tn.status_label)}</span></div>
      <div class="meta-kv"><span class="k">Độ ưu tiên</span><span class="v">${escapeHtml(tn.priority)}</span></div>
      <div class="meta-kv"><span class="k">Ngày bắt đầu</span><span class="v">${escapeHtml(formatDate(tn.start_date) || '—')}</span></div>
      <div class="meta-kv"><span class="k">Hạn chót</span><span class="v">${escapeHtml(formatDate(tn.due_date) || '—')}</span></div>
      <div class="meta-kv">
        <span class="k">Tiến độ (${pct}%)</span>
        <div class="progress-track"><div class="progress-fill" style="width:${pct}%"></div></div>
      </div>
    </div>
  `;
}

function renderAttachmentsBar(attachments) {
  const visible = attachments.filter((a) => !a.is_inline || a.is_embedded_message);
  if (visible.length === 0) return '';
  let chips = '';
  for (const a of visible) {
    chips += `
      <div class="att-chip">
        <span>${a.is_embedded_message ? '✉️' : '📎'}</span>
        <span class="att-name" title="${escapeHtml(a.filename)}">${escapeHtml(a.filename)}</span>
        <span class="att-size">(${formatBytes(a.size)})</span>
        ${a.is_embedded_message
          ? `<button class="f-btn sm primary" onclick="openEmbeddedAtt('${a.id}')">Mở xem</button>`
          : ''}
        ${a.size > 0
          ? `<button class="f-btn sm" onclick="saveAttachment('${a.id}')">Lưu</button>`
          : ''}
      </div>
    `;
  }
  return `<div class="att-bar">${chips}</div>`;
}

function switchBodyMode(mode) {
  state.bodyViewMode = mode;
  renderItemDetail(state.currentDetail);
}

function saveAttachment(attId) {
  send({
    cmd: 'save_attachment',
    tab_id: state.activeTabId,
    item_id: state.mode === 'archive' ? state.selectedItemId : null,
    att_id: attId,
  });
}

function openEmbeddedAtt(attId) {
  send({
    cmd: 'open_embedded_attachment',
    tab_id: state.activeTabId,
    item_id: state.mode === 'archive' ? state.selectedItemId : null,
    att_id: attId,
  });
}

function exportItem(format) {
  send({
    cmd: 'export_item',
    tab_id: state.activeTabId,
    item_id: state.mode === 'archive' ? state.selectedItemId : null,
    format,
  });
}

function openHeadersModal() {
  if (!state.currentDetail) return;
  document.getElementById('headersPre').textContent = state.currentDetail.headers_raw || '(Không có headers)';
  document.getElementById('headersModal').classList.remove('hidden');
}

function closeHeadersModal() {
  document.getElementById('headersModal').classList.add('hidden');
}

function stripTags(html) {
  const div = document.createElement('div');
  div.innerHTML = html;
  return div.textContent || div.innerText || '';
}

window.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'o') {
    e.preventDefault();
    openFileDialog();
  }
});

// Notify Rust reader webview is ready
send({ cmd: 'reader_ready' });
