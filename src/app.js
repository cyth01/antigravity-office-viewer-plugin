import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import * as docxPreview from 'docx-preview';
import mammoth from 'mammoth/mammoth.browser.min.js';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { init as initPptxPreview } from 'pptx-preview';
import {
  parseXlsxStyles,
  applyExcelCellStyle,
  renderRichTextToCell,
  applyFontToElement,
} from './xlsx-styles.js';
import {
  preprocessDocxOmml,
  hydrateOmmlPlaceholders,
  sanitizeDocxDom,
  chunkDocxArticles,
  extractWordOutlineAndStats,
  mimeForImagePath,
} from './omml.js';

// Surface any unexpected runtime error visibly instead of a silent blank view
window.addEventListener('error', (e) => {
  const el = document.getElementById('error-state');
  const msg = document.getElementById('error-message');
  if (el && msg) {
    msg.textContent = `页面运行异常: ${e.message || e.error}`;
    el.classList.remove('hidden');
  }
});
window.addEventListener('unhandledrejection', (e) => {
  const el = document.getElementById('error-state');
  const msg = document.getElementById('error-message');
  if (el && msg) {
    msg.textContent = `异步渲染异常: ${e.reason?.message || e.reason}`;
    el.classList.remove('hidden');
  }
});

const app = new App({ name: 'Office Viewer', version: '1.0.0' }, {});

// DOM refs
const $ = (id) => document.getElementById(id);
const els = {
  btnDrawer: $('btn-drawer'),
  drawer: $('browser-drawer'),
  pathForm: $('path-form'),
  pathInput: $('path-input'),
  quickDirs: $('quick-dirs'),
  convSection: $('conv-section'),
  convHeader: $('conv-header'),
  convCaret: $('conv-caret'),
  convDocCount: $('conv-doc-count'),
  btnRefreshConv: $('btn-refresh-conv'),
  convBody: $('conv-body'),
  convSelect: $('conv-select'),
  convDocList: $('conv-doc-list'),
  recentSection: $('recent-section'),
  recentHeader: $('recent-header'),
  recentCaret: $('recent-caret'),
  recentCount: $('recent-count'),
  recentList: $('recent-list'),
  btnClearRecent: $('btn-clear-recent'),
  btnDirUp: $('btn-dir-up'),
  currentDirLabel: $('current-dir-label'),
  dirCount: $('dir-count'),
  dirList: $('dir-list'),

  filePill: $('file-pill'),
  fileBadge: $('file-badge'),
  fileName: $('file-name'),
  fileMeta: $('file-meta'),
  brandTitle: $('brand-title'),

  wordControls: $('word-controls'),
  btnWordLayout: $('btn-word-layout'),
  btnWordReader: $('btn-word-reader'),
  wordOutline: $('word-outline'),
  wordStats: $('word-stats'),
  btnWordZoomOut: $('btn-word-zoom-out'),
  btnWordZoomFit: $('btn-word-zoom-fit'),
  btnWordZoomIn: $('btn-word-zoom-in'),
  btnWordFind: $('btn-word-find'),
  btnWordPrint: $('btn-word-print'),

  excelControls: $('excel-controls'),
  btnExcelStyled: $('btn-excel-styled'),
  btnExcelPlain: $('btn-excel-plain'),
  btnExcelZoomOut: $('btn-excel-zoom-out'),
  btnExcelZoomFit: $('btn-excel-zoom-fit'),
  btnExcelZoomIn: $('btn-excel-zoom-in'),
  excelSearch: $('excel-search'),
  excelStats: $('excel-stats'),
  btnExcelCopy: $('btn-excel-copy'),
  btnExcelExport: $('btn-excel-export'),

  findBar: $('find-bar'),
  findInput: $('find-input'),
  findCount: $('find-count'),
  btnFindPrev: $('btn-find-prev'),
  btnFindNext: $('btn-find-next'),
  btnFindClose: $('btn-find-close'),

  pptControls: $('ppt-controls'),
  btnPptList: $('btn-ppt-list'),
  btnPptSlide: $('btn-ppt-slide'),
  pptPager: $('ppt-pager'),
  btnPptPrev: $('btn-ppt-prev'),
  pptPageLabel: $('ppt-page-label'),
  btnPptNext: $('btn-ppt-next'),
  btnPptZoomOut: $('btn-ppt-zoom-out'),
  btnPptZoomFit: $('btn-ppt-zoom-fit'),
  btnPptZoomIn: $('btn-ppt-zoom-in'),
  btnPptNotes: $('btn-ppt-notes'),
  pptNotesPanel: $('ppt-notes-panel'),
  pptNotesTitle: $('ppt-notes-title'),
  pptNotesBody: $('ppt-notes-body'),
  btnPptNotesClose: $('btn-ppt-notes-close'),

  btnAutoFollow: $('btn-auto-follow'),
  btnPickFile: $('btn-pick-file'),
  btnReveal: $('btn-reveal'),
  btnOpenExt: $('btn-open-ext'),
  btnRefresh: $('btn-refresh'),
  btnAttachAi: $('btn-attach-ai'),
  btnCloseCurrent: $('btn-close-current'),
  nativeFileInput: $('native-file-input'),

  excelFormulaBar: $('excel-formula-bar'),
  excelCellRef: $('excel-cell-ref'),
  excelCellVal: $('excel-cell-val'),
  btnCopyCell: $('btn-copy-cell'),

  siblingBar: $('sibling-bar'),
  siblingTabs: $('sibling-tabs'),
  btnRestoreTabs: $('btn-restore-tabs'),
  btnCloseOthers: $('btn-close-others'),
  btnCloseAll: $('btn-close-all'),

  foreignNotice: $('foreign-notice'),
  foreignNoticeText: $('foreign-notice-text'),
  btnForeignSwitch: $('btn-foreign-switch'),
  btnForeignDismiss: $('btn-foreign-dismiss'),

  emptyState: $('empty-state'),
  btnEmptyPick: $('btn-empty-pick'),
  btnEmptyBrowse: $('btn-empty-browse'),
  loadingState: $('loading-state'),
  loadingText: $('loading-text'),
  errorState: $('error-state'),
  errorMessage: $('error-message'),
  btnErrorDismiss: $('btn-error-dismiss'),

  wordView: $('word-view'),
  wordLayoutHost: $('word-layout-host'),
  wordReaderHost: $('word-reader-host'),

  excelView: $('excel-view'),
  excelGridWrap: $('excel-grid-wrap'),
  excelMoreBar: $('excel-more-bar'),
  excelMoreInfo: $('excel-more-info'),
  btnExcelMore: $('btn-excel-more'),
  excelTabs: $('excel-tabs'),

  pptView: $('ppt-view'),
  pptStageHost: $('ppt-stage-host'),

  dragOverlay: $('drag-overlay'),
  toast: $('toast'),
};

// State
const state = {
  connected: false,
  canUpdateContext: false,
  autoFollow: true,
  isBusy: false,
  currentFile: null, // { filePath, fileName, ext, renderExt, category, size, mtimeMs, buffer, csvText, isLocalPick }
  currentDir: '',
  parentDir: null,
  quickDirs: [],
  recent: [],
  conversation: null,
  boundConversationId: '',
  pendingForeignPayload: null,
  conversations: [],
  conversationDocs: [],
  transcriptMtimeMs: 0,
  convExpanded: true,
  recentExpanded: false,
  siblings: [],
  dismissedPaths: new Set(),
  latestDirMtimeMs: 0,

  // Word
  wordMode: 'layout', // 'layout' | 'reader'
  wordZoom: 1,
  wordAutoFit: true,
  wordHeadings: [],

  // Excel
  workbook: null,
  excelStyles: null,
  excelStyledMode: true,
  excelZoom: 1,
  activeSheet: '',
  excelFilter: '',
  excelRowLimit: 500,
  excelSortCol: -1,
  excelSortDir: 0, // 0 | 1 | -1
  selectedCellText: '',

  // Find in page
  findMatches: [],
  findIndex: -1,

  // PPT
  pptMode: 'list', // 'list' | 'slide'
  pptxPreviewer: null,
  pptSlideCount: 0,
  pptCurrentIndex: 0,
  pptZoom: 1,
  pptNotes: [],
  pptShowNotes: false,

  // File entrypoint dedup
  lastFileEntrypointUri: '',
};

let toastTimer = null;
function showToast(msg) {
  els.toast.textContent = msg;
  els.toast.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.add('hidden'), 2400);
}

function formatSize(bytes) {
  if (!bytes && bytes !== 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
}

function badgeLetter(category) {
  if (category === 'word') return 'W';
  if (category === 'excel') return 'X';
  if (category === 'ppt') return 'P';
  return 'F';
}

function getCategoryFromName(name) {
  const lower = name.toLowerCase();
  if (lower.endsWith('.docx') || lower.endsWith('.doc')) return 'word';
  if (
    lower.endsWith('.xlsx') ||
    lower.endsWith('.xls') ||
    lower.endsWith('.xlsm') ||
    lower.endsWith('.csv') ||
    lower.endsWith('.tsv') ||
    lower.endsWith('.ods')
  ) {
    return 'excel';
  }
  if (lower.endsWith('.pptx') || lower.endsWith('.ppt')) return 'ppt';
  return null;
}

function base64ToArrayBuffer(b64) {
  const binary = atob(b64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

function setLoading(visible, text = '正在加载文档...') {
  els.loadingText.textContent = text;
  els.loadingState.classList.toggle('hidden', !visible);
}

function showError(msg) {
  setLoading(false);
  hideAllViews();
  els.errorMessage.textContent = msg || '发生未知错误';
  els.errorState.classList.remove('hidden');
}

function hideAllViews() {
  els.emptyState.classList.add('hidden');
  els.errorState.classList.add('hidden');
  els.wordView.classList.add('hidden');
  els.excelView.classList.add('hidden');
  els.pptView.classList.add('hidden');
  els.wordControls.classList.add('hidden');
  els.excelControls.classList.add('hidden');
  els.pptControls.classList.add('hidden');
}

function setDrawerOpen(open) {
  els.drawer.classList.toggle('collapsed', !open);
  els.btnDrawer.classList.toggle('active', open);
}

function updateHeaderForFile(file) {
  if (!file) {
    els.filePill.classList.add('hidden');
    els.brandTitle.classList.remove('hidden');
    els.btnReveal.classList.add('hidden');
    els.btnOpenExt.classList.add('hidden');
    els.btnRefresh.classList.add('hidden');
    els.btnAttachAi.classList.add('hidden');
    els.btnCloseCurrent.classList.add('hidden');
    return;
  }
  els.brandTitle.classList.add('hidden');
  els.filePill.classList.remove('hidden');
  els.fileBadge.textContent = badgeLetter(file.category);
  els.fileBadge.className = `type-badge ${file.category}`;
  els.fileName.textContent = file.fileName;
  els.fileName.title = file.filePath || file.fileName;
  const suffix = file.convertedFromLegacy ? ' · 已转换' : '';
  els.fileMeta.textContent = `${formatSize(file.size)}${suffix}`;

  const hasLocal = Boolean(file.filePath);
  els.btnReveal.classList.toggle('hidden', !hasLocal);
  els.btnOpenExt.classList.toggle('hidden', !hasLocal);
  els.btnRefresh.classList.toggle('hidden', !hasLocal);
  els.btnAttachAi.classList.toggle('hidden', !(state.canUpdateContext && hasLocal));
  els.btnCloseCurrent.classList.remove('hidden');
}

function formatRelTime(isoStr) {
  if (!isoStr) return '';
  const ts = Date.parse(isoStr);
  if (!ts) return '';
  const diffSec = Math.max(0, Math.floor((Date.now() - ts) / 1000));
  if (diffSec < 60) return '刚刚';
  if (diffSec < 3600) return `${Math.floor(diffSec / 60)}分钟前`;
  if (diffSec < 86400) return `${Math.floor(diffSec / 3600)}小时前`;
  const d = new Date(ts);
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${mm}-${dd}`;
}

// ---------- Drawer rendering ----------
function renderQuickDirs() {
  els.quickDirs.innerHTML = '';
  for (const d of state.quickDirs) {
    const btn = document.createElement('button');
    btn.className = d.isPrimary ? 'quick-chip primary' : 'quick-chip';
    btn.textContent = d.label;
    btn.title = d.path;
    btn.onclick = () => loadDirectory(d.path);
    els.quickDirs.appendChild(btn);
  }
}

function renderConversationDocs() {
  const docs = state.conversationDocs || [];
  els.convDocCount.textContent = String(docs.length);
  els.convCaret.textContent = state.convExpanded ? '▾' : '▸';
  els.convBody.classList.toggle('hidden', !state.convExpanded);

  // Populate conversation switcher dropdown
  els.convSelect.innerHTML = '';
  const convs = state.conversations || [];
  if (convs.length) {
    els.convSelect.classList.remove('hidden');
    for (const c of convs) {
      const opt = document.createElement('option');
      opt.value = c.id;
      const baseTitle = c.title || c.id.slice(0, 8);
      if (c.isProject && c.projectName) {
        opt.textContent = `[项目] ${c.projectName} - ${baseTitle}`;
      } else if (c.isProject) {
        opt.textContent = `[项目] ${baseTitle}`;
      } else {
        opt.textContent = `[对话] ${baseTitle}`;
      }
      if (state.conversation?.id === c.id) {
        opt.selected = true;
      }
      els.convSelect.appendChild(opt);
    }
  } else {
    els.convSelect.classList.add('hidden');
  }

  els.convDocList.innerHTML = '';
  if (!docs.length) {
    const div = document.createElement('div');
    div.className = 'empty-list-msg';
    div.textContent = '当前对话暂无 Office 文档';
    els.convDocList.appendChild(div);
    return;
  }

  const activePath = state.currentFile?.filePath?.toLowerCase();
  for (const item of docs) {
    const btn = document.createElement('button');
    btn.className = 'list-item';
    if (activePath && item.filePath.toLowerCase() === activePath) {
      btn.classList.add('active');
    }
    btn.title = `${item.filePath}\n大小: ${formatSize(item.size)}`;
    const timeText = formatRelTime(item.lastSeenAt || item.modifiedAt) || formatSize(item.size);
    btn.innerHTML = `<span class="mini-badge ${item.category}">${badgeLetter(item.category)}</span><span class="list-item-name"></span><span class="list-item-sub">${timeText}</span>`;
    btn.querySelector('.list-item-name').textContent = item.fileName;
    btn.onclick = () => openServerFile(item.filePath);
    els.convDocList.appendChild(btn);
  }
}

function renderRecent() {
  if (!state.recent.length) {
    els.recentSection.classList.add('hidden');
    return;
  }
  els.recentSection.classList.remove('hidden');
  els.recentCount.textContent = String(state.recent.length);
  els.recentCaret.textContent = state.recentExpanded ? '▾' : '▸';
  els.recentList.classList.toggle('hidden', !state.recentExpanded);

  els.recentList.innerHTML = '';
  const activePath = state.currentFile?.filePath?.toLowerCase();

  for (const item of state.recent) {
    const btn = document.createElement('button');
    btn.className = 'list-item';
    if (activePath && item.filePath.toLowerCase() === activePath) {
      btn.classList.add('active');
    }
    btn.title = item.filePath;
    btn.innerHTML = `<span class="mini-badge ${item.category}">${badgeLetter(item.category)}</span><span class="list-item-name"></span><span class="list-item-sub">${formatSize(item.size)}</span>`;
    btn.querySelector('.list-item-name').textContent = item.fileName;
    btn.onclick = () => openServerFile(item.filePath);
    els.recentList.appendChild(btn);
  }
}

function renderDirectory(listing) {
  if (!listing) return;
  state.currentDir = listing.directory;
  state.parentDir = listing.parent;
  els.currentDirLabel.textContent = listing.directory;
  els.currentDirLabel.title = listing.directory;
  els.btnDirUp.disabled = !listing.parent;
  els.dirCount.textContent = `${listing.totalFiles} 个文档`;

  els.dirList.innerHTML = '';
  const activePath = state.currentFile?.filePath?.toLowerCase();

  if (!listing.folders.length && !listing.files.length) {
    const div = document.createElement('div');
    div.className = 'empty-list-msg';
    div.textContent = '此文件夹下暂无 Office 文档';
    els.dirList.appendChild(div);
    return;
  }

  for (const folder of listing.folders) {
    const btn = document.createElement('button');
    btn.className = 'list-item';
    btn.title = folder.path;
    btn.innerHTML = `<span class="folder-icon">📁</span><span class="list-item-name"></span>`;
    btn.querySelector('.list-item-name').textContent = folder.name;
    btn.onclick = () => loadDirectory(folder.path);
    els.dirList.appendChild(btn);
  }

  for (const file of listing.files) {
    const btn = document.createElement('button');
    btn.className = 'list-item';
    if (activePath && file.path.toLowerCase() === activePath) {
      btn.classList.add('active');
    }
    btn.title = file.path;
    btn.innerHTML = `<span class="mini-badge ${file.category}">${badgeLetter(file.category)}</span><span class="list-item-name"></span><span class="list-item-sub">${formatSize(file.size)}</span>`;
    btn.querySelector('.list-item-name').textContent = file.name;
    btn.onclick = () => openServerFile(file.path);
    els.dirList.appendChild(btn);
  }
}

// ---------- Server RPC helpers ----------
async function callServer(name, args = {}) {
  const res = await app.callServerTool({ name, arguments: args });
  if (res?.isError) {
    const text = res.content?.find((c) => c.type === 'text')?.text || '操作失败';
    throw new Error(text);
  }
  return res?.structuredContent || {};
}

function applyConversationPayload(data, { bind = false } = {}) {
  if (!data) return;
  if (data.conversation !== undefined) {
    state.conversation = data.conversation;
    if (bind || !state.boundConversationId) {
      state.boundConversationId = data.conversation?.id || state.boundConversationId;
    }
  }
  if (Array.isArray(data.conversations)) state.conversations = data.conversations;
  if (Array.isArray(data.conversationDocs)) state.conversationDocs = data.conversationDocs;
  if (typeof data.transcriptMtimeMs === 'number') {
    state.transcriptMtimeMs = data.transcriptMtimeMs;
  }
  if (Array.isArray(data.quickDirs)) {
    state.quickDirs = data.quickDirs;
    renderQuickDirs();
  }
  if (Array.isArray(data.recent)) {
    state.recent = data.recent;
    renderRecent();
  }
  renderConversationDocs();
}

async function loadHome() {
  try {
    const data = await callServer('app_get_home', {});
    applyConversationPayload(data);
    if (!state.currentDir && data.defaultDirectory) {
      await loadDirectory(data.defaultDirectory);
    }
  } catch {
    // ignore
  }
}

async function loadConversation(conversationId) {
  try {
    const data = await callServer(
      'app_get_conversation',
      conversationId ? { conversationId } : {}
    );
    applyConversationPayload(data, { bind: true });
    if (data.listing) {
      renderDirectory(data.listing);
    } else if (data.directory) {
      await loadDirectory(data.directory);
    }
  } catch (err) {
    showToast(`切换对话失败: ${err.message}`);
  }
}

async function loadDirectory(dirPath) {
  try {
    const listing = await callServer('app_list_dir', dirPath ? { dirPath } : {});
    renderDirectory(listing);
  } catch (err) {
    showToast(`打开目录失败: ${err.message}`);
  }
}

function getVisibleSiblings() {
  return (state.siblings || []).filter(
    (item) => !state.dismissedPaths.has(item.filePath.toLowerCase())
  );
}

function clearCurrentPreview() {
  cleanupPpt();
  hideAllViews();
  state.currentFile = null;
  state.workbook = null;
  updateHeaderForFile(null);
  els.emptyState.classList.remove('hidden');
  for (const el of els.dirList.querySelectorAll('.list-item.active')) {
    el.classList.remove('active');
  }
  for (const el of els.recentList.querySelectorAll('.list-item.active')) {
    el.classList.remove('active');
  }
  for (const el of els.convDocList.querySelectorAll('.list-item.active')) {
    el.classList.remove('active');
  }
  renderSiblings();
}

async function closeSiblingTab(filePath) {
  const norm = filePath.toLowerCase();
  const prevVisible = getVisibleSiblings();
  const idx = prevVisible.findIndex((item) => item.filePath.toLowerCase() === norm);
  state.dismissedPaths.add(norm);

  const nextVisible = getVisibleSiblings();
  const isClosingCurrent = state.currentFile?.filePath?.toLowerCase() === norm;

  if (isClosingCurrent) {
    if (nextVisible.length > 0) {
      const target = nextVisible[Math.min(idx, nextVisible.length - 1)];
      await openServerFile(target.filePath);
    } else {
      clearCurrentPreview();
    }
  } else {
    renderSiblings();
  }
}

function closeOtherSiblingTabs() {
  const activeNorm = state.currentFile?.filePath?.toLowerCase();
  for (const item of state.siblings || []) {
    const norm = item.filePath.toLowerCase();
    if (!activeNorm || norm !== activeNorm) {
      state.dismissedPaths.add(norm);
    }
  }
  renderSiblings();
  showToast('已关闭其他文档标签');
}

function closeAllSiblingTabs() {
  for (const item of state.siblings || []) {
    state.dismissedPaths.add(item.filePath.toLowerCase());
  }
  clearCurrentPreview();
  showToast('已关闭全部预览文档');
}

function restoreSiblingTabs() {
  for (const item of state.siblings || []) {
    state.dismissedPaths.delete(item.filePath.toLowerCase());
  }
  renderSiblings();
  showToast('已恢复同目录全部文档标签');
}

function renderSiblings() {
  const all = state.siblings || [];
  const visible = getVisibleSiblings();
  const dismissedCount = all.length - visible.length;

  // Hide entire bar only when there's nothing to switch and nothing dismissed to restore
  if (visible.length === 0 && dismissedCount === 0) {
    els.siblingBar.classList.add('hidden');
    return;
  }
  if (visible.length <= 1 && dismissedCount === 0 && !state.currentFile) {
    els.siblingBar.classList.add('hidden');
    return;
  }

  els.siblingBar.classList.remove('hidden');
  els.siblingTabs.innerHTML = '';
  const activePath = state.currentFile?.filePath?.toLowerCase();

  for (const item of visible) {
    const chip = document.createElement('div');
    chip.className = 'sibling-chip';
    if (activePath && item.filePath.toLowerCase() === activePath) {
      chip.classList.add('active');
    }
    chip.title = item.filePath;

    const mainBtn = document.createElement('button');
    mainBtn.className = 'sibling-chip-main';
    mainBtn.type = 'button';
    mainBtn.innerHTML = `<span class="mini-badge ${item.category}" style="width:15px;height:15px;font-size:9px;">${badgeLetter(item.category)}</span><span class="sibling-chip-name"></span>`;
    mainBtn.querySelector('.sibling-chip-name').textContent = item.fileName;
    mainBtn.onclick = () => openServerFile(item.filePath);

    const closeBtn = document.createElement('button');
    closeBtn.className = 'chip-close';
    closeBtn.type = 'button';
    closeBtn.title = `关闭 ${item.fileName}`;
    closeBtn.textContent = '×';
    closeBtn.onclick = (e) => {
      e.stopPropagation();
      closeSiblingTab(item.filePath);
    };

    chip.appendChild(mainBtn);
    chip.appendChild(closeBtn);
    els.siblingTabs.appendChild(chip);
  }

  els.btnRestoreTabs.classList.toggle('hidden', dismissedCount === 0);
  if (dismissedCount > 0) {
    els.btnRestoreTabs.textContent = `恢复(${dismissedCount})`;
  }
  els.btnCloseOthers.classList.toggle('hidden', visible.length <= 1 || !state.currentFile);
  els.btnCloseAll.classList.toggle('hidden', visible.length === 0);
}

async function openServerFile(filePath, { silent = false } = {}) {
  if (!filePath) return;
  // Re-opening a file explicitly brings it back to the tab strip
  state.dismissedPaths.delete(filePath.toLowerCase());
  state.isBusy = true;
  const lower = filePath.toLowerCase();
  const isLegacy = lower.endsWith('.doc') || lower.endsWith('.ppt');
  if (!silent) {
    setLoading(true, isLegacy ? '正在转换旧版 Office 文档，请稍候...' : '正在读取并渲染文档...');
  }
  try {
    const data = await callServer('app_load_file', { filePath });
    if (data.recent) {
      state.recent = data.recent;
      renderRecent();
    }
    if (data.siblings) {
      state.siblings = data.siblings;
      state.latestDirMtimeMs = Math.max(
        state.latestDirMtimeMs,
        data.siblings[0]?.mtimeMs || 0
      );
    }
    if (data.directory && !state.currentDir) {
      state.currentDir = data.directory;
    }
    const buffer = data.base64 ? base64ToArrayBuffer(data.base64) : null;
    state.currentFile = {
      filePath: data.filePath,
      fileName: data.fileName,
      ext: data.ext,
      renderExt: data.renderExt,
      category: data.category,
      size: data.size,
      mtimeMs: data.mtimeMs || 0,
      convertedFromLegacy: data.convertedFromLegacy,
      buffer,
      csvText: data.csvText,
    };

    // Always collapse drawer when opening a file so document gets maximum width
    setDrawerOpen(false);
    renderSiblings();

    await renderCurrentFile();
    // Highlight active item in directory & conversation doc lists
    for (const listEl of [els.dirList, els.convDocList, els.recentList]) {
      for (const el of listEl.querySelectorAll('.list-item')) {
        const pathTitle = (el.title || '').split('\n')[0].toLowerCase();
        el.classList.toggle('active', pathTitle === data.filePath.toLowerCase());
      }
    }
  } catch (err) {
    if (!silent) showError(err.message);
  } finally {
    state.isBusy = false;
  }
}

async function openLocalPickedFile(file) {
  const category = getCategoryFromName(file.name);
  if (!category) {
    showToast('不支持的文件格式，请选择 .docx / .xlsx / .xls / .csv / .pptx');
    return;
  }
  const ext = '.' + file.name.split('.').pop().toLowerCase();
  if (ext === '.doc' || ext === '.ppt') {
    showToast('旧版 .doc/.ppt 请通过左侧路径或对话打开以自动转换');
    return;
  }
  setLoading(true, `正在渲染 ${file.name}...`);
  try {
    let buffer = null;
    let csvText = null;
    if (ext === '.csv' || ext === '.tsv') {
      const ab = await file.arrayBuffer();
      try {
        csvText = new TextDecoder('utf-8', { fatal: true }).decode(ab);
      } catch {
        csvText = new TextDecoder('gb18030').decode(ab);
      }
    } else {
      buffer = await file.arrayBuffer();
    }
    state.currentFile = {
      filePath: '',
      fileName: file.name,
      ext,
      renderExt: ext,
      category,
      size: file.size,
      convertedFromLegacy: false,
      buffer,
      csvText,
      isLocalPick: true,
    };
    if (window.innerWidth < 760) setDrawerOpen(false);
    await renderCurrentFile();
  } catch (err) {
    showError(`渲染失败: ${err.message}`);
  }
}

async function openFromFileEntrypoint(fileEntry, verifiedLocalPath = '') {
  if (!fileEntry?.resourceUri) return;
  const uri = fileEntry.resourceUri;
  const alreadyLoadedSame = state.lastFileEntrypointUri === uri && Boolean(state.currentFile);

  // If already rendered via host readServerResource in ontoolinput, and ontoolresult now gives a verified local path,
  // enrich metadata (reveal, external open, live reload) without re-rendering!
  if (alreadyLoadedSame) {
    if (verifiedLocalPath && !state.currentFile.filePath) {
      state.currentFile.filePath = verifiedLocalPath;
      updateHeaderForFile(state.currentFile);
      renderSiblings();
    }
    return;
  }

  state.lastFileEntrypointUri = uri;

  // 1. If server already verified this local path exists on disk, load via app_load_file
  //    (supports legacy .doc/.ppt conversion, >10 MiB files, sibling tabs, live auto-follow, reveal & external open)
  if (verifiedLocalPath) {
    els.pathInput.value = verifiedLocalPath;
    await openServerFile(verifiedLocalPath);
    return;
  }

  // 2. Standard MCP Apps file entrypoint read via host resource proxy (works for all host URIs!)
  const fileName = fileEntry.name || 'document';
  const category = getCategoryFromName(fileName);
  const ext = fileName.includes('.') ? '.' + fileName.split('.').pop().toLowerCase() : '';
  if (!category) {
    showError(`不支持的文件格式: ${fileName}`);
    return;
  }
  if (ext === '.doc' || ext === '.ppt') {
    // Wait for ontoolresult's verifiedLocalPath to trigger server-side legacy conversion
    setLoading(true, `正在准备转换旧版文档 ${fileName}...`);
    state.lastFileEntrypointUri = '';
    return;
  }

  setLoading(true, `正在加载 ${fileName}...`);
  try {
    const res = await app.readServerResource({ uri });
    const item = res?.contents?.[0];
    let buffer = null;
    let csvText = null;
    let size = 0;

    if (item?.blob) {
      buffer = base64ToArrayBuffer(item.blob);
      size = buffer.byteLength;
      if (ext === '.csv' || ext === '.tsv') {
        try {
          csvText = new TextDecoder('utf-8', { fatal: true }).decode(buffer);
        } catch {
          csvText = new TextDecoder('gb18030').decode(buffer);
        }
      }
    } else if (typeof item?.text === 'string') {
      csvText = item.text;
      buffer = new TextEncoder().encode(item.text).buffer;
      size = buffer.byteLength;
    } else {
      throw new Error('宿主未返回文件内容');
    }

    state.currentFile = {
      filePath: '',
      fileName,
      ext,
      renderExt: ext,
      category,
      size,
      convertedFromLegacy: false,
      buffer,
      csvText,
    };
    setDrawerOpen(false);
    await renderCurrentFile();
  } catch (err) {
    // Fallback for >10 MiB files or opaque URIs: locate matching file on disk via server
    try {
      const loc = await callServer('app_locate_file', { fileName });
      if (loc?.filePath) {
        els.pathInput.value = loc.filePath;
        await openServerFile(loc.filePath);
        return;
      }
    } catch {
      // ignore locator fallback failure
    }
    state.lastFileEntrypointUri = '';
    showError(`读取 ${fileName} 失败: ${err.message}`);
  }
}

// ---------- Renderers ----------
function closeFindBar() {
  clearFindHighlights();
  els.findBar.classList.add('hidden');
  els.btnWordFind?.classList.remove('active');
}

function clearFindHighlights() {
  for (const mark of document.querySelectorAll('mark.ov-find-hit')) {
    const parent = mark.parentNode;
    if (!parent) continue;
    parent.replaceChild(document.createTextNode(mark.textContent || ''), mark);
    parent.normalize();
  }
  state.findMatches = [];
  state.findIndex = -1;
  if (els.findCount) els.findCount.textContent = '0 / 0';
}

function runFind(query) {
  clearFindHighlights();
  const q = (query || '').trim();
  if (!q || state.currentFile?.category !== 'word') return;
  const root = state.wordMode === 'layout' ? els.wordLayoutHost : els.wordReaderHost;
  if (!root) return;

  const qLower = q.toLowerCase();
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      if (!node.nodeValue || !node.nodeValue.trim()) return NodeFilter.FILTER_REJECT;
      const p = node.parentElement;
      if (!p || p.closest('style, script, math')) return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_ACCEPT;
    },
  });
  const textNodes = [];
  let cur;
  while ((cur = walker.nextNode())) {
    if (cur.nodeValue.toLowerCase().includes(qLower)) textNodes.push(cur);
  }

  const hits = [];
  for (const tn of textNodes) {
    const val = tn.nodeValue;
    const lower = val.toLowerCase();
    const frag = document.createDocumentFragment();
    let idx = 0;
    let pos;
    while ((pos = lower.indexOf(qLower, idx)) !== -1) {
      if (pos > idx) frag.appendChild(document.createTextNode(val.slice(idx, pos)));
      const mark = document.createElement('mark');
      mark.className = 'ov-find-hit';
      mark.textContent = val.slice(pos, pos + q.length);
      frag.appendChild(mark);
      hits.push(mark);
      idx = pos + q.length;
      if (hits.length >= 500) break;
    }
    if (idx < val.length) frag.appendChild(document.createTextNode(val.slice(idx)));
    tn.parentNode?.replaceChild(frag, tn);
    if (hits.length >= 500) break;
  }

  state.findMatches = hits;
  if (hits.length > 0) {
    jumpToFindMatch(0);
  } else {
    els.findCount.textContent = '0 / 0';
  }
}

function jumpToFindMatch(targetIdx) {
  const hits = state.findMatches;
  if (!hits.length) return;
  if (state.findIndex >= 0 && hits[state.findIndex]) {
    hits[state.findIndex].classList.remove('current');
  }
  const nextIdx = ((targetIdx % hits.length) + hits.length) % hits.length;
  state.findIndex = nextIdx;
  const el = hits[nextIdx];
  el.classList.add('current');
  const chunk = el.closest('.docx-chunk');
  if (chunk) chunk.style.contentVisibility = 'visible';
  el.scrollIntoView({ behavior: 'smooth', block: 'center' });
  els.findCount.textContent = `${nextIdx + 1} / ${hits.length}`;
}

async function renderCurrentFile() {
  const file = state.currentFile;
  if (!file) return;

  closeFindBar();
  cleanupPpt();
  hideAllViews();
  updateHeaderForFile(file);

  try {
    if (file.category === 'word') {
      await renderWord(file);
    } else if (file.category === 'excel') {
      await renderExcel(file);
    } else if (file.category === 'ppt') {
      await renderPpt(file);
    }
    setLoading(false);
  } catch (err) {
    showError(`解析 ${file.fileName} 时出错: ${err.message}`);
  }
}

function populateWordOutline(headings) {
  state.wordHeadings = headings || [];
  els.wordOutline.innerHTML = '';
  if (!state.wordHeadings.length) {
    els.wordOutline.classList.add('hidden');
    return;
  }
  const placeholder = document.createElement('option');
  placeholder.value = '';
  placeholder.textContent = `大纲 (${state.wordHeadings.length})`;
  els.wordOutline.appendChild(placeholder);
  for (const h of state.wordHeadings) {
    const opt = document.createElement('option');
    opt.value = h.id;
    const indent = h.level > 1 ? '\u00A0\u00A0'.repeat(Math.min(h.level - 1, 3)) : '';
    opt.textContent = `${indent}${h.text}`;
    els.wordOutline.appendChild(opt);
  }
  els.wordOutline.classList.remove('hidden');
}

// 1. Word Renderer (docx-preview + OMML MathML + mammoth)
async function renderWord(file) {
  els.wordControls.classList.remove('hidden');
  els.wordView.classList.remove('hidden');
  els.btnWordLayout.classList.toggle('active', state.wordMode === 'layout');
  els.btnWordReader.classList.toggle('active', state.wordMode === 'reader');
  els.wordStats.classList.add('hidden');
  els.wordOutline.classList.add('hidden');

  if (state.wordMode === 'layout') {
    els.wordLayoutHost.classList.remove('hidden');
    els.wordReaderHost.classList.add('hidden');
    els.wordLayoutHost.innerHTML = '';

    const prep = await preprocessDocxOmml(file.buffer.slice(0), document);
    const renderOpts = {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      renderAltChunks: true,
      experimental: true,
    };

    const wordDoc = await docxPreview.parseAsync(prep.patchedData, renderOpts);
    const imageCache = new Map();
    const loadTypedImageUrl = async (part, id) => {
      if (!part || !id) return null;
      try {
        const resolvedPath = wordDoc.getPathById(part, id);
        if (!resolvedPath) return null;
        if (imageCache.has(resolvedPath)) return imageCache.get(resolvedPath);
        const b64 = await wordDoc._package.load(resolvedPath, 'base64');
        if (!b64) return null;
        const url = `data:${mimeForImagePath(resolvedPath)};base64,${b64}`;
        imageCache.set(resolvedPath, url);
        return url;
      } catch {
        return null;
      }
    };
    wordDoc.loadDocumentImage = (id, part) => loadTypedImageUrl(part ?? wordDoc.documentPart, id);
    wordDoc.loadNumberingImage = (id) => loadTypedImageUrl(wordDoc.numberingPart, id);

    await docxPreview.renderDocument(wordDoc, els.wordLayoutHost, els.wordLayoutHost, renderOpts);
    hydrateOmmlPlaceholders(els.wordLayoutHost, document, prep.mathMap, prep.nonce);
    sanitizeDocxDom(els.wordLayoutHost);
    for (const img of els.wordLayoutHost.querySelectorAll('img')) {
      img.decoding = 'async';
      img.style.maxWidth = '100%';
      if (!img.style.height || img.style.height === 'auto') img.style.height = 'auto';
    }
    chunkDocxArticles(els.wordLayoutHost, document);

    const { headings, pages, wordsApprox } = extractWordOutlineAndStats(els.wordLayoutHost);
    populateWordOutline(headings);
    const mathNote = prep.totalOmathCount > 0 ? ` · ${prep.totalOmathCount} 公式` : '';
    els.wordStats.textContent = `${pages} 页 · ${wordsApprox.toLocaleString()} 字${mathNote}`;
    els.wordStats.classList.remove('hidden');

    if (state.wordAutoFit) {
      applyWordFitWidth();
    } else {
      applyWordZoom();
    }
  } else {
    els.wordLayoutHost.classList.add('hidden');
    els.wordReaderHost.classList.remove('hidden');
    els.wordReaderHost.innerHTML = '';

    const result = await mammoth.convertToHtml({ arrayBuffer: file.buffer.slice(0) });
    els.wordReaderHost.innerHTML =
      result.value || '<p style="color:var(--text-tertiary)">文档内容为空</p>';
    sanitizeDocxDom(els.wordReaderHost);
    const { headings, wordsApprox } = extractWordOutlineAndStats(els.wordReaderHost);
    populateWordOutline(headings);
    els.wordStats.textContent = `${wordsApprox.toLocaleString()} 字`;
    els.wordStats.classList.remove('hidden');
  }
}

function applyWordFitWidth() {
  const firstPage = els.wordLayoutHost.querySelector('section.docx');
  if (!firstPage) return;
  const pageWidth = firstPage.offsetWidth || 794;
  const availWidth = Math.max(240, els.wordLayoutHost.clientWidth - 28);
  const scale = Math.min(1.15, Math.max(0.35, availWidth / pageWidth));
  state.wordZoom = Number(scale.toFixed(2));
  state.wordAutoFit = true;
  applyWordZoom();
}

function applyWordZoom() {
  els.btnWordZoomFit.textContent = `${Math.round(state.wordZoom * 100)}%`;
  const wrapper = els.wordLayoutHost.querySelector('.docx-wrapper');
  if (!wrapper) return;
  wrapper.style.zoom = String(state.wordZoom);
}

// 2. Excel Renderer (SheetJS)
function colIndexToLetter(idx) {
  let s = '';
  let n = idx;
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

async function renderExcel(file) {
  els.excelControls.classList.remove('hidden');
  els.excelView.classList.remove('hidden');
  els.excelFormulaBar.classList.add('hidden');
  els.excelSearch.value = '';
  state.excelFilter = '';
  state.excelRowLimit = 500;
  state.excelSortCol = -1;
  state.excelSortDir = 0;
  state.selectedCellText = '';
  state.excelZoom = 1;

  let wb;
  if (file.renderExt === '.csv' || file.renderExt === '.tsv') {
    wb = XLSX.read(file.csvText || '', { type: 'string' });
    state.excelStyles = null;
  } else {
    wb = XLSX.read(new Uint8Array(file.buffer), { type: 'array', cellDates: true });
    if (file.renderExt === '.xlsx' || file.renderExt === '.xlsm') {
      state.excelStyles = await parseXlsxStyles(file.buffer);
    } else {
      state.excelStyles = null;
    }
  }
  state.workbook = wb;
  state.activeSheet = wb.SheetNames[0] || '';
  updateExcelModeButtons();
  renderExcelTabs();
  renderActiveSheet();
}

function updateExcelModeButtons() {
  const hasStyles = Boolean(state.excelStyles);
  const useStyled = hasStyles && state.excelStyledMode;
  els.btnExcelStyled.classList.toggle('active', useStyled);
  els.btnExcelPlain.classList.toggle('active', !useStyled);
  els.btnExcelStyled.disabled = !hasStyles;
}

function applyExcelZoom() {
  els.btnExcelZoomFit.textContent = `${Math.round(state.excelZoom * 100)}%`;
  const table = els.excelGridWrap.querySelector('table.excel-table');
  if (table) {
    table.style.zoom = String(state.excelZoom);
  }
}

function renderExcelTabs() {
  els.excelTabs.innerHTML = '';
  const names = state.workbook?.SheetNames || [];
  for (const name of names) {
    const btn = document.createElement('button');
    btn.className = 'sheet-tab';
    if (name === state.activeSheet) btn.classList.add('active');
    btn.textContent = name;
    btn.onclick = () => {
      state.activeSheet = name;
      state.excelRowLimit = 500;
      state.excelSortCol = -1;
      state.excelSortDir = 0;
      renderExcelTabs();
      renderActiveSheet();
    };
    els.excelTabs.appendChild(btn);
  }
}

function renderActiveSheet() {
  const wb = state.workbook;
  if (!wb || !state.activeSheet) {
    els.excelGridWrap.innerHTML = '<div class="empty-list-msg">工作簿为空</div>';
    return;
  }
  const sheet = wb.Sheets[state.activeSheet];
  if (!sheet || !sheet['!ref']) {
    els.excelGridWrap.innerHTML = '<div class="empty-list-msg">此工作表没有内容</div>';
    els.excelStats.textContent = '0 行';
    els.excelMoreBar.classList.add('hidden');
    return;
  }

  const sheetStyle =
    state.excelStyledMode && state.excelStyles
      ? state.excelStyles.sheets.get(state.activeSheet) || null
      : null;
  const useStyled = Boolean(sheetStyle);
  els.excelGridWrap.classList.toggle('excel-styled-wrap', useStyled);

  const range = XLSX.utils.decode_range(sheet['!ref']);
  if (useStyled) {
    if (sheetStyle.maxStyledRow > range.e.r) {
      range.e.r = Math.min(sheetStyle.maxStyledRow, range.e.r + 30);
    }
    if (sheetStyle.maxStyledCol > range.e.c) {
      range.e.c = Math.min(sheetStyle.maxStyledCol, range.e.c + 15);
    }
  }
  const totalRows = range.e.r - range.s.r + 1;
  const totalCols = Math.min(range.e.c - range.s.c + 1, 100);
  const filter = state.excelFilter.trim().toLowerCase();
  const isSorted = state.excelSortCol >= 0 && state.excelSortDir !== 0;

  // Build visible column list (respecting hidden columns in styled mode)
  const visibleCols = [];
  for (let cOffset = 0; cOffset < totalCols; cOffset++) {
    const c = range.s.c + cOffset;
    if (useStyled && sheetStyle.cols.get(c)?.hidden) continue;
    visibleCols.push(c);
  }

  // Build merge lookup (disabled while filtering or sorting so rows remain clean)
  const mergeMap = new Map();
  const skipSet = new Set();
  if (!filter && !isSorted && Array.isArray(sheet['!merges'])) {
    for (const m of sheet['!merges']) {
      const key = `${m.s.r},${m.s.c}`;
      mergeMap.set(key, {
        rowspan: m.e.r - m.s.r + 1,
        colspan: m.e.c - m.s.c + 1,
      });
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (r !== m.s.r || c !== m.s.c) {
            skipSet.add(`${r},${c}`);
          }
        }
      }
    }
  }

  const table = document.createElement('table');
  table.className = 'excel-table';
  if (useStyled) {
    table.classList.add('excel-styled');
    if (!sheetStyle.showGridLines) table.classList.add('no-gridlines');
    if (state.excelStyles?.baseFont) {
      applyFontToElement(table, state.excelStyles.baseFont);
    }

    const colgroup = document.createElement('colgroup');
    const rowNumCol = document.createElement('col');
    rowNumCol.style.width = '42px';
    colgroup.appendChild(rowNumCol);

    let totalWidthPx = 42;
    for (const c of visibleCols) {
      const col = document.createElement('col');
      const colInfo = sheetStyle.cols.get(c);
      const w = colInfo?.widthPx || sheetStyle.defaultColWidthPx || 84;
      col.style.width = `${w}px`;
      totalWidthPx += w;
      colgroup.appendChild(col);
    }
    table.style.width = `${totalWidthPx}px`;
    table.appendChild(colgroup);
  }

  const thead = document.createElement('thead');
  const headTr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.className = 'row-num corner-cell';
  corner.textContent = '#';
  headTr.appendChild(corner);

  for (const c of visibleCols) {
    const th = document.createElement('th');
    th.className = 'sortable-th';
    const arrow =
      state.excelSortCol === c
        ? state.excelSortDir === 1
          ? ' ▲'
          : state.excelSortDir === -1
            ? ' ▼'
            : ''
        : '';
    th.textContent = colIndexToLetter(c) + arrow;
    th.title = '点击按此列排序 (升序 / 降序 / 还原)';
    th.onclick = () => {
      if (state.excelSortCol !== c) {
        state.excelSortCol = c;
        state.excelSortDir = 1;
      } else if (state.excelSortDir === 1) {
        state.excelSortDir = -1;
      } else {
        state.excelSortCol = -1;
        state.excelSortDir = 0;
      }
      renderActiveSheet();
    };
    headTr.appendChild(th);
  }
  thead.appendChild(headTr);
  table.appendChild(thead);

  // Build row order (pin row 0 as header when sorting body rows)
  let rowIndices = [];
  for (let rOffset = 0; rOffset < totalRows; rOffset++) {
    const r = range.s.r + rOffset;
    const rowInfo = useStyled ? sheetStyle.rows.get(r) : null;
    if (useStyled && rowInfo?.hidden && !filter) continue;
    rowIndices.push(r);
  }

  if (isSorted && rowIndices.length > 1) {
    const headerRow = rowIndices[0];
    const bodyRows = rowIndices.slice(1);
    const sortC = state.excelSortCol;
    const dir = state.excelSortDir;
    bodyRows.sort((ra, rb) => {
      const ca = sheet[XLSX.utils.encode_cell({ r: ra, c: sortC })];
      const cb = sheet[XLSX.utils.encode_cell({ r: rb, c: sortC })];
      const va = ca ? (ca.t === 'n' ? ca.v : XLSX.utils.format_cell(ca)) : '';
      const vb = cb ? (cb.t === 'n' ? cb.v : XLSX.utils.format_cell(cb)) : '';
      if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * dir;
      const na = Number(va);
      const nb = Number(vb);
      if (va !== '' && vb !== '' && Number.isFinite(na) && Number.isFinite(nb)) {
        return (na - nb) * dir;
      }
      return String(va).localeCompare(String(vb), 'zh-CN') * dir;
    });
    rowIndices = [headerRow, ...bodyRows];
  }

  const tbody = document.createElement('tbody');
  let renderedCount = 0;
  let matchedCount = 0;

  for (const r of rowIndices) {
    const rowInfo = useStyled ? sheetStyle.rows.get(r) : null;

    if (filter) {
      let hit = false;
      for (const c of visibleCols) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = sheet[addr];
        if (cell) {
          const text = XLSX.utils.format_cell(cell);
          if (text.toLowerCase().includes(filter)) {
            hit = true;
            break;
          }
        }
      }
      if (!hit) continue;
    }

    matchedCount++;
    if (renderedCount >= state.excelRowLimit) continue;

    const tr = document.createElement('tr');
    if (useStyled) {
      const h = rowInfo?.heightPx || sheetStyle.defaultRowHeightPx;
      if (h) tr.style.height = `${h}px`;
    }
    const rowHeader = document.createElement('td');
    rowHeader.className = 'row-num';
    rowHeader.textContent = String(r + 1);
    tr.appendChild(rowHeader);

    for (const c of visibleCols) {
      const key = `${r},${c}`;
      if (skipSet.has(key)) continue;

      const td = document.createElement('td');
      const merge = mergeMap.get(key);
      if (merge) {
        if (merge.rowspan > 1) td.rowSpan = merge.rowspan;
        if (merge.colspan > 1) td.colSpan = merge.colspan;
      }

      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr];
      const formatted = cell ? XLSX.utils.format_cell(cell) : '';
      const richRuns = useStyled ? sheetStyle.cellRichText.get(key) : null;
      if (richRuns && richRuns.length > 0) {
        renderRichTextToCell(td, richRuns);
      } else if (cell) {
        td.textContent = formatted;
      }
      if (cell && cell.t === 'n') td.classList.add('num-cell');

      if (useStyled) {
        applyExcelCellStyle(td, state.excelStyles, sheetStyle, r, c, merge, cell?.t === 'n');
      }

      td.onclick = () => {
        const prevSel = tbody.querySelector('td.selected-cell');
        if (prevSel) prevSel.classList.remove('selected-cell');
        td.classList.add('selected-cell');
        const displayFormula = cell?.f ? `=${cell.f}` : formatted;
        state.selectedCellText = displayFormula;
        els.excelCellRef.textContent = addr;
        els.excelCellVal.textContent = displayFormula || '(空)';
        els.excelCellVal.title = displayFormula;
        els.excelFormulaBar.classList.remove('hidden');
      };
      tr.appendChild(td);
    }

    tbody.appendChild(tr);
    renderedCount++;
  }

  table.appendChild(tbody);
  els.excelGridWrap.innerHTML = '';
  els.excelGridWrap.appendChild(table);
  applyExcelZoom();

  els.excelStats.textContent = filter
    ? `${matchedCount} / ${totalRows} 行`
    : `${totalRows} 行 × ${totalCols} 列`;

  if (matchedCount > renderedCount) {
    els.excelMoreInfo.textContent = `当前显示前 ${renderedCount} 行，共 ${matchedCount} 行`;
    els.excelMoreBar.classList.remove('hidden');
  } else {
    els.excelMoreBar.classList.add('hidden');
  }
}

// 3. PowerPoint Renderer (pptx-preview + Speaker Notes)
function cleanupPpt() {
  if (state.pptxPreviewer) {
    try {
      state.pptxPreviewer.destroy();
    } catch {
      // ignore
    }
    state.pptxPreviewer = null;
  }
  els.pptStageHost.innerHTML = '';
  els.pptNotesPanel.classList.add('hidden');
  els.btnPptNotes.classList.add('hidden');
}

async function extractPptSpeakerNotes(buffer) {
  const notes = [];
  try {
    const zip = await JSZip.loadAsync(buffer.slice(0));
    const noteKeys = Object.keys(zip.files)
      .filter((k) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(k))
      .sort((a, b) => Number(a.match(/(\d+)\.xml$/)?.[1] || 0) - Number(b.match(/(\d+)\.xml$/)?.[1] || 0));

    for (const k of noteKeys) {
      const idx = Number(k.match(/(\d+)\.xml$/)?.[1] || 0);
      const xml = await zip.files[k].async('string');
      const text = [...xml.matchAll(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g)]
        .map((m) =>
          m[1]
            .replace(/&amp;/g, '&')
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/&quot;/g, '"')
        )
        .join('')
        .trim();
      if (text) notes.push({ slide: idx, text });
    }
  } catch {
    // ignore notes extraction failure
  }
  return notes;
}

function applyPptZoom() {
  els.btnPptZoomFit.textContent = `${Math.round(state.pptZoom * 100)}%`;
  const wrapper = els.pptStageHost.querySelector('.pptx-preview-wrapper');
  if (wrapper) {
    wrapper.style.zoom = String(state.pptZoom);
  }
}

function renderPptNotes() {
  const notes = state.pptNotes || [];
  const hasNotes = notes.length > 0;
  els.btnPptNotes.classList.toggle('hidden', !hasNotes);
  els.btnPptNotes.classList.toggle('active', state.pptShowNotes);
  if (!hasNotes || !state.pptShowNotes) {
    els.pptNotesPanel.classList.add('hidden');
    return;
  }
  els.pptNotesPanel.classList.remove('hidden');
  if (state.pptMode === 'slide') {
    const curSlide = (state.pptxPreviewer?.currentIndex ?? state.pptCurrentIndex) + 1;
    els.pptNotesTitle.textContent = `第 ${curSlide} 页演讲者备注`;
    const match = notes.find((n) => n.slide === curSlide);
    els.pptNotesBody.textContent = match ? match.text : '（本页无演讲者备注）';
  } else {
    els.pptNotesTitle.textContent = `全部演讲者备注 (${notes.length} 页)`;
    els.pptNotesBody.textContent = notes
      .map((n) => `【第 ${n.slide} 页】\n${n.text}`)
      .join('\n\n');
  }
}

async function extractPptSlideAspect(buffer) {
  try {
    const zip = await JSZip.loadAsync(buffer.slice(0));
    const presFile = zip.file('ppt/presentation.xml');
    if (!presFile) return 9 / 16;
    const xml = await presFile.async('string');
    const m = /<[^>]*sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/i.exec(xml) ||
      /<[^>]*sldSz\b[^>]*\bcy="(\d+)"[^>]*\bcx="(\d+)"/i.exec(xml);
    if (m) {
      const isCyFirst = /cy="\d+"[^>]*cx="\d+"/i.test(m[0]);
      const cx = Number(isCyFirst ? m[2] : m[1]);
      const cy = Number(isCyFirst ? m[1] : m[2]);
      if (cx > 0 && cy > 0) return cy / cx;
    }
  } catch {
    // fallback to 16:9
  }
  return 9 / 16;
}

async function renderPpt(file) {
  cleanupPpt();
  els.pptControls.classList.remove('hidden');
  els.pptView.classList.remove('hidden');
  els.btnPptList.classList.toggle('active', state.pptMode === 'list');
  els.btnPptSlide.classList.toggle('active', state.pptMode === 'slide');
  els.pptPager.classList.toggle('hidden', state.pptMode !== 'slide');
  state.pptZoom = 1;

  const aspect = await extractPptSlideAspect(file.buffer);
  const availWidth = Math.max(300, els.pptStageHost.clientWidth - 36);
  const slideWidth = Math.min(1280, availWidth);
  const slideHeight = Math.round(slideWidth * aspect);

  const previewer = initPptxPreview(els.pptStageHost, {
    width: slideWidth,
    height: slideHeight,
    mode: state.pptMode,
  });
  state.pptxPreviewer = previewer;
  await previewer.preview(file.buffer.slice(0));

  state.pptSlideCount = previewer.slideCount || 0;
  state.pptCurrentIndex = previewer.currentIndex || 0;
  state.pptNotes = await extractPptSpeakerNotes(file.buffer);
  applyPptZoom();
  updatePptPager();
  renderPptNotes();
}

function updatePptPager() {
  const total = state.pptSlideCount || 0;
  const cur = total > 0 ? (state.pptxPreviewer?.currentIndex ?? state.pptCurrentIndex) + 1 : 0;
  els.pptPageLabel.textContent = `${cur} / ${total}`;
  els.btnPptPrev.disabled = cur <= 1;
  els.btnPptNext.disabled = cur >= total;
  if (state.pptShowNotes) renderPptNotes();
}

// ---------- Event Listeners ----------
els.btnDrawer.onclick = () => {
  setDrawerOpen(els.drawer.classList.contains('collapsed'));
};

els.btnAutoFollow.onclick = () => {
  state.autoFollow = !state.autoFollow;
  els.btnAutoFollow.classList.toggle('active', state.autoFollow);
  showToast(
    state.autoFollow
      ? '已开启自动跟随：生成新版或修改文档时将自动刷新'
      : '已暂停自动跟随'
  );
};

els.btnEmptyBrowse.onclick = () => setDrawerOpen(true);

els.btnPickFile.onclick = () => els.nativeFileInput.click();
els.btnEmptyPick.onclick = () => els.nativeFileInput.click();
els.nativeFileInput.onchange = (e) => {
  const f = e.target.files?.[0];
  if (f) openLocalPickedFile(f);
  e.target.value = '';
};

els.pathForm.onsubmit = async (e) => {
  e.preventDefault();
  const val = els.pathInput.value.trim().replace(/^["']|["']$/g, '');
  if (!val) return;
  if (getCategoryFromName(val)) {
    await openServerFile(val);
  } else {
    await loadDirectory(val);
  }
};

els.btnDirUp.onclick = () => {
  if (state.parentDir) loadDirectory(state.parentDir);
};

els.convHeader.onclick = () => {
  state.convExpanded = !state.convExpanded;
  renderConversationDocs();
};

els.btnRefreshConv.onclick = async (e) => {
  e.stopPropagation();
  await loadConversation(state.conversation?.id);
  showToast('已刷新当前对话文档列表');
};

els.convSelect.onchange = (e) => {
  const id = e.target.value;
  if (id) loadConversation(id);
};

els.recentHeader.onclick = () => {
  state.recentExpanded = !state.recentExpanded;
  renderRecent();
};

els.btnClearRecent.onclick = async (e) => {
  e.stopPropagation();
  try {
    const data = await callServer('app_remove_recent', {});
    state.recent = data.recent || [];
    renderRecent();
  } catch {
    // ignore
  }
};

els.btnRefresh.onclick = () => {
  if (state.currentFile?.filePath) {
    openServerFile(state.currentFile.filePath);
  }
};

els.btnReveal.onclick = async () => {
  if (!state.currentFile?.filePath) return;
  try {
    await callServer('app_reveal_in_explorer', { filePath: state.currentFile.filePath });
    showToast('已在文件管理器中定位该文件');
  } catch (err) {
    showToast(`定位失败: ${err.message}`);
  }
};

els.btnOpenExt.onclick = async () => {
  if (!state.currentFile?.filePath) return;
  try {
    await callServer('app_open_external', { filePath: state.currentFile.filePath });
    showToast('已调用系统默认程序打开');
  } catch (err) {
    showToast(`外部打开失败: ${err.message}`);
  }
};

els.btnCopyCell.onclick = async () => {
  if (!state.selectedCellText) return;
  try {
    await navigator.clipboard.writeText(state.selectedCellText);
    showToast('已复制单元格内容');
  } catch {
    showToast('复制失败，请手动选中复制');
  }
};

els.btnCloseCurrent.onclick = () => {
  if (state.currentFile?.filePath) {
    closeSiblingTab(state.currentFile.filePath);
  } else {
    clearCurrentPreview();
  }
};

els.btnRestoreTabs.onclick = () => restoreSiblingTabs();
els.btnCloseOthers.onclick = () => closeOtherSiblingTabs();
els.btnCloseAll.onclick = () => closeAllSiblingTabs();

els.btnAttachAi.onclick = async () => {
  if (!state.currentFile?.filePath || !state.canUpdateContext) return;
  const selectedText = (window.getSelection()?.toString() || '').trim().slice(0, 1500);
  const contextText = selectedText
    ? `用户正在 Office Viewer 侧边栏查看文件 ${state.currentFile.filePath}，并引用了以下选中片段：\n> ${selectedText.replace(/\n+/g, '\n> ')}`
    : `用户正在 Office Viewer 侧边栏查看文件: ${state.currentFile.filePath}`;
  try {
    await app.updateModelContext({
      content: [{ type: 'text', text: contextText }],
    });
    showToast(selectedText ? '已将文件与选中摘录附加到下一条对话' : '已将当前文件路径附加到下一条对话');
  } catch (err) {
    showToast(`附加失败: ${err.message}`);
  }
};

els.btnErrorDismiss.onclick = () => {
  els.errorState.classList.add('hidden');
  if (!state.currentFile) {
    els.emptyState.classList.remove('hidden');
  }
};

// Word controls
els.wordOutline.onchange = (e) => {
  const id = e.target.value;
  if (!id) return;
  const hit = state.wordHeadings.find((h) => h.id === id);
  if (hit?.element) {
    const chunk = hit.element.closest('.docx-chunk');
    if (chunk) chunk.style.contentVisibility = 'visible';
    hit.element.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  e.target.selectedIndex = 0;
};
els.btnWordFind.onclick = () => {
  if (els.findBar.classList.contains('hidden')) {
    els.findBar.classList.remove('hidden');
    els.btnWordFind.classList.add('active');
    els.findInput.focus();
    els.findInput.select();
  } else {
    closeFindBar();
  }
};
els.btnWordPrint.onclick = () => window.print();
els.findInput.oninput = () => runFind(els.findInput.value);
els.findInput.onkeydown = (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    jumpToFindMatch(state.findIndex + (e.shiftKey ? -1 : 1));
  } else if (e.key === 'Escape') {
    e.preventDefault();
    closeFindBar();
  }
};
els.btnFindPrev.onclick = () => jumpToFindMatch(state.findIndex - 1);
els.btnFindNext.onclick = () => jumpToFindMatch(state.findIndex + 1);
els.btnFindClose.onclick = () => closeFindBar();

els.btnExcelCopy.onclick = async () => {
  const sheet = state.workbook?.Sheets?.[state.activeSheet];
  if (!sheet) return;
  try {
    const tsv = XLSX.utils.sheet_to_csv(sheet, { FS: '\t', blankrows: false });
    await navigator.clipboard.writeText(tsv);
    showToast(`已复制「${state.activeSheet}」表格内容`);
  } catch {
    showToast('复制失败');
  }
};
els.btnExcelExport.onclick = () => {
  const sheet = state.workbook?.Sheets?.[state.activeSheet];
  if (!sheet) return;
  const csv = '\uFEFF' + XLSX.utils.sheet_to_csv(sheet);
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const baseName = (state.currentFile?.fileName || 'sheet').replace(/\.[^.]+$/, '');
  a.href = url;
  a.download = `${baseName}_${state.activeSheet}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  showToast(`已导出 ${a.download}`);
};

// Word controls
els.btnWordLayout.onclick = () => {
  if (state.wordMode === 'layout') return;
  state.wordMode = 'layout';
  renderCurrentFile();
};
els.btnWordReader.onclick = () => {
  if (state.wordMode === 'reader') return;
  state.wordMode = 'reader';
  renderCurrentFile();
};
els.btnWordZoomOut.onclick = () => {
  state.wordAutoFit = false;
  state.wordZoom = Math.max(0.4, Number((state.wordZoom - 0.1).toFixed(2)));
  applyWordZoom();
};
els.btnWordZoomIn.onclick = () => {
  state.wordAutoFit = false;
  state.wordZoom = Math.min(2.0, Number((state.wordZoom + 0.1).toFixed(2)));
  applyWordZoom();
};
els.btnWordZoomFit.onclick = () => applyWordFitWidth();

// Excel controls
els.btnExcelStyled.onclick = () => {
  if (!state.excelStyles || state.excelStyledMode) return;
  state.excelStyledMode = true;
  updateExcelModeButtons();
  renderActiveSheet();
};
els.btnExcelPlain.onclick = () => {
  if (!state.excelStyledMode) return;
  state.excelStyledMode = false;
  updateExcelModeButtons();
  renderActiveSheet();
};
els.btnExcelZoomOut.onclick = () => {
  state.excelZoom = Math.max(0.4, Number((state.excelZoom - 0.1).toFixed(2)));
  applyExcelZoom();
};
els.btnExcelZoomIn.onclick = () => {
  state.excelZoom = Math.min(2.5, Number((state.excelZoom + 0.1).toFixed(2)));
  applyExcelZoom();
};
els.btnExcelZoomFit.onclick = () => {
  state.excelZoom = 1;
  applyExcelZoom();
};

let searchDebounce = null;
els.excelSearch.oninput = (e) => {
  clearTimeout(searchDebounce);
  searchDebounce = setTimeout(() => {
    state.excelFilter = e.target.value;
    state.excelRowLimit = 500;
    renderActiveSheet();
  }, 150);
};
els.btnExcelMore.onclick = () => {
  state.excelRowLimit += 1000;
  renderActiveSheet();
};

// PPT controls
els.btnPptList.onclick = () => {
  if (state.pptMode === 'list') return;
  state.pptMode = 'list';
  renderCurrentFile();
};
els.btnPptSlide.onclick = () => {
  if (state.pptMode === 'slide') return;
  state.pptMode = 'slide';
  renderCurrentFile();
};
els.btnPptPrev.onclick = () => {
  if (!state.pptxPreviewer) return;
  state.pptxPreviewer.renderPreSlide();
  updatePptPager();
};
els.btnPptNext.onclick = () => {
  if (!state.pptxPreviewer) return;
  state.pptxPreviewer.renderNextSlide();
  updatePptPager();
};
els.btnPptZoomOut.onclick = () => {
  state.pptZoom = Math.max(0.4, Number((state.pptZoom - 0.1).toFixed(2)));
  applyPptZoom();
};
els.btnPptZoomIn.onclick = () => {
  state.pptZoom = Math.min(2.5, Number((state.pptZoom + 0.1).toFixed(2)));
  applyPptZoom();
};
els.btnPptZoomFit.onclick = () => {
  state.pptZoom = 1;
  applyPptZoom();
};
els.btnPptNotes.onclick = () => {
  state.pptShowNotes = !state.pptShowNotes;
  renderPptNotes();
};
els.btnPptNotesClose.onclick = () => {
  state.pptShowNotes = false;
  renderPptNotes();
};

// Smooth Ctrl + Wheel zoom for Word & PowerPoint
window.addEventListener(
  'wheel',
  (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    const cat = state.currentFile?.category;
    if (cat === 'word' && state.wordMode === 'layout') {
      e.preventDefault();
      state.wordAutoFit = false;
      const step = e.deltaY < 0 ? 0.08 : -0.08;
      state.wordZoom = Math.min(2.5, Math.max(0.4, Number((state.wordZoom + step).toFixed(2))));
      applyWordZoom();
    } else if (cat === 'excel') {
      e.preventDefault();
      const step = e.deltaY < 0 ? 0.08 : -0.08;
      state.excelZoom = Math.min(2.5, Math.max(0.4, Number((state.excelZoom + step).toFixed(2))));
      applyExcelZoom();
    } else if (cat === 'ppt') {
      e.preventDefault();
      const step = e.deltaY < 0 ? 0.08 : -0.08;
      state.pptZoom = Math.min(2.5, Math.max(0.4, Number((state.pptZoom + step).toFixed(2))));
      applyPptZoom();
    }
  },
  { passive: false }
);

window.addEventListener('keydown', (e) => {
  if (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA') return;

  // Ctrl/Cmd + F in-document search (Word)
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
    if (state.currentFile?.category === 'word') {
      e.preventDefault();
      els.findBar.classList.remove('hidden');
      els.btnWordFind.classList.add('active');
      els.findInput.focus();
      els.findInput.select();
    }
    return;
  }

  // Ctrl/Cmd + (+/-/0) zoom shortcuts
  if (e.ctrlKey || e.metaKey) {
    const cat = state.currentFile?.category;
    if (e.key === '=' || e.key === '+') {
      if (cat === 'word' && state.wordMode === 'layout') {
        e.preventDefault();
        state.wordAutoFit = false;
        state.wordZoom = Math.min(2.5, Number((state.wordZoom + 0.1).toFixed(2)));
        applyWordZoom();
      } else if (cat === 'excel') {
        e.preventDefault();
        state.excelZoom = Math.min(2.5, Number((state.excelZoom + 0.1).toFixed(2)));
        applyExcelZoom();
      } else if (cat === 'ppt') {
        e.preventDefault();
        state.pptZoom = Math.min(2.5, Number((state.pptZoom + 0.1).toFixed(2)));
        applyPptZoom();
      }
      return;
    }
    if (e.key === '-') {
      if (cat === 'word' && state.wordMode === 'layout') {
        e.preventDefault();
        state.wordAutoFit = false;
        state.wordZoom = Math.max(0.4, Number((state.wordZoom - 0.1).toFixed(2)));
        applyWordZoom();
      } else if (cat === 'excel') {
        e.preventDefault();
        state.excelZoom = Math.max(0.4, Number((state.excelZoom - 0.1).toFixed(2)));
        applyExcelZoom();
      } else if (cat === 'ppt') {
        e.preventDefault();
        state.pptZoom = Math.max(0.4, Number((state.pptZoom - 0.1).toFixed(2)));
        applyPptZoom();
      }
      return;
    }
    if (e.key === '0') {
      if (cat === 'word' && state.wordMode === 'layout') {
        e.preventDefault();
        applyWordFitWidth();
      } else if (cat === 'excel') {
        e.preventDefault();
        state.excelZoom = 1;
        applyExcelZoom();
      } else if (cat === 'ppt') {
        e.preventDefault();
        state.pptZoom = 1;
        applyPptZoom();
      }
      return;
    }
  }

  if (state.currentFile?.category === 'ppt' && state.pptMode === 'slide' && state.pptxPreviewer) {
    if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      e.preventDefault();
      state.pptxPreviewer.renderPreSlide();
      updatePptPager();
    } else if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') {
      e.preventDefault();
      state.pptxPreviewer.renderNextSlide();
      updatePptPager();
    }
  }
});

// Drag & Drop support (OS Explorer files + Antigravity chat file links/chips + text paths)
function extractOfficePathFromString(raw) {
  if (!raw || typeof raw !== 'string') return '';
  let text = raw.trim();
  if (!text) return '';

  // Handle @[path] mention format
  const mentionMatch = text.match(/@\[([^\]]+)\]/);
  if (mentionMatch) {
    text = mentionMatch[1].trim();
  }

  // Handle file:/// URI (possibly inside HTML href or uri-list)
  const fileUriMatch = text.match(
    /file:\/\/\/?([^\s"'<>#?]+?\.(?:docx|doc|xlsx|xls|csv|pptx|ppt))/i
  );
  if (fileUriMatch) {
    let p = fileUriMatch[1];
    try {
      p = decodeURIComponent(p);
    } catch {
      // keep raw
    }
    if (/^[A-Za-z]:/.test(p)) {
      return p.replace(/\//g, '\\');
    }
    if (/^\/[A-Za-z]:/.test(p)) {
      return p.slice(1).replace(/\//g, '\\');
    }
    return '/' + p.replace(/^\/+/, '');
  }

  // Handle Windows absolute path (with single or escaped backslashes or forward slashes)
  const unescaped = text.replace(/\\\\/g, '\\');
  const winMatch = unescaped.match(
    /([A-Za-z]:[\\/][^"'`<>\r\n|*?\t]+?\.(?:docx|doc|xlsx|xls|csv|pptx|ppt))/i
  );
  if (winMatch) {
    let p = winMatch[1];
    try {
      p = decodeURIComponent(p);
    } catch {
      // keep raw
    }
    return p.replace(/\//g, '\\');
  }

  // Handle bare filename (e.g. "example.docx") by resolving against known lists
  const bareMatch = unescaped.match(
    /([^\\/"'`<>\r\n|*?\t\s]+?\.(?:docx|doc|xlsx|xls|csv|pptx|ppt))/i
  );
  if (bareMatch) {
    const targetName = bareMatch[1].toLowerCase();
    const pools = [
      ...(state.conversationDocs || []),
      ...(state.siblings || []),
      ...(state.recent || []),
    ];
    for (const item of pools) {
      const name = (item.fileName || item.name || '').toLowerCase();
      if (name === targetName && (item.filePath || item.path)) {
        return item.filePath || item.path;
      }
    }
    for (const el of els.dirList.querySelectorAll('.list-item')) {
      const p = (el.title || '').split('\n')[0];
      if (p && p.toLowerCase().endsWith('\\' + targetName)) {
        return p;
      }
    }
  }
  return '';
}

async function handleDroppedDataTransfer(dt) {
  if (!dt) return;

  // 1. Native OS file drop
  if (dt.files && dt.files.length > 0) {
    await openLocalPickedFile(dt.files[0]);
    return;
  }

  // 2. Link / chip / custom MIME drop from Antigravity chat or other windows
  const types = Array.from(dt.types || []);
  const orderedTypes = [
    'text/uri-list',
    'text/plain',
    'text/html',
    ...types.filter((t) => !['text/uri-list', 'text/plain', 'text/html'].includes(t)),
  ];

  for (const t of orderedTypes) {
    let val = '';
    try {
      val = dt.getData(t);
    } catch {
      continue;
    }
    const foundPath = extractOfficePathFromString(val);
    if (foundPath) {
      els.pathInput.value = foundPath;
      await openServerFile(foundPath);
      return;
    }
  }

  // 3. Fallback: try DataTransferItemList async strings
  if (dt.items && dt.items.length > 0) {
    for (const item of Array.from(dt.items)) {
      if (item.kind === 'string') {
        const val = await new Promise((resolve) => item.getAsString(resolve));
        const foundPath = extractOfficePathFromString(val);
        if (foundPath) {
          els.pathInput.value = foundPath;
          await openServerFile(foundPath);
          return;
        }
      }
    }
  }

  showToast(`未从拖拽内容中识别到 Office 文件路径 (${types.join(', ') || '无数据'})`);
}

let dragHideTimer = null;
function showDragOverlayBriefly() {
  els.dragOverlay.classList.remove('hidden');
  clearTimeout(dragHideTimer);
  dragHideTimer = setTimeout(() => {
    els.dragOverlay.classList.add('hidden');
  }, 220);
}

document.addEventListener(
  'dragenter',
  (e) => {
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
    showDragOverlayBriefly();
  },
  true
);
document.addEventListener(
  'dragover',
  (e) => {
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
    showDragOverlayBriefly();
  },
  true
);
document.addEventListener(
  'drop',
  (e) => {
    e.preventDefault();
    clearTimeout(dragHideTimer);
    els.dragOverlay.classList.add('hidden');
    handleDroppedDataTransfer(e.dataTransfer);
  },
  true
);

// Also allow Ctrl+V pasting a file path or copied file chip anywhere outside inputs
window.addEventListener('paste', (e) => {
  const tag = document.activeElement?.tagName;
  if (tag === 'INPUT' || tag === 'TEXTAREA') return;
  const text = e.clipboardData?.getData('text/plain') || '';
  const foundPath = extractOfficePathFromString(text);
  if (foundPath) {
    e.preventDefault();
    els.pathInput.value = foundPath;
    openServerFile(foundPath);
  }
});

// Cross-conversation notice actions
els.btnForeignDismiss.onclick = () => {
  state.pendingForeignPayload = null;
  els.foreignNotice.classList.add('hidden');
};
els.btnForeignSwitch.onclick = async () => {
  const payload = state.pendingForeignPayload;
  state.pendingForeignPayload = null;
  els.foreignNotice.classList.add('hidden');
  if (payload) {
    await applyIncomingToolPayload(payload, { forceBind: true });
  }
};

// Responsive resize for Word auto-fit & PPT width
let resizeTimer = null;
window.addEventListener('resize', () => {
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => {
    if (state.currentFile?.category === 'word' && state.wordMode === 'layout' && state.wordAutoFit) {
      applyWordFitWidth();
    } else if (state.currentFile?.category === 'ppt') {
      renderPpt(state.currentFile).catch(() => {});
    }
  }, 220);
});

// ---------- MCP Apps Host Integration ----------
let lastAppliedTheme = null;
const lastAppliedVars = new Map();
function applyHostTheme(ctx) {
  if (!ctx) return;
  if (ctx.theme && ctx.theme !== lastAppliedTheme) {
    lastAppliedTheme = ctx.theme;
    applyDocumentTheme(ctx.theme);
  }
  const vars = ctx.styles?.variables;
  if (vars && typeof vars === 'object') {
    const changed = {};
    let hasChange = false;
    for (const [k, v] of Object.entries(vars)) {
      if (v === undefined || v === null) continue;
      const sv = String(v);
      if (lastAppliedVars.get(k) !== sv) {
        lastAppliedVars.set(k, sv);
        changed[k] = v;
        hasChange = true;
      }
    }
    if (hasChange) applyHostStyleVariables(changed);
  }
}

// Register handlers BEFORE connect()
app.onhostcontextchanged = (ctx) => applyHostTheme(ctx);

async function applyIncomingToolPayload(sc, { forceBind = false } = {}) {
  applyConversationPayload(sc, { bind: forceBind });

  if (sc.listing) {
    renderDirectory(sc.listing);
  } else if (sc.directory) {
    loadDirectory(sc.directory);
  }

  if (sc.siblings) {
    state.siblings = sc.siblings;
    state.latestDirMtimeMs = Math.max(
      state.latestDirMtimeMs,
      sc.siblings[0]?.mtimeMs || 0
    );
    renderSiblings();
  }

  if (sc.mode === 'file' && sc.file?.filePath) {
    els.pathInput.value = sc.file.filePath;
    await openServerFile(sc.file.filePath);
  } else if (sc.mode === 'error') {
    showError(sc.error || '无法打开指定文件');
  } else {
    setLoading(false);
    setDrawerOpen(true);
    if (!state.currentFile) {
      els.emptyState.classList.remove('hidden');
    }
  }
}

app.ontoolinput = ({ arguments: args }) => {
  // Native file entrypoint (clicking a .docx/.xlsx/.pptx link directly in chat or workspace!)
  if (args?.file?.resourceUri) {
    openFromFileEntrypoint(args.file);
    return;
  }
  // Don't clobber active view with loading spinner if incoming call belongs to a different conversation
  if (
    args?.conversationId &&
    state.boundConversationId &&
    args.conversationId !== state.boundConversationId &&
    state.currentFile
  ) {
    return;
  }
  if (args?.filePath) {
    setLoading(true, `正在打开 ${args.filePath.split(/[/\\]/).pop()}...`);
  }
};

app.ontoolresult = async (result) => {
  const sc = result?.structuredContent;
  if (!sc) return;

  if (sc.mode === 'file_entrypoint' && sc.fileEntry?.resourceUri) {
    if (sc.siblings) {
      state.siblings = sc.siblings;
      state.latestDirMtimeMs = Math.max(
        state.latestDirMtimeMs,
        sc.siblings[0]?.mtimeMs || 0
      );
      renderSiblings();
    }
    if (sc.recent) {
      state.recent = sc.recent;
      renderRecent();
    }
    await openFromFileEntrypoint(sc.fileEntry, sc.localPath || '');
    return;
  }

  const incomingConvId = sc.conversation?.id || '';
  const isForeignConv =
    Boolean(state.boundConversationId) &&
    Boolean(incomingConvId) &&
    incomingConvId !== state.boundConversationId;

  if (isForeignConv && state.currentFile) {
    setLoading(false);
    state.pendingForeignPayload = sc;
    const convName = sc.conversation?.title || incomingConvId.slice(0, 8);
    const fileLabel = sc.file?.fileName ? `「${sc.file.fileName}」` : '新文档';
    els.foreignNoticeText.textContent = `后台对话「${convName}」更新了 ${fileLabel}`;
    els.foreignNotice.classList.remove('hidden');
    return;
  }

  els.foreignNotice.classList.add('hidden');
  state.pendingForeignPayload = null;
  await applyIncomingToolPayload(sc, { forceBind: !state.boundConversationId });
};

// Periodic live poll for auto-refreshing modified files, new files & conversation transcript updates
setInterval(async () => {
  if (!state.connected || state.isBusy || document.hidden) return;
  const fp = state.currentFile?.filePath;
  const dir = state.currentDir;
  const convId = state.conversation?.id;
  if (!fp && !dir && !convId) return;

  try {
    const res = await callServer('app_poll_updates', {
      filePath: fp || undefined,
      directory: dir || undefined,
      conversationId: convId || undefined,
      knownMtimeMs: state.currentFile?.mtimeMs || 0,
      knownLatestMtimeMs: state.latestDirMtimeMs || 0,
      knownTranscriptMtimeMs: state.transcriptMtimeMs || 0,
    });

    if (Array.isArray(res.conversationDocs)) {
      state.conversationDocs = res.conversationDocs;
      if (typeof res.transcriptMtimeMs === 'number') {
        state.transcriptMtimeMs = res.transcriptMtimeMs;
      }
      renderConversationDocs();
    }

    if (Array.isArray(res.siblings) && res.siblings.length) {
      const prevKeys = state.siblings.map((s) => `${s.filePath}:${s.mtimeMs}`).join('|');
      const nextKeys = res.siblings.map((s) => `${s.filePath}:${s.mtimeMs}`).join('|');
      if (prevKeys !== nextKeys) {
        state.siblings = res.siblings;
        renderSiblings();
      }
    }

    if (state.autoFollow) {
      if (res.newestFile?.filePath) {
        state.latestDirMtimeMs = res.latestMtimeMs || res.newestFile.mtimeMs || state.latestDirMtimeMs;
        await openServerFile(res.newestFile.filePath, { silent: true });
        showToast(`已自动切换到新文档: ${res.newestFile.fileName}`);
      } else if (res.fileModified && fp) {
        await openServerFile(fp, { silent: true });
        showToast('文档已更新，已自动刷新');
      } else if (res.latestMtimeMs > state.latestDirMtimeMs) {
        state.latestDirMtimeMs = res.latestMtimeMs;
      }
    }
  } catch {
    // Ignore transient poll errors
  }
}, 2500);

async function bootstrap() {
  try {
    await app.connect();
    state.connected = true;
    applyHostTheme(app.getHostContext());
    const caps = app.getHostCapabilities();
    state.canUpdateContext = Boolean(caps?.updateModelContext);

    // Load conversation context, default directory & recent if not already populated by ontoolresult
    if (!state.conversation && !state.quickDirs.length) {
      await loadHome();
    }
    if (!state.currentDir) {
      await loadDirectory();
    }
  } catch (err) {
    // Allow standalone browser testing even outside host
    console.warn('MCP App host connect skipped:', err);
  }
}

bootstrap();
