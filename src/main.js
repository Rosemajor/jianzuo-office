import './styles.css';
import { icon } from './icons.js';
import { addRecent, applySettings, clearRecents, getRecents, getSettings, removeRecent, updateSettings } from './store.js';
import { readDrafts, writeDrafts } from './drafts.js';
import { chooseOpenFile, formatBytes, getExtension, stripExtension, toast, TYPE_META } from './file-utils.js';
import { renderHome, bindHome } from './views/home.js';
import { renderSettings, bindSettings } from './views/settings.js';
import { renderWriter, bindWriter, captureWriterSession, restoreWriterSession } from './views/writer.js';
import { renderSheet, bindSheet, captureSheetSession, restoreSheetSession } from './views/sheet.js';
import { renderSlides, bindSlides, captureSlidesSession, restoreSlidesSession } from './views/slides.js';
import { renderPdf, bindPdf, capturePdfSession, restorePdfSession } from './views/pdf.js';
import { renderMarkdown, bindMarkdown, captureMarkdownSession, restoreMarkdownSession } from './views/markdown.js';
import { getWorkspace, handleMcpCommand, registerWorkspace } from './mcp-bridge.js';
import { builtinTemplates, readUserTemplate, saveUserTemplate } from './templates.js';
import { closeAssistant, openAssistant, syncAssistant, toggleAssistant } from './views/ai-assistant.js';

const app = document.querySelector('#app');
let currentView = 'home';
let activeDoc = null;
let cleanupView = null;
let editorSnapshot = null;
const sessionDocuments = new Map();
const openDocuments = new Map();
const captures = { writer: captureWriterSession, sheet: captureSheetSession, slides: captureSlidesSession, pdf: capturePdfSession, markdown: captureMarkdownSession };
const restores = { writer: restoreWriterSession, sheet: restoreSheetSession, slides: restoreSlidesSession, pdf: restorePdfSession, markdown: restoreMarkdownSession };
let recovery = { documents: [] };
let draftTimer;
let draftFailureShown = false;
let draftLoadError = null;
let busyDocument = false;
let transactionBusy = false;
let revisionClock = 0;
let saveTarget = null;
let closeRequested = false;
let draftQueue = Promise.resolve();

function pathIdentity(value = '') {
  return value.replace(/\\/g, '/').toLowerCase();
}

function captureActive() {
  if (!activeDoc || editorSnapshot?.doc !== activeDoc || !captures[currentView]) return;
  const entry = openDocuments.get(activeDoc.id);
  if (!entry || getWorkspace(currentView)?.ready?.() === false) return;
  entry.session = captures[currentView]();
  entry.doc = activeDoc;
}

function documentChanged() {
  const entry = openDocuments.get(activeDoc?.id);
  if (!entry) return;
  entry.dirty = true;
  entry.revision = ++revisionClock;
  const name = document.querySelector('.document-title')?.value.trim();
  if (name) activeDoc.name = name;
  updateTabs();
  scheduleDraft();
}

function documentSaved() {
  const entry = openDocuments.get(activeDoc?.id);
  if (!entry) return;
  entry.dirty = false;
  entry.revision = ++revisionClock;
  syncAssistant();
  updateTabs();
  scheduleDraft();
}

function workspaceState() {
  captureActive();
  const documents = [...openDocuments.values()].map((entry) => ({ ...entry }));
  return structuredClone({ documents, activeId: activeDoc?.id, view: currentView });
}

function scheduleDraft() {
  clearTimeout(draftTimer);
  draftTimer = setTimeout(() => { flushDrafts().catch(showDraftFailure); }, 700);
}

function showDraftFailure(error) {
  if (!draftFailureShown) toast(`恢复草稿保存失败，请立即手动保存：${error.message}`, 'error');
  draftFailureShown = true;
}

async function flushDrafts() {
  clearTimeout(draftTimer);
  await draftsReady;
  if (draftLoadError) throw draftLoadError;
  const workspace = workspaceState();
  const ids = new Set(workspace.documents.map((entry) => entry.doc.id));
  workspace.documents.unshift(...recovery.documents.filter((entry) => !ids.has(entry.doc.id)));
  draftQueue = draftQueue.catch(() => {}).then(() => writeDrafts({ ...workspace, updatedAt: Date.now() }));
  await draftQueue;
  draftFailureShown = false;
}

function captureWorkspaceCheckpoint() {
  if (busyDocument) throw new Error('正在保存文档，请稍候');
  return workspaceState();
}

function restoreWorkspaceCheckpoint(checkpoint) {
  if (busyDocument) throw new Error('文档正在保存，请稍后重试');
  cleanupView?.();
  cleanupView = null;
  openDocuments.clear();
  for (const entry of structuredClone(checkpoint).documents) {
    entry.revision = ++revisionClock;
    openDocuments.set(entry.doc.id, entry);
  }
  activeDoc = openDocuments.get(checkpoint.activeId)?.doc || null;
  currentView = activeDoc ? checkpoint.view : 'home';
  editorSnapshot = null;
  render();
  scheduleDraft();
}

function beginWorkspaceTransaction() {
  if (busyDocument || transactionBusy) throw new Error('其他文档操作正在进行，请稍候');
  transactionBusy = true;
  app.inert = true;
  return () => { transactionBusy = false; app.inert = false; };
}

async function waitForActiveDocument() {
  const id = activeDoc?.id;
  const started = Date.now();
  while (Date.now() - started < 45000) {
    if (activeDoc?.id !== id) throw new Error('等待期间文档已切换');
    const workspace = getWorkspace(currentView);
    const error = typeof workspace?.loadError === 'function' ? workspace.loadError() : workspace?.loadError;
    if (error) throw new Error(typeof error === 'string' ? error : error.message);
    if (!captures[currentView] || (workspace && workspace.ready?.() !== false)) return;
    await new Promise((resolve) => setTimeout(resolve, 40));
  }
  throw new Error('文档读取超时');
}

function chooseDocumentAction(message, choices) {
  return new Promise((resolve) => {
    const overlay = document.createElement('div');
    overlay.className = 'document-confirm-layer';
    overlay.innerHTML = `<section class="document-confirm" role="dialog" aria-modal="true" aria-label="文档保存确认"><h2>保留你的工作</h2><p>${escapeHtml(message)}</p><div>${choices.map(([value, label]) => `<button class="button ${value === 'save' || value === 'keep' ? 'button-primary' : ''}" data-choice="${value}">${label}</button>`).join('')}</div></section>`;
    const finish = (value) => { overlay.remove(); document.removeEventListener('keydown', onKey, true); resolve(value); };
    const onKey = (event) => {
      if (event.key === 'Escape') { event.preventDefault(); event.stopImmediatePropagation(); finish('cancel'); }
      if (event.key === 'Tab') {
        const buttons = [...overlay.querySelectorAll('button')];
        const index = buttons.indexOf(document.activeElement);
        event.preventDefault();
        buttons[(index + (event.shiftKey ? buttons.length - 1 : 1)) % buttons.length].focus();
      }
    };
    overlay.addEventListener('click', (event) => { const button = event.target.closest('[data-choice]'); if (button) finish(button.dataset.choice); });
    document.addEventListener('keydown', onKey, true);
    document.body.append(overlay);
    overlay.querySelector('button')?.focus();
  });
}

async function saveCurrent({ saveAs = false } = {}) {
  if (busyDocument || transactionBusy || !activeDoc || !captures[currentView]) return null;
  busyDocument = true;
  app.inert = true;
  try {
    captures[currentView]?.();
    await waitForActiveDocument();
    const workspace = getWorkspace(currentView);
    if (!workspace?.save) throw new Error('此文档暂不支持保存');
    saveTarget = saveAs ? null : { path: activeDoc.path || '' };
    const result = await workspace.save();
    try { await flushDrafts(); } catch (error) { showDraftFailure(error); }
    return result;
  } finally {
    saveTarget = null;
    busyDocument = false;
    app.inert = false;
  }
}

function activateDocument(id) {
  if (busyDocument || transactionBusy) { toast('正在处理文档，请稍候'); return; }
  const entry = openDocuments.get(id);
  if (!entry) return;
  captureActive();
  activeDoc = entry.doc;
  currentView = activeDoc.type;
  render();
  scheduleDraft();
}

async function closeDocument(id) {
  if (busyDocument || transactionBusy) return;
  const entry = openDocuments.get(id);
  if (!entry) return;
  if (entry.dirty) {
    const choice = await chooseDocumentAction(`“${entry.doc.name}”有未保存的修改。关闭此标签会移除它的恢复草稿。`, [['save', '保存并关闭'], ['discard', '不保存'], ['cancel', '取消']]);
    if (choice === 'cancel') return;
    if (choice === 'save') {
      activateDocument(id);
      try { if (!await saveCurrent()) return; }
      catch (error) { toast(`保存失败：${error.message}`, 'error'); return; }
      if (entry.dirty) return;
    }
  }
  if (activeDoc?.id === id) {
    cleanupView?.();
    cleanupView = null;
    editorSnapshot = null;
    activeDoc = null;
  } else captureActive();
  openDocuments.delete(id);
  if (entry.doc.path) sessionDocuments.delete(id);
  recovery.documents = recovery.documents.filter((item) => item.doc.id !== id);
  if (!activeDoc) {
    const next = [...openDocuments.keys()].at(-1);
    if (next) activateDocument(next);
    else { currentView = 'home'; render(); }
  } else updateTabs();
  try { await flushDrafts(); } catch (error) { showDraftFailure(error); }
}

async function requestClose() {
  if (closeRequested) return;
  if (busyDocument || transactionBusy) { await window.jianzuo?.show?.(); toast('正在处理文档，请完成后再退出'); return; }
  closeRequested = true;
  try {
    const dirty = [...openDocuments.values()].filter((entry) => entry.dirty);
    if (dirty.length) {
      await window.jianzuo?.show?.();
      const choice = await chooseDocumentAction(`还有 ${dirty.length} 份文档未保存。保留草稿只保存在本机，不会覆盖原文件。`, [['save', '全部保存并退出'], ['keep', '保留草稿并退出'], ['cancel', '取消']]);
      if (choice === 'cancel') return;
      if (choice === 'save') {
        for (const entry of dirty) {
          activateDocument(entry.doc.id);
          if (!await saveCurrent() || entry.dirty) return;
        }
      }
    }
    await flushDrafts();
    await window.jianzuo?.confirmClose();
  } catch (error) {
    await window.jianzuo?.show?.();
    toast(`退出前保存失败：${error.message}`, 'error');
    const choice = await chooseDocumentAction('无法确认所有修改已安全保存。可以取消退出并手动另存文件；仍然退出可能丢失未保存内容。', [['cancel', '返回文档'], ['exit', '仍然退出']]);
    if (choice === 'exit') await window.jianzuo?.confirmClose();
  } finally { closeRequested = false; }
}

function tabsMarkup() {
  return [...openDocuments.values()].map(({ doc, dirty }) => `<div class="document-tab ${doc === activeDoc && currentView === doc.type ? 'is-active' : ''}" role="tab" aria-selected="${doc === activeDoc && currentView === doc.type}"><button data-document-tab="${escapeHtml(doc.id)}" title="${escapeHtml(doc.path || '尚未保存')}"><span class="document-tab-type">${TYPE_META[doc.type].label}</span><span>${escapeHtml(doc.name || '未命名文档')}</span>${dirty ? '<i aria-label="未保存"></i>' : ''}</button><button data-close-document="${escapeHtml(doc.id)}" aria-label="关闭文档">${icon('close', 13)}</button></div>`).join('');
}

function updateTabs() {
  const tabs = document.querySelector('[data-document-tabs]');
  if (tabs) { tabs.innerHTML = tabsMarkup(); tabs.hidden = !openDocuments.size; }
}

function recoveryMarkup() {
  return recovery.documents.length ? `<div class="draft-recovery" role="status"><div><strong>找到了 ${recovery.documents.length} 份上次未关闭的文档</strong><small>恢复本机草稿，不覆盖原文件。</small></div><button class="button button-primary button-compact" data-restore-drafts>恢复文档</button><button class="button button-compact" data-discard-drafts>丢弃恢复草稿</button></div>` : '';
}

function recoverPath(filePath) {
  const index = recovery.documents.findIndex((entry) => entry.doc.path && pathIdentity(entry.doc.path) === pathIdentity(filePath));
  if (index < 0) return false;
  const [entry] = recovery.documents.splice(index, 1);
  entry.revision = ++revisionClock;
  openDocuments.set(entry.doc.id, entry);
  activateDocument(entry.doc.id);
  toast('已恢复此文件的本机草稿；原文件未被覆盖');
  return true;
}

function restoreDrafts() {
  captureActive();
  for (const entry of recovery.documents) if (!openDocuments.has(entry.doc.id)) {
    const conflict = entry.doc.path && [...openDocuments.values()].some((other) => pathIdentity(other.doc.path || '') === pathIdentity(entry.doc.path));
    if (conflict) {
      entry.doc.path = '';
      entry.doc.name += '（恢复副本）';
      entry.dirty = true;
      if (entry.session?.state) {
        entry.session.state.path = '';
        entry.session.state.name = entry.doc.name;
        entry.session.state.dirty = true;
      }
    }
    entry.revision = ++revisionClock;
    openDocuments.set(entry.doc.id, entry);
  }
  const id = recovery.activeId || recovery.documents[0]?.doc.id;
  recovery = { documents: [] };
  activateDocument(id);
}

const draftsReady = readDrafts().then((saved) => {
  recovery = saved;
  if (!Array.isArray(recovery.documents)) throw new Error('草稿格式无效');
  if (recovery.documents.length && currentView === 'home') render();
}).catch((error) => { draftLoadError = error; recovery = { documents: [] }; showDraftFailure(error); });

const navItems = [
  { id: 'home', label: '工作台', icon: 'home' },
  { id: 'writer', label: '文字', icon: 'file' },
  { id: 'sheet', label: '表格', icon: 'table' },
  { id: 'slides', label: '演示', icon: 'slides' },
  { id: 'pdf', label: 'PDF', icon: 'pdf' },
  { id: 'markdown', label: 'Markdown', icon: 'markdown' },
  { id: 'assistant', label: 'AI 对话', icon: 'spark' },
  { id: 'recent', label: '历史', icon: 'clock' },
  { id: 'settings', label: '设置', icon: 'settings' }
];

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

function shell(content, activeView) {
  const isEditor = ['writer', 'sheet', 'slides', 'pdf', 'markdown'].includes(activeView);
  return `
    <div class="titlebar">
      <div class="titlebar-brand"><span class="mini-seal">简</span><span>简作 Office</span></div>
      <div class="titlebar-drag"></div>
      <div class="window-controls">
        <button data-window="minimize" title="最小化">${icon('minus', 15)}</button>
        <button data-window="maximize" title="最大化">${icon('maximize', 14)}</button>
        <button data-window="close" title="关闭窗口，后台运行" aria-label="关闭窗口，后台运行">${icon('close', 15)}</button>
      </div>
    </div>
    <div class="app-layout">
      <aside class="sidebar">
        <button class="brand" data-nav="home" aria-label="返回工作台"><span class="brand-seal">简</span><span class="brand-word"><strong>简作</strong><small>JIANZUO OFFICE</small></span></button>
        <nav class="side-nav">${navItems.map((item) => `<button class="nav-item ${activeView === item.id || (['writer', 'sheet', 'slides', 'pdf'].includes(activeView) && item.id === activeView) ? 'is-active' : ''}" data-nav="${item.id}">${icon(item.icon, 20)}<span>${item.label}</span>${activeView === item.id ? '<span class="nav-dot"></span>' : ''}</button>`).join('')}</nav>
        <div class="sidebar-bottom">
          <div class="quiet-card"><span class="quiet-icon">${icon('shield', 19)}</span><div><strong>纯净模式</strong><small>广告与追踪已关闭</small></div><span class="quiet-lock">锁定</span></div>
          <div class="sidebar-version">版本 1.0.0<span>本地版</span></div>
        </div>
      </aside>
        <main class="main-content ${isEditor ? 'editor-main' : ''}"><div class="document-tabs" data-document-tabs role="tablist" aria-label="已打开的文档" ${openDocuments.size ? '' : 'hidden'}>${tabsMarkup()}</div><div class="document-area">${currentView === 'home' ? recoveryMarkup() : ''}${content}</div></main>
    </div>
    <div id="modal-root"></div>
    <div id="toast-root" aria-live="polite"></div>`;
}

function bindShell() {
  document.querySelectorAll('[data-nav]').forEach((button) => {
    button.addEventListener('click', () => {
      if (button.dataset.nav === 'assistant') toggleAssistant();
      else navigate(button.dataset.nav);
    });
  });
  document.querySelectorAll('[data-window]').forEach((button) => {
    button.addEventListener('click', async () => {
      if (!window.jianzuo) return;
      await window.jianzuo[button.dataset.window]();
    });
  });
}

function render() {
  cleanupView?.();
  cleanupView = null;
  let preserveEditor = Boolean(editorSnapshot && editorSnapshot.view === currentView && editorSnapshot.doc === activeDoc);
  const entry = openDocuments.get(activeDoc?.id);
  if (!preserveEditor && entry?.session && restores[currentView]) {
    restores[currentView](structuredClone(entry.session));
    preserveEditor = true;
  }
  let content = '';
  let activeView = currentView;
  if (currentView === 'home' || currentView === 'recent') {
    const recentOnly = currentView === 'recent';
    content = renderHome({ recentOnly });
    activeView = currentView;
  } else if (currentView === 'settings') {
    content = renderSettings();
  } else if (['writer', 'sheet', 'slides', 'pdf', 'markdown'].includes(currentView)) {
    const renderers = { writer: renderWriter, sheet: renderSheet, slides: renderSlides, pdf: renderPdf, markdown: renderMarkdown };
    content = renderers[currentView](activeDoc, { preserve: preserveEditor });
    activeView = currentView;
    editorSnapshot = { view: currentView, doc: activeDoc };
  } else {
    editorSnapshot = null;
  }

  app.innerHTML = shell(content, activeView);
  bindShell();
  syncAssistant();

  if (currentView === 'home' || currentView === 'recent') cleanupView = bindHome({ recentOnly: currentView === 'recent' });
  if (currentView === 'settings') cleanupView = bindSettings();
  if (currentView === 'writer') cleanupView = bindWriter();
  if (currentView === 'sheet') cleanupView = bindSheet();
  if (currentView === 'slides') cleanupView = bindSlides();
  if (currentView === 'pdf') cleanupView = bindPdf();
  if (currentView === 'markdown') cleanupView = bindMarkdown();
  const saveButton = document.querySelector('[data-action="save"]');
  if (saveButton) {
    saveButton.insertAdjacentHTML('beforebegin', '<button class="button button-compact" data-save-as>另存为</button><button class="button button-compact" data-save-template title="把当前文档存为本机模板">存为模板</button>');
    if (currentView === 'pdf') document.querySelector('[data-save-template]')?.remove();
    if (entry?.dirty) {
      const status = document.querySelector('[data-save-status]');
      if (status) status.textContent = '有未保存的更改 · 恢复草稿自动保留';
    }
  }
}

function navigate(view) {
  if (busyDocument || transactionBusy) { toast('正在处理文档，请稍候'); return; }
  if (captures[view]) {
    const existing = activeDoc?.type === view ? activeDoc.id : [...openDocuments.values()].reverse().find((entry) => entry.doc.type === view)?.doc.id;
    if (existing) { activateDocument(existing); return; }
    newDocument(view);
    if (view === 'pdf') setTimeout(() => window.jianzuoApp.openFile(), 120);
    return;
  }
  captureActive();
  currentView = view;
  render();
  scheduleDraft();
}

async function handlePickedFile(picked) {
  if (busyDocument) throw new Error('正在保存文档，请稍候');
  const existing = picked.path && [...openDocuments.values()].find((entry) => pathIdentity(entry.doc.path || '') === pathIdentity(picked.path));
  if (existing) {
    activateDocument(existing.doc.id);
    addRecent({ id: existing.doc.id, name: existing.doc.name, fileName: existing.doc.fileName, path: existing.doc.path, type: existing.doc.type, size: formatBytes(picked.arrayBuffer.byteLength) });
    return;
  }
  await draftsReady;
  if (picked.path && recoverPath(picked.path)) return;
  const previousId = activeDoc?.id;
  let openedId;
  try {
    const extension = getExtension(picked.name);
    const base = {
      id: crypto.randomUUID(),
      name: stripExtension(picked.name),
      path: picked.path,
      fileName: picked.name,
      type: '',
      arrayBuffer: picked.arrayBuffer,
      updatedAt: Date.now()
    };

    if (['.docx'].includes(extension)) base.type = 'writer';
    else if (['.xlsx', '.xls', '.csv'].includes(extension)) base.type = 'sheet';
    else if (['.pptx'].includes(extension)) base.type = 'slides';
    else if (extension === '.pdf') base.type = 'pdf';
    else if (['.md', '.markdown'].includes(extension)) base.type = 'markdown';
    else if (['.txt', '.html', '.htm'].includes(extension)) {
      base.type = 'writer';
      base.importKind = extension === '.txt' ? 'text' : 'html';
    } else {
      throw new Error(`暂不支持直接编辑 ${extension || '该格式'}，请先另存为新版 Office 格式。`);
    }

    captureActive();
    openedId = base.id;
    openDocuments.set(base.id, { doc: base, session: null, dirty: false, revision: 0 });
    activeDoc = base;
    currentView = base.type;
    render();
    await waitForActiveDocument();
    if (!base.path) sessionDocuments.set(base.id, { blob: new Blob([base.arrayBuffer]), fileName: base.fileName, importKind: base.importKind });
    addRecent({
      id: base.id,
      name: base.name,
      fileName: base.fileName,
      type: base.type,
      path: base.path,
      importKind: base.importKind,
      size: formatBytes(base.arrayBuffer.byteLength)
    });
    scheduleDraft();
  } catch (error) {
    if (openedId && activeDoc?.id === openedId) {
      openDocuments.delete(openedId);
      cleanupView?.();
      cleanupView = null;
      editorSnapshot = null;
      activeDoc = null;
      if (previousId && openDocuments.has(previousId)) activateDocument(previousId);
      else { currentView = 'home'; render(); }
    }
    throw error;
  }
}

async function openFile() {
  try {
    const picked = await chooseOpenFile();
    if (picked) await handlePickedFile(picked);
  } catch (error) {
    console.error(error);
    toast(`打开失败：${error.message || '文件无法读取'}`, 'error');
  }
}

async function openPath(filePath) {
  if (!window.jianzuo) throw new Error('仅桌面版支持按路径打开文件');
  const base64 = await window.jianzuo.readFile(filePath);
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
  await handlePickedFile({ name: filePath.split(/[\\/]/).pop(), path: filePath, arrayBuffer: bytes.buffer });
}

function newDocument(type, template = 'blank') {
  if (busyDocument) throw new Error('正在保存文档，请稍候');
  if (!captures[type]) throw new Error('不支持的文档类型');
  captureActive();
  activeDoc = {
    id: crypto.randomUUID(),
    name: template === 'blank' ? `未命名${TYPE_META[type].label}文档` : '',
    type,
    template,
    path: '',
    updatedAt: Date.now()
  };
  openDocuments.set(activeDoc.id, { doc: activeDoc, session: null, dirty: false, revision: 0 });
  currentView = type;
  render();
  scheduleDraft();
}

function rememberDocument(id, blob, fileName) {
  if (id) sessionDocuments.set(id, { blob, fileName });
}

async function openSeed(doc) {
  try {
    if (busyDocument) throw new Error('正在保存文档，请稍候');
    const existing = doc.path ? [...openDocuments.values()].find((entry) => pathIdentity(entry.doc.path || '') === pathIdentity(doc.path)) : openDocuments.get(doc.id);
    if (existing) { activateDocument(existing.doc.id); addRecent(doc); return; }
    await draftsReady;
    if (doc.path && recoverPath(doc.path)) return;
    if (doc.path && window.jianzuo) {
      const base64 = await window.jianzuo.readFile(doc.path);
      const binary = atob(base64);
      const bytes = new Uint8Array(binary.length);
      for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
      const fileName = doc.path.split(/[\\/]/).pop();
      await handlePickedFile({ name: fileName, path: doc.path, arrayBuffer: bytes.buffer });
      return;
    }
    const cached = sessionDocuments.get(doc.id);
    if (cached) {
      const extension = TYPE_META[doc.type].extension;
      const fileName = cached.fileName || doc.fileName || (getExtension(doc.name) ? doc.name : `${doc.name}${extension}`);
      await handlePickedFile({ name: fileName, path: '', arrayBuffer: await cached.blob.arrayBuffer() });
      return;
    }
    if (!doc.id?.startsWith('seed-')) throw new Error('本次会话的文档已关闭且没有可恢复的内容，请重新打开本地文件');
    captureActive();
    if (doc.type === 'pdf') {
      activeDoc = { ...doc, type: 'pdf', seedPdf: true };
    } else {
      activeDoc = { ...doc, seed: true, template: doc.id === 'seed-plan' ? 'report' : doc.id === 'seed-budget' ? 'budget' : doc.id === 'seed-brand' ? 'pitch' : 'blank' };
    }
    openDocuments.set(activeDoc.id, { doc: activeDoc, session: null, dirty: false, revision: 0 });
    addRecent(doc);
    currentView = doc.type;
    render();
    await waitForActiveDocument();
    scheduleDraft();
  } catch (error) {
    throw error;
  }
}

async function openUserTemplate(id) {
  if (busyDocument || transactionBusy) throw new Error('正在处理文档，请稍候');
  const record = await readUserTemplate(id);
  if (!['writer', 'sheet', 'slides', 'markdown'].includes(record.type)) throw new Error('模板类型不受支持');
  const seedTemplate = record.type === 'markdown' ? { markdown: String(record.payload || '') } : JSON.parse(String(record.payload || '{}'));
  captureActive();
  activeDoc = {
    id: crypto.randomUUID(),
    name: record.name || '模板文档',
    type: record.type,
    template: 'blank',
    seedTemplate,
    path: '',
    updatedAt: Date.now()
  };
  openDocuments.set(activeDoc.id, { doc: activeDoc, session: null, dirty: true, revision: ++revisionClock });
  currentView = record.type;
  render();
  scheduleDraft();
  toast(`已按模板“${record.name}”新建文档`);
}

function askTemplateInfo(defaultName) {
  return new Promise((resolve) => {
    const overlay = document.createElement('div');
    overlay.className = 'find-replace-modal template-save-modal';
    overlay.innerHTML = `<form><header><strong>存为本机模板</strong><button type="button" data-close-template title="关闭">${icon('close', 18)}</button></header><label>模板名称<input name="name" required maxlength="60" value="${escapeHtml(defaultName)}"/></label><label>说明（可选）<input name="caption" maxlength="60" placeholder="例如：周报固定格式"/></label><footer><span>只保存在本机，不上传。</span><button type="button" class="button button-ghost" data-close-template>取消</button><button type="submit" class="button button-primary">保存模板</button></footer></form>`;
    document.body.append(overlay);
    const finish = (value) => {
      overlay.remove();
      document.removeEventListener('keydown', onKey, true);
      resolve(value);
    };
    const onKey = (event) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopImmediatePropagation();
        finish(null);
      }
    };
    overlay.addEventListener('click', (event) => { if (event.target.closest('[data-close-template]') || event.target === overlay) finish(null); });
    overlay.querySelector('form').addEventListener('submit', (event) => {
      event.preventDefault();
      const data = new FormData(event.currentTarget);
      const name = String(data.get('name') || '').trim();
      if (!name) return;
      finish({ name, caption: String(data.get('caption') || '').trim() });
    });
    document.addEventListener('keydown', onKey, true);
    const input = overlay.querySelector('input[name="name"]');
    input.focus();
    input.select();
  });
}

async function saveCurrentAsTemplate() {
  if (busyDocument || transactionBusy) {
    toast('正在处理文档，请稍候');
    return;
  }
  const workspace = getWorkspace(currentView);
  if (!workspace?.templatePayload) {
    toast('当前文档暂不支持存为模板', 'error');
    return;
  }
  let payload;
  try {
    payload = String(workspace.templatePayload() ?? '');
  } catch (error) {
    toast(`无法读取文档内容：${error.message}`, 'error');
    return;
  }
  if (!payload) {
    toast('文档还在读取中，请稍后再试', 'error');
    return;
  }
  const info = await askTemplateInfo(document.querySelector('.document-title')?.value.trim() || '我的模板');
  if (!info) return;
  try {
    await saveUserTemplate({ name: info.name, type: currentView, caption: info.caption, payload });
    toast(`模板“${info.name}”已保存到本机`);
  } catch (error) {
    toast(`模板保存失败：${error.message}`, 'error');
  }
}

let dragDepth = 0;
let dropOverlay;
document.addEventListener('dragenter', (event) => {
  if (!Array.from(event.dataTransfer?.types || []).includes('Files')) return;
  event.preventDefault();
  dragDepth += 1;
  if (!dropOverlay) {
    dropOverlay = document.createElement('div');
    dropOverlay.className = 'drop-overlay';
    dropOverlay.innerHTML = `<div>${icon('upload', 34)}<strong>松开即可打开文件</strong><span>DOCX · XLSX · PPTX · PDF · MD · TXT · CSV</span></div>`;
    document.body.append(dropOverlay);
  }
});
document.addEventListener('dragover', (event) => {
  if (Array.from(event.dataTransfer?.types || []).includes('Files')) event.preventDefault();
});
document.addEventListener('dragleave', (event) => {
  event.preventDefault();
  dragDepth = Math.max(0, dragDepth - 1);
  if (dragDepth === 0) {
    dropOverlay?.remove();
    dropOverlay = null;
  }
});
document.addEventListener('drop', async (event) => {
  event.preventDefault();
  dragDepth = 0;
  dropOverlay?.remove();
  dropOverlay = null;
  const file = event.dataTransfer?.files?.[0];
  if (!file) return;
  try { await handlePickedFile({ name: file.name, path: '', arrayBuffer: await file.arrayBuffer() }); }
  catch (error) { toast(`打开失败：${error.message}`, 'error'); }
});

window.jianzuoApp = {
  render,
  navigate,
  openFile,
  openPath,
  openUserTemplate,
  saveCurrentAsTemplate,
  newDocument,
  openSeed,
  rememberDocument,
  registerWorkspace,
  documentChanged,
  documentSaved,
  waitForActiveDocument,
  captureWorkspaceCheckpoint,
  restoreWorkspaceCheckpoint,
  beginWorkspaceTransaction,
  activateDocument,
  closeDocument,
  flushDrafts,
  saveCurrent,
  test: {
    store: { addRecent, clearRecents, getRecents, removeRecent },
    drafts: { readDrafts, writeDrafts },
    bridge: { getWorkspace, handleMcpCommand },
    assistant: { closeAssistant, openAssistant, syncAssistant, toggleAssistant },
    captures,
    restores
  },
  get isBusy() { return busyDocument || transactionBusy; },
  get saveTarget() { return saveTarget; },
  get documentRevision() { return openDocuments.get(activeDoc?.id)?.revision || 0; },
  get currentView() { return currentView; },
  get activeDoc() { return activeDoc; },
  set activeDoc(doc) {
    captureActive();
    activeDoc = doc;
    if (doc) openDocuments.set(doc.id, { doc, session: null, dirty: true, revision: ++revisionClock });
    updateTabs();
    scheduleDraft();
  }
};

window.jianzuo?.onMcpCommand(async ({ id, command, args }) => {
  try {
    if (transactionBusy || busyDocument) throw new Error('文档正在保存或应用修改，请稍后重试');
    const result = await handleMcpCommand(command, args);
    window.jianzuo.sendMcpResult({ id, result });
  } catch (error) {
    window.jianzuo.sendMcpResult({ id, error: error.message });
  }
});

window.jianzuo?.onCloseRequested?.(requestClose);
window.jianzuo?.readyForClose?.();

document.addEventListener('click', (event) => {
  const saveButton = event.target.closest('[data-action="save"], [data-save-as]');
  if (saveButton) {
    event.preventDefault();
    event.stopImmediatePropagation();
    saveCurrent({ saveAs: saveButton.hasAttribute('data-save-as') }).catch((error) => toast(`保存失败：${error.message}`, 'error'));
  }
}, true);

document.addEventListener('click', async (event) => {
  if (transactionBusy || busyDocument) return;
  const tab = event.target.closest('[data-document-tab]');
  if (tab) activateDocument(tab.dataset.documentTab);
  const close = event.target.closest('[data-close-document]');
  if (close) await closeDocument(close.dataset.closeDocument);
  if (event.target.closest('[data-restore-drafts]')) restoreDrafts();
  if (event.target.closest('[data-discard-drafts]')) {
    if (await chooseDocumentAction('确定丢弃上次的恢复草稿吗？不会删除本地原文件。', [['discard', '丢弃草稿'], ['cancel', '取消']]) === 'discard') {
      recovery = { documents: [] };
      render();
      try { await flushDrafts(); } catch (error) { showDraftFailure(error); }
    }
  }
  const newButton = event.target.closest('[data-new]');
  if (newButton) newDocument(newButton.dataset.new);
  const openButton = event.target.closest('[data-open-file]');
  if (openButton) openFile();
  const templateButton = event.target.closest('[data-template]');
  if (templateButton) {
    const builtin = builtinTemplates.find((item) => item.id === templateButton.dataset.template);
    newDocument(builtin?.type || 'writer', builtin?.id || 'blank');
  }
  if (event.target.closest('[data-save-template]')) await saveCurrentAsTemplate();
  const themeButton = event.target.closest('[data-theme-toggle]');
  if (themeButton) {
    const next = getSettings().theme === 'dark' ? 'light' : 'dark';
    updateSettings({ theme: next });
    themeButton.innerHTML = icon(next === 'dark' ? 'sun' : 'moon', 19);
  }
});

document.addEventListener('keydown', (event) => {
  if (event.defaultPrevented || transactionBusy) return;
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'w' && activeDoc && captures[currentView]) {
    event.preventDefault();
    closeDocument(activeDoc.id);
    return;
  }
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'k') {
    event.preventDefault();
    if (currentView !== 'home') navigate('home');
    setTimeout(() => document.querySelector('#home-search')?.focus(), 30);
  }
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
    event.preventDefault();
    saveCurrent({ saveAs: event.shiftKey }).catch((error) => toast(`保存失败：${error.message}`, 'error'));
  }
});

applySettings(getSettings());
render();
