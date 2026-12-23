import { icon } from '../icons.js';
import { addRecent } from '../store.js';
import { chooseOpenFile, getExtension, saveBytes, stripExtension, toast } from '../file-utils.js';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

if (document.hidden && !window.__jianzuoRafFallback) {
  window.__jianzuoRafFallback = true;
  window.requestAnimationFrame = (callback) => setTimeout(() => callback(performance.now()), 16);
  window.cancelAnimationFrame = (id) => clearTimeout(id);
}

function newPdfState(session = {}) {
  return {
    name: session.name || 'PDF 阅读器', arrayBuffer: null, pageCount: 0, currentPage: 1,
    zoom: 100, rotation: 0, seed: false, path: '', dirty: false, loadError: null,
    ...session,
    pdf: null, loadingTask: null, loading: Boolean(session.arrayBuffer) && !session.loadError,
    pageHeights: [], pageOffsets: [], renderedPages: new Map(), renderTasks: new Map(),
    renderFrame: null, renderVersion: 0, virtualReady: false, programmaticScroll: false,
    rendering: false, renderAgain: false,
    util: null, textCache: new Map(), matches: [], matchIndex: -1, printing: false
  };
}

let state = newPdfState();
let binding;

function isCurrent(context) {
  return Boolean(context && binding === context && state === context.state && window.jianzuoApp.activeDoc === context.doc && context.shell.isConnected);
}

export function capturePdfSession() {
  // Only data crosses tab/draft boundaries: never clone PDF.js proxies, tasks or DOM nodes.
  const { name, arrayBuffer, pageCount, currentPage, zoom, rotation, seed, path, dirty, loadError } = state;
  return structuredClone({ name, arrayBuffer, pageCount, currentPage, zoom, rotation, seed, path, dirty, loadError });
}

export function restorePdfSession(session) {
  disposePdf(state);
  binding = null;
  state = newPdfState(session ? structuredClone(session) : {});
}

function disposePdf(target) {
  cleanupPdfRendering(target);
  const runtime = target.loadingTask || target.pdf;
  target.loadingTask = null;
  target.pdf = null;
  target.virtualReady = false;
  target.loading = Boolean(target.arrayBuffer) && !target.loadError;
  Promise.resolve(runtime?.destroy?.()).catch(() => {});
}

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

function guideMarkup() {
  return `<div class="pdf-guide"><span class="eyebrow">QUICK START / 01</span><h1>欢迎来到简作</h1><p class="guide-lead">一个没有广告、不需要账号的本地办公工作台。</p><div class="guide-grid"><section><span>01</span><h2>打开文件</h2><p>点击“打开本地文件”，或直接把 DOCX、XLSX、PPTX、PDF 拖入窗口。</p></section><section><span>02</span><h2>安静编辑</h2><p>文字、表格与演示都提供常用工具栏，编辑结果可保存为新版 Office 文件。</p></section><section><span>03</span><h2>随时保存</h2><p>按 Ctrl + S 打开保存对话框，文件始终由你选择保存位置。</p></section><section><span>04</span><h2>快速返回</h2><p>点击左上角返回按钮，或使用 Ctrl + K 快速搜索工作台。</p></section></div><footer>简作 Office · 本地优先 · 无广告</footer></div>`;
}

export function renderPdf(doc, { preserve = false } = {}) {
  if (!preserve) {
    disposePdf(state);
    binding = null;
    state = newPdfState({
      name: doc?.name || 'PDF 阅读器',
      arrayBuffer: doc?.arrayBuffer?.slice(0) || null,
      seed: Boolean(doc?.seedPdf), path: doc?.path || ''
    });
  } else if (!state.arrayBuffer && doc?.arrayBuffer) {
    state.arrayBuffer = doc.arrayBuffer.slice(0);
    state.loading = !state.loadError;
  }
  return `
    <section class="editor-shell pdf-shell">
      <header class="editor-topbar"><button class="icon-button" data-editor-home title="返回工作台">${icon('chevronLeft', 20)}</button><span class="editor-file-icon pdf-color">${icon('pdf', 19)}</span><div class="document-title-wrap"><strong class="pdf-title">${escapeHtml(state.name)}</strong><span class="save-status" data-pdf-status>${state.loading ? '正在读取 PDF…' : state.seed ? '内置快速指南' : '本地阅读'}</span></div><div class="editor-top-actions"><button class="button button-compact" data-pdf-open>${icon('upload', 16)}打开</button><button class="button button-compact" data-pdf-save ${state.arrayBuffer ? '' : 'disabled'}>${icon('download', 16)}保存副本</button></div></header>
      <div class="pdf-toolbar"><div class="ribbon-group"><button data-page-prev title="上一页">${icon('chevronLeft', 18)}</button><span class="page-control"><input type="number" min="1" value="1" data-page-input aria-label="页码"/><span>/ <b data-page-total>${state.pageCount || 1}</b></span></span><button data-page-next title="下一页">${icon('chevronRight', 18)}</button></div><div class="ribbon-group"><button data-zoom-out title="缩小">${icon('zoomOut', 18)}</button><select data-zoom-select aria-label="缩放"><option value="75">75%</option><option value="100" selected>100%</option><option value="125">125%</option><option value="150">150%</option><option value="200">200%</option></select><button data-zoom-in title="放大">${icon('zoomIn', 18)}</button><button data-zoom-fit>适合宽度</button></div><div class="ribbon-group pdf-find-bar"><input data-pdf-find type="search" placeholder="在文档中查找" aria-label="在文档中查找"/><button data-pdf-find-prev title="上一处">${icon('chevronLeft', 16)}</button><button data-pdf-find-next title="下一处">${icon('chevronRight', 16)}</button><span class="pdf-find-count" data-pdf-find-count></span></div><div class="ribbon-group"><button data-rotate title="旋转当前视图">${icon('rotate', 18)}</button><button data-pdf-op="rotate-save" title="旋转并保存">${icon('save', 16)}旋转保存</button></div><div class="ribbon-group"><button data-pdf-op="merge">${icon('copy', 17)}合并</button><button data-pdf-op="split">${icon('layout', 17)}拆分</button><button data-pdf-op="delete-page" title="删除当前页">${icon('trash', 17)}删页</button></div><div class="ribbon-group"><button data-pdf-print title="打印全部页面">${icon('print', 16)}打印</button></div><span class="status-spacer"></span><span class="pdf-local">${icon('shield', 14)} 文件不会上传</span></div>
      <div class="pdf-workspace"><aside class="pdf-page-list" ${state.seed ? 'hidden' : ''}><span class="properties-label">页面</span><div data-page-list>${state.pageCount ? Array.from({ length: state.pageCount }, (_, index) => `<button data-goto-page="${index + 1}" class="${index === 0 ? 'is-active' : ''}">${index + 1}</button>`).join('') : '<span class="page-list-empty">—</span>'}</div></aside><div class="pdf-stage" data-pdf-stage>${state.loading ? '<div class="loading-note">正在渲染 PDF…</div>' : state.seed ? guideMarkup() : emptyPdf()}</div></div>
    </section>`;
}

function emptyPdf() {
  return `<div class="pdf-empty" data-pdf-drop><div class="pdf-empty-art">${icon('pdf', 48)}<span>PDF</span></div><span class="eyebrow">READ WITHOUT DISTRACTIONS</span><h1>打开一份 PDF</h1><p>支持缩放、旋转和逐页浏览。文件只在本机读取。</p><button class="button button-primary button-large" data-pdf-open>${icon('upload', 18)}选择 PDF 文件</button><small>也可以把文件拖到这里</small></div>`;
}

async function loadPdf(context) {
  const state = context.state;
  const bytes = state.arrayBuffer || context.doc?.arrayBuffer;
  if (!bytes) return;
  try {
    const pdfjsLib = await import('pdfjs-dist');
    if (!isCurrent(context)) return;
    pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl;
    state.util = pdfjsLib.Util;
    const loadingTask = pdfjsLib.getDocument({ data: bytes.slice(0), useSystemFonts: true, isEvalSupported: false });
    state.loadingTask = loadingTask;
    const pdf = await loadingTask.promise;
    if (!isCurrent(context)) {
      await loadingTask.destroy();
      return;
    }
    state.pdf = pdf;
    state.pageCount = pdf.numPages;
    const pageList = context.shell.querySelector('[data-page-list]');
    pageList.innerHTML = Array.from({ length: state.pageCount }, (_, index) => `<button data-goto-page="${index + 1}">${index + 1}</button>`).join('');
    context.shell.querySelector('[data-page-total]').textContent = state.pageCount;
    context.shell.querySelector('.pdf-page-list').hidden = false;
    context.shell.querySelector('[data-pdf-status]').textContent = `${state.pageCount} 页 · 本地阅读`;
    if (!await preparePdfLayout(context)) return;
    state.loading = false;
    state.loadError = null;
    updatePage(state.currentPage, true);
    toast(`已打开 ${state.pageCount} 页 PDF`);
  } catch (error) {
    if (!isCurrent(context)) return;
    console.error(error);
    state.loading = false;
    state.loadError = error.message || 'PDF 读取失败';
    context.shell.querySelector('[data-pdf-stage]').innerHTML = `<div class="pdf-empty"><div class="pdf-empty-art">${icon('pdf', 48)}</div><h1>PDF 读取失败</h1><p>${escapeHtml(state.loadError)}</p><button class="button button-primary" data-pdf-open>重新选择</button></div>`;
    toast('PDF 读取失败', 'error');
  }
}

function cleanupPdfRendering(state) {
  state.renderVersion += 1;
  if (state.renderFrame !== null) window.cancelAnimationFrame(state.renderFrame);
  state.renderFrame = null;
  state.rendering = false;
  state.renderAgain = false;
  for (const task of state.renderTasks.values()) task.cancel();
  state.renderTasks.clear();
  for (const { canvas } of state.renderedPages.values()) {
    canvas.width = 0;
    canvas.height = 0;
  }
  state.renderedPages.clear();
}

function recalcPdfOffsets() {
  let offset = 0;
  state.pageOffsets = state.pageHeights.map((height) => {
    const current = offset;
    offset += height + 24;
    return current;
  });
  const spacer = document.querySelector('[data-pdf-spacer]');
  if (spacer) spacer.style.height = `${Math.max(0, offset - 24)}px`;
  for (const [pageNumber, { wrapper }] of state.renderedPages) wrapper.style.top = `${state.pageOffsets[pageNumber - 1]}px`;
}

async function preparePdfLayout(context = binding) {
  if (!isCurrent(context)) return false;
  const state = context.state;
  cleanupPdfRendering(state);
  const version = state.renderVersion;
  state.virtualReady = false;
  const stage = context.shell.querySelector('[data-pdf-stage]');
  if (!state.pdf || !stage) return false;
  const page = await state.pdf.getPage(1);
  if (!isCurrent(context) || version !== state.renderVersion) return false;
  const viewport = page.getViewport({ scale: 1.15 * state.zoom / 100, rotation: state.rotation });
  state.pageHeights = Array.from({ length: state.pageCount }, () => viewport.height);
  stage.innerHTML = '<div class="pdf-virtual-spacer" data-pdf-spacer></div>';
  recalcPdfOffsets();
  state.virtualReady = true;
  schedulePdfRender();
  return true;
}

function visiblePdfRange() {
  const stage = document.querySelector('[data-pdf-stage]');
  if (!stage || !state.pageOffsets.length) return { first: 1, last: 1 };
  const top = Math.max(0, stage.scrollTop - 28);
  const bottom = top + stage.clientHeight;
  let low = 0;
  let high = state.pageOffsets.length - 1;
  while (low < high) {
    const middle = Math.ceil((low + high) / 2);
    if (state.pageOffsets[middle] <= top) low = middle;
    else high = middle - 1;
  }
  const first = low + 1;
  low = first - 1;
  high = state.pageOffsets.length - 1;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    const pageBottom = state.pageOffsets[middle] + state.pageHeights[middle];
    if (pageBottom < bottom) low = middle + 1;
    else high = middle;
  }
  return { first, last: Math.max(first, low + 1) };
}

function recyclePdfPages(first, last) {
  for (const [pageNumber, entry] of state.renderedPages) {
    if (pageNumber >= first && pageNumber <= last) continue;
    state.renderTasks.get(pageNumber)?.cancel();
    state.renderTasks.delete(pageNumber);
    entry.canvas.width = 0;
    entry.canvas.height = 0;
    entry.wrapper.remove();
    state.renderedPages.delete(pageNumber);
  }
}

async function renderVisiblePdfPages(context) {
  if (!isCurrent(context)) return;
  const state = context.state;
  if (!state.virtualReady || !state.pdf) return;
  const version = state.renderVersion;
  const visible = visiblePdfRange();
  const first = Math.max(1, visible.first - 2);
  const last = Math.min(state.pageCount, visible.last + 2);
  recyclePdfPages(first, last);
  const stage = document.querySelector('[data-pdf-spacer]');
  if (!stage) return;
  for (let pageNumber = first; pageNumber <= last; pageNumber += 1) {
    if (state.renderedPages.has(pageNumber)) continue;
    const wrapper = document.createElement('div');
    wrapper.className = 'pdf-page';
    wrapper.dataset.pdfPage = pageNumber;
    wrapper.style.top = `${state.pageOffsets[pageNumber - 1]}px`;
    const canvas = document.createElement('canvas');
    canvas.width = 0;
    canvas.height = 0;
    wrapper.append(canvas);
    stage.append(wrapper);
    state.renderedPages.set(pageNumber, { wrapper, canvas });
  }
  for (let pageNumber = first; pageNumber <= last; pageNumber += 1) {
    if (!isCurrent(context) || version !== state.renderVersion) return;
    const entry = state.renderedPages.get(pageNumber);
    if (!entry || entry.canvas.width > 0) continue;
    try {
      const page = await state.pdf.getPage(pageNumber);
      if (!isCurrent(context) || version !== state.renderVersion) return;
      const viewport = page.getViewport({ scale: 1.15 * state.zoom / 100, rotation: state.rotation });
      entry.canvas.width = Math.ceil(viewport.width);
      entry.canvas.height = Math.ceil(viewport.height);
      entry.canvas.style.width = `${viewport.width}px`;
      entry.canvas.style.height = `${viewport.height}px`;
      const canvasContext = entry.canvas.getContext('2d', { alpha: false });
      const task = page.render({ canvasContext, viewport });
      state.renderTasks.set(pageNumber, task);
      await task.promise;
      if (!isCurrent(context) || version !== state.renderVersion) return;
      if (state.renderTasks.get(pageNumber) === task) state.renderTasks.delete(pageNumber);
      await renderPdfTextLayer(page, viewport, entry, pageNumber);
      if (!isCurrent(context) || version !== state.renderVersion) return;
      if (Math.abs(state.pageHeights[pageNumber - 1] - viewport.height) > 1) {
        state.pageHeights[pageNumber - 1] = viewport.height;
        recalcPdfOffsets();
      }
    } catch (error) {
      if (!isCurrent(context) || version !== state.renderVersion) return;
      state.renderTasks.delete(pageNumber);
      if (error?.name === 'RenderingCancelledException') return;
      console.error(error);
      entry.wrapper.textContent = `第 ${pageNumber} 页渲染失败：${error.message}`;
      entry.wrapper.classList.add('pdf-page-error');
    }
  }
}

async function pageSegments(pageNumber) {
  if (state.textCache.has(pageNumber)) return state.textCache.get(pageNumber);
  const page = await state.pdf.getPage(pageNumber);
  const content = await page.getTextContent();
  const segments = [];
  let offset = 0;
  for (const item of content.items) {
    if (!item.str) continue;
    segments.push({ str: item.str, transform: Array.from(item.transform), start: offset, end: offset + item.str.length });
    offset += item.str.length;
  }
  const record = { text: segments.map((segment) => segment.str).join(''), segments };
  state.textCache.set(pageNumber, record);
  return record;
}

async function renderPdfTextLayer(page, viewport, entry, pageNumber) {
  if (!state.util || entry.layer?.isConnected) return;
  const record = await pageSegments(pageNumber);
  const version = state.renderVersion;
  const layer = document.createElement('div');
  layer.className = 'pdf-text-layer';
  layer.style.width = `${viewport.width}px`;
  layer.style.height = `${viewport.height}px`;
  const fragment = document.createDocumentFragment();
  record.segments.forEach((segment, index) => {
    const transform = state.util.transform(viewport.transform, segment.transform);
    const height = Math.hypot(transform[2], transform[3]) || Math.abs(transform[3]) || 10;
    const span = document.createElement('span');
    span.textContent = segment.str;
    span.dataset.segment = String(index);
    span.style.left = `${transform[4]}px`;
    span.style.top = `${transform[5] - height}px`;
    span.style.fontSize = `${height}px`;
    span.style.fontFamily = 'sans-serif';
    const angle = Math.atan2(transform[1], transform[0]);
    if (Math.abs(angle) > 0.001) span.style.transform = `rotate(${angle}rad)`;
    fragment.append(span);
  });
  layer.append(fragment);
  entry.wrapper.append(layer);
  entry.layer = layer;
  if (state.renderVersion === version && isCurrent(binding)) applyPdfHighlight(pageNumber);
}

function applyPdfHighlight(pageNumber) {
  const entry = state.renderedPages.get(pageNumber);
  const spans = entry?.layer?.children;
  const record = state.textCache.get(pageNumber);
  if (!spans?.length || !record) return;
  const current = state.matches[state.matchIndex];
  const pageMatches = state.matches.filter((match) => match.page === pageNumber);
  for (const span of spans) {
    const segment = record.segments[Number(span.dataset.segment)];
    if (!segment) continue;
    const hit = pageMatches.some((match) => match.start < segment.end && match.end > segment.start);
    const active = Boolean(current && current.page === pageNumber && matchStart(current, segment));
    span.classList.toggle('is-hit', hit);
    span.classList.toggle('is-current', active);
  }
}

function matchStart(match, segment) {
  return match.start >= segment.start && match.start < segment.end;
}

function renderSafe(run) {
  try { run(); } catch { /* 页面正在重新渲染，忽略本次高亮 */ }
}

function repaintPdfHighlights() {
  for (const pageNumber of state.renderedPages.keys()) renderSafe(() => applyPdfHighlight(pageNumber));
}

async function searchPdf(query) {
  const trimmed = String(query || '').trim();
  state.matches = [];
  state.matchIndex = -1;
  updatePdfFindCount();
  repaintPdfHighlights();
  if (!state.pdf || !trimmed) return 0;
  const needle = trimmed.toLowerCase();
  for (let pageNumber = 1; pageNumber <= state.pageCount; pageNumber += 1) {
    const record = await pageSegments(pageNumber);
    const haystack = record.text.toLowerCase();
    let index = haystack.indexOf(needle);
    while (index >= 0) {
      state.matches.push({ page: pageNumber, start: index, end: index + needle.length });
      index = haystack.indexOf(needle, index + needle.length);
    }
  }
  updatePdfFindCount();
  if (state.matches.length) gotoPdfMatch(0);
  return state.matches.length;
}

function updatePdfFindCount() {
  const label = document.querySelector('[data-pdf-find-count]');
  if (label) label.textContent = state.matches.length ? `${state.matchIndex + 1} / ${state.matches.length}` : '';
}

function gotoPdfMatch(index) {
  if (!state.matches.length) return;
  state.matchIndex = (index + state.matches.length) % state.matches.length;
  const match = state.matches[state.matchIndex];
  updatePdfFindCount();
  if (state.currentPage !== match.page) {
    const context = binding;
    updatePage(match.page, true);
    window.requestAnimationFrame(() => { if (isCurrent(context)) repaintPdfHighlights(); });
    window.setTimeout(() => { if (isCurrent(context)) repaintPdfHighlights(); }, 260);
  } else repaintPdfHighlights();
}

async function printPdf() {
  const context = binding;
  if (!isCurrent(context) || !state.pdf) {
    toast('请先打开一份 PDF', 'error');
    return;
  }
  if (state.printing) return;
  state.printing = true;
  const holder = document.createElement('div');
  holder.className = 'pdf-print-sheet';
  document.body.append(holder);
  const finish = () => {
    holder.remove();
    if (isCurrent(context)) context.state.printing = false;
    window.removeEventListener('afterprint', finish);
  };
  window.addEventListener('afterprint', finish, { once: true });
  try {
    for (let pageNumber = 1; pageNumber <= state.pageCount; pageNumber += 1) {
      const page = await state.pdf.getPage(pageNumber);
      if (!isCurrent(context)) break;
      const viewport = page.getViewport({ scale: 1.6 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      await page.render({ canvasContext: canvas.getContext('2d', { alpha: false }), viewport }).promise;
      if (!isCurrent(context)) break;
      holder.append(canvas);
    }
    window.print();
    window.setTimeout(finish, 60000);
  } catch (error) {
    finish();
    toast(`打印准备失败：${error.message}`, 'error');
  }
}

function schedulePdfRender() {
  const context = binding;
  if (!isCurrent(context) || !state.virtualReady || state.renderFrame !== null) return;
  const target = context.state;
  if (target.rendering) { target.renderAgain = true; return; }
  target.renderFrame = window.requestAnimationFrame(() => {
    target.renderFrame = null;
    if (!isCurrent(context)) return;
    const renderToken = {};
    target.rendering = renderToken;
    renderVisiblePdfPages(context).catch((error) => {
      if (!isCurrent(context)) return;
      console.error(error);
      const stage = context.shell.querySelector('[data-pdf-stage]');
      if (stage) stage.innerHTML = `<div class="pdf-empty"><h1>页面渲染失败</h1><p>${escapeHtml(error.message)}</p></div>`;
    }).finally(() => {
      if (target.rendering !== renderToken) return;
      target.rendering = false;
      if (isCurrent(context) && target.renderAgain) {
        target.renderAgain = false;
        schedulePdfRender();
      }
    });
  });
}

function scrollToPage(pageNumber, scroll = true) {
  const stage = document.querySelector('[data-pdf-stage]');
  if (!stage || !state.virtualReady) return;
  if (scroll) {
    state.programmaticScroll = true;
    stage.scrollTop = Math.max(0, (state.pageOffsets[pageNumber - 1] || 0) - 28);
    const context = binding;
    window.requestAnimationFrame(() => window.requestAnimationFrame(() => {
      if (isCurrent(context)) context.state.programmaticScroll = false;
    }));
  }
  schedulePdfRender();
}

function updatePage(pageNumber, scroll = true) {
  state.currentPage = Math.max(1, Math.min(state.pageCount || 1, pageNumber));
  document.querySelector('[data-page-input]').value = state.currentPage;
  document.querySelectorAll('[data-goto-page]').forEach((button) => button.classList.toggle('is-active', Number(button.dataset.gotoPage) === state.currentPage));
  scrollToPage(state.currentPage, scroll);
}

async function setZoom(value) {
  const context = binding;
  const currentPage = state.currentPage;
  state.zoom = Math.max(50, Math.min(250, value));
  document.querySelector('[data-zoom-select]').value = String(state.zoom);
  if (await preparePdfLayout(context) && isCurrent(context)) updatePage(currentPage, true);
}

function parsePageRange(value, pageCount) {
  const pages = [];
  for (const part of value.split(/[,，]/)) {
    const range = part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/);
    if (!range) throw new Error('页码格式应为 1-3,5');
    const start = Number(range[1]);
    const end = Number(range[2] || range[1]);
    for (let page = start; page <= end; page += 1) {
      if (page < 1 || page > pageCount) throw new Error(`页码 ${page} 超出范围`);
      if (!pages.includes(page)) pages.push(page);
    }
  }
  if (!pages.length) throw new Error('请至少选择一页');
  return pages;
}

function markDirty() {
  state.dirty = true;
  window.jianzuoApp?.documentChanged?.();
}

async function savePdfResult(bytes, name, context) {
  if (!isCurrent(context)) return null;
  const baseName = stripExtension(name);
  const filePath = await saveBytes(bytes, `${baseName}.pdf`, [{ name: 'PDF 文档', extensions: ['pdf'] }]);
  if (!filePath) return null;
  if (!isCurrent(context)) return filePath;
  const savedPath = window.jianzuo ? filePath : '';
  disposePdf(context.state);
  Object.assign(context.doc, { name: baseName, fileName: `${baseName}.pdf`, path: savedPath, arrayBuffer: bytes.slice(0) });
  state = newPdfState({ name: baseName, arrayBuffer: bytes.slice(0), path: savedPath });
  markDirty();
  state.dirty = false;
  window.jianzuoApp.rememberDocument(context.doc.id, new Blob([bytes], { type: 'application/pdf' }), `${baseName}.pdf`);
  addRecent({ id: context.doc.id, name: baseName, type: 'pdf', path: savedPath, size: `${Math.max(1, Math.round(bytes.byteLength / 1024))} KB` });
  window.jianzuoApp?.documentSaved?.();
  window.jianzuoApp.render();
  toast('PDF 已处理并保存');
  return filePath;
}

async function processPdf(operation, argument = null) {
  const context = binding;
  if (!isCurrent(context) || !state.arrayBuffer) return null;
  if (state.loading || state.loadError) throw new Error(state.loadError || 'PDF 仍在读取中');
  const snapshot = capturePdfSession();
  let selected;
  let pages;
  if (operation === 'merge') {
    selected = argument || await chooseOpenFile();
    if (!selected || !isCurrent(context)) return null;
    if (getExtension(selected.name) !== '.pdf') throw new Error('合并只能选择 PDF 文件');
  }
  if (operation === 'split') {
    const value = argument || prompt('输入要提取的页码，例如 1-3,5', `${snapshot.currentPage}`);
    if (!value) return null;
    pages = parsePageRange(value, snapshot.pageCount);
  }
  if (operation === 'delete-page' && snapshot.pageCount <= 1) throw new Error('至少保留一页');
  if (operation === 'rotate-save' && !snapshot.rotation) throw new Error('请先旋转视图，再保存旋转结果');
  const { PDFDocument, degrees } = await import('pdf-lib');
  const source = await PDFDocument.load(snapshot.arrayBuffer);
  let output = source;
  if (operation === 'rotate-save') {
    source.getPages().forEach((page) => page.setRotation(degrees(page.getRotation().angle + snapshot.rotation)));
  } else {
    output = await PDFDocument.create();
    const indices = operation === 'split' ? pages.map((page) => page - 1) : source.getPageIndices().filter((index) => operation !== 'delete-page' || index !== snapshot.currentPage - 1);
    (await output.copyPages(source, indices)).forEach((page) => output.addPage(page));
    if (selected) {
      const extra = await PDFDocument.load(selected.arrayBuffer);
      (await output.copyPages(extra, extra.getPageIndices())).forEach((page) => output.addPage(page));
    }
  }
  const suffix = { merge: '合并', split: '提取', 'delete-page': '删页', 'rotate-save': '旋转' }[operation];
  const name = `${stripExtension(snapshot.name)}-${suffix}.pdf`;
  const filePath = await savePdfResult(await output.save(), name, context);
  return filePath ? { processed: true, operation, pages, rotation: snapshot.rotation, name, path: filePath } : null;
}

const mergePdf = (picked = null) => processPdf('merge', picked);
const splitPdf = (pages = null) => processPdf('split', pages);
const deleteCurrentPage = () => processPdf('delete-page');
const rotateAndSave = () => processPdf('rotate-save');

async function saveDocument() {
  const context = binding;
  if (!isCurrent(context) || !state.arrayBuffer) return null;
  if (state.loading || state.loadError) throw new Error(state.loadError || 'PDF 仍在读取中');
  const snapshot = capturePdfSession();
  const filePath = await saveBytes(snapshot.arrayBuffer, `${snapshot.name}.pdf`, [{ name: 'PDF 文档', extensions: ['pdf'] }]);
  if (!filePath) return null;
  if (!isCurrent(context)) return filePath;
  const blob = new Blob([snapshot.arrayBuffer], { type: 'application/pdf' });
  state.path = window.jianzuo ? filePath : '';
  state.dirty = false;
  Object.assign(context.doc, { path: state.path, name: snapshot.name, fileName: `${snapshot.name}.pdf` });
  window.jianzuoApp.rememberDocument(context.doc?.id, blob, `${snapshot.name}.pdf`);
  addRecent({ id: context.doc?.id, name: snapshot.name, type: 'pdf', path: state.path, size: `${Math.max(1, Math.round(blob.size / 1024))} KB` });
  window.jianzuoApp?.documentSaved?.();
  toast('PDF 已另存');
  return filePath;
}

export function bindPdf() {
  const context = { state, doc: window.jianzuoApp.activeDoc, shell: document.querySelector('.pdf-shell') };
  binding = context;
  const reportError = (error) => { if (isCurrent(context)) toast(error.message || 'PDF 操作失败', 'error'); };
  document.querySelector('[data-page-input]').value = state.currentPage;
  const zoomSelect = document.querySelector('[data-zoom-select]');
  if (![...zoomSelect.options].some((option) => Number(option.value) === state.zoom)) zoomSelect.add(new Option(`${state.zoom}%`, String(state.zoom)));
  zoomSelect.value = String(state.zoom);
  document.querySelector('[data-editor-home]').addEventListener('click', () => window.jianzuoApp.navigate('home'));
  document.querySelectorAll('[data-pdf-open]').forEach((button) => button.addEventListener('click', () => window.jianzuoApp.openFile()));
  document.querySelector('[data-pdf-save]')?.addEventListener('click', () => saveDocument().catch(reportError));
  document.querySelector('[data-page-prev]').addEventListener('click', () => updatePage(state.currentPage - 1));
  document.querySelector('[data-page-next]').addEventListener('click', () => updatePage(state.currentPage + 1));
  document.querySelector('[data-page-input]').addEventListener('change', (event) => updatePage(Number(event.target.value)));
  document.querySelectorAll('[data-zoom-out], [data-zoom-in], [data-zoom-fit], [data-zoom-select]').forEach((control) => {
    control.addEventListener(control.tagName === 'SELECT' ? 'change' : 'click', () => {
      if (control.hasAttribute('data-zoom-out')) setZoom(state.zoom - 25).catch(reportError);
      if (control.hasAttribute('data-zoom-in')) setZoom(state.zoom + 25).catch(reportError);
      if (control.hasAttribute('data-zoom-select')) setZoom(Number(control.value)).catch(reportError);
      if (control.hasAttribute('data-zoom-fit')) {
        const stage = document.querySelector('[data-pdf-stage]');
        setZoom(Math.round((stage.clientWidth - 80) / (612 * 1.15) * 100)).catch(reportError);
      }
    });
  });
  document.querySelector('[data-rotate]').addEventListener('click', async () => {
    const currentPage = state.currentPage;
    state.rotation = (state.rotation + 90) % 360;
    try {
      if (await preparePdfLayout(context) && isCurrent(context)) updatePage(currentPage, true);
    } catch (error) { reportError(error); }
  });
  document.querySelectorAll('[data-pdf-op]').forEach((button) => button.addEventListener('click', async () => {
    await processPdf(button.dataset.pdfOp).catch(reportError);
  }));
  document.querySelector('[data-pdf-print]')?.addEventListener('click', () => printPdf().catch(reportError));
  const findInput = document.querySelector('[data-pdf-find]');
  let findTimer;
  findInput?.addEventListener('input', () => {
    clearTimeout(findTimer);
    findTimer = setTimeout(() => {
      if (!isCurrent(context)) return;
      searchPdf(findInput.value).catch(reportError);
    }, 260);
  });
  findInput?.addEventListener('keydown', (event) => {
    if (event.key !== 'Enter') return;
    event.preventDefault();
    if (!state.matches.length) {
      searchPdf(findInput.value).catch(reportError);
      return;
    }
    gotoPdfMatch(state.matchIndex + (event.shiftKey ? -1 : 1));
  });
  document.querySelector('[data-pdf-find-next]')?.addEventListener('click', () => gotoPdfMatch(state.matchIndex + 1));
  document.querySelector('[data-pdf-find-prev]')?.addEventListener('click', () => gotoPdfMatch(state.matchIndex - 1));
  document.querySelector('[data-page-list]').addEventListener('click', (event) => {
    const button = event.target.closest('[data-goto-page]');
    if (button) updatePage(Number(button.dataset.gotoPage));
  });
  document.querySelector('[data-pdf-stage]').addEventListener('click', (event) => {
    if (event.target.closest('[data-pdf-open]')) window.jianzuoApp.openFile();
  });
  document.querySelector('[data-pdf-stage]').addEventListener('scroll', () => {
    if (!state.virtualReady) return;
    const { first } = visiblePdfRange();
    if (!state.programmaticScroll && first !== state.currentPage) updatePage(first, false);
    schedulePdfRender();
  }, { passive: true });
  window.addEventListener('resize', schedulePdfRender);
  window.jianzuoApp.registerWorkspace('pdf', {
    ready: () => !context.state.loading,
    get loadError() { return context.state.loadError; },
    save: () => isCurrent(context) ? saveDocument() : null,
    snapshot: () => ({ type: 'pdf', name: state.name, pageCount: state.pageCount, currentPage: state.currentPage, zoom: state.zoom, rotation: state.rotation }),
    merge: (picked) => mergePdf(picked),
    split: (pages) => splitPdf(pages),
    deletePage: () => deleteCurrentPage(),
    rotateSave: () => rotateAndSave()
  });
  const onPdfShortcut = (event) => {
    if (!(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== 'f') return;
    if (!isCurrent(context)) return;
    event.preventDefault();
    findInput?.focus();
    findInput?.select();
  };
  document.addEventListener('keydown', onPdfShortcut);
  if (state.loading) loadPdf(context);
  else if (state.pdf) preparePdfLayout(context).then((ready) => { if (ready && isCurrent(context)) updatePage(state.currentPage); }).catch(reportError);
  else if (state.loadError) context.shell.querySelector('[data-pdf-stage]').innerHTML = `<div class="pdf-empty"><h1>PDF 读取失败</h1><p>${escapeHtml(state.loadError)}</p></div>`;
  return () => {
    window.removeEventListener('resize', schedulePdfRender);
    document.removeEventListener('keydown', onPdfShortcut);
    clearTimeout(findTimer);
    if (binding === context) binding = null;
    disposePdf(context.state);
  };
}
