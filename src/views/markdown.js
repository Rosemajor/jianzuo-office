import { marked } from 'marked';
import DOMPurify from 'dompurify';
import { icon } from '../icons.js';
import { addRecent } from '../store.js';
import { exportPdfFile, readText, saveBlob, toast } from '../file-utils.js';

let state = {
  name: '未命名 Markdown 文档',
  markdown: '',
  path: '',
  dirty: false,
  mode: 'split',
  sidebarTab: 'outline',
  outlineOpen: true,
  zoom: 100
};
const undoStack = [];
const redoStack = [];
let lastHistoryTime = 0;
let historyGroup = '';
let previewTimer = null;
let previewDirty = true;
let composing = false;
let restoredView = null;
let binding = null;

export function captureMarkdownSession() {
  const source = binding?.source;
  const previewPane = document.querySelector('[data-md-preview-pane]');
  return structuredClone({
    state, undoStack, redoStack, lastHistoryTime, historyGroup,
    selection: source?.isConnected ? {
      start: source.selectionStart, end: source.selectionEnd, direction: source.selectionDirection
    } : restoredView?.selection,
    scroll: source?.isConnected ? {
      sourceTop: source.scrollTop, sourceLeft: source.scrollLeft,
      previewTop: previewPane?.scrollTop || 0, previewLeft: previewPane?.scrollLeft || 0
    } : restoredView?.scroll
  });
}

export function restoreMarkdownSession(session) {
  cancelPreview();
  binding = null;
  composing = false;
  const saved = structuredClone(session);
  state = saved.state;
  undoStack.splice(0, undoStack.length, ...(saved.undoStack || []));
  redoStack.splice(0, redoStack.length, ...(saved.redoStack || []));
  lastHistoryTime = saved.lastHistoryTime || 0;
  historyGroup = saved.historyGroup || '';
  restoredView = { selection: saved.selection, scroll: saved.scroll };
  previewDirty = true;
}

function isCurrent(context) {
  return binding === context && state === context?.state && context.source.isConnected
    && window.jianzuoApp?.activeDoc === context.doc;
}

function cancelPreview() {
  clearTimeout(previewTimer);
  previewTimer = null;
}

function schedulePreview() {
  cancelPreview();
  previewDirty = true;
  if (state.mode === 'source' || composing) return;
  previewTimer = setTimeout(flushPreview, 150);
}

function flushPreview() {
  cancelPreview();
  if (previewDirty) renderPreview();
}

const templates = {
  blank: `# 未命名 Markdown 文档

从这里开始记录你的想法。

## 小节标题

- 支持常用的 Markdown 格式
- 左侧大纲可快速跳转
- 修改后记得保存为 .md 文件
`,
  notes: `# 会议笔记

## 议题

- 第一项
- 第二项

## 结论

写在讨论之后形成的明确结论。

## 待办

- [ ] 负责人 / 截止时间

> 提示：左侧「大纲」会自动列出标题，点击即可跳转。
`
};
const template = templates.blank;

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

function countWords(text) {
  const chinese = (text.match(/[\u3400-\u9fff]/g) || []).length;
  const latin = (text.match(/[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*/g) || []).length;
  return chinese + latin;
}

function headingLines(markdown) {
  const lines = markdown.split('\n');
  const headings = [];
  let fence = null;
  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index];
    const fenceMatch = /^ {0,3}(`{3,}|~{3,})/.exec(line);
    if (fenceMatch) {
      const marker = fenceMatch[1][0];
      if (!fence) fence = marker;
      else if (fence === marker) fence = null;
      continue;
    }
    if (fence) continue;
    const atx = /^ {0,3}(#{1,6})[ \t]+(.+?)[ \t]*#*[ \t]*$/.exec(line);
    if (atx) {
      headings.push({ line: index, level: atx[1].length });
      continue;
    }
    const next = lines[index + 1] || '';
    if (line.trim() && !/^\s*([-*+]|\d+\.)\s+/.test(line) && /^ {0,3}(=+|-+)\s*$/.test(next)) {
      headings.push({ line: index, level: next.trim()[0] === '=' ? 1 : 2 });
    }
  }
  return headings;
}

function previewDocument(markdown) {
  const html = marked.parse(markdown, { gfm: true, breaks: false });
  const detached = new DOMParser().parseFromString(html, 'text/html');
  detached.querySelectorAll('img').forEach((image) => {
    const source = image.getAttribute('src') || '';
    if (!/^data:image\/(?:png|gif|jpeg|webp);base64,/i.test(source)) image.removeAttribute('src');
  });
  detached.querySelectorAll('input').forEach((input) => {
    input.disabled = true;
    input.removeAttribute('name');
  });
  return DOMPurify.sanitize(detached.body.innerHTML, {
    USE_PROFILES: { html: true },
    FORBID_TAGS: ['style', 'iframe', 'object', 'embed', 'form', 'button', 'textarea', 'select', 'meta', 'link', 'base', 'svg', 'math', 'video', 'audio', 'source', 'track', 'picture'],
    FORBID_ATTR: ['style', 'srcset']
  });
}

function exportedHtml(name, html) {
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${escapeHtml(name)}</title><style>body{max-width:820px;margin:40px auto;padding:0 24px;color:#26332d;font:16px/1.85 "Microsoft YaHei",sans-serif}h1,h2,h3{color:#173c34;line-height:1.35}h1{font-size:34px}h2{margin-top:36px;font-size:24px}a{color:#2d7560}blockquote{margin:20px 0;padding:8px 18px;border-left:3px solid #2d7560;background:#f1f3ec;color:#58675e}pre{overflow:auto;padding:16px;border-radius:6px;background:#f1f3ec}code{font-family:Consolas,monospace}table{width:100%;border-collapse:collapse}th,td{border:1px solid #d7ddd5;padding:8px 10px;text-align:left}th{background:#eef1e9}img{max-width:100%}hr{border:0;border-top:1px solid #d7ddd5;margin:30px 0}</style></head><body>${html}</body></html>`;
}

export function renderMarkdown(doc, { preserve = false } = {}) {
  cancelPreview();
  composing = false;
  previewDirty = true;
  if (!preserve) {
    binding = null;
    restoredView = null;
    const markdown = doc?.seedTemplate?.markdown
      ? String(doc.seedTemplate.markdown).slice(0, 4 * 1024 * 1024)
      : doc?.arrayBuffer ? readText(doc.arrayBuffer).replace(/^\uFEFF/, '') : (templates[doc?.template] || template);
    state = {
      name: doc?.name || '未命名 Markdown 文档',
      markdown,
      path: doc?.path || '',
      dirty: false,
      mode: 'split',
      sidebarTab: 'outline',
      outlineOpen: true,
      zoom: 100
    };
    undoStack.length = 0;
    redoStack.length = 0;
    lastHistoryTime = 0;
    historyGroup = '';
  }

  return `
    <section class="editor-shell markdown-shell">
      <header class="editor-topbar">
        <button class="icon-button" data-editor-home title="返回工作台">${icon('chevronLeft', 20)}</button>
        <span class="editor-file-icon markdown-color">${icon('markdown', 19)}</span>
        <div class="document-title-wrap"><input class="document-title" value="${escapeHtml(state.name)}" aria-label="文档名称"/><span class="save-status" data-save-status>已就绪</span></div>
        <div class="editor-top-actions">
          <button class="button button-compact" data-md-find-open>${icon('search', 16)}查找</button>
          <button class="button button-compact" data-action="print">${icon('print', 16)}打印</button>
          <div class="export-wrap"><button class="button button-compact" data-export-toggle>${icon('download', 16)}导出${icon('chevronDown', 13)}</button><div class="export-menu" hidden><button data-md-export="pdf">PDF 文档 (.pdf)</button><button data-md-export="html">网页 (.html)</button><button data-md-export="txt">纯文本 (.txt)</button></div></div>
          <button class="button button-primary button-compact" data-action="save">${icon('save', 16)}保存</button>
        </div>
      </header>
      <div class="markdown-toolbar" aria-label="Markdown 格式工具栏">
        <div class="ribbon-group"><button data-md-command="undo" title="撤销">${icon('undo', 18)}</button><button data-md-command="redo" title="重做">${icon('redo', 18)}</button></div>
        <div class="ribbon-group"><select data-md-block aria-label="段落格式"><option value="p">正文</option><option value="h1">标题 1</option><option value="h2">标题 2</option><option value="h3">标题 3</option><option value="quote">引用</option><option value="code">代码块</option></select></div>
        <div class="ribbon-group"><button data-md-command="bold" title="加粗 Ctrl+B"><strong>B</strong></button><button data-md-command="italic" title="斜体 Ctrl+I"><em>I</em></button><button data-md-command="strike" title="删除线"><span class="strike-glyph">S</span></button><button data-md-command="code" title="行内代码">${icon('command', 17)}</button></div>
        <div class="ribbon-group"><button data-md-command="bullet" title="项目列表">${icon('list', 18)}</button><button data-md-command="ordered" title="编号列表">${icon('ordered', 18)}</button><button data-md-command="task" title="任务列表">${icon('validation', 18)}</button><button data-md-command="quote" title="引用">${icon('comment', 18)}</button></div>
        <div class="ribbon-group"><button data-md-command="link" title="链接 Ctrl+K">${icon('link', 18)}</button><button data-md-command="image" title="图片">${icon('image', 18)}</button><button data-md-command="table" title="表格">${icon('table', 18)}</button><button data-md-command="hr" title="水平线">${icon('minus', 18)}</button></div>
        <span class="ribbon-hint">${icon('shield', 13)} Markdown 原文始终保存在本机</span>
      </div>
      <div class="markdown-findbar" data-md-findbar hidden>
        <input data-md-find-query type="search" placeholder="查找内容" aria-label="查找内容"/>
        <input data-md-find-replace placeholder="替换为" aria-label="替换内容"/>
        <span data-md-find-status></span>
        <button data-md-find-prev title="上一处">${icon('chevronLeft', 16)}</button>
        <button data-md-find-next title="下一处">${icon('chevronRight', 16)}</button>
        <button data-md-find-replace-once>替换</button><button data-md-find-replace-all>全部替换</button>
        <button data-md-find-close title="关闭">${icon('close', 16)}</button>
      </div>
      <div class="markdown-workspace">
        <aside class="markdown-sidebar ${state.outlineOpen ? '' : 'is-collapsed'}">
          <div class="markdown-sidebar-tabs"><button data-md-sidebar-tab="file" class="${state.sidebarTab === 'file' ? 'is-active' : ''}">文件</button><button data-md-sidebar-tab="outline" class="${state.sidebarTab === 'outline' ? 'is-active' : ''}">大纲</button><button class="markdown-sidebar-toggle" data-md-outline-toggle title="收起侧栏">${icon('chevronLeft', 15)}</button></div>
          <div class="markdown-file-pane" data-md-file-pane ${state.sidebarTab === 'file' ? '' : 'hidden'}>
            <span class="markdown-file-badge">${icon('markdown', 25)}</span><strong data-md-file-name></strong><small data-md-file-path>尚未保存</small>
            <button class="button button-ghost button-compact" data-md-open>${icon('folder', 15)}打开 Markdown</button>
            <p>支持 .md 和 .markdown，使用 UTF-8 编码保存。</p>
          </div>
          <nav class="markdown-outline-list" data-md-outline ${state.sidebarTab === 'outline' ? '' : 'hidden'} aria-label="文档大纲"></nav>
        </aside>
        <button class="markdown-sidebar-restore" data-md-outline-toggle title="展开大纲" ${state.outlineOpen ? 'hidden' : ''}>${icon('chevronRight', 15)}</button>
        <div class="markdown-workarea" data-md-mode="${state.mode}">
          <div class="markdown-source-pane" data-md-source-pane><div class="markdown-pane-label">MARKDOWN</div><textarea data-md-source spellcheck="false" aria-label="Markdown 源代码"></textarea></div>
          <div class="markdown-preview-pane" data-md-preview-pane><div class="markdown-pane-label">预览</div><article class="markdown-body" data-md-preview></article></div>
        </div>
      </div>
      <footer class="editor-statusbar markdown-statusbar">
        <span data-md-word-count>0 词</span><span data-md-char-count>0 字符</span><span class="status-spacer"></span>
        <span>${icon('shield', 13)} 本地编辑</span>
        <div class="markdown-mode-switch"><button data-md-mode="source">源码</button><button data-md-mode="split" class="is-active">分栏</button><button data-md-mode="preview">预览</button></div>
        <button data-md-zoom="-10" title="缩小">−</button><span data-md-zoom-label>100%</span><button data-md-zoom="10" title="放大">＋</button>
      </footer>
    </section>`;
}

function markDirty() {
  state.dirty = true;
  const status = document.querySelector('[data-save-status]');
  if (status) status.textContent = '有未保存的更改';
  window.jianzuoApp?.documentChanged?.();
}

function updateCounts() {
  const source = document.querySelector('[data-md-source]');
  if (!source) return;
  const text = source.value;
  document.querySelector('[data-md-word-count]').textContent = `${countWords(text).toLocaleString('zh-CN')} 词`;
  document.querySelector('[data-md-char-count]').textContent = `${text.replace(/\s/g, '').length.toLocaleString('zh-CN')} 字符`;
}

function renderPreview() {
  const preview = document.querySelector('[data-md-preview]');
  if (!preview) return;
  preview.innerHTML = previewDocument(state.markdown);
  const lines = headingLines(state.markdown);
  const headings = Array.from(preview.querySelectorAll('h1,h2,h3,h4,h5,h6'));
  const outline = document.querySelector('[data-md-outline]');
  outline.innerHTML = headings.length ? headings.map((heading, index) => {
    heading.id = `md-heading-${index + 1}`;
    const level = Number(heading.tagName.slice(1));
    const sourceLine = lines[index]?.line;
    return `<button class="markdown-outline-item level-${level}" data-md-heading="${heading.id}" ${sourceLine === undefined ? '' : `data-md-line="${sourceLine}"`}><span>${escapeHtml(heading.textContent)}</span></button>`;
  }).join('') : '<div class="markdown-outline-empty">添加标题后，大纲会显示在这里。</div>';
  previewDirty = false;
  updateSidebarFile();
}

function updateSidebarFile() {
  const name = document.querySelector('[data-md-file-name]');
  const filePath = document.querySelector('[data-md-file-path]');
  if (name) name.textContent = `${state.name}.md`;
  if (filePath) filePath.textContent = state.path || '尚未保存';
}

function recordHistory(previous, merge = false) {
  if (previous === state.markdown) return;
  const now = Date.now();
  const mergeTyping = merge && historyGroup === 'typing' && (composing || now - lastHistoryTime < 800) && undoStack.length;
  if (!mergeTyping) {
    undoStack.push(previous);
    if (undoStack.length > 100) undoStack.shift();
  }
  redoStack.length = 0;
  lastHistoryTime = now;
  historyGroup = merge ? 'typing' : 'edit';
}

function updateFromEditor(merge = false) {
  const source = document.querySelector('[data-md-source]');
  if (!source) return;
  const previous = state.markdown;
  if (previous === source.value) return;
  state.markdown = source.value;
  recordHistory(previous, merge);
  schedulePreview();
  updateCounts();
  markDirty();
}

function travelHistory(direction) {
  const source = document.querySelector('[data-md-source]');
  const from = direction < 0 ? undoStack : redoStack;
  const to = direction < 0 ? redoStack : undoStack;
  if (!from.length) return;
  to.push(state.markdown);
  state.markdown = from.pop();
  source.value = state.markdown;
  historyGroup = 'history';
  schedulePreview();
  updateCounts();
  markDirty();
}

function replaceSelection(before, after = '', placeholder = '文本') {
  const source = document.querySelector('[data-md-source]');
  const start = source.selectionStart;
  const end = source.selectionEnd;
  const selected = source.value.slice(start, end);
  const content = selected || placeholder;
  source.focus();
  source.setSelectionRange(start, end);
  const inserted = `${before}${content}${after}`;
  source.setRangeText(inserted, start, end, 'end');
  if (!selected) source.setSelectionRange(start + before.length, start + before.length + placeholder.length);
  updateFromEditor();
  return { start, end, selected, content };
}

function selectedLineRange(source) {
  const start = source.selectionStart > 0 ? source.value.lastIndexOf('\n', source.selectionStart - 1) + 1 : 0;
  const nextBreak = source.value.indexOf('\n', source.selectionEnd);
  const end = nextBreak < 0 ? source.value.length : nextBreak;
  return { start, end };
}

function transformLines(transform) {
  const source = document.querySelector('[data-md-source]');
  const { start, end } = selectedLineRange(source);
  const original = source.value.slice(start, end);
  const replacement = transform(original.split('\n'));
  source.focus();
  source.setSelectionRange(start, end);
  source.setRangeText(replacement, start, end, 'end');
  source.setSelectionRange(start, start + replacement.length);
  updateFromEditor();
}

function togglePrefix(pattern, prefix) {
  transformLines((lines) => {
    const active = lines.filter((line) => line.trim()).every((line) => pattern.test(line));
    return lines.map((line) => active ? line.replace(pattern, '') : `${prefix}${line}`).join('\n');
  });
}

function formatBlock(kind) {
  if (kind === 'code') {
    transformLines((lines) => ['```', ...lines, '```'].join('\n'));
    return;
  }
  const prefixes = { h1: /^#\s+/, h2: /^##\s+/, h3: /^###\s+/, quote: /^>\s?/ };
  const labels = { h1: '# ', h2: '## ', h3: '### ', quote: '> ' };
  if (kind === 'p') transformLines((lines) => lines.map((line) => line.replace(/^(?:#{1,6}\s+|>\s?)/, '')).join('\n'));
  else togglePrefix(prefixes[kind], labels[kind]);
}

function applyFormat(command) {
  if (command === 'bold') replaceSelection('**', '**', '加粗文本');
  else if (command === 'italic') replaceSelection('*', '*', '斜体文本');
  else if (command === 'strike') replaceSelection('~~', '~~', '删除线文本');
  else if (command === 'code') replaceSelection('`', '`', '代码');
  else if (command === 'bullet') togglePrefix(/^[-*+]\s+/, '- ');
  else if (command === 'quote') togglePrefix(/^>\s?/, '> ');
  else if (command === 'task') togglePrefix(/^[-*+]\s+\[[ xX]\]\s+/, '- [ ] ');
  else if (command === 'ordered') transformLines((lines) => {
    const active = lines.filter((line) => line.trim()).every((line) => /^\d+\.\s+/.test(line));
    return lines.map((line, index) => active ? line.replace(/^\d+\.\s+/, '') : `${index + 1}. ${line}`).join('\n');
  });
  else if (command === 'link') {
    const result = replaceSelection('[', '](https://)', '链接文字');
    document.querySelector('[data-md-source]').setSelectionRange(result.start + result.content.length + 3, result.start + result.content.length + 11);
  } else if (command === 'image') {
    const result = replaceSelection('![', '](https://)', '图片说明');
    document.querySelector('[data-md-source]').setSelectionRange(result.start + result.content.length + 3, result.start + result.content.length + 11);
  } else if (command === 'table') replaceSelection('', '', '| 列 1 | 列 2 |\n| --- | --- |\n| 内容 | 内容 |');
  else if (command === 'hr') {
    const source = document.querySelector('[data-md-source]');
    const { end } = selectedLineRange(source);
    source.focus();
    source.setSelectionRange(end, end);
    const insertion = `${source.value.slice(0, end).endsWith('\n') || end === 0 ? '' : '\n'}\n---\n`;
    source.setRangeText(insertion, end, end, 'end');
    updateFromEditor();
  } else if (command === 'undo' || command === 'redo') {
    travelHistory(command === 'undo' ? -1 : 1);
  }
}

function setMode(mode) {
  if (!['source', 'split', 'preview'].includes(mode)) return;
  state.mode = mode;
  const workarea = document.querySelector('.markdown-workarea');
  if (workarea) workarea.dataset.mdMode = mode;
  document.querySelectorAll('.markdown-mode-switch [data-md-mode]').forEach((button) => button.classList.toggle('is-active', button.dataset.mdMode === mode));
  if (mode === 'source') {
    cancelPreview();
    document.querySelector('[data-md-source]')?.focus();
  } else if (!composing) flushPreview();
}

function applyZoom(delta) {
  state.zoom = Math.max(70, Math.min(150, state.zoom + delta));
  const source = document.querySelector('[data-md-source]');
  const preview = document.querySelector('[data-md-preview]');
  if (source) source.style.fontSize = `${13 * state.zoom / 100}px`;
  if (preview) preview.style.fontSize = `${15 * state.zoom / 100}px`;
  const label = document.querySelector('[data-md-zoom-label]');
  if (label) label.textContent = `${state.zoom}%`;
}

function jumpToHeading(button) {
  const headingId = button.dataset.mdHeading;
  const heading = document.querySelector(`[data-md-preview] #${CSS.escape(headingId)}`);
  if (!heading) return;
  if (state.mode === 'preview') {
    heading.scrollIntoView({ behavior: 'smooth', block: 'start' });
    return;
  }
  const source = document.querySelector('[data-md-source]');
  const line = Number(button.dataset.mdLine || 0);
  const lines = state.markdown.split('\n');
  const offset = lines.slice(0, line).reduce((total, value) => total + value.length + 1, 0);
  source.focus();
  source.setSelectionRange(offset, offset + (lines[line]?.length || 0));
  source.scrollTop = Math.max(0, line * 22 - 80);
}

function literalPattern(query, flags = 'gi') {
  return new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), flags);
}

function findMatch(direction = 1) {
  const source = document.querySelector('[data-md-source]');
  const query = document.querySelector('[data-md-find-query]').value;
  const status = document.querySelector('[data-md-find-status]');
  if (!query) { status.textContent = ''; return; }
  // Keep original offsets: lowercasing Unicode text can change its length.
  const matches = Array.from(source.value.matchAll(literalPattern(query)));
  if (!matches.length) { status.textContent = '未找到'; return; }
  let matchIndex = direction > 0
    ? matches.findIndex((match) => match.index >= source.selectionEnd)
    : matches.map((match) => match.index < source.selectionStart).lastIndexOf(true);
  if (matchIndex < 0) matchIndex = direction > 0 ? 0 : matches.length - 1;
  const { index } = matches[matchIndex];
  setMode('source');
  source.focus();
  source.setSelectionRange(index, index + matches[matchIndex][0].length);
  source.scrollTop = Math.max(0, source.value.slice(0, index).split('\n').length * 22 - 100);
  status.textContent = `${matches.length} 处匹配`;
}

function replaceFind(all) {
  const source = document.querySelector('[data-md-source]');
  const query = document.querySelector('[data-md-find-query]').value;
  const replacement = document.querySelector('[data-md-find-replace]').value;
  if (!query) return;
  const selectedMatches = () => {
    const selected = source.value.slice(source.selectionStart, source.selectionEnd);
    return literalPattern(query, 'i').exec(selected)?.[0].length === selected.length;
  };
  if (all) {
    const next = source.value.replace(literalPattern(query), () => replacement);
    source.focus();
    source.setSelectionRange(0, source.value.length);
    source.setRangeText(next, 0, source.value.length, 'end');
    updateFromEditor();
    document.querySelector('[data-md-find-status]').textContent = '已全部替换';
    return;
  }
  if (!selectedMatches()) findMatch(1);
  if (!selectedMatches()) return;
  source.focus();
  source.setRangeText(replacement, source.selectionStart, source.selectionEnd, 'end');
  updateFromEditor();
  findMatch(1);
}

async function saveDocument() {
  const context = binding;
  if (!isCurrent(context)) throw new Error('Markdown 文档已切换，请在当前文档中保存');
  updateFromEditor(true);
  const titleValue = context.title.value;
  const name = titleValue.trim() || '未命名 Markdown 文档';
  const markdown = state.markdown;
  const blob = new Blob([markdown], { type: 'text/markdown;charset=utf-8' });
  try {
    const filePath = await saveBlob(blob, `${name}.md`, [{ name: 'Markdown 文档', extensions: ['md', 'markdown'] }]);
    if (!filePath) return null;
    // Dialogs and writes can finish after a different tab has been restored.
    if (!isCurrent(context)) return filePath;
    const unchanged = state.markdown === markdown && context.title.value === titleValue;
    state.path = window.jianzuo ? filePath : '';
    if (unchanged) {
      state.name = name;
      context.title.value = name;
      state.dirty = false;
    }
    if (context.doc) {
      context.doc.path = state.path;
      context.doc.name = state.name;
      context.doc.fileName = `${name}.md`;
    }
    window.jianzuoApp.rememberDocument(context.doc?.id, blob, `${name}.md`);
    document.querySelector('[data-save-status]').textContent = unchanged ? '已保存到本地' : '有未保存的更改';
    addRecent({ id: context.doc?.id, name, type: 'markdown', path: state.path, size: `${Math.max(1, Math.round(blob.size / 1024))} KB` });
    updateSidebarFile();
    if (unchanged) window.jianzuoApp?.documentSaved?.();
    else window.jianzuoApp?.documentChanged?.();
    toast('Markdown 文档已保存');
    return filePath;
  } catch (error) {
    if (isCurrent(context)) document.querySelector('[data-save-status]').textContent = '保存失败';
    throw error;
  }
}

async function exportDocument(kind) {
  try {
    flushPreview();
    const preview = document.querySelector('[data-md-preview]');
    if (kind === 'pdf') {
      const filePath = await exportPdfFile({
        html: exportedHtml(state.name, preview?.innerHTML || ''),
        suggestedName: state.name || '未命名 Markdown',
        options: { pageSize: 'A4', margins: { top: 18, bottom: 18, left: 18, right: 18 } }
      });
      if (filePath) toast('已导出 PDF');
      return filePath;
    }
    const html = kind === 'html' ? exportedHtml(state.name, preview?.innerHTML || '') : preview?.innerText || state.markdown;
    const blob = new Blob([html], { type: kind === 'html' ? 'text/html;charset=utf-8' : 'text/plain;charset=utf-8' });
    const filePath = await saveBlob(blob, `${state.name}.${kind}`, [{ name: kind === 'html' ? '网页' : '纯文本', extensions: [kind] }]);
    if (filePath) toast(`已导出 ${kind.toUpperCase()}`);
  } catch (error) {
    toast(`导出失败：${error.message}`, 'error');
  }
}

export function bindMarkdown() {
  const source = document.querySelector('[data-md-source]');
  const title = document.querySelector('.document-title');
  const context = { source, title, state, doc: window.jianzuoApp?.activeDoc };
  binding = context;
  source.value = state.markdown;
  setMode(state.mode);
  updateCounts();
  updateSidebarFile();
  applyZoom(0);
  document.querySelector('[data-save-status]').textContent = state.dirty ? '有未保存的更改' : '已就绪';
  if (restoredView?.selection) {
    const { start, end, direction } = restoredView.selection;
    source.setSelectionRange(start, end, direction);
  }
  if (restoredView?.scroll) {
    const scroll = restoredView.scroll;
    source.scrollTop = scroll.sourceTop;
    source.scrollLeft = scroll.sourceLeft;
    const previewPane = document.querySelector('[data-md-preview-pane]');
    previewPane.scrollTop = scroll.previewTop;
    previewPane.scrollLeft = scroll.previewLeft;
  }
  restoredView = null;
  const beforePrint = () => { if (isCurrent(context)) flushPreview(); };
  window.addEventListener('beforeprint', beforePrint);

  title.addEventListener('input', () => {
    state.name = title.value;
    markDirty();
    updateSidebarFile();
  });
  source.addEventListener('compositionstart', () => {
    composing = true;
    historyGroup = '';
    cancelPreview();
  });
  source.addEventListener('compositionend', () => {
    updateFromEditor(true);
    composing = false;
    historyGroup = '';
    schedulePreview();
  });
  source.addEventListener('input', () => updateFromEditor(true));
  source.addEventListener('keydown', (event) => {
    if (composing || event.isComposing || event.keyCode === 229) {
      event.stopPropagation();
      return;
    }
    const modifier = event.ctrlKey || event.metaKey;
    if (modifier && event.key.toLowerCase() === 'z') {
      event.preventDefault();
      travelHistory(event.shiftKey ? 1 : -1);
    } else if (modifier && event.key.toLowerCase() === 'y') {
      event.preventDefault();
      travelHistory(1);
    } else if (modifier && !event.shiftKey && ['b', 'i', 'k'].includes(event.key.toLowerCase())) {
      event.preventDefault();
      event.stopPropagation();
      applyFormat({ b: 'bold', i: 'italic', k: 'link' }[event.key.toLowerCase()]);
    } else if (modifier && event.shiftKey && event.key.toLowerCase() === 'x') {
      event.preventDefault();
      applyFormat('strike');
    } else if (modifier && event.key.toLowerCase() === 'f') {
      event.preventDefault();
      document.querySelector('[data-md-findbar]').hidden = false;
      document.querySelector('[data-md-find-query]').focus();
    } else if (event.key === 'Tab') {
      event.preventDefault();
      transformLines((lines) => lines.map((line) => event.shiftKey ? line.replace(/^ {1,2}/, '') : `  ${line}`).join('\n'));
    }
  });

  document.querySelectorAll('[data-md-command]').forEach((button) => {
    button.addEventListener('mousedown', (event) => event.preventDefault());
    button.addEventListener('click', () => applyFormat(button.dataset.mdCommand));
  });
  document.querySelector('[data-md-block]').addEventListener('change', (event) => formatBlock(event.target.value));
  document.querySelectorAll('[data-action]').forEach((button) => button.addEventListener('click', async () => {
    if (button.dataset.action === 'save') {
      try { await saveDocument(); }
      catch (error) { toast(`保存失败：${error.message}`, 'error'); }
    }
    if (button.dataset.action === 'print') {
      flushPreview();
      window.print();
    }
  }));
  document.querySelector('[data-editor-home]').addEventListener('click', () => window.jianzuoApp.navigate('home'));
  document.querySelector('[data-md-open]').addEventListener('click', () => window.jianzuoApp.openFile());
  document.querySelector('[data-export-toggle]').addEventListener('click', () => {
    const menu = document.querySelector('.export-menu');
    menu.hidden = !menu.hidden;
  });
  document.querySelectorAll('[data-md-export]').forEach((button) => button.addEventListener('click', async () => {
    document.querySelector('.export-menu').hidden = true;
    await exportDocument(button.dataset.mdExport);
  }));
  document.querySelectorAll('[data-md-mode]').forEach((button) => button.addEventListener('click', () => setMode(button.dataset.mdMode)));
  document.querySelectorAll('[data-md-zoom]').forEach((button) => button.addEventListener('click', () => applyZoom(Number(button.dataset.mdZoom))));
  document.querySelectorAll('[data-md-sidebar-tab]').forEach((button) => button.addEventListener('click', () => {
    state.sidebarTab = button.dataset.mdSidebarTab;
    document.querySelectorAll('[data-md-sidebar-tab]').forEach((item) => item.classList.toggle('is-active', item === button));
    document.querySelector('[data-md-outline]').hidden = state.sidebarTab !== 'outline';
    document.querySelector('[data-md-file-pane]').hidden = state.sidebarTab !== 'file';
  }));
  document.querySelectorAll('[data-md-outline-toggle]').forEach((button) => button.addEventListener('click', () => {
    state.outlineOpen = !state.outlineOpen;
    document.querySelector('.markdown-sidebar').classList.toggle('is-collapsed', !state.outlineOpen);
    document.querySelector('.markdown-sidebar-restore').hidden = state.outlineOpen;
  }));
  document.querySelector('[data-md-outline]').addEventListener('click', (event) => {
    const button = event.target.closest('[data-md-heading]');
    if (button) jumpToHeading(button);
  });
  document.querySelector('[data-md-preview]').addEventListener('click', async (event) => {
    const link = event.target.closest('a[href]');
    if (!link) return;
    const href = link.getAttribute('href');
    if (!window.jianzuo || href.startsWith('#')) return;
    event.preventDefault();
    if (!/^https?:\/\//i.test(href)) {
      toast('本地或非网页链接未自动打开，请从原文中复制路径。', 'error');
      return;
    }
    try { await window.jianzuo.openExternal(href); }
    catch (error) { toast(`链接打开失败：${error.message}`, 'error'); }
  });

  document.querySelector('[data-md-find-open]').addEventListener('click', () => {
    document.querySelector('[data-md-findbar]').hidden = false;
    document.querySelector('[data-md-find-query]').focus();
  });
  document.querySelector('[data-md-find-close]').addEventListener('click', () => { document.querySelector('[data-md-findbar]').hidden = true; });
  document.querySelector('[data-md-find-next]').addEventListener('click', () => findMatch(1));
  document.querySelector('[data-md-find-prev]').addEventListener('click', () => findMatch(-1));
  document.querySelector('[data-md-find-query]').addEventListener('input', () => findMatch(1));
  document.querySelector('[data-md-find-query]').addEventListener('keydown', (event) => {
    if (event.key === 'Enter') { event.preventDefault(); findMatch(event.shiftKey ? -1 : 1); }
    if (event.key === 'Escape') document.querySelector('[data-md-findbar]').hidden = true;
  });
  document.querySelector('[data-md-find-replace-once]').addEventListener('click', () => replaceFind(false));
  document.querySelector('[data-md-find-replace-all]').addEventListener('click', () => replaceFind(true));

  window.jianzuoApp.registerWorkspace('markdown', {
    save: saveDocument,
    ready: () => true,
    templatePayload: () => state.markdown,
    snapshot: () => ({
      type: 'markdown', name: state.name, markdown: state.markdown, text: state.markdown,
      headings: headingLines(state.markdown).length, mode: state.mode, dirty: state.dirty
    }),
    apply: (args = {}) => {
      for (const key of Object.keys(args)) if (!['markdown', 'text', 'append', 'title'].includes(key)) throw new Error(`Markdown 操作包含不允许的参数：${key}`);
      if (typeof args.markdown !== 'string' && typeof args.text !== 'string') throw new Error('Markdown 操作缺少内容');
      for (const key of ['markdown', 'text']) if (args[key] !== undefined && typeof args[key] !== 'string') throw new Error('Markdown 内容格式无效');
      if ((args.markdown?.length || 0) > 300000 || (args.text?.length || 0) > 300000) throw new Error('Markdown 内容过长');
      if (args.append !== undefined && typeof args.append !== 'boolean') throw new Error('Markdown 追加参数无效');
      if (args.title !== undefined && (typeof args.title !== 'string' || args.title.length > 100)) throw new Error('Markdown 文档标题无效');
      const content = args.markdown ?? args.text;
      const previous = state.markdown;
      state.markdown = args.append && state.markdown.trim() ? `${state.markdown.replace(/\s+$/, '')}\n\n${content}` : content;
      recordHistory(previous);
      source.value = state.markdown;
      if (args.title !== undefined) {
        state.name = args.title;
        title.value = args.title;
      }
      schedulePreview();
      updateCounts();
      markDirty();
      return { type: 'markdown', name: state.name, length: state.markdown.length, appended: Boolean(args.append) };
    }
  });
  return () => {
    window.removeEventListener('beforeprint', beforePrint);
    if (binding !== context) return;
    cancelPreview();
    composing = false;
    binding = null;
  };
}
