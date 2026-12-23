import { loadJSZip } from '../lib/jszip.js';
import { icon } from '../icons.js';
import { addRecent, getSettings } from '../store.js';
import { exportPdfFile, getExtension, readText, saveBlob, stripExtension, toast } from '../file-utils.js';
import { sanitizeHtml } from '../mcp-bridge.js';

const JSZip = await loadJSZip();

const PAGE_SIZES = {
  a4: { width: 794, height: 1123, docx: { width: 11906, height: 16838 }, print: 'A4' },
  letter: { width: 816, height: 1056, docx: { width: 12240, height: 15840 }, print: 'Letter' }
};
const PAGE_MARGINS = { narrow: 15, normal: 20, wide: 25 };
const PX_PER_MM = 3.7795;
const TWIPS_PER_MM = 56.6929;
const TWIPS_PER_PX = 15;

let state = {
  name: '未命名文档',
  html: '',
  dirty: false,
  path: '',
  zoom: 100,
  loading: false,
  pageSize: 'a4',
  importedPageSize: 'a4',
  orientation: 'portrait',
  importedOrientation: 'portrait',
  margin: 'normal',
  importedMargin: 'normal',
  headerText: '',
  importedHeaderText: '',
  footerText: '',
  importedFooterText: '',
  pageNumbers: false,
  importedPageNumbers: false,
  sectionMetadata: null,
  originalHtml: ''
};

let binding;

function isCurrent(context) {
  return Boolean(context && binding === context && state === context.state && window.jianzuoApp.activeDoc === context.doc && context.shell.isConnected);
}

export function captureWriterSession() {
  const editor = binding?.shell.querySelector('[data-writer-editor]');
  if (editor?.isConnected && !state.loading && !state.loadError) state.html = editor.innerHTML;
  return structuredClone(state);
}

export function restoreWriterSession(session) {
  binding = null;
  state = session ? structuredClone(session) : null;
}

const templates = {
  blank: '<h1>未命名文档</h1><p><br></p>',
  letter: '<h1>关于____的函</h1><p><strong>致：</strong>________</p><p>　　您好！现就________事宜函告如下：</p><p>　　一、________</p><p>　　二、________</p><p>　　以上内容如蒙垂察，敬请回复。</p><p style="text-align:right">发函单位（盖章）</p><p style="text-align:right">____年__月__日</p>',
  report: '<p class="doc-kicker">PRODUCT / 2026</p><h1>产品发布计划</h1><p class="doc-lead">让每一次发布都有清晰的方向、节奏与可衡量的结果。</p><h2>01 / 目标</h2><p>本次发布聚焦核心体验，围绕“更快上手、更少打扰”建立用户认知。</p><ul><li>完成首屏信息重构</li><li>上线三项高频效率能力</li><li>收集 30 位种子用户反馈</li></ul><h2>02 / 里程碑</h2><table><tbody><tr><th>阶段</th><th>时间</th><th>负责人</th></tr><tr><td>内容准备</td><td>11.25 — 11.28</td><td>产品组</td></tr><tr><td>开发联调</td><td>11.29 — 12.03</td><td>研发组</td></tr><tr><td>正式发布</td><td>12.05</td><td>运营组</td></tr></tbody></table><h2>03 / 下一步</h2><p>确认发布清单，建立每日 15 分钟同步机制。</p>',
  meeting: '<p class="doc-kicker">MEETING NOTES</p><h1>项目周会纪要</h1><p><strong>时间：</strong>2026 年 11 月 24 日　<strong>主持：</strong>项目组</p><h2>议题</h2><ol><li>本周进度与风险</li><li>下一阶段优先级</li><li>待协调资源</li></ol><h2>结论</h2><p>在这里记录讨论后形成的明确结论。</p><h2>行动项</h2><table><tbody><tr><th>事项</th><th>负责人</th><th>截止时间</th></tr><tr><td>待补充</td><td>—</td><td>—</td></tr></tbody></table>'
};

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

export function renderWriter(doc, { preserve = false } = {}) {
  if (!preserve || !state) {
    binding = null;
    state = {
      originalBuffer: doc?.arrayBuffer?.slice(0) || null,
      importKind: doc?.importKind,
      history: { past: [], future: [] },
      revision: 0,
      loadError: null,
      name: doc?.name || '未命名文档',
      html: doc?.seedTemplate?.html || templates[doc?.template] || templates.blank,
      dirty: false,
      path: doc?.path || '',
      zoom: 100,
      loading: Boolean(doc?.arrayBuffer && getExtension(doc.fileName) === '.docx'),
      pageSize: doc?.seedTemplate?.pageSize === 'letter' ? 'letter' : 'a4',
      importedPageSize: 'a4',
      orientation: doc?.seedTemplate?.orientation === 'landscape' ? 'landscape' : 'portrait',
      importedOrientation: 'portrait',
      margin: PAGE_MARGINS[doc?.seedTemplate?.margin] ? doc.seedTemplate.margin : 'normal',
      importedMargin: 'normal',
      headerText: String(doc?.seedTemplate?.headerText || '').slice(0, 200),
      importedHeaderText: '',
      footerText: String(doc?.seedTemplate?.footerText || '').slice(0, 200),
      importedFooterText: '',
      pageNumbers: Boolean(doc?.seedTemplate?.pageNumbers),
      importedPageNumbers: false,
      sectionMetadata: null,
      originalHtml: ''
    };

    if (doc?.arrayBuffer && doc.importKind === 'text') state.html = `<pre>${escapeHtml(readText(doc.arrayBuffer))}</pre>`;
    if (doc?.arrayBuffer && doc.importKind === 'html') state.loading = true;
  }

  return `
    <section class="editor-shell writer-shell">
      <header class="editor-topbar">
        <button class="icon-button" data-editor-home title="返回工作台">${icon('chevronLeft', 20)}</button>
        <span class="editor-file-icon writer-color">${icon('file', 19)}</span>
        <div class="document-title-wrap"><input class="document-title" value="${escapeHtml(state.name)}" aria-label="文档名称"/><span class="save-status" data-save-status>${state.loading ? '正在读取文档…' : '已就绪'}</span></div>
        <div class="editor-top-actions">
          <button class="button button-compact" data-action="print">${icon('print', 16)}打印</button>
          <div class="export-wrap"><button class="button button-compact" data-export-toggle>${icon('download', 16)}导出${icon('chevronDown', 13)}</button><div class="export-menu" hidden><button data-export="docx">Word 文档 (.docx)</button><button data-export="md">Markdown 文档 (.md)</button><button data-export="html">网页 (.html)</button><button data-export="txt">纯文本 (.txt)</button><button data-export="pdf">PDF 文档 (.pdf)</button></div></div>
          <button class="button button-primary button-compact" data-action="save">${icon('save', 16)}保存</button>
        </div>
      </header>
      <div class="ribbon-tabs"><button class="is-active" data-ribbon-tab="home">开始</button><button data-ribbon-tab="insert">插入</button><button data-ribbon-tab="layout">页面布局</button><button data-ribbon-tab="view">视图</button><span class="ribbon-collaboration">${icon('shield', 14)} 仅在本机编辑</span></div>
      <div class="ribbon" data-ribbon="home">
        <div class="ribbon-group"><button data-command="undo" title="撤销">${icon('undo', 18)}</button><button data-command="redo" title="重做">${icon('redo', 18)}</button></div>
        <div class="ribbon-group wide"><select data-format-block aria-label="段落样式"><option value="p">正文</option><option value="h1">标题 1</option><option value="h2">标题 2</option><option value="h3">标题 3</option><option value="blockquote">引用</option></select><select data-font-family aria-label="字体"><option value="Microsoft YaHei">微软雅黑</option><option value="SimSun">宋体</option><option value="KaiTi">楷体</option><option value="Arial">Arial</option><option value="Georgia">Georgia</option></select><input data-font-size type="number" min="8" max="72" value="14" aria-label="字号"/></div>
        <div class="ribbon-group"><button data-command="bold" title="加粗"><strong>B</strong></button><button data-command="italic" title="斜体"><em>I</em></button><button data-command="underline" title="下划线"><span class="underline-glyph">U</span></button><label class="color-tool" title="文字颜色"><span>A</span><input type="color" data-text-color value="#1c2924"/><i></i></label><label class="color-tool" title="高亮"><span>${icon('highlight', 16)}</span><input type="color" data-highlight-color value="#f2d47e"/><i></i></label></div>
        <div class="ribbon-group"><button data-command="justifyLeft" title="左对齐">${icon('alignLeft', 18)}</button><button data-command="justifyCenter" title="居中">${icon('alignCenter', 18)}</button><button data-command="justifyRight" title="右对齐">${icon('alignRight', 18)}</button><button data-command="justifyFull" title="两端对齐">${icon('alignJustify', 18)}</button></div>
        <div class="ribbon-group"><button data-command="insertUnorderedList" title="项目符号">${icon('list', 18)}</button><button data-command="insertOrderedList" title="编号">${icon('ordered', 18)}</button></div>
        <div class="ribbon-group wide"><select data-line-height aria-label="行距"><option value="">行距</option><option value="1">1.0</option><option value="1.15">1.15</option><option value="1.5">1.5</option><option value="2">2.0</option></select><select data-paragraph-spacing aria-label="段间距"><option value="">段间距</option><option value="compact">紧凑</option><option value="normal">标准</option><option value="loose">宽松</option></select><button data-paragraph-action="indent" title="首行缩进 2 字符">首行缩进</button><button data-paragraph-action="clear" title="清除所选段落的手动排版">清除排版</button></div>
      </div>
      <div class="ribbon ribbon-hidden" data-ribbon="insert"><div class="ribbon-group wide"><button data-insert="image">${icon('image', 18)}图片</button><button data-insert="table">${icon('table', 18)}表格</button><button data-insert="pagebreak">${icon('page', 18)}分页符</button><button data-insert="hr">${icon('minus', 18)}分割线</button><button data-insert="link">${icon('link', 18)}链接</button><button data-insert="date">${icon('clock', 18)}日期</button><button data-writer-action="find">${icon('search', 17)}查找替换</button></div><p class="ribbon-hint">粘贴时自动移除网页样式，保持文档整洁。</p></div>
      <div class="ribbon ribbon-hidden" data-ribbon="layout">
        <div class="ribbon-group wide"><button data-page-size="a4" class="is-selected">A4</button><button data-page-size="letter">Letter</button></div>
        <div class="ribbon-group"><button data-page-orientation="portrait" class="is-selected">纵向</button><button data-page-orientation="landscape">横向</button></div>
        <div class="ribbon-group"><select data-page-margin aria-label="页边距"><option value="narrow">窄边距 15 mm</option><option value="normal" selected>普通边距 20 mm</option><option value="wide">宽边距 25 mm</option></select></div>
        <div class="ribbon-group wide"><label class="ribbon-field"><span>页眉</span><input data-page-header value="${escapeHtml(state.headerText)}" placeholder="留空则不显示"/></label><label class="ribbon-field"><span>页脚</span><input data-page-footer value="${escapeHtml(state.footerText)}" placeholder="留空则不显示"/></label><label class="ribbon-check"><input type="checkbox" data-page-numbers ${state.pageNumbers ? 'checked' : ''}/><span>页码</span></label></div>
        <div class="ribbon-group"><button data-action="print">${icon('print', 17)}打印预览</button><button data-export="pdf">${icon('download', 17)}导出 PDF</button></div>
      </div>
      <div class="ribbon ribbon-hidden" data-ribbon="view"><div class="ribbon-group wide"><button data-zoom="90">90%</button><button data-zoom="100" class="is-selected">100%</button><button data-zoom="110">110%</button><button data-action="focus">${icon('fullscreen', 17)}专注模式</button></div><p class="ribbon-hint">页眉、页脚与页码会写入 DOCX，并在导出 PDF 时逐页生效。</p></div>
      <div class="editor-canvas writer-canvas">
        <div class="page-ruler"><span>0</span><span>1</span><span>2</span><span>3</span><span>4</span><span>5</span><span>6</span><span>7</span><span>8</span><span>9</span><span>10</span><span>11</span><span>12</span><span>13</span><span>14</span><span>15</span><span>16</span><span>17</span><span>18</span><span>19</span></div>
        <div class="document-stage"><div class="page-frame">
          <div class="page-running-head" data-page-head ${state.headerText ? '' : 'hidden'}>${escapeHtml(state.headerText)}</div>
          <article class="document-page ${state.pageSize === 'letter' ? 'page-letter' : ''} ${state.loading ? 'is-loading' : ''}" contenteditable="${!state.loading}" spellcheck="false" data-writer-editor>${state.loading ? '<div class="loading-note">正在解析 DOCX 文档…</div>' : state.html}</article>
          <div class="page-running-foot" data-page-foot ${state.footerText || state.pageNumbers ? '' : 'hidden'}>${escapeHtml(state.footerText)}${state.footerText && state.pageNumbers ? '　' : ''}${state.pageNumbers ? '<span data-page-number>第 1 页</span>' : ''}</div>
        </div></div>
      </div>
      <footer class="editor-statusbar"><span data-word-count>0 字</span><span>第 1 页，共 1 页</span><span class="status-spacer"></span><span>${icon('shield', 13)} 本地编辑</span><button data-zoom="90">−</button><span data-zoom-label>100%</span><button data-zoom="110">＋</button></footer>
    </section>`;
}

function countWords(text) {
  const chinese = (text.match(/[\u3400-\u9fff]/g) || []).length;
  const latin = (text.match(/[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*/g) || []).length;
  return chinese + latin;
}

function storyText(story) {
  return (story || [])
    .map((paragraph) => (paragraph.runs || []).map((run) => run.text || '').join(''))
    .join('\n')
    .trim();
}

function storyHasPageNumber(story) {
  return (story || []).some((paragraph) => (paragraph.runs || []).some((run) => run.pageNumber));
}

function marginMillimeters() {
  return PAGE_MARGINS[state.margin] || PAGE_MARGINS.normal;
}

function pageGeometry() {
  const size = PAGE_SIZES[state.pageSize] || PAGE_SIZES.a4;
  const landscape = state.orientation === 'landscape';
  return {
    width: landscape ? size.height : size.width,
    height: landscape ? size.width : size.height,
    docx: size.docx,
    print: size.print,
    landscape
  };
}

function applyPageLayout() {
  const page = document.querySelector('.document-page');
  if (!page) return;
  const geometry = pageGeometry();
  const padding = Math.round(marginMillimeters() * PX_PER_MM);
  const frame = document.querySelector('.page-frame');
  if (frame) {
    frame.style.setProperty('--page-width', `${geometry.width}px`);
    frame.style.setProperty('--page-margin', `${padding}px`);
  }
  page.style.width = `${geometry.width}px`;
  page.style.minHeight = `${geometry.height}px`;
  page.style.padding = `${padding}px`;
  page.classList.toggle('page-letter', state.pageSize === 'letter');
  const head = document.querySelector('[data-page-head]');
  if (head) {
    head.textContent = state.headerText;
    head.hidden = !state.headerText;
  }
  const foot = document.querySelector('[data-page-foot]');
  if (foot) {
    foot.textContent = state.footerText;
    if (state.pageNumbers) {
      const number = document.createElement('span');
      number.setAttribute('data-page-number', '');
      number.textContent = state.footerText ? '　第 1 页' : '第 1 页';
      foot.append(number);
    }
    foot.hidden = !state.footerText && !state.pageNumbers;
  }
  let style = document.querySelector('style[data-writer-page]');
  if (!style) {
    style = document.createElement('style');
    style.setAttribute('data-writer-page', '');
    document.head.append(style);
  }
  style.textContent = `@media print { @page { size: ${geometry.print} ${geometry.landscape ? 'landscape' : 'portrait'}; margin: ${marginMillimeters()}mm; } }`;
  document.querySelectorAll('[data-page-size]').forEach((button) => button.classList.toggle('is-selected', button.dataset.pageSize === state.pageSize));
  document.querySelectorAll('[data-page-orientation]').forEach((button) => button.classList.toggle('is-selected', button.dataset.pageOrientation === state.orientation));
  const marginSelect = document.querySelector('[data-page-margin]');
  if (marginSelect) marginSelect.value = state.margin;
}

const PARAGRAPH_BLOCKS = 'p,h1,h2,h3,li,blockquote,div';
const SPACING_VALUES = { compact: '6px', normal: '13px', loose: '24px' };

function selectedBlocks() {
  const editor = document.querySelector('[data-writer-editor]');
  const selection = window.getSelection();
  if (!editor || !selection?.rangeCount || !editor.contains(selection.anchorNode)) return [];
  const blocks = new Set();
  for (let index = 0; index < selection.rangeCount; index += 1) {
    const range = selection.getRangeAt(index);
    if (range.collapsed) {
      const node = range.startContainer.nodeType === Node.ELEMENT_NODE ? range.startContainer : range.startContainer.parentElement;
      const block = node?.closest?.(PARAGRAPH_BLOCKS);
      if (block && block !== editor && editor.contains(block)) blocks.add(block);
      continue;
    }
    const walker = document.createTreeWalker(editor, NodeFilter.SHOW_ELEMENT);
    while (walker.nextNode()) {
      const element = walker.currentNode;
      if (element === editor || !element.matches(PARAGRAPH_BLOCKS)) continue;
      if (range.intersectsNode(element)) blocks.add(element);
    }
  }
  return [...blocks].filter((block) => ![...blocks].some((other) => other !== block && block.contains(other)));
}

function applyParagraphStyle(apply) {
  const blocks = selectedBlocks();
  if (!blocks.length) {
    toast('请先把光标放到要设置的段落里', 'error');
    return false;
  }
  blocks.forEach((block) => apply(block));
  markDirty();
  return true;
}

function setParagraphProperty(property, value) {
  return applyParagraphStyle((block) => {
    if (value) block.style.setProperty(property, value);
    else block.style.removeProperty(property);
  });
}

function toggleFirstLineIndent() {
  const blocks = selectedBlocks();
  if (!blocks.length) {
    toast('请先把光标放到要设置的段落里', 'error');
    return;
  }
  const allIndented = blocks.every((block) => block.style.textIndent === '2em');
  blocks.forEach((block) => {
    if (allIndented) block.style.removeProperty('text-indent');
    else block.style.setProperty('text-indent', '2em');
  });
  markDirty();
}

function clearParagraphFormatting() {
  applyParagraphStyle((block) => ['line-height', 'text-indent', 'margin-top', 'margin-bottom'].forEach((property) => block.style.removeProperty(property)));
}

function printableHtml(snapshot) {
  const name = escapeHtml(snapshot.name || '未命名文档');
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>${name}</title><style>
    body{margin:0;color:#26332d;font-family:"Microsoft YaHei",sans-serif;font-size:11pt;line-height:1.9}
    h1{font-size:24pt;color:#173c34;margin:0 0 18px}
    h2{font-size:16pt;color:#173c34;margin:22px 0 10px}
    h3{font-size:13pt;margin:18px 0 8px}
    p{margin:0 0 13px}
    ul,ol{padding-left:23px}
    li{margin:6px 0}
    table{width:100%;border-collapse:collapse;margin:14px 0 20px;font-size:10pt}
    th,td{border:1px solid #d7ddd5;padding:8px 10px;text-align:left}
    th{background:#eef1e9;color:#173c34}
    blockquote{margin:18px 0;padding:10px 17px;border-left:3px solid #2d7560;background:#f1f3ec;color:#58675e}
    img{max-width:100%;height:auto}
    hr{border:0;border-top:1px solid #d7ddd5;margin:24px 0}
  </style></head><body>${snapshot.html}</body></html>`;
}

function pdfOptions(snapshot) {
  const geometry = pageGeometry();
  const margin = marginMillimeters();
  return {
    pageSize: geometry.print,
    landscape: geometry.landscape,
    margins: { top: margin, bottom: margin, left: margin, right: margin },
    headerText: snapshot.headerText,
    footerText: snapshot.footerText,
    pageNumbers: snapshot.pageNumbers
  };
}

function uiStory(text, pageNumber) {
  const runs = [];
  if (text) runs.push({ text });
  if (pageNumber) runs.push({ pageNumber: true });
  return runs.length ? [{ alignment: 'center', runs }] : undefined;
}

function layoutUnchanged() {
  return state.pageSize === state.importedPageSize
    && state.orientation === state.importedOrientation
    && state.margin === state.importedMargin
    && state.headerText === state.importedHeaderText
    && state.footerText === state.importedFooterText
    && state.pageNumbers === state.importedPageNumbers;
}

function wordAttribute(element, name) {
  return element?.getAttributeNS?.('http://schemas.openxmlformats.org/wordprocessingml/2006/main', name) || element?.getAttribute?.(`w:${name}`) || '';
}

function relationshipAttribute(element, name = 'id') {
  return element.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', name) || element.getAttribute(`r:${name}`) || '';
}

function normalizeWordPart(part, target) {
  const normalized = target.replaceAll('\\', '/');
  if (normalized.startsWith('/')) return normalized.slice(1);
  const segments = part.split('/').slice(0, -1);
  for (const segment of normalized.split('/')) {
    if (!segment || segment === '.') continue;
    if (segment === '..') segments.pop();
    else segments.push(segment);
  }
  return segments.join('/');
}

async function wordRelationships(zip, part, parser) {
  const segments = part.split('/');
  const name = segments.pop();
  const file = zip.file(`${segments.join('/')}/_rels/${name}.rels`);
  if (!file) return new Map();
  const xml = parser.parseFromString(await file.async('string'), 'application/xml');
  return new Map(Array.from(xml.getElementsByTagNameNS('*', 'Relationship'), (item) => [item.getAttribute('Id'), { type: item.getAttribute('Type') || '', target: item.getAttribute('Target') || '', external: item.getAttribute('TargetMode') === 'External' }]));
}

async function readWordStory(zip, part, relationships, parser) {
  const file = zip.file(part);
  if (!file) return [];
  const xml = parser.parseFromString(await file.async('string'), 'application/xml');
  const paragraphs = [];
  for (const paragraph of Array.from(xml.getElementsByTagNameNS('*', 'p'))) {
    const alignment = wordAttribute(paragraph.getElementsByTagNameNS('*', 'jc')[0] || {}, 'val');
    const runs = [];
    for (const run of Array.from(paragraph.getElementsByTagNameNS('*', 'r'))) {
      const properties = run.getElementsByTagNameNS('*', 'rPr')[0];
      const bold = Boolean(properties?.getElementsByTagNameNS('*', 'b').length);
      const italics = Boolean(properties?.getElementsByTagNameNS('*', 'i').length);
      const text = Array.from(run.getElementsByTagNameNS('*', 't')).map((node) => node.textContent).join('');
      if (text) runs.push({ text, bold, italics });
      if (run.getElementsByTagNameNS('*', 'br').length) runs.push({ break: true });
      const instruction = Array.from(run.getElementsByTagNameNS('*', 'instrText')).map((node) => node.textContent).join('');
      if (/PAGE\b/.test(instruction)) runs.push({ pageNumber: true });
      if (/NUMPAGES\b/.test(instruction)) runs.push({ totalPages: true });
      const blip = run.getElementsByTagNameNS('*', 'blip')[0];
      const embed = blip ? relationshipAttribute(blip, 'embed') : '';
      const relationship = relationships.get(embed);
      if (!relationship || relationship.external) continue;
      const mediaPath = normalizeWordPart(part, relationship.target);
      const media = zip.file(mediaPath);
      if (!media) continue;
      const extent = run.getElementsByTagNameNS('*', 'extent')[0];
      const extension = mediaPath.toLowerCase().split('.').pop();
      const mime = extension === 'jpg' || extension === 'jpeg' ? 'image/jpeg' : extension === 'gif' ? 'image/gif' : extension === 'webp' ? 'image/webp' : 'image/png';
      runs.push({ image: await media.async('base64'), mime, width: Math.max(1, Math.round(Number(extent?.getAttribute('cx') || 952500) / 9525)), height: Math.max(1, Math.round(Number(extent?.getAttribute('cy') || 952500) / 9525)) });
    }
    paragraphs.push({ alignment, runs });
  }
  return paragraphs;
}

async function readDocxMetadata(arrayBuffer) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const parser = new DOMParser();
  const documentFile = zip.file('word/document.xml');
  if (!documentFile) return null;
  const documentXml = parser.parseFromString(await documentFile.async('string'), 'application/xml');
  const sections = Array.from(documentXml.getElementsByTagNameNS('*', 'sectPr'));
  const section = sections.at(-1);
  if (!section) return null;
  const size = section.getElementsByTagNameNS('*', 'pgSz')[0];
  const margins = section.getElementsByTagNameNS('*', 'pgMar')[0];
  const relationships = await wordRelationships(zip, 'word/document.xml', parser);
  const headers = {};
  const footers = {};
  for (const reference of [...Array.from(section.getElementsByTagNameNS('*', 'headerReference')), ...Array.from(section.getElementsByTagNameNS('*', 'footerReference'))]) {
    const relationship = relationships.get(relationshipAttribute(reference));
    if (!relationship || relationship.external) continue;
    const type = reference.getAttributeNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'type') || reference.getAttribute('w:type') || 'default';
    const storyPath = normalizeWordPart('word/document.xml', relationship.target);
    const storyRelationships = await wordRelationships(zip, storyPath, parser);
    const story = await readWordStory(zip, storyPath, storyRelationships, parser);
    if (reference.tagName.endsWith('headerReference')) headers[type] = story;
    else footers[type] = story;
  }
  const margin = (name) => {
    const raw = wordAttribute(margins || {}, name);
    if (!raw) return undefined;
    const value = Number(raw);
    return Number.isFinite(value) ? value : undefined;
  };
  return {
    width: Number(wordAttribute(size || {}, 'w')) || 11906,
    height: Number(wordAttribute(size || {}, 'h')) || 16838,
    margins: { top: margin('top'), right: margin('right'), bottom: margin('bottom'), left: margin('left'), header: margin('header'), footer: margin('footer') },
    headers,
    footers,
    titlePage: Boolean(section.getElementsByTagNameNS('*', 'titlePg').length)
  };
}

function htmlSkeleton(html) {
  const container = document.createElement('div');
  container.innerHTML = html;
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT);
  const nodes = [];
  while (walker.nextNode()) nodes.push(walker.currentNode);
  nodes.forEach((node) => node.replaceWith(document.createTextNode('\uE000')));
  return container.innerHTML;
}

function htmlParagraphs(container) {
  return Array.from(container.querySelectorAll('h1,h2,h3,p,li'));
}

function setWordText(node, value) {
  node.textContent = value;
  const namespace = 'http://www.w3.org/XML/1998/namespace';
  if (/^\s|\s$/.test(value)) node.setAttributeNS(namespace, 'xml:space', 'preserve');
  else node.removeAttributeNS(namespace, 'space');
}

function patchWordParagraph(paragraph, replacement) {
  if (/\r|\n/.test(replacement)) return false;
  const nodes = Array.from(paragraph.getElementsByTagNameNS('*', 't'));
  const original = nodes.map((node) => node.textContent).join('');
  if (original === replacement) return true;
  if (!nodes.length) return false;
  let prefix = 0;
  while (prefix < original.length && prefix < replacement.length && original[prefix] === replacement[prefix]) prefix += 1;
  let suffix = 0;
  while (suffix < original.length - prefix && suffix < replacement.length - prefix && original[original.length - suffix - 1] === replacement[replacement.length - suffix - 1]) suffix += 1;
  const start = prefix;
  const end = original.length - suffix;
  let cursor = 0;
  let startIndex = 0;
  let endIndex = 0;
  let startOffset = 0;
  let endOffset = 0;
  for (let index = 0; index < nodes.length; index += 1) {
    const next = cursor + nodes[index].textContent.length;
    if (start >= cursor && start <= next) { startIndex = index; startOffset = start - cursor; }
    if (end >= cursor && end <= next) { endIndex = index; endOffset = end - cursor; break; }
    cursor = next;
  }
  if (startIndex === endIndex) {
    const node = nodes[startIndex];
    setWordText(node, node.textContent.slice(0, startOffset) + replacement.slice(prefix, replacement.length - suffix) + node.textContent.slice(endOffset));
    return true;
  }
  setWordText(nodes[startIndex], nodes[startIndex].textContent.slice(0, startOffset) + replacement.slice(prefix, replacement.length - suffix));
  for (let index = startIndex + 1; index < endIndex; index += 1) setWordText(nodes[index], '');
  setWordText(nodes[endIndex], nodes[endIndex].textContent.slice(endOffset));
  return true;
}

async function createPreservedDocxBlob(cleanHtml, state) {
  const original = state.originalBuffer;
  if (!original || state.importKind || !state.originalHtml || !layoutUnchanged() || htmlSkeleton(state.originalHtml) !== htmlSkeleton(cleanHtml)) return null;
  const current = document.createElement('div');
  current.innerHTML = cleanHtml;
  const blocks = htmlParagraphs(current);
  const zip = await JSZip.loadAsync(original.slice(0));
  const parser = new DOMParser();
  const documentXml = parser.parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const paragraphs = Array.from(documentXml.getElementsByTagNameNS('*', 'p'));
  if (paragraphs.length !== blocks.length) return null;
  for (let index = 0; index < paragraphs.length; index += 1) {
    if (!patchWordParagraph(paragraphs[index], blocks[index].textContent)) return null;
  }
  zip.file('word/document.xml', new XMLSerializer().serializeToString(documentXml));
  return new Blob([await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

async function loadImportedDocument(context) {
  const { doc } = context;
  const editor = context.shell.querySelector('[data-writer-editor]');
  const original = context.state.originalBuffer || doc?.arrayBuffer;
  if (!original || !editor) return;
  try {
    let html = '';
    let metadata = null;
    if (doc.importKind === 'html') {
      html = readText(original);
    } else {
      if (getExtension(doc.fileName) === '.docx') metadata = await readDocxMetadata(original);
      const mammoth = await import('mammoth');
      const result = await mammoth.convertToHtml({ arrayBuffer: original });
      html = result.value;
    }
    const DOMPurify = (await import('dompurify')).default;
    if (!isCurrent(context)) return;
    editor.innerHTML = DOMPurify.sanitize(html, { USE_PROFILES: { html: true } });
    state.sectionMetadata = metadata;
    if (metadata) {
      state.pageSize = metadata.width >= 12000 && metadata.width < 13000 ? 'letter' : 'a4';
      state.importedPageSize = state.pageSize;
      state.orientation = metadata.width > metadata.height ? 'landscape' : 'portrait';
      state.importedOrientation = state.orientation;
      const average = ['top', 'right', 'bottom', 'left'].map((side) => metadata.margins?.[side]).filter((value) => Number.isFinite(value));
      const averageTwips = average.length ? average.reduce((sum, value) => sum + value, 0) / average.length : 1134;
      state.margin = averageTwips <= 950 ? 'narrow' : averageTwips >= 1300 ? 'wide' : 'normal';
      state.importedMargin = state.margin;
      state.headerText = storyText(metadata.headers?.default);
      state.importedHeaderText = state.headerText;
      state.footerText = storyText(metadata.footers?.default);
      state.importedFooterText = state.footerText;
      state.pageNumbers = storyHasPageNumber(metadata.footers?.default) || storyHasPageNumber(metadata.headers?.default);
      state.importedPageNumbers = state.pageNumbers;
      const headerInput = document.querySelector('[data-page-header]');
      if (headerInput) headerInput.value = state.headerText;
      const footerInput = document.querySelector('[data-page-footer]');
      if (footerInput) footerInput.value = state.footerText;
      const numbersInput = document.querySelector('[data-page-numbers]');
      if (numbersInput) numbersInput.checked = state.pageNumbers;
    }
    applyPageLayout();
    state.html = editor.innerHTML;
    state.originalHtml = editor.innerHTML;
    state.history = { past: [], future: [] };
    state.loading = false;
    state.loadError = null;
    editor.contentEditable = 'true';
    editor.classList.remove('is-loading');
    document.querySelector('[data-save-status]').textContent = '已打开';
    updateCounts();
  } catch (error) {
    if (!isCurrent(context)) return;
    console.error(error);
    state.loadError = error.message || '文档读取失败';
    state.loading = false;
    editor.innerHTML = '<h1>文档读取失败</h1><p>请确认文件未损坏，或先使用原软件另存为 DOCX。</p>';
    editor.classList.remove('is-loading');
    editor.contentEditable = 'false';
    toast(`DOCX 导入失败：${error.message}`, 'error');
  }
}

function updateCounts() {
  const editor = document.querySelector('[data-writer-editor]');
  if (!editor) return;
  const count = countWords(editor.innerText || '');
  document.querySelector('[data-word-count]').textContent = `${count.toLocaleString('zh-CN')} 字`;
  const pages = Math.max(1, Math.ceil((editor.innerText || '').length / 1100));
  const pageStatus = document.querySelector('.editor-statusbar > span:nth-child(2)');
  if (pageStatus) pageStatus.textContent = `第 1 页，共 ${pages} 页`;
}

function markDirty(recordHistory = true) {
  if (state.loading || state.loadError) return;
  const editor = document.querySelector('[data-writer-editor]');
  const html = editor?.innerHTML ?? state.html;
  state.history ||= { past: [], future: [] };
  if (recordHistory && html !== state.html) {
    state.history.past.push(state.html);
    if (state.history.past.length > 100) state.history.past.shift();
    state.history.future = [];
  }
  state.html = html;
  state.dirty = true;
  state.revision = (state.revision || 0) + 1;
  const status = document.querySelector('[data-save-status]');
  if (status) status.textContent = '有未保存的更改';
  window.jianzuoApp?.documentChanged?.();
}

function changeHistory(redo = false) {
  const history = state.history;
  const source = redo ? history?.future : history?.past;
  if (!source?.length || state.loading) return;
  const editor = document.querySelector('[data-writer-editor]');
  (redo ? history.past : history.future).push(editor.innerHTML);
  editor.innerHTML = source.pop();
  markDirty(false);
  updateCounts();
}

function applyZoom(zoom) {
  state.zoom = Math.max(60, Math.min(160, zoom));
  document.querySelector('.document-stage').style.zoom = state.zoom / 100;
  document.querySelector('[data-zoom-label]').textContent = `${state.zoom}%`;
  document.querySelectorAll('[data-zoom]').forEach((button) => button.classList.toggle('is-selected', Number(button.dataset.zoom) === state.zoom));
}

function inlineRuns(node, inherited = {}, Docx) {
  if (node.nodeType === Node.TEXT_NODE) {
    const value = node.textContent.replace(/\u00a0/g, ' ');
    if (!value) return [];
    return [new Docx.TextRun({ text: value, bold: inherited.bold, italics: inherited.italics, underline: inherited.underline ? {} : undefined, color: inherited.color, size: inherited.size, font: inherited.font })];
  }
  if (node.nodeName === 'BR') return [new Docx.TextRun({ break: 1 })];
  if (node.nodeName === 'IMG') {
    const image = inherited.images?.get(node.getAttribute('src'));
    return image ? [image] : [];
  }
  const next = { ...inherited };
  if (['B', 'STRONG'].includes(node.nodeName)) next.bold = true;
  if (['I', 'EM'].includes(node.nodeName)) next.italics = true;
  if (node.nodeName === 'U') next.underline = true;
  if (node.style?.color && node.style.color !== 'inherit') next.color = node.style.color.replace('#', '');
  if (node.style?.fontSize) next.size = Math.round(parseFloat(node.style.fontSize) * 2);
  if (node.style?.fontFamily) next.font = node.style.fontFamily.split(',')[0].replace(/["']/g, '');
  return Array.from(node.childNodes).flatMap((child) => inlineRuns(child, next, Docx));
}

async function buildWordStory(story, kind, Docx) {
  if (!Array.isArray(story)) return undefined;
  const alignMap = { left: Docx.AlignmentType.LEFT, center: Docx.AlignmentType.CENTER, right: Docx.AlignmentType.RIGHT, both: Docx.AlignmentType.JUSTIFIED };
  const paragraphs = [];
  for (const model of story) {
    const runs = [];
    for (const run of model.runs) {
      if (run.text !== undefined) runs.push(new Docx.TextRun({ text: run.text, bold: run.bold, italics: run.italics }));
      if (run.break) runs.push(new Docx.TextRun({ break: 1 }));
      if (run.pageNumber) runs.push(new Docx.TextRun({ children: [Docx.PageNumber.CURRENT] }));
      if (run.totalPages) runs.push(new Docx.TextRun({ children: [Docx.PageNumber.TOTAL_PAGES] }));
      if (run.image) {
        const response = await fetch(`data:${run.mime || 'image/png'};base64,${run.image}`);
        const data = new Uint8Array(await response.arrayBuffer());
        runs.push(new Docx.ImageRun({ data, type: run.mime === 'image/jpeg' ? 'jpg' : run.mime?.split('/')[1] || 'png', transformation: { width: run.width || 100, height: run.height || 100 } }));
      }
    }
    paragraphs.push(new Docx.Paragraph({ alignment: alignMap[model.alignment], children: runs.length ? runs : [new Docx.TextRun('')] }));
  }
  return kind === 'header' ? new Docx.Header({ children: paragraphs }) : new Docx.Footer({ children: paragraphs });
}

async function createDocxBlob(state = captureWriterSession()) {
  const [{ Document, Packer, Paragraph, TextRun, ImageRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType, Header, Footer, PageNumber, PageOrientation }, DOMPurifyModule] = await Promise.all([import('docx'), import('dompurify')]);
  const Docx = { Document, Packer, Paragraph, TextRun, ImageRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType, Header, Footer, PageNumber };
  const DOMPurify = DOMPurifyModule.default;
  const clean = DOMPurify.sanitize(state.html, { USE_PROFILES: { html: true } });
  const preserved = await createPreservedDocxBlob(clean, state);
  if (preserved) return preserved;
  const container = document.createElement('div');
  container.innerHTML = clean;
  const imageRuns = new Map();
  for (const imageElement of container.querySelectorAll('img[src^="data:image/"]')) {
    const source = imageElement.getAttribute('src');
    const response = await fetch(source);
    const data = new Uint8Array(await response.arrayBuffer());
    const bitmap = await createImageBitmap(new Blob([data]));
    const ratio = Math.min(1, 520 / bitmap.width);
    imageRuns.set(source, new ImageRun({ data, transformation: { width: Math.round(bitmap.width * ratio), height: Math.round(bitmap.height * ratio) } }));
    bitmap.close();
  }
  const body = [];
  const headingMap = { H1: HeadingLevel.HEADING_1, H2: HeadingLevel.HEADING_2, H3: HeadingLevel.HEADING_3 };
  const alignMap = { left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED };

  function paragraph(element, options = {}) {
    const alignment = element.style?.textAlign || element.align;
    const runs = inlineRuns(element, { images: imageRuns }, Docx);
    const rawLineHeight = (element.style?.lineHeight || '').trim();
    const lineMultiple = /^\d*\.?\d+$/.test(rawLineHeight) ? Number(rawLineHeight) : null;
    const marginBottom = Number.parseFloat(element.style?.marginBottom || '');
    const marginTop = Number.parseFloat(element.style?.marginTop || '');
    const fontSizePt = Number.parseFloat(element.style?.fontSize || '') * 0.75 || 10.5;
    const spacing = {
      after: Number.isFinite(marginBottom) ? Math.round(marginBottom * TWIPS_PER_PX) : 140,
      line: lineMultiple ? Math.round(240 * lineMultiple) : 320
    };
    if (Number.isFinite(marginTop)) spacing.before = Math.round(marginTop * TWIPS_PER_PX);
    const indent = /^2em$/i.test(element.style?.textIndent || '') ? { firstLine: Math.round(2 * fontSizePt * 20) } : undefined;
    return new Paragraph({
      ...options,
      pageBreakBefore: element.style?.pageBreakBefore === 'always',
      alignment: alignMap[alignment] || AlignmentType.LEFT,
      spacing,
      indent,
      children: runs.length ? runs : [new TextRun('')]
    });
  }

  function walk(element) {
    if (['H1', 'H2', 'H3'].includes(element.tagName)) {
      body.push(paragraph(element, { heading: headingMap[element.tagName] }));
      return;
    }
    if (element.tagName === 'TABLE') {
      const rows = Array.from(element.rows).map((row) => new TableRow({
        children: Array.from(row.cells).map((cell) => new TableCell({
          width: { size: Math.floor(8500 / Math.max(1, row.cells.length)), type: WidthType.PERCENTAGE },
          children: Array.from(cell.childNodes).filter((node) => node.nodeType === Node.ELEMENT_NODE || node.textContent.trim()).map((node) => node.nodeType === Node.ELEMENT_NODE ? paragraph(node) : new Paragraph(node.textContent))
        }))
      }));
      if (rows.length) body.push(new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } }));
      body.push(new Paragraph(''));
      return;
    }
    if (element.tagName === 'UL' || element.tagName === 'OL') {
      Array.from(element.children).filter((child) => child.tagName === 'LI').forEach((item) => {
        body.push(paragraph(item, { bullet: element.tagName === 'UL' ? { level: 0 } : undefined, numbering: element.tagName === 'OL' ? { reference: 'ordered-list', level: 0 } : undefined }));
      });
      return;
    }
    if (element.tagName === 'HR') {
      body.push(new Paragraph({ border: { bottom: { color: 'BFC7C1', style: 'single', size: 6, space: 1 } } }));
      return;
    }
    if (['DIV', 'SECTION', 'ARTICLE', 'BLOCKQUOTE'].includes(element.tagName) && Array.from(element.children).some((child) => ['P', 'H1', 'H2', 'H3', 'UL', 'OL', 'TABLE', 'DIV'].includes(child.tagName))) {
      Array.from(element.childNodes).forEach((child) => {
        if (child.nodeType === Node.ELEMENT_NODE) walk(child);
      });
      return;
    }
    body.push(paragraph(element));
  }

  Array.from(container.children).forEach(walk);
  if (!body.length) body.push(new Paragraph(''));

  const headers = {};
  const footers = {};
  for (const type of ['default', 'first', 'even']) {
    const header = await buildWordStory(state.sectionMetadata?.headers?.[type], 'header', Docx);
    const footer = await buildWordStory(state.sectionMetadata?.footers?.[type], 'footer', Docx);
    if (header) headers[type] = header;
    if (footer) footers[type] = footer;
  }
  if (state.headerText !== state.importedHeaderText) {
    delete headers.default;
    const header = await buildWordStory(uiStory(state.headerText, false), 'header', Docx);
    if (header) headers.default = header;
  }
  if (state.footerText !== state.importedFooterText || state.pageNumbers !== state.importedPageNumbers) {
    delete footers.default;
    const footer = await buildWordStory(uiStory(state.footerText, state.pageNumbers), 'footer', Docx);
    if (footer) footers.default = footer;
  }
  const metadata = state.sectionMetadata;
  const geometry = pageGeometry();
  const importedPortrait = metadata ? { width: Math.min(metadata.width, metadata.height), height: Math.max(metadata.width, metadata.height) } : null;
  const pageSize = importedPortrait && state.pageSize === state.importedPageSize && state.orientation === state.importedOrientation ? importedPortrait : geometry.docx;
  const sourceMargins = metadata?.margins || {};
  const keepImportedMargins = Boolean(metadata) && state.margin === state.importedMargin;
  const marginTwips = Math.round(marginMillimeters() * TWIPS_PER_MM);
  const margins = keepImportedMargins
    ? { top: sourceMargins.top ?? 1134, right: sourceMargins.right ?? 1134, bottom: sourceMargins.bottom ?? 1134, left: sourceMargins.left ?? 1134, header: sourceMargins.header ?? 720, footer: sourceMargins.footer ?? 720 }
    : { top: marginTwips, right: marginTwips, bottom: marginTwips, left: marginTwips, header: 720, footer: 720 };
  const docxDocument = new Document({
    creator: '简作 Office',
    title: state.name,
    numbering: { config: [{ reference: 'ordered-list', levels: [{ level: 0, format: 'decimal', text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
    styles: {
      default: { document: { run: { font: 'Microsoft YaHei', size: 21, color: '26332D' }, paragraph: { spacing: { after: 160, line: 340 } } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 36, bold: true, color: '173C34', font: 'Microsoft YaHei' }, paragraph: { spacing: { before: 320, after: 200 } } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 28, bold: true, color: '173C34' }, paragraph: { spacing: { before: 280, after: 160 } } },
        { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 24, bold: true, color: '2D7560' } }
      ]
    },
    sections: [{ properties: { page: { size: { ...pageSize, orientation: state.orientation === 'landscape' ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT }, margin: margins }, titlePage: metadata?.titlePage || false }, headers, footers, children: body }]
  });
  return Packer.toBlob(docxDocument);
}

async function saveDocument() {
  const context = binding;
  if (!isCurrent(context)) return null;
  if (state.loading || state.loadError) throw new Error(state.loadError || '文档仍在读取中');
  state.name = context.shell.querySelector('.document-title').value.trim() || '未命名文档';
  const snapshot = captureWriterSession();
  const blob = await createDocxBlob(snapshot);
  if (!isCurrent(context)) return null;
  const filePath = await saveBlob(blob, `${snapshot.name}.docx`, [{ name: 'Word 文档', extensions: ['docx'] }]);
  if (!filePath) return null;
  if (!isCurrent(context)) return filePath;
  state.path = window.jianzuo ? filePath : '';
  state.dirty = state.revision !== snapshot.revision || context.shell.querySelector('[data-writer-editor]').innerHTML !== snapshot.html;
  Object.assign(context.doc, { path: state.path, name: state.name, fileName: `${snapshot.name}.docx` });
  window.jianzuoApp.rememberDocument(context.doc?.id, blob, `${snapshot.name}.docx`);
  context.shell.querySelector('[data-save-status]').textContent = state.dirty ? '有未保存的更改' : '已保存到本地';
  addRecent({ id: context.doc?.id, name: snapshot.name, type: 'writer', path: state.path, size: `${Math.round(blob.size / 1024)} KB` });
  window.jianzuoApp?.documentSaved?.();
  if (state.dirty) window.jianzuoApp?.documentChanged?.();
  toast('文档已保存');
  return filePath;
}

async function exportDocument(kind) {
  const context = binding;
  if (!isCurrent(context) || state.loading || state.loadError) return null;
  const snapshot = captureWriterSession();
  const editor = context.shell.querySelector('[data-writer-editor]').cloneNode(true);
  if (kind === 'pdf') {
    try {
      const DOMPurify = (await import('dompurify')).default;
      const clean = DOMPurify.sanitize(snapshot.html, { USE_PROFILES: { html: true } });
      const filePath = await exportPdfFile({
        html: printableHtml({ ...snapshot, html: clean }),
        suggestedName: snapshot.name || '未命名文档',
        options: pdfOptions(snapshot)
      });
      if (filePath && isCurrent(context)) toast('已导出 PDF');
      return filePath || null;
    } catch (error) {
      if (isCurrent(context)) toast(`导出失败：${error.message}`, 'error');
      return null;
    }
  }
  try {
    let blob;
    let extension;
    if (kind === 'docx') {
      blob = await createDocxBlob(snapshot);
      extension = 'docx';
    } else if (kind === 'md') {
      const TurndownService = (await import('turndown')).default;
      const turndown = new TurndownService({ headingStyle: 'atx', bulletListMarker: '-', codeBlockStyle: 'fenced' });
      blob = new Blob([turndown.turndown(editor.innerHTML)], { type: 'text/markdown;charset=utf-8' });
      extension = 'md';
    } else if (kind === 'html') {
      blob = new Blob([`<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>${state.name}</title><style>body{max-width:760px;margin:40px auto;font-family:"Microsoft YaHei",sans-serif;line-height:1.8;color:#26332d}table{width:100%;border-collapse:collapse}td,th{border:1px solid #ccd3ce;padding:8px}</style>${editor.innerHTML}</html>`], { type: 'text/html;charset=utf-8' });
      extension = 'html';
    } else {
      blob = new Blob([editor.innerText], { type: 'text/plain;charset=utf-8' });
      extension = 'txt';
    }
    if (!isCurrent(context)) return null;
    const filePath = await saveBlob(blob, `${snapshot.name}.${extension}`, [{ name: kind === 'docx' ? 'Word 文档' : kind === 'html' ? '网页' : '纯文本', extensions: [extension] }]);
    if (filePath && isCurrent(context)) toast(`已导出 ${extension.toUpperCase()}`);
    return filePath || null;
  } catch (error) {
    if (isCurrent(context)) toast(`导出失败：${error.message}`, 'error');
  }
}

function insertImage() {
  const context = binding;
  const editor = document.querySelector('[data-writer-editor]');
  const selection = window.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0).cloneRange() : null;
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = 'image/png,image/jpeg,image/webp,image/gif';
  input.onchange = () => {
    const file = input.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (!isCurrent(context) || !editor.isConnected) return;
      editor.focus();
      if (range) {
        selection.removeAllRanges();
        selection.addRange(range);
      }
      document.execCommand('insertHTML', false, `<img src="${reader.result}" alt="${escapeHtml(file.name)}" style="max-width:100%;height:auto"/>`);
      markDirty();
      toast('图片已插入');
    };
    reader.readAsDataURL(file);
  };
  input.click();
}

function openFindReplace() {
  const editor = document.querySelector('[data-writer-editor]');
  const overlay = document.createElement('div');
  overlay.className = 'find-replace-modal';
  overlay.innerHTML = `<form><header><strong>查找与替换</strong><button type="button" data-close-find title="关闭">${icon('close', 18)}</button></header><label>查找内容<input name="find" required autocomplete="off" placeholder="输入要查找的文字"/></label><label>替换为<input name="replace" autocomplete="off" placeholder="输入替换后的文字"/></label><label class="find-case"><input type="checkbox" name="caseSensitive"/>区分大小写</label><footer><span data-find-result></span><button type="button" class="button button-ghost" data-close-find>取消</button><button type="submit" class="button button-primary">全部替换</button></footer></form>`;
  document.body.append(overlay);
  const close = () => overlay.remove();
  overlay.querySelectorAll('[data-close-find]').forEach((button) => button.addEventListener('click', close));
  overlay.addEventListener('click', (event) => { if (event.target === overlay) close(); });
  overlay.querySelector('form').addEventListener('submit', (event) => {
    event.preventDefault();
    const find = new FormData(event.currentTarget).get('find');
    const replace = new FormData(event.currentTarget).get('replace');
    const caseSensitive = new FormData(event.currentTarget).has('caseSensitive');
    if (!find) return;
    const expression = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), caseSensitive ? 'g' : 'gi');
    const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);
    let count = 0;
    nodes.forEach((node) => {
      const matches = node.textContent.match(expression);
      if (!matches) return;
      count += matches.length;
      node.textContent = node.textContent.replace(expression, replace);
    });
    overlay.querySelector('[data-find-result]').textContent = `已替换 ${count} 处`;
    if (count) {
      markDirty();
      updateCounts();
    }
  });
  overlay.querySelector('input[name="find"]').focus();
}

export function bindWriter() {
  const context = { state, doc: window.jianzuoApp.activeDoc, shell: document.querySelector('.writer-shell') };
  binding = context;
  const editor = document.querySelector('[data-writer-editor]');
  const title = document.querySelector('.document-title');
  let countTimer;

  title.addEventListener('input', () => {
    state.name = title.value;
    markDirty();
  });
  editor.addEventListener('input', () => {
    markDirty();
    clearTimeout(countTimer);
    countTimer = setTimeout(updateCounts, 120);
  });
  editor.addEventListener('paste', (event) => {
    event.preventDefault();
    const text = event.clipboardData.getData('text/plain');
    document.execCommand('insertText', false, text);
  });

  document.querySelectorAll('[data-command]').forEach((button) => {
    button.addEventListener('mousedown', (event) => event.preventDefault());
    button.addEventListener('click', () => {
      editor.focus();
      if (['undo', 'redo'].includes(button.dataset.command)) {
        changeHistory(button.dataset.command === 'redo');
        return;
      }
      document.execCommand(button.dataset.command, false, null);
      markDirty();
    });
  });
  document.querySelector('[data-format-block]').addEventListener('change', (event) => {
    editor.focus();
    document.execCommand('formatBlock', false, event.target.value);
    markDirty();
  });
  document.querySelector('[data-font-family]').addEventListener('change', (event) => {
    editor.focus();
    document.execCommand('fontName', false, event.target.value);
    markDirty();
  });
  document.querySelector('[data-font-size]').addEventListener('change', (event) => {
    editor.focus();
    document.execCommand('fontSize', false, Math.max(1, Math.min(7, Number(event.target.value) / 12)));
    markDirty();
  });
  document.querySelector('[data-text-color]').addEventListener('input', (event) => {
    editor.focus();
    document.execCommand('foreColor', false, event.target.value);
    markDirty();
  });
  document.querySelector('[data-highlight-color]').addEventListener('input', (event) => {
    editor.focus();
    document.execCommand('backColor', false, event.target.value);
    markDirty();
  });
  document.querySelectorAll('[data-ribbon-tab]').forEach((button) => {
    button.addEventListener('click', () => {
      document.querySelectorAll('[data-ribbon-tab]').forEach((item) => item.classList.toggle('is-active', item === button));
      document.querySelectorAll('[data-ribbon]').forEach((ribbon) => ribbon.classList.toggle('ribbon-hidden', ribbon.dataset.ribbon !== button.dataset.ribbonTab));
    });
  });
  document.querySelectorAll('[data-zoom]').forEach((button) => button.addEventListener('click', () => applyZoom(Number(button.dataset.zoom) || state.zoom + (button.textContent === '＋' ? 10 : -10))));
  document.querySelectorAll('[data-action]').forEach((button) => button.addEventListener('click', async () => {
    if (button.dataset.action === 'save') await saveDocument().catch((error) => {
      if (isCurrent(context)) toast(`保存失败：${error.message}`, 'error');
    });
    if (button.dataset.action === 'print') window.print();
    if (button.dataset.action === 'focus') document.body.classList.toggle('focus-mode');
  }));
  document.querySelector('[data-editor-home]').addEventListener('click', () => window.jianzuoApp.navigate('home'));
  document.querySelector('[data-export-toggle]').addEventListener('click', () => {
    const menu = document.querySelector('.export-menu');
    menu.hidden = !menu.hidden;
  });
  document.querySelectorAll('[data-export]').forEach((button) => button.addEventListener('click', async () => {
    document.querySelector('.export-menu').hidden = true;
    await exportDocument(button.dataset.export);
  }));
  const closeExportMenu = (event) => {
    const menu = document.querySelector('.export-menu');
    if (menu && !event.target.closest('.export-wrap')) menu.hidden = true;
  };
  document.addEventListener('click', closeExportMenu);
  document.querySelectorAll('[data-insert]').forEach((button) => button.addEventListener('click', () => {
    editor.focus();
    if (button.dataset.insert === 'image') { insertImage(); return; }
    if (button.dataset.insert === 'table') document.execCommand('insertHTML', false, '<table><tbody><tr><th>列 1</th><th>列 2</th></tr><tr><td>内容</td><td>内容</td></tr></tbody></table><p><br></p>');
    if (button.dataset.insert === 'pagebreak') document.execCommand('insertHTML', false, '<p style="page-break-before:always"><br></p>');
    if (button.dataset.insert === 'hr') document.execCommand('insertHorizontalRule');
    if (button.dataset.insert === 'date') document.execCommand('insertText', false, new Intl.DateTimeFormat('zh-CN', { year: 'numeric', month: 'long', day: 'numeric' }).format(new Date()));
    if (button.dataset.insert === 'link') {
      const url = prompt('请输入链接地址', 'https://');
      if (url && /^https?:\/\//i.test(url)) document.execCommand('createLink', false, url);
    }
    markDirty();
  }));
  document.querySelectorAll('[data-page-size]').forEach((button) => button.addEventListener('click', () => {
    state.pageSize = button.dataset.pageSize;
    applyPageLayout();
    markDirty();
  }));
  document.querySelectorAll('[data-page-orientation]').forEach((button) => button.addEventListener('click', () => {
    state.orientation = button.dataset.pageOrientation === 'landscape' ? 'landscape' : 'portrait';
    applyPageLayout();
    markDirty();
  }));
  document.querySelector('[data-page-margin]')?.addEventListener('change', (event) => {
    state.margin = PAGE_MARGINS[event.target.value] ? event.target.value : 'normal';
    applyPageLayout();
    markDirty();
  });
  document.querySelector('[data-page-header]')?.addEventListener('input', (event) => {
    state.headerText = event.target.value.slice(0, 200);
    applyPageLayout();
    markDirty();
  });
  document.querySelector('[data-page-footer]')?.addEventListener('input', (event) => {
    state.footerText = event.target.value.slice(0, 200);
    applyPageLayout();
    markDirty();
  });
  document.querySelector('[data-page-numbers]')?.addEventListener('change', (event) => {
    state.pageNumbers = event.target.checked;
    applyPageLayout();
    markDirty();
  });
  document.querySelector('[data-line-height]')?.addEventListener('change', (event) => {
    if (setParagraphProperty('line-height', event.target.value)) event.target.selectedIndex = 0;
  });
  document.querySelector('[data-paragraph-spacing]')?.addEventListener('change', (event) => {
    if (setParagraphProperty('margin-bottom', SPACING_VALUES[event.target.value] || '')) event.target.selectedIndex = 0;
  });
  document.querySelectorAll('[data-paragraph-action]').forEach((button) => button.addEventListener('click', () => {
    if (button.dataset.paragraphAction === 'indent') toggleFirstLineIndent();
    else clearParagraphFormatting();
  }));
  document.querySelector('[data-writer-action="find"]')?.addEventListener('click', openFindReplace);
  const onFindShortcut = (event) => {
    if ((event.ctrlKey || event.metaKey) && ['z', 'y'].includes(event.key.toLowerCase()) && editor.contains(event.target)) {
      event.preventDefault();
      changeHistory(event.key.toLowerCase() === 'y' || event.shiftKey);
      return;
    }
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'f') {
      event.preventDefault();
      openFindReplace();
    }
  };
  document.addEventListener('keydown', onFindShortcut);

  window.jianzuoApp.registerWorkspace('writer', {
    ready: () => !context.state.loading,
    get loadError() { return context.state.loadError; },
    save: () => isCurrent(context) ? saveDocument() : null,
    templatePayload: () => JSON.stringify({
      html: editor.innerHTML,
      pageSize: state.pageSize,
      orientation: state.orientation,
      margin: state.margin,
      headerText: state.headerText,
      footerText: state.footerText,
      pageNumbers: state.pageNumbers
    }),
    snapshot: () => ({ type: 'writer', name: state.name, html: editor.innerHTML, text: editor.innerText }),
    apply: (args) => {
      if (args.title) {
        title.value = args.title;
        state.name = args.title;
      }
      if (Object.hasOwn(args, 'html')) {
        if (args.append) editor.insertAdjacentHTML('beforeend', sanitizeHtml(args.html));
        else editor.innerHTML = sanitizeHtml(args.html);
      } else if (Object.hasOwn(args, 'text')) {
        const block = document.createElement('p');
        block.style.whiteSpace = 'pre-wrap';
        block.textContent = args.text;
        if (args.append) editor.append(block);
        else editor.replaceChildren(block);
      }
      editor.dispatchEvent(new Event('input', { bubbles: true }));
      updateCounts();
      return { type: 'writer', name: state.name, text: editor.innerText };
    }
  });

  updateCounts();
  applyZoom(state.zoom);
  applyPageLayout();
  if (state.loading) loadImportedDocument(context);
  let reminder;
  if (getSettings().autoSave) {
    reminder = setInterval(() => {
      if (state.dirty) document.querySelector('[data-save-status]').textContent = '有未保存的更改 · Ctrl S';
    }, 8000);
  }
  return () => {
    if (!context.state.loading && !context.state.loadError) context.state.html = editor.innerHTML;
    if (binding === context) binding = null;
    clearTimeout(countTimer);
    clearInterval(reminder);
    document.querySelector('style[data-writer-page]')?.remove();
    document.removeEventListener('keydown', onFindShortcut);
    document.removeEventListener('click', closeExportMenu);
    document.querySelector('.find-replace-modal')?.remove();
  };
}
