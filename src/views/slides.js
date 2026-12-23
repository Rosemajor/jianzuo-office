import { loadJSZip } from '../lib/jszip.js';
import { icon } from '../icons.js';
import { addRecent } from '../store.js';
import { exportPdfFile, saveBlob, toast } from '../file-utils.js';

const JSZip = await loadJSZip();

const themes = {
  pine: { name: '松石', background: '173C34', surface: 'F5F2E9', accent: 'D87957', ink: '173C34', muted: '718078' },
  paper: { name: '纸白', background: 'F5F2E9', surface: 'FFFDF8', accent: 'C56B48', ink: '26332D', muted: '7A817B' },
  night: { name: '夜航', background: '1D2733', surface: '263442', accent: 'E3B85B', ink: 'F5F2E9', muted: 'A9B4BD' },
  clay: { name: '陶土', background: 'A9543D', surface: 'F6EDE3', accent: '294D43', ink: '5E3026', muted: '9B7467' }
};

let state;
let presentationCleanup;
let binding;

function isCurrent(context) {
  return Boolean(context && binding === context && state === context.state && window.jianzuoApp.activeDoc === context.doc && context.shell.isConnected);
}

export function captureSlidesSession() {
  return state ? structuredClone(state) : null;
}

export function restoreSlidesSession(session) {
  presentationCleanup?.();
  binding = null;
  state = session ? structuredClone(session) : null;
}

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

function slide(id, layout = 'content', data = {}) {
  return { id, layout, kicker: '', title: '', subtitle: '', bullets: [], notes: '', ...data };
}

function markSlideField(item, field) {
  item.editedFields = [...new Set([...(item.editedFields || []), field])];
  if (field === 'kicker' || (field === 'notes' && !item.source?.notesSlide)) item.source = null;
}

function normalizePartPath(part, target) {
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

function relationshipsPart(part) {
  const segments = part.split('/');
  const name = segments.pop();
  return `${segments.join('/')}/_rels/${name}.rels`;
}

async function readRelationships(zip, part, parser) {
  const file = zip.file(relationshipsPart(part));
  if (!file) return new Map();
  const xml = parser.parseFromString(await file.async('string'), 'application/xml');
  return new Map(Array.from(xml.getElementsByTagNameNS('*', 'Relationship'), (item) => [item.getAttribute('Id'), { type: item.getAttribute('Type') || '', target: item.getAttribute('Target') || '', external: item.getAttribute('TargetMode') === 'External' }]));
}

function shapeParagraphs(shape) {
  return Array.from(shape.getElementsByTagNameNS('*', 'p'), (paragraph) => Array.from(paragraph.getElementsByTagNameNS('*', 't'), (node) => node.textContent).join('')).filter(Boolean);
}

function replaceShapeParagraphs(shape, lines) {
  const paragraphs = Array.from(shape.getElementsByTagNameNS('*', 'p'));
  const template = paragraphs[0];
  if (!template) return;
  const parent = template.parentNode;
  const textTemplates = paragraphs.filter((paragraph) => paragraph.getElementsByTagNameNS('*', 't').length && paragraph.textContent.trim());
  const templates = textTemplates.length ? textTemplates : paragraphs;
  paragraphs.forEach((paragraph) => paragraph.remove());
  // DrawingML requires at least one paragraph, even for an empty text body.
  for (const [index, line] of (lines.length ? lines : ['']).entries()) {
    const paragraph = templates[Math.min(index, templates.length - 1)].cloneNode(true);
    let textNodes = Array.from(paragraph.getElementsByTagNameNS('*', 't'));
    if (!textNodes.length) {
      const namespace = 'http://schemas.openxmlformats.org/drawingml/2006/main';
      const run = paragraph.ownerDocument.createElementNS(namespace, 'a:r');
      const text = paragraph.ownerDocument.createElementNS(namespace, 'a:t');
      run.append(text);
      paragraph.insertBefore(run, paragraph.getElementsByTagNameNS('*', 'endParaRPr')[0] || null);
      textNodes = [text];
    }
    // Keep each existing paragraph's run/paragraph properties; reuse the last style for added lines.
    let remaining = String(line);
    textNodes.forEach((node, runIndex) => {
      const length = runIndex === textNodes.length - 1 ? remaining.length : node.textContent.length;
      node.textContent = remaining.slice(0, length);
      remaining = remaining.slice(length);
    });
    parent.append(paragraph);
  }
}

function defaultSlides(template) {
  if (template === 'pitch') {
    return [
      slide('s1', 'title', { kicker: 'JIANZUO / BRAND PROPOSAL', title: '让工作，\n回到内容本身。', subtitle: '简作 Office · 品牌提案' }),
      slide('s2', 'content', { kicker: '01 / 洞察', title: '工具应该安静，\n而不是打断。', bullets: ['通知与广告正在切碎注意力', '用户需要的不是更多功能，而是更少阻碍', '本地文件与离线能力重新变得重要'] }),
      slide('s3', 'content', { kicker: '02 / 定位', title: '一个没有噪音的办公空间', bullets: ['文字、表格、演示、PDF 统一入口', '原创视觉与清晰的操作层级', '文件留在本机，不需要账号'] }),
      slide('s4', 'content', { kicker: '03 / 体验', title: '从打开文件，到完成表达', bullets: ['熟悉的办公动作', '干净、可预期的界面', '为键盘与鼠标同时优化'] }),
      slide('s5', 'title', { kicker: 'NEXT STEP', title: '把注意力，\n留给真正重要的事。', subtitle: '简作 Office · 2026' })
    ];
  }
  return [slide('s1', 'title', { title: '演示文稿标题', subtitle: '副标题 / 2026' })];
}

function slideChartSvg(chart) {
  const width = 420;
  const height = 250;
  const max = Math.max(1, ...chart.values.map(Math.abs));
  const step = 340 / Math.max(1, chart.labels.length);
  const bars = chart.values.map((value, index) => {
    const barHeight = Math.abs(value) / max * 170;
    const x = 55 + index * step;
    return `<rect x="${x}" y="${200 - barHeight}" width="${step * 0.55}" height="${barHeight}" rx="4" fill="#d87957"/><text x="${x + step * 0.275}" y="225" text-anchor="middle" font-size="12" fill="#718078">${escapeHtml(chart.labels[index])}</text><text x="${x + step * 0.275}" y="${190 - barHeight}" text-anchor="middle" font-size="12" fill="#173c34">${value}</text>`;
  }).join('');
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img" aria-label="${escapeHtml(chart.title)}"><text x="20" y="25" font-size="16" font-weight="700" fill="#173c34">${escapeHtml(chart.title)}</text><line x1="40" y1="200" x2="400" y2="200" stroke="#cbd0c7"/>${bars}</svg>`;
}

function slideMarkup(item, index, editable = false) {
  const theme = themes[state.theme];
  const editableAttr = editable ? 'contenteditable="true" spellcheck="false"' : '';
  const title = escapeHtml(item.title).replace(/\n/g, '<br>');
  const subtitle = escapeHtml(item.subtitle).replace(/\n/g, '<br>');
  const bullets = item.bullets.map((bullet) => `<p>${escapeHtml(bullet)}</p>`).join('');
  const media = item.image ? `<img class="slide-media-image" src="${item.image}" alt="幻灯片图片"/>` : item.chart ? `<div class="slide-media-chart">${slideChartSvg(item.chart)}</div>` : '';
  return `<div class="slide-canvas slide-layout-${item.layout} ${item.image || item.chart ? 'slide-has-media' : ''}" data-slide-index="${index}" style="--slide-bg:${theme.background};--slide-surface:${theme.surface};--slide-accent:${theme.accent};--slide-ink:${theme.ink};--slide-muted:${theme.muted}">
    <span class="slide-number">${String(index + 1).padStart(2, '0')}</span>
    ${item.layout === 'title' ? `
      <div class="slide-title-block"><span class="slide-kicker" ${editableAttr} data-field="kicker">${escapeHtml(item.kicker)}</span><h1 ${editableAttr} data-field="title">${title}</h1><p ${editableAttr} data-field="subtitle">${subtitle}</p></div><span class="slide-title-mark">简</span>` : `
      <div class="slide-content-block"><span class="slide-kicker" ${editableAttr} data-field="kicker">${escapeHtml(item.kicker)}</span><h1 ${editableAttr} data-field="title">${title}</h1><div class="slide-bullets" ${editableAttr} data-field="bullets">${bullets}</div></div><span class="slide-footer-mark">JIANZUO OFFICE</span>`}
    ${media}
  </div>`;
}

function thumbMarkup(item, index) {
  return `<button class="slide-thumb ${index === state.activeSlide ? 'is-active' : ''}" data-slide-thumb="${index}"><span class="thumb-number">${index + 1}</span><span class="thumb-canvas thumb-${item.layout}" style="--slide-bg:${themes[state.theme].background};--slide-surface:${themes[state.theme].surface};--slide-accent:${themes[state.theme].accent};--slide-ink:${themes[state.theme].ink}"><strong>${escapeHtml(item.title.replace(/\n/g, ' ').slice(0, 22) || '空白页')}</strong>${item.layout === 'content' ? `<i></i><i></i><i></i>` : `<small>${escapeHtml(item.subtitle)}</small>`}</span></button>`;
}

export function renderSlides(doc, { preserve = false } = {}) {
  if (!preserve || !state) {
    binding = null;
    const seedSlides = Array.isArray(doc?.seedTemplate?.slides) && doc.seedTemplate.slides.length
      ? doc.seedTemplate.slides.map((item, index) => slide(String(item?.id || `s${index + 1}`), ['title', 'content', 'section'].includes(item?.layout) ? item.layout : 'content', {
        kicker: String(item?.kicker || ''), title: String(item?.title || ''), subtitle: String(item?.subtitle || ''),
        bullets: Array.isArray(item?.bullets) ? item.bullets.map(String).slice(0, 40) : [], notes: String(item?.notes || ''),
        image: typeof item?.image === 'string' && item.image.startsWith('data:image/') ? item.image : ''
      }))
      : null;
    const theme = seedSlides && themes[doc.seedTemplate.theme] ? doc.seedTemplate.theme : doc?.template === 'pitch' ? 'pine' : 'paper';
    state = {
      originalBuffer: doc?.arrayBuffer?.slice(0) || null,
      revision: 0,
      loadError: null,
      name: doc?.name || (seedSlides ? '演示模板' : doc?.template === 'pitch' ? '品牌提案' : '未命名演示'),
      slides: seedSlides || defaultSlides(doc?.template),
      activeSlide: 0,
      theme,
      importedTheme: theme,
      dirty: false,
      path: doc?.path || '',
      loading: Boolean(doc?.arrayBuffer)
    };
  }
  const current = state.slides[state.activeSlide];
  return `
    <section class="editor-shell slides-shell">
      <header class="editor-topbar"><button class="icon-button" data-editor-home title="返回工作台">${icon('chevronLeft', 20)}</button><span class="editor-file-icon slides-color">${icon('slides', 19)}</span><div class="document-title-wrap"><input class="document-title" value="${escapeHtml(state.name)}" aria-label="演示名称"/><span class="save-status" data-save-status>${state.loading ? '正在读取演示…' : `${state.slides.length} 页幻灯片`}</span></div><div class="editor-top-actions"><button class="button button-compact" data-present>${icon('play', 16)}放映</button><div class="export-wrap"><button class="button button-compact" data-slide-export-toggle>${icon('download', 16)}导出${icon('chevronDown', 13)}</button><div class="export-menu" hidden><button data-slide-export="pptx">PowerPoint 演示 (.pptx)</button><button data-slide-export="pdf">PDF 文档 (.pdf)</button><button data-slide-export="html">网页演示 (.html)</button><button data-slide-export="txt">文字大纲 (.txt)</button></div></div><button class="button button-primary button-compact" data-action="save">${icon('save', 16)}保存</button></div></header>
      <div class="ribbon-tabs"><button class="is-active">开始</button><button data-slide-panel="design">设计</button><button data-slide-panel="transition">切换</button><span class="ribbon-collaboration">${icon('slides', 14)} 16:9 宽屏</span></div>
      <div class="ribbon"><div class="ribbon-group"><button data-slide-action="add">${icon('plus', 17)}新建</button><button data-slide-action="duplicate">${icon('copy', 17)}复制</button><button data-slide-action="delete">${icon('trash', 17)}删除</button></div><div class="ribbon-group"><button data-slide-action="image">${icon('image', 17)}图片</button><button data-slide-action="chart">${icon('layout', 17)}图表</button></div><div class="ribbon-group"><button data-slide-action="prev">${icon('chevronLeft', 17)}</button><button data-slide-action="next">${icon('chevronRight', 17)}</button></div><div class="ribbon-group wide"><button data-layout="title">标题页</button><button data-layout="content">内容页</button><button data-layout="section">章节页</button></div><div class="ribbon-group"><button data-present>${icon('play', 17)}从头放映</button></div></div>
      <div class="ribbon ribbon-hidden slide-design-panel"><span class="ribbon-label">主题</span>${Object.entries(themes).map(([key, theme]) => `<button class="theme-swatch ${state.theme === key ? 'is-selected' : ''}" data-theme="${key}" title="${theme.name}"><i style="background:#${theme.background}"></i><i style="background:#${theme.accent}"></i><span>${theme.name}</span></button>`).join('')}</div>
      <div class="ribbon ribbon-hidden slide-transition-panel"><div class="ribbon-group wide"><button data-transition="fade" class="is-selected">淡入</button><button data-transition="slide">滑动</button><button data-transition="none">无</button></div><p class="ribbon-hint">放映时使用方向键翻页，Esc 退出。</p></div>
      <div class="slides-workspace">
        <aside class="slide-list">${state.slides.map(thumbMarkup).join('')}</aside>
        <div class="slide-stage">${state.loading ? '<div class="loading-note">正在解析 PPTX 演示…</div>' : slideMarkup(current, state.activeSlide, true)}</div>
        <aside class="slide-properties"><span class="properties-label">页面</span><strong>第 ${state.activeSlide + 1} 页</strong><div class="property-group"><label>演讲者备注</label><textarea data-slide-notes placeholder="记录讲解提示，不会显示在幻灯片上。">${escapeHtml(current.notes)}</textarea></div><div class="property-group"><label>快速操作</label><button data-slide-action="duplicate">${icon('copy', 15)}复制当前页</button><button data-slide-action="delete" class="danger">${icon('trash', 15)}删除当前页</button></div><div class="slide-tip">${icon('spark', 16)}<span>直接点击画布中的文字即可编辑。</span></div></aside>
      </div>
      <footer class="editor-statusbar"><span>第 ${state.activeSlide + 1} 页 / 共 ${state.slides.length} 页</span><span class="status-spacer"></span><span>${icon('shield', 13)} 本地编辑</span><button data-present>${icon('fullscreen', 14)}放映</button></footer>
    </section>`;
}

function markDirty() {
  state.dirty = true;
  state.revision = (state.revision || 0) + 1;
  const status = document.querySelector('[data-save-status]');
  if (status) status.textContent = '有未保存的更改';
  window.jianzuoApp?.documentChanged?.();
}

function selectSlide(index) {
  state.activeSlide = Math.max(0, Math.min(state.slides.length - 1, index));
  window.jianzuoApp.render();
}

function addSlide() {
  state.slides.splice(state.activeSlide + 1, 0, slide(crypto.randomUUID(), 'content', { kicker: 'NEW PAGE', title: '新的内容页', bullets: ['在这里写下第一个要点'] }));
  state.activeSlide += 1;
  markDirty();
  window.jianzuoApp.render();
}

function duplicateSlide() {
  const source = state.slides[state.activeSlide];
  const copy = { ...source, id: crypto.randomUUID(), title: source.title, bullets: [...source.bullets], source: null, sourceLayout: '', editedFields: [], notesEdited: false };
  state.slides.splice(state.activeSlide + 1, 0, copy);
  state.activeSlide += 1;
  markDirty();
  window.jianzuoApp.render();
}

function deleteSlide() {
  if (state.slides.length <= 1) {
    toast('至少保留一页幻灯片');
    return;
  }
  state.slides.splice(state.activeSlide, 1);
  state.activeSlide = Math.min(state.activeSlide, state.slides.length - 1);
  markDirty();
  window.jianzuoApp.render();
}

async function loadImportedSlides(context) {
  const { doc } = context;
  const original = context.state.originalBuffer || doc?.arrayBuffer;
  if (!original) return;
  try {
    const zip = await JSZip.loadAsync(original);
    const parser = new DOMParser();
    const presentationXml = await zip.file('ppt/presentation.xml').async('string');
    const presentation = parser.parseFromString(presentationXml, 'application/xml');
    const presentationRelationships = await readRelationships(zip, 'ppt/presentation.xml', parser);
    const slideFiles = Array.from(presentation.getElementsByTagNameNS('*', 'sldId'), (item) => {
      const relationship = presentationRelationships.get(item.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || item.getAttribute('r:id'));
      return relationship ? normalizePartPath('ppt/presentation.xml', relationship.target) : '';
    }).filter((name) => /^ppt\/slides\/[^/]+\.xml$/.test(name));
    if (!slideFiles.length) throw new Error('未找到幻灯片页面');
    const imported = [];
    for (const file of slideFiles.slice(0, 100)) {
      const xml = await zip.file(file).async('string');
      const documentXml = parser.parseFromString(xml, 'application/xml');
      const relationships = await readRelationships(zip, file, parser);
      const shapes = Array.from(documentXml.getElementsByTagNameNS('*', 'sp'));
      let title = '';
      let subtitle = '';
      let titleShape = null;
      let subtitleShape = null;
      let image = '';
      let notes = '';
      const bullets = [];
      const bodyShapes = [];
      shapes.forEach((shape, index) => {
        const paragraphs = shapeParagraphs(shape);
        if (!paragraphs.length) {
          if (titleShape !== null && shape.getElementsByTagNameNS('*', 'txBody').length) bodyShapes.push({ index, paragraphs: 1 });
          return;
        }
        const placeholder = shape.getElementsByTagNameNS('*', 'ph')[0];
        const type = placeholder?.getAttribute('type') || '';
        if (type === 'title' || type === 'ctrTitle') {
          title = paragraphs.join('\n');
          titleShape = index;
        } else if (titleShape === null && !title) {
          title = paragraphs.join('\n');
          titleShape = index;
        } else if (type === 'subTitle' || type === 'subTitle2') {
          subtitle = paragraphs.join('\n');
          subtitleShape = index;
        } else {
          bullets.push(...paragraphs);
          bodyShapes.push({ index, paragraphs: paragraphs.length });
        }
      });
      for (const blip of Array.from(documentXml.getElementsByTagNameNS('*', 'blip'))) {
        const embed = blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') || blip.getAttribute('r:embed');
        const relationship = relationships.get(embed);
        if (!relationship || relationship.external) continue;
        const mediaPath = normalizePartPath(file, relationship.target);
        const mediaFile = zip.file(mediaPath);
        if (!mediaFile) continue;
        const mime = mediaPath.toLowerCase().endsWith('.svg') ? 'image/svg+xml' : mediaPath.toLowerCase().endsWith('.png') ? 'image/png' : mediaPath.toLowerCase().endsWith('.gif') ? 'image/gif' : mediaPath.toLowerCase().endsWith('.webp') ? 'image/webp' : 'image/jpeg';
        image = `data:${mime};base64,${await mediaFile.async('base64')}`;
        break;
      }
      const layoutRelationship = Array.from(relationships.values()).find((item) => item.type.endsWith('/slideLayout'));
      const notesRelationship = Array.from(relationships.values()).find((item) => item.type.endsWith('/notesSlide'));
      let layoutName = '';
      let layoutType = '';
      if (layoutRelationship) {
        const layoutPath = normalizePartPath(file, layoutRelationship.target);
        const layoutFile = zip.file(layoutPath);
        if (layoutFile) {
          const layoutXml = parser.parseFromString(await layoutFile.async('string'), 'application/xml');
          const layout = layoutXml.getElementsByTagNameNS('*', 'sldLayout')[0];
          layoutName = layout?.getElementsByTagNameNS('*', 'cSld')[0]?.getAttribute('name') || '';
          layoutType = layout?.getAttribute('type') || '';
        }
      }
      if (notesRelationship) {
        const notesPath = normalizePartPath(file, notesRelationship.target);
        const notesFile = zip.file(notesPath);
        if (notesFile) {
          const notesXml = parser.parseFromString(await notesFile.async('string'), 'application/xml');
          const body = Array.from(notesXml.getElementsByTagNameNS('*', 'sp')).find((shape) => shape.getElementsByTagNameNS('*', 'ph')[0]?.getAttribute('type') === 'body');
          notes = body ? shapeParagraphs(body).join('\n') : '';
        }
      }
      const layout = title && bodyShapes.length ? 'content' : 'title';
      imported.push(slide(crypto.randomUUID(), layout, {
        title: title || '未命名页面', subtitle, bullets, notes, image,
        sourceLayout: layout,
        source: { slide: file, layoutPath: layoutRelationship ? normalizePartPath(file, layoutRelationship.target) : '', layoutName, layoutType, titleShape, subtitleShape, bodyShapes, notesSlide: notesRelationship ? normalizePartPath(file, notesRelationship.target) : '' }
      }));
    }
    if (!isCurrent(context)) return;
    state.slides = imported;
    state.activeSlide = 0;
    state.importedTheme = state.theme;
    state.loading = false;
    window.jianzuoApp.render();
    toast(`已打开 ${imported.length} 页幻灯片`);
  } catch (error) {
    if (!isCurrent(context)) return;
    console.error(error);
    state.loadError = error.message || '演示读取失败';
    state.loading = false;
    window.jianzuoApp.render();
    toast(`演示读取失败：${error.message}`, 'error');
  }
}

async function createPreservedPptxBlob(state) {
  const original = state.originalBuffer;
  if (!original || state.theme !== state.importedTheme || !state.slides.length || state.slides.some((item) => !item.source || item.layout !== item.sourceLayout)) return null;
  const zip = await JSZip.loadAsync(original.slice(0));
  const parser = new DOMParser();
  const presentationXml = await zip.file('ppt/presentation.xml').async('string');
  const relationships = await readRelationships(zip, 'ppt/presentation.xml', parser);
  const listMatch = presentationXml.match(/<([\w]+:sldIdLst)\b[^>]*>([\s\S]*?)<\/\1>/);
  if (!listMatch) return null;
  const entries = new Map(Array.from(listMatch[2].matchAll(/<[\w]+:sldId\b[^>]*\/>/g), (match) => {
    const relationshipId = match[0].match(/r:id="([^"]+)"/)?.[1];
    const relationship = relationships.get(relationshipId);
    return [relationship ? normalizePartPath('ppt/presentation.xml', relationship.target) : '', match[0]];
  }));
  if (new Set(state.slides.map((item) => item.source.slide)).size !== state.slides.length || state.slides.some((item) => !entries.has(item.source.slide))) return null;
  for (const item of state.slides) {
    const fields = new Set(item.editedFields || []);
    if (!fields.size && !item.notesEdited) continue;
    const slideFile = zip.file(item.source.slide);
    const slideXml = parser.parseFromString(await slideFile.async('string'), 'application/xml');
    const shapes = Array.from(slideXml.getElementsByTagNameNS('*', 'sp'));
    if (fields.has('title')) {
      if (item.source.titleShape === null) return null;
      replaceShapeParagraphs(shapes[item.source.titleShape], item.title.split('\n'));
    }
    if (fields.has('subtitle')) {
      if (item.source.subtitleShape === null) return null;
      replaceShapeParagraphs(shapes[item.source.subtitleShape], item.subtitle.split('\n'));
    }
    if (fields.has('bullets')) {
      if (!item.source.bodyShapes.length) return null;
      let offset = 0;
      for (const [index, sourceShape] of item.source.bodyShapes.entries()) {
        const end = index === item.source.bodyShapes.length - 1 ? item.bullets.length : offset + sourceShape.paragraphs;
        replaceShapeParagraphs(shapes[sourceShape.index], item.bullets.slice(offset, end));
        offset += sourceShape.paragraphs;
      }
    }
    if (item.notesEdited && item.source.notesSlide) {
      const notesFile = zip.file(item.source.notesSlide);
      const notesXml = parser.parseFromString(await notesFile.async('string'), 'application/xml');
      const body = Array.from(notesXml.getElementsByTagNameNS('*', 'sp')).find((shape) => shape.getElementsByTagNameNS('*', 'ph')[0]?.getAttribute('type') === 'body');
      if (!body) return null;
      replaceShapeParagraphs(body, item.notes.split('\n'));
      zip.file(item.source.notesSlide, new XMLSerializer().serializeToString(notesXml));
    }
    zip.file(item.source.slide, new XMLSerializer().serializeToString(slideXml));
  }
  const orderedEntries = state.slides.map((item) => entries.get(item.source.slide)).join('');
  zip.file('ppt/presentation.xml', presentationXml.replace(listMatch[0], `<${listMatch[1]}>${orderedEntries}</${listMatch[1]}>`));
  return new Blob([await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
}

async function createPptxBlob(state = captureSlidesSession()) {
  const preserved = await createPreservedPptxBlob(state);
  if (preserved) return preserved;
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = '简作 Office';
  pptx.subject = state.name;
  pptx.title = state.name;
  pptx.company = '简作 Office';
  pptx.lang = 'zh-CN';
  pptx.theme = { headFontFace: 'Microsoft YaHei', bodyFontFace: 'Microsoft YaHei', lang: 'zh-CN' };
  const theme = themes[state.theme];

  state.slides.forEach((item, index) => {
    const page = pptx.addSlide();
    page.background = { color: item.layout === 'content' ? theme.surface : theme.background };
    if (item.layout === 'content') {
      page.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 0.18, h: 7.5, fill: { color: theme.accent }, line: { color: theme.accent } });
      page.addText(item.kicker, { x: 0.8, y: 0.55, w: 11.5, h: 0.35, fontFace: 'Microsoft YaHei', fontSize: 11, color: theme.accent, charSpacing: 2.5, bold: true });
      page.addText(item.title, { x: 0.8, y: 1.05, w: 11.5, h: 1.5, fontFace: 'Microsoft YaHei', fontSize: 32, color: theme.ink, bold: true, breakLine: false, fit: 'shrink', valign: 'mid' });
      const bulletRuns = item.bullets.filter(Boolean).map((text) => ({ text, options: { bullet: { type: 'bullet' }, breakLine: true, fontSize: 18, color: theme.ink, paraSpaceAfter: 14 } }));
      if (bulletRuns.length) page.addText(bulletRuns, { x: 1.05, y: 2.95, w: 10.9, h: 3.3, fontFace: 'Microsoft YaHei', valign: 'top', margin: 0, breakLine: false });
      page.addText('JIANZUO OFFICE', { x: 0.8, y: 7.02, w: 3, h: 0.2, fontSize: 8, color: theme.muted, charSpacing: 2 });
      page.addText(String(index + 1).padStart(2, '0'), { x: 11.9, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: theme.muted, align: 'right' });
    } else {
      page.addShape(pptx.ShapeType.rect, { x: 0.75, y: 0.65, w: 0.55, h: 0.08, fill: { color: theme.accent }, line: { color: theme.accent } });
      page.addText(item.kicker, { x: 0.75, y: 1.0, w: 11.5, h: 0.4, fontFace: 'Microsoft YaHei', fontSize: 11, color: theme.accent, charSpacing: 2.5, bold: true });
      page.addText(item.title, { x: 0.75, y: 1.8, w: 11.6, h: 2.8, fontFace: 'Microsoft YaHei', fontSize: item.layout === 'section' ? 40 : 44, color: theme.surface, bold: true, fit: 'shrink', valign: 'mid', breakLine: false });
      page.addText(item.subtitle, { x: 0.8, y: 5.35, w: 10.5, h: 0.55, fontFace: 'Microsoft YaHei', fontSize: 16, color: theme.muted });
      page.addText('简', { x: 11.7, y: 5.9, w: 0.75, h: 0.75, fontFace: 'SimSun', fontSize: 32, color: theme.accent, align: 'right' });
    }
    if (item.image) page.addImage({ data: item.image, x: 7.15, y: 1.45, w: 5.25, h: 4.15, sizing: 'contain' });
    if (item.chart) page.addChart(pptx.ChartType.bar, [{ name: item.chart.title, labels: item.chart.labels, values: item.chart.values }], { x: 6.55, y: 2.35, w: 5.9, h: 3.65, showTitle: true, title: item.chart.title, showLegend: false, chartColors: [theme.accent, theme.background, theme.muted, theme.accent] });
    if (item.notes) page.addNotes(item.notes);
  });
  return pptx.write({ outputType: 'blob', compression: true });
}

async function saveDocument() {
  const context = binding;
  if (!isCurrent(context)) return null;
  if (state.loading || state.loadError) throw new Error(state.loadError || '演示仍在读取中');
  state.name = context.shell.querySelector('.document-title').value.trim() || '未命名演示';
  const snapshot = captureSlidesSession();
  const blob = await createPptxBlob(snapshot);
  if (!isCurrent(context)) return null;
  const filePath = await saveBlob(blob, `${snapshot.name}.pptx`, [{ name: 'PowerPoint 演示', extensions: ['pptx'] }]);
  if (!filePath) return null;
  if (!isCurrent(context)) return filePath;
  state.path = window.jianzuo ? filePath : '';
  state.dirty = state.revision !== snapshot.revision;
  Object.assign(context.doc, { path: state.path, name: state.name, fileName: `${snapshot.name}.pptx` });
  window.jianzuoApp.rememberDocument(context.doc?.id, blob, `${snapshot.name}.pptx`);
  context.shell.querySelector('[data-save-status]').textContent = state.dirty ? '有未保存的更改' : '已保存到本地';
  addRecent({ id: context.doc?.id, name: snapshot.name, type: 'slides', path: state.path, size: `${Math.max(1, Math.round(blob.size / 1024))} KB` });
  window.jianzuoApp?.documentSaved?.();
  if (state.dirty) window.jianzuoApp?.documentChanged?.();
  toast('演示文稿已保存');
  return filePath;
}

function deckHtml(name) {
  const slides = state.slides.map((item, index) => `<section class="slide-page">${slideMarkup(item, index, false)}</section>`).join('');
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${escapeHtml(name)}</title><style>*{box-sizing:border-box}body{margin:0;background:#111815;font-family:"Microsoft YaHei",sans-serif}.slide-page{min-height:100vh;display:grid;place-items:center;padding:5vw;break-after:page}.slide-canvas{width:min(1200px,100%);aspect-ratio:16/9;position:relative;overflow:hidden;background:var(--slide-surface);color:var(--slide-ink);box-shadow:0 20px 60px rgba(0,0,0,.3)}.slide-number{position:absolute;right:3%;top:5%;font-size:clamp(8px,1vw,14px);opacity:.45}.slide-title-block,.slide-content-block{position:absolute;left:8%;top:20%;width:84%}.slide-content-block{top:13%}.slide-content-block::before{content:"";position:absolute;left:-3%;top:0;bottom:0;width:4px;background:var(--slide-accent)}.slide-kicker{display:block;margin-bottom:4%;font-size:clamp(8px,1vw,14px);font-weight:700;letter-spacing:.18em;color:var(--slide-accent)}h1{margin:0;font-family:Georgia,"Microsoft YaHei",serif;font-size:clamp(24px,4.8vw,64px);line-height:1.18;white-space:pre-line}.slide-title-block p{margin-top:5%;font-size:clamp(12px,2vw,24px);color:var(--slide-muted)}.slide-bullets{margin-top:5%;font-size:clamp(11px,1.8vw,22px);line-height:1.6}.slide-bullets p{margin:2% 0;padding-left:6%;position:relative}.slide-bullets p::before{content:"";position:absolute;left:0;top:.65em;width:.7em;height:.7em;border-radius:50%;background:var(--slide-accent)}.slide-title-mark{position:absolute;right:8%;bottom:10%;width:5vw;height:5vw;display:grid;place-items:center;border:1px solid var(--slide-accent);color:var(--slide-accent);font-family:serif}.slide-footer-mark{position:absolute;left:8%;bottom:8%;font-size:clamp(7px,.8vw,11px);letter-spacing:.2em;color:var(--slide-muted)}.slide-layout-title{background:var(--slide-bg);color:var(--slide-surface)}.slide-has-media .slide-title-block,.slide-has-media .slide-content-block{width:52%}.slide-media-image{position:absolute;right:6%;top:16%;width:36%;height:62%;object-fit:contain}.slide-media-chart{position:absolute;right:5%;top:20%;width:40%;padding:2%;background:#fff;color:#26332d}.slide-media-chart svg{width:100%;height:auto}@media print{body{background:#fff}.slide-page{min-height:0;height:100vh;padding:0}.slide-canvas{width:100%;box-shadow:none}}</style></head><body>${slides}</body></html>`;
}

async function exportSlides(format) {
  const context = binding;
  if (!isCurrent(context) || state.loading || state.loadError) return null;
  const snapshot = captureSlidesSession();
  const name = snapshot.name.trim() || '未命名演示';
  try {
    if (format === 'pptx') {
      const blob = await createPptxBlob(snapshot);
      if (!isCurrent(context)) return null;
      const filePath = await saveBlob(blob, `${name}.pptx`, [{ name: 'PowerPoint 演示', extensions: ['pptx'] }]);
      if (filePath && isCurrent(context)) toast('已导出 PPTX');
      return filePath;
    }
    if (format === 'txt') {
      const text = [`${name}`, ...state.slides.flatMap((item, index) => [`\n第 ${index + 1} 页`, item.title, item.subtitle, ...item.bullets.map((bullet) => `- ${bullet}`), ...(item.notes ? [`备注：${item.notes}`] : [])])].filter((line) => line !== '').join('\n');
      const filePath = await saveBlob(new Blob([text], { type: 'text/plain;charset=utf-8' }), `${name}.txt`, [{ name: '纯文本', extensions: ['txt'] }]);
      if (filePath && isCurrent(context)) toast('已导出文字大纲');
      return filePath;
    }
    if (format === 'html') {
      const filePath = await saveBlob(new Blob([deckHtml(name)], { type: 'text/html;charset=utf-8' }), `${name}.html`, [{ name: '网页', extensions: ['html'] }]);
      if (filePath && isCurrent(context)) toast('已导出网页演示');
      return filePath;
    }
    if (format === 'pdf') {
      const filePath = await exportPdfFile({
        html: deckHtml(name),
        suggestedName: name,
        options: { widthIn: 13.333, heightIn: 7.5, margins: { top: 0, bottom: 0, left: 0, right: 0 } }
      });
      if (filePath && isCurrent(context)) toast('已导出 PDF');
      return filePath || null;
    }
    throw new Error('不支持的导出格式');
  } catch (error) {
    console.error(error);
    if (isCurrent(context)) toast(`导出失败：${error.message}`, 'error');
    return null;
  }
}

function startPresentation() {
  presentationCleanup?.();
  const overlay = document.createElement('div');
  overlay.className = 'presentation-overlay';
  overlay.innerHTML = `<div class="presentation-top"><span>${escapeHtml(state.name)}</span><span>${state.activeSlide + 1} / ${state.slides.length}</span><button title="退出">${icon('close', 20)}</button></div><div class="presentation-stage">${slideMarkup(state.slides[state.activeSlide], state.activeSlide, false)}</div><div class="presentation-controls"><button data-present-prev>${icon('chevronLeft', 20)}</button><span>方向键翻页 · Esc 退出</span><button data-present-next>${icon('chevronRight', 20)}</button></div>`;
  document.body.append(overlay);
  document.body.classList.add('is-presenting');
  const close = () => {
    document.removeEventListener('keydown', onKey);
    overlay.remove();
    document.body.classList.remove('is-presenting');
    presentationCleanup = null;
  };
  const change = (direction) => {
    state.activeSlide = Math.max(0, Math.min(state.slides.length - 1, state.activeSlide + direction));
    overlay.querySelector('.presentation-stage').innerHTML = slideMarkup(state.slides[state.activeSlide], state.activeSlide, false);
    overlay.querySelector('.presentation-top span:nth-child(2)').textContent = `${state.activeSlide + 1} / ${state.slides.length}`;
  };
  const onKey = (event) => {
    if (event.key === 'Escape') close();
    if (['ArrowRight', 'ArrowDown', ' '].includes(event.key)) { event.preventDefault(); change(1); }
    if (['ArrowLeft', 'ArrowUp'].includes(event.key)) { event.preventDefault(); change(-1); }
  };
  overlay.querySelector('button').addEventListener('click', close);
  overlay.querySelector('[data-present-prev]').addEventListener('click', () => change(-1));
  overlay.querySelector('[data-present-next]').addEventListener('click', () => change(1));
  document.addEventListener('keydown', onKey);
  presentationCleanup = close;
}

function insertSlideImage() {
  const context = binding;
  const item = state.slides[state.activeSlide];
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = 'image/png,image/jpeg,image/webp';
  input.onchange = () => {
    const file = input.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (!isCurrent(context) || !state.slides.includes(item)) return;
      item.image = reader.result;
      item.chart = null;
      item.source = null;
      markDirty();
      window.jianzuoApp.render();
      toast('图片已添加到当前页');
    };
    reader.readAsDataURL(file);
  };
  input.click();
}

function openSlideChart() {
  const overlay = document.createElement('div');
  overlay.className = 'chart-modal';
  overlay.innerHTML = `<form><header><div><span class="eyebrow">SLIDE DATA</span><h2>插入图表</h2></div><button type="button" data-close-slide-chart>${icon('close', 18)}</button></header><div class="chart-modal-layout"><div class="chart-fields"><label>图表标题<input name="title" value="数据概览" required/></label><label>数据（每行：标签,数值）<textarea name="data" rows="7">一月,20
二月,35
三月,28
四月,42</textarea></label></div><div class="chart-preview" data-slide-chart-preview></div></div><footer><span>图表会写入可编辑的 PPTX</span><button type="button" class="button button-ghost" data-close-slide-chart>取消</button><button type="submit" class="button button-primary">插入图表</button></footer></form>`;
  document.body.append(overlay);
  const form = overlay.querySelector('form');
  const readChart = () => {
    const data = new FormData(form);
    const points = String(data.get('data')).split('\n').map((line) => line.trim()).filter(Boolean).map((line) => line.split(/[,，\t]/));
    return { title: data.get('title') || '数据概览', labels: points.map((point) => point[0] || ''), values: points.map((point) => Number(point[1]) || 0) };
  };
  const preview = () => overlay.querySelector('[data-slide-chart-preview]').innerHTML = slideChartSvg(readChart());
  form.addEventListener('input', preview);
  overlay.querySelectorAll('[data-close-slide-chart]').forEach((button) => button.addEventListener('click', () => overlay.remove()));
  overlay.addEventListener('click', (event) => { if (event.target === overlay) overlay.remove(); });
  form.addEventListener('submit', (event) => {
    event.preventDefault();
    const item = state.slides[state.activeSlide];
    item.chart = readChart();
    item.image = null;
    item.layout = 'content';
    item.source = null;
    overlay.remove();
    markDirty();
    window.jianzuoApp.render();
    toast('图表已添加');
  });
  preview();
}

export function bindSlides() {
  const context = { state, doc: window.jianzuoApp.activeDoc, shell: document.querySelector('.slides-shell') };
  binding = context;
  const cleanup = () => {
    if (binding === context) binding = null;
    presentationCleanup?.();
    document.querySelector('.chart-modal')?.remove();
  };
  // Register even while loading so explicit save callers can inspect readiness/errors.
  window.jianzuoApp.registerWorkspace('slides', {
    ready: () => !context.state.loading,
    get loadError() { return context.state.loadError; },
    save: () => isCurrent(context) ? saveDocument() : null
  });
  if (state.loading) {
    loadImportedSlides(context);
    document.querySelector('[data-editor-home]').addEventListener('click', () => window.jianzuoApp.navigate('home'));
    return cleanup;
  }
  const title = document.querySelector('.document-title');
  title.addEventListener('input', () => { state.name = title.value; markDirty(); });
  document.querySelector('[data-editor-home]').addEventListener('click', () => { presentationCleanup?.(); window.jianzuoApp.navigate('home'); });
  document.querySelector('.slide-list').addEventListener('click', (event) => {
    const button = event.target.closest('[data-slide-thumb]');
    if (button) selectSlide(Number(button.dataset.slideThumb));
  });
  document.querySelectorAll('[data-slide-action]').forEach((button) => button.addEventListener('click', () => {
    const action = button.dataset.slideAction;
    if (action === 'add') addSlide();
    if (action === 'image') insertSlideImage();
    if (action === 'chart') openSlideChart();
    if (action === 'duplicate') duplicateSlide();
    if (action === 'delete') deleteSlide();
    if (action === 'prev') selectSlide(state.activeSlide - 1);
    if (action === 'next') selectSlide(state.activeSlide + 1);
  }));
  document.querySelectorAll('[data-layout]').forEach((button) => button.addEventListener('click', () => {
    state.slides[state.activeSlide].layout = button.dataset.layout;
    state.slides[state.activeSlide].source = null;
    if (!state.slides[state.activeSlide].title) state.slides[state.activeSlide].title = '新的页面';
    markDirty();
    window.jianzuoApp.render();
  }));
  document.querySelectorAll('.theme-swatch[data-theme]').forEach((button) => button.addEventListener('click', () => {
    state.theme = button.dataset.theme;
    markDirty();
    window.jianzuoApp.render();
  }));
  document.querySelectorAll('[data-slide-panel]').forEach((button) => button.addEventListener('click', () => {
    document.querySelector('.slide-design-panel').classList.toggle('ribbon-hidden', button.dataset.slidePanel !== 'design');
    document.querySelector('.slide-transition-panel').classList.toggle('ribbon-hidden', button.dataset.slidePanel !== 'transition');
  }));
  document.querySelectorAll('[data-transition]').forEach((button) => button.addEventListener('click', () => {
    document.querySelectorAll('[data-transition]').forEach((item) => item.classList.toggle('is-selected', item === button));
    toast(`放映切换已设为${button.textContent}`);
  }));
  document.querySelectorAll('[data-field]').forEach((element) => {
    element.addEventListener('input', () => {
      const item = state.slides[state.activeSlide];
      if (element.dataset.field === 'bullets') item.bullets = element.innerText.split('\n').map((line) => line.trim()).filter(Boolean);
      else item[element.dataset.field] = element.innerText;
      markSlideField(item, element.dataset.field);
      markDirty();
      const thumb = document.querySelector(`[data-slide-thumb="${state.activeSlide}"]`);
      if (thumb) thumb.outerHTML = thumbMarkup(item, state.activeSlide);
    });
    element.addEventListener('keydown', (event) => {
      if (event.key === 'Enter' && element.dataset.field !== 'bullets') event.preventDefault();
    });
  });
  document.querySelector('[data-slide-notes]').addEventListener('input', (event) => {
    state.slides[state.activeSlide].notes = event.target.value;
    state.slides[state.activeSlide].notesEdited = true;
    markSlideField(state.slides[state.activeSlide], 'notes');
    markDirty();
  });
  document.querySelectorAll('[data-present]').forEach((button) => button.addEventListener('click', startPresentation));
  window.jianzuoApp.registerWorkspace('slides', {
    ready: () => !context.state.loading,
    get loadError() { return context.state.loadError; },
    save: () => isCurrent(context) ? saveDocument() : null,
    templatePayload: () => JSON.stringify({ slides: state.slides, theme: state.theme }),
    snapshot: () => ({ type: 'slides', name: state.name, theme: state.theme, slides: JSON.parse(JSON.stringify(state.slides)) }),
    apply: (args) => {
      const incoming = args.slides.map((item) => slide(crypto.randomUUID(), item.layout || 'content', {
        title: item.title || '', subtitle: item.subtitle || '', kicker: item.kicker || '', bullets: item.bullets || [], notes: item.notes || ''
      }));
      state.slides = args.append ? [...state.slides, ...incoming] : incoming;
      if (!state.slides.length) state.slides = defaultSlides('blank');
      state.activeSlide = 0;
      markDirty();
      window.jianzuoApp.render();
      return { type: 'slides', name: state.name, slideCount: state.slides.length };
    }
  });
  document.querySelector('[data-action="save"]').addEventListener('click', () => saveDocument().catch((error) => {
    if (isCurrent(context)) toast(`保存失败：${error.message}`, 'error');
  }));
  document.querySelector('[data-slide-export-toggle]').addEventListener('click', () => {
    const menu = document.querySelector('.slides-shell .export-menu');
    menu.hidden = !menu.hidden;
  });
  document.querySelectorAll('[data-slide-export]').forEach((button) => button.addEventListener('click', async () => {
    document.querySelector('.slides-shell .export-menu').hidden = true;
    await exportSlides(button.dataset.slideExport);
  }));
  const closeExportMenu = (event) => {
    const menu = document.querySelector('.slides-shell .export-menu');
    if (menu && !event.target.closest('.slides-shell .export-wrap')) menu.hidden = true;
  };
  document.addEventListener('click', closeExportMenu);
  return () => {
    cleanup();
    document.removeEventListener('click', closeExportMenu);
  };
}
