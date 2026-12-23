import { loadJSZip } from '../lib/jszip.js';
import { icon } from '../icons.js';
import { addRecent, getSettings } from '../store.js';
import { exportPdfFile, getExtension, readText, saveBlob, toast } from '../file-utils.js';
import { cellName, evaluateFormula, rewriteFormulaReferences } from '../lib/formula.js';
import { openAssistantWithPrompt } from './ai-assistant.js';
import { importXls, spreadsheetHtml, spreadsheetXml } from '../lib/spreadsheet-formats.js';


const MAX_ROWS = 200;
const MAX_COLS = 20;
const JSZip = await loadJSZip();
let state;
let history = [];
let future = [];
let recalcTimer;
let inputHistoryTimer;
let inputSnapshotPending = false;
let clipboard = null;
let formatPainter = null;
let duplicateConditionalCache = new WeakMap();
let conditionalFormatFrame = null;
let conditionalFormattedCells = new Set();
let documentGeneration = 0;
let loadRequest = 0;
let formulaEditPending = false;

function clearSheetTimers() {
  clearTimeout(recalcTimer);
  clearTimeout(inputHistoryTimer);
  inputSnapshotPending = false;
  if (conditionalFormatFrame !== null) window.cancelAnimationFrame(conditionalFormatFrame);
  conditionalFormatFrame = null;
  conditionalFormattedCells = new Set();
  duplicateConditionalCache = new WeakMap();
  formulaEditPending = false;
}

function isCurrentDocument(origin, generation, doc) {
  return state === origin && documentGeneration === generation && window.jianzuoApp.activeDoc === doc
    && (!window.jianzuoApp.currentView || window.jianzuoApp.currentView === 'sheet');
}

function commitFormulaEdit() {
  const input = document.querySelector('[data-formula-input]');
  if (!state || state.loading || !input || !formulaEditPending) return;
  formulaEditPending = false;
  const reference = cellName(state.selected.row, state.selected.column);
  if (input.value === String(currentSheet().cells[reference] ?? '')) return;
  const invalid = validationError(reference, input.value);
  if (invalid) {
    input.value = String(currentSheet().cells[reference] ?? '');
    toast(invalid, 'error');
    return;
  }
  snapshot();
  currentSheet().cells[reference] = coerceCellValue(input.value);
  markDirty();
  refreshFormulaCells();
  const cell = document.querySelector(`.sheet-grid td[data-row="${state.selected.row}"][data-col="${state.selected.column}"]`);
  if (cell) cell.textContent = displayCell(state.selected.row, state.selected.column);
}

export function captureSheetSession() {
  if (!state) return null;
  commitFormulaEdit();
  const grid = document.querySelector('.sheet-grid-wrap');
  if (grid) state.scroll = { top: grid.scrollTop, left: grid.scrollLeft };
  clearTimeout(inputHistoryTimer);
  inputSnapshotPending = false;
  // Clipboard/painter are intentionally transient, never persisted in drafts.
  return structuredClone({ state, history, future });
}

export function restoreSheetSession(session) {
  if (!session?.state?.sheets?.length) throw new Error('无效的表格会话');
  clearSheetTimers();
  documentGeneration += 1;
  loadRequest += 1;
  const restored = structuredClone(session);
  state = restored.state;
  history = restored.history || [];
  future = restored.future || [];
  clipboard = null;
  formatPainter = null;
}

function emptySheet(name = 'Sheet1') {
  return {
    name, rows: 40, cols: 16, cells: {}, styles: {}, merges: [], comments: {}, links: {}, validations: {},
    conditionalFormats: [], hiddenRows: [], hiddenCols: [], freeze: { row: 0, col: 0 }, filter: null,
    gridlines: true, showHeadings: true, date1904: false,
    page: { orientation: 'portrait', paper: 'A4', margins: 'normal', printGridlines: false, printHeadings: false, printArea: '', printTitlesRow: '', printTitlesColumn: '' }
  };
}

function budgetSheet() {
  const cells = {
    A1: '十一月收支预算', A2: '项目', B2: '预算', C2: '实际', D2: '差额', E2: '完成率',
    A3: '房租', B3: 3200, C3: 3200, A4: '餐饮', B4: 1800, C4: 1650, A5: '交通', B5: 600, C5: 720,
    A6: '学习', B6: 800, C6: 499, A7: '娱乐', B7: 500, C7: 380, A9: '合计',
    B9: '=SUM(B3:B7)', C9: '=SUM(C3:C7)', D9: '=B9-C9', E9: '=C9/B9'
  };
  const styles = {
    A1: { bold: true, size: 18, color: '173C34' },
    A2: { bold: true, fill: 'E7EEE8', color: '173C34', align: 'center' },
    B2: { bold: true, fill: 'E7EEE8', color: '173C34', align: 'center' },
    C2: { bold: true, fill: 'E7EEE8', color: '173C34', align: 'center' },
    D2: { bold: true, fill: 'E7EEE8', color: '173C34', align: 'center' },
    E2: { bold: true, fill: 'E7EEE8', color: '173C34', align: 'center' },
    A9: { bold: true, fill: 'F4E8D4' }, B9: { bold: true, fill: 'F4E8D4', format: 'currency' },
    C9: { bold: true, fill: 'F4E8D4', format: 'currency' }, D9: { bold: true, fill: 'F4E8D4', format: 'currency' },
    E9: { bold: true, fill: 'F4E8D4', format: 'percent' }
  };
  for (let row = 3; row <= 7; row += 1) {
    styles[`B${row}`] = { format: 'currency' };
    styles[`C${row}`] = { format: 'currency' };
    styles[`D${row}`] = { format: 'currency' };
    styles[`E${row}`] = { format: 'percent' };
    cells[`D${row}`] = `=B${row}-C${row}`;
    cells[`E${row}`] = `=C${row}/B${row}`;
  }
  return { ...emptySheet(), name: '十一月预算', cells, styles };
}

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

function coerceCellValue(value) {
  const text = String(value ?? '');
  const trimmed = text.trim();
  if (!trimmed || trimmed.startsWith('=') || /^[+-]?0\d+$/.test(trimmed)) return text;
  return /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed) ? Number(trimmed) : text;
}

function currentSheet() {
  return state.sheets[state.activeSheet];
}

function splitReference(reference) {
  const separator = reference.lastIndexOf('!');
  if (separator < 0) return { sheet: currentSheet(), reference };
  const name = reference.slice(0, separator).replace(/^'|'$/g, '');
  return { sheet: state.sheets.find((item) => item.name.toLowerCase() === name.toLowerCase()) || currentSheet(), reference: reference.slice(separator + 1).toUpperCase() };
}

function getRaw(reference) {
  const target = splitReference(reference);
  return target.sheet.cells[target.reference] ?? '';
}

function getValue(reference, stack = new Set()) {
  const raw = getRaw(reference);
  if (typeof raw === 'string' && raw.startsWith('=')) {
    if (stack.has(reference)) throw new Error('循环引用');
    const next = new Set(stack);
    next.add(reference);
    return evaluateFormula(raw, (key) => getValue(key, next), next);
  }
  return raw;
}

function formatValue(reference, value, sheet = currentSheet()) {
  const format = sheet.styles[reference]?.format || 'general';
  if (value === '' || value === undefined || value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'string' && value.startsWith('#')) return value;
  if (['date', 'datetime', 'time'].includes(format)) {
    let date = value instanceof Date ? value : null;
    if (!date && typeof value === 'number' && Number.isFinite(value)) {
      const epoch = sheet.date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
      const serial = sheet.date1904 ? value : value >= 60 ? value - 1 : value;
      const utc = new Date(epoch + serial * 86400000);
      date = new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate(), utc.getUTCHours(), utc.getUTCMinutes(), utc.getUTCSeconds());
    }
    if (!date || !Number.isFinite(date.getTime())) return String(value);
    const pad = (number) => String(number).padStart(2, '0');
    const day = `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
    const time = `${pad(date.getHours())}:${pad(date.getMinutes())}`;
    if (format === 'datetime') return `${day} ${time}`;
    if (format === 'time') return time;
    return day;
  }
  const number = Number(value);
  if (!Number.isFinite(number)) return String(value);
  if (format === 'currency') return `¥ ${number.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  if (format === 'percent') return `${(number * 100).toLocaleString('zh-CN', { maximumFractionDigits: 1 })}%`;
  if (format === 'decimal') return number.toFixed(2);
  if (format === 'integer') return number.toLocaleString('zh-CN', { maximumFractionDigits: 0 });
  return String(value);
}

function displayCell(row, column) {
  const reference = cellName(row, column);
  try {
    return formatValue(reference, getValue(reference));
  } catch (error) {
    return `# ${error.message}`;
  }
}

function sheetValue(sheet, reference, stack = new Set()) {
  const raw = sheet.cells[reference] ?? '';
  if (typeof raw !== 'string' || !raw.startsWith('=')) return raw;
  const key = `${sheet.name}!${reference.toUpperCase()}`;
  if (stack.has(key)) throw new Error('循环引用');
  const next = new Set(stack);
  next.add(key);
  return evaluateFormula(raw, (target) => {
    const separator = target.lastIndexOf('!');
    const sheetName = separator >= 0 ? target.slice(0, separator).replace(/^'|'$/g, '') : sheet.name;
    const targetReference = (separator >= 0 ? target.slice(separator + 1) : target).toUpperCase();
    const targetSheet = state.sheets.find((item) => item.name.toLowerCase() === sheetName.toLowerCase()) || sheet;
    return sheetValue(targetSheet, targetReference, next);
  }, next);
}

function displaySheetCell(sheet, row, column) {
  const reference = cellName(row, column);
  try {
    return formatValue(reference, sheetValue(sheet, reference), sheet);
  } catch (error) {
    return `# ${error.message}`;
  }
}

function cellStyle(reference) {
  const style = currentSheet().styles[reference] || {};
  const parts = [
    style.fontFamily ? `font-family:${style.fontFamily}` : '',
    style.bold ? 'font-weight:700' : '',
    style.italic ? 'font-style:italic' : '',
    style.underline ? 'text-decoration:underline' : '',
    style.strike ? 'text-decoration:line-through' : '',
    currentSheet().links?.[reference] ? 'color:#2D7560;text-decoration:underline;cursor:pointer' : '',
    style.color ? `color:#${style.color.replace('#', '')}` : '',
    style.fill ? `background:#${style.fill.replace('#', '')}` : '',
    style.align ? `text-align:${style.align}` : '',
    style.valign ? `vertical-align:${style.valign}` : '',
    style.wrap ? 'white-space:normal;line-height:1.35' : '',
    style.size ? `font-size:${style.size}px` : ''
  ];
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const border = style.border?.[side];
    if (border?.style && border.style !== 'none') parts.push(`border-${side}:${border.style === 'thick' ? '2px' : '1px'} solid #${(border.color || '7A827B').replace('#', '')}`);
  }
  return parts.filter(Boolean).join(';');
}

function rangeIndices(range) {
  const parts = String(range).split(':');
  const start = referenceIndices(parts[0]);
  const end = referenceIndices(parts[1] || parts[0]);
  if (!start || !end) return null;
  return {
    minRow: Math.min(start.row, end.row), maxRow: Math.max(start.row, end.row),
    minColumn: Math.min(start.column, end.column), maxColumn: Math.max(start.column, end.column)
  };
}

function inRange(reference, range) {
  const point = referenceIndices(reference);
  const bounds = rangeIndices(range);
  return Boolean(point && bounds && point.row >= bounds.minRow && point.row <= bounds.maxRow && point.column >= bounds.minColumn && point.column <= bounds.maxColumn);
}

function mergeLayout() {
  const masters = new Map();
  const covered = new Set();
  for (const range of currentSheet().merges || []) {
    const bounds = rangeIndices(range);
    if (!bounds) continue;
    const master = cellName(bounds.minRow, bounds.minColumn);
    masters.set(master, { rowSpan: bounds.maxRow - bounds.minRow + 1, colSpan: bounds.maxColumn - bounds.minColumn + 1 });
    for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
      for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
        const reference = cellName(row, column);
        if (reference !== master) covered.add(reference);
      }
    }
  }
  return { masters, covered };
}

function duplicateConditionalCounts(sheet, rule) {
  let sheetCache = duplicateConditionalCache.get(sheet);
  if (!sheetCache) {
    sheetCache = new Map();
    duplicateConditionalCache.set(sheet, sheetCache);
  }
  if (sheetCache.has(rule)) return sheetCache.get(rule);
  const counts = new Map();
  const bounds = rangeIndices(rule.range);
  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
      const value = String(displaySheetCell(sheet, row, column));
      counts.set(value, (counts.get(value) || 0) + 1);
    }
  }
  sheetCache.set(rule, counts);
  return counts;
}

function normalizeHexColor(value) {
  const match = String(value || '').replace('#', '').match(/^[0-9a-f]{6}$/i);
  return match ? match[0].toUpperCase() : '';
}

function conditionalFormat(reference, value, sheet = currentSheet()) {
  let fill = '';
  let color = '';
  for (const rule of sheet.conditionalFormats || []) {
    if (!inRange(reference, rule.range)) continue;
    let matched = false;
    if (rule.type === 'duplicate') {
      matched = (duplicateConditionalCounts(sheet, rule).get(String(value)) || 0) > 1;
    } else if (rule.type === 'text') {
      matched = String(value).includes(String(rule.value || ''));
    } else {
      const number = Number(value);
      const target = Number(rule.value);
      if (rule.operator === 'greater') matched = number > target;
      if (rule.operator === 'less') matched = number < target;
      if (rule.operator === 'between') matched = number >= target && number <= Number(rule.value2);
      if (rule.operator === 'equal') matched = String(value) === String(rule.value);
      if (rule.operator === 'notEqual') matched = String(value) !== String(rule.value);
    }
    if (matched) {
      fill = normalizeHexColor(rule.fill);
      color = normalizeHexColor(rule.color);
    }
  }
  return { fill, color };
}

function conditionalStyleCss(sheet) {
  const fills = new Set();
  const colors = new Set();
  for (const rule of sheet.conditionalFormats || []) {
    const fill = normalizeHexColor(rule.fill);
    const color = normalizeHexColor(rule.color);
    if (fill) fills.add(fill);
    if (color) colors.add(color);
  }
  return `${[...fills].map((fill) => `.sheet-grid td.cf-fill-${fill}{background:#${fill}!important}`).join('')}${[...colors].map((color) => `.sheet-grid td.cf-color-${color}{color:#${color}!important}`).join('')}`;
}

function applyVisibleConditionalFormatting() {
  conditionalFormatFrame = null;
  const grid = document.querySelector('.sheet-grid-wrap');
  const sheet = currentSheet();
  if (!grid || !sheet || !state.deferConditionalFormatting) return;
  const rowHeight = 28 * state.zoom / 100;
  const top = grid.scrollTop - rowHeight * 5;
  const bottom = grid.scrollTop + grid.clientHeight + rowHeight * 5;
  let first = sheet.rows;
  let last = 0;
  for (const row of grid.querySelectorAll('.sheet-grid tbody tr')) {
    if (row.offsetTop + row.offsetHeight < top || row.offsetTop > bottom) continue;
    const rowNumber = Number(row.querySelector('.row-header')?.dataset.selectCell?.split(',')[0]);
    if (!Number.isInteger(rowNumber)) continue;
    first = Math.min(first, rowNumber);
    last = Math.max(last, rowNumber);
  }
  if (last < first) return;
  for (const cell of conditionalFormattedCells) {
    if (Number(cell.dataset.row) < first || Number(cell.dataset.row) > last) {
      cell.classList.remove('cf-fill', 'cf-color');
      for (const name of [...cell.classList]) {
        if (name.startsWith('cf-fill-') || name.startsWith('cf-color-')) cell.classList.remove(name);
      }
    }
  }
  conditionalFormattedCells = new Set();
  for (const cell of document.querySelectorAll('.sheet-grid td[data-row]')) {
    const row = Number(cell.dataset.row);
    if (row < first || row > last) continue;
    const column = Number(cell.dataset.col);
    const value = displayCell(row, column);
    const conditional = conditionalFormat(cellName(row, column), value, sheet);
    for (const name of [...cell.classList]) {
      if (name.startsWith('cf-fill-') || name.startsWith('cf-color-')) cell.classList.remove(name);
    }
    if (conditional.fill) cell.classList.add(`cf-fill-${conditional.fill}`);
    if (conditional.color) cell.classList.add(`cf-color-${conditional.color}`);
    conditionalFormattedCells.add(cell);
  }
  grid.dataset.conditionalReady = 'true';
}

function scheduleConditionalFormatting() {
  if (!state.deferConditionalFormatting || conditionalFormatFrame !== null) return;
  conditionalFormatFrame = window.requestAnimationFrame(applyVisibleConditionalFormatting);
}

function freezeCellStyle(row, column) {
  const freeze = currentSheet().freeze || { row: 0, col: 0 };
  const parts = [];
  if (row < freeze.row) parts.push(`position:sticky;top:${26 + row * 28}px;z-index:2`);
  if (column < freeze.col) parts.push(`position:sticky;left:${44 + column * 106}px;z-index:${row < freeze.row ? 4 : 2}`);
  return parts.join(';');
}

function defaultChartData() {
  const sheet = currentSheet();
  const valueColumn = state.selected.column === 0 ? 1 : state.selected.column;
  const points = [];
  for (let row = 0; row < Math.min(sheet.rows, 9); row += 1) {
    const label = getRaw(cellName(row, 0));
    const raw = getRaw(cellName(row, valueColumn));
    const value = Number(getValue(cellName(row, valueColumn)));
    if (label && raw !== '' && Number.isFinite(value)) points.push({ label: String(label), value });
  }
  return points.length ? points : [{ label: '一月', value: 20 }, { label: '二月', value: 35 }, { label: '三月', value: 28 }];
}

function parseChartData(text) {
  return text.split('\n').map((line) => line.trim()).filter(Boolean).map((line, index) => {
    const [label, value] = line.split(/[,，\t]/);
    return { label: label || `项目 ${index + 1}`, value: Number(value) || 0 };
  });
}

function selectionChartData() {
  const bounds = selectionBounds();
  const points = [];
  if (bounds) {
    const labelColumn = bounds.minColumn;
    const valueColumn = bounds.maxColumn > bounds.minColumn ? bounds.minColumn + 1 : bounds.minColumn;
    for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
      const value = Number(getValue(cellName(row, valueColumn)));
      if (!Number.isFinite(value)) continue;
      const label = valueColumn === labelColumn ? '' : String(getRaw(cellName(row, labelColumn)) ?? '').trim();
      points.push({ label: label || cellName(row, valueColumn), value });
    }
  }
  return points.length >= 2 ? points : defaultChartData();
}

const CHART_PALETTE = ['#2d7560', '#d87957', '#c9a227', '#487a91', '#a55761', '#6d6651', '#7fa894', '#b5643f'];

function pieChartSvg(chart, { doughnut = false } = {}) {
  const width = 520;
  const height = 280;
  const total = chart.points.reduce((sum, point) => sum + Math.abs(point.value), 0);
  const center = { x: 176, y: height / 2 + 10 };
  const radius = 96;
  const inner = doughnut ? radius * 0.55 : 0;
  let angle = -Math.PI / 2;
  const slices = chart.points.map((point, index) => {
    const sweep = total ? Math.abs(point.value) / total * Math.PI * 2 : 0;
    const end = angle + sweep;
    const large = sweep > Math.PI ? 1 : 0;
    const color = CHART_PALETTE[index % CHART_PALETTE.length];
    let path;
    if (!inner) {
      path = `M ${center.x} ${center.y} L ${center.x + radius * Math.cos(angle)} ${center.y + radius * Math.sin(angle)} A ${radius} ${radius} 0 ${large} 1 ${center.x + radius * Math.cos(end)} ${center.y + radius * Math.sin(end)} Z`;
    } else {
      path = `M ${center.x + radius * Math.cos(angle)} ${center.y + radius * Math.sin(angle)} A ${radius} ${radius} 0 ${large} 1 ${center.x + radius * Math.cos(end)} ${center.y + radius * Math.sin(end)} L ${center.x + inner * Math.cos(end)} ${center.y + inner * Math.sin(end)} A ${inner} ${inner} 0 ${large} 0 ${center.x + inner * Math.cos(angle)} ${center.y + inner * Math.sin(angle)} Z`;
    }
    angle = end;
    return `<path d="${path}" fill="${color}" stroke="#fffdf8" stroke-width="1.4"/>`;
  }).join('');
  const legend = chart.points.map((point, index) => {
    const y = 46 + index * 17;
    const share = total ? Math.round(Math.abs(point.value) / total * 100) : 0;
    return `<rect x="318" y="${y - 8}" width="9" height="9" rx="2" fill="${CHART_PALETTE[index % CHART_PALETTE.length]}"/><text x="333" y="${y}" font-size="10" fill="#526159">${escapeHtml(point.label)} · ${point.value}（${share}%）</text>`;
  }).join('');
  const hole = doughnut ? `<circle cx="${center.x}" cy="${center.y}" r="${inner}" fill="#fffdf8"/>` : '';
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img" aria-label="${escapeHtml(chart.title)}"><rect width="${width}" height="${height}" rx="8" fill="#fffdf8"/><text x="20" y="24" font-size="14" font-weight="700" fill="#173c34">${escapeHtml(chart.title)}</text>${slices}${hole}${legend}</svg>`;
}

function chartSvg(chart) {
  if (chart.type === 'pie' || chart.type === 'doughnut') return pieChartSvg(chart, { doughnut: chart.type === 'doughnut' });
  const width = 520;
  const height = 280;
  const padding = 42;
  const max = Math.max(1, ...chart.points.map((point) => Math.abs(point.value)));
  const plotWidth = width - padding * 2;
  const plotHeight = height - padding * 2;
  const step = plotWidth / Math.max(1, chart.points.length);
  const bars = chart.points.map((point, index) => {
    const barHeight = Math.abs(point.value) / max * plotHeight;
    const x = padding + index * step + step * 0.18;
    const y = point.value >= 0 ? height - padding - barHeight : padding;
    return `<rect x="${x}" y="${y}" width="${step * 0.64}" height="${barHeight}" rx="3" fill="${chart.type === 'line' ? '#2d7560' : '#d87957'}"/><text x="${x + step * 0.32}" y="${height - 15}" text-anchor="middle" font-size="11" fill="#7a827b">${escapeHtml(point.label)}</text><text x="${x + step * 0.32}" y="${Math.max(14, y - 6)}" text-anchor="middle" font-size="10" fill="#526159">${point.value}</text>`;
  }).join('');
  const linePoints = chart.points.map((point, index) => `${padding + index * step + step / 2},${height - padding - Math.abs(point.value) / max * plotHeight}`).join(' ');
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img" aria-label="${escapeHtml(chart.title)}"><rect width="${width}" height="${height}" rx="8" fill="#fffdf8"/><text x="${padding}" y="24" font-size="14" font-weight="700" fill="#173c34">${escapeHtml(chart.title)}</text><line x1="${padding}" y1="${height - padding}" x2="${width - padding}" y2="${height - padding}" stroke="#d9ded5"/>${chart.type === 'line' ? `<polyline points="${linePoints}" fill="none" stroke="#2d7560" stroke-width="3"/>${chart.points.map((point, index) => `<circle cx="${padding + index * step + step / 2}" cy="${height - padding - Math.abs(point.value) / max * plotHeight}" r="4" fill="#d87957"/>`).join('')}` : bars}</svg>`;
}

function openSheetChart() {
  const initial = selectionChartData();
  const bounds = selectionBounds();
  const fromSelection = bounds && initial.length >= 2 && initial.every((point) => point.value !== undefined);
  const rangeHint = fromSelection ? `已按选区 ${cellName(bounds.minRow, bounds.minColumn)}:${cellName(bounds.maxRow, bounds.maxColumn)} 预填，可继续修改。` : '先在表格里选中“标签列 + 数值列”，再打开这里会自动预填。';
  const overlay = document.createElement('div');
  overlay.className = 'chart-modal';
  overlay.innerHTML = `<form><header><div><span class="eyebrow">DATA VISUALIZATION</span><h2>插入图表</h2></div><button type="button" data-close-chart>${icon('close', 18)}</button></header><div class="chart-modal-layout"><div class="chart-fields"><label>图表标题<input name="title" value="数据图表" required/></label><label>图表类型<select name="type"><option value="bar">柱状图</option><option value="line">折线图</option><option value="pie">饼图</option><option value="doughnut">环形图</option></select></label><label>数据（每行：标签,数值）<textarea name="data" rows="7">${initial.map((point) => `${point.label},${point.value}`).join('\n')}</textarea></label><p class="chart-hint">${rangeHint}</p></div><div class="chart-preview" data-chart-preview></div></div><footer><span>图表会保存为工作簿中的图片页</span><button type="button" class="button button-ghost" data-close-chart>取消</button><button type="submit" class="button button-primary">插入图表</button></footer></form>`;
  document.body.append(overlay);
  const form = overlay.querySelector('form');
  const preview = () => {
    const data = new FormData(form);
    overlay.querySelector('[data-chart-preview]').innerHTML = chartSvg({ title: data.get('title') || '数据图表', type: data.get('type'), points: parseChartData(data.get('data')) });
  };
  form.addEventListener('input', preview);
  overlay.querySelectorAll('[data-close-chart]').forEach((button) => button.addEventListener('click', () => overlay.remove()));
  overlay.addEventListener('click', (event) => { if (event.target === overlay) overlay.remove(); });
  form.addEventListener('submit', (event) => {
    event.preventDefault();
    const data = new FormData(form);
    state.charts.push({ title: data.get('title') || '数据图表', type: data.get('type'), points: parseChartData(data.get('data')) });
    overlay.remove();
    markDirty();
    window.jianzuoApp.render();
    toast('图表已添加，保存时写入工作簿');
  });
  preview();
}

async function chartPng(chart) {
  const svg = chartSvg(chart);
  const blob = new Blob([svg], { type: 'image/svg+xml' });
  const url = URL.createObjectURL(blob);
  const image = new Image();
  await new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error('图表图片生成超时')), 8000);
    image.onload = () => { clearTimeout(timer); resolve(); };
    image.onerror = () => { clearTimeout(timer); reject(new Error('图表图片生成失败')); };
    image.src = url;
  });
  const canvas = document.createElement('canvas');
  canvas.width = 1040;
  canvas.height = 560;
  const context = canvas.getContext('2d');
  context.fillStyle = '#fffdf8';
  context.fillRect(0, 0, canvas.width, canvas.height);
  context.drawImage(image, 0, 0, canvas.width, canvas.height);
  URL.revokeObjectURL(url);
  return canvas.toDataURL('image/png').split(',')[1];
}

function selectionBounds() {
  const anchor = state.selectionAnchor;
  return {
    minRow: Math.min(anchor.row, state.selected.row),
    maxRow: Math.max(anchor.row, state.selected.row),
    minColumn: Math.min(anchor.column, state.selected.column),
    maxColumn: Math.max(anchor.column, state.selected.column)
  };
}

function selectionReferences() {
  const bounds = selectionBounds();
  const references = [];
  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) references.push(cellName(row, column));
  }
  return references;
}

function selectionLabel() {
  const bounds = selectionBounds();
  const start = cellName(bounds.minRow, bounds.minColumn);
  const end = cellName(bounds.maxRow, bounds.maxColumn);
  return start === end ? start : `${start}:${end}`;
}

function renderGrid() {
  const sheet = currentSheet();
  const bounds = selectionBounds();
  const { masters, covered } = mergeLayout();
  const hiddenRows = new Set(sheet.hiddenRows || []);
  const hiddenColumns = new Set(sheet.hiddenCols || []);
  const filter = normalizeFilter(sheet);
  const filteredRows = new Set(filter?.hiddenRows || []);
  const conditionalCss = conditionalStyleCss(sheet);
  state.deferConditionalFormatting = sheet.rows * sheet.cols > 2000 && Boolean(sheet.conditionalFormats?.length);
  const columns = Array.from({ length: sheet.cols }, (_, index) => {
    if (hiddenColumns.has(index)) return '<th class="column-header is-hidden" aria-hidden="true"></th>';
    const filtered = Boolean(filter?.columns?.[String(index)]);
    const filterButton = filter ? `<button type="button" data-filter-column="${index}" class="${filtered ? 'is-filtered' : ''}" title="筛选 ${String.fromCharCode(65 + index)} 列">▾</button>` : '';
    const left = index < (sheet.freeze?.col || 0) ? `position:sticky;left:${44 + index * 106}px;z-index:6` : '';
    return `<th class="column-header${sheet.showHeadings === false ? ' is-hidden' : ''}${filtered ? ' has-filter' : ''}" data-select-cell="0,${index}" style="${left}"><span>${String.fromCharCode(65 + index)}</span>${filterButton}</th>`;
  }).join('');
  const rows = Array.from({ length: sheet.rows }, (_, row) => {
    if (hiddenRows.has(row) || filteredRows.has(row)) return '';
    const cells = Array.from({ length: sheet.cols }, (_, column) => {
      if (hiddenColumns.has(column)) return '';
      const reference = cellName(row, column);
      if (covered.has(reference)) return '';
      const value = displayCell(row, column);
      const error = typeof getRaw(reference) === 'string' && getRaw(reference).startsWith('=') && value.startsWith('#');
      const selected = row >= bounds.minRow && row <= bounds.maxRow && column >= bounds.minColumn && column <= bounds.maxColumn;
      const active = row === state.selected.row && column === state.selected.column;
      const merge = masters.get(reference);
      const conditional = state.deferConditionalFormatting ? { fill: '', color: '' } : conditionalFormat(reference, value, sheet);
      const classes = [error ? 'cell-error' : '', selected ? 'in-selection' : '', active ? 'is-selected' : '', sheet.comments[reference] ? 'has-comment' : '', conditional.fill ? `cf-fill-${conditional.fill}` : '', conditional.color ? `cf-color-${conditional.color}` : ''].filter(Boolean).join(' ');
      const style = [cellStyle(reference), freezeCellStyle(row, column)].filter(Boolean).join(';');
      const validation = Object.entries(sheet.validations || {}).find(([range]) => inRange(reference, range))?.[1];
      const validationHint = validation?.type === 'list' ? `可选：${validation.values.join('、')}` : validation ? `允许范围：${validation.min} 到 ${validation.max}` : '';
      const title = [error ? value : '', sheet.comments[reference] ? `批注：${sheet.comments[reference]}` : '', validationHint].filter(Boolean).join('\n');
      const span = merge ? ` rowspan="${merge.rowSpan}" colspan="${merge.colSpan}"` : '';
      return `<td contenteditable="true" spellcheck="false" data-row="${row}" data-col="${column}"${span} class="${classes}" style="${style}" title="${escapeHtml(title)}" data-validation="${escapeHtml(validation?.type || '')}">${escapeHtml(value)}</td>`;
    }).join('');
    return `<tr><th class="row-header${sheet.showHeadings === false ? ' is-hidden' : ''}" data-select-cell="${row},0" style="${freezeCellStyle(row, 0)}">${row + 1}</th>${cells}</tr>`;
  }).join('');
  const images = (state.images || []).map((image, index) => ({ image, index })).filter(({ image }) => image.sheet === sheet.name).map(({ image, index }) => `<div class="sheet-image" data-sheet-image="${index}" style="left:${44 + image.col * 106}px;top:${26 + image.row * 28}px;width:${image.width}px;height:${image.height}px;transform:scale(${state.zoom / 100});transform-origin:top left"><img src="${escapeHtml(image.dataUrl)}" alt="表格图片"/><button type="button" data-remove-image="${index}" title="移除图片">${icon('close', 13)}</button></div>`).join('');
  return `<div class="sheet-grid-wrap ${sheet.gridlines === false ? 'hide-gridlines' : ''} ${sheet.showHeadings === false ? 'hide-headings' : ''}" data-conditional-ready="${state.deferConditionalFormatting ? 'false' : 'true'}"><style>${conditionalCss}</style><table class="sheet-grid" style="zoom:${state.zoom / 100}"><colgroup><col class="row-head-col ${sheet.showHeadings === false ? 'is-hidden' : ''}"/>${Array.from({ length: sheet.cols }, (_, index) => `<col class="data-col ${hiddenColumns.has(index) ? 'is-hidden' : ''}"/>`).join('')}</colgroup><thead><tr><th class="sheet-corner${sheet.showHeadings === false ? ' is-hidden' : ''}" data-select-all title="全选"></th>${columns}</tr></thead><tbody>${rows}</tbody></table><div class="sheet-image-layer">${images}</div></div>`;
}

const sheetPanelTabs = [
  ['home', '开始'], ['insert', '插入'], ['page', '页面'], ['formula', '公式'],
  ['data', '数据'], ['review', '审阅'], ['view', '视图'], ['tools', '工具'], ['advanced', '高级功能']
];

function ribbonGroup(label, content, className = '') {
  return `<div class="ribbon-group sheet-ribbon-group ${className}"><div class="ribbon-group-content">${content}</div><span class="ribbon-group-label">${label}</span></div>`;
}

function ribbonLarge(action, iconName, label, title = label) {
  return `<button type="button" class="ribbon-large" data-sheet-action="${action}" title="${escapeHtml(title)}">${icon(iconName, 20)}<span>${label}</span></button>`;
}

export function renderSheet(doc, { preserve = false } = {}) {
  duplicateConditionalCache = new WeakMap();
  if (conditionalFormatFrame !== null) window.cancelAnimationFrame(conditionalFormatFrame);
  conditionalFormatFrame = null;
  conditionalFormattedCells = new Set();
  if (!preserve) {
    clearSheetTimers();
    documentGeneration += 1;
    loadRequest += 1;
    history = [];
    future = [];
    clipboard = null;
    formatPainter = null;
    const seeded = Array.isArray(doc?.seedTemplate?.sheets) && doc.seedTemplate.sheets.length
      ? doc.seedTemplate.sheets.slice(0, 12).map((sheet, index) => ({
        ...emptySheet(sheet?.name || `模板表 ${index + 1}`),
        ...sheet,
        cells: { ...(sheet?.cells || {}) },
        styles: { ...(sheet?.styles || {}) },
        merges: Array.isArray(sheet?.merges) ? [...sheet.merges] : [],
        comments: { ...(sheet?.comments || {}) },
        links: { ...(sheet?.links || {}) },
        validations: { ...(sheet?.validations || {}) },
        conditionalFormats: Array.isArray(sheet?.conditionalFormats) ? [...sheet.conditionalFormats] : [],
        hiddenRows: Array.isArray(sheet?.hiddenRows) ? [...sheet.hiddenRows] : [],
        hiddenCols: Array.isArray(sheet?.hiddenCols) ? [...sheet.hiddenCols] : [],
        freeze: { row: 0, col: 0, ...(sheet?.freeze || {}) },
        page: { ...emptySheet().page, ...(sheet?.page || {}) }
      }))
      : null;
    const defaultSheet = seeded ? null : (doc?.template === 'budget' || doc?.id === 'seed-budget' ? budgetSheet() : emptySheet());
    state = {
      name: doc?.name || (seeded ? '表格模板' : doc?.template === 'budget' ? '十一月收支预算' : '未命名表格'),
      sheets: seeded || [defaultSheet],
      charts: Array.isArray(doc?.seedTemplate?.charts) ? doc.seedTemplate.charts.slice(0, 12) : [],
      images: Array.isArray(doc?.seedTemplate?.images) ? doc.seedTemplate.images.slice(0, 20) : [],
      zoom: 100,
      activeSheet: 0,
      ribbonPanel: 'home',
      selected: { row: doc?.template === 'budget' ? 2 : 0, column: 0 },
      selectionAnchor: { row: doc?.template === 'budget' ? 2 : 0, column: 0 },
      dirty: false,
      revision: 0,
      loadError: '',
      path: doc?.path || '',
      loading: Boolean(doc?.arrayBuffer)
    };
  }
  const sheet = currentSheet();
  const selectedReference = cellName(state.selected.row, state.selected.column);
  const selection = selectionLabel();
  const selectedStyle = sheet.styles[selectedReference] || {};
  const selectedFormat = selectedStyle.format || 'general';
  const activePanel = state.ribbonPanel || 'home';
  return `
    <section class="editor-shell sheet-shell">
      <header class="editor-topbar">
        <button class="icon-button" data-editor-home title="返回工作台">${icon('chevronLeft', 20)}</button>
        <span class="editor-file-icon sheet-color">${icon('table', 19)}</span>
        <div class="document-title-wrap"><input class="document-title" value="${escapeHtml(state.name)}" aria-label="表格名称"/><span class="save-status" data-save-status>${state.loading ? '正在读取表格…' : state.loadError ? '表格读取失败' : state.dirty ? '有未保存的更改' : '已就绪'}</span></div>
        <div class="editor-top-actions"><button class="button button-compact" data-action="print">${icon('print', 16)}打印</button><div class="export-wrap"><button class="button button-compact" data-sheet-export-toggle>${icon('download', 16)}导出${icon('chevronDown', 13)}</button><div class="export-menu" hidden><button data-sheet-export="xlsx">Excel 工作簿 (.xlsx)</button><button data-sheet-export="csv">当前工作表 CSV (.csv)</button><button data-sheet-export="tsv">当前工作表 TSV (.tsv)</button><button data-sheet-export="html">全部工作表网页 (.html)</button><button data-sheet-export="xml">Excel XML 表格 (.xml)</button><button data-sheet-export="pdf">当前工作表 PDF (.pdf)</button></div></div><button class="button button-primary button-compact" data-action="save">${icon('save', 16)}保存</button></div>
      </header>
      <div class="ribbon-tabs sheet-ribbon-tabs">${sheetPanelTabs.map(([key, label]) => `<button type="button" class="${activePanel === key ? 'is-active' : ''}" data-sheet-panel="${key}">${label}</button>`).join('')}<span class="ribbon-collaboration">${icon('grid', 14)} ${sheet.rows} 行 × ${sheet.cols} 列</span></div>
      <div class="ribbon sheet-ribbon sheet-panel-home ${activePanel === 'home' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('撤销', `<div class="ribbon-button-row"><button type="button" data-sheet-command="undo" title="撤销 Ctrl+Z">${icon('undo', 18)}</button><button type="button" data-sheet-command="redo" title="重做 Ctrl+Y">${icon('redo', 18)}</button></div>`)}
        ${ribbonGroup('剪贴板', `<div class="ribbon-clipboard-content">${ribbonLarge('format-painter', 'formatPainter', '格式刷')}<div class="ribbon-button-column"><div class="ribbon-button-row"><button type="button" class="ribbon-icon-label" data-sheet-action="cut" title="剪切">${icon('scissors', 18)}<span>剪切</span></button><button type="button" class="ribbon-icon-label" data-sheet-action="copy" title="复制">${icon('copy', 18)}<span>复制</span></button><button type="button" class="ribbon-icon-label" data-sheet-action="paste" title="粘贴">${icon('paste', 18)}<span>粘贴</span></button></div><button type="button" class="ribbon-text-button" data-sheet-action="paste-special">选择性粘贴</button></div></div>`, 'clipboard-group')}
        ${ribbonGroup('字体', `<div class="ribbon-font-content"><select data-font-family aria-label="字体">${['Microsoft YaHei', 'SimSun', 'SimHei', 'KaiTi', 'FangSong', 'Arial', 'Times New Roman', 'Consolas'].map((font) => `<option ${selectedStyle.fontFamily === font ? 'selected' : ''}>${font}</option>`).join('')}</select><select data-font-size aria-label="字号">${[8,9,10,11,12,14,16,18,20,24,28,36].map((size) => `<option value="${size}" ${Number(selectedStyle.size || 11) === size ? 'selected' : ''}>${size}</option>`).join('')}</select><button type="button" data-sheet-action="font-grow" title="增大字号">A⁺</button><button type="button" data-sheet-action="font-shrink" title="减小字号">A⁻</button><div class="ribbon-style-row"><button type="button" class="${selectedStyle.bold ? 'is-selected' : ''}" data-style="bold" title="加粗"><strong>B</strong></button><button type="button" class="${selectedStyle.italic ? 'is-selected' : ''}" data-style="italic" title="斜体"><em>I</em></button><button type="button" class="${selectedStyle.underline ? 'is-selected' : ''}" data-style="underline" title="下划线"><span class="underline-glyph">U</span></button><button type="button" class="${selectedStyle.strike ? 'is-selected' : ''}" data-style="strike" title="删除线"><span class="strike-glyph">S</span></button><label class="color-tool" title="文字颜色"><span style="color:#${(selectedStyle.color || '26332D').replace('#', '')}">A</span><input type="color" data-text-color value="#${(selectedStyle.color || '26332D').replace('#', '')}"/><i></i></label><label class="color-tool" title="填充颜色"><span>${icon('palette', 16)}</span><input type="color" data-fill-color value="#${(selectedStyle.fill || 'F2D47E').replace('#', '')}"/><i></i></label></div></div>`, 'font-group')}
        ${ribbonGroup('对齐', `<div class="ribbon-button-column"><div class="ribbon-button-row"><button type="button" class="${(selectedStyle.align || 'left') === 'left' ? 'is-selected' : ''}" data-align="left" title="左对齐">${icon('alignLeft', 17)}</button><button type="button" class="${selectedStyle.align === 'center' ? 'is-selected' : ''}" data-align="center" title="居中">${icon('alignCenter', 17)}</button><button type="button" class="${selectedStyle.align === 'right' ? 'is-selected' : ''}" data-align="right" title="右对齐">${icon('alignRight', 17)}</button></div><div class="ribbon-button-row"><button type="button" class="${selectedStyle.wrap ? 'is-selected' : ''}" data-sheet-action="wrap" title="自动换行">换行</button><button type="button" data-sheet-action="merge" title="合并单元格">${icon('merge', 16)}合并</button><button type="button" data-sheet-action="unmerge" title="取消合并">${icon('split', 16)}</button></div></div>`, 'align-group')}
        ${ribbonGroup('数字', `<div class="ribbon-button-column"><select data-cell-format aria-label="数字格式">${[['general','常规'],['currency','货币'],['percent','百分比'],['decimal','两位小数'],['integer','整数']].map(([value, label]) => `<option value="${value}" ${selectedFormat === value ? 'selected' : ''}>${label}</option>`).join('')}</select><div class="ribbon-button-row"><button type="button" data-format-preset="currency" title="货币">¥</button><button type="button" data-format-preset="percent" title="百分比">%</button><button type="button" data-format-preset="decimal" title="两位小数">.00</button><button type="button" data-format-preset="integer" title="整数">000</button></div></div>`, 'number-group')}
        ${ribbonGroup('样式', `<div class="ribbon-button-column"><div class="ribbon-button-row">${ribbonLarge('cell-style', 'grid', '单元格样式')}${ribbonLarge('conditional', 'palette', '条件格式')}</div><div class="ribbon-button-row ribbon-border-row"><button type="button" data-border="all" title="所有框线">${icon('border', 16)}</button><button type="button" data-border="outer" title="外框线">外框</button><button type="button" data-border="bottom" title="下框线">下框</button><button type="button" data-border="none" title="无框线">无框</button></div></div>`, 'style-group')}
        ${ribbonGroup('单元格', `<div class="ribbon-button-row"><button type="button" class="ribbon-large" data-row-action="add" title="在末尾添加一行">${icon('plus', 20)}<span>行</span></button><button type="button" class="ribbon-large" data-col-action="add" title="在末尾添加一列">${icon('plus', 20)}<span>列</span></button><button type="button" class="ribbon-large" data-row-action="delete" title="删除所选行">${icon('trash', 20)}<span>行</span></button><button type="button" class="ribbon-large" data-col-action="delete" title="删除所选列">${icon('trash', 20)}<span>列</span></button></div>`, 'cells-group')}
        ${ribbonGroup('编辑', `<div class="ribbon-button-column"><div class="ribbon-button-row">${ribbonLarge('sort', 'sort', '排序')}${ribbonLarge('filter', 'filter', '筛选')}${ribbonLarge('find', 'search', '查找')}</div><div class="ribbon-button-row ribbon-aggregate-row"><button type="button" data-sheet-action="sum">Σ 求和</button><button type="button" data-sheet-action="average">x̄ 平均</button><button type="button" data-sheet-action="count"># 计数</button></div></div>`, 'editing-group')}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-insert ${activePanel === 'insert' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('工作表', `<div class="ribbon-button-column"><div class="ribbon-button-row"><button type="button" data-sheet-action="insert-row-above">上方插行</button><button type="button" data-sheet-action="insert-row-below">下方插行</button></div><div class="ribbon-button-row"><button type="button" data-sheet-action="insert-col-left">左侧插列</button><button type="button" data-sheet-action="insert-col-right">右侧插列</button><button type="button" data-sheet-action="new-sheet">新建工作表</button></div></div>`, 'view-group')}
        ${ribbonGroup('图表', `<div class="ribbon-button-row">${ribbonLarge('chart', 'layout', '插入图表')}</div>`)}
        ${ribbonGroup('插图', `<div class="ribbon-button-row">${ribbonLarge('image', 'image', '图片')}</div>`)}
        ${ribbonGroup('链接', `<div class="ribbon-button-row">${ribbonLarge('link', 'link', '链接')}</div>`)}
        ${ribbonGroup('批注', `<div class="ribbon-button-row">${ribbonLarge('comment', 'comment', '批注')}</div>`)}
        ${ribbonGroup('数据工具', `<div class="ribbon-button-row">${ribbonLarge('conditional', 'palette', '条件格式')}${ribbonLarge('validation', 'validation', '数据验证')}${ribbonLarge('cell-style', 'grid', '单元格样式')}</div>`)}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-page ${activePanel === 'page' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('页面设置', `<div class="ribbon-button-column"><div class="ribbon-button-row"><button type="button" class="${sheet.page.orientation === 'portrait' ? 'is-selected' : ''}" data-page-orientation="portrait">纵向</button><button type="button" class="${sheet.page.orientation === 'landscape' ? 'is-selected' : ''}" data-page-orientation="landscape">横向</button><select data-page-paper aria-label="纸张">${['A4','A3','Letter'].map((paper) => `<option value="${paper}" ${sheet.page.paper === paper ? 'selected' : ''}>${paper}</option>`).join('')}</select></div><select data-page-margins aria-label="页边距">${[['narrow','窄'],['normal','普通'],['wide','宽']].map(([value, label]) => `<option value="${value}" ${sheet.page.margins === value ? 'selected' : ''}>${label}页边距</option>`).join('')}</select></div>`, 'view-group')}
        ${ribbonGroup('工作表选项', `<div class="ribbon-button-column"><button type="button" class="${sheet.page.printGridlines ? 'is-selected' : ''}" data-page-toggle="printGridlines">打印网格线</button><button type="button" class="${sheet.page.printHeadings ? 'is-selected' : ''}" data-page-toggle="printHeadings">打印行列标题</button></div>`, 'view-group')}
        ${ribbonGroup('打印区域', `<div class="ribbon-button-column">${ribbonLarge('print-area', 'border', '设置打印区域')}<button type="button" data-sheet-action="clear-print-area">取消打印区域</button></div>`)}
        ${ribbonGroup('打印标题', `<div class="ribbon-button-column"><button type="button" data-sheet-action="print-titles-row">顶端标题行</button><button type="button" data-sheet-action="print-titles-column">左侧标题列</button><button type="button" data-sheet-action="clear-print-titles">清除标题</button></div>`, 'view-group')}
        ${ribbonGroup('打印', `<div class="ribbon-button-row">${ribbonLarge('print-preview', 'page', '打印预览')}<button type="button" class="ribbon-large" data-action="print">${icon('print', 20)}<span>打印</span></button></div>`)}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-formula ${activePanel === 'formula' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('函数库', `<div class="ribbon-button-row">${ribbonLarge('function-library', 'font', '函数库')}</div>`)}
        ${ribbonGroup('常用函数', `<div class="ribbon-button-row">${ribbonLarge('sum', 'plus', '求和')}${ribbonLarge('average', 'minus', '平均')}${ribbonLarge('count', 'ordered', '计数')}${ribbonLarge('min', 'arrow', '最小值')}${ribbonLarge('max', 'arrow', '最大值')}</div>`)}
        ${ribbonGroup('公式审核', `<div class="ribbon-button-column"><button type="button" data-sheet-action="error-check">${icon('validation', 15)}检查错误</button><button type="button" data-sheet-action="formula-help">公式示例</button></div>`, 'view-group')}
        ${ribbonGroup('AI 公式', `<div class="ribbon-button-row">${ribbonLarge('ai-formula', 'spark', 'AI 写公式')}</div>`)}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-data ${activePanel === 'data' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('获取数据', `<div class="ribbon-button-row">${ribbonLarge('open-data', 'folder', '打开数据文件')}</div>`)}
        ${ribbonGroup('排序和筛选', `<div class="ribbon-button-column"><div class="ribbon-button-row"><button type="button" data-sort="asc">${icon('sort', 16)}升序</button><button type="button" data-sort="desc">${icon('sort', 16)}降序</button><button type="button" data-sheet-action="multi-sort">多列排序</button><button type="button" data-sheet-action="filter">${icon('filter', 16)}筛选</button></div><div class="ribbon-button-row"><button type="button" data-sheet-action="advanced-filter">高级筛选</button><button type="button" data-sheet-action="reapply-filter">重新应用</button><button type="button" data-sheet-action="clear-filter">全部显示</button></div></div>`, 'data-sort-group')}
        ${ribbonGroup('数据工具', `<div class="ribbon-button-row">${ribbonLarge('duplicates', 'duplicate', '删除重复项')}${ribbonLarge('validation', 'validation', '数据验证')}${ribbonLarge('ai-organize', 'spark', 'AI 整理数据')}</div>`)}
        ${ribbonGroup('分析', `<div class="ribbon-button-row">${ribbonLarge('chart', 'layout', '图表')}${ribbonLarge('ai-conditional', 'palette', 'AI 条件格式')}</div>`)}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-review ${activePanel === 'review' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('批注', `<div class="ribbon-button-row">${ribbonLarge('comment', 'comment', '新建/编辑批注')}${ribbonLarge('delete-comment', 'trash', '删除批注')}</div>`)}
        ${ribbonGroup('公式检查', `<div class="ribbon-button-row">${ribbonLarge('error-check', 'validation', '检查公式错误')}${ribbonLarge('ai-check', 'spark', 'AI 检查数据')}</div>`)}
        ${ribbonGroup('工作簿信息', `<div class="ribbon-tool-info"><strong>${sheet.rows} × ${sheet.cols}</strong><span>${Object.keys(sheet.cells).length} 个已用单元格</span><span>${Object.keys(sheet.comments).length} 条批注</span></div>`)}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-view ${activePanel === 'view' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('工作簿视图', `<div class="ribbon-button-column"><button type="button" data-sheet-action="normal-view">普通视图</button><button type="button" data-sheet-action="print-preview">页面布局</button></div>`, 'view-group')}
        ${ribbonGroup('显示', `<div class="ribbon-button-column"><button type="button" class="${sheet.gridlines !== false ? 'is-selected' : ''}" data-sheet-action="gridlines">网格线</button><button type="button" class="${sheet.showHeadings !== false ? 'is-selected' : ''}" data-sheet-action="headings">行列标题</button></div>`, 'view-group')}
        ${ribbonGroup('冻结窗格', `<div class="ribbon-button-column"><div class="ribbon-button-row"><button type="button" data-freeze="row">冻结首行</button><button type="button" data-freeze="col">冻结首列</button></div><div class="ribbon-button-row"><button type="button" data-freeze="current">当前窗格</button><button type="button" data-freeze="none">取消冻结</button></div></div>`, 'view-group')}
        ${ribbonGroup('显示比例', `<div class="ribbon-button-row"><button type="button" data-zoom="out">−</button><span class="ribbon-zoom-label" data-zoom-label>${state.zoom}%</span><button type="button" data-zoom="in">＋</button><button type="button" data-zoom="reset">100%</button></div>`)}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-tools ${activePanel === 'tools' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('公式辅助', `<div class="ribbon-button-column"><button type="button" data-sheet-action="formula-help">公式示例</button><button type="button" data-sheet-action="error-check">检查公式错误</button></div>`, 'view-group')}
        ${ribbonGroup('工作表', `<div class="ribbon-button-column"><div class="ribbon-button-row"><button type="button" data-sheet-action="new-sheet">新建</button><button type="button" data-sheet-action="rename-sheet">重命名</button></div><div class="ribbon-button-row"><button type="button" data-sheet-action="duplicate-sheet">复制</button><button type="button" data-sheet-action="delete-sheet">删除</button></div></div>`, 'view-group')}
        ${ribbonGroup('文件', `<div class="ribbon-button-column"><button type="button" data-sheet-action="save-workbook">${icon('save', 15)}保存工作簿</button><button type="button" data-sheet-action="export-workbook-csv">${icon('download', 15)}导出 CSV</button></div>`, 'view-group')}
        ${ribbonGroup('选项', `<div class="ribbon-button-row"><button type="button" data-sheet-action="open-settings">${icon('settings', 16)}AI 模型设置</button></div>`)}
      </div>
      <div class="ribbon sheet-ribbon sheet-panel-advanced ${activePanel === 'advanced' ? '' : 'ribbon-hidden'}">
        ${ribbonGroup('AI 助手', `<div class="ribbon-button-row">${ribbonLarge('ai-chat', 'spark', 'AI 对话')}${ribbonLarge('ai-formula', 'font', 'AI 写公式')}${ribbonLarge('ai-organize', 'table', 'AI 整理表')}</div>`, 'advanced-ai-group')}
        ${ribbonGroup('智能处理', `<div class="ribbon-button-row">${ribbonLarge('ai-conditional', 'palette', 'AI 条件格式')}${ribbonLarge('ai-check', 'validation', 'AI 检查数据')}${ribbonLarge('ai-summary', 'comment', 'AI 数据摘要')}</div>`, 'advanced-ai-group')}
        ${ribbonGroup('模型', `<div class="ribbon-button-column"><button type="button" data-sheet-action="open-settings">${icon('settings', 15)}AI 模型设置</button><button type="button" data-sheet-action="ai-chat">管理 AI 会话</button></div>`, 'view-group')}
        <div class="ribbon-tool-note"><strong>使用你自己的模型</strong><span>在设置中配置后直接使用；AI 只操作当前文档，不会自动保存。</span></div>
      </div>
      <div class="formula-bar"><span class="name-box" data-cell-reference title="${selection}">${selection}</span><span class="formula-mark">ƒx</span><input data-formula-input value="${escapeHtml(sheet.cells[selectedReference] ?? '')}" aria-label="公式栏" placeholder="输入值，或以 = 开头输入公式"/><span class="formula-hint">Enter 确认</span></div>
      ${state.loading ? '<div class="loading-note sheet-loading">正在解析工作簿…</div>' : renderGrid()}
      ${state.charts.length ? `<div class="sheet-chart-strip">${state.charts.map((chart, index) => `<div class="sheet-chart-card">${chartSvg(chart)}<button data-remove-chart="${index}" title="移除图表">${icon('close', 14)}</button></div>`).join('')}</div>` : ''}
      <footer class="sheet-footer"><button data-sheet-add title="新建工作表">＋</button>${state.sheets.map((item, index) => `<button class="sheet-tab ${index === state.activeSheet ? 'is-active' : ''}" data-sheet-tab="${index}" title="双击重命名，右键更多操作">${escapeHtml(item.name)}</button>`).join('')}<span class="status-spacer"></span><span class="sheet-zoom-status" data-zoom-label>${state.zoom}%</span><button data-zoom="out" title="缩小">−</button><button data-zoom="in" title="放大">＋</button><span data-sheet-stats>就绪</span></footer>
    </section>`;
}

function workspaceSnapshot() {
  return JSON.stringify({ sheets: state.sheets, charts: state.charts, images: state.images || [] });
}

function restoreWorkspace(value) {
  const restored = JSON.parse(value);
  state.sheets = restored.sheets;
  if (restored.charts) state.charts = restored.charts;
  if (restored.images) state.images = restored.images;
}

function snapshot() {
  clearTimeout(inputHistoryTimer);
  inputSnapshotPending = false;
  history.push(workspaceSnapshot());
  if (history.length > 60) history.shift();
  future = [];
}

function recordInput() {
  if (!inputSnapshotPending) {
    snapshot();
    inputSnapshotPending = true;
  }
  clearTimeout(inputHistoryTimer);
  inputHistoryTimer = setTimeout(() => { inputSnapshotPending = false; }, 800);
}

function focusSelectedCell() {
  const cell = document.querySelector(`.sheet-grid td[data-row="${state.selected.row}"][data-col="${state.selected.column}"]`);
  cell?.focus({ preventScroll: true });
  cell?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}

function undo() {
  clearTimeout(inputHistoryTimer);
  inputSnapshotPending = false;
  const previous = history.pop();
  if (!previous) return;
  future.push(workspaceSnapshot());
  restoreWorkspace(previous);
  state.activeSheet = Math.min(state.activeSheet, state.sheets.length - 1);
  clipboard = null;
  markDirty();
  window.jianzuoApp.render();
  focusSelectedCell();
}

function redo() {
  clearTimeout(inputHistoryTimer);
  inputSnapshotPending = false;
  const next = future.pop();
  if (!next) return;
  history.push(workspaceSnapshot());
  restoreWorkspace(next);
  state.activeSheet = Math.min(state.activeSheet, state.sheets.length - 1);
  clipboard = null;
  markDirty();
  window.jianzuoApp.render();
  focusSelectedCell();
}

function markDirty() {
  state.dirty = true;
  state.revision = (state.revision || 0) + 1;
  duplicateConditionalCache = new WeakMap();
  const status = document.querySelector('[data-save-status]');
  if (status) status.textContent = '有未保存的更改';
  window.jianzuoApp?.documentChanged?.();
}

function selectCell(row, column, { focus = false, extend = false, anchor = true } = {}) {
  commitFormulaEdit();
  const sheet = currentSheet();
  state.selected = { row: Math.max(0, Math.min(sheet.rows - 1, row)), column: Math.max(0, Math.min(sheet.cols - 1, column)) };
  if (anchor && !extend) state.selectionAnchor = { ...state.selected };
  state.selectionAnchor = {
    row: Math.max(0, Math.min(sheet.rows - 1, state.selectionAnchor.row)),
    column: Math.max(0, Math.min(sheet.cols - 1, state.selectionAnchor.column))
  };
  const bounds = selectionBounds();
  document.querySelectorAll('.sheet-grid td').forEach((cell) => {
    const cellRow = Number(cell.dataset.row);
    const cellColumn = Number(cell.dataset.col);
    cell.classList.toggle('in-selection', cellRow >= bounds.minRow && cellRow <= bounds.maxRow && cellColumn >= bounds.minColumn && cellColumn <= bounds.maxColumn);
    cell.classList.toggle('is-selected', cellRow === state.selected.row && cellColumn === state.selected.column);
  });
  const reference = cellName(state.selected.row, state.selected.column);
  const cell = document.querySelector(`.sheet-grid td[data-row="${state.selected.row}"][data-col="${state.selected.column}"]`);
  cell?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  const nameBox = document.querySelector('[data-cell-reference]');
  nameBox.textContent = selectionLabel();
  nameBox.title = selectionLabel();
  document.querySelector('[data-formula-input]').value = sheet.cells[reference] ?? '';
  document.querySelector('[data-cell-format]').value = sheet.styles[reference]?.format || 'general';
  updateStats();
  if (focus) cell?.focus({ preventScroll: true });
}

function selectRange(startRow, startColumn, endRow, endColumn) {
  const sheet = currentSheet();
  state.selectionAnchor = {
    row: Math.max(0, Math.min(sheet.rows - 1, startRow)),
    column: Math.max(0, Math.min(sheet.cols - 1, startColumn))
  };
  selectCell(endRow, endColumn, { anchor: false });
}

function selectAll() {
  const sheet = currentSheet();
  selectRange(0, 0, sheet.rows - 1, sheet.cols - 1);
}

function refreshFormulaCells() {
  document.querySelectorAll('.sheet-grid td').forEach((cell) => {
    const reference = cellName(Number(cell.dataset.row), Number(cell.dataset.col));
    if (typeof getRaw(reference) === 'string' && getRaw(reference).startsWith('=')) {
      const value = displayCell(Number(cell.dataset.row), Number(cell.dataset.col));
      cell.textContent = value;
      cell.classList.toggle('cell-error', value.startsWith('#'));
      cell.title = value.startsWith('#') ? value : '';
    }
  });
  updateStats();
}

function updateStats() {
  const references = selectionReferences();
  const values = references.map((reference) => {
    try { return getValue(reference); } catch { return ''; }
  });
  const numbers = values.filter((value) => value !== '' && value !== null && value !== undefined && Number.isFinite(Number(value))).map(Number);
  const element = document.querySelector('[data-sheet-stats]');
  if (!element) return;
  if (references.length > 1) {
    const sum = numbers.reduce((total, value) => total + value, 0);
    const average = numbers.length ? sum / numbers.length : 0;
    element.textContent = `已选 ${references.length} 格 · 数值 ${numbers.length} · 求和 ${sum.toLocaleString('zh-CN')} · 平均 ${average.toLocaleString('zh-CN')}`;
  } else {
    const reference = references[0];
    const value = values[0];
    element.textContent = value !== '' && Number.isFinite(Number(value)) ? `值 ${formatValue(reference, value)}` : '就绪';
  }
}

function applyStyle(patch) {
  snapshot();
  for (const reference of selectionReferences()) {
    currentSheet().styles[reference] = { ...(currentSheet().styles[reference] || {}), ...patch };
    const indices = referenceIndices(reference);
    const cell = document.querySelector(`.sheet-grid td[data-row="${indices.row}"][data-col="${indices.column}"]`);
    if (cell) {
      cell.style.cssText = cellStyle(reference);
      if (Object.hasOwn(patch, 'format')) cell.textContent = displayCell(indices.row, indices.column);
    }
  }
  markDirty();
}

function applyBorder(preset) {
  const bounds = selectionBounds();
  snapshot();
  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
      const reference = cellName(row, column);
      const style = { ...(currentSheet().styles[reference] || {}) };
      const border = { ...(style.border || {}) };
      for (const side of ['top', 'right', 'bottom', 'left']) {
        const edge = side === 'top' ? row === bounds.minRow : side === 'bottom' ? row === bounds.maxRow : side === 'left' ? column === bounds.minColumn : column === bounds.maxColumn;
        const enabled = preset === 'all' || (preset === 'outer' && edge) || (preset === 'bottom' && row === bounds.maxRow);
        border[side] = enabled ? { style: 'thin', color: '7A827B' } : { style: 'none', color: '7A827B' };
      }
      style.border = border;
      currentSheet().styles[reference] = style;
      const cell = document.querySelector(`.sheet-grid td[data-row="${row}"][data-col="${column}"]`);
      if (cell) cell.style.cssText = cellStyle(reference);
    }
  }
  markDirty();
}

function mergeSelection() {
  const bounds = selectionBounds();
  if (bounds.minRow === bounds.maxRow && bounds.minColumn === bounds.maxColumn) {
    toast('请先选择至少两个单元格');
    return;
  }
  const range = `${cellName(bounds.minRow, bounds.minColumn)}:${cellName(bounds.maxRow, bounds.maxColumn)}`;
  const sheet = currentSheet();
  if ((sheet.merges || []).some((merge) => {
    const other = rangeIndices(merge);
    return other && bounds.minRow <= other.maxRow && bounds.maxRow >= other.minRow && bounds.minColumn <= other.maxColumn && bounds.maxColumn >= other.minColumn;
  })) {
    toast('选区内已有合并单元格，请先取消合并');
    return;
  }
  snapshot();
  sheet.merges = [...(sheet.merges || []), range];
  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
      const reference = cellName(row, column);
      if (reference !== cellName(bounds.minRow, bounds.minColumn)) {
        delete sheet.cells[reference];
        delete sheet.styles[reference];
        delete sheet.comments[reference];
      }
    }
  }
  markDirty();
  window.jianzuoApp.render();
  focusSelectedCell();
}

function unmergeSelection() {
  const bounds = selectionBounds();
  const sheet = currentSheet();
  const merges = (sheet.merges || []).filter((merge) => {
    const other = rangeIndices(merge);
    return !(other && bounds.minRow <= other.maxRow && bounds.maxRow >= other.minRow && bounds.minColumn <= other.maxColumn && bounds.maxColumn >= other.minColumn);
  });
  if (merges.length === (sheet.merges || []).length) {
    toast('当前选区没有合并单元格');
    return;
  }
  snapshot();
  sheet.merges = merges;
  markDirty();
  window.jianzuoApp.render();
  focusSelectedCell();
}

function clearSelection(stylesOnly = false) {
  snapshot();
  for (const reference of selectionReferences()) {
    if (stylesOnly) delete currentSheet().styles[reference];
    else delete currentSheet().cells[reference];
  }
  markDirty();
  window.jianzuoApp.render();
}

function insertRows(position = state.selected.row) {
  const sheet = currentSheet();
  if (sheet.rows >= MAX_ROWS) return;
  snapshot();
  remapSheet(sheet, (row) => row >= position ? row + 1 : row, (column) => column);
  sheet.rows += 1;
  updateWorkbookFormulaReferences(sheet, { type: 'insert', axis: 'row', position, count: 1 });
  selectCell(position, state.selected.column);
  markDirty();
  window.jianzuoApp.render();
}

function insertColumns(position = state.selected.column) {
  const sheet = currentSheet();
  if (sheet.cols >= MAX_COLS) return;
  snapshot();
  remapSheet(sheet, (row) => row, (column) => column >= position ? column + 1 : column);
  sheet.cols += 1;
  updateWorkbookFormulaReferences(sheet, { type: 'insert', axis: 'column', position, count: 1 });
  selectCell(state.selected.row, position);
  markDirty();
  window.jianzuoApp.render();
}

function clipboardCellText(value) {
  const text = String(value ?? '');
  return /[\t\r\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function copySelection(cut = false) {
  commitFormulaEdit();
  const sheet = currentSheet();
  const bounds = selectionBounds();
  const rows = [];
  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    const values = [];
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
      const reference = cellName(row, column);
      let value;
      try { value = getValue(reference); } catch { value = `# ${getRaw(reference)}`; }
      values.push({ raw: sheet.cells[reference], value, style: sheet.styles[reference] ? JSON.parse(JSON.stringify(sheet.styles[reference])) : null, comment: sheet.comments[reference] || '', link: sheet.links[reference] || '' });
    }
    rows.push(values);
  }
  const text = rows.map((row) => row.map((cell) => clipboardCellText(cell.raw)).join('\t')).join('\r\n');
  clipboard = { cut, rows, bounds: { ...bounds }, sourceSheet: sheet, sourceCells: sheet.cells, text };
  if (navigator.clipboard?.writeText) clipboard.write = navigator.clipboard.writeText(text).catch(() => {});
}

function parseClipboardText(text) {
  const rows = [];
  let row = [];
  let value = '';
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];
    if (character === '"') {
      if (quoted && text[index + 1] === '"') { value += '"'; index += 1; }
      else quoted = !quoted;
    } else if (character === '\t' && !quoted) {
      row.push(value); value = '';
    } else if ((character === '\n' || character === '\r') && !quoted) {
      if (character === '\r' && text[index + 1] === '\n') index += 1;
      row.push(value); rows.push(row); row = []; value = '';
    } else value += character;
  }
  if (value || row.length) { row.push(value); rows.push(row); }
  return rows.length ? rows : [['']];
}

async function pasteSelection(requestedText = null, { mode = 'all', transpose = false } = {}) {
  commitFormulaEdit();
  const origin = state;
  const generation = documentGeneration;
  const doc = window.jianzuoApp.activeDoc;
  const sheet = currentSheet();
  const startRow = state.selected.row;
  const startColumn = state.selected.column;
  const copied = clipboard;
  let text = requestedText;
  if (text === null && navigator.clipboard?.readText) {
    try {
      await copied?.write;
      text = await navigator.clipboard.readText();
    } catch { /* Permission denied: keep the in-app clipboard as a fallback. */ }
  }
  if (!isCurrentDocument(origin, generation, doc) || currentSheet() !== sheet || clipboard !== copied
    || state.selected.row !== startRow || state.selected.column !== startColumn) return;
  const sameText = (value) => String(value).replace(/\r\n?/g, '\n');
  const internalRows = copied && (text === null || sameText(text) === sameText(copied.text)) ? copied.rows : null;
  if (copied && !internalRows) clipboard = null;
  if (text === null) text = copied?.text ?? '';
  if (!text && !internalRows) return;
  const moving = Boolean(internalRows && copied.cut && mode === 'all');
  const sourceSheet = copied?.sourceSheet;
  if (moving) {
    const unchanged = state.sheets.includes(sourceSheet) && sourceSheet.cells === copied.sourceCells
      && copied.rows.every((row, rowOffset) => row.every((cell, columnOffset) => {
      const reference = cellName(copied.bounds.minRow + rowOffset, copied.bounds.minColumn + columnOffset);
      return JSON.stringify([sourceSheet.cells[reference], sourceSheet.styles[reference] || null, sourceSheet.comments[reference] || '', sourceSheet.links[reference] || ''])
        === JSON.stringify([cell.raw, cell.style, cell.comment, cell.link]);
    }));
    if (!unchanged) {
      clipboard = null;
      toast('剪切来源已更改或删除，请重新剪切', 'error');
      return;
    }
  }
  let rows = text ? parseClipboardText(text) : [['']];
  let sourceStyles = internalRows;
  let sourceValues = internalRows;
  let sourceComments = internalRows ? internalRows.map((row) => row.map((cell) => cell.comment || '')) : null;
  let sourceLinks = internalRows ? internalRows.map((row) => row.map((cell) => cell.link || '')) : null;
  if (internalRows && mode !== 'formulas') {
    rows = internalRows.map((row) => row.map((cell) => mode === 'values' ? cell.value ?? '' : cell.raw ?? ''));
  }
  if (mode === 'formulas' && internalRows) rows = internalRows.map((row) => row.map((cell) => typeof cell.raw === 'string' && cell.raw.startsWith('=') ? cell.raw : ''));
  if (transpose) {
    rows = rows[0].map((_, column) => rows.map((row) => row[column] ?? ''));
    if (sourceStyles) sourceStyles = sourceStyles[0].map((_, column) => sourceStyles.map((row) => row[column] || null));
    if (sourceValues) sourceValues = sourceValues[0].map((_, column) => sourceValues.map((row) => row[column] || null));
    if (sourceComments) sourceComments = sourceComments[0].map((_, column) => sourceComments.map((row) => row[column] || ''));
    if (sourceLinks) sourceLinks = sourceLinks[0].map((_, column) => sourceLinks.map((row) => row[column] || ''));
  }
  const width = Math.max(...rows.map((row) => row.length));
  if (startRow + rows.length > MAX_ROWS || startColumn + width > MAX_COLS) {
    toast('粘贴区域超出表格范围', 'error');
    return;
  }
  snapshot();
  if (moving) {
    // Clear the original sheet before writing the detached copy, including when
    // source and destination overlap within the same worksheet.
    const source = copied.bounds;
    for (let row = source.minRow; row <= source.maxRow; row += 1) {
      for (let column = source.minColumn; column <= source.maxColumn; column += 1) {
        const reference = cellName(row, column);
        delete sourceSheet.cells[reference];
        delete sourceSheet.styles[reference];
        delete sourceSheet.comments[reference];
        delete sourceSheet.links[reference];
      }
    }
  }
  sheet.rows = Math.max(sheet.rows, startRow + rows.length);
  sheet.cols = Math.max(sheet.cols, startColumn + width);
  rows.forEach((row, rowOffset) => row.forEach((raw, columnOffset) => {
    const targetRow = startRow + rowOffset;
    const targetColumn = startColumn + columnOffset;
    const reference = cellName(targetRow, targetColumn);
    if (mode !== 'styles') {
      const value = mode === 'values' && sourceValues?.[rowOffset]?.[columnOffset] ? sourceValues[rowOffset][columnOffset].value : raw;
      const numeric = coerceCellValue(value);
      if (numeric === '' || numeric === null || numeric === undefined) delete sheet.cells[reference]; else sheet.cells[reference] = numeric;
    }
    if (mode === 'all' || mode === 'styles') {
      const style = sourceStyles?.[rowOffset]?.[columnOffset]?.style;
      if (style) sheet.styles[reference] = JSON.parse(JSON.stringify(style)); else if (sourceStyles) delete sheet.styles[reference];
    }
    if (mode === 'all' && sourceComments) {
      const comment = sourceComments[rowOffset]?.[columnOffset];
      if (comment) sheet.comments[reference] = comment; else delete sheet.comments[reference];
      const link = sourceLinks[rowOffset]?.[columnOffset];
      if (link) sheet.links[reference] = link; else delete sheet.links[reference];
    }
    const cell = document.querySelector(`.sheet-grid td[data-row="${targetRow}"][data-col="${targetColumn}"]`);
    if (cell) {
      cell.textContent = displayCell(targetRow, targetColumn);
      cell.style.cssText = cellStyle(reference);
    }
  }));
  clipboard = null;
  selectRange(startRow, startColumn, startRow + rows.length - 1, startColumn + width - 1);
  markDirty();
  window.jianzuoApp.render();
}

function selectionSummary(kind) {
  const bounds = selectionBounds();
  const sheet = currentSheet();
  const column = state.selected.column;
  const start = cellName(bounds.minRow, bounds.minColumn);
  const end = cellName(bounds.maxRow, bounds.maxColumn);
  if (bounds.maxRow >= MAX_ROWS - 1) {
    toast('表格已到最后一行，无法在下方写入汇总', 'error');
    return;
  }
  snapshot();
  if (bounds.maxRow + 1 >= sheet.rows) sheet.rows += 1;
  const resultRow = bounds.maxRow + 1;
  const reference = cellName(resultRow, column);
  sheet.cells[reference] = `=${kind}(${start}:${end})`;
  sheet.styles[reference] = { bold: true, fill: 'E7EEE8' };
  selectCell(resultRow, column);
  markDirty();
  window.jianzuoApp.render();
}

function closeSheetDialog() {
  document.querySelector('.sheet-modal')?.remove();
  document.querySelector('.sheet-popover')?.remove();
}

function openSheetDialog({ title, content, submit = '确定', onSubmit, onSelect, wide = false }) {
  closeSheetDialog();
  const overlay = document.createElement('div');
  overlay.className = `sheet-modal${wide ? ' sheet-modal-wide' : ''}`;
  overlay.innerHTML = `<form><header><div><span class="eyebrow">JIANZUO SHEETS</span><h2>${escapeHtml(title)}</h2></div><button type="button" data-close-sheet-dialog>${icon('close', 18)}</button></header><div class="sheet-dialog-body">${content}</div><footer><span>所有更改仅保存在本机</span><button type="button" class="button button-ghost" data-close-sheet-dialog>取消</button>${submit ? `<button type="submit" class="button button-primary">${escapeHtml(submit)}</button>` : ''}</footer></form>`;
  document.body.append(overlay);
  const form = overlay.querySelector('form');
  overlay.querySelectorAll('[data-close-sheet-dialog]').forEach((button) => button.addEventListener('click', closeSheetDialog));
  overlay.addEventListener('mousedown', (event) => { if (event.target === overlay) closeSheetDialog(); });
  overlay.addEventListener('click', (event) => {
    const button = event.target.closest('[data-sheet-choice]');
    if (button && onSelect) onSelect(button.dataset.sheetChoice, new FormData(form), closeSheetDialog);
  });
  form.addEventListener('submit', (event) => {
    event.preventDefault();
    onSubmit?.(new FormData(form), closeSheetDialog);
  });
  requestAnimationFrame(() => form.querySelector('input, select, textarea, button')?.focus());
  return form;
}

function openFindReplace() {
  openSheetDialog({
    title: '查找与替换',
    content: `<label>查找内容<input name="find" required placeholder="输入要查找的文字或数字"/></label><label>替换为<input name="replace" placeholder="留空则替换为空"/></label><label class="sheet-check"><input type="checkbox" name="case"/>区分大小写</label><label class="sheet-check"><input type="checkbox" name="formulas"/>同时搜索公式</label>`,
    submit: '全部替换',
    onSubmit: (data, close) => {
      const find = String(data.get('find') || '');
      if (!find) return;
      const replacement = String(data.get('replace') || '');
      const caseSensitive = data.has('case');
      const formulas = data.has('formulas');
      let count = 0;
      snapshot();
      for (const [reference, raw] of Object.entries(currentSheet().cells)) {
        if (typeof raw !== 'string' || (!formulas && raw.startsWith('='))) continue;
        const source = caseSensitive ? raw : raw.toLowerCase();
        const target = caseSensitive ? find : find.toLowerCase();
        let replaced = '';
        let cursor = 0;
        while (source.includes(target, cursor)) {
          const index = source.indexOf(target, cursor);
          replaced += raw.slice(cursor, index) + replacement;
          cursor = index + target.length;
          count += 1;
        }
        if (replaced || cursor) currentSheet().cells[reference] = coerceCellValue(replaced + raw.slice(cursor));
      }
      close();
      markDirty();
      window.jianzuoApp.render();
      toast(count ? `已替换 ${count} 处` : '没有找到匹配内容');
    }
  });
}

function openPasteSpecial() {
  openSheetDialog({
    title: '选择性粘贴',
    submit: '',
    content: `<div class="sheet-choice-grid"><button type="button" data-sheet-choice="all">全部<small>内容与格式</small></button><button type="button" data-sheet-choice="values">值<small>仅计算结果</small></button><button type="button" data-sheet-choice="formulas">公式<small>仅公式</small></button><button type="button" data-sheet-choice="styles">格式<small>仅样式</small></button><button type="button" data-sheet-choice="transpose">转置<small>行列互换</small></button></div>`,
    onSelect: (mode, _data, close) => {
      close();
      pasteSelection(null, mode === 'transpose' ? { transpose: true } : { mode });
    }
  });
}

function filterRange(sheet) {
  const last = Object.keys(sheet.cells || {}).reduce((result, reference) => {
    const indices = referenceIndices(reference);
    return indices ? { row: Math.max(result.row, indices.row), column: Math.max(result.column, indices.column) } : result;
  }, { row: 0, column: 0 });
  return `${cellName(0, 0)}:${cellName(Math.max(1, last.row), Math.max(1, last.column))}`;
}

function normalizeFilter(sheet) {
  if (!sheet.filter) return null;
  if (sheet.filter.columns) {
    sheet.filter.hiddenRows = Array.isArray(sheet.filter.hiddenRows) ? sheet.filter.hiddenRows : [];
    return sheet.filter;
  }
  if (Number.isInteger(sheet.filter.column)) {
    sheet.filter = {
      range: filterRange(sheet),
      columns: { [String(sheet.filter.column)]: { kind: 'values', values: sheet.filter.values || [] } },
      hiddenRows: sheet.filter.hiddenRows || []
    };
    return sheet.filter;
  }
  return null;
}

function ensureFilter(sheet) {
  const filter = normalizeFilter(sheet);
  if (filter) {
    if (!filter.range) filter.range = filterRange(sheet);
    return filter;
  }
  sheet.filter = { range: filterRange(sheet), columns: {}, hiddenRows: [] };
  return sheet.filter;
}

function filterCellColor(sheet, row, column, value) {
  const reference = cellName(row, column);
  const conditional = conditionalFormat(reference, value, sheet);
  return conditional.fill || String(sheet.styles[reference]?.fill || '').replace('#', '').toUpperCase();
}

function collectFilterItems(sheet, column) {
  const values = new Map();
  for (let row = 1; row < sheet.rows; row += 1) {
    const value = String(displaySheetCell(sheet, row, column));
    const current = values.get(value) || { value, count: 0, color: filterCellColor(sheet, row, column, value) };
    current.count += 1;
    values.set(value, current);
  }
  return [...values.values()];
}

function collectFilterColors(sheet, column) {
  const colors = new Map();
  for (let row = 1; row < sheet.rows; row += 1) {
    const value = String(displaySheetCell(sheet, row, column));
    const color = filterCellColor(sheet, row, column, value);
    const current = colors.get(color) || { color, count: 0, values: new Set() };
    current.count += 1;
    current.values.add(value);
    colors.set(color, current);
  }
  return [...colors.values()].map((item) => ({ ...item, values: [...item.values] })).sort((a, b) => a.color.localeCompare(b.color));
}

function detectFilterType(items) {
  const values = items.map((item) => item.value).filter((value) => value !== '');
  if (values.length && values.every((value) => value.trim() !== '' && Number.isFinite(Number(value)))) return 'number';
  if (values.length && values.every((value) => /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(value) && Number.isFinite(Date.parse(value)))) return 'date';
  return 'text';
}

function filterOperators(type) {
  if (type === 'number') return [['greater', '大于'], ['less', '小于'], ['greaterOrEqual', '大于等于'], ['lessOrEqual', '小于等于'], ['equal', '等于'], ['notEqual', '不等于'], ['between', '介于'], ['outside', '不介于']];
  if (type === 'date') return [['before', '早于'], ['after', '晚于'], ['equal', '等于'], ['between', '介于'], ['outside', '不介于']];
  return [['contains', '包含'], ['notContains', '不包含'], ['equal', '等于'], ['notEqual', '不等于'], ['begins', '开头是'], ['ends', '结尾是'], ['blank', '空白'], ['notBlank', '非空白']];
}

function defaultFilterOperator(type) {
  return type === 'number' ? 'greater' : type === 'date' ? 'after' : 'contains';
}

function filterConditionMatches(value, rule) {
  if (rule.conditions?.length) {
    const matches = (condition) => filterConditionMatches(value, { ...condition, dataType: rule.dataType });
    return rule.conjunction === 'and' ? rule.conditions.every(matches) : rule.conditions.some(matches);
  }
  const text = String(value ?? '');
  const trimmed = text.trim();
  const operator = rule.operator;
  if (operator === 'blank') return trimmed === '';
  if (operator === 'notBlank') return trimmed !== '';
  if (rule.dataType === 'text') {
    const source = text.toLowerCase();
    const target = String(rule.value ?? '').toLowerCase();
    if (operator === 'contains') return source.includes(target);
    if (operator === 'notContains') return !source.includes(target);
    if (operator === 'begins') return source.startsWith(target);
    if (operator === 'ends') return source.endsWith(target);
    if (operator === 'equal') return source === target;
    if (operator === 'notEqual') return source !== target;
    return false;
  }
  if (rule.dataType === 'date') {
    const current = Date.parse(trimmed);
    const target = Date.parse(String(rule.value ?? ''));
    const second = Date.parse(String(rule.value2 ?? ''));
    if (!Number.isFinite(current) || !Number.isFinite(target)) return false;
    if (operator === 'before' || operator === 'less') return current < target;
    if (operator === 'after' || operator === 'greater') return current > target;
    if (operator === 'greaterOrEqual') return current >= target;
    if (operator === 'lessOrEqual') return current <= target;
    if (operator === 'equal') return current === target;
    if (operator === 'notEqual') return current !== target;
    if (operator === 'between') return Number.isFinite(second) && current >= target && current <= second;
    if (operator === 'outside') return Number.isFinite(second) && (current < target || current > second);
    return false;
  }
  const current = Number(trimmed);
  const target = Number(rule.value);
  const second = Number(rule.value2);
  if (trimmed === '' || !Number.isFinite(current) || !Number.isFinite(target)) return false;
  if (operator === 'greater') return current > target;
  if (operator === 'less') return current < target;
  if (operator === 'greaterOrEqual') return current >= target;
  if (operator === 'lessOrEqual') return current <= target;
  if (operator === 'equal') return current === target;
  if (operator === 'notEqual') return current !== target;
  if (operator === 'between') return Number.isFinite(second) && current >= target && current <= second;
  if (operator === 'outside') return Number.isFinite(second) && (current < target || current > second);
  return false;
}

function filterRuleMatches(sheet, row, column, rule) {
  const value = String(displaySheetCell(sheet, row, column));
  if (rule.kind === 'values') return (rule.values || []).includes(value);
  if (rule.kind === 'color') return (rule.colors || []).includes(filterCellColor(sheet, row, column, value));
  if (rule.kind === 'condition') return filterConditionMatches(value, rule);
  return true;
}

function reapplyFilters(sheet) {
  const filter = normalizeFilter(sheet);
  if (!filter) return [];
  const rules = Object.entries(filter.columns || {});
  const bounds = rangeIndices(filter.range || filterRange(sheet));
  const firstRow = Math.max(1, bounds?.minRow ?? 1);
  const lastRow = Math.min(sheet.rows - 1, bounds?.maxRow ?? sheet.rows - 1);
  const hiddenRows = [];
  for (let row = firstRow; row <= lastRow; row += 1) {
    if (rules.some(([column, rule]) => {
      const columnIndex = Number(column);
      return columnIndex >= (bounds?.minColumn ?? 0) && columnIndex <= (bounds?.maxColumn ?? sheet.cols - 1) && !filterRuleMatches(sheet, row, columnIndex, rule);
    })) hiddenRows.push(row);
  }
  filter.hiddenRows = hiddenRows;
  return hiddenRows;
}

function applyFilterRule(column, rule) {
  snapshot();
  const sheet = currentSheet();
  const filter = ensureFilter(sheet);
  if (rule) filter.columns[String(column)] = rule;
  else delete filter.columns[String(column)];
  const hiddenRows = reapplyFilters(sheet);
  markDirty();
  window.jianzuoApp.render();
  toast(rule ? `已筛选，显示 ${sheet.rows - 1 - hiddenRows.length} 行` : `已清除 ${String.fromCharCode(65 + column)} 列筛选`);
}

function clearColumnFilter(column) {
  if (!currentSheet().filter?.columns?.[String(column)]) { toast('当前列没有筛选'); return; }
  applyFilterRule(column, null);
}

function clearAllFilters() {
  const sheet = currentSheet();
  if (!sheet.filter) { toast('当前没有筛选'); return; }
  snapshot();
  sheet.filter = null;
  markDirty();
  window.jianzuoApp.render();
  toast('已全部显示');
}

function reapplyCurrentFilters() {
  const sheet = currentSheet();
  if (!sheet.filter) { toast('当前没有筛选'); return; }
  snapshot();
  const hiddenRows = reapplyFilters(sheet);
  markDirty();
  window.jianzuoApp.render();
  toast(`已重新应用筛选，显示 ${sheet.rows - 1 - hiddenRows.length} 行`);
}

function placeFilterPopover(popover, anchor) {
  document.body.append(popover);
  const rect = anchor.getBoundingClientRect();
  const left = Math.max(8, Math.min(rect.left, window.innerWidth - popover.offsetWidth - 8));
  const top = rect.bottom + popover.offsetHeight + 8 > window.innerHeight ? Math.max(8, rect.top - popover.offsetHeight - 4) : rect.bottom + 4;
  popover.style.left = `${left}px`;
  popover.style.top = `${top}px`;
}

function openFilterMenu(anchor) {
  closeSheetDialog();
  const menu = document.createElement('div');
  menu.className = 'sheet-popover filter-menu-popover';
  menu.innerHTML = `<button type="button" data-filter-menu="filter">${icon('filter', 15)}筛选当前列<span>Ctrl+Shift+L</span></button><button type="button" data-filter-menu="advanced">高级筛选…</button><hr><button type="button" data-filter-menu="reapply">重新应用</button><button type="button" data-filter-menu="show-all">全部显示</button>`;
  placeFilterPopover(menu, anchor);
  menu.addEventListener('click', (event) => {
    const command = event.target.closest('[data-filter-menu]')?.dataset.filterMenu;
    if (!command) return;
    closeSheetDialog();
    if (command === 'filter') {
      const sheet = currentSheet();
      ensureFilter(sheet);
      window.jianzuoApp.render();
      const target = document.querySelector(`[data-filter-column="${state.selected.column}"]`) || anchor;
      openFilterPopover(state.selected.column, target);
    }
    if (command === 'advanced') openAdvancedFilter();
    if (command === 'reapply') reapplyCurrentFilters();
    if (command === 'show-all') clearAllFilters();
  });
}

function advancedFilterRow(prefix, sheet, selectedColumn) {
  const columns = Array.from({ length: sheet.cols }, (_, column) => `<option value="${column}" ${column === selectedColumn ? 'selected' : ''}>${String.fromCharCode(65 + column)} 列</option>`).join('');
  const operators = filterOperators('text').map(([value, label]) => `<option value="${value}">${label}</option>`).join('');
  return `<div class="advanced-filter-row" data-advanced-row="${prefix}"><select name="${prefix}Column" aria-label="筛选列">${columns}</select><select name="${prefix}Type" aria-label="筛选类型"><option value="text">文本</option><option value="number">数值</option><option value="date">日期</option></select><select name="${prefix}Operator" aria-label="筛选条件">${operators}</select><input name="${prefix}Value" placeholder="条件值"/><input name="${prefix}Value2" placeholder="第二条件值" hidden/></div>`;
}

function openAdvancedFilter() {
  const sheet = currentSheet();
  const form = openSheetDialog({
    title: '高级筛选',
    wide: true,
    content: `<p class="sheet-dialog-tip">同时满足以下条件，留空的条件行不会应用。</p>${advancedFilterRow('first', sheet, state.selected.column)}${advancedFilterRow('second', sheet, Math.min(sheet.cols - 1, state.selected.column + 1))}`,
    submit: '应用筛选',
    onSubmit: (data, close) => {
      const rules = [];
      for (const prefix of ['first', 'second']) {
        const operator = String(data.get(`${prefix}Operator`) || '');
        const value = String(data.get(`${prefix}Value`) || '').trim();
        if (!['blank', 'notBlank'].includes(operator) && !value) continue;
        rules.push({ column: Number(data.get(`${prefix}Column`)), rule: { kind: 'condition', dataType: String(data.get(`${prefix}Type`)), operator, value, value2: String(data.get(`${prefix}Value2`) || '').trim() } });
      }
      if (!rules.length) { toast('请至少输入一个有效条件', 'error'); return; }
      if (new Set(rules.map((item) => item.column)).size !== rules.length) { toast('请为不同条件选择不同列', 'error'); return; }
      snapshot();
      const filter = ensureFilter(currentSheet());
      rules.forEach(({ column, rule }) => { filter.columns[String(column)] = rule; });
      const hiddenRows = reapplyFilters(currentSheet());
      close();
      markDirty();
      window.jianzuoApp.render();
      toast(`高级筛选已应用，显示 ${sheet.rows - 1 - hiddenRows.length} 行`);
    }
  });
  form.querySelectorAll('[data-advanced-row]').forEach((row) => {
    const prefix = row.dataset.advancedRow;
    const type = row.querySelector(`[name="${prefix}Type"]`);
    const operator = row.querySelector(`[name="${prefix}Operator"]`);
    const value = row.querySelector(`[name="${prefix}Value"]`);
    const value2 = row.querySelector(`[name="${prefix}Value2"]`);
    const renderOperators = () => {
      const options = filterOperators(type.value);
      if (!options.some(([option]) => option === operator.value)) operator.innerHTML = options.map(([option, label]) => `<option value="${option}">${label}</option>`).join('');
      else operator.innerHTML = options.map(([option, label]) => `<option value="${option}" ${option === operator.value ? 'selected' : ''}>${label}</option>`).join('');
      value.hidden = ['blank', 'notBlank'].includes(operator.value);
      value2.hidden = !['between', 'outside'].includes(operator.value);
    };
    type.addEventListener('change', renderOperators);
    operator.addEventListener('change', renderOperators);
    renderOperators();
  });
}

function openColumnFilter(column, anchor) {
  ensureFilter(currentSheet());
  window.jianzuoApp.render();
  const target = document.querySelector(`[data-filter-column="${column}"]`) || anchor;
  openFilterPopover(column, target);
}

function openFilterPopover(column, anchor) {
  closeSheetDialog();
  const sheet = currentSheet();
  const filter = ensureFilter(sheet);
  const items = collectFilterItems(sheet, column);
  const colors = collectFilterColors(sheet, column);
  const existing = filter.columns[String(column)];
  const detectedType = detectFilterType(items);
  const selected = new Set(existing?.kind === 'values' ? existing.values : items.map((item) => item.value));
  const selectedColors = new Set(existing?.kind === 'color' ? existing.colors : []);
  const ui = { tab: 'content', sort: 'nameAsc', query: '', type: existing?.kind === 'condition' ? existing.dataType : detectedType, operator: existing?.kind === 'condition' ? existing.operator : defaultFilterOperator(detectedType) };
  const popover = document.createElement('div');
  popover.className = 'sheet-popover filter-popover';
  popover.innerHTML = `<header><strong>筛选 ${String.fromCharCode(65 + column)} 列</strong><button type="button" data-close-sheet-popover title="关闭">${icon('close', 15)}</button></header><div class="filter-tabs"><button type="button" data-filter-tab="content" class="is-active">按内容</button><button type="button" data-filter-tab="color">按颜色</button></div><div data-filter-panel="content"><label class="sheet-search"><input type="search" placeholder="搜索值" data-filter-search/></label><div class="filter-quick-actions"><button type="button" data-filter-select="all">全选 (${items.length})</button><button type="button" data-filter-select="invert">反选</button><button type="button" data-filter-select="duplicate">重复项</button><button type="button" data-filter-select="unique">唯一项</button></div><div class="filter-sort-row"><span data-filter-selection-count></span><div><button type="button" data-filter-sort="nameAsc" class="is-active">名称 ↑</button><button type="button" data-filter-sort="nameDesc">名称 ↓</button><button type="button" data-filter-sort="countAsc">计数 ↑</button><button type="button" data-filter-sort="countDesc">计数 ↓</button></div></div><div class="filter-condition"><select data-filter-condition-type aria-label="筛选类型"><option value="text">文本筛选</option><option value="number">数值筛选</option><option value="date">日期筛选</option></select><select data-filter-condition-operator aria-label="筛选条件"></select><input data-filter-condition-value placeholder="条件值" value="${escapeHtml(existing?.kind === 'condition' ? existing.value : '')}"/><input data-filter-condition-value2 placeholder="第二条件值" value="${escapeHtml(existing?.kind === 'condition' ? existing.value2 : '')}"/><button type="button" data-filter-condition-apply>应用条件</button></div><div class="filter-values" data-filter-list></div></div><div data-filter-panel="color" hidden><p class="filter-panel-hint">按单元格填充颜色筛选</p><div class="filter-values filter-color-values" data-filter-color-list></div><button type="button" class="button button-primary filter-color-apply" data-filter-color-apply>应用颜色筛选</button></div><footer><button type="button" class="button button-ghost" data-filter-clear>清除筛选</button><button type="button" class="button button-ghost" data-filter-show-all>全部显示</button><button type="button" class="button button-ghost" data-filter-cancel>取消</button><button type="button" class="button button-primary" data-filter-apply>应用筛选</button></footer>`;
  placeFilterPopover(popover, anchor);
  const list = popover.querySelector('[data-filter-list]');
  const colorList = popover.querySelector('[data-filter-color-list]');
  const selectionCount = popover.querySelector('[data-filter-selection-count]');
  const typeSelect = popover.querySelector('[data-filter-condition-type]');
  const operatorSelect = popover.querySelector('[data-filter-condition-operator]');
  const conditionValue = popover.querySelector('[data-filter-condition-value]');
  const conditionValue2 = popover.querySelector('[data-filter-condition-value2]');

  const renderOperators = () => {
    const options = filterOperators(ui.type);
    if (!options.some(([value]) => value === ui.operator)) ui.operator = defaultFilterOperator(ui.type);
    operatorSelect.innerHTML = options.map(([value, label]) => `<option value="${value}" ${value === ui.operator ? 'selected' : ''}>${label}</option>`).join('');
    const between = ['between', 'outside'].includes(ui.operator);
    const blank = ['blank', 'notBlank'].includes(ui.operator);
    conditionValue.hidden = blank;
    conditionValue2.hidden = !between;
  };
  const updateSelectionState = () => {
    const allChecked = selected.size === items.length;
    selectionCount.textContent = `已选 ${selected.size} / ${items.length}`;
    const master = list.querySelector('[data-filter-master]');
    if (master) {
      master.checked = allChecked;
      master.indeterminate = selected.size > 0 && !allChecked;
    }
  };
  const renderList = () => {
    const query = ui.query.toLowerCase();
    const visible = items.filter((item) => item.value.toLowerCase().includes(query));
    visible.sort((a, b) => {
      if (ui.sort === 'nameDesc') return b.value.localeCompare(a.value, 'zh-CN', { numeric: true });
      if (ui.sort === 'countAsc') return a.count - b.count || a.value.localeCompare(b.value, 'zh-CN', { numeric: true });
      if (ui.sort === 'countDesc') return b.count - a.count || a.value.localeCompare(b.value, 'zh-CN', { numeric: true });
      return a.value.localeCompare(b.value, 'zh-CN', { numeric: true });
    });
    const allChecked = selected.size === items.length;
    list.innerHTML = `<label class="filter-master"><input type="checkbox" data-filter-master ${allChecked ? 'checked' : ''}/><span>全选 (${items.length})</span></label>${visible.map((item) => `<label><input type="checkbox" value="${escapeHtml(item.value)}" data-filter-value ${selected.has(item.value) ? 'checked' : ''}/><span>${escapeHtml(item.value || '（空白）')}</span><small>(${item.count})</small></label>`).join('') || '<p class="filter-empty">没有匹配的值</p>'}`;
    updateSelectionState();
    popover.querySelectorAll('[data-filter-sort]').forEach((button) => button.classList.toggle('is-active', button.dataset.filterSort === ui.sort));
  };
  const renderColors = () => {
    colorList.innerHTML = colors.map((item) => `<label><input type="checkbox" value="${escapeHtml(item.color)}" data-filter-color ${selectedColors.has(item.color) ? 'checked' : ''}/><i class="filter-color-swatch" style="background:${item.color ? `#${item.color}` : 'transparent'}"></i><span>${item.color ? `#${item.color}` : '无填充'}</span><small>(${item.count})</small></label>`).join('') || '<p class="filter-empty">暂无可筛选颜色</p>';
  };
  const setTab = (tab) => {
    ui.tab = tab;
    popover.querySelectorAll('[data-filter-tab]').forEach((button) => button.classList.toggle('is-active', button.dataset.filterTab === tab));
    popover.querySelector('[data-filter-panel="content"]').hidden = tab !== 'content';
    popover.querySelector('[data-filter-panel="color"]').hidden = tab !== 'color';
  };

  typeSelect.value = ui.type;
  renderOperators();
  renderList();
  renderColors();
  popover.querySelector('[data-close-sheet-popover]').addEventListener('click', closeSheetDialog);
  popover.querySelector('[data-filter-search]').addEventListener('input', (event) => { ui.query = event.target.value; renderList(); });
  typeSelect.addEventListener('change', () => { ui.type = typeSelect.value; renderOperators(); });
  operatorSelect.addEventListener('change', () => { ui.operator = operatorSelect.value; renderOperators(); });
  list.addEventListener('change', (event) => {
    if (event.target.matches('[data-filter-master]')) {
      selected.clear();
      if (event.target.checked) items.forEach((item) => selected.add(item.value));
      renderList();
      return;
    }
    if (event.target.matches('[data-filter-value]')) {
      if (event.target.checked) selected.add(event.target.value); else selected.delete(event.target.value);
      updateSelectionState();
    }
  });
  popover.addEventListener('click', (event) => {
    const button = event.target.closest('button');
    if (!button) return;
    if (button.dataset.filterTab) { setTab(button.dataset.filterTab); return; }
    if (button.dataset.filterSort) { ui.sort = button.dataset.filterSort; renderList(); return; }
    if (button.dataset.filterSelect) {
      const command = button.dataset.filterSelect;
      if (command === 'all') items.forEach((item) => selected.add(item.value));
      if (command === 'invert') items.forEach((item) => selected.has(item.value) ? selected.delete(item.value) : selected.add(item.value));
      if (command === 'duplicate') { selected.clear(); items.filter((item) => item.count > 1).forEach((item) => selected.add(item.value)); }
      if (command === 'unique') { selected.clear(); items.filter((item) => item.count === 1).forEach((item) => selected.add(item.value)); }
      renderList();
      return;
    }
    if (button.hasAttribute('data-filter-condition-apply')) {
      if (['between', 'outside'].includes(ui.operator) && (!conditionValue.value.trim() || !conditionValue2.value.trim())) { toast('请输入两个条件值', 'error'); return; }
      if (!['blank', 'notBlank', 'between', 'outside'].includes(ui.operator) && !conditionValue.value.trim()) { toast('请输入条件值', 'error'); return; }
      closeSheetDialog();
      applyFilterRule(column, { kind: 'condition', dataType: ui.type, operator: ui.operator, value: conditionValue.value.trim(), value2: conditionValue2.value.trim() });
      return;
    }
    if (button.hasAttribute('data-filter-color-apply')) {
      const chosen = [...selectedColors];
      const values = colors.filter((item) => chosen.includes(item.color)).flatMap((item) => item.values);
      closeSheetDialog();
      applyFilterRule(column, { kind: 'color', colors: chosen, values });
      return;
    }
    if (button.hasAttribute('data-filter-clear')) { closeSheetDialog(); clearColumnFilter(column); return; }
    if (button.hasAttribute('data-filter-show-all')) { closeSheetDialog(); clearAllFilters(); return; }
    if (button.hasAttribute('data-filter-cancel')) { closeSheetDialog(); return; }
    if (button.hasAttribute('data-filter-apply')) {
      closeSheetDialog();
      applyFilterRule(column, { kind: 'values', values: [...selected] });
    }
  });
  colorList.addEventListener('change', (event) => {
    if (!event.target.matches('[data-filter-color]')) return;
    if (event.target.checked) selectedColors.add(event.target.value); else selectedColors.delete(event.target.value);
  });
}

function removeDuplicates() {
  const bounds = selectionBounds();
  const sheet = currentSheet();
  const seen = new Set();
  const remove = [];
  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    const key = Array.from({ length: bounds.maxColumn - bounds.minColumn + 1 }, (_, index) => String(getRaw(cellName(row, bounds.minColumn + index)))).join('\u0001');
    if (seen.has(key)) remove.push(row); else seen.add(key);
  }
  if (!remove.length) { toast('选区内没有重复行'); return; }
  snapshot();
  const removed = new Set(remove);
  const cells = {};
  const styles = {};
  const nextComments = { ...sheet.comments };
  const nextLinks = { ...sheet.links };
  const rowMap = new Map();
  let targetRow = bounds.minRow;
  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
      delete nextComments[cellName(row, column)];
      delete nextLinks[cellName(row, column)];
    }
    if (removed.has(row)) continue;
    rowMap.set(row, targetRow);
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
      const source = cellName(row, column);
      const target = cellName(targetRow, column);
      if (sheet.cells[source] !== undefined) cells[target] = sheet.cells[source];
      if (sheet.styles[source]) styles[target] = sheet.styles[source];
      if (sheet.comments[source]) nextComments[target] = sheet.comments[source];
      if (sheet.links[source]) nextLinks[target] = sheet.links[source];
    }
    targetRow += 1;
  }
  for (let row = targetRow; row <= bounds.maxRow; row += 1) {
    for (let column = bounds.minColumn; column <= bounds.maxColumn; column += 1) {
      delete sheet.cells[cellName(row, column)];
      delete sheet.styles[cellName(row, column)];
    }
  }
  Object.assign(sheet.cells, cells);
  Object.assign(sheet.styles, styles);
  sheet.comments = nextComments;
  sheet.links = nextLinks;
  state.images = (state.images || []).flatMap((image) => {
    if (image.sheet !== sheet.name || image.row < bounds.minRow || image.row > bounds.maxRow || image.col < bounds.minColumn || image.col > bounds.maxColumn) return [image];
    const row = rowMap.get(image.row);
    return row === undefined ? [] : [{ ...image, row }];
  });
  if (sheet.filter) reapplyFilters(sheet);
  markDirty();
  window.jianzuoApp.render();
  toast(`已删除 ${remove.length} 行重复项`);
}

function openConditionalDialog() {
  openSheetDialog({
    title: '条件格式',
    content: `<label>规则类型<select name="type"><option value="number">数值条件</option><option value="text">包含文本</option><option value="duplicate">重复值</option></select></label><label>运算符<select name="operator"><option value="greater">大于</option><option value="less">小于</option><option value="between">介于</option><option value="equal">等于</option><option value="notEqual">不等于</option></select></label><label>条件值<input name="value" placeholder="例如 80"/></label><label>第二条件值<input name="value2" placeholder="仅“介于”时使用"/></label><div class="sheet-color-fields"><label>填充颜色<input type="color" name="fill" value="#F4E8D4"/></label><label>文字颜色<input type="color" name="color" value="#173C34"/></label></div>`,
    submit: '应用到选区',
    onSubmit: (data, close) => {
      const type = String(data.get('type'));
      if (type !== 'duplicate' && !String(data.get('value') || '').trim()) { toast('请输入条件值', 'error'); return; }
      snapshot();
      currentSheet().conditionalFormats.push({
        range: selectionLabel(), type, operator: String(data.get('operator')), value: String(data.get('value') || ''),
        value2: String(data.get('value2') || ''), fill: String(data.get('fill') || '').replace('#', ''), color: String(data.get('color') || '').replace('#', '')
      });
      close();
      markDirty();
      window.jianzuoApp.render();
      toast('条件格式已应用');
    }
  });
}

function openValidationDialog() {
  openSheetDialog({
    title: '数据验证',
    content: `<label>验证类型<select name="type"><option value="list">下拉列表</option><option value="whole">整数</option><option value="decimal">小数</option><option value="textLength">文本长度</option></select></label><label>允许值（下拉列表用逗号分隔）<input name="values" placeholder="例如：是,否,待定"/></label><label>最小值<input name="min" type="number" value="0"/></label><label>最大值<input name="max" type="number" value="100"/></label>`,
    submit: '应用验证',
    onSubmit: (data, close) => {
      const type = String(data.get('type'));
      const values = String(data.get('values') || '').split(/[,，]/).map((value) => value.trim()).filter(Boolean);
      if (type === 'list' && !values.length) { toast('请输入至少一个下拉选项', 'error'); return; }
      snapshot();
      currentSheet().validations[selectionLabel()] = { type, values, min: Number(data.get('min')), max: Number(data.get('max')) };
      close();
      markDirty();
      window.jianzuoApp.render();
      toast('数据验证已应用');
    }
  });
}

function validationError(reference, value) {
  const rule = Object.entries(currentSheet().validations || {}).find(([range]) => inRange(reference, range))?.[1];
  if (!rule) return '';
  if (String(value) === '') return '';
  if (rule.type === 'list' && !rule.values.includes(String(value))) return `请选择：${rule.values.join('、')}`;
  if (rule.type === 'whole' && (!Number.isInteger(Number(value)) || Number(value) < rule.min || Number(value) > rule.max)) return `请输入 ${rule.min} 到 ${rule.max} 之间的整数`;
  if (rule.type === 'decimal' && (!Number.isFinite(Number(value)) || Number(value) < rule.min || Number(value) > rule.max)) return `请输入 ${rule.min} 到 ${rule.max} 之间的数值`;
  if (rule.type === 'textLength' && (String(value).length < rule.min || String(value).length > rule.max)) return `文本长度应为 ${rule.min} 到 ${rule.max}`;
  return '';
}

function openCommentDialog(remove = false) {
  const reference = cellName(state.selected.row, state.selected.column);
  if (remove) {
    if (!currentSheet().comments[reference]) { toast('当前单元格没有批注'); return; }
    snapshot();
    delete currentSheet().comments[reference];
    markDirty();
    window.jianzuoApp.render();
    return;
  }
  openSheetDialog({
    title: `批注 · ${reference}`,
    content: `<label>批注内容<textarea name="comment" rows="5" placeholder="输入说明、来源或待办">${escapeHtml(currentSheet().comments[reference] || '')}</textarea></label>`,
    submit: '保存批注',
    onSubmit: (data, close) => {
      const text = String(data.get('comment') || '').trim();
      snapshot();
      if (text) currentSheet().comments[reference] = text; else delete currentSheet().comments[reference];
      close();
      markDirty();
      window.jianzuoApp.render();
    }
  });
}

function openLinkDialog() {
  const reference = cellName(state.selected.row, state.selected.column);
  openSheetDialog({
    title: `插入链接 · ${reference}`,
    content: `<label>链接地址<input name="url" type="url" required placeholder="https://example.com" value="${escapeHtml(currentSheet().links[reference] || '')}"/></label><label>显示文字<input name="text" value="${escapeHtml(getRaw(reference))}"/></label>`,
    submit: '插入链接',
    onSubmit: (data, close) => {
      const url = String(data.get('url') || '').trim();
      if (!/^https?:\/\//i.test(url)) { toast('仅支持 http 或 https 链接', 'error'); return; }
      snapshot();
      currentSheet().links[reference] = url;
      const text = String(data.get('text') || '').trim();
      if (text) currentSheet().cells[reference] = text;
      close();
      markDirty();
      window.jianzuoApp.render();
    }
  });
}

function openFunctionLibrary() {
  const items = [
    ['SUM', '求和', '=SUM(A1:A10)'], ['AVERAGE', '平均值', '=AVERAGE(B2:B8)'], ['IF', '条件判断', '=IF(B2>=60,"达标","未达标")'],
    ['VLOOKUP', '纵向查找', '=VLOOKUP(A2,D2:F20,3,FALSE)'], ['INDEX', '按位置取值', '=INDEX(A1:C10,2,3)'], ['MATCH', '返回匹配位置', '=MATCH(A2,A1:A20,0)'],
    ['COUNTIF', '条件计数', '=COUNTIF(B2:B20,">=80")'], ['SUMIF', '条件求和', '=SUMIF(A2:A20,"华东",B2:B20)'], ['TEXT', '格式化文本', '=TEXT(B2,"0.00")']
  ];
  openSheetDialog({
    title: '插入函数',
    wide: true,
    submit: '',
    content: `<div class="function-library">${items.map(([name, description, example]) => `<button type="button" data-sheet-choice="function:${name}" data-example="${escapeHtml(example)}"><strong>${name}</strong><span>${description}</span><code>${escapeHtml(example)}</code></button>`).join('')}</div>`,
    onSelect: (choice, _data, close) => {
      const name = choice.split(':')[1];
      const example = items.find((item) => item[0] === name)?.[2] || `=${name}()`;
      close();
      const input = document.querySelector('[data-formula-input]');
      input.value = example;
      formulaEditPending = true;
      input.focus();
      input.select();
    }
  });
}

function openMultiSort() {
  const sheet = currentSheet();
  const options = Array.from({ length: sheet.cols }, (_, column) => `<option value="${column}">${String.fromCharCode(65 + column)} 列</option>`).join('');
  openSheetDialog({
    title: '多列排序',
    content: `<div class="multi-sort-fields"><label>第一关键字<select name="first">${options}</select><select name="firstDirection"><option value="asc">升序</option><option value="desc">降序</option></select></label><label>第二关键字<select name="second"><option value="">不使用</option>${options}</select><select name="secondDirection"><option value="asc">升序</option><option value="desc">降序</option></select></label><label>第三关键字<select name="third"><option value="">不使用</option>${options}</select><select name="thirdDirection"><option value="asc">升序</option><option value="desc">降序</option></select></label></div>`,
    submit: '排序',
    onSubmit: (data, close) => {
      const keys = [
        { column: Number(data.get('first')), direction: String(data.get('firstDirection')) },
        { column: data.get('second') === '' ? null : Number(data.get('second')), direction: String(data.get('secondDirection')) },
        { column: data.get('third') === '' ? null : Number(data.get('third')), direction: String(data.get('thirdDirection')) }
      ].filter((key) => key.column !== null);
      sortRows(keys);
      close();
    }
  });
}

function sortRows(keys, descending = false) {
  snapshot();
  const sheet = currentSheet();
  const lastUsedRow = Object.keys(sheet.cells).reduce((last, reference) => Math.max(last, referenceIndices(reference)?.row ?? 0), 0);
  const rows = Array.from({ length: Math.max(0, lastUsedRow) }, (_, index) => index + 1);
  rows.sort((left, right) => {
    for (const key of keys) {
      const a = getValue(cellName(left, key.column));
      const b = getValue(cellName(right, key.column));
      const numberA = Number(a);
      const numberB = Number(b);
      const result = Number.isFinite(numberA) && Number.isFinite(numberB) ? numberA - numberB : String(a).localeCompare(String(b), 'zh-CN', { numeric: true });
      if (result) return (key.direction === 'desc' || (descending && keys.length === 1)) ? -result : result;
    }
    return 0;
  });
  const rowMap = new Map(rows.map((oldRow, index) => [oldRow, index + 1]));
  const nextCells = { ...sheet.cells };
  const nextStyles = { ...sheet.styles };
  const nextComments = { ...sheet.comments };
  const nextLinks = { ...sheet.links };
  rows.forEach((oldRow) => {
    const newRow = rowMap.get(oldRow);
    for (let column = 0; column < sheet.cols; column += 1) {
      const oldReference = cellName(oldRow, column);
      const newReference = cellName(newRow, column);
      const raw = sheet.cells[oldReference];
      if (raw !== undefined) nextCells[newReference] = typeof raw === 'string' && raw.startsWith('=') ? translateMovedFormula(raw, newRow - oldRow) : raw; else delete nextCells[newReference];
      if (sheet.styles[oldReference]) nextStyles[newReference] = sheet.styles[oldReference]; else delete nextStyles[newReference];
      if (sheet.comments[oldReference]) nextComments[newReference] = sheet.comments[oldReference]; else delete nextComments[newReference];
      if (sheet.links[oldReference]) nextLinks[newReference] = sheet.links[oldReference]; else delete nextLinks[newReference];
    }
  });
  sheet.cells = nextCells;
  sheet.styles = nextStyles;
  sheet.comments = nextComments;
  sheet.links = nextLinks;
  state.images = (state.images || []).map((image) => image.sheet === sheet.name && rowMap.has(image.row) ? { ...image, row: rowMap.get(image.row) } : image);
  if (sheet.filter) reapplyFilters(sheet);
  markDirty();
  window.jianzuoApp.render();
}

function selectedPrintTitle(axis) {
  const bounds = selectionBounds();
  const start = axis === 'row' ? bounds.minRow + 1 : String.fromCharCode(65 + bounds.minColumn);
  const end = axis === 'row' ? bounds.maxRow + 1 : String.fromCharCode(65 + bounds.maxColumn);
  return start === end ? String(start) : `${start}:${end}`;
}

function setZoom(value) {
  state.zoom = Math.max(50, Math.min(200, value));
  document.querySelectorAll('[data-zoom-label]').forEach((element) => { element.textContent = `${state.zoom}%`; });
  const table = document.querySelector('.sheet-grid');
  if (table) table.style.zoom = String(state.zoom / 100);
}

function freezePanes(mode) {
  const sheet = currentSheet();
  if (mode === 'row') sheet.freeze = { row: 1, col: 0 };
  else if (mode === 'col') sheet.freeze = { row: 0, col: 1 };
  else if (mode === 'current') sheet.freeze = { row: state.selected.row, col: state.selected.column };
  else sheet.freeze = { row: 0, col: 0 };
  markDirty();
  window.jianzuoApp.render();
  focusSelectedCell();
}

function insertImage() {
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = 'image/png,image/jpeg,image/webp,image/gif';
  input.addEventListener('change', () => {
    const file = input.files?.[0];
    if (!file) return;
    if (file.size > 8 * 1024 * 1024) { toast('图片不能超过 8 MB', 'error'); return; }
    const reader = new FileReader();
    reader.onload = () => {
      snapshot();
      state.images = state.images || [];
      state.images.push({ dataUrl: String(reader.result), sheet: currentSheet().name, row: state.selected.row, col: state.selected.column, width: 320, height: 220 });
      markDirty();
      window.jianzuoApp.render();
      toast('图片已插入，保存时写入工作簿');
    };
    reader.readAsDataURL(file);
  });
  input.click();
}

const SHEET_PAGE_MARGINS_MM = { narrow: 10, normal: 19, wide: 25 };

function titleRowValues(sheet) {
  const value = String(sheet.page?.printTitlesRow || '').replace(/\$/g, '');
  if (!value) return [];
  const parts = value.split(':');
  const start = Number(parts[0]) - 1;
  const end = Number(parts[1] ?? parts[0]) - 1;
  if (!Number.isInteger(start) || start < 0) return [];
  return Array.from({ length: Math.max(0, (Number.isInteger(end) ? end : start) - start + 1) }, (_, index) => start + index);
}

function titleColumnValues(sheet) {
  const value = String(sheet.page?.printTitlesColumn || '').replace(/\$/g, '');
  if (!value) return [];
  const letter = (part) => {
    const letters = part.toUpperCase().match(/[A-Z]+/g);
    return letters ? letters.join('').split('').reduce((sum, character) => sum * 26 + character.charCodeAt(0) - 64, 0) - 1 : null;
  };
  const parts = value.split(':');
  const start = letter(parts[0]);
  const end = letter(parts[1] ?? parts[0]);
  if (start === null || start < 0) return [];
  return Array.from({ length: Math.max(0, (end ?? start) - start + 1) }, (_, index) => start + index);
}

function orderedIndices(values, min, max) {
  return [...new Set([...values.filter((value) => value >= min && value <= max), ...Array.from({ length: Math.max(0, max - min + 1) }, (_, index) => min + index)])].sort((left, right) => left - right);
}

function sheetPrintHtml(name) {
  const sheet = currentSheet();
  const bounds = printBounds(sheet);
  const columns = orderedIndices(titleColumnValues(sheet), bounds.minColumn, bounds.maxColumn);
  const rows = orderedIndices(titleRowValues(sheet), bounds.minRow, bounds.maxRow);
  const showHeadings = Boolean(sheet.page?.printHeadings);
  const body = rows.map((row) => `<tr>${showHeadings ? `<th class="row-head">${row + 1}</th>` : ''}${columns.map((column) => {
    const reference = cellName(row, column);
    return `<td style="${cellStyle(reference)}">${escapeHtml(displayCell(row, column)) || '&nbsp;'}</td>`;
  }).join('')}</tr>`).join('');
  const head = showHeadings ? `<thead><tr><th class="corner"></th>${columns.map((column) => `<th>${String.fromCharCode(65 + column)}</th>`).join('')}</tr></thead>` : '';
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>${escapeHtml(name)}</title><style>
    body{margin:0;color:#26332d;font-family:"Microsoft YaHei",sans-serif;font-size:9.5pt}
    h1{margin:0 0 10px;font-size:14pt;color:#173c34}
    table{border-collapse:collapse;width:auto;table-layout:fixed}
    td,th{border:1px solid #cfd6cd;padding:3px 6px;font-size:9.5pt;text-align:left;vertical-align:top;overflow:hidden;white-space:nowrap}
    th{background:#eef1e9;color:#173c34;font-weight:600}
    .corner,.row-head{background:#e7ebe4;font-weight:600;text-align:center}
    tr{height:20px}
  </style></head><body><h1>${escapeHtml(name)} · ${escapeHtml(sheet.name)}</h1><table>${head}<tbody>${body}</tbody></table></body></html>`;
}

function sheetPdfOptions() {
  const sheet = currentSheet();
  const margin = SHEET_PAGE_MARGINS_MM[sheet.page?.margins] ?? SHEET_PAGE_MARGINS_MM.normal;
  const landscape = sheet.page?.orientation === 'landscape';
  return {
    pageSize: ['A3', 'A4', 'A5', 'Letter', 'Legal'].includes(sheet.page?.paper) ? sheet.page.paper : 'A4',
    landscape,
    margins: { top: margin, bottom: margin, left: margin, right: margin }
  };
}

function printBounds(sheet) {
  const used = Object.keys(sheet.cells || {}).reduce((bounds, reference) => {
    const indices = referenceIndices(reference);
    return indices ? { maxRow: Math.max(bounds.maxRow, indices.row), maxColumn: Math.max(bounds.maxColumn, indices.column) } : bounds;
  }, { maxRow: 0, maxColumn: 0 });
  const area = rangeIndices(sheet.page?.printArea || '');
  if (area) return area;
  return { minRow: 0, minColumn: 0, maxRow: Math.max(1, used.maxRow), maxColumn: Math.max(1, used.maxColumn) };
}

function openPagePreview() {
  const sheet = currentSheet();
  const bounds = printBounds(sheet);
  const showHeadings = Boolean(sheet.page?.printHeadings);
  const columns = Array.from({ length: bounds.maxColumn - bounds.minColumn + 1 }, (_, index) => bounds.minColumn + index);
  const rows = Array.from({ length: bounds.maxRow - bounds.minRow + 1 }, (_, index) => bounds.minRow + index);
  const headingCells = showHeadings ? `<th class="print-corner"></th>${columns.map((column) => `<th>${String.fromCharCode(65 + column)}</th>`).join('')}` : '';
  const body = rows.map((row) => `<tr>${showHeadings ? `<th>${row + 1}</th>` : ''}${columns.map((column) => {
    const reference = cellName(row, column);
    return `<td style="${cellStyle(reference)}">${escapeHtml(displayCell(row, column))}</td>`;
  }).join('')}</tr>`).join('');
  const margin = { narrow: 8, normal: 18, wide: 28 }[sheet.page?.margins] ?? 18;
  const titleInfo = [sheet.page?.printTitlesRow ? `标题行 ${sheet.page.printTitlesRow}` : '', sheet.page?.printTitlesColumn ? `标题列 ${sheet.page.printTitlesColumn}` : ''].filter(Boolean).join(' · ');
  openSheetDialog({
    title: '打印预览',
    wide: true,
    submit: '打印',
    content: `<div class="print-preview-sheet ${sheet.page?.orientation === 'landscape' ? 'is-landscape' : ''} ${sheet.page?.printGridlines ? '' : 'no-print-gridlines'}" style="padding:${margin}px"><header><strong>${escapeHtml(state.name)}</strong><span>${escapeHtml(sheet.page?.paper || 'A4')} · ${sheet.page?.orientation === 'landscape' ? '横向' : '纵向'}${titleInfo ? ` · ${escapeHtml(titleInfo)}` : ''}</span></header><table>${showHeadings ? `<thead><tr>${headingCells}</tr></thead>` : ''}<tbody>${body}</tbody></table></div>`,
    onSubmit: (_data, close) => { close(); setTimeout(() => window.print(), 50); }
  });
}

function openSheetTabMenu(event, index) {
  event.preventDefault();
  closeSheetDialog();
  const menu = document.createElement('div');
  menu.className = 'sheet-popover sheet-tab-popover';
  menu.innerHTML = `<button type="button" data-sheet-tab-command="rename" data-sheet-index="${index}">重命名</button><button type="button" data-sheet-tab-command="duplicate" data-sheet-index="${index}">复制工作表</button><button type="button" data-sheet-tab-command="delete" data-sheet-index="${index}" class="is-danger">删除工作表</button>`;
  document.body.append(menu);
  const rect = event.currentTarget.getBoundingClientRect();
  menu.style.left = `${Math.max(8, Math.min(rect.left, window.innerWidth - menu.offsetWidth - 8))}px`;
  menu.style.top = `${Math.max(8, rect.top - menu.offsetHeight - 4)}px`;
}

function renameSheet(index) {
  const sheet = state.sheets[index];
  openSheetDialog({
    title: '重命名工作表',
    content: `<label>工作表名称<input name="name" required maxlength="31" value="${escapeHtml(sheet.name)}"/></label>`,
    submit: '保存',
    onSubmit: (data, close) => {
      const name = String(data.get('name') || '').trim().slice(0, 31);
      if (!name) return;
      if (state.sheets.some((item, itemIndex) => itemIndex !== index && item.name === name)) { toast('工作表名称已存在', 'error'); return; }
      snapshot();
      const previousName = sheet.name;
      sheet.name = name;
      state.images = (state.images || []).map((image) => image.sheet === previousName ? { ...image, sheet: name } : image);
      close();
      markDirty();
      window.jianzuoApp.render();
    }
  });
}

function addSheet() {
  snapshot();
  state.sheets.push(emptySheet(`Sheet${state.sheets.length + 1}`));
  state.activeSheet = state.sheets.length - 1;
  state.selected = { row: 0, column: 0 };
  state.selectionAnchor = { row: 0, column: 0 };
  markDirty();
  window.jianzuoApp.render();
}

function duplicateSheet(index) {
  snapshot();
  const copy = JSON.parse(JSON.stringify(state.sheets[index]));
  let suffix = 1;
  let name = `${copy.name} 副本`;
  while (state.sheets.some((sheet) => sheet.name === name)) { suffix += 1; name = `${copy.name} 副本 ${suffix}`; }
  copy.name = name.slice(0, 31);
  const sheetImages = (state.images || []).filter((image) => image.sheet === state.sheets[index].name).map((image) => ({ ...image, sheet: copy.name }));
  state.images = [...(state.images || []), ...sheetImages];
  state.sheets.splice(index + 1, 0, copy);
  state.activeSheet = index + 1;
  state.selected = { row: 0, column: 0 };
  state.selectionAnchor = { row: 0, column: 0 };
  markDirty();
  window.jianzuoApp.render();
}

function deleteSheet(index) {
  if (state.sheets.length <= 1) { toast('工作簿至少需要保留一个工作表'); return; }
  openSheetDialog({
    title: '删除工作表',
    content: `<p>确定删除“${escapeHtml(state.sheets[index].name)}”吗？此操作可以通过撤销恢复。</p>`,
    submit: '删除',
    onSubmit: (_data, close) => {
      snapshot();
      state.images = (state.images || []).filter((image) => image.sheet !== state.sheets[index].name);
      state.sheets.splice(index, 1);
      state.activeSheet = Math.max(0, Math.min(index - 1, state.sheets.length - 1));
      state.selected = { row: 0, column: 0 };
      state.selectionAnchor = { row: 0, column: 0 };
      close();
      markDirty();
      window.jianzuoApp.render();
    }
  });
}

function closeCellMenu() {
  document.querySelector('.cell-context-menu')?.remove();
}

function openCellMenu(event, row, column) {
  event.preventDefault();
  event.stopPropagation();
  closeCellMenu();
  const insideSelection = event.target.closest('td')?.classList.contains('in-selection');
  if (event.shiftKey || !insideSelection) selectCell(row, column, { anchor: !event.shiftKey, extend: event.shiftKey });
  const menu = document.createElement('div');
  menu.className = 'cell-context-menu';
  menu.innerHTML = `<div class="cell-menu-title">${selectionLabel()} · ${selectionReferences().length} 个单元格</div>
    <button data-cell-command="copy">复制</button><button data-cell-command="cut">剪切</button><button data-cell-command="paste">粘贴</button><button data-cell-command="paste-special">选择性粘贴…</button><button data-cell-command="format-painter">格式刷</button><hr>
    <button data-cell-command="clear">清除内容</button><button data-cell-command="clear-style">清除格式</button><button data-cell-command="merge">合并单元格</button><button data-cell-command="unmerge">取消合并</button><button data-cell-command="border-all">所有框线</button><button data-cell-command="border-none">无框线</button><button data-cell-command="wrap">自动换行</button><hr>
    <button data-cell-command="insert-row-above">在上方插入行</button><button data-cell-command="insert-row-below">在下方插入行</button><button data-cell-command="insert-col-left">在左侧插入列</button><button data-cell-command="insert-col-right">在右侧插入列</button><button data-cell-command="hide-row">隐藏选中行</button><button data-cell-command="hide-column">隐藏选中列</button><button data-cell-command="unhide-all">显示全部行列</button><hr>
    <button data-cell-command="delete-row">删除选中行</button><button data-cell-command="delete-column" class="is-danger">删除选中列</button><hr>
    <button data-cell-command="bold">加粗 / 取消加粗</button><button data-cell-command="format-currency">设为货币格式</button><button data-cell-command="format-percent">设为百分比</button><button data-cell-command="conditional">条件格式…</button><button data-cell-command="validation">数据验证…</button><button data-cell-command="comment">插入/编辑批注…</button><button data-cell-command="link">插入链接…</button><hr>
    <button data-cell-command="filter">筛选当前列</button><button data-cell-command="freeze-current">冻结当前窗格</button><button data-cell-command="sum">选区求和</button><button data-cell-command="average">选区平均值</button><button data-cell-command="count">选区计数</button><button data-cell-command="sort-asc">按活动列升序</button><button data-cell-command="sort-desc">按活动列降序</button>`;
  document.body.append(menu);
  const width = menu.offsetWidth;
  const height = menu.offsetHeight;
  menu.style.left = `${Math.max(8, Math.min(event.clientX, window.innerWidth - width - 8))}px`;
  menu.style.top = `${Math.max(8, Math.min(event.clientY, window.innerHeight - height - 8))}px`;
}

function selectedColumnValues() {
  return Array.from({ length: currentSheet().rows - 1 }, (_, index) => {
    const reference = cellName(index + 1, state.selected.column);
    return { reference, value: getValue(reference) };
  });
}

function insertAggregate(kind) {
  snapshot();
  const sheet = currentSheet();
  const lastRow = sheet.rows - 1;
  sheet.rows = Math.min(MAX_ROWS, sheet.rows + 1);
  const reference = cellName(lastRow + 1, state.selected.column);
  sheet.cells[reference] = `=${kind}(${cellName(1, state.selected.column)}:${cellName(lastRow, state.selected.column)})`;
  sheet.styles[reference] = { bold: true, fill: 'E7EEE8', format: kind === 'COUNT' ? 'integer' : 'general' };
  markDirty();
  window.jianzuoApp.render();
}

function sortSelected(descending = false) {
  sortRows([{ column: state.selected.column, direction: descending ? 'desc' : 'asc' }]);
}

function addRow() {
  snapshot();
  const sheet = currentSheet();
  sheet.rows = Math.min(MAX_ROWS, sheet.rows + 1);
  markDirty();
  window.jianzuoApp.render();
}

function addColumn() {
  snapshot();
  const sheet = currentSheet();
  sheet.cols = Math.min(MAX_COLS, sheet.cols + 1);
  markDirty();
  window.jianzuoApp.render();
}

function deleteRow() {
  const bounds = selectionBounds();
  const count = bounds.maxRow - bounds.minRow + 1;
  const sheet = currentSheet();
  if (sheet.rows <= count) return;
  snapshot();
  remapSheet(sheet, (row) => row >= bounds.minRow && row <= bounds.maxRow ? null : row > bounds.maxRow ? row - count : row, (column) => column);
  sheet.rows -= count;
  updateWorkbookFormulaReferences(sheet, { type: 'delete', axis: 'row', position: bounds.minRow, count });
  selectCell(bounds.minRow, bounds.minColumn);
  markDirty();
  window.jianzuoApp.render();
}

function deleteColumn() {
  const bounds = selectionBounds();
  const count = bounds.maxColumn - bounds.minColumn + 1;
  const sheet = currentSheet();
  if (sheet.cols <= count) return;
  snapshot();
  remapSheet(sheet, (row) => row, (column) => column >= bounds.minColumn && column <= bounds.maxColumn ? null : column > bounds.maxColumn ? column - count : column);
  sheet.cols -= count;
  updateWorkbookFormulaReferences(sheet, { type: 'delete', axis: 'column', position: bounds.minColumn, count });
  selectCell(bounds.minRow, bounds.minColumn);
  markDirty();
  window.jianzuoApp.render();
}

function parseCsv(text) {
  const rows = [];
  let row = [];
  let value = '';
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];
    if (character === '"') {
      if (quoted && text[index + 1] === '"') {
        value += '"';
        index += 1;
      } else quoted = !quoted;
    } else if (character === ',' && !quoted) {
      row.push(value);
      value = '';
    } else if ((character === '\n' || character === '\r') && !quoted) {
      if (character === '\r' && text[index + 1] === '\n') index += 1;
      row.push(value);
      rows.push(row);
      row = [];
      value = '';
    } else value += character;
  }
  if (value || row.length) {
    row.push(value);
    rows.push(row);
  }
  return rows;
}

function referenceIndices(reference) {
  const match = reference.match(/^\$?([A-Z]+)\$?(\d+)$/i);
  if (!match) return null;
  let column = 0;
  for (const character of match[1].toUpperCase()) column = column * 26 + character.charCodeAt(0) - 64;
  return { row: Number(match[2]) - 1, column: column - 1 };
}

function remapSheet(sheet, mapRow, mapColumn) {
  const mapReference = (reference) => {
    const indices = referenceIndices(reference);
    if (!indices) return null;
    const row = mapRow(indices.row);
    const column = mapColumn(indices.column);
    return row === null || column === null ? null : cellName(row, column);
  };
  const mapRange = (range) => {
    const bounds = rangeIndices(range);
    if (!bounds) return null;
    const topLeft = mapReference(cellName(bounds.minRow, bounds.minColumn));
    const bottomRight = mapReference(cellName(bounds.maxRow, bounds.maxColumn));
    if (!topLeft || !bottomRight) return null;
    const start = referenceIndices(topLeft);
    const end = referenceIndices(bottomRight);
    return `${cellName(Math.min(start.row, end.row), Math.min(start.column, end.column))}:${cellName(Math.max(start.row, end.row), Math.max(start.column, end.column))}`;
  };
  for (const key of ['cells', 'styles', 'comments', 'links']) {
    sheet[key] = Object.fromEntries(Object.entries(sheet[key] || {}).map(([reference, value]) => [mapReference(reference), value]).filter(([reference]) => reference));
  }
  sheet.merges = (sheet.merges || []).map(mapRange).filter(Boolean);
  sheet.validations = Object.fromEntries(Object.entries(sheet.validations || {}).map(([range, rule]) => [mapRange(range), rule]).filter(([range]) => range));
  sheet.conditionalFormats = (sheet.conditionalFormats || []).map((rule) => ({ ...rule, range: mapRange(rule.range) })).filter((rule) => rule.range);
  sheet.hiddenRows = [...new Set((sheet.hiddenRows || []).map(mapRow).filter((row) => row !== null))];
  sheet.hiddenCols = [...new Set((sheet.hiddenCols || []).map(mapColumn).filter((column) => column !== null))];
  sheet.freeze = { row: mapRow(sheet.freeze?.row || 0) ?? 0, col: mapColumn(sheet.freeze?.col || 0) ?? 0 };
  const filter = normalizeFilter(sheet);
  if (filter) {
    const columns = {};
    for (const [column, rule] of Object.entries(filter.columns || {})) {
      const mapped = mapColumn(Number(column));
      if (mapped !== null) columns[String(mapped)] = rule;
    }
    filter.columns = columns;
    filter.range = mapRange(filter.range || filterRange(sheet)) || filterRange(sheet);
    filter.hiddenRows = (filter.hiddenRows || []).map(mapRow).filter((row) => row !== null);
    reapplyFilters(sheet);
  }
  if (sheet.page?.printArea) sheet.page.printArea = mapRange(sheet.page.printArea) || '';
  state.images = (state.images || []).flatMap((image) => {
    if (image.sheet !== sheet.name) return [image];
    const row = mapRow(image.row);
    const column = mapColumn(image.col);
    return row === null || column === null ? [] : [{ ...image, row, col: column }];
  });
}

function structuralIndex(index, change) {
  if (change.type === 'insert') return index >= change.position ? index + change.count : index;
  if (index >= change.position && index < change.position + change.count) return null;
  return index > change.position + change.count - 1 ? index - change.count : index;
}

function remapFormulaReference(reference, change) {
  const axis = change.axis;
  const mapPoint = (point) => {
    const next = { ...point };
    const value = structuralIndex(point[axis], change);
    if (value === null) return null;
    next[axis] = value;
    return next;
  };
  if (!reference.end) return mapPoint(reference) || '#REF!';
  if (change.type === 'insert') return { ...reference, ...mapPoint(reference), end: mapPoint(reference.end) };
  const first = { ...reference };
  const last = { ...reference.end };
  let firstIndex = reference[axis];
  let lastIndex = reference.end[axis];
  const start = Math.min(firstIndex, lastIndex);
  const end = Math.max(firstIndex, lastIndex);
  while (firstIndex <= end && structuralIndex(firstIndex, change) === null) firstIndex += 1;
  while (lastIndex >= start && structuralIndex(lastIndex, change) === null) lastIndex -= 1;
  if (firstIndex > lastIndex) return '#REF!';
  first[axis] = structuralIndex(firstIndex, change);
  last[axis] = structuralIndex(lastIndex, change);
  return { ...reference, ...first, end: last };
}

function updateWorkbookFormulaReferences(changedSheet, change) {
  for (const sheet of state.sheets) {
    for (const [reference, raw] of Object.entries(sheet.cells)) {
      if (typeof raw !== 'string' || !raw.startsWith('=')) continue;
      sheet.cells[reference] = rewriteFormulaReferences(raw, (target) => {
        const targetSheet = target.sheetName
          ? state.sheets.find((item) => item.name.toLowerCase() === target.sheetName.toLowerCase())
          : sheet;
        if (targetSheet !== changedSheet) return null;
        return remapFormulaReference(target, change);
      });
    }
  }
}

function translateMovedFormula(formula, rowDelta) {
  return rewriteFormulaReferences(formula, (reference) => ({
    ...reference,
    row: reference.rowAbsolute ? reference.row : reference.row + rowDelta,
    end: reference.end ? {
      ...reference.end,
      row: reference.end.rowAbsolute ? reference.end.row : reference.end.row + rowDelta
    } : null
  }));
}

function normalizeSheetPath(target, basePath = 'xl') {
  if (!target) return '';
  if (target.startsWith('/')) return target.slice(1);
  const stack = basePath.split('/').filter(Boolean);
  for (const part of target.split('/')) {
    if (part === '..') stack.pop();
    else if (part && part !== '.') stack.push(part);
  }
  return stack.join('/');
}

function xmlColor(element) {
  if (!element) return '';
  const rgb = element.getAttribute('rgb');
  if (rgb) return rgb.slice(-6).toUpperCase();
  const indexed = Number(element.getAttribute('indexed'));
  const palette = ['000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF'];
  return palette[indexed] || '';
}

async function readXmlFile(zip, path) {
  const file = zip.file(path);
  return file ? new DOMParser().parseFromString(await file.async('string'), 'application/xml') : null;
}

async function buildXlsxStyleMap(zip) {
  const xml = await readXmlFile(zip, 'xl/styles.xml');
  const map = new Map();
  if (!xml) return map;
  const customFormats = new Map();
  Array.from(xml.getElementsByTagNameNS('*', 'numFmt')).forEach((item) => customFormats.set(Number(item.getAttribute('numFmtId')), item.getAttribute('formatCode')));
  const fonts = Array.from(xml.getElementsByTagNameNS('*', 'fonts')[0]?.children || []).map((font) => {
    const style = {};
    if (font.getElementsByTagNameNS('*', 'b').length) style.bold = true;
    if (font.getElementsByTagNameNS('*', 'i').length) style.italic = true;
    if (font.getElementsByTagNameNS('*', 'u').length) style.underline = true;
    if (font.getElementsByTagNameNS('*', 'strike').length) style.strike = true;
    const size = font.getElementsByTagNameNS('*', 'sz')[0]?.getAttribute('val');
    const name = font.getElementsByTagNameNS('*', 'name')[0]?.getAttribute('val');
    const color = xmlColor(font.getElementsByTagNameNS('*', 'color')[0]);
    if (size) style.size = Number(size);
    if (name) style.fontFamily = name;
    if (color) style.color = color;
    return style;
  });
  const fills = Array.from(xml.getElementsByTagNameNS('*', 'fills')[0]?.children || []).map((fill) => xmlColor(fill.getElementsByTagNameNS('*', 'fgColor')[0]));
  const borders = Array.from(xml.getElementsByTagNameNS('*', 'borders')[0]?.children || []).map((border) => {
    const result = {};
    for (const side of ['left', 'right', 'top', 'bottom']) {
      const node = border.getElementsByTagNameNS('*', side)[0];
      if (!node) continue;
      const line = node.getAttribute('style');
      result[side] = { style: line === 'medium' || line === 'thick' ? 'thick' : line && line !== 'none' ? 'thin' : 'none', color: xmlColor(node.getElementsByTagNameNS('*', 'color')[0]) || '7A827B' };
    }
    return result;
  });
  const numberFormats = { 9: 'percent', 10: 'percent', 4: 'decimal', 3: 'integer', 164: 'general', 14: 'date', 15: 'time', 16: 'datetime', 17: 'datetime', 18: 'time', 19: 'date', 20: 'time', 21: 'time', 22: 'datetime' };
  Array.from(xml.getElementsByTagNameNS('*', 'cellXfs')[0]?.children || []).forEach((xf, index) => {
    const style = { ...(fonts[Number(xf.getAttribute('fontId'))] || {}) };
    const fill = fills[Number(xf.getAttribute('fillId'))];
    const border = borders[Number(xf.getAttribute('borderId'))];
    const formatId = Number(xf.getAttribute('numFmtId'));
    const formatCode = customFormats.get(formatId);
    const normalizedFormat = String(formatCode || '').replace(/"[^"]*"/g, '').toLowerCase();
    if (fill) style.fill = fill;
    if (border && Object.values(border).some((side) => side.style !== 'none')) style.border = border;
    if (numberFormats[formatId]) style.format = numberFormats[formatId];
    if (formatCode?.includes('¥') || formatCode?.includes('$')) style.format = 'currency';
    else if (formatCode?.includes('%')) style.format = 'percent';
    else if (formatCode?.includes('0.00')) style.format = 'decimal';
    else if (formatCode?.includes('#,##0')) style.format = 'integer';
    else if (/[yd]/.test(normalizedFormat)) style.format = /[hs]/.test(normalizedFormat) ? 'datetime' : 'date';
    else if (/[hs]/.test(normalizedFormat)) style.format = 'time';
    const alignment = xf.getElementsByTagNameNS('*', 'alignment')[0];
    if (alignment?.getAttribute('horizontal')) style.align = alignment.getAttribute('horizontal');
    if (alignment?.getAttribute('vertical')) style.valign = alignment.getAttribute('vertical') === 'center' ? 'middle' : alignment.getAttribute('vertical');
    if (alignment?.getAttribute('wrapText') === '1') style.wrap = true;
    map.set(index, style);
  });
  return map;
}

async function importXlsx(arrayBuffer) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const parser = new DOMParser();
  const styleMap = await buildXlsxStyleMap(zip);
  const workbookFile = zip.file('xl/workbook.xml');
  if (!workbookFile) throw new Error('不是有效的 XLSX 工作簿');
  const workbookXml = parser.parseFromString(await workbookFile.async('string'), 'application/xml');
  const date1904 = workbookXml.getElementsByTagNameNS('*', 'workbookPr')[0]?.getAttribute('date1904') === '1';
  const relationships = {};
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    const relsXml = parser.parseFromString(await relsFile.async('string'), 'application/xml');
    Array.from(relsXml.getElementsByTagNameNS('*', 'Relationship')).forEach((relationship) => {
      relationships[relationship.getAttribute('Id')] = normalizeSheetPath(relationship.getAttribute('Target'));
    });
  }
  const sharedStrings = [];
  const sharedFile = zip.file('xl/sharedStrings.xml');
  if (sharedFile) {
    const sharedXml = parser.parseFromString(await sharedFile.async('string'), 'application/xml');
    Array.from(sharedXml.getElementsByTagNameNS('*', 'si')).forEach((item) => {
      sharedStrings.push(Array.from(item.getElementsByTagNameNS('*', 't')).map((node) => node.textContent).join(''));
    });
  }
  const sheetElements = Array.from(workbookXml.getElementsByTagNameNS('*', 'sheet'));
  const printNames = new Map();
  Array.from(workbookXml.getElementsByTagNameNS('*', 'definedName')).forEach((item) => {
    const localSheetId = Number(item.getAttribute('localSheetId'));
    if (!Number.isInteger(localSheetId)) return;
    const entry = printNames.get(localSheetId) || {};
    entry[item.getAttribute('name')] = item.textContent || '';
    printNames.set(localSheetId, entry);
  });
  const sheets = [];
  for (const [sheetIndex, sheetElement] of sheetElements.slice(0, 20).entries()) {
    const relationshipId = sheetElement.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || sheetElement.getAttribute('r:id');
    const sheetPath = relationships[relationshipId] || `xl/worksheets/sheet${sheets.length + 1}.xml`;
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;
    const sheetXml = parser.parseFromString(await sheetFile.async('string'), 'application/xml');
    const sheet = emptySheet(sheetElement.getAttribute('name') || `Sheet${sheets.length + 1}`);
    sheet.date1904 = date1904;
    sheet.importedImages = [];
    Array.from(sheetXml.getElementsByTagNameNS('*', 'row')).forEach((rowElement) => {
      Array.from(rowElement.getElementsByTagNameNS('*', 'c')).forEach((cellElement) => {
        const indices = referenceIndices(cellElement.getAttribute('r') || '');
        if (!indices || indices.row < 0 || indices.column < 0 || indices.row >= MAX_ROWS || indices.column >= MAX_COLS) return;
        const type = cellElement.getAttribute('t');
        const formula = cellElement.getElementsByTagNameNS('*', 'f')[0]?.textContent;
        const valueNode = cellElement.getElementsByTagNameNS('*', 'v')[0];
        let value = formula ? `=${formula}` : valueNode?.textContent ?? '';
        if (!formula && type === 's') value = sharedStrings[Number(value)] ?? '';
        if (!formula && type === 'inlineStr') value = Array.from(cellElement.getElementsByTagNameNS('*', 't')).map((node) => node.textContent).join('');
        if (!formula && type === 'b') value = value === '1' ? 'TRUE' : 'FALSE';
        if (!formula && type !== 's' && type !== 'inlineStr' && type !== 'str' && value !== '') {
          const numeric = Number(value);
          if (Number.isFinite(numeric)) value = numeric;
        }
        const reference = cellName(indices.row, indices.column);
        if (value !== '') sheet.cells[reference] = value;
        const style = styleMap.get(Number(cellElement.getAttribute('s')));
        if (style && Object.keys(style).length) sheet.styles[reference] = style;
        sheet.rows = Math.max(sheet.rows, indices.row + 1);
        sheet.cols = Math.max(sheet.cols, indices.column + 1);
      });
    });
    sheet.merges = Array.from(sheetXml.getElementsByTagNameNS('*', 'mergeCell')).map((item) => item.getAttribute('ref')).filter(Boolean);
    sheet.hiddenRows = Array.from(sheetXml.getElementsByTagNameNS('*', 'row')).filter((row) => row.getAttribute('hidden') === '1').map((row) => Number(row.getAttribute('r')) - 1).filter((row) => row >= 0);
    sheet.hiddenCols = Array.from(sheetXml.getElementsByTagNameNS('*', 'col')).filter((col) => col.getAttribute('hidden') === '1').flatMap((col) => Array.from({ length: Number(col.getAttribute('max')) - Number(col.getAttribute('min')) + 1 }, (_, index) => Number(col.getAttribute('min')) - 1 + index)).filter((column) => column >= 0 && column < MAX_COLS);
    const pane = sheetXml.getElementsByTagNameNS('*', 'pane')[0];
    if (pane) sheet.freeze = { row: Number(pane.getAttribute('ySplit') || 0), col: Number(pane.getAttribute('xSplit') || 0) };
    const pageSetup = sheetXml.getElementsByTagNameNS('*', 'pageSetup')[0];
    if (pageSetup) {
      sheet.page.orientation = pageSetup.getAttribute('orientation') || 'portrait';
      const paperSize = Number(pageSetup.getAttribute('paperSize') || 9);
      sheet.page.paper = paperSize === 8 ? 'A3' : paperSize === 1 ? 'Letter' : 'A4';
    }
    const pageMargins = sheetXml.getElementsByTagNameNS('*', 'pageMargins')[0];
    if (pageMargins) {
      const margin = Number(pageMargins.getAttribute('left') || 0.7);
      sheet.page.margins = margin <= 0.3 ? 'narrow' : margin >= 0.9 ? 'wide' : 'normal';
    }
    const printOptions = sheetXml.getElementsByTagNameNS('*', 'printOptions')[0];
    sheet.page.printGridlines = printOptions?.getAttribute('gridLines') === '1';
    sheet.page.printHeadings = printOptions?.getAttribute('headings') === '1';
    const names = printNames.get(sheetIndex) || {};
    if (names['_xlnm.Print_Area']) sheet.page.printArea = names['_xlnm.Print_Area'].replace(/^.*!/, '').replace(/\$/g, '');
    if (names['_xlnm.Print_Titles']) {
      for (const part of names['_xlnm.Print_Titles'].split(',')) {
        const reference = part.replace(/^.*!/, '').replace(/\$/g, '');
        if (/^\d/.test(reference)) sheet.page.printTitlesRow = reference;
        else if (/^[A-Z]/i.test(reference)) sheet.page.printTitlesColumn = reference.toUpperCase();
      }
    }
    const autoFilter = sheetXml.getElementsByTagNameNS('*', 'autoFilter')[0];
    if (autoFilter) {
      const bounds = rangeIndices(autoFilter.getAttribute('ref') || '');
      const columns = {};
      for (const filterColumn of Array.from(autoFilter.getElementsByTagNameNS('*', 'filterColumn'))) {
        const relativeColumn = Number(filterColumn.getAttribute('colId'));
        if (!bounds || !Number.isInteger(relativeColumn) || relativeColumn < 0) continue;
        const column = bounds.minColumn + relativeColumn;
        if (column > bounds.maxColumn || column >= sheet.cols) continue;
        const filters = filterColumn.getElementsByTagNameNS('*', 'filters')[0];
        if (filters) {
          const values = Array.from(filters.getElementsByTagNameNS('*', 'filter')).map((item) => item.getAttribute('val') || '');
          if (filters.getAttribute('blank') === '1' && !values.includes('')) values.push('');
          columns[String(column)] = { kind: 'values', values };
          continue;
        }
        const customFilters = Array.from(filterColumn.getElementsByTagNameNS('*', 'customFilter'));
        if (!customFilters.length) continue;
        const dataType = detectFilterType(collectFilterItems(sheet, column));
        const operatorMap = { greaterThan: 'greater', lessThan: 'less', greaterThanOrEqual: 'greaterOrEqual', lessThanOrEqual: 'lessOrEqual', equal: 'equal', notEqual: 'notEqual' };
        const conditions = customFilters.map((item) => {
          let operator = operatorMap[item.getAttribute('operator')] || 'equal';
          let value = item.getAttribute('val') || '';
          if (dataType === 'text') {
            if (operator === 'equal' && value.startsWith('*') && value.endsWith('*') && value.length > 2) { operator = 'contains'; value = value.slice(1, -1); }
            else if (operator === 'notEqual' && value.startsWith('*') && value.endsWith('*') && value.length > 2) { operator = 'notContains'; value = value.slice(1, -1); }
            else if (operator === 'equal' && value.endsWith('*')) { operator = 'begins'; value = value.slice(0, -1); }
            else if (operator === 'equal' && value.startsWith('*')) { operator = 'ends'; value = value.slice(1); }
          }
          return { operator, value };
        });
        const rule = { kind: 'condition', dataType, ...conditions[0] };
        if (conditions.length > 1) {
          const and = filterColumn.getElementsByTagNameNS('*', 'customFilters')[0]?.getAttribute('and');
          rule.conjunction = and === '1' || and === 'true' ? 'and' : 'or';
          const lower = conditions.find((item) => item.operator === (rule.conjunction === 'and' ? 'greaterOrEqual' : 'less'));
          const upper = conditions.find((item) => item.operator === (rule.conjunction === 'and' ? 'lessOrEqual' : 'greater'));
          if (lower && upper && dataType !== 'text') {
            rule.operator = rule.conjunction === 'and' ? 'between' : 'outside';
            rule.value = lower.value;
            rule.value2 = upper.value;
          } else rule.conditions = conditions;
        }
        columns[String(column)] = rule;
      }
      sheet.filter = { range: autoFilter.getAttribute('ref') || filterRange(sheet), columns, hiddenRows: [] };
      if (bounds) sheet.hiddenRows = sheet.hiddenRows.filter((row) => row <= bounds.minRow || row > bounds.maxRow);
      reapplyFilters(sheet);
    }
    Array.from(sheetXml.getElementsByTagNameNS('*', 'dataValidation')).forEach((validation, index) => {
      const type = validation.getAttribute('type') || 'list';
      const formula = validation.getElementsByTagNameNS('*', 'formula1')[0]?.textContent || '';
      const values = formula.replace(/^"|"$/g, '').split(/[,，]/).map((value) => value.trim()).filter(Boolean);
      const range = validation.getAttribute('sqref') || `A1:A${sheet.rows}`;
      const minimum = Number(formula || 0);
      const maximum = Number(validation.getElementsByTagNameNS('*', 'formula2')[0]?.textContent || 100);
      sheet.validations[range] = { type, values, min: minimum, max: maximum };
      if (index === 0 && type === 'list' && !values.length) sheet.validations[validation.getAttribute('sqref') || 'A1'] = { type: 'none', values: [], min: 0, max: 0 };
    });
    Array.from(sheetXml.getElementsByTagNameNS('*', 'conditionalFormatting')).forEach((format) => {
      const range = format.getAttribute('sqref');
      const rule = format.getElementsByTagNameNS('*', 'cfRule')[0];
      if (!range || !rule) return;
      const formula = rule.getElementsByTagNameNS('*', 'formula')[0]?.textContent || '';
      sheet.conditionalFormats.push({ range, type: rule.getAttribute('type') === 'containsText' ? 'text' : 'number', operator: rule.getAttribute('operator') === 'lessThan' ? 'less' : rule.getAttribute('operator') === 'equal' ? 'equal' : 'greater', value: formula, value2: '', fill: 'F4E8D4', color: '173C34' });
    });
    const relsPath = sheetPath.replace(/worksheets\/([^/]+)$/, 'worksheets/_rels/$1.rels');
    const relsXml = await readXmlFile(zip, relsPath);
    if (relsXml) {
      for (const relationship of Array.from(relsXml.getElementsByTagNameNS('*', 'Relationship'))) {
        const target = relationship.getAttribute('Target') || '';
        if (relationship.getAttribute('Type')?.endsWith('/hyperlink')) {
          const location = relationship.getAttribute('Target');
          const ref = relationship.getAttribute('Id');
          const hyperlink = Array.from(sheetXml.getElementsByTagNameNS('*', 'hyperlink')).find((item) => (item.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || item.getAttribute('r:id')) === ref || item.getAttribute('location') === location);
          if (hyperlink?.getAttribute('ref')) sheet.links[hyperlink.getAttribute('ref')] = location;
        }
        if (relationship.getAttribute('Type')?.endsWith('/comments')) {
          const commentsPath = normalizeSheetPath(target, sheetPath.slice(0, sheetPath.lastIndexOf('/')));
          const commentsXml = await readXmlFile(zip, commentsPath);
          Array.from(commentsXml?.getElementsByTagNameNS('*', 'comment') || []).forEach((comment) => {
            const ref = comment.getAttribute('ref');
            const text = Array.from(comment.getElementsByTagNameNS('*', 't')).map((node) => node.textContent).join('');
            if (ref && text) sheet.comments[ref] = text;
          });
        }
        if (relationship.getAttribute('Type')?.endsWith('/drawing')) {
          const drawingPath = normalizeSheetPath(target, sheetPath.slice(0, sheetPath.lastIndexOf('/')));
          const drawingXml = await readXmlFile(zip, drawingPath);
          const drawingRelsPath = drawingPath.replace(/drawings\/([^/]+)$/, 'drawings/_rels/$1.rels');
          const drawingRels = await readXmlFile(zip, drawingRelsPath);
          const media = new Map();
          Array.from(drawingRels?.getElementsByTagNameNS('*', 'Relationship') || []).forEach((item) => media.set(item.getAttribute('Id'), normalizeSheetPath(item.getAttribute('Target') || '', drawingPath.slice(0, drawingPath.lastIndexOf('/')))));
          const anchors = [
            ...Array.from(drawingXml?.getElementsByTagNameNS('*', 'oneCellAnchor') || []),
            ...Array.from(drawingXml?.getElementsByTagNameNS('*', 'twoCellAnchor') || [])
          ];
          for (const anchor of anchors) {
            const from = anchor.getElementsByTagNameNS('*', 'from')[0];
            const blip = anchor.getElementsByTagNameNS('*', 'blip')[0];
            const extent = anchor.getElementsByTagNameNS('*', 'ext')[0];
            const embed = blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed') || blip?.getAttribute('r:embed');
            const mediaPath = media.get(embed);
            const mediaFile = mediaPath ? zip.file(mediaPath) : null;
            if (!from || !mediaFile) continue;
            const row = Number(from.getElementsByTagNameNS('*', 'row')[0]?.textContent || 0);
            const column = Number(from.getElementsByTagNameNS('*', 'col')[0]?.textContent || 0);
            const extension = mediaPath.endsWith('.png') ? 'png' : mediaPath.endsWith('.gif') ? 'gif' : mediaPath.endsWith('.webp') ? 'webp' : 'jpeg';
            const base64 = await mediaFile.async('base64');
            sheet.importedImages.push({ dataUrl: `data:image/${extension};base64,${base64}`, sheet: sheet.name, row, col: column, width: Math.round(Number(extent?.getAttribute('cx') || 320 * 9525) / 9525), height: Math.round(Number(extent?.getAttribute('cy') || 220 * 9525) / 9525) });
          }
        }
      }
    }
    sheets.push(sheet);
  }
  if (!sheets.length) throw new Error('工作簿中没有可读取的工作表');
  return sheets;
}

async function loadImportedSheet() {
  const doc = window.jianzuoApp.activeDoc;
  if (!doc?.arrayBuffer) return;
  const origin = state;
  const generation = documentGeneration;
  const request = ++loadRequest;
  const current = () => request === loadRequest && isCurrentDocument(origin, generation, doc);
  // Let bindSheet return its cleanup before even a synchronous CSV import renders.
  await Promise.resolve();
  if (!current()) return;
  try {
    const extension = getExtension(doc.fileName);
    let warnings = [];
    let sheets;
    if (extension === '.csv') {
      const rows = parseCsv(readText(doc.arrayBuffer));
      const sheet = emptySheet(doc.name || 'CSV');
      sheet.rows = Math.max(1, rows.length);
      sheet.cols = Math.min(MAX_COLS, Math.max(1, ...rows.map((row) => row.length)));
      rows.forEach((row, rowIndex) => row.slice(0, MAX_COLS).forEach((value, columnIndex) => {
        if (value !== '') sheet.cells[cellName(rowIndex, columnIndex)] = value;
      }));
      sheets = [sheet];
    } else if (extension === '.xls') {
      const imported = await importXls(doc.arrayBuffer, { maxRows: MAX_ROWS, maxColumns: MAX_COLS });
      sheets = imported.sheets;
      warnings = imported.warnings;
    } else {
      sheets = await importXlsx(doc.arrayBuffer);
    }
    if (!current()) return;
    state.sheets = sheets;
    state.loadError = '';
    state.images = state.sheets.flatMap((sheet) => sheet.importedImages || []);
    state.sheets.forEach((sheet) => { delete sheet.importedImages; });
    state.loading = false;
    window.jianzuoApp.render();
    toast(`已打开 ${state.sheets.length} 个工作表${warnings.length ? `；${warnings.join('；')}` : ''}`, warnings.length ? 'error' : 'success');
  } catch (error) {
    if (!current()) return;
    console.error(error);
    state.loading = false;
    state.loadError = error.message;
    window.jianzuoApp.render();
    toast(`表格读取失败：${error.message}`, 'error');
  }
}

function exportedValue(reference, activeSheet, stack = new Set(), workbookState = state) {
  const separator = reference.lastIndexOf('!');
  const sheetName = separator >= 0 ? reference.slice(0, separator).replace(/^'|'$/g, '') : activeSheet;
  const cellReference = (separator >= 0 ? reference.slice(separator + 1) : reference).toUpperCase();
  const sheet = workbookState.sheets.find((item) => item.name.toLowerCase() === sheetName.toLowerCase()) || workbookState.sheets.find((item) => item.name === activeSheet);
  const raw = sheet?.cells[cellReference] ?? '';
  if (typeof raw !== 'string' || !raw.startsWith('=')) return raw;
  const key = `${sheetName}!${cellReference}`;
  if (stack.has(key)) throw new Error('循环引用');
  const next = new Set(stack);
  next.add(key);
  return evaluateFormula(raw, (target) => exportedValue(target, sheetName, next, workbookState), next);
}

async function addWorkbookFilterCriteria(buffer, workbookState = structuredClone(state)) {
  if (!workbookState.sheets.some((sheet) => normalizeFilter(sheet) && Object.keys(sheet.filter.columns || {}).length)) return buffer;
  const zip = await JSZip.loadAsync(buffer);
  const namespace = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const element = (document, name, attributes = {}, text = null) => {
    const node = document.createElementNS(namespace, name);
    Object.entries(attributes).forEach(([key, value]) => node.setAttribute(key, String(value)));
    if (text !== null) node.textContent = String(text);
    return node;
  };
  for (const [index, sheet] of workbookState.sheets.entries()) {
    const filter = normalizeFilter(sheet);
    const rules = Object.entries(filter?.columns || {});
    if (!rules.length) continue;
    const sheetPath = `xl/worksheets/sheet${index + 1}.xml`;
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;
    const xml = new DOMParser().parseFromString(await sheetFile.async('string'), 'application/xml');
    const autoFilter = xml.getElementsByTagNameNS('*', 'autoFilter')[0];
    if (!autoFilter) continue;
    const bounds = rangeIndices(autoFilter.getAttribute('ref') || '');
    for (const [column, rule] of rules) {
      const relativeColumn = Number(column) - (bounds?.minColumn || 0);
      if (!bounds || relativeColumn < 0 || Number(column) > bounds.maxColumn) continue;
      const filterColumn = element(xml, 'filterColumn', { colId: relativeColumn });
      if (rule.kind === 'values' || rule.kind === 'color') {
        const values = [...new Set(rule.kind === 'color' ? rule.values || [] : rule.values || [])];
        const filters = element(xml, 'filters');
        if (values.includes('')) filters.setAttribute('blank', '1');
        const nonblank = values.filter((value) => value !== '');
        if (nonblank.length) filters.setAttribute('count', nonblank.length);
        nonblank.forEach((value) => filters.append(element(xml, 'filter', { val: value })));
        filterColumn.append(filters);
      } else if (rule.kind === 'condition') {
        if (rule.operator === 'blank') {
          filterColumn.append(element(xml, 'filters', { blank: '1' }));
        } else {
          const customFilters = element(xml, 'customFilters');
          const operatorMap = { greater: 'greaterThan', less: 'lessThan', greaterOrEqual: 'greaterThanOrEqual', lessOrEqual: 'lessThanOrEqual', before: 'lessThan', after: 'greaterThan', equal: 'equal', notEqual: 'notEqual' };
          const addCustom = (operator, value) => customFilters.append(element(xml, 'customFilter', { operator, val: value }));
          const addCondition = (condition) => {
            if (rule.dataType === 'text' && condition.operator === 'contains') addCustom('equal', `*${condition.value}*`);
            else if (rule.dataType === 'text' && condition.operator === 'notContains') addCustom('notEqual', `*${condition.value}*`);
            else if (rule.dataType === 'text' && condition.operator === 'begins') addCustom('equal', `${condition.value}*`);
            else if (rule.dataType === 'text' && condition.operator === 'ends') addCustom('equal', `*${condition.value}`);
            else if (condition.operator === 'notBlank') addCustom('notEqual', '');
            else addCustom(operatorMap[condition.operator] || 'equal', condition.value);
          };
          if (rule.conditions?.length) {
            customFilters.setAttribute('and', rule.conjunction === 'and' ? '1' : '0');
            rule.conditions.forEach(addCondition);
          } else if (rule.operator === 'between') {
            customFilters.setAttribute('and', '1');
            addCustom('greaterThanOrEqual', rule.value);
            addCustom('lessThanOrEqual', rule.value2);
          } else if (rule.operator === 'outside') {
            customFilters.setAttribute('and', '0');
            addCustom('lessThan', rule.value);
            addCustom('greaterThan', rule.value2);
          } else addCondition(rule);
          filterColumn.append(customFilters);
        }
      }
      autoFilter.append(filterColumn);
    }
    zip.file(sheetPath, new XMLSerializer().serializeToString(xml));
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}

async function createWorkbookBlob(workbookState = structuredClone(state)) {
  const ExcelJS = (await import('exceljs')).default;
  const workbook = new ExcelJS.Workbook();
  workbook.creator = '简作 Office';
  workbook.created = new Date();
  workbook.properties.date1904 = workbookState.sheets.some((sheet) => sheet.date1904);
  workbookState.sheets.forEach((sheet) => {
    const worksheet = workbook.addWorksheet(sheet.name.slice(0, 31) || 'Sheet1');
    Object.entries(sheet.cells).forEach(([reference, raw]) => {
      let value = raw;
      if (typeof raw === 'string' && raw.startsWith('=')) {
        let result;
        try { result = exportedValue(reference, sheet.name, new Set(), workbookState); } catch { result = '#ERROR'; }
        value = { formula: raw.slice(1), result };
      } else if (sheet.links[reference]) {
        value = { text: String(raw ?? ''), hyperlink: sheet.links[reference] };
      }
      const cell = worksheet.getCell(reference);
      cell.value = value;
      const style = sheet.styles[reference] || {};
      const font = {};
      if (style.bold) font.bold = true;
      if (style.italic) font.italic = true;
      if (style.underline) font.underline = true;
      if (style.strike) font.strike = true;
      if (style.size) font.size = style.size;
      if (style.fontFamily) font.name = style.fontFamily;
      if (style.color) font.color = { argb: `FF${style.color.replace('#', '')}` };
      cell.font = font;
      if (style.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${style.fill.replace('#', '')}` } };
      const alignment = {};
      if (style.align) alignment.horizontal = style.align;
      if (style.valign) alignment.vertical = style.valign;
      if (style.wrap) alignment.wrapText = true;
      if (Object.keys(alignment).length) cell.alignment = alignment;
      const border = {};
      for (const side of ['top', 'right', 'bottom', 'left']) {
        const value = style.border?.[side];
        if (value && value.style !== 'none') border[side] = { style: value.style === 'thick' ? 'medium' : 'thin', color: { argb: `FF${(value.color || '7A827B').replace('#', '')}` } };
      }
      if (Object.keys(border).length) cell.border = border;
      if (style.format === 'currency') cell.numFmt = '"¥" #,##0.00';
      if (style.format === 'percent') cell.numFmt = '0.0%';
      if (style.format === 'decimal') cell.numFmt = '0.00';
      if (style.format === 'integer') cell.numFmt = '#,##0';
      if (style.format === 'date') cell.numFmt = 'yyyy-mm-dd';
      if (style.format === 'time') cell.numFmt = 'hh:mm';
      if (style.format === 'datetime') cell.numFmt = 'yyyy-mm-dd hh:mm';
      if (sheet.comments[reference]) cell.note = sheet.comments[reference];
    });
    for (const range of sheet.merges || []) worksheet.mergeCells(range);
    const filter = normalizeFilter(sheet);
    const hiddenRows = new Set([...(sheet.hiddenRows || []), ...(filter?.hiddenRows || [])]);
    for (const row of hiddenRows) worksheet.getRow(row + 1).hidden = true;
    for (const column of sheet.hiddenCols || []) worksheet.getColumn(column + 1).hidden = true;
    if (sheet.freeze?.row || sheet.freeze?.col) {
      worksheet.views = [{ state: 'frozen', xSplit: sheet.freeze.col, ySplit: sheet.freeze.row, topLeftCell: cellName(sheet.freeze.row, sheet.freeze.col) }];
    }
    if (filter) worksheet.autoFilter = filter.range || filterRange(sheet);
    for (const [range, rule] of Object.entries(sheet.validations || {})) {
      if (rule.type === 'none') continue;
      if (rule.type === 'list') worksheet.dataValidations.add(range, { type: 'list', allowBlank: true, formulae: [`"${rule.values.join(',')}"`] });
      else worksheet.dataValidations.add(range, { type: rule.type === 'whole' ? 'whole' : rule.type === 'decimal' ? 'decimal' : 'textLength', operator: 'between', allowBlank: true, formulae: [String(rule.min), String(rule.max)] });
    }
    for (const rule of sheet.conditionalFormats || []) {
      const fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${rule.fill.replace('#', '')}` } };
      const font = rule.color ? { color: { argb: `FF${rule.color.replace('#', '')}` } } : undefined;
      let format;
      if (rule.type === 'duplicate') format = { type: 'duplicateValues', formulae: [rule.range], fill, font };
      else if (rule.type === 'text') format = { type: 'containsText', operator: 'containsText', text: rule.value, formulae: [`NOT(ISERROR(SEARCH("${rule.value.replace(/"/g, '""')}",${rule.range.split(':')[0]})))`], fill, font };
      else format = { type: 'cellIs', operator: rule.operator === 'greater' ? 'greaterThan' : rule.operator === 'less' ? 'lessThan' : rule.operator, formulae: rule.operator === 'between' ? [rule.value, rule.value2] : [rule.value], fill, font };
      worksheet.addConditionalFormatting({ ref: rule.range, rules: [format] });
    }
    const pageMargin = { narrow: 0.25, normal: 0.7, wide: 1 }[sheet.page?.margins] ?? 0.7;
    worksheet.pageSetup = {
      orientation: sheet.page?.orientation || 'portrait',
      paperSize: sheet.page?.paper === 'A3' ? 8 : sheet.page?.paper === 'Letter' ? 1 : 9,
      margins: { left: pageMargin, right: pageMargin, top: pageMargin, bottom: pageMargin, header: 0.3, footer: 0.3 },
      showGridLines: Boolean(sheet.page?.printGridlines),
      showRowColHeaders: Boolean(sheet.page?.printHeadings)
    };
    if (sheet.page?.printArea) worksheet.pageSetup.printArea = sheet.page.printArea;
    if (sheet.page?.printTitlesRow) worksheet.pageSetup.printTitlesRow = sheet.page.printTitlesRow;
    if (sheet.page?.printTitlesColumn) worksheet.pageSetup.printTitlesColumn = sheet.page.printTitlesColumn;
    const sheetImages = (workbookState.images || []).filter((image) => image.sheet === sheet.name);
    for (const image of sheetImages) {
      const imageId = workbook.addImage({ base64: image.dataUrl.split(',')[1], extension: image.dataUrl.startsWith('data:image/png') ? 'png' : 'jpeg' });
      worksheet.addImage(imageId, { tl: { col: image.col, row: image.row }, ext: { width: image.width, height: image.height } });
    }
  });
  for (const [index, chart] of workbookState.charts.entries()) {
    const worksheet = workbook.addWorksheet(`图表${index + 1}`);
    const imageId = workbook.addImage({ base64: await chartPng(chart), extension: 'png' });
    worksheet.addImage(imageId, { tl: { col: 0, row: 0 }, ext: { width: 1040, height: 560 } });
  }
  const buffer = await workbook.xlsx.writeBuffer();
  const filteredBuffer = await addWorkbookFilterCriteria(buffer, workbookState);
  return new Blob([filteredBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

async function saveDocument() {
  if (state.loading || state.loadError) return null;
  commitFormulaEdit();
  state.name = document.querySelector('.document-title')?.value.trim() || state.name || '未命名表格';
  const origin = state;
  const generation = documentGeneration;
  const doc = window.jianzuoApp.activeDoc;
  const saved = structuredClone(state);
  const current = () => isCurrentDocument(origin, generation, doc);
  try {
    const blob = await createWorkbookBlob(saved);
    if (!current()) return null;
    const filePath = await saveBlob(blob, `${saved.name}.xlsx`, [{ name: 'Excel 工作簿', extensions: ['xlsx'] }]);
    if (!filePath) return null;
    // A completed save belongs to its original document, never the current tab.
    window.jianzuoApp.rememberDocument(doc?.id, blob, `${saved.name}.xlsx`);
    addRecent({ id: doc?.id, name: saved.name, type: 'sheet', path: window.jianzuo ? filePath : '', size: `${Math.max(1, Math.round(blob.size / 1024))} KB` });
    if (!current()) return filePath;
    state.path = window.jianzuo ? filePath : '';
    if (state.revision === saved.revision) {
      state.dirty = false;
      clearTimeout(inputHistoryTimer);
      inputSnapshotPending = false;
      const status = document.querySelector('[data-save-status]');
      if (status) status.textContent = '已保存到本地';
      window.jianzuoApp?.documentSaved?.();
    }
    toast(state.dirty ? '已保存快照，后续更改尚未保存' : '工作簿已保存');
    return filePath;
  } catch (error) {
    if (current()) toast(`保存失败：${error.message}`, 'error');
    return null;
  }
}

async function exportSheet(format) {
  if (state.loading || state.loadError) return null;
  commitFormulaEdit();
  const origin = state;
  const generation = documentGeneration;
  const doc = window.jianzuoApp.activeDoc;
  const current = () => isCurrentDocument(origin, generation, doc);
  const name = document.querySelector('.document-title').value.trim() || '未命名表格';
  try {
    if (format === 'pdf') {
      const filePath = await exportPdfFile({ html: sheetPrintHtml(name), suggestedName: name, options: sheetPdfOptions() });
      if (filePath && current()) toast('已导出 PDF');
      return filePath || null;
    }
    let blob;
    let extension = format;
    let label = format.toUpperCase();
    if (format === 'xlsx') {
      blob = await createWorkbookBlob();
      label = 'XLSX';
    } else if (format === 'csv' || format === 'tsv') {
      const sheet = currentSheet();
      const delimiter = format === 'csv' ? ',' : '\t';
      const escape = (value) => {
        const text = String(value ?? '');
        return text.includes(delimiter) || /["\n\r]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
      };
      const lines = Array.from({ length: sheet.rows }, (_, row) => Array.from({ length: sheet.cols }, (_, column) => escape(displaySheetCell(sheet, row, column))).join(delimiter));
      blob = new Blob(['\ufeff' + lines.join('\r\n')], { type: `${format === 'csv' ? 'text/csv' : 'text/tab-separated-values'};charset=utf-8` });
    } else if (format === 'html') {
      blob = new Blob([spreadsheetHtml(name, state.sheets, displaySheetCell)], { type: 'text/html;charset=utf-8' });
      label = 'HTML';
    } else if (format === 'xml') {
      blob = new Blob([spreadsheetXml(name, state.sheets, displaySheetCell)], { type: 'application/xml;charset=utf-8' });
      label = 'XML';
    } else {
      throw new Error('不支持的导出格式');
    }
    if (!current()) return null;
    const filters = [{ name: label, extensions: [extension] }];
    const filePath = await saveBlob(blob, `${name}.${extension}`, filters);
    if (filePath && current()) toast(`已导出 ${label}`);
    return filePath;
  } catch (error) {
    console.error(error);
    if (current()) toast(`导出失败：${error.message}`, 'error');
    return null;
  }
}

function exportCsv() {
  return exportSheet('csv');
}

function registerSheetWorkspace() {
  const origin = state;
  const generation = documentGeneration;
  const doc = window.jianzuoApp.activeDoc;
  const current = () => isCurrentDocument(origin, generation, doc);
  window.jianzuoApp.registerWorkspace('sheet', {
    ready: () => current() && !state.loading,
    get loadError() { return origin.loadError || ''; },
    save: () => current() ? saveDocument() : null,
    templatePayload: () => JSON.stringify({ sheets: structuredClone(origin.sheets), charts: structuredClone(origin.charts || []), images: structuredClone(origin.images || []) }),
    snapshot: () => ({ type: 'sheet', name: origin.name, activeSheet: origin.sheets[origin.activeSheet].name, selection: current() ? selectionLabel() : '', zoom: origin.zoom, sheets: structuredClone(origin.sheets), charts: structuredClone(origin.charts), images: structuredClone(origin.images || []) }),
    apply: (args) => {
      if (!current() || state.loading || state.loadError) throw new Error('表格尚未就绪或已切换');
      commitFormulaEdit();
      if (args.sheet) {
        const index = state.sheets.findIndex((item) => item.name === args.sheet);
        if (index < 0) throw new Error(`未找到工作表：${args.sheet}`);
        state.activeSheet = index;
      }
      const sheet = currentSheet();
      snapshot();
      if (Array.isArray(args.rows)) {
        sheet.cells = {};
        sheet.styles = {};
        sheet.merges = [];
        sheet.comments = {};
        sheet.links = {};
        sheet.validations = {};
        sheet.conditionalFormats = [];
        sheet.rows = Math.max(1, Math.min(MAX_ROWS, args.rows.length));
        sheet.cols = args.rows.length ? Math.max(1, Math.min(MAX_COLS, ...args.rows.map((row) => row.length))) : 1;
        args.rows.slice(0, MAX_ROWS).forEach((row, rowIndex) => row.slice(0, MAX_COLS).forEach((value, columnIndex) => {
          if (value !== '' && value !== undefined && value !== null) sheet.cells[cellName(rowIndex, columnIndex)] = coerceCellValue(value);
        }));
      }
      if (args.cells) for (const [reference, value] of Object.entries(args.cells)) sheet.cells[reference] = coerceCellValue(value);
      if (args.styles) Object.assign(sheet.styles, args.styles);
      if (Array.isArray(args.merges)) sheet.merges = [...new Set([...(sheet.merges || []), ...args.merges])];
      if (args.comments) Object.assign(sheet.comments, args.comments);
      if (args.validations) Object.assign(sheet.validations, args.validations);
      if (Array.isArray(args.conditionalFormats)) sheet.conditionalFormats = [...(sheet.conditionalFormats || []), ...args.conditionalFormats];
      markDirty();
      window.jianzuoApp.render();
      return { type: 'sheet', name: state.name, activeSheet: sheet.name, cells: sheet.cells };
    }
  });
}

export function bindSheet() {
  registerSheetWorkspace();
  const grid = document.querySelector('.sheet-grid-wrap');
  if (!grid) {
    loadImportedSheet();
    return () => { clearSheetTimers(); loadRequest += 1; };
  }
  const title = document.querySelector('.document-title');
  const handleConditionalScroll = () => scheduleConditionalFormatting();
  grid.addEventListener('scroll', handleConditionalScroll, { passive: true });
  scheduleConditionalFormatting();
  title.addEventListener('input', () => { state.name = title.value; markDirty(); });
  document.querySelector('[data-editor-home]').addEventListener('click', () => window.jianzuoApp.navigate('home'));

  let dragging = false;
  const handleCellMouseDown = (event) => {
    const cell = event.target.closest('td[data-row]');
    if (!cell || event.button !== 0) return;
    event.preventDefault();
    closeCellMenu();
    clearTimeout(inputHistoryTimer);
    inputSnapshotPending = false;
    const row = Number(cell.dataset.row);
    const column = Number(cell.dataset.col);
    if (!event.shiftKey) state.selectionAnchor = { row, column };
    selectCell(row, column, { extend: event.shiftKey, anchor: !event.shiftKey });
    dragging = true;
  };
  const handleDocumentMouseUp = () => {
    if (!dragging) return;
    dragging = false;
    document.querySelector(`.sheet-grid td[data-row="${state.selected.row}"][data-col="${state.selected.column}"]`)?.focus({ preventScroll: true });
  };
  grid.addEventListener('mousedown', handleCellMouseDown);
  grid.addEventListener('mouseover', (event) => {
    if (!dragging) return;
    const cell = event.target.closest('td[data-row]');
    if (cell) selectCell(Number(cell.dataset.row), Number(cell.dataset.col), { anchor: false });
  });
  document.addEventListener('mouseup', handleDocumentMouseUp);
  grid.addEventListener('focusin', (event) => {
    const cell = event.target.closest('td[data-row]');
    if (cell && !cell.classList.contains('in-selection')) selectCell(Number(cell.dataset.row), Number(cell.dataset.col));
  });
  grid.addEventListener('click', (event) => {
    const filterButton = event.target.closest('[data-filter-column]');
    if (filterButton) {
      event.stopPropagation();
      openFilterPopover(Number(filterButton.dataset.filterColumn), filterButton);
      return;
    }
    const removeImage = event.target.closest('[data-remove-image]');
    if (removeImage) {
      snapshot();
      state.images.splice(Number(removeImage.dataset.removeImage), 1);
      markDirty();
      window.jianzuoApp.render();
      return;
    }
    const cell = event.target.closest('td[data-row]');
    if (cell && formatPainter) {
      applyStyle(JSON.parse(JSON.stringify(formatPainter)));
      formatPainter = null;
      document.querySelectorAll('[data-sheet-action="format-painter"]').forEach((button) => button.classList.remove('is-selected'));
      toast('格式已应用');
      return;
    }
    if (cell && (event.ctrlKey || event.metaKey)) {
      const reference = cellName(Number(cell.dataset.row), Number(cell.dataset.col));
      const url = currentSheet().links[reference];
      if (url && window.jianzuo?.openExternal) window.jianzuo.openExternal(url).catch((error) => toast(error.message, 'error'));
      return;
    }
    const header = event.target.closest('[data-select-cell]');
    if (!header) return;
    const [row, column] = header.dataset.selectCell.split(',').map(Number);
    const sheet = currentSheet();
    if (header.classList.contains('row-header')) selectRange(row, 0, row, sheet.cols - 1);
    else if (header.classList.contains('column-header')) selectRange(0, column, sheet.rows - 1, column);
    else selectCell(row, column);
  });
  if (document.querySelector('[data-select-all]')) document.querySelector('[data-select-all]').addEventListener('click', selectAll);
  grid.addEventListener('input', (event) => {
    const cell = event.target.closest('td[data-row]');
    if (!cell) return;
    const reference = cellName(Number(cell.dataset.row), Number(cell.dataset.col));
    const nextValue = cell.textContent;
    const invalid = validationError(reference, nextValue);
    if (invalid) {
      cell.textContent = displayCell(Number(cell.dataset.row), Number(cell.dataset.col));
      toast(invalid, 'error');
      return;
    }
    recordInput();
    currentSheet().cells[reference] = coerceCellValue(nextValue);
    if (reference === cellName(state.selected.row, state.selected.column)) document.querySelector('[data-formula-input]').value = cell.textContent;
    markDirty();
    clearTimeout(recalcTimer);
    recalcTimer = setTimeout(refreshFormulaCells, 250);
  });
  grid.addEventListener('keydown', (event) => {
    const cell = event.target.closest('td[data-row]');
    if (!cell) return;
    const modifier = event.ctrlKey || event.metaKey;
    const key = event.key.toLowerCase();
    if (modifier && key === 'z') {
      event.preventDefault();
      if (event.shiftKey) redo(); else undo();
      return;
    }
    if (modifier && key === 'y') {
      event.preventDefault();
      redo();
      return;
    }
    if (modifier && key === 'a') {
      event.preventDefault(); selectAll(); return;
    }
    if (modifier && key === 'c') {
      event.preventDefault(); copySelection(); return;
    }
    if (modifier && key === 'x') {
      event.preventDefault(); copySelection(true); return;
    }
    if (modifier && key === 'v') {
      event.preventDefault();
      if (event.shiftKey) openPasteSpecial(); else pasteSelection();
      return;
    }
    if (modifier && key === 'f') {
      event.preventDefault(); openFindReplace(); return;
    }
    if (modifier && event.shiftKey && key === 'l') {
      event.preventDefault();
      openFilterMenu(document.querySelector(`.sheet-grid td[data-row="${state.selected.row}"][data-col="${state.selected.column}"]`) || document.body);
      return;
    }
    if (modifier && key === 'e') {
      event.preventDefault();
      formatPainter = formatPainter ? null : JSON.parse(JSON.stringify(currentSheet().styles[cellName(state.selected.row, state.selected.column)] || {}));
      document.querySelectorAll('[data-sheet-action="format-painter"]').forEach((button) => button.classList.toggle('is-selected', Boolean(formatPainter)));
      toast(formatPainter ? '格式刷已开启，点击目标单元格应用' : '格式刷已关闭');
      return;
    }
    if (modifier && ['b', 'i', 'u'].includes(key)) {
      event.preventDefault();
      const reference = cellName(state.selected.row, state.selected.column);
      const styleKey = key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline';
      applyStyle({ [styleKey]: !currentSheet().styles[reference]?.[styleKey] });
      return;
    }
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault(); clearSelection(); return;
    }
    if (event.key === 'Escape') {
      event.preventDefault(); selectCell(state.selected.row, state.selected.column, { focus: true }); return;
    }
    const movements = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (movements[event.key]) {
      event.preventDefault();
      const [row, column] = movements[event.key];
      const sheet = currentSheet();
      const step = modifier ? Math.max(1, sheet.rows - 1) : 1;
      const columnStep = modifier ? Math.max(1, sheet.cols - 1) : 1;
      selectCell(state.selected.row + row * (row ? step : 1), state.selected.column + column * (column ? columnStep : 1), { focus: true, extend: event.shiftKey, anchor: false });
      return;
    }
    if (event.key === 'Home' || event.key === 'End') {
      event.preventDefault();
      const column = event.key === 'Home' ? 0 : currentSheet().cols - 1;
      selectCell(state.selected.row, column, { focus: true, extend: event.shiftKey, anchor: false });
      return;
    }
    if (event.key === 'Enter' || event.key === 'Tab') {
      event.preventDefault();
      const direction = event.key === 'Enter' ? [1, 0] : [0, event.shiftKey ? -1 : 1];
      selectCell(state.selected.row + direction[0], state.selected.column + direction[1], true);
    }
  });

  grid.addEventListener('contextmenu', (event) => {
    const cell = event.target.closest('td[data-row]');
    if (cell) openCellMenu(event, Number(cell.dataset.row), Number(cell.dataset.col));
  });
  const handleMenuClick = (event) => {
    const tabButton = event.target.closest('[data-sheet-tab-command]');
    if (tabButton) {
      const index = Number(tabButton.dataset.sheetIndex);
      const command = tabButton.dataset.sheetTabCommand;
      closeSheetDialog();
      if (command === 'rename') renameSheet(index);
      if (command === 'duplicate') duplicateSheet(index);
      if (command === 'delete') deleteSheet(index);
      return;
    }
    const button = event.target.closest('[data-cell-command]');
    if (!button) return;
    const command = button.dataset.cellCommand;
    closeCellMenu();
    if (command === 'copy') copySelection();
    if (command === 'cut') copySelection(true);
    if (command === 'paste') pasteSelection();
    if (command === 'paste-special') openPasteSpecial();
    if (command === 'format-painter') {
      formatPainter = JSON.parse(JSON.stringify(currentSheet().styles[cellName(state.selected.row, state.selected.column)] || {}));
      toast('格式刷已开启，点击目标单元格应用');
    }
    if (command === 'clear') clearSelection();
    if (command === 'clear-style') clearSelection(true);
    if (command === 'merge') mergeSelection();
    if (command === 'unmerge') unmergeSelection();
    if (command === 'border-all') applyBorder('all');
    if (command === 'border-none') applyBorder('none');
    if (command === 'wrap') applyStyle({ wrap: !currentSheet().styles[cellName(state.selected.row, state.selected.column)]?.wrap });
    if (command === 'insert-row-above') insertRows(state.selected.row);
    if (command === 'insert-row-below') insertRows(state.selected.row + 1);
    if (command === 'insert-col-left') insertColumns(state.selected.column);
    if (command === 'insert-col-right') insertColumns(state.selected.column + 1);
    if (command === 'hide-row' || command === 'hide-column') {
      const bounds = selectionBounds();
      snapshot();
      const target = command === 'hide-row' ? 'hiddenRows' : 'hiddenCols';
      const start = command === 'hide-row' ? bounds.minRow : bounds.minColumn;
      const end = command === 'hide-row' ? bounds.maxRow : bounds.maxColumn;
      currentSheet()[target] = [...new Set([...(currentSheet()[target] || []), ...Array.from({ length: end - start + 1 }, (_, index) => start + index)])];
      markDirty();
      window.jianzuoApp.render();
    }
    if (command === 'unhide-all') {
      snapshot();
      currentSheet().hiddenRows = [];
      currentSheet().hiddenCols = [];
      markDirty();
      window.jianzuoApp.render();
    }
    if (command === 'delete-row') deleteRow();
    if (command === 'delete-column') deleteColumn();
    if (command === 'bold') {
      const reference = cellName(state.selected.row, state.selected.column);
      applyStyle({ bold: !currentSheet().styles[reference]?.bold });
    }
    if (command === 'format-currency') applyStyle({ format: 'currency' });
    if (command === 'format-percent') applyStyle({ format: 'percent' });
    if (command === 'conditional') openConditionalDialog();
    if (command === 'validation') openValidationDialog();
    if (command === 'comment') openCommentDialog();
    if (command === 'link') openLinkDialog();
    if (command === 'filter') openColumnFilter(state.selected.column, document.querySelector(`.sheet-grid td[data-row="${state.selected.row}"][data-col="${state.selected.column}"]`) || document.body);
    if (command === 'freeze-current') freezePanes('current');
    if (['sum', 'average', 'count'].includes(command)) selectionSummary(command.toUpperCase());
    if (command === 'sort-asc') sortSelected(false);
    if (command === 'sort-desc') sortSelected(true);
  };
  const handleOutsideClick = (event) => {
    if (!event.target.closest('.cell-context-menu')) closeCellMenu();
    if (!event.target.closest('.sheet-popover') && !event.target.closest('.sheet-modal')) document.querySelector('.sheet-popover')?.remove();
  };
  document.addEventListener('click', handleMenuClick);
  document.addEventListener('mousedown', handleOutsideClick);

  document.querySelector('[data-formula-input]').addEventListener('input', () => {
    if (state?.loading) return;
    formulaEditPending = true;
    state.dirty = true;
    const status = document.querySelector('[data-save-status]');
    if (status) status.textContent = '正在编辑当前单元格';
    window.jianzuoApp?.documentChanged?.();
  });
  document.querySelector('[data-formula-input]').addEventListener('change', () => {
    formulaEditPending = true;
    commitFormulaEdit();
  });
  document.querySelectorAll('[data-style]').forEach((button) => button.addEventListener('click', () => {
    const key = button.dataset.style;
    applyStyle({ [key]: !currentSheet().styles[cellName(state.selected.row, state.selected.column)]?.[key] });
  }));
  document.querySelectorAll('[data-align]').forEach((button) => button.addEventListener('click', () => applyStyle({ align: button.dataset.align })));
  document.querySelector('[data-cell-format]')?.addEventListener('change', (event) => applyStyle({ format: event.target.value }));
  document.querySelectorAll('[data-format-preset]').forEach((button) => button.addEventListener('click', () => applyStyle({ format: button.dataset.formatPreset })));
  document.querySelector('[data-fill-color]')?.addEventListener('input', (event) => applyStyle({ fill: event.target.value.replace('#', '') }));
  document.querySelector('[data-text-color]')?.addEventListener('input', (event) => applyStyle({ color: event.target.value.replace('#', '') }));
  document.querySelector('[data-font-family]')?.addEventListener('change', (event) => applyStyle({ fontFamily: event.target.value }));
  document.querySelector('[data-font-size]')?.addEventListener('change', (event) => applyStyle({ size: Number(event.target.value) }));
  document.querySelectorAll('[data-border]').forEach((button) => button.addEventListener('click', () => applyBorder(button.dataset.border)));
  document.querySelectorAll('[data-row-action]').forEach((button) => button.addEventListener('click', () => button.dataset.rowAction === 'add' ? addRow() : deleteRow()));
  document.querySelectorAll('[data-col-action]').forEach((button) => button.addEventListener('click', () => button.dataset.colAction === 'add' ? addColumn() : deleteColumn()));
  document.querySelectorAll('[data-sort]').forEach((button) => button.addEventListener('click', () => sortSelected(button.dataset.sort === 'desc')));
  document.querySelectorAll('[data-sheet-command]').forEach((button) => button.addEventListener('click', () => button.dataset.sheetCommand === 'undo' ? undo() : redo()));
  document.querySelectorAll('[data-freeze]').forEach((button) => button.addEventListener('click', () => freezePanes(button.dataset.freeze)));
  document.querySelectorAll('[data-zoom]').forEach((button) => button.addEventListener('click', () => {
    if (button.dataset.zoom === 'in') setZoom(state.zoom + 10);
    if (button.dataset.zoom === 'out') setZoom(state.zoom - 10);
    if (button.dataset.zoom === 'reset') setZoom(100);
  }));
  document.querySelectorAll('[data-page-orientation]').forEach((button) => button.addEventListener('click', () => {
    snapshot(); currentSheet().page.orientation = button.dataset.pageOrientation; markDirty(); window.jianzuoApp.render(); toast('页面方向已更新');
  }));
  document.querySelector('[data-page-paper]')?.addEventListener('change', (event) => {
    snapshot(); currentSheet().page.paper = event.target.value; markDirty();
  });
  document.querySelector('[data-page-margins]')?.addEventListener('change', (event) => {
    snapshot(); currentSheet().page.margins = event.target.value; markDirty();
  });
  document.querySelectorAll('[data-page-toggle]').forEach((button) => button.addEventListener('click', () => {
    snapshot();
    const key = button.dataset.pageToggle;
    currentSheet().page[key] = !currentSheet().page[key];
    markDirty();
    window.jianzuoApp.render();
  }));
  document.querySelectorAll('[data-sheet-action]').forEach((button) => button.addEventListener('click', () => {
    const action = button.dataset.sheetAction;
    const aiPrompts = {
      'ai-chat': '请查看当前表格，告诉我可以帮你做什么。',
      'ai-formula': `请为当前选中的 ${selectionLabel()} 单元格编写合适的公式，并说明用途。`,
      'ai-organize': '请整理当前表格：统一表头、日期和数字格式，清理多余空格，保留原始数据含义。',
      'ai-conditional': '请根据当前数据添加合适的条件格式，突出重复值、异常值和重点行。',
      'ai-check': '请检查当前表格的数据质量、空值、重复项和公式错误，并列出可执行的修正建议。',
      'ai-summary': '请总结当前表格的关键数据、趋势和异常，并给出 3 条结论。'
    };
    if (aiPrompts[action]) { openAssistantWithPrompt(aiPrompts[action]); return; }
    if (['sum', 'average', 'count', 'min', 'max'].includes(action)) insertAggregate(action.toUpperCase());
    if (action === 'chart') openSheetChart();
    if (action === 'sort') sortSelected(false);
    if (action === 'clear') clearSelection();
    if (action === 'clear-style') clearSelection(true);
    if (action === 'copy') copySelection();
    if (action === 'cut') copySelection(true);
    if (action === 'paste') pasteSelection();
    if (action === 'paste-special') openPasteSpecial();
    if (action === 'format-painter') {
      formatPainter = formatPainter ? null : JSON.parse(JSON.stringify(currentSheet().styles[cellName(state.selected.row, state.selected.column)] || {}));
      button.classList.toggle('is-selected', Boolean(formatPainter));
      toast(formatPainter ? '格式刷已开启，点击目标单元格应用' : '格式刷已关闭');
    }
    if (action === 'font-grow' || action === 'font-shrink') {
      const current = Number(currentSheet().styles[cellName(state.selected.row, state.selected.column)]?.size || 11);
      applyStyle({ size: Math.max(8, Math.min(36, current + (action === 'font-grow' ? 1 : -1))) });
    }
    if (action === 'wrap') applyStyle({ wrap: !currentSheet().styles[cellName(state.selected.row, state.selected.column)]?.wrap });
    if (action === 'merge') mergeSelection();
    if (action === 'unmerge') unmergeSelection();
    if (action === 'find') openFindReplace();
    if (action === 'filter') openFilterMenu(button);
    if (action === 'advanced-filter') openAdvancedFilter();
    if (action === 'reapply-filter') reapplyCurrentFilters();
    if (action === 'clear-filter') clearAllFilters();
    if (action === 'duplicates') removeDuplicates();
    if (action === 'multi-sort') openMultiSort();
    if (action === 'conditional') openConditionalDialog();
    if (action === 'validation') openValidationDialog();
    if (action === 'comment') openCommentDialog();
    if (action === 'delete-comment') openCommentDialog(true);
    if (action === 'link') openLinkDialog();
    if (action === 'image') insertImage();
    if (action === 'function-library') openFunctionLibrary();
    if (action === 'formula-help') toast('示例：=SUM(B2:B8)、=VLOOKUP(A2,D2:F20,3,FALSE)、=IF(B2>=60,"达标","未达标")');
    if (action === 'error-check') {
      const errors = Object.keys(currentSheet().cells).filter((reference) => {
        if (typeof currentSheet().cells[reference] !== 'string' || !currentSheet().cells[reference].startsWith('=')) return false;
        const indices = referenceIndices(reference);
        return indices && displayCell(indices.row, indices.column).startsWith('#');
      });
      if (!errors.length) { toast('未发现公式错误'); return; }
      const indices = referenceIndices(errors[0]);
      selectCell(indices.row, indices.column, { focus: true });
      toast(`发现 ${errors.length} 个公式错误，已定位第一个`, 'error');
    }
    if (action === 'cell-style') {
      const presets = {
        header: { bold: true, fill: 'E7EEE8', color: '173C34', align: 'center', border: { top: { style: 'thin', color: '7A827B' }, bottom: { style: 'thin', color: '7A827B' }, left: { style: 'thin', color: '7A827B' }, right: { style: 'thin', color: '7A827B' } } },
        total: { bold: true, fill: 'F4E8D4', format: 'currency' },
        note: { italic: true, color: '68746D', fill: 'F3F1E8' },
        warning: { bold: true, color: 'BD5A4F', fill: 'F9E9E5' }
      };
      openSheetDialog({
        title: '单元格样式', submit: '',
        content: `<div class="sheet-choice-grid cell-style-grid"><button type="button" data-sheet-choice="header">表头<small>深绿文字 · 居中</small></button><button type="button" data-sheet-choice="total">合计<small>加粗 · 货币</small></button><button type="button" data-sheet-choice="note">注释<small>斜体 · 灰底</small></button><button type="button" data-sheet-choice="warning">警示<small>红字 · 浅红底</small></button></div>`,
        onSelect: (choice, _data, close) => { close(); applyStyle(presets[choice]); }
      });
    }
    if (action === 'insert-row-above') insertRows(state.selected.row);
    if (action === 'insert-row-below') insertRows(state.selected.row + 1);
    if (action === 'insert-col-left') insertColumns(state.selected.column);
    if (action === 'insert-col-right') insertColumns(state.selected.column + 1);
    if (action === 'new-sheet') addSheet();
    if (action === 'rename-sheet') renameSheet(state.activeSheet);
    if (action === 'duplicate-sheet') duplicateSheet(state.activeSheet);
    if (action === 'delete-sheet') deleteSheet(state.activeSheet);
    if (action === 'open-data') window.jianzuoApp.openFile();
    if (action === 'open-settings') window.jianzuoApp.navigate('settings');
    if (action === 'save-workbook') window.jianzuoApp.saveCurrent?.().then((result) => { if (!result) toast('已取消保存'); }).catch((error) => toast(`保存失败：${error.message}`, 'error'));
    if (action === 'export-workbook-csv') exportCsv();
    if (action === 'normal-view') { closeSheetDialog(); focusSelectedCell(); }
    if (action === 'gridlines') {
      snapshot();
      currentSheet().gridlines = currentSheet().gridlines === false;
      markDirty();
      document.querySelector('.sheet-grid-wrap')?.classList.toggle('hide-gridlines', currentSheet().gridlines === false);
      window.jianzuoApp.render();
    }
    if (action === 'headings') {
      snapshot();
      currentSheet().showHeadings = currentSheet().showHeadings === false;
      markDirty();
      window.jianzuoApp.render();
    }
    if (action === 'print-area') {
      snapshot(); currentSheet().page.printArea = selectionLabel(); markDirty(); toast(`打印区域已设为 ${selectionLabel()}`);
    }
    if (action === 'clear-print-area') {
      snapshot(); currentSheet().page.printArea = ''; markDirty(); toast('已取消打印区域');
    }
    if (action === 'print-titles-row' || action === 'print-titles-column') {
      snapshot();
      const key = action === 'print-titles-row' ? 'printTitlesRow' : 'printTitlesColumn';
      currentSheet().page[key] = selectedPrintTitle(action === 'print-titles-row' ? 'row' : 'column');
      markDirty();
      toast(`打印标题已设为 ${currentSheet().page[key]}`);
    }
    if (action === 'clear-print-titles') {
      snapshot(); currentSheet().page.printTitlesRow = ''; currentSheet().page.printTitlesColumn = ''; markDirty(); toast('已清除打印标题');
    }
    if (action === 'print-preview') openPagePreview();
  }));
  document.querySelectorAll('[data-sheet-panel]').forEach((button) => button.addEventListener('click', () => {
    state.ribbonPanel = button.dataset.sheetPanel;
    document.querySelectorAll('[data-sheet-panel]').forEach((tab) => tab.classList.toggle('is-active', tab === button));
    document.querySelectorAll('.sheet-ribbon').forEach((panel) => panel.classList.toggle('ribbon-hidden', !panel.classList.contains(`sheet-panel-${button.dataset.sheetPanel}`)));
  }));
  document.querySelectorAll('[data-remove-chart]').forEach((button) => button.addEventListener('click', () => {
    state.charts.splice(Number(button.dataset.removeChart), 1);
    markDirty();
    window.jianzuoApp.render();
  }));
  document.querySelectorAll('[data-sheet-tab]').forEach((button) => {
    button.addEventListener('click', () => {
      state.activeSheet = Number(button.dataset.sheetTab);
      state.selected = { row: 0, column: 0 };
      state.selectionAnchor = { row: 0, column: 0 };
      window.jianzuoApp.render();
    });
    button.addEventListener('dblclick', () => renameSheet(Number(button.dataset.sheetTab)));
    button.addEventListener('contextmenu', (event) => openSheetTabMenu(event, Number(button.dataset.sheetTab)));
  });
  document.querySelector('[data-sheet-add]').addEventListener('click', addSheet);
  document.querySelectorAll('[data-action]').forEach((button) => button.addEventListener('click', async () => {
    if (button.dataset.action === 'save') await saveDocument();
    if (button.dataset.action === 'print') window.print();
  }));
  document.querySelector('[data-sheet-export-toggle]').addEventListener('click', () => {
    const menu = document.querySelector('.sheet-shell .export-menu');
    menu.hidden = !menu.hidden;
  });
  document.querySelectorAll('[data-sheet-export]').forEach((button) => button.addEventListener('click', async () => {
    document.querySelector('.sheet-shell .export-menu').hidden = true;
    await exportSheet(button.dataset.sheetExport);
  }));
  const closeExportMenu = (event) => {
    const menu = document.querySelector('.sheet-shell .export-menu');
    if (menu && !event.target.closest('.sheet-shell .export-wrap')) menu.hidden = true;
  };
  document.addEventListener('click', closeExportMenu);
  selectCell(state.selected.row, state.selected.column, { anchor: false });
  if (state.scroll) {
    grid.scrollTop = state.scroll.top;
    grid.scrollLeft = state.scroll.left;
    delete state.scroll;
  }
  updateStats();
  return () => {
    clearSheetTimers();
    loadRequest += 1;
    formatPainter = null;
    document.querySelector('.chart-modal')?.remove();
    closeCellMenu();
    closeSheetDialog();
    document.removeEventListener('mouseup', handleDocumentMouseUp);
    document.removeEventListener('click', handleMenuClick);
    document.removeEventListener('mousedown', handleOutsideClick);
    document.removeEventListener('click', closeExportMenu);
    grid.removeEventListener('scroll', handleConditionalScroll);
  };
}
