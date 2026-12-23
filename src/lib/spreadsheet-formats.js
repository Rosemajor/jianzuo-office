const MAX_XLS_BYTES = 25 * 1024 * 1024;
const MAX_SHEETS = 20;
const FORBIDDEN_KEYS = new Set(['__proto__', 'prototype', 'constructor']);
const XLS_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

function emptySheet(name) {
  return {
    name, rows: 40, cols: 16, cells: {}, styles: {}, merges: [], comments: {}, links: {}, validations: {},
    conditionalFormats: [], hiddenRows: [], hiddenCols: [], freeze: { row: 0, col: 0 }, filter: null,
    gridlines: true, showHeadings: true, date1904: false,
    page: { orientation: 'portrait', paper: 'A4', margins: 'normal', printGridlines: false, printHeadings: false, printArea: '', printTitlesRow: '', printTitlesColumn: '' }
  };
}

function cellReference(row, column) {
  let value = column + 1;
  let prefix = '';
  while (value > 0) {
    value -= 1;
    prefix = String.fromCharCode(65 + value % 26) + prefix;
    value = Math.floor(value / 26);
  }
  return `${prefix}${row + 1}`;
}

function dateFormat(format = '') {
  const code = String(format).replace(/"[^"]*"/g, '').replace(/\\./g, '').toLowerCase();
  const hasDate = /[yd]/.test(code);
  const hasTime = /[hs]/.test(code);
  if (hasDate && hasTime) return 'datetime';
  if (hasDate) return 'date';
  if (hasTime) return 'time';
  return '';
}

function numberFormat(format = '') {
  const code = String(format).toLowerCase();
  if (code.includes('%')) return 'percent';
  if (code.includes('¥') || code.includes('$') || code.includes('￥')) return 'currency';
  if (code.includes('0.00')) return 'decimal';
  if (code.includes('#,##0')) return 'integer';
  return dateFormat(code);
}

function fillColor(cell) {
  const rgb = cell?.s?.fgColor?.rgb;
  if (typeof rgb !== 'string') return '';
  const value = rgb.replace(/^#/, '');
  return /^[0-9a-f]{8}$/i.test(value) ? value.slice(-6).toUpperCase() : /^[0-9a-f]{6}$/i.test(value) ? value.toUpperCase() : '';
}

function safeLink(value) {
  if (typeof value !== 'string') return '';
  try {
    const url = new URL(value);
    return ['http:', 'https:', 'mailto:'].includes(url.protocol) ? url.toString() : '';
  } catch { return ''; }
}

function normalizeValue(cell) {
  if (typeof cell.f === 'string' && cell.f && cell.f.length <= 8192) return `=${cell.f.replace(/^=/, '')}`;
  if (cell.t === 'b') return Boolean(cell.v);
  if (cell.t === 'e') return String(cell.w || cell.v || '#ERROR').slice(0, 100);
  if (cell.t === 'd' || cell.v instanceof Date) {
    const date = cell.v instanceof Date ? cell.v : new Date(cell.v);
    return Number.isFinite(date.getTime()) ? date : '';
  }
  if (typeof cell.v === 'string') return cell.v.slice(0, 32767);
  if (typeof cell.v === 'number' && Number.isFinite(cell.v)) return cell.v;
  if (typeof cell.v === 'boolean') return cell.v;
  return '';
}

function mergeReference(value, XLSX) {
  try {
    if (typeof value === 'string') return XLSX.utils.encode_range(XLSX.utils.decode_range(value));
    if (value && Number.isInteger(value.s?.r) && Number.isInteger(value.s?.c) && Number.isInteger(value.e?.r) && Number.isInteger(value.e?.c)) return XLSX.utils.encode_range(value);
  } catch {}
  return '';
}

function commentText(cell) {
  const comment = Array.isArray(cell.c) ? cell.c[0] : cell.c;
  if (typeof comment === 'string') return comment;
  return typeof comment?.text === 'string' ? comment.text : typeof comment?.t === 'string' ? comment.t : '';
}

export async function importXls(arrayBuffer, { maxRows = 200, maxColumns = 20 } = {}) {
  if (!(arrayBuffer instanceof ArrayBuffer)) throw new Error('XLS 文件内容格式无效');
  if (arrayBuffer.byteLength > MAX_XLS_BYTES) throw new Error('XLS 文件超过 25 MB，请先拆分后再打开');
  const bytes = new Uint8Array(arrayBuffer);
  if (bytes.length < XLS_SIGNATURE.length || XLS_SIGNATURE.some((value, index) => bytes[index] !== value)) throw new Error('无法解析旧版 XLS：文件不是有效的 Excel 97-2003 工作簿');
  const XLSX = await import('@e965/xlsx');
  let workbook;
  try {
    workbook = XLSX.read(bytes, { type: 'array', cellDates: false, cellNF: true, cellStyles: true, cellFormula: true, sheetStubs: true });
  } catch (error) {
    throw new Error(`无法解析旧版 XLS：${error.message}`);
  }
  if (!workbook.SheetNames?.length) throw new Error('XLS 工作簿中没有工作表');
  const warnings = [];
  if (workbook.SheetNames.length > MAX_SHEETS) warnings.push(`仅读取前 ${MAX_SHEETS} 个工作表`);
  const sheets = [];
  for (const name of workbook.SheetNames.slice(0, MAX_SHEETS)) {
    if (FORBIDDEN_KEYS.has(name)) continue;
    const worksheet = workbook.Sheets[name];
    if (!worksheet || typeof worksheet !== 'object') continue;
    const sheet = emptySheet(String(name || `Sheet${sheets.length + 1}`).slice(0, 31));
    sheet.date1904 = Boolean(workbook.Workbook?.WBProps?.date1904);
    const range = worksheet['!ref'] ? XLSX.utils.decode_range(worksheet['!ref']) : { s: { r: 0, c: 0 }, e: { r: 39, c: 15 } };
    const lastRow = Math.min(maxRows - 1, Math.max(39, Number(range.e.r) || 0));
    const lastColumn = Math.min(maxColumns - 1, Math.max(15, Number(range.e.c) || 0));
    if ((Number(range.e.r) || 0) >= maxRows || (Number(range.e.c) || 0) >= maxColumns) warnings.push(`${sheet.name} 超出 ${maxRows} 行 × ${maxColumns} 列的部分未读取`);
    for (let row = 0; row <= lastRow; row += 1) {
      for (let column = 0; column <= lastColumn; column += 1) {
        const reference = cellReference(row, column);
        const cell = worksheet[reference];
        if (!cell || typeof cell !== 'object' || Array.isArray(cell)) continue;
        const value = normalizeValue(cell);
        if (value !== '') sheet.cells[reference] = value;
        const format = numberFormat(cell.z);
        const fill = fillColor(cell);
        if (format || fill) sheet.styles[reference] = { ...(format ? { format } : {}), ...(fill ? { fill } : {}) };
        const link = safeLink(cell.l?.Target || cell.l?.target || '');
        if (link) sheet.links[reference] = link;
        const comment = commentText(cell);
        if (comment) sheet.comments[reference] = comment.slice(0, 2000);
        sheet.rows = Math.max(sheet.rows, row + 1);
        sheet.cols = Math.max(sheet.cols, column + 1);
      }
    }
    const sourceMerges = Array.isArray(worksheet['!merges']) ? worksheet['!merges'] : [];
    if (sourceMerges.length > 500) warnings.push(`${sheet.name} 仅读取前 500 个合并区域`);
    for (const merged of sourceMerges.slice(0, 500)) {
      const reference = mergeReference(merged, XLSX);
      if (!reference) {
        warnings.push(`${sheet.name} 忽略了无效的合并区域`);
        continue;
      }
      const bounds = XLSX.utils.decode_range(reference);
      if (bounds.e.r < maxRows && bounds.e.c < maxColumns) sheet.merges.push(reference);
    }
    sheets.push(sheet);
  }
  if (!sheets.length) throw new Error('XLS 工作簿中没有可读取的工作表');
  return { sheets, warnings };
}

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

function safeColor(value) {
  return typeof value === 'string' && /^[0-9a-f]{6}$/i.test(value.replace(/^#/, '')) ? value.replace(/^#/, '').toUpperCase() : '';
}

function htmlCellStyle(style = {}) {
  const parts = [];
  if (style.bold) parts.push('font-weight:700');
  if (style.italic) parts.push('font-style:italic');
  if (style.underline || style.strike) parts.push(`text-decoration:${style.underline && style.strike ? 'underline line-through' : style.underline ? 'underline' : 'line-through'}`);
  const color = safeColor(style.color);
  const fill = safeColor(style.fill);
  if (color) parts.push(`color:#${color}`);
  if (fill) parts.push(`background:#${fill}`);
  if (['left', 'center', 'right'].includes(style.align)) parts.push(`text-align:${style.align}`);
  if (['top', 'middle', 'bottom'].includes(style.valign)) parts.push(`vertical-align:${style.valign}`);
  if (style.wrap) parts.push('white-space:normal');
  return parts.join(';');
}

export function spreadsheetHtml(name, sheets, valueAt) {
  const sections = sheets.map((sheet) => {
    const rows = Array.from({ length: sheet.rows }, (_, row) => {
      const cells = Array.from({ length: sheet.cols }, (_, column) => {
        const reference = cellReference(row, column);
        const value = escapeHtml(valueAt(sheet, row, column));
        const style = htmlCellStyle(sheet.styles[reference]);
        return `<td${style ? ` style="${style}"` : ''}>${value || '&nbsp;'}</td>`;
      }).join('');
      return `<tr>${cells}</tr>`;
    }).join('');
    return `<section><h2>${escapeHtml(sheet.name)}</h2><div class="table-wrap"><table><tbody>${rows}</tbody></table></div></section>`;
  }).join('');
  return `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${escapeHtml(name)}</title><style>body{max-width:1200px;margin:32px auto;padding:0 22px;color:#26332d;font:14px/1.6 "Microsoft YaHei",sans-serif}h1{font-family:Georgia,"Microsoft YaHei",serif;color:#173c34}h2{margin-top:32px;font-size:19px;color:#2d7560}.table-wrap{overflow:auto}table{border-collapse:collapse;width:100%;min-width:480px}td{border:1px solid #d7ddd5;padding:7px 9px;white-space:pre-wrap}tr:first-child td{font-weight:700}@media print{body{margin:0;max-width:none}.table-wrap{overflow:visible}table{min-width:0;font-size:10pt}h2{break-after:avoid}tr{break-inside:avoid}}</style></head><body><h1>${escapeHtml(name)}</h1>${sections}</body></html>`;
}

export function spreadsheetXml(name, sheets, valueAt) {
  const worksheets = sheets.map((sheet) => {
    const rows = Array.from({ length: sheet.rows }, (_, row) => {
      const cells = Array.from({ length: sheet.cols }, (_, column) => `<Cell><Data ss:Type="String">${escapeHtml(valueAt(sheet, row, column))}</Data></Cell>`).join('');
      return `<Row>${cells}</Row>`;
    }).join('');
    return `<Worksheet ss:Name="${escapeHtml(sheet.name)}"><Table>${rows}</Table></Worksheet>`;
  }).join('');
  return `<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><DocumentProperties xmlns="urn:schemas-microsoft-com:office:office"><Title>${escapeHtml(name)}</Title></DocumentProperties>${worksheets}</Workbook>`;
}
