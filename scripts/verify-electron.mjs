import fs from 'node:fs/promises';
import path from 'node:path';
import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx';
import ExcelJS from 'exceljs';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
await fs.mkdir(artifacts, { recursive: true });

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function makePdf() {
  const streamOne = 'BT /F1 24 Tf 40 150 Td (Jianzuo PDF Test) Tj 0 -40 Td /F1 12 Tf (Page one renders correctly.) Tj ET';
  const streamTwo = 'BT /F1 24 Tf 40 150 Td (Second Page) Tj 0 -40 Td /F1 12 Tf (Zoom and navigation are ready.) Tj ET';
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R 7 0 R] /Count 2 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
    `<< /Length ${Buffer.byteLength(streamOne)} >>\nstream\n${streamOne}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Producer (Jianzuo Office Test) >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 8 0 R >>',
    `<< /Length ${Buffer.byteLength(streamTwo)} >>\nstream\n${streamTwo}\nendstream`
  ];
  let pdf = '%PDF-1.4\n';
  const offsets = [0];
  objects.forEach((object, index) => {
    offsets.push(Buffer.byteLength(pdf));
    pdf += `${index + 1} 0 obj\n${object}\nendobj\n`;
  });
  const xref = Buffer.byteLength(pdf);
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  pdf += offsets.slice(1).map((offset) => `${String(offset).padStart(10, '0')} 00000 n \n`).join('');
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R /Info 6 0 R >>\nstartxref\n${xref}\n%%EOF`;
  return Buffer.from(pdf, 'binary');
}

async function makeFixtures() {
  const doc = new Document({ sections: [{ children: [new Paragraph({ text: '导入验证文档', heading: HeadingLevel.HEADING_1 }), new Paragraph('这是从 DOCX 导入的正文。')] }] });
  await fs.writeFile(path.join(artifacts, 'import.docx'), await Packer.toBuffer(doc));

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('验证表');
  sheet.addRow(['项目', '数值']);
  sheet.addRow(['甲', 10]);
  sheet.addRow(['乙', 20]);
  sheet.getCell('B5').value = { formula: 'SUM(B2:B3)', result: 30 };
  await fs.writeFile(path.join(artifacts, 'import.xlsx'), await workbook.xlsx.writeBuffer());

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  const slide = pptx.addSlide();
  slide.addText('导入验证演示', { x: 0.8, y: 1.2, w: 8, h: 1, fontSize: 32, bold: true });
  slide.addText('第一要点', { x: 0.8, y: 2.6, w: 8, h: 0.6, fontSize: 20, bullet: true });
  slide.addText('第二要点', { x: 0.8, y: 3.4, w: 8, h: 0.6, fontSize: 20, bullet: true });
  await fs.writeFile(path.join(artifacts, 'import.pptx'), await pptx.write({ outputType: 'nodebuffer' }));
  await fs.writeFile(path.join(artifacts, 'import.pdf'), makePdf());
}

async function connectCdp() {
  const targets = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`);
  const target = targets.find((item) => item.type === 'page');
  if (!target) throw new Error('No Electron page target');
  const socket = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => {
    socket.onopen = resolve;
    socket.onerror = reject;
  });
  let sequence = 0;
  const pending = new Map();
  const exceptions = [];
  socket.onmessage = (event) => {
    const message = JSON.parse(event.data);
    if (message.id && pending.has(message.id)) {
      const { resolve, reject } = pending.get(message.id);
      pending.delete(message.id);
      if (message.error) reject(new Error(message.error.message));
      else resolve(message.result);
    }
    if (message.method === 'Runtime.exceptionThrown') exceptions.push(message.params.exceptionDetails.exception?.description || message.params.exceptionDetails.text || 'Runtime exception');
    if (message.method === 'Runtime.consoleAPICalled' && message.params.type === 'error') exceptions.push(message.params.args.map((arg) => arg.value || arg.description).join(' '));
  };
  const send = (method, params = {}) => new Promise((resolve, reject) => {
    const id = ++sequence;
    pending.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });
  await send('Runtime.enable');
  await send('Page.enable');
  await send('Log.enable');
  return { target, socket, send, exceptions };
}

async function closeBrowser() {
  const info = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/version`);
  const socket = new WebSocket(info.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
  socket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
  await sleep(500);
  socket.close();
}

async function verify(label) {
  await makeFixtures();
  const { target, socket, send, exceptions } = await connectCdp();
  const results = { label, url: target.url, checks: {}, savedFiles: [], screenshots: [] };
  const evaluate = async (expression) => {
    const response = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description || response.exceptionDetails.text);
    return response.result.value;
  };
  const waitFor = async (expression, timeout = 20000) => {
    const started = Date.now();
    const condition = expression.startsWith('[') || expression.startsWith('.') ? `document.querySelector(${JSON.stringify(expression)})` : expression;
    while (Date.now() - started < timeout) {
      if (await evaluate(`Boolean(${condition})`)) return;
      await sleep(200);
    }
    throw new Error(`Timeout waiting for ${expression}`);
  };
  const capturePage = async (timeout = 8000) => Promise.race([
    send('Page.captureScreenshot', { format: 'png' }),
    new Promise((_, reject) => setTimeout(() => reject(new Error('screenshot timeout')), timeout)).catch(() => null)
  ]);
  const screenshot = async (name) => {
    const response = await capturePage();
    if (!response) return;
    const file = path.join(artifacts, `${label}-${name}.png`);
    await fs.writeFile(file, Buffer.from(response.data, 'base64'));
    results.screenshots.push(file);
  };
  const recentPath = () => evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  const verifySaved = async (kind) => {
    const filePath = await recentPath();
    const stat = await fs.stat(filePath);
    const head = (await fs.readFile(filePath)).subarray(0, 4);
    const valid = kind === 'pdf' ? head.toString() === '%PDF' : head.toString() === 'PK\u0003\u0004';
    if (!valid || stat.size < 500) throw new Error(`Invalid saved ${kind}: ${filePath}`);
    results.savedFiles.push({ kind, filePath, size: stat.size });
  };
  const drop = async (file, name, type) => {
    const base64 = (await fs.readFile(path.join(artifacts, file))).toString('base64');
    await evaluate(`(async () => { const binary = atob(${JSON.stringify(base64)}); const bytes = new Uint8Array(binary.length); for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i); const transfer = new DataTransfer(); transfer.items.add(new File([bytes], ${JSON.stringify(name)}, { type: ${JSON.stringify(type)} })); document.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer })); })()`);
  };

  try {
    await waitFor("document.querySelector('.home-page')");
    results.checks.home = await evaluate("({ title: document.title, cards: document.querySelectorAll('.create-card').length, nav: document.querySelectorAll('.nav-item').length, blank: document.body.innerText.trim().length < 10 })");
    if (results.checks.home.blank || results.checks.home.cards !== 5) throw new Error('Home screen did not render correctly');
    await screenshot('home');

    await evaluate("document.querySelector('[data-new=\"writer\"]').click()");
    await waitFor("[data-writer-editor]");
    await evaluate("(() => { const editor = document.querySelector('[data-writer-editor]'); editor.innerHTML = '<h1>自动化验证文档</h1><p>保存后从这里恢复，待替换。</p><table><tbody><tr><th>项目</th><th>结果</th></tr><tr><td>DOCX</td><td>通过</td></tr></tbody></table>'; editor.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('.document-title').value = '自动化验证文档'; document.querySelector('.document-title').dispatchEvent(new Event('input', { bubbles: true })); })()");
    await evaluate("document.querySelector('[data-ribbon-tab=\"insert\"]').click(); document.querySelector('[data-writer-action=\"find\"]').click()");
    await waitFor(".find-replace-modal");
    await evaluate("(() => { const form = document.querySelector('.find-replace-modal form'); form.elements.find.value = '待替换'; form.elements.replace.value = '已替换'; form.requestSubmit(); })()");
    await waitFor("document.querySelector('[data-writer-editor]').textContent.includes('已替换')");
    const iconBase64 = (await fs.readFile(path.join(root, 'assets', 'icon.png'))).toString('base64');
    await evaluate(`(() => { const editor = document.querySelector('[data-writer-editor]'); editor.insertAdjacentHTML('beforeend', '<p>图片测试</p><img src=\"data:image/png;base64,${iconBase64}\"/>'); editor.dispatchEvent(new Event('input', { bubbles: true })); })()`);
    await evaluate("document.querySelector('[data-action=\"save\"]').click()");
    await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地' && !window.jianzuoApp.isBusy");
    await verifySaved('docx');
    const writerPath = await recentPath();
    const writerZip = await JSZip.loadAsync(await fs.readFile(writerPath));
    results.checks.writerExport = { text: (await writerZip.file('word/document.xml').async('string')).includes('已替换'), media: Object.keys(writerZip.files).some((name) => name.startsWith('word/media/')) };
    await evaluate("document.querySelector('.nav-item[data-nav=\"home\"]').click()");
    await waitFor("!document.querySelector('.find-replace-modal')");
    const writerRecent = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]");
    await evaluate(`document.querySelector('[data-open-doc="${writerRecent.id}"]').click()`);
    await waitFor("document.querySelector('[data-writer-editor]')?.textContent.includes('自动化验证文档')");
    results.checks.writer = await evaluate("({ text: document.querySelector('[data-writer-editor]').textContent.includes('保存后从这里恢复'), table: Boolean(document.querySelector('[data-writer-editor] table')) })");
    await screenshot('writer');

    await evaluate("document.querySelector('.nav-item[data-nav=\"sheet\"]').click()");
    await waitFor(".sheet-grid");
    await evaluate("(() => { const set = (r,c,v) => { const cell = document.querySelector(`td[data-row=\"${r}\"][data-col=\"${c}\"]`); cell.textContent = v; cell.dispatchEvent(new Event('input', { bubbles: true })); }; set(0,0,'10'); set(1,0,'20'); set(2,0,'=SUM(A1:A2)'); set(3,0,'=IF(A1>5,\"达标\",\"未达标\")'); set(4,0,'=CONCAT(\"A\",\"B\")'); })()");
    await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"0\"]')?.textContent === '30'");
    await waitFor("document.querySelector('td[data-row=\"3\"][data-col=\"0\"]')?.textContent === '达标'");
    await waitFor("document.querySelector('td[data-row=\"4\"][data-col=\"0\"]')?.textContent === 'AB'");
    const rowsBefore = await evaluate("document.querySelectorAll('.sheet-grid tbody tr').length");
    await evaluate("document.querySelector('[data-row-action=\"add\"]').click()");
    await waitFor(`document.querySelectorAll('.sheet-grid tbody tr').length === ${rowsBefore + 1}`);
    await evaluate("document.querySelector('[data-sheet-command=\"undo\"]').click()");
    await waitFor(`document.querySelectorAll('.sheet-grid tbody tr').length === ${rowsBefore}`);
    await evaluate("(() => { const a = document.querySelector('td[data-row=\"0\"][data-col=\"0\"]'); const c = document.querySelector('td[data-row=\"2\"][data-col=\"2\"]'); a.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); c.dispatchEvent(new MouseEvent('mouseover', { bubbles: true })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()");
    const dragCount = await evaluate("document.querySelectorAll('.sheet-grid td.in-selection').length");
    await evaluate("(() => { const cell = document.querySelector('td[data-row=\"0\"][data-col=\"1\"]'); cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0, shiftKey: true })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()");
    const shiftCount = await evaluate("document.querySelectorAll('.sheet-grid td.in-selection').length");
    await evaluate("document.querySelector('td[data-row=\"2\"][data-col=\"2\"]').dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'a', ctrlKey: true }))");
    const allCount = await evaluate("document.querySelectorAll('.sheet-grid td.in-selection').length");
    await evaluate("document.querySelector('.sheet-grid tbody th[data-select-cell=\"0,0\"]').click()");
    const headerRowCount = await evaluate("document.querySelectorAll('.sheet-grid td.in-selection').length");
    await evaluate("document.querySelector('.sheet-grid thead th[data-select-cell=\"0,0\"]').click()");
    const headerColumnCount = await evaluate("document.querySelectorAll('.sheet-grid td.in-selection').length");
    if (dragCount !== 9 || shiftCount !== 2 || allCount !== 640 || headerRowCount !== 16 || headerColumnCount !== 40) throw new Error(`Range selection failed: ${dragCount}/${shiftCount}/${allCount}/${headerRowCount}/${headerColumnCount}`);
    await evaluate("(() => { const a = document.querySelector('td[data-row=\"0\"][data-col=\"0\"]'); const b = document.querySelector('td[data-row=\"1\"][data-col=\"1\"]'); a.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); b.dispatchEvent(new MouseEvent('mouseover', { bubbles: true })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); const set = (r,c,v) => { const cell = document.querySelector(`td[data-row=\"${r}\"][data-col=\"${c}\"]`); cell.textContent = v; cell.dispatchEvent(new Event('input', { bubbles: true })); }; set(0,0,'1'); set(0,1,'2'); set(1,0,'3'); set(1,1,'4'); })()");
    await evaluate("document.querySelector('[data-style=\"bold\"]').click()");
    const styledCount = await evaluate("[...document.querySelectorAll('.sheet-grid td.in-selection')].filter((cell) => cell.style.fontWeight === '700').length");
    await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]').dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'c', ctrlKey: true }))");
    await evaluate("(() => { const target = document.querySelector('td[data-row=\"0\"][data-col=\"3\"]'); target.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); target.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'v', ctrlKey: true })); })()");
    await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"4\"]')?.textContent === '4'");
    await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 120, clientY: 120 }))");
    await waitFor(".cell-context-menu");
    await evaluate("document.querySelector('[data-cell-command=\"insert-row-above\"]').click()");
    await waitFor(`document.querySelectorAll('.sheet-grid tbody tr').length === ${rowsBefore + 1}`);
    await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 120, clientY: 120 }))");
    await waitFor(".cell-context-menu");
    await evaluate("document.querySelector('[data-cell-command=\"delete-row\"]').click()");
    await waitFor(`document.querySelectorAll('.sheet-grid tbody tr').length === ${rowsBefore}`);
    await evaluate("(() => { const a = document.querySelector('td[data-row=\"0\"][data-col=\"0\"]'); const b = document.querySelector('td[data-row=\"1\"][data-col=\"1\"]'); a.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); b.dispatchEvent(new MouseEvent('mouseover', { bubbles: true })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); a.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 120, clientY: 120 })); })()");
    await waitFor(".cell-context-menu");
    await evaluate("document.querySelector('[data-cell-command=\"sum\"]').click()");
    await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"1\"]')?.textContent === '10'");
    await evaluate("(() => { const set = (r,c,v) => { const cell = document.querySelector(`td[data-row=\"${r}\"][data-col=\"${c}\"]`); cell.textContent = v; cell.dispatchEvent(new Event('input', { bubbles: true })); }; set(0,7,'7'); set(1,7,'8'); const a = document.querySelector('td[data-row=\"0\"][data-col=\"7\"]'); const b = document.querySelector('td[data-row=\"1\"][data-col=\"7\"]'); a.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); b.dispatchEvent(new MouseEvent('mouseover', { bubbles: true })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); a.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'c', ctrlKey: true })); const target = document.querySelector('td[data-row=\"0\"][data-col=\"9\"]'); target.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); target.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'v', ctrlKey: true })); })()");
    await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"9\"]')?.textContent === '8'");
    await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"9\"]').dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'z', ctrlKey: true }))");
    await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"9\"]')?.textContent === ''");
    const focusAfterUndo = await evaluate("document.activeElement?.matches('.sheet-grid td') || false");
    const sourceAfterPasteUndo = await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"7\"]')?.textContent");
    await evaluate("document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'z', ctrlKey: true }))");
    await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"7\"]')?.textContent === ''");
    await evaluate("document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'y', ctrlKey: true }))");
    await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"7\"]')?.textContent === '7'");
    const focusAfterRedo = await evaluate("document.activeElement?.matches('.sheet-grid td') || false");
    await evaluate("document.activeElement.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'y', ctrlKey: true }))");
    await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"9\"]')?.textContent === '7'");
    if (sourceAfterPasteUndo !== '7' || !focusAfterUndo || !focusAfterRedo) throw new Error(`Continuous undo failed: source=${sourceAfterPasteUndo}, undoFocus=${focusAfterUndo}, redoFocus=${focusAfterRedo}`);
    results.checks.range = { dragCount, shiftCount, allCount, headerRowCount, headerColumnCount, styledCount, paste: true, undoPaste: true, undoInput: true, redo: true, continuousUndo: true, contextInsertDelete: true, summary: true };
    await evaluate("document.querySelector('[data-sheet-panel=\"data\"]').click(); document.querySelector('[data-sheet-action=\"chart\"]').click()");
    await waitFor(".chart-modal");
    await evaluate("(() => { const form = document.querySelector('.chart-modal form'); form.elements.title.value = '自动化图表'; form.requestSubmit(); })()");
    await waitFor(".sheet-chart-card");
    await evaluate("document.querySelector('[data-action=\"save\"]').click()");
    await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地' && !window.jianzuoApp.isBusy");
    await verifySaved('xlsx');
    const sheetPath = await recentPath();
    const sheetZip = await JSZip.loadAsync(await fs.readFile(sheetPath));
    results.checks.sheet = { formula: 30, ifFormula: '达标', concatFormula: 'AB', addRow: true, undo: true, chartMedia: Object.keys(sheetZip.files).some((name) => name.startsWith('xl/media/')), chartSheet: Object.keys(sheetZip.files).some((name) => name.startsWith('xl/worksheets/sheet2.xml')) };
    await screenshot('sheet');

    await drop('import.xlsx', 'import.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.textContent === '项目'");
    await waitFor("document.querySelector('td[data-row=\"4\"][data-col=\"1\"]')?.textContent === '30'");
    results.checks.xlsxImport = await evaluate("({ a1: document.querySelector('td[data-row=\"0\"][data-col=\"0\"]').textContent, b5: document.querySelector('td[data-row=\"4\"][data-col=\"1\"]').textContent, sheets: document.querySelectorAll('[data-sheet-tab]').length })");

    await evaluate("document.querySelector('.nav-item[data-nav=\"slides\"]').click()");
    await waitFor(".slides-shell");
    await evaluate("document.querySelector('[data-slide-action=\"add\"]').click()");
    await waitFor("document.querySelectorAll('[data-slide-thumb]').length === 2");
    await evaluate("(() => { const title = document.querySelector('[data-field=\"title\"]'); title.innerText = '自动化演示'; title.dispatchEvent(new Event('input', { bubbles: true })); })()");
    await evaluate("document.querySelector('[data-slide-action=\"chart\"]').click()");
    await waitFor(".chart-modal");
    await evaluate("(() => { const form = document.querySelector('.chart-modal form'); form.elements.title.value = '自动化图表'; form.requestSubmit(); })()");
    await waitFor(".slide-media-chart");
    await evaluate("document.querySelector('[data-present]').click()");
    await waitFor(".presentation-overlay");
    await evaluate("document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))");
    await evaluate("document.querySelector('[data-action=\"save\"]').click()");
    await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地' && !window.jianzuoApp.isBusy");
    await verifySaved('pptx');
    const slidePath = await recentPath();
    const slideZip = await JSZip.loadAsync(await fs.readFile(slidePath));
    results.checks.slides = { pages: 2, present: true, chart: Object.keys(slideZip.files).some((name) => name.startsWith('ppt/charts/chart')) };
    await screenshot('slides');

    await drop('import.pptx', 'import.pptx', 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    await waitFor("document.querySelector('[data-field=\"title\"]')?.textContent === '导入验证演示'");
    results.checks.pptxImport = await evaluate("({ title: document.querySelector('[data-field=\"title\"]').textContent, bullets: document.querySelector('[data-field=\"bullets\"]').textContent })");

    await drop('import.pdf', 'import.pdf', 'application/pdf');
    await waitFor("document.querySelectorAll('[data-pdf-page]').length === 2", 30000);
    const beforeWidth = await evaluate("document.querySelector('[data-pdf-page=\"1\"] canvas').width");
    await evaluate("document.querySelector('[data-zoom-in]').click()");
    await waitFor(`document.querySelector('[data-pdf-page=\"1\"] canvas')?.width > ${beforeWidth}`);
    await evaluate("document.querySelector('[data-page-next]').click()");
    const page = await evaluate("document.querySelector('[data-page-input]').value");
    await evaluate("document.querySelector('[data-rotate]').click()");
    await waitFor("document.querySelector('[data-pdf-page=\"1\"] canvas')?.height > 0");
    await evaluate("document.querySelector('[data-pdf-save]').click()");
    await waitFor("document.querySelector('.toast')?.textContent.includes('PDF 已另存')");
    await verifySaved('pdf');
    await evaluate("document.querySelector('[data-pdf-op=\"rotate-save\"]').click()");
    await waitFor("(() => { const text = document.querySelector('.toast')?.textContent || ''; return text.includes('PDF 已处理并保存') || text.includes('失败'); })()");
    if (await evaluate("(document.querySelector('.toast')?.textContent || '').includes('失败')")) throw new Error(await evaluate("document.querySelector('.toast').textContent"));
    await waitFor("document.querySelectorAll('[data-pdf-page]').length === 2", 30000);
    await evaluate("document.querySelector('[data-page-next]').click(); document.querySelector('[data-pdf-op=\"delete-page\"]').click()");
    await waitFor("(() => { const text = document.querySelector('.toast')?.textContent || ''; return text.includes('PDF 已处理并保存') || text.includes('失败'); })()");
    if (await evaluate("(document.querySelector('.toast')?.textContent || '').includes('失败')")) throw new Error(await evaluate("document.querySelector('.toast').textContent"));
    await waitFor("document.querySelectorAll('[data-pdf-page]').length === 1", 30000);
    results.checks.pdf = { pages: 2, zoom: true, page, rotate: true, rotateSave: true, deletePage: true };
    await screenshot('pdf');

    await evaluate("document.querySelector('.nav-item[data-nav=\"settings\"]').click()");
    await waitFor(".settings-page");
    await evaluate("document.querySelector('[data-setting-theme=\"dark\"]').click()");
    const dark = await evaluate("document.documentElement.dataset.theme");
    await evaluate("document.querySelector('[data-setting-theme=\"light\"]').click()");
    results.checks.settings = { dark, restored: await evaluate("document.documentElement.dataset.theme"), mcp: await evaluate("({ state: document.querySelector('[data-mcp-state]').textContent, url: document.querySelector('[data-mcp-url]').textContent })") };
    await screenshot('settings');

    results.exceptions = exceptions;
    const c = results.checks;
    results.passed = c.home.title === '简作 Office' && c.home.cards === 5 && c.writer.text && c.writer.table && c.writerExport.text && c.writerExport.media && c.sheet.formula === 30 && c.sheet.ifFormula === '达标' && c.sheet.concatFormula === 'AB' && c.sheet.chartMedia && c.sheet.chartSheet && c.range.dragCount === 9 && c.range.shiftCount === 2 && c.range.allCount === 640 && c.range.headerRowCount === 16 && c.range.headerColumnCount === 40 && c.range.styledCount === 4 && c.range.paste && c.range.undoPaste && c.range.undoInput && c.range.redo && c.range.continuousUndo && c.range.contextInsertDelete && c.range.summary && c.xlsxImport.b5 === '30' && c.slides.pages === 2 && c.slides.present && c.slides.chart && c.pptxImport.bullets.includes('第一要点') && c.pdf.pages === 2 && c.pdf.zoom && c.pdf.rotateSave && c.pdf.deletePage && c.settings.dark === 'dark' && c.settings.restored === 'light' && c.settings.mcp.state === '已就绪' && exceptions.length === 0;
    console.log(JSON.stringify(results, null, 2));
    if (!results.passed) process.exitCode = 1;
  } catch (error) {
    try {
      console.error('DOM diagnostics:', JSON.stringify(await evaluate("({ status: document.querySelector('[data-save-status]')?.textContent, toast: document.querySelector('.toast')?.textContent, view: document.querySelector('.editor-shell')?.className, selection: document.querySelector('[data-cell-reference]')?.textContent, rowCount: document.querySelectorAll('.sheet-grid tbody tr').length, formula: document.querySelector('[data-formula-input]')?.value, summary: document.querySelector('td[data-row=\"2\"][data-col=\"1\"]')?.outerHTML, cells: [...document.querySelectorAll('.sheet-grid td')].filter((cell) => [0,1].includes(Number(cell.dataset.row)) && [0,1,3,4].includes(Number(cell.dataset.col))).map((cell) => cell.textContent), pdfStage: document.querySelector('[data-pdf-stage]')?.textContent, pdfPages: document.querySelectorAll('[data-pdf-page]').length })")));
      console.error('Runtime errors:', JSON.stringify(exceptions));
    } catch {}
    throw error;
  } finally {
    socket.close();
    await closeBrowser();
  }
}

await verify(process.argv[2] || 'electron');
