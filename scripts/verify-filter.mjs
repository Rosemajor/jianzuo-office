import fs from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
await fs.mkdir(artifacts, { recursive: true });
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

async function cdpTargets() {
  const started = Date.now();
  while (Date.now() - started < 20000) {
    try { return await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`); } catch { await sleep(300); }
  }
  throw new Error('Electron 调试端口启动超时');
}

async function connectCdp() {
  const targets = await cdpTargets();
  const target = targets.find((item) => item.type === 'page');
  if (!target) throw new Error('No Electron page target');
  const socket = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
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
  return { socket, send, exceptions };
}

async function closeBrowser() {
  const info = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/version`);
  const socket = new WebSocket(info.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
  socket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
  await sleep(400);
  socket.close();
}

const { socket, send, exceptions } = await connectCdp();
const results = { checks: {}, screenshots: [], exceptions };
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
    await sleep(120);
  }
  throw new Error(`Timeout waiting for ${expression}`);
};
const select = (row, column) => evaluate(`(() => { const cell = document.querySelector('td[data-row="${row}"][data-col="${column}"]'); cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()`);
const setCell = (row, column, value) => evaluate(`(() => { const cell = document.querySelector('td[data-row="${row}"][data-col="${column}"]'); cell.textContent = ${JSON.stringify(String(value))}; cell.dispatchEvent(new Event('input', { bubbles: true })); })()`);
const setFill = async (row, column, color) => {
  await select(row, column);
  await evaluate(`(() => { const input = document.querySelector('[data-fill-color]'); input.value = ${JSON.stringify(color)}; input.dispatchEvent(new Event('input', { bubbles: true })); })()`);
};
const filterMenu = async (command) => {
  await evaluate("document.querySelector('[data-sheet-action=\"filter\"]').click()");
  await waitFor('.filter-menu-popover');
  await evaluate(`document.querySelector('[data-filter-menu="${command}"]').click()`);
};
const openFilter = async (column) => {
  await evaluate(`document.querySelector('[data-filter-column="${column}"]').click()`);
  await waitFor('.filter-popover');
};
const enableFilterMode = async () => {
  await filterMenu('filter');
  await waitFor('.filter-popover');
  await evaluate("document.querySelector('[data-filter-cancel]').click()");
};
const applyValues = async (column, values) => {
  await openFilter(column);
  await evaluate(`(() => { const wanted = new Set(${JSON.stringify(values)}); document.querySelectorAll('[data-filter-value]').forEach((input) => { input.checked = wanted.has(input.value); input.dispatchEvent(new Event('change', { bubbles: true })); }); })()`);
  await evaluate("document.querySelector('[data-filter-apply]').click()");
};
const visible = (row, column = 0) => evaluate(`!!document.querySelector('td[data-row="${row}"][data-col="${column}"]')`);
const capturePage = async (timeout = 8000) => Promise.race([
  send('Page.captureScreenshot', { format: 'png' }),
  new Promise((_, reject) => setTimeout(() => reject(new Error('screenshot timeout')), timeout)).catch(() => null)
]);
const screenshot = async (name) => {
  const response = await capturePage();
  if (!response) return;
  const filePath = path.join(artifacts, name);
  await fs.writeFile(filePath, Buffer.from(response.data, 'base64'));
  results.screenshots.push(filePath);
};
const dropFile = async (filePath, name, type) => {
  const base64 = (await fs.readFile(filePath)).toString('base64');
  await evaluate(`(() => { const binary = atob(${JSON.stringify(base64)}); const bytes = new Uint8Array(binary.length); for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i); const transfer = new DataTransfer(); transfer.items.add(new File([bytes], ${JSON.stringify(name)}, { type: ${JSON.stringify(type)} })); document.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer })); })()`);
};

try {
  await waitFor('.home-page');
  await evaluate("document.querySelector('[data-new=\"sheet\"]').click()");
  await waitFor('.sheet-grid');
  const headers = ['类别', '数值', '日期', '标记'];
  headers.forEach((value, column) => setCell(0, column, value));
  const rows = [
    ['甲', 10, '2026-11-01', '红'],
    ['乙', 20, '2026-11-02', '蓝'],
    ['甲', 30, '2026-11-03', '红'],
    ['丙', 40, '2026-11-04', '绿'],
    ['乙', 50, '2026-11-05', '蓝'],
    ['甲', 60, '2026-11-06', '红']
  ];
  rows.forEach((row, rowIndex) => row.forEach((value, column) => setCell(rowIndex + 1, column, value)));
  await setFill(1, 3, '#F9E9E5'); await setFill(3, 3, '#F9E9E5'); await setFill(6, 3, '#F9E9E5');
  await setFill(2, 3, '#E7EEE8'); await setFill(5, 3, '#E7EEE8'); await setFill(4, 3, '#F4E8D4');
  await select(0, 0);

  await filterMenu('filter');
  await waitFor('.filter-popover');
  const shell = await evaluate("({ headers: document.querySelectorAll('[data-filter-column]').length, tabs: document.querySelectorAll('[data-filter-tab]').length, actions: document.querySelectorAll('[data-filter-select]').length, values: document.querySelectorAll('[data-filter-value]').length })");
  if (shell.headers !== 16 || shell.tabs !== 2 || shell.actions !== 4 || shell.values < 4) throw new Error(`Filter shell failed: ${JSON.stringify(shell)}`);
  await screenshot('wps-filter-popover.png');
  await evaluate("(() => { const input = document.querySelector('[data-filter-search]'); input.value = '甲'; input.dispatchEvent(new Event('input', { bubbles: true })); })()");
  const searchCount = await evaluate("document.querySelectorAll('[data-filter-value]').length");
  if (searchCount !== 1) throw new Error(`Filter search failed: ${searchCount}`);
  await evaluate("(() => { const input = document.querySelector('[data-filter-search]'); input.value = ''; input.dispatchEvent(new Event('input', { bubbles: true })); })()");
  await evaluate("document.querySelector('[data-filter-select=\"duplicate\"]').click()");
  const duplicate = await evaluate("({ jia: [...document.querySelectorAll('[data-filter-value]')].find((input) => input.value === '甲')?.checked, yi: [...document.querySelectorAll('[data-filter-value]')].find((input) => input.value === '乙')?.checked, bing: [...document.querySelectorAll('[data-filter-value]')].find((input) => input.value === '丙')?.checked })");
  if (!duplicate.jia || !duplicate.yi || duplicate.bing) throw new Error(`Duplicate selection failed: ${JSON.stringify(duplicate)}`);
  await evaluate("document.querySelector('[data-filter-select=\"unique\"]').click()");
  const unique = await evaluate("[...document.querySelectorAll('[data-filter-value]')].filter((input) => input.checked).map((input) => input.value)");
  if (unique.length !== 1 || unique[0] !== '丙') throw new Error(`Unique selection failed: ${JSON.stringify(unique)}`);
  await evaluate("document.querySelector('[data-filter-select=\"all\"]').click()");
  await evaluate("document.querySelector('[data-filter-apply]').click()");
  results.checks.shellAndSelection = { ...shell, searchCount, duplicate, unique };

  await applyValues(0, ['甲', '丙', '']);
  if (await visible(2) || await visible(5) || !(await visible(1)) || !(await visible(3))) throw new Error('Value filter failed');
  results.checks.multiColumnBase = true;

  await openFilter(1);
  await evaluate("(() => { const input = document.querySelector('[data-filter-condition-value]'); input.value = '25'; document.querySelector('[data-filter-condition-apply]').click(); })()");
  await waitFor("!document.querySelector('td[data-row=\"1\"][data-col=\"0\"]')");
  if (await visible(1) || !(await visible(3)) || !(await visible(4)) || !(await visible(6))) throw new Error('Number condition filter failed');
  results.checks.numberCondition = true;

  await openFilter(0);
  await evaluate("document.querySelector('[data-filter-clear]').click()");
  await waitFor("document.querySelector('td[data-row=\"5\"][data-col=\"0\"]')");
  if (await visible(1) || !(await visible(5))) throw new Error('Clearing one column broke the other filter');
  results.checks.independentColumns = true;

  await openFilter(2);
  await evaluate("(() => { const type = document.querySelector('[data-filter-condition-type]'); type.value = 'text'; type.dispatchEvent(new Event('change', { bubbles: true })); const operator = document.querySelector('[data-filter-condition-operator]'); operator.value = 'ends'; operator.dispatchEvent(new Event('change', { bubbles: true })); const input = document.querySelector('[data-filter-condition-value]'); input.value = '06'; document.querySelector('[data-filter-condition-apply]').click(); })()");
  await waitFor("document.querySelector('td[data-row=\"6\"][data-col=\"0\"]') && !document.querySelector('td[data-row=\"3\"][data-col=\"0\"]')");
  results.checks.textCondition = true;

  await openFilter(3);
  await evaluate("document.querySelector('[data-filter-show-all]').click()");
  await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"0\"]') && document.querySelector('td[data-row=\"5\"][data-col=\"0\"]')");
  await enableFilterMode();
  await openFilter(3);
  await evaluate("document.querySelector('[data-filter-tab=\"color\"]').click()");
  await evaluate("[...document.querySelectorAll('[data-filter-color]')].find((input) => input.value === 'F9E9E5').click()");
  await evaluate("document.querySelector('[data-filter-color-apply]').click()");
  await waitFor("!!document.querySelector('td[data-row=\"1\"][data-col=\"3\"]') && !document.querySelector('td[data-row=\"2\"][data-col=\"3\"]') && !!document.querySelector('td[data-row=\"3\"][data-col=\"3\"]') && !!document.querySelector('td[data-row=\"6\"][data-col=\"3\"]')");
  if (await visible(2, 3) || await visible(4, 3) || await visible(5, 3) || !(await visible(1, 3)) || !(await visible(3, 3)) || !(await visible(6, 3))) throw new Error('Color filter failed');
  await setFill(1, 3, '#E7EEE8');
  await filterMenu('reapply');
  await waitFor("!document.querySelector('td[data-row=\"1\"][data-col=\"3\"]')");
  results.checks.colorAndReapply = true;

  await filterMenu('show-all');
  await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"0\"]') && document.querySelector('td[data-row=\"5\"][data-col=\"0\"]')");
  await filterMenu('advanced');
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.firstColumn.value = '1'; form.elements.firstType.value = 'number'; form.elements.firstType.dispatchEvent(new Event('change', { bubbles: true })); form.elements.firstOperator.value = 'greater'; form.elements.firstValue.value = '50'; form.elements.secondColumn.value = '0'; form.elements.secondType.value = 'text'; form.elements.secondType.dispatchEvent(new Event('change', { bubbles: true })); form.elements.secondOperator.value = 'equal'; form.elements.secondValue.value = '甲'; form.requestSubmit(); })()");
  await waitFor("document.querySelector('td[data-row=\"6\"][data-col=\"0\"]') && !document.querySelector('td[data-row=\"5\"][data-col=\"0\"]') && !document.querySelector('td[data-row=\"3\"][data-col=\"0\"]')");
  results.checks.advancedFilter = true;

  await filterMenu('show-all');
  await waitFor("document.querySelector('td[data-row=\"5\"][data-col=\"0\"]')");
  await enableFilterMode();
  await applyValues(0, ['甲', '丙', '']);
  await openFilter(1);
  await evaluate("(() => { const input = document.querySelector('[data-filter-condition-value]'); input.value = '25'; document.querySelector('[data-filter-condition-apply]').click(); })()");
  await waitFor("!document.querySelector('td[data-row=\"1\"][data-col=\"0\"]')");
  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地' && !window.jianzuoApp.isBusy");
  const filePath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  const zip = await JSZip.loadAsync(await fs.readFile(filePath));
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const xlsx = { autoFilter: sheetXml.includes('<autoFilter'), columns: (sheetXml.match(/<filterColumn/g) || []).length, customFilters: sheetXml.includes('<customFilters') };
  if (!xlsx.autoFilter || xlsx.columns !== 2 || !xlsx.customFilters) throw new Error(`XLSX filter export failed: ${JSON.stringify(xlsx)}`);
  results.checks.xlsxExport = xlsx;
  results.savedFile = filePath;

  await dropFile(filePath, 'filter-roundtrip.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  await waitFor("document.querySelectorAll('[data-filter-column]').length === 16 && !document.querySelector('td[data-row=\"1\"][data-col=\"0\"]')", 30000);
  const roundtrip = await evaluate("({ headers: document.querySelectorAll('[data-filter-column]').length, filtered: document.querySelectorAll('[data-filter-column].is-filtered').length, row2: !!document.querySelector('td[data-row=\"1\"][data-col=\"0\"]'), row4: !!document.querySelector('td[data-row=\"3\"][data-col=\"0\"]'), row7: !!document.querySelector('td[data-row=\"6\"][data-col=\"0\"]') })");
  if (roundtrip.headers !== 16 || roundtrip.filtered !== 2 || roundtrip.row2 || !roundtrip.row4 || !roundtrip.row7) throw new Error(`XLSX filter roundtrip failed: ${JSON.stringify(roundtrip)}`);
  await filterMenu('show-all');
  await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"0\"]') && document.querySelector('td[data-row=\"5\"][data-col=\"0\"]')");
  results.checks.xlsxRoundtrip = { ...roundtrip, clearRestored: true };

  const offsetWorkbook = new ExcelJS.Workbook();
  const offsetSheet = offsetWorkbook.addWorksheet('偏移筛选');
  ['类别', '数值', '标记'].forEach((value, index) => { offsetSheet.getCell(1, index + 2).value = value; });
  [
    ['甲', 10, '红'], ['乙', 20, '蓝'], ['甲', 30, '红'],
    ['丙', 40, '绿'], ['乙', 50, '蓝'], ['甲', 60, '红']
  ].forEach((values, row) => values.forEach((value, column) => { offsetSheet.getCell(row + 2, column + 2).value = value; }));
  offsetSheet.autoFilter = 'B1:D7';
  const offsetBuffer = await offsetWorkbook.xlsx.writeBuffer();
  const offsetZip = await JSZip.loadAsync(offsetBuffer);
  const offsetXml = await offsetZip.file('xl/worksheets/sheet1.xml').async('string');
  const criteria = '<autoFilter ref="B1:D7"><filterColumn colId="0"><filters><filter val="甲"/><filter val="丙"/></filters></filterColumn><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="25"/></customFilters></filterColumn></autoFilter>';
  if (!/<autoFilter ref="B1:D7"\s*\/>/.test(offsetXml)) throw new Error('Offset filter fixture was not created');
  offsetZip.file('xl/worksheets/sheet1.xml', offsetXml.replace(/<autoFilter ref="B1:D7"\s*\/>/, criteria));
  const offsetPath = path.join(artifacts, 'offset-filter.xlsx');
  await fs.writeFile(offsetPath, await offsetZip.generateAsync({ type: 'nodebuffer' }));
  await dropFile(offsetPath, 'offset-filter.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  await waitFor("!!document.querySelector('td[data-row=\"4\"][data-col=\"1\"]') && !!document.querySelector('td[data-row=\"6\"][data-col=\"1\"]') && !document.querySelector('td[data-row=\"1\"][data-col=\"1\"]')", 30000);
  const offsetImport = await evaluate("({ header: !!document.querySelector('td[data-row=\"0\"][data-col=\"1\"]'), categoryFiltered: document.querySelector('[data-filter-column=\"1\"]')?.classList.contains('is-filtered'), numberFiltered: document.querySelector('[data-filter-column=\"2\"]')?.classList.contains('is-filtered'), firstHidden: !document.querySelector('td[data-row=\"1\"][data-col=\"1\"]'), fourthVisible: !!document.querySelector('td[data-row=\"4\"][data-col=\"1\"]'), seventhVisible: !!document.querySelector('td[data-row=\"6\"][data-col=\"1\"]') })");
  if (!offsetImport.header || !offsetImport.categoryFiltered || !offsetImport.numberFiltered || !offsetImport.firstHidden || !offsetImport.fourthVisible || !offsetImport.seventhVisible) throw new Error(`Offset filter import failed: ${JSON.stringify(offsetImport)}`);
  await evaluate("window.__offsetPrevious = JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''; document.querySelector('[data-action=\"save\"]').click()");
  await waitFor("!window.jianzuoApp.isBusy && JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path !== window.__offsetPrevious");
  const offsetSavedPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  const offsetSavedZip = await JSZip.loadAsync(await fs.readFile(offsetSavedPath));
  const offsetSavedXml = await offsetSavedZip.file('xl/worksheets/sheet1.xml').async('string');
  const offsetExport = { range: offsetSavedXml.includes('<autoFilter ref="B1:D7"'), relativeColumns: (offsetSavedXml.match(/<filterColumn colId="[01]"/g) || []).length, absoluteColumns: offsetSavedXml.includes('filterColumn colId="2"') };
  if (!offsetExport.range || offsetExport.relativeColumns !== 2 || offsetExport.absoluteColumns) throw new Error(`Offset filter export failed: ${JSON.stringify(offsetExport)}`);
  await dropFile(offsetSavedPath, 'offset-roundtrip.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  await waitFor("!!document.querySelector('td[data-row=\"4\"][data-col=\"1\"]') && !!document.querySelector('td[data-row=\"6\"][data-col=\"1\"]') && !document.querySelector('td[data-row=\"1\"][data-col=\"1\"]')", 30000);
  results.checks.offsetFilter = { import: offsetImport, export: offsetExport, roundtrip: true };

  results.exceptions = exceptions;
  results.passed = exceptions.length === 0;
  console.log(JSON.stringify(results, null, 2));
  if (!results.passed) process.exitCode = 1;
} catch (error) {
  try { console.error('DOM diagnostics:', JSON.stringify(await evaluate("({ toast: Array.from(document.querySelectorAll('.toast')).at(-1)?.textContent, modal: document.querySelector('.sheet-modal')?.className, popover: document.querySelector('.filter-popover')?.className })"))); } catch {}
  throw error;
} finally {
  socket.close();
  await closeBrowser();
}
