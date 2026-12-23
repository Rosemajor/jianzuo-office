import fs from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';
import assert from 'node:assert/strict';
import { cellName, evaluateFormula, rewriteFormulaReferences } from '../src/lib/formula.js';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

// --unit runs only isolated in-memory regressions: no Electron, UI, or file saves.
if (process.argv.includes('--unit')) {
  await verifySheetState();
  process.exit(0);
}

async function verifySheetState() {
  const { DOMParser: XmlParser, XMLSerializer } = await import('@xmldom/xmldom');
  const elementPrototype = Object.getPrototypeOf(new XmlParser().parseFromString('<root/>', 'application/xml').documentElement);
  if (!elementPrototype.append) elementPrototype.append = function (...nodes) { nodes.forEach((node) => this.appendChild(node)); };
  const node = (value = '') => ({ value, textContent: '', scrollTop: 0, scrollLeft: 0, listeners: {},
    addEventListener(type, listener) { this.listeners[type] = listener; },
    removeEventListener(type) { delete this.listeners[type]; },
    querySelectorAll: () => [], focus() {}, scrollIntoView() {}, remove() {},
    classList: { toggle() {}, add() {}, remove() {} }
  });
  const title = node();
  const formula = node();
  const status = node();
  const grid = node();
  let showGrid = true;
  const elements = new Map([
    ['.document-title', title], ['[data-formula-input]', formula], ['[data-save-status]', status],
    ['[data-cell-reference]', node()], ['[data-cell-format]', node()], ['[data-sheet-stats]', node()],
    ['[data-editor-home]', node()], ['[data-sheet-add]', node()], ['[data-sheet-export-toggle]', node()]
  ]);
  const document = {
    ...node(), querySelectorAll: () => [],
    querySelector: (selector) => selector === '.sheet-grid-wrap' ? (showGrid ? grid : null) : elements.get(selector) || null
  };
  let systemClipboard = '';
  const navigator = { clipboard: {
    writeText: async (text) => { systemClipboard = text; },
    readText: async () => systemClipboard
  } };
  let changed = 0;
  let savedCount = 0;
  let adapter;
  let saveHandler = async () => 'memory.xlsx';
  let importHandler;
  const remembered = [];
  const app = {
    activeDoc: null, currentView: 'sheet', render() {}, navigate() {},
    documentChanged() { changed += 1; }, documentSaved() { savedCount += 1; },
    registerWorkspace(_type, value) { adapter = value; },
    rememberDocument(...args) { remembered.push(args); }
  };
  const window = { jianzuoApp: app, cancelAnimationFrame() {}, requestAnimationFrame: () => 1 };
  const source = (await fs.readFile(new URL('../src/views/sheet.js', import.meta.url), 'utf8'))
    .replace(/^import .*;\r?$/gm, '').replace(/^export /gm, '');
  const api = new Function('window', 'document', 'navigator', 'icon', 'cellName', 'evaluateFormula', 'rewriteFormulaReferences',
    'toast', 'getExtension', 'readText', 'saveBlob', 'addRecent', 'importXls', 'DOMParser', 'XMLSerializer',
    `${source}\nreturn { renderSheet, bindSheet, captureSheetSession, restoreSheetSession, emptySheet, copySelection, pasteSelection,
      snapshot, undo, redo, markDirty, recordInput, saveDocument, createWorkbookBlob, importXlsx, loadImportedSheet,
      filterConditionMatches, get state() { return state; },
      internals: () => ({ history, future, clipboard, formatPainter, inputSnapshotPending }),
      painter: () => { formatPainter = { bold: true }; },
      select: (row, column, endRow = row, endColumn = column) => {
        state.selectionAnchor = { row, column }; state.selected = { row: endRow, column: endColumn };
        document.querySelector('[data-formula-input]').value = String(currentSheet().cells[cellName(endRow, endColumn)] ?? '');
      }
    };`)(window, document, navigator, () => '', cellName, evaluateFormula, rewriteFormulaReferences,
    () => {}, (name) => path.extname(name), (buffer) => new TextDecoder().decode(buffer),
    (...args) => saveHandler(...args), () => {}, (...args) => importHandler(...args), XmlParser, XMLSerializer);
  let checks = 0;
  const check = (actual, expected, message) => { assert.deepEqual(actual, expected, message); checks += 1; };
  const start = (name, options = {}) => {
    app.activeDoc = { id: name, name, ...options };
    api.renderSheet(app.activeDoc);
    title.value = name;
    formula.value = '';
    return api.state;
  };
  const edit = (value) => { api.snapshot(); api.state.sheets[0].cells.A1 = value; api.markDirty(); };
  const deferred = () => { let resolve; const promise = new Promise((done) => { resolve = done; }); return { promise, resolve }; };

  start('first');
  edit('old');
  api.copySelection(true);
  api.painter();
  api.recordInput();
  start('second');
  api.undo();
  check(api.state.sheets[0].cells, {}, 'new workbooks cannot undo another document');
  check(api.internals(), { history: [], future: [], clipboard: null, formatPainter: null, inputSnapshotPending: false });

  edit('A'); edit('B'); api.undo();
  api.state.zoom = 140;
  api.select(0, 0, 2, 2);
  const session = structuredClone(api.captureSheetSession());
  const originalDoc = app.activeDoc;
  start('third'); edit('unrelated');
  api.restoreSheetSession(session);
  app.activeDoc = originalDoc;
  title.value = originalDoc.name;
  api.renderSheet(originalDoc, { preserve: true });
  let cleanup = api.bindSheet();
  check(api.state.selectionAnchor, { row: 0, column: 0 });
  check(api.state.selected, { row: 2, column: 2 });
  check(api.state.zoom, 140);
  api.redo(); check(api.state.sheets[0].cells.A1, 'B');
  api.undo(); check(api.state.sheets[0].cells.A1, 'A');
  check(session.state.sheets[0].cells.A1, 'A', 'restored state is detached from session');
  formula.value = '=SUM(1,2)';
  formula.listeners.input();
  const editedSession = api.captureSheetSession();
  check(editedSession.state.sheets[0].cells.C3, '=SUM(1,2)', 'capture commits formula edit');
  check(changed > 0, true, 'mutations notify main');
  cleanup();
  check(Object.keys(document.listeners), [], 'document listeners cleaned');

  start('cut');
  const sourceSheet = api.state.sheets[0];
  Object.assign(sourceSheet.cells, { A1: 'move', B1: 'two' });
  sourceSheet.styles.A1 = { bold: true };
  sourceSheet.comments.A1 = 'note'; sourceSheet.links.A1 = 'https://example.com';
  api.select(0, 0); api.copySelection(true);
  const targetSheet = api.emptySheet('target');
  targetSheet.cells.A1 = 'keep'; api.state.sheets.push(targetSheet); api.state.activeSheet = 1;
  api.select(1, 1); await api.pasteSelection();
  check(sourceSheet.cells.A1, undefined);
  check(targetSheet.cells, { A1: 'keep', B2: 'move' }, 'cross-sheet cut never deletes target source coordinates');
  check([targetSheet.styles.B2, targetSheet.comments.B2, targetSheet.links.B2], [{ bold: true }, 'note', 'https://example.com']);
  api.undo(); check(api.state.sheets[0].cells.A1, 'move');
  check(api.state.sheets[1].cells.B2, undefined, 'cross-sheet cut is one undo step');

  start('overlap');
  Object.assign(api.state.sheets[0].cells, { A1: 'a', B1: 'b', C1: 'c' });
  api.select(0, 0, 0, 1); api.copySelection(true); api.select(0, 1); await api.pasteSelection();
  check(api.state.sheets[0].cells, { B1: 'a', C1: 'b' }, 'overlapping cut keeps detached values');
  api.select(0, 1); api.copySelection(true); api.state.sheets[0].cells.B1 = 'changed';
  api.select(1, 0); await api.pasteSelection();
  check(api.state.sheets[0].cells, { B1: 'changed', C1: 'b' }, 'changed source cancels cut');
  api.select(0, 1); api.copySelection(true);
  api.state.sheets = [api.emptySheet(api.state.sheets[0].name)];
  api.select(1, 0); await api.pasteSelection();
  check(api.state.sheets[0].cells, {}, 'deleted source cancels cut even when name is reused');
  edit('same value'); api.select(0, 0); api.copySelection(true);
  api.state.sheets[0].cells = { A1: 'same value' }; api.select(1, 0); await api.pasteSelection();
  check(api.state.sheets[0].cells, { A1: 'same value' }, 'replaced/remapped source cells cancel cut');

  edit('protected'); api.select(0, 0); api.copySelection(true); api.select(1, 0);
  await api.pasteSelection('external');
  check(api.state.sheets[0].cells, { A1: 'protected', A2: 'external' }, 'external clipboard cannot trigger cut deletion');
  api.select(0, 0); api.copySelection(true); await api.internals().clipboard.write;
  systemClipboard = 'system external'; api.select(2, 0); await api.pasteSelection();
  check(api.state.sheets[0].cells.A1, 'protected');
  check(api.state.sheets[0].cells.A3, 'system external');
  api.select(0, 0); api.copySelection(true); api.select(3, 0); await api.pasteSelection(null, { mode: 'values' });
  check(api.state.sheets[0].cells.A1, 'protected', 'special paste does not delete source');
  api.select(0, 0); api.copySelection(true); api.select(4, 0);
  navigator.clipboard.readText = async () => { throw new Error('permission denied'); };
  await api.pasteSelection();
  check([api.state.sheets[0].cells.A1, api.state.sheets[0].cells.A5], [undefined, 'protected'], 'denied clipboard access uses validated internal cut');
  const delayedPaste = deferred();
  navigator.clipboard.readText = () => delayedPaste.promise;
  const paste = api.pasteSelection(); start('paste switched'); delayedPaste.resolve('late'); await paste;
  check(api.state.sheets[0].cells, {}, 'async paste cannot write another document');

  start('load old', { fileName: 'old.xls', arrayBuffer: new ArrayBuffer(1) });
  const delayedLoad = deferred(); const loadEntered = deferred();
  importHandler = () => { loadEntered.resolve(); return delayedLoad.promise; };
  showGrid = false; cleanup = api.bindSheet();
  check(adapter.ready(), false, 'loading adapter is registered and not ready');
  cleanup();
  const loading = api.loadImportedSheet(); await loadEntered.promise;
  start('load new'); delayedLoad.resolve({ sheets: [api.emptySheet('stale')], warnings: [] }); await loading;
  check(api.state.sheets[0].name, 'Sheet1', 'stale load result discarded');
  check(api.state.loading, false);
  start('csv', { fileName: 'csv.csv', arrayBuffer: new TextEncoder().encode('name,value\na,1').buffer });
  let bound = false;
  app.render = () => check(bound, true, 'CSV load renders only after bind returns cleanup');
  cleanup = api.bindSheet(); bound = true;
  await Promise.resolve();
  check(adapter.ready(), true); check(api.state.sheets[0].cells.B2, '1');
  cleanup(); app.render = () => {}; showGrid = true;

  start('save old'); edit('saved content');
  cleanup = api.bindSheet(); check(adapter.ready(), true); check(typeof adapter.save, 'function');
  const saveEntered = deferred(); const finishSave = deferred();
  saveHandler = async (blob, name) => { saveEntered.resolve({ blob, name }); return finishSave.promise; };
  const saving = adapter.save(); const exported = await saveEntered.promise;
  start('save new'); edit('new content');
  finishSave.resolve('old.xlsx'); await saving;
  check(api.state.name, 'save new'); check(api.state.dirty, true); check(savedCount, 0);
  check(exported.name, 'save old.xlsx'); check(remembered.at(-1)[0], 'save old');
  const zip = await JSZip.loadAsync(await exported.blob.arrayBuffer());
  check((await zip.file('xl/sharedStrings.xml').async('string')).includes('saved content'), true);
  cleanup();

  start('save revision'); edit('snapshot'); cleanup = api.bindSheet();
  const enteredRevision = deferred(); const finishRevision = deferred();
  saveHandler = async () => { enteredRevision.resolve(); return finishRevision.promise; };
  const savingRevision = api.saveDocument(); await enteredRevision.promise; edit('newer');
  finishRevision.resolve('revision.xlsx'); await savingRevision;
  check(api.state.dirty, true, 'save cannot clear later edits'); check(savedCount, 0);
  saveHandler = async () => 'done.xlsx'; await api.saveDocument();
  check(api.state.dirty, false); check(savedCount, 1, 'successful current save notifies main');
  api.undo(); check(api.state.dirty, true, 'undo after save marks dirty');
  saveHandler = async () => null; check(await api.saveDocument(), null);
  check(api.state.dirty, true, 'cancelled save keeps dirty state'); check(savedCount, 1);
  cleanup();
  start('blob origin'); edit('isolated workbook');
  const pendingBlob = api.createWorkbookBlob();
  start('blob switched'); edit('other workbook');
  const isolatedZip = await JSZip.loadAsync(await (await pendingBlob).arrayBuffer());
  const strings = await isolatedZip.file('xl/sharedStrings.xml').async('string');
  check(strings.includes('isolated workbook') && !strings.includes('other workbook'), true, 'workbook serialization uses a detached origin snapshot');

  start('filters');
  const sheet = api.state.sheets[0];
  sheet.rows = 6; sheet.cols = 1;
  sheet.cells = { A1: 'number', A2: 5, A3: 10, A4: 15, A5: 20, A6: 25 };
  const roundtrip = async (rule) => {
    sheet.filter = { range: 'A1:A6', columns: { 0: rule }, hiddenRows: [] };
    const blob = await api.createWorkbookBlob();
    const buffer = await blob.arrayBuffer();
    const zip = await JSZip.loadAsync(buffer);
    const xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    const imported = await api.importXlsx(buffer);
    return { xml, rule: imported[0].filter.columns[0] };
  };
  const between = { kind: 'condition', dataType: 'number', operator: 'between', value: '10', value2: '20' };
  let result = await roundtrip(between);
  check(/<customFilters and="1"/.test(result.xml), true, 'BETWEEN exports AND');
  check([5, 10, 15, 20, 25].map((value) => api.filterConditionMatches(value, result.rule)), [false, true, true, true, false]);
  result = await roundtrip({ ...between, operator: 'outside' });
  check(/<customFilters and="0"/.test(result.xml), true, 'outside exports OR');
  check([5, 10, 15, 20, 25].map((value) => api.filterConditionMatches(value, result.rule)), [true, false, false, false, true]);
  result = await roundtrip({ kind: 'condition', dataType: 'number', conjunction: 'or', conditions: [{ operator: 'equal', value: '5' }, { operator: 'equal', value: '25' }] });
  check([5, 15, 25].map((value) => api.filterConditionMatches(value, result.rule)), [true, false, true], 'arbitrary OR is not misread as between');
  result = await roundtrip({ kind: 'condition', dataType: 'number', conjunction: 'or', conditions: [{ operator: 'greaterOrEqual', value: '10' }, { operator: 'lessOrEqual', value: '20' }] });
  check([5, 15, 25].map((value) => api.filterConditionMatches(value, result.rule)), [true, true, true], 'OR bounds retain their original meaning');
  check(api.filterConditionMatches('2026-12-10', { dataType: 'date', operator: 'between', value: '2026-12-01', value2: '2026-12-31' }), true);
  console.log(JSON.stringify({ passed: true, checks, mode: 'sheet-unit' }, null, 2));
}

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
await fs.mkdir(artifacts, { recursive: true });
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

async function waitForSave(timeout = 20000) {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    const snapshot = await evaluate("({ status: document.querySelector('[data-save-status]')?.textContent, busy: window.jianzuoApp.isBusy, toast: Array.from(document.querySelectorAll('.toast')).at(-1)?.textContent || '' })");
    if (snapshot.toast.includes('保存失败')) throw new Error(snapshot.toast);
    if (snapshot.status === '已保存到本地' && !snapshot.busy) return;
    await sleep(150);
  }
  throw new Error('保存工作簿超时');
}

async function connectCdp() {
  const targets = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`);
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
  await sleep(500);
  socket.close();
}

const { socket, send, exceptions } = await connectCdp();
const results = { checks: {}, savedFile: '', screenshots: [], exceptions };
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
    await sleep(150);
  }
  throw new Error(`Timeout waiting for ${expression}`);
};
const select = (startRow, startColumn, endRow = startRow, endColumn = startColumn) => evaluate(`(() => { const a = document.querySelector('td[data-row="${startRow}"][data-col="${startColumn}"]'); const b = document.querySelector('td[data-row="${endRow}"][data-col="${endColumn}"]'); a.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); b.dispatchEvent(new MouseEvent('mouseover', { bubbles: true })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()`);
const setCell = (row, column, value) => evaluate(`(() => { const cell = document.querySelector('td[data-row="${row}"][data-col="${column}"]'); cell.textContent = ${JSON.stringify(String(value))}; cell.dispatchEvent(new Event('input', { bubbles: true })); })()`);
const action = (name) => evaluate(`document.querySelector('[data-sheet-action="${name}"]').click()`);
const panel = (name) => evaluate(`document.querySelector('[data-sheet-panel="${name}"]').click()`);
const recentPath = () => evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");

try {
  await waitFor('.home-page');
  await evaluate("document.querySelector('.nav-item[data-nav=\"sheet\"]').click()");
  await waitFor('.sheet-grid');

  await setCell(0, 0, '合并标题');
  await setCell(0, 1, '待删除');
  await setCell(0, 2, 95);
  await setCell(1, 2, 40);
  await setCell(2, 2, 75);
  await setCell(0, 3, '是');
  await setCell(1, 3, '否');
  await setCell(2, 3, '是');
  await setCell(0, 4, '备注');
  await select(0, 0, 0, 1);
  await action('merge');
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.getAttribute('colspan') === '2'");
  const merged = await evaluate("!document.querySelector('td[data-row=\"0\"][data-col=\"1\"]')");
  await action('unmerge');
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"1\"]')");
  results.checks.merge = merged;

  await select(0, 0, 0, 2);
  await evaluate("(() => { const size = document.querySelector('[data-font-size]'); size.value = '16'; size.dispatchEvent(new Event('change', { bubbles: true })); const color = document.querySelector('[data-text-color]'); color.value = '#123456'; color.dispatchEvent(new Event('input', { bubbles: true })); })()");
  await evaluate("document.querySelector('[data-border=\"all\"]').click()");
  await action('wrap');
  const formatting = await evaluate("(() => { const cell = document.querySelector('td[data-row=\"0\"][data-col=\"0\"]'); return { size: cell.style.fontSize, color: cell.style.color, border: cell.style.borderTopWidth, wrap: cell.style.whiteSpace }; })()");
  if (formatting.size !== '16px' || formatting.color !== 'rgb(18, 52, 86)' || formatting.border !== '1px' || formatting.wrap !== 'normal') throw new Error(`Formatting failed: ${JSON.stringify(formatting)}`);
  await select(0, 0);
  await action('format-painter');
  await evaluate("(() => { const cell = document.querySelector('td[data-row=\"0\"][data-col=\"3\"]'); cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); cell.click(); })()");
  const painterSize = await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"3\"]').style.fontSize");
  results.checks.formatPainter = painterSize === '16px';

  await action('find');
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.find.value = '合并标题'; form.elements.replace.value = '合并标题已替换'; form.requestSubmit(); })()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.textContent === '合并标题已替换'");
  results.checks.findReplace = true;

  await select(0, 2, 2, 2);
  await action('conditional');
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.type.value = 'number'; form.elements.operator.value = 'greater'; form.elements.value.value = '60'; form.elements.fill.value = '#ffe0b2'; form.requestSubmit(); })()");
  await waitFor(".sheet-grid td[data-row=\"0\"][data-col=\"2\"]");
  const conditional = await evaluate("getComputedStyle(document.querySelector('td[data-row=\"0\"][data-col=\"2\"]')).backgroundColor");
  const conditionalOther = await evaluate("getComputedStyle(document.querySelector('td[data-row=\"1\"][data-col=\"2\"]')).backgroundColor");
  if (!conditional.includes('255, 224, 178') || conditionalOther.includes('255, 224, 178')) throw new Error(`Conditional formatting failed: ${JSON.stringify({ conditional, conditionalOther, markup: await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"2\"]').outerHTML"), css: await evaluate("document.querySelector('.sheet-grid-wrap style').textContent") })})`);
  results.checks.conditionalFormatting = true;

  await select(0, 3, 2, 3);
  await action('validation');
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.type.value = 'list'; form.elements.values.value = '是,否,允许'; form.requestSubmit(); })()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"3\"]')?.dataset.validation === 'list'");
  await setCell(0, 3, '也许');
  await waitFor("Array.from(document.querySelectorAll('.toast')).at(-1)?.textContent.includes('请选择')");
  const validationValue = await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"3\"]').textContent");
  if (validationValue !== '是') throw new Error('Invalid input was not rejected');
  await setCell(0, 3, '允许');
  results.checks.validation = true;

  await select(0, 4);
  await action('comment');
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.comment.value = '审核批注'; form.requestSubmit(); })()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"4\"]')?.classList.contains('has-comment')");
  results.checks.comment = true;

  await setCell(0, 5, '示例链接');
  await select(0, 5);
  await action('link');
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.url.value = 'https://example.com'; form.elements.text.value = '示例链接'; form.requestSubmit(); })()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"5\"]')?.style.textDecoration.includes('underline')");
  results.checks.hyperlink = true;

  await panel('insert');
  await evaluate(`(() => { const original = HTMLInputElement.prototype.click; HTMLInputElement.prototype.click = function () { const bytes = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9Z6ZkAAAAASUVORK5CYII='), (char) => char.charCodeAt(0)); const transfer = new DataTransfer(); transfer.items.add(new File([bytes], 'pixel.png', { type: 'image/png' })); this.files = transfer.files; this.dispatchEvent(new Event('change', { bubbles: true })); HTMLInputElement.prototype.click = original; }; })()`);
  await action('image');
  await waitFor('.sheet-image');
  results.checks.image = true;

  await setCell(0, 6, '类别');
  await setCell(0, 7, '数值');
  await setCell(1, 6, '甲'); await setCell(1, 7, 10);
  await setCell(2, 6, '乙'); await setCell(2, 7, 20);
  await setCell(3, 6, '甲'); await setCell(3, 7, 30);
  await select(1, 6);
  await action('filter');
  await waitFor('.filter-menu-popover');
  await evaluate("document.querySelector('[data-filter-menu=\"filter\"]').click()");
  await waitFor('.filter-popover');
  await evaluate("(() => { const input = Array.from(document.querySelectorAll('[data-filter-value]')).find((item) => item.value === '乙'); input.checked = false; input.dispatchEvent(new Event('change', { bubbles: true })); })()");
  await evaluate("document.querySelector('[data-filter-apply]').click()");
  await waitFor("!document.querySelector('td[data-row=\"2\"][data-col=\"6\"]')");
  const filterHidden = await evaluate("!document.querySelector('td[data-row=\"2\"][data-col=\"6\"]') && !!document.querySelector('td[data-row=\"1\"][data-col=\"6\"]') && !!document.querySelector('td[data-row=\"3\"][data-col=\"6\"]')");
  await action('clear-filter');
  await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"6\"]')");
  results.checks.filter = filterHidden;

  await select(1, 1);
  await panel('view');
  await evaluate("document.querySelector('[data-freeze=\"current\"]').click()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.style.position === 'sticky'");
  await evaluate("document.querySelector('[data-zoom=\"in\"]').click()");
  const zoom = await evaluate("document.querySelector('.sheet-grid').style.zoom");
  await action('gridlines');
  const gridlinesHidden = await evaluate("document.querySelector('.sheet-grid-wrap').classList.contains('hide-gridlines')");
  if (zoom !== '1.1' || !gridlinesHidden) throw new Error('View controls failed');
  results.checks.view = { freeze: true, zoom, gridlinesHidden };

  await setCell(1, 6, '甲'); await setCell(1, 7, 9);
  await setCell(2, 6, '甲'); await setCell(2, 7, 9);
  await setCell(3, 6, '乙'); await setCell(3, 7, 3);
  await select(1, 6, 2, 7);
  await action('duplicates');
  await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"6\"]')?.textContent === ''");
  results.checks.duplicates = true;

  await setCell(1, 6, '乙'); await setCell(1, 7, 20);
  await setCell(2, 6, '甲'); await setCell(2, 7, 10);
  await setCell(3, 6, '丙'); await setCell(3, 7, 15);
  await select(1, 7);
  await action('multi-sort');
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.first.value = '7'; form.elements.firstDirection.value = 'asc'; form.requestSubmit(); })()");
  await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"6\"]')?.textContent === '甲'");
  results.checks.multiSort = true;

  await setCell(0, 8, '=Sheet2!A1*2');
  await evaluate("document.querySelector('[data-sheet-add]').click()");
  await waitFor("document.querySelectorAll('[data-sheet-tab]').length === 2");
  await setCell(0, 0, 7);
  await evaluate("document.querySelector('[data-sheet-tab=\"0\"]').click()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"8\"]')?.textContent === '14'");
  results.checks.crossSheetFormula = true;

  await evaluate("document.querySelector('[data-sheet-tab=\"0\"]').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }))");
  await waitFor('.sheet-modal');
  await evaluate("(() => { const form = document.querySelector('.sheet-modal form'); form.elements.name.value = '数据总表'; form.requestSubmit(); })()");
  await waitFor("document.querySelector('[data-sheet-tab=\"0\"]')?.textContent === '数据总表'");
  await evaluate("document.querySelector('[data-sheet-tab=\"0\"]').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }))");
  await waitFor('.sheet-tab-popover');
  await evaluate("document.querySelector('[data-sheet-tab-command=\"duplicate\"]').click()");
  await waitFor("document.querySelectorAll('[data-sheet-tab]').length === 3");
  await evaluate("document.querySelector('[data-sheet-tab=\"1\"]').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }))");
  await waitFor('.sheet-tab-popover');
  await evaluate("document.querySelector('[data-sheet-tab-command=\"delete\"]').click()");
  await waitFor('.sheet-modal');
  await evaluate("document.querySelector('.sheet-modal form').requestSubmit()");
  await waitFor("document.querySelectorAll('[data-sheet-tab]').length === 2");
  results.checks.sheetManagement = true;

  await setCell(0, 10, 1); await setCell(0, 11, 2);
  await setCell(1, 10, 3); await setCell(1, 11, 4);
  await select(0, 10, 1, 11);
  await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"10\"]').dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'c', ctrlKey: true }))");
  await select(0, 13);
  await action('paste-special');
  await waitFor('.sheet-modal');
  await evaluate("document.querySelector('[data-sheet-choice=\"transpose\"]').click()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"14\"]')?.textContent === '3'");
  results.checks.pasteTranspose = true;

  await select(0, 13, 1, 14);
  await panel('page');
  await evaluate("document.querySelector('[data-page-orientation=\"landscape\"]').click()");
  await evaluate("(() => { const paper = document.querySelector('[data-page-paper]'); paper.value = 'A3'; paper.dispatchEvent(new Event('change', { bubbles: true })); })()");
  await action('print-area');
  await action('print-preview');
  await waitFor('.print-preview-sheet.is-landscape');
  await evaluate("document.querySelector('[data-close-sheet-dialog]').click()");
  results.checks.pageSetup = true;

  await panel('home');
  await select(0, 0, 0, 1);
  await action('merge');
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.getAttribute('colspan') === '2'");
  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitForSave();
  const filePath = await recentPath();
  const stat = await fs.stat(filePath);
  const zip = await JSZip.loadAsync(await fs.readFile(filePath));
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const workbookXml = await zip.file('xl/workbook.xml').async('string');
  const exported = {
    merge: sheetXml.includes('<mergeCell ref="A1:B1"'),
    validation: sheetXml.includes('<dataValidation'),
    conditional: sheetXml.includes('<conditionalFormatting'),
    freeze: sheetXml.includes('<pane'),
    landscape: sheetXml.includes('orientation="landscape"'),
    a3Paper: sheetXml.includes('paperSize="8"'),
    printArea: workbookXml.includes('_xlnm.Print_Area'),
    media: Object.keys(zip.files).some((name) => name.startsWith('xl/media/')),
    comments: Object.keys(zip.files).some((name) => /^xl\/comments\d+\.xml$/.test(name)),
    hyperlinks: Object.keys(zip.files).some((name) => name.includes('sheet1.xml.rels'))
  };
  if (Object.values(exported).some((value) => !value)) throw new Error(`XLSX export missing features: ${JSON.stringify(exported)}`);
  results.checks.xlsxExport = exported;
  results.savedFile = filePath;
  results.savedSize = stat.size;

  const base64 = (await fs.readFile(filePath)).toString('base64');
  await evaluate(`(async () => { const binary = atob(${JSON.stringify(base64)}); const bytes = new Uint8Array(binary.length); for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i); const transfer = new DataTransfer(); transfer.items.add(new File([bytes], 'roundtrip.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); document.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer })); })()`);
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.getAttribute('colspan') === '2'", 30000);
  await waitFor('.sheet-image');
  const roundtrip = await evaluate("({ merge: document.querySelector('td[data-row=\"0\"][data-col=\"0\"]').getAttribute('colspan') === '2', comment: document.querySelector('td[data-row=\"0\"][data-col=\"4\"]').classList.contains('has-comment'), hyperlink: document.querySelector('td[data-row=\"0\"][data-col=\"5\"]').style.textDecoration.includes('underline'), validation: document.querySelector('td[data-row=\"0\"][data-col=\"3\"]').dataset.validation, conditional: getComputedStyle(document.querySelector('td[data-row=\"0\"][data-col=\"2\"]')).backgroundColor, image: !!document.querySelector('.sheet-image'), formula: document.querySelector('td[data-row=\"0\"][data-col=\"8\"]').textContent, freeze: document.querySelector('td[data-row=\"0\"][data-col=\"0\"]').style.position })");
  if (!roundtrip.merge || !roundtrip.comment || !roundtrip.hyperlink || roundtrip.validation !== 'list' || !roundtrip.conditional.includes('244, 232, 212') || !roundtrip.image || roundtrip.formula !== '14' || roundtrip.freeze !== 'sticky') throw new Error(`XLSX roundtrip failed: ${JSON.stringify(roundtrip)}`);
  results.checks.xlsxRoundtrip = roundtrip;

  await select(0, 0);
  await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]').dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }))");
  await waitFor('.cell-context-menu');
  await evaluate("document.querySelector('[data-cell-command=\"insert-row-above\"]').click()");
  await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"0\"]')?.getAttribute('colspan') === '2'");
  const shifted = await evaluate("({ merge: document.querySelector('td[data-row=\"1\"][data-col=\"0\"]').getAttribute('colspan') === '2', comment: document.querySelector('td[data-row=\"1\"][data-col=\"4\"]').classList.contains('has-comment'), validation: document.querySelector('td[data-row=\"1\"][data-col=\"3\"]').dataset.validation, imageTop: document.querySelector('.sheet-image').style.top })");
  if (!shifted.merge || !shifted.comment || shifted.validation !== 'list' || shifted.imageTop !== '54px') throw new Error(`Structural metadata shift failed: ${JSON.stringify(shifted)}`);
  await evaluate("document.querySelector('[data-sheet-command=\"undo\"]').click()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.getAttribute('colspan') === '2'");
  results.checks.structuralMetadata = shifted;

  await select(0, 5);
  await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"5\"]').dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'x', ctrlKey: true }))");
  await select(0, 9);
  await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"9\"]').dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'v', ctrlKey: true }))");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"9\"]')?.textContent === '示例链接' && document.querySelector('td[data-row=\"0\"][data-col=\"5\"]')?.textContent === ''");
  const cutPaste = await evaluate("({ text: document.querySelector('td[data-row=\"0\"][data-col=\"9\"]').textContent, linked: document.querySelector('td[data-row=\"0\"][data-col=\"9\"]').style.textDecoration.includes('underline'), sourceCleared: document.querySelector('td[data-row=\"0\"][data-col=\"5\"]').textContent === '' })");
  if (!cutPaste.linked || !cutPaste.sourceCleared) throw new Error(`Cut/paste metadata failed: ${JSON.stringify(cutPaste)}`);
  results.checks.cutPaste = cutPaste;

  const capturePage = async (timeout = 8000) => Promise.race([
    send('Page.captureScreenshot', { format: 'png' }),
    new Promise((_, reject) => setTimeout(() => reject(new Error('screenshot timeout')), timeout)).catch(() => null)
  ]);
  const screenshot = await capturePage();
  if (screenshot) {
  const screenshotPath = path.join(artifacts, 'sheet-features.png');
  await fs.writeFile(screenshotPath, Buffer.from(screenshot.data, 'base64'));
  results.screenshots.push(screenshotPath);
  }
  results.exceptions = exceptions;
  results.passed = exceptions.length === 0;
  console.log(JSON.stringify(results, null, 2));
  if (!results.passed) process.exitCode = 1;
} catch (error) {
  try { console.error('DOM diagnostics:', JSON.stringify(await evaluate(`({ toast: Array.from(document.querySelectorAll('.toast')).at(-1)?.textContent, modal: document.querySelector('.sheet-modal')?.className, selection: document.querySelector('[data-cell-reference]')?.textContent, source: document.querySelector('td[data-row="0"][data-col="5"]')?.textContent, target: document.querySelector('td[data-row="0"][data-col="9"]')?.textContent })`))); } catch {}
  throw error;
} finally {
  socket.close();
  await closeBrowser();
}
