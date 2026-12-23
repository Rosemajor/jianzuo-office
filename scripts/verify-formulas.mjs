import fs from 'node:fs/promises';
import path from 'node:path';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
await fs.mkdir(artifacts, { recursive: true });
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
let checks = 0;
const check = (condition, message, details) => {
  checks += 1;
  if (!condition) throw new Error(`${message}${details === undefined ? '' : `: ${JSON.stringify(details)}`}`);
};

async function connectCdp() {
  const started = Date.now();
  let targets;
  while (Date.now() - started < 20000) {
    try { targets = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`); break; }
    catch { await sleep(300); }
  }
  if (!targets) throw new Error('Electron 调试端口启动超时');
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
  return { target, socket, send, exceptions };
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

const { target, socket, send, exceptions } = await connectCdp();
const results = { label: process.argv[2] || 'formula', url: target.url, checks: {}, exceptions };
const evaluate = async (expression) => {
  const response = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
  if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description || response.exceptionDetails.text);
  return response.result.value;
};
const waitFor = async (expression, timeout = 20000) => {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    if (await evaluate(`Boolean(${expression})`)) return;
    await sleep(120);
  }
  throw new Error(`Timeout waiting for ${expression}`);
};
const select = (row, column) => evaluate(`(() => { const cell = document.querySelector('td[data-row="${row}"][data-col="${column}"]'); cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()`);
const setCell = (row, column, value) => evaluate(`(() => { const cell = document.querySelector('td[data-row="${row}"][data-col="${column}"]'); cell.textContent = ${JSON.stringify(String(value))}; cell.dispatchEvent(new Event('input', { bubbles: true })); })()`);
const cell = (row, column) => evaluate(`document.querySelector('td[data-row="${row}"][data-col="${column}"]')?.textContent ?? null`);
const rawFormula = async (row, column) => {
  await waitFor(`document.querySelector('td[data-row="${row}"][data-col="${column}"]')`);
  await select(row, column);
  return evaluate("document.querySelector('[data-formula-input]').value");
};
const switchSheet = async (index) => {
  await evaluate(`document.querySelector('[data-sheet-tab="${index}"]').click()`);
  await waitFor(`document.querySelector('[data-sheet-tab="${index}"]').classList.contains('is-active')`);
};
const contextCommand = async (row, column, command) => {
  await evaluate(`(() => { const cell = document.querySelector('td[data-row="${row}"][data-col="${column}"]'); cell.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 300, clientY: 300 })); })()`);
  await waitFor("document.querySelector('.cell-context-menu')");
  await evaluate(`document.querySelector('[data-cell-command="${command}"]').click()`);
};
const newSheet = async () => {
  await evaluate("document.querySelector('.nav-item[data-nav=\"home\"]').click()");
  await waitFor("document.querySelector('.home-page')");
  await evaluate("document.querySelector('[data-new=\"sheet\"]').click()");
  await waitFor("document.querySelector('.sheet-grid')");
};

try {
  await waitFor("document.querySelector('.home-page')");
  await evaluate("document.querySelector('[data-new=\"sheet\"]').click()");
  await waitFor("document.querySelector('.sheet-grid')");
  setCell(0, 0, '甲');
  setCell(0, 1, '文本');
  setCell(0, 2, '=A1');
  setCell(0, 3, '=B1+1');
  setCell(1, 0, 2);
  setCell(1, 1, 3);
  setCell(1, 2, '=A2+B2');
  setCell(1, 3, '=Sheet2!A1');
  setCell(1, 4, '=SUM(A2:B2)');
  await evaluate("document.querySelector('[data-sheet-add]').click()");
  await waitFor("document.querySelectorAll('[data-sheet-tab]').length === 2");
  setCell(0, 0, '跨表文本');
  setCell(0, 1, 7);
  setCell(0, 2, '=Sheet1!B1+1');
  setCell(0, 3, '=Sheet1!A2*2');
  setCell(0, 4, '=SUM(Sheet1!A2:B2)');
  await switchSheet(0);
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"2\"]')?.textContent === '甲'");
  check(await cell(0, 2) === '甲', '直接文本引用应返回文本', await cell(0, 2));
  check((await cell(0, 3))?.startsWith('#'), '文本参与算术应显示公式错误', await cell(0, 3));
  check(await cell(1, 2) === '5' && await cell(1, 3) === '跨表文本' && await cell(1, 4) === '5', '本地与跨表直接引用', [await cell(1, 2), await cell(1, 3), await cell(1, 4)]);
  await switchSheet(1);
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"3\"]')?.textContent === '4'");
  check((await cell(0, 2))?.startsWith('#'), '跨表文本算术应显示公式错误', await cell(0, 2));
  check(await cell(0, 3) === '4' && await cell(0, 4) === '5', '跨表数值与区域引用', [await cell(0, 3), await cell(0, 4)]);
  await switchSheet(0);

  await contextCommand(1, 0, 'insert-row-above');
  await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"2\"]')?.textContent === '5'");
  check(await rawFormula(2, 2) === '=A3+B3', '插入行应重映射本地公式', await rawFormula(2, 2));
  check(await cell(2, 3) === '跨表文本' && await cell(2, 4) === '5', '插入行后公式结果应保持', [await cell(2, 3), await cell(2, 4)]);
  await switchSheet(1);
  check(await rawFormula(0, 3) === '=Sheet1!A3*2', '插入行应重映射其他表的跨表公式', await rawFormula(0, 3));
  check(await cell(0, 3) === '4' && await cell(0, 4) === '5', '跨表公式插入行后结果应保持', [await cell(0, 3), await cell(0, 4)]);
  await switchSheet(0);

  await contextCommand(1, 1, 'insert-col-left');
  await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"3\"]')?.textContent === '5'");
  check(await rawFormula(2, 3) === '=A3+C3', '插入列应重映射本地公式', await rawFormula(2, 3));
  check(await cell(2, 5) === '5', '插入列后区域公式结果应保持', await cell(2, 5));
  await switchSheet(1);
  check(await rawFormula(0, 2) === '=Sheet1!C1+1', '插入列应重映射其他表的跨表公式', await rawFormula(0, 2));
  check(await rawFormula(0, 3) === '=Sheet1!A3*2', '插入列不应误改未受影响的列引用', await rawFormula(0, 3));
  check(await rawFormula(0, 4) === '=SUM(Sheet1!A3:C3)' && await cell(0, 4) === '5', '插入列应扩展跨越插入点的区域引用', [await rawFormula(0, 4), await cell(0, 4)]);
  await switchSheet(0);

  await contextCommand(1, 0, 'delete-row');
  await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"3\"]')?.textContent === '5'");
  check(await rawFormula(1, 3) === '=A2+C2', '删除行应重映射本地公式', await rawFormula(1, 3));
  await switchSheet(1);
  check(await rawFormula(0, 3) === '=Sheet1!A2*2', '删除行应重映射跨表公式', await rawFormula(0, 3));
  check(await rawFormula(0, 4) === '=SUM(Sheet1!A2:C2)' && await cell(0, 4) === '5', '删除行应收缩跨表区域引用', [await rawFormula(0, 4), await cell(0, 4)]);
  await switchSheet(0);

  await contextCommand(1, 1, 'delete-column');
  await waitFor("document.querySelector('td[data-row=\"1\"][data-col=\"2\"]')?.textContent === '5'");
  check(await rawFormula(1, 2) === '=A2+B2', '删除列应重映射本地公式', await rawFormula(1, 2));
  check(await cell(1, 4) === '5', '删除列后区域公式结果应保持', await cell(1, 4));
  await switchSheet(1);
  check(await rawFormula(0, 3) === '=Sheet1!A2*2' && await cell(0, 3) === '4', '删除列后跨表公式应恢复正确', [await rawFormula(0, 3), await cell(0, 3)]);
  check(await rawFormula(0, 4) === '=SUM(Sheet1!A2:B2)' && await cell(0, 4) === '5', '删除列后跨表区域引用应恢复', [await rawFormula(0, 4), await cell(0, 4)]);
  results.checks.structure = true;

  await newSheet();
  const values = [['甲', 10], ['乙', 30], ['丙', 20]];
  values.forEach((row, index) => {
    setCell(index + 1, 0, row[0]);
    setCell(index + 1, 1, row[1]);
    setCell(index + 1, 2, `=B${index + 2}*2`);
  });
  setCell(2, 3, '=$B$2*2');
  await evaluate("document.querySelector('[data-sheet-add]').click()");
  await waitFor("document.querySelectorAll('[data-sheet-tab]').length === 2");
  setCell(0, 0, '=Sheet1!B3*2');
  await switchSheet(0);
  await select(0, 1);
  await evaluate("document.querySelector('[data-sort=\"asc\"]').click()");
  await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"0\"]')?.textContent === '丙'");
  check(await cell(1, 0) === '甲' && await cell(2, 0) === '丙' && await cell(3, 0) === '乙', '排序顺序', [await cell(1, 0), await cell(2, 0), await cell(3, 0)]);
  check(await cell(1, 2) === '20' && await cell(2, 2) === '40' && await cell(3, 2) === '60', '排序后相对引用应随公式行移动', [await cell(1, 2), await cell(2, 2), await cell(3, 2)]);
  check(await rawFormula(2, 2) === '=B3*2' && await rawFormula(3, 2) === '=B4*2', '排序后公式文本应平移', [await rawFormula(2, 2), await rawFormula(3, 2)]);
  check(await rawFormula(3, 3) === '=$B$2*2' && await cell(3, 3) === '20', '排序应保留绝对引用', [await rawFormula(3, 3), await cell(3, 3)]);
  await switchSheet(1);
  check(await cell(0, 0) === '40', '其他表公式应继续引用排序后的单元格', await cell(0, 0));
  await switchSheet(0);
  results.checks.sort = true;

  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地'");
  const filePath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  const base64 = (await fs.readFile(filePath)).toString('base64');
  await evaluate(`(() => { const binary = atob(${JSON.stringify(base64)}); const bytes = new Uint8Array(binary.length); for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i); const transfer = new DataTransfer(); transfer.items.add(new File([bytes], 'formula-roundtrip.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); document.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer })); })()`);
  await waitFor("document.querySelector('td[data-row=\"2\"][data-col=\"0\"]')?.textContent === '丙'", 30000);
  check(await cell(2, 2) === '40' && await rawFormula(2, 2) === '=B3*2', 'XLSX 往返应保留排序后的公式', [await cell(2, 2), await rawFormula(2, 2)]);
  results.checks.xlsxRoundtrip = true;

  results.checks.count = checks;
  results.exceptions = exceptions;
  results.passed = exceptions.length === 0;
  console.log(JSON.stringify(results, null, 2));
  if (!results.passed) process.exitCode = 1;
} catch (error) {
  try { console.error('DOM diagnostics:', JSON.stringify(await evaluate("({ toast: document.querySelector('.toast')?.textContent, view: document.querySelector('.editor-shell')?.className, cells: [...document.querySelectorAll('.sheet-grid td')].filter((cell) => Number(cell.dataset.row) < 5 && Number(cell.dataset.col) < 6).map((cell) => cell.textContent) })"))); } catch {}
  console.error('Runtime errors:', JSON.stringify(exceptions));
  throw error;
} finally {
  socket.close();
  await closeBrowser();
}
