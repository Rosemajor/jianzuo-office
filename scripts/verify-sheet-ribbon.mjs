import fs from 'node:fs/promises';
import path from 'node:path';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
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
const send = (method, params = {}) => new Promise((resolve, reject) => { const id = ++sequence; pending.set(id, { resolve, reject }); socket.send(JSON.stringify({ id, method, params })); });
const capturePage = async (timeout = 8000) => Promise.race([
  send('Page.captureScreenshot', { format: 'png' }),
  new Promise((_, reject) => setTimeout(() => reject(new Error('screenshot timeout')), timeout)).catch(() => null)
]);
await send('Runtime.enable');
const evaluate = async (expression) => {
  const response = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
  if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description || response.exceptionDetails.text);
  return response.result.value;
};
const waitFor = async (expression, timeout = 20000) => {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    if (await evaluate(`Boolean(${expression})`)) return;
    await sleep(100);
  }
  throw new Error(`Timeout waiting for ${expression}`);
};
const checks = {};
const screenshots = [];
const label = process.argv[2] || 'sheet-ribbon';
try {
  await waitFor("document.querySelector('.home-page')");
  await evaluate("document.querySelector('.nav-item[data-nav=\"sheet\"]').click()");
  await waitFor("document.querySelector('.sheet-grid')");
  const shell = await evaluate(`(() => {
    const ribbon = document.querySelector('.sheet-panel-home');
    return {
      tabs: Array.from(document.querySelectorAll('[data-sheet-panel]')).map((item) => item.textContent),
      groups: Array.from(ribbon.querySelectorAll('.ribbon-group-label')).map((item) => item.textContent),
      visiblePanels: Array.from(document.querySelectorAll('.sheet-ribbon')).filter((item) => getComputedStyle(item).display !== 'none').length,
      clientWidth: ribbon.clientWidth,
      scrollWidth: ribbon.scrollWidth,
      height: ribbon.getBoundingClientRect().height,
      hasFont: !!ribbon.querySelector('[data-font-family]'),
      hasFilter: !!ribbon.querySelector('[data-sheet-action="filter"]'),
      hasMerge: !!ribbon.querySelector('[data-sheet-action="merge"]')
    };
  })()`);
  checks.tabs = JSON.stringify(shell.tabs) === JSON.stringify(['开始', '插入', '页面', '公式', '数据', '审阅', '视图', '工具', '高级功能']);
  checks.groups = JSON.stringify(shell.groups) === JSON.stringify(['撤销', '剪贴板', '字体', '对齐', '数字', '样式', '单元格', '编辑']);
  checks.singleVisiblePanel = shell.visiblePanels === 1;
  checks.coreControls = shell.hasFont && shell.hasFilter && shell.hasMerge;
  checks.compactRibbon = shell.height >= 80 && shell.height <= 100;
  const homeScreenshot = await capturePage();
  if (homeScreenshot) {
  const homePath = path.join(artifacts, `${label}-home.png`);
  await fs.writeFile(homePath, Buffer.from(homeScreenshot.data, 'base64'));
  screenshots.push(homePath);
  }

  for (const panel of ['insert', 'page', 'formula', 'data', 'review', 'view', 'tools', 'advanced']) {
    await evaluate(`document.querySelector('[data-sheet-panel="${panel}"]').click()`);
    const state = await evaluate(`(() => ({
      active: document.querySelector('[data-sheet-panel].is-active')?.dataset.sheetPanel,
      visible: Array.from(document.querySelectorAll('.sheet-ribbon')).filter((item) => getComputedStyle(item).display !== 'none').map((item) => item.className),
      labels: document.querySelectorAll('.sheet-panel-${panel} .ribbon-group-label').length
    }))()`);
    if (state.active !== panel || state.visible.length !== 1 || !state.visible[0].includes(`sheet-panel-${panel}`) || state.labels < 1) throw new Error(`Panel ${panel} failed: ${JSON.stringify(state)}`);
    const shot = await capturePage();
    if (shot) {
    const panelPath = path.join(artifacts, `${label}-${panel}.png`);
    await fs.writeFile(panelPath, Buffer.from(shot.data, 'base64'));
    screenshots.push(panelPath);
    }
  }
  checks.panelSwitching = true;
  await evaluate("document.querySelector('[data-sheet-panel=\"advanced\"]').click()");
  checks.advancedControls = await evaluate("['ai-chat','ai-formula','ai-organize','ai-conditional'].every((action) => !!document.querySelector(`.sheet-panel-advanced [data-sheet-action=\"${action}\"]`))");

  await evaluate("document.querySelector('[data-sheet-panel=\"formula\"]').click(); document.querySelector('.sheet-panel-formula [data-sheet-action=\"sum\"]').click()");
  await waitFor("document.querySelector('[data-sheet-panel=\"formula\"]').classList.contains('is-active')");
  checks.activePanelPersists = await evaluate("getComputedStyle(document.querySelector('.sheet-panel-formula')).display !== 'none'");

  await evaluate("document.querySelector('[data-sheet-panel=\"home\"]').click()");
  await evaluate("(() => { const cell = document.querySelector('td[data-row=\"0\"][data-col=\"1\"]'); cell.textContent = '12.5'; cell.dispatchEvent(new Event('input', { bubbles: true })); cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()");
  await evaluate("document.querySelector('[data-format-preset=\"percent\"]').click()");
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"1\"]')?.textContent.includes('%')");
  checks.numberPreset = true;

  const rowsBefore = await evaluate("document.querySelectorAll('.sheet-grid tbody tr').length");
  await evaluate("document.querySelector('[data-row-action=\"add\"]').click()");
  await waitFor(`document.querySelectorAll('.sheet-grid tbody tr').length === ${rowsBefore + 1}`);
  checks.rowAction = await evaluate(`document.querySelectorAll('.sheet-grid tbody tr').length === ${rowsBefore + 1}`);
  checks.exceptions = exceptions.length === 0;
} finally {
  socket.close();
  const info = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/version`);
  const browserSocket = new WebSocket(info.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
  browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
  await sleep(400);
  browserSocket.close();
}
const passed = Object.values(checks).every(Boolean);
const output = { label, checks, screenshots, exceptions, passed };
await fs.writeFile(path.join(artifacts, `${output.label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!passed) process.exitCode = 1;
