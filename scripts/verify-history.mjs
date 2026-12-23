import fs from 'node:fs/promises';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { CallToolResultSchema } from '@modelcontextprotocol/sdk/types.js';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/resilient-fetch.mjs';
import './lib/quiet-socket-error.mjs';

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const label = process.argv[2] || 'history';
const port = Number(process.env.JIANZUO_CDP_PORT || 9222);
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const checks = {};
const screenshots = [];
const exceptions = [];
const firstPath = path.join(artifacts, 'history-open.md');
const secondPath = path.join(artifacts, 'history-second.md');
const profile = path.join(artifacts, `${label}-profile`);
const appTarget = process.env.JIANZUO_APP_PATH;

await fs.mkdir(artifacts, { recursive: true });
await fs.writeFile(firstPath, '# 历史验证甲\n\n这是只打开、不保存也应进入历史的第一份文档。\n', 'utf8');
await fs.writeFile(secondPath, '# 历史验证乙\n\n这是用于验证重启后直开的第二份文档。\n', 'utf8');

let socket;
let send;
const capturePage = async (timeout = 8000) => Promise.race([
  send('Page.captureScreenshot', { format: 'png' }),
  new Promise((_, reject) => setTimeout(() => reject(new Error('screenshot timeout')), timeout)).catch(() => null)
]);
let client;
let ownedElectron;
let sequence = 0;
const pending = new Map();

async function connectCdp(timeout = 40000) {
  sequence = 0;
  pending.clear();
  socket = null;
  const started = Date.now();
  while (Date.now() - started < timeout) {
    try {
      const targets = await loopbackJson(`http://127.0.0.1:${port}/json/list`, { tries: 1, timeoutMs: 1500 });
      const target = targets.find((item) => item.type === 'page');
      if (!target) {
        await sleep(300);
        continue;
      }
      // 重启后的头几次握手会被应用退出竞态打断，必须连同握手一起重试。
      const attempt = new WebSocket(target.webSocketDebuggerUrl);
      await new Promise((resolve, reject) => {
        attempt.onopen = resolve;
        attempt.onerror = () => reject(new Error('CDP 套接字未就绪'));
      });
      socket = attempt;
      break;
    } catch {
      await sleep(400);
    }
  }
  if (!socket) throw new Error('Electron 页面启动超时');
  socket.onerror = () => {};
  socket.onmessage = (event) => {
    const message = JSON.parse(event.data);
    if (message.id && pending.has(message.id)) {
      const { resolve, reject } = pending.get(message.id);
      pending.delete(message.id);
      if (message.error) reject(new Error(message.error.message));
      else resolve(message.result);
    }
    if (message.method === 'Runtime.exceptionThrown') exceptions.push(message.params.exceptionDetails.exception?.description || message.params.exceptionDetails.text);
    if (message.method === 'Runtime.consoleAPICalled' && message.params.type === 'error') exceptions.push(message.params.args.map((arg) => arg.value || arg.description).join(' '));
  };
  send = (method, params = {}) => new Promise((resolve, reject) => {
    const id = ++sequence;
    pending.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });
  await send('Runtime.enable');
  await send('Page.enable');
}

const evaluate = async (expression) => {
  const response = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
  if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description || response.exceptionDetails.text);
  return response.result.value;
};
const waitFor = async (expression, timeout = 30000) => {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    if (await evaluate(`Boolean(${expression})`)) return;
    await sleep(120);
  }
  throw new Error(`等待超时：${expression}`);
};
const recents = () => evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')");
const pathKey = (value) => String(value || '').replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase();
const findPath = (items, filePath) => items.find((item) => pathKey(item.path) === pathKey(filePath));
const screenshot = async (name) => {
  const response = await capturePage();
  if (!response) return;
  const file = path.join(artifacts, `${label}-${name}.png`);
  await fs.writeFile(file, Buffer.from(response.data, 'base64'));
  screenshots.push(file);
};
const closeBrowser = async () => {
  try {
    const info = await loopbackJson(`http://127.0.0.1:${port}/json/version`);
    const browserSocket = new WebSocket(info.webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
    browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
    await sleep(500);
    browserSocket.close();
  } catch {}
  socket?.close();
};
const spawnApp = () => {
  const args = [`--remote-debugging-port=${port}`, `--user-data-dir=${profile}`];
  const child = spawn(appTarget || path.join(root, 'node_modules/electron/dist/electron.exe'), appTarget ? args : ['.', ...args], { cwd: root, env: { ...process.env, JIANZUO_TEST: '1' }, stdio: ['ignore', 'pipe', 'pipe'], shell: false });
  child.stdout.on('data', () => {});
  child.stderr.on('data', () => {});
  return child;
};
const ensureApp = async () => {
  try {
    const targets = await loopbackJson(`http://127.0.0.1:${port}/json/list`);
    if (targets.some((item) => item.type === 'page')) return;
  } catch {}
  await fs.rm(profile, { recursive: true, force: true });
  ownedElectron = spawnApp();
};
const restartApp = async () => {
  const previous = ownedElectron;
  await closeBrowser();
  if (previous && previous.exitCode === null && previous.signalCode === null) await Promise.race([new Promise((resolve) => previous.once('exit', resolve)), sleep(45000)]);
  // 旧进程收尾时 DevTools 端口可能先失联、进程稍后才退出（本机全新配置目录写盘可达十几秒）。
  // 旧进程未完全退出就拉起新实例会撞上单实例锁，因此对新实例提前退出/连接失败做重试拉起。
  const deadline = Date.now() + 60000;
  let lastError;
  while (Date.now() < deadline) {
    while (Date.now() < deadline) {
      try {
        await loopbackJson(`http://127.0.0.1:${port}/json/version`, { tries: 1, timeoutMs: 500 });
        await sleep(250);
      } catch {
        break;
      }
    }
    const child = spawnApp();
    ownedElectron = child;
    let exitedEarly = false;
    child.once('exit', () => { exitedEarly = true; });
    await sleep(500);
    if (exitedEarly) {
      lastError = new Error('新实例因旧进程尚未退出而立即结束');
      await sleep(800);
      continue;
    }
    try {
      await connectCdp(Math.min(15000, Math.max(2000, deadline - Date.now())));
      return;
    } catch (error) {
      lastError = error;
      try { socket?.close(); } catch {}
      socket = null;
      if (!exitedEarly) { try { child.kill(); } catch {} }
      await sleep(800);
    }
  }
  throw lastError || new Error('重启后无法连接 Electron');
};
const openHistory = async () => {
  await evaluate("document.querySelector('.nav-item[data-nav=\"recent\"]').click()");
  await waitFor("document.querySelector('.recent-page')");
};

async function call(name, args = {}) {
  const result = await client.request({ method: 'tools/call', params: { name, arguments: args } }, CallToolResultSchema);
  if (result.isError) throw new Error(`${name}: ${result.content.map((item) => item.text).join(' ')}`);
  return JSON.parse(result.content.find((item) => item.type === 'text').text);
}

try {
  console.log('历史验收：连接 Electron');
  await ensureApp();
  await connectCdp();
  await waitFor("document.querySelector('.home-page')");
  await evaluate('window.confirm = () => true');
  await openHistory();
  checks.historyPage = await evaluate("document.querySelector('.recent-page h1')?.textContent === '历史记录' && document.querySelector('.nav-item[data-nav=\"recent\"]')?.textContent.includes('历史')");
  await evaluate("document.querySelector('[data-clear-history]').click()");
  await waitFor("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').length === 0 && !document.querySelector('[data-open-doc]')");
  checks.emptyHistory = await evaluate("document.querySelector('.empty-state')?.textContent.includes('这里还没有文档')");

  const status = await evaluate('window.jianzuo.getMcpStatus()');
  if (!status.url || !status.token) throw new Error('MCP 状态尚未就绪');
  const transport = new StreamableHTTPClientTransport(new URL(status.url), { requestInit: { headers: { Authorization: `Bearer ${status.token}` } } });
  client = new Client({ name: 'jianzuo-history-self-test', version: '1.0.0' });
  console.log('历史验收：连接 MCP');
  await client.connect(transport);

  await call('open_document', { path: firstPath });
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('历史验证甲')");
  const firstOpened = await recents();
  const firstEntry = findPath(firstOpened, firstPath);
  checks.openRecorded = Boolean(firstEntry && firstOpened[0]?.id === firstEntry.id && firstEntry.lastOpenedAt > 0 && firstEntry.size);
  checks.openWithoutSave = await evaluate("!document.querySelector('[data-save-status]')?.textContent.includes('已保存')");
  console.log('历史验收：首次打开已入历史');

  await sleep(1100);
  const caseVariant = /^[A-Z]:/.test(firstPath) ? firstPath[0].toLowerCase() + firstPath.slice(1) : firstPath[0].toUpperCase() + firstPath.slice(1);
  await call('open_document', { path: caseVariant });
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('历史验证甲')");
  const secondOpened = await recents();
  const refreshedEntry = findPath(secondOpened, firstPath);
  checks.pathDeduplicated = secondOpened.filter((item) => pathKey(item.path) === pathKey(firstPath)).length === 1;
  checks.timestampRefreshed = refreshedEntry.lastOpenedAt > firstEntry.lastOpenedAt;

  await openHistory();
  checks.pathDisplayed = await evaluate(`document.querySelector('[data-open-doc="${refreshedEntry.id}"] .recent-path')?.textContent.replace(/\\\\/g, '/').toLowerCase().includes(${JSON.stringify(pathKey(firstPath))})`);
  await screenshot('history-list');
  await sleep(1100);
  const beforeClick = refreshedEntry.lastOpenedAt;
  await evaluate(`document.querySelector('[data-open-doc="${refreshedEntry.id}"]').click()`);
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('历史验证甲')");
  const afterClick = findPath(await recents(), firstPath);
  checks.historyClickReopens = afterClick.lastOpenedAt > beforeClick;
  console.log('历史验收：路径去重与点击重开通过');

  await call('open_document', { path: secondPath });
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('历史验证乙')");
  const twoEntries = await recents();
  checks.secondDocumentRecorded = twoEntries.length === 2 && findPath(twoEntries, secondPath)?.id === twoEntries[0]?.id;

  await evaluate(`(() => { const transfer = new DataTransfer(); transfer.items.add(new File(['# 本次会话历史\\n\\n拖放文档可以直接重开。'], 'history-session.md', { type: 'text/markdown' })); document.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer })); })()`);
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('本次会话历史')");
  const sessionEntry = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').find((item) => item.name === 'history-session') || null");
  checks.sessionDropRecorded = sessionEntry === null && await evaluate("window.jianzuoApp.activeDoc?.name === 'history-session'");
  await openHistory();
  const sessionRow = await evaluate("document.querySelector('[data-open-doc]')?.dataset.openDoc || ''");
  await evaluate(`document.querySelector('[data-open-doc="${sessionRow}"]').click()`);
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('拖放文档可以直接重开')");
  checks.sessionDropReopens = true;
  console.log('历史验收：本次会话拖放文档可重开');
  await Promise.race([client.close(), sleep(3000)]);
  client = null;
  console.log('历史验收：重启应用验证持久化授权');
  await restartApp();
  await waitFor("document.querySelector('.home-page')");
  await evaluate('window.confirm = () => true');
  await openHistory();
  const persisted = await recents();
  checks.restartPersistence = persisted.length === 2 && !persisted.some((item) => item.name === 'history-session');
  const persistedSecond = findPath(persisted, secondPath);
  await screenshot('history-after-restart');
  await evaluate(`document.querySelector('[data-open-doc="${persistedSecond.id}"]').click()`);
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('历史验证乙')");
  checks.restartClickReopens = true;
  console.log('历史验收：重启持久化直开通过');

  await openHistory();
  const beforeRemove = await recents();
  const removeId = findPath(beforeRemove, secondPath).id;
  await evaluate(`document.querySelector('[data-remove-doc="${removeId}"]').click()`);
  await waitFor(`!JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').some((item) => item.id === ${JSON.stringify(removeId)})`);
  checks.removeItem = (await recents()).length === 1;
  await evaluate("document.querySelector('[data-clear-history]').click()");
  await waitFor("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').length === 0 && !document.querySelector('[data-open-doc]')");
  checks.clearHistory = true;
  checks.localFilesIntact = (await fs.stat(firstPath)).size > 0 && (await fs.stat(secondPath)).size > 0;
  checks.noRuntimeErrors = exceptions.length === 0;
} catch (error) {
  console.error('历史验收失败', error);
  checks.failure = error.stack || error.message;
} finally {
  console.log('历史验收：清理连接');
  await Promise.race([client?.close().catch(() => {}), sleep(3000)]);
  await closeBrowser();
  if (ownedElectron?.exitCode === null) {
    ownedElectron.kill();
    await Promise.race([new Promise((resolve) => ownedElectron.once('exit', resolve)), sleep(3000)]);
  }
}

const result = { label, checks, screenshots, exceptions, passed: !checks.failure && Object.values(checks).every(Boolean) };
console.log(JSON.stringify(result, null, 2));
if (!result.passed) process.exitCode = 1;
