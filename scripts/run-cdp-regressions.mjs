import fs from 'node:fs/promises';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { loopbackJson } from './lib/loopback-json.mjs';
import { randomPort } from './lib/free-port.mjs';
import './lib/quiet-socket-error.mjs';

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const prefix = process.argv[2] || 'v12';
let port = Number(process.env.JIANZUO_CDP_PORT || 9222);
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const allTests = [
  ['electron', 'scripts/verify-electron.mjs', `${prefix}-electron`],
  ['history', 'scripts/verify-history.mjs', `${prefix}-history`],
  ['formulas', 'scripts/verify-formulas.mjs', `${prefix}-formulas`],
  ['pdf-lazy', 'scripts/verify-pdf-lazy.mjs', `${prefix}-pdf-lazy`],
  ['pptx', 'scripts/verify-pptx-compat.mjs', `${prefix}-pptx`],
  ['docx', 'scripts/verify-docx-compat.mjs', `${prefix}-docx`],
  ['security', 'scripts/verify-security.mjs', `${prefix}-security`],
  ['markdown', 'scripts/verify-markdown.mjs', `${prefix}-markdown`],
  ['xls', 'scripts/verify-xls.mjs', `${prefix}-xls`],
  ['filter', 'scripts/verify-filter.mjs'],
  ['sheet-features', 'scripts/verify-sheet-features.mjs'],
  ['sheet-ribbon', 'scripts/verify-sheet-ribbon.mjs', `${prefix}-sheet-ribbon`],
  ['v17-features', 'scripts/verify-v17-features.mjs', `${prefix}-v17-features`],
  ['benchmark', 'scripts/benchmark-sheet.mjs', `${prefix}-sheet-benchmark`],
  ['mcp', 'scripts/test-mcp.mjs']
];
const selected = process.argv[3]?.split(',').filter(Boolean);
const tests = selected ? allTests.filter(([name]) => selected.includes(name)) : allTests;
let electronLog = '';
const results = [];
const appTarget = process.env.JIANZUO_APP_PATH;
// 端口只允许连接探测，绝不 bind；本机的 9222 可能被别的程序以可复用方式占着，
// 那种端口应用能监听却不应答 HTTP，会让整批用例假红。
const preferredPort = Number(process.env.JIANZUO_CDP_PORT || 0);
// 端口不做任何探测：探测过的端口在这台机器上会留下“能连上但重置/不回包”的后遗症。
// 直接随机取高位端口，应用若占用冲突会自己换端口，日志里的真实端口才是裁判。
port = preferredPort || randomPort();
process.stdout.write(`CDP 端口 ${port}\n`);

let activePort = port;

function detectPort(logText) {
  const match = logText.match(/DevTools listening on ws:\/\/127\.0\.0\.1:(\d+)\//);
  return match ? Number(match[1]) : port;
}

function browserWebSocketUrl(logText) {
  const match = logText.match(/DevTools listening on (ws:\/\/[^\s]+)/);
  return match ? match[1] : '';
}

// HTTP 的 /json/list 由浏览器主线程应答，忙碌时会长时间不回包；改用浏览器 WebSocket 通道确认页面存在。
function pageViaBrowserSocket(url) {
  return new Promise((resolve) => {
    let settled = false;
    let socket;
    const finish = (value) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      try { socket?.close(); } catch {}
      resolve(value);
    };
    const timer = setTimeout(() => finish(null), 6000);
    try {
      socket = new WebSocket(url);
    } catch {
      finish(null);
      return;
    }
    socket.onopen = () => socket.send(JSON.stringify({ id: 1, method: 'Target.getTargets' }));
    socket.onmessage = (event) => {
      const message = JSON.parse(event.data);
      if (message.id !== 1) return;
      finish((message.result?.targetInfos || []).find((item) => item.type === 'page') || null);
    };
    socket.onerror = () => finish(null);
  });
}

async function waitForPage() {
  const started = Date.now();
  let lastError = '尚未发起探测';
  let versionProbe = '未执行';
  while (Date.now() - started < 60000) {
    activePort = detectPort(electronLog);
    // 必须先等子进程打印 DevTools listening：在端口开始监听前反复发 HTTP 请求，
    // 会让这个回环端口进入"能连接但永不回包"的状态，之后怎么重试都超时。
    if (!/DevTools listening/.test(electronLog)) {
      await sleep(150);
      continue;
    }
    try {
      const targets = await loopbackJson(`http://127.0.0.1:${activePort}/json/list`, { tries: 1, timeoutMs: 3000 });
      if (Array.isArray(targets) && targets.some((item) => item.type === 'page')) return;
      lastError = `目标列表不含页面：${JSON.stringify(targets).slice(0, 200)}`;
    } catch (error) {
      lastError = `${error.message} / ${error.cause?.code || error.cause?.message || ''}`;
    }
    const browserUrl = browserWebSocketUrl(electronLog);
    if (browserUrl) {
      const target = await pageViaBrowserSocket(browserUrl);
      if (target) return;
      versionProbe = '浏览器套接字暂无页面';
    }
    await sleep(200);
  }
  throw new Error(`Electron 页面启动超时：${JSON.stringify({ activePort, lastError, versionProbe, log: electronLog.slice(-600) })}`);
}

async function closeBrowser() {
  try {
    const info = await loopbackJson(`http://127.0.0.1:${activePort}/json/version`);
    const socket = new WebSocket(info.webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
    socket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
    await sleep(300);
    socket.close();
  } catch {}
}

async function runNode(args, logPath) {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, args, { cwd: root, env: { ...process.env, JIANZUO_TEST_HIDDEN: '1', JIANZUO_CDP_PORT: String(activePort) }, windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'], shell: false });
    let output = '';
    child.stdout.on('data', (chunk) => { output += chunk.toString(); });
    child.stderr.on('data', (chunk) => { output += chunk.toString(); });
    const timer = setTimeout(() => child.kill(), 240000);
    child.on('exit', async (code, signal) => {
      clearTimeout(timer);
      await fs.writeFile(logPath, output);
      resolve({ code, signal });
    });
  });
}

async function readMcpConnection() {
  const started = Date.now();
  let lastError = 'MCP 地址尚未就绪';
  while (Date.now() - started < 30000) {
    let socket;
    try {
      const targets = await loopbackJson(`http://127.0.0.1:${activePort}/json/list`, { tries: 2, timeoutMs: 4000 });
      const target = targets.find((item) => item.type === 'page');
      if (!target) throw new Error('页面目标尚未创建');
      socket = new WebSocket(target.webSocketDebuggerUrl);
      await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
      const response = await new Promise((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('读取 MCP 状态超时')), 3000);
        socket.onmessage = (event) => {
          const message = JSON.parse(event.data);
          if (message.id !== 1) return;
          clearTimeout(timer);
          if (message.error) reject(new Error(message.error.message));
          else resolve(message.result);
        };
        socket.onerror = reject;
        socket.send(JSON.stringify({ id: 1, method: 'Runtime.evaluate', params: { expression: 'window.jianzuo?.getMcpStatus?.()', awaitPromise: true, returnByValue: true } }));
      });
      if (response.result?.value?.url && response.result.value.token) return response.result.value;
      lastError = JSON.stringify(response.exceptionDetails || response.result?.value || response);
    } catch (error) {
      lastError = error.message;
    } finally {
      socket?.close();
    }
    await sleep(200);
  }
  throw new Error(`MCP 地址尚未就绪：${lastError}`);
}

for (const [name, script, label] of tests) {
  const started = Date.now();
  const profile = path.join(artifacts, `${prefix}-${name}-profile`);
  await fs.rm(profile, { recursive: true, force: true }).catch(() => {});
  const logPath = path.join(artifacts, `${prefix}-${name}.log`);
  electronLog = '';
  activePort = port;
  const env = { ...process.env, JIANZUO_TEST: '1', JIANZUO_TEST_HIDDEN: '1' };
  delete env.ELECTRON_RUN_AS_NODE;
  const electron = spawn(appTarget || path.join(root, 'node_modules/electron/dist/electron.exe'), [...(appTarget ? [] : ['.']), `--remote-debugging-port=${port}`, `--user-data-dir=${profile}`], {
    cwd: root, env, windowsHide: true,
    stdio: ['ignore', 'pipe', 'pipe'], shell: false
  });
  electron.stdout.on('data', (chunk) => { electronLog += chunk.toString(); });
  electron.stderr.on('data', (chunk) => { electronLog += chunk.toString(); });
  let outcome;
  try {
    await waitForPage();
    const mcp = name === 'mcp' ? await readMcpConnection() : null;
    const args = name === 'mcp' ? [script, mcp.url, mcp.token] : label ? [script, label] : [script];
    outcome = await runNode(args, logPath);
  } catch (error) {
    outcome = { code: 1, error: error.message };
    await fs.writeFile(logPath, `${electronLog}\n${error.stack || error.message}`);
  } finally {
    await closeBrowser();
    if (electron.exitCode === null) {
      electron.kill();
      await Promise.race([new Promise((resolve) => electron.once('exit', resolve)), sleep(3000)]);
    }
    await sleep(1200);
    await fs.rm(profile, { recursive: true, force: true }).catch(() => {});
  }
  const result = { name, script, label: label || name, exitCode: outcome.code, signal: outcome.signal, error: outcome.error, durationMs: Date.now() - started, log: path.relative(root, logPath) };
  results.push(result);
  console.log(JSON.stringify(result));
}

const summary = { prefix, results, passed: results.every((item) => item.exitCode === 0 && !item.error) };
await fs.writeFile(path.join(artifacts, `${prefix}-regression-summary.json`), JSON.stringify(summary, null, 2));
console.log(JSON.stringify(summary, null, 2));
if (!summary.passed) process.exitCode = 1;
