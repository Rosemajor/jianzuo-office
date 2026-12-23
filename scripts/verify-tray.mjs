import fs from 'node:fs/promises';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { loopbackJson } from './lib/loopback-json.mjs';
import { randomPort } from './lib/free-port.mjs';
import './lib/quiet-socket-error.mjs';

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const label = process.argv.slice(2).find((arg) => !arg.startsWith('--')) || 'tray';
const profile = await fs.mkdtemp(path.join(artifacts, `${label}-profile-`));
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const checks = {};
const diagnostics = {};
const exceptions = [];
const appTarget = process.env.JIANZUO_APP_PATH || path.join(root, 'node_modules', 'electron', 'dist', 'electron.exe');
const sourcePrefix = process.env.JIANZUO_APP_PATH ? [] : ['.'];
const record = (name, value) => {
  checks[name] = Boolean(value);
  process.stdout.write(`${value ? 'PASS' : 'FAIL'} ${name}\n`);
};
const codes = (value) => `String.fromCharCode(${Array.from(String(value)).map((character) => character.codePointAt(0)).join(',')})`;

function waitExit(child, timeout = 15000) {
  if (child.exitCode !== null) return Promise.resolve({ code: child.exitCode, signal: child.signalCode });
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve({ code: null, signal: 'timeout' }), timeout);
    child.once('exit', (code, signal) => { clearTimeout(timer); resolve({ code, signal }); });
  });
}

async function startSession() {
  const state = { child: null, logs: [], socket: null, pending: new Map(), sequence: 0, exited: null };
  const requestedPort = randomPort();
  state.child = spawn(appTarget, [...sourcePrefix, `--remote-debugging-port=${requestedPort}`, `--user-data-dir=${profile}`], {
    cwd: root,
    env: { ...process.env, JIANZUO_TEST: '1', JIANZUO_TEST_HIDDEN: '1' },
    stdio: ['ignore', 'pipe', 'pipe']
  });
  state.child.stdout.on('data', (chunk) => state.logs.push(chunk.toString()));
  state.child.stderr.on('data', (chunk) => state.logs.push(chunk.toString()));
  state.child.on('exit', (code, signal) => { state.exited = { code, signal }; });

  const actualPort = () => {
    const match = state.logs.join('').match(/DevTools listening on ws:\/\/127\.0\.0\.1:(\d+)\//);
    return match ? Number(match[1]) : requestedPort;
  };
  let send;
  const evaluate = async (expression) => {
    const response = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description || response.exceptionDetails.text);
    return response.result.value;
  };
  // 先等日志报告 DevTools 已监听，再发第一个回环 HTTP；过早探测会污染回环路径。
  const listenStarted = Date.now();
  while (Date.now() - listenStarted < 30000 && !/DevTools listening on ws:\/\//.test(state.logs.join(''))) {
    if (state.exited) throw new Error(`应用启动前退出：${JSON.stringify(state.exited)}\n${state.logs.join('').slice(-2000)}`);
    await sleep(120);
  }
  if (!/DevTools listening on ws:\/\//.test(state.logs.join(''))) throw new Error(`未等到 DevTools 监听日志：${state.logs.join('').slice(-1500)}`);
  const started = Date.now();
  while (Date.now() - started < 30000 && !state.socket) {
    if (state.exited) throw new Error(`应用启动前退出：${JSON.stringify(state.exited)}\n${state.logs.join('').slice(-2000)}`);
    let targets;
    try {
      targets = await loopbackJson(`http://127.0.0.1:${actualPort()}/json/list`, { tries: 2, timeoutMs: 3000 });
    } catch {
      await sleep(300);
      continue;
    }
    const target = Array.isArray(targets) ? targets.find((item) => item.type === 'page') : null;
    if (!target) {
      await sleep(300);
      continue;
    }
    try {
      const socket = new WebSocket(target.webSocketDebuggerUrl);
      await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = () => reject(new Error('CDP 套接字未就绪')); });
      socket.onerror = () => {};
      socket.onmessage = (event) => {
        const message = JSON.parse(event.data);
        if (message.id && state.pending.has(message.id)) {
          const { resolve, reject } = state.pending.get(message.id);
          state.pending.delete(message.id);
          if (message.error) reject(new Error(message.error.message));
          else resolve(message.result);
        }
        if (message.method === 'Runtime.exceptionThrown') exceptions.push(message.params.exceptionDetails.exception?.description || message.params.exceptionDetails.text);
        if (message.method === 'Runtime.consoleAPICalled' && message.params.type === 'error') exceptions.push(message.params.args.map((arg) => arg.value || arg.description).join(' '));
      };
      state.socket = socket;
      send = (method, params = {}) => new Promise((resolve, reject) => {
        const id = ++state.sequence;
        state.pending.set(id, { resolve, reject });
        socket.send(JSON.stringify({ id, method, params }));
      });
      await send('Runtime.enable');
    } catch {
      state.socket = null;
      await sleep(300);
    }
  }
  if (!state.socket) throw new Error(`Electron DevTools endpoint unavailable：${state.logs.join('').slice(-1500)}`);
  const readyStarted = Date.now();
  while (Date.now() - readyStarted < 40000) {
    if (state.exited) throw new Error(`应用就绪前退出：${JSON.stringify(state.exited)}`);
    if (await evaluate("typeof window.jianzuoApp === 'object' && typeof window.jianzuoApp.newDocument === 'function' && typeof window.jianzuo.testTrayState === 'function'").catch(() => false)) break;
    await sleep(250);
  }
  if (!await evaluate("typeof window.jianzuoApp === 'object' && typeof window.jianzuo.testTrayState === 'function'").catch(() => false)) {
    state.socket?.close();
    throw new Error(`应用模块未就绪：${state.logs.join('').slice(-1500)}`);
  }

  const waitFor = async (expression, timeout = 30000) => {
    const start = Date.now();
    while (Date.now() - start < timeout) {
      if (await evaluate(`Boolean(${expression})`).catch(() => false)) return;
      await sleep(150);
    }
    throw new Error(`等待超时：${expression}`);
  };
  const trayState = () => evaluate('window.jianzuo.testTrayState()');
  const waitTray = async (predicate, timeout = 10000) => {
    const start = Date.now();
    let current;
    while (Date.now() - start < timeout) {
      current = await trayState().catch(() => null);
      if (current && predicate(current)) return current;
      await sleep(150);
    }
    return current;
  };
  const closeSocket = () => { try { state.socket?.close(); } catch {} };
  return { state, evaluate, waitFor, trayState, waitTray, closeSocket };
}

let active = null;
async function abort(error) {
  process.stdout.write(`ABORT ${error?.stack || error}\n`);
  try { await active?.closeSocket?.(); } catch {}
  if (active?.state?.child && active.state.child.exitCode === null) active.state.child.kill();
  await fs.rm(profile, { recursive: true, force: true }).catch(() => {});
  process.exitCode = 1;
  process.exit(1);
}
process.on('uncaughtException', (error) => { abort(error); });
process.on('unhandledRejection', (error) => { abort(error); });

try {
  // ---------- 阶段 A：干净启动 → 托盘恢复 → 关闭隐藏 → 第二实例唤起 → 托盘直接退出 ----------
  active = await startSession();
  const app1 = active;
  const initial = await app1.trayState();
  diagnostics.initialTray = initial;
  record('托盘-创建图标并带后台运行提示', initial.exists && /后台运行/.test(initial.tooltip)
    && initial.menu.length === 3 && initial.menu[0] === '打开简作 Office' && initial.menu[2] === '退出简作 Office'
    && initial.windows === 1 && initial.destroyed === false && initial.visible === false);

  await app1.evaluate('window.jianzuo.testParkWindow()');
  await app1.evaluate('window.jianzuo.testTrayClick()');
  const restored = await app1.waitTray((state) => state.visible === true);
  record('托盘-点击图标恢复并显示窗口', restored.visible === true && restored.exists && restored.windows === 1 && restored.destroyed === false);

  await app1.evaluate(`document.querySelector('[data-window="close"]').click()`);
  const hidden = await app1.waitTray((state) => state.visible === false);
  record('关闭按钮-隐藏到托盘且进程保持运行', hidden.visible === false && hidden.exists === true
    && hidden.windows === 1 && hidden.destroyed === false && app1.state.exited === null);

  await app1.evaluate('window.jianzuo.testParkWindow()');
  const second = spawn(appTarget, [...sourcePrefix, `--user-data-dir=${profile}`], {
    cwd: root,
    env: { ...process.env, JIANZUO_TEST: '1', JIANZUO_TEST_HIDDEN: '1' },
    stdio: ['ignore', 'pipe', 'pipe']
  });
  second.stdout.on('data', () => {});
  second.stderr.on('data', () => {});
  const secondExit = await waitExit(second, 20000);
  if (secondExit.code === null) second.kill();
  const activated = await app1.waitTray((state) => state.visible === true, 12000);
  record('第二实例-唤起已有窗口而不重复启动', secondExit.code === 0 && activated.visible === true
    && activated.windows === 1 && app1.state.exited === null);
  diagnostics.secondExit = secondExit;

  await app1.evaluate(`document.querySelector('[data-window="close"]').click()`);
  await app1.waitTray((state) => state.visible === false);
  await app1.evaluate('window.jianzuo.testTrayQuit()');
  const cleanExit = await waitExit(app1.state.child, 30000);
  app1.closeSocket();
  record('托盘退出-无未保存文档时直接退出', cleanExit.code === 0 && app1.state.exited !== null);
  diagnostics.cleanExit = cleanExit;

  // ---------- 阶段 B：脏文档 → 隐藏自动存草稿 → 托盘退出弹确认 → 取消 → 保留草稿退出 ----------
  active = await startSession();
  const app2 = active;
  await app2.evaluate(`window.jianzuoApp.newDocument('markdown')`);
  await app2.waitFor(`document.querySelector('[data-md-source]')`);
  await app2.evaluate(`(() => {
    const node = document.querySelector('[data-md-source]');
    node.value = ${codes('后台常驻未保存草稿')};
    node.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  const dirty = await app2.evaluate(`Boolean(document.querySelector('.document-tab.is-active i'))`);
  let drafts = null;
  const draftStarted = Date.now();
  while (Date.now() - draftStarted < 8000) {
    drafts = await app2.evaluate(`window.jianzuoApp.test.drafts.readDrafts()`);
    if (JSON.stringify(drafts).includes('后台常驻未保存草稿')) break;
    await sleep(300);
  }
  const hiddenState = await app2.trayState();
  diagnostics.draftCheck = { dirty, visible: hiddenState.visible, drafts: JSON.stringify(drafts).slice(0, 1500) };
  record('后台常驻-隐藏窗口仍能编辑且草稿自动落盘', dirty && JSON.stringify(drafts).includes('后台常驻未保存草稿')
    && hiddenState.visible === false);

  await app2.evaluate('window.jianzuo.testTrayQuit()');
  await app2.waitFor(`document.querySelector('.document-confirm')`, 12000);
  const prompted = await app2.trayState();
  const choices = await app2.evaluate(`[...document.querySelectorAll('.document-confirm [data-choice]')].map((item) => item.dataset.choice)`);
  record('托盘退出-有未保存文档时先显示窗口并弹确认', prompted.visible === true && prompted.exists && prompted.windows === 1
    && JSON.stringify(choices) === JSON.stringify(['save', 'keep', 'cancel']));

  await app2.evaluate(`document.querySelector('.document-confirm [data-choice="cancel"]').click()`);
  await app2.waitFor(`!document.querySelector('.document-confirm')`);
  await sleep(500);
  const afterCancel = await app2.trayState();
  record('托盘退出-取消后应用继续运行且进程不退出', afterCancel.exists === true && afterCancel.windows === 1
    && afterCancel.destroyed === false && app2.state.exited === null);

  await app2.evaluate(`document.querySelector('[data-window="close"]').click()`);
  await app2.waitTray((state) => state.visible === false);
  await app2.evaluate('window.jianzuo.testTrayQuit()');
  await app2.waitFor(`document.querySelector('.document-confirm')`, 12000);
  await app2.evaluate(`document.querySelector('.document-confirm [data-choice="keep"]').click()`);
  const keepExit = await waitExit(app2.state.child, 30000);
  app2.closeSocket();
  record('托盘退出-保留草稿并退出后进程正常结束', keepExit.code === 0);
  diagnostics.keepExit = keepExit;

  record('无界面异常', exceptions.length === 0);
} catch (error) {
  diagnostics.abort = error.stack || String(error);
  process.stdout.write(`ABORT ${error.stack || error}\n`);
  process.exitCode = 1;
} finally {
  try { await active?.closeSocket?.(); } catch {}
  if (active?.state?.child && active.state.child.exitCode === null) active.state.child.kill();
  await fs.rm(profile, { recursive: true, force: true }).catch(() => {});
}

const failed = Object.entries(checks).filter(([, value]) => !value).map(([name]) => name);
await fs.mkdir(artifacts, { recursive: true });
await fs.writeFile(path.join(artifacts, `${label}-results.json`), JSON.stringify({ checks, diagnostics, exceptions }, null, 2), 'utf8');
process.stdout.write(`${JSON.stringify({ passed: failed.length === 0 && Object.keys(checks).length >= 7, total: Object.keys(checks).length, failed })}\n`);
process.exit(failed.length === 0 && Object.keys(checks).length >= 7 ? 0 : 1);
