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
const label = process.argv[2] || 'v15-performance';
const profile = path.join(artifacts, `${label}-profile`);
const port = 9223;
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const appTarget = process.env.JIANZUO_APP_PATH;
const results = [];
const exceptions = [];
let socket;
let send;
let client;
let child;
let sequence = 0;
const pending = new Map();

await fs.mkdir(artifacts, { recursive: true });
await fs.rm(profile, { recursive: true, force: true });
child = spawn(appTarget || process.execPath, appTarget ? [`--remote-debugging-port=${port}`, `--user-data-dir=${profile}`] : ['node_modules/electron/cli.js', '.', `--remote-debugging-port=${port}`, `--user-data-dir=${profile}`], { cwd: root, env: { ...process.env, JIANZUO_TEST: '1' }, stdio: ['ignore', 'pipe', 'pipe'], shell: false });
child.stdout.on('data', () => {});
child.stderr.on('data', () => {});

async function connectCdp() {
  const started = Date.now();
  let target;
  while (Date.now() - started < 30000) {
    try {
      const targets = await loopbackJson(`http://127.0.0.1:${port}/json/list`);
      target = targets.find((item) => item.type === 'page');
      if (target) break;
    } catch {}
    await sleep(200);
  }
  if (!target) throw new Error('Electron page startup timeout');
  socket = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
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
  };
  send = (method, params = {}) => new Promise((resolve, reject) => {
    const id = ++sequence;
    pending.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });
  await send('Runtime.enable');
  await send('Performance.enable');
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
    await sleep(100);
  }
  throw new Error(`Timeout: ${expression}`);
};
const metrics = async () => Object.fromEntries((await send('Performance.getMetrics')).metrics.map((item) => [item.name, item.value]));
const percentile = (values, ratio) => {
  if (!values.length) return 0;
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.min(sorted.length - 1, Math.floor(sorted.length * ratio))];
};

try {
  await connectCdp();
  await waitFor("document.querySelector('.home-page')");
  await evaluate(`(() => {
    window.__perfState = { longTasks: [], frames: [], lastFrame: performance.now() };
    new PerformanceObserver((list) => {
      for (const entry of list.getEntries()) window.__perfState.longTasks.push({ start: entry.startTime, duration: entry.duration });
    }).observe({ type: 'longtask' });
    const frame = (now) => {
      window.__perfState.frames.push(now - window.__perfState.lastFrame);
      window.__perfState.lastFrame = now;
      requestAnimationFrame(frame);
    };
    requestAnimationFrame(frame);
  })()`);
  const status = await evaluate('window.jianzuo.getMcpStatus()');
  const transport = new StreamableHTTPClientTransport(new URL(status.url), { requestInit: { headers: { Authorization: `Bearer ${status.token}` } } });
  client = new Client({ name: 'jianzuo-performance-self-test', version: '1.0.0' });
  await client.connect(transport);
  const call = async (name, args = {}) => {
    const result = await client.request({ method: 'tools/call', params: { name, arguments: args } }, CallToolResultSchema);
    if (result.isError) throw new Error(result.content.map((item) => item.text).join(' '));
    return JSON.parse(result.content.find((item) => item.type === 'text').text);
  };
  const scenario = async (name, action, settleMs = 400) => {
    await evaluate('window.__perfState.longTasks = []; window.__perfState.frames = []; window.__perfState.lastFrame = performance.now();');
    const before = await metrics();
    const start = performance.now();
    await action();
    await sleep(settleMs);
    const elapsed = performance.now() - start;
    const after = await metrics();
    const state = await evaluate('({ visibility: document.visibilityState, longTasks: window.__perfState.longTasks, frames: window.__perfState.frames, heap: performance.memory?.usedJSHeapSize || 0 })');
    const durations = state.longTasks.map((item) => item.duration);
    const frames = state.frames.filter((value) => value > 0 && value < 2000);
    const count = (key) => (after[key] || 0) - (before[key] || 0);
    results.push({
      name,
      elapsedMs: Number(elapsed.toFixed(2)),
      visibility: state.visibility,
      longTasks: durations.length,
      longTaskMaxMs: Number(Math.max(0, ...durations).toFixed(2)),
      longTaskP95Ms: Number(percentile(durations, 0.95).toFixed(2)),
      frames: frames.length,
      frameAvgMs: Number((frames.reduce((sum, value) => sum + value, 0) / Math.max(1, frames.length)).toFixed(2)),
      frameP95Ms: Number(percentile(frames, 0.95).toFixed(2)),
      frameMaxMs: Number(Math.max(0, ...frames).toFixed(2)),
      fpsApprox: Number((frames.length / (elapsed / 1000)).toFixed(1)),
      scriptDurationMs: Number((count('ScriptDuration') * 1000).toFixed(2)),
      layoutDurationMs: Number((count('LayoutDuration') * 1000).toFixed(2)),
      recalcStyleDurationMs: Number((count('RecalcStyleDuration') * 1000).toFixed(2)),
      taskDurationMs: Number((count('TaskDuration') * 1000).toFixed(2)),
      layoutCount: count('LayoutCount'),
      recalcStyleCount: count('RecalcStyleCount'),
      jsHeapMB: Number((state.heap / 1048576).toFixed(1))
    });
  };

  await scenario('home-idle', () => sleep(3000), 0);
  await scenario('sheet-create-and-fill', async () => {
    await call('create_document', { type: 'sheet', title: '性能基准表' });
    await waitFor("document.querySelector('.sheet-grid')");
    const rows = Array.from({ length: 200 }, (_, row) => Array.from({ length: 20 }, (_, column) => (row * 20 + column) % 50));
    await call('update_sheet', { rows });
  }, 500);
  await scenario('sheet-conditional-format', async () => {
    await call('update_sheet', { conditionalFormats: [{ range: 'A1:T200', type: 'duplicate', fill: 'F4E8D4' }] });
    await waitFor("document.querySelector('.sheet-grid-wrap')?.dataset.conditionalReady === 'true'", 20000);
  }, 500);
  await scenario('sheet-scroll', async () => {
    await evaluate("(() => { const grid = document.querySelector('.sheet-grid-wrap'); grid.scrollTop = 5000; grid.dispatchEvent(new Event('scroll')); })()");
  }, 700);
  await scenario('markdown-large-document', async () => {
    await call('create_document', { type: 'markdown', title: '性能基准 Markdown' });
    await waitFor("document.querySelector('[data-md-source]')");
    const markdown = Array.from({ length: 2500 }, (_, index) => index % 20 === 0 ? `## 章节 ${index}` : `- 第 ${index} 条内容，用于测量长文档编辑与预览响应。`).join('\n\n');
    await call('update_markdown', { markdown });
  }, 800);
  await evaluate("document.querySelector('.nav-item[data-nav=\"home\"]').click()");
  await waitFor("document.querySelector('.home-page')");
  await scenario('home-after-work', () => sleep(3000), 0);
} catch (error) {
  results.push({ name: 'failure', error: error.stack || error.message });
} finally {
  await Promise.race([client?.close().catch(() => {}), sleep(2000)]);
  try {
    const info = await loopbackJson(`http://127.0.0.1:${port}/json/version`);
    const browserSocket = new WebSocket(info.webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
    browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
    await sleep(400);
    browserSocket.close();
  } catch {}
  if (child.exitCode === null) {
    child.kill();
    await Promise.race([new Promise((resolve) => child.once('exit', resolve)), sleep(3000)]);
  }
  socket?.close();
}
const output = { label, results, exceptions, passed: !results.some((item) => item.error) && exceptions.length === 0 };
await fs.writeFile(path.join(artifacts, `${label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!output.passed) process.exitCode = 1;
