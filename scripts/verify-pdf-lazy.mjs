import fs from 'node:fs/promises';
import path from 'node:path';
import { PDFDocument } from 'pdf-lib';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
await fs.mkdir(artifacts, { recursive: true });
const fixturePath = path.join(artifacts, 'long-120-pages.pdf');
const pdf = await PDFDocument.create();
for (let index = 1; index <= 120; index += 1) {
  const page = pdf.addPage([300, 200]);
  page.drawText(`Long PDF page ${index}`, { x: 24, y: 120, size: 18 });
}
await fs.writeFile(fixturePath, await pdf.save());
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
const results = { label: process.argv[2] || 'pdf-lazy', url: target.url, fixturePath, checks: {}, exceptions };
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
  throw new Error(`Timeout waiting for ${expression}`);
};

try {
  await waitFor("document.querySelector('.home-page')");
  const base64 = (await fs.readFile(fixturePath)).toString('base64');
  await evaluate(`(() => { const binary = atob(${JSON.stringify(base64)}); const bytes = new Uint8Array(binary.length); for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i); const transfer = new DataTransfer(); transfer.items.add(new File([bytes], 'long-120-pages.pdf', { type: 'application/pdf' })); document.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer })); })()`);
  await waitFor("document.querySelector('[data-page-total]')?.textContent === '120'");
  await waitFor("document.querySelector('[data-pdf-page=\"1\"] canvas')?.width > 0");
  const initialCount = await evaluate("document.querySelectorAll('[data-pdf-page]').length");
  check(initialCount <= 12, '120 页 PDF 不得一次渲染全部页面', initialCount);

  await evaluate("(() => { const input = document.querySelector('[data-page-input]'); input.value = '120'; input.dispatchEvent(new Event('change', { bubbles: true })); })()");
  await waitFor("document.querySelector('[data-pdf-page=\"120\"] canvas')?.width > 0");
  check(!(await evaluate("!!document.querySelector('[data-pdf-page=\"1\"]')")), '跳转到末页后应回收首页画布');
  const afterJumpCount = await evaluate("document.querySelectorAll('[data-pdf-page]').length");
  check(afterJumpCount <= 12, '末页渲染窗口应有界', afterJumpCount);

  const beforeWidth = await evaluate("document.querySelector('[data-pdf-page=\"120\"] canvas').width");
  await evaluate("document.querySelector('[data-zoom-in]').click()");
  await waitFor(`document.querySelector('[data-pdf-page=\"120\"] canvas')?.width > ${beforeWidth}`);
  const beforeHeight = await evaluate("document.querySelector('[data-pdf-page=\"120\"] canvas').height");
  await evaluate("document.querySelector('[data-rotate]').click()");
  await waitFor(`document.querySelector('[data-pdf-page=\"120\"] canvas')?.height > ${beforeHeight}`);
  check(await evaluate("document.querySelector('[data-page-input]').value") === '120', '缩放旋转后应保持当前页码');

  results.checks = { count: checks, pages: 120, initialRendered: initialCount, afterJumpRendered: afterJumpCount, zoom: true, rotation: true, currentPage: 120 };
  results.exceptions = exceptions;
  results.passed = exceptions.length === 0;
  console.log(JSON.stringify(results, null, 2));
  if (!results.passed) process.exitCode = 1;
} catch (error) {
  try { console.error('DOM diagnostics:', JSON.stringify(await evaluate("({ pages: document.querySelector('[data-page-total]')?.textContent, current: document.querySelector('[data-page-input]')?.value, zoom: document.querySelector('[data-zoom-select]')?.value, rendered: document.querySelectorAll('[data-pdf-page]').length, visible: [...document.querySelectorAll('[data-pdf-page]')].map((node) => ({ page: node.dataset.pdfPage, width: node.querySelector('canvas')?.width, height: node.querySelector('canvas')?.height })), scrollTop: document.querySelector('[data-pdf-stage]')?.scrollTop, stage: document.querySelector('[data-pdf-stage]')?.textContent?.slice(0,200) })"))); } catch {}
  console.error('Runtime errors:', JSON.stringify(exceptions));
  throw error;
} finally {
  socket.close();
  await closeBrowser();
}
