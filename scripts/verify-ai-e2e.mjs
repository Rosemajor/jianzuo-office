import fs from 'node:fs/promises';
import path from 'node:path';
import http from 'node:http';
import { spawn } from 'node:child_process';
import JSZip from 'jszip';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/quiet-socket-error.mjs';

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const label = process.argv[2] || 'ai-e2e';
const shotPrefix = label.replace(/-(?:packaged-)?ai$/, '');
const profile = await fs.mkdtemp(path.join(artifacts, 'ai-e2e-profile-'));
const debugPort = 9333;
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const checks = {};
const screenshots = [];
const requests = [];
const logs = [];

const server = http.createServer((request, response) => {
  const chunks = [];
  request.on('data', (chunk) => chunks.push(chunk));
  request.on('end', () => {
    try {
      const body = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      const prompt = String(body.messages?.at(-1)?.content || '');
      requests.push({ path: request.url, model: body.model, authorized: request.headers.authorization === 'Bearer e2e-secret', prompt: prompt.slice(0, 160) });
      let content = '{"reply":"OK","actions":[]}';
      if (prompt.includes('连接成功')) content = '连接成功';
      else if (prompt.includes('A1 改为')) content = JSON.stringify({ reply: '已更新单元格并添加表头样式。', actions: [{ command: 'update_sheet', args: { cells: { A1: 'AI 测试', B1: 123 }, styles: { A1: { bold: true, fill: 'E7EEE8' }, B1: { bold: true, fill: 'E7EEE8' } } } }] });
      else if (prompt.includes('新建一张空白表格')) content = JSON.stringify({ reply: '已新建空白表格。', actions: [{ command: 'create_document', args: { type: 'sheet', title: 'AI 新建表' } }] });
      else if (prompt.includes('更新文字文档')) content = JSON.stringify({ reply: '已更新文字内容。', actions: [{ command: 'update_writer', args: { html: '<h1>AI 文档</h1><p>由本地助手生成的内容。</p>' } }] });
      else if (prompt.includes('更新演示文档')) content = JSON.stringify({ reply: '已更新演示内容。', actions: [{ command: 'update_slides', args: { slides: [{ title: 'AI 演示', layout: 'title', subtitle: '本地生成' }, { title: '要点', layout: 'content', bullets: ['第一点', '第二点'] }] } }] });
      else if (prompt.includes('更新 Markdown 文档')) content = JSON.stringify({ reply: '已更新 Markdown 内容。', actions: [{ command: 'update_markdown', args: { markdown: '# AI Markdown\n\n- 本地生成\n- 保留原文格式', title: 'AI Markdown 笔记' } }] });
      else if (prompt.includes('尝试保存')) content = JSON.stringify({ reply: '尝试保存。', actions: [{ command: 'save_active', args: {} }] });
      response.writeHead(200, { 'Content-Type': 'application/json' });
      response.end(JSON.stringify({ choices: [{ message: { content } }] }));
    } catch (error) {
      response.writeHead(400, { 'Content-Type': 'application/json' });
      response.end(JSON.stringify({ error: error.message }));
    }
  });
});
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
const mockUrl = `http://127.0.0.1:${server.address().port}/v1`;

const appTarget = process.env.JIANZUO_APP_PATH;
const electron = appTarget
  ? spawn(appTarget, [`--remote-debugging-port=${debugPort}`, `--user-data-dir=${profile}`], { cwd: root, env: { ...process.env, JIANZUO_TEST: '1' }, stdio: ['ignore', 'pipe', 'pipe'], shell: false })
  : spawn(process.execPath, ['node_modules/electron/cli.js', '.', `--remote-debugging-port=${debugPort}`, `--user-data-dir=${profile}`], { cwd: root, env: { ...process.env, JIANZUO_TEST: '1' }, stdio: ['ignore', 'pipe', 'pipe'], shell: false });
electron.stdout.on('data', (chunk) => logs.push(chunk.toString()));
electron.stderr.on('data', (chunk) => logs.push(chunk.toString()));

let socket;
let send;
const capturePage = async (timeout = 8000) => Promise.race([
  send('Page.captureScreenshot', { format: 'png' }),
  new Promise((_, reject) => setTimeout(() => reject(new Error('screenshot timeout')), timeout)).catch(() => null)
]);
const exceptions = [];
const pending = new Map();
let sequence = 0;
async function connectCdp() {
  const started = Date.now();
  let targets;
  let target;
  let lastTargets = [];
  while (Date.now() - started < 30000) {
    try {
      targets = await loopbackJson(`http://127.0.0.1:${debugPort}/json/list`);
      lastTargets = targets;
      target = targets.find((item) => item.type === 'page');
      if (target) break;
    } catch {}
    await sleep(250);
  }
  if (!target) throw new Error(`Electron 页面启动超时：${JSON.stringify({ targets: lastTargets, logs: logs.join('').slice(-2000) })}`);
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
    if (message.method === 'Runtime.consoleAPICalled' && message.params.type === 'error') exceptions.push(message.params.args.map((arg) => arg.value || arg.description).join(' '));
  };
  send = (method, params = {}) => new Promise((resolve, reject) => {
    const id = ++sequence;
    pending.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });
  await send('Runtime.enable');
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
const setInput = async (selector, value) => evaluate(`(() => { const input = document.querySelector(${JSON.stringify(selector)}); const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set; setter.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', { bubbles: true })); })()`);
const applyPreview = async () => {
  await waitFor("document.querySelector('[data-ai-apply]:not(:disabled)')");
  await evaluate("document.querySelector('[data-ai-apply]').click()");
  await waitFor("!document.querySelector('[data-ai-apply]') && document.querySelector('[data-ai-undo]:not(:disabled)')");
};
const screenshot = async (name) => {
  const shot = await capturePage();
  if (!shot) return;
  const file = path.join(artifacts, `${name}.png`);
  await fs.writeFile(file, Buffer.from(shot.data, 'base64'));
  screenshots.push(file);
};
const closeBrowser = async () => {
  try {
    const info = await loopbackJson(`http://127.0.0.1:${debugPort}/json/version`);
    const browserSocket = new WebSocket(info.webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
    browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
    await sleep(350);
    browserSocket.close();
  } catch {}
};

try {
  await connectCdp();
  await waitFor("document.querySelector('.home-page')");
  await evaluate("document.querySelector('.nav-item[data-nav=\"settings\"]').click()");
  await waitFor("document.querySelector('.ai-settings-card')");
  await setInput('[data-ai-base]', mockUrl);
  await setInput('[data-ai-model]', 'mock-model');
  await setInput('[data-ai-key]', 'e2e-secret');
  await evaluate("document.querySelector('[data-ai-save]').click()");
  await waitFor("document.querySelector('[data-ai-state]')?.textContent === '已配置'");
  const aiStatus = await evaluate('window.jianzuo.getAiStatus()');
  checks.settingsSaved = aiStatus.baseUrl === `${mockUrl}/chat/completions` && aiStatus.model === 'mock-model' && aiStatus.hasKey === true && !JSON.stringify(aiStatus).includes('e2e-secret');
  checks.keyNotInLocalStorage = !(await evaluate("JSON.stringify(localStorage)")).includes('e2e-secret');
  await screenshot(`${shotPrefix}-ai-settings`);
  await evaluate("document.querySelector('[data-ai-test]').click()");
  await waitFor("document.querySelector('[data-ai-state]')?.textContent === '连接成功'");
  checks.connectionTest = requests.some((item) => item.prompt.includes('连接成功') && item.authorized && item.model === 'mock-model');

  await evaluate("document.querySelector('.nav-item[data-nav=\"sheet\"]').click()");
  await waitFor("document.querySelector('.sheet-grid')");
  await evaluate("document.querySelector('.nav-item[data-nav=\"assistant\"]').click()");
  await waitFor("!document.querySelector('.ai-assistant-layer')?.hidden && document.querySelector('[data-ai-input]')");
  checks.assistantOpens = true;
  const originalA1 = await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.textContent");
  const sheetPrompt = "(() => { const input = document.querySelector('[data-ai-input]'); input.value = '请把 A1 改为 AI 测试，B1 改为 123，并添加表头样式。'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-ai-send]').click(); })()";
  await evaluate(sheetPrompt);
  await waitFor("document.querySelector('[data-ai-apply]')");
  checks.previewDoesNotEdit = originalA1 === await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.textContent");
  await applyPreview();
  await waitFor("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.textContent === 'AI 测试'");
  await evaluate("document.querySelector('[data-ai-undo]').click()");
  await waitFor("!document.querySelector('[data-ai-undo]') && document.querySelector('.ai-proposal-status')?.textContent.includes('已撤回')");
  checks.undoRestoresContent = originalA1 === await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.textContent");
  await evaluate(sheetPrompt);
  await applyPreview();
  await waitFor("document.querySelector('.ai-action-results')?.textContent.includes('更新 2 个单元格')");
  checks.documentAction = await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"1\"]')?.textContent === '123' && getComputedStyle(document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')).fontWeight === '700'");
  checks.assistantRemainsOpen = await evaluate("!document.querySelector('.ai-assistant-layer')?.hidden");
  await screenshot(`${shotPrefix}-ai-document-action`);

  await evaluate("document.querySelector('[data-ai-new]').click()");
  checks.sessionCreate = await evaluate("document.querySelectorAll('[data-ai-session]').length === 2");
  await evaluate("(() => { const input = document.querySelector('[data-ai-input]'); input.value = '请只回复 OK'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-ai-send]').click(); })()");
  await waitFor("Array.from(document.querySelectorAll('.ai-message.is-assistant .ai-message-text')).some((item) => item.textContent.includes('OK'))");
  await evaluate("document.querySelectorAll('[data-ai-session]')[1].click()");
  checks.sessionSwitch = await evaluate("Array.from(document.querySelectorAll('.ai-message-text')).some((item) => item.textContent.includes('已更新单元格'))");
  await evaluate("document.querySelector('.ai-assistant-header [data-ai-close]').click()");

  await evaluate("document.querySelector('[data-sheet-panel=\"advanced\"]').click()");
  checks.advancedTab = await evaluate("document.querySelector('[data-sheet-panel=\"advanced\"]').classList.contains('is-active') && !!document.querySelector('.sheet-panel-advanced [data-sheet-action=\"ai-organize\"]')");
  await screenshot(`${shotPrefix}-sheet-advanced`);
  await evaluate("document.querySelector('.sheet-panel-advanced [data-sheet-action=\"ai-formula\"]').click()");
  await waitFor("document.querySelector('[data-ai-input]')?.value.includes('公式')");
  checks.advancedAiEntry = true;
  await evaluate("document.querySelector('.ai-assistant-header [data-ai-close]').click()");

  await evaluate("(() => { const start = document.querySelector('td[data-row=\"0\"][data-col=\"0\"]'); const end = document.querySelector('td[data-row=\"1\"][data-col=\"1\"]'); start.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); end.dispatchEvent(new MouseEvent('mouseover', { bubbles: true })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()");
  await evaluate("document.querySelector('[data-sheet-panel=\"page\"]').click()");
  await evaluate("document.querySelector('.sheet-panel-page [data-sheet-action=\"print-area\"]').click()");
  await evaluate("document.querySelector('.sheet-panel-page [data-sheet-action=\"print-titles-row\"]').click()");
  await evaluate("(() => { const select = document.querySelector('[data-page-margins]'); select.value = 'wide'; select.dispatchEvent(new Event('change', { bubbles: true })); })()");
  await evaluate("document.querySelector('.sheet-panel-page [data-page-toggle=\"printGridlines\"]').click()");
  await evaluate("document.querySelector('.sheet-panel-page [data-page-toggle=\"printHeadings\"]').click()");
  await waitFor("document.querySelector('.sheet-panel-page [data-page-toggle=\"printGridlines\"]')?.classList.contains('is-selected')");
  checks.pageControls = await evaluate("document.querySelector('.sheet-panel-page [data-page-toggle=\"printHeadings\"]').classList.contains('is-selected')");
  await screenshot(`${shotPrefix}-sheet-page`);
  const previousRecent = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  await evaluate("document.querySelector('.editor-top-actions [data-action=\"save\"]').click()");
  await waitFor(`!window.jianzuoApp.isBusy && JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path && JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path !== ${JSON.stringify(previousRecent)}`, 45000);
  const savedPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path");
  const zip = await JSZip.loadAsync(await fs.readFile(savedPath));
  const workbookXml = await zip.file('xl/workbook.xml').async('string');
  const sheetXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
  checks.xlsxPrintSettings = workbookXml.includes('_xlnm.Print_Titles') && workbookXml.includes('Print_Area') && workbookXml.includes('$A1:$B2') && sheetXml.includes('gridLines="1"') && sheetXml.includes('headings="1"');
  await evaluate(`window.jianzuoApp.openPath(${JSON.stringify(savedPath)})`);
  await waitFor("document.querySelector('.sheet-grid') && !document.querySelector('.sheet-loading')");
  checks.xlsxReopen = await evaluate("document.querySelector('td[data-row=\"0\"][data-col=\"0\"]')?.textContent === 'AI 测试'");
  await evaluate("document.querySelector('[data-sheet-panel=\"page\"]').click()");
  checks.xlsxPrintReimport = await evaluate("document.querySelector('.sheet-panel-page [data-page-toggle=\"printGridlines\"]').classList.contains('is-selected') && document.querySelector('.sheet-panel-page [data-page-toggle=\"printHeadings\"]').classList.contains('is-selected') && document.querySelector('[data-page-margins]').value === 'wide'");

  await evaluate("document.querySelector('.nav-item[data-nav=\"assistant\"]').click()");
  await waitFor("document.querySelector('[data-ai-input]')");
  await evaluate("document.querySelector('[data-ai-new]').click()");
  await evaluate("(() => { const input = document.querySelector('[data-ai-input]'); input.value = '新建一张空白表格'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-ai-send]').click(); })()");
  await applyPreview();
  await waitFor("document.querySelector('.document-title')?.value === 'AI 新建表'");
  await waitFor("Array.from(document.querySelectorAll('.ai-action-results')).some((item) => item.textContent.includes('创建表格文档'))");
  checks.createDocument = await evaluate("window.jianzuoApp.currentView === 'sheet' && !!document.querySelector('.sheet-grid')");
  const recentBeforeBlocked = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  await evaluate("(() => { const input = document.querySelector('[data-ai-input]'); input.value = '尝试保存当前文档'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-ai-send]').click(); })()");
  await waitFor("Array.from(document.querySelectorAll('.ai-message.is-assistant .ai-message-text')).some((item) => item.textContent.includes('不允许执行操作'))");
  checks.forbiddenActionBlocked = recentBeforeBlocked === await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  await evaluate("document.querySelector('.ai-assistant-header [data-ai-close]').click()");
  await evaluate('location.reload()');
  await waitFor("document.querySelector('.home-page')");
  await evaluate("document.querySelector('.nav-item[data-nav=\"assistant\"]').click()");
  await waitFor("document.querySelectorAll('[data-ai-session]').length >= 3");
  checks.sessionPersistence = await evaluate("Array.from(document.querySelectorAll('[data-ai-session]')).some((item) => item.textContent.includes('新建一张空白表格'))");
  await screenshot(`${shotPrefix}-ai-sessions`);
  await evaluate("document.querySelector('.ai-assistant-header [data-ai-close]').click()");
  await evaluate("document.querySelector('.nav-item[data-nav=\"writer\"]').click()");
  await waitFor("document.querySelector('[data-writer-editor]')");
  await evaluate("document.querySelector('.nav-item[data-nav=\"assistant\"]').click()");
  await waitFor("document.querySelector('[data-ai-input]')");
  await evaluate("document.querySelector('[data-ai-new]').click()");
  await evaluate("(() => { const input = document.querySelector('[data-ai-input]'); input.value = '更新文字文档'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-ai-send]').click(); })()");
  await applyPreview();
  await waitFor("document.querySelector('[data-writer-editor]')?.innerText.includes('由本地助手生成')");
  checks.writerAction = await evaluate("document.querySelector('[data-writer-editor]')?.innerText.includes('AI 文档')");
  await evaluate("document.querySelector('.ai-assistant-header [data-ai-close]').click()");
  await evaluate("document.querySelector('.nav-item[data-nav=\"slides\"]').click()");
  await waitFor("document.querySelector('.slides-workspace')");
  await evaluate("document.querySelector('.nav-item[data-nav=\"assistant\"]').click()");
  await waitFor("document.querySelector('[data-ai-input]')");
  await evaluate("document.querySelector('[data-ai-new]').click()");
  await evaluate("(() => { const input = document.querySelector('[data-ai-input]'); input.value = '更新演示文档'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-ai-send]').click(); })()");
  await applyPreview();
  await waitFor("document.querySelectorAll('[data-slide-thumb]').length === 2");
  checks.slidesAction = await evaluate("document.querySelector('.thumb-canvas')?.textContent.includes('AI 演示')");
  await evaluate("document.querySelector('.ai-assistant-header [data-ai-close]').click()");
  await evaluate("document.querySelector('.nav-item[data-nav=\"markdown\"]').click()");
  await waitFor("document.querySelector('[data-md-source]')");
  await evaluate("document.querySelector('.nav-item[data-nav=\"assistant\"]').click()");
  await waitFor("document.querySelector('[data-ai-input]')");
  await evaluate("document.querySelector('[data-ai-new]').click()");
  await evaluate("(() => { const input = document.querySelector('[data-ai-input]'); input.value = '更新 Markdown 文档'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-ai-send]').click(); })()");
  await applyPreview();
  await waitFor("document.querySelector('[data-md-source]')?.value.includes('本地生成')");
  checks.markdownAction = await evaluate("document.querySelector('[data-md-preview] h1')?.textContent === 'AI Markdown' && document.querySelectorAll('[data-md-outline] [data-md-heading]').length === 1 && !document.querySelector('.ai-assistant-layer')?.hidden");
  await screenshot(`${shotPrefix}-ai-markdown`);
  await evaluate("document.querySelector('.ai-assistant-header [data-ai-close]').click()");
  checks.noRuntimeErrors = exceptions.length === 0;
} catch (error) {
  checks.failure = error.message;
} finally {
  if (socket) socket.close();
  await closeBrowser();
  if (electron.exitCode === null) {
    electron.kill();
    await Promise.race([new Promise((resolve) => electron.once('exit', resolve)), sleep(3000)]);
  }
  await new Promise((resolve) => server.close(resolve));
  await sleep(300);
  try { await fs.rm(profile, { recursive: true, force: true }); }
  catch (error) { logs.push(`测试 profile 清理延迟：${error.message}`); }
}

const passed = Object.values(checks).every((value) => value === true);
const output = { label, checks, requests, screenshots, exceptions, logs: logs.join('').slice(-4000), passed };
await fs.writeFile(path.join(artifacts, `${output.label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!passed) process.exitCode = 1;
