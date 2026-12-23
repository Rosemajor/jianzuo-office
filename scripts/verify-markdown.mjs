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
const sourceOnly = process.argv.includes('--source');
const label = process.argv.slice(2).find((arg) => !arg.startsWith('--')) || 'markdown';
const profile = await fs.mkdtemp(path.join(artifacts, `${label}-profile-`));
const fixturePath = path.join(artifacts, `${label}-fixture.md`);
const debugPort = process.env.JIANZUO_CDP_PORT ? Number(process.env.JIANZUO_CDP_PORT) : 9334;
const attachExisting = Boolean(process.env.JIANZUO_CDP_PORT);
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const checks = {};
const screenshots = [];
const exceptions = [];
const logs = [];
const fixture = `# MQTT 搭建

**加粗示例**与*斜体文本*。

这里是普通文本。

## 代码

\`\`\`bash
docker run -d --name emqx -p 1883:1883 emqx/emqx:latest
\`\`\`

- [x] 已完成事项
- [ ] 待办事项

| 项目 | 状态 |
| --- | --- |
| MQTT | 使用中 |

![外链图片](https://example.invalid/tracker.png)

<script>window.__mdXss = 1;</script>
<img src="x" onerror="window.__mdXss = 2">
<a href="javascript:window.__mdXss=3">危险链接</a>
`;
if (!sourceOnly) await fs.writeFile(fixturePath, fixture, 'utf8');

const appTarget = process.env.JIANZUO_APP_PATH;
const electron = attachExisting ? null : appTarget
  ? spawn(appTarget, [`--remote-debugging-port=${debugPort}`, `--user-data-dir=${profile}`], { cwd: root, env: { ...process.env, JIANZUO_TEST: '1' }, stdio: ['ignore', 'pipe', 'pipe'], shell: false })
  : spawn(process.execPath, ['node_modules/electron/cli.js', '.', `--remote-debugging-port=${debugPort}`, `--user-data-dir=${profile}`], { cwd: root, env: { ...process.env, JIANZUO_TEST: '1' }, stdio: ['ignore', 'pipe', 'pipe'], shell: false });
if (electron) {
  electron.stdout.on('data', (chunk) => logs.push(chunk.toString()));
  electron.stderr.on('data', (chunk) => logs.push(chunk.toString()));
}

let socket;
let send;
const capturePage = async (timeout = 8000) => Promise.race([
  send('Page.captureScreenshot', { format: 'png' }),
  new Promise((_, reject) => setTimeout(() => reject(new Error('screenshot timeout')), timeout)).catch(() => null)
]);
const pending = new Map();
let sequence = 0;
async function connectCdp() {
  const started = Date.now();
  let target;
  let lastTargets = [];
  while (Date.now() - started < 30000) {
    try {
      const targets = await loopbackJson(`http://127.0.0.1:${debugPort}/json/list`);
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
const setSource = async (value) => evaluate(`(() => { const source = document.querySelector('[data-md-source]'); const setter = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set; setter.call(source, ${JSON.stringify(value)}); source.dispatchEvent(new Event('input', { bubbles: true })); })()`);
const sourceCodes = () => evaluate("[...document.querySelector('[data-md-source]').value].map((character) => character.codePointAt(0))");
const sourceText = async () => String.fromCharCode(...await sourceCodes());
async function closeBrowser() {
  if (attachExisting) return;
  try {
    const info = await loopbackJson(`http://127.0.0.1:${debugPort}/json/version`);
    const browserSocket = new WebSocket(info.webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
    browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
    await sleep(350);
    browserSocket.close();
  } catch {}
}

// --source bundles only markdown.js in memory, leaving shared dist/ untouched.
async function verifySource() {
  const { build } = await import('vite');
  const result = await build({
    root, configFile: false, logLevel: 'error',
    plugins: [{
      name: 'markdown-save-test-seam',
      transform(code, id) {
        if (id.replaceAll('\\', '/').endsWith('/src/file-utils.js')) {
          return code.replace('export async function saveBlob(blob, suggestedName, filters) {',
            'export async function saveBlob(blob, suggestedName, filters) { return window.__mdSave(blob, suggestedName, filters);');
        }
      }
    }],
    build: {
      write: false, minify: false,
      lib: { entry: path.join(root, 'src/views/markdown.js'), name: '__markdownModule', formats: ['iife'] }
    }
  });
  const bundle = Array.isArray(result) ? result[0] : result;
  await evaluate(bundle.output.find((item) => item.type === 'chunk').code);
  Object.assign(checks, await evaluate(`(${sourceChecks.toString()})(${JSON.stringify(fixture)})`));
}

async function sourceChecks(fixture) {
  const md = __markdownModule;
  const result = {};
  const delay = (ms = 0) => new Promise((resolve) => setTimeout(resolve, ms));
  const query = (selector) => document.querySelector(selector);
  const source = () => query('[data-md-source]');
  const preview = () => query('[data-md-preview]');
  const click = (selector) => query(selector).click();
  const mode = (value) => click(`.markdown-mode-switch [data-md-mode="${value}"]`);
  const input = (text) => { source().value = text; source().dispatchEvent(new Event('input', { bubbles: true })); };
  let cleanup;
  let adapter;
  let changed = 0;
  let saved = 0;
  let lastChanged;
  const remembered = [];
  const writes = [];
  const oldApp = window.jianzuoApp;
  const oldPrint = window.print;
  const app = window.jianzuoApp = {
    activeDoc: null,
    registerWorkspace: (_type, workspace) => { adapter = workspace; },
    documentChanged: () => { changed += 1; lastChanged = md.captureMarkdownSession(); },
    documentSaved: () => { saved += 1; },
    rememberDocument: (...args) => remembered.push(args)
  };
  const doc = (name, text) => ({ id: name, name, type: 'markdown', path: '', arrayBuffer: new TextEncoder().encode(text).buffer });
  const mount = (document, session) => {
    cleanup?.();
    if (session) md.restoreMarkdownSession(structuredClone(session));
    app.activeDoc = document;
    query('#app').innerHTML = md.renderMarkdown(document, { preserve: Boolean(session) });
    cleanup = md.bindMarkdown();
  };
  const normalSave = async (blob, name) => { writes.push({ blob, name }); return `/test/${name}`; };
  window.__mdSave = normalSave;
  try {
    mount(doc('安全预览', fixture));
    result.sourceFormatting = preview().querySelectorAll('h1,h2').length === 2 && Boolean(preview().querySelector('strong'));
    result.sourceSanitization = !window.__mdXss && !preview().querySelector('script,[onerror],[src],a[href^="javascript:"]');
    result.adapterReady = adapter.ready() === true && typeof adapter.save === 'function';
    input('Foo foo FOO foo');
    query('[data-md-find-query]').value = 'foo';
    source().setSelectionRange(8, 11);
    click('[data-md-find-prev]');
    const previous = [source().selectionStart];
    click('[data-md-find-prev]'); previous.push(source().selectionStart);
    click('[data-md-find-prev]'); previous.push(source().selectionStart);
    click('[data-md-find-next]');
    result.previousAndWrap = previous.join() === '4,0,12' && source().selectionStart === 0;
    const dollars = '$&$1$$';
    query('[data-md-find-replace]').value = dollars;
    click('[data-md-find-replace-once]');
    result.replaceOnceIgnoreCase = source().value === `${dollars} foo FOO foo`;
    click('[data-md-find-replace-all]');
    result.replaceAllIgnoreCaseAndDollars = source().value === Array(4).fill(dollars).join(' ');
    const literal = 'a.*[b](c)+?$^|\\';
    input(`${literal.toUpperCase()}\n${literal}\naZZb`);
    query('[data-md-find-query]').value = literal;
    query('[data-md-find-replace]').value = dollars;
    click('[data-md-find-replace-all]');
    result.regexCharactersAreLiteral = source().value === `${dollars}\n${dollars}\naZZb`;
    input('İ FOO foo');
    query('[data-md-find-query]').value = 'foo';
    source().setSelectionRange(0, 0);
    click('[data-md-find-next]');
    const unicodeStart = source().selectionStart;
    query('[data-md-find-replace]').value = 'r';
    click('[data-md-find-replace-all]');
    result.unicodeOffsets = unicodeStart === 2 && source().value === 'İ r r';
    input('link');
    source().setSelectionRange(0, 4);
    let bubbled = false;
    const bubble = () => { bubbled = true; };
    document.addEventListener('keydown', bubble);
    const linkEvent = new KeyboardEvent('keydown', { key: 'k', ctrlKey: true, bubbles: true, cancelable: true });
    source().dispatchEvent(linkEvent);
    document.removeEventListener('keydown', bubble);
    result.ctrlKStaysInEditor = linkEvent.defaultPrevented && !bubbled && source().value === '[link](https://)';

    mount(doc('输入响应', '# initial'));
    let renders = 0;
    const observer = new MutationObserver(() => { renders += 1; });
    observer.observe(preview(), { childList: true });
    input('# first'); input('# second'); input('# latest');
    result.synchronousState = adapter.snapshot().markdown === '# latest' && lastChanged.state.dirty && lastChanged.undoStack.length === 1;
    result.previewDeferred = preview().textContent.trim() === 'initial';
    await delay(70);
    result.previewDebounceDelay = renders === 0;
    await delay(150);
    result.previewCoalesced = renders === 1 && preview().textContent.trim() === 'latest';
    mode('source'); input('# hidden **fresh**');
    await delay(200);
    result.sourceModeDefers = renders === 1 && preview().textContent.trim() === 'latest';
    mode('preview');
    result.showFlushesPreview = preview().querySelector('strong')?.textContent === 'fresh';
    observer.disconnect();
    mode('split');
    const beforeComposition = source().value;
    const oldHtml = preview().innerHTML;
    source().dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
    input('# 拼');
    await delay(850);
    input('# 拼音完成');
    const composingKey = new KeyboardEvent('keydown', { key: 'k', ctrlKey: true, isComposing: true, bubbles: true, cancelable: true });
    source().dispatchEvent(composingKey);
    result.compositionSafe = !composingKey.defaultPrevented && source().value === '# 拼音完成' && preview().innerHTML === oldHtml && adapter.snapshot().markdown === '# 拼音完成';
    source().dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }));
    await delay(180);
    result.compositionPreview = preview().textContent.trim() === '拼音完成';
    click('[data-md-command="undo"]');
    result.compositionUndo = source().value === beforeComposition;
    click('[data-md-command="redo"]');
    result.compositionRedo = source().value === '# 拼音完成';

    mode('source'); input('# HTML **fresh**');
    click('[data-md-export="html"]');
    await delay();
    result.htmlExportFlushes = (await writes.at(-1).blob.text()).includes('<strong>fresh</strong>');
    input('# TXT latest'); click('[data-md-export="txt"]');
    await delay();
    result.textExportFlushes = (await writes.at(-1).blob.text()).includes('TXT latest');
    let printed;
    window.print = () => { printed = preview().textContent; };
    input('# print latest'); click('[data-action="print"]');
    result.printFlushes = printed.includes('print latest');
    input('# native print latest'); window.dispatchEvent(new Event('beforeprint'));
    result.nativePrintFlushes = preview().textContent.includes('native print latest');
    mode('split');
    const beforeCleanup = preview().innerHTML;
    input('# cancelled timer'); cleanup();
    await delay(200);
    result.cleanupCancelsPreview = preview().innerHTML === beforeCleanup;

    const documentA = doc('草稿 A', '# A\n' + 'long line\n'.repeat(100));
    mount(documentA);
    source().setSelectionRange(2, 3);
    click('[data-md-command="bold"]'); click('[data-md-command="undo"]');
    mode('source'); click('[data-md-sidebar-tab="file"]'); click('.markdown-sidebar-tabs [data-md-outline-toggle]'); click('[data-md-zoom="10"]');
    source().setSelectionRange(2, 3, 'backward'); source().scrollTop = 80;
    const session = structuredClone(md.captureMarkdownSession());
    const clone = md.captureMarkdownSession(); clone.state.markdown = 'not shared'; clone.undoStack.push('not shared');
    result.sessionClone = md.captureMarkdownSession().state.markdown !== clone.state.markdown && md.captureMarkdownSession().undoStack.length !== clone.undoStack.length;
    mount(doc('草稿 B', '# B'));
    result.newSessionIsolated = source().value === '# B' && !adapter.snapshot().dirty;
    mount(documentA, session);
    result.sessionRestored = source().value === session.state.markdown && adapter.snapshot().dirty && query('.document-title').value === '草稿 A' && source().selectionStart === 2 && source().selectionEnd === 3 && source().selectionDirection === 'backward' && source().scrollTop === session.scroll.sourceTop && query('.markdown-workarea').dataset.mdMode === 'source' && query('.markdown-sidebar').classList.contains('is-collapsed') && !query('[data-md-file-pane]').hidden && query('[data-md-zoom-label]').textContent === '110%';
    click('[data-md-command="redo"]');
    result.sessionRedo = source().value.startsWith('# **A**');
    click('[data-md-command="undo"]');
    result.sessionUndo = source().value === session.state.markdown;

    adapter.apply({ markdown: '# saved', title: '保存标题' });
    const savedBefore = saved;
    const savedPath = await adapter.save();
    result.saveContract = savedPath === '/test/保存标题.md' && saved === savedBefore + 1 && !adapter.snapshot().dirty && app.activeDoc.path === savedPath && remembered.at(-1)[0] === documentA.id;
    input('# cancellation');
    window.__mdSave = async () => null;
    result.saveCancellation = await adapter.save() === null && adapter.snapshot().dirty && saved === savedBefore + 1;
    window.__mdSave = async () => { throw new Error('expected save failure'); };
    let failure;
    try { await adapter.save(); } catch (error) { failure = error.message; }
    result.saveFailurePropagates = failure === 'expected save failure' && query('[data-save-status]').textContent === '保存失败';
    click('[data-action="save"]'); await delay();
    result.uiCatchesSaveFailure = [...document.querySelectorAll('.toast-error')].some((item) => item.textContent.includes('expected save failure'));

    let resolveSave;
    window.__mdSave = (blob) => { writes.push({ blob }); return new Promise((resolve) => { resolveSave = resolve; }); };
    input('# captured before dialog');
    const saveDuringEdit = adapter.save();
    adapter.apply({ markdown: '# newer edit', title: '新的标题' });
    resolveSave('/test/older.md');
    await saveDuringEdit;
    result.savePreservesNewerEdits = adapter.snapshot().dirty && adapter.snapshot().markdown === '# newer edit' && adapter.snapshot().name === '新的标题' && saved === savedBefore + 1 && await writes.at(-1).blob.text() === '# captured before dialog';
    const saveDuringSwitch = adapter.save();
    mount(doc('另一个文档', '# untouched'));
    const untouched = JSON.stringify(md.captureMarkdownSession().state);
    const rememberedBefore = remembered.length;
    resolveSave('/test/original.md');
    const switchedPath = await saveDuringSwitch;
    result.saveSwitchIsolation = switchedPath === '/test/original.md' && JSON.stringify(md.captureMarkdownSession().state) === untouched && app.activeDoc.path === '' && remembered.length === rememberedBefore && saved === savedBefore + 1;
    let rejectSave;
    window.__mdSave = () => new Promise((_resolve, reject) => { rejectSave = reject; });
    const rejectedSave = adapter.save().catch((error) => error.message);
    mount(doc('第三个文档', '# still untouched'));
    const statusBefore = query('[data-save-status]').textContent;
    rejectSave(new Error('late failure'));
    result.saveFailureSwitchIsolation = await rejectedSave === 'late failure' && query('[data-save-status]').textContent === statusBefore && !adapter.snapshot().dirty;
    result.changeNotifications = changed > 0 && lastChanged.state.name === '新的标题';
  } finally {
    cleanup?.();
    window.print = oldPrint;
    window.jianzuoApp = oldApp;
    delete window.__mdSave;
  }
  return result;
}

try {
  console.error('[markdown-test] connected CDP');
  await connectCdp();
  console.error('[markdown-test] waiting home');
  await waitFor("document.querySelector('.home-page')");
  console.error('[markdown-test] home ready');
  if (sourceOnly) {
    await verifySource();
  } else {
  checks.createEntry = await evaluate("Boolean(document.querySelector('[data-new=\"markdown\"]'))");
  const mcpStatus = await evaluate('window.jianzuo.getMcpStatus()');
  const client = new Client({ name: 'jianzuo-markdown-test', version: '1.0.0' });
  const transport = new StreamableHTTPClientTransport(new URL(mcpStatus.url), { requestInit: { headers: { Authorization: `Bearer ${mcpStatus.token}` } } });
  console.error('[markdown-test] connecting MCP');
  await client.connect(transport);
  console.error('[markdown-test] opening document');
  const opened = await client.request({ method: 'tools/call', params: { name: 'open_document', arguments: { path: fixturePath } } }, CallToolResultSchema);
  console.error('[markdown-test] document opened', opened.isError);
  if (opened.isError) throw new Error(opened.content.map((item) => item.text).join(' '));
  await client.close();
  await waitFor("document.querySelector('[data-md-source]')");
  console.error('[markdown-test] editor visible');
  const fixtureCodes = await evaluate("[...document.querySelector('[data-md-source]').value].map((character) => character.codePointAt(0))");
  checks.openMarkdown = fixtureCodes.join() === [...fixture].map((character) => character.codePointAt(0)).join() && await evaluate("window.jianzuoApp.currentView") === 'markdown';
  console.error('[markdown-test] format checks start');
  const previewStrong = await evaluate("document.querySelector('[data-md-preview] strong')?.textContent || ''");
  checks.previewFormatting = await evaluate("document.querySelectorAll('[data-md-preview] h1,h2').length === 2") && previewStrong === '加粗示例' && await evaluate("document.querySelector('[data-md-preview] pre code')?.textContent.includes('docker run') && document.querySelectorAll('[data-md-preview] input[type=checkbox]').length === 2 && document.querySelectorAll('[data-md-preview] table').length === 1");
  console.error('[markdown-test] previewFormatting');
  checks.outline = await evaluate("document.querySelectorAll('[data-md-outline] [data-md-heading]').length === 2 && document.querySelector('[data-md-outline]')?.textContent.includes('MQTT 搭建')");
  console.error('[markdown-test] outline');
  checks.xssSanitized = await evaluate("!window.__mdXss && !document.querySelector('[data-md-preview] script') && !document.querySelector('[data-md-preview] img')?.hasAttribute('onerror') && !document.querySelector('[data-md-preview] a')?.getAttribute('href')?.startsWith('javascript:')");
  console.error('[markdown-test] xssSanitized');
  checks.remoteImageBlocked = await evaluate("!document.querySelector('[data-md-preview] img')?.getAttribute('src')");
  console.error('[markdown-test] remoteImageBlocked');

  console.error('[markdown-test] toolbar select start');
  await evaluate("(() => { const source = document.querySelector('[data-md-source]'); const start = source.value.indexOf('普通文本'); source.focus(); source.setSelectionRange(start, start + 4); })()");
  console.error('[markdown-test] toolbar select done');
  await evaluate("document.querySelector('[data-md-command=\"bold\"]').click()");
  console.error('[markdown-test] toolbar bold done');
  const stillResponsive = await evaluate("1 + 1");
  console.error('[markdown-test] post-bold evaluate result', stillResponsive);
  console.error('[markdown-test] source exists', await evaluate("Boolean(document.querySelector('[data-md-source]'))"));
  console.error('[markdown-test] source length', await evaluate("String(document.querySelector('[data-md-source]').value.length)"));
  console.error('[markdown-test] source probe', await evaluate("document.querySelector('[data-md-source]').value.includes('MQTT')"));
  console.error('[markdown-test] chinese index', await evaluate("String(document.querySelector('[data-md-source]').value.indexOf('普通'))"));
  console.error('[markdown-test] chinese four', await evaluate("document.querySelector('[data-md-source]').value.includes('普通文本')"));
  console.error('[markdown-test] chinese stars prefix', await evaluate("document.querySelector('[data-md-source]').value.includes('**普通')"));
  const boldMarker = '**普通文本**';
  const boldCodes = [...boldMarker].map((character) => character.codePointAt(0));
  const sourceContainsBold = async () => {
    const codes = await sourceCodes();
    return codes.some((_, index) => boldCodes.every((code, offset) => codes[index + offset] === code));
  };
  console.error('[markdown-test] sourceContainsBold start');
  checks.toolbarFormat = await sourceContainsBold();
  console.error('[markdown-test] toolbarFormat', checks.toolbarFormat);
  await evaluate("document.querySelector('[data-md-command=\"undo\"]').click()");
  console.error('[markdown-test] undo click done');
  checks.undo = !(await sourceContainsBold());
  console.error('[markdown-test] undo assertion done', checks.undo);
  await evaluate("document.querySelector('[data-md-command=\"redo\"]').click()");
  console.error('[markdown-test] redo click done');
  checks.redo = await sourceContainsBold();
  console.error('[markdown-test] redo assertion done', checks.redo);
  console.error('[markdown-test] keyboard undo start');
  await evaluate("document.querySelector('[data-md-source]').dispatchEvent(new KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true }))");
  console.error('[markdown-test] keyboard undo click done');
  checks.keyboardUndo = !(await sourceContainsBold());
  console.error('[markdown-test] keyboard undo assertion done', checks.keyboardUndo);

  console.error('[markdown-test] find replace start');
  await evaluate("document.querySelector('[data-md-find-open]').click()");
  await evaluate("(() => { const input = document.querySelector('[data-md-find-query]'); input.value = 'MQTT'; input.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('[data-md-find-replace]').value = '消息'; document.querySelector('[data-md-find-replace-all]').click(); })()");
  console.error('[markdown-test] find replace clicked');
  const findReplaced = await sourceText();
  checks.findReplace = findReplaced.includes('# 消息 搭建') && !findReplaced.includes('MQTT');
  console.error('[markdown-test] find replace assertion', checks.findReplace);
  await evaluate("document.querySelector('[data-md-find-close]').click()");
  console.error('[markdown-test] find close done');
  await evaluate("document.querySelector('.markdown-mode-switch [data-md-mode=\"source\"]').click()");
  console.error('[markdown-test] source mode done');
  checks.sourceMode = await evaluate("getComputedStyle(document.querySelector('[data-md-source-pane]')).display !== 'none' && getComputedStyle(document.querySelector('[data-md-preview-pane]')).display === 'none'");
  await evaluate("document.querySelector('.markdown-mode-switch [data-md-mode=\"preview\"]').click()");
  console.error('[markdown-test] preview mode done');
  checks.previewMode = await evaluate("getComputedStyle(document.querySelector('[data-md-source-pane]')).display === 'none' && getComputedStyle(document.querySelector('[data-md-preview-pane]')).display !== 'none'");
  await evaluate("document.querySelector('.markdown-mode-switch [data-md-mode=\"split\"]').click()");
  console.error('[markdown-test] split mode done');
  checks.splitMode = await evaluate("getComputedStyle(document.querySelector('[data-md-source-pane]')).display !== 'none' && getComputedStyle(document.querySelector('[data-md-preview-pane]')).display !== 'none'");
  console.error('[markdown-test] split assertion', checks.splitMode);
  await evaluate("document.querySelector('[data-md-sidebar-tab=\"file\"]').click()");
  console.error('[markdown-test] file tab done');
  checks.fileTab = await evaluate("!document.querySelector('[data-md-file-pane]').hidden && document.querySelector('[data-md-file-name]').textContent.endsWith('.md')");
  await evaluate("document.querySelector('[data-md-sidebar-tab=\"outline\"]').click()");
  await evaluate("document.querySelector('.markdown-sidebar-tabs [data-md-outline-toggle]').click()");
  console.error('[markdown-test] outline collapse done');
  checks.outlineCollapse = await evaluate("document.querySelector('.markdown-sidebar').classList.contains('is-collapsed') && !document.querySelector('.markdown-sidebar-restore').hidden");
  await evaluate("document.querySelector('.markdown-sidebar-restore').click()");
  console.error('[markdown-test] sidebar restored');

  console.error('[markdown-test] screenshot start');
  const shot = await capturePage();
  if (!shot) console.error('[markdown-test] screenshot skipped: hidden renderer did not produce a frame');
  console.error('[markdown-test] screenshot done');
  if (shot) {
    const screenshotPath = path.join(artifacts, `${label}.png`);
    await fs.writeFile(screenshotPath, Buffer.from(shot.data, 'base64'));
    screenshots.push(screenshotPath);
  }

  const expected = await sourceText();
  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地' && !window.jianzuoApp.isBusy", 45000);
  const savedPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  checks.saveMarkdown = Boolean(savedPath) && path.extname(savedPath).toLowerCase() === '.md' && await fs.readFile(savedPath, 'utf8') === expected;
  await evaluate(`window.jianzuoApp.openPath(${JSON.stringify(savedPath)})`);
  await waitFor("document.querySelector('[data-md-source]')");
  checks.reopenMarkdown = await sourceText() === expected;

  await evaluate("document.querySelector('[data-editor-home]').click()");
  await waitFor("document.querySelector('.home-page')");
  await evaluate("document.querySelector('[data-new=\"markdown\"]').click()");
  await waitFor("document.querySelector('[data-md-source]')");
  checks.newMarkdown = (await sourceText()).includes('未命名 Markdown 文档');
  }
  checks.noRuntimeErrors = exceptions.length === 0;
} catch (error) {
  checks.failure = error.stack || error.message;
} finally {
  if (socket) socket.close();
  await closeBrowser();
  if (electron && electron.exitCode === null) {
    electron.kill();
    await Promise.race([new Promise((resolve) => electron.once('exit', resolve)), sleep(3000)]);
  }
  await sleep(300);
  try { await fs.rm(profile, { recursive: true, force: true }); }
  catch (error) { logs.push(`测试 profile 清理延迟：${error.message}`); }
}

const passed = Object.values(checks).every((value) => value === true);
const output = { label, fixture: fixturePath, checks, screenshots, exceptions, logs: logs.join('').slice(-4000), passed };
if (!sourceOnly) await fs.writeFile(path.join(artifacts, `${label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!passed) process.exitCode = 1;
