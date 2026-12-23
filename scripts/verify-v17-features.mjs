import fs from 'node:fs/promises';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { loopbackJson } from './lib/loopback-json.mjs';
import { randomPort } from './lib/free-port.mjs';
import './lib/quiet-socket-error.mjs';

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const label = process.argv.slice(2).find((arg) => !arg.startsWith('--')) || 'v17-features';
const profile = await fs.mkdtemp(path.join(artifacts, `${label}-profile-`));
const attachPort = process.env.JIANZUO_CDP_PORT ? Number(process.env.JIANZUO_CDP_PORT) : null;
const requestedPort = attachPort || randomPort();
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const checks = {};
const diagnostics = {};
const exceptions = [];
const logs = [];
const JSZip = (await import('jszip')).default;

const codes = (value) => `String.fromCharCode(${Array.from(String(value)).map((character) => character.codePointAt(0)).join(',')})`;
const record = (name, value) => {
  checks[name] = Boolean(value);
  process.stdout.write(`${value ? 'PASS' : 'FAIL'} ${name}\n`);
};

const appTarget = process.env.JIANZUO_APP_PATH || path.join(root, 'node_modules', 'electron', 'dist', 'electron.exe');
const electron = attachPort ? null : spawn(appTarget, [...(process.env.JIANZUO_APP_PATH ? [] : ['.']), `--remote-debugging-port=${requestedPort}`, `--user-data-dir=${profile}`], {
  cwd: root,
  env: { ...process.env, JIANZUO_TEST: '1', JIANZUO_TEST_HIDDEN: '1' },
  stdio: ['ignore', 'pipe', 'pipe']
});
if (electron) {
  electron.stdout.on('data', (chunk) => logs.push(chunk.toString()));
  electron.stderr.on('data', (chunk) => logs.push(chunk.toString()));
}

async function abort(error) {
  process.stdout.write(`ABORT ${error?.message || error}\n${logs.join('').slice(-2000)}\n`);
  electron?.kill();
  await fs.rm(profile, { recursive: true, force: true }).catch(() => {});
  process.exitCode = 1;
  process.exit(1);
}
process.on('uncaughtException', (error) => abort(error));
process.on('unhandledRejection', (error) => abort(error));

function actualPort() {
  const match = logs.join('').match(/DevTools listening on ws:\/\/127\.0\.0\.1:(\d+)\//);
  return match ? Number(match[1]) : requestedPort;
}

async function httpJson(url) {
  return loopbackJson(url, { tries: 1 });
}

let socket;
let send;
const pendingCdp = new Map();
let sequence = 0;

async function connectCdp() {
  const started = Date.now();
  while (Date.now() - started < 45000) {
    const port = actualPort();
    try {
      const targets = await httpJson(`http://127.0.0.1:${port}/json/list`);
      const target = Array.isArray(targets) ? targets.find((item) => item.type === 'page') : null;
      if (target) {
        socket = new WebSocket(target.webSocketDebuggerUrl);
        await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
        socket.onmessage = (event) => {
          const message = JSON.parse(event.data);
          if (message.id && pendingCdp.has(message.id)) {
            const { resolve, reject } = pendingCdp.get(message.id);
            pendingCdp.delete(message.id);
            if (message.error) reject(new Error(message.error.message));
            else resolve(message.result);
          }
          if (message.method === 'Runtime.exceptionThrown') exceptions.push(message.params.exceptionDetails.exception?.description || message.params.exceptionDetails.text);
          if (message.method === 'Runtime.consoleAPICalled' && message.params.type === 'error') exceptions.push(message.params.args.map((arg) => arg.value || arg.description).join(' '));
        };
        send = (method, params = {}) => new Promise((resolve, reject) => {
          const id = ++sequence;
          pendingCdp.set(id, { resolve, reject });
          socket.send(JSON.stringify({ id, method, params }));
        });
        await send('Runtime.enable');
        await send('Page.enable');
        const ready = Date.now();
        while (Date.now() - ready < 40000) {
          const loaded = await evaluate(`typeof window.jianzuoApp === 'object' && typeof window.jianzuoApp.newDocument === 'function'`).catch(() => false);
          if (loaded) return;
          await sleep(300);
        }
        throw new Error(`应用模块未就绪：${logs.join('').slice(-1200)}`);
      }
    } catch {}
    await sleep(300);
  }
  throw new Error(`Electron DevTools endpoint unavailable：${logs.join('').slice(-1500)}`);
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

// 中文一律用码点数组回传，避免 CDP 长中文字面量让 evaluate 不返回。
const nodeText = async (expression) => String.fromCharCode(...await evaluate(`[...String(${expression} || '')].map((c) => c.codePointAt(0))`));

let tempDir = '';
async function captureExport(trigger, extension = 'pdf') {
  const before = await fs.readdir(tempDir).catch(() => []);
  await evaluate(trigger);
  const started = Date.now();
  while (Date.now() - started < 30000) {
    const after = await fs.readdir(tempDir).catch(() => []);
    for (const name of after.filter((item) => !before.includes(item) && item.toLowerCase().endsWith(`.${extension}`))) {
      const target = path.join(tempDir, name);
      const stat = await fs.stat(target).catch(() => null);
      if (stat && stat.size > 1024) return { file: target, size: stat.size };
    }
    await sleep(250);
  }
  return null;
}

async function archiveTexts(file, pattern) {
  const zip = await JSZip.loadAsync(await fs.readFile(file));
  const chunks = [];
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !pattern.test(entry.name)) continue;
    chunks.push(await entry.async('string'));
  }
  return chunks.join('\n');
}

const pdfHead = async (file) => (await fs.readFile(file)).subarray(0, 5).toString('latin1');

await connectCdp();

// ---------- 1. 文字：段落排版 ----------
await evaluate(`window.jianzuoApp.newDocument('writer', 'blank')`);
await waitFor(`document.querySelector('[data-writer-editor]')`);
await evaluate(`(() => {
  const editor = document.querySelector('[data-writer-editor]');
  editor.innerHTML = '<p>' + ${codes('第一段中文正文')} + '</p><p>Second paragraph for layout checks.</p>';
  editor.dispatchEvent(new Event('input', { bubbles: true }));
  const block = editor.children[0];
  const range = document.createRange();
  range.selectNodeContents(block);
  const selection = window.getSelection();
  selection.removeAllRanges();
  selection.addRange(range);
})()`);
await evaluate(`(() => { const select = document.querySelector('[data-line-height]'); select.value = '1.5'; select.dispatchEvent(new Event('change', { bubbles: true })); })()`);
await evaluate(`(() => { const select = document.querySelector('[data-paragraph-spacing]'); select.value = 'compact'; select.dispatchEvent(new Event('change', { bubbles: true })); })()`);
await evaluate(`document.querySelector('[data-paragraph-action="indent"]').click()`);
const paragraphStyles = await evaluate(`(() => {
  const blocks = document.querySelectorAll('[data-writer-editor] > *');
  return {
    lineHeight: blocks[0].style.lineHeight,
    marginBottom: blocks[0].style.marginBottom,
    textIndent: blocks[0].style.textIndent,
    otherLineHeight: blocks[1].style.lineHeight
  };
})()`);
record('排版-行距段距缩进只作用于选区', paragraphStyles.lineHeight === '1.5' && paragraphStyles.marginBottom === '6px'
  && paragraphStyles.textIndent === '2em' && paragraphStyles.otherLineHeight === '');

// ---------- 2. 文字：页面设置与页眉页脚页码 ----------
await evaluate(`document.querySelector('[data-page-orientation="landscape"]').click()`);
await evaluate(`(() => { const select = document.querySelector('[data-page-margin]'); select.value = 'narrow'; select.dispatchEvent(new Event('change', { bubbles: true })); })()`);
await evaluate(`(() => { const input = document.querySelector('[data-page-header]'); input.value = ${codes('简作内部资料')}; input.dispatchEvent(new Event('input', { bubbles: true })); })()`);
await evaluate(`(() => { const input = document.querySelector('[data-page-footer]'); input.value = ${codes('产品组')}; input.dispatchEvent(new Event('input', { bubbles: true })); })()`);
await evaluate(`(() => { const box = document.querySelector('[data-page-numbers]'); box.checked = true; box.dispatchEvent(new Event('change', { bubbles: true })); })()`);
const pageState = await evaluate(`(() => {
  const page = document.querySelector('.document-page');
  return {
    landscape: page.offsetWidth > page.offsetHeight,
    headVisible: !document.querySelector('[data-page-head]').hidden,
    footVisible: !document.querySelector('[data-page-foot]').hidden,
    pageNumberShown: Boolean(document.querySelector('[data-page-foot] [data-page-number]')),
    printRule: (document.querySelector('style[data-writer-page]') || { textContent: '' }).textContent
  };
})()`);
record('页面-横向窄边距与页眉页脚显示', pageState.landscape && pageState.headVisible && pageState.footVisible
  && pageState.pageNumberShown && /landscape/.test(pageState.printRule) && /margin:\s*15mm/.test(pageState.printRule));

const docxPath = await evaluate(`window.jianzuoApp.saveCurrent()`);
if (!docxPath) throw new Error('文字文档保存失败');
tempDir = path.dirname(docxPath);
const documentXml = await archiveTexts(docxPath, /word\/document\.xml$/);
diagnostics.sectionProperties = documentXml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/)?.[0]?.slice(0, 900) || '';
diagnostics.firstParagraph = documentXml.match(/<w:p [^>]*>[\s\S]{0,400}/)?.[0] || '';
const storyXml = await archiveTexts(docxPath, /word\/(header|footer)\d*\.xml$/);
const relationships = await archiveTexts(docxPath, /word\/_rels\/document\.xml\.rels$/);
record('DOCX-页眉页脚写入独立部件', /headerReference/.test(documentXml) && /footerReference/.test(documentXml)
  && storyXml.includes('简作内部资料') && storyXml.includes('产品组') && /PAGE/.test(storyXml) && /footer\d\.xml/.test(relationships));
record('DOCX-横向与窄页边距', /pgSz[^/]*w:orient="landscape"/.test(documentXml) && /w:w="16838"/.test(documentXml) && /w:h="11906"/.test(documentXml) && /w:top="850"/.test(documentXml));
record('DOCX-段落排版落地', /w:line="360"/.test(documentXml) && /w:after="90"/.test(documentXml) && /w:firstLine="\d+"/.test(documentXml));

await evaluate(`window.jianzuoApp.openPath(${JSON.stringify(docxPath)})`);
await waitFor(`document.querySelector('[data-writer-editor]') && !document.querySelector('[data-writer-editor]').classList.contains('is-loading')`);
await sleep(800);
const reopened = await evaluate(`(() => ({
  numbers: document.querySelector('[data-page-numbers]').checked,
  margin: document.querySelector('[data-page-margin]').value,
  landscape: document.querySelector('[data-page-orientation="landscape"]').classList.contains('is-selected')
}))()`);
const reopenedHeader = await nodeText(`document.querySelector('[data-page-header]').value`);
const reopenedFooter = await nodeText(`document.querySelector('[data-page-footer]').value`);
const reopenedHeadBand = await nodeText(`document.querySelector('[data-page-head]').textContent`);
record('重开 DOCX-版式与页眉页脚回读', reopened.numbers && reopened.margin === 'narrow' && reopened.landscape
  && reopenedHeader === '简作内部资料' && reopenedFooter === '产品组' && reopenedHeadBand === '简作内部资料');

// ---------- 3. 导出 PDF + PDF 文本层 / 搜索 / 打印 ----------
await evaluate(`document.querySelector('[data-export-toggle]').click()`);
const writerPdf = await captureExport(`document.querySelector('.export-menu [data-export="pdf"]').click()`);
record('文字导出真实 PDF 文件', Boolean(writerPdf) && writerPdf && await pdfHead(writerPdf.file) === '%PDF-');

await evaluate(`window.jianzuoApp.openPath(${JSON.stringify(writerPdf ? writerPdf.file : '')})`);
await waitFor(`document.querySelector('.pdf-page canvas')`, 40000);
await waitFor(`document.querySelector('.pdf-text-layer span')`, 40000);
const layerInfo = await evaluate(`(() => {
  const spans = document.querySelectorAll('.pdf-text-layer span');
  return { count: spans.length, selectable: spans.length ? getComputedStyle(spans[0]).userSelect !== 'none' : false };
})()`);
record('PDF 文本层可选中复制', layerInfo.count > 0 && layerInfo.selectable);

await evaluate(`(() => { const input = document.querySelector('[data-pdf-find]'); input.value = ${codes('一定找不到的词组')}; input.dispatchEvent(new Event('input', { bubbles: true })); })()`);
await sleep(1200);
const foundMissing = await nodeText(`document.querySelector('[data-pdf-find-count]').textContent`);
await evaluate(`(() => { const input = document.querySelector('[data-pdf-find]'); input.value = 'Second'; input.dispatchEvent(new Event('input', { bubbles: true })); })()`);
const searchStarted = Date.now();
let searchResult = { hits: 0, current: 0, label: '' };
while (Date.now() - searchStarted < 25000) {
  searchResult = await evaluate(`({
    hits: document.querySelectorAll('.pdf-text-layer span.is-hit').length,
    current: document.querySelectorAll('.pdf-text-layer span.is-current').length,
    label: document.querySelector('[data-pdf-find-count]').textContent
  })`);
  if (searchResult.hits > 0) break;
  await sleep(200);
}
record('PDF 查找命中高亮且不误报', searchResult.hits > 0 && searchResult.current === 1 && /\d+\s*\/\s*\d+/.test(searchResult.label) && foundMissing === '');

await evaluate(`window.__printedPages = 0; window.print = function () { window.__printedPages = document.querySelectorAll('.pdf-print-sheet canvas').length; };`);
await evaluate(`document.querySelector('[data-pdf-print]').click()`);
const printStarted = Date.now();
let printedPages = 0;
while (Date.now() - printStarted < 40000) {
  printedPages = await evaluate(`window.__printedPages`);
  if (printedPages > 0) break;
  await sleep(250);
}
const pageButtons = await evaluate(`document.querySelectorAll('[data-goto-page]').length`);
diagnostics.pdfSearch = { layerInfo, foundMissing, searchResult, pageButtons, printedPages };
record('PDF 打印前渲染全部页面', printedPages > 0 && printedPages === pageButtons);

// ---------- 4. 表格：选区生成图表 + 饼图 + 导出 PDF ----------
await evaluate(`window.jianzuoApp.newDocument('sheet', 'blank')`);
await waitFor(`document.querySelector('[data-formula-input]')`);
const sheetCells = [['项目', '预算'], ['房租', '3200'], ['餐饮', '1800'], ['交通', '600']];
for (const [row, pair] of sheetCells.entries()) {
  for (const [column, value] of pair.entries()) {
    await evaluate(`(() => {
      document.querySelector('td[data-row="${row}"][data-col="${column}"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
      const input = document.querySelector('[data-formula-input]');
      input.value = ${JSON.stringify(value)};
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new Event('change', { bubbles: true }));
      return true;
    })()`);
  }
}
await evaluate(`(() => {
  document.querySelector('td[data-row="0"][data-col="0"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
  document.querySelector('td[data-row="3"][data-col="1"]').dispatchEvent(new MouseEvent('mousedown', { bubbles: true, shiftKey: true }));
  document.querySelector('[data-sheet-panel="insert"]').click();
  document.querySelector('[data-sheet-action="chart"]').click();
  return true;
})()`);
await waitFor(`document.querySelector('.chart-modal')`);
const dialogRaw = await evaluate(`(() => {
  const area = document.querySelector('.chart-modal textarea[name="data"]');
  return {
    rows: area.value.split('\\n').length,
    firstCodes: [...area.value.split('\\n')[0]].map((character) => character.codePointAt(0)),
    hint: Boolean(document.querySelector('.chart-hint')),
    types: [...document.querySelectorAll('.chart-modal select[name="type"] option')].map((option) => option.value).join(',')
  };
})()`);
await evaluate(`(() => { const select = document.querySelector('.chart-modal select[name="type"]'); select.value = 'pie'; select.dispatchEvent(new Event('input', { bubbles: true })); document.querySelector('.chart-modal form').requestSubmit(); return true; })()`);
await waitFor(`document.querySelector('.sheet-chart-strip svg')`);
const chartState = await evaluate(`({
  paths: document.querySelectorAll('.sheet-chart-strip svg path').length,
  labels: document.querySelectorAll('.sheet-chart-strip svg text').length
})`);
const dialogFirstRow = String.fromCharCode(...dialogRaw.firstCodes);
record('图表按选区预填并支持饼图', dialogRaw.rows === 3 && dialogRaw.hint && dialogRaw.types.includes('pie')
  && dialogFirstRow === '房租,3200' && chartState.paths >= 3 && chartState.labels >= 3);
diagnostics.chart = { dialogRaw, dialogFirstRow, chartState, selection: await evaluate(`document.querySelector('[data-cell-reference]').textContent`) };

const sheetPdf = await captureExport(`(() => { document.querySelector('[data-sheet-export-toggle]').click(); document.querySelector('[data-sheet-export="pdf"]').click(); return true; })()`);
record('表格导出真实 PDF 文件', Boolean(sheetPdf) && await pdfHead(sheetPdf.file) === '%PDF-');

// ---------- 5. 演示与 Markdown 导出 PDF ----------
await evaluate(`window.jianzuoApp.newDocument('slides', 'pitch')`);
await waitFor(`document.querySelector('.slide-canvas')`);
const slidesPdf = await captureExport(`(() => { document.querySelector('[data-slide-export-toggle]').click(); document.querySelector('[data-slide-export="pdf"]').click(); return true; })()`);
record('演示导出真实 PDF 文件', Boolean(slidesPdf) && await pdfHead(slidesPdf.file) === '%PDF-');

await evaluate(`window.jianzuoApp.newDocument('markdown', 'notes')`);
await waitFor(`document.querySelector('[data-md-source]')`);
const markdownSeeded = await nodeText(`document.querySelector('[data-md-source]').value`);
record('Markdown 模板预填', markdownSeeded.includes('会议笔记') && markdownSeeded.includes('- [ ]'));
const markdownPdf = await captureExport(`(() => { document.querySelector('[data-export-toggle]').click(); document.querySelector('[data-md-export="pdf"]').click(); return true; })()`);
record('Markdown 导出真实 PDF 文件', Boolean(markdownPdf) && await pdfHead(markdownPdf.file) === '%PDF-');

// ---------- 6. 本机模板库 ----------
await evaluate(`window.jianzuoApp.newDocument('writer', 'letter')`);
await waitFor(`document.querySelector('[data-writer-editor]')`);
const letterSeeded = await nodeText(`document.querySelector('[data-writer-editor]').textContent`);
record('文字内置模板预填', letterSeeded.includes('发函单位'));

await evaluate(`window.confirm = () => true;`);
await evaluate(`document.querySelector('[data-save-template]').click()`);
await waitFor(`document.querySelector('.template-save-modal')`);
await evaluate(`(() => {
  document.querySelector('.template-save-modal input[name="name"]').value = ${codes('我的信函模板')};
  document.querySelector('.template-save-modal input[name="caption"]').value = ${codes('带页眉的信函')};
  document.querySelector('.template-save-modal form').requestSubmit();
  return true;
})()`);
await sleep(600);
const templateFiles = attachPort ? [] : await fs.readdir(path.join(profile, 'templates')).catch(() => []);
const templateCount = await evaluate(`window.jianzuo ? window.jianzuo.listTemplates().then((items) => items.length) : 0`);
record('模板保存为本机用户数据', templateCount >= 1 && (Boolean(attachPort) || templateFiles.some((name) => name.endsWith('.json'))));

await evaluate(`window.jianzuoApp.navigate('home')`);
await waitFor(`document.querySelector('[data-user-template]')`);
const templateRow = await nodeText(`document.querySelector('[data-user-template]').textContent`);
record('工作台列出我的模板', templateRow.includes('我的信函模板'));

await evaluate(`document.querySelector('[data-user-template]').click()`);
await waitFor(`document.querySelector('[data-writer-editor]')`);
const templateOpened = await nodeText(`document.querySelector('[data-writer-editor]').textContent`);
const templateHeader = await nodeText(`document.querySelector('[data-page-header]').value`);
const templatePath = await evaluate(`window.jianzuoApp.activeDoc.path`);
record('模板打开后是可继续编辑的新文档', templateOpened.includes('发函单位') && templateHeader === '' && !templatePath);
diagnostics.template = { templateRow, templateOpened, templateHeader, files: templateFiles };

await evaluate(`window.jianzuoApp.navigate('home')`);
await waitFor(`document.querySelector('[data-delete-template]')`);
await evaluate(`document.querySelector('[data-delete-template]').click()`);
await sleep(700);
const remainingTemplates = await evaluate(`document.querySelectorAll('[data-user-template]').length`);
record('模板可删除', remainingTemplates === 0);

// ---------- 7. 非 DOCX 导入仍要能另存 ----------
const txtPath = await evaluate(`window.jianzuo.saveFile({ defaultPath: 'v17-fixture.txt', filters: [{ name: '纯文本', extensions: ['txt'] }] })`);
const txtBase64 = Buffer.from('PLAIN TEXT 文本导入\n第二行内容', 'utf8').toString('base64');
await evaluate(`window.jianzuo.writeFile(${JSON.stringify(txtPath)}, ${JSON.stringify(txtBase64)})`);
await evaluate(`window.jianzuoApp.openPath(${JSON.stringify(txtPath)})`);
await waitFor(`document.querySelector('[data-writer-editor]')`);
const txtContent = await nodeText(`document.querySelector('[data-writer-editor]').textContent`);
const txtSaved = await evaluate(`window.jianzuoApp.saveCurrent()`);
record('TXT 打开后可正常另存为 DOCX', txtContent.includes('文本导入') && String(txtSaved || '').toLowerCase().endsWith('.docx'));

// ---------- 8. 既有安全链路未被破坏 ----------
await evaluate(`window.jianzuoApp.newDocument('writer', 'blank')`);
await waitFor(`document.querySelector('[data-writer-editor]')`);
await evaluate(`(() => { const editor = document.querySelector('[data-writer-editor]'); editor.innerHTML = '<p>dirty</p>'; editor.dispatchEvent(new Event('input', { bubbles: true })); })()`);
const dirtyTabs = await evaluate(`document.querySelectorAll('.document-tab i').length`);
record('未保存标记仍然有效', dirtyTabs >= 1);

record('运行期无未捕获异常', exceptions.length === 0);

if (!attachPort) {
  try {
    const info = await httpJson(`http://127.0.0.1:${actualPort()}/json/version`);
    const browserSocket = new WebSocket(info.webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
    browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
    await sleep(600);
    browserSocket.close();
  } catch {}
  electron.kill();
}
await fs.rm(profile, { recursive: true, force: true }).catch(() => {});

const failed = Object.entries(checks).filter(([, value]) => !value).map(([name]) => name);
await fs.mkdir(artifacts, { recursive: true });
await fs.writeFile(path.join(artifacts, `${label}-results.json`), JSON.stringify({ checks, diagnostics, exceptions, logs: logs.join('').slice(-4000) }, null, 2), 'utf8');
process.stdout.write(`${JSON.stringify({ passed: failed.length === 0, total: Object.keys(checks).length, failed })}\n`);
process.stdout.write(`${JSON.stringify(diagnostics).slice(0, 3000)}\n`);
try { socket?.close(); } catch {}
process.exitCode = failed.length ? 1 : 0;
if (attachPort) process.exit(process.exitCode);
process.exitCode = failed.length ? 1 : 0;
