import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import { spawn } from 'node:child_process';
import XLSX from '@e965/xlsx';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { CallToolResultSchema } from '@modelcontextprotocol/sdk/types.js';
import { importXls } from '../src/lib/spreadsheet-formats.js';
import { createXlsFixtures } from './create-xls-fixture.mjs';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/resilient-fetch.mjs';
import './lib/quiet-socket-error.mjs';

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const label = process.argv[2] || 'xls';
const profile = await fs.mkdtemp(path.join(artifacts, `${label}-profile-`));
const debugPort = process.env.JIANZUO_CDP_PORT ? Number(process.env.JIANZUO_CDP_PORT) : 9341;
const attachExisting = Boolean(process.env.JIANZUO_CDP_PORT);
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const checks = {};
const details = {};
const screenshots = [];
const exceptions = [];
const logs = [];
const exportedFiles = [];
const fixtureInfo = await createXlsFixtures(artifacts);
const poiFiles = {
  formula: path.join(artifacts, 'poi-SimpleWithFormula.xls'),
  styling: path.join(artifacts, 'poi-SimpleWithStyling.xls'),
  comments: path.join(artifacts, 'poi-SimpleWithComments.xls'),
  hyperlink: path.join(artifacts, 'poi-WithHyperlink.xls')
};
const hash = async (file) => crypto.createHash('sha256').update(await fs.readFile(file)).digest('hex');
const arrayBuffer = async (file) => Uint8Array.from(await fs.readFile(file)).buffer;

function check(condition, name, value) {
  checks[name] = Boolean(condition);
  if (value !== undefined) details[name] = value;
  if (!condition) throw new Error(`${name} 未通过：${JSON.stringify(value)}`);
}

async function latestExport(extension, since) {
  const deadline = Date.now() + 15000;
  let lastError = '';
  while (Date.now() < deadline) {
    const names = await fs.readdir(os.tmpdir());
    const candidates = [];
    for (const name of names) {
      if (!name.startsWith('jianzuo-test-') || path.extname(name).toLowerCase() !== `.${extension.toLowerCase()}`) continue;
      const file = path.join(os.tmpdir(), name);
      const stat = await fs.stat(file).catch(() => null);
      if (stat?.isFile() && stat.mtimeMs >= since - 1000) candidates.push({ file, mtimeMs: stat.mtimeMs });
    }
    if (candidates.length) return candidates.sort((left, right) => right.mtimeMs - left.mtimeMs)[0].file;
    lastError = `未找到扩展名为 .${extension} 的测试导出文件`;
    await sleep(120);
  }
  throw new Error(lastError);
}

async function collectExport(format, view, extension = format) {
  const since = Date.now();
  await call('save_active', { format });
  const source = await latestExport(extension, since);
  const target = path.join(artifacts, `${label}-${view}-${format}.${extension}`);
  await fs.copyFile(source, target);
  exportedFiles.push({ format, view, path: target, bytes: (await fs.stat(target)).size, sha256: await hash(target) });
  return target;
}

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
let client;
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
const uiCell = (row, column) => evaluate(`document.querySelector('td[data-row="${row}"][data-col="${column}"]')?.textContent ?? null`);
const rawFormula = async (row, column) => {
  await evaluate(`(() => { const cell = document.querySelector('td[data-row="${row}"][data-col="${column}"]'); cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 })); document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); })()`);
  return evaluate("document.querySelector('[data-formula-input]').value");
};

async function call(name, args = {}) {
  const result = await client.request({ method: 'tools/call', params: { name, arguments: args } }, CallToolResultSchema);
  if (result.isError) throw new Error(`${name}: ${result.content.map((item) => item.text).join(' ')}`);
  return JSON.parse(result.content.find((item) => item.type === 'text').text);
}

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

try {
  const normal = await importXls(await arrayBuffer(fixtureInfo.files.normal));
  check(normal.sheets.length === 2 && normal.sheets[0].name === '客户表', 'unitMultipleSheets', normal.sheets.map((sheet) => sheet.name));
  check(normal.sheets[0].cells.D2 === '=$B$2*$C$2' && normal.sheets[0].cells.D3 === '=$B$3*$C$3', 'unitFormulas', [normal.sheets[0].cells.D2, normal.sheets[0].cells.D3]);
  check(normal.sheets[0].cells.J2 === '#DIV/0!' && normal.sheets[0].cells.J3 === '#N/A', 'unitErrorValues', [normal.sheets[0].cells.J2, normal.sheets[0].cells.J3]);
  check(normal.sheets[0].merges.includes('A5:B5'), 'unitMergedRange', normal.sheets[0].merges);
  check(normal.sheets[0].links.F2 === 'https://example.com/?a=1&b=2' && normal.sheets[0].links.F3 === 'mailto:test@example.com', 'unitSafeLinks', normal.sheets[0].links);
  const date1904 = await importXls(await arrayBuffer(fixtureInfo.files.date1904));
  check(date1904.sheets[0].date1904 && date1904.sheets[0].cells.H2 === 43830, 'unitDate1904', { date1904: date1904.sheets[0].date1904, H2: date1904.sheets[0].cells.H2 });
  const oversized = await importXls(await arrayBuffer(fixtureInfo.files.oversized));
  check(oversized.sheets[0].rows === 200 && oversized.sheets[0].cols === 20 && oversized.warnings.some((item) => item.includes('200 行 × 20 列')), 'unitRangeLimit', { rows: oversized.sheets[0].rows, cols: oversized.sheets[0].cols, warnings: oversized.warnings });
  const manySheets = { SheetNames: Array.from({ length: 21 }, (_, index) => `S${index + 1}`), Sheets: {} };
  manySheets.SheetNames.forEach((name) => { manySheets.Sheets[name] = XLSX.utils.aoa_to_sheet([[name]]); });
  const manySheetBuffer = XLSX.write(manySheets, { bookType: 'biff8', type: 'buffer' });
  const limitedSheets = await importXls(Uint8Array.from(manySheetBuffer).buffer);
  check(limitedSheets.sheets.length === 20 && limitedSheets.warnings.some((item) => item.includes('20 个工作表')), 'unitSheetLimit', { count: limitedSheets.sheets.length, warnings: limitedSheets.warnings });
  let sizeRejected = false;
  try { await importXls(new ArrayBuffer(25 * 1024 * 1024 + 1)); } catch (error) { sizeRejected = error.message.includes('25 MB'); }
  check(sizeRejected, 'unitFileSizeLimit');
  let invalidRejected = false;
  try { await importXls(new Uint8Array([1, 2, 3, 4]).buffer); } catch (error) { invalidRejected = error.message.includes('无法解析旧版 XLS'); }
  check(invalidRejected, 'unitInvalidFile');

  const poiStyling = await importXls(await arrayBuffer(poiFiles.styling));
  check(poiStyling.sheets[0].styles.A3?.fill === 'FFFF99', 'unitRealStyle', poiStyling.sheets[0].styles.A3);
  const poiComments = await importXls(await arrayBuffer(poiFiles.comments));
  check(poiComments.sheets[0].comments.B1?.includes('first cell'), 'unitRealComment', poiComments.sheets[0].comments.B1);
  const poiHyperlink = await importXls(await arrayBuffer(poiFiles.hyperlink));
  check(poiHyperlink.sheets[0].links.A5 === 'http://poi.apache.org/', 'unitRealHyperlink', poiHyperlink.sheets[0].links.A5);
  const poiFormula = await importXls(await arrayBuffer(poiFiles.formula));
  check(poiFormula.sheets[0].cells.A3 === '=CONCATENATE(A1,A2)', 'unitRealFormula', poiFormula.sheets[0].cells.A3);

  await connectCdp();
  await waitFor("document.querySelector('.home-page')");
  const mcpStatus = await evaluate('window.jianzuo.getMcpStatus()');
  client = new Client({ name: 'jianzuo-xls-test', version: '1.0.0' });
  const transport = new StreamableHTTPClientTransport(new URL(mcpStatus.url), { requestInit: { headers: { Authorization: `Bearer ${mcpStatus.token}` } } });
  await client.connect(transport);
  const tools = await client.listTools();
  const saveTool = tools.tools.find((tool) => tool.name === 'save_active');
  const formats = saveTool?.inputSchema?.properties?.format?.enum || [];
  check(['csv', 'tsv', 'html', 'xml', 'md', 'txt'].every((format) => formats.includes(format)), 'mcpExportFormats', formats);

  const originalHash = await hash(fixtureInfo.files.normal);
  await call('open_document', { path: fixtureInfo.files.normal });
  await waitFor("document.querySelector('.sheet-grid') && !document.querySelector('.sheet-loading')");
  let snapshot = await call('get_active_document');
  check(snapshot.type === 'sheet' && snapshot.sheets.length === 2 && snapshot.activeSheet === '客户表', 'openXls', { type: snapshot.type, count: snapshot.sheets.length, activeSheet: snapshot.activeSheet });
  check(snapshot.sheets[0].cells.D2 === '=$B$2*$C$2' && snapshot.sheets[0].cells.G2 === true && snapshot.sheets[0].cells.J2 === '#DIV/0!', 'xlsCellTypes', { D2: snapshot.sheets[0].cells.D2, G2: snapshot.sheets[0].cells.G2, J2: snapshot.sheets[0].cells.J2 });
  check(await uiCell(1, 3) === '25' && await uiCell(2, 3) === '24', 'xlsFormulaResults', [await uiCell(1, 3), await uiCell(2, 3)]);
  check(await rawFormula(1, 3) === '=$B$2*$C$2', 'xlsFormulaBar', await rawFormula(1, 3));
  check(await uiCell(1, 7) === '2024-01-01' && await uiCell(1, 8) === '12:00', 'xlsDateAndTime', [await uiCell(1, 7), await uiCell(1, 8)]);
  check(snapshot.sheets[0].merges.includes('A5:B5') && snapshot.sheets[0].links.F2.startsWith('https://'), 'xlsMergeAndLink', { merges: snapshot.sheets[0].merges, link: snapshot.sheets[0].links.F2 });
  check(await evaluate("document.querySelectorAll('[data-sheet-tab]').length === 2 && document.querySelector('[data-sheet-export-toggle]') && ['xlsx','csv','tsv','html','xml','pdf'].every((format) => document.querySelector(`[data-sheet-export=\"${format}\"]`))"), 'xlsExportMenu');

  const shot = await capturePage();
  if (shot) {
  const screenshotPath = path.join(artifacts, `${label}-xls.png`);
  await fs.writeFile(screenshotPath, Buffer.from(shot.data, 'base64'));
  screenshots.push(screenshotPath);
  }

  const csvPath = await collectExport('csv', 'sheet');
  const csv = await fs.readFile(csvPath, 'utf8');
  check(csv.charCodeAt(0) === 0xfeff && csv.includes('苹果,2,12.5,25') && csv.includes('香蕉,3,8,24') && !csv.includes('=$B$2'), 'exportCsvValues', csv.split('\r\n').slice(0, 4));
  const tsvPath = await collectExport('tsv', 'sheet');
  const tsv = await fs.readFile(tsvPath, 'utf8');
  check(tsv.charCodeAt(0) === 0xfeff && tsv.includes('苹果\t2\t12.5\t25') && tsv.includes('2024-01-01\t12:00'), 'exportTsvValues', tsv.split('\r\n').slice(0, 4));
  const htmlPath = await collectExport('html', 'sheet');
  const html = await fs.readFile(htmlPath, 'utf8');
  check(html.includes('<h2>客户表</h2>') && html.includes('<h2>汇总</h2>') && html.includes('苹果') && html.includes('25') && !html.includes('=$B$2'), 'exportHtmlSheets');
  const xmlPath = await collectExport('xml', 'sheet');
  const xml = await fs.readFile(xmlPath, 'utf8');
  check(xml.includes('Worksheet ss:Name="客户表"') && xml.includes('Worksheet ss:Name="汇总"') && xml.includes('ss:Type="String"') && xml.includes('苹果'), 'exportXmlSheets');

  await call('update_sheet', { cells: { C2: 13 } });
  const xlsxPath = await collectExport('xlsx', 'sheet');
  const xlsx = XLSX.read(await fs.readFile(xlsxPath), { type: 'buffer', cellFormula: true });
  check(xlsx.Sheets['客户表'].C2?.v === 13 && xlsx.Sheets['客户表'].D2?.f === '$B$2*$C$2', 'exportXlsxFormula', { C2: xlsx.Sheets['客户表'].C2, D2: xlsx.Sheets['客户表'].D2 });
  await call('open_document', { path: xlsxPath });
  await waitFor("document.querySelector('.sheet-grid') && document.querySelector('td[data-row=\"1\"][data-col=\"3\"]')?.textContent === '26'");
  check(await uiCell(1, 3) === '26' && await rawFormula(1, 3) === '=$B$2*$C$2', 'xlsxRoundtrip', { value: await uiCell(1, 3), formula: await rawFormula(1, 3) });
  check(await hash(fixtureInfo.files.normal) === originalHash, 'originalXlsUnchanged');

  await call('open_document', { path: fixtureInfo.files.date1904 });
  await waitFor("document.querySelector('.sheet-grid') && !document.querySelector('.sheet-loading')");
  snapshot = await call('get_active_document');
  details.date1904Debug = { date1904: snapshot.sheets[0].date1904, raw: snapshot.sheets[0].cells.H2, style: snapshot.sheets[0].styles.H2, displayed: await uiCell(1, 7) };
  check(snapshot.sheets[0].date1904 && await uiCell(1, 7) === '2024-01-01', 'date1904Display', details.date1904Debug);

  await call('open_document', { path: fixtureInfo.files.oversized });
  await waitFor("document.querySelector('.sheet-grid') && document.querySelector('.toast')?.textContent.includes('200 行 × 20 列')");
  snapshot = await call('get_active_document');
  check(snapshot.sheets[0].rows === 200 && snapshot.sheets[0].cols === 20, 'oversizedWarning', { rows: snapshot.sheets[0].rows, cols: snapshot.sheets[0].cols, toast: await evaluate("document.querySelector('.toast')?.textContent") });

  await call('open_document', { path: poiFiles.styling });
  await waitFor("document.querySelector('.sheet-grid') && !document.querySelector('.sheet-loading')");
  snapshot = await call('get_active_document');
  check(snapshot.sheets[0].styles.A3?.fill === 'FFFF99', 'realStyleSnapshot', snapshot.sheets[0].styles.A3);
  check(await evaluate("getComputedStyle(document.querySelector('td[data-row=\"2\"][data-col=\"0\"]')).backgroundColor === 'rgb(255, 255, 153)'"), 'realStyleRendered');

  await call('open_document', { path: poiFiles.comments });
  await waitFor("document.querySelector('.sheet-grid') && !document.querySelector('.sheet-loading')");
  snapshot = await call('get_active_document');
  check(snapshot.sheets[0].comments.B1?.includes('first cell'), 'realCommentSnapshot', snapshot.sheets[0].comments.B1);

  await call('open_document', { path: poiFiles.hyperlink });
  await waitFor("document.querySelector('.sheet-grid') && !document.querySelector('.sheet-loading')");
  snapshot = await call('get_active_document');
  check(snapshot.sheets[0].links.A5 === 'http://poi.apache.org/', 'realHyperlinkSnapshot', snapshot.sheets[0].links.A5);

  await call('open_document', { path: poiFiles.formula });
  await waitFor("document.querySelector('.sheet-grid') && !document.querySelector('.sheet-loading')");
  check(await rawFormula(2, 0) === '=CONCATENATE(A1,A2)' && await uiCell(2, 0) === 'replacemereplaceme', 'realFormulaEvaluation', { formula: await rawFormula(2, 0), value: await uiCell(2, 0) });

  await call('create_document', { type: 'writer', title: 'Markdown 导出验证' });
  await call('update_writer', { html: '<h1>导出标题</h1><p><strong>重点内容</strong></p><ul><li>第一项</li><li>第二项</li></ul>' });
  const mdPath = await collectExport('md', 'writer');
  const markdown = await fs.readFile(mdPath, 'utf8');
  check(markdown.includes('# 导出标题') && markdown.includes('**重点内容**') && /-\s+第一项/.test(markdown), 'exportWriterMarkdown', markdown);

  await call('create_document', { type: 'slides', title: '网页演示验证' });
  await call('update_slides', { slides: [{ title: '第一页', subtitle: '副标题', bullets: ['要点甲', '要点乙'], notes: '演讲备注', layout: 'content' }, { title: '第二页', bullets: ['结论'], layout: 'content' }] });
  const slideHtmlPath = await collectExport('html', 'slides');
  const slideHtml = await fs.readFile(slideHtmlPath, 'utf8');
  check((slideHtml.match(/class="slide-page"/g) || []).length === 2 && slideHtml.includes('第一页') && slideHtml.includes('第二页') && slideHtml.includes('要点甲'), 'exportSlidesHtml');
  const slideTxtPath = await collectExport('txt', 'slides');
  const slideTxt = await fs.readFile(slideTxtPath, 'utf8');
  check(slideTxt.includes('第 1 页') && slideTxt.includes('第一页') && slideTxt.includes('- 要点甲') && slideTxt.includes('备注：演讲备注') && slideTxt.includes('第 2 页'), 'exportSlidesText', slideTxt);

  check(exceptions.length === 0, 'noRuntimeErrors', exceptions);
  details.fixtureHashes = {
    normal: await hash(fixtureInfo.files.normal),
    date1904: await hash(fixtureInfo.files.date1904),
    oversized: await hash(fixtureInfo.files.oversized),
    poiFormula: await hash(poiFiles.formula),
    poiStyling: await hash(poiFiles.styling),
    poiComments: await hash(poiFiles.comments),
    poiHyperlink: await hash(poiFiles.hyperlink)
  };
} catch (error) {
  checks.failure = error.stack || error.message;
} finally {
  if (client) await client.close().catch(() => {});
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

const passed = Object.entries(checks).every(([name, value]) => name === 'failure' ? false : value === true);
const output = { label, passed, checks, details, exportedFiles, screenshots, exceptions, logs: logs.join('').slice(-4000) };
await fs.writeFile(path.join(artifacts, `${label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!passed) process.exitCode = 1;
