import fs from 'node:fs/promises';
import path from 'node:path';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType, ImageRun, Header, Footer, PageNumber } from 'docx';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { CallToolResultSchema } from '@modelcontextprotocol/sdk/types.js';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/resilient-fetch.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const fixturePath = path.join(artifacts, 'docx-compat-structures.docx');
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
await fs.mkdir(artifacts, { recursive: true });
const png = await fs.readFile(path.join(root, 'assets', 'icon.png'));
const fixture = new Document({
  creator: '简作 Office 兼容测试',
  title: 'DOCX 结构往返语料',
  sections: [{
    properties: {
      page: { size: { width: 12240, height: 15840 }, margin: { top: 720, right: 1080, bottom: 900, left: 1080, header: 360, footer: 360 } }
    },
    headers: { default: new Header({ children: [new Paragraph({ children: [new TextRun({ text: '兼容页眉', bold: true })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun('第 '), new TextRun({ children: [PageNumber.CURRENT] }), new TextRun(' 页')] })] }) },
    children: [
      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('往返标题')] }),
      new Paragraph({ children: [new TextRun('普通正文'), new TextRun({ text: '加粗内容', bold: true })] }),
      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun('列表章节')] }),
      new Paragraph({ text: '无序项目', bullet: { level: 0 } }),
      new Paragraph({ text: '编号项目', numbering: { reference: 'compat-list', level: 0 } }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({ children: [new TableCell({ width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph('表头甲')] }), new TableCell({ width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph('表头乙')] })] }),
          new TableRow({ children: [new TableCell({ children: [new Paragraph('单元格甲')] }), new TableCell({ children: [new Paragraph('单元格乙')] })] })
        ]
      }),
      new Paragraph({ children: [new ImageRun({ data: png, transformation: { width: 24, height: 24 } })] })
    ]
  }],
  numbering: { config: [{ reference: 'compat-list', levels: [{ level: 0, format: 'decimal', text: '%1.', alignment: AlignmentType.LEFT }] }] }
});
await fs.writeFile(fixturePath, await Packer.toBuffer(fixture));

async function packageInfo(filePath) {
  const zip = await JSZip.loadAsync(await fs.readFile(filePath));
  const document = await zip.file('word/document.xml').async('string');
  const section = document.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/)?.[0] || '';
  const size = section.match(/<w:pgSz\b[^>]*\/>/)?.[0] || '';
  const margins = section.match(/<w:pgMar\b[^>]*\/>/)?.[0] || '';
  const headerFiles = Object.keys(zip.files).filter((name) => /^word\/header\d+\.xml$/.test(name));
  const footerFiles = Object.keys(zip.files).filter((name) => /^word\/footer\d+\.xml$/.test(name));
  const headerText = (await Promise.all(headerFiles.map((name) => zip.file(name).async('string')))).join('');
  const footerText = (await Promise.all(footerFiles.map((name) => zip.file(name).async('string')))).join('');
  return {
    pageSize: size,
    margins,
    headerText,
    footerText,
    headerCount: headerFiles.length,
    footerCount: footerFiles.length,
    document,
    imageCount: Object.keys(zip.files).filter((name) => name.startsWith('word/media/') && !zip.files[name].dir).length
  };
}
const source = await packageInfo(fixturePath);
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
await send('Runtime.enable');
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
const waitForSave = async () => {
  const started = Date.now();
  while (Date.now() - started < 30000) {
    const snapshot = await evaluate("({ status: document.querySelector('[data-save-status]')?.textContent, busy: window.jianzuoApp.isBusy, toast: Array.from(document.querySelectorAll('.toast')).at(-1)?.textContent || '' })");
    if (snapshot.toast.includes('失败')) throw new Error(snapshot.toast);
    if (snapshot.status === '已保存到本地' && !snapshot.busy) return;
    await sleep(120);
  }
  throw new Error('DOCX 保存超时');
};
const mcpStatus = await evaluate('window.jianzuo.getMcpStatus()');
const client = new Client({ name: 'jianzuo-docx-compat', version: '1.0.0' });
const transport = new StreamableHTTPClientTransport(new URL(mcpStatus.url), { requestInit: { headers: { Authorization: `Bearer ${mcpStatus.token}` } } });
await client.connect(transport);
const call = async (name, args = {}) => {
  const result = await client.request({ method: 'tools/call', params: { name, arguments: args } }, CallToolResultSchema);
  if (result.isError) throw new Error(result.content.map((item) => item.text).join(' '));
  return JSON.parse(result.content.find((item) => item.type === 'text').text);
};
const checks = {};
let preservedPath = '';
let rebuiltPath = '';
try {
  await call('open_document', { path: fixturePath });
  await waitFor("document.querySelector('[data-writer-editor]') && !document.querySelector('[data-writer-editor]').classList.contains('is-loading')");
  const imported = await evaluate(`({
    heading: document.querySelector('[data-writer-editor] h1')?.textContent || '',
    lists: document.querySelectorAll('[data-writer-editor] ul, [data-writer-editor] ol').length,
    table: document.querySelectorAll('[data-writer-editor] table').length,
    image: document.querySelectorAll('[data-writer-editor] img').length
  })`);
  checks.structuresImported = imported.heading === '往返标题' && imported.lists === 2 && imported.table === 1 && imported.image === 1;
  await evaluate(`(() => {
    const heading = document.querySelector('[data-writer-editor] h1');
    heading.textContent = '往返标题-已编辑';
    heading.dispatchEvent(new Event('input', { bubbles: true }));
    const strong = document.querySelector('[data-writer-editor] p strong');
    strong.textContent = '加粗内容已改';
    strong.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitForSave();
  preservedPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').find((item) => item.type === 'writer' && item.name.includes('docx-compat'))?.path || ''");
  const preserved = await packageInfo(preservedPath);
  checks.textEditPreserved = preserved.document.includes('往返标题-已编辑');
  checks.inlineEditPreserved = preserved.document.includes('普通正文') && preserved.document.includes('加粗内容已改');
  checks.pageSettingsPreserved = preserved.pageSize === source.pageSize && preserved.margins === source.margins;
  checks.headerPreserved = preserved.headerText.includes('兼容页眉');
  checks.footerPageFieldPreserved = preserved.footerText.includes('PAGE') && preserved.footerText.includes('第 ');
  checks.bodyMediaPreserved = preserved.imageCount === source.imageCount && preserved.document.includes('单元格甲');

  await evaluate(`(() => {
    const editor = document.querySelector('[data-writer-editor]');
    const paragraph = document.createElement('p');
    paragraph.textContent = '新增段落';
    editor.append(paragraph);
    editor.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await waitFor("document.querySelector('[data-save-status]')?.textContent === '有未保存的更改'");
  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitForSave();
  rebuiltPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').find((item) => item.type === 'writer' && item.name.includes('docx-compat'))?.path || ''");
  const rebuilt = await packageInfo(rebuiltPath);
  checks.structuralEditSaved = rebuilt.document.includes('新增段落') && rebuilt.document.includes('往返标题-已编辑');
  checks.rebuildPageSettingsPreserved = rebuilt.pageSize === source.pageSize && rebuilt.margins === source.margins;
  checks.rebuildHeaderPreserved = rebuilt.headerText.includes('兼容页眉');
  checks.rebuildFooterPageFieldPreserved = rebuilt.footerText.includes('PAGE') && rebuilt.footerText.includes('第 ');
  checks.rebuildBodyMediaPreserved = rebuilt.imageCount > 0 && rebuilt.document.includes('单元格甲');
  await call('open_document', { path: rebuiltPath });
  await waitFor("document.querySelector('[data-writer-editor]') && !document.querySelector('[data-writer-editor]').classList.contains('is-loading')");
  checks.savedFileReopened = await evaluate("document.querySelector('[data-writer-editor]').innerText.includes('新增段落') && document.querySelector('[data-writer-editor]').innerText.includes('往返标题-已编辑')");
} finally {
  await client.close();
  socket.close();
  const info = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/version`);
  const browserSocket = new WebSocket(info.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
  browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
  await sleep(400);
  browserSocket.close();
}
const passed = Object.values(checks).every(Boolean) && exceptions.length === 0;
const output = { label: process.argv[2] || 'docx-compat', fixturePath, preservedPath, rebuiltPath, source: { pageSize: source.pageSize, margins: source.margins, headerCount: source.headerCount, footerCount: source.footerCount, imageCount: source.imageCount }, checks, exceptions, passed };
await fs.writeFile(path.join(artifacts, `${output.label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!passed) process.exitCode = 1;
