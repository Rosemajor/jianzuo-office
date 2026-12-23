import fs from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import PptxGenJS from 'pptxgenjs';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { CallToolResultSchema } from '@modelcontextprotocol/sdk/types.js';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/resilient-fetch.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

if (process.argv.includes('--scoped')) {
  await runScopedVerification();
} else {
const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const fixturePath = path.join(artifacts, 'pptx-compat-order-media-layout.pptx');
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const hash = (data) => crypto.createHash('sha256').update(data).digest('hex');
await fs.mkdir(artifacts, { recursive: true });

const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9Zl1sAAAAASUVORK5CYII=', 'base64');
const pptx = new PptxGenJS();
pptx.layout = 'LAYOUT_WIDE';
pptx.author = '简作 Office 兼容测试';
const first = pptx.addSlide();
first.background = { color: '173C34' };
first.addText('封面-A', { x: 0.8, y: 1.5, w: 8, h: 1, fontSize: 36, bold: true, color: 'F5F2E9' });
first.addText('封面副标题', { x: 0.8, y: 2.7, w: 6, h: 0.6, fontSize: 18, color: 'F5F2E9' });
const second = pptx.addSlide();
second.addText('内容-B', { x: 0.7, y: 0.5, w: 8, h: 0.8, fontSize: 30, bold: true });
second.addText([
  { text: '要点一', options: { bullet: true, breakLine: true } },
  { text: '要点二', options: { bullet: true, breakLine: true } }
], { x: 0.8, y: 1.6, w: 6, h: 1.8, fontSize: 18 });
second.addImage({ data: `data:image/png;base64,${png.toString('base64')}`, x: 8.1, y: 1.5, w: 3.8, h: 2.6 });
const third = pptx.addSlide();
third.background = { color: 'F6EDE3' };
third.addText('章节-C', { x: 0.8, y: 2.2, w: 10, h: 1, fontSize: 40, bold: true, color: '294D43' });
third.addNotes('章节 C 的演讲者备注');
const generated = await pptx.write({ outputType: 'nodebuffer' });
const fixtureZip = await JSZip.loadAsync(generated);
const presentationXml = await fixtureZip.file('ppt/presentation.xml').async('string');
const relationshipsXml = await fixtureZip.file('ppt/_rels/presentation.xml.rels').async('string');
const targets = new Map(Array.from(relationshipsXml.matchAll(/<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"[^>]*\/>/g), (match) => [match[1], match[2]]));
const entries = Array.from(presentationXml.match(/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/)[1].matchAll(/<p:sldId\b[^>]*\/>/g), (match) => match[0]);
const bySlide = new Map(entries.map((entry) => {
  const id = entry.match(/r:id="([^"]+)"/)[1];
  return [targets.get(id).match(/slide(\d+)\.xml$/)[1], entry];
}));
const reordered = [bySlide.get('3'), bySlide.get('1'), bySlide.get('2')].join('');
fixtureZip.file('ppt/presentation.xml', presentationXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${reordered}</p:sldIdLst>`));
await fs.writeFile(fixturePath, await fixtureZip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));

const targetsResponse = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`);
const target = targetsResponse.find((item) => item.type === 'page');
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
const mcpStatus = await evaluate('window.jianzuo.getMcpStatus()');
const client = new Client({ name: 'jianzuo-pptx-compat', version: '1.0.0' });
const transport = new StreamableHTTPClientTransport(new URL(mcpStatus.url), { requestInit: { headers: { Authorization: `Bearer ${mcpStatus.token}` } } });
await client.connect(transport);
const call = async (name, args = {}) => {
  const result = await client.request({ method: 'tools/call', params: { name, arguments: args } }, CallToolResultSchema);
  if (result.isError) throw new Error(result.content.map((item) => item.text).join(' '));
  return JSON.parse(result.content.find((item) => item.type === 'text').text);
};

async function packageInfo(filePath) {
  const zip = await JSZip.loadAsync(await fs.readFile(filePath));
  const presentation = await zip.file('ppt/presentation.xml').async('string');
  const rels = await zip.file('ppt/_rels/presentation.xml.rels').async('string');
  const relMap = new Map(Array.from(rels.matchAll(/<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"[^>]*\/>/g), (match) => [match[1], match[2]]));
  const order = Array.from(presentation.match(/<p:sldIdLst>([\s\S]*?)<\/p:sldIdLst>/)[1].matchAll(/<p:sldId\b[^>]*\/>/g), (match) => {
    const id = match[0].match(/r:id="([^"]+)"/)[1];
    const targetPath = relMap.get(id).replaceAll('\\', '/');
    return targetPath.startsWith('/') ? targetPath.slice(1) : targetPath.startsWith('ppt/') ? targetPath : `ppt/${targetPath}`;
  });
  const slideTitles = [];
  for (const slidePath of order) {
    const xml = await zip.file(slidePath).async('string');
    slideTitles.push(Array.from(xml.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g), (match) => match[1]).join('|'));
  }
  const layoutFiles = Object.keys(zip.files).filter((name) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(name)).sort();
  const mediaFiles = Object.keys(zip.files).filter((name) => name.startsWith('ppt/media/') && !zip.files[name].dir).sort();
  return {
    order,
    slideTitles,
    layouts: await Promise.all(layoutFiles.map(async (name) => ({ name, sha256: hash(await zip.file(name).async('nodebuffer')) }))),
    media: await Promise.all(mediaFiles.map(async (name) => ({ name, sha256: hash(await zip.file(name).async('nodebuffer')) })))
  };
}

const sourceInfo = await packageInfo(fixturePath);
let savedPath = '';
let savedInfo = null;
let importedTitles = [];
const checks = {};
try {
  await call('open_document', { path: fixturePath });
  await waitFor("document.querySelector('.slide-canvas') && !document.querySelector('.slide-stage .loading-note')");
  const imported = await evaluate(`({
    titles: Array.from(document.querySelectorAll('[data-slide-thumb] strong')).map((item) => item.textContent),
    imageCount: document.querySelectorAll('.slide-media-image').length,
    notes: document.querySelector('[data-slide-notes]')?.value || ''
  })`);
  importedTitles = imported.titles;
  checks.realSlideOrder = JSON.stringify(imported.titles) === JSON.stringify(['章节-C', '封面-A', '内容-B']);
  await evaluate("document.querySelector('[data-slide-thumb=\"2\"]').click()");
  await waitFor("document.querySelector('.slide-canvas')");
  const importedImage = await evaluate("document.querySelectorAll('.slide-media-image').length === 1");
  checks.commonImageImported = importedImage;
  checks.notesImported = imported.notes.includes('章节 C');
  await evaluate("document.querySelector('[data-slide-thumb=\"0\"]').click()");
  await waitFor("document.querySelector('.slide-canvas')");
  await evaluate(`(() => {
    const field = document.querySelector('[data-field="title"]');
    field.innerText = '章节-C-已编辑';
    field.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地'");
  savedPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').find((item) => item.type === 'slides' && item.name.includes('pptx-compat'))?.path || ''");
  if (!savedPath) throw new Error('未取得兼容测试保存路径');
  savedInfo = await packageInfo(savedPath);
  checks.savedRealOrder = savedInfo.order.join('|') === sourceInfo.order.join('|');
  checks.editedTitleSaved = savedInfo.slideTitles[0].includes('章节-C-已编辑');
  checks.layoutsPreserved = JSON.stringify(savedInfo.layouts) === JSON.stringify(sourceInfo.layouts);
  checks.mediaPreserved = JSON.stringify(savedInfo.media) === JSON.stringify(sourceInfo.media) && savedInfo.media.length > 0;
  checks.notesPreserved = await (async () => {
    const zip = await JSZip.loadAsync(await fs.readFile(savedPath));
    const notes = Object.keys(zip.files).filter((name) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(name));
    for (const name of notes) if ((await zip.file(name).async('string')).includes('章节 C 的演讲者备注')) return true;
    return false;
  })();
  await evaluate("document.querySelector('[data-slide-thumb=\"2\"]').click()");
  await waitFor("document.querySelector('.slide-canvas')");
  await evaluate(`(() => {
    const bullets = document.querySelector('[data-field="bullets"]');
    bullets.innerText = '要点一-已编辑\\n要点二';
    bullets.dispatchEvent(new Event('input', { bubbles: true }));
    const notes = document.querySelector('[data-slide-notes]');
    notes.value = '内容 B 的备注已编辑';
    notes.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await waitFor("document.querySelector('[data-save-status]')?.textContent === '有未保存的更改'");
  await evaluate("document.querySelector('[data-action=\"save\"]').click()");
  await waitFor("document.querySelector('[data-save-status]')?.textContent === '已保存到本地'");
  const editedPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]').find((item) => item.type === 'slides' && item.name.includes('pptx-compat'))?.path || ''");
  const editedZip = await JSZip.loadAsync(await fs.readFile(editedPath));
  checks.bulletEditSaved = (await editedZip.file('ppt/slides/slide2.xml').async('string')).includes('要点一-已编辑');
  checks.notesEditSaved = (await editedZip.file('ppt/notesSlides/notesSlide2.xml').async('string')).includes('内容 B 的备注已编辑');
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
const output = { label: process.argv[2] || 'pptx-compat', fixturePath, savedPath, sourceOrder: sourceInfo.order, importedOrder: importedTitles, checks, exceptions, passed };
await fs.writeFile(path.join(artifacts, `${output.label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!passed) process.exitCode = 1;
}

// Source-only, isolated headless regression for the three session-aware editors.
// Run: node scripts/verify-pptx-compat.mjs --scoped
async function runScopedVerification() {
  const { createServer } = await import('vite');
  const { spawn } = await import('node:child_process');
  const assert = (await import('node:assert/strict')).default;
  const root = path.resolve(import.meta.dirname, '..');
  const work = await fs.mkdtemp(path.join(root, 'test-artifacts', 'scoped-editors-'));
  const browserPath = process.env.HEADLESS_BROWSER || 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe';
  const server = await createServer({ root, configFile: false, optimizeDeps: { include: ['jszip', 'pptxgenjs', 'mammoth', 'docx', 'dompurify', 'pdfjs-dist', 'pdf-lib', 'turndown'] }, server: { host: '127.0.0.1', port: 0, watch: { ignored: ['**/test-artifacts/**', '**/release*/**'] } }, logLevel: 'error' });
  server.middlewares.use('/__scoped', (_req, res) => {
    res.setHeader('Content-Type', 'text/html');
    res.end('<!doctype html><html><head><link rel="stylesheet" href="/src/styles.css"></head><body><div id="app"></div></body></html>');
  });
  await server.listen();
  const url = `http://127.0.0.1:${server.httpServer.address().port}/__scoped`;
  const child = spawn(browserPath, ['--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check', '--remote-debugging-port=0', `--user-data-dir=${path.join(work, 'profile')}`, 'about:blank'], { stdio: ['ignore', 'ignore', 'pipe'] });
  let socket;
  const checks = [];
  try {
    const endpoint = await new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error('Headless browser startup timeout')), 30000);
      child.once('error', reject);
      child.stderr.on('data', (chunk) => {
        const match = chunk.toString().match(/DevTools listening on (ws:\/\/[^\s]+)/);
        if (match) { clearTimeout(timer); resolve(match[1]); }
      });
    });
    const port = new URL(endpoint).port;
    const targets = await loopbackJson(`http://127.0.0.1:${port}/json/list`);
    socket = new WebSocket(targets.find((target) => target.type === 'page').webSocketDebuggerUrl);
    await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
    let sequence = 0;
    const pending = new Map();
    let onLoad;
    socket.onmessage = ({ data }) => {
      const response = JSON.parse(data);
      if (response.method === 'Page.loadEventFired') onLoad?.();
      const request = pending.get(response.id);
      if (!request) return;
      pending.delete(response.id);
      if (response.error) request.reject(new Error(response.error.message));
      else request.resolve(response.result);
    };
    const send = (method, params) => new Promise((resolve, reject) => {
      const id = ++sequence;
      pending.set(id, { resolve, reject });
      socket.send(JSON.stringify({ id, method, params }));
    });
    await send('Page.enable');
    const loaded = new Promise((resolve) => { onLoad = resolve; });
    await send('Page.navigate', { url });
    await loaded;
    const evaluate = async (expression) => {
      const result = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true }).catch((error) => { throw new Error(`${error.message}: ${expression.slice(0, 300)}`); });
      if (result.exceptionDetails) throw new Error(result.exceptionDetails.exception?.description || result.exceptionDetails.text);
      return result.result.value;
    };
    await evaluate(`(async () => {
      window.mods = {
        slides: await import('/src/views/slides.js'),
        writer: await import('/src/views/writer.js'),
        pdf: await import('/src/views/pdf.js')
      };
      window.errors = [];
      window.addEventListener('unhandledrejection', (event) => errors.push(String(event.reason)));
      window.addEventListener('error', (event) => errors.push(event.message));
      console.error = (...args) => errors.push(args.map(String).join(' '));
      window.decode = (base64) => Uint8Array.from(atob(base64), (char) => char.charCodeAt(0)).buffer;
      window.saved = {};
      window.saveMode = 'ok';
      window.jianzuo = {
        saveFile: async ({ defaultPath }) => {
          if (saveMode === 'cancel') return null;
          if (saveMode === 'error') throw new Error('EXPECTED_SAVE_ERROR');
          if (saveMode === 'wait') return new Promise((resolve) => window.finishSave = () => resolve(defaultPath));
          return defaultPath;
        },
        writeFile: async (name, bytes) => { saved[name] = bytes; }
      };
      window.cleanup = null;
      window.adapter = null;
      window.changes = 0;
      window.saves = 0;
      window.jianzuoApp = {
        activeDoc: null,
        registerWorkspace: (_type, next) => { window.adapter = next; },
        documentChanged: () => { changes++; },
        documentSaved: () => { saves++; },
        rememberDocument: () => {},
        render: () => mount(jianzuoApp.activeDoc, true),
        navigate: () => { cleanup?.(); cleanup = null; jianzuoApp.activeDoc = null; document.querySelector('#app').innerHTML = ''; }
      };
      window.mount = (doc, preserve = false, session = null) => {
        cleanup?.(); cleanup = null;
        jianzuoApp.activeDoc = doc;
        const title = doc.type[0].toUpperCase() + doc.type.slice(1);
        const mod = mods[doc.type];
        if (session) mod['restore' + title + 'Session'](session);
        document.querySelector('#app').innerHTML = mod['render' + title](doc, { preserve });
        cleanup = mod['bind' + title]();
      };
      window.waitUntil = async (test) => {
        const until = performance.now() + 30000;
        while (!test()) {
          if (performance.now() > until) throw new Error('Browser condition timeout: ' + test + ' errors=' + JSON.stringify(errors) + ' stage=' + document.querySelector('[data-pdf-stage]')?.innerHTML.slice(0, 2000));
          await new Promise((resolve) => setTimeout(resolve, 20));
        }
      };
      window.ready = () => waitUntil(() => adapter?.ready());
      window.edit = (selector, html) => {
        const element = document.querySelector(selector);
        element.innerHTML = html;
        element.dispatchEvent(new Event('input', { bubbles: true }));
      };
    })()`);
    const open = async (type, bytes, name = 'fixture') => {
      const fileName = `${name}.${type === 'slides' ? 'pptx' : type === 'writer' ? 'docx' : 'pdf'}`;
      await evaluate(`mount({ id: crypto.randomUUID(), type: ${JSON.stringify(type)}, name: ${JSON.stringify(name)}, fileName: ${JSON.stringify(fileName)}, arrayBuffer: decode(${JSON.stringify(Buffer.from(bytes).toString('base64'))}) }); ready()`);
      assert.equal(await evaluate('adapter.loadError || null'), null);
    };
    const save = async () => {
      const result = await evaluate('adapter.save()');
      assert.ok(result, 'Explicit save returns path');
      return Buffer.from(await evaluate(`saved[${JSON.stringify(result)}]`), 'base64');
    };
    const image = await fs.readFile(path.join(root, 'assets', 'icon.png'));
    const pptx = new PptxGenJS();
    const page = pptx.addSlide();
    page.addText('Scoped title', { x: 1, y: 0.3, w: 8, h: 1, bold: true });
    page.addText([{ text: 'one', options: { breakLine: true, color: 'AABBCC' } }, { text: 'two', options: { breakLine: true, italic: true, color: '112233' } }], { x: 1, y: 2, w: 4, h: 2, fontSize: 18, bullet: true });
    page.addText('three', { x: 5, y: 2, w: 3, h: 2, fontSize: 24, bold: true });
    page.addImage({ data: `data:image/png;base64,${image.toString('base64')}`, x: 7, y: 4, w: 1, h: 1 });
    page.addNotes('preserve notes');
    const sourceBytes = await pptx.write({ outputType: 'nodebuffer' });
    const sourceZip = await JSZip.loadAsync(sourceBytes);
    for (const bullets of [['a', 'b', 'c', 'd', 'e', 'f'], ['only'], []]) {
      await open('slides', sourceBytes);
      await evaluate(`edit('[data-field="bullets"]', ${JSON.stringify(bullets.map((text) => `<p>${text}</p>`).join(''))})`);
      const exported = await save();
      const zip = await JSZip.loadAsync(exported);
      const xml = await zip.file('ppt/slides/slide1.xml').async('string');
      const shapes = [...xml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map((match) => match[0]);
      const actual = shapes.slice(1).flatMap((shape) => [...shape.matchAll(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)].map((match) => match[1]).filter(Boolean));
      assert.deepEqual(actual, bullets, 'All bullets survive preserved XML export');
      for (const shape of shapes) assert.match(shape, /<a:p[ >]/, 'Empty text bodies remain schema-valid');
      for (const name of Object.keys(sourceZip.files)) {
        if (sourceZip.files[name].dir || ['ppt/slides/slide1.xml', 'ppt/presentation.xml'].includes(name)) continue;
        assert.deepEqual(await zip.file(name).async('nodebuffer'), await sourceZip.file(name).async('nodebuffer'), name);
      }
      if (bullets.length > 3) assert.ok(xml.includes('AABBCC') && xml.includes('112233'), 'Original paragraph styles retained');
      await open('slides', exported, 'reopened');
      assert.deepEqual(await evaluate('adapter.snapshot().slides[0].bullets'), bullets);
      assert.equal(await evaluate('mods.slides.captureSlidesSession().slides[0].source.bodyShapes.length'), 2);
      checks.push(`PPTX ${bullets.length} bullets: XML, styles/resources, reopen`);
    }
    await open('slides', sourceBytes);
    const slidesSession = await evaluate(`(() => {
      window.slidesDoc = jianzuoApp.activeDoc;
      edit('[data-field="bullets"]', '<p>draft one</p><p>draft two</p><p>draft three</p><p>draft four</p>');
      window.slidesSession = structuredClone(mods.slides.captureSlidesSession());
      mount({ id: 'slides-b', type: 'slides', name: 'Other' });
      mount(slidesDoc, true, slidesSession);
      return { source: mods.slides.captureSlidesSession().slides[0].source, bytes: mods.slides.captureSlidesSession().originalBuffer.byteLength, fields: mods.slides.captureSlidesSession().slides[0].editedFields };
    })()`);
    assert.equal(slidesSession.source.bodyShapes.length, 2);
    assert.equal(slidesSession.bytes, sourceBytes.byteLength);
    assert.ok(slidesSession.fields.includes('bullets'));
    await open('slides', await save(), 'session-reopened');
    assert.equal(await evaluate('adapter.snapshot().slides[0].bullets.length'), 4);
    checks.push('Slides cloned draft retains original bytes, source mapping and edited fields');
    const { Document, Packer, Paragraph, TextRun, ImageRun, Header, Footer } = await import('docx');
    const docx = await Packer.toBuffer(new Document({ sections: [{
      headers: { default: new Header({ children: [new Paragraph({ children: [new TextRun('header'), new ImageRun({ type: 'png', data: image, transformation: { width: 87, height: 31 } })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ children: [new TextRun('footer'), new ImageRun({ type: 'png', data: image, transformation: { width: 21, height: 45 } })] })] }) },
      children: [new Paragraph('body')]
    }] }));
    await open('writer', docx);
    const images = await evaluate(`(() => { const m = mods.writer.captureWriterSession().sectionMetadata; return [m.headers.default, m.footers.default].map((story) => story.flatMap((p) => p.runs).find((r) => r.image)).map(({ width, height, mime }) => ({ width, height, mime })); })()`);
    assert.deepEqual(images, [{ width: 87, height: 31, mime: 'image/png' }, { width: 21, height: 45, mime: 'image/png' }]);
    await evaluate(`edit('[data-writer-editor]', '<p>body</p><p>structural edit</p>')`);
    const rebuilt = await save();
    const rebuiltZip = await JSZip.loadAsync(rebuilt);
    assert.match(await rebuiltZip.file('word/header1.xml').async('string'), /cx="828675" cy="295275"/);
    assert.match(await rebuiltZip.file('word/footer1.xml').async('string'), /cx="200025" cy="428625"/);
    await open('writer', rebuilt, 'reopened');
    assert.ok(await evaluate(`mods.writer.captureWriterSession().sectionMetadata.headers.default.some((p) => p.runs.some((r) => r.image))`));
    checks.push('DOCX r:embed header/footer images and original dimensions survive rebuild/reopen');

    await evaluate(`(() => {
      edit('[data-writer-editor]', '<p>history A</p>');
      window.writerA = jianzuoApp.activeDoc;
      window.sessionA = structuredClone(mods.writer.captureWriterSession());
      mount({ id: 'writer-b', type: 'writer', name: 'B' });
      edit('[data-writer-editor]', '<p>history B</p>');
      mount(writerA, true, sessionA);
      document.querySelector('[data-command="undo"]').click();
    })()`);
    assert.ok((await evaluate(`document.querySelector('[data-writer-editor]').innerText`)).includes('structural edit'));
    await evaluate(`document.querySelector('[data-writer-editor]').innerHTML = '<p><em>raw HTML capture</em></p>'; window.sessionA = structuredClone(mods.writer.captureWriterSession()); mount({ id: 'b', type: 'writer' }); mount(writerA, true, sessionA)`);
    assert.equal(await evaluate(`document.querySelector('[data-writer-editor]').innerHTML`), '<p><em>raw HTML capture</em></p>');
    checks.push('Writer actual innerHTML, independent undo and structured-clone session restore');

    const { PDFDocument } = await import('pdf-lib');
    const pdf = await PDFDocument.create();
    for (let index = 0; index < 12; index++) pdf.addPage(index % 2 ? [420, 580] : [300, 200]);
    const pdfBytes = await pdf.save();
    await open('pdf', pdfBytes);
    await evaluate(`waitUntil(() => document.querySelector('[data-pdf-page="2"] canvas')?.height > 0)`);
    assert.ok(await evaluate(`Array.from(document.querySelectorAll('[data-pdf-page]')).every((page) => !page.classList.contains('pdf-page-error') && page.style.top.endsWith('px'))`));
    await evaluate(`(() => { const input = document.querySelector('[data-page-input]'); input.value = '5'; input.dispatchEvent(new Event('change')); document.querySelector('[data-zoom-in]').click(); })(); waitUntil(() => document.querySelector('[data-pdf-page="5"] canvas')?.width > 0)`);
    await evaluate(`document.querySelector('[data-rotate]').click(); waitUntil(() => document.querySelector('[data-pdf-page="5"] canvas')?.width > 0)`);
    const pdfSession = await evaluate(`(() => { window.pdfDoc = jianzuoApp.activeDoc; window.pdfSession = structuredClone(mods.pdf.capturePdfSession()); return { keys: Object.keys(pdfSession), page: pdfSession.currentPage, zoom: pdfSession.zoom, rotation: pdfSession.rotation }; })()`);
    assert.equal(pdfSession.page, 5);
    assert.equal(pdfSession.zoom, 125);
    assert.equal(pdfSession.rotation, 90);
    assert.ok(!pdfSession.keys.includes('pdf') && !pdfSession.keys.includes('renderedPages'));
    await evaluate(`mount({ id: 'pdf-b', type: 'pdf', name: 'B' }); mount(pdfDoc, true, pdfSession); ready()`);
    await evaluate(`waitUntil(() => document.querySelector('[data-pdf-page="5"] canvas')?.width > 0)`);
    assert.equal(await evaluate('adapter.snapshot().currentPage'), 5);
    assert.equal(await evaluate('adapter.snapshot().rotation'), 90);
    await save();
    checks.push('Mixed-size PDF offsets; bytes-only session; page/zoom/rotation restore and save');

    for (const [type, bytes] of [['writer', docx], ['slides', sourceBytes], ['pdf', pdfBytes]]) {
      await open(type, bytes);
      await evaluate(`saveMode = 'cancel'`);
      assert.equal(await evaluate('adapter.save()'), null);
      await evaluate(`saveMode = 'error'`);
      assert.equal(await evaluate(`adapter.save().then(() => false, (error) => error.message === 'EXPECTED_SAVE_ERROR')`), true);
      await evaluate(`saveMode = 'wait'; window.pendingSave = adapter.save(); waitUntil(() => Boolean(window.finishSave))`);
      await evaluate(`mount({ id: 'other', type: ${JSON.stringify(type)}, name: 'Other document' }); window.savedCount = saves; finishSave(); finishSave = null; pendingSave`);
      assert.equal(await evaluate('adapter.snapshot().name'), 'Other document');
      assert.equal(await evaluate('saves'), await evaluate('savedCount'));
      await evaluate(`saveMode = 'ok'`);
      await evaluate(`(() => { mount({ id: 'obsolete', type: ${JSON.stringify(type)}, name: 'Obsolete', fileName: ${JSON.stringify(type === 'writer' ? 'old.docx' : type === 'slides' ? 'old.pptx' : 'old.pdf')}, arrayBuffer: decode(${JSON.stringify(Buffer.from(bytes).toString('base64'))}) }); mount({ id: 'fresh', type: ${JSON.stringify(type)}, name: 'Fresh' }); })()`);
      // A render in a subsequent task catches obsolete imports that resume after navigation.
      await evaluate(`new Promise((resolve) => setTimeout(resolve, 300));`);
      assert.equal(await evaluate('adapter.snapshot().name'), 'Fresh');
      checks.push(`${type}: save cancellation/error propagation, delayed save/load tab isolation`);
    }
    assert.deepEqual(await evaluate('errors'), []);
    for (const type of ['writer', 'slides', 'pdf']) {
      const extension = type === 'writer' ? 'docx' : type === 'slides' ? 'pptx' : 'pdf';
      await evaluate(`mount({ id: 'bad', type: ${JSON.stringify(type)}, name: 'Broken', fileName: 'broken.${extension}', arrayBuffer: decode('AA==') }); ready()`);
      assert.ok(await evaluate('adapter.loadError'), `${type} exposes parse failure`);
      assert.equal(await evaluate('adapter.save().then(() => false, () => true)'), true);
      await evaluate('errors.length = 0');
      checks.push(`${type}: parse failure is exposed and explicit save rejects`);
    }
    assert.ok(await evaluate('changes > 0 && saves > 0'));
    console.log(JSON.stringify({ passed: true, checks }, null, 2));
  } finally {
    if (socket?.readyState === WebSocket.OPEN) socket.send(JSON.stringify({ id: 999999, method: 'Browser.close' }));
    await new Promise((resolve) => {
      if (child.exitCode !== null) { resolve(); return; }
      const timer = setTimeout(() => { child.kill(); resolve(); }, 3000);
      child.once('exit', () => { clearTimeout(timer); resolve(); });
    });
    socket?.close();
    await server.close();
    // The disposable profile is deliberately retained only in test-artifacts, never user data.
  }
}
