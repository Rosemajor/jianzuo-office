import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { spawn } from 'node:child_process';
import { pathToFileURL } from 'node:url';
import { build } from 'vite';
import PptxGenJS from 'pptxgenjs';
import { PDFDocument } from 'pdf-lib';


// Run with: node scripts/run-reliability.mjs
// No release build, existing tests, user profile or external AI service is used.
const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
await fs.access(artifacts);
const runDir = await fs.mkdtemp(path.join(artifacts, 'v16-reliability-'));
await fs.mkdir(path.join(runDir, 'profile'));
const summary = { status: 'running', runDir, startedAt: new Date().toISOString(), node: process.version, checks: [], phases: [], limitations: ['Current source only; installer/release build is outside this verifier.', 'AI transport is IPC-mocked, not a live-model quality test.', 'TXT history reopening is tested after closing its tab; process persistence is verified through recovery drafts, not persistent session-only history.'] };

const writeSummary = () => fs.writeFile(path.join(runDir, 'results.json'), JSON.stringify(summary, null, 2));
console.log(`隔离验证目录: ${runDir}`);

async function sourceFiles(directory) {
  const found = [];
  for (const entry of await fs.readdir(directory, { withFileTypes: true })) {
    const file = path.join(directory, entry.name);
    if (entry.isDirectory()) found.push(...await sourceFiles(file));
    else if (/\.(?:js|cjs|css)$/.test(entry.name)) found.push(file);
  }
  return found;
}
async function fingerprint(files) {
  return Object.fromEntries(await Promise.all(files.map(async (file) => [path.relative(root, file), createHash('sha256').update(await fs.readFile(file)).digest('hex')])));
}
async function check(name, callback) {
  try { const detail = await callback(); summary.checks.push({ name, status: 'passed', detail }); }
  catch (error) { summary.checks.push({ name, status: 'failed', error: error.stack }); }
}

try {
  const tracked = [...await sourceFiles(path.join(root, 'src')), ...await sourceFiles(path.join(root, 'electron')), path.join(root, 'package.json'), path.join(root, 'vite.config.js')];
  summary.sourceBefore = await fingerprint(tracked);
  const dependencies = new Set();
  for (const file of tracked.filter((file) => file.includes(`${path.sep}src${path.sep}`) && file.endsWith('.js'))) {
    const source = await fs.readFile(file, 'utf8');
    for (const match of source.matchAll(/(?:from\s*|import\s*\()\s*['"]([^'"]+)['"]/g)) {
      if (!/^[./]/.test(match[1]) && !match[1].includes('?')) dependencies.add(match[1]);
    }
  }
  // Explicit optimization avoids stale dependency hashes/reload races during preflight.
  // 本机 Mihomo TUN 会重置 Chromium 到回环 HTTP 的连接，因此这里改为构建产物 + file:// 加载，
  // 和 CDP 套件走同一条路径；构建失败同样会挡住 Electron 启动。
  await build({ root, cacheDir: path.join(runDir, 'vite-cache'), logLevel: 'error', build: { outDir: path.join(root, 'dist'), emptyOutDir: true } });
  // Do not start Electron while cooperating product work has missing capture/restore imports.
  const missing = [];
  for (const [file, suffix] of Object.entries({ writer: 'Writer', sheet: 'Sheet', slides: 'Slides', pdf: 'Pdf', markdown: 'Markdown' })) {
    const source = await fs.readFile(path.join(root, 'src/views', `${file}.js`), 'utf8');
    for (const method of [`capture${suffix}Session`, `restore${suffix}Session`]) {
      if (!new RegExp(`export\\s+(?:async\\s+)?function\\s+${method}\\b`).test(source)) missing.push(method);
    }
  }
  const main = await fs.readFile(path.join(root, 'src/main.js'), 'utf8');
  for (const method of ['newDocument', 'activateDocument', 'documentRevision', 'waitForActiveDocument', 'flushDrafts', 'saveCurrent', 'closeDocument', 'captureWorkspaceCheckpoint', 'restoreWorkspaceCheckpoint']) {
    if (!main.slice(main.indexOf('window.jianzuoApp =')).includes(method)) missing.push(`app.${method}`);
  }
  const ai = await fs.readFile(path.join(root, 'src/views/ai-assistant.js'), 'utf8');
  for (const selector of ['data-ai-apply', 'data-ai-undo']) if (!ai.includes(selector)) missing.push(selector);
  if (missing.length) {
    summary.status = 'blocked';
    summary.readiness = { ready: false, missing };
    process.exitCode = 2;
  } else {
    summary.readiness = { ready: true };
    await check('node.formula-error-propagation', async () => {
      const { evaluateFormula } = await import(pathToFileURL(path.join(root, 'src/lib/formula.js')).href);
      const raw = { A1: '=1/0', A2: 2, B1: '=SUM(A1:A2)' };
      const cell = (ref) => raw[ref] ?? '';
      const failing = ['=SUM(1,1/0)', '=AVERAGE(1,1/0)', '=MIN(1,1/0)', '=MAX(1,1/0)'];
      for (const formula of failing) assert.throws(() => evaluateFormula(formula, cell), /除数|除以零|division|zero/i, formula);
      assert.equal(evaluateFormula('=IFERROR(SUM(A1:A2),99)', cell), 2);
      assert.equal(evaluateFormula('=ISERROR(SUM(1,1/0))', cell), 1);
      assert.equal(evaluateFormula('=SUM(A2,3)', cell), 5);
      for (const formula of ['=IF(TRUE,7,A1)', '=IF(FALSE,A1,7)', '=IFERROR(7,A1)']) assert.equal(evaluateFormula(formula, () => { throw new Error('Unselected branch evaluated'); }), 7);
      return { propagatedErrors: failing.length, lazyBranches: 3 };
    });
    const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=';
    await fs.writeFile(path.join(runDir, 'fixture.png'), Buffer.from(png, 'base64'));
    const pdf = await PDFDocument.create();
    pdf.addPage([300, 200]).drawText('V16 PAGE ONE');
    pdf.addPage([300, 400]).drawText('V16 PAGE TWO');
    await fs.writeFile(path.join(runDir, 'mixed-size.pdf'), await pdf.save());
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    const slide = pptx.addSlide();
    slide.addText('V16 RELIABILITY TITLE', { x: 1, y: 1, w: 8, h: 1, fontSize: 28 });
    slide.addText('FIRST ITEM', { x: 1, y: 3, w: 8, h: 1, fontSize: 20 });
    slide.addText('SECOND ITEM', { x: 1, y: 4, w: 8, h: 1, fontSize: 20 });
    slide.addImage({ data: `image/png;base64,${png}`, x: 10, y: 1, w: 1, h: 1 });
    await fs.writeFile(path.join(runDir, 'bullets.pptx'), await pptx.write({ outputType: 'nodebuffer' }));
    const url = pathToFileURL(path.join(root, 'dist', 'index.html')).href;
    summary.url = url;
    const electron = path.join(root, 'node_modules/electron/dist', process.platform === 'win32' ? 'electron.exe' : 'electron');
    await fs.access(electron);
    for (const phase of ['core', 'restore', 'discard', 'clean']) {
      if (phase !== 'core') {
        try { await fs.access(path.join(runDir, 'restart-manifest.json')); }
        catch { summary.phases.push({ phase, status: 'blocked', error: 'Core phase did not write a restart manifest' }); break; }
      }
      const env = { ...process.env, JIANZUO_TEST: '1', JIANZUO_TEST_HIDDEN: '1', JIANZUO_VERIFY_PHASE: phase, JIANZUO_VERIFY_DIR: runDir, JIANZUO_VERIFY_URL: url };
      delete env.ELECTRON_RUN_AS_NODE;
      const child = spawn(electron, [path.join(root, 'scripts/verify-reliability-hidden.cjs')], { cwd: root, env, windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
      let stdout = '', stderr = '', timedOut = false;
      child.stdout.on('data', (chunk) => { stdout += chunk; process.stdout.write(chunk); });
      child.stderr.on('data', (chunk) => { stderr += chunk; });
      const timer = setTimeout(() => { timedOut = true; child.kill(); }, 240000);
      const exit = await new Promise((resolve) => {
        child.once('error', (error) => resolve({ code: null, error: error.message }));
        child.once('close', (code, signal) => resolve({ code, signal }));
      });
      clearTimeout(timer);
      await fs.writeFile(path.join(runDir, `${phase}.stdout.log`), stdout);
      await fs.writeFile(path.join(runDir, `${phase}.stderr.log`), stderr);
      let report;
      try { report = JSON.parse(await fs.readFile(path.join(runDir, `${phase}.json`), 'utf8')); }
      catch (error) { report = { status: 'failed', error: `Missing/invalid phase report: ${error.message}` }; }
      summary.phases.push({ phase, pid: child.pid, ...exit, timedOut, ...report });
      await writeSummary();
      if (timedOut || !report.completed) break;
    }
    summary.sourceAfter = await fingerprint(tracked);
    await check('source-stable-during-run', () => assert.deepEqual(summary.sourceAfter, summary.sourceBefore, 'Product source changed during verification; rerun after integration settles'));
    await check('real-process-restart-same-profile-origin', () => {
      assert.equal(summary.phases.length, 4);
      assert.equal(new Set(summary.phases.map((phase) => phase.pid)).size, 4);
      for (const phase of summary.phases) {
        assert.equal(phase.profile, path.join(runDir, 'profile'));
        assert.equal(phase.url, url);
        assert.equal(phase.windowVisible, false);
        assert.equal(phase.timedOut, false);
      }
    });
    summary.status = summary.checks.every((item) => item.status === 'passed') && summary.phases.length === 4 && summary.phases.every((phase) => phase.status === 'passed' && phase.code === 0) ? 'passed' : 'failed';
    if (summary.status !== 'passed') process.exitCode = 1;
  }
} catch (error) {
  summary.status = 'failed';
  summary.error = error.stack;
  process.exitCode = 1;
} finally {

  summary.finishedAt = new Date().toISOString();
  await writeSummary();
  console.log(`验证状态: ${summary.status}; 报告: ${path.join(runDir, 'results.json')}`);
}
