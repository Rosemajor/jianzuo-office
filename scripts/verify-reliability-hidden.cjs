const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const fs = require('node:fs/promises');
const path = require('node:path');
const assert = require('node:assert/strict');

// Bootstrap only through run-reliability.mjs. Real file IPC stays intact; only AI is mocked.
const runDir = process.env.JIANZUO_VERIFY_DIR;
const url = process.env.JIANZUO_VERIFY_URL;
const phase = process.env.JIANZUO_VERIFY_PHASE;
const artifactRoot = path.resolve(__dirname, '../test-artifacts');
const expectedEntry = path.resolve(__dirname, '../dist/index.html');
const entryHost = url && !url.startsWith('file://') ? new URL(url).host : '';
function entryMatches(target) {
  if (!target || !target.startsWith('file://')) return false;
  try {
    const parsed = new URL(target);
    const diskPath = decodeURIComponent(parsed.pathname).replace(/^[/\\]+(?=[A-Za-z]:)/, '');
    return path.resolve(diskPath) === expectedEntry;
  } catch {
    return false;
  }
}
if (process.env.JIANZUO_TEST !== '1' || !runDir || path.dirname(path.resolve(runDir)) !== artifactRoot || !path.basename(runDir).startsWith('v16-reliability-') || !entryMatches(url) || !['core', 'restore', 'discard', 'clean'].includes(phase)) throw new Error('Refusing non-isolated verifier environment');
app.setPath('userData', path.join(runDir, 'profile'));
app.setPath('temp', runDir);
app.setPath('crashDumps', path.join(runDir, 'profile'));
app.setAppLogsPath(runDir);
BrowserWindow.prototype.show = function () {};
BrowserWindow.prototype.showInactive = function () {};
const loadURL = BrowserWindow.prototype.loadURL;
BrowserWindow.prototype.loadURL = function () { return loadURL.call(this, url); };
dialog.showOpenDialog = async () => { throw new Error('Unexpected native open dialog in isolated test'); };
dialog.showSaveDialog = async () => { throw new Error('JIANZUO_TEST save path was not used'); };
shell.openExternal = async () => { throw new Error('External browser launch forbidden in verifier'); };

const report = { phase, pid: process.pid, profile: app.getPath('userData'), url, status: 'running', checks: [], errors: [], expectedErrors: [], screenshots: [], aiRequests: 0 };
const expectedMissing = (message) => /v16-expected-missing\.md/.test(message) && /ENOENT|no such file/i.test(message);
function recordError(kind, message) {
  const item = { kind, message: String(message) };
  (expectedMissing(item.message) ? report.expectedErrors : report.errors).push(item);
}
const consoleError = console.error;
console.error = (...args) => { recordError('main-console', args.map((item) => item?.stack || String(item)).join(' ')); consoleError(...args); };
process.on('unhandledRejection', (error) => recordError('main-unhandled-rejection', error?.stack || error));
let executed = false;
app.on('browser-window-created', (_event, win) => {
  win.webContents.setBackgroundThrottling(false);
  win.webContents.setWindowOpenHandler(() => { recordError('window-open', 'Unexpected extra window'); return { action: 'deny' }; });
  win.webContents.session.webRequest.onBeforeRequest((details, callback) => {
    const remote = /^https?:|^wss?:/i.test(details.url);
    // file:// 入口没有 origin host，因此任何远端请求都不该发生。
    const allowed = !remote || (!!entryHost && new URL(details.url).host === entryHost);
    if (!allowed) recordError('network', `Blocked unexpected request: ${details.url}`);
    callback({ cancel: !allowed });
  });
  report.consoleMessages = [];
  win.webContents.on('console-message', (event) => {
    report.consoleMessages.push({ level: event.level, message: event.message, source: event.sourceId });
    if (event.level === 'error' || event.level >= 3) recordError('renderer-console', event.message);
  });
  win.webContents.session.webRequest.onCompleted((details) => {
    if (details.statusCode >= 400) recordError('http', `${details.statusCode}: ${details.url}`);
  });
  win.webContents.on('did-fail-load', (_event, code, message) => recordError('load', `${code}: ${message}`));
  win.webContents.on('render-process-gone', (_event, details) => recordError('renderer-gone', JSON.stringify(details)));
  win.webContents.once('did-finish-load', async () => {
    if (executed) return;
    executed = true;
    const evaluate = (expression) => win.webContents.executeJavaScript(expression, true);
    const screenshot = async (name) => {
      assert.equal(win.isVisible(), false, 'Hidden verifier exposed a window');
      const image = await win.webContents.capturePage();
      assert.equal(image.isEmpty(), false, 'Screenshot is empty');
      const file = `${phase}-${name}.png`;
      await fs.writeFile(path.join(runDir, file), image.toPNG());
      report.screenshots.push(file);
    };
    try {
      const fixtures = {};
      for (const [key, name] of Object.entries({ pdf: 'mixed-size.pdf', slides: 'bullets.pptx', png: 'fixture.png' })) fixtures[key] = (await fs.readFile(path.join(runDir, name))).toString('base64');
      const manifest = phase === 'core' ? null : JSON.parse(await fs.readFile(path.join(runDir, 'restart-manifest.json'), 'utf8'));
      const names = await evaluate(`(${installHarness.toString()})(${JSON.stringify({ phase, runDir, fixtures, manifest })})`);
      for (const name of names) {
        const started = Date.now();
        let entry;
        try {
          const detail = await evaluate(`window.__v16.tests[${JSON.stringify(name)}]()`);
          assert.equal(win.isVisible(), false);
          entry = { name, status: 'passed', detail };
        } catch (error) { entry = { name, status: 'failed', error: error.stack }; }
        entry.durationMs = Date.now() - started;
        report.checks.push(entry);
        console.log(`[${phase}] ${entry.status}: ${name}${entry.error ? `: ${entry.error.split('\n')[0]}` : ''}`);
        if (entry.status === 'failed' || /golden|prepare-restart|recovery-banner|discard-confirm/.test(name)) {
          try { await screenshot(name); } catch (error) {
            // 隐藏窗口的截图请求会被 Chromium 判为不可见（UnknownVizError），截图只是辅助证据，不该把通过的用例判红。
            if (/UnknownVizError/.test(String(error && error.message))) entry.screenshotSkipped = 'invisible-window';
            else recordError('screenshot', error.stack);
          }
        }
        await fs.writeFile(path.join(runDir, `${phase}.json`), JSON.stringify(report, null, 2));
      }
      if (phase === 'core') {
        const restart = await evaluate('window.__v16.manifest');
        if (restart) await fs.writeFile(path.join(runDir, 'restart-manifest.json'), JSON.stringify(restart, null, 2));
        else recordError('restart', 'No prepared workspace manifest');
      }
      const rendererErrors = await evaluate('window.__v16.errors');
      for (const error of rendererErrors) recordError('renderer-event', error);
      // Persist Chromium localStorage/IndexedDB before destroying the actual process.
      await win.webContents.session.flushStorageData();
      report.windowVisible = win.isVisible();
      report.completed = true;
    } catch (error) {
      recordError('bootstrap', error.stack);
      try {
        report.bootstrapState = await evaluate('({ url: location.href, ready: document.readyState, appReady: Boolean(window.jianzuoApp), body: document.body.innerHTML.slice(0, 8000), resources: performance.getEntriesByType("resource").map(item => ({name:item.name,duration:item.duration})) })');
        await screenshot('bootstrap-failure');
      } catch (diagnosticError) { recordError('bootstrap-diagnostics', diagnosticError.stack); }
    }
    finally {
      if (!win.isDestroyed()) report.windowVisible = win.isVisible();
      report.status = report.completed && report.checks.length && report.checks.every((item) => item.status === 'passed') && !report.errors.length && report.windowVisible === false ? 'passed' : 'failed';
      if (report.status !== 'passed') process.exitCode = 1;
      await fs.writeFile(path.join(runDir, `${phase}.json`), JSON.stringify(report, null, 2));
      console.log(`[${phase}] ${report.status}; hidden=${report.windowVisible === false}`);
      // Product intercepts close for drafts: never quit with a live dirty window.
      for (const window of BrowserWindow.getAllWindows()) window.destroy();
      app.quit();
    }
  });
});
require('../electron/main.cjs');
ipcMain.removeHandler('ai:status');
ipcMain.handle('ai:status', () => ({ baseUrl: 'http://127.0.0.1/never-contacted-ipc-mock', model: 'v16-isolated-mock', hasKey: false }));
ipcMain.removeHandler('ai:chat');
ipcMain.handle('ai:chat', async () => {
  report.aiRequests += 1;
  await new Promise((resolve) => setTimeout(resolve, 180));
  return { content: JSON.stringify({ reply: 'V16 deterministic preview; do not auto-apply.', actions: [{ command: 'update_markdown', args: { markdown: 'V16_AI_APPLIED' } }] }) };
});
ipcMain.removeHandler('ai:cancel');
ipcMain.handle('ai:cancel', () => true);
for (const channel of ['ai:test', 'ai:save', 'ai:clear']) {
  ipcMain.removeHandler(channel);
  ipcMain.handle(channel, () => { throw new Error(`Unexpected AI configuration/network operation: ${channel}`); });
}

async function installHarness({ phase, runDir, fixtures, manifest }) {
  const errors = [];
  window.addEventListener('error', (event) => errors.push(event.error?.stack || event.message));
  window.addEventListener('unhandledrejection', (event) => errors.push(event.reason?.stack || String(event.reason)));
  const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const assert = (condition, message) => { if (!condition) throw new Error(message); };
  const equal = (actual, expected, message) => assert(Object.is(actual, expected), `${message}: expected ${JSON.stringify(expected)}, got ${JSON.stringify(actual)}`);
  const deepEqual = (actual, expected, message) => equal(JSON.stringify(actual), JSON.stringify(expected), message);
  const wait = async (predicate, label = 'condition', timeout = 15000) => {
    const start = performance.now();
    while (performance.now() - start < timeout) { const result = await predicate(); if (result) return result; await pause(25); }
    throw new Error(`Timeout waiting for ${label}`);
  };
  const el = (selector) => { const node = document.querySelector(selector); assert(node, `Missing UI: ${selector}`); return node; };
  const click = (selector) => el(selector).click();
  await wait(() => window.jianzuoApp && document.querySelector('.home-page'), 'product app imports', 30000);
  const app = window.jianzuoApp;
  const store = app.test.store;
  const bridge = app.test.bridge;
  const drafts = app.test.drafts;
  const assistant = app.test.assistant;
  const tests = {};
  const harness = window.__v16 = { tests, errors, manifest: null };
  let clipboardText = '';
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: async (text) => { clipboardText = text; }, readText: async () => clipboardText, write: async () => { throw new Error('Unexpected binary clipboard operation'); }, read: async () => { throw new Error('Unexpected binary clipboard operation'); } } });
  window.confirm = () => { throw new Error('Unexpected native confirm; use the custom document modal'); };
  window.alert = () => { throw new Error('Unexpected native alert'); };
  const active = () => bridge.handleMcpCommand('get_active_document');
  const create = async (type, title) => {
    app.newDocument(type);
    await app.waitForActiveDocument();
    if (title) { const input = el('.document-title'); input.value = title; input.dispatchEvent(new Event('input', { bubbles: true })); }
    return app.activeDoc.id;
  };
  const activate = async (id) => { app.activateDocument(id); await app.waitForActiveDocument(); equal(app.activeDoc.id, id, 'Active document identity'); };
  const setMarkdown = (text) => { const node = el('[data-md-source]'); node.value = text; node.dispatchEvent(new Event('input', { bubbles: true })); return node; };
  const markdown = () => el('[data-md-source]').value;
  const title = (value) => { const input = el('.document-title'); input.value = value; input.dispatchEvent(new Event('input', { bubbles: true })); };
  const hasTab = (id) => Boolean(document.querySelector(`[data-document-tab="${CSS.escape(id)}"]`));
  const tabs = () => [...document.querySelectorAll('[data-document-tab]')].map((node) => node.dataset.documentTab);
  const close = async (id, choice = 'discard') => {
    let settled = false;
    const closing = app.closeDocument(id).finally(() => { settled = true; });
    await wait(() => settled || document.querySelector('.document-confirm [data-choice]'), 'close decision');
    if (!settled) click(`.document-confirm [data-choice="${choice}"]`);
    await closing;
  };
  const bytes = (base64) => Uint8Array.from(atob(base64), (character) => character.charCodeAt(0));
  const drop = async (content, name, type = '') => {
    const previous = app.activeDoc?.id;
    const transfer = new DataTransfer();
    transfer.items.add(new File([content], name, { type }));
    document.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer }));
    await wait(() => app.activeDoc && app.activeDoc.id !== previous, `drop ${name}`);
    await app.waitForActiveDocument();
    return app.activeDoc.id;
  };
  const selectCell = (row, column) => {
    el(`td[data-row="${row}"][data-col="${column}"]`).dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }));
    document.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
  };
  const readText = async (file) => new TextDecoder().decode(bytes(await window.jianzuo.readFile(file)));
  const inRunDir = (file) => assert(file.replace(/\\/g, '/').toLowerCase().startsWith(`${runDir.replace(/\\/g, '/').toLowerCase()}/`), 'File escaped isolated artifact directory');
  const dirty = () => Boolean(document.querySelector('.document-tab.is-active [aria-label="未保存"]'));
  const pdfRendered = async () => {
    await wait(() => el('[data-page-total]').textContent === '2', 'PDF pages');
    const canvas = await wait(() => {
      const found = [...document.querySelectorAll('.pdf-page canvas')].filter((node) => node.width > 0 && node.height > 0);
      assert(!document.querySelector('.pdf-page-error'), `PDF render error: ${document.querySelector('.pdf-page-error')?.textContent}`);
      return found.length === 2 ? found : null;
    }, 'both differently-sized PDF pages');
    assert(canvas[1].height > canvas[0].height * 1.8, 'Mixed PDF page heights collapsed');
  };
  const requestProposal = async () => {
    assistant.openAssistant();
    click('[data-ai-new]');
    el('[data-ai-input]').value = 'Return the deterministic Markdown change for this document.';
    click('[data-ai-send]');
    const button = await wait(() => document.querySelector('[data-ai-apply]:not([disabled])'), 'AI preview');
    assert(el('.ai-action-preview').textContent.includes('V16_AI_APPLIED'), 'Preview must expose proposed content');
    return button.dataset.aiApply;
  };
  const finishApply = async (id) => {
    click(`[data-ai-apply="${id}"]`);
    await wait(() => !document.querySelector(`[data-ai-apply="${id}"]`), 'AI apply completion');
  };
  const verifyNoProposalMutation = (text, revision, id) => {
    equal(markdown(), text, 'AI must not modify content before explicit apply');
    equal(app.documentRevision, revision, 'Preview must not increment document revision');
    equal(app.activeDoc.id, id, 'AI must not switch the document');
  };

  if (phase === 'core') {
    tests['capture-restore-exports-and-api'] = async () => {
      for (const type of Object.keys({ writer: 1, sheet: 1, slides: 1, markdown: 1, pdf: 1 })) {
        equal(typeof app.test.captures[type], 'function', `${type} capture 已接入`);
        equal(typeof app.test.restores[type], 'function', `${type} restore 已接入`);
      }
      for (const name of ['newDocument', 'activateDocument', 'waitForActiveDocument', 'flushDrafts', 'saveCurrent', 'closeDocument', 'captureWorkspaceCheckpoint', 'restoreWorkspaceCheckpoint']) equal(typeof app[name], 'function', `app.${name}`);
      assert(Number.isFinite(app.documentRevision), 'Finite revision is required for AI binding');
      equal((await drafts.readDrafts()).documents.length, 0, 'Isolated profile starts without drafts');
    };
    tests['markdown-tabs-golden'] = async () => {
      const a = await create('markdown', 'MD A');
      const before = app.documentRevision;
      setMarkdown('MD_A_UNSAVED');
      assert(app.documentRevision > before, 'Markdown input must increment revision');
      assert(dirty(), 'Edited Markdown needs dirty tab indicator');
      const revision = app.documentRevision;
      click('.nav-item[data-nav="writer"]');
      await app.waitForActiveDocument();
      await bridge.handleMcpCommand('update_writer', { text: 'WRITER_BETWEEN_MD_TABS' });
      click('.nav-item[data-nav="markdown"]');
      await app.waitForActiveDocument();
      equal(markdown(), 'MD_A_UNSAVED', 'MD retained through writer/back');
      equal(app.documentRevision, revision, 'Navigation must not mutate revision');
      const b = await create('markdown', 'MD B');
      setMarkdown('MD_B_INDEPENDENT');
      await activate(a);
      equal(markdown(), 'MD_A_UNSAVED', 'First same-type tab content');
      await activate(b);
      equal(markdown(), 'MD_B_INDEPENDENT', 'Second same-type tab content');
      assert(hasTab(a) && hasTab(b), 'Both same-type tabs remain open');
      return { a, b };
    };
    tests['markdown-ctrl-k-scoped'] = async () => {
      const id = await create('markdown');
      const source = setMarkdown('link target');
      source.setSelectionRange(0, 4);
      const event = new KeyboardEvent('keydown', { key: 'k', ctrlKey: true, bubbles: true, cancelable: true });
      source.dispatchEvent(event);
      equal(app.currentView, 'markdown', 'Ctrl K must not navigate to home');
      equal(app.activeDoc.id, id, 'Ctrl K document identity');
      assert(event.defaultPrevented, 'Markdown must consume Ctrl K');
      assert(markdown().includes('[link]('), 'Ctrl K must insert Markdown link');
    };
    tests['markdown-previous-search-wraps'] = async () => {
      await create('markdown');
      const source = setMarkdown('cat one cat two cat');
      source.setSelectionRange(8, 11);
      el('[data-md-find-query]').value = 'cat';
      click('[data-md-find-prev]');
      equal(source.selectionStart, 0, 'Previous search reaches first match');
      click('[data-md-find-prev]');
      equal(source.selectionStart, 16, 'Previous search wraps to final match');
      equal(source.selectionEnd, 19, 'Wrapped selection length');
    };
    tests['markdown-case-insensitive-literal-replace'] = async () => {
      await create('markdown');
      const source = setMarkdown('CAT cat CaT');
      el('[data-md-find-query]').value = 'cat';
      el('[data-md-find-query]').dispatchEvent(new Event('input', { bubbles: true }));
      assert(el('[data-md-find-status]').textContent.includes('3'), 'Find must report three case-insensitive matches');
      el('[data-md-find-replace]').value = 'dog';
      click('[data-md-find-replace-all]');
      equal(source.value, 'dog dog dog', 'Replace all matches find case policy');
      setMarkdown('A.b a.B aXb A.B');
      el('[data-md-find-query]').value = 'a.b';
      el('[data-md-find-replace]').value = '$&$1';
      click('[data-md-find-replace-all]');
      equal(markdown(), '$&$1 $&$1 aXb $&$1', 'Query and replacement must both be literal');
      setMarkdown('CAT cat');
      source.setSelectionRange(0, 3);
      el('[data-md-find-query]').value = 'cat';
      el('[data-md-find-replace]').value = 'ONE';
      click('[data-md-find-replace-once]');
      equal(markdown(), 'ONE cat', 'Single replace is also case-insensitive');
    };
    tests['sheet-independent-undo'] = async () => {
      const a = await create('sheet');
      await bridge.handleMcpCommand('update_sheet', { cells: { A1: 'BOOK_A' } });
      await bridge.handleMcpCommand('update_sheet', { cells: { B1: 'EDIT_A2' } });
      const b = await create('sheet');
      click('[data-sheet-command="undo"]');
      equal((await active()).sheets[0].cells.A1, undefined, 'New workbook undo must not import another workbook');
      await bridge.handleMcpCommand('update_sheet', { cells: { A1: 'BOOK_B' } });
      await bridge.handleMcpCommand('update_sheet', { cells: { B1: 'EDIT_B2' } });
      await activate(a);
      click('[data-sheet-command="undo"]');
      const old = (await active()).sheets[0].cells;
      equal(old.A1, 'BOOK_A', 'A keeps its first edit');
      equal(old.B1, undefined, 'A undo removes only A second edit');
      await activate(b);
      equal((await active()).sheets[0].cells.B1, 'EDIT_B2', 'A undo must not alter B');
      click('[data-sheet-command="undo"]');
      const current = (await active()).sheets[0].cells;
      equal(current.A1, 'BOOK_B', 'B keeps its first edit');
      equal(current.B1, undefined, 'B undo removes B second edit');
    };
    tests['sheet-cross-sheet-cut-golden'] = async () => {
      await create('sheet');
      await bridge.handleMcpCommand('update_sheet', { cells: { A1: 1 } });
      click('[data-sheet-add]');
      await bridge.handleMcpCommand('update_sheet', { cells: { A1: 99 } });
      click('[data-sheet-tab="0"]');
      selectCell(0, 0);
      click('[data-sheet-action="cut"]');
      click('[data-sheet-tab="1"]');
      selectCell(0, 1);
      click('[data-sheet-action="paste"]');
      await wait(async () => (await active()).sheets[1].cells.B1 === 1, 'cross-sheet paste');
      const snapshot = await active();
      assert(snapshot.sheets[0].cells.A1 === undefined || snapshot.sheets[0].cells.A1 === '', 'Cut must clear its source sheet');
      equal(snapshot.sheets[1].cells.A1, 99, 'Cut must not clear unrelated target A1');
      equal(snapshot.sheets[1].cells.B1, 1, 'Paste must reach selected target cell');
      click('[data-sheet-command="undo"]');
      const undone = await active();
      equal(undone.sheets[0].cells.A1, 1, 'One undo restores cut source');
      equal(undone.sheets[1].cells.A1, 99, 'Undo preserves target neighbor');
      equal(undone.sheets[1].cells.B1, undefined, 'One undo removes pasted target');
    };
    tests['history-sorted-and-settings-clear-all'] = async () => {
      store.clearRecents();
      const session = store.addRecent({ id: 'v16-session', name: 'Session older', type: 'markdown', path: '' });
      await wait(() => Date.now() > session.updatedAt, 'distinct recent timestamps');
      const local = store.addRecent({ id: 'v16-local', name: 'Local newer', type: 'markdown', path: `${runDir}/history-order.md` });
      equal(store.getRecents()[0].id, local.id, 'Merged session/local history sorted newest first');
      const times = store.getRecents().map((item) => item.lastOpenedAt || item.updatedAt);
      assert(times.every((time, index) => !index || time <= times[index - 1]), 'History must be descending');
      app.navigate('settings');
      await wait(() => document.querySelector('[data-ai-state]')?.textContent === '已配置', 'mock settings status');
      click('[data-clear-recents]');
      equal(store.getRecents().length, 0, 'Settings clears persistent AND session recents');
      deepEqual(JSON.parse(localStorage.getItem('jianzuo.recents.v1')), [], 'Persistent recent storage cleared');
      app.navigate('recent');
      equal(document.querySelectorAll('[data-open-doc]').length, 0, 'Cleared history has no seed resurrection');
    };
    tests['history-save-as-distinct-and-ordinary-overwrite'] = async () => {
      store.clearRecents();
      const id = await create('markdown', 'Save A');
      setMarkdown('FILE_A_CONTENT');
      assert(await app.saveCurrent({ saveAs: true }), 'Save As A must succeed');
      const a = { ...store.getRecents()[0] };
      inRunDir(a.path);
      setMarkdown('FILE_B_CONTENT');
      title('Save B');
      assert(await app.saveCurrent({ saveAs: true }), 'Save As B must succeed');
      const b = { ...store.getRecents()[0] };
      inRunDir(b.path);
      assert(a.id !== b.id, 'Distinct Save As paths require separate history IDs');
      assert(a.path !== b.path, 'Save As must not overwrite A');
      equal(await readText(a.path), 'FILE_A_CONTENT', 'A disk bytes retained');
      equal(await readText(b.path), 'FILE_B_CONTENT', 'B disk bytes');
      setMarkdown('FILE_B_OVERWRITTEN');
      assert(await app.saveCurrent(), 'Ordinary save succeeds');
      equal(app.activeDoc.path, b.path, 'Ordinary save reuses B path');
      equal(store.getRecents().length, 2, 'Overwrite does not create a third history entry');
      equal(await readText(b.path), 'FILE_B_OVERWRITTEN', 'Ordinary save overwrites B bytes');
      equal(await readText(a.path), 'FILE_A_CONTENT', 'Ordinary save leaves A untouched');
      await close(id);
      app.navigate('recent');
      const button = [...document.querySelectorAll('[data-open-doc]')].find((node) => node.dataset.openDoc === a.id);
      assert(button, 'History UI exposes A by its independent ID');
      button.click();
      await wait(() => app.activeDoc?.path === a.path && document.querySelector('[data-md-source]'), 'open A from history');
      await app.waitForActiveDocument();
      equal(markdown(), 'FILE_A_CONTENT', 'Clicking A opens A, not B');
      await bridge.handleMcpCommand('open_document', { id: b.id });
      equal(app.activeDoc.path, b.path, 'Opening B resolves B path');
      equal(markdown(), 'FILE_B_OVERWRITTEN', 'Opening B uses latest saved B');
      return { a, b };
    };
    tests['history-missing-file-mcp-rejects'] = async () => {
      await create('markdown');
      setMarkdown('UNCHANGED_AFTER_MISSING_FILE');
      const previous = app.activeDoc.id;
      const missing = store.addRecent({ id: 'v16-missing', name: 'Expected missing file', type: 'markdown', path: `${runDir}/v16-expected-missing.md` });
      let rejection;
      try { await bridge.handleMcpCommand('open_document', { id: missing.id }); } catch (error) { rejection = error.message; }
      assert(rejection && /ENOENT|不存在|no such file/i.test(rejection), 'MCP must reject missing history path, not return prior document');
      equal(app.activeDoc.id, previous, 'Failed open preserves active document');
      equal(markdown(), 'UNCHANGED_AFTER_MISSING_FILE', 'Failed open leaves existing content');
      store.removeRecent(missing.id);
      return { rejected: true };
    };
    tests['txt-drop-history-reload-retains-content'] = async () => {
      store.clearRecents();
      const text = 'TXT_V16_RELOAD\nLiteral <b>not HTML</b> 中文';
      const id = await drop(text, 'v16-cache.txt', 'text/plain');
      equal(app.activeDoc.importKind, 'text', 'TXT import kind');
      assert((await active()).text.includes(text), 'Initial TXT import exact text');
      const recent = store.getRecents()[0];
      await close(id);
      assert(!hasTab(id), 'Original TXT tab closed, so history must really load cached bytes');
      app.navigate('recent');
      click(`[data-open-doc="${CSS.escape(recent.id)}"]`);
      await wait(() => app.currentView === 'writer' && document.querySelector('[data-writer-editor]'), 'TXT history reopen');
      await app.waitForActiveDocument();
      equal(app.activeDoc.importKind, 'text', 'Cached TXT preserves import kind');
      assert((await active()).text.includes(text), 'History reload retains TXT body rather than blank document');
      assert(!el('[data-writer-editor]').querySelector('b'), 'TXT must remain literal text');
    };
    tests['close-custom-modal-save-discard-cancel'] = async () => {
      const id = await create('markdown', 'Close choices');
      setMarkdown('KEEP_ON_CANCEL_AND_SAVE');
      const closing = app.closeDocument(id);
      await wait(() => document.querySelector('.document-confirm'), 'custom close modal');
      for (const value of ['save', 'discard', 'cancel']) el(`.document-confirm [data-choice="${value}"]`);
      click('.document-confirm [data-choice="cancel"]');
      await closing;
      assert(hasTab(id), 'Cancel keeps dirty tab');
      equal(markdown(), 'KEEP_ON_CANCEL_AND_SAVE', 'Cancel keeps content');
      await close(id, 'save');
      assert(!hasTab(id), 'Save and close removes tab');
      const saved = store.getRecents().find((item) => item.name === 'Close choices');
      assert(saved?.path, 'Save and close creates history');
      inRunDir(saved.path);
      equal(await readText(saved.path), 'KEEP_ON_CANCEL_AND_SAVE', 'Save and close writes bytes');
      const discarded = await create('markdown', 'Discard choice');
      setMarkdown('DISCARD_ME');
      await close(discarded, 'discard');
      assert(!hasTab(discarded), 'Discard closes tab');
      assert(!(await drafts.readDrafts()).documents.some((entry) => entry.doc.id === discarded), 'Discard also removes recovery draft');
    };
    tests['pptx-added-bullet-roundtrip'] = async () => {
      const id = await drop(bytes(fixtures.slides), 'v16-bullets.pptx');
      await wait(() => document.querySelector('[data-field="bullets"]')?.innerText.includes('SECOND ITEM'), 'PPTX content');
      const field = el('[data-field="bullets"]');
      field.innerText = 'FIRST ITEM\nSECOND ITEM\nTHIRD ADDED ITEM';
      field.dispatchEvent(new Event('input', { bubbles: true }));
      deepEqual((await active()).slides[0].bullets, ['FIRST ITEM', 'SECOND ITEM', 'THIRD ADDED ITEM'], 'Slide editor added bullet');
      assert(await app.saveCurrent({ saveAs: true }), 'PPTX save');
      const saved = app.activeDoc.path;
      inRunDir(saved);
      await close(id);
      await app.openPath(saved);
      await app.waitForActiveDocument();
      deepEqual((await active()).slides[0].bullets, ['FIRST ITEM', 'SECOND ITEM', 'THIRD ADDED ITEM'], 'PPTX export/reimport retains added bullet');
      assert((await active()).slides[0].image?.startsWith('data:image/png;base64,'), 'PPTX asset retained during roundtrip');
    };
    tests['pdf-mixed-size-golden'] = async () => {
      await drop(bytes(fixtures.pdf), 'v16-mixed-size.pdf');
      await pdfRendered();
      equal((await active()).pageCount, 2, 'PDF has two pages');
    };
    tests['ai-preview-no-auto-edit-document-change-blocks'] = async () => {
      const a = await create('markdown');
      setMarkdown('AI_DOCUMENT_A');
      const revision = app.documentRevision;
      const proposal = await requestProposal();
      verifyNoProposalMutation('AI_DOCUMENT_A', revision, a);
      assistant.closeAssistant();
      const b = await create('markdown');
      setMarkdown('AI_DOCUMENT_B');
      const bRevision = app.documentRevision;
      assistant.openAssistant();
      await finishApply(proposal);
      verifyNoProposalMutation('AI_DOCUMENT_B', bRevision, b);
      assert(el('.ai-proposal-status').textContent.includes('未应用'), 'Stale document proposal reports blocked apply');
      assistant.closeAssistant();
      await activate(a);
      equal(markdown(), 'AI_DOCUMENT_A', 'Stale proposal must not mutate original document either');
    };
    tests['ai-preview-revision-change-blocks'] = async () => {
      const id = await create('markdown');
      setMarkdown('AI_BEFORE_MANUAL_EDIT');
      const proposal = await requestProposal();
      setMarkdown('AI_MANUAL_EDIT_WINS');
      const revision = app.documentRevision;
      await finishApply(proposal);
      verifyNoProposalMutation('AI_MANUAL_EDIT_WINS', revision, id);
      assert(el('.ai-proposal-status').textContent.includes('未应用'), 'Changed revision must explain blocked apply');
      assistant.closeAssistant();
    };
    tests['ai-apply-one-click-undo-golden'] = async () => {
      const id = await create('markdown');
      setMarkdown('AI_ORIGINAL_BEFORE_APPLY');
      const originalTabs = tabs();
      const revision = app.documentRevision;
      const proposal = await requestProposal();
      verifyNoProposalMutation('AI_ORIGINAL_BEFORE_APPLY', revision, id);
      await finishApply(proposal);
      equal(markdown(), 'V16_AI_APPLIED', 'Explicit apply changes selected document');
      assert(app.documentRevision > revision, 'Apply advances revision');
      assert(dirty(), 'AI apply leaves unsaved changes');
      equal(app.activeDoc.path, '', 'AI apply must not save to disk');
      click('[data-ai-undo]');
      await wait(() => !document.querySelector('[data-ai-undo]'), 'one-click AI undo');
      equal(markdown(), 'AI_ORIGINAL_BEFORE_APPLY', 'AI undo restores original content');
      equal(app.activeDoc.id, id, 'AI undo restores original identity');
      deepEqual(tabs(), originalTabs, 'AI undo preserves all original tabs');
      assert(el('.ai-proposal-status').textContent.includes('已撤回'), 'AI reports successful one-click undo');
      assistant.closeAssistant();
    };
    tests['prepare-restart-golden'] = async () => {
      assistant.closeAssistant();
      for (const id of tabs()) await close(id, 'discard');
      equal(tabs().length, 0, 'Isolate restart set from earlier tests');
      const documents = [];
      const writer = await create('writer', 'Recovery writer');
      await bridge.handleMcpCommand('update_writer', { html: `<h1>RECOVERY_WRITER</h1><p>中文正文</p><img src="data:image/png;base64,${fixtures.png}" alt="v16-asset">` });
      documents.push({ id: writer, type: 'writer', title: 'Recovery writer', revision: app.documentRevision });
      const sheet = await create('sheet', 'Recovery sheet');
      await bridge.handleMcpCommand('update_sheet', { cells: { A1: 'RECOVERY_SHEET', B1: 7, C1: '=B1*3' }, styles: { A1: { bold: true } }, comments: { A1: 'RECOVERY_COMMENT' } });
      documents.push({ id: sheet, type: 'sheet', title: 'Recovery sheet', revision: app.documentRevision });
      // Draft recovery is independent of PPTX importer/exporter failures above.
      const slides = await create('slides', 'Recovery slides');
      await bridge.handleMcpCommand('update_slides', { slides: [{ title: 'RECOVERY_SLIDES', bullets: ['RECOVERY_SLIDE_ONE', 'RECOVERY_SLIDE_TWO', 'RECOVERY_SLIDE_THREE'] }] });
      const nativeInputClick = HTMLInputElement.prototype.click;
      let imagePickerUsed = false;
      HTMLInputElement.prototype.click = function () {
        if (this.type !== 'file') return nativeInputClick.call(this);
        imagePickerUsed = true;
        const transfer = new DataTransfer();
        transfer.items.add(new File([bytes(fixtures.png)], 'v16-local-fixture.png', { type: 'image/png' }));
        this.files = transfer.files;
        this.dispatchEvent(new Event('change', { bubbles: true }));
      };
      try { click('[data-slide-action="image"]'); }
      finally { HTMLInputElement.prototype.click = nativeInputClick; }
      assert(imagePickerUsed, 'Slide image used only the in-memory fixture picker');
      await wait(async () => (await active()).slides[0].image === `data:image/png;base64,${fixtures.png}`, 'native slide image inserted');
      documents.push({ id: slides, type: 'slides', title: 'Recovery slides', revision: app.documentRevision });
      const md = await create('markdown', 'Recovery markdown');
      setMarkdown('# RECOVERY_MARKDOWN\n\nUnsaved **draft** 中文');
      documents.push({ id: md, type: 'markdown', title: 'Recovery markdown', revision: app.documentRevision });
      const txt = await drop('RECOVERY_TXT\nLiteral <b>content</b>', 'recovery.txt', 'text/plain');
      documents.push({ id: txt, type: 'writer', title: 'recovery', role: 'txt', revision: app.documentRevision });
      const pdf = await drop(bytes(fixtures.pdf), 'recovery.pdf');
      await pdfRendered();
      documents.push({ id: pdf, type: 'pdf', title: 'recovery', revision: app.documentRevision });
      await activate(md);
      await app.flushDrafts();
      const persisted = await drafts.readDrafts();
      equal(persisted.documents.length, 6, 'All six documents persisted before process termination');
      for (const expected of documents) {
        const saved = persisted.documents.find((entry) => entry.doc.id === expected.id);
        assert(saved?.session, `Missing captured session for ${expected.type}`);
        equal(saved.revision, expected.revision, `${expected.type} persisted revision`);
        if (!expected.role && expected.type !== 'pdf') assert(saved.dirty, `${expected.type} unsaved state persisted`);
      }
      harness.manifest = { documents, activeId: md, preparedByPid: null, expectedCount: 6 };
      return { documentTypes: documents.map((item) => item.role || item.type), draftCount: persisted.documents.length };
    };
  } else if (phase === 'restore') {
    tests['recovery-banner-and-restore-golden'] = async () => {
      await wait(() => document.querySelector('[data-restore-drafts]'), 'restart recovery banner');
      el('[data-discard-drafts]');
      equal(tabs().length, 0, 'Restart must offer recovery, not silently open drafts');
      equal((await drafts.readDrafts()).documents.length, manifest.expectedCount, 'Persistent IndexedDB survived real process exit');
      click('[data-restore-drafts]');
      await app.waitForActiveDocument();
      equal(tabs().length, manifest.expectedCount, 'Restore reopens all tabs');
      equal(app.activeDoc.id, manifest.activeId, 'Restore selects prior active tab');
      assert(!document.querySelector('[data-restore-drafts]'), 'Restored banner dismissed');
    };
    for (const expected of manifest.documents) {
      const name = expected.role || expected.type;
      tests[`restart-${name}-content-assets-golden`] = async () => {
        assert(hasTab(expected.id), `${name} tab recovered`);
        await activate(expected.id);
        assert(Number.isFinite(app.documentRevision) && app.documentRevision >= 0, `${name} restored revision is valid`);
        // Revisions are allowed to receive fresh monotonic tokens after process recovery.
        const restoredRevision = app.documentRevision;
        await activate(expected.id);
        equal(app.documentRevision, restoredRevision, `${name} activation does not count as an edit`);
        if (expected.type === 'pdf') assert(el('.pdf-title').textContent === expected.title, `${name} title recovered`);
        else equal(el('.document-title').value, expected.title, `${name} title recovered`);
        const snapshot = await active();
        if (name === 'writer') {
          assert(snapshot.text.includes('RECOVERY_WRITER') && snapshot.text.includes('中文正文'), 'Writer content recovered');
          equal(el('[data-writer-editor] img').getAttribute('src'), `data:image/png;base64,${fixtures.png}`, 'Writer inline asset bytes recovered');
          await wait(() => el('[data-writer-editor] img').complete && el('[data-writer-editor] img').naturalWidth > 0, 'recovered writer image decoded');
        } else if (name === 'sheet') {
          deepEqual(snapshot.sheets[0].cells, { A1: 'RECOVERY_SHEET', B1: 7, C1: '=B1*3' }, 'Sheet cells and formula recovered');
          equal(snapshot.sheets[0].styles.A1.bold, true, 'Sheet formatting recovered');
          equal(snapshot.sheets[0].comments.A1, 'RECOVERY_COMMENT', 'Sheet comment recovered');
          equal(el('td[data-row="0"][data-col="2"]').textContent.trim(), '21', 'Recovered formula recalculates');
        } else if (name === 'slides') {
          deepEqual(snapshot.slides[0].bullets, ['RECOVERY_SLIDE_ONE', 'RECOVERY_SLIDE_TWO', 'RECOVERY_SLIDE_THREE'], 'Unsaved slide edits recovered');
          equal(snapshot.slides[0].image, `data:image/png;base64,${fixtures.png}`, 'Slide media bytes recovered');
          await wait(() => el('.slide-media-image').complete && el('.slide-media-image').naturalWidth > 0, 'recovered slide image decoded');
          equal(snapshot.slides[0].title, 'RECOVERY_SLIDES', 'Native slide title recovered');
        } else if (name === 'markdown') equal(markdown(), '# RECOVERY_MARKDOWN\n\nUnsaved **draft** 中文', 'Markdown draft recovered');
        else if (name === 'txt') {
          equal(app.activeDoc.importKind, 'text', 'TXT import kind survives process restart');
          assert(snapshot.text.includes('RECOVERY_TXT\nLiteral <b>content</b>'), 'TXT body survives process restart');
        } else if (name === 'pdf') {
          await pdfRendered();
          const session = app.captureWorkspaceCheckpoint().documents.find((item) => item.doc.id === expected.id).session;
          const actual = new Uint8Array(session.arrayBuffer);
          const original = bytes(fixtures.pdf);
          assert(actual.length === original.length && actual.every((byte, index) => byte === original[index]), 'PDF asset bytes survive process restart');
        }
        if (!expected.role && expected.type !== 'pdf') assert(dirty(), `${name} retains unsaved indicator`);
      };
    }
    tests['recovery-flush-for-discard-phase'] = async () => { await app.flushDrafts(); equal((await drafts.readDrafts()).documents.length, manifest.expectedCount, 'Recovered workspace persisted again'); };
  } else if (phase === 'discard') {
    tests['recovery-discard-confirm-golden'] = async () => {
      await wait(() => document.querySelector('[data-discard-drafts]'), 'second restart recovery banner');
      click('[data-discard-drafts]');
      await wait(() => document.querySelector('.document-confirm [data-choice="cancel"]'), 'discard confirmation');
      click('.document-confirm [data-choice="cancel"]');
      await pause(0);
      el('[data-restore-drafts]');
      equal((await drafts.readDrafts()).documents.length, manifest.expectedCount, 'Cancel discard preserves all drafts');
      click('[data-discard-drafts]');
      await wait(() => document.querySelector('.document-confirm [data-choice="discard"]'), 'confirmed discard choice');
      click('.document-confirm [data-choice="discard"]');
      await wait(() => !document.querySelector('[data-restore-drafts]'), 'discard removes banner');
      await app.flushDrafts();
      equal((await drafts.readDrafts()).documents.length, 0, 'Discard removes all recovery data');
      equal(tabs().length, 0, 'Discard must not open recovered tabs');
    };
  } else {
    tests['discard-persists-after-another-process-restart'] = async () => {
      equal((await drafts.readDrafts()).documents.length, 0, 'Discarded drafts stay absent after process restart');
      await app.flushDrafts();
      assert(!document.querySelector('[data-restore-drafts]') && !document.querySelector('[data-discard-drafts]'), 'No recovery banner after persisted discard');
      equal(tabs().length, 0, 'No phantom restored tabs');
    };
  }
  return Object.keys(tests);
}
