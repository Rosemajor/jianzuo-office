import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import vm from 'node:vm';
import { buildAiMessages, buildDocumentContext, describeAiAction, parseAiResponse } from '../src/lib/ai.js';
import { createAiService, normalizeEndpoint } from '../electron/ai.cjs';

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const temp = await fs.mkdtemp(path.join(artifacts, 'ai-logic-'));
const checks = {};
const safeStorage = {
  isAsyncEncryptionAvailable: async () => true,
  encryptStringAsync: async (value) => Buffer.from(value, 'utf8').reverse(),
  decryptStringAsync: async (value) => ({ shouldReEncrypt: false, result: Buffer.from(value).reverse().toString('utf8') })
};
const originalFetch = globalThis.fetch;

// Exercise the real panel controller in an isolated VM with a tiny DOM and mocked
// bridge/workspace APIs. No Electron window, user profile, or external model is used.
async function verifyAssistantController() {
  const source = (await fs.readFile(path.join(root, 'src/views/ai-assistant.js'), 'utf8'))
    .replace(/^import .*;\r?\n/gm, '').replace(/^export /gm, '');
  const deferred = () => {
    let resolve;
    const promise = new Promise((done) => { resolve = done; });
    return { promise, resolve };
  };
  const createHarness = () => {
    const storage = new Map();
    let workspace = { activeId: 'A', view: 'sheet', tabs: ['A', 'B'], docs: {
      A: { id: 'A', type: 'sheet', name: '文档 A', cells: { A1: '原始 A' } },
      B: { id: 'B', type: 'sheet', name: '文档 B', cells: { A1: '原始 B' } }
    } };
    let revision = 1;
    const calls = [];
    const modelCalls = [];
    let captures = 0;
    let restores = 0;
    let failAt = 0;
    let ready = async () => {};
    let afterAction = async () => {};
    let respond = async () => ({ content: 'OK' });
    const nodes = new Map();
    const node = () => ({ value: '', style: {}, hidden: false, scrollHeight: 0, listeners: {}, dataset: {},
      addEventListener(name, handler) { this.listeners[name] = handler; }, focus() {}, scrollTo() {},
      querySelector() { return null; } });
    const panel = {
      innerHTML: '',
      querySelector(selector) { if (!nodes.has(selector)) nodes.set(selector, node()); return nodes.get(selector); },
      querySelectorAll(selector) {
        const attribute = /^\[(data-ai-[\w-]+)\]$/.exec(selector)?.[1];
        if (!attribute) return [];
        return [...this.innerHTML.matchAll(new RegExp(`${attribute}="([^"]+)"`, 'g'))].map((match) => {
          const button = this.querySelector(`[${attribute}="${match[1]}"]`);
          button.dataset[attribute.slice(5).replace(/-([a-z])/g, (_, value) => value.toUpperCase())] = match[1];
          return button;
        });
      }
    };
    const app = {
      get activeDoc() { return workspace.docs[workspace.activeId] || null; },
      get currentView() { return workspace.view; },
      get documentRevision() { return revision; },
      waitForActiveDocument: () => ready(),
      beginWorkspaceTransaction: () => () => {},
      captureWorkspaceCheckpoint() {
        captures += 1;
        const checkpoint = { workspace: structuredClone(workspace) };
        checkpoint.self = checkpoint; // Serializing an opaque checkpoint would fail the test.
        return checkpoint;
      },
      restoreWorkspaceCheckpoint(checkpoint) {
        restores += 1;
        workspace = structuredClone(checkpoint.workspace);
        revision += 1;
      }
    };
    const bridge = async (command, args = {}) => {
      if (command === 'get_active_document') return { type: app.currentView, name: app.activeDoc?.name,
        sheets: [{ name: 'Sheet1', rows: 1, cols: 1, cells: app.activeDoc?.cells || {} }] };
      calls.push({ command, id: workspace.activeId });
      if (command === 'create_document') {
        const id = `created-${calls.length}`;
        workspace.docs[id] = { id, type: args.type, name: args.title || '新文档', cells: {} };
        workspace.tabs.push(id);
        workspace.activeId = id;
        workspace.view = args.type;
      } else {
        Object.assign(app.activeDoc, structuredClone(args));
      }
      revision += 1;
      await Promise.resolve();
      await afterAction(command);
      if (failAt === calls.length) throw new Error('模拟第二步失败');
      return { ok: true };
    };
    const context = vm.createContext({
      crypto: globalThis.crypto, console, setTimeout, clearTimeout,
      localStorage: { getItem: (key) => storage.get(key), setItem: (key, value) => storage.set(key, value) },
      document: { addEventListener() {}, querySelector() { return null; } },
      window: { jianzuoApp: app, confirm() { throw new Error('不应自动确认操作'); }, jianzuo: {
        getAiStatus: async () => ({ baseUrl: 'http://mock.invalid', model: 'mock' }),
        chatWithAi: (request) => { modelCalls.push(request); return respond(request); }, cancelAi() {}
      } },
      requestAnimationFrame() {}, icon: () => '', relativeTime: () => '', toast() {},
      buildAiMessages, buildDocumentContext, describeAiAction, parseAiResponse, handleMcpCommand: bridge
    });
    vm.runInContext(`${source}\nglobalThis.controller = { sendMessage, applyProposal, undoProposal, messagesMarkup, saveSessions, loadSessions, renderPanel, syncAssistant, currentSession, stopSession,
      setRoot(value) { root = value; open = true; },
      get sessions() { return sessions; }, get pending() { return pendingRequest; },
      addSession() { const session = createSession(); sessions.unshift(session); activeSessionId = session.id; return session; }
    };`, context);
    const controller = context.controller;
    controller.setRoot(panel);
    controller.renderPanel();
    return {
      controller, panel, storage, calls, modelCalls, context,
      get workspace() { return workspace; }, get captures() { return captures; }, get restores() { return restores; },
      setReady(value) { ready = value; }, setAfterAction(value) { afterAction = value; },
      setFailure(value) { failAt = value; }, setResponse(value) { respond = value; },
      switchDoc(id, bump = true) { workspace.activeId = id; workspace.view = workspace.docs[id].type; if (bump) revision += 1; },
      switchView(view) { workspace.view = view; },
      edit(value) { app.activeDoc.cells.A1 = value; revision += 1; },
      async generate(actions, reply = '预览回复') {
        respond = async () => ({ content: JSON.stringify({ reply, actions }) });
        return this.send();
      },
      send() { panel.querySelector('[data-ai-input]').value = '测试请求'; return controller.sendMessage(); },
      last() { return controller.currentSession().messages.at(-1); },
      async apply() { const message = this.last(); await controller.applyProposal(message.proposal.id); return message; }
    };
  };
  const update = { command: 'update_sheet', args: { cells: { A1: 'AI 修改' } } };
  const create = { command: 'create_document', args: { type: 'sheet', title: '新表' } };
  const until = async (check) => {
    for (let turn = 0; turn < 100; turn += 1) { if (check()) return; await Promise.resolve(); }
    assert.fail('控制器 mock 等待超时');
  };

  const preview = createHarness();
  const html = '<img src=x onerror="danger()">';
  await preview.generate([{ command: 'create_document', args: { type: 'writer', title: '预览标题' } }, { command: 'update_writer', args: { html } }]);
  assert.equal(preview.calls.length, 0);
  assert.equal(preview.captures, 0);
  const markup = preview.controller.messagesMarkup(preview.controller.currentSession());
  assert.match(markup, /应用修改/);
  assert.match(markup, /data-ai-cancel/);
  assert.match(markup, /&lt;img src=x onerror=/);
  assert.ok(!markup.includes('<img src=x'));
  assert.ok(!JSON.stringify([...preview.storage.values()]).includes('onerror'));
  assert.ok(!preview.modelCalls[0].messages[0].content.includes('原始 B'));
  const cancelButton = preview.panel.querySelectorAll('[data-ai-cancel]')[0];
  cancelButton.listeners.click();
  assert.ok(!preview.last().proposal);
  assert.equal(preview.calls.length, 0);
  checks.assistantEscapedPreviewCancelAndMinimalContext = true;

  const normal = createHarness();
  await normal.generate([update]);
  const applied = await normal.apply();
  assert.equal(normal.workspace.docs.A.cells.A1, 'AI 修改');
  assert.match(normal.controller.messagesMarkup(normal.controller.currentSession()), /撤回本次修改/);
  normal.controller.saveSessions();
  assert.ok(![...normal.storage.values()][0].includes('checkpoint'));
  await normal.controller.undoProposal(applied.undo.id);
  assert.equal(normal.workspace.docs.A.cells.A1, '原始 A');
  assert.equal(normal.restores, 1);
  checks.assistantApplyAndUndo = true;

  for (const change of [(h) => h.switchDoc('B', false), (h) => h.edit('后续编辑'), (h) => h.switchView('home')]) {
    const stale = createHarness();
    const response = deferred();
    stale.setResponse(() => response.promise);
    const sending = stale.send();
    await until(() => stale.modelCalls.length === 1);
    change(stale);
    response.resolve({ content: JSON.stringify({ reply: '迟到的回复', actions: [update] }) });
    await sending;
    await stale.apply();
    assert.equal(stale.calls.length, 0);
    assert.match(stale.last().notice, /重新生成/);
    assert.equal(stale.workspace.docs.B.cells.A1, '原始 B');
  }
  const afterPreview = createHarness();
  await afterPreview.generate([update]);
  afterPreview.switchDoc('B', false);
  await afterPreview.apply();
  assert.equal(afterPreview.calls.length, 0);
  checks.assistantCrossDocumentViewAndRevisionGuard = true;

  for (const change of [(h) => h.edit('用户后续编辑'), (h) => h.switchDoc('B', false), (h) => h.switchView('home')]) {
    const guarded = createHarness();
    await guarded.generate([update]);
    const message = await guarded.apply();
    change(guarded);
    const before = JSON.stringify(guarded.workspace);
    await guarded.controller.undoProposal(message.undo.id);
    assert.equal(JSON.stringify(guarded.workspace), before);
    assert.equal(guarded.restores, 0);
    assert.match(message.notice, /不能撤回/);
  }
  checks.assistantUndoProtectsSubsequentEditsAndOtherDocuments = true;

  const returned = createHarness();
  await returned.generate([update]);
  const returnedMessage = await returned.apply();
  returned.switchDoc('B', false);
  returned.controller.syncAssistant();
  // Per-document revisions can remain unchanged for A while B is edited.
  returned.workspace.docs.B.cells.A1 = '另一标签的新修改';
  returned.switchDoc('A', false);
  returned.controller.syncAssistant();
  await returned.controller.undoProposal(returnedMessage.undo.id);
  assert.equal(returned.restores, 0);
  assert.equal(returned.workspace.docs.B.cells.A1, '另一标签的新修改');
  checks.assistantUndoDoesNotReviveAfterLeavingDocument = true;

  for (const [type, command, args] of [
    ['writer', 'update_writer', { text: 'AI 文字' }],
    ['slides', 'update_slides', { slides: [{ title: 'AI 演示' }] }],
    ['markdown', 'update_markdown', { markdown: '# AI 笔记' }]
  ]) {
    const editor = createHarness();
    editor.workspace.docs.A.type = type;
    editor.switchDoc('A');
    await editor.generate([{ command, args }]);
    const message = await editor.apply();
    assert.ok(message.undo);
    assert.deepEqual(editor.workspace.docs.A[Object.keys(args)[0]], Object.values(args)[0]);
    await editor.controller.undoProposal(message.undo.id);
    assert.equal(editor.restores, 1);
  }
  checks.assistantWriterSlidesMarkdownApplyAndUndo = true;

  const creating = createHarness();
  await creating.generate([create, update]);
  const createdMessage = await creating.apply();
  assert.equal(creating.calls[1].id, creating.workspace.activeId);
  assert.equal(creating.workspace.docs.A.cells.A1, '原始 A');
  assert.equal(creating.workspace.docs[creating.workspace.activeId].cells.A1, 'AI 修改');
  await creating.controller.undoProposal(createdMessage.undo.id);
  assert.equal(creating.workspace.activeId, 'A');
  assert.deepEqual(creating.workspace.tabs, ['A', 'B']);
  assert.deepEqual(Object.keys(creating.workspace.docs), ['A', 'B']);
  checks.assistantCreateTargetsNewDocumentAndUndoRestoresTabs = true;

  for (const actions of [[update, update], [create, update], [update, { command: 'update_writer', args: { text: '错误类型' } }]]) {
    const rollback = createHarness();
    const before = JSON.stringify(rollback.workspace);
    rollback.setFailure(2);
    await rollback.generate(actions);
    await rollback.apply();
    assert.equal(JSON.stringify(rollback.workspace), before);
    assert.equal(rollback.restores, 1);
    assert.match(rollback.last().notice, /已撤回本次全部修改/);
    assert.ok(!rollback.last().undo);
    assert.equal(rollback.last().actions.length, 0);
  }
  checks.assistantAtomicRollbackAndPerActionTypeCheck = true;

  const unavailable = createHarness();
  unavailable.context.window.jianzuoApp.captureWorkspaceCheckpoint = undefined;
  await unavailable.generate([update]);
  await unavailable.apply();
  assert.equal(unavailable.calls.length, 0);
  assert.match(unavailable.last().notice, /不支持安全回滚/);
  const restoreFailure = createHarness();
  restoreFailure.context.window.jianzuoApp.restoreWorkspaceCheckpoint = () => { throw new Error('模拟恢复失败'); };
  restoreFailure.setFailure(2);
  await restoreFailure.generate([update, update]);
  await restoreFailure.apply();
  assert.match(restoreFailure.last().notice, /恢复检查点也失败/);
  assert.ok(restoreFailure.last().failed && !restoreFailure.last().undo);
  checks.assistantFailsClosedWithoutCheckpointAndReportsRestoreErrors = true;

  const changedDuringAction = createHarness();
  changedDuringAction.setAfterAction(() => { changedDuringAction.switchDoc('B', false); });
  await changedDuringAction.generate([create, update]);
  await changedDuringAction.apply();
  assert.equal(changedDuringAction.calls.length, 1);
  assert.equal(changedDuringAction.restores, 1);
  assert.equal(changedDuringAction.workspace.activeId, 'A');
  checks.assistantDetectsUnexpectedTargetDuringAction = true;

  const stopped = createHarness();
  await stopped.generate([update]);
  const late = deferred();
  stopped.setResponse(() => late.promise);
  const oldRequest = stopped.send();
  await until(() => stopped.modelCalls.length === 2);
  stopped.panel.querySelector('[data-ai-stop]').listeners.click();
  assert.ok(stopped.controller.currentSession().messages.every((message) => !message.proposal));
  const fresh = deferred();
  stopped.setResponse(() => fresh.promise);
  const freshRequest = stopped.send();
  await until(() => stopped.modelCalls.length === 3);
  late.resolve({ content: JSON.stringify({ reply: '不应出现的旧回复', actions: [update] }) });
  await oldRequest;
  assert.ok(stopped.controller.pending);
  assert.ok(!JSON.stringify(stopped.controller.currentSession()).includes('不应出现'));
  fresh.resolve({ content: '新聊天回复' });
  await freshRequest;
  assert.equal(stopped.last().content, '新聊天回复');
  assert.equal(stopped.calls.length, 0);
  checks.assistantStopDiscardsLateResponseAndPreservesNewRequest = true;

  const deleted = createHarness();
  const lateDeleted = deferred();
  deleted.setResponse(() => lateDeleted.promise);
  const deletedRequest = deleted.send();
  await until(() => deleted.modelCalls.length === 1);
  const deletedId = deleted.controller.currentSession().id;
  // Only the explicit session-deletion confirmation is accepted, not action confirms.
  deleted.context.window.confirm = (text) => text === '删除这个 AI 会话吗？';
  deleted.panel.querySelectorAll('[data-ai-delete]')[0].listeners.click();
  lateDeleted.resolve({ content: JSON.stringify({ reply: '已删除会话的回复', actions: [update] }) });
  await deletedRequest;
  assert.ok(deleted.controller.sessions.every((session) => session.id !== deletedId));
  assert.ok(![...deleted.storage.values()][0].includes('已删除会话的回复'));
  assert.equal(deleted.calls.length, 0);
  checks.assistantDeletedSessionCannotResurrect = true;

  const readiness = createHarness();
  await readiness.generate([update]);
  const ready = deferred();
  readiness.setReady(() => ready.promise);
  const applying = readiness.apply();
  assert.equal(readiness.captures, 0);
  readiness.edit('导入或编辑改变版本');
  ready.resolve();
  await applying;
  assert.equal(readiness.calls.length, 0);
  assert.equal(readiness.captures, 0);
  checks.assistantRechecksAfterReadiness = true;

  const stopBeforeReady = createHarness();
  const readyAfterStop = deferred();
  stopBeforeReady.setReady(() => readyAfterStop.promise);
  const waitingRequest = stopBeforeReady.send();
  stopBeforeReady.panel.querySelector('[data-ai-stop]').listeners.click();
  readyAfterStop.resolve();
  await waitingRequest;
  assert.equal(stopBeforeReady.modelCalls.length, 0);
  assert.equal(stopBeforeReady.calls.length, 0);
  checks.assistantStopBeforeRequestDoesNotSend = true;

  const persisted = createHarness();
  await persisted.generate([update]);
  persisted.controller.loadSessions();
  assert.ok(!persisted.last().proposal && !persisted.last().undo);
  assert.match(persisted.last().notice, /重新生成/);
  await persisted.generate([]);
  assert.equal(persisted.last().content, '预览回复');
  assert.ok(!persisted.last().proposal);
  assert.equal(persisted.calls.length, 0);
  checks.assistantPersistenceIsNonExecutableAndPureChatUnaffected = true;
}

try {
  await verifyAssistantController();
  const context = buildDocumentContext({ type: 'sheet', name: '测试表', activeSheet: '数据', selection: 'A1:B2', sheets: [{ name: '数据', rows: 200, cols: 20, cells: { A1: '名称', B1: '数量', A2: '甲', B2: 12 } }] });
  checks.context = context.length <= 24000 && context.includes('A1') && context.includes('数量');
  const markdownContext = buildDocumentContext({ type: 'markdown', name: '测试笔记', markdown: '# 标题\n\n正文', headings: 1 });
  checks.markdownContext = markdownContext.includes('"type":"markdown"') && markdownContext.includes('# 标题');
  const messages = buildAiMessages([{ role: 'user', content: '之前的问题' }, { role: 'assistant', content: '之前的回答' }], context, '现在整理');
  checks.messages = messages.filter((item) => item.role === 'user').length === 2 && messages[0].content.includes('不能读取文件路径');

  const plan = parseAiResponse('```json\n{"reply":"已整理","actions":[{"command":"update_sheet","args":{"cells":{"A1":" 名称 "},"styles":{"A1":{"bold":true,"fill":"E7EEE8"}},"conditionalFormats":[{"range":"A1:A10","type":"duplicate","fill":"F4E8D4"}]}}]}\n```');
  checks.validPlan = plan.reply === '已整理' && plan.actions.length === 1;
  const markdownPlan = parseAiResponse(JSON.stringify({ reply: '已更新', actions: [{ command: 'update_markdown', args: { markdown: '# 新标题', append: false } }] }));
  checks.markdownPlan = markdownPlan.actions[0]?.command === 'update_markdown';
  const markdownCreate = parseAiResponse(JSON.stringify({ actions: [{ command: 'create_document', args: { type: 'markdown', title: '新笔记' } }] }));
  checks.markdownCreate = markdownCreate.actions[0]?.args.type === 'markdown';
  checks.plainReply = parseAiResponse('你好').actions.length === 0;
  assert.throws(() => parseAiResponse('{"reply":"x","actions":[{"command":"save_active","args":{}}]}'), /不允许/);
  assert.throws(() => parseAiResponse('{"reply":"x","actions":[{"command":"update_sheet","args":{"path":"C:/x.xlsx"}}]}'), /不允许的参数/);
  assert.throws(() => parseAiResponse('{"reply":"x","actions":[{"command":"update_sheet","args":{"cells":{"A1":{"nested":true}}}}]}'), /单元格引用或值/);
  assert.throws(() => parseAiResponse('{"reply":"x","actions":[{"command":"update_sheet","args":{"styles":{"A1":{"color":"red;position:fixed"}}}}]}'), /颜色无效/);
  assert.throws(() => parseAiResponse('{"reply":"x","actions":[{"command":"update_sheet","args":{"cells":{"a1":1}}}]}'), /单元格引用或值/);
  assert.throws(() => parseAiResponse(JSON.stringify({ reply: 'x', actions: [{ command: 'update_writer', args: { html: 1, text: 'ok' } }] })), /文字内容格式/);
  assert.throws(() => parseAiResponse(JSON.stringify({ actions: [{ command: 'update_markdown', args: { markdown: '# 标题', append: 'yes' } }] })), /追加参数无效/);
  assert.throws(() => parseAiResponse(JSON.stringify({ actions: [{ command: 'update_markdown', args: { markdown: '# 标题', path: 'C:/x.md' } }] })), /不允许的参数/);
  assert.throws(() => parseAiResponse(JSON.stringify({ reply: 'x', actions: [{ command: 'update_sheet', args: { conditionalFormats: [{ range: 'A1:A2', type: 'text', value: {}, fill: 'F4E8D4' }] } }] })), /条件格式值无效/);
  assert.throws(() => parseAiResponse('{"actions":[{"command":"update_sheet","args":{"__proto__":{"polluted":true}}}]}'), /不安全字段/);
  assert.throws(() => parseAiResponse(JSON.stringify({ actions: Array.from({ length: 11 }, () => ({ command: 'update_sheet', args: { cells: { A1: 1 } } })) })), /操作数量过多/);
  checks.actionWhitelist = true;

  assert.equal(normalizeEndpoint('http://127.0.0.1:8000/v1'), 'http://127.0.0.1:8000/v1/chat/completions');
  assert.equal(normalizeEndpoint('https://example.test/v1/chat/completions'), 'https://example.test/v1/chat/completions');
  assert.throws(() => normalizeEndpoint('http://169.254.169.254/latest'), /不允许访问/);
  assert.throws(() => normalizeEndpoint('file:///tmp/model'), /HTTP/);
  checks.endpointValidation = true;

  let captured;
  globalThis.fetch = async (url, options) => {
    captured = { url, options, body: JSON.parse(options.body) };
    return { ok: true, text: async () => JSON.stringify({ choices: [{ message: { content: '{"reply":"完成","actions":[]}' } }] }) };
  };
  const service = createAiService({ userDataPath: temp, safeStorage });
  await service.loadConfig();
  const saved = await service.saveConfig({ baseUrl: 'http://127.0.0.1:8000/v1', model: 'local-model', apiKey: 'test-secret-value', temperature: 0.4, maxTokens: 1024 });
  checks.secretNotReturned = !JSON.stringify(saved).includes('test-secret-value') && !('apiKey' in saved) && !('keyEncrypted' in saved);
  const stored = await fs.readFile(path.join(temp, 'ai-model.json'), 'utf8');
  checks.secretEncryptedAtRest = !stored.includes('test-secret-value') && stored.includes('keyEncrypted');
  const reloaded = createAiService({ userDataPath: temp, safeStorage });
  await reloaded.loadConfig();
  const response = await reloaded.chat({ requestId: 'test-request', messages: [{ role: 'user', content: 'hello' }] });
  checks.openAiCompatibleCall = captured.url.endsWith('/v1/chat/completions') && captured.options.headers.Authorization === 'Bearer test-secret-value' && captured.body.model === 'local-model' && response.content.includes('完成');
  await assert.rejects(() => reloaded.chat({ messages: [{ role: 'tool', content: 'bad' }] }), /消息格式/);
  checks.messageValidation = true;
  globalThis.fetch = async () => new Response('x'.repeat(2 * 1024 * 1024 + 1), { status: 200 });
  await assert.rejects(() => reloaded.chat({ messages: [{ role: 'user', content: 'large response' }] }), /响应内容过大/);
  checks.responseSizeLimit = true;
  globalThis.fetch = async (_url, { signal }) => new Promise((resolve, reject) => {
    if (signal.aborted) reject(Object.assign(new Error('aborted'), { name: 'AbortError' }));
    else signal.addEventListener('abort', () => reject(Object.assign(new Error('aborted'), { name: 'AbortError' })), { once: true });
  });
  const cancelledRequest = reloaded.chat({ requestId: 'cancel-test', messages: [{ role: 'user', content: 'wait' }] });
  reloaded.cancel('cancel-test');
  await assert.rejects(cancelledRequest, /已取消/);
  checks.cancellation = true;
  await reloaded.clearConfig();
  checks.clearConfig = !(await fs.stat(path.join(temp, 'ai-model.json')).catch(() => null));
} finally {
  globalThis.fetch = originalFetch;
  await fs.rm(temp, { recursive: true, force: true });
}

const passed = Object.values(checks).every(Boolean);
const output = { label: process.argv.slice(2).find((arg) => arg !== '--no-report') || 'ai-logic', checks, passed };
if (!process.argv.includes('--no-report')) await fs.writeFile(path.join(artifacts, `${output.label}.json`), JSON.stringify(output, null, 2));
console.log(JSON.stringify(output, null, 2));
if (!passed) process.exitCode = 1;
