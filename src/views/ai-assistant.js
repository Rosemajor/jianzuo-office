import { icon } from '../icons.js';
import { handleMcpCommand } from '../mcp-bridge.js';
import { buildAiMessages, buildDocumentContext, describeAiAction, parseAiResponse } from '../lib/ai.js';
import { relativeTime } from '../store.js';
import { toast } from '../file-utils.js';

const STORAGE_KEY = 'jianzuo.ai.sessions.v1';
const TYPE_LABELS = { writer: '文字', sheet: '表格', slides: '演示', pdf: 'PDF', markdown: 'Markdown' };
let root = null;
let open = false;
let sessions = [];
let activeSessionId = '';
let pendingRequest = null;
let applyingProposal = null;
let config = null;
const ACTION_VIEWS = { update_writer: 'writer', update_sheet: 'sheet', update_slides: 'slides', update_markdown: 'markdown' };
const STALE_PROPOSAL = '文档或视图已切换，或内容已发生变化。为避免覆盖修改，请重新生成方案。';

function documentBinding() {
  const app = window.jianzuoApp;
  return { documentId: app?.activeDoc?.id ?? null, view: app?.currentView, revision: app?.documentRevision };
}

function sameDocument(left, right) {
  return left.documentId === right.documentId && left.view === right.view;
}

function matchesBinding(binding) {
  const current = documentBinding();
  return Number.isFinite(binding.revision) && sameDocument(binding, current) && binding.revision === current.revision;
}

function assertBinding(binding) {
  if (!matchesBinding(binding)) throw new Error(STALE_PROPOSAL);
}

function requestIsActive(request, session) {
  return pendingRequest === request && sessions.includes(session);
}

function discardProposals(session, notice = '已取消修改，未应用方案。') {
  for (const message of session.messages) {
    if (!message.proposal) continue;
    delete message.proposal;
    message.notice = notice;
  }
}

function stopSession(session, deleting = false) {
  discardProposals(session);
  if (pendingRequest?.sessionId !== session.id) return;
  const request = pendingRequest;
  // Invalidate locally first: cancellation IPC may fail or race with a completed response.
  pendingRequest = null;
  session.pending = false;
  if (!deleting) session.messages.push({ role: 'assistant', content: '已停止生成。', createdAt: Date.now() });
  const reportCancelFailure = (error) => toast(`已停止应用响应，但模型请求取消失败：${error.message}`, 'error');
  try { Promise.resolve(window.jianzuo?.cancelAi?.(request.id)).catch(reportCancelFailure); }
  catch (error) { reportCancelFailure(error); }
}

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' })[character]);
}

function loadSessions() {
  try {
    const stored = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
    sessions = Array.isArray(stored) ? stored.filter((item) => item && typeof item.id === 'string' && Array.isArray(item.messages)).slice(0, 30).map((item) => ({
      id: item.id,
      title: typeof item.title === 'string' ? item.title.slice(0, 100) : '新会话',
      createdAt: Number.isFinite(item.createdAt) ? item.createdAt : Date.now(),
      updatedAt: Number.isFinite(item.updatedAt) ? item.updatedAt : Date.now(),
      messages: item.messages.filter((message) => message && ['user', 'assistant'].includes(message.role) && typeof message.content === 'string').slice(-100).map((message) => ({
        role: message.role, content: message.content.slice(0, 12000),
        actions: Array.isArray(message.actions) ? message.actions.filter((action) => typeof action === 'string').slice(0, 20) : [],
        notice: typeof message.notice === 'string' ? message.notice.slice(0, 2000) : '',
        failed: Boolean(message.failed), createdAt: Number.isFinite(message.createdAt) ? message.createdAt : Date.now()
      }))
    })) : [];
  } catch { sessions = []; }
  if (!sessions.length) sessions = [createSession()];
  activeSessionId = sessions[0].id;
  saveSessions();
}

function saveSessions() {
  const stored = sessions.slice(0, 30).map(({ pending, ...session }) => ({
    ...session,
    // Executable proposals and opaque undo checkpoints stay in memory only.
    messages: session.messages.slice(-100).map(({ role, content, actions, notice, failed, createdAt, proposal, undo }) => ({
      role, content, actions: actions || [], failed: Boolean(failed), createdAt,
      notice: proposal ? '此方案未应用；重新打开应用后需重新生成。' : undo ? '修改已应用；重新打开应用后无法撤回本次修改。' : notice || ''
    }))
  }));
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(stored));
  } catch (error) {
    if (error.name !== 'QuotaExceededError') throw error;
    if (sessions.length > 1) {
      sessions.pop();
      saveSessions();
      toast('本地存储空间不足，已移除最早的 AI 会话');
      return;
    }
    if (currentSession().messages.length > 20) {
      currentSession().messages = currentSession().messages.slice(-20);
      saveSessions();
      toast('本地存储空间不足，已清理当前会话的较早消息');
      return;
    }
    throw error;
  }
}

function createSession() {
  const now = Date.now();
  return { id: crypto.randomUUID(), title: '新会话', createdAt: now, updatedAt: now, messages: [] };
}

function currentSession() {
  return sessions.find((session) => session.id === activeSessionId) || sessions[0];
}

function documentLabel() {
  const doc = window.jianzuoApp?.activeDoc;
  const view = window.jianzuoApp?.currentView;
  if (doc && doc.type === view && TYPE_LABELS[view]) return `${TYPE_LABELS[view]} · ${doc.name}`;
  return view && TYPE_LABELS[view] ? `${TYPE_LABELS[view]} · 未命名文档` : '未打开文档';
}

function quickPrompts() {
  const view = window.jianzuoApp?.currentView;
  if (view === 'sheet') return ['整理当前表格，统一日期和数字格式', '为当前表添加标题行并设置表头样式', '找出重复数据并标记条件格式', '根据当前数据写一个汇总公式'];
  if (view === 'writer') return ['润色当前文档，保留原意', '把当前内容整理成会议纪要', '为当前文档生成一份行动清单'];
  if (view === 'slides') return ['把当前演示整理成 5 页产品介绍', '精简每页要点并补充演讲备注', '为当前演示生成总结页'];
  if (view === 'markdown') return ['整理当前 Markdown 的标题层级', '把当前内容改写成清晰的教程', '为当前笔记补充待办清单和代码示例'];
  return ['新建一份项目计划表格', '创建一份产品介绍演示', '新建文档并撰写周报模板'];
}

function sessionMarkup(session) {
  return `
    <div class="ai-assistant-layer" hidden>
      <div class="ai-assistant-backdrop" data-ai-close></div>
      <aside class="ai-assistant-panel" role="dialog" aria-modal="true" aria-label="AI 文档助手">
        <header class="ai-assistant-header">
          <div class="ai-assistant-brand"><span>${icon('spark', 20)}</span><div><strong>AI 文档助手</strong><small>在你的模型里，直接处理当前文档</small></div></div>
          <button class="icon-button" data-ai-close aria-label="关闭">${icon('close', 18)}</button>
        </header>
        <div class="ai-assistant-body">
          <nav class="ai-session-sidebar" aria-label="AI 会话">
            <button class="ai-new-session" data-ai-new>${icon('plus', 16)}新建会话</button>
            <div class="ai-session-list">${sessions.map((item) => `<div class="ai-session-item ${item.id === session.id ? 'is-active' : ''}"><button data-ai-session="${escapeHtml(item.id)}"><span>${escapeHtml(item.title)}</span><small>${relativeTime(item.updatedAt)}</small></button><button class="ai-session-delete" data-ai-delete="${escapeHtml(item.id)}" aria-label="删除会话">${icon('trash', 13)}</button></div>`).join('')}</div>
            <button class="ai-settings-link" data-ai-settings>${icon('settings', 15)}AI 模型设置</button>
          </nav>
          <section class="ai-chat">
            <div class="ai-context-bar"><span class="ai-context-dot"></span><span data-ai-document-name>${escapeHtml(documentLabel())}</span><small>仅当前文档</small></div>
            <div class="ai-config-banner" data-ai-config-banner hidden></div>
            <div class="ai-messages" data-ai-messages>${messagesMarkup(session)}</div>
            <div class="ai-composer">
              <div class="ai-quick-prompts">${quickPrompts().map((prompt) => `<button data-ai-prompt="${escapeHtml(prompt)}">${escapeHtml(prompt)}</button>`).join('')}</div>
              <div class="ai-input-wrap"><textarea data-ai-input rows="1" maxlength="8000" placeholder="描述你想创建、整理或修改的内容…" aria-label="发送给 AI 的消息"></textarea><button class="ai-send" data-ai-send aria-label="发送">${icon('arrow', 18)}</button><button class="ai-stop" data-ai-stop ${session.pending ? '' : 'hidden'} aria-label="停止">${icon('close', 16)}</button></div>
              <div class="ai-composer-note"><span>Enter 发送 · Shift + Enter 换行</span><span>AI 操作不会自动保存文件</span></div>
            </div>
          </section>
        </div>
      </aside>
    </div>`;
}

function messagesMarkup(session) {
  if (!session.messages.length && !session.pending) {
    return `<div class="ai-empty-state"><div class="ai-empty-mark">${icon('spark', 28)}</div><h3>从当前文档开始</h3><p>可以让 AI 建表、整理数据、写公式、润色文字、整理 Markdown 或调整演示内容。发送前会附上必要的当前文档内容。</p><div class="ai-empty-context">${icon('shield', 14)}不读取其他文件，不自动保存</div></div>`;
  }
  return session.messages.map((message) => {
    const own = message.role === 'user';
    const actionHtml = message.actions?.length ? `<div class="ai-action-results ${message.failed ? 'has-failure' : ''}">${message.actions.map((action) => `<span>${icon(message.failed ? 'close' : 'check', 12)}${escapeHtml(action)}</span>`).join('')}</div>` : '';
    const proposal = message.proposal;
    const previewHtml = proposal ? `<section class="ai-action-preview" aria-label="修改预览">
      <strong>修改预览 · 尚未应用</strong>
      <p>请核对以下操作及参数；新建文档将切换目标，后续操作作用于新文档。不会自动保存文件。</p>
      <ol>${proposal.actions.map((action) => `<li><strong>${escapeHtml(describeAiAction(action))}</strong><pre class="ai-action-args" style="white-space:pre-wrap;overflow-wrap:anywhere;max-height:240px;overflow:auto">${escapeHtml(JSON.stringify(action.args, null, 2))}</pre></li>`).join('')}</ol>
      <div class="ai-proposal-actions"><button type="button" class="button button-primary button-compact" data-ai-apply="${escapeHtml(proposal.id)}" ${applyingProposal || pendingRequest ? 'disabled' : ''}>应用修改</button> <button type="button" class="button button-ghost button-compact" data-ai-cancel="${escapeHtml(proposal.id)}" ${applyingProposal || pendingRequest ? 'disabled' : ''}>取消</button></div>
    </section>` : '';
    const undoHtml = message.undo ? `<button type="button" class="button button-ghost button-compact" data-ai-undo="${escapeHtml(message.undo.id)}" ${applyingProposal || pendingRequest ? 'disabled' : ''}>撤回本次修改</button>` : '';
    const noticeHtml = message.notice ? `<p class="ai-proposal-status" role="status">${escapeHtml(message.notice)}</p>` : '';
    return `<article class="ai-message ${own ? 'is-user' : 'is-assistant'} ${message.failed ? 'is-error' : ''}"><div class="ai-message-avatar">${own ? '你' : icon('spark', 14)}</div><div class="ai-message-content"><div class="ai-message-text">${escapeHtml(message.content).replace(/\n/g, '<br>')}</div>${previewHtml}${actionHtml}${noticeHtml}${undoHtml}</div></article>`;
  }).join('') + (session.pending ? `<article class="ai-message is-assistant"><div class="ai-message-avatar">${icon('spark', 14)}</div><div class="ai-message-content"><div class="ai-thinking"><i></i><i></i><i></i><span>正在理解文档并生成操作…</span></div></div></article>` : '');
}

function ensureRoot() {
  if (root) return root;
  root = document.createElement('div');
  root.id = 'ai-assistant-root';
  document.body.append(root);
  return root;
}

function bindPanel() {
  root.querySelectorAll('[data-ai-close]').forEach((button) => button.addEventListener('click', closeAssistant));
  root.querySelector('[data-ai-new]')?.addEventListener('click', () => {
    const session = createSession();
    sessions.unshift(session);
    activeSessionId = session.id;
    saveSessions();
    renderPanel();
    root.querySelector('[data-ai-input]')?.focus();
  });
  root.querySelectorAll('[data-ai-session]').forEach((button) => button.addEventListener('click', () => {
    activeSessionId = button.dataset.aiSession;
    renderPanel();
  }));
  root.querySelectorAll('[data-ai-delete]').forEach((button) => button.addEventListener('click', () => {
    if (!window.confirm('删除这个 AI 会话吗？')) return;
    const deleted = sessions.find((session) => session.id === button.dataset.aiDelete);
    if (deleted) stopSession(deleted, true);
    sessions = sessions.filter((session) => session.id !== button.dataset.aiDelete);
    if (!sessions.length) sessions = [createSession()];
    if (activeSessionId === button.dataset.aiDelete) activeSessionId = sessions[0].id;
    saveSessions();
    renderPanel();
  }));
  root.querySelector('[data-ai-settings]')?.addEventListener('click', () => {
    closeAssistant();
    window.jianzuoApp.navigate('settings');
  });
  root.querySelectorAll('[data-ai-prompt]').forEach((button) => button.addEventListener('click', () => {
    const input = root.querySelector('[data-ai-input]');
    input.value = button.dataset.aiPrompt;
    resizeInput(input);
    input.focus();
  }));
  const input = root.querySelector('[data-ai-input]');
  input?.addEventListener('input', () => resizeInput(input));
  input?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      sendMessage();
    }
  });
  root.querySelector('[data-ai-send]')?.addEventListener('click', sendMessage);
  root.querySelector('[data-ai-stop]')?.addEventListener('click', () => {
    stopSession(currentSession());
    saveSessions();
    renderPanel();
  });
  root.querySelectorAll('[data-ai-apply]').forEach((button) => button.addEventListener('click', () => applyProposal(button.dataset.aiApply)));
  root.querySelectorAll('[data-ai-cancel]').forEach((button) => button.addEventListener('click', () => {
    if (applyingProposal) return;
    const message = currentSession().messages.find((item) => item.proposal?.id === button.dataset.aiCancel);
    if (!message) return;
    delete message.proposal;
    message.notice = '已取消修改，未应用方案。';
    saveSessions();
    renderPanel();
  }));
  root.querySelectorAll('[data-ai-undo]').forEach((button) => button.addEventListener('click', () => undoProposal(button.dataset.aiUndo)));
  refreshConfig();
  requestAnimationFrame(() => root.querySelector('[data-ai-messages]')?.scrollTo({ top: root.querySelector('[data-ai-messages]').scrollHeight }));
}

function resizeInput(input) {
  input.style.height = 'auto';
  input.style.height = `${Math.min(140, input.scrollHeight)}px`;
}

function renderPanel() {
  if (!root) return;
  const session = currentSession();
  root.innerHTML = sessionMarkup(session);
  root.querySelector('.ai-assistant-layer').hidden = !open;
  bindPanel();
  syncAssistant();
}

async function refreshConfig() {
  const banner = root?.querySelector('[data-ai-config-banner]');
  if (!banner) return;
  if (!window.jianzuo?.getAiStatus) {
    banner.hidden = false;
    banner.innerHTML = '仅桌面版支持 AI 对话。';
    return;
  }
  try {
    config = await window.jianzuo.getAiStatus();
    const ready = Boolean(config.baseUrl && config.model);
    banner.hidden = ready;
    banner.innerHTML = ready ? '' : `<span>尚未配置 AI 模型，请先在设置中填写 API 地址和模型名称。</span><button data-ai-settings>前往设置</button>`;
    banner.querySelector('[data-ai-settings]')?.addEventListener('click', () => {
      closeAssistant();
      window.jianzuoApp.navigate('settings');
    });
  } catch (error) {
    banner.hidden = false;
    banner.innerHTML = `AI 配置读取失败：${escapeHtml(error.message || '未知错误')}`;
  }
}

async function sendMessage() {
  if (pendingRequest || applyingProposal) return;
  const input = root?.querySelector('[data-ai-input]');
  const text = input?.value.trim();
  if (!text) return;
  if (!window.jianzuo?.chatWithAi) {
    toast('仅桌面版支持 AI 对话', 'error');
    return;
  }
  const session = currentSession();
  const origin = documentBinding();
  const history = session.messages.map(({ role, content }) => ({ role, content }));
  if (session.messages[0]?.role !== 'user' && session.title === '新会话') session.title = text.slice(0, 24);
  session.messages.push({ role: 'user', content: text, createdAt: Date.now() });
  session.pending = true;
  session.updatedAt = Date.now();
  const request = { id: crypto.randomUUID(), sessionId: session.id };
  pendingRequest = request;
  saveSessions();
  renderPanel();
  try {
    if (!config?.baseUrl || !config?.model) {
      await refreshConfig();
      if (!requestIsActive(request, session)) return;
      if (!config?.baseUrl || !config?.model) throw new Error('请先完成 AI 模型设置');
    }
    await window.jianzuoApp.waitForActiveDocument?.();
    if (!requestIsActive(request, session)) return;
    if (!sameDocument(origin, documentBinding())) throw new Error(STALE_PROPOSAL);
    // Capture the identity and revision of the exact context, before any model await.
    const binding = documentBinding();
    const snapshot = await handleMcpCommand('get_active_document');
    if (!requestIsActive(request, session)) return;
    const afterSnapshot = documentBinding();
    if (!sameDocument(binding, afterSnapshot) || binding.revision !== afterSnapshot.revision) throw new Error(STALE_PROPOSAL);
    const context = buildDocumentContext(snapshot);
    const messages = buildAiMessages(history, context, text);
    const response = await window.jianzuo.chatWithAi({ requestId: request.id, messages });
    if (!requestIsActive(request, session)) return;
    const plan = parseAiResponse(response.content);
    const message = { role: 'assistant', content: plan.reply, actions: [], failed: false, createdAt: Date.now() };
    if (plan.actions.length) {
      message.proposal = { id: crypto.randomUUID(), binding, actions: plan.actions };
      message.notice = '请先预览并点击“应用修改”；当前尚未修改任何文档。';
    }
    session.messages.push(message);
  } catch (error) {
    if (!requestIsActive(request, session)) return;
    const cancelled = String(error.message || '').includes('已取消');
    session.messages.push({ role: 'assistant', content: cancelled ? '已停止生成。' : error.message || 'AI 处理失败，请重试。', actions: [], failed: !cancelled, createdAt: Date.now() });
  } finally {
    // A stopped/deleted request must not clear a newer request or resurrect its session.
    if (requestIsActive(request, session)) {
      session.pending = false;
      session.updatedAt = Date.now();
      pendingRequest = null;
      saveSessions();
      if (open) renderPanel();
    }
  }
}

async function applyProposal(id) {
  if (applyingProposal || pendingRequest) return;
  const session = currentSession();
  const message = session.messages.find((item) => item.proposal?.id === id);
  if (!message) return;
  const proposal = message.proposal;
  const app = window.jianzuoApp;
  let checkpoint;
  let checkpointCaptured = false;
  let releaseTransaction;
  applyingProposal = proposal;
  message.notice = '正在应用修改…';
  renderPanel();
  const assertLive = () => {
    if (!sessions.includes(session) || message.proposal !== proposal) throw new Error('已取消修改');
  };
  try {
    assertBinding(proposal.binding);
    await app.waitForActiveDocument?.();
    assertLive();
    assertBinding(proposal.binding);
    if (typeof app.captureWorkspaceCheckpoint !== 'function' || typeof app.restoreWorkspaceCheckpoint !== 'function') throw new Error('当前版本不支持安全回滚，未应用修改。');
    const { actions } = parseAiResponse(JSON.stringify({ actions: proposal.actions }));
    checkpoint = app.captureWorkspaceCheckpoint();
    releaseTransaction = app.beginWorkspaceTransaction();
    checkpointCaptured = true;
    let target = proposal.binding;
    for (const action of actions) {
      assertLive();
      assertBinding(target);
      const requiredView = ACTION_VIEWS[action.command];
      if (requiredView && (!target.documentId || target.view !== requiredView || app.activeDoc?.type !== requiredView)) throw new Error(`当前打开的不是${TYPE_LABELS[requiredView]}文档，请重新生成方案。`);
      // Capture the new ID before readiness yields control to other events.
      const execution = handleMcpCommand(action.command, action.args);
      const created = action.command === 'create_document' ? documentBinding() : null;
      const result = await execution;
      assertLive();
      if (result?.ok === false || result?.error) throw new Error(result.error || '文档操作失败');
      if (created) {
        if (!created.documentId || created.documentId === target.documentId || created.view !== action.args.type || !sameDocument(created, documentBinding())) throw new Error(STALE_PROPOSAL);
      } else if (!sameDocument(target, documentBinding())) {
        throw new Error(STALE_PROPOSAL);
      }
      target = documentBinding();
      assertBinding(target);
    }
    delete message.proposal;
    // Keep one undo checkpoint: older ones must never erase later applications.
    for (const item of sessions) for (const previous of item.messages) delete previous.undo;
    message.undo = { id: proposal.id, checkpoint, binding: target };
    message.actions = actions.map(describeAiAction);
    message.notice = '修改已应用，尚未自动保存文件。可在继续编辑前撤回本次修改。';
    message.failed = false;
  } catch (error) {
    let rollbackError;
    if (checkpointCaptured) {
      try { app.restoreWorkspaceCheckpoint(checkpoint); }
      catch (failure) { rollbackError = failure; }
    }
    delete message.proposal;
    message.actions = [];
    message.failed = true;
    message.notice = rollbackError
      ? `应用失败：${error.message || '未知错误'}；恢复检查点也失败：${rollbackError.message || '未知错误'}。请立即检查文档。`
      : `${checkpointCaptured ? '应用失败，已撤回本次全部修改。' : '未应用修改。'}${error.message || '请重试。'}`;
    if (!sessions.includes(session)) toast(message.notice, 'error');
  } finally {
    releaseTransaction?.();
    applyingProposal = null;
    session.updatedAt = Date.now();
    saveSessions();
    if (open) renderPanel();
  }
}

async function undoProposal(id) {
  if (applyingProposal || pendingRequest) return;
  const session = currentSession();
  const message = session.messages.find((item) => item.undo?.id === id);
  if (!message) return;
  const undo = message.undo;
  applyingProposal = undo;
  renderPanel();
  try {
    if (undo.invalidated || !matchesBinding(undo.binding)) throw new Error('文档或视图已切换，或应用后已有新修改，不能撤回，以免覆盖后续编辑。');
    await window.jianzuoApp.waitForActiveDocument?.();
    if (!sessions.includes(session) || message.undo !== undo) return;
    if (undo.invalidated || !matchesBinding(undo.binding)) throw new Error('文档或视图已切换，或应用后已有新修改，不能撤回，以免覆盖后续编辑。');
    window.jianzuoApp.restoreWorkspaceCheckpoint(undo.checkpoint);
    message.actions = [];
    message.notice = '已撤回本次全部修改，并恢复原文档与打开的标签页。';
    message.failed = false;
  } catch (error) {
    message.notice = `未撤回修改：${error.message || '恢复失败，请检查文档。'}`;
    message.failed = true;
  } finally {
    delete message.undo;
    applyingProposal = null;
    saveSessions();
    if (open) renderPanel();
  }
}

export function openAssistant() {
  if (!sessions.length) loadSessions();
  open = true;
  ensureRoot();
  renderPanel();
  root.querySelector('.ai-assistant-layer').hidden = false;
  syncAssistant();
  requestAnimationFrame(() => root.querySelector('[data-ai-input]')?.focus());
}

export function openAssistantWithPrompt(prompt) {
  openAssistant();
  requestAnimationFrame(() => {
    const input = root?.querySelector('[data-ai-input]');
    if (!input) return;
    input.value = prompt;
    resizeInput(input);
    input.focus();
  });
}

export function closeAssistant() {
  open = false;
  const layer = root?.querySelector('.ai-assistant-layer');
  if (layer) layer.hidden = true;
  syncAssistant();
}

export function toggleAssistant() {
  if (open) closeAssistant();
  else openAssistant();
}

export function isAssistantOpen() {
  return open;
}

export function syncAssistant() {
  // Workspace-wide undo must not erase edits made after leaving this document.
  for (const session of sessions) for (const message of session.messages) {
    if (message.undo && !matchesBinding(message.undo.binding)) message.undo.invalidated = true;
  }
  const nav = document.querySelector('[data-nav="assistant"]');
  nav?.classList.toggle('is-active', open);
  const label = root?.querySelector('[data-ai-document-name]');
  if (label) label.textContent = documentLabel();
}

document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape' && open) closeAssistant();
});

loadSessions();
