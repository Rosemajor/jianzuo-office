import DOMPurify from 'dompurify';
import { getRecents } from './store.js';

const workspaces = new Map();
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

export function registerWorkspace(type, adapter) {
  workspaces.set(type, adapter);
}

function currentView() {
  return window.jianzuoApp?.currentView || 'home';
}

export function getWorkspace(type) {
  return workspaces.get(type);
}

function adapter() {
  return getWorkspace(currentView());
}

async function waitFor(check, timeout = 45000) {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    const value = await check();
    if (value) return value;
    await sleep(120);
  }
  throw new Error('等待界面操作完成超时');
}

async function ensureView(type) {
  if (currentView() !== type) window.jianzuoApp.navigate(type);
  await window.jianzuoApp.waitForActiveDocument();
}

async function saveActive(format) {
  const view = currentView();
  const defaultFormats = { writer: 'docx', sheet: 'xlsx', slides: 'pptx', markdown: 'markdown', pdf: 'pdf' };
  await window.jianzuoApp.waitForActiveDocument();
  if (!format || format === defaultFormats[view]) {
    const saved = await window.jianzuoApp.saveCurrent();
    if (!saved) throw new Error('已取消保存');
    return adapter()?.snapshot() || { view };
  }
  const selectors = {
    writer: { toggle: '[data-export-toggle]', item: `[data-export="${format}"]` },
    sheet: { toggle: '[data-sheet-export-toggle]', item: `[data-sheet-export="${format}"]` },
    slides: { toggle: '[data-slide-export-toggle]', item: `[data-slide-export="${format}"]` },
    markdown: { toggle: '[data-export-toggle]', item: `[data-md-export="${format}"]` }
  }[view];
  const button = selectors ? document.querySelector(selectors.item) : null;
  if (!selectors || !button) throw new Error(`${view} 不支持导出 ${format} 格式`);
  document.querySelector(selectors.toggle)?.click();
  document.querySelectorAll('.toast').forEach((item) => item.remove());
  button.click();
  await waitFor(() => [...document.querySelectorAll('.toast')].some((item) => item.textContent.includes('已导出') || item.textContent.includes('失败')));
  const failure = [...document.querySelectorAll('.toast-error')].map((item) => item.textContent).find(Boolean);
  if (failure) throw new Error(failure);
  return adapter()?.snapshot() || { view };
}

export async function handleMcpCommand(command, args = {}) {
  if (command === 'app_status') {
    const status = window.jianzuo ? await window.jianzuo.getMcpStatus() : { ok: false, error: '仅桌面版可用' };
    const { token, ...safeStatus } = status;
    return { view: currentView(), mcp: safeStatus };
  }
  if (command === 'list_documents') return getRecents();
  if (command === 'create_document') {
    window.jianzuoApp.newDocument(args.type, args.template || 'blank');
    await window.jianzuoApp.waitForActiveDocument();
    if (args.title) {
      const input = document.querySelector('.document-title');
      if (input) {
        input.value = args.title;
        input.dispatchEvent(new Event('input', { bubbles: true }));
      }
    }
    return adapter()?.snapshot() || { type: args.type };
  }
  if (command === 'open_document') {
    if (args.path) await window.jianzuoApp.openPath(args.path);
    else {
      const doc = getRecents().find((item) => item.id === args.id);
      if (!doc) throw new Error('未找到指定历史文档');
      await window.jianzuoApp.openSeed(doc);
    }
    await window.jianzuoApp.waitForActiveDocument();
    return adapter()?.snapshot() || { opened: true };
  }
  if (command === 'get_active_document') {
    await window.jianzuoApp.waitForActiveDocument();
    return adapter()?.snapshot() || { view: currentView() };
  }
  if (command === 'update_writer') {
    await ensureView('writer');
    return workspaces.get('writer').apply(args);
  }
  if (command === 'update_sheet') {
    await ensureView('sheet');
    return workspaces.get('sheet').apply(args);
  }
  if (command === 'update_slides') {
    await ensureView('slides');
    return workspaces.get('slides').apply(args);
  }
  if (command === 'update_markdown') {
    await ensureView('markdown');
    return workspaces.get('markdown').apply(args);
  }
  if (command === 'save_active') return saveActive(args.format);
  if (command === 'pdf_operation') {
    await ensureView('pdf');
    const pdfAdapter = workspaces.get('pdf');
    if (args.operation === 'merge') {
      if (!args.secondFilePath) throw new Error('合并需要 secondFilePath');
      const base64 = await window.jianzuo.readFile(args.secondFilePath);
      const binary = atob(base64);
      const bytes = new Uint8Array(binary.length);
      for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
      return pdfAdapter.merge({ name: args.secondFilePath.split(/[\\/]/).pop(), arrayBuffer: bytes.buffer });
    }
    if (args.operation === 'split') return pdfAdapter.split(args.pages);
    if (args.operation === 'delete-page') return pdfAdapter.deletePage();
    if (args.operation === 'rotate-save') return pdfAdapter.rotateSave();
    throw new Error('不支持的 PDF 操作');
  }
  throw new Error(`未知 MCP 命令：${command}`);
}

export function sanitizeHtml(html) {
  return DOMPurify.sanitize(html, { USE_PROFILES: { html: true } });
}
