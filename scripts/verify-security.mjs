import fs from 'node:fs/promises';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { CallToolResultSchema } from '@modelcontextprotocol/sdk/types.js';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/resilient-fetch.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const root = path.resolve(import.meta.dirname, '..');
const artifacts = path.join(root, 'test-artifacts');
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
let checks = 0;
const check = (condition, message, details) => {
  checks += 1;
  if (!condition) throw new Error(`${message}${details === undefined ? '' : `: ${JSON.stringify(details)}`}`);
};

async function connectCdp() {
  const started = Date.now();
  let targets;
  while (Date.now() - started < 20000) {
    try { targets = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`); break; }
    catch { await sleep(300); }
  }
  if (!targets) throw new Error('Electron 调试端口启动超时');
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
  const send = (method, params = {}) => new Promise((resolve, reject) => {
    const id = ++sequence;
    pending.set(id, { resolve, reject });
    socket.send(JSON.stringify({ id, method, params }));
  });
  await send('Runtime.enable');
  return { target, socket, send, exceptions };
}

async function closeBrowser() {
  const info = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/version`);
  const socket = new WebSocket(info.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
  socket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
  await sleep(400);
  socket.close();
}

const { target, socket, send, exceptions } = await connectCdp();
const results = { label: process.argv[2] || 'security', url: target.url, checks: {}, exceptions };
const authorizedMarkdownPath = path.join(artifacts, 'security-authorized.md');
const evaluate = async (expression) => {
  const response = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
  if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description || response.exceptionDetails.text);
  return response.result.value;
};
const waitFor = async (expression, timeout = 20000) => {
  const started = Date.now();
  while (Date.now() - started < timeout) {
    if (await evaluate(`Boolean(${expression})`)) return;
    await sleep(120);
  }
  throw new Error(`Timeout waiting for ${expression}`);
};
const invoke = (method, ...args) => evaluate(`(async () => { try { return { ok: true, value: await window.jianzuo.${method}(${args.map((value) => JSON.stringify(value)).join(',')}) }; } catch (error) { return { ok: false, error: error.message }; } })()`);

try {
  await waitFor("document.querySelector('.home-page')");
  const status = await invoke('getMcpStatus');
  check(status.ok && typeof status.value.token === 'string' && status.value.token.length === 64, 'MCP 应生成高强度访问令牌');
  const token = status.value.token;
  const mcpUrl = status.value.url;
  const canaryPath = path.join(artifacts, 'security-canary.docx');
  const unauthorizedPath = path.join(artifacts, 'security-unauthorized.docx');
  const unauthorizedMarkdownPath = path.join(artifacts, 'security-unauthorized.md');
  await fs.rm(unauthorizedPath, { force: true });
  await fs.rm(unauthorizedMarkdownPath, { force: true });
  await fs.writeFile(authorizedMarkdownPath, '# 安全验证\n\nMarkdown 授权读取。', 'utf8');

  const arbitraryRead = await invoke('readFile', canaryPath);
  check(!arbitraryRead.ok && /未授权读取/.test(arbitraryRead.error), '未授权文档读取必须被拒绝', arbitraryRead);
  const arbitraryWrite = await invoke('writeFile', unauthorizedPath, Buffer.from('unauthorized').toString('base64'));
  check(!arbitraryWrite.ok && /未授权写入/.test(arbitraryWrite.error), '未授权文档写入必须被拒绝', arbitraryWrite);
  check(!(await fs.stat(unauthorizedPath).then(() => true).catch(() => false)), '被拒绝的写入不得创建文件');
  const arbitraryMarkdownWrite = await invoke('writeFile', unauthorizedMarkdownPath, Buffer.from('unauthorized').toString('base64'));
  check(!arbitraryMarkdownWrite.ok && /未授权写入/.test(arbitraryMarkdownWrite.error), '未授权 Markdown 写入必须被拒绝', arbitraryMarkdownWrite);
  check(!(await fs.stat(unauthorizedMarkdownPath).then(() => true).catch(() => false)), '被拒绝的 Markdown 写入不得创建文件');
  const sensitiveRead = await invoke('readFile', path.join(root, 'package.json'));
  check(!sensitiveRead.ok, '非办公文档路径必须被拒绝', sensitiveRead);

  await evaluate("document.querySelector('[data-new=\"sheet\"]').click()");
  await waitFor("document.querySelector('.sheet-grid')");
  await evaluate("window.__securityPrevious = JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''; document.querySelector('[data-action=\"save\"]').click()");
  await waitFor("(() => { const current = JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path; return !window.jianzuoApp.isBusy && typeof current === 'string' && current.length > 0 && current !== window.__securityPrevious; })()");
  const savedPath = await evaluate("JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]')[0]?.path || ''");
  if (!savedPath) {
    const diagnostics = await evaluate("({ recents: JSON.parse(localStorage.getItem('jianzuo.recents.v1') || '[]'), status: document.querySelector('[data-save-status]')?.textContent, toast: Array.from(document.querySelectorAll('.toast')).map((item) => item.textContent) })");
    throw new Error(`保存未返回路径：${JSON.stringify(diagnostics)}`);
  }
  const savedBytes = await fs.readFile(savedPath);
  const authorizedWrite = await invoke('writeFile', savedPath, savedBytes.toString('base64'));
  const authorizedRead = await invoke('readFile', savedPath);
  check(authorizedWrite.ok, '正常保存授权路径应允许写回', authorizedWrite);
  check(authorizedRead.ok && authorizedRead.value === savedBytes.toString('base64'), '正常保存授权路径应允许读回', { ok: authorizedRead.ok });

  const client = new Client({ name: 'jianzuo-security-test', version: '1.0.0' });
  const transport = new StreamableHTTPClientTransport(new URL(mcpUrl), { requestInit: { headers: { Authorization: `Bearer ${token}` } } });
  await client.connect(transport);
  const opened = await client.request({ method: 'tools/call', params: { name: 'open_document', arguments: { path: path.join(artifacts, 'import.xlsx') } } }, CallToolResultSchema);
  check(!opened.isError, '已鉴权 MCP 应正常打开文档', opened.isError ? opened.content : undefined);
  const markdownOpened = await client.request({ method: 'tools/call', params: { name: 'open_document', arguments: { path: authorizedMarkdownPath } } }, CallToolResultSchema);
  check(!markdownOpened.isError, '已鉴权 MCP 应正常打开 Markdown', markdownOpened.isError ? markdownOpened.content : undefined);
  await client.close();
  await waitFor("document.querySelector('[data-md-source]')");
  const mcpGrantedRead = await invoke('readFile', path.join(artifacts, 'import.xlsx'));
  check(mcpGrantedRead.ok, 'MCP 打开的文档应获得本次会话读取授权', mcpGrantedRead);
  const markdownGrantedRead = await invoke('readFile', authorizedMarkdownPath);
  check(markdownGrantedRead.ok, 'MCP 打开的 Markdown 应获得读取授权', markdownGrantedRead);

  const noAuthStatus = await fetch(mcpUrl, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' }).then((response) => response.status);
  const wrongTokenStatus = await fetch(mcpUrl, { method: 'POST', headers: { Authorization: 'Bearer invalid', 'Content-Type': 'application/json' }, body: '{}' }).then((response) => response.status);
  const originStatus = await fetch(mcpUrl, { method: 'POST', headers: { Origin: 'https://example.invalid', Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: '{}' }).then((response) => response.status);
  const healthStatus = await fetch(status.value.healthUrl).then((response) => response.status);
  check(noAuthStatus === 401, '无 Origin 且无令牌请求必须返回 401', noAuthStatus);
  check(wrongTokenStatus === 401, '错误令牌必须返回 401', wrongTokenStatus);
  check(originStatus === 403, '跨域请求必须返回 403', originStatus);
  check(healthStatus === 200, '本地健康检查应保持可用', healthStatus);

  await evaluate("document.querySelector('.nav-item[data-nav=\"settings\"]').click()");
  await waitFor("document.querySelector('.settings-page')");
  await waitFor("document.querySelector('[data-mcp-token]')?.textContent === '已启用（点击复制）'");
  const masked = await evaluate("document.querySelector('[data-mcp-token]').textContent");
  check(!masked.includes(token), '设置界面不得默认显示明文令牌');

  results.checks = {
    count: checks,
    arbitraryReadBlocked: true,
    arbitraryWriteBlocked: true,
    normalSaveReadWrite: true,
    mcpAuthorizedOpen: true,
    markdownWriteBlocked: true,
    markdownAuthorizedOpen: true,
    noAuthBlocked: noAuthStatus === 401,
    wrongTokenBlocked: wrongTokenStatus === 401,
    originBlocked: originStatus === 403,
    tokenMasked: true
  };
  results.exceptions = exceptions;
  results.passed = exceptions.length === 0;
  console.log(JSON.stringify(results, null, 2));
  if (!results.passed) process.exitCode = 1;
} finally {
  socket.close();
  await closeBrowser();
  await fs.rm(path.join(artifacts, 'security-unauthorized.docx'), { force: true });
  await fs.rm(path.join(artifacts, 'security-unauthorized.md'), { force: true });
  await fs.rm(authorizedMarkdownPath, { force: true });
}
