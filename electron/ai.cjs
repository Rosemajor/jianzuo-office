const fs = require('node:fs/promises');
const path = require('node:path');
const { randomUUID } = require('node:crypto');

const BLOCKED_HOSTS = new Set(['169.254.169.254', 'metadata.google.internal', '100.100.100.200']);
const ROLES = new Set(['system', 'user', 'assistant']);

function normalizeEndpoint(value) {
  if (typeof value !== 'string' || !value.trim() || value.length > 2048) throw new Error('请填写有效的 API Base URL');
  let url;
  try { url = new URL(value.trim()); }
  catch { throw new Error('API Base URL 格式不正确'); }
  if (!['http:', 'https:'].includes(url.protocol)) throw new Error('API 地址仅支持 HTTP 或 HTTPS');
  if (url.username || url.password || url.hash) throw new Error('API 地址不能包含账号、密码或片段');
  const hostname = url.hostname.toLowerCase().replace(/^\[|\]$/g, '');
  if (BLOCKED_HOSTS.has(hostname)) throw new Error('该 API 地址不允许访问');
  let pathname = url.pathname.replace(/\/+$/, '');
  if (!pathname.endsWith('/chat/completions')) pathname += '/chat/completions';
  url.pathname = pathname;
  return url.toString();
}

function normalizeConfig(value = {}) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('AI 配置格式无效');
  const config = {
    baseUrl: value.baseUrl || '',
    model: typeof value.model === 'string' ? value.model.trim().slice(0, 200) : '',
    temperature: Number.isFinite(Number(value.temperature)) ? Math.max(0, Math.min(2, Number(value.temperature))) : 0.2,
    maxTokens: Number.isFinite(Number(value.maxTokens)) ? Math.max(64, Math.min(32768, Math.trunc(Number(value.maxTokens)))) : 2048
  };
  if (config.baseUrl) config.baseUrl = normalizeEndpoint(config.baseUrl);
  if (value.apiKey !== undefined && (typeof value.apiKey !== 'string' || value.apiKey.length > 8192)) throw new Error('API Key 格式无效');
  return config;
}

function normalizeMessages(messages) {
  if (!Array.isArray(messages) || !messages.length || messages.length > 40) throw new Error('AI 消息格式无效');
  let size = 0;
  const result = messages.map((message) => {
    if (!message || !ROLES.has(message.role) || typeof message.content !== 'string') throw new Error('AI 消息格式无效');
    size += message.content.length;
    if (size > 400000) throw new Error('AI 消息内容过大');
    return { role: message.role, content: message.content };
  });
  return result;
}

function messageText(content) {
  if (typeof content === 'string') return content;
  if (Array.isArray(content)) return content.map((part) => typeof part === 'string' ? part : part?.text || '').join('\n');
  return '';
}

async function readResponseText(response, limit) {
  if (!response.body?.getReader) return response.text();
  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let size = 0;
  let text = '';
  let finished = false;
  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) { finished = true; break; }
      size += value.length;
      if (size > limit) throw new Error('模型服务响应内容过大');
      text += decoder.decode(value, { stream: true });
    }
    return text + decoder.decode();
  } finally {
    if (!finished) await reader.cancel().catch(() => {});
    reader.releaseLock();
  }
}

function createAiService({ userDataPath, safeStorage }) {
  const file = path.join(userDataPath, 'ai-model.json');
  const pending = new Map();
  let config = normalizeConfig();

  async function saveConfig(nextConfig) {
    const normalized = normalizeConfig(nextConfig);
    const apiKey = typeof nextConfig.apiKey === 'string' ? nextConfig.apiKey.trim() : '';
    const stored = { ...normalized, hasKey: Boolean(config.hasKey || apiKey), keyEncrypted: '' };
    if (apiKey) {
      if (!await safeStorage?.isAsyncEncryptionAvailable()) throw new Error('系统安全存储不可用，无法保存 API Key');
      stored.keyEncrypted = (await safeStorage.encryptStringAsync(apiKey)).toString('base64');
      stored.hasKey = true;
    } else if (config.keyEncrypted) {
      stored.keyEncrypted = config.keyEncrypted;
    }
    await fs.mkdir(userDataPath, { recursive: true });
    await fs.writeFile(file, JSON.stringify(stored), { encoding: 'utf8', mode: 0o600 });
    config = { ...normalized, hasKey: stored.hasKey, keyEncrypted: stored.keyEncrypted };
    return publicConfig();
  }

  function publicConfig() {
    return { baseUrl: config.baseUrl, model: config.model, temperature: config.temperature, maxTokens: config.maxTokens, hasKey: Boolean(config.keyEncrypted) };
  }

  async function loadConfig() {
    try {
      const stored = JSON.parse(await fs.readFile(file, 'utf8'));
      config = { ...normalizeConfig(stored), hasKey: Boolean(stored.keyEncrypted), keyEncrypted: typeof stored.keyEncrypted === 'string' ? stored.keyEncrypted : '' };
    } catch (error) {
      if (error.code !== 'ENOENT') console.warn(`AI 配置读取失败，已使用空配置：${error.message}`);
    }
    return publicConfig();
  }

  async function clearConfig() {
    config = normalizeConfig();
    try { await fs.unlink(file); }
    catch (error) { if (error.code !== 'ENOENT') throw error; }
    return publicConfig();
  }

  async function chat({ requestId, messages, maxTokens } = {}) {
    if (!config.baseUrl || !config.model) throw new Error('请先在设置 → AI 模型设置中填写 API 地址和模型名称');
    const id = typeof requestId === 'string' && requestId.length <= 100 ? requestId : randomUUID();
    if (pending.has(id)) throw new Error('该 AI 请求仍在处理中');
    const controller = new AbortController();
    pending.set(id, controller);
    const timer = setTimeout(() => controller.abort(), 120000);
    try {
      let apiKey = '';
      if (config.keyEncrypted) {
        if (!await safeStorage?.isAsyncEncryptionAvailable()) throw new Error('系统安全存储不可用，无法读取 API Key');
        const decrypted = await safeStorage.decryptStringAsync(Buffer.from(config.keyEncrypted, 'base64'));
        apiKey = decrypted.result;
        if (decrypted.shouldReEncrypt) await saveConfig({ ...config, apiKey });
      }
      const body = JSON.stringify({
        model: config.model,
        messages: normalizeMessages(messages),
        temperature: config.temperature,
        max_tokens: Math.max(64, Math.min(32768, Number(maxTokens) || config.maxTokens)),
        stream: false
      });
      if (body.length > 500000) throw new Error('AI 请求内容过大');
      const headers = { 'Content-Type': 'application/json' };
      if (apiKey) headers.Authorization = `Bearer ${apiKey}`;
      const response = await fetch(config.baseUrl, { method: 'POST', headers, body, signal: controller.signal, redirect: 'error' });
      if (!response.ok) {
        const detail = (await readResponseText(response, 16384)).slice(0, 300).replace(/\s+/g, ' ');
        const safeDetail = apiKey ? detail.split(apiKey).join('***') : detail;
        throw new Error(`模型服务返回 ${response.status}${safeDetail ? `：${safeDetail}` : ''}`);
      }
      let data;
      try { data = JSON.parse(await readResponseText(response, 2 * 1024 * 1024)); }
      catch (error) {
        if (String(error.message).includes('过大')) throw error;
        throw new Error('模型服务返回了无效 JSON');
      }
      const content = messageText(data?.choices?.[0]?.message?.content);
      if (!content.trim()) throw new Error('模型服务没有返回文字内容');
      return { content, model: config.model, requestId: id };
    } catch (error) {
      if (error.name === 'AbortError') throw new Error(pending.get(id) ? 'AI 请求已取消或超时' : 'AI 请求已取消');
      throw error;
    } finally {
      clearTimeout(timer);
      pending.delete(id);
    }
  }

  function cancel(requestId) {
    const controller = pending.get(requestId);
    if (!controller) return false;
    controller.abort();
    return true;
  }

  function close() {
    for (const controller of pending.values()) controller.abort();
    pending.clear();
  }

  return { loadConfig, publicConfig, saveConfig, clearConfig, chat, cancel, close };
}

module.exports = { createAiService, normalizeEndpoint, normalizeConfig, normalizeMessages };
