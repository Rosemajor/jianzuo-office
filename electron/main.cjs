const { app, BrowserWindow, ipcMain, dialog, shell, safeStorage, Tray, Menu, nativeImage } = require('electron');
const fs = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { randomUUID } = require('node:crypto');
const { startMcpServer } = require('./mcp-server.cjs');
const { replaceFilePreservingSecurity } = require('./replace-file.cjs');
const { createAiService } = require('./ai.cjs');

const isTest = process.env.JIANZUO_TEST === '1';
const isDev = !app.isPackaged && !isTest;
const documentExtensions = new Set(['.doc', '.docx', '.xlsx', '.xls', '.csv', '.tsv', '.xml', '.ppt', '.pptx', '.pdf', '.md', '.markdown', '.txt', '.html', '.htm']);
const authorizedReads = new Set();
const authorizedWrites = new Set();
let accessFile = '';
let mainWindow;
let tray;
let trayMenu;
let trayTooltip = '简作 Office · 关闭窗口后在后台运行';
let closeApproved = false;
let quitting = false;
let rendererReady = false;
let mcpServer = null;
let mcpStatus = { ok: false, error: '正在启动' };
let aiService = null;
const rendererCommands = new Map();

function pathKey(value) {
  return process.platform === 'win32' ? value.toLowerCase() : value;
}

function trustedSender(event) {
  return Boolean(mainWindow && !mainWindow.isDestroyed() && event.sender === mainWindow.webContents && event.senderFrame === mainWindow.webContents.mainFrame);
}

function secureHandle(channel, handler) {
  ipcMain.handle(channel, async (event, ...args) => {
    if (!trustedSender(event)) throw new Error('不受信任的界面来源');
    return handler(event, ...args);
  });
}

async function canonicalDocumentPath(filePath, allowNew = false) {
  if (typeof filePath !== 'string' || !path.isAbsolute(filePath)) throw new Error('文档路径必须是本机绝对路径');
  const resolved = path.resolve(filePath);
  if (!documentExtensions.has(path.extname(resolved).toLowerCase())) throw new Error('仅支持办公文档路径');
  try {
    return await fs.realpath(resolved);
  } catch (error) {
    if (!allowNew || !['ENOENT', 'ENOTDIR'].includes(error.code)) throw error;
    const parent = await fs.realpath(path.dirname(resolved));
    return path.join(parent, path.basename(resolved));
  }
}

async function loadAuthorizedReads() {
  try {
    const entries = JSON.parse(await fs.readFile(accessFile, 'utf8'));
    if (!Array.isArray(entries)) return;
    for (const entry of entries) {
      if (typeof entry !== 'string' || !path.isAbsolute(entry) || !documentExtensions.has(path.extname(entry).toLowerCase())) continue;
      authorizedReads.add(pathKey(entry));
    }
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
}

async function persistAuthorizedReads() {
  await fs.mkdir(path.dirname(accessFile), { recursive: true });
  await fs.writeFile(accessFile, JSON.stringify([...authorizedReads], null, 2), { encoding: 'utf8', mode: 0o600 });
}

async function grantRead(filePath, persist = false) {
  const canonical = await canonicalDocumentPath(filePath);
  authorizedReads.add(pathKey(canonical));
  if (persist) await persistAuthorizedReads();
  return canonical;
}

async function grantWrite(filePath) {
  const canonical = await canonicalDocumentPath(filePath, true);
  authorizedWrites.add(pathKey(canonical));
  return canonical;
}

function requireAccess(collection, key, action) {
  if (!collection.has(pathKey(key))) throw new Error(`未授权${action}此文档，请先通过文件对话框选择`);
}

function showMainWindow() {
  if (quitting) return;
  if (!mainWindow || mainWindow.isDestroyed()) {
    createWindow();
    return;
  }
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.show();
  mainWindow.focus();
}

function requestQuit() {
  if (!mainWindow || mainWindow.isDestroyed() || !rendererReady) {
    closeApproved = true;
    app.quit();
    return;
  }
  mainWindow.webContents.send('window:close-requested');
}

function createTray() {
  const image = nativeImage.createFromPath(path.join(__dirname, '../assets', process.platform === 'win32' ? 'icon.ico' : 'icon.png'));
  if (image.isEmpty()) throw new Error('无法加载系统托盘图标');
  tray = new Tray(image);
  trayMenu = Menu.buildFromTemplate([
    { label: '打开简作 Office', click: showMainWindow },
    { type: 'separator' },
    { label: '退出简作 Office', click: requestQuit }
  ]);
  tray.setToolTip(trayTooltip);
  tray.setContextMenu(trayMenu);
  tray.on('click', showMainWindow);
  tray.on('double-click', showMainWindow);
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1440,
    height: 920,
    minWidth: 1080,
    minHeight: 700,
    frame: false,
    backgroundColor: '#f5f3ed',
    icon: path.join(__dirname, '../assets/icon.png'),
    show: false,
    paintWhenInitiallyHidden: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      backgroundThrottling: false,
      sandbox: false
    }
  });

  closeApproved = false;
  quitting = false;
  rendererReady = false;
  mainWindow.on('close', (event) => {
    if (closeApproved || quitting) return;
    event.preventDefault();
    if (tray && !tray.isDestroyed()) {
      mainWindow.hide();
      return;
    }
    if (rendererReady) mainWindow.webContents.send('window:close-requested');
    else {
      closeApproved = true;
      app.quit();
    }
  });
  mainWindow.on('closed', () => {
    mainWindow = null;
    rendererReady = false;
  });
  mainWindow.once('ready-to-show', () => {
    if (isTest && process.env.JIANZUO_TEST_HIDDEN === '1') return;
    if (isTest) mainWindow.showInactive();
    else mainWindow.show();
  });
  mainWindow.loadURL(isDev ? 'http://127.0.0.1:5173' : pathToFileURL(path.join(__dirname, '../dist/index.html')).toString());
}

secureHandle('dialog:open-file', async () => {
  const result = await dialog.showOpenDialog(mainWindow, {
    properties: ['openFile'],
    filters: [
      { name: '办公文档', extensions: ['docx', 'doc', 'xlsx', 'xls', 'csv', 'pptx', 'ppt', 'pdf', 'md', 'markdown', 'txt', 'html', 'htm'] },
      { name: '所有文件', extensions: ['*'] }
    ]
  });
  if (result.canceled || !result.filePaths[0]) return null;
  return grantRead(result.filePaths[0], true);
});

secureHandle('dialog:save-file', async (_event, options = {}) => {
  let filePath;
  if (isTest) {
    const extension = path.extname(options.defaultPath || '') || '.docx';
    filePath = path.join(app.getPath('temp'), `jianzuo-test-${Date.now()}${extension}`);
  } else {
    const result = await dialog.showSaveDialog(mainWindow, {
      defaultPath: options.defaultPath || '未命名文档',
      filters: options.filters || [{ name: '所有文件', extensions: ['*'] }]
    });
    if (result.canceled || !result.filePath) return null;
    filePath = result.filePath;
  }
  return grantWrite(filePath);
});

secureHandle('file:read', async (_event, filePath) => {
  const canonical = await canonicalDocumentPath(filePath);
  requireAccess(authorizedReads, canonical, '读取');
  const data = await fs.readFile(canonical);
  return data.toString('base64');
});

async function atomicWrite(filePath, data) {
  if (typeof data !== 'string') throw new Error('文档内容格式无效');
  const temporary = path.join(path.dirname(filePath), `.jianzuo-${randomUUID()}.tmp`);
  try {
    const file = await fs.open(temporary, 'wx');
    try { await file.writeFile(Buffer.from(data, 'base64')); await file.sync(); }
    finally { await file.close(); }
    const existing = await fs.stat(filePath).catch((error) => { if (error.code !== 'ENOENT') throw error; return null; });
    if (existing && process.platform === 'win32') {
      // ReplaceFile preserves the destination ACL; rename would inherit the temporary file's ACL.
      await replaceFilePreservingSecurity(temporary, filePath);
    } else {
      if (existing) { await fs.chown(temporary, existing.uid, existing.gid); await fs.chmod(temporary, existing.mode); }
      await fs.rename(temporary, filePath);
    }
  } finally {
    await fs.unlink(temporary).catch((error) => { if (error.code !== 'ENOENT') console.error('临时保存文件清理失败', error); });
  }
}

secureHandle('file:write', async (_event, filePath, data) => {
  const canonical = await canonicalDocumentPath(filePath, true);
  requireAccess(authorizedWrites, canonical, '写入');
  await atomicWrite(canonical, data);
  await grantRead(canonical, true);
  return true;
});

secureHandle('file:save-existing', async (_event, filePath, data) => {
  const canonical = await canonicalDocumentPath(filePath);
  requireAccess(authorizedReads, canonical, '保存');
  await atomicWrite(canonical, data);
  authorizedWrites.add(pathKey(canonical));
  return true;
});

const pdfMargins = { top: 20, bottom: 20, left: 20, right: 20 };
const pdfPageSizes = new Set(['A3', 'A4', 'A5', 'Letter', 'Legal', 'Tabloid']);

function printableMargin(value, fallback) {
  const number = Number(value);
  return Math.min(60, Math.max(0, Number.isFinite(number) ? number : fallback)) / 25.4;
}

function storyTemplate(text, { pageNumber = false, align = 'center' } = {}) {
  const escape = (value) => String(value).replace(/[&<>]/g, (character) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[character]);
  const parts = [];
  if (text) parts.push(`<span>${escape(text)}</span>`);
  if (pageNumber) parts.push(`<span>第 <span class="pageNumber"></span> 页 / 共 <span class="totalPages"></span> 页</span>`);
  return `<div style="width:100%;font-family:'Microsoft YaHei',sans-serif;font-size:9px;color:#5b6660;text-align:${align};padding:0 12mm;">${parts.join('　')}</div>`;
}

async function renderPdf(html, options = {}) {
  if (typeof html !== 'string' || !html.trim()) throw new Error('导出内容为空');
  if (html.length > 30 * 1024 * 1024) throw new Error('导出内容过大');
  const inches = (value) => Math.min(60, Math.max(2, Number(value)));
  const customSize = Number.isFinite(Number(options.widthIn)) && Number.isFinite(Number(options.heightIn))
    ? { width: inches(options.widthIn), height: inches(options.heightIn) }
    : null;
  const directory = await fs.mkdtemp(path.join(app.getPath('temp'), 'jianzuo-pdf-'));
  const source = path.join(directory, 'document.html');
  const printer = new BrowserWindow({
    show: false,
    paintWhenInitiallyHidden: true,
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true, javascript: false }
  });
  try {
    await fs.writeFile(source, html, 'utf8');
    await printer.loadFile(source);
    const margins = { ...pdfMargins, ...(options.margins || {}) };
    const hasStory = Boolean(options.headerText || options.footerText || options.pageNumbers);
    const data = await printer.webContents.printToPDF({
      pageSize: customSize || (pdfPageSizes.has(String(options.pageSize)) ? String(options.pageSize) : 'A4'),
      landscape: Boolean(options.landscape),
      printBackground: true,
      margins: {
        top: printableMargin(margins.top, 20) + (hasStory ? 0.35 : 0),
        bottom: printableMargin(margins.bottom, 20) + (hasStory ? 0.35 : 0),
        left: printableMargin(margins.left, 20),
        right: printableMargin(margins.right, 20)
      },
      displayHeaderFooter: hasStory,
      headerTemplate: storyTemplate(options.headerText, { align: options.headerAlign || 'center' }),
      footerTemplate: storyTemplate(options.footerText, { pageNumber: Boolean(options.pageNumbers), align: options.footerAlign || 'center' })
    });
    return data;
  } finally {
    printer.destroy();
    await fs.rm(directory, { recursive: true, force: true }).catch(() => {});
  }
}

function templateFile(id) {
  if (typeof id !== 'string' || !/^[a-z0-9-]{1,64}$/i.test(id)) throw new Error('模板编号无效');
  return path.join(app.getPath('userData'), 'templates', `${id}.json`);
}

function sanitizeTemplate(template = {}) {
  const type = String(template.type || '');
  if (!['writer', 'sheet', 'slides', 'markdown'].includes(type)) throw new Error('模板类型不受支持');
  const name = String(template.name || '').trim().slice(0, 120);
  if (!name) throw new Error('模板名称不能为空');
  const payload = String(template.payload || '');
  if (payload.length > 20 * 1024 * 1024) throw new Error('模板内容过大');
  return {
    id: typeof template.id === 'string' && /^[a-z0-9-]{1,64}$/i.test(template.id) ? template.id : randomUUID(),
    name,
    type,
    caption: String(template.caption || '').trim().slice(0, 200),
    payload,
    createdAt: Number(template.createdAt) || Date.now()
  };
}

secureHandle('file:export-pdf', async (_event, filePath, html, options) => {
  if (typeof filePath !== 'string' || !filePath) throw new Error('导出路径无效');
  const canonical = await canonicalDocumentPath(filePath, true);
  requireAccess(authorizedWrites, canonical, '写入');
  const data = await renderPdf(html, options);
  await atomicWrite(canonical, data.toString('base64'));
  await grantRead(canonical, true);
  return true;
});

secureHandle('template:list', async () => {
  const directory = path.join(app.getPath('userData'), 'templates');
  const entries = await fs.readdir(directory).catch((error) => { if (error.code !== 'ENOENT') throw error; return []; });
  const templates = [];
  for (const entry of entries) {
    if (!entry.endsWith('.json')) continue;
    try {
      const record = JSON.parse(await fs.readFile(path.join(directory, entry), 'utf8'));
      if (record?.id && record?.name && ['writer', 'sheet', 'slides', 'markdown'].includes(record.type)) {
        templates.push({ id: record.id, name: record.name, type: record.type, caption: record.caption || '', createdAt: record.createdAt || 0 });
      }
    } catch { /* 损坏的模板文件直接跳过 */ }
  }
  return templates.sort((left, right) => right.createdAt - left.createdAt);
});

secureHandle('template:read', async (_event, id) => {
  const record = JSON.parse(await fs.readFile(templateFile(id), 'utf8'));
  if (!record?.id || record.id !== id) throw new Error('模板文件无效');
  return record;
});

secureHandle('template:write', async (_event, template) => {
  const record = sanitizeTemplate(template);
  const target = templateFile(record.id);
  await fs.mkdir(path.dirname(target), { recursive: true });
  await fs.writeFile(target, JSON.stringify(record), { encoding: 'utf8', mode: 0o600 });
  return { id: record.id, name: record.name, type: record.type, caption: record.caption, createdAt: record.createdAt };
});

secureHandle('template:delete', async (_event, id) => {
  await fs.rm(templateFile(id), { force: true });
  return true;
});

secureHandle('shell:open-external', async (_event, value) => {
  const url = new URL(String(value));
  if (url.protocol !== 'http:' && url.protocol !== 'https:') throw new Error('仅支持 http 或 https 链接');
  await shell.openExternal(url.toString());
});

secureHandle('window:show', () => showMainWindow());
secureHandle('window:minimize', () => mainWindow.minimize());
secureHandle('window:maximize', () => {
  if (mainWindow.isMaximized()) mainWindow.unmaximize();
  else mainWindow.maximize();
});
secureHandle('window:close', () => mainWindow.close());
secureHandle('window:confirm-close', () => {
  closeApproved = true;
  app.quit();
});
secureHandle('window:renderer-ready', () => { rendererReady = true; });
if (isTest) {
  secureHandle('test:tray-state', () => ({
    exists: Boolean(tray && !tray.isDestroyed()),
    tooltip: tray && !tray.isDestroyed() ? trayTooltip : '',
    menu: trayMenu ? trayMenu.items.map((item) => item.label || item.type) : [],
    windows: BrowserWindow.getAllWindows().length,
    visible: Boolean(mainWindow && !mainWindow.isDestroyed() && mainWindow.isVisible()),
    destroyed: !mainWindow || mainWindow.isDestroyed()
  }));
  secureHandle('test:tray-click', () => {
    if (!tray || tray.isDestroyed()) throw new Error('系统托盘不存在');
    tray.emit('click');
    return true;
  });
  secureHandle('test:park-window', () => {
    if (!mainWindow || mainWindow.isDestroyed()) throw new Error('窗口不存在');
    mainWindow.setOpacity(0);
    mainWindow.setPosition(-20000, -20000);
    return true;
  });
  secureHandle('test:tray-quit', () => {
    const item = trayMenu?.items.find((entry) => entry.label === '退出简作 Office');
    if (!item) throw new Error('系统托盘退出菜单缺失');
    item.click();
    return true;
  });
}
secureHandle('mcp:status', () => mcpStatus);
secureHandle('ai:status', async () => {
  if (!aiService) throw new Error('AI 服务尚未就绪');
  return aiService.publicConfig();
});
secureHandle('ai:save', async (_event, config) => {
  if (!aiService) throw new Error('AI 服务尚未就绪');
  return aiService.saveConfig(config);
});
secureHandle('ai:clear', async () => {
  if (!aiService) throw new Error('AI 服务尚未就绪');
  return aiService.clearConfig();
});
secureHandle('ai:chat', async (_event, options) => {
  if (!aiService) throw new Error('AI 服务尚未就绪');
  return aiService.chat(options);
});
secureHandle('ai:cancel', (_event, requestId) => aiService?.cancel(requestId) || false);
secureHandle('ai:test', async () => {
  if (!aiService) throw new Error('AI 服务尚未就绪');
  return aiService.chat({ messages: [{ role: 'user', content: '请只回复：连接成功' }], maxTokens: 32 });
});

ipcMain.on('mcp:result', (event, payload) => {
  if (!trustedSender(event)) return;
  const pending = rendererCommands.get(payload.id);
  if (!pending) return;
  clearTimeout(pending.timer);
  rendererCommands.delete(payload.id);
  if (payload.error) pending.reject(new Error(payload.error));
  else pending.resolve(payload.result);
});

async function waitForRendererReady(timeout = 30000) {
  const started = Date.now();
  while (!rendererReady) {
    if (!mainWindow || mainWindow.isDestroyed()) throw new Error('简作 Office 窗口尚未就绪');
    if (Date.now() - started > timeout) throw new Error('简作 Office 界面尚未就绪，请稍后重试');
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
}

async function executeRenderer(command, args = {}) {
  if (!mainWindow || mainWindow.isDestroyed() || !mainWindow.webContents) {
    throw new Error('简作 Office 窗口尚未就绪');
  }
  await waitForRendererReady();
  if (command === 'open_document' && args.path) await grantRead(args.path, true);
  if (command === 'pdf_operation' && args.operation === 'merge' && args.secondFilePath) await grantRead(args.secondFilePath);
  const id = randomUUID();
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      rendererCommands.delete(id);
      reject(new Error('界面命令执行超时'));
    }, 45000);
    rendererCommands.set(id, { resolve, reject, timer });
    mainWindow.webContents.send('mcp:command', { id, command, args });
  });
}

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (!quitting && app.isReady()) showMainWindow();
  });
  app.whenReady().then(async () => {
    accessFile = path.join(app.getPath('userData'), 'document-access.json');
    await loadAuthorizedReads();
    aiService = createAiService({ userDataPath: app.getPath('userData'), safeStorage });
    await aiService.loadConfig();
    createWindow();
    try {
      createTray();
    } catch (error) {
      tray = null;
      trayMenu = null;
      console.error('系统托盘创建失败，关闭窗口将直接退出', error);
    }
    try {
      mcpServer = await startMcpServer(executeRenderer);
      mcpStatus = { ok: mcpServer.ok, port: mcpServer.port, url: mcpServer.url, healthUrl: mcpServer.healthUrl, token: mcpServer.token, error: mcpServer.error };
    } catch (error) {
      mcpStatus = { ok: false, error: error.message };
    }
    app.on('activate', () => showMainWindow());
  });
}

app.on('before-quit', async (event) => {
  if (!closeApproved && rendererReady && mainWindow && !mainWindow.isDestroyed()) {
    event.preventDefault();
    mainWindow.webContents.send('window:close-requested');
    return;
  }
  quitting = true;
  aiService?.close();
  if (mcpServer?.close) await mcpServer.close();
});

app.on('will-quit', () => {
  tray?.destroy();
  tray = null;
  trayMenu = null;
});

app.on('window-all-closed', () => {
  if (tray && !quitting) return;
  if (process.platform !== 'darwin') app.quit();
});
