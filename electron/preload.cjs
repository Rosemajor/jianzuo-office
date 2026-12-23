const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('jianzuo', {
  openFile: () => ipcRenderer.invoke('dialog:open-file'),
  saveFile: (options) => ipcRenderer.invoke('dialog:save-file', options),
  readFile: (filePath) => ipcRenderer.invoke('file:read', filePath),
  writeFile: (filePath, data) => ipcRenderer.invoke('file:write', filePath, data),
  saveExistingFile: (filePath, data) => ipcRenderer.invoke('file:save-existing', filePath, data),
  exportPdf: (filePath, html, options) => ipcRenderer.invoke('file:export-pdf', filePath, html, options),
  listTemplates: () => ipcRenderer.invoke('template:list'),
  readTemplate: (id) => ipcRenderer.invoke('template:read', id),
  writeTemplate: (template) => ipcRenderer.invoke('template:write', template),
  deleteTemplate: (id) => ipcRenderer.invoke('template:delete', id),
  confirmClose: () => ipcRenderer.invoke('window:confirm-close'),
  readyForClose: () => ipcRenderer.invoke('window:renderer-ready'),
  onCloseRequested: (callback) => ipcRenderer.on('window:close-requested', callback),
  getMcpStatus: () => ipcRenderer.invoke('mcp:status'),
  getAiStatus: () => ipcRenderer.invoke('ai:status'),
  saveAiSettings: (config) => ipcRenderer.invoke('ai:save', config),
  clearAiSettings: () => ipcRenderer.invoke('ai:clear'),
  chatWithAi: (options) => ipcRenderer.invoke('ai:chat', options),
  cancelAi: (requestId) => ipcRenderer.invoke('ai:cancel', requestId),
  testAi: () => ipcRenderer.invoke('ai:test'),
  onMcpCommand: (callback) => ipcRenderer.on('mcp:command', (_event, payload) => callback(payload)),
  sendMcpResult: (payload) => ipcRenderer.send('mcp:result', payload),
  openExternal: (url) => ipcRenderer.invoke('shell:open-external', url),
  show: () => ipcRenderer.invoke('window:show'),
  minimize: () => ipcRenderer.invoke('window:minimize'),
  maximize: () => ipcRenderer.invoke('window:maximize'),
  close: () => ipcRenderer.invoke('window:close'),
  ...(process.env.JIANZUO_TEST === '1' ? {
    testTrayState: () => ipcRenderer.invoke('test:tray-state'),
    testTrayClick: () => ipcRenderer.invoke('test:tray-click'),
    testParkWindow: () => ipcRenderer.invoke('test:park-window'),
    testTrayQuit: () => ipcRenderer.invoke('test:tray-quit')
  } : {})
});
