export const TYPE_META = {
  writer: { label: '文字', extension: '.docx', color: '#2d7560' },
  sheet: { label: '表格', extension: '.xlsx', color: '#cc744a' },
  slides: { label: '演示', extension: '.pptx', color: '#487a91' },
  pdf: { label: 'PDF', extension: '.pdf', color: '#a55761' },
  markdown: { label: 'Markdown', extension: '.md', color: '#6d6651' }
};

export function getExtension(name = '') {
  const index = name.lastIndexOf('.');
  return index >= 0 ? name.slice(index).toLowerCase() : '';
}

export function stripExtension(name = '') {
  const extension = getExtension(name);
  return extension ? name.slice(0, -extension.length) : name;
}

export function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return '—';
  const units = ['B', 'KB', 'MB', 'GB'];
  const index = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), units.length - 1);
  return `${(bytes / 1024 ** index).toFixed(index ? 1 : 0)} ${units[index]}`;
}

export async function chooseOpenFile() {
  if (window.jianzuo) {
    const filePath = await window.jianzuo.openFile();
    if (!filePath) return null;
    const base64 = await window.jianzuo.readFile(filePath);
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
    const name = filePath.split(/[\\/]/).pop();
    return { name, path: filePath, arrayBuffer: bytes.buffer };
  }

  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = '.doc,.docx,.xlsx,.xls,.csv,.ppt,.pptx,.pdf,.md,.markdown,.txt,.html,.htm';
    input.onchange = async () => {
      const file = input.files?.[0];
      resolve(file ? { name: file.name, path: '', arrayBuffer: await file.arrayBuffer() } : null);
    };
    input.click();
  });
}

function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result).split(',')[1]);
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
}

export async function saveBlob(blob, suggestedName, filters) {
  const extension = getExtension(suggestedName);
  const defaultPath = extension ? suggestedName : `${suggestedName}.docx`;
  if (window.jianzuo) {
    const existing = window.jianzuoApp?.saveTarget?.path;
    if (existing && (getExtension(existing) === extension || (['.md', '.markdown'].includes(extension) && ['.md', '.markdown'].includes(getExtension(existing))))) {
      await window.jianzuo.saveExistingFile(existing, await blobToBase64(blob));
      return existing;
    }
    const filePath = await window.jianzuo.saveFile({ defaultPath, filters });
    if (!filePath) return null;
    await window.jianzuo.writeFile(filePath, await blobToBase64(blob));
    return filePath;
  }

  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = defaultPath;
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return defaultPath;
}

export async function saveBytes(bytes, suggestedName, filters) {
  return saveBlob(new Blob([bytes], { type: 'application/octet-stream' }), suggestedName, filters);
}

function localOnlyHtml(html) {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  parsed.querySelectorAll('script,iframe,object,embed,link[rel="stylesheet"],video,audio').forEach((node) => node.remove());
  parsed.querySelectorAll('img[src]').forEach((image) => {
    if (!(image.getAttribute('src') || '').startsWith('data:')) image.remove();
  });
  return `<!doctype html>${parsed.documentElement.outerHTML}`;
}

export async function exportPdfFile({ html, suggestedName, options = {} }) {
  if (!window.jianzuo) { window.print(); return null; }
  const filePath = await window.jianzuo.saveFile({ defaultPath: `${suggestedName}.pdf`, filters: [{ name: 'PDF 文档', extensions: ['pdf'] }] });
  if (!filePath) return null;
  await window.jianzuo.exportPdf(filePath, localOnlyHtml(html), options);
  return filePath;
}

export function readText(arrayBuffer) {
  return new TextDecoder('utf-8').decode(arrayBuffer);
}

export function toast(message, tone = 'success') {
  const element = document.createElement('div');
  element.className = `toast toast-${tone}`;
  element.innerHTML = tone === 'success' ? '<span class="toast-check">✓</span>' : '<span class="toast-alert">!</span>';
  const text = document.createElement('span');
  text.textContent = String(message);
  element.append(text);
  document.body.append(element);
  requestAnimationFrame(() => element.classList.add('is-visible'));
  setTimeout(() => {
    element.classList.remove('is-visible');
    setTimeout(() => element.remove(), 240);
  }, 3200);
}
