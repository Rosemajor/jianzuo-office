export async function loadJSZip() {
  const module = await import('jszip');
  const JSZip = module.default ?? module.JSZip ?? module['module.exports'] ?? globalThis.JSZip;
  if (typeof JSZip?.loadAsync === 'function') return JSZip;
  return { loadAsync: module.loadAsync, file: module.file, generateAsync: module.generateAsync };
}
