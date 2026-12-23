const RECENTS_KEY = 'jianzuo.recents.v1';
const SETTINGS_KEY = 'jianzuo.settings.v1';
let sessionRecents = [];

const day = 86400000;
const seedDocs = [
  { id: 'seed-plan', name: '产品发布计划', type: 'writer', updatedAt: Date.now() - day * 0.2, size: '24 KB', starred: true },
  { id: 'seed-budget', name: '十一月收支表', type: 'sheet', updatedAt: Date.now() - day, size: '18 KB', starred: false },
  { id: 'seed-brand', name: '品牌提案 · 初稿', type: 'slides', updatedAt: Date.now() - day * 2, size: '1.8 MB', starred: true },
  { id: 'seed-guide', name: '使用说明.pdf', type: 'pdf', updatedAt: Date.now() - day * 4, size: '326 KB', starred: false }
];

function read(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch {
    return fallback;
  }
}

function pathIdentity(value = '') {
  return String(value).replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase();
}

function isSeed(doc) {
  return String(doc.id || '').startsWith('seed-');
}

function sameDocument(left, right) {
  if (left.path && right.path) return pathIdentity(left.path) === pathIdentity(right.path);
  return left.id === right.id;
}

function persistentRecents() {
  const stored = read(RECENTS_KEY, null);
  const docs = Array.isArray(stored) ? stored : seedDocs;
  return docs.filter((doc) => doc && (doc.path || isSeed(doc)))
    .map((doc) => doc.path ? { ...doc, id: `file:${pathIdentity(doc.path)}` } : doc);
}

export function getRecents() {
  return [...sessionRecents, ...persistentRecents()]
    .sort((left, right) => (right.lastOpenedAt || right.updatedAt || 0) - (left.lastOpenedAt || left.updatedAt || 0))
    .filter((doc, index, docs) => docs.findIndex((item) => sameDocument(doc, item)) === index)
    .slice(0, 20);
}

export function addRecent(doc, { sessionOnly = !doc.path && !isSeed(doc) } = {}) {
  const now = Date.now();
  const entry = { ...doc, id: doc.path ? `file:${pathIdentity(doc.path)}` : doc.id || crypto.randomUUID(), updatedAt: now, lastOpenedAt: now };
  if (sessionOnly) {
    sessionRecents = [entry, ...sessionRecents.filter((item) => !sameDocument(item, entry))].slice(0, 20);
  } else {
    sessionRecents = sessionRecents.filter((item) => item.id !== doc.id && !sameDocument(item, entry));
    const next = [entry, ...persistentRecents().filter((item) => !sameDocument(item, entry))].slice(0, 20);
    localStorage.setItem(RECENTS_KEY, JSON.stringify(next));
  }
  window.dispatchEvent(new CustomEvent('jianzuo:recents'));
  return entry;
}

export function removeRecent(id) {
  sessionRecents = sessionRecents.filter((item) => item.id !== id);
  const next = persistentRecents().filter((item) => item.id !== id);
  localStorage.setItem(RECENTS_KEY, JSON.stringify(next));
  window.dispatchEvent(new CustomEvent('jianzuo:recents'));
}

export function clearRecents() {
  sessionRecents = [];
  localStorage.setItem(RECENTS_KEY, JSON.stringify([]));
  window.dispatchEvent(new CustomEvent('jianzuo:recents'));
}

export function getSettings() {
  return {
    theme: 'light',
    autoSave: true,
    compact: false,
    ...read(SETTINGS_KEY, {})
  };
}

export function updateSettings(patch) {
  const next = { ...getSettings(), ...patch };
  localStorage.setItem(SETTINGS_KEY, JSON.stringify(next));
  applySettings(next);
  return next;
}

export function applySettings(settings) {
  document.documentElement.dataset.theme = settings.theme;
  document.documentElement.dataset.density = settings.compact ? 'compact' : 'comfortable';
}

export function relativeTime(timestamp) {
  const diff = Date.now() - timestamp;
  if (diff < 3600000) return `${Math.max(1, Math.floor(diff / 60000))} 分钟前`;
  if (diff < day) return `${Math.floor(diff / 3600000)} 小时前`;
  if (diff < day * 7) return `${Math.floor(diff / day)} 天前`;
  return new Intl.DateTimeFormat('zh-CN', { month: 'short', day: 'numeric' }).format(timestamp);
}
