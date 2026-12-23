import { icon } from '../icons.js';
import { clearRecents, getRecents, relativeTime, removeRecent } from '../store.js';
import { toast, TYPE_META } from '../file-utils.js';
import { builtinTemplates, deleteUserTemplate, listUserTemplates } from '../templates.js';

const templates = builtinTemplates;
const TEMPLATE_MARKS = { writer: 'Aa', sheet: '¥', slides: '呈', markdown: 'M' };

function escapeHtml(value = '') {
  return String(value).replace(/[&<>'"]/g, (character) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;'
  })[character]);
}

function documentRow(doc, { showPath = false } = {}) {
  const meta = TYPE_META[doc.type];
  const location = doc.path || (doc.id?.startsWith('seed-') ? '示例内容' : '本次会话 · 尚未保存');
  return `
    <div class="recent-row" data-doc-id="${escapeHtml(doc.id)}">
      <button class="recent-main" data-open-doc="${escapeHtml(doc.id)}">
        <span class="file-badge file-${doc.type}">${icon(doc.type === 'writer' ? 'file' : doc.type === 'sheet' ? 'table' : doc.type === 'slides' ? 'slides' : doc.type === 'pdf' ? 'pdf' : 'markdown', 21)}</span>
        <span class="recent-name"><strong>${escapeHtml(doc.name)}</strong><small>${meta.label}文档${doc.path ? ' · 本地文件' : doc.id?.startsWith('seed-') ? ' · 示例内容' : ' · 本次会话'}</small>${showPath ? `<span class="recent-path" title="${escapeHtml(location)}">${escapeHtml(location)}</span>` : ''}</span>
      </button>
      <span class="recent-time">${relativeTime(doc.updatedAt)}</span>
      <span class="recent-size">${escapeHtml(doc.size || '—')}</span>
      <button class="icon-button recent-more" data-remove-doc="${escapeHtml(doc.id)}" title="从历史记录移除">${icon('close', 15)}</button>
    </div>`;
}

export function renderHome({ recentOnly = false } = {}) {
  const docs = getRecents();
  const visible = docs.slice(0, recentOnly ? 20 : 5);
  const hour = new Date().getHours();
  const greeting = hour < 11 ? '早上好' : hour < 14 ? '中午好' : hour < 18 ? '下午好' : '晚上好';

  return `
    <div class="home-page ${recentOnly ? 'recent-page' : ''}">
      <header class="home-header page-enter">
        <div class="global-search">${icon('search', 19)}<input id="home-search" type="search" placeholder="搜索文档、模板或操作" autocomplete="off" /><kbd>Ctrl K</kbd></div>
        <div class="header-actions">
          <span class="local-status"><span></span>本地优先</span>
          <button class="icon-button" data-theme-toggle title="切换深浅主题">${icon('moon', 19)}</button>
          <span class="user-seal">简</span>
        </div>
      </header>

      ${recentOnly ? `
        <section class="recent-section page-enter">
          <div class="section-heading"><div><span class="eyebrow">DOCUMENT HISTORY</span><h1>历史记录</h1><p>打开过的文档会留在这里，点击即可继续。</p></div><div class="history-actions">${visible.length ? `<button class="button button-ghost" data-clear-history>${icon('trash', 16)}清空历史</button>` : ''}<button class="button button-primary" data-open-file>${icon('upload', 18)}打开文件</button></div></div>
          <div class="recent-list">${visible.length ? visible.map((doc) => documentRow(doc, { showPath: true })).join('') : emptyRecent()}</div>
        </section>` : `
        <section class="hero page-enter">
          <div class="hero-copy">
            <span class="eyebrow">LOCAL FIRST · NO DISTRACTIONS</span>
            <h1>${greeting}，<br>把注意力留给<em>内容。</em></h1>
            <p>文字、表格、演示、PDF 与 Markdown，在一个安静的工作台里完成。没有弹窗，没有广告，文件留在你自己的电脑上。</p>
            <div class="hero-actions"><button class="button button-primary button-large" data-new="writer">${icon('plus', 19)}新建文档${icon('arrow', 18)}</button><button class="button button-ghost button-large" data-open-file>${icon('upload', 18)}打开本地文件</button></div>
            <div class="hero-note">${icon('shield', 15)} 默认离线可用 · 不上传你的文档</div>
          </div>
          <div class="hero-art" aria-hidden="true">
            <div class="art-orbit orbit-one"></div><div class="art-orbit orbit-two"></div>
            <div class="paper-stack paper-back">${icon('slides', 34)}</div>
            <div class="paper-stack paper-middle"><span class="paper-grid"></span></div>
            <div class="paper-stack paper-front"><span class="paper-logo">简</span><span class="paper-line line-long"></span><span class="paper-line"></span><span class="paper-line line-short"></span><span class="paper-accent"></span></div>
            <span class="art-caption">MAKE ROOM FOR IDEAS</span>
          </div>
        </section>

        <section class="create-section page-enter delay-1">
          <div class="section-heading compact"><div><span class="eyebrow">START SOMETHING</span><h2>新建</h2></div><span class="section-meta">五种常用格式，一个入口</span></div>
          <div class="create-grid">
            ${createCard('writer', '文字文档', '撰写、排版与打印', '01', 'file')}
            ${createCard('sheet', '电子表格', '数据、公式与图表', '02', 'table')}
            ${createCard('slides', '演示文稿', '结构、设计与放映', '03', 'slides')}
            ${createCard('pdf', 'PDF 阅读', '打开、缩放与浏览', '04', 'pdf')}
            ${createCard('markdown', 'Markdown', '写作、大纲与实时预览', '05', 'markdown')}
          </div>
        </section>

        <div class="home-columns page-enter delay-2">
          <section class="recent-section">
            <div class="section-heading compact"><div><span class="eyebrow">PICK UP WHERE YOU LEFT OFF</span><h2>最近使用</h2></div><button class="text-button" data-nav="recent">查看全部${icon('arrow', 15)}</button></div>
            <div class="recent-list">${visible.length ? visible.map(documentRow).join('') : emptyRecent()}</div>
          </section>
          <aside class="template-section">
            <div class="section-heading compact"><div><span class="eyebrow">A HEAD START</span><h2>灵感模板</h2></div>${icon('spark', 18)}</div>
            <div class="template-grid">${templates.map((template) => `<button class="template-card template-${template.type}" data-template="${template.id}"><span class="template-mark">${template.mark || TEMPLATE_MARKS[template.type] || '简'}</span><span><strong>${template.name}</strong><small>${template.caption}</small></span>${icon('arrow', 15)}</button>`).join('')}</div>
            <div class="section-heading compact user-template-heading"><div><span class="eyebrow">SAVED ON THIS PC</span><h2>我的模板</h2></div><span class="section-meta">编辑文档后可“存为模板”</span></div>
            <div class="user-template-list" data-user-templates><span class="user-template-empty">正在读取本机模板…</span></div>
          </aside>
        </div>

        <footer class="home-footer page-enter delay-3"><span>简作 Office 1.0</span><span>为专注而设计</span><span class="footer-line"></span><span>${icon('shield', 14)} 无广告 · 无追踪</span></footer>`}
    </div>`;
}

function createCard(type, title, caption, number, iconName) {
  return `<button class="create-card create-${type}" data-new="${type}"><span class="create-number">${number}</span><span class="create-icon">${icon(iconName, 27)}</span><span class="create-copy"><strong>${title}</strong><small>${caption}</small></span><span class="create-arrow">${icon('arrow', 18)}</span></button>`;
}

function emptyRecent() {
  return `<div class="empty-state">${icon('folder', 34)}<strong>这里还没有文档</strong><span>打开一个本地文件，或新建空白文档。</span></div>`;
}

export function bindHome({ recentOnly = false } = {}) {
  const root = document.querySelector('.home-page');
  const search = root.querySelector('#home-search');
  search?.addEventListener('input', () => {
    const query = search.value.trim().toLowerCase();
    root.querySelectorAll('.recent-row').forEach((row) => {
      const text = row.textContent.toLowerCase();
      row.hidden = query ? !text.includes(query) : false;
    });
    root.querySelectorAll('.template-card').forEach((card) => {
      card.hidden = query ? !card.textContent.toLowerCase().includes(query) : false;
    });
    root.querySelectorAll('.user-template-row').forEach((row) => {
      row.hidden = query ? !row.textContent.toLowerCase().includes(query) : false;
    });
  });

  const list = root.querySelector('[data-user-templates]');
  let stopHome = null;
  if (list) {
    let alive = true;
    stopHome = () => { alive = false; };
    const fill = async () => {
      const items = await listUserTemplates();
      if (!alive || !list.isConnected) return;
      list.innerHTML = items.length
        ? items.map((item) => `<div class="user-template-row"><button class="user-template-main" data-user-template="${escapeHtml(item.id)}"><span class="user-template-mark">${TEMPLATE_MARKS[item.type] || '简'}</span><span class="user-template-copy"><strong>${escapeHtml(item.name)}</strong><small>${escapeHtml(item.caption || '')} · ${escapeHtml(TYPE_META[item.type]?.label || '')} · ${relativeTime(item.createdAt)}</small></span>${icon('arrow', 15)}</button><button class="icon-button" data-delete-template="${escapeHtml(item.id)}" title="删除模板">${icon('trash', 15)}</button></div>`).join('')
        : '<span class="user-template-empty">还没有自建模板。在文档里点“存为模板”，下次就能一键复用版式与内容。</span>';
    };
    fill().catch(() => {
      if (alive && list.isConnected) list.innerHTML = '<span class="user-template-empty">本机模板读取失败，可直接使用上方内置模板。</span>';
    });
    list.addEventListener('click', async (event) => {
      const remove = event.target.closest('[data-delete-template]');
      if (remove) {
        event.stopPropagation();
        if (!window.confirm('确定删除这个本机模板吗？不会删除任何文档。')) return;
        try {
          await deleteUserTemplate(remove.dataset.deleteTemplate);
          await fill();
          toast('模板已删除');
        } catch (error) {
          toast(`删除失败：${error.message}`, 'error');
        }
        return;
      }
      const open = event.target.closest('[data-user-template]');
      if (open) {
        try {
          await window.jianzuoApp.openUserTemplate(open.dataset.userTemplate);
        } catch (error) {
          toast(`模板打开失败：${error.message}`, 'error');
        }
      }
    });
  }

  root.querySelectorAll('[data-remove-doc]').forEach((button) => {
    button.addEventListener('click', () => {
      removeRecent(button.dataset.removeDoc);
      window.jianzuoApp.render();
    });
  });

  root.querySelector('[data-clear-history]')?.addEventListener('click', () => {
    if (!window.confirm('确定清空全部历史记录吗？这不会删除本地文档。')) return;
    clearRecents();
    window.jianzuoApp.render();
  });

  root.querySelectorAll('[data-open-doc]').forEach((button) => {
    button.addEventListener('click', () => {
      const doc = getRecents().find((item) => item.id === button.dataset.openDoc);
      if (doc) window.jianzuoApp.openSeed(doc).catch((error) => toast(`历史文档打开失败：${error.message}`, 'error'));
    });
  });

  return stopHome;
}
