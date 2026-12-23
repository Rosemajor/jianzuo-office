import { icon } from '../icons.js';
import { getSettings, updateSettings } from '../store.js';
import { clearRecents, getRecents } from '../store.js';
import { toast } from '../file-utils.js';

export function renderSettings() {
  const settings = getSettings();
  const docs = getRecents();
  return `
    <div class="settings-page page-enter">
      <header class="workspace-page-header"><div><span class="eyebrow">MAKE IT YOURS</span><h1>设置</h1><p>保持简单，也保持可控。</p></div></header>
      <div class="settings-layout">
        <section class="settings-card">
          <div class="settings-card-title">${icon('palette', 20)}<div><h2>外观</h2><p>选择适合当前环境的显示方式。</p></div></div>
          <div class="theme-options">
            <button class="theme-option ${settings.theme === 'light' ? 'is-selected' : ''}" data-setting-theme="light"><span class="theme-preview preview-light"><i></i><i></i><i></i></span><strong>浅色</strong><small>纸张与墨绿</small>${settings.theme === 'light' ? icon('check', 16) : ''}</button>
            <button class="theme-option ${settings.theme === 'dark' ? 'is-selected' : ''}" data-setting-theme="dark"><span class="theme-preview preview-dark"><i></i><i></i><i></i></span><strong>深色</strong><small>夜间与专注</small>${settings.theme === 'dark' ? icon('check', 16) : ''}</button>
          </div>
          <label class="setting-row"><span><strong>紧凑布局</strong><small>缩小间距，在一屏容纳更多内容。</small></span><input type="checkbox" data-setting="compact" ${settings.compact ? 'checked' : ''}/><i class="switch"></i></label>
        </section>
        <section class="settings-card">
          <div class="settings-card-title">${icon('save', 20)}<div><h2>文档</h2><p>你的文件始终由你掌控。</p></div></div>
          <label class="setting-row"><span><strong>自动保存提示</strong><small>编辑后提醒保存原文件；恢复草稿始终在本机自动保留，不替代正式保存。</small></span><input type="checkbox" data-setting="autoSave" ${settings.autoSave ? 'checked' : ''}/><i class="switch"></i></label>
          <div class="setting-row static"><span><strong>默认保存位置</strong><small>由系统文件对话框选择，不强制写入固定目录。</small></span><span class="setting-value">每次询问</span></div>
          <div class="setting-row static"><span><strong>最近文档</strong><small>仅保存文件名、类型和时间，不保存正文。</small></span><button class="text-button danger" data-clear-recents>清空列表 (${docs.length})</button></div>
        </section>
        <section class="settings-card mcp-card">
          <div class="settings-card-title">${icon('command', 20)}<div><h2>MCP 大模型对接</h2><p>仅监听本机回环地址，供 Qoder 或其他 MCP 客户端调用。</p></div><span class="mcp-state" data-mcp-state>检测中</span></div>
          <div class="mcp-endpoint"><span>服务地址</span><code data-mcp-url>正在读取…</code><button class="button button-compact" data-copy-mcp>${icon('copy', 14)}复制</button></div>
          <div class="mcp-endpoint"><span>访问令牌</span><code data-mcp-token>正在读取…</code><button class="button button-compact" data-copy-mcp-token>${icon('copy', 14)}复制</button></div>
          <div class="mcp-tools"><span>文档创建 / 读取 / 编辑 / 保存</span><span>表格单元格与公式</span><span>幻灯片生成</span><span>PDF 合并 / 拆分 / 旋转</span></div>
          <p class="mcp-note">${icon('shield', 13)} 仅监听本机回环地址，调用需携带访问令牌；关闭简作后服务同时停止。</p>
        </section>
        <section class="settings-card ai-settings-card">
          <div class="settings-card-title">${icon('spark', 20)}<div><h2>AI 模型设置</h2><p>接入你自己的 OpenAI 兼容模型，高级功能与 AI 对话共用此配置。</p></div><span class="mcp-state" data-ai-state>检测中</span></div>
          <div class="ai-form-grid">
            <label class="ai-field ai-field-wide"><span>API Base URL</span><input data-ai-base type="url" autocomplete="off" spellcheck="false" placeholder="http://127.0.0.1:8000/v1"/><small>填写服务地址，通常以 /v1 结尾；也可填写完整 /chat/completions 地址。</small></label>
            <label class="ai-field"><span>模型名称</span><input data-ai-model autocomplete="off" spellcheck="false" placeholder="例如 qwen3"/></label>
            <label class="ai-field"><span>API Key</span><input data-ai-key type="password" autocomplete="new-password" spellcheck="false" placeholder="可选；本地模型可留空"/><small data-ai-key-hint>密钥使用系统安全存储，不写入浏览器本地存储。</small></label>
            <label class="ai-field"><span>温度</span><input data-ai-temperature type="number" min="0" max="2" step="0.1" value="0.2"/></label>
            <label class="ai-field"><span>最大输出 Token</span><input data-ai-tokens type="number" min="64" max="32768" step="64" value="2048"/></label>
          </div>
          <p class="mcp-note">${icon('shield', 13)} 不限定厂商。只有在你发送 AI 消息或点击连接测试时，当前所需内容才会发送到你配置的服务。</p>
          <div class="ai-settings-actions"><button class="button button-primary" data-ai-save>${icon('save', 15)}保存设置</button><button class="button" data-ai-test>${icon('play', 15)}测试连接</button><button class="text-button danger" data-ai-clear>清除配置</button></div>
        </section>
        <section class="settings-card privacy-card">
          <div class="privacy-emblem">${icon('shield', 34)}</div><div><span class="eyebrow">PRIVATE BY DESIGN</span><h2>本地优先，不需要账号。</h2><p>简作不内置广告、不采集文档内容，也不要求登录。打开和保存文件都由本机完成。</p></div>
        </section>
        <section class="settings-card about-card"><div><span class="eyebrow">ABOUT</span><h2>简作 Office 1.0.0</h2><p>一个为安静工作而设计的本地办公套件。</p></div><span class="about-seal">简</span></section>
      </div>
    </div>`;
}

export function bindSettings() {
  let mcpToken = '';
  const refreshMcp = async () => {
    const status = window.jianzuo ? await window.jianzuo.getMcpStatus() : { ok: false, error: '仅桌面版可用' };
    mcpToken = status.token || '';
    const state = document.querySelector('[data-mcp-state]');
    const url = document.querySelector('[data-mcp-url]');
    const token = document.querySelector('[data-mcp-token]');
    if (state) {
      state.textContent = status.ok ? '已就绪' : '未启动';
      state.classList.toggle('is-ready', Boolean(status.ok));
    }
    if (url) url.textContent = status.url || status.error || '不可用';
    if (token) token.textContent = mcpToken ? '已启用（点击复制）' : '不可用';
  };
  refreshMcp();
  document.querySelector('[data-copy-mcp]')?.addEventListener('click', async () => {
    const url = document.querySelector('[data-mcp-url]')?.textContent;
    if (!url || !url.startsWith('http')) return;
    try {
      await navigator.clipboard.writeText(url);
      toast('MCP 地址已复制');
    } catch {
      toast('复制失败，请手动选择地址', 'error');
    }
  });
  document.querySelector('[data-copy-mcp-token]')?.addEventListener('click', async () => {
    if (!mcpToken) return;
    try {
      await navigator.clipboard.writeText(mcpToken);
      toast('MCP 访问令牌已复制');
    } catch {
      toast('复制失败，请重新打开设置', 'error');
    }
  });
  const aiState = document.querySelector('[data-ai-state]');
  const aiSave = document.querySelector('[data-ai-save]');
  const aiTest = document.querySelector('[data-ai-test]');
  const aiClear = document.querySelector('[data-ai-clear]');
  const showAiState = (text, ready = false) => {
    if (!aiState) return;
    aiState.textContent = text;
    aiState.classList.toggle('is-ready', ready);
  };
  const fillAiStatus = (status) => {
    document.querySelector('[data-ai-base]').value = status.baseUrl || '';
    document.querySelector('[data-ai-model]').value = status.model || '';
    document.querySelector('[data-ai-temperature]').value = status.temperature ?? 0.2;
    document.querySelector('[data-ai-tokens]').value = status.maxTokens ?? 2048;
    document.querySelector('[data-ai-key]').value = '';
    document.querySelector('[data-ai-key-hint]').textContent = status.hasKey ? '已安全保存；留空表示保持不变。' : '密钥使用系统安全存储，不写入浏览器本地存储。';
    showAiState(status.baseUrl && status.model ? '已配置' : '未配置', Boolean(status.baseUrl && status.model));
  };
  const saveAiConfig = async (notify = true) => {
    const baseUrl = document.querySelector('[data-ai-base]').value.trim();
    const model = document.querySelector('[data-ai-model]').value.trim();
    if (!baseUrl || !model) {
      toast('请填写 API 地址和模型名称', 'error');
      return null;
    }
    if (!window.jianzuo?.saveAiSettings) {
      toast('仅桌面版支持 AI 模型设置', 'error');
      return null;
    }
    aiSave.disabled = true;
    aiTest.disabled = true;
    showAiState('保存中');
    try {
      const status = await window.jianzuo.saveAiSettings({
        baseUrl, model,
        apiKey: document.querySelector('[data-ai-key]').value,
        temperature: Number(document.querySelector('[data-ai-temperature]').value),
        maxTokens: Number(document.querySelector('[data-ai-tokens]').value)
      });
      fillAiStatus(status);
      if (notify) toast('AI 模型设置已保存');
      return status;
    } catch (error) {
      showAiState('保存失败');
      toast(error.message || 'AI 模型设置保存失败', 'error');
      return null;
    } finally {
      aiSave.disabled = false;
      aiTest.disabled = false;
    }
  };
  if (window.jianzuo?.getAiStatus) {
    window.jianzuo.getAiStatus().then(fillAiStatus).catch((error) => showAiState(error.message || '读取失败'));
  } else showAiState('仅桌面版可用');
  aiSave?.addEventListener('click', () => saveAiConfig());
  aiTest?.addEventListener('click', async () => {
    if (!await saveAiConfig(false)) return;
    showAiState('连接中');
    aiTest.disabled = true;
    try {
      await window.jianzuo.testAi();
      showAiState('连接成功', true);
      toast('AI 模型连接成功');
    } catch (error) {
      showAiState('连接失败');
      toast(error.message || 'AI 模型连接失败', 'error');
    } finally {
      aiTest.disabled = false;
    }
  });
  aiClear?.addEventListener('click', async () => {
    if (!window.confirm('确定清除已保存的 AI 模型配置和密钥吗？')) return;
    try {
      fillAiStatus(await window.jianzuo.clearAiSettings());
      toast('AI 模型配置已清除');
    } catch (error) {
      toast(error.message || '清除失败', 'error');
    }
  });
  document.querySelectorAll('[data-setting-theme]').forEach((button) => {
    button.addEventListener('click', () => {
      updateSettings({ theme: button.dataset.settingTheme });
      window.jianzuoApp.render();
    });
  });
  document.querySelectorAll('[data-setting]').forEach((input) => {
    input.addEventListener('change', () => updateSettings({ [input.dataset.setting]: input.checked }));
  });
  document.querySelector('[data-clear-recents]')?.addEventListener('click', () => {
    clearRecents();
    window.jianzuoApp.render();
    toast('最近文档列表已清空');
  });
}
