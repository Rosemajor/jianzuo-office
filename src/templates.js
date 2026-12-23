export const builtinTemplates = [
  { id: 'blank', name: '空白文档', type: 'writer', caption: '从一页白纸开始', mark: 'Aa' },
  { id: 'meeting', name: '会议纪要', type: 'writer', caption: '结论、行动项一目了然', mark: '议' },
  { id: 'report', name: '项目报告', type: 'writer', caption: '目标、里程碑与下一步', mark: '报' },
  { id: 'letter', name: '正式信函', type: 'writer', caption: '称呼、正文与落款', mark: '函' },
  { id: 'budget', name: '月度预算', type: 'sheet', caption: '收支自动汇总', mark: '¥' },
  { id: 'pitch', name: '项目提案', type: 'slides', caption: '把想法讲清楚', mark: '呈' },
  { id: 'notes', name: 'Markdown 笔记', type: 'markdown', caption: '标题、清单与代码', mark: 'M↓' }
];

export async function listUserTemplates() {
  if (!window.jianzuo) return [];
  try {
    const templates = await window.jianzuo.listTemplates();
    return Array.isArray(templates) ? templates : [];
  } catch {
    return [];
  }
}

export function readUserTemplate(id) {
  return window.jianzuo.readTemplate(id);
}

export function saveUserTemplate({ name, type, caption, payload }) {
  return window.jianzuo.writeTemplate({ name, type, caption, payload });
}

export function deleteUserTemplate(id) {
  return window.jianzuo.deleteTemplate(id);
}
