import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { CallToolResultSchema } from '@modelcontextprotocol/sdk/types.js';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/resilient-fetch.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const client = new Client({ name: 'jianzuo-self-test', version: '1.0.0' });
const mcpUrl = process.argv[2] || process.env.JIANZUO_MCP_URL || 'http://127.0.0.1:8765/mcp';
async function readMcpToken() {
  const targets = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`);
  const target = targets.find((item) => item.type === 'page');
  if (!target) throw new Error('无法从桌面验收实例读取 MCP 令牌');
  const socket = new WebSocket(target.webSocketDebuggerUrl);
  await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
  const response = await new Promise((resolve, reject) => {
    socket.onmessage = (event) => {
      const message = JSON.parse(event.data);
      if (message.id === 1) resolve(message.result);
    };
    socket.onerror = reject;
    socket.send(JSON.stringify({ id: 1, method: 'Runtime.evaluate', params: { expression: 'window.jianzuo.getMcpStatus()', awaitPromise: true, returnByValue: true } }));
  });
  socket.close();
  if (!response.result?.value?.token) throw new Error('MCP 令牌尚未就绪');
  return response.result.value.token;
}
const token = process.argv[3] || process.env.JIANZUO_MCP_TOKEN || await readMcpToken();
const originStatus = await fetch(mcpUrl, { method: 'POST', headers: { Origin: 'https://example.invalid', Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: '{}' }).then((response) => response.status);
const noAuthStatus = await fetch(mcpUrl, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}' }).then((response) => response.status);
const wrongTokenStatus = await fetch(mcpUrl, { method: 'POST', headers: { Authorization: 'Bearer invalid', 'Content-Type': 'application/json' }, body: '{}' }).then((response) => response.status);
const transport = new StreamableHTTPClientTransport(new URL(mcpUrl), { requestInit: { headers: { Authorization: `Bearer ${token}` } } });
await client.connect(transport);

async function call(name, args = {}) {
  const result = await client.request({ method: 'tools/call', params: { name, arguments: args } }, CallToolResultSchema);
  if (result.isError) throw new Error(`${name} ${JSON.stringify(args)}: ${result.content.map((item) => item.text).join(' ')}`);
  return JSON.parse(result.content.find((item) => item.type === 'text').text);
}

const tools = await client.listTools();
const status = await call('app_status');
const writer = await call('create_document', { type: 'writer', title: 'MCP 验证文档' });
await call('update_writer', { html: '<h1>MCP 验证文档</h1><p>由大模型工具写入。</p>' });
const writerRead = await call('get_active_document');
await call('save_active', { format: 'docx' });
await call('save_active', { format: 'md' });

const sheet = await call('create_document', { type: 'sheet', title: 'MCP 验证表' });
await call('update_sheet', { rows: [['项目', '数值'], ['甲', 10], ['乙', 20], ['合计', '=SUM(B2:B3)']] });
await call('update_sheet', {
  cells: { D1: '状态', D2: '高' },
  styles: { A1: { bold: true, fill: 'E7EEE8' } },
  merges: ['A5:B5'],
  comments: { A1: 'MCP 审计批注' },
  validations: { D2: { type: 'list', values: ['高', '低'] } },
  conditionalFormats: [{ range: 'B2:B3', type: 'number', operator: 'greater', value: 15, fill: 'F4E8D4' }]
});
const sheetRead = await call('get_active_document');
await call('save_active', { format: 'xlsx' });
for (const format of ['csv', 'tsv', 'html', 'xml']) {
  console.log(`MCP 导出表格 ${format}`);
  await call('save_active', { format });
}

const slides = await call('create_document', { type: 'slides', title: 'MCP 验证演示' });
await call('update_slides', { slides: [{ title: 'MCP 演示', bullets: ['第一要点', '第二要点'], layout: 'content' }] });
const slidesRead = await call('get_active_document');
await call('save_active', { format: 'pptx' });
for (const format of ['html', 'txt']) {
  console.log(`MCP 导出演示 ${format}`);
  await call('save_active', { format });
}

const markdown = await call('create_document', { type: 'markdown', title: 'MCP Markdown 验证' });
await call('update_markdown', { markdown: '# MCP 标题\n\n- 第一项\n- 第二项\n', append: true });
const markdownRead = await call('get_active_document');
await call('save_active', { format: 'markdown' });

const recents = await call('list_documents');
const pdfPath = `${process.cwd()}/test-artifacts/import.pdf`;
await call('open_document', { path: pdfPath });
let pdfRead = await call('get_active_document');
for (let index = 0; index < 50 && pdfRead.pageCount !== 2; index += 1) {
  await new Promise((resolve) => setTimeout(resolve, 200));
  pdfRead = await call('get_active_document');
}
const splitResult = await call('pdf_operation', { operation: 'split', pages: '1' });
let splitPages = 0;
for (let index = 0; index < 50 && pdfRead.pageCount !== 1; index += 1) {
  await new Promise((resolve) => setTimeout(resolve, 200));
  pdfRead = await call('get_active_document');
  splitPages = pdfRead.pageCount;
}
await call('open_document', { path: pdfPath });
for (let index = 0; index < 50 && pdfRead.pageCount !== 2; index += 1) {
  await new Promise((resolve) => setTimeout(resolve, 200));
  pdfRead = await call('get_active_document');
}
const mergeResult = await call('pdf_operation', { operation: 'merge', secondFilePath: pdfPath });
for (let index = 0; index < 50 && pdfRead.pageCount !== 4; index += 1) {
  await new Promise((resolve) => setTimeout(resolve, 200));
  pdfRead = await call('get_active_document');
}
const output = {
  toolCount: tools.tools.length,
  originBlocked: originStatus === 403,
  noAuthBlocked: noAuthStatus === 401,
  wrongTokenBlocked: wrongTokenStatus === 401,
  tokenExposedInStatus: Object.hasOwn(status.mcp, 'token'),
  status,
  writer: { created: writer.type, text: writerRead.text },
  sheet: { created: sheet.type, activeSheet: sheetRead.activeSheet, formula: sheetRead.sheets[0].cells.B4, styled: sheetRead.sheets[0].styles.A1?.bold, merges: sheetRead.sheets[0].merges, comment: sheetRead.sheets[0].comments.A1, validation: sheetRead.sheets[0].validations.D2?.type, conditionalFormats: sheetRead.sheets[0].conditionalFormats.length },
  slides: { created: slides.type, slideCount: slidesRead.slides.length },
  markdown: { created: markdown.type, markdown: markdownRead.markdown },
  pdf: { split: splitResult.operation, splitPages, merge: mergeResult.operation, mergePages: pdfRead.pageCount },
  saved: recents.slice(0, 3).map((item) => ({ name: item.name, type: item.type, path: item.path }))
};
console.log(JSON.stringify(output, null, 2));
if (tools.tools.length < 10 || originStatus !== 403 || noAuthStatus !== 401 || wrongTokenStatus !== 401 || output.tokenExposedInStatus || !writerRead.text.includes('由大模型工具写入') || sheetRead.sheets[0].cells.B4 !== '=SUM(B2:B3)' || !sheetRead.sheets[0].styles.A1?.bold || !sheetRead.sheets[0].merges.includes('A5:B5') || sheetRead.sheets[0].comments.A1 !== 'MCP 审计批注' || sheetRead.sheets[0].validations.D2?.type !== 'list' || sheetRead.sheets[0].conditionalFormats.length !== 1 || slidesRead.slides.length !== 1 || markdownRead.type !== 'markdown' || !markdownRead.markdown.includes('# MCP 标题') || !markdownRead.markdown.includes('- 第二项') || output.saved.some((item) => !item.path) || splitPages !== 1 || pdfRead.pageCount !== 4) process.exitCode = 1;
await client.close();
