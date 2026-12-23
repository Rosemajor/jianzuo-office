const http = require('node:http');
const { randomBytes, timingSafeEqual } = require('node:crypto');
const { McpServer } = require('@modelcontextprotocol/sdk/server/mcp.js');
const { StreamableHTTPServerTransport } = require('@modelcontextprotocol/sdk/server/streamableHttp.js');
const z = require('zod/v4');

function textResult(value) {
  return { content: [{ type: 'text', text: JSON.stringify(value, null, 2) }] };
}

function createServer(executeRenderer) {
  const server = new McpServer({ name: 'jianzuo-office', version: '1.0.0' }, { capabilities: { tools: {} } });
  const run = (command, args = {}) => executeRenderer(command, args);

  server.registerTool('app_status', { description: '获取简作 Office 当前界面、活动文档和本地 MCP 状态。' }, async () => textResult(await run('app_status')));
  server.registerTool('list_documents', { description: '列出历史文档，返回 id、名称、类型、路径和最近打开时间。' }, async () => textResult(await run('list_documents')));
  server.registerTool('create_document', {
    description: '创建文字、表格、演示或 Markdown 文档。',
    inputSchema: { type: z.enum(['writer', 'sheet', 'slides', 'markdown']), title: z.string().optional(), template: z.string().optional() }
  }, async (args) => textResult(await run('create_document', args)));
  server.registerTool('open_document', {
    description: '按历史文档 id 或本机绝对路径打开文档。',
    inputSchema: { id: z.string().optional(), path: z.string().optional() }
  }, async (args) => textResult(await run('open_document', args)));
  server.registerTool('get_active_document', { description: '读取当前活动文档的结构与内容。' }, async () => textResult(await run('get_active_document')));
  server.registerTool('update_writer', {
    description: '更新当前文字文档，可设置标题、HTML、纯文本或追加内容。',
    inputSchema: { title: z.string().optional(), html: z.string().optional(), text: z.string().optional(), append: z.boolean().optional() }
  }, async (args) => textResult(await run('update_writer', args)));
  server.registerTool('update_sheet', {
    description: '更新当前表格，可切换工作表、批量写单元格、样式、合并、批注、验证或条件格式。',
    inputSchema: {
      sheet: z.string().optional(),
      cells: z.record(z.string(), z.union([z.string(), z.number(), z.boolean()])).optional(),
      rows: z.array(z.array(z.union([z.string(), z.number(), z.boolean()]))).optional(),
      styles: z.record(z.string(), z.any()).optional(),
      merges: z.array(z.string()).optional(),
      comments: z.record(z.string(), z.string()).optional(),
      validations: z.record(z.string(), z.any()).optional(),
      conditionalFormats: z.array(z.any()).optional()
    }
  }, async (args) => textResult(await run('update_sheet', args)));
  server.registerTool('update_slides', {
    description: '更新当前演示文稿，可替换或追加幻灯片。',
    inputSchema: { slides: z.array(z.object({ title: z.string().optional(), subtitle: z.string().optional(), kicker: z.string().optional(), bullets: z.array(z.string()).optional(), notes: z.string().optional(), layout: z.enum(['title', 'content', 'section']).optional() })), append: z.boolean().optional() }
  }, async (args) => textResult(await run('update_slides', args)));
  server.registerTool('update_markdown', {
    description: '更新当前 Markdown 文档，可替换或追加 Markdown 源码。',
    inputSchema: { markdown: z.string().max(300000).optional(), text: z.string().max(300000).optional(), append: z.boolean().optional(), title: z.string().optional() }
  }, async (args) => textResult(await run('update_markdown', args)));
  server.registerTool('save_active', {
    description: '保存当前文档；可按文档类型导出 CSV、TSV、HTML、XML、Markdown 或 TXT。',
    inputSchema: { format: z.enum(['docx', 'xlsx', 'pptx', 'markdown', 'csv', 'tsv', 'html', 'xml', 'md', 'txt']).optional() }
  }, async (args) => textResult(await run('save_active', args)));
  server.registerTool('pdf_operation', {
    description: '对当前 PDF 执行拆分、删除当前页、旋转保存或合并另一个本机 PDF。',
    inputSchema: { operation: z.enum(['split', 'delete-page', 'rotate-save', 'merge']), pages: z.string().optional(), secondFilePath: z.string().optional() }
  }, async (args) => textResult(await run('pdf_operation', args)));
  return server;
}

async function startMcpServer(executeRenderer) {
  const token = randomBytes(32).toString('hex');
  const expectedAuthorization = Buffer.from(`Bearer ${token}`);
  for (let port = 8765; port < 8775; port += 1) {
    const httpServer = http.createServer(async (request, response) => {
      if (request.headers.origin) {
        response.writeHead(403, { 'Content-Type': 'application/json; charset=utf-8' });
        response.end(JSON.stringify({ error: '本地 MCP 仅允许桌面客户端调用' }));
        return;
      }
      if (!/^(?:127\.0\.0\.1|localhost):\d+$/.test(request.headers.host || '')) {
        response.writeHead(403, { 'Content-Type': 'application/json; charset=utf-8' });
        response.end(JSON.stringify({ error: '不受信任的本地服务主机' }));
        return;
      }
      if (request.method === 'OPTIONS') {
        response.writeHead(204).end();
        return;
      }
      if (request.url === '/health') {
        response.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
        response.end(JSON.stringify({ ok: true, service: 'jianzuo-office', port }));
        return;
      }
      if (request.url !== '/mcp' || request.method !== 'POST') {
        response.writeHead(404, { 'Content-Type': 'application/json; charset=utf-8' });
        response.end(JSON.stringify({ error: 'Not found' }));
        return;
      }
      const authorization = Buffer.from(String(request.headers.authorization || ''));
      if (authorization.length !== expectedAuthorization.length || !timingSafeEqual(authorization, expectedAuthorization)) {
        response.writeHead(401, { 'Content-Type': 'application/json; charset=utf-8', 'WWW-Authenticate': 'Bearer' });
        response.end(JSON.stringify({ error: '需要有效的本地 MCP 访问令牌' }));
        return;
      }
      try {
        let body = '';
        let size = 0;
        for await (const chunk of request) {
          size += chunk.length;
          if (size > 2 * 1024 * 1024) throw new Error('MCP 请求内容过大');
          body += chunk;
        }
        const parsed = body ? JSON.parse(body) : undefined;
        const server = createServer(executeRenderer);
        const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined });
        await server.connect(transport);
        await transport.handleRequest(request, response, parsed);
        response.on('close', () => {
          transport.close();
          server.close();
        });
      } catch (error) {
        if (!response.headersSent) response.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
        if (!response.writableEnded) response.end(JSON.stringify({ error: error.message }));
      }
    });
    try {
      await new Promise((resolve, reject) => {
        httpServer.once('error', reject);
        httpServer.listen(port, '127.0.0.1', resolve);
      });
      return { ok: true, port, url: `http://127.0.0.1:${port}/mcp`, healthUrl: `http://127.0.0.1:${port}/health`, token, close: () => new Promise((resolve) => httpServer.close(resolve)) };
    } catch (error) {
      if (error.code !== 'EADDRINUSE') throw error;
    }
  }
  return { ok: false, error: '8765-8774 端口均被占用' };
}

module.exports = { startMcpServer };
