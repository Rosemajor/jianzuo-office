import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { CallToolResultSchema } from '@modelcontextprotocol/sdk/types.js';
import { loopbackJson } from './lib/loopback-json.mjs';
import './lib/resilient-fetch.mjs';
import './lib/quiet-socket-error.mjs';
const cdpPort = Number(process.env.JIANZUO_CDP_PORT || 9222);

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const targets = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/list`);
const target = targets.find((item) => item.type === 'page');
if (!target) throw new Error('No Electron page target');
const socket = new WebSocket(target.webSocketDebuggerUrl);
await new Promise((resolve, reject) => { socket.onopen = resolve; socket.onerror = reject; });
  socket.onerror = () => {};
const cdpResponse = await new Promise((resolve, reject) => {
  socket.onmessage = (event) => {
    const message = JSON.parse(event.data);
    if (message.id === 1) resolve(message.result);
  };
  socket.onerror = reject;
  socket.send(JSON.stringify({ id: 1, method: 'Runtime.evaluate', params: { expression: 'window.jianzuo.getMcpStatus()', awaitPromise: true, returnByValue: true } }));
});
const status = cdpResponse.result.value;
let sequence = 1;
const pending = new Map();
socket.onmessage = (event) => {
  const message = JSON.parse(event.data);
  if (pending.has(message.id)) { pending.get(message.id)(message.result); pending.delete(message.id); }
};
const evaluate = async (expression) => {
  const response = await new Promise((resolve) => { const id = ++sequence; pending.set(id, resolve); socket.send(JSON.stringify({ id, method: 'Runtime.evaluate', params: { expression, awaitPromise: true, returnByValue: true } })); });
  if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description || response.exceptionDetails.text);
  return response.result.value;
};
const client = new Client({ name: 'jianzuo-sheet-benchmark', version: '1.0.0' });
const transport = new StreamableHTTPClientTransport(new URL(status.url), { requestInit: { headers: { Authorization: `Bearer ${status.token}` } } });
await client.connect(transport);
const call = async (name, args = {}) => {
  const result = await client.request({ method: 'tools/call', params: { name, arguments: args } }, CallToolResultSchema);
  if (result.isError) throw new Error(result.content.map((item) => item.text).join(' '));
  return JSON.parse(result.content.find((item) => item.type === 'text').text);
};
await call('create_document', { type: 'sheet', title: '大表格性能基准' });
const rows = Array.from({ length: 200 }, (_, row) => Array.from({ length: 20 }, (_, column) => (row * 20 + column) % 50));
const baseStart = performance.now();
await call('update_sheet', { rows });
const baseRenderMs = performance.now() - baseStart;
await sleep(300);
const conditionalRule = process.argv[3] === 'nomatch'
  ? { range: 'A1:T200', type: 'text', value: 'NO_MATCH', fill: 'F4E8D4' }
  : { range: 'A1:T200', type: 'duplicate', fill: 'F4E8D4' };
const conditionalStart = performance.now();
await call('update_sheet', { conditionalFormats: [conditionalRule] });
const duplicateRenderMs = performance.now() - conditionalStart;
const readyStart = performance.now();
while (!(await evaluate("document.querySelector('.sheet-grid-wrap')?.dataset.conditionalReady === 'true'")) && performance.now() - readyStart < 15000) await sleep(50);
const conditionalReadyMs = performance.now() - conditionalStart;
const formattedCells = await evaluate("document.querySelectorAll('.sheet-grid td[class*=cf-fill-], .sheet-grid td[class*=cf-color-]').length");
await evaluate("(() => { const grid = document.querySelector('.sheet-grid-wrap'); grid.scrollTop = 5000; grid.dispatchEvent(new Event('scroll')); })()");
await sleep(500);
const bottomFormatted = await evaluate("!!document.querySelector('td[data-row=\"180\"][data-col=\"0\"]')?.classList.contains('cf-fill-F4E8D4')");
await sleep(300);
const inputStart = performance.now();
await call('update_sheet', { cells: { A1: 51 } });
const inputRenderMs = performance.now() - inputStart;
const snapshot = await call('get_active_document');
const output = {
  label: process.argv[2] || 'sheet-benchmark',
  rows: snapshot.sheets[0].rows,
  columns: snapshot.sheets[0].cols,
  populatedCells: Object.keys(snapshot.sheets[0].cells).length,
  conditionalRules: snapshot.sheets[0].conditionalFormats.length,
  baseRenderMs: Number(baseRenderMs.toFixed(2)),
  duplicateRenderMs: Number(duplicateRenderMs.toFixed(2)),
  conditionalReadyMs: Number(conditionalReadyMs.toFixed(2)),
  formattedVisibleCells: formattedCells,
  bottomFormatted,
  inputRenderMs: Number(inputRenderMs.toFixed(2))
};
console.log(JSON.stringify(output, null, 2));
await client.close();
socket.close();
const browserInfo = await loopbackJson(`http://127.0.0.1:${cdpPort}/json/version`);
const browserSocket = new WebSocket(browserInfo.webSocketDebuggerUrl);
await new Promise((resolve, reject) => { browserSocket.onopen = resolve; browserSocket.onerror = reject; });
  browserSocket.onerror = () => {};
browserSocket.send(JSON.stringify({ id: 1, method: 'Browser.close' }));
await sleep(400);
browserSocket.close();
