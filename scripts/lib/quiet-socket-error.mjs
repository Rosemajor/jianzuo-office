// 验收脚本在收尾时会 kill 应用进程，此时仍打开的 CDP WebSocket 会派发一个 ErrorEvent。
// Node 把它当作未捕获异常抛出，会让“断言其实全过”的用例以退出码 1 结束。
// 只吞这一类：脚本自身另有 exceptions 数组收集页面异常，不会因此漏掉产品错误。
const nativeWebSocket = globalThis.WebSocket;

if (nativeWebSocket) {
  globalThis.WebSocket = class QuietWebSocket extends nativeWebSocket {
    constructor(url, options) {
      super(url, options);
      this.addEventListener('error', () => {});
    }
  };
}

process.on('uncaughtException', (error) => {
  const target = error?.target;
  const isSocketEvent = error?.type === 'error' && target && typeof target.url === 'string' && typeof target.readyState === 'number';
  const isErrorEvent = typeof ErrorEvent === 'function' && error instanceof ErrorEvent;
  if (isSocketEvent || isErrorEvent) return;
  process.stderr.write(`${error?.stack || error}\n`);
  process.exitCode = 1;
  process.exit(1);
});
