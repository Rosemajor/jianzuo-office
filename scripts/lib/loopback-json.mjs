import http from 'node:http';

// 回环 CDP 由浏览器主线程应答：应用解析大文档时响应可能慢到数秒，
// 超时太短会反复打断连接、反而让后续请求全挂。统一用 node:http（agent:false + Connection: close）、8 秒超时、少量重试。
export function loopbackJson(url, { tries = 4, timeoutMs = 8000 } = {}) {
  return new Promise((resolve, reject) => {
    let attempt = 0;
    const next = () => {
      attempt += 1;
      const request = http.get(url, { agent: false, headers: { Connection: 'close' } }, (response) => {
        let body = '';
        response.setEncoding('utf8');
        response.on('data', (chunk) => { body += chunk; });
        response.on('end', () => {
          try {
            resolve(JSON.parse(body));
          } catch (error) {
            retry(error);
          }
        });
        response.on('error', () => retry(new Error(`回环响应读取失败 ${url}`)));
      });
      request.setTimeout(timeoutMs, () => {
        request.destroy(new Error(`回环请求超时 ${url}`));
      });
      request.on('error', (error) => retry(error));
    };
    const retry = (error) => {
      if (attempt >= tries) reject(error);
      else setTimeout(next, Math.min(600, 60 * attempt));
    };
    next();
  });
}
