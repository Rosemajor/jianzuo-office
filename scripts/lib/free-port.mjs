// 本机对回环端口做 connect/bind 探测会留下后遗症：随后真正监听该端口的进程能 accept，
// 但连接常被重置或永不回包。因此这里只随机给出高位端口，绝不探测；
// 由使用者真实 bind，失败就换一个再来。
export function randomPort(from = 45000, span = 15000) {
  return from + Math.floor(Math.random() * span);
}

export async function withPortRetry(run, tries = 6) {
  let lastError;
  for (let attempt = 0; attempt < tries; attempt += 1) {
    try {
      return await run(randomPort());
    } catch (error) {
      lastError = error;
      if (!/EADDRINUSE|Address already in use/i.test(`${error?.code} ${error?.message}`)) throw error;
      await new Promise((resolve) => setTimeout(resolve, 120));
    }
  }
  throw lastError;
}
