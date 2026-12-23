// 本机回环偶发 ECONNREFUSED / ECONNRESET，会把测法抖动误报成产品缺陷。
// 只对“连接级失败”重试，响应已建立或业务报错时原样抛出。
const nativeFetch = globalThis.fetch;
const retryable = (error) => {
  const code = String(error?.cause?.code || error?.code || '');
  return /ECONNREFUSED|ECONNRESET|ETIMEDOUT|EPIPE|UND_ERR_SOCKET/.test(code) || /fetch failed/i.test(String(error?.message || ''));
};

globalThis.fetch = async (input, init) => {
  let lastError;
  for (let attempt = 0; attempt < 5; attempt += 1) {
    try {
      return await nativeFetch(input, init);
    } catch (error) {
      lastError = error;
      if (!retryable(error)) throw error;
      await new Promise((resolve) => setTimeout(resolve, 150 * (attempt + 1)));
    }
  }
  throw lastError;
};
