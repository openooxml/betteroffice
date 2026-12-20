export function parseRemoteFontCssUrl(value: string, pageUrl?: string): URL {
  const url = new URL(value, pageUrl);
  if (url.protocol !== 'https:' && !(url.protocol === 'http:' && ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname))) {
    throw new TypeError(`Remote font CSS must be served over https: ${url.href}`);
  }
  return url;
}
