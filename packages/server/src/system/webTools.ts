import dns from 'node:dns/promises';
import net from 'node:net';
import type { AppConfig, GroundingSource, WebSearchBackend } from '@gemini-office/shared';
import { runGeminiWebSearch } from '../providers/index.js';
import { resolveProvider } from '../config/store.js';

const MAX_FETCH_BYTES = 2 * 1024 * 1024; // 2 MB
const MAX_FETCH_CHARS = 20_000;
const MAX_REDIRECTS = 3;
const FETCH_TIMEOUT_MS = 12_000;

export function isDisallowedIp(rawIp: string): boolean {
  const ip = rawIp.trim().toLowerCase();
  if (!ip) return true;

  // Handle IPv4-mapped IPv6 like ::ffff:127.0.0.1
  if (ip.startsWith('::ffff:')) {
    const mapped = ip.slice(7);
    if (net.isIPv4(mapped)) return isDisallowedIp(mapped);
  }

  const ver = net.isIP(ip);
  if (ver === 4) {
    const parts = ip.split('.').map((n) => Number(n));
    if (parts.length !== 4 || parts.some((n) => Number.isNaN(n) || n < 0 || n > 255)) {
      return true;
    }
    const [a, b] = parts as [number, number, number, number];
    if (a === 0 || a === 10 || a === 127) return true;
    if (a === 169 && b === 254) return true; // link-local / cloud metadata
    if (a === 172 && b >= 16 && b <= 31) return true;
    if (a === 192 && b === 168) return true;
    if (a === 100 && b >= 64 && b <= 127) return true; // CGNAT
    if (a >= 224) return true; // multicast / reserved
    return false;
  }

  if (ver === 6) {
    if (ip === '::' || ip === '::1') return true;
    if (ip.startsWith('fc') || ip.startsWith('fd')) return true; // unique local
    if (ip.startsWith('fe8') || ip.startsWith('fe9') || ip.startsWith('fea') || ip.startsWith('feb')) {
      return true; // link-local fe80::/10
    }
    if (ip.startsWith('ff')) return true; // multicast
    return false;
  }

  return true;
}

export async function assertSafeExternalUrl(rawUrl: string): Promise<URL> {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    throw new Error('无效的 URL 格式');
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error('仅支持 http/https 协议的公开网页 URL');
  }
  const hostname = parsed.hostname.toLowerCase().replace(/^\[|\]$/g, '');
  if (!hostname) {
    throw new Error('URL 缺少主机名');
  }
  if (
    hostname === 'localhost' ||
    hostname.endsWith('.localhost') ||
    hostname.endsWith('.local') ||
    hostname.endsWith('.internal')
  ) {
    throw new Error('出于安全限制，禁止访问本机或内网地址');
  }

  if (net.isIP(hostname) !== 0) {
    if (isDisallowedIp(hostname)) {
      throw new Error('出于安全限制，禁止访问私有/保留 IP 地址');
    }
    return parsed;
  }

  let records: Array<{ address: string }>;
  try {
    records = await dns.lookup(hostname, { all: true, verbatim: true });
  } catch {
    throw new Error(`无法解析域名：${hostname}`);
  }
  if (records.length === 0) {
    throw new Error(`域名未返回 IP 记录：${hostname}`);
  }
  for (const rec of records) {
    if (isDisallowedIp(rec.address)) {
      throw new Error('出于安全限制，目标域名解析到私有/内网 IP 地址');
    }
  }
  return parsed;
}

function decodeHtmlEntities(input: string): string {
  return input
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_m, dec) => {
      const code = Number(dec);
      return Number.isFinite(code) && code > 0 && code < 0x110000 ? String.fromCodePoint(code) : '';
    })
    .replace(/&#x([0-9a-f]+);/gi, (_m, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) && code > 0 && code < 0x110000 ? String.fromCodePoint(code) : '';
    });
}

export function htmlToReadableMarkdown(html: string): { title: string; content: string } {
  const titleMatch = /<title[^>]*>([\s\S]*?)<\/title>/i.exec(html);
  const title = titleMatch ? decodeHtmlEntities(titleMatch[1]!.replace(/<[^>]+>/g, '')).trim() : '';

  let body = html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(script|style|noscript|svg|template|iframe)[^>]*>[\s\S]*?<\/\1>/gi, '');

  // Convert structural tags to markdown-friendly breaks/prefixes
  body = body
    .replace(/<h([1-6])[^>]*>([\s\S]*?)<\/h\1>/gi, (_m, lvl, inner) => {
      const hashes = '#'.repeat(Number(lvl) || 2);
      return `\n\n${hashes} ${inner}\n\n`;
    })
    .replace(/<li[^>]*>([\s\S]*?)<\/li>/gi, '\n- $1')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|section|article|tr|blockquote|pre)>/gi, '\n\n')
    .replace(/<\/(td|th)>/gi, ' | ')
    .replace(/<a\b[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi, (_m, href, label) => {
      const cleanLabel = label.replace(/<[^>]+>/g, '').trim();
      if (!cleanLabel) return '';
      if (/^https?:\/\//i.test(href)) return `[${cleanLabel}](${href})`;
      return cleanLabel;
    })
    .replace(/<[^>]+>/g, ' ');

  const cleaned = decodeHtmlEntities(body)
    .split(/\r?\n/)
    .map((line) => line.replace(/[ \t\f\v]+/g, ' ').trim())
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  return { title, content: cleaned };
}

export async function fetchWebPageMarkdown(rawUrl: string): Promise<{
  url: string;
  finalUrl: string;
  title: string;
  contentType: string;
  content: string;
  truncated: boolean;
}> {
  let currentUrl = await assertSafeExternalUrl(rawUrl);

  for (let hop = 0; hop <= MAX_REDIRECTS; hop += 1) {
    const res = await fetch(currentUrl.toString(), {
      method: 'GET',
      redirect: 'manual',
      signal: AbortSignal.timeout(FETCH_TIMEOUT_MS),
      headers: {
        'User-Agent': 'Mozilla/5.0 (compatible; GeminiOfficePlugins/1.0)',
        Accept: 'text/html,text/markdown,text/plain,application/json;q=0.9,*/*;q=0.5',
      },
    });

    if (res.status >= 300 && res.status < 400) {
      const loc = res.headers.get('location');
      if (!loc) throw new Error(`重定向缺少 Location 头 (${res.status})`);
      if (hop === MAX_REDIRECTS) throw new Error('重定向次数超过上限');
      currentUrl = await assertSafeExternalUrl(new URL(loc, currentUrl).toString());
      continue;
    }

    if (!res.ok) {
      throw new Error(`抓取网页失败 (${res.status} ${res.statusText})`);
    }

    const contentType = (res.headers.get('content-type') || 'text/plain').toLowerCase();
    const reader = res.body?.getReader();
    const chunks: Uint8Array[] = [];
    let totalBytes = 0;
    let bodyTruncated = false;

    if (reader) {
      while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        if (value) {
          totalBytes += value.byteLength;
          if (totalBytes > MAX_FETCH_BYTES) {
            bodyTruncated = true;
            await reader.cancel().catch(() => undefined);
            break;
          }
          chunks.push(value);
        }
      }
    }

    const rawText = Buffer.concat(chunks.map((c) => Buffer.from(c))).toString('utf8');
    let title = '';
    let content = rawText;
    if (contentType.includes('text/html') || contentType.includes('application/xhtml')) {
      const parsed = htmlToReadableMarkdown(rawText);
      title = parsed.title;
      content = parsed.content;
    }

    const truncated = bodyTruncated || content.length > MAX_FETCH_CHARS;
    return {
      url: rawUrl,
      finalUrl: currentUrl.toString(),
      title,
      contentType,
      content: content.length > MAX_FETCH_CHARS ? content.slice(0, MAX_FETCH_CHARS) : content,
      truncated,
    };
  }

  throw new Error('抓取网页失败');
}

export async function runDuckDuckGoSearch(
  query: string,
): Promise<{ answer: string; sources: GroundingSource[]; backend: 'duckduckgo' }> {
  const endpoint = `https://html.duckduckgo.com/html/?q=${encodeURIComponent(query)}`;
  const res = await fetch(endpoint, {
    method: 'GET',
    signal: AbortSignal.timeout(FETCH_TIMEOUT_MS),
    headers: {
      'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
      Accept: 'text/html',
    },
  });
  if (res.status === 202) {
    throw new Error('DuckDuckGo 当前返回了反爬校验页面（HTTP 202），请在「设置 → 网络」改用 Gemini、Tavily 或 Exa 检索引擎并配置 API Key。');
  }
  if (!res.ok) {
    throw new Error(`DuckDuckGo 检索失败 (${res.status})`);
  }
  const html = await res.text();
  if (!html.includes('result__a') && /captcha|anomaly|robot/i.test(html)) {
    throw new Error('DuckDuckGo 当前触发了人机校验，请在「设置 → 网络」改用 Gemini、Tavily 或 Exa 检索引擎。');
  }
  const sources: GroundingSource[] = [];
  const snippets: string[] = [];

  const titleRe = /<a[^>]*class=["'][^"']*result__a[^"']*["'][^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  const snippetRe = /<a[^>]*class=["'][^"']*result__snippet[^"']*["'][^>]*>([\s\S]*?)<\/a>|<div[^>]*class=["'][^"']*result__snippet[^"']*["'][^>]*>([\s\S]*?)<\/div>/gi;

  const foundTitles: Array<{ title: string; uri: string }> = [];
  let match: RegExpExecArray | null;
  while ((match = titleRe.exec(html)) && foundTitles.length < 6) {
    let href = decodeHtmlEntities(match[1] || '');
    if (href.startsWith('//')) href = `https:${href}`;
    try {
      const u = new URL(href);
      const uddg = u.searchParams.get('uddg');
      if (uddg) href = uddg;
    } catch {
      // keep raw
    }
    if (!/^https?:\/\//i.test(href)) continue;
    const title = decodeHtmlEntities((match[2] || '').replace(/<[^>]+>/g, '')).trim();
    if (title) foundTitles.push({ title, uri: href });
  }

  const foundSnippets: string[] = [];
  let sm: RegExpExecArray | null;
  while ((sm = snippetRe.exec(html)) && foundSnippets.length < 6) {
    const raw = sm[1] || sm[2] || '';
    foundSnippets.push(decodeHtmlEntities(raw.replace(/<[^>]+>/g, '')).trim());
  }

  for (let i = 0; i < foundTitles.length; i += 1) {
    const item = foundTitles[i]!;
    sources.push({ title: item.title, uri: item.uri });
    const snip = foundSnippets[i] ? ` — ${foundSnippets[i]}` : '';
    snippets.push(`${i + 1}. [${item.title}](${item.uri})${snip}`);
  }

  return {
    answer:
      snippets.length > 0
        ? `以下为「${query}」的网页检索结果：\n\n${snippets.join('\n')}`
        : `未在 DuckDuckGo 检索到「${query}」的公开结果。`,
    sources,
    backend: 'duckduckgo',
  };
}

export async function runTavilySearch(
  apiKey: string,
  query: string,
): Promise<{ answer: string; sources: GroundingSource[]; backend: 'tavily' }> {
  const res = await fetch('https://api.tavily.com/search', {
    method: 'POST',
    signal: AbortSignal.timeout(FETCH_TIMEOUT_MS),
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      api_key: apiKey,
      query,
      search_depth: 'basic',
      include_answer: true,
      max_results: 6,
    }),
  });
  if (!res.ok) {
    const body = await res.text().catch(() => '');
    throw new Error(`Tavily 检索失败 (${res.status}): ${body.slice(0, 240)}`);
  }
  const data = (await res.json()) as {
    answer?: string;
    results?: Array<{ title?: string; url?: string; content?: string }>;
  };
  const results = Array.isArray(data.results) ? data.results : [];
  const sources: GroundingSource[] = results
    .filter((r) => typeof r.url === 'string' && r.url.startsWith('http'))
    .map((r) => ({ title: r.title || r.url!, uri: r.url! }));
  const lines = results
    .slice(0, 6)
    .map((r, i) => `${i + 1}. [${r.title || r.url}](${r.url}) — ${(r.content || '').slice(0, 220)}`);
  const answer = [data.answer?.trim(), lines.join('\n')].filter(Boolean).join('\n\n') || '未检索到结果。';
  return { answer, sources, backend: 'tavily' };
}

export async function runExaSearch(
  apiKey: string,
  query: string,
): Promise<{ answer: string; sources: GroundingSource[]; backend: 'exa' }> {
  const res = await fetch('https://api.exa.ai/search', {
    method: 'POST',
    signal: AbortSignal.timeout(FETCH_TIMEOUT_MS),
    headers: {
      'Content-Type': 'application/json',
      'x-api-key': apiKey,
    },
    body: JSON.stringify({
      query,
      numResults: 6,
      contents: { text: { maxCharacters: 320 } },
    }),
  });
  if (!res.ok) {
    const body = await res.text().catch(() => '');
    throw new Error(`Exa 检索失败 (${res.status}): ${body.slice(0, 240)}`);
  }
  const data = (await res.json()) as {
    results?: Array<{ title?: string; url?: string; text?: string }>;
  };
  const results = Array.isArray(data.results) ? data.results : [];
  const sources: GroundingSource[] = results
    .filter((r) => typeof r.url === 'string' && r.url.startsWith('http'))
    .map((r) => ({ title: r.title || r.url!, uri: r.url! }));
  const lines = results
    .slice(0, 6)
    .map((r, i) => `${i + 1}. [${r.title || r.url}](${r.url}) — ${(r.text || '').replace(/\s+/g, ' ').slice(0, 220)}`);
  return {
    answer: lines.length > 0 ? lines.join('\n') : '未检索到结果。',
    sources,
    backend: 'exa',
  };
}

export async function runPluggableWebSearch(
  config: AppConfig,
  query: string,
  requestedProviderId?: string,
): Promise<{ answer: string; sources: GroundingSource[]; backend: WebSearchBackend }> {
  const preferred: WebSearchBackend = config.webSearchBackend || 'auto';
  const requested = requestedProviderId ? resolveProvider(requestedProviderId) : undefined;
  const geminiProfile =
    (requested?.kind === 'gemini' && requested.apiKey ? requested : undefined) ||
    config.providers.find((p) => p.kind === 'gemini' && p.apiKey);
  const searchKey = config.webSearchApiKey?.trim() || '';

  if (preferred === 'tavily') {
    if (!searchKey) throw new Error('已选择 Tavily 检索，请在设置 → 网络中填写搜索 API Key。');
    return runTavilySearch(searchKey, query);
  }
  if (preferred === 'exa') {
    if (!searchKey) throw new Error('已选择 Exa 检索，请在设置 → 网络中填写搜索 API Key。');
    return runExaSearch(searchKey, query);
  }
  if (preferred === 'duckduckgo') {
    return runDuckDuckGoSearch(query);
  }
  if (preferred === 'gemini') {
    if (!geminiProfile) throw new Error('已选择 Gemini 联网搜索，请先配置有效的 Google Gemini API Key。');
    const res = await runGeminiWebSearch(geminiProfile, query);
    return { ...res, backend: 'gemini' };
  }

  // 'auto': Gemini -> Tavily/Exa (if webSearchApiKey configured) -> keyless DuckDuckGo
  if (geminiProfile) {
    const res = await runGeminiWebSearch(geminiProfile, query);
    return { ...res, backend: 'gemini' };
  }
  if (searchKey) {
    if (searchKey.startsWith('tvly-')) {
      return runTavilySearch(searchKey, query);
    }
    return runExaSearch(searchKey, query);
  }
  return runDuckDuckGoSearch(query);
}
