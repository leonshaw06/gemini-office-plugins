import dns from 'node:dns/promises';
import net from 'node:net';
import { Agent as UndiciAgent } from 'undici';
import type { AppConfig, GroundingSource, WebSearchBackend } from '@gemini-office/shared';
import { runGeminiWebSearch } from '../providers/index.js';
import { resolveProvider } from '../config/store.js';

const MAX_FETCH_BYTES = 2 * 1024 * 1024; // 2 MB
const MAX_FETCH_CHARS = 20_000;
const MAX_REDIRECTS = 3;
const FETCH_TIMEOUT_MS = 12_000;

function isDisallowedIpv4Octets(a: number, b: number, c: number, d: number): boolean {
  if ([a, b, c, d].some((n) => !Number.isInteger(n) || n < 0 || n > 255)) return true;
  if (a === 0 || a === 10 || a === 127) return true;
  if (a === 169 && b === 254) return true; // link-local / cloud metadata
  if (a === 172 && b >= 16 && b <= 31) return true;
  if (a === 192 && b === 168) return true;
  if (a === 192 && b === 0 && (c === 0 || c === 2)) return true;
  if (a === 198 && (b === 18 || b === 19)) return true;
  if (a === 198 && b === 51 && c === 100) return true;
  if (a === 203 && b === 0 && c === 113) return true;
  if (a === 100 && b >= 64 && b <= 127) return true; // CGNAT
  if (a >= 224) return true; // multicast / reserved
  return false;
}

function parseIpv6ToHextets(raw: string): number[] | null {
  const noZone = raw.split('%')[0] || '';
  if (!noZone) return null;

  let normalized = noZone;
  const lastColon = noZone.lastIndexOf(':');
  if (lastColon >= 0 && noZone.slice(lastColon + 1).includes('.')) {
    const v4Part = noZone.slice(lastColon + 1);
    if (!net.isIPv4(v4Part)) return null;
    const octets = v4Part.split('.').map(Number);
    if (octets.length !== 4 || octets.some((o) => Number.isNaN(o) || o < 0 || o > 255)) return null;
    const hi = ((octets[0]! << 8) | octets[1]!).toString(16);
    const lo = ((octets[2]! << 8) | octets[3]!).toString(16);
    normalized = `${noZone.slice(0, lastColon + 1)}${hi}:${lo}`;
  }

  const dblParts = normalized.split('::');
  if (dblParts.length > 2) return null;
  const parseSide = (s: string): number[] | null => {
    if (!s) return [];
    const tokens = s.split(':');
    const nums: number[] = [];
    for (const tok of tokens) {
      if (!/^[0-9a-f]{1,4}$/i.test(tok)) return null;
      nums.push(parseInt(tok, 16));
    }
    return nums;
  };

  if (dblParts.length === 1) {
    const parts = parseSide(dblParts[0]!);
    return parts && parts.length === 8 ? parts : null;
  }

  const left = parseSide(dblParts[0]!);
  const right = parseSide(dblParts[1]!);
  if (!left || !right) return null;
  const missing = 8 - (left.length + right.length);
  if (missing < 1) return null;
  return [...left, ...new Array<number>(missing).fill(0), ...right];
}

export function isDisallowedIp(rawIp: string): boolean {
  const ip = rawIp.trim().toLowerCase().replace(/^\[|\]$/g, '');
  if (!ip) return true;

  const noZone = ip.split('%')[0] || '';
  const ver = net.isIP(noZone);
  if (ver === 4) {
    const parts = noZone.split('.').map((n) => Number(n));
    if (parts.length !== 4) return true;
    return isDisallowedIpv4Octets(parts[0]!, parts[1]!, parts[2]!, parts[3]!);
  }

  if (ver === 6) {
    const h = parseIpv6ToHextets(noZone);
    if (!h) return true;
    // :: (unspecified), ::1 (loopback), and deprecated IPv4-compatible ::/96
    if (h[0] === 0 && h[1] === 0 && h[2] === 0 && h[3] === 0 && h[4] === 0 && h[5] === 0) return true;
    // ::ffff:0:0/96 (IPv4-mapped IPv6, both dotted-quad and WHATWG hex forms)
    if (h[0] === 0 && h[1] === 0 && h[2] === 0 && h[3] === 0 && h[4] === 0 && h[5] === 0xffff) {
      const a = (h[6]! >> 8) & 0xff;
      const b = h[6]! & 0xff;
      const c = (h[7]! >> 8) & 0xff;
      const d = h[7]! & 0xff;
      return isDisallowedIpv4Octets(a, b, c, d);
    }
    // ::ffff:0:0:0/96 (IPv4-translated SIIT)
    if (h[0] === 0 && h[1] === 0 && h[2] === 0 && h[3] === 0 && h[4] === 0xffff && h[5] === 0) return true;
    // 64:ff9b::/96 & 64:ff9b:1::/48 (NAT64)
    if (h[0] === 0x0064 && h[1] === 0xff9b) return true;
    // 2002::/16 (6to4)
    if (h[0] === 0x2002) return true;
    // 2001::/32 (Teredo) & 2001:db8::/32 (documentation)
    if (h[0] === 0x2001 && (h[1] === 0x0000 || h[1] === 0x0db8)) return true;
    // 100::/64 (discard-only)
    if (h[0] === 0x0100 && h[1] === 0 && h[2] === 0 && h[3] === 0) return true;
    // fc00::/7 (unique local)
    if ((h[0]! & 0xfe00) === 0xfc00) return true;
    // fe80::/10 (link-local) & fec0::/10 (deprecated site-local)
    if ((h[0]! & 0xffc0) === 0xfe80 || (h[0]! & 0xffc0) === 0xfec0) return true;
    // ff00::/8 (multicast)
    if ((h[0]! & 0xff00) === 0xff00) return true;
    return false;
  }

  return true;
}

interface ResolvedExternalTarget {
  url: URL;
  pinnedAddress: string;
  pinnedFamily: 4 | 6;
}

async function resolveSafeExternalTarget(rawUrl: string): Promise<ResolvedExternalTarget> {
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

  const cleanHost = hostname.split('%')[0] || '';
  const directIpVer = net.isIP(cleanHost);
  if (directIpVer !== 0) {
    if (isDisallowedIp(hostname)) {
      throw new Error('出于安全限制，禁止访问私有/保留 IP 地址');
    }
    return {
      url: parsed,
      pinnedAddress: cleanHost,
      pinnedFamily: directIpVer === 6 ? 6 : 4,
    };
  }

  let records: Array<{ address: string; family: number }>;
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
  const first = records[0]!;
  return {
    url: parsed,
    pinnedAddress: first.address,
    pinnedFamily: first.family === 6 ? 6 : 4,
  };
}

export async function assertSafeExternalUrl(rawUrl: string): Promise<URL> {
  const target = await resolveSafeExternalTarget(rawUrl);
  return target.url;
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
  let target = await resolveSafeExternalTarget(rawUrl);

  for (let hop = 0; hop <= MAX_REDIRECTS; hop += 1) {
    const pinnedAgent = new UndiciAgent({
      connect: {
        lookup: (_hostname, options, cb) => {
          if (typeof options === 'function') {
            (options as (err: NodeJS.ErrnoException | null, addr: string, fam: number) => void)(
              null,
              target.pinnedAddress,
              target.pinnedFamily,
            );
            return;
          }
          if (options && typeof options === 'object' && options.all) {
            cb(
              null,
              [{ address: target.pinnedAddress, family: target.pinnedFamily }] as unknown as string,
              target.pinnedFamily,
            );
            return;
          }
          cb(null, target.pinnedAddress, target.pinnedFamily);
        },
      },
    });

    let res: Response;
    try {
      res = await fetch(target.url.toString(), {
        method: 'GET',
        redirect: 'manual',
        signal: AbortSignal.timeout(FETCH_TIMEOUT_MS),
        headers: {
          'User-Agent': 'Mozilla/5.0 (compatible; GeminiOfficePlugins/1.0)',
          Accept: 'text/html,text/markdown,text/plain,application/json;q=0.9,*/*;q=0.5',
        },
        dispatcher: pinnedAgent,
      } as unknown as RequestInit);
    } catch (err) {
      await pinnedAgent.close().catch(() => undefined);
      throw err;
    }

    if (res.status >= 300 && res.status < 400) {
      const loc = res.headers.get('location');
      await res.body?.cancel().catch(() => undefined);
      await pinnedAgent.close().catch(() => undefined);
      if (!loc) throw new Error(`重定向缺少 Location 头 (${res.status})`);
      if (hop === MAX_REDIRECTS) throw new Error('重定向次数超过上限');
      target = await resolveSafeExternalTarget(new URL(loc, target.url).toString());
      continue;
    }

    if (!res.ok) {
      await res.body?.cancel().catch(() => undefined);
      await pinnedAgent.close().catch(() => undefined);
      throw new Error(`抓取网页失败 (${res.status} ${res.statusText})`);
    }

    const contentType = (res.headers.get('content-type') || 'text/plain').toLowerCase();
    const reader = res.body?.getReader();
    const chunks: Uint8Array[] = [];
    let totalBytes = 0;
    let bodyTruncated = false;

    try {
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
    } finally {
      await pinnedAgent.close().catch(() => undefined);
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
      finalUrl: target.url.toString(),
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
