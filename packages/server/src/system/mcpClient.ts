import crypto from 'node:crypto';
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import readline from 'node:readline';
import { Agent, fetch as undiciFetch } from 'undici';
import type {
  JsonSchemaObject,
  McpServerConfig,
  McpToolInfo,
  ToolResultImage,
} from '@gemini-office/shared';

interface JsonRpcResponse {
  jsonrpc?: string;
  id?: number | string | null;
  result?: unknown;
  error?: { code?: number; message?: string; data?: unknown };
}

interface McpRawTool {
  name: string;
  description?: string;
  inputSchema?: Record<string, unknown>;
}

interface McpCallContentBlock {
  type?: string;
  text?: string;
  data?: string;
  mimeType?: string;
}

const DEFAULT_LIST_TIMEOUT_MS = 8_000;
const DEFAULT_CALL_TIMEOUT_MS = 30_000;
const HEALTHY_CACHE_TTL_MS = 5 * 60_000;
const ERROR_CACHE_TTL_MS = 30_000;
const loopbackAgent = new Agent();

function resolveServerTimeoutMs(server: McpServerConfig, fallbackMs: number): number {
  const sec = Number(server.timeoutSeconds);
  if (Number.isFinite(sec) && sec > 0) {
    return Math.min(600, Math.max(5, Math.round(sec))) * 1000;
  }
  return fallbackMs;
}

function resolveDiscoveryTimeoutMs(
  server: McpServerConfig,
  maxDiscoveryTimeoutMs = DEFAULT_LIST_TIMEOUT_MS,
): number {
  const cap = Math.max(100, Math.min(DEFAULT_LIST_TIMEOUT_MS, maxDiscoveryTimeoutMs));
  return Math.min(cap, resolveServerTimeoutMs(server, cap));
}

function computeServerFingerprint(server: McpServerConfig): string {
  const sortMap = (map?: Record<string, string>) =>
    map ? Object.entries(map).sort(([a], [b]) => a.localeCompare(b)) : [];
  const payload = JSON.stringify({
    id: server.id,
    name: server.name,
    transport: server.transport,
    command: server.command || '',
    args: server.args || [],
    url: server.url || '',
    env: sortMap(server.env),
    headers: sortMap(server.headers),
    timeoutSeconds: server.timeoutSeconds ?? null,
  });
  return crypto.createHash('sha256').update(payload).digest('hex');
}

function isLoopbackUrl(rawUrl: string): boolean {
  try {
    const host = new URL(rawUrl).hostname.toLowerCase().replace(/^\[|\]$/g, '');
    return host === 'localhost' || host === '127.0.0.1' || host === '::1';
  } catch {
    return false;
  }
}

export function buildMcpQualifiedName(serverId: string, toolName: string): string {
  const safeServer = serverId.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 20);
  const safeTool = toolName.replace(/[^a-zA-Z0-9_-]/g, '_');
  const full = `mcp__${safeServer}__${safeTool}`;
  if (full.length <= 63) return full;
  const hash = crypto.createHash('sha1').update(`${serverId}:${toolName}`).digest('hex').slice(0, 6);
  return `${full.slice(0, 56)}_${hash}`;
}

const LEGACY_AUTO_ID_RE = /^mcp_[a-z0-9]{6,}_[a-z0-9]{2,}$/i;

export function resolveMcpServerToolSlug(server: Pick<McpServerConfig, 'id' | 'name'>, usedSlugs: Set<string>): string {
  let base = server.id;
  if (LEGACY_AUTO_ID_RE.test(server.id)) {
    const nameSlug = (server.name || '')
      .toLowerCase()
      .replace(/[^a-z0-9_-]+/g, '_')
      .replace(/^[_-]+|[_-]+$/g, '')
      .slice(0, 20);
    if (nameSlug) {
      base = nameSlug;
    }
  }
  base = base.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 20) || 'server';
  let slug = base;
  let n = 2;
  while (usedSlugs.has(slug)) {
    const suffix = `_${n++}`;
    slug = `${base.slice(0, Math.max(1, 20 - suffix.length))}${suffix}`;
  }
  usedSlugs.add(slug);
  return slug;
}

function normalizeInputSchema(raw: unknown): JsonSchemaObject {
  if (raw && typeof raw === 'object' && (raw as { type?: unknown }).type === 'object') {
    const obj = raw as Partial<JsonSchemaObject>;
    return {
      type: 'object',
      properties: obj.properties && typeof obj.properties === 'object' ? obj.properties : {},
      ...(Array.isArray(obj.required) ? { required: obj.required } : {}),
    };
  }
  return { type: 'object', properties: {} };
}

const MCP_STDIO_ENV_ALLOWLIST = [
  'PATH',
  'Path',
  'PATHEXT',
  'SYSTEMROOT',
  'SystemRoot',
  'COMSPEC',
  'ComSpec',
  'WINDIR',
  'TEMP',
  'TMP',
  'USERPROFILE',
  'HOMEDRIVE',
  'HOMEPATH',
  'HOME',
  'APPDATA',
  'LOCALAPPDATA',
  'PROGRAMDATA',
  'ProgramFiles',
  'ProgramFiles(x86)',
  'LANG',
  'LC_ALL',
  'LC_CTYPE',
  'NODE_EXTRA_CA_CERTS',
  'SSL_CERT_FILE',
  'SSL_CERT_DIR',
  'HTTP_PROXY',
  'HTTPS_PROXY',
  'NO_PROXY',
];

function buildMinimalMcpEnv(extraEnv?: Record<string, string>): NodeJS.ProcessEnv {
  const env: NodeJS.ProcessEnv = {};
  for (const key of MCP_STDIO_ENV_ALLOWLIST) {
    if (process.env[key] !== undefined) {
      env[key] = process.env[key];
    }
  }
  if (extraEnv) {
    for (const [k, v] of Object.entries(extraEnv)) {
      if (k.trim()) env[k] = String(v);
    }
  }
  return env;
}

class StdioMcpSession {
  private child: ChildProcessWithoutNullStreams | null = null;
  private rl: readline.Interface | null = null;
  private nextId = 1;
  private initialized = false;
  private initPromise: Promise<void> | null = null;
  private pending = new Map<
    number,
    {
      resolve: (val: unknown) => void;
      reject: (err: Error) => void;
      timer: NodeJS.Timeout;
    }
  >();

  constructor(private readonly config: McpServerConfig) {}

  private ensureSpawned(): ChildProcessWithoutNullStreams {
    if (this.child && !this.child.killed && this.child.exitCode === null) {
      return this.child;
    }
    if (!this.config.command) {
      throw new Error(`MCP 服务「${this.config.name}」缺少 command`);
    }
    this.dispose('MCP 进程重启');

    const child = spawn(this.config.command, this.config.args || [], {
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
      env: buildMinimalMcpEnv(this.config.env),
    });
    this.child = child;
    this.initialized = false;

    const rl = readline.createInterface({ input: child.stdout, crlfDelay: Infinity });
    this.rl = rl;
    rl.on('line', (line) => {
      const trimmed = line.trim();
      if (!trimmed) return;
      let msg: JsonRpcResponse;
      try {
        msg = JSON.parse(trimmed) as JsonRpcResponse;
      } catch {
        return;
      }
      if (typeof msg.id !== 'number') return;
      const entry = this.pending.get(msg.id);
      if (!entry) return;
      this.pending.delete(msg.id);
      clearTimeout(entry.timer);
      if (msg.error) {
        entry.reject(new Error(msg.error.message || `MCP 错误 (${msg.error.code ?? -1})`));
      } else {
        entry.resolve(msg.result);
      }
    });

    child.stderr.on('data', () => {
      // Drain stderr so stdio pipe never deadlocks
    });
    child.on('exit', () => {
      if (this.child === child) this.dispose('MCP 进程已退出');
    });
    child.on('error', (err) => {
      if (this.child === child) this.dispose(err.message || 'MCP 进程启动失败');
    });

    return child;
  }

  private sendRaw(payload: unknown): void {
    const child = this.ensureSpawned();
    child.stdin.write(`${JSON.stringify(payload)}\n`, 'utf8');
  }

  async request(method: string, params: unknown, timeoutMs: number): Promise<unknown> {
    const deadline = Date.now() + timeoutMs;
    if (method !== 'initialize' && !this.initialized) {
      await this.initialize(timeoutMs);
    }
    const remainingMs = deadline - Date.now();
    if (remainingMs <= 0) {
      throw new Error(`MCP 请求 ${method} 超时 (${timeoutMs}ms)`);
    }
    const child = this.ensureSpawned();
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`MCP 请求 ${method} 超时 (${timeoutMs}ms)`));
      }, remainingMs);
      this.pending.set(id, { resolve, reject, timer });
      try {
        child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', id, method, params })}\n`, 'utf8');
      } catch (err) {
        this.pending.delete(id);
        clearTimeout(timer);
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    });
  }

  private async initialize(timeoutMs = resolveDiscoveryTimeoutMs(this.config)): Promise<void> {
    if (this.initialized) return;
    if (this.initPromise) {
      return this.initPromise;
    }
    const p = (async () => {
      await this.request(
        'initialize',
        {
          protocolVersion: '2024-11-05',
          capabilities: {},
          clientInfo: { name: 'gemini-office-hub', version: '0.1.0' },
        },
        timeoutMs,
      );
      this.initialized = true;
      try {
        this.sendRaw({ jsonrpc: '2.0', method: 'notifications/initialized' });
      } catch {
        // ignore notification write failures
      }
    })();
    this.initPromise = p;
    try {
      await p;
    } finally {
      if (this.initPromise === p) {
        this.initPromise = null;
      }
    }
  }

  dispose(reason = 'MCP 会话已关闭'): void {
    this.initPromise = null;
    for (const entry of this.pending.values()) {
      clearTimeout(entry.timer);
      entry.reject(new Error(reason));
    }
    this.pending.clear();
    if (this.rl) {
      try {
        this.rl.close();
      } catch {
        // ignore
      }
      this.rl = null;
    }
    if (this.child) {
      const proc = this.child;
      this.child = null;
      try {
        proc.kill();
      } catch {
        // ignore
      }
    }
    this.initialized = false;
  }
}

class HttpMcpSession {
  private nextId = 1;
  private sessionId: string | null = null;
  private initialized = false;
  private initPromise: Promise<void> | null = null;

  constructor(private readonly config: McpServerConfig) {}

  private async postJsonRpc(
    payload: unknown,
    timeoutMs: number,
  ): Promise<JsonRpcResponse | null> {
    if (!this.config.url) {
      throw new Error(`MCP HTTP 服务「${this.config.name}」缺少 url`);
    }
    const headers: Record<string, string> = {
      'Content-Type': 'application/json',
      Accept: 'application/json, text/event-stream',
      ...(this.config.headers || {}),
    };
    if (this.sessionId) {
      headers['Mcp-Session-Id'] = this.sessionId;
    }
    const reqInit = {
      method: 'POST',
      headers,
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(timeoutMs),
    };
    const res = isLoopbackUrl(this.config.url)
      ? await undiciFetch(this.config.url, { ...reqInit, dispatcher: loopbackAgent })
      : await fetch(this.config.url, reqInit);
    const sid = res.headers.get('mcp-session-id');
    if (sid) this.sessionId = sid;

    if (!res.ok) {
      const errText = await res.text().catch(() => '');
      throw new Error(`MCP HTTP 失败 (${res.status}): ${errText.slice(0, 240)}`);
    }
    if (res.status === 202 || res.status === 204) return null;

    const ct = (res.headers.get('content-type') || '').toLowerCase();
    const raw = await res.text();
    if (!raw.trim()) return null;

    if (ct.includes('text/event-stream')) {
      for (const line of raw.split(/\r?\n/)) {
        if (!line.startsWith('data:')) continue;
        const data = line.slice(5).trim();
        if (!data || data === '[DONE]') continue;
        try {
          const parsed = JSON.parse(data) as JsonRpcResponse;
          if (parsed && (parsed.result !== undefined || parsed.error !== undefined)) {
            return parsed;
          }
        } catch {
          // continue scanning SSE frames
        }
      }
      return null;
    }

    return JSON.parse(raw) as JsonRpcResponse;
  }

  async request(method: string, params: unknown, timeoutMs: number): Promise<unknown> {
    const deadline = Date.now() + timeoutMs;
    if (method !== 'initialize' && !this.initialized) {
      await this.initialize(timeoutMs);
    }
    const remainingMs = deadline - Date.now();
    if (remainingMs <= 0) {
      throw new Error(`MCP HTTP 请求 ${method} 超时 (${timeoutMs}ms)`);
    }
    const msg = await this.postJsonRpc(
      { jsonrpc: '2.0', id: this.nextId++, method, params },
      remainingMs,
    );
    if (!msg) {
      throw new Error(`MCP HTTP 未返回 ${method} 响应`);
    }
    if (msg.error) {
      throw new Error(msg.error.message || `MCP HTTP 错误 (${msg.error.code ?? -1})`);
    }
    return msg.result;
  }

  private async initialize(timeoutMs = resolveDiscoveryTimeoutMs(this.config)): Promise<void> {
    if (this.initialized) return;
    if (this.initPromise) {
      return this.initPromise;
    }
    const p = (async () => {
      const deadline = Date.now() + timeoutMs;
      await this.request(
        'initialize',
        {
          protocolVersion: '2024-11-05',
          capabilities: {},
          clientInfo: { name: 'gemini-office-hub', version: '0.1.0' },
        },
        timeoutMs,
      );
      this.initialized = true;
      const notifyBudgetMs = Math.min(1_500, deadline - Date.now());
      if (notifyBudgetMs > 100) {
        try {
          await this.postJsonRpc({ jsonrpc: '2.0', method: 'notifications/initialized' }, notifyBudgetMs);
        } catch {
          // Optional notification on stateless servers
        }
      }
    })();
    this.initPromise = p;
    try {
      await p;
    } finally {
      if (this.initPromise === p) {
        this.initPromise = null;
      }
    }
  }

  dispose(): void {
    this.initPromise = null;
    this.sessionId = null;
    this.initialized = false;
  }
}

interface CachedServerDiscovery {
  fingerprint: string;
  expiresAt: number;
  tools: McpRawTool[];
  error?: string;
}

export interface ListAllToolsOptions {
  forceRefresh?: boolean;
  discoveryTimeoutMs?: number;
}

class McpClientManager {
  private sessions = new Map<string, StdioMcpSession | HttpMcpSession>();
  private toolIndex = new Map<string, { server: McpServerConfig; toolName: string }>();
  private serverCache = new Map<string, CachedServerDiscovery>();
  private serverInFlight = new Map<
    string,
    { fingerprint: string; promise: Promise<{ tools: McpRawTool[]; error?: string }> }
  >();
  private generation = 0;

  private getOrCreateSession(server: McpServerConfig): StdioMcpSession | HttpMcpSession {
    const existing = this.sessions.get(server.id);
    if (existing) return existing;
    const created =
      server.transport === 'http' ? new HttpMcpSession(server) : new StdioMcpSession(server);
    this.sessions.set(server.id, created);
    return created;
  }

  private disposeSession(serverId: string, expectedSession?: StdioMcpSession | HttpMcpSession): void {
    const current = this.sessions.get(serverId);
    if (!current || (expectedSession && current !== expectedSession)) return;
    this.sessions.delete(serverId);
    current.dispose('MCP 发现失败，重置会话');
  }

  resetAll(): void {
    this.generation += 1;
    for (const session of this.sessions.values()) {
      session.dispose();
    }
    this.sessions.clear();
    this.toolIndex.clear();
    this.serverCache.clear();
    this.serverInFlight.clear();
  }

  private async discoverServerTools(
    server: McpServerConfig,
    fingerprint: string,
    options: ListAllToolsOptions,
    startGeneration: number,
  ): Promise<{ tools: McpRawTool[]; error?: string }> {
    const now = Date.now();
    if (!options.forceRefresh) {
      const cached = this.serverCache.get(server.id);
      if (cached && cached.fingerprint === fingerprint && cached.expiresAt > now) {
        return { tools: cached.tools, error: cached.error };
      }
    }

    const inFlight = this.serverInFlight.get(server.id);
    if (inFlight && inFlight.fingerprint === fingerprint) {
      return inFlight.promise;
    }

    let promise: Promise<{ tools: McpRawTool[]; error?: string }> | null = null;
    promise = (async (): Promise<{ tools: McpRawTool[]; error?: string }> => {
      const listTimeoutMs = resolveDiscoveryTimeoutMs(server, options.discoveryTimeoutMs);
      let session: StdioMcpSession | HttpMcpSession | undefined;
      try {
        session = this.getOrCreateSession(server);
        const rawRes = (await session.request('tools/list', {}, listTimeoutMs)) as {
          tools?: McpRawTool[];
        };
        const rawTools = Array.isArray(rawRes?.tools)
          ? rawRes.tools.filter((rt): rt is McpRawTool => Boolean(rt && typeof rt.name === 'string' && rt.name.trim()))
          : [];
        if (this.generation === startGeneration) {
          this.serverCache.set(server.id, {
            fingerprint,
            expiresAt: Date.now() + HEALTHY_CACHE_TTL_MS,
            tools: rawTools,
          });
        }
        return { tools: rawTools };
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        if (this.generation === startGeneration) {
          this.disposeSession(server.id, session);
          this.serverCache.set(server.id, {
            fingerprint,
            expiresAt: Date.now() + ERROR_CACHE_TTL_MS,
            tools: [],
            error: message,
          });
        }
        return { tools: [], error: message };
      } finally {
        if (
          promise &&
          this.generation === startGeneration &&
          this.serverInFlight.get(server.id)?.promise === promise
        ) {
          this.serverInFlight.delete(server.id);
        }
      }
    })();

    if (this.generation === startGeneration) {
      this.serverInFlight.set(server.id, { fingerprint, promise });
    }
    return promise;
  }

  async listAllTools(
    servers: McpServerConfig[],
    options: ListAllToolsOptions = {},
  ): Promise<{
    tools: McpToolInfo[];
    errors: Array<{ serverId: string; serverName: string; error: string }>;
  }> {
    const startGeneration = this.generation;
    const enabled = servers.filter((s) => s.enabled);
    const enabledIds = new Set(enabled.map((s) => s.id));
    for (const cachedId of Array.from(this.serverCache.keys())) {
      if (!enabledIds.has(cachedId)) {
        this.serverCache.delete(cachedId);
      }
    }

    const usedSlugs = new Set<string>();
    const entries = enabled.map((server) => {
      const fingerprint = computeServerFingerprint(server);
      const cached = this.serverCache.get(server.id);
      if (cached && cached.fingerprint !== fingerprint) {
        this.serverCache.delete(server.id);
        this.disposeSession(server.id);
      }
      return {
        server,
        fingerprint,
        serverSlug: resolveMcpServerToolSlug(server, usedSlugs),
      };
    });

    const settled = await Promise.all(
      entries.map(async (entry) => ({
        entry,
        result: await this.discoverServerTools(
          entry.server,
          entry.fingerprint,
          options,
          startGeneration,
        ),
      })),
    );

    const tools: McpToolInfo[] = [];
    const errors: Array<{ serverId: string; serverName: string; error: string }> = [];
    const nextIndex = new Map<string, { server: McpServerConfig; toolName: string }>();
    const usedQualifiedNames = new Set<string>();

    for (const { entry, result } of settled) {
      if (result.error) {
        errors.push({
          serverId: entry.server.id,
          serverName: entry.server.name,
          error: result.error,
        });
      }
      for (const rt of result.tools) {
        const baseQualified = buildMcpQualifiedName(entry.serverSlug, rt.name);
        let qualifiedName = baseQualified;
        let suffixIdx = 2;
        while (usedQualifiedNames.has(qualifiedName)) {
          const suffix = `_${suffixIdx++}`;
          qualifiedName = `${baseQualified.slice(0, Math.max(1, 63 - suffix.length))}${suffix}`;
        }
        usedQualifiedNames.add(qualifiedName);
        nextIndex.set(qualifiedName, { server: entry.server, toolName: rt.name });
        tools.push({
          serverId: entry.server.id,
          serverName: entry.server.name,
          name: rt.name,
          qualifiedName,
          description: `[MCP: ${entry.server.name}] ${rt.description || rt.name}`,
          inputSchema: normalizeInputSchema(rt.inputSchema),
        });
      }
    }

    if (this.generation === startGeneration) {
      this.toolIndex = nextIndex;
    }
    return { tools, errors };
  }

  async callTool(
    servers: McpServerConfig[],
    req: { qualifiedName?: string; serverId?: string; toolName?: string; args?: Record<string, unknown> },
  ): Promise<{
    ok: boolean;
    summary?: string;
    output?: unknown;
    images?: ToolResultImage[];
    error?: string;
  }> {
    let target: { server: McpServerConfig; toolName: string } | undefined;
    if (req.serverId && req.toolName) {
      const server = servers.find((s) => s.id === req.serverId && s.enabled);
      if (server) target = { server, toolName: req.toolName };
    } else if (req.qualifiedName) {
      target = this.toolIndex.get(req.qualifiedName);
      if (!target) {
        // Refresh index once in case Hub restarted before tool execution
        await this.listAllTools(servers);
        target = this.toolIndex.get(req.qualifiedName);
      }
    }

    if (!target) {
      return { ok: false, error: `未找到可用的 MCP 工具：${req.qualifiedName || req.toolName || ''}` };
    }

    let session: StdioMcpSession | HttpMcpSession | undefined;
    try {
      session = this.getOrCreateSession(target.server);
      const callTimeoutMs = resolveServerTimeoutMs(target.server, DEFAULT_CALL_TIMEOUT_MS);
      const rawRes = (await session.request(
        'tools/call',
        { name: target.toolName, arguments: req.args || {} },
        callTimeoutMs,
      )) as { content?: McpCallContentBlock[]; isError?: boolean; structuredContent?: unknown };

      const blocks = Array.isArray(rawRes?.content) ? rawRes.content : [];
      const textParts: string[] = [];
      const images: ToolResultImage[] = [];

      for (const blk of blocks) {
        if (!blk || typeof blk !== 'object') continue;
        if (blk.type === 'text' && typeof blk.text === 'string') {
          textParts.push(blk.text);
        } else if (
          blk.type === 'image' &&
          typeof blk.data === 'string' &&
          blk.data.trim() &&
          typeof blk.mimeType === 'string' &&
          blk.mimeType.startsWith('image/')
        ) {
          images.push({
            mimeType: blk.mimeType,
            dataBase64: blk.data.trim(),
            label: `${target.server.name} · ${target.toolName}`,
          });
        }
      }

      const combinedText = textParts.join('\n').trim();
      if (rawRes?.isError) {
        return {
          ok: false,
          error: combinedText || `MCP 工具 ${target.toolName} 执行报错`,
          output: rawRes?.structuredContent,
        };
      }

      return {
        ok: true,
        summary: `MCP ${target.server.name} / ${target.toolName} 完成${images.length > 0 ? `（含 ${images.length} 张图片）` : ''}`,
        output: rawRes?.structuredContent ?? (combinedText || 'ok'),
        images: images.length > 0 ? images : undefined,
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      // Dispose dead/expired/timed-out sessions so the next tool call transparently re-initializes
      if (
        session &&
        /超时|timeout|aborted|MCP HTTP 失败 \(404\)|MCP HTTP 失败 \(410\)|MCP HTTP 失败 \(5\d\d\)|fetch failed|ECONN|EPIPE|进程已退出|会话已关闭/i.test(
          msg,
        )
      ) {
        this.disposeSession(target.server.id, session);
      }
      return {
        ok: false,
        error: msg,
      };
    }
  }
}

export const mcpManager = new McpClientManager();
process.once('exit', () => {
  mcpManager.resetAll();
});
