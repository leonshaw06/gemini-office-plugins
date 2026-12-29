import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Agent, ProxyAgent, setGlobalDispatcher } from 'undici';
import {
  resolveBrandRules,
  type AppConfig,
  type AppConfigPublic,
  type BrandRuleCategory,
  type BrandRuleItem,
  type ProviderProfile,
  type ProviderProfilePublic,
} from '@gemini-office/shared';

function getConfigDir(): string {
  const customDataDir = process.env.GEMINI_OFFICE_DATA_DIR?.trim();
  if (customDataDir) return path.resolve(customDataDir);
  return path.join(os.homedir(), '.gemini-office');
}

function getConfigFile(): string {
  const customFile = process.env.GEMINI_OFFICE_CONFIG_PATH?.trim();
  if (customFile) return path.resolve(customFile);
  return path.join(getConfigDir(), 'config.json');
}

function defaultProviders(): ProviderProfile[] {
  return [
    {
      id: 'gemini-official',
      name: 'Google Gemini API（官方 / 中转）',
      kind: 'gemini',
      apiKey: process.env.GEMINI_API_KEY || process.env.GOOGLE_API_KEY || '',
      baseUrl: process.env.GEMINI_BASE_URL || 'https://generativelanguage.googleapis.com',
      defaultModel: 'gemini-3.5-flash-lite',
    },
    {
      id: 'openai-compat',
      name: 'OpenAI 兼容接口（OpenRouter / DeepSeek / OneAPI / Ollama）',
      kind: 'openai-compatible',
      apiKey: process.env.OPENAI_API_KEY || '',
      baseUrl: process.env.OPENAI_BASE_URL || 'https://api.openai.com/v1',
      defaultModel: 'gpt-4.1',
    },
    {
      id: 'anthropic-compat',
      name: 'Anthropic 兼容接口（Claude 官方 / 中转）',
      kind: 'anthropic-compatible',
      apiKey: process.env.ANTHROPIC_API_KEY || '',
      baseUrl: process.env.ANTHROPIC_BASE_URL || 'https://api.anthropic.com',
      defaultModel: 'claude-sonnet-4-20250514',
    },
  ];
}

function createDefaultConfig(): AppConfig {
  const providers = defaultProviders();
  const proxyUrl = process.env.HTTPS_PROXY || process.env.HTTP_PROXY || '';
  return {
    activeProviderId: 'gemini-official',
    activeModel: providers[0]?.defaultModel || 'gemini-3.5-flash-lite',
    providers,
    proxyUrl: proxyUrl || undefined,
    thinkingLevel: 'medium',
    enableWebSearch: false,
    customSystemPrompt: '',
  };
}

let cachedConfig: AppConfig | null = null;
let cachedConfigPath: string | null = null;

export function applyProxyDispatcher(proxyUrl?: string): void {
  const trimmed = proxyUrl?.trim();
  if (trimmed) {
    try {
      setGlobalDispatcher(new ProxyAgent(trimmed));
      return;
    } catch (err) {
      console.warn('[config] Invalid proxyUrl, falling back to direct connection:', err);
    }
  }
  setGlobalDispatcher(new Agent());
}

export function loadConfig(): AppConfig {
  const configFile = getConfigFile();
  if (cachedConfig && cachedConfigPath === configFile) return cachedConfig;

  let config = createDefaultConfig();
  if (fs.existsSync(configFile)) {
    try {
      const raw = fs.readFileSync(configFile, 'utf8');
      const parsed = JSON.parse(raw) as Partial<AppConfig>;
      if (parsed && Array.isArray(parsed.providers) && parsed.providers.length > 0) {
        config = {
          ...config,
          ...parsed,
          providers: parsed.providers,
        };
      }
    } catch (err) {
      console.warn('[config] Failed to parse existing config.json, using defaults:', err);
    }
  }

  cachedConfig = config;
  cachedConfigPath = configFile;
  applyProxyDispatcher(config.proxyUrl);
  return config;
}

export function resolveConversationsDir(customDir?: string): string {
  const trimmed = customDir?.trim();
  if (!trimmed) {
    return path.join(getConfigDir(), 'conversations');
  }
  const expanded =
    trimmed === '~'
      ? os.homedir()
      : trimmed.startsWith('~/') || trimmed.startsWith('~\\')
        ? path.join(os.homedir(), trimmed.slice(2))
        : trimmed;
  return path.resolve(expanded);
}

export function getConversationsDir(): string {
  return resolveConversationsDir(loadConfig().chatHistoryDir);
}

export interface SaveConfigPatch {
  activeProviderId?: string;
  activeModel?: string;
  proxyUrl?: string;
  thinkingLevel?: AppConfig['thinkingLevel'];
  enableWebSearch?: boolean;
  webSearchBackend?: AppConfig['webSearchBackend'];
  webSearchApiKey?: string;
  customSystemPrompt?: string;
  brandMemory?: string;
  brandRulesEnabled?: boolean;
  brandRules?: BrandRuleItem[];
  customSkills?: AppConfig['customSkills'];
  enablePythonSandbox?: boolean;
  pythonPath?: string;
  mcpServers?: AppConfig['mcpServers'];
  chatHistoryDir?: string;
  providers?: Array<
    Omit<ProviderProfile, 'apiKey'> & {
      apiKey?: string;
    }
  >;
}

function sanitizeBrandRules(raw: AppConfig['brandRules']): BrandRuleItem[] {
  if (!Array.isArray(raw)) return [];
  const allowedCategories = new Set<BrandRuleCategory>(['common', 'word', 'excel', 'powerpoint', 'pdf']);
  const out: BrandRuleItem[] = [];
  const seen = new Set<string>();
  for (const item of raw.slice(0, 100)) {
    if (!item || typeof item !== 'object') continue;
    const text = String(item.text || '').trim().slice(0, 2000);
    if (!text) continue;
    let id = String(item.id || '')
      .trim()
      .replace(/[^a-zA-Z0-9_-]/g, '')
      .slice(0, 64);
    if (!id || seen.has(id)) {
      id = `rule_${out.length + 1}_${Math.random().toString(36).slice(2, 6)}`;
    }
    seen.add(id);
    const category: BrandRuleCategory = allowedCategories.has(item.category)
      ? item.category
      : 'common';
    out.push({
      id,
      category,
      text,
      enabled: item.enabled !== false,
    });
  }
  return out;
}

function sanitizeCustomSkills(raw: AppConfig['customSkills']): NonNullable<AppConfig['customSkills']> {
  if (!Array.isArray(raw)) return [];
  const allowedHosts = new Set(['word', 'excel', 'powerpoint', 'pdf', 'common']);
  const allowedModes = new Set(['ask', 'review', 'auto']);
  const out: NonNullable<AppConfig['customSkills']> = [];
  const seen = new Set<string>();
  for (const item of raw.slice(0, 50)) {
    if (!item || typeof item !== 'object') continue;
    const name = String(item.name || '').trim().slice(0, 60);
    const prompt = String(item.prompt || '').trim().slice(0, 8000);
    if (!name || !prompt) continue;
    let id = String(item.id || '')
      .trim()
      .replace(/[^a-zA-Z0-9_-]/g, '')
      .slice(0, 64);
    if (!id || seen.has(id)) {
      id = `custom_${out.length + 1}_${Math.random().toString(36).slice(2, 6)}`;
    }
    seen.add(id);
    const host = allowedHosts.has(item.host) ? item.host : 'common';
    const description = String(item.description || '').trim().slice(0, 140);
    const recommendedMode =
      item.recommendedMode && allowedModes.has(item.recommendedMode)
        ? item.recommendedMode
        : undefined;
    out.push({ id, host, name, description, prompt, recommendedMode });
  }
  return out;
}

const SECRET_MASK = '••••••••';

function maskSecretMap(raw?: Record<string, string>): Record<string, string> | undefined {
  if (!raw) return undefined;
  const entries = Object.entries(raw);
  if (entries.length === 0) return undefined;
  return Object.fromEntries(entries.map(([k]) => [k, SECRET_MASK]));
}

function mergeSecretMap(
  incoming?: Record<string, string>,
  previous?: Record<string, string>,
): Record<string, string> | undefined {
  // Only fall back to previous secrets when incoming is omitted (undefined);
  // an explicit empty object `{}` intentionally clears all entries.
  if (incoming === undefined) return previous;
  const out: Record<string, string> = {};
  for (const [k, v] of Object.entries(incoming)) {
    const key = k.trim();
    if (!key) continue;
    const val = String(v);
    out[key] = val === SECRET_MASK ? previous?.[key] ?? '' : val;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

function sanitizeMcpServers(
  raw: AppConfig['mcpServers'],
  previous?: AppConfig['mcpServers'],
): NonNullable<AppConfig['mcpServers']> {
  if (!Array.isArray(raw)) return [];
  const prevById = new Map((previous || []).map((s) => [s.id, s]));
  const out: NonNullable<AppConfig['mcpServers']> = [];
  const seen = new Set<string>();
  for (const item of raw.slice(0, 20)) {
    if (!item || typeof item !== 'object') continue;
    const transport = item.transport === 'http' ? 'http' : 'stdio';
    const name = String(item.name || '').trim().slice(0, 60);
    const command = typeof item.command === 'string' ? item.command.trim().slice(0, 260) : undefined;
    const url = typeof item.url === 'string' ? item.url.trim().slice(0, 500) : undefined;
    if (transport === 'stdio' && !command) continue;
    if (transport === 'http' && !url) continue;
    let id = String(item.id || '')
      .trim()
      .replace(/[^a-zA-Z0-9_-]/g, '')
      .slice(0, 32);
    if (!id || seen.has(id)) {
      const slug = name
        .toLowerCase()
        .replace(/[^a-z0-9_-]+/g, '_')
        .replace(/^[_-]+|[_-]+$/g, '')
        .slice(0, 20);
      const base = slug || `mcp_${out.length + 1}`;
      id = base;
      let n = 2;
      while (seen.has(id)) {
        const suffix = `_${n++}`;
        id = `${base.slice(0, Math.max(1, 20 - suffix.length))}${suffix}`;
      }
    }
    seen.add(id);
    const prevServer = prevById.get(id);
    const args = Array.isArray(item.args)
      ? item.args.map((a) => String(a)).slice(0, 40)
      : undefined;
    const rawEnv =
      item.env && typeof item.env === 'object'
        ? Object.fromEntries(
            Object.entries(item.env)
              .filter(([k]) => Boolean(k.trim()))
              .slice(0, 30)
              .map(([k, v]) => [k.trim(), String(v)]),
          )
        : undefined;
    const rawHeaders =
      item.headers && typeof item.headers === 'object'
        ? Object.fromEntries(
            Object.entries(item.headers)
              .filter(([k]) => Boolean(k.trim()))
              .slice(0, 20)
              .map(([k, v]) => [k.trim(), String(v)]),
          )
        : undefined;
    const env = mergeSecretMap(rawEnv, prevServer?.env);
    const headers = mergeSecretMap(rawHeaders, prevServer?.headers);
    const rawTimeout = Number(item.timeoutSeconds);
    const timeoutSeconds =
      Number.isFinite(rawTimeout) && rawTimeout > 0
        ? Math.min(600, Math.max(5, Math.round(rawTimeout)))
        : undefined;
    out.push({
      id,
      name: name || id,
      transport,
      enabled: item.enabled !== false,
      command: transport === 'stdio' ? command : undefined,
      args: transport === 'stdio' ? args : undefined,
      url: transport === 'http' ? url : undefined,
      env: transport === 'stdio' ? env : undefined,
      headers: transport === 'http' ? headers : undefined,
      timeoutSeconds,
    });
  }
  return out;
}

function maskProxyUrl(raw?: string): string | undefined {
  const trimmed = raw?.trim();
  if (!trimmed) return undefined;
  try {
    const parsed = new URL(trimmed);
    if (parsed.username || parsed.password) {
      const hostPort = parsed.port ? `${parsed.hostname}:${parsed.port}` : parsed.hostname;
      return `${parsed.protocol}//${SECRET_MASK}@${hostPort}${parsed.pathname === '/' ? '' : parsed.pathname}`;
    }
    return trimmed;
  } catch {
    if (trimmed.includes('@')) {
      const atIdx = trimmed.lastIndexOf('@');
      return `${SECRET_MASK}@${trimmed.slice(atIdx + 1)}`;
    }
    return trimmed;
  }
}

export function saveConfig(patch: SaveConfigPatch): AppConfig {
  const current = loadConfig();

  let nextProviders = current.providers;
  if (Array.isArray(patch.providers) && patch.providers.length > 0) {
    const existingById = new Map(current.providers.map((p) => [p.id, p]));
    nextProviders = patch.providers.map((incoming) => {
      const prev = existingById.get(incoming.id);
      const apiKey =
        typeof incoming.apiKey === 'string' && incoming.apiKey.length > 0
          ? incoming.apiKey.trim()
          : incoming.apiKey === ''
            ? ''
            : prev?.apiKey || '';
      return {
        id: incoming.id,
        name: incoming.name,
        kind: incoming.kind,
        apiKey,
        baseUrl: incoming.baseUrl?.trim() || undefined,
        defaultModel: incoming.defaultModel?.trim() || prev?.defaultModel || '',
        customHeaders: mergeSecretMap(incoming.customHeaders, prev?.customHeaders),
      };
    });
  }

  let nextChatHistoryDir = current.chatHistoryDir;
  if (patch.chatHistoryDir !== undefined) {
    const trimmedDir = patch.chatHistoryDir.trim();
    if (!trimmedDir) {
      nextChatHistoryDir = undefined;
    } else {
      const resolved = resolveConversationsDir(trimmedDir);
      try {
        fs.mkdirSync(resolved, { recursive: true });
        if (!fs.statSync(resolved).isDirectory()) {
          throw new Error('路径不是文件夹');
        }
        fs.accessSync(resolved, fs.constants.R_OK | fs.constants.W_OK);
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        throw new Error(`会话存储目录无效或不可写（${resolved}）：${msg}`);
      }
      nextChatHistoryDir = trimmedDir;
    }
  }

  const currentMaskedProxy = maskProxyUrl(current.proxyUrl);
  const resolvedProxyUrl =
    patch.proxyUrl !== undefined
      ? patch.proxyUrl.trim() === ''
        ? undefined
        : patch.proxyUrl.trim() === currentMaskedProxy
          ? current.proxyUrl
          : patch.proxyUrl.trim()
      : current.proxyUrl;

  const next: AppConfig = {
    activeProviderId: patch.activeProviderId ?? current.activeProviderId,
    activeModel: patch.activeModel ?? current.activeModel,
    providers: nextProviders,
    proxyUrl: resolvedProxyUrl,
    thinkingLevel: patch.thinkingLevel ?? current.thinkingLevel,
    enableWebSearch: patch.enableWebSearch ?? current.enableWebSearch,
    webSearchBackend: patch.webSearchBackend ?? current.webSearchBackend ?? 'auto',
    webSearchApiKey:
      typeof patch.webSearchApiKey === 'string' && patch.webSearchApiKey.length > 0
        ? patch.webSearchApiKey.trim()
        : patch.webSearchApiKey === ''
          ? undefined
          : current.webSearchApiKey,
    customSystemPrompt:
      patch.customSystemPrompt !== undefined ? patch.customSystemPrompt : current.customSystemPrompt,
    brandMemory:
      patch.brandMemory !== undefined
        ? patch.brandMemory.slice(0, 12000)
        : patch.brandRules !== undefined
          ? undefined
          : current.brandMemory,
    brandRulesEnabled:
      patch.brandRulesEnabled !== undefined
        ? Boolean(patch.brandRulesEnabled)
        : current.brandRulesEnabled ?? true,
    brandRules:
      patch.brandRules !== undefined ? sanitizeBrandRules(patch.brandRules) : current.brandRules,
    customSkills:
      patch.customSkills !== undefined
        ? sanitizeCustomSkills(patch.customSkills)
        : current.customSkills,
    enablePythonSandbox:
      patch.enablePythonSandbox !== undefined
        ? Boolean(patch.enablePythonSandbox)
        : Boolean(current.enablePythonSandbox),
    pythonPath:
      patch.pythonPath !== undefined ? patch.pythonPath.trim() || undefined : current.pythonPath,
    mcpServers:
      patch.mcpServers !== undefined
        ? sanitizeMcpServers(patch.mcpServers, current.mcpServers)
        : current.mcpServers,
    chatHistoryDir: nextChatHistoryDir,
  };

  if (!next.providers.some((p) => p.id === next.activeProviderId)) {
    next.activeProviderId = next.providers[0]?.id || 'gemini-official';
  }

  const configFile = getConfigFile();
  fs.mkdirSync(path.dirname(configFile), { recursive: true });
  const tmpFile = `${configFile}.${crypto.randomUUID().slice(0, 6)}.tmp`;
  fs.writeFileSync(tmpFile, JSON.stringify(next, null, 2), 'utf8');
  fs.renameSync(tmpFile, configFile);

  cachedConfig = next;
  cachedConfigPath = configFile;
  applyProxyDispatcher(next.proxyUrl);
  return next;
}

function maskKey(apiKey: string): string {
  if (!apiKey) return '';
  if (apiKey.length <= 8) return '••••••••';
  return `${apiKey.slice(0, 4)}••••${apiKey.slice(-4)}`;
}

export function toPublicConfig(config: AppConfig): AppConfigPublic {
  const providers: ProviderProfilePublic[] = config.providers.map((p) => ({
    id: p.id,
    name: p.name,
    kind: p.kind,
    baseUrl: p.baseUrl,
    defaultModel: p.defaultModel,
    customHeaders: maskSecretMap(p.customHeaders),
    hasApiKey: p.apiKey.length > 0,
    apiKeyMasked: maskKey(p.apiKey),
  }));

  return {
    activeProviderId: config.activeProviderId,
    activeModel: config.activeModel,
    providers,
    proxyUrl: maskProxyUrl(config.proxyUrl),
    thinkingLevel: config.thinkingLevel,
    enableWebSearch: config.enableWebSearch,
    webSearchBackend: config.webSearchBackend ?? 'auto',
    hasWebSearchApiKey: Boolean(config.webSearchApiKey),
    webSearchApiKeyMasked: maskKey(config.webSearchApiKey || ''),
    customSystemPrompt: config.customSystemPrompt,
    brandMemory: config.brandMemory,
    brandRulesEnabled: config.brandRulesEnabled !== false,
    brandRules: resolveBrandRules(config.brandRules, config.brandMemory),
    customSkills: config.customSkills,
    enablePythonSandbox: Boolean(config.enablePythonSandbox),
    pythonPath: config.pythonPath,
    mcpServers: config.mcpServers?.map((s) => ({
      ...s,
      env: maskSecretMap(s.env),
      headers: maskSecretMap(s.headers),
    })),
    chatHistoryDir: config.chatHistoryDir,
  };
}

export function resolveProvider(providerId?: string): ProviderProfile {
  const config = loadConfig();
  const targetId = providerId || config.activeProviderId;
  const found = config.providers.find((p) => p.id === targetId) || config.providers[0];
  if (!found) {
    throw new Error('未找到可用的模型服务配置，请先在设置中添加 Provider。');
  }
  return found;
}
