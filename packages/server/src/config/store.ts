import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Agent, ProxyAgent, setGlobalDispatcher } from 'undici';
import type {
  AppConfig,
  AppConfigPublic,
  ProviderProfile,
  ProviderProfilePublic,
} from '@gemini-office/shared';

const CONFIG_DIR = path.join(os.homedir(), '.gemini-office');
const CONFIG_FILE = path.join(CONFIG_DIR, 'config.json');

function defaultProviders(): ProviderProfile[] {
  return [
    {
      id: 'gemini-official',
      name: 'Google Gemini API（官方 / 中转）',
      kind: 'gemini',
      apiKey: process.env.GEMINI_API_KEY || process.env.GOOGLE_API_KEY || '',
      baseUrl: process.env.GEMINI_BASE_URL || 'https://generativelanguage.googleapis.com',
      defaultModel: 'gemini-2.5-flash',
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
    activeModel: providers[0]?.defaultModel || 'gemini-2.5-flash',
    providers,
    proxyUrl: proxyUrl || undefined,
    thinkingLevel: 'medium',
    enableWebSearch: false,
    customSystemPrompt: '',
  };
}

let cachedConfig: AppConfig | null = null;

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
  if (cachedConfig) return cachedConfig;

  let config = createDefaultConfig();
  if (fs.existsSync(CONFIG_FILE)) {
    try {
      const raw = fs.readFileSync(CONFIG_FILE, 'utf8');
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
  applyProxyDispatcher(config.proxyUrl);
  return config;
}

export function resolveConversationsDir(customDir?: string): string {
  const trimmed = customDir?.trim();
  if (!trimmed) {
    return path.join(CONFIG_DIR, 'conversations');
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
  customSkills?: AppConfig['customSkills'];
  chatHistoryDir?: string;
  providers?: Array<
    Omit<ProviderProfile, 'apiKey'> & {
      apiKey?: string;
    }
  >;
}

function sanitizeCustomSkills(raw: AppConfig['customSkills']): NonNullable<AppConfig['customSkills']> {
  if (!Array.isArray(raw)) return [];
  const allowedHosts = new Set(['word', 'excel', 'powerpoint', 'common']);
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
        customHeaders: incoming.customHeaders,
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

  const next: AppConfig = {
    activeProviderId: patch.activeProviderId ?? current.activeProviderId,
    activeModel: patch.activeModel ?? current.activeModel,
    providers: nextProviders,
    proxyUrl: patch.proxyUrl !== undefined ? patch.proxyUrl.trim() || undefined : current.proxyUrl,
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
        : current.brandMemory,
    customSkills:
      patch.customSkills !== undefined
        ? sanitizeCustomSkills(patch.customSkills)
        : current.customSkills,
    chatHistoryDir: nextChatHistoryDir,
  };

  if (!next.providers.some((p) => p.id === next.activeProviderId)) {
    next.activeProviderId = next.providers[0]?.id || 'gemini-official';
  }

  fs.mkdirSync(CONFIG_DIR, { recursive: true });
  fs.writeFileSync(CONFIG_FILE, JSON.stringify(next, null, 2), 'utf8');

  cachedConfig = next;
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
    customHeaders: p.customHeaders,
    hasApiKey: p.apiKey.length > 0,
    apiKeyMasked: maskKey(p.apiKey),
  }));

  return {
    activeProviderId: config.activeProviderId,
    activeModel: config.activeModel,
    providers,
    proxyUrl: config.proxyUrl,
    thinkingLevel: config.thinkingLevel,
    enableWebSearch: config.enableWebSearch,
    webSearchBackend: config.webSearchBackend ?? 'auto',
    hasWebSearchApiKey: Boolean(config.webSearchApiKey),
    webSearchApiKeyMasked: maskKey(config.webSearchApiKey || ''),
    customSystemPrompt: config.customSystemPrompt,
    brandMemory: config.brandMemory,
    customSkills: config.customSkills,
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
