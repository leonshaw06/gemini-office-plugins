import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  Eye,
  EyeOff,
  FolderOpen,
  Info,
  KeyRound,
  Loader2,
  Pencil,
  Plus,
  RefreshCw,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import {
  BRAND_RULE_CATEGORIES,
  BRAND_RULE_CATEGORY_LABELS,
  THINKING_LEVEL_LABELS,
  filterModelsByQuery,
  getModelThinkingCapability,
  normalizeThinkingLevelForModel,
  resolveBrandRules,
  type AppConfigPublic,
  type BrandRuleCategory,
  type BrandRuleItem,
  type McpServerConfig,
  type McpServerTransport,
  type ModelInfo,
  type OfficeHostType,
  type PromptSkill,
  type ProviderKind,
  type ThinkingLevel,
  type WebSearchBackend,
} from '@gemini-office/shared';
import {
  fetchMcpToolsApi,
  fetchModels,
  fetchProviderApiKey,
  fetchPythonStatusApi,
  loadCachedModels,
  pickLocalFolder,
  saveCachedModels,
  saveConfig,
} from '../../core/api';

interface SettingsModalProps {
  config: AppConfigPublic;
  onClose: () => void;
  onSaved: (next: AppConfigPublic) => void;
}

interface EditableProvider {
  id: string;
  name: string;
  kind: ProviderKind;
  apiKeyInput: string;
  hasApiKey: boolean;
  apiKeyMasked: string;
  baseUrl: string;
  defaultModel: string;
}

const KIND_LABELS: Record<ProviderKind, string> = {
  gemini: 'Gemini 原生',
  'openai-compatible': 'OpenAI 兼容',
  'anthropic-compatible': 'Anthropic 兼容',
};

const BRAND_RULE_BADGE_CLASS: Record<BrandRuleCategory, string> = {
  common: 'bg-slate-100 text-slate-700 border-slate-200',
  word: 'bg-blue-50 text-blue-700 border-blue-200',
  excel: 'bg-emerald-50 text-emerald-700 border-emerald-200',
  powerpoint: 'bg-amber-50 text-amber-700 border-amber-200',
  pdf: 'bg-violet-50 text-violet-700 border-violet-200',
};

const MAX_PROMPT_HEIGHT_PX = 160;

function syncTextareaHeight(el: HTMLTextAreaElement | null, maxHeightPx: number): void {
  if (!el) return;
  const scrollParent = el.parentElement?.closest('.overflow-y-auto') as HTMLElement | null;
  const prevScrollTop = scrollParent?.scrollTop;
  el.style.height = 'auto';
  const style = window.getComputedStyle(el);
  const borderY =
    (parseFloat(style.borderTopWidth) || 0) + (parseFloat(style.borderBottomWidth) || 0);
  const fullHeight = Math.ceil(el.scrollHeight + borderY);
  const nextHeight = Math.min(fullHeight, maxHeightPx);
  el.style.height = `${nextHeight}px`;
  el.style.overflowY = fullHeight > maxHeightPx ? 'auto' : 'hidden';
  if (
    scrollParent &&
    typeof prevScrollTop === 'number' &&
    scrollParent.scrollTop < prevScrollTop
  ) {
    scrollParent.scrollTop = prevScrollTop;
  }
}

function splitArgsInput(raw: string): string[] {
  const tokens: string[] = [];
  let current = '';
  let quote: '"' | "'" | null = null;
  let inToken = false;

  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i]!;
    if (quote) {
      if (ch === '\\' && quote === '"' && raw[i + 1] === '"') {
        current += '"';
        i += 1;
      } else if (ch === quote) {
        quote = null;
      } else {
        current += ch;
      }
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      inToken = true;
      continue;
    }
    if (/\s/.test(ch)) {
      if (inToken) {
        tokens.push(current);
        current = '';
        inToken = false;
      }
      continue;
    }
    current += ch;
    inToken = true;
  }
  if (inToken) tokens.push(current);
  return tokens;
}

function formatArgsInput(args?: string[]): string {
  if (!args || args.length === 0) return '';
  return args
    .map((arg) => (/[\s"']/.test(arg) ? `"${arg.replace(/"/g, '\\"')}"` : arg))
    .join(' ');
}

function parseTimeoutSecondsInput(raw: string): number | undefined {
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  const num = Number(trimmed);
  if (!Number.isFinite(num) || num <= 0) return undefined;
  return Math.min(600, Math.max(5, Math.round(num)));
}

function slugifyMcpServerId(name: string, existingIds: Set<string>): string {
  const slug = name
    .toLowerCase()
    .replace(/[^a-z0-9_-]+/g, '_')
    .replace(/^[_-]+|[_-]+$/g, '')
    .slice(0, 20);
  const base = slug || `mcp_${Date.now().toString(36)}`;
  if (!existingIds.has(base)) return base;
  for (let i = 2; i < 100; i += 1) {
    const suffix = `_${i}`;
    const candidate = `${base.slice(0, Math.max(1, 20 - suffix.length))}${suffix}`;
    if (!existingIds.has(candidate)) return candidate;
  }
  return `mcp_${Date.now().toString(36)}`;
}

interface PythonProbeState {
  ok: boolean;
  executable: string;
  version?: string;
  packages: Record<string, boolean>;
  error?: string;
}

interface McpDiscoveredTool {
  name: string;
  qualifiedName: string;
  description: string;
}

interface McpTestState {
  toolsByServer: Record<string, McpDiscoveredTool[]>;
  errorsByServer: Record<string, string>;
  testedServerIds: string[];
  globalError?: string;
}

const INPUT_CLASS =
  'w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[12.5px] leading-[18px] text-black placeholder:text-slate-400 focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-100';

const LABEL_CLASS = 'inline-flex items-center gap-1 text-[12px] font-medium text-slate-700';

const FieldHint: React.FC<{ text: string }> = ({ text }) => (
  <span
    title={text}
    aria-label={text}
    className="inline-flex items-center text-slate-400 hover:text-slate-600 cursor-help shrink-0"
  >
    <Info className="w-3.5 h-3.5" />
  </span>
);

export const SettingsModal: React.FC<SettingsModalProps> = ({ config, onClose, onSaved }) => {
  const [providers, setProviders] = useState<EditableProvider[]>(() =>
    config.providers.map((p) => ({
      id: p.id,
      name: p.name,
      kind: p.kind,
      apiKeyInput: '',
      hasApiKey: p.hasApiKey,
      apiKeyMasked: p.apiKeyMasked,
      baseUrl: p.baseUrl || '',
      defaultModel: p.defaultModel || '',
    })),
  );
  const [selectedId, setSelectedId] = useState<string>(config.activeProviderId);
  const [activeModel, setActiveModel] = useState<string>(config.activeModel);
  const [proxyUrl, setProxyUrl] = useState<string>(config.proxyUrl || '');
  const [thinkingLevel, setThinkingLevel] = useState<ThinkingLevel>(config.thinkingLevel);
  const [enableWebSearch, setEnableWebSearch] = useState<boolean>(config.enableWebSearch);
  const [webSearchBackend, setWebSearchBackend] = useState<WebSearchBackend>(
    config.webSearchBackend || 'auto',
  );
  const [webSearchApiKeyInput, setWebSearchApiKeyInput] = useState('');
  const [customSystemPrompt, setCustomSystemPrompt] = useState<string>(
    config.customSystemPrompt || '',
  );
  const initialBrandRulesEnabled = config.brandRulesEnabled !== false;
  const initialBrandRules = useMemo(
    () => resolveBrandRules(config.brandRules, config.brandMemory),
    [config.brandRules, config.brandMemory],
  );
  const [brandRulesEnabled, setBrandRulesEnabled] = useState<boolean>(initialBrandRulesEnabled);
  const [brandRules, setBrandRules] = useState<BrandRuleItem[]>(() => initialBrandRules);
  const [brandRuleFilter, setBrandRuleFilter] = useState<BrandRuleCategory | 'all'>('all');
  const [newBrandRuleCategory, setNewBrandRuleCategory] = useState<BrandRuleCategory>('common');
  const [newBrandRuleText, setNewBrandRuleText] = useState('');
  const [showBrandRuleAddForm, setShowBrandRuleAddForm] = useState(false);
  const [customSkills, setCustomSkills] = useState<PromptSkill[]>(
    () => config.customSkills || [],
  );
  const [newSkillName, setNewSkillName] = useState('');
  const [newSkillHost, setNewSkillHost] = useState<OfficeHostType | 'common'>('common');
  const [newSkillPrompt, setNewSkillPrompt] = useState('');
  const [showSkillAddForm, setShowSkillAddForm] = useState(false);
  const [enablePythonSandbox, setEnablePythonSandbox] = useState<boolean>(
    Boolean(config.enablePythonSandbox),
  );
  const [pythonPath, setPythonPath] = useState<string>(config.pythonPath || '');
  const [pythonStatus, setPythonStatus] = useState<PythonProbeState | null>(null);
  const [pythonPackagesExpanded, setPythonPackagesExpanded] = useState(false);
  const [probingPython, setProbingPython] = useState(false);
  const [mcpServers, setMcpServers] = useState<McpServerConfig[]>(() => config.mcpServers || []);
  const [showMcpAddForm, setShowMcpAddForm] = useState(false);
  const [newMcpName, setNewMcpName] = useState('');
  const [newMcpTransport, setNewMcpTransport] = useState<McpServerTransport>('stdio');
  const [newMcpCommand, setNewMcpCommand] = useState('');
  const [newMcpArgs, setNewMcpArgs] = useState('');
  const [newMcpUrl, setNewMcpUrl] = useState('');
  const [newMcpAuthHeader, setNewMcpAuthHeader] = useState('');
  const [newMcpTimeout, setNewMcpTimeout] = useState('');
  const [editingMcpConfigId, setEditingMcpConfigId] = useState<string | null>(null);
  const [editMcpName, setEditMcpName] = useState('');
  const [editMcpTransport, setEditMcpTransport] = useState<McpServerTransport>('stdio');
  const [editMcpCommand, setEditMcpCommand] = useState('');
  const [editMcpArgs, setEditMcpArgs] = useState('');
  const [editMcpUrl, setEditMcpUrl] = useState('');
  const [editMcpTimeout, setEditMcpTimeout] = useState('');
  const [editingMcpId, setEditingMcpId] = useState<string | null>(null);
  const [mcpKvKey, setMcpKvKey] = useState('');
  const [mcpKvVal, setMcpKvVal] = useState('');
  const [mcpKvError, setMcpKvError] = useState<string | null>(null);
  const [testingMcp, setTestingMcp] = useState(false);
  const [mcpTestState, setMcpTestState] = useState<McpTestState | null>(null);
  const [expandedMcpTools, setExpandedMcpTools] = useState<Record<string, boolean>>({});
  const [chatHistoryDir, setChatHistoryDir] = useState<string>(config.chatHistoryDir || '');
  const [pickingFolder, setPickingFolder] = useState(false);
  const [pickFolderError, setPickFolderError] = useState<string | null>(null);

  const [modelsByProvider, setModelsByProvider] = useState<Record<string, ModelInfo[]>>(() =>
    loadCachedModels(),
  );
  const [providerMenuOpen, setProviderMenuOpen] = useState(false);
  const [modelListOpen, setModelListOpen] = useState(false);
  const [modelQuery, setModelQuery] = useState('');
  const [loadingModels, setLoadingModels] = useState(false);
  const [fetchError, setFetchError] = useState<string | null>(null);
  const [saving, setSaving] = useState(false);
  const [saveError, setSaveError] = useState<string | null>(null);
  const [showApiKey, setShowApiKey] = useState(false);
  const [revealedKeys, setRevealedKeys] = useState<Record<string, string>>({});
  const [loadingApiKey, setLoadingApiKey] = useState(false);
  const [apiKeyError, setApiKeyError] = useState<string | null>(null);

  const promptRef = useRef<HTMLTextAreaElement | null>(null);
  const brandRuleInputRef = useRef<HTMLTextAreaElement | null>(null);
  const newSkillNameRef = useRef<HTMLInputElement | null>(null);
  const newSkillPromptRef = useRef<HTMLTextAreaElement | null>(null);
  const providerMenuRef = useRef<HTMLDivElement | null>(null);
  const modelSearchRef = useRef<HTMLInputElement | null>(null);
  const modelPickerRef = useRef<HTMLDivElement | null>(null);
  const fetchSeqRef = useRef(0);
  const keyFetchSeqRef = useRef(0);
  const manualFetchInFlightRef = useRef(false);

  const current = providers.find((p) => p.id === selectedId) || providers[0];
  const models = useMemo(
    () => (current ? modelsByProvider[current.id] || [] : []),
    [current, modelsByProvider],
  );

  const filteredModels = useMemo(
    () => filterModelsByQuery(models, modelQuery),
    [models, modelQuery],
  );

  const thinkingCap = useMemo(
    () =>
      getModelThinkingCapability(
        current?.kind || 'gemini',
        activeModel || current?.defaultModel || '',
      ),
    [current?.kind, current?.defaultModel, activeModel],
  );

  const initialThinkingLevel = useMemo(() => {
    const initialProvider =
      config.providers.find((p) => p.id === config.activeProviderId) || config.providers[0];
    return normalizeThinkingLevelForModel(
      initialProvider?.kind || 'gemini',
      config.activeModel || initialProvider?.defaultModel || '',
      config.thinkingLevel,
    );
  }, [config.providers, config.activeProviderId, config.activeModel, config.thinkingLevel]);

  const hasValidPendingMcpDraft = Boolean(
    newMcpName.trim() &&
      (newMcpTransport === 'http' ? newMcpUrl.trim() : newMcpCommand.trim()),
  );
  const hasAnyPendingMcpDraft = Boolean(
    newMcpName.trim() ||
      newMcpCommand.trim() ||
      newMcpArgs.trim() ||
      newMcpUrl.trim() ||
      newMcpAuthHeader.trim() ||
      newMcpTimeout.trim(),
  );
  const hasValidPendingKvDraft = Boolean(
    editingMcpId && mcpKvKey.trim() && mcpKvVal.trim(),
  );
  const buildEditedMcpServer = useCallback(
    (orig: McpServerConfig): McpServerConfig => {
      const isHttp = editMcpTransport === 'http';
      const args = !isHttp && editMcpArgs.trim() ? splitArgsInput(editMcpArgs.trim()) : undefined;
      const timeoutSeconds = parseTimeoutSecondsInput(editMcpTimeout);
      const next: McpServerConfig = {
        ...orig,
        name: editMcpName.trim(),
        transport: editMcpTransport,
        command: isHttp ? undefined : editMcpCommand.trim(),
        args: isHttp ? undefined : args && args.length > 0 ? args : undefined,
        url: isHttp ? editMcpUrl.trim() : undefined,
        env: isHttp ? undefined : orig.env,
        headers: isHttp ? orig.headers : undefined,
        timeoutSeconds,
      };
      if (next.command === undefined) delete next.command;
      if (next.args === undefined) delete next.args;
      if (next.url === undefined) delete next.url;
      if (next.env === undefined) delete next.env;
      if (next.headers === undefined) delete next.headers;
      if (next.timeoutSeconds === undefined) delete next.timeoutSeconds;
      return next;
    },
    [
      editMcpName,
      editMcpTransport,
      editMcpCommand,
      editMcpArgs,
      editMcpUrl,
      editMcpTimeout,
    ],
  );
  const hasModifiedMcpConfigEdit = useMemo(() => {
    if (!editingMcpConfigId) return false;
    const orig = mcpServers.find((s) => s.id === editingMcpConfigId);
    if (!orig) return false;
    if (
      !editMcpName.trim() ||
      (editMcpTransport === 'http' ? !editMcpUrl.trim() : !editMcpCommand.trim())
    ) {
      return false;
    }
    return JSON.stringify(buildEditedMcpServer(orig)) !== JSON.stringify(orig);
  }, [
    editingMcpConfigId,
    mcpServers,
    editMcpName,
    editMcpTransport,
    editMcpUrl,
    editMcpCommand,
    buildEditedMcpServer,
  ]);

  const isDirty = useMemo(() => {
    if (selectedId !== config.activeProviderId) return true;
    if (activeModel.trim() !== (config.activeModel || '').trim()) return true;
    if (proxyUrl.trim() !== (config.proxyUrl || '').trim()) return true;
    if (thinkingLevel !== initialThinkingLevel) return true;
    if (enableWebSearch !== config.enableWebSearch) return true;
    if (webSearchBackend !== (config.webSearchBackend || 'auto')) return true;
    if (webSearchApiKeyInput.trim().length > 0) return true;
    if (customSystemPrompt !== (config.customSystemPrompt || '')) return true;
    if (brandRulesEnabled !== initialBrandRulesEnabled) return true;
    if (JSON.stringify(brandRules) !== JSON.stringify(initialBrandRules)) return true;
    if (newBrandRuleText.trim().length > 0) return true;
    if (JSON.stringify(customSkills) !== JSON.stringify(config.customSkills || [])) return true;
    if (enablePythonSandbox !== Boolean(config.enablePythonSandbox)) return true;
    if (pythonPath.trim() !== (config.pythonPath || '').trim()) return true;
    if (JSON.stringify(mcpServers) !== JSON.stringify(config.mcpServers || [])) return true;
    if (hasValidPendingMcpDraft) return true;
    if (hasValidPendingKvDraft) return true;
    if (hasModifiedMcpConfigEdit) return true;
    if (chatHistoryDir.trim() !== (config.chatHistoryDir || '').trim()) return true;
    if (providers.length !== config.providers.length) return true;

    for (let i = 0; i < providers.length; i += 1) {
      const p = providers[i]!;
      const orig = config.providers[i]!;
      if (p.id !== orig.id) return true;
      if ((p.name.trim() || p.id) !== ((orig.name || '').trim() || orig.id)) return true;
      if (p.kind !== orig.kind) return true;
      if (p.apiKeyInput.trim().length > 0) return true;
      if (p.baseUrl.trim() !== (orig.baseUrl || '').trim()) return true;
      if (p.defaultModel.trim() !== (orig.defaultModel || '').trim()) return true;
    }

    return false;
  }, [
    selectedId,
    activeModel,
    proxyUrl,
    thinkingLevel,
    initialThinkingLevel,
    enableWebSearch,
    webSearchBackend,
    webSearchApiKeyInput,
    customSystemPrompt,
    brandRulesEnabled,
    initialBrandRulesEnabled,
    brandRules,
    initialBrandRules,
    newBrandRuleText,
    customSkills,
    enablePythonSandbox,
    pythonPath,
    mcpServers,
    hasValidPendingMcpDraft,
    hasValidPendingKvDraft,
    hasModifiedMcpConfigEdit,
    chatHistoryDir,
    providers,
    config,
  ]);

  // Automatically snap selected thinkingLevel to a level supported by the chosen model
  useEffect(() => {
    const normalized = normalizeThinkingLevelForModel(
      current?.kind || 'gemini',
      activeModel || current?.defaultModel || '',
      thinkingLevel,
    );
    if (normalized !== thinkingLevel) {
      setThinkingLevel(normalized);
    }
  }, [current?.kind, current?.defaultModel, activeModel, thinkingLevel]);

  const syncPromptHeights = useCallback(() => {
    syncTextareaHeight(promptRef.current, MAX_PROMPT_HEIGHT_PX);
    syncTextareaHeight(brandRuleInputRef.current, MAX_PROMPT_HEIGHT_PX);
    syncTextareaHeight(newSkillPromptRef.current, MAX_PROMPT_HEIGHT_PX);
  }, []);

  useLayoutEffect(() => {
    syncTextareaHeight(promptRef.current, MAX_PROMPT_HEIGHT_PX);
  }, [customSystemPrompt]);

  useLayoutEffect(() => {
    if (!showBrandRuleAddForm) return;
    syncTextareaHeight(brandRuleInputRef.current, MAX_PROMPT_HEIGHT_PX);
  }, [newBrandRuleText, showBrandRuleAddForm]);

  useEffect(() => {
    if (showBrandRuleAddForm) {
      brandRuleInputRef.current?.focus();
    }
  }, [showBrandRuleAddForm]);

  useLayoutEffect(() => {
    if (!showSkillAddForm) return;
    syncTextareaHeight(newSkillPromptRef.current, MAX_PROMPT_HEIGHT_PX);
  }, [newSkillPrompt, showSkillAddForm]);

  useEffect(() => {
    if (showSkillAddForm) {
      newSkillNameRef.current?.focus();
    }
  }, [showSkillAddForm]);

  // Auto-load models when the selected provider already has an API Key and no cached list yet
  useEffect(() => {
    if (manualFetchInFlightRef.current) return;
    if (!current || !current.hasApiKey) {
      setFetchError(null);
      return;
    }
    if ((modelsByProvider[current.id] || []).length > 0) {
      setFetchError(null);
      return;
    }

    const seq = ++fetchSeqRef.current;
    const targetId = current.id;
    setLoadingModels(true);
    setFetchError(null);

    void fetchModels(targetId)
      .then((list) => {
        if (fetchSeqRef.current !== seq) return;
        setModelsByProvider((prev) => ({ ...prev, [targetId]: list }));
        saveCachedModels(targetId, list);
      })
      .catch((err) => {
        if (fetchSeqRef.current !== seq) return;
        setFetchError(err instanceof Error ? err.message : String(err));
      })
      .finally(() => {
        if (fetchSeqRef.current === seq) {
          setLoadingModels(false);
        }
      });
    // Only re-trigger when switching selected provider or when its saved-key status changes
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [current?.id, current?.hasApiKey]);

  // Scroll the opened searchable list into view and focus its search input when opened via toggle
  useEffect(() => {
    if (modelListOpen) {
      modelPickerRef.current?.scrollIntoView({ block: 'nearest' });
    }
  }, [modelListOpen]);

  useEffect(() => {
    const onMouseDown = (e: MouseEvent) => {
      if (
        providerMenuOpen &&
        providerMenuRef.current &&
        !providerMenuRef.current.contains(e.target as Node)
      ) {
        setProviderMenuOpen(false);
      }
      if (
        modelListOpen &&
        modelPickerRef.current &&
        !modelPickerRef.current.contains(e.target as Node)
      ) {
        setModelListOpen(false);
        setModelQuery('');
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (providerMenuOpen) {
          setProviderMenuOpen(false);
        } else if (modelListOpen) {
          setModelListOpen(false);
          setModelQuery('');
        } else {
          onClose();
        }
      }
    };
    window.addEventListener('resize', syncPromptHeights);
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('resize', syncPromptHeights);
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [providerMenuOpen, modelListOpen, onClose, syncPromptHeights]);

  const updateCurrent = (patch: Partial<EditableProvider>) => {
    setProviders((prev) =>
      prev.map((p) => (p.id === current?.id ? { ...p, ...patch } : p)),
    );
  };

  const handleAddProvider = () => {
    const newId = `custom-${Date.now().toString(36)}`;
    const next: EditableProvider = {
      id: newId,
      name: '自定义兼容接口',
      kind: 'openai-compatible',
      apiKeyInput: '',
      hasApiKey: false,
      apiKeyMasked: '',
      baseUrl: 'https://openrouter.ai/api/v1',
      defaultModel: 'google/gemini-2.5-pro',
    };
    fetchSeqRef.current += 1;
    keyFetchSeqRef.current += 1;
    setProviders((prev) => [...prev, next]);
    setSelectedId(newId);
    setActiveModel(next.defaultModel);
    setModelListOpen(false);
    setModelQuery('');
    setFetchError(null);
    setLoadingModels(false);
    setShowApiKey(false);
    setLoadingApiKey(false);
    setApiKeyError(null);
  };

  const handleDeleteProvider = (id: string) => {
    if (providers.length <= 1) return;
    const next = providers.filter((p) => p.id !== id);
    fetchSeqRef.current += 1;
    keyFetchSeqRef.current += 1;
    setProviders(next);
    if (selectedId === id && next[0]) {
      setSelectedId(next[0].id);
      setActiveModel(next[0].defaultModel);
    }
    setModelListOpen(false);
    setModelQuery('');
    setFetchError(null);
    setShowApiKey(false);
    setLoadingApiKey(false);
    setApiKeyError(null);
  };

  const filteredBrandRules = useMemo(
    () =>
      brandRuleFilter === 'all'
        ? brandRules
        : brandRules.filter((r) => r.category === brandRuleFilter),
    [brandRules, brandRuleFilter],
  );

  const handleAddBrandRule = () => {
    const text = newBrandRuleText.trim();
    if (!text) return;
    const item: BrandRuleItem = {
      id: `rule_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`,
      category: newBrandRuleCategory,
      text,
      enabled: true,
    };
    setBrandRules((prev) => [...prev, item]);
    setNewBrandRuleText('');
    setShowBrandRuleAddForm(false);
    if (brandRuleFilter !== 'all' && brandRuleFilter !== newBrandRuleCategory) {
      setBrandRuleFilter(newBrandRuleCategory);
    }
  };

  const handleToggleBrandRule = (id: string, enabled: boolean) => {
    setBrandRules((prev) => prev.map((r) => (r.id === id ? { ...r, enabled } : r)));
  };

  const handleChangeBrandRuleCategory = (id: string, category: BrandRuleCategory) => {
    setBrandRules((prev) => prev.map((r) => (r.id === id ? { ...r, category } : r)));
  };

  const handleDeleteBrandRule = (id: string) => {
    setBrandRules((prev) => prev.filter((r) => r.id !== id));
  };

  const handleAddCustomSkill = () => {
    const name = newSkillName.trim();
    const prompt = newSkillPrompt.trim();
    if (!name || !prompt) return;
    const item: PromptSkill = {
      id: `custom_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`,
      host: newSkillHost,
      name,
      description: '自定义技能',
      prompt,
    };
    setCustomSkills((prev) => [...prev, item]);
    setNewSkillName('');
    setNewSkillPrompt('');
    setShowSkillAddForm(false);
  };

  const handleProbePython = useCallback(async (overridePath?: string) => {
    setProbingPython(true);
    try {
      const target = overridePath !== undefined ? overridePath : pythonPath;
      const status = await fetchPythonStatusApi(target);
      setPythonStatus(status);
    } catch (err) {
      setPythonStatus({
        ok: false,
        executable: overridePath || pythonPath || 'python',
        packages: {},
        error: err instanceof Error ? err.message : String(err),
      });
    } finally {
      setProbingPython(false);
    }
  }, [pythonPath]);

  useEffect(() => {
    void handleProbePython(config.pythonPath || '');
    // Run initial probe once when opening Settings
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const handleAddMcpServer = () => {
    const name = newMcpName.trim();
    const isHttp = newMcpTransport === 'http';
    const command = newMcpCommand.trim();
    const url = newMcpUrl.trim();
    if (!name || (!isHttp && !command) || (isHttp && !url)) return;
    const id = slugifyMcpServerId(name, new Set(mcpServers.map((s) => s.id)));
    const args = !isHttp && newMcpArgs.trim() ? splitArgsInput(newMcpArgs.trim()) : undefined;
    const timeoutSeconds = parseTimeoutSecondsInput(newMcpTimeout);
    const next: McpServerConfig = {
      id,
      name,
      transport: newMcpTransport,
      enabled: true,
      command: isHttp ? undefined : command,
      args: isHttp ? undefined : args && args.length > 0 ? args : undefined,
      url: isHttp ? url : undefined,
      headers:
        isHttp && newMcpAuthHeader.trim()
          ? { Authorization: newMcpAuthHeader.trim() }
          : undefined,
      timeoutSeconds,
    };
    setMcpServers((prev) => [...prev, next]);
    setNewMcpName('');
    setNewMcpCommand('');
    setNewMcpArgs('');
    setNewMcpUrl('');
    setNewMcpAuthHeader('');
    setNewMcpTimeout('');
    setShowMcpAddForm(false);
    setMcpTestState(null);
  };

  const handleOpenMcpConfigEdit = (srv: McpServerConfig) => {
    setMcpKvError(null);
    if (editingMcpConfigId === srv.id) {
      setEditingMcpConfigId(null);
      return;
    }
    setEditingMcpId(null);
    setEditingMcpConfigId(srv.id);
    setEditMcpName(srv.name);
    setEditMcpTransport(srv.transport);
    setEditMcpCommand(srv.command || '');
    setEditMcpArgs(formatArgsInput(srv.args));
    setEditMcpUrl(srv.url || '');
    setEditMcpTimeout(srv.timeoutSeconds ? String(srv.timeoutSeconds) : '');
  };

  const handleSaveMcpConfigEdit = (serverId: string) => {
    const orig = mcpServers.find((s) => s.id === serverId);
    if (!orig) return;
    if (
      !editMcpName.trim() ||
      (editMcpTransport === 'http' ? !editMcpUrl.trim() : !editMcpCommand.trim())
    ) {
      return;
    }
    const updated = buildEditedMcpServer(orig);
    setMcpServers((prev) => prev.map((item) => (item.id === serverId ? updated : item)));
    setEditingMcpConfigId(null);
    setMcpTestState(null);
  };

  const handleSaveMcpKv = (serverId: string, transport: McpServerTransport) => {
    const key = mcpKvKey.trim();
    const val = mcpKvVal.trim();
    if (!key || !val) return;
    if (transport === 'http' && !/^[!#$%&'*+\-.^_`|~0-9A-Za-z]+$/.test(key)) {
      setMcpKvError('Header 名只能包含字母、数字或连字符（如 Authorization），值请填在下方的「值」输入框');
      return;
    }
    if (transport === 'stdio' && !/^[A-Za-z_][A-Za-z0-9_]*$/.test(key)) {
      setMcpKvError('环境变量名只能包含字母、数字或下划线，且不能以数字开头');
      return;
    }
    setMcpKvError(null);
    setMcpServers((prev) =>
      prev.map((item) => {
        if (item.id !== serverId) return item;
        if (transport === 'http') {
          return { ...item, headers: { ...(item.headers || {}), [key]: val } };
        }
        return { ...item, env: { ...(item.env || {}), [key]: val } };
      }),
    );
    setMcpKvKey('');
    setMcpKvVal('');
    setMcpTestState(null);
  };

  const handleRemoveMcpKv = (serverId: string, transport: McpServerTransport, key: string) => {
    setMcpServers((prev) =>
      prev.map((item) => {
        if (item.id !== serverId) return item;
        if (transport === 'http') {
          const next = { ...(item.headers || {}) };
          delete next[key];
          // Send explicit `{}` when the last header is removed so server clears stored secrets
          return { ...item, headers: next };
        }
        const next = { ...(item.env || {}) };
        delete next[key];
        return { ...item, env: next };
      }),
    );
    setMcpTestState(null);
  };

  const resolveMcpServersWithPendingDrafts = (): {
    servers: McpServerConfig[];
    committedKv: boolean;
    committedNew: boolean;
    committedEdit: boolean;
    kvError?: string;
    partialError?: string;
  } => {
    let nextServers = mcpServers;
    let committedKv = false;
    let committedNew = false;
    let committedEdit = false;

    if (editingMcpConfigId) {
      const target = nextServers.find((s) => s.id === editingMcpConfigId);
      if (target) {
        const valid = Boolean(
          editMcpName.trim() &&
            (editMcpTransport === 'http' ? editMcpUrl.trim() : editMcpCommand.trim()),
        );
        if (!valid) {
          return {
            servers: nextServers,
            committedKv,
            committedNew,
            committedEdit: false,
            partialError:
              editMcpTransport === 'http'
                ? '正在编辑的 MCP 服务缺少名称或 URL，请补全或取消编辑后再保存测试'
                : '正在编辑的 MCP 服务缺少名称或命令，请补全或取消编辑后再保存测试',
          };
        }
        const updated = buildEditedMcpServer(target);
        if (JSON.stringify(updated) !== JSON.stringify(target)) {
          nextServers = nextServers.map((item) =>
            item.id === editingMcpConfigId ? updated : item,
          );
          committedEdit = true;
        }
      }
    }

    if (editingMcpId && mcpKvKey.trim() && mcpKvVal.trim()) {
      const target = nextServers.find((s) => s.id === editingMcpId);
      if (target) {
        const key = mcpKvKey.trim();
        const val = mcpKvVal.trim();
        if (target.transport === 'http' && !/^[!#$%&'*+\-.^_`|~0-9A-Za-z]+$/.test(key)) {
          return {
            servers: nextServers,
            committedKv: false,
            committedNew: false,
            committedEdit,
            kvError: 'Header 名只能包含字母、数字或连字符（如 Authorization），值请填在下方的「值」输入框',
          };
        }
        if (target.transport === 'stdio' && !/^[A-Za-z_][A-Za-z0-9_]*$/.test(key)) {
          return {
            servers: nextServers,
            committedKv: false,
            committedNew: false,
            committedEdit,
            kvError: '环境变量名只能包含字母、数字或下划线，且不能以数字开头',
          };
        }
        nextServers = nextServers.map((item) => {
          if (item.id !== editingMcpId) return item;
          return item.transport === 'http'
            ? { ...item, headers: { ...(item.headers || {}), [key]: val } }
            : { ...item, env: { ...(item.env || {}), [key]: val } };
        });
        committedKv = true;
      }
    }

    if (hasValidPendingMcpDraft) {
      const name = newMcpName.trim();
      const isHttp = newMcpTransport === 'http';
      const id = slugifyMcpServerId(name, new Set(nextServers.map((s) => s.id)));
      const args = !isHttp && newMcpArgs.trim() ? splitArgsInput(newMcpArgs.trim()) : undefined;
      const timeoutSeconds = parseTimeoutSecondsInput(newMcpTimeout);
      const draftServer: McpServerConfig = {
        id,
        name,
        transport: newMcpTransport,
        enabled: true,
        command: isHttp ? undefined : newMcpCommand.trim(),
        args: isHttp ? undefined : args && args.length > 0 ? args : undefined,
        url: isHttp ? newMcpUrl.trim() : undefined,
        headers:
          isHttp && newMcpAuthHeader.trim()
            ? { Authorization: newMcpAuthHeader.trim() }
            : undefined,
        timeoutSeconds,
      };
      nextServers = [...nextServers, draftServer];
      committedNew = true;
    } else if (hasAnyPendingMcpDraft) {
      return {
        servers: nextServers,
        committedKv,
        committedNew: false,
        committedEdit,
        partialError:
          newMcpTransport === 'http'
            ? '检测到未完成的新增 MCP 草稿，请补全服务名称和 URL 后再保存测试'
            : '检测到未完成的新增 MCP 草稿，请补全服务名称和命令后再保存测试',
      };
    }

    return { servers: nextServers, committedKv, committedNew, committedEdit };
  };

  const handleTestMcpConnections = async () => {
    setTestingMcp(true);
    setSaveError(null);
    setMcpKvError(null);
    setMcpTestState(null);
    try {
      const resolved = resolveMcpServersWithPendingDrafts();
      if (resolved.kvError) {
        setMcpKvError(resolved.kvError);
        return;
      }
      if (resolved.partialError) {
        setMcpTestState({
          toolsByServer: {},
          errorsByServer: {},
          testedServerIds: [],
          globalError: resolved.partialError,
        });
        return;
      }
      const saved = await persistCurrent(resolved.servers);
      onSaved(saved);
      setProviders((prev) =>
        prev.map((p) => {
          const sp = saved.providers.find((item) => item.id === p.id);
          return sp
            ? {
                ...p,
                apiKeyInput: '',
                hasApiKey: sp.hasApiKey,
                apiKeyMasked: sp.apiKeyMasked,
              }
            : p;
        }),
      );
      setRevealedKeys({});
      setShowApiKey(false);
      setApiKeyError(null);
      setWebSearchApiKeyInput('');
      setMcpServers(saved.mcpServers || []);
      if (resolved.committedKv) {
        setMcpKvKey('');
        setMcpKvVal('');
      }
      if (resolved.committedEdit) {
        setEditingMcpConfigId(null);
      }
      if (resolved.committedNew) {
        setNewMcpName('');
        setNewMcpCommand('');
        setNewMcpArgs('');
        setNewMcpUrl('');
        setNewMcpAuthHeader('');
        setNewMcpTimeout('');
        setShowMcpAddForm(false);
      }
      const enabledServers = (saved.mcpServers || []).filter((s) => s.enabled);
      if (enabledServers.length === 0) {
        setMcpTestState({
          toolsByServer: {},
          errorsByServer: {},
          testedServerIds: [],
          globalError: '当前尚未添加或启用任何 MCP 服务。',
        });
        return;
      }
      const res = await fetchMcpToolsApi({ forceRefresh: true, timeoutMs: 12_000 });
      const toolsByServer: Record<string, McpDiscoveredTool[]> = {};
      for (const t of res.tools) {
        const list = toolsByServer[t.serverId] || [];
        list.push({
          name: t.name,
          qualifiedName: t.qualifiedName,
          description: t.description,
        });
        toolsByServer[t.serverId] = list;
      }
      const errorsByServer: Record<string, string> = {};
      const orphanErrors: string[] = [];
      const savedIds = new Set((saved.mcpServers || []).map((s) => s.id));
      for (const err of res.errors) {
        if (savedIds.has(err.serverId)) {
          errorsByServer[err.serverId] = err.error;
        } else {
          orphanErrors.push(`[${err.serverName}] ${err.error}`);
        }
      }
      setMcpTestState({
        toolsByServer,
        errorsByServer,
        testedServerIds: enabledServers.map((s) => s.id),
        globalError: orphanErrors.length > 0 ? orphanErrors.join('；') : undefined,
      });
    } catch (err) {
      setMcpTestState({
        toolsByServer: {},
        errorsByServer: {},
        testedServerIds: [],
        globalError: err instanceof Error ? err.message : String(err),
      });
    } finally {
      setTestingMcp(false);
    }
  };

  const persistCurrent = async (overrideMcpServers?: McpServerConfig[]): Promise<AppConfigPublic> => {
    const draftRuleText = newBrandRuleText.trim();
    const nextBrandRules = draftRuleText
      ? [
          ...brandRules,
          {
            id: `rule_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`,
            category: newBrandRuleCategory,
            text: draftRuleText,
            enabled: true,
          },
        ]
      : brandRules;
    const saved = await saveConfig({
      activeProviderId: selectedId,
      activeModel: activeModel.trim() || current?.defaultModel || '',
      proxyUrl: proxyUrl.trim(),
      thinkingLevel,
      enableWebSearch,
      webSearchBackend,
      webSearchApiKey: webSearchApiKeyInput.trim() ? webSearchApiKeyInput.trim() : undefined,
      customSystemPrompt,
      brandRulesEnabled,
      brandRules: nextBrandRules,
      customSkills,
      enablePythonSandbox,
      pythonPath: pythonPath.trim(),
      mcpServers: overrideMcpServers ?? mcpServers,
      chatHistoryDir: chatHistoryDir.trim(),
      providers: providers.map((p) => ({
        id: p.id,
        name: p.name.trim() || p.id,
        kind: p.kind,
        apiKey: p.apiKeyInput.trim() ? p.apiKeyInput.trim() : undefined,
        baseUrl: p.baseUrl.trim() || undefined,
        defaultModel: p.defaultModel.trim(),
      })),
    });
    if (draftRuleText) {
      setBrandRules(saved.brandRules || nextBrandRules);
      setNewBrandRuleText('');
      setShowBrandRuleAddForm(false);
    }
    return saved;
  };

  const handleFetchModels = async () => {
    const targetId = selectedId;
    const seq = ++fetchSeqRef.current;
    manualFetchInFlightRef.current = true;
    setFetchError(null);
    setSaveError(null);
    setLoadingModels(true);
    try {
      // Persist credentials & proxy first so the server uses latest settings
      const saved = await persistCurrent();
      onSaved(saved);
      setProviders((prev) =>
        prev.map((p) => {
          const sp = saved.providers.find((item) => item.id === p.id);
          return sp
            ? {
                ...p,
                apiKeyInput: '',
                hasApiKey: sp.hasApiKey,
                apiKeyMasked: sp.apiKeyMasked,
              }
            : p;
        }),
      );
      setRevealedKeys({});
      setShowApiKey(false);
      setApiKeyError(null);
      const list = await fetchModels(targetId);
      if (fetchSeqRef.current !== seq) return;
      setModelsByProvider((prev) => ({ ...prev, [targetId]: list }));
      saveCachedModels(targetId, list);
      if (list.length > 0) {
        setModelListOpen(true);
      }
    } catch (err) {
      if (fetchSeqRef.current !== seq) return;
      setFetchError(err instanceof Error ? err.message : String(err));
    } finally {
      manualFetchInFlightRef.current = false;
      if (fetchSeqRef.current === seq) {
        setLoadingModels(false);
      }
    }
  };

  const handleSave = async () => {
    if (!isDirty || saving) return;
    setSaving(true);
    setSaveError(null);
    setMcpKvError(null);
    try {
      const resolved = resolveMcpServersWithPendingDrafts();
      if (resolved.kvError) {
        setMcpKvError(resolved.kvError);
        setSaveError(resolved.kvError);
        return;
      }
      if (resolved.partialError) {
        setSaveError(resolved.partialError);
        return;
      }
      const saved = await persistCurrent(resolved.servers);
      onSaved(saved);
      onClose();
    } catch (err) {
      setSaveError(err instanceof Error ? err.message : String(err));
    } finally {
      setSaving(false);
    }
  };

  const handleToggleShowApiKey = async () => {
    if (!current) return;
    setApiKeyError(null);
    if (showApiKey) {
      keyFetchSeqRef.current += 1;
      setLoadingApiKey(false);
      setShowApiKey(false);
      return;
    }
    if (
      current.apiKeyInput.length > 0 ||
      !current.hasApiKey ||
      revealedKeys[current.id] !== undefined
    ) {
      setShowApiKey(true);
      return;
    }

    const targetId = current.id;
    const seq = ++keyFetchSeqRef.current;
    setLoadingApiKey(true);
    try {
      const fullKey = await fetchProviderApiKey(targetId);
      if (keyFetchSeqRef.current !== seq) return;
      setRevealedKeys((prev) => ({ ...prev, [targetId]: fullKey }));
      setShowApiKey(true);
    } catch (err) {
      if (keyFetchSeqRef.current !== seq) return;
      setApiKeyError(err instanceof Error ? err.message : String(err));
    } finally {
      if (keyFetchSeqRef.current === seq) {
        setLoadingApiKey(false);
      }
    }
  };

  const handlePickHistoryDir = async () => {
    setPickFolderError(null);
    setPickingFolder(true);
    try {
      const result = await pickLocalFolder(chatHistoryDir.trim() || undefined);
      if (!result.canceled && result.path) {
        setChatHistoryDir(result.path);
      }
    } catch (err) {
      setPickFolderError(err instanceof Error ? err.message : String(err));
    } finally {
      setPickingFolder(false);
    }
  };

  const handleSelectModel = (modelId: string) => {
    setActiveModel(modelId);
    updateCurrent({ defaultModel: modelId });
    setModelListOpen(false);
    setModelQuery('');
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-2 text-black">
      <div className="bg-white rounded-xl shadow-xl border border-slate-300 w-full max-w-[420px] max-h-[92vh] flex flex-col overflow-hidden text-black">
        {/* Header */}
        <div className="px-3.5 py-2.5 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-1.5 font-semibold text-black text-[13.5px]">
            <KeyRound className="w-4 h-4 text-blue-600" />
            <span>设置</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            title="关闭"
            className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto overflow-x-hidden p-3 space-y-3 text-black">
          {/* Group 1: Model Provider & Model Options */}
          <section className="space-y-1.5">
            <div className="flex items-center justify-between px-0.5">
              <span className="text-[11.5px] font-semibold text-slate-500">模型接口</span>
              <button
                type="button"
                onClick={handleAddProvider}
                className="inline-flex items-center gap-0.5 text-[12px] text-blue-700 hover:underline font-medium cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                新增
              </button>
            </div>

            <div className="flex gap-1.5">
              <div ref={providerMenuRef} className="relative flex-1 min-w-0">
                <button
                  type="button"
                  onClick={() => setProviderMenuOpen((v) => !v)}
                  aria-haspopup="listbox"
                  aria-expanded={providerMenuOpen}
                  title={
                    current
                      ? `${current.name}${current.hasApiKey ? '（已配置 API Key）' : '（未填 Key）'}`
                      : undefined
                  }
                  className="w-full rounded-md border border-slate-300 bg-white hover:bg-slate-50 px-2.5 py-1.5 text-[12.5px] leading-[18px] text-black focus:outline-none focus:border-blue-500 flex items-center justify-between gap-2 cursor-pointer"
                >
                  <span className="inline-flex items-center gap-1.5 min-w-0">
                    <span className="truncate">{current?.name || '选择接口'}</span>
                    {current?.hasApiKey ? (
                      <Check
                        className="w-3.5 h-3.5 text-emerald-600 shrink-0"
                        aria-label="已配置 API Key"
                      />
                    ) : (
                      <span className="shrink-0 text-[11px] text-slate-400">未填 Key</span>
                    )}
                  </span>
                  <ChevronDown
                    className={`w-3.5 h-3.5 text-slate-500 shrink-0 transition-transform ${
                      providerMenuOpen ? 'rotate-180' : ''
                    }`}
                  />
                </button>

                {providerMenuOpen && (
                  <div
                    role="listbox"
                    aria-label="模型接口列表"
                    className="absolute left-0 right-0 top-full mt-1 bg-white rounded-md border border-slate-300 shadow-xl z-30 py-1 max-h-[200px] overflow-y-auto"
                  >
                    {providers.map((p) => {
                      const active = p.id === selectedId;
                      return (
                        <button
                          key={p.id}
                          type="button"
                          role="option"
                          aria-selected={active}
                          title={`${p.name}${p.hasApiKey ? '（已配置 API Key）' : '（未填 Key）'}`}
                          onClick={() => {
                            fetchSeqRef.current += 1;
                            keyFetchSeqRef.current += 1;
                            setSelectedId(p.id);
                            setActiveModel(p.defaultModel);
                            setProviderMenuOpen(false);
                            setModelListOpen(false);
                            setModelQuery('');
                            setFetchError(null);
                            setLoadingModels(false);
                            setShowApiKey(false);
                            setLoadingApiKey(false);
                            setApiKeyError(null);
                          }}
                          className={`w-full px-2.5 py-1.5 text-left text-[12.5px] flex items-center justify-between gap-2 cursor-pointer transition-colors ${
                            active ? 'bg-blue-50/70 font-medium text-black' : 'text-black hover:bg-slate-100'
                          }`}
                        >
                          <span className="truncate">{p.name}</span>
                          {p.hasApiKey ? (
                            <Check
                              className="w-3.5 h-3.5 text-emerald-600 shrink-0"
                              aria-label="已配置 API Key"
                            />
                          ) : (
                            <span className="shrink-0 text-[11px] text-slate-400">未填 Key</span>
                          )}
                        </button>
                      );
                    })}
                  </div>
                )}
              </div>
              {providers.length > 1 && current && (
                <button
                  type="button"
                  onClick={() => handleDeleteProvider(current.id)}
                  title="删除当前接口配置"
                  className="px-2 rounded-md border border-slate-300 text-slate-600 hover:text-rose-700 hover:border-rose-300 cursor-pointer shrink-0"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              )}
            </div>

            {current && (
              <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-2.5">
                <div className="space-y-1">
                  <label className={LABEL_CLASS}>名称</label>
                  <input
                    type="text"
                    value={current.name}
                    onChange={(e) => updateCurrent({ name: e.target.value })}
                    className={INPUT_CLASS}
                  />
                </div>

                <div className="space-y-1">
                  <label className={LABEL_CLASS}>
                    协议
                    <FieldHint text="选择接口兼容协议：Gemini 原生、OpenAI (/v1/chat/completions) 或 Anthropic (/v1/messages)" />
                  </label>
                  <select
                    value={current.kind}
                    onChange={(e) => updateCurrent({ kind: e.target.value as ProviderKind })}
                    className={INPUT_CLASS}
                  >
                    {(Object.keys(KIND_LABELS) as ProviderKind[]).map((k) => (
                      <option key={k} value={k}>
                        {KIND_LABELS[k]}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="space-y-1">
                  <div className="flex items-center justify-between gap-2">
                    <label className={LABEL_CLASS}>
                      API Key
                      {current.hasApiKey && (
                        <FieldHint text={`已保存：${current.apiKeyMasked}，留空保持不变`} />
                      )}
                    </label>
                    {current.hasApiKey && (
                      <span
                        title={`已保存：${current.apiKeyMasked}，留空保持不变`}
                        className="px-1.5 py-px rounded bg-emerald-50 border border-emerald-200 text-emerald-700 text-[11px] leading-tight cursor-help"
                      >
                        已保存
                      </span>
                    )}
                  </div>
                  <div className="relative">
                    <input
                      type={showApiKey ? 'text' : 'password'}
                      placeholder={current.hasApiKey ? '留空保持不变' : '粘贴 API Key'}
                      value={
                        current.apiKeyInput ||
                        (showApiKey && current.hasApiKey ? revealedKeys[current.id] ?? '' : '')
                      }
                      onChange={(e) => {
                        setApiKeyError(null);
                        setRevealedKeys((prev) => {
                          if (!(current.id in prev)) return prev;
                          const next = { ...prev };
                          delete next[current.id];
                          return next;
                        });
                        updateCurrent({ apiKeyInput: e.target.value });
                      }}
                      className={`${INPUT_CLASS} pr-8`}
                    />
                    <button
                      type="button"
                      onClick={() => void handleToggleShowApiKey()}
                      disabled={loadingApiKey}
                      title={showApiKey ? '隐藏 API Key' : '显示完整 API Key'}
                      aria-label={showApiKey ? '隐藏 API Key' : '显示完整 API Key'}
                      aria-pressed={showApiKey}
                      className="absolute right-1 top-1/2 -translate-y-1/2 p-1 rounded text-slate-500 hover:text-black hover:bg-slate-100 cursor-pointer disabled:opacity-50"
                    >
                      {loadingApiKey ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : showApiKey ? (
                        <EyeOff className="w-3.5 h-3.5" />
                      ) : (
                        <Eye className="w-3.5 h-3.5" />
                      )}
                    </button>
                  </div>
                  {apiKeyError && (
                    <div className="px-2 py-1 rounded-md bg-rose-50 border border-rose-200 text-[11.5px] text-rose-800 break-words">
                      {apiKeyError}
                    </div>
                  )}
                </div>

                <div className="space-y-1">
                  <label className={LABEL_CLASS}>
                    Base URL
                    <FieldHint text="支持自定义中转站、本地 Ollama 或代理网关" />
                  </label>
                  <input
                    type="text"
                    placeholder={
                      current.kind === 'gemini'
                        ? 'https://generativelanguage.googleapis.com'
                        : current.kind === 'anthropic-compatible'
                          ? 'https://api.anthropic.com'
                          : 'https://api.openai.com/v1'
                    }
                    value={current.baseUrl}
                    onChange={(e) => updateCurrent({ baseUrl: e.target.value })}
                    className={INPUT_CLASS}
                  />
                </div>

                {/* Default Model + Searchable Auto-loaded List */}
                <div ref={modelPickerRef} className="space-y-1.5">
                  <div className="flex items-center justify-between gap-2">
                    <label className={LABEL_CLASS}>
                      默认模型
                      <FieldHint text="可直接输入自定义模型 ID，或点击右侧下拉箭头搜索选择" />
                    </label>
                    <div className="flex items-center gap-2 shrink-0">
                      {!loadingModels && !fetchError && models.length > 0 && (
                        <span className="text-[11px] text-emerald-700">
                          已拉取 {models.length} 个模型
                        </span>
                      )}
                      {loadingModels && (
                        <span className="text-[11px] text-slate-500">拉取中…</span>
                      )}
                      <button
                        type="button"
                        onClick={handleFetchModels}
                        disabled={loadingModels}
                        title="保存当前接口配置，并从 API 重新拉取可用模型列表"
                        className="inline-flex items-center gap-1 text-[12px] text-blue-700 hover:underline font-medium cursor-pointer disabled:opacity-50"
                      >
                        {loadingModels ? (
                          <Loader2 className="w-3 h-3 animate-spin" />
                        ) : (
                          <RefreshCw className="w-3 h-3" />
                        )}
                        刷新列表
                      </button>
                    </div>
                  </div>

                  <div className="relative">
                    <input
                      type="text"
                      value={activeModel}
                      onClick={() => {
                        if (models.length > 0) setModelListOpen(true);
                      }}
                      onChange={(e) => {
                        setActiveModel(e.target.value);
                        updateCurrent({ defaultModel: e.target.value });
                      }}
                      placeholder="输入或搜索模型 ID"
                      className={`${INPUT_CLASS} ${models.length > 0 ? 'pr-8' : ''}`}
                    />
                    {models.length > 0 && (
                      <button
                        type="button"
                        onClick={() => {
                          const next = !modelListOpen;
                          setModelListOpen(next);
                          if (next) {
                            setModelQuery('');
                            window.setTimeout(() => modelSearchRef.current?.focus(), 0);
                          }
                        }}
                        title={modelListOpen ? '收起模型列表' : '展开并搜索模型'}
                        aria-expanded={modelListOpen}
                        className="absolute right-1 top-1/2 -translate-y-1/2 p-1 rounded text-slate-500 hover:text-black hover:bg-slate-100 cursor-pointer"
                      >
                        <ChevronDown
                          className={`w-3.5 h-3.5 transition-transform ${
                            modelListOpen ? 'rotate-180' : ''
                          }`}
                        />
                      </button>
                    )}
                  </div>

                  {fetchError && (
                    <div className="px-2 py-1 rounded-md bg-rose-50 border border-rose-200 text-[11.5px] text-rose-800 break-words">
                      {fetchError}
                    </div>
                  )}

                  {modelListOpen && models.length > 0 && (
                    <div className="rounded-md border border-blue-300 bg-white overflow-hidden shadow-xs">
                      <div className="px-2 py-1.5 border-b border-slate-100 flex items-center gap-1.5 bg-slate-50/70">
                        <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                        <input
                          ref={modelSearchRef}
                          type="text"
                          value={modelQuery}
                          onChange={(e) => setModelQuery(e.target.value)}
                          placeholder={`搜索 ${models.length} 个模型…`}
                          className="flex-1 min-w-0 bg-transparent text-[12px] text-black placeholder:text-slate-400 focus:outline-none"
                        />
                        {modelQuery && (
                          <button
                            type="button"
                            onClick={() => setModelQuery('')}
                            title="清空搜索"
                            className="p-0.5 rounded text-slate-400 hover:text-black cursor-pointer"
                          >
                            <X className="w-3 h-3" />
                          </button>
                        )}
                      </div>
                      <div className="max-h-[168px] overflow-y-auto p-1 space-y-0.5">
                        {filteredModels.length === 0 ? (
                          <div className="py-3 text-center text-[12px] text-slate-400">
                            未找到匹配模型
                          </div>
                        ) : (
                          filteredModels.map((m) => {
                            const selected = m.id === activeModel;
                            return (
                              <button
                                key={m.id}
                                type="button"
                                title={
                                  m.displayName && m.displayName !== m.id
                                    ? `${m.id} — ${m.displayName}`
                                    : m.id
                                }
                                onClick={() => handleSelectModel(m.id)}
                                className={`w-full px-2 py-1 rounded flex items-center justify-between gap-2 text-left text-[12px] cursor-pointer transition-colors ${
                                  selected
                                    ? 'bg-blue-50 text-black font-medium'
                                    : 'text-black hover:bg-slate-100'
                                }`}
                              >
                                <span className="truncate">{m.id}</span>
                                {selected && <Check className="w-3.5 h-3.5 text-blue-600 shrink-0" />}
                              </button>
                            );
                          })
                        )}
                      </div>
                    </div>
                  )}
                </div>

                {/* Thinking & Web Search placed directly below Default Model */}
                <div className="grid grid-cols-2 gap-2 items-end pt-0.5">
                  <div className="space-y-1 min-w-0">
                    <label className={LABEL_CLASS}>
                      思考深度
                      {thinkingCap.hint && <FieldHint text={thinkingCap.hint} />}
                    </label>
                    <select
                      value={thinkingLevel}
                      disabled={!thinkingCap.supported}
                      onChange={(e) => setThinkingLevel(e.target.value as ThinkingLevel)}
                      className={`${INPUT_CLASS} disabled:bg-slate-100 disabled:text-slate-500`}
                    >
                      {thinkingCap.levels.map((lvl) => (
                        <option key={lvl} value={lvl}>
                          {THINKING_LEVEL_LABELS[lvl]}
                        </option>
                      ))}
                    </select>
                  </div>
                  <label
                    title="允许模型调用联网搜索（Gemini / Tavily / Exa / DuckDuckGo 免 Key）与网页正文抓取"
                    className="h-[32px] flex items-center gap-1.5 px-2.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 cursor-pointer"
                  >
                    <input
                      type="checkbox"
                      checked={enableWebSearch}
                      onChange={(e) => setEnableWebSearch(e.target.checked)}
                      className="rounded border-slate-300 text-blue-600 shrink-0"
                    />
                    <span className="text-[12.5px] text-black truncate">联网搜索与抓取</span>
                  </label>
                </div>
              </div>
            )}
          </section>

          {/* Group 2: Standalone Network Configuration */}
          <section className="space-y-1.5">
            <div className="px-0.5 text-[11.5px] font-semibold text-slate-500">网络</div>
            <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-2">
              <div className="space-y-1">
                <label className={LABEL_CLASS}>
                  网络代理
                  <FieldHint text="可选，例如 http://127.0.0.1:7890；留空则直连并自动读取系统 HTTPS_PROXY" />
                </label>
                <input
                  type="text"
                  value={proxyUrl}
                  onChange={(e) => setProxyUrl(e.target.value)}
                  placeholder="留空直连（可选）"
                  className={INPUT_CLASS}
                />
              </div>
              <div className="grid grid-cols-1 min-[400px]:grid-cols-2 gap-2">
                <div className="space-y-1 min-w-0">
                  <label className={LABEL_CLASS}>
                    联网检索引擎
                    <FieldHint text="自动模式优先 Gemini，否则用 Tavily/Exa（若填 Key），最后免 Key DuckDuckGo 兜底" />
                  </label>
                  <select
                    value={webSearchBackend}
                    onChange={(e) => setWebSearchBackend(e.target.value as WebSearchBackend)}
                    className={INPUT_CLASS}
                  >
                    <option value="auto">自动（推荐）</option>
                    <option value="gemini">Gemini Grounding</option>
                    <option value="tavily">Tavily API</option>
                    <option value="exa">Exa API</option>
                    <option value="duckduckgo">DuckDuckGo（免 Key）</option>
                  </select>
                </div>
                <div className="space-y-1 min-w-0">
                  <label className={LABEL_CLASS}>
                    搜索 API Key
                    <FieldHint text="仅选择 Tavily / Exa 时必填；留空保持不变" />
                  </label>
                  <input
                    type="password"
                    value={webSearchApiKeyInput}
                    onChange={(e) => setWebSearchApiKeyInput(e.target.value)}
                    placeholder={
                      config.hasWebSearchApiKey
                        ? `已保存 ${config.webSearchApiKeyMasked || '••••'}`
                        : 'Tavily / Exa Key（可选）'
                    }
                    title={
                      config.hasWebSearchApiKey
                        ? `已保存 ${config.webSearchApiKeyMasked || '••••'}`
                        : 'Tavily / Exa Key（可选）'
                    }
                    className={INPUT_CLASS}
                  />
                </div>
              </div>
            </div>
          </section>

          {/* Group 3: Response Style */}
          <section className="space-y-1.5">
            <div className="flex items-center gap-1 px-0.5">
              <span className="text-[11.5px] font-semibold text-slate-500">回答风格</span>
              <FieldHint text="可选，设置 AI 的回复方式与语言习惯。例如：默认简洁回答、言简意赅、结论先行、数字保留两位小数" />
            </div>
            <textarea
              ref={promptRef}
              rows={2}
              value={customSystemPrompt}
              onChange={(e) => setCustomSystemPrompt(e.target.value)}
              placeholder="例如：默认简洁回答，结论先行，不要啰嗦…"
              className={`block ${INPUT_CLASS} resize-none overflow-y-hidden min-h-[52px]`}
            />
          </section>

          {/* Group 5: Brand & Document Guidelines */}
          <section className="space-y-1.5">
            <div className="flex items-center justify-between gap-2 px-0.5">
              <div className="flex items-center gap-1 min-w-0">
                <span className="text-[11.5px] font-semibold text-slate-500">品牌与文档规范</span>
                <FieldHint text="仅在总开关与条目同时启用时生效，并自动按当前应用（通用 / Word / Excel / PPT / PDF）过滤注入；临时处理外部文档时可一键关闭" />
              </div>
              <button
                type="button"
                role="switch"
                aria-checked={brandRulesEnabled}
                aria-label="启用品牌与文档规范"
                onClick={() => setBrandRulesEnabled((prev) => !prev)}
                className="inline-flex items-center gap-1.5 shrink-0 cursor-pointer"
              >
                <span
                  className={`text-[11px] font-medium ${
                    brandRulesEnabled ? 'text-blue-700' : 'text-slate-400'
                  }`}
                >
                  {brandRulesEnabled ? '已启用' : '已关闭'}
                </span>
                <span
                  className={`relative inline-flex h-4 w-7 items-center rounded-full transition-colors ${
                    brandRulesEnabled ? 'bg-blue-600' : 'bg-slate-300'
                  }`}
                >
                  <span
                    className={`inline-block h-3 w-3 rounded-full bg-white shadow transition-transform ${
                      brandRulesEnabled ? 'translate-x-3.5' : 'translate-x-0.5'
                    }`}
                  />
                </span>
              </button>
            </div>
            <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-2">
              {!brandRulesEnabled && brandRules.length > 0 && (
                <div className="text-[11px] text-slate-500 px-0.5">
                  总开关已关闭，以下规范暂不会注入对话。
                </div>
              )}

              {brandRules.length > 0 && (
                <>
                  <div className="flex flex-wrap gap-1">
                    {(['all', ...BRAND_RULE_CATEGORIES] as const).map((cat) => {
                      const count =
                        cat === 'all'
                          ? brandRules.length
                          : brandRules.filter((r) => r.category === cat).length;
                      const active = brandRuleFilter === cat;
                      const label = cat === 'all' ? '全部' : BRAND_RULE_CATEGORY_LABELS[cat];
                      return (
                        <button
                          key={cat}
                          type="button"
                          onClick={() => {
                            setBrandRuleFilter(cat);
                            if (cat !== 'all') setNewBrandRuleCategory(cat);
                          }}
                          className={`px-2 py-0.5 rounded-full text-[11px] border transition-colors cursor-pointer ${
                            active
                              ? 'bg-blue-600 text-white border-blue-600 font-medium'
                              : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-100'
                          }`}
                        >
                          {label}
                          {count > 0 ? ` ${count}` : ''}
                        </button>
                      );
                    })}
                  </div>

                  <div
                    className={`space-y-1.5 max-h-48 overflow-y-auto ${
                      brandRulesEnabled ? '' : 'opacity-60'
                    }`}
                  >
                    {filteredBrandRules.length === 0 ? (
                      <div className="text-[11.5px] text-slate-400 text-center py-2">
                        当前「
                        {brandRuleFilter === 'all'
                          ? '全部'
                          : BRAND_RULE_CATEGORY_LABELS[brandRuleFilter]}
                        」分类下暂无规范条目
                      </div>
                    ) : (
                      filteredBrandRules.map((rule) => (
                        <div
                          key={rule.id}
                          className="flex items-start gap-2 rounded-md bg-white border border-slate-200 px-2 py-1.5 text-[12px]"
                        >
                          <input
                            type="checkbox"
                            checked={rule.enabled}
                            onChange={(e) => handleToggleBrandRule(rule.id, e.target.checked)}
                            aria-label={`启用规范：${rule.text.slice(0, 20)}`}
                            className="mt-0.5 rounded border-slate-300 text-blue-600 shrink-0 cursor-pointer"
                          />
                          <div className="min-w-0 flex-1 space-y-1">
                            <div
                              className={`text-[12px] leading-[17px] whitespace-pre-wrap break-words ${
                                rule.enabled ? 'text-black' : 'text-slate-400 line-through'
                              }`}
                            >
                              {rule.text}
                            </div>
                            <select
                              value={rule.category}
                              onChange={(e) =>
                                handleChangeBrandRuleCategory(
                                  rule.id,
                                  e.target.value as BrandRuleCategory,
                                )
                              }
                              aria-label="修改规范分类"
                              className={`rounded border px-1.5 py-px text-[10.5px] font-medium focus:outline-none focus:border-blue-500 cursor-pointer ${
                                BRAND_RULE_BADGE_CLASS[rule.category]
                              }`}
                            >
                              {BRAND_RULE_CATEGORIES.map((cat) => (
                                <option key={cat} value={cat}>
                                  {BRAND_RULE_CATEGORY_LABELS[cat]}
                                </option>
                              ))}
                            </select>
                          </div>
                          <button
                            type="button"
                            onClick={() => handleDeleteBrandRule(rule.id)}
                            title="删除规范"
                            aria-label="删除规范"
                            className="p-0.5 text-slate-400 hover:text-rose-700 cursor-pointer shrink-0"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      ))
                    )}
                  </div>
                </>
              )}

              {showBrandRuleAddForm ? (
                <div className="space-y-1.5">
                  <textarea
                    ref={brandRuleInputRef}
                    rows={2}
                    value={newBrandRuleText}
                    onChange={(e) => setNewBrandRuleText(e.target.value)}
                    placeholder="例如：主色 #1E3A8A，正文微软雅黑 11pt；合同必须约定 30 日内违约整改期…"
                    className={`block ${INPUT_CLASS} resize-none overflow-y-hidden min-h-[44px]`}
                  />
                  <div className="flex items-center justify-between gap-2">
                    <label className="inline-flex items-center gap-1.5 text-[11.5px] text-slate-600 shrink-0">
                      <span>适用范围</span>
                      <select
                        value={newBrandRuleCategory}
                        onChange={(e) =>
                          setNewBrandRuleCategory(e.target.value as BrandRuleCategory)
                        }
                        aria-label="适用范围"
                        className="rounded-md border border-slate-300 bg-white px-2 py-1 text-[12px] text-black focus:outline-none focus:border-blue-500 shrink-0 cursor-pointer"
                      >
                        {BRAND_RULE_CATEGORIES.map((cat) => (
                          <option key={cat} value={cat}>
                            {BRAND_RULE_CATEGORY_LABELS[cat]}
                          </option>
                        ))}
                      </select>
                    </label>
                    <div className="flex items-center gap-2 shrink-0">
                      <button
                        type="button"
                        onClick={() => {
                          setNewBrandRuleText('');
                          setShowBrandRuleAddForm(false);
                        }}
                        className="text-[12px] text-slate-500 hover:text-black cursor-pointer"
                      >
                        取消
                      </button>
                      <button
                        type="button"
                        onClick={handleAddBrandRule}
                        disabled={!newBrandRuleText.trim()}
                        className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-300 bg-white hover:bg-slate-100 text-[12px] font-medium text-black cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
                      >
                        <Plus className="w-3.5 h-3.5" />
                        添加到规范列表
                      </button>
                    </div>
                  </div>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => setShowBrandRuleAddForm(true)}
                  className="inline-flex items-center gap-1 text-[12px] text-blue-700 hover:underline font-medium cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  添加规范
                </button>
              )}
            </div>
          </section>

          {/* Group 6: Custom Skills */}
          <section className="space-y-1.5">
            <div className="flex items-center gap-1 px-0.5">
              <span className="text-[11.5px] font-semibold text-slate-500">自定义技能（/ 快捷命令）</span>
              <FieldHint text="保存常用提示词模板，在输入框键入 / 或点击魔法棒图标即可一键调用" />
            </div>
            <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-2">
              {customSkills.length > 0 && (
                <div className="space-y-1 max-h-36 overflow-y-auto">
                  {customSkills.map((sk) => (
                    <div
                      key={sk.id}
                      className="flex items-start justify-between gap-2 rounded-md bg-white border border-slate-200 px-2 py-1.5 text-[12px]"
                    >
                      <div className="min-w-0 flex-1">
                        <div className="flex items-center gap-1.5">
                          <span className="font-medium text-black truncate">{sk.name}</span>
                          <span className="px-1 py-px rounded bg-slate-100 text-[10.5px] text-slate-600 shrink-0">
                            {sk.host}
                          </span>
                        </div>
                        <div className="text-[11.5px] text-slate-500 truncate mt-0.5">
                          {sk.prompt}
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() =>
                          setCustomSkills((prev) => prev.filter((item) => item.id !== sk.id))
                        }
                        title="删除技能"
                        className="p-0.5 text-slate-400 hover:text-rose-700 cursor-pointer shrink-0"
                      >
                        <Trash2 className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  ))}
                </div>
              )}
              {showSkillAddForm ? (
                <div className="space-y-1.5">
                  <div className="flex gap-1.5">
                    <input
                      ref={newSkillNameRef}
                      type="text"
                      value={newSkillName}
                      onChange={(e) => setNewSkillName(e.target.value)}
                      placeholder="技能名称（如 周报润色）"
                      className={`${INPUT_CLASS} flex-1 min-w-0`}
                    />
                    <select
                      value={newSkillHost}
                      onChange={(e) =>
                        setNewSkillHost(e.target.value as OfficeHostType | 'common')
                      }
                      className="rounded-md border border-slate-300 bg-white px-2 py-1 text-[12px] text-black focus:outline-none focus:border-blue-500 shrink-0"
                    >
                      <option value="common">通用</option>
                      <option value="word">Word</option>
                      <option value="excel">Excel</option>
                      <option value="powerpoint">PPT</option>
                      <option value="pdf">PDF</option>
                    </select>
                  </div>
                  <textarea
                    ref={newSkillPromptRef}
                    rows={2}
                    value={newSkillPrompt}
                    onChange={(e) => setNewSkillPrompt(e.target.value)}
                    placeholder="输入指令…"
                    className={`block ${INPUT_CLASS} resize-none overflow-y-hidden min-h-[44px]`}
                  />
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={handleAddCustomSkill}
                      disabled={!newSkillName.trim() || !newSkillPrompt.trim()}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-300 bg-white hover:bg-slate-100 text-[12px] font-medium text-black cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      添加到技能列表
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setNewSkillName('');
                        setNewSkillPrompt('');
                        setShowSkillAddForm(false);
                      }}
                      className="text-[12px] text-slate-500 hover:text-black cursor-pointer"
                    >
                      取消
                    </button>
                  </div>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => setShowSkillAddForm(true)}
                  className="inline-flex items-center gap-1 text-[12px] text-blue-700 hover:underline font-medium cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  添加技能
                </button>
              )}
            </div>
          </section>

          {/* Group 7: Extensions (Local Python Execution & MCP Servers) */}
          <section className="space-y-1.5">
            <div className="flex items-center gap-1 px-0.5">
              <span className="text-[11.5px] font-semibold text-slate-500">
                扩展能力（本机 Python 执行 & MCP 服务）
              </span>
              <FieldHint text="python_exec 与 mcp__* 工具在「确认」模式下均需您批准后才会执行，默认关闭本机 Python 执行" />
            </div>

            <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-2.5">
              {/* Local Python Execution */}
              <div className="space-y-1.5">
                <div className="flex items-center justify-between gap-2">
                  <label className="flex items-center gap-1.5 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={enablePythonSandbox}
                      onChange={(e) => setEnablePythonSandbox(e.target.checked)}
                      className="rounded border-slate-300 text-blue-600 shrink-0"
                    />
                    <span
                      title="启用本机 Python 执行（python_exec）：在临时目录中以当前系统用户权限运行，无操作系统级文件/网络隔离"
                      className="text-[12.5px] font-medium text-black whitespace-nowrap"
                    >
                      启用本机 Python 执行
                    </span>
                  </label>
                  <button
                    type="button"
                    onClick={() => void handleProbePython()}
                    disabled={probingPython}
                    className="inline-flex items-center gap-1 text-[11.5px] text-blue-700 hover:underline font-medium cursor-pointer disabled:opacity-50 shrink-0"
                  >
                    {probingPython ? (
                      <Loader2 className="w-3 h-3 animate-spin" />
                    ) : (
                      <RefreshCw className="w-3 h-3" />
                    )}
                    探测环境
                  </button>
                </div>
                <div className="text-[11px] text-amber-800 bg-amber-50 border border-amber-200 rounded px-2 py-1 leading-snug">
                  权限提示：在临时目录调用本机 Python（已过滤 API Key 等敏感环境变量并限制超时/输出），但<strong>无操作系统级文件与网络隔离</strong>，处理不可信内容前请谨慎批准。
                </div>

                <input
                  type="text"
                  value={pythonPath}
                  onChange={(e) => setPythonPath(e.target.value)}
                  placeholder="Python 路径（留空自动探测）"
                  title="可选 Python 解释器路径，留空自动使用系统 python / python3"
                  className={INPUT_CLASS}
                />

                {pythonStatus && (
                  pythonStatus.ok ? (
                    <div className="rounded-md border border-emerald-200 bg-emerald-50/70 overflow-hidden text-[11.5px]">
                      <button
                        type="button"
                        onClick={() => setPythonPackagesExpanded((prev) => !prev)}
                        aria-expanded={pythonPackagesExpanded}
                        className="w-full flex items-center justify-between gap-2 px-2 py-1 font-medium text-emerald-900 hover:bg-emerald-100/60 cursor-pointer"
                      >
                        <span className="truncate">
                          已检测 Python {pythonStatus.version || ''}（{pythonStatus.executable}）
                        </span>
                        <ChevronDown
                          className={`w-3.5 h-3.5 text-emerald-700 shrink-0 transition-transform ${
                            pythonPackagesExpanded ? '' : '-rotate-90'
                          }`}
                        />
                      </button>
                      {pythonPackagesExpanded && (
                        <div className="border-t border-emerald-200/70 px-2 py-1.5 flex flex-wrap gap-1 bg-white/70">
                          {Object.entries(pythonStatus.packages).map(([pkg, installed]) => (
                            <span
                              key={pkg}
                              className={`px-1.5 py-px rounded text-[10.5px] border ${
                                installed
                                  ? 'bg-white border-emerald-300 text-emerald-800'
                                  : 'bg-slate-100 border-slate-200 text-slate-400 line-through'
                              }`}
                            >
                              {pkg}
                            </span>
                          ))}
                        </div>
                      )}
                    </div>
                  ) : (
                    <div className="rounded-md border border-rose-200 bg-rose-50 px-2 py-1.5 text-[11.5px] text-rose-800 break-words">
                      {pythonStatus.error || '无法探测 Python'}
                    </div>
                  )
                )}
              </div>

              <div className="border-t border-slate-200 pt-2.5 space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <span className={LABEL_CLASS}>
                    MCP 外部工具服务
                    <FieldHint text="支持本地 stdio 进程与 Streamable HTTP 服务；启用的服务工具将自动暴露给代理" />
                  </span>
                  <button
                    type="button"
                    onClick={() => void handleTestMcpConnections()}
                    disabled={testingMcp}
                    title="保存当前设置并探测已启用 MCP 服务的可用工具"
                    className="inline-flex items-center gap-1 text-[11.5px] text-blue-700 hover:underline font-medium cursor-pointer disabled:opacity-50 shrink-0"
                  >
                    {testingMcp ? (
                      <Loader2 className="w-3 h-3 animate-spin" />
                    ) : (
                      <RefreshCw className="w-3 h-3" />
                    )}
                    保存并测试连接
                  </button>
                </div>

                {mcpServers.length > 0 && (
                  <div className="space-y-1.5 max-h-80 overflow-y-auto overflow-x-hidden">
                    {mcpServers.map((srv) => {
                      const kvMap = (srv.transport === 'http' ? srv.headers : srv.env) || {};
                      const kvEntries = Object.entries(kvMap);
                      const isEditing = editingMcpId === srv.id;
                      const isEditingConfig = editingMcpConfigId === srv.id;
                      const kvLabel = srv.transport === 'http' ? '请求头' : '环境变量';
                      const fullTarget =
                        srv.transport === 'http'
                          ? srv.url || ''
                          : [srv.command, ...((srv.args || []).map((a) => (/[\s"']/.test(a) ? `"${a}"` : a)))].filter(Boolean).join(' ');
                      const serverTools = mcpTestState?.toolsByServer[srv.id] || [];
                      const serverError = mcpTestState?.errorsByServer[srv.id];
                      const wasTested = Boolean(mcpTestState?.testedServerIds.includes(srv.id));
                      const toolsExpanded = Boolean(expandedMcpTools[srv.id]);
                      return (
                        <div
                          key={srv.id}
                          className="rounded-md bg-white border border-slate-200 px-2 py-1.5 text-[12px] space-y-1.5 min-w-0 overflow-hidden"
                        >
                          <div className="flex items-start justify-between gap-2 min-w-0">
                            <label className="flex items-start gap-1.5 min-w-0 flex-1 cursor-pointer">
                              <input
                                type="checkbox"
                                checked={srv.enabled}
                                onChange={(e) =>
                                  setMcpServers((prev) =>
                                    prev.map((item) =>
                                      item.id === srv.id
                                        ? { ...item, enabled: e.target.checked }
                                        : item,
                                    ),
                                  )
                                }
                                className="mt-0.5 rounded border-slate-300 text-blue-600 shrink-0"
                              />
                              <div className="min-w-0 flex-1">
                                <div className="flex items-center gap-1.5 flex-wrap">
                                  <span className="font-medium text-black truncate">{srv.name}</span>
                                  <span className="px-1 py-px rounded bg-slate-100 text-[10.5px] text-slate-600 shrink-0">
                                    {srv.transport}
                                  </span>
                                  {srv.timeoutSeconds && (
                                    <span className="px-1 py-px rounded bg-slate-100 text-[10px] text-slate-500 shrink-0">
                                      {srv.timeoutSeconds}s
                                    </span>
                                  )}
                                  {kvEntries.length > 0 && (
                                    <span className="px-1 py-px rounded bg-emerald-50 border border-emerald-200 text-[10px] text-emerald-700 shrink-0">
                                      {kvEntries.length} 个{kvLabel}
                                    </span>
                                  )}
                                </div>
                                <div
                                  className="text-[11px] text-slate-500 truncate mt-0.5 font-mono"
                                  title={fullTarget}
                                >
                                  {fullTarget}
                                </div>
                              </div>
                            </label>
                            <div className="flex items-center gap-0.5 shrink-0">
                              <button
                                type="button"
                                onClick={() => handleOpenMcpConfigEdit(srv)}
                                title="编辑服务配置"
                                aria-label="编辑服务配置"
                                className={`p-0.5 rounded cursor-pointer ${
                                  isEditingConfig
                                    ? 'text-blue-700 bg-blue-50'
                                    : 'text-slate-400 hover:text-blue-700'
                                }`}
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => {
                                  setMcpKvError(null);
                                  setEditingMcpConfigId(null);
                                  if (isEditing) {
                                    setEditingMcpId(null);
                                  } else {
                                    setEditingMcpId(srv.id);
                                    setMcpKvKey(srv.transport === 'http' ? 'Authorization' : '');
                                    setMcpKvVal('');
                                  }
                                }}
                                title={`配置${kvLabel}（如 Bearer Token）`}
                                className={`p-0.5 rounded cursor-pointer ${
                                  isEditing
                                    ? 'text-blue-700 bg-blue-50'
                                    : 'text-slate-400 hover:text-blue-700'
                                }`}
                              >
                                <KeyRound className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => {
                                  const next = mcpServers.filter((item) => item.id !== srv.id);
                                  setMcpServers(next);
                                  if (isEditing) setEditingMcpId(null);
                                  if (isEditingConfig) setEditingMcpConfigId(null);
                                  setMcpKvError(null);
                                  setMcpTestState(null);
                                  setExpandedMcpTools((prev) => {
                                    const copy = { ...prev };
                                    delete copy[srv.id];
                                    return copy;
                                  });
                                }}
                                title="删除 MCP 服务"
                                className="p-0.5 text-slate-400 hover:text-rose-700 cursor-pointer"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </div>

                          {isEditingConfig && (
                            <div className="border-t border-slate-100 pt-1.5 space-y-1.5 min-w-0">
                              <div className="flex gap-1.5">
                                <input
                                  type="text"
                                  value={editMcpName}
                                  onChange={(e) => setEditMcpName(e.target.value)}
                                  placeholder="服务名称"
                                  className={`${INPUT_CLASS} flex-1 min-w-0 py-1 text-[12px]`}
                                />
                                <select
                                  value={editMcpTransport}
                                  onChange={(e) =>
                                    setEditMcpTransport(e.target.value as McpServerTransport)
                                  }
                                  className="rounded-md border border-slate-300 bg-white px-2 py-1 text-[12px] text-black focus:outline-none focus:border-blue-500 shrink-0"
                                >
                                  <option value="stdio">stdio</option>
                                  <option value="http">http</option>
                                </select>
                              </div>
                              {editMcpTransport === 'stdio' ? (
                                <div className="space-y-1.5">
                                  <input
                                    type="text"
                                    value={editMcpCommand}
                                    onChange={(e) => setEditMcpCommand(e.target.value)}
                                    placeholder="命令（如 npx 或 exe 绝对路径）"
                                    className={`${INPUT_CLASS} font-mono text-[11.5px] py-1`}
                                  />
                                  <textarea
                                    rows={2}
                                    value={editMcpArgs}
                                    onChange={(e) => setEditMcpArgs(e.target.value)}
                                    placeholder="参数（空格分隔，含空格请用引号包裹）"
                                    className={`block ${INPUT_CLASS} font-mono text-[11.5px] py-1 resize-y min-h-[44px]`}
                                  />
                                </div>
                              ) : (
                                <input
                                  type="text"
                                  value={editMcpUrl}
                                  onChange={(e) => setEditMcpUrl(e.target.value)}
                                  placeholder="http://127.0.0.1:8080/mcp"
                                  className={`${INPUT_CLASS} font-mono text-[11.5px] py-1`}
                                />
                              )}
                              <div className="flex items-center justify-between gap-2 flex-wrap">
                                <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600 shrink-0">
                                  <span>超时(秒)</span>
                                  <input
                                    type="number"
                                    min={5}
                                    max={600}
                                    value={editMcpTimeout}
                                    onChange={(e) => setEditMcpTimeout(e.target.value)}
                                    placeholder="默认"
                                    className="w-16 rounded-md border border-slate-300 bg-white px-2 py-0.5 text-[11.5px] text-black placeholder:text-slate-400 focus:outline-none focus:border-blue-500"
                                  />
                                </label>
                                <div className="flex items-center gap-2 shrink-0">
                                  <button
                                    type="button"
                                    onClick={() => setEditingMcpConfigId(null)}
                                    className="text-[11.5px] text-slate-500 hover:text-black cursor-pointer"
                                  >
                                    取消
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleSaveMcpConfigEdit(srv.id)}
                                    disabled={
                                      !editMcpName.trim() ||
                                      (editMcpTransport === 'stdio'
                                        ? !editMcpCommand.trim()
                                        : !editMcpUrl.trim())
                                    }
                                    className="px-2.5 py-0.5 rounded-md border border-slate-300 bg-slate-50 hover:bg-slate-100 text-[11.5px] font-medium text-black cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
                                  >
                                    确定
                                  </button>
                                </div>
                              </div>
                            </div>
                          )}

                          {(serverError || serverTools.length > 0 || wasTested) && (
                            <div className="border-t border-slate-100 pt-1.5 space-y-1 min-w-0">
                              {serverError && (
                                <div className="rounded border border-rose-200 bg-rose-50 px-2 py-1 text-[11px] text-rose-800 break-words">
                                  {serverError}
                                </div>
                              )}
                              {serverTools.length > 0 ? (
                                <div className="rounded border border-emerald-200 bg-emerald-50/70 overflow-hidden">
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setExpandedMcpTools((prev) => ({
                                        ...prev,
                                        [srv.id]: !prev[srv.id],
                                      }))
                                    }
                                    aria-expanded={toolsExpanded}
                                    className="w-full flex items-center justify-between gap-2 px-2 py-1 text-[11px] font-medium text-emerald-900 hover:bg-emerald-100/60 cursor-pointer"
                                  >
                                    <span>已发现 {serverTools.length} 个工具</span>
                                    <ChevronDown
                                      className={`w-3.5 h-3.5 text-emerald-700 shrink-0 transition-transform ${
                                        toolsExpanded ? '' : '-rotate-90'
                                      }`}
                                    />
                                  </button>
                                  {toolsExpanded && (
                                    <div className="border-t border-emerald-200/70 px-2 py-1.5 flex flex-wrap gap-1 max-h-36 overflow-y-auto bg-white/70">
                                      {serverTools.map((tool) => (
                                        <span
                                          key={tool.qualifiedName}
                                          title={tool.description || tool.qualifiedName}
                                          className="px-1.5 py-px rounded border border-emerald-200 bg-white font-mono text-[10.5px] text-slate-700 break-all"
                                        >
                                          {tool.name}
                                        </span>
                                      ))}
                                    </div>
                                  )}
                                </div>
                              ) : (
                                wasTested &&
                                !serverError && (
                                  <div className="rounded border border-slate-200 bg-slate-50 px-2 py-1 text-[11px] text-slate-500">
                                    已连接（0 个工具）
                                  </div>
                                )
                              )}
                            </div>
                          )}

                          {isEditing && (
                            <div className="border-t border-slate-100 pt-1.5 space-y-1.5 min-w-0">
                              {kvEntries.length > 0 && (
                                <div className="space-y-1">
                                  {kvEntries.map(([k]) => (
                                    <div
                                      key={k}
                                      className="flex items-center justify-between gap-2 rounded bg-slate-50 px-1.5 py-0.5 text-[11px] min-w-0"
                                    >
                                      <span
                                        className="font-mono text-slate-700 truncate min-w-0 flex-1"
                                        title={k}
                                      >
                                        {k}: <span className="text-emerald-700">已保存</span>
                                      </span>
                                      <button
                                        type="button"
                                        onClick={() => handleRemoveMcpKv(srv.id, srv.transport, k)}
                                        title={`删除 ${k}`}
                                        className="text-slate-400 hover:text-rose-700 cursor-pointer shrink-0"
                                      >
                                        <X className="w-3 h-3" />
                                      </button>
                                    </div>
                                  ))}
                                </div>
                              )}
                              <div className="space-y-1.5">
                                <input
                                  type="text"
                                  value={mcpKvKey}
                                  onChange={(e) => {
                                    setMcpKvError(null);
                                    setMcpKvKey(e.target.value);
                                  }}
                                  placeholder={
                                    srv.transport === 'http'
                                      ? 'Header 名（如 Authorization）'
                                      : '变量名（如 API_KEY）'
                                  }
                                  className={`${INPUT_CLASS} font-mono text-[11.5px] py-1`}
                                />
                                <div className="flex gap-1.5 min-w-0">
                                  <input
                                    type="password"
                                    value={mcpKvVal}
                                    onChange={(e) => {
                                      setMcpKvError(null);
                                      setMcpKvVal(e.target.value);
                                    }}
                                    placeholder={
                                      srv.transport === 'http'
                                        ? '值（如 Bearer YOUR_API_KEY）'
                                        : '变量值'
                                    }
                                    className="flex-1 min-w-0 rounded-md border border-slate-300 bg-white px-2.5 py-1 text-[11.5px] leading-[18px] text-black placeholder:text-slate-400 font-mono focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-100"
                                  />
                                  <button
                                    type="button"
                                    onClick={() => handleSaveMcpKv(srv.id, srv.transport)}
                                    disabled={!mcpKvKey.trim() || !mcpKvVal.trim()}
                                    className="px-2.5 py-1 rounded-md border border-slate-300 bg-slate-50 hover:bg-slate-100 text-[11.5px] font-medium text-black cursor-pointer disabled:opacity-40 shrink-0"
                                  >
                                    写入
                                  </button>
                                </div>
                              </div>
                              {mcpKvError && (
                                <div className="px-2 py-1 rounded bg-rose-50 border border-rose-200 text-[11px] text-rose-800 break-words">
                                  {mcpKvError}
                                </div>
                              )}
                              <div className="text-[10.5px] text-slate-500 leading-relaxed">
                                值保存在本机且返回前端时自动脱敏；写入后点击上方「保存并测试连接」即可生效。
                              </div>
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                )}

                {showMcpAddForm ? (
                  <div className="space-y-1.5">
                    <div className="flex gap-1.5">
                      <input
                        type="text"
                        value={newMcpName}
                        onChange={(e) => setNewMcpName(e.target.value)}
                        placeholder="服务名称（如 文件检索）"
                        className={`${INPUT_CLASS} flex-1 min-w-0`}
                      />
                      <select
                        value={newMcpTransport}
                        onChange={(e) => setNewMcpTransport(e.target.value as McpServerTransport)}
                        className="rounded-md border border-slate-300 bg-white px-2 py-1 text-[12px] text-black focus:outline-none focus:border-blue-500 shrink-0"
                      >
                        <option value="stdio">stdio</option>
                        <option value="http">http</option>
                      </select>
                    </div>
                    {newMcpTransport === 'stdio' ? (
                      <div className="grid grid-cols-3 gap-1.5">
                        <input
                          type="text"
                          value={newMcpCommand}
                          onChange={(e) => setNewMcpCommand(e.target.value)}
                          placeholder="命令（如 npx）"
                          className={`${INPUT_CLASS} col-span-1 font-mono`}
                        />
                        <input
                          type="text"
                          value={newMcpArgs}
                          onChange={(e) => setNewMcpArgs(e.target.value)}
                          placeholder="参数（空格分隔，支持引号）"
                          className={`${INPUT_CLASS} col-span-2 font-mono`}
                        />
                      </div>
                    ) : (
                      <div className="space-y-1.5">
                        <input
                          type="text"
                          value={newMcpUrl}
                          onChange={(e) => setNewMcpUrl(e.target.value)}
                          placeholder="http://127.0.0.1:8080/mcp"
                          className={`${INPUT_CLASS} font-mono`}
                        />
                        <input
                          type="password"
                          value={newMcpAuthHeader}
                          onChange={(e) => setNewMcpAuthHeader(e.target.value)}
                          placeholder="可选 Authorization 头（如 Bearer YOUR_API_KEY）"
                          className={`${INPUT_CLASS} font-mono`}
                        />
                      </div>
                    )}
                    <div className="flex items-center justify-between gap-2 flex-wrap">
                      <label className="inline-flex items-center gap-1.5 text-[11px] text-slate-600 shrink-0">
                        <span>超时(秒)</span>
                        <input
                          type="number"
                          min={5}
                          max={600}
                          value={newMcpTimeout}
                          onChange={(e) => setNewMcpTimeout(e.target.value)}
                          placeholder="默认"
                          className="w-16 rounded-md border border-slate-300 bg-white px-2 py-0.5 text-[11.5px] text-black placeholder:text-slate-400 focus:outline-none focus:border-blue-500"
                        />
                      </label>
                      <div className="flex items-center gap-2 shrink-0">
                        <button
                          type="button"
                          onClick={handleAddMcpServer}
                          disabled={
                            !newMcpName.trim() ||
                            (newMcpTransport === 'stdio' ? !newMcpCommand.trim() : !newMcpUrl.trim())
                          }
                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-300 bg-white hover:bg-slate-100 text-[12px] font-medium text-black cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
                        >
                          <Plus className="w-3.5 h-3.5" />
                          添加 MCP 服务
                        </button>
                        <button
                          type="button"
                          onClick={() => {
                            setNewMcpName('');
                            setNewMcpCommand('');
                            setNewMcpArgs('');
                            setNewMcpUrl('');
                            setNewMcpAuthHeader('');
                            setNewMcpTimeout('');
                            setShowMcpAddForm(false);
                          }}
                          className="text-[12px] text-slate-500 hover:text-black cursor-pointer"
                        >
                          取消
                        </button>
                      </div>
                    </div>
                  </div>
                ) : (
                  <button
                    type="button"
                    onClick={() => setShowMcpAddForm(true)}
                    className="inline-flex items-center gap-1 text-[12px] text-blue-700 hover:underline font-medium cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    添加 MCP 服务
                  </button>
                )}

                {mcpTestState?.globalError && (
                  <div className="rounded-md border px-2 py-1.5 text-[11.5px] bg-amber-50 border-amber-200 text-amber-900 break-words">
                    {mcpTestState.globalError}
                  </div>
                )}
              </div>
            </div>
          </section>

          {/* Group 7: Conversation History Storage */}
          <section className="space-y-1.5">
            <div className="px-0.5 text-[11.5px] font-semibold text-slate-500">会话存储</div>
            <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-1">
              <label className={LABEL_CLASS}>
                存储目录
                <FieldHint text="自定义本机历史对话 JSON 文件的保存目录，留空默认 ~/.gemini-office/conversations；支持 ~ 开头，修改后不会删除原目录中的历史文件" />
              </label>
              <div className="relative min-w-0">
                <input
                  type="text"
                  value={chatHistoryDir}
                  onChange={(e) => {
                    setPickFolderError(null);
                    setChatHistoryDir(e.target.value);
                  }}
                  placeholder="默认 ~/.gemini-office/conversations"
                  title={chatHistoryDir || '默认 ~/.gemini-office/conversations'}
                  className={`${INPUT_CLASS} text-[11.5px] pr-8`}
                />
                <button
                  type="button"
                  onClick={() => void handlePickHistoryDir()}
                  disabled={pickingFolder}
                  title="选择文件夹"
                  aria-label="选择会话存储文件夹"
                  className="absolute right-1 top-1/2 -translate-y-1/2 p-1 rounded text-slate-500 hover:text-black hover:bg-slate-100 cursor-pointer disabled:opacity-50"
                >
                  {pickingFolder ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <FolderOpen className="w-3.5 h-3.5" />
                  )}
                </button>
              </div>
              {pickFolderError && (
                <div className="px-2 py-1 rounded-md bg-rose-50 border border-rose-200 text-[11.5px] text-rose-800 break-words">
                  {pickFolderError}
                </div>
              )}
            </div>
          </section>

          {saveError && (
            <div className="px-2.5 py-1.5 rounded-md text-[12px] text-black bg-rose-50 border border-rose-300">
              {saveError}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-3.5 py-2.5 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
          <span
            title="配置仅保存在本机 ~/.gemini-office，不会上传"
            className="text-[11.5px] text-slate-500 cursor-help"
          >
            仅存本机
          </span>
          <div className="flex gap-1.5">
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1 rounded-md border border-slate-300 bg-white text-[12.5px] text-black hover:bg-slate-100 cursor-pointer"
            >
              取消
            </button>
            <button
              type="button"
              onClick={handleSave}
              disabled={!isDirty || saving}
              title={!isDirty && !saving ? '暂无未保存的更改' : undefined}
              className="inline-flex items-center gap-1 px-3.5 py-1 rounded-md bg-blue-600 text-white text-[12.5px] font-medium hover:bg-blue-700 cursor-pointer disabled:bg-slate-200 disabled:text-slate-400 disabled:hover:bg-slate-200 disabled:cursor-not-allowed"
            >
              {saving ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Check className="w-3.5 h-3.5" />
              )}
              保存
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
