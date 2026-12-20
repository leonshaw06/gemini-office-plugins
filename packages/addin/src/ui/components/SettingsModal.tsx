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
  Plus,
  RefreshCw,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import {
  THINKING_LEVEL_LABELS,
  getModelThinkingCapability,
  normalizeThinkingLevelForModel,
  type AppConfigPublic,
  type ModelInfo,
  type ProviderKind,
  type ThinkingLevel,
} from '@gemini-office/shared';
import {
  fetchModels,
  fetchProviderApiKey,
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

const MAX_PROMPT_HEIGHT_PX = 160;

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

function isWordBoundary(text: string, idx: number): boolean {
  if (idx === 0) return true;
  const prev = text[idx - 1];
  return prev === '-' || prev === '_' || prev === '/' || prev === '.' || prev === ' ';
}

function scoreFuzzyToken(text: string, token: string): number | null {
  if (!token) return 0;
  if (text === token) return 1000;

  const subIdx = text.indexOf(token);
  if (subIdx >= 0) {
    let score = 500 - subIdx * 2 - text.length * 0.1;
    if (subIdx === 0) score += 80;
    else if (isWordBoundary(text, subIdx)) score += 40;
    return score;
  }

  let qi = 0;
  let score = 0;
  let streak = 0;
  let lastMatchIdx = -1;

  for (let ti = 0; ti < text.length && qi < token.length; ti++) {
    if (text[ti] === token[qi]) {
      streak = lastMatchIdx === ti - 1 ? streak + 1 : 1;
      score += 10 + (streak - 1) * 12;
      if (isWordBoundary(text, ti)) {
        score += ti === 0 ? 15 : 10;
      }
      if (lastMatchIdx >= 0 && ti - lastMatchIdx > 1) {
        score -= Math.min(8, ti - lastMatchIdx - 1);
      }
      lastMatchIdx = ti;
      qi += 1;
    }
  }

  if (qi < token.length) return null;
  return score - text.length * 0.05;
}

function scoreFuzzyMatch(text: string, query: string): number | null {
  const lowerText = text.toLowerCase();
  const tokens = query.trim().toLowerCase().split(/\s+/).filter(Boolean);
  if (tokens.length === 0) return 0;

  let total = 0;
  for (const token of tokens) {
    const s = scoreFuzzyToken(lowerText, token);
    if (s === null) return null;
    total += s;
  }
  return total;
}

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
  const [customSystemPrompt, setCustomSystemPrompt] = useState<string>(
    config.customSystemPrompt || '',
  );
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

  const filteredModels = useMemo(() => {
    const q = modelQuery.trim();
    if (!q) return models;
    return models
      .map((m, idx) => {
        const idScore = scoreFuzzyMatch(m.id, q);
        const nameScore = m.displayName ? scoreFuzzyMatch(m.displayName, q) : null;
        const best =
          idScore === null
            ? nameScore
            : nameScore === null
              ? idScore
              : Math.max(idScore, nameScore);
        return best === null ? null : { m, score: best, idx };
      })
      .filter((item): item is { m: ModelInfo; score: number; idx: number } => item !== null)
      .sort((a, b) => b.score - a.score || a.idx - b.idx)
      .map((item) => item.m);
  }, [models, modelQuery]);

  const thinkingCap = useMemo(
    () =>
      getModelThinkingCapability(
        current?.kind || 'gemini',
        activeModel || current?.defaultModel || '',
      ),
    [current?.kind, current?.defaultModel, activeModel],
  );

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

  const syncPromptHeight = useCallback(() => {
    const el = promptRef.current;
    if (!el) return;
    el.style.height = 'auto';
    const nextHeight = Math.min(el.scrollHeight, MAX_PROMPT_HEIGHT_PX);
    el.style.height = `${nextHeight}px`;
    el.style.overflowY = el.scrollHeight > MAX_PROMPT_HEIGHT_PX ? 'auto' : 'hidden';
  }, []);

  useLayoutEffect(() => {
    syncPromptHeight();
  }, [customSystemPrompt, syncPromptHeight]);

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
    window.addEventListener('resize', syncPromptHeight);
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('resize', syncPromptHeight);
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [providerMenuOpen, modelListOpen, onClose, syncPromptHeight]);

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

  const persistCurrent = async (): Promise<AppConfigPublic> => {
    const saved = await saveConfig({
      activeProviderId: selectedId,
      activeModel: activeModel.trim() || current?.defaultModel || '',
      proxyUrl: proxyUrl.trim(),
      thinkingLevel,
      enableWebSearch,
      customSystemPrompt,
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
    setSaving(true);
    setSaveError(null);
    try {
      const saved = await persistCurrent();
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
        <div className="flex-1 overflow-y-auto p-3 space-y-3 text-black">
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
                    title="允许模型调用 Google 搜索获取实时信息"
                    className="h-[32px] flex items-center gap-1.5 px-2.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 cursor-pointer"
                  >
                    <input
                      type="checkbox"
                      checked={enableWebSearch}
                      onChange={(e) => setEnableWebSearch(e.target.checked)}
                      className="rounded border-slate-300 text-blue-600 shrink-0"
                    />
                    <span className="text-[12.5px] text-black truncate">Google 联网搜索</span>
                  </label>
                </div>
              </div>
            )}
          </section>

          {/* Group 2: Standalone Network Configuration */}
          <section className="space-y-1.5">
            <div className="px-0.5 text-[11.5px] font-semibold text-slate-500">网络</div>
            <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-1">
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
          </section>

          {/* Group 3: Conversation History Storage */}
          <section className="space-y-1.5">
            <div className="px-0.5 text-[11.5px] font-semibold text-slate-500">会话存储</div>
            <div className="p-2.5 rounded-lg bg-slate-50/80 border border-slate-200 space-y-1">
              <label className={LABEL_CLASS}>
                存储目录
                <FieldHint text="自定义本机历史对话 JSON 文件的保存目录，留空默认 ~/.gemini-office/conversations；支持 ~ 开头，修改后不会删除原目录中的历史文件" />
              </label>
              <div className="relative">
                <input
                  type="text"
                  value={chatHistoryDir}
                  onChange={(e) => {
                    setPickFolderError(null);
                    setChatHistoryDir(e.target.value);
                  }}
                  placeholder="默认 ~/.gemini-office/conversations"
                  className={`${INPUT_CLASS} pr-8`}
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

          {/* Group 4: System Prompt */}
          <section className="space-y-1.5">
            <div className="flex items-center gap-1 px-0.5">
              <span className="text-[11.5px] font-semibold text-slate-500">系统提示词</span>
              <FieldHint text="可选，设置默认办公偏好。例如：默认使用正式商务中文，数字保留两位小数，PPT 标题采用结论先行风格" />
            </div>
            <textarea
              ref={promptRef}
              rows={2}
              value={customSystemPrompt}
              onChange={(e) => setCustomSystemPrompt(e.target.value)}
              placeholder="可选，输入默认风格或偏好…"
              className={`block ${INPUT_CLASS} resize-none overflow-y-hidden min-h-[52px]`}
            />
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
              disabled={saving}
              className="inline-flex items-center gap-1 px-3.5 py-1 rounded-md bg-blue-600 text-white text-[12.5px] font-medium hover:bg-blue-700 cursor-pointer disabled:opacity-50"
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
