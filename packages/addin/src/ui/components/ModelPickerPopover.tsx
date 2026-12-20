import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  Check,
  ChevronDown,
  ChevronRight,
  Cpu,
  Loader2,
  RefreshCw,
  Settings,
} from 'lucide-react';
import {
  getModelThinkingCapability,
  normalizeThinkingLevelForModel,
  type AppConfigPublic,
  type ModelInfo,
  type ProviderKind,
  type ThinkingLevel,
} from '@gemini-office/shared';
import { fetchModels, saveConfig } from '../../core/api';

interface ModelPickerPopoverProps {
  config: AppConfigPublic;
  onConfigUpdated: (next: AppConfigPublic) => void;
  onOpenSettings: () => void;
  placement?: 'down' | 'up';
}

const SHORT_LEVEL_LABELS: Record<ThinkingLevel, string> = {
  off: 'Off',
  minimal: 'Minimal',
  low: 'Low',
  medium: 'Medium',
  high: 'High',
  xhigh: 'Extra High',
};

const MODELS_CACHE_KEY = 'gemini-office:models-cache:v1';

function loadCachedModels(): Record<string, ModelInfo[]> {
  try {
    const raw = localStorage.getItem(MODELS_CACHE_KEY);
    if (!raw) return {};
    return JSON.parse(raw) as Record<string, ModelInfo[]>;
  } catch {
    return {};
  }
}

function saveCachedModels(providerId: string, models: ModelInfo[]) {
  try {
    const map = loadCachedModels();
    map[providerId] = models;
    localStorage.setItem(MODELS_CACHE_KEY, JSON.stringify(map));
  } catch {
    // ignore storage quota errors
  }
}

/** Inline 4-color Google Gemini sparkle SVG matching the desktop app icon */
const GeminiSparkleIcon: React.FC<{ className?: string }> = ({ className = 'w-4 h-4' }) => (
  <svg viewBox="0 0 24 24" className={`${className} shrink-0`} aria-hidden="true">
    <defs>
      <linearGradient id="gem-g1" x1="0%" y1="0%" x2="100%" y2="100%">
        <stop offset="0%" stopColor="#EA4335" />
        <stop offset="35%" stopColor="#FBBC04" />
        <stop offset="65%" stopColor="#34A853" />
        <stop offset="100%" stopColor="#4285F4" />
      </linearGradient>
    </defs>
    <path
      d="M12 1.5C12.9 7.4 16.6 11.1 22.5 12C16.6 12.9 12.9 16.6 12 22.5C11.1 16.6 7.4 12.9 1.5 12C7.4 11.1 11.1 7.4 12 1.5Z"
      fill="url(#gem-g1)"
    />
  </svg>
);

function ProviderModelIcon({
  kind,
  modelId,
  className = 'w-4 h-4',
}: {
  kind: ProviderKind;
  modelId: string;
  className?: string;
}) {
  if (kind === 'gemini' || modelId.toLowerCase().includes('gemini')) {
    return <GeminiSparkleIcon className={className} />;
  }
  return <Cpu className={`${className} text-black shrink-0`} />;
}

export const ModelPickerPopover: React.FC<ModelPickerPopoverProps> = ({
  config,
  onConfigUpdated,
  onOpenSettings,
  placement = 'down',
}) => {
  const [open, setOpen] = useState(false);
  const [popoverTop, setPopoverTop] = useState(50);
  const [browsingProviderId, setBrowsingProviderId] = useState(config.activeProviderId);
  const [expandedModelId, setExpandedModelId] = useState<string | null>(null);
  const [modelsByProvider, setModelsByProvider] = useState<Record<string, ModelInfo[]>>(() =>
    loadCachedModels(),
  );
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const containerRef = useRef<HTMLDivElement | null>(null);

  const activeProvider = useMemo(
    () =>
      config.providers.find((p) => p.id === config.activeProviderId) || config.providers[0],
    [config],
  );

  const browsingProvider = useMemo(
    () =>
      config.providers.find((p) => p.id === browsingProviderId) || activeProvider,
    [config.providers, browsingProviderId, activeProvider],
  );

  const activeModelId = config.activeModel || activeProvider?.defaultModel || '';
  const activeCap = useMemo(
    () =>
      getModelThinkingCapability(activeProvider?.kind || 'gemini', activeModelId),
    [activeProvider?.kind, activeModelId],
  );
  const effectiveActiveLevel = normalizeThinkingLevelForModel(
    activeProvider?.kind || 'gemini',
    activeModelId,
    config.thinkingLevel,
  );

  // Close on click outside
  useEffect(() => {
    if (!open) return;
    const onDocMouseDown = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', onDocMouseDown);
    return () => document.removeEventListener('mousedown', onDocMouseDown);
  }, [open]);

  // Sync browsing provider when opening & auto-fetch once if cache is empty
  const handleToggleOpen = () => {
    if (!open) {
      if (placement === 'down' && containerRef.current) {
        const rect = containerRef.current.getBoundingClientRect();
        setPopoverTop(Math.round(rect.bottom + 6));
      }
      setBrowsingProviderId(config.activeProviderId);
      setExpandedModelId(activeModelId || null);
      setErrorMsg(null);
      setOpen(true);
      const cached = modelsByProvider[config.activeProviderId];
      if ((!cached || cached.length === 0) && activeProvider?.hasApiKey) {
        void handleRefreshModels(config.activeProviderId);
      }
    } else {
      setOpen(false);
    }
  };

  const handleRefreshModels = async (providerId: string) => {
    setLoading(true);
    setErrorMsg(null);
    try {
      const list = await fetchModels(providerId);
      setModelsByProvider((prev) => ({ ...prev, [providerId]: list }));
      saveCachedModels(providerId, list);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : String(err));
    } finally {
      setLoading(false);
    }
  };

  const displayedModels = useMemo(() => {
    if (!browsingProvider) return [];
    const fetched = modelsByProvider[browsingProvider.id] || [];
    const seen = new Set<string>();
    const items: ModelInfo[] = [];

    // Ensure currently active / default model is always pinned at the top if present
    const ensureIds = [
      browsingProvider.id === config.activeProviderId ? activeModelId : '',
      browsingProvider.defaultModel,
    ].filter(Boolean);

    for (const id of ensureIds) {
      if (seen.has(id)) continue;
      seen.add(id);
      const match = fetched.find((m) => m.id === id);
      items.push(
        match || {
          id,
          displayName: id,
          providerKind: browsingProvider.kind,
        },
      );
    }

    for (const m of fetched) {
      if (seen.has(m.id)) continue;
      seen.add(m.id);
      items.push(m);
    }

    return items;
  }, [browsingProvider, modelsByProvider, config.activeProviderId, activeModelId]);

  const applySelection = async (
    providerId: string,
    providerKind: ProviderKind,
    modelId: string,
    level: ThinkingLevel,
  ) => {
    const normalized = normalizeThinkingLevelForModel(providerKind, modelId, level);
    setOpen(false);
    try {
      const saved = await saveConfig({
        activeProviderId: providerId,
        activeModel: modelId,
        thinkingLevel: normalized,
      });
      onConfigUpdated(saved);
    } catch {
      // Keep UI responsive even if persist fails transiently
    }
  };

  return (
    <div ref={containerRef} className="relative min-w-0 max-w-full flex justify-end">
      {/* Trigger Pill */}
      <button
        type="button"
        onClick={handleToggleOpen}
        title={`${activeModelId}${activeCap.supported ? ` · ${SHORT_LEVEL_LABELS[effectiveActiveLevel]}` : ''}`}
        className="max-w-full inline-flex items-center gap-1 px-1.5 py-0.5 rounded-md border border-slate-300 bg-white hover:bg-slate-100 text-black text-[12px] font-medium cursor-pointer transition-colors"
      >
        <span className="inline-flex items-center gap-1 min-w-0">
          <ProviderModelIcon
            kind={activeProvider?.kind || 'gemini'}
            modelId={activeModelId}
            className="w-3.5 h-3.5"
          />
          <span className="truncate">{activeModelId || '选择模型'}</span>
          {activeCap.supported && (
            <span className="shrink-0 text-[11px] leading-tight font-normal px-1 py-px rounded bg-slate-100 border border-slate-300 text-black">
              {SHORT_LEVEL_LABELS[effectiveActiveLevel]}
            </span>
          )}
        </span>
        <ChevronDown
          className={`w-3.5 h-3.5 text-black shrink-0 transition-transform ${
            open ? 'rotate-180' : ''
          }`}
        />
      </button>

      {/* Model + Thinking Effort Popover (full-width safe for narrow sidebars) */}
      {open && browsingProvider && (
        <div
          style={placement === 'down' ? { top: popoverTop } : undefined}
          className={`fixed ${
            placement === 'down' ? 'max-h-[calc(100vh-64px)]' : 'bottom-[58px]'
          } left-2.5 right-2.5 max-w-[390px] mx-auto bg-white rounded-xl border border-slate-300 shadow-2xl z-40 flex flex-col overflow-hidden text-black`}
        >
          {/* Header */}
          <div className="px-3 py-2 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
            <span className="text-[13.5px] font-semibold text-black">模型与思考深度</span>
            <div className="flex items-center gap-1">
              <button
                type="button"
                onClick={() => void handleRefreshModels(browsingProvider.id)}
                disabled={loading}
                title="从 API 刷新可用模型列表"
                className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer disabled:opacity-50"
              >
                {loading ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  <RefreshCw className="w-4 h-4" />
                )}
              </button>
              <button
                type="button"
                onClick={() => {
                  setOpen(false);
                  onOpenSettings();
                }}
                title="管理 API Key 与接口"
                className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer"
              >
                <Settings className="w-4 h-4" />
              </button>
            </div>
          </div>

          {/* Provider tabs when user has multiple providers configured */}
          {config.providers.length > 1 && (
            <div className="px-2 py-1.5 border-b border-slate-200 flex gap-1 overflow-x-auto bg-white">
              {config.providers.map((p) => {
                const selected = p.id === browsingProvider.id;
                const shortName =
                  p.kind === 'gemini'
                    ? 'Gemini'
                    : p.kind === 'anthropic-compatible'
                      ? 'Anthropic'
                      : p.name.slice(0, 10);
                return (
                  <button
                    key={p.id}
                    type="button"
                    onClick={() => {
                      setBrowsingProviderId(p.id);
                      setExpandedModelId(null);
                      setErrorMsg(null);
                      if (!modelsByProvider[p.id]?.length && p.hasApiKey) {
                        void handleRefreshModels(p.id);
                      }
                    }}
                    className={`shrink-0 px-2 py-0.5 rounded-md text-[12.5px] font-medium cursor-pointer border transition-colors ${
                      selected
                        ? 'bg-blue-50 border-blue-400 text-black'
                        : 'bg-white border-slate-200 text-black hover:bg-slate-100'
                    }`}
                  >
                    {shortName}
                  </button>
                );
              })}
            </div>
          )}

          {errorMsg && (
            <div className="mx-2.5 mt-2 px-2.5 py-1.5 rounded-md bg-rose-50 border border-rose-300 text-[12.5px] text-black">
              {errorMsg}
            </div>
          )}

          {/* Model List with Per-Model Thinking Effort Sub-panel */}
          <div className="flex-1 min-h-0 max-h-[min(360px,calc(100vh-140px))] overflow-y-auto p-1.5 space-y-1">
            {displayedModels.length === 0 ? (
              <div className="py-6 text-center text-[13px] text-black">
                点击右上角刷新按钮拉取模型列表
              </div>
            ) : (
              displayedModels.map((m) => {
                const isSelectedModel =
                  browsingProvider.id === config.activeProviderId && m.id === activeModelId;
                const cap = getModelThinkingCapability(browsingProvider.kind, m.id);
                const isExpanded = expandedModelId === m.id;
                const modelCurrentLevel = isSelectedModel
                  ? effectiveActiveLevel
                  : cap.defaultLevel;

                return (
                  <div
                    key={m.id}
                    className={`rounded-lg border transition-colors ${
                      isSelectedModel
                        ? 'border-blue-300 bg-blue-50/50'
                        : 'border-transparent hover:bg-slate-100/80'
                    }`}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        if (!cap.supported) {
                          void applySelection(
                            browsingProvider.id,
                            browsingProvider.kind,
                            m.id,
                            cap.defaultLevel,
                          );
                        } else {
                          setExpandedModelId(isExpanded ? null : m.id);
                        }
                      }}
                      className="w-full px-2.5 py-2 flex items-center justify-between gap-2 text-left cursor-pointer"
                    >
                      <div className="flex items-center gap-2 min-w-0">
                        <ProviderModelIcon kind={browsingProvider.kind} modelId={m.id} />
                        <div className="min-w-0">
                          <div className="text-[13.5px] font-medium text-black truncate">
                            {m.id}
                          </div>
                          {cap.supported && (
                            <div className="text-[12px] text-black opacity-80">
                              Thinking: {SHORT_LEVEL_LABELS[modelCurrentLevel]}
                            </div>
                          )}
                        </div>
                      </div>

                      <div className="flex items-center gap-1 shrink-0">
                        {isSelectedModel && <Check className="w-4 h-4 text-blue-600" />}
                        {cap.supported && (
                          <ChevronRight
                            className={`w-4 h-4 text-black transition-transform ${
                              isExpanded ? 'rotate-90' : ''
                            }`}
                          />
                        )}
                      </div>
                    </button>

                    {/* Thinking Effort Picker (Antigravity-style inline sub-menu for narrow sidebars) */}
                    {cap.supported && isExpanded && (
                      <div className="px-2.5 pb-2.5 pt-1 border-t border-slate-200/80 bg-white/90 rounded-b-lg space-y-1.5">
                        <div className="text-[12px] font-medium text-black">
                          思考深度 (Thinking effort)
                        </div>
                        <div className="flex flex-wrap gap-1.5">
                          {cap.levels.map((lvl) => {
                            const activeChip = isSelectedModel && effectiveActiveLevel === lvl;
                            return (
                              <button
                                key={lvl}
                                type="button"
                                onClick={() =>
                                  void applySelection(
                                    browsingProvider.id,
                                    browsingProvider.kind,
                                    m.id,
                                    lvl,
                                  )
                                }
                                className={`px-2.5 py-1 rounded-md text-[12.5px] font-medium border cursor-pointer transition-colors ${
                                  activeChip
                                    ? 'bg-blue-600 border-blue-600 text-white'
                                    : 'bg-white border-slate-300 text-black hover:bg-blue-50 hover:border-blue-400'
                                }`}
                              >
                                {SHORT_LEVEL_LABELS[lvl]}
                              </button>
                            );
                          })}
                        </div>
                      </div>
                    )}
                  </div>
                );
              })
            )}
          </div>
        </div>
      )}
    </div>
  );
};
