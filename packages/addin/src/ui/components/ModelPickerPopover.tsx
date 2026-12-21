import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  Check,
  ChevronDown,
  ChevronRight,
  Cpu,
  Loader2,
  RefreshCw,
  Search,
  Settings,
  X,
} from 'lucide-react';
import {
  filterModelsByQuery,
  getModelThinkingCapability,
  normalizeThinkingLevelForModel,
  type AppConfigPublic,
  type ModelInfo,
  type ProviderKind,
  type ThinkingLevel,
} from '@gemini-office/shared';
import { fetchModels, loadCachedModels, saveCachedModels, saveConfig } from '../../core/api';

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

const EDGE_PADDING = 8;
const SUBMENU_WIDTH = 116;
const SUBMENU_GAP = 4;
const MAX_CARD_WIDTH = 304;
const MIN_FLYOUT_CARD_WIDTH = 200;

interface PopoverLayout {
  top: number;
  left: number;
  width: number;
  useFlyout: boolean;
}

function computePopoverLayout(triggerEl: HTMLElement | null): PopoverLayout {
  const vw = typeof window !== 'undefined' ? window.innerWidth : 420;
  const rect = triggerEl?.getBoundingClientRect();
  const top = rect ? Math.round(rect.bottom + 6) : 50;
  const maxCardWithFlyout = vw - EDGE_PADDING * 2 - SUBMENU_WIDTH - SUBMENU_GAP;

  if (maxCardWithFlyout >= MIN_FLYOUT_CARD_WIDTH) {
    const width = Math.min(MAX_CARD_WIDTH, maxCardWithFlyout);
    const maxLeft = vw - EDGE_PADDING - SUBMENU_WIDTH - SUBMENU_GAP - width;
    const desiredLeft = rect ? Math.round(rect.right - width) : maxLeft;
    const left = Math.max(EDGE_PADDING, Math.min(desiredLeft, maxLeft));
    return { top, left, width, useFlyout: true };
  }

  const width = Math.max(180, Math.min(390, vw - EDGE_PADDING * 2));
  const left = Math.max(EDGE_PADDING, Math.round((vw - width) / 2));
  return { top, left, width, useFlyout: false };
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
  const [layout, setLayout] = useState<PopoverLayout>(() => ({
    top: 50,
    left: EDGE_PADDING,
    width: MAX_CARD_WIDTH,
    useFlyout: true,
  }));
  const [browsingProviderId, setBrowsingProviderId] = useState(config.activeProviderId);
  const [hoveredModelId, setHoveredModelId] = useState<string | null>(null);
  const [detailModelId, setDetailModelId] = useState<string | null>(null);
  const [submenuTop, setSubmenuTop] = useState(0);
  const [modelsByProvider, setModelsByProvider] = useState<Record<string, ModelInfo[]>>(() =>
    loadCachedModels(),
  );
  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const containerRef = useRef<HTMLDivElement | null>(null);
  const popoverWrapperRef = useRef<HTMLDivElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);
  const searchQueryRef = useRef('');
  const detailModelIdRef = useRef<string | null>(null);
  const hideSubmenuTimerRef = useRef<number | null>(null);
  searchQueryRef.current = searchQuery;
  detailModelIdRef.current = detailModelId;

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

  const cancelHideSubmenu = useCallback(() => {
    if (hideSubmenuTimerRef.current !== null) {
      window.clearTimeout(hideSubmenuTimerRef.current);
      hideSubmenuTimerRef.current = null;
    }
  }, []);

  const closePopover = useCallback(() => {
    cancelHideSubmenu();
    setHoveredModelId(null);
    setDetailModelId(null);
    setSearchQuery('');
    setOpen(false);
  }, [cancelHideSubmenu]);

  const scheduleHideSubmenu = () => {
    cancelHideSubmenu();
    hideSubmenuTimerRef.current = window.setTimeout(() => {
      hideSubmenuTimerRef.current = null;
      setHoveredModelId(null);
    }, 120);
  };

  useEffect(() => () => cancelHideSubmenu(), [cancelHideSubmenu]);

  // Focus search box when opening the popover without scrolling the task pane
  useEffect(() => {
    if (!open) return;
    const id = window.requestAnimationFrame(() => {
      searchInputRef.current?.focus({ preventScroll: true });
    });
    return () => window.cancelAnimationFrame(id);
  }, [open]);

  // Close on click outside or Escape (stepping back from sub-view / clearing search first), and adapt layout on resize
  useEffect(() => {
    if (!open) return;
    const onDocMouseDown = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        closePopover();
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !e.isComposing) {
        if (detailModelIdRef.current) {
          setDetailModelId(null);
        } else if (searchQueryRef.current) {
          setSearchQuery('');
          cancelHideSubmenu();
          setHoveredModelId(null);
          searchInputRef.current?.focus({ preventScroll: true });
        } else {
          closePopover();
        }
      }
    };
    const onResize = () => {
      const nextLayout = computePopoverLayout(containerRef.current);
      setLayout(nextLayout);
      setHoveredModelId(null);
      if (nextLayout.useFlyout) {
        setDetailModelId(null);
      }
    };
    document.addEventListener('mousedown', onDocMouseDown);
    document.addEventListener('keydown', onKeyDown);
    window.addEventListener('resize', onResize);
    return () => {
      document.removeEventListener('mousedown', onDocMouseDown);
      document.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('resize', onResize);
    };
  }, [open, cancelHideSubmenu, closePopover]);

  // Sync browsing provider when opening & auto-fetch once if cache is empty
  const handleToggleOpen = () => {
    if (!open) {
      setLayout(computePopoverLayout(containerRef.current));
      setBrowsingProviderId(config.activeProviderId);
      setSearchQuery('');
      cancelHideSubmenu();
      setHoveredModelId(null);
      setDetailModelId(null);
      setErrorMsg(null);
      setOpen(true);
      const cached = modelsByProvider[config.activeProviderId];
      if ((!cached || cached.length === 0) && activeProvider?.hasApiKey) {
        void handleRefreshModels(config.activeProviderId);
      }
    } else {
      closePopover();
    }
  };

  const handleRowHoverEnter = (
    modelId: string,
    supportsThinking: boolean,
    levelCount: number,
    rowEl: HTMLElement,
  ) => {
    cancelHideSubmenu();
    // In narrow sidebars, thinking levels open via the explicit button instead of hover
    if (!layout.useFlyout || !supportsThinking) {
      setHoveredModelId(null);
      return;
    }
    setHoveredModelId(modelId);
    if (popoverWrapperRef.current) {
      const wrapperRect = popoverWrapperRef.current.getBoundingClientRect();
      const rowRect = rowEl.getBoundingClientRect();
      const estimatedHeight = 32 + levelCount * 30 + 8;
      const rawTop = rowRect.top - wrapperRect.top;
      const maxTop = Math.max(0, window.innerHeight - wrapperRect.top - estimatedHeight - 8);
      setSubmenuTop(Math.max(0, Math.min(Math.round(rawTop), maxTop)));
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

  const filteredModels = useMemo(
    () => filterModelsByQuery(displayedModels, searchQuery),
    [displayedModels, searchQuery],
  );

  const applySelection = async (
    providerId: string,
    providerKind: ProviderKind,
    modelId: string,
    level: ThinkingLevel,
  ) => {
    const normalized = normalizeThinkingLevelForModel(providerKind, modelId, level);
    closePopover();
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

  const hoveredEntry = useMemo(() => {
    if (!layout.useFlyout || !browsingProvider || !hoveredModelId) return null;
    const model = filteredModels.find((m) => m.id === hoveredModelId);
    if (!model) return null;
    const cap = getModelThinkingCapability(browsingProvider.kind, model.id);
    if (!cap.supported) return null;
    const isSelectedModel =
      browsingProvider.id === config.activeProviderId && model.id === activeModelId;
    return { model, cap, isSelectedModel };
  }, [
    layout.useFlyout,
    browsingProvider,
    hoveredModelId,
    filteredModels,
    config.activeProviderId,
    activeModelId,
  ]);

  const detailEntry = useMemo(() => {
    if (layout.useFlyout || !browsingProvider || !detailModelId) return null;
    const model = displayedModels.find((m) => m.id === detailModelId);
    if (!model) return null;
    const cap = getModelThinkingCapability(browsingProvider.kind, model.id);
    if (!cap.supported) return null;
    const isSelectedModel =
      browsingProvider.id === config.activeProviderId && model.id === activeModelId;
    return { model, cap, isSelectedModel };
  }, [
    layout.useFlyout,
    browsingProvider,
    detailModelId,
    displayedModels,
    config.activeProviderId,
    activeModelId,
  ]);

  return (
    <div ref={containerRef} className="relative min-w-0 max-w-full flex justify-end">
      {/* Trigger Pill */}
      <button
        type="button"
        onClick={handleToggleOpen}
        title={`${activeModelId}${activeCap.supported ? ` · ${SHORT_LEVEL_LABELS[effectiveActiveLevel]}` : ''}`}
        className="h-[26px] max-w-full inline-flex items-center gap-1 px-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-100 text-black text-[12px] font-medium cursor-pointer transition-colors"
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

      {/* Model + Hover Thinking Effort Flyout (adapts to narrow sidebars) */}
      {open && browsingProvider && (
        <div
          ref={popoverWrapperRef}
          style={{
            top: placement === 'down' ? layout.top : undefined,
            left: layout.left,
            width: layout.width,
          }}
          onMouseLeave={scheduleHideSubmenu}
          className={`fixed ${
            placement === 'down' ? 'max-h-[calc(100vh-64px)]' : 'bottom-[58px]'
          } z-40 text-black`}
        >
          <div className="bg-white rounded-xl border border-slate-300 shadow-2xl flex flex-col overflow-hidden max-h-[calc(100vh-64px)]">
            {detailEntry ? (
              <>
                {/* Narrow-sidebar drill-down header for thinking effort */}
                <div className="px-2 py-1.5 border-b border-slate-200 bg-slate-50 flex items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onClick={() => setDetailModelId(null)}
                    title="返回模型列表"
                    aria-label="返回模型列表"
                    className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer shrink-0"
                  >
                    <ArrowLeft className="w-3.5 h-3.5" />
                  </button>
                  <span className="text-[12.5px] font-semibold text-black shrink-0">
                    思考深度
                  </span>
                </div>
                <div className="px-2.5 py-1.5 border-b border-slate-200 bg-slate-50/70 flex items-center gap-1.5 shrink-0">
                  <ProviderModelIcon
                    kind={browsingProvider.kind}
                    modelId={detailEntry.model.id}
                    className="w-3.5 h-3.5"
                  />
                  <span className="text-[12px] font-medium text-black truncate">
                    {detailEntry.model.id}
                  </span>
                </div>
                <div className="p-1.5 space-y-0.5 overflow-y-auto max-h-[min(320px,calc(100vh-140px))]">
                  {detailEntry.cap.levels.map((lvl) => {
                    const activeLevel =
                      detailEntry.isSelectedModel && effectiveActiveLevel === lvl;
                    return (
                      <button
                        key={lvl}
                        type="button"
                        onClick={() =>
                          void applySelection(
                            browsingProvider.id,
                            browsingProvider.kind,
                            detailEntry.model.id,
                            lvl,
                          )
                        }
                        className={`w-full px-2.5 py-1.5 rounded-lg flex items-center justify-between gap-2 text-left text-[12.5px] cursor-pointer transition-colors ${
                          activeLevel
                            ? 'bg-blue-200/70 font-medium text-black'
                            : 'text-black hover:bg-slate-100'
                        }`}
                      >
                        <span>{SHORT_LEVEL_LABELS[lvl]}</span>
                        {activeLevel && <Check className="w-3.5 h-3.5 text-blue-600 shrink-0" />}
                      </button>
                    );
                  })}
                </div>
              </>
            ) : (
              <>
                {/* Header */}
                <div className="px-2.5 py-1.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2 shrink-0">
                  <span className="text-[12.5px] font-semibold text-black">模型</span>
                  <div className="flex items-center gap-0.5">
                    <button
                      type="button"
                      onClick={() => void handleRefreshModels(browsingProvider.id)}
                      disabled={loading}
                      title="从 API 刷新可用模型列表"
                      className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer disabled:opacity-50"
                    >
                      {loading ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : (
                        <RefreshCw className="w-3.5 h-3.5" />
                      )}
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        closePopover();
                        onOpenSettings();
                      }}
                      title="管理 API Key 与接口"
                      className="p-1 rounded-md hover:bg-slate-200 text-black cursor-pointer"
                    >
                      <Settings className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>

                {/* Provider tabs when user has multiple providers configured */}
                {config.providers.length > 1 && (
                  <div className="px-2 py-1.5 border-b border-slate-200 flex gap-1 overflow-x-auto bg-white shrink-0">
                    {config.providers.map((p) => {
                      const selected = p.id === browsingProvider.id;
                      const shortName =
                        p.kind === 'gemini'
                          ? 'Gemini'
                          : p.kind === 'anthropic-compatible'
                            ? 'Anthropic'
                            : p.kind === 'openai-compatible' &&
                                (p.name.startsWith('OpenAI 兼容接口') || !p.name.trim())
                              ? 'OpenAI'
                              : p.name.trim();
                      return (
                        <button
                          key={p.id}
                          type="button"
                          title={p.name}
                          onClick={() => {
                            setBrowsingProviderId(p.id);
                            setSearchQuery('');
                            cancelHideSubmenu();
                            setHoveredModelId(null);
                            setDetailModelId(null);
                            setErrorMsg(null);
                            if (!modelsByProvider[p.id]?.length && p.hasApiKey) {
                              void handleRefreshModels(p.id);
                            }
                          }}
                          className={`shrink-0 max-w-[120px] truncate px-2 py-0.5 rounded-md text-[12px] font-medium cursor-pointer border transition-colors ${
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

                {/* Fuzzy model search */}
                {displayedModels.length > 1 && (
                  <div className="px-2 py-1.5 border-b border-slate-200 flex items-center gap-1.5 bg-slate-50/70 shrink-0">
                    <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                    <input
                      ref={searchInputRef}
                      type="text"
                      value={searchQuery}
                      onChange={(e) => {
                        setSearchQuery(e.target.value);
                        cancelHideSubmenu();
                        setHoveredModelId(null);
                        setDetailModelId(null);
                      }}
                      onKeyDown={(e) => {
                        if (
                          e.key === 'Enter' &&
                          !e.nativeEvent.isComposing &&
                          filteredModels.length > 0
                        ) {
                          e.preventDefault();
                          const first = filteredModels[0];
                          if (!first) return;
                          const isSelected =
                            browsingProvider.id === config.activeProviderId &&
                            first.id === activeModelId;
                          const cap = getModelThinkingCapability(browsingProvider.kind, first.id);
                          void applySelection(
                            browsingProvider.id,
                            browsingProvider.kind,
                            first.id,
                            isSelected ? effectiveActiveLevel : cap.defaultLevel,
                          );
                        }
                      }}
                      placeholder={`搜索 ${displayedModels.length} 个模型…`}
                      aria-label="搜索模型"
                      className="flex-1 min-w-0 bg-transparent text-[12px] text-black placeholder:text-slate-400 focus:outline-none"
                    />
                    {searchQuery && (
                      <button
                        type="button"
                        onClick={() => {
                          setSearchQuery('');
                          cancelHideSubmenu();
                          setHoveredModelId(null);
                          setDetailModelId(null);
                          searchInputRef.current?.focus({ preventScroll: true });
                        }}
                        title="清空搜索"
                        aria-label="清空搜索"
                        className="p-0.5 rounded text-slate-400 hover:text-black cursor-pointer shrink-0"
                      >
                        <X className="w-3 h-3" />
                      </button>
                    )}
                  </div>
                )}

                {errorMsg && (
                  <div className="mx-2 mt-2 px-2 py-1.5 rounded-md bg-rose-50 border border-rose-300 text-[12px] text-black shrink-0">
                    {errorMsg}
                  </div>
                )}

                {/* Model List */}
                <div
                  onScroll={() => {
                    if (layout.useFlyout) setHoveredModelId(null);
                  }}
                  className="flex-1 min-h-0 max-h-[min(360px,calc(100vh-140px))] overflow-y-auto p-1.5 space-y-0.5"
                >
                  {displayedModels.length === 0 ? (
                    <div className="py-6 text-center text-[12.5px] text-slate-600">
                      点击右上角刷新按钮拉取模型列表
                    </div>
                  ) : filteredModels.length === 0 ? (
                    <div className="py-6 text-center text-[12.5px] text-slate-500">
                      未找到匹配模型
                    </div>
                  ) : (
                    filteredModels.map((m) => {
                      const isSelectedModel =
                        browsingProvider.id === config.activeProviderId && m.id === activeModelId;
                      const cap = getModelThinkingCapability(browsingProvider.kind, m.id);
                      const isHovered = layout.useFlyout && hoveredModelId === m.id;
                      const modelCurrentLevel = isSelectedModel
                        ? effectiveActiveLevel
                        : cap.defaultLevel;

                      if (!layout.useFlyout) {
                        return (
                          <div
                            key={m.id}
                            className={`rounded-lg flex items-center gap-1 pr-1.5 transition-colors ${
                              isSelectedModel
                                ? 'bg-blue-200/70 hover:bg-blue-200/85'
                                : 'hover:bg-slate-100'
                            }`}
                          >
                            <button
                              type="button"
                              title={m.id}
                              onClick={() =>
                                void applySelection(
                                  browsingProvider.id,
                                  browsingProvider.kind,
                                  m.id,
                                  modelCurrentLevel,
                                )
                              }
                              className="flex-1 min-w-0 px-2 py-1.5 flex items-center gap-2 text-left cursor-pointer"
                            >
                              <ProviderModelIcon
                                kind={browsingProvider.kind}
                                modelId={m.id}
                                className="w-3.5 h-3.5"
                              />
                              <span className="text-[12.5px] font-medium text-black leading-snug truncate">
                                {m.id}
                              </span>
                            </button>

                            {cap.supported ? (
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  setDetailModelId(m.id);
                                }}
                                title={`调整 ${m.id} 的思考深度`}
                                aria-label={`调整 ${m.id} 的思考深度`}
                                className={`shrink-0 inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded-md border bg-white text-[11px] leading-tight text-black cursor-pointer transition-colors ${
                                  isSelectedModel
                                    ? 'border-blue-400 hover:bg-blue-50'
                                    : 'border-slate-200 hover:bg-slate-200/70'
                                }`}
                              >
                                <span>{SHORT_LEVEL_LABELS[modelCurrentLevel]}</span>
                                <ChevronRight className="w-3 h-3 text-slate-500 shrink-0" />
                              </button>
                            ) : (
                              isSelectedModel && (
                                <Check className="w-3.5 h-3.5 text-blue-600 shrink-0 mr-0.5" />
                              )
                            )}
                          </div>
                        );
                      }

                      return (
                        <div
                          key={m.id}
                          onMouseEnter={(e) =>
                            handleRowHoverEnter(
                              m.id,
                              cap.supported,
                              cap.levels.length,
                              e.currentTarget,
                            )
                          }
                          onMouseLeave={scheduleHideSubmenu}
                          className={`rounded-lg transition-colors ${
                            isSelectedModel
                              ? 'bg-blue-200/70'
                              : isHovered
                                ? 'bg-slate-100'
                                : 'hover:bg-slate-100'
                          }`}
                        >
                          <button
                            type="button"
                            title={m.id}
                            onFocus={(e) =>
                              handleRowHoverEnter(
                                m.id,
                                cap.supported,
                                cap.levels.length,
                                e.currentTarget,
                              )
                            }
                            onClick={() =>
                              void applySelection(
                                browsingProvider.id,
                                browsingProvider.kind,
                                m.id,
                                modelCurrentLevel,
                              )
                            }
                            className="w-full px-2 py-1.5 flex items-center justify-between gap-1.5 text-left cursor-pointer"
                          >
                            <div className="flex items-center gap-2 min-w-0 flex-1">
                              <ProviderModelIcon
                                kind={browsingProvider.kind}
                                modelId={m.id}
                                className="w-3.5 h-3.5"
                              />
                              <div className="min-w-0 flex-1">
                                <div className="text-[12.5px] font-medium text-black leading-snug truncate">
                                  {m.id}
                                </div>
                                {cap.supported && (
                                  <div
                                    className={`text-[11px] leading-tight mt-0.5 ${
                                      isSelectedModel ? 'text-black/75' : 'text-slate-500'
                                    }`}
                                  >
                                    {SHORT_LEVEL_LABELS[modelCurrentLevel]}
                                  </div>
                                )}
                              </div>
                            </div>

                            <div className="flex items-center shrink-0">
                              {cap.supported ? (
                                <ChevronRight
                                  className={`w-3.5 h-3.5 transition-colors ${
                                    isHovered ? 'text-black' : 'text-slate-400'
                                  }`}
                                />
                              ) : (
                                isSelectedModel && <Check className="w-3.5 h-3.5 text-blue-600" />
                              )}
                            </div>
                          </button>
                        </div>
                      );
                    })
                  )}
                </div>
              </>
            )}
          </div>

          {/* Floating Thinking Effort Submenu (appears beside hovered model row) */}
          {layout.useFlyout && hoveredEntry && (
            <div
              style={{
                top: submenuTop,
                left: '100%',
                paddingLeft: SUBMENU_GAP,
              }}
              onMouseEnter={cancelHideSubmenu}
              onMouseLeave={scheduleHideSubmenu}
              className="absolute z-50"
            >
              <div
                style={{ width: SUBMENU_WIDTH }}
                className="bg-white rounded-xl border border-slate-300 shadow-2xl py-1 overflow-hidden text-black"
              >
                <div className="px-2.5 py-1 text-[11px] font-medium text-slate-500 border-b border-slate-100">
                  思考深度
                </div>
                <div className="p-1 space-y-0.5">
                  {hoveredEntry.cap.levels.map((lvl) => {
                    const activeLevel =
                      hoveredEntry.isSelectedModel && effectiveActiveLevel === lvl;
                    return (
                      <button
                        key={lvl}
                        type="button"
                        onClick={() =>
                          void applySelection(
                            browsingProvider.id,
                            browsingProvider.kind,
                            hoveredEntry.model.id,
                            lvl,
                          )
                        }
                        className={`w-full px-2 py-1 rounded-md flex items-center justify-between gap-1.5 text-left text-[12px] cursor-pointer transition-colors whitespace-nowrap ${
                          activeLevel
                            ? 'bg-blue-200/70 font-medium text-black'
                            : 'text-black hover:bg-slate-100'
                        }`}
                      >
                        <span>{SHORT_LEVEL_LABELS[lvl]}</span>
                        {activeLevel && <Check className="w-3.5 h-3.5 text-blue-600 shrink-0" />}
                      </button>
                    );
                  })}
                </div>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
