import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  Globe,
  KeyRound,
  Loader2,
  Plus,
  RefreshCw,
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
import { fetchModels, saveConfig } from '../../core/api';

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
  gemini: 'Google Gemini 原生协议',
  'openai-compatible': 'OpenAI 兼容协议 (/v1/chat/completions)',
  'anthropic-compatible': 'Anthropic 兼容协议 (/v1/messages)',
};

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

  const [models, setModels] = useState<ModelInfo[]>([]);
  const [loadingModels, setLoadingModels] = useState(false);
  const [saving, setSaving] = useState(false);
  const [statusMsg, setStatusMsg] = useState<{ kind: 'ok' | 'err'; text: string } | null>(null);

  const current = providers.find((p) => p.id === selectedId) || providers[0];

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
    setProviders((prev) => [...prev, next]);
    setSelectedId(newId);
    setActiveModel(next.defaultModel);
    setModels([]);
  };

  const handleDeleteProvider = (id: string) => {
    if (providers.length <= 1) return;
    const next = providers.filter((p) => p.id !== id);
    setProviders(next);
    if (selectedId === id && next[0]) {
      setSelectedId(next[0].id);
      setActiveModel(next[0].defaultModel);
    }
  };

  const persistCurrent = async (): Promise<AppConfigPublic> => {
    const saved = await saveConfig({
      activeProviderId: selectedId,
      activeModel: activeModel.trim() || current?.defaultModel || '',
      proxyUrl: proxyUrl.trim(),
      thinkingLevel,
      enableWebSearch,
      customSystemPrompt,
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
    setStatusMsg(null);
    setLoadingModels(true);
    try {
      // Persist credentials & proxy first so the server uses latest settings
      const saved = await persistCurrent();
      onSaved(saved);
      const list = await fetchModels(selectedId);
      setModels(list);
      setStatusMsg({
        kind: 'ok',
        text: `已成功拉取 ${list.length} 个可用模型`,
      });
    } catch (err) {
      setStatusMsg({
        kind: 'err',
        text: err instanceof Error ? err.message : String(err),
      });
    } finally {
      setLoadingModels(false);
    }
  };

  const handleSave = async () => {
    setSaving(true);
    setStatusMsg(null);
    try {
      const saved = await persistCurrent();
      onSaved(saved);
      onClose();
    } catch (err) {
      setStatusMsg({
        kind: 'err',
        text: err instanceof Error ? err.message : String(err),
      });
    } finally {
      setSaving(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-2 text-black">
      <div className="bg-white rounded-xl shadow-xl border border-slate-300 w-full max-w-[430px] max-h-[92vh] flex flex-col overflow-hidden text-black">
        <div className="px-4 py-3 border-b border-slate-200 flex items-center justify-between bg-slate-50">
          <div className="flex items-center gap-1.5 font-bold text-black text-[15px]">
            <KeyRound className="w-4 h-4 text-blue-600" />
            <span>模型接口与本机设置</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded hover:bg-slate-200 text-black cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-3.5 space-y-3.5 text-[13.5px] text-black">
          {/* Provider selector */}
          <div className="space-y-1.5">
            <div className="flex items-center justify-between">
              <label className="text-[13.5px] font-semibold text-black">当前使用的接口配置</label>
              <button
                type="button"
                onClick={handleAddProvider}
                className="inline-flex items-center gap-1 text-[13px] text-blue-700 hover:underline font-medium cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                新增接口
              </button>
            </div>
            <div className="flex gap-1.5">
              <select
                value={selectedId}
                onChange={(e) => {
                  const id = e.target.value;
                  setSelectedId(id);
                  const found = providers.find((p) => p.id === id);
                  if (found) setActiveModel(found.defaultModel);
                  setModels([]);
                }}
                className="flex-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black focus:outline-none focus:border-blue-500"
              >
                {providers.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.name} {p.hasApiKey ? '✓' : '(未填Key)'}
                  </option>
                ))}
              </select>
              {providers.length > 1 && current && (
                <button
                  type="button"
                  onClick={() => handleDeleteProvider(current.id)}
                  title="删除当前接口配置"
                  className="p-1.5 rounded-lg border border-slate-300 text-black hover:text-rose-700 hover:border-rose-300 cursor-pointer"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              )}
            </div>
          </div>

          {current && (
            <div className="p-3 rounded-lg bg-slate-50 border border-slate-200 space-y-2.5">
              <div>
                <label className="block text-[13px] font-medium text-black mb-1">配置名称</label>
                <input
                  type="text"
                  value={current.name}
                  onChange={(e) => updateCurrent({ name: e.target.value })}
                  className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black focus:outline-none focus:border-blue-500"
                />
              </div>

              <div>
                <label className="block text-[13px] font-medium text-black mb-1">接口协议</label>
                <select
                  value={current.kind}
                  onChange={(e) => updateCurrent({ kind: e.target.value as ProviderKind })}
                  className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black focus:outline-none focus:border-blue-500"
                >
                  {(Object.keys(KIND_LABELS) as ProviderKind[]).map((k) => (
                    <option key={k} value={k}>
                      {KIND_LABELS[k]}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-[13px] font-medium text-black mb-1">
                  API Key{' '}
                  {current.hasApiKey && (
                    <span className="text-emerald-700 font-normal text-[12.5px]">
                      （已保存: {current.apiKeyMasked}，留空保持不变）
                    </span>
                  )}
                </label>
                <input
                  type="password"
                  placeholder={current.hasApiKey ? '输入新 Key 以覆盖，留空保持不变' : '粘贴 API Key...'}
                  value={current.apiKeyInput}
                  onChange={(e) => updateCurrent({ apiKeyInput: e.target.value })}
                  className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black placeholder:text-neutral-600 focus:outline-none focus:border-blue-500"
                />
              </div>

              <div>
                <label className="block text-[13px] font-medium text-black mb-1">
                  Base URL（支持中转站 / 本地 Ollama / 代理网关）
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
                  className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black placeholder:text-neutral-600 focus:outline-none focus:border-blue-500"
                />
              </div>

              <div>
                <div className="flex items-center justify-between mb-1">
                  <label className="text-[13px] font-medium text-black">模型 ID</label>
                  <button
                    type="button"
                    onClick={handleFetchModels}
                    disabled={loadingModels}
                    className="inline-flex items-center gap-1 text-[13px] text-blue-700 hover:underline font-medium cursor-pointer disabled:opacity-50"
                  >
                    {loadingModels ? (
                      <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    ) : (
                      <RefreshCw className="w-3.5 h-3.5" />
                    )}
                    拉取可用模型列表
                  </button>
                </div>
                <input
                  type="text"
                  value={activeModel}
                  onChange={(e) => {
                    setActiveModel(e.target.value);
                    updateCurrent({ defaultModel: e.target.value });
                  }}
                  placeholder="例如 gemini-helium / gemini-2.5-pro / gpt-4.1"
                  className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black placeholder:text-neutral-600 focus:outline-none focus:border-blue-500"
                />
                {models.length > 0 && (
                  <select
                    value={activeModel}
                    onChange={(e) => {
                      setActiveModel(e.target.value);
                      updateCurrent({ defaultModel: e.target.value });
                    }}
                    className="mt-1.5 w-full rounded-md border border-blue-300 bg-blue-50/50 px-2.5 py-1.5 text-[13.5px] text-black"
                  >
                    <option value="">-- 从拉取结果中快速选择 ({models.length}) --</option>
                    {models.map((m) => (
                      <option key={m.id} value={m.id}>
                        {m.id}
                      </option>
                    ))}
                  </select>
                )}
              </div>
            </div>
          )}

          {/* Proxy & Agent options */}
          <div className="space-y-2.5">
            <div>
              <label className="flex items-center gap-1 text-[13px] font-medium text-black mb-1">
                <Globe className="w-3.5 h-3.5" />
                <span>本机网络代理（可选，如 http://127.0.0.1:7890）</span>
              </label>
              <input
                type="text"
                value={proxyUrl}
                onChange={(e) => setProxyUrl(e.target.value)}
                placeholder="留空则直连（自动读取系统 HTTPS_PROXY）"
                className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black placeholder:text-neutral-600 focus:outline-none focus:border-blue-500"
              />
            </div>

            <div className="grid grid-cols-2 gap-2.5">
              <div>
                <label className="block text-[13px] font-medium text-black mb-1">
                  深度思考 (Thinking)
                </label>
                <select
                  value={thinkingLevel}
                  disabled={!thinkingCap.supported}
                  onChange={(e) => setThinkingLevel(e.target.value as ThinkingLevel)}
                  className="w-full rounded-md border border-slate-300 bg-white px-2 py-1.5 text-[13.5px] text-black focus:outline-none focus:border-blue-500 disabled:bg-slate-100"
                >
                  {thinkingCap.levels.map((lvl) => (
                    <option key={lvl} value={lvl}>
                      {THINKING_LEVEL_LABELS[lvl]}
                    </option>
                  ))}
                </select>
              </div>
              <div className="flex flex-col justify-end">
                <label className="flex items-center gap-2 px-2.5 py-1.5 rounded-md border border-slate-300 bg-slate-50 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={enableWebSearch}
                    onChange={(e) => setEnableWebSearch(e.target.checked)}
                    className="rounded border-slate-300 text-blue-600"
                  />
                  <span className="text-[13px] text-black">启用 Google 联网搜索</span>
                </label>
              </div>
            </div>
            {thinkingCap.hint && (
              <div className="text-[12.5px] text-black -mt-1 px-0.5">
                {thinkingCap.hint}
              </div>
            )}

            <div>
              <label className="block text-[13px] font-medium text-black mb-1">
                自定义办公偏好 / 系统提示词（可选）
              </label>
              <textarea
                rows={2}
                value={customSystemPrompt}
                onChange={(e) => setCustomSystemPrompt(e.target.value)}
                placeholder="例如：默认使用正式商务中文，数字保留两位小数，PPT 标题采用结论先行风格..."
                className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[13.5px] text-black placeholder:text-neutral-600 focus:outline-none focus:border-blue-500 resize-none"
              />
            </div>
          </div>

          {statusMsg && (
            <div
              className={`px-3 py-2 rounded-md text-[13px] text-black ${
                statusMsg.kind === 'ok'
                  ? 'bg-emerald-50 border border-emerald-300'
                  : 'bg-rose-50 border border-rose-300'
              }`}
            >
              {statusMsg.text}
            </div>
          )}
        </div>

        <div className="px-4 py-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between">
          <span className="text-[12.5px] text-black">仅保存于本机 ~/.gemini-office</span>
          <div className="flex gap-2">
            <button
              type="button"
              onClick={onClose}
              className="px-3.5 py-1.5 rounded-lg border border-slate-300 bg-white text-[13.5px] text-black hover:bg-slate-100 cursor-pointer"
            >
              取消
            </button>
            <button
              type="button"
              onClick={handleSave}
              disabled={saving}
              className="inline-flex items-center gap-1 px-4 py-1.5 rounded-lg bg-blue-600 text-white text-[13.5px] font-medium hover:bg-blue-700 cursor-pointer disabled:opacity-50"
            >
              {saving ? <Loader2 className="w-4 h-4 animate-spin" /> : <Check className="w-4 h-4" />}
              保存配置
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
