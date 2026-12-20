import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Copy,
  Check,
  FileText,
  Globe,
  HelpCircle,
  Layers,
  Loader2,
  Paperclip,
  Plus,
  Presentation,
  RefreshCw,
  RotateCcw,
  Send,
  Settings,
  Sparkles,
  Square,
  Table2,
  Wand2,
  X,
} from 'lucide-react';
import {
  BUILTIN_SKILLS,
  type AppConfigPublic,
  type AttachmentItem,
  type CitationTarget,
  type PermissionMode,
  type PromptSkill,
  type WorkspaceArtifact,
} from '@gemini-office/shared';
import { fetchConfig, listWorkspaceArtifacts, saveConfig } from '../core/api';
import {
  runAgentConversationTurn,
  type ApprovalDecision,
  type UIMessage,
  type UIMessageToolRecord,
} from '../core/agentRunner';
import type { HostAdapter, HostContextSnapshot } from '../core/hostAdapter';
import { MarkdownWithCitations } from './components/MarkdownWithCitations';
import { ExecutionTracePanel } from './components/ExecutionTracePanel';
import { ModelPickerPopover } from './components/ModelPickerPopover';
import { SettingsModal } from './components/SettingsModal';
import { WorkspaceDrawer } from './components/WorkspaceDrawer';

interface AppProps {
  adapter: HostAdapter;
}

const MAX_ATTACHMENT_BYTES = 12 * 1024 * 1024; // 12 MB

function readFileAsAttachment(file: File): Promise<AttachmentItem> {
  return new Promise((resolve, reject) => {
    if (file.size > MAX_ATTACHMENT_BYTES) {
      reject(new Error(`文件「${file.name}」超过 12MB 限制`));
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = String(reader.result || '');
      const commaIdx = dataUrl.indexOf(',');
      const base64 = commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl;
      resolve({
        id: `att_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
        name: file.name,
        mimeType: file.type || 'application/octet-stream',
        dataBase64: base64,
        sizeBytes: file.size,
      });
    };
    reader.onerror = () => reject(new Error(`读取文件「${file.name}」失败`));
    reader.readAsDataURL(file);
  });
}

function HostIcon({ host }: { host: HostAdapter['host'] }) {
  if (host === 'word') return <FileText className="w-4 h-4 text-blue-600" />;
  if (host === 'excel') return <Table2 className="w-4 h-4 text-emerald-600" />;
  if (host === 'powerpoint') return <Presentation className="w-4 h-4 text-orange-600" />;
  return <Sparkles className="w-4 h-4 text-indigo-600" />;
}

export const App: React.FC<AppProps> = ({ adapter }) => {
  const [config, setConfig] = useState<AppConfigPublic | null>(null);
  const [workspaceArtifacts, setWorkspaceArtifacts] = useState<WorkspaceArtifact[]>([]);
  const [contextSnap, setContextSnap] = useState<HostContextSnapshot>({
    badge: '正在读取文档上下文...',
    promptContext: '',
  });
  const [permissionMode, setPermissionMode] = useState<PermissionMode>('review');
  const [messages, setMessages] = useState<UIMessage[]>([]);
  const [inputText, setInputText] = useState('');
  const [attachments, setAttachments] = useState<AttachmentItem[]>([]);
  const [isStreaming, setIsStreaming] = useState(false);

  const [showSettings, setShowSettings] = useState(false);
  const [showWorkspace, setShowWorkspace] = useState(false);
  const [showHelp, setShowHelp] = useState(false);
  const [showSkillsMenu, setShowSkillsMenu] = useState(false);
  const [toast, setToast] = useState<string | null>(null);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [undoVersion, setUndoVersion] = useState(0);

  const abortRef = useRef<AbortController | null>(null);
  const approvalResolversRef = useRef<Map<string, (d: ApprovalDecision) => void>>(new Map());
  const scrollEndRef = useRef<HTMLDivElement | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    window.setTimeout(() => {
      setToast((prev) => (prev === msg ? null : prev));
    }, 3200);
  }, []);

  const refreshContext = useCallback(async () => {
    try {
      const snap = await adapter.getContextSnapshot();
      setContextSnap(snap);
    } catch (err) {
      setContextSnap({
        badge: '未能读取选区',
        promptContext: err instanceof Error ? err.message : String(err),
      });
    }
  }, [adapter]);

  const refreshWorkspace = useCallback(async () => {
    try {
      const list = await listWorkspaceArtifacts();
      setWorkspaceArtifacts(list);
    } catch {
      // ignore if server still booting
    }
  }, []);

  useEffect(() => {
    void (async () => {
      try {
        const cfg = await fetchConfig();
        setConfig(cfg);
      } catch (err) {
        showToast(
          `连接本地服务失败：${err instanceof Error ? err.message : String(err)}`,
        );
      }
    })();
    void refreshContext();
    void refreshWorkspace();

    const handleFocusSync = () => {
      void refreshContext();
      void refreshWorkspace();
    };
    window.addEventListener('focus', handleFocusSync);
    return () => {
      window.removeEventListener('focus', handleFocusSync);
    };
  }, [refreshContext, refreshWorkspace, showToast]);

  useEffect(() => {
    scrollEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages]);

  const activeProvider = useMemo(() => {
    if (!config) return undefined;
    return (
      config.providers.find((p) => p.id === config.activeProviderId) || config.providers[0]
    );
  }, [config]);

  const hostSkills = useMemo(() => {
    return BUILTIN_SKILLS.filter(
      (s) => s.host === adapter.host || s.host === 'common',
    );
  }, [adapter.host]);

  const undoState = useMemo(() => {
    void undoVersion;
    return adapter.getUndoState ? adapter.getUndoState() : { canUndo: false };
  }, [adapter, undoVersion]);

  const handleToggleWebSearch = async () => {
    if (!config) return;
    const nextVal = !config.enableWebSearch;
    setConfig({ ...config, enableWebSearch: nextVal });
    try {
      const saved = await saveConfig({ enableWebSearch: nextVal });
      setConfig(saved);
    } catch {
      // keep optimistic state
    }
  };

  const handleFilesSelected = async (fileList: FileList | null) => {
    if (!fileList || fileList.length === 0) return;
    const added: AttachmentItem[] = [];
    for (const f of Array.from(fileList)) {
      try {
        added.push(await readFileAsAttachment(f));
      } catch (err) {
        showToast(err instanceof Error ? err.message : String(err));
      }
    }
    if (added.length > 0) {
      setAttachments((prev) => [...prev, ...added]);
    }
  };

  const handleCitationClick = async (target: CitationTarget) => {
    try {
      await adapter.navigateToCitation(target);
      showToast(`已定位到 ${target.label}`);
    } catch (err) {
      showToast(`定位失败：${err instanceof Error ? err.message : String(err)}`);
    }
  };

  const handleUndoMutation = async () => {
    if (!adapter.undoLastMutation) return;
    const res = await adapter.undoLastMutation();
    setUndoVersion((v) => v + 1);
    await refreshContext();
    showToast(res.message);
  };

  const handleStop = () => {
    abortRef.current?.abort();
    for (const [, resolver] of approvalResolversRef.current.entries()) {
      resolver('reject');
    }
    approvalResolversRef.current.clear();
    setIsStreaming(false);
  };

  const handleSend = async (overrideText?: string, overrideMode?: PermissionMode) => {
    const text = (overrideText ?? inputText).trim();
    if ((!text && attachments.length === 0) || isStreaming) return;

    if (!config || !activeProvider) {
      showToast('本地服务尚未就绪，请检查服务是否已启动。');
      return;
    }

    if (
      !activeProvider.hasApiKey &&
      !activeProvider.baseUrl?.includes('localhost') &&
      !activeProvider.baseUrl?.includes('127.0.0.1')
    ) {
      setShowSettings(true);
      showToast('请先配置 API Key 后再开始对话');
      return;
    }

    const effectiveMode = overrideMode ?? permissionMode;
    if (overrideMode && overrideMode !== permissionMode) {
      setPermissionMode(overrideMode);
    }

    const userMsg: UIMessage = {
      id: `u_${Date.now().toString(36)}`,
      role: 'user',
      text: text || '请分析我上传的附件内容。',
      attachments: attachments.length > 0 ? [...attachments] : undefined,
      createdAt: Date.now(),
    };

    const assistantId = `a_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`;
    const assistantMsg: UIMessage = {
      id: assistantId,
      role: 'assistant',
      text: '',
      thinking: '',
      toolCalls: [],
      createdAt: Date.now(),
    };

    const nextHistory = [...messages, userMsg];
    setMessages([...nextHistory, assistantMsg]);
    setInputText('');
    setAttachments([]);
    setShowSkillsMenu(false);
    setIsStreaming(true);

    const controller = new AbortController();
    abortRef.current = controller;

    const updateAssistant = (updater: (prev: UIMessage) => UIMessage) => {
      setMessages((prev) =>
        prev.map((m) => (m.id === assistantId ? updater(m) : m)),
      );
    };

    const requestApproval = (record: UIMessageToolRecord): Promise<ApprovalDecision> => {
      return new Promise((resolve) => {
        approvalResolversRef.current.set(record.request.id, resolve);
      });
    };

    try {
      await runAgentConversationTurn({
        adapter,
        providerId: activeProvider.id,
        model: config.activeModel || activeProvider.defaultModel,
        permissionMode: effectiveMode,
        thinkingLevel: config.thinkingLevel,
        enableWebSearch: config.enableWebSearch,
        customSystemPrompt: config.customSystemPrompt,
        workspaceArtifacts,
        history: nextHistory,
        signal: controller.signal,
        onAssistantUpdate: updateAssistant,
        requestApproval,
        onWorkspaceChanged: () => void refreshWorkspace(),
        onMutationApplied: () => {
          setUndoVersion((v) => v + 1);
          void refreshContext();
        },
      });
    } catch (err) {
      if (!controller.signal.aborted) {
        const errMsg = err instanceof Error ? err.message : String(err);
        updateAssistant((prev) => ({ ...prev, error: errMsg }));
      }
    } finally {
      abortRef.current = null;
      approvalResolversRef.current.clear();
      setIsStreaming(false);
      void refreshContext();
    }
  };

  const handleDecision = (callId: string, decision: ApprovalDecision) => {
    const resolver = approvalResolversRef.current.get(callId);
    if (resolver) {
      approvalResolversRef.current.delete(callId);
      resolver(decision);
    }
  };

  const handleRunSkill = (skill: PromptSkill) => {
    void handleSend(skill.prompt, skill.recommendedMode);
  };

  const handleCopy = async (msg: UIMessage) => {
    await navigator.clipboard.writeText(msg.text);
    setCopiedId(msg.id);
    window.setTimeout(() => setCopiedId((prev) => (prev === msg.id ? null : prev)), 1500);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    void handleFilesSelected(e.dataTransfer.files);
  };

  const hostAccentBg =
    adapter.host === 'excel'
      ? 'bg-emerald-50 text-black border-emerald-300'
      : adapter.host === 'powerpoint'
        ? 'bg-orange-50 text-black border-orange-300'
        : adapter.host === 'word'
          ? 'bg-blue-50 text-black border-blue-300'
          : 'bg-indigo-50 text-black border-indigo-300';

  return (
    <div
      className="h-screen w-full flex flex-col bg-slate-50 text-black select-text"
      onDragOver={(e) => e.preventDefault()}
      onDrop={handleDrop}
    >
      {/* Top Bar */}
      <header className="shrink-0 bg-white border-b border-slate-200 px-3 py-2 flex items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <div
            className={`inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-md border text-[13.5px] font-semibold shrink-0 ${hostAccentBg}`}
          >
            <HostIcon host={adapter.host} />
            <span>Gemini {adapter.displayName}</span>
          </div>
        </div>

        <div className="flex items-center gap-0.5 shrink-0">
          <button
            type="button"
            onClick={() => setShowHelp(true)}
            title="插件功能说明"
            className="p-1.5 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <HelpCircle className="w-[18px] h-[18px]" />
          </button>

          <button
            type="button"
            onClick={() => setShowWorkspace(true)}
            title="跨应用共享工作区"
            className="relative p-1.5 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <Layers className="w-[18px] h-[18px]" />
            {workspaceArtifacts.length > 0 && (
              <span className="absolute -top-0.5 -right-0.5 min-w-[16px] h-[16px] px-0.5 rounded-full bg-blue-600 text-white text-[11px] font-bold flex items-center justify-center">
                {workspaceArtifacts.length}
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={() => setShowSettings(true)}
            title="API 与模型设置"
            className="p-1.5 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <Settings className="w-[18px] h-[18px]" />
          </button>

          <button
            type="button"
            onClick={() => {
              if (isStreaming) handleStop();
              setMessages([]);
            }}
            title="开启新对话"
            className="p-1.5 rounded-md text-black hover:bg-slate-100 cursor-pointer"
          >
            <Plus className="w-[18px] h-[18px]" />
          </button>
        </div>
      </header>

      {/* Context & Permission Mode Strip */}
      <div className="shrink-0 bg-white border-b border-slate-200 px-3 py-1.5 flex items-center justify-between gap-2">
        <button
          type="button"
          onClick={() => void refreshContext()}
          title="点击刷新当前文档上下文"
          className="min-w-0 flex items-center gap-1.5 text-[13px] text-black hover:underline cursor-pointer truncate"
        >
          <RefreshCw className="w-3.5 h-3.5 text-black shrink-0" />
          <span className="truncate">{contextSnap.badge}</span>
        </button>

        <div className="flex items-center gap-1.5 shrink-0">
          {undoState.canUndo && (
            <button
              type="button"
              onClick={() => void handleUndoMutation()}
              title={undoState.label || '回退上一次 AI 修改'}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-amber-50 border border-amber-300 text-black hover:bg-amber-100 text-[12.5px] font-medium cursor-pointer"
            >
              <RotateCcw className="w-3 h-3" />
              撤销
            </button>
          )}
          <div className="inline-flex rounded-md bg-slate-100 p-0.5 border border-slate-300 text-[12.5px]">
            {(
              [
                { id: 'ask', label: '只读' },
                { id: 'review', label: '确认' },
                { id: 'auto', label: '自动' },
              ] as const
            ).map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => setPermissionMode(m.id)}
                className={`px-2 py-0.5 rounded font-medium cursor-pointer transition-colors ${
                  permissionMode === m.id
                    ? 'bg-white text-black shadow-xs font-semibold'
                    : 'text-black hover:bg-white/60'
                }`}
              >
                {m.label}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Missing API Key Banner */}
      {config && activeProvider && !activeProvider.hasApiKey && (
        <div className="shrink-0 mx-3 mt-2.5 px-3 py-2 rounded-lg bg-amber-50 border border-amber-300 flex items-center justify-between gap-2 text-[13.5px]">
          <span className="text-black">尚未填写 {activeProvider.name} 的 API Key</span>
          <button
            type="button"
            onClick={() => setShowSettings(true)}
            className="shrink-0 px-2.5 py-1 rounded bg-amber-600 text-white text-[13px] font-medium hover:bg-amber-700 cursor-pointer"
          >
            立即配置
          </button>
        </div>
      )}

      {/* Main Message Feed */}
      <main className="flex-1 overflow-y-auto px-3 py-3 space-y-3">
        {messages.length === 0 ? (
          <div className="space-y-2.5">
            <div className="text-[13.5px] font-semibold text-black px-0.5">
              快捷办公技能（点击一键执行）
            </div>
            <div className="grid grid-cols-1 gap-2">
              {hostSkills.map((skill) => (
                <button
                  key={skill.id}
                  type="button"
                  onClick={() => handleRunSkill(skill)}
                  className="text-left p-3 rounded-xl bg-white border border-slate-200 hover:border-blue-400 hover:bg-blue-50/30 transition-all cursor-pointer group"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-semibold text-[14.5px] text-black">
                      {skill.name}
                    </span>
                    <Wand2 className="w-4 h-4 text-black opacity-60 group-hover:opacity-100 shrink-0" />
                  </div>
                  <p className="text-[13px] text-black mt-1 leading-relaxed">
                    {skill.description}
                  </p>
                </button>
              ))}
            </div>
          </div>
        ) : (
          messages.map((msg) => {
            if (msg.role === 'user') {
              return (
                <div key={msg.id} className="flex justify-end">
                  <div className="max-w-[92%] rounded-2xl rounded-tr-sm bg-blue-600 text-white px-3.5 py-2.5 text-[14.5px] shadow-2xs space-y-1.5">
                    {msg.attachments && msg.attachments.length > 0 && (
                      <div className="flex flex-wrap gap-1">
                        {msg.attachments.map((att) => (
                          <span
                            key={att.id}
                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-white/20 text-[12.5px]"
                          >
                            <Paperclip className="w-3 h-3" />
                            <span className="truncate max-w-[160px]">{att.name}</span>
                          </span>
                        ))}
                      </div>
                    )}
                    <div className="whitespace-pre-wrap break-words">{msg.text}</div>
                  </div>
                </div>
              );
            }

            const isLastAssistant =
              isStreaming && msg.id === messages[messages.length - 1]?.id;

            return (
              <div
                key={msg.id}
                className="rounded-xl bg-white border border-slate-200 p-3 shadow-2xs space-y-2.5"
              >
                {/* Unified collapsible Thinking + Tool Execution Trace */}
                <ExecutionTracePanel
                  thinking={msg.thinking}
                  toolCalls={msg.toolCalls}
                  isStreaming={isLastAssistant}
                  hasFinalAnswerText={Boolean(msg.text.trim())}
                  onDecide={handleDecision}
                />

                {/* Streaming / Final Markdown */}
                {msg.text ? (
                  <MarkdownWithCitations
                    text={msg.text}
                    onCitationClick={(t) => void handleCitationClick(t)}
                  />
                ) : !msg.error && isLastAssistant && !msg.thinking && !(msg.toolCalls?.length) ? (
                  <div className="flex items-center gap-2 text-[13.5px] text-black py-1">
                    <Loader2 className="w-4 h-4 animate-spin text-blue-600" />
                    <span>正在分析文档并规划操作...</span>
                  </div>
                ) : null}

                {/* Grounding Web Sources */}
                {msg.groundingSources && msg.groundingSources.length > 0 && (
                  <div className="pt-1.5 border-t border-slate-200 flex flex-wrap gap-1.5">
                    {msg.groundingSources.map((src) => (
                      <a
                        key={src.uri}
                        href={src.uri}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-slate-100 hover:bg-blue-50 text-[12.5px] text-black max-w-full truncate"
                      >
                        <Globe className="w-3 h-3 shrink-0" />
                        <span className="truncate max-w-[200px]">{src.title}</span>
                      </a>
                    ))}
                  </div>
                )}

                {msg.error && (
                  <div className="p-2.5 rounded-lg bg-rose-50 border border-rose-300 text-[13.5px] text-black">
                    {msg.error}
                  </div>
                )}

                {msg.text && (
                  <div className="flex items-center justify-between pt-1 text-[12.5px] text-black">
                    <span>
                      {msg.usage?.outputTokens
                        ? `Tokens: ${msg.usage.inputTokens ?? '-'} in / ${msg.usage.outputTokens} out`
                        : ''}
                    </span>
                    <button
                      type="button"
                      onClick={() => void handleCopy(msg)}
                      className="inline-flex items-center gap-1 hover:underline cursor-pointer text-black"
                    >
                      {copiedId === msg.id ? (
                        <>
                          <Check className="w-3.5 h-3.5 text-emerald-600" />
                          <span>已复制</span>
                        </>
                      ) : (
                        <>
                          <Copy className="w-3.5 h-3.5" />
                          <span>复制</span>
                        </>
                      )}
                    </button>
                  </div>
                )}
              </div>
            );
          })
        )}
        <div ref={scrollEndRef} />
      </main>

      {/* Toast Notification */}
      {toast && (
        <div className="fixed bottom-28 left-3 right-3 z-30 pointer-events-none flex justify-center">
          <div className="px-3.5 py-2 rounded-lg bg-slate-900/95 text-white text-[13.5px] shadow-lg max-w-full truncate">
            {toast}
          </div>
        </div>
      )}

      {/* Composer Footer */}
      <footer className="shrink-0 bg-white border-t border-slate-200 p-2.5 space-y-2 relative">
        {/* Quick Skills Popover */}
        {showSkillsMenu && (
          <div className="absolute bottom-full left-2.5 right-2.5 mb-2 bg-white rounded-xl border border-slate-300 shadow-xl p-2 max-h-64 overflow-y-auto z-20 space-y-1">
            <div className="flex items-center justify-between px-2 py-1 text-[13px] font-semibold text-black">
              <span>办公技能预设</span>
              <button
                type="button"
                onClick={() => setShowSkillsMenu(false)}
                className="text-black hover:bg-slate-100 p-0.5 rounded cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            {hostSkills.map((s) => (
              <button
                key={s.id}
                type="button"
                onClick={() => handleRunSkill(s)}
                className="w-full text-left px-2.5 py-2 rounded-lg hover:bg-blue-50 text-[13.5px] cursor-pointer"
              >
                <div className="font-semibold text-black">{s.name}</div>
                <div className="text-[12.5px] text-black truncate">{s.description}</div>
              </button>
            ))}
          </div>
        )}

        {/* Attachment preview chips */}
        {attachments.length > 0 && (
          <div className="flex flex-wrap gap-1.5">
            {attachments.map((att) => (
              <span
                key={att.id}
                className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md bg-blue-50 border border-blue-300 text-[12.5px] text-black"
              >
                <Paperclip className="w-3.5 h-3.5 shrink-0" />
                <span className="truncate max-w-[160px]">{att.name}</span>
                <button
                  type="button"
                  onClick={() =>
                    setAttachments((prev) => prev.filter((item) => item.id !== att.id))
                  }
                  className="hover:text-rose-700 cursor-pointer"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </span>
            ))}
          </div>
        )}

        <div className="rounded-xl border border-slate-300 focus-within:border-blue-500 focus-within:ring-2 focus-within:ring-blue-100 bg-white transition-all">
          <textarea
            rows={2}
            value={inputText}
            onChange={(e) => setInputText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                void handleSend();
              }
            }}
            placeholder={`向 Gemini ${adapter.displayName} 下达指令（可拖入 PDF / 截图，Enter 发送）...`}
            className="w-full px-3 pt-2.5 pb-1 bg-transparent text-[14.5px] text-black placeholder:text-neutral-600 focus:outline-none resize-none"
          />
          <div className="px-2 pb-2 flex items-center justify-between gap-1.5">
            <div className="flex items-center gap-1 min-w-0 flex-1">
              <input
                ref={fileInputRef}
                type="file"
                multiple
                accept="image/*,.pdf,.csv,.txt,.md,.json"
                className="hidden"
                onChange={(e) => {
                  void handleFilesSelected(e.target.files);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                title="添加图片 / PDF / CSV / 文本附件"
                className="p-1.5 rounded-lg text-black hover:bg-slate-100 cursor-pointer shrink-0"
              >
                <Paperclip className="w-4 h-4" />
              </button>

              <button
                type="button"
                onClick={() => setShowSkillsMenu((v) => !v)}
                title="快捷技能模板"
                className={`p-1.5 rounded-lg cursor-pointer shrink-0 ${
                  showSkillsMenu
                    ? 'bg-blue-100 text-black'
                    : 'text-black hover:bg-slate-100'
                }`}
              >
                <Wand2 className="w-4 h-4" />
              </button>

              <button
                type="button"
                onClick={() => void handleToggleWebSearch()}
                title="切换 Google 联网检索"
                className={`inline-flex items-center gap-1 px-2 py-1 rounded-lg text-[13px] font-medium cursor-pointer shrink-0 border transition-colors ${
                  config?.enableWebSearch
                    ? 'bg-blue-100 border-blue-400 text-black'
                    : 'bg-white border-slate-300 text-black hover:bg-slate-100'
                }`}
              >
                <Globe className="w-3.5 h-3.5" />
                <span>联网</span>
              </button>

              {/* Antigravity-style Model + Thinking Effort Picker right in Composer Toolbar */}
              {config && (
                <ModelPickerPopover
                  config={config}
                  onConfigUpdated={(next) => {
                    setConfig(next);
                    showToast(`已切换：${next.activeModel} (${next.thinkingLevel})`);
                  }}
                  onOpenSettings={() => setShowSettings(true)}
                />
              )}
            </div>

            {isStreaming ? (
              <button
                type="button"
                onClick={handleStop}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-[13.5px] font-medium cursor-pointer shrink-0"
              >
                <Square className="w-3.5 h-3.5 fill-current" />
                <span>停止</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={() => void handleSend()}
                disabled={!inputText.trim() && attachments.length === 0}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-700 disabled:bg-slate-300 disabled:text-black text-white text-[13.5px] font-medium cursor-pointer shrink-0 transition-colors"
              >
                <Send className="w-3.5 h-3.5" />
                <span>发送</span>
              </button>
            )}
          </div>
        </div>
      </footer>

      {/* Help / Intro Modal triggered by '?' button in top bar */}
      {showHelp && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-[1px] flex items-center justify-center p-3"
          onClick={() => setShowHelp(false)}
        >
          <div
            className="bg-white rounded-xl shadow-xl border border-slate-300 w-full max-w-[380px] overflow-hidden text-black"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
              <div className="flex items-center gap-1.5 font-bold text-[15.5px] text-black">
                <Sparkles className="w-4 h-4 text-blue-600" />
                <span>Gemini {adapter.displayName} 智能代理</span>
              </div>
              <button
                type="button"
                onClick={() => setShowHelp(false)}
                className="p-1 rounded hover:bg-slate-200 text-black cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="p-4 space-y-3 text-[14px] text-black leading-relaxed">
              <p>
                原生理解当前文档结构，通过工具调用闭环精准编辑、校验公式、保留修订痕迹，并支持拖入 PDF/截图 与三端跨应用协同。
              </p>
              <ul className="list-disc pl-5 space-y-1.5 text-[13.5px]">
                <li>
                  <strong>Word</strong>：默认开启原生红线修订（Tracked Changes）与批注，支持点击引用芯片直达段落。
                </li>
                <li>
                  <strong>Excel</strong>：优先写入动态公式并自动重算审计错误，支持原生图表、透视表与一键撤销。
                </li>
                <li>
                  <strong>PowerPoint</strong>：自动提取母版主题色与字体，支持就地改字及原生可编辑图表页合成。
                </li>
                <li>
                  <strong>跨应用协同</strong>：点击顶部工作区图标，可在 Word / Excel / PPT 间无缝传递表格与摘要。
                </li>
              </ul>
            </div>
          </div>
        </div>
      )}

      {showSettings && config && (
        <SettingsModal
          config={config}
          onClose={() => setShowSettings(false)}
          onSaved={(next) => {
            setConfig(next);
            showToast('配置已保存至本机');
          }}
        />
      )}

      {showWorkspace && (
        <WorkspaceDrawer
          host={adapter.host}
          artifacts={workspaceArtifacts}
          selectionText={contextSnap.selectionText}
          onRefresh={refreshWorkspace}
          onInsertReference={(artifact) => {
            setInputText((prev) =>
              `${prev}${prev && !prev.endsWith(' ') ? ' ' : ''}请参考共享工作区素材 @「${artifact.title}」(id:${artifact.id}) `,
            );
          }}
          onClose={() => setShowWorkspace(false)}
        />
      )}
    </div>
  );
};
