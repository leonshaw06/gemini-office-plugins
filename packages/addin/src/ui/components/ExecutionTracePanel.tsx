import React, { useEffect, useState } from 'react';
import {
  AlertCircle,
  Brain,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Loader2,
  Sparkles,
} from 'lucide-react';
import type { ApprovalDecision, UIMessageToolRecord } from '../../core/agentRunner';
import { ToolCallCard } from './ToolCallCard';

interface ExecutionTracePanelProps {
  thinking?: string;
  toolCalls?: UIMessageToolRecord[];
  isStreaming: boolean;
  hasFinalAnswerText: boolean;
  onDecide: (callId: string, decision: ApprovalDecision) => void;
  onPreviewImage?: (src: string, name: string) => void;
}

/**
 * Combines the model's Thinking trace and all Tool Call steps into a single
 * unified collapsible container:
 * - While actively running, shows a live single-line status indicator (and always
 *   surfaces any tool awaiting Review approval outside the fold).
 * - Once thinking & tool steps finish (or final answer begins), automatically
 *   collapses everything neatly into one compact summary bar.
 */
export const ExecutionTracePanel: React.FC<ExecutionTracePanelProps> = ({
  thinking,
  toolCalls = [],
  isStreaming,
  hasFinalAnswerText,
  onDecide,
  onPreviewImage,
}) => {
  const hasThinking = Boolean(thinking && thinking.trim().length > 0);
  const pendingApprovalTools = toolCalls.filter((tc) => tc.status === 'pending_approval');
  const runningTool = toolCalls.find((tc) => tc.status === 'running');
  const errorCount = toolCalls.filter((tc) => tc.status === 'error').length;
  const writeCount = toolCalls.filter(
    (tc) => tc.category === 'write' && tc.status === 'completed',
  ).length;

  const isWorking = isStreaming && (Boolean(runningTool) || !hasFinalAnswerText);

  const [expanded, setExpanded] = useState(false);
  const [thinkingDetailOpen, setThinkingDetailOpen] = useState(false);
  const [userInteracted, setUserInteracted] = useState(false);

  // Auto-collapse once thinking/tools finish (unless user explicitly clicked to open it)
  useEffect(() => {
    if (!isWorking && !userInteracted) {
      setExpanded(false);
    }
  }, [isWorking, userInteracted]);

  if (!hasThinking && toolCalls.length === 0) {
    return null;
  }

  const buildSummaryLabel = (): string => {
    if (runningTool) {
      return `正在执行：${runningTool.preview}`;
    }
    if (isWorking) {
      if (toolCalls.length > 0) {
        return `正在思考与分析（已完成 ${toolCalls.length} 步操作）...`;
      }
      return `正在深度思考${hasThinking ? `（${thinking!.length} 字）` : ''}...`;
    }

    const parts: string[] = [];
    if (hasThinking) {
      parts.push('思考');
    }
    if (toolCalls.length > 0) {
      parts.push(`${toolCalls.length} 步文档操作`);
    }

    const meta: string[] = [];
    if (writeCount > 0) meta.push(`含 ${writeCount} 处写入`);
    if (errorCount > 0) meta.push(`${errorCount} 步异常`);
    if (hasThinking && toolCalls.length === 0) meta.push(`${thinking!.length} 字`);

    const base = `已完成${parts.join('与 ')}`;
    return meta.length > 0 ? `${base}（${meta.join(' · ')}）` : base;
  };

  const handleToggle = () => {
    setUserInteracted(true);
    setExpanded((v) => !v);
  };

  return (
    <div className="space-y-1.5">
      {/* Any tool waiting for Review approval is ALWAYS shown directly outside the fold */}
      {pendingApprovalTools.length > 0 && (
        <div className="space-y-1.5">
          {pendingApprovalTools.map((tc) => (
            <ToolCallCard
              key={tc.request.id}
              record={tc}
              onDecide={(d) => onDecide(tc.request.id, d)}
              onPreviewImage={onPreviewImage}
            />
          ))}
        </div>
      )}

      {/* Unified collapsible accordion for Thinking + all Tool Steps */}
      <div
        className={`rounded-lg border overflow-hidden transition-colors ${
          errorCount > 0 && !isWorking
            ? 'border-amber-200 bg-amber-50/40'
            : isWorking
              ? 'border-blue-200/80 bg-blue-50/40'
              : 'border-slate-200/90 bg-slate-50/80'
        }`}
      >
        <button
          type="button"
          onClick={handleToggle}
          className="w-full px-3 py-2 flex items-center justify-between gap-2 text-left hover:bg-black/[0.02] cursor-pointer"
        >
          <span className="flex items-center gap-1.5 min-w-0 text-[13.5px] font-medium text-black">
            {isWorking ? (
              <Loader2 className="w-4 h-4 text-blue-600 animate-spin shrink-0" />
            ) : errorCount > 0 ? (
              <AlertCircle className="w-4 h-4 text-amber-600 shrink-0" />
            ) : (
              <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
            )}
            <span className="truncate">{buildSummaryLabel()}</span>
          </span>

          <span className="inline-flex items-center gap-1 text-[12.5px] text-black shrink-0">
            <span>{expanded ? '收起' : '详情'}</span>
            {expanded ? (
              <ChevronDown className="w-4 h-4" />
            ) : (
              <ChevronRight className="w-4 h-4" />
            )}
          </span>
        </button>

        {expanded && (
          <div className="px-2.5 pb-2.5 pt-2 border-t border-slate-200/70 bg-white/85 space-y-2">
            {hasThinking && (
              <div className="rounded-md bg-slate-50 border border-slate-200/90 overflow-hidden">
                <button
                  type="button"
                  onClick={() => setThinkingDetailOpen((v) => !v)}
                  className="w-full px-2.5 py-1.5 flex items-center justify-between text-[13px] text-black hover:bg-slate-100/70 cursor-pointer"
                >
                  <span className="inline-flex items-center gap-1.5 font-medium">
                    <Brain className="w-3.5 h-3.5 text-indigo-600" />
                    <span>深度思考原文（{thinking!.length} 字）</span>
                  </span>
                  {thinkingDetailOpen ? (
                    <ChevronDown className="w-3.5 h-3.5 text-black" />
                  ) : (
                    <ChevronRight className="w-3.5 h-3.5 text-black" />
                  )}
                </button>
                {thinkingDetailOpen && (
                  <div className="px-2.5 pb-2.5 pt-1.5 text-[13px] text-black whitespace-pre-wrap border-t border-slate-200/70 max-h-52 overflow-y-auto leading-relaxed">
                    {thinking}
                  </div>
                )}
              </div>
            )}

            {toolCalls.length > 0 && (
              <div className="space-y-1.5">
                {toolCalls.map((tc) => (
                  <ToolCallCard
                    key={tc.request.id}
                    record={tc}
                    onDecide={
                      tc.status === 'pending_approval'
                        ? (d) => onDecide(tc.request.id, d)
                        : undefined
                    }
                    onPreviewImage={onPreviewImage}
                  />
                ))}
              </div>
            )}

            {!hasThinking && toolCalls.length === 0 && (
              <div className="flex items-center gap-1 text-[13px] text-black px-1 py-0.5">
                <Sparkles className="w-3.5 h-3.5" />
                <span>暂无详细步骤</span>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
};
