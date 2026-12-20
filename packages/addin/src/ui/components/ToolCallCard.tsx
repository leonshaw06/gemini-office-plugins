import React, { useState } from 'react';
import {
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Loader2,
  ShieldAlert,
  Wrench,
  XCircle,
  Ban,
} from 'lucide-react';
import type { ApprovalDecision, UIMessageToolRecord } from '../../core/agentRunner';

interface ToolCallCardProps {
  record: UIMessageToolRecord;
  onDecide?: (decision: ApprovalDecision) => void;
}

export const ToolCallCard: React.FC<ToolCallCardProps> = ({ record, onDecide }) => {
  const [expanded, setExpanded] = useState(record.status === 'pending_approval');

  const isPending = record.status === 'pending_approval';
  const isRunning = record.status === 'running';
  const isOk = record.status === 'completed';
  const isRejected = record.status === 'rejected';
  const isError = record.status === 'error';

  const borderCls = isPending
    ? 'border-amber-300 bg-amber-50/70'
    : isError
      ? 'border-rose-200 bg-rose-50/50'
      : isRejected
        ? 'border-slate-200 bg-slate-100/70'
        : 'border-slate-200 bg-slate-50/80';

  return (
    <div className={`rounded-lg border text-[13.5px] text-black overflow-hidden transition-colors ${borderCls}`}>
      <button
        type="button"
        onClick={() => setExpanded((v) => !v)}
        className="w-full flex items-center gap-2 px-2.5 py-2 text-left hover:bg-black/[0.02] cursor-pointer"
      >
        {isRunning && <Loader2 className="w-4 h-4 text-blue-600 animate-spin shrink-0" />}
        {isPending && <ShieldAlert className="w-4 h-4 text-amber-600 shrink-0" />}
        {isOk && <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />}
        {isRejected && <Ban className="w-4 h-4 text-black shrink-0" />}
        {isError && <XCircle className="w-4 h-4 text-rose-600 shrink-0" />}

        <div className="min-w-0 flex-1">
          <div className="flex items-center gap-1.5">
            <span className="font-medium text-black truncate">{record.preview}</span>
            {record.category === 'write' && (
              <span className="px-1.5 py-0.5 rounded text-[12px] font-medium bg-amber-100 text-black shrink-0">
                写入
              </span>
            )}
          </div>
          {record.result?.summary && (
            <div className="text-[12.5px] text-black truncate mt-0.5">{record.result.summary}</div>
          )}
          {record.result?.error && (
            <div className="text-[12.5px] text-rose-700 truncate mt-0.5">{record.result.error}</div>
          )}
        </div>

        <span className="text-black shrink-0">
          {expanded ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
        </span>
      </button>

      {isPending && onDecide && (
        <div className="px-2.5 pb-2.5 pt-1.5 flex flex-wrap items-center gap-2 border-t border-amber-200/70 bg-amber-50/90">
          <button
            type="button"
            onClick={() => onDecide('approve')}
            className="px-3 py-1 rounded-md bg-blue-600 text-white font-medium hover:bg-blue-700 cursor-pointer text-[13px]"
          >
            批准执行
          </button>
          <button
            type="button"
            onClick={() => onDecide('approve_all')}
            className="px-2.5 py-1 rounded-md bg-white border border-blue-300 text-black font-medium hover:bg-blue-50 cursor-pointer text-[13px]"
          >
            本轮全部批准
          </button>
          <button
            type="button"
            onClick={() => onDecide('reject')}
            className="px-2.5 py-1 rounded-md bg-white border border-slate-300 text-black hover:bg-slate-100 cursor-pointer text-[13px]"
          >
            拒绝
          </button>
        </div>
      )}

      {expanded && (
        <div className="px-2.5 py-2 border-t border-slate-200/80 bg-white/90 space-y-1.5">
          <div className="flex items-center gap-1 text-[12px] text-black">
            <Wrench className="w-3.5 h-3.5" />
            <span>{record.request.name}</span>
          </div>
          <pre className="text-[12.5px] bg-slate-900 text-white p-2 rounded overflow-x-auto max-h-40">
            {JSON.stringify(record.request.args, null, 2)}
          </pre>
          {record.result && (
            <div className="space-y-0.5">
              <div className="text-[12px] text-black font-medium">
                {record.result.ok ? '执行返回' : '错误信息'}
              </div>
              <pre className="text-[12.5px] bg-slate-100 text-black p-2 rounded overflow-x-auto max-h-40">
                {record.result.ok
                  ? JSON.stringify(record.result.output, null, 2)?.slice(0, 2000)
                  : record.result.error}
              </pre>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
