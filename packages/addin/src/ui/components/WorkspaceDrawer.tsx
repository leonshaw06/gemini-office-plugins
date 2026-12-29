import React, { useEffect, useState } from 'react';
import {
  AtSign,
  FileText,
  Layers,
  PlusCircle,
  Presentation,
  RefreshCw,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import type { CitationTarget, OfficeHostType, WorkspaceArtifact } from '@gemini-office/shared';
import { deleteWorkspaceArtifact, pushWorkspaceArtifact } from '../../core/api';
import { MarkdownWithCitations } from './MarkdownWithCitations';

interface WorkspaceDrawerProps {
  host: OfficeHostType;
  artifacts: WorkspaceArtifact[];
  selectionText?: string;
  onRefresh: () => Promise<void>;
  onInsertReference: (artifact: WorkspaceArtifact) => void;
  onCitationClick?: (target: CitationTarget) => void;
  onClose: () => void;
}

function HostPill({ host }: { host: OfficeHostType }) {
  if (host === 'word') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[12px] font-medium bg-blue-50 text-black border border-blue-200">
        <FileText className="w-3 h-3 text-blue-600" /> Word
      </span>
    );
  }
  if (host === 'excel') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[12px] font-medium bg-emerald-50 text-black border border-emerald-200">
        <Table2 className="w-3 h-3 text-emerald-600" /> Excel
      </span>
    );
  }
  if (host === 'powerpoint') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[12px] font-medium bg-orange-50 text-black border border-orange-200">
        <Presentation className="w-3 h-3 text-orange-600" /> PPT
      </span>
    );
  }
  if (host === 'pdf') {
    return (
      <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[12px] font-medium bg-violet-50 text-black border border-violet-200">
        <FileText className="w-3 h-3 text-violet-600" /> PDF
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded text-[12px] font-medium bg-slate-100 text-black">
      共享
    </span>
  );
}

export const WorkspaceDrawer: React.FC<WorkspaceDrawerProps> = ({
  host,
  artifacts,
  selectionText,
  onRefresh,
  onInsertReference,
  onCitationClick,
  onClose,
}) => {
  const [pushing, setPushing] = useState(false);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  const handlePushSelection = async () => {
    if (!selectionText?.trim()) return;
    setPushing(true);
    try {
      const now = new Date();
      const timeLabel = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
      await pushWorkspaceArtifact({
        title: `${host.toUpperCase()} 选区片段 (${timeLabel})`,
        sourceHost: host,
        kind: host === 'excel' ? 'table' : 'text',
        content: selectionText.trim(),
      });
      await onRefresh();
    } finally {
      setPushing(false);
    }
  };

  const handleDelete = async (id: string) => {
    await deleteWorkspaceArtifact(id);
    await onRefresh();
  };

  return (
    <div className="fixed inset-0 z-40 bg-slate-900/35 flex justify-end text-black">
      <div className="w-full max-w-[360px] h-full bg-white shadow-xl border-l border-slate-300 flex flex-col">
        <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
          <div className="flex items-center gap-1.5 font-bold text-black text-[15px]">
            <Layers className="w-4 h-4 text-blue-600" />
            <span>跨应用共享工作区</span>
          </div>
          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => void onRefresh()}
              title="刷新工作区"
              className="p-1.5 rounded hover:bg-slate-200 text-black cursor-pointer"
            >
              <RefreshCw className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 rounded hover:bg-slate-200 text-black cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="px-3.5 py-2.5 bg-blue-50/70 border-b border-blue-200 text-[13px] text-black flex items-center justify-between gap-2">
          <span>在 Word / Excel / PPT / PDF 间共享表格、摘要与大纲</span>
          {selectionText?.trim() && (
            <button
              type="button"
              onClick={handlePushSelection}
              disabled={pushing}
              className="shrink-0 inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-blue-600 text-white text-[12.5px] font-medium hover:bg-blue-700 cursor-pointer disabled:opacity-50"
            >
              <PlusCircle className="w-3.5 h-3.5" />
              推送选区
            </button>
          )}
        </div>

        <div className="flex-1 overflow-y-auto p-3 space-y-2.5">
          {artifacts.length === 0 ? (
            <div className="text-center py-10 px-4 text-[13.5px] text-black leading-relaxed">
              工作区暂无素材。你可以在 Excel 中让 AI「分析并推送汇总表到工作区」，再切换到 PPT 或 Word 中直接引用生成图表与报告。
            </div>
          ) : (
            artifacts.map((item) => (
              <div
                key={item.id}
                className="p-3 rounded-lg border border-slate-300 bg-slate-50/60 hover:border-blue-400 transition-colors space-y-2"
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="font-semibold text-black text-[14px] truncate">{item.title}</div>
                    <div className="flex items-center gap-2 mt-1">
                      <HostPill host={item.sourceHost} />
                      <span className="text-[12px] text-black">{item.kind}</span>
                      <span className="text-[12px] text-black">
                        {new Date(item.updatedAt).toLocaleTimeString([], {
                          hour: '2-digit',
                          minute: '2-digit',
                        })}
                      </span>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => void handleDelete(item.id)}
                    className="p-1 text-black hover:text-rose-700 cursor-pointer"
                    title="删除"
                  >
                    <Trash2 className="w-4 h-4" />
                  </button>
                </div>

                <div className="max-h-32 overflow-y-auto rounded bg-white/80 border border-slate-200/80 px-2 py-1.5 text-[12.5px] leading-snug [&_.md-content]:text-[12.5px]">
                  <MarkdownWithCitations
                    text={item.content.slice(0, 1200)}
                    onCitationClick={(target) => {
                      onCitationClick?.(target);
                    }}
                  />
                </div>

                <button
                  type="button"
                  onClick={() => {
                    onInsertReference(item);
                    onClose();
                  }}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-white border border-slate-300 hover:border-blue-400 text-[13px] font-medium text-black cursor-pointer"
                >
                  <AtSign className="w-3.5 h-3.5" />
                  在对话中引用
                </button>
              </div>
            ))
          )}
        </div>
      </div>
    </div>
  );
};
