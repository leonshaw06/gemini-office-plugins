import React, { useEffect, useState } from 'react';
import { Lock, X } from 'lucide-react';
import { unlockPdfApi } from '../../core/api';

interface PdfPasswordModalProps {
  filePath?: string;
  onUnlocked: () => void;
  onClose: () => void;
}

export const PdfPasswordModal: React.FC<PdfPasswordModalProps> = ({
  filePath,
  onUnlocked,
  onClose,
}) => {
  const [password, setPassword] = useState('');
  const [submitting, setSubmitting] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  const handleSubmit = async () => {
    if (!password) {
      setError('请输入 PDF 打开密码');
      return;
    }
    setSubmitting(true);
    setError(null);
    try {
      const res = await unlockPdfApi({ filePath, password });
      if (res.ok && res.valid) {
        onUnlocked();
        onClose();
      } else {
        setError(res.error || '密码不正确，请重试');
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setSubmitting(false);
    }
  };

  const fileName = filePath ? filePath.split(/[/\\]/).pop() : '当前 PDF';

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/45 flex items-center justify-center p-4 text-black"
      onClick={() => {
        if (!submitting) onClose();
      }}
    >
      <div
        className="w-full max-w-[340px] bg-white rounded-xl shadow-xl border border-slate-300 overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-4 py-3 border-b border-slate-200 bg-slate-50 flex items-center justify-between">
          <div className="flex items-center gap-1.5 font-bold text-[14.5px]">
            <Lock className="w-4 h-4 text-violet-600" />
            <span>解锁加密 PDF</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1 rounded hover:bg-slate-200 cursor-pointer"
            title="取消 (Esc)"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-4 space-y-3">
          <p className="text-[13px] text-slate-700 leading-relaxed break-all">
            「{fileName}」已加密。密码仅在本次会话内存中缓存，不会写入磁盘或对话记录。
          </p>

          <input
            type="text"
            autoComplete="off"
            spellCheck={false}
            autoFocus
            style={{ WebkitTextSecurity: 'disc' } as React.CSSProperties}
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                void handleSubmit();
              }
            }}
            placeholder="输入打开密码…"
            className="w-full px-3 py-2 rounded-lg border border-slate-300 text-[13.5px] focus:outline-none focus:ring-2 focus:ring-violet-500"
          />

          {error && (
            <div className="text-[12.5px] text-rose-700 bg-rose-50 border border-rose-200 rounded px-2.5 py-1.5">
              {error}
            </div>
          )}

          <div className="flex justify-end gap-2 pt-1">
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1.5 rounded-lg border border-slate-300 text-[13px] hover:bg-slate-100 cursor-pointer"
            >
              取消
            </button>
            <button
              type="button"
              disabled={submitting}
              onClick={() => void handleSubmit()}
              className="px-3.5 py-1.5 rounded-lg bg-violet-600 text-white text-[13px] font-medium hover:bg-violet-700 cursor-pointer disabled:opacity-50"
            >
              {submitting ? '验证中…' : '解锁'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
