import React, { useEffect, useState } from 'react';
import { Check, Copy, Loader2, RotateCcw, Sparkles, X } from 'lucide-react';
import { copyTextSafely } from '../utils/crmHelpers';
import { sanitizeEigyoShareMessage } from '../utils/eigyoMessageSanitizer';

export interface EigyoPresetOption {
  id: string;
  label: string;
  title?: string;
}

export interface EigyoRewriteMetadata {
  companyName?: string;
  candidateName?: string;
  peopleCount?: number;
  status?: string;
  dateStr?: string;
  daysElapsed?: number;
  formTypeLabel?: string;
}

interface EigyoMessageComposerProps {
  title?: string;
  subtitle?: string;
  value: string;
  onChange: (nextValue: string) => void;
  initialText: string;
  presets: EigyoPresetOption[];
  activePresetId?: string;
  onSelectPreset: (presetId: string) => void;
  onReset?: () => void;
  contextType: 'nyukan' | 'followup';
  metadata?: EigyoRewriteMetadata;
  lang?: 'vi' | 'jp';
  rows?: number;
  onNotify?: (message: string, type?: 'success' | 'error' | 'info') => void;
  onCopySuccess?: () => void;
  extraHeaderRight?: React.ReactNode;
}

export const EigyoMessageComposer: React.FC<EigyoMessageComposerProps> = ({
  title,
  subtitle,
  value,
  onChange,
  initialText,
  presets,
  activePresetId,
  onSelectPreset,
  onReset,
  contextType,
  metadata,
  lang = 'vi',
  rows = 6,
  onNotify,
  onCopySuccess,
  extraHeaderRight,
}) => {
  const isJp = lang === 'jp';
  const [customInstruction, setCustomInstruction] = useState('');
  const [isRewriting, setIsRewriting] = useState(false);
  const [rewriteError, setRewriteError] = useState('');
  const [justCopied, setJustCopied] = useState(false);

  useEffect(() => {
    if (!justCopied) return;
    const timer = window.setTimeout(() => setJustCopied(false), 1800);
    return () => window.clearTimeout(timer);
  }, [justCopied]);

  const handleCopy = async () => {
    const textToCopy = value.trim();
    if (!textToCopy) {
      onNotify?.(
        isJp ? 'コピーする本文が空です。' : 'Nội dung tin nhắn đang trống.',
        'info'
      );
      return;
    }
    const ok = await copyTextSafely(value);
    if (ok) {
      setJustCopied(true);
      onCopySuccess?.();
      onNotify?.(
        isJp
          ? '📋 営業共有メッセージをコピーしました！'
          : '📋 Đã sao chép tin nhắn gửi Eigyo!',
        'success'
      );
    } else {
      onNotify?.(
        isJp ? '⚠️ コピーに失敗しました' : '⚠️ Không thể sao chép tự động',
        'error'
      );
    }
  };

  const handleReset = () => {
    setRewriteError('');
    if (onReset) {
      onReset();
    } else {
      onChange(initialText);
    }
    onNotify?.(
      isJp ? '🔄 初期文面に戻しました' : '🔄 Đã khôi phục mẫu tin nhắn gốc',
      'info'
    );
  };

  const handleAiRewrite = async () => {
    const trimmedInstruction = customInstruction.trim();
    if (!trimmedInstruction) {
      setRewriteError(
        isJp
          ? '修正の要望を入力してください（例：もう少し丁寧に）'
          : 'Vui lòng nhập yêu cầu chỉnh sửa trước khi bấm.'
      );
      return;
    }
    if (!value.trim()) {
      setRewriteError(
        isJp ? '書き換え対象の文面が空です。' : 'Nội dung văn bản hiện tại đang trống.'
      );
      return;
    }

    setIsRewriting(true);
    setRewriteError('');
    try {
      const resp = await fetch('/api/gemini/rewrite-eigyo-message', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          currentText: value,
          instruction: trimmedInstruction,
          contextType,
          metadata,
        }),
      });
      const payload = (await resp.json().catch(() => ({}))) as {
        rewrittenText?: string;
        error?: string;
      };
      if (!resp.ok) {
        throw new Error(payload.error || `HTTP ${resp.status}`);
      }
      if (!payload.rewrittenText || !payload.rewrittenText.trim()) {
        throw new Error(
          isJp ? 'AIから有効な文面が返されませんでした。' : 'AI không trả về nội dung mới.'
        );
      }
      const cleanedRewritten = sanitizeEigyoShareMessage(payload.rewrittenText);
      onChange(cleanedRewritten || payload.rewrittenText.trim());
      onNotify?.(
        isJp
          ? '✨ ご要望に合わせて文面を書き換えました！内容をご確認のうえコピーしてください。'
          : '✨ Đã viết lại tin nhắn theo yêu cầu! Hãy kiểm tra lại rồi bấm copy.',
        'success'
      );
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : isJp
          ? 'AI書き換え中にエラーが発生しました。'
          : 'Lỗi khi gọi AI viết lại tin nhắn.';
      setRewriteError(msg);
      onNotify?.(msg, 'error');
    } finally {
      setIsRewriting(false);
    }
  };

  return (
    <div className="rounded-xl border border-emerald-200 bg-emerald-50/50 p-3.5 space-y-2.5 text-xs">
      {/* Header Row */}
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div className="min-w-0">
          <div className="font-bold text-emerald-950">
            {title ||
              (isJp
                ? '📨 営業共有メッセージ（プレビュー＆直接編集）'
                : '📨 Xem trước & Chỉnh sửa tin nhắn gửi Eigyo')}
          </div>
          {subtitle && <div className="text-[11px] text-[#475569] mt-0.5">{subtitle}</div>}
        </div>
        <div className="flex flex-wrap items-center gap-1.5">
          {extraHeaderRight}
          <button
            type="button"
            onClick={handleReset}
            className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#334155] hover:bg-slate-50 cursor-pointer"
          >
            <RotateCcw className="h-3 w-3" aria-hidden="true" />
            🔄 初期文面に戻す
          </button>
          <button
            type="button"
            onClick={() => void handleCopy()}
            className={`inline-flex items-center gap-1 rounded-lg px-3 py-1.5 text-[11px] font-bold transition-colors cursor-pointer ${
              justCopied
                ? 'bg-emerald-700 text-white'
                : 'bg-[#16A34A] text-white hover:bg-[#15803D]'
            }`}
          >
            {justCopied ? (
              <Check className="h-3.5 w-3.5" aria-hidden="true" />
            ) : (
              <Copy className="h-3.5 w-3.5" aria-hidden="true" />
            )}
            📋 この内容をコピー
          </button>
        </div>
      </div>

      {/* 1-Click Quick Preset Row */}
      {presets.length > 0 && (
        <div className="space-y-1">
          <div className="text-[10px] font-semibold text-emerald-900">
            {isJp
              ? 'ワンクリック文面アレンジ提案（状況に合わせて切替）：'
              : 'Gợi ý chuyển nhanh mẫu câu 1-click (ワンクリック文面アレンジ提案):'}
          </div>
          <div className="flex flex-wrap gap-1.5">
            {presets.map((preset) => {
              const isActive = activePresetId === preset.id;
              return (
                <button
                  key={preset.id}
                  type="button"
                  title={preset.title}
                  onClick={() => {
                    setRewriteError('');
                    onSelectPreset(preset.id);
                  }}
                  className={`rounded-lg border px-2.5 py-1 text-[11px] font-semibold transition-colors cursor-pointer ${
                    isActive
                      ? 'border-[#16A34A] bg-[#16A34A] text-white shadow-xs'
                      : 'border-emerald-200 bg-white text-emerald-900 hover:border-emerald-400 hover:bg-emerald-50'
                  }`}
                >
                  {preset.label}
                </button>
              );
            })}
          </div>
        </div>
      )}

      {/* Editable Preview Textarea */}
      <div className="space-y-1.5">
        <div className="flex flex-wrap items-center justify-between gap-2 text-[10px] font-semibold text-emerald-900">
          <span>
            ✏️{' '}
            {isJp
              ? '送信前に内容を直接編集できます（下の枠内をクリックして修正可能）'
              : 'Có thể đọc lại và chỉnh sửa trực tiếp từng chữ trong khung bên dưới trước khi bấm Copy'}
          </span>
          <span className="font-mono text-[#64748B] tabular-nums">
            {value.length}文字
          </span>
        </div>
        <textarea
          rows={Math.max(rows, 8)}
          value={value}
          onChange={(e) => onChange(e.target.value)}
          className="w-full rounded-lg border border-emerald-300 bg-white p-2.5 text-xs leading-relaxed text-[#0F172A] focus:border-[#16A34A] focus:ring-2 focus:ring-emerald-200 focus:outline-none"
        />
        <div className="flex justify-end">
          <button
            type="button"
            onClick={() => void handleCopy()}
            className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-1.5 text-[11px] font-bold transition-colors cursor-pointer ${
              justCopied
                ? 'bg-emerald-700 text-white'
                : 'bg-[#16A34A] text-white hover:bg-[#15803D]'
            }`}
          >
            {justCopied ? (
              <Check className="h-3.5 w-3.5" aria-hidden="true" />
            ) : (
              <Copy className="h-3.5 w-3.5" aria-hidden="true" />
            )}
            {justCopied ? '✅ コピーしました' : '📋 コピーする'}
          </button>
        </div>
      </div>

      {/* Custom Instruction AI Rewrite Bar */}
      <div className="rounded-lg border border-indigo-200 bg-white p-2.5 space-y-1.5">
        <div className="text-[10px] font-semibold text-indigo-950">
          {isJp
            ? '✨ カスタム指示でAI書き換え（日本語・ベトナム語どちらでもOK）：'
            : '✨ Yêu cầu AI chỉnh lại câu chữ theo ý muốn (nhập tiếng Việt hoặc tiếng Nhật):'}
        </div>
        <div className="flex flex-col gap-2 sm:flex-row">
          <input
            type="text"
            value={customInstruction}
            disabled={isRewriting}
            onChange={(e) => {
              setCustomInstruction(e.target.value);
              if (rewriteError) setRewriteError('');
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.nativeEvent.isComposing) {
                e.preventDefault();
                void handleAiRewrite();
              }
            }}
            placeholder="✏️ 修正の要望を入力（例：もう少し丁寧に、〇〇の件も追記して、短くまとめて…）"
            className="flex-1 rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-indigo-500 focus:bg-white focus:outline-none disabled:opacity-60"
          />
          <button
            type="button"
            disabled={isRewriting || !customInstruction.trim()}
            onClick={() => void handleAiRewrite()}
            className="inline-flex items-center justify-center gap-1.5 rounded-lg bg-indigo-600 px-3 py-1.5 text-[11px] font-bold text-white hover:bg-indigo-700 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            {isRewriting ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
            ) : (
              <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
            )}
            ✨ 文面を書き換える
          </button>
        </div>
        {rewriteError && (
          <div className="rounded border border-rose-200 bg-rose-50 px-2.5 py-1 text-[11px] font-medium text-rose-700">
            {rewriteError}
          </div>
        )}
      </div>
    </div>
  );
};

interface EigyoMessagePreviewModalProps {
  isOpen: boolean;
  onClose: () => void;
  modalTitle: string;
  modalSubtitle?: string;
  value: string;
  onChange: (nextValue: string) => void;
  initialText: string;
  presets: EigyoPresetOption[];
  activePresetId?: string;
  onSelectPreset: (presetId: string) => void;
  onReset?: () => void;
  contextType: 'nyukan' | 'followup';
  metadata?: EigyoRewriteMetadata;
  lang?: 'vi' | 'jp';
  onNotify?: (message: string, type?: 'success' | 'error' | 'info') => void;
  onCopySuccess?: () => void;
  extraHeaderRight?: React.ReactNode;
  extraFooter?: React.ReactNode;
}

export const EigyoMessagePreviewModal: React.FC<EigyoMessagePreviewModalProps> = ({
  isOpen,
  onClose,
  modalTitle,
  modalSubtitle,
  extraHeaderRight,
  extraFooter,
  ...composerProps
}) => {
  if (!isOpen) return null;

  return (
    <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]">
      <div className="max-h-[92vh] w-full max-w-2xl overflow-y-auto rounded-2xl border border-[#E2E8F0] bg-white shadow-2xl">
        <div className="flex items-center justify-between gap-3 border-b border-[#E2E8F0] px-5 py-3.5">
          <div className="min-w-0">
            <h3 className="truncate text-sm font-bold text-[#0F172A]">{modalTitle}</h3>
            {modalSubtitle && (
              <p className="mt-0.5 truncate text-[11px] text-[#64748B]">{modalSubtitle}</p>
            )}
          </div>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex items-center gap-1 rounded-lg border border-[#E2E8F0] bg-white px-2.5 py-1 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
          >
            <X className="h-3.5 w-3.5" aria-hidden="true" />
            {composerProps.lang === 'jp' ? '閉じる' : 'Đóng'}
          </button>
        </div>

        <div className="space-y-3 p-4 sm:p-5">
          <EigyoMessageComposer
            {...composerProps}
            extraHeaderRight={extraHeaderRight}
            rows={7}
          />
          {extraFooter}
        </div>
      </div>
    </div>
  );
};
