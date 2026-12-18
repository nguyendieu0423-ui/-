import React, { useEffect, useRef, useState } from 'react';
import { Plus, Trash2, X } from 'lucide-react';
import type { CustomDropdownCategory } from '../types/crm';

interface CustomOptionPopoverButtonProps {
  category: CustomDropdownCategory;
  label: string;
  customItems: readonly string[];
  onAdd: (category: CustomDropdownCategory, value: string) => boolean;
  onDelete: (category: CustomDropdownCategory, value: string) => void;
  uiLang: 'vi' | 'jp';
  compact?: boolean;
  placeholder?: string;
  align?: 'left' | 'right';
}

export const CustomOptionPopoverButton: React.FC<CustomOptionPopoverButtonProps> = ({
  category,
  label,
  customItems,
  onAdd,
  onDelete,
  uiLang,
  compact = true,
  placeholder,
  align = 'left',
}) => {
  const [open, setOpen] = useState(false);
  const [draft, setDraft] = useState('');
  const wrapRef = useRef<HTMLDivElement | null>(null);
  const inputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (!open) return;
    const handleClickOutside = (ev: MouseEvent) => {
      if (wrapRef.current && !wrapRef.current.contains(ev.target as Node)) {
        setOpen(false);
      }
    };
    const handleEscape = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        setOpen(false);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    document.addEventListener('keydown', handleEscape);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
      document.removeEventListener('keydown', handleEscape);
    };
  }, [open]);

  useEffect(() => {
    if (open) {
      const timer = window.setTimeout(() => {
        inputRef.current?.focus();
      }, 20);
      return () => window.clearTimeout(timer);
    }
  }, [open]);

  const submitAdd = () => {
    const trimmed = draft.trim();
    if (!trimmed) return;
    const added = onAdd(category, trimmed);
    if (added) {
      setDraft('');
    }
  };

  return (
    <div ref={wrapRef} className="relative inline-flex items-center shrink-0">
      <button
        type="button"
        onClick={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setOpen((prev) => !prev);
        }}
        title={
          uiLang === 'jp'
            ? `${label}の選択肢を追加・管理`
            : `Thêm / xóa mục tùy chỉnh cho ${label}`
        }
        className={`inline-flex items-center gap-1 rounded-md border border-dashed border-emerald-400 bg-emerald-50/70 font-semibold text-emerald-800 transition-colors hover:border-emerald-500 hover:bg-emerald-100 whitespace-nowrap cursor-pointer ${
          compact ? 'px-1.5 py-1 text-[11px]' : 'px-2 py-1 text-xs'
        }`}
      >
        <Plus className="h-3 w-3 shrink-0" />
        <span>{compact ? '追加' : uiLang === 'jp' ? '＋追加' : 'Thêm mục'}</span>
        {customItems.length > 0 && (
          <span className="rounded bg-emerald-600 px-1 text-[9px] font-bold text-white tabular-nums">
            {customItems.length}
          </span>
        )}
      </button>

      {open && (
        <div
          onClick={(e) => e.stopPropagation()}
          className={`absolute top-full z-[80] mt-1.5 w-64 rounded-lg border border-[#CBD5E1] bg-white p-2.5 shadow-xl ${
            align === 'right' ? 'right-0' : 'left-0'
          }`}
        >
          <div className="mb-2 flex items-center justify-between gap-2 border-b border-slate-100 pb-1.5">
            <span className="truncate text-[11px] font-bold text-[#0F172A]">
              {label}（{uiLang === 'jp' ? 'カスタム項目' : 'Mục tự thêm'}）
            </span>
            <button
              type="button"
              onClick={() => setOpen(false)}
              className="rounded p-0.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
              aria-label="Close"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>

          <div className="flex items-center gap-1.5">
            <input
              ref={inputRef}
              type="text"
              value={draft}
              onChange={(e) => setDraft(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  e.preventDefault();
                  e.stopPropagation();
                  submitAdd();
                }
              }}
              placeholder={
                placeholder || (uiLang === 'jp' ? '新しい項目名を入力...' : 'Nhập tên mục mới...')
              }
              className="min-w-0 flex-1 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 text-xs text-[#0F172A] focus:border-emerald-500 focus:bg-white focus:outline-none"
            />
            <button
              type="button"
              onClick={submitAdd}
              disabled={!draft.trim()}
              className="shrink-0 rounded bg-[#16A34A] px-2.5 py-1 text-[11px] font-bold text-white hover:bg-[#15803D] disabled:cursor-not-allowed disabled:opacity-45 cursor-pointer"
            >
              {uiLang === 'jp' ? '追加' : 'Thêm'}
            </button>
          </div>

          <div className="mt-2 max-h-40 space-y-1 overflow-y-auto">
            {customItems.length === 0 ? (
              <p className="py-1 text-[10.5px] text-[#64748B]">
                {uiLang === 'jp'
                  ? '追加済みのカスタム項目はありません（既定項目は常に保持されます）。'
                  : 'Chưa có mục tự thêm nào (các mục mặc định luôn được giữ nguyên).'}
              </p>
            ) : (
              customItems.map((item) => (
                <div
                  key={item}
                  className="flex items-center justify-between gap-2 rounded border border-slate-200 bg-slate-50 px-2 py-1 text-[11px] text-[#0F172A]"
                >
                  <span className="truncate font-medium" title={item}>
                    {item}
                  </span>
                  <button
                    type="button"
                    onClick={() => onDelete(category, item)}
                    title={uiLang === 'jp' ? `${item}を削除` : `Xóa ${item}`}
                    className="shrink-0 rounded p-0.5 text-rose-600 hover:bg-rose-100 cursor-pointer"
                  >
                    <Trash2 className="h-3 w-3" />
                  </button>
                </div>
              ))
            )}
          </div>
        </div>
      )}
    </div>
  );
};
