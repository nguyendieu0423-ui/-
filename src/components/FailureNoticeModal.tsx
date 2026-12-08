import React, { useEffect, useState } from 'react';
import { Check, Copy, RotateCcw, X } from 'lucide-react';
import type { Candidate } from '../types/crm';
import {
  FAILURE_REASON_TAGS,
  buildFailureNoticeMessage,
  resolveDefaultFailureNoticeLang,
  resolveDefaultFailureNoticeStage,
  type FailureNoticeLang,
  type FailureNoticeStage,
} from '../utils/dailySpeedupHelpers';
import { copyTextSafely } from '../utils/crmHelpers';
import { getCandidateDisplayName } from '../i18n/crmTranslations';

interface FailureNoticeModalProps {
  isOpen: boolean;
  person: Candidate;
  uiLang: 'vi' | 'jp';
  onClose: () => void;
  onCopied: () => void;
}

export const FailureNoticeModal: React.FC<FailureNoticeModalProps> = ({
  isOpen,
  person,
  uiLang,
  onClose,
  onCopied,
}) => {
  const [stage, setStage] = useState<FailureNoticeStage>(() =>
    resolveDefaultFailureNoticeStage(person)
  );
  const [msgLang, setMsgLang] = useState<FailureNoticeLang>(() =>
    resolveDefaultFailureNoticeLang(person.nationality)
  );
  const [selectedReasonIds, setSelectedReasonIds] = useState<string[]>([]);
  const [text, setText] = useState<string>(() =>
    buildFailureNoticeMessage({
      person,
      stage: resolveDefaultFailureNoticeStage(person),
      lang: resolveDefaultFailureNoticeLang(person.nationality),
      selectedReasonIds: [],
    })
  );
  const [hasManualEdit, setHasManualEdit] = useState(false);

  useEffect(() => {
    const defaultStage = resolveDefaultFailureNoticeStage(person);
    const defaultLang = resolveDefaultFailureNoticeLang(person.nationality);
    setStage(defaultStage);
    setMsgLang(defaultLang);
    setSelectedReasonIds([]);
    setHasManualEdit(false);
    setText(
      buildFailureNoticeMessage({
        person,
        stage: defaultStage,
        lang: defaultLang,
        selectedReasonIds: [],
      })
    );
  }, [person]);

  useEffect(() => {
    if (!hasManualEdit) {
      setText(
        buildFailureNoticeMessage({
          person,
          stage,
          lang: msgLang,
          selectedReasonIds,
        })
      );
    }
  }, [person, stage, msgLang, selectedReasonIds, hasManualEdit]);

  if (!isOpen) return null;

  const displayName = getCandidateDisplayName(person, uiLang);

  const handleToggleReason = (tagId: string) => {
    setHasManualEdit(false);
    setSelectedReasonIds((prev) =>
      prev.includes(tagId) ? prev.filter((id) => id !== tagId) : [...prev, tagId]
    );
  };

  const handleResetTemplate = () => {
    setHasManualEdit(false);
    setText(
      buildFailureNoticeMessage({
        person,
        stage,
        lang: msgLang,
        selectedReasonIds,
      })
    );
  };

  const handleCopyAndClose = async () => {
    await copyTextSafely(text);
    onCopied();
    onClose();
  };

  return (
    <div className="fixed inset-0 z-[80] flex items-center justify-center bg-slate-900/50 p-3 sm:p-4 backdrop-blur-[1px]">
      <div className="flex max-h-[92vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-[#E2E8F0] bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-start justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5">
          <div className="min-w-0">
            <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-rose-700">
              💬{' '}
              {uiLang === 'jp'
                ? '不合格連絡文作成・編集モーダル'
                : 'Soạn tin nhắn báo kết quả Trượt (giữ chân ứng viên)'}
            </div>
            <h3 className="mt-0.5 truncate text-base font-bold text-[#0F172A]">
              {displayName}{' '}
              {person.nationality ? (
                <span className="ml-1 rounded border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-medium text-[#475569]">
                  {person.nationality}
                </span>
              ) : null}
            </h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="inline-flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-white px-2.5 py-1 text-xs font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
          >
            <X className="h-3.5 w-3.5" aria-hidden="true" />
            {uiLang === 'jp' ? '閉じる' : 'Đóng'}
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 space-y-4 overflow-y-auto p-4 sm:p-5 text-xs text-[#0F172A]">
          {/* Stage & Language Selectors */}
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <div>
              <div className="mb-1.5 text-[11px] font-bold text-[#475569]">
                {uiLang === 'jp' ? '選考結果の種類' : 'Loại kết quả trượt'}
              </div>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  onClick={() => {
                    setHasManualEdit(false);
                    setStage('document');
                  }}
                  className={`rounded-md border px-2.5 py-2 text-[11px] font-bold transition-colors cursor-pointer ${
                    stage === 'document'
                      ? 'border-rose-500 bg-rose-50 text-rose-800'
                      : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                  }`}
                >
                  📄 書類選考不合格
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setHasManualEdit(false);
                    setStage('interview');
                  }}
                  className={`rounded-md border px-2.5 py-2 text-[11px] font-bold transition-colors cursor-pointer ${
                    stage === 'interview'
                      ? 'border-rose-500 bg-rose-50 text-rose-800'
                      : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                  }`}
                >
                  🎤 企業面接不合格
                </button>
              </div>
            </div>

            <div>
              <div className="mb-1.5 text-[11px] font-bold text-[#475569]">
                {uiLang === 'jp' ? '送信言語' : 'Ngôn ngữ tin nhắn'}
              </div>
              <div className="grid grid-cols-2 gap-1.5">
                <button
                  type="button"
                  onClick={() => {
                    setHasManualEdit(false);
                    setMsgLang('vi');
                  }}
                  className={`rounded-md border px-2.5 py-2 text-[11px] font-bold transition-colors cursor-pointer ${
                    msgLang === 'vi'
                      ? 'border-emerald-600 bg-emerald-50 text-emerald-800'
                      : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                  }`}
                >
                  🇻🇳 Tiếng Việt
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setHasManualEdit(false);
                    setMsgLang('jp');
                  }}
                  className={`rounded-md border px-2.5 py-2 text-[11px] font-bold transition-colors cursor-pointer ${
                    msgLang === 'jp'
                      ? 'border-indigo-600 bg-indigo-50 text-indigo-800'
                      : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                  }`}
                >
                  🇯🇵 Tiếng Nhật
                </button>
              </div>
            </div>
          </div>

          {/* Optional Quick Reason Chips */}
          <div>
            <div className="mb-1.5 text-[11px] font-bold text-[#475569]">
              {uiLang === 'jp'
                ? '理由タグ（任意・クリックで文面に自然な表現を挿入）'
                : 'Tag lý do nhanh (tùy chọn — bấm để lồng khéo léo vào tin nhắn)'}
            </div>
            <div className="flex flex-wrap gap-1.5">
              {FAILURE_REASON_TAGS.map((tag) => {
                const active = selectedReasonIds.includes(tag.id);
                return (
                  <button
                    key={tag.id}
                    type="button"
                    onClick={() => handleToggleReason(tag.id)}
                    className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1 text-[11px] font-semibold transition-colors cursor-pointer ${
                      active
                        ? 'border-rose-500 bg-rose-50 text-rose-800'
                        : 'border-[#CBD5E1] bg-white text-[#475569] hover:border-rose-300'
                    }`}
                  >
                    {active ? <Check className="h-3 w-3" aria-hidden="true" /> : '+'} {tag.label}
                  </button>
                );
              })}
            </div>
          </div>

          {/* Editable Textarea */}
          <div>
            <div className="mb-1.5 flex items-center justify-between gap-2">
              <label className="text-[11px] font-bold text-[#0F172A]">
                📝{' '}
                {uiLang === 'jp'
                  ? '送信メッセージ（自由編集可）'
                  : 'Nội dung tin nhắn (chỉnh sửa tự do trước khi copy)'}
              </label>
              <button
                type="button"
                onClick={handleResetTemplate}
                className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-0.5 text-[10px] font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
              >
                <RotateCcw className="h-3 w-3" aria-hidden="true" />
                🔄 テンプレに戻す
              </button>
            </div>
            <textarea
              rows={8}
              value={text}
              onChange={(e) => {
                setHasManualEdit(true);
                setText(e.target.value);
              }}
              className="w-full rounded-lg border border-[#CBD5E1] bg-white p-3 text-xs leading-relaxed text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
            />
          </div>
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-end gap-2 border-t border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3">
          <button
            type="button"
            onClick={handleResetTemplate}
            className="inline-flex items-center gap-1 rounded-md border border-[#CBD5E1] bg-white px-3 py-2 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
          >
            <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
            🔄 テンプレに戻す
          </button>
          <button
            type="button"
            onClick={() => void handleCopyAndClose()}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-4 py-2 text-xs font-bold text-white shadow-xs hover:bg-[#15803D] cursor-pointer"
          >
            <Copy className="h-3.5 w-3.5" aria-hidden="true" />
            📋 コピーして閉じる
          </button>
        </div>
      </div>
    </div>
  );
};
