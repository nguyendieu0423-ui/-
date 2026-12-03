import React, { useEffect, useState } from 'react';
import {
  AlertTriangle,
  Brain,
  Copy,
  Loader2,
  Save,
  Sparkles,
  X,
} from 'lucide-react';
import type { CandidateReplyInsight } from '../types/crm';
import type { UiLang } from '../i18n/crmTranslations';
import { copyTextSafely } from '../utils/crmHelpers';
import {
  analyzeCandidateReplyByRules,
  type ObservedReplySpeed,
} from '../utils/replyPersonalityAnalyzer';

interface ReplyPersonalityModalProps {
  isOpen: boolean;
  uiLang: UiLang;
  candidateName: string;
  initialText?: string;
  existingInsight?: CandidateReplyInsight;
  getIdToken?: () => Promise<string | null>;
  onClose: () => void;
  onSaveInsight?: (insight: CandidateReplyInsight) => void;
  onNotify: (msg: string) => void;
}

export const ReplyPersonalityModal: React.FC<ReplyPersonalityModalProps> = ({
  isOpen,
  uiLang,
  candidateName,
  initialText = '',
  existingInsight,
  getIdToken,
  onClose,
  onSaveInsight,
  onNotify,
}) => {
  const isJp = uiLang === 'jp';
  const [replyText, setReplyText] = useState<string>(initialText);
  const [observedSpeed, setObservedSpeed] = useState<ObservedReplySpeed>('auto');
  const [insight, setInsight] = useState<CandidateReplyInsight | null>(
    existingInsight || null
  );
  const [aiLoading, setAiLoading] = useState<boolean>(false);
  const [aiError, setAiError] = useState<string | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    setReplyText(initialText || existingInsight?.rawSample || '');
    setObservedSpeed('auto');
    setAiError(null);
    if (existingInsight) {
      setInsight(existingInsight);
    } else if (initialText.trim()) {
      setInsight(
        analyzeCandidateReplyByRules({
          candidateName,
          replyText: initialText,
          observedSpeed: 'auto',
        })
      );
    } else {
      setInsight(null);
    }
  }, [isOpen, initialText, existingInsight, candidateName]);

  if (!isOpen) return null;

  const handleRunRuleAnalysis = () => {
    setAiError(null);
    if (!replyText.trim()) {
      onNotify(
        isJp
          ? '⚠️ 分析する候補者の返信メッセージを入力してください'
          : '⚠️ Vui lòng dán nội dung tin nhắn trả lời của ứng viên'
      );
      return;
    }
    const res = analyzeCandidateReplyByRules({
      candidateName,
      replyText,
      observedSpeed,
    });
    setInsight(res);
  };

  const handleRunGeminiAnalysis = async () => {
    if (!replyText.trim()) {
      onNotify(
        isJp
          ? '⚠️ 分析する候補者の返信メッセージを入力してください'
          : '⚠️ Vui lòng dán nội dung tin nhắn trả lời của ứng viên'
      );
      return;
    }
    setAiLoading(true);
    setAiError(null);
    try {
      const token = getIdToken ? await getIdToken() : null;
      const headers: Record<string, string> = { 'Content-Type': 'application/json' };
      if (token) headers.Authorization = `Bearer ${token}`;
      const resp = await fetch('/api/gemini/analyze-candidate-reply', {
        method: 'POST',
        headers,
        body: JSON.stringify({
          candidateName,
          replyText: replyText.trim(),
          observedSpeed,
        }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok || !data?.insight) {
        throw new Error(data?.error || `HTTP ${resp.status}`);
      }
      setInsight(data.insight as CandidateReplyInsight);
      onNotify(
        isJp
          ? '🤖 AIによる性格・志望度診断が完了しました'
          : '🤖 Đã hoàn tất phân tích tính cách & mức độ nghiêm túc bằng AI'
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      setAiError(msg);
    } finally {
      setAiLoading(false);
    }
  };

  const ratingBadgeClass = (rating: 'high' | 'medium' | 'low', invert = false) => {
    const effective = invert
      ? rating === 'low'
        ? 'high'
        : rating === 'high'
        ? 'low'
        : 'medium'
      : rating;
    if (effective === 'high') {
      return 'border-emerald-300 bg-emerald-50 text-emerald-800';
    }
    if (effective === 'medium') {
      return 'border-amber-300 bg-amber-50 text-amber-800';
    }
    return 'border-rose-300 bg-rose-50 text-rose-700';
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4">
      <div className="max-h-[92vh] w-full max-w-3xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-2xl">
        {/* Header */}
        <div className="flex items-start justify-between gap-2 border-b border-[#E2E8F0] pb-3">
          <div>
            <h3 className="flex items-center gap-2 text-base font-bold text-[#0F172A]">
              <Brain className="h-5 w-5 text-violet-600" />
              {isJp
                ? `候補者返信パターン・性格診断（${candidateName}）`
                : `Đánh giá tính cách & mức độ nghiêm túc (${candidateName})`}
            </h3>
            <p className="mt-0.5 text-xs text-[#64748B]">
              {isJp
                ? '返信文面から「礼儀・明確さ・ドタキャン/辞退リスク・最適アプローチ」の4基準を即座に診断します。'
                : 'Dán tin nhắn trả lời (Messenger / Zalo / phản hồi tuần) để đánh giá theo 4 tiêu chí & nhận gợi ý cách chốt.'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Input Section */}
        <div className="mt-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <label className="text-xs font-bold text-[#0F172A]">
              {isJp
                ? '① 候補者からの返信メッセージ（コピペ貼り付け）'
                : '① Nội dung tin nhắn trả lời của ứng viên'}
            </label>
            <select
              value={observedSpeed}
              onChange={(e) => setObservedSpeed(e.target.value as ObservedReplySpeed)}
              className="rounded-md border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1 text-xs font-semibold text-[#0F172A] cursor-pointer"
            >
              <option value="auto">
                {isJp ? '返信速度：文面から自動判定' : 'Tốc độ rep: Tự suy luận từ nội dung'}
              </option>
              <option value="fast">
                {isJp ? '⚡ 返信が速い（2時間以内）' : '⚡ Phản hồi nhanh (< 2 giờ)'}
              </option>
              <option value="normal">
                {isJp ? '🕒 普通（当日〜翌日）' : '🕒 Bình thường (trong ngày)'}
              </option>
              <option value="slow">
                {isJp
                  ? '🐢 遅い・既読スルー傾向（2日以上）'
                  : '🐢 Chậm (> 2 ngày / hay seen không rep)'}
              </option>
            </select>
          </div>

          <textarea
            rows={4}
            value={replyText}
            onChange={(e) => setReplyText(e.target.value)}
            placeholder={
              isJp
                ? '例：Dạ em chào anh ạ, em muốn tìm việc Kaigo ở Tokyo hoặc Saitama, lương thực nhận khoảng 18 man trở lên, tháng sau em nghỉ việc nên phỏng vấn tuần này được ạ.'
                : 'VD: Dạ em chào anh ạ, em muốn tìm việc Kaigo ở Tokyo hoặc Saitama, lương thực nhận khoảng 18 man trở lên, tháng sau em chuyển việc nên tuần này phỏng vấn được ạ.'
            }
            className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] p-3 text-xs leading-relaxed text-[#0F172A] focus:border-violet-500 focus:bg-white focus:outline-none"
          />

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleRunRuleAnalysis}
              className="inline-flex items-center gap-1.5 rounded-md bg-violet-600 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-violet-700 cursor-pointer whitespace-nowrap"
            >
              <Brain className="h-3.5 w-3.5" />
              {isJp ? '⚡ 即時パターン診断（4基準）' : '⚡ Phân tích nhanh (4 tiêu chí)'}
            </button>

            <button
              type="button"
              disabled={aiLoading}
              onClick={() => void handleRunGeminiAnalysis()}
              className="inline-flex items-center gap-1.5 rounded-md border border-indigo-300 bg-indigo-50 px-3.5 py-1.5 text-xs font-semibold text-indigo-800 hover:bg-indigo-100 disabled:opacity-60 cursor-pointer whitespace-nowrap"
            >
              {aiLoading ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <Sparkles className="h-3.5 w-3.5" />
              )}
              {isJp ? '🤖 AI深層診断（Gemini）' : '🤖 AI Phân tích sâu (Gemini)'}
            </button>
          </div>

          {aiError && (
            <div className="flex items-start gap-2 rounded-md border border-rose-200 bg-rose-50 px-3 py-2 text-xs text-rose-700">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>{aiError}</span>
            </div>
          )}
        </div>

        {/* Result Panel */}
        {insight && (
          <div className="mt-4 space-y-3 border-t border-[#E2E8F0] pt-4">
            {/* Personality Summary Banner */}
            <div
              className={`flex flex-wrap items-center justify-between gap-2 rounded-lg border p-3 ${
                insight.riskLevel === 'high'
                  ? 'border-rose-300 bg-rose-50'
                  : insight.riskLevel === 'medium'
                  ? 'border-amber-300 bg-amber-50'
                  : 'border-emerald-300 bg-emerald-50'
              }`}
            >
              <div>
                <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-[#475569]">
                  {isJp ? '総合タイプ判定' : 'Nhóm tính cách & Độ nghiêm túc'} (
                  {insight.sourceMode === 'gemini' ? 'AI Gemini' : 'Pattern Analyzer'})
                </div>
                <div className="mt-0.5 text-sm font-bold text-[#0F172A]">
                  {isJp ? insight.personalityTypeJa : insight.personalityTypeVi}
                </div>
              </div>
              <span
                className={`rounded border px-2.5 py-1 text-xs font-bold whitespace-nowrap ${
                  insight.riskLevel === 'high'
                    ? 'border-rose-400 bg-white text-rose-700'
                    : insight.riskLevel === 'medium'
                    ? 'border-amber-400 bg-white text-amber-800'
                    : 'border-emerald-400 bg-white text-emerald-700'
                }`}
              >
                {insight.riskLevel === 'high'
                  ? '⚠️ 推薦前フォロー必須'
                  : insight.riskLevel === 'medium'
                  ? '🟡 事前確認推奨'
                  : '✅ 内定辞退リスク低'}
              </span>
            </div>

            {/* 3 Evaluation Criteria Cards */}
            <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
              {/* Criterion 1 */}
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="text-[11px] font-bold text-[#475569]">
                  {isJp
                    ? '1. 返信速度・礼儀正しさ'
                    : '1. Tốc độ & thái độ phản hồi'}
                </div>
                <div className="mt-1.5">
                  <span
                    className={`inline-block rounded border px-2 py-0.5 text-[11px] font-bold ${ratingBadgeClass(
                      insight.criteria1SpeedPoliteness.rating
                    )}`}
                  >
                    {isJp
                      ? insight.criteria1SpeedPoliteness.badgeJa
                      : insight.criteria1SpeedPoliteness.badgeVi}
                  </span>
                </div>
                <p className="mt-1.5 text-xs leading-relaxed text-[#334155]">
                  {isJp
                    ? insight.criteria1SpeedPoliteness.detailJa
                    : insight.criteria1SpeedPoliteness.detailVi}
                </p>
              </div>

              {/* Criterion 2 */}
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="text-[11px] font-bold text-[#475569]">
                  {isJp
                    ? '2. 目的意識・希望条件の明確さ'
                    : '2. Độ rõ ràng về mục tiêu & điều kiện'}
                </div>
                <div className="mt-1.5">
                  <span
                    className={`inline-block rounded border px-2 py-0.5 text-[11px] font-bold ${ratingBadgeClass(
                      insight.criteria2Clarity.rating
                    )}`}
                  >
                    {isJp
                      ? insight.criteria2Clarity.badgeJa
                      : insight.criteria2Clarity.badgeVi}
                  </span>
                </div>
                <p className="mt-1.5 text-xs leading-relaxed text-[#334155]">
                  {isJp
                    ? insight.criteria2Clarity.detailJa
                    : insight.criteria2Clarity.detailVi}
                </p>
              </div>

              {/* Criterion 3 */}
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="text-[11px] font-bold text-[#475569]">
                  {isJp
                    ? '3. 迷い・ドタキャン傾向'
                    : '3. Dấu hiệu do dự / dễ bỏ ngang'}
                </div>
                <div className="mt-1.5">
                  <span
                    className={`inline-block rounded border px-2 py-0.5 text-[11px] font-bold ${ratingBadgeClass(
                      insight.criteria3HesitationRisk.rating,
                      true
                    )}`}
                  >
                    {isJp
                      ? insight.criteria3HesitationRisk.badgeJa
                      : insight.criteria3HesitationRisk.badgeVi}
                  </span>
                </div>
                <p className="mt-1.5 text-xs leading-relaxed text-[#334155]">
                  {isJp
                    ? insight.criteria3HesitationRisk.detailJa
                    : insight.criteria3HesitationRisk.detailVi}
                </p>
              </div>
            </div>

            {/* Criterion 4: Approach Advice + Suggested Reply */}
            <div className="rounded-lg border border-violet-200 bg-violet-50/50 p-3.5">
              <div className="text-xs font-bold text-violet-900">
                {isJp
                  ? '4. 担当者向け対応アドバイス＆おすすめ返信文例'
                  : '4. Gợi ý cách tiếp cận & Mẫu tin nhắn đề xuất'}
              </div>
              <p className="mt-1 text-xs leading-relaxed text-[#0F172A]">
                {isJp ? insight.criteria4Advice.approachJa : insight.criteria4Advice.approachVi}
              </p>

              <div className="mt-2.5 rounded-md border border-violet-200 bg-white p-2.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-[11px] font-semibold text-[#475569]">
                    {isJp ? 'そのまま使える返信例:' : 'Tin nhắn gợi ý gửi ứng viên:'}
                  </span>
                  <button
                    type="button"
                    onClick={async () => {
                      await copyTextSafely(insight.criteria4Advice.suggestedReply);
                      onNotify(
                        isJp ? '📋 提案文面をコピーしました' : '📋 Đã copy mẫu tin nhắn gợi ý'
                      );
                    }}
                    className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] px-2 py-0.5 text-[11px] font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                  >
                    <Copy className="h-3 w-3" />
                    {isJp ? 'コピー' : 'Copy'}
                  </button>
                </div>
                <p className="mt-1 text-xs leading-relaxed text-[#0F172A]">
                  {insight.criteria4Advice.suggestedReply}
                </p>
              </div>
            </div>
          </div>
        )}

        {/* Footer Actions */}
        <div className="mt-4 flex flex-wrap justify-end gap-2 border-t border-[#E2E8F0] pt-3">
          <button
            type="button"
            onClick={onClose}
            className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
          >
            {isJp ? '閉じる' : 'Đóng'}
          </button>
          {insight && onSaveInsight && (
            <button
              type="button"
              onClick={() => {
                onSaveInsight(insight);
                onClose();
              }}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
            >
              <Save className="h-3.5 w-3.5" />
              {isJp ? '💾 診断結果をプロフィールに保存' : '💾 Lưu kết quả phân tích vào hồ sơ'}
            </button>
          )}
        </div>
      </div>
    </div>
  );
};
