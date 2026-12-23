import React, { useEffect, useMemo, useState } from 'react';
import { Building2, Check, Copy, RotateCcw, Send, Sparkles, X } from 'lucide-react';
import type {
  Candidate,
  FreeJinzaiReproposalSource,
  FreeJinzaiStreamType,
  KyujinCompany,
} from '../types/crm';
import {
  EIGYO_QUALIFICATION_SUGGESTIONS,
  FREE_JINZAI_COMPANY_VALUE,
  FREE_JINZAI_MESSAGE_COMPANY,
  FREE_JINZAI_STREAM_LABELS,
  buildEigyoProposalMessage,
  buildFreeJinzaiKaitakuTag,
  buildFreeJinzaiReproposalTag,
  buildInitialEigyoProposalDraft,
  toUppercaseUnaccentedName,
  type EigyoProposalDraft,
  type EigyoProposalMode,
} from '../utils/dailySpeedupHelpers';
import {
  JOB_CHANGE_REASON_OPTIONS,
  getEffectiveProposedCompany,
  normalizeKyujinCompanyName,
} from '../utils/crmHelpers';

interface EigyoProposalModalProps {
  isOpen: boolean;
  person: Candidate;
  isSchool: boolean;
  kyujins: KyujinCompany[];
  uiLang: 'vi' | 'jp';
  onClose: () => void;
  onSaveProfileAndCopy: (params: {
    person: Candidate;
    isSchool: boolean;
    draft: EigyoProposalDraft;
    messageText: string;
    registerProposed: boolean;
  }) => Promise<void> | void;
}

export const EigyoProposalModal: React.FC<EigyoProposalModalProps> = ({
  isOpen,
  person,
  isSchool,
  kyujins,
  uiLang,
  onClose,
  onSaveProfileAndCopy,
}) => {
  const [draft, setDraft] = useState<EigyoProposalDraft>(() =>
    buildInitialEigyoProposalDraft(person)
  );
  const [messageText, setMessageText] = useState<string>(() =>
    buildEigyoProposalMessage(buildInitialEigyoProposalDraft(person))
  );
  const [hasManualTextOverride, setHasManualTextOverride] = useState(false);
  const [savedCompanyInput, setSavedCompanyInput] = useState<string>(() => {
    const comp = String(getEffectiveProposedCompany(person) || '').trim();
    return comp && !comp.includes(FREE_JINZAI_COMPANY_VALUE) ? comp : '';
  });
  const [isSubmitting, setIsSubmitting] = useState(false);

  // Re-initialize whenever candidate changes
  useEffect(() => {
    const initial = buildInitialEigyoProposalDraft(person);
    const comp = String(getEffectiveProposedCompany(person) || '').trim();
    setDraft(initial);
    setMessageText(buildEigyoProposalMessage(initial));
    setHasManualTextOverride(false);
    setSavedCompanyInput(comp && !comp.includes(FREE_JINZAI_COMPANY_VALUE) ? comp : '');
  }, [person.id]);

  // All selectable companies: past proposed/follow-up history + open kyujins + closed kyujins
  const companyOptionGroups = useMemo(() => {
    const isSelectableCompany = (raw?: string): boolean => {
      const s = String(raw || '').trim();
      if (!s) return false;
      if (s.includes(FREE_JINZAI_COMPANY_VALUE)) return false;
      if (
        /^(?:-|—|ー|－|なし|無|未設定|未定|不明|別求人へ再案内|別求人検討|（企業名未指定）)$/i.test(
          s
        )
      ) {
        return false;
      }
      return true;
    };

    const kyujinMetaMap = new Map<
      string,
      { name: string; industry: string; areas: string; isClosed: boolean }
    >();
    const openCompanies: Array<{ name: string; industry: string; areas: string }> = [];
    const closedCompanies: Array<{ name: string; industry: string; areas: string }> = [];

    kyujins.forEach((comp) => {
      const cleanName = normalizeKyujinCompanyName(comp.companyName || '').trim();
      const displayName = String(comp.companyName || '').trim() || cleanName;
      if (!isSelectableCompany(displayName)) return;
      const key = cleanName.toLowerCase();
      const isClosed = comp.recruitmentStatus === '募集終了';
      const areas = Array.from(
        new Set(
          (comp.areaBreakdown || [])
            .filter((s) => (isClosed ? Boolean(s.area) : s.recruitmentStatus !== '募集終了' && s.area))
            .map((s) => s.area)
        )
      )
        .slice(0, 3)
        .join('・');
      if (!kyujinMetaMap.has(key)) {
        kyujinMetaMap.set(key, {
          name: displayName,
          industry: comp.industry || '',
          areas,
          isClosed,
        });
      }
    });

    // Collect past companies from this candidate's proposalHistory, proposedCompany, convertedCompany, eigyoFollowUps
    const historyMap = new Map<
      string,
      { name: string; latestDate: string; industry: string; areas: string; isClosed: boolean }
    >();
    const addHistoryCompany = (
      rawName?: string,
      date?: string,
      industry?: string,
      area?: string
    ) => {
      const name = String(rawName || '').trim();
      if (!isSelectableCompany(name)) return;
      const key = normalizeKyujinCompanyName(name).toLowerCase();
      const meta = kyujinMetaMap.get(key);
      const prev = historyMap.get(key);
      const nextDate = String(date || '').trim();
      const bestDate =
        prev?.latestDate && (!nextDate || prev.latestDate >= nextDate)
          ? prev.latestDate
          : nextDate;
      historyMap.set(key, {
        name: prev?.name || meta?.name || name,
        latestDate: bestDate,
        industry: prev?.industry || industry || meta?.industry || '',
        areas: prev?.areas || area || meta?.areas || '',
        isClosed: Boolean(meta?.isClosed),
      });
    };

    if (Array.isArray(person.proposalHistory)) {
      person.proposalHistory.forEach((h) => {
        addHistoryCompany(h.companyName, h.date, h.industry, h.area);
      });
    }
    if (Array.isArray(person.eigyoFollowUps)) {
      person.eigyoFollowUps.forEach((f) => {
        addHistoryCompany(f.company, f.date);
      });
    }
    const effComp = String(getEffectiveProposedCompany(person) || '').trim();
    if (isSelectableCompany(effComp)) {
      addHistoryCompany(effComp, person.proposalDate);
    }
    if (isSelectableCompany(person.freeJinzaiConvertedCompany)) {
      addHistoryCompany(person.freeJinzaiConvertedCompany, person.freeJinzaiConvertedDate);
    }

    const historyCompanies = Array.from(historyMap.values()).sort((a, b) => {
      if (a.latestDate && b.latestDate && a.latestDate !== b.latestDate) {
        return b.latestDate.localeCompare(a.latestDate);
      }
      if (a.latestDate && !b.latestDate) return -1;
      if (!a.latestDate && b.latestDate) return 1;
      return a.name.localeCompare(b.name, 'ja');
    });

    const historyKeys = new Set(historyMap.keys());
    kyujinMetaMap.forEach((meta, key) => {
      if (historyKeys.has(key)) return;
      const item = { name: meta.name, industry: meta.industry, areas: meta.areas };
      if (meta.isClosed) {
        closedCompanies.push(item);
      } else {
        openCompanies.push(item);
      }
    });

    openCompanies.sort((a, b) => a.name.localeCompare(b.name, 'ja'));
    closedCompanies.sort((a, b) => a.name.localeCompare(b.name, 'ja'));

    const allKnownNames = new Set<string>([
      ...historyCompanies.map((c) => c.name),
      ...openCompanies.map((c) => c.name),
      ...closedCompanies.map((c) => c.name),
    ]);
    const oldOrClosedKeys = new Set<string>([
      ...historyCompanies.map((c) => normalizeKyujinCompanyName(c.name).toLowerCase()),
      ...closedCompanies.map((c) => normalizeKyujinCompanyName(c.name).toLowerCase()),
    ]);

    return {
      historyCompanies,
      openCompanies,
      closedCompanies,
      allKnownNames,
      oldOrClosedKeys,
      proposalHistoryCount: Array.isArray(person.proposalHistory)
        ? person.proposalHistory.length
        : 0,
    };
  }, [kyujins, person]);

  // Sync preview text whenever draft changes (unless user typed directly in textarea)
  useEffect(() => {
    if (!hasManualTextOverride) {
      setMessageText(buildEigyoProposalMessage(draft));
    }
  }, [draft, hasManualTextOverride]);

  if (!isOpen) return null;

  const updateDraftField = <K extends keyof EigyoProposalDraft>(
    key: K,
    value: EigyoProposalDraft[K]
  ) => {
    setDraft((prev) => {
      const next = { ...prev, [key]: value };
      if (key === 'companyName' && prev.mode === 'company') {
        setSavedCompanyInput(String(value));
      }
      return next;
    });
  };

  const isGenericReproposalReason = (raw?: string): boolean => {
    const s = String(raw || '').trim();
    return !s || s === '別案件案内' || s === '条件・求人変更' || s === '旧求人再開確認';
  };

  const handleSelectCompanyForProposal = (
    selectedName: string,
    target: 'company' | 'reproposal',
    forceOldReopen?: boolean
  ) => {
    const cleanName = selectedName.trim();
    if (!cleanName) return;
    const normKey = normalizeKyujinCompanyName(cleanName).toLowerCase();
    const isOldOrClosed =
      Boolean(forceOldReopen) || companyOptionGroups.oldOrClosedKeys.has(normKey);

    setHasManualTextOverride(false);
    if (target === 'company') {
      setSavedCompanyInput(cleanName);
      setDraft((prev) => ({
        ...prev,
        companyName: cleanName,
        ...(isOldOrClosed
          ? {
              attachReproposalTag: true,
              reproposalSource: '旧求人再開確認' as FreeJinzaiReproposalSource,
              reproposalCompany: cleanName,
              reproposalReason: isGenericReproposalReason(prev.reproposalReason)
                ? '旧求人再開確認'
                : prev.reproposalReason,
            }
          : {}),
      }));
    } else {
      setDraft((prev) => ({
        ...prev,
        reproposalCompany: cleanName,
        ...(isOldOrClosed
          ? {
              reproposalSource: '旧求人再開確認' as FreeJinzaiReproposalSource,
              reproposalReason: isGenericReproposalReason(prev.reproposalReason)
                ? '旧求人再開確認'
                : prev.reproposalReason,
            }
          : {}),
      }));
    }
  };

  const handleSelectReproposalSource = (src: FreeJinzaiReproposalSource) => {
    setHasManualTextOverride(false);
    setDraft((prev) => {
      const fallbackCompany =
        savedCompanyInput || companyOptionGroups.historyCompanies[0]?.name || '';
      const shouldFillCompany =
        src === '旧求人再開確認' &&
        (!prev.reproposalCompany.trim() ||
          prev.reproposalCompany.trim() === '別求人へ再案内' ||
          prev.reproposalCompany.trim() === '別求人検討') &&
        Boolean(fallbackCompany);
      return {
        ...prev,
        reproposalSource: src,
        ...(src === '旧求人再開確認' && isGenericReproposalReason(prev.reproposalReason)
          ? { reproposalReason: '旧求人再開確認' }
          : {}),
        ...(shouldFillCompany ? { reproposalCompany: fallbackCompany } : {}),
      };
    });
  };

  const renderGroupedCompanyOptions = () => (
    <>
      {companyOptionGroups.historyCompanies.length > 0 && (
        <optgroup
          label={
            uiLang === 'jp'
              ? `提案・催促履歴にある企業 (${companyOptionGroups.historyCompanies.length})`
              : `Công ty từng đề xuất (${companyOptionGroups.historyCompanies.length})`
          }
        >
          {companyOptionGroups.historyCompanies.map((c) => (
            <option key={`hist_${c.name}`} value={c.name}>
              🔁 {c.name}
              {c.latestDate ? ` [${c.latestDate}]` : ''}
              {c.isClosed ? '・募集終了' : ''}
            </option>
          ))}
        </optgroup>
      )}
      {companyOptionGroups.openCompanies.length > 0 && (
        <optgroup
          label={
            uiLang === 'jp'
              ? `求人一覧・募集中 (${companyOptionGroups.openCompanies.length})`
              : `Danh sách Kyujin đang tuyển (${companyOptionGroups.openCompanies.length})`
          }
        >
          {companyOptionGroups.openCompanies.map((c) => (
            <option key={`open_${c.name}`} value={c.name}>
              {c.name}
              {c.areas ? ` (${c.areas})` : ''}
            </option>
          ))}
        </optgroup>
      )}
      {companyOptionGroups.closedCompanies.length > 0 && (
        <optgroup
          label={
            uiLang === 'jp'
              ? `求人一覧・募集終了／再開確認可 (${companyOptionGroups.closedCompanies.length})`
              : `Kyujin đã đóng / Kiểm tra mở lại (${companyOptionGroups.closedCompanies.length})`
          }
        >
          {companyOptionGroups.closedCompanies.map((c) => (
            <option key={`closed_${c.name}`} value={c.name}>
              ⏸ {c.name}
              {c.areas ? ` (${c.areas})` : ''}
            </option>
          ))}
        </optgroup>
      )}
    </>
  );

  const handleSwitchMode = (
    nextMode: EigyoProposalMode,
    nextFreeStream?: FreeJinzaiStreamType
  ) => {
    setHasManualTextOverride(false);
    if (nextMode === 'free') {
      if (
        draft.mode === 'company' &&
        draft.companyName.trim() &&
        !draft.companyName.includes(FREE_JINZAI_COMPANY_VALUE)
      ) {
        setSavedCompanyInput(draft.companyName.trim());
      }
      const targetStream: FreeJinzaiStreamType = nextFreeStream || draft.freeStream || 'eigyo_kaitaku';
      setDraft((prev) => ({
        ...prev,
        mode: 'free',
        freeStream: targetStream,
        attachReproposalTag: targetStream === 'reproposal',
        companyName: FREE_JINZAI_MESSAGE_COMPANY,
      }));
    } else {
      setDraft((prev) => ({
        ...prev,
        mode: 'company',
        companyName:
          savedCompanyInput ||
          (prev.companyName.includes(FREE_JINZAI_COMPANY_VALUE) ? '' : prev.companyName),
      }));
    }
  };

  const handleToggleQualification = (qual: string) => {
    const current = draft.qualifications.trim();
    const isPlaceholder = current === '確認中' || current === 'なし';
    const tokens = isPlaceholder
      ? []
      : current
          .split(/[・、,\n]+/)
          .map((t) => t.trim())
          .filter(Boolean);
    const exists = tokens.includes(qual);
    const nextTokens = exists ? tokens.filter((t) => t !== qual) : [...tokens, qual];
    updateDraftField('qualifications', nextTokens.join('・') || 'なし');
  };

  const handleAction = async (registerProposed: boolean) => {
    if (isSubmitting) return;
    setIsSubmitting(true);
    try {
      await onSaveProfileAndCopy({
        person,
        isSchool,
        draft,
        messageText,
        registerProposed,
      });
    } finally {
      setIsSubmitting(false);
    }
  };

  return (
    <div className="fixed inset-0 z-[75] flex items-center justify-center bg-slate-900/50 p-3 sm:p-4 backdrop-blur-[1px]">
      <div className="flex max-h-[92vh] w-full max-w-3xl flex-col overflow-hidden rounded-xl border border-[#E2E8F0] bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-start justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5">
          <div className="min-w-0">
            <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-emerald-700">
              📨{' '}
              {uiLang === 'jp'
                ? '営業提案プレビュー・編集モーダル'
                : 'Xem trước & Chỉnh sửa tin nhắn tiến cử Eigyo'}
            </div>
            <h3 className="mt-0.5 truncate text-base font-bold text-[#0F172A]">
              {draft.fullName} {draft.entryNo && draft.entryNo !== '-' ? `(${draft.entryNo})` : ''}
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
          {/* 3-Stream Quick Switcher */}
          <div>
            <div className="mb-1.5 text-[11px] font-bold text-[#475569]">
              {uiLang === 'jp'
                ? '提案モード・フリー人材系統選択（1クリック切替・過去履歴保持）'
                : 'Chọn chế độ tiến cử / 2 luồng Free Jinzai (Giữ nguyên lịch sử cũ)'}
            </div>
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
              <button
                type="button"
                onClick={() => handleSwitchMode('company')}
                className={`flex items-center justify-center gap-1.5 rounded-lg border px-2.5 py-2 text-left text-[11px] font-bold transition-colors cursor-pointer ${
                  draft.mode === 'company'
                    ? 'border-sky-600 bg-sky-50 text-sky-900 shadow-xs'
                    : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                }`}
              >
                <Building2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                <span>
                  🏢 {uiLang === 'jp' ? '企業指定提案（既存求人）' : 'Chỉ định công ty có sẵn'}
                </span>
              </button>

              <button
                type="button"
                onClick={() => handleSwitchMode('free', 'reproposal')}
                className={`flex items-center justify-center gap-1.5 rounded-lg border px-2.5 py-2 text-left text-[11px] font-bold transition-colors cursor-pointer ${
                  draft.mode === 'free' && draft.freeStream === 'reproposal'
                    ? 'border-violet-600 bg-violet-50 text-violet-950 shadow-xs'
                    : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                }`}
              >
                <RotateCcw className="h-3.5 w-3.5 shrink-0 text-violet-600" aria-hidden="true" />
                <span>
                  🔄{' '}
                  {uiLang === 'jp'
                    ? FREE_JINZAI_STREAM_LABELS.reproposal.jp
                    : FREE_JINZAI_STREAM_LABELS.reproposal.vi}
                </span>
              </button>

              <button
                type="button"
                onClick={() => handleSwitchMode('free', 'eigyo_kaitaku')}
                className={`flex items-center justify-center gap-1.5 rounded-lg border px-2.5 py-2 text-left text-[11px] font-bold transition-colors cursor-pointer ${
                  draft.mode === 'free' && draft.freeStream === 'eigyo_kaitaku'
                    ? 'border-amber-500 bg-amber-50 text-amber-950 shadow-xs'
                    : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                }`}
              >
                <Sparkles className="h-3.5 w-3.5 shrink-0 text-amber-600" aria-hidden="true" />
                <span>
                  ⏳{' '}
                  {uiLang === 'jp'
                    ? FREE_JINZAI_STREAM_LABELS.eigyo_kaitaku.jp
                    : FREE_JINZAI_STREAM_LABELS.eigyo_kaitaku.vi}
                </span>
              </button>
            </div>
          </div>

          {/* Quick-Edit Structured Inputs */}
          <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5 space-y-3">
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              {/* 企業名 */}
              <div className="sm:col-span-2">
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  企業名
                </label>
                {draft.mode === 'company' ? (
                  <div className="space-y-1.5">
                    <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                      <select
                        value={
                          companyOptionGroups.allKnownNames.has(draft.companyName)
                            ? draft.companyName
                            : ''
                        }
                        onChange={(e) => {
                          if (e.target.value) {
                            handleSelectCompanyForProposal(e.target.value, 'company');
                          }
                        }}
                        className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                      >
                        <option value="">
                          {uiLang === 'jp'
                            ? '-- 提案履歴・求人一覧から選択（募集終了含む） --'
                            : '-- Chọn từ lịch sử đề xuất / Kyujin (gồm cả đơn đã đóng) --'}
                        </option>
                        {renderGroupedCompanyOptions()}
                      </select>
                      <input
                        type="text"
                        value={draft.companyName}
                        onChange={(e) => updateDraftField('companyName', e.target.value)}
                        placeholder={
                          uiLang === 'jp'
                            ? 'または推薦先企業名を直接入力...'
                            : 'Hoặc gõ trực tiếp tên công ty đích...'
                        }
                        className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                      />
                    </div>
                    {companyOptionGroups.historyCompanies.length > 0 && (
                      <div className="flex flex-wrap items-center gap-1">
                        <span className="text-[10px] font-bold text-[#64748B]">
                          {uiLang === 'jp' ? '過去提案企業：' : 'Đã từng đề xuất:'}
                        </span>
                        {companyOptionGroups.historyCompanies.slice(0, 6).map((c) => (
                          <button
                            key={`chip_comp_${c.name}`}
                            type="button"
                            onClick={() => handleSelectCompanyForProposal(c.name, 'company', true)}
                            className={`rounded border px-1.5 py-0.5 text-[10px] font-semibold cursor-pointer ${
                              draft.companyName === c.name
                                ? 'border-violet-600 bg-violet-100 text-violet-950'
                                : 'border-violet-200 bg-violet-50 text-violet-800 hover:bg-violet-100'
                            }`}
                          >
                            🔁 {c.name}
                            {c.latestDate ? ` (${c.latestDate})` : ''}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                ) : (
                  <input
                    type="text"
                    value={draft.companyName}
                    onChange={(e) => updateDraftField('companyName', e.target.value)}
                    className="w-full rounded-md border border-amber-300 bg-amber-50/70 px-2.5 py-1.5 text-xs font-semibold text-amber-950 focus:border-amber-500 focus:outline-none"
                  />
                )}
              </div>

              {/* 業種 */}
              <div>
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">業種</label>
                <input
                  type="text"
                  value={draft.industry}
                  onChange={(e) => updateDraftField('industry', e.target.value)}
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* エントリーNO */}
              <div>
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  エントリーNO
                </label>
                <input
                  type="text"
                  placeholder="ENT-xxxxxx"
                  value={draft.entryNo}
                  onChange={(e) => updateDraftField('entryNo', e.target.value)}
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-mono text-xs focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* 氏名 (IN HOA không dấu) */}
              <div>
                <div className="mb-1 flex items-center justify-between gap-2">
                  <label className="text-[11px] font-bold text-[#334155]">
                    氏名（英字大文字）
                  </label>
                  <button
                    type="button"
                    onClick={() =>
                      updateDraftField('fullName', toUppercaseUnaccentedName(draft.fullName))
                    }
                    className="text-[10px] font-semibold text-indigo-700 hover:underline cursor-pointer"
                  >
                    🔤 {uiLang === 'jp' ? '大文字変換' : 'In hoa không dấu'}
                  </button>
                </div>
                <input
                  type="text"
                  value={draft.fullName}
                  onChange={(e) => updateDraftField('fullName', e.target.value)}
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-semibold uppercase focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* 日本語レベル */}
              <div>
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  日本語レベル
                </label>
                <input
                  type="text"
                  value={draft.jlpt}
                  onChange={(e) => updateDraftField('jlpt', e.target.value)}
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* 国籍 */}
              <div>
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  国籍
                </label>
                <input
                  type="text"
                  value={draft.nationality}
                  onChange={(e) => updateDraftField('nationality', e.target.value)}
                  placeholder="ベトナム / ミャンマー / ウズベキスタン..."
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* 経由 */}
              <div>
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  経由
                </label>
                <input
                  type="text"
                  value={draft.sourceChannel}
                  onChange={(e) => updateDraftField('sourceChannel', e.target.value)}
                  placeholder="FB個人 / FB会社公式 / PT提携（...） / LINE..."
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* 取得資格 + quick chips */}
              <div className="sm:col-span-2">
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  取得資格
                </label>
                <input
                  type="text"
                  value={draft.qualifications}
                  onChange={(e) => updateDraftField('qualifications', e.target.value)}
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                />
                <div className="mt-1.5 flex flex-wrap gap-1">
                  {EIGYO_QUALIFICATION_SUGGESTIONS.map((qual) => {
                    const active = draft.qualifications.includes(qual);
                    return (
                      <button
                        key={qual}
                        type="button"
                        onClick={() => handleToggleQualification(qual)}
                        className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[10px] font-semibold transition-colors cursor-pointer ${
                          active
                            ? 'border-emerald-500 bg-emerald-50 text-emerald-800'
                            : 'border-[#CBD5E1] bg-white text-[#475569] hover:border-emerald-400'
                        }`}
                      >
                        {active ? <Check className="h-2.5 w-2.5" aria-hidden="true" /> : '+'} {qual}
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* 入社希望日 */}
              <div>
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  入社希望日
                </label>
                <input
                  type="text"
                  value={draft.desiredJoinDate}
                  onChange={(e) => updateDraftField('desiredJoinDate', e.target.value)}
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* 面接希望日 */}
              <div>
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  面接希望日
                </label>
                <input
                  type="text"
                  value={draft.desiredInterviewDate}
                  onChange={(e) => updateDraftField('desiredInterviewDate', e.target.value)}
                  className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                />
              </div>

              {/* 転職理由 */}
              <div className="sm:col-span-2">
                <label className="mb-1 block text-[11px] font-bold text-[#334155]">
                  転職理由（入管・企業向け標準表現）
                </label>
                <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                  <select
                    value={
                      JOB_CHANGE_REASON_OPTIONS.some((opt) => opt === draft.jobChangeReason)
                        ? draft.jobChangeReason
                        : ''
                    }
                    onChange={(e) => {
                      if (e.target.value) updateDraftField('jobChangeReason', e.target.value);
                    }}
                    className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                  >
                    <option value="">-- 定型理由から選択 --</option>
                    {JOB_CHANGE_REASON_OPTIONS.map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                  <input
                    type="text"
                    value={draft.jobChangeReason}
                    onChange={(e) => updateDraftField('jobChangeReason', e.target.value)}
                    placeholder="例：給与・待遇アップ（収入・生活基盤の安定のため）"
                    className="w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs focus:border-[#16A34A] focus:outline-none"
                  />
                </div>
              </div>

              {/* Reproposal Tag Option in Company Mode */}
              {draft.mode === 'company' && (
                <div className="sm:col-span-2 rounded-md border border-violet-200 bg-violet-50/70 p-2.5 space-y-2">
                  <label className="flex items-center gap-2 text-[11px] font-bold text-violet-950 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={Boolean(draft.attachReproposalTag)}
                      onChange={(e) => updateDraftField('attachReproposalTag', e.target.checked)}
                      className="rounded border-violet-300 text-violet-600 focus:ring-violet-500"
                    />
                    <span>
                      🔄{' '}
                      {uiLang === 'jp'
                        ? '他社・別求人への再案内／旧求人の再開確認としてタグ付与（旧提案・催促履歴は保持）'
                        : 'Gắn thẻ Giới thiệu đơn khác / Mở lại đơn cũ (Giữ nguyên 100% lịch sử cũ)'}
                    </span>
                  </label>
                  {draft.attachReproposalTag && (
                    <div className="space-y-2">
                      <div className="flex flex-wrap items-center justify-between gap-1.5">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="text-[10px] font-bold text-violet-900">区分元：</span>
                          {(['別案件案内', '旧求人再開確認'] as FreeJinzaiReproposalSource[]).map((src) => (
                            <button
                              key={src}
                              type="button"
                              onClick={() => handleSelectReproposalSource(src)}
                              className={`rounded border px-2 py-0.5 text-[10px] font-bold cursor-pointer ${
                                (draft.reproposalSource || '別案件案内') === src
                                  ? 'border-violet-600 bg-violet-600 text-white'
                                  : 'border-violet-300 bg-white text-violet-900 hover:bg-violet-100'
                              }`}
                            >
                              {src === '旧求人再開確認' ? '🔁 旧求人再開確認' : src}
                            </button>
                          ))}
                        </div>
                        {companyOptionGroups.proposalHistoryCount > 0 && (
                          <span className="text-[10px] font-semibold text-violet-700">
                            {uiLang === 'jp'
                              ? `過去送信・提案履歴 ${companyOptionGroups.proposalHistoryCount}件を保持`
                              : `Giữ nguyên ${companyOptionGroups.proposalHistoryCount} lịch sử đề xuất cũ`}
                          </span>
                        )}
                      </div>
                      {(draft.reproposalSource || '別案件案内') === '旧求人再開確認' && (
                        <select
                          value={
                            companyOptionGroups.allKnownNames.has(draft.companyName)
                              ? draft.companyName
                              : ''
                          }
                          onChange={(e) => {
                            if (e.target.value) {
                              handleSelectCompanyForProposal(e.target.value, 'company', true);
                            }
                          }}
                          className="w-full rounded border border-violet-300 bg-white px-2.5 py-1 text-xs text-[#0F172A] focus:border-violet-500 focus:outline-none"
                        >
                          <option value="">
                            {uiLang === 'jp'
                              ? '-- 再開確認する企業を提案履歴・求人一覧から選択（上の入力欄で直接入力も可） --'
                              : '-- Chọn công ty cần xác nhận mở lại từ lịch sử / Kyujin (vẫn nhập tay được) --'}
                          </option>
                          {renderGroupedCompanyOptions()}
                        </select>
                      )}
                      <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                        <input
                          type="text"
                          value={draft.reproposalReason}
                          onChange={(e) => updateDraftField('reproposalReason', e.target.value)}
                          placeholder={
                            uiLang === 'jp'
                              ? '補足理由（空欄なら [旧求人再開確認: 会社名] を自動付与）'
                              : 'Lý do bổ sung (để trống sẽ tự gắn [旧求人再開確認: 会社名])'
                          }
                          className="w-full rounded border border-violet-300 bg-white px-2.5 py-1 text-xs focus:border-violet-500 focus:outline-none"
                        />
                        <div className="flex items-center rounded border border-violet-200 bg-white px-2.5 py-1 font-mono text-[11px] font-bold text-violet-800">
                          {buildFreeJinzaiReproposalTag(
                            draft.companyName || draft.reproposalCompany,
                            draft.reproposalReason,
                            draft.reproposalSource || '別案件案内'
                          )}
                        </div>
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* Extra 希望条件 & Stream Tag when Free Jinzai mode */}
              {draft.mode === 'free' && (
                <>
                  {draft.freeStream === 'reproposal' ? (
                    <div className="sm:col-span-2 rounded-md border border-violet-300 bg-violet-50/70 p-2.5 space-y-2">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <span className="text-[11px] font-bold text-violet-950">
                          🔄 提案・マッチング中（再案内/再開）メモ・タグ設定
                        </span>
                        <span className="rounded bg-white px-2 py-0.5 font-mono text-[11px] font-bold text-violet-800 border border-violet-200">
                          {buildFreeJinzaiReproposalTag(
                            draft.reproposalCompany,
                            draft.reproposalReason,
                            draft.reproposalSource || '別案件案内'
                          )}
                        </span>
                      </div>
                      <div className="flex flex-wrap items-center justify-between gap-1.5">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="text-[10px] font-bold text-violet-900">案内ソース明記：</span>
                          {(['別案件案内', '旧求人再開確認'] as FreeJinzaiReproposalSource[]).map((src) => (
                            <button
                              key={src}
                              type="button"
                              onClick={() => handleSelectReproposalSource(src)}
                              className={`rounded border px-2.5 py-0.5 text-[10px] font-bold cursor-pointer ${
                                (draft.reproposalSource || '別案件案内') === src
                                  ? 'border-violet-600 bg-violet-600 text-white'
                                  : 'border-violet-300 bg-white text-violet-900 hover:bg-violet-100'
                              }`}
                            >
                              {src === '別案件案内'
                                ? '🔄 別案件案内（条件変更・別求人）'
                                : '🔁 旧求人再開確認（以前不成立求人の再開）'}
                            </button>
                          ))}
                        </div>
                        {companyOptionGroups.proposalHistoryCount > 0 && (
                          <span className="text-[10px] font-semibold text-violet-700">
                            {uiLang === 'jp'
                              ? `過去送信・提案履歴 ${companyOptionGroups.proposalHistoryCount}件を保持`
                              : `Giữ nguyên ${companyOptionGroups.proposalHistoryCount} lịch sử cũ`}
                          </span>
                        )}
                      </div>
                      <select
                        value={
                          companyOptionGroups.allKnownNames.has(draft.reproposalCompany)
                            ? draft.reproposalCompany
                            : ''
                        }
                        onChange={(e) => {
                          if (e.target.value) {
                            handleSelectCompanyForProposal(
                              e.target.value,
                              'reproposal',
                              draft.reproposalSource === '旧求人再開確認'
                            );
                          }
                        }}
                        className="w-full rounded border border-violet-300 bg-white px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-violet-500 focus:outline-none"
                      >
                        <option value="">
                          {uiLang === 'jp'
                            ? '-- 提案履歴・求人一覧から企業を選択（下の入力欄で直接入力も可） --'
                            : '-- Chọn lại công ty từ lịch sử đề xuất / Kyujin (nhập tay bên dưới được) --'}
                        </option>
                        {renderGroupedCompanyOptions()}
                      </select>
                      {companyOptionGroups.historyCompanies.length > 0 && (
                        <div className="flex flex-wrap items-center gap-1">
                          <span className="text-[10px] font-bold text-violet-900">
                            {uiLang === 'jp' ? '過去提案：' : 'Đã đề xuất:'}
                          </span>
                          {companyOptionGroups.historyCompanies.slice(0, 6).map((c) => (
                            <button
                              key={`chip_reprop_${c.name}`}
                              type="button"
                              onClick={() => handleSelectCompanyForProposal(c.name, 'reproposal', true)}
                              className={`rounded border px-1.5 py-0.5 text-[10px] font-semibold cursor-pointer ${
                                draft.reproposalCompany === c.name
                                  ? 'border-violet-600 bg-violet-600 text-white'
                                  : 'border-violet-300 bg-white text-violet-900 hover:bg-violet-100'
                              }`}
                            >
                              🔁 {c.name}
                              {c.latestDate ? ` (${c.latestDate})` : ''}
                            </button>
                          ))}
                        </div>
                      )}
                      <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                        <input
                          type="text"
                          value={draft.reproposalCompany}
                          onChange={(e) => updateDraftField('reproposalCompany', e.target.value)}
                          placeholder="会社名 / 求人先（直接入力可・例：A施設 / 旧B施設）"
                          className="w-full rounded border border-violet-300 bg-white px-2.5 py-1.5 text-xs focus:border-violet-500 focus:outline-none"
                        />
                        <input
                          type="text"
                          value={draft.reproposalReason}
                          onChange={(e) => updateDraftField('reproposalReason', e.target.value)}
                          placeholder="補足理由（空欄なら [旧求人再開確認: 会社名] を自動付与）"
                          className="w-full rounded border border-violet-300 bg-white px-2.5 py-1.5 text-xs focus:border-violet-500 focus:outline-none"
                        />
                      </div>
                    </div>
                  ) : (
                    <div className="sm:col-span-2 rounded-md border border-amber-300 bg-amber-50/80 p-2.5 space-y-2">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <span className="text-[11px] font-bold text-amber-950">
                          ⏳ 営業依頼・待ち（オーダー開拓中）タグ設定
                        </span>
                        <span className="rounded bg-white px-2 py-0.5 font-mono text-[11px] font-bold text-amber-900 border border-amber-300">
                          {buildFreeJinzaiKaitakuTag(
                            draft.kaitakuArea,
                            draft.kaitakuCondition
                          )}
                        </span>
                      </div>
                      <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                        <input
                          type="text"
                          value={draft.kaitakuArea}
                          onChange={(e) => updateDraftField('kaitakuArea', e.target.value)}
                          placeholder="希望エリア（例：埼玉県・東京都）"
                          className="w-full rounded border border-amber-300 bg-white px-2.5 py-1.5 text-xs focus:border-amber-500 focus:outline-none"
                        />
                        <input
                          type="text"
                          value={draft.kaitakuCondition}
                          onChange={(e) => updateDraftField('kaitakuCondition', e.target.value)}
                          placeholder="希望条件（例：介護・月給20万〜・オーダー開拓中）"
                          className="w-full rounded border border-amber-300 bg-white px-2.5 py-1.5 text-xs focus:border-amber-500 focus:outline-none"
                        />
                      </div>
                    </div>
                  )}

                  <div className="sm:col-span-2">
                    <label className="mb-1 block text-[11px] font-bold text-amber-900">
                      🌟 希望条件（エリア・給与・時期）— Free Jinzai 自動追記
                    </label>
                    <input
                      type="text"
                      value={draft.desiredConditions}
                      onChange={(e) => updateDraftField('desiredConditions', e.target.value)}
                      placeholder="希望エリア: 埼玉県・東京都 / 希望給与: 手取り18万円〜 / 希望時期: 即日"
                      className="w-full rounded-md border border-amber-300 bg-white px-2.5 py-1.5 text-xs focus:border-amber-500 focus:outline-none"
                    />
                  </div>
                </>
              )}
            </div>
          </div>

          {/* Live Editable Preview Textarea */}
          <div>
            <div className="mb-1.5 flex items-center justify-between gap-2">
              <label className="text-[11px] font-bold text-[#0F172A]">
                📝{' '}
                {uiLang === 'jp'
                  ? '送信テキスト（リアルタイムプレビュー・直接編集可）'
                  : 'Khung xem trước & chỉnh sửa trực tiếp'}
              </label>
              {hasManualTextOverride && (
                <button
                  type="button"
                  onClick={() => {
                    setHasManualTextOverride(false);
                    setMessageText(buildEigyoProposalMessage(draft));
                  }}
                  className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-0.5 text-[10px] font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
                >
                  <RotateCcw className="h-3 w-3" aria-hidden="true" />
                  {uiLang === 'jp' ? '入力欄から再同期' : 'Đồng bộ lại từ các ô trên'}
                </button>
              )}
            </div>
            <textarea
              rows={11}
              value={messageText}
              onChange={(e) => {
                setHasManualTextOverride(true);
                setMessageText(e.target.value);
              }}
              className="w-full rounded-lg border border-[#CBD5E1] bg-white p-3 font-mono text-xs leading-relaxed text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
            />
          </div>
        </div>

        {/* Footer 2 Action Buttons */}
        <div className="flex flex-wrap items-center justify-end gap-2 border-t border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3">
          <button
            type="button"
            disabled={isSubmitting}
            onClick={() => void handleAction(false)}
            className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-3.5 py-2 text-xs font-bold text-[#0F172A] hover:border-[#16A34A] hover:text-[#16A34A] disabled:opacity-50 cursor-pointer"
          >
            <Copy className="h-3.5 w-3.5" aria-hidden="true" />
            📋{' '}
            {uiLang === 'jp'
              ? 'テキストをコピー（コピーのみ）'
              : 'テキストをコピー（Chỉ Copy & Lưu sửa）'}
          </button>

          <button
            type="button"
            disabled={isSubmitting}
            onClick={() => void handleAction(true)}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-4 py-2 text-xs font-bold text-white shadow-xs hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
          >
            <Send className="h-3.5 w-3.5" aria-hidden="true" />
            🚀 コピー＆「企業提案中（推薦済み）」へ登録
          </button>
        </div>
      </div>
    </div>
  );
};
