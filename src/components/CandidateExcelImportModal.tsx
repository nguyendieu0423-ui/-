import React, { useEffect, useMemo, useState } from 'react';
import {
  CheckSquare,
  FileSpreadsheet,
  Filter,
  GitMerge,
  SkipForward,
  Square,
  UserPlus,
  X,
} from 'lucide-react';
import type { Candidate } from '../types/crm';
import {
  evaluateExcelRowsAgainstCrm,
  isDeyuRcStaff,
  type EvaluatedExcelImportRow,
  type ParsedExcelCandidateRow,
  type ParsedExcelSheetPreview,
  type ParsedExcelWorkbookPreview,
} from '../utils/excelCandidateImportHelpers';

interface CandidateExcelImportModalProps {
  isOpen: boolean;
  preview: ParsedExcelWorkbookPreview | null;
  existingPeople: Candidate[];
  uiLang: 'vi' | 'jp';
  onClose: () => void;
  onConfirmImport: (selectedRows: ParsedExcelCandidateRow[]) => void;
}

export const CandidateExcelImportModal: React.FC<CandidateExcelImportModalProps> = ({
  isOpen,
  preview,
  existingPeople,
  uiLang,
  onClose,
  onConfirmImport,
}) => {
  const [selectedSheetIdx, setSelectedSheetIdx] = useState(0);
  const [rcFilter, setRcFilter] = useState<string>('ALL');
  const [checkedRowKeys, setCheckedRowKeys] = useState<Set<string>>(new Set());

  const activeSheet: ParsedExcelSheetPreview | null = useMemo(() => {
    if (!preview || preview.sheets.length === 0) return null;
    return preview.sheets[selectedSheetIdx] || preview.sheets[0] || null;
  }, [preview, selectedSheetIdx]);

  // Reset sheet index when a new workbook preview is loaded
  useEffect(() => {
    if (!preview || preview.sheets.length === 0) return;
    setSelectedSheetIdx(0);
    const firstSheet = preview.sheets[0];
    setRcFilter(firstSheet?.defaultRcFilter || 'ALL');
  }, [preview]);

  // Update default RC filter whenever user switches sheet
  useEffect(() => {
    if (!activeSheet) return;
    setRcFilter(activeSheet.defaultRcFilter || 'ALL');
  }, [activeSheet]);

  const deyuCount = useMemo(() => {
    if (!activeSheet) return 0;
    return activeSheet.rows.filter((r) => isDeyuRcStaff(r.rcStaff)).length;
  }, [activeSheet]);

  const emptyRcCount = useMemo(() => {
    if (!activeSheet) return 0;
    return activeSheet.rows.filter((r) => !r.rcStaff).length;
  }, [activeSheet]);

  const filteredRows = useMemo(() => {
    if (!activeSheet) return [];
    if (rcFilter === 'ALL') return activeSheet.rows;
    if (rcFilter === 'DEYU') return activeSheet.rows.filter((r) => isDeyuRcStaff(r.rcStaff));
    if (rcFilter === 'EMPTY') return activeSheet.rows.filter((r) => !r.rcStaff);
    return activeSheet.rows.filter((r) => r.rcStaff === rcFilter);
  }, [activeSheet, rcFilter]);

  const evaluatedRows: EvaluatedExcelImportRow[] = useMemo(() => {
    return evaluateExcelRowsAgainstCrm(filteredRows, existingPeople);
  }, [filteredRows, existingPeople]);

  // Auto-select all actionable (new + merge) rows when filter/sheet changes
  useEffect(() => {
    const actionable = new Set<string>();
    evaluatedRows.forEach((row) => {
      if (row.status === 'new' || row.status === 'merge') {
        actionable.add(row.parsed.rowKey);
      }
    });
    setCheckedRowKeys(actionable);
  }, [evaluatedRows]);

  const counts = useMemo(() => {
    let totalNew = 0;
    let totalMerge = 0;
    let totalSkip = 0;
    let selectedNew = 0;
    let selectedMerge = 0;

    evaluatedRows.forEach((row) => {
      const checked = checkedRowKeys.has(row.parsed.rowKey);
      if (row.status === 'new') {
        totalNew += 1;
        if (checked) selectedNew += 1;
      } else if (row.status === 'merge') {
        totalMerge += 1;
        if (checked) selectedMerge += 1;
      } else {
        totalSkip += 1;
      }
    });

    return {
      totalNew,
      totalMerge,
      totalSkip,
      selectedNew,
      selectedMerge,
      actionableTotal: totalNew + totalMerge,
      selectedTotal: selectedNew + selectedMerge,
    };
  }, [evaluatedRows, checkedRowKeys]);

  if (!isOpen || !preview || !activeSheet) return null;

  const allActionableSelected =
    counts.actionableTotal > 0 && counts.selectedTotal === counts.actionableTotal;

  const toggleRowSelection = (rowKey: string) => {
    setCheckedRowKeys((prev) => {
      const next = new Set(prev);
      if (next.has(rowKey)) {
        next.delete(rowKey);
      } else {
        next.add(rowKey);
      }
      return next;
    });
  };

  const handleToggleSelectAll = () => {
    if (allActionableSelected) {
      setCheckedRowKeys(new Set());
      return;
    }
    const next = new Set<string>();
    evaluatedRows.forEach((row) => {
      if (row.status === 'new' || row.status === 'merge') {
        next.add(row.parsed.rowKey);
      }
    });
    setCheckedRowKeys(next);
  };

  const handleConfirm = () => {
    const selected = evaluatedRows
      .filter(
        (row) =>
          (row.status === 'new' || row.status === 'merge') &&
          checkedRowKeys.has(row.parsed.rowKey)
      )
      .map((row) => row.parsed);
    if (selected.length === 0) return;
    onConfirmImport(selected);
  };

  const matchReasonLabel = (matchedBy?: 'kintoneId' | 'name' | 'phone') => {
    if (matchedBy === 'kintoneId') return 'KINTONE一致';
    if (matchedBy === 'phone') return '電話番号一致';
    return '氏名一致';
  };

  return (
    <div className="fixed inset-0 z-[85] flex items-center justify-center bg-slate-900/55 p-3 sm:p-4 backdrop-blur-[1px]">
      <div className="flex max-h-[92vh] w-full max-w-6xl flex-col overflow-hidden rounded-xl border border-[#E2E8F0] bg-white shadow-2xl">
        {/* Header */}
        <div className="flex items-start justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <span className="inline-flex items-center gap-1.5 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[11px] font-bold text-emerald-800">
                <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
                Excel / Googleフォーム取込
              </span>
              {activeSheet.hasSchoolColumn && (
                <span className="rounded border border-indigo-200 bg-indigo-50 px-2 py-0.5 text-[11px] font-bold text-indigo-800">
                  🏫 学校名列を検出 → 経由「日本語学校」自動分類
                </span>
              )}
              <span className="truncate font-mono text-xs text-[#64748B]">
                {preview.fileName}
              </span>
            </div>
            <h3 className="mt-1 text-base font-bold text-[#0F172A]">
              {uiLang === 'jp'
                ? '求職者Excelインポート（RC担当フィルタ・重複自動統合）'
                : 'Xem trước Import Excel / Google Form (Lọc RC担当 & Gộp trùng lặp)'}
            </h3>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-[#E2E8F0] bg-white p-1.5 text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#0F172A] cursor-pointer"
            aria-label="Close"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Sheet Switcher + RC担当 Filter Bar */}
        <div className="space-y-2.5 border-b border-[#E2E8F0] bg-white px-5 py-3">
          {preview.sheets.length > 1 && (
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] font-bold text-[#64748B] mr-1">シート:</span>
              {preview.sheets.map((sheet, idx) => (
                <button
                  key={sheet.sheetName}
                  type="button"
                  onClick={() => setSelectedSheetIdx(idx)}
                  className={`rounded-md border px-2.5 py-1 text-xs font-semibold transition cursor-pointer ${
                    idx === selectedSheetIdx
                      ? 'border-[#0F172A] bg-[#0F172A] text-white'
                      : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-[#F1F5F9]'
                  }`}
                >
                  {sheet.sheetName}（{sheet.rows.length}件）
                </button>
              ))}
            </div>
          )}

          {/* RC担当 Filter Pills */}
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="inline-flex items-center gap-1 text-xs font-bold text-[#334155] mr-1">
                <Filter className="h-3.5 w-3.5 text-[#64748B]" aria-hidden="true" />
                RC担当:
              </span>

              {deyuCount > 0 && (
                <button
                  type="button"
                  onClick={() => setRcFilter('DEYU')}
                  className={`rounded-md border px-2.5 py-1 text-xs font-bold transition cursor-pointer ${
                    rcFilter === 'DEYU'
                      ? 'border-emerald-600 bg-emerald-600 text-white shadow-xs'
                      : 'border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                  }`}
                >
                  デユウのみ（{deyuCount}件）
                </button>
              )}

              <button
                type="button"
                onClick={() => setRcFilter('ALL')}
                className={`rounded-md border px-2.5 py-1 text-xs font-semibold transition cursor-pointer ${
                  rcFilter === 'ALL'
                    ? 'border-[#0F172A] bg-[#0F172A] text-white'
                    : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-[#F1F5F9]'
                }`}
              >
                すべて（{activeSheet.rows.length}件）
              </button>

              {activeSheet.rcStaffOptions
                .filter((opt) => !isDeyuRcStaff(opt.value))
                .map((opt) => (
                  <button
                    key={opt.value}
                    type="button"
                    onClick={() => setRcFilter(opt.value)}
                    className={`rounded-md border px-2.5 py-1 text-xs font-semibold transition cursor-pointer ${
                      rcFilter === opt.value
                        ? 'border-slate-700 bg-slate-700 text-white'
                        : 'border-[#E2E8F0] bg-white text-[#64748B] hover:bg-[#F8FAFC]'
                    }`}
                  >
                    {opt.value}（{opt.count}件）
                  </button>
                ))}

              {emptyRcCount > 0 && activeSheet.hasRcStaffColumn && (
                <button
                  type="button"
                  onClick={() => setRcFilter('EMPTY')}
                  className={`rounded-md border px-2.5 py-1 text-xs font-semibold transition cursor-pointer ${
                    rcFilter === 'EMPTY'
                      ? 'border-slate-700 bg-slate-700 text-white'
                      : 'border-[#E2E8F0] bg-white text-[#64748B] hover:bg-[#F8FAFC]'
                  }`}
                >
                  担当未設定（{emptyRcCount}件）
                </button>
              )}
            </div>

            {/* Duplicate & Actionable Summary Badges */}
            <div className="flex flex-wrap items-center gap-1.5 font-mono text-[11px] tabular-nums">
              <span className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-bold text-emerald-800">
                <UserPlus className="h-3 w-3" aria-hidden="true" />
                新規 {counts.totalNew}件
              </span>
              <span className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-2 py-0.5 font-bold text-sky-800">
                <GitMerge className="h-3 w-3" aria-hidden="true" />
                重複統合 {counts.totalMerge}件
              </span>
              <span className="inline-flex items-center gap-1 rounded border border-slate-200 bg-slate-100 px-2 py-0.5 font-semibold text-slate-600">
                <SkipForward className="h-3 w-3" aria-hidden="true" />
                登録済スキップ {counts.totalSkip}件
              </span>
            </div>
          </div>
        </div>

        {/* Preview Table */}
        <div className="flex-1 overflow-auto bg-[#F8FAFC] px-5 py-3">
          {evaluatedRows.length === 0 ? (
            <div className="rounded-lg border border-dashed border-[#CBD5E1] bg-white p-8 text-center text-sm text-[#64748B]">
              {uiLang === 'jp'
                ? '選択中の条件に一致する行がありません。'
                : 'Không có dòng dữ liệu nào khớp bộ lọc RC担当 đang chọn.'}
            </div>
          ) : (
            <div className="overflow-x-auto rounded-lg border border-[#E2E8F0] bg-white">
              <table className="min-w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 z-10 border-b border-[#E2E8F0] bg-[#F1F5F9] text-[11px] font-bold text-[#334155]">
                  <tr>
                    <th className="w-10 px-2.5 py-2 text-center">
                      <button
                        type="button"
                        onClick={handleToggleSelectAll}
                        disabled={counts.actionableTotal === 0}
                        className="inline-flex items-center justify-center text-[#334155] hover:text-[#0F172A] disabled:opacity-40 cursor-pointer"
                        title="新規・重複統合を全選択 / 解除"
                      >
                        {allActionableSelected ? (
                          <CheckSquare className="h-4 w-4 text-emerald-600" />
                        ) : (
                          <Square className="h-4 w-4" />
                        )}
                      </button>
                    </th>
                    <th className="px-2.5 py-2 whitespace-nowrap">判定</th>
                    <th className="px-2.5 py-2 whitespace-nowrap">RC担当</th>
                    <th className="px-2.5 py-2 whitespace-nowrap">KINTONE</th>
                    <th className="px-2.5 py-2 whitespace-nowrap">氏名・学校名</th>
                    <th className="px-2.5 py-2 whitespace-nowrap">国籍・性別・生年月日</th>
                    <th className="px-2.5 py-2 whitespace-nowrap">JLPT・特定技能</th>
                    <th className="px-2.5 py-2 whitespace-nowrap">補完項目 / 希望条件</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#E2E8F0]">
                  {evaluatedRows.map((row) => {
                    const { parsed, status, matchedCandidate, matchedBy, fieldsToEnrich } = row;
                    const c = parsed.candidateDraft;
                    const isChecked = checkedRowKeys.has(parsed.rowKey);
                    const isSkip = status === 'skip';

                    return (
                      <tr
                        key={parsed.rowKey}
                        className={`transition ${
                          isSkip
                            ? 'bg-slate-50/70 text-[#94A3B8]'
                            : status === 'merge'
                            ? 'bg-sky-50/35 hover:bg-sky-50/70'
                            : 'hover:bg-emerald-50/40'
                        }`}
                      >
                        <td className="px-2.5 py-2 text-center align-top">
                          <input
                            type="checkbox"
                            checked={isChecked}
                            disabled={isSkip}
                            onChange={() => toggleRowSelection(parsed.rowKey)}
                            className="mt-0.5 h-3.5 w-3.5 rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 disabled:opacity-40 cursor-pointer"
                          />
                        </td>

                        {/* Status Badge */}
                        <td className="px-2.5 py-2 align-top whitespace-nowrap">
                          {status === 'new' && (
                            <span className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[11px] font-bold text-emerald-700">
                              🆕 新規
                            </span>
                          )}
                          {status === 'merge' && (
                            <div className="space-y-0.5">
                              <span className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[11px] font-bold text-sky-700">
                                🔄 重複統合
                              </span>
                              <div className="text-[10px] font-medium text-sky-700">
                                {matchReasonLabel(matchedBy)}
                              </div>
                            </div>
                          )}
                          {status === 'skip' && (
                            <div className="space-y-0.5">
                              <span className="inline-flex items-center gap-1 rounded border border-slate-200 bg-slate-100 px-1.5 py-0.5 text-[11px] font-semibold text-slate-600">
                                ⏭️ 重複済
                              </span>
                              <div className="text-[10px] text-slate-500">
                                {matchReasonLabel(matchedBy)}
                              </div>
                            </div>
                          )}
                        </td>

                        {/* RC Staff */}
                        <td className="px-2.5 py-2 align-top whitespace-nowrap">
                          {parsed.rcStaff ? (
                            <span
                              className={`inline-block rounded px-1.5 py-0.5 text-[11px] font-semibold ${
                                isDeyuRcStaff(parsed.rcStaff)
                                  ? 'border border-emerald-200 bg-emerald-50 text-emerald-800'
                                  : 'border border-slate-200 bg-slate-100 text-slate-700'
                              }`}
                            >
                              {parsed.rcStaff}
                            </span>
                          ) : (
                            <span className="text-[#94A3B8]">-</span>
                          )}
                        </td>

                        {/* KINTONE */}
                        <td className="px-2.5 py-2 align-top font-mono text-[11px] whitespace-nowrap">
                          {c.kintoneId || <span className="text-[#94A3B8]">-</span>}
                        </td>

                        {/* Name + School */}
                        <td className="px-2.5 py-2 align-top">
                          <div className="font-bold text-[#0F172A]">{c.name}</div>
                          {c.schoolName && (
                            <div className="mt-0.5 text-[11px] text-indigo-700">
                              🏫 {c.schoolName}
                              {c.graduationDate ? `（卒:${c.graduationDate}）` : ''}
                            </div>
                          )}
                          {matchedCandidate && (
                            <div className="mt-0.5 text-[10px] text-sky-700">
                              既存CRM: {matchedCandidate.name}
                              {matchedCandidate.kintoneId ? ` [${matchedCandidate.kintoneId}]` : ''}
                            </div>
                          )}
                        </td>

                        {/* Nationality / Gender / DOB */}
                        <td className="px-2.5 py-2 align-top whitespace-nowrap">
                          <div className="flex flex-wrap items-center gap-1">
                            <span>{c.nationality || '-'}</span>
                            <span className="text-[#94A3B8]">/</span>
                            <span>{c.gender || '-'}</span>
                          </div>
                          <div className="mt-0.5 font-mono text-[11px] text-[#475569] tabular-nums">
                            {c.birthDate || '-'}
                            {c.age ? ` (${c.age}歳)` : ''}
                          </div>
                        </td>

                        {/* JLPT / Tokutei */}
                        <td className="px-2.5 py-2 align-top">
                          <span className="inline-block rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 font-mono text-[11px] font-bold text-[#0F172A]">
                            {c.jlpt || '要確認'}
                          </span>
                          {c.passedExam && (
                            <div className="mt-0.5 max-w-[160px] truncate text-[11px] text-[#475569]" title={c.passedExam}>
                              {c.passedExam}
                            </div>
                          )}
                        </td>

                        {/* Enrichments or Desired Info */}
                        <td className="px-2.5 py-2 align-top">
                          {status === 'merge' && fieldsToEnrich.length > 0 ? (
                            <div className="flex flex-wrap gap-1">
                              {fieldsToEnrich.map((item) => (
                                <span
                                  key={item.field}
                                  className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-800"
                                  title={`${item.labelJa}: ${item.value}`}
                                >
                                  +{item.labelJa}
                                </span>
                              ))}
                            </div>
                          ) : status === 'skip' ? (
                            <span className="text-[11px] text-slate-400">
                              不足項目なし（既存データを保持）
                            </span>
                          ) : (
                            <div className="max-w-[220px] space-y-0.5 text-[11px] text-[#475569]">
                              {c.desiredIndustry && (
                                <div className="truncate" title={c.desiredIndustry}>
                                  職種: {c.desiredIndustry}
                                </div>
                              )}
                              {c.desiredArea && (
                                <div className="truncate" title={c.desiredArea}>
                                  希望地: {c.desiredArea}
                                </div>
                              )}
                              {c.phone && <div className="font-mono">TEL: {c.phone}</div>}
                            </div>
                          )}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-[#E2E8F0] bg-white px-5 py-3">
          <div className="text-xs text-[#475569]">
            {uiLang === 'jp' ? (
              <span>
                ※ 重複候補者は新規作成せず、既存の進捗・履歴を残したまま不足情報のみ補完します。
              </span>
            ) : (
              <span>
                ※ Ứng viên đã có trên CRM sẽ không bị tạo trùng; chỉ cập nhật bổ sung các trường còn thiếu và giữ nguyên toàn bộ lịch sử.
              </span>
            )}
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-[#E2E8F0] bg-white px-3.5 py-2 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
            >
              キャンセル
            </button>
            <button
              type="button"
              disabled={counts.selectedTotal === 0}
              onClick={handleConfirm}
              className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-4 py-2 text-xs font-bold text-white shadow-xs hover:bg-emerald-700 disabled:cursor-not-allowed disabled:opacity-45 cursor-pointer"
            >
              ✅ インポート実行（新規 {counts.selectedNew}件・統合 {counts.selectedMerge}件）
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
