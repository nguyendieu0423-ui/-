import ExcelJS from 'exceljs';
import type { Candidate, KyujinCompany } from '../types/crm';
import {
  buildGenderJlptCrossTab,
  normalizeGenderBucket,
  normalizeJlptBucket,
} from './genderInferenceHelpers';
import {
  FREE_JINZAI_NEUTRAL_SUMMARY_LINE,
  buildFreeJinzaiBreakdownRows,
  summarizeFreeJinzaiBreakdownRows,
} from './dailySpeedupHelpers';
import type { MonthOverMonthReportComparison } from './reportAnalyticsHelpers';
import { getJstTodayYmd } from './resignationHelpers';

export interface CandidateExcelExportParams {
  candidates: Candidate[];
  freeJinzaiSourceCandidates?: Candidate[];
  kyujins?: KyujinCompany[];
  momComparison?: MonthOverMonthReportComparison | null;
  uiLang?: 'jp' | 'vi';
  fileNamePrefix?: string;
  scopeLabel?: string;
}

const THIN_BORDER: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FFCBD5E1' } };
const HEADER_BORDER: Partial<ExcelJS.Borders> = {
  top: THIN_BORDER,
  left: THIN_BORDER,
  bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
  right: THIN_BORDER,
};
const CELL_BORDER: Partial<ExcelJS.Borders> = {
  top: THIN_BORDER,
  left: THIN_BORDER,
  bottom: THIN_BORDER,
  right: THIN_BORDER,
};

function channelDisplayLabel(cand: Candidate): string {
  if (cand._isSchool || cand.channel === 'school') return '日本語学校';
  if (cand.channel === 'company') return '自社FB';
  if (cand.channel === 'line') return 'LINE';
  if (cand.channel === 'pt' || cand.contactChannelType === 'pt_partner') {
    return cand.ptPartnerName ? `PT (${cand.ptPartnerName})` : 'PTパートナー';
  }
  if (cand.channel === 'other') return 'その他・知人紹介';
  return '個人FB';
}

export async function buildCandidatesWithGenderJlptWorkbookBuffer({
  candidates,
  freeJinzaiSourceCandidates,
  kyujins = [],
  momComparison,
  uiLang = 'jp',
  scopeLabel,
}: Omit<CandidateExcelExportParams, 'fileNamePrefix'>): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Tokutei CRM';
  wb.created = new Date();

  const crossTab = buildGenderJlptCrossTab(candidates);
  const dateStamp = new Date().toISOString().slice(0, 10);

  // =========================================================
  // Sheet 1: 性別 × 日本語レベル 集計 (Synchronized with Sheet 2)
  // =========================================================
  const wsSummary = wb.addWorksheet('性別×日本語レベル集計', {
    views: [{ state: 'frozen', ySplit: 4 }],
  });

  wsSummary.columns = [
    { key: 'jlpt', width: 30 },
    { key: 'male', width: 13 },
    { key: 'inferredMale', width: 14 },
    { key: 'female', width: 13 },
    { key: 'inferredFemale', width: 14 },
    { key: 'unconfirmed', width: 15 },
    { key: 'total', width: 13 },
    { key: 'pct', width: 12 },
  ];

  wsSummary.mergeCells('A1:H1');
  const titleCell = wsSummary.getCell('A1');
  titleCell.value =
    uiLang === 'jp'
      ? '求職者一覧 性別 × 日本語レベル 集計表（一覧データ完全同期）'
      : 'Bảng tổng hợp Giới tính × Trình độ tiếng Nhật (Đồng bộ 100% danh sách)';
  titleCell.font = { name: 'Yu Gothic', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsSummary.getRow(1).height = 28;

  wsSummary.mergeCells('A2:H2');
  const metaCell = wsSummary.getCell('A2');
  const inferredTotal = crossTab.totals.inferredMale + crossTab.totals.inferredFemale;
  metaCell.value =
    uiLang === 'jp'
      ? `出力日: ${dateStamp} ｜ 対象: ${scopeLabel || 'すべて'} ｜ 総人数: ${crossTab.totals.total}名（男 ${crossTab.totals.male} / 女 ${crossTab.totals.female} / 未確認 ${crossTab.totals.unconfirmed}・うち推定 ${inferredTotal}名）`
      : `Ngày xuất: ${dateStamp} | Phạm vi: ${scopeLabel || 'Tất cả'} | Tổng: ${crossTab.totals.total} (Nam ${crossTab.totals.male} / Nữ ${crossTab.totals.female} / Chưa rõ ${crossTab.totals.unconfirmed} · Suy đoán ${inferredTotal})`;
  metaCell.font = { name: 'Yu Gothic', size: 10, color: { argb: 'FF334155' } };
  metaCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  metaCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsSummary.getRow(2).height = 22;

  wsSummary.getRow(3).height = 8;

  const summaryHeaders = [
    '日本語レベル',
    '男 (名)',
    'うち推定[男]',
    '女 (名)',
    'うち推定[女]',
    '未確認 (名)',
    '合計 (名)',
    '構成比 (%)',
  ];
  const headerRow = wsSummary.getRow(4);
  headerRow.height = 24;
  summaryHeaders.forEach((label, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = label;
    cell.font = { name: 'Yu Gothic', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    cell.alignment = { vertical: 'middle', horizontal: idx === 0 ? 'left' : 'center' };
    cell.border = HEADER_BORDER;
  });

  crossTab.rows.forEach((row, idx) => {
    const rIdx = 5 + idx;
    const wsRow = wsSummary.getRow(rIdx);
    const labelLen = String(row.jlpt || '').length;
    wsRow.height = labelLen > 18 ? Math.min(72, Math.max(24, Math.ceil(labelLen / 18) * 16)) : 21;
    const pct =
      crossTab.totals.total > 0
        ? Math.round((row.total / crossTab.totals.total) * 1000) / 10
        : 0;
    const values: (string | number)[] = [
      row.jlpt,
      row.male,
      row.inferredMale,
      row.female,
      row.inferredFemale,
      row.unconfirmed,
      row.total,
      pct,
    ];
    values.forEach((val, cIdx) => {
      const cell = wsRow.getCell(cIdx + 1);
      cell.value = val;
      cell.font = {
        name: 'Yu Gothic',
        size: 10,
        bold: cIdx === 0 || cIdx === 6,
        color: {
          argb:
            cIdx === 5 && row.unconfirmed > 0
              ? 'FFB45309'
              : cIdx === 2 || cIdx === 4
              ? 'FF475569'
              : 'FF0F172A',
        },
      };
      if (idx % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
      if (cIdx === 5 && row.unconfirmed > 0) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      }
      cell.alignment = {
        vertical: 'middle',
        horizontal: cIdx === 0 ? 'left' : 'right',
        indent: cIdx === 0 ? 1 : 0,
        wrapText: cIdx === 0,
      };
      if (cIdx === 7) {
        cell.numFmt = '0.0"%"';
      } else if (cIdx >= 1) {
        cell.numFmt = '#,##0';
      }
      cell.border = CELL_BORDER;
    });
  });

  const totalRowIdx = 5 + crossTab.rows.length;
  const totalWsRow = wsSummary.getRow(totalRowIdx);
  totalWsRow.height = 24;
  const totalValues: (string | number)[] = [
    crossTab.totals.jlpt,
    crossTab.totals.male,
    crossTab.totals.inferredMale,
    crossTab.totals.female,
    crossTab.totals.inferredFemale,
    crossTab.totals.unconfirmed,
    crossTab.totals.total,
    crossTab.totals.total > 0 ? 100 : 0,
  ];
  totalValues.forEach((val, cIdx) => {
    const cell = totalWsRow.getCell(cIdx + 1);
    cell.value = val;
    cell.font = { name: 'Yu Gothic', size: 10, bold: true, color: { argb: 'FF065F46' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD1FAE5' } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: cIdx === 0 ? 'left' : 'right',
      indent: cIdx === 0 ? 1 : 0,
    };
    if (cIdx === 7) {
      cell.numFmt = '0.0"%"';
    } else if (cIdx >= 1) {
      cell.numFmt = '#,##0';
    }
    cell.border = {
      top: { style: 'medium', color: { argb: 'FF065F46' } },
      bottom: { style: 'double', color: { argb: 'FF065F46' } },
      left: THIN_BORDER,
      right: THIN_BORDER,
    };
  });

  // Optional Monthly KPI + 前月比 Summary Table on Sheet 1 when exporting Report with MoM
  if (momComparison) {
    const startMomRow = totalRowIdx + 2;
    wsSummary.mergeCells(`A${startMomRow}:H${startMomRow}`);
    const momTitle = wsSummary.getCell(`A${startMomRow}`);
    momTitle.value =
      uiLang === 'jp'
        ? `月別実績・前月比サマリー (${momComparison.currentYm} vs ${momComparison.previousYm})`
        : `Tổng hợp tháng & So với tháng trước (${momComparison.currentYm} vs ${momComparison.previousYm})`;
    momTitle.font = { name: 'Yu Gothic', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    momTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
    momTitle.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    wsSummary.getRow(startMomRow).height = 24;

    const momHeaders = [
      '指標',
      `${momComparison.currentYm} (当月)`,
      `${momComparison.previousYm} (前月)`,
      '前月比 (増減)',
      '増減率 (%)',
    ];
    const momHRow = wsSummary.getRow(startMomRow + 1);
    momHRow.height = 22;
    momHeaders.forEach((h, idx) => {
      const c = momHRow.getCell(idx + 1);
      c.value = h;
      c.font = { name: 'Yu Gothic', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
      c.alignment = { vertical: 'middle', horizontal: idx === 0 ? 'left' : 'right' };
      c.border = HEADER_BORDER;
    });

    const momItems: Array<{ label: string; d: { current: number; previous: number; diff: number; pctChange: number | null } }> = [
      { label: '登録数', d: momComparison.deltas.registeredCount },
      { label: '面談数', d: momComparison.deltas.mendanCount },
      { label: '推薦数', d: momComparison.deltas.proposedCount },
      { label: '面接数', d: momComparison.deltas.interviewCount },
      { label: '内定数', d: momComparison.deltas.naiteiCount },
      { label: '入社数', d: momComparison.deltas.joinedCount },
      { label: '退職数', d: momComparison.deltas.resignedCount },
    ];
    momItems.forEach((item, idx) => {
      const r = wsSummary.getRow(startMomRow + 2 + idx);
      r.height = 20;
      const diffStr = item.d.diff > 0 ? `+${item.d.diff}` : `${item.d.diff}`;
      const pctStr =
        item.d.pctChange !== null
          ? `${item.d.pctChange > 0 ? '+' : ''}${item.d.pctChange}%`
          : '—';
      const vals: (string | number)[] = [
        item.label,
        item.d.current,
        item.d.previous,
        diffStr,
        pctStr,
      ];
      vals.forEach((v, cIdx) => {
        const cell = r.getCell(cIdx + 1);
        cell.value = v;
        cell.font = {
          name: 'Yu Gothic',
          size: 10,
          bold: cIdx === 0 || cIdx === 3,
          color: {
            argb:
              cIdx === 3 || cIdx === 4
                ? item.d.diff > 0
                  ? 'FF047857'
                  : item.d.diff < 0
                  ? 'FFBE123C'
                  : 'FF475569'
                : 'FF0F172A',
          },
        };
        cell.alignment = { vertical: 'middle', horizontal: cIdx === 0 ? 'left' : 'right' };
        cell.border = CELL_BORDER;
      });
    });
  }

  // =========================================================
  // Sheet 2: フリー人材内訳 (提案・マッチング中 / 営業依頼・待ち + 中立サマリー)
  // =========================================================
  const freeSource = freeJinzaiSourceCandidates || candidates;
  const freeRows = buildFreeJinzaiBreakdownRows(freeSource, getJstTodayYmd(), kyujins);
  const freeSummary = summarizeFreeJinzaiBreakdownRows(freeRows);

  const wsFree = wb.addWorksheet('フリー人材内訳', {
    views: [{ state: 'frozen', ySplit: 5 }],
  });

  wsFree.columns = [
    { key: 'name', width: 24 },
    { key: 'id', width: 14 },
    { key: 'nationality', width: 14 },
    { key: 'jlpt', width: 11 },
    { key: 'desiredArea', width: 20 },
    { key: 'streamLabel', width: 24 },
    { key: 'guidanceMemo', width: 52 },
    { key: 'followUpInfo', width: 32 },
    { key: 'missingCount', width: 13 },
  ];

  wsFree.mergeCells('A1:I1');
  const freeTitle = wsFree.getCell('A1');
  freeTitle.value =
    uiLang === 'jp'
      ? 'フリー人材内訳（提案・マッチング中（再案内/再開） ／ 営業依頼・待ち）'
      : 'Chi tiết Free Jinzai (Đang đề xuất・Khớp đơn / Đã nhờ Eigyo・Đang chờ)';
  freeTitle.font = { name: 'Yu Gothic', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  freeTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
  freeTitle.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsFree.getRow(1).height = 28;

  wsFree.mergeCells('A2:I2');
  const freeMeta = wsFree.getCell('A2');
  freeMeta.value =
    uiLang === 'jp'
      ? `出力日: ${dateStamp} ｜ 対象: ${scopeLabel || 'すべて'} ｜ 計${freeSummary.totalCount}名（提案・マッチング中: ${freeSummary.reproposalCount}名[別案件案内 ${freeSummary.otherJobGuidanceCount} / 旧求人再開確認 ${freeSummary.oldJobReopenCount}] ／ 営業依頼・待ち: ${freeSummary.eigyoKaitakuCount}名）｜ エリア不一致・合致求人なし: ${freeSummary.areaMismatchOrNoMatchCount}名 ｜ 営業催促期限超過: ${freeSummary.overdueFollowUpCount}名`
      : `Ngày: ${dateStamp} | Phạm vi: ${scopeLabel || 'Tất cả'} | Tổng ${freeSummary.totalCount} (Đề xuất/Khớp: ${freeSummary.reproposalCount} [Đơn khác ${freeSummary.otherJobGuidanceCount} / Mở lại ${freeSummary.oldJobReopenCount}] / Nhờ Eigyo・Chờ: ${freeSummary.eigyoKaitakuCount}) | Lệch vùng・Chưa khớp đơn: ${freeSummary.areaMismatchOrNoMatchCount} | Quá hạn nhắc Eigyo: ${freeSummary.overdueFollowUpCount}`;
  freeMeta.font = { name: 'Yu Gothic', size: 9.5, bold: true, color: { argb: 'FF334155' } };
  freeMeta.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
  freeMeta.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsFree.getRow(2).height = 22;

  wsFree.mergeCells('A3:I3');
  const freeNeutral = wsFree.getCell('A3');
  freeNeutral.value = FREE_JINZAI_NEUTRAL_SUMMARY_LINE;
  freeNeutral.font = { name: 'Yu Gothic', size: 9.5, bold: true, color: { argb: 'FF1E293B' } };
  freeNeutral.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  freeNeutral.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsFree.getRow(3).height = 21;

  wsFree.getRow(4).height = 8;

  const freeHeaders = [
    '氏名',
    'ID',
    '国籍',
    '日本語',
    '希望エリア',
    '区分',
    '案内/再開メモ',
    '催促回数・経過日数',
    '不足項目数',
  ];
  const freeHRow = wsFree.getRow(5);
  freeHRow.height = 24;
  freeHeaders.forEach((h, idx) => {
    const cell = freeHRow.getCell(idx + 1);
    cell.value = h;
    cell.font = { name: 'Yu Gothic', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    cell.alignment = { vertical: 'middle', horizontal: idx === 8 ? 'center' : 'left' };
    cell.border = HEADER_BORDER;
  });

  freeRows.forEach((row, idx) => {
    const r = wsFree.getRow(6 + idx);
    r.height = 24;
    const vals: (string | number)[] = [
      row.name,
      row.kintoneId,
      row.nationality,
      row.jlpt,
      row.desiredArea,
      row.streamLabel,
      row.guidanceMemo,
      row.followUpDisplay,
      row.missingCount,
    ];
    vals.forEach((v, cIdx) => {
      const cell = r.getCell(cIdx + 1);
      cell.value = v;
      cell.font = {
        name: 'Yu Gothic',
        size: 9.5,
        bold: cIdx === 0 || cIdx === 5 || cIdx === 8 || (cIdx === 7 && row.isEigyoFollowUpOverdue),
        color: {
          argb:
            cIdx === 5
              ? row.stream === 'reproposal'
                ? 'FF5B21B6'
                : 'FF92400E'
              : cIdx === 7 && row.isEigyoFollowUpOverdue
              ? 'FFBE123C'
              : cIdx === 8 && row.missingCount > 0
              ? 'FFB45309'
              : 'FF0F172A',
        },
      };
      if (cIdx === 5) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: row.stream === 'reproposal' ? 'FFEDE9FE' : 'FFFEF3C7' },
        };
      } else if (cIdx === 7 && row.isEigyoFollowUpOverdue) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFE4E6' } };
      } else if (idx % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
      cell.alignment = {
        vertical: 'middle',
        horizontal: cIdx === 3 || cIdx === 8 ? 'center' : 'left',
      };
      if (cIdx === 8) cell.numFmt = '#,##0';
      cell.border = CELL_BORDER;
    });
  });

  if (freeRows.length > 0) {
    wsFree.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: 5 + freeRows.length, column: freeHeaders.length },
    };
  }

  // =========================================================
  // Sheet 3: 求職者一覧 (Exact same candidate records)
  // =========================================================
  const wsList = wb.addWorksheet('求職者一覧', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  wsList.columns = [
    { key: 'no', width: 6 },
    { key: 'kintoneId', width: 13 },
    { key: 'name', width: 26 },
    { key: 'fbName', width: 24 },
    { key: 'nationality', width: 14 },
    { key: 'gender', width: 10 },
    { key: 'genderStatus', width: 11 },
    { key: 'genderEvidence', width: 26 },
    { key: 'jlpt', width: 13 },
    { key: 'channel', width: 16 },
    { key: 'visaStatus', width: 18 },
    { key: 'visaExpiry', width: 13 },
    { key: 'desiredIndustry', width: 20 },
    { key: 'desiredArea', width: 16 },
    { key: 'progressStatus', width: 24 },
    { key: 'proposedCompany', width: 24 },
    { key: 'mendanDate', width: 13 },
    { key: 'lastContactDate', width: 13 },
    { key: 'phone', width: 16 },
    { key: 'memo', width: 40 },
  ];

  const listHeaders = [
    'No.',
    '管理番号',
    '氏名',
    'FB名',
    '国籍',
    '性別',
    '性別区分',
    '推定根拠',
    '日本語レベル',
    'チャネル',
    '在留資格',
    '在留期限',
    '希望分野',
    '希望エリア',
    '進捗',
    '提案先企業',
    '面談日',
    '最終連絡日',
    '電話番号',
    'メモ',
  ];

  const listHeaderRow = wsList.getRow(1);
  listHeaderRow.height = 24;
  listHeaders.forEach((h, idx) => {
    const cell = listHeaderRow.getCell(idx + 1);
    cell.value = h;
    cell.font = { name: 'Yu Gothic', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF16A34A' } };
    cell.alignment = { vertical: 'middle', horizontal: idx === 0 || idx === 5 || idx === 6 ? 'center' : 'left' };
    cell.border = HEADER_BORDER;
  });

  candidates.forEach((cand, idx) => {
    const gBucket = normalizeGenderBucket(cand.gender);
    const genderCategory =
      gBucket === '未確認' ? '未確認' : cand.genderInferred ? '推定' : '確定';
    const jlptNorm = normalizeJlptBucket(cand.jlpt);
    const row = wsList.getRow(idx + 2);
    row.height = 20;

    const vals: (string | number)[] = [
      idx + 1,
      cand.kintoneId || '',
      cand.name || '',
      cand.fbName || '',
      cand.nationality || '',
      gBucket,
      genderCategory,
      cand.genderInferred ? cand.genderInferenceEvidence || '' : '',
      jlptNorm,
      channelDisplayLabel(cand),
      cand.visaStatus || '',
      cand.visaExpiry || '',
      cand.desiredIndustry || '',
      cand.desiredArea || '',
      cand.progressStatus || '新規相談',
      cand.naiteiCompany || cand.proposedCompany || '',
      cand.mendanDate || '',
      cand.lastContactDate || '',
      cand.phone || '',
      String(cand.memo || '').replace(/\r?\n/g, ' '),
    ];

    vals.forEach((v, cIdx) => {
      const cell = row.getCell(cIdx + 1);
      cell.value = v;
      cell.font = {
        name: 'Yu Gothic',
        size: 9.5,
        bold: cIdx === 5 || cIdx === 6,
        color: {
          argb:
            cIdx === 5 || cIdx === 6
              ? gBucket === '未確認'
                ? 'FFB45309'
                : cand.genderInferred
                ? 'FF0369A1'
                : 'FF0F172A'
              : 'FF0F172A',
        },
      };
      if (gBucket === '未確認' && (cIdx === 5 || cIdx === 6)) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
      } else if (cand.genderInferred && (cIdx === 5 || cIdx === 6)) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE0F2FE' } };
      } else if (idx % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
      cell.alignment = {
        vertical: 'middle',
        horizontal: cIdx === 0 || cIdx === 5 || cIdx === 6 || cIdx === 8 ? 'center' : 'left',
      };
      cell.border = CELL_BORDER;
    });
  });

  wsList.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(1, candidates.length + 1), column: listHeaders.length },
  };

  const rawBuf = await wb.xlsx.writeBuffer();
  return rawBuf instanceof Uint8Array ? rawBuf : new Uint8Array(rawBuf);
}

export async function exportCandidatesWithGenderJlptExcel({
  candidates,
  freeJinzaiSourceCandidates,
  kyujins,
  momComparison,
  uiLang = 'jp',
  fileNamePrefix = 'TokuteiCRM_求職者一覧_性別JLPT集計',
  scopeLabel,
}: CandidateExcelExportParams): Promise<string> {
  const buffer = await buildCandidatesWithGenderJlptWorkbookBuffer({
    candidates,
    freeJinzaiSourceCandidates,
    kyujins,
    momComparison,
    uiLang,
    scopeLabel,
  });
  const dateTag = new Date().toISOString().slice(0, 10);
  const safePrefix = fileNamePrefix.replace(/[\\/:*?"<>|\s]+/g, '_');
  const fileName = `${safePrefix}_${dateTag}.xlsx`;

  const arrayCopy = new Uint8Array(buffer.byteLength);
  arrayCopy.set(buffer);
  const blob = new Blob([arrayCopy], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return fileName;
}
