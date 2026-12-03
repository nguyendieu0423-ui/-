import * as XLSX from 'xlsx';
import type {
  Candidate,
  NyukanBilingualLang,
  ResignationRecord,
  WeeklyFollowupContactState,
  WeeklyFollowupHistoryEntry,
  WeeklyFollowupReaction,
  WeeklyFollowupRecord,
  WeeklyFollowupWeekday,
  WeeklyVisaRenewalLogEntry,
  WeeklyVisaRenewalStage,
} from '../types/crm';
import {
  addDaysToYmd,
  DEFAULT_NYUKAN_REASON_CODE,
  getJstTodayYmd,
  normalizeFlexibleDateToYmd,
  normalizeResignationNationality,
  sanitizeResidenceCardNumber,
  subtractDaysFromYmd,
} from './resignationHelpers';
import {
  getBilingualLangForNationality,
  normalizeCompanyMatchKey,
  normalizePersonNameKey,
  parseTabSeparatedMatrix,
} from './nyukanHelpers';

export const DEFAULT_WEEKLY_SENDER_BIRTH_YEAR = 1999;

export const WEEKLY_WEEKDAY_OPTIONS: WeeklyFollowupWeekday[] = [
  '火曜',
  '水曜',
  '木曜',
  '金曜',
  '未設定',
];

export const WEEKLY_REACTION_META: Record<
  WeeklyFollowupReaction,
  {
    labelJa: string;
    labelVi: string;
    badgeClass: string;
    icon: string;
  }
> = {
  good: {
    labelJa: '🟢 良好・問題なし',
    labelVi: '🟢 Ổn định / Tốt',
    badgeClass: 'bg-emerald-50 text-emerald-700 border-emerald-200',
    icon: '🟢',
  },
  needs_followup: {
    labelJa: '🟡 要フォロー',
    labelVi: '🟡 Cần hỏi thêm',
    badgeClass: 'bg-amber-50 text-amber-800 border-amber-200',
    icon: '🟡',
  },
  needs_interview: {
    labelJa: '🔴 要面談・緊急対応',
    labelVi: '🔴 Cần gặp / Xử lý gấp',
    badgeClass: 'bg-rose-50 text-rose-700 border-rose-200',
    icon: '🔴',
  },
  resigning_excluded: {
    labelJa: '📤 退職予定（対象外）',
    labelVi: '📤 Sắp nghỉ việc (Đã chuyển)',
    badgeClass: 'bg-slate-100 text-slate-600 border-slate-300',
    icon: '📤',
  },
  self_support_switched: {
    labelJa: '🏢 自社支援切替（支援終了）',
    labelVi: '🏢 Chuyển tự shien (Kết thúc ủy thác)',
    badgeClass: 'bg-indigo-50 text-indigo-800 border-indigo-200',
    icon: '🏢',
  },
};

export const WEEKLY_VISA_STAGE_OPTIONS: WeeklyVisaRenewalStage[] = [
  'normal',
  'intent_confirming',
  'preparing_docs',
  'nyukan_applying',
  'renewed_completed',
];

export const WEEKLY_VISA_STAGE_META: Record<
  WeeklyVisaRenewalStage,
  {
    labelJa: string;
    labelVi: string;
    shortJa: string;
    shortVi: string;
    badgeClass: string;
  }
> = {
  normal: {
    labelJa: '🟢 通常（有効期間十分）',
    labelVi: '🟢 Bình thường (Còn hạn > 120 ngày)',
    shortJa: '🟢 通常',
    shortVi: '🟢 Bình thường',
    badgeClass: 'border-emerald-200 bg-emerald-50 text-emerald-700',
  },
  intent_confirming: {
    labelJa: '🟠 更新意向確認中（90〜120日以内・継続意向確認）',
    labelVi: '🟠 Hỏi ý định gia hạn (Hết hạn ≤120 ngày)',
    shortJa: '🟠 意向確認中',
    shortVi: '🟠 Chưa hỏi ý định',
    badgeClass: 'border-amber-300 bg-amber-50 text-amber-800',
  },
  preparing_docs: {
    labelJa: '📝 書類準備中（更新確定・書類収集）',
    labelVi: '📝 Đang chuẩn bị hồ sơ gia hạn',
    shortJa: '📝 書類準備中',
    shortVi: '📝 Chuẩn bị hồ sơ',
    badgeClass: 'border-violet-300 bg-violet-50 text-violet-800',
  },
  nyukan_applying: {
    labelJa: '🛂 入管申請中（結果待ち）',
    labelVi: '🛂 Đã nộp Nyukan (Đang chờ kết quả)',
    shortJa: '🛂 入管申請中',
    shortVi: '🛂 Đang xin (申請中)',
    badgeClass: 'border-sky-300 bg-sky-50 text-sky-800',
  },
  renewed_completed: {
    labelJa: '🎉 更新完了・新カード受領済',
    labelVi: '🎉 Đã xin xong & Nhận thẻ mới',
    shortJa: '🎉 更新完了',
    shortVi: '🎉 Đã xong Visa mới',
    badgeClass: 'border-teal-300 bg-teal-50 text-teal-800',
  },
};

export interface WeeklyCheckinTopicInfo {
  index: 0 | 1 | 2 | 3;
  titleJa: string;
  titleVi: string;
  shortJa: string;
  shortVi: string;
}

export const WEEKLY_CHECKIN_TOPICS: WeeklyCheckinTopicInfo[] = [
  {
    index: 0,
    titleJa: '1. 体調・健康確認',
    titleVi: '1. Hỏi thăm sức khỏe',
    shortJa: '体調確認',
    shortVi: 'Sức khỏe',
  },
  {
    index: 1,
    titleJa: '2. 職場・業務状況',
    titleVi: '2. Tình hình công việc',
    shortJa: '職場・業務',
    shortVi: 'Công việc',
  },
  {
    index: 2,
    titleJa: '3. シフト・給与確認',
    titleVi: '3. Ca làm & lương thưởng',
    shortJa: 'シフト・給与',
    shortVi: 'Ca & lương',
  },
  {
    index: 3,
    titleJa: '4. 生活・面談フォロー',
    titleVi: '4. Đời sống & hỗ trợ',
    shortJa: '生活・面談',
    shortVi: 'Đời sống',
  },
];

export function getJstNowDateTime(): string {
  const now = new Date();
  const parts = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Tokyo',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  }).formatToParts(now);

  const getPart = (type: Intl.DateTimeFormatPartTypes) =>
    parts.find((p) => p.type === type)?.value || '00';
  const hh = getPart('hour') === '24' ? '00' : getPart('hour');
  return `${getPart('year')}-${getPart('month')}-${getPart('day')} ${hh}:${getPart('minute')}`;
}

export function normalizeWeeklyWeekday(raw?: unknown): WeeklyFollowupWeekday {
  const s = String(raw || '').trim().toLowerCase();
  if (!s) return '未設定';
  if (/火|tue|tuesday|thứ\s*3|thu\s*3/.test(s)) return '火曜';
  if (/水|wed|wednesday|thứ\s*4|thu\s*4/.test(s)) return '水曜';
  if (/木|thu(?!\s*[356])|thursday|thứ\s*5|thu\s*5/.test(s)) return '木曜';
  if (/金|fri|friday|thứ\s*6|thu\s*6/.test(s)) return '金曜';
  return '未設定';
}

export function normalizeWeeklyGender(raw?: unknown): '男' | '女' | '' {
  const s = String(raw || '').trim().toLowerCase();
  if (!s) return '';
  if (/^(男|男性|m|male|nam)$/.test(s) || s.includes('男')) return '男';
  if (/^(女|女性|f|female|nữ|nu)$/.test(s) || s.includes('女')) return '女';
  return '';
}

export function parseBirthYearFromFlexibleInput(
  rawYear?: unknown,
  rawBirthDate?: unknown
): number | undefined {
  const tryParse = (val: unknown): number | undefined => {
    if (typeof val === 'number' && Number.isFinite(val)) {
      const y = Math.round(val);
      if (y >= 1940 && y <= 2020) return y;
    }
    const s = String(val || '')
      .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
      .trim();
    if (!s) return undefined;

    const fourDigit = s.match(/(?:^|\D)(19\d{2}|20[0-2]\d)(?:\D|$)/);
    if (fourDigit) {
      const y = Number(fourDigit[1]);
      if (y >= 1940 && y <= 2020) return y;
    }

    const wareki = s.match(/(昭和|平成|令和)\s*(元|\d{1,2})\s*年/);
    if (wareki) {
      const eraNum = wareki[2] === '元' ? 1 : Number(wareki[2]);
      const base = wareki[1] === '昭和' ? 1925 : wareki[1] === '平成' ? 1988 : 2018;
      const y = base + eraNum;
      if (y >= 1940 && y <= 2020) return y;
    }
    return undefined;
  };

  return tryParse(rawYear) ?? tryParse(rawBirthDate);
}

export function normalizeWeeklyFollowupDates(
  record: WeeklyFollowupRecord
): WeeklyFollowupRecord {
  const lastContactDate = normalizeFlexibleDateToYmd(record.lastContactDate) || '';
  const explicitNext = normalizeFlexibleDateToYmd(record.nextScheduledDate) || '';
  const nextScheduledDate = lastContactDate ? addDaysToYmd(lastContactDate, 7) : explicitNext;
  const birthDate = normalizeFlexibleDateToYmd(record.birthDate) || record.birthDate || '';
  const birthYear = parseBirthYearFromFlexibleInput(record.birthYear, birthDate);
  const gender = normalizeWeeklyGender(record.gender) || record.gender || '';
  const visaExpiry = normalizeFlexibleDateToYmd(record.visaExpiry) || record.visaExpiry || '';
  const residenceCardNumber =
    sanitizeResidenceCardNumber(record.residenceCardNumber) || record.residenceCardNumber || '';
  const rawTopic = Number(record.topicIndex);
  const topicIndex = (
    rawTopic === 0 || rawTopic === 1 || rawTopic === 2 || rawTopic === 3 ? rawTopic : 0
  ) as 0 | 1 | 2 | 3;

  let contactState: WeeklyFollowupContactState = record.contactState || 'not_contacted';
  if (!record.contactState && lastContactDate) {
    contactState = 'waiting_reply';
  }

  const supportEndDate = normalizeFlexibleDateToYmd(record.supportEndDate) || '';
  const supportEndLegalDeadline = supportEndDate
    ? addDaysToYmd(supportEndDate, 14)
    : normalizeFlexibleDateToYmd(record.supportEndLegalDeadline) || '';
  const visaAppliedDate = normalizeFlexibleDateToYmd(record.visaAppliedDate) || '';
  const visaRenewedAt = normalizeFlexibleDateToYmd(record.visaRenewedAt) || '';

  return {
    ...record,
    nationality: record.nationality ? normalizeResignationNationality(record.nationality) : '',
    gender,
    birthDate,
    birthYear,
    visaExpiry,
    visaAppliedDate,
    visaRenewedAt,
    visaRenewalHistory: Array.isArray(record.visaRenewalHistory)
      ? record.visaRenewalHistory
      : [],
    residenceCardNumber,
    weekdaySchedule: normalizeWeeklyWeekday(record.weekdaySchedule),
    contactState,
    lastContactDate,
    nextScheduledDate,
    lastSentAt: record.lastSentAt || (lastContactDate ? `${lastContactDate}` : ''),
    lastReplyAt: record.lastReplyAt || '',
    historyLogs: Array.isArray(record.historyLogs) ? record.historyLogs : [],
    topicIndex,
    reactionStatus: record.reactionStatus || 'good',
    supportEndDate,
    supportEndLegalDeadline,
  };
}

function diffDaysYmd(fromYmd: string, toYmd: string): number {
  const m1 = fromYmd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const m2 = toYmd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m1 || !m2) return 0;
  const d1 = Date.UTC(Number(m1[1]), Number(m1[2]) - 1, Number(m1[3]));
  const d2 = Date.UTC(Number(m2[1]), Number(m2[2]) - 1, Number(m2[3]));
  return Math.round((d2 - d1) / (1000 * 60 * 60 * 24));
}

export interface WeeklyFollowupScheduleAssessment {
  kind: 'not_contacted' | 'waiting_reply' | 'reply_confirmed' | 'excluded' | 'self_support';
  isUrgent: boolean;
  daysUntilNext: number | null;
  overdueDays: number;
  sortPriority: number;
  badgeJa: string;
  badgeVi: string;
  tone: 'slate' | 'rose' | 'amber' | 'emerald' | 'indigo';
}

export function computeWeeklyFollowupScheduleStatus(
  record: WeeklyFollowupRecord,
  todayYmd = getJstTodayYmd()
): WeeklyFollowupScheduleAssessment {
  if (record.reactionStatus === 'self_support_switched') {
    return {
      kind: 'self_support',
      isUrgent: false,
      daysUntilNext: null,
      overdueDays: 0,
      sortPriority: 5,
      badgeJa: '🏢 自社支援切替（支援終了）',
      badgeVi: '🏢 自社支援切替（Đã chuyển công ty tự shien）',
      tone: 'indigo',
    };
  }

  if (record.reactionStatus === 'resigning_excluded') {
    return {
      kind: 'excluded',
      isUrgent: false,
      daysUntilNext: null,
      overdueDays: 0,
      sortPriority: 4,
      badgeJa: '📤 退職予定（対象外）',
      badgeVi: '📤 Đã chuyển nghỉ việc',
      tone: 'slate',
    };
  }

  const lastYmd = normalizeFlexibleDateToYmd(record.lastContactDate);
  const nextYmd =
    (lastYmd ? addDaysToYmd(lastYmd, 7) : normalizeFlexibleDateToYmd(record.nextScheduledDate)) || '';

  const daysUntilNext = nextYmd ? diffDaysYmd(todayYmd, nextYmd) : null;
  const inCurrentCycle = Boolean(lastYmd && nextYmd && daysUntilNext !== null && daysUntilNext > 0);

  if (!inCurrentCycle || record.contactState === 'not_contacted') {
    const overdueDays =
      daysUntilNext !== null && daysUntilNext < 0 ? Math.abs(daysUntilNext) : 0;
    const isDueToday = daysUntilNext === 0 && Boolean(lastYmd);
    return {
      kind: 'not_contacted',
      isUrgent: true,
      daysUntilNext: daysUntilNext ?? 0,
      overdueDays,
      sortPriority: overdueDays > 0 ? 0 : 1,
      badgeJa:
        overdueDays > 0
          ? `🔴 未連絡・期限超過 (+${overdueDays}日)`
          : isDueToday
          ? '🔴 未連絡（本日連絡予定）'
          : '🔴 未連絡（今週未送信）',
      badgeVi:
        overdueDays > 0
          ? `🔴 未連絡（Chưa nhắn tuần này · Quá hạn ${overdueDays} ngày）`
          : isDueToday
          ? '🔴 未連絡（Chưa nhắn tuần này · Đến hẹn hôm nay）'
          : '🔴 未連絡（Chưa nhắn tuần này）',
      tone: 'rose',
    };
  }

  if (record.contactState === 'reply_confirmed') {
    const replyLabel = record.lastReplyAt || lastYmd;
    return {
      kind: 'reply_confirmed',
      isUrgent: false,
      daysUntilNext,
      overdueDays: 0,
      sortPriority: 3,
      badgeJa: `🟢 返信確認済 (${replyLabel})`,
      badgeVi: `🟢 返信確認済（Đã nhắn & Đã nhận phản hồi ngày ${replyLabel}）`,
      tone: 'emerald',
    };
  }

  const sentLabel = record.lastSentAt || lastYmd;
  return {
    kind: 'waiting_reply',
    isUrgent: false,
    daysUntilNext,
    overdueDays: 0,
    sortPriority: 2,
    badgeJa: `🟡 連絡済・返信待ち (${sentLabel})`,
    badgeVi: `🟡 連絡済・返信待ち（Đã nhắn lúc ${sentLabel} — Đang chờ trả lời）`,
    tone: 'amber',
  };
}

export function markWeeklyRecordSent(
  record: WeeklyFollowupRecord,
  topicIndex: 0 | 1 | 2 | 3,
  messageText: string,
  sentAt = getJstNowDateTime()
): WeeklyFollowupRecord {
  const sentDateYmd = normalizeFlexibleDateToYmd(sentAt.slice(0, 10)) || getJstTodayYmd();
  const nextScheduledDate = addDaysToYmd(sentDateYmd, 7);
  const nextTopic = ((topicIndex + 1) % 4) as 0 | 1 | 2 | 3;
  const topicMeta = WEEKLY_CHECKIN_TOPICS[topicIndex];

  const newEntry: WeeklyFollowupHistoryEntry = {
    id: `hist_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    sentAt,
    sentDateYmd,
    topicIndex,
    topicLabel: `Tuần ${topicIndex + 1}: ${topicMeta.shortVi} (${topicMeta.shortJa})`,
    messagePreview: messageText.trim().slice(0, 260),
  };

  const prevLogs = Array.isArray(record.historyLogs) ? record.historyLogs : [];
  return normalizeWeeklyFollowupDates({
    ...record,
    contactState: 'waiting_reply',
    lastSentAt: sentAt,
    lastContactDate: sentDateYmd,
    nextScheduledDate,
    topicIndex: nextTopic,
    reactionStatus:
      record.reactionStatus === 'resigning_excluded' ? 'good' : record.reactionStatus,
    historyLogs: [newEntry, ...prevLogs].slice(0, 60),
    updatedAt: new Date().toISOString(),
  });
}

export function recordWeeklyFollowupReply(
  record: WeeklyFollowupRecord,
  reactionStatus: WeeklyFollowupReaction,
  replySummary: string,
  replyAt = getJstNowDateTime()
): WeeklyFollowupRecord {
  const cleanSummary = replySummary.trim();
  const sentDateYmd =
    normalizeFlexibleDateToYmd(record.lastContactDate) ||
    normalizeFlexibleDateToYmd(replyAt.slice(0, 10)) ||
    getJstTodayYmd();
  const nextScheduledDate = addDaysToYmd(sentDateYmd, 7);
  const prevLogs = Array.isArray(record.historyLogs) ? [...record.historyLogs] : [];

  const waitingIdx = prevLogs.findIndex((entry) => !entry.replyConfirmedAt);
  if (waitingIdx >= 0) {
    prevLogs[waitingIdx] = {
      ...prevLogs[waitingIdx],
      replyConfirmedAt: replyAt,
      reactionStatus,
      replySummary: cleanSummary || prevLogs[waitingIdx].replySummary || 'Đã phản hồi',
    };
  } else {
    const topicIdx = record.topicIndex ?? 0;
    const topicMeta = WEEKLY_CHECKIN_TOPICS[topicIdx];
    prevLogs.unshift({
      id: `hist_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      sentAt: record.lastSentAt || replyAt,
      sentDateYmd,
      topicIndex: topicIdx,
      topicLabel: `Tuần ${topicIdx + 1}: ${topicMeta.shortVi} (${topicMeta.shortJa})`,
      replyConfirmedAt: replyAt,
      reactionStatus,
      replySummary: cleanSummary || 'Đã phản hồi',
    });
  }

  return normalizeWeeklyFollowupDates({
    ...record,
    contactState: 'reply_confirmed',
    lastContactDate: sentDateYmd,
    nextScheduledDate,
    lastSentAt: record.lastSentAt || `${sentDateYmd}`,
    lastReplyAt: replyAt,
    reactionStatus,
    memo: cleanSummary || record.memo,
    historyLogs: prevLogs.slice(0, 60),
    updatedAt: new Date().toISOString(),
  });
}

/**
 * Parses either TSV (copy-pasted from Google Sheets) or CSV (Google Sheets CSV export / file).
 */
export function parseWeeklyFollowupCsvOrTsv(rawText: string): string[][] {
  const clean = String(rawText || '').replace(/^\uFEFF/, '').trim();
  if (!clean) return [];

  const firstLines = clean.split(/\r?\n/).slice(0, 5).join('\n');
  if (firstLines.includes('\t')) {
    return parseTabSeparatedMatrix(clean);
  }

  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let inQuotes = false;

  for (let i = 0; i < clean.length; i += 1) {
    const ch = clean[i];
    const next = clean[i + 1];

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        cell += '"';
        i += 1;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cell += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(cell.trim());
      cell = '';
    } else if (ch === '\r' && next === '\n') {
      row.push(cell.trim());
      if (row.some((c) => c !== '')) rows.push(row);
      row = [];
      cell = '';
      i += 1;
    } else if (ch === '\n' || ch === '\r') {
      row.push(cell.trim());
      if (row.some((c) => c !== '')) rows.push(row);
      row = [];
      cell = '';
    } else {
      cell += ch;
    }
  }

  row.push(cell.trim());
  if (row.some((c) => c !== '')) rows.push(row);
  return rows;
}

export function matchWeeklyRecordToCandidate(
  record: Partial<WeeklyFollowupRecord>,
  candidates: Candidate[]
): Candidate | undefined {
  if (!candidates || candidates.length === 0) return undefined;
  if (record.linkedCandidateId) {
    const direct = candidates.find((c) => c.id === record.linkedCandidateId);
    if (direct) return direct;
  }

  const targetNameKey = normalizePersonNameKey(record.fullName);
  if (targetNameKey) {
    const byName = candidates.find((c) => {
      const n1 = normalizePersonNameKey(c.name);
      const n2 = normalizePersonNameKey(c.fbName);
      return n1 === targetNameKey || (n2 && n2 === targetNameKey);
    });
    if (byName) return byName;
  }

  const fbKey = normalizePersonNameKey(record.fbName);
  if (fbKey) {
    const byFb = candidates.find(
      (c) => normalizePersonNameKey(c.fbName) === fbKey || normalizePersonNameKey(c.name) === fbKey
    );
    if (byFb) return byFb;
  }

  const phoneDigits = String(record.phone || '').replace(/\D/g, '');
  if (phoneDigits.length >= 9) {
    const byPhone = candidates.find(
      (c) => String(c.phone || '').replace(/\D/g, '') === phoneDigits
    );
    if (byPhone) return byPhone;
  }

  return undefined;
}

function normalizeHeaderToken(raw: string): string {
  return String(raw || '')
    .replace(/[*＊\s\u3000\r\n]+/g, '')
    .trim()
    .toLowerCase();
}

export function inspectMatrixHeaderColumns(matrix: string[][]): {
  headerIdx: number;
  hasNameCol: boolean;
  hasCompanyCol: boolean;
  hasFacilityOnlyHeaders: boolean;
} {
  for (let r = 0; r < Math.min(matrix.length, 15); r += 1) {
    const normalizedCells = matrix[r].map(normalizeHeaderToken);
    const hasNameCol = normalizedCells.some(
      (c) =>
        /^(氏名|名前|フルネーム|fullname|name|họtên|氏名（英語）)$/.test(c) ||
        (c.includes('氏名') && !/(代表|担当|会社|企業|営業)/.test(c))
    );
    const hasCompanyCol = normalizedCells.some((c) =>
      /所属機関|企業名|会社名|受入企業|受入機関|所属企業|勤務先会社|company/.test(c)
    );
    const hasSupportCol = normalizedCells.some((c) =>
      /管理番号|企業|会社|所属機関|店舗|曜日|連絡日|在留|fb|facebook|国籍|生年|性別/.test(c)
    );
    const hasFacilityOnlyHeaders =
      !hasNameCol &&
      normalizedCells.some((c) => /事業所名|店舗名|所在地|法人番号|電話番号/.test(c));
    if ((hasNameCol && hasSupportCol) || (hasNameCol && normalizedCells.filter(Boolean).length >= 2)) {
      return { headerIdx: r, hasNameCol: true, hasCompanyCol, hasFacilityOnlyHeaders: false };
    }
    if (hasFacilityOnlyHeaders) {
      return { headerIdx: r, hasNameCol: false, hasCompanyCol, hasFacilityOnlyHeaders: true };
    }
  }
  return {
    headerIdx: -1,
    hasNameCol: false,
    hasCompanyCol: false,
    hasFacilityOnlyHeaders: false,
  };
}

export function buildWeeklyFollowupRecordsFromMatrix(
  matrix: string[][],
  candidates: Candidate[] = [],
  options?: { requireNameHeader?: boolean }
): WeeklyFollowupRecord[] {
  if (!matrix || matrix.length === 0) return [];

  const headerCheck = inspectMatrixHeaderColumns(matrix);
  let headerIdx = headerCheck.headerIdx;

  // Fallback header search if only Name column appears cleanly
  if (headerIdx < 0) {
    for (let r = 0; r < Math.min(matrix.length, 10); r += 1) {
      if (
        matrix[r].some((cell) => {
          const t = normalizeHeaderToken(cell);
          return t === '氏名' || (t.includes('氏名') && !/(代表|担当|会社|企業|営業)/.test(t));
        })
      ) {
        headerIdx = r;
        break;
      }
    }
  }

  if (options?.requireNameHeader && headerIdx < 0) {
    return [];
  }

  const headers = headerIdx >= 0 ? matrix[headerIdx].map(normalizeHeaderToken) : [];
  const startRow = headerIdx >= 0 ? headerIdx + 1 : 0;

  const findCol = (matcher: (h: string) => boolean): number => {
    for (let c = 0; c < headers.length; c += 1) {
      if (matcher(headers[c])) return c;
    }
    return -1;
  };

  const colMap = {
    managementCode: findCol((h) => /管理番号|id|no\.?|番号/.test(h) && !/カード|電話|法人/.test(h)),
    fullName: findCol(
      (h) =>
        /^(氏名|名前|フルネーム|fullname|name|họtên|氏名（英語）)$/.test(h) ||
        (h.includes('氏名') && !/(代表|担当|会社|企業|営業)/.test(h))
    ),
    nationality: findCol((h) => /国籍|quốctịch|nationality|国/.test(h)),
    gender: findCol((h) => /性別|giớitính|gender/.test(h)),
    birthDate: findCol((h) => /生年月日|ngàysinh|dob|birth/.test(h)),
    birthYear: findCol((h) => /^生年|nămsinh|birthyear/.test(h)),
    companyName: findCol((h) =>
      /所属機関|企業名|会社名|受入企業|受入機関|所属企業|勤務先会社|company/.test(h)
    ),
    workplaceName: findCol((h) => /店舗|配属先|就業場所|勤務先|職場|store|workplace/.test(h)),
    industry: findCol((h) => /分野|業種|職種|industry|ngành/.test(h)),
    phone: findCol((h) => /電話|tel|phone|sdt/.test(h)),
    fbName: findCol((h) => /^(fb|facebook|メッセンジャー|messenger|sns)/.test(h) || h.includes('facebook')),
    weekday: findCol((h) => /曜日|連絡曜|フォロー曜|担当曜|weekday/.test(h)),
    lastContactDate: findCol((h) => /前回連絡|最終連絡|連絡日|フォロー日|lastcontact/.test(h)),
    visaExpiry: findCol((h) => /在留期限|ビザ期限|満了日|visaexpiry/.test(h)),
    residenceCardNumber: findCol((h) => /在留カード|カード番号|cardno|residencecard/.test(h)),
    address: findCol((h) => /住所|住居地|address/.test(h)),
    memo: findCol((h) => /メモ|備考|note|memo|状況/.test(h)),
  };

  if (options?.requireNameHeader && colMap.fullName < 0) {
    return [];
  }

  // Positional fallback when matrix has no recognized header row
  const usePositional = colMap.fullName < 0;
  const records: WeeklyFollowupRecord[] = [];
  const nowIso = new Date().toISOString();

  for (let r = startRow; r < matrix.length; r += 1) {
    const row = matrix[r];
    if (!row || row.every((c) => !String(c || '').trim())) continue;

    const get = (idx: number): string => (idx >= 0 && idx < row.length ? String(row[idx] || '').trim() : '');

    let managementCode = '';
    let fullName = '';
    let nationality = '';
    let gender = '';
    let birthDate = '';
    let birthYearRaw = '';
    let companyName = '';
    let workplaceName = '';
    let industry = '';
    let phone = '';
    let fbName = '';
    let weekdayRaw = '';
    let lastContactRaw = '';
    let visaExpiryRaw = '';
    let residenceCardNumber = '';
    let address = '';
    let memo = '';

    if (usePositional) {
      managementCode = get(0);
      fullName = get(1) || get(0);
      companyName = get(2);
      workplaceName = get(3);
      nationality = get(4);
      weekdayRaw = get(5);
      phone = get(6);
      fbName = get(7);
      lastContactRaw = get(8);
      memo = get(9);
    } else {
      managementCode = get(colMap.managementCode);
      fullName = get(colMap.fullName);
      nationality = get(colMap.nationality);
      gender = get(colMap.gender);
      birthDate = get(colMap.birthDate);
      birthYearRaw = get(colMap.birthYear);
      companyName = get(colMap.companyName);
      workplaceName = get(colMap.workplaceName);
      industry = get(colMap.industry);
      phone = get(colMap.phone);
      fbName = get(colMap.fbName);
      weekdayRaw = get(colMap.weekday);
      lastContactRaw = get(colMap.lastContactDate);
      visaExpiryRaw = get(colMap.visaExpiry);
      residenceCardNumber = get(colMap.residenceCardNumber);
      address = get(colMap.address);
      memo = get(colMap.memo);
    }

    if (!fullName || /^氏名|合計|総数|サンプル|example/i.test(fullName)) continue;

    const lastYmd = normalizeFlexibleDateToYmd(lastContactRaw);
    const parsedYear = parseBirthYearFromFlexibleInput(birthYearRaw, birthDate);
    const draft: WeeklyFollowupRecord = normalizeWeeklyFollowupDates({
      id: `wf_${Date.now()}_${r}_${Math.random().toString(36).slice(2, 7)}`,
      managementCode,
      fullName,
      nationality,
      gender,
      birthDate,
      birthYear: parsedYear,
      address,
      residenceCardNumber,
      visaStatus: '特定技能1号',
      visaExpiry: visaExpiryRaw,
      companyName,
      workplaceName,
      industry,
      phone,
      fbName,
      weekdaySchedule: normalizeWeeklyWeekday(weekdayRaw),
      contactState: lastYmd ? 'waiting_reply' : 'not_contacted',
      lastContactDate: lastYmd,
      lastSentAt: lastYmd || '',
      topicIndex: 0,
      reactionStatus: 'good',
      memo,
      updatedAt: nowIso,
    });

    const linked = matchWeeklyRecordToCandidate(draft, candidates);
    if (linked) {
      draft.linkedCandidateId = linked.id;
      if (!draft.nationality && linked.nationality) {
        draft.nationality = normalizeResignationNationality(linked.nationality);
      }
      if (!draft.gender && linked.gender) draft.gender = linked.gender;
      if (!draft.phone && linked.phone) draft.phone = linked.phone;
      if (!draft.fbName && linked.fbName) draft.fbName = linked.fbName;
      if (!draft.industry && linked.desiredIndustry) draft.industry = linked.desiredIndustry;
      if (!draft.birthDate && linked.birthDate) {
        draft.birthDate = normalizeFlexibleDateToYmd(linked.birthDate);
      }
      if (!draft.birthYear) {
        draft.birthYear = parseBirthYearFromFlexibleInput(undefined, linked.birthDate || draft.birthDate);
      }
      if (!draft.visaExpiry && linked.visaExpiry) {
        draft.visaExpiry = normalizeFlexibleDateToYmd(linked.visaExpiry);
      }
      if (!draft.residenceCardNumber && linked.residenceCardNumber) {
        draft.residenceCardNumber = sanitizeResidenceCardNumber(linked.residenceCardNumber);
      }
      if (!draft.address && linked.address) draft.address = linked.address;
    }

    records.push(normalizeWeeklyFollowupDates(draft));
  }

  return records;
}

export interface WeeklyFollowupSheetInspection {
  sheetIndex: number;
  sheetName: string;
  rowCount: number;
  hasNameCol: boolean;
  hasCompanyCol: boolean;
  isCompanyOnlySheet: boolean;
  score: number;
  records: WeeklyFollowupRecord[];
}

export async function inspectWeeklyFollowupSpreadsheetFile(
  file: File,
  candidates: Candidate[] = []
): Promise<{
  isCsv: boolean;
  sheets: WeeklyFollowupSheetInspection[];
  recommendedSheetIndex: number;
}> {
  if (/\.csv$/i.test(file.name)) {
    const text = await file.text();
    const matrix = parseWeeklyFollowupCsvOrTsv(text);
    const headerCheck = inspectMatrixHeaderColumns(matrix);
    const records = buildWeeklyFollowupRecordsFromMatrix(matrix, candidates);
    return {
      isCsv: true,
      sheets: [
        {
          sheetIndex: 0,
          sheetName: 'CSV',
          rowCount: records.length,
          hasNameCol: headerCheck.hasNameCol,
          hasCompanyCol: headerCheck.hasCompanyCol,
          isCompanyOnlySheet: false,
          score: records.length,
          records,
        },
      ],
      recommendedSheetIndex: 0,
    };
  }

  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  const multiSheet = wb.SheetNames.length > 1;

  const sheets: WeeklyFollowupSheetInspection[] = wb.SheetNames.map((sheetName, sheetIndex) => {
    const sheet = wb.Sheets[sheetName];
    if (!sheet) {
      return {
        sheetIndex,
        sheetName,
        rowCount: 0,
        hasNameCol: false,
        hasCompanyCol: false,
        isCompanyOnlySheet: false,
        score: -100,
        records: [],
      };
    }

    const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: false,
    });
    const matrix = rawMatrix.map((row) =>
      Array.isArray(row) ? row.map((cell) => String(cell ?? '').trim()) : []
    );

    const headerCheck = inspectMatrixHeaderColumns(matrix);
    const nameSuggestsCompanyList =
      /事業所|企業一覧|企業リスト|会社一覧|会社マスタ|マスタ|店舗一覧|拠点/i.test(sheetName);
    const isCompanyOnlySheet =
      !headerCheck.hasNameCol && (headerCheck.hasFacilityOnlyHeaders || nameSuggestsCompanyList);

    const records = isCompanyOnlySheet
      ? []
      : buildWeeklyFollowupRecordsFromMatrix(matrix, candidates, {
          requireNameHeader: multiSheet && !headerCheck.hasNameCol ? true : false,
        });

    let score = 0;
    if (headerCheck.hasNameCol) score += 200;
    if (headerCheck.hasCompanyCol) score += 80;
    if (isCompanyOnlySheet) score -= 1000;
    score += Math.min(records.length, 500);

    return {
      sheetIndex,
      sheetName,
      rowCount: records.length,
      hasNameCol: headerCheck.hasNameCol,
      hasCompanyCol: headerCheck.hasCompanyCol,
      isCompanyOnlySheet,
      score,
      records,
    };
  });

  let recommendedSheetIndex = 0;
  let bestScore = -Infinity;
  sheets.forEach((s, idx) => {
    if (s.score > bestScore && s.records.length > 0) {
      bestScore = s.score;
      recommendedSheetIndex = idx;
    } else if (bestScore === -Infinity && s.score > bestScore) {
      bestScore = s.score;
      recommendedSheetIndex = idx;
    }
  });

  return {
    isCsv: false,
    sheets,
    recommendedSheetIndex,
  };
}

export async function parseWeeklyFollowupSpreadsheetFile(
  file: File,
  candidates: Candidate[] = []
): Promise<WeeklyFollowupRecord[]> {
  const inspected = await inspectWeeklyFollowupSpreadsheetFile(file, candidates);
  return inspected.sheets[inspected.recommendedSheetIndex]?.records || [];
}

export function mergeImportedWeeklyFollowupsPreservingExisting(
  existing: WeeklyFollowupRecord[],
  incoming: WeeklyFollowupRecord[],
  candidates: Candidate[] = []
): {
  merged: WeeklyFollowupRecord[];
  addedCount: number;
  updatedCount: number;
} {
  const nextList = existing.map((item) => normalizeWeeklyFollowupDates(item));
  let addedCount = 0;
  let updatedCount = 0;

  for (const incRaw of incoming) {
    const inc = normalizeWeeklyFollowupDates(incRaw);
    const incCode = String(inc.managementCode || '').trim().toLowerCase();
    const incNameKey = normalizePersonNameKey(inc.fullName);
    const incCompKey = normalizeCompanyMatchKey(inc.companyName);

    const existingIdx = nextList.findIndex((cur) => {
      const curCode = String(cur.managementCode || '').trim().toLowerCase();
      if (incCode && curCode && incCode === curCode) return true;
      const curNameKey = normalizePersonNameKey(cur.fullName);
      if (!curNameKey || !incNameKey || curNameKey !== incNameKey) return false;
      const curCompKey = normalizeCompanyMatchKey(cur.companyName);
      if (!curCompKey || !incCompKey) return true;
      return curCompKey === incCompKey || curCompKey.includes(incCompKey) || incCompKey.includes(curCompKey);
    });

    if (existingIdx >= 0) {
      const cur = nextList[existingIdx];
      const linked = matchWeeklyRecordToCandidate(
        {
          ...cur,
          fullName: cur.fullName || inc.fullName,
          fbName: cur.fbName || inc.fbName,
          phone: cur.phone || inc.phone,
        },
        candidates
      );
      nextList[existingIdx] = normalizeWeeklyFollowupDates({
        ...cur,
        managementCode: cur.managementCode || inc.managementCode,
        fullName: cur.fullName || inc.fullName,
        nationality: cur.nationality || inc.nationality || linked?.nationality,
        gender: cur.gender || inc.gender || linked?.gender,
        birthDate: cur.birthDate || inc.birthDate || linked?.birthDate,
        birthYear:
          cur.birthYear ||
          inc.birthYear ||
          parseBirthYearFromFlexibleInput(undefined, linked?.birthDate),
        address: cur.address || inc.address || linked?.address,
        residenceCardNumber:
          cur.residenceCardNumber || inc.residenceCardNumber || linked?.residenceCardNumber,
        visaExpiry: cur.visaExpiry || inc.visaExpiry || linked?.visaExpiry,
        companyName: inc.companyName || cur.companyName,
        workplaceName: inc.workplaceName || cur.workplaceName,
        industry: inc.industry || cur.industry || linked?.desiredIndustry,
        phone: inc.phone || cur.phone || linked?.phone,
        fbName: inc.fbName || cur.fbName || linked?.fbName,
        weekdaySchedule:
          cur.weekdaySchedule !== '未設定' ? cur.weekdaySchedule : inc.weekdaySchedule,
        contactState: cur.contactState || inc.contactState,
        lastContactDate: cur.lastContactDate || inc.lastContactDate,
        nextScheduledDate: cur.nextScheduledDate || inc.nextScheduledDate,
        lastSentAt: cur.lastSentAt || inc.lastSentAt,
        lastReplyAt: cur.lastReplyAt || inc.lastReplyAt,
        historyLogs: cur.historyLogs || inc.historyLogs,
        topicIndex: cur.topicIndex,
        reactionStatus: cur.reactionStatus,
        memo: cur.memo || inc.memo,
        linkedCandidateId: cur.linkedCandidateId || inc.linkedCandidateId || linked?.id,
        updatedAt: new Date().toISOString(),
      });
      updatedCount += 1;
    } else {
      const linked = matchWeeklyRecordToCandidate(inc, candidates);
      nextList.unshift(
        normalizeWeeklyFollowupDates({
          ...inc,
          linkedCandidateId: inc.linkedCandidateId || linked?.id,
        })
      );
      addedCount += 1;
    }
  }

  return { merged: nextList, addedCount, updatedCount };
}

export function getWeeklyDefaultLang(record: WeeklyFollowupRecord): NyukanBilingualLang | 'jp' {
  if (!record.nationality) return 'vi';
  return getBilingualLangForNationality(record.nationality);
}

export function extractVietnameseCallName(fullName?: string): string {
  const clean = String(fullName || '')
    .replace(/\([^)]*\)/g, ' ')
    .replace(/[（][^）]*[）]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!clean) return 'bạn';
  // If Latin-script multi-word name (e.g. NGUYEN VAN AN / Bùi Thanh Thảo), extract last token
  const tokens = clean.split(' ').filter((t) => /^[A-Za-zÀ-ỹĐđ'-]+$/.test(t));
  if (tokens.length >= 2) {
    const rawLast = tokens[tokens.length - 1];
    // Convert ALL CAPS (e.g. THAO -> Thao, AN -> An) to Title Case for warm natural Vietnamese
    if (rawLast === rawLast.toUpperCase()) {
      return rawLast.charAt(0).toUpperCase() + rawLast.slice(1).toLowerCase();
    }
    return rawLast;
  }
  return clean;
}

export interface VietnamesePronounResolution {
  targetPronoun: 'anh' | 'chị' | 'anh/chị' | 'bạn' | 'em';
  senderPronoun: 'em' | 'mình';
  callName: string;
  addressedTarget: string;
  candidateBirthYear?: number;
  senderBirthYear: number;
  ruleSummary: string;
}

export function resolveVietnamesePronouns(
  record: Pick<WeeklyFollowupRecord, 'fullName' | 'birthYear' | 'birthDate' | 'gender'>,
  senderBirthYear = DEFAULT_WEEKLY_SENDER_BIRTH_YEAR
): VietnamesePronounResolution {
  const cleanSenderYear =
    Number.isFinite(senderBirthYear) && senderBirthYear >= 1950 && senderBirthYear <= 2015
      ? Math.round(senderBirthYear)
      : DEFAULT_WEEKLY_SENDER_BIRTH_YEAR;
  const candidateBirthYear = parseBirthYearFromFlexibleInput(
    record.birthYear,
    record.birthDate
  );
  const gender = normalizeWeeklyGender(record.gender);
  const callName = extractVietnameseCallName(record.fullName);

  if (candidateBirthYear !== undefined) {
    if (candidateBirthYear < cleanSenderYear) {
      const targetPronoun =
        gender === '男' ? 'anh' : gender === '女' ? 'chị' : 'anh/chị';
      return {
        targetPronoun,
        senderPronoun: 'em',
        callName,
        addressedTarget: `${targetPronoun} ${callName}`,
        candidateBirthYear,
        senderBirthYear: cleanSenderYear,
        ruleSummary: `${candidateBirthYear} < ${cleanSenderYear} → ${targetPronoun} ${callName} / em`,
      };
    }
    if (candidateBirthYear === cleanSenderYear) {
      return {
        targetPronoun: 'bạn',
        senderPronoun: 'mình',
        callName,
        addressedTarget: `bạn ${callName}`,
        candidateBirthYear,
        senderBirthYear: cleanSenderYear,
        ruleSummary: `${candidateBirthYear} = ${cleanSenderYear} → bạn ${callName} / mình`,
      };
    }
    return {
      targetPronoun: 'em',
      senderPronoun: 'mình',
      callName,
      addressedTarget: `em ${callName}`,
      candidateBirthYear,
      senderBirthYear: cleanSenderYear,
      ruleSummary: `${candidateBirthYear} > ${cleanSenderYear} → em ${callName} / mình`,
    };
  }

  return {
    targetPronoun: 'bạn',
    senderPronoun: 'mình',
    callName,
    addressedTarget: `bạn ${callName}`,
    candidateBirthYear: undefined,
    senderBirthYear: cleanSenderYear,
    ruleSummary: `Chưa có năm sinh → mặc định bạn ${callName} / mình`,
  };
}

export interface WeeklyVisaRenewalResolution {
  stage: WeeklyVisaRenewalStage;
  isAutoTriggered: boolean;
  daysLeft: number | null;
  visaExpiryYmd: string;
}

export function resolveWeeklyVisaRenewalStage(
  record: Pick<
    WeeklyFollowupRecord,
    'visaExpiry' | 'visaStatus' | 'memo' | 'visaRenewalStage' | 'visaAppliedDate' | 'visaRenewedAt'
  >,
  linkedCandidate?: Pick<Candidate, 'visaExpiry' | 'visaStatus'>,
  todayYmd = getJstTodayYmd()
): WeeklyVisaRenewalResolution {
  const visaExpiryYmd =
    normalizeFlexibleDateToYmd(record.visaExpiry || linkedCandidate?.visaExpiry) || '';
  const daysLeft = visaExpiryYmd ? diffDaysYmd(todayYmd, visaExpiryYmd) : null;

  const explicit = record.visaRenewalStage;
  if (
    explicit === 'intent_confirming' ||
    explicit === 'preparing_docs' ||
    explicit === 'nyukan_applying' ||
    explicit === 'renewed_completed'
  ) {
    return {
      stage: explicit,
      isAutoTriggered: false,
      daysLeft,
      visaExpiryYmd,
    };
  }

  const combinedStatusText = `${record.visaStatus || ''} ${record.memo || ''} ${
    linkedCandidate?.visaStatus || ''
  }`;
  const isApplyingByText =
    Boolean(record.visaAppliedDate) ||
    /申請中|特例期間|đang\s*(?:gia\s*hạn|xin\s*visa|chờ\s*thẻ|nộp\s*hồ\s*sơ)/i.test(
      combinedStatusText
    );
  if (isApplyingByText) {
    return {
      stage: 'nyukan_applying',
      isAutoTriggered: true,
      daysLeft,
      visaExpiryYmd,
    };
  }

  if (daysLeft !== null && daysLeft <= 120) {
    return {
      stage: 'intent_confirming',
      isAutoTriggered: true,
      daysLeft,
      visaExpiryYmd,
    };
  }

  return {
    stage: 'normal',
    isAutoTriggered: false,
    daysLeft,
    visaExpiryYmd,
  };
}

export function applyVisaStageTransition(
  record: WeeklyFollowupRecord,
  nextStage: WeeklyVisaRenewalStage,
  options?: {
    appliedDate?: string;
    newExpiry?: string;
    newResidenceCardNumber?: string;
    renewedAt?: string;
    note?: string;
  }
): WeeklyFollowupRecord {
  const nowStamp = getJstNowDateTime();
  const todayYmd = getJstTodayYmd();
  const prevExpiry = normalizeFlexibleDateToYmd(record.visaExpiry) || record.visaExpiry || '';
  const cleanNewExpiry = options?.newExpiry
    ? normalizeFlexibleDateToYmd(options.newExpiry) || options.newExpiry
    : '';
  const cleanApplied = options?.appliedDate
    ? normalizeFlexibleDateToYmd(options.appliedDate) || options.appliedDate
    : record.visaAppliedDate || (nextStage === 'nyukan_applying' ? todayYmd : '');
  const cleanRenewedAt = options?.renewedAt
    ? normalizeFlexibleDateToYmd(options.renewedAt) || options.renewedAt
    : nextStage === 'renewed_completed'
    ? todayYmd
    : record.visaRenewedAt || '';
  const cleanCardNo = options?.newResidenceCardNumber
    ? sanitizeResidenceCardNumber(options.newResidenceCardNumber) || options.newResidenceCardNumber
    : record.residenceCardNumber;

  let nextVisaStatus = record.visaStatus || '';
  if (nextStage === 'renewed_completed' && nextVisaStatus) {
    nextVisaStatus = nextVisaStatus.replace(/[（(]?\s*申請中\s*[）)]?/g, '').trim();
  } else if (nextStage === 'nyukan_applying' && !/申請中/.test(nextVisaStatus)) {
    nextVisaStatus = nextVisaStatus ? `${nextVisaStatus}（申請中）` : '特定技能1号（申請中）';
  }

  const entry: WeeklyVisaRenewalLogEntry = {
    id: `vr_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    updatedAt: nowStamp,
    stage: nextStage,
    previousExpiry: prevExpiry || undefined,
    newExpiry: cleanNewExpiry || undefined,
    appliedDate: cleanApplied || undefined,
    note: options?.note || WEEKLY_VISA_STAGE_META[nextStage].labelJa,
  };

  return normalizeWeeklyFollowupDates({
    ...record,
    visaRenewalStage: nextStage,
    visaExpiry: cleanNewExpiry || record.visaExpiry,
    residenceCardNumber: cleanCardNo,
    visaAppliedDate: cleanApplied,
    visaRenewedAt: cleanRenewedAt,
    visaStatus: nextVisaStatus,
    visaRenewalHistory: [entry, ...(record.visaRenewalHistory || [])].slice(0, 20),
    updatedAt: new Date().toISOString(),
  });
}

export function applyScannedResidenceCardToWeeklyRecord(
  record: WeeklyFollowupRecord,
  card: {
    residenceCardNumber?: string;
    visaExpiry?: string;
    birthDate?: string;
    nationality?: string;
    address?: string;
    gender?: string;
  },
  hasFrontCardImage: boolean,
  todayYmd = getJstTodayYmd()
): { updated: WeeklyFollowupRecord; autoCompletedRenewal: boolean } {
  const prevExpiry = normalizeFlexibleDateToYmd(record.visaExpiry) || '';
  const scannedExpiry = normalizeFlexibleDateToYmd(card.visaExpiry) || '';
  const nextBirthDate = normalizeFlexibleDateToYmd(card.birthDate) || record.birthDate;
  const prevStageInfo = resolveWeeklyVisaRenewalStage(record, undefined, todayYmd);
  const scannedDaysLeft = scannedExpiry ? diffDaysYmd(todayYmd, scannedExpiry) : null;

  const isExpiryExtended =
    Boolean(scannedExpiry && prevExpiry && scannedExpiry > prevExpiry) ||
    Boolean(
      scannedDaysLeft !== null &&
        scannedDaysLeft > 120 &&
        prevStageInfo.stage !== 'normal' &&
        prevStageInfo.stage !== 'renewed_completed'
    );

  const shouldAutoCompleteRenewal =
    isExpiryExtended &&
    (prevStageInfo.stage === 'intent_confirming' ||
      prevStageInfo.stage === 'preparing_docs' ||
      prevStageInfo.stage === 'nyukan_applying' ||
      (prevStageInfo.daysLeft !== null && prevStageInfo.daysLeft <= 120));

  const baseUpdated: WeeklyFollowupRecord = {
    ...record,
    residenceCardNumber:
      sanitizeResidenceCardNumber(card.residenceCardNumber) || record.residenceCardNumber,
    visaExpiry: scannedExpiry || record.visaExpiry,
    birthDate: nextBirthDate,
    birthYear:
      parseBirthYearFromFlexibleInput(record.birthYear, nextBirthDate) || record.birthYear,
    nationality: card.nationality
      ? normalizeResignationNationality(card.nationality)
      : record.nationality,
    address: card.address || record.address,
    gender: card.gender || record.gender,
    hasFrontCardImage: hasFrontCardImage || record.hasFrontCardImage,
    updatedAt: new Date().toISOString(),
  };

  if (shouldAutoCompleteRenewal) {
    const completed = applyVisaStageTransition(baseUpdated, 'renewed_completed', {
      newExpiry: scannedExpiry,
      newResidenceCardNumber: card.residenceCardNumber,
      renewedAt: todayYmd,
      note: `在留カード読込により自動更新完了 (${prevExpiry || '未設定'} → ${scannedExpiry})`,
    });
    return { updated: completed, autoCompletedRenewal: true };
  }

  return {
    updated: normalizeWeeklyFollowupDates(baseUpdated),
    autoCompletedRenewal: false,
  };
}

export interface WeeklyVisaRenewalAlert {
  isAlert: boolean;
  isApplying: boolean;
  stage: WeeklyVisaRenewalStage;
  daysLeft: number | null;
  visaExpiryYmd: string;
  tone: 'none' | 'sky' | 'amber' | 'rose' | 'violet' | 'emerald';
  badgeJa: string;
  badgeVi: string;
}

export function assessWeeklyVisaRenewalAlert(
  record: Pick<
    WeeklyFollowupRecord,
    'visaExpiry' | 'visaStatus' | 'memo' | 'visaRenewalStage' | 'visaAppliedDate' | 'visaRenewedAt'
  >,
  linkedCandidate?: Pick<Candidate, 'visaExpiry' | 'visaStatus'>,
  todayYmd = getJstTodayYmd()
): WeeklyVisaRenewalAlert {
  const resolved = resolveWeeklyVisaRenewalStage(record, linkedCandidate, todayYmd);
  const { stage, daysLeft, visaExpiryYmd } = resolved;

  if (stage === 'renewed_completed') {
    return {
      isAlert: true,
      isApplying: false,
      stage,
      daysLeft,
      visaExpiryYmd,
      tone: 'emerald',
      badgeJa: `🎉 更新完了・新カード受領済${visaExpiryYmd ? `（新期限: ${visaExpiryYmd}）` : ''}`,
      badgeVi: `🎉 Đã xong Visa mới${visaExpiryYmd ? ` (Hạn mới: ${visaExpiryYmd})` : ''}`,
    };
  }

  if (stage === 'nyukan_applying') {
    return {
      isAlert: true,
      isApplying: true,
      stage,
      daysLeft,
      visaExpiryYmd,
      tone: 'sky',
      badgeJa: `🛂 入管申請中${record.visaAppliedDate ? `（申請日: ${record.visaAppliedDate}）` : '（結果待ち）'}`,
      badgeVi: `🛂 Đã nộp Nyukan${record.visaAppliedDate ? ` (${record.visaAppliedDate})` : ' (Chờ kết quả)'}`,
    };
  }

  if (stage === 'preparing_docs') {
    return {
      isAlert: true,
      isApplying: false,
      stage,
      daysLeft,
      visaExpiryYmd,
      tone: 'violet',
      badgeJa: `📝 書類準備中${daysLeft !== null ? `（期限まで残り${daysLeft}日）` : ''}`,
      badgeVi: `📝 Đang chuẩn bị hồ sơ${daysLeft !== null ? ` (Còn ${daysLeft} ngày)` : ''}`,
    };
  }

  if (stage === 'intent_confirming') {
    if (daysLeft !== null && daysLeft < 0) {
      const absD = Math.abs(daysLeft);
      return {
        isAlert: true,
        isApplying: false,
        stage,
        daysLeft,
        visaExpiryYmd,
        tone: 'rose',
        badgeJa: `🟠 更新意向確認中（期限超過 ${absD}日 · 至急確認）`,
        badgeVi: `🟠 Quá hạn ${absD} ngày · Cần hỏi gấp ý định gia hạn`,
      };
    }
    return {
      isAlert: true,
      isApplying: false,
      stage,
      daysLeft,
      visaExpiryYmd,
      tone: daysLeft !== null && daysLeft <= 30 ? 'rose' : 'amber',
      badgeJa: `🟠 更新意向確認中${daysLeft !== null ? `（残り${daysLeft}日 · 継続希望確認）` : ''}`,
      badgeVi: `🟠 Hỏi ý định gia hạn${daysLeft !== null ? ` (Còn ${daysLeft} ngày)` : ''}`,
    };
  }

  return {
    isAlert: false,
    isApplying: false,
    stage: 'normal',
    daysLeft,
    visaExpiryYmd,
    tone: 'none',
    badgeJa: '',
    badgeVi: '',
  };
}

function buildVisaRenewalReminderSuffix(
  record: WeeklyFollowupRecord,
  langCode: NyukanBilingualLang | 'jp',
  senderBirthYear: number,
  visaAlert: WeeklyVisaRenewalAlert
): string {
  if (!visaAlert.isAlert || visaAlert.stage === 'normal') return '';
  const expiryLabel = visaAlert.visaExpiryYmd || '';
  const daysLeft = visaAlert.daysLeft;
  const appliedDate = record.visaAppliedDate || '';

  if (langCode === 'vi') {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    const target = p.addressedTarget;
    const self = p.senderPronoun;
    const politeTail = self === 'em' ? 'ạ' : 'nhé';

    if (visaAlert.stage === 'renewed_completed') {
      return `\n\n🎉 Chúc mừng ${target} đã hoàn tất gia hạn Visa mới${
        expiryLabel ? ` (hạn mới đến ngày ${expiryLabel})` : ''
      }! Chúc ${target} tiếp tục làm việc thật suôn sẻ, giữ gìn sức khỏe và nếu có cần hỗ trợ gì cứ nhắn cho ${self} bất cứ lúc nào nhé!`;
    }

    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 Cập nhật tiến độ Visa (申請中): Hồ sơ gia hạn visa của ${target}${
        appliedDate ? ` (nộp ngày ${appliedDate})` : ''
      } hiện đang trong thời gian chờ kết quả tại Nyukan. Khi nào nhận được giấy báo kết quả (ハガキ) hoặc thẻ ngoại kiều mới thì ${target} nhớ chụp 2 mặt gửi lại để bên ${self} cập nhật hồ sơ nhé!`;
    }

    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 Chuẩn bị hồ sơ gia hạn Visa: Về thủ tục gia hạn visa mới${
        expiryLabel ? ` (hạn thẻ hiện tại ${expiryLabel})` : ''
      }, ${target} nhớ kiểm tra lại các giấy tờ còn thiếu (ảnh thẻ, phiếu thuế/nenkin, bản chụp 2 mặt thẻ ngoại kiều & hộ chiếu...) và gửi sớm cho bên ${self} để kịp nộp lên Nyukan nhé!`;
    }

    // intent_confirming (90~120 ngày hoặc bấm thủ công)
    if (daysLeft !== null && daysLeft < 0) {
      return `\n\n📌 Hỏi xác nhận gia hạn Visa: Theo hồ sơ thì thẻ ngoại kiều của ${target} ghi hạn ${expiryLabel} (đã qua ${Math.abs(
        daysLeft
      )} ngày). Không biết ${target} đã làm thủ tục gia hạn hay có nguyện vọng tiếp tục làm việc tại công ty để bên ${self} hỗ trợ gia hạn không ${politeTail}? Báo lại sớm giúp ${self} nhé!`;
    }
    return `\n\n📌 Hỏi xác nhận gia hạn Visa: Thẻ ngoại kiều của ${target} sắp hết hạn vào ngày ${
      expiryLabel || '(cần kiểm tra)'
    }${
      daysLeft !== null ? ` (còn ${daysLeft} ngày)` : ''
    } rồi. Không biết nguyện vọng của ${target} tới đây có muốn tiếp tục làm việc tại công ty để bên ${self} làm thủ tục gia hạn visa mới không ${politeTail}? Báo lại sớm để bên ${self} chuẩn bị hồ sơ nhé!`;
  }

  if (langCode === 'en') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\n🎉 Congratulations on completing your visa renewal! We have confirmed your new Residence Card${
        expiryLabel ? ` (valid until ${expiryLabel})` : ''
      }. Wishing you continued success at work!`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 Visa status check (申請中): Since your visa renewal application${
        appliedDate ? ` (submitted ${appliedDate})` : ''
      } is under review, please let us know as soon as you receive the Immigration postcard (ハガキ) or your new Residence Card!`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 Visa renewal documents: Please check if any documents are still missing for your visa renewal${
        expiryLabel ? ` (current expiry: ${expiryLabel})` : ''
      } and send them to us soon so we can file on time.`;
    }
    return `\n\n📌 Visa renewal intention check: Your Residence Card expires on ${
      expiryLabel || 'soon'
    }${
      daysLeft !== null && daysLeft >= 0 ? ` (in ${daysLeft} days)` : ''
    }. Do you wish to continue working at your current company so we can prepare your visa renewal procedure? Please let us know soon!`;
  }

  if (langCode === 'id') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\n🎉 Selamat atas selesainya perpanjangan visa baru Anda${
        expiryLabel ? ` (berlaku hingga ${expiryLabel})` : ''
      }! Semoga pekerjaan Anda semakin lancar ya!`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 Cek progres visa (申請中): Karena permohonan perpanjangan visa Anda sedang diproses, kabari dan kirimkan foto jika kartu pemberitahuan (ハガキ) atau kartu baru sudah tiba ya.`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 Persiapan dokumen visa: Mohon lengkapi dan kirimkan dokumen yang masih kurang untuk proses perpanjangan visa Anda${
        expiryLabel ? ` (masa berlaku saat ini: ${expiryLabel})` : ''
      } ya.`;
    }
    return `\n\n📌 Konfirmasi perpanjangan visa: Residence Card Anda akan berakhir pada ${
      expiryLabel || 'waktu dekat'
    }${
      daysLeft !== null && daysLeft >= 0 ? ` (${daysLeft} hari lagi)` : ''
    }. Apakah Anda berencana lanjut bekerja di perusahaan saat ini agar kami siapkan prosedur perpanjangan visa? Mohon kabari segera ya!`;
  }

  if (langCode === 'ne') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\n🎉 तपाईंको नयाँ भिसा नवीकरण सफल भएकोमा हार्दिक बधाई छ${
        expiryLabel ? ` (नयाँ म्याद: ${expiryLabel})` : ''
      }!`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 जानकारी (申請中): तपाईंको भिसा नवीकरण प्रक्रिया भइरहेकोले नतिजाको पत्र (ハガキ) वा नयाँ कार्ड आएपछि फोटो पठाइदिनुहोला।`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 कागजात तयारी: भिसा नवीकरणका लागि बाँकी रहेका कागजातहरू समयमै पठाइदिनुहोला।`;
    }
    return `\n\n📌 भिसा नवीकरण इच्छा पुष्टिकरण: तपाईंको कार्डको म्याद ${
      expiryLabel || 'छिट्टै'
    } सकिँदैछ। हालको कम्पनीमै काम निरन्तर राखी भिसा नवीकरण गर्ने इच्छा छ कि छैन, कृपया छिट्टै खबर गर्नुहोला।`;
  }

  if (langCode === 'my') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\n🎉 ဗီဇာသက်တမ်းတိုး အောင်မြင်စွာ ပြီးစီးသွားသည့်အတွက် ဂုဏ်ယူပါသည်${
        expiryLabel ? ` (သက်တမ်းအသစ်: ${expiryLabel})` : ''
      }။`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 သတိပေးချက် (申請中): ဗီဇာသက်တမ်းတိုး လျှောက်ထားဆဲဖြစ်သောကြောင့် ရလဒ်စာ (ハガキ) သို့မဟုတ် ကတ်အသစ်ရရှိပါက ဓာတ်ပုံပို့ပေးပါနော်။`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 စာရွက်စာတမ်း ပြင်ဆင်ခြင်း: ဗီဇာသက်တမ်းတိုးရန် လိုအပ်သော စာရွက်စာတမ်းများကို အမြန်ပို့ပေးပါနော်။`;
    }
    return `\n\n📌 ဗီဇာသက်တမ်းတိုး ဆန္ဒမေးမြန်းခြင်း: နေထိုင်ခွင့်ကတ်သက်တမ်း (${
      expiryLabel || 'မကြာမီ'
    }) ကုန်ဆုံးတော့မည်ဖြစ်ပါသဖြင့် လက်ရှိကုမ္ပဏီတွင် ဆက်လက်လုပ်ကိုင်ပြီး ဗီဇာသက်တမ်းတိုးလိုပါသလား။ အမြန်အကြောင်းပြန်ပေးပါနော်။`;
  }

  if (langCode === 'zh') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\n🎉 恭喜您的新签证更新顺利完成${
        expiryLabel ? `（新有效期至 ${expiryLabel}）` : ''
      }！祝您今后工作生活一切顺利！`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 签证进度确认（申請中）：您的更新申请正在入管局审核中，收到结果通知明信片（ハガキ）或新在留卡后请第一时间拍照发给我们。`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 签证更新资料准备：请尽快确认并补齐签证更新所需的材料并发送给我们，以便按时向入管局提交。`;
    }
    return `\n\n📌 签证更新意向确认：您的在留卡将于 ${
      expiryLabel || '近期'
    } 到期${
      daysLeft !== null && daysLeft >= 0 ? `（剩余${daysLeft}天）` : ''
    }。请问您接下来是否希望继续在现公司工作并办理签证更新？请尽早回复以便我们为您准备资料！`;
  }

  // Japanese ('jp')
  if (visaAlert.stage === 'renewed_completed') {
    return `\n\n🎉 ビザ更新の完了おめでとうございます！新しい在留カード${
      expiryLabel ? `（有効期限: ${expiryLabel}）` : ''
    }の確認が完了いたしました。引き続きよろしくお願いいたします！`;
  }
  if (visaAlert.stage === 'nyukan_applying') {
    return `\n\n📌 ビザ申請結果のご確認（申請中）：現在入管にて審査中ですので${
      appliedDate ? `（申請日: ${appliedDate}）` : ''
    }、結果通知のはがき（ハガキ）や新しい在留カードが届きましたら両面のお写真をお送りください。`;
  }
  if (visaAlert.stage === 'preparing_docs') {
    return `\n\n📌 ビザ更新書類の準備：現在更新書類を準備中ですので、未提出の必要書類がありましたらお早めにお送りください。`;
  }
  return `\n\n📌 ビザ更新のご意向確認：在留カードの期限（${expiryLabel || '要確認'}${
    daysLeft !== null && daysLeft >= 0 ? `・残り${daysLeft}日` : ''
  }）が近づいております。今後も現在の勤務先で継続しビザ更新を進めるご希望でよろしいでしょうか？準備のためお早めにお返事ください。`;
}

export function buildWeeklyCheckinMessage(
  record: WeeklyFollowupRecord,
  topicIndex: 0 | 1 | 2 | 3,
  langCode: NyukanBilingualLang | 'jp',
  senderBirthYear = DEFAULT_WEEKLY_SENDER_BIRTH_YEAR,
  linkedCandidate?: Pick<Candidate, 'visaExpiry' | 'visaStatus'>,
  todayYmd = getJstTodayYmd()
): string {
  const name = record.fullName || record.fbName || 'bạn';
  const workplace = record.workplaceName || record.companyName || '';
  const placeSuffixVi = workplace ? ` tại ${workplace}` : '';
  const placeSuffixJp = workplace ? `（${workplace}）` : '';

  let baseMsg = '';

  if (langCode === 'vi') {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    const target = p.addressedTarget;
    const self = p.senderPronoun;
    const greeting =
      self === 'em' ? `Em chào ${target} nhé!` : `Chào ${target} nhé!`;
    const politeTail = self === 'em' ? 'ạ' : 'nhé';

    switch (topicIndex) {
      case 0:
        baseMsg = `${greeting} Tuần này công việc và sức khỏe của ${target}${placeSuffixVi} thế nào rồi ${politeTail}? Thời tiết dạo này thay đổi, ${target} nhớ ăn uống giữ gìn sức khỏe nhé. Nếu có mệt mỏi hay cần hỗ trợ gì cứ nhắn cho ${self} bất cứ lúc nào nha!`;
        break;
      case 1:
        baseMsg = `${self === 'em' ? `Em chào ${target}` : `Chào ${target}`}, tuần này công việc${placeSuffixVi} có suôn sẻ không ${politeTail}? Mối quan hệ với quản lý và đồng nghiệp ở nơi làm có điều gì cần trao đổi hoặc hỗ trợ thêm không ${politeTail}? Nếu có khó khăn gì ${target} cứ chia sẻ thẳng thắn để ${self} hỗ trợ kịp thời nhé!`;
        break;
      case 2:
        baseMsg = `${greeting} Tuần này lịch làm việc (shift) và tình hình chấm công/lương thưởng${placeSuffixVi} của ${target} đều ổn chứ ${politeTail}? Có bị thiếu giờ làm hay có thắc mắc gì về phiếu lương/chế độ không? Nhắn lại để ${self} kiểm tra giúp ${target} nhé!`;
        break;
      case 3:
      default:
        baseMsg = `${self === 'em' ? `Em chào ${target}` : `Chào ${target}`}, dạo này sinh hoạt hằng ngày ở Nhật và chỗ ở của ${target} mọi thứ ổn định chứ ${politeTail}? Sắp tới bên ${self} có lịch hỏi thăm/mendan định kỳ (面談), nếu ${target} có dự định hoặc vấn đề gì muốn bàn bạc (thủ tục giấy tờ, gia hạn, chuyển việc...) thì báo để ${self} sắp xếp nhé!`;
        break;
    }
  } else if (langCode === 'my') {
    switch (topicIndex) {
      case 0:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဒီအပတ်${workplace ? ` (${workplace})` : ''}မှာ အလုပ်နဲ့ ကျန်းမာရေး အခြေအနေ ဘယ်လိုရှိပါသလဲ။ ရာသီဥတု အပြောင်းအလဲရှိလို့ ကျန်းမာရေး ဂရုစိုက်ပါနော်။ အခက်အခဲရှိရင် အချိန်မရွေး ဆက်သွယ်နိုင်ပါတယ်။`;
        break;
      case 1:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဒီအပတ် အလုပ်ခွင်${workplace ? ` (${workplace})` : ''}မှာ အဆင်ပြေပါသလား။ မန်နေဂျာနဲ့ လုပ်ဖော်ကိုင်ဖက်တွေနဲ့ ဆက်ဆံရေးရော ဘယ်လိုရှိပါသလဲ။ တစ်ခုခု အကူအညီလိုရင် ပြောပြပေးပါနော်။`;
        break;
      case 2:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဒီအပတ် အလုပ်ချိန် (Shift) နဲ့ လစာပိုင်း အခြေအနေ အားလုံး အဆင်ပြေပါသလား။ မေးမြန်းချင်တာရှိရင် အချိန်မရွေး စာပို့နိုင်ပါတယ်။`;
        break;
      case 3:
      default:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဂျပန်မှာ နေထိုင်စားသောက်မှု အဆင်ပြေပါသလား။ ပုံမှန် မေးမြန်းဆွေးနွေးမှု (面談) အတွက် သိလိုတာရှိရင် ဆက်သွယ်ပေးပါနော်။`;
        break;
    }
  } else if (langCode === 'ne') {
    switch (topicIndex) {
      case 0:
        baseMsg = `नमस्ते ${name} जी! यो हप्ता${workplace ? ` (${workplace})` : ''} मा तपाईंको स्वास्थ्य र काम कस्तो चलिरहेको छ? मौसम परिवर्तन भइरहेकाले स्वास्थ्यको ख्याल राख्नुहोला। कुनै समस्या वा सहयोग चाहिएमा जतिबेला पनि म्यासेज गर्नुहोला।`;
        break;
      case 1:
        baseMsg = `नमस्ते ${name} जी! यो हप्ता काम${workplace ? ` (${workplace})` : ''} मा सब ठीक छ नि? म्यानेजर र सहकर्मीहरूसँगको व्यवहारमा कुनै कठिनाइ त छैन? केही कुरा भन्नु छ भने निस्फिक्री बताउनुहोला।`;
        break;
      case 2:
        baseMsg = `नमस्ते ${name} जी! यो हप्ता कामको सिफ्ट (Shift) र तलब सम्बन्धी सबै कुरा ठीक छ नि? समय वा तलब बारेमा कुनै जिज्ञासा भए म्यासेज गर्नुहोला।`;
        break;
      case 3:
      default:
        baseMsg = `नमस्ते ${name} जी! जापानको दैनिक जीवन र बसाइँ कस्तो चलिरहेको छ? नियमित सम्पर्क/अन्तर्वार्ता (面談) वा कागजातको बारेमा सल्लाह गर्नुपरेमा हामीलाई खबर गर्नुहोला।`;
        break;
    }
  } else if (langCode === 'id') {
    switch (topicIndex) {
      case 0:
        baseMsg = `Halo ${name}! Bagaimana kabar kesehatan dan pekerjaan minggu ini${workplace ? ` di ${workplace}` : ''}? Jangan lupa jaga kesehatan ya. Kalau ada keluhan atau butuh bantuan, silakan hubungi kami kapan saja.`;
        break;
      case 1:
        baseMsg = `Halo ${name}, bagaimana situasi kerja${workplace ? ` di ${workplace}` : ''} minggu ini? Apakah komunikasi dengan atasan dan rekan kerja lancar? Jika ada kendala, beri tahu kami ya.`;
        break;
      case 2:
        baseMsg = `Halo ${name}! Minggu ini jadwal shift dan kondisi gaji${workplace ? ` di ${workplace}` : ''} aman semua? Kalau ada pertanyaan mengenai jam kerja atau slip gaji, kabari kami ya.`;
        break;
      case 3:
      default:
        baseMsg = `Halo ${name}, bagaimana kehidupan sehari-hari dan tempat tinggal saat ini? Kalau ada hal yang ingin didiskusikan untuk follow-up rutin (面談) atau dokumen, silakan kabari kami ya.`;
        break;
    }
  } else if (langCode === 'zh') {
    switch (topicIndex) {
      case 0:
        baseMsg = `${name} 你好！这周${workplace ? `在 ${workplace} ` : ''}工作和身体状况怎么样？最近天气变化比较大，请注意休息和保暖。如果有什么需要帮忙的地方，随时联系我们！`;
        break;
      case 1:
        baseMsg = `${name} 你好！这周工作${workplace ? `（${workplace}）` : ''}进展顺利吗？和店长、同事的相处还习惯吗？如果有任何困扰或需要沟通的地方，请随时告诉我们。`;
        break;
      case 2:
        baseMsg = `${name} 你好！这周的排班（Shift）和工资明细都正常吗？如果工时或工资单方面有任何疑问，欢迎随时发消息给我确认。`;
        break;
      case 3:
      default:
        baseMsg = `${name} 你好！最近在日本的日常生活和住宿都还顺利吗？如果需要安排定期面谈或咨询签证、手续相关事宜，请随时联系我们。`;
        break;
    }
  } else if (langCode === 'en') {
    switch (topicIndex) {
      case 0:
        baseMsg = `Hi ${name}! How are your health and work going this week${workplace ? ` at ${workplace}` : ''}? Please take care of yourself, and feel free to message us anytime if you need support.`;
        break;
      case 1:
        baseMsg = `Hi ${name}, how is everything at work${workplace ? ` (${workplace})` : ''} this week? Is communication with your manager and coworkers going smoothly? Let us know if anything comes up!`;
        break;
      case 2:
        baseMsg = `Hi ${name}! Are your work shifts and salary details going smoothly this week${workplace ? ` at ${workplace}` : ''}? Please let us know if you have any questions about working hours or payslips.`;
        break;
      case 3:
      default:
        baseMsg = `Hi ${name}, how is daily life and housing in Japan going recently? If there is anything you would like to discuss during our regular check-in (mendan), just let us know!`;
        break;
    }
  } else {
    // Japanese ('jp')
    switch (topicIndex) {
      case 0:
        baseMsg = `${name}さん、こんにちは！今週の体調やお仕事${placeSuffixJp}はいかがでしょうか？季節の変わり目ですので体調に気をつけてくださいね。困ったことがあればいつでも連絡してください。`;
        break;
      case 1:
        baseMsg = `${name}さん、お疲れ様です！今週の職場${placeSuffixJp}や業務は順調ですか？店長や職場の皆さんとの関係で気になることがあれば、遠慮なく教えてくださいね。`;
        break;
      case 2:
        baseMsg = `${name}さん、こんにちは！今週のシフト状況やお給料の件は問題ありませんか？勤務時間や給与明細について確認したいことがあればいつでもご連絡ください。`;
        break;
      case 3:
      default:
        baseMsg = `${name}さん、お疲れ様です！日本での生活や住まいの状況はお変わりないですか？定期フォロー（面談）や手続きのご相談があればいつでもお知らせください。`;
        break;
    }
  }

  const visaAlert = assessWeeklyVisaRenewalAlert(record, linkedCandidate, todayYmd);
  const visaSuffix = buildVisaRenewalReminderSuffix(record, langCode, senderBirthYear, visaAlert);
  return `${baseMsg}${visaSuffix}`;
}

export function convertWeeklyFollowupToResignation(
  record: WeeklyFollowupRecord,
  resignationDate: string
): ResignationRecord {
  const cleanResigDate = normalizeFlexibleDateToYmd(resignationDate) || getJstTodayYmd();
  const paperworkDeadline = subtractDaysFromYmd(cleanResigDate, 3);
  const legal14DayDeadline = addDaysToYmd(cleanResigDate, 14);
  const nationality = record.nationality
    ? normalizeResignationNationality(record.nationality)
    : '国籍不明';

  const noteParts = [
    record.workplaceName ? `配属店舗: ${record.workplaceName}` : '',
    `週1フォロー画面より退職移行 (入管届出法定期限14日以内: ${legal14DayDeadline})`,
    record.memo ? `フォローメモ: ${record.memo}` : '',
  ].filter(Boolean);

  return {
    id: record.transferredResignationId || `resig_wf_${record.id}`,
    managementCode: record.managementCode || '',
    fullName: record.fullName,
    nationality,
    previousCompany: record.companyName || '',
    birthDate: record.birthDate || '',
    resignationDate: cleanResigDate,
    paperworkDeadline,
    paperworkStatus: 'Chưa làm',
    gender: record.gender || '',
    residenceCardNumber: sanitizeResidenceCardNumber(record.residenceCardNumber),
    visaExpiry: record.visaExpiry || '',
    address: record.address || '',
    phone: record.phone || '',
    fbName: record.fbName || '',
    industry: record.industry || '',
    resignationReasonCode: DEFAULT_NYUKAN_REASON_CODE,
    submissionMethod: '電子申請',
    convertedCandidateId: record.linkedCandidateId || undefined,
    handoverNotes: noteParts.join(' / '),
    gasProtected: true,
    manualProtectedFields: ['resignationDate', 'paperworkDeadline', 'nationality'],
    updatedAt: new Date().toISOString(),
  };
}

export function buildTransferConfirmationMessages(
  record: WeeklyFollowupRecord,
  resignationDate: string,
  senderBirthYear = DEFAULT_WEEKLY_SENDER_BIRTH_YEAR
): {
  candidateNativeMsg: string;
  eigyoJapaneseMsg: string;
} {
  const cleanResigDate = normalizeFlexibleDateToYmd(resignationDate) || getJstTodayYmd();
  const legal14DayDeadline = addDaysToYmd(cleanResigDate, 14);
  const paperworkDeadline = subtractDaysFromYmd(cleanResigDate, 3);
  const name = record.fullName || record.fbName || 'bạn';
  const company = record.companyName || '（受入企業未設定）';
  const workplace = record.workplaceName ? `（${record.workplaceName}）` : '';
  const lang = getWeeklyDefaultLang(record);

  let candidateNativeMsg = '';
  if (lang === 'vi') {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    const selfPrefix = p.senderPronoun === 'em' ? 'Em chào' : 'Chào';
    const polite = p.senderPronoun === 'em' ? 'ạ' : 'nhé';
    candidateNativeMsg = `${selfPrefix} ${p.addressedTarget}, bên ${p.senderPronoun} xác nhận lịch nghỉ việc tại ${company}${workplace} vào ngày ${cleanResigDate} ${polite}. Để kịp làm thủ tục báo cáo Nyukan đúng hạn (trong vòng 14 ngày kể từ ngày nghỉ: hạn chót ${legal14DayDeadline}), ${p.addressedTarget} nhớ giữ lại thẻ ngoại kiều rõ 2 mặt và báo giúp bên ${p.senderPronoun} nếu chuyển chỗ ở hoặc cần tìm việc mới nhé!`;
  } else if (lang === 'en') {
    candidateNativeMsg = `Hi ${name}, we confirm your resignation date at ${company}${workplace} is ${cleanResigDate}. Please remember that the Immigration (Nyukan) notification must be submitted within 14 days (${legal14DayDeadline}). Let us know if you need support finding a new job or updating your address.`;
  } else if (lang === 'id') {
    candidateNativeMsg = `Halo ${name}, kami mengonfirmasi tanggal berhenti kerja di ${company}${workplace} adalah ${cleanResigDate}. Pelaporan ke Imigrasi (Nyukan) wajib dilakukan maksimal 14 hari (${legal14DayDeadline}). Kabari kami jika butuh bantuan mencari pekerjaan baru.`;
  } else if (lang === 'ne') {
    candidateNativeMsg = `नमस्ते ${name} जी, ${company}${workplace} बाट राजीनामा मिति ${cleanResigDate} निश्चित भएको छ। अध्यागमन (Nyukan) मा १४ दिनभित्र (${legal14DayDeadline} सम्म) सूचना दिनुपर्ने भएकाले आवश्यक कागजात र नयाँ कामको सल्लाहका लागि सम्पर्कमा रहनुहोला।`;
  } else if (lang === 'my') {
    candidateNativeMsg = `မင်္ဂလာပါ ${name}။ ${company}${workplace} မှ အလုပ်ထွက်မည့်နေ့ ${cleanResigDate} ကို အတည်ပြုပါသည်။ လူဝင်မှုကြီးကြပ်ရေး (Nyukan) သို့ ၁၄ ရက်အတွင်း (${legal14DayDeadline} နောက်ဆုံး) အကြောင်းကြားရမည်ဖြစ်ပါသဖြင့် လိုအပ်သည်များရှိပါက ဆက်သွယ်ပါ။`;
  } else if (lang === 'zh') {
    candidateNativeMsg = `${name} 你好，已确认您从 ${company}${workplace} 离职的日期为 ${cleanResigDate}。入管局规定需在离职后14日内（截止 ${legal14DayDeadline}）提交申报，如需找新工作或办理住址变更请随时联系我们。`;
  } else {
    candidateNativeMsg = `${name}様、${company}${workplace}の退職日（${cleanResigDate}）を確認いたしました。退職日から14日以内（${legal14DayDeadline}まで）に入管届出が必要となりますので、転居や次の転職のご希望があればお知らせください。`;
  }

  const eigyoJapaneseMsg = [
    `お世話になっております。`,
    `週次フォロー対象者の下記1名につきまして、退職予定（退職手続きへ移行）となりましたのでご報告いたします。`,
    ``,
    `■ 対象者：${record.fullName}${record.nationality ? `（${record.nationality}）` : ''}`,
    `■ 受入企業・配属先：${company}${workplace}`,
    `■ 退職予定日：${cleanResigDate}`,
    `■ 届出書類準備目安（退職3日前）：${paperworkDeadline}`,
    `■ 入管届出 法定期限（退職日＋14日以内）：${legal14DayDeadline}`,
    record.residenceCardNumber ? `■ 在留カード番号：${record.residenceCardNumber}` : '',
    record.memo ? `■ フォロー備考：${record.memo}` : '',
    ``,
    `退職者管理タブへ連携済です。第3-1-2号・第3-4号の届出準備および企業様への確認をよろしくお願いいたします。`,
  ]
    .filter((line, idx, arr) => !(line === '' && arr[idx - 1] === ''))
    .join('\n');

  return {
    candidateNativeMsg,
    eigyoJapaneseMsg,
  };
}

export function formatHistoryLogsTextForExport(
  logs: WeeklyFollowupHistoryEntry[] | undefined
): string {
  if (!logs || logs.length === 0) return '';
  return logs
    .map((entry) => {
      const reactLabel = entry.reactionStatus
        ? WEEKLY_REACTION_META[entry.reactionStatus]?.labelVi || entry.reactionStatus
        : 'Đang chờ phản hồi';
      const replyPart = entry.replyConfirmedAt
        ? `Phản hồi ${entry.replyConfirmedAt} [${reactLabel}]: ${entry.replySummary || ''}`
        : 'Chưa ghi nhận phản hồi';
      return `[Nhắn ${entry.sentAt}] (${entry.topicLabel}) → ${replyPart}`;
    })
    .join('\n');
}

export function exportWeeklyFollowupsToExcel(records: WeeklyFollowupRecord[]): void {
  const rows = records.map((raw) => {
    const r = normalizeWeeklyFollowupDates(raw);
    const assessment = computeWeeklyFollowupScheduleStatus(r);
    const visaInfo = resolveWeeklyVisaRenewalStage(r);
    return {
      管理番号: r.managementCode || '',
      氏名: r.fullName,
      生年月日: r.birthDate || '',
      生年: r.birthYear ? String(r.birthYear) : '',
      性別: r.gender || '',
      国籍: r.nationality || '',
      受入企業: r.companyName || '',
      配属店舗: r.workplaceName || '',
      連絡曜日: r.weekdaySchedule,
      今週のステータス: assessment.badgeVi,
      ビザ更新ステータス: WEEKLY_VISA_STAGE_META[visaInfo.stage].labelJa,
      ビザ申請日: r.visaAppliedDate || '',
      最終連絡日時: r.lastSentAt || r.lastContactDate || '',
      次回予定日: r.nextScheduledDate || '',
      最終返信日時: r.lastReplyAt || '',
      評価ステータス: WEEKLY_REACTION_META[r.reactionStatus]?.labelVi || r.reactionStatus,
      最新返信メモ: r.memo || '',
      過去の連絡返信履歴: formatHistoryLogsTextForExport(r.historyLogs),
      在留カード番号: r.residenceCardNumber || '',
      在留期限: r.visaExpiry || '',
      電話番号: r.phone || '',
      FB名: r.fbName || '',
    };
  });
  const ws = XLSX.utils.json_to_sheet(rows);
  ws['!cols'] = [
    { wch: 12 }, // 管理番号
    { wch: 24 }, // 氏名
    { wch: 12 }, // 生年月日
    { wch: 8 }, // 生年
    { wch: 6 }, // 性別
    { wch: 14 }, // 国籍
    { wch: 26 }, // 受入企業
    { wch: 20 }, // 配属店舗
    { wch: 10 }, // 連絡曜日
    { wch: 44 }, // 今週のステータス
    { wch: 30 }, // ビザ更新ステータス
    { wch: 12 }, // ビザ申請日
    { wch: 18 }, // 最終連絡日時
    { wch: 13 }, // 次回予定日
    { wch: 18 }, // 最終返信日時
    { wch: 22 }, // 評価ステータス
    { wch: 32 }, // 最新返信メモ
    { wch: 56 }, // 過去の連絡返信履歴
    { wch: 15 }, // 在留カード番号
    { wch: 12 }, // 在留期限
    { wch: 15 }, // 電話番号
    { wch: 20 }, // FB名
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '週1フォロー履歴レポート');
  XLSX.writeFile(wb, `weekly_followup_report_${getJstTodayYmd()}.xlsx`);
}

export function buildWeeklyFollowupSummaryText(
  records: WeeklyFollowupRecord[],
  todayYmd = getJstTodayYmd(),
  lang: 'vi' | 'jp' = 'vi'
): string {
  const normalized = records.map((r) => normalizeWeeklyFollowupDates(r));
  let notContacted = 0;
  let waitingReply = 0;
  let replyConfirmed = 0;
  let excluded = 0;
  let selfSupportCount = 0;

  let goodCount = 0;
  let needsFollowupCount = 0;
  let needsInterviewCount = 0;

  const waitingItems: Array<{
    name: string;
    company: string;
    sentAt: string;
  }> = [];

  const attentionItems: Array<{
    name: string;
    company: string;
    reaction: 'needs_followup' | 'needs_interview';
    memo: string;
  }> = [];

  for (const r of normalized) {
    const schedule = computeWeeklyFollowupScheduleStatus(r, todayYmd);
    if (schedule.kind === 'not_contacted') notContacted += 1;
    else if (schedule.kind === 'waiting_reply') {
      waitingReply += 1;
      waitingItems.push({
        name: r.fullName,
        company: r.companyName || r.workplaceName || (lang === 'jp' ? '未登録企業' : 'Chưa rõ công ty'),
        sentAt: r.lastSentAt || r.lastContactDate || '-',
      });
    } else if (schedule.kind === 'reply_confirmed') {
      replyConfirmed += 1;
    } else if (schedule.kind === 'self_support') {
      selfSupportCount += 1;
    } else {
      excluded += 1;
    }

    if (
      r.reactionStatus !== 'resigning_excluded' &&
      r.reactionStatus !== 'self_support_switched'
    ) {
      if (r.reactionStatus === 'needs_followup') {
        needsFollowupCount += 1;
        attentionItems.push({
          name: r.fullName,
          company: r.companyName || r.workplaceName || (lang === 'jp' ? '未登録企業' : 'Chưa rõ công ty'),
          reaction: 'needs_followup',
          memo: (r.memo || '').trim(),
        });
      } else if (r.reactionStatus === 'needs_interview') {
        needsInterviewCount += 1;
        attentionItems.push({
          name: r.fullName,
          company: r.companyName || r.workplaceName || (lang === 'jp' ? '未登録企業' : 'Chưa rõ công ty'),
          reaction: 'needs_interview',
          memo: (r.memo || '').trim(),
        });
      } else if (schedule.kind === 'reply_confirmed') {
        goodCount += 1;
      }
    }
  }

  const lines: string[] = [];
  if (lang === 'jp') {
    lines.push(`【週次フォロー連絡サマリー】(${todayYmd})`);
    lines.push(
      `対象総数: ${normalized.length}名（退職予定: ${excluded}名 / 自社支援切替: ${selfSupportCount}名）`
    );
    lines.push('');
    lines.push('■ 今週の連絡進捗');
    lines.push(`・🟢 返信確認済: ${replyConfirmed}名（良好・問題なし: ${goodCount}名）`);
    lines.push(`・🟡 連絡済・返信待ち: ${waitingReply}名`);
    lines.push(`・🔴 未連絡: ${notContacted}名`);
    lines.push('');
    lines.push('■ 注意・要対応ケース');
    lines.push(`・🟡 要フォロー: ${needsFollowupCount}名 / 🔴 要面談: ${needsInterviewCount}名`);
    if (attentionItems.length > 0) {
      attentionItems.forEach((item, idx) => {
        const tag = item.reaction === 'needs_interview' ? '🔴 要面談' : '🟡 要フォロー';
        const memoPart = item.memo ? ` — メモ: ${item.memo}` : '';
        lines.push(`  ${idx + 1}. [${tag}] ${item.name}（${item.company}）${memoPart}`);
      });
    } else {
      lines.push('  ※ 現在、要フォロー・要面談の該当者はいません。');
    }
    lines.push('');
    lines.push(`■ 返信待ちリスト (${waitingItems.length}名)`);
    if (waitingItems.length > 0) {
      waitingItems.forEach((item, idx) => {
        lines.push(`  ${idx + 1}. ${item.name}（${item.company}）— 送信: ${item.sentAt}`);
      });
    } else {
      lines.push('  ※ 現在、返信待ちの対象者はいません。');
    }
  } else {
    lines.push(`【BÁO CÁO TỔNG HỢP FOLLOW TUẦN】(${todayYmd})`);
    lines.push(
      `Tổng danh sách: ${normalized.length} người (Nghỉ việc: ${excluded} · Tự shien: ${selfSupportCount})`
    );
    lines.push('');
    lines.push('■ Tiến độ nhắn tin & phản hồi tuần này');
    lines.push(`・🟢 Đã phản hồi (返信確認済): ${replyConfirmed} người (Ổn định/tốt: ${goodCount} người)`);
    lines.push(`・🟡 Đã nhắn · Đang chờ trả lời (返信待ち): ${waitingReply} người`);
    lines.push(`・🔴 Chưa nhắn tuần này (未連絡): ${notContacted} người`);
    lines.push('');
    lines.push('■ Trường hợp cần chú ý / can thiệp');
    lines.push(`・🟡 Cần theo dõi thêm (要フォロー): ${needsFollowupCount} người / 🔴 Cần gặp mặt (要面談): ${needsInterviewCount} người`);
    if (attentionItems.length > 0) {
      attentionItems.forEach((item, idx) => {
        const tag = item.reaction === 'needs_interview' ? '🔴 要面談 (Cần gặp mặt)' : '🟡 要フォロー (Cần theo dõi)';
        const memoPart = item.memo ? ` — Ghi chú: ${item.memo}` : '';
        lines.push(`  ${idx + 1}. [${tag}] ${item.name} (${item.company})${memoPart}`);
      });
    } else {
      lines.push('  ※ Hiện chưa có ca nào cần theo dõi đặc biệt / gặp mặt.');
    }
    lines.push('');
    lines.push(`■ Danh sách đang chờ phản hồi (${waitingItems.length} người)`);
    if (waitingItems.length > 0) {
      waitingItems.forEach((item, idx) => {
        lines.push(`  ${idx + 1}. ${item.name} (${item.company}) — Đã nhắn: ${item.sentAt}`);
      });
    } else {
      lines.push('  ※ Không có nhân sự nào đang chờ trả lời.');
    }
  }

  return lines.join('\n');
}

