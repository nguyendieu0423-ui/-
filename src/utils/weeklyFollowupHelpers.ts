import * as XLSX from 'xlsx';
import type {
  Candidate,
  LifecycleTimelineEvent,
  NyukanBilingualLang,
  ResignationRecord,
  ResignationTurnoverReasonCategory,
  WeeklyFollowupContactState,
  WeeklyFollowupHistoryEntry,
  WeeklyFollowupReaction,
  WeeklyFollowupRecord,
  WeeklyFollowupTopicIndex,
  WeeklyFollowupWeekday,
  WeeklyMendanLogEntry,
  WeeklyVisaProcedureType,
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
export const DEFAULT_WEEKLY_MENDAN_BOOKING_URL = 'https://calendar.app.google/rvNkHiyTWbWxD8pEA';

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
  external_handover_excluded: {
    labelJa: '🔄 他担当引継ぎ（管理対象外）',
    labelVi: '🔄 Đã bàn giao người khác (Ngoài DS theo dõi)',
    badgeClass: 'bg-slate-100 text-slate-600 border-slate-300',
    icon: '🔄',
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

export const WEEKLY_VISA_PROCEDURE_OPTIONS: WeeklyVisaProcedureType[] = [
  'koshin',
  'henko',
  'company_change',
];

export const WEEKLY_VISA_PROCEDURE_META: Record<
  WeeklyVisaProcedureType,
  {
    labelJa: string;
    labelVi: string;
    shortJa: string;
    shortVi: string;
    badgeClass: string;
  }
> = {
  koshin: {
    labelJa: '🔄 在留期間更新（Koshin — 期間延長）',
    labelVi: '🔄 Gia hạn Visa (Koshin — Cập nhật thời hạn)',
    shortJa: '🔄 更新 (Koshin)',
    shortVi: '🔄 Koshin (Gia hạn)',
    badgeClass: 'border-emerald-200 bg-emerald-50 text-emerald-800',
  },
  henko: {
    labelJa: '🔀 在留資格変更（Henko — TTS・留学等→特定技能1号）',
    labelVi: '🔀 Chuyển đổi tư cách (Henko — TTS/DHS → Tokutei)',
    shortJa: '🔀 資格変更 (Henko)',
    shortVi: '🔀 Henko (Đổi tư cách)',
    badgeClass: 'border-violet-200 bg-violet-50 text-violet-800',
  },
  company_change: {
    labelJa: '🏢 転職・受入企業変更（新カード許可待ち・入社前手続き）',
    labelVi: '🏢 Chuyển công ty khác (Đang làm giấy tờ trước入社)',
    shortJa: '🏢 転職・企業変更',
    shortVi: '🏢 Chuyển cty khác',
    badgeClass: 'border-sky-200 bg-sky-50 text-sky-800',
  },
};

export function resolveWeeklyResidenceStatusBadge(visaStatus?: string): {
  labelJa: string;
  labelVi: string;
  badgeClass: string;
} {
  const s = String(visaStatus || '');
  if (/技術[・･\s]*人文|国際業務|技人国/i.test(s)) {
    return {
      labelJa: '💼 技人国',
      labelVi: '💼 Kỹ sư / Tri thức (技人国)',
      badgeClass: 'border-sky-200 bg-sky-50 text-sky-800',
    };
  }
  if (/介護\s*[（(]\s*介護福祉士\s*[)）]|介護福祉士|在留資格\s*[：:\s]*介護/i.test(s)) {
    return {
      labelJa: '🏅 介護（介護福祉士）',
      labelVi: '🏅 Kaigo Fukushishi',
      badgeClass: 'border-purple-200 bg-purple-50 text-purple-800',
    };
  }
  if (/特定技能\s*2\s*号/i.test(s)) {
    return {
      labelJa: '🪪 特定技能2号',
      labelVi: '🪪 Tokutei 2',
      badgeClass: 'border-teal-200 bg-teal-50 text-teal-800',
    };
  }
  if (/永住|定住|配偶者/.test(s)) {
    return {
      labelJa: '🏡 永住・定住',
      labelVi: '🏡 Vĩnh trú / Định trú',
      badgeClass: 'border-blue-200 bg-blue-50 text-blue-800',
    };
  }
  if (/特定活動/.test(s)) {
    return {
      labelJa: '⏳ 特定活動',
      labelVi: '⏳ Tokutei Katsudo',
      badgeClass: 'border-amber-200 bg-amber-50 text-amber-800',
    };
  }
  if (/技能実習/.test(s)) {
    return {
      labelJa: '🔧 技能実習',
      labelVi: '🔧 Thực tập sinh (TTS)',
      badgeClass: 'border-slate-300 bg-slate-100 text-slate-700',
    };
  }
  if (/留学/.test(s)) {
    return {
      labelJa: '🎓 留学',
      labelVi: '🎓 Du học sinh',
      badgeClass: 'border-indigo-200 bg-indigo-50 text-indigo-800',
    };
  }
  return {
    labelJa: '🪪 特定技能1号',
    labelVi: '🪪 Tokutei 1',
    badgeClass: 'border-emerald-200 bg-emerald-50 text-emerald-800',
  };
}

export interface WeeklyCheckinTopicInfo {
  index: WeeklyFollowupTopicIndex;
  titleJa: string;
  titleVi: string;
  shortJa: string;
  shortVi: string;
}

export const WEEKLY_CHECKIN_TOPICS: WeeklyCheckinTopicInfo[] = [
  {
    index: 0,
    titleJa: '1. 体調・健康確認',
    titleVi: '1. Sức khỏe',
    shortJa: '体調確認',
    shortVi: 'Sức khỏe',
  },
  {
    index: 1,
    titleJa: '2. 職場・業務状況',
    titleVi: '2. Công việc',
    shortJa: '職場・業務',
    shortVi: 'Công việc',
  },
  {
    index: 2,
    titleJa: '3. シフト・給与確認',
    titleVi: '3. Ca làm & Lương',
    shortJa: 'シフト・給与',
    shortVi: 'Ca & lương',
  },
  {
    index: 3,
    titleJa: '4. 生活・面談フォロー',
    titleVi: '4. Đời sống & KTX',
    shortJa: '生活・面談',
    shortVi: 'Đời sống',
  },
  {
    index: 4,
    titleJa: '5. 年末調整・扶養控除案内',
    titleVi: '5. Thuế cuối năm (年末調整)',
    shortJa: '年末調整案内',
    shortVi: '年末調整',
  },
];

export function isNenmatsuChoseiSeason(todayYmd = getJstTodayYmd()): boolean {
  const m = todayYmd.match(/^\d{4}-(\d{2})-(\d{2})$/);
  if (!m) return false;
  const mmdd = `${m[1]}-${m[2]}`;
  return mmdd >= '09-15' && mmdd <= '10-25';
}

export function addMonthsToYmd(ymd: string, months: number): string {
  const m = normalizeFlexibleDateToYmd(ymd).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const year = Number(m[1]);
  const monthIdx = Number(m[2]) - 1 + months;
  const day = Number(m[3]);
  const target = new Date(Date.UTC(year, monthIdx, 1));
  const lastDayOfTargetMonth = new Date(
    Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)
  ).getUTCDate();
  const clampedDay = Math.min(day, lastDayOfTargetMonth);
  const res = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth(), clampedDay));
  return res.toISOString().slice(0, 10);
}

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
  const joinDate = normalizeFlexibleDateToYmd(record.joinDate) || '';
  const gender = normalizeWeeklyGender(record.gender) || record.gender || '';
  const visaExpiry = normalizeFlexibleDateToYmd(record.visaExpiry) || record.visaExpiry || '';
  const residenceCardNumber =
    sanitizeResidenceCardNumber(record.residenceCardNumber) || record.residenceCardNumber || '';
  const rawTopic = Number(record.topicIndex);
  const topicIndex = (
    rawTopic === 0 || rawTopic === 1 || rawTopic === 2 || rawTopic === 3 || rawTopic === 4
      ? rawTopic
      : 0
  ) as WeeklyFollowupTopicIndex;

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

  const lastMendanDate = normalizeFlexibleDateToYmd(record.lastMendanDate) || '';
  const explicitNextMendan = normalizeFlexibleDateToYmd(record.nextMendanDate) || '';
  const nextMendanDate = lastMendanDate
    ? explicitNextMendan || addMonthsToYmd(lastMendanDate, 3)
    : explicitNextMendan;

  const inferredProcedureType: WeeklyVisaProcedureType =
    record.visaProcedureType ||
    (/技能実習|留学|特定活動/.test(String(record.visaStatus || '')) ? 'henko' : 'koshin');

  const rawLogs = Array.isArray(record.historyLogs) ? record.historyLogs : [];

  return {
    ...record,
    nationality: record.nationality ? normalizeResignationNationality(record.nationality) : '',
    gender,
    birthDate,
    birthYear,
    joinDate,
    visaExpiry,
    visaAppliedDate,
    visaRenewedAt,
    visaProcedureType: inferredProcedureType,
    visaRenewalHistory: Array.isArray(record.visaRenewalHistory)
      ? record.visaRenewalHistory.slice(0, 15)
      : [],
    residenceCardNumber,
    weekdaySchedule: normalizeWeeklyWeekday(record.weekdaySchedule),
    contactState,
    lastContactDate,
    nextScheduledDate,
    lastSentAt: record.lastSentAt || (lastContactDate ? `${lastContactDate}` : ''),
    lastReplyAt: record.lastReplyAt || '',
    historyLogs: rawLogs.slice(0, 20),
    lastMendanDate,
    nextMendanDate,
    mendanHistory: Array.isArray(record.mendanHistory) ? record.mendanHistory.slice(0, 12) : [],
    lifecycleTimeline: Array.isArray(record.lifecycleTimeline)
      ? record.lifecycleTimeline.slice(-20)
      : [],
    topicIndex,
    reactionStatus: record.reactionStatus || 'good',
    supportEndDate,
    supportEndLegalDeadline,
  };
}

export function calculateTenureMonthsBetweenYmd(
  startYmd?: string,
  endYmd?: string
): number | undefined {
  const s = normalizeFlexibleDateToYmd(startYmd);
  const e = normalizeFlexibleDateToYmd(endYmd);
  if (!s || !e || e < s) return undefined;
  const [sy, sm, sd] = s.split('-').map(Number);
  const [ey, em, ed] = e.split('-').map(Number);
  let totalMonths = (ey - sy) * 12 + (em - sm);
  if (ed < sd) totalMonths -= 1;
  return Math.max(0, totalMonths);
}

export interface WeeklyTenureJoinAssessment {
  status: 'none' | 'scheduled' | 'joined';
  joinDateYmd: string;
  tenureYears: number;
  tenureMonths: number;
  totalMonths: number;
  daysUntilJoin: number | null;
  isUnder3Months: boolean;
  suggestedFirstMendanDate: string;
  badgeJa: string;
  badgeVi: string;
  newHireBadgeJa: string;
  newHireBadgeVi: string;
}

export function assessWeeklyTenureAndJoinStatus(
  joinDate?: string,
  todayYmd = getJstTodayYmd()
): WeeklyTenureJoinAssessment {
  const joinYmd = normalizeFlexibleDateToYmd(joinDate) || '';
  if (!joinYmd) {
    return {
      status: 'none',
      joinDateYmd: '',
      tenureYears: 0,
      tenureMonths: 0,
      totalMonths: 0,
      daysUntilJoin: null,
      isUnder3Months: false,
      suggestedFirstMendanDate: '',
      badgeJa: '',
      badgeVi: '',
      newHireBadgeJa: '',
      newHireBadgeVi: '',
    };
  }

  if (joinYmd > todayYmd) {
    const daysUntilJoin = Math.max(0, diffDaysYmd(todayYmd, joinYmd));
    return {
      status: 'scheduled',
      joinDateYmd: joinYmd,
      tenureYears: 0,
      tenureMonths: 0,
      totalMonths: 0,
      daysUntilJoin,
      isUnder3Months: false,
      suggestedFirstMendanDate: addMonthsToYmd(joinYmd, 3),
      badgeJa: `📅 入社予定: ${joinYmd}（あと ${daysUntilJoin}日）`,
      badgeVi: `📅 Dự kiến vào cty: ${joinYmd} (Còn ${daysUntilJoin} ngày)`,
      newHireBadgeJa: '',
      newHireBadgeVi: '',
    };
  }

  const totalMonths = calculateTenureMonthsBetweenYmd(joinYmd, todayYmd) ?? 0;
  const tenureYears = Math.floor(totalMonths / 12);
  const tenureMonths = totalMonths % 12;
  const isUnder3Months = totalMonths < 3;
  const durationJa =
    tenureYears > 0 ? `${tenureYears}年${tenureMonths}ヶ月` : `${tenureMonths}ヶ月`;
  const durationVi =
    tenureYears > 0 ? `${tenureYears} năm ${tenureMonths} tháng` : `${tenureMonths} tháng`;

  return {
    status: 'joined',
    joinDateYmd: joinYmd,
    tenureYears,
    tenureMonths,
    totalMonths,
    daysUntilJoin: null,
    isUnder3Months,
    suggestedFirstMendanDate: addMonthsToYmd(joinYmd, 3),
    badgeJa: `🏢 入社: ${joinYmd}（勤続 ${durationJa}）`,
    badgeVi: `🏢 Vào làm: ${joinYmd} (Thâm niên ${durationVi})`,
    newHireBadgeJa: isUnder3Months ? '🆕 入社3ヶ月未満（要手厚いフォロー）' : '',
    newHireBadgeVi: isUnder3Months ? '🆕 Mới vào <3 tháng (Cần chăm sóc kỹ)' : '',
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

  if (
    record.reactionStatus === 'external_handover_excluded' ||
    record.supportManagementType === 'external_handover'
  ) {
    return {
      kind: 'excluded',
      isUrgent: false,
      daysUntilNext: null,
      overdueDays: 0,
      sortPriority: 5,
      badgeJa: '🔄 他担当引継ぎ（管理対象外）',
      badgeVi: '🔄 Đã bàn giao (Ngoài DS theo dõi)',
      tone: 'slate',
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
  topicIndex: WeeklyFollowupTopicIndex,
  messageText: string,
  sentAt = getJstNowDateTime()
): WeeklyFollowupRecord {
  const sentDateYmd = normalizeFlexibleDateToYmd(sentAt.slice(0, 10)) || getJstTodayYmd();
  const nextScheduledDate = addDaysToYmd(sentDateYmd, 7);
  const nextTopic = (
    topicIndex === 4
      ? ((record.topicIndex < 4 ? record.topicIndex : 0) as 0 | 1 | 2 | 3)
      : ((topicIndex + 1) % 4)
  ) as WeeklyFollowupTopicIndex;
  const topicMeta = WEEKLY_CHECKIN_TOPICS[topicIndex] || WEEKLY_CHECKIN_TOPICS[0];

  const newEntry: WeeklyFollowupHistoryEntry = {
    id: `hist_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    sentAt,
    sentDateYmd,
    topicIndex,
    topicLabel:
      topicIndex === 4
        ? `Chuyên đề 5: ${topicMeta.shortVi} (${topicMeta.shortJa})`
        : `Tuần ${topicIndex + 1}: ${topicMeta.shortVi} (${topicMeta.shortJa})`,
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
    historyLogs: [newEntry, ...prevLogs].slice(0, 20),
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
    const topicMeta = WEEKLY_CHECKIN_TOPICS[topicIdx] || WEEKLY_CHECKIN_TOPICS[0];
    prevLogs.unshift({
      id: `hist_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      sentAt: record.lastSentAt || replyAt,
      sentDateYmd,
      topicIndex: topicIdx,
      topicLabel:
        topicIdx === 4
          ? `Chuyên đề 5: ${topicMeta.shortVi} (${topicMeta.shortJa})`
          : `Tuần ${topicIdx + 1}: ${topicMeta.shortVi} (${topicMeta.shortJa})`,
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
    historyLogs: prevLogs.slice(0, 20),
    updatedAt: new Date().toISOString(),
  });
}

export function updateWeeklyContactStateManual(
  record: WeeklyFollowupRecord,
  nextState: WeeklyFollowupContactState,
  nowDateTime = getJstNowDateTime(),
  todayYmd = getJstTodayYmd()
): WeeklyFollowupRecord {
  if (nextState === 'not_contacted') {
    return normalizeWeeklyFollowupDates({
      ...record,
      contactState: 'not_contacted',
      lastContactDate: '',
      nextScheduledDate: '',
      lastSentAt: '',
      lastReplyAt: '',
      weeklyFollowupSkippedReason: '',
      weeklyExemptUntil: '',
      updatedAt: new Date().toISOString(),
    });
  }

  const sentDateYmd = normalizeFlexibleDateToYmd(record.lastContactDate) || todayYmd;
  const nextScheduledDate = addDaysToYmd(sentDateYmd, 7);
  const sentAt = record.lastSentAt || nowDateTime;

  if (nextState === 'waiting_reply') {
    return normalizeWeeklyFollowupDates({
      ...record,
      contactState: 'waiting_reply',
      lastContactDate: sentDateYmd,
      nextScheduledDate,
      lastSentAt: sentAt,
      lastReplyAt: '',
      reactionStatus:
        record.reactionStatus === 'resigning_excluded' ? 'good' : record.reactionStatus,
      updatedAt: new Date().toISOString(),
    });
  }

  const replyAt = record.lastReplyAt || nowDateTime;
  return normalizeWeeklyFollowupDates({
    ...record,
    contactState: 'reply_confirmed',
    lastContactDate: sentDateYmd,
    nextScheduledDate,
    lastSentAt: sentAt,
    lastReplyAt: replyAt,
    reactionStatus:
      record.reactionStatus === 'resigning_excluded' ? 'good' : record.reactionStatus,
    updatedAt: new Date().toISOString(),
  });
}

export function deleteWeeklyHistoryLogEntry(
  record: WeeklyFollowupRecord,
  entryId: string
): WeeklyFollowupRecord {
  const prevLogs = Array.isArray(record.historyLogs) ? record.historyLogs : [];
  const targetIdx = prevLogs.findIndex((h) => h.id === entryId);
  if (targetIdx < 0) return record;

  const target = prevLogs[targetIdx];
  const nextLogs = prevLogs.filter((h) => h.id !== entryId);
  const isLatestEntry = targetIdx === 0;
  const matchesTopSend =
    (Boolean(target.sentAt) && record.lastSentAt === target.sentAt) ||
    (Boolean(target.sentDateYmd) && record.lastContactDate === target.sentDateYmd) ||
    (!record.lastSentAt && !record.lastContactDate);

  if (!isLatestEntry || !matchesTopSend) {
    return normalizeWeeklyFollowupDates({
      ...record,
      historyLogs: nextLogs.slice(0, 20),
      updatedAt: new Date().toISOString(),
    });
  }

  const latestRemaining = nextLogs[0];
  if (!latestRemaining) {
    return normalizeWeeklyFollowupDates({
      ...record,
      contactState: 'not_contacted',
      lastContactDate: '',
      nextScheduledDate: '',
      lastSentAt: '',
      lastReplyAt: '',
      historyLogs: [],
      updatedAt: new Date().toISOString(),
    });
  }

  const nextLastDate =
    normalizeFlexibleDateToYmd(latestRemaining.sentDateYmd) ||
    normalizeFlexibleDateToYmd(latestRemaining.sentAt?.slice(0, 10)) ||
    '';
  const nextScheduled = nextLastDate ? addDaysToYmd(nextLastDate, 7) : '';

  return normalizeWeeklyFollowupDates({
    ...record,
    contactState: latestRemaining.replyConfirmedAt ? 'reply_confirmed' : 'waiting_reply',
    lastContactDate: nextLastDate,
    nextScheduledDate: nextScheduled,
    lastSentAt: latestRemaining.sentAt || nextLastDate,
    lastReplyAt: latestRemaining.replyConfirmedAt || '',
    historyLogs: nextLogs.slice(0, 20),
    updatedAt: new Date().toISOString(),
  });
}

export interface WeeklyMendanScheduleAssessment {
  hasCompletedMendan: boolean;
  isSuggestedFromJoin: boolean;
  lastMendanDate: string;
  nextMendanDate: string;
  daysUntilNext: number | null;
  isDueSoonOrOverdue: boolean;
  isOverdue: boolean;
  badgeJa: string;
  badgeVi: string;
  tone: 'slate' | 'emerald' | 'amber' | 'rose';
}

export function assessWeeklyMendanSchedule(
  record: Pick<
    WeeklyFollowupRecord,
    'lastMendanDate' | 'nextMendanDate' | 'joinDate' | 'reactionStatus' | 'supportManagementType'
  >,
  todayYmd = getJstTodayYmd()
): WeeklyMendanScheduleAssessment {
  const lastYmd = normalizeFlexibleDateToYmd(record.lastMendanDate) || '';
  const explicitNextYmd = normalizeFlexibleDateToYmd(record.nextMendanDate) || '';
  const joinYmd = normalizeFlexibleDateToYmd(record.joinDate) || '';
  const isSuggestedFromJoin = Boolean(!lastYmd && !explicitNextYmd && joinYmd);
  const nextYmd =
    explicitNextYmd ||
    (lastYmd ? addMonthsToYmd(lastYmd, 3) : joinYmd ? addMonthsToYmd(joinYmd, 3) : '');

  if (
    !nextYmd ||
    record.reactionStatus === 'resigning_excluded' ||
    record.reactionStatus === 'self_support_switched' ||
    record.reactionStatus === 'external_handover_excluded' ||
    record.supportManagementType === 'external_handover'
  ) {
    return {
      hasCompletedMendan: Boolean(lastYmd),
      isSuggestedFromJoin: false,
      lastMendanDate: lastYmd,
      nextMendanDate: nextYmd,
      daysUntilNext: null,
      isDueSoonOrOverdue: false,
      isOverdue: false,
      badgeJa: lastYmd ? `🗓️ 前回面談: ${lastYmd}` : '🗓️ 定期面談未記録',
      badgeVi: lastYmd ? `🗓️ Mendan gần nhất: ${lastYmd}` : '🗓️ Chưa ghi nhận Mendan định kỳ',
      tone: 'slate',
    };
  }

  const daysUntilNext = diffDaysYmd(todayYmd, nextYmd);
  if (daysUntilNext < 0) {
    const over = Math.abs(daysUntilNext);
    return {
      hasCompletedMendan: Boolean(lastYmd),
      isSuggestedFromJoin,
      lastMendanDate: lastYmd,
      nextMendanDate: nextYmd,
      daysUntilNext,
      isDueSoonOrOverdue: true,
      isOverdue: true,
      badgeJa: isSuggestedFromJoin
        ? `🔴 初回定期面談 超過 (+${over}日 · 入社+3ヶ月目安 ${nextYmd})`
        : `🔴 定期面談 期限超過 (+${over}日 · 予定 ${nextYmd})`,
      badgeVi: isSuggestedFromJoin
        ? `🔴 Quá hạn Mendan lần đầu (+${over} ngày · Gợi ý ${nextYmd})`
        : `🔴 Quá hạn Mendan định kỳ (+${over} ngày · Hẹn ${nextYmd})`,
      tone: 'rose',
    };
  }
  if (daysUntilNext <= 14) {
    return {
      hasCompletedMendan: Boolean(lastYmd),
      isSuggestedFromJoin,
      lastMendanDate: lastYmd,
      nextMendanDate: nextYmd,
      daysUntilNext,
      isDueSoonOrOverdue: true,
      isOverdue: false,
      badgeJa:
        daysUntilNext === 0
          ? isSuggestedFromJoin
            ? `🟠 本日 初回面談予定 (入社+3ヶ月: ${nextYmd})`
            : `🟠 本日 定期面談予定 (${nextYmd})`
          : isSuggestedFromJoin
          ? `🟠 初回面談目安まで 残${daysUntilNext}日 (${nextYmd})`
          : `🟠 次回面談まで 残${daysUntilNext}日 (${nextYmd})`,
      badgeVi:
        daysUntilNext === 0
          ? isSuggestedFromJoin
            ? `🟠 Đến hẹn Mendan lần đầu hôm nay (${nextYmd})`
            : `🟠 Đến hẹn Mendan hôm nay (${nextYmd})`
          : isSuggestedFromJoin
          ? `🟠 Còn ${daysUntilNext} ngày tới Mendan đầu (${nextYmd})`
          : `🟠 Còn ${daysUntilNext} ngày tới Mendan (${nextYmd})`,
      tone: 'amber',
    };
  }

  return {
    hasCompletedMendan: Boolean(lastYmd),
    isSuggestedFromJoin,
    lastMendanDate: lastYmd,
    nextMendanDate: nextYmd,
    daysUntilNext,
    isDueSoonOrOverdue: false,
    isOverdue: false,
    badgeJa: isSuggestedFromJoin
      ? `🟢 初回面談目安(入社+3ヶ月): ${nextYmd}（残${daysUntilNext}日）`
      : `🟢 次回面談予測: ${nextYmd}（残${daysUntilNext}日）`,
    badgeVi: isSuggestedFromJoin
      ? `🟢 Gợi ý Mendan đầu (+3T vào cty): ${nextYmd} (Còn ${daysUntilNext} ngày)`
      : `🟢 Dự kiến Mendan sau: ${nextYmd} (Còn ${daysUntilNext} ngày)`,
    tone: 'emerald',
  };
}

export function isWeeklyRecentMendanExempt(
  record: Pick<
    WeeklyFollowupRecord,
    'lastMendanDate' | 'nextScheduledDate' | 'contactState' | 'reactionStatus' | 'weeklyExemptUntil' | 'weeklyFollowupSkippedReason'
  >,
  todayYmd = getJstTodayYmd()
): boolean {
  if (
    record.reactionStatus === 'resigning_excluded' ||
    record.reactionStatus === 'self_support_switched' ||
    record.reactionStatus === 'external_handover_excluded'
  ) {
    return false;
  }
  if (record.contactState !== 'reply_confirmed') return false;
  const lastMendanYmd = normalizeFlexibleDateToYmd(record.lastMendanDate);
  if (lastMendanYmd) {
    const daysSinceMendan = diffDaysYmd(lastMendanYmd, todayYmd);
    if (daysSinceMendan >= 0 && daysSinceMendan < 7) {
      return true;
    }
  }
  const exemptUntil = normalizeFlexibleDateToYmd(record.weeklyExemptUntil);
  if (exemptUntil && diffDaysYmd(todayYmd, exemptUntil) > 0) {
    return true;
  }
  return false;
}

export function recordPeriodicMendanCompleted(
  record: WeeklyFollowupRecord,
  method: '対面' | 'オンライン' = 'オンライン',
  note = '',
  dateYmd = getJstTodayYmd(),
  todayYmd = getJstTodayYmd()
): WeeklyFollowupRecord {
  const cleanDate = normalizeFlexibleDateToYmd(dateYmd) || todayYmd;
  const nextMendanDate = addMonthsToYmd(cleanDate, 3);
  const cleanNote = note.trim();
  const mendanEntry: WeeklyMendanLogEntry = {
    id: `mendan_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    date: cleanDate,
    method,
    note: cleanNote || undefined,
  };
  const timelineEntry: LifecycleTimelineEvent = {
    id: `tl_mendan_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    date: cleanDate,
    stage: 'mendan',
    titleJa: `定期面談完了（${method}）→ 次回予定: ${nextMendanDate}`,
    titleVi: `Hoàn tất Mendan định kỳ (${method}) → Dự kiến lần sau: ${nextMendanDate}`,
    detail: cleanNote || undefined,
  };

  // Auto-defer weekly follow-up by +7 days when periodic Mendan is completed
  const deferredNextWeekly = addDaysToYmd(cleanDate, 7);
  const skipReasonText = '定期面談実施済みのため今週の週次フォローをスキップ（次回 +7日）';
  const skipHistoryEntry: WeeklyFollowupHistoryEntry = {
    id: `hist_mendan_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    sentAt: `${cleanDate} (面談済)`,
    sentDateYmd: cleanDate,
    topicIndex: 3,
    topicLabel: '定期面談完了（週次スキップ）',
    replyConfirmedAt: `${cleanDate} (面談済)`,
    reactionStatus:
      record.reactionStatus === 'resigning_excluded' ||
      record.reactionStatus === 'self_support_switched' ||
      record.reactionStatus === 'external_handover_excluded'
        ? 'good'
        : record.reactionStatus,
    replySummary: `✅ ${skipReasonText}`,
  };
  const prevLogs = Array.isArray(record.historyLogs) ? record.historyLogs : [];

  return normalizeWeeklyFollowupDates({
    ...record,
    contactState: 'reply_confirmed',
    lastContactDate: cleanDate,
    nextScheduledDate: deferredNextWeekly,
    lastSentAt: record.lastSentAt || `${cleanDate} (面談済)`,
    lastReplyAt: `${cleanDate} (面談済)`,
    weeklyFollowupSkippedReason: skipReasonText,
    weeklyExemptUntil: deferredNextWeekly,
    historyLogs: [skipHistoryEntry, ...prevLogs].slice(0, 20),
    lastMendanDate: cleanDate,
    nextMendanDate,
    lastMendanMethod: method,
    lastMendanNote: cleanNote || record.lastMendanNote,
    mendanHistory: [mendanEntry, ...(record.mendanHistory || [])].slice(0, 12),
    lifecycleTimeline: [...(record.lifecycleTimeline || []), timelineEntry].slice(-20),
    updatedAt: new Date().toISOString(),
  });
}

export function updatePeriodicLastMendanDate(
  record: WeeklyFollowupRecord,
  newLastDateYmd: string,
  method: '対面' | 'オンライン' = record.lastMendanMethod || 'オンライン',
  note = '',
  todayYmd = getJstTodayYmd()
): WeeklyFollowupRecord {
  const cleanDate = normalizeFlexibleDateToYmd(newLastDateYmd) || '';
  if (!cleanDate) {
    return normalizeWeeklyFollowupDates({
      ...record,
      lastMendanDate: '',
      nextMendanDate: '',
      weeklyFollowupSkippedReason: '',
      weeklyExemptUntil: '',
      updatedAt: new Date().toISOString(),
    });
  }

  const nextMendanDate = addMonthsToYmd(cleanDate, 3);
  const cleanNote = note.trim();
  const prevLastDate = normalizeFlexibleDateToYmd(record.lastMendanDate) || '';
  const prevHistory = Array.isArray(record.mendanHistory) ? [...record.mendanHistory] : [];

  // Replace previous lastMendanDate entry when user edits the date (prevents stale higher dates from snapping back!)
  let workingHistory = prevHistory.filter(
    (h) => !(prevLastDate && prevLastDate !== cleanDate && h.date === prevLastDate)
  );
  // Also drop any phantom future/stale entry newer than cleanDate if user intentionally edited lastMendanDate earlier
  workingHistory = workingHistory.filter((h) => h.date <= cleanDate);

  const existingSameDateIdx = workingHistory.findIndex((h) => h.date === cleanDate);
  let nextHistory: WeeklyMendanLogEntry[];
  if (existingSameDateIdx >= 0) {
    nextHistory = workingHistory.map((h, idx) =>
      idx === existingSameDateIdx
        ? { ...h, method, note: cleanNote || h.note }
        : h
    );
  } else {
    const newEntry: WeeklyMendanLogEntry = {
      id: `mendan_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      date: cleanDate,
      method,
      note: cleanNote || undefined,
    };
    nextHistory = [newEntry, ...workingHistory];
  }
  nextHistory.sort((a, b) => b.date.localeCompare(a.date));

  const prevTimeline = Array.isArray(record.lifecycleTimeline)
    ? [...record.lifecycleTimeline]
    : [];
  const existingTlIdx = prevTimeline.findIndex(
    (ev) => ev.stage === 'mendan' && ev.date === cleanDate
  );
  const nextTlEntry: LifecycleTimelineEvent = {
    id:
      existingTlIdx >= 0
        ? prevTimeline[existingTlIdx].id
        : `tl_mendan_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    date: cleanDate,
    stage: 'mendan',
    titleJa: `定期面談記録（${method}）→ 次回予定: ${nextMendanDate}`,
    titleVi: `Ghi nhận Mendan định kỳ (${method}) → Dự kiến lần sau: ${nextMendanDate}`,
    detail: cleanNote || (existingTlIdx >= 0 ? prevTimeline[existingTlIdx].detail : undefined),
  };
  const nextTimeline =
    existingTlIdx >= 0
      ? prevTimeline.map((ev, idx) => (idx === existingTlIdx ? nextTlEntry : ev))
      : [...prevTimeline, nextTlEntry];

  // Authoritatively use the user-entered cleanDate & +3 months nextMendanDate
  const latestDate = cleanDate;
  const computedNext = nextMendanDate;

  // If the recorded Mendan date is within the current 7-day cycle, auto-defer weekly follow-up +7 days
  const daysSinceMendan = diffDaysYmd(latestDate, todayYmd);
  const shouldDeferWeekly = daysSinceMendan >= 0 && daysSinceMendan < 7;
  const deferredWeeklyNext = shouldDeferWeekly ? addDaysToYmd(latestDate, 7) : record.nextScheduledDate;
  const skipReasonText = '定期面談実施済みのため今週の週次フォローをスキップ（次回 +7日）';
  const prevLogs = Array.isArray(record.historyLogs) ? record.historyLogs : [];
  const alreadyHasSkipLog = prevLogs.some(
    (l) => l.sentDateYmd === latestDate && String(l.replySummary || '').includes('週次フォローをスキップ')
  );
  const nextLogs =
    shouldDeferWeekly && !alreadyHasSkipLog
      ? [
          {
            id: `hist_mendan_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
            sentAt: `${latestDate} (面談済)`,
            sentDateYmd: latestDate,
            topicIndex: 3 as WeeklyFollowupTopicIndex,
            topicLabel: '定期面談完了（週次スキップ）',
            replyConfirmedAt: `${latestDate} (面談済)`,
            reactionStatus:
              record.reactionStatus === 'resigning_excluded' ||
              record.reactionStatus === 'self_support_switched' ||
              record.reactionStatus === 'external_handover_excluded'
                ? 'good'
                : record.reactionStatus,
            replySummary: `✅ ${skipReasonText}`,
          },
          ...prevLogs,
        ].slice(0, 20)
      : prevLogs;

  return normalizeWeeklyFollowupDates({
    ...record,
    ...(shouldDeferWeekly
      ? {
          contactState: 'reply_confirmed' as const,
          lastContactDate: latestDate,
          nextScheduledDate: deferredWeeklyNext,
          lastSentAt: record.lastSentAt || `${latestDate} (面談済)`,
          lastReplyAt: `${latestDate} (面談済)`,
          weeklyFollowupSkippedReason: skipReasonText,
          weeklyExemptUntil: deferredWeeklyNext,
          historyLogs: nextLogs,
        }
      : {}),
    lastMendanDate: latestDate,
    nextMendanDate: computedNext,
    lastMendanMethod: method,
    lastMendanNote: cleanNote || record.lastMendanNote,
    mendanHistory: nextHistory.slice(0, 12),
    lifecycleTimeline: nextTimeline.slice(-20),
    updatedAt: new Date().toISOString(),
  });
}

export function updatePeriodicNextMendanDate(
  record: WeeklyFollowupRecord,
  newNextDateYmd: string
): WeeklyFollowupRecord {
  const cleanNext = normalizeFlexibleDateToYmd(newNextDateYmd) || '';
  return normalizeWeeklyFollowupDates({
    ...record,
    nextMendanDate: cleanNext,
    updatedAt: new Date().toISOString(),
  });
}

export function editPeriodicMendanHistoryEntry(
  record: WeeklyFollowupRecord,
  entryId: string,
  newDateYmd: string,
  newMethod: '対面' | 'オンライン',
  newNote = ''
): WeeklyFollowupRecord {
  const prevHistory = Array.isArray(record.mendanHistory) ? record.mendanHistory : [];
  const target = prevHistory.find((h) => h.id === entryId);
  if (!target) return record;

  const cleanDate = normalizeFlexibleDateToYmd(newDateYmd) || target.date;
  const cleanNote = newNote.trim();
  const nextExpected = addMonthsToYmd(cleanDate, 3);

  const nextHistory = prevHistory
    .map((h) =>
      h.id === entryId
        ? {
            ...h,
            date: cleanDate,
            method: newMethod,
            note: cleanNote || undefined,
          }
        : h
    )
    .sort((a, b) => b.date.localeCompare(a.date));

  const prevTimeline = Array.isArray(record.lifecycleTimeline)
    ? [...record.lifecycleTimeline]
    : [];
  let matchedTl = false;
  const nextTimeline = prevTimeline.map((ev) => {
    if (!matchedTl && ev.stage === 'mendan' && ev.date === target.date) {
      matchedTl = true;
      return {
        ...ev,
        date: cleanDate,
        titleJa: `定期面談完了（${newMethod}）→ 次回予定: ${nextExpected}`,
        titleVi: `Hoàn tất Mendan định kỳ (${newMethod}) → Dự kiến lần sau: ${nextExpected}`,
        detail: cleanNote || undefined,
      };
    }
    return ev;
  });

  const latest = nextHistory[0];
  const nextLastDate = latest?.date || '';
  const nextScheduled = nextLastDate ? addMonthsToYmd(nextLastDate, 3) : '';

  return normalizeWeeklyFollowupDates({
    ...record,
    lastMendanDate: nextLastDate,
    nextMendanDate: nextScheduled,
    lastMendanMethod: latest?.method || record.lastMendanMethod,
    lastMendanNote: latest?.note || '',
    mendanHistory: nextHistory.slice(0, 12),
    lifecycleTimeline: nextTimeline.slice(-20),
    updatedAt: new Date().toISOString(),
  });
}

export function deletePeriodicMendanHistoryEntry(
  record: WeeklyFollowupRecord,
  entryId: string
): WeeklyFollowupRecord {
  const prevHistory = Array.isArray(record.mendanHistory) ? record.mendanHistory : [];
  const target = prevHistory.find((h) => h.id === entryId);
  if (!target) return record;

  const nextHistory = prevHistory
    .filter((h) => h.id !== entryId)
    .sort((a, b) => b.date.localeCompare(a.date));

  const prevTimeline = Array.isArray(record.lifecycleTimeline)
    ? [...record.lifecycleTimeline]
    : [];
  let removedTl = false;
  const nextTimeline = prevTimeline.filter((ev) => {
    if (!removedTl && ev.stage === 'mendan' && ev.date === target.date) {
      removedTl = true;
      return false;
    }
    return true;
  });

  const latest = nextHistory[0];
  const nextLastDate = latest?.date || '';
  const nextScheduled = nextLastDate ? addMonthsToYmd(nextLastDate, 3) : '';

  return normalizeWeeklyFollowupDates({
    ...record,
    lastMendanDate: nextLastDate,
    nextMendanDate: nextScheduled,
    lastMendanMethod: latest?.method || undefined,
    lastMendanNote: latest?.note || '',
    mendanHistory: nextHistory.slice(0, 12),
    lifecycleTimeline: nextTimeline.slice(-20),
    updatedAt: new Date().toISOString(),
  });
}

export function deletePeriodicTimelineEvent(
  record: WeeklyFollowupRecord,
  eventId: string
): WeeklyFollowupRecord {
  const prevTimeline = Array.isArray(record.lifecycleTimeline)
    ? record.lifecycleTimeline
    : [];
  const target = prevTimeline.find((ev) => ev.id === eventId);
  if (!target) return record;

  const nextTimeline = prevTimeline.filter((ev) => ev.id !== eventId);
  return normalizeWeeklyFollowupDates({
    ...record,
    lifecycleTimeline: nextTimeline.slice(-20),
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
    joinDate: findCol((h) =>
      /入社予定日|入社日|ngàynhậpcôngty|ngàyvàocôngty|joindate|entrydate/.test(h)
    ),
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
    let joinDateRaw = '';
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
      joinDateRaw = get(colMap.joinDate);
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
    const parsedJoinDate = normalizeFlexibleDateToYmd(joinDateRaw);
    const draft: WeeklyFollowupRecord = normalizeWeeklyFollowupDates({
      id: `wf_${Date.now()}_${r}_${Math.random().toString(36).slice(2, 7)}`,
      managementCode,
      fullName,
      nationality,
      gender,
      birthDate,
      birthYear: parsedYear,
      joinDate: parsedJoinDate,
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
      if (!draft.joinDate && linked.expectedJoinDate) {
        draft.joinDate = normalizeFlexibleDateToYmd(linked.expectedJoinDate);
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
        joinDate: cur.joinDate || inc.joinDate || normalizeFlexibleDateToYmd(linked?.expectedJoinDate),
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
        lastContactDate:
          cur.contactState === 'not_contacted' && cur.updatedAt
            ? cur.lastContactDate || ''
            : cur.lastContactDate || inc.lastContactDate,
        nextScheduledDate:
          cur.contactState === 'not_contacted' && cur.updatedAt
            ? cur.nextScheduledDate || ''
            : cur.nextScheduledDate || inc.nextScheduledDate,
        lastSentAt:
          cur.contactState === 'not_contacted' && cur.updatedAt
            ? cur.lastSentAt || ''
            : cur.lastSentAt || inc.lastSentAt,
        lastReplyAt:
          cur.contactState === 'not_contacted' && cur.updatedAt
            ? cur.lastReplyAt || ''
            : cur.lastReplyAt || inc.lastReplyAt,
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
  salutation: 'Anh ơi' | 'Chị ơi' | 'Anh/chị ơi' | 'Bạn ơi' | 'Em ơi';
  targetPronoun: 'anh' | 'chị' | 'anh/chị' | 'bạn' | 'em';
  senderPronoun: 'chị' | 'em' | 'mình';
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
      const salutation =
        targetPronoun === 'anh'
          ? 'Anh ơi'
          : targetPronoun === 'chị'
          ? 'Chị ơi'
          : 'Anh/chị ơi';
      return {
        salutation,
        targetPronoun,
        senderPronoun: 'em',
        callName,
        addressedTarget: targetPronoun,
        candidateBirthYear,
        senderBirthYear: cleanSenderYear,
        ruleSummary: `${candidateBirthYear} < ${cleanSenderYear} → ${salutation} / em`,
      };
    }
    if (candidateBirthYear === cleanSenderYear) {
      return {
        salutation: 'Bạn ơi',
        targetPronoun: 'bạn',
        senderPronoun: 'mình',
        callName,
        addressedTarget: 'bạn',
        candidateBirthYear,
        senderBirthYear: cleanSenderYear,
        ruleSummary: `${candidateBirthYear} = ${cleanSenderYear} → Bạn ơi / mình`,
      };
    }
    return {
      salutation: 'Em ơi',
      targetPronoun: 'em',
      senderPronoun: 'chị',
      callName,
      addressedTarget: 'em',
      candidateBirthYear,
      senderBirthYear: cleanSenderYear,
      ruleSummary: `${candidateBirthYear} > ${cleanSenderYear} → Em ơi / chị`,
    };
  }

  return {
    salutation: 'Bạn ơi',
    targetPronoun: 'bạn',
    senderPronoun: 'mình',
    callName,
    addressedTarget: 'bạn',
    candidateBirthYear: undefined,
    senderBirthYear: cleanSenderYear,
    ruleSummary: `Chưa có năm sinh → mặc định Bạn ơi / mình`,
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
  const procType: WeeklyVisaProcedureType = record.visaProcedureType || 'koshin';
  const isHenkoOrChange = procType === 'henko' || procType === 'company_change';

  if (langCode === 'vi') {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    const target = p.targetPronoun;
    const self = p.senderPronoun;
    const politeTail = self === 'em' ? 'ạ' : 'nhé';

    if (visaAlert.stage === 'renewed_completed') {
      return `\n\nChúc mừng ${target} đã nhận được thẻ mới${
        expiryLabel ? ` (hạn đến ngày ${expiryLabel})` : ''
      } nha! Chúc ${target} tiếp tục công việc thật thuận lợi, giữ gìn sức khỏe nhé!`;
    }

    const henkoNoteVi = isHenkoOrChange
      ? procType === 'henko'
        ? `\n⚠️ Lưu ý thủ tục Henko: ${target} nhớ xin đủ giấy tờ từ công ty/nghiệp đoàn cũ (源泉徴収票・評価調書...) gửi bên ${self} sớm, và tuyệt đối CHƯA tự ý đi làm chính thức tại chỗ mới trước khi nhận được thẻ ngoại kiều mới nha!`
        : `\n⚠️ Lưu ý chuyển công ty mới: ${target} nhớ giữ cẩn thận giấy nghỉ việc/源泉徴収票 từ công ty cũ gửi bên ${self}, và chờ có thẻ ngoại kiều mới (hoặc sự xác nhận chính thức của Nyukan) rồi mới bắt đầu đi làm tại công ty mới nhé!`
      : '';

    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 Cập nhật hồ sơ Visa (申請中): Hồ sơ của ${target}${
        appliedDate ? ` (nộp ngày ${appliedDate})` : ''
      } đang chờ kết quả tại Nyukan. Khi nào có giấy báo (ハガキ) hoặc thẻ ngoại kiều mới thì ${target} chụp 2 mặt gửi lại để bên ${self} cập nhật nhé!${
        isHenkoOrChange
          ? ` Trong thời gian chờ thẻ mới tuyệt đối chưa tự ý đi làm chính thức ở công ty mới nha!`
          : ''
      }`;
    }

    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 Chuẩn bị hồ sơ Visa: ${
        expiryLabel ? `Thẻ hiện tại hạn ${expiryLabel}. ` : ''
      }${
        isHenkoOrChange
          ? `Bên ${self} đang chuẩn bị hồ sơ đổi sang tư cách Tokutei mới nên ${target} tranh thủ kiểm tra lại giấy tờ công ty/nghiệp đoàn cũ còn thiếu và gửi sớm giúp ${self} nhé!`
          : `Để kịp nộp gia hạn Visa mới, ${target} kiểm tra lại ảnh thẻ, 住民票, 課税・納税証明書 và bản chụp 2 mặt thẻ ngoại kiều gửi sớm cho ${self} nha!`
      }${henkoNoteVi}`;
    }

    if (daysLeft !== null && daysLeft < 0) {
      return `\n\n📌 Nhắc kiểm tra hạn Visa: Theo hồ sơ thì thẻ ngoại kiều hiện tại ghi hạn ${expiryLabel} (đã qua ${Math.abs(
        daysLeft
      )} ngày). Không biết ${target} đã nộp gia hạn hay cần bên ${self} hỗ trợ thủ tục tiếp theo không ${politeTail}? Nhắn lại sớm giúp ${self} nhé!${henkoNoteVi}`;
    }
    return `\n\n📌 Hỏi xác nhận làm hồ sơ Visa: Thẻ ngoại kiều sắp hết hạn ngày ${
      expiryLabel || '(cần kiểm tra)'
    }${
      daysLeft !== null ? ` (còn ${daysLeft} ngày)` : ''
    }. Không biết tới đây ${target} muốn tiếp tục làm việc để bên ${self} chuẩn bị hồ sơ ${
      isHenkoOrChange ? 'chuyển đổi tư cách / chuyển công ty' : 'gia hạn Visa mới'
    } luôn không ${politeTail}? Báo lại sớm cho ${self} nha!${henkoNoteVi}`;
  }

  if (langCode === 'en') {
    const workCautionEn = isHenkoOrChange
      ? ' Note: Do NOT start official work at the new workplace until your new Residence Card is issued, and please collect your handover documents from your previous company/union.'
      : '';
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\nCongratulations on receiving your new Residence Card${
        expiryLabel ? ` (valid until ${expiryLabel})` : ''
      }! Wishing you continued success and good health!`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 Visa status check (申請中): Since your application${
        appliedDate ? ` (submitted ${appliedDate})` : ''
      } is under review, please send us photos as soon as you receive the Immigration postcard (ハガキ) or new card.${workCautionEn}`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 Visa documents: Please check any missing documents${
        expiryLabel ? ` (current expiry: ${expiryLabel})` : ''
      } and send them to us soon.${workCautionEn}`;
    }
    return `\n\n📌 Visa renewal check: Your Residence Card expires on ${
      expiryLabel || 'soon'
    }${
      daysLeft !== null && daysLeft >= 0 ? ` (in ${daysLeft} days)` : ''
    }. Please confirm if you would like to continue so we can prepare your application.${workCautionEn}`;
  }

  if (langCode === 'id') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\nSelamat atas terbitnya Residence Card baru Anda${
        expiryLabel ? ` (berlaku hingga ${expiryLabel})` : ''
      }! Semoga pekerjaan Anda semakin lancar dan sehat selalu!`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 Cek progres visa (申請中): Mohon kabari dan kirimkan foto jika kartu pemberitahuan (ハガキ) atau kartu baru sudah tiba ya.`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 Persiapan dokumen visa: Mohon lengkapi dan kirimkan dokumen yang masih kurang${
        expiryLabel ? ` (masa berlaku saat ini: ${expiryLabel})` : ''
      } ya.`;
    }
    return `\n\n📌 Konfirmasi perpanjangan visa: Residence Card Anda akan berakhir pada ${
      expiryLabel || 'waktu dekat'
    }${
      daysLeft !== null && daysLeft >= 0 ? ` (${daysLeft} hari lagi)` : ''
    }. Apakah Anda berencana lanjut bekerja agar kami siapkan prosedur visa? Mohon kabari segera ya!`;
  }

  if (langCode === 'ne') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\nतपाईंको नयाँ भिसा कार्ड प्राप्त भएकोमा हार्दिक बधाई छ${
        expiryLabel ? ` (नयाँ म्याद: ${expiryLabel})` : ''
      }!`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 जानकारी (申請中): नतिजाको पत्र (ハガキ) वा नयाँ कार्ड आएपछि फोटो पठाइदिनुहोला।`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 कागजात तयारी: भिसा प्रक्रियाका लागि बाँकी रहेका कागजातहरू समयमै पठाइदिनुहोला।`;
    }
    return `\n\n📌 भिसा नवीकरण इच्छा पुष्टिकरण: कार्डको म्याद ${
      expiryLabel || 'छिट्टै'
    } सकिँदैछ। काम निरन्तर गर्ने इच्छा भए कृपया छिट्टै खबर गर्नुहोला।`;
  }

  if (langCode === 'my') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\nကတ်အသစ်ရရှိသွားသည့်အတွက် ဂုဏ်ယူပါသည်${
        expiryLabel ? ` (သက်တမ်းအသစ်: ${expiryLabel})` : ''
      }။`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 သတိပေးချက် (申請中): ရလဒ်စာ (ハガキ) သို့မဟုတ် ကတ်အသစ်ရရှိပါက ဓာတ်ပုံပို့ပေးပါနော်။`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 စာရွက်စာတမ်း ပြင်ဆင်ခြင်း: လိုအပ်သော စာရွက်စာတမ်းများကို အမြန်ပို့ပေးပါနော်။`;
    }
    return `\n\n📌 ဗီဇာသက်တမ်းတိုး ဆန္ဒမေးမြန်းခြင်း: ကတ်သက်တမ်း (${
      expiryLabel || 'မကြာမီ'
    }) ကုန်ဆုံးတော့မည်ဖြစ်ပါသဖြင့် ဆက်လက်လုပ်ကိုင်လိုပါက အမြန်အကြောင်းပြန်ပေးပါနော်။`;
  }

  if (langCode === 'zh') {
    if (visaAlert.stage === 'renewed_completed') {
      return `\n\n恭喜您顺利拿到新在留卡${
        expiryLabel ? `（有效期至 ${expiryLabel}）` : ''
      }！祝您工作顺利、身体健康！`;
    }
    if (visaAlert.stage === 'nyukan_applying') {
      return `\n\n📌 签证进度确认（申請中）：收到结果明信片（ハガキ）或新在留卡后请第一时间拍照发给我们。`;
    }
    if (visaAlert.stage === 'preparing_docs') {
      return `\n\n📌 签证材料准备：请尽快补齐所需材料发给我们。`;
    }
    return `\n\n📌 签证更新确认：您的在留卡将于 ${
      expiryLabel || '近期'
    } 到期${
      daysLeft !== null && daysLeft >= 0 ? `（剩余${daysLeft}天）` : ''
    }。请尽早告知您是否继续工作并办理签证手续！`;
  }

  // Japanese ('jp')
  const henkoNoteJp = isHenkoOrChange
    ? '\n※ 在留資格変更・転職の場合、新しい在留カード交付（許可）前は新職場での就労不可となります。前職・監理団体からの書類回収もお早めにご協力ください。'
    : '';
  if (visaAlert.stage === 'renewed_completed') {
    return `\n\n新しい在留カードの受領おめでとうございます！${
      expiryLabel ? `（有効期限: ${expiryLabel}）` : ''
    }引き続き体調に気をつけて頑張ってください！`;
  }
  if (visaAlert.stage === 'nyukan_applying') {
    return `\n\n📌 ビザ申請状況（申請中）：結果通知のはがき（ハガキ）や新カードが届きましたら両面のお写真をお送りください。${henkoNoteJp}`;
  }
  if (visaAlert.stage === 'preparing_docs') {
    return `\n\n📌 ビザ書類準備：未提出の必要書類がありましたらお早めにお送りください。${henkoNoteJp}`;
  }
  return `\n\n📌 ビザ手続き意向確認：在留期限（${expiryLabel || '要確認'}${
    daysLeft !== null && daysLeft >= 0 ? `・残り${daysLeft}日` : ''
  }）が近づいております。継続・手続き希望についてお早めにご返信ください。${henkoNoteJp}`;
}

function buildMendanBookingSuffix(
  record: WeeklyFollowupRecord,
  langCode: NyukanBilingualLang | 'jp',
  senderBirthYear: number,
  bookingUrl: string
): string {
  const cleanUrl = (bookingUrl || DEFAULT_WEEKLY_MENDAN_BOOKING_URL).trim();
  if (!cleanUrl) return '';

  if (langCode === 'vi') {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    return `\n\n🗓️ Sắp tới đến lịch Mendan định kỳ (hỏi thăm cuộc sống & công việc), ${p.targetPronoun} chọn khung giờ phù hợp để đặt lịch hẹn với ${p.senderPronoun} qua link này nha: ${cleanUrl}`;
  }
  if (langCode === 'my') {
    return `\n\n🗓️ ပုံမှန် မေးမြန်းဆွေးနွေးမှု (面談) အတွက် အဆင်ပြေသည့် အချိန်ကို အောက်ပါလင့်ခ်မှတစ်ဆင့် ကြိုတင်စာရင်းသွင်းပေးပါနော်:\n${cleanUrl}`;
  }
  if (langCode === 'ne') {
    return `\n\n🗓️ नियमित परामर्श (面談) को समय तय गर्न कृपया तलको लिङ्कबाट आफूलाई पायक पर्ने समय छान्नुहोस्:\n${cleanUrl}`;
  }
  if (langCode === 'id') {
    return `\n\n🗓️ Untuk jadwal mendan rutin (面談), silakan pilih waktu yang sesuai melalui link kalender berikut ya:\n${cleanUrl}`;
  }
  if (langCode === 'zh') {
    return `\n\n🗓️ 关于定期面谈（面談）的预约，请通过以下日历链接选择您方便的时间：\n${cleanUrl}`;
  }
  if (langCode === 'en') {
    return `\n\n🗓️ For your periodic check-in meeting (面談), please book a convenient time slot via this link:\n${cleanUrl}`;
  }
  return `\n\n🗓️ 定期面談（生活・お仕事フォロー）のご予約は、以下のカレンダーリンクからご都合の良い日時をお選びください：\n${cleanUrl}`;
}

export function buildWeeklyCheckinMessage(
  record: WeeklyFollowupRecord,
  topicIndex: WeeklyFollowupTopicIndex,
  langCode: NyukanBilingualLang | 'jp',
  senderBirthYear = DEFAULT_WEEKLY_SENDER_BIRTH_YEAR,
  linkedCandidate?: Pick<Candidate, 'visaExpiry' | 'visaStatus'>,
  todayYmd = getJstTodayYmd(),
  bookingUrl = DEFAULT_WEEKLY_MENDAN_BOOKING_URL
): string {
  // Topic 5: Bilingual (Japanese + Vietnamese) 年末調整・扶養控除案内
  if (topicIndex === 4) {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    const target = p.targetPronoun;
    const self = p.senderPronoun;
    return [
      `【年末調整・扶養控除のご案内 / THÔNG BÁO NỘP GIẤY TỜ MIỄN GIẢM THUẾ CUỐI NĂM (年末調整)】`,
      ``,
      `${p.salutation}, sắp tới đợt làm thủ tục giảm thuế cuối năm (年末調整) rồi ạ. Nếu ${target} có gửi tiền phụng dưỡng người thân ở quê thì chuẩn bị hồ sơ gửi lại cho công ty trước ngày 30/10 nhé:`,
      `① Điều kiện độ tuổi & mức chuyển tiền (扶養親族の要件):`,
      `・Người phụ thuộc 16〜30 tuổi hoặc từ 70 tuổi trở lên: Không yêu cầu mức gửi tối thiểu（16〜30歳未満・70歳以上：送金額の下限要件なし）.`,
      `・Người phụ thuộc 30〜70 tuổi: Cần chứng minh đã gửi từ 38 man Yên trở lên/người/năm（30〜70歳未満：年間38万円以上の送金証明が必須）.`,
      `② Giấy tờ cần chuẩn bị（必要書類）: Giấy chứng nhận chuyển tiền ngân hàng/app có ghi rõ tên người nhận (送金証明書) + Giấy tờ chứng minh quan hệ gia đình (Giấy khai sinh / Đăng ký kết hôn / Sổ hộ khẩu dịch tiếng Nhật).`,
      `⏰ Hạn nộp dự kiến: trước ngày 30/10（提出期限：10月30日まで）. Có gì chưa rõ ${target} nhắn để ${self} hướng dẫn chi tiết nha!`,
    ].join('\n');
  }

  const name = record.fullName || record.fbName || 'bạn';
  const workplace = record.workplaceName || record.companyName || '';
  const placeSuffixJp = workplace ? `（${workplace}）` : '';

  let baseMsg = '';

  if (langCode === 'vi') {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    const sal = p.salutation;
    const target = p.targetPronoun;
    const self = p.senderPronoun;

    switch (topicIndex) {
      case 0:
        baseMsg = `${sal}, dạo này đi làm có mệt không? Thời tiết đang thay đổi nên nhớ ăn uống đầy đủ giữ gìn sức khỏe nha. Có gì cần hỗ trợ cứ nhắn cho ${self} bất cứ lúc nào nhé!`;
        break;
      case 1:
        baseMsg = `${sal}, dạo này công việc ở chỗ làm quen tay hết chưa? Mọi người ở đó đối xử với ${target} tốt chứ? Có khó khăn gì cứ chia sẻ với ${self} nha!`;
        break;
      case 2:
        baseMsg = `${sal}, tháng này ca làm của ${target} đều chứ, bảng lương nhận được có vấn đề gì thắc mắc không? Cần kiểm tra lại chỗ nào thì nhắn ${self} xem cho nhé!`;
        break;
      case 3:
      default:
        baseMsg = `${sal}, dạo này sinh hoạt ở nhà ổn cả chứ, đồ đạc điện nước có bị hỏng hóc gì không? Có gì bất tiện cứ báo ${self} để bên ${self} hỗ trợ nha!`;
        break;
    }
  } else if (langCode === 'my') {
    switch (topicIndex) {
      case 0:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဒီအပတ်မှာ အလုပ်နဲ့ ကျန်းမာရေး အခြေအနေ ဘယ်လိုရှိပါသလဲ။ ရာသီဥတု အပြောင်းအလဲရှိလို့ ကျန်းမာရေး ဂရုစိုက်ပါနော်။ အခက်အခဲရှိရင် အချိန်မရွေး ဆက်သွယ်နိုင်ပါတယ်။`;
        break;
      case 1:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဒီအပတ် အလုပ်ခွင်မှာ အဆင်ပြေပါသလား။ မန်နေဂျာနဲ့ လုပ်ဖော်ကိုင်ဖက်တွေနဲ့ ဆက်ဆံရေးရော ဘယ်လိုရှိပါသလဲ။ တစ်ခုခု အကူအညီလိုရင် ပြောပြပေးပါနော်။`;
        break;
      case 2:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဒီလ အလုပ်ချိန် (Shift) နဲ့ လစာပိုင်း အခြေအနေ အားလုံး အဆင်ပြေပါသလား။ မေးမြန်းချင်တာရှိရင် စာပို့နိုင်ပါတယ်။`;
        break;
      case 3:
      default:
        baseMsg = `မင်္ဂလာပါ ${name}။ ဂျပန်မှာ နေထိုင်စားသောက်မှု အဆင်ပြေပါသလား။ ပုံမှန် မေးမြန်းဆွေးနွေးမှု (面談) အတွက် သိလိုတာရှိရင် ဆက်သွယ်ပေးပါနော်။`;
        break;
    }
  } else if (langCode === 'ne') {
    switch (topicIndex) {
      case 0:
        baseMsg = `नमस्ते ${name} जी! यो हप्ता तपाईंको स्वास्थ्य र काम कस्तो चलिरहेको छ? मौसम परिवर्तन भइरहेकाले स्वास्थ्यको ख्याल राख्नुहोला। कुनै सहयोग चाहिएमा जतिबेला पनि म्यासेज गर्नुहोला।`;
        break;
      case 1:
        baseMsg = `नमस्ते ${name} जी! काममा सब ठीक छ नि? म्यानेजर र सहकर्मीहरूसँगको व्यवहार कस्तो छ? केही कठिनाइ भए बताउनुहोला।`;
        break;
      case 2:
        baseMsg = `नमस्ते ${name} जी! यो महिना कामको सिफ्ट (Shift) र तलब सम्बन्धी सबै ठीक छ नि? कुनै जिज्ञासा भए म्यासेज गर्नुहोला।`;
        break;
      case 3:
      default:
        baseMsg = `नमस्ते ${name} जी! दैनिक जीवन र बसाइँ कस्तो चलिरहेको छ? कोठा वा उपकरणमा कुनै समस्या भए खबर गर्नुहोला।`;
        break;
    }
  } else if (langCode === 'id') {
    switch (topicIndex) {
      case 0:
        baseMsg = `Halo! Bagaimana kabar kesehatan dan pekerjaan minggu ini? Jangan lupa makan teratur dan jaga kesehatan ya. Kalau butuh bantuan, silakan hubungi kami kapan saja.`;
        break;
      case 1:
        baseMsg = `Halo, bagaimana situasi kerja minggu ini? Apakah sudah terbiasa dan rekan kerja di sana baik? Jika ada kendala, beri tahu kami ya.`;
        break;
      case 2:
        baseMsg = `Halo! Bulan ini jadwal shift dan slip gaji aman semua? Kalau ada pertanyaan mengenai jam kerja atau gaji, kabari kami ya.`;
        break;
      case 3:
      default:
        baseMsg = `Halo, bagaimana kehidupan sehari-hari di rumah/asrama? Ada barang atau fasilitas listrik/air yang rusak tidak? Kabari kami jika butuh bantuan ya.`;
        break;
    }
  } else if (langCode === 'zh') {
    switch (topicIndex) {
      case 0:
        baseMsg = `${name} 你好！这周工作累不累？最近天气变化大，记得按时吃饭注意身体哦。有什么需要帮忙随时发消息给我们！`;
        break;
      case 1:
        baseMsg = `${name} 你好！这周工作上手顺利吗？和店长、同事相处得怎么样？有任何困扰请随时告诉我们。`;
        break;
      case 2:
        baseMsg = `${name} 你好！这个月排班和工资单都正常吗？如果有疑问欢迎随时发消息确认。`;
        break;
      case 3:
      default:
        baseMsg = `${name} 你好！最近宿舍生活还顺利吗？家电水电有没有需要维修的地方？有不便随时联系我们。`;
        break;
    }
  } else if (langCode === 'en') {
    switch (topicIndex) {
      case 0:
        baseMsg = `Hi! How are your health and work going this week? Please eat well and take care of yourself, and feel free to message us anytime if you need support.`;
        break;
      case 1:
        baseMsg = `Hi, how is work going lately? Are your manager and coworkers treating you well? Let us know anytime if anything comes up!`;
        break;
      case 2:
        baseMsg = `Hi! Are your work shifts and payslip going smoothly this month? Please message us if anything looks unclear.`;
        break;
      case 3:
      default:
        baseMsg = `Hi, how is daily life at home/dormitory lately? Are electricity, water, and appliances all working fine? Let us know if you need any help!`;
        break;
    }
  } else {
    switch (topicIndex) {
      case 0:
        baseMsg = `${name}さん、こんにちは！今週の体調やお仕事${placeSuffixJp}はいかがでしょうか？季節の変わり目ですので体調に気をつけてくださいね。困ったことがあればいつでも連絡してください。`;
        break;
      case 1:
        baseMsg = `${name}さん、お疲れ様です！今週の職場${placeSuffixJp}や業務は順調ですか？職場の皆さんとの関係で気になることがあれば遠慮なく教えてくださいね。`;
        break;
      case 2:
        baseMsg = `${name}さん、こんにちは！今月のシフト状況やお給料の件は問題ありませんか？給与明細など確認したいことがあればいつでもご連絡ください。`;
        break;
      case 3:
      default:
        baseMsg = `${name}さん、お疲れ様です！ご自宅の生活や設備はお変わりないですか？水回りや家電の不具合など困りごとがあればいつでもお知らせください。`;
        break;
    }
  }

  const mendanSchedule = assessWeeklyMendanSchedule(record, todayYmd);
  const shouldIncludeBookingLink = topicIndex === 3 || mendanSchedule.isDueSoonOrOverdue;
  const mendanBookingSuffix = shouldIncludeBookingLink
    ? buildMendanBookingSuffix(record, langCode, senderBirthYear, bookingUrl)
    : '';

  const visaAlert = assessWeeklyVisaRenewalAlert(record, linkedCandidate, todayYmd);
  const visaSuffix = buildVisaRenewalReminderSuffix(record, langCode, senderBirthYear, visaAlert);
  return `${baseMsg}${mendanBookingSuffix}${visaSuffix}`;
}

export function upsertCandidateIntoWeeklyFollowups(
  candidate: Candidate,
  existingRecords: WeeklyFollowupRecord[],
  todayYmd = getJstTodayYmd()
): {
  records: WeeklyFollowupRecord[];
  record: WeeklyFollowupRecord;
  mergedExisting: boolean;
} {
  const candCard = sanitizeResidenceCardNumber(candidate.residenceCardNumber);
  const candNameKey = normalizePersonNameKey(candidate.name || candidate.fbName);
  const birthDateYmd = normalizeFlexibleDateToYmd(candidate.birthDate) || '';
  const birthYear = parseBirthYearFromFlexibleInput(undefined, birthDateYmd);

  const matchIdx = existingRecords.findIndex((rec) => {
    if (rec.linkedCandidateId && rec.linkedCandidateId === candidate.id) return true;
    const recCard = sanitizeResidenceCardNumber(rec.residenceCardNumber);
    if (candCard && recCard && candCard === recCard) return true;
    const recNameKey = normalizePersonNameKey(rec.fullName);
    if (candNameKey && recNameKey && candNameKey === recNameKey) return true;
    return false;
  });

  const timelineEvent: LifecycleTimelineEvent = {
    id: `tl_wf_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    date: todayYmd,
    stage: 'weekly_support',
    titleJa: '支援中特定技能一覧へ連携（内定応諾）',
    titleVi: 'Chuyển sang Danh sách Tokutei đang shien (Naitei)',
    detail: candidate.naiteiCompany || candidate.proposedCompany || undefined,
  };

  if (matchIdx >= 0) {
    const cur = normalizeWeeklyFollowupDates(existingRecords[matchIdx]);
    const effJoinYmd = cur.joinDate || normalizeFlexibleDateToYmd(candidate.expectedJoinDate) || '';
    const defaultNextMendan = addMonthsToYmd(effJoinYmd || todayYmd, 3);
    const updated = normalizeWeeklyFollowupDates({
      ...cur,
      linkedCandidateId: cur.linkedCandidateId || candidate.id,
      nationality: cur.nationality || (candidate.nationality ? normalizeResignationNationality(candidate.nationality) : ''),
      gender: cur.gender || candidate.gender || '',
      birthDate: cur.birthDate || birthDateYmd,
      birthYear: cur.birthYear || birthYear,
      joinDate: effJoinYmd,
      nextMendanDate: cur.nextMendanDate || defaultNextMendan,
      residenceCardNumber: cur.residenceCardNumber || candCard,
      visaStatus: cur.visaStatus || candidate.visaStatus || '特定技能1号',
      visaExpiry: cur.visaExpiry || normalizeFlexibleDateToYmd(candidate.visaExpiry) || '',
      companyName: candidate.naiteiCompany || candidate.proposedCompany || cur.companyName || '',
      industry: cur.industry || candidate.desiredIndustry || '',
      phone: cur.phone || candidate.phone || '',
      fbName: cur.fbName || candidate.fbName || '',
      address: cur.address || candidate.address || '',
      reactionStatus:
        cur.reactionStatus === 'resigning_excluded' ||
        cur.reactionStatus === 'external_handover_excluded'
          ? 'good'
          : cur.reactionStatus,
      supportManagementType: 'self_managed',
      lifecycleTimeline: [...(cur.lifecycleTimeline || candidate.lifecycleTimeline || []), timelineEvent].slice(-20),
      updatedAt: new Date().toISOString(),
    });
    const nextList = [...existingRecords];
    nextList[matchIdx] = updated;
    return { records: nextList, record: updated, mergedExisting: true };
  }

  const createdJoinYmd = normalizeFlexibleDateToYmd(candidate.expectedJoinDate) || '';
  const initialNextMendan = addMonthsToYmd(createdJoinYmd || todayYmd, 3);
  const created = normalizeWeeklyFollowupDates({
    id: `wf_cand_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    fullName: candidate.name || candidate.fbName || 'Chưa rõ tên',
    nationality: candidate.nationality ? normalizeResignationNationality(candidate.nationality) : '',
    gender: candidate.gender || '',
    birthDate: birthDateYmd,
    birthYear,
    joinDate: createdJoinYmd,
    nextMendanDate: initialNextMendan,
    address: candidate.address || '',
    residenceCardNumber: candCard,
    visaStatus: candidate.visaStatus || '特定技能1号',
    visaExpiry: normalizeFlexibleDateToYmd(candidate.visaExpiry) || '',
    visaProcedureType: /技能実習|留学|特定活動/.test(String(candidate.visaStatus || ''))
      ? 'henko'
      : 'koshin',
    companyName: candidate.naiteiCompany || candidate.proposedCompany || '',
    industry: candidate.desiredIndustry || '',
    phone: candidate.phone || '',
    fbName: candidate.fbName || '',
    weekdaySchedule: '火曜',
    contactState: 'not_contacted',
    topicIndex: 0,
    reactionStatus: 'good',
    supportManagementType: 'self_managed',
    linkedCandidateId: candidate.id,
    lifecycleTimeline: [...(candidate.lifecycleTimeline || []), timelineEvent].slice(-20),
    memo: candidate.expectedJoinDate ? `入社予定: ${candidate.expectedJoinDate}` : '',
    updatedAt: new Date().toISOString(),
  });

  return {
    records: [created, ...existingRecords],
    record: created,
    mergedExisting: false,
  };
}

export interface WeeklyTransferToResignationOptions {
  lastWorkDate?: string;
  paidLeaveDays?: number;
  dormitoryMoveOutDate?: string;
  turnoverReasonCategory?: ResignationTurnoverReasonCategory;
  notes?: string;
}

export function convertWeeklyFollowupToResignation(
  record: WeeklyFollowupRecord,
  resignationDate: string,
  options?: WeeklyTransferToResignationOptions
): ResignationRecord {
  const cleanResigDate = normalizeFlexibleDateToYmd(resignationDate) || getJstTodayYmd();
  const cleanLastWorkDate = normalizeFlexibleDateToYmd(options?.lastWorkDate) || '';
  const cleanDormMoveOutDate = normalizeFlexibleDateToYmd(options?.dormitoryMoveOutDate) || '';
  const paidLeaveDays =
    typeof options?.paidLeaveDays === 'number' && Number.isFinite(options.paidLeaveDays)
      ? Math.max(0, Math.round(options.paidLeaveDays))
      : undefined;
  const paperworkDeadline = subtractDaysFromYmd(cleanResigDate, 3);
  const legal14DayDeadline = addDaysToYmd(cleanResigDate, 14);
  const nationality = record.nationality
    ? normalizeResignationNationality(record.nationality)
    : '国籍不明';

  const cleanJoinDate = normalizeFlexibleDateToYmd(record.joinDate) || '';
  const tenureMonths = calculateTenureMonthsBetweenYmd(
    cleanJoinDate,
    cleanLastWorkDate || cleanResigDate
  );

  const noteParts = [
    record.workplaceName ? `配属店舗: ${record.workplaceName}` : '',
    cleanJoinDate ? `入社日: ${cleanJoinDate}` : '',
    tenureMonths !== undefined ? `勤続月数: ${tenureMonths}ヶ月` : '',
    cleanLastWorkDate ? `最終出社日: ${cleanLastWorkDate}` : '',
    paidLeaveDays !== undefined ? `有給休暇消化: ${paidLeaveDays}日` : '',
    cleanDormMoveOutDate ? `寮退去日: ${cleanDormMoveOutDate}` : '',
    `支援中一覧より退職移行 (第3-1号 入管届出法定期限14日以内: ${legal14DayDeadline})`,
    options?.notes ? `補足: ${options.notes}` : '',
    record.memo ? `フォローメモ: ${record.memo}` : '',
  ].filter(Boolean);

  const resigEvent: LifecycleTimelineEvent = {
    id: `tl_resig_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    date: cleanResigDate,
    stage: 'resignation',
    titleJa: `退職手続き移行（最終出社 ${cleanLastWorkDate || cleanResigDate} → 正式退職 ${cleanResigDate}）`,
    titleVi: `Chuyển sang thủ tục nghỉ việc (Làm cuối ${cleanLastWorkDate || cleanResigDate} → Nghỉ chính thức ${cleanResigDate})`,
    detail: record.companyName || undefined,
  };

  return {
    id: record.transferredResignationId || `resig_wf_${record.id}`,
    managementCode: record.managementCode || '',
    fullName: record.fullName,
    nationality,
    previousCompany: record.companyName || '',
    birthDate: record.birthDate || '',
    joinDate: cleanJoinDate || undefined,
    lastWorkDate: cleanLastWorkDate || undefined,
    tenureMonths,
    paidLeaveDays,
    resignationDate: cleanResigDate,
    dormitoryMoveOutDate: cleanDormMoveOutDate || undefined,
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
    turnoverReasonCategory: options?.turnoverReasonCategory,
    exitDocsChecklist: {
      gensen: false,
      rishokuhyo: false,
      shakaihoken_loss: false,
      final_payslip: false,
    },
    lifecycleTimeline: [...(record.lifecycleTimeline || []), resigEvent].slice(-20),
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
    candidateNativeMsg = `${selfPrefix} ${p.targetPronoun}, bên ${p.senderPronoun} xác nhận lịch nghỉ việc chính thức vào ngày ${cleanResigDate} ${polite}. Để kịp làm thủ tục báo cáo Nyukan đúng hạn (trong vòng 14 ngày kể từ ngày nghỉ: hạn chót ${legal14DayDeadline}), ${p.targetPronoun} nhớ giữ lại thẻ ngoại kiều rõ 2 mặt và báo giúp bên ${p.senderPronoun} nếu chuyển chỗ ở hoặc cần tìm việc mới nhé!`;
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
      入社日: r.joinDate || '',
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
    { wch: 13 }, // 入社日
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
      r.reactionStatus !== 'self_support_switched' &&
      r.reactionStatus !== 'external_handover_excluded' &&
      r.supportManagementType !== 'external_handover'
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

