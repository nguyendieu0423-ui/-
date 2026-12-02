import * as XLSX from 'xlsx';
import type {
  Candidate,
  NyukanBilingualLang,
  ResignationRecord,
  WeeklyFollowupReaction,
  WeeklyFollowupRecord,
  WeeklyFollowupWeekday,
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

export function normalizeWeeklyWeekday(raw?: unknown): WeeklyFollowupWeekday {
  const s = String(raw || '').trim().toLowerCase();
  if (!s) return '未設定';
  if (/火|tue|tuesday|thứ\s*3|thu\s*3/.test(s)) return '火曜';
  if (/水|wed|wednesday|thứ\s*4|thu\s*4/.test(s)) return '水曜';
  if (/木|thu(?!\s*[356])|thursday|thứ\s*5|thu\s*5/.test(s)) return '木曜';
  if (/金|fri|friday|thứ\s*6|thu\s*6/.test(s)) return '金曜';
  return '未設定';
}

export function normalizeWeeklyFollowupDates(
  record: WeeklyFollowupRecord
): WeeklyFollowupRecord {
  const lastContactDate = normalizeFlexibleDateToYmd(record.lastContactDate) || '';
  const explicitNext = normalizeFlexibleDateToYmd(record.nextScheduledDate) || '';
  const nextScheduledDate = lastContactDate ? addDaysToYmd(lastContactDate, 7) : explicitNext;
  const birthDate = normalizeFlexibleDateToYmd(record.birthDate) || record.birthDate || '';
  const visaExpiry = normalizeFlexibleDateToYmd(record.visaExpiry) || record.visaExpiry || '';
  const residenceCardNumber =
    sanitizeResidenceCardNumber(record.residenceCardNumber) || record.residenceCardNumber || '';
  const rawTopic = Number(record.topicIndex);
  const topicIndex = (
    rawTopic === 0 || rawTopic === 1 || rawTopic === 2 || rawTopic === 3 ? rawTopic : 0
  ) as 0 | 1 | 2 | 3;

  return {
    ...record,
    nationality: record.nationality ? normalizeResignationNationality(record.nationality) : '',
    birthDate,
    visaExpiry,
    residenceCardNumber,
    weekdaySchedule: normalizeWeeklyWeekday(record.weekdaySchedule),
    lastContactDate,
    nextScheduledDate,
    topicIndex,
    reactionStatus: record.reactionStatus || 'good',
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
  kind: 'excluded' | 'overdue_or_today' | 'upcoming' | 'done_this_week';
  daysUntilNext: number | null;
  overdueDays: number;
  sortPriority: number;
  badgeJa: string;
  badgeVi: string;
  tone: 'slate' | 'rose' | 'amber' | 'emerald';
}

export function computeWeeklyFollowupScheduleStatus(
  record: WeeklyFollowupRecord,
  todayYmd = getJstTodayYmd()
): WeeklyFollowupScheduleAssessment {
  if (record.reactionStatus === 'resigning_excluded') {
    return {
      kind: 'excluded',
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

  if (!lastYmd || !nextYmd) {
    return {
      kind: 'overdue_or_today',
      daysUntilNext: 0,
      overdueDays: 0,
      sortPriority: 1,
      badgeJa: '🔴 未連絡（今週要フォロー）',
      badgeVi: '🔴 Chưa hỏi thăm (Cần liên hệ)',
      tone: 'rose',
    };
  }

  const daysUntilNext = diffDaysYmd(todayYmd, nextYmd);
  if (daysUntilNext <= 0) {
    const overdueDays = Math.abs(daysUntilNext);
    return {
      kind: 'overdue_or_today',
      daysUntilNext,
      overdueDays,
      sortPriority: overdueDays > 0 ? 0 : 1,
      badgeJa:
        overdueDays > 0 ? `🔴 期限超過 (+${overdueDays}日)` : '🔴 本日連絡予定',
      badgeVi:
        overdueDays > 0 ? `🔴 Quá hạn +${overdueDays} ngày` : '🔴 Hôm nay cần hỏi thăm',
      tone: 'rose',
    };
  }

  if (daysUntilNext <= 3) {
    return {
      kind: 'upcoming',
      daysUntilNext,
      overdueDays: 0,
      sortPriority: 2,
      badgeJa: `🟡 あと${daysUntilNext}日`,
      badgeVi: `🟡 Còn ${daysUntilNext} ngày`,
      tone: 'amber',
    };
  }

  return {
    kind: 'done_this_week',
    daysUntilNext,
    overdueDays: 0,
    sortPriority: 3,
    badgeJa: `🟢 今週完了済（次回あと${daysUntilNext}日）`,
    badgeVi: `🟢 Đã xong tuần này (lần tới còn ${daysUntilNext} ngày)`,
    tone: 'emerald',
  };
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

export function buildWeeklyFollowupRecordsFromMatrix(
  matrix: string[][],
  candidates: Candidate[] = []
): WeeklyFollowupRecord[] {
  if (!matrix || matrix.length === 0) return [];

  let headerIdx = -1;
  for (let r = 0; r < Math.min(matrix.length, 15); r += 1) {
    const normalizedCells = matrix[r].map(normalizeHeaderToken);
    const hasName = normalizedCells.some((c) =>
      /^(氏名|名前|フルネーム|fullname|name|họtên|ten|氏名（英語）)$/.test(c) ||
      (c.includes('氏名') && !c.includes('会社'))
    );
    const hasSupportCol = normalizedCells.some((c) =>
      /管理番号|企業|会社|店舗|曜日|連絡日|在留|fb|facebook|国籍/.test(c)
    );
    if (hasName && hasSupportCol) {
      headerIdx = r;
      break;
    }
  }

  // Fallback header search if only Name column appears cleanly
  if (headerIdx < 0) {
    for (let r = 0; r < Math.min(matrix.length, 10); r += 1) {
      if (matrix[r].some((cell) => normalizeHeaderToken(cell).includes('氏名'))) {
        headerIdx = r;
        break;
      }
    }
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
    managementCode: findCol((h) => /管理番号|id|no\.?|番号/.test(h) && !/カード|電話/.test(h)),
    fullName: findCol((h) => /^(氏名|名前|フルネーム|fullname|name|họtên)$/.test(h) || (h.includes('氏名') && !h.includes('会社'))),
    nationality: findCol((h) => /国籍|quốctịch|nationality|国/.test(h)),
    gender: findCol((h) => /性別|giớitính|gender/.test(h)),
    birthDate: findCol((h) => /生年月日|ngàysinh|dob|birth/.test(h)),
    companyName: findCol((h) => /企業名|会社名|受入企業|受入機関|所属企業|勤務先会社|company/.test(h)),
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

    const draft: WeeklyFollowupRecord = normalizeWeeklyFollowupDates({
      id: `wf_${Date.now()}_${r}_${Math.random().toString(36).slice(2, 7)}`,
      managementCode,
      fullName,
      nationality,
      gender,
      birthDate,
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
      lastContactDate: normalizeFlexibleDateToYmd(lastContactRaw),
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
      if (!draft.phone && linked.phone) draft.phone = linked.phone;
      if (!draft.fbName && linked.fbName) draft.fbName = linked.fbName;
      if (!draft.industry && linked.desiredIndustry) draft.industry = linked.desiredIndustry;
      if (!draft.birthDate && linked.birthDate) {
        draft.birthDate = normalizeFlexibleDateToYmd(linked.birthDate);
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

export async function parseWeeklyFollowupSpreadsheetFile(
  file: File,
  candidates: Candidate[] = []
): Promise<WeeklyFollowupRecord[]> {
  if (/\.csv$/i.test(file.name)) {
    const text = await file.text();
    const matrix = parseWeeklyFollowupCsvOrTsv(text);
    return buildWeeklyFollowupRecordsFromMatrix(matrix, candidates);
  }

  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  let bestRecords: WeeklyFollowupRecord[] = [];
  for (const sheetName of wb.SheetNames) {
    const sheet = wb.Sheets[sheetName];
    if (!sheet) continue;
    const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: false,
    });
    const matrix = rawMatrix.map((row) =>
      Array.isArray(row) ? row.map((cell) => String(cell ?? '').trim()) : []
    );
    const parsed = buildWeeklyFollowupRecordsFromMatrix(matrix, candidates);
    if (parsed.length > bestRecords.length) {
      bestRecords = parsed;
    }
  }
  return bestRecords;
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
        lastContactDate: cur.lastContactDate || inc.lastContactDate,
        nextScheduledDate: cur.nextScheduledDate || inc.nextScheduledDate,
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

export function buildWeeklyCheckinMessage(
  record: WeeklyFollowupRecord,
  topicIndex: 0 | 1 | 2 | 3,
  langCode: NyukanBilingualLang | 'jp'
): string {
  const name = record.fullName || record.fbName || 'bạn';
  const workplace = record.workplaceName || record.companyName || '';
  const placeSuffixVi = workplace ? ` tại ${workplace}` : '';
  const placeSuffixJp = workplace ? `（${workplace}）` : '';

  if (langCode === 'vi') {
    switch (topicIndex) {
      case 0:
        return `Chào ${name} nhé! Tuần này công việc và sức khỏe của ${name}${placeSuffixVi} thế nào rồi ạ? Thời tiết dạo này thay đổi, ${name} nhớ ăn uống giữ gìn sức khỏe nhé. Nếu có mệt mỏi hay cần hỗ trợ gì cứ nhắn cho bên mình bất cứ lúc nào nha!`;
      case 1:
        return `Chào ${name}, tuần này công việc${placeSuffixVi} có suôn sẻ không ạ? Mối quan hệ với quản lý và đồng nghiệp ở nơi làm có điều gì cần trao đổi hoặc hỗ trợ thêm không? Nếu có khó khăn gì ${name} cứ chia sẻ thẳng thắn để bên mình hỗ trợ kịp thời nhé!`;
      case 2:
        return `Chào ${name} nhé! Tuần này lịch làm việc (shift) và tình hình chấm công/lương thưởng${placeSuffixVi} của ${name} đều ổn chứ ạ? Có bị thiếu giờ làm hay có thắc mắc gì về phiếu lương/chế độ không? Nhắn lại để bên mình kiểm tra giúp ${name} nhé!`;
      case 3:
      default:
        return `Chào ${name}, dạo này sinh hoạt hằng ngày ở Nhật và chỗ ở của ${name} mọi thứ ổn định chứ? Sắp tới bên mình có lịch hỏi thăm/mendan định kỳ (面談), nếu ${name} có dự định hoặc vấn đề gì muốn bàn bạc (thủ tục giấy tờ, gia hạn, chuyển việc...) thì báo bên mình sắp xếp nhé!`;
    }
  }

  if (langCode === 'my') {
    switch (topicIndex) {
      case 0:
        return `မင်္ဂလာပါ ${name}။ ဒီအပတ်${workplace ? ` (${workplace})` : ''}မှာ အလုပ်နဲ့ ကျန်းမာရေး အခြေအနေ ဘယ်လိုရှိပါသလဲ။ ရာသီဥတု အပြောင်းအလဲရှိလို့ ကျန်းမာရေး ဂရုစိုက်ပါနော်။ အခက်အခဲရှိရင် အချိန်မရွေး ဆက်သွယ်နိုင်ပါတယ်။`;
      case 1:
        return `မင်္ဂလာပါ ${name}။ ဒီအပတ် အလုပ်ခွင်${workplace ? ` (${workplace})` : ''}မှာ အဆင်ပြေပါသလား။ မန်နေဂျာနဲ့ လုပ်ဖော်ကိုင်ဖက်တွေနဲ့ ဆက်ဆံရေးရော ဘယ်လိုရှိပါသလဲ။ တစ်ခုခု အကူအညီလိုရင် ပြောပြပေးပါနော်။`;
      case 2:
        return `မင်္ဂလာပါ ${name}။ ဒီအပတ် အလုပ်ချိန် (Shift) နဲ့ လစာပိုင်း အခြေအနေ အားလုံး အဆင်ပြေပါသလား။ မေးမြန်းချင်တာရှိရင် အချိန်မရွေး စာပို့နိုင်ပါတယ်။`;
      case 3:
      default:
        return `မင်္ဂလာပါ ${name}။ ဂျပန်မှာ နေထိုင်စားသောက်မှု အဆင်ပြေပါသလား။ ပုံမှန် မေးမြန်းဆွေးနွေးမှု (面談) အတွက် သိလိုတာရှိရင် ဆက်သွယ်ပေးပါနော်။`;
    }
  }

  if (langCode === 'ne') {
    switch (topicIndex) {
      case 0:
        return `नमस्ते ${name} जी! यो हप्ता${workplace ? ` (${workplace})` : ''} मा तपाईंको स्वास्थ्य र काम कस्तो चलिरहेको छ? मौसम परिवर्तन भइरहेकाले स्वास्थ्यको ख्याल राख्नुहोला। कुनै समस्या वा सहयोग चाहिएमा जतिबेला पनि म्यासेज गर्नुहोला।`;
      case 1:
        return `नमस्ते ${name} जी! यो हप्ता काम${workplace ? ` (${workplace})` : ''} मा सब ठीक छ नि? म्यानेजर र सहकर्मीहरूसँगको व्यवहारमा कुनै कठिनाइ त छैन? केही कुरा भन्नु छ भने निस्फिक्री बताउनुहोला।`;
      case 2:
        return `नमस्ते ${name} जी! यो हप्ता कामको सिफ्ट (Shift) र तलब सम्बन्धी सबै कुरा ठीक छ नि? समय वा तलब बारेमा कुनै जिज्ञासा भए म्यासेज गर्नुहोला।`;
      case 3:
      default:
        return `नमस्ते ${name} जी! जापानको दैनिक जीवन र बसाइँ कस्तो चलिरहेको छ? नियमित सम्पर्क/अन्तर्वार्ता (面談) वा कागजातको बारेमा सल्लाह गर्नुपरेमा हामीलाई खबर गर्नुहोला।`;
    }
  }

  if (langCode === 'id') {
    switch (topicIndex) {
      case 0:
        return `Halo ${name}! Bagaimana kabar kesehatan dan pekerjaan minggu ini${workplace ? ` di ${workplace}` : ''}? Jangan lupa jaga kesehatan ya. Kalau ada keluhan atau butuh bantuan, silakan hubungi kami kapan saja.`;
      case 1:
        return `Halo ${name}, bagaimana situasi kerja${workplace ? ` di ${workplace}` : ''} minggu ini? Apakah komunikasi dengan atasan dan rekan kerja lancar? Jika ada kendala, beri tahu kami ya.`;
      case 2:
        return `Halo ${name}! Minggu ini jadwal shift dan kondisi gaji${workplace ? ` di ${workplace}` : ''} aman semua? Kalau ada pertanyaan mengenai jam kerja atau slip gaji, kabari kami ya.`;
      case 3:
      default:
        return `Halo ${name}, bagaimana kehidupan sehari-hari dan tempat tinggal saat ini? Kalau ada hal yang ingin didiskusikan untuk follow-up rutin (面談) atau dokumen, silakan kabari kami ya.`;
    }
  }

  if (langCode === 'zh') {
    switch (topicIndex) {
      case 0:
        return `${name} 你好！这周${workplace ? `在 ${workplace} ` : ''}工作和身体状况怎么样？最近天气变化比较大，请注意休息和保暖。如果有什么需要帮忙的地方，随时联系我们！`;
      case 1:
        return `${name} 你好！这周工作${workplace ? `（${workplace}）` : ''}进展顺利吗？和店长、同事的相处还习惯吗？如果有任何困扰或需要沟通的地方，请随时告诉我们。`;
      case 2:
        return `${name} 你好！这周的排班（Shift）和工资明细都正常吗？如果工时或工资单方面有任何疑问，欢迎随时发消息给我确认。`;
      case 3:
      default:
        return `${name} 你好！最近在日本的日常生活和住宿都还顺利吗？如果需要安排定期面谈或咨询签证、手续相关事宜，请随时联系我们。`;
    }
  }

  if (langCode === 'en') {
    switch (topicIndex) {
      case 0:
        return `Hi ${name}! How are your health and work going this week${workplace ? ` at ${workplace}` : ''}? Please take care of yourself, and feel free to message us anytime if you need support.`;
      case 1:
        return `Hi ${name}, how is everything at work${workplace ? ` (${workplace})` : ''} this week? Is communication with your manager and coworkers going smoothly? Let us know if anything comes up!`;
      case 2:
        return `Hi ${name}! Are your work shifts and salary details going smoothly this week${workplace ? ` at ${workplace}` : ''}? Please let us know if you have any questions about working hours or payslips.`;
      case 3:
      default:
        return `Hi ${name}, how is daily life and housing in Japan going recently? If there is anything you would like to discuss during our regular check-in (mendan), just let us know!`;
    }
  }

  // Japanese ('jp')
  switch (topicIndex) {
    case 0:
      return `${name}さん、こんにちは！今週の体調やお仕事${placeSuffixJp}はいかがでしょうか？季節の変わり目ですので体調に気をつけてくださいね。困ったことがあればいつでも連絡してください。`;
    case 1:
      return `${name}さん、お疲れ様です！今週の職場${placeSuffixJp}や業務は順調ですか？店長や職場の皆さんとの関係で気になることがあれば、遠慮なく教えてくださいね。`;
    case 2:
      return `${name}さん、こんにちは！今週のシフト状況やお給料の件は問題ありませんか？勤務時間や給与明細について確認したいことがあればいつでもご連絡ください。`;
    case 3:
    default:
      return `${name}さん、お疲れ様です！日本での生活や住まいの状況はお変わりないですか？定期フォロー（面談）や手続きのご相談があればいつでもお知らせください。`;
  }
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
  resignationDate: string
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
    candidateNativeMsg = `Chào ${name}, bên mình xác nhận lịch nghỉ việc tại ${company}${workplace} vào ngày ${cleanResigDate}. Để kịp làm thủ tục báo cáo Nyukan đúng hạn (trong vòng 14 ngày kể từ ngày nghỉ: hạn chót ${legal14DayDeadline}), ${name} nhớ giữ lại thẻ ngoại kiều rõ 2 mặt và báo giúp bên mình nếu chuyển chỗ ở hoặc cần tìm việc mới nhé!`;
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

export function exportWeeklyFollowupsToExcel(records: WeeklyFollowupRecord[]): void {
  const rows = records.map((r) => {
    const assessment = computeWeeklyFollowupScheduleStatus(r);
    return {
      管理番号: r.managementCode || '',
      氏名: r.fullName,
      国籍: r.nationality || '',
      受入企業: r.companyName || '',
      配属店舗: r.workplaceName || '',
      連絡曜日: r.weekdaySchedule,
      前回連絡日: r.lastContactDate || '',
      次回予定日: r.nextScheduledDate || '',
      状態: assessment.badgeJa,
      反応ステータス: WEEKLY_REACTION_META[r.reactionStatus]?.labelJa || r.reactionStatus,
      在留カード番号: r.residenceCardNumber || '',
      在留期限: r.visaExpiry || '',
      電話番号: r.phone || '',
      FB名: r.fbName || '',
      メモ: r.memo || '',
    };
  });
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '週1フォロー一覧');
  XLSX.writeFile(wb, `weekly_followup_${getJstTodayYmd()}.xlsx`);
}
