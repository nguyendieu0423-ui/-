import * as XLSX from 'xlsx';
import type {
  Candidate,
  NyukanBilingualLang,
  NyukanCompanyMaster,
  RegisteredSupportOrgMaster,
  ResignationRecord,
  WorkplaceLocationEntry,
} from '../types/crm';
import {
  normalizeFlexibleDateToYmd,
  normalizeResignationNationality,
  subtractDaysFromYmd,
  suggestNationalityFromName,
} from './resignationHelpers';

// ============================================================================
// GOOGLE SHEETS TAB-SEPARATED BULK PASTE PARSER (退職者シート A〜O列対応)
// ============================================================================

export interface GoogleSheetsResignationRow {
  rowNumber: number;
  record: ResignationRecord;
  isUnconfirmedDate: boolean;
  effectiveFilterDate: string;
  matchedExistingId?: string;
  matchedCandidateId?: string;
}

export interface GoogleSheetsPasteParseResult {
  includedRows: GoogleSheetsResignationRow[];
  filteredOutBeforeDateCount: number;
  totalParsedCount: number;
  hasHeaderRow: boolean;
}

export const BUILT_IN_COMPANY_ALIASES: Array<{
  canonicalName: string;
  aliases: string[];
}> = [
  {
    canonicalName: 'アールビー・ホスピタリティ株式会社',
    aliases: ['RBH', 'アールビー・ホスピタリティ', 'アールビーホスピタリティ', 'RBホスピタリティ'],
  },
  {
    canonicalName: '株式会社フジオフードシステム西',
    aliases: ['フジオフード', 'フジオフードシステム', 'フジオフードシステム西'],
  },
  {
    canonicalName: '株式会社ミールケア',
    aliases: ['ミールケア', 'MEALCARE'],
  },
  {
    canonicalName: '株式会社創生事業団',
    aliases: ['創生事業団', 'グッドタイムホーム'],
  },
];

export function parseTabSeparatedMatrix(rawText: string): string[][] {
  const input = String(rawText || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  if (!input.trim()) return [];

  const rows: string[][] = [];
  let currentRow: string[] = [];
  let currentCell = '';
  let inQuotes = false;

  for (let i = 0; i < input.length; i += 1) {
    const ch = input[i];
    const next = input[i + 1];

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        currentCell += '"';
        i += 1;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        currentCell += ch;
      }
      continue;
    }

    if (ch === '"' && currentCell === '') {
      inQuotes = true;
    } else if (ch === '\t') {
      currentRow.push(currentCell.trim());
      currentCell = '';
    } else if (ch === '\n') {
      currentRow.push(currentCell.trim());
      if (currentRow.some((c) => c !== '')) {
        rows.push(currentRow);
      }
      currentRow = [];
      currentCell = '';
    } else {
      currentCell += ch;
    }
  }

  currentRow.push(currentCell.trim());
  if (currentRow.some((c) => c !== '')) {
    rows.push(currentRow);
  }

  return rows;
}

function parseTentativeDateCell(rawCell: string): {
  confirmedYmd: string;
  tentativeYmd: string;
  isUnconfirmed: boolean;
  rawText: string;
} {
  const raw = String(rawCell || '').trim();
  if (!raw) {
    return { confirmedYmd: '', tentativeYmd: '', isUnconfirmed: true, rawText: '' };
  }
  const hasQuestion = /[?？]|未確定|未定|予定/.test(raw);
  const cleanedForDate = raw.replace(/[?？()（）未確定未定予定ごろ頃]/g, ' ').trim();
  const parsedYmd = normalizeFlexibleDateToYmd(cleanedForDate);
  if (!parsedYmd) {
    return { confirmedYmd: '', tentativeYmd: '', isUnconfirmed: true, rawText: raw };
  }
  if (hasQuestion) {
    return {
      confirmedYmd: '',
      tentativeYmd: parsedYmd,
      isUnconfirmed: true,
      rawText: raw,
    };
  }
  return {
    confirmedYmd: parsedYmd,
    tentativeYmd: parsedYmd,
    isUnconfirmed: false,
    rawText: raw,
  };
}

export function normalizePersonNameKey(name?: string): string {
  return String(name || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/gi, 'd')
    .replace(/\([^)]*\)/g, ' ')
    .replace(/（[^）]*）/g, ' ')
    .replace(/さん$/g, '')
    .replace(/[^a-zA-Z0-9\u3040-\u30ff\u4e00-\u9faf]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

export function normalizeCompanyMatchKey(name?: string): string {
  return String(name || '')
    .replace(/株式会社|（株）|\(株\)|有限会社|（有）|\(有\)|医療法人社団|社会福祉法人|合同会社/g, '')
    .replace(/[・･\s　\-‐‑–—.,()（）]/g, '')
    .toLowerCase()
    .trim();
}

export function findMatchingCandidateForResignation(
  rec: Pick<ResignationRecord, 'fullName' | 'convertedCandidateId'>,
  candidates: Candidate[]
): Candidate | undefined {
  if (rec.convertedCandidateId) {
    const byId = candidates.find((c) => c.id === rec.convertedCandidateId);
    if (byId) return byId;
  }
  const targetKey = normalizePersonNameKey(rec.fullName);
  if (!targetKey) return undefined;

  const exact = candidates.find((c) => {
    const keys = [c.name, c.savedRirekisho?.draft?.fullName].filter(Boolean);
    return keys.some((k) => normalizePersonNameKey(k) === targetKey);
  });
  if (exact) return exact;

  // Token subset match if at least 2 tokens
  const targetTokens = targetKey.split(' ').filter((t) => t.length >= 2);
  if (targetTokens.length < 2) return undefined;
  return candidates.find((c) => {
    const candKey = normalizePersonNameKey(c.name);
    if (!candKey) return false;
    return targetTokens.every((t) => candKey.includes(t));
  });
}

export function findMatchingCompanyMaster(
  rawCompanyName: string | undefined,
  masters: NyukanCompanyMaster[]
): NyukanCompanyMaster | undefined {
  const raw = String(rawCompanyName || '').trim();
  if (!raw || masters.length === 0) return undefined;

  const targetKey = normalizeCompanyMatchKey(raw);
  if (!targetKey) return undefined;

  // 1. Direct normalized name or explicit alias match
  for (const m of masters) {
    const masterKey = normalizeCompanyMatchKey(m.companyName);
    if (masterKey === targetKey) return m;
    if (
      Array.isArray(m.aliases) &&
      m.aliases.some((al) => {
        const alKey = normalizeCompanyMatchKey(al);
        return alKey && (alKey === targetKey || targetKey.includes(alKey) || alKey.includes(targetKey));
      })
    ) {
      return m;
    }
  }

  // 2. Built-in alias expansion (e.g. RBH -> アールビー・ホスピタリティ株式会社)
  for (const group of BUILT_IN_COMPANY_ALIASES) {
    const canonicalKey = normalizeCompanyMatchKey(group.canonicalName);
    const matchesBuiltIn =
      targetKey === canonicalKey ||
      group.aliases.some((al) => {
        const alKey = normalizeCompanyMatchKey(al);
        return alKey && (targetKey === alKey || targetKey.includes(alKey));
      });
    if (matchesBuiltIn) {
      const matchedMaster = masters.find((m) => {
        const mk = normalizeCompanyMatchKey(m.companyName);
        return (
          mk === canonicalKey ||
          mk.includes(canonicalKey) ||
          canonicalKey.includes(mk) ||
          group.aliases.some((al) => mk.includes(normalizeCompanyMatchKey(al)))
        );
      });
      if (matchedMaster) return matchedMaster;
    }
  }

  // 3. Substring containment fallback (min 3 chars)
  if (targetKey.length >= 3) {
    return masters.find((m) => {
      const mk = normalizeCompanyMatchKey(m.companyName);
      return mk.length >= 3 && (mk.includes(targetKey) || targetKey.includes(mk));
    });
  }

  return undefined;
}

export function parseGoogleSheetsResignationPaste(
  rawText: string,
  options: {
    minResignationDate?: string;
    includeUnconfirmedDates?: boolean;
    existingRecords?: ResignationRecord[];
    candidates?: Candidate[];
  } = {}
): GoogleSheetsPasteParseResult {
  const {
    minResignationDate = '2026-10-01',
    includeUnconfirmedDates = true,
    existingRecords = [],
    candidates = [],
  } = options;

  const matrix = parseTabSeparatedMatrix(rawText);
  if (matrix.length === 0) {
    return {
      includedRows: [],
      filteredOutBeforeDateCount: 0,
      totalParsedCount: 0,
      hasHeaderRow: false,
    };
  }

  const firstRowJoined = matrix[0].join(' ');
  const hasHeaderRow =
    /管理番号|企業名|退社日|入社日|支援担当|RCメモ|生年月日|氏名/i.test(firstRowJoined) &&
    !/\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}/.test(firstRowJoined);

  // Detect column indices from header if present, else standard Google Sheets A..O (0..14)
  const colMap = {
    managementCode: 0,
    companyName: 1,
    fullName: 2,
    birthDate: 3,
    joinDate: 4,
    resignationDate: 5,
    category: 6,
    contact: 7,
    nationality: -1,
    industry: -1,
    jlpt: -1,
    memo: 12,
    supportStaff: 13,
    rcMemo: 14,
  };

  if (hasHeaderRow) {
    const headerCells = matrix[0];
    colMap.managementCode = -1;
    colMap.companyName = -1;
    colMap.fullName = -1;
    colMap.birthDate = -1;
    colMap.joinDate = -1;
    colMap.resignationDate = -1;
    colMap.category = -1;
    colMap.contact = -1;
    colMap.memo = -1;
    colMap.supportStaff = -1;
    colMap.rcMemo = -1;

    headerCells.forEach((h, idx) => {
      const s = h.trim();
      if (!s) return;
      if (colMap.managementCode === -1 && /管理番号|番号|code/i.test(s)) colMap.managementCode = idx;
      else if (colMap.companyName === -1 && /企業名|会社名|前職/i.test(s)) colMap.companyName = idx;
      else if (colMap.fullName === -1 && /氏名|名前|họ\s*tên/i.test(s)) colMap.fullName = idx;
      else if (colMap.birthDate === -1 && /生年月日|dob/i.test(s)) colMap.birthDate = idx;
      else if (colMap.joinDate === -1 && /入社日/i.test(s)) colMap.joinDate = idx;
      else if (colMap.resignationDate === -1 && /退社日|退職日/i.test(s)) colMap.resignationDate = idx;
      else if (colMap.category === -1 && /区分|招|転/i.test(s)) colMap.category = idx;
      else if (colMap.contact === -1 && /連絡先|電話|tel|fb/i.test(s)) colMap.contact = idx;
      else if (colMap.nationality === -1 && /国籍/i.test(s)) colMap.nationality = idx;
      else if (colMap.industry === -1 && /分野|業種/i.test(s)) colMap.industry = idx;
      else if (colMap.jlpt === -1 && /jlpt|日本語/i.test(s)) colMap.jlpt = idx;
      else if (colMap.supportStaff === -1 && /支援担当|担当/i.test(s)) colMap.supportStaff = idx;
      else if (colMap.rcMemo === -1 && /rc/i.test(s)) colMap.rcMemo = idx;
      else if (colMap.memo === -1 && /メモ|備考/i.test(s)) colMap.memo = idx;
    });

    if (colMap.managementCode === -1) colMap.managementCode = 0;
    if (colMap.companyName === -1) colMap.companyName = 1;
    if (colMap.fullName === -1) colMap.fullName = 2;
    if (colMap.resignationDate === -1) colMap.resignationDate = 5;
  }

  const getVal = (row: string[], idx: number): string =>
    idx >= 0 && idx < row.length ? String(row[idx] || '').trim() : '';

  const startIndex = hasHeaderRow ? 1 : 0;
  const includedRows: GoogleSheetsResignationRow[] = [];
  let filteredOutBeforeDateCount = 0;
  let totalParsedCount = 0;

  for (let i = startIndex; i < matrix.length; i += 1) {
    const row = matrix[i];
    const managementCode = getVal(row, colMap.managementCode);
    const previousCompany = getVal(row, colMap.companyName);
    const fullName = getVal(row, colMap.fullName);
    if (!fullName && !previousCompany) continue;

    totalParsedCount += 1;

    const birthDate = normalizeFlexibleDateToYmd(getVal(row, colMap.birthDate));
    const joinDate = normalizeFlexibleDateToYmd(getVal(row, colMap.joinDate));
    const rawResigCell = getVal(row, colMap.resignationDate);
    const parsedResig = parseTentativeDateCell(rawResigCell);
    const recruitmentCategory = getVal(row, colMap.category);
    const contactRaw = getVal(row, colMap.contact);

    // Extra notes from columns I..L (8..11) when no explicit header overrides them
    const extraMiddleNotes: string[] = [];
    if (!hasHeaderRow) {
      for (let cIdx = 8; cIdx <= 11; cIdx += 1) {
        const val = getVal(row, cIdx);
        if (val) extraMiddleNotes.push(val);
      }
    }

    const memoRaw = getVal(row, colMap.memo);
    const supportStaff = getVal(row, colMap.supportStaff);
    const rcMemo = getVal(row, colMap.rcMemo);

    const filterDate = parsedResig.confirmedYmd || parsedResig.tentativeYmd;
    if (minResignationDate) {
      if (filterDate && filterDate < minResignationDate) {
        filteredOutBeforeDateCount += 1;
        continue;
      }
      if (!filterDate && !includeUnconfirmedDates) {
        filteredOutBeforeDateCount += 1;
        continue;
      }
    }

    // Contact heuristics (phone vs FB/other)
    const phoneMatch = contactRaw.match(/(?:\+81|0)\d[\d\-]{8,12}/);
    const phone = phoneMatch ? phoneMatch[0] : '';
    const fbName = !phone && contactRaw ? contactRaw : '';

    // Nationality detection: explicit column if any, or middle notes, else by name
    const explicitNat =
      getVal(row, colMap.nationality) ||
      extraMiddleNotes.find((n) =>
        /ベトナム|ミャンマー|インドネシア|ネパール|フィリピン|カンボジア|中国|台湾|バングラ|スリランカ/i.test(n)
      ) ||
      '';
    let nationality = normalizeResignationNationality(explicitNat);
    if (nationality === '国籍不明') {
      const inferred = suggestNationalityFromName(fullName);
      if (inferred) nationality = inferred;
    }

    const industry =
      getVal(row, colMap.industry) ||
      extraMiddleNotes.find((n) => /介護|外食|飲食料品|宿泊|ビル|建設|農業|運送|製造/.test(n)) ||
      '';
    const jlpt =
      getVal(row, colMap.jlpt) ||
      extraMiddleNotes.find((n) => /^N[1-5]$/i.test(n))?.toUpperCase() ||
      '';

    const paperworkDeadline = parsedResig.confirmedYmd
      ? subtractDaysFromYmd(parsedResig.confirmedYmd, 3)
      : '';

    const noteParts = [
      managementCode ? `管理番号: ${managementCode}` : '',
      recruitmentCategory ? `区分: ${recruitmentCategory}` : '',
      joinDate ? `入社日: ${joinDate}` : '',
      parsedResig.isUnconfirmed && parsedResig.rawText
        ? `退社予定(未確定): ${parsedResig.rawText}`
        : '',
      memoRaw,
      rcMemo ? `RCメモ: ${rcMemo}` : '',
      supportStaff ? `支援担当: ${supportStaff}` : '',
      ...extraMiddleNotes.filter((n) => n !== explicitNat && n !== industry && n !== jlpt),
    ].filter(Boolean);

    const matchedCandidate = findMatchingCandidateForResignation(
      { fullName },
      candidates
    );

    const matchedExisting = existingRecords.find((item) => {
      if (
        managementCode &&
        item.managementCode &&
        item.managementCode.trim().toLowerCase() === managementCode.toLowerCase()
      ) {
        return true;
      }
      return (
        normalizePersonNameKey(item.fullName) === normalizePersonNameKey(fullName) &&
        normalizeCompanyMatchKey(item.previousCompany) === normalizeCompanyMatchKey(previousCompany)
      );
    });

    const record: ResignationRecord = {
      id:
        matchedExisting?.id ||
        `resig_sheet_${Date.now()}_${i}_${Math.random().toString(36).slice(2, 5)}`,
      managementCode: managementCode || undefined,
      fullName: fullName || 'Chưa rõ tên',
      nationality,
      previousCompany: previousCompany || 'Chưa rõ công ty cũ',
      birthDate: birthDate || undefined,
      joinDate: joinDate || undefined,
      resignationDate: parsedResig.confirmedYmd,
      resignationDateRaw: parsedResig.isUnconfirmed ? parsedResig.rawText || '?' : undefined,
      paperworkDeadline,
      paperworkStatus: matchedExisting?.paperworkStatus || 'Chưa làm',
      recruitmentCategory: recruitmentCategory || undefined,
      supportStaff: supportStaff || undefined,
      rcMemo: rcMemo || undefined,
      phone: phone || matchedCandidate?.phone || undefined,
      fbName: fbName || matchedCandidate?.fbName || undefined,
      industry: industry || matchedCandidate?.desiredIndustry || undefined,
      jlpt: jlpt || (matchedCandidate?.jlpt !== '要確認' ? matchedCandidate?.jlpt : '') || undefined,
      convertedCandidateId: matchedCandidate?.id,
      handoverNotes: noteParts.join(' | ') || undefined,
      updatedAt: new Date().toISOString(),
    };

    includedRows.push({
      rowNumber: i + 1,
      record,
      isUnconfirmedDate: parsedResig.isUnconfirmed,
      effectiveFilterDate: filterDate,
      matchedExistingId: matchedExisting?.id,
      matchedCandidateId: matchedCandidate?.id,
    });
  }

  return {
    includedRows,
    filteredOutBeforeDateCount,
    totalParsedCount,
    hasHeaderRow,
  };
}

/**
 * Deduplicate and merge pasted resignation records:
 * - Match by `managementCode` OR (`fullName` + `previousCompany`).
 * - If existing record found, ONLY fill empty/missing fields while preserving existing data & GAS protection!
 */
export function mergePastedResignationsPreservingExisting(
  existingList: ResignationRecord[],
  incomingRows: ResignationRecord[]
): { mergedList: ResignationRecord[]; addedCount: number; updatedCount: number } {
  const nextList = [...existingList];
  const newEntries: ResignationRecord[] = [];
  let updatedCount = 0;

  incomingRows.forEach((incoming) => {
    const idx = nextList.findIndex((item) => {
      if (
        incoming.managementCode &&
        item.managementCode &&
        item.managementCode.trim().toLowerCase() === incoming.managementCode.trim().toLowerCase()
      ) {
        return true;
      }
      return (
        normalizePersonNameKey(item.fullName) === normalizePersonNameKey(incoming.fullName) &&
        normalizeCompanyMatchKey(item.previousCompany) ===
          normalizeCompanyMatchKey(incoming.previousCompany)
      );
    });

    if (idx < 0) {
      newEntries.push(incoming);
      return;
    }

    const cur = nextList[idx];
    const isProtected = (f: 'nationality' | 'resignationDate' | 'paperworkDeadline') =>
      Boolean(cur.gasProtected) || Boolean(cur.manualProtectedFields?.includes(f));

    const currentNat = normalizeResignationNationality(cur.nationality);
    const incomingNat = normalizeResignationNationality(incoming.nationality);

    const fillEmpty = (curVal?: string, incVal?: string) =>
      String(curVal || '').trim() ? curVal : String(incVal || '').trim() || undefined;

    const nextResigDate = isProtected('resignationDate')
      ? cur.resignationDate
      : cur.resignationDate || incoming.resignationDate || '';

    const nextDeadline = isProtected('paperworkDeadline')
      ? cur.paperworkDeadline
      : cur.paperworkDeadline ||
        incoming.paperworkDeadline ||
        (nextResigDate ? subtractDaysFromYmd(nextResigDate, 3) : '');

    nextList[idx] = {
      ...cur,
      managementCode: fillEmpty(cur.managementCode, incoming.managementCode),
      previousCompany:
        !cur.previousCompany || cur.previousCompany === 'Chưa rõ công ty cũ'
          ? incoming.previousCompany
          : cur.previousCompany,
      nationality:
        !isProtected('nationality') && currentNat === '国籍不明' && incomingNat !== '国籍不明'
          ? incomingNat
          : cur.nationality,
      birthDate: fillEmpty(cur.birthDate, incoming.birthDate),
      joinDate: fillEmpty(cur.joinDate, incoming.joinDate),
      resignationDate: nextResigDate,
      resignationDateRaw: cur.resignationDate
        ? cur.resignationDateRaw
        : fillEmpty(cur.resignationDateRaw, incoming.resignationDateRaw),
      paperworkDeadline: nextDeadline,
      recruitmentCategory: fillEmpty(cur.recruitmentCategory, incoming.recruitmentCategory),
      supportStaff: fillEmpty(cur.supportStaff, incoming.supportStaff),
      rcMemo: fillEmpty(cur.rcMemo, incoming.rcMemo),
      gender: fillEmpty(cur.gender, incoming.gender),
      residenceCardNumber: fillEmpty(cur.residenceCardNumber, incoming.residenceCardNumber),
      visaExpiry: fillEmpty(cur.visaExpiry, incoming.visaExpiry),
      jobCategory: fillEmpty(cur.jobCategory, incoming.jobCategory),
      resignationReasonCode: fillEmpty(cur.resignationReasonCode, incoming.resignationReasonCode),
      supportEndDate: fillEmpty(cur.supportEndDate, incoming.supportEndDate),
      submissionMethod: fillEmpty(cur.submissionMethod, incoming.submissionMethod),
      phone: fillEmpty(cur.phone, incoming.phone),
      fbName: fillEmpty(cur.fbName, incoming.fbName),
      industry: fillEmpty(cur.industry, incoming.industry),
      jlpt: fillEmpty(cur.jlpt, incoming.jlpt),
      convertedCandidateId: fillEmpty(cur.convertedCandidateId, incoming.convertedCandidateId),
      handoverNotes: fillEmpty(cur.handoverNotes, incoming.handoverNotes),
      updatedAt: new Date().toISOString(),
    };
    updatedCount += 1;
  });

  return {
    mergedList: [...newEntries, ...nextList],
    addedCount: newEntries.length,
    updatedCount,
  };
}

// ============================================================================
// BILINGUAL LANGUAGE HELPERS & OFFLINE ADDRESS TRANSLATION FALLBACK (1-6別紙)
// ============================================================================

export const BILINGUAL_LANG_OPTIONS: Array<{
  code: NyukanBilingualLang;
  label: string;
  nativeTitle: string;
}> = [
  { code: 'vi', label: 'Tiếng Việt (ベトナム語)', nativeTitle: 'Danh sách nơi làm việc' },
  { code: 'my', label: 'Tiếng Myanmar + Romaji (ミャンマー語)', nativeTitle: 'အလုပ်လုပ်မည့်နေရာစာရင်း' },
  { code: 'en', label: 'Tiếng Anh / Romaji (英語)', nativeTitle: 'List of Workplaces' },
  { code: 'zh', label: 'Tiếng Trung (中国語)', nativeTitle: '工作地点一览' },
];

export function getBilingualLangForNationality(nationality?: string): NyukanBilingualLang {
  const norm = normalizeResignationNationality(nationality);
  if (norm === 'ベトナム') return 'vi';
  if (norm === 'ミャンマー') return 'my';
  if (norm === '中国' || norm === '台湾') return 'zh';
  return 'en';
}

const PREF_ROMAJI_MAP: Array<[string, string, string, string]> = [
  ['東京都', 'Tokyo', 'တိုကျို', '东京都'],
  ['大阪府', 'Osaka', 'အိုဆာကာ', '大阪府'],
  ['京都府', 'Kyoto', 'ကျိုတို', '京都府'],
  ['北海道', 'Hokkaido', 'ဟော့ကိုင်းဒိုး', '北海道'],
  ['神奈川県', 'Kanagawa', 'ကာနာဂါဝါ', '神奈川县'],
  ['埼玉県', 'Saitama', 'ဆိုင်းတမ', '埼玉县'],
  ['千葉県', 'Chiba', 'ချီဘ', '千叶县'],
  ['愛知県', 'Aichi', 'အိုက်ချိ', '爱知县'],
  ['兵庫県', 'Hyogo', 'ဟယိုဂို', '兵库县'],
  ['福岡県', 'Fukuoka', 'ဖူကူအိုကာ', '福冈县'],
  ['静岡県', 'Shizuoka', 'ရှီဇူအိုကာ', '静冈县'],
  ['茨城県', 'Ibaraki', 'အီဘာရာကီ', '茨城县'],
  ['栃木県', 'Tochigi', 'တိုချီဂီ', '栃木县'],
  ['群馬県', 'Gunma', 'ဂွန်းမ', '群马县'],
  ['広島県', 'Hiroshima', 'ဟီရိုရှီးမား', '广岛县'],
  ['宮城県', 'Miyagi', 'မီယာဂီ', '宫城县'],
  ['三重県', 'Mie', 'မီအဲ', '三重县'],
  ['岐阜県', 'Gifu', 'ဂီဖု', '岐阜县'],
  ['滋賀県', 'Shiga', 'ရှီဂါ', '滋贺县'],
  ['奈良県', 'Nara', 'နာရာ', '奈良县'],
  ['長野県', 'Nagano', 'နာဂါနို', '长野县'],
  ['新潟県', 'Niigata', 'နီဂါတာ', '新潟县'],
  ['岡山県', 'Okayama', 'အိုကာယာမ', '冈山县'],
  ['熊本県', 'Kumamoto', 'ကူမာမိုတို', '熊本县'],
  ['沖縄県', 'Okinawa', 'အိုကီနာဝါ', '冲绳县'],
];

export function translateWorkplaceEntryLocally(
  storeNameJa: string,
  addressJa: string,
  targetLang: NyukanBilingualLang
): { storeNameTranslated: string; addressTranslated: string } {
  const sJa = String(storeNameJa || '').trim();
  const aJa = String(addressJa || '').trim();

  if (targetLang === 'zh') {
    let addrZh = aJa;
    PREF_ROMAJI_MAP.forEach(([jp, , , zh]) => {
      addrZh = addrZh.replace(jp, zh);
    });
    return {
      storeNameTranslated: sJa ? `${sJa}（店铺/工作地点）` : '',
      addressTranslated: addrZh,
    };
  }

  let prefEn = '';
  let prefMy = '';
  let addrBody = aJa;
  for (const [jp, en, my] of PREF_ROMAJI_MAP) {
    if (addrBody.includes(jp)) {
      prefEn = en;
      prefMy = my;
      addrBody = addrBody.replace(jp, '').trim();
      break;
    }
  }
  const normalizedAddrEn = addrBody
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/丁目/g, '-')
    .replace(/番地|番/g, '-')
    .replace(/号/g, '')
    .replace(/－|−/g, '-')
    .replace(/-+/g, '-');

  if (targetLang === 'vi') {
    return {
      storeNameTranslated: sJa ? `Cơ sở / Cửa hàng ${sJa}` : '',
      addressTranslated: prefEn
        ? `Tỉnh/TP ${prefEn} (${normalizedAddrEn}, Nhật Bản)`
        : aJa
        ? `${normalizedAddrEn}, Nhật Bản`
        : '',
    };
  }

  if (targetLang === 'my') {
    const enAddr = prefEn ? `${normalizedAddrEn}, ${prefEn}, Japan` : `${normalizedAddrEn}, Japan`;
    return {
      storeNameTranslated: sJa ? `${sJa} ဆိုင်/အလုပ်ရုံ (${sJa})` : '',
      addressTranslated: prefMy ? `${prefMy} (${enAddr})` : enAddr,
    };
  }

  return {
    storeNameTranslated: sJa ? `${sJa} (Workplace / Store)` : '',
    addressTranslated: prefEn
      ? `${normalizedAddrEn}, ${prefEn}, Japan`
      : normalizedAddrEn
      ? `${normalizedAddrEn}, Japan`
      : '',
  };
}

// ============================================================================
// LOCAL COMPANY MASTER EXTRACTOR FROM EXCEL WORKBOOK (3-1-2号 / 3-1-1号 / 1-6別紙)
// ============================================================================

export function workbookBufferToPlainText(buffer: ArrayBuffer): string {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  const sections: string[] = [];
  wb.SheetNames.forEach((sheetName) => {
    const ws = wb.Sheets[sheetName];
    if (!ws) return;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    const lines = rows
      .map((r) =>
        (r || [])
          .map((c) => String(c ?? '').replace(/\s+/g, ' ').trim())
          .filter(Boolean)
          .join(' | ')
      )
      .filter(Boolean);
    if (lines.length > 0) {
      sections.push(`=== ${sheetName} ===\n${lines.join('\n')}`);
    }
  });
  return sections.join('\n\n');
}

export function extractCompanyMasterFromWorkbookLocal(
  buffer: ArrayBuffer,
  fileName = ''
): {
  company: Partial<NyukanCompanyMaster>;
  supportOrg: Partial<RegisteredSupportOrgMaster>;
} {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  const company: Partial<NyukanCompanyMaster> = { aliases: [], sourceFileName: fileName };
  const supportOrg: Partial<RegisteredSupportOrgMaster> = { sourceFileName: fileName };

  const digits13 = (v: string) => {
    const d = v
      .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
      .replace(/\D/g, '');
    return d.length === 13 ? d : '';
  };

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    let section: 'person' | 'support' | 'company' = 'person';

    for (let r = 0; r < rows.length; r += 1) {
      const cells = (rows[r] || []).map((c) => String(c ?? '').replace(/\s+/g, ' ').trim());
      const joined = cells.join(' ');
      if (/登録支援機関|c\s*登録支援/i.test(joined)) {
        section = 'support';
      } else if (/届出機関|③\s*届出|受入機関|特定技能所属機関/i.test(joined)) {
        section = 'company';
      }

      for (let c = 0; c < cells.length; c += 1) {
        const label = cells[c];
        if (!label) continue;
        const rightVal =
          cells
            .slice(c + 1, Math.min(cells.length, c + 8))
            .find((v) => v && !/^(?:法人番号|郵便番号|住所|電話番号|担当者|登録番号|氏名)$/.test(v)) || '';

        if (/登録番号/.test(label) && /\d{2}登/.test(rightVal || joined)) {
          const m = (rightVal || joined).match(/\d{2}登[-‐‑–—]?\d{4,7}/);
          if (m && !supportOrg.registrationNumber) {
            supportOrg.registrationNumber = m[0];
          }
        }

        if (/法人番号/.test(label)) {
          const d = digits13(rightVal || joined);
          if (d) {
            if (section === 'support' && !supportOrg.corporateNumber) {
              supportOrg.corporateNumber = d;
            } else if (!company.corporateNumber) {
              company.corporateNumber = d;
            }
          }
        }

        if (/機関の氏名又は名称|企業名|受入企業名/.test(label) && rightVal) {
          if (section === 'support' && !supportOrg.organizationName) {
            supportOrg.organizationName = rightVal;
          } else if (!company.companyName) {
            company.companyName = rightVal;
          }
        }

        if (/郵便番号/.test(label) && rightVal) {
          const z = rightVal.match(/\d{3}[-‐]?\d{4}/)?.[0] || rightVal;
          if (section === 'support' && !supportOrg.postalCode) {
            supportOrg.postalCode = z;
          } else if (!company.postalCode) {
            company.postalCode = z;
          }
        }

        if (/機関の住所|所在地|住所（本店）|^住所/.test(label) && rightVal) {
          if (section === 'support' && !supportOrg.address) {
            supportOrg.address = rightVal;
          } else if (!company.address) {
            company.address = rightVal;
          }
        }

        if (/担当者/.test(label) && rightVal && section !== 'support' && !company.contactPerson) {
          company.contactPerson = rightVal;
        }

        if (/電話番号/.test(label) && rightVal) {
          if (section === 'support' && !supportOrg.phone) {
            supportOrg.phone = rightVal;
          } else if (!company.phone) {
            company.phone = rightVal;
          }
        }
      }
    }
  }

  return { company, supportOrg };
}

export function extractWorkplaceListFromExcelLocal(
  buffer: ArrayBuffer,
  targetLang: NyukanBilingualLang
): WorkplaceLocationEntry[] {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  const entries: WorkplaceLocationEntry[] = [];

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });

    let nameCol = -1;
    let addrCol = -1;
    let headerRow = -1;

    for (let r = 0; r < rows.length; r += 1) {
      const cells = (rows[r] || []).map((c) => String(c ?? '').replace(/\s+/g, ' ').trim());
      const foundNameCol = cells.findIndex((c) =>
        /事業所の名称|営業所の名称|店舗名|就業の場所/.test(c)
      );
      const foundAddrCol = cells.findIndex((c) => /所在地|住所/.test(c));
      if (foundNameCol >= 0 && foundAddrCol >= 0 && foundAddrCol !== foundNameCol) {
        headerRow = r;
        nameCol = foundNameCol;
        addrCol = foundAddrCol;
        break;
      }
    }

    if (headerRow >= 0) {
      for (let r = headerRow + 1; r < rows.length; r += 1) {
        const row = rows[r] || [];
        const storeNameJa = String(row[nameCol] ?? '').trim();
        const addressJa = String(row[addrCol] ?? '').trim();
        if (!storeNameJa && !addressJa) continue;
        if (/^(?:氏名|No|番号|備考)$/i.test(storeNameJa)) continue;
        const translated = translateWorkplaceEntryLocally(storeNameJa, addressJa, targetLang);
        entries.push({
          id: `wp_${Date.now()}_${entries.length}`,
          storeNameJa,
          addressJa,
          storeNameTranslated: translated.storeNameTranslated,
          addressTranslated: translated.addressTranslated,
        });
      }
    }
  }

  return entries;
}
