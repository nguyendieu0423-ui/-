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
  normalizePaperworkStatus,
  normalizeResignationNationality,
  sanitizeResidenceCardNumber,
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

const KNOWN_COMPANY_POSTAL_CODES: Array<[RegExp, string]> = [
  [/創生事業団|グッドタイムホーム/, '107-0052'],
  [/アールビー・ホスピタリティ|RBH/, '107-0061'],
  [/フジオフード/, '530-0047'],
  [/ミールケア/, '380-0803'],
];

const ADDRESS_POSTAL_PREFIXES: Array<[RegExp, string]> = [
  [/東京都港区赤坂/, '107-0052'],
  [/東京都港区北青山/, '107-0061'],
  [/東京都港区南青山/, '107-0062'],
  [/東京都中野区新井/, '165-0026'],
  [/東京都新宿区西新宿/, '160-0023'],
  [/東京都渋谷区/, '150-0002'],
  [/東京都中央区/, '104-0061'],
  [/東京都千代田区/, '100-0005'],
  [/東京都品川区/, '140-0001'],
  [/東京都大田区/, '144-0052'],
  [/東京都豊島区/, '170-0013'],
  [/東京都足立区/, '120-0005'],
  [/大阪府大阪市北区/, '530-0001'],
  [/大阪府大阪市中央区/, '541-0054'],
  [/愛知県名古屋市中村区/, '450-0002'],
  [/愛知県名古屋市中区/, '460-0008'],
  [/神奈川県横浜市西区/, '220-0004'],
  [/埼玉県さいたま市大宮区/, '330-0854'],
  [/千葉県千葉市中央区/, '260-0015'],
  [/福岡県福岡市博多区/, '812-0011'],
  [/沖縄県那覇市/, '900-0015'],
];

export function sanitizePostalCode(raw?: unknown): string {
  const s = String(raw ?? '')
    .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/[‐‑–—−－ー]/g, '-')
    .trim();
  if (!s) return '';
  // Look for first valid NNN-NNNN or NNNNNNN pattern (fixes duplicates like "〒107-0061 〒107-0061" and garbled "〒165-0026e-0026")
  const hyphenMatch = s.match(/(\d{3})\s*-\s*(\d{4})/);
  if (hyphenMatch) {
    return `${hyphenMatch[1]}-${hyphenMatch[2]}`;
  }
  const plainDigits = s.replace(/\D/g, '');
  if (plainDigits.length >= 7) {
    return `${plainDigits.slice(0, 3)}-${plainDigits.slice(3, 7)}`;
  }
  return '';
}

export function inferPostalCodeFromCompanyOrAddress(
  companyName?: string,
  address?: string
): string {
  const addr = String(address || '').trim();
  const zipInAddr = sanitizePostalCode(addr);
  if (zipInAddr) return zipInAddr;

  const comp = String(companyName || '').trim();
  for (const [rx, zip] of KNOWN_COMPANY_POSTAL_CODES) {
    if (rx.test(comp)) return zip;
  }
  for (const [rx, zip] of ADDRESS_POSTAL_PREFIXES) {
    if (rx.test(addr)) return zip;
  }
  return '';
}

export function cleanCompanyMasterRecord(m: NyukanCompanyMaster): NyukanCompanyMaster {
  const rawAddr = String(m.address || '').replace(/\s+/g, ' ').trim();
  const zipFromField = sanitizePostalCode(m.postalCode);
  const zipFromAddr = sanitizePostalCode(rawAddr);
  const cleanedAddr = rawAddr
    .replace(/^(?:〒\s*)?(?:\d{3}\s*[-‐‑–—−－]?\s*\d{4}[a-zA-Z0-9\-]*\s*)+/, '')
    .replace(/^〒\s*/, '')
    .trim();
  const finalPostal =
    zipFromField ||
    zipFromAddr ||
    inferPostalCodeFromCompanyOrAddress(m.companyName, cleanedAddr);
  const cleanCorp = String(m.corporateNumber || '')
    .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/\D/g, '')
    .slice(0, 13);
  const cleanPhone = String(m.phone || '')
    .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/[‐‑–—−－]/g, '-')
    .trim();
  const cleanContact = String(m.contactPerson || '').trim();
  const cleanAliases = Array.isArray(m.aliases)
    ? Array.from(new Set(m.aliases.map((a) => String(a || '').trim()).filter(Boolean)))
    : [];

  return {
    ...m,
    corporateNumber: cleanCorp,
    companyName: String(m.companyName || '').replace(/\s+/g, ' ').trim(),
    postalCode: finalPostal || '',
    address: cleanedAddr,
    contactPerson: cleanContact,
    phone: cleanPhone,
    aliases: cleanAliases,
  };
}

export function cleanCompanyMastersList(list: NyukanCompanyMaster[]): NyukanCompanyMaster[] {
  return list.map(cleanCompanyMasterRecord);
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

export function areResignationsSamePerson(
  a: Pick<ResignationRecord, 'managementCode' | 'fullName' | 'birthDate' | 'previousCompany'>,
  b: Pick<ResignationRecord, 'managementCode' | 'fullName' | 'birthDate' | 'previousCompany'>
): boolean {
  const codeA = String(a.managementCode || '').trim().toLowerCase();
  const codeB = String(b.managementCode || '').trim().toLowerCase();
  if (codeA && codeB && codeA === codeB) {
    return true;
  }
  const nameA = normalizePersonNameKey(a.fullName);
  const nameB = normalizePersonNameKey(b.fullName);
  if (!nameA || !nameB || nameA !== nameB) return false;

  const dobA = normalizeFlexibleDateToYmd(a.birthDate);
  const dobB = normalizeFlexibleDateToYmd(b.birthDate);
  if (dobA && dobB) {
    return dobA === dobB;
  }

  const compA = normalizeCompanyMatchKey(a.previousCompany);
  const compB = normalizeCompanyMatchKey(b.previousCompany);
  if (compA && compB && compA !== 'chuarocongtycu' && compB !== 'chuarocongtycu') {
    return compA === compB || compA.includes(compB) || compB.includes(compA);
  }
  return false;
}

/**
 * Deduplicate and merge pasted/imported resignation records:
 * - Match by `managementCode` OR (`fullName` + `birthDate`) OR (`fullName` + `previousCompany`).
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
    const idx = nextList.findIndex((item) => areResignationsSamePerson(item, incoming));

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

    const nextDeadline = !nextResigDate
      ? ''
      : isProtected('paperworkDeadline')
      ? cur.paperworkDeadline
      : cur.paperworkDeadline ||
        incoming.paperworkDeadline ||
        subtractDaysFromYmd(nextResigDate, 3);

    const statusRank = (st?: string): number => {
      const norm = normalizePaperworkStatus(st);
      if (norm === 'Hoàn tất') return 3;
      if (norm === 'Đã gửi công ty') return 2;
      if (norm === 'Đang thu thập') return 1;
      return 0;
    };
    const nextStatus =
      statusRank(incoming.paperworkStatus) > statusRank(cur.paperworkStatus)
        ? normalizePaperworkStatus(incoming.paperworkStatus)
        : cur.paperworkStatus;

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
      paperworkStatus: nextStatus,
      recruitmentCategory: fillEmpty(cur.recruitmentCategory, incoming.recruitmentCategory),
      supportStaff: fillEmpty(cur.supportStaff, incoming.supportStaff),
      rcMemo: fillEmpty(cur.rcMemo, incoming.rcMemo),
      gender: fillEmpty(cur.gender, incoming.gender),
      residenceCardNumber:
        sanitizeResidenceCardNumber(cur.residenceCardNumber) ||
        sanitizeResidenceCardNumber(incoming.residenceCardNumber) ||
        undefined,
      visaExpiry: fillEmpty(cur.visaExpiry, incoming.visaExpiry),
      address: fillEmpty(cur.address, incoming.address),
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

export interface DuplicateResignationGroup {
  key: string;
  primary: ResignationRecord;
  duplicates: ResignationRecord[];
  reason: string;
}

export function findDuplicateResignationGroups(
  records: ResignationRecord[]
): DuplicateResignationGroup[] {
  const visited = new Set<string>();
  const groups: DuplicateResignationGroup[] = [];

  for (let i = 0; i < records.length; i += 1) {
    const base = records[i];
    if (visited.has(base.id)) continue;
    const matches: ResignationRecord[] = [];
    for (let j = i + 1; j < records.length; j += 1) {
      const other = records[j];
      if (visited.has(other.id)) continue;
      if (areResignationsSamePerson(base, other)) {
        matches.push(other);
        visited.add(other.id);
      }
    }
    if (matches.length > 0) {
      visited.add(base.id);
      const allInGroup = [base, ...matches].sort((a, b) => {
        const rank = (r: ResignationRecord) =>
          (r.paperworkStatus === 'Hoàn tất' ? 20 : 0) +
          (r.residenceCardNumber ? 5 : 0) +
          (r.resignationDate ? 4 : 0) +
          (r.birthDate ? 3 : 0) +
          (r.address ? 2 : 0) +
          (r.gasProtected ? 2 : 0);
        return rank(b) - rank(a);
      });
      const primary = allInGroup[0];
      const duplicates = allInGroup.slice(1);
      const reason =
        primary.managementCode && duplicates.some((d) => d.managementCode === primary.managementCode)
          ? `管理番号 ${primary.managementCode} が一致`
          : primary.birthDate && duplicates.some((d) => d.birthDate === primary.birthDate)
          ? `氏名＋生年月日（${primary.birthDate}）が一致`
          : `氏名＋企業名（${primary.previousCompany}）が一致`;
      groups.push({
        key: primary.id,
        primary,
        duplicates,
        reason,
      });
    }
  }
  return groups;
}

export function mergeDuplicateResignationsList(
  records: ResignationRecord[],
  selectedKeys?: Set<string>
): { mergedList: ResignationRecord[]; removedCount: number } {
  const groups = findDuplicateResignationGroups(records);
  const toRemoveIds = new Set<string>();
  const replacements = new Map<string, ResignationRecord>();

  groups.forEach((g) => {
    if (selectedKeys && !selectedKeys.has(g.key)) return;
    let combined = g.primary;
    g.duplicates.forEach((dup) => {
      toRemoveIds.add(dup.id);
      const res = mergePastedResignationsPreservingExisting([combined], [dup]);
      combined = res.mergedList[0] || combined;
    });
    replacements.set(g.primary.id, combined);
  });

  const mergedList = records
    .filter((r) => !toRemoveIds.has(r.id))
    .map((r) => replacements.get(r.id) || r);

  return {
    mergedList,
    removedCount: toRemoveIds.size,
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
  {
    code: 'my',
    label: 'မြန်မာဘာသာ / Myanmar + Romaji (ミャンマー語)',
    nativeTitle: 'အလုပ်လုပ်မည့်နေရာစာရင်း',
  },
  {
    code: 'ne',
    label: 'नेपाली भाषा / Nepali (ネパール語)',
    nativeTitle: 'कार्यस्थलहरूको सूची',
  },
  {
    code: 'id',
    label: 'Bahasa Indonesia (インドネシア語)',
    nativeTitle: 'Daftar Lokasi Kerja',
  },
  { code: 'zh', label: '中文 / 简体中文 (中国語)', nativeTitle: '工作地点一览' },
  { code: 'en', label: 'English / Romaji (英語)', nativeTitle: 'List of Workplaces' },
];

export function getSignatureBilingualLabel(lang: NyukanBilingualLang): string {
  switch (lang) {
    case 'vi':
      return 'Chữ ký người lao động (特定技能外国人署名)';
    case 'my':
      return 'နိုင်ငံခြားသားလက်မှတ် (Signature)';
    case 'ne':
      return 'कामदारको हस्ताक्षर (Signature)';
    case 'id':
      return 'Tanda tangan pekerja (Signature)';
    case 'zh':
      return '特定技能外国人签名';
    case 'en':
    default:
      return 'Signature of Specified Skilled Worker';
  }
}

export function getBilingualLangForNationality(nationality?: string): NyukanBilingualLang {
  const norm = normalizeResignationNationality(nationality);
  if (norm === 'ベトナム') return 'vi';
  if (norm === 'ミャンマー') return 'my';
  if (norm === 'ネパール') return 'ne';
  if (norm === 'インドネシア') return 'id';
  if (norm === '中国' || norm === '台湾') return 'zh';
  return 'en';
}

export interface BusinessPermitExpiryAssessment {
  status: 'expired' | 'warning60' | 'valid' | 'indefinite' | 'none';
  daysRemaining: number | null;
  label: string;
}

export function assessBusinessPermitExpiry(
  validUntil?: string,
  lang: 'vi' | 'jp' = 'vi',
  permitMeta?: { permitType?: 'permit' | 'notification'; isIndefinite?: boolean }
): BusinessPermitExpiryAssessment {
  if (permitMeta?.permitType === 'notification' || permitMeta?.isIndefinite) {
    return {
      status: 'indefinite',
      daysRemaining: null,
      label:
        lang === 'jp'
          ? '✅ 営業届出済（無期限）'
          : '✅ 営業届出済（無期限 / Không thời hạn）',
    };
  }
  const clean = String(validUntil || '').trim();
  if (!clean || !/^\d{4}-\d{2}-\d{2}$/.test(clean)) {
    return { status: 'none', daysRemaining: null, label: '' };
  }
  const jstNow = new Date(Date.now() + 9 * 60 * 60 * 1000);
  const todayUtc = Date.UTC(jstNow.getUTCFullYear(), jstNow.getUTCMonth(), jstNow.getUTCDate());
  const [y, m, d] = clean.split('-').map(Number);
  const targetUtc = Date.UTC(y, m - 1, d);
  const diffDays = Math.round((targetUtc - todayUtc) / 86400000);

  if (diffDays < 0) {
    return {
      status: 'expired',
      daysRemaining: diffDays,
      label:
        lang === 'jp'
          ? `⚠️ 営業許可証の有効期限切れ (${clean})`
          : `⚠️ Giấy phép KD đã hết hạn (${clean})`,
    };
  }
  if (diffDays <= 60) {
    return {
      status: 'warning60',
      daysRemaining: diffDays,
      label:
        lang === 'jp'
          ? `⚠️ 期限間近（あと${diffDays}日 · ${clean}）`
          : `⚠️ Sắp hết hạn (còn ${diffDays} ngày · ${clean})`,
    };
  }
  return {
    status: 'valid',
    daysRemaining: diffDays,
    label:
      lang === 'jp'
        ? `✅ 営業許可証有効（${clean}まで）`
        : `✅ Còn hiệu lực (đến ${clean})`,
  };
}

export function stripPlaceholderExampleValue(raw?: unknown): string {
  const s = String(raw ?? '').trim();
  if (!s) return '';
  if (
    /^(?:東京都新宿区\.{2,}|AB12345678CD|外食業\s*\/\s*介護\.{2,}|外食全般\s*\/\s*身体介護等(?:\s*\/\s*.*)?|19登-000000|1234567890123|03-xxxx-xxxx|例:\s*.*)$/i.test(
      s
    )
  ) {
    return '';
  }
  return s;
}

export function stripForeignAnnotationsFromJaText(raw?: string): string {
  let s = String(raw || '').trim();
  if (!s) return '';
  const foreignLineOrParenRx =
    /(?:\r?\n|\s*[（(])[^）)\n]*(?:[\u1000-\u109F\u0900-\u097F]|[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]|chi\s*nhánh|cửa\s*hàng|cơ\s*sở|tỉnh\/?tp|nhật\s*bản|cabang|lokasi|店铺|工作地点|workplace|branch|japan)[^）)\n]*[）)]?\s*$/i;
  // Iteratively peel trailing foreign annotations / second lines
  for (let i = 0; i < 3; i += 1) {
    const next = s.replace(foreignLineOrParenRx, '').trim();
    if (next === s) break;
    s = next;
  }
  // If multiple lines and line 2 is mostly non-Japanese annotation, keep line 1
  const lines = s
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  if (
    lines.length > 1 &&
    /[àáảãạđ\u1000-\u109F\u0900-\u097F]|chi\s*nhánh|cửa\s*hàng|店铺|workplace|lokasi|cabang/i.test(
      lines[1]
    )
  ) {
    return lines[0];
  }
  return s;
}

export function hasWrongLanguageLeak(text: string, targetLang: NyukanBilingualLang): boolean {
  const s = String(text || '').trim();
  if (!s) return false;
  const hasViDiacritics =
    /[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]/i.test(s) ||
    /\b(?:chi nhánh|cửa hàng|tỉnh\/tp|quận|phường|nhật bản|cơ sở)\b/i.test(s);
  const hasMyanmar = /[\u1000-\u109F]/.test(s);
  const hasNepali = /[\u0900-\u097F]/.test(s);
  const hasKana = /[\u3040-\u30FF]/.test(s);
  const hasHan = /[\u4E00-\u9FFF]/.test(s);
  const hasChineseHints = /店铺|工作地点|营业所|分店|东京都|神奈川县|大阪府/.test(s);

  if (targetLang === 'my') {
    return hasViDiacritics || hasNepali || hasChineseHints || hasHan || hasKana;
  }
  if (targetLang === 'ne') {
    return hasViDiacritics || hasMyanmar || hasChineseHints || hasHan || hasKana;
  }
  if (targetLang === 'id') {
    return hasViDiacritics || hasMyanmar || hasNepali || hasChineseHints || hasHan || hasKana;
  }
  if (targetLang === 'vi') {
    return hasMyanmar || hasNepali || hasChineseHints || hasKana;
  }
  if (targetLang === 'en') {
    return hasViDiacritics || hasMyanmar || hasNepali || hasHan || hasKana;
  }
  if (targetLang === 'zh') {
    return hasViDiacritics || hasMyanmar || hasNepali || hasKana;
  }
  return false;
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

const MAJOR_MUNICIPALITY_ROMAJI: Array<[string, string]> = [
  ['千代田区', 'Chiyoda-ku '],
  ['中央区', 'Chuo-ku '],
  ['港区', 'Minato-ku '],
  ['新宿区', 'Shinjuku-ku '],
  ['文京区', 'Bunkyo-ku '],
  ['台東区', 'Taito-ku '],
  ['墨田区', 'Sumida-ku '],
  ['江東区', 'Koto-ku '],
  ['品川区', 'Shinagawa-ku '],
  ['目黒区', 'Meguro-ku '],
  ['大田区', 'Ota-ku '],
  ['世田谷区', 'Setagaya-ku '],
  ['渋谷区', 'Shibuya-ku '],
  ['中野区', 'Nakano-ku '],
  ['杉並区', 'Suginami-ku '],
  ['豊島区', 'Toshima-ku '],
  ['北区', 'Kita-ku '],
  ['荒川区', 'Arakawa-ku '],
  ['板橋区', 'Itabashi-ku '],
  ['練馬区', 'Nerima-ku '],
  ['足立区', 'Adachi-ku '],
  ['葛飾区', 'Katsushika-ku '],
  ['江戸川区', 'Edogawa-ku '],
  ['横浜市', 'Yokohama-shi '],
  ['川崎市', 'Kawasaki-shi '],
  ['さいたま市', 'Saitama-shi '],
  ['千葉市', 'Chiba-shi '],
  ['船橋市', 'Funabashi-shi '],
  ['大阪市', 'Osaka-shi '],
  ['堺市', 'Sakai-shi '],
  ['京都市', 'Kyoto-shi '],
  ['神戸市', 'Kobe-shi '],
  ['名古屋市', 'Nagoya-shi '],
  ['福岡市', 'Fukuoka-shi '],
  ['北九州市', 'Kitakyushu-shi '],
  ['札幌市', 'Sapporo-shi '],
  ['仙台市', 'Sendai-shi '],
  ['広島市', 'Hiroshima-shi '],
];

function romanizeAddressSuffixes(addr: string): string {
  let s = addr;
  for (const [jp, rm] of MAJOR_MUNICIPALITY_ROMAJI) {
    if (s.includes(jp)) {
      s = s.replace(jp, rm);
    }
  }
  return s
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/丁目/g, '-')
    .replace(/番地|番/g, '-')
    .replace(/号室/g, ' Room')
    .replace(/号/g, '')
    .replace(/階/g, 'F')
    .replace(/ビル/g, ' Bldg.')
    .replace(/([一-龥ぁ-んァ-ン]+)区/g, '$1-ku ')
    .replace(/([一-龥ぁ-んァ-ン]+)市/g, '$1-shi ')
    .replace(/([一-龥ぁ-んァ-ン]+)町/g, '$1-cho ')
    .replace(/([一-龥ぁ-んァ-ン]+)村/g, '$1-mura ')
    .replace(/([一-龥ぁ-んァ-ン]+)県/g, '$1-ken ')
    .replace(/－|−/g, '-')
    .replace(/-+/g, '-')
    .replace(/-\s+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function cleanAsciiAddressFragment(raw: string): string {
  return raw
    .replace(/[^\x20-\x7E]/g, '')
    .replace(/(^|[\s,(])-(?:ku|shi|cho|mura|ken)\b\s*/gi, '$1')
    .replace(/\s+,/g, ',')
    .replace(/^,\s*/, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function translateWorkplaceEntryLocally(
  storeNameJa: string,
  addressJa: string,
  targetLang: NyukanBilingualLang
): { storeNameTranslated: string; addressTranslated: string } {
  const sJa = stripForeignAnnotationsFromJaText(storeNameJa);
  const aJa = stripForeignAnnotationsFromJaText(addressJa);

  if (targetLang === 'zh') {
    let addrZh = aJa;
    PREF_ROMAJI_MAP.forEach(([jp, , , zh]) => {
      addrZh = addrZh.replace(jp, zh);
    });
    return {
      storeNameTranslated: sJa ? `${sJa}（工作地点/店铺）` : '',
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
  const normalizedAddrEn = romanizeAddressSuffixes(addrBody);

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

  if (targetLang === 'id') {
    const asciiStore = sJa
      .replace(/支店|営業所/g, ' Cabang')
      .replace(/本店/g, ' Pusat')
      .replace(/店$/g, '')
      .replace(/[^\x20-\x7E]/g, '')
      .trim();
    const asciiAddr = cleanAsciiAddressFragment(
      prefEn ? `${normalizedAddrEn}, ${prefEn}, Jepang` : `${normalizedAddrEn}, Jepang`
    );
    return {
      storeNameTranslated: sJa ? (asciiStore ? `Cabang / Toko ${asciiStore}` : 'Cabang / Tempat Kerja') : '',
      addressTranslated: aJa ? asciiAddr : '',
    };
  }

  if (targetLang === 'ne') {
    const asciiStore = sJa
      .replace(/支店|営業所/g, ' Branch')
      .replace(/本店/g, ' Main Store')
      .replace(/店$/g, ' Store')
      .replace(/[^\x20-\x7E]/g, '')
      .trim();
    const asciiAddr = cleanAsciiAddressFragment(
      prefEn ? `${normalizedAddrEn}, ${prefEn}, Japan` : `${normalizedAddrEn}, Japan`
    );
    return {
      storeNameTranslated: sJa
        ? asciiStore
          ? `कार्यस्थल / शाखा (${asciiStore})`
          : 'कार्यस्थल / शाखा'
        : '',
      addressTranslated: aJa ? (asciiAddr ? `जापान (${asciiAddr})` : 'जापान') : '',
    };
  }

  if (targetLang === 'my') {
    const cleanStoreLabel = sJa
      .replace(/支店|営業所/g, ' Branch')
      .replace(/本店/g, ' Main Store')
      .replace(/店$/g, ' Store')
      .replace(/\s+/g, ' ')
      .trim();
    const asciiStore = cleanStoreLabel.replace(/[^\x20-\x7E]/g, '').trim();
    const enAddr = prefEn ? `${normalizedAddrEn}, ${prefEn}, Japan` : `${normalizedAddrEn}, Japan`;
    const asciiAddr = cleanAsciiAddressFragment(enAddr);
    return {
      storeNameTranslated: sJa
        ? asciiStore
          ? `ဆိုင် / အလုပ်နေရာ (${asciiStore})`
          : 'ဆိုင် / အလုပ်နေရာ (အလုပ်ရုံ)'
        : '',
      addressTranslated: aJa
        ? prefMy
          ? `${prefMy} (${asciiAddr || prefEn + ', Japan'})`
          : asciiAddr
          ? `ဂျပန်နိုင်ငံ (${asciiAddr})`
          : 'ဂျပန်နိုင်ငံ'
        : '',
    };
  }

  const asciiEnStore = sJa
    .replace(/支店|営業所/g, ' Branch')
    .replace(/本店/g, ' Main Store')
    .replace(/店$/g, ' Store')
    .replace(/[^\x20-\x7E]/g, '')
    .trim();
  const enFullAddr = prefEn
    ? `${normalizedAddrEn}, ${prefEn}, Japan`
    : normalizedAddrEn
    ? `${normalizedAddrEn}, Japan`
    : '';
  return {
    storeNameTranslated: sJa ? (asciiEnStore ? `${asciiEnStore} (Workplace)` : 'Workplace / Branch') : '',
    addressTranslated: cleanAsciiAddressFragment(enFullAddr),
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

function toHalfWidthAlnumAndHyphens(input: string): string {
  return String(input || '')
    .replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/[‐‑–—−－]/g, '-')
    .replace(/(\d|登)\s*ー\s*(\d)/g, '$1-$2')
    .trim();
}

function normalizePdfBrokenLabels(rawText: string): string {
  let s = String(rawText || '')
    .replace(/\r\n?/g, '\n')
    .replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/[‐‑–—−－]/g, '-')
    .replace(/(\d|登)\s*ー\s*(\d)/g, '$1-$2');

  // Rejoin Japanese field labels split by whitespace/newlines during PDF text extraction
  const brokenLabels: Array<[RegExp, string]> = [
    [/委\s*託\s*契\s*約\s*を\s*締\s*結\s*し\s*て\s*い\s*た\s*登\s*録\s*支\s*援\s*機\s*関/g, '委託契約を締結していた登録支援機関'],
    [/登\s*録\s*支\s*援\s*機\s*関/g, '登録支援機関'],
    [/特\s*定\s*技\s*能\s*所\s*属\s*機\s*関/g, '特定技能所属機関'],
    [/届\s*出\s*機\s*関/g, '届出機関'],
    [/機\s*関\s*の\s*氏\s*名\s*又\s*は\s*名\s*称/g, '機関の氏名又は名称'],
    [/氏\s*名\s*又\s*は\s*名\s*称/g, '氏名又は名称'],
    [/機\s*関\s*の\s*住\s*所/g, '機関の住所'],
    [/本\s*店\s*所\s*在\s*地/g, '本店所在地'],
    [/登\s*録\s*番\s*号/g, '登録番号'],
    [/法\s*人\s*番\s*号/g, '法人番号'],
    [/郵\s*便\s*番\s*号/g, '郵便番号'],
    [/電\s*話\s*番\s*号/g, '電話番号'],
    [/〒\s*\n+\s*(\d{3})\s*[-\s]?\s*(\d{4})/g, '〒$1-$2'],
    [/(\d{2})\s*登\s*[-]?\s*(\d{4,7})/g, '$1登-$2'],
  ];
  for (const [rx, rep] of brokenLabels) {
    s = s.replace(rx, rep);
  }
  return s;
}

function extractEntityFieldsFromBlockText(blockText: string): {
  registrationNumber: string;
  corporateNumber: string;
  name: string;
  postalCode: string;
  address: string;
  contactPerson: string;
  phone: string;
} {
  const lines = blockText
    .split('\n')
    .map((l) => l.replace(/\s+/g, ' ').trim())
    .filter(Boolean);

  let registrationNumber = '';
  let corporateNumber = '';
  let name = '';
  let postalCode = '';
  let address = '';
  let contactPerson = '';
  let phone = '';

  const stopLabelRx =
    /^(?:登録番号|法人番号|機関の氏名又は名称|氏名又は名称|郵便番号|機関の住所|所在地|住所|電話番号|担当者|個人・法人の別|代表者|備考|③|c\s|b\s|d\s)/;

  const isBoilerplateValue = (v: string) =>
    /^(?:登録番号|法人番号|機関の氏名又は名称|氏名又は名称|郵便番号|機関の住所|所在地|住所|電話番号|担当者|個人[・/]法人の別|法人|個人|（該当するもの.*）|\(該当.*\)|〒)$/i.test(
      v.trim()
    );

  // Registration number e.g. 24登-010987
  const regMatch = blockText.match(/(\d{2}登-\d{4,7})/);
  if (regMatch) {
    registrationNumber = regMatch[1];
  }

  for (let i = 0; i < lines.length; i += 1) {
    const line = lines[i];

    // 法人番号 (13 digits, possibly separated by spaces)
    if (!corporateNumber && /法人番号/.test(line)) {
      const candidateWindow = [line, lines[i + 1] || '', lines[i + 2] || ''].join(' ');
      const afterLabel = candidateWindow.replace(/.*?法人番号[^0-9]*/, '');
      const digitRuns = afterLabel.match(/(?:\d[\s‐-]*){13}/);
      if (digitRuns) {
        const d13 = digitRuns[0].replace(/\D/g, '');
        if (d13.length === 13) corporateNumber = d13;
      }
    }

    // 機関の氏名又は名称 / 氏名又は名称
    if (!name && /機関の氏名又は名称|氏名又は名称|登録支援機関名|受入企業名/.test(line)) {
      let val = line
        .replace(/^.*?(?:機関の氏名又は名称|氏名又は名称|登録支援機関名|受入企業名)\s*[:：]?\s*/, '')
        .replace(/^(?:（[^）]*）|\([^)]*\))\s*/g, '')
        .trim();
      if (!val || isBoilerplateValue(val)) {
        for (let k = i + 1; k <= Math.min(lines.length - 1, i + 3); k += 1) {
          const cand = lines[k].trim();
          if (cand && !isBoilerplateValue(cand) && !stopLabelRx.test(cand) && !/^\d{13}$/.test(cand)) {
            val = cand;
            break;
          }
        }
      }
      if (val && !isBoilerplateValue(val)) {
        name = val.replace(/\s*\(法人番号.*\)$/g, '').trim();
      }
    }

    // Postal code
    if (!postalCode) {
      const zm = line.match(/〒\s*(\d{3})\s*[-\s]?\s*(\d{4})/);
      if (zm) {
        postalCode = `${zm[1]}-${zm[2]}`;
      } else if (/郵便番号/.test(line)) {
        const nextZ = `${line} ${lines[i + 1] || ''}`.match(/(\d{3})\s*[-]\s*(\d{4})/);
        if (nextZ) postalCode = `${nextZ[1]}-${nextZ[2]}`;
      }
    }

    // Address (機関の住所 / 本店所在地 / 所在地 / 住所)
    if (!address && (/機関の住所|本店所在地|所在地|住所/.test(line) || /〒\s*\d{3}-\d{4}/.test(line))) {
      let addrVal = line
        .replace(/^.*?(?:機関の住所|本店所在地|所在地|住所)\s*[:：]?\s*/, '')
        .replace(/〒\s*\d{3}[-\s]?\d{4}\s*/, '')
        .replace(/^〒\s*/, '')
        .trim();
      if (!addrVal || isBoilerplateValue(addrVal) || /^\d{3}-\d{4}$/.test(addrVal)) {
        const collected: string[] = [];
        for (let k = i + 1; k <= Math.min(lines.length - 1, i + 3); k += 1) {
          const cand = lines[k].replace(/〒\s*\d{3}[-\s]?\d{4}\s*/, '').trim();
          if (!cand || stopLabelRx.test(cand) || isBoilerplateValue(cand)) break;
          if (/^0\d{1,4}-\d{1,4}-\d{3,4}$/.test(cand)) break;
          collected.push(cand);
          if (collected.join('').length >= 8 && !/[都道府県市区町村]$/.test(cand)) break;
        }
        addrVal = collected.join('');
      }
      if (addrVal && !isBoilerplateValue(addrVal)) {
        address = addrVal.replace(/^〒\s*\d{3}-\d{4}\s*/, '').trim();
      }
    }

    // Contact person
    if (!contactPerson && /担当者(?:氏名)?/.test(line)) {
      let cVal = line.replace(/^.*?担当者(?:氏名)?\s*[:：]?\s*/, '').trim();
      if (!cVal && lines[i + 1] && !stopLabelRx.test(lines[i + 1])) {
        cVal = lines[i + 1].trim();
      }
      if (cVal && !isBoilerplateValue(cVal)) {
        contactPerson = cVal;
      }
    }

    // Phone
    if (!phone && /電話番号|TEL/i.test(line)) {
      const pm = `${line} ${lines[i + 1] || ''}`.match(/(0\d{1,4}-\d{1,4}-\d{3,4})/);
      if (pm) phone = pm[1];
    }
  }

  // Fallback phone inside block
  if (!phone) {
    const pm = blockText.match(/\b(0\d{1,4}-\d{1,4}-\d{3,4})\b/);
    if (pm) phone = pm[1];
  }

  // Fallback organization/company name if label wasn't adjacent
  if (!name) {
    const compLine = lines.find(
      (l) =>
        /(?:株式会社|有限会社|合同会社|社会福祉法人|医療法人|協同組合|一般社団法人|NPO法人)/.test(
          l
        ) && !/登録支援機関|届出機関|受入機関/.test(l)
    );
    if (compLine) name = compLine.trim();
  }

  return { registrationNumber, corporateNumber, name, postalCode, address, contactPerson, phone };
}

export function extractCompanyAndSupportFromTextLocal(
  rawText: string,
  fileName = ''
): {
  company: Partial<NyukanCompanyMaster>;
  supportOrg: Partial<RegisteredSupportOrgMaster>;
} {
  const norm = normalizePdfBrokenLabels(rawText);
  const company: Partial<NyukanCompanyMaster> = { aliases: [], sourceFileName: fileName };
  const supportOrg: Partial<RegisteredSupportOrgMaster> = { sourceFileName: fileName };

  // Locate block boundaries
  const supportStartRx =
    /(?:c\s*委託契約を締結していた登録支援機関|委託契約を締結していた登録支援機関|委託契約を締結した登録支援機関|c\s*登録支援機関|登録支援機関（.*委託)/i;
  const companyStartRx =
    /(?:③\s*届出機関|特定技能所属機関（受入機関）|特定技能所属機関|届出機関（受入機関）|^届出機関\b)/im;

  const supMatch = norm.match(supportStartRx);
  const compMatch = norm.match(companyStartRx);

  let supportBlock = '';
  let companyBlock = '';

  const supIdx = supMatch?.index ?? -1;
  const compIdx = compMatch?.index ?? -1;

  if (supIdx >= 0) {
    const endIdx = compIdx > supIdx ? compIdx : Math.min(norm.length, supIdx + 1600);
    supportBlock = norm.slice(supIdx, endIdx);
  } else {
    // Fallback: look for registration number e.g. 24登-010987 (common in 3-1-2 / 3-3-2 / 支援計画書)
    const regLoc = norm.match(/(\d{2}登-\d{4,7})/);
    if (regLoc?.index !== undefined) {
      const start = Math.max(0, regLoc.index - 250);
      const end =
        compIdx > regLoc.index ? compIdx : Math.min(norm.length, regLoc.index + 900);
      supportBlock = norm.slice(start, end);
    }
  }

  if (compIdx >= 0) {
    const endIdx = supIdx > compIdx ? supIdx : Math.min(norm.length, compIdx + 1800);
    companyBlock = norm.slice(compIdx, endIdx);
  }

  if (supportBlock) {
    const parsedSup = extractEntityFieldsFromBlockText(supportBlock);
    if (parsedSup.registrationNumber) supportOrg.registrationNumber = parsedSup.registrationNumber;
    if (parsedSup.corporateNumber) supportOrg.corporateNumber = parsedSup.corporateNumber;
    if (parsedSup.name) supportOrg.organizationName = parsedSup.name;
    if (parsedSup.postalCode) supportOrg.postalCode = parsedSup.postalCode;
    if (parsedSup.address) supportOrg.address = parsedSup.address;
    if (parsedSup.phone) supportOrg.phone = parsedSup.phone;
  }

  if (companyBlock) {
    const parsedComp = extractEntityFieldsFromBlockText(companyBlock);
    if (parsedComp.corporateNumber) company.corporateNumber = parsedComp.corporateNumber;
    if (parsedComp.name) company.companyName = parsedComp.name;
    if (parsedComp.postalCode) company.postalCode = parsedComp.postalCode;
    if (parsedComp.address) company.address = parsedComp.address;
    if (parsedComp.contactPerson) company.contactPerson = parsedComp.contactPerson;
    if (parsedComp.phone) company.phone = parsedComp.phone;
  }

  return { company, supportOrg };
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
    const d = toHalfWidthAlnumAndHyphens(v).replace(/\D/g, '');
    return d.length === 13 ? d : '';
  };

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    let section: 'person' | 'support' | 'company' = 'person';

    for (let r = 0; r < rows.length; r += 1) {
      const cells = (rows[r] || []).map((c) =>
        normalizePdfBrokenLabels(String(c ?? '').replace(/\s+/g, ' ').trim())
      );
      const joined = cells.join(' ');
      if (/登録支援機関|c\s*登録支援|委託契約を締結していた登録支援機関/i.test(joined)) {
        section = 'support';
      } else if (/届出機関|③\s*届出|受入機関|特定技能所属機関/i.test(joined)) {
        section = 'company';
      }

      // Row-level registration number detection even when label is on previous row
      const rowRegMatch = toHalfWidthAlnumAndHyphens(joined).match(/(\d{2}登-\d{4,7})/);
      if (rowRegMatch && !supportOrg.registrationNumber) {
        supportOrg.registrationNumber = rowRegMatch[0];
        if (section === 'person') section = 'support';
      }

      for (let c = 0; c < cells.length; c += 1) {
        const label = cells[c];
        if (!label) continue;
        const rightVal =
          cells
            .slice(c + 1, Math.min(cells.length, c + 15))
            .find((v) => v && !/^(?:法人番号|郵便番号|住所|電話番号|担当者|登録番号|氏名|〒)$/.test(v)) ||
          '';

        if (/登録番号/.test(label)) {
          const m = toHalfWidthAlnumAndHyphens(rightVal || joined).match(/\d{2}登-?\d{4,7}/);
          if (m && !supportOrg.registrationNumber) {
            supportOrg.registrationNumber = m[0];
          }
        }

        if (/法人番号/.test(label)) {
          const rowDigits = cells
            .slice(c + 1)
            .map((v) => toHalfWidthAlnumAndHyphens(v).replace(/\D/g, ''))
            .join('');
          const d = digits13(rightVal || joined) || (rowDigits.length === 13 ? rowDigits : '');
          if (d) {
            if (section === 'support' && !supportOrg.corporateNumber) {
              supportOrg.corporateNumber = d;
            } else if (!company.corporateNumber) {
              company.corporateNumber = d;
            }
          }
        }

        if (/機関の氏名又は名称|氏名又は名称|企業名|受入企業名/.test(label) && rightVal) {
          if (section === 'support' && !supportOrg.organizationName) {
            supportOrg.organizationName = rightVal;
          } else if (section !== 'support' && !company.companyName) {
            company.companyName = rightVal;
          }
        }

        if ((/郵便番号/.test(label) || /^〒$/.test(label)) && (rightVal || joined)) {
          const zipSrc = toHalfWidthAlnumAndHyphens(rightVal || joined);
          const z = zipSrc.match(/\d{3}-?\d{4}/)?.[0] || '';
          const fmtZ = z.replace(/^(\d{3})(\d{4})$/, '$1-$2');
          if (fmtZ) {
            if (section === 'support' && !supportOrg.postalCode) {
              supportOrg.postalCode = fmtZ;
            } else if (section !== 'support' && !company.postalCode) {
              company.postalCode = fmtZ;
            }
          }
        }

        if (/機関の住所|所在地|住所（本店）|^住所/.test(label) && rightVal) {
          const cleanAddr = rightVal.replace(/^〒\s*\d{3}-?\d{4}\s*/, '').trim();
          if (cleanAddr) {
            if (section === 'support' && !supportOrg.address) {
              supportOrg.address = cleanAddr;
            } else if (section !== 'support' && !company.address) {
              company.address = cleanAddr;
            }
          }
        }

        if (/担当者/.test(label) && rightVal && section !== 'support' && !company.contactPerson) {
          company.contactPerson = rightVal;
        }

        if (/電話番号/.test(label) && rightVal) {
          const cleanPhone = toHalfWidthAlnumAndHyphens(rightVal);
          if (section === 'support' && !supportOrg.phone) {
            supportOrg.phone = cleanPhone;
          } else if (section !== 'support' && !company.phone) {
            company.phone = cleanPhone;
          }
        }
      }
    }
  }

  // Fallback to text parser over flattened workbook text if support org wasn't caught
  if (!supportOrg.organizationName || !supportOrg.registrationNumber) {
    const plain = workbookBufferToPlainText(buffer);
    const textFallback = extractCompanyAndSupportFromTextLocal(plain, fileName);
    if (!supportOrg.registrationNumber && textFallback.supportOrg.registrationNumber) {
      supportOrg.registrationNumber = textFallback.supportOrg.registrationNumber;
    }
    if (!supportOrg.corporateNumber && textFallback.supportOrg.corporateNumber) {
      supportOrg.corporateNumber = textFallback.supportOrg.corporateNumber;
    }
    if (!supportOrg.organizationName && textFallback.supportOrg.organizationName) {
      supportOrg.organizationName = textFallback.supportOrg.organizationName;
    }
    if (!supportOrg.postalCode && textFallback.supportOrg.postalCode) {
      supportOrg.postalCode = textFallback.supportOrg.postalCode;
    }
    if (!supportOrg.address && textFallback.supportOrg.address) {
      supportOrg.address = textFallback.supportOrg.address;
    }
    if (!supportOrg.phone && textFallback.supportOrg.phone) {
      supportOrg.phone = textFallback.supportOrg.phone;
    }
    if (!company.corporateNumber && textFallback.company.corporateNumber) {
      company.corporateNumber = textFallback.company.corporateNumber;
    }
    if (!company.companyName && textFallback.company.companyName) {
      company.companyName = textFallback.company.companyName;
    }
    if (!company.postalCode && textFallback.company.postalCode) {
      company.postalCode = textFallback.company.postalCode;
    }
    if (!company.address && textFallback.company.address) {
      company.address = textFallback.company.address;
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
    let phoneCol = -1;
    let headerRow = -1;

    for (let r = 0; r < rows.length; r += 1) {
      const cells = (rows[r] || []).map((c) => String(c ?? '').replace(/\s+/g, ' ').trim());
      const foundNameCol = cells.findIndex(
        (c) => /事業所の名称|営業所の名称|店舗名|就業の場所/.test(c) && !/母国語|対訳|翻訳/.test(c)
      );
      const foundAddrCol = cells.findIndex(
        (c) => (/所在地|住所/.test(c) || /^住所/.test(c)) && !/母国語|対訳|翻訳|本店/.test(c)
      );
      const foundPhoneCol = cells.findIndex((c) => /連絡先|電話番号|TEL/i.test(c));
      if (foundNameCol >= 0 && foundAddrCol >= 0 && foundAddrCol !== foundNameCol) {
        headerRow = r;
        nameCol = foundNameCol;
        addrCol = foundAddrCol;
        phoneCol = foundPhoneCol;
        break;
      }
    }

    if (headerRow >= 0) {
      for (let r = headerRow + 1; r < rows.length; r += 1) {
        const row = rows[r] || [];
        const joined = row.map((c) => String(c ?? '').trim()).join(' ');
        if (/上記.*確認|本人署名|特定技能外国人署名|記載要領/.test(joined)) break;
        const rawStore = String(row[nameCol] ?? '').trim();
        const rawAddr = String(row[addrCol] ?? '').trim();
        const rawPhone = phoneCol >= 0 ? String(row[phoneCol] ?? '').trim() : '';
        if (!rawStore && !rawAddr) continue;
        if (/^(?:氏名|No\.?|番号|備考|日本語|母国語対訳|対訳)$/i.test(rawStore)) continue;
        if (/^(?:日本語|母国語対訳|対訳)$/i.test(rawAddr)) continue;
        const storeNameJa = stripForeignAnnotationsFromJaText(rawStore);
        const addressJa = stripForeignAnnotationsFromJaText(rawAddr);
        if (!storeNameJa && !addressJa) continue;
        const translated = translateWorkplaceEntryLocally(storeNameJa, addressJa, targetLang);
        entries.push({
          id: `wp_${Date.now()}_${entries.length}`,
          storeNameJa,
          addressJa,
          storeNameTranslated: translated.storeNameTranslated,
          addressTranslated: translated.addressTranslated,
          phone: /^(?:電話番号|連絡先|TEL)$/i.test(rawPhone) ? '' : rawPhone,
        });
      }
    }
  }

  return entries;
}

const WORKPLACE_CACHE_STORAGE_KEY = 'tokutei_crm_nyukan_workplaces_v1';

function normalizeWorkplaceCompanyCacheKey(companyName = ''): string {
  return normalizeCompanyMatchKey(companyName) || String(companyName || '').trim().toLowerCase();
}

export function loadSavedCompanyWorkplaces(companyName = ''): WorkplaceLocationEntry[] {
  if (typeof localStorage === 'undefined') return [];
  const key = normalizeWorkplaceCompanyCacheKey(companyName);
  if (!key) return [];
  try {
    const raw = localStorage.getItem(WORKPLACE_CACHE_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as Record<string, WorkplaceLocationEntry[]>;
    if (!parsed || typeof parsed !== 'object') return [];
    if (Array.isArray(parsed[key])) return parsed[key];
    // Fuzzy fallback match on stored keys
    for (const [k, list] of Object.entries(parsed)) {
      if ((k.includes(key) || key.includes(k)) && Array.isArray(list)) {
        return list;
      }
    }
    return [];
  } catch {
    return [];
  }
}

export function saveCompanyWorkplaces(
  companyName: string,
  workplaces: WorkplaceLocationEntry[]
): void {
  if (typeof localStorage === 'undefined') return;
  const key = normalizeWorkplaceCompanyCacheKey(companyName);
  if (!key) return;
  try {
    const raw = localStorage.getItem(WORKPLACE_CACHE_STORAGE_KEY);
    const parsed = raw ? (JSON.parse(raw) as Record<string, WorkplaceLocationEntry[]>) : {};
    const nextMap = parsed && typeof parsed === 'object' ? { ...parsed } : {};
    nextMap[key] = workplaces;
    localStorage.setItem(WORKPLACE_CACHE_STORAGE_KEY, JSON.stringify(nextMap));
  } catch {
    // ignore storage quota
  }
}

