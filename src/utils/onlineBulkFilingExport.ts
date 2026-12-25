import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import type {
  NyukanCompanyMaster,
  NyukanTemplateMeta,
  RegisteredSupportOrgMaster,
  ResignationRecord,
} from '../types/crm';
import {
  DEFAULT_NYUKAN_REASON_CODE,
  addDaysToYmd,
  getJstTodayYmd,
  getResignationCompanyLabel,
  hasUnconfirmedResignationDate,
  normalizeAndAutoComputeResignationDates,
  normalizeFlexibleDateToYmd,
  normalizeNyukanJobCategoryForExport,
  requiresForm34ForReason,
} from './resignationHelpers';
import { findMatchingCompanyMaster } from './nyukanHelpers';
import {
  getOfficialNyukanTemplateBuffer,
  loadNyukanTemplateMetaMap,
  removeOfficialNyukanTemplate,
  saveOfficialNyukanTemplate,
} from './nyukanTemplateStorage';

export const ONLINE_BULK_TEMPLATE_TYPE = 'online-bulk' as const;
export const ONLINE_BULK_TARGET_SHEET_NAME = '届出(一括)';
export const ONLINE_BULK_START_ROW = 21;

export type OnlineBulkIssueKey =
  | 'missing_resignation_date'
  | 'visa_expired'
  | 'invalid_card_number'
  | 'missing_alphabet_name'
  | 'missing_address'
  | 'missing_birth_date';

export interface OnlineBulkIssueReason {
  key: OnlineBulkIssueKey;
  labelJa: string;
  labelVi: string;
  detail: string;
}

export interface OnlineBulkExportItem {
  record: ResignationRecord;
  companyName: string;
  corporateNumber: string;
  industry: string;
  jobCategory: string;
  cardNumberNormalized: string;
  birthDate: string;
  resignationDate: string;
  resignationLegalDeadline: string;
  supportEndDate: string;
  supportEndLegalDeadline: string;
  needsForm34: boolean;
  reasonCode: string;
  visaExpiry: string;
  visaDaysLeft: number | null;
  isVisaExpiringSoon: boolean;
  isCompleted: boolean;
  supportOrgName: string;
}

export interface OnlineBulkExcludedItem {
  record: ResignationRecord;
  companyName: string;
  reasons: OnlineBulkIssueReason[];
}

export interface OnlineBulkAuditResult {
  todayYmd: string;
  exportable: OnlineBulkExportItem[];
  excludedIssues: OnlineBulkExcludedItem[];
  skippedNonOnline: ResignationRecord[];
  skippedCompletedCount: number;
}

export interface OnlineBulkTemplateInfo {
  targetSheetName: string;
  sheetNames: string[];
  hasColCVlookup: boolean;
  colCFormulaSample: string;
  reasonOptions: string[];
}

const PLACEHOLDER_RX = /^(?:要確認|未定|不明|未入力|なし|無|—|-+|n\/a|null|undefined)$/i;

// Half-width katakana → full-width katakana mapping (with dakuten / handakuten support)
const HALF_KANA_MAP: Record<string, string> = {
  'ｦ': 'ヲ', 'ｧ': 'ァ', 'ｨ': 'ィ', 'ｩ': 'ゥ', 'ｪ': 'ェ', 'ｫ': 'ォ',
  'ｬ': 'ャ', 'ｭ': 'ュ', 'ｮ': 'ョ', 'ｯ': 'ッ', 'ｰ': 'ー',
  'ｱ': 'ア', 'ｲ': 'イ', 'ｳ': 'ウ', 'ｴ': 'エ', 'ｵ': 'オ',
  'ｶ': 'カ', 'ｷ': 'キ', 'ｸ': 'ク', 'ｹ': 'ケ', 'ｺ': 'コ',
  'ｻ': 'サ', 'ｼ': 'シ', 'ｽ': 'ス', 'ｾ': 'セ', 'ｿ': 'ソ',
  'ﾀ': 'タ', 'ﾁ': 'チ', 'ﾂ': 'ツ', 'ﾃ': 'テ', 'ﾄ': 'ト',
  'ﾅ': 'ナ', 'ﾆ': 'ニ', 'ﾇ': 'ヌ', 'ﾈ': 'ネ', 'ﾉ': 'ノ',
  'ﾊ': 'ハ', 'ﾋ': 'ヒ', 'ﾌ': 'フ', 'ﾍ': 'ヘ', 'ﾎ': 'ホ',
  'ﾏ': 'マ', 'ﾐ': 'ミ', 'ﾑ': 'ム', 'ﾒ': 'メ', 'ﾓ': 'モ',
  'ﾔ': 'ヤ', 'ﾕ': 'ユ', 'ﾖ': 'ヨ',
  'ﾗ': 'ラ', 'ﾘ': 'リ', 'ﾙ': 'ル', 'ﾚ': 'レ', 'ﾛ': 'ロ',
  'ﾜ': 'ワ', 'ﾝ': 'ン',
  'ﾞ': '゛', 'ﾟ': '゜', '｡': '。', '｢': '「', '｣': '」', '､': '、', '･': '・',
};

const DAKUTEN_MAP: Record<string, string> = {
  'ｳ': 'ヴ', 'ｶ': 'ガ', 'ｷ': 'ギ', 'ｸ': 'グ', 'ｹ': 'ゲ', 'ｺ': 'ゴ',
  'ｻ': 'ザ', 'ｼ': 'ジ', 'ｽ': 'ズ', 'ｾ': 'ゼ', 'ｿ': 'ゾ',
  'ﾀ': 'ダ', 'ﾁ': 'ヂ', 'ﾂ': 'ヅ', 'ﾃ': 'デ', 'ﾄ': 'ド',
  'ﾊ': 'バ', 'ﾋ': 'ビ', 'ﾌ': 'ブ', 'ﾍ': 'ベ', 'ﾎ': 'ボ',
};

const HANDAKUTEN_MAP: Record<string, string> = {
  'ﾊ': 'パ', 'ﾋ': 'ピ', 'ﾌ': 'プ', 'ﾍ': 'ペ', 'ﾎ': 'ポ',
};

function convertHalfKanaToFull(input: string): string {
  let out = '';
  for (let i = 0; i < input.length; i += 1) {
    const ch = input[i];
    const next = input[i + 1];
    if (next === 'ﾞ' && DAKUTEN_MAP[ch]) {
      out += DAKUTEN_MAP[ch];
      i += 1;
    } else if (next === 'ﾟ' && HANDAKUTEN_MAP[ch]) {
      out += HANDAKUTEN_MAP[ch];
      i += 1;
    } else if (HALF_KANA_MAP[ch]) {
      out += HALF_KANA_MAP[ch];
    } else {
      out += ch;
    }
  }
  return out;
}

/**
 * Normalizes text to full-width (全角) Japanese-compatible characters and truncates to maxLen.
 * Used for columns L (≤90), P (≤26), and AA (≤80) in online taishoku.xlsx.
 */
export function toFullWidthText(raw: string | undefined, maxLen: number): string {
  const step1 = convertHalfKanaToFull(
    String(raw || '')
      .replace(/[\u00A0\u200B-\u200D\uFEFF]/g, ' ')
      .replace(/\r?\n/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
  );
  let out = '';
  for (const ch of step1) {
    const code = ch.charCodeAt(0);
    if (ch === ' ') {
      out += '\u3000';
    } else if (code >= 0x21 && code <= 0x7e) {
      out += String.fromCharCode(code + 0xfee0);
    } else {
      out += ch;
    }
  }
  return Array.from(out).slice(0, maxLen).join('');
}

export interface NormalizedAddressAA {
  value: string;
  originalLength: number;
  length: number;
  truncated: boolean;
  postalPrefixStripped: boolean;
  hasRemainingHalfWidth: boolean;
}

/**
 * Normalizes address / 番地等 for column AA according to 入管「列項目TBL_DATA」:
 * - Strips leading postal code (〒xxx-xxxx) since column X (郵便番号) must stay blank.
 * - Collapses all whitespace/newlines to a single full-width space (　).
 * - Converts half-width katakana, ASCII digits, letters, and symbols to full-width (全角).
 * - Normalizes Unicode hyphens/dashes to full-width －, and digit-sandwiched ー to － (preserving words like アパート/サンモール).
 * - Enforces ≤ 80 characters.
 */
export function normalizeAddressForColAA(
  raw: string | undefined,
  maxLen = 80
): NormalizedAddressAA {
  let s = String(raw || '')
    .replace(/[\u00A0\u200B-\u200D\uFEFF]/g, ' ')
    .replace(/\r?\n/g, ' ')
    .trim();

  // Strip leading postal mark/code if pasted into address (X column must remain blank)
  const postalRx = /^(?:〒\s*)?[0-9０-９]{3}\s*[-‐‑‒–—―−ー－]\s*[0-9０-９]{4}(?=\s|$|[^\d０-９])/;
  const hasLeadingPostal =
    /^〒/.test(s) || /^(?:〒\s*)?[0-9０-９]{3}[-‐‑‒–—―−ー－][0-9０-９]{4}\s+/.test(s);
  let postalPrefixStripped = false;
  if (hasLeadingPostal && postalRx.test(s)) {
    s = s.replace(postalRx, '').trim();
    postalPrefixStripped = true;
  }

  // Convert half-width kana + ASCII/symbols to full-width
  const full = toFullWidthText(s, Number.MAX_SAFE_INTEGER)
    // Normalize Unicode dash lookalikes to standard full-width hyphen-minus (－)
    .replace(/[\u2010-\u2015\u2212]/g, '－')
    // Convert prolonged sound mark (ー) to － ONLY when sandwiched between full-width digits
    .replace(/([０-９])ー([０-９])/g, '$1－$2')
    .replace(/([０-９])ー([０-９])/g, '$1－$2');

  const chars = Array.from(full);
  const truncated = chars.length > maxLen;
  const value = truncated ? chars.slice(0, maxLen).join('') : full;
  const hasRemainingHalfWidth = /[\u0020-\u007E\uFF61-\uFF9F]/.test(value);

  return {
    value,
    originalLength: chars.length,
    length: Array.from(value).length,
    truncated,
    postalPrefixStripped,
    hasRemainingHalfWidth,
  };
}

/**
 * Normalizes alphabet name for column O of online taishoku.xlsx:
 * trim, collapse all spaces, remove Japanese parenthesized annotations & diacritics,
 * convert full-width ASCII to half-width, strictly UPPERCASE half-width.
 */
export function toHalfWidthUpperAsciiName(raw: string | undefined): string {
  const cleaned = String(raw || '')
    .replace(/[\u00A0\u200B-\u200D\uFEFF]/g, ' ')
    // Convert full-width ASCII / full-width space first
    .replace(/[\uFF01-\uFF5E]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/\u3000/g, ' ')
    // Strip parenthesized annotations like （イエ ハイ ヘイン）
    .replace(/[（(][^）)]*[）)]/g, ' ')
    // Remove diacritics when present (e.g. NGUYỄN -> NGUYEN)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z\s\-']/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return cleaned;
}

/**
 * Resolves full-width name (全角≤26) for column P of online taishoku.xlsx.
 * Prefers embedded Japanese/kana name in parentheses if present; otherwise uses full-width uppercase.
 */
export function resolveFullWidthNameForColP(rawFullName: string | undefined, colOHalfAscii: string): string {
  const raw = String(rawFullName || '').trim();
  const parenMatch = raw.match(/[（(]([^）)]+)[）)]/);
  if (parenMatch && /[\u3040-\u30ff\u3400-\u9fff]/.test(parenMatch[1])) {
    return toFullWidthText(parenMatch[1], 26);
  }
  if (/[\u3040-\u30ff\u3400-\u9fff]/.test(raw)) {
    const jpOnly = raw.replace(/[A-Za-z0-9]/g, '').replace(/[（()）]/g, ' ');
    if (jpOnly.trim()) return toFullWidthText(jpOnly, 26);
  }
  return toFullWidthText(colOHalfAscii, 26);
}

/**
 * Splits YYYY-MM-DD into 8-digit half-width parts (YYYY, MM, DD).
 */
export function splitDate8HalfWidth(ymd: string | undefined): { y: string; m: string; d: string } | null {
  const norm = normalizeFlexibleDateToYmd(ymd);
  const m = norm.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  return { y: m[1], m: m[2], d: m[3] };
}

function computeDiffDays(fromYmd: string, toYmd: string): number | null {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fromYmd) || !/^\d{4}-\d{2}-\d{2}$/.test(toYmd)) {
    return null;
  }
  const [fy, fm, fd] = fromYmd.split('-').map(Number);
  const [ty, tm, td] = toYmd.split('-').map(Number);
  return Math.round((Date.UTC(ty, tm - 1, td) - Date.UTC(fy, fm - 1, fd)) / 86400000);
}

export interface NormalizedCardAB {
  value: string;
  isValid12: boolean;
  length: number;
  hadWhitespaceOrDashStripped: boolean;
}

/**
 * Normalizes Residence Card Number (在留カード番号) for column AB:
 * - Removes all whitespace (half-width, full-width, NBSP, tabs, newlines), zero-width chars, and dashes.
 * - Converts full-width alphanumerics to half-width uppercase ASCII.
 * - Validates strictly 12 half-width alphanumeric characters (/^[A-Z0-9]{12}$/).
 */
export function normalizeCardNumberForColAB(raw?: string): NormalizedCardAB {
  const orig = String(raw || '');
  const stripped = orig
    .replace(/[\s\u00A0\u200B-\u200D\uFEFF\u3000\-‐‑‒–—―−ー－]/g, '')
    .replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .toUpperCase()
    .trim();
  const isValid12 = /^[A-Z0-9]{12}$/.test(stripped);
  return {
    value: stripped,
    isValid12,
    length: stripped.length,
    hadWhitespaceOrDashStripped: orig.trim() !== stripped && orig.trim().length > 0,
  };
}

function normalizeCardNumber(raw?: string): string {
  return normalizeCardNumberForColAB(raw).value;
}

function hasAlphabetName(raw?: string): boolean {
  const ascii = toHalfWidthUpperAsciiName(raw);
  return /[A-Z]/.test(ascii);
}

function hasValidAddress(raw?: string): boolean {
  const s = normalizeAddressForColAA(raw).value.trim();
  if (!s || PLACEHOLDER_RX.test(s)) return false;
  return Array.from(s).length >= 4;
}

export function isResignationFilingCompleted(status?: string): boolean {
  const s = String(status || '').trim();
  return s === 'Hoàn tất' || s === '手続完了' || s === '手続き完了' || s === '完了';
}

/**
 * Evaluates resignation records for online bulk Excel export (電子申請).
 * Strictly separates valid exportable records from UI-only error/warning records.
 * By default (`includeCompleted = false`), completed records (手続完了 / Hoàn tất) are
 * completely excluded from BOTH exportable and error/warning lists.
 */
export function evaluateResignationsForOnlineBulkExport(params: {
  records: ResignationRecord[];
  companyMasters?: NyukanCompanyMaster[];
  supportOrgs?: RegisteredSupportOrgMaster[];
  todayYmd?: string;
  includeCompleted?: boolean;
}): OnlineBulkAuditResult {
  const {
    records,
    companyMasters = [],
    supportOrgs = [],
    todayYmd = getJstTodayYmd(),
    includeCompleted = false,
  } = params;

  const defaultSupportOrgName =
    supportOrgs.find((s) => s.isDefault)?.organizationName ||
    supportOrgs[0]?.organizationName ||
    '';
  const exportable: OnlineBulkExportItem[] = [];
  const excludedIssues: OnlineBulkExcludedItem[] = [];
  const skippedNonOnline: ResignationRecord[] = [];
  let skippedCompletedCount = 0;

  for (const rawRecord of records) {
    const rec = normalizeAndAutoComputeResignationDates(rawRecord);
    const method = String(rec.submissionMethod || '電子申請').trim();

    if (method !== '電子申請') {
      skippedNonOnline.push(rec);
      continue;
    }

    const isCompleted = isResignationFilingCompleted(rec.paperworkStatus);
    if (isCompleted) {
      skippedCompletedCount += 1;
      if (!includeCompleted) {
        continue;
      }
    }

    const matchedMaster = findMatchingCompanyMaster(rec.previousCompany, companyMasters);
    const companyName =
      matchedMaster?.companyName ||
      getResignationCompanyLabel(rec.previousCompany, 'jp') ||
      '';

    const reasons: OnlineBulkIssueReason[] = [];

    // 1. 退職日未定 / 無効
    const normResigDate = normalizeFlexibleDateToYmd(rec.resignationDate);
    if (hasUnconfirmedResignationDate(rec) || !normResigDate) {
      reasons.push({
        key: 'missing_resignation_date',
        labelJa: '退職日未定',
        labelVi: 'Chưa rõ ngày nghỉ việc',
        detail: String(rec.resignationDateRaw || rec.resignationDate || '未入力').trim(),
      });
    }

    // 2. 在留期限切れ
    const normVisaExpiry = normalizeFlexibleDateToYmd(rec.visaExpiry);
    const visaDaysLeft = normVisaExpiry ? computeDiffDays(todayYmd, normVisaExpiry) : null;
    if (normVisaExpiry && visaDaysLeft !== null && visaDaysLeft < 0) {
      reasons.push({
        key: 'visa_expired',
        labelJa: '在留期限切れ',
        labelVi: 'Hết hạn thẻ ngoại kiều',
        detail: `${normVisaExpiry}（${Math.abs(visaDaysLeft)}日超過）`,
      });
    }

    // 3. 在留カード番号 ≠ 12桁
    const normCard = normalizeCardNumber(rec.residenceCardNumber);
    if (!/^[A-Z0-9]{12}$/.test(normCard)) {
      reasons.push({
        key: 'invalid_card_number',
        labelJa: '在留カード番号≠12桁',
        labelVi: 'Số thẻ ngoại kiều ≠ 12 ký tự',
        detail: normCard ? `${normCard}（${normCard.length}桁）` : '未入力',
      });
    }

    // 4. 氏名（英字）不足
    if (!hasAlphabetName(rec.fullName)) {
      reasons.push({
        key: 'missing_alphabet_name',
        labelJa: '氏名英字不足',
        labelVi: 'Thiếu họ tên chữ cái Latin',
        detail: String(rec.fullName || '未入力').trim(),
      });
    }

    // 5. 住居地不足
    if (!hasValidAddress(rec.address)) {
      reasons.push({
        key: 'missing_address',
        labelJa: '住居地不足',
        labelVi: 'Thiếu địa chỉ cư trú',
        detail: String(rec.address || '未入力').trim(),
      });
    }

    // 6. 生年月日不足（Q/R/T/V 生年月日8桁に必須）
    const normBirthDate = normalizeFlexibleDateToYmd(rec.birthDate);
    if (!splitDate8HalfWidth(normBirthDate)) {
      reasons.push({
        key: 'missing_birth_date',
        labelJa: '生年月日不足',
        labelVi: 'Thiếu ngày sinh (8 chữ số)',
        detail: String(rec.birthDate || '未入力').trim(),
      });
    }

    if (reasons.length > 0) {
      excludedIssues.push({
        record: rec,
        companyName: companyName || '（企業未設定）',
        reasons,
      });
      continue;
    }

    const reasonCode = String(rec.resignationReasonCode || '').trim() || DEFAULT_NYUKAN_REASON_CODE;
    const needsForm34 = requiresForm34ForReason(reasonCode);
    const supportEndDate = normalizeFlexibleDateToYmd(rec.supportEndDate) || normResigDate;
    const supportEndLegalDeadline =
      normalizeFlexibleDateToYmd(rec.supportEndLegalDeadline) || addDaysToYmd(supportEndDate, 14);
    const industry = String(rec.industry || '').trim();
    const jobCategory = normalizeNyukanJobCategoryForExport(rec.jobCategory, rec.industry);

    exportable.push({
      record: rec,
      companyName,
      corporateNumber: matchedMaster?.corporateNumber || '',
      industry,
      jobCategory,
      cardNumberNormalized: normCard,
      birthDate: normBirthDate,
      resignationDate: normResigDate,
      resignationLegalDeadline: addDaysToYmd(normResigDate, 14),
      supportEndDate,
      supportEndLegalDeadline,
      needsForm34,
      reasonCode,
      visaExpiry: normVisaExpiry,
      visaDaysLeft,
      isVisaExpiringSoon: visaDaysLeft !== null && visaDaysLeft >= 0 && visaDaysLeft <= 60,
      isCompleted,
      supportOrgName: defaultSupportOrgName,
    });
  }

  exportable.sort((a, b) => {
    const cmp = a.companyName.localeCompare(b.companyName, 'ja');
    if (cmp !== 0) return cmp;
    return a.resignationDate.localeCompare(b.resignationDate);
  });

  excludedIssues.sort((a, b) => {
    if (b.reasons.length !== a.reasons.length) return b.reasons.length - a.reasons.length;
    return a.companyName.localeCompare(b.companyName, 'ja');
  });

  return {
    todayYmd,
    exportable,
    excludedIssues,
    skippedNonOnline,
    skippedCompletedCount,
  };
}

// ============================================================================
// OFFICIAL TEMPLATE STORAGE HELPERS (online taishoku.xlsx)
// ============================================================================

function normalizeSheetNameForMatch(name: string): string {
  return String(name || '')
    .replace(/（/g, '(')
    .replace(/）/g, ')')
    .replace(/\s+/g, '')
    .trim();
}

function findTargetSheetName(sheetNames: string[]): string | null {
  const exact = sheetNames.find((s) => s === ONLINE_BULK_TARGET_SHEET_NAME);
  if (exact) return exact;
  const targetNorm = normalizeSheetNameForMatch(ONLINE_BULK_TARGET_SHEET_NAME);
  return sheetNames.find((s) => normalizeSheetNameForMatch(s) === targetNorm) || null;
}

function decodeXmlAttr(val: string): string {
  return String(val || '')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

function escapeXmlText(val: string): string {
  return String(val || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function lettersToColIndex(letters: string): number {
  let col = 0;
  for (let i = 0; i < letters.length; i += 1) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col - 1;
}

function parseSheetRangeRef(
  wb: XLSX.WorkBook,
  rawRef: string,
  fallbackSheet: string
): string[] {
  const cleaned = rawRef.replace(/\$/g, '').trim();
  const bangIdx = cleaned.lastIndexOf('!');
  const sheetPart = bangIdx >= 0 ? cleaned.slice(0, bangIdx).replace(/^'|'$/g, '').replace(/''/g, "'") : fallbackSheet;
  const rangePart = bangIdx >= 0 ? cleaned.slice(bangIdx + 1) : cleaned;
  const ws = wb.Sheets[sheetPart];
  if (!ws) return [];
  let range: XLSX.Range;
  try {
    range = XLSX.utils.decode_range(rangePart.includes(':') ? rangePart : `${rangePart}:${rangePart}`);
  } catch {
    return [];
  }
  const values: string[] = [];
  const col = range.s.c;
  const maxR = Math.min(range.e.r, range.s.r + 300);
  for (let r = range.s.r; r <= maxR; r += 1) {
    const addr = XLSX.utils.encode_cell({ r, c: col });
    const cell = ws[addr] as XLSX.CellObject | undefined;
    const text = String(cell?.w ?? cell?.v ?? '').trim();
    if (text && !values.includes(text)) {
      values.push(text);
    }
  }
  return values;
}

function extractReasonOptionsFromTemplate(
  wb: XLSX.WorkBook,
  targetSheetName: string,
  targetSheetXml: string
): { reasonOptions: string[]; hasColCVlookup: boolean; colCFormulaSample: string } {
  const ws = wb.Sheets[targetSheetName];
  const c21 = ws ? (ws[`C${ONLINE_BULK_START_ROW}`] as XLSX.CellObject | undefined) : undefined;
  const xmlC21Match = targetSheetXml.match(
    new RegExp(
      `<c\\b[^>]*\\br="C${ONLINE_BULK_START_ROW}"[^>]*>[\\s\\S]*?<f\\b[^>]*>([\\s\\S]*?)<\\/f>[\\s\\S]*?<\\/c>`
    )
  );
  const colCFormulaSample = decodeXmlAttr(xmlC21Match?.[1] || String(c21?.f || '')).trim();
  const hasColCVlookup = /VLOOKUP/i.test(colCFormulaSample);
  const reasonOptions: string[] = [];

  const pushUnique = (items: string[]) => {
    for (const it of items) {
      const t = it.trim();
      if (t && !reasonOptions.includes(t)) reasonOptions.push(t);
    }
  };

  // 1. Primary source: VLOOKUP lookup table referenced by C21 in the template itself
  if (colCFormulaSample) {
    const vlookupMatch = colCFormulaSample.match(
      /VLOOKUP\s*\(\s*[^,]+,\s*('(?:[^']|'')+'![$A-Za-z0-9:]+|[^,]+![$A-Za-z0-9:]+|[$A-Za-z0-9:]+)\s*,/i
    );
    if (vlookupMatch?.[1]) {
      pushUnique(parseSheetRangeRef(wb, vlookupMatch[1], targetSheetName));
    }
  }

  // 2. Supplement from <dataValidation> covering B21
  if (reasonOptions.length === 0) {
    const dvRx = /<dataValidation\b([^>]*)>([\s\S]*?)<\/dataValidation>/g;
    let dvMatch: RegExpExecArray | null;
    while ((dvMatch = dvRx.exec(targetSheetXml)) !== null) {
      const attrs = dvMatch[1] || '';
      const body = dvMatch[2] || '';
      const sqref = attrs.match(/\bsqref="([^"]+)"/)?.[1] || '';
      const coversB21 = sqref
        .split(/\s+/)
        .some((part) => /^B21$|^B\d+:B\d+$|^[A-Z]+\d+:[A-Z]+\d+$/i.test(part) && (() => {
          if (/^B21$/i.test(part)) return true;
          try {
            const rg = XLSX.utils.decode_range(part);
            return rg.s.c <= 1 && rg.e.c >= 1 && rg.s.r <= 20 && rg.e.r >= 20;
          } catch {
            return false;
          }
        })());
      if (!coversB21) continue;
      const f1 = decodeXmlAttr(body.match(/<formula1>([\s\S]*?)<\/formula1>/)?.[1] || '').trim();
      if (!f1) continue;
      if (f1.startsWith('"') && f1.endsWith('"')) {
        pushUnique(f1.slice(1, -1).split(',').map((s) => s.trim()));
      } else {
        pushUnique(parseSheetRangeRef(wb, f1, targetSheetName));
      }
    }
  }

  return { reasonOptions, hasColCVlookup, colCFormulaSample };
}

/**
 * Inspects an online taishoku.xlsx ArrayBuffer to verify sheet 「届出(一括)」,
 * column C VLOOKUP formula, and valid 事由 options from the template's master sheet.
 */
export async function inspectOnlineBulkTemplateBuffer(
  templateBuffer: ArrayBuffer
): Promise<OnlineBulkTemplateInfo> {
  const wb = XLSX.read(templateBuffer, { type: 'array', cellFormula: true });
  const targetSheetName = findTargetSheetName(wb.SheetNames);
  if (!targetSheetName) {
    throw new Error(
      `テンプレート内にシート「${ONLINE_BULK_TARGET_SHEET_NAME}」が見つかりません（online taishoku.xlsx を選択してください）。`
    );
  }
  const zip = await JSZip.loadAsync(templateBuffer);
  const sheetXmlPath = await resolveSheetXmlPath(zip, targetSheetName);
  const sheetXml = sheetXmlPath ? await zip.file(sheetXmlPath)!.async('string') : '';
  const { reasonOptions, hasColCVlookup, colCFormulaSample } = extractReasonOptionsFromTemplate(
    wb,
    targetSheetName,
    sheetXml
  );
  return {
    targetSheetName,
    sheetNames: wb.SheetNames,
    hasColCVlookup,
    colCFormulaSample,
    reasonOptions,
  };
}

export function getSavedOnlineBulkTemplateMeta(): NyukanTemplateMeta | null {
  return loadNyukanTemplateMetaMap()[ONLINE_BULK_TEMPLATE_TYPE] || null;
}

export async function getSavedOnlineBulkTemplateBuffer(): Promise<ArrayBuffer | null> {
  return await getOfficialNyukanTemplateBuffer(ONLINE_BULK_TEMPLATE_TYPE);
}

export async function validateAndSaveOnlineBulkTemplate(
  file: File
): Promise<{ meta: NyukanTemplateMeta; info: OnlineBulkTemplateInfo }> {
  const buf = await file.arrayBuffer();
  const info = await inspectOnlineBulkTemplateBuffer(buf);
  const meta = await saveOfficialNyukanTemplate(ONLINE_BULK_TEMPLATE_TYPE, file);
  return { meta, info };
}

export async function removeSavedOnlineBulkTemplate(): Promise<void> {
  await removeOfficialNyukanTemplate(ONLINE_BULK_TEMPLATE_TYPE);
}

// ============================================================================
// REASON MAPPING FOR COLUMN B (事由)
// ============================================================================

export function resolveOnlineBulkReasonForColB(
  rawReasonCode: string | undefined,
  templateReasonOptions: string[],
  override?: string
): string {
  if (override && override.trim()) return override.trim();
  const raw = String(rawReasonCode || '').trim() || DEFAULT_NYUKAN_REASON_CODE;
  const rcNum = raw.match(/^(\d{2})/)?.[1] || '10';

  if (templateReasonOptions.length > 0) {
    const exactMatch = templateReasonOptions.find(
      (opt) => opt === raw || opt.startsWith(`${rcNum}.`) || opt === rcNum
    );
    if (exactMatch) return exactMatch;

    const pickByRx = (rx: RegExp) => templateReasonOptions.find((opt) => rx.test(opt));

    if (rcNum === '01') {
      const m = pickByRx(/期間満了|満了/);
      if (m) return m;
    } else if (rcNum === '02' || rcNum === '03' || rcNum === '04') {
      const m = pickByRx(/解雇|会社都合|事業主|機関.*都合|契約終了|受入れ終了|終了/);
      if (m) return m;
    } else if (rcNum === '06') {
      const m = pickByRx(/死亡/);
      if (m) return m;
    } else if (rcNum === '08') {
      const m = pickByRx(/行方不明|失踪/);
      if (m) return m;
    } else if (rcNum === '09') {
      const m = pickByRx(/解雇|懲戒/);
      if (m) return m;
    }

    const fallbackMatch =
      pickByRx(/退職/) ||
      pickByRx(/自己都合/) ||
      pickByRx(/離脱/) ||
      pickByRx(/契約.*終了|受入れ.*終了|終了/) ||
      templateReasonOptions[0];
    if (fallbackMatch) return fallbackMatch;
  }

  // Fallback only if template has no detectable list/VLOOKUP range
  if (rcNum === '01') return '契約期間満了';
  if (rcNum === '02') return '会社都合退職';
  if (rcNum === '06') return '死亡';
  if (rcNum === '08') return '行方不明';
  if (rcNum === '09') return '解雇';
  return '退職';
}

// ============================================================================
// STRICT RAW-XML OOXML PATCHER (PRESERVES 100% SHEETS, MERGES, BORDERS, VALIDATIONS, MASTER)
// ============================================================================

async function resolveSheetXmlPath(zip: JSZip, targetSheetName: string): Promise<string | null> {
  const wbFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbFile || !relsFile) return null;

  const workbookXml = await wbFile.async('string');
  const relsXml = await relsFile.async('string');

  const relMap = new Map<string, string>();
  const relRx = /<Relationship\b[^>]*>/g;
  let relM: RegExpExecArray | null;
  while ((relM = relRx.exec(relsXml)) !== null) {
    const tag = relM[0];
    const id = tag.match(/\bId="([^"]+)"/)?.[1];
    const target = tag.match(/\bTarget="([^"]+)"/)?.[1];
    if (id && target) {
      const normalized = target.startsWith('/')
        ? target.slice(1)
        : `xl/${target.replace(/^\/?xl\//, '')}`;
      relMap.set(id, normalized);
    }
  }

  const sheetRx = /<sheet\b[^>]*>/g;
  let shM: RegExpExecArray | null;
  const targetNorm = normalizeSheetNameForMatch(targetSheetName);
  while ((shM = sheetRx.exec(workbookXml)) !== null) {
    const tag = shM[0];
    const nameRaw = tag.match(/\bname="([^"]+)"/)?.[1];
    const rid = tag.match(/\br:id="([^"]+)"/)?.[1];
    if (!nameRaw || !rid) continue;
    const name = decodeXmlAttr(nameRaw);
    if (
      (name === targetSheetName || normalizeSheetNameForMatch(name) === targetNorm) &&
      relMap.has(rid)
    ) {
      return relMap.get(rid)!;
    }
  }
  return null;
}

/**
 * Sets or clears a single cell inside worksheet XML while preserving ALL original attributes
 * (including `s="..."` style index, borders, number format, fills, alignment, merges, validations).
 */
function patchCellPreservingStyle(
  xml: string,
  colLetters: string,
  rowNum1Based: number,
  value: string,
  clearToBlank = false
): string {
  const cellRef = `${colLetters}${rowNum1Based}`;
  const buildTag = (preservedAttrs: string): string => {
    // Keep all original attributes except `t` (data type)
    const attrsNoT = preservedAttrs
      .replace(/\s*\bt="[^"]*"/g, '')
      .replace(/\s+/g, ' ')
      .trim();
    const attrStr = attrsNoT ? ` ${attrsNoT}` : '';
    if (clearToBlank || value === '') {
      return `<c${attrStr}/>`;
    }
    return `<c${attrStr} t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(value)}</t></is></c>`;
  };

  // Case 1: Cell already exists (self-closing or non-empty)
  const existingCellRx = new RegExp(
    `<c\\b([^>]*?\\br="${cellRef}"(?:[^>/]|/(?!>))*)(?:/>|>(?:(?!</c>)[\\s\\S])*</c>)`
  );
  const existingMatch = xml.match(existingCellRx);
  if (existingMatch) {
    return xml.replace(existingCellRx, buildTag(existingMatch[1] || ''));
  }

  // If clearing a cell that does not even exist, leave XML untouched
  if (clearToBlank || value === '') {
    return xml;
  }

  const targetColIdx = lettersToColIndex(colLetters);
  const newCell = buildTag(`r="${cellRef}"`);

  // Case 2: Row exists as <row r="N" ...>...</row>
  const rowFullRx = new RegExp(`(<row\\b[^>]*\\br="${rowNum1Based}"(?:[^>/]|/(?!>))*>)(?![\\s\\S]*?\\/>)([\\s\\S]*?)(</row>)`);
  const rowMatch = xml.match(
    new RegExp(`(<row\\b[^>]*\\br="${rowNum1Based}"[^>]*?)(?:/>|>([\\s\\S]*?)</row>)`)
  );
  void rowFullRx;
  if (rowMatch) {
    const rawOpen = rowMatch[1];
    // Handle self-closing <row r="N" .../>
    const isSelfClosing = rowMatch[0].endsWith('/>') && !rowMatch[0].endsWith('</row>');
    if (isSelfClosing) {
      return xml.replace(rowMatch[0], `${rawOpen}>${newCell}</row>`);
    }
    const inner = rowMatch[2] || '';
    const cellRegex =
      /<c\b[^>]*?\br="([A-Z]+)\d+"(?:[^>/]|\/(?!>))*(?:\/>|>(?:(?!<\/c>)[\s\S])*<\/c>)/g;
    let insertPos = inner.length;
    let m: RegExpExecArray | null;
    while ((m = cellRegex.exec(inner)) !== null) {
      if (lettersToColIndex(m[1]) > targetColIdx) {
        insertPos = m.index;
        break;
      }
    }
    const updatedInner = inner.slice(0, insertPos) + newCell + inner.slice(insertPos);
    return xml.replace(rowMatch[0], `${rawOpen}>${updatedInner}</row>`);
  }

  // Case 3: Row missing — insert inside <sheetData> sorted by row number
  const sdMatch = xml.match(/(<sheetData\b[^>]*>)([\s\S]*?)(<\/sheetData>)/);
  if (sdMatch) {
    const sdInner = sdMatch[2];
    const rowScanRx = /<row\b[^>]*?\br="(\d+)"(?:[^>/]|\/(?!>))*(?:\/>|>[\s\S]*?<\/row>)/g;
    let insertPos = sdInner.length;
    let rm: RegExpExecArray | null;
    while ((rm = rowScanRx.exec(sdInner)) !== null) {
      if (Number(rm[1]) > rowNum1Based) {
        insertPos = rm.index;
        break;
      }
    }
    const newRow = `<row r="${rowNum1Based}">${newCell}</row>`;
    const nextSdInner = sdInner.slice(0, insertPos) + newRow + sdInner.slice(insertPos);
    return xml.replace(sdMatch[0], `${sdMatch[1]}${nextSdInner}${sdMatch[3]}`);
  }

  return xml;
}

function ensureFullCalcOnLoad(workbookXml: string): string {
  const calcRx = /<calcPr\b([^>]*?)\/?\s*>/;
  const match = workbookXml.match(calcRx);
  if (!match) {
    return workbookXml.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
  }
  const tag = match[0];
  if (/\bfullCalcOnLoad="1"/.test(tag)) return workbookXml;
  if (/\bfullCalcOnLoad="[^"]*"/.test(tag)) {
    return workbookXml.replace(tag, tag.replace(/\bfullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"'));
  }
  const isSelfClosing = tag.endsWith('/>');
  const nextTag = isSelfClosing
    ? tag.slice(0, -2) + ' fullCalcOnLoad="1"/>'
    : tag.slice(0, -1) + ' fullCalcOnLoad="1">';
  return workbookXml.replace(tag, nextTag);
}

export interface ParsedOnlineBulkRowTblData {
  colB: string;
  resigParts: { y: string; m: string; d: string };
  birthParts: { y: string; m: string; d: string };
  colJ: 'C698';
  colK: 'A016';
  colL: string;
  colM: 'A017';
  colN: 'CA61';
  colO: string;
  colP: string;
  colQ: 'C611';
  colX: '';
  colY: 'CA69_1';
  colZ: 'CA69';
  colAA: string;
  colAB: string;
  meta: {
    nameChanged: boolean;
    address: NormalizedAddressAA;
    card: NormalizedCardAB;
  };
}

/**
 * Single-source-of-truth TBL_DATA parser for a row of sheet 「届出(一括)」 (row 21+):
 * - O (氏名英字): trim, collapse spaces, half-width UPPERCASE.
 * - AA (番地等): full-width per 列項目TBL_DATA, ≤80 chars, leading postal prefix removed.
 * - AB (在留カード番号): strip all spaces/dashes, strictly 12-char half-width uppercase.
 * - X (郵便番号): ALWAYS blank ('') per 入管 instructions.
 */
export function parseOnlineBulkRowTblData(
  item: OnlineBulkExportItem,
  templateReasonOptions: string[] = [],
  reasonOverride?: string
): ParsedOnlineBulkRowTblData | null {
  const rec = item.record;
  const resigParts = splitDate8HalfWidth(item.resignationDate);
  const birthParts = splitDate8HalfWidth(item.birthDate);
  if (!resigParts || !birthParts) return null;

  const colB = resolveOnlineBulkReasonForColB(
    item.reasonCode,
    templateReasonOptions,
    reasonOverride
  );
  const colL = toFullWidthText(item.companyName, 90);
  const colO = toHalfWidthUpperAsciiName(rec.fullName);
  const colP = resolveFullWidthNameForColP(rec.fullName, colO);
  const address = normalizeAddressForColAA(rec.address, 80);
  const card = normalizeCardNumberForColAB(item.cardNumberNormalized || rec.residenceCardNumber);

  return {
    colB,
    resigParts,
    birthParts,
    colJ: 'C698',
    colK: 'A016',
    colL,
    colM: 'A017',
    colN: 'CA61',
    colO,
    colP,
    colQ: 'C611',
    colX: '', // Always blank per 入管 instructions (郵便番号)
    colY: 'CA69_1',
    colZ: 'CA69',
    colAA: address.value,
    colAB: card.value,
    meta: {
      nameChanged: String(rec.fullName || '') !== colO,
      address,
      card,
    },
  };
}

/**
 * Injects valid exportable records directly into the genuine 「online taishoku.xlsx」 template
 * starting at row 21 of sheet 「届出(一括)」.
 *
 * STRICT GUARANTEES:
 * - Preserves 100% of sheets, merges, borders, styles, data validations, and master sheets.
 * - Never creates custom tables or inserts extra sheets.
 * - Never overwrites column C's original VLOOKUP formula.
 * - Clears column X (郵便番号) to blank while preserving cell style/border.
 */
export async function buildOnlineBulkTemplateWorkbookBytes(params: {
  templateBuffer: ArrayBuffer;
  selectedItems: OnlineBulkExportItem[];
  reasonOverride?: string;
}): Promise<{ bytes: Uint8Array; info: OnlineBulkTemplateInfo; writtenRows: number }> {
  const { templateBuffer, selectedItems, reasonOverride } = params;
  const companyGroups = groupOnlineBulkItemsByCompany(selectedItems);
  if (companyGroups.length > 1) {
    throw new Error(
      `複数企業（${companyGroups.length}社）のデータを1つのテンプレートに混在出力することは禁止されています。`
    );
  }
  const info = await inspectOnlineBulkTemplateBuffer(templateBuffer);
  const zip = await JSZip.loadAsync(templateBuffer);
  const sheetPath = await resolveSheetXmlPath(zip, info.targetSheetName);
  if (!sheetPath) {
    throw new Error(`シート「${info.targetSheetName}」のXMLパスを解決できませんでした。`);
  }
  const sheetFile = zip.file(sheetPath);
  if (!sheetFile) {
    throw new Error(`シート「${info.targetSheetName}」のXMLファイルが存在しません。`);
  }

  let sheetXml = await sheetFile.async('string');
  let writtenRows = 0;

  selectedItems.forEach((item, idx) => {
    const parsed = parseOnlineBulkRowTblData(item, info.reasonOptions, reasonOverride);
    if (!parsed || !parsed.meta.card.isValid12) {
      return;
    }
    const rowNum = ONLINE_BULK_START_ROW + writtenRows;
    writtenRows += 1;

    // B: 事由
    sheetXml = patchCellPreservingStyle(sheetXml, 'B', rowNum, parsed.colB);
    // C: KEEP original VLOOKUP formula untouched!
    // D / F / H: 退職日 8桁半角 (YYYY / MM / DD)
    sheetXml = patchCellPreservingStyle(sheetXml, 'D', rowNum, parsed.resigParts.y);
    sheetXml = patchCellPreservingStyle(sheetXml, 'F', rowNum, parsed.resigParts.m);
    sheetXml = patchCellPreservingStyle(sheetXml, 'H', rowNum, parsed.resigParts.d);
    // J: C698
    sheetXml = patchCellPreservingStyle(sheetXml, 'J', rowNum, parsed.colJ);
    // K / L / M: A016 / 全角≤90 / A017
    sheetXml = patchCellPreservingStyle(sheetXml, 'K', rowNum, parsed.colK);
    sheetXml = patchCellPreservingStyle(sheetXml, 'L', rowNum, parsed.colL);
    sheetXml = patchCellPreservingStyle(sheetXml, 'M', rowNum, parsed.colM);
    // N: CA61
    sheetXml = patchCellPreservingStyle(sheetXml, 'N', rowNum, parsed.colN);
    // O / P: 半角英大文字 / 全角≤26
    sheetXml = patchCellPreservingStyle(sheetXml, 'O', rowNum, parsed.colO);
    sheetXml = patchCellPreservingStyle(sheetXml, 'P', rowNum, parsed.colP);
    // Q / R / T / V: C611 / 生年月日 8桁半角 (YYYY / MM / DD)
    sheetXml = patchCellPreservingStyle(sheetXml, 'Q', rowNum, parsed.colQ);
    sheetXml = patchCellPreservingStyle(sheetXml, 'R', rowNum, parsed.birthParts.y);
    sheetXml = patchCellPreservingStyle(sheetXml, 'T', rowNum, parsed.birthParts.m);
    sheetXml = patchCellPreservingStyle(sheetXml, 'V', rowNum, parsed.birthParts.d);
    // X: 郵便番号（入管指示により常に空欄）
    sheetXml = patchCellPreservingStyle(sheetXml, 'X', rowNum, '', true);
    // Y / Z / AA: CA69_1 / CA69 / 番地等 全角≤80
    sheetXml = patchCellPreservingStyle(sheetXml, 'Y', rowNum, parsed.colY);
    sheetXml = patchCellPreservingStyle(sheetXml, 'Z', rowNum, parsed.colZ);
    sheetXml = patchCellPreservingStyle(sheetXml, 'AA', rowNum, parsed.colAA);
    // AB: 在留カード番号 12桁半角
    sheetXml = patchCellPreservingStyle(sheetXml, 'AB', rowNum, parsed.colAB);
    void idx;
  });

  zip.file(sheetPath, sheetXml);

  // Trigger VLOOKUP recalculation when opened in Excel without altering any other XML
  const wbFile = zip.file('xl/workbook.xml');
  if (wbFile) {
    const wbXml = await wbFile.async('string');
    zip.file('xl/workbook.xml', ensureFullCalcOnLoad(wbXml));
  }

  const bytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return { bytes, info, writtenRows };
}

export interface OnlineBulkCompanyGroup {
  companyName: string;
  items: OnlineBulkExportItem[];
}

export function sanitizeCompanyFileNamePart(companyName: string): string {
  const cleaned = String(companyName || '')
    .trim()
    .replace(/[\\/:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^[._]+|[._]+$/g, '');
  return cleaned || '受入企業';
}

export function groupOnlineBulkItemsByCompany(
  items: OnlineBulkExportItem[]
): OnlineBulkCompanyGroup[] {
  const map = new Map<string, OnlineBulkExportItem[]>();
  for (const item of items) {
    const key = String(item.companyName || '').trim() || '（企業未設定）';
    const arr = map.get(key) || [];
    arr.push(item);
    map.set(key, arr);
  }
  return Array.from(map.entries())
    .map(([companyName, list]) => ({ companyName, items: list }))
    .sort((a, b) => a.companyName.localeCompare(b.companyName, 'ja'));
}

export function buildOnlineBulkExportFileName(
  todayYmd = getJstTodayYmd(),
  companyName?: string
): string {
  const stamp = todayYmd.replace(/-/g, '');
  if (companyName && companyName.trim()) {
    const safeComp = sanitizeCompanyFileNamePart(companyName);
    return `中長期在留者_受入れ届出_一括_${safeComp}_${stamp}.xlsx`;
  }
  return `中長期在留者_受入れ届出_一括_${stamp}.xlsx`;
}

function triggerXlsxDownload(bytes: Uint8Array, fileName: string): void {
  const blob = new Blob([bytes.buffer as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 1500);
}

/**
 * Exports a SINGLE company's valid records into the genuine 「online taishoku.xlsx」 template.
 * Strictly forbids mixing multiple companies into one file.
 */
export async function exportOnlineBulkFilingExcel(params: {
  selectedItems: OnlineBulkExportItem[];
  todayYmd?: string;
  reasonOverride?: string;
}): Promise<string> {
  const { selectedItems, todayYmd = getJstTodayYmd(), reasonOverride } = params;
  if (selectedItems.length === 0) {
    throw new Error('出力対象者が選択されていません。');
  }
  const groups = groupOnlineBulkItemsByCompany(selectedItems);
  if (groups.length > 1) {
    throw new Error(
      `複数企業（${groups.length}社）の混在出力は禁止されています。企業を1社に絞るか、「企業ごとに分けてDL」を使用してください。`
    );
  }
  const templateBuffer = await getSavedOnlineBulkTemplateBuffer();
  if (!templateBuffer) {
    throw new Error(
      '公式テンプレート「online taishoku.xlsx」が未登録です。先に「テンプレート選択・登録」から読み込んでください。'
    );
  }
  const targetGroup = groups[0];
  const { bytes } = await buildOnlineBulkTemplateWorkbookBytes({
    templateBuffer,
    selectedItems: targetGroup.items,
    reasonOverride,
  });
  const fileName = buildOnlineBulkExportFileName(todayYmd, targetGroup.companyName);
  triggerXlsxDownload(bytes, fileName);
  return fileName;
}

/**
 * Exports one separate 「online taishoku.xlsx」-based file per 受入企業.
 * Filename format: 中長期在留者_受入れ届出_一括_{企業名}_YYYYMMDD.xlsx
 */
export async function exportOnlineBulkFilingByCompany(params: {
  selectedItems: OnlineBulkExportItem[];
  todayYmd?: string;
  reasonOverride?: string;
}): Promise<Array<{ companyName: string; fileName: string; count: number }>> {
  const { selectedItems, todayYmd = getJstTodayYmd(), reasonOverride } = params;
  if (selectedItems.length === 0) {
    throw new Error('出力対象者が選択されていません。');
  }
  const templateBuffer = await getSavedOnlineBulkTemplateBuffer();
  if (!templateBuffer) {
    throw new Error(
      '公式テンプレート「online taishoku.xlsx」が未登録です。先に「テンプレート選択・登録」から読み込んでください。'
    );
  }
  const groups = groupOnlineBulkItemsByCompany(selectedItems);
  const results: Array<{ companyName: string; fileName: string; count: number }> = [];

  for (let i = 0; i < groups.length; i += 1) {
    const group = groups[i];
    const { bytes, writtenRows } = await buildOnlineBulkTemplateWorkbookBytes({
      templateBuffer,
      selectedItems: group.items,
      reasonOverride,
    });
    const fileName = buildOnlineBulkExportFileName(todayYmd, group.companyName);
    triggerXlsxDownload(bytes, fileName);
    results.push({ companyName: group.companyName, fileName, count: writtenRows });
    // Brief spacing so browsers do not drop sequential file downloads
    if (i < groups.length - 1) {
      await new Promise((resolve) => window.setTimeout(resolve, 260));
    }
  }

  return results;
}
