import * as XLSX from 'xlsx';
import type { Candidate, ChannelType } from '../types/crm';
import {
  extractKintoneIdAndCleanName,
  migrateCandidateRecord,
  normalizeCandidateVisaStatus,
  textMentionsKaigoFukushishiLicense,
} from './crmHelpers';
import { isInvalidDisplayName } from '../i18n/crmTranslations';
import { normalizeResignationNationality } from './resignationHelpers';
import {
  normalizeGraduationDateValue,
  normalizeSchoolNameClean,
} from './schoolInfoHelpers';

export interface ParsedExcelCandidateRow {
  rowKey: string;
  rowNumber: number;
  sheetName: string;
  rcStaff: string;
  hasSchoolColumn: boolean;
  candidateDraft: Candidate;
}

export interface ParsedExcelSheetPreview {
  sheetName: string;
  rawHeaders: string[];
  normalizedHeaders: string[];
  hasRcStaffColumn: boolean;
  hasSchoolColumn: boolean;
  rcStaffOptions: Array<{ value: string; count: number }>;
  defaultRcFilter: string; // 'DEYU' or 'ALL' or exact value
  rows: ParsedExcelCandidateRow[];
}

export interface ParsedExcelWorkbookPreview {
  fileName: string;
  sheets: ParsedExcelSheetPreview[];
}

export type ExcelRowMatchStatus = 'new' | 'merge' | 'skip';

export interface EvaluatedExcelImportRow {
  parsed: ParsedExcelCandidateRow;
  status: ExcelRowMatchStatus;
  matchedCandidate?: Candidate;
  matchedBy?: 'kintoneId' | 'name' | 'phone';
  fieldsToEnrich: Array<{ field: keyof Candidate; labelJa: string; value: string }>;
}

export interface ExecuteExcelImportResult {
  nextCandidates: Candidate[];
  nextSchoolStudents: Candidate[];
  addedRegularCount: number;
  addedSchoolCount: number;
  mergedCount: number;
  skippedCount: number;
}

export function normalizeCellText(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw)
    .replace(/^\uFEFF/, '')
    .replace(/\u0000/g, '')
    .normalize('NFKC')
    .replace(/[\u3000\s]+/g, ' ')
    .trim();
  return str;
}

export function normalizeHeaderName(raw: unknown): string {
  return normalizeCellText(raw);
}

export function normalizeHeaderLookupKey(raw: unknown): string {
  return normalizeHeaderName(raw)
    .toLowerCase()
    .replace(/[\s_\-\/()（）【】\[\]:：?？・,.、。]+/g, '');
}

export function normalizeJlptLevel(raw: unknown): string {
  const clean = normalizeCellText(raw);
  if (!clean) return '';
  const upper = clean.replace(/\s+/g, '').toUpperCase();
  const nMatch = upper.match(/^N([1-5])$/);
  if (nMatch) return `N${nMatch[1]}`;
  const inlineNMatch = clean.match(/\bN\s*([1-5])\b/i);
  if (inlineNMatch && clean.length <= 8) return `N${inlineNMatch[1]}`;
  return clean;
}

export function normalizeExcelGender(raw: unknown): string {
  const s = normalizeCellText(raw);
  if (!s) return '';
  if (/^(?:男|男性|male|m|nam)$/i.test(s)) return '男性';
  if (/^(?:女|女性|female|f|nữ|nu)$/i.test(s)) return '女性';
  return s;
}

export function normalizeExcelNationality(raw: unknown): string {
  const s = normalizeCellText(raw);
  if (!s) return '';
  const normalized = normalizeResignationNationality(s);
  if (normalized) return normalized;
  const lower = s.toLowerCase();
  if (/viet|việt/.test(lower)) return 'ベトナム';
  if (/nepal|ネパール/.test(lower)) return 'ネパール';
  if (/pakistan|パキスタン/.test(lower)) return 'パキスタン';
  if (/myanmar|ミャンマー/.test(lower)) return 'ミャンマー';
  if (/indonesia|インドネシア/.test(lower)) return 'インドネシア';
  if (/bangladesh|バングラデシュ/.test(lower)) return 'バングラデシュ';
  if (/sri\s*lanka|スリランカ/.test(lower)) return 'スリランカ';
  if (/philip|フィリピン/.test(lower)) return 'フィリピン';
  if (/china|中国/.test(lower)) return '中国';
  if (/cambodia|カンボジア/.test(lower)) return 'カンボジア';
  if (/india|インド(?!ネシア)/.test(lower)) return 'インド';
  return s;
}

export function normalizeExcelPhone(raw: unknown): string {
  const s = normalizeCellText(raw);
  if (!s) return '';
  const compact = s.replace(/\s+/g, '');
  // Excel sometimes drops leading 0 on 9-10 digit Japanese mobile numbers like 9012345678 / 8012345678 / 7012345678
  if (/^[789]0\d{8}$/.test(compact)) {
    return `0${compact}`;
  }
  return s;
}

function normPhoneKey(raw?: string): string {
  const digits = String(raw || '').replace(/\D/g, '');
  if (/^[789]0\d{8}$/.test(digits)) return `0${digits}`;
  return digits;
}

export function normalizeExcelFlexibleDateToYmd(raw: unknown): string {
  if (raw === null || raw === undefined || raw === '') return '';

  const pad2 = (n: number) => String(n).padStart(2, '0');
  const formatValidYmd = (y: number, m: number, d: number): string => {
    if (y < 1935 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return '';
    return `${y}-${pad2(m)}-${pad2(d)}`;
  };

  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return formatValidYmd(raw.getFullYear(), raw.getMonth() + 1, raw.getDate());
  }

  // Excel numeric serial date (e.g., 37708 -> 2003-03-28) vs YYYYMMDD integer (e.g., 20030328)
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    const intVal = Math.floor(raw);
    if (intVal >= 19350101 && intVal <= 21001231) {
      const s8 = String(intVal);
      if (s8.length === 8) {
        return formatValidYmd(
          Number(s8.slice(0, 4)),
          Number(s8.slice(4, 6)),
          Number(s8.slice(6, 8))
        );
      }
    }
    if (intVal >= 1000 && intVal <= 80000) {
      const parsed = XLSX.SSF?.parse_date_code?.(raw);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        return formatValidYmd(parsed.y, parsed.m, parsed.d);
      }
      const epochMs = Date.UTC(1899, 11, 30) + intVal * 86400000;
      const dt = new Date(epochMs);
      if (!Number.isNaN(dt.getTime())) {
        return formatValidYmd(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
      }
    }
    return '';
  }

  const s = normalizeCellText(raw);
  if (!s) return '';

  // Pure 8-digit YYYYMMDD like 20030328
  const m8 = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (m8) {
    return formatValidYmd(Number(m8[1]), Number(m8[2]), Number(m8[3]));
  }

  // Numeric string representing Excel serial date (4-5 digits like "37708")
  if (/^\d{4,5}(?:\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num >= 1000 && num <= 80000) {
      return normalizeExcelFlexibleDateToYmd(num);
    }
  }

  // YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD / YYYY年M月D日 (including ISO timestamps)
  const mYmd = s.match(/^(\d{4})\s*[.\-\/年]\s*(\d{1,2})\s*[.\-\/月]\s*(\d{1,2})日?(?:[T\s].*)?$/);
  if (mYmd) {
    return formatValidYmd(Number(mYmd[1]), Number(mYmd[2]), Number(mYmd[3]));
  }

  // DD.MM.YYYY / D.M.YYYY / DD/MM/YYYY / DD-MM-YYYY (e.g., 04.02.2004)
  const mDmy = s.match(/^(\d{1,2})\s*[.\-\/]\s*(\d{1,2})\s*[.\-\/]\s*(\d{4})(?:\s.*)?$/);
  if (mDmy) {
    let day = Number(mDmy[1]);
    let month = Number(mDmy[2]);
    const year = Number(mDmy[3]);
    if (month > 12 && day >= 1 && day <= 12) {
      const tmp = month;
      month = day;
      day = tmp;
    }
    return formatValidYmd(year, month, day);
  }

  // YYYY/MM or YYYY年M月 (for graduation month like 2026年3月 / 2026/03)
  const mYm = s.match(/^(\d{4})\s*[.\-\/年]\s*(\d{1,2})月?$/);
  if (mYm) {
    const y = Number(mYm[1]);
    const m = Number(mYm[2]);
    if (y >= 1935 && y <= 2100 && m >= 1 && m <= 12) {
      return `${y}-${pad2(m)}`;
    }
  }

  return s;
}

export function computeAgeFromYmd(birthYmd: string): string {
  const m = String(birthYmd || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const by = Number(m[1]);
  const bm = Number(m[2]);
  const bd = Number(m[3]);
  const jstNow = new Date(Date.now() + 9 * 3600000);
  const cy = jstNow.getUTCFullYear();
  const cm = jstNow.getUTCMonth() + 1;
  const cd = jstNow.getUTCDate();
  let age = cy - by;
  if (cm < bm || (cm === bm && cd < bd)) age -= 1;
  if (age < 15 || age > 80) return '';
  return String(age);
}

export function normalizeRcStaffCompareKey(raw: unknown): string {
  return normalizeCellText(raw)
    .replace(/[ュゅ]/g, 'ユ')
    .replace(/[ィぃ]/g, 'イ')
    .replace(/[\s・._-]+/g, '')
    .toLowerCase();
}

export function isDeyuRcStaff(raw: unknown): boolean {
  const key = normalizeRcStaffCompareKey(raw);
  if (!key) return false;
  return key.includes('デユウ') || key.includes('ディウ') || key === 'dieu';
}

export function normalizeExcelDedupeNameKey(raw?: string): string {
  return String(raw || '')
    .replace(/Đ/g, 'D')
    .replace(/đ/g, 'd')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[^a-z0-9\p{L}]+/gu, '');
}

export function normalizeKintoneMatchKey(raw?: string): string {
  return normalizeCellText(raw).toUpperCase().replace(/\s+/g, '');
}

const EXCEL_HEADER_TO_FIELD: Record<string, string> = {
  // Timestamp / Registration date
  タイムスタンプ: 'timestampDate',
  回答日時: 'timestampDate',
  送信日時: 'timestampDate',
  登録日: 'timestampDate',
  相談日: 'timestampDate',
  timestamp: 'timestampDate',

  // RC Staff
  rc担当: 'rcStaff',
  rc担当者: 'rcStaff',
  担当者: 'rcStaff',
  担当: 'rcStaff',
  rc: 'rcStaff',
  rcstaff: 'rcStaff',

  // Kintone ID
  kintone: 'kintoneId',
  kintoneid: 'kintoneId',
  エントリーno: 'kintoneId',
  エントリーナンバー: 'kintoneId',
  entryno: 'kintoneId',
  管理番号: 'kintoneId',
  応募id: 'kintoneId',
  id: 'kintoneId',

  // Name
  名前: 'name',
  お名前: 'name',
  氏名: 'name',
  フルネーム: 'name',
  候補者名: 'name',
  名前英語: 'name',
  氏名英語: 'name',
  名前ローマ字: 'name',
  氏名ローマ字: 'name',
  name: 'name',
  fullname: 'name',
  họtên: 'name',

  // Furigana
  フリガナ: 'furigana',
  ふりがな: 'furigana',
  カタカナ: 'furigana',
  furigana: 'furigana',

  // School
  学校名: 'schoolName',
  日本語学校: 'schoolName',
  日本語学校名: 'schoolName',
  在籍校: 'schoolName',
  出身校: 'schoolName',
  schoolname: 'schoolName',
  school: 'schoolName',

  // Graduation
  卒業予定: 'graduationDate',
  卒業年月: 'graduationDate',
  卒業予定日: 'graduationDate',
  卒業予定年月: 'graduationDate',
  卒業見込: 'graduationDate',
  卒業時期: 'graduationDate',
  卒業: 'graduationDate',
  graduationdate: 'graduationDate',

  // Gender
  性別: 'gender',
  gender: 'gender',
  giớitính: 'gender',

  // Nationality
  国籍: 'nationality',
  国: 'nationality',
  nationality: 'nationality',
  quốctịch: 'nationality',

  // Birth date
  生年月日: 'birthDate',
  誕生日: 'birthDate',
  birthdate: 'birthDate',
  dob: 'birthDate',
  ngàysinh: 'birthDate',

  // Age
  年齢: 'age',
  age: 'age',

  // JLPT
  jlpt: 'jlpt',
  日本語: 'jlpt',
  日本語レベル: 'jlpt',
  日本語能力: 'jlpt',
  日本語資格: 'jlpt',
  japaneselevel: 'jlpt',

  // Passed Exam / Tokutei
  特定技能: 'passedExam',
  特定技能資格: 'passedExam',
  特定技能試験: 'passedExam',
  特定技能合格: 'passedExam',
  合格済み試験: 'passedExam',
  合格試験: 'passedExam',
  取得資格: 'passedExam',
  保有資格: 'passedExam',
  資格: 'passedExam',
  試験合格: 'passedExam',
  passedexam: 'passedExam',

  // Desired Industry
  希望分野: 'desiredIndustry',
  希望職種: 'desiredIndustry',
  希望業種: 'desiredIndustry',
  職種: 'desiredIndustry',
  業種: 'desiredIndustry',
  希望業務: 'desiredIndustry',
  desiredindustry: 'desiredIndustry',

  // Desired Area
  希望エリア: 'desiredArea',
  希望勤務地: 'desiredArea',
  希望地域: 'desiredArea',
  勤務希望地: 'desiredArea',
  希望勤務エリア: 'desiredArea',
  希望都道府県: 'desiredArea',
  desiredarea: 'desiredArea',

  // Phone
  電話番号: 'phone',
  携帯番号: 'phone',
  電話: 'phone',
  tel: 'phone',
  phone: 'phone',
  sđt: 'phone',

  // Email
  メールアドレス: 'email',
  メール: 'email',
  email: 'email',
  mail: 'email',

  // Address
  住所: 'address',
  現住所: 'address',
  居住地: 'address',
  都道府県: 'address',
  address: 'address',

  // Visa
  在留資格: 'visaStatus',
  ビザ: 'visaStatus',
  ビザ種類: 'visaStatus',
  現在の在留資格: 'visaStatus',
  visastatus: 'visaStatus',

  visaexpiry: 'visaExpiry',
  在留期限: 'visaExpiry',
  ビザ期限: 'visaExpiry',

  // Start Date
  入社希望時期: 'startDate',
  入社希望: 'startDate',
  開始希望: 'startDate',
  就業希望時期: 'startDate',
  希望時期: 'startDate',
  就業可能時期: 'startDate',
  startdate: 'startDate',

  // Salary
  希望給与: 'salaryExpectation',
  希望月給: 'salaryExpectation',
  給与希望: 'salaryExpectation',
  salaryexpectation: 'salaryExpectation',

  // FB / SNS
  fb名: 'fbName',
  fbアカウント名: 'fbName',
  facebook名: 'fbName',
  sns: 'fbName',
  fbname: 'fbName',
  fburl: 'fbProfileUrl',
  fbリンク: 'fbProfileUrl',
  facebookurl: 'fbProfileUrl',
  fbprofileurl: 'fbProfileUrl',

  // Channel / PT
  経由: 'channel',
  チャネル: 'channel',
  流入経路: 'channel',
  応募経路: 'channel',
  channel: 'channel',
  pt提携: 'ptPartnerName',
  pt名: 'ptPartnerName',

  // Status & Memo
  ステータス: 'progressStatus',
  進捗ステータス: 'progressStatus',
  進捗: 'progressStatus',
  progressstatus: 'progressStatus',
  メモ: 'memo',
  備考: 'memo',
  相談内容: 'memo',
  その他: 'memo',
  質問要望: 'memo',
  自由記述: 'memo',
  memo: 'memo',
  notes: 'memo',
};

function resolveMappedFieldFromHeader(rawHeader: unknown): string {
  const cleanHeader = normalizeHeaderName(rawHeader);
  if (!cleanHeader) return '';
  const compact = normalizeHeaderLookupKey(cleanHeader);
  if (EXCEL_HEADER_TO_FIELD[compact]) return EXCEL_HEADER_TO_FIELD[compact];

  // Fuzzy prefix/contains match for verbose Google Form questions (e.g. "希望する業種（複数選択可）")
  if (compact.includes('タイムスタンプ') || compact.includes('timestamp')) return 'timestampDate';
  if (compact.includes('rc担当') || compact === '担当') return 'rcStaff';
  if (compact.includes('kintone') || compact.includes('エントリーno')) return 'kintoneId';
  if (compact.includes('学校名') || compact.includes('日本語学校')) return 'schoolName';
  if (compact.includes('卒業')) return 'graduationDate';
  if (compact.includes('生年月日') || compact.includes('誕生日')) return 'birthDate';
  if (compact.includes('jlpt') || compact.includes('日本語レベル') || compact.includes('日本語資格')) {
    return 'jlpt';
  }
  if (compact.includes('特定技能') || compact.includes('合格') || compact.includes('取得資格')) {
    return 'passedExam';
  }
  if (compact.includes('希望分野') || compact.includes('希望職種') || compact.includes('希望業種')) {
    return 'desiredIndustry';
  }
  if (
    compact.includes('希望エリア') ||
    compact.includes('希望勤務地') ||
    compact.includes('希望地域') ||
    compact.includes('勤務地')
  ) {
    return 'desiredArea';
  }
  if (compact.includes('電話') || compact.includes('tel') || compact.includes('phone')) {
    return 'phone';
  }
  if (compact.includes('メール') || compact.includes('mail')) return 'email';
  if (compact.includes('住所') || compact.includes('都道府県')) return 'address';
  if (compact.includes('在留資格') || compact.includes('ビザ種類')) return 'visaStatus';
  if (compact.includes('在留期限') || compact.includes('ビザ期限')) return 'visaExpiry';
  if (compact.includes('入社希望') || compact.includes('開始時期') || compact.includes('就業希望')) {
    return 'startDate';
  }
  if (compact.includes('名前') || compact.includes('氏名')) return 'name';
  if (compact.includes('性別')) return 'gender';
  if (compact.includes('国籍')) return 'nationality';
  if (compact.includes('備考') || compact.includes('メモ') || compact.includes('相談内容')) {
    return 'memo';
  }
  return '';
}

function mapExplicitExcelChannel(rawChannel: string): ChannelType | '' {
  const s = normalizeCellText(rawChannel).toLowerCase();
  if (!s) return '';
  if (/学校|留学|school/.test(s)) return 'school';
  if (/pt|パートナー|提携/.test(s)) return 'pt';
  if (/line|ライン/.test(s)) return 'line';
  if (/会社|公式|company|page/.test(s)) return 'company';
  if (/個人|personal|fb/.test(s)) return 'personal';
  if (/その他|other|kintone|直接/.test(s)) return 'other';
  return '';
}

export function parseWorkbookMatrixToSheetPreview(
  sheetName: string,
  matrix: unknown[][]
): ParsedExcelSheetPreview | null {
  if (!Array.isArray(matrix) || matrix.length < 2) return null;

  // Find first non-empty row as header (usually row 0, sometimes row 1 if title banner exists)
  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(5, matrix.length); i++) {
    const rowCells = (matrix[i] || []).map((c) => normalizeCellText(c)).filter(Boolean);
    if (rowCells.length >= 2) {
      headerRowIdx = i;
      break;
    }
  }

  const rawHeaderRow = matrix[headerRowIdx] || [];
  const rawHeaders = rawHeaderRow.map((h) => String(h ?? ''));
  const normalizedHeaders = rawHeaderRow.map((h) => normalizeHeaderName(h));
  const mappedFields = normalizedHeaders.map((h) => resolveMappedFieldFromHeader(h));

  const hasRcStaffColumn = mappedFields.includes('rcStaff');
  const hasSchoolColumn =
    mappedFields.includes('schoolName') ||
    normalizedHeaders.some((h) => normalizeHeaderLookupKey(h).includes('学校名'));

  const todayYmd = new Date(Date.now() + 9 * 3600000).toISOString().slice(0, 10);
  const rcCountMap = new Map<string, number>();
  const parsedRows: ParsedExcelCandidateRow[] = [];

  for (let rIdx = headerRowIdx + 1; rIdx < matrix.length; rIdx++) {
    const rawRow = matrix[rIdx] || [];
    const hasAnyValue = rawRow.some((cell) => normalizeCellText(cell).length > 0);
    if (!hasAnyValue) continue;

    const fieldBucket: Record<string, string> = {};
    let rawTimestampVal: unknown = '';
    let rawBirthVal: unknown = '';
    let rawGradVal: unknown = '';
    let rawVisaExpiryVal: unknown = '';
    const extraMemoParts: string[] = [];

    mappedFields.forEach((fieldKey, colIdx) => {
      const rawCell = rawRow[colIdx];
      const textVal = normalizeCellText(rawCell);
      if (!textVal) return;

      if (!fieldKey) {
        const hdr = normalizedHeaders[colIdx];
        if (hdr && textVal && textVal.length <= 120) {
          extraMemoParts.push(`${hdr}: ${textVal}`);
        }
        return;
      }

      if (fieldKey === 'timestampDate') {
        rawTimestampVal = rawCell;
      } else if (fieldKey === 'birthDate') {
        rawBirthVal = rawCell;
      } else if (fieldKey === 'graduationDate') {
        rawGradVal = rawCell;
      } else if (fieldKey === 'visaExpiry') {
        rawVisaExpiryVal = rawCell;
      } else if (fieldKey === 'passedExam' && fieldBucket.passedExam) {
        if (!fieldBucket.passedExam.includes(textVal)) {
          fieldBucket.passedExam = `${fieldBucket.passedExam} / ${textVal}`;
        }
      } else if (fieldKey === 'memo' && fieldBucket.memo) {
        fieldBucket.memo = `${fieldBucket.memo}\n${textVal}`;
      } else if (!fieldBucket[fieldKey]) {
        fieldBucket[fieldKey] = textVal;
      }
    });

    const rcStaff = fieldBucket.rcStaff || '';
    const extractedName = extractKintoneIdAndCleanName(
      fieldBucket.name || '',
      fieldBucket.kintoneId || '',
      fieldBucket.memo || ''
    );
    const cleanName = normalizeCellText(extractedName.cleanName || fieldBucket.name || '');
    const cleanKintone = normalizeKintoneMatchKey(
      extractedName.kintoneId || fieldBucket.kintoneId || ''
    );

    if (!cleanName && !cleanKintone && !fieldBucket.phone) {
      continue;
    }

    const birthDate = normalizeExcelFlexibleDateToYmd(rawBirthVal);
    const graduationDate = normalizeGraduationDateValue(
      normalizeExcelFlexibleDateToYmd(rawGradVal)
    );
    const visaExpiry = normalizeExcelFlexibleDateToYmd(rawVisaExpiryVal);
    const timestampYmd = normalizeExcelFlexibleDateToYmd(rawTimestampVal);
    const lastContactDate = /^\d{4}-\d{2}-\d{2}$/.test(timestampYmd) ? timestampYmd : todayYmd;

    const jlpt = normalizeJlptLevel(fieldBucket.jlpt) || '要確認';
    const gender = normalizeExcelGender(fieldBucket.gender);
    const nationality = normalizeExcelNationality(fieldBucket.nationality);
    const phone = normalizeExcelPhone(fieldBucket.phone);
    const age = fieldBucket.age || (birthDate ? computeAgeFromYmd(birthDate) : '');

    const schoolName = normalizeSchoolNameClean(fieldBucket.schoolName || '');
    const explicitChannel = mapExplicitExcelChannel(fieldBucket.channel || '');
    const resolvedChannel: ChannelType =
      explicitChannel || (hasSchoolColumn || schoolName ? 'school' : 'other');
    const isSchool = resolvedChannel === 'school';

    const memoLines = [
      rcStaff ? `RC担当: ${rcStaff}` : '',
      fieldBucket.memo || '',
      ...extraMemoParts,
    ].filter(Boolean);

    const normalizedVisa = normalizeCandidateVisaStatus(fieldBucket.visaStatus || '');
    const rawPassedExam = String(fieldBucket.passedExam || '').trim();
    const resolvedPassedExam =
      textMentionsKaigoFukushishiLicense(rawPassedExam) && !/^介護福祉士(?:$|・)/.test(rawPassedExam)
        ? `介護福祉士・${rawPassedExam}`
        : rawPassedExam || (normalizedVisa === '介護（介護福祉士）' ? '介護福祉士' : '');

    const candidateDraft = migrateCandidateRecord({
      id: `cand_xl_${Date.now()}_${rIdx}_${Math.random().toString(36).slice(2, 6)}`,
      name: cleanName || cleanKintone || '名前未設定',
      fbName: fieldBucket.fbName || '',
      fbProfileUrl: fieldBucket.fbProfileUrl || '',
      furigana: fieldBucket.furigana || '',
      kintoneId: cleanKintone,
      channel: resolvedChannel,
      _isSchool: isSchool,
      schoolName,
      graduationDate,
      nationality,
      gender,
      age,
      birthDate,
      jlpt,
      passedExam: resolvedPassedExam,
      desiredIndustry: fieldBucket.desiredIndustry || '',
      desiredArea: fieldBucket.desiredArea || '',
      phone,
      email: fieldBucket.email || '',
      address: fieldBucket.address || '',
      visaStatus: normalizedVisa,
      visaExpiry,
      startDate: fieldBucket.startDate || '',
      salaryExpectation: fieldBucket.salaryExpectation || '',
      ptPartnerName: fieldBucket.ptPartnerName || '',
      progressStatus: fieldBucket.progressStatus || '新規相談',
      lastContactDate,
      memo: memoLines.join('\n'),
    });

    if (rcStaff) {
      rcCountMap.set(rcStaff, (rcCountMap.get(rcStaff) || 0) + 1);
    }

    parsedRows.push({
      rowKey: `${sheetName}__row_${rIdx}`,
      rowNumber: rIdx + 1,
      sheetName,
      rcStaff,
      hasSchoolColumn,
      candidateDraft,
    });
  }

  if (parsedRows.length === 0) return null;

  const rcStaffOptions = Array.from(rcCountMap.entries())
    .map(([value, count]) => ({ value, count }))
    .sort((a, b) => {
      if (isDeyuRcStaff(a.value) && !isDeyuRcStaff(b.value)) return -1;
      if (!isDeyuRcStaff(a.value) && isDeyuRcStaff(b.value)) return 1;
      return b.count - a.count;
    });

  const hasDeyu = rcStaffOptions.some((opt) => isDeyuRcStaff(opt.value));

  return {
    sheetName,
    rawHeaders,
    normalizedHeaders,
    hasRcStaffColumn,
    hasSchoolColumn,
    rcStaffOptions,
    defaultRcFilter: hasDeyu ? 'DEYU' : 'ALL',
    rows: parsedRows,
  };
}

export async function parseExcelOrCsvFileToWorkbookPreview(
  file: File
): Promise<ParsedExcelWorkbookPreview> {
  const lower = file.name.toLowerCase();
  let workbook: XLSX.WorkBook;

  if (lower.endsWith('.csv')) {
    const buffer = await file.arrayBuffer();
    let text = new TextDecoder('utf-8').decode(buffer);
    if (text.includes('\uFFFD')) {
      try {
        text = new TextDecoder('shift_jis').decode(buffer);
      } catch {
        // keep UTF-8 decode
      }
    }
    workbook = XLSX.read(text, { type: 'string', cellDates: false });
  } else {
    const buffer = await file.arrayBuffer();
    workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  }

  const sheets: ParsedExcelSheetPreview[] = [];
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      raw: true,
      defval: '',
    });
    const preview = parseWorkbookMatrixToSheetPreview(sheetName, matrix);
    if (preview) {
      sheets.push(preview);
    }
  }

  return {
    fileName: file.name,
    sheets,
  };
}

export function findExistingMatchForExcelRow(
  draft: Candidate,
  existingPeople: Candidate[]
): {
  matchedCandidate?: Candidate;
  matchedBy?: 'kintoneId' | 'name' | 'phone';
} {
  const draftKin = normalizeKintoneMatchKey(draft.kintoneId);
  const draftNameKey = !isInvalidDisplayName(draft.name)
    ? normalizeExcelDedupeNameKey(draft.name)
    : '';
  const draftPhone = normPhoneKey(draft.phone);

  if (draftKin) {
    const kinMatch = existingPeople.find(
      (c) => normalizeKintoneMatchKey(c.kintoneId) === draftKin
    );
    if (kinMatch) return { matchedCandidate: kinMatch, matchedBy: 'kintoneId' };
  }

  if (draftNameKey.length >= 3) {
    const nameMatch = existingPeople.find((c) => {
      const cNameKey = !isInvalidDisplayName(c.name)
        ? normalizeExcelDedupeNameKey(c.name)
        : '';
      if (cNameKey.length >= 3 && cNameKey === draftNameKey) return true;
      const cFbKey = !isInvalidDisplayName(c.fbName)
        ? normalizeExcelDedupeNameKey(c.fbName)
        : '';
      return cFbKey.length >= 3 && cFbKey === draftNameKey;
    });
    if (nameMatch) return { matchedCandidate: nameMatch, matchedBy: 'name' };
  }

  if (draftPhone.length >= 9) {
    const phoneMatch = existingPeople.find((c) => {
      const cPhone = normPhoneKey(c.phone);
      return cPhone.length >= 9 && cPhone === draftPhone;
    });
    if (phoneMatch) return { matchedCandidate: phoneMatch, matchedBy: 'phone' };
  }

  return {};
}

export function computeMissingFieldEnrichments(
  existing: Candidate,
  incoming: Candidate
): Array<{ field: keyof Candidate; labelJa: string; value: string }> {
  const enrichments: Array<{ field: keyof Candidate; labelJa: string; value: string }> = [];

  const isBlank = (v?: string, extraPlaceholders: string[] = []): boolean => {
    const s = String(v || '').trim();
    return !s || s === '-' || extraPlaceholders.includes(s);
  };

  if (isBlank(existing.kintoneId) && incoming.kintoneId?.trim()) {
    enrichments.push({ field: 'kintoneId', labelJa: 'KINTONE', value: incoming.kintoneId.trim() });
  }
  if (isBlank(existing.schoolName) && incoming.schoolName?.trim()) {
    enrichments.push({ field: 'schoolName', labelJa: '学校名', value: incoming.schoolName.trim() });
  }
  if (isBlank(existing.graduationDate) && incoming.graduationDate?.trim()) {
    enrichments.push({
      field: 'graduationDate',
      labelJa: '卒業予定',
      value: incoming.graduationDate.trim(),
    });
  }
  if (isBlank(existing.phone) && incoming.phone?.trim()) {
    enrichments.push({ field: 'phone', labelJa: '電話番号', value: incoming.phone.trim() });
  }
  if (incoming.passedExam?.trim()) {
    const curExam = String(existing.passedExam || '').trim();
    const incExam = incoming.passedExam.trim();
    if (!curExam) {
      enrichments.push({ field: 'passedExam', labelJa: '特定技能', value: incExam });
    } else if (!curExam.toLowerCase().includes(incExam.toLowerCase())) {
      enrichments.push({
        field: 'passedExam',
        labelJa: '特定技能(追記)',
        value: `${curExam} / ${incExam}`,
      });
    }
  }
  if (isBlank(existing.birthDate) && incoming.birthDate?.trim()) {
    enrichments.push({ field: 'birthDate', labelJa: '生年月日', value: incoming.birthDate.trim() });
  }
  if (isBlank(existing.age) && incoming.age?.trim()) {
    enrichments.push({ field: 'age', labelJa: '年齢', value: incoming.age.trim() });
  }
  if (isBlank(existing.gender) && incoming.gender?.trim()) {
    enrichments.push({ field: 'gender', labelJa: '性別', value: incoming.gender.trim() });
  }
  if (isBlank(existing.nationality, ['要確認', '国籍不明', '未定']) && incoming.nationality?.trim()) {
    enrichments.push({
      field: 'nationality',
      labelJa: '国籍',
      value: incoming.nationality.trim(),
    });
  }
  if (isBlank(existing.jlpt, ['要確認']) && incoming.jlpt?.trim() && incoming.jlpt !== '要確認') {
    enrichments.push({ field: 'jlpt', labelJa: 'JLPT', value: incoming.jlpt.trim() });
  }
  if (isBlank(existing.desiredIndustry) && incoming.desiredIndustry?.trim()) {
    enrichments.push({
      field: 'desiredIndustry',
      labelJa: '希望分野',
      value: incoming.desiredIndustry.trim(),
    });
  }
  if (isBlank(existing.desiredArea) && incoming.desiredArea?.trim()) {
    enrichments.push({
      field: 'desiredArea',
      labelJa: '希望エリア',
      value: incoming.desiredArea.trim(),
    });
  }
  if (isBlank(existing.visaStatus) && incoming.visaStatus?.trim()) {
    enrichments.push({ field: 'visaStatus', labelJa: '在留資格', value: incoming.visaStatus.trim() });
  }
  if (isBlank(existing.visaExpiry) && incoming.visaExpiry?.trim()) {
    enrichments.push({ field: 'visaExpiry', labelJa: '在留期限', value: incoming.visaExpiry.trim() });
  }
  if (isBlank(existing.email) && incoming.email?.trim()) {
    enrichments.push({ field: 'email', labelJa: 'メール', value: incoming.email.trim() });
  }
  if (isBlank(existing.address) && incoming.address?.trim()) {
    enrichments.push({ field: 'address', labelJa: '住所', value: incoming.address.trim() });
  }
  if (isBlank(existing.startDate) && incoming.startDate?.trim()) {
    enrichments.push({ field: 'startDate', labelJa: '希望時期', value: incoming.startDate.trim() });
  }
  if (isBlank(existing.salaryExpectation) && incoming.salaryExpectation?.trim()) {
    enrichments.push({
      field: 'salaryExpectation',
      labelJa: '希望給与',
      value: incoming.salaryExpectation.trim(),
    });
  }

  return enrichments;
}

export function evaluateExcelRowsAgainstCrm(
  rows: ParsedExcelCandidateRow[],
  existingPeople: Candidate[]
): EvaluatedExcelImportRow[] {
  const seenInBatch: Candidate[] = [];
  const workingPool = [...existingPeople];

  return rows.map((parsed) => {
    const matchFromCrm = findExistingMatchForExcelRow(parsed.candidateDraft, workingPool);
    if (matchFromCrm.matchedCandidate) {
      const enrichments = computeMissingFieldEnrichments(
        matchFromCrm.matchedCandidate,
        parsed.candidateDraft
      );
      return {
        parsed,
        status: enrichments.length > 0 ? 'merge' : 'skip',
        matchedCandidate: matchFromCrm.matchedCandidate,
        matchedBy: matchFromCrm.matchedBy,
        fieldsToEnrich: enrichments,
      };
    }

    const matchInBatch = findExistingMatchForExcelRow(parsed.candidateDraft, seenInBatch);
    if (matchInBatch.matchedCandidate) {
      const enrichments = computeMissingFieldEnrichments(
        matchInBatch.matchedCandidate,
        parsed.candidateDraft
      );
      return {
        parsed,
        status: enrichments.length > 0 ? 'merge' : 'skip',
        matchedCandidate: matchInBatch.matchedCandidate,
        matchedBy: matchInBatch.matchedBy,
        fieldsToEnrich: enrichments,
      };
    }

    seenInBatch.push(parsed.candidateDraft);
    return {
      parsed,
      status: 'new',
      fieldsToEnrich: [],
    };
  });
}

export function applyExcelImportRows(params: {
  selectedRows: ParsedExcelCandidateRow[];
  existingCandidates: Candidate[];
  existingSchoolStudents: Candidate[];
}): ExecuteExcelImportResult {
  const { selectedRows, existingCandidates, existingSchoolStudents } = params;
  const nowIso = new Date().toISOString();

  const nextCandidates = [...existingCandidates];
  const nextSchoolStudents = [...existingSchoolStudents];

  let addedRegularCount = 0;
  let addedSchoolCount = 0;
  let mergedCount = 0;
  let skippedCount = 0;

  const findTargetRef = (
    draft: Candidate
  ): { listType: 'regular' | 'school'; index: number; record: Candidate } | null => {
    const allPool = [
      ...nextSchoolStudents.map((record, index) => ({
        listType: 'school' as const,
        index,
        record,
      })),
      ...nextCandidates.map((record, index) => ({
        listType: 'regular' as const,
        index,
        record,
      })),
    ];

    const draftKin = normalizeKintoneMatchKey(draft.kintoneId);
    const draftNameKey = !isInvalidDisplayName(draft.name)
      ? normalizeExcelDedupeNameKey(draft.name)
      : '';
    const draftPhone = normPhoneKey(draft.phone);

    if (draftKin) {
      const hit = allPool.find(
        (x) => normalizeKintoneMatchKey(x.record.kintoneId) === draftKin
      );
      if (hit) return hit;
    }

    if (draftNameKey.length >= 3) {
      const hit = allPool.find((x) => {
        const cNameKey = !isInvalidDisplayName(x.record.name)
          ? normalizeExcelDedupeNameKey(x.record.name)
          : '';
        if (cNameKey.length >= 3 && cNameKey === draftNameKey) return true;
        const cFbKey = !isInvalidDisplayName(x.record.fbName)
          ? normalizeExcelDedupeNameKey(x.record.fbName)
          : '';
        return cFbKey.length >= 3 && cFbKey === draftNameKey;
      });
      if (hit) return hit;
    }

    if (draftPhone.length >= 9) {
      const hit = allPool.find((x) => {
        const cPhone = normPhoneKey(x.record.phone);
        return cPhone.length >= 9 && cPhone === draftPhone;
      });
      if (hit) return hit;
    }

    return null;
  };

  selectedRows.forEach((parsed) => {
    const incoming = parsed.candidateDraft;
    const hit = findTargetRef(incoming);

    if (hit) {
      const enrichments = computeMissingFieldEnrichments(hit.record, incoming);
      if (enrichments.length === 0) {
        skippedCount += 1;
        return;
      }

      const patched: Candidate = { ...hit.record, updatedAt: nowIso };
      enrichments.forEach((item) => {
        (patched as unknown as Record<string, unknown>)[item.field] = item.value;
      });

      if (hit.listType === 'school') {
        nextSchoolStudents[hit.index] = patched;
      } else {
        nextCandidates[hit.index] = patched;
      }
      mergedCount += 1;
      return;
    }

    const freshRecord: Candidate = {
      ...incoming,
      updatedAt: nowIso,
    };

    if (freshRecord._isSchool || freshRecord.channel === 'school') {
      nextSchoolStudents.unshift({
        ...freshRecord,
        channel: 'school',
        _isSchool: true,
      });
      addedSchoolCount += 1;
    } else {
      nextCandidates.unshift({
        ...freshRecord,
        _isSchool: false,
      });
      addedRegularCount += 1;
    }
  });

  return {
    nextCandidates,
    nextSchoolStudents,
    addedRegularCount,
    addedSchoolCount,
    mergedCount,
    skippedCount,
  };
}
