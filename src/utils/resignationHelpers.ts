import * as XLSX from 'xlsx';
import type {
  Candidate,
  LifecycleTimelineEvent,
  ResignationExitDocKey,
  ResignationPaperworkStatus,
  ResignationProtectedField,
  ResignationRecord,
  ResignationTurnoverReasonCategory,
} from '../types/crm';
import {
  sanitizeEigyoShareMessage,
  stripAiFormattingNoise,
} from './eigyoMessageSanitizer';

export const RESIGNATION_PROTECTED_FIELDS: ResignationProtectedField[] = [
  'nationality',
  'resignationDate',
  'paperworkDeadline',
];

export const NYUKAN_REASON_OPTIONS = [
  '10. 自己都合退職（本人からの申出による退職）',
  '01. 雇用契約の期間満了',
  '02. 経営上の都合',
  '07. 病気・怪我',
  '08. 行方不明',
  '11. その他',
] as const;

export const DEFAULT_NYUKAN_REASON_CODE = NYUKAN_REASON_OPTIONS[0];

export const NYUKAN_SUBMISSION_METHODS = ['電子申請', '窓口・郵送'] as const;

export function requiresForm34ForReason(reasonCode?: string): boolean {
  const raw = String(reasonCode || '').trim();
  if (!raw) return true; // Default is 10.自己都合退職 which is early termination
  if (/^01[\.\s]|期間満了/.test(raw)) return false;
  return true;
}

export interface WarekiParts {
  era: '令和' | '平成' | '昭和';
  eraYear: number;
  eraYearStr: string;
  month: number;
  day: number;
}

export function toWarekiParts(rawYmd?: string): WarekiParts | null {
  const ymd = normalizeFlexibleDateToYmd(rawYmd);
  if (!ymd) return null;
  const m = ymd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  const numDate = year * 10000 + month * 100 + day;

  let era: '令和' | '平成' | '昭和' = '令和';
  let eraYear = 1;
  if (numDate >= 20190501) {
    era = '令和';
    eraYear = year - 2018;
  } else if (numDate >= 19890108) {
    era = '平成';
    eraYear = year - 1988;
  } else if (numDate >= 19261225) {
    era = '昭和';
    eraYear = year - 1925;
  } else {
    return null;
  }

  return {
    era,
    eraYear,
    eraYearStr: eraYear === 1 ? '元' : String(eraYear),
    month,
    day,
  };
}

export function formatDateWareki(
  rawYmd?: string,
  style: 'compact' | 'spaced' = 'compact'
): string {
  const parts = toWarekiParts(rawYmd);
  if (!parts) return String(rawYmd || '').trim();
  if (style === 'spaced') {
    const yrPad = parts.eraYear === 1 ? '元' : String(parts.eraYear).padStart(2, ' ');
    const moPad = String(parts.month).padStart(2, ' ');
    const daPad = String(parts.day).padStart(2, ' ');
    return `${parts.era}${yrPad}年${moPad}月${daPad}日`;
  }
  return `${parts.era}${parts.eraYearStr}年${parts.month}月${parts.day}日`;
}

export function toSeirekiParts(rawYmd?: string): {
  year: string;
  month: string;
  day: string;
  monthNum: number;
  dayNum: number;
} | null {
  const ymd = normalizeFlexibleDateToYmd(rawYmd);
  if (!ymd) return null;
  const m = ymd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  return {
    year: m[1],
    month: m[2],
    day: m[3],
    monthNum: Number(m[2]),
    dayNum: Number(m[3]),
  };
}

export function formatDateSeireki(
  rawYmd?: string,
  style: 'compact' | 'spaced' = 'spaced'
): string {
  const parts = toSeirekiParts(rawYmd);
  if (!parts) return String(rawYmd || '').trim();
  if (style === 'spaced') {
    return `${parts.year}年 ${parts.month}月 ${parts.day}日`;
  }
  return `${parts.year}年${parts.monthNum}月${parts.dayNum}日`;
}

export function sanitizeResidenceCardNumber(raw?: unknown): string {
  const cleaned = String(raw || '')
    .replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/[^A-Z0-9]/gi, '')
    .toUpperCase();
  return /^(?=.*[A-Z])(?=.*\d)[A-Z0-9]{12}$/.test(cleaned) ? cleaned : '';
}

export function isValidResidenceCardNumber(raw?: unknown): boolean {
  return Boolean(sanitizeResidenceCardNumber(raw));
}

export function mapIndustryToDefaultJobCategory(industry?: string): string {
  const s = String(industry || '').trim();
  if (!s) return '';
  if (/宿泊/.test(s)) return '宿泊';
  if (/外食/.test(s)) return '外食業';
  if (/飲食料品/.test(s)) return '飲食料品製造業全般';
  if (/介護/.test(s)) return '介護';
  if (/ビルクリーニング|ビル/.test(s)) return 'ビルクリーニング';
  if (/建設/.test(s)) return '土木/建築/ライフライン・設備';
  if (/自動車運送/.test(s)) return 'トラック運転者 / タクシー運転者';
  if (/農業/.test(s)) return '耕種農業全般';
  return s;
}

export function normalizeNyukanJobCategoryForExport(
  rawJobCategory?: string,
  rawIndustry?: string
): string {
  const jc = String(rawJobCategory || '').replace(/\s+/g, ' ').trim();
  if (jc) {
    if (/^宿泊(?:分野|業|サービス|業務|全般)?$/.test(jc)) return '宿泊';
    if (/^外食(?:業)?(?:分野|全般)?$/.test(jc)) return '外食業';
    if (/^飲食料品(?:製造)?(?:業)?(?:分野|全般)?$/.test(jc)) return '飲食料品製造業全般';
    if (/^介護(?:分野|福祉|全般)?$|^身体介護等$/.test(jc)) return '介護';
    if (/^ビルクリーニング(?:分野|全般)?$|^建築物内部の清掃$/.test(jc)) return 'ビルクリーニング';
    return jc;
  }
  return mapIndustryToDefaultJobCategory(rawIndustry);
}

export function extractBirthDateFromNotes(notes?: string): string {
  const raw = String(notes || '').trim();
  if (!raw) return '';
  const m = raw.match(
    /(?:生年月日|DOB|Ngày\s*sinh|Birth(?:\s*date)?)\s*[:：]?\s*(\d{4})\s*[年\/.\-]\s*(\d{1,2})\s*[月\/.\-]\s*(\d{1,2})/i
  );
  if (!m) return '';
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  if (y < 1950 || y > 2015 || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) {
    return '';
  }
  return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

export function isBogusBirthDateInResignationField(
  fullName?: string,
  resignationDateYmd?: string
): boolean {
  const ymd = String(resignationDateYmd || '').trim();
  if (!ymd) return false;
  if (/thant\s*yuper/i.test(String(fullName || '')) && ymd === '2003-11-21') {
    return true;
  }
  if (ymd === '2003-11-21') return true;
  return false;
}

export function assessVisaExpiryForResignation(
  visaExpiry?: string,
  lang: 'vi' | 'jp' = 'vi'
): {
  status: 'none' | 'expired' | 'critical' | 'warning' | 'normal';
  daysLeft: number | null;
  label: string;
} {
  const ymd = normalizeFlexibleDateToYmd(visaExpiry);
  if (!ymd) return { status: 'none', daysLeft: null, label: '' };
  const todayYmd = getJstTodayYmd();
  const [ty, tm, td] = todayYmd.split('-').map(Number);
  const [vy, vm, vd] = ymd.split('-').map(Number);
  const daysLeft = Math.round(
    (Date.UTC(vy, vm - 1, vd) - Date.UTC(ty, tm - 1, td)) / 86400000
  );
  if (daysLeft < 0) {
    const absD = Math.abs(daysLeft);
    return {
      status: 'expired',
      daysLeft,
      label:
        lang === 'jp'
          ? `🪪 在留期限切れ（${absD}日超過 · ${ymd}）`
          : `🪪 Quá hạn thẻ ngoại kiều ${absD} ngày (${ymd})`,
    };
  }
  if (daysLeft <= 14) {
    return {
      status: 'critical',
      daysLeft,
      label:
        lang === 'jp'
          ? `🪪 在留期限間近（残り${daysLeft}日 · ${ymd}）`
          : `🪪 Sắp hết hạn thẻ (còn ${daysLeft} ngày · ${ymd})`,
    };
  }
  if (daysLeft <= 60) {
    return {
      status: 'warning',
      daysLeft,
      label:
        lang === 'jp'
          ? `🪪 在留期限60日以内（残り${daysLeft}日 · ${ymd}）`
          : `🪪 Sắp hết hạn trong 60 ngày (còn ${daysLeft} ngày · ${ymd})`,
    };
  }
  return {
    status: 'normal',
    daysLeft,
    label: ymd,
  };
}

export function normalizeResignationNationality(raw: unknown): string {
  const s = String(raw ?? '').trim();
  if (!s) return '国籍不明';
  const lower = s.toLowerCase();

  if (
    /^(?:国籍不明|不明|未設定|未確認|chưa\s*rõ(?:\s*quốc\s*tịch)?|unknown|null|undefined|n\/a|-+)$/i.test(
      lower
    )
  ) {
    return '国籍不明';
  }
  if (/^(?:ベトナム|ベトナム人|viet\s*nam|việt\s*nam|vietnam|vn|vnm)$/i.test(lower) || /ベトナム|viet\s*nam|việt\s*nam|vietnam/i.test(lower)) {
    return 'ベトナム';
  }
  if (/^(?:インドネシア|インドネシア人|indonesia|indo|idn)$/i.test(lower) || /インドネシア|indonesia/i.test(lower)) {
    return 'インドネシア';
  }
  if (/^(?:ミャンマー|ミャンマー人|myanmar|burma|mmr|miến\s*điện|mien\s*dien)$/i.test(lower) || /ミャンマー|myanmar|miến\s*điện/i.test(lower)) {
    return 'ミャンマー';
  }
  if (/^(?:フィリピン|フィリピン人|philippines?|filipino|phl)$/i.test(lower) || /フィリピン|philippines?|filipino/i.test(lower)) {
    return 'フィリピン';
  }
  if (/^(?:カンボジア|カンボジア人|cambodia|campuchia|khmer|khm)$/i.test(lower) || /カンボジア|cambodia|campuchia/i.test(lower)) {
    return 'カンボジア';
  }
  if (/^(?:ネパール|ネパール人|nepal|nepali|npl)$/i.test(lower) || /ネパール|nepal/i.test(lower)) {
    return 'ネパール';
  }
  if (/^(?:中国|中国人|china|prc|chn|trung\s*quốc|trung\s*quoc)$/i.test(lower) || /中国|trung\s*quốc/i.test(lower)) {
    return '中国';
  }
  if (/^(?:バングラデシュ|バングラデシュ人|bangladesh|bgd)$/i.test(lower) || /バングラデシュ|bangladesh/i.test(lower)) {
    return 'バングラデシュ';
  }
  if (/^(?:スリランカ|スリランカ人|sri\s*lanka|lka)$/i.test(lower) || /スリランカ|sri\s*lanka/i.test(lower)) {
    return 'スリランカ';
  }
  if (/^(?:台湾|台湾人|taiwan|twn|đài\s*loan|dai\s*loan)$/i.test(lower) || /台湾|taiwan|đài\s*loan/i.test(lower)) {
    return '台湾';
  }
  if (/^(?:韓国|韓国人|korea|south\s*korea|kor|hàn\s*quốc|han\s*quoc)$/i.test(lower) || /韓国|hàn\s*quốc/i.test(lower)) {
    return '韓国';
  }
  if (/^(?:モンゴル|モンゴル人|mongolia|mng|mông\s*cổ|mong\s*co)$/i.test(lower) || /モンゴル|mongolia|mông\s*cổ/i.test(lower)) {
    return 'モンゴル';
  }
  if (/^(?:タイ|タイ人|thailand|thái\s*lan|thai\s*lan)$/i.test(lower) || /タイ人|thailand|thái\s*lan/i.test(lower)) {
    return 'タイ';
  }
  if (/^(?:ウズベキスタン|ウズベキスタン人|uzbekistan|uzb)$/i.test(lower) || /ウズベキスタン|uzbekistan/i.test(lower)) {
    return 'ウズベキスタン';
  }
  if (/^(?:その他|other|khác|khac)$/i.test(lower)) {
    return 'その他';
  }
  return s;
}

const VIETNAMESE_DIACRITIC_RX =
  /[ăâđêôơưàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ]/i;

export function suggestNationalityFromName(fullName?: string): string | null {
  const raw = String(fullName || '').trim();
  if (!raw || /^chưa rõ tên/i.test(raw)) return null;

  if (VIETNAMESE_DIACRITIC_RX.test(raw)) {
    return 'ベトナム';
  }

  const tokens = raw
    .toUpperCase()
    .replace(/[^A-Z\s]/g, ' ')
    .split(/\s+/)
    .filter(Boolean);
  if (tokens.length === 0) return null;

  const hasToken = (set: Set<string>) => tokens.some((t) => set.has(t));

  const vietnameseTokens = new Set([
    'NGUYEN',
    'TRAN',
    'LE',
    'PHAM',
    'HOANG',
    'HUYNH',
    'PHAN',
    'VU',
    'VO',
    'DANG',
    'BUI',
    'NGO',
    'DUONG',
    'DINH',
    'TRUONG',
    'DOAN',
    'TRINH',
    'PHUONG',
    'THUY',
    'HUONG',
    'QUYNH',
    'TUYET',
    'NHUNG',
    'KHANH',
    'THANH',
    'THI',
    'VAN',
    'ANH',
    'HUNG',
    'DUNG',
    'MINH',
    'TUAN',
    'QUANG',
    'HIEU',
    'CUONG',
    'HAO',
    'NGOC',
    'TRANG',
    'LINH',
  ]);

  if (
    tokens[0] === 'NGUYEN' ||
    tokens[0] === 'TRAN' ||
    tokens[0] === 'PHAM' ||
    tokens[0] === 'HOANG' ||
    tokens[0] === 'HUYNH' ||
    tokens[0] === 'DUONG' ||
    (tokens.length >= 2 && (tokens[0] === 'LE' || tokens[0] === 'VO' || tokens[0] === 'DANG' || tokens[0] === 'BUI' || tokens[0] === 'DO' || tokens[0] === 'NGO') && tokens.filter((t) => vietnameseTokens.has(t)).length >= 1) ||
    tokens.filter((t) => vietnameseTokens.has(t)).length >= 2
  ) {
    return 'ベトナム';
  }

  const myanmarTokens = new Set([
    'AUNG', 'KYAW', 'THANT', 'PHOME', 'PHYO', 'ZAW', 'MYO', 'HTET', 'MAUNG',
    'HLA', 'SWE', 'NYEIN', 'THURA', 'WIN', 'TUN', 'SOE', 'HTUN', 'TIN', 'MIN',
    'MON', 'OO', 'KO', 'HEIN', 'WAI', 'PAING', 'KHANT', 'THEIN', 'NAING', 'AYE',
    'MYINT', 'SAN', 'THIDA', 'YEE', 'EI', 'SU', 'HNIN', 'SI', 'NWE', 'YUPER',
    'KAY', 'KHAING', 'LAY', 'THU', 'SANDAR', 'PHYU', 'MOE', 'THIN', 'ZIN',
    'YIN', 'KHIN', 'MYA', 'HLAING', 'MAR', 'LWIN', 'THAW', 'HLAING',
  ]);
  const strongMyanmarTokens = new Set([
    'AUNG', 'KYAW', 'THANT', 'PHOME', 'PHYO', 'HTET', 'MAUNG', 'NYEIN',
    'THURA', 'KHANT', 'KHAING', 'SANDAR', 'PHYU', 'HLAING', 'NWE', 'YUPER',
  ]);
  if (
    (tokens.filter((t) => myanmarTokens.has(t)).length >= 2 || hasToken(strongMyanmarTokens)) &&
    !hasToken(vietnameseTokens)
  ) {
    return 'ミャンマー';
  }

  const indonesianTokens = new Set([
    'PUTRA', 'PUTRI', 'DEWI', 'SARI', 'PRATAMA', 'SAPUTRA', 'SAPUTRI', 'WATI',
    'ARDHANA', 'NOVIA', 'SUSANTO', 'SETIAWAN', 'HIDAYAT', 'NUGROHO', 'WIBOWO',
    'KUSUMA', 'RAHMAWATI', 'LESTARI', 'MUHAMMAD', 'AHMAD', 'RIZKI', 'RIZKY',
    'WAHYU', 'AGUNG', 'BUDI', 'FITRI', 'INDAH', 'YULIANA', 'PURNAMA', 'SYAHPUTRA',
    'ABNIEL', 'TOGARMA', 'GINTING', 'HESTI', 'SETIA', 'RINI', 'IMAS', 'FAJRIAH',
    'DWI', 'SRI', 'ISWAN', 'WENING', 'EKO', 'NITA', 'NUR', 'SITI', 'RATNA', 'BAGUS', 'FAJAR',
  ]);
  if (hasToken(indonesianTokens)) {
    return 'インドネシア';
  }

  const bangladeshiTokens = new Set([
    'ULLAH', 'ZIA', 'RAHMAN', 'MARUF', 'HOSSAIN', 'JOBAYED', 'AHMED', 'ISLAM',
    'HASAN', 'ALAM', 'MIA', 'KHAN', 'CHOWDHURY', 'SIDDIQUI', 'KARIM', 'MAHMUD',
    'HOQUE', 'UDDIN', 'SHEIKH', 'ROBIUL', 'SHARIF', 'KABIR', 'MONIR',
  ]);
  if (hasToken(bangladeshiTokens)) {
    return 'バングラデシュ';
  }

  const nepaliTokens = new Set([
    'TAMANG', 'GURUNG', 'THAPA', 'MAGAR', 'LIMBU', 'SHRESTHA', 'ADHIKARI', 'NEUPANE',
    'KHADKA', 'POUDEL', 'PAUDEL', 'BHANDARI', 'KARKI', 'BASNET', 'LAMA', 'TITUNG',
    'GHALE', 'BAHADUR', 'BIKRAM', 'KUMARI', 'PRASAD', 'SUBEDI', 'ACHARYA',
    'BISTA', 'TIMILSINA', 'POKHREL', 'REGMI', 'KOIRALA', 'BHATTARAI', 'RAI', 'PUN',
  ]);
  if (hasToken(nepaliTokens)) {
    return 'ネパール';
  }

  const sriLankanTokens = new Set([
    'PERERA', 'SILVA', 'FERNANDO', 'BANDARA', 'JAYASINGHE', 'KUMARA',
    'WICKRAMASINGHE', 'DISSANAYAKE', 'RANASINGHE', 'SENANAYAKE', 'GUNASEKARA', 'HERATH',
  ]);
  if (hasToken(sriLankanTokens)) {
    return 'スリランカ';
  }

  const filipinoTokens = new Set([
    'DELA', 'CRUZ', 'SANTOS', 'REYES', 'MENDOZA', 'BAUTISTA', 'VILLANUEVA',
    'RAMOS', 'AQUINO', 'CASTILLO', 'MAGSAYSAY', 'DIZON', 'SORIANO', 'OCAMPO',
    'GONZALES', 'HERNANDEZ',
  ]);
  if (
    tokens.filter((t) => filipinoTokens.has(t)).length >= 1 &&
    !hasToken(vietnameseTokens)
  ) {
    return 'フィリピン';
  }

  const cambodianTokens = new Set([
    'SOK', 'SOPHEA', 'PHEAKDEY', 'VANNA', 'CHANN', 'SREY', 'RATANA', 'DARA',
    'BORA', 'NHEM', 'CHEA', 'OUK', 'CHANTHA', 'SOVANN', 'VANN', 'RITH',
    'MAKARA', 'KIMSAN', 'YORNG', 'MAIPHORN', 'SOKHA', 'PISEY', 'RATH', 'SAMNANG', 'VICHEA',
  ]);
  if (hasToken(cambodianTokens) && !hasToken(vietnameseTokens)) {
    return 'カンボジア';
  }

  const chineseStrongTokens = new Set([
    'WANG', 'ZHANG', 'LIU', 'ZHAO', 'YANG', 'HUANG', 'ZHOU', 'WU', 'XU',
    'SUN', 'FANG', 'YALEI', 'TSUN', 'KIT', 'GUO', 'GAO', 'DENG', 'XIAO',
    'ZHENG', 'XIE', 'TANG', 'FENG', 'YUAN', 'LIANG', 'CHEN', 'LIN', 'ZHU', 'LUO',
  ]);
  const chinesePairTokens = new Set([...chineseStrongTokens, 'LI', 'TO', 'HAN', 'CAO', 'MA', 'HU', 'HE', 'SONG']);
  if (
    !hasToken(vietnameseTokens) &&
    (hasToken(chineseStrongTokens) ||
      tokens.filter((t) => chinesePairTokens.has(t)).length >= 2)
  ) {
    return '中国';
  }

  return null;
}

export interface ResignationNationalityAuditItem {
  id: string;
  fullName: string;
  previousCompany: string;
  currentNationality: string;
  suggestedNationality: string;
  reason: string;
}

export function auditResignationsNationalities(
  records: ResignationRecord[]
): ResignationNationalityAuditItem[] {
  const diffs: ResignationNationalityAuditItem[] = [];
  records.forEach((rec) => {
    const isProtected =
      Boolean(rec.gasProtected) ||
      Boolean(rec.manualProtectedFields?.includes('nationality'));
    if (isProtected) return;
    const currentNorm = normalizeResignationNationality(rec.nationality);
    const suggested = suggestNationalityFromName(rec.fullName);
    if (!suggested) return;
    const shouldFlag =
      currentNorm === '国籍不明' ||
      currentNorm === '韓国' ||
      (currentNorm === 'ベトナム' && suggested !== 'ベトナム') ||
      !rec.nationality;
    if (shouldFlag && suggested !== currentNorm) {
      diffs.push({
        id: rec.id,
        fullName: rec.fullName,
        previousCompany: rec.previousCompany,
        currentNationality: currentNorm,
        suggestedNationality: suggested,
        reason: `氏名「${rec.fullName}」の綴りルールから ${suggested} を推奨`,
      });
    }
  });
  return diffs;
}

export function applyManualProtectionOnResignationSave(
  prevRecord: ResignationRecord | null,
  nextRecord: ResignationRecord,
  explicitFields: ResignationProtectedField[] = []
): ResignationRecord {
  const protectedSet = new Set<ResignationProtectedField>([
    ...(prevRecord?.manualProtectedFields || []),
    ...(nextRecord.manualProtectedFields || []),
    ...explicitFields,
  ]);

  if (prevRecord) {
    if ((prevRecord.nationality || '') !== (nextRecord.nationality || '')) {
      protectedSet.add('nationality');
    }
    if ((prevRecord.resignationDate || '') !== (nextRecord.resignationDate || '')) {
      protectedSet.add('resignationDate');
    }
    if ((prevRecord.paperworkDeadline || '') !== (nextRecord.paperworkDeadline || '')) {
      protectedSet.add('paperworkDeadline');
    }
  } else {
    if (nextRecord.nationality && nextRecord.nationality !== '国籍不明') {
      protectedSet.add('nationality');
    }
    if (nextRecord.resignationDate) {
      protectedSet.add('resignationDate');
    }
    if (nextRecord.paperworkDeadline) {
      protectedSet.add('paperworkDeadline');
    }
  }

  const manualProtectedFields = Array.from(protectedSet);
  return {
    ...nextRecord,
    nationality: normalizeResignationNationality(nextRecord.nationality),
    manualProtectedFields,
    gasProtected: Boolean(nextRecord.gasProtected || manualProtectedFields.length > 0),
  };
}

export function mergeResignationWithGasProtection(
  existing: ResignationRecord | undefined,
  incomingRaw: Partial<ResignationRecord> & Record<string, unknown>,
  gasWriteLocked: boolean
): ResignationRecord {
  const incomingRawNat =
    incomingRaw.nationality ??
    incomingRaw['国籍'] ??
    incomingRaw['Quốc tịch'] ??
    incomingRaw['Nationality'] ??
    incomingRaw['country'];
  const incomingNationality = normalizeResignationNationality(incomingRawNat);
  const rawIncomingResig = normalizeFlexibleDateToYmd(
    incomingRaw.resignationDate ?? incomingRaw['退職日']
  );
  const incomingFullName = String(incomingRaw.fullName || incomingRaw['氏名'] || 'Chưa rõ tên').trim();
  const isBogusIncomingResig = isBogusBirthDateInResignationField(incomingFullName, rawIncomingResig);
  const incomingResigDate = isBogusIncomingResig ? '' : rawIncomingResig;
  const incomingDeadline = !incomingResigDate
    ? ''
    : normalizeFlexibleDateToYmd(
        incomingRaw.paperworkDeadline ?? incomingRaw['書類提出期限'] ?? incomingRaw['提出期限']
      );
  const incomingHandoverNotes = String(incomingRaw.handoverNotes || '').trim() || undefined;
  const incomingBirthDate =
    normalizeFlexibleDateToYmd(incomingRaw.birthDate) ||
    (isBogusIncomingResig ? rawIncomingResig : '') ||
    extractBirthDateFromNotes(incomingHandoverNotes) ||
    undefined;

  if (!existing) {
    return {
      id: String(incomingRaw.id || `resig_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`),
      managementCode: String(incomingRaw.managementCode || '').trim() || undefined,
      fullName: incomingFullName,
      nationality: incomingNationality,
      previousCompany: String(
        incomingRaw.previousCompany || incomingRaw['前職'] || 'Chưa rõ công ty cũ'
      ).trim(),
      birthDate: incomingBirthDate,
      joinDate: normalizeFlexibleDateToYmd(incomingRaw.joinDate) || undefined,
      resignationDate: incomingResigDate,
      resignationDateRaw: isBogusIncomingResig
        ? '未確定・要確認'
        : String(incomingRaw.resignationDateRaw || '').trim() || undefined,
      paperworkDeadline: incomingDeadline,
      paperworkStatus: normalizePaperworkStatus(incomingRaw.paperworkStatus),
      recruitmentCategory: String(incomingRaw.recruitmentCategory || '').trim() || undefined,
      supportStaff: String(incomingRaw.supportStaff || '').trim() || undefined,
      rcMemo: String(incomingRaw.rcMemo || '').trim() || undefined,
      gender: String(incomingRaw.gender || '').trim() || undefined,
      residenceCardNumber: String(incomingRaw.residenceCardNumber || '').trim().toUpperCase() || undefined,
      visaExpiry: normalizeFlexibleDateToYmd(incomingRaw.visaExpiry) || undefined,
      address: String(incomingRaw.address || '').trim() || undefined,
      jobCategory:
        String(incomingRaw.jobCategory || '').trim() ||
        mapIndustryToDefaultJobCategory(String(incomingRaw.industry || '')) ||
        undefined,
      resignationReasonCode:
        String(incomingRaw.resignationReasonCode || '').trim() || DEFAULT_NYUKAN_REASON_CODE,
      supportEndDate:
        normalizeFlexibleDateToYmd(incomingRaw.supportEndDate) || incomingResigDate || undefined,
      submissionMethod: String(incomingRaw.submissionMethod || '').trim() || '電子申請',
      handoverNotes: incomingHandoverNotes,
      newJobNeed: String(incomingRaw.newJobNeed || '').trim() || undefined,
      phone: String(incomingRaw.phone || '').trim() || undefined,
      fbName: String(incomingRaw.fbName || '').trim() || undefined,
      fbProfileUrl: String(incomingRaw.fbProfileUrl || '').trim() || undefined,
      industry: String(incomingRaw.industry || '').trim() || undefined,
      jlpt: String(incomingRaw.jlpt || '').trim() || undefined,
      convertedCandidateId: incomingRaw.convertedCandidateId
        ? String(incomingRaw.convertedCandidateId)
        : undefined,
      googleCalendarEventId: incomingRaw.googleCalendarEventId
        ? String(incomingRaw.googleCalendarEventId)
        : undefined,
      googleCalendarEventLink: incomingRaw.googleCalendarEventLink
        ? String(incomingRaw.googleCalendarEventLink)
        : undefined,
      manualProtectedFields: Array.isArray(incomingRaw.manualProtectedFields)
        ? (incomingRaw.manualProtectedFields as ResignationProtectedField[])
        : undefined,
      gasProtected: Boolean(incomingRaw.gasProtected),
      updatedAt: incomingRaw.updatedAt ? String(incomingRaw.updatedAt) : new Date().toISOString(),
    };
  }

  const protectedFields = new Set<ResignationProtectedField>(
    existing.manualProtectedFields || []
  );
  const isProtected = (field: ResignationProtectedField) =>
    gasWriteLocked || Boolean(existing.gasProtected) || protectedFields.has(field);

  const nextNationality = isProtected('nationality')
    ? normalizeResignationNationality(existing.nationality)
    : incomingNationality !== '国籍不明'
    ? incomingNationality
    : normalizeResignationNationality(existing.nationality);

  const nextResigDate = isProtected('resignationDate')
    ? existing.resignationDate
    : incomingResigDate || existing.resignationDate;

  const nextDeadline = isProtected('paperworkDeadline')
    ? existing.paperworkDeadline
    : incomingDeadline || existing.paperworkDeadline;

  const isExistingBogus = isBogusBirthDateInResignationField(existing.fullName, existing.resignationDate);
  const effectiveExistingResig = isExistingBogus ? '' : existing.resignationDate;
  const effectiveExistingDeadline = isExistingBogus ? '' : existing.paperworkDeadline;

  const autoMergedResigDate = isProtected('resignationDate') && !isExistingBogus
    ? effectiveExistingResig
    : incomingResigDate ||
      effectiveExistingResig ||
      extractResignationDateFromText(
        String(incomingRaw.handoverNotes || existing.handoverNotes || '')
      );

  const rawMergedDeadline = isProtected('paperworkDeadline') && !isExistingBogus
    ? effectiveExistingDeadline
    : incomingDeadline || effectiveExistingDeadline;

  const autoMergedDeadline = !autoMergedResigDate
    ? ''
    : (!rawMergedDeadline || rawMergedDeadline === autoMergedResigDate) &&
      !isProtected('paperworkDeadline')
      ? subtractDaysFromYmd(autoMergedResigDate, 3)
      : rawMergedDeadline;

  const mergedHandover = String(incomingRaw.handoverNotes || existing.handoverNotes || '').trim() || undefined;
  const mergedIndustry = String(incomingRaw.industry || existing.industry || '').trim() || undefined;

  return {
    ...existing,
    id: existing.id,
    managementCode: existing.managementCode || String(incomingRaw.managementCode || '').trim() || undefined,
    fullName: String(incomingRaw.fullName || existing.fullName).trim(),
    previousCompany: String(incomingRaw.previousCompany || existing.previousCompany).trim(),
    birthDate:
      existing.birthDate ||
      (isExistingBogus ? existing.resignationDate : '') ||
      incomingBirthDate ||
      extractBirthDateFromNotes(mergedHandover) ||
      undefined,
    joinDate: existing.joinDate || normalizeFlexibleDateToYmd(incomingRaw.joinDate) || undefined,
    nationality: nextNationality,
    resignationDate: autoMergedResigDate,
    resignationDateRaw:
      (isExistingBogus || isBogusIncomingResig) && !autoMergedResigDate
        ? '未確定・要確認'
        : existing.resignationDateRaw ||
          (String(incomingRaw.resignationDateRaw || '').trim() || undefined),
    paperworkDeadline: autoMergedDeadline,
    paperworkStatus: incomingRaw.paperworkStatus
      ? normalizePaperworkStatus(incomingRaw.paperworkStatus)
      : existing.paperworkStatus,
    recruitmentCategory:
      existing.recruitmentCategory ||
      (String(incomingRaw.recruitmentCategory || '').trim() || undefined),
    supportStaff:
      existing.supportStaff || (String(incomingRaw.supportStaff || '').trim() || undefined),
    rcMemo: existing.rcMemo || (String(incomingRaw.rcMemo || '').trim() || undefined),
    gender: existing.gender || (String(incomingRaw.gender || '').trim() || undefined),
    residenceCardNumber:
      existing.residenceCardNumber ||
      (String(incomingRaw.residenceCardNumber || '').trim().toUpperCase() || undefined),
    visaExpiry:
      existing.visaExpiry || normalizeFlexibleDateToYmd(incomingRaw.visaExpiry) || undefined,
    address: existing.address || (String(incomingRaw.address || '').trim() || undefined),
    jobCategory:
      existing.jobCategory ||
      (String(incomingRaw.jobCategory || '').trim() ||
        mapIndustryToDefaultJobCategory(mergedIndustry) ||
        undefined),
    resignationReasonCode:
      existing.resignationReasonCode ||
      (String(incomingRaw.resignationReasonCode || '').trim() || undefined),
    supportEndDate:
      existing.supportEndDate ||
      normalizeFlexibleDateToYmd(incomingRaw.supportEndDate) ||
      autoMergedResigDate ||
      undefined,
    submissionMethod:
      existing.submissionMethod ||
      (String(incomingRaw.submissionMethod || '').trim() || undefined),
    handoverNotes: mergedHandover,
    newJobNeed: String(incomingRaw.newJobNeed || existing.newJobNeed || '').trim() || undefined,
    phone: String(incomingRaw.phone || existing.phone || '').trim() || undefined,
    fbName: String(incomingRaw.fbName || existing.fbName || '').trim() || undefined,
    fbProfileUrl: String(incomingRaw.fbProfileUrl || existing.fbProfileUrl || '').trim() || undefined,
    industry: mergedIndustry,
    jlpt: String(incomingRaw.jlpt || existing.jlpt || '').trim() || undefined,
    convertedCandidateId:
      (incomingRaw.convertedCandidateId ? String(incomingRaw.convertedCandidateId) : undefined) ||
      existing.convertedCandidateId,
    googleCalendarEventId:
      (incomingRaw.googleCalendarEventId ? String(incomingRaw.googleCalendarEventId) : undefined) ||
      existing.googleCalendarEventId,
    googleCalendarEventLink:
      (incomingRaw.googleCalendarEventLink ? String(incomingRaw.googleCalendarEventLink) : undefined) ||
      existing.googleCalendarEventLink,
    manualProtectedFields:
      protectedFields.size > 0 ? Array.from(protectedFields) : existing.manualProtectedFields,
    gasProtected: Boolean(existing.gasProtected || protectedFields.size > 0),
    updatedAt: existing.updatedAt || new Date().toISOString(),
  };
}

export function getJstTodayYmd(): string {
  return new Date(Date.now() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10);
}

export function subtractDaysFromYmd(rawYmd?: string, days = 3): string {
  const ymd = normalizeFlexibleDateToYmd(rawYmd);
  if (!ymd) return '';
  const [y, m, d] = ymd.split('-').map(Number);
  if (!y || !m || !d) return '';
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (
    dt.getUTCFullYear() !== y ||
    dt.getUTCMonth() !== m - 1 ||
    dt.getUTCDate() !== d
  ) {
    return '';
  }
  const shifted = new Date(dt.getTime() - days * 86400000);
  return shifted.toISOString().slice(0, 10);
}

export function addDaysToYmd(rawYmd?: string, days = 14): string {
  return subtractDaysFromYmd(rawYmd, -days);
}

export function diffDaysFromYmd(fromYmd?: string, toYmd?: string): number {
  const f = normalizeFlexibleDateToYmd(fromYmd);
  const t = normalizeFlexibleDateToYmd(toYmd);
  if (!f || !t) return 0;
  const [fy, fm, fd] = f.split('-').map(Number);
  const [ty, tm, td] = t.split('-').map(Number);
  return Math.round((Date.UTC(ty, tm - 1, td) - Date.UTC(fy, fm - 1, fd)) / 86400000);
}

export type NyukanEigyoPresetId =
  | 'nyukan_single'
  | 'nyukan_doc_request_short'
  | 'nyukan_batch'
  | 'nyukan_change'
  | 'nyukan_urgent'
  | 'nyukan_cc_internal_overdue'
  | 'nyukan_cc_expired_permit';

export function abbreviateCompanyKabushiki(name = ''): string {
  return String(name || '')
    .replace(/\s*株式会社\s*/g, '（株）')
    .replace(/\s*\(株\)\s*/g, '（株）')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

function formatYmdToJapaneseShort(raw?: string): string {
  const norm = normalizeFlexibleDateToYmd(raw || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(norm)) return '';
  const [y, m, d] = norm.split('-').map(Number);
  if (!y || !m || !d || m < 1 || m > 12 || d < 1 || d > 31) return '';
  return `${y}年${m}月${d}日`;
}

export function buildEigyoResignationShareMessage(params: {
  companyName?: string;
  peopleNames: string[];
  resignationDate?: string;
  lastWorkDate?: string;
  dormitoryMoveOutDate?: string;
  paperworkDeadline?: string;
  notes?: string;
  formTypeLabel?: string; // e.g. '第3-1-2号（雇用契約終了届）'
  isChangeNotice?: boolean;
  extraNotes?: string;
  isUrgent?: boolean;
}): string {
  const comp = abbreviateCompanyKabushiki(String(params.companyName || '').trim()) || '貴社';
  const names = Array.from(
    new Set((params.peopleNames || []).map((n) => String(n || '').trim()).filter(Boolean))
  );
  const rawForm = String(params.formTypeLabel || '').trim();
  const isChange =
    Boolean(params.isChangeNotice) || /3-1-1|変更|1-6|就業場所/.test(rawForm);

  const normResigYmd = normalizeFlexibleDateToYmd(params.resignationDate || '');
  const deadlineYmd = normResigYmd ? addDaysToYmd(normResigYmd, 14) : '';
  const dateLine = normResigYmd
    ? `・${isChange ? '変更日' : '退職日'}：${normResigYmd}（提出期限：${deadlineYmd}）`
    : '・提出期限：2週間以内';

  if (isChange) {
    const count = names.length || 1;
    const targetLine =
      count > 1
        ? `【${comp}】${count}名の事業所変更書類${params.isUrgent ? '（至急）' : ''}お願いいたします。`
        : `【${comp}】${names[0] ? `${names[0]}様` : '対象者様'}の事業所変更書類${params.isUrgent ? '（至急）' : ''}お願いいたします。`;
    const batchLine =
      count > 1 && names.length > 0 ? `（対象：${names.map((n) => `${n}様`).join('、')}）` : '';
    return sanitizeEigyoShareMessage(
      [
        'お疲れ様です。',
        targetLine,
        ...(batchLine ? [batchLine] : []),
        ...(normResigYmd ? [dateLine] : []),
        '①書類を先方へ共有',
        '②ご担当者・署名・署名日をご記入',
        '③所管の入管へ2週間以内に提出',
        'よろしくお願いいたします。',
      ].join('\n')
    );
  }

  const targetLabel =
    names.length > 1
      ? `${names.join('、')}（${names.length}名）（前職：${comp}）`
      : `${names[0] || '対象者'}（前職：${comp}）`;
  const lastWorkLabel = formatYmdToJapaneseShort(params.lastWorkDate) || '未定';
  const dormLabel = formatYmdToJapaneseShort(params.dormitoryMoveOutDate) || 'なし';
  const resigLabel = formatYmdToJapaneseShort(normResigYmd) || '未定';
  const resolvedDeadlineYmd =
    normalizeFlexibleDateToYmd(params.paperworkDeadline || '') || deadlineYmd;
  const deadlineLabel = formatYmdToJapaneseShort(resolvedDeadlineYmd) || '未定';
  const rawNotes = cleanResignationScheduleRemarks(
    String(params.notes ?? params.extraNotes ?? '')
  );
  const notesLabel = rawNotes || 'なし';
  const urgentLine = params.isUrgent
    ? '※期限が迫っておりますため、お早めにご対応お願いいたします。'
    : '';

  return sanitizeEigyoShareMessage(
    [
      'お疲れ様です。退職・退去スケジュールの共有です。',
      '',
      `・対象者：${targetLabel}`,
      `・最終出社日：${lastWorkLabel}`,
      `・寮退去日：${dormLabel}`,
      `・正式な退職日：${resigLabel}`,
      `・書類提出期限：${deadlineLabel}`,
      `・備考：${notesLabel}`,
      ...(urgentLine ? ['', urgentLine] : []),
    ].join('\n')
  );
}

const REDUNDANT_IDENTITY_CLAUSE_RX =
  /^(?:対象者|氏名|前職|会社名?)\s*[:：].+$/;

const REDUNDANT_SCHEDULE_CLAUSE_RX =
  /^(?:[・\-]\s*)?(?:最終出社日?|寮退去日?|正式な退職日|予定退職日|旧退職日|元退職日|退職予定日?|退職日|入管提出期限|書類提出期限|提出期限|期限)\s*[:：]?\s*(?:(?:\d{4}\s*[年\/.\-]\s*\d{1,2}\s*[月\/.\-]\s*\d{1,2}(?:\s*日)?|\d{1,2}\s*月\s*\d{1,2}\s*日|\d{1,2}\s*[\/.\-]\s*\d{1,2}|未定|未確定|なし|無|確認中|要確認|\?|？)\s*(?:[（(](?:予定|仮|頃|まで|2週間以内|未定|要確認)[)）])?\s*)/;

const BOILERPLATE_SHARE_LINE_RX =
  /^(?:お疲れ様です[。！!]*|よろしくお願いいたします[。！!]*|こちらお願いいたします[。！!]*|退職[・\/]退去スケジュールの共有です[。！!]*|[①②③④⑤]\s*(?:(?:こちらの)?書類を先方へ共有|ご担当者[・、]署名[・、]署名日をご記入|所管の入管へ.*提出).*)$/;

function normalizeMemoClauseKey(value: string): string {
  return String(value || '')
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s・、,。./／\\\-‐–—:：()（）【】\[\]「」『』!！?？]+/g, '')
    .trim();
}

export function cleanResignationScheduleRemarks(raw?: string): string {
  const cleaned = stripAiFormattingNoise(String(raw ?? ''));
  if (!cleaned) return '';

  const rawClauses = cleaned
    .split(/\r?\n|\s+(?:\/|／|｜|\|)\s+/)
    .map((part) => part.trim())
    .filter(Boolean);

  const seenKeys = new Set<string>();
  const kept: string[] = [];

  for (let clause of rawClauses) {
    // Strip leading bullet or repeated "備考：" label
    clause = clause.replace(/^[・\-]\s*/, '').replace(/^備考\s*[:：]\s*/, '').trim();
    if (!clause) continue;
    if (BOILERPLATE_SHARE_LINE_RX.test(clause)) continue;
    if (REDUNDANT_IDENTITY_CLAUSE_RX.test(clause)) continue;

    // Strip redundant schedule/date prefix if present (keep meaningful trailing note e.g. 有給消化あり)
    while (REDUNDANT_SCHEDULE_CLAUSE_RX.test(clause)) {
      const stripped = clause
        .replace(REDUNDANT_SCHEDULE_CLAUSE_RX, '')
        .replace(/^[\s、,・\/／;；\-–—]+/, '')
        .trim();
      // Unwrap standalone parentheses when only trailing note remains, e.g. （有給消化あり） -> 有給消化あり
      const unwrapped = stripped.match(/^[（(]([^()（）]+)[)）]$/)
        ? stripped.slice(1, -1).trim()
        : stripped;
      if (unwrapped === clause) break;
      clause = unwrapped;
    }

    if (!clause) continue;
    // Skip clauses that became purely label-only stubs (e.g. "最終出社日", "退職日:", "なし")
    if (
      /^(?:対象者|最終出社日?|寮退去日?|正式な退職日|予定退職日|旧退職日|元退職日|退職日|書類提出期限|提出期限|入管提出期限|備考|なし|無|未定|[\d\/.\-年月日?？]+)\s*[:：]?\s*$/.test(
        clause
      )
    ) {
      continue;
    }

    const key = normalizeMemoClauseKey(clause);
    if (!key || seenKeys.has(key)) continue;
    seenKeys.add(key);
    kept.push(clause);
  }

  return kept.join(' / ');
}

export function buildNyukanEigyoPresetMessage(
  presetId: NyukanEigyoPresetId,
  params: {
    companyName?: string;
    peopleNames: string[];
    resignationDate?: string;
    lastWorkDate?: string;
    dormitoryMoveOutDate?: string;
    paperworkDeadline?: string;
    notes?: string;
    formTypeLabel?: string;
    includeForm34Note?: boolean;
    currentText?: string;
  }
): string {
  const comp = abbreviateCompanyKabushiki(String(params.companyName || '').trim()) || '貴社';
  const names = Array.from(
    new Set((params.peopleNames || []).map((n) => String(n || '').trim()).filter(Boolean))
  );
  const normResigYmd = normalizeFlexibleDateToYmd(params.resignationDate || '');
  const deadlineYmd = normResigYmd ? addDaysToYmd(normResigYmd, 14) : '';
  const dateLine = normResigYmd
    ? `・${presetId === 'nyukan_change' ? '変更日' : '退職日'}：${normResigYmd}（提出期限：${deadlineYmd}）`
    : '';

  if (presetId === 'nyukan_doc_request_short') {
    const isForm34 =
      Boolean(params.includeForm34Note) ||
      /3-4|受入れ困難/.test(String(params.formTypeLabel || ''));
    const target =
      names.length > 1
        ? `${comp} ${names.length}名（${names.join('、')}）`
        : `${comp} ${names[0] ? `${names[0]}さん` : '対象者様'}`;
    const resolvedDeadlineYmd =
      normalizeFlexibleDateToYmd(params.paperworkDeadline || '') || deadlineYmd;
    const deadlineShort = formatYmdToJapaneseShort(resolvedDeadlineYmd);
    const deadlineStep = deadlineShort
      ? `③所管の入管へ提出（提出期限：${deadlineShort}）`
      : '③所管の入管へ2週間以内に提出';
    const form34Line = isForm34
      ? '※参考様式第3-4号（受入れ困難届）もあわせてご提出お願いします。'
      : '';

    return sanitizeEigyoShareMessage(
      [
        'お疲れ様です。',
        `${target}の${isForm34 ? '退職・受入れ困難' : '退職'}書類お願いいたします。`,
        '①書類を先方へ共有',
        '②ご担当者・署名・署名日をご記入',
        deadlineStep,
        ...(form34Line ? [form34Line] : []),
        'よろしくお願いいたします。',
      ].join('\n')
    );
  }

  if (presetId === 'nyukan_single') {
    return buildEigyoResignationShareMessage({
      companyName: params.companyName,
      peopleNames: names.length > 0 ? [names[0]] : [],
      resignationDate: params.resignationDate,
      lastWorkDate: params.lastWorkDate,
      dormitoryMoveOutDate: params.dormitoryMoveOutDate,
      paperworkDeadline: params.paperworkDeadline,
      notes: params.notes,
      formTypeLabel: params.formTypeLabel,
      isChangeNotice: false,
    });
  }

  if (presetId === 'nyukan_batch') {
    return buildEigyoResignationShareMessage({
      companyName: params.companyName,
      peopleNames: names,
      resignationDate: params.resignationDate,
      lastWorkDate: params.lastWorkDate,
      dormitoryMoveOutDate: params.dormitoryMoveOutDate,
      paperworkDeadline: params.paperworkDeadline,
      notes: params.notes,
      formTypeLabel: params.formTypeLabel,
      isChangeNotice: false,
    });
  }

  if (presetId === 'nyukan_change') {
    const count = names.length || 1;
    const targetLine =
      count > 1
        ? `【${comp}】${count}名の事業所変更書類お願いいたします。`
        : `【${comp}】${names[0] ? `${names[0]}様` : '対象者様'}の事業所変更書類お願いいたします。`;
    const batchLine =
      count > 1 && names.length > 0 ? `（対象：${names.map((n) => `${n}様`).join('、')}）` : '';
    return sanitizeEigyoShareMessage(
      [
        'お疲れ様です。',
        targetLine,
        ...(batchLine ? [batchLine] : []),
        ...(dateLine ? [dateLine] : []),
        '①書類を先方へ共有',
        '②ご担当者・署名・署名日をご記入',
        '③所管の入管へ2週間以内に提出',
        'よろしくお願いいたします。',
      ].join('\n')
    );
  }

  // nyukan_urgent: preserve current message core and add concise urgent request
  const urgentSentence = '※期限が迫っておりますため、お早めにご対応お願いいたします。';
  const baseText = sanitizeEigyoShareMessage(String(params.currentText || ''));
  if (baseText) {
    if (baseText.includes('期限が迫っておりますため')) {
      return baseText;
    }
    if (baseText.includes('よろしくお願いいたします。')) {
      return sanitizeEigyoShareMessage(
        baseText.replace('よろしくお願いいたします。', `${urgentSentence}\nよろしくお願いいたします。`)
      );
    }
    if (baseText.includes('こちらお願いいたします。')) {
      return sanitizeEigyoShareMessage(
        baseText.replace('こちらお願いいたします。', `${urgentSentence}\nよろしくお願いいたします。`)
      );
    }
    return sanitizeEigyoShareMessage(`${baseText}\n\n${urgentSentence}`);
  }

  return buildEigyoResignationShareMessage({
    companyName: params.companyName,
    peopleNames: params.peopleNames,
    resignationDate: params.resignationDate,
    lastWorkDate: params.lastWorkDate,
    dormitoryMoveOutDate: params.dormitoryMoveOutDate,
    paperworkDeadline: params.paperworkDeadline,
    notes: params.notes,
    formTypeLabel: params.formTypeLabel,
    isUrgent: true,
  });
}

export function extractResignationDateFromText(text?: string): string {
  const raw = String(text || '').trim();
  if (!raw) return '';

  const todayYmd = getJstTodayYmd();
  const currentYear = Number(todayYmd.slice(0, 4));
  const currentMonth = Number(todayYmd.slice(5, 7));
  const pad = (n: number) => String(n).padStart(2, '0');

  const isValidYmd = (y: number, m: number, d: number) => {
    if (m < 1 || m > 12 || d < 1 || d > 31) return false;
    const dt = new Date(Date.UTC(y, m - 1, d));
    return (
      dt.getUTCFullYear() === y &&
      dt.getUTCMonth() === m - 1 &&
      dt.getUTCDate() === d
    );
  };

  // 1. Explicit YYYY-MM-DD / YYYY/MM/DD / YYYY年M月D日
  const fullMatch = raw.match(/(\d{4})\s*[年\/.\-]\s*(\d{1,2})\s*[月\/.\-]\s*(\d{1,2})/);
  if (fullMatch) {
    const y = Number(fullMatch[1]);
    const m = Number(fullMatch[2]);
    const d = Number(fullMatch[3]);
    if (isValidYmd(y, m, d)) {
      return `${y}-${pad(m)}-${pad(d)}`;
    }
  }

  // 2. End of month: "2026年12月末", "12月末", "11月末", "cuối tháng 12"
  const monthEndMatch =
    raw.match(/(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*末/) ||
    raw.match(/cuối\s*tháng\s*(\d{1,2})(?:\s*[\/\-]\s*(\d{4}))?/i);
  if (monthEndMatch) {
    const isCuoiThang = /^cuối/i.test(monthEndMatch[0]);
    const m = Number(isCuoiThang ? monthEndMatch[1] : monthEndMatch[2]);
    const explicitYear = isCuoiThang ? monthEndMatch[2] : monthEndMatch[1];
    if (m >= 1 && m <= 12) {
      const y = explicitYear
        ? Number(explicitYear)
        : m < currentMonth - 2
        ? currentYear + 1
        : currentYear;
      const lastDay = new Date(Date.UTC(y, m, 0)).getUTCDate();
      return `${y}-${pad(m)}-${pad(lastDay)}`;
    }
  }

  // 3. Japanese M月D日 (e.g. "11月30日")
  const jpShortMatch = raw.match(/(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (jpShortMatch) {
    const m = Number(jpShortMatch[1]);
    const d = Number(jpShortMatch[2]);
    const y = m < currentMonth - 2 ? currentYear + 1 : currentYear;
    if (isValidYmd(y, m, d)) {
      return `${y}-${pad(m)}-${pad(d)}`;
    }
  }

  // 4. Numeric DD/MM or MM/DD near context ("nghỉ 30/11", "退職 11/30")
  const slashMatch = raw.match(
    /(?:nghỉ(?:\s*việc)?|退職|ngày|date)\s*[:：]?\s*(\d{1,2})\s*[\/.\-]\s*(\d{1,2})/i
  );
  if (slashMatch) {
    const a = Number(slashMatch[1]);
    const b = Number(slashMatch[2]);
    let m = a;
    let d = b;
    if (a > 12 && b <= 12) {
      d = a;
      m = b;
    } else if (b > 12 && a <= 12) {
      m = a;
      d = b;
    } else {
      // Vietnamese DD/MM convention by default for slash
      d = a;
      m = b;
    }
    const y = m < currentMonth - 2 ? currentYear + 1 : currentYear;
    if (isValidYmd(y, m, d)) {
      return `${y}-${pad(m)}-${pad(d)}`;
    }
  }

  return '';
}

export function normalizeAndAutoComputeResignationDates(
  record: ResignationRecord
): ResignationRecord {
  const rawResigYmd = normalizeFlexibleDateToYmd(record.resignationDate);
  const isBogusDobInResig = isBogusBirthDateInResignationField(record.fullName, rawResigYmd);

  const notesBirthDate =
    extractBirthDateFromNotes(record.handoverNotes) || extractBirthDateFromNotes(record.rcMemo);
  const nextBirthDate =
    normalizeFlexibleDateToYmd(record.birthDate) ||
    (isBogusDobInResig ? rawResigYmd : '') ||
    notesBirthDate ||
    undefined;

  // Guard against extractResignationDateFromText matching "生年月日: YYYY/M/D" when resignationDate is blank
  const notesWithoutDob = String(record.handoverNotes || '').replace(
    /(?:生年月日|DOB|Ngày\s*sinh|Birth(?:\s*date)?)\s*[:：]?\s*\d{4}\s*[年\/.\-]\s*\d{1,2}\s*[月\/.\-]\s*\d{1,2}/gi,
    ''
  );
  const extractedResig = extractResignationDateFromText(notesWithoutDob);

  const normalizedResig = isBogusDobInResig
    ? ''
    : rawResigYmd ||
      (isBogusBirthDateInResignationField(record.fullName, extractedResig) ? '' : extractedResig);

  let normalizedDeadline = !normalizedResig || isBogusDobInResig
    ? ''
    : normalizeFlexibleDateToYmd(record.paperworkDeadline);

  if (
    normalizedResig &&
    (!normalizedDeadline || normalizedDeadline === normalizedResig)
  ) {
    normalizedDeadline = subtractDaysFromYmd(normalizedResig, 3);
  }

  const nextResigRaw = isBogusDobInResig
    ? '未確定・要確認'
    : record.resignationDateRaw;
  const nextJobCategory =
    record.jobCategory || mapIndustryToDefaultJobCategory(record.industry) || undefined;
  const nextSupportEndDate =
    normalizeFlexibleDateToYmd(record.supportEndDate) || normalizedResig || undefined;

  if (
    normalizedResig === (record.resignationDate || '') &&
    normalizedDeadline === (record.paperworkDeadline || '') &&
    (nextBirthDate || '') === (record.birthDate || '') &&
    (nextResigRaw || '') === (record.resignationDateRaw || '') &&
    (nextJobCategory || '') === (record.jobCategory || '') &&
    (nextSupportEndDate || '') === (record.supportEndDate || '')
  ) {
    return record;
  }

  return {
    ...record,
    birthDate: nextBirthDate,
    resignationDate: normalizedResig,
    resignationDateRaw: nextResigRaw,
    paperworkDeadline: normalizedDeadline,
    jobCategory: nextJobCategory,
    supportEndDate: nextSupportEndDate,
  };
}

export function normalizeFlexibleDateToYmd(raw: unknown): string {
  if (raw === null || raw === undefined || raw === '') return '';
  if (typeof raw === 'number' && raw > 20000 && raw < 80000) {
    // Excel serial date
    const utcDays = Math.floor(raw - 25569);
    const dt = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(dt.getTime())) {
      return dt.toISOString().slice(0, 10);
    }
  }
  const text = String(raw).trim();
  if (!text) return '';

  // YYYY-MM-DD or YYYY/MM/DD or YYYY年MM月DD日
  const ymd = text.match(/(\d{4})\s*[年\/.\-]\s*(\d{1,2})\s*[月\/.\-]\s*(\d{1,2})/);
  if (ymd) {
    const y = ymd[1];
    const m = String(Number(ymd[2])).padStart(2, '0');
    const d = String(Number(ymd[3])).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  // DD/MM/YYYY or DD-MM-YYYY
  const dmy = text.match(/^(\d{1,2})\s*[\/.\-]\s*(\d{1,2})\s*[\/.\-]\s*(\d{4})$/);
  if (dmy) {
    const d = String(Number(dmy[1])).padStart(2, '0');
    const m = String(Number(dmy[2])).padStart(2, '0');
    const y = dmy[3];
    return `${y}-${m}-${d}`;
  }

  return '';
}

export function normalizePaperworkStatus(raw: unknown): ResignationPaperworkStatus {
  const s = String(raw || '').trim().toLowerCase();
  if (!s) return 'Chưa làm';
  if (/hoàn\s*tất|done|complete|完了|済/.test(s)) return 'Hoàn tất';
  if (/đã\s*gửi|sent|提出済|送付/.test(s)) return 'Đã gửi công ty';
  if (/đang\s*thu\s*thập|collecting|đang\s*làm|in\s*progress|準備中|収集中/.test(s))
    return 'Đang thu thập';
  return 'Chưa làm';
}

export function getResignationStatusLabel(
  status?: string,
  lang: 'vi' | 'jp' = 'vi'
): string {
  const norm = normalizePaperworkStatus(status);
  if (lang === 'jp') {
    if (norm === 'Chưa làm') return '未着手';
    if (norm === 'Đang thu thập') return '書類収集中';
    if (norm === 'Đã gửi công ty') return '企業提出済';
    if (norm === 'Hoàn tất') return '手続完了';
  }
  return norm;
}

export function getResignationCompanyLabel(
  previousCompany?: string,
  lang: 'vi' | 'jp' = 'vi'
): string {
  const raw = String(previousCompany || '').trim();
  if (!raw || raw === 'Chưa rõ công ty cũ' || raw === '前職企業未設定') {
    return lang === 'jp' ? '前職企業未設定' : 'Chưa rõ công ty cũ';
  }
  return raw;
}

export function hasUnconfirmedResignationDate(record: ResignationRecord): boolean {
  if (record.paperworkStatus === 'Hoàn tất') return false;
  if (/[?？]|未確定|未定/.test(String(record.resignationDateRaw || ''))) return true;
  const resig = normalizeFlexibleDateToYmd(record.resignationDate);
  const dead = normalizeFlexibleDateToYmd(record.paperworkDeadline);
  return !resig || !dead;
}

export interface ResignationDeadlineAssessment {
  daysLeft: number | null;
  urgency: 'done' | 'overdue' | 'urgent3' | 'warn7' | 'normal';
  label: string;
}

export function assessResignationDeadline(
  deadlineYmd?: string,
  status?: string,
  lang: 'vi' | 'jp' = 'vi'
): ResignationDeadlineAssessment {
  if (status === 'Hoàn tất') {
    return {
      daysLeft: null,
      urgency: 'done',
      label: lang === 'jp' ? '手続完了' : 'Hoàn tất thủ tục',
    };
  }
  const ymd = normalizeFlexibleDateToYmd(deadlineYmd);
  if (!ymd) {
    return {
      daysLeft: null,
      urgency: 'normal',
      label: lang === 'jp' ? '提出期限未設定' : 'Chưa đặt hạn nộp',
    };
  }

  const todayYmd = getJstTodayYmd();
  const [ty, tm, td] = todayYmd.split('-').map(Number);
  const [dy, dm, dd] = ymd.split('-').map(Number);
  const todayUtc = Date.UTC(ty, tm - 1, td);
  const deadUtc = Date.UTC(dy, dm - 1, dd);
  const daysLeft = Math.round((deadUtc - todayUtc) / 86400000);

  if (daysLeft < 0) {
    return {
      daysLeft,
      urgency: 'overdue',
      label:
        lang === 'jp'
          ? `⚠️ 提出期限 ${Math.abs(daysLeft)}日超過 (${ymd})`
          : `⚠️ Quá hạn nộp giấy tờ ${Math.abs(daysLeft)} ngày (${ymd})`,
    };
  }
  if (daysLeft === 0) {
    return {
      daysLeft: 0,
      urgency: 'urgent3',
      label:
        lang === 'jp'
          ? `⚠️ 提出期限 本日 (${ymd})`
          : `⚠️ Hạn nộp giấy tờ HÔM NAY (${ymd})`,
    };
  }
  if (daysLeft <= 3) {
    return {
      daysLeft,
      urgency: 'urgent3',
      label:
        lang === 'jp'
          ? `⚠️ 提出期限まで残り${daysLeft}日 (${ymd})`
          : `⚠️ Sắp đến hạn nộp giấy tờ trong ${daysLeft} ngày (${ymd})`,
    };
  }
  if (daysLeft <= 7) {
    return {
      daysLeft,
      urgency: 'warn7',
      label: lang === 'jp' ? `残り${daysLeft}日 (${ymd})` : `Còn ${daysLeft} ngày (${ymd})`,
    };
  }
  return {
    daysLeft,
    urgency: 'normal',
    label: lang === 'jp' ? `残り${daysLeft}日 (${ymd})` : `Còn ${daysLeft} ngày (${ymd})`,
  };
}

export interface ResignationImportPreviewRow extends ResignationRecord {
  _rowIndex: number;
  _isValid: boolean;
  _warning?: string;
}

const COLUMN_ALIASES: Record<keyof Omit<ResignationRecord, 'id'>, RegExp[]> = {
  managementCode: [/管理番号|mã\s*quản\s*lý|code/i],
  fullName: [/họ\s*(?:và\s*)?tên|tên\s*ứng\s*viên|氏名|名前|full\s*name|name/i],
  nationality: [/quốc\s*tịch|quoc\s*tich|国籍|nationality|country/i],
  previousCompany: [/công\s*ty\s*cũ|nơi\s*làm\s*cũ|前職|退職(?:会社|先|企業)|企業名|会社名|company/i],
  birthDate: [/生年月日|ngày\s*sinh|dob|birth/i],
  joinDate: [/入社日|ngày\s*vào\s*công\s*ty/i],
  lastWorkDate: [/最終出社日|ngày\s*làm\s*cuối/i],
  tenureMonths: [/勤続月数|thâm\s*niên/i],
  paidLeaveDays: [/有給|phép\s*năm/i],
  resignationDate: [/ngày\s*nghỉ\s*việc|退職日|退社日|resignation\s*date|nghỉ\s*việc/i],
  dormitoryMoveOutDate: [/退去日|ngày\s*ra\s*ktx/i],
  resignationDateRaw: [],
  paperworkDeadline: [/hạn\s*(?:chót\s*)?(?:làm|nộp)?\s*giấy\s*tờ|hạn\s*nộp|書類提出期限|提出期限|deadline/i],
  paperworkStatus: [/trạng\s*thái|tình\s*trạng|進捗|ステータス|status/i],
  recruitmentCategory: [/区分|招|転/i],
  supportStaff: [/支援担当|phụ\s*trách\s*hỗ\s*trợ/i],
  rcMemo: [/rc\s*メモ|rcメモ/i],
  gender: [/性別|giới\s*tính/i],
  residenceCardNumber: [/在留カード番号|số\s*thẻ/i],
  visaExpiry: [/在留期限|hạn\s*thẻ|hạn\s*visa/i],
  address: [/住居地|現住所|địa\s*chỉ|address/i],
  jobCategory: [/業務区分/i],
  resignationReasonCode: [/終了事由|lý\s*do\s*nghỉ/i],
  turnoverReasonCategory: [],
  exitDocsChecklist: [],
  lifecycleTimeline: [],
  supportEndDate: [/支援委託契約終了日/i],
  supportEndLegalDeadline: [],
  submissionMethod: [/届出方法/i],
  handoverNotes: [/ghi\s*chú\s*bàn\s*giao|bàn\s*giao|ghi\s*chú|メモ|引継|備考|notes?/i],
  newJobNeed: [/nhu\s*cầu\s*chuyển\s*việc|nhu\s*cầu|nguyện\s*vọng|転職希望|希望/i],
  phone: [/sđt|điện\s*thoại|phone|tel|連絡先/i],
  fbName: [/facebook|fb|tên\s*fb/i],
  fbProfileUrl: [/link\s*fb|fb\s*url|facebook\s*url/i],
  industry: [/ngành|職種|分野|industry/i],
  jlpt: [/jlpt|tiếng\s*nhật|日本語/i],
  convertedCandidateId: [],
  googleCalendarEventId: [],
  googleCalendarEventLink: [],
  manualProtectedFields: [],
  gasProtected: [],
  completedAt: [],
  updatedAt: [],
};

export async function parseResignationSpreadsheetFile(
  file: File
): Promise<{ rows: ResignationImportPreviewRow[]; sheetName: string }> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellDates: false });
  const sheetName = wb.SheetNames[0] || 'Sheet1';
  const ws = wb.Sheets[sheetName];
  if (!ws) return { rows: [], sheetName };

  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
    header: 1,
    defval: '',
  });
  if (matrix.length === 0) return { rows: [], sheetName };

  // Locate header row within top 8 rows
  let headerRowIdx = 0;
  let bestScore = -1;
  for (let r = 0; r < Math.min(8, matrix.length); r++) {
    const rowCells = (matrix[r] || []).map((c) => String(c || '').trim());
    let score = 0;
    for (const cell of rowCells) {
      if (!cell) continue;
      if (Object.values(COLUMN_ALIASES).some((rxs) => rxs.some((rx) => rx.test(cell)))) {
        score += 1;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      headerRowIdx = r;
    }
  }

  const headers = (matrix[headerRowIdx] || []).map((c) => String(c || '').trim());
  const colIndexMap: Partial<Record<keyof ResignationRecord, number>> = {};

  headers.forEach((h, idx) => {
    if (!h) return;
    (Object.keys(COLUMN_ALIASES) as Array<keyof Omit<ResignationRecord, 'id'>>).forEach(
      (field) => {
        if (colIndexMap[field] !== undefined) return;
        if (COLUMN_ALIASES[field].some((rx) => rx.test(h))) {
          colIndexMap[field] = idx;
        }
      }
    );
  });

  // Fallback positional mapping if headers weren't matched clearly
  if (colIndexMap.fullName === undefined && headers.length >= 2) {
    colIndexMap.fullName = 0;
    colIndexMap.nationality = colIndexMap.nationality ?? 1;
    colIndexMap.previousCompany = colIndexMap.previousCompany ?? 2;
    colIndexMap.resignationDate = colIndexMap.resignationDate ?? 3;
    colIndexMap.paperworkDeadline = colIndexMap.paperworkDeadline ?? 4;
    colIndexMap.paperworkStatus = colIndexMap.paperworkStatus ?? 5;
    colIndexMap.handoverNotes = colIndexMap.handoverNotes ?? 6;
    colIndexMap.newJobNeed = colIndexMap.newJobNeed ?? 7;
  }

  const getCell = (row: unknown[], field: keyof ResignationRecord): unknown => {
    const idx = colIndexMap[field];
    if (idx === undefined) return '';
    return row[idx] ?? '';
  };

  const parsedRows: ResignationImportPreviewRow[] = [];
  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const nonEmptyCount = row.filter((c) => String(c || '').trim() !== '').length;
    if (nonEmptyCount === 0) continue;

    const fullName = String(getCell(row, 'fullName') || '').trim();
    const previousCompany = String(getCell(row, 'previousCompany') || '').trim();
    const managementCode = String(getCell(row, 'managementCode') || '').trim();
    const rawNationality = getCell(row, 'nationality');
    let nationality = normalizeResignationNationality(rawNationality);
    if (nationality === '国籍不明' && fullName) {
      const inferred = suggestNationalityFromName(fullName);
      if (inferred) nationality = inferred;
    }
    const handoverNotes = String(getCell(row, 'handoverNotes') || '').trim();
    const birthDate = normalizeFlexibleDateToYmd(getCell(row, 'birthDate')) || undefined;
    const joinDate = normalizeFlexibleDateToYmd(getCell(row, 'joinDate')) || undefined;
    const rawResigCell = String(getCell(row, 'resignationDate') || '').trim();
    const hasTentativeQuestion = /[?？]|未確定|未定/.test(rawResigCell);
    const parsedResig = hasTentativeQuestion
      ? ''
      : normalizeFlexibleDateToYmd(rawResigCell) || extractResignationDateFromText(handoverNotes);
    const isBogusResig = isBogusBirthDateInResignationField(fullName, parsedResig);
    const resignationDate = isBogusResig ? '' : parsedResig;
    let paperworkDeadline = !resignationDate
      ? ''
      : normalizeFlexibleDateToYmd(getCell(row, 'paperworkDeadline'));
    if (
      resignationDate &&
      (!paperworkDeadline || paperworkDeadline === resignationDate)
    ) {
      paperworkDeadline = subtractDaysFromYmd(resignationDate, 3);
    }
    const paperworkStatus = normalizePaperworkStatus(getCell(row, 'paperworkStatus'));
    const newJobNeed = String(getCell(row, 'newJobNeed') || '').trim();
    const phone = String(getCell(row, 'phone') || '').trim();
    const fbName = String(getCell(row, 'fbName') || '').trim();
    const industry = String(getCell(row, 'industry') || '').trim();
    const jlpt = String(getCell(row, 'jlpt') || '').trim();
    const gender = String(getCell(row, 'gender') || '').trim() || undefined;
    const residenceCardNumber = sanitizeResidenceCardNumber(getCell(row, 'residenceCardNumber')) || undefined;
    const visaExpiry = normalizeFlexibleDateToYmd(getCell(row, 'visaExpiry')) || undefined;
    const address = String(getCell(row, 'address') || '').trim() || undefined;
    const recruitmentCategory = String(getCell(row, 'recruitmentCategory') || '').trim() || undefined;
    const supportStaff = String(getCell(row, 'supportStaff') || '').trim() || undefined;
    const rcMemo = String(getCell(row, 'rcMemo') || '').trim() || undefined;

    const warnings: string[] = [];
    if (!fullName) warnings.push('Thiếu Họ tên');
    if (nationality === '国籍不明') warnings.push('Chưa rõ quốc tịch (cần chọn)');
    if (!previousCompany) warnings.push('Thiếu Công ty cũ');
    if (!resignationDate) warnings.push('退職日未確定');

    parsedRows.push({
      id: `resig_${Date.now()}_${r}`,
      managementCode: managementCode || undefined,
      fullName: fullName || `Chưa rõ tên (Dòng ${r + 1})`,
      nationality,
      previousCompany: previousCompany || 'Chưa rõ công ty cũ',
      birthDate,
      joinDate,
      resignationDate,
      resignationDateRaw: hasTentativeQuestion ? rawResigCell : undefined,
      paperworkDeadline,
      paperworkStatus,
      recruitmentCategory,
      supportStaff,
      rcMemo,
      gender,
      residenceCardNumber,
      visaExpiry,
      address,
      handoverNotes,
      newJobNeed,
      phone,
      fbName,
      industry,
      jlpt,
      _rowIndex: r + 1,
      _isValid: Boolean(fullName),
      _warning: warnings.length > 0 ? warnings.join(' / ') : undefined,
    });
  }

  return { rows: parsedRows, sheetName };
}

export function buildResignationReminderMessages(record: ResignationRecord): {
  vi: string;
  jp: string;
} {
  const deadlineTextVi = record.paperworkDeadline || 'sớm nhất có thể';
  const deadlineTextJp = record.paperworkDeadline || 'お早めにご提出';
  const companyTextVi = getResignationCompanyLabel(record.previousCompany, 'vi');
  const companyTextJp = getResignationCompanyLabel(record.previousCompany, 'jp');
  const name = record.fbName || record.fullName;

  return {
    vi: `Chào ${name}! Để hoàn tất thủ tục chuyển việc và hồ sơ xin visa mới sau khi nghỉ tại ${companyTextVi} (ngày nghỉ: ${
      record.resignationDate || 'chưa rõ'
    }), bạn nhớ xin/nộp đầy đủ giấy tờ nghỉ việc (退職証明書, 源泉徴収票, 離職票 nếu có) trước hạn chót **${deadlineTextVi}** nhé!\n${
      record.handoverNotes ? `Lưu ý hiện tại: ${record.handoverNotes}\n` : ''
    }Khi nào nhận được giấy tờ hoặc cần hỗ trợ nhắc công ty cũ, bạn chụp ảnh gửi lại cho mình ngay nha!`,
    jp: `${name}さん、お疲れ様です！${companyTextJp}のご退職（退職日：${
      record.resignationDate || '未定'
    }）に伴う必要書類（退職証明書・源泉徴収票・離職票など）の提出期限は **${deadlineTextJp}** となっております。\n${
      record.handoverNotes ? `メモ：${record.handoverNotes}\n` : ''
    }書類をお受け取りになりましたら、お写真でも構いませんので早めにお送りください！`,
  };
}

export function buildResignationDateConfirmMessages(record: ResignationRecord): {
  vi: string;
  jp: string;
} {
  const companyTextVi = getResignationCompanyLabel(record.previousCompany, 'vi');
  const companyTextJp = getResignationCompanyLabel(record.previousCompany, 'jp');
  const name = record.fbName || record.fullName;

  return {
    vi: `Chào ${name}! Để bên mình chuẩn bị hồ sơ chuyển việc và đặt lịch nhắc xin giấy tờ nghỉ việc (退職証明書・源泉徴収票) tại ${companyTextVi}, bạn xác nhận giúp mình **ngày làm việc cuối cùng / ngày nghỉ việc chính thức (退職日)** dự kiến là ngày nào nhé?\nNếu công ty đã báo lịch trả giấy tờ thì bạn nhắn kèm luôn cho mình nha!`,
    jp: `${name}さん、お疲れ様です！${companyTextJp}からの転職手続きおよび退職書類（退職証明書・源泉徴収票）の準備スケジュールを確認したく、**最終出社日および正式な退職日**をご確認いただけますでしょうか？\n書類の受け取り予定日も分かりましたらあわせてお知らせください。`,
  };
}

export function autoFixResignationsNationalities(records: ResignationRecord[]): {
  updated: ResignationRecord[];
  changedCount: number;
} {
  let changedCount = 0;
  const updated = records.map((rec) => {
    const isManualProtected =
      Boolean(rec.gasProtected) ||
      Boolean(rec.manualProtectedFields?.includes('nationality'));
    if (isManualProtected) return rec;
    const currentNat = normalizeResignationNationality(rec.nationality);
    if (currentNat !== 'ベトナム' && currentNat !== '国籍不明') {
      return rec;
    }
    const inferred = suggestNationalityFromName(rec.fullName);
    if (!inferred || inferred === currentNat) return rec;
    changedCount += 1;
    return {
      ...rec,
      nationality: inferred,
      updatedAt: new Date().toISOString(),
    };
  });
  return { updated, changedCount };
}

export function exportResignationsToExcel(
  records: ResignationRecord[],
  lang: 'vi' | 'jp' = 'vi'
): string {
  const headers =
    lang === 'jp'
      ? [
          '氏名',
          '国籍',
          '前職企業',
          '分野',
          'JLPT',
          '退職日',
          '書類提出期限',
          '状況',
          '引き継ぎメモ',
          '転職希望',
          '電話番号',
        ]
      : [
          'Họ tên',
          'Quốc tịch',
          'Công ty cũ',
          'Ngành',
          'JLPT',
          'Ngày nghỉ việc',
          'Hạn nộp giấy tờ',
          'Trạng thái',
          'Ghi chú bàn giao',
          'Nhu cầu việc mới',
          'SĐT',
        ];

  const rows = records.map((r) => [
    r.fullName || '',
    normalizeResignationNationality(r.nationality),
    getResignationCompanyLabel(r.previousCompany, lang),
    r.industry || '',
    r.jlpt || '',
    r.resignationDate || '',
    r.paperworkDeadline || '',
    getResignationStatusLabel(r.paperworkStatus, lang),
    r.handoverNotes || '',
    r.newJobNeed || '',
    r.phone || '',
  ]);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [
    { wch: 24 },
    { wch: 14 },
    { wch: 26 },
    { wch: 16 },
    { wch: 10 },
    { wch: 13 },
    { wch: 14 },
    { wch: 16 },
    { wch: 36 },
    { wch: 28 },
    { wch: 15 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, lang === 'jp' ? '退職者一覧' : 'NguoiNghiViec');
  const fileName = `Resignations_${getJstTodayYmd()}.xlsx`;
  XLSX.writeFile(wb, fileName);
  return fileName;
}

export const RESIGNATION_TURNOVER_REASONS: Array<{
  key: ResignationTurnoverReasonCategory;
  labelJa: string;
  labelVi: string;
}> = [
  {
    key: 'salary_shift',
    labelJa: '給与・シフト不足（手取り少）',
    labelVi: 'Lương thấp / Ít ca làm',
  },
  {
    key: 'relations_env',
    labelJa: '人間関係・職場環境',
    labelVi: 'Quan hệ đồng nghiệp / Môi trường',
  },
  {
    key: 'heavy_night',
    labelJa: '業務負荷・夜勤・体力面',
    labelVi: 'Việc nặng / Ca đêm / Sức khỏe',
  },
  {
    key: 'dorm_commute',
    labelJa: '寮・住環境・通勤アクセス',
    labelVi: 'Ký túc xá / Đi lại bất tiện',
  },
  {
    key: 'family_return',
    labelJa: '家族事情・帰国・進学等',
    labelVi: 'Việc gia đình / Về nước / Cá nhân',
  },
];

export const RESIGNATION_EXIT_DOC_ITEMS: Array<{
  key: ResignationExitDocKey;
  labelJa: string;
  labelVi: string;
}> = [
  {
    key: 'gensen',
    labelJa: '源泉徴収票',
    labelVi: 'Phiếu khấu trừ thuế (源泉徴収票)',
  },
  {
    key: 'rishokuhyo',
    labelJa: '離職票',
    labelVi: 'Giấy xác nhận nghỉ việc (離職票)',
  },
  {
    key: 'shakaihoken_loss',
    labelJa: '健康保険・厚生年金 資格喪失証明書',
    labelVi: 'Giấy mất tư cách BH & Nenkin (資格喪失証明書)',
  },
  {
    key: 'final_payslip',
    labelJa: '最終給与明細',
    labelVi: 'Bảng lương cuối cùng (最終給与明細)',
  },
];

export function inferTurnoverReasonCategory(
  record: Pick<ResignationRecord, 'turnoverReasonCategory' | 'handoverNotes' | 'rcMemo' | 'newJobNeed' | 'resignationReasonCode'>
): ResignationTurnoverReasonCategory {
  if (record.turnoverReasonCategory) return record.turnoverReasonCategory;
  const text = `${record.handoverNotes || ''} ${record.rcMemo || ''} ${record.newJobNeed || ''} ${record.resignationReasonCode || ''}`.toLowerCase();
  if (/給与|手取り|給料|安い|少ない|シフト|残業少|lương|ít ca|thấp|tăng ca/.test(text)) {
    return 'salary_shift';
  }
  if (/人間関係|店長|上司|いじめ|パワハラ|環境|雰囲気|quan hệ|môi trường|căng thẳng|quản lý/.test(text)) {
    return 'relations_env';
  }
  if (/夜勤|体力|きつい|重い|腰痛|病気|怪我|nặng|ca đêm|mệt|sức khỏe/.test(text)) {
    return 'heavy_night';
  }
  if (/寮|通勤|駅|遠い|家賃|引っ越し|ktx|ký túc|đi lại|nhà ở/.test(text)) {
    return 'dorm_commute';
  }
  if (/帰国|家族|結婚|出産|進学|gia đình|về nước/.test(text)) {
    return 'family_return';
  }
  return 'relations_env';
}

export function getTurnoverReasonLabel(
  category: ResignationTurnoverReasonCategory,
  lang: 'vi' | 'jp' = 'vi'
): string {
  const hit = RESIGNATION_TURNOVER_REASONS.find((item) => item.key === category);
  if (!hit) return lang === 'jp' ? 'その他' : 'Khác';
  return lang === 'jp' ? hit.labelJa : hit.labelVi;
}

export function assessPostResignationExitDocs(
  record: ResignationRecord,
  todayYmd = getJstTodayYmd()
): {
  daysSinceResig: number | null;
  isReminderWindow: boolean;
  isOverdue: boolean;
  completedCount: number;
  totalCount: number;
  missingDocs: typeof RESIGNATION_EXIT_DOC_ITEMS;
  workerGuidanceMsg: string;
} {
  const checklist = record.exitDocsChecklist || {};
  const missingDocs = RESIGNATION_EXIT_DOC_ITEMS.filter((item) => !checklist[item.key]);
  const completedCount = RESIGNATION_EXIT_DOC_ITEMS.length - missingDocs.length;

  const resigYmd = normalizeFlexibleDateToYmd(record.resignationDate);
  let daysSinceResig: number | null = null;
  if (resigYmd && /^\d{4}-\d{2}-\d{2}$/.test(todayYmd)) {
    const [ry, rm, rd] = resigYmd.split('-').map(Number);
    const [ty, tm, td] = todayYmd.split('-').map(Number);
    daysSinceResig = Math.round(
      (Date.UTC(ty, tm - 1, td) - Date.UTC(ry, rm - 1, rd)) / 86400000
    );
  }

  const isReminderWindow =
    daysSinceResig !== null && daysSinceResig >= 14 && missingDocs.length > 0;
  const isOverdue =
    daysSinceResig !== null && daysSinceResig >= 30 && missingDocs.length > 0;

  const missingLines = (missingDocs.length > 0 ? missingDocs : RESIGNATION_EXIT_DOC_ITEMS)
    .map((d, idx) => `${idx + 1}. ${d.labelJa}（${d.labelVi}）`)
    .join('\n');

  const workerGuidanceMsg = [
    `Sau khi nghỉ việc chính thức (${resigYmd || '...'}), trong khoảng 2 tuần ~ 1 tháng công ty cũ sẽ gửi các giấy tờ sau về nhà hoặc qua bưu điện. Khi nhận được bạn nhớ chụp ảnh giữ lại cẩn thận và báo bên mình nhé:`,
    missingLines,
    ``,
    `※ Nếu sau 1 tháng chưa nhận được 離職票 / 資格喪失証明書 / 源泉徴収票 thì nhắn bên mình hỗ trợ liên hệ công ty cũ xin cấp lại ạ.`,
  ].join('\n');

  return {
    daysSinceResig,
    isReminderWindow,
    isOverdue,
    completedCount,
    totalCount: RESIGNATION_EXIT_DOC_ITEMS.length,
    missingDocs,
    workerGuidanceMsg,
  };
}

export function convertResignationToCandidate(record: ResignationRecord): Candidate {
  const todayYmd = getJstTodayYmd();
  const normalizedNationality = normalizeResignationNationality(record.nationality);
  const fullNotes = [
    `[Chuyển từ Quản lý nghỉ việc ${todayYmd}]`,
    `Công ty cũ (前職企業名): ${record.previousCompany}`,
    record.residenceCardNumber ? `在留カード番号: ${record.residenceCardNumber}` : '',
    record.visaExpiry ? `在留期限: ${record.visaExpiry}` : '',
    record.address ? `住居地: ${record.address}` : '',
    record.birthDate ? `生年月日: ${record.birthDate}` : '',
    record.gender ? `性別: ${record.gender}` : '',
    record.resignationDate ? `Ngày nghỉ việc (退職日): ${record.resignationDate}` : '',
    record.paperworkDeadline
      ? `Hạn nộp giấy tờ: ${record.paperworkDeadline} (${record.paperworkStatus})`
      : '',
    record.handoverNotes ? `Ghi chú bàn giao: ${record.handoverNotes}` : '',
    record.newJobNeed ? `Nhu cầu chuyển việc mới: ${record.newJobNeed}` : '',
  ]
    .filter(Boolean)
    .join('\n');

  const reemploymentEvent: LifecycleTimelineEvent = {
    id: `tl_reemp_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    date: todayYmd,
    stage: 'reemployment',
    titleJa: '再就職希望（退職者管理から求職者一覧へ複製）',
    titleVi: 'Muốn tìm việc mới (Sao chép từ Quản lý nghỉ việc)',
    detail: record.previousCompany ? `前職: ${record.previousCompany}` : undefined,
  };
  const mergedTimeline = [...(record.lifecycleTimeline || []), reemploymentEvent].slice(-20);

  return {
    id: `cand_resig_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    name: record.fullName,
    fbName: record.fbName || record.fullName,
    fbProfileUrl: record.fbProfileUrl,
    channel: 'other',
    nationality: normalizedNationality,
    gender: record.gender || '',
    birthDate: record.birthDate || '',
    residenceCardNumber: record.residenceCardNumber || '',
    visaExpiry: record.visaExpiry || '',
    address: record.address || '',
    previousCompany: record.previousCompany || '',
    jlpt: record.jlpt || '要確認',
    desiredIndustry: record.industry || '',
    conversionGoal:
      record.newJobNeed ||
      `Chuyển đổi việc mới sau khi nghỉ tại ${record.previousCompany}`,
    visaStatus: '特定技能1号 / Đang chuyển việc (退職手続き中)',
    phone: record.phone || '',
    progressStatus: '新規相談',
    lastContactDate: todayYmd,
    negotiationLog: fullNotes,
    memo: fullNotes,
    lifecycleTimeline: mergedTimeline,
  };
}

export function mergeResignationIntoExistingCandidate(
  existing: Candidate,
  record: ResignationRecord
): Candidate {
  const todayYmd = getJstTodayYmd();
  const normalizedNationality = normalizeResignationNationality(record.nationality);
  const existingNat = String(existing.nationality || '').trim();
  const shouldUpdateNat =
    (!existingNat || existingNat === '国籍不明' || existingNat === 'Chưa rõ') &&
    normalizedNationality !== '国籍不明';

  const appendLines = [
    record.previousCompany && !String(existing.memo || '').includes(record.previousCompany)
      ? `前職企業名: ${record.previousCompany}`
      : '',
    record.residenceCardNumber &&
    !String(existing.memo || '').includes(record.residenceCardNumber)
      ? `在留カード番号: ${record.residenceCardNumber}`
      : '',
    record.resignationDate && !String(existing.memo || '').includes(record.resignationDate)
      ? `退職日: ${record.resignationDate}`
      : '',
    record.newJobNeed && !String(existing.memo || '').includes(record.newJobNeed)
      ? `転職希望: ${record.newJobNeed}`
      : '',
  ].filter(Boolean);

  const nextMemo =
    appendLines.length > 0
      ? [existing.memo || '', `[Bổ sung từ Quản lý nghỉ việc]\n${appendLines.join('\n')}`]
          .filter(Boolean)
          .join('\n\n')
      : existing.memo;

  const reemploymentEvent: LifecycleTimelineEvent = {
    id: `tl_reemp_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    date: todayYmd,
    stage: 'reemployment',
    titleJa: '再就職希望（退職者管理と連携同期）',
    titleVi: 'Đồng bộ tìm việc mới từ Quản lý nghỉ việc',
    detail: record.previousCompany ? `前職: ${record.previousCompany}` : undefined,
  };
  const baseTimeline = existing.lifecycleTimeline || record.lifecycleTimeline || [];

  return {
    ...existing,
    nationality: shouldUpdateNat ? normalizedNationality : existing.nationality,
    gender: existing.gender || record.gender || undefined,
    birthDate: existing.birthDate || record.birthDate || undefined,
    residenceCardNumber: existing.residenceCardNumber || record.residenceCardNumber || undefined,
    visaExpiry: existing.visaExpiry || record.visaExpiry || undefined,
    address: existing.address || record.address || undefined,
    previousCompany: existing.previousCompany || record.previousCompany || undefined,
    desiredIndustry: existing.desiredIndustry || record.industry || undefined,
    jlpt:
      (!existing.jlpt || existing.jlpt === '要確認') && record.jlpt
        ? record.jlpt
        : existing.jlpt,
    phone: existing.phone || record.phone || undefined,
    fbName: existing.fbName || record.fbName || undefined,
    conversionGoal:
      existing.conversionGoal ||
      record.newJobNeed ||
      `Chuyển đổi việc mới sau khi nghỉ tại ${record.previousCompany}`,
    memo: nextMemo,
    lifecycleTimeline: [...baseTimeline, reemploymentEvent].slice(-20),
  };
}

/**
 * Safely updates existing date mentions for 最終出社日 / 寮退去日 / 退職日 inside
 * 引継ぎ・書類メモ (handoverNotes) to match the record's latest YYYY-MM-DD values.
 * Never deletes unrelated text, never wipes a memo date when the target field is empty,
 * and skips historical prefixes like 予定退職日 / 旧退職日 / 元退職日.
 */
export function syncResignationDatesInMemo(
  memo: string | undefined,
  dates: {
    lastWorkDate?: string;
    dormitoryMoveOutDate?: string;
    resignationDate?: string;
  }
): { text: string; updatedLabels: string[] } {
  const original = String(memo ?? '');
  if (!original.trim()) return { text: original, updatedLabels: [] };

  const DATE_TOKEN_PATTERN =
    '(\\d{4}\\s*[年\\/.\\-]\\s*\\d{1,2}\\s*[月\\/.\\-]\\s*\\d{1,2}(?:\\s*日)?|\\d{1,2}\\s*月\\s*\\d{1,2}\\s*日)';

  const rules: Array<{ label: string; value: string; pattern: RegExp }> = [
    {
      label: '最終出社日',
      value: normalizeFlexibleDateToYmd(dates.lastWorkDate),
      pattern: new RegExp(`(最終出社日\\s*[:：]?\\s*)${DATE_TOKEN_PATTERN}`, 'g'),
    },
    {
      label: '寮退去日',
      value: normalizeFlexibleDateToYmd(dates.dormitoryMoveOutDate),
      pattern: new RegExp(`(寮退去日\\s*[:：]?\\s*)${DATE_TOKEN_PATTERN}`, 'g'),
    },
    {
      label: '退職日',
      value: normalizeFlexibleDateToYmd(dates.resignationDate),
      pattern: new RegExp(`(予定|旧|元)?(正式な)?(退職日\\s*[:：]?\\s*)${DATE_TOKEN_PATTERN}`, 'g'),
    },
  ];

  let nextText = original;
  const updatedLabels: string[] = [];

  for (const rule of rules) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(rule.value)) continue;
    let changedThisLabel = false;

    if (rule.label === '退職日') {
      nextText = nextText.replace(
        rule.pattern,
        (fullMatch, skipPrefix: string | undefined, formalPrefix: string | undefined, labelSep: string, oldDateRaw: string) => {
          if (skipPrefix) return fullMatch;
          const oldNorm =
            normalizeFlexibleDateToYmd(oldDateRaw) ||
            extractResignationDateFromText(oldDateRaw);
          if (oldNorm === rule.value) return fullMatch;
          changedThisLabel = true;
          return `${formalPrefix || ''}${labelSep}${rule.value}`;
        }
      );
    } else {
      nextText = nextText.replace(
        rule.pattern,
        (fullMatch, labelSep: string, oldDateRaw: string) => {
          const oldNorm =
            normalizeFlexibleDateToYmd(oldDateRaw) ||
            extractResignationDateFromText(oldDateRaw);
          if (oldNorm === rule.value) return fullMatch;
          changedThisLabel = true;
          return `${labelSep}${rule.value}`;
        }
      );
    }

    if (changedThisLabel && !updatedLabels.includes(rule.label)) {
      updatedLabels.push(rule.label);
    }
  }

  return { text: nextText, updatedLabels };
}

