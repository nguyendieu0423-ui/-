import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import type {
  Candidate,
  ChannelType,
  ContactChannelType,
  ContractChangeRecord,
  CustomDropdownCategory,
  CustomDropdownOptionsMap,
  ExcelAnchor,
  KyujinCompany,
  KyujinMatchEvaluation,
  KyujinMatchResult,
  KyujinSlot,
  MissingInfoItem,
  PostNaiteiStage,
  PtPartner,
  ReplyQueueStatus,
  ReplyScenario,
  ResignationRecord,
  RirekishoDraft,
  RirekishoRow,
  SavedRirekishoRecord,
} from '../types/crm';
import { compressImageFileToBase64, fileToBase64Raw } from './imageCompression';
import {
  extractAnnualSalaryText,
  extractEstimatedNetSalaryText,
  extractKyujinSalaryFromRows,
  extractKyujinSalaryInfo,
  getKyujinSlotSalaryDisplayMeta,
  isDurationOnlyNotClockShift,
  sanitizeExcelFloatText,
  stripKyujinFormBoilerplate,
} from './salaryParser';
import {
  normalizeResignationNationality,
  suggestNationalityFromName,
} from './resignationHelpers';
import { isInvalidDisplayName } from '../i18n/crmTranslations';
import {
  extractGraduationDateFromText,
  extractSchoolNameFromText,
  normalizeGraduationDateValue,
  normalizeSchoolNameClean,
} from './schoolInfoHelpers';
import { extractPdfWithOcrFallback } from './pdfExtractor';
import {
  DEFAULT_EXPERIENCE_LEVELS,
  DEFAULT_SHIFT_TYPES,
  EMPLOYMENT_TYPES,
  INDUSTRIES,
  JLPT_LEVELS,
  KAIGO_FACILITY_TYPES,
  KYUJIN_TARGET_VISA_OPTIONS,
  PROPOSED_JOINED_HANDOVER_STATUSES,
  PROPOSED_NAITEI_STATUSES,
  SECTORS,
} from '../data/seedData';
import { normalizePersonNameKey } from './nyukanHelpers';

export const DEFAULT_CUSTOM_DROPDOWN_OPTIONS: CustomDropdownOptionsMap = {
  targetVisas: [],
  sectors: [],
  industries: [],
  employmentTypes: [],
  kaigoFacilityTypes: [],
  shiftTypes: [],
  jlptLevels: [],
  experienceLevels: [],
};

export const CUSTOM_DROPDOWN_CATEGORIES: readonly CustomDropdownCategory[] = [
  'targetVisas',
  'sectors',
  'industries',
  'employmentTypes',
  'kaigoFacilityTypes',
  'shiftTypes',
  'jlptLevels',
  'experienceLevels',
] as const;

export function getBuiltinOptionsForCategory(category: CustomDropdownCategory): readonly string[] {
  switch (category) {
    case 'targetVisas':
      return KYUJIN_TARGET_VISA_OPTIONS;
    case 'sectors':
      return SECTORS;
    case 'industries':
      return INDUSTRIES;
    case 'employmentTypes':
      return EMPLOYMENT_TYPES;
    case 'kaigoFacilityTypes':
      return KAIGO_FACILITY_TYPES;
    case 'shiftTypes':
      return DEFAULT_SHIFT_TYPES;
    case 'jlptLevels':
      return JLPT_LEVELS;
    case 'experienceLevels':
      return DEFAULT_EXPERIENCE_LEVELS;
    default:
      return [];
  }
}

export function normalizeCustomDropdownLabel(
  category: CustomDropdownCategory,
  raw: string
): string {
  const trimmed = String(raw || '').replace(/\s+/g, ' ').trim();
  if (!trimmed) return '';
  if (category === 'targetVisas') {
    return normalizeKyujinTargetVisaOption(trimmed);
  }
  return trimmed;
}

export function sanitizeCustomDropdownOptions(raw: unknown): CustomDropdownOptionsMap {
  const src =
    raw && typeof raw === 'object' && !Array.isArray(raw)
      ? (raw as Record<string, unknown>)
      : {};
  const result: CustomDropdownOptionsMap = {
    targetVisas: [],
    sectors: [],
    industries: [],
    employmentTypes: [],
    kaigoFacilityTypes: [],
    shiftTypes: [],
    jlptLevels: [],
    experienceLevels: [],
  };
  for (const cat of CUSTOM_DROPDOWN_CATEGORIES) {
    const arr = Array.isArray(src[cat]) ? (src[cat] as unknown[]) : [];
    const builtins = new Set(
      getBuiltinOptionsForCategory(cat).map((x) => x.trim().toLowerCase())
    );
    const seen = new Set<string>();
    const cleaned: string[] = [];
    for (const item of arr) {
      if (typeof item !== 'string') continue;
      const val = normalizeCustomDropdownLabel(cat, item);
      if (!val) continue;
      const key = val.toLowerCase();
      if (builtins.has(key) || seen.has(key)) continue;
      seen.add(key);
      cleaned.push(val);
    }
    result[cat] = cleaned;
  }
  return result;
}

export function mergeCustomDropdownOptions(
  baseRaw: unknown,
  incomingRaw: unknown
): CustomDropdownOptionsMap {
  const base = sanitizeCustomDropdownOptions(baseRaw);
  const incoming = sanitizeCustomDropdownOptions(incomingRaw);
  const merged: CustomDropdownOptionsMap = {
    targetVisas: [],
    sectors: [],
    industries: [],
    employmentTypes: [],
    kaigoFacilityTypes: [],
    shiftTypes: [],
    jlptLevels: [],
    experienceLevels: [],
  };
  for (const cat of CUSTOM_DROPDOWN_CATEGORIES) {
    merged[cat] = Array.from(new Set([...base[cat], ...incoming[cat]]));
  }
  return sanitizeCustomDropdownOptions(merged);
}

export function mergeDefaultAndCustomOptions(
  defaults: readonly string[],
  customs: readonly string[],
  extras: readonly (string | undefined | null)[] = []
): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  const push = (val?: string | null) => {
    const trimmed = String(val || '').trim();
    if (!trimmed || seen.has(trimmed)) return;
    seen.add(trimmed);
    out.push(trimmed);
  };
  defaults.forEach(push);
  customs.forEach(push);
  extras.forEach(push);
  return out;
}

export const JOB_CHANGE_REASON_OPTIONS = [
  '給与・待遇アップ（収入・生活基盤の安定のため）',
  '契約期間満了（技能実習・前職契約満了のため）',
  '勤務地・エリア変更（転居・通勤環境改善のため）',
  'キャリアアップ・職種変更（取得資格・専門スキル活用のため）',
  '会社都合・事業縮小（前職のシフト減少・事業縮小のため）',
  '人間関係・職場環境の改善（長期就業できる環境希望のため）',
  '在留資格変更・特定技能移行',
  'その他',
] as const;

export const normalizeJobChangeReason = (raw = ''): string => {
  const s = String(raw || '').replace(/\s+/g, ' ').trim();
  if (!s) return '';
  if (/^(?:その他|other|khác)$/i.test(s)) return 'その他';
  // Exact match to canonical list
  const exact = JOB_CHANGE_REASON_OPTIONS.find((opt) => opt === s);
  if (exact) return exact;

  // Map Japanese or Vietnamese hints cleanly to canonical phrasing while preserving custom details if unknown
  if (
    /(?:給与|手取り|収入|給料|賃金|待遇アップ|ボーナス|賞与|lương\s*(?:thấp|ít|không\s*tăng|tăng)|thu\s*nhập|chế\s*độ\s*tốt)/i.test(
      s
    )
  ) {
    return '給与・待遇アップ（収入・生活基盤の安定のため）';
  }
  if (
    /(?:契約期間?満了|実習期間?満了|実習終了|技能実習.{0,8}終了|hết\s*hạn\s*(?:hợp\s*đồng|thực\s*tập|3\s*năm)|kết\s*thúc\s*hợp\s*đồng|mãn\s*hạn)/i.test(
      s
    )
  ) {
    return '契約期間満了（技能実習・前職契約満了のため）';
  }
  if (
    /(?:勤務地|エリア変更|転居|引っ越し|通勤|地方|都会|chuyển\s*(?:vùng|tỉnh|khu\s*vực|chỗ\s*ở|nhà)|gần\s*gia\s*đình|đi\s*lại\s*xa)/i.test(
      s
    )
  ) {
    return '勤務地・エリア変更（転居・通勤環境改善のため）';
  }
  if (
    /(?:キャリアアップ|職種変更|資格活用|スキル|専門|専門性|chuyển\s*ngành|đổi\s*ngành|phát\s*triển|thăng\s*tiến|dùng\s*bằng)/i.test(
      s
    )
  ) {
    return 'キャリアアップ・職種変更（取得資格・専門スキル活用のため）';
  }
  if (
    /(?:会社都合|事業縮小|シフト減|倒産|解雇|休業|業績悪化|công\s*ty\s*(?:giảm\s*giờ|ít\s*việc|phá\s*sản|thu\s*hẹp|cho\s*nghỉ)|ít\s*tăng\s*ca)/i.test(
      s
    )
  ) {
    return '会社都合・事業縮小（前職のシフト減少・事業縮小のため）';
  }
  if (
    /(?:人間関係|職場環境|パワハラ|いじめ|ストレス|長期就業|môi\s*trường\s*làm\s*việc|quan\s*hệ\s*đồng\s*nghiệp|áp\s*lực|không\s*hợp\s*sếp)/i.test(
      s
    )
  ) {
    return '人間関係・職場環境の改善（長期就業できる環境希望のため）';
  }
  if (
    /(?:在留資格変更|特定技能移行|留学から|卒業.*特定技能|ビザ変更|chuyển\s*(?:đổi\s*)?visa|tốt\s*nghiệp.*tokutei|lên\s*tokutei)/i.test(
      s
    )
  ) {
    return '在留資格変更・特定技能移行';
  }
  return s;
};

export const mapJobChangeReasonToShortLabel = (raw = ''): string => {
  const norm = normalizeJobChangeReason(raw);
  if (!norm) return '';
  if (norm.startsWith('給与・待遇アップ')) return '給与・待遇アップ';
  if (norm.startsWith('契約期間満了')) return '契約期間満了';
  if (norm.startsWith('勤務地・エリア変更')) return '勤務地・エリア変更';
  if (norm.startsWith('キャリアアップ・職種変更')) return 'キャリアアップ・職種変更';
  if (norm.startsWith('会社都合・事業縮小')) return '会社都合・事業縮小';
  if (norm.startsWith('人間関係・職場環境の改善')) return '人間関係・職場環境改善';
  if (norm.startsWith('在留資格変更')) return '在留資格変更・特定技能移行';
  return norm.length > 24 ? `${norm.slice(0, 24)}…` : norm;
};

export const copyTextSafely = async (text: string): Promise<boolean> => {
  const str = String(text || '');
  if (!str) return false;
  try {
    if (navigator?.clipboard?.writeText) {
      await navigator.clipboard.writeText(str);
      return true;
    }
  } catch {
    // Fallback for sandboxed iframes where Clipboard API is blocked
  }
  try {
    const textarea = document.createElement('textarea');
    textarea.value = str;
    textarea.setAttribute('readonly', '');
    textarea.style.position = 'fixed';
    textarea.style.top = '-9999px';
    textarea.style.left = '-9999px';
    document.body.appendChild(textarea);
    textarea.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(textarea);
    return ok;
  } catch {
    return false;
  }
};

const PREFECTURE_47_RX_SRC =
  '(?:北海道|青森県|岩手県|宮城県|秋田県|山形県|福島県|茨城県|栃木県|群馬県|埼玉県|千葉県|東京都|神奈川県|新潟県|富山県|石川県|福井県|山梨県|長野県|岐阜県|静岡県|愛知県|三重県|滋賀県|京都府|大阪府|兵庫県|奈良県|和歌山県|鳥取県|島根県|岡山県|広島県|山口県|徳島県|香川県|愛媛県|高知県|福岡県|佐賀県|長崎県|熊本県|大分県|宮崎県|鹿児島県|沖縄県)';

const PREF_TO_ROMAJI_MAP: Record<string, string> = {
  北海道: 'Hokkaido',
  青森県: 'Aomori',
  岩手県: 'Iwate',
  宮城県: 'Miyagi',
  秋田県: 'Akita',
  山形県: 'Yamagata',
  福島県: 'Fukushima',
  茨城県: 'Ibaraki',
  栃木県: 'Tochigi',
  群馬県: 'Gunma',
  埼玉県: 'Saitama',
  千葉県: 'Chiba',
  東京都: 'Tokyo',
  神奈川県: 'Kanagawa',
  新潟県: 'Niigata',
  富山県: 'Toyama',
  石川県: 'Ishikawa',
  福井県: 'Fukui',
  山梨県: 'Yamanashi',
  長野県: 'Nagano',
  岐阜県: 'Gifu',
  静岡県: 'Shizuoka',
  愛知県: 'Aichi',
  三重県: 'Mie',
  滋賀県: 'Shiga',
  京都府: 'Kyoto',
  大阪府: 'Osaka',
  兵庫県: 'Hyogo',
  奈良県: 'Nara',
  和歌山県: 'Wakayama',
  鳥取県: 'Tottori',
  島根県: 'Shimane',
  岡山県: 'Okayama',
  広島県: 'Hiroshima',
  山口県: 'Yamaguchi',
  徳島県: 'Tokushima',
  香川県: 'Kagawa',
  愛媛県: 'Ehime',
  高知県: 'Kochi',
  福岡県: 'Fukuoka',
  佐賀県: 'Saga',
  長崎県: 'Nagasaki',
  熊本県: 'Kumamoto',
  大分県: 'Oita',
  宮崎県: 'Miyazaki',
  鹿児島県: 'Kagoshima',
  沖縄県: 'Okinawa',
};

const MUNICIPALITY_TO_ROMAJI_MAP: Record<string, string> = {
  '23区': '23-ku',
  '２３区': '23-ku',
  千代田区: 'Chiyoda-ku',
  中央区: 'Chuo-ku',
  港区: 'Minato-ku',
  新宿区: 'Shinjuku-ku',
  文京区: 'Bunkyo-ku',
  台東区: 'Taito-ku',
  墨田区: 'Sumida-ku',
  江東区: 'Koto-ku',
  品川区: 'Shinagawa-ku',
  目黒区: 'Meguro-ku',
  大田区: 'Ota-ku',
  世田谷区: 'Setagaya-ku',
  渋谷区: 'Shibuya-ku',
  中野区: 'Nakano-ku',
  杉並区: 'Suginami-ku',
  豊島区: 'Toshima-ku',
  北区: 'Kita-ku',
  荒川区: 'Arakawa-ku',
  板橋区: 'Itabashi-ku',
  練馬区: 'Nerima-ku',
  足立区: 'Adachi-ku',
  葛飾区: 'Katsushika-ku',
  江戸川区: 'Edogawa-ku',
  八王子市: 'Hachioji-shi',
  立川市: 'Tachikawa-shi',
  武蔵野市: 'Musashino-shi',
  三鷹市: 'Mitaka-shi',
  府中市: 'Fuchu-shi',
  調布市: 'Chofu-shi',
  町田市: 'Machida-shi',
  大阪市: 'Osaka-shi',
  堺市: 'Sakai-shi',
  美原区: 'Mihara-ku',
  堺区: 'Sakai-ku',
  中区: 'Naka-ku',
  東区: 'Higashi-ku',
  西区: 'Nishi-ku',
  南区: 'Minami-ku',
  都島区: 'Miyakojima-ku',
  福島区: 'Fukushima-ku',
  此花区: 'Konohana-ku',
  天王寺区: 'Tennoji-ku',
  浪速区: 'Naniwa-ku',
  西淀川区: 'Nishiyodogawa-ku',
  東淀川区: 'Higashiyodogawa-ku',
  東成区: 'Higashinari-ku',
  生野区: 'Ikuno-ku',
  旭区: 'Asahi-ku',
  城東区: 'Joto-ku',
  阿倍野区: 'Abeno-ku',
  住吉区: 'Sumiyoshi-ku',
  東住吉区: 'Higashisumiyoshi-ku',
  西成区: 'Nishinari-ku',
  淀川区: 'Yodogawa-ku',
  鶴見区: 'Tsurumi-ku',
  住之江区: 'Suminoe-ku',
  平野区: 'Hirano-ku',
  吹田市: 'Suita-shi',
  豊中市: 'Toyonaka-shi',
  高槻市: 'Takatsuki-shi',
  枚方市: 'Hirakata-shi',
  茨木市: 'Ibaraki-shi',
  八尾市: 'Yao-shi',
  東大阪市: 'Higashiosaka-shi',
  寝屋川市: 'Neyagawa-shi',
  岸和田市: 'Kishiwada-shi',
  大津市: 'Otsu-shi',
  草津市: 'Kusatsu-shi',
  彦根市: 'Hikone-shi',
  長浜市: 'Nagahama-shi',
  守山市: 'Moriyama-shi',
  京都市: 'Kyoto-shi',
  宇治市: 'Uji-shi',
  神戸市: 'Kobe-shi',
  姫路市: 'Himeji-shi',
  尼崎市: 'Amagasaki-shi',
  西宮市: 'Nishinomiya-shi',
  芦屋市: 'Ashiya-shi',
  伊丹市: 'Itami-shi',
  宝塚市: 'Takarazuka-shi',
  明石市: 'Akashi-shi',
  奈良市: 'Nara-shi',
  和歌山市: 'Wakayama-shi',
  横浜市: 'Yokohama-shi',
  川崎市: 'Kawasaki-shi',
  相模原市: 'Sagamihara-shi',
  横須賀市: 'Yokosuka-shi',
  藤沢市: 'Fujisawa-shi',
  厚木市: 'Atsugi-shi',
  大和市: 'Yamato-shi',
  さいたま市: 'Saitama-shi',
  川口市: 'Kawaguchi-shi',
  川越市: 'Kawagoe-shi',
  所沢市: 'Tokorozawa-shi',
  越谷市: 'Koshigaya-shi',
  草加市: 'Soka-shi',
  春日部市: 'Kasukabe-shi',
  熊谷市: 'Kumagaya-shi',
  大宮区: 'Omiya-ku',
  浦和区: 'Urawa-ku',
  千葉市: 'Chiba-shi',
  船橋市: 'Funabashi-shi',
  松戸市: 'Matsudo-shi',
  市川市: 'Ichikawa-shi',
  柏市: 'Kashiwa-shi',
  成田市: 'Narita-shi',
  名古屋市: 'Nagoya-shi',
  豊田市: 'Toyota-shi',
  岡崎市: 'Okazaki-shi',
  一宮市: 'Ichinomiya-shi',
  豊橋市: 'Toyohashi-shi',
  静岡市: 'Shizuoka-shi',
  浜松市: 'Hamamatsu-shi',
  岐阜市: 'Gifu-shi',
  四日市市: 'Yokkaichi-shi',
  津市: 'Tsu-shi',
  福岡市: 'Fukuoka-shi',
  博多区: 'Hakata-ku',
  北九州市: 'Kitakyushu-shi',
  久留米市: 'Kurume-shi',
  熊本市: 'Kumamoto-shi',
  鹿児島市: 'Kagoshima-shi',
  那覇市: 'Naha-shi',
  中頭郡: 'Nakagami-gun',
  読谷村: 'Yomitan-son',
  北谷町: 'Chatan-cho',
  恩納村: 'Onna-son',
  石垣市: 'Ishigaki-shi',
  宮古島市: 'Miyakojima-shi',
  札幌市: 'Sapporo-shi',
  旭川市: 'Asahikawa-shi',
  函館市: 'Hakodate-shi',
  仙台市: 'Sendai-shi',
  広島市: 'Hiroshima-shi',
  福山市: 'Fukuyama-shi',
  岡山市: 'Okayama-shi',
  倉敷市: 'Kurashiki-shi',
  高松市: 'Takamatsu-shi',
  松山市: 'Matsuyama-shi',
  金沢市: 'Kanazawa-shi',
  新潟市: 'Niigata-shi',
  長野市: 'Nagano-shi',
  松本市: 'Matsumoto-shi',
  宇都宮市: 'Utsunomiya-shi',
  前橋市: 'Maebashi-shi',
  高崎市: 'Takasaki-shi',
  水戸市: 'Mito-shi',
  つくば市: 'Tsukuba-shi',
  上尾市: 'Ageo-shi',
  多摩市: 'Tama-shi',
  小平市: 'Kodaira-shi',
  国分寺市: 'Kokubunji-shi',
  日野市: 'Hino-shi',
  国立市: 'Kunitachi-shi',
  稲城市: 'Inagi-shi',
  狛江市: 'Komae-shi',
  青梅市: 'Ome-shi',
  西東京市: 'Nishitokyo-shi',
};

const PREF_HINT_CITY_MAP: Record<string, Array<[string, string]>> = {
  東京都: [
    ['府中', '府中市'],
    ['調布', '調布市'],
    ['町田', '町田市'],
    ['立川', '立川市'],
    ['八王子', '八王子市'],
    ['多摩', '多摩市'],
    ['三鷹', '三鷹市'],
    ['武蔵野', '武蔵野市'],
    ['小平', '小平市'],
    ['国分寺', '国分寺市'],
    ['日野', '日野市'],
    ['国立', '国立市'],
    ['稲城', '稲城市'],
    ['狛江', '狛江市'],
    ['青梅', '青梅市'],
    ['清瀬', '清瀬市'],
    ['東久留米', '東久留米市'],
    ['西東京', '西東京市'],
    ['新宿', '新宿区'],
    ['渋谷', '渋谷区'],
    ['世田谷', '世田谷区'],
    ['中野', '中野区'],
    ['杉並', '杉並区'],
    ['練馬', '練馬区'],
    ['板橋', '板橋区'],
    ['大田', '大田区'],
    ['品川', '品川区'],
    ['目黒', '目黒区'],
    ['江東', '江東区'],
    ['江戸川', '江戸川区'],
    ['足立', '足立区'],
    ['葛飾', '葛飾区'],
    ['墨田', '墨田区'],
    ['台東', '台東区'],
    ['文京', '文京区'],
    ['豊島', '豊島区'],
    ['荒川', '荒川区'],
  ],
  神奈川県: [
    ['横浜', '横浜市'],
    ['川崎', '川崎市'],
    ['相模原', '相模原市'],
    ['藤沢', '藤沢市'],
    ['横須賀', '横須賀市'],
    ['厚木', '厚木市'],
    ['大和', '大和市'],
    ['平塚', '平塚市'],
    ['茅ヶ崎', '茅ヶ崎市'],
    ['小田原', '小田原市'],
    ['鎌倉', '鎌倉市'],
    ['海老名', '海老名市'],
  ],
  埼玉県: [
    ['さいたま', 'さいたま市'],
    ['川口', '川口市'],
    ['川越', '川越市'],
    ['所沢', '所沢市'],
    ['越谷', '越谷市'],
    ['草加', '草加市'],
    ['春日部', '春日部市'],
    ['熊谷', '熊谷市'],
    ['上尾', '上尾市'],
  ],
  千葉県: [
    ['千葉', '千葉市'],
    ['船橋', '船橋市'],
    ['松戸', '松戸市'],
    ['市川', '市川市'],
    ['柏', '柏市'],
    ['成田', '成田市'],
    ['浦安', '浦安市'],
  ],
  大阪府: [
    ['堺', '堺市'],
    ['吹田', '吹田市'],
    ['豊中', '豊中市'],
    ['高槻', '高槻市'],
    ['枚方', '枚方市'],
    ['茨木', '茨木市'],
    ['八尾', '八尾市'],
    ['東大阪', '東大阪市'],
    ['寝屋川', '寝屋川市'],
    ['岸和田', '岸和田市'],
  ],
  滋賀県: [
    ['大津', '大津市'],
    ['草津', '草津市'],
    ['彦根', '彦根市'],
    ['長浜', '長浜市'],
    ['守山', '守山市'],
  ],
  兵庫県: [
    ['神戸', '神戸市'],
    ['姫路', '姫路市'],
    ['尼崎', '尼崎市'],
    ['西宮', '西宮市'],
    ['明石', '明石市'],
  ],
  愛知県: [
    ['名古屋', '名古屋市'],
    ['豊田', '豊田市'],
    ['岡崎', '岡崎市'],
    ['一宮', '一宮市'],
    ['豊橋', '豊橋市'],
  ],
  福岡県: [
    ['福岡', '福岡市'],
    ['北九州', '北九州市'],
    ['久留米', '久留米市'],
  ],
};

const inferUnambiguousMunicipalityFromHint = (pref: string, rawHint: string): string => {
  const candidates = PREF_HINT_CITY_MAP[pref];
  if (!candidates || !rawHint) return '';
  const strippedHint = rawHint.replace(new RegExp(`[（(]?${pref}[)）]?`, 'g'), '');
  for (const [kw, muni] of candidates) {
    if (strippedHint.includes(kw)) return muni;
  }
  return '';
};

const FACILITY_PREFIX_STRIP_RX =
  /(?:[ァ-ヶー]{2,}(?:コート|ホーム|スタイル|リゾート|ホテル|ケア|パーク|ライフ|プラザ|ステージ|ハウス|タワー|スクエア|レジデンス|ガーデン|ヴィラ|テラス|ヒルズ|パレス|メゾン|ハイツ|ヴィレッジ|メイト|サポート|センター|キッチン)(?:[\s・\-]*(?!(?:東京|大阪|京都|北海|神奈|和歌|鹿児|[^\s]{1,3}[都道府県]))[一-龠ァ-ヶーA-Za-z0-9・ー\-]{1,12})?|(?:特別養護老人ホーム|有料老人ホーム|介護老人保健施設|老人福祉施設|福祉施設|グループホーム|デイサービス|認定こども園|こども園|保育園|保育所|幼稚園)\s*[一-龠ァ-ヶーA-Za-z0-9・ー\-]{1,16}|[一-龠ァ-ヶーA-Za-z0-9・ー\-]{1,18}(?:老人福祉施設|福祉施設|特別養護老人ホーム|有料老人ホーム|介護老人保健施設|デイサービス|グループホーム|小規模多機能|認定こども園|こども園|保育園|保育所|幼稚園|学童クラブ))/g;

const MUNICIPALITY_BODY_RX_SRC =
  '(?:23区|２３区|[^0-9０-９\\s()（）\\[\\]【】「」:：/・、,，]{1,8}?郡\\s*[^0-9０-９\\s()（）\\[\\]【】「」:：/・、,，]{1,10}?(?:町|村)|[^0-9０-９\\s()（）\\[\\]【】「」:：/・、,，]{1,10}?市\\s*[^0-9０-９\\s()（）\\[\\]【】「」:：/・、,，]{1,10}?区|[^0-9０-９\\s()（）\\[\\]【】「」:：/・、,，]{1,10}?(?:市|区)|[^0-9０-９\\s()（）\\[\\]【】「」:：/・、,，]{1,10}?(?:町|村))';

const CORPORATE_LOCATION_BOILERPLATE_RX =
  /(?:会社の指示する(?:日本国内)?(?:地域)?(?:支社|支店|ホテル|本社|各拠点|事業所|店舗|施設|勤務地|場所)(?:および|及び|または|・|\/)*(?:ホテル|本社|支社|支店|各拠点|事業所|店舗|施設)?[^\n、。()（）]{0,40}|当社が指定する(?:日本国内|全国)?(?:の)?(?:各)?(?:拠点|支店|支社|事業所|店舗|施設|場所)[^\n、。()（）]{0,30}|日本国内(?:の)?地域支社(?:および|及び|または)?(?:ホテル|本社|支社)*|(?:就業場所|勤務地)の変更の範囲[：:\s]*[^\n]{0,60}|変更の範囲[：:\s]*[^\n]{0,60}|転勤の可能性(?:あり|有り)?|配属先による|会社の定める場所)/g;

export const stripCorporateLocationBoilerplate = (raw = ''): string => {
  return String(raw || '')
    .replace(CORPORATE_LOCATION_BOILERPLATE_RX, ' ')
    .replace(/^[\s・/／、,，:：|｜()（）]+|[\s・/／、,，:：|｜]+$/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();
};

export const formatPublicArea = (rawArea = ''): string => {
  const originalRaw = stripCorporateLocationBoilerplate(String(rawArea || '').trim());
  let s = originalRaw
    .replace(/〒\s*\d{3}-?\d{4}/g, ' ')
    .replace(/(?:所在地|勤務先|勤務地|就業場所|施設名|事業所名|店舗名)\s*[：:|｜]\s*/g, ' ')
    .replace(FACILITY_PREFIX_STRIP_RX, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s) return '';

  // 1) Globally extract every Prefecture (+ optional Gun/City/Ward/Town/Village) up to district level
  const prefCityRx = new RegExp(
    `(${PREFECTURE_47_RX_SRC})\\s*(${MUNICIPALITY_BODY_RX_SRC})?`,
    'g'
  );
  const extracted: string[] = [];
  let pm: RegExpExecArray | null;
  while ((pm = prefCityRx.exec(s)) !== null) {
    const pref = (pm[1] || '').trim();
    let muni = (pm[2] || '').replace(/\s+/g, '').trim();
    if (!muni) {
      muni = inferUnambiguousMunicipalityFromHint(pref, originalRaw);
    }
    const combined = `${pref}${muni}`;
    if (combined && !extracted.includes(combined)) {
      extracted.push(combined);
    }
  }
  if (extracted.length > 0) {
    return extracted.join('・');
  }

  // 2) Fallback when no Prefecture token is present (e.g. "堺市美原区小平尾267-1 / 大津市堅田")
  const segments = s
    .split(/[/・、,，\n]+/)
    .map((seg) =>
      seg
        .replace(/^[（(\s:：]+|[）)\s:：]+$/g, '')
        .replace(/[0-9０-９]+(?:丁目|番地|番|号|-|−).*$/, '')
        .trim()
    )
    .filter(Boolean);

  const muniOnlyRx = new RegExp(MUNICIPALITY_BODY_RX_SRC);
  const fallbackParts: string[] = [];
  for (const seg of segments) {
    const m = seg.match(muniOnlyRx);
    if (m && m[0]) {
      const clean = m[0].replace(/\s+/g, '').trim();
      if (clean && !fallbackParts.includes(clean)) fallbackParts.push(clean);
    }
  }
  if (fallbackParts.length > 0) {
    return fallbackParts.join('・');
  }

  // Preserve clean broad Japanese region names only
  const regionTokens = s.match(/(?:北海道|東北|関東|首都圏|甲信越|北陸|東海|中部|関西|近畿|中国地方|四国|九州|沖縄)/g);
  if (regionTokens && regionTokens.length > 0) {
    return Array.from(new Set(regionTokens)).join('・');
  }

  // Reject pure facility names or corporate transfer remnants lacking any prefecture/municipality
  if (
    /(?:施設|ホーム|園|館|院|ガーデン|コート|ヴィラ|プラザ|パーク|ハウス|スクエア|ケア|センター|キッチン|サポート|支社|支店|本社|日本国内|各拠点|各店舗)$/.test(
      originalRaw.replace(/[（(][^()（）]*[)）]/g, '').trim()
    )
  ) {
    return '';
  }

  const finalClean = s
    .replace(/[（(][^()（）]*[)）]/g, ' ')
    .replace(/[0-9０-９]+(?:丁目|番地|番|号|-|−).*$/, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (/^(?:日本国内|国内|各地|各所|指定場所|ホテルまたは本社)$/.test(finalClean)) {
    return '';
  }
  return finalClean;
};

const formatPublicAreaForVi = (publicJpArea = ''): string => {
  const cleanJp = formatPublicArea(publicJpArea) || String(publicJpArea || '').trim();
  if (!cleanJp) return 'Nhật Bản';
  if (!/[\u3040-\u30ff\u4e00-\u9faf]/.test(cleanJp)) return cleanJp;

  const segments = cleanJp
    .split(/[・/／、,，]+/)
    .map((x) => x.trim())
    .filter(Boolean);

  const formattedSegments = segments.map((seg) => {
    const prefRx = new RegExp(`^(${PREFECTURE_47_RX_SRC})(.*)$`);
    const pm = seg.match(prefRx);
    if (!pm) {
      return MUNICIPALITY_TO_ROMAJI_MAP[seg] || seg;
    }
    const prefJp = pm[1];
    const restJp = (pm[2] || '').trim();
    const prefRomaji = PREF_TO_ROMAJI_MAP[prefJp] || prefJp.replace(/[都府県]$/, '');
    if (!restJp) return prefRomaji;

    // Split municipal part into Gun / Shi / Ku / Cho / Son tokens
    const parts = restJp.match(/[^郡市区町村]+(?:郡|市|区|町|村)/g) || [restJp];
    const mappedParts = parts.map((p) => MUNICIPALITY_TO_ROMAJI_MAP[p] || '');
    if (mappedParts.every(Boolean)) {
      return `${prefRomaji} (${mappedParts.join(' ')})`;
    }
    // Partial or unmapped municipality: show prefecture in Romaji + clean municipality label
    const partial = parts
      .map((p, idx) => mappedParts[idx] || p)
      .join(' ');
    return `${prefRomaji} (${partial})`;
  });

  return formattedSegments.join(' / ');
};

export const parseFlexibleDateToTimestamp = (raw = '', defaultYear = 2026): number => {
  const s = String(raw || '').trim();
  if (!s) return 0;

  const fullMatch = s.match(/(\d{4})\s*[年\/\-]\s*(\d{1,2})\s*[月\/\-]\s*(\d{1,2})/);
  if (fullMatch) {
    const y = parseInt(fullMatch[1], 10);
    const m = parseInt(fullMatch[2], 10) - 1;
    const d = parseInt(fullMatch[3], 10);
    const dt = new Date(y, m, d);
    return Number.isNaN(dt.getTime()) ? 0 : dt.getTime();
  }

  const shortMatch = s.match(/(?:^|[^\d])(\d{1,2})\s*[月\/]\s*(\d{1,2})(?:日|[^\d]|$)/);
  if (shortMatch) {
    const m = parseInt(shortMatch[1], 10) - 1;
    const d = parseInt(shortMatch[2], 10);
    if (m >= 0 && m <= 11 && d >= 1 && d <= 31) {
      const dt = new Date(defaultYear, m, d);
      return Number.isNaN(dt.getTime()) ? 0 : dt.getTime();
    }
  }

  return 0;
};

export const formatTimestampToIso = (ts: number): string => {
  if (!ts || ts <= 0) return '';
  const dt = new Date(ts);
  if (Number.isNaN(dt.getTime())) return '';
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, '0');
  const d = String(dt.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
};

export const extractNormalizedMendanInfo = (
  person: Partial<Candidate> = {}
): { hasMendan: boolean; timestamp: number; dateLabel: string } => {
  const candidatesList: Array<{ ts: number; raw: string }> = [];

  if (person.mendanDate) {
    const ts = parseFlexibleDateToTimestamp(person.mendanDate, 2026);
    if (ts > 0) candidatesList.push({ ts, raw: person.mendanDate });
  }
  if (person.interviewDate) {
    const ts = parseFlexibleDateToTimestamp(person.interviewDate, 2026);
    if (ts > 0) candidatesList.push({ ts, raw: person.interviewDate });
  }

  const memo = String(person.memo || '');
  if (memo) {
    const patterns = [
      /(\d{4}\s*[年\/\-]\s*\d{1,2}\s*[月\/\-]\s*\d{1,2}\s*日?)\s*(?:に|の)?\s*(?:面談|面接)/g,
      /(\d{1,2}\s*[月\/]\s*\d{1,2}\s*日?)\s*(?:に|の)?\s*(?:面談|面接)/g,
      /(?:面談|面接)(?:日|予定)?[：:\s]*(\d{4}\s*[年\/\-]\s*\d{1,2}\s*[月\/\-]\s*\d{1,2}\s*日?|\d{1,2}\s*[月\/]\s*\d{1,2}\s*日?)/g,
    ];
    patterns.forEach((rx) => {
      let m: RegExpExecArray | null;
      while ((m = rx.exec(memo)) !== null) {
        const ts = parseFlexibleDateToTimestamp(m[1], 2026);
        if (ts > 0) candidatesList.push({ ts, raw: m[1] });
      }
    });
  }

  candidatesList.sort((a, b) => b.ts - a.ts);
  const latest = candidatesList[0] || null;
  const mendanStatuses = [
    '面談済み',
    '面談調整中',
    '1次面接予定',
    '2次面接予定',
    '面接調整中',
  ];
  const hasMendan =
    Boolean(latest) ||
    mendanStatuses.includes(String(person.progressStatus || '').trim()) ||
    /面談した|面談済|面接予定/.test(memo);

  return {
    hasMendan,
    timestamp: latest ? latest.ts : 0,
    dateLabel: latest ? formatTimestampToIso(latest.ts) : '',
  };
};

export const calcJapaneseAgeFromBirthDate = (birthDate = ''): string => {
  const s = String(birthDate || '').trim();
  const m = s.match(/(\d{4})\s*[年\/\-]\s*(\d{1,2})\s*[月\/\-]\s*(\d{1,2})/);
  if (!m) return '';
  const by = parseInt(m[1], 10);
  const bm = parseInt(m[2], 10);
  const bd = parseInt(m[3], 10);
  const now = new Date();
  let age = now.getFullYear() - by;
  const mDiff = now.getMonth() + 1 - bm;
  if (mDiff < 0 || (mDiff === 0 && now.getDate() < bd)) {
    age -= 1;
  }
  return age >= 15 && age <= 80 ? String(age) : '';
};

export const createInitialRirekishoDraft = (cand: Partial<Candidate> = {}): RirekishoDraft => {
  const now = new Date();
  const todayJp = `${now.getFullYear()}年 ${now.getMonth() + 1}月 ${now.getDate()}日現在`;
  const computedAge = cand.age || calcJapaneseAgeFromBirthDate(cand.birthDate) || '';
  return {
    dateStr: todayJp,
    furigana: cand.furigana || '',
    fullName: cand.name || '',
    birthDate: cand.birthDate || '',
    age: computedAge,
    gender: (() => {
      const g = String(cand.gender || '').trim();
      if (/^(?:女|女性|female|f|nữ|nu)$/i.test(g) || (/女|female|\bnữ\b/i.test(g) && !/男/.test(g))) {
        return '女性';
      }
      if (/^(?:男|男性|male|m|nam)$/i.test(g) || (/男|male/i.test(g) && !/女/.test(g))) {
        return '男性';
      }
      return '';
    })(),
    postalCode: cand.postalCode || '',
    address: cand.address || '',
    phone: cand.phone || '',
    email: cand.email || '',
    nationality:
      cand.nationality && cand.nationality !== '国籍不明' ? cand.nationality : '',
    visaExpiry: cand.visaExpiry || '',
    visaStatus: cand.visaStatus || '特定技能1号',
    educationRows: [
      { year: '', month: '', content: '' },
      { year: '', month: '', content: '' },
    ],
    workRows: cand.japanExperience
      ? [{ year: '', month: '', content: cand.japanExperience }]
      : [
          { year: '', month: '', content: '' },
          { year: '', month: '', content: '' },
        ],
    licenseRows: cand.passedExam
      ? [
          { year: '', month: '', content: cand.passedExam },
          cand.jlpt && cand.jlpt !== '要確認'
            ? { year: '', month: '', content: `日本語能力試験 ${cand.jlpt} 合格` }
            : { year: '', month: '', content: '' },
        ]
      : [
          { year: '', month: '', content: '' },
          { year: '', month: '', content: '' },
        ],
    nativeLanguage:
      cand.nationality === 'ベトナム'
        ? 'ベトナム語'
        : cand.nationality === 'ミャンマー'
        ? 'ミャンマー語'
        : cand.nationality === 'インドネシア'
        ? 'インドネシア語'
        : '母国語',
    availableLanguages: `日本語（${cand.jlpt || '日常会話'}）`,
    caSpeaking:
      cand.jlpt === 'N1' || cand.jlpt === 'N2' ? '日常会話以上（スムーズ）' : '日常会話可能',
    caListening:
      cand.jlpt === 'N1' || cand.jlpt === 'N2' ? '指示理解問題なし' : '基本的な指示理解可能',
    motivation: `${cand.desiredIndustry || '特定技能'}の分野でこれまでの経験と日本語力を活かし、長期的に貴社へ貢献したいと考え志望いたしました。`,
    selfPr: `${cand.japanExperience ? cand.japanExperience + 'の経験があり、' : ''}真面目で責任感が強く、職場のルールを守り周囲と協力して業務に取り組むことができます。`,
    personalRequests: `希望職種：${cand.desiredIndustry || '貴社規定に従います'}\n希望勤務地：${cand.desiredArea || '貴社規定に従います'}\n入社可能時期：${cand.startDate || '相談の上決定'}`,
    allergy: '特になし',
    dependentsCount: '0人',
    spouse: '無',
    spouseSupport: '無',
    photoDataUrl: '',
  };
};

const sanitizeRirekishoRows = (rows: unknown, fallback: RirekishoRow[]): RirekishoRow[] => {
  if (!Array.isArray(rows) || rows.length === 0) return fallback;
  return rows.map((r) => {
    const obj = r && typeof r === 'object' ? (r as Record<string, unknown>) : {};
    return {
      year: cleanLegacyStr(obj.year),
      month: cleanLegacyStr(obj.month),
      content: cleanLegacyStr(obj.content),
    };
  });
};

export const toSafeStringArray = (val: unknown): string[] => {
  if (Array.isArray(val)) {
    return val
      .map((item) => cleanLegacyStr(item))
      .filter(Boolean);
  }
  if (typeof val === 'string') {
    const trimmed = val.trim();
    if (!trimmed) return [];
    if (trimmed.startsWith('[')) {
      try {
        const parsed = JSON.parse(trimmed);
        if (Array.isArray(parsed)) {
          return parsed.map((item) => cleanLegacyStr(item)).filter(Boolean);
        }
      } catch {
        // Fallback to delimiter split
      }
    }
    return trimmed
      .split(/[,、，;\n]+/)
      .map((item) => item.trim())
      .filter(Boolean);
  }
  return [];
};

export const sanitizeSavedRirekishoRecord = (
  rawInput: unknown,
  fallbackCandidate?: Partial<Candidate>
): SavedRirekishoRecord | undefined => {
  if (!rawInput) return undefined;
  let resolvedInput: unknown = rawInput;
  if (typeof resolvedInput === 'string') {
    const trimmed = resolvedInput.trim();
    if (!trimmed) return undefined;
    try {
      resolvedInput = JSON.parse(trimmed);
    } catch {
      return undefined;
    }
  }
  if (!resolvedInput || typeof resolvedInput !== 'object' || Array.isArray(resolvedInput)) {
    return undefined;
  }
  const raw = resolvedInput as Record<string, unknown>;
  const nestedDraft =
    raw.draft && typeof raw.draft === 'object' && !Array.isArray(raw.draft)
      ? (raw.draft as Record<string, unknown>)
      : null;
  // Support legacy saved_cv where draft fields sit directly on the object
  const looksLikeFlatDraft =
    !nestedDraft &&
    (raw.fullName !== undefined ||
      raw.full_name !== undefined ||
      raw.name !== undefined ||
      raw.educationRows !== undefined ||
      raw.workRows !== undefined ||
      raw.motivation !== undefined ||
      raw.selfPr !== undefined ||
      raw.photoDataUrl !== undefined ||
      raw.photo !== undefined);
  const rawDraft = nestedDraft || (looksLikeFlatDraft ? raw : null);
  if (!rawDraft) return undefined;

  const base = createInitialRirekishoDraft(fallbackCandidate || {});
  const rawPhotoCandidate =
    typeof rawDraft.photoDataUrl === 'string'
      ? rawDraft.photoDataUrl.trim()
      : typeof rawDraft.photo === 'string'
      ? rawDraft.photo.trim()
      : '';
  const photoDataUrl = rawPhotoCandidate.startsWith('data:image/') ? rawPhotoCandidate : '';

  const draft: RirekishoDraft = {
    dateStr: cleanLegacyStr(rawDraft.dateStr ?? rawDraft.date_str) || base.dateStr,
    furigana: cleanLegacyStr(rawDraft.furigana),
    fullName: cleanLegacyStr(rawDraft.fullName ?? rawDraft.full_name ?? rawDraft.name) || base.fullName,
    birthDate: cleanLegacyStr(rawDraft.birthDate ?? rawDraft.birth_date),
    age: cleanLegacyStr(rawDraft.age),
    gender: cleanLegacyStr(rawDraft.gender),
    postalCode: cleanLegacyStr(rawDraft.postalCode ?? rawDraft.postal_code),
    address: cleanLegacyStr(rawDraft.address),
    phone: cleanLegacyStr(rawDraft.phone),
    email: cleanLegacyStr(rawDraft.email),
    nationality: cleanLegacyStr(rawDraft.nationality),
    visaExpiry: cleanLegacyStr(rawDraft.visaExpiry ?? rawDraft.visa_expiry),
    visaStatus: cleanLegacyStr(rawDraft.visaStatus ?? rawDraft.visa_status),
    educationRows: sanitizeRirekishoRows(rawDraft.educationRows ?? rawDraft.education_rows, base.educationRows),
    workRows: sanitizeRirekishoRows(rawDraft.workRows ?? rawDraft.work_rows, base.workRows),
    licenseRows: sanitizeRirekishoRows(rawDraft.licenseRows ?? rawDraft.license_rows, base.licenseRows),
    nativeLanguage: cleanLegacyStr(rawDraft.nativeLanguage ?? rawDraft.native_language),
    availableLanguages: cleanLegacyStr(rawDraft.availableLanguages ?? rawDraft.available_languages),
    caSpeaking: cleanLegacyStr(rawDraft.caSpeaking ?? rawDraft.ca_speaking),
    caListening: cleanLegacyStr(rawDraft.caListening ?? rawDraft.ca_listening),
    motivation: cleanLegacyStr(rawDraft.motivation),
    selfPr: cleanLegacyStr(rawDraft.selfPr ?? rawDraft.self_pr),
    personalRequests: cleanLegacyStr(rawDraft.personalRequests ?? rawDraft.personal_requests),
    allergy: cleanLegacyStr(rawDraft.allergy),
    dependentsCount: cleanLegacyStr(rawDraft.dependentsCount ?? rawDraft.dependents_count),
    spouse: cleanLegacyStr(rawDraft.spouse),
    spouseSupport: cleanLegacyStr(rawDraft.spouseSupport ?? rawDraft.spouse_support),
    photoDataUrl,
  };

  return {
    draft,
    sourceFileName: cleanLegacyStr(raw.sourceFileName) || undefined,
    exportedFileName: cleanLegacyStr(raw.exportedFileName) || undefined,
    exportedAt: cleanLegacyStr(raw.exportedAt) || undefined,
    updatedAt: cleanLegacyStr(raw.updatedAt) || new Date().toISOString(),
  };
};

export const getInitialRirekishoDraftForCandidate = (
  cand: Partial<Candidate> = {}
): RirekishoDraft => {
  if (cand.savedRirekisho?.draft) {
    const sanitized = sanitizeSavedRirekishoRecord(cand.savedRirekisho, cand);
    if (sanitized) return sanitized.draft;
  }
  return createInitialRirekishoDraft(cand);
};

export const getMissingInfoForCandidate = (person: Partial<Candidate> = {}): MissingInfoItem[] => {
  const missing: MissingInfoItem[] = [];
  if (!String(person.age || '').trim() && !String(person.birthDate || '').trim()) {
    missing.push({
      key: 'age',
      ja: '年齢・生年月日',
      vi: 'Tuổi / Ngày sinh',
      en: 'Age / Date of birth',
    });
  }
  if (!String(person.visaExpiry || '').trim()) {
    missing.push({
      key: 'visaExpiry',
      ja: '現在の在留期限',
      vi: 'Hạn visa hiện tại',
      en: 'Current visa expiry date',
    });
  }
  if (!String(person.jlpt || '').trim() || person.jlpt === '要確認') {
    missing.push({
      key: 'jlpt',
      ja: '日本語レベル（JLPT/JFT）',
      vi: 'Trình độ tiếng Nhật (JLPT/JFT)',
      en: 'Japanese level (JLPT/JFT)',
    });
  }
  if (!String(person.passedExam || '').trim()) {
    missing.push({
      key: 'passedExam',
      ja: '合格済みの特定技能試験・資格',
      vi: 'Bằng thi tay nghề Tokutei đã đỗ',
      en: 'Passed Tokutei skill exam / certificates',
    });
  }
  if (!String(person.japanExperience || '').trim()) {
    missing.push({
      key: 'japanExperience',
      ja: '日本での職歴・経験',
      vi: 'Kinh nghiệm làm việc tại Nhật',
      en: 'Work experience in Japan',
    });
  }
  if (!String(person.desiredArea || '').trim() || !String(person.startDate || '').trim()) {
    missing.push({
      key: 'areaStart',
      ja: '希望勤務エリア・転職可能時期',
      vi: 'Khu vực & Thời gian có thể đi làm',
      en: 'Preferred area & available start date',
    });
  }
  if (!String(person.phone || '').trim() && !String(person.email || '').trim()) {
    missing.push({
      key: 'contact',
      ja: '電話番号・LINE・メールアドレス',
      vi: 'SĐT / LINE / Email',
      en: 'Phone number / LINE / Email',
    });
  }
  return missing;
};

const EMPTY_PROPOSED_COMPANY_RX = /^(?:-|—|ー|－|なし|無|未設定|未定|不明|n\/a|none|null)$/i;

export const getEffectiveProposedCompany = (person: Partial<Candidate> = {}): string => {
  const direct = String(person.proposedCompany || '').trim();
  if (direct && !EMPTY_PROPOSED_COMPANY_RX.test(direct)) return direct;
  const memo = String(person.memo || '');
  const m = memo.match(
    /([^\s、。,.\n（）()]+(?:株式会社|有限会社|医療法人|社会福祉法人|協同組合|施設|グループ|店)[^\s、。,.\n（）()]*)\s*(?:へ提案|に提案|へ推薦|に推薦|提案中|面接)/
  );
  if (m && m[1] && !EMPTY_PROPOSED_COMPANY_RX.test(m[1].trim())) return m[1].trim();
  return '';
};

export const hasSpecificProposedCompany = (person: Partial<Candidate> = {}): boolean => {
  const direct = String(person.proposedCompany || '').trim();
  if (direct && !EMPTY_PROPOSED_COMPANY_RX.test(direct)) return true;
  const naitei = String(person.naiteiCompany || '').trim();
  if (naitei && !EMPTY_PROPOSED_COMPANY_RX.test(naitei)) return true;
  const eff = getEffectiveProposedCompany(person);
  if (eff && !EMPTY_PROPOSED_COMPANY_RX.test(eff)) return true;
  const histProposed = Array.isArray(person.proposalHistory)
    ? person.proposalHistory.some((h) => {
        const c = String(h?.companyName || '').trim();
        return Boolean(c) && !EMPTY_PROPOSED_COMPANY_RX.test(c) && h?.actionType !== 'sent';
      })
    : false;
  return histProposed;
};

export const cleanLegacyStr = (val: unknown): string => {
  if (val === null || val === undefined) return '';
  const s = String(val).trim();
  if (!s || s.toLowerCase() === 'undefined' || s.toLowerCase() === 'null') return '';
  return s;
};

export const classifyProposedSubTab = (
  person: Partial<Candidate> = {}
): 'in_progress' | 'naitei' | 'joined_handover' | 'failed' | 'jitai' => {
  const st = cleanLegacyStr(person.progressStatus);
  if (
    st === '相談終了・未推薦（相談段階見送り）' ||
    st === '面談済・提案不可（条件不一致・終了）'
  ) {
    return 'in_progress';
  }
  if (
    st === '入社済み（他部署引継ぎ完了）' ||
    person.supportManagementType === 'external_handover'
  ) {
    return 'joined_handover';
  }
  if (['内定', '内定承諾', '入社手続き中', '入社済み'].includes(st)) {
    return 'naitei';
  }
  if (st === '不合格') {
    return 'failed';
  }
  if (st === '辞退（別案件希望・継続）') {
    return 'in_progress';
  }
  if (
    [
      '他社内定・支援終了',
      'アカウント紛失・連絡不可',
      '辞退・終了（連絡不通）',
      '内定辞退',
      '選考中辞退',
      '辞退・終了',
    ].includes(st) ||
    st.includes('辞退') ||
    st.includes('支援終了') ||
    Boolean(extractDeclineReason(person))
  ) {
    return 'jitai';
  }
  return 'in_progress';
};

export const POST_NAITEI_STAGE_OPTIONS: Array<{
  id: PostNaiteiStage;
  labelJa: string;
  labelVi: string;
  shortJa: string;
  shortVi: string;
  icon: string;
  badgeClass: string;
}> = [
  {
    id: 'docs_prep',
    labelJa: '内定・書類準備中（ビザ申請準備中）',
    labelVi: 'Đã đậu Naitei · Đang gom hồ sơ nộp Nyukan',
    shortJa: '📝 書類準備中',
    shortVi: '📝 Chuẩn bị hồ sơ',
    icon: '📝',
    badgeClass: 'border-amber-300 bg-amber-50 text-amber-900',
  },
  {
    id: 'visa_pending',
    labelJa: 'ビザ申請中・結果待ち（入管審査中）',
    labelVi: 'Đã nộp Nyukan · Đang chờ kết quả COE/Visa',
    shortJa: '🏛️ ビザ審査中',
    shortVi: '🏛️ Đang xét Nyukan',
    icon: '🏛️',
    badgeClass: 'border-sky-300 bg-sky-50 text-sky-900',
  },
  {
    id: 'visa_approved',
    labelJa: '結果取得済・入社準備中',
    labelVi: 'Đã có kết quả Visa · Đang chờ ngày vào làm',
    shortJa: '🎫 結果取得済',
    shortVi: '🎫 Đã có KQ Visa',
    icon: '🎫',
    badgeClass: 'border-emerald-300 bg-emerald-50 text-emerald-900',
  },
];

const PRE_JOIN_NAITEI_STATUS_SET = new Set(['内定', '内定承諾', '入社手続き中']);

export const isPreJoinNaiteiCandidate = (person: Partial<Candidate> = {}): boolean => {
  const st = cleanLegacyStr(person.progressStatus);
  if (person.supportManagementType === 'external_handover') return false;
  return PRE_JOIN_NAITEI_STATUS_SET.has(st);
};

export const resolvePostNaiteiStage = (
  person: Partial<Candidate> = {}
): PostNaiteiStage | null => {
  if (!isPreJoinNaiteiCandidate(person)) return null;
  if (
    person.postNaiteiStage === 'docs_prep' ||
    person.postNaiteiStage === 'visa_pending' ||
    person.postNaiteiStage === 'visa_approved'
  ) {
    return person.postNaiteiStage;
  }
  const combined = [
    person.memo,
    person.negotiationLog,
    ...(Array.isArray(person.lifecycleTimeline)
      ? person.lifecycleTimeline.map((e) => `${e.titleJa || ''} ${e.detail || ''}`)
      : []),
  ]
    .filter(Boolean)
    .join('\n');
  if (
    /(?:結果取得済|ビザ許可|ビザ交付|在留カード交付|在留カード受領|COE交付|COE発行|入管許可|結果受領|đã có kết quả|đã có visa|đậu visa|có coe|chờ ngày nhập)/i.test(
      combined
    )
  ) {
    return 'visa_approved';
  }
  if (
    /(?:ビザ申請中|ビザ申請済|入管審査中|入管申請中|入管申請済|入管提出|申請済み|申請完了|在留資格申請中|COE申請中|結果待ち|đã nộp nyukan|đang xét visa|đang chờ kết quả visa|đang chờ coe)/i.test(
      combined
    )
  ) {
    return 'visa_pending';
  }
  return 'docs_prep';
};

export const getPostNaiteiStageMeta = (stage: PostNaiteiStage | null | undefined) =>
  POST_NAITEI_STAGE_OPTIONS.find((opt) => opt.id === stage) || POST_NAITEI_STAGE_OPTIONS[0];

export const normalizeCandidateNationality = (raw: unknown): string => {
  const s = String(raw ?? '')
    .replace(/\s*[\(（][^()（）]*(?:xác\s*nhận|確認|từ\s*hội\s*thoại|ước\s*đoán|suy\s*luận|khai\s*báo)[^()（）]*[\)）]\s*$/i, '')
    .trim();
  if (!s) return '';
  return normalizeResignationNationality(s);
};

export interface CandidateNationalityAuditItem {
  id: string;
  name: string;
  fbName?: string;
  channel: string;
  currentNationality: string;
  suggestedNationality: string;
  reason: string;
}

export const auditCandidatesNationalities = (
  list: Candidate[] = []
): CandidateNationalityAuditItem[] => {
  const diffs: CandidateNationalityAuditItem[] = [];
  list.forEach((cand) => {
    const rawRec = cand as Candidate & {
      gasProtected?: boolean;
      manualProtectedFields?: string[];
    };
    const isProtected =
      Boolean(cand.nationalityManuallyEdited) ||
      Boolean(rawRec.gasProtected) ||
      Boolean(rawRec.manualProtectedFields?.includes('nationality'));
    if (isProtected) return;

    const currentNat = normalizeCandidateNationality(cand.nationality);
    const labelName = String(cand.name || cand.fbName || '').trim();
    const suggested = suggestNationalityFromName(labelName);
    if (!suggested || suggested === currentNat) return;

    const shouldFlag =
      !currentNat ||
      currentNat === '国籍不明' ||
      currentNat === '韓国' ||
      (currentNat === 'ベトナム' && suggested !== 'ベトナム');
    if (shouldFlag) {
      diffs.push({
        id: cand.id,
        name: labelName || 'Chưa rõ tên',
        fbName: cand.fbName,
        channel: String(cand.channel || ''),
        currentNationality: currentNat || '国籍不明',
        suggestedNationality: suggested,
        reason: `氏名「${labelName}」から ${suggested} を推奨`,
      });
    }
  });
  return diffs;
};

export const autoFixCandidatesNationalities = (
  list: Candidate[] = []
): { updated: Candidate[]; changedCount: number } => {
  const diffs = auditCandidatesNationalities(list);
  const diffMap = new Map(diffs.map((d) => [d.id, d.suggestedNationality]));
  let changedCount = 0;
  const updated = list.map((cand) => {
    const nextNat = diffMap.get(cand.id);
    if (!nextNat) return cand;
    changedCount += 1;
    return {
      ...cand,
      nationality: nextNat,
    };
  });
  return { updated, changedCount };
};

export const findDuplicateCandidate = (
  candidatesList: Candidate[] = [],
  draft: {
    id?: string;
    name?: string;
    fbName?: string;
    fbProfileUrl?: string;
    phone?: string;
  } = {}
): Candidate | null => {
  const normText = (v?: string) => String(v || '').trim().toLowerCase();
  const normPhone = (v?: string) => String(v || '').replace(/\D/g, '');
  const normUrl = (v?: string) =>
    String(v || '')
      .trim()
      .toLowerCase()
      .replace(/^https?:\/\/(?:www\.|m\.|mbasic\.)?/, '')
      .replace(/[?#].*$/, '')
      .replace(/\/+$/, '');

  const dName = normText(draft.name);
  const dFbName = normText(draft.fbName);
  const dUrl = normUrl(draft.fbProfileUrl);
  const dPhone = normPhone(draft.phone);

  for (const cand of candidatesList) {
    if (draft.id && cand.id === draft.id) continue;
    const cUrl = normUrl(cand.fbProfileUrl);
    if (dUrl && cUrl && dUrl === cUrl) return cand;

    const cPhone = normPhone(cand.phone);
    if (dPhone.length >= 9 && cPhone.length >= 9 && dPhone === cPhone) return cand;

    const cName = normText(cand.name);
    if (dName.length >= 3 && cName && dName === cName) return cand;

    const cFbName = normText(cand.fbName);
    if (dFbName.length >= 3 && cFbName && dFbName === cFbName) return cand;
  }
  return null;
};

const normUrlKey = (v?: string): string =>
  String(v || '')
    .trim()
    .toLowerCase()
    .replace(/^https?:\/\/(?:www\.|m\.|mbasic\.)?/, '')
    .replace(/[?#].*$/, '')
    .replace(/\/+$/, '');

const normPhoneKey = (v?: string): string => String(v || '').replace(/\D/g, '');

const normNameKey = (v?: string): string =>
  String(v || '')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();

export const extractKintoneIdAndCleanName = (
  rawName = '',
  rawKintoneId = '',
  extraNotes = ''
): { kintoneId: string; cleanName: string } => {
  const explicit = String(rawKintoneId || '').trim().toUpperCase();
  const nameStr = String(rawName || '').trim();
  const fromExplicit = explicit.match(/\b(ENT-\d{3,10})\b/i)?.[1]?.toUpperCase() || '';
  const fromName = nameStr.match(/\b(ENT-\d{3,10})\b/i)?.[1]?.toUpperCase() || '';
  const fromNotes = String(extraNotes || '').match(/\b(ENT-\d{3,10})\b/i)?.[1]?.toUpperCase() || '';
  const kintoneId = fromExplicit || fromName || fromNotes;
  const cleanName = nameStr
    .replace(/\s*[\(（\[]?\s*ENT-\d{3,10}\s*[\)）\]]?\s*/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return { kintoneId, cleanName };
};

export const normalizeNameKeyForDuplicateMerge = (rawName = ''): string => {
  const { cleanName } = extractKintoneIdAndCleanName(rawName);
  return cleanName
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[đĐ]/g, 'd')
    .replace(/[（(]\s*PT\s*[）)]/gi, ' ')
    .replace(/(?:^|\s)PT$/i, '')
    .replace(/[^\p{L}\p{N}]+/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
};

export const hasPtSignal = (c: Partial<Candidate> = {}): boolean => {
  const rawCh = String(c.channel || '').trim().toLowerCase();
  if (rawCh === 'pt') return true;
  if (String(c.ptPartnerName || '').trim()) return true;
  const nameStr = String(c.name || '').trim();
  const fbStr = String(c.fbName || '').trim();
  if (
    /[（(]\s*PT\s*[）)]/i.test(nameStr) ||
    /(?:^|\s)PT$/i.test(nameStr) ||
    /[（(]\s*PT\s*[）)]/i.test(fbStr)
  ) {
    return true;
  }
  const notes = [c.memo, c.negotiationLog, c.conversionGoal].filter(Boolean).join(' ');
  return /(?:PT提携|パートナー紹介|PT紹介|PT経由|đối\s*tác\s*PT)/i.test(notes);
};

export const VALID_CRM_PROGRESS_STATUSES = [
  '新規相談',
  'ヒアリング中',
  '面談調整中',
  '面談済み',
  '履歴書作成中',
  'オーダー開拓中（希望条件マッチ待ち）',
  '保留・連絡待ち',
  '保留・連絡待ち（資格取得後再開）',
  '連絡不要・本人連絡待ち',
  '相談終了・未推薦（相談段階見送り）',
  '面談済・提案不可（条件不一致・終了）',
  '企業提案中',
  '書類選考中',
  '面接調整中',
  '1次面接予定',
  '2次面接予定',
  '結果待ち',
  '内定',
  '内定承諾',
  '入社手続き中',
  '入社済み',
  '辞退（別案件希望・継続）',
  '不合格',
  '他社内定・支援終了',
  'アカウント紛失・連絡不可',
  '辞退・終了（連絡不通）',
  '内定辞退',
  '選考中辞退',
  '辞退・終了',
] as const;

const VALID_PROGRESS_STATUS_SET = new Set<string>(VALID_CRM_PROGRESS_STATUSES);

export const normalizePipelineStage6 = (
  person: Partial<Candidate> | string = {}
):
  | '新規相談'
  | '面談・調整中'
  | '企業提案中'
  | '面接選考中'
  | '内定・入社準備'
  | '保留・辞退・不合格' => {
  const rawSt =
    typeof person === 'string'
      ? person.trim()
      : String(person.progressStatus || '').trim();
  if (!rawSt) return '新規相談';
  if (rawSt === '新規相談') return '新規相談';
  if (
    [
      'ヒアリング中',
      '面談調整中',
      '面談済み',
      '履歴書作成中',
      'オーダー開拓中（希望条件マッチ待ち）',
      '辞退（別案件希望・継続）',
    ].includes(rawSt)
  ) {
    return '面談・調整中';
  }
  if (['企業提案中', '書類選考中'].includes(rawSt)) return '企業提案中';
  if (['面接調整中', '1次面接予定', '2次面接予定', '結果待ち'].includes(rawSt)) return '面接選考中';
  if (
    ['内定', '内定承諾', '入社手続き中', '入社済み', '入社済み（他部署引継ぎ完了）'].includes(
      rawSt
    )
  ) {
    return '内定・入社準備';
  }
  if (
    [
      '保留・連絡待ち',
      '保留・連絡待ち（資格取得後再開）',
      '連絡不要・本人連絡待ち',
      '不合格',
      '他社内定・支援終了',
      'アカウント紛失・連絡不可',
      '辞退・終了（連絡不通）',
      '内定辞退',
      '選考中辞退',
      '辞退・終了',
    ].includes(rawSt) ||
    rawSt.includes('辞退') ||
    rawSt.includes('不合格') ||
    rawSt.includes('支援終了')
  ) {
    return '保留・辞退・不合格';
  }
  return '新規相談';
};

const isRealSocialUrl = (v?: string): boolean => {
  const s = String(v || '').trim();
  if (!s) return false;
  if (/^(?:-|—|なし|無|不明|未定|n\/a|none)$/i.test(s)) return false;
  return /^https?:\/\//i.test(s) || /(?:facebook\.com|fb\.com|m\.me|messenger\.com)/i.test(s);
};

const isFbNameSameOrSubsetOfName = (fbName?: string, legalName?: string): boolean => {
  const f = normNameKey(fbName);
  const n = normNameKey(legalName);
  if (!f) return true;
  if (!n) return false;
  if (f === n) return true;
  const fTokens = f.split(/[^a-z0-9\p{L}]+/u).filter((t) => t.length >= 2);
  const nTokens = new Set(n.split(/[^a-z0-9\p{L}]+/u).filter((t) => t.length >= 2));
  if (fTokens.length === 0 || nTokens.size === 0) return false;
  return fTokens.every((t) => nTokens.has(t));
};

export const areCandidatesSamePerson = (a: Candidate, b: Candidate): boolean => {
  if (a.id && b.id && a.id === b.id) return true;

  const kinA = String(a.kintoneId || '').trim().toUpperCase();
  const kinB = String(b.kintoneId || '').trim().toUpperCase();
  if (kinA && kinB && kinA === kinB) return true;

  const urlA = normUrlKey(a.fbProfileUrl);
  const urlB = normUrlKey(b.fbProfileUrl);
  if (urlA && urlB) {
    return urlA === urlB;
  }

  const phoneA = normPhoneKey(a.phone);
  const phoneB = normPhoneKey(b.phone);
  if (phoneA.length >= 9 && phoneB.length >= 9) {
    return phoneA === phoneB;
  }

  const nameA = normNameKey(a.name);
  const nameB = normNameKey(b.name);
  if (nameA.length >= 3 && nameB && nameA === nameB) {
    const bdA = String(a.birthDate || '').trim();
    const bdB = String(b.birthDate || '').trim();
    if (bdA && bdB && bdA !== bdB) return false;
    return true;
  }

  return false;
};

export const areCandidatesSameByNameOrFbName = (a: Candidate, b: Candidate): boolean => {
  if (areCandidatesSamePerson(a, b)) return true;

  const bdA = String(a.birthDate || '').trim();
  const bdB = String(b.birthDate || '').trim();
  if (bdA && bdB && bdA !== bdB) return false;

  const validNameA = !isInvalidDisplayName(a.name) ? normNameKey(a.name) : '';
  const validNameB = !isInvalidDisplayName(b.name) ? normNameKey(b.name) : '';
  if (validNameA.length >= 2 && validNameB.length >= 2 && validNameA === validNameB) {
    return true;
  }

  const validFbA = !isInvalidDisplayName(a.fbName) ? normNameKey(a.fbName) : '';
  const validFbB = !isInvalidDisplayName(b.fbName) ? normNameKey(b.fbName) : '';
  if (validFbA.length >= 2 && validFbB.length >= 2 && validFbA === validFbB) {
    return true;
  }

  return false;
};

export const mergeCandidateRecords = (primary: Candidate, secondary: Candidate): Candidate => {
  const pickStr = (a?: string, b?: string) => {
    const sa = String(a || '').trim();
    const sb = String(b || '').trim();
    if (!sa || sa === '要確認' || sa === '国籍不明' || sa === '未定') {
      return sb || sa;
    }
    return sa;
  };
  const mergeUniqueText = (a?: string, b?: string) => {
    const sa = String(a || '').trim();
    const sb = String(b || '').trim();
    if (!sa) return sb;
    if (!sb) return sa;
    if (sa === sb || sa.includes(sb)) return sa;
    if (sb.includes(sa)) return sb;
    return `${sa}\n${sb}`;
  };

  const isSch = Boolean(
    primary._isSchool ||
      primary.channel === 'school' ||
      secondary._isSchool ||
      secondary.channel === 'school' ||
      String(primary.schoolName || secondary.schoolName || '').trim()
  );
  const isPt = !isSch && (hasPtSignal(primary) || hasPtSignal(secondary));

  const primaryStatus = String(primary.progressStatus || '').trim();
  const secondaryStatus = String(secondary.progressStatus || '').trim();
  const effectiveStatus =
    (!primaryStatus || primaryStatus === '新規相談') &&
    secondaryStatus &&
    secondaryStatus !== '新規相談'
      ? secondaryStatus
      : primaryStatus || secondaryStatus || '新規相談';

  const mergedHistoryMap = new Map<
    string,
    {
      companyName: string;
      jobCode?: string;
      slotId?: string;
      industry?: string;
      area?: string;
      actionType?: 'sent' | 'proposed';
      date: string;
    }
  >();
  [...(secondary.proposalHistory || []), ...(primary.proposalHistory || [])].forEach((entry) => {
    if (!entry || !entry.companyName) return;
    const key = `${entry.companyName}__${entry.slotId || entry.jobCode || ''}__${entry.actionType || 'sent'}`;
    mergedHistoryMap.set(key, entry);
  });

  const bestName = (() => {
    const a = String(primary.name || '').trim();
    const b = String(secondary.name || '').trim();
    const aHasAccent = /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i.test(a);
    const bHasAccent = /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i.test(b);
    if (!a) return b;
    if (!b) return a;
    if (bHasAccent && !aHasAccent) return b;
    return a;
  })();

  const bestFbName = (() => {
    const a = String(primary.fbName || '').trim();
    const b = String(secondary.fbName || '').trim();
    if (!isInvalidDisplayName(a)) return a;
    if (!isInvalidDisplayName(b)) return b;
    return '';
  })();

  const mergedPtPartnerName = pickStr(primary.ptPartnerName, secondary.ptPartnerName);
  const mergedRawContactType =
    (primary.contactChannelType as ContactChannelType | undefined) ||
    (secondary.contactChannelType as ContactChannelType | undefined);
  const mergedContactType: ContactChannelType | undefined =
    !isSch && (isPt || mergedRawContactType === 'pt_partner' || Boolean(mergedPtPartnerName))
      ? mergedRawContactType === 'friend_free' || mergedRawContactType === 'third_party_paid'
        ? isPt
          ? 'pt_partner'
          : mergedRawContactType
        : 'pt_partner'
      : mergedRawContactType;
  const mergedChannel = isSch
    ? 'school'
    : isPt || mergedContactType === 'pt_partner'
    ? 'pt'
    : primary.channel === 'personal' && isRealSocialUrl(primary.fbProfileUrl)
    ? 'personal'
    : secondary.channel === 'personal' && isRealSocialUrl(secondary.fbProfileUrl)
    ? 'personal'
    : primary.channel || secondary.channel || 'other';
  const mergedProxyName =
    pickStr(primary.proxyContactName, secondary.proxyContactName) ||
    (mergedContactType === 'pt_partner' ? mergedPtPartnerName : '');

  return {
    ...secondary,
    ...primary,
    id: primary.id || secondary.id,
    fbSenderId: pickStr(primary.fbSenderId, secondary.fbSenderId),
    fbProfileUrl: pickStr(primary.fbProfileUrl, secondary.fbProfileUrl),
    name: bestName,
    fbName: bestFbName,
    furigana: pickStr(primary.furigana, secondary.furigana),
    kintoneId: pickStr(primary.kintoneId, secondary.kintoneId),
    ptPartnerName: mergedPtPartnerName || (mergedContactType === 'pt_partner' ? mergedProxyName : ''),
    contactChannelType: mergedContactType,
    proxyContactName: mergedProxyName,
    channel: mergedChannel,
    schoolName: pickStr(primary.schoolName, secondary.schoolName),
    graduationDate: pickStr(primary.graduationDate, secondary.graduationDate),
    nationality: pickStr(primary.nationality, secondary.nationality),
    gender: (() => {
      const pG = String(primary.gender || '').trim();
      const sG = String(secondary.gender || '').trim();
      const pConfirmed = pG && pG !== '未確認' && pG !== '未設定';
      const sConfirmed = sG && sG !== '未確認' && sG !== '未設定';
      if (primary.genderManuallyEdited && pG) return pG;
      if (secondary.genderManuallyEdited && sG) return sG;
      if (pConfirmed && !primary.genderInferred) return pG;
      if (sConfirmed && !secondary.genderInferred) return sG;
      return pickStr(pG, sG);
    })(),
    genderInferred: (() => {
      const pG = String(primary.gender || '').trim();
      const sG = String(secondary.gender || '').trim();
      const pConfirmed = pG && pG !== '未確認' && pG !== '未設定';
      const sConfirmed = sG && sG !== '未確認' && sG !== '未設定';
      if (primary.genderManuallyEdited && pG) return false;
      if (secondary.genderManuallyEdited && sG) return false;
      if (pConfirmed && !primary.genderInferred) return false;
      if (sConfirmed && !secondary.genderInferred) return false;
      if (pConfirmed && primary.genderInferred) return true;
      if (sConfirmed && secondary.genderInferred) return true;
      return undefined;
    })(),
    genderInferenceEvidence: (() => {
      const pG = String(primary.gender || '').trim();
      const sG = String(secondary.gender || '').trim();
      const pConfirmed = pG && pG !== '未確認' && pG !== '未設定';
      const sConfirmed = sG && sG !== '未確認' && sG !== '未設定';
      if (primary.genderManuallyEdited && pG) return undefined;
      if (secondary.genderManuallyEdited && sG) return undefined;
      if (pConfirmed && !primary.genderInferred) return undefined;
      if (sConfirmed && !secondary.genderInferred) return undefined;
      if (pConfirmed && primary.genderInferred) return primary.genderInferenceEvidence;
      if (sConfirmed && secondary.genderInferred) return secondary.genderInferenceEvidence;
      return undefined;
    })(),
    genderManuallyEdited: Boolean(
      primary.genderManuallyEdited || secondary.genderManuallyEdited
    ) || undefined,
    age: pickStr(primary.age, secondary.age),
    birthDate: pickStr(primary.birthDate, secondary.birthDate),
    postalCode: pickStr(primary.postalCode, secondary.postalCode),
    jlpt: pickStr(primary.jlpt, secondary.jlpt) || '要確認',
    desiredIndustry: pickStr(primary.desiredIndustry, secondary.desiredIndustry),
    desiredArea: pickStr(primary.desiredArea, secondary.desiredArea),
    conversionGoal: pickStr(primary.conversionGoal, secondary.conversionGoal),
    visaStatus: pickStr(primary.visaStatus, secondary.visaStatus),
    visaExpiry: pickStr(primary.visaExpiry, secondary.visaExpiry),
    passedExam: pickStr(primary.passedExam, secondary.passedExam),
    japanExperience: pickStr(primary.japanExperience, secondary.japanExperience),
    salaryExpectation: pickStr(primary.salaryExpectation, secondary.salaryExpectation),
    negotiationLog: mergeUniqueText(primary.negotiationLog, secondary.negotiationLog),
    startDate: pickStr(primary.startDate, secondary.startDate),
    phone: pickStr(primary.phone, secondary.phone),
    email: pickStr(primary.email, secondary.email),
    address: pickStr(primary.address, secondary.address),
    progressStatus: VALID_PROGRESS_STATUS_SET.has(effectiveStatus) ? effectiveStatus : '新規相談',
    proposedCompany: pickStr(primary.proposedCompany, secondary.proposedCompany),
    proposalDate: pickStr(primary.proposalDate, secondary.proposalDate),
    naiteiCompany: pickStr(primary.naiteiCompany, secondary.naiteiCompany),
    expectedJoinDate: pickStr(primary.expectedJoinDate, secondary.expectedJoinDate),
    visaSubmissionDeadline: pickStr(primary.visaSubmissionDeadline, secondary.visaSubmissionDeadline),
    mendanDate: pickStr(primary.mendanDate, secondary.mendanDate),
    interviewDate: pickStr(primary.interviewDate, secondary.interviewDate),
    lastContactDate: pickStr(primary.lastContactDate, secondary.lastContactDate),
    declineReason: pickStr(primary.declineReason, secondary.declineReason),
    memo: mergeUniqueText(primary.memo, secondary.memo),
    proposalHistory: Array.from(mergedHistoryMap.values()),
    eigyoFollowUps: [
      ...(secondary.eigyoFollowUps || []),
      ...(primary.eigyoFollowUps || []),
    ].filter(
      (entry, idx, arr) =>
        arr.findIndex(
          (o) =>
            (entry.id && o.id && entry.id === o.id) ||
            (o.date === entry.date && o.time === entry.time && o.company === entry.company)
        ) === idx
    ),
    nationalityManuallyEdited: Boolean(
      primary.nationalityManuallyEdited || secondary.nationalityManuallyEdited
    ),
    channelManuallyEdited: Boolean(
      primary.channelManuallyEdited || secondary.channelManuallyEdited
    ),
    manualProtectedFields: (() => {
      const merged = Array.from(
        new Set([
          ...(Array.isArray(primary.manualProtectedFields) ? primary.manualProtectedFields : []),
          ...(Array.isArray(secondary.manualProtectedFields) ? secondary.manualProtectedFields : []),
        ])
      ).filter(Boolean);
      return merged.length > 0 ? merged : undefined;
    })(),
    googleCalendarEventId: pickStr(primary.googleCalendarEventId, secondary.googleCalendarEventId),
    googleCalendarEventLink: pickStr(
      primary.googleCalendarEventLink,
      secondary.googleCalendarEventLink
    ),
    savedRirekisho: primary.savedRirekisho || secondary.savedRirekisho,
    wasFreeJinzai: Boolean(primary.wasFreeJinzai || secondary.wasFreeJinzai) || undefined,
    freeJinzaiStartDate: pickStr(primary.freeJinzaiStartDate, secondary.freeJinzaiStartDate) || undefined,
    freeJinzaiConvertedDate:
      pickStr(primary.freeJinzaiConvertedDate, secondary.freeJinzaiConvertedDate) || undefined,
    freeJinzaiConvertedCompany:
      pickStr(primary.freeJinzaiConvertedCompany, secondary.freeJinzaiConvertedCompany) || undefined,
    freeJinzaiConversionOrigin:
      primary.freeJinzaiConversionOrigin || secondary.freeJinzaiConversionOrigin,
    freeJinzaiStream: primary.freeJinzaiStream || secondary.freeJinzaiStream,
    freeJinzaiStreamTag:
      pickStr(primary.freeJinzaiStreamTag, secondary.freeJinzaiStreamTag) || undefined,
    freeJinzaiReproposalSource:
      primary.freeJinzaiReproposalSource || secondary.freeJinzaiReproposalSource,
    postNaiteiStage: primary.postNaiteiStage || secondary.postNaiteiStage,
    _isSchool: isSch,
  };
};

export const deduplicateCandidatesUnion = (
  candidatesList: Candidate[] = [],
  schoolStudentsList: Candidate[] = []
): Candidate[] => {
  const result: Candidate[] = [];
  const pushOrMerge = (item: Candidate, isSchool: boolean) => {
    const normalizedItem: Candidate = {
      ...item,
      channel: isSchool ? 'school' : item.channel || 'personal',
      _isSchool: isSchool,
    };
    const dupIdx = result.findIndex((existing) =>
      areCandidatesSamePerson(existing, normalizedItem)
    );
    if (dupIdx >= 0) {
      result[dupIdx] = mergeCandidateRecords(result[dupIdx], normalizedItem);
    } else {
      result.push(normalizedItem);
    }
  };

  schoolStudentsList.forEach((s) => pushOrMerge(s, true));
  candidatesList.forEach((c) => {
    const isSch = Boolean(c._isSchool || c.channel === 'school');
    pushOrMerge(c, isSch);
  });
  return result;
};

export const deduplicateBackupCandidatesList = (
  candidatesList: Candidate[] = [],
  schoolStudentsList: Candidate[] = []
): {
  candidates: Candidate[];
  schoolStudents: Candidate[];
  removedDuplicates: number;
} => {
  const schoolDeduped: Candidate[] = [];
  const regularDeduped: Candidate[] = [];
  let removedDuplicates = 0;

  for (const rawStu of schoolStudentsList) {
    const stu: Candidate = { ...rawStu, channel: 'school', _isSchool: true };
    const idx = schoolDeduped.findIndex((existing) =>
      areCandidatesSameByNameOrFbName(existing, stu)
    );
    if (idx >= 0) {
      schoolDeduped[idx] = mergeCandidateRecords(schoolDeduped[idx], stu);
      removedDuplicates += 1;
    } else {
      schoolDeduped.push(stu);
    }
  }

  for (const rawCand of candidatesList) {
    const isSch = Boolean(
      rawCand._isSchool || rawCand.channel === 'school' || String(rawCand.schoolName || '').trim()
    );
    const cand: Candidate = {
      ...rawCand,
      channel: isSch ? 'school' : rawCand.channel || 'personal',
      _isSchool: isSch,
    };

    const schIdx = schoolDeduped.findIndex((stu) =>
      areCandidatesSameByNameOrFbName(stu, cand)
    );
    if (schIdx >= 0) {
      schoolDeduped[schIdx] = mergeCandidateRecords(schoolDeduped[schIdx], cand);
      removedDuplicates += 1;
      continue;
    }

    if (isSch) {
      schoolDeduped.push({ ...cand, channel: 'school', _isSchool: true });
      continue;
    }

    const regIdx = regularDeduped.findIndex((existing) =>
      areCandidatesSameByNameOrFbName(existing, cand)
    );
    if (regIdx >= 0) {
      regularDeduped[regIdx] = mergeCandidateRecords(regularDeduped[regIdx], cand);
      removedDuplicates += 1;
      continue;
    }

    regularDeduped.push(cand);
  }

  return {
    candidates: regularDeduped,
    schoolStudents: schoolDeduped,
    removedDuplicates,
  };
};

export const mergeDuplicateCandidatesByName = (
  candidatesList: Candidate[] = [],
  schoolStudentsList: Candidate[] = []
): {
  candidates: Candidate[];
  schoolStudents: Candidate[];
  mergedCount: number;
} => {
  const combined: Array<{ cand: Candidate; isSchool: boolean }> = [
    ...schoolStudentsList.map((cand) => ({ cand: { ...cand, _isSchool: true, channel: 'school' }, isSchool: true })),
    ...candidatesList.map((cand) => ({
      cand: { ...cand, _isSchool: Boolean(cand._isSchool || cand.channel === 'school') },
      isSchool: Boolean(cand._isSchool || cand.channel === 'school'),
    })),
  ];

  const mergedAll: Candidate[] = [];
  let mergedCount = 0;

  const isSameByFlexibleName = (a: Candidate, b: Candidate): boolean => {
    if (areCandidatesSamePerson(a, b)) return true;
    const keyA = normalizeNameKeyForDuplicateMerge(a.name || a.fbName || '');
    const keyB = normalizeNameKeyForDuplicateMerge(b.name || b.fbName || '');
    if (keyA.length >= 3 && keyB && keyA === keyB) {
      const bdA = String(a.birthDate || '').trim();
      const bdB = String(b.birthDate || '').trim();
      if (bdA && bdB && bdA !== bdB) return false;
      return true;
    }
    return false;
  };

  combined.forEach(({ cand }) => {
    const idx = mergedAll.findIndex((existing) => isSameByFlexibleName(existing, cand));
    if (idx >= 0) {
      mergedAll[idx] = mergeCandidateRecords(mergedAll[idx], cand);
      mergedCount += 1;
    } else {
      mergedAll.push(cand);
    }
  });

  const nextSchool: Candidate[] = [];
  const nextRegular: Candidate[] = [];
  mergedAll.forEach((c) => {
    if (c._isSchool || c.channel === 'school') {
      nextSchool.push({ ...c, channel: 'school', _isSchool: true });
    } else {
      nextRegular.push({ ...c, _isSchool: false });
    }
  });

  return {
    candidates: nextRegular,
    schoolStudents: nextSchool,
    mergedCount,
  };
};

export interface CleanupCandidatesResult {
  candidates: Candidate[];
  schoolStudents: Candidate[];
  movedToOther: number;
  movedToCompany: number;
  movedToLine: number;
  movedToPt: number;
  movedToSchool: number;
  dedupedCount: number;
  changedCount: number;
}

const classifyLegacyNonSchoolChannel = (c: Candidate): ChannelType => {
  const rawCh = String(c.channel || '').trim().toLowerCase();
  if (c.channelManuallyEdited) {
    if (
      rawCh === 'company' ||
      rawCh === 'line' ||
      rawCh === 'pt' ||
      rawCh === 'other' ||
      rawCh === 'personal'
    ) {
      return rawCh as ChannelType;
    }
  }
  if (hasPtSignal(c)) {
    return 'pt';
  }
  if (rawCh === 'company' || rawCh === 'line' || rawCh === 'other') {
    return rawCh as ChannelType;
  }

  const fbUrl = String(c.fbProfileUrl || '').trim();
  const fbSender = String(c.fbSenderId || '').trim();
  const rawFbName = String(c.fbName || '').trim();
  const cleanFbName =
    rawFbName &&
    !/^(?:-|—|未定|不明|未設定|未記入|未確認|なし|無|none|n\/a|kintone)$/i.test(rawFbName) &&
    !/^https?:\/\//i.test(rawFbName)
      ? rawFbName
      : '';

  const notes = [c.memo, c.negotiationLog, c.conversionGoal, c.id].filter(Boolean).join(' ');
  const companyRx =
    /(?:fanpage|page\s*công\s*ty|fb\s*công\s*ty|会社公式|会社fb|公式fb|公式ページ|企業ページ|自社求人)/i;
  const lineRx =
    /(?:^|[\s:：・(（【\[「『])LINE(?:$|[\s:：・)）】\]」』]|で|から|にて|より|の|経由|相談|応募|登録|連絡|id)|ライン(?:経由|相談|応募)?/i;
  const kintoneOrReferralRx =
    /(?:kintone|キントーン|直接紹介|知人紹介|紹介経由|紹介者|zalo|tiktok|電話応募|メール応募|求職者登録|旧データ|cand_csv_|kintone_)/i;
  const personalFbChatRx =
    /(?:facebook|messenger|メッセンジャー|fb個人|fb\s*cá\s*nhân|fb経由|fbから|link\s*fb|inbox|tên\s*fb|Ghi chú nguyên văn|\bfb\b)/i;

  if (isRealSocialUrl(fbUrl) || Boolean(fbSender)) {
    if (companyRx.test(notes) && !/fb個人|fb\s*cá\s*nhân/i.test(notes)) {
      return 'company';
    }
    return 'personal';
  }

  if (companyRx.test(`${notes} ${cleanFbName}`)) {
    return 'company';
  }
  if (lineRx.test(`${notes} ${cleanFbName} ${c.phone || ''}`)) {
    return 'line';
  }
  if (kintoneOrReferralRx.test(notes)) {
    return 'other';
  }

  const hasExplicitPersonalFbEvidence =
    personalFbChatRx.test(notes) && !companyRx.test(notes);
  if (hasExplicitPersonalFbEvidence) {
    return 'personal';
  }

  if (!cleanFbName || isFbNameSameOrSubsetOfName(cleanFbName, c.name)) {
    return 'other';
  }

  return 'personal';
};

export const cleanupAndReclassifyCandidates = (
  candidatesList: Candidate[] = [],
  schoolStudentsList: Candidate[] = []
): CleanupCandidatesResult => {
  const initialTotal = candidatesList.length + schoolStudentsList.length;
  const schoolMerged: Candidate[] = [];
  const regularMerged: Candidate[] = [];
  let dedupedCount = 0;
  let movedToOther = 0;
  let movedToCompany = 0;
  let movedToLine = 0;
  let movedToPt = 0;
  let movedToSchool = 0;

  const isSchoolRec = (item: Candidate): boolean =>
    Boolean(item._isSchool || item.channel === 'school' || String(item.schoolName || '').trim());

  // 1. Seed school students first (deduplicating intra-school)
  schoolStudentsList.forEach((rawStu) => {
    const stu: Candidate = { ...rawStu, channel: 'school', _isSchool: true };
    const idx = schoolMerged.findIndex((existing) => areCandidatesSamePerson(existing, stu));
    if (idx >= 0) {
      schoolMerged[idx] = mergeCandidateRecords(schoolMerged[idx], stu);
      dedupedCount += 1;
    } else {
      schoolMerged.push(stu);
    }
  });

  // 2. Process candidates: eliminate overlap with schoolStudents, move school records, dedupe regular, reclassify channels
  candidatesList.forEach((rawCand) => {
    const cand: Candidate = { ...rawCand };
    const schIdx = schoolMerged.findIndex((stu) => areCandidatesSamePerson(stu, cand));
    if (schIdx >= 0) {
      schoolMerged[schIdx] = mergeCandidateRecords(schoolMerged[schIdx], cand);
      dedupedCount += 1;
      return;
    }

    if (isSchoolRec(cand)) {
      schoolMerged.push({ ...cand, channel: 'school', _isSchool: true });
      movedToSchool += 1;
      return;
    }

    const regIdx = regularMerged.findIndex((existing) => areCandidatesSamePerson(existing, cand));
    if (regIdx >= 0) {
      regularMerged[regIdx] = mergeCandidateRecords(regularMerged[regIdx], cand);
      dedupedCount += 1;
      return;
    }

    const prevChannel = String(cand.channel || 'personal').trim().toLowerCase() || 'personal';
    const nextChannel = classifyLegacyNonSchoolChannel(cand);
    if (nextChannel !== prevChannel) {
      if (nextChannel === 'other') movedToOther += 1;
      else if (nextChannel === 'company') movedToCompany += 1;
      else if (nextChannel === 'line') movedToLine += 1;
      else if (nextChannel === 'pt') movedToPt += 1;
    }
    regularMerged.push({
      ...cand,
      channel: nextChannel,
      _isSchool: false,
    });
  });

  // 3. Re-check regularMerged after merges & ensure un-proposed decline records stay in 相談終了・未推薦
  const UNPROPOSED_MISCLASSIFIED_DECLINES = new Set([
    '選考中辞退',
    '辞退・終了（連絡不通）',
    '辞退・終了',
    '内定辞退',
  ]);
  const normalizePreProposalStop = (cand: Candidate): Candidate => {
    const st = String(cand.progressStatus || '').trim();
    if (UNPROPOSED_MISCLASSIFIED_DECLINES.has(st) && !hasSpecificProposedCompany(cand)) {
      return {
        ...cand,
        progressStatus: '相談終了・未推薦（相談段階見送り）',
      };
    }
    return cand;
  };

  const normalizedSchoolMerged = schoolMerged.map(normalizePreProposalStop);
  const finalRegular = regularMerged.map((cand) => {
    const prevChannel = String(cand.channel || 'personal').trim().toLowerCase() || 'personal';
    const nextChannel =
      cand.contactChannelType === 'pt_partner'
        ? ('pt' as ChannelType)
        : classifyLegacyNonSchoolChannel(cand);
    if (nextChannel !== prevChannel) {
      if (nextChannel === 'other') movedToOther += 1;
      else if (nextChannel === 'company') movedToCompany += 1;
      else if (nextChannel === 'line') movedToLine += 1;
      else if (nextChannel === 'pt') movedToPt += 1;
    }
    const cleanPt = String(cand.ptPartnerName || '').trim();
    const cleanProxy = String(cand.proxyContactName || '').trim();
    const shouldBePtPartner =
      nextChannel === 'pt' || Boolean(cleanPt) || cand.contactChannelType === 'pt_partner';
    const nextContactChannelType: ContactChannelType | undefined = shouldBePtPartner
      ? !cand.contactChannelType || cand.contactChannelType === 'self' || cand.contactChannelType === 'pt_partner' || nextChannel === 'pt'
        ? 'pt_partner'
        : cand.contactChannelType
      : cand.contactChannelType;
    return normalizePreProposalStop({
      ...cand,
      channel: nextChannel,
      ptPartnerName: cleanPt || (nextContactChannelType === 'pt_partner' ? cleanProxy : ''),
      proxyContactName: cleanProxy || (nextContactChannelType === 'pt_partner' ? cleanPt : ''),
      ...(nextContactChannelType ? { contactChannelType: nextContactChannelType } : {}),
      _isSchool: false,
    });
  });

  const finalTotal = finalRegular.length + normalizedSchoolMerged.length;
  const changedCount =
    movedToOther +
    movedToCompany +
    movedToLine +
    movedToPt +
    movedToSchool +
    dedupedCount +
    (finalTotal !== initialTotal ? Math.abs(initialTotal - finalTotal) : 0);

  return {
    candidates: finalRegular,
    schoolStudents: normalizedSchoolMerged,
    movedToOther,
    movedToCompany,
    movedToLine,
    movedToPt,
    movedToSchool,
    dedupedCount,
    changedCount,
  };
};

export const isStale7DayProposal = (
  person: Partial<Candidate> = {},
  todayIsoOverride?: string
): boolean => {
  const st = String(person.progressStatus || '').trim();
  if (!['企業提案中', '書類選考中', '面接調整中', '結果待ち'].includes(st)) return false;

  const now = new Date();
  const todayIso =
    todayIsoOverride ||
    `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(
      now.getDate()
    ).padStart(2, '0')}`;
  if (String(person.lastContactDate || '').trim() === todayIso) {
    return false;
  }

  const todayTs = parseFlexibleDateToTimestamp(todayIso, 2026);
  const refDate =
    String(person.proposalDate || '').trim() ||
    String(person.lastContactDate || '').trim();
  const refTs = parseFlexibleDateToTimestamp(refDate, 2026);
  if (!refTs || !todayTs) return false;
  const diffDays = Math.floor((todayTs - refTs) / 86400000);
  return diffDays >= 7;
};

export const getEigyoProposalFollowUpDays = (
  person: Partial<Candidate> = {},
  todayIsoOverride?: string
): number => {
  const st = String(person.progressStatus || '').trim();
  if (!['企業提案中', '書類選考中', '面接調整中', '結果待ち'].includes(st)) return 0;

  const now = new Date();
  const todayIso =
    todayIsoOverride ||
    `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(
      now.getDate()
    ).padStart(2, '0')}`;
  if (String(person.lastContactDate || '').trim() === todayIso) return 0;

  const todayTs = parseFlexibleDateToTimestamp(todayIso, 2026);
  const refDate =
    String(person.proposalDate || '').trim() ||
    String(person.interviewDate || '').trim() ||
    String(person.lastContactDate || '').trim();
  const refTs = parseFlexibleDateToTimestamp(refDate, 2026);
  if (!refTs || !todayTs) return 0;
  const diffDays = Math.floor((todayTs - refTs) / 86400000);
  return diffDays > 3 ? diffDays : 0;
};

export const JITAI_LONG_INTERVIEW_DELAY_REASON =
  '⏳ 面接日程調整の長期化（営業・企業対応遅れ）';

export const JITAI_STANDARD_QUICK_REASONS = [
  '⏳ 面接日程調整の長期化（営業・企業対応遅れ）',
  '🏢 他社内定・他社決定（スピード負け）',
  '💴 条件・給与・エリア不一致',
  '📵 連絡不通・自己都合',
] as const;

export const getProposedWaitingDays = (
  person: Partial<Candidate> = {},
  todayIsoOverride?: string
): number | null => {
  const jstIso =
    todayIsoOverride ||
    new Date(Date.now() + 9 * 3600000).toISOString().slice(0, 10);
  const todayTs = parseFlexibleDateToTimestamp(jstIso, 2026);
  if (!todayTs) return null;

  let refDate = String(person.proposalDate || '').trim();
  if (!refDate && Array.isArray(person.proposalHistory) && person.proposalHistory.length > 0) {
    const proposedEntries = person.proposalHistory.filter((h) => h.date);
    if (proposedEntries.length > 0) {
      refDate = String(proposedEntries[proposedEntries.length - 1].date || '').trim();
    }
  }
  if (!refDate) return null;

  const refTs = parseFlexibleDateToTimestamp(refDate, 2026);
  if (!refTs) return null;
  const diffDays = Math.floor((todayTs - refTs) / 86400000);
  return diffDays >= 0 ? diffDays : 0;
};

export const isCandidateWaitingForEigyoFollowUp = (
  person: Partial<Candidate> = {},
  todayIsoOverride?: string
): boolean => {
  const st = String(person.progressStatus || '').trim();
  if (!['企業提案中', '書類選考中', '面接調整中'].includes(st)) return false;
  if (String(person.interviewDate || '').trim()) return false;
  const waitingDays = getProposedWaitingDays(person, todayIsoOverride);
  return waitingDays !== null && waitingDays > 5;
};

export const buildEigyoFollowUpCopyText = (
  person: Partial<Candidate> = {},
  lang: 'vi' | 'jp' = 'jp'
): string => {
  const name = !isInvalidDisplayName(person.name)
    ? String(person.name).trim()
    : !isInvalidDisplayName(person.fbName)
    ? String(person.fbName).trim()
    : '候補者';
  const company = getEffectiveProposedCompany(person) || 'ご提案企業';
  const status = String(person.progressStatus || '企業提案中').trim();
  const days = getEigyoProposalFollowUpDays(person);
  const dateStr = person.proposalDate || person.interviewDate || person.lastContactDate || '';

  if (lang === 'vi') {
    return `Nhờ team Eigyo kiểm tra giúp tiến độ hồ sơ bạn ${name} tại công ty ${company} (trạng thái hiện tại: ${status}${
      dateStr ? `, ngày đề xuất/cập nhật: ${dateStr}` : ''
    }${days > 0 ? `, đã qua ${days} ngày` : ''}). Có phản hồi mới từ công ty nhờ báo lại giúp mình nhé!`;
  }
  return [
    'お疲れ様です。',
    `下記の候補者について、企業様からの選考進捗をご確認いただけますでしょうか。`,
    `・候補者名：${name} さん`,
    `・推薦先企業：${company}`,
    `・現在ステータス：${status}${dateStr ? `（更新日：${dateStr}）` : ''}${days > 0 ? `【${days}日経過】` : ''}`,
    'ご確認のほどよろしくお願いいたします。',
  ].join('\n');
};

export type EigyoFollowUpPresetId =
  | 'eigyo_free_progress'
  | 'eigyo_screening_reply'
  | 'eigyo_interview_schedule'
  | 'eigyo_reject_reason'
  | 'eigyo_decline_or_naitei';

export const getDefaultEigyoFollowUpPresetForCandidate = (
  person: Partial<Candidate> = {}
): EigyoFollowUpPresetId => {
  const status = String(person.progressStatus || '').trim();
  if (/内定承諾|内定獲得|辞退|入社手続き/.test(status) || Boolean(person.declineReason)) {
    return 'eigyo_decline_or_naitei';
  }
  if (/不合格/.test(status)) {
    return 'eigyo_reject_reason';
  }
  if (/面接調整中|面接確定/.test(status)) {
    return 'eigyo_interview_schedule';
  }
  if (/フリー人材|オーダー開拓中|面談予定|新規相談/.test(status) || !getEffectiveProposedCompany(person)) {
    return 'eigyo_free_progress';
  }
  return 'eigyo_screening_reply';
};

export const buildEigyoFollowUpPresetMessage = (
  person: Partial<Candidate> = {},
  presetId: EigyoFollowUpPresetId,
  lang: 'vi' | 'jp' = 'jp'
): string => {
  const name = !isInvalidDisplayName(person.name)
    ? String(person.name).trim()
    : !isInvalidDisplayName(person.fbName)
    ? String(person.fbName).trim()
    : '候補者';
  const entryNo = String(person.kintoneId || person.id || '').trim() || '未採番';
  const company = String(person.naiteiCompany || getEffectiveProposedCompany(person) || '').trim() || '未定（案件開拓中）';
  const status = String(person.progressStatus || 'フリー人材').trim();
  const days = getEigyoProposalFollowUpDays(person);
  const dateStr = person.proposalDate || person.interviewDate || person.lastContactDate || '';
  const desiredIndustry = String(person.desiredIndustry || '').trim() || 'ご希望職種（相談可）';
  const desiredArea = String(person.desiredArea || '').trim() || 'ご希望エリア（全国調整可）';
  const desiredSummary = `${desiredIndustry} ／ ${desiredArea}`;
  const nationalityStr = String(person.nationality || '').trim() || '要確認';
  const jobChangeReasonStr =
    normalizeJobChangeReason(person.jobChangeReason || '') || '要確認（キャリア・待遇向上希望）';

  const appealParts = [
    person.jlpt ? `日本語:${person.jlpt}` : '',
    person.passedExam ? `試験合格:${person.passedExam}` : '',
    person.visaStatus ? `在留資格:${person.visaStatus}` : '',
    person.japanExperience ? `経験:${person.japanExperience}` : '',
  ].filter(Boolean);
  const appealSummary =
    appealParts.length > 0 ? appealParts.join(' ／ ') : 'コミュニケーション良好・特定技能就労意欲高い';

  const headerLinesJp = [
    `・エントリーNO：${entryNo}`,
    `・氏名：${name} さん`,
    `・国籍：${nationalityStr}`,
    `・企業名：${company}`,
    `・希望職種・エリア：${desiredSummary}`,
    `・転職理由：${jobChangeReasonStr}`,
    `・アピールポイント：${appealSummary}`,
  ];
  const headerLinesVi = [
    `・Entry NO: ${entryNo}`,
    `・Họ tên: ${name}`,
    `・Quốc tịch: ${nationalityStr}`,
    `・Công ty: ${company}`,
    `・Ngành/Khu vực mong muốn: ${desiredSummary}`,
    `・Lý do chuyển việc: ${jobChangeReasonStr}`,
    `・Điểm mạnh: ${appealSummary}`,
  ];

  const isDeclined =
    /辞退/.test(status) || Boolean(String(person.declineReason || '').trim());
  const isNaitei = /内定承諾|内定獲得|入社/.test(status) || Boolean(String(person.naiteiCompany || '').trim());

  if (lang === 'vi') {
    if (presetId === 'eigyo_free_progress') {
      return [
        'Chào team Eigyo, đây là ứng viên フリー人材 **hiện chưa có công ty đề xuất cụ thể (まだ推薦先企業が決まっていない)**, nhờ team kiểm tra tiến độ tìm đơn / mở job mới phù hợp giúp mình nhé:',
        ...headerLinesVi,
        'Ứng viên có điểm mạnh về tiếng Nhật / chứng chỉ và sẵn sàng linh hoạt mở rộng khu vực hoặc ngành nghề phù hợp nếu có đơn tốt và phỏng vấn sớm. Có đơn phù hợp nhờ team chia sẻ giúp mình ạ!',
      ].join('\n');
    }
    if (presetId === 'eigyo_screening_reply') {
      return [
        'Chào team Eigyo, nhờ team check giúp phản hồi duyệt hồ sơ (書類選考) từ phía công ty nhé:',
        ...headerLinesVi,
        `・Trạng thái hiện tại: ${status}${dateStr ? ` (ngày đề xuất: ${dateStr})` : ''}${days > 0 ? ` [${days} ngày]` : ''}`,
        'Hiện ứng viên cũng đang có nguyện vọng xem xét song song thêm một số đơn khác để kịp tiến độ chuyển việc, nên nhờ team hỏi giúp phía công ty thời gian dự kiến có kết quả để mình giữ ứng viên nhé!',
      ].join('\n');
    }
    if (presetId === 'eigyo_interview_schedule') {
      return [
        'Chào team Eigyo, cảm ơn team đã báo tin bạn vượt qua vòng hồ sơ! Mình gửi thông tin để chốt lịch phỏng vấn với công ty:',
        ...headerLinesVi,
        '・Hình thức phỏng vấn mong muốn xác nhận: WEB (Online) / Trực tiếp (対面)',
        '・3 khung giờ rảnh của ứng viên:\n  ① [Ngày ... / Giờ ...]\n  ② [Ngày ... / Giờ ...]\n  ③ [Ngày ... / Giờ ...]',
        'Nhờ team xác nhận lại với phía công ty khung giờ phù hợp và gửi giúp link/địa điểm phỏng vấn nhé!',
      ].join('\n');
    }
    if (presetId === 'eigyo_reject_reason') {
      return [
        'Chào team Eigyo, về kết quả không đạt (不合格) của ứng viên dưới đây, nhờ team hỏi giúp lý do cụ thể từ phía công ty nhé:',
        ...headerLinesVi,
        'Nhờ team chia sẻ phản hồi chi tiết (tiếng Nhật, kinh nghiệm, độ tuổi hay tiêu chí riêng của công ty) để bên mình rút kinh nghiệm và chọn công ty tiếp theo chuẩn xác hơn cho ứng viên ạ!',
      ].join('\n');
    }
    // eigyo_decline_or_naitei
    if (isDeclined) {
      return [
        '【BÁO CÁO KHẨN - ỨNG VIÊN XIN RÚT / TỪ CHỐI (辞退報告)】',
        ...headerLinesVi,
        `・Lý do từ chối: ${String(person.declineReason || '').trim() || 'Đã nhận Naitei nơi khác / Thay đổi kế hoạch cá nhân'}`,
        'Nhờ team Eigyo báo lại khẩn cấp với phía công ty để xin lỗi và hủy lịch/quy trình tiếp theo giúp mình nhé. Xin lỗi đã làm phiền team!',
      ].join('\n');
    }
    if (isNaitei) {
      return [
        '【XÁC NHẬN THỦ TỤC VISA SAU NAITEI (内定後ビザ手続き確認)】',
        ...headerLinesVi,
        `・Hạn nộp hồ sơ visa: ${person.visaSubmissionDeadline || 'Cần xác nhận'} | Ngày dự kiến vào làm: ${person.expectedJoinDate || 'Cần xác nhận'}`,
        'Ứng viên đã xác nhận nhận Naitei (内定承諾). Nhờ team gửi giúp danh sách giấy tờ visa công ty yêu cầu và lịch bàn giao sang bộ phận Shien để mình hướng dẫn ứng viên chuẩn bị đầy đủ đúng hạn nhé!',
      ].join('\n');
    }
    return [
      '【XÁC NHẬN RÚT HỒ SƠ HOẶC THỦ TỤC VISA SAU NAITEI】',
      ...headerLinesVi,
      `・Trạng thái hiện tại: ${status}`,
      '・Nếu ứng viên xin rút (辞退): Nhờ team báo khẩn với công ty để dừng quy trình.\n・Nếu ứng viên chốt Naitei (内定承諾): Nhờ team gửi danh sách giấy tờ visa cần chuẩn bị và lịch bàn giao Shien ạ!',
    ].join('\n');
  }

  // Japanese (default)
  if (presetId === 'eigyo_free_progress') {
    return [
      'お疲れ様です。',
      '下記【フリー人材】（まだ推薦先企業が決まっていない登録候補者）につきまして、現在進行中の案件開拓やご紹介可能な求人の進捗状況はいかがでしょうか。',
      ...headerLinesJp,
      'ご本人様は日本語力（N2相当・資格保有等）や実務面の強みがあり、早期のご就業に向けてご希望エリア・職種の拡大も柔軟に検討可能です。新規開拓先やマッチしそうな求人がございましたら、ぜひご提案・ご共有いただけますと幸いです。よろしくお願いいたします。',
    ].join('\n');
  }

  if (presetId === 'eigyo_screening_reply') {
    return [
      'お疲れ様です。',
      '下記候補者の書類選考につきまして、先方企業様からのご返答状況をご確認いただけますでしょうか。',
      ...headerLinesJp,
      `・現在ステータス：${status}${dateStr ? `（提案日：${dateStr}）` : ''}${days > 0 ? `【${days}日経過】` : ''}`,
      'ご本人様は現在他社求人の検討も並行して進めている状況のため、辞退防止・歩留まり向上のためにも、おおよその結果回答予定日をご確認いただけますと大変助かります。よろしくお願いいたします。',
    ].join('\n');
  }

  if (presetId === 'eigyo_interview_schedule') {
    return [
      'お疲れ様です。',
      '下記候補者の書類通過のご連絡ありがとうございます！面接日程調整のため、以下の通りご連絡いたします。',
      ...headerLinesJp,
      '・ご希望の実施形式の確認：WEB面接 ／ 対面面接（いずれかご教示ください）',
      '・候補者の面接可能日時（第1〜第3希望）：\n  ① ○月○日（○）○○:○○〜○○:○○\n  ② ○月○日（○）○○:○○〜○○:○○\n  ③ ○月○日（○）○○:○○〜○○:○○',
      '先方企業様のご都合に合う日時および面接URL（または実施場所）がお決まり次第、ご共有いただけますと幸いです。よろしくお願いいたします。',
    ].join('\n');
  }

  if (presetId === 'eigyo_reject_reason') {
    return [
      'お疲れ様です。',
      '下記候補者の先方企業様での不合格結果につきまして、今後の推薦精度向上と別求人への再提案のため、差し支えない範囲で不合格理由（フィードバック）をご確認いただけますでしょうか。',
      ...headerLinesJp,
      '（例：日本語会話力・職歴要件・年齢・シフト条件・採用枠充足など）',
      '先方からのご所見が分かりましたら、ご共有のほどよろしくお願いいたします。',
    ].join('\n');
  }

  // eigyo_decline_or_naitei
  if (isDeclined) {
    return [
      'お疲れ様です。【至急・辞退のご報告】',
      '大変恐縮ですが、下記候補者より辞退の申し出がございましたため、至急ご報告いたします。',
      ...headerLinesJp,
      `・辞退理由：${String(person.declineReason || '').trim() || '他社内定承諾／ご本人都合により検討終了'}`,
      '先方企業様へのご連絡および選考キャンセルのお手続きにつきまして、大変お手数をおかけいたしますがご対応のほどよろしくお願いいたします。',
    ].join('\n');
  }

  if (isNaitei) {
    return [
      'お疲れ様です。【内定承諾・ビザ手続き確認】',
      '下記候補者が正式に内定承諾いたしましたので、今後のビザ手続きおよび支援引継ぎについてご確認をお願いいたします。',
      ...headerLinesJp,
      `・ビザ書類提出期限目安：${person.visaSubmissionDeadline || '未定（ご確認希望）'}`,
      `・入社予定日：${person.expectedJoinDate || '未定（ご確認希望）'}`,
      'ご本人様へスムーズに案内できるよう、必要書類一式リスト（追加書類の有無）および登録支援機関（Shien担当）への引継ぎスケジュールをご共有いただけますと幸いです。よろしくお願いいたします。',
    ].join('\n');
  }

  return [
    'お疲れ様です。【辞退報告 ／ 内定後ビザ手続き確認】',
    '下記候補者の今後の対応につきましてご連絡いたします。',
    ...headerLinesJp,
    `・現在ステータス：${status}`,
    '【辞退の場合】大変恐れ入りますが先方企業様へ辞退連絡・選考中止のお手続きをお願いいたします。',
    '【内定承諾の場合】ビザ申請に必要な書類リストおよび支援部門（Shien）への引継ぎスケジュールをご共有いただけますと幸いです。よろしくお願いいたします。',
  ].join('\n');
};

export const detectKyujinShiftType = (shiftText = '', fullText = ''): string => {
  const combined = `${shiftText} ${fullText}`.trim();
  if (!combined) return '';

  const hasNightKeyword =
    /夜勤あり|夜勤有り|夜勤必須|2交代|3交代|二交代|三交代|深夜勤務|22:00以降/.test(combined);
  const noNightExplicit = /夜勤なし|夜勤無|日勤のみ/.test(combined);

  const timeRanges: Array<{ startMin: number; endMin: number }> = [];
  const rangeRx = /(\d{1,2})\s*[:：]\s*(\d{2})\s*[〜～~\-]\s*(\d{1,2})\s*[:：]\s*(\d{2})/g;
  let m: RegExpExecArray | null;
  while ((m = rangeRx.exec(shiftText || combined)) !== null) {
    const startMin = Number(m[1]) * 60 + Number(m[2]);
    const endMin = Number(m[3]) * 60 + Number(m[4]);
    timeRanges.push({ startMin, endMin });
  }

  const hasOvernightShift = timeRanges.some(
    (tr) => tr.endMin < tr.startMin || tr.endMin > 22 * 60 || tr.startMin >= 22 * 60
  );

  if (hasOvernightShift || (hasNightKeyword && !noNightExplicit)) {
    return '夜勤あり';
  }

  const isMultiShift =
    timeRanges.length >= 2 || /シフト制|早番|遅番|中番|[①②③④]/.test(shiftText || combined);
  if (isMultiShift) {
    return 'シフト制（夜勤なし）';
  }
  if (/日勤のみ/.test(combined) || (timeRanges.length === 1 && !hasOvernightShift)) {
    return '日勤のみ';
  }
  return '';
};

export const migrateCandidateRecord = (rawInput: unknown): Candidate => {
  const raw =
    rawInput && typeof rawInput === 'object' && !Array.isArray(rawInput)
      ? (rawInput as Record<string, unknown>)
      : {};
  const rawSchoolName = normalizeSchoolNameClean(
    cleanLegacyStr(raw.schoolName ?? raw.school ?? raw.school_name)
  );
  const rawChannel = cleanLegacyStr(raw.channel).toLowerCase();
  const isSchool =
    rawChannel === 'school' ||
    Boolean(raw._isSchool ?? raw.is_school) ||
    Boolean(rawSchoolName);

  const fbSenderId = cleanLegacyStr(raw.fbSenderId ?? raw.fb_sender_id);
  const fbProfileUrl = cleanLegacyStr(raw.fbProfileUrl ?? raw.fb_profile_url);
  const rawFbName = cleanLegacyStr(raw.fbName ?? raw.fb_name ?? raw.facebookName ?? raw.facebook_name);
  const fbName = isPlaceholderExtractionVal(rawFbName) || isInvalidDisplayName(rawFbName) ? '' : rawFbName;
  const rawName = cleanLegacyStr(raw.name ?? raw.fullName ?? raw.full_name ?? raw.candidate_name);
  const phone = cleanLegacyStr(raw.phone ?? raw.tel);
  let memo = cleanLegacyStr(raw.memo ?? raw.notes ?? raw.note);
  const negotiationLog = cleanLegacyStr(
    raw.negotiationLog ?? raw.rawLog ?? raw.negotiation_log ?? raw.raw_log
  );
  const rawKintoneId = cleanLegacyStr(raw.kintoneId ?? raw.kintone_id ?? raw.kintoneNo ?? raw.kintone_no);
  const rawContactChannelType = cleanLegacyStr(
    raw.contactChannelType ?? raw.contact_channel_type
  ) as ContactChannelType | '';
  const rawProxyContactName = cleanLegacyStr(raw.proxyContactName ?? raw.proxy_contact_name);
  const ptPartnerNameRaw = cleanLegacyStr(raw.ptPartnerName ?? raw.pt_partner_name);
  const ptPartnerName =
    ptPartnerNameRaw || (rawContactChannelType === 'pt_partner' ? rawProxyContactName : '');
  const { kintoneId, cleanName } = extractKintoneIdAndCleanName(
    rawName,
    rawKintoneId,
    `${memo}\n${negotiationLog}`
  );
  const name = cleanName || rawName;
  const channelManuallyEdited = Boolean(
    raw.channelManuallyEdited ?? raw.channel_manually_edited
  );

  const hasPtEvidence = hasPtSignal({
    channel: rawChannel,
    ptPartnerName,
    name: rawName,
    fbName,
    memo,
    negotiationLog,
  });

  let channel: ChannelType | string = 'personal';
  if (isSchool) {
    channel = 'school';
  } else if (rawContactChannelType === 'pt_partner') {
    channel = 'pt';
  } else if (
    channelManuallyEdited &&
    (rawChannel === 'personal' ||
      rawChannel === 'company' ||
      rawChannel === 'line' ||
      rawChannel === 'pt' ||
      rawChannel === 'other')
  ) {
    channel = rawChannel;
  } else if (hasPtEvidence || rawChannel === 'pt') {
    channel = 'pt';
  } else if (rawChannel === 'company' || rawChannel === 'line' || rawChannel === 'other') {
    channel = rawChannel;
  } else if (rawChannel === 'personal' || !rawChannel) {
    const distinctFbName = Boolean(fbName) && !isFbNameSameOrSubsetOfName(fbName, name);
    const hasFbSignal = Boolean(
      isRealSocialUrl(fbProfileUrl) || fbSenderId || distinctFbName
    );
    if (hasFbSignal) {
      channel = 'personal';
    } else {
      const hint = `${phone} ${memo} ${negotiationLog}`;
      channel =
        /(?:^|[\s:：・(（【\[「『])LINE(?:$|[\s:：・)）】\]」』]|で|から|にて|より|の|経由|相談|応募|登録|連絡|id)|ライン/i.test(
          hint
        )
          ? 'line'
          : 'other';
    }
  }

  const isPtSynced = !isSchool && (channel === 'pt' || rawContactChannelType === 'pt_partner' || Boolean(ptPartnerName));
  const syncedContactChannelType: ContactChannelType | undefined = isPtSynced
    ? rawContactChannelType === 'friend_free' || rawContactChannelType === 'third_party_paid'
      ? channel === 'pt'
        ? 'pt_partner'
        : rawContactChannelType
      : 'pt_partner'
    : (rawContactChannelType as ContactChannelType) || undefined;
  const syncedProxyContactName =
    rawProxyContactName || (syncedContactChannelType === 'pt_partner' ? ptPartnerName : '');

  const furigana = cleanLegacyStr(raw.furigana ?? raw.kana);
  const rawNationality = cleanLegacyStr(raw.nationality ?? raw.kokuseki ?? raw.country);
  const nationality = rawNationality ? normalizeCandidateNationality(rawNationality) : '';
  const gender = cleanLegacyStr(raw.gender ?? raw.sex);
  const age = cleanLegacyStr(raw.age);
  const birthDate = cleanLegacyStr(raw.birthDate ?? raw.birth_date ?? raw.dob);
  const postalCode = cleanLegacyStr(raw.postalCode ?? raw.postal_code ?? raw.zip);
  const visaStatus = cleanLegacyStr(raw.visaStatus ?? raw.visaType ?? raw.visa_status ?? raw.visa_type);
  const visaExpiry = cleanLegacyStr(raw.visaExpiry ?? raw.visa_expiry);
  const email = cleanLegacyStr(raw.email ?? raw.mail);
  const address = cleanLegacyStr(raw.address);
  const proposedCompany = cleanLegacyStr(raw.proposedCompany ?? raw.company ?? raw.proposed_company);
  const proposalDate = cleanLegacyStr(raw.proposalDate ?? raw.proposal_date);
  let naiteiCompany = cleanLegacyStr(raw.naiteiCompany ?? raw.naitei_company);

  const rawProgressStatus =
    cleanLegacyStr(raw.progressStatus ?? raw.status ?? raw.progress_status) || '新規相談';
  let progressStatus = rawProgressStatus;
  let japanExperience = cleanLegacyStr(raw.japanExperience ?? raw.japan_experience);
  if (!VALID_PROGRESS_STATUS_SET.has(rawProgressStatus)) {
    progressStatus = '新規相談';
    if (rawProgressStatus && !memo.includes(rawProgressStatus) && !japanExperience.includes(rawProgressStatus)) {
      if (/(?:経験|年|ヶ月|かいご|介護|外食)/.test(rawProgressStatus)) {
        japanExperience = japanExperience
          ? `${japanExperience}／${rawProgressStatus}`
          : rawProgressStatus;
      } else {
        memo = memo ? `${memo}\n[旧ステータスメモ] ${rawProgressStatus}` : `[旧ステータスメモ] ${rawProgressStatus}`;
      }
    }
  }

  let declineReason = cleanLegacyStr(
    raw.declineReason ?? raw.decline_reason ?? raw.jitaiReason ?? raw.jitai_reason
  );
  let autoDeclinedReason = cleanLegacyStr(raw.autoDeclinedReason);

  const proposalHistoryCheck = Array.isArray(raw.proposalHistory)
    ? (raw.proposalHistory as Candidate['proposalHistory'])
    : undefined;
  const hasProposedComp = hasSpecificProposedCompany({
    proposedCompany,
    naiteiCompany,
    memo,
    proposalHistory: proposalHistoryCheck,
  });

  // Auto-migrate legacy 新規相談 records with explicit "反応無し / 連絡取れない" notes
  if (
    progressStatus === '新規相談' &&
    /(?:反応無|反応なし|連絡取れない|連絡とれない|連絡つかない|音信不通)/.test(
      `${memo}\n${negotiationLog}`
    )
  ) {
    progressStatus = hasProposedComp
      ? '辞退・終了（連絡不通）'
      : '相談終了・未推薦（相談段階見送り）';
    if (!autoDeclinedReason) {
      autoDeclinedReason = '旧メモより自動判定（反応無し・連絡取れない）';
    }
    if (!declineReason) {
      declineReason = autoDeclinedReason;
    }
  }

  // Separate pre-proposal consultation stops from post-proposal declines
  if (
    ['選考中辞退', '辞退・終了（連絡不通）', '辞退・終了', '内定辞退'].includes(progressStatus) &&
    !hasProposedComp
  ) {
    progressStatus = '相談終了・未推薦（相談段階見送り）';
  }

  if (
    ['内定', '内定承諾', '入社手続き中', '入社済み'].includes(progressStatus) &&
    !naiteiCompany &&
    proposedCompany
  ) {
    naiteiCompany = proposedCompany;
  }

  if (
    [
      '他社内定・支援終了',
      'アカウント紛失・連絡不可',
      '辞退・終了（連絡不通）',
      '内定辞退',
      '選考中辞退',
      '不合格',
      '辞退・終了',
    ].includes(progressStatus) &&
    !declineReason &&
    memo
  ) {
    declineReason = extractDeclineReason({ progressStatus, memo, declineReason: '' });
  }

  const rawSavedCv =
    raw.savedRirekisho ?? raw.saved_rirekisho ?? raw.saved_cv ?? raw.savedCv;

  const proposalHistory = Array.isArray(raw.proposalHistory)
    ? raw.proposalHistory
        .filter((x): x is Record<string, unknown> => Boolean(x && typeof x === 'object'))
        .map((x) => {
          const rawAction = cleanLegacyStr(x.actionType ?? x.action_type);
          const actionType: 'sent' | 'proposed' | undefined =
            rawAction === 'proposed' || rawAction === 'sent' ? rawAction : undefined;
          return {
            companyName: cleanLegacyStr(x.companyName),
            jobCode: cleanLegacyStr(x.jobCode) || undefined,
            slotId: cleanLegacyStr(x.slotId) || undefined,
            industry: cleanLegacyStr(x.industry) || undefined,
            area: cleanLegacyStr(x.area) || undefined,
            ...(actionType ? { actionType } : {}),
            date: cleanLegacyStr(x.date),
          };
        })
        .filter((x) => Boolean(x.companyName))
    : undefined;

  return {
    ...(raw as Partial<Candidate>),
    id:
      cleanLegacyStr(raw.id) ||
      `cand_mig_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    fbSenderId,
    fbProfileUrl,
    name,
    fbName,
    furigana,
    kintoneId,
    ptPartnerName,
    channel,
    ...(syncedContactChannelType ? { contactChannelType: syncedContactChannelType } : {}),
    ...(syncedProxyContactName ? { proxyContactName: syncedProxyContactName } : {}),
    schoolName:
      rawSchoolName ||
      (isSchool
        ? extractSchoolNameFromText(
            [
              memo,
              negotiationLog,
              cleanLegacyStr(raw.conversionGoal ?? raw.goal ?? raw.conversion_goal),
              cleanLegacyStr(raw.previousCompany),
              cleanLegacyStr(raw.startDate ?? raw.start_date),
            ]
              .filter(Boolean)
              .join('\n')
          )
        : ''),
    graduationDate:
      normalizeGraduationDateValue(cleanLegacyStr(raw.graduationDate ?? raw.graduation_date)) ||
      (isSchool
        ? extractGraduationDateFromText(
            [
              memo,
              negotiationLog,
              cleanLegacyStr(raw.conversionGoal ?? raw.goal ?? raw.conversion_goal),
              cleanLegacyStr(raw.startDate ?? raw.start_date),
            ]
              .filter(Boolean)
              .join('\n')
          )
        : ''),
    nationality,
    gender,
    ...(raw.genderInferred ? { genderInferred: true } : {}),
    ...(cleanLegacyStr(raw.genderInferenceEvidence)
      ? { genderInferenceEvidence: cleanLegacyStr(raw.genderInferenceEvidence) }
      : {}),
    ...(raw.genderManuallyEdited ? { genderManuallyEdited: true } : {}),
    ...(autoDeclinedReason ? { autoDeclinedReason } : {}),
    ...(declineReason ? { declineReason } : {}),
    age,
    birthDate,
    postalCode,
    jlpt:
      cleanLegacyStr(raw.jlpt ?? raw.japaneseLevel ?? raw.japanese_level ?? raw.jlpt_level) ||
      '要確認',
    desiredIndustry: cleanLegacyStr(
      raw.desiredIndustry ?? raw.desiredField ?? raw.desired_industry ?? raw.desired_field ?? raw.industry
    ),
    desiredArea: cleanLegacyStr(raw.desiredArea ?? raw.desired_area ?? raw.area),
    conversionGoal: cleanLegacyStr(raw.conversionGoal ?? raw.goal ?? raw.conversion_goal),
    visaStatus,
    visaExpiry,
    passedExam: cleanLegacyStr(raw.passedExam ?? raw.certifications ?? raw.passed_exam),
    japanExperience,
    salaryExpectation: cleanLegacyStr(raw.salaryExpectation ?? raw.salary_expectation),
    negotiationLog,
    startDate: cleanLegacyStr(raw.startDate ?? raw.start_date),
    phone,
    email,
    address,
    progressStatus,
    proposedCompany,
    proposalDate,
    naiteiCompany,
    expectedJoinDate: cleanLegacyStr(raw.expectedJoinDate ?? raw.expected_join_date),
    visaSubmissionDeadline: cleanLegacyStr(
      raw.visaSubmissionDeadline ?? raw.visa_submission_deadline ?? raw.visa_deadline
    ),
    mendanDate: cleanLegacyStr(raw.mendanDate ?? raw.mendan_date),
    mendanBookedDate: cleanLegacyStr(raw.mendanBookedDate ?? raw.mendan_booked_date) || undefined,
    interviewDate: cleanLegacyStr(raw.interviewDate ?? raw.interview_date),
    lastContactDate: cleanLegacyStr(raw.lastContactDate ?? raw.last_contact_date),
    declineReason,
    memo,
    proposalHistory,
    eigyoFollowUps: Array.isArray(raw.eigyoFollowUps)
      ? raw.eigyoFollowUps
          .filter((x): x is Record<string, unknown> => Boolean(x && typeof x === 'object'))
          .map((x) => ({
            id: cleanLegacyStr(x.id) || undefined,
            date: cleanLegacyStr(x.date),
            time: cleanLegacyStr(x.time),
            company: cleanLegacyStr(x.company),
            note: cleanLegacyStr(x.note) || undefined,
          }))
          .filter((x) => Boolean(x.date || x.company))
      : undefined,
    nationalityManuallyEdited: Boolean(
      raw.nationalityManuallyEdited ?? raw.nationality_manually_edited
    ),
    channelManuallyEdited,
    ...(Array.isArray(raw.manualProtectedFields) && raw.manualProtectedFields.length > 0
      ? {
          manualProtectedFields: Array.from(
            new Set(raw.manualProtectedFields.map((x) => cleanLegacyStr(x)).filter(Boolean))
          ),
        }
      : {}),
    googleCalendarEventId: cleanLegacyStr(
      raw.googleCalendarEventId ?? raw.google_calendar_event_id
    ),
    googleCalendarEventLink: cleanLegacyStr(
      raw.googleCalendarEventLink ?? raw.google_calendar_event_link
    ),
    savedRirekisho: sanitizeSavedRirekishoRecord(rawSavedCv, {
      name,
      furigana,
      birthDate,
      age,
      gender,
      nationality,
      visaStatus,
      visaExpiry,
      phone,
      email,
      address,
      postalCode,
    }),
    wasFreeJinzai: Boolean(raw.wasFreeJinzai) || undefined,
    freeJinzaiStartDate: cleanLegacyStr(raw.freeJinzaiStartDate) || undefined,
    freeJinzaiConvertedDate: cleanLegacyStr(raw.freeJinzaiConvertedDate) || undefined,
    freeJinzaiConvertedCompany: cleanLegacyStr(raw.freeJinzaiConvertedCompany) || undefined,
    freeJinzaiConversionOrigin:
      raw.freeJinzaiConversionOrigin === 'existing_kyujin' ||
      raw.freeJinzaiConversionOrigin === 'new_eigyo_kyujin'
        ? raw.freeJinzaiConversionOrigin
        : undefined,
    freeJinzaiStream:
      raw.freeJinzaiStream === 'reproposal' || raw.freeJinzaiStream === 'eigyo_kaitaku'
        ? raw.freeJinzaiStream
        : undefined,
    freeJinzaiStreamTag: cleanLegacyStr(raw.freeJinzaiStreamTag) || undefined,
    freeJinzaiReproposalSource:
      raw.freeJinzaiReproposalSource === '別案件案内' ||
      raw.freeJinzaiReproposalSource === '旧求人再開確認'
        ? raw.freeJinzaiReproposalSource
        : undefined,
    postNaiteiStage:
      raw.postNaiteiStage === 'docs_prep' ||
      raw.postNaiteiStage === 'visa_pending' ||
      raw.postNaiteiStage === 'visa_approved'
        ? raw.postNaiteiStage
        : undefined,
    _isSchool: isSchool,
  };
};

export interface MigratedLegacyDataResult {
  candidates: Candidate[];
  schoolStudents: Candidate[];
  kyujins: KyujinCompany[];
  ptPartners: PtPartner[];
  resignations: Array<Partial<ResignationRecord> & Record<string, unknown>>;
  hasCandidatesSection: boolean;
  hasStudentsSection: boolean;
  hasKyujinsSection: boolean;
  hasPtSection: boolean;
  hasResignationsSection: boolean;
  recognizedKeys: string[];
  warnings: string[];
}

const isRecordObject = (v: unknown): v is Record<string, unknown> =>
  Boolean(v) && typeof v === 'object' && !Array.isArray(v);

const pickFirstArrayField = (
  obj: Record<string, unknown>,
  keys: string[]
): { key: string; arr: unknown[] } | null => {
  for (const key of keys) {
    if (Array.isArray(obj[key])) {
      return { key, arr: obj[key] as unknown[] };
    }
  }
  return null;
};

const looksLikeKyujinArray = (arr: unknown[]): boolean => {
  const sample = arr.find((item) => isRecordObject(item)) as Record<string, unknown> | undefined;
  if (!sample) return false;
  const hasKyujinSignal = Boolean(
    sample.companyName ||
      sample.company_name ||
      Array.isArray(sample.areaBreakdown) ||
      Array.isArray(sample.area_breakdown) ||
      sample.jobCode ||
      sample.job_code ||
      sample.hourlyWage ||
      sample.hourly_wage
  );
  const hasCandidateSignal = Boolean(
    sample.fbName ||
      sample.fb_name ||
      sample.progressStatus ||
      sample.progress_status ||
      sample.jlpt ||
      sample.visaStatus ||
      sample.visa_status
  );
  return hasKyujinSignal && !hasCandidateSignal;
};

export const migrateLegacyData = (rawData: unknown): MigratedLegacyDataResult => {
  if (rawData === null || rawData === undefined) {
    throw new Error('File backup rỗng (null/undefined), không có dữ liệu để khôi phục.');
  }

  // Direct array backup (legacy export containing only candidates/users or kyujins)
  if (Array.isArray(rawData)) {
    const validObjects = rawData.filter((item) => isRecordObject(item));
    if (looksLikeKyujinArray(validObjects)) {
      return {
        candidates: [],
        schoolStudents: [],
        kyujins: deduplicateAndNormalizeKyujins(validObjects.map((item) => normalizeKyujinItem(item))),
        ptPartners: [],
        resignations: [],
        hasCandidatesSection: false,
        hasStudentsSection: false,
        hasKyujinsSection: true,
        hasPtSection: false,
        hasResignationsSection: false,
        recognizedKeys: ['rootArray(kyujins)'],
        warnings: [],
      };
    }

    const regularCandidates: Candidate[] = [];
    const schoolStudents: Candidate[] = [];
    validObjects.forEach((rawItem) => {
      const migrated = migrateCandidateRecord(rawItem);
      if (migrated.channel === 'school' || migrated.schoolName) {
        schoolStudents.push({ ...migrated, channel: 'school', _isSchool: true });
      } else {
        regularCandidates.push({ ...migrated, _isSchool: false });
      }
    });

    return {
      candidates: regularCandidates,
      schoolStudents,
      kyujins: [],
      ptPartners: [],
      resignations: [],
      hasCandidatesSection: true,
      hasStudentsSection: schoolStudents.length > 0,
      hasKyujinsSection: false,
      hasPtSection: false,
      hasResignationsSection: false,
      recognizedKeys: ['rootArray(candidates)'],
      warnings:
        validObjects.length < rawData.length
          ? [`Đã bỏ qua ${rawData.length - validObjects.length} dòng bị rỗng/null trong mảng gốc.`]
          : [],
    };
  }

  if (!isRecordObject(rawData)) {
    throw new Error(
      `Định dạng JSON không hợp lệ (nhận được kiểu "${typeof rawData}", cần Object hoặc Array).`
    );
  }

  // Unwrap nested { data: {...} } / { payload: {...} } / { backup: {...} } if top level doesn't have CRM arrays
  let rootObj: Record<string, unknown> = rawData;
  const candidateKeys = ['candidates', 'users', 'applicants', 'members', 'candidateList', 'candidate_list'];
  const studentKeys = ['schoolStudents', 'students', 'school_students', 'ryugakusei'];
  const kyujinKeys = ['kyujins', 'jobs', 'companies', 'kyujinList', 'kyujin_list', 'kyujin'];
  const ptKeys = ['ptPartners', 'partners', 'ptList', 'pt_partners', 'pt'];
  const resignationKeys = [
    'resignations',
    'resignationList',
    'resignation_list',
    'resignationsList',
    'taishokusha',
  ];

  const allKnownSectionKeys = [
    ...candidateKeys,
    ...studentKeys,
    ...kyujinKeys,
    ...ptKeys,
    ...resignationKeys,
  ];

  const hasTopLevelMatch = allKnownSectionKeys.some((k) => Array.isArray(rootObj[k]));
  if (!hasTopLevelMatch) {
    for (const wrapperKey of [
      'data',
      'payload',
      'backup',
      'backupData',
      'crmData',
      'snapshot',
      'state',
      'crm',
      'result',
    ]) {
      const inner = rootObj[wrapperKey];
      if (isRecordObject(inner) && allKnownSectionKeys.some((k) => Array.isArray(inner[k]))) {
        rootObj = inner;
        break;
      }
      if (Array.isArray(inner)) {
        return migrateLegacyData(inner);
      }
    }
  }

  const foundCandidates = pickFirstArrayField(rootObj, candidateKeys);
  const foundStudents = pickFirstArrayField(rootObj, studentKeys);
  const foundKyujins = pickFirstArrayField(rootObj, kyujinKeys);
  const foundPt = pickFirstArrayField(rootObj, ptKeys);
  const foundResignations = pickFirstArrayField(rootObj, resignationKeys);

  const recognizedKeys = [
    foundCandidates?.key,
    foundStudents?.key,
    foundKyujins?.key,
    foundPt?.key,
    foundResignations?.key,
  ].filter(Boolean) as string[];

  if (recognizedKeys.length === 0) {
    const existingKeys = Object.keys(rawData).slice(0, 10).join(', ') || '(trống)';
    throw new Error(
      `Không nhận diện được cấu trúc backup CRM hợp lệ. Các key tìm thấy trong file: [${existingKeys}]. Cần có ít nhất một mảng như candidates/users, schoolStudents/students, kyujins/jobs/companies, ptPartners hoặc resignations.`
    );
  }

  const warnings: string[] = [];
  const separatedStudents: Candidate[] = [];
  const regularCandidates: Candidate[] = [];

  if (foundStudents) {
    const validStudents = foundStudents.arr.filter((item) => isRecordObject(item));
    if (validStudents.length < foundStudents.arr.length) {
      warnings.push(
        `Đã bỏ qua ${foundStudents.arr.length - validStudents.length} bản ghi du học sinh null/lỗi.`
      );
    }
    validStudents.forEach((rawStudent) => {
      const migrated = migrateCandidateRecord(rawStudent);
      separatedStudents.push({ ...migrated, channel: 'school', _isSchool: true });
    });
  }

  if (foundCandidates) {
    const validCands = foundCandidates.arr.filter((item) => isRecordObject(item));
    if (validCands.length < foundCandidates.arr.length) {
      warnings.push(
        `Đã bỏ qua ${foundCandidates.arr.length - validCands.length} bản ghi ứng viên null/lỗi.`
      );
    }
    validCands.forEach((rawItem) => {
      const migrated = migrateCandidateRecord(rawItem);
      if (migrated.channel === 'school' || migrated.schoolName) {
        separatedStudents.push({ ...migrated, channel: 'school', _isSchool: true });
      } else {
        regularCandidates.push({ ...migrated, _isSchool: false });
      }
    });
  }

  const normalizedKyujinsRaw: KyujinCompany[] = foundKyujins
    ? foundKyujins.arr
        .filter((item) => isRecordObject(item))
        .map((item) => normalizeKyujinItem(item))
    : [];
  const normalizedKyujins: KyujinCompany[] = deduplicateAndNormalizeKyujins(normalizedKyujinsRaw);

  if (foundKyujins && normalizedKyujinsRaw.length < foundKyujins.arr.length) {
    warnings.push(
      `Đã bỏ qua ${foundKyujins.arr.length - normalizedKyujinsRaw.length} bản ghi tin tuyển dụng null/lỗi.`
    );
  }

  const normalizedPt: PtPartner[] = foundPt
    ? (foundPt.arr.filter((item) => isRecordObject(item)) as unknown as PtPartner[])
    : [];

  const normalizedResignations: Array<Partial<ResignationRecord> & Record<string, unknown>> =
    foundResignations
      ? foundResignations.arr
          .filter((item) => isRecordObject(item))
          .map((item, idx) => {
            const rec = item as Record<string, unknown>;
            return {
              ...rec,
              id: cleanLegacyStr(rec.id) || `res_mig_${Date.now()}_${idx}`,
              name: cleanLegacyStr(rec.name ?? rec.fullName ?? rec.full_name),
              fbName: cleanLegacyStr(rec.fbName ?? rec.fb_name),
              nationality: cleanLegacyStr(rec.nationality ?? rec.kokuseki),
              previousCompany: cleanLegacyStr(
                rec.previousCompany ?? rec.previous_company ?? rec.company ?? rec.company_name
              ),
              resignationDate: cleanLegacyStr(
                rec.resignationDate ?? rec.resignation_date ?? rec.taishokubi
              ),
              paperworkDeadline: cleanLegacyStr(
                rec.paperworkDeadline ?? rec.paperwork_deadline ?? rec.deadline
              ),
              handoverNote: cleanLegacyStr(
                rec.handoverNote ?? rec.handover_note ?? rec.memo ?? rec.notes
              ),
              paperworkStatus: cleanLegacyStr(
                rec.paperworkStatus ?? rec.paperwork_status ?? rec.status
              ),
            };
          })
      : [];

  return {
    candidates: regularCandidates,
    schoolStudents: separatedStudents,
    kyujins: normalizedKyujins,
    ptPartners: normalizedPt,
    resignations: normalizedResignations,
    hasCandidatesSection: Boolean(foundCandidates),
    hasStudentsSection: Boolean(foundStudents) || separatedStudents.length > 0,
    hasKyujinsSection: Boolean(foundKyujins),
    hasPtSection: Boolean(foundPt),
    hasResignationsSection: Boolean(foundResignations),
    recognizedKeys,
    warnings,
  };
};

export const parseBackupCsvToCandidates = (csvText: string): Candidate[] => {
  const cleanText = String(csvText || '').replace(/^\uFEFF/, '');
  if (!cleanText.trim()) return [];
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < cleanText.length; i++) {
    const ch = cleanText[i];
    const next = cleanText[i + 1];
    if (inQuotes) {
      if (ch === '"' && next === '"') {
        field += '"';
        i += 1;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\r' && next === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i += 1;
    } else if (ch === '\n' || ch === '\r') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  if (rows.length < 2) return [];

  const headerMap: Record<string, string> = {
    id: 'id',
    name: 'name',
    fullname: 'name',
    氏名: 'name',
    họtên: 'name',
    fbname: 'fbName',
    fb名: 'fbName',
    fbアカウント名: 'fbName',
    fbprofileurl: 'fbProfileUrl',
    fbsenderid: 'fbSenderId',
    channel: 'channel',
    チャネル: 'channel',
    schoolname: 'schoolName',
    学校名: 'schoolName',
    graduationdate: 'graduationDate',
    nationality: 'nationality',
    国籍: 'nationality',
    quốctịch: 'nationality',
    gender: 'gender',
    性別: 'gender',
    age: 'age',
    年齢: 'age',
    birthdate: 'birthDate',
    生年月日: 'birthDate',
    jlpt: 'jlpt',
    日本語: 'jlpt',
    日本語レベル: 'jlpt',
    desiredindustry: 'desiredIndustry',
    希望分野: 'desiredIndustry',
    ngànhnghề: 'desiredIndustry',
    desiredarea: 'desiredArea',
    希望勤務エリア: 'desiredArea',
    希望勤務地: 'desiredArea',
    visastatus: 'visaStatus',
    在留資格: 'visaStatus',
    visaexpiry: 'visaExpiry',
    在留期限: 'visaExpiry',
    passedexam: 'passedExam',
    合格済み試験: 'passedExam',
    japanexperience: 'japanExperience',
    conversiongoal: 'conversionGoal',
    salaryexpectation: 'salaryExpectation',
    negotiationlog: 'negotiationLog',
    startdate: 'startDate',
    phone: 'phone',
    電話番号: 'phone',
    email: 'email',
    address: 'address',
    progressstatus: 'progressStatus',
    進捗ステータス: 'progressStatus',
    ステータス: 'progressStatus',
    trạngthái: 'progressStatus',
    proposedcompany: 'proposedCompany',
    提案先企業: 'proposedCompany',
    côngtyđềxuất: 'proposedCompany',
    naiteicompany: 'naiteiCompany',
    内定先企業: 'naiteiCompany',
    expectedjoindate: 'expectedJoinDate',
    入社予定日: 'expectedJoinDate',
    visasubmissiondeadline: 'visaSubmissionDeadline',
    ビザ書類期限: 'visaSubmissionDeadline',
    mendandate: 'mendanDate',
    面談日: 'mendanDate',
    interviewdate: 'interviewDate',
    面接日: 'interviewDate',
    lastcontactdate: 'lastContactDate',
    最終連絡日: 'lastContactDate',
    declinereason: 'declineReason',
    辞退理由: 'declineReason',
    memo: 'memo',
    メモ: 'memo',
    ghichú: 'memo',
  };

  const headers = rows[0].map((h) => {
    const norm = String(h || '')
      .trim()
      .toLowerCase()
      .replace(/[\s_\-\/()（）]+/g, '');
    return headerMap[norm] || String(h || '').trim();
  });

  return rows
    .slice(1)
    .filter((r) => r.some((cell) => String(cell || '').trim().length > 0))
    .map((r, idx) => {
      const obj: Record<string, string> = {};
      headers.forEach((key, colIdx) => {
        if (key) {
          obj[key] = cleanLegacyStr(r[colIdx]);
        }
      });
      if (!obj.id) {
        obj.id = `cand_csv_${Date.now()}_${idx}`;
      }
      return migrateCandidateRecord(obj);
    });
};

export const isActualProposedRecord = (person: Partial<Candidate> = {}): boolean => {
  const st = cleanLegacyStr(person.progressStatus);
  if (
    st === '相談終了・未推薦（相談段階見送り）' ||
    st === '面談済・提案不可（条件不一致・終了）'
  ) {
    return false;
  }
  if (!hasSpecificProposedCompany(person)) {
    return false;
  }
  if (
    [
      '企業提案中',
      '1次面接予定',
      '書類選考中',
      '2次面接予定',
      '面接調整中',
      '結果待ち',
      '内定',
      '内定承諾',
      '入社手続き中',
      '入社済み',
      '入社済み（他部署引継ぎ完了）',
      '他社内定・支援終了',
      'アカウント紛失・連絡不可',
      '辞退・終了（連絡不通）',
      '内定辞退',
      '選考中辞退',
      '不合格',
    ].includes(st)
  ) {
    return true;
  }
  if (st === '辞退・終了' && Boolean(extractDeclineReason(person))) {
    return true;
  }
  return false;
};

export const extractDeclineReason = (person: Partial<Candidate> = {}): string => {
  const st = String(person.progressStatus || '').trim();
  const memo = String(person.memo || '').trim();
  const direct = String(person.declineReason || '').trim();
  if (direct) return direct;

  const isDeclined = st.includes('辞退') || /辞退|キャンセル|不参加|見送り|他社決定/.test(memo);
  if (!isDeclined) return '';

  const lines = memo
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  for (let i = lines.length - 1; i >= 0; i--) {
    const line = lines[i];
    const explicitMatch = line.match(/(?:辞退理由|理由|キャンセル理由)[：:\s]*(.+)/);
    if (explicitMatch && explicitMatch[1]) {
      return explicitMatch[1].trim();
    }
    if (/辞退|キャンセル|他社|見送り|条件合わず|連絡途絶|帰国/.test(line)) {
      return line.replace(/^\[[^\]]+\]\s*/, '').trim();
    }
  }
  return st.includes('辞退') ? 'ステータス：辞退・終了（詳細メモ未記入）' : '';
};

export const getVisaExpiryBadgeMeta = (
  visaExpiry = '',
  lang: 'vi' | 'jp' = 'vi'
): {
  isUrgent: boolean;
  isExpired: boolean;
  daysLeft: number;
  label: string;
} => {
  const ts = parseFlexibleDateToTimestamp(visaExpiry, 2026);
  if (!ts) return { isUrgent: false, isExpired: false, daysLeft: 9999, label: '' };
  const now = new Date();
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  const daysLeft = Math.round((ts - todayStart) / 86400000);
  if (daysLeft > 90) {
    return { isUrgent: false, isExpired: false, daysLeft, label: '' };
  }
  const isExpired = daysLeft < 0;
  const absDays = Math.abs(daysLeft);
  const label = isExpired
    ? lang === 'jp'
      ? `🪪 在留期限超過${absDays}日`
      : `🪪 Thẻ quá hạn ${absDays} ngày`
    : lang === 'jp'
    ? `🪪 在留期限残り${daysLeft}日`
    : `🪪 Hạn thẻ còn ${daysLeft} ngày`;
  return { isUrgent: true, isExpired, daysLeft, label };
};

export const getUrgentFollowUpReason = (
  person: Partial<Candidate> = {},
  lang: 'vi' | 'jp' = 'vi'
): string => {
  const st = String(person.progressStatus || '').trim();
  const CLOSED_OR_PAUSED_STATUSES = [
    '内定',
    '内定承諾',
    '入社手続き中',
    '入社済み',
    '他社内定・支援終了',
    '保留・連絡待ち',
    '保留・連絡待ち（資格取得後再開）',
    '連絡不要・本人連絡待ち',
    'アカウント紛失・連絡不可',
    '辞退・終了（連絡不通）',
    '辞退・終了',
    '内定辞退',
    '選考中辞退',
  ];
  if (CLOSED_OR_PAUSED_STATUSES.includes(st)) {
    return '';
  }

  const now = new Date();
  const todayIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(
    now.getDate()
  ).padStart(2, '0')}`;
  if (String(person.lastContactDate || '').trim() === todayIso) {
    return '';
  }

  // Open-search candidates follow a 10-day gentle check-in cycle (no daily red alerts)
  if (st === 'オーダー開拓中（希望条件マッチ待ち）') {
    const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    const lastTs = parseFlexibleDateToTimestamp(person.lastContactDate, 2026);
    if (!lastTs) return '';
    const daysSince = Math.floor((todayStart - lastTs) / 86400000);
    if (daysSince >= 10) {
      return lang === 'jp'
        ? `🔍 開拓${daysSince}日経過・近況フォロー`
        : `🔍 Khai thác ${daysSince} ngày · Hỏi thăm tiến độ`;
    }
    return '';
  }

  if (isStale7DayProposal(person, todayIso)) {
    return lang === 'jp' ? '⏰ 7日経過・要確認' : '⏰ Quá 7 ngày chưa phản hồi';
  }

  const visaMeta = getVisaExpiryBadgeMeta(person.visaExpiry, lang);
  if (visaMeta.isUrgent) {
    return visaMeta.label;
  }

  if (['面談調整中', '面接調整中', 'ヒアリング中'].includes(st)) {
    return lang === 'jp' ? `ステータス：${st}` : `Trạng thái: ${st}`;
  }
  const mendan = extractNormalizedMendanInfo(person);
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  if (mendan.timestamp > 0) {
    const diffDays = Math.round((mendan.timestamp - todayStart) / 86400000);
    if (diffDays >= 0 && diffDays <= 3) {
      return lang === 'jp'
        ? `面談/PV直前（${mendan.dateLabel}）`
        : `Sắp Mendan/PV (${mendan.dateLabel})`;
    }
    if (diffDays < 0) {
      return lang === 'jp'
        ? `予定経過・要状況確認（${mendan.dateLabel}）`
        : `Đã qua lịch hẹn (${mendan.dateLabel})`;
    }
  }
  const lastTs = parseFlexibleDateToTimestamp(person.lastContactDate, 2026);
  if (!lastTs) return lang === 'jp' ? '最終連絡日未記録' : 'Chưa ghi ngày liên hệ cuối';
  const daysSince = Math.floor((todayStart - lastTs) / 86400000);
  if (daysSince >= 7) {
    return lang === 'jp' ? `${daysSince}日間連絡なし` : `${daysSince} ngày chưa liên hệ`;
  }
  return '';
};

const jlptRank = (lvl = ''): number => {
  const s = String(lvl || '').trim().toUpperCase();
  if (!s || s === '要確認' || s === '不明') return -1;
  if (s.includes('N1')) return 5;
  if (s.includes('N2')) return 4;
  if (s.includes('N3')) return 3;
  if (s.includes('N4')) return 2;
  if (s.includes('N5') || s.includes('日常') || s.includes('初級')) return 1;
  if (s.includes('JFT')) return 2;
  if (s.includes('不問')) return 0;
  return -1;
};

interface PrefecturePattern {
  rx: RegExp;
  label: string;
  shortLabel: string;
  keys: string[];
}

const PREFECTURE_PATTERNS: PrefecturePattern[] = [
  {
    rx: /\btokyo\b|東京都|都内|(?:^|[^京都])東京|23区|新宿区|渋谷区|杉並区|立川市|足立区|八王子市|世田谷区|品川区|大田区|中野区|練馬区|板橋区|豊島区|港区|中央区|千代田区/i,
    label: '東京都（Tokyo）',
    shortLabel: '東京都',
    keys: ['東京都', '東京', '都内', 'tokyo'],
  },
  {
    rx: /\bkyoto\b|京都府|(?:^|[^東])京都/i,
    label: '京都府（Kyoto）',
    shortLabel: '京都府',
    keys: ['京都府', 'kyoto'],
  },
  { rx: /\bosaka\b|大阪府|大阪/i, label: '大阪府（Osaka）', shortLabel: '大阪府', keys: ['大阪', 'osaka'] },
  { rx: /\bhyogo\b|\bkobe\b|兵庫県|神戸/i, label: '兵庫県（Hyogo）', shortLabel: '兵庫県', keys: ['兵庫', '神戸', 'hyogo', 'kobe'] },
  { rx: /\bnara\b|奈良県|奈良/i, label: '奈良県（Nara）', shortLabel: '奈良県', keys: ['奈良', 'nara'] },
  { rx: /\bshiga\b|滋賀県|滋賀/i, label: '滋賀県（Shiga）', shortLabel: '滋賀県', keys: ['滋賀', 'shiga'] },
  { rx: /\bwakayama\b|和歌山県|和歌山/i, label: '和歌山県（Wakayama）', shortLabel: '和歌山県', keys: ['和歌山', 'wakayama'] },
  { rx: /\baichi\b|\bnagoya\b|愛知県|名古屋/i, label: '愛知県（Aichi）', shortLabel: '愛知県', keys: ['愛知', '名古屋', 'aichi', 'nagoya'] },
  { rx: /\bshizuoka\b|静岡県|静岡/i, label: '静岡県（Shizuoka）', shortLabel: '静岡県', keys: ['静岡', 'shizuoka'] },
  { rx: /\bfukuoka\b|福岡県|福岡/i, label: '福岡県（Fukuoka）', shortLabel: '福岡県', keys: ['福岡', 'fukuoka'] },
  { rx: /\bokinawa\b|沖縄県|沖縄/i, label: '沖縄県（Okinawa）', shortLabel: '沖縄県', keys: ['沖縄', 'okinawa'] },
  { rx: /\bhokkaido\b|\bsapporo\b|北海道|札幌/i, label: '北海道（Hokkaido）', shortLabel: '北海道', keys: ['北海道', '札幌', 'hokkaido', 'sapporo'] },
  { rx: /\bmiyagi\b|\bsendai\b|宮城県|仙台/i, label: '宮城県（Miyagi）', shortLabel: '宮城県', keys: ['宮城', '仙台', 'miyagi', 'sendai'] },
  { rx: /\bhiroshima\b|広島県|広島/i, label: '広島県（Hiroshima）', shortLabel: '広島県', keys: ['広島', 'hiroshima'] },
  { rx: /\bkanagawa\b|\byokohama\b|\bkawasaki\b|神奈川県|神奈川|横浜|川崎/i, label: '神奈川県（Kanagawa）', shortLabel: '神奈川県', keys: ['神奈川', '横浜', '川崎', 'kanagawa', 'yokohama', 'kawasaki'] },
  { rx: /\bsaitama\b|埼玉県|埼玉/i, label: '埼玉県（Saitama）', shortLabel: '埼玉県', keys: ['埼玉', 'saitama'] },
  { rx: /\bchiba\b|千葉県|千葉/i, label: '千葉県（Chiba）', shortLabel: '千葉県', keys: ['千葉', 'chiba'] },
  { rx: /\bibaraki\b|茨城県|茨城/i, label: '茨城県（Ibaraki）', shortLabel: '茨城県', keys: ['茨城', 'ibaraki'] },
  { rx: /\btochigi\b|栃木県|栃木/i, label: '栃木県（Tochigi）', shortLabel: '栃木県', keys: ['栃木', 'tochigi'] },
  { rx: /\bgunma\b|群馬県|群馬/i, label: '群馬県（Gunma）', shortLabel: '群馬県', keys: ['群馬', 'gunma'] },
  { rx: /\bnagano\b|長野県|長野/i, label: '長野県（Nagano）', shortLabel: '長野県', keys: ['長野', 'nagano'] },
  { rx: /\bgifu\b|岐阜県|岐阜/i, label: '岐阜県（Gifu）', shortLabel: '岐阜県', keys: ['岐阜', 'gifu'] },
  { rx: /\bmie\b|三重県|三重/i, label: '三重県（Mie）', shortLabel: '三重県', keys: ['三重', 'mie'] },
  { rx: /\bniigata\b|新潟県|新潟/i, label: '新潟県（Niigata）', shortLabel: '新潟県', keys: ['新潟', 'niigata'] },
  { rx: /\bokayama\b|岡山県|岡山/i, label: '岡山県（Okayama）', shortLabel: '岡山県', keys: ['岡山', 'okayama'] },
  { rx: /\bkumamoto\b|熊本県|熊本/i, label: '熊本県（Kumamoto）', shortLabel: '熊本県', keys: ['熊本', 'kumamoto'] },
  { rx: /\bkagoshima\b|鹿児島県|鹿児島/i, label: '鹿児島県（Kagoshima）', shortLabel: '鹿児島県', keys: ['鹿児島', 'kagoshima'] },
  { rx: /\baomori\b|青森県|青森/i, label: '青森県（Aomori）', shortLabel: '青森県', keys: ['青森', 'aomori'] },
  { rx: /\biwate\b|岩手県|岩手/i, label: '岩手県（Iwate）', shortLabel: '岩手県', keys: ['岩手', 'iwate'] },
  { rx: /\bakita\b|秋田県|秋田/i, label: '秋田県（Akita）', shortLabel: '秋田県', keys: ['秋田', 'akita'] },
  { rx: /\byamagata\b|山形県|山形/i, label: '山形県（Yamagata）', shortLabel: '山形県', keys: ['山形', 'yamagata'] },
  { rx: /\bfukushima\b|福島県|福島/i, label: '福島県（Fukushima）', shortLabel: '福島県', keys: ['福島', 'fukushima'] },
  { rx: /\byamanashi\b|山梨県|山梨/i, label: '山梨県（Yamanashi）', shortLabel: '山梨県', keys: ['山梨', 'yamanashi'] },
  { rx: /\btoyama\b|富山県|富山/i, label: '富山県（Toyama）', shortLabel: '富山県', keys: ['富山', 'toyama'] },
  { rx: /\bishikawa\b|石川県|石川/i, label: '石川県（Ishikawa）', shortLabel: '石川県', keys: ['石川', 'ishikawa'] },
  { rx: /\bfukui\b|福井県|福井/i, label: '福井県（Fukui）', shortLabel: '福井県', keys: ['福井', 'fukui'] },
  { rx: /\btottori\b|鳥取県|鳥取/i, label: '鳥取県（Tottori）', shortLabel: '鳥取県', keys: ['鳥取', 'tottori'] },
  { rx: /\bshimane\b|島根県|島根/i, label: '島根県（Shimane）', shortLabel: '島根県', keys: ['島根', 'shimane'] },
  { rx: /\byamaguchi\b|山口県|山口/i, label: '山口県（Yamaguchi）', shortLabel: '山口県', keys: ['山口', 'yamaguchi'] },
  { rx: /\btokushima\b|徳島県|徳島/i, label: '徳島県（Tokushima）', shortLabel: '徳島県', keys: ['徳島', 'tokushima'] },
  { rx: /\bkagawa\b|香川県|香川/i, label: '香川県（Kagawa）', shortLabel: '香川県', keys: ['香川', 'kagawa'] },
  { rx: /\behime\b|愛媛県|愛媛/i, label: '愛媛県（Ehime）', shortLabel: '愛媛県', keys: ['愛媛', 'ehime'] },
  { rx: /\bkochi\b|高知県|高知/i, label: '高知県（Kochi）', shortLabel: '高知県', keys: ['高知', 'kochi'] },
  { rx: /\bsaga\b|佐賀県|佐賀/i, label: '佐賀県（Saga）', shortLabel: '佐賀県', keys: ['佐賀', 'saga'] },
  { rx: /\bnagasaki\b|長崎県|長崎/i, label: '長崎県（Nagasaki）', shortLabel: '長崎県', keys: ['長崎', 'nagasaki'] },
  { rx: /\boita\b|大分県|大分/i, label: '大分県（Oita）', shortLabel: '大分県', keys: ['大分', 'oita'] },
  { rx: /\bmiyazaki\b|宮崎県|宮崎/i, label: '宮崎県（Miyazaki）', shortLabel: '宮崎県', keys: ['宮崎', 'miyazaki'] },
];

const REGION_PREFECTURE_GROUPS: Array<{ rx: RegExp; prefectures: string[] }> = [
  {
    rx: /kanto|関東/i,
    prefectures: ['東京都', '神奈川県', '埼玉県', '千葉県', '茨城県', '栃木県', '群馬県'],
  },
  {
    rx: /kansai|kinki|関西|近畿/i,
    prefectures: ['大阪府', '京都府', '兵庫県', '奈良県', '滋賀県', '和歌山県'],
  },
  {
    rx: /tokai|chubu|東海|中部/i,
    prefectures: ['愛知県', '静岡県', '岐阜県', '三重県', '長野県'],
  },
  {
    rx: /kyushu|九州/i,
    prefectures: ['福岡県', '熊本県', '鹿児島県', '佐賀県', '長崎県', '大分県', '宮崎県'],
  },
  {
    rx: /tohoku|東北/i,
    prefectures: ['宮城県', '福島県', '青森県', '岩手県', '秋田県', '山形県'],
  },
];

const doesTextMatchPrefecture = (text: string, pref: PrefecturePattern): boolean =>
  pref.rx.test(String(text || ''));

export const extractAllAreaTokens = (
  rawArea = ''
): Array<{ label: string; shortLabel: string; keys: string[]; rx: RegExp }> => {
  const s = String(rawArea || '').trim();
  if (!s) return [];
  const matched: Array<{ label: string; shortLabel: string; keys: string[]; rx: RegExp }> = [];
  for (const pref of PREFECTURE_PATTERNS) {
    if (doesTextMatchPrefecture(s, pref)) {
      matched.push({
        label: pref.label,
        shortLabel: pref.shortLabel,
        keys: pref.keys,
        rx: pref.rx,
      });
    }
  }
  return matched;
};

export const doesAreaMatchFilter = (itemArea = '', filterText = ''): boolean => {
  const f = String(filterText || '').trim().toLowerCase();
  if (!f) return true;
  const targetRaw = String(itemArea || '');
  const target = targetRaw.toLowerCase();
  if (!target) return false;

  const filterPrefs = extractAllAreaTokens(f);
  if (filterPrefs.length > 0) {
    return filterPrefs.some((fp) => fp.rx.test(targetRaw));
  }

  for (const reg of REGION_PREFECTURE_GROUPS) {
    if (reg.rx.test(f)) {
      const targetPrefs = extractAllAreaTokens(targetRaw);
      if (targetPrefs.some((tp) => reg.prefectures.includes(tp.shortLabel))) {
        return true;
      }
    }
  }

  return target.includes(f);
};

export const textMentionsKaigoFukushishiLicense = (raw = ''): boolean => {
  const s = String(raw || '').trim();
  if (!s) return false;
  // Strip prep course "介護福祉士実務者研修" and explicit negative/future phrases before testing
  const stripped = s
    .replace(/介護福祉士\s*実務者研修(?:\s*修了|\s*受講中?)?/gi, ' ')
    .replace(/介護福祉士\s*(?:実務者|初任者)/gi, ' ')
    .replace(/介護福祉士\s*(?:なし|無|未取得|受験予定|目指|目標|勉強中|見込|希望)/gi, ' ');
  return /介護福祉士|kaigo\s*fukushishi|chứng\s*chỉ\s*quốc\s*gia\s*(?:kaigo|điều\s*dưỡng|hộ\s*lý)|bằng\s*quốc\s*gia\s*kaigo/i.test(
    stripped
  );
};

export const normalizeCandidateVisaStatus = (raw = ''): string => {
  const s = String(raw || '')
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/[Ａ-Ｚａ-ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .trim();
  if (!s || /^[-－ー]+$/.test(s)) return '';
  if (/技術[・･\s]*人文|国際業務|技人国|kỹ\s*sư.*(?:nhân\s*văn|phiên\s*dịch)|nhân\s*văn.*kỹ\s*sư/i.test(s)) {
    return '技術・人文知識・国際業務（技人国）';
  }
  if (
    /介護\s*[（(]\s*介護福祉士\s*[)）]|在留資格\s*[：:\s]*介護\b|ビザ\s*[：:\s]*介護\b|^介護(?:ビザ)?$|^介護福祉士$/i.test(
      s
    ) ||
    (/介護福祉士/.test(s) && !/特定技能|技能実習|留学|特定活動|実務者研修/.test(s))
  ) {
    return '介護（介護福祉士）';
  }
  if (/特定技能\s*2\s*号|tokutei\s*2/i.test(s)) return '特定技能2号';
  if (/特定技能|tokutei(?:\s*ginou)?/i.test(s) && !/特定活動|tokutei\s*katsudou/i.test(s)) {
    if (/残り約/.test(s)) return s;
    return '特定技能1号';
  }
  if (/特定活動|tokutei\s*katsudou/i.test(s)) return '特定活動';
  if (/技能実習|thực\s*tập\s*sinh|\btts\b/i.test(s)) return '技能実習';
  if (/留学|du\s*học(?:\s*sinh)?|\bdhs\b/i.test(s)) return '留学';
  if (/家族滞在|gia\s*đình|phụ\s*thuộc/i.test(s)) return '家族滞在';
  if (/永住|定住|配偶者|định\s*trú|vĩnh\s*trú/i.test(s)) {
    return '永住者・定住者・配偶者';
  }
  return s;
};

export const hasCandidateKaigoFukushishi = (cand: Partial<Candidate> = {}): boolean => {
  const visaNorm = normalizeCandidateVisaStatus(cand.visaStatus || '');
  if (visaNorm === '介護（介護福祉士）') return true;
  if (/在留資格\s*[：:\s]*介護\b/i.test(String(cand.visaStatus || ''))) return true;
  return textMentionsKaigoFukushishiLicense(cand.passedExam || '');
};

export const isCandidateGijinkoku = (cand: Partial<Candidate> = {}): boolean =>
  normalizeCandidateVisaStatus(cand.visaStatus || '') === '技術・人文知識・国際業務（技人国）';

export const normalizeKyujinTargetVisaOption = (raw = ''): string => {
  const s = String(raw || '').replace(/\s+/g, ' ').trim();
  if (!s) return '';
  if (/^(?:不問|要確認|未設定|未定|なし|none|-|ー)$/i.test(s)) return '';
  if (/技術[・･\s]*人文|国際業務|技人国/i.test(s)) return '技術・人文知識・国際業務（技人国）';
  if (/介護\s*[（(]\s*介護福祉士\s*[)）]|介護福祉士|在留資格\s*[：:\s]*介護|^介護$/i.test(s)) {
    return '介護（介護福祉士）';
  }
  if (/特定活動|tokutei\s*katsudou/i.test(s)) return '特定活動';
  if (/永住/i.test(s)) return '永住者';
  if (/定住/i.test(s)) return '定住者';
  if (/留学|資格外活動/i.test(s)) return '留学（資格外活動）';
  if (/家族滞在/i.test(s)) return '家族滞在';
  if (/特定技能\s*2\s*号|tokutei(?:\s*ginou)?\s*2/i.test(s)) return '特定技能2号';
  if (/特定技能|tokutei(?:\s*ginou|\s*1)?/i.test(s)) return '特定技能1号';
  return s;
};

export const resolveKyujinSlotAcceptedVisas = (
  comp?: Partial<KyujinCompany>,
  slot?: Partial<KyujinSlot>
): string[] => {
  const explicitArray = Array.isArray(slot?.acceptedVisas) && slot.acceptedVisas.length > 0
    ? slot.acceptedVisas
    : Array.isArray(comp?.acceptedVisas) && comp.acceptedVisas.length > 0
    ? comp.acceptedVisas
    : null;
  if (explicitArray) {
    const mapped = Array.from(
      new Set(explicitArray.map((v) => normalizeKyujinTargetVisaOption(v)).filter(Boolean))
    );
    if (mapped.length > 0) {
      const builtinSet = new Set<string>(KYUJIN_TARGET_VISA_OPTIONS);
      const orderedBuiltins = KYUJIN_TARGET_VISA_OPTIONS.filter((o) => mapped.includes(o));
      const customVisas = mapped.filter((v) => !builtinSet.has(v));
      return [...orderedBuiltins, ...customVisas];
    }
  }

  const explicitTarget = [slot?.targetVisa, comp?.targetVisa].filter(Boolean).join(' ');
  const detected = new Set<string>();
  const scanTargetText = (txt: string, strictExplicit = false) => {
    if (!txt) return;
    if (/特定技能\s*2\s*号|特定技能\s*[1１][・･、,\s\/／]*[2２]\s*号|tokutei(?:\s*ginou)?\s*2/i.test(txt)) {
      detected.add('特定技能2号');
    }
    const withoutTokutei2 = txt.replace(/特定技能\s*2\s*号|tokutei(?:\s*ginou)?\s*2/gi, ' ');
    if (/特定技能|tokutei(?:\s*ginou|\s*1)/i.test(withoutTokutei2)) {
      detected.add('特定技能1号');
    }
    if (/技術[・･\s]*人文|国際業務|技人国/i.test(txt)) {
      detected.add('技術・人文知識・国際業務（技人国）');
    }
    const strippedCourse = txt.replace(/介護福祉士\s*実務者研修(?:\s*修了|\s*受講中?)?/gi, ' ');
    if (
      /介護\s*[（(]\s*介護福祉士\s*[)）]|在留資格\s*[：:\s]*介護|ビザ\s*[：:\s]*介護|介護福祉士(?:資格)?(?:必須|限定|のみ|優遇|保有|採用|歓迎)?/i.test(
        strippedCourse
      )
    ) {
      detected.add('介護（介護福祉士）');
    }
    const positiveOnly = txt.replace(
      /(?:永住者?|定住者?|特定活動|留学(?:生)?|資格外活動|家族滞在)\s*(?:NG|不可|対象外|除く)/gi,
      ' '
    );
    if (strictExplicit ? /永住/i.test(positiveOnly) : /永住者|永住ビザ/i.test(positiveOnly)) {
      detected.add('永住者');
    }
    if (strictExplicit ? /定住/i.test(positiveOnly) : /定住者|定住ビザ/i.test(positiveOnly)) {
      detected.add('定住者');
    }
    if (/特定活動|tokutei\s*katsudou/i.test(positiveOnly)) {
      detected.add('特定活動');
    }
    if (
      strictExplicit
        ? /留学|資格外活動/i.test(positiveOnly)
        : /資格外活動|留学(?:生)?(?:可|OK|歓迎|募集|対象|アルバイト|バイト)/i.test(positiveOnly)
    ) {
      detected.add('留学（資格外活動）');
    }
    if (
      strictExplicit
        ? /家族滞在/i.test(positiveOnly)
        : /家族滞在(?:ビザ)?(?:可|OK|歓迎|募集|対象|資格外)?/i.test(positiveOnly) &&
          !/家族滞在/.test(txt.match(/家族帯同[^\n。]{0,12}/)?.[0] || '')
    ) {
      detected.add('家族滞在');
    }
  };

  if (explicitTarget.trim()) {
    scanTargetText(explicitTarget, true);
    if (/^介護$/.test(explicitTarget.trim())) detected.add('介護（介護福祉士）');
    const builtinSet = new Set<string>(KYUJIN_TARGET_VISA_OPTIONS);
    const customTokens = explicitTarget
      .split(/\s*[/／・,、|｜]+\s*/)
      .map((tok) => normalizeKyujinTargetVisaOption(tok))
      .filter((tok) => tok && tok.length <= 32 && !builtinSet.has(tok));
    if (detected.size > 0 || customTokens.length > 0) {
      return [
        ...KYUJIN_TARGET_VISA_OPTIONS.filter((o) => detected.has(o)),
        ...Array.from(new Set(customTokens)),
      ];
    }
  }

  const empType = String(slot?.employmentType || comp?.employmentType || '');
  const combined = [
    empType,
    slot?.industry,
    comp?.industry,
    slot?.jobDescription,
    slot?.careQualification,
    slot?.experienceDetail,
    ...(slot?.requiredConditions || []),
    ...(comp?.requiredConditions || []),
  ]
    .filter(Boolean)
    .join(' ');

  if (slot?.requiresTokutei || comp?.requiresTokutei) {
    detected.add('特定技能1号');
  }
  scanTargetText(combined, false);

  if (detected.size > 0) {
    return KYUJIN_TARGET_VISA_OPTIONS.filter((o) => detected.has(o));
  }
  const isBaito = /baito|アルバイト|パート/i.test(empType);
  if (isBaito) return [];
  return ['特定技能1号'];
};

type CanonicalIndustryKey =
  | 'KAIGO'
  | 'FOOD_SERVICE'
  | 'FOOD_MFG'
  | 'TRANSPORT'
  | 'AUTO_MAINT'
  | 'ACCOMMODATION'
  | 'CONSTRUCTION'
  | 'MANUFACTURING'
  | 'CLEANING'
  | 'AGRICULTURE'
  | 'RETAIL_BAITO'
  | 'GIJINKOKU_OFFICE';

const extractCanonicalIndustryKeys = (rawIndustry = ''): CanonicalIndustryKey[] => {
  const s = String(rawIndustry || '').trim();
  if (!s || /^(?:未設定|未定|不問|要確認)$/i.test(s)) return [];

  const keys = new Set<CanonicalIndustryKey>();
  if (/介護|福祉|デイサービス|グループホーム|有料老人|特別養護|特養|老健|訪問介護|kaigo|điều\s*dưỡng|hộ\s*lý/i.test(s)) {
    keys.add('KAIGO');
  }
  if (/外食|レストラン|居酒屋|ホール|調理|キッチン|カフェ|ngoại\s*thực|nhà\s*hàng|quán\s*ăn|ẩm\s*thực/i.test(s)) {
    keys.add('FOOD_SERVICE');
  }
  if (/飲食料品|食品|弁当|惣菜|製パン|製菓|chế\s*biến\s*thực\s*phẩm|thực\s*phẩm|cơm\s*hộp|bento/i.test(s)) {
    keys.add('FOOD_MFG');
  }
  if (/自動車運送|運送|トラック|ドライバー|配送|運転|vận\s*tải|tài\s*xế|lái\s*xe|logistics/i.test(s)) {
    keys.add('TRANSPORT');
  }
  if (/自動車整備|整備士|bảo\s*dưỡng\s*ô\s*tô|sửa\s*chữa\s*ô\s*tô/i.test(s)) {
    keys.add('AUTO_MAINT');
  }
  if (/宿泊|ホテル|旅館|フロント|khách\s*sạn|lưu\s*trú/i.test(s)) {
    keys.add('ACCOMMODATION');
  }
  if (/建設|建築|土木|とび|型枠|鉄筋|内装|xây\s*dựng|giàn\s*giáo|cốp\s*pha/i.test(s)) {
    keys.add('CONSTRUCTION');
  }
  // Avoid matching generic "製造" inside "飲食料品製造業" / "食品製造"
  const strippedFoodMfg = s.replace(/飲食料品製造業?|食品製造業?/g, '');
  if (/素形材|産業機械|電気電子|機械|溶接|プレス|旋盤|cnc|cơ\s*khí|chế\s*tạo|gia\s*công\s*kim\s*loại|製造/i.test(strippedFoodMfg)) {
    keys.add('MANUFACTURING');
  }
  if (/ビルクリーニング|清掃|vệ\s*sinh\s*tòa\s*nhà|dọn\s*dẹp/i.test(s)) {
    keys.add('CLEANING');
  }
  if (/農業|耕種|畜産|nông\s*nghiệp|trồng\s*trọt|chăn\s*nuôi/i.test(s)) {
    keys.add('AGRICULTURE');
  }
  if (/コンビニ|小売|レジ|bán\s*lẻ|konbini|siêu\s*thị/i.test(s)) {
    keys.add('RETAIL_BAITO');
  }
  if (/技人国|技術[・･\s]*人文|国際業務|通訳|翻訳|事務|営業|管理|企画|it|エンジニア|kỹ\s*sư|phiên\s*dịch|văn\s*phòng|nhân\s*sự/i.test(s)) {
    keys.add('GIJINKOKU_OFFICE');
  }

  return Array.from(keys);
};

const TOKYO_23_WARDS_RX =
  /23区|新宿|渋谷|杉並|足立|世田谷|豊島|港|中央|千代田|品川|大田|中野|練馬|板橋|北|荒川|台東|墨田|江東|江戸川|葛飾|目黒|文京/;

const CANONICAL_NAT_ALIASES: Array<{ canonical: string; rx: RegExp; ngLabel: string }> = [
  { canonical: 'ベトナム', rx: /ベトナム|viet\s*nam|việt\s*nam|\bvn\b/i, ngLabel: 'ベトナム人NG' },
  { canonical: 'ネパール', rx: /ネパール|nepal/i, ngLabel: 'ネパール人NG' },
  { canonical: 'インドネシア', rx: /インドネシア|indonesia/i, ngLabel: 'インドネシア人NG' },
  { canonical: 'ミャンマー', rx: /ミャンマー|myanmar|burma/i, ngLabel: 'ミャンマー人NG' },
  { canonical: 'フィリピン', rx: /フィリピン|philippines?|filipino/i, ngLabel: 'フィリピン人NG' },
  { canonical: 'カンボジア', rx: /カンボジア|cambodia|campuchia/i, ngLabel: 'カンボジア人NG' },
  { canonical: 'マレーシア', rx: /マレーシア|malaysia/i, ngLabel: 'マレーシア人NG' },
  { canonical: '中国', rx: /中国|china|trung\s*quốc/i, ngLabel: '中国人NG' },
  { canonical: '韓国', rx: /韓国|korea/i, ngLabel: '韓国人NG' },
  { canonical: '台湾', rx: /台湾|taiwan/i, ngLabel: '台湾人NG' },
  { canonical: 'バングラデシュ', rx: /バングラ|bangladesh/i, ngLabel: 'バングラデシュ人NG' },
  { canonical: 'スリランカ', rx: /スリランカ|sri\s*lanka/i, ngLabel: 'スリランカ人NG' },
  { canonical: 'タイ', rx: /タイ人|タイ国籍|thailand|thái\s*lan/i, ngLabel: 'タイ人NG' },
  { canonical: 'インド', rx: /インド人|インド国籍|\bindia\b|ấn\s*độ/i, ngLabel: 'インド人NG' },
  { canonical: 'モンゴル', rx: /モンゴル|mongolia|mông\s*cổ/i, ngLabel: 'モンゴル人NG' },
  { canonical: 'ウズベキスタン', rx: /ウズベキスタン|uzbekistan/i, ngLabel: 'ウズベキスタン人NG' },
  { canonical: 'ラオス', rx: /ラオス|laos/i, ngLabel: 'ラオス人NG' },
];

export const normalizeCanonicalNationality = (raw = ''): string => {
  const s = String(raw || '').trim();
  if (!s) return '';
  for (const entry of CANONICAL_NAT_ALIASES) {
    if (entry.rx.test(s)) return entry.canonical;
  }
  return s.replace(/人$/, '').trim();
};

export const normalizeCanonicalGender = (raw = ''): '男性' | '女性' | '' => {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (/女|女性|female|\bnữ\b|\bnu\b/i.test(s)) return '女性';
  if (/男|男性|male|\bnam\b/i.test(s)) return '男性';
  return '';
};

export const isCandidateOverseas = (cand: Partial<Candidate> = {}): boolean => {
  const visa = String(cand.visaStatus || '').trim();
  const addr = String(cand.address || '').trim();
  const notes = `${cand.conversionGoal || ''} ${cand.memo || ''} ${cand.negotiationLog || ''}`;
  const hasDomesticJapanVisa =
    /特定技能|留学|技能実習|技術|人文|国際|定住|永住|家族滞在|特定活動|配偶者/.test(visa);
  const hasDomesticJapanAddr =
    /東京都|北海道|大阪府|京都府|.{2,3}県|区|市/.test(addr);
  if (hasDomesticJapanVisa || hasDomesticJapanAddr) return false;
  if (/海外|国外|ベトナム在住|ミャンマー在住|ネパール在住|インドネシア在住|chưa\s*sang\s*nhật|đang\s*ở\s*(?:việt\s*nam|vn|nước\s*ngoài)|từ\s*việt\s*nam/i.test(`${visa} ${addr} ${notes}`)) {
    return true;
  }
  return false;
};

export const extractNormalizedKyujinConditions = (params: {
  text?: string;
  minJlpt?: string;
  employmentType?: string;
  existingTargetNationalities?: string[];
  existingExcludedNationalities?: string[];
  existingExcludedGenders?: string[];
  existingRequiresInJapan?: boolean;
  existingRequiresTokutei?: boolean;
  existingRequiredConditions?: string[];
  existingNgConditions?: string[];
}) => {
  const text = String(params.text || '');
  const targetNats = new Set<string>(
    (params.existingTargetNationalities || [])
      .map((n) => normalizeCanonicalNationality(n))
      .filter(Boolean)
  );
  const excludedNats = new Set<string>(
    (params.existingExcludedNationalities || [])
      .map((n) => normalizeCanonicalNationality(n))
      .filter(Boolean)
  );
  const excludedGenders = new Set<string>(
    (params.existingExcludedGenders || [])
      .map((g) => normalizeCanonicalGender(g))
      .filter(Boolean)
  );
  const ngLabels = new Set<string>(
    (params.existingNgConditions || []).map((s) => String(s || '').trim()).filter(Boolean)
  );
  const reqLabels = new Set<string>(
    (params.existingRequiredConditions || []).map((s) => String(s || '').trim()).filter(Boolean)
  );

  // Detect positive nationality whitelist e.g. "ミャンマー、ベトナム、インドネシア人のみ", "国籍 | 不問 | ネパール、ミャンマー、マレーシア"
  const isFumonCheckedInSegment = (seg: string): boolean =>
    /[☑✓✔■●〇○レ\uF0FE\uF052\u00FE\u00FC]\s*不問|不問\s*[☑✓✔■●〇○レ\uF0FE\uF052\u00FE\u00FC]/.test(
      seg
    );

  const extractPositiveNatsFromSegment = (seg: string): string[] => {
    const cleanedSeg = seg
      .replace(/[^\n。()（）|｜]{1,36}(?:NG|不可|採用不可|応募不可|対象外|受け入れ不可|除く)/gi, ' ')
      .trim();
    if (!cleanedSeg) return [];
    const hits = CANONICAL_NAT_ALIASES.filter((e) => e.rx.test(cleanedSeg)).map((e) => e.canonical);
    return hits;
  };

  // Multi-nationality "...人のみ" / "...限定" anywhere in text (e.g. "ミャンマー、ベトナム、インドネシア人のみ")
  const multiOnlyRx = /([^\n。()（）|｜]{2,90})(?:人|国籍)?\s*(?:のみ|限定|専用|だけ|に限定)/g;
  let onlyMatch: RegExpExecArray | null;
  while ((onlyMatch = multiOnlyRx.exec(text)) !== null) {
    extractPositiveNatsFromSegment(onlyMatch[1]).forEach((n) => targetNats.add(n));
  }
  for (const entry of CANONICAL_NAT_ALIASES) {
    const viOnlyRx = new RegExp(
      `(?:chỉ\\s*tuyển|chỉ\\s*nhận)\\s*(?:người\\s*)?(?:${entry.rx.source})`,
      'i'
    );
    if (viOnlyRx.test(text)) {
      targetNats.add(entry.canonical);
    }
  }

  // Scan explicit 国籍 / 対象国籍 / 募集国籍 / 採用国籍 rows line-by-line (including unchecked 不問 column next to typed nationalities)
  const textLines = text.split(/\r?\n/);
  for (let li = 0; li < textLines.length; li++) {
    const line = textLines[li].trim();
    if (!line) continue;
    const natRowM = line.match(
      /(?:^|[|｜\t\s])(?:対象国籍|募集国籍|採用国籍|国籍)\s*(?:[：:|｜\t]|(?=\s|$))(.*)$/
    );
    if (!natRowM) continue;
    let payload = natRowM[1].trim();
    // Stop payload before unrelated columns on the same pipe-separated row (e.g. "| 日本語 | N4")
    payload = payload.split(/\s*[|｜]\s*(?=(?:日本語|学歴|性別|年齢|給与|資格|経験|海外|求人|備考))/)[0] || payload;
    let hits = extractPositiveNatsFromSegment(payload);
    // Peek next line when 国籍 row wrapped onto next line
    if (hits.length === 0 && li + 1 < textLines.length) {
      const nextLine = textLines[li + 1].trim();
      if (
        nextLine &&
        !/^(?:日本語|学歴|性別|年齢|給与|資格|経験|海外|求人|就業|勤務|休日|賞与|昇給|備考)/.test(
          nextLine
        )
      ) {
        const nextHits = extractPositiveNatsFromSegment(nextLine);
        if (nextHits.length > 0) {
          payload = `${payload} ${nextLine}`;
          hits = nextHits;
        }
      }
    }
    if (hits.length > 0 && !isFumonCheckedInSegment(payload)) {
      hits.forEach((n) => targetNats.add(n));
    }
  }

  // Detect NG nationalities in Japanese / Vietnamese text
  const natNgChunks: string[] = [];
  const ngClauseRx =
    /([^\n。、()（）]{1,40})\s*(?:人|国籍)?\s*(?:NG|不可|採用不可|応募不可|対象外|受け入れ不可)/gi;
  let m: RegExpExecArray | null;
  while ((m = ngClauseRx.exec(text)) !== null) {
    natNgChunks.push(m[1]);
  }
  const reverseNgRx =
    /(?:NG|不可|không\s*nhận|từ\s*chối|không\s*tuyển)\s*[：:\s]*([^\n。()（）]{1,50})/gi;
  while ((m = reverseNgRx.exec(text)) !== null) {
    natNgChunks.push(m[1]);
  }

  for (const chunk of natNgChunks) {
    for (const entry of CANONICAL_NAT_ALIASES) {
      if (entry.rx.test(chunk)) {
        excludedNats.add(entry.canonical);
        ngLabels.add(entry.ngLabel);
      }
    }
  }
  // Direct individual check e.g. "ネパール人NG" / "ベトナムNG"
  for (const entry of CANONICAL_NAT_ALIASES) {
    const directRx = new RegExp(
      `(?:${entry.rx.source})[人国籍]?\\s*(?:NG|不可|対象外)`,
      'i'
    );
    if (directRx.test(text)) {
      excludedNats.add(entry.canonical);
      ngLabels.add(entry.ngLabel);
    }
    if (excludedNats.has(entry.canonical) && !targetNats.has(entry.canonical)) {
      ngLabels.add(entry.ngLabel);
    }
  }
  targetNats.forEach((tn) => {
    excludedNats.delete(tn);
  });

  // Detect NG genders
  if (
    /男性\s*(?:NG|不可|対象外)|男子\s*(?:NG|不可)|女性(?:のみ|限定|専用)|nam\s*NG|không\s*nhận\s*nam|chỉ\s*tuyển\s*nữ/i.test(
      text
    )
  ) {
    excludedGenders.add('男性');
    ngLabels.add('男性NG');
  }
  if (
    /女性\s*(?:NG|不可|対象外)|女子\s*(?:NG|不可)|男性(?:のみ|限定|専用)|nữ\s*NG|không\s*nhận\s*nữ|chỉ\s*tuyển\s*nam/i.test(
      text
    )
  ) {
    excludedGenders.add('女性');
    ngLabels.add('女性NG');
  }

  // Detect Domestic / Overseas NG
  const requiresInJapan =
    Boolean(params.existingRequiresInJapan) ||
    /国内在住|日本在住|国内限定|在日限定|日本国内のみ|海外招へい\s*(?:不可|NG|×)|海外\s*(?:NG|不可)|国外\s*(?:NG|不可)|chỉ\s*tuyển\s*(?:tại|trong\s*nước)\s*Nhật|ở\s*trong\s*nước\s*Nhật/i.test(
      text
    );
  if (requiresInJapan) {
    reqLabels.add('日本国内在住');
    if (/海外招へい\s*(?:不可|NG|×)|海外\s*(?:NG|不可)|国外\s*(?:NG|不可)/i.test(text)) {
      ngLabels.add('海外NG');
    }
  }

  // Detect extra general NG tags (tattoo, smoking, age, driver license, etc.)
  if (/タトゥー\s*(?:NG|不可)|刺青\s*(?:NG|不可)|hình\s*xăm\s*NG/i.test(text)) {
    ngLabels.add('タトゥーNG');
  }

  // Detect Tokutei & Gijinkoku & Kaigo-Visa requirement
  const empType = String(params.employmentType || '');
  const isBaitoOnly = /baito|アルバイト|パート/i.test(empType) && !/特定技能|tokutei/i.test(text);
  const mentionsGijinkokuVisa = /技術[・･\s]*人文|国際業務|技人国/i.test(`${empType} ${text}`);
  const requiresTokutei =
    Boolean(params.existingRequiresTokutei) ||
    (!isBaitoOnly &&
      !mentionsGijinkokuVisa &&
      (/特定技能|tokutei/i.test(empType) || /特定技能|技能測定試験|評価試験合格/.test(text))) ||
    (/特定技能|tokutei/i.test(empType) && /特定技能/i.test(text));
  if (requiresTokutei) {
    reqLabels.add('特定技能');
  }
  if (mentionsGijinkokuVisa) {
    reqLabels.add('技人国');
  }
  if (textMentionsKaigoFukushishiLicense(text) || /介護（介護福祉士）|在留資格[：:\s]*介護/.test(text)) {
    reqLabels.add('介護福祉士');
  }

  // Normalize JLPT requirement into requiredConditions
  const jlptStr = String(params.minJlpt || '').trim();
  if (/^N[1-5]$/i.test(jlptStr)) {
    reqLabels.add(`JLPT ${jlptStr.toUpperCase()}以上`);
  } else if (jlptStr === 'JFT') {
    reqLabels.add('JFT-Basic合格');
  } else if (jlptStr === '日常会話') {
    reqLabels.add('日常会話レベル');
  }

  return {
    targetNationalities: Array.from(targetNats),
    excludedNationalities: Array.from(excludedNats),
    excludedGenders: Array.from(excludedGenders),
    requiresInJapan,
    requiresTokutei,
    requiredConditions: Array.from(reqLabels),
    ngConditions: Array.from(ngLabels),
  };
};

export const evaluateCandidateKyujinMatches = (
  cand: Partial<Candidate> = {},
  kyujinsList: KyujinCompany[] = [],
  lang: 'vi' | 'jp' = 'vi'
): KyujinMatchEvaluation => {
  const candInd = String(cand.desiredIndustry || '').trim();
  const candArea = String(cand.desiredArea || '').trim();
  const candGoal = String(cand.conversionGoal || '').trim();
  const candExp = String(cand.japanExperience || '').trim();
  const candPassedExam = String(cand.passedExam || '').trim();
  const candNat = normalizeCanonicalNationality(cand.nationality || '');
  const candGender = normalizeCanonicalGender(cand.gender || '');
  const candOverseas = isCandidateOverseas(cand);
  const candSalaryExp = String(cand.salaryExpectation || '').trim();
  const candJlptScore = jlptRank(cand.jlpt);

  const candIndKeys = extractCanonicalIndustryKeys(candInd);
  const hasCandidateIndustry =
    Boolean(candInd) && !/^(?:未設定|未定|不問|要確認)$/i.test(candInd);
  const hasCandidateArea =
    Boolean(candArea) && !/^(?:未設定|未定|不問|要確認)$/i.test(candArea);

  const candAreaPrefs = extractAllAreaTokens(candArea);
  const candRegions = REGION_PREFECTURE_GROUPS.filter((r) => r.rx.test(candArea));

  const explicitBaitoTargetRx =
    /baito|アルバイト|パート|làm\s*thêm|bán\s*thời\s*gian|part[- ]?time/i;
  const seekingBaitoInNotesRx =
    /(?:tìm|muốn|xin|hỏi|cần|đang\s*tìm|chuyển|kiếm|nguyện\s*vọng)[^.\n]{0,30}(?:baito|làm\s*thêm|アルバイト|パート)/i;
  const mentionsBaito =
    explicitBaitoTargetRx.test(`${candGoal} ${candInd}`) ||
    seekingBaitoInNotesRx.test(`${cand.memo || ''} ${cand.negotiationLog || ''}`);
  const mentionsTokuteiOrFullTime =
    /tokutei|特定技能|正社員|chính\s*thức|chuyển\s*(?:đổi|visa|việc)|特定/i.test(
      `${candGoal} ${candInd} ${cand.visaStatus || ''} ${candPassedExam}`
    ) || !mentionsBaito;

  const needsHousing = /寮|社宅|nhà\s*ở|ký\s*túc/i.test(
    `${candGoal} ${candSalaryExp} ${cand.memo || ''}`
  );

  const results: KyujinMatchResult[] = [];
  (kyujinsList || []).forEach((comp) => {
    if (comp.recruitmentStatus === '募集終了') return;

    const compConds = extractNormalizedKyujinConditions({
      text: `${comp.companyName || ''}`,
      employmentType: comp.employmentType,
      existingTargetNationalities: comp.targetNationalities,
      existingExcludedNationalities: comp.excludedNationalities,
      existingExcludedGenders: comp.excludedGenders,
      existingRequiresInJapan: comp.requiresInJapan,
      existingRequiresTokutei: comp.requiresTokutei,
      existingRequiredConditions: comp.requiredConditions,
      existingNgConditions: comp.ngConditions,
    });

    (comp.areaBreakdown || []).forEach((sl) => {
      if (sl.recruitmentStatus === '募集終了') return;

      const slotConds = extractNormalizedKyujinConditions({
        text: `${sl.jobDescription || ''} ${sl.experienceDetail || ''} ${sl.careQualification || ''} ${sl.facilityType || ''}`,
        minJlpt: sl.minJlpt,
        employmentType: sl.employmentType || comp.employmentType,
        existingTargetNationalities: [
          ...compConds.targetNationalities,
          ...(sl.targetNationalities || []),
        ],
        existingExcludedNationalities: [
          ...compConds.excludedNationalities,
          ...(sl.excludedNationalities || []),
        ],
        existingExcludedGenders: [
          ...compConds.excludedGenders,
          ...(sl.excludedGenders || []),
        ],
        existingRequiresInJapan: Boolean(compConds.requiresInJapan || sl.requiresInJapan),
        existingRequiresTokutei: Boolean(compConds.requiresTokutei || sl.requiresTokutei),
        existingRequiredConditions: sl.requiredConditions,
        existingNgConditions: [...compConds.ngConditions, ...(sl.ngConditions || [])],
      });

      // Strict Whitelist & NG filtering: hide any job whose target/NG constraints mismatch the candidate
      if (
        slotConds.targetNationalities.length > 0 &&
        (!candNat || !slotConds.targetNationalities.includes(candNat))
      ) {
        return;
      }
      if (candNat && slotConds.excludedNationalities.includes(candNat)) {
        return;
      }
      if (candGender && slotConds.excludedGenders.includes(candGender)) {
        return;
      }
      if (slotConds.requiresInJapan && candOverseas) {
        return;
      }

      // 1. Strict Industry Filter (NEVER suggest mismatched industries!)
      const slotInd = String(sl.industry || comp.industry || '').trim();
      const slotIndSource = `${slotInd} ${sl.facilityType || ''}`.trim();
      const slotIndKeys = extractCanonicalIndustryKeys(slotIndSource);

      let industryMatched = false;
      if (hasCandidateIndustry) {
        if (candIndKeys.length > 0 && slotIndKeys.length > 0) {
          industryMatched = candIndKeys.some((k) => slotIndKeys.includes(k));
        } else {
          const normCand = candInd.toLowerCase();
          const normSlot = slotInd.toLowerCase();
          industryMatched =
            Boolean(normSlot) &&
            (normSlot.includes(normCand) || normCand.includes(normSlot));
        }
        if (!industryMatched) {
          return;
        }
      }

      // 2. Strict Employment Type & Visa Compatibility Filter
      const empType = String(
        sl.employmentType || comp.employmentType || 'Tokutei Ginou (特定技能)'
      );
      const slotIsBaito = /baito|アルバイト|パート/i.test(empType);
      if (!mentionsBaito && slotIsBaito) {
        return;
      }
      if (mentionsBaito && !mentionsTokuteiOrFullTime && !slotIsBaito) {
        return;
      }

      const candNormVisa = normalizeCandidateVisaStatus(cand.visaStatus || '');
      const candHasKaigoLicense = hasCandidateKaigoFukushishi(cand);
      const candIsGijinkoku = candNormVisa === '技術・人文知識・国際業務（技人国）';
      const candIsKaigoVisa = candNormVisa === '介護（介護福祉士）';
      const slotAcceptedVisas = resolveKyujinSlotAcceptedVisas(comp, sl);

      let visaMatchedBonus = 0;
      let visaMatchedReason = '';
      const candRawVisaTrimmed = String(cand.visaStatus || '').trim();
      const matchedCustomVisa =
        candRawVisaTrimmed.length > 0
          ? slotAcceptedVisas.find(
              (v) =>
                v.toLowerCase() === candRawVisaTrimmed.toLowerCase() ||
                (candNormVisa && v.toLowerCase() === candNormVisa.toLowerCase())
            )
          : undefined;
      if (!slotIsBaito && slotAcceptedVisas.length > 0) {
        if (candIsGijinkoku) {
          if (!slotAcceptedVisas.includes('技術・人文知識・国際業務（技人国）')) {
            return;
          }
          visaMatchedBonus = 12;
          visaMatchedReason =
            lang === 'jp' ? '✅ 技人国ビザ対応' : '✅ Phù hợp visa Kỹ sư / Tri thức (技人国)';
        } else if (candIsKaigoVisa) {
          if (!slotAcceptedVisas.includes('介護（介護福祉士）')) {
            return;
          }
          visaMatchedBonus = 14;
          visaMatchedReason =
            lang === 'jp' ? '🏅 介護（介護福祉士）対応' : '🏅 Đúng diện visa Kaigo Fukushishi';
        } else if (candNormVisa === '特定活動') {
          const allowedForTokuteiKatsudou = ['特定活動', '特定技能1号'];
          if (candHasKaigoLicense) allowedForTokuteiKatsudou.push('介護（介護福祉士）');
          if (!slotAcceptedVisas.some((v) => allowedForTokuteiKatsudou.includes(v))) {
            return;
          }
          if (slotAcceptedVisas.includes('特定活動')) {
            visaMatchedBonus = 10;
            visaMatchedReason =
              lang === 'jp' ? '✅ 特定活動ビザ対応' : '✅ Phù hợp visa Tokutei Katsudou';
          }
        } else if (candNormVisa === '特定技能2号') {
          const allowedForTokutei2 = ['特定技能2号', '特定技能1号'];
          if (candHasKaigoLicense) allowedForTokutei2.push('介護（介護福祉士）');
          if (!slotAcceptedVisas.some((v) => allowedForTokutei2.includes(v))) {
            return;
          }
          if (slotAcceptedVisas.includes('特定技能2号')) {
            visaMatchedBonus = 12;
            visaMatchedReason =
              lang === 'jp' ? '✅ 特定技能2号ビザ対応' : '✅ Phù hợp visa Tokutei số 2';
          } else if (candHasKaigoLicense && slotAcceptedVisas.includes('介護（介護福祉士）')) {
            visaMatchedBonus = 12;
            visaMatchedReason =
              lang === 'jp' ? '🏅 介護福祉士資格優遇' : '🏅 Có bằng quốc gia 介護福祉士';
          }
        } else if (
          candNormVisa === '特定技能1号' ||
          candNormVisa === '技能実習' ||
          /残り約/.test(candNormVisa)
        ) {
          const allowedForCand = ['特定技能1号'];
          if (candHasKaigoLicense) allowedForCand.push('介護（介護福祉士）');
          if (!slotAcceptedVisas.some((v) => allowedForCand.includes(v))) {
            return;
          }
          if (candHasKaigoLicense && slotAcceptedVisas.includes('介護（介護福祉士）')) {
            visaMatchedBonus = 12;
            visaMatchedReason =
              lang === 'jp' ? '🏅 介護福祉士資格優遇' : '🏅 Có bằng quốc gia 介護福祉士';
          }
        } else {
          // 留学 / 永住者・定住者・配偶者 / 家族滞在 / カスタムビザ / 未設定 / 要確認
          const allowedForOther = ['特定技能1号'];
          const isPermanentOrSettled =
            candNormVisa === '永住者・定住者・配偶者' || /永住|定住/i.test(candNormVisa);
          if (isPermanentOrSettled) {
            allowedForOther.push('永住者', '定住者');
          }
          if (candNormVisa === '留学') {
            allowedForOther.push('留学（資格外活動）');
          }
          if (candNormVisa === '家族滞在') {
            allowedForOther.push('家族滞在');
          }
          if (candHasKaigoLicense || /介護福祉士|介護（介護福祉士）/.test(candGoal)) {
            allowedForOther.push('介護（介護福祉士）');
          }
          if (
            /技人国|技術[・･\s]*人文|国際業務|通訳|翻訳|営業|事務|エンジニア|IT/i.test(
              `${candInd} ${candGoal} ${candPassedExam}`
            )
          ) {
            allowedForOther.push('技術・人文知識・国際業務（技人国）');
          }
          if (matchedCustomVisa) {
            allowedForOther.push(matchedCustomVisa);
          }
          if (!slotAcceptedVisas.some((v) => allowedForOther.includes(v))) {
            return;
          }
          if (
            isPermanentOrSettled &&
            (slotAcceptedVisas.includes('永住者') || slotAcceptedVisas.includes('定住者'))
          ) {
            visaMatchedBonus = 12;
            visaMatchedReason =
              lang === 'jp' ? '✅ 永住・定住ビザ対応' : '✅ Phù hợp visa Vĩnh trú / Định cư';
          } else if (candNormVisa === '留学' && slotAcceptedVisas.includes('留学（資格外活動）')) {
            visaMatchedBonus = 10;
            visaMatchedReason =
              lang === 'jp' ? '✅ 留学（資格外活動）対応' : '✅ Phù hợp Du học sinh (資格外活動)';
          } else if (candNormVisa === '家族滞在' && slotAcceptedVisas.includes('家族滞在')) {
            visaMatchedBonus = 10;
            visaMatchedReason =
              lang === 'jp' ? '✅ 家族滞在ビザ対応' : '✅ Phù hợp visa Gia đình (家族滞在)';
          } else if (candHasKaigoLicense && slotAcceptedVisas.includes('介護（介護福祉士）')) {
            visaMatchedBonus = 12;
            visaMatchedReason =
              lang === 'jp' ? '🏅 介護福祉士資格優遇' : '🏅 Có bằng quốc gia 介護福祉士';
          } else if (matchedCustomVisa) {
            visaMatchedBonus = 10;
            visaMatchedReason =
              lang === 'jp'
                ? `✅ 対象ビザ対応 (${matchedCustomVisa})`
                : `✅ Phù hợp Visa (${matchedCustomVisa})`;
          }
        }
      }

      let rawScore = 0;
      const reasons: string[] = [];

      if (industryMatched) {
        rawScore += 40;
        reasons.push(
          lang === 'jp'
            ? `✅ 希望分野一致 (${slotInd || candInd})`
            : `✅ Đúng ngành ${slotInd || candInd}`
        );
      } else {
        rawScore += 15;
      }

      if (visaMatchedBonus > 0 && visaMatchedReason) {
        rawScore += visaMatchedBonus;
        reasons.push(visaMatchedReason);
      }

      // Employment Type bonus
      if (mentionsBaito && slotIsBaito) {
        rawScore += 5;
        reasons.push(lang === 'jp' ? '✅ バイト希望一致' : '✅ Đúng hình thức Baito');
      } else if (!slotIsBaito && mentionsTokuteiOrFullTime) {
        rawScore += 5;
      }

      // 3. Exact Multi-prefecture Area Matching (Tokyo != Kyoto!)
      const slotArea = String(sl.area || '').trim();
      let areaMatched = false;
      if (hasCandidateArea && slotArea) {
        const slotAreaPrefs = extractAllAreaTokens(slotArea);
        // Match concrete prefecture in slot against concrete prefectures desired by candidate
        const matchedPref = slotAreaPrefs.find((sp) =>
          candAreaPrefs.some((cp) => cp.shortLabel === sp.shortLabel)
        );
        if (matchedPref) {
          areaMatched = true;
          rawScore += 25;
          // Extra precision bonus if candidate wants Tokyo 23 wards and slot is inside 23 wards
          if (
            matchedPref.shortLabel === '東京都' &&
            /23区/.test(candArea) &&
            TOKYO_23_WARDS_RX.test(slotArea)
          ) {
            rawScore += 4;
          }
          reasons.push(
            lang === 'jp'
              ? `✅ エリア一致 (${matchedPref.shortLabel})`
              : `✅ Khớp ${matchedPref.shortLabel}`
          );
        } else if (candRegions.length > 0 && slotAreaPrefs.length > 0) {
          const matchedViaRegion = slotAreaPrefs.find((sp) =>
            candRegions.some((reg) => reg.prefectures.includes(sp.shortLabel))
          );
          if (matchedViaRegion) {
            areaMatched = true;
            rawScore += 22;
            reasons.push(
              lang === 'jp'
                ? `✅ エリア一致 (${matchedViaRegion.shortLabel})`
                : `✅ Khớp ${matchedViaRegion.shortLabel}`
            );
          }
        } else {
          // Only fallback to explicit ward/city names >= 2 chars when no prefecture tokens collide
          const fallbackTokens = candArea
            .split(/[・、,\s\/（）()]+/)
            .map((t) => t.replace(/[都道府県市区町村]/g, '').trim())
            .filter((t) => t.length >= 2 && !/^(?:エリア|area|toàn|nhật|bản)$/i.test(t));
          const hit = fallbackTokens.find(
            (tok) => tok !== '京都' && slotArea.includes(tok)
          );
          if (hit) {
            areaMatched = true;
            rawScore += 22;
            reasons.push(lang === 'jp' ? `✅ エリア一致 (${hit})` : `✅ Khớp ${hit}`);
          }
        }
      } else if (!hasCandidateArea) {
        rawScore += 10;
      }

      // 4. JLPT Requirement (honest check — no false ✅ when JLPT is 要確認 / empty!)
      const reqJlpt = String(sl.minJlpt || '要確認').trim();
      const reqJlptScore = jlptRank(reqJlpt);
      if (reqJlpt === '不問') {
        rawScore += 12;
        reasons.push(lang === 'jp' ? '✅ 日本語不問' : '✅ Không yêu cầu JLPT');
      } else if (reqJlpt === '要確認' || reqJlptScore < 0) {
        rawScore += 5;
      } else if (candJlptScore > 0 && candJlptScore >= reqJlptScore) {
        rawScore += 15;
        reasons.push(
          lang === 'jp' ? `✅ 条件達成 (${cand.jlpt})` : `✅ Đạt ${cand.jlpt}`
        );
      } else if (candJlptScore > 0 && candJlptScore < reqJlptScore) {
        rawScore -= 20;
      }

      // 5. Experience Requirement
      const expReq = String(sl.experienceRequirement || '');
      const hasExpRequiredTag = (slotConds.requiredConditions || []).some((c) =>
        /^(?:経験必須|経験者必須|実務経験必須)$/i.test(String(c || '').trim())
      );
      const hasCandExp = Boolean(candExp || candPassedExam);
      if (hasExpRequiredTag || /経験者必須|経験必須|実務経験必須|経験者のみ|Yêu cầu có kinh nghiệm/i.test(expReq)) {
        if (hasCandExp) {
          rawScore += 10;
          reasons.push(lang === 'jp' ? '✅ 経験条件一致' : '✅ Đáp ứng kinh nghiệm');
        } else {
          rawScore -= 10;
        }
      } else if (/未経験|không yêu cầu/i.test(expReq)) {
        rawScore += 10;
        reasons.push(lang === 'jp' ? '✅ 未経験OK' : '✅ Không yêu cầu kinh nghiệm');
      } else if (/経験者|có kinh nghiệm/i.test(expReq)) {
        if (hasCandExp) {
          rawScore += 10;
          reasons.push(lang === 'jp' ? '✅ 経験条件一致' : '✅ Đáp ứng kinh nghiệm');
        } else {
          rawScore -= 10;
        }
      } else if (hasCandExp) {
        rawScore += 5;
      }

      // 6. Salary & Housing Fit
      let salaryFitAdded = false;
      if (slotIsBaito) {
        const slotHourlyM = `${sl.hourlyWage || ''} ${sl.salary || ''}`
          .replace(/,/g, '')
          .match(/(\d{3,4})\s*円/);
        const expHourlyM = candSalaryExp
          .replace(/,/g, '')
          .match(/(\d{3,4})\s*(?:円|yên|yen)/i);
        if (slotHourlyM && expHourlyM) {
          if (Number(slotHourlyM[1]) >= Number(expHourlyM[1])) {
            rawScore += 10;
            reasons.push(lang === 'jp' ? '✅ 希望時給以上' : '✅ Đạt mức lương kỳ vọng');
            salaryFitAdded = true;
          }
        }
      } else if (candSalaryExp) {
        const wantsNet = /thực\s*nhận|手取り|sau\s*trừ/i.test(candSalaryExp);
        const offeredSource =
          wantsNet && sl.estimatedNetSalary ? sl.estimatedNetSalary : sl.salary || '';
        const numSalaryM = offeredSource.replace(/,/g, '').match(/(\d{5,6})/);
        const expSalaryM = candSalaryExp.match(/(\d{2})\s*(?:man|vạn|万)/i);
        if (numSalaryM && expSalaryM) {
          const offeredYen = Number(numSalaryM[1]);
          const desiredYen = Number(expSalaryM[1]) * 10000;
          if (offeredYen >= desiredYen) {
            rawScore += 10;
            reasons.push(lang === 'jp' ? '✅ 希望給与以上' : '✅ Đạt mức lương kỳ vọng');
            salaryFitAdded = true;
          }
        }
      }

      if (!salaryFitAdded) {
        if (
          needsHousing &&
          /自社寮|借上げ|借り上げ|寮・社宅あり|寮あり/.test(sl.housingSupport || '')
        ) {
          rawScore += 8;
          reasons.push(lang === 'jp' ? '✅ 寮・社宅あり' : '✅ Có hỗ trợ nhà ở / KTX');
        } else if (sl.bonus === '賞与あり') {
          rawScore += 5;
          reasons.push(lang === 'jp' ? '🎁 賞与あり' : '🎁 Có thưởng');
        } else if (`${sl.salary || ''} ${sl.hourlyWage || ''}`.trim()) {
          rawScore += 3;
        }
      }

      const clampedScore = Math.max(15, Math.min(100, rawScore));
      results.push({
        score: clampedScore,
        reasons: reasons.slice(0, 5),
        company: comp,
        slot: sl,
        industryMatched,
        areaMatched,
      });
    });
  });

  // Sort strictly by: areaMatched (when candidate specified area) -> score desc
  results.sort((a, b) => {
    if (hasCandidateArea && Boolean(a.areaMatched) !== Boolean(b.areaMatched)) {
      return a.areaMatched ? -1 : 1;
    }
    return b.score - a.score;
  });

  // Deduplicate jobs sharing the same company + location + salary (keep highest-scoring match)
  const seenJobSignatures = new Set<string>();
  const dedupedResults: KyujinMatchResult[] = [];
  for (const item of results) {
    const compKey = String(item.company.companyName || '').trim().toLowerCase();
    const areaKey = String(formatPublicArea(item.slot.area) || item.slot.area || '')
      .replace(/\s+/g, '')
      .toLowerCase();
    const salaryMeta = getKyujinSlotSalaryDisplayMeta(
      item.slot,
      item.slot.employmentType || item.company.employmentType || ''
    );
    const salaryKey = String(
      salaryMeta.displayValue || item.slot.salary || item.slot.hourlyWage || ''
    )
      .replace(/[,.\s]/g, '')
      .toLowerCase();
    const dedupeSig = `${compKey}::${areaKey}::${salaryKey}`;
    if (seenJobSignatures.has(dedupeSig)) continue;
    seenJobSignatures.add(dedupeSig);
    dedupedResults.push(item);
  }

  const hasExactIndustryAndAreaMatch =
    hasCandidateArea && dedupedResults.some((r) => Boolean(r.areaMatched));

  let noticeMessage = '';
  if (hasCandidateIndustry) {
    if (dedupedResults.length === 0) {
      noticeMessage =
        lang === 'jp'
          ? `希望分野「${candInd}」${
              hasCandidateArea ? `（${candArea}）` : ''
            }に該当する求人が現在ありません。`
          : `Chưa có đơn đúng ngành ${candInd}${
              hasCandidateArea ? ` tại ${candArea}` : ''
            } trong kho Tin tuyển dụng.`;
    } else if (hasCandidateArea && !hasExactIndustryAndAreaMatch) {
      noticeMessage =
        lang === 'jp'
          ? `${candArea}の「${candInd}」求人がないため、他エリアの同分野求人（${dedupedResults.length}件）を表示しています。`
          : `Chưa có đơn đúng ngành ${candInd} tại ${candArea} — hiển thị ${dedupedResults.length} đơn cùng ngành ở khu vực khác để tham khảo.`;
    }
  }

  return {
    matches: dedupedResults.slice(0, 8),
    hasCandidateIndustry,
    hasCandidateArea,
    hasExactIndustryAndAreaMatch,
    noticeMessage,
  };
};

export const findMatchingKyujinsForCandidate = (
  cand: Partial<Candidate> = {},
  kyujinsList: KyujinCompany[] = []
): KyujinMatchResult[] => evaluateCandidateKyujinMatches(cand, kyujinsList).matches;

const formatKyujinSectorForJp = (sector = '', industry = ''): string => {
  const s = String(sector || '').trim();
  const ind = String(industry || '').trim();
  if (/kaigo|điều dưỡng|介護/i.test(`${s} ${ind}`)) return '介護・福祉';
  if (/vận tải|logistics|運送|物流/i.test(`${s} ${ind}`)) return '運送・物流';
  if (/thực phẩm|ăn uống|nhà hàng|外食|飲食/i.test(`${s} ${ind}`)) return '飲食・食品製造';
  if (/sản xuất|nhà máy|製造/i.test(`${s} ${ind}`)) return '製造・工場';
  if (/xây dựng|cơ khí|建設|整備/i.test(`${s} ${ind}`)) return '建設・機械整備';
  if (/khách sạn|du lịch|宿泊/i.test(`${s} ${ind}`)) return '宿泊・観光';
  if (/vệ sinh|nông nghiệp|ビルクリーニング|農業/i.test(`${s} ${ind}`)) return 'ビルクリーニング・農業';
  if (/bán lẻ|baito|小売|コンビニ/i.test(`${s} ${ind}`)) return '小売・サービス';
  const cleanInd = sanitizeTextForJpOutput(ind);
  return cleanInd || '特定技能';
};

const resolveKyujinRepresentativeTitleIndustry = (
  comp: KyujinCompany,
  slot: KyujinSlot
): { jp: string; vi: string; en: string; isGijinkokuOnly: boolean } => {
  const rawInd = String(slot.industry || comp.industry || '').trim();
  const resolvedVisas = resolveKyujinSlotAcceptedVisas(comp, slot);
  const isGijinkokuVisa = (v: string) => /技人国|技術・人文知識・国際業務/.test(String(v || ''));
  const isGijinkokuOnly =
    (resolvedVisas.length > 0 && resolvedVisas.every((v) => isGijinkokuVisa(v))) ||
    /^(?:技人国|技術・人文知識・国際業務)(?:（技人国）)?$/.test(rawInd);

  if (isGijinkokuOnly) {
    return {
      jp: '技術・人文知識・国際業務（技人国）',
      vi: '技術・人文知識・国際業務（技人国）',
      en: '技術・人文知識・国際業務（技人国）',
      isGijinkokuOnly: true,
    };
  }

  // Strictly derive from the left-column industry value ONLY (never slot.sector, never concatenate sub-industries)
  const cleanedJp = sanitizeTextForJpOutput(
    rawInd
      .replace(/[（(][^）)]*[）)]/g, '')
      .replace(/分野$/g, '')
      .trim()
  )
    .replace(/分野$/g, '')
    .trim();

  let jp = cleanedJp || '特定技能';
  if (/^ビルクリーニング/.test(jp)) jp = 'ビルクリーニング';
  else if (/^建設/.test(jp)) jp = '建設';
  else if (/^外食業?$/.test(jp)) jp = '外食業';
  else if (/^自動車運送業?$/.test(jp)) jp = '自動車運送業';
  else if (/^物流倉庫/.test(jp)) jp = '物流倉庫';
  else if (/^飲食料品製造業?$/.test(jp)) jp = '飲食料品製造業';
  else if (/^自動車整備/.test(jp)) jp = '自動車整備';
  else if (/^宿泊/.test(jp)) jp = '宿泊';
  else if (/^介護/.test(jp)) jp = '介護';
  else if (/^農業/.test(jp)) jp = '農業';

  const viMap: Array<[RegExp, string]> = [
    [/^ビルクリーニング$/, 'Vệ sinh tòa nhà'],
    [/^建設$/, 'Xây dựng'],
    [/^外食業$/, 'Nhà hàng'],
    [/^飲食料品製造業$/, 'Chế biến thực phẩm'],
    [/^自動車運送業$/, 'Vận tải ô tô'],
    [/^物流倉庫$/, 'Kho vận'],
    [/^自動車整備$/, 'Bảo dưỡng ô tô'],
    [/^宿泊$/, 'Khách sạn'],
    [/^介護$/, 'Điều dưỡng (Kaigo)'],
    [/^農業$/, 'Nông nghiệp'],
  ];
  const enMap: Array<[RegExp, string]> = [
    [/^ビルクリーニング$/, 'Building Cleaning'],
    [/^建設$/, 'Construction'],
    [/^外食業$/, 'Food Service'],
    [/^飲食料品製造業$/, 'Food Manufacturing'],
    [/^自動車運送業$/, 'Automobile Transport'],
    [/^物流倉庫$/, 'Logistics Warehouse'],
    [/^自動車整備$/, 'Auto Maintenance'],
    [/^宿泊$/, 'Accommodation'],
    [/^介護$/, 'Nursing Care (Kaigo)'],
    [/^農業$/, 'Agriculture'],
  ];

  const viHit = viMap.find(([rx]) => rx.test(jp));
  const enHit = enMap.find(([rx]) => rx.test(jp));

  return {
    jp,
    vi: viHit ? viHit[1] : translateIndustryToVi(jp, ''),
    en: enHit ? enHit[1] : translateKyujinIndustryToEn(jp),
    isGijinkokuOnly: false,
  };
};

const formatKyujinEmploymentForJp = (empType = ''): string => {
  const s = String(empType || '').trim();
  if (/baito|アルバイト|パート/i.test(s)) return 'アルバイト・パート';
  if (/正社員|登用|chính thức/i.test(s)) return '正社員・登用';
  if (/特定技能|tokutei/i.test(s)) return '特定技能';
  return s.replace(/[A-Za-zÀ-Ỹà-ỹ\s/()]+/g, '').trim() || '特定技能';
};

const formatKyujinExperienceForJp = (expReq = '', careQual = ''): string => {
  const s = String(expReq || '').trim();
  if (/経験者必須|Yêu cầu có kinh nghiệm/i.test(s)) return '経験者必須';
  if (/未経験可・経験者優遇|経験者優遇|経験あれば尚可|尚可|Ưu tiên có kinh nghiệm/i.test(s)) {
    return '未経験可・経験者優遇';
  }
  if (/未経験|Không yêu cầu/i.test(s)) return '未経験OK';
  const cleanQual = sanitizeTextForJpOutput(careQual);
  if (cleanQual && cleanQual !== '不問') return `資格・経験優遇（${cleanQual}）`;
  const jpOnly = s
    .replace(/(?:Không yêu cầu kinh nghiệm|Yêu cầu có kinh nghiệm|Ưu tiên có kinh nghiệm(?:\s*\/\s*Không yêu cầu bắt buộc)?)/gi, '')
    .replace(/^\s*[()（）\/\s]+|[()（）\/\s]+$/g, '')
    .trim();
  return sanitizeTextForJpOutput(jpOnly) || '未経験OK';
};

const VI_DIACRITIC_CHAR_RX =
  /[ÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠàáâãèéêìíòóôõùúăđĩũơƯĂẠẢẤẦẨẪẬẮẰẲẴẶẸẺẼỀỀỂẾưăạảấầẩẫậắằẳẵặẹẻẽềềểếỄỆỈỊỌỎỐỒỔỖỘỚỜỞỠỢỤỦỨỪễệỉịọỏốồổỗộớờởỡợụủứừỬỮỰỲỴÝỶỸửữựỳỵỷỹ]/;

const UNACCENTED_VI_STOPWORD_RX =
  /\b(?:khong|duoc|uu|tien|ung|vien|dao|tao|kinh|nghiem|vui|giao|tiep|nhan|lam|viec|voi|nha|khach|thoa|thuan|trao|doi|phong|thang|tuan|ngay|gio|nhiet|tinh|chua|tuyen|nhat|ky|tuc|tieng|luong|thuong|nghi|tro)\b/gi;

const hasVietnameseLeakage = (text = ''): boolean => {
  if (!text) return false;
  if (VI_DIACRITIC_CHAR_RX.test(text)) return true;
  const unaccentedMatches = text.match(UNACCENTED_VI_STOPWORD_RX);
  return Boolean(unaccentedMatches && unaccentedMatches.length >= 2);
};

const stripVietnameseParentheticals = (text = ''): string => {
  let out = String(text || '');
  out = out.replace(/\([^()]*\)/g, (m) => (hasVietnameseLeakage(m) ? '' : m));
  out = out.replace(/（[^（）]*）/g, (m) => (hasVietnameseLeakage(m) ? '' : m));
  return out;
};

const sanitizeTextForJpOutput = (raw = ''): string => {
  const s = stripKyujinFormBoilerplate(String(raw || '').trim());
  if (!s) return '';
  if (/^(?:thỏa thuận|trao đổi(?:\s*(?:khi|thêm|lúc))?(?:\s*phỏng vấn)?|chưa rõ|đang cập nhật)$/i.test(s)) {
    return '応相談';
  }
  if (/^(?:xác nhận khi phỏng vấn|cần xác nhận)$/i.test(s)) return '要確認';
  let out = s
    .replace(/Có đào tạo bài bản từ đầu,?\s*ưu tiên ứng viên vui vẻ giao tiếp được\.?/gi, '未経験からの丁寧な研修あり・明るくコミュニケーションできる方優遇')
    .replace(/Có đào tạo bài bản(?:\s*từ đầu)?(?:[,，.・\s]*hỗ trợ[^()（）\n。]*)?\.?/gi, '未経験からの丁寧な研修あり')
    .replace(/Đào tạo bài bản(?:\s*từ đầu)?\.?/gi, '丁寧な研修あり')
    .replace(/Ưu tiên có kinh nghiệm chăm sóc tại viện hoặc chứng chỉ Shoninsha\.?/gi, '施設での介護経験者・初任者研修修了者優遇')
    .replace(/Ưu tiên ứng viên vui vẻ,?\s*giao tiếp(?:\s*(?:tốt|được))?\.?/gi, '明るくコミュニケーションできる方優遇')
    .replace(/Cần có bằng lái xe thường tại Nhật,?\s*công ty hỗ trợ thi nâng bằng\.?/gi, '日本の普通自動車免許必須（入社後の免許取得支援あり）')
    .replace(/Không yêu cầu kinh nghiệm nhà hàng trước đó,?\s*đào tạo bài bản\.?/gi, '飲食店未経験OK・丁寧な研修制度あり')
    .replace(/Nhận du học sinh\s*\/\s*người giữ visa gia đình,?\s*bao ăn 1 bữa\.?/gi, '留学生・家族滞在歓迎（まかない1食付き）')
    .replace(/Tuần\s*3[-〜~]?5\s*buổi\s*\(?tối đa\s*28h\/tuần\s*cho\s*DHS\)?/gi, '週3〜5日（留学生は週28時間以内）')
    .replace(/Không yêu cầu kinh nghiệm\s*\(未経験OK\)/gi, '未経験OK')
    .replace(/Yêu cầu có kinh nghiệm\s*\(経験者必須\)/gi, '経験者必須')
    .replace(/Ưu tiên có kinh nghiệm(?:\s*\/\s*Không yêu cầu bắt buộc)?\s*\(未経験可・経験者優遇\)/gi, '未経験可・経験者優遇')
    .replace(/Ưu tiên có kinh nghiệm(?:\s*\/\s*Không yêu cầu bắt buộc)?/gi, '未経験可・経験者優遇')
    .replace(/Ưu tiên có chứng chỉ\/kinh nghiệm\s*\(([^)]+)\)/gi, '資格・経験優遇（$1）')
    .replace(/Không yêu cầu kinh nghiệm(?:\s*trước đó)?/gi, '未経験OK')
    .replace(/Không cần kinh nghiệm/gi, '未経験OK')
    .replace(/Yêu cầu có kinh nghiệm/gi, '経験者必須')
    .replace(/Baito\s*\/\s*Làm thêm\s*\(アルバイト・パート\)/gi, 'アルバイト・パート')
    .replace(/Nhân viên chính thức\s*\(正社員\)/gi, '正社員')
    .replace(/Nhân viên chính thức\s*\/\s*Chuyển đổi visa\s*\(正社員・登用\)/gi, '正社員・登用')
    .replace(/Tokutei Ginou\s*\(特定技能\)/gi, '特定技能')
    .replace(/日勤のみ\s*\(Chỉ ca ngày\)/gi, '日勤のみ')
    .replace(/シフト制\s*\(Ca xoay\s*-\s*không ca đêm\)/gi, 'シフト制（夜勤なし）')
    .replace(/シフト制\s*\(Ca xoay\)/gi, 'シフト制')
    .replace(/夜勤あり\s*\(Có ca đêm\)/gi, '夜勤あり')
    .replace(/\(Chỉ ca ngày\)/gi, '')
    .replace(/\(Ca xoay\s*-\s*không ca đêm\)/gi, '（夜勤なし）')
    .replace(/\(Ca xoay\)/gi, '')
    .replace(/\(Có ca đêm\)/gi, '')
    .replace(/(?:就業時間|勤務時間)\s*(?:[：:|｜]\s*|\s+)/g, '')
    .replace(/(\d+(?:\.\d+)?)\s*giờ(?=\s|[)）/,。]|$)/gi, '$1時間')
    .replace(/(\d+)\s*phút(?=\s|[)）/,。]|$)/gi, '$1分')
    .replace(/[■●◆]\s*(?:夜間|介護|業務|清掃|調理|接客|作業|管理|補助)?$/g, '')
    .replace(/\bTrao đổi khi phỏng vấn\b/gi, '応相談')
    .replace(/\bXác nhận khi phỏng vấn\b/gi, '要確認')
    .replace(/\bThỏa thuận\b/gi, '応相談')
    .replace(/\bKhông hỗ trợ\b/gi, '支給なし')
    .replace(/\bKhông có\b|\bKhông\b/gi, 'なし')
    .replace(/\bCó thưởng\b/gi, '賞与あり')
    .replace(/\bBao ăn\s*(\d+)?\s*bữa\b/gi, 'まかないあり')
    .replace(/\bĐào tạo bài bản\b/gi, '丁寧な研修あり')
    .replace(/\btháng\b/gi, 'ヶ月')
    .replace(/\bngày\/tuần\b/gi, '日/週')
    .replace(/\bngày\/tháng\b/gi, '日/月')
    .replace(/\bngày\/năm\b/gi, '日/年')
    .replace(/\bvạn yên\b/gi, '万円')
    .replace(/\byên\b/gi, '円')
    .replace(/\s*[|｜]+\s*/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();

  // Strip any residual Vietnamese parentheticals, clauses, or tokens so JP output NEVER leaks Vietnamese
  if (hasVietnameseLeakage(out)) {
    out = stripVietnameseParentheticals(out);
    const cleanedParts = out
      .split(/\s*(?:\/|／|;|；|\n|。)\s*/)
      .map((part) => stripVietnameseParentheticals(part).trim())
      .filter((part) => part && !hasVietnameseLeakage(part));
    out = cleanedParts.join('・');
    if (VI_DIACRITIC_CHAR_RX.test(out)) {
      out = out
        .replace(/[^、。・\n/／：:（()）]*[ÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠàáâãèéêìíòóôõùúăđĩũơƯĂẠẢẤẦẨẪẬẮẰẲẴẶẸẺẼỀỀỂẾưăạảấầẩẫậắằẳẵặẹẻẽềềểếỄỆỈỊỌỎỐỒỔỖỘỚỜỞỠỢỤỦỨỪễệỉịọỏốồổỗộớờởỡợụủứừỬỮỰỲỴÝỶỸửữựỳỵỷỹ][^、。・\n/／：:（()）]*/g, '')
        .trim();
    }
  }
  return out
    .replace(/\(\s*[、,・/\s]*\)|（\s*[、,・/\s]*）/g, '')
    .replace(/^[・、,\s/／]+|[・、,\s/／]+$/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();
};

const translateSectorToVi = (sector = '', industry = ''): string => {
  const combined = `${sector} ${industry}`;
  if (/介護|kaigo|điều dưỡng/i.test(combined)) return 'Điều dưỡng (Kaigo)';
  if (/ビルクリーニング|vệ sinh/i.test(combined)) return 'Vệ sinh tòa nhà';
  if (/宿泊|khách sạn|du lịch/i.test(combined)) return 'Khách sạn - Lưu trú';
  if (/外食|nhà hàng/i.test(combined)) return 'Nhà hàng - Ẩm thực';
  if (/飲食料品製造|食品製造|chế biến thực phẩm/i.test(combined)) return 'Chế biến thực phẩm';
  if (/自動車運送|運送|物流|vận tải|logistics/i.test(combined)) return 'Vận tải - Logistics';
  if (/自動車整備|bảo dưỡng/i.test(combined)) return 'Bảo dưỡng ô tô';
  if (/建設|xây dựng/i.test(combined)) return 'Xây dựng';
  if (/農業|nông nghiệp/i.test(combined)) return 'Nông nghiệp';
  if (/製造|sản xuất|nhà máy/i.test(combined)) return 'Sản xuất - Nhà máy';
  if (/小売|コンビニ|baito|bán lẻ/i.test(combined)) return 'Bán lẻ - Dịch vụ';
  return 'Tokutei Ginou';
};

const translateIndustryToVi = (industry = '', sector = ''): string => {
  const s = String(industry || '').trim();
  if (/介護/i.test(s)) return 'Chăm sóc người cao tuổi';
  if (/ビルクリーニング/i.test(s)) return 'Vệ sinh tòa nhà & khách sạn';
  if (/宿泊/i.test(s)) return 'Khách sạn - Lưu trú';
  if (/外食/i.test(s)) return 'Nhà hàng - Phục vụ ăn uống';
  if (/飲食料品製造|食品製造/i.test(s)) return 'Chế biến thực phẩm';
  if (/自動車運送|運送/i.test(s)) return 'Lái xe - Vận tải';
  if (/自動車整備/i.test(s)) return 'Bảo dưỡng, sửa chữa ô tô';
  if (/建設/i.test(s)) return 'Xây dựng công trình';
  if (/農業/i.test(s)) return 'Nông nghiệp';
  if (/製造/i.test(s)) return 'Sản xuất công nghiệp';
  if (/コンビニ|小売/i.test(s)) return 'Cửa hàng tiện lợi / Bán lẻ';
  const cleaned = s.replace(/[\u3040-\u30ff\u4e00-\u9faf]+/g, '').replace(/[（）()\s]+$/g, '').trim();
  return cleaned || translateSectorToVi(sector, industry);
};

const translateFacilityTypeToVi = (facilityType = ''): string => {
  const s = String(facilityType || '').trim();
  if (!s) return '';
  if (/デイサービス/.test(s)) return 'Trung tâm chăm sóc ban ngày';
  if (/グループホーム/.test(s)) return 'Nhà dưỡng lão quy mô nhỏ';
  if (/有料老人ホーム/.test(s)) return 'Viện dưỡng lão tư nhân';
  if (/特別養護老人ホーム|特養/.test(s)) return 'Viện dưỡng lão đặc biệt';
  if (/老健|介護老人保健施設/.test(s)) return 'Cơ sở phục hồi chức năng';
  if (/訪問介護/.test(s)) return 'Chăm sóc tại nhà';
  if (/サービス付き高齢者向け住宅|サ高住/.test(s)) return 'Nhà ở dịch vụ cho người cao tuổi';
  return '';
};

const translateJobDescriptionToVi = (
  rawDesc = '',
  sector = '',
  industry = '',
  facilityType = ''
): string => {
  const cleaned = stripKyujinFormBoilerplate(String(rawDesc || ''))
    .replace(/[■●◆▶▸★☆※]+/g, ' ')
    .replace(/^[①②③④⑤⑥⑦⑧⑨⑩]\s*/gm, '')
    .replace(/[\u3040-\u30ff\u4e00-\u9faf]{0,4}$/, (tail) =>
      tail.length <= 2 && /^(?:夜間|介護|業務|清掃|調理|接客|作業|管理|補助)$/.test(tail) ? '' : tail
    )
    .trim();

  const viInd = translateIndustryToVi(industry, sector);
  const viFac = translateFacilityTypeToVi(facilityType);

  if (!cleaned) {
    return viFac
      ? `Thực hiện công việc chuyên môn ngành ${viInd} tại ${viFac.toLowerCase()}.`
      : `Thực hiện công việc chuyên môn ngành ${viInd} theo phân công của cơ sở.`;
  }

  // If already clean Vietnamese with no Japanese characters
  if (!/[\u3040-\u30ff\u4e00-\u9faf]/.test(cleaned)) {
    const trimmed = cleaned.replace(/\s+/g, ' ').trim();
    return trimmed.length > 180 ? `${trimmed.slice(0, 177).trim()}...` : trimmed;
  }

  const points: string[] = [];
  const addPoint = (pt: string) => {
    if (pt && !points.includes(pt)) points.push(pt);
  };

  // Kaigo / Caregiving
  if (/介護業務|介護全般|身体介護|生活援助|施設内における介護/.test(cleaned)) {
    const careDetails: string[] = [];
    if (/食事/.test(cleaned)) careDetails.push('hỗ trợ ăn uống');
    if (/入浴/.test(cleaned)) careDetails.push('tắm rửa');
    if (/排泄/.test(cleaned)) careDetails.push('vệ sinh cá nhân');
    if (/移乗|移動/.test(cleaned)) careDetails.push('hỗ trợ di chuyển');
    if (/レクリエーション|レク|行事/.test(cleaned)) careDetails.push('tổ chức hoạt động sinh hoạt');
    if (/見守り|巡回|夜間/.test(cleaned)) careDetails.push('trông nom tuần tra');
    addPoint(
      careDetails.length > 0
        ? `Chăm sóc sinh hoạt cho người cao tuổi (${careDetails.slice(0, 4).join(', ')})`
        : 'Chăm sóc, hỗ trợ sinh hoạt hằng ngày cho người cao tuổi tại cơ sở'
    );
    if (/記録|日誌|PC|タブレット/.test(cleaned)) {
      addPoint('Ghi chép sổ theo dõi sức khỏe và phối hợp cùng đội ngũ nhân viên');
    }
    if (/送迎/.test(cleaned)) {
      addPoint('Hỗ trợ đưa đón người sử dụng dịch vụ');
    }
  } else {
    if (/食事介助|入浴介助|排泄介助/.test(cleaned)) {
      addPoint('Hỗ trợ sinh hoạt cho người cao tuổi (ăn uống, tắm rửa, vệ sinh)');
    }
    if (/レクリエーション/.test(cleaned)) {
      addPoint('Tổ chức hoạt động vui chơi, rèn luyện nhẹ nhàng');
    }
  }

  // Building cleaning
  if (/客室清掃|ベッドメイキング|ベッドメイク/.test(cleaned)) {
    addPoint('Dọn dẹp phòng nghỉ khách sạn, thay ga giường và sắp xếp tiện nghi');
  }
  if (/共用部|日常清掃|定期清掃|館内清掃|オフィス|商業施設|病院|ビルクリーニング|清掃業務/.test(cleaned)) {
    addPoint('Vệ sinh khu vực chung, hành lang, văn phòng hoặc khuôn viên tòa nhà');
  }
  if (/トイレ|水回り|浴室清掃/.test(cleaned)) {
    addPoint('Làm sạch khu vực nhà vệ sinh, phòng tắm và bổ sung vật tư');
  }

  // Hotel / Ryokan
  if (/フロント|チェックイン|チェックアウト|予約|受付/.test(cleaned)) {
    addPoint('Lễ tân, làm thủ tục nhận/trả phòng và hướng dẫn khách lưu trú');
  }
  if (/配膳|下膳|朝食|レストラン/.test(cleaned) && /宿泊|ホテル|旅館/.test(`${sector}${industry}${cleaned}`)) {
    addPoint('Phục vụ khu vực ăn uống và hỗ trợ chuẩn bị sảnh khách sạn');
  }

  // Restaurant / Food service
  if (/ホール|接客|オーダー|レジ|案内/.test(cleaned) && !/介護|フロント/.test(cleaned)) {
    addPoint('Phục vụ bàn, nhận order, tính tiền và tiếp đón khách tại cửa hàng');
  }
  if (/調理補助|キッチン|仕込み|盛り付け|盛付|洗い場|皿洗い/.test(cleaned)) {
    addPoint('Phụ bếp, sơ chế nguyên liệu, ra món và vệ sinh khu vực bếp');
  }

  // Food manufacturing
  if (/食品製造|食品加工|弁当|惣菜|精肉|鮮魚|製菓|ライン/.test(cleaned)) {
    addPoint('Chế biến, sơ chế thực phẩm và thao tác trên dây chuyền sản xuất');
  }
  if (/検品|梱包|包装|箱詰め|出荷/.test(cleaned)) {
    addPoint('Kiểm tra chất lượng, đóng gói thành phẩm và chuẩn bị xuất hàng');
  }

  // Factory / Manufacturing
  if (/機械操作|マシンオペレーター|加工|組立|溶接|塗装|プレス/.test(cleaned) && points.length === 0) {
    addPoint('Vận hành máy móc, gia công và lắp ráp linh kiện trong nhà máy');
  }

  // Logistics / Driving
  if (/配送|配達|ルート配送|ドライバー|運転/.test(cleaned)) {
    addPoint('Lái xe giao nhận hàng hóa theo tuyến cố định');
  }
  if (/積み込み|積込|荷下ろし|倉庫|ピッキング|仕分け/.test(cleaned)) {
    addPoint('Kiểm kho, phân loại và bốc xếp hàng hóa');
  }

  // Construction / Car maintenance / Agriculture
  if (/施工|建築|建設|型枠|足場|鉄筋|配管/.test(cleaned) && points.length === 0) {
    addPoint('Thi công công trình xây dựng theo hướng dẫn của tổ trưởng');
  }
  if (/自動車整備|車検|点検|板金/.test(cleaned)) {
    addPoint('Kiểm tra định kỳ, bảo dưỡng và sửa chữa ô tô');
  }
  if (/栽培|収穫|農作業|畜産|酪農/.test(cleaned)) {
    addPoint('Canh tác, thu hoạch nông sản hoặc chăm sóc vật nuôi tại trang trại');
  }

  if (points.length > 0) {
    return points.slice(0, 2).join('; ');
  }

  return viFac
    ? `Thực hiện công việc chuyên môn ngành ${viInd} tại ${viFac.toLowerCase()} (trao đổi chi tiết khi phỏng vấn).`
    : `Thực hiện công việc chuyên môn ngành ${viInd} tại cơ sở làm việc (trao đổi chi tiết khi phỏng vấn).`;
};

const isBoilerplateOrEmptyValue = (raw = ''): boolean => {
  const s = stripKyujinFormBoilerplate(String(raw || '')).trim();
  if (!s) return true;
  if (/^(?:無\s*有|有\s*無|要確認|応相談|不明|未定|-+|—+)$/i.test(s)) return true;
  if (/全額支給.*支給なし|支給あり.*支給なし|上限\s*円$/.test(s)) return true;
  if (/国内引っ越し|敷金礼金等の会社負担|はあるか、あれば何時間か/.test(s)) return true;
  if (s === 'なし' || s === '0円' || s === '0') return false;
  return false;
};

const sanitizeTextForViOutput = (raw = ''): string => {
  const s = stripKyujinFormBoilerplate(String(raw || '').trim());
  if (!s) return '';
  if (isBoilerplateOrEmptyValue(s)) return '';

  let out = s
    .replace(/予定就労開始年月[^\n]*/g, '')
    .replace(/(?:就業時間|勤務時間)\s*[：:|｜\s]*/g, '')
    // Strip redundant JP tags right after already-Vietnamese experience phrases BEFORE JP->VI replacement
    .replace(
      /(Không yêu cầu kinh nghiệm|Yêu cầu có kinh nghiệm|Ưu tiên có kinh nghiệm(?:\s*\/\s*Không yêu cầu bắt buộc)?)\s*[（(]\s*(?:未経験OK|経験者必須|未経験可・経験者優遇|経験者歓迎)\s*[)）]/gi,
      '$1'
    )
    .replace(/未経験可・経験者優遇/g, 'Không yêu cầu kinh nghiệm / Ưu tiên có kinh nghiệm')
    .replace(/未経験歓迎|未経験可|未経験OK|未経験者歓迎/g, 'Không yêu cầu kinh nghiệm')
    .replace(/経験者必須/g, 'Yêu cầu có kinh nghiệm')
    .replace(/経験者優遇|経験あれば尚可/g, 'Ưu tiên có kinh nghiệm')
    .replace(/資格・経験優遇/g, 'Ưu tiên có chứng chỉ/kinh nghiệm')
    .replace(/資格不問/g, 'Không yêu cầu bằng cấp')
    .replace(/介護福祉士/g, 'Chứng chỉ Kaigo Fukushishi')
    .replace(/初任者研修/g, 'Chứng chỉ Shoninsha Kenshu')
    .replace(/実務者研修/g, 'Chứng chỉ Jitsumusha Kenshu')
    .replace(/準中型(?:自動車)?免許(?:以上)?\s*必須/g, 'Bắt buộc có bằng lái xe bán tải trung trở lên')
    .replace(/準中型(?:自動車)?免許/g, 'Bằng lái xe bán tải trung')
    .replace(/中型(?:自動車)?免許(?:以上)?\s*必須/g, 'Bắt buộc có bằng lái xe tải trung trở lên')
    .replace(/中型(?:自動車)?免許/g, 'Bằng lái xe tải trung')
    .replace(/大型(?:自動車)?免許(?:以上)?\s*必須/g, 'Bắt buộc có bằng lái xe tải lớn trở lên')
    .replace(/大型(?:自動車)?免許/g, 'Bằng lái xe tải lớn')
    .replace(/普通(?:自動車)?免許(?:以上)?\s*必須/g, 'Bắt buộc có bằng lái xe phổ thông')
    .replace(/普通(?:自動車)?免許/g, 'Có bằng lái xe phổ thông')
    .replace(/（AT限定不可）|\(AT限定不可\)/g, ' (bằng số sàn)')
    .replace(/（AT可）|\(AT可\)/g, ' (chấp nhận bằng tự động)')
    .replace(/必須/g, 'bắt buộc')
    .replace(/優遇/g, 'ưu tiên')
    .replace(/歓迎/g, 'hoan nghênh')
    .replace(/全額支給\s*[（(]?\s*上限あり\s*[)）]?/g, 'Hỗ trợ toàn bộ (có giới hạn)')
    .replace(/全額支給/g, 'Hỗ trợ toàn bộ')
    .replace(/実費支給/g, 'Hỗ trợ theo thực tế')
    .replace(/支給なし|交通費なし/g, 'Không hỗ trợ')
    .replace(/月額上限\s*/g, 'Tối đa/tháng ')
    .replace(/上限\s*/g, 'Tối đa ')
    .replace(/締め日[：:\s]*/g, 'Chốt lương: ')
    .replace(/支払日[：:\s]*/g, 'Trả lương: ')
    .replace(/求人数[：:\s]*/g, 'Số lượng tuyển: ')
    .replace(/若干名/g, 'Số lượng ít')
    .replace(/(\d+)\s*名/g, '$1 người')
    .replace(/固定残業代/g, 'Phụ cấp tăng ca cố định')
    .replace(/想定月収|総支給/g, 'Tổng nhận ')
    .replace(/月給/g, 'Lương tháng ')
    .replace(/基本給/g, 'Lương cơ bản ')
    .replace(/時給/g, 'Lương giờ ')
    .replace(/年収/g, 'Thu nhập năm ')
    .replace(/手取り/g, 'Thực nhận ')
    .replace(/夜勤手当/g, 'Phụ cấp ca đêm ')
    .replace(/(\d+(?:\.\d+)?)\s*万円/g, '$1 vạn yên')
    .replace(/(\d[\d,]*)\s*円/g, '$1 yên')
    .replace(/\/回/g, '/lần')
    .replace(/(\d+)\s*回/g, '$1 lần')
    .replace(/(\d+)\s*ヶ?月分/g, '$1 tháng lương')
    .replace(/(\d+)\s*(?:ヶ|か|カ)?月/g, '$1 tháng')
    .replace(/翌\s*(\d{1,2}[:：]\d{2})/g, '$1 sáng hôm sau')
    .replace(/翌\s*(\d{1,2})\s*時/g, '$1:00 sáng hôm sau')
    .replace(/[（(]\s*休憩\s*(\d+(?:\.\d+)?)\s*(?:時間|h|giờ)\s*[)）]/gi, '(nghỉ $1h)')
    .replace(/[（(]\s*休憩\s*(\d+)\s*(?:分|phút)\s*[)）]/gi, '(nghỉ $1 phút)')
    .replace(/休憩\s*(\d+(?:\.\d+)?)\s*(?:時間|h|giờ)/gi, 'nghỉ $1h')
    .replace(/休憩\s*(\d+)\s*(?:分|phút)/gi, 'nghỉ $1 phút')
    .replace(/実働\s*(\d+(?:\.\d+)?)\s*(?:時間|h|giờ)/gi, 'làm $1h')
    .replace(/月平均/g, 'Trung bình/tháng ')
    .replace(/完全週休(\d+)日制/g, 'Nghỉ đủ $1 ngày/tuần')
    .replace(/週休(\d+)日制/g, 'Nghỉ $1 ngày/tuần')
    .replace(/年間休日(?:日数)?/g, 'Nghỉ năm ')
    .replace(/(\d+)\s*日\s*\/\s*年/g, '$1 ngày/năm')
    .replace(/(\d+(?:[〜~\-]\d+)?)\s*日\s*\/\s*月/g, '$1 ngày/tháng')
    .replace(/年(\d+)日/g, '$1 ngày/năm')
    .replace(/月(\d+(?:[〜~\-]\d+)?)日/g, '$1 ngày/tháng')
    .replace(/(\d+(?:\.\d+)?)\s*時間/g, '$1 giờ')
    .replace(/(\d+)\s*分/g, '$1 phút')
    .replace(/程度|約/g, 'khoảng ')
    .replace(/自社寮あり/g, 'Có KTX công ty')
    .replace(/借上げ宿舎あり/g, 'Có nhà thuê công ty hỗ trợ')
    .replace(/寮・社宅あり/g, 'Có KTX / Nhà ở')
    .replace(/提供無/g, 'Không cung cấp nhà ở')
    .replace(/賞与あり/g, 'Có thưởng')
    .replace(/賞与なし/g, 'Không có thưởng')
    .replace(/昇給あり/g, 'Có tăng lương')
    .replace(/社会保険完備/g, 'Đầy đủ bảo hiểm xã hội')
    .replace(/有給休暇/g, 'Nghỉ phép có lương')
    .replace(/制服貸与/g, 'Cấp đồng phục')
    .replace(/健康診断/g, 'Khám sức khỏe định kỳ')
    .replace(/資格取得支援/g, 'Hỗ trợ thi chứng chỉ')
    .replace(/書類選考/g, 'Xét hồ sơ')
    .replace(/オンライン面接|WEB面接/gi, 'Phỏng vấn Online')
    .replace(/対面面接/g, 'Phỏng vấn trực tiếp')
    .replace(/面接/g, 'Phỏng vấn')
    .replace(/日勤のみ/g, 'Chỉ ca ngày')
    .replace(/シフト制[（(]夜勤なし[）)]/g, 'Ca xoay (không ca đêm)')
    .replace(/シフト制/g, 'Ca xoay')
    .replace(/夜勤あり/g, 'Có ca đêm')
    .replace(/日常会話/g, 'Giao tiếp hằng ngày')
    .replace(/不問/g, 'Không yêu cầu')
    .replace(/要確認/g, 'Xác nhận khi phỏng vấn')
    .replace(/応相談/g, 'Trao đổi khi phỏng vấn')
    .replace(/給与Trao đổi khi phỏng vấn|給与Xác nhận khi phỏng vấn/g, 'Trao đổi khi phỏng vấn')
    .replace(/なし/g, 'Không')
    .replace(/あり|有/g, 'Có')
    .replace(/無/g, 'Không')
    // Collapse accidental duplicate parentheses like "Không yêu cầu kinh nghiệm (Không yêu cầu kinh nghiệm)"
    .replace(/([^()]+?)\s*[（(]\s*\1\s*[)）]/gi, '$1')
    .replace(/[（(]\s*[)）]/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();

  // Strip any stray Japanese kanji/kana words left behind inside VI text (e.g., partial table labels)
  out = out
    .replace(/[①②③④⑤⑥⑦⑧⑨⑩]\s*(?=[^\d])/g, ' ')
    .replace(/[（(]\s*[\u3040-\u30ff\u4e00-\u9faf、・\s]+\s*[)）]/g, '')
    .replace(/[\u3040-\u30ff\u4e00-\u9faf]+/g, ' ')
    .replace(/\s*[,、・/]\s*(?=[,、・/]|$)/g, '')
    .replace(/^[,\s・/]+|[,\s・/]+$/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();

  return out;
};

const buildVisaAndEmploymentSummary = (
  comp: KyujinCompany,
  slot: KyujinSlot,
  lang: 'vi' | 'jp'
): string => {
  const empType = slot.employmentType || comp.employmentType || 'Tokutei Ginou (特定技能)';
  const combinedText = [
    slot.targetVisa || '',
    slot.trialPeriodNote || '',
    slot.jobDescription || '',
    slot.specialBenefits || '',
    slot.experienceDetail || '',
    slot.salary || '',
    ...(comp.requiredConditions || []),
    ...(slot.requiredConditions || []),
    ...(comp.ngConditions || []),
    ...(slot.ngConditions || []),
  ].join(' ');

  const isBaito = /baito|アルバイト|パート/i.test(empType);
  const isFullTime = /正社員|登用|chính thức/i.test(empType);
  const requiresInJapan = Boolean(
    slot.requiresInJapan ||
      comp.requiresInJapan ||
      /国内在住|日本在住|在日限定|海外招へい\s*(?:不可|NG|×)|海外\s*(?:NG|不可)/i.test(combinedText)
  );
  const overseasOk =
    !requiresInJapan &&
    (slot.overseasRecruitOk === '可' ||
      /海外招へい\s*(?:可|OK|○|〇)|海外から応募可|海外OK/i.test(combinedText));

  const trialM =
    (slot.trialPeriodNote && slot.trialPeriodNote.trim()) ||
    (combinedText.match(/(?:試用期間|研修期間)[^\n。]{0,28}(?:アルバイト|パート)/)?.[0] || '');
  const hasTrialBaito = Boolean(trialM);
  const trialMonthsM = (slot.trialPeriodNote || combinedText).match(/試用期間\s*(\d+\s*(?:ヶ|か|カ)?月)/);

  const hasSpecificVisaKeywords = /特定活動|技人国|技術・人文知識・国際業務|介護（介護福祉士）|介護福祉士/.test(combinedText);
  const resolvedVisas = resolveKyujinSlotAcceptedVisas(comp, slot);
  const explicitTargetVisa = stripKyujinPdfNoise(slot.targetVisa || '').trim() ||
    (resolvedVisas.length > 0 && !(resolvedVisas.length === 1 && resolvedVisas[0] === '特定技能1号')
      ? resolvedVisas.join(' / ')
      : '');

  if (lang === 'jp') {
    let baseLabel = explicitTargetVisa;
    if (!baseLabel) {
      if (isBaito) {
        baseLabel = 'アルバイト・パート（資格外活動・週28時間以内等）';
      } else if (isFullTime) {
        baseLabel = hasSpecificVisaKeywords
          ? '正社員・特定活動/技人国など'
          : '正社員（ビザ変更・転籍可）';
      } else {
        baseLabel = '特定技能1号';
      }
    } else {
      baseLabel = sanitizeTextForJpOutput(baseLabel);
    }

    const tags: string[] = [];
    if (requiresInJapan && !/国内在住/.test(baseLabel)) {
      tags.push('国内在住のみ');
    } else if (overseasOk && !/海外招へい/.test(baseLabel)) {
      tags.push('海外招へい可');
    }
    if (hasTrialBaito && !/試用期間/.test(baseLabel)) {
      tags.push(
        trialMonthsM
          ? `試用期間${trialMonthsM[1].replace(/\s+/g, '')}アルバイト雇用あり`
          : '試用期間中アルバイト雇用あり'
      );
    }
    return tags.length > 0 ? `${baseLabel}（${tags.join('・')}）` : baseLabel;
  }

  let baseVi = '';
  if (explicitTargetVisa) {
    const cleanVisaVi = sanitizeTextForViOutput(
      explicitTargetVisa
        .replace(/特定技能\s*1\s*号/g, 'Tokutei Ginou số 1')
        .replace(/特定技能\s*2\s*号/g, 'Tokutei Ginou số 2')
        .replace(/特定技能/g, 'Tokutei Ginou')
        .replace(/技術・人文知識・国際業務（技人国）|技術・人文知識・国際業務|技人国/g, 'Kỹ sư / Tri thức nhân văn (技人国)')
        .replace(/介護（介護福祉士）/g, 'Visa Kaigo (介護福祉士)')
        .replace(/特定活動/g, 'Tokutei Katsudo')
        .replace(/永住者/g, 'Vĩnh trú (永住者)')
        .replace(/定住者/g, 'Định cư (定住者)')
        .replace(/留学（資格外活動）|留学/g, 'Du học sinh (留学・資格外活動)')
        .replace(/家族滞在/g, 'Gia đình (家族滞在)')
        .replace(/正社員/g, 'Nhân viên chính thức')
        .replace(/アルバイト・パート|アルバイト|パート/g, 'Baito / Làm thêm')
    );
    baseVi = isBaito
      ? `Baito / Làm thêm${cleanVisaVi ? ` (${cleanVisaVi})` : ''}`
      : isFullTime
      ? `Nhân viên chính thức${cleanVisaVi ? ` (${cleanVisaVi})` : ''}`
      : cleanVisaVi || 'Tokutei Ginou số 1';
  } else if (isBaito) {
    baseVi = 'Baito / Làm thêm';
  } else if (isFullTime) {
    baseVi = hasSpecificVisaKeywords
      ? 'Nhân viên chính thức (Chính quy / Tokutei Katsudo / Kỹ sư)'
      : 'Nhân viên chính thức / Chuyển đổi visa';
  } else {
    baseVi = 'Tokutei Ginou số 1';
  }

  const tagsVi: string[] = [];
  if (requiresInJapan) {
    tagsVi.push('Chỉ tuyển đang ở Nhật');
  } else if (overseasOk) {
    tagsVi.push('Nhận ứng viên từ nước ngoài / Bảo lãnh mới');
  }
  if (hasTrialBaito) {
    const viMonths = trialMonthsM
      ? trialMonthsM[1].replace(/\s+/g, '').replace(/[ヶかカ]月/g, ' tháng')
      : '';
    tagsVi.push(
      viMonths
        ? `Thử việc ${viMonths} đầu ký hợp đồng Baito`
        : 'Có giai đoạn thử việc Baito'
    );
  }
  return tagsVi.length > 0 ? `${baseVi} — ${tagsVi.join(' · ')}` : baseVi;
};

const JOB_CODE_ALPHABET = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ';

const INVALID_JOB_CODE_LABEL_RX =
  /^(?:0+|新規枠|Slot|未設定|未定|要確認|JOB[-_]?\d*|Sheet\d*|求人票.*|更新日|作成日|公開日|掲載日|有効期限|アルバイト|パート|正社員|正職員|契約社員|派遣社員|特定技能\d*号?|技人国|募集中|募集終了|募集停止|採用中|非公開|案件番号|求人番号|会社番号|法人番号|事業所番号|企業名|会社名|法人名|本社|支社|支店|全国|勤務地|勤務先|就業場所|給与|月給|基本給|時給|休日|年間休日|残業|採用|応募|書類選考|面接|一般|新着|該当なし|なし|無|有|可|不可|\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?)$/i;

const isNonCodeJobToken = (
  part: string,
  facilityName = '',
  companyName = '',
  area = ''
): boolean => {
  const p = String(part || '').trim();
  if (!p) return true;
  if (INVALID_JOB_CODE_LABEL_RX.test(p)) return true;
  if (/^(?:更新日|作成日|公開日|掲載日|アルバイト|パート|募集中|募集終了|特定技能|正社員|要確認)/.test(p)) {
    return true;
  }
  if (/-\d+$/.test(p) && p.length > 8) return true;
  if (facilityName && (p === facilityName || p.includes(facilityName) || facilityName.includes(p))) {
    return true;
  }
  const compRoot = stripCorporateAffixes(normalizeKyujinCompanyName(companyName || ''));
  if (compRoot && compRoot.length >= 2 && p.includes(compRoot)) return true;
  if (area && (p === area || p === formatPublicArea(area))) return true;
  if (
    FACILITY_NAME_KEYWORD_RX.test(p) ||
    new RegExp(FACILITY_PREFIX_STRIP_RX.source).test(p)
  ) {
    return true;
  }
  if (new RegExp(`^(?:${PREFECTURE_47_RX_SRC})$`).test(p)) return true;
  return false;
};

export const extractCleanJobCodeToken = (
  rawJobCode = '',
  facilityName = '',
  companyName = '',
  area = ''
): string => {
  const rawCode = stripKyujinPdfNoise(String(rawJobCode || '')).trim();
  if (!rawCode) return '';

  const parts = rawCode
    .split(/\s*[/／|｜]+\s*/)
    .map((p) => p.replace(/^案件(?:番号)?[：:\s#No.]*/i, '').replace(/^#+/, '').trim())
    .filter(Boolean);

  for (const part of parts) {
    if (isNonCodeJobToken(part, facilityName, companyName, area)) continue;
    return part;
  }

  const numM = rawCode.match(/(?:案件|No\.?|#)[ \t]*([0-9]{2,5})/i);
  if (numM && !/^0+$/.test(numM[1])) {
    return numM[1];
  }

  return '';
};

export const generateDeterministicShortJobCode = (
  seedStr = '',
  slotId = '',
  usedCodesLower?: Set<string>
): string => {
  const tail = String(slotId || '')
    .replace(/[^A-Za-z0-9]/g, '')
    .slice(-4)
    .toUpperCase();
  if (
    tail.length === 4 &&
    !/^(?:SLOT|LOT\d|JOB\d|\d{4})$/i.test(tail) &&
    /[A-Z]/.test(tail) &&
    (!usedCodesLower || !usedCodesLower.has(tail.toLowerCase()))
  ) {
    return tail;
  }

  const baseSeed = `${seedStr}::${slotId}`.trim() || 'KYUJIN_SLOT';
  for (let attempt = 0; attempt < 200; attempt += 1) {
    const input = attempt === 0 ? baseSeed : `${baseSeed}#${attempt}`;
    let hash = 2166136261;
    for (let i = 0; i < input.length; i += 1) {
      hash ^= input.charCodeAt(i);
      hash = Math.imul(hash, 16777619);
    }
    let val = hash >>> 0;
    const chars: string[] = [];
    for (let k = 0; k < 4; k += 1) {
      chars.push(JOB_CODE_ALPHABET[val % JOB_CODE_ALPHABET.length]);
      val = Math.floor(val / JOB_CODE_ALPHABET.length);
    }
    // Ensure at least one letter so auto-codes look like e.g. LTC8 rather than numeric 案件番号
    if (!/[A-Z]/.test(chars.join(''))) {
      const letters = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
      chars[0] = letters[(hash >>> 0) % letters.length];
    }
    const candidate = chars.join('');
    if (!usedCodesLower || !usedCodesLower.has(candidate.toLowerCase())) {
      return candidate;
    }
  }

  return (tail || 'JOB1').slice(0, 4).padEnd(4, 'X');
};

export const formatAnonymousJobCodeBadge = (
  comp?: Partial<KyujinCompany> | null,
  slot?: Partial<KyujinSlot> | null
): string => {
  const clean = extractCleanJobCodeToken(
    String(slot?.jobCode || ''),
    String(slot?.facilityName || ''),
    String(comp?.companyName || ''),
    String(slot?.area || '')
  );
  if (clean) {
    return `#${clean}`;
  }
  const deterministic = generateDeterministicShortJobCode(
    `${comp?.id || comp?.companyName || ''}::${slot?.area || ''}::${slot?.facilityName || ''}`,
    String(slot?.slotId || '')
  );
  return `#${deterministic}`;
};

const NATIONALITY_TRANSLATION_MAP: Record<
  string,
  { jp: string; vi: string; en: string; mm: string }
> = {
  ベトナム: { jp: 'ベトナム', vi: 'Việt Nam', en: 'Vietnam', mm: 'ဗီယက်နမ်' },
  ネパール: { jp: 'ネパール', vi: 'Nepal', en: 'Nepal', mm: 'နီပေါ' },
  インドネシア: { jp: 'インドネシア', vi: 'Indonesia', en: 'Indonesia', mm: 'အင်ဒိုနီးရှား' },
  ミャンマー: { jp: 'ミャンマー', vi: 'Myanmar', en: 'Myanmar', mm: 'မြန်မာ' },
  フィリピン: { jp: 'フィリピン', vi: 'Philippines', en: 'Philippines', mm: 'ဖိလစ်ပိုင်' },
  カンボジア: { jp: 'カンボジア', vi: 'Campuchia', en: 'Cambodia', mm: 'ကမ္ဘောဒီးယား' },
  マレーシア: { jp: 'マレーシア', vi: 'Malaysia', en: 'Malaysia', mm: 'မလေးရှား' },
  中国: { jp: '中国', vi: 'Trung Quốc', en: 'China', mm: 'တရုတ်' },
  韓国: { jp: '韓国', vi: 'Hàn Quốc', en: 'South Korea', mm: 'ကိုရီးယား' },
  台湾: { jp: '台湾', vi: 'Đài Loan', en: 'Taiwan', mm: 'ထိုင်ဝမ်' },
  バングラデシュ: { jp: 'バングラデシュ', vi: 'Bangladesh', en: 'Bangladesh', mm: 'ဘင်္ဂလားဒေ့ရှ်' },
  スリランカ: { jp: 'スリランカ', vi: 'Sri Lanka', en: 'Sri Lanka', mm: 'သီရိလင်္ကာ' },
  タイ: { jp: 'タイ', vi: 'Thái Lan', en: 'Thailand', mm: 'ထိုင်း' },
  インド: { jp: 'インド', vi: 'Ấn Độ', en: 'India', mm: 'အိန္ဒိယ' },
  モンゴル: { jp: 'モンゴル', vi: 'Mông Cổ', en: 'Mongolia', mm: 'မွန်ဂိုလီးယား' },
  ウズベキスタン: { jp: 'ウズベキスタン', vi: 'Uzbekistan', en: 'Uzbekistan', mm: 'ဥဇဘက်ကစ္စတန်' },
  ラオス: { jp: 'ラオス', vi: 'Lào', en: 'Laos', mm: 'လာအို' },
};

const buildKyujinNationalityLines = (
  comp: KyujinCompany,
  slot: KyujinSlot,
  lang: 'vi' | 'jp' | 'en' | 'mm'
): string[] => {
  const slotTargets = Array.isArray(slot.targetNationalities) ? slot.targetNationalities : [];
  const compTargets = Array.isArray(comp.targetNationalities) ? comp.targetNationalities : [];
  const rawTargets = slotTargets.length > 0 ? slotTargets : compTargets;
  const targetNats = Array.from(
    new Set(
      rawTargets
        .map((n) => normalizeCanonicalNationality(n))
        .filter((n) => n && !/^(?:不問|全国籍|指定なし)$/i.test(n))
    )
  );
  const targetSet = new Set(targetNats);

  const slotNgConds = Array.isArray(slot.ngConditions) ? slot.ngConditions : [];
  const compNgConds = Array.isArray(comp.ngConditions) ? comp.ngConditions : [];
  const rawNgFromConditions = (slotNgConds.length > 0 ? slotNgConds : compNgConds)
    .filter((tag) => /NG|不可|対象外/i.test(String(tag || '')))
    .map((tag) => normalizeCanonicalNationality(tag))
    .filter(Boolean);

  const slotExcl = Array.isArray(slot.excludedNationalities) ? slot.excludedNationalities : [];
  const compExcl = Array.isArray(comp.excludedNationalities) ? comp.excludedNationalities : [];
  const rawExcluded = [
    ...(slotExcl.length > 0 ? slotExcl : compExcl),
    ...rawNgFromConditions,
  ];
  const excludedNats = Array.from(
    new Set(
      rawExcluded
        .map((n) => normalizeCanonicalNationality(n))
        .filter((n) => n && !targetSet.has(n) && !/^(?:なし|無|特になし)$/i.test(n))
    )
  );

  const tr = (nat: string) => NATIONALITY_TRANSLATION_MAP[nat]?.[lang] || nat;
  const lines: string[] = [];

  if (targetNats.length > 0) {
    const joined = targetNats.map(tr).join(lang === 'jp' ? '、' : ', ');
    if (lang === 'jp') lines.push(`・対象国籍：${joined}のみ`);
    else if (lang === 'vi') lines.push(`・Quốc tịch tiếp nhận: Chỉ nhận ${joined}`);
    else if (lang === 'en') lines.push(`・Target nationality: ${joined} only`);
    else lines.push(`・လက်ခံမည့်နိုင်ငံသား: ${joined} သာ`);
  }

  if (excludedNats.length > 0) {
    const joinedNg = excludedNats.map(tr).join(lang === 'jp' ? '、' : ', ');
    if (lang === 'jp') lines.push(`・NG国籍：${joinedNg}（応募不可）`);
    else if (lang === 'vi') lines.push(`・Quốc tịch hạn chế (NG): Không nhận ${joinedNg}`);
    else if (lang === 'en') lines.push(`・Excluded nationality: ${joinedNg} not accepted`);
    else lines.push(`・လက်မခံသောနိုင်ငံသား (NG): ${joinedNg} မရပါ`);
  }

  return lines;
};

export const buildAnonymousJobPostText = (
  comp: KyujinCompany,
  slot: KyujinSlot,
  lang: 'vi' | 'jp' = 'vi'
): string => {
  const anonJobCode = formatAnonymousJobCodeBadge(comp, slot);
  const empType = slot.employmentType || comp.employmentType || 'Tokutei Ginou (特定技能)';
  const sector = slot.sector || comp.sector || detectSectorFromIndustryOrText(slot.industry || comp.industry);
  const industry = slot.industry || comp.industry || '特定技能';
  const sanitizedAreaInput = anonymizeKyujinTextForCandidate(
    stripKyujinPdfNoise(slot.area || ''),
    comp,
    slot,
    lang,
    { maskCompanyWith: '', maskFacilityWith: '' }
  )
    .replace(/^[（(\s、・:：]+|[）)\s、・:：]+$/g, '')
    .trim();
  const rawPublicArea =
    formatPublicArea(sanitizedAreaInput) || formatPublicArea(slot.area || '') || '';
  const cleanedPublicAreaJp = anonymizeKyujinTextForCandidate(rawPublicArea, comp, slot, 'jp')
    .replace(/(?:当施設|当事業所|当該企業|大手介護施設|Cơ sở tuyển dụng|Doanh nghiệp đối tác)/g, '')
    .replace(/^[（(\s、・/:：]+|[）)\s、・/:：]+$/g, '')
    .trim();
  const publicAreaJp = cleanedPublicAreaJp || '日本国内';
  const publicAreaVi = cleanedPublicAreaJp ? formatPublicAreaForVi(cleanedPublicAreaJp) : 'Nhật Bản';
  const isBaito = /baito|アルバイト|パート/i.test(empType);
  const cleanJobDesc = anonymizeKyujinTextForCandidate(
    sanitizeJobDescriptionForCandidate(slot.jobDescription || ''),
    comp,
    slot,
    lang
  );
  const cleanExpDetail = anonymizeKyujinTextForCandidate(
    stripKyujinPdfNoise(slot.experienceDetail || ''),
    comp,
    slot,
    lang
  );
  const cleanInterview = anonymizeKyujinTextForCandidate(
    stripKyujinPdfNoise(slot.interviewProcess || ''),
    comp,
    slot,
    lang
  );
  const cleanBenefits = anonymizeKyujinTextForCandidate(
    stripKyujinPdfNoise(slot.specialBenefits || ''),
    comp,
    slot,
    lang
  );
  const cleanBonusDetail = anonymizeKyujinTextForCandidate(
    stripKyujinPdfNoise(slot.bonusDetail || ''),
    comp,
    slot,
    lang
  );
  const rawCleanShiftTime = cleanKyujinShiftTimeText(
    anonymizeKyujinTextForCandidate(stripKyujinPdfNoise(slot.shiftTime || ''), comp, slot, lang)
  );
  const shiftTimeWasDurationOnly = isDurationOnlyNotClockShift(rawCleanShiftTime);
  const cleanShiftTime = shiftTimeWasDurationOnly ? '' : rawCleanShiftTime;
  const cleanHolidays = anonymizeKyujinTextForCandidate(
    stripKyujinPdfNoise(slot.holidays || ''),
    comp,
    slot,
    lang
  );
  const cleanOvertimeRaw = sanitizeOvertimeHoursText(
    anonymizeKyujinTextForCandidate(stripKyujinPdfNoise(slot.overtimeHours || ''), comp, slot, lang)
  );
  const cleanOvertime =
    cleanOvertimeRaw ||
    (shiftTimeWasDurationOnly ? sanitizeOvertimeHoursText(rawCleanShiftTime) : '');
  const cleanCommute = anonymizeKyujinTextForCandidate(
    stripKyujinPdfNoise(slot.commuteAllowance || ''),
    comp,
    slot,
    lang
  );
  const visaEmploymentSummary = anonymizeKyujinTextForCandidate(
    buildVisaAndEmploymentSummary(comp, slot, lang),
    comp,
    slot,
    lang
  );

  const expText =
    lang === 'jp'
      ? formatKyujinExperienceForJp(slot.experienceRequirement, slot.careQualification)
      : sanitizeTextForViOutput(
          slot.experienceRequirement ||
            (slot.careQualification && slot.careQualification !== '不問'
              ? `Ưu tiên có chứng chỉ/kinh nghiệm (${slot.careQualification})`
              : 'Không yêu cầu kinh nghiệm')
        ) || 'Không yêu cầu kinh nghiệm';

  if (lang === 'jp') {
    const repTitleJp = resolveKyujinRepresentativeTitleIndustry(comp, slot);
    const jpSalary = sanitizeTextForJpOutput(slot.salary || '') || '応相談';
    const jpHourly = sanitizeTextForJpOutput(slot.hourlyWage || '');
    const jpNet = sanitizeTextForJpOutput(slot.estimatedNetSalary || '');
    const jpAnnual = sanitizeTextForJpOutput(slot.annualSalary || '');
    const jpCommute = isBoilerplateOrEmptyValue(cleanCommute) ? '' : sanitizeTextForJpOutput(cleanCommute);
    const jpHousing = isBoilerplateOrEmptyValue(slot.housingSupport || '') ? '要確認' : sanitizeTextForJpOutput(slot.housingSupport || '') || '要確認';
    const jpJobDesc = sanitizeTextForJpOutput(cleanJobDesc)
      .replace(/^[・●■◆▶▸★☆※\s/／]+/, '')
      .trim();
    const jpExpDetail = isBoilerplateOrEmptyValue(cleanExpDetail) ? '' : sanitizeTextForJpOutput(cleanExpDetail);
    const jpInterview = isBoilerplateOrEmptyValue(cleanInterview) ? '' : sanitizeTextForJpOutput(cleanInterview);
    const jpBenefits = isBoilerplateOrEmptyValue(cleanBenefits) ? '' : sanitizeTextForJpOutput(cleanBenefits);
    const jpShift = cleanKyujinShiftTimeText(sanitizeTextForJpOutput(cleanShiftTime));
    const jpShiftType = sanitizeTextForJpOutput(slot.shiftType || '');
    const jpHolidays = isBoilerplateOrEmptyValue(cleanHolidays) ? '' : sanitizeTextForJpOutput(cleanHolidays);
    const jpOvertime = isBoilerplateOrEmptyValue(cleanOvertime)
      ? ''
      : sanitizeOvertimeHoursText(sanitizeTextForJpOutput(cleanOvertime));

    const headerTitle = repTitleJp.isGijinkokuOnly
      ? `【求人番号 ${anonJobCode}｜${repTitleJp.jp}】`
      : `【求人番号 ${anonJobCode}｜${sanitizeTextForJpOutput(visaEmploymentSummary)}｜${repTitleJp.jp}】`;

    const jpNightAllowance =
      slot.nightShiftAllowance && !isBoilerplateOrEmptyValue(slot.nightShiftAllowance)
        ? sanitizeTextForJpOutput(slot.nightShiftAllowance)
        : '';
    const jpBonusDetail = cleanBonusDetail ? sanitizeTextForJpOutput(cleanBonusDetail) : '';
    const jpShiftsPerWeek = slot.shiftsPerWeek ? sanitizeTextForJpOutput(slot.shiftsPerWeek) : '';

    const payBulletsJp: string[] = isBaito
      ? [
          jpHourly ? `・時給：${jpHourly}` : `・給与：${jpSalary}`,
          jpCommute ? `・交通費：${jpCommute}` : '',
          jpShiftsPerWeek ? `・勤務日数：${jpShiftsPerWeek}` : '',
        ].filter(Boolean)
      : [
          `・月給（総支給）：${jpSalary}`,
          jpNet && /\d/.test(jpNet) ? `・手取り目安：${jpNet}` : '',
          jpAnnual && /\d/.test(jpAnnual) ? `・想定年収：${jpAnnual}` : '',
          jpNightAllowance ? `・夜勤手当：${jpNightAllowance}` : '',
          slot.bonus === '賞与あり'
            ? `・賞与：あり${jpBonusDetail ? `（${jpBonusDetail}）` : ''}`
            : slot.bonus === '賞与なし'
            ? `・賞与：なし${jpBonusDetail ? `（${jpBonusDetail}）` : ''}`
            : '',
          jpCommute ? `・交通費：${jpCommute}` : '',
        ].filter(Boolean);

    const timeBulletsJp: string[] = [
      `・勤務時間：${
        jpShift
          ? `${jpShift}${jpShiftType ? `（${jpShiftType}）` : ''}`
          : jpShiftType
          ? `${jpShiftType}・応相談`
          : 'シフト制・応相談'
      }`,
      hasNumericOvertimeValue(jpOvertime) ? `・残業：${jpOvertime}` : '',
      `・休日：${jpHolidays || 'シフト・応相談'}`,
    ].filter(Boolean);

    const { insuranceLabel, otherBenefits } = extractInsuranceAndOtherBenefitsForJp(
      jpBenefits,
      sanitizeTextForJpOutput(slot.jobDescription || '')
    );

    const reqBulletsJp: string[] = [
      `・住宅・寮：${jpHousing}`,
      insuranceLabel ? `・加入保険：${insuranceLabel}` : '',
      jpInterview ? `・選考フロー：${jpInterview}` : '',
      otherBenefits && otherBenefits.length >= 2 ? `・福利厚生・特典：${otherBenefits}` : '',
    ].filter(Boolean);

    const jpNationalityLines = buildKyujinNationalityLines(comp, slot, 'jp');
    const rawAssembledJp = [
      `📢 ${headerTitle}`,
      `📍 勤務地：${sanitizeTextForJpOutput(publicAreaJp) || '日本国内'}`,
      '',
      '💼 仕事内容',
      `・${jpJobDesc || '面談時に詳しくご説明いたします。'}`,
      `・経験：${expText}${jpExpDetail && jpExpDetail !== expText ? `（${jpExpDetail}）` : ''}`,
      `・日本語：${sanitizeTextForJpOutput(slot.minJlpt || '') || '応相談'}`,
      ...jpNationalityLines,
      '',
      '💰 給与・待遇',
      ...payBulletsJp,
      '',
      '⏰ 勤務時間・休日',
      ...timeBulletsJp,
      '',
      '✅ 寮・特典・選考',
      ...reqBulletsJp,
      '',
      'ご興味がございましたら、ぜひお気軽にお返信ください！',
    ].join('\n');

    const anonymizedJp = anonymizeKyujinTextForCandidate(rawAssembledJp, comp, slot, 'jp', {
      preservePipes: true,
      preserveTokens: [anonJobCode],
    });
    return anonymizedJp
      .split('\n')
      .map((line) => (hasVietnameseLeakage(line) ? sanitizeTextForJpOutput(stripVietnameseParentheticals(line)) : line))
      .join('\n');
  }

  // VIETNAMESE OUTPUT (100% Vietnamese, zero JP leaks, mobile-friendly bullet layout)
  const repTitleVi = resolveKyujinRepresentativeTitleIndustry(comp, slot);
  const jobDescSummaryVi = translateJobDescriptionToVi(
    cleanJobDesc,
    sector,
    industry,
    slot.facilityType || ''
  );

  const cleanRecruitVi = sanitizeTextForViOutput(slot.recruitCount || '');
  const cleanNetVi = sanitizeTextForViOutput(slot.estimatedNetSalary || '');
  const cleanAnnualVi = sanitizeTextForViOutput(slot.annualSalary || '');
  const cleanCommuteVi = isBoilerplateOrEmptyValue(cleanCommute)
    ? ''
    : sanitizeTextForViOutput(cleanCommute);
  const rawExpDetailVi = isBoilerplateOrEmptyValue(cleanExpDetail)
    ? ''
    : sanitizeTextForViOutput(cleanExpDetail);
  const cleanExpDetailVi =
    rawExpDetailVi &&
    !expText.toLowerCase().includes(rawExpDetailVi.toLowerCase()) &&
    !rawExpDetailVi.toLowerCase().includes(expText.toLowerCase())
      ? rawExpDetailVi
      : '';
  const cleanInterviewVi = isBoilerplateOrEmptyValue(cleanInterview)
    ? ''
    : sanitizeTextForViOutput(cleanInterview);
  const cleanBenefitsVi = isBoilerplateOrEmptyValue(cleanBenefits)
    ? ''
    : sanitizeTextForViOutput(cleanBenefits);
  const cleanHousingVi =
    sanitizeTextForViOutput(slot.housingSupport || '') || 'Xác nhận khi phỏng vấn';
  const cleanBonusDetailVi = isBoilerplateOrEmptyValue(cleanBonusDetail)
    ? ''
    : sanitizeTextForViOutput(cleanBonusDetail);
  const cleanSalaryVi =
    sanitizeTextForViOutput(slot.salary || '') || 'Trao đổi khi phỏng vấn';
  const cleanHourlyVi = sanitizeTextForViOutput(slot.hourlyWage || '');
  const cleanNightVi = isBoilerplateOrEmptyValue(slot.nightShiftAllowance || '')
    ? ''
    : sanitizeTextForViOutput(slot.nightShiftAllowance || '');
  const cleanJlptVi = sanitizeTextForViOutput(slot.minJlpt || '') || 'Trao đổi thêm';
  const cleanShiftVi = sanitizeTextForViOutput(cleanShiftTime);
  const cleanShiftTypeVi = sanitizeTextForViOutput(slot.shiftType || '');
  const cleanHolidaysVi = isBoilerplateOrEmptyValue(cleanHolidays)
    ? ''
    : sanitizeTextForViOutput(cleanHolidays);
  const cleanOvertimeVi = isBoilerplateOrEmptyValue(cleanOvertime)
    ? ''
    : sanitizeTextForViOutput(cleanOvertime);

  const viNationalityLines = buildKyujinNationalityLines(comp, slot, 'vi');
  const workBullets: string[] = [
    `• ${jobDescSummaryVi}`,
    `• Kinh nghiệm: ${expText}${cleanExpDetailVi ? ` — ${cleanExpDetailVi}` : ''}`,
    `• Tiếng Nhật: ${cleanJlptVi}`,
    ...viNationalityLines,
    cleanRecruitVi ? `• Số lượng tuyển: ${cleanRecruitVi}` : '',
  ].filter(Boolean);

  const payBullets: string[] = isBaito
    ? [
        cleanHourlyVi
          ? `• Lương giờ: ${cleanHourlyVi}`
          : `• Mức lương: ${cleanSalaryVi}`,
        cleanCommuteVi && /\d|hỗ trợ theo thực tế|hỗ trợ toàn bộ/i.test(cleanCommuteVi)
          ? `• Hỗ trợ đi lại: ${cleanCommuteVi}`
          : '',
        slot.shiftsPerWeek ? `• Số buổi làm: ${sanitizeTextForViOutput(slot.shiftsPerWeek)}` : '',
      ].filter(Boolean)
    : [
        `• Lương cơ bản / Tổng nhận: ${cleanSalaryVi}`,
        cleanNetVi && /\d/.test(cleanNetVi) ? `• Thực nhận dự kiến: ${cleanNetVi}` : '',
        cleanAnnualVi && /\d/.test(cleanAnnualVi) ? `• Thu nhập năm dự kiến: ${cleanAnnualVi}` : '',
        cleanNightVi && /\d/.test(cleanNightVi) ? `• Phụ cấp ca đêm: ${cleanNightVi}` : '',
        slot.bonus === '賞与あり'
          ? `• Thưởng: Có${cleanBonusDetailVi ? ` (${cleanBonusDetailVi})` : ''}`
          : slot.bonus === '賞与なし'
          ? `• Thưởng: Không${cleanBonusDetailVi ? ` (${cleanBonusDetailVi})` : ''}`
          : '',
        cleanCommuteVi && /\d|hỗ trợ theo thực tế|hỗ trợ toàn bộ/i.test(cleanCommuteVi)
          ? `• Hỗ trợ đi lại: ${cleanCommuteVi}`
          : '',
      ].filter(Boolean);

  const hasNumericOvertimeVi = Boolean(cleanOvertimeVi && /\d/.test(cleanOvertimeVi));
  const otWithUnitVi =
    cleanOvertimeVi && !/tháng|ngày|tuần/i.test(cleanOvertimeVi)
      ? `${cleanOvertimeVi}/tháng`
      : cleanOvertimeVi;

  const timeBullets: string[] = cleanShiftVi
    ? [
        `• Giờ làm việc: ${cleanShiftVi}`,
        cleanShiftTypeVi ? `• Hình thức ca: ${cleanShiftTypeVi}` : '',
        cleanHolidaysVi ? `• Ngày nghỉ: ${cleanHolidaysVi}` : '',
        cleanOvertimeVi && /\d|không/i.test(cleanOvertimeVi)
          ? `• Tăng ca: ${hasNumericOvertimeVi ? otWithUnitVi : cleanOvertimeVi}`
          : '',
      ].filter(Boolean)
    : [
        hasNumericOvertimeVi
          ? `• Giờ làm việc: Theo ca / Trao đổi khi phỏng vấn (Tăng ca TB: ${otWithUnitVi})`
          : `• Giờ làm việc: ${cleanShiftTypeVi || 'Theo ca / Trao đổi khi phỏng vấn'}`,
        cleanHolidaysVi ? `• Ngày nghỉ: ${cleanHolidaysVi}` : '',
        !hasNumericOvertimeVi && cleanOvertimeVi && /không/i.test(cleanOvertimeVi)
          ? `• Tăng ca: ${cleanOvertimeVi}`
          : '',
      ].filter(Boolean);

  const reqBullets: string[] = [
    `• Nhà ở / KTX: ${cleanHousingVi}`,
    cleanInterviewVi ? `• Hình thức phỏng vấn: ${cleanInterviewVi}` : '',
    cleanBenefitsVi && cleanBenefitsVi.length >= 3
      ? `• Phúc lợi khác: ${cleanBenefitsVi}`
      : '',
  ].filter(Boolean);

  const assembledVi = [
    repTitleVi.isGijinkokuOnly
      ? `📢 [MÃ ĐƠN ${anonJobCode}] ${repTitleVi.vi}`
      : `📢 [MÃ ĐƠN ${anonJobCode} | ${visaEmploymentSummary}] ${repTitleVi.vi}`,
    `📍 Khu vực làm việc: ${publicAreaVi}`,
    '',
    '💼 Công việc',
    ...workBullets,
    '',
    '💰 Thu nhập & Chế độ',
    ...payBullets,
    '',
    '⏰ Thời gian & Ngày nghỉ',
    ...timeBullets,
    '',
    '✅ Yêu cầu & Phỏng vấn',
    ...reqBullets,
    '',
    'Bạn xem qua nếu thấy phù hợp thì nhắn lại để mình sắp xếp hỗ trợ nhé!',
  ].join('\n');

  return anonymizeKyujinTextForCandidate(assembledVi, comp, slot, 'vi', {
    preservePipes: true,
    preserveTokens: [anonJobCode],
  });
};

export const buildCandidateFacingAnonymousIntroCopy = (
  comp: KyujinCompany,
  slot: KyujinSlot
): string => {
  const viText = buildAnonymousJobPostText(comp, slot, 'vi');
  const jpText = buildAnonymousJobPostText(comp, slot, 'jp');
  return [
    '================ 🇻🇳 TIẾNG VIỆT ================',
    viText,
    '',
    '================ 🇯🇵 日本語 ================',
    jpText,
  ].join('\n');
};

export interface KyujinSlotCandidateMatchItem {
  candidate: Candidate;
  score: number;
  reasons: string[];
  industryMatched: boolean;
  areaMatched: boolean;
}

export interface KyujinSlotCandidateMatchSummary {
  matchedCandidates: KyujinSlotCandidateMatchItem[];
  excludedByJlptCount: number;
  excludedByNationalityCount: number;
  totalActivePool: number;
}

const CLOSED_OR_HIRED_MATCH_STATUS_RX =
  /^(?:内定済み?|入社手続き中|入社済み|入社済み（他部署引継ぎ完了）|他社決定|辞退|辞退（連絡途絶）|連絡途絶（対応終了）|見送り（面談前）|面談後・提案不可|不合格|お見送り)$/;

export const findMatchingCandidatesForKyujinSlot = (
  comp: KyujinCompany,
  slot: KyujinSlot,
  candidates: Candidate[],
  lang: 'vi' | 'jp' = 'jp'
): KyujinSlotCandidateMatchSummary => {
  const activePool = (candidates || []).filter((c) => {
    const st = String(c.progressStatus || '').trim();
    return !CLOSED_OR_HIRED_MATCH_STATUS_RX.test(st);
  });

  const singleSlotComp: KyujinCompany = {
    ...comp,
    recruitmentStatus: '募集中',
    areaBreakdown: [{ ...slot, recruitmentStatus: '募集中' }],
  };

  const slotConds = extractNormalizedKyujinConditions({
    text: `${comp.companyName || ''} ${slot.jobDescription || ''} ${slot.experienceDetail || ''} ${slot.careQualification || ''} ${slot.facilityType || ''}`,
    minJlpt: slot.minJlpt,
    employmentType: slot.employmentType || comp.employmentType,
    existingTargetNationalities: [
      ...(comp.targetNationalities || []),
      ...(slot.targetNationalities || []),
    ],
    existingExcludedNationalities: [
      ...(comp.excludedNationalities || []),
      ...(slot.excludedNationalities || []),
    ],
    existingExcludedGenders: [
      ...(comp.excludedGenders || []),
      ...(slot.excludedGenders || []),
    ],
    existingRequiresInJapan: Boolean(comp.requiresInJapan || slot.requiresInJapan),
    existingRequiresTokutei: Boolean(comp.requiresTokutei || slot.requiresTokutei),
    existingRequiredConditions: slot.requiredConditions,
    existingNgConditions: [...(comp.ngConditions || []), ...(slot.ngConditions || [])],
  });
  const reqJlptScore = jlptRank(slot.minJlpt || '要確認');

  const matchedCandidates: KyujinSlotCandidateMatchItem[] = [];
  let excludedByJlptCount = 0;
  let excludedByNationalityCount = 0;

  for (const cand of activePool) {
    const candNat = normalizeCanonicalNationality(cand.nationality || '');
    const natBlocked =
      (slotConds.targetNationalities.length > 0 &&
        (!candNat || !slotConds.targetNationalities.includes(candNat))) ||
      (Boolean(candNat) && slotConds.excludedNationalities.includes(candNat));

    const evalRes = evaluateCandidateKyujinMatches(cand, [singleSlotComp], lang);
    const hit = evalRes.matches[0];
    if (hit) {
      const candJlptScore = jlptRank(cand.jlpt);
      const jlptBlocked =
        reqJlptScore >= 3 && candJlptScore > 0 && candJlptScore < reqJlptScore;
      if (jlptBlocked) {
        excludedByJlptCount += 1;
        continue;
      }
      matchedCandidates.push({
        candidate: cand,
        score: hit.score,
        reasons: hit.reasons,
        industryMatched: Boolean(hit.industryMatched),
        areaMatched: Boolean(hit.areaMatched),
      });
    } else if (natBlocked) {
      // Check if candidate matches the industry & gender/in-Japan when nationality is relaxed
      const relaxedComp: KyujinCompany = {
        ...singleSlotComp,
        targetNationalities: undefined,
        excludedNationalities: undefined,
        areaBreakdown: [
          {
            ...slot,
            recruitmentStatus: '募集中',
            targetNationalities: undefined,
            excludedNationalities: undefined,
            jobDescription: '',
            experienceDetail: '',
            ngConditions: [],
          },
        ],
      };
      const relaxedEval = evaluateCandidateKyujinMatches(cand, [relaxedComp], lang);
      if (relaxedEval.matches.length > 0) {
        excludedByNationalityCount += 1;
      }
    }
  }

  matchedCandidates.sort((a, b) => {
    if (a.areaMatched !== b.areaMatched) return a.areaMatched ? -1 : 1;
    return b.score - a.score;
  });

  return {
    matchedCandidates,
    excludedByJlptCount,
    excludedByNationalityCount,
    totalActivePool: activePool.length,
  };
};

export const buildCandidateAnonJobInviteMessage = (
  person: Partial<Candidate> = {},
  comp: KyujinCompany,
  slot: KyujinSlot,
  lang: 'vi' | 'jp' = 'vi'
): string => {
  const displayName = String(person.fbName || person.name || '').trim();
  const body = buildAnonymousJobPostText(comp, slot, lang);
  if (lang === 'jp') {
    const greeting = displayName
      ? `${displayName}さん、こんにちは！ご希望条件に合いそうな非公開求人がございますのでご案内いたします。`
      : 'こんにちは！ご希望条件に合いそうな非公開求人がございますのでご案内いたします。';
    return `${greeting}\n\n${body}`;
  }
  const greetingVi = displayName
    ? `Chào ${displayName}! Mình gửi bạn thông tin 1 đơn hàng ẩn danh mới rất phù hợp với nguyện vọng của bạn nhé:`
    : 'Chào bạn! Mình gửi bạn thông tin 1 đơn hàng ẩn danh mới rất phù hợp với nguyện vọng của bạn nhé:';
  return `${greetingVi}\n\n${body}`;
};

// ============================================================================
// EXCEL / PDF / DOCX / SECTOR / INDUSTRY EXTRACTION ENGINE
// ============================================================================
const LEGACY_RESTAURANT_SECTOR_RE = /^thực\s*phẩm\s*(?:&|và)\s*dịch\s*vụ\s*ăn\s*uống$/i;

export const formatSectorDisplayLabel = (raw = ''): string => {
  const trimmed = String(raw || '').trim();
  if (!trimmed) return '';
  if (LEGACY_RESTAURANT_SECTOR_RE.test(trimmed)) return 'Nhà hàng';
  return trimmed;
};

export const detectSectorFromIndustryOrText = (industry = '', text = ''): string => {
  const combined = `${industry} ${text}`;
  if (/介護|デイサービス|グループホーム|特養|老健|訪問介護|điều dưỡng|kaigo/i.test(combined)) {
    return 'Kaigo / Điều dưỡng';
  }
  if (/外食|飲食料品製造|レストラン|居酒屋|キッチン|弁当|食品|thực phẩm|nhà hàng|bếp/i.test(combined)) {
    return 'Nhà hàng';
  }
  if (/宿泊|ホテル|旅館|khách sạn|du lịch|lễ tân/i.test(combined)) {
    return 'Khách sạn & Du lịch';
  }
  if (/自動車運送|トラック|ドライバー|配送|vận tải|tài xế|logistics/i.test(combined)) {
    return 'Vận tải & Logistics';
  }
  if (/建設|自動車整備|溶接|機械|xây dựng|cơ khí|bảo dưỡng/i.test(combined)) {
    return 'Xây dựng & Cơ khí';
  }
  if (/素形材|産業機械|電気電子|工場|製造|nhà máy|sản xuất|lắp ráp/i.test(combined)) {
    return 'Sản xuất & Nhà máy';
  }
  if (/ビルクリーニング|清掃|農業|vệ sinh|nông nghiệp/i.test(combined)) {
    return 'Vệ sinh tòa nhà & Nông nghiệp';
  }
  if (/コンビニ|スーパー|小売|アルバイト|パート|baito|làm thêm|combini/i.test(combined)) {
    return 'Bán lẻ / Dịch vụ Baito';
  }
  return 'Sản xuất & Nhà máy';
};

export const detectEmploymentTypeFromText = (text = '', hint = ''): string => {
  const combinedRaw = `${hint} ${text}`;
  // Strip trial-period notes (e.g. "試用期間3ヶ月アルバイト" / "研修期間中時給...") so full-time monthly jobs are NOT misclassified as Baito
  const withoutTrialBaito = combinedRaw.replace(
    /(?:試用期間|研修期間|見習い期間|試用)[^\n。]{0,45}(?:アルバイト|パート|時給[^\n。]{0,20})/gi,
    ' '
  );
  const hasMonthlyOrFullTime =
    /月給|基本給|想定月収|総支給|想定年収|モデル年収|正社員|正職員|社員登用|転籍/i.test(
      withoutTrialBaito
    );
  const hasExplicitTokutei =
    /特定技能|tokutei/i.test(withoutTrialBaito) &&
    !/特定技能\s*(?:不可|NG|対象外)/i.test(withoutTrialBaito);

  if (hasMonthlyOrFullTime) {
    return hasExplicitTokutei
      ? 'Tokutei Ginou (特定技能)'
      : 'Nhân viên chính thức / Chuyển đổi visa (正社員・登用)';
  }
  if (/アルバイト|パート|baito|làm thêm|時給/i.test(withoutTrialBaito) && !hasExplicitTokutei) {
    return 'Baito / Làm thêm (アルバイト・パート)';
  }
  if (/正社員|登用|chuyển đổi visa|nhân viên chính thức/i.test(withoutTrialBaito) && !hasExplicitTokutei) {
    return 'Nhân viên chính thức / Chuyển đổi visa (正社員・登用)';
  }
  if (/アルバイト・パート|baito/i.test(withoutTrialBaito)) {
    return 'Baito / Làm thêm (アルバイト・パート)';
  }
  return 'Tokutei Ginou (特定技能)';
};

export const detectIndustryFromText = (text = '', hint = ''): string => {
  const cleanHint = String(hint || '').trim();
  const cleanText = String(text || '').trim();

  const matchFromSource = (src: string): string => {
    if (!src) return '';
    if (/自動車運送|一般貨物自動車|運送業|運送|トラック|ドライバー|運行|配送|運転手|貨物/.test(src))
      return '自動車運送業';
    if (/外食|飲食業|レストラン|ホール|キッチン|調理|居酒屋|カフェ/.test(src)) return '外食業';
    if (/飲食料品製造|食品加工|弁当|惣菜|製パン|水産加工/.test(src)) return '飲食料品製造業';
    if (/介護|デイサービス|グループホーム|老人ホーム|特養|老健|訪問介護|ヘルパー/.test(src))
      return '介護';
    if (/宿泊|ホテル|旅館|フロント|客室/.test(src)) return '宿泊';
    if (/ビルクリーニング|清掃/.test(src)) return 'ビルクリーニング';
    if (/建設|土木|足場|型枠|内装/.test(src)) return '建設';
    if (/自動車整備|メカニック/.test(src)) return '自動車整備';
    if (/農業|耕種|畜産/.test(src)) return '農業';
    if (/コンビニ|スーパー|小売|販売/.test(src)) return 'コンビニ・小売（アルバイト）';
    if (/製造|溶接|機械加工|組立|工場/.test(src))
      return '素形材・産業機械・電気電子情報関連製造業';
    return '';
  };

  const fromHint = matchFromSource(cleanHint);
  if (fromHint) return fromHint;

  const headerSegment = cleanText.slice(0, 260);
  const fromHeader = matchFromSource(headerSegment);
  if (fromHeader) return fromHeader;

  const fromBody = matchFromSource(cleanText);
  return fromBody || '特定技能';
};

export const extractExcelCheckedAnchors = async (
  zip: JSZip
): Promise<Record<string, ExcelAnchor[]>> => {
  const sheetAnchors: Record<string, ExcelAnchor[]> = {};
  if (!zip) return sheetAnchors;

  const ctrlCheckedMap: Record<string, boolean> = {};
  const ctrlFiles = Object.keys(zip.files).filter((f) =>
    /^xl\/ctrlProps\/ctrlProp\d+\.xml$/i.test(f)
  );
  for (const cf of ctrlFiles) {
    try {
      const xml = await zip.files[cf].async('string');
      if (/checked\s*=\s*["'](Checked|1|true)["']/i.test(xml)) {
        ctrlCheckedMap['/' + cf] = true;
        ctrlCheckedMap['../' + cf.replace(/^xl\//, '')] = true;
      }
    } catch {
      // ignore invalid xml
    }
  }

  const sheetFiles = Object.keys(zip.files).filter((f) =>
    /^xl\/worksheets\/sheet\d+\.xml$/i.test(f)
  );
  for (const sf of sheetFiles) {
    try {
      const sheetNameKey = sf.replace(/^xl\/worksheets\//, '').replace(/\.xml$/i, '');
      const relPath = sf.replace(
        /^xl\/worksheets\/(sheet\d+\.xml)$/i,
        'xl/worksheets/_rels/$1.rels'
      );
      if (!zip.files[relPath]) continue;

      const relXml = await zip.files[relPath].async('string');
      const idToTarget: Record<string, string> = {};
      const relRegex = /<Relationship\b[^>]*>/gi;
      let rm: RegExpExecArray | null;
      while ((rm = relRegex.exec(relXml)) !== null) {
        const tag = rm[0];
        const idMatch = tag.match(/\bId\s*=\s*["']([^"']+)["']/i);
        const targetMatch = tag.match(/\bTarget\s*=\s*["']([^"']+)["']/i);
        if (idMatch && targetMatch) {
          idToTarget[idMatch[1]] = targetMatch[1];
        }
      }

      const sheetXml = await zip.files[sf].async('string');
      const checkedShapeIds = new Set<string>();
      const ctrlTagRegex = /<control\b[^>]*>/gi;
      let cm: RegExpExecArray | null;
      while ((cm = ctrlTagRegex.exec(sheetXml)) !== null) {
        const cTag = cm[0];
        const shapeMatch = cTag.match(/\bshapeId\s*=\s*["']([^"']+)["']/i);
        const rIdMatch = cTag.match(/\br:id\s*=\s*["']([^"']+)["']/i);
        if (shapeMatch && rIdMatch) {
          const target = idToTarget[rIdMatch[1]] || '';
          if (ctrlCheckedMap[target] || ctrlCheckedMap['/' + target.replace(/^\.\.\//, 'xl/')]) {
            checkedShapeIds.add(shapeMatch[1]);
          }
        }
      }

      const vmlTargets = Object.values(idToTarget).filter((t) => /vmlDrawing/i.test(t));
      const anchors: ExcelAnchor[] = [];
      for (const vt of vmlTargets) {
        const vmlZipPath = vt.startsWith('/') ? vt.slice(1) : vt.replace(/^\.\.\//, 'xl/');
        if (!zip.files[vmlZipPath]) continue;
        const vmlXml = await zip.files[vmlZipPath].async('string');
        const shapeBlockRegex = /<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/gi;
        let sm: RegExpExecArray | null;
        while ((sm = shapeBlockRegex.exec(vmlXml)) !== null) {
          const attrs = sm[1] || '';
          const body = sm[2] || '';
          const idAttr = attrs.match(/\bid\s*=\s*["']([^"']+)["']/i);
          const spidAttr = attrs.match(/\bo:spid\s*=\s*["']([^"']+)["']/i);
          const numId =
            (idAttr && idAttr[1].match(/(\d+)$/)?.[1]) ||
            (spidAttr && spidAttr[1].match(/(\d+)$/)?.[1]) ||
            '';
          const isExplicitChecked =
            /<x:Checked>\s*(?:1|true|Checked)?\s*<\/x:Checked>/i.test(body) ||
            /<x:Checked\s*\/>/i.test(body);
          if ((numId && checkedShapeIds.has(numId)) || isExplicitChecked) {
            const anchorMatch = body.match(/<x:Anchor>([\s\S]*?)<\/x:Anchor>/i);
            if (anchorMatch) {
              const nums = anchorMatch[1]
                .split(',')
                .map((n) => parseInt(n.trim(), 10))
                .filter((n) => !Number.isNaN(n));
              if (nums.length >= 8) {
                anchors.push({
                  c1: nums[0],
                  r1: nums[2],
                  c2: nums[4],
                  r2: nums[6],
                });
              }
            }
          }
        }
      }
      sheetAnchors[sheetNameKey] = anchors;
    } catch {
      // ignore sheet error
    }
  }
  return sheetAnchors;
};

const extractSingleKaigoFacilityTypeForSlot = (slot: Partial<KyujinSlot> = {}, industry = '') => {
  const combined = `${slot.jobCode || ''} ${slot.area || ''} ${slot.jobDescription || ''}`;
  if (
    industry !== '介護' &&
    !/介護|デイサービス|グループホーム|有料老人ホーム|特別養護老人ホーム|老健|訪問介護/.test(
      combined
    )
  ) {
    return '';
  }
  if (/デイサービス|#CP|CP[^\s]/i.test(combined)) return 'デイサービス';
  if (/グループホーム|#CG|CG[^\s]/i.test(combined)) return 'グループホーム';
  if (/有料老人ホーム/.test(combined)) return '有料老人ホーム';
  if (/特別養護老人ホーム|特養/.test(combined)) return '特別養護老人ホーム';
  if (/介護老人保健施設|老健/.test(combined)) return '老健';
  if (/訪問介護|#ソエルガーデン/.test(combined)) return '訪問介護';
  return '';
};

export const formatFriendlyAiError = (
  err: unknown,
  uiLang: 'vi' | 'jp' = 'vi'
): string => {
  const errObj = err && typeof err === 'object' ? (err as { code?: unknown; status?: unknown }) : {};
  const codeStr = typeof errObj.code === 'string' ? errObj.code : '';
  let msg = err instanceof Error ? err.message : String(err || '');

  // Unwrap JSON error payloads if API returned raw JSON text
  if (msg.trim().startsWith('{')) {
    try {
      const parsed = JSON.parse(msg) as {
        error?: string | { code?: number; message?: string; status?: string };
        message?: string;
      };
      if (typeof parsed.error === 'string' && parsed.error.trim()) {
        msg = parsed.error.trim();
      } else if (parsed.error && typeof parsed.error === 'object' && parsed.error.message) {
        msg = String(parsed.error.message);
      } else if (parsed.message) {
        msg = String(parsed.message);
      }
    } catch {
      // Keep original string for keyword inspection below
    }
  }

  const isQuotaError =
    codeStr === 'GEMINI_QUOTA_EXCEEDED' ||
    errObj.status === 429 ||
    /\b429\b|RESOURCE_EXHAUSTED|quota\s*exceeded|rate[-_\s]?limit|Quota exceeded|limit:\s*20/i.test(
      msg
    );
  if (isQuotaError) {
    return uiLang === 'jp'
      ? 'AI APIの利用上限（429 Quota）に達しました。少し時間をおいて再試行するか、Excel・Word・CSVファイルをご使用ください。'
      : 'AI tạm thời hết lượt gọi (Quota 429). Vui lòng thử lại sau ít phút hoặc dùng file Excel/Word/CSV để đọc trực tiếp không tốn lượt AI.';
  }

  if (codeStr === 'MISSING_GEMINI_KEY' || /GEMINI_API_KEY/i.test(msg)) {
    return uiLang === 'jp'
      ? 'AI APIキーが未設定のため、ローカル抽出モードに切り替えて処理します。'
      : 'Chưa cấu hình GEMINI_API_KEY trên máy chủ, hệ thống sẽ dùng bộ đọc cục bộ.';
  }

  const cleaned = msg
    .replace(/https?:\/\/\S+/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned) {
    return uiLang === 'jp'
      ? '処理中にエラーが発生しました。ファイル形式をご確認ください。'
      : 'Đã xảy ra lỗi khi xử lý dữ liệu. Vui lòng kiểm tra lại.';
  }
  return cleaned.length > 180 ? `${cleaned.slice(0, 177)}...` : cleaned;
};

export const normalizeBonusInfo = (bonus = '', bonusDetail = '', fallbackText = '') => {
  const b = String(bonus || '').trim();
  const d = String(bonusDetail || '').trim();
  const fb = String(fallbackText || '').trim();
  const combined = `${b} ${d} ${fb}`.trim();
  // Strip blank unchecked "無 有 年 回 ヶ月分" boilerplate before matching 無/有
  const cleanedCombined = combined
    .replace(/(?:賞与)?\s*[：:|｜]?\s*無\s+有(?:\s+年\s*回)?(?:\s*ヶ月分)?/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  const hasExplicitFrequency = /年\s*\d+\s*回|\d+(?:,\d+)+\s*円\s*[/／]\s*年|月給に\d+分割加算|\d+(?:\.\d+)?\s*[ヶかカ]月分/.test(
    `${b} ${d}`
  );
  const condMatch = cleanedCombined.match(
    /([^\n。、（）()]{0,20}(?:店長|正社員|登用|業績)[^\n。、（）()]{0,25}賞与[^\n。、（）()]{0,12})/
  );

  // Check ticked 無 / 賞与なし / 退職金・賞与無 BEFORE matching 賞与あり
  if (
    b === '賞与なし' ||
    (!hasExplicitFrequency &&
      (/(?:賞与|ボーナス)[^\n。]{0,16}[☑✓✔■●〇○レ\uF0FE\uF052\u00FE\u00FC]\s*(?:なし|無)(?:\s|$|・|\b)|賞与\s*[：:|｜]\s*(?:無|なし)(?!\s+有)|賞与なし|退職金[・･]?\s*賞与\s*無/.test(
        cleanedCombined
      ) ||
        (Boolean(condMatch) && !/賞与あり\s*（\s*年\s*\d+\s*回/.test(cleanedCombined))))
  ) {
    return {
      bonus: '賞与なし',
      bonusDetail: d || (condMatch ? condMatch[1].trim() : ''),
    };
  }
  if (
    b === '賞与あり' ||
    hasExplicitFrequency ||
    /(?:賞与|ボーナス)[^\n。]{0,16}[☑✓✔■●〇○レ\uF0FE\uF052\u00FE\u00FC]\s*(?:あり|有)(?:\s|$|・|\b)|賞与\s*[：:|｜]?\s*(?:あり|有)(?!\s*無)|ボーナスあり|決算賞与/.test(
      cleanedCombined
    )
  ) {
    const detailMatch = `${d} ${fb}`.match(
      /(?:年\s*\d+\s*回(?:\s*[（(][^）)\n]{1,36}[）)])?(?:[^)\n。、]{0,18}(?=\s+(?:賞与|昇給|夜勤|交通費|$)|[。\n]|$))|\d+(?:\.\d+)?\s*[ヶかカ]月分[^\n。、）)]*|\d+(?:,\d+)*\s*万?円(?:\s*[/／]\s*年)?(?:[^\n。、）)]{0,28}(?:分割加算|支給))?)/
    );
    const rawDetail = d || (detailMatch ? detailMatch[0].trim() : '');
    const openCount = (rawDetail.match(/[（(]/g) || []).length;
    const closeCount = (rawDetail.match(/[）)]/g) || []).length;
    const balancedDetail =
      openCount > closeCount
        ? rawDetail.replace(/[（(][^）)]*$/, (m) => m.replace(/^[（(]/, '・'))
        : rawDetail;
    return {
      bonus: '賞与あり',
      bonusDetail: balancedDetail.replace(/\s+(?:賞与|昇給|夜勤)[\s\S]*$/, '').replace(/^[・\s]+/, '').trim(),
    };
  }
  return { bonus: '要確認', bonusDetail: d || '' };
};

const extractCleanHousingParenDetail = (raw = ''): string => {
  const m = raw.match(/[（(]([^()（）]{2,110})[）)]/);
  if (!m) return '';
  const inner = m[1]
    .replace(/\s+/g, ' ')
    .replace(/^[\s・,、:：]+|[\s・,、:：]+$/g, '')
    .trim();
  if (
    !inner ||
    /^(?:例|あり|有|無|なし|要確認|自社寮|借上げ宿舎|提供無)$/i.test(inner) ||
    /上限\s*円|家賃控除額は実費/.test(inner)
  ) {
    return '';
  }
  return inner;
};

export const normalizeHousingDisplay = (val = ''): string => {
  const s = String(val || '').trim();
  if (!s || s === '⚠️ 要確認' || s === '要確認') return '⚠️ 要確認';
  const detail = extractCleanHousingParenDetail(s);
  const suffix = detail ? `（${detail}）` : '';
  if (/自社寮/.test(s)) return `🏠 自社寮あり${suffix}`;
  if (/借上げ|借り上げ|宿舎/.test(s)) return `🏠 借上げ宿舎あり${suffix}`;
  if (/寮・社宅あり|寮あり|社宅あり/.test(s)) return `🏠 寮・社宅あり${suffix}`;
  if (/提供無|なし|無/.test(s)) return '❌ 提供無';
  return s;
};

const CORPORATE_LEGAL_ENTITY_SOURCE =
  '(?:株式会社|有限会社|合同会社|合資会社|合名会社|医療法人(?:社団|財団)?|社会福祉法人|一般社団法人|一般財団法人|公益社団法人|公益財団法人|特定非営利活動法人|NPO法人|事業協同組合|協同組合|学校法人|宗教法人|（株）|\\(株\\)|（有）|\\(有\\)|（同）|\\(同\\)|Co\\.,?\\s*Ltd\\.?|Ltd\\.?|Inc\\.?|Corp\\.?|Corporation|K\\.K\\.)';

const GENERIC_COMPANY_WORDS = new Set([
  '会社',
  '企業',
  '法人',
  '介護',
  '福祉',
  '運輸',
  '運送',
  '物流',
  '食品',
  '飲食',
  '外食',
  '宿泊',
  'ホテル',
  '建設',
  '製造',
  '工業',
  '産業',
  '施設',
  '事業所',
  'サービス',
  'ジャパン',
  'japan',
  'グループ',
  'ホールディングス',
  'コーポレーション',
  'サポート',
  'センター',
  'システム',
]);

const GENERIC_JOBCODE_RX =
  /^(?:JOB[-_]?\d+|新規枠|案件\d*|[A-Z]{1,4}[-_]?\d{1,6}|\d+|更新日|作成日|公開日|掲載日|アルバイト|パート|正社員|正職員|特定技能|募集中|募集終了|要確認|未設定|本社|支社|全国|(?:東京|大阪|京都|北海|愛知|埼玉|千葉|神奈川|兵庫|福岡|広島|静岡|宮城|茨城|栃木|群馬|新潟|長野|岐阜|三重|滋賀|奈良|和歌山|岡山|山口|香川|愛媛|熊本|大分|鹿児島|沖縄)[都道府県]?)$/i;

const escapeRegexLiteral = (str: string): string =>
  str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

const BOILERPLATE_COMPANY_BRACKET_RX =
  /特定技能|求人票|関係社外秘|社外秘|取扱注意|極秘|分野|案件|PDF|Excel|Word|最新|確定版|改訂/i;

export const normalizeKyujinCompanyName = (rawName = ''): string => {
  const preClean = String(rawName || '')
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, ' ')
    .replace(/-{2,}\s*(?:Trang|Page|ページ)\s*\d+(?:\s*\/\s*\d+)?\s*-{2,}/gi, ' ')
    .replace(/^\s*(?:企業名|会社名|法人名|運営会社|法人名称)\s*[|｜:：]\s*/i, '')
    .trim();

  // Preserve known file migration for 案件22-特定介護.pdf #1 -> 医療法人社団桐和会（タムスグループ）
  if (/(?:^|\s)案件\s*0?22(?:[-_・\s]*特定介護)?(?:\.pdf)?(?:\s*#\d+)?$/i.test(preClean)) {
    return '医療法人社団桐和会（タムスグループ）';
  }

  // Handle corporate group headers like:
  // "【タムスグループ】 ①医療法人社団桐和会 ②社会福祉法人桐和会 ③社会福祉法人春和会"
  const groupBracketM = preClean.match(/^\s*【([^】]{2,40})】\s*([\s\S]*)/);
  if (groupBracketM) {
    const groupLabel = groupBracketM[1].trim();
    const restAfterGroup = groupBracketM[2].trim();
    const isGroupHeader =
      !BOILERPLATE_COMPANY_BRACKET_RX.test(groupLabel) &&
      (/グループ|ホールディングス|HD|Group/i.test(groupLabel) ||
        /[①-⑳]/.test(restAfterGroup) ||
        new RegExp(CORPORATE_LEGAL_ENTITY_SOURCE, 'i').test(restAfterGroup));

    if (isGroupHeader && restAfterGroup) {
      const entityChunks = restAfterGroup
        .replace(/[|｜]+/g, ' ')
        .split(/(?=[①-⑳])|\r?\n/)
        .map((chunk) =>
          chunk
            .replace(/^[①-⑳・\-\s]+/, '')
            .replace(
              /(?:^|\s)(?:代表(?:者|取締役|社員)?(?:名|氏名)?|理事長|施設長|更新日|作成日|法人番号|事業所番号|求人番号|案件番号)(?=\s*[|｜:：]|\s+\S|$).*$/i,
              ''
            )
            .trim()
        )
        .filter(Boolean);
      const firstLegal =
        entityChunks.find((c) => new RegExp(CORPORATE_LEGAL_ENTITY_SOURCE, 'i').test(c)) ||
        entityChunks[0] ||
        '';
      const cleanedEntity = firstLegal
        .replace(new RegExp(`^(${CORPORATE_LEGAL_ENTITY_SOURCE}[^\\s②-⑳]{1,28})[\\s\\S]*$`), '$1')
        .replace(/[。、・\s]+$/, '')
        .trim();
      if (cleanedEntity) {
        return cleanedEntity.includes(groupLabel)
          ? cleanedEntity
          : `${cleanedEntity}（${groupLabel}）`;
      }
    }
  }

  let s = preClean
    .replace(/\.(?:pdf|xlsx?|docx?|csv|txt|png|jpe?g|webp)(?=\s*(?:#\d+|$))/gi, '')
    .replace(/^\s*(?:【[^】]{2,60}】|\[[^\]]{2,60}\]|\([^)]{2,40}分野[^)]*\)|（[^）]{2,40}分野[^）]*）)+/g, ' ')
    .replace(/^\s*(?:特定技能)?求人票(?:\s*[（(][^）)\n]{0,36}[）)])?[\s_・\-:：]*/i, '')
    .replace(/^\s*(?:企業名|会社名|法人名|運営会社|法人名称)\s*[|｜:：]\s*/i, '')
    .replace(/[（(]\s*(?:代表(?:者|取締役)?|更新日|法人番号)[^)）]*[)）]/gi, '')
    .replace(/[|｜]+/g, ' ')
    .replace(
      /(?:^|\s)(?:代表(?:者|取締役|社員)?(?:名|氏名)?|理事長|施設長|更新日|作成日|法人番号|事業所番号|求人番号|案件番号)(?=\s*[|｜:：]|\s+\S|$).*$/i,
      ''
    )
    .replace(/\s*代表者.*$/i, '')
    .replace(/(?:御中|様)(?:[\s_・\-]*(?:\d{6,8}|\d{4}[-_年]\d{1,2}[-_月]\d{1,2}日?|[（(]\d+[）)]|v\d+|ver\.?\d+|最新|確定版|改訂版?|コピー|copy))*$/gi, '')
    .replace(/[\s_・\-]+(?:\d{8}|\d{6}|\d{4}[-_/]\d{1,2}[-_/]\d{1,2})(?:[\s_・\-]*[（(]?\d+[）)]?)?$/g, '')
    .replace(/[\s_・\-]+(?:最新|改訂版?|確定版?|コピー|copy|[（(]\d+[）)])$/gi, '')
    .replace(/\s+/g, ' ')
    .trim();

  // Strip stray trailing #1/#2 only when prefix looked like a filename fallback
  if (/^(?:案件\d+|求人票)/i.test(preClean) || /\.(?:pdf|xlsx?|docx?)/i.test(preClean)) {
    s = s.replace(/\s+#\d+$/g, '').trim();
  }

  s = s.replace(/^[\s_|｜\-–—•●■◆:：]+|[\s_|｜\-–—•●■◆:：]+$/g, '').trim();
  return s;
};

export const stripKyujinPdfNoise = (
  rawText = '',
  options?: { preservePipes?: boolean }
): string => {
  const base = stripKyujinFormBoilerplate(sanitizeExcelFloatText(String(rawText || '')));
  if (!base) return '';
  let out = base
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, ' ')
    .replace(/-{2,}\s*(?:Trang|Page|ページ)\s*\d+(?:\s*\/\s*\d+)?\s*-{2,}/gi, ' ')
    .replace(/(?:^|[\s\n|｜])(?:Trang|Page|ページ)\s*\d+\s*\/\s*\d+(?=$|[\s\n|｜])/gim, ' ')
    .replace(/(?:^|[\s\n|｜])(?:求\s*人\s*内\s*容|会\s*社\s*概\s*要|募\s*集\s*要\s*項)(?=$|[\s\n|｜:：])/g, ' ')
    .replace(/(?:^|[\s\n|｜])(?:関係社外秘|社外秘|取扱注意|極秘)(?=$|[\s\n|｜。、])/g, ' ')
    .replace(/写真掲載許可(?:を)?(?:もらう|取得|要|確認)?[^\n。]*/g, ' ')
    .replace(
      /(?:^|[\s\n|｜])求人票(?:\s*[（(][^）)\n]{0,24}[）)])?(?=$|[\s\n|｜])/g,
      ' '
    );
  if (!options?.preservePipes) {
    out = out.replace(/(?:就業時間|勤務時間)\s*(?:[：:|｜]\s*|\s+)/g, '');
  }
  out = out
    .replace(/[■●◆]\s*(?:夜間|介護|業務|清掃|調理|接客|作業|管理|補助)?$/g, '')
    .replace(
      /(?:^|[\s\n|｜])(?:更新日|作成日|公開日|掲載日)\s*[|｜:：]\s*(?:\d{4}[年\/\-]\d{1,2}[月\/\-]\d{1,2}日?|[令和平成]\d+年\d{1,2}月\d{1,2}日?|[^\s|｜\n]{1,24})/gi,
      ' '
    )
    .replace(
      /[（(\[【]\s*(?:代表(?:者|取締役|社員)?(?:名|氏名)?|理事長|施設長|管理者(?:名)?|採用担当(?:者)?|担当(?:者)?(?:名|氏名)?)\s*(?:[|｜:：]\s*|\s+)[^)）】\]]{1,36}[)）】\]]/gi,
      ' '
    )
    .replace(
      /(?:^|[\s\n|｜。、,，])(?:代表(?:者|取締役|社員)?(?:名|氏名)?|理事長|施設長|管理者(?:名)?|採用担当(?:者)?|担当者(?:名|氏名)?|担当(?=\s*[|｜:：]))\s*(?:[|｜:：]\s*|\s+)[^\s|｜\n。、)）】\]]{1,16}(?:[ \u3000]+(?!(?:主な|仕事|業務|勤務|施設|介護|給与|待遇|休日|時間|募集|応募|資格|経験|福利|手当|詳細|特徴|条件|内容|食事|入浴|排泄|送迎|調理|配送|清掃|製造|接客|店舗))[^\s|｜\n。、)）】\]]{1,14})?/gi,
      ' '
    )
    .replace(/[（(]\s*[)）]/g, ' ')
    .replace(
      /(?:^|[\s\n|｜])(?:法人番号|事業所番号|求人番号|案件番号|会社番号)\s*[|｜:：]\s*[A-Za-z0-9\-ー一-龠ァ-ヶー]{1,28}/gi,
      ' '
    )
    .replace(
      /(?:^|[\s\n|｜])(?:本社所在地|企業所在地|所在地)\s*[|｜:：]\s*〒?\s*\d{3}-\d{4}[^\n|｜]{0,60}/gi,
      ' '
    )
    .replace(/[|｜]\s*[-:]{2,}(?:\s*[|｜]\s*[-:]{2,})*\s*[|｜]?/g, ' ');
  if (!options?.preservePipes) {
    out = out.replace(/\s*[|｜]+\s*/g, ' ');
  }
  return out
    .replace(/[ \t]{2,}/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
};

const JOB_DESC_TRAILING_GARBAGE_RX =
  /(?:求\s*人(?=\s|$|[：:|｜条件数内容票])|求人条件|求人数|性別不問|年齢(?=\s|[：:|｜不問制限満歳代]|$)|日本語レベル|日本語能力|総支給(?:額)?|手取り(?:目安)?|締め日|支払日|基本給|想定月収|想定年収|モデル年収|主な事業内容|会社概要|就業時間|勤務時間|休憩時間|受動喫煙|試用期間|選考方法|選考フロー|面接回数|応募書類|連絡先|電話番号|FAX|メールアドレス|社会保険(?:加入)?|加入保険)[\s\S]*$/i;

export const cleanKyujinShiftTimeText = (raw = ''): string => {
  const s = stripKyujinPdfNoise(String(raw || ''))
    .replace(/(?:就業時間|勤務時間)\s*[：:|｜\s]*/g, '')
    .replace(/\s*[/／]+\s*(?=[/／]|$)/g, '')
    .replace(/^[\s/／・|｜、,：:]+|[\s/／・|｜、,：:]+$/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();
  if (!s || /^[/／・|｜、,\-]+$/.test(s)) return '';
  return s;
};

export const sanitizeOvertimeHoursText = (raw = ''): string => {
  const strippedQuestion = String(raw || '').replace(
    /[^\n|｜]*はあるか[、,]?\s*あれば[^\n|｜]*/g,
    ''
  );
  const s = stripKyujinPdfNoise(strippedQuestion)
    .replace(/^(?:月平均残業時間|平均残業時間|残業時間|時間外労働(?:時間)?|残業)\s*[：:|｜\s]*/i, '')
    .replace(/^[\s/／・|｜、,：:]+|[\s/／・|｜、,：:]+$/g, '')
    .trim();
  if (!s) return '';
  if (/^(?:代|手当|の有無|割増|支給|別途|含む|あり|有|円|分|時間|何時間か|あるか|記載|要確認|応相談|不明|未定|[-ー〜・/／]+)$/i.test(s)) {
    return '';
  }
  if (/^(?:代|手当|の有無|割増)/.test(s) || /はあるか|あれば何時間/.test(s)) return '';
  if (/(?:残業代|固定残業代)/.test(s) && !/(?:時間|h\b)/i.test(s)) return '';
  if (s.length <= 1 && !/[0-9０-９無]/.test(s)) return '';
  return s;
};

const hasNumericOvertimeValue = (raw = ''): boolean => {
  const cleaned = sanitizeOvertimeHoursText(raw);
  if (!cleaned) return false;
  const asciiDigits = cleaned.replace(/[０-９]/g, (c) =>
    String.fromCharCode(c.charCodeAt(0) - 0xfee0)
  );
  if (!/\d/.test(asciiDigits)) return false;
  if (/^\s*[0-9,，]+\s*円\s*$/.test(asciiDigits)) return false;
  return true;
};

const extractInsuranceAndOtherBenefitsForJp = (
  benefitsRaw = '',
  extraRaw = ''
): { insuranceLabel: string; otherBenefits: string } => {
  const cleanBenefits = stripKyujinFormBoilerplate(String(benefitsRaw || '')).trim();
  const cleanExtra = stripKyujinFormBoilerplate(String(extraRaw || '')).trim();
  const combined = `${cleanBenefits} ${cleanExtra}`.trim();

  let insuranceLabel = '';
  const detailMatch = combined.match(
    /(?:各種)?社会保険完備(?:\s*[（(][^）)\n]{2,36}[）)])?|社保完備|((?:健康|厚生|雇用|労災)(?:保険|年金)?(?:[・、,\s]+(?:健康|厚生|雇用|労災)(?:保険|年金)?){1,3})/
  );
  if (detailMatch) {
    insuranceLabel = detailMatch[0].replace(/\s+/g, '').trim();
  } else if (/社会保険(?:あり|加入)/.test(combined)) {
    insuranceLabel = '社会保険あり';
  }

  let otherBenefits = cleanBenefits;
  if (insuranceLabel) {
    otherBenefits = otherBenefits
      .replace(
        /(?:各種)?社会保険完備(?:\s*[（(][^）)\n]{2,36}[）)])?|社保完備|社会保険(?:あり|加入)|(?:健康|厚生|雇用|労災)(?:保険|年金)?(?:[・、,\s]+(?:健康|厚生|雇用|労災)(?:保険|年金)?){1,3}/g,
        ''
      )
      .replace(/^[\s、・,/／|｜]+|[\s、・,/／|｜]+$/g, '')
      .replace(/[、・,]{2,}/g, '・')
      .trim();
  }

  return { insuranceLabel, otherBenefits };
};

export const sanitizeJobDescriptionForCandidate = (desc = ''): string => {
  const rawStr = String(desc || '')
    .replace(/\u3000/g, ' ')
    .replace(/(?:^|[\s\n|｜])(?:求\s*人\s*内\s*容|会\s*社\s*概\s*要|募\s*集\s*要\s*項)(?=$|[\s\n|｜:：])/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!rawStr) return '';

  // 1. If a polluted string contains an explicit "主な仕事内容 / 仕事内容 / 業務内容" section, slice strictly from AFTER it!
  const explicitJobMarker = rawStr.match(
    /(?:主な仕事内容|仕事内容|業務内容)\s*[：:|｜\s]+([\s\S]+)/
  );
  let targetText = explicitJobMarker ? explicitJobMarker[1] : rawStr;

  // 2. If there was NO explicit job-content marker and the text starts with / is dominated by Kyujin sheet headers or 会社概要/事業内容, reject it cleanly!
  const headerBannerPollutedRx =
    /^(?:\s*(?:特定技能\s*[12]?\s*号?|在留資格|関係社外秘|社外秘|海外招へい|求人票|求\s*人(?:条件|数|内容|詳細)?|性別不問|年齢(?:制限|不問)?|日本語レベル|総支給|手取り|締め日|支払日|基本給|案件番号|企業名|会社名|代表者|法人番号|事業所番号|所在地|本社所在地|TEL|FAX|設立|資本金|従業員数|ホームページ|URL|会社概要|主な事業内容|事業内容)(?=$|[\s:：|｜]))/i;
  if (!explicitJobMarker && headerBannerPollutedRx.test(targetText.trim())) {
    return '';
  }

  // Strip stray leading lines if a company overview header slipped in
  targetText = targetText
    .replace(/(?:^|\n)\s*(?:会社概要|主な事業内容|事業内容)\s*[：:|｜\s][^\n]*/g, '\n')
    .replace(
      /(?:^|\n)\s*(?:海外招へい\s*(?:可|不可)?|特定技能\s*[12]?\s*号?\s*求人票?|在留資格\s*[：:|｜]?\s*[^\n]*|所在地\s*[：:|｜]?[^\n]*|TEL\s*[：:|｜]?[^\n]*|FAX\s*[：:|｜]?[^\n]*)/gi,
      '\n'
    )
    .replace(JOB_DESC_TRAILING_GARBAGE_RX, '');

  const cleaned = stripKyujinPdfNoise(targetText);
  return cleaned
    .replace(/(?:家賃控除額は実費を上回る[^\n。]*[。\n]?)/g, '')
    .replace(/(?:写真掲載許可(?:をもらう|取得)[^\n。]*[。\n]?)/g, '')
    .replace(/(?:[※＊]\s*(?:社内用|内部メモ|担当メモ|紹介手数料)[^\n。]*[。\n]?)/g, '')
    .replace(/(?:[（(](?:社内メモ|担当用|内部用)[^)）]*[)）])/g, '')
    .replace(/(?:^|[\s\n])(?:企業名|会社名|代表者|所在地|TEL|FAX|主な事業内容|事業内容)\s*[:：]\s*[^\n]{1,60}/g, ' ')
    .replace(JOB_DESC_TRAILING_GARBAGE_RX, '')
    .replace(/^[・●■◆▶▸★☆※\s/／]+|[\s/／・]+$/g, '')
    .replace(
      /^舗(?=(?:を回る|を巡回|へ(?:の|配送|配達|納品)|に(?:配送|配達|納品)|の(?:巡回|配送|配達|清掃|運営|スタッフ|接客)|で(?:の|勤務|業務|接客)))/,
      '店舗'
    )
    .replace(/\s+/g, ' ')
    .trim();
};

const stripCorporateAffixes = (name: string): string => {
  const leading = new RegExp(`^${CORPORATE_LEGAL_ENTITY_SOURCE}\\s*`, 'i');
  const trailing = new RegExp(`\\s*${CORPORATE_LEGAL_ENTITY_SOURCE}$`, 'i');
  let out = name.trim();
  for (let i = 0; i < 3; i++) {
    out = out.replace(leading, '').replace(trailing, '').trim();
  }
  return out;
};

export const anonymizeKyujinTextForCandidate = (
  rawText = '',
  comp?: Partial<KyujinCompany> | null,
  slot?: Partial<KyujinSlot> | null,
  lang: 'vi' | 'jp' | 'en' = 'vi',
  options?: {
    maskCompanyWith?: string;
    maskFacilityWith?: string;
    preservePipes?: boolean;
    preserveTokens?: string[];
  }
): string => {
  let out = stripKyujinPdfNoise(String(rawText || ''), {
    preservePipes: options?.preservePipes,
  });
  if (!out) return '';

  const preservedMap: Array<{ placeholder: string; token: string }> = [];
  if (Array.isArray(options?.preserveTokens)) {
    options.preserveTokens
      .map((t) => String(t || '').trim())
      .filter(Boolean)
      .sort((a, b) => b.length - a.length)
      .forEach((tok, idx) => {
        const placeholder = `__KJ_PRESERVED_TOK_${idx}__`;
        preservedMap.push({ placeholder, token: tok });
        out = out.replace(new RegExp(escapeRegexLiteral(tok), 'g'), placeholder);
      });
  }

  const isKaigo = /介護|Kaigo|Điều dưỡng/i.test(
    `${slot?.sector || ''} ${comp?.sector || ''} ${slot?.industry || ''} ${comp?.industry || ''}`
  );
  const companyMask =
    options?.maskCompanyWith !== undefined
      ? options.maskCompanyWith
      : lang === 'jp'
      ? '当該企業'
      : lang === 'en'
      ? 'Partner Company'
      : 'Doanh nghiệp đối tác';
  const facilityMask =
    options?.maskFacilityWith !== undefined
      ? options.maskFacilityWith
      : lang === 'jp'
      ? isKaigo
        ? '当施設'
        : '当事業所'
      : lang === 'en'
      ? 'Hiring Facility'
      : 'Cơ sở tuyển dụng';

  const facilityTokens = new Set<string>();
  const companyTokens = new Set<string>();
  const stripPersonalNames = new Set<string>();

  const normComp = normalizeKyujinCompanyName(comp?.companyName || '');
  const isPlaceholderComp =
    !normComp ||
    /^(?:新規取込企業|名称未設定企業|企業名要確認|新規企業)$/i.test(normComp);

  if (!isPlaceholderComp) {
    companyTokens.add(normComp);
    const noSpaceComp = normComp.replace(/\s+/g, '');
    if (noSpaceComp.length >= 2) companyTokens.add(noSpaceComp);

    const root = stripCorporateAffixes(normComp);
    if (root.length >= 2 && !GENERIC_COMPANY_WORDS.has(root.toLowerCase())) {
      companyTokens.add(root);
      const rootNoSpace = root.replace(/\s+/g, '');
      if (rootNoSpace.length >= 2) companyTokens.add(rootNoSpace);
    }

    const parenAliasMatches = normComp.match(/[（(]([^)）]{2,28})[)）]/g) || [];
    for (const m of parenAliasMatches) {
      const inner = m
        .slice(1, -1)
        .replace(/^(?:旧|別名|通称|屋号)[：:\s]*/, '')
        .trim();
      const innerRoot = stripCorporateAffixes(inner);
      if (inner.length >= 2 && !GENERIC_COMPANY_WORDS.has(inner.toLowerCase())) {
        companyTokens.add(inner);
      }
      if (innerRoot.length >= 2 && !GENERIC_COMPANY_WORDS.has(innerRoot.toLowerCase())) {
        companyTokens.add(innerRoot);
      }
    }
  }

  const rawJobCode = stripKyujinPdfNoise(String(slot?.jobCode || '')).trim();
  const explicitFacilityName =
    slot && typeof (slot as Record<string, unknown>).facilityName === 'string'
      ? stripKyujinPdfNoise(String((slot as Record<string, unknown>).facilityName)).trim()
      : '';
  const resolvedCleanCode = extractCleanJobCodeToken(
    rawJobCode,
    explicitFacilityName,
    normComp,
    String(slot?.area || '')
  );
  const resolvedCleanCodeLower = resolvedCleanCode.toLowerCase();

  const isCodeLikeToken = (val: string) => {
    const clean = val.replace(/^#+/, '').trim();
    if (!clean) return true;
    if (resolvedCleanCodeLower && clean.toLowerCase() === resolvedCleanCodeLower) return true;
    if (GENERIC_JOBCODE_RX.test(clean) || /^\d+$/.test(clean) || /^案件(?:番号)?\s*\d*$/i.test(clean)) {
      return true;
    }
    // Alphanumeric short job codes (e.g. RP1H, LTC8, A01) must NEVER be masked as facility names
    if (/^[A-Za-z0-9\-_]{1,12}$/.test(clean)) return true;
    return false;
  };

  const addFacilityCandidate = (candidate: string, fromFacilityField = false) => {
    const t = stripKyujinPdfNoise(String(candidate || '')).trim();
    if (!t) return;
    const checkT = (val: string) =>
      val.length >= 3 &&
      !GENERIC_JOBCODE_RX.test(val) &&
      !/^\d+$/.test(val) &&
      !/^案件(?:番号)?\s*\d*$/i.test(val) &&
      (!resolvedCleanCodeLower || val.replace(/^#+/, '').toLowerCase() !== resolvedCleanCodeLower) &&
      (fromFacilityField || !isCodeLikeToken(val));
    if (checkT(t)) {
      facilityTokens.add(t);
    }
    const noParen = t.replace(/\s*[（(][^）)]*[）)]\s*$/, '').trim();
    if (checkT(noParen)) {
      facilityTokens.add(noParen);
    }
  };

  for (const part of rawJobCode.split(/\s*[/／|｜:：]+\s*/)) {
    addFacilityCandidate(part, false);
  }
  if (explicitFacilityName) {
    addFacilityCandidate(explicitFacilityName, true);
  }

  const compAny = (comp || {}) as Record<string, unknown>;
  for (const key of [
    'representative',
    'representativeName',
    'repName',
    'ceo',
    'contactPerson',
    'pic',
    '代表者',
    '担当者',
  ]) {
    const val = String(compAny[key] ?? '').trim();
    if (val.length >= 2) stripPersonalNames.add(val);
  }

  // 1) Strip explicit personal/representative names, phone, email, URLs
  for (const name of Array.from(stripPersonalNames).sort((a, b) => b.length - a.length)) {
    out = out.replace(new RegExp(escapeRegexLiteral(name), 'g'), '');
  }
  out = out
    .replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, '')
    .replace(/https?:\/\/[^\s)）\]>]+/gi, '')
    .replace(/(?:TEL|FAX|電話|連絡先)?\s*[：:｜|]?\s*0\d{1,4}[-\s(（]\d{1,4}[-\s)）]\d{3,4}/gi, '')
    .replace(/〒\s*\d{3}-?\d{4}/g, '');

  // 2) Replace labeled facility / company lines first
  out = out.replace(
    /(?:施設名|事業所名|店舗名|勤務先名|就業場所名|施設名称)\s*[|｜:：]\s*[^\n、。()（）|｜]{2,80}/g,
    facilityMask
  );
  out = out.replace(
    /(?:企業名|会社名|法人名|運営会社|法人名称)\s*[|｜:：]\s*[^\n、。()（）|｜]{2,80}/g,
    companyMask
  );

  // 3) Replace explicit full company names (with legal affixes) & facility tokens BEFORE root brand patterns
  for (const tok of Array.from(companyTokens)
    .filter((t) => new RegExp(CORPORATE_LEGAL_ENTITY_SOURCE, 'i').test(t))
    .sort((a, b) => b.length - a.length)) {
    const isAscii = /[A-Za-z]/.test(tok);
    const tokCore = isAscii
      ? escapeRegexLiteral(tok).replace(/\\ /g, '\\s*')
      : escapeRegexLiteral(tok);
    const flags = isAscii ? 'gi' : 'g';
    out = out.replace(new RegExp(tokCore, flags), companyMask);
  }

  for (const tok of Array.from(facilityTokens).sort((a, b) => b.length - a.length)) {
    const pattern = /[A-Za-z]/.test(tok)
      ? escapeRegexLiteral(tok).replace(/\\ /g, '\\s*')
      : escapeRegexLiteral(tok);
    const flags = /[A-Za-z]/.test(tok) ? 'gi' : 'g';
    out = out.replace(new RegExp(pattern, flags), facilityMask);
  }

  // 4) Replace known proprietary facility brand patterns (without swallowing generic nouns like 規定/面接/業務/店舗)
  const stopBranchWordLookahead =
    '(?!(?:規定|面接|選考|業務|社員|採用|求人|仕事|研修|説明|案内|での|にて|では|への|との|とは|から|まで|より|など|店舗))';
  out = out.replace(
    new RegExp(
      `(?:ソエルガーデン|ケアパートナー|レストコート|グッドタイムホーム|グランディスタイル)(?:[\\s・-]*(?:${stopBranchWordLookahead}[一-龠ァ-ヶーA-Za-z0-9・ー\\-]){1,14}(?:店(?!舗)|支店|支社|営業所|事業所|工場|倉庫|センター|施設|ホーム|館|院|園|沖縄|読谷|堺|大津|千里丘)?|[\\s・-]*(?:上尾|大宮|川口|越谷|草加|所沢|川越|熊谷|さいたま|春日部|船橋|柏|松戸|市川|千葉|八王子|立川|町田|横浜|川崎|相模原|厚木|名古屋|豊田|大阪|堺|大津|吹田|千里丘|読谷|沖縄|神戸|姫路|京都|福岡|北九州|札幌|仙台|広島|岡山))?`,
      'g'
    ),
    facilityMask
  );
  out = out.replace(
    /[ァ-ヶー]{3,}(?:コート|ホーム|スタイル|リゾート|ホテル|ケア|パーク|ライフ|プラザ|ステージ|ハウス|タワー|スクエア|ガーデン|ヴィラ|テラス|ヒルズ|パレス|メゾン|ハイツ|レジデンス|キッチン|サポート)(?:[\s・\-]*(?:(?!店舗)[一-龠ァ-ヶーA-Za-z0-9・ー\-]{1,12}(?:店(?!舗)|施設|ホーム|館|園)?))?/g,
    facilityMask
  );
  out = out.replace(
    /(?!(?:当|大手|一般|各|同|全|他|この|その|どの))[一-龠ァ-ヶーA-Za-z0-9・ー\-]{2,18}(?:老人福祉施設|福祉施設|特別養護老人ホーム|有料老人ホーム|介護老人保健施設|デイサービス|グループホーム|小規模多機能|認定こども園|こども園|保育園|保育所|幼稚園)/g,
    facilityMask
  );
  out = out.replace(
    /(?:特別養護老人ホーム|有料老人ホーム|介護老人保健施設|老人福祉施設|グループホーム|デイサービス|認定こども園|こども園|保育園|幼稚園)\s*[一-龠ァ-ヶーA-Za-z0-9・ー\-]{1,16}/g,
    facilityMask
  );

  // 5) Replace remaining company root tokens + optional branch suffixes (longest first)
  const branchSuffixSrc =
    '(?:[\\s・-]*(?:(?!店舗)[一-龠ァ-ヶーA-Za-z0-9]{1,10}(?:店(?!舗)|支店|支社|営業所|事業所|工場|倉庫|センター|施設|ホーム|館|院|園)|上尾|大宮|川口|越谷|草加|所沢|川越|熊谷|さいたま|春日部|船橋|柏|松戸|市川|千葉|八王子|立川|町田|横浜|川崎|相模原|厚木|名古屋|豊田|大阪|堺|神戸|姫路|京都|福岡|北九州|札幌|仙台|広島|岡山))?';

  for (const tok of Array.from(companyTokens)
    .filter((t) => !new RegExp(CORPORATE_LEGAL_ENTITY_SOURCE, 'i').test(t))
    .sort((a, b) => b.length - a.length)) {
    const isAscii = /[A-Za-z]/.test(tok);
    const tokCore = isAscii
      ? escapeRegexLiteral(tok).replace(/\\ /g, '\\s*')
      : escapeRegexLiteral(tok);
    const flags = isAscii ? 'gi' : 'g';
    out = out.replace(new RegExp(`${tokCore}${branchSuffixSrc}`, flags), (matched) =>
      matched.length > tok.length ? facilityMask : companyMask
    );
  }

  // 6) Catch any remaining corporate entity names mentioned anywhere in the text
  out = out.replace(
    /(?:株式会社|有限会社|合同会社|合資会社|合名会社|医療法人(?:社団|財団)?|社会福祉法人|一般社団法人|一般財団法人|協同組合|NPO法人)\s*(?:(?!(?:との|での|への|から|まで|より|など|にお|によ|にて|では|が|を|に|は|で|と|の))[一-龠ァ-ヶーA-Za-z0-9・ー&＆]){2,22}/g,
    companyMask
  );
  out = out.replace(
    /[一-龠ァ-ヶーA-Za-z0-9・ー&＆]{2,22}\s*(?:株式会社|有限会社|合同会社|合資会社|（株）|\(株\)|（有）|\(有\))/g,
    companyMask
  );

  // 7) Tidy redundant adjacent masks or stray punctuation
  if (companyMask) {
    const escC = escapeRegexLiteral(companyMask);
    out = out.replace(new RegExp(`${escC}(?:[\\s・/]+${escC})+`, 'g'), companyMask);
  }
  if (facilityMask) {
    const escF = escapeRegexLiteral(facilityMask);
    out = out.replace(new RegExp(`${escF}(?:[\\s・/]+${escF})+`, 'g'), facilityMask);
  }
  if (companyMask && facilityMask) {
    const escC = escapeRegexLiteral(companyMask);
    const escF = escapeRegexLiteral(facilityMask);
    out = out
      .replace(new RegExp(`${escC}\\s*[（(]\\s*${escF}\\s*[）)]`, 'g'), facilityMask)
      .replace(new RegExp(`${escC}\\s*[・/]\\s*${escF}`, 'g'), facilityMask);
  }

  for (const { placeholder, token } of preservedMap) {
    out = out.replace(new RegExp(escapeRegexLiteral(placeholder), 'g'), token);
  }

  return out
    .replace(/[ \t]{2,}/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
};

export type KyujinExperienceLevel = string;

export const normalizeKyujinExperienceLevel = (
  rawExp = '',
  requiredConditions: string[] = []
): KyujinExperienceLevel => {
  const reqList = Array.isArray(requiredConditions) ? requiredConditions : [];
  const hasExpRequiredTag = reqList.some((c) =>
    /^(?:経験必須|経験者必須|実務経験必須)$/i.test(String(c || '').trim())
  );
  const s = String(rawExp || '').replace(/\s+/g, ' ').trim();
  if (
    /経験者必須|経験必須|実務経験必須|経験者のみ|経験あり必須|要経験|Yêu cầu có kinh nghiệm/i.test(s)
  ) {
    return '経験者必須';
  }
  if (
    /経験者優遇|(?<!未)経験者歓迎|未経験可・経験者優遇|経験あれば尚可|Ưu tiên có kinh nghiệm/i.test(s)
  ) {
    return '経験者優遇';
  }
  if (!s || /未経験OK|未経験者?歓迎|未経験可|経験不問|Không yêu cầu/i.test(s)) {
    return hasExpRequiredTag ? '経験者必須' : '未経験OK';
  }
  return s;
};

export const formatKyujinExperienceStorageValue = (
  level: KyujinExperienceLevel
): string => {
  const trimmed = String(level || '').replace(/\s+/g, ' ').trim();
  if (trimmed === '経験者必須') return 'Yêu cầu có kinh nghiệm (経験者必須)';
  if (trimmed === '経験者優遇') return 'Ưu tiên có kinh nghiệm (経験者優遇)';
  if (!trimmed || trimmed === '未経験OK') return 'Không yêu cầu kinh nghiệm (未経験OK)';
  return trimmed;
};

export const syncRequiredConditionsWithExperience = (
  requiredConditions: string[] = [],
  level: KyujinExperienceLevel
): string[] => {
  const cleaned = (Array.isArray(requiredConditions) ? requiredConditions : [])
    .map((t) => String(t || '').trim())
    .filter(
      (t) =>
        t &&
        !/^(?:経験必須|経験者必須|実務経験必須|経験不問|未経験OK|経験者優遇)$/i.test(t)
    );
  if (level === '経験者必須') {
    return Array.from(new Set([...cleaned, '経験必須']));
  }
  return Array.from(new Set(cleaned));
};

const normalizeKyujinExperienceRequirement = (rawReq = '', contextText = ''): string => {
  const req = String(rawReq || '').trim();
  if (/経験者必須|経験あり必須|要経験|経験必須|実務経験必須|Yêu cầu có kinh nghiệm/i.test(req)) {
    return 'Yêu cầu có kinh nghiệm (経験者必須)';
  }
  if (
    /経験あれば尚可|経験者優遇|(?<!未)経験者歓迎|未経験可・経験者優遇|Ưu tiên có kinh nghiệm/i.test(req)
  ) {
    return 'Ưu tiên có kinh nghiệm (経験者優遇)';
  }
  if (/未経験OK|未経験者?歓迎|未経験可|Không yêu cầu/i.test(req)) {
    return 'Không yêu cầu kinh nghiệm (未経験OK)';
  }
  if (/経験者必須|経験あり必須|要経験/.test(contextText)) {
    return 'Yêu cầu có kinh nghiệm (経験者必須)';
  }
  if (/経験あれば尚可|経験者優遇|優遇|尚可/.test(contextText)) {
    return 'Ưu tiên có kinh nghiệm (経験者優遇)';
  }
  if (req) return req;
  if (/未経験OK|未経験歓迎|未経験可|不問/i.test(contextText)) {
    return 'Không yêu cầu kinh nghiệm (未経験OK)';
  }
  return '';
};

export const normalizeKyujinItem = (
  compInput: (Partial<KyujinCompany> & Partial<KyujinSlot>) | unknown = {}
): KyujinCompany => {
  const rawCompObj =
    compInput && typeof compInput === 'object' && !Array.isArray(compInput)
      ? (compInput as Record<string, unknown>)
      : {};
  const comp = rawCompObj as Partial<KyujinCompany> & Partial<KyujinSlot> & Record<string, unknown>;

  const rawCompNameOriginal = cleanLegacyStr(comp.companyName ?? comp.company_name ?? comp.name);
  const wasBrokenCase22Card = /(?:^|\s)案件\s*0?22(?:[-_・\s]*特定介護)?(?:\.pdf)?(?:\s*#\d+)?$/i.test(
    rawCompNameOriginal
  );
  const compId = cleanLegacyStr(comp.id) || `kj_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
  const compCompanyName = normalizeKyujinCompanyName(rawCompNameOriginal);
  const compSector = cleanLegacyStr(comp.sector);
  const compIndustry = cleanLegacyStr(comp.industry);
  const compEmploymentType = cleanLegacyStr(comp.employmentType ?? comp.employment_type);
  const compJobCode = stripKyujinPdfNoise(cleanLegacyStr(comp.jobCode ?? comp.job_code));
  const compArea = stripKyujinPdfNoise(cleanLegacyStr(comp.area));
  const compShiftTime = cleanKyujinShiftTimeText(cleanLegacyStr(comp.shiftTime ?? comp.shift_time));
  const compShiftType = cleanLegacyStr(comp.shiftType ?? comp.shift_type);
  const compHolidays = stripKyujinPdfNoise(cleanLegacyStr(comp.holidays));
  const compOvertimeHours = sanitizeOvertimeHoursText(
    cleanLegacyStr(comp.overtimeHours ?? comp.overtime_hours)
  );
  const compSalary = sanitizeExcelFloatText(
    stripKyujinFormBoilerplate(cleanLegacyStr(comp.salary))
  );
  const compNightShiftAllowance = sanitizeExcelFloatText(
    cleanLegacyStr(comp.nightShiftAllowance ?? comp.night_shift_allowance)
  );
  const compEstimatedNetSalary = sanitizeExcelFloatText(
    stripKyujinFormBoilerplate(
      cleanLegacyStr(comp.estimatedNetSalary ?? comp.estimated_net_salary)
    )
  );
  const compAnnualSalary = sanitizeExcelFloatText(
    stripKyujinFormBoilerplate(cleanLegacyStr(comp.annualSalary ?? comp.annual_salary))
  );
  const compHourlyWage = sanitizeExcelFloatText(
    stripKyujinFormBoilerplate(cleanLegacyStr(comp.hourlyWage ?? comp.hourly_wage))
  );
  const compCommuteAllowance = stripKyujinPdfNoise(
    cleanLegacyStr(comp.commuteAllowance ?? comp.commute_allowance)
  );
  const compShiftsPerWeek = cleanLegacyStr(comp.shiftsPerWeek ?? comp.shifts_per_week);
  const compBonus = cleanLegacyStr(comp.bonus);
  const compBonusDetail = stripKyujinPdfNoise(
    cleanLegacyStr(comp.bonusDetail ?? comp.bonus_detail)
  );
  const compMinJlpt = cleanLegacyStr(comp.minJlpt ?? comp.min_jlpt);
  const compHousingSupport = cleanLegacyStr(comp.housingSupport ?? comp.housing_support);
  const compRecruitmentStatus = cleanLegacyStr(
    comp.recruitmentStatus ?? comp.recruitment_status
  );
  const compRecruitCount = cleanLegacyStr(comp.recruitCount ?? comp.recruit_count);
  const compInterviewProcess = stripKyujinPdfNoise(
    cleanLegacyStr(comp.interviewProcess ?? comp.interview_process)
  );
  const compSpecialBenefits = stripKyujinPdfNoise(
    cleanLegacyStr(comp.specialBenefits ?? comp.special_benefits)
  );
  const compCareQualification = cleanLegacyStr(
    comp.careQualification ?? comp.care_qualification
  );
  const compExperienceRequirement = cleanLegacyStr(
    comp.experienceRequirement ?? comp.experience_requirement
  );
  const compExperienceDetail = stripKyujinPdfNoise(
    cleanLegacyStr(comp.experienceDetail ?? comp.experience_detail)
  );
  const compJobDescription = cleanLegacyStr(
    comp.jobDescription ?? comp.job_description ?? comp.description
  );
  const compTargetNats = toSafeStringArray(
    comp.targetNationalities ?? comp.target_nationalities
  );
  const compExcludedNats = toSafeStringArray(
    comp.excludedNationalities ?? comp.excluded_nationalities
  );
  const compExcludedGenders = toSafeStringArray(
    comp.excludedGenders ?? comp.excluded_genders
  );
  const compRequiredConditions = toSafeStringArray(
    comp.requiredConditions ?? comp.required_conditions
  );
  const compNgConditions = toSafeStringArray(comp.ngConditions ?? comp.ng_conditions);
  const compRequiresInJapan = Boolean(comp.requiresInJapan ?? comp.requires_in_japan);
  const compRequiresTokutei = Boolean(comp.requiresTokutei ?? comp.requires_tokutei);

  const candidateSlotArray = Array.isArray(comp.areaBreakdown)
    ? comp.areaBreakdown
    : Array.isArray(comp.area_breakdown)
    ? comp.area_breakdown
    : Array.isArray(comp.slots)
    ? comp.slots
    : Array.isArray(comp.jobs)
    ? comp.jobs
    : [];

  const validSlots = candidateSlotArray.filter(
    (s): s is Partial<KyujinSlot> & Record<string, unknown> =>
      Boolean(s) && typeof s === 'object' && !Array.isArray(s)
  );

  const rawSlots: Array<Partial<KyujinSlot> & Record<string, unknown>> =
    validSlots.length > 0
      ? validSlots
      : [
          {
            slotId: `${compId}_slot_1`,
            sector: compSector,
            industry: compIndustry,
            employmentType: compEmploymentType,
            jobCode: compJobCode,
            facilityName: stripKyujinPdfNoise(cleanLegacyStr(comp.facilityName ?? comp.facility_name)),
            area: compArea,
            shiftTime: compShiftTime,
            shiftType: compShiftType,
            holidays: compHolidays,
            overtimeHours: compOvertimeHours,
            salary: compSalary,
            nightShiftAllowance: compNightShiftAllowance,
            estimatedNetSalary: compEstimatedNetSalary,
            annualSalary: compAnnualSalary,
            hourlyWage: compHourlyWage,
            commuteAllowance: compCommuteAllowance,
            shiftsPerWeek: compShiftsPerWeek,
            bonus: compBonus,
            bonusDetail: compBonusDetail,
            minJlpt: compMinJlpt,
            housingSupport: compHousingSupport,
            recruitmentStatus: compRecruitmentStatus || '募集中',
            recruitCount: compRecruitCount,
            interviewProcess: compInterviewProcess,
            specialBenefits: compSpecialBenefits,
            careQualification: compCareQualification || '',
            experienceRequirement: compExperienceRequirement,
            experienceDetail: compExperienceDetail,
            jobDescription: compJobDescription || '',
          },
        ];

  const normalizedSlots: KyujinSlot[] = rawSlots.map((slObj, idx) => {
    const sl = slObj as Partial<KyujinSlot> & Record<string, unknown>;
    const slJobDescRaw = cleanLegacyStr(sl.jobDescription ?? sl.job_description ?? sl.description);
    const cleanDesc = sanitizeJobDescriptionForCandidate(slJobDescRaw || compJobDescription || '');
    const slIndustry = cleanLegacyStr(sl.industry) || compIndustry || '特定技能';
    const slSector =
      cleanLegacyStr(sl.sector) ||
      compSector ||
      detectSectorFromIndustryOrText(slIndustry, cleanDesc);
    const slSalaryRaw = sanitizeExcelFloatText(
      stripKyujinFormBoilerplate(cleanLegacyStr(sl.salary))
    );
    const rawHourlyCandidate = sanitizeExcelFloatText(
      stripKyujinFormBoilerplate(cleanLegacyStr(sl.hourlyWage ?? sl.hourly_wage))
    );
    const slHourlyRaw = /時給換算|時給目安|参考時給/.test(rawHourlyCandidate)
      ? ''
      : rawHourlyCandidate;
    const slEmploymentType =
      cleanLegacyStr(sl.employmentType ?? sl.employment_type) ||
      compEmploymentType ||
      detectEmploymentTypeFromText(
        `${slSalaryRaw || compSalary} ${slHourlyRaw || compHourlyWage} ${cleanDesc}`
      );
    const facilityType =
      cleanLegacyStr(sl.facilityType ?? sl.facility_type) ||
      extractSingleKaigoFacilityTypeForSlot(
        { ...sl, jobDescription: cleanDesc },
        slIndustry
      );
    const bonusNorm = normalizeBonusInfo(
      cleanLegacyStr(sl.bonus) || compBonus,
      sanitizeExcelFloatText(
        stripKyujinFormBoilerplate(
          cleanLegacyStr(sl.bonusDetail ?? sl.bonus_detail) || compBonusDetail
        )
      ),
      `${slJobDescRaw} ${compJobDescription}`
    );
    const slCareQual =
      cleanLegacyStr(sl.careQualification ?? sl.care_qualification) || compCareQualification;
    const expReq = normalizeKyujinExperienceRequirement(
      cleanLegacyStr(sl.experienceRequirement ?? sl.experience_requirement) ||
        compExperienceRequirement,
      `${cleanDesc} ${slCareQual}`
    );

    const slotMinJlpt =
      cleanLegacyStr(sl.minJlpt ?? sl.min_jlpt) || compMinJlpt || '要確認';
    const slExpDetail =
      cleanLegacyStr(sl.experienceDetail ?? sl.experience_detail) || compExperienceDetail;
    const conds = extractNormalizedKyujinConditions({
      text: `${cleanDesc} ${slExpDetail} ${slCareQual}`,
      minJlpt: slotMinJlpt,
      employmentType: slEmploymentType,
      existingTargetNationalities: [
        ...compTargetNats,
        ...toSafeStringArray(sl.targetNationalities ?? sl.target_nationalities),
      ],
      existingExcludedNationalities: [
        ...compExcludedNats,
        ...toSafeStringArray(sl.excludedNationalities ?? sl.excluded_nationalities),
      ],
      existingExcludedGenders: [
        ...compExcludedGenders,
        ...toSafeStringArray(sl.excludedGenders ?? sl.excluded_genders),
      ],
      existingRequiresInJapan: Boolean(
        sl.requiresInJapan ?? sl.requires_in_japan ?? compRequiresInJapan
      ),
      existingRequiresTokutei: Boolean(
        sl.requiresTokutei ?? sl.requires_tokutei ?? compRequiresTokutei
      ),
      existingRequiredConditions:
        Array.isArray(sl.requiredConditions ?? sl.required_conditions)
          ? toSafeStringArray(sl.requiredConditions ?? sl.required_conditions)
          : compRequiredConditions,
      existingNgConditions: [
        ...compNgConditions,
        ...toSafeStringArray(sl.ngConditions ?? sl.ng_conditions),
      ],
    });

    const slRecStatus =
      cleanLegacyStr(sl.recruitmentStatus ?? sl.recruitment_status) === '募集終了' ||
      compRecruitmentStatus === '募集終了'
        ? '募集終了'
        : '募集中';

    const effectiveHourly = slHourlyRaw || compHourlyWage;
    const effectiveSalary =
      slSalaryRaw ||
      compSalary ||
      (effectiveHourly ? `時給 ${effectiveHourly}` : '給与要確認');

    const rawSlShiftTime =
      cleanKyujinShiftTimeText(cleanLegacyStr(sl.shiftTime ?? sl.shift_time)) ||
      cleanKyujinShiftTimeText(compShiftTime);
    const shiftIsDurationOnly = isDurationOnlyNotClockShift(rawSlShiftTime);
    const slShiftTime = shiftIsDurationOnly ? '' : rawSlShiftTime;
    const slShiftType =
      cleanLegacyStr(sl.shiftType ?? sl.shift_type) ||
      compShiftType ||
      detectKyujinShiftType(slShiftTime, `${cleanDesc} ${slJobDescRaw}`);
    const slHolidays =
      stripKyujinPdfNoise(cleanLegacyStr(sl.holidays)) || compHolidays;
    const slOvertimeHours =
      sanitizeOvertimeHoursText(cleanLegacyStr(sl.overtimeHours ?? sl.overtime_hours)) ||
      compOvertimeHours ||
      (shiftIsDurationOnly ? sanitizeOvertimeHoursText(rawSlShiftTime) : '');
    const slEstNet =
      sanitizeExcelFloatText(
        stripKyujinFormBoilerplate(
          cleanLegacyStr(sl.estimatedNetSalary ?? sl.estimated_net_salary)
        )
      ) || compEstimatedNetSalary;
    const slAnnualSal =
      sanitizeExcelFloatText(
        stripKyujinFormBoilerplate(cleanLegacyStr(sl.annualSalary ?? sl.annual_salary))
      ) || compAnnualSalary;

    const slotIdResolved = cleanLegacyStr(sl.slotId ?? sl.slot_id) || `${compId}_slot_${idx + 1}`;
    const rawSlAreaCombined = stripKyujinPdfNoise(cleanLegacyStr(sl.area)) || compArea;
    const cleanedSlArea =
      formatPublicArea(rawSlAreaCombined) ||
      stripCorporateLocationBoilerplate(rawSlAreaCombined);
    const slAreaResolved = cleanedSlArea || '勤務地要確認';
    const rawSlotJobCode = stripKyujinPdfNoise(cleanLegacyStr(sl.jobCode ?? sl.job_code)) || compJobCode;
    const existingFacilityName = stripKyujinPdfNoise(cleanLegacyStr(sl.facilityName ?? sl.facility_name));
    let resolvedFacilityName = existingFacilityName;
    if (!resolvedFacilityName && rawSlotJobCode.includes('/')) {
      const slashParts = rawSlotJobCode.split(/\s*[/／]+\s*/).map((p) => p.trim()).filter(Boolean);
      const facPart = slashParts.find((p) =>
        isNonCodeJobToken(p, '', compCompanyName, slAreaResolved) &&
        !/^(?:0+|新規枠|Slot|未設定|JOB[-_]?\d*)$/i.test(p)
      );
      if (facPart) resolvedFacilityName = facPart;
    }
    if (!resolvedFacilityName && rawSlotJobCode && isNonCodeJobToken(rawSlotJobCode, '', compCompanyName, slAreaResolved)) {
      if (
        FACILITY_NAME_KEYWORD_RX.test(rawSlotJobCode) ||
        new RegExp(FACILITY_PREFIX_STRIP_RX.source).test(rawSlotJobCode)
      ) {
        resolvedFacilityName = rawSlotJobCode;
      }
    }

    const cleanJobCode =
      extractCleanJobCodeToken(rawSlotJobCode, resolvedFacilityName, compCompanyName, slAreaResolved) ||
      generateDeterministicShortJobCode(
        `${compId}::${compCompanyName}::${slAreaResolved}::${resolvedFacilityName}::${idx}`,
        slotIdResolved
      );

    const isTowakaiGroupCard =
      wasBrokenCase22Card ||
      compCompanyName === '医療法人社団桐和会（タムスグループ）' ||
      /^0?22(?:-[ab])?$/i.test(cleanJobCode);
    const rawBonusDetailClean = stripKyujinPdfNoise(bonusNorm.bonusDetail);
    const finalSlotBonus =
      isTowakaiGroupCard && bonusNorm.bonus === '要確認' ? '賞与あり' : bonusNorm.bonus;
    const finalSlotBonusDetail =
      isTowakaiGroupCard && !rawBonusDetailClean && finalSlotBonus === '賞与あり'
        ? '420,000円/年・月給に12分割加算'
        : rawBonusDetailClean;
    const normalizedHousing = normalizeHousingDisplay(
      cleanLegacyStr(sl.housingSupport ?? sl.housing_support) || compHousingSupport
    );
    const finalHousingSupport =
      isTowakaiGroupCard &&
      (normalizedHousing === '⚠️ 要確認' || normalizedHousing === '🏠 借上げ宿舎あり')
        ? '🏠 借上げ宿舎あり（家賃 30,000円・一人暮らし部屋・家電家具付）'
        : normalizedHousing;

    const slotAcceptedVisas = resolveKyujinSlotAcceptedVisas(comp as Partial<KyujinCompany>, {
      ...(sl as Partial<KyujinSlot>),
      employmentType: slEmploymentType,
      industry: slIndustry,
      jobDescription: cleanDesc,
      careQualification: slCareQual,
      experienceDetail: slExpDetail,
      requiresTokutei: conds.requiresTokutei,
      requiredConditions: conds.requiredConditions,
      targetVisa: cleanLegacyStr(sl.targetVisa ?? sl.target_visa) || cleanLegacyStr(comp.targetVisa ?? comp.target_visa),
      acceptedVisas: Array.isArray(sl.acceptedVisas)
        ? toSafeStringArray(sl.acceptedVisas)
        : Array.isArray(sl.accepted_visas)
        ? toSafeStringArray(sl.accepted_visas)
        : Array.isArray(comp.acceptedVisas)
        ? toSafeStringArray(comp.acceptedVisas)
        : Array.isArray(comp.accepted_visas)
        ? toSafeStringArray(comp.accepted_visas)
        : undefined,
    });
    const resolvedTargetVisa =
      stripKyujinPdfNoise(cleanLegacyStr(sl.targetVisa ?? sl.target_visa)) ||
      (slotAcceptedVisas.length > 0 ? slotAcceptedVisas.join(' / ') : '');

    const finalSlotSalaryRaise =
      stripKyujinPdfNoise(cleanLegacyStr(sl.salaryRaise ?? sl.salary_raise)) ||
      stripKyujinPdfNoise(cleanLegacyStr(comp.salaryRaise ?? comp.salary_raise));
    const finalSlotMovingAllowance =
      stripKyujinPdfNoise(cleanLegacyStr(sl.movingAllowance ?? sl.moving_allowance)) ||
      stripKyujinPdfNoise(cleanLegacyStr(comp.movingAllowance ?? comp.moving_allowance));
    const finalSlotMealSupport =
      stripKyujinPdfNoise(cleanLegacyStr(sl.mealSupport ?? sl.meal_support)) ||
      stripKyujinPdfNoise(cleanLegacyStr(comp.mealSupport ?? comp.meal_support));

    return {
      ...sl,
      slotId: slotIdResolved,
      sector: slSector,
      industry: slIndustry,
      employmentType: slEmploymentType,
      jobCode: cleanJobCode,
      ...(resolvedFacilityName ? { facilityName: resolvedFacilityName } : {}),
      area: slAreaResolved,
      shiftTime: slShiftTime,
      shiftType: slShiftType,
      holidays: slHolidays,
      overtimeHours: slOvertimeHours,
      salary: effectiveSalary,
      nightShiftAllowance:
        sanitizeExcelFloatText(
          cleanLegacyStr(sl.nightShiftAllowance ?? sl.night_shift_allowance)
        ) || compNightShiftAllowance,
      estimatedNetSalary: slEstNet,
      annualSalary: slAnnualSal,
      hourlyWage: effectiveHourly,
      commuteAllowance:
        stripKyujinPdfNoise(cleanLegacyStr(sl.commuteAllowance ?? sl.commute_allowance)) ||
        compCommuteAllowance,
      shiftsPerWeek:
        cleanLegacyStr(sl.shiftsPerWeek ?? sl.shifts_per_week) || compShiftsPerWeek,
      bonus: finalSlotBonus,
      bonusDetail: finalSlotBonusDetail,
      ...(finalSlotSalaryRaise ? { salaryRaise: finalSlotSalaryRaise } : {}),
      ...(finalSlotMovingAllowance ? { movingAllowance: finalSlotMovingAllowance } : {}),
      ...(finalSlotMealSupport ? { mealSupport: finalSlotMealSupport } : {}),
      minJlpt: slotMinJlpt,
      housingSupport: finalHousingSupport,
      recruitmentStatus: slRecStatus,
      recruitCount:
        cleanLegacyStr(sl.recruitCount ?? sl.recruit_count) || compRecruitCount,
      interviewProcess:
        stripKyujinPdfNoise(cleanLegacyStr(sl.interviewProcess ?? sl.interview_process)) ||
        compInterviewProcess,
      specialBenefits:
        stripKyujinPdfNoise(cleanLegacyStr(sl.specialBenefits ?? sl.special_benefits)) ||
        compSpecialBenefits,
      careQualification: slCareQual,
      facilityType,
      experienceRequirement: (() => {
        const expLvl = normalizeKyujinExperienceLevel(expReq, conds.requiredConditions);
        return expReq || expLvl === '経験者必須'
          ? formatKyujinExperienceStorageValue(expLvl)
          : '';
      })(),
      experienceDetail: stripKyujinPdfNoise(slExpDetail),
      jobDescription: cleanDesc,
      targetNationalities: conds.targetNationalities,
      excludedNationalities: conds.excludedNationalities,
      excludedGenders: conds.excludedGenders,
      requiresInJapan: conds.requiresInJapan,
      requiresTokutei: conds.requiresTokutei,
      requiredConditions: syncRequiredConditionsWithExperience(
        conds.requiredConditions,
        normalizeKyujinExperienceLevel(expReq, conds.requiredConditions)
      ),
      ngConditions: conds.ngConditions,
      ...(slotAcceptedVisas.length > 0 ? { acceptedVisas: slotAcceptedVisas } : {}),
      ...(resolvedTargetVisa ? { targetVisa: resolvedTargetVisa } : {}),
      ...(cleanLegacyStr(sl.trialPeriodNote ?? sl.trial_period_note)
        ? { trialPeriodNote: stripKyujinPdfNoise(cleanLegacyStr(sl.trialPeriodNote ?? sl.trial_period_note)) }
        : {}),
      ...(cleanLegacyStr(sl.overseasRecruitOk ?? sl.overseas_recruit_ok)
        ? { overseasRecruitOk: cleanLegacyStr(sl.overseasRecruitOk ?? sl.overseas_recruit_ok) }
        : {}),
      ...(sl.salaryManuallyEdited ? { salaryManuallyEdited: true } : {}),
      ...(Array.isArray(sl.manualProtectedFields) && sl.manualProtectedFields.length > 0
        ? { manualProtectedFields: toSafeStringArray(sl.manualProtectedFields) }
        : {}),
      ...(cleanLegacyStr(sl.createdAt ?? sl.created_at)
        ? { createdAt: cleanLegacyStr(sl.createdAt ?? sl.created_at) }
        : {}),
    };
  });

  const hasAnyOpen = normalizedSlots.some((s) => s.recruitmentStatus !== '募集終了');
  const primaryIndustry =
    normalizedSlots[0]?.industry || compIndustry || '特定技能';
  const primarySector =
    normalizedSlots[0]?.sector ||
    compSector ||
    detectSectorFromIndustryOrText(primaryIndustry);
  const primaryEmpType =
    normalizedSlots[0]?.employmentType ||
    compEmploymentType ||
    'Tokutei Ginou (特定技能)';
  const mergedAcceptedVisas = Array.from(
    new Set(normalizedSlots.flatMap((s) => toSafeStringArray(s.acceptedVisas)))
  );
  const mergedExcludedNationalities = Array.from(
    new Set([
      ...compExcludedNats.map((n) => normalizeCanonicalNationality(n)).filter(Boolean),
      ...normalizedSlots.flatMap((s) => toSafeStringArray(s.excludedNationalities)),
    ])
  );
  const mergedExcludedGenders = Array.from(
    new Set([
      ...compExcludedGenders.map((g) => normalizeCanonicalGender(g)).filter(Boolean),
      ...normalizedSlots.flatMap((s) => toSafeStringArray(s.excludedGenders)),
    ])
  );
  const mergedRequiredConditions = Array.from(
    new Set(
      normalizedSlots.length > 0
        ? normalizedSlots.flatMap((s) => toSafeStringArray(s.requiredConditions))
        : compRequiredConditions
    )
  );
  const mergedNgConditions = Array.from(
    new Set([
      ...compNgConditions,
      ...normalizedSlots.flatMap((s) => toSafeStringArray(s.ngConditions)),
    ])
  );

  const mergedTargetNationalities = Array.from(
    new Set([
      ...compTargetNats.map((n) => normalizeCanonicalNationality(n)).filter(Boolean),
      ...normalizedSlots.flatMap((s) => toSafeStringArray(s.targetNationalities)),
    ])
  );

  return {
    id: compId,
    companyName: normalizeKyujinCompanyName(compCompanyName) || '名称未設定企業',
    sector: primarySector,
    industry: primaryIndustry,
    employmentType: primaryEmpType,
    recruitmentStatus: hasAnyOpen ? '募集中' : '募集終了',
    ...(mergedAcceptedVisas.length > 0 ? { acceptedVisas: mergedAcceptedVisas, targetVisa: mergedAcceptedVisas.join(' / ') } : {}),
    ...(mergedTargetNationalities.length > 0 ? { targetNationalities: mergedTargetNationalities } : {}),
    excludedNationalities: mergedExcludedNationalities,
    excludedGenders: mergedExcludedGenders,
    requiresInJapan: Boolean(
      compRequiresInJapan || normalizedSlots.some((s) => s.requiresInJapan)
    ),
    requiresTokutei: Boolean(
      compRequiresTokutei || normalizedSlots.some((s) => s.requiresTokutei)
    ),
    requiredConditions: mergedRequiredConditions,
    ngConditions: mergedNgConditions,
    ...(cleanLegacyStr(comp.createdAt ?? comp.created_at) ? { createdAt: cleanLegacyStr(comp.createdAt ?? comp.created_at) } : {}),
    areaBreakdown: normalizedSlots,
  };
};

export const deduplicateAndNormalizeKyujins = (
  list: Array<Partial<KyujinCompany> & Record<string, unknown>> | unknown[] = []
): KyujinCompany[] => {
  if (!Array.isArray(list) || list.length === 0) return [];
  const normalizedList = list.map((item) => normalizeKyujinItem(item));
  const groupedMap = new Map<string, KyujinCompany>();

  const buildSlotContentSignature = (sl: KyujinSlot) => {
    const pubArea = formatPublicArea(sl.area || '') || stripKyujinPdfNoise(sl.area || '');
    const normArea = pubArea.replace(/\s+/g, '').toLowerCase();
    const normFac = String(sl.facilityName || '').replace(/\s+/g, '').toLowerCase();
    const normInd = String(sl.industry || '').replace(/\s+/g, '').toLowerCase();
    const normEmp = String(sl.employmentType || '').replace(/\s+/g, '').toLowerCase();
    const normSal = String(sl.salary || '').replace(/[\s,、]/g, '').toLowerCase();
    const normHour = String(sl.hourlyWage || '').replace(/[\s,、]/g, '').toLowerCase();
    const normShift = String(sl.shiftTime || '').replace(/\s+/g, '').toLowerCase();
    const normDesc = String(sl.jobDescription || '')
      .replace(/[\s、。・]/g, '')
      .slice(0, 120)
      .toLowerCase();
    return [normArea, normFac, normInd, normEmp, normSal, normHour, normShift, normDesc].join('::');
  };

  const isGenericJobCode = (code: string, area: string) => {
    const c = stripKyujinPdfNoise(code || '').trim();
    if (!c) return true;
    if (/^(?:JOB|SLOT|新規枠)[-_\s#]*\d*$/i.test(c)) return true;
    if (/-\d+$/.test(c) && !/^\d{2,5}-\d{1,3}$/.test(c)) return true; // filename-1 / filename-2 derived jobCodes
    if (area && (c === area || c === formatPublicArea(area))) return true;
    return false;
  };

  const dedupeSlotsList = (slots: KyujinSlot[]): KyujinSlot[] => {
    const out: KyujinSlot[] = [];
    const seenIds = new Set<string>();
    const seenExactWithCode = new Set<string>();
    const seenContentOnly = new Set<string>();

    for (const slot of slots) {
      const contentSig = buildSlotContentSignature(slot);
      const code = stripKyujinPdfNoise(slot.jobCode || '').replace(/\s+/g, '');
      const genericCode = isGenericJobCode(code, slot.area || '');
      const fullSig = `${genericCode ? '' : code}::${contentSig}`;

      if (genericCode) {
        if (seenContentOnly.has(contentSig) && !slot.salaryManuallyEdited) continue;
      } else {
        if (seenExactWithCode.has(fullSig) && !slot.salaryManuallyEdited) continue;
        // Also collapse if raw area + jobDescription + salary are identical even with different codes
        if (seenContentOnly.has(contentSig) && seenIds.has(slot.slotId) && !slot.salaryManuallyEdited) continue;
      }

      if (seenIds.has(slot.slotId)) {
        const uniqueSlotId = `${slot.slotId}_${out.length + 1}`;
        seenIds.add(uniqueSlotId);
        seenExactWithCode.add(fullSig);
        seenContentOnly.add(contentSig);
        out.push({ ...slot, slotId: uniqueSlotId });
      } else {
        seenIds.add(slot.slotId);
        seenExactWithCode.add(fullSig);
        seenContentOnly.add(contentSig);
        out.push(slot);
      }
    }
    return out;
  };

  for (const comp of normalizedList) {
    const cleanName = normalizeKyujinCompanyName(comp.companyName) || '名称未設定企業';
    const key = cleanName.replace(/[\s　]+/g, '').toLowerCase() || comp.id;
    const existing = groupedMap.get(key);

    if (!existing) {
      groupedMap.set(key, {
        ...comp,
        companyName: cleanName,
        areaBreakdown: dedupeSlotsList(comp.areaBreakdown || []),
      });
      continue;
    }

    const mergedSlots = dedupeSlotsList([
      ...(existing.areaBreakdown || []),
      ...(comp.areaBreakdown || []),
    ]);

    groupedMap.set(
      key,
      normalizeKyujinItem({
        ...existing,
        companyName: cleanName,
        excludedNationalities: Array.from(
          new Set([...(existing.excludedNationalities || []), ...(comp.excludedNationalities || [])])
        ),
        excludedGenders: Array.from(
          new Set([...(existing.excludedGenders || []), ...(comp.excludedGenders || [])])
        ),
        requiresInJapan: Boolean(existing.requiresInJapan || comp.requiresInJapan),
        requiresTokutei: Boolean(existing.requiresTokutei || comp.requiresTokutei),
        requiredConditions: Array.from(
          new Set([...(existing.requiredConditions || []), ...(comp.requiredConditions || [])])
        ),
        ngConditions: Array.from(
          new Set([...(existing.ngConditions || []), ...(comp.ngConditions || [])])
        ),
        areaBreakdown: mergedSlots,
      })
    );
  }

  // Ensure every slot without an explicit 案件番号 / manual code gets a globally unique deterministic 4-char code
  const resultList = Array.from(groupedMap.values());
  const usedCodesLower = new Set<string>();

  for (const comp of resultList) {
    for (const sl of comp.areaBreakdown || []) {
      const tok = extractCleanJobCodeToken(
        sl.jobCode || '',
        sl.facilityName || '',
        comp.companyName || '',
        sl.area || ''
      );
      const isManuallyProtected =
        Array.isArray(sl.manualProtectedFields) && sl.manualProtectedFields.includes('jobCode');
      if (tok && (!usedCodesLower.has(tok.toLowerCase()) || isManuallyProtected)) {
        usedCodesLower.add(tok.toLowerCase());
      }
    }
  }

  const seenAutoCodesLower = new Set<string>();
  return resultList.map((comp) => ({
    ...comp,
    areaBreakdown: (comp.areaBreakdown || []).map((sl, slIdx) => {
      const tok = extractCleanJobCodeToken(
        sl.jobCode || '',
        sl.facilityName || '',
        comp.companyName || '',
        sl.area || ''
      );
      const isManuallyProtected =
        Array.isArray(sl.manualProtectedFields) && sl.manualProtectedFields.includes('jobCode');
      const isRealNumericCase = /^\d{2,5}(?:-[A-Za-z0-9]{1,3})?$/.test(tok);
      if (tok && (isManuallyProtected || isRealNumericCase || !seenAutoCodesLower.has(tok.toLowerCase()))) {
        seenAutoCodesLower.add(tok.toLowerCase());
        usedCodesLower.add(tok.toLowerCase());
        return sl.jobCode === tok ? sl : { ...sl, jobCode: tok };
      }
      const uniqueCode = generateDeterministicShortJobCode(
        `${comp.id}::${comp.companyName}::${sl.area}::${sl.facilityName || ''}::${slIdx}`,
        sl.slotId,
        usedCodesLower
      );
      usedCodesLower.add(uniqueCode.toLowerCase());
      seenAutoCodesLower.add(uniqueCode.toLowerCase());
      return { ...sl, jobCode: uniqueCode };
    }),
  }));
};

const extractJlptLevel = (
  rows: unknown[][] = [],
  anchors: ExcelAnchor[] = [],
  rowOffset = 0
): string => {
  if (!Array.isArray(rows) || rows.length === 0) return '要確認';

  const labelColMap: Record<string, number> = {};
  let jpRowIdx = -1;

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const rowStr = row.map((c) => String(c || '')).join(' ');
    if (/日本語レベル|日本語能力|求める日本語/.test(rowStr)) {
      jpRowIdx = r;
      row.forEach((cell, cIdx) => {
        const s = String(cell || '').trim();
        if (/^N4$/i.test(s)) labelColMap.N4 = cIdx;
        else if (/^N3$/i.test(s)) labelColMap.N3 = cIdx;
        else if (/^N2$/i.test(s)) labelColMap.N2 = cIdx;
        else if (/^N1$/i.test(s)) labelColMap.N1 = cIdx;
        else if (/^N5$/i.test(s)) labelColMap.N5 = cIdx;
        else if (/^不問$/.test(s)) labelColMap['不問'] = cIdx;
      });
      break;
    }
  }

  const absJpRow = jpRowIdx >= 0 ? jpRowIdx + rowOffset : -1;
  if (absJpRow >= 0 && Array.isArray(anchors) && anchors.length > 0) {
    const matchedLevels: string[] = [];
    anchors.forEach((anc) => {
      if (anc.r1 <= absJpRow && absJpRow <= anc.r2) {
        const targetCol = Math.max(anc.c2, Math.round((anc.c1 + anc.c2) / 2));
        if (anc.c1 === 5 && anc.c2 === 5) matchedLevels.push('N4');
        else if (targetCol === 6 || targetCol === labelColMap.N3) matchedLevels.push('N3');
        else if (targetCol === 7 || targetCol === labelColMap.N2) matchedLevels.push('N2');
        else if (targetCol === 8 || targetCol === labelColMap.N1) matchedLevels.push('N1');
        else if (targetCol >= 11 || (labelColMap['不問'] && targetCol >= labelColMap['不問'] - 1)) {
          matchedLevels.push('不問');
        }
      }
    });
    if (matchedLevels.length > 0) {
      const priority = ['N5', 'N4', 'N3', 'N2', 'N1', '不問'];
      matchedLevels.sort((a, b) => priority.indexOf(a) - priority.indexOf(b));
      return matchedLevels[0];
    }
  }

  if (jpRowIdx >= 0) {
    const row = rows[jpRowIdx] || [];
    for (let c = 0; c < row.length; c++) {
      const cell = String(row[c] || '').trim();
      const prevCell = c > 0 ? String(row[c - 1] || '').trim() : '';
      if (/[☑✓✔■●〇○レ\uF0FE\uF052\u00FE\u00FC]\s*(N[1-5]|日常会話|不問)/i.test(cell)) {
        const m = cell.match(/(N[1-5]|日常会話|不問)/i);
        if (m) return m[1].toUpperCase();
      }
      if (/^[①②③④⑤]$/.test(cell)) {
        const nextCell = c + 1 < row.length ? String(row[c + 1] || '').trim() : '';
        if (/^(N[1-5]|日常会話|不問)$/i.test(nextCell)) return nextCell.toUpperCase();
        if (cell === '④') return 'N4';
        if (cell === '③') return 'N3';
        if (cell === '②') return 'N2';
        if (cell === '①') return 'N1';
      }
      if (
        /^(N[1-5]|日常会話|不問)$/i.test(cell) &&
        /^[☑✓✔■●〇○レ\uF0FE\uF052\u00FE\u00FC]$/.test(prevCell)
      ) {
        return cell.toUpperCase();
      }
    }
  }

  const fullText = rows.map((r) => (r || []).join(' ')).join(' ');
  const circledMatch = fullText.match(/(?:日本語(?:能力|レベル)?|JLPT)[^\n]{0,30}[④③②①◯○◎●]\s*(N[1-5])/i);
  if (circledMatch) return circledMatch[1].toUpperCase();
  const condMatch = fullText.match(/(?:日本語(?:能力|レベル)?|JLPT)\s*[：:・\s]*[^\n]{0,20}\b(N[1-5])\s*以上/i);
  if (condMatch) return condMatch[1].toUpperCase();

  return '要確認';
};

const CHECK_GLYPH_RX = /[☑✓✔■●〇○レ\uF0FE\uF052\u00FE\u00FC]/;
const UNCHECKED_GLYPH_STRIP_RX = /[☐□]/g;

const cleanFacilityNamePreserveFull = (raw = ''): string => {
  const s = stripKyujinPdfNoise(String(raw || ''))
    .replace(/^[①-⑳・■●◆▶▷※\-\s]+/, '')
    .replace(/^\d{1,2}[.)）]\s+/, '')
    .replace(/^(?:勤務先(?:施設)?|施設名|事業所名|店舗名|就業施設)\s*[：:|｜\s]+/i, '')
    .replace(/〒\s*\d{3}-?\d{4}.*$/, '')
    .replace(
      new RegExp(
        `[（(]\\s*(?:${PREFECTURE_47_RX_SRC})(?:[^()（）]{0,24})\\s*[)）]\\s*$`
      ),
      ''
    )
    .replace(/[|｜]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s || /^(?:要確認|未定|本社|各施設|各拠点|各店舗)$/.test(s)) return '';
  return s;
};

const extractBikoSectionText = (rawText = '', rows: unknown[][] = []): string => {
  const parts: string[] = [];
  if (Array.isArray(rows) && rows.length > 0) {
    for (let r = 0; r < rows.length; r++) {
      const row = (rows[r] || []).map((v) => sanitizeExcelFloatText(v));
      const labelIdx = row.findIndex((c) => /^(?:備考|特記事項|その他(?:条件|事項)?)[：:\s]*$/.test(c));
      if (labelIdx >= 0) {
        const right = row.slice(labelIdx + 1).filter(Boolean).join(' ').trim();
        if (right) parts.push(right);
        for (let nr = r + 1; nr < Math.min(rows.length, r + 12); nr++) {
          const nextRow = (rows[nr] || []).map((v) => sanitizeExcelFloatText(v)).filter(Boolean);
          if (nextRow.length === 0) continue;
          const first = nextRow[0] || '';
          if (/^(?:募集施設|会社概要|企業概要|求人概要|選考方法|応募書類|連絡先)$/.test(first)) break;
          parts.push(nextRow.join(' ').trim());
        }
      }
    }
  }
  const textSrc = String(rawText || '');
  const bikoM = textSrc.match(
    /(?:^|\n)\s*(?:備考|特記事項)[：:\s|｜]*([\s\S]+?)(?=\n\s*(?:募集施設(?:一覧)?|会社概要|企業概要|---+\s*(?:Trang|Page|ページ)|$))/i
  );
  if (bikoM && bikoM[1]) {
    parts.push(bikoM[1].trim());
  }
  return parts.join('\n').trim();
};

const extractExcelTargetNationalities = (
  rows: unknown[][] = [],
  anchors: ExcelAnchor[] = [],
  rowOffset = 0
): string[] => {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const labelCol = row.findIndex((c) =>
      /^(?:対象|募集|採用)?国籍[：:\s]*$/.test(sanitizeExcelFloatText(c))
    );
    if (labelCol < 0) continue;

    const absRow = r + rowOffset;
    let fumonCol = -1;
    let fumonCheckedInText = false;
    const candidateCells: string[] = [];

    for (let c = labelCol + 1; c < row.length; c++) {
      const val = sanitizeExcelFloatText(row[c]);
      if (!val) continue;
      if (/不問/.test(val)) {
        fumonCol = c;
        if (
          new RegExp(`${CHECK_GLYPH_RX.source}\\s*不問|不問\\s*${CHECK_GLYPH_RX.source}`).test(val)
        ) {
          fumonCheckedInText = true;
        }
      }
      const cleaned = val
        .replace(UNCHECKED_GLYPH_STRIP_RX, '')
        .replace(/^(?:不問|多国籍|問わず|全国籍|制限なし)$/, '')
        .trim();
      if (cleaned) candidateCells.push(cleaned);
    }

    // Check continuation row right below if Nationality wrapped
    if (r + 1 < rows.length) {
      const nextRow = rows[r + 1] || [];
      const nextFirst = sanitizeExcelFloatText(nextRow[labelCol] || nextRow[0] || '');
      if (
        !nextFirst ||
        !/^(?:日本語|学歴|性別|年齢|給与|資格|経験|海外|求人|就業|勤務|休日|賞与|昇給|備考)/.test(
          nextFirst
        )
      ) {
        for (let c = labelCol + 1; c < nextRow.length; c++) {
          const val = sanitizeExcelFloatText(nextRow[c]);
          if (!val) continue;
          if (/不問/.test(val)) {
            if (
              new RegExp(`${CHECK_GLYPH_RX.source}\\s*不問|不問\\s*${CHECK_GLYPH_RX.source}`).test(val)
            ) {
              fumonCheckedInText = true;
            }
          } else {
            candidateCells.push(val);
          }
        }
      }
    }

    let fumonCheckedByAnchor = false;
    if (fumonCol >= 0 && Array.isArray(anchors) && anchors.length > 0) {
      fumonCheckedByAnchor = anchors.some((anc) => {
        if (anc.r1 > absRow || absRow > anc.r2) return false;
        const targetCol = Math.max(anc.c2, Math.round((anc.c1 + anc.c2) / 2));
        return Math.abs(targetCol - fumonCol) <= 1 || (anc.c1 <= fumonCol && fumonCol <= anc.c2);
      });
    }

    const joined = candidateCells.join(' ');
    const safePositiveText = joined
      .replace(/[^\n。()（）|｜]{1,36}(?:NG|不可|採用不可|応募不可|対象外|受け入れ不可|除く)/gi, ' ')
      .trim();
    const matched = CANONICAL_NAT_ALIASES.filter((e) => e.rx.test(safePositiveText)).map(
      (e) => e.canonical
    );
    if (matched.length > 0 && !fumonCheckedInText && !fumonCheckedByAnchor) {
      return Array.from(new Set(matched));
    }
  }
  return [];
};

const extractKyujinCompensationAndBenefits = (params: {
  rawText?: string;
  rows?: unknown[][];
  anchors?: ExcelAnchor[];
  rowOffset?: number;
}) => {
  const rawText = String(params.rawText || '');
  const rows = Array.isArray(params.rows) ? params.rows : [];
  const anchors = Array.isArray(params.anchors) ? params.anchors : [];
  const rowOffset = params.rowOffset || 0;
  const bikoText = extractBikoSectionText(rawText, rows);

  const cleanCellJoin = (arr: string[]) =>
    arr
      .map((x) => sanitizeExcelFloatText(stripKyujinFormBoilerplate(x)))
      .filter(Boolean)
      .join(' ')
      .replace(/[|｜]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();

  // Collect labeled row values from Excel rows if present
  let excelBonusText = '';
  let excelBonusYesNo: 'yes' | 'no' | '' = '';
  let excelRaiseText = '';
  let excelRaiseYesNo: 'yes' | 'no' | '' = '';
  let excelNightText = '';
  let excelRentText = '';
  let excelMovingText = '';
  let excelMealText = '';
  let excelCommuteText = '';
  let excelCommuteChoice: 'full' | 'capped' | 'none' | '' = '';

  const checkRowYesNoAnchor = (rIdx: number, row: unknown[]): 'yes' | 'no' | '' => {
    const absRow = rIdx + rowOffset;
    let yesCol = -1;
    let noCol = -1;
    for (let c = 0; c < row.length; c++) {
      const s = sanitizeExcelFloatText(row[c]);
      if (!s) continue;
      if (new RegExp(`${CHECK_GLYPH_RX.source}\\s*(?:あり|有)`).test(s)) return 'yes';
      if (new RegExp(`${CHECK_GLYPH_RX.source}\\s*(?:なし|無)`).test(s)) return 'no';
      if (/^(?:あり|有)$/.test(s)) yesCol = c;
      if (/^(?:なし|無)$/.test(s)) noCol = c;
    }
    for (const anc of anchors) {
      if (anc.r1 <= absRow && absRow <= anc.r2) {
        const targetCol = Math.max(anc.c2, Math.round((anc.c1 + anc.c2) / 2));
        if (noCol >= 0 && Math.abs(targetCol - noCol) <= 1) return 'no';
        if (yesCol >= 0 && Math.abs(targetCol - yesCol) <= 1) return 'yes';
      }
    }
    return '';
  };

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const strRow = row.map((v) => sanitizeExcelFloatText(v));
    for (let c = 0; c < strRow.length; c++) {
      const cell = strRow[c];
      if (!cell) continue;
      const rightCells = strRow.slice(c + 1).filter(Boolean);
      const rightJoined = cleanCellJoin(rightCells);

      if (/^(?:賞与|ボーナス)[：:\s]*$/.test(cell) || (/^賞与/.test(cell) && !/昇給/.test(cell) && cell.length <= 14)) {
        const yn = checkRowYesNoAnchor(r, row);
        if (yn) excelBonusYesNo = yn;
        if (rightJoined) excelBonusText = `${excelBonusText} ${rightJoined}`.trim();
      }
      if (/^(?:昇給)[：:\s]*$/.test(cell) || (/^昇給/.test(cell) && !/賞与/.test(cell) && cell.length <= 14)) {
        const yn = checkRowYesNoAnchor(r, row);
        if (yn) excelRaiseYesNo = yn;
        if (rightJoined) excelRaiseText = `${excelRaiseText} ${rightJoined}`.trim();
      }
      if (/^(?:昇給・賞与|賞与・昇給)/.test(cell) && rightJoined) {
        excelBonusText = `${excelBonusText} ${rightJoined}`.trim();
        excelRaiseText = `${excelRaiseText} ${rightJoined}`.trim();
      }
      if (/夜勤手当/.test(cell) && rightJoined) {
        excelNightText = `${excelNightText} ${rightJoined}`.trim();
      }
      if (/^(?:家賃|寮費|家賃補助|住宅手当|住居費)/.test(cell) && rightJoined) {
        excelRentText = `${excelRentText} ${rightJoined}`.trim();
      }
      if (/(?:国内引っ越し|引っ越し費用|引越費用|引っ越し移動負担|赴任旅費)/.test(cell) && rightJoined) {
        const yn = checkRowYesNoAnchor(r, row);
        const cleanedRight = rightJoined
          .replace(/^(?:無\s+有|有\s+無)\s*/, '')
          .replace(/上限\s*円$/, '')
          .trim();
        if (/\d|上限|全額|実費/.test(cleanedRight)) {
          excelMovingText = cleanedRight;
        } else if (yn === 'no') {
          excelMovingText = 'なし';
        } else if (yn === 'yes') {
          excelMovingText = cleanedRight || 'あり';
        }
      }
      if (/(?:まかない|賄い|食事補助|食事提供|昼食補助)/.test(cell) && rightJoined) {
        const yn = checkRowYesNoAnchor(r, row);
        if (rightJoined && !/^(?:無\s+有|有\s+無)$/.test(rightJoined)) {
          excelMealText = rightJoined;
        } else if (yn === 'no') {
          excelMealText = 'なし';
        } else if (yn === 'yes') {
          excelMealText = 'あり';
        }
      }
      if (/^(?:交通費(?:上限|補助)?|通勤手当(?:上限)?)[：:\s]*$/.test(cell) || (/^(?:交通費|通勤手当)/.test(cell) && cell.length <= 16)) {
        const absRow = r + rowOffset;
        let fullCol = -1;
        let capCol = -1;
        let noneCol = -1;
        for (let cc = c + 1; cc < strRow.length; cc++) {
          const s = strRow[cc];
          if (!s) continue;
          if (new RegExp(`${CHECK_GLYPH_RX.source}\\s*全額支給|全額支給\\s*${CHECK_GLYPH_RX.source}`).test(s)) {
            excelCommuteChoice = 'full';
          } else if (new RegExp(`${CHECK_GLYPH_RX.source}\\s*上限あり|上限あり\\s*${CHECK_GLYPH_RX.source}`).test(s)) {
            excelCommuteChoice = 'capped';
          } else if (new RegExp(`${CHECK_GLYPH_RX.source}\\s*(?:支給なし|なし|無)|(?:支給なし)\\s*${CHECK_GLYPH_RX.source}`).test(s)) {
            excelCommuteChoice = 'none';
          }
          if (/全額支給/.test(s)) fullCol = cc;
          if (/上限あり/.test(s)) capCol = cc;
          if (/支給なし/.test(s)) noneCol = cc;
        }
        for (const anc of anchors) {
          if (anc.r1 <= absRow && absRow <= anc.r2) {
            const targetCol = Math.max(anc.c2, Math.round((anc.c1 + anc.c2) / 2));
            if (noneCol >= 0 && Math.abs(targetCol - noneCol) <= 1) excelCommuteChoice = 'none';
            else if (capCol >= 0 && Math.abs(targetCol - capCol) <= 1) excelCommuteChoice = 'capped';
            else if (fullCol >= 0 && Math.abs(targetCol - fullCol) <= 1) excelCommuteChoice = 'full';
          }
        }
        if (rightJoined) {
          excelCommuteText = `${excelCommuteText} ${rightJoined}`.trim();
        }
      }
    }
  }

  const combinedText = stripKyujinFormBoilerplate(`${rawText}\n${bikoText}`);

  // 1) Bonus
  const bikoBonusM = bikoText.match(/賞与[：:\s|｜]*([^\n。|｜]{1,45})/);
  const textBonusLineM = combinedText.match(/(?:^|\n|\|)\s*賞与\s*[：:|｜\s]+([^\n]{1,65})/);
  const bonusRawHint = [
    excelBonusYesNo === 'yes' ? '賞与あり' : excelBonusYesNo === 'no' ? '賞与なし' : '',
    excelBonusText,
    bikoBonusM ? `賞与 ${bikoBonusM[1]}` : '',
    textBonusLineM ? `賞与 ${textBonusLineM[1]}` : '',
  ]
    .filter(Boolean)
    .join(' ');
  const bonusNorm = normalizeBonusInfo(
    excelBonusYesNo === 'yes' ? '賞与あり' : excelBonusYesNo === 'no' ? '賞与なし' : '',
    '',
    `${bonusRawHint} ${combinedText}`
  );

  // 2) Salary Raise (昇給)
  let salaryRaise = '';
  const raiseLineM = combinedText.match(/(?:^|\n|\|)\s*昇給\s*[：:|｜\s]*([^\n|｜]{1,45})/);
  const bikoRaiseM = bikoText.match(/昇給\s*[：:\s|｜]*([^\n。|｜]{1,45})/);
  const raiseSource = [excelRaiseText, bikoRaiseM?.[1] || '', raiseLineM?.[1] || '']
    .map((s) =>
      s
        .replace(UNCHECKED_GLYPH_STRIP_RX, '')
        .replace(/(?:無\s+有|有\s+無)/g, '')
        .replace(/^\s*昇給\s*[：:|｜]?\s*/, '')
        .trim()
    )
    .find((s) => s && !/^(?:賞与|夜勤|交通費|休日)$/.test(s));
  if (excelRaiseYesNo === 'no' || /^(?:なし|無)$/.test(raiseSource || '')) {
    salaryRaise = '昇給なし';
  } else if (
    excelRaiseYesNo === 'yes' ||
    (raiseSource &&
      (/あり|有|年\s*\d+\s*回|実績|業績|円|%|％/.test(raiseSource) ||
        new RegExp(CHECK_GLYPH_RX.source).test(raiseSource)))
  ) {
    const cleanRaiseDetail = (raiseSource || '')
      .replace(new RegExp(CHECK_GLYPH_RX.source, 'g'), '')
      .replace(/^(?:あり|有)\s*/, '')
      .replace(/^[（(]+|[）)]+$/g, '')
      .trim();
    salaryRaise = cleanRaiseDetail ? `昇給あり（${cleanRaiseDetail}）` : '昇給あり';
  }

  // 3) Night Shift Allowance (夜勤手当)
  let nightShiftAllowance = '';
  const nightLineM = combinedText.match(
    /(?:夜勤手当)\s*[：:|｜\s]*([^\n|｜]{1,45})/
  );
  const bikoNightM = bikoText.match(/(?:夜勤手当)\s*[：:\s|｜]*([^\n。|｜]{1,45})/);
  const nightCandidate = [excelNightText, bikoNightM?.[1] || '', nightLineM?.[1] || '']
    .map((s) =>
      sanitizeExcelFloatText(s)
        .replace(UNCHECKED_GLYPH_STRIP_RX, '')
        .replace(/^[:：|｜\s]+/, '')
        .trim()
    )
    .find(
      (s) =>
        s &&
        (/\d/.test(s) || /^(?:なし|無|規定による)/.test(s)) &&
        !/^(?:円|\/回|円\/回)$/.test(s)
    );
  if (nightCandidate) {
    nightShiftAllowance = nightCandidate;
  }

  // 4) Rent / 家賃 (from table & 備考)
  let rentNote = '';
  const rentCandidates = [
    excelRentText,
    ...((`${rawText}\n${bikoText}`).match(
      /(?:家賃(?:補助|上限)?|寮費|住宅手当)\s*[：:|｜\s]*(?:月(?:額)?|約|自己負担|上限)?\s*[0-9０-９,，.]+\s*万?円[^\n。|｜]{0,28}/g
    ) || []),
  ];
  const validRent = rentCandidates
    .map((s) =>
      sanitizeExcelFloatText(s)
        .replace(/[|｜]+/g, ' ')
        .replace(/[（(]([^()（）]+)[)）]/g, '・$1')
        .replace(/\s+/g, ' ')
        .trim()
    )
    .find((s) => s && /\d/.test(s) && !/上限\s*円|実費を上回る/.test(s));
  if (validRent) {
    rentNote = /^(?:家賃|寮費|住宅)/.test(validRent) ? validRent : `家賃 ${validRent}`;
  }

  // 5) Moving Allowance / 引っ越し費用上限 (from table & 備考)
  let movingAllowance = '';
  const bikoMovingM = bikoText.match(
    /(?:国内引っ越し(?:移動)?負担|引っ越し(?:費用|移動)?(?:負担|上限|補助)?|引越(?:費用|補助)?(?:上限)?|赴任旅費)\s*[：:|｜\s]*([^\n。]{1,50})/
  );
  const movingLineM = rawText.match(
    /(?:国内引っ越し(?:移動)?負担|引っ越し(?:費用|移動)?(?:負担|上限|補助)?|引越(?:費用|補助)?(?:上限)?|赴任旅費)\s*[：:|｜\s]*([^\n]{1,60})/
  );
  const normalizeBoolChoiceText = (s: string) =>
    sanitizeExcelFloatText(s)
      .replace(UNCHECKED_GLYPH_STRIP_RX, '')
      .replace(new RegExp(CHECK_GLYPH_RX.source, 'g'), '')
      .replace(/[|｜]+/g, ' ')
      .replace(/(^|[\s・/／])(?:無\s*[・/／\s]*有|有\s*[・/／\s]*無)(?=$|[\s・/／])/g, '$1')
      .replace(/\s+/g, ' ')
      .trim();

  const movingCandidates = [
    excelMovingText,
    bikoMovingM?.[1] || '',
    movingLineM?.[1] || '',
  ]
    .map((raw) => {
      const checkedNo = new RegExp(
        `${CHECK_GLYPH_RX.source}\\s*(?:なし|無)|(?:なし|無)\\s*${CHECK_GLYPH_RX.source}`
      ).test(raw);
      const checkedYes = new RegExp(
        `${CHECK_GLYPH_RX.source}\\s*(?:あり|有)|(?:あり|有)\\s*${CHECK_GLYPH_RX.source}`
      ).test(raw);
      return { raw, cleaned: normalizeBoolChoiceText(raw), checkedNo, checkedYes };
    })
    .filter((c) => c.cleaned || c.checkedNo || c.checkedYes);

  const detailedMov = movingCandidates.find(
    (c) => /\d|上限|全額|実費/.test(c.cleaned) && !/^(?:上限\s*円|円)$/.test(c.cleaned)
  );
  const yesMov = movingCandidates.find((c) => c.checkedYes || /\b(?:あり|有)\b/.test(c.cleaned));
  const noMov = movingCandidates.find((c) => c.checkedNo || /^(?:なし|無)$/.test(c.cleaned));

  if (detailedMov) {
    const normalizedMov = detailedMov.cleaned
      .replace(/^(?:あり|有)\s*/, '')
      .replace(/^[（(]+|[）)]+$/g, '')
      .trim();
    movingAllowance = normalizedMov ? `引越費用: ${normalizedMov}` : '引越費用補助あり';
  } else if (yesMov) {
    const normalizedMov = yesMov.cleaned
      .replace(/^(?:あり|有)\s*/, '')
      .replace(/^[（(]+|[）)]+$/g, '')
      .trim();
    movingAllowance = normalizedMov ? `引越費用: ${normalizedMov}` : '引越費用補助あり';
  } else if (noMov) {
    movingAllowance = '引越費用補助なし';
  }

  // 6) Meal Support / まかない (from table & 備考)
  let mealSupport = '';
  const bikoMealM = bikoText.match(
    /(?:まかない|賄い|食事補助|食事提供|昼食補助)\s*[：:|｜\s]*([^\n。]{1,50})/
  );
  const mealLineM = rawText.match(
    /(?:まかない|賄い|食事補助|食事提供|昼食補助)\s*[：:|｜\s]*([^\n]{1,60})/
  );
  const mealCandidates = [excelMealText, bikoMealM?.[1] || '', mealLineM?.[1] || '']
    .map((raw) => {
      const checkedNo = new RegExp(
        `${CHECK_GLYPH_RX.source}\\s*(?:なし|無)|(?:なし|無)\\s*${CHECK_GLYPH_RX.source}`
      ).test(raw);
      const checkedYes = new RegExp(
        `${CHECK_GLYPH_RX.source}\\s*(?:あり|有)|(?:あり|有)\\s*${CHECK_GLYPH_RX.source}`
      ).test(raw);
      return { raw, cleaned: normalizeBoolChoiceText(raw), checkedNo, checkedYes };
    })
    .filter((c) => c.cleaned || c.checkedNo || c.checkedYes);

  const detailedMeal = mealCandidates.find(
    (c) =>
      c.cleaned &&
      !/^(?:あり|有|なし|無)$/.test(c.cleaned) &&
      (/\d|無料|付き|支給|補助|食/.test(c.cleaned) || c.cleaned.length >= 2)
  );
  const yesMeal = mealCandidates.find((c) => c.checkedYes || /^(?:あり|有)$/.test(c.cleaned));
  const noMeal = mealCandidates.find((c) => c.checkedNo || /^(?:なし|無)$/.test(c.cleaned));

  if (detailedMeal) {
    const cleanMeal = detailedMeal.cleaned;
    if (/^(?:まかない|賄い|食事)/.test(cleanMeal)) {
      mealSupport = cleanMeal;
    } else if (/^(?:あり|有)/.test(cleanMeal)) {
      const inner = cleanMeal.replace(/^(?:あり|有)\s*/, '').replace(/^[（(]+|[）)]+$/g, '').trim();
      mealSupport = inner ? `まかないあり（${inner}）` : 'まかないあり';
    } else if (/^(?:無料|付き)/.test(cleanMeal)) {
      mealSupport = `まかない${cleanMeal}`;
    } else {
      mealSupport = `まかない（${cleanMeal.replace(/^[（(]+|[）)]+$/g, '')}）`;
    }
  } else if (yesMeal) {
    mealSupport = 'まかないあり';
  } else if (noMeal) {
    mealSupport = 'まかないなし';
  } else if (/まかない(?:あり|有|無料|付き)/.test(`${rawText}\n${bikoText}`)) {
    const m2 = `${rawText}\n${bikoText}`.match(/まかない(?:あり|有|無料|付き)[^\n。|｜]{0,24}/);
    if (m2) mealSupport = m2[0].trim();
  }

  // 7) Commute Allowance / 交通費上限 (from table & 備考)
  let commuteAllowance = '';
  const bikoCommuteM = bikoText.match(
    /(?:交通費(?:上限|補助|支給)?|通勤手当(?:上限|補助)?)\s*[：:|｜\s]*([^\n。|｜]{1,50})/
  );
  const textCommuteM = `${rawText}\n${bikoText}`.match(
    /(?:交通費(?:上限|補助|支給)?|通勤手当(?:上限|補助)?)\s*[：:|｜\s]*([^\n。|｜]{1,50})/
  );
  const commuteAmtRx = /(?:上限|月(?:額)?)?\s*[0-9０-９,，.]+\s*万?円(?:\s*(?:\/|／)?\s*(?:月|まで|上限))?(?:\s*[（(][^)）]{1,18}[)）])?/;
  const commuteAmountCandidate = [
    excelCommuteText,
    bikoCommuteM?.[1] || '',
    textCommuteM?.[1] || '',
  ]
    .map((s) =>
      sanitizeExcelFloatText(stripKyujinFormBoilerplate(s))
        .replace(UNCHECKED_GLYPH_STRIP_RX, '')
        .replace(new RegExp(CHECK_GLYPH_RX.source, 'g'), '')
        .replace(/全額支給\s*[・/／\s]*上限あり\s*[・/／\s]*支給なし/g, '')
        .replace(/\b(?:全額支給|上限あり|支給なし)\b/g, ' ')
        .replace(/上限\s*円/g, '')
        .replace(/\s+/g, ' ')
        .trim()
    )
    .find((s) => s && /\d/.test(s) && commuteAmtRx.test(s));

  if (commuteAmountCandidate) {
    const amtM = commuteAmountCandidate.match(commuteAmtRx);
    const extracted = amtM ? amtM[0].replace(/\s+/g, ' ').trim() : commuteAmountCandidate;
    commuteAllowance = /^(?:上限|月|実費|全額)/.test(extracted) ? extracted : `上限 ${extracted}`;
  } else if (excelCommuteChoice === 'full') {
    commuteAllowance = '全額支給';
  } else if (excelCommuteChoice === 'none') {
    commuteAllowance = '支給なし';
  } else if (excelCommuteChoice === 'capped') {
    commuteAllowance = '上限あり';
  } else {
    const rawCommuteCheck = `${rawText}\n${bikoText}`;
    if (
      new RegExp(`${CHECK_GLYPH_RX.source}\\s*全額支給|全額支給\\s*${CHECK_GLYPH_RX.source}`).test(
        rawCommuteCheck
      )
    ) {
      commuteAllowance = '全額支給';
    } else if (
      new RegExp(`${CHECK_GLYPH_RX.source}\\s*支給なし|支給なし\\s*${CHECK_GLYPH_RX.source}`).test(
        rawCommuteCheck
      )
    ) {
      commuteAllowance = '支給なし';
    } else if (
      new RegExp(`${CHECK_GLYPH_RX.source}\\s*上限あり|上限あり\\s*${CHECK_GLYPH_RX.source}`).test(
        rawCommuteCheck
      )
    ) {
      commuteAllowance = '上限あり';
    }
  }

  const extraBenefitsParts = [salaryRaise, movingAllowance, mealSupport].filter(Boolean);

  return {
    bonus: bonusNorm.bonus,
    bonusDetail: bonusNorm.bonusDetail,
    salaryRaise,
    nightShiftAllowance,
    rentNote,
    movingAllowance,
    mealSupport,
    commuteAllowance,
    bikoText,
    extraBenefitsSummary: extraBenefitsParts.join(' / '),
  };
};

const extractHousingFromRows = (
  rows: unknown[][] = [],
  anchors: ExcelAnchor[] = [],
  rowOffset = 0,
  extraRentNote = ''
): string => {
  let hRowIdx = -1;
  for (let r = 0; r < rows.length; r++) {
    const rowStr = (rows[r] || []).join(' ');
    if (/提供する住宅設備|住宅設備|寮・社宅|社宅/.test(rowStr)) {
      hRowIdx = r;
      break;
    }
  }
  const suffix = extraRentNote ? `（${extraRentNote}）` : '';
  if (hRowIdx >= 0) {
    const checkRows = [hRowIdx, hRowIdx + 1].filter((idx) => idx < rows.length);
    for (const rIdx of checkRows) {
      const absRow = rIdx + rowOffset;
      for (const anc of anchors || []) {
        if (anc.r1 <= absRow && absRow <= anc.r2) {
          const targetCol = Math.max(anc.c2, Math.round((anc.c1 + anc.c2) / 2));
          if (targetCol >= 10) return '❌ 提供無';
          if (targetCol >= 7 && targetCol <= 9) return `🏠 借上げ宿舎あり${suffix}`;
          if (targetCol <= 6) return `🏠 自社寮あり${suffix}`;
        }
      }
      const row = rows[rIdx] || [];
      for (let c = 0; c < row.length; c++) {
        const cell = String(row[c] || '').trim();
        const prev = c > 0 ? String(row[c - 1] || '').trim() : '';
        if (/[☑✓✔■●レ\uF0FE\uF052\u00FE\u00FC]\s*(自社寮|借上げ宿舎|提供無)/.test(cell)) {
          if (/自社寮/.test(cell)) return `🏠 自社寮あり${suffix}`;
          if (/借上げ/.test(cell)) return `🏠 借上げ宿舎あり${suffix}`;
          if (/提供無/.test(cell)) return '❌ 提供無';
        }
        if (/^[☑✓✔■●レ\uF0FE\uF052\u00FE\u00FC]$/.test(prev)) {
          if (/自社寮/.test(cell)) return `🏠 自社寮あり${suffix}`;
          if (/借上げ/.test(cell)) return `🏠 借上げ宿舎あり${suffix}`;
          if (/提供無/.test(cell)) return '❌ 提供無';
        }
      }
    }
  }
  if (extraRentNote) return `🏠 寮・社宅あり（${extraRentNote}）`;
  return '⚠️ 要確認';
};

const extractSalaryFromRows = (rows: unknown[][] = []): string =>
  extractKyujinSalaryFromRows(rows).salary;

const splitSheetRowsIntoKyujinBlocks = (rows: unknown[][] = []) => {
  const jobCodeRowIndices: number[] = [];
  rows.forEach((r, idx) => {
    const joined = (r || []).join(' ');
    if (/案件番号/.test(joined)) {
      jobCodeRowIndices.push(idx);
    }
  });
  const validStarts: number[] = [];
  jobCodeRowIndices.forEach((idx) => {
    if (validStarts.length === 0 || idx - validStarts[validStarts.length - 1] >= 15) {
      validStarts.push(idx);
    }
  });
  if (validStarts.length <= 1) {
    return [{ startRow: 0, rows }];
  }
  const blocks: Array<{ startRow: number; rows: unknown[][] }> = [];
  for (let i = 0; i < validStarts.length; i++) {
    const s = Math.max(0, validStarts[i] - 5);
    const e =
      i + 1 < validStarts.length ? Math.max(s + 1, validStarts[i + 1] - 5) : rows.length;
    blocks.push({ startRow: s, rows: rows.slice(s, e) });
  }
  return blocks;
};

const extractDetailedKyujinSpecs = (
  rawText: string,
  rows: unknown[][] = []
) => {
  const cleanedText = sanitizeExcelFloatText(stripKyujinFormBoilerplate(rawText));
  let shiftTime = '';

  // 1) Inspect row-based table first for multi-line numbered shifts under 就業時間 / 勤務時間
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] || [];
    const rowStr = row.map((v) => String(v || '').trim()).filter(Boolean).join(' ');
    if (/^(?:就業時間|勤務時間|シフト時間)/.test(rowStr) || /\b(?:就業時間|勤務時間)\b/.test(rowStr)) {
      const collected: string[] = [];
      const sameRowVal = rowStr
        .replace(/^.*?(?:就業時間|勤務時間|シフト時間)[：:\s]*/, '')
        .trim();
      if (sameRowVal && /\d{1,2}[:：]\d{2}|[①②③④]/.test(sameRowVal)) {
        collected.push(sameRowVal);
      }
      for (let nr = r + 1; nr < Math.min(rows.length, r + 6); nr++) {
        const nextStr = (rows[nr] || [])
          .map((v) => String(v || '').trim())
          .filter(Boolean)
          .join(' ');
        if (!nextStr) continue;
        if (/^(?:休憩時間|時間外|残業|休日|年間休日|給与|月給|時給|基本給|賞与|福利厚生|勤務地)/.test(nextStr)) {
          break;
        }
        if (/\d{1,2}[:：]\d{2}|[①②③④⑤]|シフト制|交代制|実働/.test(nextStr)) {
          collected.push(nextStr);
        }
      }
      if (collected.length > 0) {
        shiftTime = sanitizeExcelFloatText(stripKyujinFormBoilerplate(collected.join(' / ')));
        break;
      }
    }
  }

  // 2) Text block extraction for numbered shifts (①...②...③...④...) and pipe-separated PDF lines
  if (!shiftTime) {
    const inlineShiftM = cleanedText.match(
      /(?:就業時間|勤務時間)[ \t]*[：:|｜ \t]+([^\n]{4,90})/i
    );
    if (inlineShiftM && /\d{1,2}[:：]\d{2}|[①②③④]/.test(inlineShiftM[1])) {
      shiftTime = inlineShiftM[1]
        .split(/\s*[|｜]\s*(?=(?:休憩|時間外|残業|休日|年間休日|給与|月給))/)[0]
        .replace(/[|｜]+/g, ' ')
        .trim();
    }
  }
  if (!shiftTime) {
    const shiftBlockM = cleanedText.match(
      /(?:就業時間|勤務時間|シフト)[：:|｜\s]*([\s\S]{4,220}?)(?=(?:\n\s*|[|｜]\s*)(?:休憩|時間外|残業|休日|年間休日|給与|月給|時給|賞与|福利厚生|勤務地|応募|$))/i
    );
    if (shiftBlockM) {
      shiftTime = shiftBlockM[1]
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter(Boolean)
        .join(' / ');
    } else {
      const numberedShifts = cleanedText.match(/[①②③④⑤][^\n]{4,45}/g);
      if (numberedShifts && numberedShifts.length > 0) {
        shiftTime = numberedShifts.map((s) => s.trim()).join(' / ');
      }
    }
  }

  shiftTime = cleanKyujinShiftTimeText(shiftTime);
  let fallbackDurationOvertime = '';
  if (isDurationOnlyNotClockShift(shiftTime)) {
    fallbackDurationOvertime = sanitizeOvertimeHoursText(shiftTime);
    shiftTime = '';
  }

  const explicitAnnualHolidayM = cleanedText.match(
    /(?:年間休日日数|年間休日|年間公休)\s*[：:|｜\s]*(?:約|合計|最低)?\s*(\d{2,3}\s*日[^\n|｜]{0,30})/i
  );
  const holidayM =
    cleanedText.match(/(?:年間休日日数|年間休日|休日(?:・休暇)?)\s*[：:|｜\s]*([^\n|｜]{2,60})/i);
  const rawHolidayVal = (explicitAnnualHolidayM ? explicitAnnualHolidayM[1] : holidayM ? holidayM[1] : '').trim();
  const strippedHolidayBoilerplate = rawHolidayVal
    .replace(/(?:産前産後休暇|産前[・／/]?産後休暇|育児休暇|育児休業|介護休暇|介護休業|慶弔休暇|特別休暇|リフレッシュ休暇|夏季休暇|年末年始休暇|年次有給休暇|有給休暇|シフトに基づく休日|シフト制による休日)/g, ' ')
    .replace(/^[・•●■◆、,\/／\s]+|[・•●■◆、,\/／\s]+$/g, '')
    .trim();
  const holidays = strippedHolidayBoilerplate || (/週休|年間休日|\d+\s*日/.test(rawHolidayVal) ? rawHolidayVal : '');

  // Extract overtimeHours skipping right-column helper questions containing "はあるか、あれば"
  let overtimeHours = '';
  if (Array.isArray(rows) && rows.length > 0) {
    for (const row of rows) {
      const cells = (row || []).map((v) => sanitizeExcelFloatText(v));
      const avgIdx = cells.findIndex((c) => /^(?:月)?平均残業時間[：:\s]*$/.test(c) || /平均残業時間/.test(c));
      const otIdx =
        avgIdx >= 0
          ? avgIdx
          : cells.findIndex((c) => /^(?:時間外労働(?:時間)?|残業時間|残業)[：:\s]*$/.test(c));
      if (otIdx >= 0) {
        const validVals = cells
          .slice(otIdx + 1)
          .filter((c) => c && !/はあるか[、,]?\s*あれば/.test(c))
          .map((c) => sanitizeOvertimeHoursText(c))
          .filter(Boolean);
        if (validVals.length > 0) {
          overtimeHours = validVals[0];
          break;
        }
      }
    }
  }
  if (!overtimeHours) {
    const avgOtM = cleanedText.match(
      /(?:月平均残業時間|平均残業時間)\s*[：:|｜\s]*([^\n|｜]{1,45})/i
    );
    if (avgOtM) {
      overtimeHours = sanitizeOvertimeHoursText(avgOtM[1]);
    }
  }
  if (!overtimeHours) {
    const bikoText = extractBikoSectionText(cleanedText, rows);
    if (bikoText) {
      const bikoOtM = bikoText.match(
        /(?:月平均|平均)?(?:残業|時間外(?:労働)?)(?:時間)?\s*[：:\s]*(月?[^\n。|｜]{1,30})/
      );
      if (bikoOtM) {
        overtimeHours = sanitizeOvertimeHoursText(bikoOtM[1]);
      }
    }
  }
  if (!overtimeHours) {
    const overtimeM = cleanedText.match(
      /(?:残業時間|時間外労働(?:時間)?|残業(?!(?:代|手当|の有無)))\s*[：:|｜\s]*([^\n|｜]{1,45})/i
    );
    overtimeHours =
      (overtimeM ? sanitizeOvertimeHoursText(overtimeM[1]) : '') || fallbackDurationOvertime;
  }

  const commuteM =
    cleanedText.match(/(?:交通費(?:上限|補助)?|通勤手当(?:上限)?)\s*[：:|｜\s]*([^\n|｜]{2,45})/i);
  const rawCommuteSpec = commuteM ? commuteM[1].replace(/[☐□]/g, '').trim() : '';
  const commuteAllowance =
    rawCommuteSpec &&
    !/^(?:全額支給\s*[・/／\s]*上限あり|上限\s*円|無\s*有|有\s*無)$/.test(rawCommuteSpec)
      ? rawCommuteSpec
      : '';

  const estimatedNetSalary = extractEstimatedNetSalaryText(cleanedText);
  const annualSalary = extractAnnualSalaryText(cleanedText);

  const recruitM = cleanedText.match(/(?:募集人数|採用予定人数|募集枠)\s*[：:|｜\s]*([^\n|｜]{1,25})/i);
  const recruitCount = recruitM ? recruitM[1].trim() : '';

  const interviewM = cleanedText.match(/(?:選考方法|面接回数|選考プロセス)\s*[：:|｜\s]*([^\n|｜]{2,60})/i);
  const interviewProcess = interviewM ? interviewM[1].trim() : '';

  const benefitsM = cleanedText.match(/(?:福利厚生|諸手当|特別待遇|資格取得支援)\s*[：:|｜\s]*([^\n]{2,120})/i);
  const insuranceM = cleanedText.match(/(?:加入保険|社会保険)\s*[：:|｜\s]*([^\n|｜]{2,60})/i);
  let specialBenefits = benefitsM ? benefitsM[1].trim() : '';
  if (insuranceM && insuranceM[1].trim() && !/保険/.test(specialBenefits)) {
    specialBenefits = specialBenefits
      ? `${insuranceM[1].trim()}、${specialBenefits}`
      : insuranceM[1].trim();
  }

  const shiftType = detectKyujinShiftType(shiftTime, cleanedText);

  return {
    shiftTime,
    shiftType,
    holidays,
    overtimeHours,
    commuteAllowance,
    estimatedNetSalary,
    annualSalary,
    recruitCount,
    interviewProcess,
    specialBenefits,
  };
};

const parseExcelBlockToKyujin = (
  blockRows: unknown[][] = [],
  sheetName = '',
  anchors: ExcelAnchor[] = [],
  rowOffset = 0,
  fileName = ''
) => {
  let companyName = '';
  let jobCode = '';
  let facilityNameRaw = '';
  let workLocation = '';
  let fallbackLocation = '';
  let jobDescription = '';

  let currentSection: 'header' | 'company' | 'job' = 'header';
  for (let rIdx = 0; rIdx < blockRows.length; rIdx += 1) {
    const row = blockRows[rIdx] || [];
    const nonEmptyRow = row.map((v) => sanitizeExcelFloatText(v)).filter(Boolean);
    const rowJoined = nonEmptyRow.join(' ');
    if (/^(?:会社概要|企業概要|法人概要)$/.test(nonEmptyRow[0] || '') || /\b会社概要\b/.test(rowJoined)) {
      currentSection = 'company';
    } else if (/^(?:求人内容|募集要項|求人詳細)$/.test(nonEmptyRow[0] || '') || /\b求人内容\b/.test(rowJoined)) {
      currentSection = 'job';
    }

    for (let cIdx = 0; cIdx < row.length; cIdx += 1) {
      const cell = sanitizeExcelFloatText(row[cIdx]);
      if (!cell) continue;
      const rightValues = row
        .slice(cIdx + 1)
        .map((v) => sanitizeExcelFloatText(v))
        .filter(Boolean);

      if (!companyName && /^(?:企業名|会社名|法人名|運営会社)$/.test(cell) && rightValues.length > 0) {
        companyName = normalizeKyujinCompanyName(rightValues[0]);
      }
      if (!facilityNameRaw && /^(?:勤務先(?:施設)?|施設名|事業所名|店舗名|就業施設)[：:\s]*$/.test(cell) && rightValues.length > 0) {
        facilityNameRaw = rightValues[0];
        if (!workLocation && rightValues.length > 1) {
          workLocation = rightValues.slice(1).join(' ').trim();
        }
      }
      if (!jobCode && /^(?:案件番号|求人番号)$/.test(cell) && rightValues.length > 0) {
        const candidateCode = stripKyujinPdfNoise(rightValues[0]);
        if (!INVALID_JOB_CODE_LABEL_RX.test(candidateCode)) {
          jobCode = candidateCode;
        }
      }
      if (!workLocation && /^(?:勤務地|就業場所)[：:\s]*$/.test(cell) && rightValues.length > 0) {
        workLocation = rightValues.join(' ').trim();
      }
      if (!fallbackLocation && /^(?:所在地|本社所在地)[：:\s]*$/.test(cell) && rightValues.length > 0) {
        fallbackLocation = rightValues.join(' ').trim();
      }
      if (
        !jobDescription &&
        currentSection !== 'company' &&
        !/事業内容/.test(cell) &&
        /^(?:主な仕事内容|仕事内容|業務内容)[：:\s]*$/.test(cell)
      ) {
        const descLines: string[] = [];
        if (rightValues.length > 0) {
          descLines.push(rightValues.join(' ').trim());
        }
        for (let nr = rIdx + 1; nr < Math.min(blockRows.length, rIdx + 8); nr += 1) {
          const nextRow = (blockRows[nr] || []).map((v) => sanitizeExcelFloatText(v));
          const nextFirst = nextRow.find(Boolean) || '';
          if (
            /^(?:給与|月給|基本給|時給|賃金|総支給|手取り|締め日|支払日|求\s*人|求人条件|求人数|性別不問|年齢|日本語レベル|就業時間|勤務時間|休憩時間|休日|年間休日|残業|応募条件|資格|経験|日本語|福利厚生|社会保険|加入保険|賞与|昇給|交通費|勤務地|勤務先|会社概要|主な事業内容|選考|試用期間)/.test(
              nextFirst
            )
          ) {
            break;
          }
          const nextJoined = nextRow.slice(cIdx).filter(Boolean).join(' ').trim() || nextRow.filter(Boolean).join(' ').trim();
          if (nextJoined && !/^[（(]?[①-⑩0-9]+[)）]?$/.test(nextJoined)) {
            descLines.push(nextJoined);
          }
        }
        if (descLines.length > 0) {
          jobDescription = descLines.join(' ');
        }
      }
    }
  }

  const fullText = sanitizeExcelFloatText(
    blockRows.map((r) => (r || []).map((v) => sanitizeExcelFloatText(v)).join(' ')).join('\n')
  );
  if (!companyName && !jobCode && !workLocation && !facilityNameRaw && !/求人票|特定技能|給与|月給|時給|賃金/.test(fullText)) {
    return null;
  }

  const finalCompany =
    normalizeKyujinCompanyName(
      companyName ||
        fileName
          .replace(/^求人票[_・\-\s]*/i, '')
          .replace(/様.*$/, '')
          .replace(/\.[^.]+$/, '')
    ) || '新規取込企業';

  const facilityName = cleanFacilityNamePreserveFull(facilityNameRaw);
  const cleanArea =
    formatPublicArea(workLocation || facilityNameRaw || fallbackLocation) ||
    formatPublicArea(fullText.slice(0, 400));
  const industry = detectIndustryFromText(
    `${fullText.slice(0, 260)} ${jobDescription}`,
    `${fileName} ${sheetName}`
  );
  const sector = detectSectorFromIndustryOrText(industry, `${fullText} ${jobDescription}`);
  const employmentType = detectEmploymentTypeFromText(fullText, `${fileName} ${sheetName}`);
  const minJlpt = extractJlptLevel(blockRows, anchors, rowOffset);
  const compAndBenefits = extractKyujinCompensationAndBenefits({
    rawText: fullText,
    rows: blockRows,
    anchors,
    rowOffset,
  });
  const housingSupport = extractHousingFromRows(
    blockRows,
    anchors,
    rowOffset,
    compAndBenefits.rentNote
  );
  const salaryParsed = extractKyujinSalaryFromRows(blockRows);
  const salary = salaryParsed.salary;
  const hourlyM = fullText.match(/時給(?!換算|目安)[：:\s]*([0-9,]+\s*円[^\n]*)/);
  const hasMonthlyOrFullTime =
    salaryParsed.salaryType === 'monthly' ||
    /(?:月給|基本給|想定月収|総支給|想定年収|モデル年収|正社員|正職員|社員登用)/.test(fullText);
  const resolvedHourlyWage =
    salaryParsed.salaryType === 'hourly'
      ? salaryParsed.hourlyWage
      : !hasMonthlyOrFullTime && hourlyM
      ? extractKyujinSalaryInfo(`時給 ${hourlyM[1]}`).hourlyWage || hourlyM[1].trim()
      : '';
  const finalEmploymentType =
    !hasMonthlyOrFullTime &&
    salaryParsed.salaryType === 'hourly' &&
    !/tokutei|特定技能|正社員/i.test(fullText)
      ? 'Baito / Làm thêm (アルバイト・パート)'
      : employmentType;
  const specs = extractDetailedKyujinSpecs(fullText, blockRows);
  const netM = fullText.match(/(?:手取り|実収入|ước tính thực nhận)[：:\s]*([^\n]{3,30})/i);
  const expReq = normalizeKyujinExperienceRequirement('', fullText);

  const excelTargetNats = extractExcelTargetNationalities(blockRows, anchors, rowOffset);
  const conds = extractNormalizedKyujinConditions({
    text: fullText,
    minJlpt,
    employmentType: finalEmploymentType,
    existingTargetNationalities: excelTargetNats,
  });

  const combinedSpecialBenefits = [
    specs.specialBenefits,
    compAndBenefits.extraBenefitsSummary,
  ]
    .filter(Boolean)
    .filter((v, i, arr) => arr.indexOf(v) === i)
    .join(' / ');

  const slotIdExcel = `slot_xl_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const resolvedCaseCode =
    extractKyujinCaseNumber(fullText, jobCode, fileName) ||
    extractCleanJobCodeToken(jobCode, facilityName, finalCompany, cleanArea) ||
    generateDeterministicShortJobCode(`${finalCompany}::${cleanArea}::${facilityName}::${sheetName}`, slotIdExcel);

  return {
    companyName: finalCompany,
    sector,
    industry,
    employmentType: finalEmploymentType,
    recruitmentStatus: '募集中',
    targetNationalities: conds.targetNationalities,
    excludedNationalities: conds.excludedNationalities,
    excludedGenders: conds.excludedGenders,
    requiresInJapan: conds.requiresInJapan,
    requiresTokutei: conds.requiresTokutei,
    requiredConditions: conds.requiredConditions,
    ngConditions: conds.ngConditions,
    slot: {
      slotId: slotIdExcel,
      sector,
      industry,
      employmentType: finalEmploymentType,
      jobCode: resolvedCaseCode,
      ...(facilityName ? { facilityName } : {}),
      area: cleanArea || '勤務地要確認',
      shiftTime: specs.shiftTime,
      shiftType: specs.shiftType,
      holidays: specs.holidays,
      overtimeHours: specs.overtimeHours,
      salary,
      nightShiftAllowance: compAndBenefits.nightShiftAllowance,
      estimatedNetSalary: specs.estimatedNetSalary || (netM ? netM[1].trim() : ''),
      annualSalary: specs.annualSalary,
      hourlyWage: resolvedHourlyWage,
      commuteAllowance: compAndBenefits.commuteAllowance || specs.commuteAllowance,
      bonus: compAndBenefits.bonus,
      bonusDetail: compAndBenefits.bonusDetail,
      ...(compAndBenefits.salaryRaise ? { salaryRaise: compAndBenefits.salaryRaise } : {}),
      ...(compAndBenefits.movingAllowance ? { movingAllowance: compAndBenefits.movingAllowance } : {}),
      ...(compAndBenefits.mealSupport ? { mealSupport: compAndBenefits.mealSupport } : {}),
      minJlpt,
      housingSupport,
      recruitmentStatus: '募集中',
      recruitCount: specs.recruitCount,
      interviewProcess: specs.interviewProcess,
      specialBenefits: combinedSpecialBenefits,
      careQualification: '',
      experienceRequirement: expReq,
      jobDescription: sanitizeJobDescriptionForCandidate(jobDescription),
      targetNationalities: conds.targetNationalities,
      excludedNationalities: conds.excludedNationalities,
      excludedGenders: conds.excludedGenders,
      requiresInJapan: conds.requiresInJapan,
      requiresTokutei: conds.requiresTokutei,
      requiredConditions: conds.requiredConditions,
      ngConditions: conds.ngConditions,
    },
  };
};

export const parseExcelFileToKyujinEntries = async (file: File) => {
  const lower = file.name.toLowerCase();
  const buf = await file.arrayBuffer();
  let sheetAnchors: Record<string, ExcelAnchor[]> = {};
  if (lower.endsWith('.xlsx')) {
    try {
      const zip = await JSZip.loadAsync(buf);
      sheetAnchors = await extractExcelCheckedAnchors(zip);
    } catch {
      // fallback without vml anchors
    }
  }
  const wb = XLSX.read(buf, { type: 'array' });
  const entries: Array<{
    companyName: string;
    sector?: string;
    industry: string;
    employmentType?: string;
    recruitmentStatus: string;
    slot: KyujinSlot;
  }> = [];

  wb.SheetNames.forEach((sName, sIdx) => {
    const ws = wb.Sheets[sName];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    const anchors = sheetAnchors[`sheet${sIdx + 1}`] || [];
    const blocks = splitSheetRowsIntoKyujinBlocks(rows);
    const sheetFullText = sanitizeExcelFloatText(
      rows
        .map((r) => (r || []).map((v) => sanitizeExcelFloatText(v)).filter(Boolean).join(' | '))
        .filter(Boolean)
        .join('\n')
    );
    const sheetStartLen = entries.length;
    blocks.forEach((blk) => {
      const parsed = parseExcelBlockToKyujin(
        blk.rows,
        sName,
        anchors,
        blk.startRow,
        file.name
      );
      if (parsed) {
        const blkText = sanitizeExcelFloatText(
          blk.rows
            .map((r) => (r || []).map((v) => sanitizeExcelFloatText(v)).filter(Boolean).join(' | '))
            .filter(Boolean)
            .join('\n')
        );
        const facilityRows = extractMultiFacilityRowsFromText(blkText);
        if (facilityRows.length >= 2) {
          const caseNo = extractKyujinCaseNumber(blkText, parsed.slot.jobCode || '', file.name);
          facilityRows.forEach((fr, fIdx) => {
            const areaClean =
              formatPublicArea(fr.rawAreaHint) ||
              formatPublicArea(parsed.slot.area || '') ||
              parsed.slot.area ||
              '勤務地要確認';
            const facSlotId = `${parsed.slot.slotId}_fac_${fIdx + 1}`;
            const facJobCode =
              caseNo ||
              generateDeterministicShortJobCode(
                `${parsed.companyName}::${areaClean}::${fr.facilityName}::${fIdx}`,
                facSlotId
              );
            entries.push({
              ...parsed,
              slot: {
                ...parsed.slot,
                slotId: facSlotId,
                facilityName: fr.facilityName,
                jobCode: facJobCode,
                area: areaClean,
                shiftTime: fr.shiftTime || parsed.slot.shiftTime,
                shiftType: fr.shiftType || parsed.slot.shiftType,
              },
            });
          });
        } else {
          entries.push(parsed);
        }
      }
    });

    // Handle Sheet 2+ acting as a dedicated facility-shift schedule for Sheet 1's single Kyujin
    if (entries.length === sheetStartLen && sheetStartLen === 1) {
      const extraRows = extractMultiFacilityRowsFromText(sheetFullText);
      if (extraRows.length >= 2) {
        const baseEntry = entries[0];
        const caseNo = extractKyujinCaseNumber(sheetFullText, baseEntry.slot.jobCode || '', file.name);
        const expanded = extraRows.map((fr, fIdx) => {
          const areaClean =
            formatPublicArea(fr.rawAreaHint) ||
            formatPublicArea(baseEntry.slot.area || '') ||
            baseEntry.slot.area ||
            '勤務地要確認';
          const facSlotId = `${baseEntry.slot.slotId}_fac_${fIdx + 1}`;
          const facJobCode =
            caseNo ||
            generateDeterministicShortJobCode(
              `${baseEntry.companyName}::${areaClean}::${fr.facilityName}::${fIdx}`,
              facSlotId
            );
          return {
            ...baseEntry,
            slot: {
              ...baseEntry.slot,
              slotId: facSlotId,
              facilityName: fr.facilityName,
              jobCode: facJobCode,
              area: areaClean,
              shiftTime: fr.shiftTime || baseEntry.slot.shiftTime,
              shiftType: fr.shiftType || baseEntry.slot.shiftType,
            },
          };
        });
        entries.splice(0, 1, ...expanded);
      }
    }
  });

  return entries;
};

export const extractWordTextViaMammoth = async (file: File): Promise<string> => {
  const buf = await file.arrayBuffer();
  try {
    const res = await mammoth.extractRawText({ arrayBuffer: buf });
    const text = String(res.value || '').trim();
    if (text) return text;
  } catch {
    // Fallback to raw document.xml parsing if mammoth hits edge docx
  }
  const zip = await JSZip.loadAsync(buf);
  const docXml = zip.files['word/document.xml']
    ? await zip.files['word/document.xml'].async('string')
    : '';
  return docXml
    .replace(/<\/w:p>/g, '\n')
    .replace(/<\/w:tc>/g, ' | ')
    .replace(/<[^>]+>/g, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
};

// Skip hidden Excel dropdown reference lists placed from column 96 (CR) onward (0-based index >= 95)
export const EXCEL_RIREKISHO_MAX_READ_COLS = 95;

export const extractWorkbookTextForRirekisho = (wb: XLSX.WorkBook): string => {
  return wb.SheetNames.map((sName) => {
    const sheet = wb.Sheets[sName];
    if (!sheet) return '';
    let rangeOpt: XLSX.Range | undefined = undefined;
    if (sheet['!ref']) {
      try {
        const decoded = XLSX.utils.decode_range(sheet['!ref']);
        if (decoded.e.c >= EXCEL_RIREKISHO_MAX_READ_COLS) {
          decoded.e.c = EXCEL_RIREKISHO_MAX_READ_COLS - 1;
        }
        rangeOpt = decoded;
      } catch {
        rangeOpt = undefined;
      }
    }
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: false,
      ...(rangeOpt ? { range: rangeOpt } : {}),
    });
    const lines = rows
      .map((r) =>
        (Array.isArray(r) ? r.slice(0, EXCEL_RIREKISHO_MAX_READ_COLS) : [])
          .map((c) => sanitizeExcelFloatText(c))
          .filter(Boolean)
          .join(' | ')
      )
      .filter(Boolean);
    return lines.length > 0 ? `【シート: ${sName}】\n${lines.join('\n')}` : '';
  })
    .filter(Boolean)
    .join('\n\n')
    .trim();
};

const extractAllPdfPagesWithOcrFallback = async (
  file: File,
  onProgress?: (statusText: string) => void
): Promise<{ text: string; mode: 'text' | 'ocr_images'; meaningfulCharCount: number; numPages: number }> => {
  const pdfResult = await extractPdfWithOcrFallback(file, onProgress, {
    includeVisualImages: false,
  });
  if (pdfResult.text && pdfResult.meaningfulCharCount >= 30) {
    return {
      text: pdfResult.text.trim(),
      mode: 'text',
      meaningfulCharCount: pdfResult.meaningfulCharCount,
      numPages: pdfResult.numPages,
    };
  }
  // Scanned image PDF: OCR every rendered page using Tesseract fallback
  if (pdfResult.renderedImages.length > 0) {
    const pageOcrTexts: string[] = [];
    for (let i = 0; i < pdfResult.renderedImages.length; i++) {
      const img = pdfResult.renderedImages[i];
      onProgress?.(
        `OCR文字認識中（${img.pageNumber}/${pdfResult.renderedImages.length}ページ）...`
      );
      try {
        const ocrPageText = await recognizeCandidateImageWithTesseract(
          `data:${img.mimeType};base64,${img.base64Data}`,
          (pText) => onProgress?.(`ページ${img.pageNumber}: ${pText}`)
        );
        if (ocrPageText.trim()) {
          pageOcrTexts.push(`--- Page ${img.pageNumber}/${pdfResult.numPages} ---\n${ocrPageText.trim()}`);
        }
      } catch {
        // Continue OCR across remaining pages
      }
    }
    const combinedOcr = pageOcrTexts.join('\n\n').trim();
    if (combinedOcr) {
      return {
        text: combinedOcr,
        mode: 'ocr_images',
        meaningfulCharCount: combinedOcr.length,
        numPages: pdfResult.numPages,
      };
    }
  }
  return {
    text: pdfResult.text.trim(),
    mode: pdfResult.mode,
    meaningfulCharCount: pdfResult.meaningfulCharCount,
    numPages: pdfResult.numPages,
  };
};

export const extractPlainTextFromLocalDocumentFile = async (
  file: File,
  onProgress?: (statusText: string) => void
): Promise<{ text: string; fileKind: 'excel' | 'word' | 'pdf' | 'text' | 'other' }> => {
  const lower = file.name.toLowerCase();
  if (lower.endsWith('.xlsx') || lower.endsWith('.xls')) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const allSheetsText = extractWorkbookTextForRirekisho(wb);
    return { text: allSheetsText, fileKind: 'excel' };
  }

  if (lower.endsWith('.docx')) {
    const plainWordText = await extractWordTextViaMammoth(file);
    if (!plainWordText) {
      throw new Error('Word文書 (.docx) からテキストを抽出できませんでした');
    }
    return { text: plainWordText.trim(), fileKind: 'word' };
  }

  if (lower.endsWith('.pdf') || file.type === 'application/pdf') {
    if (file.size > 18 * 1024 * 1024) {
      throw new Error('File PDF vượt quá giới hạn 18MB. Vui lòng nén hoặc tách nhỏ PDF.');
    }
    const pdfExtracted = await extractAllPdfPagesWithOcrFallback(file, onProgress);
    return { text: pdfExtracted.text, fileKind: 'pdf' };
  }

  if (lower.endsWith('.csv') || lower.endsWith('.txt') || file.type.startsWith('text/')) {
    const rawText = await file.text();
    return { text: rawText.trim(), fileKind: 'text' };
  }

  return { text: '', fileKind: 'other' };
};

export const extractRirekishoTextFromLocalFile = async (
  file: File,
  onProgress?: (statusText: string) => void
): Promise<Array<{ text?: string; inlineData?: { mimeType: string; data: string } }>> => {
  const lower = file.name.toLowerCase();
  if (
    lower.endsWith('.xlsx') ||
    lower.endsWith('.xls') ||
    lower.endsWith('.docx') ||
    lower.endsWith('.csv') ||
    lower.endsWith('.txt') ||
    file.type.startsWith('text/')
  ) {
    const localDoc = await extractPlainTextFromLocalDocumentFile(file, onProgress);
    if (!localDoc.text) {
      throw new Error(`Không trích xuất được nội dung văn bản từ "${file.name}".`);
    }
    const prefix =
      localDoc.fileKind === 'excel'
        ? '以下はExcel形式の既存履歴書から抽出した全セル内容です:'
        : localDoc.fileKind === 'word'
        ? '以下はWord (.docx) 形式の履歴書内容です:'
        : '以下はテキスト/CSV形式の履歴書データです:';
    return [{ text: `${prefix}\n\n${localDoc.text}` }];
  }

  if (lower.endsWith('.doc')) {
    throw new Error(
      '旧形式の .doc ファイルは直接読み込めません。.docx または PDF に変換してアップロードしてください。'
    );
  }

  if (file.type.startsWith('image/') || /\.(png|jpe?g|webp|gif)$/i.test(lower)) {
    const compressed = await compressImageFileToBase64(file, 1600, 0.78);
    return [{ inlineData: { mimeType: compressed.mimeType, data: compressed.base64Data } }];
  }

  if (file.size > 18 * 1024 * 1024) {
    throw new Error('File PDF vượt quá giới hạn 18MB. Vui lòng nén hoặc tách nhỏ PDF.');
  }

  const base64Data = await fileToBase64(file);
  const mimeType = file.type || (lower.endsWith('.pdf') ? 'application/pdf' : 'image/png');
  const parts: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }> = [
    { inlineData: { mimeType, data: base64Data } },
  ];

  if (lower.endsWith('.pdf') || mimeType === 'application/pdf') {
    try {
      const pdfExtracted = await extractAllPdfPagesWithOcrFallback(file, onProgress);
      if (pdfExtracted.text) {
        parts.push({ text: `【PDFテキスト抽出参考データ】\n${pdfExtracted.text}` });
      }
    } catch {
      // Keep PDF inlineData even if local pdfjs/OCR extraction fails
    }
  }

  return parts;
};

export const fileToBase64 = (file: Blob): Promise<string> => fileToBase64Raw(file);

export interface ExtractedMultiFacilityRow {
  facilityName: string;
  rawAreaHint: string;
  shiftTime: string;
  shiftType: string;
}

const normalizeDigitsForTime = (str: string): string =>
  str.replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0));

export const extractKyujinCaseNumber = (
  rawText = '',
  existingJobCode = '',
  sourceName = ''
): string => {
  const cleanCodeCandidate = (val: string) =>
    val.replace(/^案件(?:番号)?[：:\s#No.]*/i, '').replace(/^#+/, '').trim();

  const isExplicitLabelInvalid = (val: string) =>
    !val ||
    /^0+$/.test(val) ||
    INVALID_JOB_CODE_LABEL_RX.test(val) ||
    /^案件\d*$/i.test(val) ||
    /^(?:更新日|作成日|公開日|掲載日|アルバイト|パート|募集中|募集終了|特定技能|正社員|要確認)/.test(val);

  const isInvalidOrPlaceholderCode = (val: string) =>
    isExplicitLabelInvalid(val) || GENERIC_JOBCODE_RX.test(val);

  const fromExisting = stripKyujinPdfNoise(String(existingJobCode || '')).trim();
  const existingCodePart = fromExisting.split(/\s*[/／|｜]+\s*/)[0]?.trim() || '';
  const cleanedExisting = cleanCodeCandidate(existingCodePart);
  if (cleanedExisting && !isInvalidOrPlaceholderCode(cleanedExisting) && cleanedExisting.length <= 16) {
    return cleanedExisting;
  }

  const textStr = String(rawText || '');
  const m = textStr.match(
    /(?:案件番号|求人番号|案件[ \t]*No\.?)[ \t]*[：:|｜#]*[ \t]*(?:No\.?[ \t]*)?([A-Za-z0-9\-ー]{1,16})|(?:^|\s)案件[ \t]*[：:#No.]+[ \t]*([0-9]{2,6})(?=\s|$|[|｜\-_])/im
  );
  if (m) {
    const matched = cleanCodeCandidate(m[1] || m[2] || '');
    if (matched && !isExplicitLabelInvalid(matched)) return matched;
  }

  const cleanFileName = String(sourceName || '')
    .replace(/\.[^.]+$/, '')
    .trim();
  if (cleanFileName) {
    const fnTaggedM = cleanFileName.match(
      /(?:案件(?:番号)?|求人番号|No\.?|#)[ \t]*[-_: \t]*([A-Za-z]?\d{2,5})(?![0-9])/i
    );
    if (fnTaggedM && !isExplicitLabelInvalid(fnTaggedM[1].trim())) {
      return fnTaggedM[1].trim();
    }
    const fnLeadM = cleanFileName.match(/^(\d{2,5})(?=[_\-\s・【（(]|$)/);
    if (fnLeadM && !isExplicitLabelInvalid(fnLeadM[1].trim())) {
      return fnLeadM[1].trim();
    }
  }
  return '';
};

const extractTimeRangesFromLine = (line: string): string[] => {
  const norm = normalizeDigitsForTime(line);
  const rx = /(\d{1,2})\s*[:：]\s*(\d{2})\s*[〜～~\-－–ー→]\s*(\d{1,2})\s*[:：]\s*(\d{2})/g;
  const ranges: string[] = [];
  let m: RegExpExecArray | null;
  while ((m = rx.exec(norm)) !== null) {
    const h1 = Number(m[1]);
    const m1 = Number(m[2]);
    const h2 = Number(m[3]);
    const m2 = Number(m[4]);
    if (h1 <= 30 && h2 <= 30 && m1 <= 59 && m2 <= 59) {
      const formatted = `${h1}:${String(m1).padStart(2, '0')}〜${h2}:${String(m2).padStart(2, '0')}`;
      if (!ranges.includes(formatted)) ranges.push(formatted);
    }
  }
  return ranges;
};

const isFacilityTableStopOrShiftLabel = (text: string): boolean => {
  const s = text.trim();
  if (!s || s.length < 2 || s.length > 65) return true;
  if (/[。円万]/.test(s)) return true;
  if (
    /^(?:[-=]+|Trang|Page|ページ|求人票|関係社外秘|社外秘|取扱注意|極秘|更新日|作成日|案件番号|求人番号|企業名|会社名|法人名|代表者|所在地|本社所在地|TEL|FAX|URL|ホームページ|会社概要|企業概要|求人内容|募集要項|主な仕事内容|仕事内容|業務内容|主な事業内容|事業内容|対象ビザ|在留資格|海外招へい|施設名|事業所名|店舗名|勤務地名|勤務先名|就業場所名)/i.test(
      s
    )
  ) {
    return true;
  }
  if (
    /^(?:[①-⑳]|\(\d+\)|（\d+）|[0-9]+[.)）]\s*)?(?:就業時間|勤務時間|勤務形態|休憩時間|時間外|残業|休日|年間休日|給与|月給|基本給|時給|賃金|年収|手取り|賞与|交通費|通勤手当|福利厚生|諸手当|待遇|試用期間|選考|応募|資格|経験|日本語|JLPT|実働|シフト(?:制|パターン)?|早番|中番|遅番|日勤|夜勤|準夜勤|深夜勤|通常勤務|[A-Da-d]シフト|パターン\d*|枠\d*|時間帯|備考|その他|合計)[：:\s\d()（）]*$/i.test(
      s
    )
  ) {
    return true;
  }
  if (/^\d{4}[-/年]\d{1,2}/.test(s) || /^[\d\s:：〜～~\-－/／|｜()（）.]+$/.test(s)) {
    return true;
  }
  return false;
};

const FACILITY_NAME_KEYWORD_RX =
  /(?:医療院|診療所|クリニック|特養|老健|サ高住|デイサービス(?:センター)?|グループホーム|老人ホーム|施設|ホーム|園|館|院|店|センター|工場|倉庫|事業所|営業所|支店|キッチン|ガーデン|コート|ヴィラ|プラザ|パーク|ハウス|スクエア|ケア|サポート|スタイル|レジデンス|ホテル|リゾート|荘|庵|舎|堂|工房)/;

const PREF_PAREN_SUFFIX_RX = new RegExp(
  `[（(]\\s*(?:${PREFECTURE_47_RX_SRC})(?:[^()（）]{0,20})\\s*[)）]\\s*$`
);

const parseFacilityPrefixSegments = (rawPrefix: string) => {
  const cleaned = rawPrefix
    .replace(/^[①-⑳・■●◆▶▷※\-\s]+/, '')
    .replace(/^\d{1,2}[.)）]\s+/, '')
    .replace(/[：:\s/／|｜]+$/, '')
    .trim();
  const cols = cleaned
    .split(/\s*[|｜\t]+\s*/)
    .map((c) => c.trim())
    .filter(Boolean);
  const firstCol = cols[0] || cleaned;
  const facName = firstCol.replace(PREF_PAREN_SUFFIX_RX, '').trim() || firstCol;
  const rawAreaHint = cols.length >= 2 ? cols.join(' ') : firstCol;
  return { firstCol, facName, rawAreaHint };
};

const looksLikeFacilityHeader = (rawPrefix: string): boolean => {
  const { firstCol, facName, rawAreaHint } = parseFacilityPrefixSegments(rawPrefix);
  if (isFacilityTableStopOrShiftLabel(firstCol) || isFacilityTableStopOrShiftLabel(facName)) {
    return false;
  }
  if (!/[\u3040-\u30ff\u4e00-\u9fafA-Za-z]{2,}/.test(facName)) return false;
  if (FACILITY_NAME_KEYWORD_RX.test(facName)) return true;
  if (PREF_PAREN_SUFFIX_RX.test(firstCol)) return true;
  if (colsHasPrefecture(rawAreaHint) && firstCol.length >= 3) return true;
  return false;
};

const colsHasPrefecture = (text: string): boolean =>
  new RegExp(PREFECTURE_47_RX_SRC).test(text);

export const extractMultiFacilityRowsFromText = (
  rawText = ''
): ExtractedMultiFacilityRow[] => {
  const cleaned = sanitizeExcelFloatText(stripKyujinFormBoilerplate(rawText))
    .replace(/\r/g, '')
    .replace(/-{2,}\s*(?:Trang|Page|ページ)\s*\d+(?:\s*\/\s*\d+)?\s*-{2,}/gi, '\n');

  const lines = cleaned
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  const collected: Array<{ facilityName: string; rawAreaHint: string; times: string[] }> = [];
  let current: { facilityName: string; rawAreaHint: string; times: string[] } | null = null;

  const flushCurrent = () => {
    if (current && current.times.length > 0 && current.facilityName) {
      const existing = collected.find((c) => c.facilityName === current!.facilityName);
      if (existing) {
        current.times.forEach((t) => {
          if (!existing.times.includes(t)) existing.times.push(t);
        });
        if (!colsHasPrefecture(existing.rawAreaHint) && colsHasPrefecture(current.rawAreaHint)) {
          existing.rawAreaHint = current.rawAreaHint;
        }
      } else {
        collected.push({ ...current, times: [...current.times] });
      }
    }
    current = null;
  };

  for (const line of lines) {
    if (
      /^(?:施設名|事業所名|店舗名|勤務先)\s*[|｜\s]+(?:勤務地|住所|所在地|就業時間|勤務時間|時間帯)/i.test(
        line
      )
    ) {
      continue;
    }

    const lineTimes = extractTimeRangesFromLine(line);
    if (lineTimes.length > 0) {
      const normLine = normalizeDigitsForTime(line);
      const firstMatch = normLine.match(
        /\d{1,2}\s*[:：]\s*\d{2}\s*[〜～~\-－–ー→]\s*\d{1,2}\s*[:：]\s*\d{2}/
      );
      const prefix = firstMatch?.index !== undefined ? line.slice(0, firstMatch.index) : '';
      const cleanPrefix = prefix
        .replace(/^[①-⑳・■●◆▶▷\s]+/, '')
        .replace(/[①-⑳\s/／|｜:：,、]+$/, '')
        .trim();

      if (cleanPrefix && looksLikeFacilityHeader(prefix)) {
        flushCurrent();
        const { facName, rawAreaHint } = parseFacilityPrefixSegments(prefix);
        current = {
          facilityName: cleanFacilityNamePreserveFull(facName) || facName,
          rawAreaHint,
          times: [...lineTimes],
        };
      } else if (
        current &&
        (!cleanPrefix ||
          /^(?:[①-⑳・]|シフト|早番|中番|遅番|日勤|夜勤|パターン|時間帯|[A-Da-d]シフト)/.test(
            cleanPrefix
          ))
      ) {
        lineTimes.forEach((t) => {
          if (!current!.times.includes(t)) current!.times.push(t);
        });
      } else {
        flushCurrent();
      }
    } else if (looksLikeFacilityHeader(line)) {
      flushCurrent();
      const { facName, rawAreaHint } = parseFacilityPrefixSegments(line);
      current = {
        facilityName: cleanFacilityNamePreserveFull(facName) || facName,
        rawAreaHint,
        times: [],
      };
    } else if (current && current.times.length > 0) {
      if (
        /^(?:休日|年間休日|給与|月給|基本給|時給|賞与|福利厚生|待遇|選考|備考|応募|会社概要|求人内容)/.test(
          line
        ) ||
        line.length > 45
      ) {
        flushCurrent();
      }
    }
  }
  flushCurrent();

  if (collected.length >= 2) {
    return collected.map((entry) => {
      const shiftTime = entry.times.join(' / ');
      return {
        facilityName: entry.facilityName,
        rawAreaHint: entry.rawAreaHint,
        shiftTime,
        shiftType: detectKyujinShiftType(shiftTime, ''),
      };
    });
  }

  // Fallback for last-page 「募集施設 / 募集施設一覧 / 勤務先一覧」 tables that list facilities + areas without repeating shift times
  const sectionIdx = lines.findIndex((l) =>
    /^(?:[■●◆▶▷※【\[]*\s*)?(?:募集施設(?:一覧)?|対象施設(?:一覧)?|配属先施設(?:一覧)?|勤務先一覧|施設一覧)\s*[】\]]?$/i.test(
      l.replace(/[|｜:：\s]+$/g, '')
    ) ||
    /(?:^|\|)\s*募集施設(?:一覧)?\s*(?:$|\|)/.test(l)
  );
  if (sectionIdx >= 0) {
    const tableFacilities: ExtractedMultiFacilityRow[] = [];
    for (let i = sectionIdx + 1; i < lines.length; i++) {
      const line = lines[i];
      if (
        /^(?:会社概要|企業概要|応募方法|選考方法|備考)$/.test(line.replace(/[|｜:：\s]+$/g, ''))
      ) {
        break;
      }
      if (
        /^(?:No\.?|番号|施設名|事業所名|店舗名|勤務先)\s*(?:[|｜\t\s]+(?:施設名|施設形態|勤務地|住所|所在地|電話|TEL|アクセス|最寄|定員|備考))*/i.test(
          line
        ) &&
        !FACILITY_NAME_KEYWORD_RX.test(line.replace(/施設名|事業所名|施設形態/g, ''))
      ) {
        continue;
      }
      const cols = line
        .split(/\s*[|｜\t]+\s*/)
        .map((c) => c.trim())
        .filter(Boolean);
      const strippedFirst = (cols[0] || line)
        .replace(/^(?:\d{1,2}[.)）\s]+|[①-⑳・■●◆▶▷※\-\s]+)/, '')
        .trim();
      const candFacRaw =
        /^\d{1,2}$/.test(strippedFirst) && cols[1] ? cols[1] : strippedFirst;
      const candFac = cleanFacilityNamePreserveFull(candFacRaw);
      if (
        candFac &&
        candFac.length >= 3 &&
        !isFacilityTableStopOrShiftLabel(candFac) &&
        (FACILITY_NAME_KEYWORD_RX.test(candFac) || colsHasPrefecture(line))
      ) {
        const times = extractTimeRangesFromLine(line);
        const shiftTime = times.join(' / ');
        const rawAreaHint = cols.length >= 2 ? cols.join(' ') : line;
        if (!tableFacilities.some((f) => f.facilityName === candFac)) {
          tableFacilities.push({
            facilityName: candFac,
            rawAreaHint,
            shiftTime,
            shiftType: shiftTime ? detectKyujinShiftType(shiftTime, '') : '',
          });
        }
      }
    }
    if (tableFacilities.length >= 2) {
      return tableFacilities;
    }
  }

  return [];
};

export const expandKyujinItemsWithFacilityRows = <T extends Record<string, unknown>>(
  items: T[],
  rawText: string,
  sourceName = ''
): T[] => {
  if (!Array.isArray(items) || items.length === 0) return items;
  const facilityRows = extractMultiFacilityRowsFromText(rawText);
  if (facilityRows.length < 2) return items;

  // Only auto-expand when the parser returned a single merged item (or fewer items than facilities under 1 company)
  const uniqueCompanies = new Set(
    items.map((it) => normalizeKyujinCompanyName(String(it.companyName || '')))
  );
  if (items.length >= facilityRows.length && uniqueCompanies.size <= 1) {
    return items;
  }
  if (items.length > 1) return items;

  const base = items[0];
  const caseNo = extractKyujinCaseNumber(rawText, String(base.jobCode || ''), sourceName);
  const baseArea = formatPublicArea(String(base.area || '')) || String(base.area || '');

  return facilityRows.map((fr, fIdx) => {
    const areaFromRow = formatPublicArea(fr.rawAreaHint);
    const resolvedArea = areaFromRow || baseArea || '勤務地要確認';
    const resolvedJobCode =
      caseNo ||
      generateDeterministicShortJobCode(
        `${String(base.companyName || '')}::${resolvedArea}::${fr.facilityName}::${fIdx}`,
        `${sourceName}_${fIdx}`
      );
    const resolvedShiftTime = fr.shiftTime || String(base.shiftTime || '');
    return {
      ...base,
      facilityName: fr.facilityName,
      jobCode: resolvedJobCode,
      area: resolvedArea,
      shiftTime: resolvedShiftTime,
      shiftType: fr.shiftType || String(base.shiftType || ''),
    };
  });
};

const extractMultiLineCompanyNameFromBlock = (
  block: string,
  fallbackFullText = '',
  sourceTitle = ''
): string => {
  const tryExtractFromTarget = (target: string): string => {
    const lines = target.split(/\r?\n/).map((l) => l.trim());
    for (let i = 0; i < lines.length; i += 1) {
      const line = lines[i];
      const labelM = line.match(/^(?:企業名|会社名|法人名|運営会社|Công ty)\s*[：:|｜\s]*(.*)$/i);
      if (labelM) {
        const collected: string[] = [];
        const firstPart = labelM[1].split(/[|｜]/)[0].trim();
        if (firstPart) collected.push(firstPart);
        for (let j = i + 1; j < Math.min(lines.length, i + 5); j += 1) {
          const nextLine = lines[j];
          if (!nextLine) break;
          if (
            /^(?:代表(?:者|取締役)?|理事長|施設長|所在地|本社所在地|TEL|FAX|URL|更新日|作成日|法人番号|事業所番号|求人番号|案件番号|勤務地|勤務先|給与|月給|基本給|会社概要|求人内容)[：:|｜\s]/i.test(
              nextLine
            )
          ) {
            break;
          }
          if (/^[①-⑳]|【[^】]+】/.test(nextLine) || new RegExp(CORPORATE_LEGAL_ENTITY_SOURCE, 'i').test(nextLine)) {
            collected.push(nextLine.split(/[|｜]/)[0].trim());
          } else {
            break;
          }
        }
        const joined = collected.join(' ').trim();
        const normalized = normalizeKyujinCompanyName(joined);
        if (normalized) return normalized;
      }
      // Also check inline 【〇〇グループ】 ①法人名... even without 企業名 label on same line
      if (/^\s*【[^】]{2,36}】\s*[①-⑳]/.test(line)) {
        const inlineLines = [line];
        for (let j = i + 1; j < Math.min(lines.length, i + 4); j += 1) {
          if (/^[①-⑳]/.test(lines[j])) inlineLines.push(lines[j]);
          else break;
        }
        const normalized = normalizeKyujinCompanyName(inlineLines.join(' '));
        if (normalized) return normalized;
      }
    }

    // Search for any explicit legal entity inside text before falling back to filename
    const entityM = target.match(
      new RegExp(`(${CORPORATE_LEGAL_ENTITY_SOURCE}[^\\s|｜\\n、。()（）]{2,26})`, 'i')
    );
    if (entityM) {
      const normalized = normalizeKyujinCompanyName(entityM[1]);
      if (normalized) return normalized;
    }
    return '';
  };

  const fromBlock = tryExtractFromTarget(block);
  if (fromBlock) return fromBlock;
  if (fallbackFullText && fallbackFullText !== block) {
    const fromFull = tryExtractFromTarget(fallbackFullText);
    if (fromFull) return fromFull;
  }
  const cleanTitle = normalizeKyujinCompanyName(
    String(sourceTitle || '')
      .replace(/^案件\s*\d+[-_・\s]*/i, '')
      .replace(/\.[^.]+$/, '')
      .trim()
  );
  return cleanTitle || '新規取込企業';
};

const extractHousingDetailFromBlock = (block: string): string => {
  const isNoHousing =
    /[☑✓✔■●〇○レ]\s*提供無|提供無\s*[☑✓✔■●〇○レ]/.test(block) ||
    (/提供無|寮なし|社宅なし/.test(block) && !/[☑✓✔■●〇○レ]\s*(?:自社寮|借上げ)/.test(block));
  if (isNoHousing) return '❌ 提供無';

  const hasRentOrDetail = block.match(
    /(?:家賃|寮費|月額)[：:\s]*(?:約?\s*\d{1,3}(?:,\d{3})*\s*円[^\n。|｜]{0,40})|(?:一人暮らし部屋|家電家具付|家具家電付|個室)[^\n。|｜]{0,30}/g
  );
  const cleanDetailParts = Array.from(
    new Set(
      (hasRentOrDetail || [])
        .map((p) =>
          p
            .replace(/[|｜]+/g, ' ')
            .replace(/[（(]([^()（）]+)[)）]/g, '・$1')
            .replace(/\s+/g, ' ')
            .trim()
        )
        .filter((p) => p && !/上限\s*円|実費を上回る/.test(p))
    )
  ).slice(0, 3);
  const parenSuffix = cleanDetailParts.length > 0 ? `（${cleanDetailParts.join('・')}）` : '';

  if (/[☑✓✔■●〇○レ]\s*借上げ|借上げ[^\n]{0,12}[☑✓✔■●〇○レ]|借上げ宿舎|借り上げ/.test(block)) {
    return normalizeHousingDisplay(`借上げ宿舎あり${parenSuffix}`);
  }
  if (/[☑✓✔■●〇○レ]\s*自社寮|自社寮[^\n]{0,12}[☑✓✔■●〇○レ]|自社寮/.test(block)) {
    return normalizeHousingDisplay(`自社寮あり${parenSuffix}`);
  }
  if (/寮あり|社宅/.test(block)) {
    return normalizeHousingDisplay(`寮・社宅あり${parenSuffix}`);
  }
  return '⚠️ 要確認';
};

const splitMultiCaseKyujinPages = (
  cleanedRaw: string
): Array<{ blockText: string; caseNumberHint: string; areaOverride: string }> => {
  const pageChunks = cleanedRaw
    .split(/(?=---+\s*(?:Trang|Page|ページ)\s*\d+(?:\s*\/\s*\d+)?\s*---+)/gi)
    .map((p) => p.trim())
    .filter(Boolean);

  if (pageChunks.length >= 2) {
    const caseCodeRx = /(?:案件番号|求人番号|案件\s*No\.?)\s*[：:|｜\sNo.#]*([A-Za-z0-9\-ー]{2,16})/i;
    const casePages: Array<{ pageText: string; caseCode: string }> = [];
    const summaryPages: string[] = [];

    for (const chunk of pageChunks) {
      const m = chunk.match(caseCodeRx);
      const code = m ? m[1].replace(/^#+/, '').trim() : '';
      const hasCoreFields =
        /(?:企業名|会社名|給与|月給|基本給|仕事内容|勤務地|就業時間)/.test(chunk);
      if (code && hasCoreFields && !casePages.some((cp) => cp.caseCode.toLowerCase() === code.toLowerCase())) {
        casePages.push({ pageText: chunk, caseCode: code });
      } else {
        summaryPages.push(chunk);
      }
    }

    if (casePages.length >= 2) {
      const summaryText = summaryPages.join('\n');
      return casePages.map((cp, idx) => {
        let areaOverride = '';
        if (summaryText) {
          const escapedCode = escapeRegexLiteral(cp.caseCode);
          const refLines = summaryText
            .split(/\r?\n/)
            .filter((l) => new RegExp(`(?:^|\\b|#|｜|\\|)${escapedCode}(?:\\b|$|｜|\\|)`, 'i').test(l));
          for (const rl of refLines) {
            const afterCode = rl.split(new RegExp(escapedCode, 'i')).slice(1).join(' ');
            const pub = formatPublicArea(afterCode || rl);
            if (pub && pub !== '勤務地要確認') {
              areaOverride = pub;
              break;
            }
          }
        }
        // Inherit shared header/salary/housing/bonus from page 1 for page 2+ if missing
        const mergedBlock =
          idx > 0 && casePages[0]
            ? `${cp.pageText}\n\n[共通参考情報]\n${casePages[0].pageText}`
            : cp.pageText;
        return {
          blockText: mergedBlock,
          caseNumberHint: cp.caseCode,
          areaOverride,
        };
      });
    }
  }

  const dividerBlocks = cleanedRaw
    .split(/(?:\n\s*[-=]{4,}\s*\n|\n{3,}(?=(?:企業名|会社名|【|■|Đơn|Job)))/i)
    .map((b) => b.trim())
    .filter((b) => b.length >= 8);
  const targets = dividerBlocks.length > 0 ? dividerBlocks : [cleanedRaw.trim()];
  return targets.map((b) => ({ blockText: b, caseNumberHint: '', areaOverride: '' }));
};

export const parseRawKyujinTextFallback = (rawText: string, sourceTitle = 'Text Nhập Tay') => {
  const cleanedRaw = sanitizeExcelFloatText(stripKyujinFormBoilerplate(rawText));
  const sharedCompanyName = extractMultiLineCompanyNameFromBlock(cleanedRaw, cleanedRaw, sourceTitle);
  const targetBlocks = splitMultiCaseKyujinPages(cleanedRaw);

  const baseItems = targetBlocks.map(({ blockText: block, caseNumberHint, areaOverride }, idx) => {
    // Primary slice is before [共通参考情報] so page-specific case number, area & shift take precedence
    const primarySlice = block.split('\n\n[共通参考情報]\n')[0] || block;
    const facLineM =
      primarySlice.match(/(?:^|\n)\s*(?:勤務先(?:施設)?|施設名|事業所名|店舗名)[：:\s|｜]+([^\n]+)/i) ||
      block.match(/(?:^|\n)\s*(?:勤務先(?:施設)?|施設名|事業所名|店舗名)[：:\s|｜]+([^\n]+)/i);
    const rawFacFirstCol = facLineM
      ? facLineM[1].split(/\s*[|｜]\s*(?=(?:勤務地|所在地|住所|TEL|施設形態|定員|就業|備考))/)[0].trim()
      : '';
    const extractedFacilityName = cleanFacilityNamePreserveFull(rawFacFirstCol);
    const areaM =
      primarySlice.match(/(?:勤務地|就業場所|エリア|Khu vực|Địa điểm)[：:\s|｜]*([^\n]+)/i) ||
      primarySlice.match(/(?:所在地|本社所在地)[：:\s|｜]*([^\n]+)/i) ||
      primarySlice.match(/(?:勤務先)[：:\s|｜]*([^\n]+)/i) ||
      block.match(/(?:勤務地|就業場所|エリア|Khu vực|Địa điểm)[：:\s|｜]*([^\n]+)/i);
    const jlptM =
      primarySlice.match(/(?:日本語(?:能力|レベル)?|JLPT)[^\n]{0,20}\b(N[1-5])\s*以上/i) ||
      block.match(/(?:日本語(?:能力|レベル)?|JLPT)[^\n]{0,20}\b(N[1-5])\s*以上/i) ||
      block.match(/\b(N[1-5])\b/i);
    const salaryInfo =
      extractKyujinSalaryInfo(primarySlice).salaryType !== 'unknown'
        ? extractKyujinSalaryInfo(primarySlice)
        : extractKyujinSalaryInfo(block);
    const specs = extractDetailedKyujinSpecs(primarySlice);
    const sharedSpecs = primarySlice !== block ? extractDetailedKyujinSpecs(block) : specs;
    const compAndBenefits = extractKyujinCompensationAndBenefits({ rawText: block });
    const industry = detectIndustryFromText(block, sourceTitle);
    const sector = detectSectorFromIndustryOrText(industry, block);
    let employmentType = detectEmploymentTypeFromText(block, sourceTitle);
    const hasMonthlyPay =
      salaryInfo.salaryType === 'monthly' ||
      /月給|基本給|想定月収|総支給|正社員/i.test(block);
    if (
      !hasMonthlyPay &&
      salaryInfo.salaryType === 'hourly' &&
      !/tokutei|特定技能|正社員/i.test(block)
    ) {
      employmentType = 'Baito / Làm thêm (アルバイト・パート)';
    }
    const rawInferredArea =
      areaOverride ||
      (areaM
        ? areaM[1].trim()
        : rawFacFirstCol ||
          extractPreferredAreaFromChat(primarySlice) ||
          extractPreferredAreaFromChat(block) ||
          'Nhật Bản');
    const inferredArea =
      formatPublicArea(rawInferredArea) ||
      formatPublicArea(`${rawFacFirstCol} ${primarySlice.slice(0, 400)}`) ||
      stripKyujinPdfNoise(rawInferredArea);
    const caseNo =
      caseNumberHint || extractKyujinCaseNumber(primarySlice, '', sourceTitle) || extractKyujinCaseNumber(block, '', sourceTitle);
    const resolvedCompanyName =
      extractMultiLineCompanyNameFromBlock(primarySlice, cleanedRaw, sourceTitle) ||
      sharedCompanyName;

    const resolvedMinJlpt = jlptM ? jlptM[1].toUpperCase() : '要確認';
    const conds = extractNormalizedKyujinConditions({
      text: block,
      minJlpt: resolvedMinJlpt,
      employmentType,
    });
    const kyujinContentSliceM = block.match(
      /(?:求人内容|募集要項)([\s\S]+?)(?=\n\s*(?:会社概要|企業概要)|$)/
    );
    const descSearchTarget = kyujinContentSliceM ? kyujinContentSliceM[1] : block;
    const jobDescM = descSearchTarget.match(
      /(?:主な仕事内容|仕事内容|業務内容)\s*[：:|｜\s]+([\s\S]{4,600}?)(?=\n\s*(?:求\s*人|求人条件|求人数|性別不問|年齢|日本語レベル|総支給|手取り|締め日|支払日|就業時間|勤務時間|給与|月給|基本給|時給|休日|年間休日|福利厚生|社会保険|加入保険|選考|主な事業内容|会社概要|$))/i
    );
    const extractedDesc = jobDescM ? sanitizeJobDescriptionForCandidate(jobDescM[1]) : '';
    const housingBase = extractHousingDetailFromBlock(block);
    const housingMarked =
      compAndBenefits.rentNote && !housingBase.includes(compAndBenefits.rentNote)
        ? housingBase === '⚠️ 要確認'
          ? `🏠 寮・社宅あり（${compAndBenefits.rentNote}）`
          : housingBase === '❌ 提供無'
          ? housingBase
          : housingBase.includes('（')
          ? housingBase.replace(/）$/, `・${compAndBenefits.rentNote}）`)
          : `${housingBase}（${compAndBenefits.rentNote}）`
        : housingBase;
    const combinedSpecialBenefits = [
      specs.specialBenefits || sharedSpecs.specialBenefits,
      compAndBenefits.extraBenefitsSummary,
    ]
      .filter(Boolean)
      .filter((v, i, arr) => arr.indexOf(v) === i)
      .join(' / ');
    const trialM = block.match(/(?:試用期間|研修期間)[^\n。]{0,36}(?:アルバイト|パート)/);
    const overseasOkM =
      /海外招へい\s*[：:|｜\s]*(?:[〇○☑✓✔●]\s*可|可\s*[〇○☑✓✔●])/.test(block) ||
      (!/海外招へい\s*[：:|｜\s]*(?:[〇○☑✓✔●]\s*不可|不可\s*[〇○☑✓✔●]|不可|NG|×)/.test(block) &&
        /海外招へい\s*[：:|｜\s]*可/.test(block));
    const overseasNgM = /海外招へい\s*[：:|｜\s]*(?:[〇○☑✓✔●]\s*不可|不可\s*[〇○☑✓✔●]|NG|×)/.test(block);
    const overseasRecruitOk = overseasOkM ? '可' : overseasNgM ? '不可' : '';
    const targetVisaM = block.match(/(?:対象ビザ|在留資格|ビザ要件)\s*[：:|｜\s]*([^\n|｜]{2,50})/i);
    const inferredAcceptedVisas = resolveKyujinSlotAcceptedVisas(
      { employmentType, industry },
      {
        employmentType,
        industry,
        jobDescription: extractedDesc,
        requiresTokutei: conds.requiresTokutei,
        requiredConditions: conds.requiredConditions,
        targetVisa: targetVisaM ? stripKyujinPdfNoise(targetVisaM[1]) : '',
      }
    );

    return {
      companyName: resolvedCompanyName,
      sector,
      industry,
      employmentType,
      ...(extractedFacilityName ? { facilityName: extractedFacilityName } : {}),
      jobCode:
        caseNo ||
        generateDeterministicShortJobCode(
          `${resolvedCompanyName}::${inferredArea}::${extractedFacilityName}::${idx}`,
          `${sourceTitle}_${idx}`
        ),
      area: stripKyujinPdfNoise(inferredArea),
      shiftTime: specs.shiftTime || sharedSpecs.shiftTime,
      shiftType: specs.shiftType || sharedSpecs.shiftType,
      holidays: specs.holidays || sharedSpecs.holidays,
      overtimeHours: specs.overtimeHours || sharedSpecs.overtimeHours,
      salary: salaryInfo.salary,
      nightShiftAllowance: compAndBenefits.nightShiftAllowance,
      estimatedNetSalary: specs.estimatedNetSalary || sharedSpecs.estimatedNetSalary,
      annualSalary: specs.annualSalary || sharedSpecs.annualSalary,
      hourlyWage: salaryInfo.hourlyWage,
      commuteAllowance:
        compAndBenefits.commuteAllowance || specs.commuteAllowance || sharedSpecs.commuteAllowance,
      minJlpt: resolvedMinJlpt,
      housingSupport: normalizeHousingDisplay(housingMarked),
      bonus: compAndBenefits.bonus,
      bonusDetail: compAndBenefits.bonusDetail,
      ...(compAndBenefits.salaryRaise ? { salaryRaise: compAndBenefits.salaryRaise } : {}),
      ...(compAndBenefits.movingAllowance ? { movingAllowance: compAndBenefits.movingAllowance } : {}),
      ...(compAndBenefits.mealSupport ? { mealSupport: compAndBenefits.mealSupport } : {}),
      recruitCount: specs.recruitCount || sharedSpecs.recruitCount,
      interviewProcess: specs.interviewProcess || sharedSpecs.interviewProcess,
      specialBenefits: combinedSpecialBenefits,
      experienceRequirement: normalizeKyujinExperienceRequirement('', block),
      jobDescription: sanitizeJobDescriptionForCandidate(extractedDesc),
      targetNationalities: conds.targetNationalities,
      excludedNationalities: conds.excludedNationalities,
      excludedGenders: conds.excludedGenders,
      requiresInJapan: conds.requiresInJapan,
      requiresTokutei: conds.requiresTokutei,
      requiredConditions: conds.requiredConditions,
      ngConditions: conds.ngConditions,
      ...(inferredAcceptedVisas.length > 0 ? { acceptedVisas: inferredAcceptedVisas } : {}),
      ...(trialM ? { trialPeriodNote: trialM[0].trim() } : {}),
      ...(overseasRecruitOk ? { overseasRecruitOk } : {}),
      ...(targetVisaM
        ? { targetVisa: stripKyujinPdfNoise(targetVisaM[1]) }
        : inferredAcceptedVisas.length > 0
        ? { targetVisa: inferredAcceptedVisas.join(' / ') }
        : {}),
    };
  });

  if (baseItems.length >= 2) {
    return baseItems;
  }
  return expandKyujinItemsWithFacilityRows(baseItems, rawText, sourceTitle);
};

export const extractKyujinViaServer = async (
  file: File,
  idToken?: string | null,
  onProgress?: (statusText: string) => void
) => {
  const lower = file.name.toLowerCase();
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };
  if (idToken) {
    headers.Authorization = `Bearer ${idToken}`;
  }

  const callKyujinApi = async (bodyPayload: Record<string, unknown>) => {
    const response = await fetch('/api/gemini/extract-kyujin', {
      method: 'POST',
      headers,
      body: JSON.stringify(bodyPayload),
    });
    const data = await response.json().catch(() => ({}));
    if (!response.ok) {
      const err = new Error(data?.error || `HTTP ${response.status}`) as Error & {
        code?: string;
        status?: number;
      };
      err.code = data?.code;
      err.status = response.status;
      throw err;
    }
    return Array.isArray(data.items) ? data.items : [];
  };

  if (lower.endsWith('.pdf') || file.type === 'application/pdf') {
    if (file.size > 30 * 1024 * 1024) {
      throw new Error(`File PDF "${file.name}" vượt quá giới hạn 30MB.`);
    }

    const pdfResult = await extractPdfWithOcrFallback(file, onProgress, {
      includeVisualImages: true,
    });

    if (pdfResult.mode === 'text') {
      onProgress?.(`Đang phân tích bảng biểu & tiếng Nhật (${pdfResult.numPages} trang)...`);
      const localMultiCaseItems = parseRawKyujinTextFallback(pdfResult.text, file.name);
      try {
        const items = await callKyujinApi({
          rawText: pdfResult.text,
          images: pdfResult.renderedImages.map((img) => ({
            mimeType: img.mimeType,
            base64Data: img.base64Data,
          })),
          fileName: file.name,
        });
        if (items.length > 0) {
          // If local parser detected multi-case pages (e.g. 022-a & 022-b) that AI collapsed into 1 item, prefer/merge multi-case items
          if (localMultiCaseItems.length > items.length && items.length === 1) {
            return localMultiCaseItems.map((locItem, i) => ({
              ...(items[0] || {}),
              ...locItem,
              companyName:
                normalizeKyujinCompanyName(String(items[0]?.companyName || '')) ||
                locItem.companyName,
              jobCode: locItem.jobCode || String(items[i]?.jobCode || ''),
            }));
          }
          const expanded = expandKyujinItemsWithFacilityRows(items, pdfResult.text, file.name);
          const localSeed = localMultiCaseItems[0] as Record<string, unknown> | undefined;
          if (!localSeed) return expanded;
          return expanded.map((it, idx) => {
            const loc = (localMultiCaseItems[idx] || localSeed) as Record<string, unknown>;
            const aiTargets = Array.isArray(it.targetNationalities) ? it.targetNationalities : [];
            const locTargets = Array.isArray(loc.targetNationalities) ? loc.targetNationalities : [];
            const rawCommute = String(it.commuteAllowance || '').trim();
            const isWeakCommute =
              !rawCommute ||
              rawCommute === '上限あり' ||
              /全額支給\s*[・/／\s]*上限あり|上限\s*円$/.test(rawCommute);
            return {
              ...it,
              facilityName: String(it.facilityName || '').trim() || loc.facilityName || '',
              targetNationalities: aiTargets.length > 0 ? aiTargets : locTargets,
              salaryRaise: String(it.salaryRaise || '').trim() || loc.salaryRaise || '',
              nightShiftAllowance:
                String(it.nightShiftAllowance || '').trim() || loc.nightShiftAllowance || '',
              movingAllowance:
                String(it.movingAllowance || '').trim() || loc.movingAllowance || '',
              mealSupport: String(it.mealSupport || '').trim() || loc.mealSupport || '',
              commuteAllowance:
                (!isWeakCommute ? rawCommute : String(loc.commuteAllowance || '').trim()) || '',
              overtimeHours:
                sanitizeOvertimeHoursText(String(it.overtimeHours || '')) ||
                loc.overtimeHours ||
                '',
              bonus:
                it.bonus && it.bonus !== '要確認'
                  ? it.bonus
                  : loc.bonus || it.bonus,
              bonusDetail: String(it.bonusDetail || '').trim() || loc.bonusDetail || '',
            };
          });
        }
      } catch {
        // Fallback to local Japanese Kyujin parser when Gemini key is absent/quota-limited
      }
      return localMultiCaseItems;
    }

    // Scanned PDF -> OCR via Vision AI on rendered page images (same pipeline as dropped/pasted images)
    const rendered = pdfResult.renderedImages;
    if (rendered.length === 0) {
      throw new Error(`Không thể dựng ảnh trang từ file PDF scan "${file.name}".`);
    }

    const batchSize = 4;
    const allItems: Array<Record<string, string>> = [];
    for (let i = 0; i < rendered.length; i += batchSize) {
      const batch = rendered.slice(i, i + batchSize);
      const startPage = batch[0].pageNumber;
      const endPage = batch[batch.length - 1].pageNumber;
      onProgress?.(
        `Đang nhận diện OCR AI trang ${startPage}${endPage > startPage ? `–${endPage}` : ''}/${rendered.length}...`
      );
      const batchItems = await callKyujinApi({
        images: batch.map((img) => ({
          mimeType: img.mimeType,
          base64Data: img.base64Data,
        })),
        fileName: file.name,
      });
      allItems.push(...batchItems);
    }
    return allItems;
  }

  let payload: Record<string, unknown> = { fileName: file.name };

  if (lower.endsWith('.docx')) {
    onProgress?.('Đang trích xuất văn bản Word (.docx)...');
    const rawText = await extractWordTextViaMammoth(file);
    try {
      const items = await callKyujinApi({ rawText, fileName: file.name });
      if (items.length > 0) {
        return expandKyujinItemsWithFacilityRows(items, rawText, file.name);
      }
    } catch {
      // Fallback to local parser for .docx when Gemini key is absent
    }
    return parseRawKyujinTextFallback(rawText, file.name);
  } else if (lower.endsWith('.txt') || lower.endsWith('.csv') || file.type.startsWith('text/')) {
    onProgress?.('Đang đọc dữ liệu văn bản / CSV...');
    const rawText = await file.text();
    try {
      const items = await callKyujinApi({ rawText, fileName: file.name });
      if (items.length > 0) {
        return expandKyujinItemsWithFacilityRows(items, rawText, file.name);
      }
    } catch {
      // Fallback to local parser when Gemini API hits quota
    }
    return parseRawKyujinTextFallback(rawText, file.name);
  } else if (file.type.startsWith('image/') || /\.(png|jpe?g|webp|gif)$/i.test(lower)) {
    onProgress?.('Đang nén & gửi ảnh qua OCR AI...');
    const compressed = await compressImageFileToBase64(file, 1600, 0.78);
    payload = {
      mimeType: compressed.mimeType,
      base64Data: compressed.base64Data,
      fileName: file.name,
    };
  } else {
    if (file.size > 18 * 1024 * 1024) {
      throw new Error(`File "${file.name}" vượt quá 18MB.`);
    }
    const base64Data = await fileToBase64(file);
    const mimeType =
      file.type || (lower.endsWith('.pdf') ? 'application/pdf' : 'image/png');
    payload = { mimeType, base64Data, fileName: file.name };
  }

  return callKyujinApi(payload);
};

export const extractKyujinRawTextViaServer = async (
  rawText: string,
  idToken?: string | null
) => {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };
  if (idToken) {
    headers.Authorization = `Bearer ${idToken}`;
  }

  const response = await fetch('/api/gemini/extract-kyujin', {
    method: 'POST',
    headers,
    body: JSON.stringify({ rawText, fileName: 'PastedKyujinText' }),
  });
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const err = new Error(data?.error || `HTTP ${response.status}`) as Error & {
      code?: string;
      status?: number;
    };
    err.code = data?.code;
    err.status = response.status;
    throw err;
  }
  const items = Array.isArray(data.items) ? data.items : [];
  return expandKyujinItemsWithFacilityRows(items, rawText, 'PastedKyujinText');
};

export interface LocalRirekishoParseResult {
  extracted: Record<string, unknown>;
  filledFieldCount: number;
}

const toAsciiRirekishoDigits = (val = ''): string =>
  String(val || '').replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0));

const convertJapaneseEraToYearText = (raw = ''): string => {
  const s = toAsciiRirekishoDigits(raw).trim();
  const reiwa = s.match(/(?:令和|R)\s*(元|\d{1,2})\s*年?/i);
  if (reiwa) return String(2018 + (reiwa[1] === '元' ? 1 : Number(reiwa[1])));
  const heisei = s.match(/(?:平成|H)\s*(元|\d{1,2})\s*年?/i);
  if (heisei) return String(1988 + (heisei[1] === '元' ? 1 : Number(heisei[1])));
  const showa = s.match(/(?:昭和|S)\s*(元|\d{1,2})\s*年?/i);
  if (showa) return String(1925 + (showa[1] === '元' ? 1 : Number(showa[1])));
  return s;
};

export const normalizeRirekishoHistoryRow = (rawItem: {
  year?: unknown;
  month?: unknown;
  content?: unknown;
}): { year: string; month: string; content: string } | null => {
  let year = toAsciiRirekishoDigits(String(rawItem?.year ?? '')).trim();
  let month = toAsciiRirekishoDigits(String(rawItem?.month ?? '')).trim();
  let content = String(rawItem?.content ?? '')
    .replace(/\s+/g, ' ')
    .trim();

  // Convert Japanese era strings (e.g. 平成28年 / 令和3年4月) in year field
  const yearEraReplaced = year
    .replace(/(?:令和|R)\s*(元|\d{1,2})\s*年?/gi, (_, num) =>
      `${2018 + (num === '元' ? 1 : Number(num))}年`
    )
    .replace(/(?:平成|H)\s*(元|\d{1,2})\s*年?/gi, (_, num) =>
      `${1988 + (num === '元' ? 1 : Number(num))}年`
    )
    .replace(/(?:昭和|S)\s*(元|\d{1,2})\s*年?/gi, (_, num) =>
      `${1925 + (num === '元' ? 1 : Number(num))}年`
    );

  // Split YYYY.MM.DD / YYYY/MM/DD / YYYY年M月D日 / YYYY年M月 / YYYY.MM if mistakenly placed in year
  const fullDateInYear = yearEraReplaced.match(
    /^(\d{4})\s*[.\-\/年]\s*(\d{1,2})\s*月?(?:\s*[.\-\/]\s*\d{1,2}\s*日?)?(?:\s+(.+))?$/
  );
  if (fullDateInYear) {
    year = fullDateInYear[1];
    const mNum = Number(fullDateInYear[2]);
    if (!month && mNum >= 1 && mNum <= 12) {
      month = String(mNum).padStart(2, '0');
    }
    if (!content && fullDateInYear[3]) {
      content = fullDateInYear[3].trim();
    }
  } else {
    const pureYearM = yearEraReplaced.match(/^(\d{4})\s*年?$/);
    if (pureYearM) {
      year = pureYearM[1];
    } else {
      year = convertJapaneseEraToYearText(yearEraReplaced);
    }
  }

  // If year or month is missing, check if content begins with a date or month
  if (content) {
    const normContent = toAsciiRirekishoDigits(content)
      .replace(/(?:令和|R)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
        `${2018 + (num === '元' ? 1 : Number(num))}年`
      )
      .replace(/(?:平成|H)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
        `${1988 + (num === '元' ? 1 : Number(num))}年`
      )
      .replace(/(?:昭和|S)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
        `${1925 + (num === '元' ? 1 : Number(num))}年`
      );

    if (!year || !month) {
      const leadFull = normContent.match(
        /^(\d{4})\s*[.\-\/年]\s*(\d{1,2})\s*月?(?:\s*[.\-\/]\s*\d{1,2}\s*日?)?\s+(.+)$/
      );
      if (leadFull) {
        if (!year) year = leadFull[1];
        const mNum = Number(leadFull[2]);
        if (!month && mNum >= 1 && mNum <= 12) month = String(mNum).padStart(2, '0');
        content = leadFull[3].trim();
      } else if (year && !month) {
        const leadMonth = normContent.match(/^(\d{1,2})\s*月\s+(.+)$/);
        if (leadMonth) {
          const mNum = Number(leadMonth[1]);
          if (mNum >= 1 && mNum <= 12) {
            month = String(mNum).padStart(2, '0');
            content = leadMonth[2].trim();
          }
        }
      }
    }
  }

  month = month.replace(/月/g, '').trim();
  if (/^\d{1,2}$/.test(month)) {
    const mNum = Number(month);
    month = mNum >= 1 && mNum <= 12 ? String(mNum).padStart(2, '0') : '';
  } else {
    month = '';
  }

  if (
    /^(?:以上|西暦|年|月|学\s*歴|職\s*歴|学\s*歴\s*[・･]\s*職\s*歴|免許\s*[・･]\s*資格|資格\s*[・･]\s*免許)$/i.test(
      content
    )
  ) {
    return null;
  }

  if (!year && !month && !content) return null;
  return { year, month, content };
};

export const normalizeRirekishoHistoryRows = (
  rows: unknown
): Array<{ year: string; month: string; content: string }> => {
  if (!Array.isArray(rows)) return [];
  const out: Array<{ year: string; month: string; content: string }> = [];
  const seen = new Set<string>();
  for (const item of rows) {
    const obj = item && typeof item === 'object' ? (item as Record<string, unknown>) : {};
    const norm = normalizeRirekishoHistoryRow(obj);
    if (!norm) continue;
    const sig = `${norm.year}|${norm.month}|${norm.content}`;
    if (seen.has(sig)) continue;
    seen.add(sig);
    out.push(norm);
  }
  return out;
};

const isDateCellToken = (cell: string): boolean => {
  const s = toAsciiRirekishoDigits(cell).trim();
  return (
    /^\d{4}\s*年?$/.test(s) ||
    /^\d{4}\s*[.\-\/年]\s*\d{1,2}(?:\s*[.\-\/月]\s*\d{1,2}\s*日?)?$/.test(s) ||
    /^(?:令和|平成|昭和|R|H|S)\s*(?:元|\d{1,2})\s*年(?:\s*\d{1,2}\s*月?)?$/i.test(s)
  );
};

const parseRirekishoSingleSegment = (
  segment: string
): { year: string; month: string; content: string } | null => {
  const clean = toAsciiRirekishoDigits(segment)
    .replace(/\u3000/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (
    !clean ||
    /^(?:年|月|西暦|学\s*歴|職\s*歴|学歴・職歴|免許[・･]資格|以上)[|\s｜]*$/i.test(clean)
  ) {
    return null;
  }

  const withWesternYears = clean
    .replace(/(?:令和|R)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
      `${2018 + (num === '元' ? 1 : Number(num))}年`
    )
    .replace(/(?:平成|H)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
      `${1988 + (num === '元' ? 1 : Number(num))}年`
    )
    .replace(/(?:昭和|S)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
      `${1925 + (num === '元' ? 1 : Number(num))}年`
    );

  // Format A: "2018 | 09 | 〇〇高等学校 卒業" or "2018年 | 9月 | 〇〇入社"
  const pipe3M = withWesternYears.match(
    /^(?:(\d{4})\s*年?)?\s*[|｜\t]\s*(?:(\d{1,2})\s*月?)?\s*[|｜\t]\s*(.+)$/
  );
  if (pipe3M && pipe3M[3].trim()) {
    return normalizeRirekishoHistoryRow({
      year: pipe3M[1] || '',
      month: pipe3M[2] || '',
      content: pipe3M[3].replace(/[|｜]+/g, ' ').trim(),
    });
  }

  // Format B: "2018.09.01 | 〇〇高等学校 入学" or "2018/09 | 〇〇" or "2018年9月 | 〇〇"
  const pipeFullDateM = withWesternYears.match(
    /^(\d{4})\s*[.\-\/年]\s*(\d{1,2})\s*月?(?:\s*[.\-\/]\s*\d{1,2}\s*日?)?\s*[|｜\t]\s*(.+)$/
  );
  if (pipeFullDateM && pipeFullDateM[3].trim()) {
    return normalizeRirekishoHistoryRow({
      year: pipeFullDateM[1],
      month: pipeFullDateM[2],
      content: pipeFullDateM[3].replace(/[|｜]+/g, ' ').trim(),
    });
  }

  // Format C: "2018 09 | 〇〇高等学校 入学" (year and month in same PDF block before pipe)
  const pipeYearMonthSpaceM = withWesternYears.match(
    /^(\d{4})\s*年?\s+(\d{1,2})\s*月?\s*[|｜\t]\s*(.+)$/
  );
  if (pipeYearMonthSpaceM && pipeYearMonthSpaceM[3].trim()) {
    return normalizeRirekishoHistoryRow({
      year: pipeYearMonthSpaceM[1],
      month: pipeYearMonthSpaceM[2],
      content: pipeYearMonthSpaceM[3].replace(/[|｜]+/g, ' ').trim(),
    });
  }

  // Format D: "2018.09.01 〇〇高等学校 入学" / "2018年9月 〇〇高等学校 卒業" / "2018/09 〇〇入社"
  const inlineFullDateM = withWesternYears.match(
    /^(\d{4})\s*[.\-\/年]\s*(\d{1,2})\s*月?(?:\s*[.\-\/]\s*\d{1,2}\s*日?)?\s+(.+)$/
  );
  if (inlineFullDateM && inlineFullDateM[3].trim()) {
    return normalizeRirekishoHistoryRow({
      year: inlineFullDateM[1],
      month: inlineFullDateM[2],
      content: inlineFullDateM[3].replace(/[|｜]+/g, ' ').trim(),
    });
  }

  // Format E: "2018 09 〇〇高等学校 入学" (pure space-separated 3 columns)
  const space3M = withWesternYears.match(
    /^(\d{4})\s*年?\s+(\d{1,2})\s*月?\s+([^\d\s|｜].+)$/
  );
  if (space3M && space3M[3].trim()) {
    return normalizeRirekishoHistoryRow({
      year: space3M[1],
      month: space3M[2],
      content: space3M[3].replace(/[|｜]+/g, ' ').trim(),
    });
  }

  return null;
};

const parseRirekishoHistoryRowLine = (
  line: string
): Array<{ year: string; month: string; content: string }> => {
  const cells = line
    .split(/\s*[|｜\t]+\s*/)
    .map((c) => c.trim())
    .filter(Boolean);

  if (cells.length >= 4) {
    // Split 2-column Rirekisho lines (left table + right table on same Y line)
    const segments: string[][] = [];
    let current: string[] = [];
    for (const cell of cells) {
      const hasContentAlready = current.some(
        (c) => !isDateCellToken(c) && !/^\d{1,2}\s*月?$/.test(toAsciiRirekishoDigits(c))
      );
      if (hasContentAlready && isDateCellToken(cell)) {
        segments.push(current);
        current = [cell];
      } else {
        current.push(cell);
      }
    }
    if (current.length > 0) segments.push(current);

    if (segments.length > 1) {
      const multiResults: Array<{ year: string; month: string; content: string }> = [];
      for (const seg of segments) {
        const parsed = parseRirekishoSingleSegment(seg.join(' | '));
        if (parsed) multiResults.push(parsed);
      }
      if (multiResults.length > 0) return multiResults;
    }
  }

  const single = parseRirekishoSingleSegment(line);
  return single ? [single] : [];
};

const classifyRirekishoRowSection = (
  content: string,
  activeSection: 'none' | 'edu' | 'work' | 'qual' | 'edu_or_work'
): 'edu' | 'work' | 'qual' | null => {
  const c = String(content || '').trim();
  if (!c) return null;

  const isQualKw =
    /(?:合格|取得|免許|資格|検定|JLPT|JFT|日本語能力試験|特定技能(?:評価)?試験|自動車運転|初任者研修|実務者研修|介護福祉士|N[1-5]\b)/i.test(
      c
    );
  const isEduKw =
    /(?:入学|卒業|中退|修了|在学|高等学校|高校|中学校|中学|小学校|大学|大学院|専門学校|専修学校|学院|日本語学校|短期大学|高専|trường|đại học|cao đẳng)/i.test(
      c
    );
  const isWorkKw =
    /(?:入社|退社|退職|転職|在職|勤務|従事|現在に至る|アルバイト|パート|派遣|正社員|契約社員|技能実習|株式会社|有限会社|合同会社|社会福祉法人|医療法人|特別養護老人ホーム|老人ホーム|デイサービス|工場|病院|ホテル|レストラン|công ty|làm việc)/i.test(
      c
    );

  if (isQualKw && !isEduKw && !isWorkKw) return 'qual';
  if (activeSection === 'qual') return isEduKw ? 'edu' : isWorkKw ? 'work' : 'qual';
  if (activeSection === 'edu') {
    if (isWorkKw && !isEduKw) return 'work';
    return 'edu';
  }
  if (activeSection === 'work') {
    if (isEduKw && !isWorkKw) return 'edu';
    return 'work';
  }
  if (activeSection === 'edu_or_work') {
    if (isQualKw && !isEduKw && !isWorkKw) return 'qual';
    if (isWorkKw && !isEduKw) return 'work';
    if (isEduKw && !isWorkKw) return 'edu';
    return 'edu';
  }
  if (isEduKw) return 'edu';
  if (isWorkKw) return 'work';
  if (isQualKw) return 'qual';
  return null;
};

const normalizeRirekishoDateYmd = (raw = ''): string => {
  let s = toAsciiRirekishoDigits(String(raw || ''))
    .replace(/\u3000/g, ' ')
    .replace(/[（(]\s*満?\s*\d+\s*歳\s*[)）]/g, '')
    .replace(/[｜|]+\s*([年月日])/g, '$1')
    .replace(/([年月日])\s*[｜|]+/g, '$1')
    .replace(/(?:生)\s*$/g, '')
    .trim();
  if (!s) return '';
  s = s
    .replace(/(?:令和|R)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
      `${2018 + (num === '元' ? 1 : Number(num))}年`
    )
    .replace(/(?:平成|H)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
      `${1988 + (num === '元' ? 1 : Number(num))}年`
    )
    .replace(/(?:昭和|S)\s*(元|\d{1,2})\s*年/gi, (_, num) =>
      `${1925 + (num === '元' ? 1 : Number(num))}年`
    );

  const m = s.match(/((?:19|20)\d{2})\s*[年.\-\/\s]\s*(\d{1,2})\s*[月.\-\/\s]\s*(\d{1,2})\s*日?/);
  if (m) {
    const mo = Number(m[2]);
    const dy = Number(m[3]);
    if (mo >= 1 && mo <= 12 && dy >= 1 && dy <= 31) {
      return `${m[1]}-${String(mo).padStart(2, '0')}-${String(dy).padStart(2, '0')}`;
    }
  }
  const dmy = s.match(/(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.]((?:19|20)\d{2})/);
  if (dmy) {
    const p1 = Number(dmy[1]);
    const p2 = Number(dmy[2]);
    if (p2 > 12 && p1 >= 1 && p1 <= 12) {
      return `${dmy[3]}-${String(p1).padStart(2, '0')}-${String(p2).padStart(2, '0')}`;
    }
    if (p2 >= 1 && p2 <= 12 && p1 >= 1 && p1 <= 31) {
      return `${dmy[3]}-${String(p2).padStart(2, '0')}-${String(p1).padStart(2, '0')}`;
    }
  }
  return s;
};

const isRirekishoLabelNoise = (val = ''): boolean => {
  const compact = String(val || '').replace(/[\s　|｜:：()（）\[\]]+/g, '');
  if (!compact) return true;
  return /^(?:ふりがな|フリガナ|ﾌﾘｶﾞﾅ|氏名|お名前|名前|印|写真|証明写真|生年月日|性別|男・女|男女|男\/女|国籍|現住所|住所|連絡先|電話番号|電話|携帯|E-?mail|メール|在留資格|在留期限|在留期間|学歴|職歴|学歴・職歴|免許・資格|資格・免許|志望動機|自己PR|本人希望|本人希望記入欄|年|月|西暦|以上|未記入|未入力|なし|無|同上|-+|—+)$/i.test(
    compact
  );
};

const extractStrictMarkedJlptFromSegment = (segment = ''): string => {
  const s = toAsciiRirekishoDigits(String(segment || '')).trim();
  if (!s) return '';

  // 1. Marked symbol directly before or after N1..N5 (e.g., ■ N3, ●N2, ☑ N3, N3 ✔, N3 ○, (●N3))
  const markBefore = s.match(/[■●☑✔✓◎◉★◆]\s*(N[1-5])\b/i);
  if (markBefore) return markBefore[1].toUpperCase();

  const markAfter = s.match(/\b(N[1-5])\s*(?:[■●☑✔✓◎◉★◆]|[(（]?\s*[○◯✓✔]\s*[)）]?)/i);
  if (markAfter) return markAfter[1].toUpperCase();

  // 2. Explicit pass / qualification wording (e.g., JLPT N3合格, 日本語能力試験 N2 取得)
  const qualPass = s.match(
    /(?:JLPT|日本語能力(?:試験)?)\s*(N[1-5])\s*(?:合格|取得|認定|level)?|\b(N[1-5])\s*(?:合格|取得)\b/i
  );
  if (qualPass) {
    const lvl = (qualPass[1] || qualPass[2] || '').toUpperCase();
    // Ensure it isn't a generic instruction listing multiple levels
    const allLevels = Array.from(new Set((s.match(/\bN[1-5]\b/gi) || []).map((x) => x.toUpperCase())));
    if (lvl && allLevels.length <= 2) return lvl;
  }

  // 3. Single parenthesized/bracketed selection when NOT alongside multiple other levels
  const allLevels = Array.from(new Set((s.match(/\bN[1-5]\b/gi) || []).map((x) => x.toUpperCase())));
  if (allLevels.length === 1) {
    // Reject if preceded by an unchecked box like "□ N1" or "☐ N3"
    if (!/[□☐◇△×]\s*N[1-5]\b/i.test(s)) {
      if (/\b(N[1-5])\b/i.test(s)) return allLevels[0];
    }
  }

  if (/\bJFT(?:\s*-?\s*Basic)?\b/i.test(s) && !/[□☐]\s*JFT/i.test(s)) {
    return 'JFT';
  }
  return '';
};

const extractStrictMarkedGender = (val = ''): string => {
  const s = String(val || '').trim();
  if (!s) return '';
  const markFemale = /[■●☑✔✓◎◉○◯]\s*女(?:性)?\b|\b女(?:性)?\s*[■●☑✔✓◎◉○◯]|[(（]\s*女(?:性)?\s*[)）]/;
  const markMale = /[■●☑✔✓◎◉○◯]\s*男(?:性)?\b|\b男(?:性)?\s*[■●☑✔✓◎◉○◯]|[(（]\s*男(?:性)?\s*[)）]/;
  const hasFemaleMark = markFemale.test(s);
  const hasMaleMark = markMale.test(s);
  if (hasFemaleMark && !hasMaleMark) return '女性';
  if (hasMaleMark && !hasFemaleMark) return '男性';
  // If no combined template ("男・女" / "男/女" / "男女"), allow single standalone male/female
  if (!/男\s*[・･\/|｜\s]\s*女|男女/.test(s)) {
    if (/^女(?:性)?$|\bfemale\b|\bnữ\b/i.test(s)) return '女性';
    if (/^男(?:性)?$|\bmale\b|\bnam\b/i.test(s)) return '男性';
  }
  return '';
};

export const parseStructuredRirekishoFromText = (
  rawText = '',
  person: Partial<Candidate> = {}
): LocalRirekishoParseResult => {
  const base = createInitialRirekishoDraft(person);
  const text = String(rawText || '')
    .replace(/^【PDFテキスト抽出参考データ】\s*/gm, '')
    .trim();
  if (!text) return { extracted: {}, filledFieldCount: 0 };

  const out: Record<string, unknown> = {};
  let count = 0;

  const setIfVal = (key: string, val: string, force = false) => {
    const clean = String(val || '').replace(/\s+/g, ' ').trim();
    if (!clean || isRirekishoLabelNoise(clean)) return;
    if (!out[key] || force) {
      if (!out[key]) count += 1;
      out[key] = clean;
    }
  };

  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  // 1. Key-value table / label scanning across PDF, Excel pipe rows & Word/Text lines
  let activeSection:
    | 'none'
    | 'edu'
    | 'work'
    | 'qual'
    | 'edu_or_work'
    | 'motivation'
    | 'selfPr'
    | 'wishes' = 'none';
  const educationList: Array<{ year: string; month: string; content: string }> = [];
  const workHistoryList: Array<{ year: string; month: string; content: string }> = [];
  const qualificationsList: Array<{ year: string; month: string; content: string }> = [];
  const eduSeen = new Set<string>();
  const workSeen = new Set<string>();
  const qualSeen = new Set<string>();
  const pushUniqueRow = (
    list: Array<{ year: string; month: string; content: string }>,
    seen: Set<string>,
    row: { year: string; month: string; content: string }
  ) => {
    const sig = `${row.year}|${row.month}|${row.content}`;
    if (seen.has(sig)) return;
    seen.add(sig);
    list.push(row);
  };

  const motivationLines: string[] = [];
  const selfPrLines: string[] = [];
  const wishesLines: string[] = [];

  for (let lineIdx = 0; lineIdx < lines.length; lineIdx += 1) {
    const line = lines[lineIdx];
    const cols = line
      .split(/\s*[|｜\t]+\s*/)
      .map((c) => c.trim())
      .filter(Boolean);
    const compactLine = line.replace(/\s+/g, '');
    const firstCol = (cols[0] || '').replace(/[：:]$/, '').trim();

    // Detect table/section headers (including dual-column headers and 年|月|学歴・職歴)
    const hasEduHdr = cols.some((c) => /^(?:【?\s*学\s*歴(?:\s*[（(][^）)]*[）)])?\s*】?)$/i.test(c));
    const hasWorkHdr = cols.some((c) => /^(?:【?\s*職\s*歴(?:\s*[（(][^）)]*[）)])?\s*】?)$/i.test(c));
    const hasEduWorkHdr =
      cols.some((c) => /^学\s*歴\s*[・･]\s*職\s*歴$/i.test(c)) ||
      /^学歴[・･]職歴$/.test(compactLine);
    const hasQualHdr =
      cols.some((c) => /^(?:免許\s*[・･]\s*資格|資格\s*[・･]\s*免許|保有資格)$/i.test(c)) ||
      /^(?:年\|月\|)?(?:免許[・･]資格|資格[・･]免許|保有資格)$/.test(compactLine);

    if (hasEduHdr && !hasWorkHdr && !hasQualHdr) {
      activeSection = 'edu';
      continue;
    }
    if (hasWorkHdr && !hasEduHdr && !hasQualHdr) {
      activeSection = 'work';
      continue;
    }
    if (hasEduWorkHdr && !hasQualHdr) {
      activeSection = 'edu_or_work';
      continue;
    }
    if (hasQualHdr && !hasEduHdr && !hasWorkHdr && !hasEduWorkHdr) {
      activeSection = 'qual';
      continue;
    }
    if ((hasEduHdr || hasEduWorkHdr) && hasQualHdr) {
      activeSection = 'edu_or_work';
      continue;
    }
    if (/^(?:志望動機(?:[・･]特技.*)?|応募動機|志望の動機|志望理由)$/i.test(firstCol || compactLine)) {
      activeSection = 'motivation';
      const inlineRest = cols.slice(1).join(' ').trim();
      if (inlineRest && !isRirekishoLabelNoise(inlineRest)) {
        motivationLines.push(inlineRest);
      }
      continue;
    }
    if (/^(?:自己\s*PR|自己\s*ＰＲ|自己アピール|長所[・･]特技)$/i.test(firstCol || compactLine)) {
      activeSection = 'selfPr';
      const inlineRest = cols.slice(1).join(' ').trim();
      if (inlineRest && !isRirekishoLabelNoise(inlineRest)) {
        selfPrLines.push(inlineRest);
      }
      continue;
    }
    if (/^(?:本人希望(?:記入欄|欄)?|希望欄)$/i.test(firstCol || compactLine)) {
      activeSection = 'wishes';
      const inlineRest = cols.slice(1).join(' ').trim();
      if (inlineRest && !/特に給料・職種・勤務時間/.test(inlineRest) && !isRirekishoLabelNoise(inlineRest)) {
        wishesLines.push(inlineRest);
      }
      continue;
    }

    // Check inline colon header for motivation / selfPr / wishes (e.g., "志望動機：...")
    const sectionColonM = line.match(
      /^(志望動機(?:[・･]特技[^\n：:]*)?|応募動機|志望の動機|志望理由|自己\s*[PRＰＲ]+|自己アピール|本人希望(?:記入欄|欄)?)[：:]\s*(.*)$/i
    );
    if (sectionColonM) {
      const h = sectionColonM[1];
      const v = sectionColonM[2].trim();
      if (/志望|応募/.test(h)) {
        activeSection = 'motivation';
        if (v && !isRirekishoLabelNoise(v)) motivationLines.push(v);
      } else if (/自己/.test(h)) {
        activeSection = 'selfPr';
        if (v && !isRirekishoLabelNoise(v)) selfPrLines.push(v);
      } else {
        activeSection = 'wishes';
        if (v && !isRirekishoLabelNoise(v)) wishesLines.push(v);
      }
      continue;
    }

    // Inline key:value matching on each pair or full line
    const tryLabelValue = (labelRaw: string, valRaw: string, colIndex?: number): boolean => {
      const label = labelRaw.replace(/[：:]/g, '').trim();
      const val = valRaw.trim();
      if (!label || !val) return false;
      const compactLbl = label.replace(/\s+/g, '');

      if (/^(?:ふりがな|フリガナ|ﾌﾘｶﾞﾅ)$/i.test(compactLbl)) {
        // Ignore address furigana lines when already populated
        if (!out.furigana && !isRirekishoLabelNoise(val) && !/〒/.test(val)) {
          setIfVal('furigana', val);
        }
        return true;
      }
      if (/^(?:氏名|お名前|名前|họ(?:và)?tên)$/i.test(compactLbl)) {
        const cleanedName = val
          .replace(/[（(]?\s*印\s*[)）]?/g, '')
          .replace(/男\s*[・･\/]\s*女/g, '')
          .trim();
        if (cleanedName && !isRirekishoLabelNoise(cleanedName)) {
          setIfVal('fullName', cleanedName);
          return true;
        }
        return false;
      }
      if (/^(?:生年月日|ngày\s*sinh)$/i.test(compactLbl)) {
        // Handle Excel split date cells: "生年月日 | 1998 | 年 | 5 | 月 | 12 | 日生"
        const combinedDobCols =
          colIndex !== undefined ? cols.slice(colIndex + 1, colIndex + 8).join(' ') : val;
        const ymd = normalizeRirekishoDateYmd(combinedDobCols) || normalizeRirekishoDateYmd(val);
        if (ymd) setIfVal('birthDate', ymd);
        return Boolean(ymd);
      }
      if (/^(?:性別|giới\s*tính)$/i.test(compactLbl)) {
        const g = extractStrictMarkedGender(val);
        if (g) {
          setIfVal('gender', g);
          return true;
        }
        return false;
      }
      if (/^(?:国籍|quốc\s*tịch)$/i.test(compactLbl)) {
        const cleanedNat = val.replace(/\s*(?:在留資格|ビザ).*$/i, '').trim();
        setIfVal('nationality', cleanedNat);
        return true;
      }
      if (/^(?:郵便番号|〒)$/i.test(compactLbl)) {
        const pm = val.match(/(\d{3}-?\d{4})/);
        if (pm) {
          setIfVal('postalCode', pm[1]);
          const restAddr = val.replace(pm[0], '').replace(/^〒\s*/, '').trim();
          if (restAddr && !isRirekishoLabelNoise(restAddr)) setIfVal('address', restAddr);
        }
        return true;
      }
      if (/^(?:現住所|住所|địa\s*chỉ)$/i.test(compactLbl)) {
        if (/^(?:同上|ふりがな|フリガナ)$/i.test(val)) return true;
        const pm = val.match(/〒?\s*(\d{3}-?\d{4})/);
        if (pm) setIfVal('postalCode', pm[1]);
        let addrPart = val.replace(/〒?\s*\d{3}-?\d{4}\s*/, '').trim();
        if (!addrPart && lineIdx + 1 < lines.length) {
          const nextL = lines[lineIdx + 1].replace(/[|｜]+/g, ' ').trim();
          if (
            nextL &&
            !isRirekishoLabelNoise(nextL) &&
            !/(?:電話|メール|連絡先|在留|学歴|職歴)/.test(nextL)
          ) {
            addrPart = nextL.replace(/〒?\s*\d{3}-?\d{4}\s*/, '').trim();
          }
        }
        if (addrPart && !isRirekishoLabelNoise(addrPart)) {
          setIfVal('address', addrPart);
        }
        return true;
      }
      if (/^(?:電話番号|電話|携帯(?:電話)?|TEL|SĐT|SDT|連絡先TEL)$/i.test(compactLbl)) {
        const phoneAscii = toAsciiRirekishoDigits(val).replace(/[ー―‐]/g, '-');
        const pm = phoneAscii.match(/(0[789]0[-\s]?\d{4}[-\s]?\d{4}|0\d{1,3}[-\s]?\d{2,4}[-\s]?\d{4})/);
        setIfVal('phone', pm ? pm[1].replace(/\s+/g, '-') : phoneAscii);
        return true;
      }
      if (/^(?:メールアドレス|メール|E-?mail)$/i.test(compactLbl)) {
        const em = val.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/);
        setIfVal('email', em ? em[0] : val);
        return true;
      }
      if (/^(?:現在の)?(?:在留資格|ビザ(?:の種類)?|visa)$/i.test(compactLbl)) {
        const cleanVisa = val.replace(/\s*(?:在留期限|満了日).*$/i, '').trim();
        const normVisa = normalizeCandidateVisaStatus(cleanVisa);
        if (normVisa) {
          setIfVal('visaType', normVisa);
        } else if (cleanVisa) {
          setIfVal('visaType', cleanVisa);
        }
        return true;
      }
      if (/^(?:在留期限|在留期間満了日|在留期間|満了日|hạn\s*visa)$/i.test(compactLbl)) {
        const combinedExpCols =
          colIndex !== undefined ? cols.slice(colIndex + 1, colIndex + 6).join(' ') : val;
        const cleanExp = normalizeRirekishoDateYmd(combinedExpCols) || normalizeRirekishoDateYmd(val);
        if (cleanExp) setIfVal('visaExpiry', cleanExp);
        return Boolean(cleanExp);
      }
      if (/^(?:母国語|ngôn\s*ngữ\s*mẹ\s*đẻ)$/i.test(compactLbl)) {
        setIfVal('nativeLanguage', val);
        return true;
      }
      if (/^(?:使用可能言語|語学|日本語(?:レベル|能力)?|JLPT)$/i.test(compactLbl)) {
        const joinedTail =
          colIndex !== undefined ? cols.slice(colIndex + 1).join(' ') : val;
        const strictLvl = extractStrictMarkedJlptFromSegment(joinedTail) || extractStrictMarkedJlptFromSegment(val);
        if (strictLvl) {
          setIfVal('jlpt', strictLvl);
          setIfVal('spokenLanguages', strictLvl === 'JFT' ? '日本語（JFT）' : `日本語（${strictLvl}）`);
        } else if (!/(?:N[1-5].*N[1-5])|(?:^[□☐]\s*N[1-5])/.test(joinedTail)) {
          setIfVal('spokenLanguages', val);
        }
        return true;
      }
      if (/^(?:日本語能力.*話す|話す|CA評価.*話す)$/i.test(compactLbl)) {
        setIfVal('speakingLevel', val);
        return true;
      }
      if (/^(?:日本語能力.*聞く|聞く|CA評価.*聞く)$/i.test(compactLbl)) {
        setIfVal('listeningLevel', val);
        return true;
      }
      if (/^(?:志望動機|応募動機)$/i.test(compactLbl)) {
        setIfVal('motivation', val);
        return true;
      }
      if (/^(?:自己PR|自己ＰＲ)$/i.test(compactLbl)) {
        setIfVal('selfPr', val);
        return true;
      }
      if (/^(?:本人希望(?:記入欄|欄)?|希望欄)$/i.test(compactLbl)) {
        if (!/特に給料・職種・勤務時間/.test(val)) setIfVal('wishes', val);
        return true;
      }
      if (/^(?:アレルギー)$/i.test(compactLbl)) {
        setIfVal('allergies', val);
        return true;
      }
      if (/^(?:扶養家族数.*)$/i.test(compactLbl)) {
        setIfVal('dependentsCount', val);
        return true;
      }
      if (/^(?:配偶者)$/i.test(compactLbl)) {
        setIfVal('hasSpouse', val);
        return true;
      }
      if (/^(?:配偶者の扶養義務)$/i.test(compactLbl)) {
        setIfVal('spouseSupportObligation', val);
        return true;
      }
      return false;
    };

    // Detect standalone 氏名 / フリガナ label lines whose value is on the following line
    if (/^(?:氏\s*名|お名前)$/.test(compactLine) && lineIdx + 1 < lines.length && !out.fullName) {
      for (let look = 1; look <= 2 && lineIdx + look < lines.length; look += 1) {
        const candidateNext = lines[lineIdx + look]
          .replace(/[|｜]+/g, ' ')
          .replace(/[（(]?\s*印\s*[)）]?/g, '')
          .trim();
        if (!candidateNext || isRirekishoLabelNoise(candidateNext)) continue;
        if (!/^(?:ふりがな|フリガナ|生年月日|性別|男|女)/.test(candidateNext)) {
          setIfVal('fullName', candidateNext);
          break;
        }
      }
    }
    if (/^(?:ふりがな|フリガナ|ﾌﾘｶﾞﾅ)$/.test(compactLine) && lineIdx + 1 < lines.length && !out.furigana) {
      const nextFuri = lines[lineIdx + 1].replace(/[|｜]+/g, ' ').trim();
      if (nextFuri && !isRirekishoLabelNoise(nextFuri) && /^[\u3040-\u30FF\s　ー・]+$/.test(nextFuri)) {
        setIfVal('furigana', nextFuri);
      }
    }

    // Check any standalone marked gender on a row (e.g., "1998年5月12日生 | ● 男 | 女")
    if (!out.gender && /[男|女]/.test(line)) {
      const strictG = extractStrictMarkedGender(line);
      if (strictG) setIfVal('gender', strictG);
    }

    // Check inline "...日生" DOB anywhere on line
    if (!out.birthDate && /\d{2,4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日\s*生/.test(toAsciiRirekishoDigits(line).replace(/[|｜]+/g, ''))) {
      const collapsed = toAsciiRirekishoDigits(line).replace(/[|｜]+/g, '');
      const dobSeiM = collapsed.match(
        /((?:(?:19|20)\d{2}|(?:平成|昭和|令和|H|S|R)\s*(?:元|\d{1,2}))\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日)\s*生/i
      );
      if (dobSeiM) {
        const ymd = normalizeRirekishoDateYmd(dobSeiM[1]);
        if (ymd) setIfVal('birthDate', ymd);
      }
    }

    if (cols.length >= 2) {
      let matchedPair = false;
      for (let i = 0; i < cols.length - 1; i += 1) {
        if (tryLabelValue(cols[i], cols[i + 1], i)) {
          matchedPair = true;
        }
      }
      if (matchedPair) {
        // Exit multi-line text section when structured profile fields appear
        if (activeSection === 'motivation' || activeSection === 'selfPr' || activeSection === 'wishes') {
          activeSection = 'none';
        }
        continue;
      }
    }

    const colonM = line.match(/^([^：:]{2,24})[：:]\s*(.+)$/);
    if (colonM && tryLabelValue(colonM[1].trim(), colonM[2].trim())) {
      if (activeSection === 'motivation' || activeSection === 'selfPr' || activeSection === 'wishes') {
        activeSection = 'none';
      }
      continue;
    }

    // 3-column table rows collection
    const parsedRows = parseRirekishoHistoryRowLine(line);
    if (parsedRows.length > 0) {
      let consumedAny = false;
      for (const parsedRow of parsedRows) {
        const target = classifyRirekishoRowSection(
          parsedRow.content,
          activeSection === 'edu' ||
            activeSection === 'work' ||
            activeSection === 'qual' ||
            activeSection === 'edu_or_work'
            ? activeSection
            : 'none'
        );
        if (target === 'edu') {
          pushUniqueRow(educationList, eduSeen, parsedRow);
          consumedAny = true;
        } else if (target === 'work') {
          pushUniqueRow(workHistoryList, workSeen, parsedRow);
          consumedAny = true;
        } else if (target === 'qual') {
          pushUniqueRow(qualificationsList, qualSeen, parsedRow);
          consumedAny = true;
        }
      }
      if (consumedAny) continue;
    }

    // Non-dated qualification rows inside activeSection === 'qual' (e.g. "JLPT N3合格", "普通自動車運転免許")
    if (activeSection === 'qual') {
      const cleanQualContent = line.replace(/[|｜]+/g, ' ').replace(/\s+/g, ' ').trim();
      if (
        cleanQualContent.length >= 2 &&
        !/^(?:年\s*月\s*内容|免許\s*[・･]\s*資格|資格\s*[・･]\s*免許|特になし|なし|以上)$/i.test(
          cleanQualContent
        )
      ) {
        pushUniqueRow(qualificationsList, qualSeen, {
          year: '',
          month: '',
          content: cleanQualContent,
        });
        continue;
      }
    }

    if (activeSection === 'motivation' && line.length >= 4) {
      if (!/^(?:※|志望の動機、特技|本人希望)/.test(line)) {
        motivationLines.push(line.replace(/[|｜]+/g, ' '));
      }
    } else if (activeSection === 'selfPr' && line.length >= 4) {
      if (!/^(?:※|自己アピール|本人希望)/.test(line)) {
        selfPrLines.push(line.replace(/[|｜]+/g, ' '));
      }
    } else if (activeSection === 'wishes' && line.length >= 4) {
      if (!/^(?:※|（特に給料・職種・勤務時間)/.test(line)) {
        wishesLines.push(line.replace(/[|｜]+/g, ' '));
      }
    }
  }

  // Regex safety nets for unstructured text
  const asciiText = toAsciiRirekishoDigits(text).replace(/[ー―‐]/g, '-');
  const phoneM = asciiText.match(/(0[789]0[-\s]?\d{4}[-\s]?\d{4})/) || asciiText.match(/(0\d{1,3}-\d{2,4}-\d{4})/);
  if (phoneM) setIfVal('phone', phoneM[1].replace(/\s+/g, '-'));
  const emailM = text.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/);
  if (emailM) setIfVal('email', emailM[0]);
  const postalM = asciiText.match(/〒\s*(\d{3}-\d{4})/);
  if (postalM) setIfVal('postalCode', postalM[1]);

  if (!out.address) {
    const addrWithZipM = text.match(/(?:現住所|住所)?[：:\s|｜]*〒\s*(\d{3}-\d{4})\s*([^\n|｜]{4,80})/);
    if (addrWithZipM) {
      setIfVal('postalCode', addrWithZipM[1]);
      if (!isRirekishoLabelNoise(addrWithZipM[2])) {
        setIfVal('address', addrWithZipM[2].trim());
      }
    }
  }

  if (!out.birthDate) {
    const collapsedAll = toAsciiRirekishoDigits(text).replace(/[|｜]+/g, ' ');
    const dobM =
      collapsedAll.match(
        /((?:(?:19|20)\d{2}|(?:平成|昭和|令和|H|S|R)\s*(?:元|\d{1,2}))\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日)\s*生/i
      ) ||
      collapsedAll.match(
        /(?:生年月日\s*[：:\s]*)((?:19\d{2}|20[0-2]\d)\s*[年.\-\/]\s*\d{1,2}\s*[月.\-\/]\s*\d{1,2}\s*日?)/
      );
    if (dobM) {
      const ymd = normalizeRirekishoDateYmd(dobM[1]);
      if (ymd) setIfVal('birthDate', ymd);
    }
  }

  if (!out.motivation && motivationLines.length > 0) setIfVal('motivation', motivationLines.join('\n'));
  if (!out.selfPr && selfPrLines.length > 0) setIfVal('selfPr', selfPrLines.join('\n'));
  if (!out.wishes && wishesLines.length > 0) setIfVal('wishes', wishesLines.join('\n'));

  if (educationList.length === 0) {
    for (const l of lines) {
      if (/大学|高校|高等学校|専門学校|日本語学校|trường|tốt nghiệp/i.test(l)) {
        const rows = parseRirekishoHistoryRowLine(l);
        if (rows.length > 0) {
          rows.forEach((r) => pushUniqueRow(educationList, eduSeen, r));
        } else {
          pushUniqueRow(educationList, eduSeen, {
            year: '',
            month: '',
            content: l.replace(/[|｜]+/g, ' '),
          });
        }
        if (educationList.length >= 6) break;
      }
    }
  }
  if (workHistoryList.length === 0) {
    for (const l of lines) {
      if (/入社|退社|退職|勤務|介護|レストラン|アルバイト|株式会社|有限会社|特定技能|技能実習|công ty|làm việc/i.test(l)) {
        const rows = parseRirekishoHistoryRowLine(l);
        if (rows.length > 0) {
          rows.forEach((r) => pushUniqueRow(workHistoryList, workSeen, r));
        } else {
          pushUniqueRow(workHistoryList, workSeen, {
            year: '',
            month: '',
            content: l.replace(/[|｜]+/g, ' '),
          });
        }
        if (workHistoryList.length >= 8) break;
      }
    }
  }

  const normEdu = normalizeRirekishoHistoryRows(educationList);
  const normWork = normalizeRirekishoHistoryRows(workHistoryList);
  const normQual = normalizeRirekishoHistoryRows(qualificationsList);

  if (normEdu.length > 0) {
    out.educationList = normEdu;
    count += normEdu.length;
  }
  if (normWork.length > 0) {
    out.workHistoryList = normWork;
    count += normWork.length;
  }
  if (normQual.length > 0) {
    out.qualificationsList = normQual;
    count += normQual.length;
  }

  // Rule 3 enhancement: detect 技人国 / 介護（介護福祉士） / 特定技能 without overwriting Gijinkoku or Kaigo Visa with Tokutei
  const workTextAll = normWork.map((w) => w.content).join('\n');
  const fullNormalizedRirekishoText = `${String(out.visaType || '')}\n${workTextAll}\n${text}`;
  if (/技術[・･\s]*人文|国際業務|技人国/.test(fullNormalizedRirekishoText)) {
    const curVisa = String(out.visaType || '').trim();
    if (!curVisa || /技術[・･\s]*人文|技人国|特定技能|留学/.test(curVisa)) {
      if (/技術[・･\s]*人文|技人国/.test(`${curVisa} ${workTextAll} ${text}`)) {
        setIfVal('visaType', '技術・人文知識・国際業務（技人国）', true);
      }
    }
  } else if (/在留資格\s*[：:\s]*介護|ビザ\s*[：:\s]*介護|介護（介護福祉士）/.test(fullNormalizedRirekishoText)) {
    const curVisa = String(out.visaType || '').trim();
    if (!curVisa || !/特定技能/.test(curVisa)) {
      setIfVal('visaType', '介護（介護福祉士）', true);
    }
  } else if (/特定技能/.test(workTextAll)) {
    const curVisa = String(out.visaType || '').trim();
    if (!curVisa || /特定技能|技能実習/.test(curVisa)) {
      const targetTokutei = /特定技能\s*2\s*号/.test(workTextAll) ? '特定技能2号' : '特定技能1号';
      setIfVal('visaType', targetTokutei, true);
    }
  }
  if (
    textMentionsKaigoFukushishiLicense(
      `${normQual.map((q) => q.content).join('\n')}\n${text}`
    ) &&
    !normQual.some((q) => textMentionsKaigoFukushishiLicense(q.content))
  ) {
    const augmentedQual = [{ year: '', month: '', content: '介護福祉士' }, ...normQual];
    out.qualificationsList = augmentedQual;
    count += 1;
  }

  // Rule 5 strict JLPT / Japanese level check across lines & 免許・資格 (NEVER match unmarked N1 N2 N3 N4 N5 lists)
  if (!out.jlpt) {
    let detectedJlpt = '';
    // Check 免許・資格 rows first (e.g. "JLPT N3合格", "日本語能力試験 N2 合格")
    for (const q of normQual) {
      const hit = extractStrictMarkedJlptFromSegment(q.content);
      if (hit) {
        detectedJlpt = hit;
        break;
      }
    }
    // Check lines that have explicit checkmarks (■, ●, ☑, ✔, ✓, ◎) next to N1..N5
    if (!detectedJlpt) {
      for (const l of lines) {
        if (/[■●☑✔✓◎◉★◆]/.test(l)) {
          const hit = extractStrictMarkedJlptFromSegment(l);
          if (hit) {
            detectedJlpt = hit;
            break;
          }
        }
      }
    }
    if (detectedJlpt) {
      setIfVal('jlpt', detectedJlpt);
      setIfVal(
        'spokenLanguages',
        detectedJlpt === 'JFT' ? '日本語（JFT）' : `日本語（${detectedJlpt}）`,
        true
      );
    }
  }

  if (!out.phone && base.phone) out.phone = base.phone;
  if (!out.email && base.email) out.email = base.email;

  return { extracted: out, filledFieldCount: count };
};

export const looksLikeStructuredRirekishoText = (rawText = ''): boolean => {
  const s = String(rawText || '');
  if (!s.trim()) return false;
  if (/履歴書|りれきしょ|【シート:/i.test(s)) return true;
  const labelMarkers = [
    /氏\s*名/,
    /ふりがな|フリガナ/,
    /生年月日/,
    /現住所/,
    /在留資格/,
    /在留期限|在留期間満了日/,
    /学\s*歴/,
    /職\s*歴/,
    /免許\s*[・･]\s*資格|資格\s*[・･]\s*免許/,
    /志望動機/,
    /自己\s*PR|自己\s*ＰＲ/,
    /本人希望/,
  ];
  const matched = labelMarkers.filter((rx) => rx.test(s)).length;
  return matched >= 2;
};

export const extractRirekishoCandidatePatchFromText = (
  rawText = '',
  person: Partial<Candidate> = {},
  uiLang: 'jp' | 'vi' = 'jp'
): { isStructuredRirekisho: boolean; updates: Partial<Candidate> & { memoLine?: string } } => {
  const isStructured = looksLikeStructuredRirekishoText(rawText);
  if (!isStructured) {
    return { isStructuredRirekisho: false, updates: {} };
  }
  const { extracted, filledFieldCount } = parseStructuredRirekishoFromText(rawText, person);
  if (filledFieldCount === 0) {
    return { isStructuredRirekisho: false, updates: {} };
  }

  const updates: Partial<Candidate> & { memoLine?: string } = {};
  if (typeof extracted.fullName === 'string' && extracted.fullName.trim()) {
    updates.name = extracted.fullName.trim();
  }
  if (typeof extracted.furigana === 'string' && extracted.furigana.trim()) {
    updates.furigana = extracted.furigana.trim();
  }
  if (typeof extracted.birthDate === 'string' && extracted.birthDate.trim()) {
    updates.birthDate = extracted.birthDate.trim();
    const ageVal = calcJapaneseAgeFromBirthDate(updates.birthDate);
    if (ageVal) updates.age = ageVal;
  }
  if (typeof extracted.gender === 'string' && extracted.gender.trim()) {
    updates.gender = extracted.gender.trim();
  }
  if (typeof extracted.nationality === 'string' && extracted.nationality.trim()) {
    const normNat = normalizeCandidateNationality(extracted.nationality);
    if (normNat && normNat !== '国籍不明') updates.nationality = normNat;
  }
  if (typeof extracted.postalCode === 'string' && extracted.postalCode.trim()) {
    updates.postalCode = extracted.postalCode.trim();
  }
  if (typeof extracted.address === 'string' && extracted.address.trim()) {
    updates.address = extracted.address.trim();
  }
  if (typeof extracted.phone === 'string' && extracted.phone.trim()) {
    updates.phone = extracted.phone.trim();
  }
  if (typeof extracted.email === 'string' && extracted.email.trim()) {
    updates.email = extracted.email.trim();
  }
  if (typeof extracted.visaType === 'string' && extracted.visaType.trim()) {
    updates.visaStatus = normalizeCandidateVisaStatus(extracted.visaType.trim());
  }
  if (typeof extracted.visaExpiry === 'string' && extracted.visaExpiry.trim()) {
    updates.visaExpiry = extracted.visaExpiry.trim();
  }
  if (typeof extracted.jlpt === 'string' && extracted.jlpt.trim()) {
    updates.jlpt = extracted.jlpt.trim();
  }

  const quals = Array.isArray(extracted.qualificationsList)
    ? (extracted.qualificationsList as Array<{ year: string; month: string; content: string }>)
    : [];
  if (quals.length > 0) {
    updates.passedExam = quals.map((q) => q.content).filter(Boolean).join('・');
  } else if (textMentionsKaigoFukushishiLicense(rawText)) {
    updates.passedExam = '介護福祉士';
  }

  const works = Array.isArray(extracted.workHistoryList)
    ? (extracted.workHistoryList as Array<{ year: string; month: string; content: string }>)
    : [];
  if (works.length > 0) {
    updates.japanExperience = works
      .map((w) => [w.year ? `${w.year}${w.month ? `/${w.month}` : ''}` : '', w.content].filter(Boolean).join(' '))
      .join('／');
  }

  const wishOrMot = [extracted.wishes, extracted.motivation]
    .filter((v): v is string => typeof v === 'string' && v.trim().length > 0)
    .join(' / ');
  if (wishOrMot) {
    updates.conversionGoal = wishOrMot;
  }

  const rawReasonSource = String((extracted as Record<string, unknown>).jobChangeReason || extracted.motivation || '').trim();
  if (rawReasonSource) {
    const inferredReason = normalizeJobChangeReason(rawReasonSource);
    if (
      (extracted as Record<string, unknown>).jobChangeReason ||
      inferredReason !== rawReasonSource
    ) {
      updates.jobChangeReason = inferredReason;
    }
  }

  const todayIso = new Date(Date.now() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10);
  const bullets = [
    updates.name ? (uiLang === 'jp' ? `• 候補者名: ${updates.name}` : `• Ứng viên: ${updates.name}`) : '',
    updates.visaStatus || updates.jlpt
      ? (uiLang === 'jp'
          ? `• ビザ・日本語: ${[updates.visaStatus, updates.jlpt].filter(Boolean).join(' · ')}`
          : `• Visa / Tiếng Nhật: ${[updates.visaStatus, updates.jlpt].filter(Boolean).join(' · ')}`)
      : '',
    updates.passedExam
      ? (uiLang === 'jp' ? `• 免許・資格: ${updates.passedExam}` : `• Chứng chỉ: ${updates.passedExam}`)
      : '',
    updates.address
      ? (uiLang === 'jp' ? `• 現住所: ${updates.address}` : `• Địa chỉ: ${updates.address}`)
      : '',
  ].filter(Boolean);

  updates.memoLine =
    bullets.length > 0
      ? `【履歴書読込 ${todayIso}】\n${bullets.join('\n')}`
      : `【履歴書読込 ${todayIso}】`;
  updates.negotiationLog = `[${todayIso} ${uiLang === 'jp' ? '履歴書原文' : 'Nguyên văn Rirekisho'}]\n${rawText.trim()}`;

  return { isStructuredRirekisho: true, updates };
};

export const buildRirekishoFallbackFromText = (
  rawText = '',
  person: Partial<Candidate> = {}
): Partial<RirekishoDraft> & Record<string, unknown> => {
  const base = createInitialRirekishoDraft(person);
  const { extracted } = parseStructuredRirekishoFromText(rawText, person);

  return {
    ...base,
    ...extracted,
    fullName: (extracted.fullName as string) || base.fullName,
    furigana: (extracted.furigana as string) || base.furigana,
    phone: (extracted.phone as string) || base.phone,
    email: (extracted.email as string) || base.email,
    postalCode: (extracted.postalCode as string) || base.postalCode,
    address: (extracted.address as string) || base.address,
    birthDate: (extracted.birthDate as string) || base.birthDate,
    gender: (extracted.gender as string) || base.gender,
    nationality: (extracted.nationality as string) || base.nationality,
    visaStatus: (extracted.visaType as string) || base.visaStatus,
    visaExpiry: (extracted.visaExpiry as string) || base.visaExpiry,
    availableLanguages: (extracted.spokenLanguages as string) || base.availableLanguages,
    educationRows: Array.isArray(extracted.educationList)
      ? (extracted.educationList as RirekishoDraft['educationRows'])
      : base.educationRows,
    workRows: Array.isArray(extracted.workHistoryList)
      ? (extracted.workHistoryList as RirekishoDraft['workRows'])
      : base.workRows,
    licenseRows: Array.isArray(extracted.qualificationsList)
      ? (extracted.qualificationsList as RirekishoDraft['licenseRows'])
      : base.licenseRows,
  };
};

export const extractRirekishoViaServer = async (
  parts: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }>,
  idToken?: string | null
) => {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };
  if (idToken) {
    headers.Authorization = `Bearer ${idToken}`;
  }

  const response = await fetch('/api/gemini/extract-rirekisho', {
    method: 'POST',
    headers,
    body: JSON.stringify({ parts }),
  });
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const err = new Error(data?.error || `HTTP ${response.status}`) as Error & {
      code?: string;
      status?: number;
    };
    err.code = data?.code;
    err.status = response.status;
    throw err;
  }
  return data.extracted || {};
};

const normalizeExtractedDateYmd = (raw = ''): string => {
  const s = String(raw || '').trim();
  if (!s) return '';
  const ymd = s.match(/^(\d{4})[年\/\-\.](\d{1,2})[月\/\-\.](\d{1,2})日?$/);
  if (ymd) {
    return `${ymd[1]}-${ymd[2].padStart(2, '0')}-${ymd[3].padStart(2, '0')}`;
  }
  const dmy = s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
  if (dmy) {
    const p1 = Number(dmy[1]);
    const p2 = Number(dmy[2]);
    // Assume DD/MM/YYYY unless second segment > 12 (MM/DD/YYYY)
    if (p2 > 12 && p1 <= 12) {
      return `${dmy[3]}-${String(p1).padStart(2, '0')}-${String(p2).padStart(2, '0')}`;
    }
    return `${dmy[3]}-${String(p2).padStart(2, '0')}-${String(p1).padStart(2, '0')}`;
  }
  return s;
};

export interface ServerCandidateExtractionResponse extends Partial<Candidate> {
  fullName?: string;
  japaneseLevel?: string;
  desiredField?: string;
  visaType?: string;
  certifications?: string;
  goal?: string;
  rawLog?: string;
  fbUrl?: string;
}

const normalizeCandidateJlptValue = (rawVal?: string): string => {
  const s = String(rawVal || '')
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/[Ａ-Ｚａ-ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .trim();
  if (!s || isPlaceholderExtractionVal(s)) return '';
  if (/JFT/i.test(s)) return 'JFT';
  const nMatch = s.match(/(?:JLPT|NAT(?:-?TEST)?|日本語(?:能力試験)?|N[1-5]相当|N[1-5]程度)?\s*(N[1-5])\b/i) || s.match(/\b(N[1-5])(?:相当|程度|レベル|合格|以上)?/i);
  if (nMatch) return nMatch[1].toUpperCase();
  if (/初級|sơ\s*cấp/i.test(s)) return '初級';
  if (/日常会話|giao\s*tiếp/i.test(s)) return '日常会話';
  if (/不問/.test(s)) return '不問';
  return s;
};

const normalizeSocialUrl = (raw = ''): string => {
  const s = String(raw || '').trim().replace(/[.,;!?]+$/, '');
  if (!s) return '';
  if (/^https?:\/\//i.test(s)) return s;
  if (/(?:facebook\.com|fb\.com|m\.me|messenger\.com)\//i.test(s)) return `https://${s}`;
  return s;
};

export const extractCandidateViaServer = async (
  payload: {
    text?: string;
    parts?: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }>;
  },
  idToken?: string | null
): Promise<Partial<Candidate>> => {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };
  if (idToken) {
    headers.Authorization = `Bearer ${idToken}`;
  }

  const response = await fetch('/api/gemini/extract-candidate', {
    method: 'POST',
    headers,
    body: JSON.stringify(payload),
  });
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const err = new Error(data?.error || `HTTP ${response.status}`) as Error & {
      code?: string;
      status?: number;
    };
    err.code = data?.code;
    err.status = response.status;
    throw err;
  }
  const rawCand = (data.candidate || {}) as ServerCandidateExtractionResponse;
  const rawArea = String(rawCand.desiredArea || '')
    .replace(/都内/g, '東京都')
    .replace(/^関東$/g, '関東エリア')
    .trim();
  const normNat = rawCand.nationality ? normalizeCandidateNationality(rawCand.nationality) : '';

  return {
    ...rawCand,
    name: String(rawCand.fullName || rawCand.name || '').trim(),
    fbName: String(rawCand.fbName || '').trim(),
    fbProfileUrl: normalizeSocialUrl(String(rawCand.fbProfileUrl || rawCand.fbUrl || '').trim()),
    channel: (String(rawCand.channel || '').trim() as Candidate['channel']) || undefined,
    nationality: normNat && normNat !== '国籍不明' ? normNat : '',
    jlpt: normalizeCandidateJlptValue(rawCand.japaneseLevel || rawCand.jlpt) || '',
    desiredIndustry: String(rawCand.desiredField || rawCand.desiredIndustry || '').trim(),
    desiredArea: rawArea,
    visaStatus: normalizeCandidateVisaStatus(String(rawCand.visaType || rawCand.visaStatus || '').trim()),
    visaExpiry: rawCand.visaExpiry ? normalizeExtractedDateYmd(rawCand.visaExpiry) : '',
    birthDate: rawCand.birthDate ? normalizeExtractedDateYmd(rawCand.birthDate) : '',
    passedExam: String(rawCand.certifications || rawCand.passedExam || '').trim(),
    jobChangeReason: normalizeJobChangeReason(
      String((rawCand as Record<string, unknown>).jobChangeReason || '').trim()
    ),
    conversionGoal: String(rawCand.goal || rawCand.conversionGoal || '').trim(),
    negotiationLog: String(rawCand.rawLog || rawCand.negotiationLog || '').trim(),
  };
};

export interface ExtractedResidenceCardAndDesignation {
  fullName: string;
  gender: string;
  birthDate: string;
  nationality: string;
  residenceCardNumber: string;
  address: string;
  postalCode: string;
  visaExpiry: string;
  visaStatus: string;
  previousCompany: string;
  industry: string;
  jobCategory: string;
}

export const extractResidenceCardAndDesignationViaServer = async (
  files: File[],
  getIdToken?: () => Promise<string | null>,
  lang: 'vi' | 'jp' = 'vi'
): Promise<ExtractedResidenceCardAndDesignation> => {
  const fileList = (files || []).filter(Boolean);
  if (fileList.length === 0) {
    throw new Error(
      lang === 'jp'
        ? '在留カード・指定書の画像（JPG/PNG）またはPDFを選択してください。'
        : 'Vui lòng chọn ít nhất 1 ảnh (JPG/PNG) hoặc PDF của Thẻ ngoại kiều / 指定書.'
    );
  }

  const parts: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }> = [];
  for (const file of fileList) {
    const lower = file.name.toLowerCase();
    if (file.type.startsWith('image/') || /\.(png|jpe?g|webp|gif)$/i.test(lower)) {
      const compressed = await compressImageFileToBase64(file, 1600, 0.85);
      parts.push({
        inlineData: {
          mimeType: compressed.mimeType,
          data: compressed.base64Data,
        },
      });
    } else if (lower.endsWith('.pdf') || file.type === 'application/pdf') {
      if (file.size > 15 * 1024 * 1024) {
        throw new Error(
          lang === 'jp'
            ? `PDF「${file.name}」のサイズが15MBを超えています。圧縮して再試行してください。`
            : `File PDF "${file.name}" vượt quá 15MB. Vui lòng nén nhỏ lại trước khi tải lên.`
        );
      }
      const base64Data = await fileToBase64Raw(file);
      parts.push({
        inlineData: {
          mimeType: 'application/pdf',
          data: base64Data,
        },
      });
    } else {
      const localDoc = await extractPlainTextFromLocalDocumentFile(file).catch(() => null);
      const txt = typeof localDoc === 'string' ? localDoc : localDoc?.text || '';
      if (txt.trim()) {
        parts.push({ text: txt });
      }
    }
  }

  if (parts.length === 0) {
    throw new Error(
      lang === 'jp'
        ? '在留カード・指定書の画像（JPG/PNG）またはPDFを選択してください。'
        : 'Vui lòng chọn ảnh (JPG/PNG) hoặc file PDF của Thẻ ngoại kiều (在留カード) / 指定書.'
    );
  }

  const token = getIdToken ? await getIdToken() : null;
  const headers: Record<string, string> = { 'Content-Type': 'application/json' };
  if (token) {
    headers.Authorization = `Bearer ${token}`;
  }

  const response = await fetch('/api/gemini/extract-residence-card', {
    method: 'POST',
    headers,
    body: JSON.stringify({ parts }),
  });
  const data = (await response.json().catch(() => ({}))) as {
    error?: string;
    code?: string;
    card?: Partial<ExtractedResidenceCardAndDesignation>;
  };
  if (!response.ok || !data.card) {
    const err = new Error(data?.error || `HTTP ${response.status}`) as Error & {
      code?: string;
      status?: number;
    };
    err.code = data?.code;
    err.status = response.status;
    throw err;
  }

  const c = data.card;
  return {
    fullName: String(c.fullName || '').trim(),
    gender: String(c.gender || '').trim(),
    birthDate: c.birthDate ? normalizeExtractedDateYmd(String(c.birthDate)) : '',
    nationality: String(c.nationality || '').trim(),
    residenceCardNumber: String(c.residenceCardNumber || '')
      .replace(/[^A-Za-z0-9]/g, '')
      .toUpperCase()
      .slice(0, 12),
    address: String(c.address || '').trim(),
    postalCode: String(c.postalCode || '').trim(),
    visaExpiry: c.visaExpiry ? normalizeExtractedDateYmd(String(c.visaExpiry)) : '',
    visaStatus: String(c.visaStatus || '').trim(),
    previousCompany: String(c.previousCompany || '').trim(),
    industry: String(c.industry || '').trim(),
    jobCategory: String(c.jobCategory || '').trim(),
  };
};

export const recognizeCandidateImageWithTesseract = async (
  imageSource: string | Blob,
  onProgress?: (progressText: string) => void
): Promise<string> => {
  const Tesseract = await import('tesseract.js');
  onProgress?.('Đang khởi tạo bộ đọc OCR đa ngữ (vie+jpn+eng)...');
  const result = await Tesseract.recognize(imageSource, 'vie+jpn+eng', {
    logger: (m: { status?: string; progress?: number }) => {
      if (m && typeof m.progress === 'number' && m.status === 'recognizing text') {
        onProgress?.(`Đang nhận diện chữ trong ảnh (${Math.round(m.progress * 100)}%)...`);
      }
    },
  });
  return String(result?.data?.text || '').trim();
};

// ============================================================================
// CHAT PARSING & SMART REPLY BUILDER
// ============================================================================
const MESSENGER_UI_NOISE_RX =
  /^(?:đã gửi|bạn đã gửi|you sent|đã xem|seen|active now|đang hoạt động|nhắn tin|trả lời|thích|like|\d{1,2}:\d{2}(?:\s*(?:am|pm|sa|ch))?|(?:hôm nay|hôm qua|thứ\s*\w+|chủ nhật|today|yesterday)\s*(?:lúc|at)?\s*\d{0,2}:?\d{0,2}|[👍❤️😂😮😢😡🙏✨]+)$/i;

const CONSULTANT_SPEAKER_LABEL_RX =
  /^(?:bạn|you|admin|staff|tư vấn(?: viên)?|nhân viên|hỗ trợ|cty|công ty|tokutei|page|ad)\s*[:：]/i;

const CONSULTANT_CONTENT_RX =
  /(?:chào bạn[,.!]?\s*bên (?:mình|em|anh|chị)|bên (?:mình|anh|chị) (?:hỗ trợ|đang tuyển|gửi bạn|xin thêm)|bạn có (?:n|jlpt|bằng) mấy|thẻ ngoại kiều (?:của )?bạn|bạn gửi (?:mình|ad) xem|mình gửi (?:bạn )?(?:\d+ )?(?:đơn|job|lịch mendan)|hẹn bạn mendan|chúng tôi xin phép)/i;

const CANDIDATE_CONTENT_RX =
  /(?:bên (?:anh|chị|ad|mình) có đơn|em (?:đang|muốn|cần) tìm|mình (?:đang|muốn|cần) tìm|em có (?:n[1-5]|jft)|mình có (?:n[1-5]|jft)|em đang (?:ở|làm)|hạn thẻ (?:của )?(?:em|mình)|lương thực nhận|em tên là|mình tên là|cho em hỏi|xin việc|chuyển visa|chuyển việc|私は|今私は|現在.{0,24}(?:働いて|やって|して)|仕事を(?:やって|して)|探してい|転職したい)/i;

const extractCandidateLinesOnly = (rawText: string): {
  cleanedLines: string[];
  candidateLines: string[];
  detectedSpeakerFbName: string;
} => {
  const rawLines = rawText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l && !MESSENGER_UI_NOISE_RX.test(l));

  const candidateLines: string[] = [];
  let currentSpeaker: 'candidate' | 'consultant' | 'unknown' = 'unknown';
  const speakerCounts = new Map<string, { cand: number; staff: number }>();

  for (const line of rawLines) {
    if (CONSULTANT_SPEAKER_LABEL_RX.test(line)) {
      currentSpeaker = 'consultant';
      continue;
    }

    const isRawUrlLine = /^(?:https?|ftp):\/\//i.test(line);
    const turnM = !isRawUrlLine ? line.match(/^([^\n:：]{1,58})[:：]\s*(.*)$/) : null;
    if (turnM) {
      const label = turnM[1].trim();
      const body = turnM[2].trim();
      const isFieldLabel =
        /^(?:https?|ftp|mailto|kintone(?:\s*管理番号|\s*id)?|ent番号|エントリー(?:no|番号)|管理番号|họ\s*(?:và\s*)?tên(?:\s*khai\s*sinh)?|tên\s*(?:khai\s*sinh|fb|facebook|nick\s*fb|thật|đầy\s*đủ)|nick\s*(?:fb|facebook)|fb\s*(?:name|account|link|url)|fbアカウント名?|facebook(?:\s*(?:アカウント|名|\/?\s*messenger(?:\s*(?:リンク|link|url))?|リンク|link|url))?|messenger(?:\s*(?:リンク|link|url))?|流入チャネル(?:\s*[（(][^）)]*[）)])?|チャネル|経路|nguồn(?:\s*kênh)?(?:\s*crm)?(?:\s*[（(][^）)]*[）)])?|kênh(?:\s*crm)?|sđt|sdt|điện\s*thoại|số\s*điện\s*thoại(?:\s*[\/／]\s*line)?|tel|phone|電話番号(?:\s*[\/／]\s*line)?|line(?:\s*id)?|ライン|email|mail|e-?mail|メール(?:アドレス)?|visa|loại\s*visa|tư\s*cách\s*lưu\s*trú(?:\s*[\/／]\s*hạn\s*visa)?|hạn\s*(?:thẻ|visa)|trình\s*độ(?:\s*tiếng\s*nhật)?|jlpt|tiếng\s*nhật|日本語(?:レベル|能力|資格|学校.*)?|khu\s*vực(?:\s*mong\s*muốn)?|tỉnh|ngành(?:\s*nghề)?(?:\s*mong\s*muốn)?|kinh\s*nghiệm.*|chứng\s*chỉ|bằng\s*cấp|kỳ\s*thi(?:\s*[\/／]\s*chứng\s*chỉ.*)?|lương.*|mục\s*tiêu|nhu\s*cầu.*|ghi\s*chú|ngày\s*sinh|tuổi(?:\s*[\/／]\s*ngày\s*sinh.*)?|giới\s*tính|quốc\s*tịch|địa\s*chỉ(?:\s*hiện\s*tại)?(?:\s*[（(][^）)]*[）)])?|link(?:\s*fb|\s*facebook|\s*messenger)?|địa\s*điểm|yêu\s*cầu|lương\s*cơ\s*bản|氏名(?:\s*[（(]本名[）)])?|名前|本名|お名前|カタカナ|フリガナ|国籍|生年月日|年齢(?:\s*[\/／]\s*生年月日.*)?|性別|住所|現住所(?:\s*[（(]住居地[）)])?|住居地|郵便番号|在留資格(?:\s*[\/／]\s*在留期限)?|在留期限|在留期間(?:\s*[（(]満了日[）)])?|在留カード番号(?:\s*[\/／]\s*前職企業名)?|前職(?:企業名)?|希望.*|エリア|給料|給与.*|月給|時給|経験|資格(?:・試験|・免許)?|保有資格|取得資格|合格.*|免許(?:・資格)?|備考|メモ|勤務.*|応募.*|連絡先|入社.*|卒業.*|提案.*|進捗.*|日本での職歴.*|転職.*|ptパートナー(?:名)?|窓口担当者|紹介者)$/i.test(
          label
        );
      if (isFieldLabel) {
        currentSpeaker = 'unknown';
        if (body && !isPlaceholderExtractionVal(body)) {
          candidateLines.push(line);
        }
        continue;
      }
      if (!body) {
        continue;
      }
      const stats = speakerCounts.get(label) || { cand: 0, staff: 0 };
      if (CANDIDATE_CONTENT_RX.test(body)) {
        stats.cand += 2;
        currentSpeaker = 'candidate';
      } else if (CONSULTANT_CONTENT_RX.test(body)) {
        stats.staff += 2;
        currentSpeaker = 'consultant';
      } else if (currentSpeaker !== 'consultant') {
        stats.cand += 1;
        currentSpeaker = 'candidate';
      }
      speakerCounts.set(label, stats);
      if (currentSpeaker !== 'consultant') {
        candidateLines.push(body);
      }
      continue;
    }

    if (CANDIDATE_CONTENT_RX.test(line)) {
      currentSpeaker = 'candidate';
    } else if (CONSULTANT_CONTENT_RX.test(line)) {
      currentSpeaker = 'consultant';
      continue;
    }
    if (currentSpeaker !== 'consultant') {
      candidateLines.push(line);
    }
  }

  let detectedSpeakerFbName = '';
  let bestScore = 0;
  for (const [label, counts] of speakerCounts.entries()) {
    const score = counts.cand - counts.staff;
    if (counts.cand > 0 && score >= bestScore) {
      bestScore = score;
      detectedSpeakerFbName = label;
    }
  }

  return {
    cleanedLines: rawLines,
    candidateLines: candidateLines.length > 0 ? candidateLines : rawLines,
    detectedSpeakerFbName,
  };
};

export const extractPreferredAreaFromChat = (chatText = ''): string => {
  const text = String(chatText || '');
  if (!text.trim()) return '';

  const lines = text.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const wishLineRx =
    /(?:chuyển\s*(?:sang|qua|về|tới|đến)|muốn\s*(?:tìm|làm|về|sang|ở)|tìm\s*(?:đơn|việc|job).*?(?:ở|tại)|khu\s*vực(?:\s*mong\s*muốn)?|tỉnh\s*mong\s*muốn|nguyện\s*vọng|希望|エリア|勤務地|方面|あたり|近く|ないですか|ありますか)/i;

  const wishMatches = new Set<string>();
  for (const line of lines) {
    if (wishLineRx.test(line)) {
      // If line expresses "đang ở A, muốn sang B, C", inspect the target clause first
      const switchParts = line.split(/(?:muốn\s*(?:chuyển|tìm|sang|về|qua)|chuyển\s*(?:sang|qua|về|tới))/i);
      const targetSegment =
        switchParts.length > 1 ? switchParts.slice(1).join(' ') : line;
      let foundInTarget = false;
      for (const item of PREFECTURE_PATTERNS) {
        if (item.rx.test(targetSegment)) {
          wishMatches.add(item.label);
          foundInTarget = true;
        }
      }
      if (!foundInTarget) {
        for (const item of PREFECTURE_PATTERNS) {
          if (item.rx.test(line)) {
            wishMatches.add(item.label);
          }
        }
      }
    }
  }
  if (wishMatches.size > 0) {
    return Array.from(wishMatches).join('・');
  }

  const allMatches: Array<{ label: string; index: number }> = [];
  for (const item of PREFECTURE_PATTERNS) {
    const m = text.match(item.rx);
    if (m) {
      allMatches.push({ label: item.label, index: m.index ?? 9999 });
    }
  }
  if (allMatches.length > 0) {
    allMatches.sort((a, b) => a.index - b.index);
    const uniqueLabels = Array.from(new Set(allMatches.map((m) => m.label)));
    return uniqueLabels.join('・');
  }

  const regions: string[] = [];
  if (/kanto|関東/i.test(text)) regions.push('関東エリア');
  if (/kansai|関西/i.test(text)) regions.push('関西エリア');
  if (/chubu|中部|tokai|東海/i.test(text)) regions.push('中部・東海エリア');
  if (/kyushu|九州/i.test(text)) regions.push('九州エリア');
  return regions.join('・');
};

export const isPlaceholderExtractionVal = (val: string): boolean => {
  const s = String(val || '').trim();
  if (!s) return true;
  return /^(?:\(?\s*(?:chưa\s*(?:có|rõ|cập\s*nhật|biết|chọn|xác\s*nhận)|không\s*có|không\s*rõ|trống)(?=\s|$|[)）])[^)]*\)?|[-－—]+\s*(?:未設定|未確認|未選択|chưa\s*chọn)\s*[-－—]*|[（(]?\s*(?:要確認|未定|不明|未設定|未記入|未確認|該当なし|なし|無|空欄)\s*[)）]?|none|null|undefined|n\/a|-+|—+|ー+)$/i.test(
    s
  );
};

export const stripRemarkParenNote = (val: string): string =>
  String(val || '')
    .replace(/[（(]\s*[※*][^）)]*[）)]/g, '')
    .replace(/\s+/g, ' ')
    .trim();

export interface SegmentedKeyValueField {
  label: string;
  rawValue: string;
  value: string;
}

const CRM_SEGMENT_LABELS_SRC = [
  // Longest compound / full Japanese & Vietnamese labels first
  '流入チャネル\\s*[（(][^）)]*[）)]',
  '連絡窓口区分',
  '窓口担当者\\s*\\/\\s*紹介者名',
  '紹介手数料メモ\\s*\\/\\s*再開予定日',
  '年齢\\s*[\\/／]\\s*生年月日\\s*[\\/／]\\s*性別',
  '在留資格\\s*[\\/／]\\s*在留期限',
  '在留カード番号\\s*[\\/／]\\s*前職企業名',
  '電話番号\\s*[\\/／]\\s*LINE',
  'Số\\s*điện\\s*thoại\\s*[\\/／]\\s*LINE',
  'Facebook\\s*[\\/／]?\\s*Messenger\\s*(?:リンク|link|url)',
  'Link\\s*Facebook\\s*[\\/／]?\\s*Messenger',
  'Messenger\\s*(?:リンク|link|url)',
  'Facebook\\s*(?:アカウント名?|名|url|link)',
  'FB\\s*(?:アカウント名?|名|リンク|link|url)',
  'Tên\\s*(?:nick\\s*)?(?:FB|Facebook|Messenger)',
  'Nick\\s*(?:FB|Facebook)',
  '氏名\\s*[（(]本名[）)]',
  'Họ\\s*(?:và\\s*)?tên\\s*(?:khai\\s*sinh)?',
  'Tên\\s*(?:khai\\s*sinh|thật|đầy\\s*đủ)',
  'Full\\s*name',
  'Kintone\\s*(?:管理番号|ID)',
  'エントリー(?:NO|No|番号)',
  'ENT番号',
  '管理番号',
  'PTパートナー(?:名)?',
  'PT担当者',
  '窓口担当者',
  '日本語学校[・･]?専門学校名',
  '日本語学校',
  '専門学校名',
  '学校名',
  '卒業予定',
  '日本語資格レベル',
  '日本語レベル',
  '日本語能力',
  '日本語資格',
  'Trình\\s*độ\\s*tiếng\\s*Nhật',
  '合格済み試験[・･]?資格',
  '合格済み試験',
  '合格試験',
  '資格[・･]試験',
  '資格[・･]免許',
  '保有資格',
  '取得資格',
  '免許[・･]資格',
  'Kỳ\\s*thi\\s*[\\/／]\\s*Chứng\\s*chỉ(?:\\s*đã\\s*đỗ)?',
  '希望勤務エリア',
  '希望勤務地',
  '希望エリア',
  '希望地域',
  'Khu\\s*vực\\s*mong\\s*muốn',
  '希望分野',
  '希望職種',
  '希望業種',
  'Ngành\\s*nghề\\s*mong\\s*muốn',
  '進捗ステータス',
  'Trạng\\s*thái\\s*tiến\\s*độ',
  '在留期間\\s*[（(]満了日[）)]',
  '在留カード期限',
  '在留カード番号',
  '在留資格',
  '在留期限',
  '在留期間',
  'ビザ種類',
  'ビザ期限',
  '有効期限',
  'Tư\\s*cách\\s*lưu\\s*trú',
  'Hạn\\s*(?:thẻ(?:\\s*ngoại\\s*kiều)?|visa)',
  '現住所\\s*[（(]住居地[）)]',
  '現住所',
  '住居地',
  'Địa\\s*chỉ\\s*(?:hiện\\s*tại)?',
  '前職企業名',
  'Công\\s*ty\\s*cũ',
  '提案先企業',
  '提案した日',
  '提案日',
  '面談日時(?:\\s*[（(][^）)]*[）)])?',
  '企業面接日時(?:\\s*[（(][^）)]*[）)])?',
  '面接日時',
  '電話番号',
  '連絡先',
  '入社可能時期',
  '入社時期',
  '勤務開始時期',
  '入社希望',
  'Thời\\s*điểm\\s*nhận\\s*việc',
  '日本での職歴[・･]?経験[・･]?資格詳細',
  '日本での職歴',
  '給与希望[・･]?交渉ライン',
  '給与希望',
  '希望給与',
  '転職の?理由',
  '退職理由',
  '離職理由',
  'Lý\\s*do\\s*(?:chuyển\\s*việc|nghỉ\\s*việc|đổi\\s*việc)',
  '転職[・･]在留資格変更の目的[・･]?希望条件',
  '相談[・･]条件交渉ログ(?:\\s*[（(][^）)]*[）)])?',
  '内定先企業名',
  '入社予定日',
  '内定応諾日',
  'ビザ申請締切日',
  '辞退理由',
  '流入チャネル',
  'チャネル',
  '生年月日',
  '誕生日',
  'Ngày\\s*sinh',
  'メールアドレス',
  'E-?mail',
  '国籍',
  'Quốc\\s*tịch',
  '年齢',
  '性別',
  'Giới\\s*tính',
  '住所',
  '電話',
  'TEL',
  'Phone',
  'SĐT',
  'SDT',
  'JLPT',
  'DOB',
  '前職',
  '職歴',
  '目的',
  '備考',
  'メモ',
  'LINE\\s*ID',
  '(?<![\\/／(（])LINE',
  '(?:^|\\n)\\s*(?:FB|Facebook)',
];

const CRM_SEGMENT_LABEL_RX = new RegExp(
  `(?:^|\\s|[(\\[【*_・•|、。,;）)])((?:${CRM_SEGMENT_LABELS_SRC.join('|')}))[*_\`】\\]]*\\s*[:：]`,
  'gim'
);

export const extractSegmentedKeyValueFields = (
  rawText = ''
): SegmentedKeyValueField[] => {
  const norm = String(rawText || '')
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/[Ａ-Ｚａ-ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/：/g, ':')
    .replace(/[－−―]/g, '-')
    .trim();
  if (!norm) return [];

  const rx = new RegExp(CRM_SEGMENT_LABEL_RX.source, 'gim');
  const hits: Array<{ label: string; matchStart: number; valueStart: number }> = [];
  let m: RegExpExecArray | null;
  while ((m = rx.exec(norm)) !== null) {
    const rawLbl = (m[1] || '').replace(/[\*_`【】\[\]\n]+/g, '').trim();
    if (!rawLbl) continue;
    const valueStart = m.index + m[0].length;
    const lblOffset = m[0].indexOf(m[1]);
    const matchStart = lblOffset >= 0 ? m.index + lblOffset : m.index;
    if (hits.length > 0 && matchStart < hits[hits.length - 1].valueStart) continue;
    hits.push({ label: rawLbl, matchStart, valueStart });
  }

  if (hits.length === 0) return [];

  const results: SegmentedKeyValueField[] = [];
  for (let i = 0; i < hits.length; i += 1) {
    const start = hits[i].valueStart;
    const end = i + 1 < hits.length ? hits[i + 1].matchStart : norm.length;
    let slice = norm.slice(start, end).trim();
    slice = slice
      .replace(/^\*+|\*+$/g, '')
      .replace(/[\*_`【\[]+$/g, '')
      .trim();
    if (i + 1 < hits.length) {
      slice = slice
        .replace(/(?:\s+[-・*•]+|\s+[①②③④⑤⑥⑦⑧⑨⑩\d]+[.)．])\s*$/, '')
        .trim();
    }
    const cleanVal = isPlaceholderExtractionVal(slice) ? '' : slice;
    results.push({
      label: hits[i].label,
      rawValue: slice,
      value: cleanVal,
    });
  }
  return results;
};

export const parseKintonePortalText = (
  rawText = ''
): { isKintone: boolean; updates: Partial<Candidate> & { memoLine?: string } } => {
  const normalizedRaw = String(rawText || '')
    .replace(/\r\n/g, '\n')
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/[Ａ-Ｚａ-ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .trim();

  if (!normalizedRaw) return { isKintone: false, updates: {} };

  const kintoneSignals = [
    /業務管理ポータル/,
    /エントリーNO|エントリーNo/i,
    /\bENT-\d{3,10}\b/i,
    /カタカナ/,
    /日本語資格レベル/,
    /資格・試験/,
    /希望職種/,
    /希望エリア/,
  ];
  const isCrmKvSheet =
    /(?:氏名\s*[（(]本名[）)]|fbアカウント名?|facebook\s*\/?\s*messenger|流入チャネル)/i.test(
      normalizedRaw
    ) && !/業務管理ポータル/.test(normalizedRaw);
  const signalHits = kintoneSignals.filter((rx) => rx.test(normalizedRaw)).length;
  if (signalHits < 2 || isCrmKvSheet) {
    return { isKintone: false, updates: {} };
  }

  const lines = normalizedRaw
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  const FIELD_LABELS: Array<{ key: string; rx: RegExp }> = [
    { key: 'entryNo', rx: /^(?:エントリーNO|エントリーNo|エントリー番号|管理番号|ENT番号)$/i },
    { key: 'name', rx: /^(?:氏名|お名前|名前|求職者名)$/i },
    { key: 'furigana', rx: /^(?:カタカナ|フリガナ|ふりがな)$/i },
    { key: 'gender', rx: /^(?:性別)$/i },
    { key: 'birthDate', rx: /^(?:生年月日)$/i },
    { key: 'nationality', rx: /^(?:国籍)$/i },
    { key: 'phone', rx: /^(?:電話|電話番号|TEL|連絡先)$/i },
    { key: 'email', rx: /^(?:メール|メールアドレス|E-?mail)$/i },
    { key: 'address', rx: /^(?:住所|現住所)$/i },
    { key: 'visaStatus', rx: /^(?:在留資格)$/i },
    { key: 'visaExpiry', rx: /^(?:在留期限|在留期間満了日|満了日)$/i },
    { key: 'jlpt', rx: /^(?:日本語資格レベル|日本語レベル|日本語資格|JLPT)$/i },
    { key: 'passedExam', rx: /^(?:資格・試験|資格試験|取得資格|保有資格)$/i },
    { key: 'desiredIndustry', rx: /^(?:希望職種|希望分野|職種)$/i },
    { key: 'desiredArea', rx: /^(?:希望エリア|希望勤務地|希望地域)$/i },
    { key: 'workHistory', rx: /^(?:職歴|業務経歴|勤務先|現職)$/i },
    { key: 'memo', rx: /^(?:備考|メモ|その他|経歴詳細)$/i },
  ];

  const isFieldLabelLine = (line: string): string | null => {
    const clean = line.replace(/[：:]+$/, '').trim();
    for (const f of FIELD_LABELS) {
      if (f.rx.test(clean)) return f.key;
    }
    return null;
  };

  const fields: Record<string, string[]> = {};
  let currentKey: string | null = null;

  for (const line of lines) {
    // 1) Check tab-separated or colon-separated "Label: Value" or "Label\tValue"
    const sepM = line.match(/^([^：\t:]{1,20})[：\t:]\s*(.+)$/);
    if (sepM) {
      const k = isFieldLabelLine(sepM[1].trim());
      if (k) {
        currentKey = k;
        if (!fields[k]) fields[k] = [];
        const val = sepM[2].trim();
        if (val && val !== '-' && val !== '－' && val !== 'ー') {
          fields[k].push(val);
        }
        continue;
      }
    }

    // 2) Exact header line followed by value line(s)
    const exactKey = isFieldLabelLine(line);
    if (exactKey) {
      currentKey = exactKey;
      if (!fields[exactKey]) fields[exactKey] = [];
      continue;
    }

    if (currentKey) {
      if (
        /^(?:業務管理ポータル|レコードの編集|コメント|履歴|保存|戻る|アプリへ)$/i.test(line)
      ) {
        currentKey = null;
        continue;
      }
      if (line !== '-' && line !== '－' && line !== 'ー') {
        fields[currentKey].push(line);
      }
    }
  }

  const getVal = (k: string): string => (fields[k] || []).join(' ').trim();
  const updates: Partial<Candidate> & { memoLine?: string } = {};

  const entMatch =
    (getVal('entryNo') || normalizedRaw).match(/\b(ENT-\d{3,10})\b/i)?.[1]?.toUpperCase() || '';
  if (entMatch) updates.kintoneId = entMatch;

  const rawName = getVal('name');
  if (rawName) {
    const cleanName = rawName
      .replace(/\s*[\(（\[]?\s*ENT-\d{3,10}\s*[\)）\]]?\s*/gi, ' ')
      .replace(/[()（）印]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .toUpperCase();
    if (cleanName && cleanName.length >= 2) {
      updates.name = cleanName;
    }
  }

  const furigana = getVal('furigana');
  if (furigana) updates.furigana = furigana.replace(/\s+/g, ' ').trim();

  const rawGender = getVal('gender');
  if (/男|male/i.test(rawGender)) updates.gender = '男性';
  else if (/女|female/i.test(rawGender)) updates.gender = '女性';

  const rawBirth = getVal('birthDate');
  if (rawBirth) {
    const bd = normalizeExtractedDateYmd(rawBirth);
    if (bd) {
      updates.birthDate = bd;
      const ageVal = calcJapaneseAgeFromBirthDate(bd);
      if (ageVal) updates.age = ageVal;
    }
  }

  const rawNat = getVal('nationality');
  if (rawNat) {
    const normNat = normalizeCandidateNationality(rawNat);
    if (normNat && normNat !== '国籍不明') updates.nationality = normNat;
  }

  const rawPhone = getVal('phone');
  if (rawPhone) {
    const pm = rawPhone.match(/(0\d{1,3}[-\s]?\d{2,4}[-\s]?\d{4})/);
    updates.phone = pm ? pm[1].replace(/\s+/g, '-') : rawPhone;
  }

  const rawEmail = getVal('email');
  if (rawEmail) {
    const em = rawEmail.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/);
    if (em) updates.email = em[0];
  }

  const rawAddr = getVal('address');
  if (rawAddr) {
    const postM = rawAddr.match(/〒?\s*(\d{3}[-\u2010\u30fc]?\d{4})/);
    if (postM) {
      const digits = postM[1].replace(/\D/g, '');
      updates.postalCode = `${digits.slice(0, 3)}-${digits.slice(3, 7)}`;
    }
    updates.address = rawAddr.replace(/^〒\s*\d{3}[-\u2010\u30fc]?\d{4}\s*/, '').trim();
  }

  const rawVisa = getVal('visaStatus');
  if (rawVisa) {
    updates.visaStatus = normalizeCandidateVisaStatus(rawVisa);
  } else if (/技術[・･\s]*人文知識[・･\s]*国際業務|技人国/.test(normalizedRaw)) {
    updates.visaStatus = '技術・人文知識・国際業務（技人国）';
  } else if (/在留資格\s*[：:\s]*介護\b|ビザ\s*[：:\s]*介護\b/.test(normalizedRaw)) {
    updates.visaStatus = '介護（介護福祉士）';
  }

  const rawVisaExp = getVal('visaExpiry');
  if (rawVisaExp) {
    const ve = normalizeExtractedDateYmd(rawVisaExp);
    if (ve) updates.visaExpiry = ve;
  }

  const rawJlpt = getVal('jlpt');
  if (rawJlpt) {
    const equivM = rawJlpt.match(/\b(N[1-5])\s*(?:相当|程度|合格|保有)?/i);
    if (equivM) {
      const lvl = equivM[1].toUpperCase();
      updates.jlpt = /相当/.test(rawJlpt) ? `${lvl}相当` : lvl;
    } else if (/JFT/i.test(rawJlpt)) {
      updates.jlpt = 'JFT';
    } else if (/日常会話/.test(rawJlpt)) {
      updates.jlpt = '日常会話';
    } else if (/初級/.test(rawJlpt)) {
      updates.jlpt = '初級';
    } else {
      updates.jlpt = rawJlpt;
    }
  }

  const rawExam = getVal('passedExam');
  if (rawExam) {
    const normalizedExams = rawExam
      .split(/[\n,、・]+/)
      .map((s) => s.trim())
      .filter((s) => s && !/^なし$|^無$/i.test(s));
    if (
      textMentionsKaigoFukushishiLicense(rawExam) &&
      !normalizedExams.some((s) => /^介護福祉士$/.test(s))
    ) {
      normalizedExams.unshift('介護福祉士');
    }
    if (normalizedExams.length > 0) {
      updates.passedExam = normalizedExams.join('・');
    }
  } else if (
    textMentionsKaigoFukushishiLicense(`${rawVisa}\n${normalizedRaw}`) &&
    !updates.passedExam
  ) {
    updates.passedExam = '介護福祉士';
  }
  if (
    !updates.visaStatus &&
    textMentionsKaigoFukushishiLicense(`${rawVisa}\n${rawExam}`) &&
    !/特定技能|技能実習|留学/.test(`${rawVisa}\n${normalizedRaw}`) &&
    /在留資格\s*[：:\s]*介護|介護ビザ/.test(`${rawVisa}\n${normalizedRaw}`)
  ) {
    updates.visaStatus = '介護（介護福祉士）';
  }

  const rawInd = getVal('desiredIndustry');
  if (rawInd) {
    updates.desiredIndustry = rawInd
      .split(/[\n,、]+/)
      .map((s) => s.trim())
      .filter(Boolean)
      .join('・');
  }

  const rawArea = getVal('desiredArea');
  if (rawArea) {
    updates.desiredArea = rawArea
      .split(/[\n,、]+/)
      .map((s) => s.trim())
      .filter(Boolean)
      .join('・');
  }

  const workLines = (fields.workHistory || []).filter(Boolean);
  if (workLines.length > 0) {
    const latestWorkJoined = workLines.join(' ').replace(/\s+/g, ' ').trim();
    const isRetired = /退職|離職|退社/.test(latestWorkJoined);
    // Extract latest company name cleanly if recognizable
    const compM = latestWorkJoined.match(
      /([^\s、。()（）]+(?:株式会社|有限会社|医療法人|社会福祉法人|合同会社|施設|老人ホーム|グループ)[^\s、。()（）]*|(?:株式会社|有限会社|医療法人|社会福祉法人|合同会社)[^\s、。()（）]+)/
    );
    if (compM && compM[1]) {
      updates.previousCompany = compM[1].trim();
    }
    updates.japanExperience =
      isRetired && !/退職済み/.test(latestWorkJoined)
        ? `${latestWorkJoined}（退職済み）`
        : latestWorkJoined;
  }

  const summaryParts = [
    updates.kintoneId ? `NO:${updates.kintoneId}` : '',
    updates.name || '',
    updates.jlpt || '',
    updates.passedExam ? `資格:${updates.passedExam}` : '',
    updates.desiredIndustry ? `希望:${updates.desiredIndustry}` : '',
    updates.desiredArea ? `勤務地:${updates.desiredArea}` : '',
    updates.japanExperience ? `職歴:${updates.japanExperience}` : '',
  ].filter(Boolean);
  if (summaryParts.length > 0) {
    updates.memoLine = `[Kintone転記] ${summaryParts.join(' / ')}`;
  }

  return { isKintone: true, updates };
};

export const parseChatIntoUpdates = (chatText = '', uiLang: 'vi' | 'jp' = 'vi') => {
  const rawOriginalText = String(chatText || '').trim();
  const text = rawOriginalText
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/[Ａ-Ｚａ-ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/：/g, ':')
    .replace(/[－−―]/g, '-')
    .trim();
  const todayIso = new Date(Date.now() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10);
  const updates: Partial<Candidate> & { memoLine: string } = {
    lastContactDate: todayIso,
    memoLine: '',
  };

  if (!text) return updates;

  // Priority: check if text was copied from Kintone (業務管理ポータル / ENT-XXXXXX)
  const kintoneRes = parseKintonePortalText(text);
  if (kintoneRes.isKintone) {
    return {
      ...updates,
      ...kintoneRes.updates,
      memoLine: kintoneRes.updates.memoLine || `[Kintone転記] ${kintoneRes.updates.kintoneId || kintoneRes.updates.name || ''}`,
      progressStatus: '新規相談',
    };
  }

  // Segment Key-Value pairs by label position regardless of whether newlines were preserved or stripped
  const kvSegments = extractSegmentedKeyValueFields(text);
  const segmentedText =
    kvSegments.length >= 2
      ? kvSegments.map((seg) => `${seg.label}: ${seg.rawValue}`).join('\n')
      : text;

  const { cleanedLines, candidateLines, detectedSpeakerFbName } =
    extractCandidateLinesOnly(segmentedText);
  const candText = candidateLines.join('\n');

  // Helper to read explicit "Label: Value" from position-segmented fields first, then line/tab fallback
  const findLabeledField = (
    labelRx: RegExp
  ): { present: boolean; raw: string; value: string } => {
    let sawEmpty = false;
    let firstRaw = '';
    for (const seg of kvSegments) {
      if (labelRx.test(seg.label)) {
        if (!sawEmpty) {
          sawEmpty = true;
          firstRaw = seg.rawValue;
        }
        if (seg.value && !isPlaceholderExtractionVal(seg.value)) {
          return { present: true, raw: seg.rawValue, value: seg.value };
        }
      }
    }
    for (const rawLine of text.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (!line || /^(?:https?|ftp):\/\//i.test(line)) continue;
      const m = line.match(
        /^(?:[-・*•\s]*)?(?:[①②③④⑤⑥⑦⑧⑨⑩\d]+[.)．\s]+)?([^\n:\t]{1,62}?)(?::|\t+)\s*(.*)$/
      );
      if (!m) continue;
      const lbl = m[1]
        .replace(/[\*_`【】\[\]]+/g, '')
        .trim();
      const rawVal = m[2].replace(/^\*+|\*+$/g, '').trim();
      if (labelRx.test(lbl)) {
        if (!sawEmpty) {
          sawEmpty = true;
          firstRaw = rawVal;
        }
        if (rawVal && !isPlaceholderExtractionVal(rawVal)) {
          return { present: true, raw: rawVal, value: rawVal };
        }
      }
    }
    return { present: sawEmpty, raw: firstRaw, value: '' };
  };

  const extractLabeledValue = (labelRx: RegExp): string => findLabeledField(labelRx).value;

  // 1. Facebook Profile / Messenger URL (explicit label first, then URL match with or without https://)
  const explicitFbUrlField = findLabeledField(
    /^(?:facebook\s*\/?\s*messenger\s*(?:リンク|link|url)?|messenger\s*(?:リンク|link|url)?|fb\s*(?:リンク|link|url)|link\s*(?:fb|facebook|messenger)|facebook\s*url)$/i
  );
  if (explicitFbUrlField.value) {
    const labeledUrlM = explicitFbUrlField.value.match(
      /(?:https?:\/\/)?(?:[a-z0-9-]+\.)?(?:facebook\.com|fb\.com|m\.me|messenger\.com)\/[^\s<>"')\]}]+/i
    );
    if (labeledUrlM) {
      updates.fbProfileUrl = normalizeSocialUrl(labeledUrlM[0]);
    } else if (/^https?:\/\//i.test(explicitFbUrlField.value)) {
      updates.fbProfileUrl = explicitFbUrlField.value;
    }
  }
  if (!updates.fbProfileUrl && !explicitFbUrlField.present) {
    const fbUrlM = text.match(
      /(?:https?:\/\/)?(?:[a-z0-9-]+\.)?(?:facebook\.com|fb\.com|m\.me|messenger\.com)\/[^\s<>"')\]}]+/i
    );
    if (fbUrlM) {
      updates.fbProfileUrl = normalizeSocialUrl(fbUrlM[0]);
    }
  }

  // 2. Legal Name vs Facebook Display Name — position-segmented & line-by-line label isolation
  const legalNameField = findLabeledField(
    /^(?:họ\s*(?:và\s*)?tên(?:\s*khai\s*sinh)?|tên\s*(?:khai\s*sinh|thật|đầy\s*đủ)|full\s*name|氏名(?:\s*[（(]本名[）)])?|本名|お名前|名前)$/i
  );
  const fbNameField = findLabeledField(
    /^(?:tên\s*(?:nick\s*)?(?:fb|facebook|messenger)|nick\s*(?:fb|facebook)|fb\s*アカウント名?|fb\s*名|facebook\s*アカウント名?|facebook\s*名|messenger名|アカウント名|fb|facebook)$/i
  );

  if (legalNameField.value) {
    let candidateName = stripRemarkParenNote(legalNameField.value);
    const inlineFbM = candidateName.match(/[（(]\s*(?:fb|facebook)[：:\s]*([^)）]+)[)）]/i);
    if (inlineFbM) {
      const inlineFb = inlineFbM[1].trim();
      if (!updates.fbName && !isPlaceholderExtractionVal(inlineFb) && !isInvalidDisplayName(inlineFb) && !/https?:\/\//i.test(inlineFb)) {
        updates.fbName = inlineFb;
      }
      candidateName = candidateName.replace(inlineFbM[0], '').trim();
    }
    candidateName = stripRemarkParenNote(candidateName.split(/[;,]/)[0].trim());
    if (
      !isPlaceholderExtractionVal(candidateName) &&
      !isInvalidDisplayName(candidateName) &&
      !/https?:\/\/|(?:facebook\.com|fb\.com|m\.me)\//i.test(candidateName) &&
      !CONSULTANT_CONTENT_RX.test(candidateName)
    ) {
      updates.name = candidateName;
    }
  }

  if (fbNameField.value && !updates.fbName) {
    const candidateFb = fbNameField.value
      .replace(/https?:\/\/\S+/gi, '')
      .replace(/[（(]\s*[)）]/g, '')
      .split(/[;,]/)[0]
      .trim();
    if (
      !isPlaceholderExtractionVal(candidateFb) &&
      !isInvalidDisplayName(candidateFb) &&
      !/(?:facebook\.com|fb\.com|m\.me)\//i.test(candidateFb) &&
      !CONSULTANT_CONTENT_RX.test(candidateFb)
    ) {
      updates.fbName = candidateFb;
    }
  }

  for (const rawLine of segmentedText.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line) continue;

    if (!updates.name && !updates.fbName && !legalNameField.present) {
      const parenM = line.match(
        /^([A-ZÀ-Ỹ][^\n()]{3,45})\s*\((?:fb|facebook)[：:\s]*([^)\n]+)\)/i
      );
      if (parenM) {
        const nm = stripRemarkParenNote(parenM[1].trim());
        const fbn = parenM[2].trim();
        if (!isPlaceholderExtractionVal(nm) && !isInvalidDisplayName(nm) && !CONSULTANT_CONTENT_RX.test(nm)) {
          updates.name = nm;
        }
        if (
          !isPlaceholderExtractionVal(fbn) &&
          !isInvalidDisplayName(fbn) &&
          !/https?:\/\/|(?:facebook\.com|fb\.com|m\.me)\//i.test(fbn) &&
          !CONSULTANT_CONTENT_RX.test(fbn)
        ) {
          updates.fbName = fbn;
        }
      }
    }

    const cleanLabeledLine = line
      .replace(/^(?:[-・*•\s]*)?(?:[①②③④⑤⑥⑦⑧⑨⑩\d]+[.)．\s]+)?/, '')
      .replace(/[\*_`【】\[\]]+/g, '')
      .trim();

    if (!updates.name && !legalNameField.present) {
      const legalLineM = cleanLabeledLine.match(
        /^(?:họ\s*(?:và\s*)?tên(?:\s*khai\s*sinh)?|tên\s*(?:khai\s*sinh|thật|đầy\s*đủ)|full\s*name|氏名(?:\s*[（(]本名[）)])?|本名|お名前|名前)\s*(?::|\t+)\s*(.+)$/i
      );
      if (legalLineM) {
        let candidateName = stripRemarkParenNote(legalLineM[1].trim());
        const inlineFbM = candidateName.match(/[（(]\s*(?:fb|facebook)[：:\s]*([^)）]+)[)）]/i);
        if (inlineFbM) {
          const inlineFb = inlineFbM[1].trim();
          if (!updates.fbName && !isPlaceholderExtractionVal(inlineFb) && !isInvalidDisplayName(inlineFb) && !/https?:\/\//i.test(inlineFb)) {
            updates.fbName = inlineFb;
          }
          candidateName = candidateName.replace(inlineFbM[0], '').trim();
        }
        candidateName = stripRemarkParenNote(candidateName.split(/[;,]/)[0].trim());
        if (
          !isPlaceholderExtractionVal(candidateName) &&
          !isInvalidDisplayName(candidateName) &&
          !/https?:\/\/|(?:facebook\.com|fb\.com|m\.me)\//i.test(candidateName) &&
          !CONSULTANT_CONTENT_RX.test(candidateName)
        ) {
          updates.name = candidateName;
        }
      }
    }

    if (!updates.fbName && !fbNameField.present) {
      // Never match lines labeled Link / URL / リンク
      const labelPart = cleanLabeledLine.split(/[:\t]/)[0] || '';
      const isUrlLabelLine = /(?:link|url|リンク)/i.test(labelPart);
      if (!isUrlLabelLine) {
        const fbLineM = cleanLabeledLine.match(
          /^(?:tên\s*(?:nick\s*)?(?:fb|facebook|messenger)|nick\s*(?:fb|facebook)|fb\s*アカウント名?|fb\s*名|facebook\s*アカウント名?|facebook\s*名|messenger名|アカウント名|fb|facebook)\s*(?::|\t+)\s*(.+)$/i
        );
        if (fbLineM) {
          const candidateFb = fbLineM[1]
            .replace(/https?:\/\/\S+/gi, '')
            .replace(/[（(]\s*[)）]/g, '')
            .split(/[;,]/)[0]
            .trim();
          if (
            !isPlaceholderExtractionVal(candidateFb) &&
            !isInvalidDisplayName(candidateFb) &&
            !/(?:facebook\.com|fb\.com|m\.me)\//i.test(candidateFb) &&
            !CONSULTANT_CONTENT_RX.test(candidateFb)
          ) {
            updates.fbName = candidateFb;
          }
        }
      }
    }
  }

  // Check self-introduction patterns in candidate turns only: "em tên là ..." / "〇〇と申します"
  if (!updates.name && !legalNameField.present) {
    const selfIntroM = candText.match(
      /(?:em|mình|tôi)\s*(?:tên\s*(?:là|thật\s*là)?|là)\s+([A-ZÀ-Ỹ][a-zà-ỹ]+(?:\s+[A-ZÀ-Ỹ][a-zà-ỹ]+){1,4}|[A-Z]{2,}(?:\s+[A-Z]{2,}){1,4})/
    ) || candText.match(
      /([A-Za-z][A-Za-z\s]{3,40}|[\u3040-\u30ff\u4e00-\u9faf]{2,20})\s*(?:と申します|と言います)/
    );
    if (selfIntroM) {
      const introName = selfIntroM[1].trim();
      if (!/^(?:Em|Mình|Tôi|Bạn|Anh|Chị)\b/i.test(introName) && !isPlaceholderExtractionVal(introName) && !isInvalidDisplayName(introName)) {
        updates.name = introName;
      }
    }
  }

  const isLikelyMessageSentenceNotName = (val = ''): boolean => {
    const v = String(val || '').trim();
    if (!v) return true;
    if (/[。？！?!、]/.test(v)) return true;
    if (/(?:です|ます|ました|ている|ており|てます|やって|働いて|探して|したい|ください|お願い|から|けど|ので)$/.test(v)) {
      return true;
    }
    if (/(?:私は|僕は|今は|今私は|現在|仕事を|働いて|やってい|やってま|してい|してま|勤めて|勤務し|hiện\s*đang|đang\s*làm|tôi\s*đang|em\s*đang|mình\s*đang|tìm\s*việc|xin\s*hỏi|chào\s*bạn)/i.test(v)) {
      return true;
    }
    return false;
  };

  // Fallback for FB Nickname ONLY (do NOT promote to legal name, and NEVER use full reply sentences)
  if (
    !updates.fbName &&
    !fbNameField.present &&
    detectedSpeakerFbName &&
    !/^(?:https?|ftp|mailto)$/i.test(detectedSpeakerFbName) &&
    !/https?:\/\/|(?:facebook\.com|fb\.com|m\.me)\//i.test(detectedSpeakerFbName) &&
    !isPlaceholderExtractionVal(detectedSpeakerFbName) &&
    !isInvalidDisplayName(detectedSpeakerFbName) &&
    !isLikelyMessageSentenceNotName(detectedSpeakerFbName)
  ) {
    updates.fbName = detectedSpeakerFbName;
  } else if (
    !updates.fbName &&
    !fbNameField.present &&
    !updates.name &&
    cleanedLines.length > 0 &&
    cleanedLines[0].length <= 36 &&
    !/[:：。?!？！、]/.test(cleanedLines[0]) &&
    !/https?:\/\/|(?:facebook\.com|fb\.com|m\.me)\//i.test(cleanedLines[0]) &&
    !isPlaceholderExtractionVal(cleanedLines[0]) &&
    !isInvalidDisplayName(cleanedLines[0]) &&
    !isLikelyMessageSentenceNotName(cleanedLines[0]) &&
    !CONSULTANT_CONTENT_RX.test(cleanedLines[0]) &&
    !CANDIDATE_CONTENT_RX.test(cleanedLines[0]) &&
    !/^(?:em|anh|chị|bạn|chào|alo|hello|hi|xin chào)\b/i.test(cleanedLines[0])
  ) {
    updates.fbName = cleanedLines[0];
  }

  // 2b. Nationality (explicit label / country keywords BEFORE Vietnamese heuristic!)
  const explicitNatField = findLabeledField(/^(?:quốc\s*tịch|国籍|nationality)$/i);
  const explicitNatCleaned = explicitNatField.value
    ? normalizeCandidateNationality(explicitNatField.value)
    : '';
  if (explicitNatCleaned && explicitNatCleaned !== '国籍不明') {
    updates.nationality = explicitNatCleaned;
  } else if (!explicitNatField.present) {
    if (/indonesia|インドネシア/i.test(text)) {
      updates.nationality = 'インドネシア';
    } else if (/myanmar|ミャンマー|miến\s*điện/i.test(text)) {
      updates.nationality = 'ミャンマー';
    } else if (/nepal|ネパール/i.test(text)) {
      updates.nationality = 'ネパール';
    } else if (/philippines?|フィリピン/i.test(text)) {
      updates.nationality = 'フィリピン';
    } else if (/cambodia|カンボジア|campuchia/i.test(text)) {
      updates.nationality = 'カンボジア';
    } else if (/china|中国|trung\s*quốc/i.test(text)) {
      updates.nationality = '中国';
    } else if (/bangladesh|バングラデシュ/i.test(text)) {
      updates.nationality = 'バングラデシュ';
    } else if (/sri\s*lanka|スリランカ/i.test(text)) {
      updates.nationality = 'スリランカ';
    } else if (/taiwan|台湾|đài\s*loan/i.test(text)) {
      updates.nationality = '台湾';
    } else if (/korea|韓国|hàn\s*quốc/i.test(text)) {
      updates.nationality = '韓国';
    } else if (/mongol|モンゴル|mông\s*cổ/i.test(text)) {
      updates.nationality = 'モンゴル';
    } else if (/thailand|タイ人|thái\s*lan/i.test(text)) {
      updates.nationality = 'タイ';
    } else if (/uzbekistan|ウズベキスタン/i.test(text)) {
      updates.nationality = 'ウズベキスタン';
    } else if (/viet\s*nam|việt\s*nam|ベトナム/i.test(text)) {
      updates.nationality = 'ベトナム';
    } else {
      const hasVietnameseSignal =
        /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]|\b(?:dhs|em|mình|tìm\s+việc|chuyển\s+việc|tốt\s+nghiệp|năm\s+sau|kinh\s+nghiệm|nguyen|duong|tran|pham|hoang)\b/i.test(
          candText || text
        );
      if (hasVietnameseSignal) {
        updates.nationality = 'ベトナム';
      } else {
        const byName = suggestNationalityFromName(updates.name || updates.fbName || '');
        if (byName && byName !== '国籍不明') {
          updates.nationality = byName;
        }
      }
    }
  }

  // Channel detection across personal / company / line / pt / school / other (preserve existing if no signal!)
  const explicitChannelField = findLabeledField(
    /^(?:流入チャネル(?:\s*[（(][^）)]*[）)])?|チャネル|経路|nguồn(?:\s*kênh)?(?:\s*crm)?(?:\s*[（(][^）)]*[）)])?|kênh(?:\s*crm)?)$/i
  );
  const explicitPtName = extractLabeledValue(/^(?:ptパートナー(?:名)?|pt名|pt担当者|窓口担当者)$/i);
  if (explicitPtName) {
    updates.ptPartnerName = explicitPtName;
  }
  const channelCheckStr = explicitChannelField.value || '';
  if (channelCheckStr) {
    if (/pt|パートナー|提携|giới\s*thiệu\s*pt|đối\s*tác/i.test(channelCheckStr)) {
      updates.channel = 'pt';
      const parenPt = channelCheckStr.match(/[（(]([^)）]+)[)）]/);
      if (parenPt && !updates.ptPartnerName) updates.ptPartnerName = parenPt[1].trim();
    } else if (/会社|company|fanpage|page\s*công\s*ty|fb\s*công\s*ty|公式|fb\s*page/i.test(channelCheckStr)) {
      updates.channel = 'company';
    } else if (/line|ライン/i.test(channelCheckStr)) {
      updates.channel = 'line';
    } else if (/学校|school|専門|留学|du\s*học\s*sinh|trường\s*tiếng|\bdhs\b/i.test(channelCheckStr)) {
      updates.channel = 'school';
    } else if (/個人|personal|cá\s*nhân/i.test(channelCheckStr)) {
      updates.channel = 'personal';
    } else if (/other|その他|zalo|tiktok|直接紹介|知人紹介|khác/i.test(channelCheckStr)) {
      updates.channel = 'other';
    } else if (/\bfb\b|facebook/i.test(channelCheckStr)) {
      updates.channel = 'personal';
    }
  }
  if (!updates.channel && !explicitChannelField.present) {
    if (hasPtSignal({ name: updates.name, fbName: updates.fbName, memo: text }) || /pt提携|ptパートナー|pt経由|pt紹介/i.test(text)) {
      updates.channel = 'pt';
    } else if (/fanpage|page\s*công\s*ty|fb\s*công\s*ty|会社公式|fb会社/i.test(text)) {
      updates.channel = 'company';
    } else if (/日本語学校|専門学校|学校紹介/i.test(text) && /紹介|卒業|校/i.test(text)) {
      updates.channel = 'school';
    } else if (/(?:\bline(?:\s*id|\s*名)?\b|ライン)/i.test(text) && !updates.fbProfileUrl && !/fb|facebook|messenger/i.test(text)) {
      updates.channel = 'line';
    } else if (
      /(?:zalo|tiktok|trực\s*tiếp|直接紹介|知人紹介|その他)/i.test(text) &&
      !updates.fbProfileUrl
    ) {
      updates.channel = 'other';
    } else if (updates.fbProfileUrl || updates.fbName || /\bfb\b|facebook|messenger|fb個人/i.test(text)) {
      updates.channel = 'personal';
    }
  }

  const explicitKintoneVal = extractLabeledValue(
    /^(?:kintone(?:\s*管理番号|\s*id)?|ent番号|エントリー(?:no|番号)|管理番号)$/i
  );
  if (explicitKintoneVal) {
    const entM = explicitKintoneVal.match(/\b(ENT-\d{3,10})\b/i);
    updates.kintoneId = entM ? entM[1].toUpperCase() : explicitKintoneVal;
  }
  const kintoneExtracted = extractKintoneIdAndCleanName(updates.name || '', '', text);
  if (kintoneExtracted.kintoneId) {
    updates.kintoneId = kintoneExtracted.kintoneId;
    if (kintoneExtracted.cleanName) updates.name = kintoneExtracted.cleanName;
  }
  const explicitProgressVal = extractLabeledValue(/^(?:進捗(?:ステータス)?|trạng\s*thái(?:\s*tiến\s*độ)?)$/i);
  updates.progressStatus = explicitProgressVal || '新規相談';

  // 3. Language (JLPT / JFT / 初級) — check explicit label FIRST; NEVER treat job-post requirement as candidate level
  const explicitJlptField = findLabeledField(
    /^(?:日本語レベル|日本語資格(?:レベル)?|日本語能力|日本語|jlpt|trình\s*độ(?:\s*tiếng\s*nhật)?)$/i
  );
  const explicitJlptNorm = normalizeCandidateJlptValue(explicitJlptField.value);
  const upcomingExamM = candText.match(
    /(?:sắp\s*(?:tới)?|chuẩn\s*bị|đang\s*ôn|dự\s*định|tháng\s*\d{1,2}(?:\/\d{4})?)\s*(?:sẽ\s*)?thi\s*(?:jlpt\s*)?(N[1-5])/i
  );
  const upcomingExamNote = upcomingExamM
    ? uiLang === 'jp'
      ? `JLPT ${upcomingExamM[1].toUpperCase()}受験予定`
      : `Sắp tới thi JLPT ${upcomingExamM[1].toUpperCase()}`
    : '';

  if (explicitJlptNorm) {
    updates.jlpt = explicitJlptNorm;
  } else if (!explicitJlptField.present) {
    const nonJobReqLines = candidateLines
      .filter((l) => {
        if (/^(?:日本語レベル|日本語資格|日本語能力|jlpt|trình\s*độ)/i.test(l)) return true;
        return !/(?:募集|応募条件|求める|資格要件|対象者|求人|時給|月給|基本給|年収|仕事内容|勤務時間|シフト|N[1-5]\s*[〜～\/・]\s*N[1-5]|N[1-5]\s*以上|yêu\s*cầu\s*N[1-5]|tuyển\s*N[1-5])/i.test(
          l
        );
      })
      .join('\n');

    const candTextCurrentJlpt = nonJobReqLines
      .split(/\r?\n/)
      .filter((line) => {
        const distinct = new Set((line.match(/\bN[1-5]\b/gi) || []).map((x) => x.toUpperCase()));
        if (distinct.size >= 2 && !/[■●☑✔✓◎◉★◆]/.test(line)) {
          return false;
        }
        return true;
      })
      .join('\n')
      .replace(
        /(?:sắp\s*(?:tới)?|chuẩn\s*bị|đang\s*ôn|dự\s*định|tháng\s*\d{1,2}(?:\/\d{4})?)\s*(?:sẽ\s*)?thi\s*(?:jlpt\s*)?N[1-5]/gi,
        ''
      );
    const markedLineMatch = candTextCurrentJlpt.match(/[■●☑✔✓◎◉★◆]\s*(N[1-5])\b/i);
    const jlptM =
      markedLineMatch ||
      candTextCurrentJlpt.match(/\b(N[1-5]|JFT(?:\s*Basic)?)\b/i) ||
      candTextCurrentJlpt.match(/(N[1-5])(?:相当|程度|レベル|合格)/i);
    if (jlptM) {
      const rawLevel = jlptM[1].toUpperCase().replace(/\s+/g, ' ');
      updates.jlpt = rawLevel.startsWith('JFT') ? 'JFT' : rawLevel;
    } else if (/初級|sơ\s*cấp/i.test(nonJobReqLines)) {
      updates.jlpt = '初級';
    } else if (/giao\s*tiếp\s*cơ\s*bản|日常会話/i.test(nonJobReqLines)) {
      updates.jlpt = '日常会話';
    } else {
      updates.jlpt = '要確認';
    }
  }

  // 4. Phone / LINE & Email (support JP mobile, landline, +81/+84, unhyphenated 10-11 digits, AND LINE ID)
  const explicitPhoneField = findLabeledField(
    /^(?:電話番号(?:\s*[\/／]\s*line)?|連絡先|電話|tel|phone|sđt|sdt|số\s*điện\s*thoại(?:\s*[\/／]\s*line)?|điện\s*thoại)$/i
  );
  const explicitLineOnlyVal = extractLabeledValue(/^(?:line(?:\s*id)?|ライン)$/i);
  if (explicitPhoneField.value) {
    updates.phone = explicitPhoneField.value;
  } else if (explicitLineOnlyVal) {
    updates.phone = explicitLineOnlyVal.startsWith('LINE') ? explicitLineOnlyVal : `LINE: ${explicitLineOnlyVal}`;
  } else if (!explicitPhoneField.present) {
    const phoneSource = /(?:0\d{1,3}[-\s]?\d{2,4}[-\s]?\d{4}|\+?8[14][-\s]?\d{8,11})/.test(candText)
      ? candText
      : text;
    const jpMobileM = phoneSource.match(/(0[789]0[-\s]?\d{4}[-\s]?\d{4})/);
    const jpGeneralM = phoneSource.match(/(0\d{1,3}[-\s]\d{2,4}[-\s]\d{4}|\b0\d{9,10}\b)/);
    const intlPhoneM = phoneSource.match(/(\+?8[14][-\s]?\d{2,4}[-\s]?\d{3,4}[-\s]?\d{3,4})/);
    const extractedPhoneNum = jpMobileM
      ? jpMobileM[1].replace(/\s+/g, '-')
      : jpGeneralM
        ? jpGeneralM[1].replace(/\s+/g, '-')
        : intlPhoneM
          ? intlPhoneM[1].replace(/\s+/g, '')
          : '';
    const lineIdM = (candText + '\n' + text).match(/(?:line(?:\s*id)?|ライン)\s*:\s*(@?[A-Za-z0-9._-]{3,40})/i);
    const extractedLineToken =
      lineIdM && !/^(?:連絡|登録|済み|あり|ok|可)$/i.test(lineIdM[1])
        ? `LINE: ${lineIdM[1]}`
        : '';
    if (extractedPhoneNum && extractedLineToken) {
      updates.phone = `${extractedPhoneNum} / ${extractedLineToken}`;
    } else if (extractedPhoneNum) {
      updates.phone = extractedPhoneNum;
    } else if (extractedLineToken) {
      updates.phone = extractedLineToken;
    }
  }

  const explicitEmailField = findLabeledField(/^(?:メール(?:アドレス)?|email|e-?mail|mail)$/i);
  if (explicitEmailField.value) {
    const em = explicitEmailField.value.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/);
    if (em) updates.email = em[0];
  } else if (!explicitEmailField.present) {
    const emailSource = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/.test(candText)
      ? candText
      : text;
    const emailM = emailSource.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/);
    if (emailM) updates.email = emailM[0];
  }

  // 4b. Address & Postal Code
  const explicitAddressField = findLabeledField(
    /^(?:現住所(?:\s*[（(]住居地[）)])?|住居地|住所|địa\s*chỉ(?:\s*hiện\s*tại)?(?:\s*[（(][^）)]*[）)])?)$/i
  );
  if (explicitAddressField.value) {
    const rawAddr = explicitAddressField.value;
    const postM = rawAddr.match(/〒?\s*(\d{3}[-\u2010\u30fc]?\d{4})/);
    if (postM) {
      const digits = postM[1].replace(/\D/g, '');
      updates.postalCode = `${digits.slice(0, 3)}-${digits.slice(3, 7)}`;
    }
    updates.address = rawAddr.replace(/^〒\s*\d{3}[-\u2010\u30fc]?\d{4}\s*/, '').trim() || rawAddr;
  }

  // 5. Birth Date, Age & Gender (explicit labels + combined label support)
  const explicitCompoundDemoField = findLabeledField(
    /^(?:年齢\s*[\/／]\s*生年月日\s*[\/／]\s*性別|tuổi\s*[\/／]\s*ngày\s*sinh\s*[\/／]\s*giới\s*tính)$/i
  );
  const explicitBirthField = findLabeledField(/^(?:生年月日|誕生日|ngày\s*sinh|sinh\s*ngày|dob)$/i);
  const explicitAgeField = findLabeledField(/^(?:年齢|tuổi)$/i);
  const explicitGenderField = findLabeledField(/^(?:性別|giới\s*tính)$/i);

  const birthRawCandidate = explicitBirthField.value || explicitCompoundDemoField.value;
  if (birthRawCandidate) {
    const bdTokM = birthRawCandidate.match(
      /(\d{4}[年\/\-.]\d{1,2}[月\/\-.]\d{1,2}日?|\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{4})/
    );
    const normBd = normalizeExtractedDateYmd(bdTokM ? bdTokM[1] : birthRawCandidate);
    if (/^\d{4}-\d{2}-\d{2}$/.test(normBd)) {
      updates.birthDate = normBd;
    }
  } else if (!explicitBirthField.present) {
    const birthYmdM = (candText + '\n' + text).match(
      /(?:生年月日|ngày\s*sinh|sinh\s*ngày|dob)\s*[:\s]*(\d{4}[年\/\-.]\d{1,2}[月\/\-.]\d{1,2}日?|\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{4})/i
    );
    if (birthYmdM) {
      updates.birthDate = normalizeExtractedDateYmd(birthYmdM[1]);
    }
  }

  if (explicitAgeField.value) {
    const am = explicitAgeField.value.match(/(\d{2})/);
    if (am) updates.age = am[1];
  } else if (explicitCompoundDemoField.value) {
    const am = explicitCompoundDemoField.value.match(/(?:^|\s)(\d{2})(?:\s*(?:歳|tuổi))?(?:\s|$)/);
    if (am) updates.age = am[1];
  } else if (!explicitAgeField.present) {
    const ageM = candText.match(/(\d{2})\s*(?:tuổi|歳)/i);
    if (ageM) updates.age = ageM[1];
  }
  if (!updates.age && updates.birthDate) {
    const calcAge = calcJapaneseAgeFromBirthDate(updates.birthDate);
    if (calcAge) updates.age = calcAge;
  }

  const genderRawCandidate = explicitGenderField.value || explicitCompoundDemoField.value;
  if (genderRawCandidate) {
    if (/女|female|\bnữ\b/i.test(genderRawCandidate)) updates.gender = '女';
    else if (/男|male|\bnam\b/i.test(genderRawCandidate)) updates.gender = '男';
  }

  // 5b. Residence Card Number & Previous Company
  const explicitCompoundCardField = findLabeledField(
    /^(?:在留カード番号\s*[\/／]\s*前職企業名|số\s*thẻ\s*ngoại\s*kiều\s*[\/／]\s*công\s*ty\s*cũ)$/i
  );
  const explicitCardNoField = findLabeledField(/^(?:在留カード番号|số\s*thẻ\s*ngoại\s*kiều)$/i);
  const explicitPrevCompField = findLabeledField(/^(?:前職企業名|前職|công\s*ty\s*cũ)$/i);
  const cardNoCandidate = explicitCardNoField.value || explicitCompoundCardField.value;
  if (cardNoCandidate) {
    const cm = cardNoCandidate.match(/\b([A-Z]{2}\d{8}[A-Z]{2})\b/i);
    if (cm) {
      updates.residenceCardNumber = cm[1].toUpperCase();
    } else if (explicitCardNoField.value) {
      const cleanedCard = explicitCardNoField.value.replace(/[^A-Za-z0-9]/g, '').toUpperCase().slice(0, 12);
      if (cleanedCard.length >= 8) updates.residenceCardNumber = cleanedCard;
    }
  }
  if (explicitPrevCompField.value) {
    updates.previousCompany = explicitPrevCompField.value;
  } else if (explicitCompoundCardField.value) {
    const withoutCard = explicitCompoundCardField.value
      .replace(/\b[A-Z]{2}\d{8}[A-Z]{2}\b/gi, '')
      .replace(/^[\s\/／,]+|[\s\/／,]+$/g, '')
      .trim();
    if (withoutCard && !isPlaceholderExtractionVal(withoutCard)) {
      updates.previousCompany = withoutCard;
    }
  }

  // 6. Visa Expiry & Status (explicit labels first, including compound "在留資格 / 在留期限")
  const explicitCompoundVisaField = findLabeledField(
    /^(?:在留資格\s*[\/／]\s*在留期限|tư\s*cách\s*lưu\s*trú\s*[\/／]\s*hạn\s*visa)$/i
  );
  const explicitVisaExpField = findLabeledField(
    /^(?:在留期限|在留期間(?:\s*[（(]満了日[）)])?|在留カード期限|ビザ期限|有効期限|hạn\s*(?:thẻ(?:\s*ngoại\s*kiều)?|visa))$/i
  );
  const expPrefix =
    '(?:在留期限|在留期間(?:\\s*[\\(（]満了日[\\)）])?|在留カード期限|ビザ期限|有効期限|hạn\\s*(?:thẻ\\s*ngoại\\s*kiều|thẻ|visa|visa\\/thẻ|ngoại\\s*kiều)?|thẻ\\s*(?:ngoại\\s*kiều\\s*)?(?:hết\\s*hạn|đến)|hết\\s*hạn)(?:\\s*ngày)?';
  const visaExpCandidate = explicitVisaExpField.value || explicitCompoundVisaField.value;
  if (visaExpCandidate) {
    const reiwaM = visaExpCandidate.match(/令和\s*(元|\d{1,2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?/);
    const ymdM = visaExpCandidate.match(/(\d{4}[年\/\-.]\d{1,2}[月\/\-.]\d{1,2}日?)/);
    const dmyM = visaExpCandidate.match(/(\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{4})/);
    if (reiwaM) {
      const rYear = reiwaM[1] === '元' ? 1 : Number(reiwaM[1]);
      updates.visaExpiry = `${2018 + rYear}-${reiwaM[2].padStart(2, '0')}-${reiwaM[3].padStart(2, '0')}`;
    } else if (ymdM) {
      updates.visaExpiry = normalizeExtractedDateYmd(ymdM[1]);
    } else if (dmyM) {
      updates.visaExpiry = normalizeExtractedDateYmd(dmyM[1]);
    } else if (explicitVisaExpField.value) {
      updates.visaExpiry = explicitVisaExpField.value;
    }
  } else if (!explicitVisaExpField.present) {
    const expReiwaM = (candText + '\n' + text).match(
      new RegExp(`${expPrefix}[:\\s]*令和\\s*(元|\\d{1,2})\\s*年\\s*(\\d{1,2})\\s*月\\s*(\\d{1,2})\\s*日?`, 'i')
    );
    const expYmdM =
      candText.match(
        new RegExp(`${expPrefix}[:\\s]*(\\d{4}[年\\/\\-.]\\d{1,2}[月\\/\\-.]\\d{1,2}日?)`, 'i')
      ) ||
      text.match(
        new RegExp(`${expPrefix}[:\\s]*(\\d{4}[年\\/\\-.]\\d{1,2}[月\\/\\-.]\\d{1,2}日?)`, 'i')
      );
    const expDmyM =
      candText.match(
        new RegExp(`${expPrefix}[:\\s]*(\\d{1,2}[\\/\\-.]\\d{1,2}[\\/\\-.]\\d{4})`, 'i')
      ) ||
      text.match(
        new RegExp(`${expPrefix}[:\\s]*(\\d{1,2}[\\/\\-.]\\d{1,2}[\\/\\-.]\\d{4})`, 'i')
      );
    if (expReiwaM) {
      const rYear = expReiwaM[1] === '元' ? 1 : Number(expReiwaM[1]);
      const gYear = 2018 + rYear;
      updates.visaExpiry = `${gYear}-${expReiwaM[2].padStart(2, '0')}-${expReiwaM[3].padStart(2, '0')}`;
    } else if (expYmdM) {
      updates.visaExpiry = normalizeExtractedDateYmd(expYmdM[1]);
    } else if (expDmyM) {
      updates.visaExpiry = normalizeExtractedDateYmd(expDmyM[1]);
    }
  }

  // 7. Current Visa Status (explicit label first, then slang/keyword rules)
  const explicitVisaField = findLabeledField(
    /^(?:在留資格|ビザ(?:種類)?|visa|loại\s*visa|tư\s*cách\s*lưu\s*trú)$/i
  );
  const explicitVisaCandidate =
    explicitVisaField.value ||
    (explicitCompoundVisaField.value
      ? explicitCompoundVisaField.value
          .replace(/\d{4}[年\/\-.]\d{1,2}[月\/\-.]\d{1,2}日?/g, '')
          .replace(/\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{4}/g, '')
          .replace(/^[\s\/／,]+|[\s\/／,]+$/g, '')
          .trim()
      : '');
  if (explicitVisaCandidate && !isPlaceholderExtractionVal(explicitVisaCandidate)) {
    updates.visaStatus = normalizeCandidateVisaStatus(explicitVisaCandidate);
  } else if (!explicitVisaField.present && !explicitCompoundVisaField.present) {
    const visaCheckSource = candText || text;
    const isDhsCheck = /\bdhs\b|du\s*học(?:\s*sinh)?|留学/i.test(visaCheckSource);
    const hasGijinkokuSignal = /kỹ\s*sư|giáo\s*dục|nhân\s*văn|技人国|技術[・･\s]*人文|国際業務/i.test(
      visaCheckSource
    );
    const hasKaigoVisaSignal = /在留資格\s*[:\s]*介護|ビザ\s*[:\s]*介護|介護\s*[（(]\s*介護福祉士\s*[)）]|visa\s*kaigo\s*fukushishi|介護ビザ|^介護(?:福祉士)?$/i.test(
      visaCheckSource
    );
    if (hasGijinkokuSignal) {
      updates.visaStatus = '技術・人文知識・国際業務（技人国）';
    } else if (hasKaigoVisaSignal) {
      updates.visaStatus = '介護（介護福祉士）';
    } else if (/特定活動|tokutei\s*katsudou/i.test(candText)) {
      updates.visaStatus = '特定活動';
    } else if (/thực\s*tập\s*sinh|\btts\b|技能実習/i.test(candText)) {
      updates.visaStatus = '技能実習';
    } else if (isDhsCheck) {
      updates.visaStatus = '留学';
    } else if (/gia\s*đình|phụ\s*thuộc|家族滞在/i.test(candText)) {
      updates.visaStatus = '家族滞在';
    } else if (/định\s*trú|vĩnh\s*trú|定住者|永住者|配偶者/i.test(candText)) {
      updates.visaStatus = '永住者・定住者・配偶者';
    } else {
      const remPeriodM = candText.match(
        /(?:còn|tokutei\s*(?:còn)?|thời\s*hạn\s*(?:còn)?|残り)?\s*(\d+(?:[.,]\d+)?)\s*(?:n\b|năm|年)/i
      );
      const remYearsNum = remPeriodM ? Number(remPeriodM[1].replace(',', '.')) : 0;
      if (
        remPeriodM &&
        remYearsNum > 0 &&
        remYearsNum <= 10 &&
        /(?:tokutei|特定|còn|残り|visa|ビザ|\d+[.,]\d+\s*n\b)/i.test(candText) &&
        !/技人国|技術[・･\s]*人文|国際業務|介護福祉士|在留資格\s*[:\s]*介護/i.test(candText)
      ) {
        const yrs = remPeriodM[1].replace(',', '.');
        updates.visaStatus = `特定技能1号（残り約${yrs}年）`;
      } else if (/tokutei|特定技能/i.test(candText)) {
        updates.visaStatus = /特定技能\s*2\s*号|tokutei\s*2/i.test(candText)
          ? '特定技能2号'
          : '特定技能1号';
      }
    }
  }
  const isDhs = /\bdhs\b|du\s*học(?:\s*sinh)?|留学/i.test(
    updates.visaStatus || (!explicitVisaField.present ? candText : '')
  );

  // 8. Desired Industry (preserve explicit Japanese category verbatim; classify Vietnamese / unlabelled chat)
  const explicitIndustryField = findLabeledField(
    /^(?:希望分野|希望職種|希望業種|職種|ngành(?:\s*nghề)?(?:\s*mong\s*muốn)?)$/i
  );
  if (explicitIndustryField.value) {
    const val = explicitIndustryField.value;
    const hasJapaneseChars = /[\u3040-\u30ff\u4e00-\u9faf]/.test(val);
    if (hasJapaneseChars) {
      // Preserve explicit Japanese industry verbatim (e.g. 物流・倉庫, 介護, 飲食料品製造業)
      updates.desiredIndustry = val;
    } else if (/kaigo|điều\s*dưỡng|hộ\s*lý/i.test(val)) {
      updates.desiredIndustry = '介護';
    } else if (/ngoại\s*thực|nhà\s*hàng|quán\s*ăn|ẩm\s*thực/i.test(val)) {
      updates.desiredIndustry = '外食業';
    } else if (/chế\s*biến\s*thực\s*phẩm|thực\s*phẩm/i.test(val)) {
      updates.desiredIndustry = '飲食料品製造業';
    } else if (/xây\s*dựng/i.test(val)) {
      updates.desiredIndustry = '建設';
    } else if (/cơ\s*khí|nhà\s*máy|xưởng/i.test(val)) {
      updates.desiredIndustry = '素形材・産業機械・電気電子情報関連製造業';
    } else if (/bảo\s*dưỡng\s*ô\s*tô/i.test(val)) {
      updates.desiredIndustry = '自動車整備';
    } else if (/tài\s*xế|lái\s*xe|vận\s*tải/i.test(val)) {
      updates.desiredIndustry = '自動車運送業';
    } else if (/khách\s*sạn|lưu\s*trú/i.test(val)) {
      updates.desiredIndustry = '宿泊';
    } else if (/nông\s*nghiệp/i.test(val)) {
      updates.desiredIndustry = '農業';
    } else if (/vệ\s*sinh\s*tòa\s*nhà|building\s*clean/i.test(val)) {
      updates.desiredIndustry = 'ビルクリーニング';
    } else if (/kỹ\s*sư|phiên\s*dịch/i.test(val)) {
      updates.desiredIndustry = '技術・人文知識・国際業務（通訳・事務・管理等）';
    } else {
      updates.desiredIndustry = val;
    }
  } else if (!explicitIndustryField.present) {
    // Only infer desiredIndustry from clauses expressing job-seeking / desired future role;
    // ignore current/past work descriptions (e.g. "今私は居酒屋の仕事をやっています") unless paired with desire intent.
    const CURRENT_WORK_CLAUSE_RX =
      /(?:^|[\s、,])(?:今(?:は|まで|私は)?|現在|いま|hiện(?:\s*tại)?|trước\s*đây|đang\s*làm|từng\s*làm|làm\s*(?:việc\s*)?(?:ở|tại)|前職|以前は?|働いて(?:い|ま)|やって(?:い|ま)|勤めて(?:い|ま)|勤務して(?:い|ま)|仕事(?:を|は)(?:やって|して))/i;
    const DESIRED_INTENT_CLAUSE_RX =
      /(?:探してい|探して|希望|転職したい|転職を|やりた|働きた|応募|紹介|変えた|目指|nguyện\s*vọng|muốn\s*(?:tìm|làm|chuyển|đổi|ứng\s*tuyển)|đang\s*tìm|cần\s*tìm|xin\s*việc|mong\s*muốn)/i;
    const candClauses = candText
      .split(/(?:\r?\n|(?<=[。\.!?！？、,])|(?<=が)[、,\s]+)/)
      .map((s) => s.trim())
      .filter(Boolean);
    const industryInferenceText = candClauses
      .filter((cl) => !CURRENT_WORK_CLAUSE_RX.test(cl) || DESIRED_INTENT_CLAUSE_RX.test(cl))
      .join('\n');

    if (industryInferenceText) {
      if (/介護|特養|デイサービス|グループホーム|有料老人|shoninsha|初任者|viện de|viện có phí|kaigo|điều\s*dưỡng|hộ\s*lý/i.test(industryInferenceText)) {
        updates.desiredIndustry = '介護';
      } else if (/外食|レストラン|居酒屋|キッチン|ngoại\s*thực|nhà\s*hàng|quán\s*ăn|ẩm\s*thực|phục\s*vụ\s*bàn|bếp/i.test(industryInferenceText)) {
        updates.desiredIndustry = '外食業';
      } else if (/chế\s*biến\s*thực\s*phẩm|飲食料品|食品|bento|弁当|cơm\s*hộp|bánh\s*kẹo|thực\s*phẩm/i.test(industryInferenceText)) {
        updates.desiredIndustry = '飲食料品製造業';
      } else if (/xây\s*dựng|建設|giàn\s*giáo|cốp\s*pha|sắt\s*thép\s*xây|nội\s*thất/i.test(industryInferenceText)) {
        updates.desiredIndustry = '建設';
      } else if (/cơ\s*khí|gia\s*công\s*kim\s*loại|hàn|tiện|phay|cnc|素形材|産業機械|工場|製造|nhà\s*máy|xưởng|điện\s*tử|lắp\s*ráp/i.test(industryInferenceText)) {
        updates.desiredIndustry = '素形材・産業機械・電気電子情報関連製造業';
      } else if (/bảo\s*dưỡng\s*ô\s*tô|sửa\s*chữa\s*ô\s*tô|自動車整備/i.test(industryInferenceText)) {
        updates.desiredIndustry = '自動車整備';
      } else if (/(?:tài\s*xế|(?<!bằng\s*)lái\s*xe|vận\s*tải|ドライバー|トラック|運送|(?<!運転免許)運転)/i.test(industryInferenceText)) {
        updates.desiredIndustry = '自動車運送業';
      } else if (/khách\s*sạn|lưu\s*trú|ホテル|宿泊|フロント|buồng\s*phòng/i.test(industryInferenceText)) {
        updates.desiredIndustry = '宿泊';
      } else if (/nông\s*nghiệp|農業|trồng\s*trọt|chăn\s*nuôi/i.test(industryInferenceText)) {
        updates.desiredIndustry = '農業';
      } else if (/vệ\s*sinh\s*tòa\s*nhà|building\s*clean|ビルクリーニング|清掃|dọn\s*dẹp/i.test(industryInferenceText)) {
        updates.desiredIndustry = 'ビルクリーニング';
      } else if (/コンビニ|小売|bán\s*lẻ|siêu\s*thị/i.test(industryInferenceText)) {
        updates.desiredIndustry = 'コンビニ・小売（アルバイト）';
      } else if (/技人国|技術[・･\s]*人文|国際業務|通訳|翻訳|事務|営業|kỹ\s*sư|phiên\s*dịch/i.test(industryInferenceText)) {
        updates.desiredIndustry = '技術・人文知識・国際業務（通訳・事務・管理等）';
      }
    }
  }

  // 9. Desired Areas (respect explicit label & 要確認; do NOT leak 現住所 into desiredArea)
  const explicitAreaField = findLabeledField(
    /^(?:希望勤務エリア|希望エリア|希望勤務地|希望地域|勤務地|エリア|khu\s*vực(?:\s*mong\s*muốn)?|tỉnh\s*mong\s*muốn)$/i
  );
  if (explicitAreaField.value) {
    updates.desiredArea =
      extractPreferredAreaFromChat(explicitAreaField.value) || explicitAreaField.value;
  } else if (!explicitAreaField.present) {
    const stripAddressLines = (src: string) =>
      src
        .split(/\r?\n/)
        .filter(
          (l) =>
            !/^(?:[-・*•\s]*)?(?:現住所|住居地|住所|địa\s*chỉ|前職|日本語学校|学校名)/i.test(
              l.trim()
            )
        )
        .join('\n');
    const areaCandText = stripAddressLines(candText);
    const areaFullText = stripAddressLines(text);
    const extractedArea =
      extractPreferredAreaFromChat(areaCandText) || extractPreferredAreaFromChat(areaFullText);
    if (extractedArea) {
      updates.desiredArea = extractedArea;
    }
  }

  // 10. Certificates / Passed Exams & Experience (preserve explicit full text verbatim!)
  const explicitExamField = findLabeledField(
    /^(?:合格済み試験(?:・資格)?|合格試験|資格(?:・試験|・免許)?|保有資格|取得資格|免許(?:・資格)?|chứng\s*chỉ|bằng\s*cấp|kỳ\s*thi(?:\s*[\/／]\s*chứng\s*chỉ.*)?)$/i
  );
  if (explicitExamField.value) {
    let val = explicitExamField.value;
    if (
      (textMentionsKaigoFukushishiLicense(val) || updates.visaStatus === '介護（介護福祉士）') &&
      !/介護福祉士/.test(val)
    ) {
      val = `${val}・介護福祉士`;
    }
    updates.passedExam = val;
  } else if (!explicitExamField.present) {
    const examList: string[] = [];
    if (/shoninsha|初任者/i.test(candText) && !examList.some((x) => /初任者/.test(x))) examList.push('介護職員初任者研修修了');
    if (/jitsumusha|実務者/i.test(candText) && !examList.some((x) => /実務者/.test(x))) examList.push('介護福祉士実務者研修修了');
    if ((textMentionsKaigoFukushishiLicense(candText) || updates.visaStatus === '介護（介護福祉士）') && !examList.some((x) => /介護福祉士/.test(x))) {
      examList.push('介護福祉士');
    }
    if (
      /gino|技能評価試験|技能測定試験|特定技能[12]?号?(?:技能)?(?:評価|測定)?試験|chứng\s*chỉ\s*tokutei|đỗ\s*tay\s*nghề|senmon/i.test(
        candText
      ) && !examList.some((x) => /評価試験|測定試験|特定技能/.test(x))
    ) {
      examList.push('特定技能評価試験合格');
    }
    if (/bằng\s*lái|gplx|免許/i.test(candText) && !examList.some((x) => /免許/.test(x))) examList.push('運転免許');
    if (updates.jlpt && /^N[1-5]$/.test(updates.jlpt) && !examList.some((x) => x.includes(updates.jlpt!))) {
      examList.push(`JLPT ${updates.jlpt}`);
    } else if (updates.jlpt === 'JFT' && !examList.some((x) => /JFT/i.test(x))) {
      examList.push('JFT-Basic');
    }
    if (examList.length > 0) {
      updates.passedExam = examList.join('・');
    }
  }

  const explicitJapanExpVal = extractLabeledValue(
    /^(?:日本での職歴(?:・経験(?:・資格詳細)?)?|職歴|経験詳細|kinh\s*nghiệm(?:\s*&\s*bằng\s*cấp.*)?)$/i
  );
  if (explicitJapanExpVal) {
    updates.japanExperience = explicitJapanExpVal;
  } else {
    const expParts: string[] = [];
    if (/(?:chưa\s*(?:có\s*)?(?:kn|kinh\s*nghiệm)|chưa\s*từng\s*làm|mới\s*sang\s*chưa\s*làm|未経験)/i.test(candText)) {
      expParts.push(uiLang === 'jp' ? '未経験' : 'Chưa có kinh nghiệm');
    } else {
      const knMatch =
        candText.match(/(?:kn|kinh\s*nghiệm|経験)\s*(\d+(?:[.,]\d+)?)\s*(?:n\b|năm|年)/i) ||
        candText.match(/(\d+(?:[.,]\d+)?)\s*(?:năm|年)\s*(?:kn|kinh\s*nghiệm|経験)/i);
      if (knMatch) {
        const yrs = knMatch[1].replace(',', '.');
        expParts.push(uiLang === 'jp' ? `実務経験${yrs}年` : `Kinh nghiệm ${yrs} năm`);
      }
    }
    if (/kaigo năm cuối|năm cuối/i.test(candText)) {
      expParts.push(uiLang === 'jp' ? '介護実習最終年' : 'Đang là Kaigo năm cuối');
    }
    const facilities: string[] = [];
    if (/viện\s*de\b|デイサービス|デイ\b/i.test(candText)) facilities.push('デイサービス');
    if (/viện\s*có\s*phí|有料老人ホーム|有料/i.test(candText)) facilities.push('有料老人ホーム');
    if (/tokuyou|特別養護老人ホーム|特養/i.test(candText)) facilities.push('特別養護老人ホーム');
    if (/group\s*home|グループホーム|GH\b/i.test(candText)) facilities.push('グループホーム');
    if (/rouken|老健/i.test(candText)) facilities.push('老健');
    if (facilities.length > 0) {
      expParts.push(`施設経験：${facilities.join('・')}`);
    }
    const currentWorkClauses = candText
      .split(/(?:\r?\n|(?<=[。\.!?！？、,])|(?<=が)[、,\s]+)/)
      .map((s) => s.trim())
      .filter(
        (cl) =>
          cl.length >= 4 &&
          cl.length <= 120 &&
          /(?:今(?:は|まで|私は)?|現在|いま|hiện(?:\s*tại)?|đang\s*làm|từng\s*làm|前職|以前は?|働いて(?:い|ま)|やって(?:い|ま)|勤めて(?:い|ま)|勤務して(?:い|ま)|仕事(?:を|は)(?:やって|して))/i.test(
            cl
          ) &&
          !/(?:探してい|探して|希望|転職したい|nguyện\s*vọng|muốn\s*(?:tìm|chuyển)|đang\s*tìm)/i.test(cl)
      );
    for (const cw of currentWorkClauses.slice(0, 2)) {
      if (!expParts.some((p) => p.includes(cw))) {
        expParts.push(cw);
      }
    }
    if (upcomingExamNote) {
      expParts.push(upcomingExamNote);
    }
    if (expParts.length > 0) {
      updates.japanExperience = expParts.join('／');
    }
  }

  // 10b. School Name, Graduation date & Available startDate (current year = 2026)
  const explicitSchoolVal = extractLabeledValue(/^(?:日本語学校(?:・専門学校名)?|学校名|専門学校名|trường(?:\s*tiếng\s*nhật)?)$/i);
  if (explicitSchoolVal) updates.schoolName = explicitSchoolVal;
  const explicitGradVal = extractLabeledValue(/^(?:卒業予定|dự\s*kiến\s*tốt\s*nghiệp)$/i);
  if (explicitGradVal) updates.graduationDate = explicitGradVal;
  const explicitStartDateField = findLabeledField(
    /^(?:入社可能時期|入社時期|勤務開始時期|入社希望|勤務開始|thời\s*điểm\s*nhận\s*việc|thời\s*gian\s*(?:vào\s*làm|đi\s*làm|nhận\s*việc))$/i
  );

  const CURRENT_CRM_YEAR = 2026;
  if (explicitStartDateField.value) {
    updates.startDate = explicitStartDateField.value;
  } else if (!explicitStartDateField.present) {
    const gradNextYearM =
      candText.match(
        /(?:k[ìi]\s*)?tháng\s*(\d{1,2})\s*(?:[\/\-]\s*(20\d{2})|(?:năm\s*sau|sang\s*năm)|(năm\s*nay))?\s*(?:là\s*)?(?:tốt\s*nghiệp|ra\s*trường)/i
      ) ||
      candText.match(
        /(?:tốt\s*nghiệp|ra\s*trường)\s*(?:vào\s*)?(?:k[ìi]\s*)?tháng\s*(\d{1,2})\s*(?:[\/\-]\s*(20\d{2})|(?:năm\s*sau|sang\s*năm)|(năm\s*nay))?/i
      );
    const gradJpM = candText.match(/(20\d{2})年(\d{1,2})月(?:卒業|卒予定)/);
    if (gradNextYearM) {
      const gMonth = Math.min(12, Math.max(1, Number(gradNextYearM[1])));
      const explicitYr = gradNextYearM[2] ? Number(gradNextYearM[2]) : 0;
      const isNextYr = /năm\s*sau|sang\s*năm/i.test(gradNextYearM[0]);
      const isThisYr = /năm\s*nay/i.test(gradNextYearM[0]);
      const gYear = explicitYr
        ? explicitYr
        : isNextYr
        ? CURRENT_CRM_YEAR + 1
        : isThisYr
        ? CURRENT_CRM_YEAR
        : gMonth <= 11
        ? CURRENT_CRM_YEAR + 1
        : CURRENT_CRM_YEAR;
      updates.graduationDate = updates.graduationDate || `${gYear}-${String(gMonth).padStart(2, '0')}`;
      const startMonth = (gMonth % 12) + 1;
      const startYear = gMonth === 12 ? gYear + 1 : gYear;
      updates.startDate =
        uiLang === 'jp'
          ? `${startYear}年${startMonth}月以降（${gYear}年${gMonth}月卒業見込）`
          : `${startYear}年${startMonth}月以降（sau tốt nghiệp tháng ${gMonth}/${gYear}）`;
    } else if (gradJpM) {
      const gYear = Number(gradJpM[1]);
      const gMonth = Math.min(12, Math.max(1, Number(gradJpM[2])));
      updates.graduationDate = updates.graduationDate || `${gYear}-${String(gMonth).padStart(2, '0')}`;
      const startMonth = (gMonth % 12) + 1;
      const startYear = gMonth === 12 ? gYear + 1 : gYear;
      updates.startDate =
        uiLang === 'jp'
          ? `${startYear}年${startMonth}月以降（${gYear}年${gMonth}月卒業見込）`
          : `${startYear}年${startMonth}月以降（sau tốt nghiệp tháng ${gMonth}/${gYear}）`;
    } else if (/即日|làm\s*ngay|đi\s*làm\s*luôn/i.test(candText)) {
      updates.startDate = '即日可能';
    }
  }

  // 11. Salary expectation & housing / night-shift lines
  const explicitSalaryVal = extractLabeledValue(/^(?:給与希望(?:・交渉ライン)?|希望給与|給料|lương\s*kỳ\s*vọng.*)$/i);
  const nonStructuredCandidateLines = candidateLines.filter(
    (l) => !/^[^\n:：]{1,50}[:：]\s*/.test(l)
  );
  if (explicitSalaryVal) {
    updates.salaryExpectation = explicitSalaryVal;
  } else {
    const salaryLines = nonStructuredCandidateLines.filter((l) =>
      /(?:lương|thực\s*nhận|cơ\s*bản|trừ\s*nhà|tiền\s*nhà|ký\s*túc|ca\s*đêm|yakin|jikyu|時給|手取り|基本給|総支給|寮|夜勤|\d+\s*(?:man|vạn|yên|円|万円))/i.test(
        l
      )
    );
    if (salaryLines.length > 0) {
      updates.salaryExpectation = Array.from(new Set(salaryLines)).slice(0, 3).join(' | ');
    }
  }

  // 12. Conversion Goal / Need & Job Change Reason (転職理由)
  const explicitJobChangeReasonVal = extractLabeledValue(
    /^(?:転職の?理由|退職理由|離職理由|lý\s*do\s*(?:chuyển\s*việc|nghỉ\s*việc|đổi\s*việc))$/i
  );
  if (explicitJobChangeReasonVal) {
    updates.jobChangeReason = normalizeJobChangeReason(explicitJobChangeReasonVal);
  }

  const explicitGoalVal = extractLabeledValue(
    /^(?:転職・在留資格変更の目的(?:・希望条件)?|目的|nhu\s*cầu(?:\s*&\s*mục\s*tiêu.*)?)$/i
  );
  if (explicitGoalVal) {
    updates.conversionGoal = explicitGoalVal;
  } else {
    const goalLines = nonStructuredCandidateLines.filter((l) =>
      /(?:mục\s*tiêu|nhu\s*cầu|tìm\s*(?:công\s*ty|đơn|việc|baito)|chuyển\s*(?:đổi|visa|việc|công\s*ty|sang\s*tokutei)|nguyện\s*vọng|希望|転職)/i.test(
        l
      )
    );
    if (goalLines.length > 0) {
      updates.conversionGoal = Array.from(new Set(goalLines)).slice(0, 3).join(' | ');
    } else if (isDhs) {
      updates.conversionGoal =
        uiLang === 'jp'
          ? '留学生（特定技能への在留資格変更希望）'
          : 'Du học sinh tìm đơn chuyển đổi sang visa Tokutei Ginou';
    }
  }

  if (!updates.jobChangeReason) {
    const reasonHintSource = [
      explicitGoalVal,
      updates.conversionGoal,
      ...nonStructuredCandidateLines,
    ]
      .filter(Boolean)
      .join(' ');
    if (reasonHintSource) {
      const mappedReason = normalizeJobChangeReason(reasonHintSource);
      if (mappedReason && mappedReason !== reasonHintSource.replace(/\s+/g, ' ').trim()) {
        updates.jobChangeReason = mappedReason;
      }
    }
  }

  // 13. Mendan / Interview (ignore hypothetical / question / example lines!)
  const scheduledLines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(
      (l) =>
        l &&
        !/[?？]|ví\s*dụ|\bvd\s*:|例\s*[:：]|nếu\s+|chưa\s*chốt|khi\s*nào\s*tiện|dự\s*kiến\s*hỏi/i.test(
          l
        )
    )
    .join('\n');

  const mendanDateM = scheduledLines.match(
    /(?:mendan|面談)[^\n\d]{0,15}(\d{4}[年\/\-]\d{1,2}[月\/\-]\d{1,2}|\d{1,2}[月\/]\d{1,2}日?)(?:[^\n\d]{0,12}(\d{1,2}[:h]\d{2}))?/i
  ) || scheduledLines.match(
    /(\d{4}[年\/\-]\d{1,2}[月\/\-]\d{1,2}|\d{1,2}[月\/]\d{1,2}日?)\s*(?:lúc\s*(\d{1,2}[:h]\d{2})\s*)?(?:に|の)?\s*(?:面談|mendan)/i
  );
  if (mendanDateM) {
    const ts = parseFlexibleDateToTimestamp(mendanDateM[1], CURRENT_CRM_YEAR);
    if (ts > 0) {
      const timePart = (mendanDateM[2] || '').replace('h', ':');
      updates.mendanDate = timePart
        ? `${formatTimestampToIso(ts)} ${timePart.padStart(5, '0')}`
        : formatTimestampToIso(ts);
    }
  }

  const interviewDateM = scheduledLines.match(
    /(?:phỏng\s*vấn|pv|面接)[^\n\d]{0,15}(\d{4}[年\/\-]\d{1,2}[月\/\-]\d{1,2}|\d{1,2}[月\/]\d{1,2}日?)(?:[^\n\d]{0,12}(\d{1,2}[:h]\d{2}))?/i
  );
  if (interviewDateM) {
    const ts = parseFlexibleDateToTimestamp(interviewDateM[1], CURRENT_CRM_YEAR);
    if (ts > 0) {
      const timePart = (interviewDateM[2] || '').replace('h', ':');
      updates.interviewDate = timePart
        ? `${formatTimestampToIso(ts)} ${timePart.padStart(5, '0')}`
        : formatTimestampToIso(ts);
    }
  }

  if (!explicitProgressVal) {
    if (/他社内定|他社決定|đậu\s*công\s*ty\s*khác/i.test(scheduledLines)) {
      updates.progressStatus = '他社内定・支援終了';
    } else if (
      /内定(?:決定|が出|いただ|もら|獲得|承諾)/.test(scheduledLines) &&
      !/内定.{0,4}(?:ない|無|まだ|未|目指|欲)/.test(scheduledLines)
    ) {
      updates.progressStatus = '内定';
    } else if (/2次面接/.test(scheduledLines)) updates.progressStatus = '2次面接予定';
    else if (/1次面接|面接予定|面接決ま/.test(scheduledLines)) updates.progressStatus = '1次面接予定';
    else if (/面談した|面談済|面談終了/.test(scheduledLines)) updates.progressStatus = '面談済み';
    else if (/面談調整|日程調整/.test(scheduledLines)) updates.progressStatus = '面談調整中';
  }

  const explicitProposedComp = extractLabeledValue(/^(?:提案先企業|công\s*ty\s*đang\s*đề\s*xuất)$/i);
  const explicitPropDate = extractLabeledValue(/^(?:提案した日|提案日)$/i);
  if (explicitPropDate) {
    updates.proposalDate = normalizeExtractedDateYmd(explicitPropDate);
  }
  if (explicitProposedComp) {
    updates.proposedCompany = explicitProposedComp;
  } else if (!explicitPrevCompField.present) {
    const compM = text.match(/([^\s、。,\n]+(?:株式会社|有限会社|医療法人|社会福祉法人))/);
    if (compM) updates.proposedCompany = compM[1];
  }

  // Preserve verbatim in negotiationLog, and build a concise <=4-5 bullet summary in memoLine
  // Strict language isolation: when uiLang === 'jp', ZERO Vietnamese words anywhere in generated labels!
  const missingLegalNote =
    !updates.name && updates.fbName
      ? uiLang === 'jp'
        ? `[本名未登録（FB表示名：${updates.fbName}）]\n`
        : `[Chưa có họ tên khai sinh — mới ghi nhận tên FB: ${updates.fbName}]\n`
      : '';
  updates.negotiationLog =
    uiLang === 'jp'
      ? `[${todayIso} 原文メモ]\n${missingLegalNote}${rawOriginalText}`
      : `[${todayIso} Ghi chú nguyên văn]\n${missingLegalNote}${rawOriginalText}`;

  const summaryBullets: string[] = [];
  const labelPerson = updates.name || updates.fbName;
  if (labelPerson) {
    summaryBullets.push(
      uiLang === 'jp'
        ? `• 候補者名: ${labelPerson}${updates.nationality ? `（${updates.nationality}）` : ''}`
        : `• Ứng viên: ${labelPerson}${updates.nationality ? ` (${updates.nationality})` : ''}`
    );
  }
  if (updates.desiredIndustry || updates.desiredArea) {
    summaryBullets.push(
      uiLang === 'jp'
        ? `• 希望職種: ${[updates.desiredIndustry, updates.desiredArea].filter(Boolean).join(' · ')}`
        : `• Nguyện vọng: ${[updates.desiredIndustry, updates.desiredArea].filter(Boolean).join(' · ')}`
    );
  }
  if (updates.visaStatus || updates.jlpt) {
    summaryBullets.push(
      uiLang === 'jp'
        ? `• ビザ・日本語: ${[updates.visaStatus, updates.jlpt].filter(Boolean).join(' · ')}${
            updates.visaExpiry ? `（期限 ${updates.visaExpiry}）` : ''
          }`
        : `• Visa / Tiếng Nhật: ${[updates.visaStatus, updates.jlpt].filter(Boolean).join(' · ')}${
            updates.visaExpiry ? ` (Hạn ${updates.visaExpiry})` : ''
          }`
    );
  }
  if (updates.conversionGoal) {
    const cleanGoal =
      uiLang === 'jp'
        ? updates.conversionGoal.replace(/\s+/g, ' ').slice(0, 120)
        : updates.conversionGoal.slice(0, 120);
    summaryBullets.push(
      uiLang === 'jp' ? `• 希望条件・備考: ${cleanGoal}` : `• Mục tiêu: ${cleanGoal}`
    );
  } else if (candidateLines.length > 0) {
    summaryBullets.push(
      uiLang === 'jp'
        ? `• 希望条件・備考: ${candidateLines[0].slice(0, 120)}`
        : `• Ghi chú chính: ${candidateLines[0].slice(0, 120)}`
    );
  }
  if (updates.mendanDate || updates.interviewDate) {
    summaryBullets.push(
      uiLang === 'jp'
        ? `• 面談・面接予定: ${updates.interviewDate || updates.mendanDate}`
        : `• Lịch hẹn: ${updates.interviewDate || updates.mendanDate}`
    );
  }
  updates.memoLine =
    summaryBullets.length > 0
      ? `【要点 ${todayIso}】\n${summaryBullets.slice(0, 5).join('\n')}`
      : `【要点 ${todayIso}】\n${text.slice(0, 180)}`;
  return updates;
};

export const SHARED_MENDAN_BOOKING_URL = 'https://calendar.app.google/rvNkHiyTWbWxD8pEA';

export const buildSmartReplyMessages = (
  person: Partial<Candidate> = {},
  scenario: ReplyScenario = 'first_mendan',
  kyujins: KyujinCompany[] = [],
  _mendanBookingUrl: string = SHARED_MENDAN_BOOKING_URL
): { vi: string; jp: string; en: string; mm: string } => {
  void _mendanBookingUrl;
  const isIdLikeLabel = (raw?: string | null): boolean => {
    const s = String(raw || '').trim();
    if (!s) return true;
    if (isInvalidDisplayName(s)) return true;
    const kId = String(person.kintoneId || '').trim();
    if (kId && s.toLowerCase() === kId.toLowerCase()) return true;
    if (/^(?:ENT|KNT|ID|NO|CAND|USR)[-_#]?\s*\d{3,}$/i.test(s)) return true;
    return false;
  };
  const validLegal = !isIdLikeLabel(person.name) ? String(person.name || '').trim() : '';
  const validFb = !isIdLikeLabel(person.fbName) ? String(person.fbName || '').trim() : '';
  const rawName = validLegal || validFb;
  const nameVi = rawName || 'bạn';
  const nameJp = rawName ? `${rawName}さん` : 'ご担当者様';
  const nameEn = rawName || 'there';
  const nameMm = rawName || 'မိတ်ဆွေ';

  const missing = getMissingInfoForCandidate(person);
  const matches = findMatchingKyujinsForCandidate(person, kyujins);
  const topMatch = matches[0];
  const rawComp = getEffectiveProposedCompany(person) || topMatch?.company?.companyName || '';
  const proposedCompVi = rawComp || 'quý công ty';
  const proposedCompJp = rawComp || '企業様';
  const proposedCompEn = rawComp || 'the company';
  const proposedCompMm = rawComp || 'ကုမ္ပဏီ';

  const mendanInfo = extractNormalizedMendanInfo(person);
  const rawDateText = mendanInfo.dateLabel || person.mendanDate || '';
  const dateTextVi = rawDateText || 'sắp tới';
  const dateTextJp = rawDateText || '近日中';
  const dateTextEn = rawDateText || 'soon';
  const dateTextMm = rawDateText || 'မကြာမီ';

  const desiredIndustryJp = String(person.desiredIndustry || '').trim() || 'ご希望職種（特定技能）';
  const desiredAreaJp = String(person.desiredArea || '').trim() || 'ご希望エリア';
  const desiredIndustryVi = String(person.desiredIndustry || '').trim() || 'ngành bạn mong muốn';
  const desiredAreaVi = String(person.desiredArea || '').trim() || 'khu vực bạn mong muốn';
  const proxyName = String(person.proxyContactName || '').trim();
  const rawPtPartnerName = String(
    person.ptPartnerName || (person.contactChannelType === 'pt_partner' ? proxyName : '') || ''
  ).trim();
  const isPtPartnerRoute =
    person.contactChannelType === 'pt_partner' ||
    ((!person.contactChannelType) && (person.channel === 'pt' || Boolean(rawPtPartnerName)));
  const ptBaseName = rawPtPartnerName.replace(/[様さん]+$/, '').trim();
  const ptJp = ptBaseName ? `${ptBaseName}様` : 'PTパートナー様';
  const ptVi = ptBaseName || 'đối tác PT';
  const ptEn = ptBaseName || 'Partner';
  const ptMm = ptBaseName || 'PT မိတ်ဆွေ';
  const ptCandJp = rawName ? `${rawName}様` : '候補者様';
  const ptCandVi = rawName || 'ứng viên';
  const ptCandEn = rawName || 'the candidate';
  const ptCandMm = rawName || 'ကိုယ်စားလှယ်';

  const missingVi =
    missing.length > 0
      ? `\nĐể chuẩn bị hồ sơ (CV / Rirekisho) và chọn đơn tốt nhất cho bạn, bạn cho mình xin thêm các thông tin sau nhé:\n${missing
          .map((m) => `・${m.vi}`)
          .join('\n')}`
      : '';
  const missingJp =
    missing.length > 0
      ? `\n履歴書作成および最適な求人ご案内のため、以下の点も教えていただけますでしょうか。\n${missing
          .map((m) => `・${m.ja}`)
          .join('\n')}`
      : '';
  const missingEn =
    missing.length > 0
      ? `\nTo prepare your resume (Rirekisho) and match the best job offers, could you please share:\n${missing
          .map((m) => `・${m.en}`)
          .join('\n')}`
      : '';
  const missingMm =
    missing.length > 0
      ? `\nCV ဖောင်ပြင်ဆင်ရန်နှင့် အသင့်တော်ဆုံး အလုပ်အကိုင်များ ရွေးချယ်ပေးနိုင်ရန် အောက်ပါအချက်အလက်များကို ပေးပို့ပေးပါခင်ဗျာ/ရှင် -\n${missing
          .map((m) => `・${m.en}`)
          .join('\n')}`
      : '';

  const missingPtVi =
    missing.length > 0
      ? `\nĐể hoàn thiện hồ sơ (Rirekisho) và chọn đơn phù hợp nhất cho ${ptCandVi}, nhờ ${ptVi} hỗ trợ hỏi/bổ sung giúp mình các thông tin còn thiếu sau nhé:\n${missing
          .map((m) => `・${m.vi}`)
          .join('\n')}`
      : '';
  const missingPtJp =
    missing.length > 0
      ? `\n履歴書作成および最適な求人ご案内のため、以下の不足情報をご確認・ご共有いただけますでしょうか。\n${missing
          .map((m) => `・${m.ja}`)
          .join('\n')}`
      : '';
  const missingPtEn =
    missing.length > 0
      ? `\nTo prepare the resume (Rirekisho) and match the best openings for ${ptCandEn}, could you please share:\n${missing
          .map((m) => `・${m.en}`)
          .join('\n')}`
      : '';
  const missingPtMm =
    missing.length > 0
      ? `\n${ptCandMm} အတွက် CV ပြင်ဆင်ရန်နှင့် အသင့်တော်ဆုံးအလုပ်များ ရွေးချယ်နိုင်ရန် အောက်ပါအချက်အလက်များကို ပေးပို့ပေးပါခင်ဗျာ/ရှင် -\n${missing
          .map((m) => `・${m.en}`)
          .join('\n')}`
      : '';

  if (scenario === 'missing_info_request') {
    const listVi = missing.length > 0 ? missing.map((m) => `・${m.vi}`).join('\n') : '・SĐT / Trình độ JLPT / Hạn thẻ ngoại kiều';
    const listJp = missing.length > 0 ? missing.map((m) => `・${m.ja}`).join('\n') : '・電話番号 / 日本語レベル / 在留期限';
    const listEn = missing.length > 0 ? missing.map((m) => `・${m.en}`).join('\n') : '・Phone / JLPT / Residence card expiry';
    const listMm = listEn;
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, cảm ơn bạn đã luôn đồng hành hỗ trợ!\nVề hồ sơ của bạn ${ptCandVi} do bên bạn giới thiệu, để chuẩn bị Rirekisho và tiến cử đơn nhanh nhất, nhờ ${ptVi} hỏi/gửi giúp mình các thông tin còn thiếu sau nhé:\n${listVi}\n\nCó thể gửi tin nhắn hoặc ảnh mặt trước thẻ ngoại kiều của ứng viên cũng được ạ!`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}の件ですが、履歴書作成および最適な求人提案を進めるため、以下の不足情報をご確認・ご共有いただけますでしょうか。\n${listJp}\n\nメッセージまたは在留カードのお写真をお送りいただければすぐに対応いたします！`,
        en: `Hello ${ptEn}, thank you as always for your partnership!\nRegarding ${ptCandEn} whom you introduced, could you please share the missing details below so we can prepare their Rirekisho and proceed with job matching?\n${listEn}`,
        mm: `မင်္ဂလာပါ ${ptMm}! အမြဲတမ်းပူးပေါင်းဆောင်ရွက်ပေးသည့်အတွက် ကျေးဇူးတင်ပါသည်။\nမိတ်ဆက်ပေးထားသော ${ptCandMm} ၏ CV ပြင်ဆင်ရန်နှင့် အလုပ်တင်ပေးနိုင်ရန် လိုအပ်နေသော အောက်ပါအချက်အလက်များကို ပေးပို့ပေးပါခင်ဗျာ/ရှင် -\n${listMm}`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Để mình lọc chính xác 3 đơn hàng lương tốt và hỗ trợ làm Rirekisho gửi công ty cho bạn nhanh nhất, bạn bổ sung giúp mình mấy thông tin còn thiếu sau nhé:\n${listVi}\n\nBạn nhắn ngắn gọn hoặc chụp ảnh mặt trước thẻ ngoại kiều (che số thẻ nếu muốn) gửi mình cũng được nha!`,
      jp: `${nameJp}、こんにちは！ご希望に合う求人のご提案と履歴書作成を進めるため、不足している以下の情報をお送りいただけますでしょうか。\n${listJp}\n\nメッセージまたは在留カードのお写真でお知らせいただければすぐに対応いたします！`,
      en: `Hello ${nameEn}! To match the best job openings and prepare your resume quickly, could you please share the missing details below:\n${listEn}`,
      mm: `မင်္ဂလာပါ ${nameMm}! သင့်အတွက် အသင့်တော်ဆုံး အလုပ်အကိုင်များ ရှာဖွေပေးပြီး ကိုယ်ရေးရာဇဝင် (CV) အမြန်ဆုံး ပြင်ဆင်နိုင်ရန် လိုအပ်နေသော အောက်ပါအချက်အလက်များကို ပေးပို့ပေးပါဦးခင်ဗျာ/ရှင် -\n${listMm}\n\nမက်ဆေ့ချ်ဖြင့်ဖြစ်စေ၊ နေထိုင်ခွင့်ကတ် (Zairyu Card) အရှေ့ခြမ်းဓာတ်ပုံဖြင့်ဖြစ်စေ ပေးပို့နိုင်ပါသည်။`,
    };
  }

  if (scenario === 'post_interview_followup') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, cảm ơn bạn đã hỗ trợ!\nVề buổi phỏng vấn của bạn ${ptCandVi} với ${proposedCompVi} (${dateTextVi}) vừa rồi, không biết phản hồi của ứng viên thế nào rồi ạ?\nNếu ${ptCandVi} có nhận xét hay băn khoăn gì về công việc/lương thưởng, nhờ ${ptVi} trao đổi giúp để mình phối hợp với công ty nhé!`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}の${proposedCompJp}との面接（${dateTextJp}）の感触はいかがでしょうか。\nご本人様のご感想や懸念点などがございましたら、ぜひお知らせください。結果確認や次のステップに向けて引き続き連携できれば幸いです！`,
        en: `Hello ${ptEn}, thank you for your support!\nHow did ${ptCandEn} feel about the interview with ${proposedCompEn} (${dateTextEn})? Please share any feedback from the candidate so we can coordinate the next steps.`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} ၏ ${proposedCompMm} နှင့် အင်တာဗျူး (${dateTextMm}) အခြေအနေ ဘယ်လိုရှိပါသလဲ?\nကိုယ်စားလှယ်၏ သဘောထားနှင့် မေးမြန်းလိုသည်များရှိပါက ပြန်လည်မျှဝေပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Buổi phỏng vấn với ${proposedCompVi} (${dateTextVi}) vừa rồi thế nào bạn ơi?\nBạn thấy không khí công ty, nội dung công việc và mức lương phía công ty chia sẻ có phù hợp với kỳ vọng của bạn không? Có điều gì băn khoăn cứ nhắn thật lòng cho mình để mình trao đổi thêm với công ty hoặc tính phương án tốt nhất cho bạn nhé!`,
      jp: `${nameJp}、お疲れ様でした！${proposedCompJp}との面接（${dateTextJp}）はいかがでしたでしょうか？\n業務内容や給与条件・職場の雰囲気など、ご感想や気になる点がございましたら遠慮なくお聞かせください。結果連絡や次のステップに向けてしっかりサポートいたします！`,
      en: `Hello ${nameEn}! How did your interview with ${proposedCompEn} (${dateTextEn}) go? Please let me know your thoughts on the role, salary, and workplace so I can support your next steps!`,
      mm: `မင်္ဂလာပါ ${nameMm}! ${proposedCompMm} နှင့် အင်တာဗျူး (${dateTextMm}) အဆင်ပြေခဲ့ပါသလား?\nအလုပ်အကြောင်းအရာ၊ လစာနှင့် လုပ်ငန်းခွင်အခြေအနေများအပေါ် သင့်အမြင်နှင့် စိုးရိမ်ပူပန်မှုများရှိပါက ပွင့်ပွင့်လင်းလင်း ပြောပြပေးပါနော်။ ရလဒ်စောင့်ဆိုင်းခြင်းနှင့် နောက်တစ်ဆင့်အတွက် အကောင်းဆုံး ကူညီဆောင်ရွက်ပေးပါမည်။`,
    };
  }

  if (scenario === 'recommend_job') {
    const jobBlockVi =
      matches.length > 0
        ? matches
            .slice(0, 3)
            .map(({ company, slot, score }, i) => `--- 【Đơn gợi ý #${i + 1} | Độ khớp ${score}%】 ---\n${buildAnonymousJobPostText(company, slot, 'vi')}`)
            .join('\n\n')
        : `Ngành ${person.desiredIndustry || 'Tokutei'} lương tốt, hỗ trợ hồ sơ chuyển việc trọn gói.`;

    const jobBlockJp =
      matches.length > 0
        ? matches
            .slice(0, 3)
            .map(({ company, slot, score }, i) => `--- 【おすすめ求人 #${i + 1} | マッチ度 ${score}%】 ---\n${buildAnonymousJobPostText(company, slot, 'jp')}`)
            .join('\n\n')
        : `${person.desiredIndustry || '特定技能'}の好条件求人がございます。`;

    const jobBlockEn =
      matches.length > 0
        ? matches
            .slice(0, 3)
            .map(
              ({ company, slot, score }, i) =>
                `[Job ${i + 1} (${score}% match)] ${slot.employmentType || 'Tokutei Ginou'} / ${slot.industry || 'Specified Skilled Worker'} / Area: ${anonymizeKyujinTextForCandidate(
                  formatPublicArea(slot.area),
                  company,
                  slot,
                  'en'
                )} / Salary: ${slot.salary || 'Negotiable'} / Housing: ${slot.housingSupport || 'Check details'}`
            )
            .join('\n')
        : `We have great Tokutei Ginou openings in ${person.desiredIndustry || 'your field'}.`;

    const jobBlockMm =
      matches.length > 0
        ? matches
            .slice(0, 3)
            .map(
              ({ company, slot, score }, i) =>
                `[အလုပ်နံပါတ် #${i + 1} (${score}% ကိုက်ညီ)] ${slot.industry || 'Tokutei'} | နေရာ: ${anonymizeKyujinTextForCandidate(
                  formatPublicArea(slot.area),
                  company,
                  slot,
                  'en'
                )} | လစာ: ${slot.salary || 'ညှိနှိုင်း'} | အဆောင်: ${slot.housingSupport || 'မေးမြန်းနိုင်'}`
            )
            .join('\n')
        : `${person.desiredIndustry || 'Tokutei'} နယ်ပယ်တွင် လစာကောင်းသော အလုပ်အကိုင်များ ရှိပါသည်။`;

    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, cảm ơn bạn đã luôn hỗ trợ!\nVề bạn ${ptCandVi} do bên bạn giới thiệu, mình xin gửi 3 đơn phù hợp nhất hiện tại (ẩn tên công ty trước phỏng vấn) để ${ptVi} chuyển tiếp cho ứng viên xem trước nhé:\n\n${jobBlockVi}\n${missingPtVi}\nNếu ${ptCandVi} chọn được đơn nào thì nhắn lại giúp mình để sắp xếp phỏng vấn sớm ạ!`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}の件ですが、ご希望条件に合う求人3件をご案内いたします（選考前のため企業名は非公開です）。ご本人様へご共有いただけますでしょうか。\n\n${jobBlockJp}\n${missingPtJp}\nご興味のある求人がございましたら番号をお知らせいただけますと幸いです！`,
        en: `Hello ${ptEn}, thank you for your partnership!\nRegarding ${ptCandEn}, here are the top 3 matching openings to share with the candidate:\n\n${jobBlockEn}\n${missingPtEn}\nPlease let us know which opening they prefer!`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} အတွက် အကိုက်ညီဆုံး အလုပ်အကိုင် ၃ ခုကို ပေးပို့လိုက်ပါသည် (အင်တာဗျူးမတိုင်မီ ကုမ္ပဏီအမည်ကို လျှို့ဝှက်ထားပါသည်)။ ကိုယ်စားလှယ်ထံသို့ မျှဝေပေးပါခင်ဗျာ/ရှင် -\n\n${jobBlockMm}\n${missingPtMm}\nစိတ်ဝင်စားသော အလုပ်နံပါတ်ရှိပါက ပြန်လည်အကြောင်းကြားပေးပါနော်!`,
      };
    }

    return {
      vi: `Chào ${nameVi}! Dựa theo hồ sơ của bạn, mình gửi 3 đơn phù hợp nhất hiện tại (ẩn danh tên công ty trước khi phỏng vấn):\n\n${jobBlockVi}\n${missingVi}\nNếu bạn ưng đơn số mấy, nhắn lại cho mình để mình gửi lịch phỏng vấn sớm nhất nhé!`,
      jp: `${nameJp}、こんにちは！ご希望条件に合う求人3件をご案内いたします（選考前のため企業名は非公開です）。\n\n${jobBlockJp}\n${missingJp}\n気になる求人がございましたら番号をお知らせください！`,
      en: `Hello ${nameEn}! Here are the top matching openings for your profile:\n\n${jobBlockEn}\n${missingEn}\nPlease let me know which one interests you!`,
      mm: `မင်္ဂလာပါ ${nameMm}! သင့်ကိုယ်ရေးအချက်အလက်နှင့် အကိုက်ညီဆုံး အလုပ်အကိုင် ၃ ခုကို ပေးပို့လိုက်ပါသည် (အင်တာဗျူးမတိုင်မီ ကုမ္ပဏီအမည်ကို လျှို့ဝှက်ထားပါသည်) -\n\n${jobBlockMm}\n${missingMm}\nစိတ်ဝင်စားသော အလုပ်နံပါတ်ရှိပါက ပြန်လည်ပြောပြပေးပါနော်!`,
    };
  }

  if (scenario === 'remind_interview') {
    const rawEffectiveComp = String(getEffectiveProposedCompany(person) || '').trim();
    const isNonCompanyPlaceholder =
      !rawEffectiveComp ||
      /^(?:フリー人材|未定|要確認|なし|無|なし（.*）|—|-|--)$/i.test(rawEffectiveComp) ||
      rawEffectiveComp.includes('フリー人材');
    const confirmedCompany = isNonCompanyPlaceholder ? '' : rawEffectiveComp;
    const rawInterviewDate = String(person.interviewDate || '').trim();
    const interviewStageStatuses = new Set(['面接調整中', '1次面接予定', '2次面接予定']);
    const isEnterpriseInterview =
      Boolean(rawInterviewDate) ||
      (Boolean(confirmedCompany) &&
        interviewStageStatuses.has(String(person.progressStatus || '').trim()));

    if (isEnterpriseInterview) {
      const ivDateRaw = rawInterviewDate || mendanInfo.dateLabel || person.mendanDate || '';
      const ivDateVi = ivDateRaw || 'sắp tới';
      const ivDateJp = ivDateRaw || '近日中';
      const ivDateEn = ivDateRaw || 'soon';
      const ivDateMm = ivDateRaw || 'မကြာမီ';
      const ivCompVi = confirmedCompany || 'quý công ty';
      const ivCompJp = confirmedCompany || '応募先企業様';
      const ivCompEn = confirmedCompany || 'the company';
      const ivCompMm = confirmedCompany || 'ကုမ္ပဏီ';

      if (isPtPartnerRoute) {
        return {
          vi: `Chào ${ptVi}, nhờ bạn nhắc giúp lịch phỏng vấn doanh nghiệp sắp tới của bạn ${ptCandVi} nhé:\n・Thời gian: ${ivDateVi}\n・Công ty phỏng vấn: ${ivCompVi}\n\nNhờ ${ptVi} nhắn bạn ấy chuẩn bị mạng ổn định, trang phục gọn gàng và vào trước 5–10 phút giúp mình nha! Nếu cần đổi lịch phỏng vấn, vui lòng nhắn lại để bên mình xác nhận với công ty.`,
          jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}の企業面接のリマインド連絡です。\n・日時：${ivDateJp}\n・面接企業：${ivCompJp}\n\n恐れ入りますが、ご本人様へ開始5〜10分前のご準備をお声がけいただけますでしょうか。日程変更のご希望がある場合は企業様へ調整いたしますのでお知らせください。`,
          en: `Hello ${ptEn}, here is a reminder for ${ptCandEn}'s upcoming company interview:\n・Date/Time: ${ivDateEn}\n・Company: ${ivCompEn}\n\nPlease remind the candidate to join 5–10 minutes early. Let us know if rescheduling is needed so we can coordinate with the company.`,
          mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} ၏ လာမည့် ကုမ္ပဏီအင်တာဗျူးအတွက် ကြိုတင်သတိပေးအပ်ပါသည် -\n・အချိန်: ${ivDateMm}\n・ကုမ္ပဏီ: ${ivCompMm}\n\nကိုယ်စားလှယ်အား အချိန်မတိုင်မီ ၅-၁၀ မိနစ် ကြိုတင်ပြင်ဆင်ထားရန် ပြောကြားပေးပါခင်ဗျာ/ရှင်။`,
        };
      }
      return {
        vi: `Chào ${nameVi}! Mình nhắn nhắc bạn lịch phỏng vấn doanh nghiệp sắp tới:\n・Thời gian: ${ivDateVi}\n・Công ty phỏng vấn: ${ivCompVi}\n\nBạn nhớ kiểm tra đường truyền mạng, trang phục gọn gàng và vào trước giờ hẹn 5–10 phút nhé. Nếu cần hỗ trợ luyện tập câu hỏi phỏng vấn hoặc đổi lịch thì nhắn mình ngay nha!`,
        jp: `${nameJp}、こんにちは！企業面接のリマインド連絡です。\n・日時：${ivDateJp}\n・面接企業：${ivCompJp}\n\n当日は開始5〜10分前にご準備をお願いいたします。事前練習や日程変更のご希望があればいつでもご連絡ください！`,
        en: `Hello ${nameEn}! This is a friendly reminder for your upcoming company interview:\n・Date/Time: ${ivDateEn}\n・Company: ${ivCompEn}\n\nPlease be ready 5–10 minutes early in neat attire. Let me know if you need any interview prep or need to reschedule!`,
        mm: `မင်္ဂလာပါ ${nameMm}! လာမည့် ကုမ္ပဏီအင်တာဗျူးအတွက် ကြိုတင်သတိပေးအကြောင်းကြားအပ်ပါသည် -\n・အချိန်: ${ivDateMm}\n・ကုမ္ပဏီ: ${ivCompMm}\n\nအချိန်မတိုင်မီ ၅-၁၀ မိနစ် ကြိုတင်၍ အင်တာနက်လိုင်းနှင့် ဝတ်စားဆင်ယင်မှုကို ပြင်ဆင်ထားပေးပါနော်။ အင်တာဗျူးအတွက် ကြိုတင်လေ့ကျင့်လိုပါက သို့မဟုတ် အချိန်ပြောင်းလိုပါက ဆက်သွယ်နိုင်ပါသည်။`,
      };
    }

    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, nhờ bạn nhắc giúp lịch tư vấn / trao đổi sắp tới của bạn ${ptCandVi} với bên mình nhé:\n・Thời gian: ${dateTextVi}\n・Nội dung: Buổi tư vấn / trao đổi nguyện vọng và định hướng đơn phù hợp\n\nNhờ ${ptVi} nhắn bạn ấy kiểm tra mạng ổn định và vào trước giờ hẹn khoảng 5 phút giúp mình nha! Nếu cần đổi giờ thì báo mình để gửi lại link đặt lịch riêng.`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}との面談・相談のリマインド連絡です。\n・日時：${dateTextJp}\n・内容：面談・相談（ご希望条件や求人のご案内）\n\n恐れ入りますが、ご本人様へ開始5分前を目安にご準備をお声がけいただけますでしょうか。日程変更が必要な場合は予約リンクを別送いたします。`,
        en: `Hello ${ptEn}, here is a reminder for ${ptCandEn}'s upcoming consultation / briefing session with us:\n・Date/Time: ${dateTextEn}\n・Details: Consultation on job preferences and matching openings\n\nPlease remind the candidate to join about 5 minutes early. Let us know if you need the booking link sent separately to reschedule.`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} နှင့် လာမည့် ဆွေးနွေးတိုင်ပင်မှု (Mendan) အတွက် ကြိုတင်သတိပေးအပ်ပါသည် -\n・အချိန်: ${dateTextMm}\n・အကြောင်းအရာ: ဆွေးနွေးတိုင်ပင်မှု (လိုအပ်ချက်နှင့် အလုပ်ရွေးချယ်မှု)\n\nကိုယ်စားလှယ်အား အချိန်မတိုင်မီ ၅ မိနစ်ခန့် ကြိုတင်ဝင်ရောက်ရန် ပြောကြားပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Mình nhắn nhắc bạn lịch hẹn tư vấn / trao đổi sắp tới cùng bên mình:\n・Thời gian: ${dateTextVi}\n・Nội dung: Buổi tư vấn / trao đổi nguyện vọng và tìm đơn phù hợp\n\nBạn nhớ kiểm tra đường truyền mạng và vào trước giờ hẹn khoảng 5 phút nhé. Nếu cần đổi giờ thì nhắn mình ngay để mình hỗ trợ hoặc gửi riêng link đặt lịch nha!`,
      jp: `${nameJp}、こんにちは！面談・相談のリマインド連絡です。\n・日時：${dateTextJp}\n・内容：面談・相談（ご希望条件や求人のご案内）\n\n当日は開始5分前を目安にご準備をお願いいたします。日程変更や事前に確認したい点があればいつでもご連絡ください！（変更用リンクが必要な場合は別送いたします）`,
      en: `Hello ${nameEn}! This is a friendly reminder for your upcoming consultation / briefing with us:\n・Date/Time: ${dateTextEn}\n・Details: Consultation on your job preferences and suitable openings\n\nPlease join about 5 minutes early with a stable connection. Let me know if you need to reschedule or want the booking link sent separately!`,
      mm: `မင်္ဂလာပါ ${nameMm}! လာမည့် ဆွေးနွေးတိုင်ပင်မှု (Mendan) အတွက် ကြိုတင်သတိပေးအကြောင်းကြားအပ်ပါသည် -\n・အချိန်: ${dateTextMm}\n・အကြောင်းအရာ: ဆွေးနွေးတိုင်ပင်မှု (အလုပ်လိုအပ်ချက်နှင့် သင့်တော်သောအလုပ်များ)\n\nအချိန်မတိုင်မီ ၅ မိနစ်ခန့် ကြိုတင်၍ အင်တာနက်လိုင်းကို စစ်ဆေးထားပေးပါနော်။ ရက်ချိန်းပြောင်းလိုပါက အချိန်မရွေး ဆက်သွယ်နိုင်ပါသည်။`,
    };
  }

  if (scenario === 'other_company_accepted') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}! Cảm ơn bạn đã đồng hành hỗ trợ hồ sơ của bạn ${ptCandVi} thời gian qua. Chúc mừng ${ptCandVi} đã nhận Naitei tại công ty khác nhé! Bên mình xin phép tạm khép hồ sơ đợt này, rất mong tiếp tục hợp tác cùng ${ptVi} ở các hồ sơ tiếp theo ạ.`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}が他社様にて内定決定されたとのこと、誠におめでとうございます！\n今回のご支援は一旦終了となりますが、引き続き他候補者様のご紹介などで連携させていただけますと幸いです。`,
        en: `Hello ${ptEn}, thank you for your cooperation regarding ${ptCandEn}. Congratulations to the candidate on accepting an offer elsewhere! We will close this file for now and look forward to collaborating on future candidates.`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} အခြားကုမ္ပဏီတွင် အလုပ်ရရှိသွားသည့်အတွက် ဝမ်းမြောက်ပါသည်။ ယခုဖိုင်ကို ခေတ္တပိတ်သိမ်းထားမည်ဖြစ်ပြီး နောက်ထပ်ကိုယ်စားလှယ်များအတွက် ဆက်လက်ပူးပေါင်းဆောင်ရွက်လိုပါသည်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Chúc mừng bạn đã nhận được Naitei (đậu công ty mới) nhé! 🎉\nCảm ơn bạn đã tin tưởng trao đổi cùng bên mình thời gian qua. Bên mình xin phép tạm khép lại hồ sơ hỗ trợ hiện tại, chúc bạn thật nhiều sức khỏe và thuận lợi ở môi trường làm việc mới! Sau này nếu có nhu cầu chuyển việc hay hỏi về thủ tục visa, bạn cứ nhắn lại cho mình bất cứ lúc nào nha.`,
      jp: `${nameJp}、他社様での内定決定おめでとうございます！🎉\nこれまでご相談いただきありがとうございました。今回のご支援は一旦終了とさせていただきますが、今後の転職やビザ手続きなどでご相談がございましたら、いつでもお気軽にご連絡ください。新天地でのご活躍を心より応援しております！`,
      en: `Hello ${nameEn}! Congratulations on your new job offer! 🎉\nThank you for connecting with us. We will close your current support file for now, and wish you every success at your new workplace. Please feel free to reach out anytime in the future!`,
      mm: `မင်္ဂလာပါ ${nameMm}! အခြားကုမ္ပဏီတွင် အလုပ်ရရှိသွားသည့်အတွက် ဂုဏ်ယူဝမ်းမြောက်ပါတယ်! 🎉\nယခုအချိန်အထိ ယုံကြည်စွာ ဆွေးနွေးတိုင်ပင်ပေးခဲ့သည့်အတွက် ကျေးဇူးတင်ပါသည်။ လက်ရှိအလုပ်ရှာဖွေရေး ကူညီမှုကို ခေတ္တပိတ်သိမ်းထားမည်ဖြစ်ပြီး လုပ်ငန်းခွင်အသစ်တွင် အဆင်ပြေအောင်မြင်ပါစေကြောင်း ဆုမွန်ကောင်းတောင်းအပ်ပါသည်။ နောင်တွင် အလုပ်ပြောင်းရွှေ့ရန် သို့မဟုတ် ဗီဇာကိစ္စများ မေးမြန်းလိုပါက အချိန်မရွေး ဆက်သွယ်နိုင်ပါသည်။`,
    };
  }

  if (scenario === 'no_response_close') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, về hồ sơ bạn ${ptCandVi}, thời gian qua bên mình chưa nhận được phản hồi tiếp nên xin phép tạm đóng hỗ trợ hồ sơ đợt này nhé. Khi nào ${ptCandVi} cần tìm đơn lại nhờ ${ptVi} nhắn mình mở lại ngay ạ!`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}の件ですが、その後ご返信が確認できておりませんので、今回のサポートは一旦終了とさせていただきます。\nまた再開のご希望がございましたら、いつでもお気軽にご連絡ください！`,
        en: `Hello ${ptEn}, regarding ${ptCandEn}, since we haven't heard back recently we will pause support for now. Please let us know anytime if the candidate wishes to resume!`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} နှင့်ပတ်သက်၍ ပြန်ကြားချက်မရရှိသေးသဖြင့် ယခုတစ်ကြိမ် ကူညီမှုကို ခေတ္တရပ်နားထားပါမည်။ ပြန်လည်စတင်လိုပါက အချိန်မရွေး ဆက်သွယ်ပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Thời gian vừa qua bên mình có nhắn hỏi thăm tiến độ tìm việc của bạn nhưng chưa thấy bạn tiện phản hồi, nên mình xin phép tạm dừng hỗ trợ hồ sơ đợt này để tránh làm phiền bạn nhé.\nKhi nào bạn có nhu cầu tìm đơn hàng mới hoặc cần tư vấn hồ sơ chuyển visa, cứ nhắn lại cho mình bất cứ lúc nào nha! Chúc bạn luôn nhiều sức khỏe và bình an.`,
      jp: `${nameJp}、お世話になっております。先般より何度かご連絡差し上げておりましたがご返信が確認できておりませんので、お忙しいところ恐縮ですが今回のサポートは一旦終了とさせていただきます。\nまた転職や求人紹介をご希望の際は、いつでもお気軽にご連絡ください！`,
      en: `Hello ${nameEn}! Since we have not been able to reach you recently, we will close this support request for now so we do not bother you. Whenever you are ready to explore new job openings in the future, please feel free to message us anytime!`,
      mm: `မင်္ဂလာပါ ${nameMm}! ပြီးခဲ့သည့်ရက်ပိုင်းအတွင်း သင့်ထံသို့ ဆက်သွယ်မေးမြန်းခဲ့သော်လည်း ပြန်ကြားချက်မရရှိသေးသဖြင့် အနှောင့်အယှက်မဖြစ်စေရန် ယခုတစ်ကြိမ် အလုပ်ရှာဖွေပေးခြင်းကို ခေတ္တရပ်နားထားပါမည်။\nနောင်တွင် အလုပ်အသစ်ရှာဖွေလိုပါက သို့မဟုတ် ဗီဇာအတွက် တိုင်ပင်လိုပါက အချိန်မရွေး ပြန်လည်ဆက်သွယ်နိုင်ပါသည်ခင်ဗျာ/ရှင်။`,
    };
  }

  if (scenario === 'followup_silent') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, dạo này tình hình tìm việc của bạn ${ptCandVi} bên bạn thế nào rồi ạ? Hiện bên mình mới về thêm nhiều đơn Tokutei lương tốt. Nếu ${ptCandVi} vẫn đang tìm việc thì ${ptVi} nhắn lại giúp mình để gửi đơn mới nhé!`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}のその後のお仕事探しのご状況はいかがでしょうか。\n現在、賞与あり・好条件の特定技能求人も新しく入っておりますので、まだご検討中でしたらぜひお知らせください！`,
        en: `Hello ${ptEn}, just checking in on ${ptCandEn}'s job search status. We have new Tokutei Ginou openings with great conditions—please let us know if they are still looking!`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} ၏ အလုပ်ရှာဖွေရေး အခြေအနေ ဘယ်လိုရှိပါသလဲ? လစာကောင်းသော Tokutei အလုပ်သစ်များ ထပ်မံရောက်ရှိထားပါသဖြင့် ဆက်လက်ရှာဖွေနေပါက အကြောင်းကြားပေးပါနော်!`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Lâu rồi chưa thấy bạn phản hồi, không biết tình hình công việc và tìm việc Tokutei của bạn dạo này thế nào rồi?\nHiện bên mình mới về thêm nhiều đơn lương tốt và có thưởng. Nếu bạn vẫn đang tìm việc hoặc muốn tham khảo thêm đơn mới thì nhắn lại cho mình nhé!`,
      jp: `${nameJp}、こんにちは！その後お仕事探しの状況はいかがでしょうか？\n現在、賞与あり・好条件の特定技能求人も新しく入っております。まだ転職・就職をご検討中でしたら、ぜひお気軽にご返信ください！`,
      en: `Hello ${nameEn}! How has your job search been going lately?\nWe have received several new Tokutei Ginou openings with good salary and bonuses. If you are still looking, feel free to reply anytime!`,
      mm: `မင်္ဂလာပါ ${nameMm}! မတွေ့တာကြာပြီနော်၊ လက်ရှိအလုပ်အကိုင်နှင့် Tokutei အလုပ်ရှာဖွေရေး အခြေအနေ ဘယ်လိုရှိပါသလဲ?\nလက်ရှိတွင် ဘောနပ်စ်နှင့် လစာကောင်းသော အလုပ်အသစ်များ ထပ်မံရောက်ရှိထားပါသည်။ အလုပ်ဆက်လက်ရှာဖွေနေသေးပါက အချိန်မရွေး ပြန်ကြားပေးပါနော်!`,
    };
  }

  if (scenario === 'open_search_followup') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, bên mình vẫn đang tiếp tục lọc và tìm thêm đơn ngành ${desiredIndustryVi} tại khu vực ${desiredAreaVi} cho bạn ${ptCandVi} nhé. Nếu ${ptCandVi} có muốn mở rộng thêm khu vực/ngành khác để dễ chốt sớm hơn thì ${ptVi} nhắn lại giúp mình nha!`,
        jp: `${ptJp}、いつもお世話になっております！\nご紹介いただいた${ptCandJp}のご希望条件（${desiredIndustryJp}／${desiredAreaJp}）に合う新規求人の開拓を引き続き進めております。\nご本人様の希望エリアや条件の追加・変更などがございましたら、いつでもお気軽にお知らせください！`,
        en: `Hello ${ptEn}, we are continuing to search for new openings (${person.desiredIndustry || 'Tokutei Ginou'} / ${person.desiredArea || 'Preferred area'}) for ${ptCandEn}. Please let us know if their preferences have expanded or changed!`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} အတွက် သတ်မှတ်ထားသော အလုပ်အမျိုးအစားနှင့် နေရာအတွက် အလုပ်သစ်များ ဆက်လက်ရှာဖွေနေပါသည်။ အခြေအနေ ပြောင်းလဲမှုရှိပါက အချိန်မရွေး ပြောပြပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Bên mình vẫn đang tiếp tục tìm kiếm và mở thêm đơn mới ngành ${desiredIndustryVi} tại khu vực ${desiredAreaVi} đúng theo nguyện vọng của bạn nhé.\nKhông biết hiện tại bạn vẫn giữ nguyên tiêu chí tìm việc ban đầu hay có muốn mở rộng thêm khu vực/ngành nghề nào không? Nếu có thay đổi hoặc muốn xem thêm đơn gợi ý gần đây thì nhắn lại để mình cập nhật ngay cho bạn nha!`,
      jp: `${nameJp}、お世話になっております！引き続きご希望条件（${desiredIndustryJp}／${desiredAreaJp}）に合う新規求人の開拓を進めております。\n現在のご状況はいかがでしょうか？もし希望エリアや条件の追加・変更、あるいは現在の転職ご状況に変化がございましたら、いつでもお気軽にご連絡ください！`,
      en: `Hello ${nameEn}! We are continuing to search for new openings matching your preferences (${person.desiredIndustry || 'Tokutei Ginou'} / ${person.desiredArea || 'Preferred area'}).\nJust checking in on how things are going—please let us know if you are still looking with the same criteria or would like to expand your area/industry preferences!`,
      mm: `မင်္ဂလာပါ ${nameMm}! သင့်စိတ်ကြိုက်အခြေအနေ (${person.desiredIndustry || 'Tokutei'} / ${person.desiredArea || 'သတ်မှတ်နေရာ'}) နှင့် ကိုက်ညီမည့် အလုပ်အသစ်များကို ဆက်လက်ရှာဖွေပေးနေပါသည်။\nလက်ရှိအခြေအနေ ဘယ်လိုရှိပါသလဲ? နေရာ သို့မဟုတ် လုပ်ငန်းအမျိုးအစား ထပ်တိုးလိုပါက၊ ပြောင်းလဲမှုရှိပါက အချိန်မရွေး ပြောပြပေးနိုင်ပါသည်ခင်ဗျာ/ရှင်။`,
    };
  }

  if (scenario === 'proxy_referral') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}! Cảm ơn bạn đã giới thiệu bạn ${ptCandVi} sang bên mình hỗ trợ tìm việc Tokutei nhé.\nNhờ ${ptVi} nhắn giúp mình khung giờ ${ptCandVi} tiện nghe máy (hoặc cho mình gửi riêng link đặt lịch tư vấn Mendan 15 phút) để bên mình trao đổi trực tiếp và tiến cử đơn nhanh nhất ạ!`,
        jp: `${ptJp}、いつもお世話になっております！\nご紹介いただいた${ptCandJp}の件ですが、直接ご本人のご希望条件や日本語レベルを確認して最適な求人をご案内できるよう、ご面談可能なお時間帯をお知らせいただけますでしょうか。（無料オンライン面談の予約リンクは必要に応じて別送いたします）`,
        en: `Hello ${ptEn}, thank you for introducing ${ptCandEn}!\nPlease share their available time so we can speak directly and match the best openings quickly. (We can send the free 15-min consultation booking link separately!)`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} ကို မိတ်ဆက်ပေးသည့်အတွက် ကျေးဇူးတင်ပါသည်။\nတိုက်ရိုက်ဆွေးနွေးပြီး အကောင်းဆုံးအလုပ်များ ရှာဖွေပေးနိုင်ရန် ${ptCandMm} အဆင်ပြေမည့်အချိန်ကို ပြောပြပေးပါခင်ဗျာ/ရှင်။ (အခမဲ့ Mendan ရက်ချိန်း Link ကို သီးသန့်ပို့ပေးနိုင်ပါသည်)`,
      };
    }
    const refLabelVi = proxyName ? `bạn ${proxyName}` : 'bạn';
    const refLabelJp = proxyName ? `${proxyName}様` : 'ご担当者様';
    return {
      vi: `Chào ${refLabelVi}! Cảm ơn bạn đã giới thiệu và kết nối hỗ trợ tìm việc Tokutei giúp ${nameVi} nhé.\nĐể bên mình có thể trao đổi trực tiếp, kiểm tra trình độ tiếng Nhật và chọn đơn phù hợp nhất cho ${nameVi}, bạn nhắn giúp mình SĐT/Facebook trực tiếp hoặc khung giờ bạn ấy tiện nghe máy nha! (Link đặt lịch Mendan 15 phút mình có thể gửi riêng nếu cần.)`,
      jp: `${refLabelJp}、お世話になっております！${nameJp}のお仕事探しについてご相談・ご紹介いただきありがとうございます。\n直接ご本人のご希望条件や日本語レベルを伺い最適な求人をご案内できるよう、ご本人のご連絡先またはご面談可能なお時間帯をお知らせいただけますでしょうか。（無料オンライン面談の予約リンクは必要に応じて別送いたします）`,
      en: `Hello! Thank you for reaching out on behalf of ${nameEn} regarding Tokutei Ginou job support.\nSo we can speak directly with ${nameEn} and match the best openings, please share their direct contact info or available time! (The free 15-min consultation booking link can be sent separately.)`,
      mm: `မင်္ဂလာပါ! ${nameMm} အတွက် Tokutei အလုပ်အကိုင်ရှာဖွေရေး မိတ်ဆက်ဆက်သွယ်ပေးသည့်အတွက် ကျေးဇူးတင်ပါသည်။\nကာယကံရှင်ကိုယ်တိုင်နှင့် တိုက်ရိုက်ဆွေးနွေးပြီး အသင့်တော်ဆုံးအလုပ်များ ရှာဖွေပေးနိုင်ရန် ဖုန်းနံပါတ်/Facebook တိုက်ရိုက် သို့မဟုတ် အဆင်ပြေမည့်အချိန်ကို ပေးပို့ပေးပါခင်ဗျာ/ရှင်။ (အခမဲ့ Mendan ရက်ချိန်း Link ကို သီးသန့်ပို့ပေးနိုင်ပါသည်)`,
    };
  }

  if (scenario === 'screening_follow') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}! Hiện hồ sơ của bạn ${ptCandVi} tại ${proposedCompVi} vẫn đang trong quá trình xét duyệt hồ sơ (書類選考).\nDo phía công ty đang xem xét kỹ CV của các ứng viên nên có thể mất thêm vài ngày, bên mình vẫn đang theo sát và sẽ báo ngay cho ${ptVi} khi có lịch phỏng vấn. Nhờ ${ptVi} nhắn ${ptCandVi} yên tâm chờ thêm chút và giữ liên lạc giúp mình nhé!`,
        jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}の${proposedCompJp}での書類選考につきまして、現在先方にて最終確認を行っております。\n結果や面接日程のご連絡が入り次第すぐに共有いたしますので、ご本人様へも引き続き安心してお待ちいただけるようお伝えいただけますと幸いです。`,
        en: `Hello ${ptEn}, ${ptCandEn}'s application at ${proposedCompEn} is currently under document screening. We are following up closely with the company and will notify you right away as soon as interview dates are ready. Please let ${ptCandEn} know not to worry!`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} ၏ ${proposedCompMm} တွင် CV စိစစ်နေဆဲ (書類選考中) ဖြစ်ပါသည်။ ကုမ္ပဏီဘက်မှ စစ်ဆေးပြီးသည်နှင့် အင်တာဗျူးရက်ချိန်းကို ချက်ချင်း အကြောင်းကြားပေးပါမည်ဖြစ်ကြောင်း ${ptCandMm} ထံ စိတ်ချလက်ချ စောင့်ဆိုင်းပေးပါရန် ပြောကြားပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Hồ sơ (Rirekisho) của bạn đã được gửi tới ${proposedCompVi} và hiện đang trong bước xét duyệt hồ sơ (書類選考) nhé.\nPhía công ty thường mất vài ngày để kiểm tra kỹ hồ sơ, mình vẫn đang theo sát bên công ty và sẽ báo lịch phỏng vấn cho bạn ngay khi có phản hồi. Trong lúc chờ đợi bạn cứ yên tâm giữ liên lạc, có thắc mắc gì nhắn mình nha!`,
      jp: `${nameJp}、お疲れ様です！現在、${proposedCompJp}にて書類選考を進めております。\n先方での確認にお時間をいただいておりますが、結果や面接日程のご連絡が届き次第すぐにお知らせいたしますので、どうぞ安心してお待ちください。何かご不明な点がございましたら、いつでもご連絡くださいね！`,
      en: `Hello ${nameEn}! Your application is currently under document screening at ${proposedCompEn}.\nThe company is carefully reviewing your resume, and I am following up closely to get interview dates for you as soon as possible. Please stay tuned and reach out anytime if you have questions!`,
      mm: `မင်္ဂလာပါ ${nameMm}! သင့်၏ ကိုယ်ရေးရာဇဝင် (CV) ကို ${proposedCompMm} သို့ ပေးပို့ထားပြီး လက်ရှိတွင် စာရွက်စာတမ်း စိစစ်နေဆဲ (書類選考中) ဖြစ်ပါသည်။\nကုမ္ပဏီဘက်မှ စစ်ဆေးပြီး အကြောင်းပြန်လာသည်နှင့် အင်တာဗျူးရက်ချိန်းကို ချက်ချင်း ဆက်သွယ်အကြောင်းကြားပေးပါမည်။ စိတ်ချလက်ချ စောင့်ဆိုင်းပေးပါနော်!`,
    };
  }

  if (scenario === 'screening_passed_schedule') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}! Tin vui là bạn ${ptCandVi} đã ĐẬU vòng xét duyệt hồ sơ (書類通過) tại ${proposedCompVi} rồi ạ! 🎉\nNhờ ${ptVi} hỏi giúp ${ptCandVi} 3 khung giờ rảnh (ngày + giờ cụ thể) trong tuần này/tuần tới để bên mình chốt lịch phỏng vấn với công ty sớm nhất nhé!`,
        jp: `${ptJp}、嬉しいご報告です！ご紹介いただいた${ptCandJp}が、${proposedCompJp}の書類選考を見事通過されました！🎉\nつきましては面接日程を調整したく、ご本人様のご都合が良い日時を【第3希望まで】お伺いできますでしょうか。よろしくお願いいたします！`,
        en: `Hello ${ptEn}, great news! ${ptCandEn} passed the document screening at ${proposedCompEn}! 🎉\nCould you please ask ${ptCandEn} for 3 available time slots (date & time) so we can finalize the interview schedule with the company?`,
        mm: `မင်္ဂလာပါ ${ptMm}! ဝမ်းသာစရာ သတင်းကောင်းပါ! ${ptCandMm} သည် ${proposedCompMm} ၏ CV စိစစ်ခြင်း (書類選考) ကို အောင်မြင်သွားပါပြီ! 🎉\nအင်တာဗျူးရက်ချိန်း သတ်မှတ်နိုင်ရန် ${ptCandMm} အဆင်ပြေမည့် ရက်နှင့်အချိန် ၃ ခုခန့် မေးမြန်းပေးပို့ပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Chúc mừng bạn đã ĐẬU vòng xét duyệt hồ sơ (書類通過) tại ${proposedCompVi} rồi nha! 🎉\nBước tiếp theo là phỏng vấn, bạn cho mình xin 3 khung giờ bạn rảnh (ví dụ: ngày nào, mấy giờ đến mấy giờ) trong mấy ngày tới để mình chốt lịch phỏng vấn với công ty sớm nhất nhé!`,
      jp: `${nameJp}、おめでとうございます！${proposedCompJp}の書類選考に見事通過されました！🎉\n続いて面接の調整を行いますので、直近でご都合の良い日時を【第3希望まで（日付・時間帯）】教えていただけますでしょうか？確認でき次第すぐに先方へ調整いたします！`,
      en: `Hello ${nameEn}! Congratulations — you passed the document screening at ${proposedCompEn}! 🎉\nTo schedule your interview as soon as possible, please reply with 3 available date and time slots over the next few days!`,
      mm: `မင်္ဂလာပါ ${nameMm}! ဂုဏ်ယူပါတယ်! သင်သည် ${proposedCompMm} ၏ CV စိစစ်ခြင်း (書類選考) ကို အောင်မြင်သွားပါပြီ! 🎉\nနောက်တစ်ဆင့် အင်တာဗျူးအတွက် ရက်ချိန်းညှိနှိုင်းနိုင်ရန် လာမည့်ရက်များအတွင်း သင်အဆင်ပြေမည့် ရက်နှင့်အချိန် (၃) ခုကို ရွေးချယ်ပေးပို့ပေးပါနော်!`,
    };
  }

  if (scenario === 'rejected_alternative_jobs') {
    const normalizedCurrent = rawComp.trim().toLowerCase();
    const altMatches = matches.filter(
      ({ company }) => !normalizedCurrent || company.companyName.trim().toLowerCase() !== normalizedCurrent
    );
    const chosenAlts = (altMatches.length > 0 ? altMatches : matches).slice(0, 3);

    const altBlockVi =
      chosenAlts.length > 0
        ? chosenAlts
            .map(
              ({ company, slot, score }, i) =>
                `--- 【Đơn dự phòng #${i + 1} | Độ khớp ${score}%】 ---\n${buildAnonymousJobPostText(company, slot, 'vi')}`
            )
            .join('\n\n')
        : `Đơn ngành ${desiredIndustryVi} tại khu vực ${desiredAreaVi} lương ổn định, đang tuyển gấp.`;

    const altBlockJp =
      chosenAlts.length > 0
        ? chosenAlts
            .map(
              ({ company, slot, score }, i) =>
                `--- 【代替おすすめ求人 #${i + 1} | マッチ度 ${score}%】 ---\n${buildAnonymousJobPostText(company, slot, 'jp')}`
            )
            .join('\n\n')
        : `${desiredIndustryJp}（${desiredAreaJp}）の積極採用中求人がございます。`;

    const altBlockEn =
      chosenAlts.length > 0
        ? chosenAlts
            .map(
              ({ company, slot, score }, i) =>
                `[Backup Job #${i + 1} (${score}% match)] ${slot.industry || 'Tokutei'} / Area: ${anonymizeKyujinTextForCandidate(
                  formatPublicArea(slot.area),
                  company,
                  slot,
                  'en'
                )} / Salary: ${slot.salary || 'Negotiable'} / Housing: ${slot.housingSupport || 'Check details'}`
            )
            .join('\n')
        : `We have 2-3 active openings in ${person.desiredIndustry || 'your field'} ready for immediate interview.`;

    const altBlockMm =
      chosenAlts.length > 0
        ? chosenAlts
            .map(
              ({ company, slot, score }, i) =>
                `[အစားထိုးအလုပ် #${i + 1} (${score}% ကိုက်ညီ)] ${slot.industry || 'Tokutei'} | နေရာ: ${anonymizeKyujinTextForCandidate(
                  formatPublicArea(slot.area),
                  company,
                  slot,
                  'en'
                )} | လစာ: ${slot.salary || 'ညှိနှိုင်း'}`
            )
            .join('\n')
        : `${person.desiredIndustry || 'Tokutei'} နယ်ပယ်တွင် ချက်ချင်းအင်တာဗျူးဝင်နိုင်သော အလုပ်သစ် ၂-၃ ခု ရှိပါသည်။`;

    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, rất tiếc là đợt này hồ sơ của bạn ${ptCandVi} chưa phù hợp duyên tại ${proposedCompVi}.\nTuy nhiên năng lực của bạn vẫn rất tốt nên mình đã lọc sẵn ngay các đơn dự phòng phù hợp bên dưới để ${ptCandVi} không bị lỡ nhịp tìm việc ạ:\n\n${altBlockVi}\n\nNhờ ${ptVi} gửi giúp bạn chọn đơn muốn ứng tuyển tiếp để mình đẩy hồ sơ ngay nhé!`,
        jp: `${ptJp}、いつもお世話になっております。\n誠に残念ながら、${ptCandJp}の${proposedCompJp}での選考は今回ご縁に至りませんでした。\nただ、ご本人様の条件に合う別の好条件求人がすぐに複数ございますので、引き続き以下をご提案いたします：\n\n${altBlockJp}\n\nご希望の番号をお知らせいただけましたら、直ちにエントリー手続きを進めます！`,
        en: `Hello ${ptEn}, unfortunately ${proposedCompEn} could not move forward with ${ptCandEn} this time. However, we have prepared strong alternative openings below so they can continue smoothly:\n\n${altBlockEn}\n\nPlease let us know which option ${ptCandEn} prefers!`,
        mm: `မင်္ဂလာပါ ${ptMm}! စိတ်မကောင်းစွာဖြင့် ယခုတစ်ကြိမ် ${proposedCompMm} တွင် ${ptCandMm} နှင့် အဆင်မပြေဖြစ်ခဲ့ပါသည်။\nသို့သော် ${ptCandMm} အတွက် သင့်တော်သော အစားထိုးအလုပ်သစ်များကို အောက်ပါအတိုင်း ချက်ချင်းရွေးချယ်ထားပါသည် -\n\n${altBlockMm}\n\nဆက်လက်လျှောက်ထားလိုသော အလုပ်နံပါတ်ကို ပြန်လည်ပြောပြပေးပါခင်ဗျာ/ရှင်။`,
      };
    }

    return {
      vi: `Chào ${nameVi}! Rất tiếc lần này ${proposedCompVi} chưa có duyên đồng hành cùng bạn trong đợt tuyển vừa rồi.\nNhưng bạn đừng nản nhé, hồ sơ của bạn vẫn có nhiều điểm mạnh! Mình đã chọn sẵn ngay các đơn phù hợp bên dưới đang tuyển gấp để mình chuyển hồ sơ cho bạn phỏng vấn tiếp luôn:\n\n${altBlockVi}\n\nBạn xem ưng đơn số mấy nhắn mình ngay để mình tiến cử luôn nha!`,
      jp: `${nameJp}、いつもありがとうございます。大変残念ですが、${proposedCompJp}の選考は今回ご縁がございませんでした。\nただ、${nameJp}の強みを活かせる好条件の求人が他にもございますので、すぐに次の選考へ進める求人をご提案いたします：\n\n${altBlockJp}\n\n気になる求人がございましたら番号をお知らせください。すぐにご推薦いたします！`,
      en: `Hello ${nameEn}, thank you for your patience. Unfortunately, ${proposedCompEn} was unable to proceed this time.\nDon't be discouraged—we already selected these matching alternative openings you can apply to right away:\n\n${altBlockEn}\n\nPlease tell me which one you like so I can submit your profile immediately!`,
      mm: `မင်္ဂလာပါ ${nameMm}! စိတ်မကောင်းစွာဖြင့် ယခုတစ်ကြိမ် ${proposedCompMm} တွင် ရွေးချယ်ခြင်း မခံရသေးပါ။\nသို့သော် စိတ်ဓာတ်မကျပါနဲ့နော်! သင့်အတွက် အားသာချက်များစွာ ရှိနေပါသေးသည်။ ချက်ချင်း ထပ်မံလျှောက်ထားနိုင်ရန် သင့်တော်သော အစားထိုးအလုပ်များကို အောက်တွင် ရွေးချယ်ပေးထားပါသည် -\n\n${altBlockMm}\n\nနှစ်သက်ရာ အလုပ်နံပါတ်ကို ပြန်ပြောပေးပါက ချက်ချင်း တင်ပေးပါမည်နော်!`,
    };
  }

  if (scenario === 'decline_smooth_followup') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}! Cảm ơn ${ptVi} đã báo sớm về việc bạn ${ptCandVi} xin rút hồ sơ / có hướng đi mới nhé. Bên mình đã cập nhật trạng thái và hỗ trợ hủy quy trình với công ty êm đẹp rồi ạ.\nChúc ${ptCandVi} mọi việc thuận lợi, rất mong tiếp tục hợp tác cùng ${ptVi} hoặc nhận thêm bạn bè cần tìm việc Tokutei do bên bạn giới thiệu sau này nhé!`,
        jp: `${ptJp}、ご連絡ありがとうございます。\n${ptCandJp}のご辞退の件、承知いたしました。先方企業様へも円満にキャンセル手続きを進めてまいります。\nこの度はありがとうございました。また他にご紹介いただける候補者様がいらっしゃいましたら、いつでもお声がけください！`,
        en: `Hello ${ptEn}, thank you for letting us know about ${ptCandEn}'s withdrawal. We have smoothly updated the status and cancelled the process. We wish ${ptCandEn} the best and look forward to future introductions!`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} ၏ ပယ်ဖျက်မှု (辞退) ကို အကြောင်းကြားပေးသည့်အတွက် ကျေးဇူးတင်ပါသည်။ ကုမ္ပဏီဘက်သို့လည်း အဆင်ပြေချောမွေ့စွာ ပယ်ဖျက်ပေးလိုက်ပါပြီ။ နောင်တွင်လည်း မိတ်ဆွေများ ထပ်မံမိတ်ဆက်ပေးပါရန် ဖိတ်ခေါ်အပ်ပါသည်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Cảm ơn bạn đã nhắn báo thẳng thắn với mình nhé. Mình đã xác nhận rút hồ sơ và báo lại êm đẹp với phía công ty rồi, bạn hoàn toàn yên tâm nha.\nChúc mừng hướng đi mới của bạn! Sau này nếu bạn hoặc bạn bè người quen ở Nhật cần tìm việc Tokutei lương tốt, cứ giới thiệu qua mình nhé, lúc nào mình cũng sẵn sàng hỗ trợ hết mình!`,
      jp: `${nameJp}、丁寧にご連絡いただきありがとうございます。ご辞退の件は確かに承知いたしました。企業様へも円満にお伝えいたしますのでご安心ください。\n新天地でのご活躍を心より応援しております！また今後、ご自身やご友人でお仕事探しの機会がございましたら、いつでもお気軽にご連絡・ご紹介いただけますと嬉しいです！`,
      en: `Hello ${nameEn}! Thank you for letting me know honestly. I have confirmed your withdrawal smoothly with the company, so please don't worry.\nWishing you every success ahead! If you or any of your friends need Tokutei job support in the future, please feel free to reach out or refer them anytime!`,
      mm: `မင်္ဂလာပါ ${nameMm}! ပွင့်ပွင့်လင်းလင်း အကြောင်းကြားပေးသည့်အတွက် ကျေးဇူးတင်ပါသည်။ လျှောက်လွှာပယ်ဖျက်ခြင်းကို ကုမ္ပဏီဘက်သို့လည်း အဆင်ပြေချောမွေ့စွာ အကြောင်းကြားပေးထားပါသဖြင့် စိတ်ချနိုင်ပါသည်။\nလမ်းကြောင်းအသစ်တွင် အဆင်ပြေအောင်မြင်ပါစေ! နောင်တွင် သင်ကိုယ်တိုင်ဖြစ်စေ၊ မိတ်ဆွေသူငယ်ချင်းများဖြစ်စေ အလုပ်အကိုင်ရှာဖွေလိုပါက အချိန်မရွေး ပြန်လည်ဆက်သွယ် မိတ်ဆက်ပေးနိုင်ပါသည်နော်!`,
    };
  }

  if (scenario === 'naitei_visa_docs') {
    const naiteiComp = String(person.naiteiCompany || rawComp || '').trim();
    const naiteiCompVi = naiteiComp || 'công ty mới';
    const naiteiCompJp = naiteiComp || '内定先企業様';
    const naiteiCompEn = naiteiComp || 'the company';
    const naiteiCompMm = naiteiComp || 'ကုမ္ပဏီ';
    const deadlineTextVi = person.visaSubmissionDeadline || 'càng sớm càng tốt trong tuần này';
    const deadlineTextJp = person.visaSubmissionDeadline || '今週中（お早め）';
    const deadlineTextEn = person.visaSubmissionDeadline || 'as soon as possible this week';
    const deadlineTextMm = person.visaSubmissionDeadline || 'ယခုအပတ်အတွင်း အမြန်ဆုံး';
    const joinTextVi = person.expectedJoinDate || 'theo lịch dự kiến đã trao đổi';
    const joinTextJp = person.expectedJoinDate || 'ご予定日';
    const joinTextEn = person.expectedJoinDate || 'your scheduled start date';
    const joinTextMm = person.expectedJoinDate || 'သတ်မှတ်ထားသော အလုပ်ဝင်မည့်ရက်';

    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}! Chúc mừng bạn ${ptCandVi} đã chính thức nhận Naitei (内定承諾) tại ${naiteiCompVi} (dự kiến nhập công ty: ${joinTextVi})! 🎉\nĐể kịp làm hồ sơ xin/chuyển visa trước hạn ${deadlineTextVi}, nhờ ${ptVi} nhắc ${ptCandVi} chuẩn bị & gửi giúp bên mình bản chụp rõ nét các giấy tờ sau nhé:\n・Thẻ ngoại kiều 2 mặt (在留カード両面)\n・Hộ chiếu (パスポート)\n・Ảnh thẻ (証明写真)\nLưu ý: Đã chốt Naitei rồi nên nhờ nhắc bạn tập trung chuẩn bị hồ sơ và không ứng tuyển thêm công ty khác để tránh rắc rối thủ tục visa nhé!`,
        jp: `${ptJp}、いつもお世話になっております！\n${ptCandJp}の${naiteiCompJp}での内定承諾（入社予定日：${joinTextJp}）誠におめでとうございます！🎉\nビザ申請書類の提出期限（${deadlineTextJp}）に間に合わせるため、恐れ入りますがご本人様へ以下書類のご提出をお声がけいただけますでしょうか：\n・在留カード（両面）\n・パスポート\n・証明写真データ\n※すでに内定承諾済みのため、ビザ手続き完了まで他社への並行応募はお控えいただくようお伝えいただけますと幸いです。`,
        en: `Hello ${ptEn}, congratulations on ${ptCandEn}'s Naitei at ${naiteiCompEn} (expected start: ${joinTextEn})! 🎉\nTo meet the visa submission deadline (${deadlineTextEn}), please remind ${ptCandEn} to send clear copies of:\n・Residence Card (both sides)\n・Passport\n・ID photo\nAlso please advise them not to apply elsewhere now that the offer is accepted.`,
        mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} သည် ${naiteiCompMm} တွင် အလုပ်ခန့်စာ (Naitei) ရရှိသွားပြီဖြစ်၍ ဂုဏ်ယူဝမ်းမြောက်ပါတယ် (အလုပ်ဝင်ရန်ခန့်မှန်းရက်: ${joinTextMm})! 🎉\nဗီဇာစာရွက်စာတမ်း တင်သွင်းရမည့် နောက်ဆုံးရက် (${deadlineTextMm}) အမီ ပြင်ဆင်နိုင်ရန် အောက်ပါစာရွက်စာတမ်းများကို ပေးပို့ပေးပါရန် ${ptCandMm} ထံ ပြောကြားပေးပါ -\n・နေထိုင်ခွင့်ကတ် (အရှေ့/အနောက်)\n・ပတ်စ်ပို့ (Passport)\n・ပတ်စ်ပို့ဓာတ်ပုံ\n※ Naitei လက်ခံပြီးဖြစ်သဖြင့် ဗီဇာလုပ်ငန်းစဉ် ပြီးစီးသည်အထိ အခြားကုမ္ပဏီများသို့ ထပ်မံလျှောက်ထားခြင်း မပြုရန်လည်း သတိပေးပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Chúc mừng bạn đã chính thức chốt Naitei tại ${naiteiCompVi} (dự kiến nhập công ty: ${joinTextVi}) nhé! 🎉\nĐể kịp nộp hồ sơ xin visa trước hạn ${deadlineTextVi}, bạn chuẩn bị và chụp rõ nét gửi mình ngay các giấy tờ sau nha:\n・Thẻ ngoại kiều 2 mặt (在留カード両面)\n・Hộ chiếu (パスポート)\n・Ảnh thẻ nền trắng (証明写真)\n⚠️ Lưu ý quan trọng: Vì mình đã đồng ý nhận Naitei và đang lên hồ sơ visa với công ty rồi, bạn nhớ KHÔNG ứng tuyển thêm công ty khác nữa để tránh ảnh hưởng tới thủ tục visa và uy tín hồ sơ nhé!`,
      jp: `${nameJp}、${naiteiCompJp}での内定承諾（入社予定日：${joinTextJp}）本当におめでとうございます！🎉\nビザ申請書類の提出期限（${deadlineTextJp}）に間に合うよう、以下の書類をお早めにご準備・ご提出をお願いいたします：\n・在留カード（両面）\n・パスポート\n・証明写真\n⚠️ 【大切なお願い】すでに内定承諾・ビザ申請準備に入っておりますので、他社様への追加応募はなさらないようお願いいたします。引き続き入社までしっかりサポートいたします！`,
      en: `Hello ${nameEn}! Congratulations on accepting your Naitei offer at ${naiteiCompEn} (expected start: ${joinTextEn})! 🎉\nTo submit your visa documents by ${deadlineTextEn}, please prepare and send clear photos of:\n・Residence Card (front & back)\n・Passport\n・ID photo\n⚠️ Important: Now that your offer is confirmed and visa processing is underway, please refrain from applying to other companies.`,
      mm: `မင်္ဂလာပါ ${nameMm}! ${naiteiCompMm} တွင် အလုပ်ခန့်စာ (Naitei) လက်ခံရရှိသွားသည့်အတွက် ဂုဏ်ယူဝမ်းမြောက်ပါတယ် (အလုပ်ဝင်ရန် ခန့်မှန်းရက်: ${joinTextMm})! 🎉\nဗီဇာစာရွက်စာတမ်း တင်သွင်းရမည့် နောက်ဆုံးရက် (${deadlineTextMm}) အမီ ပြင်ဆင်နိုင်ရန် အောက်ပါစာရွက်စာတမ်းများကို ကြည်လင်စွာ ဓာတ်ပုံရိုက်ပြီး ပေးပို့ပေးပါနော် -\n・နေထိုင်ခွင့်ကတ် (အရှေ့နှင့် အနောက်)\n・ပတ်စ်ပို့ (Passport)\n・ပတ်စ်ပို့ဓာတ်ပုံ\n⚠️ အရေးကြီးသတိပြုရန်: Naitei လက်ခံပြီး ဗီဇာလုပ်ငန်းစဉ် စတင်နေပြီဖြစ်သောကြောင့် အခြားကုမ္ပဏီများသို့ ထပ်မံလျှောက်ထားခြင်း မပြုလုပ်ပါရန် မေတ္တာရပ်ခံအပ်ပါသည်။`,
    };
  }

  if (scenario === 'expand_conditions') {
    if (isPtPartnerRoute) {
      return {
        vi: `Chào ${ptVi}, hiện bên mình vẫn đang lọc đơn cho bạn ${ptCandVi}, nhưng ở khu vực ${desiredAreaVi} / ngành ${desiredIndustryVi} hiện số lượng đơn đang tuyển khá ít nên hơi chậm tiến độ ạ.\nNhờ ${ptVi} trao đổi với ${ptCandVi} xem bạn có thể mở rộng thêm khu vực lân cận hoặc cân nhắc thêm ngành Tokutei khác để có lịch phỏng vấn sớm hơn không nhé!`,
        jp: `${ptJp}、いつもお世話になっております。\n${ptCandJp}のご希望条件（${desiredIndustryJp}／${desiredAreaJp}）にて求人をお探ししておりますが、現在該当エリア・職種の募集枠が少ない状況です。\n早期に面接へお繋ぎするため、ご本人様へ「近隣エリアへの拡大」や「他職種のご検討」が可能かご確認いただけますでしょうか。よろしくお願いいたします！`,
        en: `Hello ${ptEn}, openings specifically in ${person.desiredIndustry || 'the requested industry'} / ${person.desiredArea || 'the requested area'} are currently limited. Could you check if ${ptCandEn} is open to nearby areas or other Tokutei industries so we can arrange interviews faster?`,
        mm: `မင်္ဂလာပါ ${ptMm}! လက်ရှိတွင် ${ptCandMm} ၏ သတ်မှတ်ထားသော နေရာနှင့် လုပ်ငန်းအမျိုးအစား၌ အလုပ်ခေါ်စာ နည်းပါးနေပါသည်။\nအင်တာဗျူး အမြန်ဆုံး ဝင်ရောက်နိုင်ရန် အနီးပတ်ဝန်းကျင် နေရာများ သို့မဟုတ် အခြား Tokutei လုပ်ငန်းအမျိုးအစားများသို့ တိုးချဲ့စဉ်းစားနိုင်ခြင်း ရှိ/မရှိ ${ptCandMm} ထံ မေးမြန်းပေးပါခင်ဗျာ/ရှင်။`,
      };
    }
    return {
      vi: `Chào ${nameVi}! Mình vẫn đang lọc đơn hàng ngày cho bạn, nhưng hiện tại đúng ngành ${desiredIndustryVi} tại khu vực ${desiredAreaVi} đang có khá ít công ty tuyển nên sẽ hơi lâu chút.\nNếu được, bạn có sẵn sàng mở rộng thêm khu vực lân cận hoặc tham khảo thêm một ngành Tokutei khác có mức lương tốt tương đương không? Nếu bạn mở rộng thêm tiêu chí thì nhắn mình để mình gửi loạt đơn đang tuyển gấp cho bạn phỏng vấn sớm nha!`,
      jp: `${nameJp}、お疲れ様です！ご希望条件（${desiredIndustryJp}／${desiredAreaJp}）に合う求人を引き続きお探ししておりますが、現在このピンポイントの条件では募集枠が少ない状況です。\nもしよろしければ、近隣エリアへの範囲拡大や他職種（給与・条件の良い求人）もあわせてご検討いただくことは可能でしょうか？条件を少し広げられそうでしたら、すぐに面接可能な求人をご案内いたします！`,
      en: `Hello ${nameEn}! I'm continuing to search for openings matching ${person.desiredIndustry || 'your target industry'} in ${person.desiredArea || 'your target area'}, though slots in that exact filter are currently scarce.\nWould you be open to expanding to nearby prefectures or considering another well-paid Tokutei Ginou industry so we can get you interviews sooner?`,
      mm: `မင်္ဂလာပါ ${nameMm}! သင့်စိတ်ကြိုက် (${person.desiredIndustry || 'Tokutei'} / ${person.desiredArea || 'သတ်မှတ်နေရာ'}) နှင့် ကိုက်ညီသော အလုပ်များကို ဆက်လက်ရှာဖွေပေးနေသော်လည်း လက်ရှိတွင် ထိုနေရာ/လုပ်ငန်းအတွက် အလုပ်ခေါ်စာ နည်းပါးနေပါသည်။\nအကယ်၍ အနီးပတ်ဝန်းကျင် ခရိုင်များ သို့မဟုတ် လစာကောင်းသော အခြား Tokutei လုပ်ငန်းအမျိုးအစားများကိုပါ ထပ်တိုးစဉ်းစားနိုင်မည်ဆိုပါက ချက်ချင်း အင်တာဗျူးဝင်နိုင်မည့် အလုပ်များကို အမြန်ပို့ပေးနိုင်ပါသည်နော်!`,
    };
  }

  // Default: scenario === 'first_mendan'
  if (isPtPartnerRoute) {
    return {
      vi: `Chào ${ptVi}, cảm ơn bạn đã luôn đồng hành hỗ trợ!\nVề hồ sơ bạn ${ptCandVi} do bên bạn giới thiệu, bên mình hỗ trợ miễn phí 100% từ khâu hoàn thiện Rirekisho đến luyện phỏng vấn và xin visa.\n${missingPtVi}\n\nNhờ ${ptVi} nhắn giúp mình khung giờ ${ptCandVi} tiện trao đổi tư vấn (hoặc báo để mình gửi riêng link đặt lịch Mendan 15 phút) nhé!`,
      jp: `${ptJp}、いつもお世話になっております。\nご紹介いただいた${ptCandJp}の件ですが、履歴書作成から面接対策・ビザ申請まで完全無料でサポートしております。\n${missingPtJp}\n\nご面談・相談が可能なお時間帯をお知らせいただけますでしょうか。（予約リンクは必要に応じて別送いたします）`,
      en: `Hello ${ptEn}, thank you for introducing ${ptCandEn}!\nWe provide 100% free support from Rirekisho creation to interview coaching and visa procedures.\n${missingPtEn}\n\nPlease reply with ${ptCandEn}'s available time for a short consultation (we can send the booking link separately if preferred).`,
      mm: `မင်္ဂလာပါ ${ptMm}! ${ptCandMm} ကို မိတ်ဆက်ပေးသည့်အတွက် ကျေးဇူးတင်ပါသည်။\nCV ပြင်ဆင်ခြင်းမှ ဗီဇာလျှောက်ထားခြင်းအထိ ၁၀၀% အခမဲ့ ကူညီပေးပါသည်။\n${missingPtMm}\n\n${ptCandMm} ဆွေးနွေးရန် အဆင်ပြေမည့်အချိန်ကို ပြောပြပေးပါခင်ဗျာ/ရှင်။ (ရက်ချိန်း Link ကို သီးသန့်ပို့ပေးနိုင်ပါသည်)`,
    };
  }

  return {
    vi: `Chào ${nameVi}! Cảm ơn bạn đã liên hệ tư vấn việc làm Tokutei Ginou.\nBên mình hỗ trợ miễn phí 100% từ khâu làm hồ sơ (CV / Rirekisho) đến luyện phỏng vấn và xin visa.\n${missingVi}\n\nBạn nhắn lại khung giờ hôm nay/ngày mai bạn rảnh để mình gọi trao đổi tư vấn đơn phù hợp nhất cho bạn nha! (Nếu bạn muốn tự chọn giờ trên lịch, mình sẽ gửi riêng link đặt lịch Mendan 15 phút cho bạn nhé.)`,
    jp: `${nameJp}、こんにちは！特定技能のお仕事相談にお問い合わせいただきありがとうございます。\n履歴書作成から面接対策・ビザ申請まで完全無料でサポートしております。\n${missingJp}\n\n本日または明日でご都合の良いお時間帯がございましたら、メッセージでお知らせください！（ご自身で日時を選びたい場合は、面談予約リンクを別にお送りいたします）`,
    en: `Hello ${nameEn}! Thank you for reaching out regarding Tokutei Ginou job support.\nWe provide 100% free support from resume preparation to interview coaching and visa procedures.\n${missingEn}\n\nPlease reply with your available time today or tomorrow for a quick consultation! (If you prefer to pick a slot yourself, I can send the 15-minute booking link separately.)`,
    mm: `မင်္ဂလာပါ ${nameMm}! Tokutei Ginou အလုပ်အကိုင်အကြံဉာဏ်အတွက် ဆက်သွယ်ပေးသည့်အတွက် ကျေးဇူးတင်ပါသည်။\nCV ဖောင်ပြင်ဆင်ခြင်းမှ အင်တာဗျူးလေ့ကျင့်ပေးခြင်းနှင့် ဗီဇာလျှောက်ထားခြင်းအထိ ၁၀၀% အခမဲ့ ကူညီဆောင်ရွက်ပေးပါသည်။\n${missingMm}\n\nယနေ့/မနက်ဖြန် အဆင်ပြေမည့်အချိန်ကို မက်ဆေ့ချ်ဖြင့် ပြန်လည်ပြောပြပေးနိုင်ပါသည်! (ကိုယ်တိုင် အချိန်ရွေးချယ်လိုပါက ၁၅ မိနစ် Mendan ရက်ချိန်း Link ကို သီးသန့်ပို့ပေးပါမည်)`,
  };
};

export const buildSeparateMendanBookingMessages = (
  person: Partial<Candidate> = {},
  mendanBookingUrl: string = SHARED_MENDAN_BOOKING_URL
): { vi: string; jp: string; en: string; mm: string } => {
  const cleanUrl = (mendanBookingUrl || SHARED_MENDAN_BOOKING_URL).trim();
  const isIdLikeLabel = (raw?: string | null): boolean => {
    const s = String(raw || '').trim();
    if (!s) return true;
    if (isInvalidDisplayName(s)) return true;
    const kId = String(person.kintoneId || '').trim();
    if (kId && s.toLowerCase() === kId.toLowerCase()) return true;
    if (/^(?:ENT|KNT|ID|NO|CAND|USR)[-_#]?\s*\d{3,}$/i.test(s)) return true;
    return false;
  };
  const validLegal = !isIdLikeLabel(person.name) ? String(person.name || '').trim() : '';
  const validFb = !isIdLikeLabel(person.fbName) ? String(person.fbName || '').trim() : '';
  const rawName = validLegal || validFb;
  const proxyName = String(person.proxyContactName || '').trim();
  const rawPtPartnerName = String(
    person.ptPartnerName || (person.contactChannelType === 'pt_partner' ? proxyName : '') || ''
  ).trim();
  const isPtPartnerRoute =
    person.contactChannelType === 'pt_partner' ||
    (!person.contactChannelType && (person.channel === 'pt' || Boolean(rawPtPartnerName)));
  const ptBaseName = rawPtPartnerName.replace(/[様さん]+$/, '').trim();
  const ptJp = ptBaseName ? `${ptBaseName}様` : 'PTパートナー様';
  const ptVi = ptBaseName || 'đối tác PT';
  const ptCandJp = rawName ? `${rawName}様` : '候補者様';
  const ptCandVi = rawName || 'ứng viên';
  const ptCandEn = rawName || 'the candidate';
  const ptCandMm = rawName || 'ကိုယ်စားလှယ်';

  if (isPtPartnerRoute) {
    return {
      vi: `Nếu ${ptCandVi} muốn tự chọn giờ tư vấn (Mendan 15 phút), nhờ ${ptVi} gửi giúp bạn link đặt lịch riêng bên dưới nhé:\n${cleanUrl}\nĐặt xong nhờ ${ptVi} báo giúp mình 1 tiếng để bên mình xác nhận lịch ạ!`,
      jp: `${ptCandJp}にてご自身で面談日時をお選びになる場合は、下記の予約リンク（無料オンライン面談・15分）をご共有いただけますでしょうか：\n${cleanUrl}\nご予約完了後、${ptJp}よりご一報いただけますと幸いです！`,
      en: `If ${ptCandEn} prefers to pick a 15-minute consultation slot directly, please share the booking link below:\n${cleanUrl}\nPlease let us know once it is booked so we can confirm!`,
      mm: `${ptCandMm} ကိုယ်တိုင် ၁၅ မိနစ် ဆွေးနွေးတိုင်ပင်မှု (Mendan) ရက်ချိန်း ရွေးချယ်လိုပါက အောက်ပါ Link ကို မျှဝေပေးပါခင်ဗျာ/ရှင် -\n${cleanUrl}\nရက်ချိန်းယူပြီးပါက အတည်ပြုနိုင်ရန် အကြောင်းကြားပေးပါနော်!`,
    };
  }

  return {
    vi: `Nếu tiện, bạn chọn khung giờ tư vấn (Mendan 15 phút) trực tiếp tại link bên dưới nhé:\n${cleanUrl}\nChọn giờ xong bạn nhắn báo mình 1 tiếng nha!`,
    jp: `ご都合のよろしい日時がございましたら、下記の予約リンクからオンライン面談（15分）をご予約いただけます：\n${cleanUrl}\nご予約後、一言お知らせいただけますと幸いです！`,
    en: `If convenient, please pick a slot directly for a free 15-minute consultation (Mendan) using the booking link below:\n${cleanUrl}\nPlease send a quick message once you book!`,
    mm: `အဆင်ပြေပါက အောက်ပါ Link မှတစ်ဆင့် ၁၅ မိနစ် အခမဲ့ ဆွေးနွေးတိုင်ပင်မှု (Mendan) ရက်ချိန်းကို တိုက်ရိုက်ရွေးချယ် ဘွတ်ကင်လုပ်နိုင်ပါသည် -\n${cleanUrl}\nရက်ချိန်းယူပြီးပါက မက်ဆေ့ချ်ဖြင့် တစ်ချက်အကြောင်းကြားပေးပါနော်!`,
  };
};

// ============================================================================
// RIREKISHO STANDALONE HTML BUILDER
// ============================================================================
const escapeHtml = (str = ''): string =>
  String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

export const buildRirekishoStandaloneHtml = (draft: RirekishoDraft): string => {
  const eduRowsHtml = (draft.educationRows || [])
    .map(
      (r) =>
        `<tr><td class="c">${escapeHtml(r.year)}</td><td class="c">${escapeHtml(
          r.month
        )}</td><td>${escapeHtml(r.content)}</td></tr>`
    )
    .join('');
  const workRowsHtml = (draft.workRows || [])
    .map(
      (r) =>
        `<tr><td class="c">${escapeHtml(r.year)}</td><td class="c">${escapeHtml(
          r.month
        )}</td><td>${escapeHtml(r.content)}</td></tr>`
    )
    .join('');
  const licRowsHtml = (draft.licenseRows || [])
    .map(
      (r) =>
        `<tr><td class="c">${escapeHtml(r.year)}</td><td class="c">${escapeHtml(
          r.month
        )}</td><td>${escapeHtml(r.content)}</td></tr>`
    )
    .join('');

  return `<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8" />
<title>履歴書_${escapeHtml(draft.fullName || '応募者')}</title>
<style>
  @page { size: A4 landscape; margin: 10mm; }
  * { box-sizing: border-box; }
  body {
    font-family: "Hiragino Kaku Gothic ProN", "Yu Gothic", "Meiryo", sans-serif;
    font-size: 10.5pt;
    color: #111;
    margin: 0;
    padding: 12px;
    background: #fff;
  }
  .sheet {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 16px;
    width: 100%;
    max-width: 1120px;
    margin: 0 auto;
  }
  .col {
    border: 2px solid #111;
    padding: 10px 12px;
    display: flex;
    flex-direction: column;
    gap: 8px;
  }
  .header-row {
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    border-bottom: 1.5px solid #111;
    padding-bottom: 4px;
  }
  .title { font-size: 18pt; font-weight: bold; letter-spacing: 0.35em; }
  .date { font-size: 9.5pt; }
  table { width: 100%; border-collapse: collapse; table-layout: fixed; }
  th, td {
    border: 1px solid #333;
    padding: 4px 6px;
    vertical-align: middle;
    word-break: break-word;
    font-size: 9.5pt;
  }
  th { background: #f3f4f6; font-weight: bold; text-align: center; }
  .subhead { background: #f8fafc; font-weight: bold; text-align: center; }
  .c { text-align: center; }
  .name-cell { font-size: 13pt; font-weight: bold; padding: 6px; }
  .box {
    border: 1px solid #333;
    padding: 6px 8px;
    font-size: 9.5pt;
  }
  .box-title { font-weight: bold; margin-bottom: 4px; font-size: 9pt; }
  .pre { white-space: pre-wrap; line-height: 1.45; min-height: 44px; }
  .photo-box {
    width: 84px;
    height: 112px;
    border: 1px dashed #666;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 8.5pt;
    color: #666;
    overflow: hidden;
    flex-shrink: 0;
    background: #fafafa;
  }
  .photo-box img {
    width: 100%;
    height: 100%;
    object-fit: cover;
  }
  @media print {
    body { padding: 0; }
    .no-print { display: none !important; }
  }
</style>
</head>
<body>
  <div class="sheet">
    <div class="col">
      <div class="header-row">
        <span class="title">履歴書</span>
        <span class="date">${escapeHtml(draft.dateStr)}</span>
      </div>
      <div style="display:flex; gap:8px; align-items:stretch;">
        <table style="flex:1;">
          <tr>
            <th style="width:26%">フリガナ</th>
            <td>${escapeHtml(draft.furigana)}</td>
          </tr>
          <tr>
            <th>氏名</th>
            <td class="name-cell">${escapeHtml(draft.fullName)}</td>
          </tr>
          <tr>
            <th>生年月日</th>
            <td>${escapeHtml(draft.birthDate)}（満 ${escapeHtml(draft.age)} 歳） ／ 性別：${escapeHtml(
    draft.gender
  )}</td>
          </tr>
        </table>
        <div class="photo-box">
          ${
            draft.photoDataUrl && draft.photoDataUrl.startsWith('data:image/')
              ? `<img src="${draft.photoDataUrl}" alt="証明写真" />`
              : '証明写真'
          }
        </div>
      </div>
      <table>
        <tr>
          <th style="width:22%">現住所</th>
          <td>〒${escapeHtml(draft.postalCode)}<br/>${escapeHtml(draft.address)}</td>
        </tr>
        <tr>
          <th>電話 / Email</th>
          <td>TEL：${escapeHtml(draft.phone)} ／ Mail：${escapeHtml(draft.email)}</td>
        </tr>
      </table>

      <table>
        <tr>
          <th>国籍</th>
          <th>在留期限</th>
          <th>在留資格</th>
        </tr>
        <tr>
          <td class="c">${escapeHtml(draft.nationality)}</td>
          <td class="c">${escapeHtml(draft.visaExpiry)}</td>
          <td class="c">${escapeHtml(draft.visaStatus)}</td>
        </tr>
      </table>

      <table>
        <tr>
          <th style="width:14%">年</th>
          <th style="width:10%">月</th>
          <th>学歴・職歴</th>
        </tr>
        <tr><td colspan="3" class="subhead">学 歴</td></tr>
        ${eduRowsHtml}
        <tr><td colspan="3" class="subhead">職 歴</td></tr>
        ${workRowsHtml}
      </table>

      <div class="box" style="flex:1;">
        <div class="box-title">本人希望記入欄（給料・職種・勤務時間・勤務地・その他についての希望）</div>
        <div class="pre">${escapeHtml(draft.personalRequests)}</div>
      </div>
    </div>

    <div class="col">
      <table>
        <tr>
          <th style="width:14%">年</th>
          <th style="width:10%">月</th>
          <th>免許・資格</th>
        </tr>
        ${licRowsHtml}
      </table>

      <table>
        <tr><th colspan="2" style="text-align:left;">話せる言語</th></tr>
        <tr>
          <th style="width:28%">母国語</th>
          <td>${escapeHtml(draft.nativeLanguage)}</td>
        </tr>
        <tr>
          <th>使用可能言語</th>
          <td>${escapeHtml(draft.availableLanguages)}</td>
        </tr>
      </table>

      <table>
        <tr><th colspan="2" style="text-align:left;">日本語能力CA評価</th></tr>
        <tr>
          <th style="width:28%">話す</th>
          <td>${escapeHtml(draft.caSpeaking)}</td>
        </tr>
        <tr>
          <th>聞く</th>
          <td>${escapeHtml(draft.caListening)}</td>
        </tr>
      </table>

      <div class="box" style="flex:1;">
        <div class="box-title">志望の動機、自己PRなど</div>
        <div style="font-weight:bold; font-size:9pt; margin-top:2px;">＜志望動機＞</div>
        <div class="pre">${escapeHtml(draft.motivation)}</div>
        <div style="font-weight:bold; font-size:9pt; margin-top:6px;">＜自己PR＞</div>
        <div class="pre">${escapeHtml(draft.selfPr)}</div>
      </div>

      <table>
        <tr>
          <th>アレルギー</th>
          <th>扶養家族数(配偶者を除く)</th>
          <th>配偶者 / 配偶者の扶養義務</th>
        </tr>
        <tr>
          <td class="c">${escapeHtml(draft.allergy)}</td>
          <td class="c">${escapeHtml(draft.dependentsCount)}</td>
          <td class="c">${escapeHtml(draft.spouse)} / ${escapeHtml(draft.spouseSupport)}</td>
        </tr>
      </table>
    </div>
  </div>
</body>
</html>`;
};

export const exportRirekishoToExcelFile = (draft: RirekishoDraft): string => {
  const safeName = String(draft.fullName || '応募者')
    .replace(/[\\/:*?"<>|\s]+/g, '_')
    .trim();
  const dateTag = new Date().toISOString().slice(0, 10);
  const fileName = `履歴書_${safeName}_${dateTag}.xlsx`;

  const aoa: Array<Array<string>> = [
    ['履 歴 書', '', draft.dateStr || ''],
    ['フリガナ', draft.furigana || '', ''],
    ['氏名', draft.fullName || '', ''],
    [
      '生年月日 / 年齢 / 性別',
      `${draft.birthDate || ''}（満 ${draft.age || ''} 歳）`,
      draft.gender || '',
    ],
    ['郵便番号 / 現住所', `〒${draft.postalCode || ''}`, draft.address || ''],
    ['電話番号 / Email', draft.phone || '', draft.email || ''],
    ['国籍 / 在留期限 / 在留資格', draft.nationality || '', `${draft.visaExpiry || ''} / ${draft.visaStatus || ''}`],
    [],
    ['年', '月', '学 歴'],
    ...(draft.educationRows || []).map((r) => [r.year || '', r.month || '', r.content || '']),
    ['年', '月', '職 歴'],
    ...(draft.workRows || []).map((r) => [r.year || '', r.month || '', r.content || '']),
    [],
    ['年', '月', '免許・資格'],
    ...(draft.licenseRows || []).map((r) => [r.year || '', r.month || '', r.content || '']),
    [],
    ['話せる言語（母国語）', draft.nativeLanguage || '', ''],
    ['使用可能言語', draft.availableLanguages || '', ''],
    ['日本語能力CA評価（話す）', draft.caSpeaking || '', ''],
    ['日本語能力CA評価（聞く）', draft.caListening || '', ''],
    [],
    ['志望動機', draft.motivation || '', ''],
    ['自己PR', draft.selfPr || '', ''],
    ['本人希望記入欄', draft.personalRequests || '', ''],
    [],
    ['アレルギー', draft.allergy || '', ''],
    ['扶養家族数(配偶者を除く)', draft.dependentsCount || '', ''],
    ['配偶者 / 配偶者の扶養義務', `${draft.spouse || ''} / ${draft.spouseSupport || ''}`, ''],
  ];

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 24 }, { wch: 24 }, { wch: 52 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, '履歴書');
  XLSX.writeFile(wb, fileName);
  return fileName;
};

const COMPOUND_INDUSTRY_DOT_TERMS = [
  '素形材・産業機械・電気電子情報関連製造業',
  '造船・舶用工業',
  '物流・倉庫',
  'コンビニ・小売（アルバイト）',
  'コンビニ・小売',
  '建築・土木',
  '建設・土木',
];

export const splitDesiredIndustriesSafely = (raw = ''): string[] => {
  const original = String(raw || '').trim();
  if (!original) return [];

  let masked = original;
  const restoredMap: Array<{ placeholder: string; value: string }> = [];
  COMPOUND_INDUSTRY_DOT_TERMS.forEach((term, idx) => {
    if (masked.includes(term)) {
      const placeholder = `__CMP_IND_${idx}__`;
      masked = masked.split(term).join(placeholder);
      restoredMap.push({ placeholder, value: term });
    }
  });

  const tokens: string[] = [];
  let buf = '';
  let depth = 0;

  for (let i = 0; i < masked.length; i += 1) {
    const ch = masked[i];
    if (ch === '(' || ch === '（' || ch === '[' || ch === '【') {
      depth += 1;
      buf += ch;
      continue;
    }
    if (ch === ')' || ch === '）' || ch === ']' || ch === '】') {
      if (depth > 0) depth -= 1;
      buf += ch;
      continue;
    }
    if (
      depth === 0 &&
      (ch === '/' ||
        ch === '／' ||
        ch === '・' ||
        ch === '、' ||
        ch === ',' ||
        ch === '，' ||
        ch === ';' ||
        ch === '；' ||
        ch === '+' ||
        ch === '＋' ||
        ch === '&' ||
        ch === '＆' ||
        ch === '\n' ||
        ch === '\r')
    ) {
      const piece = buf.trim();
      if (piece) tokens.push(piece);
      buf = '';
      continue;
    }
    buf += ch;
  }
  const last = buf.trim();
  if (last) tokens.push(last);

  const expanded: string[] = [];
  tokens.forEach((rawToken) => {
    let restored = rawToken;
    for (const item of restoredMap) {
      restored = restored.split(item.placeholder).join(item.value);
    }
    const clean = restored.replace(/\s+/g, ' ').trim();
    if (!clean) return;
    // Also split explicit conjunctions outside parentheses e.g. "宿泊 hoặc 食品製造" / "宿泊と外食"
    const conjParts = clean
      .split(/\s+(?:hoặc|và|and|or|と|および|または)\s+/i)
      .map((p) => p.trim())
      .filter(Boolean);
    expanded.push(...conjParts);
  });

  return expanded.filter((t) => {
    if (!t || t === '要確認' || t === '不明' || t === '未定') return false;
    // Reject orphan parenthesis fragments like "ホール等）" or "アルバイト（飲食"
    const openCount = (t.match(/[（(\[【]/g) || []).length;
    const closeCount = (t.match(/[）)\]】]/g) || []).length;
    if (openCount !== closeCount) return false;
    return true;
  });
};

const INDUSTRY_PLACEHOLDER_RE =
  /^(?:未設定|未入力|未定|不明|要確認|なし|無|chưa\s*rõ|chưa\s*chọn|選択してください|-+|—+|n\/a|null|undefined)$/i;

function matchCanonicalIndustryCore(token: string): string | null {
  const s = token.replace(/^[・\-*•●○\d+.、\s]+/, '').trim();
  if (!s || INDUSTRY_PLACEHOLDER_RE.test(s)) return null;

  if (/素形材|産業機械|電気電子|電気・電子|情報関連製造/i.test(s)) {
    return '素形材・産業機械・電気電子情報関連製造業';
  }
  if (/造船|舶用/i.test(s)) {
    return '造船・舶用工業';
  }
  if (
    /飲食料品|食品製造|食品加工|食品工場|弁当製造|惣菜製造|製菓|精肉加工|chế\s*biến\s*thực\s*phẩm|food\s*(?:processing|manufacturing)/i.test(
      s
    ) ||
    /^(?:食品|飲料製造|bento|thực\s*phẩm)$/i.test(s)
  ) {
    return '飲食料品製造業';
  }
  if (
    /物流\s*[・\/]?\s*倉庫|物流倉庫|ロジスティクス|倉庫内作業|倉庫作業|ピッキング|仕分け|logistics|kho\s*(?:vận|bãi)|nhà\s*kho/i.test(
      s
    ) ||
    /^(?:物流|倉庫|梱包)$/i.test(s)
  ) {
    return '物流・倉庫';
  }
  if (
    /自動車整備|整備士|車整備|自動車修理|板金塗装|bảo\s*dưỡng\s*(?:ô\s*tô|xe)|sửa\s*xe/i.test(
      s
    )
  ) {
    return '自動車整備';
  }
  if (
    /自動車運送|運送業?|トラック(?:運転手|ドライバー)?|ドライバー|配送|宅配|バス運転手|タクシー|陸運|vận\s*tải|lái\s*xe|tài\s*xế/i.test(
      s
    )
  ) {
    return '自動車運送業';
  }
  if (
    /外食業?|飲食店|レストラン|居酒屋|カフェ|調理補助|キッチン|ホール|nhà\s*hàng|quán\s*ăn|ẩm\s*thực/i.test(
      s
    ) ||
    /^(?:飲食|接客)$/i.test(s)
  ) {
    return '外食業';
  }
  if (
    /介護|特養|特別養護|デイサービス|グループホーム|有料老人|老健|訪問介護|初任者研修|kaigo|điều\s*dưỡng|hộ\s*lý/i.test(
      s
    )
  ) {
    return '介護';
  }
  if (
    /宿泊|ホテル|旅館|フロント|ベッドメイク|客室清掃|khách\s*sạn|lưu\s*trú/i.test(
      s
    )
  ) {
    return '宿泊';
  }
  if (
    /ビルクリーニング|ビルメン|建物清掃|ビル清掃|清掃|vệ\s*sinh(?:\s*tòa\s*nhà)?|building\s*clean(?:ing)?/i.test(
      s
    )
  ) {
    return 'ビルクリーニング';
  }
  if (
    /建設業?|建築|土木|足場|とび|型枠|鉄筋|内装|配管|電気工事|xây\s*dựng/i.test(
      s
    )
  ) {
    return '建設';
  }
  if (/農業|農作業|耕種|畜産|酪農|施設園芸|nông\s*nghiệp/i.test(s)) {
    return '農業';
  }
  if (/漁業|養殖|水産養殖|ngư\s*nghiệp/i.test(s)) {
    return '漁業';
  }
  if (/航空|グランドハンドリング|空港地上支援|航空機整備/i.test(s)) {
    return '航空';
  }
  if (/リネンサプライ|リネン/i.test(s)) {
    return 'リネンサプライ';
  }
  return null;
}

export const normalizeCandidateIndustryToken = (rawToken = ''): string => {
  const s = String(rawToken || '')
    .replace(/^[・\-*•●○\d+.、\s]+/, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s || INDUSTRY_PLACEHOLDER_RE.test(s)) return '';

  const canonical = matchCanonicalIndustryCore(s);
  if (canonical) return canonical;

  // Compact whitespace variant check (e.g. "食品 製造" -> "食品製造" -> "飲食料品製造業")
  const compact = s.replace(/\s+/g, '');
  if (compact !== s) {
    const compactCanonical = matchCanonicalIndustryCore(compact);
    if (compactCanonical) return compactCanonical;
  }

  return s;
};

export const extractNormalizedCandidateIndustries = (raw = ''): string[] => {
  const parts = splitDesiredIndustriesSafely(raw);
  const out: string[] = [];
  const seen = new Set<string>();

  for (const part of parts) {
    // If part has spaces (e.g. "宿泊 食品製造") where each piece is a recognized industry (e.g. >=2 distinct canonical fields), expand cleanly
    const spaceChunks = part.split(/[\s\u3000]+/).filter(Boolean);
    if (spaceChunks.length >= 2) {
      const chunkCanonicals = spaceChunks.map((chunk) => matchCanonicalIndustryCore(chunk));
      const distinctChunkCanonicals = new Set(chunkCanonicals.filter(Boolean));
      if (chunkCanonicals.every((c) => Boolean(c)) && distinctChunkCanonicals.size >= 2) {
        for (const c of chunkCanonicals) {
          if (c && !seen.has(c)) {
            seen.add(c);
            out.push(c);
          }
        }
        continue;
      }
    }

    const normalized = normalizeCandidateIndustryToken(part);
    if (normalized && !seen.has(normalized)) {
      seen.add(normalized);
      out.push(normalized);
    }
  }

  return out;
};

export interface CandidateIndustryFilterOption {
  value: string;
  count: number;
  label: string;
}

export const buildCandidateIndustryFilterOptions = (
  candidates: Array<{ desiredIndustry?: string }>
): CandidateIndustryFilterOption[] => {
  const counts = new Map<string, number>();
  for (const cand of candidates) {
    const industries = extractNormalizedCandidateIndustries(cand.desiredIndustry || '');
    for (const ind of industries) {
      counts.set(ind, (counts.get(ind) || 0) + 1);
    }
  }
  return Array.from(counts.entries())
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'ja'))
    .map(([value, count]) => ({
      value,
      count,
      label: `${value} (${count})`,
    }));
};

export const isCleanProposedCompanyOption = (raw = ''): boolean => {
  const s = String(raw || '').trim();
  if (!s || s.length > 25) return false;
  if (/^(?:求人票|送付|提案|紹介|確認|連絡|未定|なし|不明|要確認|ENT-\d+|-+$)/i.test(s)) {
    return false;
  }
  if (/(?:しました|予定|済み|ため|ですが|ので|から|。\s*$|送付済)/.test(s)) {
    return false;
  }
  return true;
};

// ============================================================================
// SECTION 1/2/4/6 SYNCHRONIZED HELPERS (PHONE SEARCH, REPLY QUEUE, RESIDENCE, FB ROTATION)
// ============================================================================

export const normalizePhoneDigits = (raw?: string | null): string =>
  String(raw || '')
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/\D/g, '');

export const matchesNormalizedPhoneOrQuery = (
  fields: Array<string | undefined | null>,
  query: string
): boolean => {
  const cleanQ = String(query || '').trim().toLowerCase();
  if (!cleanQ) return true;
  const qDigits = normalizePhoneDigits(cleanQ);
  const textMatch = fields.some((f) => String(f || '').toLowerCase().includes(cleanQ));
  if (textMatch) return true;
  if (qDigits.length >= 3) {
    return fields.some((f) => {
      const fDigits = normalizePhoneDigits(f);
      return Boolean(fDigits) && fDigits.includes(qDigits);
    });
  }
  return false;
};

export const getEffectiveReplyQueueStatus = (person: Partial<Candidate> = {}): ReplyQueueStatus => {
  if (
    person.replyQueueStatus === 'replied' ||
    person.replyQueueStatus === 'unsent' ||
    person.replyQueueStatus === 'waiting_reply'
  ) {
    return person.replyQueueStatus;
  }
  if ((person.sendAttemptCount || 0) > 0 || Boolean(person.lastSentAt)) {
    return 'waiting_reply';
  }
  return 'unsent';
};

export const getWaitingReplyDays = (
  person: Partial<Candidate> = {},
  todayYmd?: string
): number => {
  const rawRef = String(person.lastSentAt || person.lastContactDate || '').trim();
  if (!rawRef) return 0;
  const ts = parseFlexibleDateToTimestamp(rawRef.slice(0, 10), 2026);
  if (!ts) return 0;
  const baseDate = todayYmd
    ? new Date(`${todayYmd}T00:00:00`)
    : new Date(new Date().getFullYear(), new Date().getMonth(), new Date().getDate());
  return Math.max(0, Math.floor((baseDate.getTime() - ts) / 86400000));
};

const getCandidateActivityTimestampMs = (person: Partial<Candidate> = {}): number => {
  const updatedMs = person.updatedAt ? Date.parse(person.updatedAt) : 0;
  if (updatedMs && !Number.isNaN(updatedMs)) return updatedMs;
  const lastContactTs = parseFlexibleDateToTimestamp(person.lastContactDate || '', 2026);
  if (lastContactTs > 0) return lastContactTs;
  const lastSentTs = parseFlexibleDateToTimestamp(
    String(person.lastSentAt || '').slice(0, 10),
    2026
  );
  if (lastSentTs > 0) return lastSentTs;
  return 0;
};

export const compareCandidatesByReplyQueue = (
  a: Candidate,
  b: Candidate,
  sortDir: 'newest' | 'oldest' = 'newest'
): number => {
  const rankOf = (c: Candidate): number => {
    const st = getEffectiveReplyQueueStatus(c);
    if (st === 'replied') return 0; // Top 1: 🔥 返信あり（要対応）
    if (st === 'unsent') return 1; // Top 2: 🆕 未送信・未連絡
    return 2; // Bottom: 📤 送信済（返信待ち）
  };
  const rA = rankOf(a);
  const rB = rankOf(b);
  if (rA !== rB) return rA - rB;

  const tsA = getCandidateActivityTimestampMs(a);
  const tsB = getCandidateActivityTimestampMs(b);
  if (tsA !== tsB) {
    return sortDir === 'oldest' ? tsA - tsB : tsB - tsA;
  }
  return String(a.id || '').localeCompare(String(b.id || ''));
};

export const shouldAutoResurfacePausedCandidate = (
  person: Partial<Candidate> = {},
  todayYmd?: string
): boolean => {
  const st = String(person.progressStatus || '').trim();
  if (st !== '保留・連絡待ち（資格取得後再開）') return false;
  const rem = String(person.resumeReminderDate || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(rem)) return false;
  const today =
    todayYmd ||
    new Date(Date.now() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10);
  return rem <= today;
};

/**
 * Extract confirmed current prefecture STRICTLY from `address` ONLY.
 * NEVER infer or guess from `desiredArea`, memo, or anything else.
 * Returns empty string if `address` has no confirmed prefecture.
 */
export const extractConfirmedResidencePrefecture = (address?: string): string => {
  const clean = String(address || '').trim();
  if (!clean) return '';
  if (/^(?:未定|不明|未確認|未記入|未入力|なし|無|n\/a|-+|—+)$/i.test(clean)) {
    return '';
  }
  for (const pref of PREFECTURE_PATTERNS) {
    if (pref.rx.test(clean)) {
      return pref.shortLabel;
    }
  }
  return '';
};

export const resolveCandidateNativePitchLang = (
  nationality?: string
): 'vi' | 'mm' | 'id' | 'jp' => {
  const nat = normalizeCandidateNationality(nationality);
  if (nat === 'ベトナム') return 'vi';
  if (nat === 'ミャンマー') return 'mm';
  if (nat === 'インドネシア') return 'id';
  return 'jp';
};

export const buildSingleJobCandidatePitch = (
  person: Partial<Candidate> = {},
  comp: KyujinCompany,
  slot: KyujinSlot
): { lang: 'vi' | 'mm' | 'id' | 'jp'; text: string } => {
  const lang = resolveCandidateNativePitchLang(person.nationality);
  const displayName =
    (!isInvalidDisplayName(person.fbName) && String(person.fbName || '').trim()) ||
    (!isInvalidDisplayName(person.name) && String(person.name || '').trim()) ||
    '';

  const jobCode = formatAnonymousJobCodeBadge(comp, slot);
  const industry = slot.industry || comp.industry || '特定技能';
  const rawArea = formatPublicArea(slot.area || '') || slot.area || '日本国内';
  const publicAreaJp =
    anonymizeKyujinTextForCandidate(rawArea, comp, slot, 'jp')
      .replace(/(?:当施設|当事業所|当該企業)/g, '')
      .replace(/^[（(\s、・/:：]+|[）)\s、・/:：]+$/g, '')
      .trim() || '日本国内';
  const salary = String(slot.salary || '').trim() || '要相談';
  const netSalary = String(slot.estimatedNetSalary || '').trim();
  const housing = String(slot.housingSupport || '').trim() || '要確認';
  const minJlpt = String(slot.minJlpt || '').trim() || '応相談';

  if (lang === 'vi') {
    const body = buildAnonymousJobPostText(comp, slot, 'vi');
    const greet = displayName
      ? `Chào ${displayName} nhé! Bên mình vừa lọc được 1 đơn mới rất khớp với điều kiện của bạn (ẩn danh tên công ty trước phỏng vấn):`
      : `Chào bạn nhé! Bên mình vừa lọc được 1 đơn mới rất khớp với điều kiện của bạn (ẩn danh tên công ty trước phỏng vấn):`;
    return {
      lang,
      text: `${greet}\n\n${body}\n\nNếu bạn thấy phù hợp, nhắn lại để mình sắp xếp giữ suất phỏng vấn sớm nhất nhé!`,
    };
  }

  if (lang === 'mm') {
    const greetMm = displayName ? `မင်္ဂလာပါ ${displayName}!` : 'မင်္ဂလာပါ!';
    return {
      lang,
      text: `${greetMm} သင့်အခြေအနေနှင့် ကိုက်ညီသော အလုပ်အကိုင်အသစ်တစ်ခုကို မိတ်ဆက်ပေးလိုပါသည် (အင်တာဗျူးမတိုင်မီ ကုမ္ပဏီအမည်ကို လျှို့ဝှက်ထားပါသည်) -\n\n・အလုပ်ကုဒ်: ${jobCode}\n・လုပ်ငန်းအမျိုးအစား: ${industry}\n・နေရာ: ${publicAreaJp}\n・လစာ: ${salary}${netSalary ? ` (ခန့်မှန်းလက်တင်: ${netSalary})` : ''}\n・ဂျပန်စာလိုအပ်ချက်: ${minJlpt}\n・အဆောင်: ${housing}\n\nစိတ်ဝင်စားပါက အင်တာဗျူးစီစဉ်ပေးနိုင်ရန် ပြန်လည်ဆက်သွယ်ပေးပါနော်!`,
    };
  }

  if (lang === 'id') {
    const greetId = displayName ? `Halo ${displayName}!` : 'Halo!';
    return {
      lang,
      text: `${greetId} Kami punya rekomendasi lowongan Tokutei Ginou terbaru yang cocok dengan profil Anda (nama perusahaan dirahasiakan sebelum interview):\n\n・Kode Lowongan: ${jobCode}\n・Bidang: ${industry}\n・Lokasi: ${publicAreaJp}\n・Gaji: ${salary}${netSalary ? ` (Estimasi bersih: ${netSalary})` : ''}\n・Level Bahasa Jepang: ${minJlpt}\n・Asrama / Tempat tinggal: ${housing}\n\nJika berminat, silakan balas pesan ini agar kami segera jadwalkan interview untuk Anda!`,
    };
  }

  // 'jp'
  const bodyJp = buildAnonymousJobPostText(comp, slot, 'jp');
  const greetJp = displayName
    ? `${displayName}さん、こんにちは！ご希望条件に合う新しい非公開求人がございますのでご案内いたします。`
    : 'こんにちは！ご希望条件に合う新しい非公開求人がございますのでご案内いたします。';
  return {
    lang: 'jp',
    text: `${greetJp}\n\n${bodyJp}`,
  };
};

export interface KyujinFbRotationItem {
  company: KyujinCompany;
  slot: KyujinSlot;
  status: 'never' | 'due_7d' | 'recent_ok';
  daysSinceLastPost: number | null;
  postCount: number;
  lastPostedDate: string;
  isRecommendedToday: boolean;
}

export const evaluateKyujinFbPostingRotation = (
  kyujins: KyujinCompany[] = [],
  todayYmd?: string
): {
  todayYmd: string;
  todayWeekdayJa: string;
  items: KyujinFbRotationItem[];
  recommendedToday: KyujinFbRotationItem[];
  unpostedCount: number;
  dueCount: number;
} => {
  const today =
    todayYmd ||
    new Date(Date.now() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10);
  const [yy, mm, dd] = today.split('-').map(Number);
  const dt = new Date(Date.UTC(yy || 2026, (mm || 1) - 1, dd || 1));
  const dow = dt.getUTCDay();
  const weekdayJa = ['日', '月', '火', '水', '木', '金', '土'][dow] || '月';

  const activeSlots: Array<{ company: KyujinCompany; slot: KyujinSlot }> = [];
  kyujins.forEach((company) => {
    const compClosed = /終了|停止|停止中|クローズ/.test(String(company.recruitmentStatus || ''));
    if (compClosed) return;
    (company.areaBreakdown || []).forEach((slot) => {
      const slotClosed = /終了|停止|停止中|クローズ/.test(String(slot.recruitmentStatus || ''));
      if (!slotClosed) {
        activeSlots.push({ company, slot });
      }
    });
  });

  const allItems: KyujinFbRotationItem[] = activeSlots.map(({ company, slot }) => {
    const dates = Array.isArray(slot.fbPostedDates)
      ? slot.fbPostedDates.filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d)).sort()
      : [];
    const lastPostedDate =
      (slot.lastFbPostedDate && /^\d{4}-\d{2}-\d{2}$/.test(slot.lastFbPostedDate)
        ? slot.lastFbPostedDate
        : '') ||
      dates[dates.length - 1] ||
      '';
    const postCount =
      typeof slot.fbPostCount === 'number' && slot.fbPostCount >= dates.length
        ? slot.fbPostCount
        : dates.length;

    let daysSinceLastPost: number | null = null;
    if (lastPostedDate) {
      const [ly, lm, ld] = lastPostedDate.split('-').map(Number);
      const lastDt = new Date(Date.UTC(ly, lm - 1, ld));
      daysSinceLastPost = Math.max(0, Math.floor((dt.getTime() - lastDt.getTime()) / 86400000));
    }

    const status: KyujinFbRotationItem['status'] =
      !lastPostedDate || postCount === 0
        ? 'never'
        : daysSinceLastPost !== null && daysSinceLastPost >= 7
        ? 'due_7d'
        : 'recent_ok';

    return {
      company,
      slot,
      status,
      daysSinceLastPost,
      postCount,
      lastPostedDate,
      isRecommendedToday: false,
    };
  });

  // Sort eligible pool: never posted first, then oldest posted (>=7 days)
  const eligible = allItems
    .filter((it) => it.status === 'never' || it.status === 'due_7d')
    .sort((a, b) => {
      if (a.status !== b.status) return a.status === 'never' ? -1 : 1;
      const dA = a.daysSinceLastPost ?? 9999;
      const dB = b.daysSinceLastPost ?? 9999;
      if (dA !== dB) return dB - dA;
      return `${a.company.id}_${a.slot.slotId}`.localeCompare(`${b.company.id}_${b.slot.slotId}`);
    });

  // Evenly distribute across 7 days (minimum 3/day up to Math.ceil(totalActive/7) or max 8)
  const targetDailyCount = Math.min(
    Math.max(3, Math.ceil(Math.max(activeSlots.length, 1) / 7)),
    8
  );
  // Rotate starting offset softly over eligible due items while always prioritizing never-posted first
  const neverList = eligible.filter((e) => e.status === 'never');
  const dueList = eligible.filter((e) => e.status === 'due_7d');
  const pickedIds = new Set<string>();
  const recommendedToday: KyujinFbRotationItem[] = [];

  const pushPick = (item: KyujinFbRotationItem) => {
    const key = `${item.company.id}::${item.slot.slotId}`;
    if (pickedIds.has(key) || recommendedToday.length >= targetDailyCount) return;
    pickedIds.add(key);
    item.isRecommendedToday = true;
    recommendedToday.push(item);
  };

  // Pick unposted evenly (rotate by day of week when pool is large, otherwise first items)
  if (neverList.length > targetDailyCount) {
    const sliceIdx = (dow * 2) % neverList.length;
    for (let i = 0; i < neverList.length && recommendedToday.length < targetDailyCount; i++) {
      pushPick(neverList[(sliceIdx + i) % neverList.length]);
    }
  } else {
    neverList.forEach(pushPick);
  }
  dueList.forEach(pushPick);

  return {
    todayYmd: today,
    todayWeekdayJa: weekdayJa,
    items: allItems,
    recommendedToday,
    unpostedCount: allItems.filter((i) => i.status === 'never').length,
    dueCount: eligible.length,
  };
};

const translateKyujinIndustryToEn = (raw = ''): string => {
  const s = String(raw || '').trim();
  if (/技人国|技術・人文知識・国際業務/i.test(s)) return '技術・人文知識・国際業務（技人国）';
  if (/介護|kaigo/i.test(s)) return 'Nursing Care (Kaigo)';
  if (/外食|レストラン|居酒屋|飲食店/i.test(s)) return 'Food Service';
  if (/宿泊|ホテル|旅館/i.test(s)) return 'Accommodation';
  if (/飲食料品|食品製造/i.test(s)) return 'Food Manufacturing';
  if (/ビルクリーニング|清掃/i.test(s)) return 'Building Cleaning';
  if (/自動車運送|ドライバー|運送/i.test(s)) return 'Automobile Transport';
  if (/物流|倉庫/i.test(s)) return 'Logistics Warehouse';
  if (/建設/i.test(s)) return 'Construction';
  if (/自動車整備/i.test(s)) return 'Auto Maintenance';
  if (/農業/i.test(s)) return 'Agriculture';
  return 'Tokutei Ginou';
};

const sanitizeTextForEnMmOutput = (raw = '', fallback = ''): string => {
  const s = stripKyujinFormBoilerplate(String(raw || '').trim());
  if (!s) return fallback;
  let out = s
    .replace(/Có đào tạo bài bản từ đầu,?\s*ưu tiên ứng viên vui vẻ giao tiếp được\.?/gi, 'Full training provided from scratch; cheerful communication preferred')
    .replace(/Có đào tạo bài bản(?:\s*từ đầu)?(?:[,，.・\s]*hỗ trợ[^()（）\n。]*)?\.?/gi, 'Full training provided from scratch')
    .replace(/Đào tạo bài bản(?:\s*từ đầu)?\.?/gi, 'Full training provided')
    .replace(/Ưu tiên có kinh nghiệm chăm sóc tại viện hoặc chứng chỉ Shoninsha\.?/gi, 'Care experience or Shoninsha certification preferred')
    .replace(/Ưu tiên ứng viên vui vẻ,?\s*giao tiếp(?:\s*(?:tốt|được))?\.?/gi, 'Cheerful communication preferred')
    .replace(/Cần có bằng lái xe thường tại Nhật,?\s*công ty hỗ trợ thi nâng bằng\.?/gi, 'Japanese regular driver license required; upgrade support provided')
    .replace(/Không yêu cầu kinh nghiệm nhà hàng trước đó,?\s*đào tạo bài bản\.?/gi, 'No prior restaurant experience required; full training provided')
    .replace(/Nhận du học sinh\s*\/\s*người giữ visa gia đình,?\s*bao ăn 1 bữa\.?/gi, 'Students & Dependent visa holders welcome; 1 free meal included')
    .replace(/Tuần\s*3[-〜~]?5\s*buổi\s*\(?tối đa\s*28h\/tuần\s*cho\s*DHS\)?/gi, '3-5 shifts/week (max 28h/week for students)')
    .replace(/Không yêu cầu kinh nghiệm\s*\(未経験OK\)/gi, 'No experience required')
    .replace(/Yêu cầu có kinh nghiệm\s*\(経験者必須\)/gi, 'Experience required')
    .replace(/Ưu tiên có kinh nghiệm(?:\s*\/\s*Không yêu cầu bắt buộc)?\s*\(未経験可・経験者優遇\)/gi, 'No experience required (experienced preferred)')
    .replace(/Không yêu cầu kinh nghiệm(?:\s*trước đó)?/gi, 'No experience required')
    .replace(/Không cần kinh nghiệm/gi, 'No experience required')
    .replace(/Yêu cầu có kinh nghiệm/gi, 'Experience required')
    .replace(/自社寮あり/g, 'Company Dormitory Available')
    .replace(/借上げ宿舎あり/g, 'Company-leased Housing Available')
    .replace(/寮・社宅あり/g, 'Dormitory / Housing Support Available')
    .replace(/❌?\s*提供無/g, 'No company housing provided')
    .replace(/⚠️?\s*要確認/g, 'Ask for details')
    .replace(/完全週休(\d+)日制/g, '$1 days off/week')
    .replace(/週休(\d+)日制/g, '$1 days off/week')
    .replace(/年間休日(?:日数)?/g, 'Annual holidays: ')
    .replace(/(\d+)\s*日\s*\/\s*年/g, '$1 days/year')
    .replace(/(\d+)\s*日/g, '$1 days')
    .replace(/年(\d+)回/g, '$1 times/year')
    .replace(/約\s*/g, 'Est. ')
    .replace(/月給/g, 'Monthly ')
    .replace(/時給/g, 'Hourly ')
    .replace(/(\d+(?:\.\d+)?)\s*万円/g, '$10,000 JPY')
    .replace(/(\d[\d,]*)\s*円/g, '$1 JPY')
    .replace(/日常会話/g, 'Daily Conversation')
    .replace(/不問/g, 'No requirement')
    .replace(/応相談/g, 'Negotiable')
    .replace(/夜勤含む/g, 'incl. night shift')
    .replace(/夜勤なし|日勤のみ/g, 'Day shift only')
    .replace(/シフト制/g, 'Shift work')
    .replace(/寮費控除後/g, 'after dorm fee')
    .replace(/昇給あり/g, 'Salary raise available')
    .replace(/まかない無料/g, 'Free staff meal')
    .replace(/業績連動/g, 'Performance-based')
    .replace(/\bTrao đổi khi phỏng vấn\b|\bThỏa thuận\b/gi, 'Negotiable')
    .replace(/\bXác nhận khi phỏng vấn\b/gi, 'Confirm at interview')
    .replace(/\bKhông hỗ trợ\b|\bKhông có\b/gi, 'None')
    .replace(/\bBao ăn\s*(\d+)?\s*bữa\b/gi, 'Free meal included')
    .replace(/\s*[|｜]+\s*/g, ' / ')
    .replace(/\s{2,}/g, ' ')
    .trim();

  if (hasVietnameseLeakage(out)) {
    out = stripVietnameseParentheticals(out);
    const cleanedParts = out
      .split(/\s*(?:\/|／|;|；|\n|。)\s*/)
      .map((part) => stripVietnameseParentheticals(part).trim())
      .filter((part) => part && !hasVietnameseLeakage(part));
    out = cleanedParts.join(' / ');
    if (VI_DIACRITIC_CHAR_RX.test(out)) {
      out = out
        .replace(/[^、。・\n/／：:（()）]*[ÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂĐĨŨƠàáâãèéêìíòóôõùúăđĩũơƯĂẠẢẤẦẨẪẬẮẰẲẴẶẸẺẼỀỀỂẾưăạảấầẩẫậắằẳẵặẹẻẽềềểếỄỆỈỊỌỎỐỒỔỖỘỚỜỞỠỢỤỦỨỪễệỉịọỏốồổỗộớờởỡợụủứừỬỮỰỲỴÝỶỸửữựỳỵỷỹ][^、。・\n/／：:（()）]*/g, '')
        .trim();
    }
  }
  out = out
    .replace(/\(\s*[、,・/\s]*\)|（\s*[、,・/\s]*）/g, '')
    .replace(/^[・、,\s/／]+|[・、,\s/／]+$/g, '')
    .replace(/\s{2,}/g, ' ')
    .trim();
  return out || fallback;
};

export const buildFbJobRecruitPostCopy = (
  comp: KyujinCompany,
  slot: KyujinSlot,
  lang: 'vi' | 'jp' | 'en' | 'mm' = 'vi'
): string => {
  if (lang === 'jp') {
    const body = buildAnonymousJobPostText(comp, slot, 'jp')
      .split('\n')
      .map((line) => (hasVietnameseLeakage(line) ? sanitizeTextForJpOutput(stripVietnameseParentheticals(line)) : line))
      .join('\n');
    return `${body}\n\n📩 ご応募・ご相談はメッセージ（DM）またはコメントにてお気軽にお知らせください！（無料オンライン面談の予約リンクは個別にお送りします）`;
  }

  const jobCode = formatAnonymousJobCodeBadge(comp, slot);
  const repTitle = resolveKyujinRepresentativeTitleIndustry(comp, slot);
  const industryEn = repTitle.en;
  const rawArea = formatPublicArea(slot.area || '') || slot.area || 'Japan';
  const cleanArea =
    sanitizeTextForEnMmOutput(
      anonymizeKyujinTextForCandidate(rawArea, comp, slot, 'en')
        .replace(/(?:当施設|当事業所|当該企業|Cơ sở tuyển dụng|Doanh nghiệp đối tác)/g, '')
        .replace(/^[（(\s、・/:：]+|[）)\s、・/:：]+$/g, '')
        .trim(),
      'Japan'
    ) || 'Japan';
  const salary = sanitizeTextForEnMmOutput(slot.salary || slot.hourlyWage || '', 'Negotiable');
  const netSalary = slot.estimatedNetSalary
    ? sanitizeTextForEnMmOutput(slot.estimatedNetSalary, '')
    : '';
  const bonusDetailEn = slot.bonusDetail
    ? sanitizeTextForEnMmOutput(
        anonymizeKyujinTextForCandidate(slot.bonusDetail, comp, slot, 'en'),
        ''
      )
    : '';
  const bonus =
    slot.bonus === '賞与あり'
      ? bonusDetailEn
        ? `Yes (${bonusDetailEn})`
        : 'Yes'
      : slot.bonus === '賞与なし'
      ? 'No'
      : 'Ask for details';
  const minJlpt = sanitizeTextForEnMmOutput(slot.minJlpt || '', 'N4 / Conversational');
  const holidays = sanitizeTextForEnMmOutput(slot.holidays || '', 'Shift / Negotiable');
  const housing = sanitizeTextForEnMmOutput(
    slot.housingSupport || '',
    'Dorm / Housing support available'
  );
  const expEn = sanitizeTextForEnMmOutput(
    `${slot.experienceRequirement || ''} ${slot.experienceDetail || ''}`.trim(),
    'No experience required'
  );
  const rawDescClean = anonymizeKyujinTextForCandidate(
    sanitizeJobDescriptionForCandidate(slot.jobDescription || ''),
    comp,
    slot,
    'en'
  );
  const jobDescEn = sanitizeTextForEnMmOutput(
    rawDescClean,
    `${industryEn} operations (details shared during consultation)`
  );

  if (lang === 'en') {
    const enNationalityLines = buildKyujinNationalityLines(comp, slot, 'en');
    return [
      `📢 [JOB OPENING ${jobCode} | ${industryEn}]`,
      `📍 Location: ${cleanArea}`,
      `💼 Job Details: ${jobDescEn}`,
      `✨ Experience: ${expEn}`,
      `🗣️ Japanese Level: ${minJlpt}`,
      ...enNationalityLines,
      `💰 Salary: ${salary}${netSalary ? ` (Est. take-home: ${netSalary})` : ''}`,
      `🎁 Bonus: ${bonus}`,
      `⏰ Holidays: ${holidays}`,
      `🏠 Housing: ${housing}`,
      '',
      '✅ 100% Free Support: Resume (Rirekisho) creation, interview coaching & visa renewal/change!',
      '📩 Interested? Send us a DM or comment below! (The free 15-min consultation booking link is shared separately in chat.)',
    ].join('\n');
  }

  if (lang === 'mm') {
    const mmNationalityLines = buildKyujinNationalityLines(comp, slot, 'mm');
    const bonusMm =
      slot.bonus === '賞与あり'
        ? bonusDetailEn
          ? `ရှိပါသည် (${bonusDetailEn})`
          : 'ရှိပါသည်'
        : slot.bonus === '賞与なし'
        ? 'မရှိပါ'
        : 'မေးမြန်းနိုင်ပါသည်';
    return [
      `📢 [အလုပ်နံပါတ် ${jobCode} | ${repTitle.isGijinkokuOnly ? repTitle.jp : `${industryEn} (Tokutei Ginou)`}]`,
      `📍 တည်နေရာ - ${cleanArea}`,
      `💼 အလုပ်အကြောင်းအရာ - ${jobDescEn}`,
      `✨ အတွေ့အကြုံ - ${expEn}`,
      `🗣️ ဂျပန်စာအဆင့် - ${minJlpt}`,
      ...mmNationalityLines,
      `💰 လစာ - ${salary}${netSalary ? ` (အသားတင်ခန့်မှန်း - ${netSalary})` : ''}`,
      `🎁 ဘောနပ်စ် - ${bonusMm}`,
      `⏰ ပိတ်ရက် - ${holidays}`,
      `🏠 အဆောင် / ထောက်ပံ့မှု - ${housing}`,
      '',
      '✅ ၁၀၀% အခမဲ့ ကူညီဆောင်ရွက်ပေးမှု - CV (Rirekisho) ပြင်ဆင်ခြင်း၊ အင်တာဗျူးလေ့ကျင့်ပေးခြင်းနှင့် ဗီဇာလျှောက်ထားခြင်း!',
      '📩 စိတ်ဝင်စားပါက DM သို့မဟုတ် Comment ဖြင့် ဆက်သွယ်နိုင်ပါသည်! (၁၅ မိနစ် အခမဲ့ Mendan ရက်ချိန်း Link ကို သီးသန့်ပို့ပေးပါမည်)',
    ].join('\n');
  }

  const body = buildAnonymousJobPostText(comp, slot, 'vi');
  return `${body}\n\n📩 Quan tâm ứng tuyển? Nhắn tin (Inbox) hoặc bình luận bên dưới để bên mình gửi thông tin chi tiết & hỗ trợ tư vấn miễn phí nhé!\n(Hỗ trợ hoàn thiện hồ sơ CV / Rirekisho & xin visa trọn gói 0đ phí! Link đặt lịch Mendan được gửi riêng.)`;
};

export interface CandidateLifecycleLinkSets {
  contractChangeCandidateIds: Set<string>;
  contractChangeFullNames: Set<string>;
  contractChangeFbNames: Set<string>;
  resignationCandidateIds: Set<string>;
  resignationRecordIds: Set<string>;
  resignationFullNames: Set<string>;
  resignationFbNames: Set<string>;
}

export const buildCandidateLifecycleLinkSets = (
  contractChanges: ContractChangeRecord[] = [],
  resignations: ResignationRecord[] = []
): CandidateLifecycleLinkSets => {
  const contractChangeCandidateIds = new Set<string>();
  const contractChangeFullNames = new Set<string>();
  const contractChangeFbNames = new Set<string>();
  const resignationCandidateIds = new Set<string>();
  const resignationRecordIds = new Set<string>();
  const resignationFullNames = new Set<string>();
  const resignationFbNames = new Set<string>();

  for (const rec of contractChanges) {
    if (rec.linkedCandidateId) contractChangeCandidateIds.add(rec.linkedCandidateId);
    if (rec.fullName && !isInvalidDisplayName(rec.fullName)) {
      const k = normalizePersonNameKey(rec.fullName);
      if (k.length >= 2) contractChangeFullNames.add(k);
    }
    if (rec.fbName && !isInvalidDisplayName(rec.fbName)) {
      const k = normalizePersonNameKey(rec.fbName);
      if (k.length >= 4 || k.includes(' ')) contractChangeFbNames.add(k);
    }
  }

  for (const rec of resignations) {
    if (rec.id) resignationRecordIds.add(rec.id);
    if (rec.convertedCandidateId) resignationCandidateIds.add(rec.convertedCandidateId);
    if (rec.fullName && !isInvalidDisplayName(rec.fullName)) {
      const k = normalizePersonNameKey(rec.fullName);
      if (k.length >= 2) resignationFullNames.add(k);
    }
    if (rec.fbName && !isInvalidDisplayName(rec.fbName)) {
      const k = normalizePersonNameKey(rec.fbName);
      if (k.length >= 4 || k.includes(' ')) resignationFbNames.add(k);
    }
  }

  return {
    contractChangeCandidateIds,
    contractChangeFullNames,
    contractChangeFbNames,
    resignationCandidateIds,
    resignationRecordIds,
    resignationFullNames,
    resignationFbNames,
  };
};

export const hasCandidatePostOfferLifecycleAccess = (
  person: Partial<Candidate> & { sourceResignationId?: string },
  linkSets: CandidateLifecycleLinkSets
): boolean => {
  const status = String(person.progressStatus || '').trim();
  if (
    PROPOSED_NAITEI_STATUSES.includes(status) ||
    PROPOSED_JOINED_HANDOVER_STATUSES.includes(status)
  ) {
    return true;
  }

  if (
    person.id &&
    (linkSets.contractChangeCandidateIds.has(person.id) ||
      linkSets.resignationCandidateIds.has(person.id))
  ) {
    return true;
  }

  if (person.sourceResignationId && linkSets.resignationRecordIds.has(person.sourceResignationId)) {
    return true;
  }

  const fullNameCandidates = [person.name, person.savedRirekisho?.draft?.fullName];
  for (const raw of fullNameCandidates) {
    if (!raw || isInvalidDisplayName(raw)) continue;
    const key = normalizePersonNameKey(raw);
    if (
      key.length >= 2 &&
      (linkSets.contractChangeFullNames.has(key) || linkSets.resignationFullNames.has(key))
    ) {
      return true;
    }
  }

  if (person.fbName && !isInvalidDisplayName(person.fbName)) {
    const fbKey = normalizePersonNameKey(person.fbName);
    if (
      (fbKey.length >= 4 || fbKey.includes(' ')) &&
      (linkSets.contractChangeFbNames.has(fbKey) || linkSets.resignationFbNames.has(fbKey))
    ) {
      return true;
    }
  }

  return false;
};

const PROTECTED_LEGACY_CUSTOM_TOKENS: Partial<Record<CustomDropdownCategory, readonly string[]>> = {
  targetVisas: ['特定技能', '技術・人文知識・国際業務', '介護'],
  industries: ['特定技能', '技術・人文知識・国際業務（通訳・事務・管理等）'],
  jlptLevels: ['要確認', '不問', '日常会話'],
  experienceLevels: ['未経験OK', '経験者優遇', '経験者必須'],
};

export const removeDeletedCustomOptionFromKyujins = (
  kyujinsList: KyujinCompany[],
  category: CustomDropdownCategory,
  targetValue: string
): KyujinCompany[] => {
  const normalizedTarget = normalizeCustomDropdownLabel(category, targetValue);
  const targetKey = (normalizedTarget || String(targetValue || '').trim()).toLowerCase();
  if (!targetKey) return kyujinsList;

  const isProtected =
    getBuiltinOptionsForCategory(category).some(
      (b) => b.trim().toLowerCase() === targetKey
    ) ||
    (PROTECTED_LEGACY_CUSTOM_TOKENS[category] || []).some(
      (b) => b.trim().toLowerCase() === targetKey
    );
  if (isProtected) return kyujinsList;

  let anyCompanyChanged = false;
  const nextList = kyujinsList.map((comp) => {
    const compSlots = Array.isArray(comp.areaBreakdown) ? comp.areaBreakdown : [];
    if (category === 'targetVisas') {
      const compHasTarget =
        (comp.acceptedVisas || []).some(
          (v) => normalizeKyujinTargetVisaOption(v).toLowerCase() === targetKey
        ) ||
        compSlots.some((sl) =>
          resolveKyujinSlotAcceptedVisas(comp, sl).some(
            (v) => v.trim().toLowerCase() === targetKey
          )
        );
      if (!compHasTarget) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) => {
        const currentVisas = resolveKyujinSlotAcceptedVisas(comp, sl);
        if (!currentVisas.some((v) => v.trim().toLowerCase() === targetKey)) {
          return sl;
        }
        const filtered = currentVisas.filter((v) => v.trim().toLowerCase() !== targetKey);
        const nextVisas = filtered.length > 0 ? filtered : ['特定技能1号'];
        return {
          ...sl,
          acceptedVisas: nextVisas,
          targetVisa: nextVisas.join(' / '),
          requiresTokutei: nextVisas.includes('特定技能1号'),
        };
      });
      return normalizeKyujinItem({
        ...comp,
        acceptedVisas: undefined,
        targetVisa: undefined,
        areaBreakdown: updatedSlots,
      });
    }

    if (category === 'industries') {
      const compHas =
        String(comp.industry || '').trim().toLowerCase() === targetKey ||
        compSlots.some((sl) => String(sl.industry || '').trim().toLowerCase() === targetKey);
      if (!compHas) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) => {
        if (String(sl.industry || '').trim().toLowerCase() !== targetKey) return sl;
        return {
          ...sl,
          industry: sl.facilityType ? '介護' : '特定技能',
        };
      });
      const fallbackCompIndustry =
        String(comp.industry || '').trim().toLowerCase() === targetKey
          ? updatedSlots[0]?.industry || '特定技能'
          : comp.industry;
      return normalizeKyujinItem({
        ...comp,
        industry: fallbackCompIndustry,
        areaBreakdown: updatedSlots,
      });
    }

    if (category === 'sectors') {
      const compHas =
        String(comp.sector || '').trim().toLowerCase() === targetKey ||
        compSlots.some((sl) => String(sl.sector || '').trim().toLowerCase() === targetKey);
      if (!compHas) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) => {
        if (String(sl.sector || '').trim().toLowerCase() !== targetKey) return sl;
        const nextInd = sl.industry || comp.industry || '';
        return {
          ...sl,
          sector: detectSectorFromIndustryOrText(nextInd, sl.jobDescription || ''),
        };
      });
      const nextCompSector =
        String(comp.sector || '').trim().toLowerCase() === targetKey
          ? updatedSlots[0]?.sector || detectSectorFromIndustryOrText(comp.industry || '')
          : comp.sector;
      return normalizeKyujinItem({
        ...comp,
        sector: nextCompSector,
        areaBreakdown: updatedSlots,
      });
    }

    if (category === 'employmentTypes') {
      const compHas =
        String(comp.employmentType || '').trim().toLowerCase() === targetKey ||
        compSlots.some((sl) => String(sl.employmentType || '').trim().toLowerCase() === targetKey);
      if (!compHas) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) =>
        String(sl.employmentType || '').trim().toLowerCase() === targetKey
          ? { ...sl, employmentType: 'Tokutei Ginou (特定技能)' }
          : sl
      );
      const nextCompEmp =
        String(comp.employmentType || '').trim().toLowerCase() === targetKey
          ? updatedSlots[0]?.employmentType || 'Tokutei Ginou (特定技能)'
          : comp.employmentType;
      return normalizeKyujinItem({
        ...comp,
        employmentType: nextCompEmp,
        areaBreakdown: updatedSlots,
      });
    }

    if (category === 'kaigoFacilityTypes') {
      const compHas = compSlots.some(
        (sl) => String(sl.facilityType || '').trim().toLowerCase() === targetKey
      );
      if (!compHas) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) =>
        String(sl.facilityType || '').trim().toLowerCase() === targetKey
          ? { ...sl, facilityType: '' }
          : sl
      );
      return normalizeKyujinItem({
        ...comp,
        areaBreakdown: updatedSlots,
      });
    }

    if (category === 'shiftTypes') {
      const compHas = compSlots.some(
        (sl) => String(sl.shiftType || '').trim().toLowerCase() === targetKey
      );
      if (!compHas) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) =>
        String(sl.shiftType || '').trim().toLowerCase() === targetKey
          ? {
              ...sl,
              shiftType: detectKyujinShiftType(sl.shiftTime, sl.jobDescription),
            }
          : sl
      );
      return normalizeKyujinItem({
        ...comp,
        areaBreakdown: updatedSlots,
      });
    }

    if (category === 'jlptLevels') {
      const compHas = compSlots.some(
        (sl) => String(sl.minJlpt || '').trim().toLowerCase() === targetKey
      );
      if (!compHas) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) =>
        String(sl.minJlpt || '').trim().toLowerCase() === targetKey
          ? { ...sl, minJlpt: '要確認' }
          : sl
      );
      return normalizeKyujinItem({
        ...comp,
        areaBreakdown: updatedSlots,
      });
    }

    if (category === 'experienceLevels') {
      const compHas = compSlots.some((sl) => {
        const expLvl = normalizeKyujinExperienceLevel(
          sl.experienceRequirement,
          sl.requiredConditions
        );
        return (
          expLvl.trim().toLowerCase() === targetKey ||
          String(sl.experienceRequirement || '').trim().toLowerCase() === targetKey
        );
      });
      if (!compHas) return comp;
      anyCompanyChanged = true;
      const updatedSlots = compSlots.map((sl) => {
        const expLvl = normalizeKyujinExperienceLevel(
          sl.experienceRequirement,
          sl.requiredConditions
        );
        if (
          expLvl.trim().toLowerCase() !== targetKey &&
          String(sl.experienceRequirement || '').trim().toLowerCase() !== targetKey
        ) {
          return sl;
        }
        return {
          ...sl,
          experienceRequirement: formatKyujinExperienceStorageValue('未経験OK'),
          requiredConditions: syncRequiredConditionsWithExperience(
            sl.requiredConditions,
            '未経験OK'
          ),
        };
      });
      return normalizeKyujinItem({
        ...comp,
        areaBreakdown: updatedSlots,
      });
    }

    return comp;
  });

  return anyCompanyChanged ? nextList : kyujinsList;
};




