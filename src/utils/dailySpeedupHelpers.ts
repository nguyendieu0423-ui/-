import type {
  Candidate,
  ContractChangeRecord,
  FreeJinzaiReproposalSource,
  FreeJinzaiStreamType,
  KyujinCompany,
  ResignationRecord,
  WeeklyFollowupRecord,
} from '../types/crm';
import { getCandidateDisplayName } from '../i18n/crmTranslations';
import {
  dedupeCareerTokens,
  sanitizeEigyoShareMessage,
  stripAiFormattingNoise,
} from './eigyoMessageSanitizer';
import {
  calcJapaneseAgeFromBirthDate,
  evaluateCandidateKyujinMatches,
  extractNormalizedMendanInfo,
  extractPreferredAreaFromChat,
  extractSegmentedKeyValueFields,
  getEffectiveProposedCompany,
  getMissingInfoForCandidate,
  hasCandidateKaigoFukushishi,
  isCandidateWaitingForEigyoFollowUp,
  isPlaceholderExtractionVal,
  normalizeCandidateNationality,
  normalizeCandidateVisaStatus,
  normalizeJobChangeReason,
  normalizeKyujinCompanyName,
  parseChatIntoUpdates,
  parseFlexibleDateToTimestamp,
  stripRemarkParenNote,
  textMentionsKaigoFukushishiLicense,
} from './crmHelpers';
import { normalizeGenderBucket, normalizeJlptBucket } from './genderInferenceHelpers';
import {
  addDaysToYmd,
  getJstTodayYmd,
  normalizeFlexibleDateToYmd,
} from './resignationHelpers';
import { assessWeeklyMendanSchedule } from './weeklyFollowupHelpers';

// ============================================================================
// 1. 1-CLICK NEXT-STEP STATUS SHORTCUTS
// ============================================================================

export interface NextStepShortcut {
  nextStatus: string;
  labelJa: string;
  labelVi: string;
  tone: 'blue' | 'amber' | 'emerald' | 'rose';
}

export function getNextStepShortcuts(progressStatus?: string): NextStepShortcut[] {
  const st = String(progressStatus || '新規相談').trim();
  switch (st) {
    case '新規相談':
      return [
        {
          nextStatus: 'ヒアリング中',
          labelJa: '➡️ ヒアリングへ',
          labelVi: '➡️ Hỏi thông tin',
          tone: 'blue',
        },
      ];
    case 'ヒアリング中':
    case '面談調整中':
      return [
        {
          nextStatus: '面談済み',
          labelJa: '➡️ 面談済へ',
          labelVi: '➡️ Đã Mendan',
          tone: 'blue',
        },
      ];
    case '面談済み':
    case '履歴書作成中':
      return [
        {
          nextStatus: '企業提案中',
          labelJa: '➡️ 企業提案へ',
          labelVi: '➡️ Tiến cử cty',
          tone: 'blue',
        },
      ];
    case '企業提案中':
      return [
        {
          nextStatus: '書類選考中',
          labelJa: '➡️ 書類選考へ',
          labelVi: '➡️ Đang xét CV',
          tone: 'blue',
        },
      ];
    case '書類選考中':
      return [
        {
          nextStatus: '面接調整中',
          labelJa: '➡️ 面接調整へ',
          labelVi: '➡️ Chờ lịch PV',
          tone: 'blue',
        },
      ];
    case '面接調整中':
      return [
        {
          nextStatus: '1次面接予定',
          labelJa: '➡️ 1次面接へ',
          labelVi: '➡️ Lịch PV 1',
          tone: 'blue',
        },
      ];
    case '1次面接予定':
    case '2次面接予定':
      return [
        {
          nextStatus: '結果待ち',
          labelJa: '➡️ 結果待ちへ',
          labelVi: '➡️ Chờ kết quả',
          tone: 'amber',
        },
      ];
    case '結果待ち':
      return [
        {
          nextStatus: '内定',
          labelJa: '🎉 内定',
          labelVi: '🎉 Đậu Naitei',
          tone: 'emerald',
        },
        {
          nextStatus: '不合格',
          labelJa: '❌ 不合格',
          labelVi: '❌ Trượt',
          tone: 'rose',
        },
      ];
    case '内定':
      return [
        {
          nextStatus: '内定応諾',
          labelJa: '✅ 内定応諾へ',
          labelVi: '✅ Nhận Naitei',
          tone: 'emerald',
        },
      ];
    case '内定応諾':
    case '入社準備中':
      return [
        {
          nextStatus: '入社済み',
          labelJa: '🏢 入社済へ',
          labelVi: '🏢 Đã vào cty',
          tone: 'emerald',
        },
      ];
    default:
      return [];
  }
}

// ============================================================================
// 2. POST-INTERVIEW > 24H OVERDUE RESULT SHORTCUTS
// ============================================================================

export function parseInterviewDateTimeToMs(raw = '', defaultYear = 2026): number {
  const s = String(raw || '').trim();
  if (!s) return 0;

  let y = 0;
  let m = 0;
  let d = 0;

  const fullM = s.match(/(\d{4})\s*[年\/\-]\s*(\d{1,2})\s*[月\/\-]\s*(\d{1,2})/);
  if (fullM) {
    y = parseInt(fullM[1], 10);
    m = parseInt(fullM[2], 10) - 1;
    d = parseInt(fullM[3], 10);
  } else {
    const shortM = s.match(/(?:^|[^\d])(\d{1,2})\s*[月\/]\s*(\d{1,2})(?:日|[^\d]|$)/);
    if (shortM) {
      y = defaultYear;
      m = parseInt(shortM[1], 10) - 1;
      d = parseInt(shortM[2], 10);
    }
  }

  if (!y || m < 0 || m > 11 || d < 1 || d > 31) return 0;

  const timeM = s.match(/(?:^|\s|T)(\d{1,2})\s*[:h時]\s*(\d{2})?/);
  const hh = timeM ? Math.min(23, Math.max(0, parseInt(timeM[1], 10))) : 18;
  const mm = timeM && timeM[2] ? Math.min(59, Math.max(0, parseInt(timeM[2], 10))) : 0;

  const dt = new Date(y, m, d, hh, mm, 0, 0);
  return Number.isNaN(dt.getTime()) ? 0 : dt.getTime();
}

export interface PostInterviewOverdueAssessment {
  isOverdue: boolean;
  hoursPassed: number;
  scheduledLabel: string;
}

export function assessPostInterviewOverdue24h(
  person: Partial<Candidate>,
  nowMs = Date.now(),
  defaultYear = 2026
): PostInterviewOverdueAssessment {
  const st = String(person.progressStatus || '').trim();
  if (st !== '1次面接予定' && st !== '2次面接予定') {
    return { isOverdue: false, hoursPassed: 0, scheduledLabel: '' };
  }

  const directTs = parseInterviewDateTimeToMs(person.interviewDate || '', defaultYear);
  let targetTs = directTs;
  let scheduledLabel = String(person.interviewDate || '').trim();

  if (!targetTs) {
    const mendanInfo = extractNormalizedMendanInfo(person);
    if (mendanInfo.timestamp > 0) {
      // extractNormalizedMendanInfo returns local midnight; anchor to 18:00 of that date
      targetTs = mendanInfo.timestamp + 18 * 3600 * 1000;
      scheduledLabel = mendanInfo.dateLabel;
    }
  }

  if (!targetTs) {
    return { isOverdue: false, hoursPassed: 0, scheduledLabel: '' };
  }

  const diffMs = nowMs - targetTs;
  const hoursPassed = Math.floor(diffMs / 3600000);
  return {
    isOverdue: diffMs > 24 * 60 * 60 * 1000,
    hoursPassed,
    scheduledLabel,
  };
}

// ============================================================================
// 3. CANDIDATE REPLY AUTO-PARSER (UPPERCASE ROMAJI NAME + BIRTH + PHONE + AREA + START)
// ============================================================================

export function toUppercaseUnaccentedName(raw = ''): string {
  const s = String(raw || '')
    .replace(/Đ/g, 'D')
    .replace(/đ/g, 'd')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .normalize('NFC')
    .replace(/[()[\]（）【】「」『』,:：;]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return s.toUpperCase();
}

function preferRomajiUppercaseName(raw = ''): string {
  const text = String(raw || '').trim();
  if (!text) return '';
  // Look for an ASCII/Latin ROMAJI name inside parens or separated by / or ・
  const parenMatches = Array.from(text.matchAll(/[（(]([^)）]+)[)）]/g)).map((m) => m[1].trim());
  for (const inner of parenMatches) {
    if (/^(?:fb|facebook|messenger)\b/i.test(inner)) continue;
    const cleaned = inner.replace(/^(?:romaji|英字|ローマ字|en)[：:\s]*/i, '').trim();
    if (/^[A-Za-zÀ-ỹĐđ][A-Za-zÀ-ỹĐđ\s'.-]{3,48}$/.test(cleaned) && /[A-Za-z]{2,}/.test(cleaned)) {
      const upper = toUppercaseUnaccentedName(cleaned);
      if (upper.length >= 3 && !/\d{3,}/.test(upper)) return upper;
    }
  }
  const slashParts = text.split(/[\/／｜|]/).map((p) => p.trim()).filter(Boolean);
  if (slashParts.length >= 2) {
    for (const part of slashParts) {
      const stripped = stripRemarkParenNote(part);
      if (/^[A-Za-zÀ-ỹĐđ][A-Za-zÀ-ỹĐđ\s'.-]{3,48}$/.test(stripped) && /[A-Za-z]{2,}/.test(stripped)) {
        const upper = toUppercaseUnaccentedName(stripped);
        if (upper.length >= 3 && !/\d{3,}/.test(upper)) return upper;
      }
    }
  }
  const base = stripRemarkParenNote(text).split(/[;,\t]/)[0].trim();
  return toUppercaseUnaccentedName(base);
}

function normalizeQuickJlptValue(raw?: string): string {
  const s = String(raw || '').trim();
  if (!s || isPlaceholderExtractionVal(s)) return '';
  const nM = s.match(/\b(?:JLPT\s*)?(N[1-5])\b/i);
  if (nM) return nM[1].toUpperCase();
  if (/JFT/i.test(s)) return 'JFT';
  if (/初級|sơ\s*cấp/i.test(s)) return '初級';
  if (/日常会話|giao\s*tiếp(?:\s*hàng\s*ngày)?/i.test(s)) return '日常会話';
  if (/不問|không\s*yêu\s*cầu/i.test(s)) return '不問';
  return normalizeJlptBucket(s);
}

export function stripMissingLegalNameNote(raw = ''): string {
  return String(raw || '')
    .replace(/\[Chưa có họ tên khai sinh[^\]]*\]\s*\n?/gi, '')
    .replace(/\[本名未登録[^\]]*\]\s*\n?/gi, '')
    .replace(/\[未確認[・\s]*Facebook名[^\]]*\]\s*\n?/gi, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function normalizeBirthDateFromTokens(rawDate: string): string {
  const s = String(rawDate || '').trim();
  const ymd = s.match(/(\d{4})\s*[年\/.\-]\s*(\d{1,2})\s*[月\/.\-]\s*(\d{1,2})/);
  if (ymd) {
    const y = Number(ymd[1]);
    const m = Number(ymd[2]);
    const d = Number(ymd[3]);
    if (y >= 1955 && y <= 2012 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }
  const dmy = s.match(/(\d{1,2})\s*[\/.\-]\s*(\d{1,2})\s*[\/.\-]\s*(\d{4})/);
  if (dmy) {
    const d = Number(dmy[1]);
    const m = Number(dmy[2]);
    const y = Number(dmy[3]);
    if (y >= 1955 && y <= 2012 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }
  return '';
}

function normalizeFullWidthDigits(s: string): string {
  return s.replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0));
}

export interface CandidateReplyQuickParseResult {
  updates: Partial<Candidate>;
  extractedFields: Array<keyof Candidate | string>;
  cleanedMemo: string;
  cleanedNegotiationLog: string;
}

const NON_NAME_LINE_RX =
  /(?:chào|hello|xin\s*chào|cảm\s*ơn|vâng|dạ|ok|được\s*ạ|tìm\s*việc|chuyển\s*việc|nguyện\s*vọng|lương|bảo\s*hiểm|ký\s*túc|xí\s*nghiệp|tokutei|kaigo|thực\s*phẩm|nhà\s*hàng|khách\s*sạn|xây\s*dựng|https?:\/\/|@|tokyo|osaka|saitama|chiba|kanagawa|aichi|fukuoka|hokkaido|kyoto|hyogo|shizuoka|hiroshima|ibaraki|gunma|tochigi|mie|gifu|nagano|niigata|okayama|kumamoto|kagoshima|okinawa|nhật\s*bản|tiếng\s*nhật|n[1-5]\b|jft|visa|thẻ\s*ngoại\s*kiều|tuổi|歳|年|月|日|\d{2,})/i;

export function parseCandidateReplyQuickPatch(
  rawText: string,
  existingPerson?: Partial<Candidate>
): CandidateReplyQuickParseResult {
  const normalizedInput = normalizeFullWidthDigits(String(rawText || '').trim());
  const updates: Partial<Candidate> = {};
  const extractedFields: Array<keyof Candidate | string> = [];

  if (!normalizedInput) {
    return {
      updates,
      extractedFields,
      cleanedMemo: String(existingPerson?.memo || ''),
      cleanedNegotiationLog: String(existingPerson?.negotiationLog || ''),
    };
  }

  // Run full Key-Value parser first so ALL structured "Nhãn: Giá trị" fields are populated
  const kvParsed = parseChatIntoUpdates(normalizedInput, 'vi');
  const hasExplicitFbLabel =
    /^(?:[-・*•\s]*)?(?:tên\s*(?:nick\s*)?(?:fb|facebook|messenger)|nick\s*(?:fb|facebook)|fb\s*アカウント名?|fb\s*名|facebook\s*アカウント名?|facebook\s*名|messenger名|アカウント名)\s*[：:]/im.test(
      normalizedInput
    );
  const hasExplicitIndustryLabel =
    /^(?:[-・*•\s]*)?(?:希望分野|希望職種|希望業種|ngành(?:\s*nghề)?(?:\s*mong\s*muốn)?)\s*[：:]/im.test(
      normalizedInput
    );
  const hasExplicitExperienceLabel =
    /^(?:[-・*•\s]*)?(?:日本での職歴(?:・経験(?:・資格詳細)?)?|職歴|経験詳細|kinh\s*nghiệm(?:\s*&\s*bằng\s*cấp.*)?)\s*[：:]/im.test(
      normalizedInput
    );
  const hasDesiredJobIntent =
    /(?:探してい|探して|希望|転職したい|転職を|やりた|働きた|nguyện\s*vọng|muốn\s*(?:tìm|làm|chuyển|đổi)|đang\s*tìm|cần\s*tìm|xin\s*việc|mong\s*muốn)/i.test(
      normalizedInput
    );
  const hasCurrentWorkSignal =
    /(?:今(?:は|まで|私は)?|現在|いま|hiện(?:\s*tại)?|đang\s*làm|từng\s*làm|前職|以前は?|働いて(?:い|ま)|やって(?:い|ま)|勤めて(?:い|ま)|勤務して(?:い|ま)|仕事(?:を|は)(?:やって|して))/i.test(
      normalizedInput
    );
  const isSentenceLikeFbValue = (v: string): boolean =>
    /[。？！?!、]|(?:です|ます|ました|ている|てます|やって|働いて|探して|して|私は|今私は|現在|仕事を|hiện\s*đang|đang\s*làm|tìm\s*việc)/i.test(
      v
    );

  const kvCopyKeys: Array<keyof Candidate> = [
    'kintoneId',
    'fbName',
    'fbProfileUrl',
    'channel',
    'ptPartnerName',
    'schoolName',
    'nationality',
    'desiredIndustry',
    'desiredArea',
    'visaStatus',
    'visaExpiry',
    'residenceCardNumber',
    'previousCompany',
    'postalCode',
    'address',
    'passedExam',
    'phone',
    'email',
    'birthDate',
    'age',
    'gender',
    'startDate',
    'graduationDate',
    'japanExperience',
    'salaryExpectation',
    'jobChangeReason',
    'conversionGoal',
    'proposedCompany',
    'proposalDate',
    'mendanDate',
    'interviewDate',
  ];
  for (const key of kvCopyKeys) {
    const val = kvParsed[key];
    if (typeof val === 'string' && val.trim() && !isPlaceholderExtractionVal(val)) {
      const trimmedVal = val.trim();
      if (key === 'fbName') {
        if (!hasExplicitFbLabel || isSentenceLikeFbValue(trimmedVal)) {
          continue;
        }
        if (/^(?:ENT|KNT|ID|NO|CAND|USR)[-_#]?\s*\d{3,}$/i.test(trimmedVal)) {
          continue;
        }
        if (existingPerson?.fbName && existingPerson.fbName.trim()) {
          continue;
        }
      }
      if (key === 'kintoneId') {
        const hasExplicitIdLabel =
          /^(?:[-・*•\s]*)?(?:kintone(?:\s*管理番号|\s*id)?|管理番号|エントリー\s*(?:no|番号)|entry\s*(?:no|id))\s*[：:]/im.test(
            normalizedInput
          );
        if (!hasExplicitIdLabel) continue;
      }
      if (key === 'desiredIndustry') {
        if (!hasExplicitIndustryLabel && !hasDesiredJobIntent) {
          if (existingPerson?.desiredIndustry?.trim() || hasCurrentWorkSignal) {
            continue;
          }
        }
      }
      if (key === 'japanExperience') {
        const existingExp = String(existingPerson?.japanExperience || '').trim();
        if (
          !hasExplicitExperienceLabel &&
          existingExp &&
          !isPlaceholderExtractionVal(existingExp) &&
          !/^(?:未経験|なし|無)$/.test(existingExp)
        ) {
          (updates as Record<string, unknown>)[key] = existingExp.includes(trimmedVal)
            ? existingExp
            : `${existingExp}／${trimmedVal}`;
          continue;
        }
      }
      if (key === 'gender') {
        const gBucket = normalizeGenderBucket(trimmedVal);
        if (gBucket === '男' || gBucket === '女') {
          updates.gender = gBucket;
        }
        continue;
      }
      if (key === 'nationality') {
        const normNat = normalizeCandidateNationality(trimmedVal);
        if (normNat && normNat !== '国籍不明') {
          updates.nationality = normNat;
        }
        continue;
      }
      if (key === 'visaStatus') {
        const normVisa = normalizeCandidateVisaStatus(trimmedVal);
        if (normVisa) {
          updates.visaStatus = normVisa;
        }
        continue;
      }
      (updates as Record<string, unknown>)[key] = trimmedVal;
    }
  }
  if (kvParsed.jlpt && kvParsed.jlpt !== '要確認' && !isPlaceholderExtractionVal(kvParsed.jlpt)) {
    const normJlpt = normalizeQuickJlptValue(kvParsed.jlpt);
    if (normJlpt && normJlpt !== '要確認') updates.jlpt = normJlpt;
  }
  if (
    kvParsed.progressStatus &&
    (kvParsed.progressStatus !== '新規相談' ||
      /^(?:進捗(?:ステータス)?|trạng\s*thái(?:\s*tiến\s*độ)?)\s*[：:]/im.test(normalizedInput))
  ) {
    updates.progressStatus = kvParsed.progressStatus;
  }

  const kvSegments = extractSegmentedKeyValueFields(normalizedInput);
  const lines =
    kvSegments.length >= 2
      ? kvSegments.map((seg) => `${seg.label}: ${seg.rawValue}`)
      : normalizedInput
          .split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean);

  // 1. Full Name -> UPPERCASE UNACCENTED
  let rawNameCandidate = '';
  const cleanLabelLine = (l: string) =>
    l
      .replace(/^[①②③④⑤⑥⑦⑧⑨⑩\d]+[.)．\s]+/, '')
      .replace(/[\*_`【】\[\]]+/g, '')
      .trim();
  const hasExplicitNameLabel = lines.some((l) =>
    /^(?:[-・*•\s]*)?(?:họ\s*(?:và\s*)?tên(?:\s*khai\s*sinh)?|tên\s*(?:đầy\s*đủ|khai\s*sinh|thật)|full\s*name|氏名(?:\s*[（(]本名[）)])?|本名|お名前|名前)\s*[：:]/i.test(
      cleanLabelLine(l)
    )
  );
  for (const line of lines) {
    const cleanLine = cleanLabelLine(line);
    const labelM = cleanLine.match(
      /^(?:[-・*•\s]*)?(?:họ\s*(?:và\s*)?tên(?:\s*khai\s*sinh)?|tên\s*(?:đầy\s*đủ|khai\s*sinh|thật)|full\s*name|氏名(?:\s*[（(]本名[）)])?|本名|お名前|名前)\s*[：:]\s*(.+)$/i
    );
    if (labelM) {
      const rawVal = labelM[1].trim();
      const val = preferRomajiUppercaseName(rawVal);
      if (val && !isPlaceholderExtractionVal(val) && !/https?:\/\//i.test(val) && !/\d{3,}/.test(val)) {
        rawNameCandidate = rawVal;
        break;
      }
    }
  }

  if (!rawNameCandidate && !hasExplicitNameLabel) {
    const introM = normalizedInput.match(
      /(?:em|mình|tôi|cháu)\s*(?:tên\s*(?:là|đầy\s*đủ\s*là|thật\s*là)?|là)\s+([A-ZÀ-ỸĐ][a-zà-ỹđA-ZÀ-ỸĐ]+(?:\s+[A-ZÀ-ỸĐ][a-zà-ỹđA-ZÀ-ỸĐ]+){1,4})/
    );
    if (introM && !isPlaceholderExtractionVal(introM[1])) {
      rawNameCandidate = introM[1].trim();
    }
  }

  if (!rawNameCandidate && !hasExplicitNameLabel && !kvParsed.name) {
    for (const line of lines) {
      const cleanLine = line.replace(/^[①②③④⑤⑥⑦⑧⑨⑩\d]+[.)．\s-]+/, '').trim();
      if (cleanLine.length < 5 || cleanLine.length > 48) continue;
      if (/[:：?!？！]/.test(cleanLine)) continue;
      if (NON_NAME_LINE_RX.test(cleanLine)) continue;
      if (isPlaceholderExtractionVal(cleanLine)) continue;
      const words = cleanLine.split(/\s+/);
      if (
        words.length >= 2 &&
        words.length <= 5 &&
        words.every((w) => /^[A-Za-zÀ-ỹĐđ'-]{2,}$/.test(w))
      ) {
        rawNameCandidate = cleanLine;
        break;
      }
    }
  }

  const finalRawName =
    rawNameCandidate || (kvParsed.name && !isPlaceholderExtractionVal(kvParsed.name) ? kvParsed.name : '');
  if (finalRawName && !isPlaceholderExtractionVal(finalRawName)) {
    const upperName = preferRomajiUppercaseName(finalRawName);
    if (upperName && upperName.length >= 3 && !/^(?:ENT|KNT|ID|NO|CAND|USR)[-_#]?\s*\d{3,}$/i.test(upperName)) {
      updates.name = upperName;
    }
  }

  // Extra structured line fallbacks for all 10 AI-extracted fields
  for (const line of lines) {
    const cleanLine = cleanLabelLine(line);
    const kvM = cleanLine.match(/^(?:[-・*•\s]*)?([^：:]{1,28}?)\s*[：:]\s*(.+)$/);
    if (!kvM) continue;
    const lbl = kvM[1].trim();
    const rawVal = kvM[2].trim();
    if (!rawVal || isPlaceholderExtractionVal(rawVal)) continue;

    if (!updates.fbName && /^(?:fb\s*アカウント名?|fb\s*名|facebook\s*アカウント名?|facebook\s*名|messenger名|アカウント名|tên\s*(?:nick\s*)?(?:fb|facebook)|nick\s*(?:fb|facebook))$/i.test(lbl)) {
      if (!/https?:\/\//i.test(rawVal) && !/^(?:ENT|KNT|ID|NO|CAND|USR)[-_#]?\s*\d{3,}$/i.test(rawVal)) {
        updates.fbName = rawVal;
      }
    } else if (!updates.nationality && /^(?:国籍|nationality|quốc\s*tịch)$/i.test(lbl)) {
      const normNat = normalizeCandidateNationality(rawVal);
      if (normNat && normNat !== '国籍不明') updates.nationality = normNat;
    } else if (!updates.gender && /^(?:性別|gender|giới\s*tính)$/i.test(lbl)) {
      const gBucket = normalizeGenderBucket(rawVal);
      if (gBucket === '男' || gBucket === '女') updates.gender = gBucket;
    } else if (!updates.jlpt && /^(?:日本語レベル|日本語資格(?:レベル)?|日本語能力|日本語|jlpt|trình\s*độ(?:\s*tiếng\s*nhật)?)$/i.test(lbl)) {
      const normJlpt = normalizeQuickJlptValue(rawVal);
      if (normJlpt && normJlpt !== '要確認') updates.jlpt = normJlpt;
    } else if (!updates.desiredIndustry && /^(?:希望分野|希望職種|希望業種|希望の職種|職種|分野|ngành(?:\s*nghề)?(?:\s*mong\s*muốn)?)$/i.test(lbl)) {
      updates.desiredIndustry = rawVal;
    } else if (!updates.visaStatus && /^(?:在留資格|ビザ(?:種類|資格)?|visa|loại\s*visa|tư\s*cách\s*lưu\s*trú)$/i.test(lbl)) {
      const normVisa = normalizeCandidateVisaStatus(rawVal);
      if (normVisa) updates.visaStatus = normVisa;
    } else if (!updates.passedExam && /^(?:合格済み試験(?:・資格)?|合格試験|取得資格|保有資格|特定技能試験|試験・資格|資格|chứng\s*chỉ|bằng\s*cấp|đã\s*đỗ)$/i.test(lbl)) {
      updates.passedExam = rawVal;
    } else if (!updates.startDate && /^(?:入社可能時期|入社時期|入社希望|勤務開始時期|勤務開始|thời\s*điểm\s*(?:vào\s*làm|nhận\s*việc)|ngày\s*(?:có\s*thể\s*)?(?:vào\s*làm|nhận\s*việc|đi\s*làm))$/i.test(lbl)) {
      updates.startDate = rawVal;
    } else if (!updates.salaryExpectation && /^(?:給与希望|希望給与|希望月給|希望時給|給与|手取り|lương(?:\s*mong\s*muốn)?|mức\s*lương)$/i.test(lbl)) {
      updates.salaryExpectation = rawVal;
    }
  }
  if (!updates.salaryExpectation) {
    const salM = normalizedInput.match(/(?:月給|手取り|給与|希望)\s*[:：]?\s*(\d{2,3}(?:\.\d+)?\s*万(?:円)?(?:\s*以上|\s*〜|\s*~|\s*前後)?)|(\d{2,3}\s*万(?:円)?\s*以上)/i);
    if (salM) {
      updates.salaryExpectation = (salM[1] || salM[2] || '').trim();
    }
  }

  // 2. Birth Date (+ computed age)
  if (!updates.birthDate) {
    let parsedBirthDate = '';
    const hasExplicitBirthLabel = lines.some((l) =>
      /^(?:[-・*•\s]*)?(?:ngày\s*sinh|sinh\s*ngày|năm\s*sinh|dob|生年月日|誕生日)\s*[：:]/i.test(l)
    );
    for (const line of lines) {
      const birthLabelM = line.match(
        /(?:ngày\s*sinh|sinh\s*ngày|năm\s*sinh|dob|生年月日|誕生日)\s*[：:]?\s*(\d{4}\s*[年\/.\-]\s*\d{1,2}\s*[月\/.\-]\s*\d{1,2}日?|\d{1,2}\s*[\/.\-]\s*\d{1,2}\s*[\/.\-]\s*\d{4})/i
      );
      if (birthLabelM) {
        parsedBirthDate = normalizeBirthDateFromTokens(birthLabelM[1]);
        if (parsedBirthDate) break;
      }
    }
    if (!parsedBirthDate && !hasExplicitBirthLabel) {
      const dateMatches = normalizedInput.match(
        /\d{4}\s*[年\/.\-]\s*\d{1,2}\s*[月\/.\-]\s*\d{1,2}日?|\d{1,2}\s*[\/.\-]\s*\d{1,2}\s*[\/.\-]\s*\d{4}/g
      );
      if (dateMatches) {
        for (const tok of dateMatches) {
          const candidateDate = normalizeBirthDateFromTokens(tok);
          if (candidateDate) {
            parsedBirthDate = candidateDate;
            break;
          }
        }
      }
    }
    if (parsedBirthDate) {
      updates.birthDate = parsedBirthDate;
      const computedAge = calcJapaneseAgeFromBirthDate(parsedBirthDate);
      if (computedAge) updates.age = computedAge;
    }
  } else if (!updates.age) {
    const computedAge = calcJapaneseAgeFromBirthDate(updates.birthDate);
    if (computedAge) updates.age = computedAge;
  }

  // 3. Phone Number / LINE
  const hasExplicitPhoneLabel = lines.some((l) =>
    /^(?:[-・*•\s]*)?(?:電話番号(?:\s*[\/／]\s*line)?|連絡先|電話|tel|phone|sđt|sdt|số\s*điện\s*thoại|điện\s*thoại)\s*[：:]/i.test(
      l
    )
  );
  if (!updates.phone && !hasExplicitPhoneLabel) {
    const jpMobileM = normalizedInput.match(/(0[789]0)[-\s.\u30fc]?(\d{4})[-\s.\u30fc]?(\d{4})/);
    const jpLandlineM = normalizedInput.match(/(0\d{1,3})[-\s](\d{2,4})[-\s](\d{4})/);
    const vnPhoneM = normalizedInput.match(/(\+?84[-\s]?\d{8,10})/);
    if (jpMobileM) {
      updates.phone = `${jpMobileM[1]}-${jpMobileM[2]}-${jpMobileM[3]}`;
    } else if (jpLandlineM) {
      updates.phone = `${jpLandlineM[1]}-${jpLandlineM[2]}-${jpLandlineM[3]}`;
    } else if (vnPhoneM) {
      updates.phone = vnPhoneM[1].replace(/\s+/g, '');
    } else {
      const lineIdM = normalizedInput.match(/(?:line(?:\s*id)?)\s*[：:]\s*([A-Za-z0-9._-]{3,40})/i);
      if (lineIdM && !isPlaceholderExtractionVal(lineIdM[1])) {
        updates.phone = `LINE: ${lineIdM[1]}`;
      }
    }
  }

  // 4. Desired Area (respect explicit placeholder label & avoid leaking 現住所!)
  const hasExplicitAreaLabel = lines.some((l) =>
    /^(?:[-・*•\s]*)?(?:khu\s*vực(?:\s*mong\s*muốn)?|địa\s*điểm|tỉnh|nơi\s*làm\s*việc|希望勤務エリア|希望エリア|希望勤務地|勤務地|エリア)\s*[：:]/i.test(
      cleanLabelLine(l)
    )
  );
  if (!updates.desiredArea && !hasExplicitAreaLabel) {
    const areaSearchText = lines
      .filter(
        (l) =>
          !/^(?:[-・*•\s]*)?(?:現住所|住居地|住所|địa\s*chỉ|前職|日本語学校|学校名)/i.test(
            cleanLabelLine(l)
          )
      )
      .join('\n');
    const areaFromPrefs = areaSearchText ? extractPreferredAreaFromChat(areaSearchText) : '';
    if (areaFromPrefs) {
      updates.desiredArea = areaFromPrefs;
    }
  }

  // 5. Start Date
  const hasExplicitStartLabel = lines.some((l) =>
    /^(?:[-・*•\s]*)?(?:[①②③④⑤⑥⑦⑧⑨⑩\d]+[.)．\s]*)?(?:thời\s*gian\s*(?:vào\s*làm|đi\s*làm|nhận\s*việc|bắt\s*đầu)|thời\s*điểm\s*(?:vào\s*làm|nhận\s*việc)|ngày\s*(?:có\s*thể\s*)?(?:vào\s*làm|nhận\s*việc|đi\s*làm)|có\s*thể\s*(?:vào\s*làm|đi\s*làm)|dự\s*kiến\s*(?:vào\s*làm|đi\s*làm)|入社可能時期|入社時期|勤務開始時期|入社希望|勤務開始)\s*[：:]/i.test(
      l
    )
  );
  if (!updates.startDate && !hasExplicitStartLabel) {
    const startSearchText = lines
      .filter(
        (l) =>
          !/^(?:[-・*•\s]*)?(?:在留期限|在留期間|生年月日|誕生日|提案した日|提案日|卒業予定|面談日時|企業面接日時|面接日時|電話番号|現住所|住所|氏名|fb|facebook|流入チャネル|希望分野|希望勤務エリア|合格済み試験|在留資格|在留カード|前職|kintone|ent)/i.test(
            l
          )
      )
      .join('\n');
    let parsedStartDate = '';
    if (
      startSearchText &&
      /(?:即日可能|即日|ngay\s*lập\s*tức|làm\s*ngay|đi\s*làm\s*ngay|đi\s*làm\s*luôn|vào\s*làm\s*ngay|càng\s*sớm\s*càng\s*tốt|có\s*thể\s*nhận\s*việc\s*ngay)/i.test(
        startSearchText
      )
    ) {
      parsedStartDate = '即日可能';
    } else if (startSearchText) {
      const futureMonthM = startSearchText.match(
        /(?:từ\s*|khoảng\s*|vào\s*|sau\s*tốt\s*nghiệp\s*)?(?:tháng\s*\d{1,2}(?:\s*[\/\-]\s*202[6-9])?|202[6-9]\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?(?:以降|頃|〜)?|\d{4}\s*[\/\-]\s*\d{1,2}\s*[\/\-]\s*\d{1,2})/i
      );
      if (futureMonthM) {
        const candidateStr = futureMonthM[0].trim();
        const maybeBirth = normalizeBirthDateFromTokens(candidateStr);
        if (!maybeBirth || Number(maybeBirth.slice(0, 4)) >= 2025) {
          parsedStartDate = candidateStr;
        }
      }
    }
    if (parsedStartDate) {
      updates.startDate = parsedStartDate;
    }
  }

  const orderedReportKeys: Array<keyof Candidate> = [
    'name',
    'fbName',
    'fbProfileUrl',
    'channel',
    'ptPartnerName',
    'schoolName',
    'graduationDate',
    'nationality',
    'birthDate',
    'gender',
    'jlpt',
    'desiredIndustry',
    'desiredArea',
    'progressStatus',
    'visaStatus',
    'visaExpiry',
    'residenceCardNumber',
    'previousCompany',
    'address',
    'passedExam',
    'proposedCompany',
    'proposalDate',
    'mendanDate',
    'interviewDate',
    'phone',
    'email',
    'startDate',
    'japanExperience',
    'salaryExpectation',
    'jobChangeReason',
    'conversionGoal',
    'kintoneId',
  ];
  for (const k of orderedReportKeys) {
    const v = updates[k];
    if (typeof v === 'string' && v.trim()) {
      extractedFields.push(k);
    }
  }

  // Strip "[Chưa có họ tên khai sinh...]" notes once legal name is available
  const hasLegalNameNow = Boolean(updates.name || (existingPerson?.name && existingPerson.name.trim()));
  const cleanedMemo = hasLegalNameNow
    ? stripMissingLegalNameNote(existingPerson?.memo || '')
    : String(existingPerson?.memo || '');
  const cleanedNegotiationLog = hasLegalNameNow
    ? stripMissingLegalNameNote(existingPerson?.negotiationLog || '')
    : String(existingPerson?.negotiationLog || '');

  return {
    updates,
    extractedFields,
    cleanedMemo,
    cleanedNegotiationLog,
  };
}

// ============================================================================
// 4. INTEGRATED 7-DAY WEEKLY SCHEDULE (TODAY -> +6 DAYS: 🔵 / 🟢 / 🔴)
// ============================================================================

export type WeeklyScheduleEventType = 'interview' | 'periodic_mendan' | 'deadline';

export interface WeeklyIntegratedScheduleEvent {
  id: string;
  ymd: string;
  timeLabel?: string;
  eventType: WeeklyScheduleEventType;
  title: string;
  subtitle: string;
  targetTab: 'all' | 'school' | 'mendan' | 'weekly_followup' | 'resignation' | 'contract_change' | 'proposed';
  entityId: string;
  candidateId?: string;
}

export interface WeeklyScheduleDayBucket {
  ymd: string;
  mmdd: string;
  weekdayJa: string;
  weekdayVi: string;
  isToday: boolean;
  isWeekend: boolean;
  events: WeeklyIntegratedScheduleEvent[];
}

export interface WeeklyIntegratedScheduleResult {
  todayYmd: string;
  endYmd: string;
  days: WeeklyScheduleDayBucket[];
  counts: {
    total: number;
    interview: number;
    periodicMendan: number;
    deadline: number;
  };
}

const WEEKDAY_JA = ['日', '月', '火', '水', '木', '金', '土'] as const;
const WEEKDAY_VI = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'] as const;

const CLOSED_CANDIDATE_STATUSES = new Set([
  '入社済み',
  '他社内定・支援終了',
  '不合格',
  '相談終了・未推薦（相談段階見送り）',
  '面談済・提案不可（条件不一致・終了）',
  '辞退・終了',
  '辞退・終了（連絡不通）',
  'アカウント紛失・連絡不可',
  '連絡不要・本人連絡待ち',
  '保留・連絡待ち',
  '保留・連絡待ち（資格取得後再開）',
  '内定辞退',
]);

function extractHHmm(raw = ''): string {
  const m = String(raw || '').match(/(?:^|\s|T)(\d{1,2})[:h時](\d{2})?/);
  if (!m) return '';
  const hh = String(Math.min(23, Math.max(0, Number(m[1])))).padStart(2, '0');
  const mm = String(m[2] ? Math.min(59, Math.max(0, Number(m[2]))) : 0).padStart(2, '0');
  return `${hh}:${mm}`;
}

export function buildWeeklyIntegratedSchedule({
  candidates,
  weeklyFollowups,
  resignations,
  contractChanges,
  todayYmd = getJstTodayYmd(),
  uiLang = 'vi',
}: {
  candidates: Candidate[];
  weeklyFollowups: WeeklyFollowupRecord[];
  resignations: ResignationRecord[];
  contractChanges: ContractChangeRecord[];
  todayYmd?: string;
  uiLang?: 'vi' | 'jp';
}): WeeklyIntegratedScheduleResult {
  const days: WeeklyScheduleDayBucket[] = [];
  const dayMap = new Map<string, WeeklyScheduleDayBucket>();

  for (let i = 0; i < 7; i++) {
    const ymd = addDaysToYmd(todayYmd, i);
    const [yy, mm, dd] = ymd.split('-').map(Number);
    const dow = new Date(Date.UTC(yy, mm - 1, dd)).getUTCDay();
    const bucket: WeeklyScheduleDayBucket = {
      ymd,
      mmdd: `${String(mm).padStart(2, '0')}/${String(dd).padStart(2, '0')}`,
      weekdayJa: WEEKDAY_JA[dow],
      weekdayVi: WEEKDAY_VI[dow],
      isToday: i === 0,
      isWeekend: dow === 0 || dow === 6,
      events: [],
    };
    days.push(bucket);
    dayMap.set(ymd, bucket);
  }

  const endYmd = days[days.length - 1]?.ymd || todayYmd;
  const currentYear = Number(todayYmd.slice(0, 4)) || 2026;
  const seenKeys = new Set<string>();

  const pushEvent = (evt: WeeklyIntegratedScheduleEvent) => {
    const bucket = dayMap.get(evt.ymd);
    if (!bucket) return;
    const dedupe = `${evt.eventType}::${evt.ymd}::${evt.entityId}::${evt.title}`;
    if (seenKeys.has(dedupe)) return;
    seenKeys.add(dedupe);
    bucket.events.push(evt);
  };

  // A. Candidate Mendan & Company Interviews (🔵) + Candidate Visa Deadlines (🔴)
  candidates.forEach((p) => {
    const st = String(p.progressStatus || '新規相談').trim();
    const displayName = getCandidateDisplayName(p, uiLang);
    const comp = getEffectiveProposedCompany(p) || p.naiteiCompany || '';
    const isClosed = CLOSED_CANDIDATE_STATUSES.has(st);

    if (!isClosed) {
      // 1) Company Interview date
      const ivYmd = normalizeFlexibleDateToYmd(p.interviewDate);
      if (ivYmd && dayMap.has(ivYmd)) {
        const timeStr = extractHHmm(p.interviewDate);
        pushEvent({
          id: `ws_iv_${p.id}_${ivYmd}`,
          ymd: ivYmd,
          timeLabel: timeStr || undefined,
          eventType: 'interview',
          title: `${displayName}`,
          subtitle:
            uiLang === 'jp'
              ? `${st}${comp ? ` · ${comp}` : ''}`
              : `${st}${comp ? ` · ${comp}` : ''}`,
          targetTab: p._isSchool ? 'school' : 'mendan',
          entityId: p.id,
          candidateId: p.id,
        });
      }

      // 2) Candidate Mendan date (if different day from interviewDate)
      const mendanYmd =
        normalizeFlexibleDateToYmd(p.mendanDate) ||
        (() => {
          const m = extractNormalizedMendanInfo(p);
          if (m.timestamp > 0) {
            const dt = new Date(m.timestamp + 9 * 3600 * 1000);
            return dt.toISOString().slice(0, 10);
          }
          return '';
        })();
      if (mendanYmd && mendanYmd !== ivYmd && dayMap.has(mendanYmd)) {
        const timeStr = extractHHmm(p.mendanDate);
        pushEvent({
          id: `ws_md_${p.id}_${mendanYmd}`,
          ymd: mendanYmd,
          timeLabel: timeStr || undefined,
          eventType: 'interview',
          title: displayName,
          subtitle:
            uiLang === 'jp'
              ? `候補者面談 (${st})`
              : `Mendan ứng viên (${st})`,
          targetTab: p._isSchool ? 'school' : 'mendan',
          entityId: p.id,
          candidateId: p.id,
        });
      }

      // 3) Visa submission deadline (Naitei)
      const visaSubYmd = normalizeFlexibleDateToYmd(p.visaSubmissionDeadline);
      if (visaSubYmd && dayMap.has(visaSubYmd)) {
        pushEvent({
          id: `ws_vsub_${p.id}_${visaSubYmd}`,
          ymd: visaSubYmd,
          eventType: 'deadline',
          title: displayName,
          subtitle:
            uiLang === 'jp'
              ? `ビザ書類提出期限${comp ? ` · ${comp}` : ''}`
              : `Hạn nộp hồ sơ Visa${comp ? ` · ${comp}` : ''}`,
          targetTab: 'proposed',
          entityId: p.id,
          candidateId: p.id,
        });
      }

      // 4) Candidate residence card expiry
      const visaExpTs = parseFlexibleDateToTimestamp(p.visaExpiry || '', currentYear);
      const visaExpYmd =
        normalizeFlexibleDateToYmd(p.visaExpiry) ||
        (visaExpTs > 0 ? new Date(visaExpTs + 9 * 3600 * 1000).toISOString().slice(0, 10) : '');
      if (visaExpYmd && dayMap.has(visaExpYmd)) {
        pushEvent({
          id: `ws_vexp_${p.id}_${visaExpYmd}`,
          ymd: visaExpYmd,
          eventType: 'deadline',
          title: displayName,
          subtitle:
            uiLang === 'jp'
              ? `在留期限 (${p.visaExpiry || visaExpYmd})`
              : `Hết hạn thẻ ngoại kiều (${p.visaExpiry || visaExpYmd})`,
          targetTab: p._isSchool ? 'school' : 'all',
          entityId: p.id,
          candidateId: p.id,
        });
      }
    }
  });

  // B. Weekly Followup Periodic Mendan (🟢) & Visa / 3-3号 Deadlines (🔴)
  weeklyFollowups.forEach((rec) => {
    const recName = rec.fullName || rec.fbName || '-';
    if (
      rec.reactionStatus !== 'resigning_excluded' &&
      rec.reactionStatus !== 'self_support_switched'
    ) {
      const mendan = assessWeeklyMendanSchedule(rec, todayYmd);
      if (mendan.nextMendanDate && dayMap.has(mendan.nextMendanDate)) {
        pushEvent({
          id: `ws_wm_${rec.id}_${mendan.nextMendanDate}`,
          ymd: mendan.nextMendanDate,
          eventType: 'periodic_mendan',
          title: recName,
          subtitle:
            uiLang === 'jp'
              ? `${mendan.isSuggestedFromJoin ? '初回定期面談' : '定期面談(3ヶ月)'} · ${rec.companyName || '-'}`
              : `${mendan.isSuggestedFromJoin ? 'Mendan đầu (3T)' : 'Mendan định kỳ (3T)'} · ${rec.companyName || '-'}`,
          targetTab: 'weekly_followup',
          entityId: rec.id,
        });
      }

      const visaExpYmd = normalizeFlexibleDateToYmd(rec.visaExpiry);
      if (visaExpYmd && rec.visaRenewalStage !== 'renewed_completed' && dayMap.has(visaExpYmd)) {
        pushEvent({
          id: `ws_wfv_${rec.id}_${visaExpYmd}`,
          ymd: visaExpYmd,
          eventType: 'deadline',
          title: recName,
          subtitle:
            uiLang === 'jp'
              ? `ビザ更新期限 · ${rec.companyName || '-'}`
              : `Hạn gia hạn Visa · ${rec.companyName || '-'}`,
          targetTab: 'weekly_followup',
          entityId: rec.id,
        });
      }
    }

    if (
      rec.reactionStatus === 'self_support_switched' &&
      !rec.supportEndHandoverCompleted &&
      rec.supportEndLegalDeadline &&
      dayMap.has(rec.supportEndLegalDeadline)
    ) {
      pushEvent({
        id: `ws_wf33_${rec.id}_${rec.supportEndLegalDeadline}`,
        ymd: rec.supportEndLegalDeadline,
        eventType: 'deadline',
        title: recName,
        subtitle:
          uiLang === 'jp'
            ? `支援終了届出(3-3号)期限 · ${rec.companyName || '-'}`
            : `Hạn nộp 3-3号 kết thúc shien · ${rec.companyName || '-'}`,
        targetTab: 'weekly_followup',
        entityId: rec.id,
      });
    }
  });

  // C. Resignation Paperwork & Legal Deadlines (🔴)
  resignations.forEach((rec) => {
    if (rec.paperworkStatus === '完了') return;
    const recName = rec.fullName || rec.fbName || '-';
    const pwYmd = normalizeFlexibleDateToYmd(rec.paperworkDeadline);
    if (pwYmd && dayMap.has(pwYmd)) {
      pushEvent({
        id: `ws_res_${rec.id}_${pwYmd}`,
        ymd: pwYmd,
        eventType: 'deadline',
        title: recName,
        subtitle:
          uiLang === 'jp'
            ? `退職届出期限 · ${rec.previousCompany || '-'}`
            : `Hạn báo cáo nghỉ việc · ${rec.previousCompany || '-'}`,
        targetTab: 'resignation',
        entityId: rec.id,
      });
    }
    const legYmd = normalizeFlexibleDateToYmd(rec.supportEndLegalDeadline);
    if (legYmd && legYmd !== pwYmd && dayMap.has(legYmd)) {
      pushEvent({
        id: `ws_resl_${rec.id}_${legYmd}`,
        ymd: legYmd,
        eventType: 'deadline',
        title: recName,
        subtitle:
          uiLang === 'jp'
            ? `法定14日届出期限 · ${rec.previousCompany || '-'}`
            : `Hạn pháp định 14 ngày · ${rec.previousCompany || '-'}`,
        targetTab: 'resignation',
        entityId: rec.id,
      });
    }
  });

  // D. Contract Change (3-1-1 / 1-6) Deadlines (🔴)
  contractChanges.forEach((rec) => {
    if (rec.paperworkStatus === '完了') return;
    const recName = rec.fullName || rec.fbName || '-';
    const pwYmd = normalizeFlexibleDateToYmd(rec.paperworkDeadline);
    if (pwYmd && dayMap.has(pwYmd)) {
      pushEvent({
        id: `ws_cc_${rec.id}_${pwYmd}`,
        ymd: pwYmd,
        eventType: 'deadline',
        title: recName,
        subtitle:
          uiLang === 'jp'
            ? `契約変更届(3-1-1)期限 · ${rec.companyName || '-'}`
            : `Hạn nộp đổi HĐ (3-1-1) · ${rec.companyName || '-'}`,
        targetTab: 'contract_change',
        entityId: rec.id,
      });
    }
  });

  const typeOrder: Record<WeeklyScheduleEventType, number> = {
    deadline: 0,
    interview: 1,
    periodic_mendan: 2,
  };

  let total = 0;
  let interview = 0;
  let periodicMendan = 0;
  let deadline = 0;

  days.forEach((d) => {
    d.events.sort((a, b) => {
      if (a.timeLabel && b.timeLabel && a.eventType === 'interview' && b.eventType === 'interview') {
        return a.timeLabel.localeCompare(b.timeLabel);
      }
      return typeOrder[a.eventType] - typeOrder[b.eventType];
    });
    d.events.forEach((e) => {
      total += 1;
      if (e.eventType === 'interview') interview += 1;
      else if (e.eventType === 'periodic_mendan') periodicMendan += 1;
      else if (e.eventType === 'deadline') deadline += 1;
    });
  });

  return {
    todayYmd,
    endYmd,
    days,
    counts: { total, interview, periodicMendan, deadline },
  };
}

// ============================================================================
// 5. EIGYO PROPOSAL TEMPLATE BUILDER (企業指定提案 & フリー人材提案)
// ============================================================================

export type EigyoProposalMode = 'company' | 'free';

export const FREE_JINZAI_COMPANY_VALUE = 'フリー人材';
export const FREE_JINZAI_MESSAGE_COMPANY = 'フリー人材（希望エリア・条件に合う企業へ提案）';

export const FREE_JINZAI_NEUTRAL_SUMMARY_LINE =
  'フリー人材（再確認・調整中）：別案件の案内または旧求人の再開確認を実施中（営業連携・催促履歴はCRM管理）';

export const EIGYO_QUALIFICATION_SUGGESTIONS = [
  '介護特定技能評価試験合格',
  '外食特定技能評価試験合格',
  '普通自動車第一種運転免許（AT限定）',
  '実務者研修修了予定',
] as const;

export interface EigyoProposalDraft {
  mode: EigyoProposalMode;
  freeStream: FreeJinzaiStreamType;
  reproposalSource: FreeJinzaiReproposalSource;
  reproposalCompany: string;
  reproposalReason: string;
  kaitakuArea: string;
  kaitakuCondition: string;
  attachReproposalTag: boolean;
  companyName: string;
  industry: string;
  entryNo: string;
  fullName: string;
  nationality: string;
  sourceChannel: string;
  jlpt: string;
  qualifications: string;
  desiredJoinDate: string;
  desiredInterviewDate: string;
  jobChangeReason: string;
  desiredConditions: string;
}

export function formatEigyoSourceChannel(person: Partial<Candidate> = {}): string {
  const ch = person.channel || 'personal';
  const partner = String(person.ptPartnerName || '').trim();
  if (ch === 'pt') {
    return partner ? `PT提携（${partner}）` : 'PT提携';
  }
  if (ch === 'personal') return 'FB個人';
  if (ch === 'company') return 'FB会社公式';
  if (ch === 'line') return 'LINE';
  if (ch === 'school') return '日本語学校';
  if (ch === 'other') return 'その他（直接紹介等）';
  return 'FB個人';
}

export const POST_MENDAN_UNPROPOSABLE_STATUS = '面談済・提案不可（条件不一致・終了）';

export const POST_MENDAN_UNPROPOSABLE_REASONS = [
  '在留資格・残期間条件不可',
  '日本語・経験スキル不足',
  '希望条件（エリア・給与）不一致',
  'その他',
] as const;

const VI_DIACRITICS_OR_PHRASE_RX =
  /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđÀÁẠẢÃÂẦẤẬẨẪĂẰẮẶẲẴÈÉẸẺẼÊỀẾỆỂỄÌÍỊỈĨÒÓỌỎÕÔỒỐỘỔỖƠỜỚỢỞỠÙÚỤỦŨƯỪỨỰỬỮỲÝỴỶỸĐ]/;

const VI_ASCII_WORDS_RX =
  /\b(?:muon|luong|khu vuc|tim viec|chuyen viec|nhan viec|cong ty|da nghi|tot nghiep|hien tai|mong muon|ung vien|kinh nghiem|du hoc sinh|thuc tap sinh|chua co|thang \d+)\b/i;

export function sanitizeEigyoJapaneseText(raw = '', fallback = ''): string {
  const s = stripAiFormattingNoise(String(raw || ''));
  if (!s) return fallback;

  // Replace common mixed Vietnamese terms before filtering
  const normalizedParts = s
    .replace(/\bthực\s*tập\s*sinh\b|\btts\b/gi, '技能実習生')
    .replace(/\bdu\s*học\s*sinh\b|\bdhs\b/gi, '留学生')
    .replace(/\bchưa\s*có\s*kinh\s*nghiệm\b|\bchưa\s*kn\b/gi, '未経験')
    .replace(/\bngay\s*lập\s*tức\b|\blàm\s*ngay\b/gi, '即日可能')
    .replace(/\bnhận\s*việc\s*sau\b/gi, '入社可能')
    .replace(/\[(?:原文メモ|Ghi chú nguyên văn|本名未登録[^\]]*|Chưa có[^\]]*)\]/gi, '')
    .split(/[\n|｜／\/;；]+/)
    .map((part) => part.trim())
    .filter((part) => {
      if (!part) return false;
      if (VI_DIACRITICS_OR_PHRASE_RX.test(part)) return false;
      if (VI_ASCII_WORDS_RX.test(part)) return false;
      // Ignore pure lowercase ASCII sentence fragments
      if (/^[a-z0-9\s.,!?-]+$/.test(part) && part.split(/\s+/).length >= 3) return false;
      return true;
    });

  const joined = dedupeCareerTokens(normalizedParts.join('・'), '・');
  return joined || fallback;
}

export function normalizeEigyoConditionsJapanese(person: Partial<Candidate> = {}): string {
  const cleanArea = sanitizeEigyoJapaneseText(person.desiredArea || '');
  const cleanSalaryRaw = String(person.salaryExpectation || '').trim();
  const salaryMatch = cleanSalaryRaw.match(/(?:手取り|基本給|総支給|月給|時給)?\s*(\d{2,3}(?:\.\d+)?)\s*(?:万|man|円)/i);
  const cleanSalary = salaryMatch
    ? `希望給与: ${cleanSalaryRaw.includes('時給') ? '時給' : '月給'}${salaryMatch[1]}万円〜`
    : sanitizeEigyoJapaneseText(cleanSalaryRaw);
  const cleanStart = sanitizeEigyoJapaneseText(person.startDate || '');
  const cleanGoal = sanitizeEigyoJapaneseText(person.conversionGoal || '');

  const condParts = [
    cleanArea ? `希望エリア: ${cleanArea}` : '',
    cleanSalary ? (cleanSalary.startsWith('希望給与') ? cleanSalary : `希望給与: ${cleanSalary}`) : '',
    cleanStart ? `希望時期: ${cleanStart}` : '',
    cleanGoal ? `補足: ${cleanGoal}` : '',
  ].filter(Boolean);

  return condParts.join(' / ') || '希望エリア・給与条件相談可';
}

export function buildInitialEigyoProposalDraft(
  person: Partial<Candidate>,
  defaultMode?: EigyoProposalMode
): EigyoProposalDraft {
  const effectiveCompany = String(getEffectiveProposedCompany(person) || '').trim();
  const isFree =
    defaultMode === 'free' ||
    (defaultMode !== 'company' &&
      (!effectiveCompany || effectiveCompany.includes(FREE_JINZAI_COMPANY_VALUE)));

  const rawLegalOrDisplay =
    String(person.name || '').trim() ||
    String(getCandidateDisplayName(person, 'jp') || '').trim();
  const upperName = toUppercaseUnaccentedName(rawLegalOrDisplay) || rawLegalOrDisplay || '-';

  const rawQualTokens = dedupeCareerTokens(
    [person.passedExam, person.japanExperience]
      .map((s) => String(s || '').trim())
      .filter(Boolean)
      .join('・'),
    '・'
  );
  const hasKaigoLicense =
    hasCandidateKaigoFukushishi(person) || textMentionsKaigoFukushishiLicense(rawQualTokens);
  const cleanQualificationsBase = sanitizeEigyoJapaneseText(rawQualTokens, '');
  const dedupedQualParts = cleanQualificationsBase
    ? dedupeCareerTokens(
        cleanQualificationsBase
          .split('・')
          .map((p) => p.trim())
          .filter((p) => p && (!hasKaigoLicense || !/^(?:【国家資格：介護福祉士保有】|介護福祉士)$/.test(p)))
          .join('・'),
        '・'
      )
    : '';
  const cleanQualifications = hasKaigoLicense
    ? dedupedQualParts
      ? `【国家資格：介護福祉士保有】・${dedupedQualParts}`
      : '【国家資格：介護福祉士保有】'
    : dedupedQualParts;

  const cleanJoinDate = sanitizeEigyoJapaneseText(
    person.startDate || '',
    '内定後、在留資格手続き完了次第'
  );
  const cleanIndustry = sanitizeEigyoJapaneseText(person.desiredIndustry || '', '未設定');
  const cleanNationality = sanitizeEigyoJapaneseText(person.nationality || '', '要確認');
  const cleanJlpt = sanitizeEigyoJapaneseText(person.jlpt || '', '要確認');

  const cleanJobChangeReason = sanitizeEigyoJapaneseText(
    normalizeJobChangeReason(person.jobChangeReason || ''),
    '契約期間満了・キャリア及び待遇向上のため'
  );

  const priorSpecCompany = getPriorSpecificCompanyForReproposal(person);
  const classifiedStream = classifyFreeJinzaiStream(person);
  const defaultStream: FreeJinzaiStreamType =
    classifiedStream.stream === 'reproposal' || Boolean(priorSpecCompany)
      ? 'reproposal'
      : 'eigyo_kaitaku';
  const defaultReproposalSource: FreeJinzaiReproposalSource =
    classifiedStream.reproposalSource || '別案件案内';
  const defaultReproposalCompany =
    !effectiveCompany.includes(FREE_JINZAI_COMPANY_VALUE) && effectiveCompany
      ? effectiveCompany
      : priorSpecCompany || '別求人へ再案内';
  const defaultReproposalReason =
    String(person.declineReason || '').trim() ||
    (['不合格', '面接不合格', '内定辞退', '選考中辞退'].includes(
      String(person.progressStatus || '').trim()
    )
      ? String(person.progressStatus || '').trim()
      : defaultReproposalSource === '旧求人再開確認'
      ? '旧求人再開確認'
      : '条件・求人変更');
  const defaultKaitakuArea = sanitizeEigyoJapaneseText(
    person.desiredArea || '',
    '希望エリア相談'
  );
  const defaultKaitakuCondition = [
    cleanIndustry && cleanIndustry !== '未設定' ? cleanIndustry : '',
    sanitizeEigyoJapaneseText(person.salaryExpectation || ''),
  ]
    .filter(Boolean)
    .join('・') || '希望条件一致求人';

  return {
    mode: isFree ? 'free' : 'company',
    freeStream: defaultStream,
    reproposalSource: defaultReproposalSource,
    reproposalCompany: defaultReproposalCompany,
    reproposalReason: defaultReproposalReason,
    kaitakuArea: defaultKaitakuArea,
    kaitakuCondition: defaultKaitakuCondition,
    attachReproposalTag: isFree ? defaultStream === 'reproposal' : Boolean(priorSpecCompany),
    companyName: isFree
      ? FREE_JINZAI_MESSAGE_COMPANY
      : sanitizeEigyoJapaneseText(effectiveCompany, effectiveCompany),
    industry: cleanIndustry,
    entryNo: String(person.kintoneId || '').trim() || '-',
    fullName: upperName,
    nationality: cleanNationality,
    sourceChannel: formatEigyoSourceChannel(person),
    jlpt: cleanJlpt,
    qualifications: cleanQualifications || '確認中',
    desiredJoinDate: cleanJoinDate,
    desiredInterviewDate: '平日・土日ともに調整可能',
    jobChangeReason: cleanJobChangeReason,
    desiredConditions: normalizeEigyoConditionsJapanese(person),
  };
}

export function buildEigyoProposalMessage(draft: EigyoProposalDraft): string {
  const companyLine =
    draft.mode === 'free'
      ? sanitizeEigyoJapaneseText(draft.companyName, FREE_JINZAI_MESSAGE_COMPANY)
      : sanitizeEigyoJapaneseText(draft.companyName, draft.companyName.trim() || '（企業名未指定）');

  const cleanIndustry = sanitizeEigyoJapaneseText(draft.industry, '未設定');
  const cleanNationality = sanitizeEigyoJapaneseText(draft.nationality, '要確認');
  const cleanJlpt = sanitizeEigyoJapaneseText(draft.jlpt, '要確認');
  const rawDraftQual = String(draft.qualifications || '').trim();
  const hasPrefixTag = rawDraftQual.includes('【国家資格：介護福祉士保有】');
  const cleanQualBody = sanitizeEigyoJapaneseText(
    rawDraftQual.replace(/【国家資格：介護福祉士保有】/g, '').replace(/^[・、\s]+|[・、\s]+$/g, ''),
    hasPrefixTag ? '' : 'なし'
  ).replace(/^[・、\s]+|[・、\s]+$/g, '');
  const cleanQual = hasPrefixTag
    ? cleanQualBody && cleanQualBody !== 'なし'
      ? `【国家資格：介護福祉士保有】・${cleanQualBody}`
      : '【国家資格：介護福祉士保有】'
    : cleanQualBody;
  const cleanJoinDate = sanitizeEigyoJapaneseText(
    draft.desiredJoinDate,
    '内定後、在留資格手続き完了次第'
  );
  const cleanInterviewDate = sanitizeEigyoJapaneseText(
    draft.desiredInterviewDate,
    '平日・土日ともに調整可能'
  );
  const cleanConditions = sanitizeEigyoJapaneseText(
    draft.desiredConditions,
    '希望エリア・条件に合う企業へ提案'
  );
  const cleanJobChangeReason = sanitizeEigyoJapaneseText(
    normalizeJobChangeReason(draft.jobChangeReason || ''),
    ''
  );

  const lines = [
    '【人材提案】',
    `企業名：${companyLine}`,
    `業種：${cleanIndustry}`,
    `エントリーNO：${draft.entryNo.trim() || '-'}`,
    `氏名：${draft.fullName.trim() || '-'}`,
    `国籍：${cleanNationality}`,
    `経由：${sanitizeEigyoJapaneseText(draft.sourceChannel, 'FB個人')}`,
    `日本語レベル：${cleanJlpt}`,
    `取得資格：${cleanQual}`,
    ...(cleanJobChangeReason ? [`転職理由：${cleanJobChangeReason}`] : []),
    `入社希望日：${cleanJoinDate}`,
    `面接希望日：${cleanInterviewDate}`,
  ];

  if (draft.mode === 'free') {
    const streamTag =
      draft.freeStream === 'reproposal'
        ? buildFreeJinzaiReproposalTag(
            draft.reproposalCompany || draft.companyName,
            draft.reproposalReason,
            draft.reproposalSource || '別案件案内'
          )
        : buildFreeJinzaiKaitakuTag(draft.kaitakuArea, draft.kaitakuCondition);
    lines.push(
      `対応区分：${
        draft.freeStream === 'reproposal'
          ? FREE_JINZAI_STREAM_LABELS.reproposal.jp
          : FREE_JINZAI_STREAM_LABELS.eigyo_kaitaku.jp
      } ${streamTag}`
    );
    lines.push(`希望条件（エリア・給与・時期）：${cleanConditions}`);
  } else if (draft.attachReproposalTag) {
    const tag = buildFreeJinzaiReproposalTag(
      draft.companyName || draft.reproposalCompany,
      draft.reproposalReason,
      draft.reproposalSource || '別案件案内'
    );
    lines.push(`補足タグ：${tag}`);
  }

  return sanitizeEigyoShareMessage(lines.join('\n'));
}

const EMPTY_FREE_COMPANY_RX = /^(?:-|—|ー|－|なし|無|未設定|未定|不明|n\/a|none|null)$/i;
const FREE_JINZAI_CLOSED_STATUS_RX =
  /^(?:他社内定・支援終了|辞退|辞退（連絡途絶）|連絡途絶（対応終了）|見送り（面談前）|面談後・提案不可|不合格|お見送り|内定辞退|選考中辞退)$/;

function isCleanSpecificCompanyName(raw?: string): string {
  const s = String(raw || '').trim();
  if (!s || EMPTY_FREE_COMPANY_RX.test(s)) return '';
  if (s.includes(FREE_JINZAI_COMPANY_VALUE)) return '';
  return s;
}

function getCurrentSpecificProposedCompany(person: Partial<Candidate> = {}): string {
  const naitei = isCleanSpecificCompanyName(person.naiteiCompany);
  if (naitei) return naitei;
  const direct = isCleanSpecificCompanyName(person.proposedCompany);
  if (direct) return direct;
  const effective = isCleanSpecificCompanyName(getEffectiveProposedCompany(person));
  if (effective && !String(person.proposedCompany || '').includes(FREE_JINZAI_COMPANY_VALUE)) {
    return effective;
  }
  if (Array.isArray(person.proposalHistory) && person.proposalHistory.length > 0) {
    const validEntries = person.proposalHistory.filter((h) => {
      const c = String(h?.companyName || '').trim();
      return Boolean(c) && !EMPTY_FREE_COMPANY_RX.test(c) && h?.actionType !== 'sent';
    });
    if (validEntries.length > 0) {
      const latest = validEntries[validEntries.length - 1];
      const latestSpec = isCleanSpecificCompanyName(latest?.companyName);
      if (latestSpec) return latestSpec;
    }
  }
  return '';
}

function extractDateFromTextLine(line: string, fallbackYear: string): string {
  const isoM = line.match(/(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  if (isoM) {
    return `${isoM[1]}-${isoM[2].padStart(2, '0')}-${isoM[3].padStart(2, '0')}`;
  }
  const mdM = line.match(/\b(\d{1,2})\/(\d{1,2})\b/);
  if (mdM && /^\d{4}$/.test(fallbackYear)) {
    return `${fallbackYear}-${mdM[1].padStart(2, '0')}-${mdM[2].padStart(2, '0')}`;
  }
  return '';
}

function diffFreeLifecycleDays(fromYmd: string, toYmd: string): number | null {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fromYmd) || !/^\d{4}-\d{2}-\d{2}$/.test(toYmd)) {
    return null;
  }
  const [fy, fm, fd] = fromYmd.split('-').map(Number);
  const [ty, tm, td] = toYmd.split('-').map(Number);
  const days = Math.floor(
    (Date.UTC(ty, tm - 1, td) - Date.UTC(fy, fm - 1, fd)) / 86400000
  );
  return days >= 0 && days <= 180 ? days : null;
}

export function isFreeJinzaiCandidate(person: Partial<Candidate> = {}): boolean {
  const naitei = isCleanSpecificCompanyName(person.naiteiCompany);
  if (naitei) return false;
  const direct = String(person.proposedCompany || '').trim();
  if (direct && !EMPTY_FREE_COMPANY_RX.test(direct)) {
    return direct.includes(FREE_JINZAI_COMPANY_VALUE);
  }
  const effective = String(getEffectiveProposedCompany(person) || '').trim();
  if (effective && !EMPTY_FREE_COMPANY_RX.test(effective)) {
    return effective.includes(FREE_JINZAI_COMPANY_VALUE);
  }
  if (Array.isArray(person.proposalHistory) && person.proposalHistory.length > 0) {
    const validEntries = person.proposalHistory.filter((h) => {
      const c = String(h?.companyName || '').trim();
      return Boolean(c) && !EMPTY_FREE_COMPANY_RX.test(c) && h?.actionType !== 'sent';
    });
    if (validEntries.length > 0) {
      const latest = validEntries[validEntries.length - 1];
      return String(latest?.companyName || '').includes(FREE_JINZAI_COMPANY_VALUE);
    }
  }
  return false;
}

export function classifyCompanyOriginInKyujinCatalog(
  companyName: string,
  kyujins: KyujinCompany[] = [],
  freeStartYmd = ''
): 'existing_kyujin' | 'new_eigyo_kyujin' {
  const raw = String(companyName || '').trim();
  if (!raw) return 'new_eigyo_kyujin';
  const codeMatch = raw.match(/#([A-Za-z]?\d{2,5})/);
  const targetCode = codeMatch ? codeMatch[1].toLowerCase() : '';
  const stripped = raw
    .replace(/[#＃][A-Za-z0-9_-]+/g, ' ')
    .replace(/[（(][^()（）]*[)）]/g, ' ')
    .trim();
  const normTarget = normalizeKyujinCompanyName(stripped).toLowerCase();

  for (const comp of kyujins || []) {
    const kNorm = normalizeKyujinCompanyName(comp.companyName || '').toLowerCase();
    const nameMatched =
      Boolean(normTarget && kNorm) &&
      (kNorm === normTarget ||
        (normTarget.length >= 3 && (kNorm.includes(normTarget) || normTarget.includes(kNorm))));
    const codeMatched =
      Boolean(targetCode) &&
      (comp.areaBreakdown || []).some(
        (sl) => String(sl.jobCode || '').replace(/^#+/, '').trim().toLowerCase() === targetCode
      );
    if (nameMatched || (codeMatched && !normTarget)) {
      const compCreated = normalizeFlexibleDateToYmd(comp.createdAt?.slice(0, 10));
      const matchedSlot = targetCode
        ? (comp.areaBreakdown || []).find(
            (sl) => String(sl.jobCode || '').replace(/^#+/, '').trim().toLowerCase() === targetCode
          )
        : undefined;
      const slotCreated = normalizeFlexibleDateToYmd(matchedSlot?.createdAt?.slice(0, 10));
      const refCreated = slotCreated || compCreated;
      if (freeStartYmd && refCreated && refCreated > freeStartYmd) {
        return 'new_eigyo_kyujin';
      }
      return 'existing_kyujin';
    }
  }
  return 'new_eigyo_kyujin';
}

export interface CandidateFreeJinzaiLifecycle {
  everFreeJinzai: boolean;
  isCurrentlyFreeJinzai: boolean;
  isConverted: boolean;
  freeStartDate: string;
  convertedDate: string;
  convertedCompany: string;
  conversionOrigin: 'existing_kyujin' | 'new_eigyo_kyujin' | null;
  conversionDays: number | null;
  isClosedWhileFree: boolean;
}

export function getCandidateFreeJinzaiLifecycle(
  person: Partial<Candidate> = {},
  kyujins: KyujinCompany[] = []
): CandidateFreeJinzaiLifecycle {
  const currentSpecificCompany = getCurrentSpecificProposedCompany(person);
  const directStr = String(person.proposedCompany || '').trim();
  const effectiveStr = String(getEffectiveProposedCompany(person) || '').trim();
  const hist = Array.isArray(person.proposalHistory) ? person.proposalHistory : [];
  const hasFreeInHist = hist.some((h) =>
    String(h?.companyName || '').includes(FREE_JINZAI_COMPANY_VALUE)
  );
  const combinedNotes = `${person.memo || ''}\n${person.negotiationLog || ''}`;
  const hasFreeInNotes = /フリー人材/.test(combinedNotes);
  const hasFreeInTimeline = Array.isArray(person.lifecycleTimeline)
    ? person.lifecycleTimeline.some((ev) =>
        /フリー人材/.test(`${ev?.titleJa || ''} ${ev?.detail || ''}`)
      )
    : false;

  const everFreeJinzai = Boolean(
    person.wasFreeJinzai ||
      person.freeJinzaiStartDate ||
      directStr.includes(FREE_JINZAI_COMPANY_VALUE) ||
      effectiveStr.includes(FREE_JINZAI_COMPANY_VALUE) ||
      hasFreeInHist ||
      hasFreeInNotes ||
      hasFreeInTimeline
  );

  if (!everFreeJinzai) {
    return {
      everFreeJinzai: false,
      isCurrentlyFreeJinzai: false,
      isConverted: false,
      freeStartDate: '',
      convertedDate: '',
      convertedCompany: '',
      conversionOrigin: null,
      conversionDays: null,
      isClosedWhileFree: false,
    };
  }

  const isCurrentlyFreeJinzai = isFreeJinzaiCandidate(person);
  const convertedCompany = !isCurrentlyFreeJinzai
    ? currentSpecificCompany || String(person.freeJinzaiConvertedCompany || '').trim()
    : '';
  const isConverted = !isCurrentlyFreeJinzai && Boolean(convertedCompany);

  const fallbackYear =
    normalizeFlexibleDateToYmd(person.proposalDate)?.slice(0, 4) ||
    normalizeFlexibleDateToYmd(person.registeredDate)?.slice(0, 4) ||
    normalizeFlexibleDateToYmd(person.updatedAt?.slice(0, 10))?.slice(0, 4) ||
    getJstTodayYmd().slice(0, 4);

  let freeStartDate = normalizeFlexibleDateToYmd(person.freeJinzaiStartDate);
  if (!freeStartDate) {
    const freeHistDates = hist
      .filter((h) => String(h?.companyName || '').includes(FREE_JINZAI_COMPANY_VALUE))
      .map((h) => normalizeFlexibleDateToYmd(h?.date))
      .filter(Boolean)
      .sort();
    freeStartDate = freeHistDates[0] || '';
  }
  if (!freeStartDate && hasFreeInNotes) {
    const freeLines = combinedNotes
      .split(/\r?\n/)
      .filter((l) => l.includes(FREE_JINZAI_COMPANY_VALUE));
    for (const ln of freeLines) {
      const d = extractDateFromTextLine(ln, fallbackYear);
      if (d) {
        freeStartDate = d;
        break;
      }
    }
  }
  if (!freeStartDate && isCurrentlyFreeJinzai) {
    freeStartDate =
      normalizeFlexibleDateToYmd(person.proposalDate) ||
      normalizeFlexibleDateToYmd(person.mendanDate) ||
      normalizeFlexibleDateToYmd(person.registeredDate);
  }
  if (!freeStartDate) {
    freeStartDate =
      normalizeFlexibleDateToYmd(person.mendanDate) ||
      normalizeFlexibleDateToYmd(person.registeredDate);
  }

  let convertedDate = '';
  if (isConverted) {
    convertedDate = normalizeFlexibleDateToYmd(person.freeJinzaiConvertedDate);
    if (!convertedDate) {
      const specificHistDates = hist
        .filter((h) => {
          const c = isCleanSpecificCompanyName(h?.companyName);
          return Boolean(c) && h?.actionType !== 'sent';
        })
        .map((h) => normalizeFlexibleDateToYmd(h?.date))
        .filter((d) => Boolean(d) && (!freeStartDate || d >= freeStartDate))
        .sort();
      convertedDate = specificHistDates[0] || '';
    }
    if (!convertedDate) {
      const propYmd = normalizeFlexibleDateToYmd(person.proposalDate);
      if (propYmd && (!freeStartDate || propYmd >= freeStartDate)) {
        convertedDate = propYmd;
      }
    }
    if (!convertedDate) {
      const cleanCompName = normalizeKyujinCompanyName(
        convertedCompany.replace(/[#＃][A-Za-z0-9_-]+/g, '')
      );
      const lines = combinedNotes.split(/\r?\n/);
      for (const ln of lines) {
        if (cleanCompName && ln.includes(cleanCompName)) {
          const d = extractDateFromTextLine(ln, fallbackYear);
          if (d && (!freeStartDate || d >= freeStartDate)) {
            convertedDate = d;
            break;
          }
        }
      }
    }
  }

  const conversionOrigin: 'existing_kyujin' | 'new_eigyo_kyujin' | null = isConverted
    ? person.freeJinzaiConversionOrigin ||
      classifyCompanyOriginInKyujinCatalog(convertedCompany, kyujins, freeStartDate)
    : null;

  const conversionDays =
    isConverted && freeStartDate && convertedDate
      ? diffFreeLifecycleDays(freeStartDate, convertedDate)
      : null;

  const st = String(person.progressStatus || '').trim();
  const isClosedWhileFree =
    isCurrentlyFreeJinzai && FREE_JINZAI_CLOSED_STATUS_RX.test(st);

  return {
    everFreeJinzai: true,
    isCurrentlyFreeJinzai,
    isConverted,
    freeStartDate,
    convertedDate,
    convertedCompany,
    conversionOrigin,
    conversionDays,
    isClosedWhileFree,
  };
}

export function buildFreeJinzaiTransitionPatch(
  prevPerson: Partial<Candidate> | undefined,
  nextTargetCompany: string,
  actionDateYmd: string,
  kyujins: KyujinCompany[] = []
): Partial<Candidate> {
  const cleanNext = String(nextTargetCompany || '').trim();
  const todayYmd = normalizeFlexibleDateToYmd(actionDateYmd) || getJstTodayYmd();
  if (!cleanNext || EMPTY_FREE_COMPANY_RX.test(cleanNext)) {
    return {};
  }
  if (cleanNext.includes(FREE_JINZAI_COMPANY_VALUE)) {
    return {
      wasFreeJinzai: true,
      freeJinzaiStartDate:
        normalizeFlexibleDateToYmd(prevPerson?.freeJinzaiStartDate) || todayYmd,
    };
  }
  const prevLifecycle = prevPerson
    ? getCandidateFreeJinzaiLifecycle(prevPerson, kyujins)
    : null;
  if (!prevLifecycle || !prevLifecycle.everFreeJinzai) {
    return {};
  }
  const startYmd = prevLifecycle.freeStartDate || normalizeFlexibleDateToYmd(prevPerson?.proposalDate) || todayYmd;
  const convertedYmd =
    normalizeFlexibleDateToYmd(prevPerson?.freeJinzaiConvertedDate) || todayYmd;
  const origin =
    prevPerson?.freeJinzaiConversionOrigin ||
    classifyCompanyOriginInKyujinCatalog(cleanNext, kyujins, startYmd);

  return {
    wasFreeJinzai: true,
    freeJinzaiStartDate: startYmd,
    freeJinzaiConvertedDate: convertedYmd,
    freeJinzaiConvertedCompany: cleanNext,
    freeJinzaiConversionOrigin: origin,
  };
}

// ============================================================================
// 5B. FREE JINZAI TWO-STREAM HELPERS (提案・マッチング中（再案内/再開） vs 営業依頼・待ち)
// ============================================================================

export const FREE_JINZAI_STREAM_LABELS: Record<
  FreeJinzaiStreamType,
  { jp: string; vi: string; shortJp: string }
> = {
  reproposal: {
    jp: '提案・マッチング中（再案内/再開）',
    vi: 'Đang đề xuất・Khớp đơn (Đơn khác / Mở lại)',
    shortJp: '提案・マッチング中',
  },
  eigyo_kaitaku: {
    jp: '営業依頼・待ち',
    vi: 'Đã nhờ Eigyo・Đang chờ',
    shortJp: '営業依頼・待ち',
  },
};

const ANY_STREAM_TAG_STRIP_RX =
  /\[(?:再提案|別案件案内|旧求人再開確認|再案内|再開確認|開拓依頼|営業依頼|営業依頼・待ち):[^\]]*\]/g;

export function buildFreeJinzaiReproposalTag(
  companyName?: string,
  reason?: string,
  source: FreeJinzaiReproposalSource = '別案件案内'
): string {
  const cleanCompany =
    String(companyName || '')
      .replace(ANY_STREAM_TAG_STRIP_RX, '')
      .replace(FREE_JINZAI_MESSAGE_COMPANY, '')
      .trim() || '別求人検討';
  if (source === '旧求人再開確認') {
    const rawReason = String(reason || '').trim();
    if (!rawReason || rawReason === '旧求人再開確認') {
      return `[旧求人再開確認: ${cleanCompany}]`;
    }
    return `[旧求人再開確認: ${cleanCompany}/${rawReason}]`;
  }
  const cleanReason = String(reason || '').trim() || '別案件案内';
  return `[${source}: ${cleanCompany}/${cleanReason}]`;
}

export function buildFreeJinzaiKaitakuTag(
  area?: string,
  condition?: string
): string {
  const cleanArea = String(area || '').trim() || '希望エリア相談';
  const cleanCond = String(condition || '').trim() || '条件一致求人';
  return `[開拓依頼: ${cleanArea}/${cleanCond}]`;
}

export function buildFreeJinzaiStreamTagFromDraft(
  draft: Partial<EigyoProposalDraft>
): string {
  if (draft.mode === 'free') {
    return draft.freeStream === 'reproposal'
      ? buildFreeJinzaiReproposalTag(
          draft.reproposalCompany || draft.companyName,
          draft.reproposalReason,
          draft.reproposalSource || '別案件案内'
        )
      : buildFreeJinzaiKaitakuTag(draft.kaitakuArea, draft.kaitakuCondition);
  }
  if (draft.attachReproposalTag) {
    return buildFreeJinzaiReproposalTag(
      draft.companyName || draft.reproposalCompany,
      draft.reproposalReason,
      draft.reproposalSource || '別案件案内'
    );
  }
  return '';
}

export function upsertFreeJinzaiTagInMemo(
  existingMemo: string | undefined,
  tag: string
): string {
  const cleanTag = String(tag || '').trim();
  const base = String(existingMemo || '').trim();
  if (!cleanTag) return base;
  if (base.includes(cleanTag)) return base;
  return base ? `${cleanTag}\n${base}` : cleanTag;
}

function getPriorSpecificCompanyForReproposal(person: Partial<Candidate> = {}): string {
  const directSpecific = isCleanSpecificCompanyName(person.proposedCompany);
  if (directSpecific) return directSpecific;
  if (Array.isArray(person.proposalHistory)) {
    for (let i = person.proposalHistory.length - 1; i >= 0; i--) {
      const h = person.proposalHistory[i];
      if (!h || h.actionType === 'sent') continue;
      const spec = isCleanSpecificCompanyName(h.companyName);
      if (spec) return spec;
    }
  }
  const eff = isCleanSpecificCompanyName(getEffectiveProposedCompany(person));
  return eff || '';
}

export interface ClassifiedFreeJinzaiStream {
  isFreeOrTagged: boolean;
  stream: FreeJinzaiStreamType;
  tag: string;
  isInferred: boolean;
  reproposalSource: FreeJinzaiReproposalSource;
  isOrderSourcingStatus: boolean;
}

const REPROPOSAL_TAG_RX = /\[(別案件案内|旧求人再開確認|再案内|再開確認|再提案):\s*([^\]]+)\]/;
const KAITAKU_TAG_RX = /\[(開拓依頼|営業依頼|営業依頼・待ち):\s*([^\]]+)\]/;
const OLD_JOB_REOPEN_HINT_RX = /(?:旧求人再開確認|再開確認|再募集|再募|求人再開|reopen)/i;

function resolveReproposalSource(
  person: Partial<Candidate>,
  matchedLabel: string,
  combinedText: string
): FreeJinzaiReproposalSource {
  if (person.freeJinzaiReproposalSource === '旧求人再開確認') return '旧求人再開確認';
  if (person.freeJinzaiReproposalSource === '別案件案内') return '別案件案内';
  if (
    matchedLabel === '旧求人再開確認' ||
    matchedLabel === '再開確認' ||
    OLD_JOB_REOPEN_HINT_RX.test(combinedText)
  ) {
    return '旧求人再開確認';
  }
  return '別案件案内';
}

export function classifyFreeJinzaiStream(
  person: Partial<Candidate> = {}
): ClassifiedFreeJinzaiStream {
  const rawTag = String(person.freeJinzaiStreamTag || '').trim();
  const st = String(person.progressStatus || '').trim();
  const isOrderSourcingStatus = st === 'オーダー開拓中（希望条件マッチ待ち）';
  const combinedText = [rawTag, person.memo || '', person.negotiationLog || '']
    .filter(Boolean)
    .join('\n');

  const repropMatch = combinedText.match(REPROPOSAL_TAG_RX);
  const kaitakuMatch = combinedText.match(KAITAKU_TAG_RX);
  const hasExplicitFree = isFreeJinzaiCandidate(person);
  const hasExplicitTag = Boolean(person.freeJinzaiStream || repropMatch || kaitakuMatch);
  const isFreeOrTagged = hasExplicitFree || hasExplicitTag || isOrderSourcingStatus;

  const reproposalSource = resolveReproposalSource(
    person,
    repropMatch ? repropMatch[1] : '',
    combinedText
  );

  if (person.freeJinzaiStream === 'reproposal') {
    const fallbackTag = buildFreeJinzaiReproposalTag(
      getPriorSpecificCompanyForReproposal(person) || person.desiredIndustry,
      person.declineReason || (reproposalSource === '旧求人再開確認' ? '旧求人再開確認' : '別案件案内'),
      reproposalSource
    );
    return {
      isFreeOrTagged,
      stream: 'reproposal',
      tag: repropMatch ? `[${repropMatch[1]}: ${repropMatch[2].trim()}]` : rawTag || fallbackTag,
      isInferred: false,
      reproposalSource,
      isOrderSourcingStatus,
    };
  }

  if (person.freeJinzaiStream === 'eigyo_kaitaku') {
    const fallbackTag = buildFreeJinzaiKaitakuTag(
      person.desiredArea,
      isOrderSourcingStatus
        ? `オーダー開拓中・${person.desiredIndustry || '条件一致求人'}`
        : person.desiredIndustry || person.salaryExpectation
    );
    return {
      isFreeOrTagged,
      stream: 'eigyo_kaitaku',
      tag: kaitakuMatch
        ? `[${kaitakuMatch[1]}: ${kaitakuMatch[2].trim()}]`
        : rawTag || fallbackTag,
      isInferred: false,
      reproposalSource,
      isOrderSourcingStatus,
    };
  }

  if (repropMatch && (!kaitakuMatch || (repropMatch.index ?? 0) <= (kaitakuMatch.index ?? 0))) {
    return {
      isFreeOrTagged,
      stream: 'reproposal',
      tag: `[${repropMatch[1]}: ${repropMatch[2].trim()}]`,
      isInferred: false,
      reproposalSource,
      isOrderSourcingStatus,
    };
  }

  if (kaitakuMatch) {
    return {
      isFreeOrTagged,
      stream: 'eigyo_kaitaku',
      tag: `[${kaitakuMatch[1]}: ${kaitakuMatch[2].trim()}]`,
      isInferred: false,
      reproposalSource,
      isOrderSourcingStatus,
    };
  }

  if (isOrderSourcingStatus) {
    return {
      isFreeOrTagged,
      stream: 'eigyo_kaitaku',
      tag: buildFreeJinzaiKaitakuTag(
        person.desiredArea || '希望エリア相談',
        `オーダー開拓中・${person.desiredIndustry || '条件一致求人'}`
      ),
      isInferred: true,
      reproposalSource,
      isOrderSourcingStatus,
    };
  }

  // Legacy inference without modifying any existing history or fields
  const priorSpecific = getPriorSpecificCompanyForReproposal(person);
  const hasOldReopenHint = OLD_JOB_REOPEN_HINT_RX.test(combinedText);
  const hasOrderChangeEvidence = Boolean(
    hasOldReopenHint ||
      priorSpecific ||
      String(person.declineReason || '').trim() ||
      /(?:不合格|面接不合格|内定辞退|選考中辞退|変更|見送り|再提案|再案内)/.test(
        `${st} ${person.memo || ''}`
      )
  );

  if (hasOrderChangeEvidence) {
    const resolvedSrc: FreeJinzaiReproposalSource = hasOldReopenHint ? '旧求人再開確認' : '別案件案内';
    return {
      isFreeOrTagged,
      stream: 'reproposal',
      tag: buildFreeJinzaiReproposalTag(
        priorSpecific || person.desiredIndustry || '求人調整',
        person.declineReason || st || resolvedSrc,
        resolvedSrc
      ),
      isInferred: true,
      reproposalSource: resolvedSrc,
      isOrderSourcingStatus,
    };
  }

  return {
    isFreeOrTagged,
    stream: 'eigyo_kaitaku',
    tag: buildFreeJinzaiKaitakuTag(
      person.desiredArea || '希望エリア相談',
      person.desiredIndustry || person.salaryExpectation || '条件一致求人'
    ),
    isInferred: true,
    reproposalSource,
    isOrderSourcingStatus,
  };
}

export interface EigyoFollowUpMetrics {
  count: number;
  lastFollowUpDate: string;
  daysSinceLastFollowUp: number | null;
  proposalRefDate: string;
  daysSinceProposal: number | null;
  displayJa: string;
  displayCompactJa: string;
}

function diffUtcDaysNonNegative(fromYmd: string, toYmd: string): number | null {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fromYmd) || !/^\d{4}-\d{2}-\d{2}$/.test(toYmd)) {
    return null;
  }
  const [fy, fm, fd] = fromYmd.split('-').map(Number);
  const [ty, tm, td] = toYmd.split('-').map(Number);
  const diff = Math.floor(
    (Date.UTC(ty, tm - 1, td) - Date.UTC(fy, fm - 1, fd)) / 86400000
  );
  return diff >= 0 ? diff : 0;
}

export function getEigyoFollowUpMetrics(
  person: Partial<Candidate> = {},
  todayYmd = getJstTodayYmd()
): EigyoFollowUpMetrics {
  const logs = Array.isArray(person.eigyoFollowUps) ? person.eigyoFollowUps : [];
  const count = logs.length;
  const validDates = logs
    .map((entry) => normalizeFlexibleDateToYmd(entry?.date))
    .filter(Boolean)
    .sort();
  const lastFollowUpDate = validDates.length > 0 ? validDates[validDates.length - 1] : '';
  const daysSinceLastFollowUp = lastFollowUpDate
    ? diffUtcDaysNonNegative(lastFollowUpDate, todayYmd)
    : null;

  const proposalRefDate =
    normalizeFlexibleDateToYmd(person.proposalDate) ||
    normalizeFlexibleDateToYmd(person.freeJinzaiStartDate) ||
    normalizeFlexibleDateToYmd(person.lastContactDate) ||
    '';
  const daysSinceProposal = proposalRefDate
    ? diffUtcDaysNonNegative(proposalRefDate, todayYmd)
    : null;

  let displayJa = '0回（未催促）';
  let displayCompactJa = '0回（未催促）';
  if (count > 0) {
    if (daysSinceLastFollowUp !== null) {
      displayJa = `${count}回（催促から${daysSinceLastFollowUp}日経過・最終 ${lastFollowUpDate.slice(5)}）`;
      displayCompactJa = `催促${count}回・${daysSinceLastFollowUp}日経過`;
    } else {
      displayJa = `${count}回`;
      displayCompactJa = `催促${count}回`;
    }
  } else if (daysSinceProposal !== null) {
    displayJa = `0回（未催促・開始から${daysSinceProposal}日経過）`;
    displayCompactJa = `未催促（経過${daysSinceProposal}日）`;
  }

  return {
    count,
    lastFollowUpDate,
    daysSinceLastFollowUp,
    proposalRefDate,
    daysSinceProposal,
    displayJa,
    displayCompactJa,
  };
}

export interface FreeJinzaiBreakdownRow {
  candidateId: string;
  isSchool: boolean;
  name: string;
  kintoneId: string;
  nationality: string;
  jlpt: string;
  desiredArea: string;
  stream: FreeJinzaiStreamType;
  streamLabel: string;
  reproposalSource?: FreeJinzaiReproposalSource;
  sourceBadgeLabel: string;
  tag: string;
  guidanceMemo: string;
  followUpCount: number;
  lastFollowUpDate: string;
  daysSinceLastFollowUp: number | null;
  followUpDisplay: string;
  missingCount: number;
  missingLabels: string;
  latestMemo: string;
  progressStatus: string;
  proposalDate: string;
  isOrderSourcingStatus: boolean;
  isAreaMismatchOrNoMatch: boolean;
  matchIssueLabel: string;
  isEigyoFollowUpOverdue: boolean;
  candidate: Candidate;
}

export interface FreeJinzaiPeriodSummary {
  totalCount: number;
  reproposalCount: number;
  otherJobGuidanceCount: number;
  oldJobReopenCount: number;
  eigyoKaitakuCount: number;
  orderSourcingCount: number;
  areaMismatchOrNoMatchCount: number;
  overdueFollowUpCount: number;
  neutralSummaryLine: string;
}

function extractLatestCleanMemoLine(person: Partial<Candidate> = {}): string {
  const sources = [person.memo || '', person.negotiationLog || ''];
  for (const src of sources) {
    const lines = String(src)
      .split(/\r?\n/)
      .map((l) => l.replace(ANY_STREAM_TAG_STRIP_RX, '').trim())
      .filter((l) => Boolean(l));
    if (lines.length > 0) {
      return lines[0].slice(0, 120);
    }
  }
  return '';
}

export function buildFreeJinzaiBreakdownRows(
  people: Candidate[] = [],
  todayYmd = getJstTodayYmd(),
  kyujins: KyujinCompany[] = []
): FreeJinzaiBreakdownRow[] {
  const rows: FreeJinzaiBreakdownRow[] = [];

  for (const person of people || []) {
    const classified = classifyFreeJinzaiStream(person);
    if (!classified.isFreeOrTagged) continue;

    const followUp = getEigyoFollowUpMetrics(person, todayYmd);
    const missingItems = getMissingInfoForCandidate(person);
    const streamLabel = FREE_JINZAI_STREAM_LABELS[classified.stream].shortJp;

    const sourceBadgeLabel =
      classified.stream === 'reproposal'
        ? classified.reproposalSource
        : classified.isOrderSourcingStatus
        ? 'オーダー開拓中'
        : '営業依頼';

    const cleanMemoLine = extractLatestCleanMemoLine(person);
    const guidanceParts = [`【${sourceBadgeLabel}】`, classified.tag];
    if (cleanMemoLine) guidanceParts.push(cleanMemoLine);
    const guidanceMemo = guidanceParts.filter(Boolean).join(' ');

    // Evaluate area mismatch / no matching open job when Kyujin catalog is provided
    let isAreaMismatchOrNoMatch = classified.isOrderSourcingStatus;
    let matchIssueLabel = classified.isOrderSourcingStatus ? '合致求人なし（開拓中）' : '';
    if (Array.isArray(kyujins) && kyujins.length > 0) {
      const matchEval = evaluateCandidateKyujinMatches(person, kyujins, 'jp');
      if (matchEval.matches.length === 0) {
        isAreaMismatchOrNoMatch = true;
        matchIssueLabel = '合致求人なし';
      } else if (matchEval.hasCandidateArea && !matchEval.hasExactIndustryAndAreaMatch) {
        isAreaMismatchOrNoMatch = true;
        matchIssueLabel = '希望エリア不一致';
      } else {
        isAreaMismatchOrNoMatch = false;
        matchIssueLabel = '';
      }
    }

    const isEigyoFollowUpOverdue =
      isCandidateWaitingForEigyoFollowUp(person, todayYmd) ||
      (classified.stream === 'eigyo_kaitaku' &&
        ((followUp.daysSinceLastFollowUp !== null && followUp.daysSinceLastFollowUp > 5) ||
          (followUp.count === 0 &&
            followUp.daysSinceProposal !== null &&
            followUp.daysSinceProposal > 5)));

    rows.push({
      candidateId: person.id,
      isSchool: Boolean(person._isSchool || person.channel === 'school'),
      name: getCandidateDisplayName(person, 'jp') || person.name || person.fbName || '-',
      kintoneId: String(person.kintoneId || person.id || '-'),
      nationality: String(person.nationality || '未設定').trim() || '未設定',
      jlpt: normalizeJlptBucket(person.jlpt),
      desiredArea: String(person.desiredArea || '未設定').trim() || '未設定',
      stream: classified.stream,
      streamLabel,
      reproposalSource: classified.stream === 'reproposal' ? classified.reproposalSource : undefined,
      sourceBadgeLabel,
      tag: classified.tag,
      guidanceMemo,
      followUpCount: followUp.count,
      lastFollowUpDate: followUp.lastFollowUpDate,
      daysSinceLastFollowUp: followUp.daysSinceLastFollowUp,
      followUpDisplay: followUp.displayJa,
      missingCount: missingItems.length,
      missingLabels: missingItems.map((m) => m.ja).join('、'),
      latestMemo: cleanMemoLine || '—',
      progressStatus: String(person.progressStatus || '企業提案中'),
      proposalDate: String(person.proposalDate || ''),
      isOrderSourcingStatus: classified.isOrderSourcingStatus,
      isAreaMismatchOrNoMatch,
      matchIssueLabel,
      isEigyoFollowUpOverdue,
      candidate: person,
    });
  }

  return rows.sort((a, b) => {
    if (a.isEigyoFollowUpOverdue !== b.isEigyoFollowUpOverdue) {
      return a.isEigyoFollowUpOverdue ? -1 : 1;
    }
    if (a.stream !== b.stream) {
      return a.stream === 'eigyo_kaitaku' ? -1 : 1;
    }
    const da = a.daysSinceLastFollowUp ?? 9999;
    const db = b.daysSinceLastFollowUp ?? 9999;
    if (da !== db) return db - da;
    return a.name.localeCompare(b.name, 'ja');
  });
}

export function summarizeFreeJinzaiBreakdownRows(
  rows: FreeJinzaiBreakdownRow[] = []
): FreeJinzaiPeriodSummary {
  let reproposalCount = 0;
  let otherJobGuidanceCount = 0;
  let oldJobReopenCount = 0;
  let eigyoKaitakuCount = 0;
  let orderSourcingCount = 0;
  let areaMismatchOrNoMatchCount = 0;
  let overdueFollowUpCount = 0;

  for (const r of rows) {
    if (r.stream === 'reproposal') {
      reproposalCount += 1;
      if (r.reproposalSource === '旧求人再開確認') oldJobReopenCount += 1;
      else otherJobGuidanceCount += 1;
    } else {
      eigyoKaitakuCount += 1;
      if (r.isOrderSourcingStatus) orderSourcingCount += 1;
    }
    if (r.isAreaMismatchOrNoMatch) areaMismatchOrNoMatchCount += 1;
    if (r.isEigyoFollowUpOverdue) overdueFollowUpCount += 1;
  }

  return {
    totalCount: rows.length,
    reproposalCount,
    otherJobGuidanceCount,
    oldJobReopenCount,
    eigyoKaitakuCount,
    orderSourcingCount,
    areaMismatchOrNoMatchCount,
    overdueFollowUpCount,
    neutralSummaryLine: FREE_JINZAI_NEUTRAL_SUMMARY_LINE,
  };
}

// ============================================================================
// 6. FAILURE NOTICE MESSAGE COMPOSER (書類選考不合格 & 企業面接不合格)
// ============================================================================

export type FailureNoticeStage = 'document' | 'interview';
export type FailureNoticeLang = 'vi' | 'jp';

export interface FailureReasonTagOption {
  id: string;
  label: string;
  phraseVi: string;
  phraseJp: string;
}

export const FAILURE_REASON_TAGS: FailureReasonTagOption[] = [
  {
    id: 'limited_slots',
    label: '採用枠の都合（人数制限）',
    phraseVi: 'số lượng tuyển đợt này có hạn',
    phraseJp: '採用枠に限りがあったこと',
  },
  {
    id: 'prioritize_experience',
    label: '実務経験者優先',
    phraseVi: 'công ty ưu tiên ứng viên có kinh nghiệm thực tế',
    phraseJp: '即戦力となる経験者優先の採用となったこと',
  },
  {
    id: 'higher_japanese',
    label: '日本語レベルの基準',
    phraseVi: 'yêu cầu trình độ tiếng Nhật đợt này cao hơn một chút',
    phraseJp: '業務上求められる日本語レベルの基準との兼ね合い',
  },
  {
    id: 'pause_nationality',
    label: '国籍枠の一時停止',
    phraseVi: 'công ty tạm ngưng nhận thêm quốc tịch này trong đợt này',
    phraseJp: '先方の国籍バランス・受け入れ枠の都合',
  },
];

export function resolveDefaultFailureNoticeLang(nationality?: string): FailureNoticeLang {
  const clean = String(nationality || '').trim();
  if (clean === 'ベトナム' || /viet|việt/i.test(clean)) {
    return 'vi';
  }
  return 'jp';
}

export function resolveDefaultFailureNoticeStage(person: Partial<Candidate> = {}): FailureNoticeStage {
  if (
    person.interviewDate?.trim() ||
    /面接/.test(String(person.declineReason || '')) ||
    /面接不合格|面接結果/.test(String(person.memo || ''))
  ) {
    return 'interview';
  }
  return 'document';
}

export function buildFailureNoticeMessage(params: {
  person: Partial<Candidate>;
  stage: FailureNoticeStage;
  lang: FailureNoticeLang;
  selectedReasonIds?: string[];
  companyOverride?: string;
}): string {
  const { person, stage, lang, selectedReasonIds = [], companyOverride } = params;

  const displayName =
    String(person.name || '').trim() ||
    String(person.fbName || '').trim() ||
    (lang === 'vi' ? 'bạn' : '候補者');
  const rawCompany =
    String(companyOverride ?? (getEffectiveProposedCompany(person) || person.proposedCompany || '')).trim();
  const proposedCompany =
    rawCompany && !rawCompany.includes(FREE_JINZAI_COMPANY_VALUE)
      ? rawCompany
      : lang === 'vi'
      ? 'công ty ứng tuyển'
      : '応募先企業';
  const desiredIndustry =
    String(person.desiredIndustry || '').trim() ||
    (lang === 'vi' ? 'bạn mong muốn' : 'ご希望職種');
  const desiredArea =
    String(person.desiredArea || '').trim() ||
    (lang === 'vi' ? 'bạn mong muốn' : 'ご希望エリア');

  const activeTags = FAILURE_REASON_TAGS.filter((t) => selectedReasonIds.includes(t.id));

  if (lang === 'vi') {
    const reasonClauseVi =
      activeTags.length > 0
        ? activeTags.map((t) => t.phraseVi).join(' và ')
        : 'tiêu chí tuyển dụng đợt này của công ty chưa thật sự phù hợp với điều kiện/kinh nghiệm hiện tại';

    if (stage === 'document') {
      return `Chào ${displayName} nhé, bên mình vừa nhận được phản hồi từ công ty ${proposedCompany} về hồ sơ của bạn. Rất tiếc lần này do ${reasonClauseVi} nên hồ sơ của bạn chưa qua vòng xét duyệt. Tuy nhiên hồ sơ của bạn bên mình đã hoàn thiện sẵn rồi nên mình sẽ lọc ngay các đơn khác cùng ngành ${desiredIndustry} ở khu vực ${desiredArea} phù hợp hơn để giới thiệu tiếp cho bạn nhé. Bạn vẫn đang tiếp tục tìm đơn đúng không ạ?`;
    }
    return `Chào ${displayName} nhé, cảm ơn bạn đã tham gia buổi phỏng vấn với công ty ${proposedCompany} vừa qua. Bên mình vừa nhận được kết quả từ phía công ty: rất tiếc lần này${
      activeTags.length > 0 ? ` do ${reasonClauseVi} nên` : ''
    } bạn chưa phù hợp để đi tiếp cùng công ty trong đợt tuyển này. Bạn đừng quá lo lắng nhé, sau buổi phỏng vấn vừa rồi bên mình đã nắm rõ hơn điểm mạnh của bạn để lọc các đơn khác cùng ngành ${desiredIndustry} ở khu vực ${desiredArea} phù hợp hơn cho bạn. Bạn có muốn mình gửi ngay danh sách đơn mới để ứng tuyển tiếp không ạ?`;
  }

  // Japanese ('jp')
  const reasonClauseJp =
    activeTags.length > 0
      ? `今回は${activeTags.map((t) => t.phraseJp).join('や、')}もあり、`
      : '今回は会社の募集条件との兼ね合いにより、';

  if (stage === 'document') {
    return `${displayName}さん、こんにちは。先日ご応募いただいた「${proposedCompany}」の書類選考の結果が出ましたのでご連絡いたします。慎重に選考を行いましたが、${reasonClauseJp}残念ながら見送りとなりました。せっかくご応募いただいたのにご希望に添えず申し訳ございません。ただ、履歴書はすでに作成済みですので、引き続きご希望の「${desiredIndustry}（${desiredArea}周辺）」で条件に合う別求人を探してすぐにご紹介いたしますね。引き続き転職活動は継続されますでしょうか？`;
  }

  const interviewReasonInsertJp = activeTags.length > 0 ? reasonClauseJp : '';
  return `${displayName}さん、こんにちは。先日は「${proposedCompany}」の面接にご参加いただきありがとうございました。企業より選考結果のご連絡があり、${interviewReasonInsertJp}誠に残念ながら今回はご縁につながらない結果となりました。お時間をいただいたにもかかわらず残念なお知らせとなり申し訳ございません。ただ、今回の面接で${displayName}さんの強みやご希望もより明確になりましたので、引き続きご希望の「${desiredIndustry}（${desiredArea}周辺）」でより合う求人をご案内できればと思っております。よろしければすぐ別の求人をお送りしましょうか？`;
}

export type ProfileSuggestibleField = 'visaExpiry' | 'email' | 'memo';

export interface ProfileChatSuggestion {
  field: ProfileSuggestibleField;
  labelJa: string;
  labelVi: string;
  suggestedValue: string;
  currentValue: string;
  isProtected: boolean;
  mode: 'replace' | 'append';
  source: 'chat_snippet' | 'negotiation_log' | 'memo';
}

export function withManualProtectedField(
  existing: string[] | undefined,
  field: string
): string[] {
  const prev = Array.isArray(existing) ? existing.filter(Boolean) : [];
  if (prev.includes(field)) return prev;
  return [...prev, field];
}

function normalizeYmdParts(year: number, month: number, day: number): string {
  if (year < 2020 || year > 2045) return '';
  if (month < 1 || month > 12 || day < 1 || day > 31) return '';
  const dt = new Date(Date.UTC(year, month - 1, day));
  if (
    dt.getUTCFullYear() !== year ||
    dt.getUTCMonth() !== month - 1 ||
    dt.getUTCDate() !== day
  ) {
    return '';
  }
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

function extractVisaExpiryCandidateFromText(rawText: string): string {
  const normalized = normalizeFullWidthDigits(String(rawText || '').trim());
  if (!normalized) return '';

  // 1) Existing structured parser first
  const kv = parseChatIntoUpdates(normalized, 'vi');
  if (typeof kv.visaExpiry === 'string' && kv.visaExpiry.trim()) {
    const m = kv.visaExpiry.trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) {
      const valid = normalizeYmdParts(Number(m[1]), Number(m[2]), Number(m[3]));
      if (valid) return valid;
    }
  }

  // 2) Japanese Reiwa date (e.g. 令和9年10月15日 / R9.10.15)
  const reiwaPatterns = [
    /(?:在留期限|ビザ期限|カード期限|期限|満了日?|valid\s*until|expir(?:y|e)|hạn\s*(?:visa|thẻ|lưu\s*trú))[^\n]{0,20}?(?:令和|R)\s*(元|\d{1,2})\s*[年./\-]\s*(\d{1,2})\s*[月./\-]\s*(\d{1,2})/i,
    /(?:令和|R)\s*(元|\d{1,2})\s*[年./\-]\s*(\d{1,2})\s*[月./\-]\s*(\d{1,2})\s*日?\s*(?:まで|満了|期限)/i,
  ];
  for (const rx of reiwaPatterns) {
    const m = normalized.match(rx);
    if (m) {
      const ry = m[1] === '元' ? 1 : Number(m[1]);
      const valid = normalizeYmdParts(2018 + ry, Number(m[2]), Number(m[3]));
      if (valid) return valid;
    }
  }

  // 3) Western date near visa expiry keyword (YYYY/MM/DD, YYYY-MM-DD, DD/MM/YYYY)
  const westernKeywordYmd = normalized.match(
    /(?:在留期限|ビザ期限|カード期限|期限|満了日?|valid\s*until|expir(?:y|e)|hạn\s*(?:visa|thẻ|lưu\s*trú))[^\n]{0,20}?(20[2-4]\d)\s*[年./\-]\s*(\d{1,2})\s*[月./\-]\s*(\d{1,2})/i
  );
  if (westernKeywordYmd) {
    const valid = normalizeYmdParts(
      Number(westernKeywordYmd[1]),
      Number(westernKeywordYmd[2]),
      Number(westernKeywordYmd[3])
    );
    if (valid) return valid;
  }

  const westernKeywordDmy = normalized.match(
    /(?:在留期限|ビザ期限|カード期限|期限|満了日?|valid\s*until|expir(?:y|e)|hạn\s*(?:visa|thẻ|lưu\s*trú))[^\n]{0,20}?(\d{1,2})\s*[./\-]\s*(\d{1,2})\s*[./\-]\s*(20[2-4]\d)/i
  );
  if (westernKeywordDmy) {
    const valid = normalizeYmdParts(
      Number(westernKeywordDmy[3]),
      Number(westernKeywordDmy[2]),
      Number(westernKeywordDmy[1])
    );
    if (valid) return valid;
  }

  const trailingKeywordYmd = normalized.match(
    /(20[2-4]\d)\s*[年./\-]\s*(\d{1,2})\s*[月./\-]\s*(\d{1,2})\s*日?\s*(?:まで|満了|期限)/i
  );
  if (trailingKeywordYmd) {
    const valid = normalizeYmdParts(
      Number(trailingKeywordYmd[1]),
      Number(trailingKeywordYmd[2]),
      Number(trailingKeywordYmd[3])
    );
    if (valid) return valid;
  }

  return '';
}

function extractEmailCandidateFromText(rawText: string): string {
  const normalized = String(rawText || '').trim();
  if (!normalized) return '';

  const kv = parseChatIntoUpdates(normalized, 'vi');
  const kvEmail = typeof kv.email === 'string' ? kv.email.trim() : '';
  const isUsefulEmail = (e: string): boolean => {
    const lower = e.toLowerCase();
    if (!/^[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$/.test(lower)) return false;
    if (/(?:noreply|no-reply|example\.com|test@|dummy@|sample@)/i.test(lower)) return false;
    return true;
  };
  if (kvEmail && isUsefulEmail(kvEmail)) return kvEmail;

  const matches = normalized.match(/[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}/g) || [];
  for (const cand of matches) {
    if (isUsefulEmail(cand)) return cand;
  }
  return '';
}

const MEMO_HINT_RX =
  /(?:希望|給与|月給|時給|手取り|エリア|勤務地|寮|夜勤|交代|ビザ|期限|面談|面接|入社|退職|転職|資格|試験|日本語|N[1-5]\b|JFT|電話|連絡|返信|別案件|旧求人|再開|開拓|lương|khu\s*vực|mong\s*muốn|nguyện\s*vọng|lịch|phỏng\s*vấn|mendan|visa|hạn|đổi\s*đơn|tìm\s*đơn|liên\s*hệ|ghi\s*chú|chú\s*ý|điều\s*kiện|ký\s*túc|ca\s*đêm)/i;

function extractMemoSummaryFromText(rawText: string, existingMemo: string): string {
  const cleanedLines = String(rawText || '')
    .split(/\r?\n/)
    .map((l) => l.trim().replace(/^[-・*•\s]+/, ''))
    .filter((l) => l.length >= 4 && !/^\[?\d{4}-\d{2}-\d{2}[^\]]*\]?$/.test(l));
  if (cleanedLines.length === 0) return '';

  const normMemo = existingMemo.toLowerCase();
  const isDuplicateLine = (line: string) => {
    const key = line.toLowerCase().slice(0, Math.min(24, line.length));
    return key.length >= 6 && normMemo.includes(key);
  };

  const hintLines = cleanedLines.filter(
    (l) => MEMO_HINT_RX.test(l) && !isDuplicateLine(l) && !/^https?:\/\//i.test(l)
  );
  const picked = (hintLines.length > 0 ? hintLines : cleanedLines.filter((l) => !isDuplicateLine(l)))
    .slice(0, 2)
    .map((l) => (l.length > 90 ? `${l.slice(0, 90)}…` : l));

  if (picked.length === 0) return '';
  return picked.join(' / ');
}

export function extractProfileChatSuggestions(
  person: Partial<Candidate>,
  extraChatText?: string
): ProfileChatSuggestion[] {
  const sources: Array<{ source: 'chat_snippet' | 'negotiation_log' | 'memo'; text: string }> = [
    { source: 'chat_snippet' as const, text: String(extraChatText || '').trim() },
    { source: 'negotiation_log' as const, text: String(person.negotiationLog || '').trim() },
    { source: 'memo' as const, text: String(person.memo || '').trim() },
  ].filter((s) => s.text.length > 0);

  if (sources.length === 0) return [];

  const protectedSet = new Set(
    Array.isArray(person.manualProtectedFields) ? person.manualProtectedFields : []
  );
  const suggestions: ProfileChatSuggestion[] = [];

  // 1) visaExpiry
  const currentExpiry = String(person.visaExpiry || '').trim();
  for (const s of sources) {
    const found = extractVisaExpiryCandidateFromText(s.text);
    if (found && found !== currentExpiry) {
      suggestions.push({
        field: 'visaExpiry',
        labelJa: '在留期限',
        labelVi: 'Hạn visa',
        suggestedValue: found,
        currentValue: currentExpiry,
        isProtected: protectedSet.has('visaExpiry'),
        mode: 'replace',
        source: s.source,
      });
      break;
    }
  }

  // 2) email
  const currentEmail = String(person.email || '').trim();
  for (const s of sources) {
    const found = extractEmailCandidateFromText(s.text);
    if (found && found.toLowerCase() !== currentEmail.toLowerCase()) {
      suggestions.push({
        field: 'email',
        labelJa: 'メールアドレス',
        labelVi: 'Email',
        suggestedValue: found,
        currentValue: currentEmail,
        isProtected: protectedSet.has('email'),
        mode: 'replace',
        source: s.source,
      });
      break;
    }
  }

  // 3) memo (never suggest from memo into memo; prefer chat_snippet then negotiation_log)
  const currentMemo = String(person.memo || '').trim();
  const memoSources = sources.filter((s) => s.source !== 'memo');
  for (const s of memoSources) {
    // Only auto-suggest memo from chat snippet or when memo is short/empty or has new hint lines
    const summary = extractMemoSummaryFromText(s.text, currentMemo);
    if (summary) {
      if (s.source === 'negotiation_log' && currentMemo.length >= 200) {
        continue;
      }
      suggestions.push({
        field: 'memo',
        labelJa: '補足メモ',
        labelVi: 'Ghi chú bổ sung',
        suggestedValue: summary,
        currentValue: currentMemo,
        isProtected: protectedSet.has('memo'),
        mode: currentMemo ? 'append' : 'replace',
        source: s.source,
      });
      break;
    }
  }

  return suggestions;
}



