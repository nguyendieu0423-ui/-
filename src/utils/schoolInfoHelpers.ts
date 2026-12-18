import type { Candidate } from '../types/crm';

export const BASE_KNOWN_SCHOOL_SUGGESTIONS: readonly string[] = [
  'アティス日本語学院宇都宮校',
  '東京ビジネス＆キャリア専門学校',
  'JOTO 日本語学校',
  'ホサナ日本語学院',
  '駿台観光＆ホテルブライダル専門学校',
  '東京国際日本語学院',
];

const GENERIC_SCHOOL_PLACEHOLDERS = new Set([
  '日本語学校',
  '専門学校',
  '学校',
  '語学学校',
  '日本語学院',
  '学院',
  '別の学校',
  '前の学校',
  '今の学校',
  '現在の学校',
  '留学先',
  '未設定',
  '不明',
  '-',
]);

export function normalizeSchoolNameClean(raw?: unknown): string {
  if (raw === null || raw === undefined) return '';
  let s = String(raw)
    .normalize('NFKC')
    .replace(/[\u3000\s]+/g, ' ')
    .trim();
  if (!s) return '';
  s = s.replace(/^[\s:：=\-・•\[\]【】()（）「」『』]+/, '').replace(/[\s,、。;；]+$/, '').trim();
  if (!s || GENERIC_SCHOOL_PLACEHOLDERS.has(s)) return '';
  s = s.replace(/\s*([&＆・\/\-~〜()])\s*/g, '$1');
  s = s.replace(
    /([\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}ー])\s+([\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}ー])/gu,
    '$1$2'
  );
  return s.trim();
}

export function getSchoolFilterCanonicalKey(raw?: unknown): string {
  const clean = normalizeSchoolNameClean(raw);
  if (!clean) return '';
  return clean.replace(/\s+/g, '').toLowerCase();
}

export function normalizeGraduationDateValue(raw?: unknown): string {
  if (raw === null || raw === undefined) return '';
  const s = String(raw)
    .normalize('NFKC')
    .replace(/[\u3000\s]+/g, ' ')
    .trim();
  if (!s || s === '-') return '';

  const pad2 = (n: number) => String(n).padStart(2, '0');

  // Full YYYY-MM-DD / YYYY/MM/DD
  const ymd = s.match(/^(20\d{2})\s*[.\-\/年]\s*(\d{1,2})\s*[.\-\/月]\s*(\d{1,2})日?(?:\s*(?:卒業|卒予定|卒見込|卒))?$/);
  if (ymd) {
    const y = Number(ymd[1]);
    const m = Number(ymd[2]);
    const d = Number(ymd[3]);
    if (y >= 2010 && y <= 2050 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${pad2(m)}-${pad2(d)}`;
    }
  }

  // YYYY-MM / YYYY/MM / YYYY年M月 (+ optional 卒業予定)
  const ym = s.match(/^(20\d{2})\s*[.\-\/年]\s*(\d{1,2})\s*月?\s*(?:卒業(?:予定|見込)?|卒予定|卒見込|卒)?$/);
  if (ym) {
    const y = Number(ym[1]);
    const m = Number(ym[2]);
    if (y >= 2010 && y <= 2050 && m >= 1 && m <= 12) {
      return `${y}-${pad2(m)}`;
    }
  }

  // MM/YYYY (e.g., 03/2027)
  const my = s.match(/^(\d{1,2})\s*[.\-\/]\s*(20\d{2})$/);
  if (my) {
    const m = Number(my[1]);
    const y = Number(my[2]);
    if (y >= 2010 && y <= 2050 && m >= 1 && m <= 12) {
      return `${y}-${pad2(m)}`;
    }
  }

  return s;
}

export function formatGraduationDateDisplay(raw?: string): string {
  const norm = normalizeGraduationDateValue(raw);
  if (!norm) return '';
  const ym = norm.match(/^(\d{4})-(\d{2})$/);
  if (ym) return `${ym[1]}/${ym[2]}`;
  const ymd = norm.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (ymd) return `${ymd[1]}/${ymd[2]}/${ymd[3]}`;
  return norm;
}

function cleanCandidateSchoolCandidatePhrase(rawPhrase: string): string {
  let s = normalizeSchoolNameClean(rawPhrase);
  if (!s) return '';

  // Remove trailing graduation/status tails like "（2027年3月卒業）" or " 2027/03卒"
  s = s
    .replace(/[（(][^()（）]*(?:卒業|卒予定|卒見込|在籍|在学|出席)[^()（）]*[）)]\s*$/g, '')
    .replace(/\s*(?:20\d{2}\s*[年\/.\-]\s*\d{1,2}\s*月?\s*)?(?:卒業予定|卒業見込|卒業|卒予定|卒|在学中|在籍中|出身)\s*$/g, '')
    .trim();

  // If multiple clauses separated by punctuation, keep the segment that holds a school suffix
  const parts = s.split(/[\n\r、。,;；|｜]/).map((p) => p.trim()).filter(Boolean);
  if (parts.length > 1) {
    const matchedPart = parts.find((p) =>
      /(?:日本語学院|日本語学校|外語学院|語学学院|外国語学院|国際学院|日本語センター|日本語教育センター|国際アカデミー|日本語アカデミー|専門学校)/.test(
        p
      )
    );
    s = matchedPart || parts[0];
  }

  // Trim leading Japanese/Vietnamese sentence fragments before the actual school name
  const suffixPattern =
    /([A-Za-z0-9＆&\-\p{Script=Han}\p{Script=Katakana}\p{Script=Hiragana}ー]+(?:\s+[A-Za-z0-9＆&\-\p{Script=Han}\p{Script=Katakana}\p{Script=Hiragana}ー]+){0,2}?\s*(?:日本語学院|日本語学校|外語学院|語学学院|外国語学院|国際学院|日本語センター|日本語教育センター|国際アカデミー|日本語アカデミー|専門学校)(?:\s*[A-Za-z0-9\p{Script=Han}\p{Script=Katakana}\p{Script=Hiragana}ー]{1,12}校)?)/u;
  const strictSuffix = s.match(suffixPattern);
  if (strictSuffix && strictSuffix[1]) {
    s = strictSuffix[1].trim();
  }

  // Strip stray leading fragments ending with Japanese particles (e.g. "在籍中の○○", "現在は○○")
  s = s
    .replace(/^.*?(?:在籍中|在学中|現在|出身校|在籍校|学校名)(?:は|の|が|を|で|に|から|:|：)\s*/u, '')
    .replace(/^(?:現在は?|今は?|に|へ|で|の|を|は|が|から)\s*/u, '')
    .trim();

  if (!s || GENERIC_SCHOOL_PLACEHOLDERS.has(s) || s.length < 4 || s.length > 48) {
    return '';
  }
  return s;
}

export function extractSchoolNameFromText(text?: string): string {
  const src = String(text || '').normalize('NFKC');
  if (!src.trim()) return '';

  // 1. Explicit labeled lines (e.g. "学校名: アティス日本語学院宇都宮校", "学校：JOTO 日本語学校")
  const labelRegex =
    /(?:^|[\n\r\s【\[（(・])(?:日本語学校名?|学校名|在籍校|出身校|専門学校名?|学校|Trường(?:\s*tiếng(?:\s*Nhật)?)?|School(?:\s*name)?)\s*[:：=]\s*([^\n\r,;、。\]）】)]+)/giu;
  for (const m of src.matchAll(labelRegex)) {
    const candidate = cleanCandidateSchoolCandidatePhrase(m[1] || '');
    if (candidate) return candidate;
    // If labeled explicitly (e.g. "学校名: ○○学院"), accept clean short value without requiring suffix
    const rawVal = normalizeSchoolNameClean(
      String(m[1] || '')
        .replace(/\s*(?:20\d{2}\s*[年\/.\-]\s*\d{1,2}\s*月?\s*)?(?:卒業予定|卒業見込|卒業|卒予定|卒).*$/g, '')
        .trim()
    );
    if (rawVal && rawVal.length >= 2 && rawVal.length <= 45 && !GENERIC_SCHOOL_PLACEHOLDERS.has(rawVal)) {
      return rawVal;
    }
  }

  // 2. Direct Japanese school institution suffix pattern anywhere in notes
  const inlineRegex =
    /([A-Za-z0-9＆&\-\p{Script=Han}\p{Script=Katakana}\p{Script=Hiragana}ー]+(?:\s+[A-Za-z0-9＆&\-\p{Script=Han}\p{Script=Katakana}\p{Script=Hiragana}ー]+){0,2}?\s*(?:日本語学院|日本語学校|外語学院|語学学院|外国語学院|国際学院|日本語センター|日本語教育センター|国際アカデミー|日本語アカデミー|専門学校)(?:\s*[A-Za-z0-9\p{Script=Han}\p{Script=Katakana}\p{Script=Hiragana}ー]{1,12}校)?)/gu;
  for (const m of src.matchAll(inlineRegex)) {
    const candidate = cleanCandidateSchoolCandidatePhrase(m[1] || '');
    if (candidate) return candidate;
  }

  return '';
}

export function extractGraduationDateFromText(text?: string): string {
  const src = String(text || '').normalize('NFKC');
  if (!src.trim()) return '';
  const pad2 = (n: number) => String(n).padStart(2, '0');

  // Pattern 1: "2027年3月卒業" / "2027/03卒" / "2027-03卒業予定"
  const p1 = src.match(/(20\d{2})\s*[年\/.\-]\s*(\d{1,2})\s*月?\s*(?:卒業予定|卒業見込|卒業|卒予定|卒見込|卒)/);
  if (p1) {
    const y = Number(p1[1]);
    const m = Number(p1[2]);
    if (y >= 2015 && y <= 2045 && m >= 1 && m <= 12) return `${y}-${pad2(m)}`;
  }

  // Pattern 2: "卒業予定: 2027年3月" / "卒業: 2027/03" / "tốt nghiệp: 03/2027"
  const p2 = src.match(
    /(?:卒業予定|卒業見込|卒業年月|卒業時期|卒業|tốt\s*nghiệp|ra\s*trường)\s*[:：=]?\s*(20\d{2})\s*[年\/.\-]\s*(\d{1,2})\s*月?/i
  );
  if (p2) {
    const y = Number(p2[1]);
    const m = Number(p2[2]);
    if (y >= 2015 && y <= 2045 && m >= 1 && m <= 12) return `${y}-${pad2(m)}`;
  }

  // Pattern 3: Vietnamese "tốt nghiệp tháng 3/2027" / "ra trường 03/2027"
  const p3 = src.match(
    /(?:tốt\s*nghiệp|ra\s*trường)\s*(?:vào\s*)?(?:k[ìi]\s*)?(?:tháng\s*)?(\d{1,2})\s*[\/\-]\s*(20\d{2})/i
  );
  if (p3) {
    const m = Number(p3[1]);
    const y = Number(p3[2]);
    if (y >= 2015 && y <= 2045 && m >= 1 && m <= 12) return `${y}-${pad2(m)}`;
  }

  // Pattern 4: 2-digit Japanese year like "27年3月卒業"
  const p4 = src.match(/(?:^|[^\d])([23]\d)年\s*(\d{1,2})\s*月\s*(?:卒業|卒)/);
  if (p4) {
    const y = 2000 + Number(p4[1]);
    const m = Number(p4[2]);
    if (y >= 2020 && y <= 2040 && m >= 1 && m <= 12) return `${y}-${pad2(m)}`;
  }

  return '';
}

export function extractSchoolAndGraduationFromCandidate(
  candidate: Partial<Candidate>
): { schoolName: string; graduationDate: string } {
  const existingSchool = normalizeSchoolNameClean(candidate.schoolName);
  const existingGrad = normalizeGraduationDateValue(candidate.graduationDate);

  if (existingSchool && existingGrad) {
    return { schoolName: existingSchool, graduationDate: existingGrad };
  }

  const combinedText = [
    candidate.memo,
    candidate.negotiationLog,
    candidate.conversionGoal,
    candidate.previousCompany,
    candidate.startDate,
  ]
    .filter(Boolean)
    .join('\n');

  const schoolName = existingSchool || extractSchoolNameFromText(combinedText);
  const graduationDate = existingGrad || extractGraduationDateFromText(combinedText);

  return { schoolName, graduationDate };
}

export function getEffectiveCandidateSchoolName(candidate: Partial<Candidate>): string {
  return extractSchoolAndGraduationFromCandidate(candidate).schoolName;
}

export function getEffectiveCandidateGraduationDate(candidate: Partial<Candidate>): string {
  return extractSchoolAndGraduationFromCandidate(candidate).graduationDate;
}

export interface SchoolFilterOption {
  value: string;
  label: string;
  count: number;
}

export function buildSchoolNameFilterOptions(people: Candidate[]): SchoolFilterOption[] {
  const groups = new Map<
    string,
    { total: number; variantCounts: Map<string, number> }
  >();
  people.forEach((p) => {
    const school = getEffectiveCandidateSchoolName(p);
    if (!school) return;
    const key = getSchoolFilterCanonicalKey(school);
    if (!key) return;
    let group = groups.get(key);
    if (!group) {
      group = { total: 0, variantCounts: new Map<string, number>() };
      groups.set(key, group);
    }
    group.total += 1;
    group.variantCounts.set(school, (group.variantCounts.get(school) || 0) + 1);
  });

  const merged: Array<{ value: string; count: number }> = [];
  groups.forEach((group) => {
    const preferredValue = Array.from(group.variantCounts.entries()).sort((a, b) => {
      if (b[1] !== a[1]) return b[1] - a[1];
      if (a[0].length !== b[0].length) return a[0].length - b[0].length;
      return a[0].localeCompare(b[0], 'ja');
    })[0]?.[0];
    if (preferredValue) {
      merged.push({ value: preferredValue, count: group.total });
    }
  });

  return merged
    .sort((a, b) => {
      if (b.count !== a.count) return b.count - a.count;
      return a.value.localeCompare(b.value, 'ja');
    })
    .map(({ value, count }) => ({
      value,
      label: `${value} (${count})`,
      count,
    }));
}

export function collectAllKnownSchoolSuggestions(people: Candidate[]): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  const push = (val?: string) => {
    const clean = normalizeSchoolNameClean(val);
    const key = getSchoolFilterCanonicalKey(clean);
    if (!clean || !key || seen.has(key)) return;
    seen.add(key);
    result.push(clean);
  };

  people.forEach((p) => push(getEffectiveCandidateSchoolName(p)));
  BASE_KNOWN_SCHOOL_SUGGESTIONS.forEach((s) => push(s));
  return result;
}
