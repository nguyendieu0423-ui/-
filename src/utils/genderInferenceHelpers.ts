import type { Candidate } from '../types/crm';

export type CanonicalGenderShort = '男' | '女' | '未確認';

export const STANDARD_JLPT_ORDER: readonly string[] = [
  'N1',
  'N2',
  'N3',
  'N4',
  'N5',
  '日常会話',
  '要確認',
];

const UNSET_GENDER_VALUES = new Set([
  '',
  '未設定',
  '未記入',
  '未入力',
  '不明',
  '未確認',
  '-',
  '--',
  '—',
  'null',
  'undefined',
  'なし',
  '無',
]);

export function normalizeGenderBucket(raw?: unknown): CanonicalGenderShort {
  const s = String(raw || '').trim();
  if (!s || UNSET_GENDER_VALUES.has(s)) return '未確認';
  if (/^(?:女|女性|female|f|nữ|nu)$/i.test(s)) return '女';
  if (/^(?:男|男性|male|m|nam)$/i.test(s)) return '男';
  if (/女|female|\bnữ\b/i.test(s) && !/男/.test(s)) return '女';
  if (/男|male/i.test(s) && !/女/.test(s)) return '男';
  return '未確認';
}

export function isGenderUnsetOrEmpty(raw?: unknown): boolean {
  const s = String(raw || '').trim();
  return !s || UNSET_GENDER_VALUES.has(s);
}

export function isGenderStrictlyBlankOrUnset(raw?: unknown): boolean {
  const s = String(raw || '').trim();
  if (!s) return true;
  if (s === '未確認') return false;
  return UNSET_GENDER_VALUES.has(s);
}

function stripVietnameseDiacriticsLower(input: string): string {
  return input
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'd')
    .toLowerCase();
}

function cleanCandidateNameForGenderCheck(rawName: string): string {
  return String(rawName || '')
    .normalize('NFKC')
    .replace(/[（(][^()（）]*[）)]/g, ' ')
    .replace(/\[[^\]]*\]/g, ' ')
    .replace(/【[^】]*】/g, ' ')
    .replace(/\s*\/\s*Messenger.*$/i, ' ')
    .replace(/[^\p{L}\s.'-]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const VIETNAMESE_SURNAMES_ASCII = new Set([
  'nguyen',
  'tran',
  'le',
  'pham',
  'hoang',
  'huynh',
  'phan',
  'vu',
  'vo',
  'dang',
  'bui',
  'do',
  'ho',
  'ngo',
  'duong',
  'ly',
  'truong',
  'dao',
  'dinh',
  'ta',
  'mai',
  'trinh',
  'cao',
  'lam',
  'luong',
  'to',
  'vuong',
  'phung',
  'chau',
  'tong',
  'la',
  'doan',
  'chu',
  'khuong',
  'quach',
  'mac',
  'trieu',
  'tang',
  'giang',
  'thai',
  'ninh',
]);

// Neutral / unisex / easily confused given names MUST stay 未確認 unless explicit middle marker (Thị / Văn) clarifies
const NEUTRAL_OR_AMBIGUOUS_VN_GIVEN_ASCII = new Set([
  'linh',
  'ha',
  'thu',
  'an',
  'binh',
  'minh',
  'khanh',
  'chi',
  'thanh',
  'giang',
  'tam',
  'tu',
  'nhu',
  'nguyen',
  'hau',
  'nhat',
  'ngoc',
  'anh',
  'duong',
  'quynh',
  'vy',
  'bao',
  'chau',
  'khue',
  'tien',
  'my',
  'yen',
  'truc',
  'thao',
  'trinh',
  'khuyen',
  'kieu',
  'lien',
  'han',
  'lyly',
  'tomu',
  'tom',
  'knul',
]);

// Distinctly male Vietnamese tokens (ASCII) when candidate is confirmed Vietnamese
const CLEAR_MALE_VN_TOKENS_ASCII = new Set([
  'trong',
  'dinh',
  'duc',
  'manh',
  'cong',
  'hung',
  'cuong',
  'dung',
  'tuan',
  'dat',
  'thang',
  'quan',
  'kien',
  'khai',
  'dao',
  'loc',
  'toan',
  'thinh',
  'trung',
  'nghia',
  'hieu',
  'bach',
  'phuc',
  'tai',
  'tung',
  'hai',
  'son',
  'long',
  'phong',
  'nam',
  'vuong',
  'tri',
  'hoang',
  'quang',
  'huy',
  'vinh',
  'khanhs',
]);

// Ambiguous female-ish ASCII tokens paired with ASCII "VAN" (could be Văn male OR Vân female)
const FEMALE_FOLLOWERS_AFTER_VAN_ASCII = new Set([
  'anh',
  'trang',
  'nhi',
  'chi',
  'ha',
  'linh',
  'thu',
  'huong',
  'hoa',
  'phuong',
  'mai',
  'lan',
  'oanh',
  'thuy',
  'nguyet',
  'quynh',
  'nhung',
  'hang',
  'loan',
  'ngan',
  'yen',
  'vy',
]);

// Distinctly female Vietnamese tokens (diacritic-checked or unambiguous ASCII)
const CLEAR_FEMALE_VN_DIACRITIC_TOKENS = new Set([
  'thị',
  'thúy',
  'thuý',
  'hằng',
  'nhung',
  'tuyết',
  'diễm',
  'oanh',
  'loan',
  'yến',
  'huyền',
  'phượng',
  'diệu',
  'bích',
  'ngọc bích',
  'kiều',
  'lệ',
  'trinh',
  'thùy',
  'thuỳ',
  'hiền',
  'trâm',
  'hương',
]);

function inferGenderFromProfileText(cand: Partial<Candidate>): {
  gender: '男' | '女';
  evidence: string;
} | null {
  const rirekishoTxt = [
    cand.savedRirekisho?.draft?.motivation,
    cand.savedRirekisho?.draft?.selfPr,
    cand.savedRirekisho?.draft?.personalRequests,
  ]
    .filter(Boolean)
    .join('\n');

  const rawSources = [
    cand.memo,
    cand.negotiationLog,
    cand.conversionGoal,
    cand.jobChangeReason,
    cand.japanExperience,
    rirekishoTxt,
  ]
    .filter(Boolean)
    .join('\n');

  if (!rawSources.trim()) return null;

  // Strip known noisy geographic/job-board phrases so we never false-match "Việt Nam", "男女不問", etc.
  const sanitized = rawSources
    .replace(/Chưa có họ tên khai sinh[^\n]*/gi, ' ')
    .replace(/(?:性別不問|男女不問|男性不問|女性不問|男女問わず|性別問わず|男女歓迎|女性活躍|男性活躍)/g, ' ')
    .replace(/\b(?:Việt\s*Nam|Viet\s*Nam|Nam\s*Định|Nam\s*Dinh|Hà\s*Nam|Ha\s*Nam|Quảng\s*Nam|Quang\s*Nam|Nam\s*Từ\s*Liêm|Nam\s*Tu\s*Liem|Nam\s*Sách|Nam\s*Đàn|Ý\s*Yên|An\s*Lão)\b/gi, ' ');

  // 1. Explicit labeled gender line (e.g. "性別: 男", "性別：女性", "giới tính: nữ")
  const explicitMatches = Array.from(
    sanitized.matchAll(
      /(?:^|[\n\r|｜【\[・\s])(?:性別|giới\s*tính)\s*[:：=]\s*(男(?:性)?|女(?:性)?|male|female|nam|nữ|nu)(?=$|[\s,、。・/|｜)）\]\n])/gi
    )
  );
  let foundExplicitMale = false;
  let foundExplicitFemale = false;
  for (const m of explicitMatches) {
    const token = String(m[1] || '').trim().toLowerCase();
    if (/^(?:女|女性|female|nữ|nu)$/.test(token)) foundExplicitFemale = true;
    else if (/^(?:男|男性|male|nam)$/.test(token)) foundExplicitMale = true;
  }
  if (foundExplicitMale && !foundExplicitFemale) {
    return { gender: '男', evidence: 'チャット・プロフィール記載' };
  }
  if (foundExplicitFemale && !foundExplicitMale) {
    return { gender: '女', evidence: 'チャット・プロフィール記載' };
  }

  // 2. Checked box in extracted Rirekisho / memo text (e.g. "☑男", "男(○)", "女 ☑")
  const checkboxText = [cand.memo, cand.negotiationLog, rirekishoTxt].filter(Boolean).join('\n');
  if (checkboxText) {
    const hasMaleCheck =
      /[☑✓✔■●〇○レ]\s*男(?:性)?\b|\b男(?:性)?\s*[☑✓✔■●〇○レ]|\b男\s*[（(][〇○レ✓][）)]/.test(
        checkboxText
      );
    const hasFemaleCheck =
      /[☑✓✔■●〇○レ]\s*女(?:性)?\b|\b女(?:性)?\s*[☑✓✔■●〇○レ]|\b女\s*[（(][〇○レ✓][）)]/.test(
        checkboxText
      );
    if (hasMaleCheck && !hasFemaleCheck) {
      return { gender: '男', evidence: '履歴書・メモ記載' };
    }
    if (hasFemaleCheck && !hasMaleCheck) {
      return { gender: '女', evidence: '履歴書・メモ記載' };
    }
  }

  // 3. Explicit candidate-targeted recruitment/bio cues (skip proxy-referral ambiguity)
  const isProxyNote = /người\s*giới\s*thiệu|đầu\s*mối\s*trung\s*gian/i.test(sanitized);
  if (!isProxyNote) {
    const hasMaleTargetCue =
      /男性応募可能|男性限定求人|\b(?:ứng\s*viên\s*nam|bạn\s*nam|bản\s*thân\s*là\s*nam|vợ\s*(?:em|mình)\s*(?:đang|ở|cùng)|妻と(?:一緒|同居))/i.test(
        sanitized
      );
    const hasFemaleTargetCue =
      /女性応募可能|女性限定求人|\b(?:ứng\s*viên\s*nữ|bạn\s*nữ|bản\s*thân\s*là\s*nữ|đang\s*mang\s*thai|mang\s*bầu|nghỉ\s*thai\s*sản|chồng\s*(?:em|mình)\s*(?:đang|ở|cùng)|夫と(?:一緒|同居)|妊娠中|産休)/i.test(
        sanitized
      );
    if (hasMaleTargetCue && !hasFemaleTargetCue) {
      return { gender: '男', evidence: 'プロフィール・メモ記載' };
    }
    if (hasFemaleTargetCue && !hasMaleTargetCue) {
      return { gender: '女', evidence: 'プロフィール・メモ記載' };
    }
  }

  return null;
}

function inferGenderFromVietnameseName(cand: Partial<Candidate>): {
  gender: '男' | '女';
  evidence: string;
} | null {
  const nat = String(cand.nationality || '').trim();
  // Foreign names (non-Vietnamese nationality) MUST NOT be guessed from name alone
  if (nat && nat !== 'ベトナム' && nat !== '国籍不明' && !/ベトナム|việt\s*nam/i.test(nat)) {
    return null;
  }

  const rawCandidatesNames = [cand.name, cand.fbName]
    .map((n) => cleanCandidateNameForGenderCheck(String(n || '')))
    .filter(Boolean);

  for (const cleanedName of rawCandidatesNames) {
    const rawTokens = cleanedName.split(/\s+/).filter(Boolean);
    if (rawTokens.length < 2) continue;

    // Disqualify abbreviations / single-letter initials (e.g. "H NOT KNUL", "N.T.L", "A Nguyen")
    if (rawTokens.some((tok) => tok.replace(/\./g, '').length <= 1)) {
      continue;
    }

    const lowerDiacriticTokens = rawTokens.map((t) => t.toLowerCase());
    const asciiTokens = rawTokens.map((t) => stripVietnameseDiacriticsLower(t));

    // Must verify this is actually a Vietnamese name: either Vietnamese nationality, Vietnamese diacritics, or Vietnamese surname
    const hasVietnameseDiacritics = /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]/i.test(
      cleanedName
    );
    const hasVietnameseSurname =
      VIETNAMESE_SURNAMES_ASCII.has(asciiTokens[0]) ||
      VIETNAMESE_SURNAMES_ASCII.has(asciiTokens[asciiTokens.length - 1]);

    if (!hasVietnameseDiacritics && !hasVietnameseSurname) {
      continue;
    }
    if (!nat && !hasVietnameseDiacritics && !hasVietnameseSurname) {
      continue;
    }

    // 1. Explicit "Thị" / "Thi" as middle name (index >= 1 and < length - 1 or >= 1 when 2+ tokens)
    const middleAndTailAscii = asciiTokens.slice(1);
    const hasThiMiddle = asciiTokens
      .slice(1, asciiTokens.length - 1)
      .some((t) => t === 'thi');
    if (hasThiMiddle) {
      return { gender: '女', evidence: '氏名(ミドルネーム: Thị)' };
    }

    // 2. Explicit diacritic "Văn" as middle name (never "Vân")
    const hasExactVanDiacritic = lowerDiacriticTokens
      .slice(1, lowerDiacriticTokens.length - 1)
      .some((t) => t === 'văn') ||
      (lowerDiacriticTokens.length >= 2 && lowerDiacriticTokens[0] === 'văn' && hasVietnameseSurname);
    if (hasExactVanDiacritic) {
      return { gender: '男', evidence: '氏名(ミドルネーム: Văn)' };
    }

    // Check given name (usually last token, unless FB reversed like "Thị Bích Phương Lê")
    const lastIsSurname =
      !VIETNAMESE_SURNAMES_ASCII.has(asciiTokens[0]) &&
      VIETNAMESE_SURNAMES_ASCII.has(asciiTokens[asciiTokens.length - 1]);
    const givenTokenAscii = lastIsSurname
      ? asciiTokens[asciiTokens.length - 2] || asciiTokens[0]
      : asciiTokens[asciiTokens.length - 1];

    // If given name itself is neutral / ambiguous (Linh, Hà, Thư, An, Bình, Minh, Tâm, Tú...), leave 未確認
    if (NEUTRAL_OR_AMBIGUOUS_VN_GIVEN_ASCII.has(givenTokenAscii)) {
      continue;
    }

    // 3. Unaccented ASCII "VAN" middle name ONLY when paired with clearly male tokens (not female followers like Van Anh / Van Trang)
    const hasAsciiVanMiddle = asciiTokens
      .slice(1, asciiTokens.length - 1)
      .some((t) => t === 'van');
    if (hasAsciiVanMiddle) {
      const hasFemaleFollower = middleAndTailAscii.some((t) =>
        FEMALE_FOLLOWERS_AFTER_VAN_ASCII.has(t)
      );
      const hasMaleFollower = middleAndTailAscii.some((t) =>
        CLEAR_MALE_VN_TOKENS_ASCII.has(t)
      );
      if (!hasFemaleFollower && (hasMaleFollower || !NEUTRAL_OR_AMBIGUOUS_VN_GIVEN_ASCII.has(givenTokenAscii))) {
        return { gender: '男', evidence: '氏名(ミドルネーム: Van)' };
      }
    }

    // 4. Clear female diacritic tokens in non-surname positions (when given name isn't ambiguous)
    const bodyDiacriticTokens = lastIsSurname
      ? lowerDiacriticTokens.slice(0, lowerDiacriticTokens.length - 1)
      : lowerDiacriticTokens.slice(1);
    const matchedFemaleTok = bodyDiacriticTokens.find((tok) =>
      CLEAR_FEMALE_VN_DIACRITIC_TOKENS.has(tok)
    );
    if (matchedFemaleTok) {
      return { gender: '女', evidence: '氏名(ベトナム人女性名)' };
    }

    // 5. Clear male tokens in multi-token Vietnamese full names (avoid guessing from "Quang" when given is neutral like Quang Linh — already guarded above!)
    if (rawTokens.length >= 2) {
      const bodyAsciiTokens = lastIsSurname
        ? asciiTokens.slice(0, asciiTokens.length - 1)
        : asciiTokens.slice(1);
      // Require strong male given name or >= 2 male tokens / middle "trọng", "đình", "đức", "mạnh", "công"
      const strongMaleMiddleOrGiven = bodyAsciiTokens.some((tok) =>
        ['trong', 'dinh', 'manh', 'cong', 'hung', 'cuong', 'dung', 'tuan', 'dat', 'thang', 'quan', 'kien', 'khai', 'dao', 'loc', 'toan', 'thinh', 'trung', 'nghia', 'hieu', 'tung', 'hai', 'son', 'long', 'phong'].includes(tok)
      );
      if (strongMaleMiddleOrGiven) {
        return { gender: '男', evidence: '氏名(ベトナム人男性名)' };
      }
    }
  }

  return null;
}

export function inferCandidateGenderFromEvidence(cand: Partial<Candidate>): {
  gender: CanonicalGenderShort;
  inferred: boolean;
  evidence?: string;
} {
  // 1. CV / Rirekisho draft gender
  const cvGenderRaw = String(cand.savedRirekisho?.draft?.gender || '').trim();
  const cvGenderBucket = normalizeGenderBucket(cvGenderRaw);
  if (cvGenderBucket === '男' || cvGenderBucket === '女') {
    return {
      gender: cvGenderBucket,
      inferred: true,
      evidence: '履歴書(CV)',
    };
  }

  // 2. Chat / Memo / Profile explicit gender evidence
  const textCue = inferGenderFromProfileText(cand);
  if (textCue) {
    return {
      gender: textCue.gender,
      inferred: true,
      evidence: textCue.evidence,
    };
  }

  // 3. Unambiguous Vietnamese name evidence (never guesses foreign or neutral names)
  const nameCue = inferGenderFromVietnameseName(cand);
  if (nameCue) {
    return {
      gender: nameCue.gender,
      inferred: true,
      evidence: nameCue.evidence,
    };
  }

  return {
    gender: '未確認',
    inferred: false,
  };
}

export function applyAutoGenderInferenceToCandidate(cand: Candidate): {
  candidate: Candidate;
  changed: boolean;
} {
  const existingBucket = normalizeGenderBucket(cand.gender);
  // NEVER overwrite existing confirmed 男 / 男性 / 女 / 女性
  if (existingBucket === '男' || existingBucket === '女') {
    return { candidate: cand, changed: false };
  }

  // Respect explicit manual confirmation of 未確認
  if (cand.genderManuallyEdited && String(cand.gender || '').trim() === '未確認') {
    return { candidate: cand, changed: false };
  }

  // Only fill blank / unset ('', '未設定', '未記入', '不明', '-', '--') OR re-evaluate unedited '未確認' if CV/text now gives clue
  const rawTrimmed = String(cand.gender || '').trim();
  const isBlankOrPlaceholder = isGenderStrictlyBlankOrUnset(rawTrimmed);

  if (isBlankOrPlaceholder) {
    const res = inferCandidateGenderFromEvidence(cand);
    return {
      candidate: {
        ...cand,
        gender: res.gender,
        genderInferred: res.inferred,
        genderInferenceEvidence: res.evidence,
      },
      changed: true,
    };
  }

  return { candidate: cand, changed: false };
}

export function applyAutoGenderInferenceToList(list: Candidate[]): {
  list: Candidate[];
  changedCount: number;
  inferredCount: number;
  unconfirmedCount: number;
} {
  let changedCount = 0;
  let inferredCount = 0;
  let unconfirmedCount = 0;

  const next = list.map((c) => {
    const res = applyAutoGenderInferenceToCandidate(c);
    if (res.changed) {
      changedCount += 1;
      if (res.candidate.genderInferred) inferredCount += 1;
      else if (res.candidate.gender === '未確認') unconfirmedCount += 1;
    }
    return res.candidate;
  });

  return {
    list: changedCount > 0 ? next : list,
    changedCount,
    inferredCount,
    unconfirmedCount,
  };
}

export function normalizeJlptBucket(raw?: unknown): string {
  const s = String(raw || '').trim();
  if (!s || s === '未設定' || s === '未記入' || s === '-') return '要確認';
  return s;
}

export interface JlptDisplayLabel {
  shortLabel: string;
  fullLabel: string;
  isLong: boolean;
}

export function formatJlptDisplayLabel(raw?: unknown): JlptDisplayLabel {
  const fullLabel = normalizeJlptBucket(raw);
  if (/上級|advanc(?:e|ed)\s*level/i.test(fullLabel)) {
    return {
      shortLabel: '上級・その他',
      fullLabel,
      isLong: fullLabel !== '上級・その他',
    };
  }
  if (fullLabel.length > 14) {
    return {
      shortLabel: `${fullLabel.slice(0, 10)}…`,
      fullLabel,
      isLong: true,
    };
  }
  return {
    shortLabel: fullLabel,
    fullLabel,
    isLong: false,
  };
}

export interface GenderJlptCrossTabRow {
  jlpt: string;
  male: number;
  female: number;
  unconfirmed: number;
  total: number;
  inferredMale: number;
  inferredFemale: number;
}

export interface GenderJlptCrossTabSummary {
  rows: GenderJlptCrossTabRow[];
  totals: GenderJlptCrossTabRow;
}

export function buildGenderJlptCrossTab(people: Candidate[]): GenderJlptCrossTabSummary {
  const countsMap = new Map<string, GenderJlptCrossTabRow>();

  const ensureRow = (jlpt: string): GenderJlptCrossTabRow => {
    let row = countsMap.get(jlpt);
    if (!row) {
      row = {
        jlpt,
        male: 0,
        female: 0,
        unconfirmed: 0,
        total: 0,
        inferredMale: 0,
        inferredFemale: 0,
      };
      countsMap.set(jlpt, row);
    }
    return row;
  };

  STANDARD_JLPT_ORDER.forEach((lv) => ensureRow(lv));

  const totals: GenderJlptCrossTabRow = {
    jlpt: '合計',
    male: 0,
    female: 0,
    unconfirmed: 0,
    total: 0,
    inferredMale: 0,
    inferredFemale: 0,
  };

  for (const p of people) {
    const lv = normalizeJlptBucket(p.jlpt);
    const g = normalizeGenderBucket(p.gender);
    const row = ensureRow(lv);
    row.total += 1;
    totals.total += 1;

    if (g === '男') {
      row.male += 1;
      totals.male += 1;
      if (p.genderInferred) {
        row.inferredMale += 1;
        totals.inferredMale += 1;
      }
    } else if (g === '女') {
      row.female += 1;
      totals.female += 1;
      if (p.genderInferred) {
        row.inferredFemale += 1;
        totals.inferredFemale += 1;
      }
    } else {
      row.unconfirmed += 1;
      totals.unconfirmed += 1;
    }
  }

  const rows = Array.from(countsMap.values()).sort((a, b) => {
    const ia = STANDARD_JLPT_ORDER.indexOf(a.jlpt);
    const ib = STANDARD_JLPT_ORDER.indexOf(b.jlpt);
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return a.jlpt.localeCompare(b.jlpt, 'ja');
  });

  return { rows, totals };
}
