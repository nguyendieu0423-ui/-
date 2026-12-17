import type { Candidate, KyujinCompany, KyujinSlot } from '../types/crm';
import {
  evaluateCandidateKyujinMatches,
  normalizeCanonicalNationality,
  normalizeKyujinCompanyName,
} from './crmHelpers';
import {
  buildFreeJinzaiLifecycleCopyText,
  canonicalizeReportIndustry,
  evaluateFreeJinzaiLifecycleAnalytics,
  type CandidateTrendsAnalysis,
  type SupplyDemandGapItem,
} from './reportAnalyticsHelpers';
import {
  computeKyujinTotalMonthlyIncome,
  extractKyujinSalaryInfo,
  normalizeJapaneseNumberText,
} from './salaryParser';

export type KyujinBenchmarkRank = 'S' | 'A' | 'B' | 'C';
export type KyujinMetricStatus = 'pass' | 'warn' | 'fail';
export type KyujinBottleneckKey =
  | 'low_salary'
  | 'low_holidays'
  | 'no_housing'
  | 'high_reqs'
  | 'poor_listing';

export interface KyujinBenchmarkMetric {
  key: 'salary' | 'holidays' | 'housing' | 'requirements' | 'quality';
  labelJa: string;
  labelVi: string;
  actualText: string;
  benchmarkText: string;
  status: KyujinMetricStatus;
  noteJa: string;
}

export interface KyujinSlotBenchmarkResult {
  rank: KyujinBenchmarkRank;
  score: number;
  rankBadgeText: string;
  metrics: KyujinBenchmarkMetric[];
  bottlenecks: KyujinBottleneckKey[];
}

export interface KyujinBottleneckSummaryItem {
  key: KyujinBottleneckKey;
  labelJa: string;
  labelVi: string;
  count: number;
  pct: number;
}

export interface KyujinBottleneckSummary {
  totalOpenSlots: number;
  items: KyujinBottleneckSummaryItem[];
  slotKeyMap: Record<KyujinBottleneckKey, Set<string>>;
}

export interface KyujinDiagnosisReport {
  rank: KyujinBenchmarkRank;
  companyName: string;
  slotTitle: string;
  section1ReasonReportJa: string;
  section2ProposalReportJa: string;
  fullCopyText: string;
}

export const KYUJIN_BOTTLENECK_META: Record<
  KyujinBottleneckKey,
  { labelJa: string; labelVi: string }
> = {
  low_salary: {
    labelJa: '給与/手取り相場割れ',
    labelVi: 'Lương/thực nhận thấp hơn thị trường',
  },
  low_holidays: {
    labelJa: '休日数不足 (<96日)',
    labelVi: 'Ngày nghỉ ít (<96 ngày)',
  },
  no_housing: {
    labelJa: '社宅/住宅支援なし',
    labelVi: 'Không hỗ trợ nhà ở/KTX',
  },
  high_reqs: {
    labelJa: '要件厳しい (N2/経験/制限)',
    labelVi: 'Yêu cầu cao (N2/KN/hạn chế)',
  },
  poor_listing: {
    labelJa: '記載不備/FB未投稿',
    labelVi: 'Thiếu thông tin/chưa đăng FB',
  },
};

function parseEstimatedNetYen(slot: KyujinSlot): number | null {
  const netRaw = normalizeJapaneseNumberText(String(slot.estimatedNetSalary || '').trim());
  if (!netRaw) return null;
  const parsed = extractKyujinSalaryInfo(netRaw, { assumeBareNumberIsSalary: true });
  if (parsed.salaryType === 'monthly' && parsed.numericAmount) {
    return parsed.numericAmount;
  }
  const manM = netRaw.match(/(\d+(?:\.\d+)?)\s*万/);
  if (manM) return Math.round(Number(manM[1]) * 10000);
  const yenM = netRaw.replace(/,/g, '').match(/(\d{5,7})/);
  if (yenM) return Number(yenM[1]);
  return null;
}

const LEAVE_NOISE_PHRASE_RX =
  /(?:産前産後休暇|産前[・／/]?産後休暇|育児休暇|育児休業|介護休暇|介護休業|慶弔休暇|特別休暇|リフレッシュ休暇|夏季休暇|年末年始休暇|年次有給休暇|有給休暇|シフトに基づく休日|シフト制による休日|シフトによる|勤務表による|会社カレンダーによる)/g;

function stripHolidayLeaveNoise(raw = ''): string {
  return normalizeJapaneseNumberText(String(raw || ''))
    .replace(LEAVE_NOISE_PHRASE_RX, ' ')
    .replace(/[・•●■◆、,\/／\s]+/g, ' ')
    .trim();
}

function parseAnnualHolidaysCount(rawHolidays = '', extraText = ''): {
  annualDays: number | null;
  displayLabel: string;
} {
  const rawTrim = String(rawHolidays || '').trim();
  const strippedRaw = stripHolidayLeaveNoise(rawTrim);
  const strippedExtra = stripHolidayLeaveNoise(extraText);

  if (!rawTrim && !strippedExtra) {
    return { annualDays: null, displayLabel: '要確認' };
  }
  if (/^(?:要確認|未定|なし|-+)$/.test(rawTrim) && !strippedExtra) {
    return { annualDays: null, displayLabel: rawTrim || '要確認' };
  }

  // 1) Explicit 年間休日 / 年間休日日数 (40..200) in rawHolidays first, then extraText
  for (const src of [normalizeJapaneseNumberText(rawTrim), strippedExtra]) {
    if (!src) continue;
    const annualM = src.match(/(?:年間休日日数|年間休日|年間公休)\s*[：:・|｜\s]*(?:約|合計|最低)?\s*(\d{2,3})\s*日/);
    if (annualM) {
      const d = Number(annualM[1]);
      if (d >= 40 && d <= 200) {
        return { annualDays: d, displayLabel: `${d}日/年` };
      }
    }
  }

  // 2) Bare "103日" / "105日以上" inside rawHolidays field
  const normRaw = normalizeJapaneseNumberText(rawTrim);
  const daysOnlyM = normRaw.match(/^(\d{2,3})\s*日/);
  if (daysOnlyM) {
    const d = Number(daysOnlyM[1]);
    if (d >= 40 && d <= 200) {
      return { annualDays: d, displayLabel: `${d}日/年` };
    }
  }

  // 3) Monthly off-days: "月8〜9日休み" / "月9日休" (strictly 4..15 days and must carry 休/公休/休み or be in holidays field)
  for (const [src, isHolidaysField] of [
    [strippedRaw, true],
    [strippedExtra, false],
  ] as const) {
    if (!src) continue;
    const monthRx = isHolidaysField
      ? /月\s*(\d{1,2})(?:\s*[～\-〜・]\s*(\d{1,2}))?\s*日(?:\s*(?:休み?|公休|以上|程度))?/
      : /月\s*(\d{1,2})(?:\s*[～\-〜・]\s*(\d{1,2}))?\s*日\s*(?:休み?|公休)/;
    const monthM = src.match(monthRx);
    if (monthM) {
      const mLow = Number(monthM[1]);
      const mHigh = monthM[2] ? Number(monthM[2]) : mLow;
      if (mLow >= 4 && mLow <= 15 && mHigh >= mLow && mHigh <= 16) {
        const avg = Math.round(((mLow + mHigh) / 2) * 12);
        const labelBase =
          strippedRaw || (mHigh > mLow ? `月${mLow}〜${mHigh}日休` : `月${mLow}日休`);
        return { annualDays: avg, displayLabel: `${labelBase}（年約${avg}日）` };
      }
    }
  }

  // 4) Weekly rest systems (完全週休2日制=115日, 週休2日制=105日)
  const combinedClean = `${normRaw} ${strippedExtra}`.trim();
  if (/完全週休2日|完全週休二日/.test(combinedClean)) {
    return {
      annualDays: 115,
      displayLabel: strippedRaw || '完全週休2日制（年115日前後）',
    };
  }
  if (/週休2日|週休二日/.test(combinedClean)) {
    return {
      annualDays: 105,
      displayLabel: strippedRaw || '週休2日制（年105日以上）',
    };
  }
  if (/週休1日|週1日休/.test(combinedClean)) {
    return {
      annualDays: 52,
      displayLabel: strippedRaw || '週休1日（年52日相当）',
    };
  }

  // If rawHolidays contained ONLY leave boilerplate like "・産前産後休暇・有給休暇・シフトに基づく休日"
  if (rawTrim && !strippedRaw) {
    return { annualDays: null, displayLabel: '年間休日数未記載（要確認）' };
  }
  return { annualDays: null, displayLabel: rawTrim || '要確認' };
}

const BENCHMARK_NAT_LIST: Array<{ canonical: string; rx: RegExp }> = [
  { canonical: 'ベトナム', rx: /ベトナム|viet\s*nam|việt\s*nam|\bvn\b/i },
  { canonical: 'ミャンマー', rx: /ミャンマー|myanmar|burma/i },
  { canonical: 'インドネシア', rx: /インドネシア|indonesia/i },
  { canonical: 'ネパール', rx: /ネパール|nepal/i },
  { canonical: 'フィリピン', rx: /フィリピン|philippines?|filipino/i },
  { canonical: 'カンボジア', rx: /カンボジア|cambodia|campuchia/i },
  { canonical: '中国', rx: /中国|china|trung\s*quốc/i },
  { canonical: 'バングラデシュ', rx: /バングラ(?:デシュ)?|bangladesh/i },
  { canonical: 'スリランカ', rx: /スリランカ|sri\s*lanka/i },
  { canonical: 'タイ', rx: /タイ人|タイ国籍|thailand|thái\s*lan/i },
  { canonical: 'インド', rx: /インド人|インド国籍|\bindia\b|ấn\s*độ/i },
  { canonical: 'モンゴル', rx: /モンゴル|mongolia|mông\s*cổ/i },
  { canonical: 'ウズベキスタン', rx: /ウズベキスタン|uzbekistan/i },
];

export function detectKyujinNationalityRestriction(
  comp: Partial<KyujinCompany>,
  slot: Partial<KyujinSlot>
): {
  hasRestriction: boolean;
  onlyNationalities: string[];
  excludedNationalities: string[];
  genericRestriction: boolean;
  barrierTextJa: string;
} {
  const fullText = [
    ...(slot.targetNationalities || []),
    ...(comp.targetNationalities || []),
    ...(slot.excludedNationalities || []),
    ...(comp.excludedNationalities || []),
    ...(slot.requiredConditions || []),
    ...(comp.requiredConditions || []),
    ...(slot.ngConditions || []),
    ...(comp.ngConditions || []),
    slot.jobDescription || '',
    slot.experienceDetail || '',
    slot.specialBenefits || '',
    slot.targetVisa || '',
    slot.experienceRequirement || '',
    comp.companyName || '',
  ]
    .filter(Boolean)
    .join('\n');

  const onlySet = new Set<string>(
    [...(slot.targetNationalities || []), ...(comp.targetNationalities || [])]
      .map((raw) => {
        const s = String(raw || '').trim();
        const found = BENCHMARK_NAT_LIST.find((n) => n.rx.test(s));
        return found ? found.canonical : s.replace(/人$/, '');
      })
      .filter(Boolean)
  );
  const ngSet = new Set<string>(
    [...(slot.excludedNationalities || []), ...(comp.excludedNationalities || [])]
      .map((raw) => {
        const s = String(raw || '').trim();
        const found = BENCHMARK_NAT_LIST.find((n) => n.rx.test(s));
        return found ? found.canonical : s.replace(/人$/, '');
      })
      .filter(Boolean)
  );

  // Detect positive exclusivity: e.g. ベトナム人のみ, ミャンマー限定, インドネシア限定, 対象国籍：〇〇のみ
  for (const entry of BENCHMARK_NAT_LIST) {
    const onlyRx = new RegExp(
      `(?:${entry.rx.source})(?:人|国籍)?\\s*(?:のみ|限定|専用|だけ|に限定)`,
      'i'
    );
    const taggedOnlyRx = new RegExp(
      `(?:対象国籍|募集国籍|採用国籍|国籍)\\s*[：:|｜\\s]*(?:は)?\\s*[^\\n。()（）]{0,20}(?:${entry.rx.source})[^\\n。()（）]{0,16}(?:のみ|限定)`,
      'i'
    );
    const viOnlyRx = new RegExp(
      `(?:chỉ\\s*tuyển|chỉ\\s*nhận)\\s*(?:người\\s*)?(?:${entry.rx.source})`,
      'i'
    );
    if (onlyRx.test(fullText) || taggedOnlyRx.test(fullText) || viOnlyRx.test(fullText)) {
      onlySet.add(entry.canonical);
    }

    const ngRx = new RegExp(
      `(?:${entry.rx.source})(?:人|国籍)?\\s*(?:NG|不可|採用不可|応募不可|対象外|受け入れ不可)`,
      'i'
    );
    if (ngRx.test(fullText)) {
      ngSet.add(entry.canonical);
    }
  }

  // Also check tagged "対象国籍：ベトナム" without "不問/多国籍"
  const taggedFieldM = fullText.match(
    /(?:対象国籍|募集国籍|採用国籍)\s*[：:|｜]\s*([^\n。()（）]{2,40})/g
  );
  if (taggedFieldM) {
    for (const seg of taggedFieldM) {
      if (/不問|多国籍|問わず|全国籍|制限なし/.test(seg)) continue;
      const matchedInSeg = BENCHMARK_NAT_LIST.filter((n) => n.rx.test(seg)).map((n) => n.canonical);
      if (matchedInSeg.length >= 1 && matchedInSeg.length <= 2) {
        matchedInSeg.forEach((n) => onlySet.add(n));
      }
    }
  }

  // Check if excludedNationalities implies a single-country whitelist or has explicit NG labels
  const onlyNationalities = Array.from(onlySet);
  // If user stored excludedNationalities without onlySet, keep them in excludedNationalities (exclude auto-filled extras when onlySet already captured the target)
  const excludedNationalities = Array.from(ngSet).filter((n) => !onlySet.has(n));
  const genericRestriction =
    onlyNationalities.length === 0 &&
    excludedNationalities.length === 0 &&
    /(?:国籍限定|特定国籍(?:のみ|限定)|国籍制限あり)/.test(fullText) &&
    !/国籍不問|国籍制限なし/.test(fullText);

  const hasRestriction =
    onlyNationalities.length > 0 || excludedNationalities.length > 0 || genericRestriction;

  let barrierTextJa = '';
  if (onlyNationalities.length > 0) {
    const label = onlyNationalities.map((n) => `${n}人`).join('・');
    barrierTextJa = `国籍制限あり（${label}のみ／他国籍不可により紹介母数が50〜75%減少）`;
  } else if (excludedNationalities.length > 0) {
    const label = excludedNationalities.join('・');
    barrierTextJa = `国籍制限あり（${label}NG／他国籍不可により紹介母数が50〜75%減少）`;
  } else if (genericRestriction) {
    barrierTextJa = '国籍制限あり（特定国籍限定／他国籍不可により紹介母数が50〜75%減少）';
  }

  return {
    hasRestriction,
    onlyNationalities,
    excludedNationalities,
    genericRestriction,
    barrierTextJa,
  };
}

export function evaluateKyujinMarketBenchmark(
  comp: Pick<
    KyujinCompany,
    | 'companyName'
    | 'industry'
    | 'employmentType'
    | 'excludedNationalities'
    | 'excludedGenders'
    | 'requiredConditions'
    | 'ngConditions'
  >,
  slot: KyujinSlot
): KyujinSlotBenchmarkResult {
  const empType = String(slot.employmentType || comp.employmentType || '').trim();
  const isPureBaito =
    /アルバイト|パート|baito/i.test(empType) &&
    !/正社員|正職員|特定技能|Tokutei/i.test(empType);

  // 1. Salary vs Market Benchmark (sum fixed allowances & convert hourly to monthly ×8h×21d)
  const incomeInfo = computeKyujinTotalMonthlyIncome(slot);
  const netYen = parseEstimatedNetYen(slot);
  let salaryStatus: KyujinMetricStatus = 'warn';
  let salaryNoteJa = '給与情報が未入力のため確認推奨';
  let salaryActual = slot.salary || (slot.hourlyWage ? `時給 ${slot.hourlyWage}` : '要確認');
  let salaryBenchmark = '相場: 月給21〜23万円+ / 手取り17.5〜19.5万円+';
  let hasLowSalaryBottleneck = false;
  let strongSalaryBonus = false;

  const allowManText =
    incomeInfo.allowancesYen > 0
      ? `（手当+${(incomeInfo.allowancesYen / 10000).toFixed(1).replace(/\.0$/, '')}万込）`
      : '';

  if (incomeInfo.isHourly && incomeInfo.hourlyYen !== null) {
    const hr = incomeInfo.hourlyYen;
    const monthlyConverted = incomeInfo.totalGrossYen ?? hr * 8 * 21;
    const convMan = (monthlyConverted / 10000).toFixed(1).replace(/\.0$/, '');
    salaryActual = `時給 ${hr.toLocaleString('en-US')}円（月換算約${convMan}万円${allowManText}）`;

    if (isPureBaito) {
      salaryBenchmark = '相場: 時給1,150円〜1,300円（月換算19.5万円+）';
      if (hr >= 1200 || monthlyConverted >= 210000) {
        salaryStatus = 'pass';
        salaryNoteJa = '時給・月換算水準ともにアルバイト相場以上';
        if (hr >= 1350 || monthlyConverted >= 230000) strongSalaryBonus = true;
      } else if (hr >= 1100 || monthlyConverted >= 185000) {
        salaryStatus = 'warn';
        salaryNoteJa = '標準水準（交通費・シフト回数で訴求補完可）';
      } else {
        salaryStatus = 'fail';
        hasLowSalaryBottleneck = true;
        salaryNoteJa = '時給相場（1,150円〜）を下回る水準';
      }
    } else {
      // Full-time / Tokutei paid hourly -> judge by 8h × 21d + fixed allowances
      if (monthlyConverted < 195000) {
        salaryStatus = 'fail';
        hasLowSalaryBottleneck = true;
        salaryNoteJa = `時給換算${convMan}万円（8h×21日＋手当）で市場相場（21〜23万円+）を下回る`;
      } else if (monthlyConverted < 210000) {
        salaryStatus = 'warn';
        salaryNoteJa = `時給換算${convMan}万円で相場下限（21万円+で応募増）`;
      } else {
        salaryStatus = 'pass';
        salaryNoteJa = `時給換算${convMan}万円（8h×21日＋手当）で市場相場水準を満たす`;
        if (monthlyConverted >= 230000) strongSalaryBonus = true;
      }
    }
  } else {
    const totalGrossYen = incomeInfo.totalGrossYen;
    if (netYen !== null) {
      const netMan = (netYen / 10000).toFixed(1).replace(/\.0$/, '');
      const grossPrefix = totalGrossYen
        ? `総支給${(totalGrossYen / 10000).toFixed(1).replace(/\.0$/, '')}万円${allowManText} / `
        : '';
      salaryActual = `${grossPrefix}手取り約${netMan}万円`;
      if (netYen < 170000 && (!totalGrossYen || totalGrossYen < 210000)) {
        salaryStatus = 'fail';
        hasLowSalaryBottleneck = true;
        salaryNoteJa = `手取り${netMan}万円で17万円未満（転職者ニーズ17.5〜19.5万円割れ）`;
      } else if (netYen < 175000 && (!totalGrossYen || totalGrossYen < 210000)) {
        salaryStatus = 'warn';
        salaryNoteJa = `手取り${netMan}万円で相場下限（17.5万円+で応募増）`;
      } else {
        salaryStatus = 'pass';
        salaryNoteJa =
          netYen >= 175000
            ? '手取り17.5万円以上で競争力あり'
            : `固定手当込の総支給${(totalGrossYen! / 10000).toFixed(1).replace(/\.0$/, '')}万円で市場相場水準`;
        if (netYen >= 195000 || (totalGrossYen && totalGrossYen >= 230000)) {
          strongSalaryBonus = true;
        }
      }
    } else if (totalGrossYen !== null) {
      const grossMan = (totalGrossYen / 10000).toFixed(1).replace(/\.0$/, '');
      const allowanceNote =
        incomeInfo.allowancesYen > 0
          ? `（基本給+手当${(incomeInfo.allowancesYen / 10000).toFixed(1).replace(/\.0$/, '')}万）`
          : '';
      salaryActual = `月給 ${grossMan}万円${allowanceNote}${
        slot.bonus && !/なし|無/.test(slot.bonus) ? '·賞与あり' : ''
      }`;
      if (totalGrossYen < 195000) {
        salaryStatus = 'fail';
        hasLowSalaryBottleneck = true;
        salaryNoteJa = `総支給${grossMan}万円で市場相場（21〜23万円+）を大幅に下回る`;
      } else if (totalGrossYen < 210000) {
        salaryStatus = 'warn';
        salaryNoteJa = `総支給${grossMan}万円で相場（21〜23万円+）比でやや控えめ`;
      } else {
        salaryStatus = 'pass';
        salaryNoteJa = `総支給${grossMan}万円（固定手当込）で市場相場水準を満たす`;
        if (totalGrossYen >= 230000) strongSalaryBonus = true;
      }
    }
  }

  // 2. Annual Holidays vs Standard (>= 96 days is PASS; only < 96 days is 休日不足)
  const holidayParsed = parseAnnualHolidaysCount(slot.holidays || '', slot.jobDescription || '');
  let holidayStatus: KyujinMetricStatus = 'warn';
  let holidayNoteJa = '年間休日数が未記載（休暇種別のみ記載含む・要確認）';
  let hasLowHolidaysBottleneck = false;
  let strongHolidayBonus = false;

  if (holidayParsed.annualDays !== null) {
    const d = holidayParsed.annualDays;
    if (d < 75) {
      holidayStatus = 'fail';
      hasLowHolidaysBottleneck = true;
      holidayNoteJa = `年${d}日相当（52〜70日台）で業界標準105〜120日より大幅に少ない`;
    } else if (d < 96) {
      holidayStatus = 'fail';
      hasLowHolidaysBottleneck = true;
      holidayNoteJa = `年${d}日で基準96日未満（標準105〜120日に不足）`;
    } else if (d < 105) {
      holidayStatus = 'pass';
      holidayNoteJa = `年${d}日で基準96日以上を満たす（105日+でさらに好条件）`;
    } else {
      holidayStatus = 'pass';
      holidayNoteJa = '業界標準（105〜120日/年）を満たす好条件';
      if (d >= 115) strongHolidayBonus = true;
    }
  }

  // 3. Housing Support vs Relocator Needs (70% require 社宅/借上げ)
  const rawHousing = String(slot.housingSupport || '').trim();
  const extraHousingCtx = `${rawHousing} ${slot.specialBenefits || ''} ${slot.jobDescription || ''}`;
  let housingStatus: KyujinMetricStatus = 'pass';
  let housingNoteJa = '社宅・寮・住宅支援あり（遠方応募可）';
  let hasNoHousingBottleneck = false;

  if (
    !rawHousing ||
    /^(?:要確認|無|なし|提供無|提供なし|寮なし|社宅なし|不可|未定|-+)$/i.test(rawHousing) ||
    /寮なし|社宅なし|住宅支援なし|住居サポートなし/i.test(rawHousing)
  ) {
    if (/(?:社宅|社員寮|借上げ|住宅手当|家賃補助|寮あり|寮完備)/.test(extraHousingCtx)) {
      housingStatus = 'pass';
      housingNoteJa = '求人説明・待遇欄に寮/住宅補助の記載あり';
    } else {
      housingStatus = 'fail';
      hasNoHousingBottleneck = true;
      housingNoteJa = '社宅/住居支援なし（転職者の約70%が転居支援を希望）';
    }
  } else if (/相談|検討|一部|要問合せ/.test(rawHousing)) {
    housingStatus = 'warn';
    housingNoteJa = '住居支援は応相談（家賃目安の明記で応募率UP）';
  }

  // 4. Candidate Pool Fit vs Requirements (75-80% pool is N4/JFT/N3 without 介護福祉士 + Nationality Limits)
  const jlptReq = String(slot.minJlpt || '').trim().toUpperCase();
  const expReq = `${slot.experienceRequirement || ''} ${slot.experienceDetail || ''}`.trim();
  const careQualReq = String(slot.careQualification || '').trim();
  const ngAndReq = [
    ...(slot.requiredConditions || []),
    ...(comp.requiredConditions || []),
    ...(slot.ngConditions || []),
    ...(comp.ngConditions || []),
    slot.jobDescription || '',
    slot.experienceDetail || '',
    slot.specialBenefits || '',
    slot.targetVisa || '',
  ].join(' ');

  const natRestriction = detectKyujinNationalityRestriction(comp, slot);

  const reqBarriers: string[] = [];
  if (/\bN1\b|\bN2\b/.test(jlptReq)) {
    reqBarriers.push(`${jlptReq}必須（N4/JFT/N3層約75〜80%が対象外）`);
  }
  if (/介護福祉士必須|介護福祉士限定/.test(`${careQualReq} ${ngAndReq}`)) {
    reqBarriers.push('介護福祉士必須（無資格・初任者層を除外）');
  }
  if (
    /(?:経験\s*[1-9]\s*年以上|実務経験必須|経験者のみ|経験者必須|経験必須|経験\s*[1-3]\s*年以上)/.test(
      `${expReq} ${ngAndReq}`
    )
  ) {
    reqBarriers.push('経験必須（未経験層が対象外）');
  }
  if (natRestriction.hasRestriction && natRestriction.barrierTextJa) {
    reqBarriers.push(natRestriction.barrierTextJa);
  }
  const ageCapM = ngAndReq.match(/(?:〜?\s*(2[5-9]|3[0-5])\s*歳(?:まで|未満|以下)|年齢制限)/);
  if (ageCapM) {
    reqBarriers.push(ageCapM[0].includes('歳') ? `年齢制限（${ageCapM[0]}）` : '年齢制限あり');
  }

  let reqStatus: KyujinMetricStatus = 'pass';
  let reqNoteJa = 'N4/JFT/N3・未経験層を含む幅広い母数・国籍に適合';
  let hasHighReqsBottleneck = false;
  if (
    reqBarriers.length >= 2 ||
    /\bN1\b|\bN2\b/.test(jlptReq) ||
    /経験者のみ|実務経験必須|経験者必須|経験必須/.test(`${expReq} ${ngAndReq}`) ||
    natRestriction.onlyNationalities.length > 0 ||
    natRestriction.excludedNationalities.length >= 2
  ) {
    reqStatus = 'fail';
    hasHighReqsBottleneck = true;
    reqNoteJa = reqBarriers.join(' / ');
  } else if (reqBarriers.length === 1) {
    reqStatus = 'warn';
    hasHighReqsBottleneck = true;
    reqNoteJa = reqBarriers[0];
  }

  // 5. Listing Quality & FB Promotion Status
  const areaClean = String(slot.area || '').trim();
  const overtimeClean = String(slot.overtimeHours || '').trim();
  const hasAreaDefect = !areaClean || /^(?:要確認|全国|未定|-+)$/.test(areaClean);
  const hasOvertimeDefect = !overtimeClean || /^(?:要確認|-+)$/.test(overtimeClean);
  const descAndJlpt = `${slot.minJlpt || ''} ${slot.jobDescription || ''}`;
  const hasConflictingJlpt =
    /\bN4\b/i.test(descAndJlpt) && /\bN2\s*以上/i.test(descAndJlpt);
  const isUnpostedFb =
    (!slot.fbPostCount || slot.fbPostCount <= 0) &&
    (!Array.isArray(slot.fbPostedDates) || slot.fbPostedDates.length === 0);

  const qualityIssues: string[] = [];
  if (hasAreaDefect) qualityIssues.push(`勤務地が「${areaClean || '未設定'}」`);
  if (hasOvertimeDefect) qualityIssues.push('残業時間未記載');
  if (hasConflictingJlpt) qualityIssues.push('N4とN2以上の重複記載');
  if (isUnpostedFb) qualityIssues.push('FB未投稿');

  let qualityStatus: KyujinMetricStatus = 'pass';
  let qualityNoteJa = '記載項目充実・FB集客実施済';
  let hasPoorListingBottleneck = false;
  if (qualityIssues.length >= 2 || hasAreaDefect || hasConflictingJlpt) {
    qualityStatus = 'fail';
    hasPoorListingBottleneck = true;
    qualityNoteJa = qualityIssues.join('・');
  } else if (qualityIssues.length === 1) {
    qualityStatus = 'warn';
    hasPoorListingBottleneck = true;
    qualityNoteJa = qualityIssues.join('・');
  }

  const metrics: KyujinBenchmarkMetric[] = [
    {
      key: 'salary',
      labelJa: '給与・手取り',
      labelVi: 'Lương/Thực nhận',
      actualText: salaryActual,
      benchmarkText: salaryBenchmark,
      status: salaryStatus,
      noteJa: salaryNoteJa,
    },
    {
      key: 'holidays',
      labelJa: '年間休日',
      labelVi: 'Ngày nghỉ/năm',
      actualText: holidayParsed.displayLabel,
      benchmarkText: '業界標準: 105〜120日/年',
      status: holidayStatus,
      noteJa: holidayNoteJa,
    },
    {
      key: 'housing',
      labelJa: '住居サポート',
      labelVi: 'Hỗ trợ nhà ở',
      actualText: rawHousing || '未記載・提供無',
      benchmarkText: '転職者の約70%が社宅/宿舎希望',
      status: housingStatus,
      noteJa: housingNoteJa,
    },
    {
      key: 'requirements',
      labelJa: '応募要件適合',
      labelVi: 'Điều kiện ứng tuyển',
      actualText: [
        jlptReq || '日本語不問',
        expReq || '未経験可',
        natRestriction.hasRestriction
          ? natRestriction.onlyNationalities.length > 0
            ? `国籍制限:${natRestriction.onlyNationalities.join('・')}のみ`
            : natRestriction.excludedNationalities.length > 0
            ? `国籍制限:${natRestriction.excludedNationalities.join('・')}NG`
            : '国籍制限あり'
          : '国籍不問',
      ]
        .filter(Boolean)
        .join(' · '),
      benchmarkText: '母数75〜80%: N4/JFT/N3・無資格・国籍不問',
      status: reqStatus,
      noteJa: reqNoteJa,
    },
    {
      key: 'quality',
      labelJa: '記載品質・集客',
      labelVi: 'Chất lượng tin & FB',
      actualText:
        qualityIssues.length === 0
          ? `FB投稿${slot.fbPostCount || slot.fbPostedDates?.length || 1}回`
          : qualityIssues.join(' / '),
      benchmarkText: '勤務地・残業明記＋FB集客',
      status: qualityStatus,
      noteJa: qualityNoteJa,
    },
  ];

  const bottlenecks: KyujinBottleneckKey[] = [];
  if (hasLowSalaryBottleneck) bottlenecks.push('low_salary');
  if (hasLowHolidaysBottleneck) bottlenecks.push('low_holidays');
  if (hasNoHousingBottleneck) bottlenecks.push('no_housing');
  if (hasHighReqsBottleneck) bottlenecks.push('high_reqs');
  if (hasPoorListingBottleneck) bottlenecks.push('poor_listing');

  // Score calculation
  let score = 100;
  let failCount = 0;
  metrics.forEach((m) => {
    if (m.status === 'fail') {
      score -= 21;
      failCount += 1;
    } else if (m.status === 'warn') {
      score -= 9;
    }
  });
  if (strongSalaryBonus) score += 4;
  if (strongHolidayBonus) score += 3;
  score = Math.max(10, Math.min(100, score));

  let rank: KyujinBenchmarkRank = 'B';
  let rankBadgeText = '⚖️ 採用力 B（市場標準）';
  if (score >= 86 && failCount === 0) {
    rank = 'S';
    rankBadgeText = '🔥 採用力 S（好条件・優先集客）';
  } else if (score >= 72 && failCount <= 1) {
    rank = 'A';
    rankBadgeText = '🔥 採用力 A（好条件・優先集客）';
  } else if (score >= 52 && failCount <= 2) {
    rank = 'B';
    rankBadgeText = '⚖️ 採用力 B（市場標準）';
  } else {
    rank = 'C';
    rankBadgeText = '⚠️ 採用力 C（採用難・条件改善推奨）';
  }

  return {
    rank,
    score,
    rankBadgeText,
    metrics,
    bottlenecks,
  };
}

export function aggregateKyujinBottlenecks(
  kyujins: KyujinCompany[]
): KyujinBottleneckSummary {
  const slotKeyMap: Record<KyujinBottleneckKey, Set<string>> = {
    low_salary: new Set<string>(),
    low_holidays: new Set<string>(),
    no_housing: new Set<string>(),
    high_reqs: new Set<string>(),
    poor_listing: new Set<string>(),
  };

  let totalOpenSlots = 0;

  (kyujins || []).forEach((comp) => {
    if (comp.recruitmentStatus === '募集終了') return;
    (comp.areaBreakdown || []).forEach((slot) => {
      if (slot.recruitmentStatus === '募集終了') return;
      totalOpenSlots += 1;
      const evalRes = evaluateKyujinMarketBenchmark(comp, slot);
      const compositeKey = `${comp.id}::${slot.slotId}`;
      evalRes.bottlenecks.forEach((bk) => {
        slotKeyMap[bk].add(compositeKey);
      });
    });
  });

  const keys: KyujinBottleneckKey[] = [
    'low_salary',
    'low_holidays',
    'no_housing',
    'high_reqs',
    'poor_listing',
  ];

  const items: KyujinBottleneckSummaryItem[] = keys
    .map((key) => {
      const count = slotKeyMap[key].size;
      const pct = totalOpenSlots > 0 ? Math.round((count / totalOpenSlots) * 100) : 0;
      return {
        key,
        labelJa: KYUJIN_BOTTLENECK_META[key].labelJa,
        labelVi: KYUJIN_BOTTLENECK_META[key].labelVi,
        count,
        pct,
      };
    })
    .sort((a, b) => b.count - a.count);

  return {
    totalOpenSlots,
    items,
    slotKeyMap,
  };
}

export function buildKyujinDiagnosisReport(
  comp: KyujinCompany,
  slot: KyujinSlot
): KyujinDiagnosisReport {
  const evaluation = evaluateKyujinMarketBenchmark(comp, slot);
  const compName = comp.companyName || '対象企業様';
  const areaLabel = slot.area || 'エリア未設定';
  const industryLabel = slot.industry || comp.industry || '特定技能';
  const slotTitle = `${industryLabel}（${areaLabel}${slot.facilityName ? ` · ${slot.facilityName}` : ''}）`;

  const issueLines: string[] = [];
  const proposalLines: string[] = [];

  evaluation.metrics.forEach((m) => {
    if (m.key === 'salary' && m.status !== 'pass') {
      issueLines.push(
        `・【給与水準のギャップ】現在の提示条件（${m.actualText}）は、転職希望者が比較検討する${m.benchmarkText}と比べて見劣りしており、書類応募・面接承諾の段階で他社求人へ流れる主因となっております（${m.noteJa}）。`
      );
      proposalLines.push(
        '・給与見直しのご提案：基本給または固定手当を月額＋1万〜2万円ほど引き上げ、手取り17.5万〜19.5万円水準（または賞与・処遇改善手当の明記）をご検討いただけますと応募数が大幅に増加します。'
      );
    }
    if (m.key === 'holidays' && m.status === 'fail') {
      issueLines.push(
        `・【年間休日のギャップ】年間休日（${m.actualText}）が基準の96日（業界標準105〜120日）を下回っており、長期定着やワークライフバランスを重視する候補者から敬遠されやすい状況です。`
      );
      proposalLines.push(
        '・休日条件改善のご提案：年間休日を96日〜105日以上へ引き上げるか、シフト調整による連休取得可・有給消化実績を求人票に明記いただくことをご提案いたします。'
      );
    } else if (m.key === 'holidays' && m.status === 'warn') {
      issueLines.push(
        `・【年間休日数の未確定】現在の記載（${m.actualText}）からは年間休日日数が判別できない状態のため、企業様へ正確な年間休日（96〜105日以上等）の確認が推奨されます。`
      );
      proposalLines.push(
        '・年間休日数の明記ご提案：「年間休日105日」「月8〜9日休み」等の具体的な日数を求人票へ明記することで求職者の安心感が高まります。'
      );
    }
    if (m.key === 'housing' && m.status !== 'pass') {
      issueLines.push(
        `・【住居サポート不足】現在「${m.actualText}」となっており、転職希望者の約70%が希望する「社宅・借上げ宿舎」がないため、遠方からの優秀な候補者が応募を見送るケースが多発しております。`
      );
      proposalLines.push(
        '・住居支援導入のご提案：借上げ社宅（自己負担3〜4万円台目安）または住宅手当（月1〜2万円）・引っ越し初期費用補助の追加をご検討いただくことで、全国からの母集団形成が可能になります。'
      );
    }
    if (m.key === 'requirements' && m.status !== 'pass') {
      const hasNatLimit = /国籍制限/.test(m.noteJa);
      issueLines.push(
        `・【応募要件による母集団縮小】${m.noteJa}となっており、現在の特定技能人材プールの応募対象が大幅に制限されております。`
      );
      proposalLines.push(
        hasNatLimit
          ? '・応募要件・国籍制限緩和のご提案：「多国籍受入可・国籍不問」への緩和（およびN4〜N3程度・職種未経験可への緩和）をご検討いただくことで、紹介母数を2〜4倍に拡大できます。'
          : '・応募要件緩和のご提案：日本語レベルを「N4〜N3程度（日常会話意欲重視）」へ緩和し、職種未経験可・多国籍受入可（国籍不問）で門戸を広げていただくことで、推薦可能人数を3〜4倍に拡大できます。'
      );
    }
    if (m.key === 'quality' && m.status !== 'pass') {
      issueLines.push(
        `・【求人票記載・集客面の課題】${m.noteJa}のため、候補者へ正確な勤務イメージを伝えきれていない状態です。`
      );
      proposalLines.push(
        '・記載情報補足のご提案：詳細な市区町村・最寄り駅、月平均残業時間、日本語要件の統一表記をご確認いただき、SNS（Facebook等）での優先募集・露出強化を実施いたします。'
      );
    }
  });

  if (issueLines.length === 0) {
    issueLines.push(
      '・現在の募集条件は市場相場（給与・年間休日・住居支援・応募要件）をバランス良く満たしており、競争力の高い魅力的な求人となっております。'
    );
    proposalLines.push(
      '・好条件ポイント（高水準の給与・休日・社宅サポート）を強調したSNS定期投稿を継続しつつ、面接日程の迅速化（書類受領後3日以内の面接実施）を図ることで更なる早期決定が見込めます。'
    );
  }

  const section1ReasonReportJa = [
    `【1. 市場比較に基づく採用難の理由レポート】`,
    `対象企業：${compName}`,
    `対象求人：${slotTitle} ／ 採用力判定：${evaluation.rank}ランク（${evaluation.score}点）`,
    '',
    ...issueLines,
  ].join('\n');

  const section2ProposalReportJa = [
    `【2. 条件緩和・改善のご提案（営業交渉・企業提示用）】`,
    ...proposalLines,
  ].join('\n');

  const fullCopyText = `${section1ReasonReportJa}\n\n${section2ProposalReportJa}`;

  return {
    rank: evaluation.rank,
    companyName: compName,
    slotTitle,
    section1ReasonReportJa,
    section2ProposalReportJa,
    fullCopyText,
  };
}

function getIndustryTrendGrowthNote(industry: string): string {
  const ind = String(industry || '');
  if (/外食/.test(ind)) {
    return '外食特定技能試験の合格者増・飲食業の人手不足背景により、関東・関西を中心に求職者の応募意欲が非常に高い成長分野です。';
  }
  if (/飲食料品|食品/.test(ind)) {
    return '食品製造分野は国内の技能実習修了生・留学生からの転籍希望が多く、未経験可・寮付き求人の反響が特に大きい分野です。';
  }
  if (/介護/.test(ind)) {
    return '介護分野は初任者研修修了者や実習満了者の転職需要が安定して高く、夜勤手当や賞与・住宅支援の明確な求人に集客が集中しています。';
  }
  if (/宿泊/.test(ind)) {
    return 'インバウンド回復に伴う宿泊需要の拡大により、N3〜N2層や語学力を活かしたい求職者からの問い合わせが急増中です。';
  }
  if (/自動車運送|ドライバー|物流/.test(ind)) {
    return '外免切替・特定技能自動車運送業の制度開始を受け、ドライバー志望の求職者が新規流入している注目成長分野です。';
  }
  if (/ビルクリーニング/.test(ind)) {
    return '都市部を中心にN4〜N3層の安定就業希望が多く、日勤中心で応募しやすい環境を求める求職者が増加しています。';
  }
  if (/建設/.test(ind)) {
    return '技能実習満了後の待遇改善を目的とした建設分野へのキャリアチェンジ・転職相談が堅調に推移しています。';
  }
  return '該当分野の特定技能試験合格者および転籍希望の相談者数が増加しており、新規受け入れ企業の開拓ニーズが高まっています。';
}

export function buildShortageEigyoRequestMessage(params: {
  gapItem: SupplyDemandGapItem;
  periodCandidates: Candidate[];
  periodRangeLabel?: string;
  prevMonthCount?: number;
  currentMonthCount?: number;
  fbPersonalSharePct?: number;
  mode?: 'standard' | 'short';
}): string {
  const {
    gapItem,
    periodCandidates,
    periodRangeLabel = '対象期間',
    mode = 'standard',
  } = params;

  const industry = gapItem.industry;
  const demandCount = gapItem.candidateDemand;
  const openSlots = gapItem.openKyujinSlots;
  const shortageGap = Math.max(gapItem.gap, demandCount - openSlots, 0);

  // Compute FB個人 share & MoM growth from matching candidates if not supplied
  const matchedCands = (periodCandidates || []).filter((c) => {
    const ind = String(c.desiredIndustry || '').trim();
    return ind && (ind === industry || ind.includes(industry) || industry.includes(ind));
  });
  const basePool = matchedCands.length > 0 ? matchedCands : periodCandidates || [];
  const fbPersonalCount = basePool.filter((c) => c.channel === 'personal').length;
  const computedFbPct =
    params.fbPersonalSharePct ??
    (basePool.length > 0 ? Math.round((fbPersonalCount / basePool.length) * 100) : 0);

  const areaCounts = new Map<string, number>();
  basePool.forEach((c) => {
    const areas = String(c.desiredArea || '')
      .split(/[・、,\/／]+/)
      .map((a) => a.trim())
      .filter((a) => a && a !== '要確認');
    areas.forEach((a) => areaCounts.set(a, (areaCounts.get(a) || 0) + 1));
  });
  const topAreas = Array.from(areaCounts.entries())
    .sort((a, b) => b[1] - a[1])
    .slice(0, 3)
    .map(([a]) => a)
    .join('・');

  const momStr =
    typeof params.prevMonthCount === 'number' && typeof params.currentMonthCount === 'number'
      ? `（前月 ${params.prevMonthCount}名 → 当月 ${params.currentMonthCount}名）`
      : '';

  if (mode === 'short') {
    return [
      `【求人開拓ご協力依頼｜${industry}】`,
      `・${periodRangeLabel}の求職者需要：${demandCount}名${momStr}（うちFB個人経由 ${computedFbPct}%）`,
      `・現在の募集中枠：${openSlots}枠（⚠️ 約${shortageGap}名分の求人不足）`,
      `・特に「${topAreas || '関東・関西エリア'} / 寮・社宅あり / 月給21万円〜（手取り17.5万〜）」の新規開拓をお願いいたします！`,
    ].join('\n');
  }

  return [
    '営業部ご担当者様',
    '',
    'お疲れ様です。SNS集客・CAチームです。',
    `現在【${industry}】分野において求職者からの問い合わせが急増しており、既存求人が大幅に不足しているため、新規求人の開拓・ご共有をお願いいたします。`,
    '',
    `■ データ実績（${periodRangeLabel}）`,
    `・求職者問い合わせ／希望者数：${demandCount}名${momStr}`,
    `・集客チャネル内訳：個人Facebook経由 ${computedFbPct}%（ダイレクト獲得の意欲高い層が中心）`,
    `・現在の募集中求人枠：${openSlots}枠（⚠️ 需給ギャップ：${shortageGap}枠不足）`,
    ...(topAreas ? [`・希望の多い勤務エリア：${topAreas}`] : []),
    '',
    `■ 市場動向・開拓おすすめポイント`,
    `・${getIndustryTrendGrowthNote(industry)}`,
    '・早期決定しやすいターゲット条件：月給21万円以上（手取り17.5万〜）／社宅・住宅手当あり／N4〜N3・未経験可',
    '',
    'すでに履歴書作成・面談済みの即推薦可能な候補者も多数待機しておりますので、該当企業様の新規開拓・条件追加がございましたらぜひご共有ください。よろしくお願いいたします！',
  ].join('\n');
}

export interface KyujinEvaluatedItem {
  company: KyujinCompany;
  slot: KyujinSlot;
  evaluation: KyujinSlotBenchmarkResult;
  jobCodeTag: string;
  issueSummaryJa: string;
}

export interface KyujinRankSummary {
  totalOpenSlots: number;
  avgScore: number;
  rankCounts: Record<KyujinBenchmarkRank, number>;
  rankPcts: Record<KyujinBenchmarkRank, number>;
  priorityItems: KyujinEvaluatedItem[];
  cRankItems: KyujinEvaluatedItem[];
}

export interface KyujinAggregateReportResult {
  titleJa: string;
  subtitleJa: string;
  targetCount: number;
  avgScore: number;
  avgRank: KyujinBenchmarkRank;
  reportTextJa: string;
  nippoSummaryTextJa: string;
}

function formatKyujinJobCodeTag(slot: KyujinSlot): string {
  const clean = String(slot.jobCode || '')
    .replace(/^#+/, '')
    .trim();
  if (clean) return `#${clean}`;
  const tail = String(slot.slotId || '').slice(-4).trim();
  return tail ? `#${tail}` : '#案件';
}

function scoreToBenchmarkRank(score: number): KyujinBenchmarkRank {
  if (score >= 86) return 'S';
  if (score >= 72) return 'A';
  if (score >= 52) return 'B';
  return 'C';
}

function summarizeSlotIssuesJa(evaluation: KyujinSlotBenchmarkResult): string {
  const nonPass = evaluation.metrics.filter((m) => m.status !== 'pass');
  if (nonPass.length === 0) {
    return '市場相場水準を満たす好条件（SNS露出強化推奨）';
  }
  return nonPass
    .map((m) => {
      if (m.key === 'salary') return `給与相場割れ(${m.actualText})`;
      if (m.key === 'holidays') {
        return m.status === 'fail' ? `休日不足(${m.actualText})` : `年間休日未確認`;
      }
      if (m.key === 'housing') return '社宅・住居支援なし';
      if (m.key === 'requirements') return `要件厳格(${m.noteJa})`;
      return `記載不備/FB未投稿(${m.noteJa})`;
    })
    .join('／');
}

function buildSection2ProposalsFromBottlenecks(
  bottleneckCounts: Record<KyujinBottleneckKey, number>
): string[] {
  const lines: string[] = [];
  if (bottleneckCounts.low_salary > 0) {
    lines.push(
      `・【給与・手取り水準の見直し（該当 ${bottleneckCounts.low_salary}件）】基本給または固定手当を月額＋1万〜2万円ほど引き上げ、月給21〜23万円以上・手取り17.5万〜19.5万円水準をご提示いただけますと書類応募数・内定承諾率が大きく改善いたします。`
    );
  }
  if (bottleneckCounts.low_holidays > 0) {
    lines.push(
      `・【年間休日数の改善（該当 ${bottleneckCounts.low_holidays}件）】年間休日を最低96日〜業界標準の105日以上へ引き上げるか、シフト調整による連休取得可・有給取得実績の明記をご検討ください。`
    );
  }
  if (bottleneckCounts.no_housing > 0) {
    lines.push(
      `・【社宅・住居サポートの追加（該当 ${bottleneckCounts.no_housing}件）】転職希望者の約70%が寮・社宅を希望しております。借上げ社宅（自己負担3〜4万円台目安）または住宅手当（月1〜2万円）の新設をご相談いただけますと全国からの推薦が可能になります。`
    );
  }
  if (bottleneckCounts.high_reqs > 0) {
    lines.push(
      `・【応募要件・国籍制限の緩和（該当 ${bottleneckCounts.high_reqs}件）】「多国籍受入可・国籍不問」への制限緩和および「N4〜N3程度・職種未経験可」への要件見直しをご検討いただくことで、紹介母数を3〜4倍に拡大できます。`
    );
  }
  if (bottleneckCounts.poor_listing > 0) {
    lines.push(
      `・【求人票の記載補足・FB集客強化（該当 ${bottleneckCounts.poor_listing}件）】「勤務地＝全国」や残業時間未記入・JLPT表記揺れを企業様へ確認のうえ詳細化し、Facebook求人投稿を定期実施して露出を強化いたします。`
    );
  }
  if (lines.length === 0) {
    lines.push(
      '・現在の募集条件は市場相場を概ね満たしております。高待遇ポイント（給与・休日・住宅支援）を訴求したSNS定期投稿と、書類提出後3日以内の迅速な面接設定により早期決定を狙えます。'
    );
  }
  return lines;
}

export function aggregateKyujinRankSummary(kyujins: KyujinCompany[]): KyujinRankSummary {
  const rankCounts: Record<KyujinBenchmarkRank, number> = { S: 0, A: 0, B: 0, C: 0 };
  const evaluatedOpen: KyujinEvaluatedItem[] = [];
  let scoreSum = 0;

  (kyujins || []).forEach((company) => {
    if (company.recruitmentStatus === '募集終了') return;
    (company.areaBreakdown || []).forEach((slot) => {
      if (slot.recruitmentStatus === '募集終了') return;
      const evaluation = evaluateKyujinMarketBenchmark(company, slot);
      rankCounts[evaluation.rank] += 1;
      scoreSum += evaluation.score;
      evaluatedOpen.push({
        company,
        slot,
        evaluation,
        jobCodeTag: formatKyujinJobCodeTag(slot),
        issueSummaryJa: summarizeSlotIssuesJa(evaluation),
      });
    });
  });

  const totalOpenSlots = evaluatedOpen.length;
  const avgScore = totalOpenSlots > 0 ? Math.round(scoreSum / totalOpenSlots) : 0;
  const rankPcts: Record<KyujinBenchmarkRank, number> = {
    S: totalOpenSlots > 0 ? Math.round((rankCounts.S / totalOpenSlots) * 100) : 0,
    A: totalOpenSlots > 0 ? Math.round((rankCounts.A / totalOpenSlots) * 100) : 0,
    B: totalOpenSlots > 0 ? Math.round((rankCounts.B / totalOpenSlots) * 100) : 0,
    C: totalOpenSlots > 0 ? Math.round((rankCounts.C / totalOpenSlots) * 100) : 0,
  };

  const sortedByUrgency = [...evaluatedOpen].sort((a, b) => {
    if (a.evaluation.score !== b.evaluation.score) {
      return a.evaluation.score - b.evaluation.score;
    }
    return b.evaluation.bottlenecks.length - a.evaluation.bottlenecks.length;
  });

  const cRankItems = sortedByUrgency.filter((it) => it.evaluation.rank === 'C');
  const priorityItems = sortedByUrgency.filter(
    (it) =>
      it.evaluation.rank === 'C' ||
      it.evaluation.bottlenecks.includes('poor_listing') ||
      it.evaluation.bottlenecks.length >= 2
  );

  return {
    totalOpenSlots,
    avgScore,
    rankCounts,
    rankPcts,
    priorityItems,
    cRankItems,
  };
}

export function buildCompanyKyujinAggregateReport(
  comp: KyujinCompany
): KyujinAggregateReportResult {
  const compName = String(comp.companyName || '対象企業様').trim();
  const openSlots = (comp.areaBreakdown || []).filter(
    (sl) => sl.recruitmentStatus !== '募集終了'
  );
  const targetSlots = openSlots.length > 0 ? openSlots : comp.areaBreakdown || [];
  const usingOpenOnly = openSlots.length > 0;

  const evaluated = targetSlots.map((slot) => {
    const evaluation = evaluateKyujinMarketBenchmark(comp, slot);
    return {
      company: comp,
      slot,
      evaluation,
      jobCodeTag: formatKyujinJobCodeTag(slot),
      issueSummaryJa: summarizeSlotIssuesJa(evaluation),
    };
  });

  const targetCount = evaluated.length;
  const avgScore =
    targetCount > 0
      ? Math.round(evaluated.reduce((sum, it) => sum + it.evaluation.score, 0) / targetCount)
      : 0;
  const avgRank = scoreToBenchmarkRank(avgScore);

  const rankCounts: Record<KyujinBenchmarkRank, number> = { S: 0, A: 0, B: 0, C: 0 };
  const bottleneckCounts: Record<KyujinBottleneckKey, number> = {
    low_salary: 0,
    low_holidays: 0,
    no_housing: 0,
    high_reqs: 0,
    poor_listing: 0,
  };

  evaluated.forEach((it) => {
    rankCounts[it.evaluation.rank] += 1;
    it.evaluation.bottlenecks.forEach((bk) => {
      bottleneckCounts[bk] += 1;
    });
  });

  const slotLines = evaluated
    .sort((a, b) => a.evaluation.score - b.evaluation.score)
    .map((it) => {
      const ind = it.slot.industry || comp.industry || '特定技能';
      const area = it.slot.area || 'エリア要確認';
      const facility = it.slot.facilityName ? `（${it.slot.facilityName}）` : '';
      return `・${it.jobCodeTag} [${it.evaluation.rank}ランク/${it.evaluation.score}点] ${ind} · ${area}${facility}\n　課題：${it.issueSummaryJa}`;
    });

  const proposalLines = buildSection2ProposalsFromBottlenecks(bottleneckCounts);
  const rankBreakdownText = `S:${rankCounts.S}件 / A:${rankCounts.A}件 / B:${rankCounts.B}件 / C:${rankCounts.C}件`;

  const reportTextJa = [
    `【企業別 採用力診断・条件改善ご提案レポート】`,
    `対象企業：${compName}`,
    `集計対象：${usingOpenOnly ? '募集中案件' : '登録案件'} ${targetCount}件 ／ 平均採用力スコア：${avgScore}点（${avgRank}ランク相当 · ${rankBreakdownText}）`,
    '',
    `① 現状分析（市場相場との比較）`,
    ...slotLines,
    '',
    `② 採用率向上に向けた条件改善のご提案（営業確認・企業提出用）`,
    ...proposalLines,
  ].join('\n');

  const topWeaknessNames = Object.entries(bottleneckCounts)
    .filter(([, cnt]) => cnt > 0)
    .sort((a, b) => b[1] - a[1])
    .map(([k, cnt]) => `${KYUJIN_BOTTLENECK_META[k as KyujinBottleneckKey].labelJa}(${cnt}件)`)
    .join('、');

  const nippoSummaryTextJa = `・【求人条件分析】${compName}（対象${targetCount}件・平均${avgScore}点/${avgRank}ランク）：${topWeaknessNames || '市場標準水準'}`;

  return {
    titleJa: `📊 企業別改善レポート｜${compName}`,
    subtitleJa: `${usingOpenOnly ? '募集中' : '全枠'} ${targetCount}件 · 平均スコア ${avgScore}点（${avgRank}ランク · ${rankBreakdownText}）`,
    targetCount,
    avgScore,
    avgRank,
    reportTextJa,
    nippoSummaryTextJa,
  };
}

export function buildBatchKyujinAggregateReport(
  items: Array<{ company: KyujinCompany; slot: KyujinSlot }>,
  contextLabelJa = '選択・絞り込み中求人'
): KyujinAggregateReportResult {
  const evaluated: KyujinEvaluatedItem[] = items.map(({ company, slot }) => {
    const evaluation = evaluateKyujinMarketBenchmark(company, slot);
    return {
      company,
      slot,
      evaluation,
      jobCodeTag: formatKyujinJobCodeTag(slot),
      issueSummaryJa: summarizeSlotIssuesJa(evaluation),
    };
  });

  const targetCount = evaluated.length;
  const avgScore =
    targetCount > 0
      ? Math.round(evaluated.reduce((sum, it) => sum + it.evaluation.score, 0) / targetCount)
      : 0;
  const avgRank = scoreToBenchmarkRank(avgScore);

  const rankCounts: Record<KyujinBenchmarkRank, number> = { S: 0, A: 0, B: 0, C: 0 };
  const bottleneckCounts: Record<KyujinBottleneckKey, number> = {
    low_salary: 0,
    low_holidays: 0,
    no_housing: 0,
    high_reqs: 0,
    poor_listing: 0,
  };

  evaluated.forEach((it) => {
    rankCounts[it.evaluation.rank] += 1;
    it.evaluation.bottlenecks.forEach((bk) => {
      bottleneckCounts[bk] += 1;
    });
  });

  const slotLines = [...evaluated]
    .sort((a, b) => a.evaluation.score - b.evaluation.score)
    .map((it) => {
      const compName = it.company.companyName || '対象企業';
      const ind = it.slot.industry || it.company.industry || '特定技能';
      const area = it.slot.area || 'エリア要確認';
      return `・${compName}（${it.jobCodeTag}）[${it.evaluation.rank}ランク/${it.evaluation.score}点] ${ind} · ${area}\n　弱点：${it.issueSummaryJa}`;
    });

  const proposalLines = buildSection2ProposalsFromBottlenecks(bottleneckCounts);
  const rankBreakdownText = `S:${rankCounts.S}件 / A:${rankCounts.A}件 / B:${rankCounts.B}件 / C:${rankCounts.C}件`;
  const companyCount = new Set(evaluated.map((it) => it.company.id || it.company.companyName)).size;

  const bottleneckStatLine =
    (Object.keys(bottleneckCounts) as KyujinBottleneckKey[])
      .filter((k) => bottleneckCounts[k] > 0)
      .sort((a, b) => bottleneckCounts[b] - bottleneckCounts[a])
      .map((k) => `${KYUJIN_BOTTLENECK_META[k].labelJa}: ${bottleneckCounts[k]}件`)
      .join(' ／ ') || '大きな阻害要因なし';

  const reportTextJa = [
    `【求人ボトルネック一括診断・条件改善ご提案レポート（${contextLabelJa}）】`,
    `対象件数：${companyCount}社・${targetCount}案件 ／ 平均採用力スコア：${avgScore}点（${avgRank}ランク相当 · ${rankBreakdownText}）`,
    `主な採用難要因集計：${bottleneckStatLine}`,
    '',
    `① 現状分析（市場相場との比較・案件別リスト）`,
    ...(slotLines.length > 0 ? slotLines : ['・該当求人がありません。']),
    '',
    `② 採用率向上に向けた条件改善のご提案（営業共有・企業交渉用）`,
    ...proposalLines,
  ].join('\n');

  const topCodes = evaluated
    .slice(0, 5)
    .map((it) => `${it.company.companyName}${it.jobCodeTag}`)
    .join('、');

  const nippoSummaryTextJa = `・【要条件改善求人（${contextLabelJa} ${targetCount}件・平均${avgScore}点）】${bottleneckStatLine}${topCodes ? `（例：${topCodes}）` : ''}`;

  return {
    titleJa: `📝 一括条件改善レポート（${contextLabelJa}）`,
    subtitleJa: `${companyCount}社 · ${targetCount}案件 · 平均スコア ${avgScore}点（${avgRank}ランク）`,
    targetCount,
    avgScore,
    avgRank,
    reportTextJa,
    nippoSummaryTextJa,
  };
}

export interface IndustryGroupedEigyoItem {
  industry: string;
  demandCount: number;
  activePoolCount: number;
  openSlots: number;
  matchedExactCount: number;
  excludedByN2Count: number;
  excludedByNatCount: number;
  relaxedMatchCount: number;
  avgScore: number;
  bottleneckCounts: Record<KyujinBottleneckKey, number>;
  bottleneckSummaryJa: string;
  copyTextJa: string;
}

export interface IndustryGroupedEigyoReportResult {
  periodRangeLabel: string;
  industries: IndustryGroupedEigyoItem[];
  fullCopyTextJa: string;
}

const EIGYO_CLOSED_CANDIDATE_STATUS_RX =
  /^(?:入社済み|入社済み（他部署引継ぎ完了）|他社決定|辞退|辞退（連絡途絶）|連絡途絶（対応終了）|見送り（面談前）|面談後・提案不可|不合格|お見送り)$/;

export function buildIndustryGroupedEigyoProposalReport(params: {
  candidates: Candidate[];
  kyujins: KyujinCompany[];
  trends: CandidateTrendsAnalysis;
  periodRangeLabel: string;
}): IndustryGroupedEigyoReportResult {
  const { candidates, kyujins, trends, periodRangeLabel } = params;

  const openSlotsByInd = new Map<string, Array<{ company: KyujinCompany; slot: KyujinSlot }>>();
  (kyujins || []).forEach((comp) => {
    if (comp.recruitmentStatus === '募集終了') return;
    (comp.areaBreakdown || []).forEach((sl) => {
      if (sl.recruitmentStatus === '募集終了') return;
      const rawInd = String(sl.industry || comp.industry || '').trim();
      const canonList = canonicalizeReportIndustry(rawInd);
      const ind = canonList[0] || rawInd || 'その他';
      const arr = openSlotsByInd.get(ind) || [];
      arr.push({ company: comp, slot: sl });
      openSlotsByInd.set(ind, arr);
    });
  });

  const demandByInd = new Map<string, number>();
  (trends.supplyDemandGaps || []).forEach((g) => {
    const ind = canonicalizeReportIndustry(g.industry)[0] || g.industry;
    demandByInd.set(ind, (demandByInd.get(ind) || 0) + g.candidateDemand);
  });

  const candsByInd = new Map<string, Candidate[]>();
  const activeCandsByInd = new Map<string, Candidate[]>();
  (candidates || []).forEach((c) => {
    const inds = canonicalizeReportIndustry(c.desiredIndustry || '');
    const isClosed = EIGYO_CLOSED_CANDIDATE_STATUS_RX.test(String(c.progressStatus || '').trim());
    inds.forEach((ind) => {
      const list = candsByInd.get(ind) || [];
      list.push(c);
      candsByInd.set(ind, list);
      if (!isClosed) {
        const actList = activeCandsByInd.get(ind) || [];
        actList.push(c);
        activeCandsByInd.set(ind, actList);
      }
    });
  });

  const allIndustries = Array.from(
    new Set([
      ...Array.from(openSlotsByInd.keys()),
      ...Array.from(demandByInd.keys()),
      ...Array.from(candsByInd.keys()),
    ])
  ).filter((ind) => ind && ind !== 'その他' && ind !== '未設定');

  const items: IndustryGroupedEigyoItem[] = allIndustries.map((industry) => {
    const indSlotPairs = openSlotsByInd.get(industry) || [];
    const activePool = activeCandsByInd.get(industry) || [];
    const demandCount = Math.max(
      demandByInd.get(industry) || 0,
      (candsByInd.get(industry) || []).length
    );

    const bottleneckCounts: Record<KyujinBottleneckKey, number> = {
      low_salary: 0,
      low_holidays: 0,
      no_housing: 0,
      high_reqs: 0,
      poor_listing: 0,
    };
    const evaluatedSlots = indSlotPairs.map(({ company, slot }) => {
      const evaluation = evaluateKyujinMarketBenchmark(company, slot);
      evaluation.bottlenecks.forEach((b) => {
        bottleneckCounts[b] += 1;
      });
      return {
        company,
        slot,
        evaluation,
        jobCodeTag: formatKyujinJobCodeTag(slot),
        issueSummaryJa: summarizeSlotIssuesJa(evaluation),
      };
    });
    const avgScore =
      evaluatedSlots.length > 0
        ? Math.round(
            evaluatedSlots.reduce((s, x) => s + x.evaluation.score, 0) / evaluatedSlots.length
          )
        : 0;

    // Build company groups for exact, N2-relaxed, Nat-relaxed, and fully relaxed matching
    const groupByComp = (
      transformSlot: (sl: KyujinSlot) => KyujinSlot,
      stripCompNat = false
    ): KyujinCompany[] => {
      const map = new Map<string, KyujinCompany>();
      indSlotPairs.forEach(({ company, slot }) => {
        const key = company.id || company.companyName;
        const base = map.get(key) || {
          ...company,
          ...(stripCompNat ? { targetNationalities: undefined, excludedNationalities: undefined } : {}),
          areaBreakdown: [],
        };
        base.areaBreakdown = [...(base.areaBreakdown || []), transformSlot(slot)];
        map.set(key, base);
      });
      return Array.from(map.values());
    };

    const exactComps = groupByComp((sl) => sl, false);
    const n2RelaxedComps = groupByComp(
      (sl) => ({
        ...sl,
        minJlpt: /^N[12]$/i.test(String(sl.minJlpt || '')) ? '不問' : sl.minJlpt,
      }),
      false
    );
    const natRelaxedComps = groupByComp(
      (sl) => ({
        ...sl,
        targetNationalities: undefined,
        excludedNationalities: undefined,
        jobDescription: '',
        experienceDetail: '',
        ngConditions: [],
      }),
      true
    );
    const fullRelaxedComps = groupByComp(
      (sl) => ({
        ...sl,
        minJlpt: /^N[12]$/i.test(String(sl.minJlpt || '')) ? '不問' : sl.minJlpt,
        targetNationalities: undefined,
        excludedNationalities: undefined,
        jobDescription: '',
        experienceDetail: '',
        ngConditions: [],
      }),
      true
    );

    const hasJlptScore = (cand: Candidate) => {
      const lv = String(cand.jlpt || '').toUpperCase();
      return lv === 'N1' ? 5 : lv === 'N2' ? 4 : lv === 'N3' ? 3 : lv === 'N4' ? 2 : lv === 'N5' ? 1 : 0;
    };
    const isMatchPassingJlpt = (cand: Candidate, matchSlot: KyujinSlot): boolean => {
      const req = String(matchSlot.minJlpt || '').toUpperCase();
      const reqRank = req === 'N1' ? 5 : req === 'N2' ? 4 : req === 'N3' ? 3 : req === 'N4' ? 2 : req === 'N5' ? 1 : 0;
      if (reqRank === 0) return true;
      const cRank = hasJlptScore(cand);
      if (cRank === 0) return true;
      return cRank >= reqRank;
    };

    let matchedExactCount = 0;
    let excludedByN2Count = 0;
    let excludedByNatCount = 0;
    let relaxedMatchCount = 0;

    if (indSlotPairs.length > 0 && activePool.length > 0) {
      for (const cand of activePool) {
        const exactRes = evaluateCandidateKyujinMatches(cand, exactComps, 'jp');
        const exactValid = exactRes.matches.some((m) => isMatchPassingJlpt(cand, m.slot));
        if (exactValid) {
          matchedExactCount += 1;
          relaxedMatchCount += 1;
          continue;
        }
        const n2Res = evaluateCandidateKyujinMatches(cand, n2RelaxedComps, 'jp');
        const n2Valid = n2Res.matches.some((m) => isMatchPassingJlpt(cand, m.slot));
        if (n2Valid) {
          excludedByN2Count += 1;
        }
        const natRes = evaluateCandidateKyujinMatches(cand, natRelaxedComps, 'jp');
        const natValid = natRes.matches.some((m) => isMatchPassingJlpt(cand, m.slot));
        if (natValid) {
          excludedByNatCount += 1;
        }
        const fullRes = evaluateCandidateKyujinMatches(cand, fullRelaxedComps, 'jp');
        const fullValid = fullRes.matches.some((m) => isMatchPassingJlpt(cand, m.slot));
        if (fullValid) {
          relaxedMatchCount += 1;
        }
      }
    }

    const bottleneckSummaryJa =
      (Object.keys(bottleneckCounts) as KyujinBottleneckKey[])
        .filter((k) => bottleneckCounts[k] > 0)
        .sort((a, b) => bottleneckCounts[b] - bottleneckCounts[a])
        .map((k) => `${KYUJIN_BOTTLENECK_META[k].labelJa} ${bottleneckCounts[k]}件`)
        .join(' ／ ') || '大きな条件ボトルネックなし';

    const topWeakSlots = [...evaluatedSlots]
      .filter((it) => it.evaluation.bottlenecks.length > 0)
      .sort((a, b) => a.evaluation.score - b.evaluation.score)
      .slice(0, 3)
      .map(
        (it) =>
          `  ・${it.company.companyName || '対象企業'}${it.jobCodeTag}（${it.slot.area || '地域要確認'}・${it.evaluation.rank}ランク/${it.evaluation.score}点）：${it.issueSummaryJa}`
      );

    const actionLines: string[] = [];
    if (indSlotPairs.length === 0 && demandCount > 0) {
      actionLines.push(
        `  → 現在募集中求人が0枠のため、対象候補者（稼働中${activePool.length}名）向けに新規求人の緊急開拓をお願いいたします。`
      );
    } else if (demandCount > indSlotPairs.length * 2) {
      actionLines.push(
        `  → 候補者需要（${demandCount}名）に対して募集枠（${indSlotPairs.length}枠）が不足しているため、新規企業開拓・追加枠の確認をお願いいたします。`
      );
    }
    if (excludedByN2Count > 0 || excludedByNatCount > 0) {
      actionLines.push(
        `  → 日本語N2条件・国籍制限を緩和いただいた場合、紹介可能母数が実数 ${matchedExactCount}名 → ${relaxedMatchCount}名へ拡大します。`
      );
    }
    if (bottleneckCounts.no_housing > 0) {
      actionLines.push(
        `  → 社宅・住宅支援なしの案件が${bottleneckCounts.no_housing}件ございます（借上げ社宅・住宅手当のご相談で全国紹介が可能になります）。`
      );
    }
    if (actionLines.length === 0) {
      actionLines.push(
        `  → 現行求人のSNS訴求を継続しつつ、書類提出後3日以内の迅速な面接設定で決定率を高めます。`
      );
    }

    const lines = [
      `【${industry}】`,
      `・求職者需要：${demandCount}名（うち稼働中・検討可能 ${activePool.length}名） ／ 募集中求人：${indSlotPairs.length}枠${indSlotPairs.length > 0 ? `（平均採用力 ${avgScore}点）` : ''}`,
      indSlotPairs.length > 0
        ? `・現行条件での実マッチ候補者：実数 ${matchedExactCount}名${
            relaxedMatchCount > matchedExactCount
              ? `（条件緩和時：${matchedExactCount}名 → ${relaxedMatchCount}名／N2除外 ${excludedByN2Count}名・国籍除外 ${excludedByNatCount}名）`
              : ''
          }`
        : `・現行条件での実マッチ候補者：0名（求人枠なし）`,
      ...(indSlotPairs.length > 0 ? [`・主な採用ボトルネック：${bottleneckSummaryJa}`] : []),
      ...(topWeakSlots.length > 0 ? [`・要確認/改善対象案件：`, ...topWeakSlots] : []),
      `・営業部へのご提案：`,
      ...actionLines,
    ];

    // Touch normalizeCanonicalNationality import cleanly if unused locally
    void normalizeCanonicalNationality;

    return {
      industry,
      demandCount,
      activePoolCount: activePool.length,
      openSlots: indSlotPairs.length,
      matchedExactCount,
      excludedByN2Count,
      excludedByNatCount,
      relaxedMatchCount,
      avgScore,
      bottleneckCounts,
      bottleneckSummaryJa,
      copyTextJa: lines.join('\n'),
    };
  });

  items.sort((a, b) => {
    const scoreA = a.demandCount + a.openSlots * 2;
    const scoreB = b.demandCount + b.openSlots * 2;
    return scoreB - scoreA;
  });

  const lifecycleStats = evaluateFreeJinzaiLifecycleAnalytics(candidates, kyujins);
  const lifecycleCopyBlock =
    lifecycleStats.totalEverFreeCount > 0
      ? buildFreeJinzaiLifecycleCopyText(lifecycleStats)
      : '';

  const fullCopyTextJa = [
    `【業種別 求職者マッチング＆求人開拓・条件改善レポート（${periodRangeLabel}）】`,
    `※ 登録求職者 ${candidates.length}名の実データと現在募集中求人の直接照合結果`,
    ...(lifecycleCopyBlock ? ['', lifecycleCopyBlock] : []),
    '',
    ...items.map((it) => it.copyTextJa),
  ].join('\n\n');

  return {
    periodRangeLabel,
    industries: items,
    fullCopyTextJa,
  };
}

export type KyujinDuplicateBadgeType = 'exact_duplicate' | 'different_site';

export interface KyujinDuplicateSlotMeta {
  slotKey: string;
  badgeType: KyujinDuplicateBadgeType;
  groupIndex: number;
  exactGroupSize: number;
  isSecondaryDuplicate: boolean;
  hasExactDuplicateInGroup: boolean;
  exactKey: string;
  baseConditionKey: string;
}

export interface KyujinDuplicateAnalysisResult {
  metaBySlotKey: Map<string, KyujinDuplicateSlotMeta>;
  duplicateSlotCount: number;
  duplicateGroupCount: number;
  differentSiteSlotCount: number;
  extraDuplicateSlotIds: string[];
}

function normalizeCompanyKeyForDuplicate(rawName = ''): string {
  const cleaned = normalizeKyujinCompanyName(String(rawName || ''))
    .replace(/^(?:株式会社|有限会社|合同会社|医療法人|社会福祉法人|（株）|\(株\))\s*/g, '')
    .replace(/\s*(?:株式会社|有限会社|合同会社|（株）|\(株\))$/g, '')
    .replace(/[\s　・,、.。()（）\[\]【】\-‐―]+/g, '')
    .toLowerCase();
  return cleaned || String(rawName || '').trim().toLowerCase();
}

function normalizeAreaForDuplicate(raw = ''): string {
  let s = normalizeJapaneseNumberText(String(raw || ''))
    .replace(/^(?:日本国内|勤務地[:：]?|エリア[:：]?)/g, '')
    .replace(/[\s　・,、()（）\[\]【】]+/g, '')
    .toLowerCase();
  if (s === '東京') s = '東京都';
  else if (s === '大阪') s = '大阪府';
  else if (s === '京都') s = '京都府';
  else if (
    /^(?:青森|岩手|宮城|秋田|山形|福島|茨城|栃木|群馬|埼玉|千葉|神奈川|新潟|富山|石川|福井|山梨|長野|岐阜|静岡|愛知|三重|滋賀|兵庫|奈良|和歌山|鳥取|島根|岡山|広島|山口|徳島|香川|愛媛|高知|福岡|佐賀|長崎|熊本|大分|宮崎|鹿児島|沖縄)$/.test(
      s
    )
  ) {
    s = `${s}県`;
  }
  return s;
}

function normalizeFacilityForDuplicate(raw = ''): string {
  return normalizeJapaneseNumberText(String(raw || ''))
    .replace(/[\s　・,、()（）\[\]【】\-‐―_]+/g, '')
    .toLowerCase();
}

function buildPayKeyForDuplicate(slot: KyujinSlot): string {
  const rawSalary = String(slot.salary || '').trim();
  const rawHourly = String(slot.hourlyWage || '').trim();
  const parsedMonthly = rawSalary
    ? extractKyujinSalaryInfo(rawSalary, { assumeBareNumberIsSalary: true })
    : null;
  const parsedHourly = rawHourly
    ? extractKyujinSalaryInfo(rawHourly, { assumeBareNumberIsSalary: true })
    : null;

  const monthlyPart =
    parsedMonthly && parsedMonthly.numericAmount
      ? `${parsedMonthly.salaryType}:${parsedMonthly.numericAmount}`
      : normalizeJapaneseNumberText(rawSalary).replace(/[\s　,、円]/g, '').toLowerCase();
  const hourlyPart =
    parsedHourly && parsedHourly.numericAmount
      ? `${parsedHourly.salaryType}:${parsedHourly.numericAmount}`
      : normalizeJapaneseNumberText(rawHourly).replace(/[\s　,、円]/g, '').toLowerCase();

  if (monthlyPart && hourlyPart && monthlyPart !== hourlyPart) {
    return `${monthlyPart}|${hourlyPart}`;
  }
  return monthlyPart || hourlyPart || 'pay_unset';
}

function buildHolidaysKeyForDuplicate(slot: KyujinSlot): string {
  const raw = String(slot.holidays || '').trim();
  if (!raw || /^(?:要確認|未定|未設定|なし|-+)$/.test(raw)) return 'hol_unset';
  const parsed = parseAnnualHolidaysCount(raw, '');
  if (parsed.annualDays !== null) {
    return `days:${parsed.annualDays}`;
  }
  return normalizeJapaneseNumberText(raw)
    .replace(/[\s　・,、()（）\[\]【】]+/g, '')
    .toLowerCase();
}

export function analyzeKyujinDuplicates(
  companies: KyujinCompany[]
): KyujinDuplicateAnalysisResult {
  const baseGroups = new Map<
    string,
    Array<{ comp: KyujinCompany; slot: KyujinSlot; slotKey: string; exactKey: string }>
  >();

  for (const comp of companies || []) {
    const companyKey = normalizeCompanyKeyForDuplicate(comp.companyName) || comp.id;
    for (const slot of comp.areaBreakdown || []) {
      const industryKey =
        normalizeJapaneseNumberText(String(slot.industry || comp.industry || ''))
          .replace(/[\s　・／\/()（）]+/g, '')
          .toLowerCase() || 'ind_unset';
      const payKey = buildPayKeyForDuplicate(slot);
      const holidaysKey = buildHolidaysKeyForDuplicate(slot);
      const areaNorm = normalizeAreaForDuplicate(slot.area || '');
      const facilityNorm = normalizeFacilityForDuplicate(slot.facilityName || '');
      const locationKey = `${areaNorm}::${facilityNorm}`;

      const baseConditionKey = `${companyKey}::${industryKey}::${payKey}::${holidaysKey}`;
      const exactKey = `${baseConditionKey}::${locationKey}`;
      const slotKey = `${comp.id}::${slot.slotId}`;

      const arr = baseGroups.get(baseConditionKey) || [];
      arr.push({ comp, slot, slotKey, exactKey });
      baseGroups.set(baseConditionKey, arr);
    }
  }

  const metaBySlotKey = new Map<string, KyujinDuplicateSlotMeta>();
  const extraDuplicateSlotIds: string[] = [];
  let duplicateSlotCount = 0;
  let duplicateGroupCount = 0;
  let differentSiteSlotCount = 0;
  let visualGroupCounter = 0;

  // Process groups that contain exact duplicates first so group numbers stay clean
  const multiGroups = Array.from(baseGroups.entries())
    .filter(([, items]) => items.length >= 2)
    .sort((a, b) => {
      const hasExact = (list: typeof a[1]) => {
        const counts = new Map<string, number>();
        list.forEach((it) => counts.set(it.exactKey, (counts.get(it.exactKey) || 0) + 1));
        return Array.from(counts.values()).some((cnt) => cnt >= 2);
      };
      return (hasExact(b[1]) ? 1 : 0) - (hasExact(a[1]) ? 1 : 0);
    });

  for (const [baseConditionKey, items] of multiGroups) {
    const exactBuckets = new Map<string, typeof items>();
    for (const item of items) {
      const b = exactBuckets.get(item.exactKey) || [];
      b.push(item);
      exactBuckets.set(item.exactKey, b);
    }

    const hasAnyExactInBase = Array.from(exactBuckets.values()).some((b) => b.length >= 2);
    const hasDifferentSitesInBase = exactBuckets.size >= 2;
    if (!hasAnyExactInBase && !hasDifferentSitesInBase) continue;

    visualGroupCounter += 1;
    const groupIdx = visualGroupCounter;

    for (const [exactKey, bucket] of exactBuckets.entries()) {
      if (bucket.length >= 2) {
        duplicateGroupCount += 1;
        bucket.forEach((item, idx) => {
          duplicateSlotCount += 1;
          const isSecondary = idx > 0;
          if (isSecondary) {
            extraDuplicateSlotIds.push(item.slot.slotId);
          }
          metaBySlotKey.set(item.slotKey, {
            slotKey: item.slotKey,
            badgeType: 'exact_duplicate',
            groupIndex: groupIdx,
            exactGroupSize: bucket.length,
            isSecondaryDuplicate: isSecondary,
            hasExactDuplicateInGroup: true,
            exactKey,
            baseConditionKey,
          });
        });
      } else {
        const item = bucket[0];
        differentSiteSlotCount += 1;
        metaBySlotKey.set(item.slotKey, {
          slotKey: item.slotKey,
          badgeType: 'different_site',
          groupIndex: groupIdx,
          exactGroupSize: 1,
          isSecondaryDuplicate: false,
          hasExactDuplicateInGroup: hasAnyExactInBase,
          exactKey,
          baseConditionKey,
        });
      }
    }
  }

  return {
    metaBySlotKey,
    duplicateSlotCount,
    duplicateGroupCount,
    differentSiteSlotCount,
    extraDuplicateSlotIds,
  };
}



