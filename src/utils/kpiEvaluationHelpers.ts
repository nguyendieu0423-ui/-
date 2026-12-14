import {
  PROPOSED_FAILED_STATUSES,
  PROPOSED_IN_PROGRESS_STATUSES,
  PROPOSED_JITAI_STATUSES,
  PROPOSED_NAITEI_STATUSES,
} from '../data/seedData';
import type {
  Candidate,
  KpiEvaluationSettings,
  KpiMonthlyTargetMap,
  WeeklyFollowupRecord,
} from '../types/crm';
import { getJstTodayYmd, normalizeFlexibleDateToYmd } from './resignationHelpers';
import { computeWeeklyFollowupScheduleStatus } from './weeklyFollowupHelpers';

export const KPI_PERIOD_TARGET_NAITEI = 430;
export const KPI_PERIOD_TARGET_POINTS = 150;

export const DEFAULT_KPI_SETTINGS: KpiEvaluationSettings = {
  personalPoints: 2.0,
  referralPoints: 1.5,
  companySnsPtPoints: 1.0,
  periodTargetPoints: KPI_PERIOD_TARGET_POINTS,
  periodTargetNaitei: KPI_PERIOD_TARGET_NAITEI,
};

export function sanitizeKpiEvaluationSettings(
  raw?: Partial<KpiEvaluationSettings> | null
): KpiEvaluationSettings {
  const cleanWeight = (val: unknown, fallback: number): number => {
    const num = Number(val);
    if (!Number.isFinite(num) || num < 0) return fallback;
    return Math.min(50, Math.round(num * 100) / 100);
  };
  const cleanTarget = (val: unknown, fallback: number, allowDecimal: boolean): number => {
    const num = Number(val);
    if (!Number.isFinite(num) || num <= 0) return fallback;
    return allowDecimal
      ? Math.min(10000, Math.round(num * 10) / 10)
      : Math.min(10000, Math.round(num));
  };
  return {
    personalPoints: cleanWeight(raw?.personalPoints, DEFAULT_KPI_SETTINGS.personalPoints),
    referralPoints: cleanWeight(raw?.referralPoints, DEFAULT_KPI_SETTINGS.referralPoints),
    companySnsPtPoints: cleanWeight(
      raw?.companySnsPtPoints,
      DEFAULT_KPI_SETTINGS.companySnsPtPoints
    ),
    periodTargetPoints: cleanTarget(
      raw?.periodTargetPoints,
      DEFAULT_KPI_SETTINGS.periodTargetPoints,
      true
    ),
    periodTargetNaitei: cleanTarget(
      raw?.periodTargetNaitei,
      DEFAULT_KPI_SETTINGS.periodTargetNaitei,
      false
    ),
  };
}

export function formatKpiPts(val: number): string {
  const rounded = Math.round(val * 100) / 100;
  if (Math.abs(rounded * 10 - Math.round(rounded * 10)) < 1e-6) {
    return rounded.toFixed(1);
  }
  return String(rounded);
}

export function getChannelWeightPoints(
  group: KpiChannelGroup,
  settings: KpiEvaluationSettings = DEFAULT_KPI_SETTINGS
): number {
  if (group === 'personal') return settings.personalPoints;
  if (group === 'referral') return settings.referralPoints;
  return settings.companySnsPtPoints;
}

export type KpiChannelGroup = 'personal' | 'referral' | 'company_sns_pt';

export const KPI_CHANNEL_WEIGHTS: Record<
  KpiChannelGroup,
  {
    key: KpiChannelGroup;
    pointsPerPerson: number;
    labelJa: string;
    labelVi: string;
    detailJa: string;
    detailVi: string;
  }
> = {
  personal: {
    key: 'personal',
    pointsPerPerson: 2.0,
    labelJa: '個人FB',
    labelVi: 'FB cá nhân (個人FB)',
    detailJa: 'FB個人ルート（2.0pt/名）',
    detailVi: 'Kênh FB cá nhân (2.0 pt / người)',
  },
  referral: {
    key: 'referral',
    pointsPerPerson: 1.5,
    labelJa: 'リファーラル',
    labelVi: 'Giới thiệu trực tiếp (リファーラル)',
    detailJa: '直接紹介・リファーラル（1.5pt/名）',
    detailVi: 'Giới thiệu trực tiếp / Khác (1.5 pt / người)',
  },
  company_sns_pt: {
    key: 'company_sns_pt',
    pointsPerPerson: 1.0,
    labelJa: '会社SNS・PT',
    labelVi: 'SNS công ty · PT · Trường tiếng',
    detailJa: '会社FB・LINE・PT提携・日本語学校（1.0pt/名）',
    detailVi: 'FB Cty / LINE / PT / Trường tiếng (1.0 pt / người)',
  },
};

export const DEFAULT_KPI_MONTHLY_TARGETS: KpiMonthlyTargetMap = {
  '2026-11': 10,
  '2026-12': 10,
};

export const KPI_NAITEI_ACCEPTED_STATUSES = [
  '内定承諾',
  '入社手続き中',
  '入社済み',
  '入社済み（他部署引継ぎ完了）',
];

export function getDefaultTargetForMonth(ym: string): number {
  if (DEFAULT_KPI_MONTHLY_TARGETS[ym] !== undefined) {
    return DEFAULT_KPI_MONTHLY_TARGETS[ym];
  }
  const monthPart = ym.slice(5, 7);
  if (monthPart === '11' || monthPart === '12') return 10;
  return 10;
}

export function resolveMonthTargetPoints(
  ym: string,
  customTargets: KpiMonthlyTargetMap
): number {
  const custom = customTargets?.[ym];
  if (typeof custom === 'number' && Number.isFinite(custom) && custom >= 0) {
    return Math.round(custom * 10) / 10;
  }
  return getDefaultTargetForMonth(ym);
}

export function getKpiChannelGroup(candidate: Candidate): KpiChannelGroup {
  const ch = String(candidate.channel || '').trim().toLowerCase();
  if (ch === 'personal') return 'personal';
  if (ch === 'other' || ch === 'referral') return 'referral';
  return 'company_sns_pt';
}

export function getKpiPointsForCandidate(
  candidate: Candidate,
  settings: KpiEvaluationSettings = DEFAULT_KPI_SETTINGS
): number {
  const group = getKpiChannelGroup(candidate);
  return getChannelWeightPoints(group, settings);
}

export function resolveCandidateNaiteiAcceptedDate(
  candidate: Candidate,
  fallbackTodayYmd = getJstTodayYmd()
): {
  ymd: string;
  ym: string;
  source: 'explicit' | 'memo' | 'inferred';
} {
  const explicit = normalizeFlexibleDateToYmd(candidate.naiteiAcceptedDate);
  if (explicit) {
    return { ymd: explicit, ym: explicit.slice(0, 7), source: 'explicit' };
  }

  const combinedText = `${candidate.memo || ''}\n${candidate.negotiationLog || ''}`;
  const memoMatch = combinedText.match(/\[(\d{4}-\d{2}-\d{2})\s*(?:内定承諾|入社手続き中|入社済み(?:（他部署引継ぎ完了）)?)\]/);
  if (memoMatch) {
    const memoYmd = normalizeFlexibleDateToYmd(memoMatch[1]);
    if (memoYmd) {
      return { ymd: memoYmd, ym: memoYmd.slice(0, 7), source: 'memo' };
    }
  }

  const inferredCandidates = [
    candidate.proposalDate,
    candidate.lastContactDate,
    candidate.expectedJoinDate,
    candidate.updatedAt ? candidate.updatedAt.slice(0, 10) : '',
  ];
  for (const raw of inferredCandidates) {
    const ymd = normalizeFlexibleDateToYmd(raw);
    if (ymd) {
      return { ymd, ym: ymd.slice(0, 7), source: 'inferred' };
    }
  }

  return {
    ymd: fallbackTodayYmd,
    ym: fallbackTodayYmd.slice(0, 7),
    source: 'inferred',
  };
}

export interface KpiCandidateEntry {
  candidate: Candidate;
  channelGroup: KpiChannelGroup;
  points: number;
  acceptedDateYmd: string;
  acceptedDateSource: 'explicit' | 'memo' | 'inferred';
}

export interface KpiSimulatorCombo {
  personalCount: number;
  referralCount: number;
  companySnsCount: number;
  totalHeadcount: number;
  totalPoints: number;
  labelJa: string;
  labelVi: string;
}

export function buildKpiSimulatorOptions(
  remainingPoints: number,
  rawSettings: KpiEvaluationSettings = DEFAULT_KPI_SETTINGS
): {
  remainingPoints: number;
  onlyPersonal: number;
  onlyReferral: number;
  onlyCompanySns: number;
  recommendedCombos: KpiSimulatorCombo[];
} {
  const settings = sanitizeKpiEvaluationSettings(rawSettings);
  const wP = settings.personalPoints;
  const wR = settings.referralPoints;
  const wS = settings.companySnsPtPoints;
  const gap = Math.max(0, Math.round(remainingPoints * 10) / 10);
  if (gap <= 0) {
    return {
      remainingPoints: 0,
      onlyPersonal: 0,
      onlyReferral: 0,
      onlyCompanySns: 0,
      recommendedCombos: [],
    };
  }

  const onlyPersonal = wP > 0 ? Math.ceil(gap / wP) : 0;
  const onlyReferral = wR > 0 ? Math.ceil(gap / wR) : 0;
  const onlyCompanySns = wS > 0 ? Math.ceil(gap / wS) : 0;

  const combos: KpiSimulatorCombo[] = [];
  const maxP = Math.min(onlyPersonal, 40);
  const maxR = Math.min(onlyReferral, 40);
  const overshootLimit = Math.max(1.5, wP, wR, wS);

  for (let p = 0; p <= maxP; p += 1) {
    for (let r = 0; r <= maxR; r += 1) {
      const ptsFromPR = p * wP + r * wR;
      const left = Math.max(0, Math.round((gap - ptsFromPR) * 100) / 100);
      if (left > 0 && wS <= 0) continue;
      const s = left > 0 && wS > 0 ? Math.ceil(left / wS) : 0;
      const totalPts = Math.round((ptsFromPR + s * wS) * 10) / 10;
      const totalHeadcount = p + r + s;
      // Keep lean solutions without excessive over-shoot
      if (totalPts >= gap && totalPts - gap <= overshootLimit && totalHeadcount > 0) {
        const partsJa: string[] = [];
        const partsVi: string[] = [];
        if (p > 0) {
          partsJa.push(`個人FB ${p}名`);
          partsVi.push(`${p} 個人FB (${formatKpiPts(wP)}pt)`);
        }
        if (r > 0) {
          partsJa.push(`リファーラル ${r}名`);
          partsVi.push(`${r} リファーラル (${formatKpiPts(wR)}pt)`);
        }
        if (s > 0) {
          partsJa.push(`会社SNS・PT ${s}名`);
          partsVi.push(`${s} 会社SNS・PT (${formatKpiPts(wS)}pt)`);
        }
        combos.push({
          personalCount: p,
          referralCount: r,
          companySnsCount: s,
          totalHeadcount,
          totalPoints: totalPts,
          labelJa: `${partsJa.join(' + ')}（計${totalHeadcount}名 = ${totalPts}pt）`,
          labelVi: `${partsVi.join(' + ')} (Tổng ${totalHeadcount} người = ${totalPts}pt)`,
        });
      }
    }
  }

  combos.sort((a, b) => {
    if (a.totalHeadcount !== b.totalHeadcount) {
      return a.totalHeadcount - b.totalHeadcount;
    }
    const overA = a.totalPoints - gap;
    const overB = b.totalPoints - gap;
    if (overA !== overB) return overA - overB;
    return b.personalCount - a.personalCount;
  });

  // Deduplicate & keep up to 4 diverse practical mixes (including mixed channel suggestions)
  const mixedFirst = combos.filter(
    (c) =>
      [c.personalCount > 0, c.referralCount > 0, c.companySnsCount > 0].filter(Boolean).length >= 2
  );
  const singleOrMinimal = combos.filter((c) => !mixedFirst.includes(c));
  const selected = [...mixedFirst.slice(0, 3), ...singleOrMinimal.slice(0, 2)].slice(0, 4);

  return {
    remainingPoints: gap,
    onlyPersonal,
    onlyReferral,
    onlyCompanySns,
    recommendedCombos: selected,
  };
}

export interface FunnelStepStat {
  key: 'consultation' | 'mendan' | 'proposed' | 'naitei_accepted' | 'dropped';
  labelJa: string;
  labelVi: string;
  count: number;
  conversionRateFromPrevPct: number | null;
}

export interface RetentionWarningItem {
  id: string;
  fullName: string;
  companyName: string;
  reasonJa: string;
  reasonVi: string;
  source: 'weekly_followup' | 'joined_under_6m' | 'naitei_pending';
  targetTab: 'weekly_followup' | 'proposed';
}

export interface MonthlyKpiEvaluationReport {
  monthYm: string;
  monthTarget: number;
  settings: KpiEvaluationSettings;
  achievedPoints: number;
  achievedCount: number;
  completionPct: number;
  periodTotalPoints: number;
  periodTotalCount: number;
  periodPointsPct: number;
  periodHeadcountPct: number;
  monthContributionToPeriodPct: number;
  channelBreakdown: Record<
    KpiChannelGroup,
    {
      count: number;
      points: number;
      shareOfPointsPct: number;
    }
  >;
  monthEntries: KpiCandidateEntry[];
  pendingOfferEntries: Candidate[];
  simulator: ReturnType<typeof buildKpiSimulatorOptions>;
  funnelSteps: FunnelStepStat[];
  dropRatePct: number;
  retentionWarnings: RetentionWarningItem[];
  goodPointsJa: string[];
  goodPointsVi: string[];
  improvementPointsJa: string[];
  improvementPointsVi: string[];
}

function diffDaysBetweenYmds(fromYmd: string, toYmd: string): number {
  const m1 = fromYmd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const m2 = toYmd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m1 || !m2) return 0;
  const d1 = Date.UTC(Number(m1[1]), Number(m1[2]) - 1, Number(m1[3]));
  const d2 = Date.UTC(Number(m2[1]), Number(m2[2]) - 1, Number(m2[3]));
  return Math.round((d2 - d1) / 86400000);
}

export function evaluateMonthlyKpi(params: {
  candidates: Candidate[];
  weeklyFollowups: WeeklyFollowupRecord[];
  monthYm: string;
  customTargets: KpiMonthlyTargetMap;
  kpiSettings?: Partial<KpiEvaluationSettings>;
  todayYmd?: string;
}): MonthlyKpiEvaluationReport {
  const {
    candidates,
    weeklyFollowups,
    monthYm,
    customTargets,
    kpiSettings,
    todayYmd = getJstTodayYmd(),
  } = params;

  const settings = sanitizeKpiEvaluationSettings(kpiSettings);
  const monthTarget = resolveMonthTargetPoints(monthYm, customTargets);

  const allAcceptedEntries: KpiCandidateEntry[] = [];
  const pendingOfferEntries: Candidate[] = [];

  for (const c of candidates) {
    const st = String(c.progressStatus || '').trim();
    if (st === '内定') {
      pendingOfferEntries.push(c);
      continue;
    }
    if (!KPI_NAITEI_ACCEPTED_STATUSES.includes(st)) continue;
    const channelGroup = getKpiChannelGroup(c);
    const points = getChannelWeightPoints(channelGroup, settings);
    const dateInfo = resolveCandidateNaiteiAcceptedDate(c, todayYmd);
    allAcceptedEntries.push({
      candidate: c,
      channelGroup,
      points,
      acceptedDateYmd: dateInfo.ymd,
      acceptedDateSource: dateInfo.source,
    });
  }

  const periodTotalCount = allAcceptedEntries.length;
  const periodTotalPoints =
    Math.round(allAcceptedEntries.reduce((acc, e) => acc + e.points, 0) * 10) / 10;

  const monthEntries = allAcceptedEntries
    .filter((e) => e.acceptedDateYmd.slice(0, 7) === monthYm)
    .sort((a, b) => b.acceptedDateYmd.localeCompare(a.acceptedDateYmd));

  const achievedCount = monthEntries.length;
  const achievedPoints =
    Math.round(monthEntries.reduce((acc, e) => acc + e.points, 0) * 10) / 10;

  const completionPct =
    monthTarget > 0 ? Math.round((achievedPoints / monthTarget) * 100) : achievedPoints > 0 ? 100 : 0;

  const periodPointsPct =
    settings.periodTargetPoints > 0
      ? Math.round((periodTotalPoints / settings.periodTargetPoints) * 1000) / 10
      : 0;
  const periodHeadcountPct =
    settings.periodTargetNaitei > 0
      ? Math.round((periodTotalCount / settings.periodTargetNaitei) * 1000) / 10
      : 0;
  const monthContributionToPeriodPct =
    settings.periodTargetPoints > 0
      ? Math.round((achievedPoints / settings.periodTargetPoints) * 1000) / 10
      : 0;

  const channelBreakdown: MonthlyKpiEvaluationReport['channelBreakdown'] = {
    personal: { count: 0, points: 0, shareOfPointsPct: 0 },
    referral: { count: 0, points: 0, shareOfPointsPct: 0 },
    company_sns_pt: { count: 0, points: 0, shareOfPointsPct: 0 },
  };

  for (const e of monthEntries) {
    channelBreakdown[e.channelGroup].count += 1;
    channelBreakdown[e.channelGroup].points =
      Math.round((channelBreakdown[e.channelGroup].points + e.points) * 10) / 10;
  }
  if (achievedPoints > 0) {
    (['personal', 'referral', 'company_sns_pt'] as KpiChannelGroup[]).forEach((g) => {
      channelBreakdown[g].shareOfPointsPct = Math.round(
        (channelBreakdown[g].points / achievedPoints) * 100
      );
    });
  }

  const simulator = buildKpiSimulatorOptions(Math.max(0, monthTarget - achievedPoints), settings);

  // Funnel breakdown across entire candidate pool: 相談 → 面談予定/済 → 推薦済み → 内定応諾
  let consultationCount = 0;
  let mendanCount = 0;
  let proposedCount = 0;
  let droppedCount = 0;

  for (const c of candidates) {
    const st = String(c.progressStatus || '').trim();
    if (PROPOSED_JITAI_STATUSES.includes(st) || PROPOSED_FAILED_STATUSES.includes(st)) {
      droppedCount += 1;
      continue;
    }
    if (KPI_NAITEI_ACCEPTED_STATUSES.includes(st)) {
      continue; // counted in periodTotalCount
    }
    if (
      st === '内定' ||
      PROPOSED_IN_PROGRESS_STATUSES.includes(st) ||
      Boolean(c.proposedCompany && c.proposedCompany.trim())
    ) {
      proposedCount += 1;
    } else if (['面談調整中', '面談済み', '履歴書作成中'].includes(st)) {
      mendanCount += 1;
    } else {
      consultationCount += 1;
    }
  }

  const totalPool = candidates.length || 1;
  const reachedMendanOrBeyond = mendanCount + proposedCount + periodTotalCount;
  const reachedProposedOrBeyond = proposedCount + periodTotalCount;

  const funnelSteps: FunnelStepStat[] = [
    {
      key: 'consultation',
      labelJa: '相談受付・登録全体',
      labelVi: 'Tiếp nhận tư vấn (Tổng nguồn)',
      count: candidates.length,
      conversionRateFromPrevPct: 100,
    },
    {
      key: 'mendan',
      labelJa: '面談予定・実施済み以上',
      labelVi: 'Lên lịch / Đã Mendan trở lên',
      count: reachedMendanOrBeyond,
      conversionRateFromPrevPct: Math.round((reachedMendanOrBeyond / totalPool) * 100),
    },
    {
      key: 'proposed',
      labelJa: '企業推薦済み・選考中以上',
      labelVi: 'Đã tiến cử công ty trở lên',
      count: reachedProposedOrBeyond,
      conversionRateFromPrevPct:
        reachedMendanOrBeyond > 0
          ? Math.round((reachedProposedOrBeyond / reachedMendanOrBeyond) * 100)
          : 0,
    },
    {
      key: 'naitei_accepted',
      labelJa: '内定応諾・入社決定',
      labelVi: 'Đã đồng ý Naitei (内定応諾)',
      count: periodTotalCount,
      conversionRateFromPrevPct:
        reachedProposedOrBeyond > 0
          ? Math.round((periodTotalCount / reachedProposedOrBeyond) * 100)
          : 0,
    },
    {
      key: 'dropped',
      labelJa: '途中辞退・連絡不通・不合格',
      labelVi: 'Rớt / Từ chối / Mất liên lạc',
      count: droppedCount,
      conversionRateFromPrevPct: Math.round((droppedCount / totalPool) * 100),
    },
  ];

  const dropRatePct = Math.round((droppedCount / totalPool) * 100);

  // Retention Warnings (入社6ヶ月未満の要フォロー者 + Naitei pending + Weekly Followup high-attention)
  const retentionWarnings: RetentionWarningItem[] = [];
  const seenWarningNames = new Set<string>();

  for (const wf of weeklyFollowups) {
    if (
      wf.reactionStatus === 'resigning_excluded' ||
      wf.reactionStatus === 'self_support_switched'
    ) {
      continue;
    }
    const sched = computeWeeklyFollowupScheduleStatus(wf, todayYmd);
    if (
      wf.reactionStatus === 'needs_interview' ||
      wf.reactionStatus === 'needs_followup' ||
      (sched.kind === 'not_contacted' && sched.overdueDays >= 3)
    ) {
      const key = wf.fullName.trim().toLowerCase();
      seenWarningNames.add(key);
      retentionWarnings.push({
        id: `ret_wf_${wf.id}`,
        fullName: wf.fullName,
        companyName: wf.companyName || wf.workplaceName || '-',
        reasonJa:
          wf.reactionStatus === 'needs_interview'
            ? `🔴 要面談（週次フォロー）${wf.memo ? `：${wf.memo}` : ''}`
            : wf.reactionStatus === 'needs_followup'
            ? `🟡 要フォロー（週次フォロー）${wf.memo ? `：${wf.memo}` : ''}`
            : `⏰ 週次フォロー ${sched.overdueDays}日超過（未連絡）`,
        reasonVi:
          wf.reactionStatus === 'needs_interview'
            ? `🔴 Cần gặp mặt khẩn (Follow tuần)${wf.memo ? `: ${wf.memo}` : ''}`
            : wf.reactionStatus === 'needs_followup'
            ? `🟡 Cần theo dõi sát (Follow tuần)${wf.memo ? `: ${wf.memo}` : ''}`
            : `⏰ Quá hạn hỏi thăm ${sched.overdueDays} ngày (nguy cơ nghỉ sớm)`,
        source: 'weekly_followup',
        targetTab: 'weekly_followup',
      });
    }
  }

  for (const c of candidates) {
    const st = String(c.progressStatus || '').trim();
    const key = c.name.trim().toLowerCase();
    if (seenWarningNames.has(key)) continue;

    if (st === '内定') {
      retentionWarnings.push({
        id: `ret_offer_${c.id}`,
        fullName: c.name,
        companyName: c.naiteiCompany || c.proposedCompany || '-',
        reasonJa: '⏳ 内定提示中・未応諾（承諾前の丁寧フォローで辞退防止）',
        reasonVi: '⏳ Đã có Naitei nhưng chưa chốt đồng ý (cần chăm kỹ tránh hủy kèo)',
        source: 'naitei_pending',
        targetTab: 'proposed',
      });
      continue;
    }

    if (KPI_NAITEI_ACCEPTED_STATUSES.includes(st) && c.expectedJoinDate) {
      const joinYmd = normalizeFlexibleDateToYmd(c.expectedJoinDate);
      if (joinYmd) {
        const daysSinceJoin = diffDaysBetweenYmds(joinYmd, todayYmd);
        if (daysSinceJoin >= 0 && daysSinceJoin <= 180) {
          retentionWarnings.push({
            id: `ret_6m_${c.id}`,
            fullName: c.name,
            companyName: c.naiteiCompany || c.proposedCompany || '-',
            reasonJa: `🛡️ 入社${daysSinceJoin}日目（6ヶ月未満・定着フォロー対象）`,
            reasonVi: `🛡️ Mới vào làm ${daysSinceJoin} ngày (< 6 tháng — cần theo dõi giữ chân)`,
            source: 'joined_under_6m',
            targetTab: 'proposed',
          });
        }
      }
    }
  }

  // Generate 2-Part Auto Evaluation: ✅ OKな点 & 🔧 改善ポイント
  const goodPointsJa: string[] = [];
  const goodPointsVi: string[] = [];
  const improvementPointsJa: string[] = [];
  const improvementPointsVi: string[] = [];

  if (completionPct >= 100) {
    goodPointsJa.push(
      `月間目標 ${monthTarget}pt に対して ${achievedPoints}pt（達成率 ${completionPct}%）を達成し、今期目標${settings.periodTargetPoints}ptへ ${monthContributionToPeriodPct}% 貢献しています。`
    );
    goodPointsVi.push(
      `Đã vượt/đạt chỉ tiêu tháng (${achievedPoints}/${monthTarget}pt — ${completionPct}%), đóng góp ${monthContributionToPeriodPct}% vào mục tiêu tổng kỳ ${settings.periodTargetPoints}pt.`
    );
  } else if (completionPct >= 70) {
    goodPointsJa.push(
      `月間進捗は ${achievedPoints}/${monthTarget}pt（${completionPct}%）と順調に推移中（残り ${simulator.remainingPoints}pt）。`
    );
    goodPointsVi.push(
      `Tiến độ tháng đang khả quan ở mức ${achievedPoints}/${monthTarget}pt (${completionPct}%), chỉ còn thiếu ${simulator.remainingPoints}pt.`
    );
  } else if (achievedCount > 0) {
    goodPointsJa.push(
      `${monthYm} はこれまでに ${achievedCount}名（${achievedPoints}pt）の内定応諾を獲得しています。`
    );
    goodPointsVi.push(
      `Tháng ${monthYm} đã chốt được ${achievedCount} ứng viên đồng ý Naitei (${achievedPoints}pt).`
    );
  } else {
    goodPointsJa.push(
      `現在、企業推薦済み・選考中プールに ${proposedCount}名、内定回答待ち ${pendingOfferEntries.length}名 の見込み案件が控えています。`
    );
    goodPointsVi.push(
      `Hiện có ${proposedCount} ứng viên đang trong vòng tiến cử/phỏng vấn và ${pendingOfferEntries.length} bạn đang chờ xác nhận đồng ý Naitei.`
    );
  }

  const highValuePoints =
    channelBreakdown.personal.points + channelBreakdown.referral.points;
  const highValuePct =
    achievedPoints > 0 ? Math.round((highValuePoints / achievedPoints) * 100) : 0;
  const pWeightStr = formatKpiPts(settings.personalPoints);
  const rWeightStr = formatKpiPts(settings.referralPoints);
  const sWeightStr = formatKpiPts(settings.companySnsPtPoints);

  if (highValuePoints > 0) {
    goodPointsJa.push(
      `高得点チャネル（個人FB ${pWeightStr}pt: ${channelBreakdown.personal.count}名 / リファーラル ${rWeightStr}pt: ${channelBreakdown.referral.count}名）で計 ${highValuePoints}pt（月間獲得ポイントの ${highValuePct}%）を効率よく獲得できています。`
    );
    goodPointsVi.push(
      `Khai thác tốt kênh điểm cao: 個人FB (${pWeightStr}pt: ${channelBreakdown.personal.count} người) & リファーラル (${rWeightStr}pt: ${channelBreakdown.referral.count} người), đóng góp ${highValuePoints}pt (${highValuePct}% tổng điểm tháng).`
    );
  } else {
    const personalPipeline = candidates.filter(
      (c) =>
        c.channel === 'personal' &&
        !PROPOSED_JITAI_STATUSES.includes(c.progressStatus || '') &&
        !PROPOSED_FAILED_STATUSES.includes(c.progressStatus || '')
    ).length;
    goodPointsJa.push(
      `個人FB（${pWeightStr}pt）ルートに現在 ${personalPipeline}名の有効候補者がおり、今後の高効率ポイント源として活用可能です。`
    );
    goodPointsVi.push(
      `Nguồn FB cá nhân (hệ số ${pWeightStr}pt) đang có ${personalPipeline} ứng viên hoạt động, là đòn bẩy tốt để bứt tốc điểm KPI.`
    );
  }

  // Improvement suggestions
  if (simulator.remainingPoints > 0) {
    improvementPointsJa.push(
      `目標 ${monthTarget}pt 達成まであと ${simulator.remainingPoints}pt 不足しています。高単価の「個人FB（${pWeightStr}pt × ${simulator.onlyPersonal}名）」または「リファーラル（${rWeightStr}pt × ${simulator.onlyReferral}名）」を優先推薦すると最短で達成できます。`
    );
    improvementPointsVi.push(
      `Còn thiếu ${simulator.remainingPoints}pt để đạt KPI tháng ${monthTarget}pt. Nên ưu tiên chốt các bạn nguồn 個人FB (${pWeightStr}pt — cần ${simulator.onlyPersonal} người) hoặc リファーラル (${rWeightStr}pt — cần ${simulator.onlyReferral} người) để về đích nhanh nhất.`
    );
  }

  const consultToMendan = funnelSteps[1]?.conversionRateFromPrevPct ?? 0;
  const mendanToProposed = funnelSteps[2]?.conversionRateFromPrevPct ?? 0;
  const proposedToNaitei = funnelSteps[3]?.conversionRateFromPrevPct ?? 0;

  if (dropRatePct >= 15 || proposedToNaitei < 35 || mendanToProposed < 50) {
    improvementPointsJa.push(
      `歩留まり分析：相談→面談(${consultToMendan}%) → 推薦(${mendanToProposed}%) → 内定応諾(${proposedToNaitei}%)／途中辞退・不合格率 ${dropRatePct}%。推薦前の条件擦り合わせ（希望給与・寮条件・辞退リスク確認）を強化してください。`
    );
    improvementPointsVi.push(
      `Tỷ lệ chuyển đổi phễu: Tư vấn → Mendan (${consultToMendan}%) → Tiến cử (${mendanToProposed}%) → Naitei (${proposedToNaitei}%), tỷ lệ rớt/từ chối là ${dropRatePct}%. Cần siết chặt khâu lọc điều kiện lương/ký túc trước khi tiến cử để giảm rớt.`
    );
  } else {
    improvementPointsJa.push(
      `歩留まりは安定していますが（途中辞退率 ${dropRatePct}%）、内定回答待ち ${pendingOfferEntries.length}名の早期応諾確定が月間ポイント積み上げの鍵になります。`
    );
    improvementPointsVi.push(
      `Tỷ lệ phễu đang ổn định (tỷ lệ rớt ${dropRatePct}%), cần bám sát ${pendingOfferEntries.length} ứng viên đang giữ Naitei để chốt ngày đồng ý sớm trong tháng.`
    );
  }

  if (retentionWarnings.length > 0) {
    improvementPointsJa.push(
      `定着・辞退防止アラート：現在 ${retentionWarnings.length}名（週次フォロー要対応・入社6ヶ月未満・応諾待ち）を検知しています。早期離職・内定辞退はKPIポイント減につながるため優先対応してください。`
    );
    improvementPointsVi.push(
      `Cảnh báo giữ chân (${retentionWarnings.length} trường hợp cần theo dõi gấp trong 6 tháng đầu / chờ ký Naitei): cần nhắn hỏi thăm hoặc gọi điện sớm để tránh hủy Naitei hoặc nghỉ việc sớm làm hụt điểm KPI.`
    );
  }

  return {
    monthYm,
    monthTarget,
    settings,
    achievedPoints,
    achievedCount,
    completionPct,
    periodTotalPoints,
    periodTotalCount,
    periodPointsPct,
    periodHeadcountPct,
    monthContributionToPeriodPct,
    channelBreakdown,
    monthEntries,
    pendingOfferEntries,
    simulator,
    funnelSteps,
    dropRatePct,
    retentionWarnings,
    goodPointsJa,
    goodPointsVi,
    improvementPointsJa,
    improvementPointsVi,
  };
}

export function buildMonthlyKpiReportCopyText(
  report: MonthlyKpiEvaluationReport,
  lang: 'vi' | 'jp' = 'vi'
): string {
  const s = report.settings || DEFAULT_KPI_SETTINGS;
  const pWeight = formatKpiPts(s.personalPoints);
  const rWeight = formatKpiPts(s.referralPoints);
  const sWeight = formatKpiPts(s.companySnsPtPoints);

  const lines: string[] = [];
  if (lang === 'jp') {
    lines.push(`【月別KPI実績・パフォーマンス評価レポート (${report.monthYm})】`);
    lines.push(
      `■ 月間実績：${report.achievedPoints}pt / 目標 ${report.monthTarget}pt（達成率 ${report.completionPct}% · ${report.achievedCount}名）`
    );
    lines.push(
      `■ 通期進捗（${s.periodTargetPoints}pt / ${s.periodTargetNaitei}名目標）：累計 ${report.periodTotalPoints}pt (${report.periodPointsPct}%) · ${report.periodTotalCount}名 (${report.periodHeadcountPct}%) / 今月貢献 ${report.monthContributionToPeriodPct}%`
    );
    lines.push('');
    lines.push('■ チャネル別内訳');
    lines.push(
      `・個人FB (${pWeight}pt): ${report.channelBreakdown.personal.count}名 = ${report.channelBreakdown.personal.points}pt`
    );
    lines.push(
      `・リファーラル (${rWeight}pt): ${report.channelBreakdown.referral.count}名 = ${report.channelBreakdown.referral.points}pt`
    );
    lines.push(
      `・会社SNS・PT (${sWeight}pt): ${report.channelBreakdown.company_sns_pt.count}名 = ${report.channelBreakdown.company_sns_pt.points}pt`
    );
    if (report.simulator.remainingPoints > 0) {
      lines.push('');
      lines.push(`■ KPI達成シミュレーター（残り ${report.simulator.remainingPoints}pt）`);
      lines.push(
        `・個人FBのみ: +${report.simulator.onlyPersonal}名 / リファーラルのみ: +${report.simulator.onlyReferral}名 / 会社SNS・PTのみ: +${report.simulator.onlyCompanySns}名`
      );
      report.simulator.recommendedCombos.slice(0, 2).forEach((c) => {
        lines.push(`・おすすめ組合せ: ${c.labelJa}`);
      });
    }
    lines.push('');
    lines.push('■ ✅ OKな点');
    report.goodPointsJa.forEach((g) => lines.push(`・${g}`));
    lines.push('');
    lines.push('■ 🔧 改善ポイント');
    report.improvementPointsJa.forEach((im) => lines.push(`・${im}`));
  } else {
    lines.push(`【BÁO CÁO ĐÁNH GIÁ HIỆU SUẤT KPI THÁNG (${report.monthYm})】`);
    lines.push(
      `■ Kết quả tháng: ${report.achievedPoints}pt / Mục tiêu ${report.monthTarget}pt (Đạt ${report.completionPct}% · ${report.achievedCount} ứng viên)`
    );
    lines.push(
      `■ Lũy kế toàn kỳ (${s.periodTargetPoints}pt / ${s.periodTargetNaitei} người): ${report.periodTotalPoints}pt (${report.periodPointsPct}%) · ${report.periodTotalCount} người (${report.periodHeadcountPct}%) · Tháng này đóng góp ${report.monthContributionToPeriodPct}%`
    );
    lines.push('');
    lines.push('■ Điểm theo kênh nguồn');
    lines.push(
      `・個人FB (${pWeight}pt): ${report.channelBreakdown.personal.count} người = ${report.channelBreakdown.personal.points}pt`
    );
    lines.push(
      `・リファーラル (${rWeight}pt): ${report.channelBreakdown.referral.count} người = ${report.channelBreakdown.referral.points}pt`
    );
    lines.push(
      `・会社SNS・PT (${sWeight}pt): ${report.channelBreakdown.company_sns_pt.count} người = ${report.channelBreakdown.company_sns_pt.points}pt`
    );
    if (report.simulator.remainingPoints > 0) {
      lines.push('');
      lines.push(`■ Mô phỏng đạt KPI (Còn thiếu ${report.simulator.remainingPoints}pt)`);
      lines.push(
        `・Chỉ 個人FB: +${report.simulator.onlyPersonal} bạn / Chỉ リファーラル: +${report.simulator.onlyReferral} bạn / Chỉ 会社SNS・PT: +${report.simulator.onlyCompanySns} bạn`
      );
      report.simulator.recommendedCombos.slice(0, 2).forEach((c) => {
        lines.push(`・Gợi ý kết hợp: ${c.labelVi}`);
      });
    }
    lines.push('');
    lines.push('■ ✅ Điểm đã làm tốt');
    report.goodPointsVi.forEach((g) => lines.push(`・${g}`));
    lines.push('');
    lines.push('■ 🔧 Điểm cần cải thiện');
    report.improvementPointsVi.forEach((im) => lines.push(`・${im}`));
  }
  return lines.join('\n');
}
