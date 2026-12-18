import type {
  Candidate,
  KyujinCompany,
  PostNaiteiStage,
  ResignationRecord,
  ResignationTurnoverReasonCategory,
  WeeklyFollowupRecord,
} from '../types/crm';
import {
  getJstTodayYmd,
  normalizeFlexibleDateToYmd,
} from './resignationHelpers';
import {
  getTurnoverReasonLabel,
  inferTurnoverReasonCategory,
} from './resignationHelpers';
import {
  normalizeCompanyMatchKey,
  normalizePersonNameKey,
} from './nyukanHelpers';
import {
  extractConfirmedResidencePrefecture,
  extractDeclineReason,
  getEffectiveProposedCompany,
  isActualProposedRecord,
  isPreJoinNaiteiCandidate,
  POST_NAITEI_STAGE_OPTIONS,
  resolvePostNaiteiStage,
  splitDesiredIndustriesSafely,
} from './crmHelpers';
import {
  PROPOSED_FAILED_STATUSES,
  PROPOSED_JITAI_STATUSES,
} from '../data/seedData';
import {
  FREE_JINZAI_NEUTRAL_SUMMARY_LINE,
  getCandidateFreeJinzaiLifecycle,
  type FreeJinzaiPeriodSummary,
} from './dailySpeedupHelpers';

export type TrendVelocityTag = 'hot_surge' | 'rising' | 'steady' | 'cooling';

export interface IndustryTrendItem {
  industry: string;
  currentMonthCount: number;
  prevMonthCount: number;
  totalCount: number;
  sharePct: number;
  deltaCount: number;
  growthPct: number;
  tag: TrendVelocityTag;
}

export interface AreaTrendItem {
  area: string;
  currentMonthCount: number;
  prevMonthCount: number;
  totalCount: number;
  sharePct: number;
  tag: TrendVelocityTag;
}

export interface ConditionDemandRankItem {
  key: string;
  labelJa: string;
  labelVi: string;
  demandCount: number;
  demandPct: number;
  openKyujinCount: number;
}

export interface JobSeekingMotiveItem {
  key: string;
  labelJa: string;
  labelVi: string;
  count: number;
  pct: number;
}

export interface SupplyDemandGapItem {
  industry: string;
  candidateDemand: number;
  openKyujinSlots: number;
  gap: number;
  status: 'need_more_jobs' | 'need_more_candidates' | 'balanced';
}

export interface TrendActionProposal {
  id: string;
  category: 'fb_ad' | 'eigyo' | 'followup';
  titleJa: string;
  titleVi: string;
  detailJa: string;
  detailVi: string;
}

export interface CandidateTrendsAnalysis {
  currentMonthYm: string;
  prevMonthYm: string;
  currentMonthNewCount: number;
  prevMonthNewCount: number;
  industryTrends: IndustryTrendItem[];
  areaTrends: AreaTrendItem[];
  topConditions: ConditionDemandRankItem[];
  motives: JobSeekingMotiveItem[];
  supplyDemandGaps: SupplyDemandGapItem[];
  proposals: TrendActionProposal[];
}

export interface CompanyTurnoverMemberDetail {
  id: string;
  fullName: string;
  nationality?: string;
  joinDate?: string;
  endDate?: string;
  reason?: string;
  status: 'active' | 'resigned';
}

export interface CompanyTurnoverItem {
  companyName: string;
  activeSupportedCount: number;
  naiteiCount: number;
  resignationCount: number;
  earlyTurnoverCount: number; // < 6 months
  totalRoster: number;
  turnoverRatePct: number;
  topReasonCategory: ResignationTurnoverReasonCategory;
  topReasonJa: string;
  topReasonVi: string;
  isHighTurnover: boolean; // >= 25%
  isHighAlertWatch: boolean; // totalRoster >= 3 && turnoverRatePct >= 25
  activeMembers: CompanyTurnoverMemberDetail[];
  resignedMembers: CompanyTurnoverMemberDetail[];
}

export function normalizeCompanyName(rawName?: string): string {
  const nfkc = String(rawName || '')
    .normalize('NFKC')
    .replace(/㈱/g, '株式会社')
    .replace(/[（(]\s*株\s*[)）]/g, '株式会社')
    .replace(/㈲/g, '有限会社')
    .replace(/[（(]\s*有\s*[)）]/g, '有限会社')
    .replace(/株式会社\s+/g, '株式会社')
    .replace(/\s+株式会社/g, '株式会社')
    .replace(/\s+/g, ' ')
    .trim();
  return nfkc;
}

function getPreviousMonthYm(currentYm: string): string {
  const m = currentYm.match(/^(\d{4})-(\d{2})$/);
  if (!m) return currentYm;
  let year = Number(m[1]);
  let month = Number(m[2]) - 1;
  if (month === 0) {
    month = 12;
    year -= 1;
  }
  return `${year}-${String(month).padStart(2, '0')}`;
}

function extractCandidateMonthYm(c: Candidate): string {
  const candidates = [c.lastContactDate, c.proposalDate, c.updatedAt?.slice(0, 10)];
  for (const raw of candidates) {
    const ymd = normalizeFlexibleDateToYmd(raw);
    if (ymd && /^\d{4}-\d{2}/.test(ymd)) return ymd.slice(0, 7);
  }
  return '';
}

export function canonicalizeReportIndustry(raw?: string): string[] {
  const tokens = splitDesiredIndustriesSafely(raw || '');
  const mapped: string[] = [];
  for (const t of tokens) {
    if (/外食|飲食店|居酒屋|レストラン|restaurant|nhà hàng|飲食・接客/i.test(t)) {
      mapped.push('外食業');
    } else if (/介護|kaigo|nursing\s*care|điều dưỡng/i.test(t)) {
      mapped.push('介護');
    } else if (/宿泊|ホテル|旅館|\bhotel\b|khách sạn/i.test(t)) {
      mapped.push('宿泊');
    } else if (/飲食料品|食品製造|弁当|惣菜|food\s*manufactur|chế biến thực phẩm/i.test(t)) {
      mapped.push('飲食料品製造業');
    } else if (/ビルクリーニング|清掃|building\s*clean|vệ sinh/i.test(t)) {
      mapped.push('ビルクリーニング');
    } else if (/物流|倉庫|梱包|仕分け/i.test(t)) {
      mapped.push('物流倉庫');
    } else if (/自動車運送|ドライバー|トラック|タクシー|lái xe|vận tải/i.test(t)) {
      mapped.push('自動車運送業');
    } else if (/建設|xây dựng/i.test(t)) {
      mapped.push('建設');
    } else if (/自動車整備|bảo dưỡng/i.test(t)) {
      mapped.push('自動車整備');
    } else if (/農業|nông nghiệp/i.test(t)) {
      mapped.push('農業');
    } else if (t) {
      mapped.push(t);
    }
  }
  return Array.from(new Set(mapped));
}

function normalizeTrendIndustry(raw?: string): string[] {
  return canonicalizeReportIndustry(raw);
}

function normalizeTrendArea(raw?: string): string {
  const s = String(raw || '').trim();
  if (!s) return '';
  if (/関東|東京|神奈川|埼玉|千葉|茨城|栃木|群馬/.test(s)) return '関東';
  if (/関西|大阪|兵庫|京都|奈良|滋賀|和歌山/.test(s)) return '関西';
  if (/東海|愛知|静岡|岐阜|三重/.test(s)) return '東海';
  if (/九州|福岡|熊本|鹿児島|大分|長崎|佐賀|宮崎|沖縄/.test(s)) return '九州・沖縄';
  if (/北海道|東北|宮城|福島|青森|岩手|秋田|山形/.test(s)) return '北海道・東北';
  if (/中国|四国|広島|岡山|香川|愛媛/.test(s)) return '中国・四国';
  if (/北陸|甲信越|新潟|長野|石川|富山|福井/.test(s)) return '北陸・甲信越';
  return s.slice(0, 10);
}

function classifyVelocity(cur: number, prev: number): TrendVelocityTag {
  if (cur >= 3 && cur >= prev * 1.4 && cur - prev >= 2) return 'hot_surge';
  if (cur > prev) return 'rising';
  if (cur < prev && prev > 0) return 'cooling';
  return 'steady';
}

export function getTrendVelocityBadge(
  tag: TrendVelocityTag,
  lang: 'vi' | 'jp' = 'vi'
): { label: string; badgeClass: string } {
  if (tag === 'hot_surge') {
    return {
      label: lang === 'jp' ? '🔥 急増中' : '🔥 Tăng mạnh',
      badgeClass: 'border-rose-200 bg-rose-50 text-rose-700',
    };
  }
  if (tag === 'rising') {
    return {
      label: lang === 'jp' ? '↗️ 上昇傾向' : '↗️ Xu hướng tăng',
      badgeClass: 'border-emerald-200 bg-emerald-50 text-emerald-700',
    };
  }
  if (tag === 'cooling') {
    return {
      label: lang === 'jp' ? '↘️ 減少' : '↘️ Giảm nhẹ',
      badgeClass: 'border-amber-200 bg-amber-50 text-amber-800',
    };
  }
  return {
    label: lang === 'jp' ? '➡️ 横ばい' : '➡️ Ổn định',
    badgeClass: 'border-slate-200 bg-slate-50 text-slate-700',
  };
}

export function evaluateCandidateTrendsAndSupplyGap(params: {
  candidates: Candidate[];
  resignations: ResignationRecord[];
  kyujins: KyujinCompany[];
  todayYmd?: string;
}): CandidateTrendsAnalysis {
  const { candidates, resignations, kyujins, todayYmd = getJstTodayYmd() } = params;
  const currentMonthYm = todayYmd.slice(0, 7);
  const prevMonthYm = getPreviousMonthYm(currentMonthYm);

  const indMap: Record<string, { cur: number; prev: number; total: number }> = {};
  const areaMap: Record<string, { cur: number; prev: number; total: number }> = {};

  let currentMonthNewCount = 0;
  let prevMonthNewCount = 0;

  const conditionStats = {
    housing: 0,
    bonus: 0,
    immediate: 0,
    n4_beginner: 0,
    friends_pair: 0,
  };

  const motiveCounts = {
    salary_up: 0,
    shift_env: 0,
    career_change: 0,
    area_move: 0,
    overseas_or_student: 0,
  };

  const resigNameKeys = new Set(
    resignations.map((r) => normalizePersonNameKey(r.fullName)).filter(Boolean)
  );

  for (const c of candidates) {
    const ym = extractCandidateMonthYm(c);
    if (ym === currentMonthYm) currentMonthNewCount += 1;
    else if (ym === prevMonthYm) prevMonthNewCount += 1;

    const inds = normalizeTrendIndustry(c.desiredIndustry);
    for (const ind of inds) {
      if (!indMap[ind]) indMap[ind] = { cur: 0, prev: 0, total: 0 };
      indMap[ind].total += 1;
      if (ym === currentMonthYm) indMap[ind].cur += 1;
      else if (ym === prevMonthYm) indMap[ind].prev += 1;
    }

    const area = normalizeTrendArea(c.desiredArea);
    if (area) {
      if (!areaMap[area]) areaMap[area] = { cur: 0, prev: 0, total: 0 };
      areaMap[area].total += 1;
      if (ym === currentMonthYm) areaMap[area].cur += 1;
      else if (ym === prevMonthYm) areaMap[area].prev += 1;
    }

    const haystack = `${c.conversionGoal || ''} ${c.salaryExpectation || ''} ${c.memo || ''} ${
      c.negotiationLog || ''
    } ${c.jlpt || ''} ${c.startDate || ''} ${c.visaStatus || ''}`.toLowerCase();

    if (/寮|社宅|住居|ktx|ký túc|nhà ở|hỗ trợ nhà/.test(haystack)) conditionStats.housing += 1;
    if (/賞与|ボーナス|thưởng|bonus|lương cao/.test(haystack)) conditionStats.bonus += 1;
    if (/即日|すぐ|ngay lập tức|nhận việc sớm|đang thất nghiệp/.test(haystack)) {
      conditionStats.immediate += 1;
    }
    if (
      /n4|n5|未経験|chưa có kinh nghiệm|日常会話/.test(haystack) ||
      c.jlpt === 'N4' ||
      c.jlpt === 'N5'
    ) {
      conditionStats.n4_beginner += 1;
    }
    if (/友人|友達|カップル|ペア|vợ chồng|bạn bè|đi cùng|2 người/.test(haystack)) {
      conditionStats.friends_pair += 1;
    }

    const isFromResig =
      resigNameKeys.has(normalizePersonNameKey(c.name)) ||
      /退職|nghỉ việc|chuyển việc/.test(haystack);

    if (/給与|手取り|昇給|賞与|lương|thu nhập|thưởng|man/.test(haystack)) {
      motiveCounts.salary_up += 1;
    }
    if (isFromResig || /シフト|人間関係|環境|ít ca|môi trường/.test(haystack)) {
      motiveCounts.shift_env += 1;
    }
    if (/転職|他分野|別職種|キャリア|đổi ngành|chuyển ngành/.test(haystack)) {
      motiveCounts.career_change += 1;
    }
    if (/転居|引っ越し|東京|大阪|エリア|chuyển vùng|lên thành phố/.test(haystack)) {
      motiveCounts.area_move += 1;
    }
    if (c.channel === 'school' || /留学|海外|来日|du học|ở việt nam|mới sang/.test(haystack)) {
      motiveCounts.overseas_or_student += 1;
    }
  }

  const safeTotalCandidates = candidates.length || 1;
  const industryTrends: IndustryTrendItem[] = Object.entries(indMap)
    .map(([industry, counts]) => {
      const deltaCount = counts.cur - counts.prev;
      const growthPct =
        counts.prev > 0
          ? Math.round((deltaCount / counts.prev) * 100)
          : counts.cur > 0
          ? 100
          : 0;
      return {
        industry,
        currentMonthCount: counts.cur,
        prevMonthCount: counts.prev,
        totalCount: counts.total,
        sharePct: Math.round((counts.total / safeTotalCandidates) * 100),
        deltaCount,
        growthPct,
        tag: classifyVelocity(counts.cur, counts.prev),
      };
    })
    .sort((a, b) => b.totalCount - a.totalCount)
    .slice(0, 8);

  const areaTrends: AreaTrendItem[] = Object.entries(areaMap)
    .map(([area, counts]) => ({
      area,
      currentMonthCount: counts.cur,
      prevMonthCount: counts.prev,
      totalCount: counts.total,
      sharePct: Math.round((counts.total / safeTotalCandidates) * 100),
      tag: classifyVelocity(counts.cur, counts.prev),
    }))
    .sort((a, b) => b.totalCount - a.totalCount)
    .slice(0, 7);

  // Count open kyujin slots supporting each condition & industry
  const kyujinOpenByInd: Record<string, number> = {};
  let openHousingSlots = 0;
  let openBonusSlots = 0;
  let openImmediateSlots = 0;
  let openN4Slots = 0;
  let openFriendsSlots = 0;

  for (const comp of kyujins) {
    for (const sl of comp.areaBreakdown || []) {
      if (sl.recruitmentStatus === '募集終了') continue;
      const normalizedInds = normalizeTrendIndustry(sl.industry || comp.industry);
      const targetInd = normalizedInds[0] || sl.industry || comp.industry || 'その他';
      kyujinOpenByInd[targetInd] = (kyujinOpenByInd[targetInd] || 0) + 1;

      if (String(sl.housingSupport || '').includes('あり')) openHousingSlots += 1;
      if (sl.bonus === '賞与あり') openBonusSlots += 1;
      if (/即日/.test(`${sl.jobDescription || ''} ${sl.specialBenefits || ''}`)) {
        openImmediateSlots += 1;
      }
      if (/N4|N5|不問/.test(`${sl.minJlpt || ''}`)) openN4Slots += 1;
      if (/友人|ペア|複数/.test(`${sl.jobDescription || ''} ${sl.specialBenefits || ''}`)) {
        openFriendsSlots += 1;
      }
    }
  }

  const topConditions: ConditionDemandRankItem[] = [
    {
      key: 'housing',
      labelJa: '寮・社宅あり',
      labelVi: 'Có KTX / Hỗ trợ nhà ở',
      demandCount: conditionStats.housing,
      demandPct: Math.round((conditionStats.housing / safeTotalCandidates) * 100),
      openKyujinCount: openHousingSlots,
    },
    {
      key: 'bonus',
      labelJa: '賞与あり（給与水準重視）',
      labelVi: 'Có thưởng (Bonus) / Lương tốt',
      demandCount: conditionStats.bonus,
      demandPct: Math.round((conditionStats.bonus / safeTotalCandidates) * 100),
      openKyujinCount: openBonusSlots,
    },
    {
      key: 'n4_beginner',
      labelJa: 'N4・未経験可',
      labelVi: 'Nhận N4 / Chưa có kinh nghiệm',
      demandCount: conditionStats.n4_beginner,
      demandPct: Math.round((conditionStats.n4_beginner / safeTotalCandidates) * 100),
      openKyujinCount: openN4Slots,
    },
    {
      key: 'immediate',
      labelJa: '即日入社希望',
      labelVi: 'Muốn đi làm ngay (即日)',
      demandCount: conditionStats.immediate,
      demandPct: Math.round((conditionStats.immediate / safeTotalCandidates) * 100),
      openKyujinCount: openImmediateSlots,
    },
    {
      key: 'friends_pair',
      labelJa: '友人・ペア同士OK',
      labelVi: 'Đi cùng bạn bè / Cặp đôi',
      demandCount: conditionStats.friends_pair,
      demandPct: Math.round((conditionStats.friends_pair / safeTotalCandidates) * 100),
      openKyujinCount: openFriendsSlots,
    },
  ].sort((a, b) => b.demandCount - a.demandCount);

  const totalMotiveHits =
    motiveCounts.salary_up +
      motiveCounts.shift_env +
      motiveCounts.career_change +
      motiveCounts.area_move +
      motiveCounts.overseas_or_student || 1;

  const motives: JobSeekingMotiveItem[] = [
    {
      key: 'salary_up',
      labelJa: '給与UP・賞与希望',
      labelVi: 'Tăng lương & có thưởng',
      count: motiveCounts.salary_up,
      pct: Math.round((motiveCounts.salary_up / totalMotiveHits) * 100),
    },
    {
      key: 'shift_env',
      labelJa: 'シフト減少・職場環境改善',
      labelVi: 'Thiếu ca / Cải thiện môi trường',
      count: motiveCounts.shift_env,
      pct: Math.round((motiveCounts.shift_env / totalMotiveHits) * 100),
    },
    {
      key: 'career_change',
      labelJa: '他分野へのキャリアチェンジ',
      labelVi: 'Chuyển sang ngành khác',
      count: motiveCounts.career_change,
      pct: Math.round((motiveCounts.career_change / totalMotiveHits) * 100),
    },
    {
      key: 'area_move',
      labelJa: '希望エリアへの転居',
      labelVi: 'Chuyển khu vực sinh sống',
      count: motiveCounts.area_move,
      pct: Math.round((motiveCounts.area_move / totalMotiveHits) * 100),
    },
    {
      key: 'overseas_or_student',
      labelJa: '海外からの新規来日・留学生就職',
      labelVi: 'Du học sinh / Tuyển mới từ nước ngoài',
      count: motiveCounts.overseas_or_student,
      pct: Math.round((motiveCounts.overseas_or_student / totalMotiveHits) * 100),
    },
  ].sort((a, b) => b.count - a.count);

  const allGapIndustries = Array.from(
    new Set([...Object.keys(indMap), ...Object.keys(kyujinOpenByInd)])
  );
  const supplyDemandGaps: SupplyDemandGapItem[] = allGapIndustries
    .map((industry) => {
      const candidateDemand = indMap[industry]?.total || 0;
      const openKyujinSlots = kyujinOpenByInd[industry] || 0;
      const gap = candidateDemand - openKyujinSlots;
      const status: SupplyDemandGapItem['status'] =
        candidateDemand >= openKyujinSlots * 1.5 && candidateDemand >= 3
          ? 'need_more_jobs'
          : openKyujinSlots >= candidateDemand * 2 && openKyujinSlots >= 3
          ? 'need_more_candidates'
          : 'balanced';
      return {
        industry,
        candidateDemand,
        openKyujinSlots,
        gap,
        status,
      };
    })
    .filter((item) => item.candidateDemand > 0 || item.openKyujinSlots > 0)
    .sort((a, b) => Math.abs(b.gap) - Math.abs(a.gap))
    .slice(0, 6);

  // 3 Actionable Local Proposals
  const topHotIndustry = industryTrends[0]?.industry || '外食';
  const topHotArea = areaTrends[0]?.area || '関東';
  const shortageIndustry =
    supplyDemandGaps.find((g) => g.status === 'need_more_jobs')?.industry || topHotIndustry;
  const excessJobIndustry =
    supplyDemandGaps.find((g) => g.status === 'need_more_candidates')?.industry || '介護';
  const topCondition = topConditions[0];

  const proposals: TrendActionProposal[] = [
    {
      id: 'prop_eigyo',
      category: 'eigyo',
      titleJa: `① 営業へ「${shortageIndustry} × ${topHotArea}」求人の追加開拓を提案`,
      titleVi: `① Đề xuất Eigyo mở thêm đơn hàng「${shortageIndustry} · ${topHotArea}」`,
      detailJa: `${shortageIndustry}分野は求職者ニーズが高く（${indMap[shortageIndustry]?.total || 0}名）に対し募集枠が${kyujinOpenByInd[shortageIndustry] || 0}枠のため、${topCondition?.labelJa || '寮・賞与あり'}案件の獲得が内定率UPに直結します。`,
      detailVi: `Ngành ${shortageIndustry} đang có ${indMap[shortageIndustry]?.total || 0} ứng viên quan tâm trong khi kho việc còn ${kyujinOpenByInd[shortageIndustry] || 0} vị trí mở — bổ sung đơn có "${topCondition?.labelVi}" sẽ chốt Naitei rất nhanh.`,
    },
    {
      id: 'prop_fb',
      category: 'fb_ad',
      titleJa: `② FB採用配信を「${excessJobIndustry}（N4可・寮付）」向けに強化`,
      titleVi: `② Đẩy bài tuyển FB cho đơn「${excessJobIndustry} (Nhận N4 · KTX)」`,
      detailJa: `${excessJobIndustry}分野は現在 ${kyujinOpenByInd[excessJobIndustry] || 0}枠の求人余裕があるため、「寮あり・賞与あり・N4応募可」を前面に出したベトナム語投稿が効果的です。`,
      detailVi: `Kho đơn ${excessJobIndustry} hiện còn ${kyujinOpenByInd[excessJobIndustry] || 0} vị trí trống — nên chạy bài FB nhấn mạnh KTX, thưởng & nhận N4 để lấp đơn ngay.`,
    },
    {
      id: 'prop_followup',
      category: 'followup',
      titleJa: `③ 退職者・現職フォロー層へ「${motives[0]?.labelJa || '給与UP'}」特化マッチング`,
      titleVi: `③ Gợi ý việc theo động cơ số 1「${motives[0]?.labelVi || 'Tăng lương'}」cho nhóm đang tìm việc`,
      detailJa: `登録者・転職希望者の${motives[0]?.pct || 0}%が「${motives[0]?.labelJa || '給与UP'}」を重視。休眠中の退職者データへ好条件3件の一括再提案が有効です。`,
      detailVi: `${motives[0]?.pct || 0}% ứng viên chuyển việc quan tâm "${motives[0]?.labelVi}". Nên lọc lại hồ sơ đã nghỉ việc ở công ty cũ để gửi top 3 đơn lương thưởng cao.`,
    },
  ];

  return {
    currentMonthYm,
    prevMonthYm,
    currentMonthNewCount,
    prevMonthNewCount,
    industryTrends,
    areaTrends,
    topConditions,
    motives,
    supplyDemandGaps,
    proposals,
  };
}

export function evaluateCompanyTurnoverRanking(params: {
  resignations: ResignationRecord[];
  weeklyFollowups: WeeklyFollowupRecord[];
  candidates: Candidate[];
}): CompanyTurnoverItem[] {
  const { resignations, weeklyFollowups, candidates } = params;

  type Bucket = {
    displayName: string;
    activeSet: Set<string>;
    naiteiSet: Set<string>;
    activeMembersMap: Map<string, CompanyTurnoverMemberDetail>;
    resigList: ResignationRecord[];
    resignedMembers: CompanyTurnoverMemberDetail[];
    earlyCount: number;
    reasonCounts: Record<ResignationTurnoverReasonCategory, number>;
  };

  const buckets = new Map<string, Bucket>();

  const pickPreferredCompanyDisplay = (current: string, incoming: string): string => {
    const curHasLegal = /株式会社|有限会社|医療法人|社会福祉法人|合同会社/.test(current);
    const incHasLegal = /株式会社|有限会社|医療法人|社会福祉法人|合同会社/.test(incoming);
    if (incHasLegal && !curHasLegal) return incoming;
    if (curHasLegal && !incHasLegal) return current;
    return incoming.length > current.length ? incoming : current;
  };

  const ensureBucket = (rawCompany?: string): Bucket | null => {
    const normalizedDisplay = normalizeCompanyName(rawCompany);
    if (!normalizedDisplay) return null;
    const key = normalizeCompanyMatchKey(normalizedDisplay) || normalizedDisplay.toLowerCase();
    const hit = buckets.get(key);
    if (hit) {
      hit.displayName = pickPreferredCompanyDisplay(hit.displayName, normalizedDisplay);
      return hit;
    }
    const created: Bucket = {
      displayName: normalizedDisplay,
      activeSet: new Set<string>(),
      naiteiSet: new Set<string>(),
      activeMembersMap: new Map<string, CompanyTurnoverMemberDetail>(),
      resigList: [],
      resignedMembers: [],
      earlyCount: 0,
      reasonCounts: {
        salary_shift: 0,
        relations_env: 0,
        heavy_night: 0,
        dorm_commute: 0,
        family_return: 0,
      },
    };
    buckets.set(key, created);
    return created;
  };

  for (const w of weeklyFollowups) {
    if (w.reactionStatus === 'resigning_excluded') continue;
    const bucket = ensureBucket(w.companyName);
    if (!bucket) continue;
    const personKey = normalizePersonNameKey(w.fullName) || w.id;
    bucket.activeSet.add(personKey);
    if (!bucket.activeMembersMap.has(personKey)) {
      bucket.activeMembersMap.set(personKey, {
        id: w.id,
        fullName: w.fullName || w.fbName || '-',
        nationality: w.nationality,
        joinDate: w.joinDate,
        status: 'active',
      });
    }
  }

  for (const c of candidates) {
    if (
      ![
        '内定承諾',
        '入社手続き中',
        '入社済み',
        '入社済み（他部署引継ぎ完了）',
      ].includes(String(c.progressStatus || '').trim())
    ) {
      continue;
    }
    const bucket = ensureBucket(c.naiteiCompany || c.proposedCompany);
    if (!bucket) continue;
    const personKey = normalizePersonNameKey(c.name || c.fbName) || c.id;
    bucket.naiteiSet.add(personKey);
    if (!bucket.activeMembersMap.has(personKey)) {
      bucket.activeMembersMap.set(personKey, {
        id: c.id,
        fullName: c.name || c.fbName || '-',
        nationality: c.nationality,
        joinDate: c.expectedJoinDate,
        status: 'active',
      });
    }
  }

  for (const r of resignations) {
    const bucket = ensureBucket(r.previousCompany);
    if (!bucket) continue;
    bucket.resigList.push(r);
    bucket.resignedMembers.push({
      id: r.id,
      fullName: r.fullName || r.fbName || '-',
      nationality: r.nationality,
      joinDate: r.joinDate,
      endDate: r.lastWorkDate || r.resignationDate,
      reason: r.resignationReasonCode || r.handoverNotes || r.rcMemo || '',
      status: 'resigned',
    });
    const reasonCat = inferTurnoverReasonCategory(r);
    bucket.reasonCounts[reasonCat] += 1;

    const joinYmd = normalizeFlexibleDateToYmd(r.joinDate);
    const endYmd =
      normalizeFlexibleDateToYmd(r.lastWorkDate) || normalizeFlexibleDateToYmd(r.resignationDate);
    if (joinYmd && endYmd) {
      const [jy, jm, jd] = joinYmd.split('-').map(Number);
      const [ey, em, ed] = endYmd.split('-').map(Number);
      let months = (ey - jy) * 12 + (em - jm);
      if (ed < jd) months -= 1;
      if (months >= 0 && months < 6) {
        bucket.earlyCount += 1;
      }
    } else if (typeof r.tenureMonths === 'number' && r.tenureMonths >= 0 && r.tenureMonths < 6) {
      bucket.earlyCount += 1;
    }
  }

  const rows: CompanyTurnoverItem[] = [];
  buckets.forEach((b) => {
    const activeSupportedCount = b.activeSet.size;
    const naiteiCount = b.naiteiSet.size;
    const resignationCount = b.resigList.length;
    if (resignationCount === 0 && activeSupportedCount === 0 && naiteiCount === 0) return;

    const retainedBase = Math.max(activeSupportedCount, naiteiCount);
    const totalRoster = retainedBase + resignationCount;
    const turnoverRatePct =
      totalRoster > 0 ? Math.round((resignationCount / totalRoster) * 100) : 0;

    let topReasonCategory: ResignationTurnoverReasonCategory = 'relations_env';
    let bestCount = -1;
    (Object.entries(b.reasonCounts) as Array<[ResignationTurnoverReasonCategory, number]>).forEach(
      ([cat, cnt]) => {
        if (cnt > bestCount) {
          bestCount = cnt;
          topReasonCategory = cat;
        }
      }
    );

    rows.push({
      companyName: b.displayName,
      activeSupportedCount,
      naiteiCount,
      resignationCount,
      earlyTurnoverCount: b.earlyCount,
      totalRoster,
      turnoverRatePct,
      topReasonCategory,
      topReasonJa: getTurnoverReasonLabel(topReasonCategory, 'jp'),
      topReasonVi: getTurnoverReasonLabel(topReasonCategory, 'vi'),
      isHighTurnover: resignationCount >= 2 && turnoverRatePct >= 25,
      isHighAlertWatch: totalRoster >= 3 && turnoverRatePct >= 25,
      activeMembers: Array.from(b.activeMembersMap.values()),
      resignedMembers: b.resignedMembers,
    });
  });

  return rows.sort((a, b) => {
    if (b.resignationCount !== a.resignationCount) {
      return b.resignationCount - a.resignationCount;
    }
    if (b.turnoverRatePct !== a.turnoverRatePct) {
      return b.turnoverRatePct - a.turnoverRatePct;
    }
    return b.totalRoster - a.totalRoster;
  });
}

export function buildCompanyTurnoverPillarLines(
  turnoverRanking: CompanyTurnoverItem[],
  lang: 'vi' | 'jp'
): string[] {
  const highRiskCompanies = turnoverRanking.filter((c) => c.isHighTurnover);
  if (lang === 'jp') {
    return [
      `【受入企業別 離職率・定着分析】`,
      highRiskCompanies.length > 0
        ? `🚨 離職率高（25%以上）警戒企業: ${highRiskCompanies
            .map(
              (c) =>
                `${c.companyName} (${c.turnoverRatePct}% · 離職${c.resignationCount}名 · 主因:${c.topReasonJa})`
            )
            .join(' / ')}`
        : `✅ 離職率25%以上の警戒企業はありません。`,
      ...turnoverRanking.slice(0, 4).map(
        (c) =>
          `  - ${c.companyName}: 離職${c.resignationCount}名 / 支援中${c.activeSupportedCount}名 (離職率 ${c.turnoverRatePct}% · 6ヶ月以内 ${c.earlyTurnoverCount}名)`
      ),
    ];
  }
  return [
    `【PHÂN TÍCH TỶ LỆ NGHỈ VIỆC & GIỮ CHÂN THEO CÔNG TY】`,
    highRiskCompanies.length > 0
      ? `🚨 Cảnh báo công ty nghỉ việc cao (>=25%): ${highRiskCompanies
          .map(
            (c) =>
              `${c.companyName} (${c.turnoverRatePct}% · Nghỉ ${c.resignationCount} · Lý do: ${c.topReasonVi})`
          )
          .join(' / ')}`
      : `✅ Hiện không có công ty nào vượt ngưỡng cảnh báo nghỉ việc 25%.`,
    ...turnoverRanking.slice(0, 4).map(
      (c) =>
        `  - ${c.companyName}: Nghỉ ${c.resignationCount} / Đang shien ${c.activeSupportedCount} (Tỉ lệ ${c.turnoverRatePct}% · Nghỉ sớm <6T: ${c.earlyTurnoverCount})`
    ),
  ];
}

export function buildThreePillarSummaryLines(params: {
  trends: CandidateTrendsAnalysis;
  turnoverRanking: CompanyTurnoverItem[];
  lang: 'vi' | 'jp';
  includeTurnoverPillar?: boolean;
}): string[] {
  const { trends, turnoverRanking, lang, includeTurnoverPillar = true } = params;
  const topInds = trends.industryTrends
    .slice(0, 4)
    .map(
      (t) =>
        `${t.industry} (${t.totalCount}名 / ${getTrendVelocityBadge(t.tag, lang).label})`
    )
    .join(' · ');
  const topAreas = trends.areaTrends
    .slice(0, 3)
    .map((a) => `${a.area} (${a.sharePct}%)`)
    .join(' · ');
  const topConds = trends.topConditions
    .slice(0, 3)
    .map((c) => `${lang === 'jp' ? c.labelJa : c.labelVi}: ${c.demandPct}%`)
    .join(' / ');

  if (lang === 'jp') {
    const lines = [
      ``,
      `【第2の柱：求職者トレンド・人気仕事傾向】`,
      `■ 人気分野: ${topInds || '-'}`,
      `■ 人気エリア: ${topAreas || '-'}`,
      `■ 重視条件TOP3: ${topConds || '-'}`,
      ...trends.proposals.map((p) => `  ${p.titleJa}`),
    ];
    if (includeTurnoverPillar) {
      lines.push('', ...buildCompanyTurnoverPillarLines(turnoverRanking, lang));
    }
    return lines;
  }

  const lines = [
    ``,
    `【TRỤ CỘT 2: XU HƯỚNG VIỆC LÀM & NHU CẦU ỨNG VIÊN】`,
    `■ Ngành hot: ${topInds || '-'}`,
    `■ Khu vực hot: ${topAreas || '-'}`,
    `■ Top 3 điều kiện hỏi nhiều nhất: ${topConds || '-'}`,
    ...trends.proposals.map((p) => `  ${p.titleVi}`),
  ];
  if (includeTurnoverPillar) {
    lines.push('', ...buildCompanyTurnoverPillarLines(turnoverRanking, lang));
  }
  return lines;
}

export type DeclineReasonCategoryKey =
  | 'interview_delay_long'
  | 'other_company_speed'
  | 'condition_mismatch'
  | 'no_response_personal'
  | 'failed_screening'
  | 'other';

export interface DeclineReasonStatItem {
  key: DeclineReasonCategoryKey;
  labelJa: string;
  labelVi: string;
  count: number;
  pct: number;
  tone: 'rose' | 'amber' | 'sky' | 'slate' | 'violet';
}

export interface CompanyInterviewLeadTimeItem {
  companyName: string;
  sampleCount: number;
  interviewedCount: number;
  stillWaitingCount: number;
  longWait7PlusCount: number;
  avgLeadDays: number;
  maxLeadDays: number;
  isOver7DaysAlert: boolean;
}

export interface FreeJinzaiChannelComparisonGroup {
  totalCount: number;
  leadTimeSampleCount: number;
  avgWaitDays: number;
  interviewedCount: number;
  declineOrOtherCount: number;
  declineOrOtherRatePct: number;
  otherCompanyCount: number;
  otherCompanyRatePct: number;
}

export interface FreeJinzaiConvertedSampleItem {
  candidateId: string;
  name: string;
  companyName: string;
  origin: 'existing_kyujin' | 'new_eigyo_kyujin';
  freeStartDate: string;
  convertedDate: string;
  conversionDays: number | null;
}

export interface FreeJinzaiLifecycleStats {
  totalEverFreeCount: number;
  convertedCount: number;
  conversionRatePct: number;
  pendingActiveCount: number;
  closedBeforeConversionCount: number;
  pendingUnconvertedTotalCount: number;
  avgConversionDays: number;
  conversionDaysSampleCount: number;
  convertedToExistingCount: number;
  avgDaysToExisting: number;
  existingDaysSampleCount: number;
  convertedToNewEigyoCount: number;
  avgDaysToNewEigyo: number;
  newEigyoDaysSampleCount: number;
  convertedSamples: FreeJinzaiConvertedSampleItem[];
}

export interface FreeJinzaiComparisonAnalytics {
  freeJinzai: FreeJinzaiChannelComparisonGroup;
  directNomination: FreeJinzaiChannelComparisonGroup;
  lifecycle: FreeJinzaiLifecycleStats;
}

export interface DeclineAndLeadTimeAnalytics {
  totalDeclineCases: number;
  longInterviewDelayCases: number;
  longInterviewDelayRatePct: number;
  reasonStats: DeclineReasonStatItem[];
  overallAvgLeadDays: number;
  totalLeadTimeSamples: number;
  alertOver7DaysCompaniesCount: number;
  companyLeadTimes: CompanyInterviewLeadTimeItem[];
  freeJinzaiComparison: FreeJinzaiComparisonAnalytics;
}

function diffYmdDaysNonNegative(fromYmd: string, toYmd: string): number | null {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fromYmd) || !/^\d{4}-\d{2}-\d{2}$/.test(toYmd)) {
    return null;
  }
  const [fy, fm, fd] = fromYmd.split('-').map(Number);
  const [ty, tm, td] = toYmd.split('-').map(Number);
  const fromUtc = Date.UTC(fy, fm - 1, fd);
  const toUtc = Date.UTC(ty, tm - 1, td);
  const days = Math.floor((toUtc - fromUtc) / 86400000);
  return days >= 0 ? days : null;
}

export function evaluateFreeJinzaiLifecycleAnalytics(
  candidates: Candidate[],
  kyujins: KyujinCompany[] = []
): FreeJinzaiLifecycleStats {
  let totalEverFreeCount = 0;
  let convertedCount = 0;
  let pendingActiveCount = 0;
  let closedBeforeConversionCount = 0;
  let allDaysSum = 0;
  let allDaysSamples = 0;
  let convertedToExistingCount = 0;
  let existingDaysSum = 0;
  let existingDaysSamples = 0;
  let convertedToNewEigyoCount = 0;
  let newEigyoDaysSum = 0;
  let newEigyoDaysSamples = 0;
  const convertedSamples: FreeJinzaiConvertedSampleItem[] = [];

  for (const c of candidates || []) {
    const lc = getCandidateFreeJinzaiLifecycle(c, kyujins);
    if (!lc.everFreeJinzai) continue;
    totalEverFreeCount += 1;

    if (lc.isConverted && lc.conversionOrigin) {
      convertedCount += 1;
      if (lc.conversionDays !== null) {
        allDaysSum += lc.conversionDays;
        allDaysSamples += 1;
      }
      if (lc.conversionOrigin === 'existing_kyujin') {
        convertedToExistingCount += 1;
        if (lc.conversionDays !== null) {
          existingDaysSum += lc.conversionDays;
          existingDaysSamples += 1;
        }
      } else {
        convertedToNewEigyoCount += 1;
        if (lc.conversionDays !== null) {
          newEigyoDaysSum += lc.conversionDays;
          newEigyoDaysSamples += 1;
        }
      }
      convertedSamples.push({
        candidateId: c.id,
        name: String(c.name || c.fbName || c.id).trim(),
        companyName: lc.convertedCompany,
        origin: lc.conversionOrigin,
        freeStartDate: lc.freeStartDate,
        convertedDate: lc.convertedDate,
        conversionDays: lc.conversionDays,
      });
    } else if (lc.isClosedWhileFree) {
      closedBeforeConversionCount += 1;
    } else {
      pendingActiveCount += 1;
    }
  }

  convertedSamples.sort((a, b) =>
    (b.convertedDate || '').localeCompare(a.convertedDate || '')
  );

  return {
    totalEverFreeCount,
    convertedCount,
    conversionRatePct:
      totalEverFreeCount > 0 ? Math.round((convertedCount / totalEverFreeCount) * 100) : 0,
    pendingActiveCount,
    closedBeforeConversionCount,
    pendingUnconvertedTotalCount: pendingActiveCount + closedBeforeConversionCount,
    avgConversionDays:
      allDaysSamples > 0 ? Math.round((allDaysSum / allDaysSamples) * 10) / 10 : 0,
    conversionDaysSampleCount: allDaysSamples,
    convertedToExistingCount,
    avgDaysToExisting:
      existingDaysSamples > 0 ? Math.round((existingDaysSum / existingDaysSamples) * 10) / 10 : 0,
    existingDaysSampleCount: existingDaysSamples,
    convertedToNewEigyoCount,
    avgDaysToNewEigyo:
      newEigyoDaysSamples > 0 ? Math.round((newEigyoDaysSum / newEigyoDaysSamples) * 10) / 10 : 0,
    newEigyoDaysSampleCount: newEigyoDaysSamples,
    convertedSamples,
  };
}

export function buildFreeJinzaiLifecycleCopyText(
  stats: FreeJinzaiLifecycleStats,
  periodFreeSummary?: FreeJinzaiPeriodSummary,
  periodLabel?: string
): string {
  const avgAllStr =
    stats.conversionDaysSampleCount > 0 ? `${stats.avgConversionDays}日` : '集計中';
  const avgExistStr =
    stats.existingDaysSampleCount > 0 ? `${stats.avgDaysToExisting}日` : '-';
  const avgNewStr =
    stats.newEigyoDaysSampleCount > 0 ? `${stats.avgDaysToNewEigyo}日` : '-';
  const lines = [
    '【🌟 フリー人材 ステータス・転換実績（実数集計）】',
    FREE_JINZAI_NEUTRAL_SUMMARY_LINE,
  ];
  if (periodFreeSummary) {
    const scopeTxt = periodLabel ? `（${periodLabel}）` : '';
    lines.push(
      `・対象期間内フリー人材／開拓状況${scopeTxt}：計${periodFreeSummary.totalCount}名`,
      `  ├ 提案・マッチング中（再案内/再開）：${periodFreeSummary.reproposalCount}名（別案件案内 ${periodFreeSummary.otherJobGuidanceCount}名／旧求人再開確認 ${periodFreeSummary.oldJobReopenCount}名）`,
      `  ├ 営業依頼・待ち（オーダー開拓中含む）：${periodFreeSummary.eigyoKaitakuCount}名`,
      `  ├ エリア不一致・合致求人なし：${periodFreeSummary.areaMismatchOrNoMatchCount}名`,
      `  └ 営業催促 期限超過（5日超）：${periodFreeSummary.overdueFollowUpCount}名`
    );
  }
  lines.push(
    `・累計フリー人材提案数：${stats.totalEverFreeCount}名`,
    `・企業指定へ転換済み（元フリー人材）：${stats.convertedCount}名（転換率 ${stats.conversionRatePct}%・平均転換日数 ${avgAllStr}）`,
    `  ├ 既存求人（登録済みKyujin）へ転換：${stats.convertedToExistingCount}名（平均 ${avgExistStr}）`,
    `  └ 新規開拓求人（営業開拓）へ転換：${stats.convertedToNewEigyoCount}名（平均 ${avgNewStr}）`,
    `・未転換・企業選定中（待機中）：${stats.pendingUnconvertedTotalCount}名（稼働待機 ${stats.pendingActiveCount}名${stats.closedBeforeConversionCount > 0 ? `／転換前辞退・終了 ${stats.closedBeforeConversionCount}名` : ''}）`
  );
  if (stats.convertedSamples.length > 0) {
    lines.push('・主な転換実績（直近）：');
    stats.convertedSamples.slice(0, 6).forEach((s) => {
      const originLabel = s.origin === 'existing_kyujin' ? '既存求人' : '新規開拓求人';
      const dayTag = s.conversionDays !== null ? `${s.conversionDays}日` : '日付記録なし';
      lines.push(`  - ${s.name} → ${s.companyName}（${originLabel}・${dayTag}）`);
    });
  }
  return lines.join('\n');
}

export function evaluateDeclineAndLeadTimeAnalytics(params: {
  candidates: Candidate[];
  kyujins?: KyujinCompany[];
  todayYmd?: string;
}): DeclineAndLeadTimeAnalytics {
  const { candidates, kyujins = [], todayYmd = getJstTodayYmd() } = params;

  const reasonCounts: Record<DeclineReasonCategoryKey, number> = {
    interview_delay_long: 0,
    other_company_speed: 0,
    condition_mismatch: 0,
    no_response_personal: 0,
    failed_screening: 0,
    other: 0,
  };

  let totalDeclineCases = 0;

  interface LeadBucket {
    displayName: string;
    totalDays: number;
    sampleCount: number;
    interviewedCount: number;
    stillWaitingCount: number;
    longWait7PlusCount: number;
    maxLeadDays: number;
  }

  const leadBuckets = new Map<string, LeadBucket>();

  const ensureLeadBucket = (rawCompany: string): LeadBucket | null => {
    const normalizedDisplay = normalizeCompanyName(rawCompany);
    if (!normalizedDisplay || normalizedDisplay.includes('フリー人材')) return null;
    const key = normalizeCompanyMatchKey(normalizedDisplay) || normalizedDisplay.toLowerCase();
    const existing = leadBuckets.get(key);
    if (existing) {
      if (normalizedDisplay.length > existing.displayName.length) {
        existing.displayName = normalizedDisplay;
      }
      return existing;
    }
    const created: LeadBucket = {
      displayName: normalizedDisplay,
      totalDays: 0,
      sampleCount: 0,
      interviewedCount: 0,
      stillWaitingCount: 0,
      longWait7PlusCount: 0,
      maxLeadDays: 0,
    };
    leadBuckets.set(key, created);
    return created;
  };

  let overallTotalLeadDays = 0;
  let totalLeadTimeSamples = 0;

  interface ComparisonAcc {
    totalCount: number;
    leadDaysSum: number;
    leadSamples: number;
    interviewedCount: number;
    declineOrOtherCount: number;
    otherCompanyCount: number;
  }
  const freeAcc: ComparisonAcc = {
    totalCount: 0,
    leadDaysSum: 0,
    leadSamples: 0,
    interviewedCount: 0,
    declineOrOtherCount: 0,
    otherCompanyCount: 0,
  };
  const directAcc: ComparisonAcc = {
    totalCount: 0,
    leadDaysSum: 0,
    leadSamples: 0,
    interviewedCount: 0,
    declineOrOtherCount: 0,
    otherCompanyCount: 0,
  };

  for (const c of candidates) {
    const st = String(c.progressStatus || '').trim();
    if (
      st === '相談終了・未推薦（相談段階見送り）' ||
      st === '面談済・提案不可（条件不一致・終了）'
    ) {
      continue;
    }
    const rawReason = (extractDeclineReason(c) || c.declineReason || '').trim();
    const isDeclineOrFailed =
      PROPOSED_JITAI_STATUSES.includes(st) ||
      PROPOSED_FAILED_STATUSES.includes(st) ||
      Boolean(rawReason);

    const proposalYmd =
      normalizeFlexibleDateToYmd(c.proposalDate) ||
      (Array.isArray(c.proposalHistory) && c.proposalHistory.length > 0
        ? normalizeFlexibleDateToYmd(c.proposalHistory[c.proposalHistory.length - 1]?.date)
        : '');
    const interviewYmd = normalizeFlexibleDateToYmd(c.interviewDate);

    // 1. Decline / Failure Reason Classification
    if (isDeclineOrFailed) {
      totalDeclineCases += 1;
      const endRefYmd =
        normalizeFlexibleDateToYmd(c.lastContactDate) ||
        normalizeFlexibleDateToYmd(c.updatedAt?.slice(0, 10)) ||
        todayYmd;
      const waitDaysBeforeEnd = proposalYmd
        ? diffYmdDaysNonNegative(proposalYmd, endRefYmd)
        : null;
      const isGenericOrEmptyReason =
        !rawReason ||
        rawReason === st ||
        ['辞退・終了', '選考中辞退', '他社内定・支援終了', '不合格'].includes(rawReason);

      if (
        /面接日程調整の長期化|営業・企業対応遅れ|日程調整.*長期|対応遅|待たせ|返答待ち|ngâm|chờ.*lịch.*lâu/i.test(
          rawReason
        )
      ) {
        reasonCounts.interview_delay_long += 1;
      } else if (
        isGenericOrEmptyReason &&
        !interviewYmd &&
        waitDaysBeforeEnd !== null &&
        waitDaysBeforeEnd >= 7
      ) {
        reasonCounts.interview_delay_long += 1;
      } else if (
        /他社内定|他社決定|スピード負け|別案件|他社/i.test(rawReason) ||
        st === '他社内定・支援終了'
      ) {
        reasonCounts.other_company_speed += 1;
      } else if (
        /条件|給与|給料|エリア|勤務|待遇|シフト|夜勤|距離|commute|salary/i.test(rawReason)
      ) {
        reasonCounts.condition_mismatch += 1;
      } else if (
        /連絡不通|音信不通|自己都合|家庭|帰国|個人/i.test(rawReason) ||
        st === '辞退・終了（連絡不通）'
      ) {
        reasonCounts.no_response_personal += 1;
      } else if (
        PROPOSED_FAILED_STATUSES.includes(st) ||
        /不合格|見送り|書類選考/i.test(rawReason)
      ) {
        reasonCounts.failed_screening += 1;
      } else {
        reasonCounts.other += 1;
      }
    }

    // Track 🌟 フリー人材 vs Direct Company Nomination across all 推薦済み records
    const rawComp = getEffectiveProposedCompany(c);
    const isProposedRec = isActualProposedRecord(c);
    let compLeadDays: number | null = null;
    let isInterviewed = false;
    let isWaiting = false;

    if (proposalYmd) {
      if (interviewYmd) {
        compLeadDays = diffYmdDaysNonNegative(proposalYmd, interviewYmd);
        if (compLeadDays !== null) {
          isInterviewed = true;
        }
      } else if (['企業提案中', '書類選考中', '面接調整中'].includes(st)) {
        compLeadDays = diffYmdDaysNonNegative(proposalYmd, todayYmd);
        if (compLeadDays !== null) {
          isWaiting = true;
        }
      } else if (PROPOSED_JITAI_STATUSES.includes(st) || PROPOSED_FAILED_STATUSES.includes(st)) {
        const endRefYmd =
          normalizeFlexibleDateToYmd(c.lastContactDate) ||
          normalizeFlexibleDateToYmd(c.updatedAt?.slice(0, 10)) ||
          todayYmd;
        compLeadDays = diffYmdDaysNonNegative(proposalYmd, endRefYmd);
      }
    }

    if (isProposedRec) {
      const isFreeJinzai = /フリー人材/i.test(rawComp || String(c.proposedCompany || ''));
      const acc = isFreeJinzai ? freeAcc : directAcc;
      acc.totalCount += 1;
      if (isInterviewed) acc.interviewedCount += 1;
      const isOtherComp =
        st === '他社内定・支援終了' || /他社内定|他社決定|他社/i.test(rawReason);
      const isDeclineOrOther =
        PROPOSED_JITAI_STATUSES.includes(st) || isOtherComp || /辞退/i.test(rawReason);
      if (isDeclineOrOther) acc.declineOrOtherCount += 1;
      if (isOtherComp) acc.otherCompanyCount += 1;
      if (compLeadDays !== null && compLeadDays >= 0 && compLeadDays <= 180) {
        acc.leadDaysSum += compLeadDays;
        acc.leadSamples += 1;
      }
    }

    // 2. Per-Company Interview Scheduling Lead Time
    if (!rawComp || !proposalYmd) continue;
    const leadDays = compLeadDays;
    if (leadDays === null || leadDays < 0 || leadDays > 180) continue;

    const bucket = ensureLeadBucket(rawComp);
    if (!bucket) continue;

    bucket.sampleCount += 1;
    bucket.totalDays += leadDays;
    if (isInterviewed) bucket.interviewedCount += 1;
    if (isWaiting) bucket.stillWaitingCount += 1;
    if (leadDays >= 7) bucket.longWait7PlusCount += 1;
    if (leadDays > bucket.maxLeadDays) bucket.maxLeadDays = leadDays;

    overallTotalLeadDays += leadDays;
    totalLeadTimeSamples += 1;
  }

  const pct = (n: number) =>
    totalDeclineCases > 0 ? Math.round((n / totalDeclineCases) * 100) : 0;

  const reasonStats: DeclineReasonStatItem[] = [
    {
      key: 'interview_delay_long',
      labelJa: '⏳ 面接日程調整の長期化（7日以上・対応遅れ）',
      labelVi: '⏳ Chờ sắp lịch PV quá lâu (≥7 ngày / phản hồi chậm)',
      count: reasonCounts.interview_delay_long,
      pct: pct(reasonCounts.interview_delay_long),
      tone: 'rose',
    },
    {
      key: 'other_company_speed',
      labelJa: '🏢 他社内定・他社決定（スピード負け）',
      labelVi: '🏢 Đậu công ty khác / Chốt đơn khác nhanh hơn',
      count: reasonCounts.other_company_speed,
      pct: pct(reasonCounts.other_company_speed),
      tone: 'amber',
    },
    {
      key: 'condition_mismatch',
      labelJa: '💴 条件・給与・エリア不一致',
      labelVi: '💴 Không hợp điều kiện lương / khu vực / ca làm',
      count: reasonCounts.condition_mismatch,
      pct: pct(reasonCounts.condition_mismatch),
      tone: 'sky',
    },
    {
      key: 'no_response_personal',
      labelJa: '📵 連絡不通・自己都合',
      labelVi: '📵 Mất liên lạc / Lý do cá nhân & gia đình',
      count: reasonCounts.no_response_personal,
      pct: pct(reasonCounts.no_response_personal),
      tone: 'slate',
    },
    {
      key: 'failed_screening',
      labelJa: '❌ 書類・面接不合格',
      labelVi: '❌ Trượt xét duyệt hồ sơ / phỏng vấn',
      count: reasonCounts.failed_screening,
      pct: pct(reasonCounts.failed_screening),
      tone: 'violet',
    },
    {
      key: 'other',
      labelJa: '📋 その他',
      labelVi: '📋 Lý do khác',
      count: reasonCounts.other,
      pct: pct(reasonCounts.other),
      tone: 'slate',
    },
  ];

  const companyLeadTimes: CompanyInterviewLeadTimeItem[] = [];
  leadBuckets.forEach((b) => {
    if (b.sampleCount === 0) return;
    const avgLeadDays = Math.round((b.totalDays / b.sampleCount) * 10) / 10;
    companyLeadTimes.push({
      companyName: b.displayName,
      sampleCount: b.sampleCount,
      interviewedCount: b.interviewedCount,
      stillWaitingCount: b.stillWaitingCount,
      longWait7PlusCount: b.longWait7PlusCount,
      avgLeadDays,
      maxLeadDays: b.maxLeadDays,
      isOver7DaysAlert: avgLeadDays > 7,
    });
  });

  companyLeadTimes.sort((a, b) => {
    if (b.avgLeadDays !== a.avgLeadDays) return b.avgLeadDays - a.avgLeadDays;
    if (b.longWait7PlusCount !== a.longWait7PlusCount) {
      return b.longWait7PlusCount - a.longWait7PlusCount;
    }
    return b.sampleCount - a.sampleCount;
  });

  const longInterviewDelayCases = reasonCounts.interview_delay_long;
  const longInterviewDelayRatePct = pct(longInterviewDelayCases);
  const overallAvgLeadDays =
    totalLeadTimeSamples > 0
      ? Math.round((overallTotalLeadDays / totalLeadTimeSamples) * 10) / 10
      : 0;
  const alertOver7DaysCompaniesCount = companyLeadTimes.filter(
    (item) => item.isOver7DaysAlert
  ).length;

  const toComparisonGroup = (acc: ComparisonAcc): FreeJinzaiChannelComparisonGroup => ({
    totalCount: acc.totalCount,
    leadTimeSampleCount: acc.leadSamples,
    avgWaitDays: acc.leadSamples > 0 ? Math.round((acc.leadDaysSum / acc.leadSamples) * 10) / 10 : 0,
    interviewedCount: acc.interviewedCount,
    declineOrOtherCount: acc.declineOrOtherCount,
    declineOrOtherRatePct:
      acc.totalCount > 0 ? Math.round((acc.declineOrOtherCount / acc.totalCount) * 100) : 0,
    otherCompanyCount: acc.otherCompanyCount,
    otherCompanyRatePct:
      acc.totalCount > 0 ? Math.round((acc.otherCompanyCount / acc.totalCount) * 100) : 0,
  });

  const lifecycle = evaluateFreeJinzaiLifecycleAnalytics(candidates, kyujins);

  return {
    totalDeclineCases,
    longInterviewDelayCases,
    longInterviewDelayRatePct,
    reasonStats,
    overallAvgLeadDays,
    totalLeadTimeSamples,
    alertOver7DaysCompaniesCount,
    companyLeadTimes,
    freeJinzaiComparison: {
      freeJinzai: toComparisonGroup(freeAcc),
      directNomination: toComparisonGroup(directAcc),
      lifecycle,
    },
  };
}

export interface ResidencePrefectureStat {
  prefecture: string;
  count: number;
  pct: number;
  isUnconfirmed?: boolean;
}

export interface DesiredPrefectureStat {
  prefecture: string;
  count: number;
  pct: number;
}

export interface RegionalMigrationFlowItem {
  fromPrefecture: string;
  toPrefecture: string;
  count: number;
}

export interface ResidenceAreaMarketAnalysis {
  totalCandidates: number;
  confirmedResidenceCount: number;
  unconfirmedResidenceCount: number;
  samePrefectureCount: number;
  crossPrefectureCount: number;
  residenceDistribution: ResidencePrefectureStat[];
  desiredWorkplaceRanking: DesiredPrefectureStat[];
  topMigrationFlows: RegionalMigrationFlowItem[];
}

const PREF_EXTRACT_LIST = [
  '北海道',
  '青森県', '岩手県', '宮城県', '秋田県', '山形県', '福島県',
  '茨城県', '栃木県', '群馬県', '埼玉県', '千葉県', '東京都', '神奈川県',
  '新潟県', '富山県', '石川県', '福井県', '山梨県', '長野県', '岐阜県', '静岡県', '愛知県',
  '三重県', '滋賀県', '京都府', '大阪府', '兵庫県', '奈良県', '和歌山県',
  '鳥取県', '島根県', '岡山県', '広島県', '山口県',
  '徳島県', '香川県', '愛媛県', '高知県',
  '福岡県', '佐賀県', '長崎県', '熊本県', '大分県', '宮崎県', '鹿児島県', '沖縄県',
] as const;

const PREF_SHORT_EXTRACT: Array<[string, string]> = PREF_EXTRACT_LIST.map((p) => [
  p.replace(/[都道府県]$/, ''),
  p,
]);

function extractDesiredPrefecturesList(desiredArea?: string): string[] {
  const s = String(desiredArea || '').trim();
  if (!s) return [];
  const found: string[] = [];
  for (const [shortName, fullPref] of PREF_SHORT_EXTRACT) {
    if (s.includes(fullPref) || s.includes(shortName)) {
      found.push(fullPref);
    }
  }
  return Array.from(new Set(found));
}

export function evaluateResidenceAreaMarketAnalysis(
  candidates: Candidate[]
): ResidenceAreaMarketAnalysis {
  const totalCandidates = candidates.length;
  const resCounts = new Map<string, number>();
  const desCounts = new Map<string, number>();
  const flowCounts = new Map<string, number>();

  let confirmedResidenceCount = 0;
  let unconfirmedResidenceCount = 0;
  let samePrefectureCount = 0;
  let crossPrefectureCount = 0;

  for (const c of candidates) {
    // STRICT RULE: confirmed current residence must be extracted ONLY from candidate.address (never desiredArea)
    const confirmedRes = extractConfirmedResidencePrefecture(c.address);
    if (confirmedRes) {
      confirmedResidenceCount += 1;
      resCounts.set(confirmedRes, (resCounts.get(confirmedRes) || 0) + 1);
    } else {
      unconfirmedResidenceCount += 1;
    }

    const desiredPrefs = extractDesiredPrefecturesList(c.desiredArea);
    if (desiredPrefs.length > 0) {
      for (const dp of desiredPrefs) {
        desCounts.set(dp, (desCounts.get(dp) || 0) + 1);
      }
      if (confirmedRes) {
        if (desiredPrefs.includes(confirmedRes)) {
          samePrefectureCount += 1;
        } else {
          crossPrefectureCount += 1;
          for (const dp of desiredPrefs) {
            const flowKey = `${confirmedRes}→${dp}`;
            flowCounts.set(flowKey, (flowCounts.get(flowKey) || 0) + 1);
          }
        }
      }
    }
  }

  const safeTotal = totalCandidates || 1;
  const residenceDistribution: ResidencePrefectureStat[] = Array.from(resCounts.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([prefecture, count]) => ({
      prefecture,
      count,
      pct: Math.round((count / safeTotal) * 100),
    }));

  if (unconfirmedResidenceCount > 0) {
    residenceDistribution.push({
      prefecture: '❓ 現在地未確認（未記入）',
      count: unconfirmedResidenceCount,
      pct: Math.round((unconfirmedResidenceCount / safeTotal) * 100),
      isUnconfirmed: true,
    });
  }

  const desiredWorkplaceRanking: DesiredPrefectureStat[] = Array.from(desCounts.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([prefecture, count]) => ({
      prefecture,
      count,
      pct: Math.round((count / safeTotal) * 100),
    }));

  const topMigrationFlows: RegionalMigrationFlowItem[] = Array.from(flowCounts.entries())
    .sort((a, b) => b[1] - a[1])
    .slice(0, 8)
    .map(([key, count]) => {
      const [fromPrefecture, toPrefecture] = key.split('→');
      return { fromPrefecture, toPrefecture, count };
    });

  return {
    totalCandidates,
    confirmedResidenceCount,
    unconfirmedResidenceCount,
    samePrefectureCount,
    crossPrefectureCount,
    residenceDistribution,
    desiredWorkplaceRanking,
    topMigrationFlows,
  };
}

// ============================================================================
// MULTI-LEVEL REPORT PERIOD FILTER (日・月・四半期・半期・年間) & 月別推移サマリー
// ============================================================================

export type ReportPeriodPreset =
  | 'all'
  | 'this_week'
  | 'this_month'
  | 'last_month'
  | 'last_3m'
  | 'last_6m'
  | 'this_year'
  | 'last_year'
  | 'custom_month'
  | 'custom_date';

export interface ReportPeriodRange {
  preset: ReportPeriodPreset;
  startYmd: string; // empty string if 'all'
  endYmd: string; // empty string if 'all'
  isAll: boolean;
  monthCount: number;
  labelJa: string;
  labelVi: string;
}

export interface MonthlyTrendSummaryRow {
  monthYm: string;
  registeredCount: number;
  mendanCount: number;
  proposedCount: number;
  interviewCount: number;
  naiteiCount: number;
  joinedCount: number;
  resignedCount: number;
}

export interface MultiMetricPeriodReport {
  range: ReportPeriodRange;
  registeredCount: number;
  mendanCount: number;
  proposedCount: number;
  interviewCount: number;
  naiteiCount: number;
  joinedCount: number;
  resignedCount: number;
  preProposalClosedCount: number;
  postMendanUnproposableCount: number;
  monthlyRows: MonthlyTrendSummaryRow[];
  shouldShowMonthlyTable: boolean;
}

function getLastDayOfMonthYmd(ym: string): string {
  const m = ym.match(/^(\d{4})-(\d{2})$/);
  if (!m) return `${ym}-28`;
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const last = new Date(Date.UTC(y, mo, 0)).getUTCDate();
  return `${y}-${String(mo).padStart(2, '0')}-${String(last).padStart(2, '0')}`;
}

export function shiftMonthYm(ym: string, deltaMonths: number): string {
  const m = ym.match(/^(\d{4})-(\d{2})$/);
  if (!m) return ym;
  const totalMonths = Number(m[1]) * 12 + (Number(m[2]) - 1) + deltaMonths;
  const y = Math.floor(totalMonths / 12);
  const mo = ((totalMonths % 12) + 12) % 12 + 1;
  return `${y}-${String(mo).padStart(2, '0')}`;
}

function enumerateMonthRange(startYmd: string, endYmd: string): string[] {
  if (!startYmd || !endYmd || startYmd > endYmd) return [];
  const startYm = startYmd.slice(0, 7);
  const endYm = endYmd.slice(0, 7);
  const list: string[] = [];
  let cur = startYm;
  for (let i = 0; i < 60; i++) {
    list.push(cur);
    if (cur >= endYm) break;
    cur = shiftMonthYm(cur, 1);
  }
  return list;
}

function formatJaFullDate(ymd: string): string {
  const m = ymd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return ymd;
  return `${m[1]}年${m[2]}月${m[3]}日`;
}

export function resolveReportPeriodRange(params: {
  preset: ReportPeriodPreset;
  customStartMonth?: string;
  customEndMonth?: string;
  customStartDate?: string;
  customEndDate?: string;
  todayYmd?: string;
}): ReportPeriodRange {
  const {
    preset,
    customStartMonth = '',
    customEndMonth = '',
    customStartDate = '',
    customEndDate = '',
    todayYmd = getJstTodayYmd(),
  } = params;

  if (preset === 'all') {
    return {
      preset,
      startYmd: '',
      endYmd: '',
      isAll: true,
      monthCount: 0,
      labelJa: '集計期間：全期間',
      labelVi: 'Kỳ báo cáo: Toàn thời gian',
    };
  }

  const currentYm = todayYmd.slice(0, 7);
  const currentYear = Number(todayYmd.slice(0, 4)) || 2026;
  let startYmd = todayYmd;
  let endYmd = todayYmd;

  if (preset === 'this_week') {
    const [yy, mm, dd] = todayYmd.split('-').map(Number);
    const utcDt = new Date(Date.UTC(yy, mm - 1, dd));
    const dow = utcDt.getUTCDay(); // 0 Sun .. 6 Sat
    const diffToMon = dow === 0 ? -6 : 1 - dow;
    const monDt = new Date(utcDt.getTime() + diffToMon * 86400000);
    const sunDt = new Date(monDt.getTime() + 6 * 86400000);
    startYmd = monDt.toISOString().slice(0, 10);
    endYmd = sunDt.toISOString().slice(0, 10);
  } else if (preset === 'this_month') {
    startYmd = `${currentYm}-01`;
    endYmd = getLastDayOfMonthYmd(currentYm);
  } else if (preset === 'last_month') {
    const prevYm = shiftMonthYm(currentYm, -1);
    startYmd = `${prevYm}-01`;
    endYmd = getLastDayOfMonthYmd(prevYm);
  } else if (preset === 'last_3m') {
    const startYm = shiftMonthYm(currentYm, -2);
    startYmd = `${startYm}-01`;
    endYmd = getLastDayOfMonthYmd(currentYm);
  } else if (preset === 'last_6m') {
    const startYm = shiftMonthYm(currentYm, -5);
    startYmd = `${startYm}-01`;
    endYmd = getLastDayOfMonthYmd(currentYm);
  } else if (preset === 'this_year') {
    startYmd = `${currentYear}-01-01`;
    endYmd = `${currentYear}-12-31`;
  } else if (preset === 'last_year') {
    startYmd = `${currentYear - 1}-01-01`;
    endYmd = `${currentYear - 1}-12-31`;
  } else if (preset === 'custom_month') {
    const sYm = /^\d{4}-\d{2}$/.test(customStartMonth) ? customStartMonth : currentYm;
    const eYm = /^\d{4}-\d{2}$/.test(customEndMonth) ? customEndMonth : sYm;
    const [lowYm, highYm] = sYm <= eYm ? [sYm, eYm] : [eYm, sYm];
    startYmd = `${lowYm}-01`;
    endYmd = getLastDayOfMonthYmd(highYm);
  } else if (preset === 'custom_date') {
    const sD = /^\d{4}-\d{2}-\d{2}$/.test(customStartDate) ? customStartDate : `${currentYm}-01`;
    const eD = /^\d{4}-\d{2}-\d{2}$/.test(customEndDate) ? customEndDate : todayYmd;
    const [lowD, highD] = sD <= eD ? [sD, eD] : [eD, sD];
    startYmd = lowD;
    endYmd = highD;
  }

  const months = enumerateMonthRange(startYmd, endYmd);
  return {
    preset,
    startYmd,
    endYmd,
    isAll: false,
    monthCount: months.length,
    labelJa: `集計期間：${formatJaFullDate(startYmd)} 〜 ${formatJaFullDate(endYmd)}`,
    labelVi: `Kỳ báo cáo: ${startYmd} 〜 ${endYmd}`,
  };
}

function isYmdInPeriod(ymd: string, range: ReportPeriodRange): boolean {
  if (!ymd || !/^\d{4}-\d{2}-\d{2}$/.test(ymd)) return false;
  if (range.isAll) return true;
  return ymd >= range.startYmd && ymd <= range.endYmd;
}

const MENDAN_REACHED_OR_PAST_STATUSES = new Set<string>([
  '面談済み',
  '履歴書作成中',
  'オーダー開拓中（希望条件マッチ待ち）',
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
  '入社済み（他部署引継ぎ完了）',
  '他社内定・支援終了',
  '不合格',
  '面接不合格',
  '内定辞退',
  '選考中辞退',
]);

const INTERVIEW_STAGE_OR_PAST_STATUSES = new Set<string>([
  '面接調整中',
  '1次面接予定',
  '2次面接予定',
  '結果待ち',
  '内定',
  '内定承諾',
  '入社手続き中',
  '入社済み',
  '入社済み（他部署引継ぎ完了）',
  '面接不合格',
  '内定辞退',
]);

const NAITEI_OR_JOINED_STATUSES = new Set<string>([
  '内定',
  '内定承諾',
  '入社手続き中',
  '入社済み',
  '入社済み（他部署引継ぎ完了）',
]);

export function hasActualMendanForReport(c: Partial<Candidate>): boolean {
  const st = String(c.progressStatus || '').trim();
  const explicitMendanYmd = normalizeFlexibleDateToYmd(c.mendanDate);
  const explicitIvYmd = normalizeFlexibleDateToYmd(c.interviewDate);
  if (explicitMendanYmd || explicitIvYmd) return true;
  if (st === '新規相談' || st === '相談終了・未推薦（相談段階見送り）') return false;
  if (isActualProposedRecord(c)) return true;
  return MENDAN_REACHED_OR_PAST_STATUSES.has(st);
}

export function hasActualInterviewForReport(c: Partial<Candidate>): boolean {
  const st = String(c.progressStatus || '').trim();
  const explicitIvYmd = normalizeFlexibleDateToYmd(c.interviewDate);
  if (explicitIvYmd) return true;
  if (st === '新規相談') return false;
  if (INTERVIEW_STAGE_OR_PAST_STATUSES.has(st)) return true;
  if (st === '不合格' || st === '選考中辞退') {
    const ctx = `${c.memo || ''} ${c.declineReason || ''}`;
    return /(?:1次面接|2次面接|面接実施|面接後|面接不合格|面接結果)/.test(ctx);
  }
  return false;
}

export function computeCanonicalFunnelCounts(candidates: Candidate[]): {
  registeredCount: number;
  mendanCount: number;
  proposedCount: number;
  interviewCount: number;
} {
  let mendanCount = 0;
  let proposedCount = 0;
  let interviewCount = 0;
  for (const c of candidates || []) {
    if (hasActualMendanForReport(c)) mendanCount += 1;
    if (isActualProposedRecord(c)) proposedCount += 1;
    if (hasActualInterviewForReport(c)) interviewCount += 1;
  }
  return {
    registeredCount: (candidates || []).length,
    mendanCount: Math.max(mendanCount, proposedCount, interviewCount),
    proposedCount,
    interviewCount,
  };
}

function resolveCandidateRegistrationYmd(c: Candidate): string {
  const fromUpdate = normalizeFlexibleDateToYmd(c.updatedAt?.slice(0, 10));
  const fromLast = normalizeFlexibleDateToYmd(c.lastContactDate);
  const fromProp = normalizeFlexibleDateToYmd(c.proposalDate);
  // Prefer earliest reasonable record anchor if available, else lastContactDate / updatedAt
  const valid = [fromLast, fromProp, fromUpdate].filter(Boolean) as string[];
  if (valid.length === 0) return '';
  return valid.sort()[0];
}

export function filterCandidatesByPeriod(
  candidates: Candidate[],
  range: ReportPeriodRange
): Candidate[] {
  if (range.isAll) return candidates;
  return candidates.filter((c) => {
    const anchors = [
      resolveCandidateRegistrationYmd(c),
      normalizeFlexibleDateToYmd(c.mendanDate),
      normalizeFlexibleDateToYmd(c.proposalDate),
      normalizeFlexibleDateToYmd(c.interviewDate),
      normalizeFlexibleDateToYmd(c.naiteiAcceptedDate),
      normalizeFlexibleDateToYmd(c.expectedJoinDate),
      normalizeFlexibleDateToYmd(c.lastContactDate),
    ].filter(Boolean) as string[];
    return anchors.some((d) => isYmdInPeriod(d, range));
  });
}

export function filterResignationsByPeriod(
  resignations: ResignationRecord[],
  range: ReportPeriodRange
): ResignationRecord[] {
  if (range.isAll) return resignations;
  return resignations.filter((r) => {
    const ymd =
      normalizeFlexibleDateToYmd(r.resignationDate) ||
      normalizeFlexibleDateToYmd(r.lastWorkDate) ||
      normalizeFlexibleDateToYmd(r.updatedAt?.slice(0, 10));
    return isYmdInPeriod(ymd, range);
  });
}

export function evaluateMultiMetricPeriodReport(params: {
  candidates: Candidate[];
  weeklyFollowups: WeeklyFollowupRecord[];
  resignations: ResignationRecord[];
  range: ReportPeriodRange;
  todayYmd?: string;
}): MultiMetricPeriodReport {
  const {
    candidates,
    weeklyFollowups,
    resignations,
    range,
    todayYmd = getJstTodayYmd(),
  } = params;

  const monthsList = range.isAll
    ? (() => {
        const ymSet = new Set<string>();
        candidates.forEach((c) => {
          [
            resolveCandidateRegistrationYmd(c),
            normalizeFlexibleDateToYmd(c.mendanDate),
            normalizeFlexibleDateToYmd(c.proposalDate),
            normalizeFlexibleDateToYmd(c.interviewDate),
            normalizeFlexibleDateToYmd(c.naiteiAcceptedDate),
            normalizeFlexibleDateToYmd(c.expectedJoinDate),
          ].forEach((d) => {
            if (d) ymSet.add(d.slice(0, 7));
          });
        });
        resignations.forEach((r) => {
          const d = normalizeFlexibleDateToYmd(r.resignationDate) || normalizeFlexibleDateToYmd(r.lastWorkDate);
          if (d) ymSet.add(d.slice(0, 7));
        });
        if (ymSet.size === 0) ymSet.add(todayYmd.slice(0, 7));
        return Array.from(ymSet).sort();
      })()
    : enumerateMonthRange(range.startYmd, range.endYmd);

  const monthBuckets = new Map<string, MonthlyTrendSummaryRow>();
  monthsList.forEach((ym) => {
    monthBuckets.set(ym, {
      monthYm: ym,
      registeredCount: 0,
      mendanCount: 0,
      proposedCount: 0,
      interviewCount: 0,
      naiteiCount: 0,
      joinedCount: 0,
      resignedCount: 0,
    });
  });

  const bumpMonth = (ymd: string, field: keyof Omit<MonthlyTrendSummaryRow, 'monthYm'>) => {
    if (!ymd || ymd.length < 7) return;
    const ym = ymd.slice(0, 7);
    const bucket = monthBuckets.get(ym);
    if (bucket) bucket[field] += 1;
  };

  let registeredCount = 0;
  let mendanCount = 0;
  let proposedCount = 0;
  let interviewCount = 0;
  let naiteiCount = 0;
  let joinedCount = 0;
  let resignedCount = 0;
  let preProposalClosedCount = 0;
  let postMendanUnproposableCount = 0;

  const joinedKeySet = new Set<string>();

  for (const c of candidates) {
    const st = String(c.progressStatus || '').trim();
    const regYmd = resolveCandidateRegistrationYmd(c);
    if (range.isAll || isYmdInPeriod(regYmd, range)) {
      registeredCount += 1;
      bumpMonth(regYmd, 'registeredCount');
    }

    const explicitMendanYmd = normalizeFlexibleDateToYmd(c.mendanDate);
    const explicitIvYmd = normalizeFlexibleDateToYmd(c.interviewDate);
    const latestHistoryPropYmd =
      Array.isArray(c.proposalHistory) && c.proposalHistory.length > 0
        ? normalizeFlexibleDateToYmd(c.proposalHistory[c.proposalHistory.length - 1]?.date)
        : '';
    const explicitPropYmd = normalizeFlexibleDateToYmd(c.proposalDate) || latestHistoryPropYmd;
    const explicitNaiteiYmd = normalizeFlexibleDateToYmd(c.naiteiAcceptedDate);
    const explicitJoinYmd = normalizeFlexibleDateToYmd(c.expectedJoinDate);

    // 1. Mendan count: requires actual mendanDate/interviewDate or status >= 面談済み (never 新規相談 without date)
    const hasMendan = hasActualMendanForReport(c);
    const effectiveMendanYmd =
      explicitMendanYmd ||
      (hasMendan ? explicitPropYmd || explicitIvYmd || explicitNaiteiYmd || regYmd : '');
    if (hasMendan && (range.isAll || isYmdInPeriod(effectiveMendanYmd, range))) {
      mendanCount += 1;
      bumpMonth(effectiveMendanYmd, 'mendanCount');
    }

    // 2. Proposed count: 100% synchronized with 「推薦済み」 list (isActualProposedRecord)
    const isProposed = isActualProposedRecord(c);
    const effectivePropYmd =
      explicitPropYmd ||
      (isProposed ? explicitIvYmd || explicitNaiteiYmd || explicitMendanYmd || regYmd : '');
    if (isProposed && (range.isAll || isYmdInPeriod(effectivePropYmd, range))) {
      proposedCount += 1;
      bumpMonth(effectivePropYmd, 'proposedCount');
    }

    // 3. Interview count: requires actual interviewDate or status >= 面接選考中 / 面接不合格 (never 新規相談 or empty interviewDate)
    const hasInterview = hasActualInterviewForReport(c);
    const effectiveIvYmd =
      explicitIvYmd ||
      (hasInterview
        ? explicitNaiteiYmd || explicitJoinYmd || explicitPropYmd || explicitMendanYmd || regYmd
        : '');
    if (hasInterview && (range.isAll || isYmdInPeriod(effectiveIvYmd, range))) {
      interviewCount += 1;
      bumpMonth(effectiveIvYmd, 'interviewCount');
    }

    // 4. Naitei count
    const isNaiteiSt = NAITEI_OR_JOINED_STATUSES.has(st);
    const naiteiYmd =
      explicitNaiteiYmd ||
      (isNaiteiSt ? explicitJoinYmd || explicitPropYmd || explicitIvYmd || regYmd : '');
    if (isNaiteiSt && (range.isAll || isYmdInPeriod(naiteiYmd, range))) {
      naiteiCount += 1;
      bumpMonth(naiteiYmd, 'naiteiCount');
    }

    // 5. Joined count
    if (st === '入社済み' || st === '入社手続き中' || st === '入社済み（他部署引継ぎ完了）') {
      const joinYmd = explicitJoinYmd || naiteiYmd || regYmd;
      if (range.isAll || isYmdInPeriod(joinYmd, range)) {
        joinedCount += 1;
        bumpMonth(joinYmd, 'joinedCount');
        const pk = normalizePersonNameKey(c.name || c.fbName) || c.id;
        joinedKeySet.add(pk);
      }
    }

    if (st === '相談終了・未推薦（相談段階見送り）' && (range.isAll || isYmdInPeriod(regYmd, range))) {
      preProposalClosedCount += 1;
    }
    if (
      st === '面談済・提案不可（条件不一致・終了）' &&
      (range.isAll || isYmdInPeriod(effectiveMendanYmd || regYmd, range))
    ) {
      postMendanUnproposableCount += 1;
    }
  }

  for (const wf of weeklyFollowups) {
    const pk = normalizePersonNameKey(wf.fullName || wf.fbName) || wf.id;
    if (joinedKeySet.has(pk)) continue;
    const jYmd = normalizeFlexibleDateToYmd(wf.joinDate);
    if (jYmd && isYmdInPeriod(jYmd, range)) {
      joinedCount += 1;
      bumpMonth(jYmd, 'joinedCount');
      joinedKeySet.add(pk);
    }
  }

  for (const r of resignations) {
    const rYmd =
      normalizeFlexibleDateToYmd(r.resignationDate) ||
      normalizeFlexibleDateToYmd(r.lastWorkDate) ||
      normalizeFlexibleDateToYmd(r.updatedAt?.slice(0, 10));
    if (range.isAll || isYmdInPeriod(rYmd, range)) {
      resignedCount += 1;
      bumpMonth(rYmd, 'resignedCount');
    }
  }

  const monthlyRows = Array.from(monthBuckets.values()).sort((a, b) =>
    a.monthYm.localeCompare(b.monthYm)
  );
  const shouldShowMonthlyTable =
    range.isAll ? monthlyRows.length >= 2 : range.monthCount >= 2;

  return {
    range,
    registeredCount,
    mendanCount,
    proposedCount,
    interviewCount,
    naiteiCount,
    joinedCount,
    resignedCount,
    preProposalClosedCount,
    postMendanUnproposableCount,
    monthlyRows,
    shouldShowMonthlyTable,
  };
}

export interface MetricDeltaItem {
  current: number;
  previous: number;
  diff: number;
  pctChange: number | null;
}

export interface MonthOverMonthReportComparison {
  currentYm: string;
  previousYm: string;
  currentReport: MultiMetricPeriodReport;
  previousReport: MultiMetricPeriodReport;
  deltas: {
    registeredCount: MetricDeltaItem;
    mendanCount: MetricDeltaItem;
    proposedCount: MetricDeltaItem;
    interviewCount: MetricDeltaItem;
    naiteiCount: MetricDeltaItem;
    joinedCount: MetricDeltaItem;
    resignedCount: MetricDeltaItem;
  };
}

function buildMetricDelta(current: number, previous: number): MetricDeltaItem {
  const diff = current - previous;
  const pctChange =
    previous > 0 ? Math.round(((current - previous) / previous) * 100) : null;
  return { current, previous, diff, pctChange };
}

export function resolveReportQuickMonths(todayYmd = getJstTodayYmd()): string[] {
  const currYm = todayYmd.slice(0, 7);
  const prevYm = shiftMonthYm(currYm, -1);
  const set = new Set<string>(['2026-11', '2026-12', prevYm, currYm]);
  return Array.from(set)
    .filter((ym) => /^\d{4}-\d{2}$/.test(ym))
    .sort();
}

export function computeMonthOverMonthComparison(params: {
  candidates: Candidate[];
  weeklyFollowups: WeeklyFollowupRecord[];
  resignations: ResignationRecord[];
  targetYm: string;
  todayYmd?: string;
}): MonthOverMonthReportComparison {
  const {
    candidates,
    weeklyFollowups,
    resignations,
    targetYm,
    todayYmd = getJstTodayYmd(),
  } = params;
  const cleanYm = /^\d{4}-\d{2}$/.test(targetYm) ? targetYm : todayYmd.slice(0, 7);
  const prevYm = shiftMonthYm(cleanYm, -1);

  const currRange = resolveReportPeriodRange({
    preset: 'custom_month',
    customStartMonth: cleanYm,
    customEndMonth: cleanYm,
    todayYmd,
  });
  const prevRange = resolveReportPeriodRange({
    preset: 'custom_month',
    customStartMonth: prevYm,
    customEndMonth: prevYm,
    todayYmd,
  });

  const currentReport = evaluateMultiMetricPeriodReport({
    candidates,
    weeklyFollowups,
    resignations,
    range: currRange,
    todayYmd,
  });
  const previousReport = evaluateMultiMetricPeriodReport({
    candidates,
    weeklyFollowups,
    resignations,
    range: prevRange,
    todayYmd,
  });

  return {
    currentYm: cleanYm,
    previousYm: prevYm,
    currentReport,
    previousReport,
    deltas: {
      registeredCount: buildMetricDelta(currentReport.registeredCount, previousReport.registeredCount),
      mendanCount: buildMetricDelta(currentReport.mendanCount, previousReport.mendanCount),
      proposedCount: buildMetricDelta(currentReport.proposedCount, previousReport.proposedCount),
      interviewCount: buildMetricDelta(currentReport.interviewCount, previousReport.interviewCount),
      naiteiCount: buildMetricDelta(currentReport.naiteiCount, previousReport.naiteiCount),
      joinedCount: buildMetricDelta(currentReport.joinedCount, previousReport.joinedCount),
      resignedCount: buildMetricDelta(currentReport.resignedCount, previousReport.resignedCount),
    },
  };
}

export function buildMonthlyTrendSummaryCopyText(
  report: MultiMetricPeriodReport,
  lang: 'vi' | 'jp' = 'jp',
  options?: { excludeResignation?: boolean }
): string[] {
  const excludeResignation = Boolean(options?.excludeResignation);
  const lines: string[] = [];
  if (lang === 'jp') {
    lines.push(`【${report.range.labelJa}】`);
    lines.push(
      `■ 期間実績: 登録 ${report.registeredCount}名 / 面談 ${report.mendanCount}名 / 推薦 ${report.proposedCount}名 / 面接 ${report.interviewCount}名 / 内定 ${report.naiteiCount}名 / 入社 ${report.joinedCount}名${
        excludeResignation ? '' : ` / 退職 ${report.resignedCount}名`
      }`
    );
    lines.push(
      `■ 提案前見送り内訳: 面談前見送り(相談終了) ${report.preProposalClosedCount}名 / 面談後・提案不可 ${report.postMendanUnproposableCount}名`
    );
    if (report.shouldShowMonthlyTable && report.monthlyRows.length > 0) {
      lines.push('');
      lines.push('【📊 月別推移サマリー】');
      report.monthlyRows.forEach((row) => {
        lines.push(
          `  - ${row.monthYm}: 登録 ${row.registeredCount}名 / 面談 ${row.mendanCount}名 / 推薦 ${row.proposedCount}名 / 内定 ${row.naiteiCount}名 / 入社 ${row.joinedCount}名${
            excludeResignation ? '' : ` / 退職 ${row.resignedCount}名`
          }`
        );
      });
    }
    return lines;
  }

  lines.push(`【${report.range.labelVi}】`);
  lines.push(
    `■ Thực tế kỳ này: Đăng ký ${report.registeredCount} · Mendan ${report.mendanCount} · Đề xuất ${report.proposedCount} · Phỏng vấn ${report.interviewCount} · Naitei ${report.naiteiCount} · Nhập cty ${report.joinedCount}${
      excludeResignation ? '' : ` · Nghỉ việc ${report.resignedCount}`
    }`
  );
  lines.push(
    `■ Dừng trước Teian: Trước Mendan ${report.preProposalClosedCount} · Sau Mendan không thể Teian ${report.postMendanUnproposableCount}`
  );
  if (report.shouldShowMonthlyTable && report.monthlyRows.length > 0) {
    lines.push('');
    lines.push('【📊 XU HƯỚNG TỪNG THÁNG (月別推移サマリー)】');
    report.monthlyRows.forEach((row) => {
      lines.push(
        `  - ${row.monthYm}: ĐK ${row.registeredCount} / Mendan ${row.mendanCount} / Đề xuất ${row.proposedCount} / Naitei ${row.naiteiCount} / Nhập cty ${row.joinedCount}${
          excludeResignation ? '' : ` / Nghỉ ${row.resignedCount}`
        }`
      );
    });
  }
  return lines;
}

export type NaiteiChannelSourceKey =
  | 'personal'
  | 'company'
  | 'line'
  | 'pt'
  | 'school'
  | 'other';

export interface NaiteiChannelBreakdownRow {
  key: NaiteiChannelSourceKey;
  labelJa: string;
  labelVi: string;
  barClass: string;
  totalRegistered: number;
  naiteiCount: number;
  naiteiSharePct: number;
  conversionRatePct: number;
}

export interface NaiteiPreJoinPersonItem {
  candidate: Candidate;
  displayName: string;
  companyName: string;
  progressStatus: string;
  stage: PostNaiteiStage;
  visaSubmissionDeadline: string;
  expectedJoinDate: string;
  channelKey: NaiteiChannelSourceKey;
  channelLabelJa: string;
  visaDeadlineDaysLeft: number | null;
}

export interface NaiteiPrepAndChannelAnalytics {
  totalNaiteiAchievers: number;
  totalCandidatesInScope: number;
  overallNaiteiRatePct: number;
  channelRows: NaiteiChannelBreakdownRow[];
  preJoinList: NaiteiPreJoinPersonItem[];
  stageCounts: {
    docs_prep: number;
    visa_pending: number;
    visa_approved: number;
    totalPreJoin: number;
  };
}

const NAITEI_ACHIEVED_STATUS_SET = new Set<string>([
  '内定',
  '内定承諾',
  '入社手続き中',
  '入社済み',
  '入社済み（他部署引継ぎ完了）',
]);

export function resolveCandidateChannelSourceKey(
  cand: Partial<Candidate> = {}
): NaiteiChannelSourceKey {
  if (cand._isSchool || cand.channel === 'school') return 'school';
  const ch = String(cand.channel || 'personal').trim().toLowerCase();
  if (ch === 'company') return 'company';
  if (ch === 'line') return 'line';
  if (ch === 'pt') return 'pt';
  if (ch === 'other' || ch === 'referral') return 'other';
  return 'personal';
}

const NAITEI_CHANNEL_DEFS: Array<{
  key: NaiteiChannelSourceKey;
  labelJa: string;
  labelVi: string;
  barClass: string;
}> = [
  { key: 'personal', labelJa: 'FB個人', labelVi: 'FB個人 (FB cá nhân)', barClass: 'bg-[#16A34A]' },
  { key: 'company', labelJa: 'FB会社公式', labelVi: 'FB会社公式 (FB công ty)', barClass: 'bg-sky-500' },
  { key: 'line', labelJa: 'LINE', labelVi: 'LINE', barClass: 'bg-emerald-500' },
  { key: 'pt', labelJa: 'PT提携', labelVi: 'PT提携 (Đối tác PT)', barClass: 'bg-purple-500' },
  { key: 'school', labelJa: '日本語学校', labelVi: '日本語学校 (Trường tiếng)', barClass: 'bg-indigo-500' },
  { key: 'other', labelJa: 'その他・直接紹介', labelVi: 'その他・直接紹介 (Khác/Giới thiệu)', barClass: 'bg-amber-500' },
];

export function evaluateNaiteiPrepAndChannelAnalytics(params: {
  candidates: Candidate[];
  todayYmd?: string;
}): NaiteiPrepAndChannelAnalytics {
  const { candidates, todayYmd = getJstTodayYmd() } = params;
  const regMap: Record<NaiteiChannelSourceKey, number> = {
    personal: 0,
    company: 0,
    line: 0,
    pt: 0,
    school: 0,
    other: 0,
  };
  const naiteiMap: Record<NaiteiChannelSourceKey, number> = {
    personal: 0,
    company: 0,
    line: 0,
    pt: 0,
    school: 0,
    other: 0,
  };

  let totalNaiteiAchievers = 0;
  const preJoinList: NaiteiPreJoinPersonItem[] = [];
  const stageCounts = {
    docs_prep: 0,
    visa_pending: 0,
    visa_approved: 0,
    totalPreJoin: 0,
  };

  const todayMs = (() => {
    const m = todayYmd.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return Date.now();
    return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  })();

  (candidates || []).forEach((c) => {
    const chKey = resolveCandidateChannelSourceKey(c);
    regMap[chKey] += 1;
    const st = String(c.progressStatus || '').trim();
    if (NAITEI_ACHIEVED_STATUS_SET.has(st)) {
      naiteiMap[chKey] += 1;
      totalNaiteiAchievers += 1;
    }
    if (isPreJoinNaiteiCandidate(c)) {
      const stage = resolvePostNaiteiStage(c) || 'docs_prep';
      stageCounts[stage] += 1;
      stageCounts.totalPreJoin += 1;
      const visaDeadline = normalizeFlexibleDateToYmd(c.visaSubmissionDeadline) || String(c.visaSubmissionDeadline || '').trim();
      const joinDate = normalizeFlexibleDateToYmd(c.expectedJoinDate) || String(c.expectedJoinDate || '').trim();
      let visaDeadlineDaysLeft: number | null = null;
      const dMatch = visaDeadline.match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (dMatch) {
        const dMs = Date.UTC(Number(dMatch[1]), Number(dMatch[2]) - 1, Number(dMatch[3]));
        visaDeadlineDaysLeft = Math.round((dMs - todayMs) / 86400000);
      }
      const chDef = NAITEI_CHANNEL_DEFS.find((d) => d.key === chKey) || NAITEI_CHANNEL_DEFS[0];
      preJoinList.push({
        candidate: c,
        displayName: String(c.name || c.fbName || '氏名未設定').trim(),
        companyName: String(c.naiteiCompany || getEffectiveProposedCompany(c) || '企業未設定').trim(),
        progressStatus: st,
        stage,
        visaSubmissionDeadline: visaDeadline,
        expectedJoinDate: joinDate,
        channelKey: chKey,
        channelLabelJa: chDef.labelJa,
        visaDeadlineDaysLeft,
      });
    }
  });

  const stagePriority: Record<PostNaiteiStage, number> = {
    docs_prep: 0,
    visa_pending: 1,
    visa_approved: 2,
  };
  preJoinList.sort((a, b) => {
    const sa = stagePriority[a.stage];
    const sb = stagePriority[b.stage];
    if (sa !== sb) return sa - sb;
    const da = a.visaSubmissionDeadline || a.expectedJoinDate || '9999-12-31';
    const db = b.visaSubmissionDeadline || b.expectedJoinDate || '9999-12-31';
    return da.localeCompare(db);
  });

  const channelRows: NaiteiChannelBreakdownRow[] = NAITEI_CHANNEL_DEFS.map((def) => {
    const totalRegistered = regMap[def.key];
    const naiteiCount = naiteiMap[def.key];
    const naiteiSharePct =
      totalNaiteiAchievers > 0
        ? Math.round((naiteiCount / totalNaiteiAchievers) * 1000) / 10
        : 0;
    const conversionRatePct =
      totalRegistered > 0
        ? Math.round((naiteiCount / totalRegistered) * 1000) / 10
        : 0;
    return {
      key: def.key,
      labelJa: def.labelJa,
      labelVi: def.labelVi,
      barClass: def.barClass,
      totalRegistered,
      naiteiCount,
      naiteiSharePct,
      conversionRatePct,
    };
  });

  const totalCandidatesInScope = (candidates || []).length;
  const overallNaiteiRatePct =
    totalCandidatesInScope > 0
      ? Math.round((totalNaiteiAchievers / totalCandidatesInScope) * 1000) / 10
      : 0;

  return {
    totalNaiteiAchievers,
    totalCandidatesInScope,
    overallNaiteiRatePct,
    channelRows,
    preJoinList,
    stageCounts,
  };
}

export function buildNaiteiChannelAndPrepCopyLines(
  analytics: NaiteiPrepAndChannelAnalytics,
  lang: 'vi' | 'jp' = 'jp'
): string[] {
  const lines: string[] = [];
  if (lang === 'jp') {
    lines.push(
      `【🏆 内定者の流入経路（経由チャネル別内訳 計${analytics.totalNaiteiAchievers}名／全体内定率 ${analytics.overallNaiteiRatePct}%）】`
    );
    analytics.channelRows.forEach((r) => {
      lines.push(
        `  - ${r.labelJa}: ${r.naiteiCount}名（構成比 ${r.naiteiSharePct}% ／ 登録${r.totalRegistered}名→内定転換率 ${r.conversionRatePct}%）`
      );
    });
    lines.push('');
    lines.push(
      `【🛂 内定〜入社前 進捗内訳（計${analytics.stageCounts.totalPreJoin}名）】`
    );
    POST_NAITEI_STAGE_OPTIONS.forEach((opt) => {
      const cnt = analytics.stageCounts[opt.id];
      lines.push(`  - ${opt.labelJa}: ${cnt}名`);
    });
    return lines;
  }

  lines.push(
    `【🏆 NGUỒN ỨNG VIÊN ĐẠT NAITEI (Tổng ${analytics.totalNaiteiAchievers} người / Tỷ lệ chung ${analytics.overallNaiteiRatePct}%)】`
  );
  analytics.channelRows.forEach((r) => {
    lines.push(
      `  - ${r.labelJa}: ${r.naiteiCount} người (Tỷ trọng ${r.naiteiSharePct}% / ĐK ${r.totalRegistered}→Naitei ${r.conversionRatePct}%)`
    );
  });
  lines.push('');
  lines.push(
    `【🛂 CHI TIẾT NHÓM 内定〜入社前 (Tổng ${analytics.stageCounts.totalPreJoin} người)】`
  );
  POST_NAITEI_STAGE_OPTIONS.forEach((opt) => {
    const cnt = analytics.stageCounts[opt.id];
    lines.push(`  - ${opt.labelJa}: ${cnt} người`);
  });
  return lines;
}


