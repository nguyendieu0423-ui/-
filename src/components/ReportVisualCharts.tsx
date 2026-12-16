import React from 'react';
import type { FunnelStepStat } from '../utils/kpiEvaluationHelpers';
import type {
  IndustryTrendItem,
  ResidenceAreaMarketAnalysis,
  SupplyDemandGapItem,
} from '../utils/reportAnalyticsHelpers';

// ============================================================================
// 1. 選考パイプライン・ファネル図 (4-Step Recruitment Pipeline Funnel)
// ============================================================================
export const RecruitmentFunnelChart: React.FC<{
  steps: FunnelStepStat[];
  droppedCount?: number;
  uiLang: 'vi' | 'jp';
}> = ({ steps, droppedCount, uiLang }) => {
  const isJp = uiLang === 'jp';
  // Use the 4 core sequential pipeline stages: consultation -> mendan -> proposed -> naitei_accepted
  const coreKeys = ['consultation', 'mendan', 'proposed', 'naitei_accepted'] as const;
  const stageMeta: Record<
    (typeof coreKeys)[number],
    { shortJa: string; shortVi: string; fill: string; pillBg: string; pillText: string }
  > = {
    consultation: {
      shortJa: '相談受付',
      shortVi: '相談受付 · Tiếp nhận tư vấn',
      fill: '#0F172A',
      pillBg: 'bg-slate-100',
      pillText: 'text-[#0F172A]',
    },
    mendan: {
      shortJa: '面談実施',
      shortVi: '面談実施 · Đã Mendan',
      fill: '#0284C7',
      pillBg: 'bg-sky-50',
      pillText: 'text-sky-800',
    },
    proposed: {
      shortJa: '企業推薦',
      shortVi: '企業推薦 · Tiến cử Cty',
      fill: '#0D9488',
      pillBg: 'bg-teal-50',
      pillText: 'text-teal-800',
    },
    naitei_accepted: {
      shortJa: '内定応諾',
      shortVi: '内定応諾 · Đồng ý Naitei',
      fill: '#16A34A',
      pillBg: 'bg-emerald-50',
      pillText: 'text-emerald-800',
    },
  };

  const orderedSteps = coreKeys
    .map((key) => steps.find((s) => s.key === key))
    .filter((s): s is FunnelStepStat => Boolean(s));

  const maxCount = Math.max(1, orderedSteps[0]?.count || 1);
  const droppedStep = steps.find((s) => s.key === 'dropped');
  const finalDroppedCount = droppedCount ?? droppedStep?.count ?? 0;

  // Compute narrowing trapezoid widths in SVG viewBox (0..640)
  // Top width of stage i matches bottom width of stage i-1 for a clean continuous funnel
  const widths = orderedSteps.map((s, idx) => {
    if (idx === 0) return 100;
    const rawPct = Math.round((s.count / maxCount) * 100);
    // Keep readable min-width and strictly non-increasing visual taper
    const floor = Math.max(22, 76 - idx * 18);
    return Math.max(floor, Math.min(92 - idx * 10, Math.max(rawPct, floor)));
  });

  return (
    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4">
      <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h3 className="text-sm font-bold text-[#0F172A]">
            {isJp
              ? '🔻 選考パイプライン・ファネル図（4段階転換率）'
              : '🔻 Biểu đồ Phễu tiến độ tuyển dụng（選考パイプライン 4 bước）'}
          </h3>
          <p className="text-[11px] text-[#64748B]">
            {isJp
              ? '相談受付から内定応諾までの歩留まりと各段階の転換率を可視化'
              : 'Hiển thị tỷ lệ chuyển đổi (%) thu hẹp dần từ lúc tiếp nhận tư vấn đến lúc chốt Naitei'}
          </p>
        </div>
        {finalDroppedCount > 0 && (
          <span className="rounded border border-rose-200 bg-rose-50 px-2.5 py-1 font-mono text-[11px] font-semibold text-rose-700 tabular-nums">
            {isJp
              ? `途中辞退・不通・不合格: ${finalDroppedCount}名 (${Math.round(
                  (finalDroppedCount / maxCount) * 100
                )}%)`
              : `Rớt / Từ chối / Mất LL: ${finalDroppedCount} người (${Math.round(
                  (finalDroppedCount / maxCount) * 100
                )}%)`}
          </span>
        )}
      </div>

      <div className="grid grid-cols-1 items-center gap-4 lg:grid-cols-12">
        {/* Left/Center: SVG Narrowing Trapezoid Funnel */}
        <div className="lg:col-span-7">
          <svg
            viewBox="0 0 600 228"
            className="h-auto w-full max-w-full select-none"
            role="img"
            aria-label={
              isJp ? '選考パイプラインファネル図' : 'Biểu đồ phễu tiến độ tuyển dụng 4 bước'
            }
          >
            {orderedSteps.map((step, idx) => {
              const meta = stageMeta[step.key as (typeof coreKeys)[number]];
              const topPct = widths[idx];
              const bottomPct =
                idx < orderedSteps.length - 1
                  ? widths[idx + 1]
                  : Math.max(18, widths[idx] - 10);

              const centerX = 300;
              const maxBarW = 540;
              const topHalf = (topPct / 100) * (maxBarW / 2);
              const botHalf = (bottomPct / 100) * (maxBarW / 2);
              const rowH = 48;
              const gapY = 8;
              const y1 = 6 + idx * (rowH + gapY);
              const y2 = y1 + rowH;

              const points = [
                `${centerX - topHalf},${y1}`,
                `${centerX + topHalf},${y1}`,
                `${centerX + botHalf},${y2}`,
                `${centerX - botHalf},${y2}`,
              ].join(' ');

              const labelText = meta.shortJa;
              const unit = isJp ? '名' : ' người';
              const pctText =
                idx === 0
                  ? '100%'
                  : `${step.conversionRateFromPrevPct ?? 0}%`;

              return (
                <g key={step.key}>
                  <polygon points={points} fill={meta.fill} opacity={0.94} />
                  <text
                    x={centerX}
                    y={y1 + 21}
                    textAnchor="middle"
                    fill="#FFFFFF"
                    fontSize="13"
                    fontWeight="700"
                    style={{ fontFamily: 'Inter, system-ui, sans-serif' }}
                  >
                    {labelText}（{step.count}
                    {unit} / {pctText}）
                  </text>
                  <text
                    x={centerX}
                    y={y1 + 38}
                    textAnchor="middle"
                    fill="#E2E8F0"
                    fontSize="10.5"
                    fontWeight="500"
                    style={{ fontFamily: 'ui-monospace, SFMono-Regular, monospace' }}
                  >
                    {idx === 0
                      ? isJp
                        ? '全体母数 100%'
                        : 'Tổng nguồn 100%'
                      : isJp
                      ? `前段階転換率 ${pctText} · 全体比 ${Math.round(
                          (step.count / maxCount) * 100
                        )}%`
                      : `Chuyển đổi bước trước ${pctText} · Trên tổng ${Math.round(
                          (step.count / maxCount) * 100
                        )}%`}
                  </text>
                </g>
              );
            })}
          </svg>
        </div>

        {/* Right: Step-by-Step Conversion Flow Summary */}
        <div className="space-y-2 lg:col-span-5">
          {orderedSteps.map((step, idx) => {
            const meta = stageMeta[step.key as (typeof coreKeys)[number]];
            const overallPct = Math.round((step.count / maxCount) * 100);
            const stepPct = idx === 0 ? 100 : step.conversionRateFromPrevPct ?? 0;
            return (
              <div
                key={step.key}
                className="flex items-center justify-between gap-2 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs"
              >
                <div className="flex min-w-0 items-center gap-2">
                  <span
                    className="inline-flex h-5 w-5 shrink-0 items-center justify-center rounded-full text-[10px] font-bold text-white"
                    style={{ backgroundColor: meta.fill }}
                  >
                    {idx + 1}
                  </span>
                  <div className="min-w-0">
                    <div className="truncate font-bold text-[#0F172A]">
                      {isJp ? meta.shortJa : meta.shortVi}
                    </div>
                    <div className="text-[10px] text-[#64748B]">
                      {idx === 0
                        ? isJp
                          ? '全登録母数'
                          : 'Tổng ứng viên tiếp nhận'
                        : isJp
                        ? `前段階からの転換率: ${stepPct}%`
                        : `Tỷ lệ chuyển từ bước trước: ${stepPct}%`}
                    </div>
                  </div>
                </div>
                <div className="shrink-0 text-right font-mono tabular-nums">
                  <div className="text-sm font-bold text-[#0F172A]">
                    {step.count}
                    {isJp ? '名' : ''}
                  </div>
                  <div
                    className={`inline-block rounded px-1.5 py-0.5 text-[10px] font-bold ${meta.pillBg} ${meta.pillText}`}
                  >
                    {idx === 0 ? '100%' : `${stepPct}%`} ({isJp ? '全体' : 'tổng'} {overallPct}%)
                  </div>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
};

// ============================================================================
// 2. 2つのドーナツチャート (Channel Share & Nationality Share SVG Donut Charts)
// ============================================================================
export interface DonutSlice {
  label: string;
  count: number;
  pct: number;
  color: string;
}

const SingleSvgDonutCard: React.FC<{
  title: string;
  subtitle: string;
  totalCount: number;
  unitLabel: string;
  slices: DonutSlice[];
}> = ({ title, subtitle, totalCount, unitLabel, slices }) => {
  const radius = 44;
  const cx = 60;
  const cy = 60;
  const circumference = 2 * Math.PI * radius;
  const sumCounts = slices.reduce((acc, s) => acc + s.count, 0) || 1;

  let cumulativeOffset = 0;

  return (
    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
      <div className="mb-3">
        <h3 className="text-sm font-bold text-[#0F172A]">{title}</h3>
        <p className="text-[11px] text-[#64748B]">{subtitle}</p>
      </div>

      <div className="flex flex-col items-center gap-4 sm:flex-row">
        {/* SVG Donut */}
        <div className="relative h-36 w-36 shrink-0">
          <svg viewBox="0 0 120 120" className="h-full w-full -rotate-90" role="img" aria-label={title}>
            <circle
              cx={cx}
              cy={cy}
              r={radius}
              fill="transparent"
              stroke="#F1F5F9"
              strokeWidth="18"
            />
            {totalCount > 0 &&
              slices.map((slice) => {
                if (slice.count <= 0) return null;
                const segLength = (slice.count / sumCounts) * circumference;
                const dashArray = `${segLength} ${circumference}`;
                const dashOffset = -cumulativeOffset;
                cumulativeOffset += segLength;
                return (
                  <circle
                    key={slice.label}
                    cx={cx}
                    cy={cy}
                    r={radius}
                    fill="transparent"
                    stroke={slice.color}
                    strokeWidth="18"
                    strokeDasharray={dashArray}
                    strokeDashoffset={dashOffset}
                  >
                    <title>
                      {slice.label}: {slice.count}
                      {unitLabel} ({slice.pct}%)
                    </title>
                  </circle>
                );
              })}
          </svg>
          <div className="pointer-events-none absolute inset-0 flex flex-col items-center justify-center text-center">
            <span className="font-mono text-lg font-bold leading-none text-[#0F172A] tabular-nums">
              {totalCount}
            </span>
            <span className="mt-0.5 text-[10px] font-semibold text-[#64748B]">{unitLabel}</span>
          </div>
        </div>

        {/* Legend */}
        <div className="w-full flex-1 space-y-1.5 text-xs">
          {slices.map((slice) => (
            <div
              key={slice.label}
              className="flex items-center justify-between gap-2 rounded border border-[#F1F5F9] bg-[#F8FAFC] px-2.5 py-1.5"
            >
              <span className="flex min-w-0 items-center gap-2 font-semibold text-[#0F172A]">
                <span
                  className="inline-block h-2.5 w-2.5 shrink-0 rounded-full"
                  style={{ backgroundColor: slice.color }}
                />
                <span className="truncate">{slice.label}</span>
              </span>
              <span className="shrink-0 font-mono font-bold text-[#0F172A] tabular-nums">
                {slice.count}
                {unitLabel}{' '}
                <span className="text-emerald-700">({slice.pct}%)</span>
              </span>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};

export const SourceAndNationalityDonuts: React.FC<{
  channelSlices: DonutSlice[];
  nationalitySlices: DonutSlice[];
  totalCandidates: number;
  uiLang: 'vi' | 'jp';
}> = ({ channelSlices, nationalitySlices, totalCandidates, uiLang }) => {
  const isJp = uiLang === 'jp';
  const unit = isJp ? '名' : ' UV';

  return (
    <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
      <SingleSvgDonutCard
        title={isJp ? '🍩 流入チャネル別 構成比' : '🍩 Tỷ trọng Nguồn ứng viên (Kênh)'}
        subtitle={
          isJp
            ? 'FB個人・FB会社公式・日本語学校・PT提携・LINE別割合'
            : 'Phân bổ thực tế theo FB個人 · Fanpage cty · Trường tiếng · PT · LINE'
        }
        totalCount={totalCandidates}
        unitLabel={unit}
        slices={channelSlices}
      />
      <SingleSvgDonutCard
        title={isJp ? '🌍 国籍別 構成比' : '🌍 Tỷ trọng Quốc tịch ứng viên'}
        subtitle={
          isJp
            ? '主要国籍（上位3カ国＋その他）の割合を即時集計'
            : 'Tỷ lệ các quốc tịch chính (Top 3 + Khác) trên tổng hồ sơ'
        }
        totalCount={totalCandidates}
        unitLabel={unit}
        slices={nationalitySlices}
      />
    </div>
  );
};

// ============================================================================
// 3. 前月 vs 今月 職種別トレンド比較グラフ (Grouped Dual-Bar SVG Chart)
// ============================================================================
const CORE_TREND_INDUSTRIES = [
  '外食業',
  '介護',
  '宿泊',
  'ビルクリーニング',
  '飲食料品製造業',
  '物流倉庫',
];

export const IndustryMomComparisonChart: React.FC<{
  industryTrends: IndustryTrendItem[];
  currentMonthYm: string;
  prevMonthYm: string;
  uiLang: 'vi' | 'jp';
}> = ({ industryTrends, currentMonthYm, prevMonthYm, uiLang }) => {
  const isJp = uiLang === 'jp';
  const trendByInd = new Map<string, IndustryTrendItem>();
  industryTrends.forEach((item) => {
    trendByInd.set(item.industry, item);
  });

  // Always include the 6 core industries in clear order, plus any extra top industry if active
  const orderedNames = [...CORE_TREND_INDUSTRIES];
  industryTrends.forEach((item) => {
    if (!orderedNames.includes(item.industry) && orderedNames.length < 7 && (item.currentMonthCount > 0 || item.prevMonthCount > 0)) {
      orderedNames.push(item.industry);
    }
  });

  const rows = orderedNames.map((name) => {
    const found = trendByInd.get(name);
    const prev = found?.prevMonthCount ?? 0;
    const cur = found?.currentMonthCount ?? 0;
    return {
      industry: name,
      prev,
      cur,
      delta: cur - prev,
    };
  });

  const maxVal = Math.max(4, ...rows.flatMap((r) => [r.prev, r.cur]));
  const chartHeight = 160;
  const topPad = 24;
  const bottomPad = 48;
  const svgH = chartHeight + topPad + bottomPad;
  const colWidth = 96;
  const svgW = Math.max(580, rows.length * colWidth + 32);

  return (
    <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
      <div className="mb-2.5 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h4 className="text-xs font-bold text-[#0F172A]">
            {isJp
              ? `📊 前月 (${prevMonthYm}) vs 今月 (${currentMonthYm}) 職種別トレンド比較グラフ`
              : `📊 Biểu đồ So sánh Tháng trước (${prevMonthYm}) vs Tháng này (${currentMonthYm}) theo Ngành`}
          </h4>
          <p className="text-[11px] text-[#64748B]">
            {isJp
              ? '薄グレー（先月実績）と濃緑（今月実績）の2本柱で増減を直感比較'
              : 'Cột xám nhạt (Tháng trước) vs Cột xanh đậm (Tháng này) giúp nhận biết nhanh ngành đang tăng/giảm'}
          </p>
        </div>
        <div className="flex items-center gap-3 text-[11px] font-semibold">
          <span className="inline-flex items-center gap-1.5 text-[#475569]">
            <span className="inline-block h-2.5 w-2.5 rounded-sm bg-[#CBD5E1]" />
            {isJp ? '先月実績' : '先月実績 (Tháng trước)'}
          </span>
          <span className="inline-flex items-center gap-1.5 text-[#14532D]">
            <span className="inline-block h-2.5 w-2.5 rounded-sm bg-[#15803D]" />
            {isJp ? '今月実績' : '今月実績 (Tháng này)'}
          </span>
        </div>
      </div>

      <div className="overflow-x-auto">
        <svg
          viewBox={`0 0 ${svgW} ${svgH}`}
          className="h-auto min-w-[540px] w-full select-none"
          role="img"
          aria-label={
            isJp ? '前月対今月 職種別比較グラフ' : 'Biểu đồ so sánh tháng trước và tháng này theo ngành'
          }
        >
          {/* Horizontal gridlines */}
          {[0, 0.25, 0.5, 0.75, 1].map((ratio) => {
            const y = topPad + chartHeight * (1 - ratio);
            const gridVal = Math.round(maxVal * ratio);
            return (
              <g key={ratio}>
                <line
                  x1={26}
                  y1={y}
                  x2={svgW - 10}
                  y2={y}
                  stroke="#E2E8F0"
                  strokeDasharray={ratio === 0 ? undefined : '3 3'}
                />
                <text
                  x={20}
                  y={y + 3}
                  textAnchor="end"
                  fill="#94A3B8"
                  fontSize="9"
                  style={{ fontFamily: 'ui-monospace, SFMono-Regular, monospace' }}
                >
                  {gridVal}
                </text>
              </g>
            );
          })}

          {rows.map((r, idx) => {
            const groupCenter = 36 + idx * colWidth + colWidth / 2;
            const barW = 24;
            const gap = 6;
            const prevH = Math.round((r.prev / maxVal) * chartHeight);
            const curH = Math.round((r.cur / maxVal) * chartHeight);
            const prevY = topPad + chartHeight - prevH;
            const curY = topPad + chartHeight - curH;
            const prevX = groupCenter - barW - gap / 2;
            const curX = groupCenter + gap / 2;

            const shortName =
              r.industry === 'ビルクリーニング'
                ? 'ビル清掃'
                : r.industry === '飲食料品製造業'
                ? '食品製造'
                : r.industry;
            const deltaText = r.delta > 0 ? `+${r.delta}` : String(r.delta);
            const deltaColor =
              r.delta > 0 ? '#15803D' : r.delta < 0 ? '#B91C1C' : '#64748B';

            return (
              <g key={r.industry}>
                {/* Prev month bar */}
                <rect
                  x={prevX}
                  y={r.prev > 0 ? prevY : topPad + chartHeight - 2}
                  width={barW}
                  height={r.prev > 0 ? Math.max(4, prevH) : 2}
                  rx={3}
                  fill="#CBD5E1"
                />
                <text
                  x={prevX + barW / 2}
                  y={(r.prev > 0 ? prevY : topPad + chartHeight - 2) - 5}
                  textAnchor="middle"
                  fill="#64748B"
                  fontSize="10"
                  fontWeight="700"
                  style={{ fontFamily: 'ui-monospace, SFMono-Regular, monospace' }}
                >
                  {r.prev}
                </text>

                {/* Current month bar */}
                <rect
                  x={curX}
                  y={r.cur > 0 ? curY : topPad + chartHeight - 2}
                  width={barW}
                  height={r.cur > 0 ? Math.max(4, curH) : 2}
                  rx={3}
                  fill="#15803D"
                />
                <text
                  x={curX + barW / 2}
                  y={(r.cur > 0 ? curY : topPad + chartHeight - 2) - 5}
                  textAnchor="middle"
                  fill="#14532D"
                  fontSize="10"
                  fontWeight="800"
                  style={{ fontFamily: 'ui-monospace, SFMono-Regular, monospace' }}
                >
                  {r.cur}
                </text>

                {/* Industry label */}
                <text
                  x={groupCenter}
                  y={topPad + chartHeight + 16}
                  textAnchor="middle"
                  fill="#0F172A"
                  fontSize="10.5"
                  fontWeight="700"
                >
                  {shortName}
                </text>
                {/* Delta label */}
                <text
                  x={groupCenter}
                  y={topPad + chartHeight + 31}
                  textAnchor="middle"
                  fill={deltaColor}
                  fontSize="9.5"
                  fontWeight="700"
                  style={{ fontFamily: 'ui-monospace, SFMono-Regular, monospace' }}
                >
                  {isJp ? `前月比 ${deltaText}` : `Δ ${deltaText}`}
                </text>
              </g>
            );
          })}
        </svg>
      </div>
    </div>
  );
};

// ============================================================================
// 4. 求職者数 vs 募集中求人枠 需給比較チャート (Supply vs Demand Dual-Bar Chart)
// ============================================================================
export const SupplyDemandComparisonChart: React.FC<{
  gaps: SupplyDemandGapItem[];
  uiLang: 'vi' | 'jp';
  selectedIndustry?: string;
  onCopyShortageEigyo?: (gap: SupplyDemandGapItem, mode: 'standard' | 'short') => void;
}> = ({ gaps, uiLang, selectedIndustry, onCopyShortageEigyo }) => {
  const isJp = uiLang === 'jp';
  const rows = gaps.slice(0, 6);
  const maxVal = Math.max(
    1,
    ...rows.flatMap((g) => [g.candidateDemand, g.openKyujinSlots])
  );

  return (
    <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
      <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h4 className="text-xs font-bold text-[#0F172A]">
            {isJp
              ? '📊 求職者数 vs 募集中求人枠 需給比較チャート'
              : '📊 Biểu đồ Cột đôi Cung – Cầu Việc làm（求職者数 vs 募集中求人枠）'}
          </h4>
          <p className="text-[11px] text-[#64748B]">
            {isJp
              ? '求職者ニーズが求人枠を上回る不足分野を赤色アラート表示'
              : 'So sánh số ứng viên tìm việc và số slot Kyujin đang mở — tự động tô đỏ cảnh báo ngành thiếu job'}
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-3 text-[11px] font-semibold">
          <span className="inline-flex items-center gap-1.5 text-[#0F172A]">
            <span className="inline-block h-2.5 w-2.5 rounded-sm bg-[#0284C7]" />
            {isJp ? '求職者数 (名)' : 'Ứng viên cần việc (名)'}
          </span>
          <span className="inline-flex items-center gap-1.5 text-emerald-800">
            <span className="inline-block h-2.5 w-2.5 rounded-sm bg-[#16A34A]" />
            {isJp ? '募集中求人枠 (枠)' : 'Job đang tuyển (枠)'}
          </span>
          <span className="inline-flex items-center gap-1.5 text-rose-700">
            <span className="inline-block h-2.5 w-2.5 rounded-sm bg-[#E11D48]" />
            {isJp ? '求人不足アラート' : 'Cảnh báo thiếu job'}
          </span>
        </div>
      </div>

      {rows.length === 0 ? (
        <p className="py-4 text-center text-xs text-[#64748B]">
          {isJp ? '需給比較データがありません' : 'Chưa có dữ liệu cung cầu theo ngành'}
        </p>
      ) : (
        <div className="grid grid-cols-1 gap-2.5 md:grid-cols-2">
          {rows.map((g) => {
            const isShortage =
              g.status === 'need_more_jobs' ||
              (g.candidateDemand > g.openKyujinSlots && g.gap >= 3);
            const isSelected = Boolean(selectedIndustry && selectedIndustry === g.industry);
            const candWidthPct =
              g.candidateDemand > 0
                ? Math.max(6, Math.round((g.candidateDemand / maxVal) * 100))
                : 0;
            const jobWidthPct =
              g.openKyujinSlots > 0
                ? Math.max(6, Math.round((g.openKyujinSlots / maxVal) * 100))
                : 0;

            return (
              <div
                key={g.industry}
                className={`rounded-md border p-2.5 transition-colors ${
                  isShortage
                    ? 'border-rose-300 bg-rose-50/70'
                    : 'border-[#E2E8F0] bg-white'
                } ${isSelected ? 'ring-2 ring-rose-400/70' : ''}`}
              >
                <div className="mb-1.5 flex items-center justify-between gap-2">
                  <span
                    className={`text-xs font-bold ${
                      isShortage ? 'text-rose-900' : 'text-[#0F172A]'
                    }`}
                  >
                    {g.industry}
                  </span>
                  <div className="flex items-center gap-1.5">
                    <span
                      className={`font-mono text-[11px] font-bold tabular-nums ${
                        isShortage ? 'text-rose-700' : 'text-[#334155]'
                      }`}
                    >
                      {g.candidateDemand}名 vs {g.openKyujinSlots}枠
                    </span>
                    {isShortage ? (
                      <span className="rounded border border-rose-300 bg-rose-100 px-1.5 py-0.5 text-[9px] font-bold text-rose-800 whitespace-nowrap">
                        🚨 {isJp ? '求人不足' : 'Thiếu job'}
                      </span>
                    ) : g.status === 'need_more_candidates' ? (
                      <span className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[9px] font-bold text-sky-800 whitespace-nowrap">
                        {isJp ? '求人余裕' : 'Dư job'}
                      </span>
                    ) : (
                      <span className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[9px] font-bold text-emerald-700 whitespace-nowrap">
                        {isJp ? '均衡' : 'Cân bằng'}
                      </span>
                    )}
                  </div>
                </div>

                <div className="space-y-1.5 text-[10px]">
                  <div className="flex items-center gap-2">
                    <span className="w-16 shrink-0 font-semibold text-[#475569]">
                      {isJp ? '求職者数' : 'Ứng viên'}
                    </span>
                    <div className="h-3 flex-1 overflow-hidden rounded-full bg-white/80 ring-1 ring-inset ring-slate-200">
                      <div
                        style={{ width: `${candWidthPct}%` }}
                        className={`h-full rounded-full ${
                          isShortage ? 'bg-[#E11D48]' : 'bg-[#0284C7]'
                        }`}
                      />
                    </div>
                    <span className="w-10 shrink-0 text-right font-mono font-bold text-[#0F172A] tabular-nums">
                      {g.candidateDemand}名
                    </span>
                  </div>

                  <div className="flex items-center gap-2">
                    <span className="w-16 shrink-0 font-semibold text-[#475569]">
                      {isJp ? '募集中枠' : 'Slot mở'}
                    </span>
                    <div className="h-3 flex-1 overflow-hidden rounded-full bg-white/80 ring-1 ring-inset ring-slate-200">
                      <div
                        style={{ width: `${jobWidthPct}%` }}
                        className="h-full rounded-full bg-[#16A34A]"
                      />
                    </div>
                    <span className="w-10 shrink-0 text-right font-mono font-bold text-emerald-700 tabular-nums">
                      {g.openKyujinSlots}枠
                    </span>
                  </div>
                </div>

                {isShortage && onCopyShortageEigyo && (
                  <div className="mt-2 flex flex-wrap items-center gap-1.5 border-t border-rose-200/80 pt-2">
                    <button
                      type="button"
                      onClick={() => onCopyShortageEigyo(g, 'standard')}
                      className="rounded border border-rose-300 bg-white px-2 py-1 text-[10px] font-bold text-rose-800 hover:bg-rose-100 cursor-pointer"
                    >
                      📨 {isJp ? '営業グループ用・求人開拓依頼文コピー' : 'Copy tin xin Job (Chuẩn)'}
                    </button>
                    <button
                      type="button"
                      onClick={() => onCopyShortageEigyo(g, 'short')}
                      className="rounded border border-amber-300 bg-amber-50 px-2 py-1 text-[10px] font-bold text-amber-900 hover:bg-amber-100 cursor-pointer"
                    >
                      ⚡ {isJp ? '4行短縮版' : 'Bản ngắn 4 dòng'}
                    </button>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

// ============================================================================
// 5. 現在地 ＆ 希望エリア市場分析 (Confirmed Residence vs Desired Workplace)
// ============================================================================
export const ResidenceAreaMarketCard: React.FC<{
  analysis: ResidenceAreaMarketAnalysis;
  uiLang: 'vi' | 'jp';
}> = ({ analysis, uiLang }) => {
  const isJp = uiLang === 'jp';
  const confirmedList = analysis.residenceDistribution
    .filter((r) => !r.isUnconfirmed)
    .slice(0, 8);
  const unconfirmedStat = analysis.residenceDistribution.find((r) => r.isUnconfirmed);
  const desiredTop = analysis.desiredWorkplaceRanking.slice(0, 8);
  const maxRes = Math.max(1, ...confirmedList.map((r) => r.count), unconfirmedStat?.count || 0);
  const maxDes = Math.max(1, ...desiredTop.map((d) => d.count));

  return (
    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
      <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h3 className="text-sm font-bold text-[#0F172A]">
            {isJp
              ? '📍 現在地 ＆ 希望エリア市場分析（住所確認済みのみ集計）'
              : '📍 Phân tích Thị trường Nơi ở hiện tại & Khu vực mong muốn'}
          </h3>
          <p className="text-[11px] text-[#64748B]">
            {isJp
              ? '現住所欄（address）に基づく確定居住地のみを集計。未記入は「❓ 現在地未確認（未記入）」として分離表示します。'
              : 'Chỉ tính nơi ở xác thực từ trường địa chỉ hiện tại (address); hồ sơ thiếu địa chỉ tách riêng thành ❓ 現在地未確認（未記入）.'}
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2 text-[11px] font-mono tabular-nums">
          <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-semibold text-emerald-800">
            {isJp
              ? `✅ 確定住所: ${analysis.confirmedResidenceCount}名`
              : `✅ Đã rõ địa chỉ: ${analysis.confirmedResidenceCount}`}
          </span>
          <span className="rounded border border-amber-200 bg-amber-50 px-2 py-0.5 font-semibold text-amber-800">
            {isJp
              ? `❓ 未確認: ${analysis.unconfirmedResidenceCount}名`
              : `❓ Chưa rõ nơi ở: ${analysis.unconfirmedResidenceCount}`}
          </span>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4 lg:grid-cols-3">
        {/* ① 現在の居住地分布 */}
        <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
          <div className="mb-2 text-xs font-bold text-[#0F172A]">
            {isJp ? '① 現在の居住地分布（確定住所）' : '① Phân bố Nơi ở hiện tại (Đã xác thực)'}
          </div>
          <div className="space-y-1.5 text-[11px]">
            {confirmedList.length === 0 && !unconfirmedStat ? (
              <p className="text-[#64748B]">{isJp ? 'データなし' : 'Chưa có dữ liệu'}</p>
            ) : (
              <>
                {confirmedList.map((item) => (
                  <div key={item.prefecture} className="flex items-center gap-2">
                    <span className="w-20 shrink-0 truncate font-semibold text-[#334155]">
                      {item.prefecture}
                    </span>
                    <div className="h-2.5 flex-1 overflow-hidden rounded-full bg-white ring-1 ring-inset ring-slate-200">
                      <div
                        style={{ width: `${Math.max(6, Math.round((item.count / maxRes) * 100))}%` }}
                        className="h-full rounded-full bg-[#0284C7]"
                      />
                    </div>
                    <span className="w-16 shrink-0 text-right font-mono font-bold text-[#0F172A] tabular-nums">
                      {item.count} ({item.pct}%)
                    </span>
                  </div>
                ))}
                {unconfirmedStat && (
                  <div className="mt-2 flex items-center justify-between gap-2 rounded border border-amber-200 bg-amber-50 px-2 py-1 text-amber-900">
                    <span className="font-semibold">{unconfirmedStat.prefecture}</span>
                    <span className="font-mono font-bold tabular-nums">
                      {unconfirmedStat.count}
                      {isJp ? '名' : ''} ({unconfirmedStat.pct}%)
                    </span>
                  </div>
                )}
              </>
            )}
          </div>
        </div>

        {/* ② 希望勤務地ランキング */}
        <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
          <div className="mb-2 text-xs font-bold text-[#0F172A]">
            {isJp ? '② 希望勤務地ランキング（都道府県）' : '② Xếp hạng Khu vực mong muốn làm việc'}
          </div>
          <div className="space-y-1.5 text-[11px]">
            {desiredTop.length === 0 ? (
              <p className="text-[#64748B]">{isJp ? 'データなし' : 'Chưa có dữ liệu'}</p>
            ) : (
              desiredTop.map((item, idx) => (
                <div key={item.prefecture} className="flex items-center gap-2">
                  <span className="w-5 shrink-0 font-mono text-[10px] font-bold text-[#64748B]">
                    #{idx + 1}
                  </span>
                  <span className="w-16 shrink-0 truncate font-semibold text-[#334155]">
                    {item.prefecture}
                  </span>
                  <div className="h-2.5 flex-1 overflow-hidden rounded-full bg-white ring-1 ring-inset ring-slate-200">
                    <div
                      style={{ width: `${Math.max(6, Math.round((item.count / maxDes) * 100))}%` }}
                      className="h-full rounded-full bg-[#16A34A]"
                    />
                  </div>
                  <span className="w-16 shrink-0 text-right font-mono font-bold text-emerald-800 tabular-nums">
                    {item.count} ({item.pct}%)
                  </span>
                </div>
              ))
            )}
          </div>
        </div>

        {/* ③ 地域移動トレンド */}
        <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
          <div className="mb-2 text-xs font-bold text-[#0F172A]">
            {isJp ? '③ 地域移動トレンド（同一県 vs 他県移動）' : '③ Xu hướng Dịch chuyển Khu vực'}
          </div>
          <div className="mb-2.5 grid grid-cols-2 gap-2 text-center font-mono text-[11px]">
            <div className="rounded border border-emerald-200 bg-white px-2 py-1.5">
              <div className="text-[10px] font-sans font-semibold text-[#475569]">
                {isJp ? '同一都道府県希望' : 'Làm tại tỉnh đang ở'}
              </div>
              <div className="text-base font-bold text-emerald-700 tabular-nums">
                {analysis.samePrefectureCount}
                {isJp ? '名' : ''}
              </div>
            </div>
            <div className="rounded border border-sky-200 bg-white px-2 py-1.5">
              <div className="text-[10px] font-sans font-semibold text-[#475569]">
                {isJp ? '他県へ転居希望' : 'Muốn chuyển sang tỉnh khác'}
              </div>
              <div className="text-base font-bold text-sky-700 tabular-nums">
                {analysis.crossPrefectureCount}
                {isJp ? '名' : ''}
              </div>
            </div>
          </div>

          <div className="space-y-1 text-[11px]">
            <div className="text-[10px] font-bold text-[#64748B]">
              {isJp ? '主な転居希望ルート:' : 'Tuyến dịch chuyển phổ biến:'}
            </div>
            {analysis.topMigrationFlows.length === 0 ? (
              <p className="text-[#64748B]">
                {isJp ? '確定住所・希望地の組合せデータ待ち' : 'Chưa đủ cặp địa chỉ hiện tại → tỉnh mong muốn'}
              </p>
            ) : (
              analysis.topMigrationFlows.slice(0, 5).map((flow) => (
                <div
                  key={`${flow.fromPrefecture}-${flow.toPrefecture}`}
                  className="flex items-center justify-between rounded border border-[#E2E8F0] bg-white px-2 py-1"
                >
                  <span className="font-semibold text-[#334155]">
                    {flow.fromPrefecture} → {flow.toPrefecture}
                  </span>
                  <span className="font-mono font-bold text-sky-700 tabular-nums">
                    {flow.count}
                    {isJp ? '名' : ''}
                  </span>
                </div>
              ))
            )}
          </div>
        </div>
      </div>
    </div>
  );
};

