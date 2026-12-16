import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  Award,
  Calculator,
  CheckCircle2,
  Copy,
  RotateCcw,
  Settings,
  Target,
  TrendingUp,
  UserCheck,
} from 'lucide-react';
import type {
  Candidate,
  KpiEvaluationSettings,
  KpiMonthlyTargetMap,
  MainTabId,
  WeeklyFollowupRecord,
} from '../types/crm';
import type { UiLang } from '../i18n/crmTranslations';
import { getJstTodayYmd } from '../utils/resignationHelpers';
import { copyTextSafely } from '../utils/crmHelpers';
import {
  buildMonthlyKpiReportCopyText,
  evaluateMonthlyKpi,
  formatKpiPts,
  getChannelWeightPoints,
  KPI_CHANNEL_WEIGHTS,
  type KpiChannelGroup,
} from '../utils/kpiEvaluationHelpers';
import { RecruitmentFunnelChart } from './ReportVisualCharts';

interface MonthlyKpiPanelProps {
  uiLang: UiLang;
  candidates: Candidate[];
  weeklyFollowups: WeeklyFollowupRecord[];
  monthlyTargets: KpiMonthlyTargetMap;
  kpiSettings: KpiEvaluationSettings;
  selectedMonth?: string;
  onSelectMonth?: (monthYm: string) => void;
  onUpdateMonthlyTarget: (monthYm: string, targetPoints: number) => void;
  onUpdateKpiSettings: (next: KpiEvaluationSettings) => void;
  onResetKpiSettings: () => void;
  onUpdateCandidateAcceptedDate: (candidate: Candidate, acceptedDateYmd: string) => void;
  onOpenCandidateProfile?: (candidate: Candidate) => void;
  onJumpToTab?: (tab: MainTabId) => void;
  onNotify: (msg: string) => void;
}

export const MonthlyKpiPanel: React.FC<MonthlyKpiPanelProps> = ({
  uiLang,
  candidates,
  weeklyFollowups,
  monthlyTargets,
  kpiSettings,
  selectedMonth: controlledSelectedMonth,
  onSelectMonth,
  onUpdateMonthlyTarget,
  onUpdateKpiSettings,
  onResetKpiSettings,
  onUpdateCandidateAcceptedDate,
  onOpenCandidateProfile,
  onJumpToTab,
  onNotify,
}) => {
  const isJp = uiLang === 'jp';
  const todayYmd = getJstTodayYmd();
  const currentYm = todayYmd.slice(0, 7);

  const [internalSelectedMonth, setInternalSelectedMonth] = useState<string>(currentYm);
  const selectedMonth = controlledSelectedMonth || internalSelectedMonth;
  const setSelectedMonth = (nextYm: string) => {
    setInternalSelectedMonth(nextYm);
    onSelectMonth?.(nextYm);
  };
  const [settingsOpen, setSettingsOpen] = useState<boolean>(false);
  const [simPersonal, setSimPersonal] = useState<number>(0);
  const [simReferral, setSimReferral] = useState<number>(0);
  const [simCompanySns, setSimCompanySns] = useState<number>(0);
  const [showAllMonthEntries, setShowAllMonthEntries] = useState<boolean>(false);

  const report = useMemo(
    () =>
      evaluateMonthlyKpi({
        candidates,
        weeklyFollowups,
        monthYm: selectedMonth,
        customTargets: monthlyTargets,
        kpiSettings,
        todayYmd,
      }),
    [candidates, weeklyFollowups, selectedMonth, monthlyTargets, kpiSettings, todayYmd]
  );

  const liveSettings = report.settings;
  const pWeightStr = formatKpiPts(liveSettings.personalPoints);
  const rWeightStr = formatKpiPts(liveSettings.referralPoints);
  const sWeightStr = formatKpiPts(liveSettings.companySnsPtPoints);

  // Quick month presets around 2026-11, 2026-12, and current/next months
  const quickMonths = useMemo(() => {
    const base = new Set<string>(['2026-11', '2026-12', currentYm]);
    const [cy, cm] = currentYm.split('-').map(Number);
    if (Number.isFinite(cy) && Number.isFinite(cm)) {
      const nextDate = new Date(Date.UTC(cy, cm, 1));
      base.add(nextDate.toISOString().slice(0, 7));
    }
    return Array.from(base).sort();
  }, [currentYm]);

  // Interactive what-if simulated gain
  const simulatedExtraPoints =
    Math.round(
      (simPersonal * liveSettings.personalPoints +
        simReferral * liveSettings.referralPoints +
        simCompanySns * liveSettings.companySnsPtPoints) *
        10
    ) / 10;
  const simulatedProjectedPoints =
    Math.round((report.achievedPoints + simulatedExtraPoints) * 10) / 10;
  const simulatedProjectedPct =
    report.monthTarget > 0
      ? Math.round((simulatedProjectedPoints / report.monthTarget) * 100)
      : 100;

  const progressWidthPct = Math.min(100, Math.max(0, report.completionPct));
  const periodPtsBarPct = Math.min(100, Math.max(0, report.periodPointsPct));
  const periodHeadBarPct = Math.min(100, Math.max(0, report.periodHeadcountPct));

  const handleCopyKpiReport = async () => {
    const txt = buildMonthlyKpiReportCopyText(report, isJp ? 'jp' : 'vi');
    const ok = await copyTextSafely(txt);
    onNotify(
      ok
        ? isJp
          ? '📋 月別KPI評価レポートをコピーしました'
          : '📋 Đã copy báo cáo đánh giá KPI tháng'
        : isJp
        ? '⚠️ コピーに失敗しました'
        : '⚠️ Không thể copy'
    );
  };

  const visibleMonthEntries = showAllMonthEntries
    ? report.monthEntries
    : report.monthEntries.slice(0, 12);

  return (
    <div className="space-y-4 rounded-lg border border-emerald-200 bg-gradient-to-br from-emerald-50/50 via-white to-sky-50/40 p-4 shadow-[0_1px_3px_rgba(0,0,0,0.06)]">
      {/* HEADER + MONTH PICKER + MONTHLY TARGET INPUT */}
      <div className="flex flex-wrap items-start justify-between gap-3 border-b border-[#E2E8F0] pb-3">
        <div>
          <div className="flex flex-wrap items-center gap-2">
            <Award className="h-5 w-5 text-emerald-600" />
            <h2 className="text-base font-bold text-[#0F172A]">
              {isJp
                ? `🎯 月別KPI実績・パフォーマンス評価（${liveSettings.periodTargetNaitei}名 / ${liveSettings.periodTargetPoints}pt通期連動）`
                : `🎯 Đánh giá hiệu suất & KPI tháng (Quy đổi điểm Naitei ${liveSettings.periodTargetPoints}pt / ${liveSettings.periodTargetNaitei} người)`}
            </h2>
          </div>
          <div className="mt-1 flex flex-wrap items-center gap-2">
            <p className="text-xs text-[#64748B]">
              {isJp
                ? `内定応諾日ベースで自動集計：個人FB = ${pWeightStr}pt・リファーラル = ${rWeightStr}pt・会社SNS/PT = ${sWeightStr}pt`
                : `Tính điểm tự động theo Ngày đồng ý Naitei (内定応諾日): 個人FB = ${pWeightStr}pt · リファーラル = ${rWeightStr}pt · 会社SNS/PT = ${sWeightStr}pt`}
            </p>
            <button
              type="button"
              onClick={() => setSettingsOpen((prev) => !prev)}
              className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                settingsOpen
                  ? 'border-emerald-500 bg-emerald-100 text-emerald-900'
                  : 'border-[#CBD5E1] bg-white text-[#334155] hover:border-emerald-400 hover:text-emerald-700'
              }`}
            >
              <Settings className="h-3 w-3" />
              {isJp ? '⚙️ ポイント・目標設定' : '⚙️ ポイント・目標設定 (Sửa hệ số & mục tiêu)'}
            </button>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="flex flex-wrap items-center gap-1">
            {quickMonths.map((ym) => (
              <button
                key={ym}
                type="button"
                onClick={() => setSelectedMonth(ym)}
                className={`rounded-md px-2.5 py-1 font-mono text-xs font-semibold tabular-nums whitespace-nowrap shrink-0 cursor-pointer ${
                  selectedMonth === ym
                    ? 'bg-[#0F172A] text-white'
                    : 'border border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                }`}
              >
                {ym}
              </button>
            ))}
          </div>

          <input
            type="month"
            aria-label={isJp ? '対象月' : 'Chọn tháng'}
            value={selectedMonth}
            onChange={(e) => {
              if (e.target.value) setSelectedMonth(e.target.value);
            }}
            className="rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1 font-mono text-xs font-semibold text-[#0F172A]"
          />

          <label className="inline-flex items-center gap-1.5 rounded-md border border-emerald-300 bg-white px-2.5 py-1 text-xs font-semibold text-[#0F172A] whitespace-nowrap shrink-0">
            <Target className="h-3.5 w-3.5 text-emerald-600" />
            <span>{isJp ? '月間目標(pt):' : 'Mục tiêu tháng (pt):'}</span>
            <input
              type="number"
              min={0}
              max={200}
              step={0.5}
              value={report.monthTarget}
              onChange={(e) => {
                const v = Number(e.target.value);
                if (Number.isFinite(v) && v >= 0) {
                  onUpdateMonthlyTarget(selectedMonth, v);
                }
              }}
              className="w-16 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-1.5 py-0.5 text-center font-mono text-xs font-bold text-emerald-700 tabular-nums"
            />
          </label>

          <button
            type="button"
            onClick={() => void handleCopyKpiReport()}
            className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Copy className="h-3.5 w-3.5" />
            {isJp ? 'KPI評価をコピー' : 'Copy báo cáo KPI'}
          </button>
        </div>
      </div>

      {/* INLINE CUSTOM KPI WEIGHTS & ANNUAL TARGETS EDITOR */}
      {settingsOpen && (
        <div className="rounded-lg border border-emerald-300 bg-white p-3.5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#F1F5F9] pb-2">
            <div>
              <h3 className="text-xs font-bold text-[#0F172A]">
                {isJp
                  ? '⚙️ チャネル別付与ポイント・通期目標カスタム設定'
                  : '⚙️ Tùy chỉnh hệ số điểm theo kênh & mục tiêu cả năm'}
              </h3>
              <p className="text-[11px] text-[#64748B]">
                {isJp
                  ? '変更すると即座に月別ポイント・シミュレーター・上司報告用サマリーへ反映され、自動保存されます。'
                  : 'Thay đổi có hiệu lực ngay lập tức cho bảng điểm, mô phỏng KPI, báo cáo copy & tự động lưu vào Backup.'}
              </p>
            </div>
            <button
              type="button"
              onClick={() => {
                onResetKpiSettings();
                onNotify(
                  isJp
                    ? '🔄 KPIポイント・目標設定を初期値に戻しました'
                    : '🔄 Đã khôi phục hệ số điểm & mục tiêu KPI về mặc định (2.0 / 1.5 / 1.0 · 150pt / 430)'
                );
              }}
              className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-semibold text-[#334155] hover:border-rose-300 hover:bg-rose-50 hover:text-rose-700 cursor-pointer whitespace-nowrap"
            >
              <RotateCcw className="h-3 w-3" />
              {isJp ? '初期値に戻す' : '初期値に戻す (Về mặc định)'}
            </button>
          </div>

          <div className="mt-3 grid grid-cols-1 gap-2.5 sm:grid-cols-2 lg:grid-cols-5">
            <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
              <span className="text-[11px] font-semibold text-[#334155]">
                {isJp ? '個人FB (pt/名)' : '個人FB (pt/người)'}
              </span>
              <input
                type="number"
                min={0}
                max={50}
                step={0.1}
                value={liveSettings.personalPoints}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  if (Number.isFinite(val) && val >= 0) {
                    onUpdateKpiSettings({ ...liveSettings, personalPoints: val });
                  }
                }}
                className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-emerald-700 tabular-nums"
              />
            </label>

            <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
              <span className="text-[11px] font-semibold text-[#334155]">
                {isJp ? 'リファーラル (pt/名)' : 'リファーラル (pt/người)'}
              </span>
              <input
                type="number"
                min={0}
                max={50}
                step={0.1}
                value={liveSettings.referralPoints}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  if (Number.isFinite(val) && val >= 0) {
                    onUpdateKpiSettings({ ...liveSettings, referralPoints: val });
                  }
                }}
                className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-sky-700 tabular-nums"
              />
            </label>

            <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
              <span className="text-[11px] font-semibold text-[#334155]">
                {isJp ? '会社SNS・PT・学校 (pt/名)' : '会社SNS・PT・Trường tiếng (pt)'}
              </span>
              <input
                type="number"
                min={0}
                max={50}
                step={0.1}
                value={liveSettings.companySnsPtPoints}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  if (Number.isFinite(val) && val >= 0) {
                    onUpdateKpiSettings({ ...liveSettings, companySnsPtPoints: val });
                  }
                }}
                className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-indigo-700 tabular-nums"
              />
            </label>

            <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
              <span className="text-[11px] font-semibold text-[#334155]">
                {isJp ? '通期目標ポイント (pt)' : 'Mục tiêu điểm cả năm (pt)'}
              </span>
              <input
                type="number"
                min={1}
                max={10000}
                step={1}
                value={liveSettings.periodTargetPoints}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  if (Number.isFinite(val) && val > 0) {
                    onUpdateKpiSettings({ ...liveSettings, periodTargetPoints: val });
                  }
                }}
                className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-[#0F172A] tabular-nums"
              />
            </label>

            <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
              <span className="text-[11px] font-semibold text-[#334155]">
                {isJp ? '通期目標内定者数 (名)' : 'Mục tiêu người đậu cả năm'}
              </span>
              <input
                type="number"
                min={1}
                max={10000}
                step={1}
                value={liveSettings.periodTargetNaitei}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  if (Number.isFinite(val) && val > 0) {
                    onUpdateKpiSettings({ ...liveSettings, periodTargetNaitei: Math.round(val) });
                  }
                }}
                className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-[#0F172A] tabular-nums"
              />
            </label>
          </div>
        </div>
      )}

      {/* KPI SUMMARY CARDS (4-COL) */}
      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
        {/* Card 1: Selected Month Score */}
        <div className="rounded-lg border border-emerald-200 bg-white p-3.5">
          <div className="flex items-center justify-between">
            <span className="font-mono text-[10px] font-bold uppercase tracking-wider text-emerald-700">
              {isJp ? `${selectedMonth} 実績ポイント` : `Điểm KPI ${selectedMonth}`}
            </span>
            <span
              className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-bold tabular-nums ${
                report.completionPct >= 100
                  ? 'border-emerald-300 bg-emerald-50 text-emerald-700'
                  : report.completionPct >= 70
                  ? 'border-sky-300 bg-sky-50 text-sky-700'
                  : 'border-amber-300 bg-amber-50 text-amber-800'
              }`}
            >
              {report.completionPct}%
            </span>
          </div>
          <div className="mt-1 font-mono text-2xl font-bold text-[#0F172A] tabular-nums">
            {report.achievedPoints}{' '}
            <span className="text-sm font-semibold text-[#64748B]">
              / {report.monthTarget} pt
            </span>
          </div>
          <div className="mt-2 h-2 w-full overflow-hidden rounded-full bg-slate-100">
            <div
              className={`h-full rounded-full transition-all ${
                report.completionPct >= 100
                  ? 'bg-[#16A34A]'
                  : report.completionPct >= 70
                  ? 'bg-sky-500'
                  : 'bg-amber-500'
              }`}
              style={{ width: `${progressWidthPct}%` }}
            />
          </div>
          <div className="mt-1.5 text-[11px] text-[#64748B] tabular-nums">
            {isJp
              ? `内定応諾 ${report.achievedCount}名（内定提示中・未応諾 ${report.pendingOfferEntries.length}名）`
              : `${report.achievedCount} bạn đã đồng ý Naitei (Chờ chốt: ${report.pendingOfferEntries.length})`}
          </div>
        </div>

        {/* Card 2: Contribution to Period Point Goal */}
        <div className="rounded-lg border border-sky-200 bg-white p-3.5">
          <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-sky-700">
            {isJp
              ? `通期目標 ${liveSettings.periodTargetPoints}pt 進捗`
              : `Tiến độ mục tiêu ${liveSettings.periodTargetPoints}pt`}
          </div>
          <div className="mt-1 font-mono text-2xl font-bold text-[#0F172A] tabular-nums">
            {report.periodTotalPoints}{' '}
            <span className="text-sm font-semibold text-[#64748B]">
              / {liveSettings.periodTargetPoints} pt
            </span>
          </div>
          <div className="mt-2 h-2 w-full overflow-hidden rounded-full bg-slate-100">
            <div
              className="h-full rounded-full bg-sky-600 transition-all"
              style={{ width: `${periodPtsBarPct}%` }}
            />
          </div>
          <div className="mt-1.5 text-[11px] text-[#475569] tabular-nums">
            {isJp
              ? `通期達成率 ${report.periodPointsPct}% · 当月貢献度 ${report.monthContributionToPeriodPct}%`
              : `Lũy kế ${report.periodPointsPct}% · Tháng này đóng góp ${report.monthContributionToPeriodPct}%`}
          </div>
        </div>

        {/* Card 3: Annual Headcount Goal */}
        <div className="rounded-lg border border-indigo-200 bg-white p-3.5">
          <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-indigo-700">
            {isJp
              ? `来期目標内定者 ${liveSettings.periodTargetNaitei}名`
              : `Mục tiêu tổng ${liveSettings.periodTargetNaitei} Naitei`}
          </div>
          <div className="mt-1 font-mono text-2xl font-bold text-[#0F172A] tabular-nums">
            {report.periodTotalCount}{' '}
            <span className="text-sm font-semibold text-[#64748B]">
              / {liveSettings.periodTargetNaitei} {isJp ? '名' : 'người'}
            </span>
          </div>
          <div className="mt-2 h-2 w-full overflow-hidden rounded-full bg-slate-100">
            <div
              className="h-full rounded-full bg-indigo-600 transition-all"
              style={{ width: `${periodHeadBarPct}%` }}
            />
          </div>
          <div className="mt-1.5 text-[11px] text-[#475569] tabular-nums">
            {isJp
              ? `達成率 ${report.periodHeadcountPct}% · 途中辞退率 ${report.dropRatePct}%`
              : `Đạt ${report.periodHeadcountPct}% · Tỷ lệ rớt/hủy ${report.dropRatePct}%`}
          </div>
        </div>

        {/* Card 4: Channel Multiplier Breakdown */}
        <div className="rounded-lg border border-[#E2E8F0] bg-white p-3.5">
          <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-[#64748B]">
            {isJp ? `${selectedMonth} チャネル別ポイント` : `Điểm theo kênh (${selectedMonth})`}
          </div>
          <div className="mt-2 space-y-1.5 text-xs">
            {(['personal', 'referral', 'company_sns_pt'] as KpiChannelGroup[]).map((g) => {
              const meta = KPI_CHANNEL_WEIGHTS[g];
              const weightVal = getChannelWeightPoints(g, liveSettings);
              const stat = report.channelBreakdown[g];
              return (
                <div key={g} className="flex items-center justify-between gap-2">
                  <span className="truncate font-medium text-[#334155]">
                    {meta.labelJa}{' '}
                    <span className="font-mono text-[10px] text-[#64748B]">
                      ({formatKpiPts(weightVal)}pt)
                    </span>
                  </span>
                  <span className="font-mono font-bold text-[#0F172A] tabular-nums shrink-0">
                    {stat.count}
                    {isJp ? '名' : 'ng'} ={' '}
                    <span className="text-emerald-700">{stat.points}pt</span>
                  </span>
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* ROW 2: KPI SIMULATOR + 2-PART PERFORMANCE EVALUATION */}
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        {/* LEFT: MONTHLY KPI SIMULATOR */}
        <div className="rounded-lg border border-[#E2E8F0] bg-white p-4">
          <div className="flex items-center justify-between gap-2">
            <h3 className="flex items-center gap-1.5 text-sm font-bold text-[#0F172A]">
              <Calculator className="h-4 w-4 text-emerald-600" />
              {isJp
                ? '🧮 KPI達成シミュレーター（あと何名で目標達成？）'
                : '🧮 Bộ mô phỏng đạt KPI tháng (Cần chốt thêm bao nhiêu?)'}
            </h3>
            {report.simulator.remainingPoints > 0 ? (
              <span className="rounded border border-amber-300 bg-amber-50 px-2 py-0.5 font-mono text-xs font-bold text-amber-800 tabular-nums">
                {isJp
                  ? `残り ${report.simulator.remainingPoints} pt`
                  : `Còn thiếu ${report.simulator.remainingPoints} pt`}
              </span>
            ) : (
              <span className="rounded border border-emerald-300 bg-emerald-50 px-2 py-0.5 font-mono text-xs font-bold text-emerald-700 tabular-nums">
                {isJp
                  ? `目標達成済 (+${Math.round((report.achievedPoints - report.monthTarget) * 10) / 10}pt)`
                  : `Đã vượt KPI (+${Math.round((report.achievedPoints - report.monthTarget) * 10) / 10}pt)`}
              </span>
            )}
          </div>

          {report.simulator.remainingPoints > 0 ? (
            <div className="mt-3 space-y-2.5">
              <div className="grid grid-cols-3 gap-2 text-center">
                <div className="rounded-md border border-emerald-200 bg-emerald-50/70 p-2">
                  <div className="text-[11px] font-bold text-emerald-800">
                    個人FB ({pWeightStr}pt)
                  </div>
                  <div className="mt-0.5 font-mono text-lg font-bold text-[#0F172A] tabular-nums">
                    +{report.simulator.onlyPersonal}{' '}
                    <span className="text-xs font-normal">{isJp ? '名' : 'bạn'}</span>
                  </div>
                </div>
                <div className="rounded-md border border-sky-200 bg-sky-50/70 p-2">
                  <div className="text-[11px] font-bold text-sky-800">
                    リファーラル ({rWeightStr}pt)
                  </div>
                  <div className="mt-0.5 font-mono text-lg font-bold text-[#0F172A] tabular-nums">
                    +{report.simulator.onlyReferral}{' '}
                    <span className="text-xs font-normal">{isJp ? '名' : 'bạn'}</span>
                  </div>
                </div>
                <div className="rounded-md border border-indigo-200 bg-indigo-50/70 p-2">
                  <div className="text-[11px] font-bold text-indigo-800">
                    会社SNS・PT ({sWeightStr}pt)
                  </div>
                  <div className="mt-0.5 font-mono text-lg font-bold text-[#0F172A] tabular-nums">
                    +{report.simulator.onlyCompanySns}{' '}
                    <span className="text-xs font-normal">{isJp ? '名' : 'bạn'}</span>
                  </div>
                </div>
              </div>

              {report.simulator.recommendedCombos.length > 0 && (
                <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-2.5">
                  <div className="mb-1 text-[11px] font-bold text-[#334155]">
                    {isJp
                      ? '💡 おすすめ最短達成組合せパターン:'
                      : '💡 Gợi ý tổ hợp nguồn chốt nhanh nhất:'}
                  </div>
                  <ul className="space-y-1 text-xs text-[#0F172A]">
                    {report.simulator.recommendedCombos.map((combo, idx) => (
                      <li key={idx} className="flex items-center justify-between gap-2">
                        <span>• {isJp ? combo.labelJa : combo.labelVi}</span>
                        <button
                          type="button"
                          onClick={() => {
                            setSimPersonal(combo.personalCount);
                            setSimReferral(combo.referralCount);
                            setSimCompanySns(combo.companySnsCount);
                          }}
                          className="rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-[10px] font-semibold text-[#0F172A] hover:border-emerald-400 hover:text-emerald-700 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          {isJp ? '試算セット' : 'Thử ngay'}
                        </button>
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          ) : (
            <p className="mt-2.5 rounded-md border border-emerald-200 bg-emerald-50 p-2.5 text-xs font-medium text-emerald-800">
              🎉{' '}
              {isJp
                ? `${selectedMonth} の月間目標（${report.monthTarget}pt）を達成済みです。通期${liveSettings.periodTargetPoints}pt目標に向けてさらに貯金を積み上げられます！`
                : `Tháng ${selectedMonth} đã đạt mục tiêu ${report.monthTarget}pt. Tiếp tục chốt thêm để tích lũy cho mục tiêu tổng ${liveSettings.periodTargetPoints}pt!`}
            </p>
          )}

          {/* Interactive What-If Steppers */}
          <div className="mt-3 border-t border-[#E2E8F0] pt-3">
            <div className="mb-2 flex items-center justify-between text-xs">
              <span className="font-bold text-[#334155]">
                {isJp ? '🎛️ インタラクティブ試算:' : '🎛️ Giả lập cộng thêm ứng viên:'}
              </span>
              <span className="font-mono font-bold text-emerald-700 tabular-nums">
                {report.achievedPoints} + {simulatedExtraPoints} = {simulatedProjectedPoints}pt (
                {simulatedProjectedPct}%)
              </span>
            </div>
            <div className="grid grid-cols-3 gap-2 text-xs">
              <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
                <span className="text-[10px] font-semibold text-[#475569]">
                  + 個人FB ({pWeightStr}pt)
                </span>
                <input
                  type="number"
                  min={0}
                  max={50}
                  value={simPersonal}
                  onChange={(e) => setSimPersonal(Math.max(0, Math.round(Number(e.target.value))))}
                  className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-[#0F172A] tabular-nums"
                />
              </label>
              <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
                <span className="text-[10px] font-semibold text-[#475569]">
                  + リファーラル ({rWeightStr}pt)
                </span>
                <input
                  type="number"
                  min={0}
                  max={50}
                  value={simReferral}
                  onChange={(e) => setSimReferral(Math.max(0, Math.round(Number(e.target.value))))}
                  className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-[#0F172A] tabular-nums"
                />
              </label>
              <label className="flex flex-col gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2">
                <span className="text-[10px] font-semibold text-[#475569]">
                  + 会社SNS・PT ({sWeightStr}pt)
                </span>
                <input
                  type="number"
                  min={0}
                  max={50}
                  value={simCompanySns}
                  onChange={(e) =>
                    setSimCompanySns(Math.max(0, Math.round(Number(e.target.value))))
                  }
                  className="w-full rounded border border-[#CBD5E1] bg-white px-2 py-1 font-mono text-xs font-bold text-[#0F172A] tabular-nums"
                />
              </label>
            </div>
          </div>
        </div>

        {/* RIGHT: 2-PART AUTO PERFORMANCE EVALUATION (OKな点 & 改善ポイント) */}
        <div className="space-y-3 rounded-lg border border-[#E2E8F0] bg-white p-4">
          <h3 className="flex items-center gap-1.5 text-sm font-bold text-[#0F172A]">
            <TrendingUp className="h-4 w-4 text-sky-600" />
            {isJp
              ? '📝 自動パフォーマンス評価（OKな点 / 改善ポイント）'
              : '📝 Tự động đánh giá hiệu suất (Điểm tốt / Cần cải thiện)'}
          </h3>

          {/* 1. OKな点 */}
          <div className="rounded-md border border-emerald-200 bg-emerald-50/60 p-3">
            <div className="mb-1.5 flex items-center gap-1.5 text-xs font-bold text-emerald-800">
              <CheckCircle2 className="h-3.5 w-3.5" />
              {isJp ? '✅ Điểm đã làm tốt（OKな点）' : '✅ Điểm đã làm tốt（OKな点）'}
            </div>
            <ul className="space-y-1.5 text-xs leading-relaxed text-emerald-950">
              {(isJp ? report.goodPointsJa : report.goodPointsVi).map((line, i) => (
                <li key={i}>• {line}</li>
              ))}
            </ul>
          </div>

          {/* 2. 改善ポイント + Funnel Mini Bar */}
          <div className="rounded-md border border-amber-200 bg-amber-50/60 p-3">
            <div className="mb-1.5 flex items-center gap-1.5 text-xs font-bold text-amber-900">
              <AlertTriangle className="h-3.5 w-3.5" />
              {isJp
                ? '🔧 Điểm cần cải thiện（改善ポイント）'
                : '🔧 Điểm cần cải thiện（改善ポイント）'}
            </div>
            <ul className="space-y-1.5 text-xs leading-relaxed text-amber-950">
              {(isJp ? report.improvementPointsJa : report.improvementPointsVi).map((line, i) => (
                <li key={i}>• {line}</li>
              ))}
            </ul>

            {/* Funnel Step Mini Grid */}
            <div className="mt-2.5 grid grid-cols-2 gap-1.5 border-t border-amber-200/70 pt-2.5 sm:grid-cols-5">
              {report.funnelSteps.map((step) => (
                <div
                  key={step.key}
                  className="rounded border border-amber-200/80 bg-white px-2 py-1.5 text-center"
                >
                  <div className="truncate text-[10px] font-semibold text-[#475569]">
                    {isJp ? step.labelJa : step.labelVi}
                  </div>
                  <div className="mt-0.5 font-mono text-sm font-bold text-[#0F172A] tabular-nums">
                    {step.count}
                  </div>
                  {step.conversionRateFromPrevPct !== null && (
                    <div className="font-mono text-[10px] text-amber-800 tabular-nums">
                      {step.conversionRateFromPrevPct}%
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>

      {/* VISUAL FUNNEL CHART (4-STAGE PIPELINE CONVERSION) */}
      <RecruitmentFunnelChart steps={report.funnelSteps} uiLang={uiLang} />

      {/* ROW 3: MONTH NAITEI ENTRIES (WITH INLINE 内定応諾日 EDITOR) & RETENTION ALERTS */}
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        {/* Month Naitei Accepted List */}
        <div className="rounded-lg border border-[#E2E8F0] bg-white p-4">
          <div className="mb-2 flex items-center justify-between gap-2">
            <h4 className="text-xs font-bold text-[#0F172A]">
              {isJp
                ? `🏅 ${selectedMonth} の内定応諾リスト（${report.monthEntries.length}名 · ${report.achievedPoints}pt）`
                : `🏅 Danh sách đã đồng ý Naitei tháng ${selectedMonth} (${report.monthEntries.length} người · ${report.achievedPoints}pt)`}
            </h4>
            {report.monthEntries.length > 12 && (
              <button
                type="button"
                onClick={() => setShowAllMonthEntries((v) => !v)}
                className="text-[11px] font-semibold text-emerald-700 hover:underline cursor-pointer"
              >
                {showAllMonthEntries
                  ? isJp
                    ? '折りたたむ'
                    : 'Thu gọn'
                  : isJp
                  ? `全${report.monthEntries.length}名を表示`
                  : `Xem hết ${report.monthEntries.length}`}
              </button>
            )}
          </div>

          {report.monthEntries.length === 0 ? (
            <p className="rounded border border-dashed border-[#CBD5E1] p-4 text-center text-xs text-[#64748B]">
              {isJp
                ? `${selectedMonth} に内定応諾（内定承諾・入社手続き中・入社済み）の候補者はまだいません。各候補者カードで「内定応諾日」を設定すると即座に反映されます。`
                : `Chưa có ứng viên nào có Ngày đồng ý Naitei (内定応諾日) trong tháng ${selectedMonth}. Khi cập nhật trạng thái 内定承諾 hoặc chỉnh ngày ở hồ sơ, điểm KPI sẽ tự động cộng vào đây.`}
            </p>
          ) : (
            <div className="max-h-72 overflow-y-auto overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="border-b border-[#E2E8F0] text-[10px] font-semibold uppercase text-[#64748B]">
                    <th className="py-1.5 text-left">{isJp ? '氏名' : 'Ứng viên'}</th>
                    <th className="py-1.5 text-left">{isJp ? 'チャネル' : 'Kênh'}</th>
                    <th className="py-1.5 text-right">{isJp ? '点' : 'Điểm'}</th>
                    <th className="py-1.5 text-right">{isJp ? '内定応諾日' : 'Ngày đồng ý'}</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F1F5F9]">
                  {visibleMonthEntries.map((entry) => {
                    const weightMeta = KPI_CHANNEL_WEIGHTS[entry.channelGroup];
                    return (
                      <tr key={entry.candidate.id} className="hover:bg-[#F8FAFC]">
                        <td className="py-1.5 pr-2">
                          <button
                            type="button"
                            onClick={() => onOpenCandidateProfile?.(entry.candidate)}
                            className="font-semibold text-[#0F172A] hover:text-emerald-700 hover:underline text-left cursor-pointer"
                          >
                            {entry.candidate.name}
                          </button>
                          <div className="truncate text-[10px] text-[#64748B]">
                            {entry.candidate.naiteiCompany || entry.candidate.proposedCompany || '-'}
                          </div>
                        </td>
                        <td className="py-1.5 pr-2 text-[11px] font-medium text-[#334155] whitespace-nowrap">
                          {weightMeta.labelJa}
                        </td>
                        <td className="py-1.5 pr-2 text-right font-mono font-bold text-emerald-700 tabular-nums whitespace-nowrap">
                          +{entry.points.toFixed(1)}
                        </td>
                        <td className="py-1.5 text-right">
                          <input
                            type="date"
                            aria-label={`${entry.candidate.name} 内定応諾日`}
                            value={entry.acceptedDateYmd}
                            onChange={(e) => {
                              if (e.target.value) {
                                onUpdateCandidateAcceptedDate(entry.candidate, e.target.value);
                              }
                            }}
                            className="rounded border border-[#CBD5E1] bg-white px-1.5 py-0.5 font-mono text-[11px] text-[#0F172A] tabular-nums"
                          />
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}
        </div>

        {/* Retention / Under 6-Months Follow-up Warnings */}
        <div className="rounded-lg border border-[#E2E8F0] bg-white p-4">
          <div className="mb-2 flex items-center justify-between gap-2">
            <h4 className="flex items-center gap-1.5 text-xs font-bold text-[#0F172A]">
              <UserCheck className="h-3.5 w-3.5 text-rose-600" />
              {isJp
                ? `🛡️ 入社6ヶ月未満・辞退防止 要フォロー一覧（${report.retentionWarnings.length}名）`
                : `🛡️ Danh sách cần chăm giữ chân < 6 tháng / Tránh hủy Naitei (${report.retentionWarnings.length})`}
            </h4>
            {onJumpToTab && (
              <button
                type="button"
                onClick={() => onJumpToTab('weekly_followup')}
                className="text-[11px] font-semibold text-emerald-700 hover:underline cursor-pointer"
              >
                {isJp ? '週次フォローへ →' : 'Mở Follow tuần →'}
              </button>
            )}
          </div>

          {report.retentionWarnings.length === 0 ? (
            <p className="rounded border border-emerald-200 bg-emerald-50/70 p-4 text-center text-xs font-medium text-emerald-800">
              ✅{' '}
              {isJp
                ? '現在、緊急フォローが必要な定着リスク対象者・内定辞退警戒者はいません。'
                : 'Hiện tại chưa ghi nhận nhân sự nào có dấu hiệu rủi ro nghỉ sớm hoặc hủy Naitei.'}
            </p>
          ) : (
            <div className="max-h-72 space-y-2 overflow-y-auto pr-1">
              {report.retentionWarnings.slice(0, 15).map((item) => (
                <div
                  key={item.id}
                  className="flex items-start justify-between gap-2 rounded border border-amber-200 bg-amber-50/40 px-2.5 py-2 text-xs"
                >
                  <div className="min-w-0">
                    <div className="font-bold text-[#0F172A]">
                      {item.fullName}{' '}
                      <span className="font-normal text-[#64748B]">({item.companyName})</span>
                    </div>
                    <div className="mt-0.5 text-[11px] text-[#334155]">
                      {isJp ? item.reasonJa : item.reasonVi}
                    </div>
                  </div>
                  {onJumpToTab && (
                    <button
                      type="button"
                      onClick={() => onJumpToTab(item.targetTab)}
                      className="shrink-0 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[10px] font-semibold text-[#0F172A] hover:border-emerald-400 cursor-pointer whitespace-nowrap"
                    >
                      {isJp ? '対応画面へ' : 'Xử lý ngay'}
                    </button>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
