import React, { useState, useEffect, useMemo, useRef, useCallback } from 'react';
import { onAuthStateChanged, onIdTokenChanged, signOut, type User } from 'firebase/auth';
import {
  AlertTriangle,
  Bell,
  Brain,
  Calendar,
  CheckSquare,
  ChevronDown,
  ChevronRight,
  ClipboardPaste,
  Copy,
  CreditCard,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  Image as ImageIcon,
  Link2,
  MessageCircle,
  MessageSquareText,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  Square,
  Upload,
  UserPlus,
  Users,
  X,
} from 'lucide-react';
import {
  auth,
  clearCachedCalendarAccessToken,
  getCachedCalendarAccessToken,
  mapGoogleOAuthErrorToVietnamese,
  signInWithGooglePopup,
} from './lib/firebase';
import { HomePage } from './components/HomePage';
import { GeminiChatbotDrawer } from './components/GeminiChatbotDrawer';
import { ResignationTab } from './components/ResignationTab';
import { ContractChangeTab } from './components/ContractChangeTab';
import { WeeklyFollowupTab } from './components/WeeklyFollowupTab';
import { CompanyMasterModal } from './components/CompanyMasterModal';
import { NyukanPaperworkModal } from './components/NyukanPaperworkModal';
import { EigyoMessagePreviewModal } from './components/EigyoMessageComposer';
import { EigyoProposalModal } from './components/EigyoProposalModal';
import { FailureNoticeModal } from './components/FailureNoticeModal';
import { CandidateExcelImportModal } from './components/CandidateExcelImportModal';
import { MonthlyKpiPanel } from './components/MonthlyKpiPanel';
import {
  IndustryMomComparisonChart,
  ResidenceAreaMarketCard,
  SourceAndNationalityDonuts,
  SupplyDemandComparisonChart,
  type DonutSlice,
} from './components/ReportVisualCharts';
import { evaluateResidenceAreaMarketAnalysis } from './utils/reportAnalyticsHelpers';
import { exportRirekishoStandardExcel } from './utils/rirekishoExcelExporter';
import { ReplyPersonalityModal } from './components/ReplyPersonalityModal';
import {
  buildMonthlyKpiReportCopyText,
  DEFAULT_KPI_MONTHLY_TARGETS,
  DEFAULT_KPI_SETTINGS,
  evaluateMonthlyKpi,
  sanitizeKpiEvaluationSettings,
} from './utils/kpiEvaluationHelpers';
import {
  cleanCompanyMastersList,
  findMatchingCandidateForResignation,
  mergePastedResignationsPreservingExisting,
} from './utils/nyukanHelpers';
import {
  CRM_I18N,
  getCandidateDisplayName,
  getResignationDisplayName,
  isInvalidDisplayName,
  readStoredUiLang,
  saveStoredUiLang,
  type UiLang,
} from './i18n/crmTranslations';
import {
  STORAGE_KEYS,
  SECTORS,
  EMPLOYMENT_TYPES,
  INDUSTRIES,
  KAIGO_FACILITY_TYPES,
  PROGRESS_STATUSES,
  PROPOSED_NAITEI_STATUSES,
  PROPOSED_FAILED_STATUSES,
  PROPOSED_JITAI_STATUSES,
  DEFAULT_HIDDEN_CANDIDATE_STATUSES,
  JLPT_LEVELS,
  CANDIDATE_NATIONALITIES,
  INITIAL_CANDIDATES,
  INITIAL_SCHOOL_STUDENTS,
  INITIAL_KYUJINS,
  INITIAL_PT_PARTNERS,
  INITIAL_RESIGNATIONS,
} from './data/seedData';
import type {
  Candidate,
  CandidateReplyInsight,
  CandidateViewMode,
  CareFilterType,
  ChannelType,
  ContactChannelType,
  ContractChangeRecord,
  DailyFocusCompletionMap,
  DailyFocusItem,
  JitaiSubFilter,
  KpiEvaluationSettings,
  KpiMonthlyTargetMap,
  KyujinCompany,
  KyujinSlot,
  MainTabId,
  NyukanCompanyMaster,
  ProposedGroupFilter,
  PtPartner,
  RegisteredSupportOrgMaster,
  ReplyQueueStatus,
  ReplyScenario,
  ResignationExitDocKey,
  ResignationRecord,
  RirekishoDraft,
  SavedRirekishoRecord,
  WeeklyFollowupRecord,
} from './types/crm';
import {
  auditCandidatesNationalities,
  buildAnonymousJobPostText,
  buildCandidateAnonJobInviteMessage,
  buildEigyoFollowUpPresetMessage,
  buildRirekishoFallbackFromText,
  buildRirekishoStandaloneHtml,
  buildSmartReplyMessages,
  calcJapaneseAgeFromBirthDate,
  classifyProposedSubTab,
  cleanKyujinShiftTimeText,
  cleanupAndReclassifyCandidates,
  copyTextSafely,
  deduplicateAndNormalizeKyujins,
  deduplicateBackupCandidatesList,
  deduplicateCandidatesUnion,
  detectEmploymentTypeFromText,
  detectIndustryFromText,
  detectKyujinShiftType,
  detectSectorFromIndustryOrText,
  doesAreaMatchFilter,
  evaluateCandidateKyujinMatches,
  exportRirekishoToExcelFile,
  extractCandidateViaServer,
  extractCleanJobCodeToken,
  extractDeclineReason,
  extractKintoneIdAndCleanName,
  extractKyujinCaseNumber,
  extractKyujinRawTextViaServer,
  extractKyujinViaServer,
  extractNormalizedKyujinConditions,
  extractNormalizedMendanInfo,
  extractPlainTextFromLocalDocumentFile,
  extractResidenceCardAndDesignationViaServer,
  extractRirekishoTextFromLocalFile,
  extractRirekishoViaServer,
  findDuplicateCandidate,
  formatAnonymousJobCodeBadge,
  formatFriendlyAiError,
  formatPublicArea,
  generateDeterministicShortJobCode,
  JITAI_LONG_INTERVIEW_DELAY_REASON,
  JITAI_STANDARD_QUICK_REASONS,
  getDefaultEigyoFollowUpPresetForCandidate,
  getEffectiveProposedCompany,
  getEigyoProposalFollowUpDays,
  getInitialRirekishoDraftForCandidate,
  getMissingInfoForCandidate,
  getProposedWaitingDays,
  getUrgentFollowUpReason,
  getVisaExpiryBadgeMeta,
  type CandidateNationalityAuditItem,
  type EigyoFollowUpPresetId,
  isActualProposedRecord,
  isCandidateWaitingForEigyoFollowUp,
  isCleanProposedCompanyOption,
  isStale7DayProposal,
  mergeDuplicateCandidatesByName,
  migrateCandidateRecord,
  migrateLegacyData,
  normalizeBonusInfo,
  normalizeCandidateNationality,
  normalizeHousingDisplay,
  normalizeKyujinCompanyName,
  normalizeKyujinItem,
  normalizePipelineStage6,
  normalizeRirekishoHistoryRows,
  parseBackupCsvToCandidates,
  parseChatIntoUpdates,
  parseExcelFileToKyujinEntries,
  parseFlexibleDateToTimestamp,
  parseRawKyujinTextFallback,
  parseStructuredRirekishoFromText,
  recognizeCandidateImageWithTesseract,
  sanitizeJobDescriptionForCandidate,
  sanitizeOvertimeHoursText,
  buildCandidateIndustryFilterOptions,
  extractNormalizedCandidateIndustries,
  splitDesiredIndustriesSafely,
  stripKyujinPdfNoise,
  SHARED_MENDAN_BOOKING_URL,
  matchesNormalizedPhoneOrQuery,
  getEffectiveReplyQueueStatus,
  getWaitingReplyDays,
  compareCandidatesByReplyQueue,
  shouldAutoResurfacePausedCandidate,
  extractConfirmedResidencePrefecture,
  buildSingleJobCandidatePitch,
  evaluateKyujinFbPostingRotation,
  buildFbJobRecruitPostCopy,
  hasSpecificProposedCompany,
} from './utils/crmHelpers';
import {
  attachRirekishoFromLocalStore,
  compressSavedRirekishoInCandidates,
  loadCandidateCvsFromIdb,
  persistCandidatesWithIdbFallback,
  persistJsonWithQuotaCheck,
  readRirekishoStoreFromLocalStorage,
  removeRirekishoFromLocalStore,
  replaceRirekishoLocalStore,
  stripSavedRirekishoFromList,
  upsertRirekishoEntriesToLocalStore,
} from './utils/cvStorage';
import {
  buildCandidateCalendarEventDraft,
  buildContractChangeCalendarEventDraft,
  buildGoogleCalendarTemplateUrl,
  buildResignationCalendarEventDraft,
  GAS_CALENDAR_APP_SNIPPET,
  getSafeFacebookMessengerUrl,
  isValidGoogleCalendarUrl,
  normalizeFacebookPageTargetUrl,
  type CalendarEventDraft,
} from './utils/calendarHelpers';
import {
  compressImageFileToBase64,
  extractFirstImageFromClipboard,
} from './utils/imageCompression';
import {
  applyManualProtectionOnResignationSave,
  assessPostResignationExitDocs,
  assessResignationDeadline,
  buildResignationReminderMessages,
  convertResignationToCandidate,
  getJstTodayYmd,
  getResignationCompanyLabel,
  hasUnconfirmedResignationDate,
  mergeResignationIntoExistingCandidate,
  mergeResignationWithGasProtection,
  normalizeAndAutoComputeResignationDates,
  normalizeResignationNationality,
  RESIGNATION_EXIT_DOC_ITEMS,
} from './utils/resignationHelpers';
import {
  applyManualProtectionOnContractChangeSave,
  assessContractChangeDeadline,
  convertResignationToContractChangeRecord,
  getContractChangeProcedureLabel,
  hasUnconfirmedContractChangeDate,
  normalizeAndAutoComputeContractChangeDates,
} from './utils/contractChangeHelpers';
import {
  extractKyujinSalaryInfo,
  getKyujinSlotSalaryDisplayMeta,
  isKyujinSalaryMissing,
  normalizeManualKyujinSalaryInput,
} from './utils/salaryParser';
import {
  assessWeeklyMendanSchedule,
  computeWeeklyFollowupScheduleStatus,
  convertWeeklyFollowupToResignation,
  normalizeWeeklyFollowupDates,
  upsertCandidateIntoWeeklyFollowups,
  type WeeklyTransferToResignationOptions,
} from './utils/weeklyFollowupHelpers';
import {
  buildThreePillarSummaryLines,
  evaluateCandidateTrendsAndSupplyGap,
  evaluateCompanyTurnoverRanking,
  evaluateDeclineAndLeadTimeAnalytics,
  getTrendVelocityBadge,
  type CompanyTurnoverItem,
} from './utils/reportAnalyticsHelpers';
import {
  FREE_JINZAI_COMPANY_VALUE,
  assessPostInterviewOverdue24h,
  buildWeeklyIntegratedSchedule,
  getNextStepShortcuts,
  isFreeJinzaiCandidate,
  parseCandidateReplyQuickPatch,
  type EigyoProposalDraft,
  type WeeklyScheduleEventType,
} from './utils/dailySpeedupHelpers';
import {
  applyBackupRestorePlan,
  type BackupRestoreMode,
  type PreparedBackupRestoreData,
} from './utils/backupRestoreHelpers';
import {
  applyExcelImportRows,
  parseExcelOrCsvFileToWorkbookPreview,
  type ParsedExcelCandidateRow,
  type ParsedExcelWorkbookPreview,
} from './utils/excelCandidateImportHelpers';
import {
  buildSchoolNameFilterOptions,
  collectAllKnownSchoolSuggestions,
  formatGraduationDateDisplay,
  getEffectiveCandidateGraduationDate,
  getEffectiveCandidateSchoolName,
  normalizeGraduationDateValue,
  normalizeSchoolNameClean,
} from './utils/schoolInfoHelpers';

const MESSENGER_WEBHOOK_URL = 'https://fb-crm.ai.studio/api/webhooks/messenger';
const FB_PAGE_LINK_STORAGE_KEY = 'tokutei_fb_page_link_v1';
const CHANNEL_CLEANUP_VERSION_KEY = 'tokutei_crm_channel_cleanup_v2';

interface LocalSnapshotMeta {
  updatedAt: string;
  exportedAt?: string;
  revision: number;
  dirty: boolean;
  lastServerSavedAt?: string;
  lastLocalSavedAt?: string;
}

interface AutoBackupSnapshotPayload {
  updatedAt: string;
  exportedAt?: string;
  candidates?: Candidate[];
  schoolStudents?: Candidate[];
  kyujins?: KyujinCompany[];
  ptPartners?: PtPartner[];
  resignations?: ResignationRecord[];
  contractChanges?: ContractChangeRecord[];
  weeklyFollowups?: WeeklyFollowupRecord[];
  nyukanCompanyMasters?: NyukanCompanyMaster[];
  nyukanSupportOrgs?: RegisteredSupportOrgMaster[];
  kpiMonthlyTargets?: KpiMonthlyTargetMap;
  kpiSettings?: KpiEvaluationSettings;
  dailyFocusCompleted?: DailyFocusCompletionMap;
}

function parseTimestampSafeMs(iso?: string): number {
  if (!iso || typeof iso !== 'string') return 0;
  const ms = Date.parse(iso);
  return Number.isFinite(ms) ? ms : 0;
}

function computeLatestSnapshotTimestampMs(input: {
  updatedAt?: string;
  exportedAt?: string;
  lastLocalSavedAt?: string;
  candidates?: Candidate[];
  schoolStudents?: Candidate[];
  resignations?: ResignationRecord[];
  contractChanges?: ContractChangeRecord[];
  weeklyFollowups?: WeeklyFollowupRecord[];
}): number {
  let maxMs = Math.max(
    parseTimestampSafeMs(input.updatedAt),
    parseTimestampSafeMs(input.exportedAt),
    parseTimestampSafeMs(input.lastLocalSavedAt)
  );
  const scanPerson = (p?: Candidate) => {
    if (!p) return;
    const t1 = parseTimestampSafeMs(p.updatedAt);
    const t2 = parseTimestampSafeMs(p.savedRirekisho?.updatedAt);
    const t3 = parseTimestampSafeMs(p.savedRirekisho?.exportedAt);
    if (t1 > maxMs) maxMs = t1;
    if (t2 > maxMs) maxMs = t2;
    if (t3 > maxMs) maxMs = t3;
  };
  input.candidates?.forEach(scanPerson);
  input.schoolStudents?.forEach(scanPerson);
  input.resignations?.forEach((r) => {
    const t = parseTimestampSafeMs(r?.updatedAt);
    if (t > maxMs) maxMs = t;
  });
  input.contractChanges?.forEach((c) => {
    const t = parseTimestampSafeMs(c?.updatedAt);
    if (t > maxMs) maxMs = t;
  });
  input.weeklyFollowups?.forEach((w) => {
    const t = parseTimestampSafeMs(w?.updatedAt);
    if (t > maxMs) maxMs = t;
  });
  return maxMs;
}

function readSnapshotMeta(): LocalSnapshotMeta | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.SNAPSHOT_META);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<LocalSnapshotMeta>;
    if (!parsed || typeof parsed !== 'object') return null;
    return {
      updatedAt: typeof parsed.updatedAt === 'string' ? parsed.updatedAt : '',
      exportedAt: typeof parsed.exportedAt === 'string' ? parsed.exportedAt : '',
      revision: typeof parsed.revision === 'number' ? parsed.revision : 0,
      dirty: Boolean(parsed.dirty),
      lastServerSavedAt:
        typeof parsed.lastServerSavedAt === 'string' ? parsed.lastServerSavedAt : '',
      lastLocalSavedAt:
        typeof parsed.lastLocalSavedAt === 'string' ? parsed.lastLocalSavedAt : '',
    };
  } catch {
    return null;
  }
}

function writeSnapshotMeta(meta: LocalSnapshotMeta): void {
  try {
    const prev = readSnapshotMeta();
    const merged: LocalSnapshotMeta = {
      ...meta,
      exportedAt: meta.exportedAt || prev?.exportedAt || '',
    };
    localStorage.setItem(STORAGE_KEYS.SNAPSHOT_META, JSON.stringify(merged));
  } catch {
    // ignore storage quota errors
  }
}

const DELETED_TOMBSTONE_TTL_MS = 14 * 24 * 60 * 60 * 1000;

function readDeletedIdTombstones(): Record<string, number> {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.DELETED_IDS);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, number>;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
    const cutoff = Date.now() - DELETED_TOMBSTONE_TTL_MS;
    const pruned: Record<string, number> = {};
    let changed = false;
    for (const [id, ts] of Object.entries(parsed)) {
      if (id && typeof ts === 'number' && ts >= cutoff) {
        pruned[id] = ts;
      } else {
        changed = true;
      }
    }
    if (changed) {
      localStorage.setItem(STORAGE_KEYS.DELETED_IDS, JSON.stringify(pruned));
    }
    return pruned;
  } catch {
    return {};
  }
}

function addDeletedIdTombstone(id: string): void {
  if (!id) return;
  try {
    const cur = readDeletedIdTombstones();
    cur[id] = Date.now();
    localStorage.setItem(STORAGE_KEYS.DELETED_IDS, JSON.stringify(cur));
  } catch {
    // ignore storage errors
  }
}

function removeDeletedIdTombstones(ids: string[]): void {
  if (!ids || ids.length === 0) return;
  try {
    const cur = readDeletedIdTombstones();
    let changed = false;
    for (const id of ids) {
      if (id && id in cur) {
        delete cur[id];
        changed = true;
      }
    }
    if (changed) {
      localStorage.setItem(STORAGE_KEYS.DELETED_IDS, JSON.stringify(cur));
    }
  } catch {
    // ignore storage errors
  }
}

function checkHasInitialLocalCandidateStorage(): boolean {
  try {
    const meta = readSnapshotMeta();
    return Boolean(
      meta?.updatedAt ||
        meta?.lastLocalSavedAt ||
        localStorage.getItem(STORAGE_KEYS.AUTO_BACKUP_SNAPSHOT) !== null ||
        localStorage.getItem(STORAGE_KEYS.CANDIDATES) !== null ||
        localStorage.getItem(STORAGE_KEYS.SCHOOL_STUDENTS) !== null
    );
  } catch {
    return false;
  }
}

function readAutoBackupSnapshot(): AutoBackupSnapshotPayload | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.AUTO_BACKUP_SNAPSHOT);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as Partial<AutoBackupSnapshotPayload>;
    if (!parsed || typeof parsed !== 'object') return null;
    return parsed as AutoBackupSnapshotPayload;
  } catch {
    return null;
  }
}

function writeAutoBackupSnapshot(snapshot: AutoBackupSnapshotPayload): void {
  try {
    // Always keep savedRirekisho separated into tokutei_crm_rirekisho_store so auto-backup stays lightweight
    const compact: AutoBackupSnapshotPayload = {
      ...snapshot,
      candidates: snapshot.candidates ? stripSavedRirekishoFromList(snapshot.candidates) : undefined,
      schoolStudents: snapshot.schoolStudents
        ? stripSavedRirekishoFromList(snapshot.schoolStudents)
        : undefined,
    };
    const serialized = JSON.stringify(compact);
    if (serialized.length <= 2_400_000) {
      localStorage.setItem(STORAGE_KEYS.AUTO_BACKUP_SNAPSHOT, serialized);
    }
  } catch {
    // ignore localStorage quota errors
  }
}

function formatSavedClockHm(isoOrStamp?: string): string {
  if (!isoOrStamp) return '';
  const dt = new Date(isoOrStamp);
  if (Number.isNaN(dt.getTime())) return '';
  const hh = String(dt.getHours()).padStart(2, '0');
  const mm = String(dt.getMinutes()).padStart(2, '0');
  return `${hh}:${mm}`;
}

function readFallbackCandidates(): Candidate[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.CANDIDATES);
    if (saved !== null) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) {
        return attachRirekishoFromLocalStore(parsed.map(migrateCandidateRecord));
      }
    }
  } catch {
    // ignore storage parse errors
  }
  const backup = readAutoBackupSnapshot();
  if (backup && Array.isArray(backup.candidates)) {
    return attachRirekishoFromLocalStore(backup.candidates.map(migrateCandidateRecord));
  }
  return attachRirekishoFromLocalStore(INITIAL_CANDIDATES.map(migrateCandidateRecord));
}

function readFallbackSchoolStudents(): Candidate[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.SCHOOL_STUDENTS);
    if (saved !== null) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) {
        return attachRirekishoFromLocalStore(parsed.map(migrateCandidateRecord));
      }
    }
  } catch {
    // ignore storage parse errors
  }
  const backup = readAutoBackupSnapshot();
  if (backup && Array.isArray(backup.schoolStudents)) {
    return attachRirekishoFromLocalStore(backup.schoolStudents.map(migrateCandidateRecord));
  }
  return attachRirekishoFromLocalStore(INITIAL_SCHOOL_STUDENTS.map(migrateCandidateRecord));
}

function readFallbackKyujins(): KyujinCompany[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.KYUJINS);
    if (saved !== null) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) {
        return deduplicateAndNormalizeKyujins(parsed);
      }
    }
  } catch {
    // ignore storage parse errors
  }
  const backup = readAutoBackupSnapshot();
  if (backup && Array.isArray(backup.kyujins)) {
    return deduplicateAndNormalizeKyujins(backup.kyujins);
  }
  return deduplicateAndNormalizeKyujins(INITIAL_KYUJINS);
}

function readFallbackPtPartners(): PtPartner[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.PT_PARTNERS);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch {
    // ignore storage parse errors
  }
  return INITIAL_PT_PARTNERS;
}

function readFallbackResignations(): ResignationRecord[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.RESIGNATIONS);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) {
        return parsed.map((item) =>
          normalizeAndAutoComputeResignationDates({
            ...item,
            nationality: normalizeResignationNationality(item?.nationality),
          })
        );
      }
    }
  } catch {
    // ignore storage parse errors
  }
  return INITIAL_RESIGNATIONS.map((item) => normalizeAndAutoComputeResignationDates(item));
}

function readFallbackContractChanges(): ContractChangeRecord[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.CONTRACT_CHANGES);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) {
        return parsed.map((item) => normalizeAndAutoComputeContractChangeDates(item));
      }
    }
  } catch {
    // ignore storage parse errors
  }
  return [];
}

function readFallbackWeeklyFollowups(): WeeklyFollowupRecord[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.WEEKLY_FOLLOWUPS);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) {
        return parsed.map((item) => normalizeWeeklyFollowupDates(item));
      }
    }
  } catch {
    // ignore storage parse errors
  }
  return [];
}

function readFallbackDailyFocus(): DailyFocusCompletionMap {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.DAILY_FOCUS);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (parsed && typeof parsed === 'object') return parsed;
    }
  } catch {
    // ignore storage parse errors
  }
  return {};
}

function readFallbackNyukanCompanies(): NyukanCompanyMaster[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.NYUKAN_COMPANIES);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) return cleanCompanyMastersList(parsed);
    }
  } catch {
    // ignore storage parse errors
  }
  return [];
}

function readFallbackNyukanSupportOrgs(): RegisteredSupportOrgMaster[] {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.NYUKAN_SUPPORT_ORGS);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch {
    // ignore storage parse errors
  }
  return [];
}

function readFallbackKpiMonthlyTargets(): KpiMonthlyTargetMap {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.KPI_MONTHLY_TARGETS);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        return { ...DEFAULT_KPI_MONTHLY_TARGETS, ...parsed };
      }
    }
  } catch {
    // ignore storage errors
  }
  return { ...DEFAULT_KPI_MONTHLY_TARGETS };
}

function readFallbackKpiSettings(): KpiEvaluationSettings {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.KPI_SETTINGS);
    if (saved) {
      const parsed = JSON.parse(saved);
      return sanitizeKpiEvaluationSettings(parsed);
    }
  } catch {
    // ignore storage errors
  }
  return { ...DEFAULT_KPI_SETTINGS };
}

export default function App() {
  const [candidates, setCandidates] = useState<Candidate[]>(() => readFallbackCandidates());
  const [schoolStudents, setSchoolStudents] = useState<Candidate[]>(() =>
    readFallbackSchoolStudents()
  );
  const [kyujins, setKyujins] = useState<KyujinCompany[]>(() => readFallbackKyujins());
  const [ptPartners, setPtPartners] = useState<PtPartner[]>(() => readFallbackPtPartners());
  const [resignations, setResignations] = useState<ResignationRecord[]>(() =>
    readFallbackResignations()
  );
  const [contractChanges, setContractChanges] = useState<ContractChangeRecord[]>(() =>
    readFallbackContractChanges()
  );
  const [weeklyFollowups, setWeeklyFollowups] = useState<WeeklyFollowupRecord[]>(() =>
    readFallbackWeeklyFollowups()
  );
  const [nyukanCompanyMasters, setNyukanCompanyMasters] = useState<NyukanCompanyMaster[]>(() =>
    readFallbackNyukanCompanies()
  );
  const [nyukanSupportOrgs, setNyukanSupportOrgs] = useState<RegisteredSupportOrgMaster[]>(() =>
    readFallbackNyukanSupportOrgs()
  );
  const [drawerNyukanModal, setDrawerNyukanModal] = useState<{
    isOpen: boolean;
    candidate: Candidate | null;
  }>({ isOpen: false, candidate: null });
  const [drawerCompanyMasterOpen, setDrawerCompanyMasterOpen] = useState(false);
  const [dailyFocusCompleted, setDailyFocusCompleted] = useState<DailyFocusCompletionMap>(() =>
    readFallbackDailyFocus()
  );

  const [gasWriteLocked, setGasWriteLocked] = useState(true);
  const [gasWebAppUrl, setGasWebAppUrl] = useState(() => {
    try {
      return localStorage.getItem(STORAGE_KEYS.GAS_URL) || '';
    } catch {
      return '';
    }
  });
  const [isSyncingGas, setIsSyncingGas] = useState(false);

  // UI Language & Navigation & Filters
  const [uiLang, setUiLang] = useState<UiLang>(() => readStoredUiLang());
  useEffect(() => {
    saveStoredUiLang(uiLang);
  }, [uiLang]);
  const t = CRM_I18N[uiLang];

  const [activeTab, setActiveTab] = useState<MainTabId>('all');
  const [candidateViewMode, setCandidateViewMode] = useState<CandidateViewMode>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.VIEW_MODE);
      if (saved === 'card' || saved === 'list') return saved;
    } catch {
      // ignore storage errors
    }
    return 'list';
  });
  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.VIEW_MODE, candidateViewMode);
    } catch {
      // ignore storage errors
    }
  }, [candidateViewMode]);

  const [drawerCandidateId, setDrawerCandidateId] = useState<string | null>(null);
  const allPeopleCombinedRef = useRef<Candidate[]>([]);
  const [drawerSchoolNameDraft, setDrawerSchoolNameDraft] = useState('');
  const [drawerGradDateDraft, setDrawerGradDateDraft] = useState('');
  const [quickJobMatchPopup, setQuickJobMatchPopup] = useState<{
    personId: string;
    isSchool: boolean;
  } | null>(null);
  const [drawerQuickReplyText, setDrawerQuickReplyText] = useState('');
  const [quickReplyExpandedCardId, setQuickReplyExpandedCardId] = useState<string | null>(null);
  const [weeklyScheduleFilter, setWeeklyScheduleFilter] = useState<
    'all' | WeeklyScheduleEventType
  >('all');
  const [weeklyScheduleViewMode, setWeeklyScheduleViewMode] = useState<'integrated' | 'cards'>(
    'integrated'
  );
  useEffect(() => {
    setDrawerQuickReplyText('');
    if (!drawerCandidateId) {
      setDrawerSchoolNameDraft('');
      setDrawerGradDateDraft('');
      return;
    }
    const found = allPeopleCombinedRef.current.find((p) => p.id === drawerCandidateId);
    setDrawerSchoolNameDraft(found ? getEffectiveCandidateSchoolName(found) : '');
    setDrawerGradDateDraft(found ? getEffectiveCandidateGraduationDate(found) : '');
  }, [drawerCandidateId]);
  const [kpiMonthlyTargets, setKpiMonthlyTargets] = useState<KpiMonthlyTargetMap>(() =>
    readFallbackKpiMonthlyTargets()
  );
  const [kpiSettings, setKpiSettings] = useState<KpiEvaluationSettings>(() =>
    readFallbackKpiSettings()
  );
  const [dailyFocusOpenGroups, setDailyFocusOpenGroups] = useState<{
    urgent: boolean;
    visa_mendan: boolean;
    eigyo_followup: boolean;
    exit_docs: boolean;
  }>({
    urgent: true,
    visa_mendan: true,
    eigyo_followup: true,
    exit_docs: true,
  });
  const [reportViewMode, setReportViewMode] = useState<'all' | 'kpi' | 'analytics'>('all');
  const [replyDiagCandidate, setReplyDiagCandidate] = useState<{
    person: Candidate;
    isSchool: boolean;
  } | null>(null);
  const [naiteiPromptModal, setNaiteiPromptModal] = useState<{
    personId: string;
    isSchool: boolean;
    candidateName: string;
    targetStatus: string;
    naiteiCompany: string;
    naiteiAcceptedDate: string;
    expectedJoinDate: string;
    visaSubmissionDeadline: string;
  } | null>(null);
  const [jitaiPromptModal, setJitaiPromptModal] = useState<{
    personId: string;
    isSchool: boolean;
    candidateName: string;
    targetStatus: string;
    reason: string;
    waitingDays?: number | null;
    proposedCompany?: string;
  } | null>(null);
  const [kyujinConditionModal, setKyujinConditionModal] = useState<{
    companyId: string;
    slotId: string;
    companyName: string;
    excludedNationalitiesText: string;
    excludedGenders: string[];
    requiresInJapan: boolean;
    requiresTokutei: boolean;
    extraRequiredText: string;
    extraNgText: string;
  } | null>(null);

  const [searchQuery, setSearchQuery] = useState('');
  const [debouncedSearchQuery, setDebouncedSearchQuery] = useState('');
  const [candidateVisibleLimit, setCandidateVisibleLimit] = useState(25);
  const [careFilter, setCareFilter] = useState<CareFilterType>('all');
  const [statusFilter, setStatusFilter] = useState('all');
  const [industryFilter, setIndustryFilter] = useState('all');
  const [nationalityFilter, setNationalityFilter] = useState('all');
  const [proposedCompanyFilter, setProposedCompanyFilter] = useState('all');
  const [schoolNameFilter, setSchoolNameFilter] = useState('all');
  const [expandedJobMatchIds, setExpandedJobMatchIds] = useState<Record<string, boolean>>({});
  const [proposedMonthFilter, setProposedMonthFilter] = useState('all');
  const [proposedStageFilter, setProposedStageFilter] = useState<ProposedGroupFilter>('in_progress');
  const [freeJinzaiOnlyFilter, setFreeJinzaiOnlyFilter] = useState(false);
  const [eigyoWaitingOnlyFilter, setEigyoWaitingOnlyFilter] = useState(false);
  const [jitaiSubFilter, setJitaiSubFilter] = useState<JitaiSubFilter>('all');
  const [declineReasonQuery, setDeclineReasonQuery] = useState('');
  const [replyQueueFilter, setReplyQueueFilter] = useState<
    'all' | 'unsent' | 'replied' | 'waiting_reply' | 'proxy_referral'
  >('all');
  const [triageStatusFilter, setTriageStatusFilter] = useState<
    | 'all'
    | 'open_search'
    | 'paused_exam'
    | 'self_waiting'
    | 'consultation_closed'
    | 'other_accepted'
    | 'account_lost'
    | 'no_response'
    | 'declined_all'
    | 'show_all'
  >('all');
  const [candidateSortDir, setCandidateSortDir] = useState<'queue' | 'newest' | 'oldest'>('queue');
  const [residenceFilter, setResidenceFilter] = useState<string>('all');
  const [kyujinFbFilter, setKyujinFbFilter] = useState<'all' | 'never_posted' | 'not_this_week'>('all');
  const [fbPostPreviewModal, setFbPostPreviewModal] = useState<{
    company: KyujinCompany;
    slot: KyujinSlot;
    lang: 'vi' | 'jp' | 'en' | 'mm';
    text: string;
  } | null>(null);
  const [examReminderPrompt, setExamReminderPrompt] = useState<{
    personId: string;
    isSchool: boolean;
    candidateName: string;
    resumeReminderDate: string;
    note: string;
  } | null>(null);

  useEffect(() => {
    const timer = setTimeout(() => {
      setDebouncedSearchQuery(searchQuery);
    }, 250);
    return () => clearTimeout(timer);
  }, [searchQuery]);

  useEffect(() => {
    setCandidateVisibleLimit(25);
  }, [
    activeTab,
    debouncedSearchQuery,
    statusFilter,
    industryFilter,
    nationalityFilter,
    proposedCompanyFilter,
    schoolNameFilter,
    proposedMonthFilter,
    proposedStageFilter,
    freeJinzaiOnlyFilter,
    eigyoWaitingOnlyFilter,
    jitaiSubFilter,
    careFilter,
    declineReasonQuery,
    replyQueueFilter,
    triageStatusFilter,
    candidateSortDir,
    residenceFilter,
  ]);
  const [kyujinSearch, setKyujinSearch] = useState('');
  const [kyujinStatusFilter, setKyujinStatusFilter] = useState<'all' | 'open' | 'closed'>('all');
  const [kyujinBonusOnly, setKyujinBonusOnly] = useState(false);
  const [kyujinMissingSalaryOnly, setKyujinMissingSalaryOnly] = useState(false);
  const [kyujinSectorFilter, setKyujinSectorFilter] = useState('all');
  const [kyujinIndustryFilter, setKyujinIndustryFilter] = useState('all');
  const [kyujinEmploymentTypeFilter, setKyujinEmploymentTypeFilter] = useState('all');
  const [kyujinFacilityFilter, setKyujinFacilityFilter] = useState('all');
  const [kyujinShiftTypeFilter, setKyujinShiftTypeFilter] = useState<
    'all' | '日勤のみ' | 'シフト制' | '夜勤あり'
  >('all');
  const [selectedSlotIds, setSelectedSlotIds] = useState<string[]>([]);
  const [editingKyujinSalary, setEditingKyujinSalary] = useState<{
    companyId: string;
    slotId: string;
    value: string;
  } | null>(null);
  const [editingKyujinField, setEditingKyujinField] = useState<{
    companyId: string;
    slotId: string;
    field: 'shiftTime' | 'jobCode' | 'area';
    value: string;
  } | null>(null);
  const salaryEditCommitLockRef = useRef<string | null>(null);
  const [isImportingKyujin, setIsImportingKyujin] = useState(false);
  const [kyujinImportProgress, setKyujinImportProgress] = useState<{
    current: number;
    total: number;
    label: string;
  } | null>(null);
  const [kyujinRawModalOpen, setKyujinRawModalOpen] = useState(false);
  const [kyujinRawText, setKyujinRawText] = useState('');

  // Modals & AI Extraction States
  const [editingPerson, setEditingPerson] = useState<{
    data: Candidate;
    isSchool: boolean;
    isNew: boolean;
  } | null>(null);
  const [editChatSnippet, setEditChatSnippet] = useState('');
  const [isExtractingCandidateAi, setIsExtractingCandidateAi] = useState(false);
  const [isReadingResidenceCard, setIsReadingResidenceCard] = useState(false);
  const [currentImageBase64, setCurrentImageBase64] = useState<{
    mimeType: string;
    base64Data: string;
    dataUrl: string;
    fileName: string;
  } | null>(null);
  const [candidateExtractBanner, setCandidateExtractBanner] = useState<{
    type: 'loading' | 'success' | 'warning';
    text: string;
  } | null>(null);

  const editingPersonSessionKey = editingPerson
    ? `${editingPerson.isNew ? 'new' : 'edit'}:${editingPerson.data.id}`
    : '';

  useEffect(() => {
    setCurrentImageBase64(null);
    setCandidateExtractBanner(null);
  }, [editingPersonSessionKey]);
  const [fbChatModalOpen, setFbChatModalOpen] = useState(false);
  const [fbChatMode, setFbChatMode] = useState<'new' | 'update'>('new');
  const [fbChatChannel, setFbChatChannel] = useState<ChannelType>('personal');
  const [fbChatTargetId, setFbChatTargetId] = useState('');
  const [fbChatRawText, setFbChatRawText] = useState('');
  const [isExtractingFbChatAi, setIsExtractingFbChatAi] = useState(false);
  const [resignationReminderModal, setResignationReminderModal] =
    useState<ResignationRecord | null>(null);
  const [resignationCalendarModal, setResignationCalendarModal] = useState<{
    mode: 'single' | 'bulk';
    gasAttempted: boolean;
    items: Array<{
      record: ResignationRecord | ContractChangeRecord;
      draft: CalendarEventDraft;
      templateUrl: string;
    }>;
  } | null>(null);
  const [notificationPermission, setNotificationPermission] = useState<
    NotificationPermission | 'unsupported'
  >(() => {
    if (typeof window === 'undefined' || !('Notification' in window)) return 'unsupported';
    return window.Notification.permission;
  });
  const [dismissedUrgentBannerSig, setDismissedUrgentBannerSig] = useState('');
  const [isUrgentBannerCollapsed, setIsUrgentBannerCollapsed] = useState(false);
  const [periodicScanTick, setPeriodicScanTick] = useState(0);
  const notifiedResignationSigRef = useRef('');
  const [syncingResignationCalIds, setSyncingResignationCalIds] = useState<
    Record<string, boolean>
  >({});
  const [isBulkSyncingResignationsCal, setIsBulkSyncingResignationsCal] = useState(false);
  const [syncingContractChangeCalIds, setSyncingContractChangeCalIds] = useState<
    Record<string, boolean>
  >({});
  const [isBulkSyncingContractChangesCal, setIsBulkSyncingContractChangesCal] = useState(false);

  const [rirekishoModal, setRirekishoModal] = useState<{
    person: Candidate;
    draft: RirekishoDraft;
    sourceFileName?: string;
    exportedFileName?: string;
    exportedAt?: string;
    hasSavedVersion?: boolean;
    lastSavedAt?: string;
    showUploadTools?: boolean;
  } | null>(null);
  const [isParsingRirekisho, setIsParsingRirekisho] = useState(false);
  const [rirekishoStatusBanner, setRirekishoStatusBanner] = useState<{
    type: 'loading' | 'success' | 'error';
    text: string;
  } | null>(null);
  const [rirekishoChatInput, setRirekishoChatInput] = useState('');

  const [replyModal, setReplyModal] = useState<{
    person: Candidate;
    scenario: ReplyScenario;
  } | null>(null);
  const [eigyoFollowUpModal, setEigyoFollowUpModal] = useState<{
    person: Candidate;
    msgLang: 'jp' | 'vi';
    activePresetId: EigyoFollowUpPresetId;
    initialText: string;
    text: string;
  } | null>(null);

  const openEigyoFollowUpModal = (person: Candidate) => {
    const defaultPreset = getDefaultEigyoFollowUpPresetForCandidate(person);
    const defaultLang: 'jp' | 'vi' = 'jp';
    const initialText = buildEigyoFollowUpPresetMessage(person, defaultPreset, defaultLang);
    setEigyoFollowUpModal({
      person,
      msgLang: defaultLang,
      activePresetId: defaultPreset,
      initialText,
      text: initialText,
    });
  };

  const handleRecordEigyoFollowUp = (person: Candidate, noteText = '営業確認・催促') => {
    const todayIso = getJstTodayYmd();
    const nowHm = new Date(Date.now() + 9 * 3600000).toISOString().slice(11, 16);
    const nowIso = new Date().toISOString();
    const company = getEffectiveProposedCompany(person) || '推薦先企業未設定';
    const isSchool = Boolean(person._isSchool || person.channel === 'school');
    const prevList = Array.isArray(person.eigyoFollowUps) ? person.eigyoFollowUps : [];
    const nextCount = prevList.length + 1;
    const newEntry = {
      id: `ef_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      date: todayIso,
      time: nowHm,
      company,
      note: noteText,
    };
    const memoLine = `[${todayIso} ${nowHm}] 📋 営業確認・催促（${nextCount}回目）: ${company}`;

    let updatedCandidate: Candidate | null = null;
    const updater = (list: Candidate[]) =>
      list.map((p) => {
        if (p.id !== person.id) return p;
        const currentLogs = Array.isArray(p.eigyoFollowUps) ? p.eigyoFollowUps : [];
        const nextRecord: Candidate = {
          ...p,
          eigyoFollowUps: [...currentLogs, newEntry],
          memo: p.memo ? `${memoLine}\n${p.memo}` : memoLine,
          updatedAt: nowIso,
        };
        updatedCandidate = nextRecord;
        return nextRecord;
      });

    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);

    setEigyoFollowUpModal((prev) => {
      if (!prev || prev.person.id !== person.id) return prev;
      const nextFallback: Candidate = updatedCandidate || {
        ...prev.person,
        eigyoFollowUps: [...(prev.person.eigyoFollowUps || []), newEntry],
        memo: prev.person.memo ? `${memoLine}\n${prev.person.memo}` : memoLine,
        updatedAt: nowIso,
      };
      return { ...prev, person: nextFallback };
    });

    requestImmediateServerSave();
    showToast(
      uiLang === 'jp'
        ? `🔔 営業確認・催促（${nextCount}回目）を記録しました`
        : `🔔 Đã ghi nhận nhắc Eigyo lần ${nextCount} (${company})!`
    );
  };

  const handleDeleteEigyoFollowUp = (
    person: Candidate,
    target: { id?: string; date: string; time: string }
  ) => {
    const isSchool = Boolean(person._isSchool || person.channel === 'school');
    const nowIso = new Date().toISOString();
    let updatedCandidate: Candidate | null = null;

    const filterEntries = (
      entries: Candidate['eigyoFollowUps'] = []
    ): NonNullable<Candidate['eigyoFollowUps']> => {
      let removedOnce = false;
      return entries.filter((entry) => {
        if (removedOnce) return true;
        if (target.id && entry.id) {
          if (entry.id === target.id) {
            removedOnce = true;
            return false;
          }
          return true;
        }
        if (entry.date === target.date && entry.time === target.time) {
          removedOnce = true;
          return false;
        }
        return true;
      });
    };

    const updater = (list: Candidate[]) =>
      list.map((p) => {
        if (p.id !== person.id) return p;
        const nextRecord: Candidate = {
          ...p,
          eigyoFollowUps: filterEntries(p.eigyoFollowUps || []),
          updatedAt: nowIso,
        };
        updatedCandidate = nextRecord;
        return nextRecord;
      });

    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);

    setEigyoFollowUpModal((prev) => {
      if (!prev || prev.person.id !== person.id) return prev;
      const nextFallback: Candidate = updatedCandidate || {
        ...prev.person,
        eigyoFollowUps: filterEntries(prev.person.eigyoFollowUps || []),
        updatedAt: nowIso,
      };
      return { ...prev, person: nextFallback };
    });

    requestImmediateServerSave();
    showToast(
      uiLang === 'jp'
        ? '🗑️ 営業催促履歴を1件削除しました'
        : '🗑️ Đã xóa 1 dòng lịch sử nhắc Eigyo'
    );
  };
  const [eigyoProposalModal, setEigyoProposalModal] = useState<{
    person: Candidate;
    isSchool: boolean;
  } | null>(null);
  const [failureNoticeModal, setFailureNoticeModal] = useState<Candidate | null>(null);
  const [turnoverWatchlistOnly, setTurnoverWatchlistOnly] = useState(false);
  const [companyTurnoverDetailModal, setCompanyTurnoverDetailModal] =
    useState<CompanyTurnoverItem | null>(null);

  const handleSaveEigyoProposalAndCopy = async ({
    person,
    isSchool,
    draft,
    messageText,
    registerProposed,
  }: {
    person: Candidate;
    isSchool: boolean;
    draft: EigyoProposalDraft;
    messageText: string;
    registerProposed: boolean;
  }) => {
    const copied = await copyTextSafely(messageText);
    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const targetCompany =
      draft.mode === 'free'
        ? FREE_JINZAI_COMPANY_VALUE
        : draft.companyName.trim();

    const updater = (list: Candidate[]) =>
      list.map((p) => {
        if (p.id !== person.id) return p;
        const cleanEntryNo = draft.entryNo.trim();
        const cleanFullName = draft.fullName.trim();
        const cleanNationality = draft.nationality.trim();
        const cleanIndustry = draft.industry.trim();
        const cleanJlpt = draft.jlpt.trim();
        const cleanQual = draft.qualifications.trim();
        const cleanStart = draft.desiredJoinDate.trim();

        const nextHistory =
          registerProposed && targetCompany
            ? upsertProposalHistoryList(p.proposalHistory, {
                companyName: targetCompany,
                industry: cleanIndustry && cleanIndustry !== '未設定' ? cleanIndustry : p.desiredIndustry || '',
                area: p.desiredArea || '',
                actionType: 'proposed',
                date: todayIso,
              })
            : p.proposalHistory;

        const nextMemo = registerProposed
          ? `${p.memo ? p.memo + '\n' : ''}[${todayIso}] 営業提案: ${targetCompany || 'フリー人材'}`
          : p.memo;
        const nextLog = registerProposed
          ? [
              p.negotiationLog || '',
              `[${todayIso} 営業提案登録 (${targetCompany || '未指定'})]\n${messageText}`,
            ]
              .filter(Boolean)
              .join('\n\n')
          : p.negotiationLog;

        return {
          ...p,
          kintoneId: cleanEntryNo && cleanEntryNo !== '-' ? cleanEntryNo : p.kintoneId,
          name: cleanFullName && cleanFullName !== '-' ? cleanFullName : p.name,
          nationality:
            cleanNationality && cleanNationality !== '要確認'
              ? cleanNationality
              : p.nationality,
          desiredIndustry:
            cleanIndustry && cleanIndustry !== '未設定' ? cleanIndustry : p.desiredIndustry,
          jlpt: cleanJlpt && cleanJlpt !== '要確認' ? cleanJlpt : p.jlpt,
          passedExam:
            cleanQual && cleanQual !== '確認中' && cleanQual !== 'なし'
              ? cleanQual
              : p.passedExam,
          startDate: cleanStart || p.startDate,
          ...(registerProposed
            ? {
                progressStatus: '企業提案中',
                proposalDate: todayIso,
                proposedCompany: targetCompany || p.proposedCompany,
                proposalHistory: nextHistory,
                memo: nextMemo,
                negotiationLog: nextLog,
                lastContactDate: todayIso,
              }
            : {}),
          updatedAt: nowIso,
        };
      });

    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    requestImmediateServerSave();

    if (registerProposed) {
      setEigyoProposalModal(null);
      showToast(
        copied
          ? uiLang === 'jp'
            ? `✅ コピー完了＆「企業提案中（${targetCompany || '未指定'}）」へ登録しました`
            : `✅ Đã copy & chuyển sang「企業提案中 (${targetCompany || 'Chưa chỉ định'})」!`
          : uiLang === 'jp'
          ? `✅ 「企業提案中（${targetCompany || '未指定'}）」へ登録しました（コピー再試行推奨）`
          : `✅ Đã chuyển sang「企業提案中 (${targetCompany || 'Chưa chỉ định'})」!`
      );
    } else {
      showToast(
        copied
          ? uiLang === 'jp'
            ? '✅ 提案テキストをコピーし、編集内容をプロフィールへ保存しました'
            : '✅ Đã copy tin nhắn tiến cử & lưu thông tin vừa sửa vào hồ sơ!'
          : t.toasts.copyFailed
      );
    }
  };
  const [previewModal, setPreviewModal] = useState<{
    company: KyujinCompany;
    slot: KyujinSlot;
    person?: Candidate;
    isSchool?: boolean;
  } | null>(null);
  const [previewTargetCandidateId, setPreviewTargetCandidateId] = useState<string>('');
  const [previewEditingCode, setPreviewEditingCode] = useState<{ value: string } | null>(null);
  useEffect(() => {
    setPreviewEditingCode(null);
  }, [previewModal?.company.id, previewModal?.slot.slotId]);
  const [confirmDialog, setConfirmDialog] = useState<{
    title: string;
    message: string;
    confirmLabel?: string;
    cancelLabel?: string;
    tone?: 'danger' | 'accent';
    onConfirm: () => void;
    onCancel?: () => void;
  } | null>(null);
  const [ptModal, setPtModal] = useState<{
    isNew: boolean;
    data: PtPartner;
  } | null>(null);
  const [nationalityAuditModal, setNationalityAuditModal] = useState<{
    items: CandidateNationalityAuditItem[];
    selectedIds: string[];
  } | null>(null);

  // App View Mode, Auth, Webhook Status & Chatbot State
  const [viewMode, setViewMode] = useState<'home' | 'workspace'>('home');
  const [chatbotOpen, setChatbotOpen] = useState(false);
  const [authUser, setAuthUser] = useState<User | null>(null);
  const [authLoading, setAuthLoading] = useState(false);
  const [authStatus, setAuthStatus] = useState<
    'signed_out' | 'checking' | 'signed_in'
  >('signed_out');
  const [webhookStatus, setWebhookStatus] = useState<{
    configured: boolean;
    hasVerifyToken: boolean;
    hasAppSecret: boolean;
    verifyTokenEnforced?: boolean;
    signatureEnforced?: boolean;
    webhookUrl: string;
    sharedWebhookUrl?: string;
  } | null>(null);
  const [messengerLinkModalOpen, setMessengerLinkModalOpen] = useState(false);
  const [fbPageLink, setFbPageLink] = useState(() => {
    try {
      return localStorage.getItem(FB_PAGE_LINK_STORAGE_KEY) || '';
    } catch {
      return '';
    }
  });
  const [fbPageLinkDraft, setFbPageLinkDraft] = useState('');
  const [isTestingWebhook, setIsTestingWebhook] = useState(false);
  const [isRefreshingSql, setIsRefreshingSql] = useState(false);
  const [hasCalendarToken, setHasCalendarToken] = useState(() =>
    Boolean(getCachedCalendarAccessToken())
  );
  const [syncingCalendarId, setSyncingCalendarId] = useState<string | null>(null);
  const [isBulkSyncingCalendar, setIsBulkSyncingCalendar] = useState(false);

  const sqlHydratedForUidRef = useRef<string | null>(null);
  const sqlSyncTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const skipNextSqlSaveRef = useRef(false);
  const localMutationSeqRef = useRef(0);
  const hadInitialLocalStorageRef = useRef<boolean>(checkHasInitialLocalCandidateStorage());
  const candidatesMountedPersistRef = useRef(false);
  const schoolStudentsMountedPersistRef = useRef(false);
  const latestIdTokenRef = useRef<string | null>(null);
  const initialMetaRef = useRef<LocalSnapshotMeta | null>(readSnapshotMeta());
  const localRevisionRef = useRef<number>(initialMetaRef.current?.revision || 0);
  const snapshotUpdatedAtRef = useRef<string>(initialMetaRef.current?.updatedAt || '');
  const dirtyPendingRef = useRef<boolean>(Boolean(initialMetaRef.current?.dirty));
  const saveInFlightRef = useRef(false);
  const queuedResaveRef = useRef(false);
  const immediateSavePendingRef = useRef(false);
  const immediateSaveFallbackTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const executeServerSaveRef = useRef<() => Promise<boolean>>(async () => false);
  const hasMountedPersistRef = useRef(false);
  const [serverSaveState, setServerSaveState] = useState<'idle' | 'saving' | 'saved' | 'error'>(
    () => (initialMetaRef.current?.lastServerSavedAt ? 'saved' : 'idle')
  );
  const [lastServerSavedAt, setLastServerSavedAt] = useState<string>(
    () => initialMetaRef.current?.lastServerSavedAt || ''
  );
  const [lastLocalSavedAt, setLastLocalSavedAt] = useState<string>(
    () => initialMetaRef.current?.lastLocalSavedAt || ''
  );
  const lastServerSavedAtRef = useRef<string>(initialMetaRef.current?.lastServerSavedAt || '');
  const lastLocalSavedAtRef = useRef<string>(initialMetaRef.current?.lastLocalSavedAt || '');
  const authStatusRef = useRef(authStatus);
  const authUserRef = useRef(authUser);
  authStatusRef.current = authStatus;
  authUserRef.current = authUser;
  const [serverStorageMode, setServerStorageMode] = useState<string>('');

  const requestImmediateServerSave = useCallback(() => {
    localMutationSeqRef.current += 1;
    skipNextSqlSaveRef.current = false;
    immediateSavePendingRef.current = true;
    if (sqlSyncTimerRef.current) {
      clearTimeout(sqlSyncTimerRef.current);
      sqlSyncTimerRef.current = null;
    }
    if (immediateSaveFallbackTimerRef.current) {
      clearTimeout(immediateSaveFallbackTimerRef.current);
    }
    immediateSaveFallbackTimerRef.current = setTimeout(() => {
      immediateSaveFallbackTimerRef.current = null;
      if (immediateSavePendingRef.current) {
        immediateSavePendingRef.current = false;
        void executeServerSaveRef.current();
      }
    }, 80);
  }, []);

  // Toast Notification & Backup Restore Diagnostic Alert
  const [toastMsg, setToastMsg] = useState('');
  const [backupRestoreError, setBackupRestoreError] = useState<string | null>(null);
  const [pendingBackupRestore, setPendingBackupRestore] =
    useState<PreparedBackupRestoreData | null>(null);
  const [isApplyingBackupRestore, setIsApplyingBackupRestore] = useState(false);
  const [candidateExcelPreview, setCandidateExcelPreview] =
    useState<ParsedExcelWorkbookPreview | null>(null);
  const toastTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const backupInputRef = useRef<HTMLInputElement | null>(null);
  const candidateExcelInputRef = useRef<HTMLInputElement | null>(null);
  const kyujinFileInputRef = useRef<HTMLInputElement | null>(null);
  const rirekishoFileInputRef = useRef<HTMLInputElement | null>(null);
  const rirekishoPhotoInputRef = useRef<HTMLInputElement | null>(null);
  const rirekishoSavedSnapshotRef = useRef<string>('');
  const rirekishoAutoSaveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const showToast = useCallback((msg: string) => {
    setToastMsg(msg);
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    toastTimerRef.current = setTimeout(() => setToastMsg(''), 3400);
  }, []);

  const getFirebaseIdToken = useCallback(async () => {
    if (!auth.currentUser) return null;
    try {
      return await auth.currentUser.getIdToken();
    } catch {
      return null;
    }
  }, []);

  const ensureGoogleCalendarToken = useCallback(
    async (forceReauth = false): Promise<string | null> => {
      if (!forceReauth) {
        const existing = getCachedCalendarAccessToken();
        if (existing) {
          setHasCalendarToken(true);
          return existing;
        }
      } else {
        clearCachedCalendarAccessToken();
        setHasCalendarToken(false);
      }

      try {
        const { calendarAccessToken } = await signInWithGooglePopup(forceReauth);
        setHasCalendarToken(Boolean(calendarAccessToken));
        if (!calendarAccessToken) {
          showToast(
            '⚠️ Bạn chưa cấp quyền Google Calendar (calendar.events). Vui lòng tích chọn cấp quyền Calendar khi đăng nhập Google.'
          );
          return null;
        }
        return calendarAccessToken;
      } catch (err) {
        showToast(`⚠️ ${mapGoogleOAuthErrorToVietnamese(err)}`);
        return null;
      }
    },
    [showToast]
  );

  const applyCalendarEventResultToState = useCallback(
    (
      entityId: string,
      eventId: string | undefined,
      htmlLink: string | undefined,
      entityType: 'candidate' | 'resignation' | 'contract_change' = 'candidate'
    ) => {
      if (entityType === 'resignation') {
        setResignations((prev) =>
          prev.map((item) =>
            item.id === entityId
              ? {
                  ...item,
                  googleCalendarEventId: eventId,
                  googleCalendarEventLink: htmlLink,
                }
              : item
          )
        );
        return;
      }
      if (entityType === 'contract_change') {
        setContractChanges((prev) =>
          prev.map((item) =>
            item.id === entityId
              ? {
                  ...item,
                  googleCalendarEventId: eventId,
                  googleCalendarEventLink: htmlLink,
                }
              : item
          )
        );
        return;
      }
      const updateList = (list: Candidate[]) =>
        list.map((item) =>
          item.id === entityId
            ? {
                ...item,
                googleCalendarEventId: eventId,
                googleCalendarEventLink: htmlLink,
              }
            : item
        );
      setCandidates(updateList);
      setSchoolStudents(updateList);
    },
    []
  );

  const executeCalendarSyncForDraft = useCallback(
    async (draft: CalendarEventDraft) => {
      const entityType = draft.entityType || 'candidate';
      if (entityType === 'resignation') {
        setSyncingResignationCalIds((prev) => ({ ...prev, [draft.candidateId]: true }));
      } else if (entityType === 'contract_change') {
        setSyncingContractChangeCalIds((prev) => ({ ...prev, [draft.candidateId]: true }));
      } else {
        setSyncingCalendarId(draft.candidateId);
      }
      try {
        // Request OAuth token FIRST inside user gesture to avoid popup-blocker issues
        let googleToken = await ensureGoogleCalendarToken(false);
        if (!googleToken) return;

        let firebaseToken = await getFirebaseIdToken();
        if (!firebaseToken) {
          googleToken = await ensureGoogleCalendarToken(true);
          if (!googleToken) return;
          firebaseToken = await getFirebaseIdToken();
          if (!firebaseToken) {
            showToast('⚠️ Vui lòng đăng nhập Google để đồng bộ Google Calendar');
            return;
          }
        }

        const callSyncApi = async (gToken: string, fbToken: string) =>
          fetch('/api/calendar/sync-candidate', {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              Authorization: `Bearer ${fbToken}`,
              'X-Google-Access-Token': gToken,
            },
            body: JSON.stringify({
              candidateId: draft.candidateId,
              entityType,
              eventTitle: draft.eventTitle,
              description: draft.description,
              dateIso: draft.dateIso,
              startIso: draft.startIso,
              endIso: draft.endIso,
              existingEventId: draft.existingEventId,
              reminderMinutes: draft.reminderMinutes,
            }),
          });

        let resp = await callSyncApi(googleToken, firebaseToken);
        if (resp.status === 401) {
          clearCachedCalendarAccessToken();
          setHasCalendarToken(false);
          const refreshedGoogle = await ensureGoogleCalendarToken(true);
          if (!refreshedGoogle) return;
          const refreshedFb = (await getFirebaseIdToken()) || firebaseToken;
          resp = await callSyncApi(refreshedGoogle, refreshedFb);
        }

        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) {
          throw new Error(data?.error || `HTTP ${resp.status}`);
        }

        applyCalendarEventResultToState(
          draft.candidateId,
          data.eventId,
          data.htmlLink,
          entityType
        );
        showToast(
          data.action === 'updated'
            ? `✅ Đã cập nhật sự kiện Google Calendar cho ${draft.candidateName}`
            : `✅ Đã tạo sự kiện Google Calendar cho ${draft.candidateName}`
        );
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Đồng bộ thất bại';
        showToast(`❌ Lỗi Google Calendar: ${msg}`);
      } finally {
        if (entityType === 'resignation') {
          setSyncingResignationCalIds((prev) => ({ ...prev, [draft.candidateId]: false }));
        } else if (entityType === 'contract_change') {
          setSyncingContractChangeCalIds((prev) => ({ ...prev, [draft.candidateId]: false }));
        } else {
          setSyncingCalendarId(null);
        }
      }
    },
    [
      applyCalendarEventResultToState,
      ensureGoogleCalendarToken,
      getFirebaseIdToken,
      showToast,
    ]
  );

  const executeCalendarDelete = useCallback(
    async (
      entityId: string,
      eventId: string,
      alsoUpdateState = true,
      entityType: 'candidate' | 'resignation' = 'candidate'
    ) => {
      if (entityType === 'resignation') {
        setSyncingResignationCalIds((prev) => ({ ...prev, [entityId]: true }));
      } else {
        setSyncingCalendarId(entityId);
      }
      try {
        const firebaseToken = await getFirebaseIdToken();
        if (!firebaseToken) return;
        let googleToken = getCachedCalendarAccessToken();
        if (!googleToken) {
          googleToken = await ensureGoogleCalendarToken();
        }
        if (!googleToken) return;

        const callDelApi = (gToken: string) =>
          fetch(
            `/api/calendar/events/${encodeURIComponent(
              eventId
            )}?candidateId=${encodeURIComponent(entityId)}&entityType=${encodeURIComponent(
              entityType
            )}`,
            {
              method: 'DELETE',
              headers: {
                Authorization: `Bearer ${firebaseToken}`,
                'X-Google-Access-Token': gToken,
              },
            }
          );

        let resp = await callDelApi(googleToken);
        if (resp.status === 401) {
          clearCachedCalendarAccessToken();
          setHasCalendarToken(false);
          const refreshed = await ensureGoogleCalendarToken();
          if (!refreshed) return;
          resp = await callDelApi(refreshed);
        }

        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) {
          throw new Error(data?.error || `HTTP ${resp.status}`);
        }

        if (alsoUpdateState) {
          applyCalendarEventResultToState(entityId, undefined, undefined, entityType);
        }
        showToast('🗑️ Đã xóa sự kiện tương ứng trên Google Calendar');
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Xóa lịch thất bại';
        showToast(`⚠️ Không thể xóa sự kiện Calendar: ${msg}`);
      } finally {
        if (entityType === 'resignation') {
          setSyncingResignationCalIds((prev) => ({ ...prev, [entityId]: false }));
        } else {
          setSyncingCalendarId(null);
        }
      }
    },
    [
      applyCalendarEventResultToState,
      ensureGoogleCalendarToken,
      getFirebaseIdToken,
      showToast,
    ]
  );

  const requestSyncCandidateCalendar = useCallback(
    (person: Candidate) => {
      const draft = buildCandidateCalendarEventDraft(person, uiLang);
      if (!draft) {
        showToast(
          uiLang === 'jp'
            ? '⚠️ 有効な面談・面接日時が未設定です（例：2026-11-25 14:00）'
            : '⚠️ Ứng viên chưa có ngày giờ Mendan hoặc Phỏng vấn hợp lệ (VD: 2026-11-25 14:00)'
        );
        return;
      }

      const isUpdate = Boolean(draft.existingEventId);
      setConfirmDialog({
        title: isUpdate
          ? uiLang === 'jp'
            ? 'Googleカレンダーの予定を更新'
            : 'Cập nhật sự kiện Google Calendar'
          : uiLang === 'jp'
          ? 'Googleカレンダーへ同期'
          : 'Đồng bộ lên Google Calendar',
        message:
          uiLang === 'jp'
            ? `${
                isUpdate ? '既存の予定を更新します' : 'Googleカレンダーに新規予定を作成します'
              }:\n• 件名: ${draft.eventTitle}\n• 日時: ${
                draft.displayDateTime
              }\n• 自動リマインド: 30分前・10分前`
            : `${
                isUpdate
                  ? 'Cập nhật lại sự kiện hiện có'
                  : 'Tạo mới sự kiện trên Google Calendar của bạn'
              }:\n• Tiêu đề: ${draft.eventTitle}\n• Thời gian: ${
                draft.displayDateTime
              }\n• Nhắc nhở tự động: trước 30 phút & 10 phút.`,
        confirmLabel: isUpdate
          ? uiLang === 'jp'
            ? 'カレンダーを更新'
            : 'Cập nhật Calendar'
          : uiLang === 'jp'
          ? '今すぐ同期'
          : 'Đồng bộ ngay',
        cancelLabel: t.cancel,
        tone: 'accent',
        onConfirm: () => {
          setConfirmDialog(null);
          void executeCalendarSyncForDraft(draft);
        },
      });
    },
    [executeCalendarSyncForDraft, showToast, t.cancel, uiLang]
  );

  const requestBulkSyncUpcomingCalendar = useCallback(() => {
    const allPeople = [...candidates, ...schoolStudents];
    const drafts = allPeople
      .map((p) => buildCandidateCalendarEventDraft(p, uiLang))
      .filter((d): d is CalendarEventDraft => Boolean(d));

    if (drafts.length === 0) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 有効な面談・面接予定がある候補者がいません'
          : '⚠️ Không có ứng viên nào có lịch Mendan / Phỏng vấn hợp lệ'
      );
      return;
    }

    const previewNames = drafts
      .slice(0, 6)
      .map((d) => `• ${d.eventTitle} (${d.displayDateTime})`)
      .join('\n');
    const extraCount =
      drafts.length > 6
        ? uiLang === 'jp'
          ? `\n...ほか ${drafts.length - 6} 件の予定。`
          : `\n...và ${drafts.length - 6} lịch khác.`
        : '';

    setConfirmDialog({
      title:
        uiLang === 'jp'
          ? `${drafts.length} 件の予定をGoogleカレンダーへ一括同期`
          : `Đồng bộ ${drafts.length} lịch hẹn lên Google Calendar`,
      message:
        uiLang === 'jp'
          ? `メインのGoogleカレンダーへ ${drafts.length} 件の予定を作成・更新します（30分前・10分前通知）：\n${previewNames}${extraCount}`
          : `Xác nhận tạo mới hoặc cập nhật ${drafts.length} sự kiện trên Google Calendar chính của bạn (nhắc nhở trước 30 phút & 10 phút):\n${previewNames}${extraCount}`,
      confirmLabel:
        uiLang === 'jp' ? `${drafts.length} 件を同期` : `Đồng bộ ${drafts.length} lịch`,
      cancelLabel: 'Hủy',
      tone: 'accent',
      onConfirm: async () => {
        setConfirmDialog(null);
        setIsBulkSyncingCalendar(true);
        try {
          let googleToken = await ensureGoogleCalendarToken(false);
          if (!googleToken) return;

          let firebaseToken = await getFirebaseIdToken();
          if (!firebaseToken) {
            googleToken = await ensureGoogleCalendarToken(true);
            if (!googleToken) return;
            firebaseToken = await getFirebaseIdToken();
            if (!firebaseToken) {
              showToast('⚠️ Vui lòng đăng nhập Google để đồng bộ Google Calendar');
              return;
            }
          }

          const callBulkApi = (gToken: string, fbToken: string) =>
            fetch('/api/calendar/sync-bulk', {
              method: 'POST',
              headers: {
                'Content-Type': 'application/json',
                Authorization: `Bearer ${fbToken}`,
                'X-Google-Access-Token': gToken,
              },
              body: JSON.stringify({ items: drafts }),
            });

          let resp = await callBulkApi(googleToken, firebaseToken);
          if (resp.status === 401) {
            clearCachedCalendarAccessToken();
            setHasCalendarToken(false);
            const refreshedGoogle = await ensureGoogleCalendarToken(true);
            if (!refreshedGoogle) return;
            const refreshedFb = (await getFirebaseIdToken()) || firebaseToken;
            resp = await callBulkApi(refreshedGoogle, refreshedFb);
          }

          const data = (await resp.json().catch(() => ({}))) as {
            synced?: Array<{
              candidateId: string;
              eventId: string;
              htmlLink: string;
            }>;
            failed?: Array<{ candidateId: string; error: string }>;
            error?: string;
          };

          if (!resp.ok) {
            throw new Error(data.error || `HTTP ${resp.status}`);
          }

          const syncedList = Array.isArray(data.synced) ? data.synced : [];
          const failedList = Array.isArray(data.failed) ? data.failed : [];
          const syncedMap = new Map(syncedList.map((s) => [s.candidateId, s]));

          if (syncedList.length > 0) {
            const applyBulk = (list: Candidate[]) =>
              list.map((c) => {
                const hit = syncedMap.get(c.id);
                return hit
                  ? {
                      ...c,
                      googleCalendarEventId: hit.eventId,
                      googleCalendarEventLink: hit.htmlLink,
                    }
                  : c;
              });
            setCandidates(applyBulk);
            setSchoolStudents(applyBulk);
          }

          if (syncedList.length === 0 && failedList.length > 0) {
            showToast(`❌ Lỗi đồng bộ hàng loạt: ${failedList[0].error}`);
          } else if (failedList.length > 0) {
            showToast(
              `⚠️ Đã đồng bộ ${syncedList.length} lịch (${failedList.length} lịch lỗi: ${failedList[0].error})`
            );
          } else {
            showToast(
              `✅ Đã đồng bộ toàn bộ ${syncedList.length} lịch hẹn lên Google Calendar`
            );
          }
        } catch (err) {
          const msg = err instanceof Error ? err.message : 'Đồng bộ thất bại';
          showToast(`❌ Lỗi đồng bộ hàng loạt: ${msg}`);
        } finally {
          setIsBulkSyncingCalendar(false);
        }
      },
    });
  }, [
    candidates,
    schoolStudents,
    ensureGoogleCalendarToken,
    getFirebaseIdToken,
    showToast,
  ]);

  const liveMessengerWebhookUrl = useMemo(() => {
    if (
      webhookStatus?.webhookUrl &&
      webhookStatus.webhookUrl !== MESSENGER_WEBHOOK_URL
    ) {
      return webhookStatus.webhookUrl;
    }
    if (typeof window !== 'undefined' && window.location?.origin) {
      return `${window.location.origin}/api/webhooks/messenger`;
    }
    return webhookStatus?.webhookUrl || MESSENGER_WEBHOOK_URL;
  }, [webhookStatus]);

  const handleCopyWebhookUrl = useCallback(() => {
    copyTextSafely(liveMessengerWebhookUrl);
    showToast(`Đã sao chép Webhook URL: ${liveMessengerWebhookUrl}`);
  }, [liveMessengerWebhookUrl, showToast]);

  const openMessengerLinkModal = useCallback(() => {
    setFbPageLinkDraft(fbPageLink);
    setMessengerLinkModalOpen(true);
  }, [fbPageLink]);

  const handleSaveFbPageLink = useCallback(() => {
    const trimmed = fbPageLinkDraft.trim();
    if (!trimmed) {
      setFbPageLink('');
      try {
        localStorage.removeItem(FB_PAGE_LINK_STORAGE_KEY);
      } catch {
        // ignore storage error
      }
      showToast('Đã xóa liên kết Fanpage Messenger');
      return;
    }
    const normalized = normalizeFacebookPageTargetUrl(trimmed);
    if (!normalized) {
      showToast(
        '⚠️ Vui lòng nhập username Fanpage (VD: mypage) hoặc link https://m.me/... / https://facebook.com/...'
      );
      return;
    }
    setFbPageLink(normalized);
    setFbPageLinkDraft(normalized);
    try {
      localStorage.setItem(FB_PAGE_LINK_STORAGE_KEY, normalized);
    } catch {
      // ignore storage error
    }
    showToast('✅ Đã lưu liên kết Facebook Messenger Fanpage');
  }, [fbPageLinkDraft, showToast]);

  const sharedMessengerWebhookUrl = useMemo(() => {
    if (webhookStatus?.sharedWebhookUrl) return webhookStatus.sharedWebhookUrl;
    if (liveMessengerWebhookUrl.includes('://ais-dev-')) {
      return liveMessengerWebhookUrl.replace('://ais-dev-', '://ais-pre-');
    }
    return '';
  }, [webhookStatus, liveMessengerWebhookUrl]);

  const isValidSafeGasUrl = (rawUrl: string): boolean => {
    try {
      const parsed = new URL(rawUrl.trim());
      return parsed.protocol === 'https:';
    } catch {
      return false;
    }
  };

  const triggerSafeGoogleCalendarAnchor = (url: string) => {
    if (!isValidGoogleCalendarUrl(url) || typeof document === 'undefined') return;
    try {
      const a = document.createElement('a');
      a.href = url;
      a.target = '_blank';
      a.rel = 'noopener noreferrer';
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    } catch {
      // ignore sandbox click restrictions; modal 1-click link remains visible
    }
  };

  const handleSyncResignationCalendarSingle = useCallback(
    async (record: ResignationRecord) => {
      if (record.paperworkStatus === 'Hoàn tất') {
        showToast('ℹ️ Hồ sơ này đã hoàn tất giấy tờ nên không cần đồng bộ lịch nhắc.');
        return;
      }

      const normalized = normalizeAndAutoComputeResignationDates(record);
      const draft = buildResignationCalendarEventDraft(normalized, uiLang);
      if (!draft) {
        showToast(
          '⚠️ Vui lòng cập nhật Ngày nghỉ việc hoặc Hạn giấy tờ trước khi đồng bộ lịch.'
        );
        return;
      }

      const templateUrl = buildGoogleCalendarTemplateUrl(draft);
      const trimmedGasUrl = gasWebAppUrl.trim();

      setSyncingResignationCalIds((prev) => ({ ...prev, [normalized.id]: true }));
      try {
        // Save auto-computed deadline + direct 1-click Calendar link onto the record
        setResignations((prev) =>
          prev.map((r) =>
            r.id === normalized.id
              ? {
                  ...normalized,
                  googleCalendarEventLink: templateUrl,
                  updatedAt: new Date().toISOString(),
                }
              : r
          )
        );

        if (trimmedGasUrl && isValidSafeGasUrl(trimmedGasUrl)) {
          await fetch(trimmedGasUrl, {
            method: 'POST',
            mode: 'no-cors',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              action: 'createCalendarEvent',
              useCalendarApp: true,
              entityType: 'resignation',
              recordId: normalized.id,
              title: draft.eventTitle,
              eventTitle: draft.eventTitle,
              date: draft.dateIso,
              startIso: draft.startIso,
              endIso: draft.endIso,
              timeZone: 'Asia/Tokyo',
              description: draft.description,
              reminderMinutes: [1440, 120],
            }),
          });
          showToast(
            `✅ Đã đẩy lịch "${draft.eventTitle}" qua GAS CalendarApp (ngày ${draft.dateIso}, nhắc 1 ngày & 2 giờ trước)`
          );
          return;
        }

        triggerSafeGoogleCalendarAnchor(templateUrl);
        setResignationCalendarModal({
          mode: 'single',
          gasAttempted: false,
          items: [{ record: normalized, draft, templateUrl }],
        });
        showToast(
          `📅 Đã tạo sẵn lịch Google Calendar (${draft.dateIso}) — bấm "Lưu lên Google Calendar" để hoàn tất trong 1 click!`
        );
      } catch {
        setResignationCalendarModal({
          mode: 'single',
          gasAttempted: Boolean(trimmedGasUrl),
          items: [{ record: normalized, draft, templateUrl }],
        });
        showToast(
          '📅 Đã chuyển sang link tạo lịch Google Calendar 1-click (không bị chặn OAuth).'
        );
      } finally {
        setSyncingResignationCalIds((prev) => ({ ...prev, [normalized.id]: false }));
      }
    },
    [gasWebAppUrl, showToast]
  );

  const handleBulkSyncResignationsCalendar = useCallback(async () => {
    const activeRecords = resignations.filter((r) => r.paperworkStatus !== 'Hoàn tất');
    if (activeRecords.length === 0) {
      showToast('ℹ️ Không có hồ sơ nghỉ việc nào đang chờ hạn nộp giấy tờ.');
      return;
    }

    const prepared = activeRecords
      .map((rec) => {
        const normalized = normalizeAndAutoComputeResignationDates(rec);
        const draft = buildResignationCalendarEventDraft(normalized, uiLang);
        if (!draft) return null;
        return {
          record: normalized,
          draft,
          templateUrl: buildGoogleCalendarTemplateUrl(draft),
        };
      })
      .filter(
        (
          item
        ): item is {
          record: ResignationRecord;
          draft: CalendarEventDraft;
          templateUrl: string;
        } => Boolean(item)
      );

    if (prepared.length === 0) {
      showToast(
        '⚠️ Vui lòng cập nhật Ngày nghỉ việc hoặc Hạn giấy tờ trước khi đồng bộ lịch.'
      );
      return;
    }

    const trimmedGasUrl = gasWebAppUrl.trim();
    setIsBulkSyncingResignationsCal(true);
    try {
      const preparedById = new Map(prepared.map((p) => [p.record.id, p]));
      setResignations((prev) =>
        prev.map((r) => {
          const hit = preparedById.get(r.id);
          return hit
            ? {
                ...hit.record,
                googleCalendarEventLink: hit.templateUrl,
                updatedAt: new Date().toISOString(),
              }
            : r;
        })
      );

      if (trimmedGasUrl && isValidSafeGasUrl(trimmedGasUrl)) {
        await fetch(trimmedGasUrl, {
          method: 'POST',
          mode: 'no-cors',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'createBulkCalendarEvents',
            useCalendarApp: true,
            timeZone: 'Asia/Tokyo',
            reminderMinutes: [1440, 120],
            items: prepared.map(({ record, draft }) => ({
              entityType: 'resignation',
              recordId: record.id,
              title: draft.eventTitle,
              eventTitle: draft.eventTitle,
              date: draft.dateIso,
              startIso: draft.startIso,
              endIso: draft.endIso,
              description: draft.description,
              reminderMinutes: [1440, 120],
            })),
          }),
        });
        showToast(
          `✅ Đã đẩy toàn bộ ${prepared.length} lịch hạn giấy tờ qua GAS CalendarApp (nhắc trước 1 ngày & 2 giờ)!`
        );
        return;
      }

      setResignationCalendarModal({
        mode: 'bulk',
        gasAttempted: false,
        items: prepared,
      });
      showToast(
        `📅 Đã chuẩn bị ${prepared.length} link tạo lịch Google Calendar 1-click (nhắc trước 1 ngày & 2 giờ)!`
      );
    } catch {
      setResignationCalendarModal({
        mode: 'bulk',
        gasAttempted: Boolean(trimmedGasUrl),
        items: prepared,
      });
      showToast(
        `📅 Đã mở danh sách ${prepared.length} link Google Calendar 1-click.`
      );
    } finally {
      setIsBulkSyncingResignationsCal(false);
    }
  }, [resignations, gasWebAppUrl, showToast]);

  const handleSaveResignation = useCallback(
    async (record: ResignationRecord, isNew: boolean) => {
      let protectedRec: ResignationRecord = normalizeAndAutoComputeResignationDates(record);
      setResignations((prev) => {
        const existing = prev.find((r) => r.id === record.id) || null;
        protectedRec = applyManualProtectionOnResignationSave(
          existing,
          normalizeAndAutoComputeResignationDates({
            ...record,
            updatedAt: new Date().toISOString(),
          })
        );
        return isNew
          ? [protectedRec, ...prev]
          : prev.map((r) => (r.id === protectedRec.id ? protectedRec : r));
      });
      requestImmediateServerSave();
      showToast(
        isNew
          ? uiLang === 'jp'
            ? '✅ 新規退職者データを登録しました'
            : '✅ Đã thêm hồ sơ nghỉ việc mới'
          : uiLang === 'jp'
          ? `✅ 退職者データを更新しました（GAS上書き保護ON）: ${getResignationDisplayName(protectedRec, uiLang)}`
          : `✅ Đã cập nhật hồ sơ (đã bật bảo vệ chống ghi đè GAS): ${getResignationDisplayName(protectedRec, uiLang)}`
      );
    },
    [requestImmediateServerSave, showToast, uiLang]
  );

  const handleResignationStatusChange = useCallback(
    async (record: ResignationRecord, nextStatus: string) => {
      const nowIso = new Date().toISOString();
      const prevProtected = Array.isArray(record.manualProtectedFields)
        ? record.manualProtectedFields
        : [];
      const updated: ResignationRecord = {
        ...record,
        paperworkStatus: nextStatus as ResignationRecord['paperworkStatus'],
        completedAt: nextStatus === 'Hoàn tất' ? record.completedAt || nowIso : '',
        updatedAt: nowIso,
        gasProtected: true,
        manualProtectedFields: Array.from(new Set([...prevProtected, 'paperworkStatus'])),
      };
      setResignations((prev) => prev.map((r) => (r.id === record.id ? updated : r)));
      showToast(
        uiLang === 'jp'
          ? `✅ 書類ステータスを「${nextStatus}」に更新しました`
          : `✅ Đã chuyển trạng thái giấy tờ sang "${nextStatus}"`
      );

      if (nextStatus === 'Hoàn tất' && record.googleCalendarEventId) {
        void executeCalendarDelete(record.id, record.googleCalendarEventId, true, 'resignation');
      }
    },
    [executeCalendarDelete, showToast, uiLang]
  );

  const handleMarkResignationsComplete = useCallback(
    (resignationIds: string[]) => {
      if (!resignationIds.length) return;
      const targetSet = new Set(resignationIds);
      const nowIso = new Date().toISOString();
      const calDeletes: ResignationRecord[] = [];
      setResignations((prev) =>
        prev.map((r) => {
          if (!targetSet.has(r.id)) return r;
          if (r.googleCalendarEventId) calDeletes.push(r);
          const prevProtected = Array.isArray(r.manualProtectedFields)
            ? r.manualProtectedFields
            : [];
          return {
            ...r,
            paperworkStatus: 'Hoàn tất',
            completedAt: r.completedAt || nowIso,
            updatedAt: nowIso,
            gasProtected: true,
            manualProtectedFields: Array.from(new Set([...prevProtected, 'paperworkStatus'])),
          };
        })
      );
      calDeletes.forEach((rec) => {
        if (rec.googleCalendarEventId) {
          void executeCalendarDelete(rec.id, rec.googleCalendarEventId, true, 'resignation');
        }
      });
      showToast(
        uiLang === 'jp'
          ? `✅ ${resignationIds.length}名の書類ステータスを『手続完了』に更新しました`
          : `✅ Đã chuyển ${resignationIds.length} hồ sơ sang trạng thái "Hoàn tất"`
      );
    },
    [executeCalendarDelete, showToast, uiLang]
  );

  const handleDeleteResignation = useCallback(
    async (record: ResignationRecord) => {
      const displayName = getResignationDisplayName(record, uiLang);
      setResignations((prev) => prev.filter((r) => r.id !== record.id));
      showToast(
        uiLang === 'jp'
          ? `🗑️ 退職者データを削除しました: ${displayName}`
          : `🗑️ Đã xóa hồ sơ nghỉ việc: ${displayName}`
      );
      if (record.googleCalendarEventId && auth.currentUser) {
        void executeCalendarDelete(record.id, record.googleCalendarEventId, false, 'resignation');
      }
    },
    [executeCalendarDelete, showToast, uiLang]
  );

  const handleBulkImportResignations = useCallback(
    (rows: ResignationRecord[]) => {
      if (!rows.length) return;
      const normalizedIncoming = rows.map((rawRow) =>
        normalizeAndAutoComputeResignationDates({
          ...rawRow,
          nationality: normalizeResignationNationality(rawRow.nationality),
        })
      );
      let addedCount = 0;
      let updatedCount = 0;
      setResignations((prev) => {
        const res = mergePastedResignationsPreservingExisting(prev, normalizedIncoming);
        addedCount = res.addedCount;
        updatedCount = res.updatedCount;
        return res.mergedList;
      });
      showToast(
        uiLang === 'jp'
          ? `✅ 重複防止マージ取込完了（新規 ${addedCount}件 / 既存補完 ${updatedCount}件）`
          : `✅ Nhập thông minh không trùng lặp (Thêm mới: ${addedCount} / Bổ sung hồ sơ cũ: ${updatedCount})`
      );
    },
    [showToast, uiLang]
  );

  const handleBulkUpdateResignations = useCallback((updatedRecords: ResignationRecord[]) => {
    setResignations(
      updatedRecords.map((item) =>
        normalizeAndAutoComputeResignationDates({
          ...item,
          nationality: normalizeResignationNationality(item.nationality),
        })
      )
    );
  }, []);

  const handleConvertResignationToCandidate = useCallback(
    (record: ResignationRecord) => {
      const displayName = getResignationDisplayName(record, uiLang);
      const existingCandidate = findMatchingCandidateForResignation(record, candidates);
      const existingSchool = !existingCandidate
        ? findMatchingCandidateForResignation(record, schoolStudents)
        : undefined;
      const existing = existingCandidate || existingSchool;

      if (existing) {
        const isSchoolMatch = Boolean(existingSchool && !existingCandidate);
        const merged = mergeResignationIntoExistingCandidate(existing, record);
        if (isSchoolMatch) {
          setSchoolStudents((prev) => prev.map((c) => (c.id === merged.id ? merged : c)));
        } else {
          setCandidates((prev) => prev.map((c) => (c.id === merged.id ? merged : c)));
        }
        setResignations((prev) =>
          prev.map((r) => (r.id === record.id ? { ...r, convertedCandidateId: merged.id } : r))
        );
        setActiveTab(isSchoolMatch ? 'school' : 'all');
        setSearchQuery(getCandidateDisplayName(merged, uiLang));
        setEditingPerson({ data: merged, isSchool: isSchoolMatch, isNew: false });
        showToast(
          uiLang === 'jp'
            ? `✅ ${displayName} さんは既に求職者登録済のため、在留カード番号・在留期限・生年月日・前職企業名を補完しました`
            : `✅ "${displayName}" đã có trong danh sách Ứng viên — đã tự động bổ sung Số thẻ ngoại kiều, Hạn visa, Ngày sinh, Giới tính & Công ty cũ`
        );
        return;
      }

      const newCand = convertResignationToCandidate(record);
      setCandidates((prev) => [newCand, ...prev]);
      setResignations((prev) =>
        prev.map((r) => (r.id === record.id ? { ...r, convertedCandidateId: newCand.id } : r))
      );
      setActiveTab('all');
      setSearchQuery(getCandidateDisplayName(newCand, uiLang));
      setEditingPerson({ data: newCand, isSchool: false, isNew: false });
      showToast(
        uiLang === 'jp'
          ? `✅ 「${displayName}」さんを新規求職者へ移行しました（在留カード情報・前職企業含む）`
          : `✅ Đã chuyển "${displayName}" sang Ứng viên tìm việc mới (kèm Số thẻ, Hạn visa, Ngày sinh & Công ty cũ)`
      );
    },
    [candidates, schoolStudents, showToast, uiLang]
  );

  // ==========================================================================
  // CONTRACT CHANGE (契約変更・転籍管理 3-1-1 / 1-6) HANDLERS
  // ==========================================================================
  const handleSyncContractChangeCalendarSingle = useCallback(
    async (record: ContractChangeRecord) => {
      if (record.paperworkStatus === 'Hoàn tất') {
        showToast('ℹ️ Hồ sơ này đã hoàn tất giấy tờ nên không cần đồng bộ lịch nhắc.');
        return;
      }

      const normalized = normalizeAndAutoComputeContractChangeDates(record);
      const draft = buildContractChangeCalendarEventDraft(normalized);
      if (!draft) {
        showToast(
          uiLang === 'jp'
            ? '⚠️ 変更年月日または提出期限を入力してからカレンダー同期してください。'
            : '⚠️ Vui lòng nhập Ngày thay đổi HĐ hoặc Hạn nộp giấy tờ trước khi đồng bộ lịch.'
        );
        return;
      }

      const templateUrl = buildGoogleCalendarTemplateUrl(draft);
      const trimmedGasUrl = gasWebAppUrl.trim();
      setSyncingContractChangeCalIds((prev) => ({ ...prev, [normalized.id]: true }));
      try {
        setContractChanges((prev) =>
          prev.map((c) =>
            c.id === normalized.id
              ? {
                  ...normalized,
                  googleCalendarEventLink: templateUrl,
                  updatedAt: new Date().toISOString(),
                }
              : c
          )
        );

        if (trimmedGasUrl && isValidSafeGasUrl(trimmedGasUrl)) {
          await fetch(trimmedGasUrl, {
            method: 'POST',
            mode: 'no-cors',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              action: 'createCalendarEvent',
              useCalendarApp: true,
              entityType: 'contract_change',
              recordId: normalized.id,
              title: draft.eventTitle,
              eventTitle: draft.eventTitle,
              date: draft.dateIso,
              startIso: draft.startIso,
              endIso: draft.endIso,
              timeZone: 'Asia/Tokyo',
              description: draft.description,
              reminderMinutes: [1440, 120],
            }),
          });
          showToast(
            `✅ Đã đẩy lịch "${draft.eventTitle}" qua GAS CalendarApp (ngày ${draft.dateIso})`
          );
          return;
        }

        triggerSafeGoogleCalendarAnchor(templateUrl);
        setResignationCalendarModal({
          mode: 'single',
          gasAttempted: false,
          items: [{ record: normalized, draft, templateUrl }],
        });
        showToast(
          `📅 Đã tạo sẵn lịch Google Calendar (${draft.dateIso}) — bấm "Lưu lên Google Calendar" để hoàn tất!`
        );
      } catch {
        setResignationCalendarModal({
          mode: 'single',
          gasAttempted: Boolean(trimmedGasUrl),
          items: [{ record: normalized, draft, templateUrl }],
        });
        showToast('📅 Đã chuẩn bị link tạo lịch Google Calendar 1-click.');
      } finally {
        setSyncingContractChangeCalIds((prev) => ({ ...prev, [normalized.id]: false }));
      }
    },
    [gasWebAppUrl, showToast, uiLang]
  );

  const handleBulkSyncContractChangesCalendar = useCallback(async () => {
    const activeRecords = contractChanges.filter((c) => c.paperworkStatus !== 'Hoàn tất');
    if (activeRecords.length === 0) {
      showToast(
        uiLang === 'jp'
          ? 'ℹ️ 未完了の契約変更・転籍案件がありません。'
          : 'ℹ️ Không có hồ sơ đổi hợp đồng nào đang chờ hạn nộp giấy tờ.'
      );
      return;
    }

    const prepared = activeRecords
      .map((rec) => {
        const normalized = normalizeAndAutoComputeContractChangeDates(rec);
        const draft = buildContractChangeCalendarEventDraft(normalized);
        if (!draft) return null;
        return {
          record: normalized,
          draft,
          templateUrl: buildGoogleCalendarTemplateUrl(draft),
        };
      })
      .filter(
        (
          item
        ): item is {
          record: ContractChangeRecord;
          draft: CalendarEventDraft;
          templateUrl: string;
        } => Boolean(item)
      );

    if (prepared.length === 0) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 変更年月日または提出期限を入力してから一括同期してください。'
          : '⚠️ Vui lòng cập nhật Ngày thay đổi hoặc Hạn nộp giấy tờ trước khi đồng bộ lịch.'
      );
      return;
    }

    const trimmedGasUrl = gasWebAppUrl.trim();
    setIsBulkSyncingContractChangesCal(true);
    try {
      const preparedById = new Map(prepared.map((p) => [p.record.id, p]));
      setContractChanges((prev) =>
        prev.map((c) => {
          const hit = preparedById.get(c.id);
          return hit
            ? {
                ...hit.record,
                googleCalendarEventLink: hit.templateUrl,
                updatedAt: new Date().toISOString(),
              }
            : c;
        })
      );

      if (trimmedGasUrl && isValidSafeGasUrl(trimmedGasUrl)) {
        await fetch(trimmedGasUrl, {
          method: 'POST',
          mode: 'no-cors',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            action: 'createBulkCalendarEvents',
            useCalendarApp: true,
            timeZone: 'Asia/Tokyo',
            reminderMinutes: [1440, 120],
            items: prepared.map(({ record, draft }) => ({
              entityType: 'contract_change',
              recordId: record.id,
              title: draft.eventTitle,
              eventTitle: draft.eventTitle,
              date: draft.dateIso,
              startIso: draft.startIso,
              endIso: draft.endIso,
              description: draft.description,
              reminderMinutes: [1440, 120],
            })),
          }),
        });
        showToast(
          `✅ Đã đẩy toàn bộ ${prepared.length} lịch hạn đổi hợp đồng qua GAS CalendarApp!`
        );
        return;
      }

      setResignationCalendarModal({
        mode: 'bulk',
        gasAttempted: false,
        items: prepared,
      });
      showToast(
        `📅 Đã chuẩn bị ${prepared.length} link Google Calendar cho hồ sơ 3-1-1 / 1-6別紙!`
      );
    } catch {
      setResignationCalendarModal({
        mode: 'bulk',
        gasAttempted: Boolean(trimmedGasUrl),
        items: prepared,
      });
      showToast(`📅 Đã mở danh sách ${prepared.length} link Google Calendar 1-click.`);
    } finally {
      setIsBulkSyncingContractChangesCal(false);
    }
  }, [contractChanges, gasWebAppUrl, showToast, uiLang]);

  const handleSaveContractChange = useCallback(
    (record: ContractChangeRecord, isNew: boolean) => {
      let protectedRec = normalizeAndAutoComputeContractChangeDates(record);
      setContractChanges((prev) => {
        const existing = prev.find((c) => c.id === record.id) || null;
        protectedRec = applyManualProtectionOnContractChangeSave(
          existing,
          normalizeAndAutoComputeContractChangeDates({
            ...record,
            updatedAt: new Date().toISOString(),
          })
        );
        return isNew
          ? [protectedRec, ...prev]
          : prev.map((c) => (c.id === protectedRec.id ? protectedRec : c));
      });
      requestImmediateServerSave();
      const labelName = protectedRec.fullName || protectedRec.fbName || '';
      showToast(
        isNew
          ? uiLang === 'jp'
            ? `✅ 契約変更・転籍案件を追加しました: ${labelName}`
            : `✅ Đã thêm hồ sơ chuyển đổi hợp đồng: ${labelName}`
          : uiLang === 'jp'
          ? `✅ 契約変更案件を更新しました（GAS上書き保護ON）: ${labelName}`
          : `✅ Đã cập nhật hồ sơ đổi hợp đồng (GAS保護ON): ${labelName}`
      );
    },
    [requestImmediateServerSave, showToast, uiLang]
  );

  const handleBulkUpdateContractChanges = useCallback((updatedRecords: ContractChangeRecord[]) => {
    setContractChanges(updatedRecords.map((r) => normalizeAndAutoComputeContractChangeDates(r)));
  }, []);

  const handleContractChangeStatusChange = useCallback(
    (record: ContractChangeRecord, nextStatus: string) => {
      const nowIso = new Date().toISOString();
      const prevProtected = Array.isArray(record.manualProtectedFields)
        ? record.manualProtectedFields
        : [];
      const updated: ContractChangeRecord = {
        ...record,
        paperworkStatus: nextStatus as ContractChangeRecord['paperworkStatus'],
        completedAt: nextStatus === 'Hoàn tất' ? record.completedAt || nowIso : '',
        updatedAt: nowIso,
        gasProtected: true,
        manualProtectedFields: Array.from(new Set([...prevProtected, 'paperworkStatus'])),
      };
      setContractChanges((prev) => prev.map((c) => (c.id === record.id ? updated : c)));
      showToast(
        uiLang === 'jp'
          ? `✅ ステータスを「${nextStatus}」に更新しました`
          : `✅ Đã chuyển trạng thái hồ sơ 3-1-1 sang "${nextStatus}"`
      );
    },
    [showToast, uiLang]
  );

  const handleMarkContractChangesComplete = useCallback(
    (ids: string[]) => {
      if (!ids.length) return;
      const targetSet = new Set(ids);
      const nowIso = new Date().toISOString();
      setContractChanges((prev) =>
        prev.map((c) => {
          if (!targetSet.has(c.id)) return c;
          const prevProtected = Array.isArray(c.manualProtectedFields)
            ? c.manualProtectedFields
            : [];
          return {
            ...c,
            paperworkStatus: 'Hoàn tất',
            completedAt: c.completedAt || nowIso,
            updatedAt: nowIso,
            gasProtected: true,
            manualProtectedFields: Array.from(new Set([...prevProtected, 'paperworkStatus'])),
          };
        })
      );
      showToast(
        uiLang === 'jp'
          ? `✅ ${ids.length}件の契約変更案件を『手続完了』に更新しました`
          : `✅ Đã chuyển ${ids.length} hồ sơ đổi hợp đồng sang "Hoàn tất"`
      );
    },
    [showToast, uiLang]
  );

  const handleDeleteContractChange = useCallback(
    (record: ContractChangeRecord) => {
      const labelName = record.fullName || record.fbName || '';
      setContractChanges((prev) => prev.filter((c) => c.id !== record.id));
      showToast(
        uiLang === 'jp'
          ? `🗑️ 契約変更案件を削除しました: ${labelName}`
          : `🗑️ Đã xóa hồ sơ chuyển đổi hợp đồng: ${labelName}`
      );
    },
    [showToast, uiLang]
  );

  const handleTransferResignationToContractChange = useCallback(
    (record: ResignationRecord) => {
      const converted = convertResignationToContractChangeRecord(record, 'contract_change');
      const displayName = getResignationDisplayName(record, uiLang);
      setContractChanges((prev) => {
        const existsIdx = prev.findIndex(
          (c) => c.id === converted.id || c.sourceResignationId === record.id
        );
        if (existsIdx >= 0) {
          const next = [...prev];
          next[existsIdx] = {
            ...next[existsIdx],
            ...converted,
            id: next[existsIdx].id,
            updatedAt: new Date().toISOString(),
          };
          return next;
        }
        return [converted, ...prev];
      });
      setActiveTab('contract_change');
      showToast(
        uiLang === 'jp'
          ? `✅ 「${displayName}」さんを契約変更・転籍管理 (3-1-1 / 1-6) へコピー・移動しました（退職者データも保持）`
          : `✅ Đã chuyển/sao chép "${displayName}" sang tab Chuyển đổi HĐ (3-1-1 / 1-6)`
      );
    },
    [showToast, uiLang]
  );

  // ==========================================================================
  // WEEKLY FOLLOW-UP (週1回フォロー連絡) HANDLERS
  // ==========================================================================
  const handleSaveWeeklyFollowups = useCallback(
    (nextRecords: WeeklyFollowupRecord[]) => {
      setWeeklyFollowups(nextRecords.map((item) => normalizeWeeklyFollowupDates(item)));
      requestImmediateServerSave();
    },
    [requestImmediateServerSave]
  );

  const handleSaveSingleWeeklyFollowup = useCallback(
    (record: WeeklyFollowupRecord, isNew = false) => {
      localMutationSeqRef.current += 1;
      dirtyPendingRef.current = true;
      const normalized = normalizeWeeklyFollowupDates({
        ...record,
        updatedAt: new Date().toISOString(),
      });
      setWeeklyFollowups((prev) =>
        isNew
          ? [normalized, ...prev]
          : prev.map((item) => (item.id === normalized.id ? normalized : item))
      );
      requestImmediateServerSave();
    },
    [requestImmediateServerSave]
  );

  const handleDeleteWeeklyFollowup = useCallback(
    (record: WeeklyFollowupRecord) => {
      setWeeklyFollowups((prev) => prev.filter((item) => item.id !== record.id));
      showToast(
        uiLang === 'jp'
          ? `🗑️ 週次フォロー対象者を削除しました: ${record.fullName}`
          : `🗑️ Đã xóa khỏi danh sách hỏi thăm tuần: ${record.fullName}`
      );
    },
    [showToast, uiLang]
  );

  const handleTransferWeeklyToResignation = useCallback(
    (
      record: WeeklyFollowupRecord,
      resignationDate: string,
      options?: WeeklyTransferToResignationOptions
    ) => {
      const converted = normalizeAndAutoComputeResignationDates(
        convertWeeklyFollowupToResignation(record, resignationDate, options)
      );
      setResignations((prev) => {
        const existingIdx = prev.findIndex(
          (r) =>
            r.id === converted.id ||
            (r.residenceCardNumber &&
              converted.residenceCardNumber &&
              r.residenceCardNumber.toUpperCase() === converted.residenceCardNumber.toUpperCase()) ||
            (r.fullName.trim().toLowerCase() === converted.fullName.trim().toLowerCase() &&
              r.previousCompany.trim().toLowerCase() ===
                converted.previousCompany.trim().toLowerCase())
        );
        if (existingIdx >= 0) {
          const existing = prev[existingIdx];
          const mergedTimeline = [
            ...(converted.lifecycleTimeline || []),
            ...(existing.lifecycleTimeline || []),
          ].slice(0, 20);
          const updatedExisting = applyManualProtectionOnResignationSave(existing, {
            ...existing,
            ...converted,
            id: existing.id,
            lifecycleTimeline: mergedTimeline,
          });
          const next = [...prev];
          next[existingIdx] = updatedExisting;
          return next;
        }
        return [converted, ...prev];
      });
      setWeeklyFollowups((prev) =>
        prev.map((w) =>
          w.id === record.id
            ? {
                ...w,
                reactionStatus: 'resigning_excluded' as const,
                transferredResignationId: converted.id,
                lifecycleTimeline: [
                  {
                    id: `tl_resig_${Date.now()}`,
                    date: converted.resignationDate || getJstTodayYmd(),
                    stage: 'resignation' as const,
                    titleJa: '退職者管理へ移行',
                    titleVi: 'Chuyển sang Quản lý nghỉ việc',
                    detail: converted.previousCompany,
                  },
                  ...(w.lifecycleTimeline || []),
                ].slice(0, 20),
                updatedAt: new Date().toISOString(),
              }
            : w
        )
      );
      showToast(
        uiLang === 'jp'
          ? `✅ 「${record.fullName}」さんを退職者管理へ移行しました（14日以内の入管届出期限・退職後4書類チェックを自動設定）`
          : `✅ Đã chuyển "${record.fullName}" sang Quản lý nghỉ việc (tự đặt hạn 14 ngày Nyukan & checklist 4 giấy tờ)`
      );
    },
    [showToast, uiLang]
  );

  const handleTransferCandidateToWeeklyFollowup = useCallback(
    (person: Candidate, isSchool: boolean) => {
      const todayIso = getJstTodayYmd();
      const nowIso = new Date().toISOString();
      const { records: nextRecords, record: targetRecord, mergedExisting } =
        upsertCandidateIntoWeeklyFollowups(person, weeklyFollowups, todayIso);
      setWeeklyFollowups(nextRecords);

      const displayName = getCandidateDisplayName(person, uiLang);
      const compName = person.naiteiCompany || person.proposedCompany || '';
      const tlEvent = {
        id: `tl_wf_move_${Date.now()}`,
        date: todayIso,
        stage: 'weekly_support' as const,
        titleJa: '支援中特定技能一覧へ移行',
        titleVi: 'Chuyển sang DS đang shien',
        detail: compName || undefined,
      };
      const updater = (list: Candidate[]) =>
        list.map((p) =>
          p.id === person.id
            ? {
                ...p,
                movedToWeeklyFollowupId: targetRecord.id,
                naiteiAcceptedDate: p.naiteiAcceptedDate || todayIso,
                lifecycleTimeline: [tlEvent, ...(p.lifecycleTimeline || [])].slice(0, 20),
                updatedAt: nowIso,
              }
            : p
        );
      if (isSchool) setSchoolStudents(updater);
      else setCandidates(updater);
      requestImmediateServerSave();

      showToast(
        mergedExisting
          ? uiLang === 'jp'
            ? `🚀 「${displayName}」さんを既存の支援中リストと重複統合しました`
            : `🚀 Đã gộp "${displayName}" vào hồ sơ đang shien sẵn có (không tạo trùng)`
          : uiLang === 'jp'
          ? `🚀 「${displayName}」さんを支援中特定技能一覧へ移行しました`
          : `🚀 Đã chuyển "${displayName}" sang DS Tokutei đang shien (支援中)`
      );
    },
    [weeklyFollowups, requestImmediateServerSave, showToast, uiLang]
  );

  const handleTestMessengerWebhook = useCallback(async () => {
    setIsTestingWebhook(true);
    try {
      const token = await getFirebaseIdToken();
      const headers: Record<string, string> = { 'Content-Type': 'application/json' };
      if (token) headers.Authorization = `Bearer ${token}`;

      const resp = await fetch('/api/webhooks/messenger/test', {
        method: 'POST',
        headers,
        body: JSON.stringify({}),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok || !data?.candidate) {
        throw new Error(data?.error || `HTTP ${resp.status}`);
      }
      const testCand = data.candidate as Candidate;
      setCandidates((prev) => [
        testCand,
        ...prev.filter((c) => c.id !== testCand.id),
      ]);
      setActiveTab('company');
      setMessengerLinkModalOpen(false);
      showToast(
        `✅ Đã nhận thử nghiệm từ Messenger và lưu vào FB会社公式: ${testCand.name}`
      );
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Test thất bại';
      showToast(`❌ Lỗi thử nghiệm Messenger: ${msg}`);
    } finally {
      setIsTestingWebhook(false);
    }
  }, [getFirebaseIdToken, showToast]);

  const handleSignInGoogle = async () => {
    setAuthLoading(true);
    try {
      const { calendarAccessToken } = await signInWithGooglePopup();
      setHasCalendarToken(Boolean(calendarAccessToken));
      showToast('Đã kết nối tài khoản Google, đang đồng bộ Cloud SQL...');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Đăng nhập thất bại';
      showToast(`Không thể đăng nhập Google: ${msg}`);
    } finally {
      setAuthLoading(false);
    }
  };

  const handleSignOut = async () => {
    try {
      await signOut(auth);
      clearCachedCalendarAccessToken();
      setHasCalendarToken(false);
      sqlHydratedForUidRef.current = null;
      setAuthStatus('signed_out');
      showToast('Đã đăng xuất Google (dữ liệu nội bộ vẫn được giữ nguyên)');
    } catch {
      showToast('Không thể đăng xuất lúc này');
    }
  };

  const fetchWebhookStatus = useCallback(async (token?: string | null) => {
    try {
      const headers: Record<string, string> = {};
      if (token) headers.Authorization = `Bearer ${token}`;
      const resp = await fetch('/api/webhooks/messenger/status', { headers });
      if (!resp.ok) return;
      const statusData = await resp.json();
      setWebhookStatus(statusData);
    } catch {
      // ignore transient webhook status error
    }
  }, []);

  useEffect(() => {
    void fetchWebhookStatus(null);
    const unsubAuth = onAuthStateChanged(auth, (user) => {
      setAuthUser(user);
      if (!user) {
        sqlHydratedForUidRef.current = null;
        latestIdTokenRef.current = null;
        setAuthStatus('signed_out');
      }
    });
    const unsubToken = onIdTokenChanged(auth, (user) => {
      if (!user) {
        latestIdTokenRef.current = null;
        return;
      }
      void user
        .getIdToken()
        .then((tok) => {
          latestIdTokenRef.current = tok;
        })
        .catch(() => {
          // ignore token refresh failure
        });
    });
    return () => {
      unsubAuth();
      unsubToken();
    };
  }, [fetchWebhookStatus]);

  const mergePendingWebhookCandidates = useCallback(
    (baseList: Candidate[], incomingList?: Candidate[]): Candidate[] => {
      if (!Array.isArray(incomingList) || incomingList.length === 0) {
        return baseList;
      }
      const next = [...baseList];
      for (const incoming of incomingList) {
        const idx = next.findIndex(
          (c) =>
            c.id === incoming.id ||
            (incoming.fbSenderId && c.fbSenderId === incoming.fbSenderId)
        );
        if (idx >= 0) {
          next[idx] = {
            ...next[idx],
            ...incoming,
            memo:
              incoming.memo && incoming.memo !== next[idx].memo
                ? incoming.memo
                : next[idx].memo,
          };
        } else {
          next.unshift(incoming);
        }
      }
      return next;
    },
    []
  );

  const latestPayloadRef = useRef({
    candidates,
    schoolStudents,
    kyujins,
    ptPartners,
    resignations,
    contractChanges,
    weeklyFollowups,
    nyukanCompanyMasters,
    nyukanSupportOrgs,
    kpiMonthlyTargets,
    kpiSettings,
    dailyFocusCompleted,
  });

  latestPayloadRef.current = {
    candidates,
    schoolStudents,
    kyujins,
    ptPartners,
    resignations,
    contractChanges,
    weeklyFollowups,
    nyukanCompanyMasters,
    nyukanSupportOrgs,
    kpiMonthlyTargets,
    kpiSettings,
    dailyFocusCompleted,
  };

  const executeServerSave = useCallback(
    async (override?: {
      payload?: typeof latestPayloadRef.current;
      updatedAt?: string;
      revision?: number;
    }) => {
      if (!auth.currentUser || authStatus !== 'signed_in') return false;
      if (saveInFlightRef.current) {
        queuedResaveRef.current = true;
        return false;
      }

      saveInFlightRef.current = true;
      setServerSaveState('saving');
      const revisionBeingSaved = override?.revision ?? localRevisionRef.current;
      const payloadToSave = override?.payload ?? latestPayloadRef.current;
      const updatedAtToSave =
        override?.updatedAt ?? (snapshotUpdatedAtRef.current || new Date().toISOString());

      try {
        const token = await auth.currentUser.getIdToken();
        if (!token) {
          setServerSaveState('error');
          return false;
        }
        latestIdTokenRef.current = token;

        const resp = await fetch('/api/save', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${token}`,
          },
          body: JSON.stringify({
            ...payloadToSave,
            updatedAt: updatedAtToSave,
          }),
        });

        if (!resp.ok) {
          setServerSaveState('error');
          return false;
        }

        const result = (await resp.json().catch(() => ({}))) as {
          ok?: boolean;
          storageMode?: string;
          savedAt?: string;
          updatedAt?: string;
        };

        const confirmedAt = result.savedAt || result.updatedAt || new Date().toISOString();
        if (result.storageMode) setServerStorageMode(result.storageMode);

        if (localRevisionRef.current === revisionBeingSaved) {
          dirtyPendingRef.current = false;
          setServerSaveState('saved');
          lastServerSavedAtRef.current = confirmedAt;
          setLastServerSavedAt(confirmedAt);
          writeSnapshotMeta({
            updatedAt: updatedAtToSave,
            revision: revisionBeingSaved,
            dirty: false,
            lastServerSavedAt: confirmedAt,
            lastLocalSavedAt: lastLocalSavedAtRef.current || confirmedAt,
          });
        } else {
          queuedResaveRef.current = true;
        }
        return true;
      } catch {
        setServerSaveState('error');
        return false;
      } finally {
        saveInFlightRef.current = false;
        if (queuedResaveRef.current) {
          queuedResaveRef.current = false;
          void executeServerSave();
        }
      }
    },
    [authStatus]
  );

  executeServerSaveRef.current = executeServerSave;

  const refreshCrmFromSql = useCallback(
    async (silent = false) => {
      if (!auth.currentUser || authStatus !== 'signed_in') {
        if (!silent) {
          await fetchWebhookStatus(null);
          showToast('ℹ️ Đang dùng chế độ làm việc mở (localStorage). Đăng nhập Google để đồng bộ Cloud SQL / Server.');
        }
        return;
      }
      if (silent && (dirtyPendingRef.current || saveInFlightRef.current || queuedResaveRef.current)) {
        return;
      }
      const seqAtRequestStart = localMutationSeqRef.current;
      if (!silent) setIsRefreshingSql(true);
      try {
        const token = await auth.currentUser.getIdToken();
        if (!token) return;
        latestIdTokenRef.current = token;
        const resp = await fetch('/api/crm/state', {
          headers: { Authorization: `Bearer ${token}` },
        });
        if (!resp.ok) return;

        const data = (await resp.json()) as {
          candidates?: Candidate[];
          schoolStudents?: Candidate[];
          kyujins?: KyujinCompany[];
          ptPartners?: PtPartner[];
          resignations?: ResignationRecord[];
          contractChanges?: ContractChangeRecord[];
          weeklyFollowups?: WeeklyFollowupRecord[];
          nyukanCompanyMasters?: NyukanCompanyMaster[];
          nyukanSupportOrgs?: RegisteredSupportOrgMaster[];
          kpiMonthlyTargets?: KpiMonthlyTargetMap;
          kpiSettings?: KpiEvaluationSettings;
          dailyFocusCompleted?: DailyFocusCompletionMap;
          pendingWebhookCandidates?: Candidate[];
          storageMode?: string;
          updatedAt?: string;
        };

        if (data.storageMode) setServerStorageMode(data.storageMode);
        const isServerBacked =
          data.storageMode === 'cloudsql' || data.storageMode === 'server_file';

        // Abort applying server snapshot if the user mutated state while fetch was in flight
        if (localMutationSeqRef.current !== seqAtRequestStart) {
          return;
        }

        const localMetaForPoll = readSnapshotMeta();
        const effectiveLocalPollMs = computeLatestSnapshotTimestampMs({
          updatedAt: snapshotUpdatedAtRef.current || localMetaForPoll?.updatedAt,
          exportedAt: localMetaForPoll?.exportedAt,
          lastLocalSavedAt: localMetaForPoll?.lastLocalSavedAt,
          candidates: latestPayloadRef.current.candidates,
          schoolStudents: latestPayloadRef.current.schoolStudents,
          resignations: latestPayloadRef.current.resignations,
          contractChanges: latestPayloadRef.current.contractChanges,
          weeklyFollowups: latestPayloadRef.current.weeklyFollowups,
        });
        const effectiveServerPollMs = computeLatestSnapshotTimestampMs({
          updatedAt: data.updatedAt,
          candidates: data.candidates,
          schoolStudents: data.schoolStudents,
          resignations: data.resignations,
          contractChanges: data.contractChanges,
          weeklyFollowups: data.weeklyFollowups,
        });

        const deletedIds = readDeletedIdTombstones();

        if (
          silent &&
          effectiveLocalPollMs > 0 &&
          (!effectiveServerPollMs || effectiveLocalPollMs > effectiveServerPollMs)
        ) {
          if (Array.isArray(data.pendingWebhookCandidates) && data.pendingWebhookCandidates.length > 0) {
            const validWebhooks = data.pendingWebhookCandidates.filter((c) => !deletedIds[c.id]);
            if (validWebhooks.length > 0) {
              setCandidates((prev) =>
                mergePendingWebhookCandidates(prev, validWebhooks)
              );
            }
          }
          if (dirtyPendingRef.current) {
            void executeServerSave();
          }
          return;
        }

        const mergeCandidateListNonDestructively = (
          prevList: Candidate[],
          incomingList: Candidate[]
        ): Candidate[] => {
          const prevMap = new Map(prevList.map((c) => [c.id, c]));
          const seenIds = new Set<string>();
          const merged: Candidate[] = [];
          for (const incRaw of incomingList) {
            if (!incRaw?.id || deletedIds[incRaw.id]) continue;
            const inc = migrateCandidateRecord(incRaw);
            seenIds.add(inc.id);
            const cur = prevMap.get(inc.id);
            if (!cur) {
              merged.push(inc);
              continue;
            }
            const curTs = cur.updatedAt ? Date.parse(cur.updatedAt) : 0;
            const incTs = inc.updatedAt ? Date.parse(inc.updatedAt) : 0;
            if (curTs > incTs) {
              merged.push(cur);
              continue;
            }
            merged.push({
              ...inc,
              contactAttemptCount: Math.max(
                cur.contactAttemptCount || 0,
                inc.contactAttemptCount || 0
              ),
              savedRirekisho: cur.savedRirekisho || inc.savedRirekisho,
            });
          }
          const localOnly = prevList.filter((c) => !seenIds.has(c.id) && !deletedIds[c.id]);
          return [...localOnly, ...merged];
        };

        if (dirtyPendingRef.current && !silent) {
          await executeServerSave();
        }

        if (localMutationSeqRef.current !== seqAtRequestStart) {
          return;
        }

        const curPayload = latestPayloadRef.current;
        const pendingApplies: Array<() => void> = [];

        if (isServerBacked && !dirtyPendingRef.current && Array.isArray(data.candidates)) {
          const validWebhooks = (data.pendingWebhookCandidates || []).filter((c) => !deletedIds[c.id]);
          const nonDestructive = mergeCandidateListNonDestructively(
            curPayload.candidates,
            data.candidates
          );
          const merged = attachRirekishoFromLocalStore(
            mergePendingWebhookCandidates(nonDestructive, validWebhooks)
          );
          if (JSON.stringify(curPayload.candidates) !== JSON.stringify(merged)) {
            pendingApplies.push(() => setCandidates(merged));
          }
        } else if (
          Array.isArray(data.pendingWebhookCandidates) &&
          data.pendingWebhookCandidates.length > 0
        ) {
          const validWebhooks = data.pendingWebhookCandidates.filter((c) => !deletedIds[c.id]);
          if (validWebhooks.length > 0) {
            setCandidates((prev) => mergePendingWebhookCandidates(prev, validWebhooks));
          }
        }

        if (isServerBacked && !dirtyPendingRef.current && Array.isArray(data.schoolStudents)) {
          const mergedStudents = attachRirekishoFromLocalStore(
            mergeCandidateListNonDestructively(curPayload.schoolStudents, data.schoolStudents)
          );
          if (JSON.stringify(curPayload.schoolStudents) !== JSON.stringify(mergedStudents)) {
            pendingApplies.push(() => setSchoolStudents(mergedStudents));
          }
        }

        if (isServerBacked && !dirtyPendingRef.current && Array.isArray(data.kyujins) && data.kyujins.length > 0) {
          const normalizedIncoming = deduplicateAndNormalizeKyujins(data.kyujins);
          if (JSON.stringify(curPayload.kyujins) !== JSON.stringify(normalizedIncoming)) {
            pendingApplies.push(() => setKyujins(normalizedIncoming));
          }
        }

        if (isServerBacked && !dirtyPendingRef.current && Array.isArray(data.ptPartners) && data.ptPartners.length > 0) {
          if (JSON.stringify(curPayload.ptPartners) !== JSON.stringify(data.ptPartners)) {
            const nextPt = data.ptPartners;
            pendingApplies.push(() => setPtPartners(nextPt));
          }
        }

        if (isServerBacked && !dirtyPendingRef.current && Array.isArray(data.resignations)) {
          const prevMap = new Map(curPayload.resignations.map((item) => [item.id, item]));
          const incomingIds = new Set<string>();
          const merged = data.resignations.map((incoming) => {
            incomingIds.add(incoming.id);
            const existing = prevMap.get(incoming.id);
            if (
              existing &&
              (existing.gasProtected ||
                (existing.manualProtectedFields && existing.manualProtectedFields.length > 0))
            ) {
              const existingTs = existing.updatedAt ? Date.parse(existing.updatedAt) : 0;
              const incomingTs = incoming.updatedAt ? Date.parse(incoming.updatedAt) : 0;
              if (existingTs > incomingTs) {
                return normalizeAndAutoComputeResignationDates(
                  mergeResignationWithGasProtection(
                    existing,
                    incoming as ResignationRecord & Record<string, unknown>,
                    true
                  )
                );
              }
            }
            return normalizeAndAutoComputeResignationDates({
              ...incoming,
              nationality: normalizeResignationNationality(incoming.nationality),
            });
          });
          const localOnly = curPayload.resignations.filter((item) => !incomingIds.has(item.id));
          const combined = [...localOnly, ...merged];
          if (JSON.stringify(curPayload.resignations) !== JSON.stringify(combined)) {
            pendingApplies.push(() => setResignations(combined));
          }
        }

        if (
          isServerBacked &&
          !dirtyPendingRef.current &&
          Array.isArray(data.contractChanges) &&
          data.contractChanges.length > 0
        ) {
          const prevMap = new Map(curPayload.contractChanges.map((item) => [item.id, item]));
          const incomingIds = new Set<string>();
          const merged = data.contractChanges.map((incoming) => {
            incomingIds.add(incoming.id);
            const existing = prevMap.get(incoming.id);
            if (
              existing &&
              (existing.gasProtected ||
                (existing.manualProtectedFields && existing.manualProtectedFields.length > 0))
            ) {
              const existingTs = existing.updatedAt ? Date.parse(existing.updatedAt) : 0;
              const incomingTs = incoming.updatedAt ? Date.parse(incoming.updatedAt) : 0;
              if (existingTs > incomingTs) return existing;
            }
            return normalizeAndAutoComputeContractChangeDates(incoming);
          });
          const localOnly = curPayload.contractChanges.filter((item) => !incomingIds.has(item.id));
          const combined = [...localOnly, ...merged];
          if (JSON.stringify(curPayload.contractChanges) !== JSON.stringify(combined)) {
            pendingApplies.push(() => setContractChanges(combined));
          }
        }

        if (
          isServerBacked &&
          !dirtyPendingRef.current &&
          Array.isArray(data.nyukanCompanyMasters) &&
          data.nyukanCompanyMasters.length > 0
        ) {
          const cleanedIncoming = cleanCompanyMastersList(data.nyukanCompanyMasters);
          const prevIds = new Set(curPayload.nyukanCompanyMasters.map((c) => c.id));
          const incIds = new Set(cleanedIncoming.map((c) => c.id));
          const merged = [
            ...curPayload.nyukanCompanyMasters.filter((c) => !incIds.has(c.id)),
            ...cleanedIncoming.map((c) => {
              const existing = prevIds.has(c.id)
                ? curPayload.nyukanCompanyMasters.find((x) => x.id === c.id)
                : undefined;
              return existing && !c.corporateNumber && existing.corporateNumber
                ? { ...c, corporateNumber: existing.corporateNumber }
                : c;
            }),
          ];
          if (JSON.stringify(curPayload.nyukanCompanyMasters) !== JSON.stringify(merged)) {
            pendingApplies.push(() => setNyukanCompanyMasters(merged));
          }
        }

        if (
          isServerBacked &&
          !dirtyPendingRef.current &&
          Array.isArray(data.nyukanSupportOrgs) &&
          data.nyukanSupportOrgs.length > 0
        ) {
          const incIds = new Set(data.nyukanSupportOrgs.map((s) => s.id));
          const merged = [
            ...curPayload.nyukanSupportOrgs.filter((s) => !incIds.has(s.id)),
            ...data.nyukanSupportOrgs,
          ];
          if (JSON.stringify(curPayload.nyukanSupportOrgs) !== JSON.stringify(merged)) {
            pendingApplies.push(() => setNyukanSupportOrgs(merged));
          }
        }

        if (
          isServerBacked &&
          !dirtyPendingRef.current &&
          Array.isArray(data.weeklyFollowups) &&
          data.weeklyFollowups.length > 0
        ) {
          const prevMap = new Map(curPayload.weeklyFollowups.map((item) => [item.id, item]));
          const incomingIds = new Set<string>();
          const merged = data.weeklyFollowups.map((incoming) => {
            incomingIds.add(incoming.id);
            const existing = prevMap.get(incoming.id);
            if (existing) {
              const existingTs = existing.updatedAt ? Date.parse(existing.updatedAt) : 0;
              const incomingTs = incoming.updatedAt ? Date.parse(incoming.updatedAt) : 0;
              if (existingTs > incomingTs) return existing;
            }
            return normalizeWeeklyFollowupDates(incoming);
          });
          const localOnly = curPayload.weeklyFollowups.filter((item) => !incomingIds.has(item.id));
          const combined = [...localOnly, ...merged];
          if (JSON.stringify(curPayload.weeklyFollowups) !== JSON.stringify(combined)) {
            pendingApplies.push(() => setWeeklyFollowups(combined));
          }
        }

        if (isServerBacked && !dirtyPendingRef.current && data.kpiSettings) {
          const sanitized = sanitizeKpiEvaluationSettings(data.kpiSettings);
          if (JSON.stringify(curPayload.kpiSettings) !== JSON.stringify(sanitized)) {
            pendingApplies.push(() => setKpiSettings(sanitized));
          }
        }

        if (isServerBacked && !dirtyPendingRef.current && data.kpiMonthlyTargets) {
          const nextTargets = { ...DEFAULT_KPI_MONTHLY_TARGETS, ...data.kpiMonthlyTargets };
          if (JSON.stringify(curPayload.kpiMonthlyTargets) !== JSON.stringify(nextTargets)) {
            pendingApplies.push(() => setKpiMonthlyTargets(nextTargets));
          }
        }

        if (pendingApplies.length > 0) {
          skipNextSqlSaveRef.current = true;
          pendingApplies.forEach((fn) => fn());
        }

        if (!silent) {
          await fetchWebhookStatus(token);
          showToast('Đã đồng bộ dữ liệu mới nhất từ Server & Messenger');
        }
      } catch {
        if (!silent) {
          showToast('Không thể làm mới dữ liệu lúc này');
        }
      } finally {
        if (!silent) setIsRefreshingSql(false);
      }
    },
    [authStatus, executeServerSave, fetchWebhookStatus, mergePendingWebhookCandidates, showToast]
  );

  // Load CRM snapshot & webhook status upon Google sign-in
  useEffect(() => {
    if (!authUser) return;
    if (sqlHydratedForUidRef.current === authUser.uid) return;

    let cancelled = false;
    const syncInitialFromSql = async () => {
      setAuthStatus('checking');

      try {
        const token = await authUser.getIdToken();
        if (!token || cancelled) return;
        latestIdTokenRef.current = token;

        const resp = await fetch('/api/crm/state', {
          headers: { Authorization: `Bearer ${token}` },
        });

        if (cancelled) return;

        if (resp.status === 401) {
          setAuthStatus('signed_out');
          return;
        }

        if (!resp.ok) {
          throw new Error(`HTTP ${resp.status}`);
        }

        const data = (await resp.json()) as {
          candidates?: Candidate[];
          schoolStudents?: Candidate[];
          kyujins?: KyujinCompany[];
          ptPartners?: PtPartner[];
          resignations?: ResignationRecord[];
          contractChanges?: ContractChangeRecord[];
          weeklyFollowups?: WeeklyFollowupRecord[];
          nyukanCompanyMasters?: NyukanCompanyMaster[];
          nyukanSupportOrgs?: RegisteredSupportOrgMaster[];
          kpiMonthlyTargets?: KpiMonthlyTargetMap;
          kpiSettings?: KpiEvaluationSettings;
          dailyFocusCompleted?: DailyFocusCompletionMap;
          pendingWebhookCandidates?: Candidate[];
          hasExistingData?: boolean;
          storageMode?: string;
          updatedAt?: string;
        };

        if (cancelled) return;

        if (data.storageMode) setServerStorageMode(data.storageMode);
        setAuthStatus('signed_in');
        void fetchWebhookStatus(token);

        const localMeta = readSnapshotMeta();
        const autoBackup = readAutoBackupSnapshot();
        const currentLocalState = latestPayloadRef.current;
        const hasPersistedLocalStorage = Boolean(
          hadInitialLocalStorageRef.current ||
            localMeta?.dirty ||
            localMeta?.updatedAt ||
            localMeta?.lastLocalSavedAt ||
            autoBackup
        );

        const serverUpdatedAt = typeof data.updatedAt === 'string' ? data.updatedAt : '';
        const localUpdatedMs = computeLatestSnapshotTimestampMs({
          updatedAt: snapshotUpdatedAtRef.current || localMeta?.updatedAt || autoBackup?.updatedAt,
          exportedAt: localMeta?.exportedAt || autoBackup?.exportedAt,
          lastLocalSavedAt: localMeta?.lastLocalSavedAt,
          candidates: currentLocalState.candidates,
          schoolStudents: currentLocalState.schoolStudents,
          resignations: currentLocalState.resignations,
          contractChanges: currentLocalState.contractChanges,
          weeklyFollowups: currentLocalState.weeklyFollowups,
        });
        const serverUpdatedMs = computeLatestSnapshotTimestampMs({
          updatedAt: serverUpdatedAt,
          candidates: data.candidates,
          schoolStudents: data.schoolStudents,
          resignations: data.resignations,
          contractChanges: data.contractChanges,
          weeklyFollowups: data.weeklyFollowups,
        });
        const localIsNewer =
          Boolean(localMeta?.dirty) ||
          dirtyPendingRef.current ||
          (hasPersistedLocalStorage &&
            localUpdatedMs > 0 &&
            (!serverUpdatedMs || localUpdatedMs > serverUpdatedMs));

        const deletedIds = readDeletedIdTombstones();

        if (data.hasExistingData && !localIsNewer) {
          skipNextSqlSaveRef.current = true;
          const serverCandidates = (Array.isArray(data.candidates) ? data.candidates : [])
            .filter((c) => Boolean(c?.id) && !deletedIds[c.id])
            .map(migrateCandidateRecord);
          const serverCandIds = new Set(serverCandidates.map((c) => c.id));
          // Preserve any newer locally-added non-seed records that were not synced yet
          const preservedLocalCands = hasPersistedLocalStorage
            ? currentLocalState.candidates.filter((c) => {
                if (!c?.id || deletedIds[c.id]) return false;
                if (serverCandIds.has(c.id)) return false;
                const ts = parseTimestampSafeMs(c.updatedAt);
                return !c.id.startsWith('cand_init_') && ts > serverUpdatedMs;
              })
            : [];
          const loadedCandidates = attachRirekishoFromLocalStore([
            ...preservedLocalCands,
            ...serverCandidates,
          ]);
          const validWebhooks = (data.pendingWebhookCandidates || []).filter(
            (c) => !deletedIds[c.id]
          );
          const mergedWebhooks = mergePendingWebhookCandidates(
            loadedCandidates,
            validWebhooks
          );
          const serverStudents = (Array.isArray(data.schoolStudents) ? data.schoolStudents : [])
            .filter((s) => Boolean(s?.id) && !deletedIds[s.id])
            .map(migrateCandidateRecord);
          const serverStuIds = new Set(serverStudents.map((s) => s.id));
          const preservedLocalStudents = hasPersistedLocalStorage
            ? currentLocalState.schoolStudents.filter((s) => {
                if (!s?.id || deletedIds[s.id]) return false;
                if (serverStuIds.has(s.id)) return false;
                const ts = parseTimestampSafeMs(s.updatedAt);
                return !s.id.startsWith('stu_init_') && ts > serverUpdatedMs;
              })
            : [];
          const loadedStudents = attachRirekishoFromLocalStore([
            ...preservedLocalStudents,
            ...serverStudents,
          ]);
          let needsCleanup = false;
          try {
            needsCleanup = localStorage.getItem(CHANNEL_CLEANUP_VERSION_KEY) !== 'done';
          } catch {
            needsCleanup = false;
          }
          if (needsCleanup) {
            const cleaned = cleanupAndReclassifyCandidates(mergedWebhooks, loadedStudents);
            setCandidates(cleaned.candidates);
            setSchoolStudents(cleaned.schoolStudents);
            try {
              localStorage.setItem(CHANNEL_CLEANUP_VERSION_KEY, 'done');
            } catch {
              // ignore
            }
          } else {
            setCandidates(mergedWebhooks);
            setSchoolStudents(loadedStudents);
          }
          setKyujins(
            Array.isArray(data.kyujins)
              ? deduplicateAndNormalizeKyujins(data.kyujins)
              : []
          );
          setPtPartners(Array.isArray(data.ptPartners) ? data.ptPartners : []);
          if (Array.isArray(data.resignations) && data.resignations.length > 0) {
            setResignations(
              data.resignations.map((r) =>
                normalizeAndAutoComputeResignationDates({
                  ...r,
                  nationality: normalizeResignationNationality(r.nationality),
                })
              )
            );
          }
          if (Array.isArray(data.contractChanges) && data.contractChanges.length > 0) {
            setContractChanges(
              data.contractChanges.map((c) => normalizeAndAutoComputeContractChangeDates(c))
            );
          }
          if (Array.isArray(data.weeklyFollowups) && data.weeklyFollowups.length > 0) {
            setWeeklyFollowups(
              data.weeklyFollowups.map((w) => normalizeWeeklyFollowupDates(w))
            );
          }
          if (Array.isArray(data.nyukanCompanyMasters) && data.nyukanCompanyMasters.length > 0) {
            setNyukanCompanyMasters(cleanCompanyMastersList(data.nyukanCompanyMasters));
          }
          if (Array.isArray(data.nyukanSupportOrgs) && data.nyukanSupportOrgs.length > 0) {
            setNyukanSupportOrgs(data.nyukanSupportOrgs);
          }
          if (data.kpiMonthlyTargets) {
            setKpiMonthlyTargets({ ...DEFAULT_KPI_MONTHLY_TARGETS, ...data.kpiMonthlyTargets });
          }
          if (data.kpiSettings) {
            setKpiSettings(sanitizeKpiEvaluationSettings(data.kpiSettings));
          }
          if (data.dailyFocusCompleted) {
            setDailyFocusCompleted(data.dailyFocusCompleted);
          }

          const syncedStamp =
            serverUpdatedAt ||
            (serverUpdatedMs > 0 ? new Date(serverUpdatedMs).toISOString() : new Date().toISOString());
          dirtyPendingRef.current = false;
          snapshotUpdatedAtRef.current = syncedStamp;
          setServerSaveState('saved');
          lastServerSavedAtRef.current = syncedStamp;
          setLastServerSavedAt(syncedStamp);
          writeSnapshotMeta({
            updatedAt: syncedStamp,
            revision: localRevisionRef.current,
            dirty: false,
            lastServerSavedAt: syncedStamp,
            lastLocalSavedAt: localMeta?.lastLocalSavedAt || syncedStamp,
          });
        } else {
          // Local data is newer OR server has no existing data yet -> preserve localStorage & push to server
          const currentLocal = latestPayloadRef.current;
          const seedCandidates = attachRirekishoFromLocalStore(
            mergePendingWebhookCandidates(
              currentLocal.candidates.length > 0
                ? currentLocal.candidates
                : readFallbackCandidates(),
              data.pendingWebhookCandidates
            )
          );
          const seedSchools = attachRirekishoFromLocalStore(
            currentLocal.schoolStudents.length > 0
              ? currentLocal.schoolStudents
              : readFallbackSchoolStudents()
          );
          const seedKyujins =
            currentLocal.kyujins.length > 0 ? currentLocal.kyujins : readFallbackKyujins();
          const seedPt =
            currentLocal.ptPartners.length > 0 ? currentLocal.ptPartners : readFallbackPtPartners();
          const seedResignations =
            currentLocal.resignations.length > 0
              ? currentLocal.resignations
              : readFallbackResignations();
          const seedContractChanges =
            currentLocal.contractChanges.length > 0
              ? currentLocal.contractChanges
              : readFallbackContractChanges();
          const seedWeeklyFollowups =
            currentLocal.weeklyFollowups.length > 0
              ? currentLocal.weeklyFollowups
              : readFallbackWeeklyFollowups();
          const seedNyukanCompanies =
            currentLocal.nyukanCompanyMasters.length > 0
              ? currentLocal.nyukanCompanyMasters
              : cleanCompanyMastersList(readFallbackNyukanCompanies());
          const seedNyukanSupportOrgs =
            currentLocal.nyukanSupportOrgs.length > 0
              ? currentLocal.nyukanSupportOrgs
              : readFallbackNyukanSupportOrgs();

          if (
            Array.isArray(data.pendingWebhookCandidates) &&
            data.pendingWebhookCandidates.length > 0
          ) {
            skipNextSqlSaveRef.current = true;
            setCandidates(seedCandidates);
          }

          const pushUpdatedAt =
            localMeta?.updatedAt ||
            (localUpdatedMs > 0 ? new Date(localUpdatedMs).toISOString() : new Date().toISOString());
          snapshotUpdatedAtRef.current = pushUpdatedAt;
          setServerSaveState('saving');

          const saveResp = await fetch('/api/save', {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              Authorization: `Bearer ${token}`,
            },
            body: JSON.stringify({
              candidates: seedCandidates,
              schoolStudents: seedSchools,
              kyujins: seedKyujins,
              ptPartners: seedPt,
              resignations: seedResignations,
              contractChanges: seedContractChanges,
              weeklyFollowups: seedWeeklyFollowups,
              nyukanCompanyMasters: seedNyukanCompanies,
              nyukanSupportOrgs: seedNyukanSupportOrgs,
              kpiMonthlyTargets: currentLocal.kpiMonthlyTargets,
              kpiSettings: currentLocal.kpiSettings,
              dailyFocusCompleted: currentLocal.dailyFocusCompleted,
              updatedAt: pushUpdatedAt,
            }),
          });
          if (saveResp.ok) {
            const saveJson = (await saveResp.json().catch(() => ({}))) as {
              savedAt?: string;
              storageMode?: string;
            };
            const confirmedAt = saveJson.savedAt || new Date().toISOString();
            if (saveJson.storageMode) setServerStorageMode(saveJson.storageMode);
            dirtyPendingRef.current = false;
            setServerSaveState('saved');
            lastServerSavedAtRef.current = confirmedAt;
            setLastServerSavedAt(confirmedAt);
            writeSnapshotMeta({
              updatedAt: pushUpdatedAt,
              revision: localRevisionRef.current,
              dirty: false,
              lastServerSavedAt: confirmedAt,
              lastLocalSavedAt: localMeta?.lastLocalSavedAt || confirmedAt,
            });
          } else {
            setServerSaveState('error');
          }
        }
        sqlHydratedForUidRef.current = authUser.uid;
      } catch {
        if (!cancelled) {
          setAuthStatus('signed_in');
          sqlHydratedForUidRef.current = authUser.uid;
        }
      }
    };

    syncInitialFromSql();
    return () => {
      cancelled = true;
    };
  }, [authUser, fetchWebhookStatus, mergePendingWebhookCandidates]);

  // Background poll every 20s for newly arrived Messenger Webhook candidates / other device edits
  useEffect(() => {
    if (authStatus !== 'signed_in' || viewMode !== 'workspace') return;
    const timer = setInterval(() => {
      if (
        !sqlSyncTimerRef.current &&
        !dirtyPendingRef.current &&
        !saveInFlightRef.current
      ) {
        void refreshCrmFromSql(true);
      }
    }, 20000);
    return () => clearInterval(timer);
  }, [authStatus, viewMode, refreshCrmFromSql]);

  // Flush unsaved CRM changes when page hides / unloads / closes
  useEffect(() => {
    const flushOnLeave = () => {
      if (
        !dirtyPendingRef.current ||
        authStatus !== 'signed_in' ||
        !latestIdTokenRef.current
      ) {
        return;
      }
      if (sqlSyncTimerRef.current) {
        clearTimeout(sqlSyncTimerRef.current);
        sqlSyncTimerRef.current = null;
      }
      try {
        const bodyStr = JSON.stringify({
          ...latestPayloadRef.current,
          updatedAt: snapshotUpdatedAtRef.current || new Date().toISOString(),
        });
        void fetch('/api/save', {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${latestIdTokenRef.current}`,
          },
          body: bodyStr,
          keepalive: bodyStr.length < 60_000,
        }).catch(() => {
          // local backup is already persisted in localStorage
        });
      } catch {
        // ignore serialization issues on unload
      }
    };

    const handleVisibilityChange = () => {
      if (document.visibilityState === 'hidden') {
        flushOnLeave();
      }
    };
    window.addEventListener('pagehide', flushOnLeave);
    document.addEventListener('visibilitychange', handleVisibilityChange);
    return () => {
      window.removeEventListener('pagehide', flushOnLeave);
      document.removeEventListener('visibilitychange', handleVisibilityChange);
    };
  }, [authStatus]);

  // Always-ON auto-save (Local Backup + Server POST /api/save), completely independent of GAS上書き保護中
  useEffect(() => {
    if (!hasMountedPersistRef.current) {
      hasMountedPersistRef.current = true;
      return;
    }

    if (skipNextSqlSaveRef.current) {
      skipNextSqlSaveRef.current = false;
      return;
    }

    localMutationSeqRef.current += 1;
    hadInitialLocalStorageRef.current = true;
    const nowIso = new Date().toISOString();
    localRevisionRef.current += 1;
    snapshotUpdatedAtRef.current = nowIso;
    dirtyPendingRef.current = true;
    lastLocalSavedAtRef.current = nowIso;
    setLastLocalSavedAt(nowIso);

    writeSnapshotMeta({
      updatedAt: nowIso,
      revision: localRevisionRef.current,
      dirty: true,
      lastServerSavedAt: lastServerSavedAtRef.current || undefined,
      lastLocalSavedAt: nowIso,
    });
    writeAutoBackupSnapshot({
      updatedAt: nowIso,
      ...latestPayloadRef.current,
    });

    if (
      authStatusRef.current !== 'signed_in' ||
      !authUserRef.current ||
      sqlHydratedForUidRef.current !== authUserRef.current.uid
    ) {
      return;
    }

    if (immediateSavePendingRef.current) {
      immediateSavePendingRef.current = false;
      if (immediateSaveFallbackTimerRef.current) {
        clearTimeout(immediateSaveFallbackTimerRef.current);
        immediateSaveFallbackTimerRef.current = null;
      }
      if (sqlSyncTimerRef.current) {
        clearTimeout(sqlSyncTimerRef.current);
        sqlSyncTimerRef.current = null;
      }
      setServerSaveState('saving');
      void executeServerSaveRef.current();
      return;
    }

    setServerSaveState('saving');
    if (!sqlSyncTimerRef.current) {
      sqlSyncTimerRef.current = setTimeout(() => {
        sqlSyncTimerRef.current = null;
        void executeServerSaveRef.current();
      }, 250);
    }
  }, [
    candidates,
    schoolStudents,
    kyujins,
    ptPartners,
    resignations,
    contractChanges,
    weeklyFollowups,
    nyukanCompanyMasters,
    nyukanSupportOrgs,
    kpiMonthlyTargets,
    kpiSettings,
    dailyFocusCompleted,
  ]);

  // Hydrate any offloaded CV / portrait photo payloads stored in IndexedDB on startup
  useEffect(() => {
    let cancelled = false;
    void loadCandidateCvsFromIdb().then((cvMap) => {
      if (cancelled || !cvMap || Object.keys(cvMap).length === 0) return;
      const mergeCv = (list: Candidate[]): Candidate[] => {
        let changed = false;
        const next = list.map((cand) => {
          const storedCv = cvMap[cand.id];
          if (!storedCv) return cand;
          const missingEntireCv = !cand.savedRirekisho;
          const missingPhoto =
            Boolean(storedCv.draft?.photoDataUrl) && !cand.savedRirekisho?.draft?.photoDataUrl;
          if (missingEntireCv) {
            changed = true;
            return { ...cand, savedRirekisho: storedCv };
          }
          if (missingPhoto && cand.savedRirekisho) {
            changed = true;
            return {
              ...cand,
              savedRirekisho: {
                ...cand.savedRirekisho,
                draft: {
                  ...cand.savedRirekisho.draft,
                  photoDataUrl: storedCv.draft.photoDataUrl,
                },
              },
            };
          }
          return cand;
        });
        return changed ? next : list;
      };
      setCandidates((prev) => mergeCv(prev));
      setSchoolStudents((prev) => mergeCv(prev));
    });
    return () => {
      cancelled = true;
    };
  }, []);

  const oneTimeChannelCleanupRanRef = useRef(false);
  useEffect(() => {
    if (oneTimeChannelCleanupRanRef.current) return;
    oneTimeChannelCleanupRanRef.current = true;
    if (!hadInitialLocalStorageRef.current) return;
    try {
      if (localStorage.getItem(CHANNEL_CLEANUP_VERSION_KEY) === 'done') return;
    } catch {
      return;
    }
    const cleaned = cleanupAndReclassifyCandidates(candidates, schoolStudents);
    if (cleaned.changedCount > 0) {
      setCandidates(cleaned.candidates);
      setSchoolStudents(cleaned.schoolStudents);
    }
    try {
      localStorage.setItem(CHANNEL_CLEANUP_VERSION_KEY, 'done');
    } catch {
      // ignore storage errors
    }
  }, [candidates, schoolStudents]);

  useEffect(() => {
    if (!candidatesMountedPersistRef.current) {
      candidatesMountedPersistRef.current = true;
      if (!hadInitialLocalStorageRef.current) return;
    }
    void persistCandidatesWithIdbFallback(STORAGE_KEYS.CANDIDATES, candidates);
  }, [candidates]);

  useEffect(() => {
    if (!schoolStudentsMountedPersistRef.current) {
      schoolStudentsMountedPersistRef.current = true;
      if (!hadInitialLocalStorageRef.current) return;
    }
    void persistCandidatesWithIdbFallback(STORAGE_KEYS.SCHOOL_STUDENTS, schoolStudents);
  }, [schoolStudents]);

  useEffect(() => {
    persistJsonWithQuotaCheck(STORAGE_KEYS.KYUJINS, kyujins);
  }, [kyujins]);

  useEffect(() => {
    persistJsonWithQuotaCheck(STORAGE_KEYS.PT_PARTNERS, ptPartners);
  }, [ptPartners]);

  useEffect(() => {
    persistJsonWithQuotaCheck(STORAGE_KEYS.RESIGNATIONS, resignations);
  }, [resignations]);

  useEffect(() => {
    persistJsonWithQuotaCheck(STORAGE_KEYS.CONTRACT_CHANGES, contractChanges);
  }, [contractChanges]);

  useEffect(() => {
    persistJsonWithQuotaCheck(STORAGE_KEYS.WEEKLY_FOLLOWUPS, weeklyFollowups);
  }, [weeklyFollowups]);

  useEffect(() => {
    persistJsonWithQuotaCheck(STORAGE_KEYS.NYUKAN_COMPANIES, nyukanCompanyMasters);
  }, [nyukanCompanyMasters]);

  useEffect(() => {
    persistJsonWithQuotaCheck(STORAGE_KEYS.NYUKAN_SUPPORT_ORGS, nyukanSupportOrgs);
  }, [nyukanSupportOrgs]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.DAILY_FOCUS, JSON.stringify(dailyFocusCompleted));
    } catch {
      // ignore quota errors
    }
  }, [dailyFocusCompleted]);

  useEffect(() => {
    try {
      localStorage.setItem(
        STORAGE_KEYS.KPI_MONTHLY_TARGETS,
        JSON.stringify(kpiMonthlyTargets)
      );
    } catch {
      // ignore quota errors
    }
  }, [kpiMonthlyTargets]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.KPI_SETTINGS, JSON.stringify(kpiSettings));
    } catch {
      // ignore quota errors
    }
  }, [kpiSettings]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.GAS_URL, gasWebAppUrl);
    } catch {
      // ignore quota errors
    }
  }, [gasWebAppUrl]);

  // ==========================================================================
  // RIREKISHO AUTO-SAVE, PHOTO, EXPORT & FILE/CHAT AUTO-FILL PARSER
  // ==========================================================================
  const persistCandidateRirekisho = useCallback(
    (
      person: Candidate,
      record: SavedRirekishoRecord,
      options?: { syncBasicProfile?: boolean }
    ) => {
      const isSchool = Boolean(person._isSchool || person.channel === 'school');
      const d = record.draft;
      const updater = (list: Candidate[]) =>
        list.map((c) => {
          if (c.id !== person.id) return c;
          const next: Candidate = {
            ...c,
            savedRirekisho: record,
          };
          if (options?.syncBasicProfile) {
            if (!next.furigana && d.furigana) next.furigana = d.furigana;
            if (!next.birthDate && d.birthDate) next.birthDate = d.birthDate;
            if (!next.age && d.age) next.age = d.age;
            if (!next.gender && d.gender) next.gender = d.gender;
            if (!next.postalCode && d.postalCode) next.postalCode = d.postalCode;
            if (!next.address && d.address) next.address = d.address;
            if (!next.phone && d.phone) next.phone = d.phone;
            if (!next.email && d.email) next.email = d.email;
            if ((!next.nationality || next.nationality === '国籍不明') && d.nationality) {
              next.nationality = d.nationality;
            }
            if (!next.visaExpiry && d.visaExpiry) next.visaExpiry = d.visaExpiry;
            if (!next.visaStatus && d.visaStatus) next.visaStatus = d.visaStatus;
          }
          return next;
        });

      upsertRirekishoEntriesToLocalStore([{ ...person, savedRirekisho: record }]);
      if (isSchool) {
        setSchoolStudents(updater);
      } else {
        setCandidates(updater);
      }
      rirekishoSavedSnapshotRef.current = JSON.stringify(record.draft);
    },
    []
  );

  const openRirekishoModalForCandidate = useCallback((person: Candidate) => {
    const existing = person.savedRirekisho;
    const initialDraft = getInitialRirekishoDraftForCandidate(person);
    rirekishoSavedSnapshotRef.current = JSON.stringify(initialDraft);
    setRirekishoStatusBanner(null);
    setRirekishoChatInput(person.memo || '');
    setRirekishoModal({
      person,
      draft: initialDraft,
      sourceFileName: existing?.sourceFileName,
      exportedFileName: existing?.exportedFileName,
      exportedAt: existing?.exportedAt,
      hasSavedVersion: Boolean(existing?.draft),
      lastSavedAt: existing?.updatedAt,
      showUploadTools: false,
    });
  }, []);

  const handleCreateRirekishoFromResignation = useCallback(
    (record: ResignationRecord) => {
      const allExisting = [...candidates, ...schoolStudents];
      const existing = findMatchingCandidateForResignation(record, allExisting);
      if (existing) {
        openRirekishoModalForCandidate(existing);
        return;
      }
      const baseCand = convertResignationToCandidate(record);
      const prefilledCand: Candidate = {
        ...baseCand,
        birthDate: record.birthDate || '',
        gender: record.gender || '',
      };
      setCandidates((prev) => [prefilledCand, ...prev]);
      setResignations((prev) =>
        prev.map((r) => (r.id === record.id ? { ...r, convertedCandidateId: prefilledCand.id } : r))
      );
      openRirekishoModalForCandidate(prefilledCand);
      showToast(
        uiLang === 'jp'
          ? `📝 「${record.fullName}」さんの求職者レコードを作成し、履歴書フォームを開きました`
          : `📝 Đã tạo hồ sơ ứng viên "${record.fullName}" và mở form Rirekisho`
      );
    },
    [candidates, schoolStudents, openRirekishoModalForCandidate, showToast, uiLang]
  );

  useEffect(() => {
    if (!rirekishoModal) {
      if (rirekishoAutoSaveTimerRef.current) {
        clearTimeout(rirekishoAutoSaveTimerRef.current);
        rirekishoAutoSaveTimerRef.current = null;
      }
      return;
    }

    const serialized = JSON.stringify(rirekishoModal.draft);
    if (serialized === rirekishoSavedSnapshotRef.current) return;

    if (rirekishoAutoSaveTimerRef.current) {
      clearTimeout(rirekishoAutoSaveTimerRef.current);
    }

    const activeSnapshot = rirekishoModal;
    rirekishoAutoSaveTimerRef.current = setTimeout(() => {
      rirekishoAutoSaveTimerRef.current = null;
      const nowIso = new Date().toISOString();
      const record: SavedRirekishoRecord = {
        draft: activeSnapshot.draft,
        sourceFileName: activeSnapshot.sourceFileName,
        exportedFileName: activeSnapshot.exportedFileName,
        exportedAt: activeSnapshot.exportedAt,
        updatedAt: nowIso,
      };
      persistCandidateRirekisho(activeSnapshot.person, record);
      setRirekishoModal((prev) =>
        prev && prev.person.id === activeSnapshot.person.id
          ? {
              ...prev,
              hasSavedVersion: true,
              lastSavedAt: nowIso,
              person: { ...prev.person, savedRirekisho: record },
            }
          : prev
      );
    }, 550);

    return () => {
      if (rirekishoAutoSaveTimerRef.current) {
        clearTimeout(rirekishoAutoSaveTimerRef.current);
        rirekishoAutoSaveTimerRef.current = null;
      }
    };
  }, [rirekishoModal, persistCandidateRirekisho]);

  const handleSaveRirekishoManual = () => {
    if (!rirekishoModal) return;
    if (rirekishoAutoSaveTimerRef.current) {
      clearTimeout(rirekishoAutoSaveTimerRef.current);
      rirekishoAutoSaveTimerRef.current = null;
    }
    const nowIso = new Date().toISOString();
    const record: SavedRirekishoRecord = {
      draft: rirekishoModal.draft,
      sourceFileName: rirekishoModal.sourceFileName,
      exportedFileName: rirekishoModal.exportedFileName,
      exportedAt: rirekishoModal.exportedAt,
      updatedAt: nowIso,
    };
    persistCandidateRirekisho(rirekishoModal.person, record, { syncBasicProfile: true });
    setRirekishoModal((prev) =>
      prev
        ? {
            ...prev,
            hasSavedVersion: true,
            lastSavedAt: nowIso,
            person: { ...prev.person, savedRirekisho: record },
          }
        : prev
    );
    setRirekishoStatusBanner({ type: 'success', text: t.rirekisho.savedToast });
    requestImmediateServerSave();
    showToast(t.rirekisho.savedToast);
  };

  const handleCloseRirekishoModal = () => {
    if (rirekishoAutoSaveTimerRef.current) {
      clearTimeout(rirekishoAutoSaveTimerRef.current);
      rirekishoAutoSaveTimerRef.current = null;
    }
    if (rirekishoModal) {
      const serialized = JSON.stringify(rirekishoModal.draft);
      if (serialized !== rirekishoSavedSnapshotRef.current) {
        const nowIso = new Date().toISOString();
        persistCandidateRirekisho(rirekishoModal.person, {
          draft: rirekishoModal.draft,
          sourceFileName: rirekishoModal.sourceFileName,
          exportedFileName: rirekishoModal.exportedFileName,
          exportedAt: rirekishoModal.exportedAt,
          updatedAt: nowIso,
        });
      }
    }
    setRirekishoModal(null);
  };

  const handleUploadRirekishoPhoto = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !rirekishoModal) return;
    try {
      const compressed = await compressImageFileToBase64(file, 480, 0.8);
      const photoDataUrl = `data:${compressed.mimeType};base64,${compressed.base64Data}`;
      const nextDraft: RirekishoDraft = {
        ...rirekishoModal.draft,
        photoDataUrl,
      };
      const nowIso = new Date().toISOString();
      const record: SavedRirekishoRecord = {
        draft: nextDraft,
        sourceFileName: rirekishoModal.sourceFileName,
        exportedFileName: rirekishoModal.exportedFileName,
        exportedAt: rirekishoModal.exportedAt,
        updatedAt: nowIso,
      };
      persistCandidateRirekisho(rirekishoModal.person, record);
      setRirekishoModal((prev) =>
        prev
          ? {
              ...prev,
              draft: nextDraft,
              hasSavedVersion: true,
              lastSavedAt: nowIso,
              person: { ...prev.person, savedRirekisho: record },
            }
          : prev
      );
      showToast(t.rirekisho.photoUploadedToast);
    } catch {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 証明写真の読み込みに失敗しました'
          : '⚠️ Không thể đọc file ảnh chân dung'
      );
    }
  };

  const applyExtractedRirekishoToDraft = (
    extracted: Record<string, unknown> = {},
    sourceFileName?: string
  ) => {
    if (!extracted || typeof extracted !== 'object') return 0;

    const scalarMappings: Array<[string[], keyof RirekishoDraft]> = [
      [['furigana'], 'furigana'],
      [['fullName', 'name'], 'fullName'],
      [['birthDate'], 'birthDate'],
      [['gender'], 'gender'],
      [['postalCode'], 'postalCode'],
      [['address'], 'address'],
      [['phone'], 'phone'],
      [['email'], 'email'],
      [['nationality'], 'nationality'],
      [['visaExpiry'], 'visaExpiry'],
      [['visaType', 'visaStatus'], 'visaStatus'],
      [['nativeLanguage'], 'nativeLanguage'],
      [['spokenLanguages', 'availableLanguages'], 'availableLanguages'],
      [['speakingLevel', 'caSpeaking'], 'caSpeaking'],
      [['listeningLevel', 'caListening'], 'caListening'],
      [['motivation'], 'motivation'],
      [['selfPr'], 'selfPr'],
      [['allergies', 'allergy'], 'allergy'],
      [['dependentsCount'], 'dependentsCount'],
      [['hasSpouse', 'spouse'], 'spouse'],
      [['spouseSupportObligation', 'spouseSupport'], 'spouseSupport'],
      [['wishes', 'personalRequests'], 'personalRequests'],
    ];

    const resolvedScalars: Partial<Record<keyof RirekishoDraft, string>> = {};
    let filledCount = 0;

    for (const [srcKeys, targetKey] of scalarMappings) {
      for (const k of srcKeys) {
        const v = extracted[k];
        if (typeof v === 'string' && v.trim()) {
          resolvedScalars[targetKey] = v.trim();
          filledCount += 1;
          break;
        }
      }
    }

    const extractCleanRows = (...candidates: unknown[]) => {
      for (const arr of candidates) {
        if (!Array.isArray(arr)) continue;
        const cleanRows = normalizeRirekishoHistoryRows(arr);
        if (cleanRows.length > 0) return cleanRows;
      }
      return null;
    };

    const nextEduRows = extractCleanRows(extracted.educationList, extracted.educationRows);
    const nextWorkRows = extractCleanRows(extracted.workHistoryList, extracted.workRows);
    const nextLicenseRows = extractCleanRows(
      extracted.qualificationsList,
      extracted.licenseRows
    );

    if (nextEduRows) filledCount += nextEduRows.length;
    if (nextWorkRows) filledCount += nextWorkRows.length;
    if (nextLicenseRows) filledCount += nextLicenseRows.length;

    if (filledCount === 0) return 0;

    setRirekishoModal((prev) => {
      if (!prev) return prev;
      const d: RirekishoDraft = { ...prev.draft };
      for (const [k, v] of Object.entries(resolvedScalars)) {
        if (typeof v === 'string' && v) {
          (d[k as keyof RirekishoDraft] as string) = v;
        }
      }
      if (d.birthDate) {
        const autoAge = calcJapaneseAgeFromBirthDate(d.birthDate);
        if (autoAge) d.age = autoAge;
      }
      if (nextEduRows) d.educationRows = nextEduRows;
      if (nextWorkRows) d.workRows = nextWorkRows;
      if (nextLicenseRows) d.licenseRows = nextLicenseRows;

      return {
        ...prev,
        draft: d,
        sourceFileName: sourceFileName || prev.sourceFileName,
      };
    });

    return filledCount;
  };

  const handleImportExistingRirekishoFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !rirekishoModal) return;
    setIsParsingRirekisho(true);
    setRirekishoStatusBanner({
      type: 'loading',
      text:
        uiLang === 'jp'
          ? `⏳ 「${file.name}」を読み込み、履歴書フォームへ反映しています...`
          : `⏳ Đang đọc và phân tích "${file.name}" để điền vào mẫu Rirekisho 2 cột...`,
    });

    const lowerName = file.name.toLowerCase();
    const isLocalStructuredFile =
      lowerName.endsWith('.xlsx') ||
      lowerName.endsWith('.xls') ||
      lowerName.endsWith('.docx') ||
      lowerName.endsWith('.csv') ||
      lowerName.endsWith('.txt') ||
      file.type.startsWith('text/');

    let extractedTextFallback = '';
    try {
      const partsPayload = await extractRirekishoTextFromLocalFile(file);
      extractedTextFallback = partsPayload
        .map((p) => p.text || '')
        .filter(Boolean)
        .join('\n')
        .replace(/^【PDFテキスト抽出参考データ】\s*/gm, '')
        .trim();

      const localStructured = extractedTextFallback
        ? parseStructuredRirekishoFromText(extractedTextFallback, rirekishoModal.person)
        : { extracted: {}, filledFieldCount: 0 };

      // 1. Read Excel/Word/CSV/TXT locally first to avoid burning Gemini API quota
      if (isLocalStructuredFile && localStructured.filledFieldCount >= 4) {
        const localFilled = applyExtractedRirekishoToDraft(
          localStructured.extracted,
          file.name
        );
        if (localFilled > 0) {
          const localOkMsg =
            uiLang === 'jp'
              ? `✅ 「${file.name}」から${localFilled}項目をブラウザ上で直接読み取りました（API回数消費なし）。`
              : `✅ Đã đọc trực tiếp ${localFilled} mục từ "${file.name}" ngay trên trình duyệt (không tốn lượt AI)!`;
          setRirekishoStatusBanner({ type: 'success', text: localOkMsg });
          showToast(localOkMsg);
          return;
        }
      }

      // 2. Call Gemini API when file is PDF/image or unstructured local file with < 4 matched fields
      try {
        const token = await getFirebaseIdToken();
        const aiExtracted = await extractRirekishoViaServer(partsPayload, token);
        const mergedExtracted: Record<string, unknown> = { ...(aiExtracted || {}) };

        // Merge any missing 3-column table rows or fields recovered from PDF/local text
        if (localStructured.filledFieldCount > 0) {
          const ls = localStructured.extracted;
          for (const [k, v] of Object.entries(ls)) {
            if (Array.isArray(v) && v.length > 0) {
              const cur = mergedExtracted[k];
              if (!Array.isArray(cur) || cur.length === 0) {
                mergedExtracted[k] = v;
              }
            } else if (typeof v === 'string' && v.trim()) {
              const cur = mergedExtracted[k];
              if (typeof cur !== 'string' || !cur.trim()) {
                mergedExtracted[k] = v;
              }
            }
          }
        }

        const filledCount = applyExtractedRirekishoToDraft(mergedExtracted, file.name);
        if (filledCount > 0) {
          const msg =
            uiLang === 'jp'
              ? `✅ 「${file.name}」から${filledCount}項目を自動抽出し、履歴書に反映しました！`
              : `✅ Đã bóc tách ${filledCount} mục từ "${file.name}" và tự động lưu vào Sơ yếu lý lịch 2 cột!`;
          setRirekishoStatusBanner({ type: 'success', text: msg });
          showToast(msg);
          return;
        }
      } catch (aiErr) {
        if (localStructured.filledFieldCount > 0) {
          const localFilled = applyExtractedRirekishoToDraft(
            localStructured.extracted,
            file.name
          );
          if (localFilled > 0) {
            const friendlyReason = formatFriendlyAiError(aiErr, uiLang);
            const fallbackMsg =
              uiLang === 'jp'
                ? `ℹ️ ${friendlyReason} — 「${file.name}」から${localFilled}項目をローカル補完しました。`
                : `ℹ️ ${friendlyReason} — Đã tự động điền ${localFilled} mục từ nội dung "${file.name}" bằng bộ đọc cục bộ.`;
            setRirekishoStatusBanner({ type: 'success', text: fallbackMsg });
            showToast(fallbackMsg);
            return;
          }
        }
        if (!extractedTextFallback.trim()) {
          throw aiErr;
        }
        // Only fall through to generic text fallback if AI failed and structured rows weren't found
        const rawFallback = buildRirekishoFallbackFromText(
          extractedTextFallback,
          rirekishoModal.person
        );
        const rawFilled = applyExtractedRirekishoToDraft(
          rawFallback as Record<string, unknown>,
          file.name
        );
        if (rawFilled > 0) {
          const friendlyReason = formatFriendlyAiError(aiErr, uiLang);
          const fallbackMsg =
            uiLang === 'jp'
              ? `ℹ️ ${friendlyReason} — 「${file.name}」のテキストから${rawFilled}項目をローカル補完しました。`
              : `ℹ️ ${friendlyReason} — Đã tự động điền ${rawFilled} mục từ nội dung "${file.name}" bằng bộ đọc cục bộ.`;
          setRirekishoStatusBanner({ type: 'success', text: fallbackMsg });
          showToast(fallbackMsg);
          return;
        }
        throw aiErr;
      }

      if (localStructured.filledFieldCount > 0) {
        const localFilled = applyExtractedRirekishoToDraft(
          localStructured.extracted,
          file.name
        );
        if (localFilled > 0) {
          const msg =
            uiLang === 'jp'
              ? `✅ 「${file.name}」から${localFilled}項目を抽出して反映しました！`
              : `✅ Đã trích xuất ${localFilled} mục từ văn bản "${file.name}" vào Rirekisho!`;
          setRirekishoStatusBanner({ type: 'success', text: msg });
          showToast(msg);
          return;
        }
      }

      const warnMsg =
        uiLang === 'jp'
          ? `⚠️ 「${file.name}」から履歴書項目を検出できませんでした。手入力または別形式（Excel/Word）をお試しください。`
          : `⚠️ Không tìm thấy mục Rirekisho rõ ràng trong "${file.name}". Bạn có thể kiểm tra và chỉnh sửa trực tiếp bên dưới.`;
      setRirekishoStatusBanner({ type: 'error', text: warnMsg });
      showToast(warnMsg);
    } catch (err) {
      const friendly = formatFriendlyAiError(err, uiLang);
      const errMsg =
        uiLang === 'jp' ? `❌ ファイル読込エラー: ${friendly}` : `❌ Lỗi đọc file: ${friendly}`;
      setRirekishoStatusBanner({ type: 'error', text: errMsg });
      showToast(errMsg);
    } finally {
      setIsParsingRirekisho(false);
      e.target.value = '';
    }
  };

  const handleGenerateRirekishoFromChat = async () => {
    if (!rirekishoModal) return;
    const text = String(rirekishoChatInput || '').trim();
    if (!text) {
      const warn =
        uiLang === 'jp'
          ? '⚠️ 作成前にチャット内容や面談メモを貼り付けてください'
          : '⚠️ Vui lòng dán nội dung chat / ghi chú phỏng vấn của ứng viên trước khi tạo';
      setRirekishoStatusBanner({ type: 'error', text: warn });
      showToast(warn);
      return;
    }

    setIsParsingRirekisho(true);
    setRirekishoStatusBanner({
      type: 'loading',
      text:
        uiLang === 'jp'
          ? '⏳ チャット履歴とプロフィールを解析して履歴書へ入力中...'
          : '⏳ Đang phân tích lịch sử chat & hồ sơ để điền Rirekisho 2 cột...',
    });

    const p = rirekishoModal.person || {};
    const contextHeader = `【Hồ sơ CRM hiện tại】
Tên: ${p.name || ''} / FB: ${p.fbName || ''} / Quốc tịch: ${p.nationality || ''} / JLPT: ${p.jlpt || ''} / Ngành: ${p.desiredIndustry || ''} / Khu vực: ${p.desiredArea || ''} / Visa: ${p.visaStatus || ''} (${p.visaExpiry || ''}) / Kinh nghiệm: ${p.japanExperience || ''} / Chứng chỉ: ${p.passedExam || ''} / Mục tiêu: ${p.conversionGoal || ''}`;

    try {
      const token = await getFirebaseIdToken();
      const extracted = await extractRirekishoViaServer(
        [
          {
            text: `${contextHeader}\n\n【Nội dung chat & nhật ký trao đổi】\n${text}\n\nHãy bóc tách toàn bộ thông tin trên để điền vào các mục của Sơ yếu lý lịch chuẩn Nhật 2 cột (学歴・職歴・免許資格・志望動機・自己PR・本人希望欄・基本情報).`,
          },
        ],
        token
      );

      const filledCount = applyExtractedRirekishoToDraft(extracted);
      if (filledCount > 0) {
        const okMsg =
          uiLang === 'jp'
            ? `✨ チャット内容から${filledCount}項目を履歴書へ自動反映しました！`
            : `✨ AI đã trích xuất ${filledCount} mục từ nội dung chat vào Sơ yếu lý lịch 2 cột!`;
        setRirekishoStatusBanner({ type: 'success', text: okMsg });
        showToast(okMsg);
      } else {
        const localParsed = buildRirekishoFallbackFromText(text, p);
        const localFilled = applyExtractedRirekishoToDraft(localParsed as Record<string, unknown>);
        const okMsg =
          uiLang === 'jp'
            ? `✅ ローカル解析により${localFilled}項目を入力しました！`
            : `✅ Đã điền ${localFilled} mục từ hồ sơ & nội dung chat bằng bộ tách nhanh!`;
        setRirekishoStatusBanner({ type: 'success', text: okMsg });
        showToast(okMsg);
      }
    } catch (err) {
      const localParsed = buildRirekishoFallbackFromText(text, p);
      const localFilled = applyExtractedRirekishoToDraft(localParsed as Record<string, unknown>);
      const friendlyReason = formatFriendlyAiError(err, uiLang);
      const fallbackMsg =
        uiLang === 'jp'
          ? `ℹ️ ${friendlyReason} — ローカル解析で${localFilled}項目を自動入力しました。下欄で調整できます。`
          : `ℹ️ ${friendlyReason} — Đã tự động điền ${localFilled} mục từ hồ sơ & đoạn chat bằng bộ trích xuất cục bộ.`;
      setRirekishoStatusBanner({ type: 'success', text: fallbackMsg });
      showToast(fallbackMsg);
    } finally {
      setIsParsingRirekisho(false);
    }
  };

  const handleResidenceCardFillCandidateEdit = async (files: File[]) => {
    if (!editingPerson || files.length === 0) return;
    setIsReadingResidenceCard(true);
    setCandidateExtractBanner({
      type: 'loading',
      text:
        uiLang === 'jp'
          ? '🪪 在留カード（旧・新様式）・指定書を解析中...'
          : '🪪 Đang đọc Thẻ ngoại kiều (mẫu cũ & mới) và 指定書...',
    });
    try {
      const card = await extractResidenceCardAndDesignationViaServer(
        files,
        getFirebaseIdToken,
        uiLang
      );
      const normNat = card.nationality ? normalizeCandidateNationality(card.nationality) : '';
      const computedAge = card.birthDate ? calcJapaneseAgeFromBirthDate(card.birthDate) : '';

      setEditingPerson((prev) =>
        prev
          ? {
              ...prev,
              data: {
                ...prev.data,
                name: card.fullName || prev.data.name,
                birthDate: card.birthDate || prev.data.birthDate,
                age: computedAge || prev.data.age,
                gender: card.gender || prev.data.gender,
                nationality: normNat || prev.data.nationality,
                address: card.address || prev.data.address,
                postalCode: card.postalCode || prev.data.postalCode,
                residenceCardNumber: card.residenceCardNumber || prev.data.residenceCardNumber,
                visaStatus: card.visaStatus || prev.data.visaStatus,
                visaExpiry: card.visaExpiry || prev.data.visaExpiry,
                previousCompany: card.previousCompany || prev.data.previousCompany,
                desiredIndustry: card.industry || prev.data.desiredIndustry,
              },
            }
          : prev
      );

      const summary = [
        card.fullName,
        card.residenceCardNumber ? `#${card.residenceCardNumber}` : '',
        card.visaExpiry ? `期限:${card.visaExpiry}` : '',
        card.previousCompany ? `前職:${card.previousCompany}` : '',
        card.industry ? `分野:${card.industry}` : '',
      ]
        .filter(Boolean)
        .join(' / ');
      const msg =
        uiLang === 'jp'
          ? `🪪 在留カード・指定書から自動入力しました${summary ? `: ${summary}` : ''}`
          : `🪪 Đã tự động điền từ Thẻ ngoại kiều / 指定書${summary ? `: ${summary}` : ''}`;
      setCandidateExtractBanner({ type: 'success', text: msg });
      showToast(msg);
    } catch (err) {
      const friendly = formatFriendlyAiError(err, uiLang);
      setCandidateExtractBanner({ type: 'warning', text: `⚠️ ${friendly}` });
      showToast(`⚠️ ${friendly}`);
    } finally {
      setIsReadingResidenceCard(false);
    }
  };

  const handleResidenceCardFillRirekisho = async (files: File[]) => {
    if (!rirekishoModal || files.length === 0) return;
    setIsReadingResidenceCard(true);
    setRirekishoStatusBanner({
      type: 'loading',
      text:
        uiLang === 'jp'
          ? '🪪 在留カード（旧・新様式）・指定書を解析中...'
          : '🪪 Đang đọc Thẻ ngoại kiều (mẫu cũ & mới) và 指定書...',
    });
    try {
      const card = await extractResidenceCardAndDesignationViaServer(
        files,
        getFirebaseIdToken,
        uiLang
      );
      const normNat = card.nationality ? normalizeCandidateNationality(card.nationality) : '';
      const computedAge = card.birthDate ? calcJapaneseAgeFromBirthDate(card.birthDate) : '';
      const rirekishoGender =
        card.gender === '男' ? '男性' : card.gender === '女' ? '女性' : '';
      const inferredNativeLang =
        normNat === 'ベトナム'
          ? 'ベトナム語'
          : normNat === 'ミャンマー'
          ? 'ミャンマー語'
          : normNat === 'インドネシア'
          ? 'インドネシア語'
          : normNat === 'フィリピン'
          ? 'タガログ語・英語'
          : normNat === 'ネパール'
          ? 'ネパール語'
          : normNat === '中国'
          ? '中国語'
          : normNat === 'カンボジア'
          ? 'クメール語'
          : '';

      const p = rirekishoModal.person;
      const isSchool = Boolean(p._isSchool || p.channel === 'school');
      const nextDraft: RirekishoDraft = {
        ...rirekishoModal.draft,
        fullName: card.fullName || rirekishoModal.draft.fullName,
        birthDate: card.birthDate || rirekishoModal.draft.birthDate,
        age: computedAge || rirekishoModal.draft.age,
        gender: rirekishoGender || rirekishoModal.draft.gender,
        nationality: normNat || rirekishoModal.draft.nationality,
        postalCode: card.postalCode || rirekishoModal.draft.postalCode,
        address: card.address || rirekishoModal.draft.address,
        visaStatus: card.visaStatus || rirekishoModal.draft.visaStatus,
        visaExpiry: card.visaExpiry || rirekishoModal.draft.visaExpiry,
        nativeLanguage:
          (!rirekishoModal.draft.nativeLanguage ||
            rirekishoModal.draft.nativeLanguage === '母国語') &&
          inferredNativeLang
            ? inferredNativeLang
            : rirekishoModal.draft.nativeLanguage,
      };

      const syncCandidateCardFields = (list: Candidate[]) =>
        list.map((c) => {
          if (c.id !== p.id) return c;
          return {
            ...c,
            name: c.name || card.fullName || c.name,
            birthDate: card.birthDate || c.birthDate,
            age: computedAge || c.age,
            gender: card.gender || c.gender,
            nationality: normNat || c.nationality,
            postalCode: card.postalCode || c.postalCode,
            address: card.address || c.address,
            residenceCardNumber: card.residenceCardNumber || c.residenceCardNumber,
            visaStatus: card.visaStatus || c.visaStatus,
            visaExpiry: card.visaExpiry || c.visaExpiry,
            previousCompany: card.previousCompany || c.previousCompany,
            desiredIndustry: card.industry || c.desiredIndustry,
          };
        });
      if (isSchool) {
        setSchoolStudents(syncCandidateCardFields);
      } else {
        setCandidates(syncCandidateCardFields);
      }

      setRirekishoModal((prev) =>
        prev
          ? {
              ...prev,
              draft: nextDraft,
              person: {
                ...prev.person,
                name: prev.person.name || card.fullName || prev.person.name,
                birthDate: card.birthDate || prev.person.birthDate,
                age: computedAge || prev.person.age,
                gender: card.gender || prev.person.gender,
                nationality: normNat || prev.person.nationality,
                postalCode: card.postalCode || prev.person.postalCode,
                address: card.address || prev.person.address,
                residenceCardNumber:
                  card.residenceCardNumber || prev.person.residenceCardNumber,
                visaStatus: card.visaStatus || prev.person.visaStatus,
                visaExpiry: card.visaExpiry || prev.person.visaExpiry,
                previousCompany: card.previousCompany || prev.person.previousCompany,
                desiredIndustry: card.industry || prev.person.desiredIndustry,
              },
            }
          : prev
      );

      const summary = [
        card.fullName,
        card.residenceCardNumber ? `#${card.residenceCardNumber}` : '',
        card.visaExpiry ? `期限:${card.visaExpiry}` : '',
        card.previousCompany ? `前職:${card.previousCompany}` : '',
        card.industry ? `分野:${card.industry}` : '',
      ]
        .filter(Boolean)
        .join(' / ');
      const okMsg =
        uiLang === 'jp'
          ? `🪪 在留カード・指定書を履歴書へ自動反映しました${summary ? `: ${summary}` : ''}`
          : `🪪 Đã tự động điền từ Thẻ ngoại kiều / 指定書 vào Rirekisho${summary ? `: ${summary}` : ''}`;
      setRirekishoStatusBanner({ type: 'success', text: okMsg });
      showToast(okMsg);
    } catch (err) {
      const friendly = formatFriendlyAiError(err, uiLang);
      setRirekishoStatusBanner({ type: 'error', text: `⚠️ ${friendly}` });
      showToast(`⚠️ ${friendly}`);
    } finally {
      setIsReadingResidenceCard(false);
    }
  };

  const recordRirekishoExport = (exportedFileName: string) => {
    if (!rirekishoModal) return;
    const nowIso = new Date().toISOString();
    const record: SavedRirekishoRecord = {
      draft: rirekishoModal.draft,
      sourceFileName: rirekishoModal.sourceFileName,
      exportedFileName,
      exportedAt: nowIso,
      updatedAt: nowIso,
    };
    persistCandidateRirekisho(rirekishoModal.person, record);
    setRirekishoModal((prev) =>
      prev
        ? {
            ...prev,
            hasSavedVersion: true,
            exportedFileName,
            exportedAt: nowIso,
            lastSavedAt: nowIso,
            person: { ...prev.person, savedRirekisho: record },
          }
        : prev
    );
  };

  const handleDownloadRirekishoFile = () => {
    if (!rirekishoModal?.draft) return;
    try {
      const draft = rirekishoModal.draft;
      const htmlContent = buildRirekishoStandaloneHtml(draft);
      const safeName = String(draft.fullName || '応募者')
        .replace(/[\\/:*?"<>|\s]+/g, '_')
        .trim();
      const dateTag = new Date().toISOString().slice(0, 10);
      const fileName = `履歴書_${safeName}_${dateTag}.html`;
      const blob = new Blob(['\uFEFF' + htmlContent], {
        type: 'text/html;charset=utf-8',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      recordRirekishoExport(fileName);
      showToast(`📥 「${fileName}」をダウンロード＆保存しました`);
    } catch {
      showToast('⚠️ 履歴書ファイルのダウンロードに失敗しました');
    }
  };

  const handleExportRirekishoExcel = async () => {
    if (!rirekishoModal?.draft) return;
    try {
      const fileName = await exportRirekishoStandardExcel(
        rirekishoModal.draft,
        rirekishoModal.person
      );
      recordRirekishoExport(fileName);
      showToast(t.rirekisho.excelExportedToast(fileName));
    } catch {
      try {
        const fallbackFileName = exportRirekishoToExcelFile(rirekishoModal.draft);
        recordRirekishoExport(fallbackFileName);
        showToast(t.rirekisho.excelExportedToast(fallbackFileName));
      } catch {
        showToast(
          uiLang === 'jp'
            ? '⚠️ Excel履歴書の出力に失敗しました'
            : '⚠️ Lỗi xuất file Excel Rirekisho'
        );
      }
    }
  };

  const handlePrintRirekishoSafely = () => {
    if (!rirekishoModal?.draft) return;
    const safeName = String(rirekishoModal.draft.fullName || '応募者')
      .replace(/[\\/:*?"<>|\s]+/g, '_')
      .trim();
    const dateTag = new Date().toISOString().slice(0, 10);
    recordRirekishoExport(`履歴書_${safeName}_${dateTag}.pdf`);
    const htmlContent = buildRirekishoStandaloneHtml(rirekishoModal.draft);
    const iframe = document.createElement('iframe');
    iframe.style.position = 'fixed';
    iframe.style.right = '0';
    iframe.style.bottom = '0';
    iframe.style.width = '0';
    iframe.style.height = '0';
    iframe.style.border = '0';
    iframe.srcdoc = htmlContent;
    document.body.appendChild(iframe);
    iframe.onload = () => {
      try {
        iframe.contentWindow?.focus();
        iframe.contentWindow?.print();
      } catch {
        handleDownloadRirekishoFile();
      }
      setTimeout(() => {
        if (document.body.contains(iframe)) document.body.removeChild(iframe);
      }, 2000);
    };
  };

  const handleSyncToGas = async () => {
    if (gasWriteLocked) {
      showToast('🔒 GAS上書き保護中です。同期するには保護ボタンを解除してください');
      return;
    }
    if (!gasWebAppUrl.trim()) {
      showToast('⚠️ GAS WebアプリURLを入力してください');
      return;
    }
    setIsSyncingGas(true);
    try {
      await fetch(gasWebAppUrl.trim(), {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'syncAll',
          respectManualProtection: true,
          candidates,
          schoolStudents,
          kyujins,
          ptPartners,
          resignations: resignations.map((r) => ({
            ...r,
            nationality: normalizeResignationNationality(r.nationality),
          })),
          contractChanges,
          weeklyFollowups,
          nyukanCompanyMasters,
          nyukanSupportOrgs,
        }),
      });
      showToast('☁️ Google Apps Scriptへデータを送信しました');
    } catch {
      showToast('⚠️ GAS送信エラーが発生しました');
    } finally {
      setIsSyncingGas(false);
    }
  };

  // ==========================================================================
  // JSON BACKUP EXPORT & RESTORE HANDLERS
  // ==========================================================================
  const handleExportBackupJson = () => {
    try {
      const rirekishoStoreMap = readRirekishoStoreFromLocalStorage();
      const attachCvForExport = (c: Candidate): Candidate =>
        c.savedRirekisho || !rirekishoStoreMap[c.id]
          ? c
          : { ...c, savedRirekisho: rirekishoStoreMap[c.id] };
      const payload = {
        exportedAt: new Date().toISOString(),
        candidates: candidates.map(attachCvForExport),
        schoolStudents: schoolStudents.map(attachCvForExport),
        kyujins,
        ptPartners,
        resignations,
        contractChanges,
        weeklyFollowups,
        nyukanCompanyMasters,
        nyukanSupportOrgs,
        kpiMonthlyTargets,
        kpiSettings,
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], {
        type: 'application/json',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const dateStamp = new Date().toISOString().slice(0, 10);
      a.href = url;
      a.download = `tokutei_crm_backup_${dateStamp}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      showToast('💾 バックアップJSONファイルを保存しました');
    } catch {
      showToast('⚠️ バックアップ保存中にエラーが発生しました');
    }
  };

  const handleImportBackupJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBackupRestoreError(null);
    try {
      const rawText = await file.text();
      // Strip UTF-8 BOM and NUL characters commonly left by older exports
      const cleanText = rawText.replace(/^\uFEFF/, '').replace(/\u0000/g, '').trim();
      if (!cleanText) {
        throw new Error(
          uiLang === 'jp'
            ? '選択されたファイルは空です（データが含まれていません）。'
            : 'File backup được chọn đang rỗng (không có nội dung).'
        );
      }

      const isCsvFile =
        file.name.toLowerCase().endsWith('.csv') ||
        (!cleanText.startsWith('{') && !cleanText.startsWith('['));

      if (isCsvFile) {
        const migratedRows = parseBackupCsvToCandidates(cleanText);
        if (migratedRows.length === 0) {
          throw new Error(
            uiLang === 'jp'
              ? 'CSVファイルに有効な相談者データが見つかりません（ヘッダー行またはデータ行が空です）。'
              : 'Không tìm thấy dữ liệu ứng viên hợp lệ trong file CSV (thiếu dòng tiêu đề hoặc dòng dữ liệu).'
          );
        }
        const csvStudents: Candidate[] = [];
        const csvCandidates: Candidate[] = [];
        migratedRows.forEach((item) => {
          if (item.channel === 'school' || item.schoolName) {
            csvStudents.push({ ...item, channel: 'school', _isSchool: true });
          } else {
            csvCandidates.push({ ...item, _isSchool: false });
          }
        });
        const csvCleaned = cleanupAndReclassifyCandidates(csvCandidates, csvStudents);
        setPendingBackupRestore({
          fileName: file.name,
          isCsv: true,
          hasCandidatesSection: csvCleaned.candidates.length > 0,
          hasStudentsSection: csvCleaned.schoolStudents.length > 0,
          hasKyujinsSection: false,
          hasPtSection: false,
          hasResignationsSection: false,
          hasContractChangesSection: false,
          hasWeeklyFollowupsSection: false,
          hasNyukanMastersSection: false,
          hasNyukanSupportOrgsSection: false,
          hasKpiMonthlyTargets: false,
          hasKpiSettings: false,
          hasDailyFocusCompleted: false,
          usedIndexedDbOffload: false,
          candidates: csvCleaned.candidates,
          schoolStudents: csvCleaned.schoolStudents,
          kyujins: [],
          ptPartners: [],
          resignations: [],
          contractChanges: [],
          weeklyFollowups: [],
          nyukanCompanyMasters: [],
          nyukanSupportOrgs: [],
        });
        return;
      }

      let parsed: unknown;
      try {
        parsed = JSON.parse(cleanText);
      } catch (jsonErr) {
        const detail = jsonErr instanceof Error ? jsonErr.message : String(jsonErr);
        throw new Error(
          uiLang === 'jp'
            ? `JSON構文エラーのためファイルを読み込めませんでした（${detail}）。`
            : `Lỗi cú pháp JSON không thể đọc file (${detail}).`
        );
      }

      const parsedObj =
        parsed && typeof parsed === 'object' && !Array.isArray(parsed)
          ? (parsed as Record<string, unknown>)
          : null;

      const rawStoreMap =
        parsedObj &&
        parsedObj.rirekishoStore &&
        typeof parsedObj.rirekishoStore === 'object' &&
        !Array.isArray(parsedObj.rirekishoStore)
          ? (parsedObj.rirekishoStore as Record<string, SavedRirekishoRecord>)
          : parsedObj &&
            parsedObj[STORAGE_KEYS.RIREKISHO_STORE] &&
            typeof parsedObj[STORAGE_KEYS.RIREKISHO_STORE] === 'object' &&
            !Array.isArray(parsedObj[STORAGE_KEYS.RIREKISHO_STORE])
          ? (parsedObj[STORAGE_KEYS.RIREKISHO_STORE] as Record<string, SavedRirekishoRecord>)
          : null;

      const attachExternalCvMap = (list: Candidate[]): Candidate[] =>
        rawStoreMap
          ? list.map((c) =>
              !c.savedRirekisho && rawStoreMap[c.id]?.draft
                ? { ...c, savedRirekisho: rawStoreMap[c.id] }
                : c
            )
          : list;

      const migrated = migrateLegacyData(parsed);
      const migratedCandidatesWithCv = attachExternalCvMap(migrated.candidates);
      const migratedStudentsWithCv = attachExternalCvMap(migrated.schoolStudents);

      const cleanedBackup =
        migrated.hasCandidatesSection || migrated.hasStudentsSection
          ? cleanupAndReclassifyCandidates(migratedCandidatesWithCv, migratedStudentsWithCv)
          : null;

      // Deduplicate across both candidates & schoolStudents by 氏名 or FB名
      const dedupedBackup = cleanedBackup
        ? deduplicateBackupCandidatesList(cleanedBackup.candidates, cleanedBackup.schoolStudents)
        : { candidates: [], schoolStudents: [], removedDuplicates: 0 };

      const compressedCandidates =
        dedupedBackup.candidates.length > 0
          ? await compressSavedRirekishoInCandidates(dedupedBackup.candidates)
          : [];
      const compressedStudents =
        dedupedBackup.schoolStudents.length > 0
          ? await compressSavedRirekishoInCandidates(dedupedBackup.schoolStudents)
          : [];

      const contractChangesArr =
        parsedObj && Array.isArray(parsedObj.contractChanges)
          ? (parsedObj.contractChanges as ContractChangeRecord[])
          : [];
      const weeklyFollowupsArr =
        parsedObj && Array.isArray(parsedObj.weeklyFollowups)
          ? (parsedObj.weeklyFollowups as WeeklyFollowupRecord[])
          : [];
      const nyukanMastersArr =
        parsedObj && Array.isArray(parsedObj.nyukanCompanyMasters)
          ? (parsedObj.nyukanCompanyMasters as NyukanCompanyMaster[])
          : [];
      const nyukanSupportOrgsArr =
        parsedObj && Array.isArray(parsedObj.nyukanSupportOrgs)
          ? (parsedObj.nyukanSupportOrgs as RegisteredSupportOrgMaster[])
          : [];
      const hasKpiMonthlyTargets = Boolean(
        parsedObj?.kpiMonthlyTargets &&
          typeof parsedObj.kpiMonthlyTargets === 'object' &&
          !Array.isArray(parsedObj.kpiMonthlyTargets)
      );
      const hasKpiSettings = Boolean(
        parsedObj?.kpiSettings && typeof parsedObj.kpiSettings === 'object'
      );
      const hasDailyFocusCompleted = Boolean(
        parsedObj?.dailyFocusCompleted &&
          typeof parsedObj.dailyFocusCompleted === 'object' &&
          !Array.isArray(parsedObj.dailyFocusCompleted)
      );

      setPendingBackupRestore({
        fileName: file.name,
        isCsv: false,
        exportedAt:
          typeof parsedObj?.exportedAt === 'string'
            ? parsedObj.exportedAt
            : typeof parsedObj?.updatedAt === 'string'
            ? parsedObj.updatedAt
            : undefined,
        hasCandidatesSection: migrated.hasCandidatesSection || compressedCandidates.length > 0,
        hasStudentsSection: migrated.hasStudentsSection || compressedStudents.length > 0,
        hasKyujinsSection: migrated.hasKyujinsSection,
        hasPtSection: migrated.hasPtSection,
        hasResignationsSection: migrated.hasResignationsSection,
        hasContractChangesSection: Boolean(parsedObj && Array.isArray(parsedObj.contractChanges)),
        hasWeeklyFollowupsSection: Boolean(parsedObj && Array.isArray(parsedObj.weeklyFollowups)),
        hasNyukanMastersSection: Boolean(
          parsedObj && Array.isArray(parsedObj.nyukanCompanyMasters)
        ),
        hasNyukanSupportOrgsSection: Boolean(
          parsedObj && Array.isArray(parsedObj.nyukanSupportOrgs)
        ),
        hasKpiMonthlyTargets,
        hasKpiSettings,
        hasDailyFocusCompleted,
        usedIndexedDbOffload: false,
        dedupedRemovedInBackup:
          (cleanedBackup?.dedupedCount || 0) + dedupedBackup.removedDuplicates,
        candidates: compressedCandidates,
        schoolStudents: compressedStudents,
        kyujins: migrated.kyujins,
        ptPartners: migrated.ptPartners,
        resignations: migrated.resignations,
        contractChanges: contractChangesArr,
        weeklyFollowups: weeklyFollowupsArr,
        nyukanCompanyMasters: nyukanMastersArr,
        nyukanSupportOrgs: nyukanSupportOrgsArr,
        kpiMonthlyTargets: hasKpiMonthlyTargets
          ? (parsedObj!.kpiMonthlyTargets as KpiMonthlyTargetMap)
          : undefined,
        kpiSettings: hasKpiSettings
          ? sanitizeKpiEvaluationSettings(parsedObj!.kpiSettings as Partial<KpiEvaluationSettings>)
          : undefined,
        dailyFocusCompleted: hasDailyFocusCompleted
          ? (parsedObj!.dailyFocusCompleted as DailyFocusCompletionMap)
          : undefined,
      });
    } catch (err) {
      const errorDetail =
        err instanceof Error ? err.message : String(err || 'Lỗi không xác định');
      setBackupRestoreError(errorDetail);
      showToast(
        uiLang === 'jp'
          ? `⚠️ データ復元エラー：${errorDetail}`
          : `⚠️ Lỗi khôi phục backup: ${errorDetail}`
      );
    } finally {
      e.target.value = '';
    }
  };

  const handleCandidateExcelFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const preview = await parseExcelOrCsvFileToWorkbookPreview(file);
      if (!preview.sheets || preview.sheets.length === 0) {
        showToast(
          uiLang === 'jp'
            ? '⚠️ Excel/CSV内に読み込める求職者データが見つかりません'
            : '⚠️ Không tìm thấy dữ liệu ứng viên hợp lệ trong file Excel/CSV'
        );
        return;
      }
      setCandidateExcelPreview(preview);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Excel読み込みエラー';
      showToast(`⚠️ Excel読込エラー: ${msg}`);
    }
  };

  const handleConfirmCandidateExcelImport = async (selectedRows: ParsedExcelCandidateRow[]) => {
    if (!selectedRows || selectedRows.length === 0) return;
    const res = applyExcelImportRows({
      selectedRows,
      existingCandidates: candidates,
      existingSchoolStudents: schoolStudents,
    });

    setCandidates(res.nextCandidates);
    setSchoolStudents(res.nextSchoolStudents);
    void persistCandidatesWithIdbFallback(STORAGE_KEYS.CANDIDATES, res.nextCandidates);
    void persistCandidatesWithIdbFallback(STORAGE_KEYS.SCHOOL_STUDENTS, res.nextSchoolStudents);
    requestImmediateServerSave();
    setCandidateExcelPreview(null);

    const totalAdded = res.addedRegularCount + res.addedSchoolCount;
    showToast(
      uiLang === 'jp'
        ? `✅ Excel取込完了：新規 ${totalAdded}件${
            res.addedSchoolCount > 0 ? `（うち日本語学校 ${res.addedSchoolCount}件）` : ''
          }・重複統合 ${res.mergedCount}件・スキップ ${res.skippedCount}件`
        : `✅ Import Excel thành công: Mới ${totalAdded} hồ sơ${
            res.addedSchoolCount > 0 ? ` (${res.addedSchoolCount} trường Nhật ngữ)` : ''
          }, Gộp trùng ${res.mergedCount}, Bỏ qua ${res.skippedCount}`
    );
  };

  const handleConfirmBackupRestore = async (mode: BackupRestoreMode) => {
    if (!pendingBackupRestore || isApplyingBackupRestore) return;
    setIsApplyingBackupRestore(true);
    setBackupRestoreError(null);
    try {
      const currentSnapshot = {
        candidates,
        schoolStudents,
        kyujins,
        ptPartners,
        resignations,
        contractChanges,
        weeklyFollowups,
        nyukanCompanyMasters,
        nyukanSupportOrgs,
        kpiMonthlyTargets,
        kpiSettings,
        dailyFocusCompleted,
      };

      const { nextSnapshot, stats } = applyBackupRestorePlan(
        currentSnapshot,
        pendingBackupRestore,
        mode,
        gasWriteLocked
      );

      let usedIndexedDbOffload = false;
      const storageErrors: string[] = [];

      if (mode === 'overwrite') {
        replaceRirekishoLocalStore([...nextSnapshot.candidates, ...nextSnapshot.schoolStudents]);
      }

      const persistRes = await persistCandidatesWithIdbFallback(
        STORAGE_KEYS.CANDIDATES,
        nextSnapshot.candidates
      );
      if (persistRes.mode === 'indexeddb_offload') usedIndexedDbOffload = true;
      if (persistRes.mode === 'error' && persistRes.errorMessage) {
        storageErrors.push(persistRes.errorMessage);
      }

      const persistStuRes = await persistCandidatesWithIdbFallback(
        STORAGE_KEYS.SCHOOL_STUDENTS,
        nextSnapshot.schoolStudents
      );
      if (persistStuRes.mode === 'indexeddb_offload') usedIndexedDbOffload = true;
      if (persistStuRes.mode === 'error' && persistStuRes.errorMessage) {
        storageErrors.push(persistStuRes.errorMessage);
      }

      const kjPersist = persistJsonWithQuotaCheck(STORAGE_KEYS.KYUJINS, nextSnapshot.kyujins);
      if (!kjPersist.ok && kjPersist.errorMessage) {
        storageErrors.push(`Kyujins: ${kjPersist.errorMessage}`);
      }
      persistJsonWithQuotaCheck(STORAGE_KEYS.PT_PARTNERS, nextSnapshot.ptPartners);
      persistJsonWithQuotaCheck(STORAGE_KEYS.RESIGNATIONS, nextSnapshot.resignations);
      persistJsonWithQuotaCheck(STORAGE_KEYS.CONTRACT_CHANGES, nextSnapshot.contractChanges);
      persistJsonWithQuotaCheck(STORAGE_KEYS.WEEKLY_FOLLOWUPS, nextSnapshot.weeklyFollowups);
      persistJsonWithQuotaCheck(STORAGE_KEYS.NYUKAN_COMPANIES, nextSnapshot.nyukanCompanyMasters);
      persistJsonWithQuotaCheck(STORAGE_KEYS.NYUKAN_SUPPORT_ORGS, nextSnapshot.nyukanSupportOrgs);
      persistJsonWithQuotaCheck(STORAGE_KEYS.KPI_MONTHLY_TARGETS, nextSnapshot.kpiMonthlyTargets);
      persistJsonWithQuotaCheck(STORAGE_KEYS.KPI_SETTINGS, nextSnapshot.kpiSettings);
      persistJsonWithQuotaCheck(STORAGE_KEYS.DAILY_FOCUS, nextSnapshot.dailyFocusCompleted);

      if (storageErrors.length > 0) {
        throw new Error(
          uiLang === 'jp'
            ? `ブラウザの保存容量上限（localStorage）を超えました：${storageErrors.join(' / ')}`
            : `Vượt quá giới hạn lưu trữ trình duyệt (localStorage): ${storageErrors.join(' / ')}`
        );
      }

      const nowIso = new Date().toISOString();
      const nextRev = localRevisionRef.current + 1;
      localRevisionRef.current = nextRev;
      snapshotUpdatedAtRef.current = nowIso;
      dirtyPendingRef.current = true;
      lastLocalSavedAtRef.current = nowIso;
      setLastLocalSavedAt(nowIso);

      writeSnapshotMeta({
        updatedAt: nowIso,
        exportedAt: pendingBackupRestore.exportedAt || nowIso,
        revision: nextRev,
        dirty: true,
        lastServerSavedAt: lastServerSavedAtRef.current || undefined,
        lastLocalSavedAt: nowIso,
      });
      writeAutoBackupSnapshot({
        updatedAt: nowIso,
        exportedAt: pendingBackupRestore.exportedAt || nowIso,
        ...nextSnapshot,
      });

      const hasSnapshotRefChange =
        nextSnapshot.candidates !== candidates ||
        nextSnapshot.schoolStudents !== schoolStudents ||
        nextSnapshot.kyujins !== kyujins ||
        nextSnapshot.ptPartners !== ptPartners ||
        nextSnapshot.resignations !== resignations ||
        nextSnapshot.contractChanges !== contractChanges ||
        nextSnapshot.weeklyFollowups !== weeklyFollowups ||
        nextSnapshot.nyukanCompanyMasters !== nyukanCompanyMasters ||
        nextSnapshot.nyukanSupportOrgs !== nyukanSupportOrgs ||
        nextSnapshot.kpiMonthlyTargets !== kpiMonthlyTargets ||
        nextSnapshot.kpiSettings !== kpiSettings ||
        nextSnapshot.dailyFocusCompleted !== dailyFocusCompleted;

      removeDeletedIdTombstones([
        ...nextSnapshot.candidates.map((c) => c.id),
        ...nextSnapshot.schoolStudents.map((s) => s.id),
      ]);
      if (hasSnapshotRefChange) {
        skipNextSqlSaveRef.current = true;
      }
      setCandidates(nextSnapshot.candidates);
      setSchoolStudents(nextSnapshot.schoolStudents);
      setKyujins(nextSnapshot.kyujins);
      setPtPartners(nextSnapshot.ptPartners);
      setResignations(nextSnapshot.resignations);
      setContractChanges(nextSnapshot.contractChanges);
      setWeeklyFollowups(nextSnapshot.weeklyFollowups);
      setNyukanCompanyMasters(nextSnapshot.nyukanCompanyMasters);
      setNyukanSupportOrgs(nextSnapshot.nyukanSupportOrgs);
      setKpiMonthlyTargets(nextSnapshot.kpiMonthlyTargets);
      setKpiSettings(nextSnapshot.kpiSettings);
      setDailyFocusCompleted(nextSnapshot.dailyFocusCompleted);
      setGasWriteLocked(true);

      let syncedToServer = false;
      if (auth.currentUser && authStatusRef.current === 'signed_in') {
        syncedToServer = await executeServerSave({
          payload: nextSnapshot,
          updatedAt: nowIso,
          revision: nextRev,
        });
      }

      const idbNote = usedIndexedDbOffload
        ? uiLang === 'jp'
          ? ' ・大容量CV/写真はIndexedDBへ退避済'
          : ' (Ảnh/CV dung lượng lớn lưu vào IndexedDB)'
        : '';
      const serverNote =
        auth.currentUser && authStatusRef.current === 'signed_in'
          ? syncedToServer
            ? uiLang === 'jp'
              ? ' ・✅ サーバー自動保存済'
              : ' · ✅ Đã lưu đồng bộ lên Server'
            : uiLang === 'jp'
            ? ' ・⚠️ ローカル保存済（サーバー再同期推奨）'
            : ' · ⚠️ Đã lưu cục bộ (bấm lưu lại Server)'
          : uiLang === 'jp'
          ? ' ・💾 ローカル保存済'
          : ' · 💾 Đã lưu cục bộ';

      const dedupNote =
        stats.dedupedRemoved > 0
          ? uiLang === 'jp'
            ? `（重複除外 ${stats.dedupedRemoved}件）`
            : ` (Đã lọc ${stats.dedupedRemoved} hồ sơ trùng)`
          : '';

      setPendingBackupRestore(null);

      if (mode === 'merge') {
        const totalCand = nextSnapshot.candidates.length;
        const totalStu = nextSnapshot.schoolStudents.length;
        const addedTotal = stats.addedCandidates + stats.addedStudents;
        const updatedTotal = stats.updatedCandidates + stats.updatedStudents;
        const restoredFromBackupCount =
          pendingBackupRestore.candidates.length + pendingBackupRestore.schoolStudents.length;
        showToast(
          uiLang === 'jp'
            ? `🔄 復元完了：読込 ${restoredFromBackupCount}件${dedupNote} → 新規追加 +${addedTotal}名・補完更新 ${updatedTotal}名（合計 相談者${totalCand}名＋留学生${totalStu}名 ／ 求人 ${nextSnapshot.kyujins.length}社）${idbNote}${serverNote}`
            : `🔄 Đã khôi phục ${restoredFromBackupCount} hồ sơ${dedupNote}: +${addedTotal} mới, gộp cập nhật ${updatedTotal} (Tổng ${totalCand} ứng viên + ${totalStu} DHS / ${nextSnapshot.kyujins.length} công ty)${idbNote}${serverNote}`
        );
      } else {
        const totalRestored =
          nextSnapshot.candidates.length + nextSnapshot.schoolStudents.length;
        showToast(
          uiLang === 'jp'
            ? `⚠️ 完全上書き復元完了（合計 ${totalRestored}件${dedupNote}）：相談者 ${nextSnapshot.candidates.length}名 ／ 留学生 ${nextSnapshot.schoolStudents.length}名 ／ 求人 ${nextSnapshot.kyujins.length}社${idbNote}${serverNote}`
            : `⚠️ Đã khôi phục ghi đè ${totalRestored} hồ sơ${dedupNote}: ${nextSnapshot.candidates.length} ứng viên + ${nextSnapshot.schoolStudents.length} DHS / ${nextSnapshot.kyujins.length} công ty${idbNote}${serverNote}`
        );
      }
    } catch (err) {
      const errorDetail =
        err instanceof Error ? err.message : String(err || 'Lỗi không xác định');
      setBackupRestoreError(errorDetail);
      showToast(
        uiLang === 'jp'
          ? `⚠️ データ復元エラー：${errorDetail}`
          : `⚠️ Lỗi khôi phục backup: ${errorDetail}`
      );
    } finally {
      setIsApplyingBackupRestore(false);
    }
  };

  // ==========================================================================
  // DERIVED COLLECTIONS
  // ==========================================================================
  const allPeopleCombined = useMemo<Candidate[]>(
    () => deduplicateCandidatesUnion(candidates, schoolStudents),
    [candidates, schoolStudents]
  );
  allPeopleCombinedRef.current = allPeopleCombined;

  const schoolCandidates = useMemo(
    () => allPeopleCombined.filter((p) => Boolean(p._isSchool || p.channel === 'school')),
    [allPeopleCombined]
  );

  const schoolNameFilterOptions = useMemo(
    () => buildSchoolNameFilterOptions(schoolCandidates),
    [schoolCandidates]
  );

  const schoolUnsetCount = useMemo(
    () => schoolCandidates.filter((p) => !getEffectiveCandidateSchoolName(p)).length,
    [schoolCandidates]
  );

  const allKnownSchoolSuggestions = useMemo(
    () => collectAllKnownSchoolSuggestions(allPeopleCombined),
    [allPeopleCombined]
  );

  const nonSchoolCandidates = useMemo(
    () => allPeopleCombined.filter((p) => !p._isSchool && p.channel !== 'school'),
    [allPeopleCombined]
  );

  const personalCandidates = useMemo(
    () =>
      nonSchoolCandidates.filter(
        (c) =>
          c.channel !== 'company' &&
          c.channel !== 'line' &&
          c.channel !== 'pt' &&
          c.channel !== 'other'
      ),
    [nonSchoolCandidates]
  );

  const companyCandidates = useMemo(
    () => nonSchoolCandidates.filter((c) => c.channel === 'company'),
    [nonSchoolCandidates]
  );

  const lineCandidates = useMemo(
    () => nonSchoolCandidates.filter((c) => c.channel === 'line'),
    [nonSchoolCandidates]
  );

  const ptChannelCandidates = useMemo(
    () => nonSchoolCandidates.filter((c) => c.channel === 'pt'),
    [nonSchoolCandidates]
  );

  const otherCandidates = useMemo(
    () => nonSchoolCandidates.filter((c) => c.channel === 'other'),
    [nonSchoolCandidates]
  );

  const mendanPeopleSorted = useMemo(() => {
    return allPeopleCombined
      .map((person) => ({ person, mendan: extractNormalizedMendanInfo(person) }))
      .filter((item) => item.mendan.hasMendan)
      .sort((a, b) => b.mendan.timestamp - a.mendan.timestamp)
      .map((item) => item.person);
  }, [allPeopleCombined]);

  const allProposedPeople = useMemo(
    () => allPeopleCombined.filter((p) => isActualProposedRecord(p)),
    [allPeopleCombined]
  );

  const proposedStageCounts = useMemo(() => {
    const todayYmd = getJstTodayYmd();
    const counts = {
      all: allProposedPeople.length,
      in_progress: 0,
      naitei: 0,
      failed: 0,
      jitai: 0,
      freeJinzai: 0,
      eigyoWaiting: 0,
      jitaiBreakdown: {
        内定辞退: 0,
        選考中辞退: 0,
        '他社内定・支援終了': 0,
        '辞退・終了（連絡不通）': 0,
        '辞退・終了': 0,
      },
    };
    allProposedPeople.forEach((p) => {
      const grp = classifyProposedSubTab(p);
      counts[grp] += 1;
      if (isFreeJinzaiCandidate(p)) {
        counts.freeJinzai += 1;
      }
      if (isCandidateWaitingForEigyoFollowUp(p, todayYmd)) {
        counts.eigyoWaiting += 1;
      }
      if (grp === 'jitai') {
        const st = String(p.progressStatus || '').trim();
        if (st === '内定辞退') counts.jitaiBreakdown['内定辞退'] += 1;
        else if (st === '選考中辞退') counts.jitaiBreakdown['選考中辞退'] += 1;
        else if (st === '他社内定・支援終了') counts.jitaiBreakdown['他社内定・支援終了'] += 1;
        else if (st === '辞退・終了（連絡不通）')
          counts.jitaiBreakdown['辞退・終了（連絡不通）'] += 1;
        else counts.jitaiBreakdown['辞退・終了'] += 1;
      }
    });
    return counts;
  }, [allProposedPeople]);

  const declinedPeopleCount = useMemo(
    () =>
      allPeopleCombined.filter((p) => {
        const st = String(p.progressStatus || '').trim();
        if (st === '相談終了・未推薦（相談段階見送り）') return false;
        if (!hasSpecificProposedCompany(p)) return false;
        return PROPOSED_JITAI_STATUSES.includes(st) || Boolean(extractDeclineReason(p));
      }).length,
    [allPeopleCombined]
  );

  const consultationClosedCount = useMemo(
    () =>
      allPeopleCombined.filter(
        (p) => String(p.progressStatus || '').trim() === '相談終了・未推薦（相談段階見送り）'
      ).length,
    [allPeopleCombined]
  );

  const proposedMonthOptions = useMemo(() => {
    const months = new Set<string>();
    allProposedPeople.forEach((p) => {
      const mInfo = extractNormalizedMendanInfo(p);
      const dateStr = p.proposalDate || mInfo.dateLabel || p.lastContactDate || '';
      const ym = String(dateStr).slice(0, 7);
      if (/^\d{4}-\d{2}$/.test(ym)) months.add(ym);
    });
    return Array.from(months).sort((a, b) => b.localeCompare(a));
  }, [allProposedPeople]);

  const upcomingMendanAlerts = useMemo(() => {
    const now = new Date();
    const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    return allPeopleCombined
      .map((person) => ({ person, mendan: extractNormalizedMendanInfo(person) }))
      .filter(({ person, mendan }) => {
        const st = String(person.progressStatus || '').trim();
        if ([...PROPOSED_NAITEI_STATUSES, ...PROPOSED_JITAI_STATUSES].includes(st)) return false;
        if (mendan.timestamp > 0) {
          const diffDays = Math.round((mendan.timestamp - todayStart) / 86400000);
          return diffDays >= -1 && diffDays <= 14;
        }
        return ['1次面接予定', '2次面接予定', '面接調整中'].includes(st);
      })
      .sort((a, b) => (a.mendan.timestamp || Infinity) - (b.mendan.timestamp || Infinity))
      .slice(0, 8);
  }, [allPeopleCombined]);

  const weeklyIntegratedSchedule = useMemo(() => {
    void periodicScanTick;
    return buildWeeklyIntegratedSchedule({
      candidates: allPeopleCombined,
      weeklyFollowups,
      resignations,
      contractChanges,
      todayYmd: getJstTodayYmd(),
      uiLang,
    });
  }, [
    allPeopleCombined,
    weeklyFollowups,
    resignations,
    contractChanges,
    periodicScanTick,
    uiLang,
  ]);

  const urgentFollowUpList = useMemo(() => {
    return allPeopleCombined
      .map((person) => ({ person, reason: getUrgentFollowUpReason(person, uiLang) }))
      .filter((item) => Boolean(item.reason))
      .slice(0, 10);
  }, [allPeopleCombined, uiLang]);

  const incompleteProfileAlerts = useMemo(() => {
    return allPeopleCombined
      .map((person) => ({ person, missing: getMissingInfoForCandidate(person) }))
      .filter(
        (item) =>
          item.missing.length > 0 &&
          !String(item.person.progressStatus || '').includes('辞退')
      )
      .slice(0, 6);
  }, [allPeopleCombined]);

  const resignationAlerts = useMemo(() => {
    void periodicScanTick;
    return resignations
      .map((rawRecord) => {
        const record = normalizeAndAutoComputeResignationDates(rawRecord);
        return {
          record,
          assessment: assessResignationDeadline(
            record.paperworkDeadline,
            record.paperworkStatus,
            uiLang
          ),
        };
      })
      .filter(
        ({ assessment }) =>
          assessment.urgency === 'overdue' ||
          assessment.urgency === 'urgent3' ||
          assessment.urgency === 'warn7'
      )
      .sort((a, b) => (a.assessment.daysLeft ?? 999) - (b.assessment.daysLeft ?? 999));
  }, [resignations, periodicScanTick, uiLang]);

  const urgentResignationAlerts = useMemo(
    () =>
      resignationAlerts.filter(
        ({ assessment }) =>
          assessment.urgency === 'overdue' || assessment.urgency === 'urgent3'
      ),
    [resignationAlerts]
  );

  const urgentResignationSignature = useMemo(
    () =>
      urgentResignationAlerts
        .map(
          ({ record, assessment }) =>
            `${record.id}:${record.paperworkDeadline}:${assessment.daysLeft}`
        )
        .join('|'),
    [urgentResignationAlerts]
  );

  const contractChangeAlerts = useMemo(() => {
    void periodicScanTick;
    return contractChanges
      .map((rawRecord) => {
        const record = normalizeAndAutoComputeContractChangeDates(rawRecord);
        return {
          record,
          assessment: assessContractChangeDeadline(
            record.paperworkDeadline,
            record.legalDeadline,
            record.paperworkStatus,
            uiLang
          ),
        };
      })
      .filter(
        ({ assessment }) =>
          assessment.urgency === 'overdue' ||
          assessment.urgency === 'urgent3' ||
          assessment.urgency === 'warn7'
      )
      .sort(
        (a, b) =>
          (a.assessment.daysUntilInternal ?? 999) - (b.assessment.daysUntilInternal ?? 999)
      );
  }, [contractChanges, periodicScanTick, uiLang]);

  const urgentContractChangeAlerts = useMemo(
    () =>
      contractChangeAlerts.filter(
        ({ assessment }) =>
          assessment.urgency === 'overdue' || assessment.urgency === 'urgent3'
      ),
    [contractChangeAlerts]
  );

  const weeklyFollowupUrgentCount = useMemo(
    () =>
      weeklyFollowups.filter(
        (item) => computeWeeklyFollowupScheduleStatus(item).kind === 'not_contacted'
      ).length,
    [weeklyFollowups, periodicScanTick]
  );

  const urgentContractChangeSignature = useMemo(
    () =>
      urgentContractChangeAlerts
        .map(
          ({ record, assessment }) =>
            `${record.id}:${record.paperworkDeadline}:${assessment.daysUntilInternal}`
        )
        .join('|'),
    [urgentContractChangeAlerts]
  );

  const combinedUrgentBannerSig = useMemo(
    () => [urgentResignationSignature, urgentContractChangeSignature].filter(Boolean).join('||'),
    [urgentResignationSignature, urgentContractChangeSignature]
  );

  const totalUrgentCornerCount =
    urgentResignationAlerts.length + urgentContractChangeAlerts.length;

  useEffect(() => {
    if (!combinedUrgentBannerSig || dismissedUrgentBannerSig === combinedUrgentBannerSig) {
      return;
    }
    setIsUrgentBannerCollapsed(false);
    const timer = setTimeout(() => {
      setIsUrgentBannerCollapsed(true);
    }, 5000);
    return () => clearTimeout(timer);
  }, [combinedUrgentBannerSig, dismissedUrgentBannerSig]);

  // Periodic scan every 5 minutes + automatic browser notification for deadlines <= 3 days
  useEffect(() => {
    const timer = setInterval(() => {
      setPeriodicScanTick((t) => t + 1);
    }, 5 * 60 * 1000);
    return () => clearInterval(timer);
  }, []);

  useEffect(() => {
    if (!urgentResignationSignature || urgentResignationAlerts.length === 0) return;
    if (
      typeof window !== 'undefined' &&
      'Notification' in window &&
      window.Notification.permission === 'granted' &&
      notifiedResignationSigRef.current !== urgentResignationSignature
    ) {
      notifiedResignationSigRef.current = urgentResignationSignature;
      const lines = urgentResignationAlerts.slice(0, 3).map(({ record, assessment }) => {
        const displayName = getResignationDisplayName(record, uiLang);
        if (assessment.daysLeft !== null && assessment.daysLeft < 0) {
          return uiLang === 'jp'
            ? `• ${displayName}: ${Math.abs(assessment.daysLeft)}日超過`
            : `• ${displayName}: quá hạn ${Math.abs(assessment.daysLeft)} ngày`;
        }
        if (assessment.daysLeft === 0) {
          return uiLang === 'jp'
            ? `• ${displayName}: 提出期限 本日`
            : `• ${displayName}: hạn nộp giấy tờ HÔM NAY`;
        }
        return uiLang === 'jp'
          ? `• ${displayName}: 残り${assessment.daysLeft}日 (${record.paperworkDeadline})`
          : `• ${displayName}: còn ${assessment.daysLeft} ngày (${record.paperworkDeadline})`;
      });
      try {
        new window.Notification(
          t.cornerResigTitle(urgentResignationAlerts.length),
          { body: lines.join('\n') }
        );
      } catch {
        // ignore unsupported Notification constructor contexts
      }
    }
  }, [urgentResignationAlerts, urgentResignationSignature, uiLang, t]);

  const handleRequestBrowserNotifications = useCallback(async () => {
    if (typeof window === 'undefined' || !('Notification' in window)) {
      setNotificationPermission('unsupported');
      showToast(
        uiLang === 'jp'
          ? 'ℹ️ このブラウザはWeb通知に対応していません。'
          : 'ℹ️ Trình duyệt hiện tại không hỗ trợ Web Notification.'
      );
      return;
    }
    try {
      const perm = await window.Notification.requestPermission();
      setNotificationPermission(perm);
      if (perm === 'granted') {
        showToast(
          uiLang === 'jp'
            ? '✅ 退職書類リマインドのブラウザ通知を有効にしました！'
            : '✅ Đã bật thông báo trình duyệt cho nhắc lịch giấy tờ nghỉ việc!'
        );
      } else {
        showToast(
          uiLang === 'jp'
            ? 'ℹ️ ブラウザ通知は未許可です（画面右下のバナーは引き続き表示されます）。'
            : 'ℹ️ Bạn chưa cấp quyền thông báo trình duyệt (vẫn có cảnh báo góc màn hình).'
        );
      }
    } catch {
      showToast(
        uiLang === 'jp'
          ? '⚠️ この環境では通知権限をリクエストできません。'
          : '⚠️ Không thể yêu cầu quyền thông báo trên trình duyệt này.'
      );
    }
  }, [showToast, uiLang]);

  const dailyFocusItems = useMemo<DailyFocusItem[]>(() => {
    const items: DailyFocusItem[] = [];
    const todayYmd = getJstTodayYmd();
    const [ty, tm, td] = todayYmd.split('-').map(Number);
    const todayUtc = Date.UTC(ty, tm - 1, td);
    const dfLabels = t.dailyFocusLabels;

    // 0. URGENT (<= 3 days or overdue) Resignation paperwork deadlines pinned at VERY TOP
    urgentResignationAlerts.forEach(({ record, assessment }) => {
      const displayName = getResignationDisplayName(record, uiLang);
      const compLabel = getResignationCompanyLabel(record.previousCompany, uiLang);
      const urgentTitle =
        assessment.daysLeft !== null && assessment.daysLeft < 0
          ? dfLabels.overdue(Math.abs(assessment.daysLeft), displayName)
          : assessment.daysLeft === 0
          ? dfLabels.dueToday(displayName)
          : dfLabels.dueInDays(assessment.daysLeft ?? 0, displayName);
      items.push({
        id: `focus_resig_${record.id}`,
        category: 'resignation',
        title: urgentTitle,
        subtitle: dfLabels.resigSub(
          record.paperworkDeadline || '-',
          record.resignationDate || '-',
          compLabel
        ),
        urgency: 'critical',
        targetTab: 'resignation',
        entityId: record.id,
      });
    });

    // 0b. Unconfirmed resignation dates (退職日未確定)
    resignations
      .map((r) => normalizeAndAutoComputeResignationDates(r))
      .filter(hasUnconfirmedResignationDate)
      .slice(0, 5)
      .forEach((record) => {
        const displayName = getResignationDisplayName(record, uiLang);
        const compLabel = getResignationCompanyLabel(record.previousCompany, uiLang);
        items.push({
          id: `focus_resig_unconf_${record.id}`,
          category: 'resignation_unconfirmed',
          title:
            uiLang === 'jp'
              ? `⚠️ 退職日未確定・要確認: ${displayName}`
              : `⚠️ Chưa rõ ngày nghỉ việc: ${displayName}`,
          subtitle:
            uiLang === 'jp'
              ? `${compLabel} · 本人へ最終出社日を確認してください`
              : `${compLabel} · Cần nhắn xác nhận ngày nghỉ chính thức`,
          urgency: 'warning',
          targetTab: 'resignation',
          entityId: record.id,
        });
      });

    // 0b-2. URGENT (<= 3 days or overdue) Contract Change (3-1-1 / 1-6) deadlines
    urgentContractChangeAlerts.forEach(({ record, assessment }) => {
      const displayName = record.fullName || record.fbName || (uiLang === 'jp' ? '名前未設定' : 'Chưa rõ tên');
      const procLabel = getContractChangeProcedureLabel(record.procedureType, uiLang);
      const compLabel = record.companyName || '-';
      const dLeft = assessment.daysUntilInternal;
      const urgentTitle =
        dLeft !== null && dLeft < 0
          ? uiLang === 'jp'
            ? `⚠️ [3-1-1] 書類期限超過（${Math.abs(dLeft)}日）: ${displayName}`
            : `⚠️ [3-1-1] Quá hạn ${Math.abs(dLeft)} ngày: ${displayName}`
          : dLeft === 0
          ? uiLang === 'jp'
            ? `⚠️ [3-1-1] 書類提出期限 本日: ${displayName}`
            : `⚠️ [3-1-1] Hạn giấy tờ HÔM NAY: ${displayName}`
          : uiLang === 'jp'
          ? `⚠️ [3-1-1] 書類提出期限まで残り${dLeft ?? 0}日: ${displayName}`
          : `⚠️ [3-1-1] Còn ${dLeft ?? 0} ngày nộp giấy tờ: ${displayName}`;
      items.push({
        id: `focus_cc_${record.id}`,
        category: 'contract_change',
        title: urgentTitle,
        subtitle: `${procLabel} · ${compLabel} · ${record.paperworkDeadline || '-'}`,
        urgency: 'critical',
        targetTab: 'contract_change',
        entityId: record.id,
      });
    });

    // 0b-3. Unconfirmed contract change dates
    contractChanges
      .map((c) => normalizeAndAutoComputeContractChangeDates(c))
      .filter(hasUnconfirmedContractChangeDate)
      .slice(0, 5)
      .forEach((record) => {
        const displayName = record.fullName || record.fbName || (uiLang === 'jp' ? '名前未設定' : 'Chưa rõ tên');
        items.push({
          id: `focus_cc_unconf_${record.id}`,
          category: 'contract_change_unconfirmed',
          title:
            uiLang === 'jp'
              ? `⚠️ [3-1-1] 変更年月日未確定・要確認: ${displayName}`
              : `⚠️ [3-1-1] Chưa rõ ngày đổi HĐ: ${displayName}`,
          subtitle:
            uiLang === 'jp'
              ? `${record.companyName || '-'} · 変更日を確認し3-1-1/1-6別紙を準備`
              : `${record.companyName || '-'} · Xác nhận ngày đổi HĐ để làm 3-1-1 / 1-6`,
          urgency: 'warning',
          targetTab: 'contract_change',
          entityId: record.id,
        });
      });

    // 0b-4. Self-Support Switch (自社支援切替) Reference 3-3号 14-day legal deadline
    weeklyFollowups.forEach((rec) => {
      if (rec.reactionStatus !== 'self_support_switched') return;
      if (rec.supportEndHandoverCompleted) return;
      const dl = String(rec.supportEndLegalDeadline || '').trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(dl)) return;
      const [dy, dm, dd] = dl.split('-').map(Number);
      const diffDays = Math.round((Date.UTC(dy, dm - 1, dd) - todayUtc) / 86400000);
      if (diffDays <= 14) {
        const displayName = rec.fullName || rec.fbName || '-';
        items.push({
          id: `focus_ss33_${rec.id}`,
          category: 'self_support_3_3',
          title:
            diffDays < 0
              ? uiLang === 'jp'
                ? `🏢 [3-3号期限超過 ${Math.abs(diffDays)}日] ${displayName}`
                : `🏢 [Quá hạn 3-3号 ${Math.abs(diffDays)} ngày] ${displayName}`
              : diffDays === 0
              ? uiLang === 'jp'
                ? `🏢 [3-3号 本日締切] ${displayName}`
                : `🏢 [Hạn 3-3号 HÔM NAY] ${displayName}`
              : uiLang === 'jp'
              ? `🏢 [第3-3号 残り${diffDays}日] ${displayName}`
              : `🏢 [Còn ${diffDays} ngày nộp 3-3号] ${displayName}`,
          subtitle:
            uiLang === 'jp'
              ? `${rec.companyName || '-'} · 支援終了日: ${rec.supportEndDate || '-'} → 期限: ${dl}`
              : `${rec.companyName || '-'} · Ngày kết thúc shien: ${rec.supportEndDate || '-'} → Hạn: ${dl}`,
          urgency: diffDays <= 3 ? 'critical' : 'warning',
          targetTab: 'weekly_followup',
          entityId: rec.id,
        });
      }
    });

    // 0c. Stale proposed candidates (> 7 days in 企業提案中 / 面接待ち)
    const staleProposedIds = new Set<string>();
    allPeopleCombined
      .filter((p) => isStale7DayProposal(p))
      .slice(0, 5)
      .forEach((p) => {
        staleProposedIds.add(p.id);
        const displayName = getCandidateDisplayName(p, uiLang);
        const comp = getEffectiveProposedCompany(p) || '-';
        items.push({
          id: `focus_stale_prop_${p.id}`,
          category: 'stale_proposed',
          title:
            uiLang === 'jp'
              ? `⏰ 推薦後7日経過・要確認: ${displayName}`
              : `⏰ Quá 7 ngày chưa có KQ: ${displayName}`,
          subtitle: `${comp} · ${p.proposalDate || p.lastContactDate || '-'}`,
          urgency: 'critical',
          targetTab: 'proposed',
          entityId: p.id,
        });
      });

    // 0d. Eigyo proposal follow-up (> 3 days in 企業提案中 / 書類選考中 / 面接調整中 / 結果待ち)
    allPeopleCombined
      .map((p) => ({ person: p, days: getEigyoProposalFollowUpDays(p, todayYmd) }))
      .filter(({ person, days }) => days > 0 && !staleProposedIds.has(person.id))
      .slice(0, 5)
      .forEach(({ person, days }) => {
        const displayName = getCandidateDisplayName(person, uiLang);
        const comp = getEffectiveProposedCompany(person) || '-';
        items.push({
          id: `focus_eigyo_${person.id}`,
          category: 'eigyo_proposal_followup',
          title: dfLabels.eigyoFollowup(days, displayName),
          subtitle: `${comp} · ${person.progressStatus || ''} (${person.proposalDate || person.interviewDate || person.lastContactDate || '-'})`,
          urgency: days >= 7 ? 'critical' : 'warning',
          targetTab: 'proposed',
          entityId: person.id,
        });
      });

    // 1. Mendan / Interview today or tomorrow
    allPeopleCombined.forEach((p) => {
      const mInfo = extractNormalizedMendanInfo(p);
      const targetTs =
        parseFlexibleDateToTimestamp(p.interviewDate, ty) || mInfo.timestamp;
      if (targetTs > 0) {
        const d = new Date(targetTs + 9 * 60 * 60 * 1000);
        const ymd = d.toISOString().slice(0, 10);
        const [py, pm, pd] = ymd.split('-').map(Number);
        const diffDays = Math.round((Date.UTC(py, pm - 1, pd) - todayUtc) / 86400000);
        if (diffDays === 0 || diffDays === 1) {
          const displayName = getCandidateDisplayName(p, uiLang);
          items.push({
            id: `focus_mendan_${p.id}_${ymd}`,
            category: 'mendan',
            title: `${diffDays === 0 ? dfLabels.today : dfLabels.tomorrow}: ${displayName}`,
            subtitle:
              p.interviewDate || mInfo.dateLabel || p.progressStatus || dfLabels.mendanFallback,
            urgency: diffDays === 0 ? 'critical' : 'warning',
            targetTab: p._isSchool ? 'school' : 'mendan',
            entityId: p.id,
          });
        }
      }
    });

    // 2. Remaining Resignation paperwork deadlines (4..7 days)
    resignationAlerts
      .filter(({ assessment }) => assessment.urgency === 'warn7')
      .forEach(({ record, assessment }) => {
        const displayName = getResignationDisplayName(record, uiLang);
        const compLabel = getResignationCompanyLabel(record.previousCompany, uiLang);
        items.push({
          id: `focus_resig_${record.id}`,
          category: 'resignation',
          title: dfLabels.resigWarn(displayName),
          subtitle: `${assessment.label} · ${compLabel}`,
          urgency: 'warning',
          targetTab: 'resignation',
          entityId: record.id,
        });
      });

    // 2b. Remaining Contract Change deadlines (4..7 days)
    contractChangeAlerts
      .filter(({ assessment }) => assessment.urgency === 'warn7')
      .forEach(({ record, assessment }) => {
        const displayName = record.fullName || record.fbName || (uiLang === 'jp' ? '名前未設定' : 'Chưa rõ tên');
        items.push({
          id: `focus_cc_${record.id}`,
          category: 'contract_change',
          title:
            uiLang === 'jp'
              ? `📄 契約変更届(3-1-1 / 1-6): ${displayName}`
              : `📄 Hồ sơ đổi HĐ (3-1-1 / 1-6): ${displayName}`,
          subtitle: `${assessment.label} · ${record.companyName || '-'}`,
          urgency: 'warning',
          targetTab: 'contract_change',
          entityId: record.id,
        });
      });

    // 3. Uncontacted > 3 days
    urgentFollowUpList.slice(0, 5).forEach(({ person, reason }) => {
      const displayName = getCandidateDisplayName(person, uiLang);
      items.push({
        id: `focus_uncontacted_${person.id}`,
        category: 'uncontacted',
        title: dfLabels.followup(displayName),
        subtitle: reason || dfLabels.uncontactedFallback,
        urgency: 'warning',
        targetTab: person._isSchool ? 'school' : 'all',
        entityId: person.id,
      });
    });

    // 3b. Naitei Visa Application Submission Deadline (<= 7 days / overdue)
    allPeopleCombined.forEach((p) => {
      const deadlineStr = String(p.visaSubmissionDeadline || '').trim();
      const st = String(p.progressStatus || '').trim();
      if (!deadlineStr || st === '入社済み' || PROPOSED_JITAI_STATUSES.includes(st)) return;
      const dlTs = parseFlexibleDateToTimestamp(deadlineStr, ty);
      if (dlTs > 0) {
        const d = new Date(dlTs + 9 * 60 * 60 * 1000);
        const ymd = d.toISOString().slice(0, 10);
        const [py, pm, pd] = ymd.split('-').map(Number);
        const diffDays = Math.round((Date.UTC(py, pm - 1, pd) - todayUtc) / 86400000);
        if (diffDays <= 7) {
          const displayName = getCandidateDisplayName(p, uiLang);
          const compLabel = p.naiteiCompany || getEffectiveProposedCompany(p) || '';
          const joinLabel = p.expectedJoinDate ? ` · ${p.expectedJoinDate}` : '';
          items.push({
            id: `focus_visa_sub_${p.id}`,
            category: 'visa_submission',
            title:
              diffDays < 0
                ? t.visaSubLabels.overdue(Math.abs(diffDays), displayName)
                : diffDays === 0
                ? t.visaSubLabels.dueToday(displayName)
                : t.visaSubLabels.dueInDays(diffDays, displayName),
            subtitle: `${deadlineStr}${compLabel ? ` · ${compLabel}` : ''}${joinLabel}`,
            urgency: diffDays <= 2 ? 'critical' : 'warning',
            targetTab: 'proposed',
            entityId: p.id,
          });
        }
      }
    });

    // 4. Residence card expiry < 90 days
    allPeopleCombined.forEach((p) => {
      if (!p.visaExpiry) return;
      const expTs = parseFlexibleDateToTimestamp(p.visaExpiry, ty);
      if (expTs > 0) {
        const diffDays = Math.round((expTs - todayUtc) / 86400000);
        if (diffDays >= -30 && diffDays <= 90) {
          const displayName = getCandidateDisplayName(p, uiLang);
          items.push({
            id: `focus_visa_${p.id}`,
            category: 'visa_expiry',
            title: dfLabels.visaExp(displayName),
            subtitle:
              diffDays < 0
                ? dfLabels.visaExpired(Math.abs(diffDays), p.visaExpiry)
                : dfLabels.visaRemain(diffDays, p.visaExpiry),
            urgency: diffDays <= 30 ? 'critical' : 'warning',
            targetTab: p._isSchool ? 'school' : 'all',
            entityId: p.id,
          });
        }
      }
    });

    // 5. Weekly Support Periodic Mendan (3-month schedule <= 14 days or overdue)
    weeklyFollowups.forEach((rec) => {
      if (
        rec.reactionStatus === 'resigning_excluded' ||
        rec.reactionStatus === 'self_support_switched'
      ) {
        return;
      }
      const mendan = assessWeeklyMendanSchedule(rec, todayYmd);
      if (mendan.isDueSoonOrOverdue) {
        items.push({
          id: `focus_mendan3m_${rec.id}`,
          category: 'weekly_mendan',
          title:
            mendan.isOverdue
              ? uiLang === 'jp'
                ? `🗓️ [定期面談超過 ${Math.abs(mendan.daysUntilNext ?? 0)}日] ${rec.fullName}`
                : `🗓️ [Quá hạn Mendan định kỳ ${Math.abs(mendan.daysUntilNext ?? 0)} ngày] ${rec.fullName}`
              : uiLang === 'jp'
              ? `🗓️ [定期面談 残${mendan.daysUntilNext ?? 0}日] ${rec.fullName}`
              : `🗓️ [Mendan định kỳ còn ${mendan.daysUntilNext ?? 0} ngày] ${rec.fullName}`,
          subtitle: `${rec.companyName || '-'} · ${
            uiLang === 'jp' ? '次回予定' : 'Dự kiến'
          }: ${mendan.nextMendanDate || '-'}`,
          urgency: mendan.isOverdue ? 'critical' : 'warning',
          targetTab: 'weekly_followup',
          entityId: rec.id,
        });
      }
    });

    // 6. Post-Resignation 4 Exit Documents (>= 14 days post resignation & incomplete)
    resignations.forEach((rec) => {
      const docs = assessPostResignationExitDocs(rec, todayYmd);
      if (docs.isReminderWindow) {
        const displayName = getResignationDisplayName(rec, uiLang);
        const compLabel = getResignationCompanyLabel(rec.previousCompany, uiLang);
        items.push({
          id: `focus_exitdocs_${rec.id}`,
          category: 'resignation_exit_docs',
          title:
            uiLang === 'jp'
              ? `📄 [退職後4書類 未回収 (${docs.completedCount}/${docs.totalCount})] ${displayName}`
              : `📄 [Thiếu giấy tờ sau nghỉ (${docs.completedCount}/${docs.totalCount})] ${displayName}`,
          subtitle: `${compLabel} · ${
            uiLang === 'jp'
              ? `退職${docs.daysSinceResig ?? 0}日経過`
              : `Sau nghỉ ${docs.daysSinceResig ?? 0} ngày`
          }`,
          urgency: 'warning',
          targetTab: 'resignation',
          entityId: rec.id,
        });
      }
    });

    return items;
  }, [
    allPeopleCombined,
    resignations,
    resignationAlerts,
    urgentResignationAlerts,
    contractChanges,
    contractChangeAlerts,
    urgentContractChangeAlerts,
    weeklyFollowups,
    urgentFollowUpList,
    t.dailyFocusLabels,
    t.visaSubLabels,
    uiLang,
  ]);

  const dailyFocusGroups = useMemo(() => {
    const urgentItems: DailyFocusItem[] = [];
    const visaMendanItems: DailyFocusItem[] = [];
    const eigyoFollowupItems: DailyFocusItem[] = [];
    const exitDocsItems: DailyFocusItem[] = [];

    dailyFocusItems.forEach((item) => {
      if (item.category === 'resignation_exit_docs') {
        exitDocsItems.push(item);
      } else if (
        item.category === 'eigyo_proposal_followup' ||
        item.category === 'stale_proposed' ||
        item.category === 'uncontacted'
      ) {
        eigyoFollowupItems.push(item);
      } else if (
        item.category === 'weekly_mendan' ||
        (item.category === 'visa_expiry' && item.urgency !== 'critical')
      ) {
        visaMendanItems.push(item);
      } else {
        urgentItems.push(item);
      }
    });

    return [
      {
        id: 'urgent' as const,
        label:
          uiLang === 'jp'
            ? '🚨 緊急・本日対応（退職日未確定・本日面談・期限30日以内）'
            : '🚨 Khẩn · Xử lý hôm nay（Chưa chốt ngày nghỉ · Mendan · ≤30 ngày）',
        headerClass: 'border-rose-200 bg-rose-50/70 text-rose-900',
        badgeClass: 'bg-rose-100 text-rose-800',
        items: urgentItems,
      },
      {
        id: 'visa_mendan' as const,
        label:
          uiLang === 'jp'
            ? '🛂 ビザ更新・定期面談（3ヶ月周期）予定'
            : '🛂 Gia hạn Visa · Lịch Mendan định kỳ（Chu kỳ 3 tháng）',
        headerClass: 'border-indigo-200 bg-indigo-50/70 text-indigo-900',
        badgeClass: 'bg-indigo-100 text-indigo-800',
        items: visaMendanItems,
      },
      {
        id: 'eigyo_followup' as const,
        label:
          uiLang === 'jp'
            ? '💬 営業進捗確認・週次フォロー'
            : '💬 Hỏi tiến độ Eigyo · Follow tuần',
        headerClass: 'border-sky-200 bg-sky-50/70 text-sky-900',
        badgeClass: 'bg-sky-100 text-sky-800',
        items: eigyoFollowupItems,
      },
      {
        id: 'exit_docs' as const,
        label:
          uiLang === 'jp'
            ? '📄 退職後4書類回収チェック'
            : '📄 Kiểm tra thu 4 giấy tờ sau nghỉ việc',
        headerClass: 'border-amber-200 bg-amber-50/70 text-amber-900',
        badgeClass: 'bg-amber-100 text-amber-800',
        items: exitDocsItems,
      },
    ];
  }, [dailyFocusItems, uiLang]);

  const toggleDailyFocusItem = useCallback((id: string) => {
    setDailyFocusCompleted((prev) => ({
      ...prev,
      [id]: !prev[id],
    }));
  }, []);

  const handleCompleteAllResignationExitDocs = useCallback(
    (resignationId: string) => {
      const allChecked: Partial<Record<ResignationExitDocKey, boolean>> = {};
      RESIGNATION_EXIT_DOC_ITEMS.forEach((doc) => {
        allChecked[doc.key] = true;
      });
      const nowIso = new Date().toISOString();
      let targetDisplayName = '';
      setResignations((prev) =>
        prev.map((rec) => {
          if (rec.id !== resignationId) return rec;
          targetDisplayName = getResignationDisplayName(rec, uiLang);
          return applyManualProtectionOnResignationSave(rec, {
            ...rec,
            exitDocsChecklist: {
              ...(rec.exitDocsChecklist || {}),
              ...allChecked,
            },
            gasProtected: true,
            updatedAt: nowIso,
          });
        })
      );
      setDailyFocusCompleted((prev) => ({
        ...prev,
        [`focus_exitdocs_${resignationId}`]: true,
      }));
      showToast(
        uiLang === 'jp'
          ? `✅ 退職後4書類をすべて回収完了にしました（GAS上書き保護ON）${targetDisplayName ? `: ${targetDisplayName}` : ''}`
          : `✅ Đã đánh dấu thu đủ 4 giấy tờ sau nghỉ việc (bật bảo vệ GAS)${targetDisplayName ? `: ${targetDisplayName}` : ''}`
      );
    },
    [showToast, uiLang]
  );

  const activeTabCandidates = useMemo(() => {
    if (activeTab === 'personal') return personalCandidates;
    if (activeTab === 'company') return companyCandidates;
    if (activeTab === 'line') return lineCandidates;
    if (activeTab === 'ptChannel') return ptChannelCandidates;
    if (activeTab === 'other') return otherCandidates;
    if (activeTab === 'school') return schoolCandidates;
    if (activeTab === 'mendan') return mendanPeopleSorted;
    if (activeTab === 'proposed') return allProposedPeople;
    return allPeopleCombined;
  }, [
    activeTab,
    personalCandidates,
    companyCandidates,
    lineCandidates,
    ptChannelCandidates,
    otherCandidates,
    schoolCandidates,
    mendanPeopleSorted,
    allProposedPeople,
    allPeopleCombined,
  ]);

  const industryFilterOptions = useMemo(() => {
    const options = buildCandidateIndustryFilterOptions(activeTabCandidates);
    if (
      industryFilter !== 'all' &&
      !options.some((opt) => opt.value.toLowerCase() === industryFilter.toLowerCase())
    ) {
      return [...options, { value: industryFilter, count: 0, label: `${industryFilter} (0)` }];
    }
    return options;
  }, [activeTabCandidates, industryFilter]);

  const nationalityFilterOptions = useMemo(() => {
    const set = new Set<string>();
    allPeopleCombined.forEach((p) => {
      const val = String(p.nationality || '').trim();
      if (val && val !== 'undefined' && val !== 'null') {
        set.add(val);
      }
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [allPeopleCombined]);

  const proposedCompanyFilterOptions = useMemo(() => {
    const set = new Set<string>();
    allPeopleCombined.forEach((p) => {
      const comp = String(getEffectiveProposedCompany(p) || '').trim();
      if (isCleanProposedCompanyOption(comp)) {
        set.add(comp);
      }
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [allPeopleCombined]);

  const residencePrefectureOptions = useMemo(() => {
    const counts = new Map<string, number>();
    let unconfirmedCount = 0;
    activeTabCandidates.forEach((p) => {
      const pref = extractConfirmedResidencePrefecture(p.address);
      if (!pref) {
        unconfirmedCount += 1;
      } else {
        counts.set(pref, (counts.get(pref) || 0) + 1);
      }
    });
    const prefectures = Array.from(counts.entries())
      .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
      .map(([name, count]) => ({ name, count }));
    return { prefectures, unconfirmedCount };
  }, [activeTabCandidates]);

  const kyujinFbRotation = useMemo(
    () => evaluateKyujinFbPostingRotation(kyujins, getJstTodayYmd()),
    [kyujins]
  );

  const filteredCandidates = useMemo(() => {
    const baseList: Candidate[] = activeTabCandidates;

    const q = debouncedSearchQuery.trim().toLowerCase();
    const qNoHash = q.replace(/^#+/, '').trim();
    const now = new Date();
    const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    const todayYmd = getJstTodayYmd();

    let result = baseList.filter((p) => {
      if (q) {
        const histText = (p.proposalHistory || [])
          .map((h) => {
            const matchedComp = h.slotId
              ? kyujins.find((k) => (k.areaBreakdown || []).some((s) => s.slotId === h.slotId))
              : kyujins.find(
                  (k) =>
                    normalizeKyujinCompanyName(k.companyName).toLowerCase() ===
                    normalizeKyujinCompanyName(h.companyName).toLowerCase()
                );
            const matchedSlot = h.slotId
              ? matchedComp?.areaBreakdown?.find((s) => s.slotId === h.slotId)
              : undefined;
            const liveBadge =
              matchedComp && matchedSlot
                ? formatAnonymousJobCodeBadge(matchedComp, matchedSlot).replace(/^#+/, '')
                : '';
            const cleanCode = String(h.jobCode || '').replace(/^#+/, '').trim();
            return [
              cleanCode ? `#${cleanCode}` : '',
              cleanCode,
              liveBadge ? `#${liveBadge}` : '',
              liveBadge,
              h.companyName,
              h.industry,
              h.area,
            ]
              .filter(Boolean)
              .join(' ');
          })
          .join(' ');
        const searchFields = [
          p.kintoneId,
          p.name,
          p.fbName,
          p.proxyContactName,
          p.referralFeeNote,
          p.ptPartnerName,
          p.nationality,
          p.desiredIndustry,
          p.desiredArea,
          p.address,
          p.phone,
          p.email,
          p.jlpt,
          p.visaStatus,
          p.visaExpiry,
          p.residenceCardNumber,
          p.previousCompany,
          p.birthDate,
          p.passedExam,
          p.japanExperience,
          p.conversionGoal,
          p.salaryExpectation,
          p.proposedCompany,
          getEffectiveProposedCompany(p),
          histText,
          p.schoolName,
          getEffectiveCandidateSchoolName(p),
          p.graduationDate,
          getEffectiveCandidateGraduationDate(p),
          p.negotiationLog,
          p.memo,
        ];
        if (
          !matchesNormalizedPhoneOrQuery(searchFields, q) &&
          !(qNoHash && matchesNormalizedPhoneOrQuery(searchFields, qNoHash)) &&
          !doesAreaMatchFilter(p.desiredArea || '', q)
        ) {
          return false;
        }
      }

      const st = String(p.progressStatus || '新規相談').trim();

      if (statusFilter !== 'all' && st !== statusFilter) {
        return false;
      }

      // Default clean active prospecting view (unless viewing Proposed tab, specific status, triage pill, or declined filter)
      if (
        activeTab !== 'proposed' &&
        statusFilter === 'all' &&
        triageStatusFilter === 'all' &&
        careFilter !== 'declined'
      ) {
        if (DEFAULT_HIDDEN_CANDIDATE_STATUSES.has(st)) {
          if (!shouldAutoResurfacePausedCandidate(p, todayYmd)) {
            return false;
          }
        }
        if (p.movedToWeeklyFollowupId && (st === '内定承諾' || st === '入社済み')) {
          return false;
        }
      }

      if (triageStatusFilter !== 'all' && triageStatusFilter !== 'show_all') {
        if (triageStatusFilter === 'open_search' && st !== 'オーダー開拓中（希望条件マッチ待ち）') {
          return false;
        }
        if (triageStatusFilter === 'paused_exam' && st !== '保留・連絡待ち（資格取得後再開）') {
          return false;
        }
        if (triageStatusFilter === 'self_waiting' && st !== '連絡不要・本人連絡待ち') {
          return false;
        }
        if (
          triageStatusFilter === 'consultation_closed' &&
          st !== '相談終了・未推薦（相談段階見送り）'
        ) {
          return false;
        }
        if (triageStatusFilter === 'other_accepted' && st !== '他社内定・支援終了') {
          return false;
        }
        if (triageStatusFilter === 'account_lost' && st !== 'アカウント紛失・連絡不可') {
          return false;
        }
        if (triageStatusFilter === 'no_response' && st !== '辞退・終了（連絡不通）') {
          return false;
        }
        if (
          triageStatusFilter === 'declined_all' &&
          (!hasSpecificProposedCompany(p) ||
            st === '相談終了・未推薦（相談段階見送り）' ||
            (!PROPOSED_JITAI_STATUSES.includes(st) && !extractDeclineReason(p)))
        ) {
          return false;
        }
      }

      if (replyQueueFilter !== 'all') {
        if (replyQueueFilter === 'proxy_referral') {
          if (
            p.contactChannelType !== 'friend_free' &&
            p.contactChannelType !== 'third_party_paid'
          ) {
            return false;
          }
        } else {
          const qStatus = getEffectiveReplyQueueStatus(p);
          if (qStatus !== replyQueueFilter) return false;
        }
      }

      if (residenceFilter !== 'all') {
        const confirmedPref = extractConfirmedResidencePrefecture(p.address);
        if (residenceFilter === 'unconfirmed') {
          if (confirmedPref) return false;
        } else if (confirmedPref !== residenceFilter) {
          return false;
        }
      }

      if (industryFilter !== 'all') {
        const normalizedIndustries = extractNormalizedCandidateIndustries(p.desiredIndustry || '');
        if (
          !normalizedIndustries.some(
            (ind) => ind.toLowerCase() === industryFilter.toLowerCase()
          )
        ) {
          return false;
        }
      }

      if (nationalityFilter !== 'all') {
        const pNat = String(p.nationality || '').trim();
        if (pNat !== nationalityFilter) {
          return false;
        }
      }

      if (proposedCompanyFilter !== 'all') {
        const pComp = String(getEffectiveProposedCompany(p) || '').trim();
        if (pComp !== proposedCompanyFilter) {
          return false;
        }
      }

      if (activeTab === 'school' && schoolNameFilter !== 'all') {
        const pSchool = getEffectiveCandidateSchoolName(p);
        if (schoolNameFilter === '__UNSET__') {
          if (pSchool) return false;
        } else if (pSchool !== schoolNameFilter) {
          return false;
        }
      }

      if (activeTab === 'proposed' && proposedMonthFilter !== 'all') {
        const mInfo = extractNormalizedMendanInfo(p);
        const ym = String(p.proposalDate || mInfo.dateLabel || p.lastContactDate || '').slice(0, 7);
        if (ym !== proposedMonthFilter) return false;
      }

      if (activeTab === 'proposed' && proposedStageFilter !== 'all') {
        const grp = classifyProposedSubTab(p);
        if (grp !== proposedStageFilter) return false;
        if (proposedStageFilter === 'jitai' && jitaiSubFilter !== 'all') {
          const stInner = String(p.progressStatus || '').trim();
          if (jitaiSubFilter === '辞退・終了') {
            if (
              [
                '内定辞退',
                '選考中辞退',
                '他社内定・支援終了',
                '辞退・終了（連絡不通）',
                '不合格',
              ].includes(stInner)
            ) {
              return false;
            }
          } else if (stInner !== jitaiSubFilter) {
            return false;
          }
        }
      }

      if (activeTab === 'proposed' && freeJinzaiOnlyFilter) {
        if (!isFreeJinzaiCandidate(p)) return false;
      }

      if (activeTab === 'proposed' && eigyoWaitingOnlyFilter) {
        if (!isCandidateWaitingForEigyoFollowUp(p, todayYmd)) return false;
      }

      if (careFilter === 'recent7') {
        const lastTs = parseFlexibleDateToTimestamp(p.lastContactDate, 2026);
        if (!lastTs || todayStart - lastTs > 7 * 86400000) return false;
      } else if (careFilter === 'scheduled') {
        const mInfo = extractNormalizedMendanInfo(p);
        const hasUpcoming =
          ['面談調整中', '1次面接予定', '2次面接予定', '面接調整中'].includes(st) ||
          mInfo.timestamp >= todayStart;
        if (!hasUpcoming) return false;
      } else if (careFilter === 'recentMendan') {
        const mInfo = extractNormalizedMendanInfo(p);
        if (!mInfo.hasMendan) return false;
      } else if (careFilter === 'urgent') {
        if (!getUrgentFollowUpReason(p, uiLang)) return false;
      } else if (careFilter === 'declined') {
        if (!hasSpecificProposedCompany(p) || st === '相談終了・未推薦（相談段階見送り）') {
          return false;
        }
        const reason = extractDeclineReason(p);
        if (!reason && !PROPOSED_JITAI_STATUSES.includes(st)) return false;
        const rq = declineReasonQuery.trim().toLowerCase();
        if (rq && !`${reason} ${p.memo || ''} ${p.name || ''}`.toLowerCase().includes(rq)) {
          return false;
        }
      }

      return true;
    });

    if (
      (careFilter === 'recentMendan' || activeTab === 'mendan') &&
      candidateSortDir === 'queue'
    ) {
      result = [...result].sort(
        (a, b) =>
          extractNormalizedMendanInfo(b).timestamp -
          extractNormalizedMendanInfo(a).timestamp
      );
    } else {
      result = [...result].sort((a, b) =>
        compareCandidatesByReplyQueue(
          a,
          b,
          candidateSortDir === 'oldest' ? 'oldest' : 'newest'
        )
      );
    }

    return result;
  }, [
    activeTab,
    activeTabCandidates,
    candidates,
    schoolStudents,
    debouncedSearchQuery,
    statusFilter,
    industryFilter,
    nationalityFilter,
    proposedCompanyFilter,
    schoolNameFilter,
    proposedMonthFilter,
    proposedStageFilter,
    freeJinzaiOnlyFilter,
    eigyoWaitingOnlyFilter,
    jitaiSubFilter,
    careFilter,
    declineReasonQuery,
    replyQueueFilter,
    triageStatusFilter,
    candidateSortDir,
    residenceFilter,
    kyujins,
    uiLang,
  ]);

  const visibleCandidates = useMemo(
    () => filteredCandidates.slice(0, candidateVisibleLimit),
    [filteredCandidates, candidateVisibleLimit]
  );

  const visibleJobMatchMap = useMemo(() => {
    const map = new Map<string, ReturnType<typeof evaluateCandidateKyujinMatches>>();
    visibleCandidates.forEach((p) => {
      const st = String(p.progressStatus || '').trim();
      if (
        PROPOSED_JITAI_STATUSES.includes(st) ||
        PROPOSED_FAILED_STATUSES.includes(st) ||
        st === '入社済み'
      ) {
        return;
      }
      const hasCriteria =
        Boolean(
          String(p.desiredIndustry || '').trim() &&
            !/^(?:未設定|未定|不問|要確認)$/i.test(String(p.desiredIndustry || '').trim())
        ) ||
        Boolean(
          String(p.desiredArea || '').trim() &&
            !/^(?:未設定|未定|不問|要確認)$/i.test(String(p.desiredArea || '').trim())
        ) ||
        Boolean(p.jlpt && p.jlpt !== '要確認');
      if (!hasCriteria) return;
      map.set(p.id, evaluateCandidateKyujinMatches(p, kyujins, uiLang));
    });
    return map;
  }, [visibleCandidates, kyujins, uiLang]);

  const kyujinStats = useMemo(() => {
    let totalSlots = 0;
    let openSlots = 0;
    let closedSlots = 0;
    let bonusSlots = 0;
    let baitoSlots = 0;
    let missingSalarySlots = 0;
    kyujins.forEach((c) => {
      (c.areaBreakdown || []).forEach((sl) => {
        totalSlots += 1;
        if (sl.recruitmentStatus === '募集終了') closedSlots += 1;
        else openSlots += 1;
        if (sl.bonus === '賞与あり') bonusSlots += 1;
        const isSlotBaito = /baito|アルバイト|パート/i.test(
          sl.employmentType || c.employmentType || ''
        );
        if (isSlotBaito) {
          baitoSlots += 1;
        }
        if (isKyujinSalaryMissing(sl, isSlotBaito)) {
          missingSalarySlots += 1;
        }
      });
    });
    return {
      totalCompanies: kyujins.length,
      totalSlots,
      openSlots,
      closedSlots,
      bonusSlots,
      baitoSlots,
      missingSalarySlots,
    };
  }, [kyujins]);

  const filteredKyujinCompanies = useMemo(() => {
    const q = kyujinSearch.trim().toLowerCase();
    return kyujins
      .map((comp) => {
        const matchedSlots = (comp.areaBreakdown || []).filter((sl) => {
          if (kyujinStatusFilter === 'open' && sl.recruitmentStatus === '募集終了') return false;
          if (kyujinStatusFilter === 'closed' && sl.recruitmentStatus !== '募集終了') return false;
          if (kyujinBonusOnly && sl.bonus !== '賞与あり') return false;

          const slotInd = sl.industry || comp.industry || '';
          const slotSector =
            sl.sector || comp.sector || detectSectorFromIndustryOrText(slotInd, sl.jobDescription || '');
          const slotEmp =
            sl.employmentType ||
            comp.employmentType ||
            detectEmploymentTypeFromText(`${sl.salary || ''} ${sl.hourlyWage || ''}`);
          const isSlotBaito = /baito|アルバイト|パート/i.test(slotEmp);

          if (kyujinMissingSalaryOnly && !isKyujinSalaryMissing(sl, isSlotBaito)) return false;

          if (kyujinSectorFilter !== 'all' && slotSector !== kyujinSectorFilter) return false;
          if (kyujinIndustryFilter !== 'all' && slotInd !== kyujinIndustryFilter) return false;
          if (
            kyujinEmploymentTypeFilter !== 'all' &&
            slotEmp !== kyujinEmploymentTypeFilter
          ) {
            return false;
          }
          if (kyujinFacilityFilter !== 'all' && sl.facilityType !== kyujinFacilityFilter) {
            return false;
          }

          if (kyujinShiftTypeFilter !== 'all') {
            const effectiveShiftType =
              sl.shiftType || detectKyujinShiftType(sl.shiftTime, sl.jobDescription);
            if (kyujinShiftTypeFilter === '日勤のみ' && !/日勤/.test(effectiveShiftType)) {
              return false;
            }
            if (kyujinShiftTypeFilter === 'シフト制' && !/シフト/.test(effectiveShiftType)) {
              return false;
            }
            if (kyujinShiftTypeFilter === '夜勤あり' && !/夜勤/.test(effectiveShiftType)) {
              return false;
            }
          }

          if (kyujinFbFilter === 'never_posted') {
            const dates = Array.isArray(sl.fbPostedDates) ? sl.fbPostedDates : [];
            if (sl.lastFbPostedDate || dates.length > 0 || (sl.fbPostCount || 0) > 0) {
              return false;
            }
          } else if (kyujinFbFilter === 'not_this_week') {
            const rotItem = kyujinFbRotation.items.find(
              (it) => it.company.id === comp.id && it.slot.slotId === sl.slotId
            );
            if (rotItem && rotItem.status === 'recent_ok') {
              return false;
            }
          }

          if (q) {
            const qNoHash = q.replace(/^#+/, '').trim();
            const cleanCode = String(sl.jobCode || '').replace(/^#+/, '').trim();
            const anonBadge = formatAnonymousJobCodeBadge(comp, sl).replace(/^#+/, '').trim();
            const hay = [
              comp.companyName,
              slotSector,
              slotInd,
              slotEmp,
              cleanCode ? `#${cleanCode}` : '',
              cleanCode,
              anonBadge ? `#${anonBadge}` : '',
              anonBadge,
              sl.jobCode,
              sl.facilityName,
              sl.area,
              sl.shiftTime,
              sl.shiftType,
              sl.holidays,
              sl.overtimeHours,
              sl.salary,
              sl.hourlyWage,
              sl.estimatedNetSalary,
              sl.annualSalary,
              sl.nightShiftAllowance,
              sl.minJlpt,
              sl.facilityType,
              sl.experienceRequirement,
              sl.experienceDetail,
              sl.jobDescription,
            ]
              .filter(Boolean)
              .join(' ')
              .toLowerCase();
            if (!hay.includes(q) && !(qNoHash && hay.includes(qNoHash))) return false;
          }
          return true;
        });

        return { ...comp, areaBreakdown: matchedSlots };
      })
      .filter((comp) => comp.areaBreakdown.length > 0);
  }, [
    kyujins,
    kyujinSearch,
    kyujinStatusFilter,
    kyujinBonusOnly,
    kyujinMissingSalaryOnly,
    kyujinSectorFilter,
    kyujinIndustryFilter,
    kyujinEmploymentTypeFilter,
    kyujinFacilityFilter,
    kyujinShiftTypeFilter,
    kyujinFbFilter,
    kyujinFbRotation,
  ]);

  // ==========================================================================
  // CANDIDATE CRUD & CHAT AUTO-EXTRACTION
  // ==========================================================================
  const handleMarkContactedToday = (person: Candidate, isSchool: boolean) => {
    const now = new Date();
    const todayIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(
      now.getDate()
    ).padStart(2, '0')}`;
    const nowIso = now.toISOString();
    const nextAttemptCount = (person.contactAttemptCount || 0) + 1;
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === person.id
          ? {
              ...p,
              lastContactDate: todayIso,
              contactAttemptCount: (p.contactAttemptCount || 0) + 1,
              updatedAt: nowIso,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    if (
      nextAttemptCount >= 3 &&
      ![...PROPOSED_NAITEI_STATUSES, ...PROPOSED_JITAI_STATUSES].includes(
        person.progressStatus || ''
      )
    ) {
      showToast(
        uiLang === 'jp'
          ? `📵 ${getCandidateDisplayName(person, uiLang)} さんは ${nextAttemptCount}回目の連絡です — 「辞退・終了（連絡不通）」への切替＆終了案内送信が可能になりました`
          : `📵 ${getCandidateDisplayName(person, uiLang)} đã liên hệ ${nextAttemptCount} lần — Có thể chuyển sang "辞退・終了（連絡不通）" và gửi tin nhắn kết thúc`
      );
    } else {
      showToast(t.toasts.contactedUpdated(getCandidateDisplayName(person, uiLang), todayIso));
    }
  };

  const handleQuickClearContactBadge = (person: Candidate, isSchool: boolean) => {
    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const displayName = getCandidateDisplayName(person, uiLang);
    const contactNote =
      uiLang === 'jp'
        ? `[${todayIso} 連絡済] 応答確認・連絡カウンター解除`
        : `[${todayIso} Đã liên hệ] Đã kết nối · Xóa cảnh báo mất liên lạc`;
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === person.id
          ? {
              ...p,
              lastContactDate: todayIso,
              contactAttemptCount: 0,
              memo: p.memo ? `${contactNote}\n${p.memo}` : contactNote,
              updatedAt: nowIso,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    showToast(
      uiLang === 'jp'
        ? `💬 ${displayName}: 本日連絡済に更新し、不通バッジ(📵)を解除しました`
        : `💬 ${displayName}: Đã đánh dấu Đã liên hệ & xóa cảnh báo 📵`
    );
  };

  const handleQuickStatusChange = (personId: string, isSchool: boolean, newStatus: string) => {
    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === personId
          ? {
              ...p,
              progressStatus: newStatus,
              proposalDate:
                ['企業提案中', '書類選考中'].includes(newStatus) && !p.proposalDate
                  ? todayIso
                  : p.proposalDate,
              lastContactDate: todayIso,
              updatedAt: nowIso,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    requestImmediateServerSave();
    showToast(t.toasts.statusUpdated(newStatus));
  };

  const handleToggleFbPersonalVsCompany = (person: Candidate, isSchool: boolean) => {
    const nextChannel: ChannelType = person.channel === 'company' ? 'personal' : 'company';
    const nowIso = new Date().toISOString();
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === person.id
          ? {
              ...p,
              channel: nextChannel,
              channelManuallyEdited: true,
              updatedAt: nowIso,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    requestImmediateServerSave();
    showToast(
      uiLang === 'jp'
        ? `↔️ 「${getCandidateDisplayName(person, uiLang)}」を${
            nextChannel === 'company' ? 'FB会社公式' : 'FB個人'
          }へ切り替えました`
        : `↔️ Đã đổi "${getCandidateDisplayName(person, uiLang)}" sang ${
            nextChannel === 'company' ? 'FB Công ty' : 'FB Cá nhân'
          }`
    );
  };

  const handleUpdateContactChannelType = (
    person: Candidate,
    isSchool: boolean,
    nextType: ContactChannelType,
    extra?: { proxyContactName?: string; referralFeeNote?: string }
  ) => {
    const nowIso = new Date().toISOString();
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === person.id
          ? {
              ...p,
              contactChannelType: nextType,
              proxyContactName:
                extra?.proxyContactName !== undefined
                  ? extra.proxyContactName
                  : nextType === 'self'
                  ? ''
                  : p.proxyContactName,
              referralFeeNote:
                extra?.referralFeeNote !== undefined
                  ? extra.referralFeeNote
                  : nextType !== 'third_party_paid'
                  ? ''
                  : p.referralFeeNote,
              updatedAt: nowIso,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    requestImmediateServerSave();
  };

  const handleMarkReplyQueueStatus = (
    person: Candidate,
    isSchool: boolean,
    nextQueueStatus: ReplyQueueStatus
  ) => {
    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const nextCount =
      nextQueueStatus === 'waiting_reply'
        ? (person.sendAttemptCount || 0) + 1
        : person.sendAttemptCount || 0;
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === person.id
          ? {
              ...p,
              replyQueueStatus: nextQueueStatus,
              sendAttemptCount:
                nextQueueStatus === 'waiting_reply'
                  ? (p.sendAttemptCount || 0) + 1
                  : p.sendAttemptCount,
              lastSentAt: nextQueueStatus === 'waiting_reply' ? nowIso : p.lastSentAt,
              lastContactDate: todayIso,
              updatedAt: nowIso,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    requestImmediateServerSave();
    showToast(
      nextQueueStatus === 'replied'
        ? uiLang === 'jp'
          ? `🔥 「${getCandidateDisplayName(person, uiLang)}」を返信あり（優先表示）に更新しました`
          : `🔥 Đã đánh dấu "${getCandidateDisplayName(person, uiLang)}" là Đã phản hồi (ưu tiên trên cùng)`
        : uiLang === 'jp'
        ? `📤 「${getCandidateDisplayName(person, uiLang)}」を送信済（${nextCount}回目・返信待ち）に記録しました`
        : `📤 Đã đánh dấu "${getCandidateDisplayName(person, uiLang)}" Đã gửi lần ${nextCount} · Chờ phản hồi`
    );
  };

  const handleOneClickTriageStatus = (
    person: Candidate,
    isSchool: boolean,
    targetStatus: string,
    extra?: { resumeReminderDate?: string; reasonNote?: string }
  ) => {
    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const noteLine = `[${todayIso} ${targetStatus}]${
      extra?.resumeReminderDate ? ` 再開予定: ${extra.resumeReminderDate}` : ''
    }${extra?.reasonNote ? ` ${extra.reasonNote}` : ''}`;
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === person.id
          ? {
              ...p,
              progressStatus: targetStatus,
              resumeReminderDate:
                extra?.resumeReminderDate !== undefined
                  ? extra.resumeReminderDate
                  : targetStatus === '保留・連絡待ち（資格取得後再開）'
                  ? p.resumeReminderDate
                  : '',
              lastContactDate: todayIso,
              updatedAt: nowIso,
              memo: p.memo ? `${noteLine}\n${p.memo}` : noteLine,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    requestImmediateServerSave();
    showToast(t.toasts.statusUpdated(targetStatus));
  };

  const handleMarkKyujinFbPosted = (companyId: string, slotId: string) => {
    const todayYmd = getJstTodayYmd();
    setKyujins((prev) =>
      prev.map((comp) => {
        if (comp.id !== companyId) return comp;
        return {
          ...comp,
          areaBreakdown: (comp.areaBreakdown || []).map((sl) => {
            if (sl.slotId !== slotId) return sl;
            const prevDates = Array.isArray(sl.fbPostedDates) ? sl.fbPostedDates : [];
            const nextDates = prevDates.includes(todayYmd)
              ? prevDates
              : [...prevDates, todayYmd];
            return {
              ...sl,
              fbPostedDates: nextDates,
              lastFbPostedDate: todayYmd,
              fbPostCount: Math.max((sl.fbPostCount || 0) + 1, nextDates.length),
            };
          }),
        };
      })
    );
    requestImmediateServerSave();
    showToast(
      uiLang === 'jp'
        ? `📢 FB投稿済として記録しました (${todayYmd})`
        : `📢 Đã ghi nhận đăng bài FB hôm nay (${todayYmd})`
    );
  };

  const openFbPostPreviewModal = (
    company: KyujinCompany,
    slot: KyujinSlot,
    initialLang?: 'vi' | 'jp' | 'en' | 'mm'
  ) => {
    const lang: 'vi' | 'jp' | 'en' | 'mm' = initialLang || (uiLang === 'jp' ? 'jp' : 'vi');
    setFbPostPreviewModal({
      company,
      slot,
      lang,
      text: buildFbJobRecruitPostCopy(company, slot, lang),
    });
  };

  const handleApplyQuickReplyToCandidate = (
    person: Candidate,
    isSchool: boolean,
    rawText: string
  ): boolean => {
    const trimmed = String(rawText || '').trim();
    if (!trimmed) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 候補者の返信テキストを貼り付けてください'
          : '⚠️ Vui lòng dán nội dung tin nhắn ứng viên trả lời'
      );
      return false;
    }
    const { updates, extractedFields, cleanedMemo, cleanedNegotiationLog } =
      parseCandidateReplyQuickPatch(trimmed, person);
    if (extractedFields.length === 0) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 氏名・生年月日・電話番号・希望エリア・入社時期を検出できませんでした'
          : '⚠️ Chưa nhận diện được Họ tên / Ngày sinh / SĐT / Khu vực / Thời điểm vào làm'
      );
      return false;
    }

    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const appendedLog = [
      cleanedNegotiationLog,
      `[${todayIso} 返信自動入力]\n${trimmed}`,
    ]
      .filter(Boolean)
      .join('\n\n');

    const updater = (list: Candidate[]) =>
      list.map((c) =>
        c.id === person.id
          ? {
              ...c,
              ...updates,
              memo: cleanedMemo,
              negotiationLog: appendedLog,
              lastContactDate: todayIso,
              updatedAt: nowIso,
            }
          : c
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);

    const labels: Record<string, string> = {
      name: uiLang === 'jp' ? '氏名(英大文字)' : 'Họ tên IN HOA',
      birthDate: uiLang === 'jp' ? '生年月日' : 'Ngày sinh',
      phone: uiLang === 'jp' ? '電話番号' : 'SĐT',
      desiredArea: uiLang === 'jp' ? '希望エリア' : 'Khu vực',
      startDate: uiLang === 'jp' ? '入社可能時期' : 'Ngày vào làm',
    };
    showToast(
      uiLang === 'jp'
        ? `✅ 自動反映完了: ${extractedFields.map((f) => labels[f]).join('・')}`
        : `✅ Đã tự điền: ${extractedFields.map((f) => labels[f]).join(', ')}`
    );
    return true;
  };

  const handleApplyQuickReplyToEditingPerson = (rawText: string) => {
    if (!editingPerson) return;
    const trimmed = String(rawText || '').trim();
    if (!trimmed) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 上の欄に候補者の返信テキストを貼り付けてください'
          : '⚠️ Vui lòng dán tin nhắn phản hồi vào ô phía dưới trước'
      );
      return;
    }
    const { updates, extractedFields, cleanedMemo, cleanedNegotiationLog } =
      parseCandidateReplyQuickPatch(trimmed, editingPerson.data);
    if (extractedFields.length === 0) {
      setCandidateExtractBanner({
        type: 'warning',
        text:
          uiLang === 'jp'
            ? '⚠️ 氏名・生年月日・電話番号・希望エリア・入社時期が見つかりませんでした。形式をご確認ください。'
            : '⚠️ Không tìm thấy Họ tên / Ngày sinh / SĐT / Khu vực / Thời điểm vào làm trong đoạn văn bản.',
      });
      return;
    }
    const todayIso = getJstTodayYmd();
    setEditingPerson({
      ...editingPerson,
      data: {
        ...editingPerson.data,
        ...updates,
        memo: cleanedMemo,
        negotiationLog: [
          cleanedNegotiationLog,
          `[${todayIso} 返信自動入力]\n${trimmed}`,
        ]
          .filter(Boolean)
          .join('\n\n'),
        lastContactDate: todayIso,
      },
    });
    const fieldNames = extractedFields
      .map((f) =>
        f === 'name'
          ? `氏名: ${updates.name}`
          : f === 'birthDate'
          ? `生年月日: ${updates.birthDate}`
          : f === 'phone'
          ? `電話: ${updates.phone}`
          : f === 'desiredArea'
          ? `エリア: ${updates.desiredArea}`
          : `入社時期: ${updates.startDate}`
      )
      .join(' / ');
    setCandidateExtractBanner({
      type: 'success',
      text: `⚡ ${fieldNames}`,
    });
    showToast(
      uiLang === 'jp'
        ? '✅ 返信テキストから自動入力しました（英字大文字変換＆未確認メモ削除済）'
        : '✅ Đã tự điền từ tin nhắn (In hoa tên không dấu & xóa ghi chú tạm)'
    );
  };

  const handleStatusTransitionRequest = (
    person: Candidate,
    isSchool: boolean,
    newStatus: string
  ) => {
    const candidateName = getCandidateDisplayName(person, uiLang);
    if (PROPOSED_NAITEI_STATUSES.includes(newStatus)) {
      setNaiteiPromptModal({
        personId: person.id,
        isSchool,
        candidateName,
        targetStatus: newStatus,
        naiteiCompany: person.naiteiCompany || getEffectiveProposedCompany(person) || '',
        naiteiAcceptedDate: person.naiteiAcceptedDate || getJstTodayYmd(),
        expectedJoinDate: person.expectedJoinDate || '',
        visaSubmissionDeadline: person.visaSubmissionDeadline || '',
      });
      return;
    }
    if (PROPOSED_JITAI_STATUSES.includes(newStatus) || PROPOSED_FAILED_STATUSES.includes(newStatus)) {
      const waitingDays = getProposedWaitingDays(person, getJstTodayYmd());
      const hasNoInterview =
        !String(person.interviewDate || '').trim() &&
        !['1次面接予定', '2次面接予定', '結果待ち'].includes(
          String(person.progressStatus || '').trim()
        );
      const autoReason =
        !String(person.declineReason || '').trim() &&
        waitingDays !== null &&
        waitingDays >= 7 &&
        hasNoInterview
          ? JITAI_LONG_INTERVIEW_DELAY_REASON
          : '';
      setJitaiPromptModal({
        personId: person.id,
        isSchool,
        candidateName,
        targetStatus: newStatus,
        reason: person.declineReason || autoReason,
        waitingDays,
        proposedCompany: getEffectiveProposedCompany(person),
      });
      return;
    }
    handleQuickStatusChange(person.id, isSchool, newStatus);
  };

  const handleConfirmNaiteiPrompt = () => {
    if (!naiteiPromptModal) return;
    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const {
      personId,
      isSchool,
      targetStatus,
      naiteiCompany,
      naiteiAcceptedDate,
      expectedJoinDate,
      visaSubmissionDeadline,
    } = naiteiPromptModal;
    const cleanComp = naiteiCompany.trim();
    const cleanAcceptedDate = naiteiAcceptedDate.trim() || todayIso;
    const noteLine = `[${todayIso} ${targetStatus}] ${cleanComp || '-'} · 内定応諾日: ${cleanAcceptedDate}${
      expectedJoinDate ? ` · 入社予定: ${expectedJoinDate}` : ''
    }${visaSubmissionDeadline ? ` · ビザ書類期限: ${visaSubmissionDeadline}` : ''}`;

    const updater = (list: Candidate[]) =>
      list.map((p) => {
        if (p.id !== personId) return p;
        return {
          ...p,
          progressStatus: targetStatus,
          naiteiCompany: cleanComp || p.naiteiCompany || p.proposedCompany || '',
          proposedCompany: p.proposedCompany || cleanComp,
          naiteiAcceptedDate: cleanAcceptedDate,
          expectedJoinDate: expectedJoinDate.trim(),
          visaSubmissionDeadline: visaSubmissionDeadline.trim(),
          lastContactDate: todayIso,
          updatedAt: nowIso,
          memo: p.memo ? `${noteLine}\n${p.memo}` : noteLine,
        };
      });
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    setNaiteiPromptModal(null);
    requestImmediateServerSave();
    showToast(t.toasts.statusUpdated(targetStatus));
  };

  const handleConfirmJitaiPrompt = () => {
    if (!jitaiPromptModal) return;
    const todayIso = new Date().toISOString().slice(0, 10);
    const nowIso = new Date().toISOString();
    const { personId, isSchool, targetStatus, reason } = jitaiPromptModal;
    const cleanReason = reason.trim();
    const noteLine = `[${todayIso} ${targetStatus}] ${
      cleanReason ? `辞退/不合格理由: ${cleanReason}` : targetStatus
    }`;

    const updater = (list: Candidate[]) =>
      list.map((p) => {
        if (p.id !== personId) return p;
        return {
          ...p,
          progressStatus: targetStatus,
          declineReason: cleanReason || p.declineReason || targetStatus,
          lastContactDate: todayIso,
          updatedAt: nowIso,
          memo: p.memo ? `${noteLine}\n${p.memo}` : noteLine,
        };
      });
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    setJitaiPromptModal(null);
    requestImmediateServerSave();
    showToast(t.toasts.statusUpdated(targetStatus));
  };

  const handleSaveKyujinConditions = () => {
    if (!kyujinConditionModal) return;
    const {
      companyId,
      slotId,
      excludedNationalitiesText,
      excludedGenders,
      requiresInJapan,
      requiresTokutei,
      extraRequiredText,
      extraNgText,
    } = kyujinConditionModal;
    const nats = excludedNationalitiesText
      .split(/[,、・\s]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const reqs = extraRequiredText
      .split(/[,、\n]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const ngs = extraNgText
      .split(/[,、\n]+/)
      .map((s) => s.trim())
      .filter(Boolean);

    setKyujins((prev) =>
      prev.map((comp) => {
        if (comp.id !== companyId) return comp;
        const updatedSlots = (comp.areaBreakdown || []).map((sl) => {
          if (sl.slotId !== slotId) return sl;
          const merged = extractNormalizedKyujinConditions({
            text: `${sl.jobDescription || ''} ${sl.experienceDetail || ''}`,
            minJlpt: sl.minJlpt,
            employmentType: sl.employmentType || comp.employmentType,
            existingExcludedNationalities: nats,
            existingExcludedGenders: excludedGenders,
            existingRequiresInJapan: requiresInJapan,
            existingRequiresTokutei: requiresTokutei,
            existingRequiredConditions: reqs,
            existingNgConditions: ngs,
          });
          return {
            ...sl,
            excludedNationalities: merged.excludedNationalities,
            excludedGenders: merged.excludedGenders,
            requiresInJapan: merged.requiresInJapan,
            requiresTokutei: merged.requiresTokutei,
            requiredConditions: merged.requiredConditions,
            ngConditions: merged.ngConditions,
          };
        });
        return normalizeKyujinItem({
          ...comp,
          excludedNationalities: undefined,
          excludedGenders: undefined,
          requiresInJapan: undefined,
          requiresTokutei: undefined,
          requiredConditions: undefined,
          ngConditions: undefined,
          areaBreakdown: updatedSlots,
        });
      })
    );
    setKyujinConditionModal(null);
    requestImmediateServerSave();
    showToast(
      uiLang === 'jp'
        ? '✅ 求人の必須条件・NG条件を更新しました'
        : '✅ Đã cập nhật điều kiện bắt buộc & điều kiện NG cho đơn tuyển dụng'
    );
  };

  const upsertProposalHistoryList = (
    prevHist: Candidate['proposalHistory'],
    entry: NonNullable<Candidate['proposalHistory']>[number]
  ) => {
    const list = Array.isArray(prevHist) ? [...prevHist] : [];
    const entryCode = String(entry.jobCode || '').replace(/^#+/, '').trim();
    const entryAction = entry.actionType || 'sent';
    const filtered = list.filter((h) => {
      const hCode = String(h.jobCode || '').replace(/^#+/, '').trim();
      const hAction = h.actionType || 'sent';
      if (hAction !== entryAction) return true;
      const sameSlot = Boolean(entry.slotId && h.slotId && h.slotId === entry.slotId);
      const sameCompCode =
        h.companyName === entry.companyName &&
        (!hCode || !entryCode || hCode === entryCode);
      return !(sameSlot || sameCompCode);
    });
    return [...filtered, entry];
  };

  const recordCandidateJobHistory = (
    personId: string,
    isSchool: boolean,
    company: KyujinCompany,
    slot: KyujinSlot,
    actionType: 'sent' | 'proposed' = 'sent'
  ) => {
    const todayIso = getJstTodayYmd();
    const entry = {
      companyName: company.companyName,
      jobCode: slot.jobCode,
      slotId: slot.slotId,
      industry: slot.industry || company.industry || '',
      area: formatPublicArea(slot.area || '') || slot.area || '',
      actionType,
      date: todayIso,
    };
    const nowIso = new Date().toISOString();
    const updater = (list: Candidate[]) =>
      list.map((c) => {
        if (c.id !== personId) return c;
        return {
          ...c,
          proposalHistory: upsertProposalHistoryList(c.proposalHistory, entry),
          proposalDate: c.proposalDate || todayIso,
          lastContactDate: todayIso,
          updatedAt: nowIso,
        };
      });
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
  };

  const handleProposeCompanyToCandidate = (
    person: Candidate,
    isSchool: boolean,
    companyName: string,
    slot?: KyujinSlot
  ) => {
    const todayIso = getJstTodayYmd();
    const nowIso = new Date().toISOString();
    const matchedComp = kyujins.find(
      (k) =>
        normalizeKyujinCompanyName(k.companyName).toLowerCase() ===
        normalizeKyujinCompanyName(companyName).toLowerCase()
    );
    const resolvedSlot = slot || matchedComp?.areaBreakdown?.[0];
    const codeTag = resolvedSlot?.jobCode
      ? ` (#${String(resolvedSlot.jobCode).replace(/^#+/, '')})`
      : '';
    const historyEntry = {
      companyName,
      jobCode: resolvedSlot?.jobCode,
      slotId: resolvedSlot?.slotId,
      industry: resolvedSlot?.industry || matchedComp?.industry || '',
      area: formatPublicArea(resolvedSlot?.area || '') || resolvedSlot?.area || '',
      actionType: 'proposed' as const,
      date: todayIso,
    };
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === person.id
          ? {
              ...p,
              proposedCompany: companyName,
              progressStatus: '企業提案中',
              proposalDate: p.proposalDate || todayIso,
              lastContactDate: todayIso,
              updatedAt: nowIso,
              proposalHistory: upsertProposalHistoryList(p.proposalHistory, historyEntry),
              memo: `${p.memo ? p.memo + '\n' : ''}[${todayIso}] ${companyName}${codeTag} へ提案`,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    showToast(t.toasts.proposedSet(getCandidateDisplayName(person, uiLang), companyName));
  };

  const handleQuickUpdateProposalDate = (
    personId: string,
    isSchool: boolean,
    nextProposalDate: string
  ) => {
    const nowIso = new Date().toISOString();
    const updater = (list: Candidate[]) =>
      list.map((p) =>
        p.id === personId
          ? {
              ...p,
              proposalDate: nextProposalDate.trim(),
              updatedAt: nowIso,
            }
          : p
      );
    if (isSchool) setSchoolStudents(updater);
    else setCandidates(updater);
    showToast(
      uiLang === 'jp'
        ? `✅ 提案日を ${nextProposalDate || '未設定'} に更新しました`
        : `✅ Đã cập nhật ngày đề xuất thành ${nextProposalDate || 'trống'}`
    );
  };

  const handleCopyAnonInviteForCandidate = async (
    person: Candidate,
    isSchool: boolean,
    company: KyujinCompany,
    slot: KyujinSlot,
    score: number
  ) => {
    const inviteText = buildCandidateAnonJobInviteMessage(person, company, slot, uiLang);
    const ok = await copyTextSafely(inviteText);
    if (ok) {
      recordCandidateJobHistory(person.id, isSchool, company, slot, 'sent');
    }
    showToast(ok ? t.toasts.copiedInvite(score) : t.toasts.copyFailed);
  };

  const mergeExtractedCandidateData = (
    base: Candidate,
    extracted: Partial<Candidate> & { memoLine?: string; fbUrl?: string },
    rawSourceText?: string
  ): Candidate => {
    const mergedExp = extracted.japanExperience
      ? base.japanExperience && !base.japanExperience.includes(extracted.japanExperience)
        ? `${base.japanExperience} / ${extracted.japanExperience}`
        : extracted.japanExperience
      : base.japanExperience;
    const mergedExam = extracted.passedExam
      ? base.passedExam && !base.passedExam.includes(extracted.passedExam)
        ? `${base.passedExam} / ${extracted.passedExam}`
        : extracted.passedExam
      : base.passedExam;
    const todayIso = getJstTodayYmd();
    const rawTrimmed = String(rawSourceText || '').trim();
    const rawArchive = rawTrimmed
      ? `[${todayIso} ${uiLang === 'jp' ? '原文メモ' : 'Nguyên văn đoạn chat'}]\n${rawTrimmed}`
      : '';

    // Guarantee 100% verbatim preservation in negotiationLog and concise summary in memo
    let incomingLog = String(extracted.negotiationLog || '').trim();
    if (rawTrimmed) {
      if (!incomingLog) {
        incomingLog = rawArchive;
      } else if (!incomingLog.includes(rawTrimmed)) {
        incomingLog = `${incomingLog}\n\n${rawArchive}`;
      }
    }

    const incomingMemo = String(extracted.memoLine || rawArchive || incomingLog || '').trim();

    const shouldReplaceName =
      Boolean(extracted.name) &&
      (!base.name || base.name === 'NEW CANDIDATE' || base.name === base.fbName);
    const extractedJlpt = String(extracted.jlpt || '').trim();
    const resolvedJlpt =
      extractedJlpt && extractedJlpt !== '要確認'
        ? extractedJlpt
        : base.jlpt || extractedJlpt || '要確認';
    const normalizedExtractedNat = normalizeCandidateNationality(extracted.nationality);

    const cleanIncomingFb = !isInvalidDisplayName(extracted.fbName) ? extracted.fbName : '';
    const cleanBaseFb = !isInvalidDisplayName(base.fbName) ? base.fbName : '';

    return {
      ...base,
      channel: extracted.channel || base.channel,
      name: shouldReplaceName ? extracted.name! : base.name,
      fbName: cleanIncomingFb || cleanBaseFb,
      fbProfileUrl: extracted.fbProfileUrl || extracted.fbUrl || base.fbProfileUrl,
      nationality: normalizedExtractedNat || base.nationality,
      gender: extracted.gender || base.gender,
      birthDate: extracted.birthDate || base.birthDate,
      age: extracted.age || base.age,
      email: extracted.email || base.email,
      address: extracted.address || base.address,
      jlpt: resolvedJlpt,
      phone: extracted.phone || base.phone,
      visaStatus: extracted.visaStatus || base.visaStatus,
      visaExpiry: extracted.visaExpiry || base.visaExpiry,
      desiredIndustry: extracted.desiredIndustry || base.desiredIndustry,
      desiredArea: extracted.desiredArea || base.desiredArea,
      passedExam: mergedExam,
      japanExperience: mergedExp,
      conversionGoal: extracted.conversionGoal || base.conversionGoal,
      salaryExpectation: extracted.salaryExpectation || base.salaryExpectation,
      startDate: extracted.startDate || base.startDate,
      graduationDate: extracted.graduationDate || base.graduationDate,
      mendanDate: extracted.mendanDate || base.mendanDate,
      interviewDate: extracted.interviewDate || base.interviewDate,
      progressStatus: extracted.progressStatus || base.progressStatus,
      proposedCompany: extracted.proposedCompany || base.proposedCompany,
      lastContactDate: extracted.lastContactDate || base.lastContactDate || todayIso,
      updatedAt: new Date().toISOString(),
      negotiationLog: incomingLog
        ? base.negotiationLog && !base.negotiationLog.includes(incomingLog)
          ? `${base.negotiationLog}\n\n${incomingLog}`
          : base.negotiationLog || incomingLog
        : base.negotiationLog,
      memo: incomingMemo
        ? base.memo && (!rawTrimmed || !base.memo.includes(rawTrimmed))
          ? `${base.memo}\n\n${incomingMemo}`
          : base.memo || incomingMemo
        : base.memo,
    };
  };

  const countParsedCandidateFields = (parsed: Partial<Candidate>) => {
    const keys: Array<keyof Candidate> = [
      'name',
      'fbName',
      'nationality',
      'jlpt',
      'desiredIndustry',
      'desiredArea',
      'visaStatus',
      'visaExpiry',
      'phone',
      'email',
      'birthDate',
      'passedExam',
      'japanExperience',
      'salaryExpectation',
      'startDate',
    ];
    return keys.filter((k) => {
      const v = parsed[k];
      return typeof v === 'string' && v.trim() !== '' && v.trim() !== '要確認';
    }).length;
  };

  const runCandidateExtraction = async (options?: {
    imagePayload?: {
      mimeType: string;
      base64Data: string;
      dataUrl: string;
      fileName: string;
    } | null;
    rawTextOverride?: string;
    skipAiIfLocalStructured?: boolean;
  }) => {
    if (!editingPerson) return;
    const activeImage =
      options?.imagePayload !== undefined ? options.imagePayload : currentImageBase64;
    const activeText = (
      options?.rawTextOverride !== undefined ? options.rawTextOverride : editChatSnippet
    ).trim();

    if (!activeImage && !activeText) {
      const warnMsg =
        uiLang === 'jp'
          ? '⚠️ 先にチャット内容やファイル・スクリーンショットを入力してください'
          : '⚠️ Vui lòng dán đoạn chat, tải file hoặc ảnh chụp màn hình trước';
      setCandidateExtractBanner({ type: 'warning', text: warnMsg });
      showToast(warnMsg);
      return;
    }

    setIsExtractingCandidateAi(true);
    setCandidateExtractBanner({
      type: 'loading',
      text: activeImage
        ? uiLang === 'jp'
          ? '⏳ AI Visionで画像からデータを抽出中...'
          : '⏳ AI Vision đang đọc ảnh và bóc tách dữ liệu...'
        : uiLang === 'jp'
          ? '⏳ テキスト・会話内容を解析中...'
          : '⏳ Đang phân tích & bóc tách nội dung...',
    });

    let usedAi = false;
    let usedOcrFallback = false;
    let lastAiErr: unknown = null;

    try {
      let aiExtracted: (Partial<Candidate> & { memoLine?: string; fbUrl?: string }) | null = null;
      const preLocalParsed = activeText ? parseChatIntoUpdates(activeText, uiLang) : {};
      const shouldUseLocalOnly =
        !activeImage &&
        Boolean(activeText) &&
        (options?.skipAiIfLocalStructured ||
          activeText.includes('【シート:') ||
          countParsedCandidateFields(preLocalParsed) >= 5);

      if (!shouldUseLocalOnly) {
        const parts: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }> =
          [];
        if (activeImage) {
          parts.push({
            inlineData: {
              mimeType: activeImage.mimeType,
              data: activeImage.base64Data,
            },
          });
        }
        if (activeText) {
          parts.push({ text: activeText });
        }

        try {
          const token = await getFirebaseIdToken();
          const aiData = await extractCandidateViaServer(
            {
              text: activeText || undefined,
              parts: parts.length > 0 ? parts : undefined,
            },
            token
          );
          if (aiData && Object.keys(aiData).length > 0) {
            aiExtracted = aiData;
            usedAi = true;
          }
        } catch (aiErr) {
          lastAiErr = aiErr;
        }
      }

      let combinedRawSource = activeText;
      if (!usedAi && activeImage) {
        usedOcrFallback = true;
        try {
          const ocrText = await recognizeCandidateImageWithTesseract(
            activeImage.dataUrl,
            (progressText) => {
              setCandidateExtractBanner({
                type: 'loading',
                text: `⏳ ${progressText}`,
              });
            }
          );
          if (ocrText) {
            combinedRawSource = [activeText, ocrText].filter(Boolean).join('\n\n');
          }
        } catch (ocrErr) {
          const friendlyMsg = formatFriendlyAiError(lastAiErr || ocrErr, uiLang);
          if (!activeText) {
            setCandidateExtractBanner({
              type: 'warning',
              text: `⚠️ ${friendlyMsg}`,
            });
            showToast(`⚠️ ${friendlyMsg}`);
            return;
          }
        }
      }

      const fallbackSource =
        combinedRawSource || aiExtracted?.negotiationLog || aiExtracted?.memo || '';
      const fallback = parseChatIntoUpdates(fallbackSource, uiLang);
      const verbatimRaw =
        combinedRawSource || aiExtracted?.negotiationLog || aiExtracted?.memo || '';

      const mergedExtract: Partial<Candidate> & { memoLine?: string; fbUrl?: string } = {
        ...fallback,
        ...(aiExtracted || {}),
        // Preserve Vision AI's Messenger vs ID-card distinction (do not invent fullName from chat if Vision AI left it empty)
        name: usedAi && activeImage ? aiExtracted?.name || '' : aiExtracted?.name || fallback.name || '',
        fbName: aiExtracted?.fbName || fallback.fbName || '',
        fbProfileUrl: aiExtracted?.fbProfileUrl || fallback.fbProfileUrl || '',
        visaStatus: aiExtracted?.visaStatus || fallback.visaStatus || '',
        visaExpiry: aiExtracted?.visaExpiry || fallback.visaExpiry || '',
        jlpt:
          usedAi && activeImage
            ? aiExtracted?.jlpt || '要確認'
            : aiExtracted?.jlpt || fallback.jlpt || '要確認',
        desiredIndustry: aiExtracted?.desiredIndustry || fallback.desiredIndustry || '',
        desiredArea: aiExtracted?.desiredArea || fallback.desiredArea || '',
        passedExam: aiExtracted?.passedExam || fallback.passedExam || '',
        japanExperience: aiExtracted?.japanExperience || fallback.japanExperience || '',
        conversionGoal: aiExtracted?.conversionGoal || fallback.conversionGoal || '',
        salaryExpectation: aiExtracted?.salaryExpectation || fallback.salaryExpectation || '',
        startDate: aiExtracted?.startDate || fallback.startDate || '',
        graduationDate: aiExtracted?.graduationDate || fallback.graduationDate || '',
        phone: aiExtracted?.phone || fallback.phone || '',
        email: aiExtracted?.email || fallback.email || '',
        birthDate: aiExtracted?.birthDate || fallback.birthDate || '',
        age: aiExtracted?.age || fallback.age || '',
        nationality: aiExtracted?.nationality || fallback.nationality || '',
        proposedCompany: aiExtracted?.proposedCompany || fallback.proposedCompany || '',
        mendanDate: aiExtracted?.mendanDate || fallback.mendanDate || '',
        interviewDate: aiExtracted?.interviewDate || fallback.interviewDate || '',
        progressStatus: aiExtracted?.progressStatus || fallback.progressStatus || '',
        negotiationLog: aiExtracted?.negotiationLog || fallback.negotiationLog || verbatimRaw,
        memoLine: fallback.memoLine,
      };

      setEditingPerson((prev) =>
        prev
          ? {
              ...prev,
              data: mergeExtractedCandidateData(prev.data, mergedExtract, verbatimRaw),
            }
          : prev
      );

      if (activeText) {
        setEditChatSnippet('');
      }

      const aiWarningPrefix = lastAiErr ? `${formatFriendlyAiError(lastAiErr, uiLang)} ` : '';
      const successText = activeImage
        ? usedOcrFallback
          ? uiLang === 'jp'
            ? `✅ ${aiWarningPrefix}OCRで画像からテキストを抽出しました！`
            : `✅ ${aiWarningPrefix}Đã bóc tách thành công từ ảnh chụp (OCR)!`
          : uiLang === 'jp'
            ? '✅ 画像からデータを抽出しました！'
            : '✅ Đã bóc tách thành công từ ảnh chụp!'
        : usedAi
          ? uiLang === 'jp'
            ? '✅ AI自動抽出＆原文を100%保存しました！'
            : '✅ AI đã bóc tách & bảo toàn 100% nguyên văn vào hồ sơ!'
          : shouldUseLocalOnly
            ? uiLang === 'jp'
              ? '✅ ローカル解析で即時抽出し、原文を保存しました（AI回数消費なし）！'
              : '✅ Đã bóc tách trực tiếp trên trình duyệt (không tốn lượt AI) & lưu nguyên văn!'
            : uiLang === 'jp'
              ? `✅ ${aiWarningPrefix}ローカル解析で抽出し、原文を100%保存しました！`
              : `✅ ${aiWarningPrefix}Đã bóc tách bằng bộ lọc cục bộ & lưu 100% nguyên văn!`;

      setCandidateExtractBanner({ type: lastAiErr ? 'warning' : 'success', text: successText });
      showToast(successText);
    } finally {
      setIsExtractingCandidateAi(false);
    }
  };

  const handleApplyChatToEditingPerson = async () => {
    await runCandidateExtraction();
  };

  const handleExtractCandidateDocumentFile = async (
    file: File,
    target: 'edit' | 'fbChat'
  ) => {
    try {
      if (target === 'edit') {
        setCandidateExtractBanner({
          type: 'loading',
          text:
            uiLang === 'jp'
              ? `⏳ 「${file.name}」をブラウザで直接読み取っています...`
              : `⏳ Đang đọc trực tiếp "${file.name}" trên trình duyệt...`,
        });
      }
      const doc = await extractPlainTextFromLocalDocumentFile(file);
      if (!doc.text.trim()) {
        const emptyMsg =
          uiLang === 'jp'
            ? `⚠️ 「${file.name}」からテキストを読み取れませんでした`
            : `⚠️ Không tìm thấy nội dung văn bản trong "${file.name}"`;
        if (target === 'edit') {
          setCandidateExtractBanner({ type: 'warning', text: emptyMsg });
        }
        showToast(emptyMsg);
        return;
      }

      if (target === 'edit') {
        await runCandidateExtraction({
          imagePayload: null,
          rawTextOverride: doc.text,
          skipAiIfLocalStructured: true,
        });
      } else {
        setFbChatRawText((prev) => (prev.trim() ? `${prev.trim()}\n\n${doc.text}` : doc.text));
        showToast(
          uiLang === 'jp'
            ? `✅ 「${file.name}」を読み込みました（API回数消費なし）。下のボタンで登録できます。`
            : `✅ Đã đọc trực tiếp "${file.name}" trên trình duyệt (không tốn lượt AI)!`
        );
      }
    } catch (err) {
      const friendly = formatFriendlyAiError(err, uiLang);
      if (target === 'edit') {
        setCandidateExtractBanner({ type: 'warning', text: `⚠️ ${friendly}` });
      }
      showToast(`⚠️ ${friendly}`);
    }
  };

  const handleExtractCandidateScreenshot = async (
    file: File,
    target: 'edit' | 'fbChat'
  ) => {
    if (!file.type.startsWith('image/')) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 有効な画像ファイルを選択してください'
          : '⚠️ Vui lòng chọn hoặc dán ảnh chụp màn hình hợp lệ'
      );
      return;
    }

    if (target === 'edit') {
      try {
        setCandidateExtractBanner({
          type: 'loading',
          text:
            uiLang === 'jp'
              ? '⏳ 画像を最適化して解析準備中...'
              : '⏳ Đang nén và chuẩn bị ảnh chụp...',
        });
        const compressed = await compressImageFileToBase64(file, 1600, 0.82);
        const imagePayload = {
          ...compressed,
          fileName: file.name || `screenshot_${Date.now()}.jpg`,
        };
        setCurrentImageBase64(imagePayload);
        await runCandidateExtraction({ imagePayload });
      } catch (err) {
        const msg = formatFriendlyAiError(err, uiLang);
        setCandidateExtractBanner({ type: 'warning', text: `⚠️ ${msg}` });
        showToast(`⚠️ ${msg}`);
      }
      return;
    }

    setIsExtractingFbChatAi(true);
    let lastAiErr: unknown = null;
    try {
      const compressed = await compressImageFileToBase64(file, 1600, 0.82);
      let extracted: Partial<Candidate> | null = null;
      let ocrFallbackText = '';

      try {
        const token = await getFirebaseIdToken();
        const aiRes = await extractCandidateViaServer(
          {
            parts: [
              {
                inlineData: {
                  mimeType: compressed.mimeType,
                  data: compressed.base64Data,
                },
              },
            ],
          },
          token
        );
        if (aiRes && Object.keys(aiRes).length > 0) {
          extracted = aiRes;
        }
      } catch (aiErr) {
        lastAiErr = aiErr;
      }

      if (!extracted) {
        ocrFallbackText = await recognizeCandidateImageWithTesseract(compressed.dataUrl);
        extracted = parseChatIntoUpdates(ocrFallbackText, uiLang);
      }

      const formattedSummary =
        uiLang === 'jp'
          ? [
              extracted.name ? `氏名: ${extracted.name}` : '',
              extracted.fbName ? `FB名: ${extracted.fbName}` : '',
              extracted.fbProfileUrl ? `FB URL: ${extracted.fbProfileUrl}` : '',
              extracted.nationality ? `国籍: ${extracted.nationality}` : '',
              extracted.visaStatus ? `在留資格: ${extracted.visaStatus}` : '',
              extracted.visaExpiry ? `在留期限: ${extracted.visaExpiry}` : '',
              extracted.jlpt ? `JLPT: ${extracted.jlpt}` : '',
              extracted.desiredIndustry ? `希望職種: ${extracted.desiredIndustry}` : '',
              extracted.desiredArea ? `希望エリア: ${extracted.desiredArea}` : '',
              extracted.startDate ? `入社希望時期: ${extracted.startDate}` : '',
              extracted.japanExperience ? `経験: ${extracted.japanExperience}` : '',
              extracted.passedExam ? `資格・試験: ${extracted.passedExam}` : '',
              extracted.phone ? `電話番号: ${extracted.phone}` : '',
              extracted.email ? `Email: ${extracted.email}` : '',
              extracted.mendanDate ? `面談予定: ${extracted.mendanDate}` : '',
              extracted.interviewDate ? `企業面接予定: ${extracted.interviewDate}` : '',
              extracted.conversionGoal ? `希望条件: ${extracted.conversionGoal}` : '',
              extracted.salaryExpectation ? `希望給与: ${extracted.salaryExpectation}` : '',
              extracted.negotiationLog || extracted.memo || ocrFallbackText || '',
            ]
              .filter(Boolean)
              .join('\n')
          : [
              extracted.name ? `Họ tên khai sinh: ${extracted.name}` : '',
              extracted.fbName ? `FB: ${extracted.fbName}` : '',
              extracted.fbProfileUrl ? `Link FB: ${extracted.fbProfileUrl}` : '',
              extracted.nationality ? `Quốc tịch: ${extracted.nationality}` : '',
              extracted.visaStatus ? `Visa: ${extracted.visaStatus}` : '',
              extracted.visaExpiry ? `Hạn thẻ: ${extracted.visaExpiry}` : '',
              extracted.jlpt ? `JLPT: ${extracted.jlpt}` : '',
              extracted.desiredIndustry ? `Ngành: ${extracted.desiredIndustry}` : '',
              extracted.desiredArea ? `Khu vực: ${extracted.desiredArea}` : '',
              extracted.startDate ? `Nhập công ty: ${extracted.startDate}` : '',
              extracted.japanExperience ? `Kinh nghiệm: ${extracted.japanExperience}` : '',
              extracted.passedExam ? `Chứng chỉ: ${extracted.passedExam}` : '',
              extracted.phone ? `SĐT: ${extracted.phone}` : '',
              extracted.email ? `Email: ${extracted.email}` : '',
              extracted.mendanDate ? `Mendan: ${extracted.mendanDate}` : '',
              extracted.interviewDate ? `Phỏng vấn cty: ${extracted.interviewDate}` : '',
              extracted.conversionGoal ? `Mục tiêu: ${extracted.conversionGoal}` : '',
              extracted.salaryExpectation ? `Lương kỳ vọng: ${extracted.salaryExpectation}` : '',
              extracted.negotiationLog || extracted.memo || ocrFallbackText || '',
            ]
              .filter(Boolean)
              .join('\n');

      setFbChatRawText((prev) =>
        prev.trim() ? `${prev.trim()}\n\n${formattedSummary}` : formattedSummary
      );
      showToast(
        lastAiErr
          ? `✅ ${formatFriendlyAiError(lastAiErr, uiLang)} (OCR)`
          : uiLang === 'jp'
            ? '✅ 画像からテキストを抽出しました！'
            : '✅ Đã bóc tách thành công từ ảnh chụp!'
      );
    } catch (err) {
      const msg = formatFriendlyAiError(lastAiErr || err, uiLang);
      showToast(`⚠️ ${msg}`);
    } finally {
      setIsExtractingFbChatAi(false);
    }
  };

  const handleSubmitFbChatModal = async () => {
    const raw = fbChatRawText.trim();
    if (!raw) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 先にチャット内容やファイル・画像を入力してください'
          : '⚠️ Vui lòng dán nội dung chat, tải file hoặc ảnh chụp trước'
      );
      return;
    }
    setIsExtractingFbChatAi(true);
    let usedAi = false;
    let lastAiErr: unknown = null;
    try {
      const fallback = parseChatIntoUpdates(raw, uiLang);
      const shouldUseLocalOnly =
        raw.includes('【シート:') || countParsedCandidateFields(fallback) >= 5;

      let aiExtracted: Partial<Candidate> | null = null;
      if (!shouldUseLocalOnly) {
        try {
          const token = await getFirebaseIdToken();
          const aiRes = await extractCandidateViaServer({ text: raw }, token);
          if (aiRes && Object.keys(aiRes).length > 0) {
            aiExtracted = aiRes;
            usedAi = true;
          }
        } catch (aiErr) {
          lastAiErr = aiErr;
        }
      }

      const extracted: Partial<Candidate> & { memoLine?: string } = {
        ...fallback,
        ...(aiExtracted || {}),
        name: aiExtracted?.name || fallback.name || '',
        fbName: aiExtracted?.fbName || fallback.fbName || '',
        fbProfileUrl: aiExtracted?.fbProfileUrl || fallback.fbProfileUrl || '',
        visaStatus: aiExtracted?.visaStatus || fallback.visaStatus || '',
        visaExpiry: aiExtracted?.visaExpiry || fallback.visaExpiry || '',
        jlpt: aiExtracted?.jlpt || fallback.jlpt || '',
        desiredIndustry: aiExtracted?.desiredIndustry || fallback.desiredIndustry || '',
        desiredArea: aiExtracted?.desiredArea || fallback.desiredArea || '',
        passedExam: aiExtracted?.passedExam || fallback.passedExam || '',
        japanExperience: aiExtracted?.japanExperience || fallback.japanExperience || '',
        conversionGoal: aiExtracted?.conversionGoal || fallback.conversionGoal || '',
        salaryExpectation: aiExtracted?.salaryExpectation || fallback.salaryExpectation || '',
        startDate: aiExtracted?.startDate || fallback.startDate || '',
        graduationDate: aiExtracted?.graduationDate || fallback.graduationDate || '',
        phone: aiExtracted?.phone || fallback.phone || '',
        email: aiExtracted?.email || fallback.email || '',
        birthDate: aiExtracted?.birthDate || fallback.birthDate || '',
        age: aiExtracted?.age || fallback.age || '',
        nationality: aiExtracted?.nationality || fallback.nationality || '',
        gender: aiExtracted?.gender || fallback.gender || '',
        address: aiExtracted?.address || fallback.address || '',
        proposedCompany: aiExtracted?.proposedCompany || fallback.proposedCompany || '',
        mendanDate: aiExtracted?.mendanDate || fallback.mendanDate || '',
        interviewDate: aiExtracted?.interviewDate || fallback.interviewDate || '',
        progressStatus: aiExtracted?.progressStatus || fallback.progressStatus || '',
        negotiationLog: aiExtracted?.negotiationLog || fallback.negotiationLog,
        memoLine: fallback.memoLine,
      };

      if (fbChatMode === 'update' && fbChatTargetId) {
        const existingTarget = allPeopleCombined.find((p) => p.id === fbChatTargetId);
        if (!existingTarget) {
          showToast('⚠️ Không tìm thấy ứng viên cần cập nhật');
          return;
        }
        const prevStatus = String(existingTarget.progressStatus || '').trim();
        const wasClosedOrFailed = [
          ...PROPOSED_JITAI_STATUSES,
          ...PROPOSED_FAILED_STATUSES,
        ].includes(prevStatus);
        const mergedTarget = mergeExtractedCandidateData(
          { ...existingTarget, channel: fbChatChannel || existingTarget.channel },
          extracted,
          raw
        );
        const targetIsSchool = mergedTarget.channel === 'school';
        if (targetIsSchool) {
          setCandidates((prev) => prev.filter((p) => p.id !== fbChatTargetId));
          setSchoolStudents((prev) => {
            const exists = prev.some((p) => p.id === fbChatTargetId);
            return exists
              ? prev.map((p) => (p.id === fbChatTargetId ? { ...mergedTarget, _isSchool: true } : p))
              : [{ ...mergedTarget, _isSchool: true }, ...prev];
          });
        } else {
          setSchoolStudents((prev) => prev.filter((p) => p.id !== fbChatTargetId));
          setCandidates((prev) => {
            const exists = prev.some((p) => p.id === fbChatTargetId);
            return exists
              ? prev.map((p) => (p.id === fbChatTargetId ? { ...mergedTarget, _isSchool: false } : p))
              : [{ ...mergedTarget, _isSchool: false }, ...prev];
          });
        }
        setFbChatModalOpen(false);
        setFbChatRawText('');
        showToast(
          usedAi
            ? '🔄 AI đã cập nhật & bảo toàn 100% nguyên văn đoạn chat!'
            : lastAiErr
              ? `🔄 ${formatFriendlyAiError(lastAiErr, uiLang)} — Đã cập nhật hồ sơ bằng bộ đọc cục bộ!`
              : '🔄 Đã cập nhật bằng bộ lọc cục bộ & bảo toàn 100% nguyên văn!'
        );
        if (wasClosedOrFailed && mergedTarget.progressStatus === prevStatus) {
          const dispName = getCandidateDisplayName(mergedTarget, uiLang);
          setConfirmDialog({
            title:
              uiLang === 'jp'
                ? 'ステータスを「ヒアリング中」へ戻しますか？'
                : 'Khôi phục trạng thái về「ヒアリング中」?',
            message:
              uiLang === 'jp'
                ? `${dispName} さんは現在「${prevStatus}」ですが、新しいチャット内容が追加されました。再対応として「ヒアリング中」に戻しますか？`
                : `${dispName} hiện đang ở trạng thái "${prevStatus}" và vừa có cập nhật chat mới. Chuyển lại sang「ヒアリング中」để tư vấn tiếp?`,
            confirmLabel: uiLang === 'jp' ? 'ヒアリング中に戻す' : 'Chuyển về ヒアリング中',
            cancelLabel: uiLang === 'jp' ? '今のまま維持' : 'Giữ nguyên',
            tone: 'accent',
            onConfirm: () => {
              const nowIso = new Date().toISOString();
              const applyReopen = (list: Candidate[]) =>
                list.map((c) =>
                  c.id === mergedTarget.id
                    ? { ...c, progressStatus: 'ヒアリング中', updatedAt: nowIso }
                    : c
                );
              if (targetIsSchool) setSchoolStudents(applyReopen);
              else setCandidates(applyReopen);
              setConfirmDialog(null);
              showToast(t.toasts.statusUpdated('ヒアリング中'));
            },
          });
        }
        return;
      }

      const todayIso = getJstTodayYmd();
      const validFbName = !isInvalidDisplayName(extracted.fbName) ? extracted.fbName || '' : '';
      const validLegalName = !isInvalidDisplayName(extracted.name) ? extracted.name || '' : '';
      const missingNamePrefix =
        !validLegalName && validFbName
          ? uiLang === 'jp'
            ? `[本名未登録（FB表示名：${validFbName}）]\n`
            : `[Chưa có họ tên khai sinh — tạm hiển thị theo tên FB: ${validFbName}]\n`
          : '';
      const rawArchive = `[${todayIso} ${uiLang === 'jp' ? '原文メモ' : 'Nguyên văn đoạn chat'}]\n${missingNamePrefix}${raw}`;
      const fullNegLog =
        extracted.negotiationLog && !extracted.negotiationLog.includes(raw)
          ? `${extracted.negotiationLog}\n\n${rawArchive}`
          : extracted.negotiationLog || rawArchive;

      const newPerson: Candidate = {
        id: `cand_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        name:
          validLegalName ||
          validFbName ||
          (uiLang === 'jp' ? 'FB相談者（氏名未確認）' : 'Ứng viên FB (chưa rõ tên)'),
        fbName: validFbName,
        fbProfileUrl: extracted.fbProfileUrl || '',
        channel: fbChatChannel,
        nationality: normalizeCandidateNationality(extracted.nationality) || '国籍不明',
        gender: extracted.gender || '',
        age: extracted.age || '',
        birthDate: extracted.birthDate || '',
        jlpt: extracted.jlpt || '要確認',
        desiredIndustry: extracted.desiredIndustry || '',
        desiredArea: extracted.desiredArea || '',
        visaStatus: extracted.visaStatus || '',
        visaExpiry: extracted.visaExpiry || '',
        passedExam: extracted.passedExam || '',
        japanExperience: extracted.japanExperience || '',
        conversionGoal: extracted.conversionGoal || '',
        salaryExpectation: extracted.salaryExpectation || '',
        startDate: extracted.startDate || '',
        graduationDate: extracted.graduationDate || '',
        phone: extracted.phone || '',
        email: extracted.email || '',
        address: extracted.address || '',
        progressStatus: extracted.progressStatus || '新規相談',
        proposedCompany: extracted.proposedCompany || '',
        mendanDate: extracted.mendanDate || '',
        interviewDate: extracted.interviewDate || '',
        lastContactDate: extracted.lastContactDate || todayIso,
        updatedAt: new Date().toISOString(),
        negotiationLog: fullNegLog,
        memo: String(extracted.memoLine || rawArchive || '').trim(),
      };

      if (fbChatChannel === 'school') {
        const nextStudents = [newPerson, ...schoolStudents.filter((s) => s.id !== newPerson.id)];
        setSchoolStudents(nextStudents);
        void persistCandidatesWithIdbFallback(STORAGE_KEYS.SCHOOL_STUDENTS, nextStudents);
        setActiveTab('school');
      } else {
        const nextCands = [newPerson, ...candidates.filter((c) => c.id !== newPerson.id)];
        setCandidates(nextCands);
        void persistCandidatesWithIdbFallback(STORAGE_KEYS.CANDIDATES, nextCands);
        setActiveTab(
          fbChatChannel === 'company'
            ? 'company'
            : fbChatChannel === 'line'
            ? 'line'
            : fbChatChannel === 'pt'
            ? 'ptChannel'
            : fbChatChannel === 'other'
            ? 'other'
            : 'personal'
        );
      }

      removeDeletedIdTombstones([newPerson.id]);
      requestImmediateServerSave();
      setFbChatModalOpen(false);
      setFbChatRawText('');
      const channelToastLabel =
        fbChatChannel === 'company'
          ? t.tabs.company
          : fbChatChannel === 'line'
          ? t.tabs.line
          : fbChatChannel === 'pt'
          ? t.tabs.ptChannel
          : fbChatChannel === 'other'
          ? t.tabs.other
          : fbChatChannel === 'school'
          ? t.tabs.school
          : t.tabs.personal;
      const modeSuffix = usedAi
        ? ''
        : lastAiErr
          ? ` (${formatFriendlyAiError(lastAiErr, uiLang)})`
          : uiLang === 'jp'
            ? '（ローカル解析）'
            : ' (bộ lọc cục bộ)';
      showToast(
        uiLang === 'jp'
          ? `✅ ${channelToastLabel} に新規相談者を登録しました: ${newPerson.name}${modeSuffix}`
          : `✅ Đã tạo hồ sơ mới tại ${channelToastLabel}: ${newPerson.name}${modeSuffix}`
      );
    } finally {
      setIsExtractingFbChatAi(false);
    }
  };

  const handleQuickChannelChange = (person: Candidate, nextChannel: ChannelType) => {
    if (person.channel === nextChannel) return;
    const isCurrentlySchool = Boolean(person._isSchool || person.channel === 'school');
    const willBeSchool = nextChannel === 'school';
    const updatedPerson: Candidate = {
      ...person,
      channel: nextChannel,
      channelManuallyEdited: true,
      _isSchool: willBeSchool,
      updatedAt: new Date().toISOString(),
    };

    if (isCurrentlySchool && !willBeSchool) {
      setSchoolStudents((prev) => prev.filter((s) => s.id !== person.id));
      setCandidates((prev) => [updatedPerson, ...prev.filter((c) => c.id !== person.id)]);
    } else if (!isCurrentlySchool && willBeSchool) {
      setCandidates((prev) => prev.filter((c) => c.id !== person.id));
      setSchoolStudents((prev) => [updatedPerson, ...prev.filter((s) => s.id !== person.id)]);
    } else if (willBeSchool) {
      setSchoolStudents((prev) => prev.map((s) => (s.id === person.id ? updatedPerson : s)));
    } else {
      setCandidates((prev) => prev.map((c) => (c.id === person.id ? updatedPerson : c)));
    }

    const label =
      nextChannel === 'company'
        ? t.tabs.company
        : nextChannel === 'line'
        ? t.tabs.line
        : nextChannel === 'pt'
        ? t.tabs.ptChannel
        : nextChannel === 'other'
        ? t.tabs.other
        : nextChannel === 'school'
        ? t.tabs.school
        : t.tabs.personal;
    const displayName = getCandidateDisplayName(person, uiLang);
    showToast(
      uiLang === 'jp'
        ? `🔄 「${displayName}」さんのチャネルを ${label} に変更しました（データ保持100%）`
        : `🔄 Đã chuyển "${displayName}" sang kênh ${label} (bảo toàn 100% dữ liệu)`
    );
  };

  const handleOpenCandidateNationalityAudit = () => {
    const items = auditCandidatesNationalities(allPeopleCombined);
    if (items.length === 0) {
      showToast(
        uiLang === 'jp'
          ? '✅ 国籍の確認・修正が必要な候補者はいません'
          : '✅ Không phát hiện hồ sơ ứng viên nào cần chỉnh sửa quốc tịch'
      );
      return;
    }
    setNationalityAuditModal({
      items,
      selectedIds: items.map((i) => i.id),
    });
  };

  const handleConfirmCandidateNationalityAudit = () => {
    if (!nationalityAuditModal) return;
    const selectedSet = new Set(nationalityAuditModal.selectedIds);
    const fixMap = new Map(
      nationalityAuditModal.items
        .filter((i) => selectedSet.has(i.id))
        .map((i) => [i.id, i.suggestedNationality])
    );
    if (fixMap.size === 0) {
      setNationalityAuditModal(null);
      return;
    }
    const nowIso = new Date().toISOString();
    const applyFixes = (list: Candidate[]) =>
      list.map((c) => {
        const nextNat = fixMap.get(c.id);
        if (!nextNat) return c;
        const prevProtected = Array.isArray(c.manualProtectedFields)
          ? c.manualProtectedFields
          : [];
        return {
          ...c,
          nationality: nextNat,
          nationalityManuallyEdited: true,
          updatedAt: nowIso,
          manualProtectedFields: Array.from(new Set([...prevProtected, 'nationality'])),
        };
      });
    setCandidates(applyFixes);
    setSchoolStudents(applyFixes);
    setNationalityAuditModal(null);
    showToast(t.autoFixNatToast(fixMap.size));
  };

  const handleDataCleanupAndReclassify = () => {
    const res = cleanupAndReclassifyCandidates(candidates, schoolStudents);
    if (res.changedCount > 0) {
      setCandidates(res.candidates);
      setSchoolStudents(res.schoolStudents);
    }
    const dedupedKyujins = deduplicateAndNormalizeKyujins(kyujins);
    if (JSON.stringify(dedupedKyujins) !== JSON.stringify(kyujins)) {
      setKyujins(dedupedKyujins);
    }
    try {
      localStorage.setItem(CHANNEL_CLEANUP_VERSION_KEY, 'done');
    } catch {
      // ignore storage errors
    }
    const totalUnique = res.candidates.length + res.schoolStudents.length;
    showToast(
      t.dataCleanupToast(
        res.movedToOther,
        res.movedToCompany,
        res.movedToLine,
        res.movedToSchool,
        res.dedupedCount,
        totalUnique,
        res.movedToPt
      )
    );
  };

  const handleMergeDuplicateProfiles = () => {
    const res = mergeDuplicateCandidatesByName(candidates, schoolStudents);
    if (res.mergedCount > 0) {
      setCandidates(res.candidates);
      setSchoolStudents(res.schoolStudents);
    }
    const totalAfter = res.candidates.length + res.schoolStudents.length;
    showToast(t.mergeDupToast(res.mergedCount, totalAfter));
  };

  const handleSaveEditingPerson = () => {
    if (!editingPerson) return;
    const { data, isSchool, isNew } = editingPerson;
    const trimmedName = String(data.name || '').trim();
    const trimmedFb = String(data.fbName || '').trim();
    if (!trimmedName && !trimmedFb) {
      showToast(
        uiLang === 'jp'
          ? '⚠️ 氏名またはFBアカウント名を入力してください'
          : '⚠️ Vui lòng nhập Họ tên khai sinh hoặc Tên Facebook'
      );
      return;
    }

    const rawEffectiveName = trimmedName || trimmedFb;
    const { kintoneId: parsedKintoneId, cleanName } =
      extractKintoneIdAndCleanName(rawEffectiveName);
    const effectiveName = cleanName || rawEffectiveName;
    const finalKintoneId = String(data.kintoneId || parsedKintoneId || '').trim();

    const fallbackNote =
      !trimmedName &&
      trimmedFb &&
      !(data.memo || '').includes('tạm dùng tên FB') &&
      !(data.memo || '').includes('本名未登録')
        ? `${
            uiLang === 'jp'
              ? `[本名未登録（FB表示名：${trimmedFb}）]`
              : `[Chưa có họ tên khai sinh — tạm dùng tên FB: ${trimmedFb}]`
          }${data.memo ? '\n' + data.memo : ''}`
        : data.memo;

    const isSchoolTarget = Boolean(data.channel === 'school' || (isSchool && !data.channel));
    const prevPerson = isNew
      ? undefined
      : allPeopleCombined.find((x) => x.id === data.id);
    const nextChannelValue = isSchoolTarget ? 'school' : data.channel || 'personal';
    const channelChangedByUser = Boolean(
      prevPerson && (prevPerson.channel || 'personal') !== nextChannelValue
    );

    const trimmedPtPartner = String(data.ptPartnerName || '').trim();
    const finalProposalDate =
      data.proposalDate?.trim() ||
      (data.progressStatus === '企業提案中' ? getJstTodayYmd() : '');

    let nextProposalHistory = data.proposalHistory;
    const nextProposedComp = String(data.proposedCompany || '').trim();
    const prevProposedComp = String(prevPerson?.proposedCompany || '').trim();
    if (nextProposedComp && nextProposedComp !== prevProposedComp) {
      const codeMatch = nextProposedComp.match(/#?([A-Za-z]?\d{2,5})/);
      const normProp = normalizeKyujinCompanyName(nextProposedComp).toLowerCase();
      const matchedComp =
        kyujins.find(
          (k) => normalizeKyujinCompanyName(k.companyName).toLowerCase() === normProp
        ) ||
        kyujins.find((k) => {
          const kNorm = normalizeKyujinCompanyName(k.companyName).toLowerCase();
          return kNorm.length >= 2 && nextProposedComp.toLowerCase().includes(kNorm);
        }) ||
        (codeMatch
          ? kyujins.find((k) =>
              (k.areaBreakdown || []).some((sl) =>
                String(sl.jobCode || '').toLowerCase().includes(codeMatch[1].toLowerCase())
              )
            )
          : undefined);
      const matchedSlot =
        codeMatch && matchedComp
          ? (matchedComp.areaBreakdown || []).find((sl) =>
              String(sl.jobCode || '').toLowerCase().includes(codeMatch[1].toLowerCase())
            ) || matchedComp.areaBreakdown?.[0]
          : matchedComp?.areaBreakdown?.[0];

      nextProposalHistory = upsertProposalHistoryList(data.proposalHistory, {
        companyName: matchedComp?.companyName || nextProposedComp,
        jobCode: matchedSlot?.jobCode || (codeMatch ? codeMatch[1] : undefined),
        slotId: matchedSlot?.slotId,
        industry: matchedSlot?.industry || matchedComp?.industry || '',
        area: formatPublicArea(matchedSlot?.area || '') || matchedSlot?.area || '',
        actionType: 'proposed',
        date: finalProposalDate || getJstTodayYmd(),
      });
    }

    const savedPerson: Candidate = {
      ...data,
      name: effectiveName,
      fbName: isInvalidDisplayName(data.fbName) ? '' : String(data.fbName || '').trim(),
      kintoneId: finalKintoneId,
      schoolName: normalizeSchoolNameClean(data.schoolName),
      graduationDate: normalizeGraduationDateValue(data.graduationDate),
      ptPartnerName: nextChannelValue === 'pt' ? trimmedPtPartner : data.ptPartnerName,
      proposalDate: finalProposalDate,
      proposalHistory: nextProposalHistory,
      memo: fallbackNote,
      channel: nextChannelValue,
      channelManuallyEdited: channelChangedByUser ? true : data.channelManuallyEdited,
      _isSchool: isSchoolTarget,
      updatedAt: new Date().toISOString(),
    };

    if (nextChannelValue === 'pt' && trimmedPtPartner) {
      setPtPartners((prev) => {
        const exists = prev.some(
          (pt) => pt.partnerName.trim().toLowerCase() === trimmedPtPartner.toLowerCase()
        );
        if (exists) return prev;
        return [
          {
            id: `pt_${Date.now()}`,
            partnerName: trimmedPtPartner,
            contactPerson: '',
            phone: '',
            email: '',
            status: '提携中（稼働）',
            specialty: '',
            commissionTerms: '',
            memo: '',
          },
          ...prev,
        ];
      });
    }

    removeDeletedIdTombstones([savedPerson.id]);
    if (isSchoolTarget) {
      const nextCands = !isNew ? candidates.filter((c) => c.id !== savedPerson.id) : candidates;
      if (!isNew) {
        setCandidates(nextCands);
        void persistCandidatesWithIdbFallback(STORAGE_KEYS.CANDIDATES, nextCands);
      }
      const nextSchools = schoolStudents.some((s) => s.id === savedPerson.id)
        ? schoolStudents.map((s) => (s.id === savedPerson.id ? savedPerson : s))
        : [savedPerson, ...schoolStudents];
      setSchoolStudents(nextSchools);
      void persistCandidatesWithIdbFallback(STORAGE_KEYS.SCHOOL_STUDENTS, nextSchools);
    } else {
      const nextSchools = !isNew ? schoolStudents.filter((s) => s.id !== savedPerson.id) : schoolStudents;
      if (!isNew) {
        setSchoolStudents(nextSchools);
        void persistCandidatesWithIdbFallback(STORAGE_KEYS.SCHOOL_STUDENTS, nextSchools);
      }
      const nextCands = candidates.some((c) => c.id === savedPerson.id)
        ? candidates.map((c) => (c.id === savedPerson.id ? savedPerson : c))
        : [savedPerson, ...candidates];
      setCandidates(nextCands);
      void persistCandidatesWithIdbFallback(STORAGE_KEYS.CANDIDATES, nextCands);
    }

    setEditingPerson(null);
    requestImmediateServerSave();
    showToast(isNew ? t.toasts.profileSavedNew : t.toasts.profileSavedEdit);

    const scheduleChanged =
      !prevPerson ||
      (prevPerson.mendanDate || '').trim() !==
        (savedPerson.mendanDate || '').trim() ||
      (prevPerson.interviewDate || '').trim() !==
        (savedPerson.interviewDate || '').trim() ||
      (prevPerson.proposedCompany || '').trim() !==
        (savedPerson.proposedCompany || '').trim();

    const nextDraft = buildCandidateCalendarEventDraft(savedPerson, uiLang);
    const savedDisplayName = getCandidateDisplayName(savedPerson, uiLang);

    if (nextDraft && scheduleChanged) {
      const hasExistingEvent = Boolean(savedPerson.googleCalendarEventId);
      setConfirmDialog({
        title: hasExistingEvent
          ? uiLang === 'jp'
            ? 'Googleカレンダーの予定を更新しますか？'
            : 'Cập nhật lịch trên Google Calendar?'
          : uiLang === 'jp'
          ? 'Googleカレンダーに新規予定を作成しますか？'
          : 'Tạo sự kiện mới trên Google Calendar?',
        message:
          uiLang === 'jp'
            ? `${savedDisplayName} さんの予定をCRMに保存しました。\n• 件名: ${nextDraft.eventTitle}\n• 日時: ${nextDraft.displayDateTime}\n• リマインダー: 30分前・10分前\n\n今すぐGoogleカレンダーへ同期しますか？`
            : `Đã lưu lịch hẹn của ${savedDisplayName} trong CRM.\n• Tiêu đề: ${nextDraft.eventTitle}\n• Thời gian: ${nextDraft.displayDateTime}\n• Nhắc nhở: 30 phút & 10 phút trước.\n\nBạn có muốn đồng bộ lên Google Calendar ngay bây giờ không?`,
        confirmLabel: hasExistingEvent
          ? uiLang === 'jp'
            ? 'カレンダーを更新'
            : 'Cập nhật Calendar'
          : uiLang === 'jp'
          ? 'カレンダーに作成'
          : 'Tạo lịch trên Calendar',
        cancelLabel: uiLang === 'jp' ? 'CRMのみ保存' : 'Chỉ lưu CRM',
        tone: 'accent',
        onConfirm: () => {
          setConfirmDialog(null);
          void executeCalendarSyncForDraft(nextDraft);
        },
      });
    } else if (!nextDraft && prevPerson?.googleCalendarEventId) {
      const staleEventId = prevPerson.googleCalendarEventId;
      setConfirmDialog({
        title:
          uiLang === 'jp'
            ? 'Googleカレンダーの予定を削除しますか？'
            : 'Hủy sự kiện trên Google Calendar?',
        message:
          uiLang === 'jp'
            ? `${savedDisplayName} さんの面談日時が削除されました。連携していたGoogleカレンダーの予定も削除しますか？`
            : `Bạn đã xóa ngày giờ lịch hẹn của ${savedDisplayName}. Bạn có muốn xóa sự kiện tương ứng khỏi Google Calendar không?`,
        confirmLabel:
          uiLang === 'jp' ? 'Googleカレンダーから削除' : 'Xóa trên Google Calendar',
        cancelLabel: uiLang === 'jp' ? '残す' : 'Giữ lại',
        tone: 'danger',
        onConfirm: () => {
          setConfirmDialog(null);
          void executeCalendarDelete(savedPerson.id, staleEventId, true);
        },
      });
    }
  };

  const handleQuickUpdateSchoolInfo = (
    personId: string,
    isSchoolTarget: boolean,
    nextSchoolRaw: string,
    nextGradRaw: string
  ) => {
    const cleanSchool = normalizeSchoolNameClean(nextSchoolRaw);
    const cleanGrad = normalizeGraduationDateValue(nextGradRaw);
    const nowIso = new Date().toISOString();

    const updater = (list: Candidate[]) =>
      list.map((c) =>
        c.id === personId
          ? {
              ...c,
              schoolName: cleanSchool,
              graduationDate: cleanGrad,
              updatedAt: nowIso,
            }
          : c
      );

    if (isSchoolTarget) {
      const nextList = updater(schoolStudents);
      setSchoolStudents(nextList);
      void persistCandidatesWithIdbFallback(STORAGE_KEYS.SCHOOL_STUDENTS, nextList);
    } else {
      const nextList = updater(candidates);
      setCandidates(nextList);
      void persistCandidatesWithIdbFallback(STORAGE_KEYS.CANDIDATES, nextList);
    }
    setDrawerSchoolNameDraft(cleanSchool);
    setDrawerGradDateDraft(cleanGrad);
    requestImmediateServerSave();
    showToast(
      uiLang === 'jp'
        ? `🏫 学校情報を保存しました${cleanSchool ? `（${cleanSchool}）` : ''}`
        : `🏫 Đã lưu thông tin trường${cleanSchool ? ` (${cleanSchool})` : ''}`
    );
  };

  const handleDeletePerson = (personId: string, isSchool: boolean) => {
    const targetPerson = (isSchool ? schoolStudents : candidates).find(
      (p) => p.id === personId
    );
    const linkedEventId = targetPerson?.googleCalendarEventId;
    const targetDisplayName = getCandidateDisplayName(targetPerson, uiLang);

    setConfirmDialog({
      title: uiLang === 'jp' ? '削除の確認' : 'Xác nhận xóa hồ sơ',
      message: linkedEventId
        ? uiLang === 'jp'
          ? `この相談者データ（${targetDisplayName}）を削除しますか？関連付けられた Google Calendar の予定も同時に削除されます。`
          : `Bạn có chắc muốn xóa hồ sơ (${targetDisplayName})? Sự kiện liên kết trên Google Calendar cũng sẽ bị xóa.`
        : uiLang === 'jp'
        ? `この相談者データ（${targetDisplayName}）を削除してもよろしいですか？`
        : `Bạn có chắc chắn muốn xóa hồ sơ (${targetDisplayName}) không?`,
      confirmLabel: uiLang === 'jp' ? '削除を実行する' : 'Xác nhận xóa',
      cancelLabel: t.cancel,
      tone: 'danger',
      onConfirm: () => {
        addDeletedIdTombstone(personId);
        removeRirekishoFromLocalStore(personId);
        if (isSchool) {
          const nextSchools = schoolStudents.filter((s) => s.id !== personId);
          setSchoolStudents(nextSchools);
          void persistCandidatesWithIdbFallback(STORAGE_KEYS.SCHOOL_STUDENTS, nextSchools);
        } else {
          const nextCands = candidates.filter((c) => c.id !== personId);
          setCandidates(nextCands);
          void persistCandidatesWithIdbFallback(STORAGE_KEYS.CANDIDATES, nextCands);
        }
        requestImmediateServerSave();
        setConfirmDialog(null);
        showToast(t.toasts.deletedCandidate);
        if (linkedEventId) {
          void executeCalendarDelete(personId, linkedEventId, false);
        }
      },
    });
  };

  // ==========================================================================
  // KYUJIN IMPORT & BULK ACTIONS
  // ==========================================================================
  const handleQuickUpdateSlotField = (
    companyId: string,
    slotId: string,
    field: keyof KyujinSlot,
    value: string
  ) => {
    setKyujins((prev) =>
      prev.map((comp) => {
        if (comp.id !== companyId) return comp;
        const updatedSlots = (comp.areaBreakdown || []).map((sl) => {
          if (sl.slotId !== slotId) return sl;
          const nextSlot = { ...sl, [field]: value };
          if (field === 'bonus' && value !== '賞与あり') {
            nextSlot.bonusDetail = '';
          }
          if (field === 'industry' && value !== '介護') {
            nextSlot.facilityType = '';
            nextSlot.careQualification = '';
          }
          return nextSlot;
        });
        const nextCompIndustry = field === 'industry' ? value : comp.industry;
        return normalizeKyujinItem({
          ...comp,
          industry: nextCompIndustry,
          areaBreakdown: updatedSlots,
        });
      })
    );
    if (field === 'industry') {
      showToast(`🏭 分野を「${value}」に変更しました`);
    }
  };

  const handleToggleCompanyRecruitmentStatus = (
    companyId: string,
    companyName: string,
    nextStatus: '募集中' | '募集終了'
  ) => {
    setKyujins((prev) =>
      prev.map((comp) => {
        if (comp.id !== companyId) return comp;
        const updatedSlots = (comp.areaBreakdown || []).map((sl) => ({
          ...sl,
          recruitmentStatus: nextStatus,
        }));
        return normalizeKyujinItem({
          ...comp,
          recruitmentStatus: nextStatus,
          areaBreakdown: updatedSlots,
        });
      })
    );
    showToast(
      uiLang === 'jp'
        ? nextStatus === '募集終了'
          ? `⏸ 「${companyName}」の全ポジションを一時停止（募集終了）にしました`
          : `▶️ 「${companyName}」の全ポジションを再開（募集中）にしました`
        : nextStatus === '募集終了'
        ? `⏸ Đã tạm dừng toàn bộ vị trí của "${companyName}"`
        : `▶️ Đã mở lại toàn bộ vị trí của "${companyName}"`
    );
  };

  const handleSaveSlotJobCode = (
    companyId: string,
    slotId: string,
    rawValue: string
  ) => {
    const cleanedCode = String(rawValue || '')
      .replace(/^#+/, '')
      .trim();
    if (!cleanedCode) return;

    const currentComp = kyujins.find((c) => c.id === companyId);
    const currentSlot = currentComp?.areaBreakdown?.find((s) => s.slotId === slotId);
    const prevCleanCode = String(currentSlot?.jobCode || '').replace(/^#+/, '').trim();
    if (prevCleanCode === cleanedCode) return;

    let duplicateCompanyName = '';
    for (const comp of kyujins) {
      for (const sl of comp.areaBreakdown || []) {
        if (sl.slotId === slotId) continue;
        const otherCode = String(sl.jobCode || '').replace(/^#+/, '').trim().toLowerCase();
        const otherBadge = formatAnonymousJobCodeBadge(comp, sl).replace(/^#+/, '').trim().toLowerCase();
        if (otherCode === cleanedCode.toLowerCase() || otherBadge === cleanedCode.toLowerCase()) {
          duplicateCompanyName = comp.companyName;
          break;
        }
      }
      if (duplicateCompanyName) break;
    }

    const updatedList = kyujins.map((comp) => {
      if (comp.id !== companyId) return comp;
      const updatedSlots = (comp.areaBreakdown || []).map((sl) => {
        if (sl.slotId !== slotId) return sl;
        const protectedSet = new Set<string>([
          ...(Array.isArray(sl.manualProtectedFields) ? sl.manualProtectedFields : []),
          'jobCode',
        ]);
        return {
          ...sl,
          jobCode: cleanedCode,
          manualProtectedFields: Array.from(protectedSet),
        };
      });
      return normalizeKyujinItem({
        ...comp,
        areaBreakdown: updatedSlots,
      });
    });

    setKyujins(updatedList);
    persistJsonWithQuotaCheck(STORAGE_KEYS.KYUJINS, updatedList);

    const updatedComp = updatedList.find((c) => c.id === companyId);
    const updatedSlot = updatedComp?.areaBreakdown?.find((s) => s.slotId === slotId);
    if (updatedComp && updatedSlot) {
      setPreviewModal((prev) =>
        prev && prev.slot.slotId === slotId
          ? { ...prev, company: updatedComp, slot: updatedSlot }
          : prev
      );
    }

    const syncHistoryCode = (list: Candidate[]): Candidate[] =>
      list.map((cand) => {
        if (!Array.isArray(cand.proposalHistory) || !cand.proposalHistory.some((h) => h.slotId === slotId)) {
          return cand;
        }
        return {
          ...cand,
          proposalHistory: cand.proposalHistory.map((h) =>
            h.slotId === slotId ? { ...h, jobCode: cleanedCode } : h
          ),
        };
      });
    setCandidates(syncHistoryCode);
    setSchoolStudents(syncHistoryCode);

    const trimmedGasUrl = gasWebAppUrl.trim();
    const hasGas = Boolean(trimmedGasUrl && isValidSafeGasUrl(trimmedGasUrl));
    if (hasGas) {
      void fetch(trimmedGasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'syncAll',
          respectManualProtection: true,
          candidates,
          schoolStudents,
          kyujins: updatedList,
          ptPartners,
          resignations: resignations.map((r) => ({
            ...r,
            nationality: normalizeResignationNationality(r.nationality),
          })),
        }),
      }).catch(() => {
        // ignore network error in background GAS sync
      });
    }

    if (duplicateCompanyName) {
      showToast(
        uiLang === 'jp'
          ? `⚠️ 求人番号 #${cleanedCode} は「${duplicateCompanyName}」と重複していますが保存しました${hasGas ? '（GAS同期済み）' : ''}`
          : `⚠️ Mã đơn #${cleanedCode} bị trùng với "${duplicateCompanyName}" — đã lưu${hasGas ? ' & đồng bộ GAS' : ''}`
      );
    } else {
      showToast(
        uiLang === 'jp'
          ? `✅ 求人番号を #${cleanedCode} に更新しました${hasGas ? '（GAS同期済み）' : ''}`
          : `✅ Đã lưu mã đơn #${cleanedCode}${hasGas ? ' & đồng bộ GAS' : ''}`
      );
    }
    requestImmediateServerSave();
  };

  const handleSaveInlineKyujinField = (
    companyId: string,
    slotId: string,
    field: 'shiftTime' | 'jobCode' | 'area',
    rawValue: string
  ) => {
    setEditingKyujinField(null);
    const trimmed = String(rawValue || '').trim();
    if (!trimmed) return;
    if (field === 'jobCode') {
      handleSaveSlotJobCode(companyId, slotId, trimmed);
      return;
    }
    handleQuickUpdateSlotField(companyId, slotId, field, trimmed);
    if (field === 'shiftTime') {
      const detected = detectKyujinShiftType(trimmed, '');
      handleQuickUpdateSlotField(companyId, slotId, 'shiftType', detected);
    }
    requestImmediateServerSave();
    showToast(
      uiLang === 'jp' ? '✅ 求人情報を更新しました' : '✅ Đã cập nhật thông tin tin tuyển dụng'
    );
  };

  const handleStartInlineKyujinSalaryEdit = (
    companyId: string,
    slotId: string,
    initialValue: string
  ) => {
    salaryEditCommitLockRef.current = null;
    setEditingKyujinSalary({
      companyId,
      slotId,
      value: initialValue,
    });
  };

  const handleSaveInlineKyujinSalary = (
    companyId: string,
    slotId: string,
    rawInput: string
  ) => {
    const lockKey = `${companyId}::${slotId}`;
    if (salaryEditCommitLockRef.current === lockKey) return;
    salaryEditCommitLockRef.current = lockKey;
    setEditingKyujinSalary(null);

    const trimmed = String(rawInput || '').trim();
    if (!trimmed) {
      return;
    }

    const parsed = normalizeManualKyujinSalaryInput(trimmed);
    const targetComp = kyujins.find((c) => c.id === companyId);
    const targetSlot = targetComp?.areaBreakdown?.find((s) => s.slotId === slotId);
    const existingMeta = targetSlot
      ? getKyujinSlotSalaryDisplayMeta(targetSlot, targetComp?.employmentType || '')
      : null;

    if (
      existingMeta &&
      !existingMeta.isMissing &&
      parsed.salary === targetSlot?.salary &&
      parsed.hourlyWage === (targetSlot?.hourlyWage || '')
    ) {
      return;
    }

    const updatedList = kyujins.map((comp) => {
      if (comp.id !== companyId) return comp;
      const updatedSlots = (comp.areaBreakdown || []).map((sl) => {
        if (sl.slotId !== slotId) return sl;
        const protectedSet = new Set<string>([
          ...(Array.isArray(sl.manualProtectedFields) ? sl.manualProtectedFields : []),
          'salary',
          'hourlyWage',
        ]);
        return {
          ...sl,
          salary: parsed.salary,
          hourlyWage: parsed.hourlyWage,
          salaryManuallyEdited: true,
          manualProtectedFields: Array.from(protectedSet),
        };
      });
      return normalizeKyujinItem({
        ...comp,
        areaBreakdown: updatedSlots,
      });
    });

    setKyujins(updatedList);
    try {
      localStorage.setItem(STORAGE_KEYS.KYUJINS, JSON.stringify(updatedList));
    } catch {
      // ignore localStorage quota errors
    }
    requestImmediateServerSave();

    const displayLabel =
      parsed.salaryType === 'hourly'
        ? `時給: ${parsed.hourlyWage || parsed.salary}`
        : `Lương: ${parsed.salary}`;

    const trimmedGasUrl = gasWebAppUrl.trim();
    if (trimmedGasUrl && isValidSafeGasUrl(trimmedGasUrl)) {
      void fetch(trimmedGasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          action: 'updateKyujinSalary',
          respectManualProtection: true,
          salaryManuallyEdited: true,
          manualProtectedFields: ['salary', 'hourlyWage'],
          companyId,
          companyName: targetComp?.companyName || '',
          slotId,
          jobCode: targetSlot?.jobCode || '',
          salary: parsed.salary,
          hourlyWage: parsed.hourlyWage,
        }),
      }).catch(() => {
        // ignore network error in background GAS sync
      });
      showToast(`✅ Đã lưu ${displayLabel} & đồng bộ GAS (đã bật bảo vệ ghi đè thủ công)`);
    } else {
      showToast(`✅ Đã lưu ${displayLabel} vào LocalStorage (đã bật bảo vệ ghi đè thủ công)`);
    }
  };

  const toggleSelectSlot = (slotId: string) => {
    setSelectedSlotIds((prev) =>
      prev.includes(slotId) ? prev.filter((id) => id !== slotId) : [...prev, slotId]
    );
  };

  const handleDeleteSelectedSlots = () => {
    if (selectedSlotIds.length === 0) return;
    const count = selectedSlotIds.length;
    setConfirmDialog({
      title: '選択した求人枠の削除',
      message: `選択中の ${count} 枠を削除してもよろしいですか？`,
      onConfirm: () => {
        const idSet = new Set(selectedSlotIds);
        setKyujins((prev) =>
          prev
            .map((comp) => ({
              ...comp,
              areaBreakdown: (comp.areaBreakdown || []).filter((sl) => !idSet.has(sl.slotId)),
            }))
            .filter((comp) => comp.areaBreakdown.length > 0)
        );
        setSelectedSlotIds([]);
        setConfirmDialog(null);
        showToast(`🗑️ ${count} 件の求人枠を削除しました`);
      },
    });
  };

  const handleDeleteAllKyujins = () => {
    setConfirmDialog({
      title: '全求人一括削除の確認',
      message: '登録されているすべての求人票・企業データを一括削除しますか？（元に戻せません）',
      onConfirm: () => {
        setKyujins([]);
        setSelectedSlotIds([]);
        setConfirmDialog(null);
        showToast('🗑️ 全求人データを一括削除しました');
      },
    });
  };

  const handleDeleteSingleCompany = (companyId: string, companyName: string) => {
    setConfirmDialog({
      title: '企業ごと削除の確認',
      message: `「${companyName}」の求人データをすべて削除しますか？`,
      onConfirm: () => {
        setKyujins((prev) => prev.filter((c) => c.id !== companyId));
        setConfirmDialog(null);
        showToast(`🗑️ 「${companyName}」を削除しました`);
      },
    });
  };

  const mergeExtractedKyujinEntries = useCallback(
    (
      extractedEntries: Array<{
        companyName: string;
        sector?: string;
        industry: string;
        employmentType?: string;
        recruitmentStatus: string;
        slot: KyujinSlot;
      }>
    ) => {
      if (extractedEntries.length === 0) return;
      setKyujins((prev) => {
        const updated = [...prev];
        extractedEntries.forEach((entry) => {
          const normalizedIncomingName =
            normalizeKyujinCompanyName(entry.companyName) || '新規取込企業';
          const incomingNameKey = normalizedIncomingName
            .replace(/[\s　]+/g, '')
            .toLowerCase();
          const existingIdx = updated.findIndex(
            (c) =>
              normalizeKyujinCompanyName(c.companyName)
                .replace(/[\s　]+/g, '')
                .toLowerCase() === incomingNameKey
          );
          if (existingIdx >= 0) {
            const target = updated[existingIdx];
            const existingSlots = [...(target.areaBreakdown || [])];
            const incomingCode = stripKyujinPdfNoise(String(entry.slot.jobCode || '')).trim();
            const matchingSlotIdx =
              incomingCode && !/^新規枠$/i.test(incomingCode)
                ? existingSlots.findIndex(
                    (sl) =>
                      sl.slotId === entry.slot.slotId ||
                      (stripKyujinPdfNoise(String(sl.jobCode || '')).trim() === incomingCode &&
                        (sl.salaryManuallyEdited ||
                          sl.manualProtectedFields?.includes('salary')))
                  )
                : -1;

            if (matchingSlotIdx >= 0) {
              const protectedSlot = existingSlots[matchingSlotIdx];
              const isSalaryProtected =
                protectedSlot.salaryManuallyEdited ||
                protectedSlot.manualProtectedFields?.includes('salary');
              existingSlots[matchingSlotIdx] = {
                ...entry.slot,
                slotId: protectedSlot.slotId,
                ...(isSalaryProtected
                  ? {
                      salary: protectedSlot.salary,
                      hourlyWage: protectedSlot.hourlyWage,
                      salaryManuallyEdited: protectedSlot.salaryManuallyEdited,
                      manualProtectedFields: protectedSlot.manualProtectedFields,
                    }
                  : {}),
              };
            } else {
              existingSlots.push(entry.slot);
            }

            updated[existingIdx] = normalizeKyujinItem({
              ...target,
              companyName: normalizedIncomingName,
              areaBreakdown: existingSlots,
            });
          } else {
            updated.unshift(
              normalizeKyujinItem({
                id: `kj_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
                companyName: normalizedIncomingName,
                sector: entry.sector || entry.slot.sector,
                industry: entry.industry,
                employmentType: entry.employmentType || entry.slot.employmentType,
                recruitmentStatus: '募集中',
                areaBreakdown: [entry.slot],
              })
            );
          }
        });
        return deduplicateAndNormalizeKyujins(updated);
      });
    },
    []
  );

  const mapServerKyujinItemsToEntries = (
    items: Array<Record<string, unknown>>,
    sourceName: string
  ) => {
    const fallbackComp = normalizeKyujinCompanyName(
      sourceName
        .replace(/^求人票[_・\-\s]*/i, '')
        .replace(/\.[^.]+$/, '')
        .trim()
    );

    return items.map((parsed, idx) => {
      const str = (key: string) => String(parsed[key] ?? '').trim();
      const strArr = (key: string) =>
        Array.isArray(parsed[key])
          ? (parsed[key] as unknown[]).map((v) => String(v ?? '').trim()).filter(Boolean)
          : [];
      const cleanArea = formatPublicArea(str('area')) || str('area');
      const cleanDesc = sanitizeJobDescriptionForCandidate(str('jobDescription'));
      const shiftLabel = str('shiftTime');
      const industry = detectIndustryFromText(
        `${str('industry')} ${cleanDesc}`,
        `${sourceName} ${str('industry')}`
      );
      const sector =
        str('sector') ||
        detectSectorFromIndustryOrText(industry, `${str('industry')} ${cleanDesc}`);

      const rawSalaryHint = [
        str('salary') && !/要確認/.test(str('salary')) ? str('salary') : '',
        str('hourlyWage') && !/要確認/.test(str('hourlyWage'))
          ? `時給 ${str('hourlyWage')}`
          : '',
        cleanDesc,
      ]
        .filter(Boolean)
        .join('\n');
      const parsedSalary = extractKyujinSalaryInfo(rawSalaryHint, {
        assumeBareNumberIsSalary: Boolean(str('salary') && !/要確認/.test(str('salary'))),
      });
      const resolvedSalary =
        parsedSalary.salaryType !== 'unknown'
          ? parsedSalary.salary
          : str('salary') || (str('hourlyWage') ? `時給 ${str('hourlyWage')}` : '給与要確認');
      const resolvedHourlyWage =
        parsedSalary.salaryType === 'hourly' ? parsedSalary.hourlyWage : str('hourlyWage');

      const rawEmpType = str('employmentType');
      const fullEmpContext = `${rawEmpType} ${resolvedSalary} ${str('annualSalary')} ${str('targetVisa')} ${cleanDesc} ${sourceName}`;
      const hasMonthlyOrFullTimeSignals =
        parsedSalary.salaryType === 'monthly' ||
        /(?:月給|基本給|想定月収|総支給|想定年収|モデル年収|正社員|正職員|社員登用)/.test(
          fullEmpContext
        );

      let employmentType =
        rawEmpType ||
        detectEmploymentTypeFromText(
          `${resolvedSalary} ${resolvedHourlyWage} ${cleanDesc}`,
          sourceName
        );
      if (/baito|アルバイト|パート/i.test(employmentType) && hasMonthlyOrFullTimeSignals) {
        employmentType = /特定技能|tokutei/i.test(fullEmpContext)
          ? 'Tokutei Ginou (特定技能)'
          : 'Nhân viên chính thức / Chuyển đổi visa (正社員・登用)';
      } else if (
        !rawEmpType &&
        !hasMonthlyOrFullTimeSignals &&
        parsedSalary.salaryType === 'hourly' &&
        !/tokutei|特定技能|正社員/i.test(fullEmpContext)
      ) {
        employmentType = 'Baito / Làm thêm (アルバイト・パート)';
      }

      const rawJlpt = str('minJlpt');
      const normalizedJlpt = /^(N[1-5]|日常会話|不問)$/.test(rawJlpt)
        ? rawJlpt
        : '要確認';
      const cleanFacilityName = stripKyujinPdfNoise(str('facilityName'))
        .replace(/[（(]\s*(?:東京都|北海道|大阪府|京都府|[^()（）]{2,4}[都道府県])[^()（）]*[)）]\s*$/, '')
        .trim();
      const cleanCompName =
        normalizeKyujinCompanyName(str('companyName') || fallbackComp) || '新規取込企業';
      const rawJobCode = stripKyujinPdfNoise(str('jobCode'));
      const slotIdGenerated = `slot_vis_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 7)}`;
      const extractedCaseFromCodeOrName = extractKyujinCaseNumber('', rawJobCode, sourceName);
      const cleanToken = extractCleanJobCodeToken(
        rawJobCode,
        cleanFacilityName,
        cleanCompName,
        cleanArea
      );
      const cleanedJobCode =
        cleanToken ||
        extractedCaseFromCodeOrName ||
        generateDeterministicShortJobCode(
          `${cleanCompName}::${cleanArea}::${cleanFacilityName}::${sourceName}::${idx}`,
          slotIdGenerated
        );
      const bonusNorm = normalizeBonusInfo(str('bonus'), str('bonusDetail'), cleanDesc);
      const overseasRecruitOk = str('overseasRecruitOk');
      const conds = extractNormalizedKyujinConditions({
        text: `${cleanDesc} ${str('experienceDetail')} ${str('experienceRequirement')} ${overseasRecruitOk ? `海外招へい ${overseasRecruitOk}` : ''}`,
        minJlpt: normalizedJlpt,
        employmentType,
        existingExcludedNationalities: strArr('excludedNationalities'),
        existingExcludedGenders: strArr('excludedGenders'),
        existingRequiresInJapan:
          Boolean(parsed.requiresInJapan) || overseasRecruitOk === '不可',
        existingRequiresTokutei: Boolean(parsed.requiresTokutei),
        existingRequiredConditions: strArr('requiredConditions'),
        existingNgConditions: strArr('ngConditions'),
      });

      const cleanTargetVisa = stripKyujinPdfNoise(str('targetVisa'));
      const cleanTrialPeriodNote = stripKyujinPdfNoise(str('trialPeriodNote'));

      return {
        companyName: cleanCompName,
        sector,
        industry,
        employmentType,
        recruitmentStatus: '募集中',
        slot: {
          slotId: slotIdGenerated,
          sector,
          industry,
          employmentType,
          targetVisa: cleanTargetVisa || undefined,
          trialPeriodNote: cleanTrialPeriodNote || undefined,
          overseasRecruitOk: overseasRecruitOk || undefined,
          jobCode: cleanedJobCode,
          ...(cleanFacilityName ? { facilityName: cleanFacilityName } : {}),
          area: stripKyujinPdfNoise(cleanArea) || '勤務地要確認',
          shiftTime: cleanKyujinShiftTimeText(shiftLabel),
          shiftType: str('shiftType') || detectKyujinShiftType(shiftLabel, cleanDesc),
          holidays: stripKyujinPdfNoise(str('holidays')),
          overtimeHours: sanitizeOvertimeHoursText(str('overtimeHours')),
          salary: resolvedSalary,
          nightShiftAllowance: str('nightShiftAllowance'),
          estimatedNetSalary: str('estimatedNetSalary'),
          annualSalary: str('annualSalary'),
          hourlyWage: resolvedHourlyWage,
          commuteAllowance: stripKyujinPdfNoise(str('commuteAllowance')),
          shiftsPerWeek: str('shiftsPerWeek'),
          bonus: bonusNorm.bonus,
          bonusDetail: stripKyujinPdfNoise(bonusNorm.bonusDetail),
          minJlpt: normalizedJlpt,
          housingSupport: normalizeHousingDisplay(str('housingSupport')),
          recruitmentStatus: '募集中',
          recruitCount: str('recruitCount'),
          interviewProcess: stripKyujinPdfNoise(str('interviewProcess')),
          specialBenefits: stripKyujinPdfNoise(str('specialBenefits')),
          careQualification: str('careQualification'),
          experienceRequirement: str('experienceRequirement'),
          experienceDetail: stripKyujinPdfNoise(str('experienceDetail')),
          jobDescription: cleanDesc,
          excludedNationalities: conds.excludedNationalities,
          excludedGenders: conds.excludedGenders,
          requiresInJapan: conds.requiresInJapan,
          requiresTokutei: conds.requiresTokutei,
          requiredConditions: conds.requiredConditions,
          ngConditions: conds.ngConditions,
        } satisfies KyujinSlot,
      };
    });
  };

  const handleImportKyujinFileList = async (files: File[]) => {
    if (files.length === 0) return;
    setIsImportingKyujin(true);
    const extractedEntries: Array<{
      companyName: string;
      sector?: string;
      industry: string;
      employmentType?: string;
      recruitmentStatus: string;
      slot: KyujinSlot;
    }> = [];
    const fileErrors: string[] = [];

    try {
      for (let fIdx = 0; fIdx < files.length; fIdx++) {
        const file = files[fIdx];
        setKyujinImportProgress({
          current: fIdx + 1,
          total: files.length,
          label: `${file.name} — Đang chuẩn bị...`,
        });
        // Yield briefly to keep UI responsive on large multi-file batches
        await new Promise((r) => setTimeout(r, 10));

        const lower = file.name.toLowerCase();
        try {
          if (lower.endsWith('.xlsx') || lower.endsWith('.xls')) {
            setKyujinImportProgress({
              current: fIdx + 1,
              total: files.length,
              label: `${file.name} — Đang đọc dữ liệu Excel...`,
            });
            const excelEntries = await parseExcelFileToKyujinEntries(file);
            extractedEntries.push(...excelEntries);
          } else {
            const token = await getFirebaseIdToken();
            try {
              const items = await extractKyujinViaServer(file, token, (statusText) => {
                setKyujinImportProgress({
                  current: fIdx + 1,
                  total: files.length,
                  label: `${file.name} — ${statusText}`,
                });
              });
              extractedEntries.push(...mapServerKyujinItemsToEntries(items, file.name));
            } catch (fileErr) {
              // Fallback for plain text / csv when Gemini key isn't set
              if (lower.endsWith('.txt') || lower.endsWith('.csv') || file.type.startsWith('text/')) {
                const rawText = await file.text();
                const fbItems = parseRawKyujinTextFallback(rawText, file.name);
                extractedEntries.push(...mapServerKyujinItemsToEntries(fbItems, file.name));
              } else {
                throw fileErr;
              }
            }
          }
        } catch (singleErr) {
          const msg = formatFriendlyAiError(singleErr, uiLang);
          fileErrors.push(msg);
        }
      }

      if (extractedEntries.length > 0) {
        mergeExtractedKyujinEntries(extractedEntries);
        if (fileErrors.length > 0) {
          showToast(
            `⚠️ Đã nhập ${extractedEntries.length} đơn, ${fileErrors.length} file lỗi: ${fileErrors[0]}`
          );
        } else {
          showToast(`✅ Đã đọc và nhập ${extractedEntries.length} đơn / vị trí tuyển dụng mới!`);
        }
      } else if (fileErrors.length > 0) {
        showToast(`⚠️ ${fileErrors[0]}`);
      } else {
        showToast('⚠️ Không tìm thấy dữ liệu đơn tuyển dụng hợp lệ trong file đã chọn');
      }
    } catch (err) {
      const message = formatFriendlyAiError(err, uiLang);
      showToast(`⚠️ ${message}`);
    } finally {
      setIsImportingKyujin(false);
      setKyujinImportProgress(null);
    }
  };

  const handleImportKyujinFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    e.target.value = '';
    if (files.length === 0) return;
    await handleImportKyujinFileList(files);
  };

  const handleImportKyujinRawText = async () => {
    const raw = kyujinRawText.trim();
    if (!raw) {
      showToast('⚠️ Vui lòng dán nội dung tin tuyển dụng hoặc danh sách đơn hàng');
      return;
    }
    setIsImportingKyujin(true);
    setKyujinImportProgress({ current: 1, total: 1, label: 'Phân tích văn bản Kyujin' });
    try {
      const token = await getFirebaseIdToken();
      let items: Array<Record<string, unknown>> = [];
      try {
        items = await extractKyujinRawTextViaServer(raw, token);
      } catch {
        items = parseRawKyujinTextFallback(raw, 'Đơn dán văn bản');
      }
      if (items.length === 0) {
        items = parseRawKyujinTextFallback(raw, 'Đơn dán văn bản');
      }
      const entries = mapServerKyujinItemsToEntries(items, 'Đơn dán văn bản');
      if (entries.length > 0) {
        mergeExtractedKyujinEntries(entries);
        setKyujinRawModalOpen(false);
        setKyujinRawText('');
        showToast(`✅ Đã bóc tách và lưu ${entries.length} đơn tuyển dụng từ văn bản!`);
      } else {
        showToast('⚠️ Không bóc tách được đơn tuyển dụng nào từ nội dung trên');
      }
    } finally {
      setIsImportingKyujin(false);
      setKyujinImportProgress(null);
    }
  };

  // ==========================================================================
  // CANDIDATE CARD RENDERER (HIGH DENSITY TECH - VARIATION 3)
  // ==========================================================================
  const renderCandidateCard = (person: Candidate) => {
    const isSchool = Boolean(person._isSchool || person.channel === 'school');
    const mendanInfo = extractNormalizedMendanInfo(person);
    const missingItems = getMissingInfoForCandidate(person);
    const matchEval = evaluateCandidateKyujinMatches(person, kyujins, uiLang);
    const matchingKyujins = matchEval.matches;
    const isJobMatchExpanded = Boolean(expandedJobMatchIds[person.id]);
    const visibleMatches = isJobMatchExpanded ? matchingKyujins : matchingKyujins.slice(0, 2);
    const proposedComp = getEffectiveProposedCompany(person);
    const declineReason = extractDeclineReason(person);
    const displayName = getCandidateDisplayName(person, uiLang);
    const now = new Date();
    const todayIso = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(
      now.getDate()
    ).padStart(2, '0')}`;
    const isContactedToday = String(person.lastContactDate || '').trim() === todayIso;
    const effectiveSchoolName = getEffectiveCandidateSchoolName(person);
    const effectiveGradDate = getEffectiveCandidateGraduationDate(person);
    const effectiveGradDisplay = formatGraduationDateDisplay(effectiveGradDate);

    return (
      <div
        key={person.id}
        className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] transition-colors hover:border-[#CBD5E1]"
      >
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <div className="flex flex-wrap items-center gap-2">
              {person.kintoneId && (
                <span className="rounded border border-blue-200 bg-blue-50 px-1.5 py-0.5 font-mono text-[10px] font-bold text-blue-700">
                  {person.kintoneId}
                </span>
              )}
              <span className="text-base font-semibold tracking-tight text-[#0F172A]">
                {displayName}
              </span>
              {person.fbName && !isInvalidDisplayName(person.fbName) && person.fbName !== displayName && (
                <span className="font-mono text-[11px] font-medium text-sky-700">
                  FB: {person.fbName}
                </span>
              )}
              <select
                value={
                  isSchool
                    ? 'school'
                    : person.channel === 'company'
                    ? 'company'
                    : person.channel === 'line'
                    ? 'line'
                    : person.channel === 'pt'
                    ? 'pt'
                    : person.channel === 'other'
                    ? 'other'
                    : 'personal'
                }
                onChange={(e) =>
                  handleQuickChannelChange(person, e.target.value as ChannelType)
                }
                title={t.quickChannelTitle}
                className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[10px] font-semibold text-[#475569] hover:border-[#16A34A] hover:text-[#0F172A] focus:border-[#16A34A] focus:outline-none cursor-pointer"
              >
                <option value="personal">{t.channelPersonal}</option>
                <option value="company">{t.channelCompany}</option>
                <option value="line">{t.channelLine}</option>
                <option value="pt">{t.channelPt}</option>
                <option value="other">{t.channelOther}</option>
                <option value="school">{t.channelSchool}</option>
              </select>
              <button
                type="button"
                onClick={() => handleToggleFbPersonalVsCompany(person, isSchool)}
                title={
                  uiLang === 'jp'
                    ? 'FB個人 ⇄ FB会社公式 を1クリックで切替'
                    : 'Đổi nhanh 1-click giữa FB Cá nhân ⇄ FB Công ty'
                }
                className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
              >
                ↔️ {person.channel === 'company' ? 'FB会社→個人' : 'FB個人→会社'}
              </button>
              <select
                aria-label={uiLang === 'jp' ? '連絡窓口区分' : 'Phân loại đầu mối liên hệ'}
                value={person.contactChannelType || 'self'}
                onChange={(e) =>
                  handleUpdateContactChannelType(
                    person,
                    isSchool,
                    e.target.value as ContactChannelType
                  )
                }
                className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-1.5 py-0.5 text-[10px] font-semibold text-[#334155] focus:border-[#16A34A] focus:outline-none cursor-pointer"
              >
                <option value="self">👤 {uiLang === 'jp' ? '本人' : 'Chính chủ'}</option>
                <option value="friend_free">
                  👥 {uiLang === 'jp' ? '友人・知人経由（紹介料なし）' : 'Qua bạn bè (0đ)'}
                </option>
                <option value="third_party_paid">
                  🤝 {uiLang === 'jp' ? '外部紹介・第三者（紹介料あり）' : 'Giới thiệu ngoài (Có phí)'}
                </option>
              </select>
              {person.contactChannelType === 'friend_free' && (
                <>
                  <span className="rounded border border-indigo-200 bg-indigo-50 px-1.5 py-0.5 text-[10px] font-semibold text-indigo-800">
                    👥 {uiLang === 'jp' ? '窓口' : 'Đầu mối'}: {person.proxyContactName || (uiLang === 'jp' ? '友人・知人' : 'Bạn bè')}
                  </span>
                  <button
                    type="button"
                    onClick={() => handleUpdateContactChannelType(person, isSchool, 'self')}
                    className="rounded border border-emerald-300 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-800 hover:bg-emerald-100 cursor-pointer"
                  >
                    👤 本人連絡へ切替
                  </button>
                </>
              )}
              {person.contactChannelType === 'third_party_paid' && (
                <span className="rounded border border-amber-300 bg-amber-50 px-1.5 py-0.5 text-[10px] font-semibold text-amber-900">
                  🤝 {person.proxyContactName || (uiLang === 'jp' ? '外部紹介' : 'Đối tác')}{' '}
                  {person.referralFeeNote ? `(${person.referralFeeNote})` : ''}
                </span>
              )}
              {(() => {
                const confirmedPref = extractConfirmedResidencePrefecture(person.address);
                if (!confirmedPref) return null;
                return (
                  <span className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-800">
                    📍 {confirmedPref}在住
                  </span>
                );
              })()}
              {person.channel === 'pt' && person.ptPartnerName && (
                <span className="rounded border border-purple-200 bg-purple-50 px-1.5 py-0.5 text-[10px] font-semibold text-purple-800">
                  🤝 PT: {person.ptPartnerName}
                </span>
              )}
              {isContactedToday ? (
                <span className="rounded bg-emerald-50 border border-emerald-200 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-emerald-700 tabular-nums">
                  {t.contactedPrefix} {todayIso}
                </span>
              ) : (
                person.lastContactDate && (
                  <span className="font-mono text-[10px] text-[#64748B] tabular-nums">
                    {t.lastContactPrefix} {person.lastContactDate}
                  </span>
                )
              )}
              {(person.contactAttemptCount || 0) > 0 && (
                <span
                  className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-bold tabular-nums ${
                    (person.contactAttemptCount || 0) >= 3
                      ? 'border-rose-300 bg-rose-50 text-rose-700'
                      : 'border-slate-200 bg-slate-50 text-slate-700'
                  }`}
                >
                  📞 {person.contactAttemptCount}
                  {uiLang === 'jp' ? '回連絡済' : ' lần liên hệ'}
                </span>
              )}
              {proposedComp && (
                <span
                  className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-semibold ${
                    isActualProposedRecord(person)
                      ? 'border-sky-200 bg-sky-50 text-sky-700'
                      : 'border-amber-200 bg-amber-50 text-amber-800'
                  }`}
                >
                  {isActualProposedRecord(person)
                    ? `${t.proposedPrefix} ${proposedComp}`
                    : `${t.proposedCandidateBadge} ${proposedComp}`}
                </span>
              )}
              {person.proposalDate && (
                <span className="rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-slate-700 tabular-nums">
                  📤 {t.proposalDateLabel}: {person.proposalDate}
                </span>
              )}
              {person.residenceCardNumber && (
                <span className="rounded border border-slate-300 bg-slate-50 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#0F172A]">
                  🪪 {person.residenceCardNumber}
                </span>
              )}
              {(() => {
                const visaMeta = getVisaExpiryBadgeMeta(person.visaExpiry, uiLang);
                if (!visaMeta.isUrgent) return null;
                return (
                  <span
                    className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-bold tabular-nums ${
                      visaMeta.isExpired || visaMeta.daysLeft <= 30
                        ? 'border-rose-300 bg-rose-50 text-rose-700'
                        : 'border-amber-300 bg-amber-50 text-amber-800'
                    }`}
                  >
                    {visaMeta.label}
                  </span>
                );
              })()}
              {isStale7DayProposal(person) && (
                <span className="rounded border border-rose-300 bg-rose-50 px-1.5 py-0.5 font-mono text-[10px] font-bold text-rose-700">
                  {t.stale7DaysBadge}
                </span>
              )}
              {person.replyPersonalityInsight && (
                <span
                  className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-bold ${
                    person.replyPersonalityInsight.riskLevel === 'high'
                      ? 'border-rose-300 bg-rose-50 text-rose-700'
                      : person.replyPersonalityInsight.riskLevel === 'medium'
                      ? 'border-amber-300 bg-amber-50 text-amber-800'
                      : 'border-emerald-300 bg-emerald-50 text-emerald-700'
                  }`}
                  title={
                    uiLang === 'jp'
                      ? person.replyPersonalityInsight.criteria4Advice.approachJa
                      : person.replyPersonalityInsight.criteria4Advice.approachVi
                  }
                >
                  🧠{' '}
                  {uiLang === 'jp'
                    ? person.replyPersonalityInsight.personalityTypeJa
                    : person.replyPersonalityInsight.personalityTypeVi}
                </span>
              )}
            </div>
            <div className="mt-1 flex flex-wrap items-center gap-1.5 font-mono text-[10px] font-semibold uppercase tracking-wider">
              <span
                className={`rounded px-1.5 py-0.5 ${
                  person.progressStatus === '内定辞退'
                    ? 'border border-orange-300 bg-orange-50 text-orange-800'
                    : PROPOSED_NAITEI_STATUSES.includes(person.progressStatus || '')
                    ? 'border border-emerald-200 bg-emerald-50 text-emerald-700'
                    : PROPOSED_FAILED_STATUSES.includes(person.progressStatus || '')
                    ? 'border border-violet-200 bg-violet-50 text-violet-800'
                    : PROPOSED_JITAI_STATUSES.includes(person.progressStatus || '')
                    ? 'border border-rose-200 bg-rose-50 text-rose-700'
                    : 'text-emerald-700'
                }`}
              >
                {t.statusPrefix} {person.progressStatus || '新規相談'}
              </span>
              {(effectiveSchoolName || effectiveGradDisplay) && (
                <span className="inline-flex items-center gap-1 rounded border border-indigo-200 bg-indigo-50 px-2 py-0.5 font-sans text-[11px] font-bold text-indigo-800 normal-case tracking-normal">
                  🏫 {effectiveSchoolName || (uiLang === 'jp' ? '学校未設定' : 'Chưa rõ trường')}
                  {effectiveGradDisplay ? ` · 🎓 ${effectiveGradDisplay}` : ''}
                </span>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <select
              value={person.progressStatus || '新規相談'}
              onChange={(e) => handleStatusTransitionRequest(person, isSchool, e.target.value)}
              title={t.quickStatusTitle}
              className={`rounded-md border px-2.5 py-1.5 text-[11px] font-semibold focus:border-[#16A34A] focus:outline-none whitespace-nowrap shrink-0 cursor-pointer ${
                person.progressStatus === '内定辞退'
                  ? 'border-orange-300 bg-orange-50 text-orange-800'
                  : PROPOSED_NAITEI_STATUSES.includes(person.progressStatus || '')
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                  : PROPOSED_FAILED_STATUSES.includes(person.progressStatus || '')
                  ? 'border-violet-200 bg-violet-50 text-violet-800'
                  : PROPOSED_JITAI_STATUSES.includes(person.progressStatus || '')
                  ? 'border-rose-200 bg-rose-50 text-rose-700'
                  : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#0F172A]'
              }`}
            >
              {PROGRESS_STATUSES.map((st) => (
                <option key={st} value={st}>
                  {st}
                </option>
              ))}
            </select>

            {(() => {
              const postIv = assessPostInterviewOverdue24h(person);
              if (!postIv.isOverdue) return null;
              return (
                <div className="flex flex-wrap items-center gap-1 rounded-md border border-amber-300 bg-amber-50 px-2 py-1">
                  <span className="text-[10px] font-bold text-amber-900 whitespace-nowrap">
                    ⚠️ 面接結果未入力
                  </span>
                  <button
                    type="button"
                    onClick={() => handleStatusTransitionRequest(person, isSchool, '内定')}
                    className="rounded border border-emerald-300 bg-emerald-600 px-1.5 py-0.5 text-[10px] font-bold text-white hover:bg-emerald-700 cursor-pointer"
                  >
                    🎉 内定
                  </button>
                  {person.progressStatus === '1次面接予定' && (
                    <button
                      type="button"
                      onClick={() =>
                        handleStatusTransitionRequest(person, isSchool, '2次面接予定')
                      }
                      className="rounded border border-sky-300 bg-white px-1.5 py-0.5 text-[10px] font-bold text-sky-800 hover:bg-sky-50 cursor-pointer"
                    >
                      ➡️ 2次面接
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => handleStatusTransitionRequest(person, isSchool, '不合格')}
                    className="rounded border border-rose-300 bg-white px-1.5 py-0.5 text-[10px] font-bold text-rose-700 hover:bg-rose-50 cursor-pointer"
                  >
                    ❌ 不合格
                  </button>
                </div>
              );
            })()}

            {drawerCandidateId !== person.id && (
              <button
                type="button"
                onClick={() =>
                  setQuickReplyExpandedCardId((prev) => (prev === person.id ? null : person.id))
                }
                className="rounded-md border border-indigo-200 bg-indigo-50 px-2 py-1.5 text-[11px] font-semibold text-indigo-800 hover:bg-indigo-100 whitespace-nowrap shrink-0 cursor-pointer"
                title={
                  uiLang === 'jp'
                    ? '候補者の返信から氏名(英大文字)・生年月日・電話・エリア・入社時期を自動入力'
                    : 'Dán tin nhắn phản hồi để tự điền họ tên IN HOA, ngày sinh, SĐT, khu vực, ngày vào làm'
                }
              >
                ⚡ {uiLang === 'jp' ? '返信自動入力' : 'Điền nhanh tin nhắn'}
              </button>
            )}

            <button
              type="button"
              onClick={() => handleMarkContactedToday(person, isSchool)}
              className={`rounded-md border px-2.5 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                isContactedToday
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                  : 'border-[#E2E8F0] bg-white text-[#475569] hover:border-[#CBD5E1] hover:bg-[#F8FAFC] hover:text-[#0F172A]'
              }`}
            >
              {isContactedToday ? t.contactedTodayBtn : t.markContactedTodayBtn}
            </button>

            {(person.contactAttemptCount || 0) >= 3 &&
              ![...PROPOSED_NAITEI_STATUSES, ...PROPOSED_JITAI_STATUSES].includes(
                person.progressStatus || ''
              ) && (
                <>
                  <button
                    type="button"
                    onClick={() => handleQuickClearContactBadge(person, isSchool)}
                    title={
                      uiLang === 'jp'
                        ? '連絡済に更新・不通解除 / Đánh dấu Đã liên lạc'
                        : 'Đánh dấu Đã liên lạc & xóa cảnh báo không phản hồi'
                    }
                    className="rounded-md border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    💬 {uiLang === 'jp' ? '連絡済 (📵解除)' : 'Đã liên lạc'}
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      const targetNoRespStatus = hasSpecificProposedCompany(person)
                        ? '辞退・終了（連絡不通）'
                        : '相談終了・未推薦（相談段階見送り）';
                      handleQuickStatusChange(person.id, isSchool, targetNoRespStatus);
                      setReplyModal({ person, scenario: 'no_response_close' });
                    }}
                    className="rounded-md border border-rose-300 bg-rose-50 px-2.5 py-1.5 text-[11px] font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    {uiLang === 'jp'
                      ? '📵 連絡不通・終了＆案内文'
                      : '📵 Đóng mất liên lạc & Gửi tin'}
                  </button>
                </>
              )}

            {PROPOSED_NAITEI_STATUSES.includes(person.progressStatus || '') && (
              <button
                type="button"
                onClick={() => handleTransferCandidateToWeeklyFollowup(person, isSchool)}
                title={
                  uiLang === 'jp'
                    ? '支援中特定技能一覧へ移行 / Chuyển sang đang shien'
                    : 'Chuyển sang danh sách Tokutei đang shien'
                }
                className={`rounded-md border px-2.5 py-1.5 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
                  person.movedToWeeklyFollowupId
                    ? 'border-teal-300 bg-teal-50 text-teal-800 hover:bg-teal-100'
                    : 'border-emerald-500 bg-emerald-600 text-white hover:bg-emerald-700'
                }`}
              >
                {person.movedToWeeklyFollowupId
                  ? uiLang === 'jp'
                    ? '✅ 支援中連携済・再同期'
                    : '✅ Đang shien (Đồng bộ lại)'
                  : uiLang === 'jp'
                  ? '🚀 支援中リストへ移行'
                  : '🚀 Chuyển sang đang shien'}
              </button>
            )}

            {['企業提案中', '書類選考中', '面接調整中', '結果待ち'].includes(
              person.progressStatus || ''
            ) && (
              <div className="inline-flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => openEigyoFollowUpModal(person)}
                  title={
                    uiLang === 'jp'
                      ? '営業確認メッセージ作成 / Hỏi tiến độ Eigyo'
                      : 'Soạn tin nhắn hỏi tiến độ Eigyo'
                  }
                  className="rounded-md border border-sky-300 bg-sky-50 px-2.5 py-1.5 text-[11px] font-semibold text-sky-800 hover:bg-sky-100 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  {uiLang === 'jp' ? '📋 営業確認・作成' : '📋 Hỏi tiến độ Eigyo'}
                </button>
                {(() => {
                  const logs = Array.isArray(person.eigyoFollowUps) ? person.eigyoFollowUps : [];
                  const wDays = getProposedWaitingDays(person);
                  if (logs.length >= 1) {
                    const last = logs[logs.length - 1];
                    const mmdd = String(last?.date || '').slice(5, 10).replace('-', '/') || '--/--';
                    return (
                      <span className="inline-flex items-center rounded border border-indigo-200 bg-indigo-50 px-2 py-1 font-mono text-[10px] font-bold text-indigo-800 whitespace-nowrap">
                        🔔 営業催促: {logs.length}回（最終 {mmdd}）
                      </span>
                    );
                  }
                  if (wDays !== null && wDays > 5) {
                    return (
                      <span className="inline-flex items-center rounded border border-amber-300 bg-amber-50 px-2 py-1 font-mono text-[10px] font-bold text-amber-800 whitespace-nowrap">
                        ⚠️ 営業未催促（{wDays}日経過）
                      </span>
                    );
                  }
                  return (
                    <span className="inline-flex items-center rounded border border-slate-200 bg-slate-50 px-2 py-1 font-mono text-[10px] font-semibold text-slate-600 whitespace-nowrap">
                      営業催促: 0回
                    </span>
                  );
                })()}
              </div>
            )}

            <button
              type="button"
              onClick={() =>
                setReplyModal({
                  person,
                  scenario: missingItems.length > 0 ? 'first_mendan' : 'recommend_job',
                })
              }
              className="rounded-md bg-[#16A34A] px-3 py-1.5 text-[11px] font-semibold text-white transition-colors hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
            >
              {t.suggestReplyBtn}
            </button>

            <button
              type="button"
              onClick={() => setReplyDiagCandidate({ person, isSchool })}
              className="inline-flex items-center gap-1 rounded-md border border-violet-300 bg-violet-50 px-2.5 py-1.5 text-[11px] font-semibold text-violet-800 hover:bg-violet-100 whitespace-nowrap shrink-0 cursor-pointer"
              title={
                uiLang === 'jp'
                  ? '候補者の返信パターン・性格・内定辞退リスクを診断'
                  : 'Phân tích tính cách & độ quyết tâm qua tin nhắn ứng viên'
              }
            >
              <Brain className="h-3 w-3" aria-hidden="true" />
              {uiLang === 'jp'
                ? '🧠 返信から性格・志望度を分析'
                : '🧠 Phân tích tính cách'}
            </button>

            {(() => {
              const hasSavedCv = Boolean(person.savedRirekisho?.draft);
              return (
                <button
                  type="button"
                  onClick={() => openRirekishoModalForCandidate(person)}
                  className={`inline-flex items-center gap-1 rounded-md border px-3 py-1.5 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer transition-colors ${
                    hasSavedCv
                      ? 'border-emerald-300 bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                      : 'border-[#E2E8F0] bg-white text-[#0F172A] hover:border-[#CBD5E1] hover:bg-[#F8FAFC]'
                  }`}
                  title={
                    hasSavedCv && person.savedRirekisho?.updatedAt
                      ? `${t.editSavedRirekishoBtn} (${person.savedRirekisho.updatedAt
                          .slice(0, 16)
                          .replace('T', ' ')})`
                      : t.createRirekishoBtn
                  }
                >
                  {hasSavedCv ? `✅ ${t.editSavedRirekishoBtn}` : t.createRirekishoBtn}
                </button>
              );
            })()}

            <button
              type="button"
              onClick={() => setEigyoProposalModal({ person, isSchool })}
              title={
                uiLang === 'jp'
                  ? '企業指定提案・フリー人材提案の定型文を作成＆コピー'
                  : 'Tạo & xem trước tin nhắn tiến cử gửi Eigyo (Công ty chỉ định / Free Jinzai)'
              }
              className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
            >
              📨 営業提案
            </button>

            {PROPOSED_FAILED_STATUSES.includes(person.progressStatus || '') && (
              <button
                type="button"
                onClick={() => setFailureNoticeModal(person)}
                title={
                  uiLang === 'jp'
                    ? '書類選考・企業面接の不合格連絡文を作成してコピー'
                    : 'Soạn tin nhắn báo kết quả Trượt (hồ sơ / phỏng vấn) để gửi giữ chân ứng viên'
                }
                className="inline-flex items-center gap-1 rounded-md border border-rose-300 bg-rose-50 px-2.5 py-1.5 text-[11px] font-semibold text-rose-800 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
              >
                💬 不合格連絡作成
              </button>
            )}

            <button
              type="button"
              onClick={() => setDrawerNyukanModal({ isOpen: true, candidate: person })}
              className="inline-flex items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 py-1.5 text-[11px] font-semibold text-indigo-800 hover:bg-indigo-100 whitespace-nowrap shrink-0 cursor-pointer"
              title={
                uiLang === 'jp'
                  ? '参考様式第3-1-1号（契約変更届）＆ 1-6別紙を作成'
                  : 'Tạo Giấy báo đổi hợp đồng (3-1-1号) & Phụ lục 1-6別紙'
              }
            >
              <FileText className="h-3 w-3" aria-hidden="true" />
              📝 契約変更届 (3-1-1号) &amp; 1-6別紙
            </button>

            <button
              type="button"
              disabled={syncingCalendarId === person.id}
              onClick={() => requestSyncCandidateCalendar(person)}
              className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50 ${
                person.googleCalendarEventId
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-700 hover:bg-emerald-100'
                  : 'border-[#E2E8F0] bg-white text-[#475569] hover:border-emerald-300 hover:text-emerald-700'
              }`}
              title={
                person.googleCalendarEventId
                  ? t.syncCalendarTitleSynced
                  : t.syncCalendarTitleNew
              }
            >
              <Calendar className="h-3 w-3" aria-hidden="true" />
              {syncingCalendarId === person.id
                ? t.syncingCalendarBtn
                : person.googleCalendarEventId
                ? t.syncedCalendarBtn
                : t.syncCalendarBtn}
            </button>

            {(() => {
              const fbMessengerUrl = getSafeFacebookMessengerUrl(person);
              if (fbMessengerUrl) {
                return (
                  <a
                    href={fbMessengerUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1 rounded-md border border-sky-200 bg-sky-50 px-2.5 py-1.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap shrink-0"
                    title={t.openMessengerBtn}
                  >
                    <MessageCircle className="h-3 w-3" aria-hidden="true" />
                    {t.openMessengerBtn}
                  </a>
                );
              }
              if (person.fbSenderId) {
                return (
                  <a
                    href="https://business.facebook.com/latest/inbox/all"
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1 rounded-md border border-sky-200 bg-sky-50 px-2.5 py-1.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap shrink-0"
                    title={`Meta Business (Sender ID: ${person.fbSenderId})`}
                  >
                    <MessageCircle className="h-3 w-3" aria-hidden="true" />
                    {t.fbInboxBtn}
                  </a>
                );
              }
              return null;
            })()}

            {person.googleCalendarEventId &&
              isValidGoogleCalendarUrl(person.googleCalendarEventLink) && (
                <a
                  href={person.googleCalendarEventLink}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-white px-2 py-1.5 text-[11px] font-semibold text-[#0F172A] hover:border-emerald-300 hover:text-emerald-700 whitespace-nowrap shrink-0"
                  title={t.openCalendarBtn}
                >
                  <ExternalLink className="h-3 w-3" aria-hidden="true" />
                  {t.openCalendarBtn}
                </a>
              )}

            <button
              type="button"
              onClick={() =>
                setEditingPerson({
                  data: {
                    ...person,
                    schoolName: effectiveSchoolName || person.schoolName || '',
                    graduationDate: effectiveGradDate || person.graduationDate || '',
                  },
                  isSchool,
                  isNew: false,
                })
              }
              className="rounded-md border border-[#E2E8F0] bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#475569] hover:border-[#CBD5E1] hover:bg-[#F8FAFC] hover:text-[#0F172A] whitespace-nowrap shrink-0 cursor-pointer"
            >
              {t.editBtn}
            </button>

            <button
              type="button"
              onClick={() => handleDeletePerson(person.id, isSchool)}
              className="rounded-md border border-rose-200 bg-rose-50 px-2.5 py-1.5 text-[11px] font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
            >
              {t.deleteBtn}
            </button>
          </div>
        </div>

        {/* Reply Queue Status & 1-Click Triage Strip */}
        {(() => {
          const queueStatus = getEffectiveReplyQueueStatus(person);
          const sentCount = person.sendAttemptCount || 0;
          const waitingDays = queueStatus === 'waiting_reply' ? getWaitingReplyDays(person, todayIso) : 0;
          const hasProposed = hasSpecificProposedCompany(person);
          const isProspection10Days = (() => {
            if (person.progressStatus !== 'オーダー開拓中（希望条件マッチ待ち）') return false;
            const refStr = String(person.lastContactDate || person.updatedAt || '').slice(0, 10);
            const refTs = parseFlexibleDateToTimestamp(refStr, now.getFullYear());
            const todayTs = parseFlexibleDateToTimestamp(todayIso, now.getFullYear());
            return refTs > 0 && todayTs > 0 && Math.floor((todayTs - refTs) / 86400000) >= 10;
          })();
          const isPausedWithReminder = Boolean(person.resumeReminderDate);

          return (
            <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2 rounded-md border border-slate-200 bg-slate-50/70 px-2.5 py-1.5">
              <div className="flex flex-wrap items-center gap-1.5">
                {queueStatus === 'replied' && (
                  <span className="inline-flex items-center rounded border border-rose-300 bg-rose-50 px-2 py-0.5 text-[10px] font-bold text-rose-800">
                    🔥 {uiLang === 'jp' ? '返信あり（要対応）' : 'Đã phản hồi (Ưu tiên xử lý)'}
                  </span>
                )}
                {queueStatus === 'unsent' && (
                  <span className="inline-flex items-center rounded border border-amber-300 bg-amber-50 px-2 py-0.5 text-[10px] font-bold text-amber-800">
                    🆕 {uiLang === 'jp' ? '未送信・未連絡' : 'Chưa nhắn / Chưa liên hệ'}
                  </span>
                )}
                {queueStatus === 'waiting_reply' && (
                  <span className="inline-flex items-center rounded border border-sky-200 bg-sky-50 px-2 py-0.5 text-[10px] font-bold text-sky-800">
                    📤{' '}
                    {uiLang === 'jp'
                      ? `送信${Math.max(1, sentCount)}回・返信待ち`
                      : `Đã gửi ${Math.max(1, sentCount)} lần · Chờ phản hồi`}
                  </span>
                )}
                {queueStatus === 'waiting_reply' && waitingDays >= 3 && (
                  <span className="inline-flex items-center rounded border border-orange-300 bg-orange-50 px-2 py-0.5 text-[10px] font-bold text-orange-800">
                    ⏰{' '}
                    {uiLang === 'jp'
                      ? `未返信${waitingDays}日経過・再連絡`
                      : `Chưa trả lời ${waitingDays} ngày · Nhắn lại`}
                  </span>
                )}
                {isPausedWithReminder && (
                  <span className="inline-flex items-center rounded border border-indigo-200 bg-indigo-50 px-2 py-0.5 font-mono text-[10px] font-bold text-indigo-800">
                    📅 {uiLang === 'jp' ? '再開予定:' : 'Hẹn liên lạc lại:'} {person.resumeReminderDate}
                  </span>
                )}
                {isProspection10Days && (
                  <span className="inline-flex items-center rounded border border-teal-300 bg-teal-50 px-2 py-0.5 text-[10px] font-bold text-teal-800">
                    📅 {uiLang === 'jp' ? '開拓中10日経過・近況伺い' : 'Đang khai thác >10 ngày · Hỏi thăm'}
                  </span>
                )}
                <button
                  type="button"
                  onClick={() => handleMarkReplyQueueStatus(person, isSchool, 'replied')}
                  className={`rounded border px-2 py-0.5 text-[10px] font-semibold cursor-pointer ${
                    queueStatus === 'replied'
                      ? 'border-rose-400 bg-rose-600 text-white'
                      : 'border-rose-200 bg-white text-rose-700 hover:bg-rose-50'
                  }`}
                >
                  💬 {uiLang === 'jp' ? '返信あり' : 'Đã trả lời'}
                </button>
                <button
                  type="button"
                  onClick={() => handleMarkReplyQueueStatus(person, isSchool, 'waiting_reply')}
                  className={`rounded border px-2 py-0.5 text-[10px] font-semibold cursor-pointer ${
                    queueStatus === 'waiting_reply'
                      ? 'border-sky-500 bg-sky-600 text-white'
                      : 'border-sky-200 bg-white text-sky-700 hover:bg-sky-50'
                  }`}
                >
                  📤 {uiLang === 'jp' ? '送信済（返信待ち）' : 'Đã gửi (Chờ TL)'}
                </button>
                {sentCount >= 2 && queueStatus !== 'replied' && (
                  <>
                    <button
                      type="button"
                      onClick={() =>
                        handleOneClickTriageStatus(
                          person,
                          isSchool,
                          hasProposed
                            ? '辞退・終了（連絡不通）'
                            : '相談終了・未推薦（相談段階見送り）'
                        )
                      }
                      className="rounded border border-rose-300 bg-rose-50 px-2 py-0.5 text-[10px] font-bold text-rose-800 hover:bg-rose-100 cursor-pointer"
                    >
                      📵 {uiLang === 'jp' ? '連絡不通' : 'Mất liên lạc'}
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        handleOneClickTriageStatus(person, isSchool, 'アカウント紛失・連絡不可')
                      }
                      className="rounded border border-slate-300 bg-slate-100 px-2 py-0.5 text-[10px] font-bold text-slate-800 hover:bg-slate-200 cursor-pointer"
                    >
                      🔒 {uiLang === 'jp' ? 'アカウント紛失' : 'Mất tài khoản'}
                    </button>
                  </>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-1">
                <button
                  type="button"
                  onClick={() =>
                    setExamReminderPrompt({
                      personId: person.id,
                      isSchool,
                      candidateName: getCandidateDisplayName(person, uiLang),
                      resumeReminderDate: person.resumeReminderDate || '',
                      note: '',
                    })
                  }
                  className="rounded border border-indigo-200 bg-white px-2 py-0.5 text-[10px] font-semibold text-indigo-800 hover:bg-indigo-50 cursor-pointer"
                >
                  ⏸️ {uiLang === 'jp' ? '試験・資格待ち' : 'Chờ thi/chứng chỉ'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleOneClickTriageStatus(person, isSchool, '他社内定・支援終了')
                  }
                  className="rounded border border-amber-200 bg-white px-2 py-0.5 text-[10px] font-semibold text-amber-800 hover:bg-amber-50 cursor-pointer"
                >
                  🎉 {uiLang === 'jp' ? '他社決定' : 'Đã chốt bên khác'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleOneClickTriageStatus(
                      person,
                      isSchool,
                      'オーダー開拓中（希望条件マッチ待ち）'
                    )
                  }
                  className="rounded border border-teal-200 bg-white px-2 py-0.5 text-[10px] font-semibold text-teal-800 hover:bg-teal-50 cursor-pointer"
                >
                  🔍 {uiLang === 'jp' ? 'オーダー開拓へ' : 'Đưa vào tìm job'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleOneClickTriageStatus(person, isSchool, '連絡不要・本人連絡待ち')
                  }
                  className="rounded border border-slate-200 bg-white px-2 py-0.5 text-[10px] font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
                >
                  💤 {uiLang === 'jp' ? '本人連絡待ち' : 'Chờ tự liên lạc'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    handleOneClickTriageStatus(person, isSchool, 'アカウント紛失・連絡不可')
                  }
                  className="rounded border border-slate-200 bg-white px-2 py-0.5 text-[10px] font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
                >
                  🔒 {uiLang === 'jp' ? 'アカウント紛失' : 'Mất FB'}
                </button>
                {!hasProposed ? (
                  <button
                    type="button"
                    onClick={() =>
                      handleOneClickTriageStatus(
                        person,
                        isSchool,
                        '相談終了・未推薦（相談段階見送り）'
                      )
                    }
                    className="rounded border border-slate-300 bg-white px-2 py-0.5 text-[10px] font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
                  >
                    🗂️ {uiLang === 'jp' ? '相談終了（未推薦）' : 'Dừng tư vấn (Chưa GT)'}
                  </button>
                ) : (
                  <button
                    type="button"
                    onClick={() =>
                      handleOneClickTriageStatus(person, isSchool, '辞退（別案件希望・継続）')
                    }
                    className="rounded border border-rose-200 bg-white px-2 py-0.5 text-[10px] font-semibold text-rose-700 hover:bg-rose-50 cursor-pointer"
                  >
                    🔄 {uiLang === 'jp' ? '辞退・別案件へ' : 'Từ chối/Đổi job'}
                  </button>
                )}
              </div>
            </div>
          );
        })()}

        {/* Quick Reply Auto-Parser Box inside 詳細 Drawer or expanded card */}
        {(drawerCandidateId === person.id || quickReplyExpandedCardId === person.id) && (
          <div className="mt-3 rounded-lg border border-indigo-200 bg-indigo-50/60 p-3">
            <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
              <div className="text-[11px] font-bold text-indigo-950">
                ⚡{' '}
                {uiLang === 'jp'
                  ? '候補者返信テキスト自動入力（本名英字大文字・生年月日・電話・希望エリア・入社時期）'
                  : 'Tự động điền từ tin nhắn ứng viên (Tên IN HOA không dấu · Ngày sinh · SĐT · Khu vực · Ngày vào làm)'}
              </div>
              {drawerCandidateId !== person.id && (
                <button
                  type="button"
                  onClick={() => setQuickReplyExpandedCardId(null)}
                  className="text-[10px] font-semibold text-indigo-700 hover:underline cursor-pointer"
                >
                  {t.close}
                </button>
              )}
            </div>
            <textarea
              rows={2}
              value={drawerQuickReplyText}
              onChange={(e) => setDrawerQuickReplyText(e.target.value)}
              placeholder={
                uiLang === 'jp'
                  ? '例：Nguyễn Thị Hoa / 1999/05/12 / 080-1234-5678 / 埼玉県 / 4月入社希望'
                  : 'VD: Nguyễn Thị Hoa / 12/05/1999 / 080-1234-5678 / Saitama / Tháng 4/2026...'
              }
              className="w-full rounded-md border border-indigo-200 bg-white px-2.5 py-1.5 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-indigo-500 focus:outline-none"
            />
            <div className="mt-2 flex flex-wrap items-center justify-between gap-2">
              <span className="text-[10px] text-indigo-800">
                {uiLang === 'jp'
                  ? '※ 氏名を自動で英字大文字に変換し、「[本名未登録...]」メモを自動削除します'
                  : '※ Tự động chuyển tên sang IN HOA không dấu & xóa thẻ ghi chú "[Chưa có họ tên khai sinh...]"'}
              </span>
              <button
                type="button"
                onClick={() => {
                  const ok = handleApplyQuickReplyToCandidate(
                    person,
                    isSchool,
                    drawerQuickReplyText
                  );
                  if (ok) {
                    setDrawerQuickReplyText('');
                    if (drawerCandidateId !== person.id) {
                      setQuickReplyExpandedCardId(null);
                    }
                  }
                }}
                className="rounded-md bg-indigo-600 px-3 py-1 text-[11px] font-semibold text-white hover:bg-indigo-700 whitespace-nowrap cursor-pointer"
              >
                ⚡ {uiLang === 'jp' ? '自動解析して反映' : 'Tự động trích xuất & Lưu'}
              </button>
            </div>
          </div>
        )}

        {/* Inline School Name & Graduation Editor inside 詳細 Drawer */}
        {drawerCandidateId === person.id &&
          (isSchool || Boolean(effectiveSchoolName) || Boolean(effectiveGradDate)) && (
            <div className="mt-3 rounded-lg border border-indigo-200 bg-indigo-50/50 p-3">
              <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                <div className="text-[11px] font-bold text-indigo-950">
                  🏫{' '}
                  {uiLang === 'jp'
                    ? '日本語学校名・卒業予定（直接選択／編集）'
                    : 'Trường tiếng Nhật & Dự kiến tốt nghiệp (Chọn / Sửa trực tiếp)'}
                </div>
                {!person.schoolName && effectiveSchoolName && (
                  <span className="rounded border border-indigo-200 bg-white px-1.5 py-0.5 text-[10px] font-semibold text-indigo-700">
                    ✨ {uiLang === 'jp' ? 'メモから自動抽出済' : 'Đã tự trích xuất từ ghi chú'}
                  </span>
                )}
              </div>
              <div className="grid grid-cols-1 gap-2 sm:grid-cols-12">
                <div className="sm:col-span-5">
                  <select
                    aria-label={uiLang === 'jp' ? '既存学校から選択' : 'Chọn từ danh sách trường'}
                    value={
                      allKnownSchoolSuggestions.includes(drawerSchoolNameDraft)
                        ? drawerSchoolNameDraft
                        : ''
                    }
                    onChange={(e) => {
                      if (e.target.value) setDrawerSchoolNameDraft(e.target.value);
                    }}
                    className="w-full rounded-md border border-indigo-200 bg-white px-2.5 py-1.5 text-xs text-[#0F172A] focus:border-indigo-500 focus:outline-none"
                  >
                    <option value="">
                      {uiLang === 'jp' ? '-- 登録済学校から選択 --' : '-- Chọn nhanh tên trường --'}
                    </option>
                    {allKnownSchoolSuggestions.map((sch) => (
                      <option key={sch} value={sch}>
                        {sch}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="sm:col-span-4">
                  <input
                    type="text"
                    list="known-school-suggestions"
                    value={drawerSchoolNameDraft}
                    onChange={(e) => setDrawerSchoolNameDraft(e.target.value)}
                    placeholder={
                      uiLang === 'jp' ? '学校名を入力（例: JOTO 日本語学校）' : 'Nhập tên trường...'
                    }
                    className="w-full rounded-md border border-indigo-200 bg-white px-2.5 py-1.5 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-indigo-500 focus:outline-none"
                  />
                </div>
                <div className="sm:col-span-3 flex gap-1.5">
                  <input
                    type="text"
                    value={drawerGradDateDraft}
                    onChange={(e) => setDrawerGradDateDraft(e.target.value)}
                    placeholder="2027-03"
                    title={uiLang === 'jp' ? '卒業予定 (例: 2027-03)' : 'Dự kiến tốt nghiệp (VD: 2027-03)'}
                    className="min-w-0 flex-1 rounded-md border border-indigo-200 bg-white px-2 py-1.5 font-mono text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-indigo-500 focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={() =>
                      handleQuickUpdateSchoolInfo(
                        person.id,
                        isSchool,
                        drawerSchoolNameDraft,
                        drawerGradDateDraft
                      )
                    }
                    className="rounded-md bg-indigo-600 px-2.5 py-1.5 text-[11px] font-bold text-white hover:bg-indigo-700 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    💾 {uiLang === 'jp' ? '保存' : 'Lưu'}
                  </button>
                </div>
              </div>
            </div>
          )}

        {/* Structured Key-Value Grid */}
        <div className="mt-3 grid grid-cols-2 gap-3 border-t border-dashed border-[#E2E8F0] pt-3 sm:grid-cols-3 lg:grid-cols-5">
          <div>
            <div className="font-mono text-[10px] font-medium uppercase tracking-wider text-[#64748B]">
              {t.cardLabels.fbName}
            </div>
            <div className="mt-0.5 break-words text-xs font-medium text-[#0F172A]">
              {(!isInvalidDisplayName(person.fbName) ? person.fbName : '') || displayName}
            </div>
          </div>
          <div>
            <div className="font-mono text-[10px] font-medium uppercase tracking-wider text-[#64748B]">
              {t.cardLabels.natVisa}
            </div>
            <div className="mt-0.5 text-xs font-medium text-[#0F172A] tabular-nums">
              {person.nationality || t.cardLabels.unset}
              {person.age ? ` / ${person.age} ${t.cardLabels.ageUnit}` : ''}
            </div>
            {(person.visaStatus || person.previousCompany) && (
              <div className="mt-0.5 text-[11px] text-[#64748B]">
                {[
                  person.visaStatus,
                  person.previousCompany
                    ? `${uiLang === 'jp' ? '前職' : 'Cty cũ'}: ${person.previousCompany}`
                    : '',
                ]
                  .filter(Boolean)
                  .join(' · ')}
              </div>
            )}
          </div>
          <div>
            <div className="font-mono text-[10px] font-medium uppercase tracking-wider text-[#64748B]">
              {t.cardLabels.langCert}
            </div>
            <div className="mt-0.5 font-mono text-xs font-semibold text-emerald-700">
              {person.jlpt || t.cardLabels.unset}
            </div>
            {(person.passedExam || person.japanExperience) && (
              <div className="mt-0.5 text-[11px] text-[#64748B]">
                {[person.japanExperience, person.passedExam].filter(Boolean).join(' · ')}
              </div>
            )}
          </div>
          <div>
            <div className="font-mono text-[10px] font-medium uppercase tracking-wider text-[#64748B]">
              {t.cardLabels.fieldArea}
            </div>
            <div className="mt-0.5 break-words text-xs font-medium text-[#0F172A]">
              {person.desiredIndustry || t.cardLabels.unset}
              {person.desiredArea ? ` (${person.desiredArea})` : ''}
            </div>
          </div>
          <div>
            <div className="font-mono text-[10px] font-medium uppercase tracking-wider text-[#64748B]">
              {person.visaExpiry
                ? t.cardLabels.visaExp
                : mendanInfo.hasMendan
                ? t.cardLabels.mendan
                : t.cardLabels.school}
            </div>
            <div
              className={`mt-0.5 font-mono text-xs font-medium tabular-nums ${
                person.visaExpiry
                  ? 'text-rose-700'
                  : mendanInfo.hasMendan
                  ? 'text-amber-700'
                  : 'text-[#64748B]'
              }`}
            >
              {person.visaExpiry || mendanInfo.dateLabel || effectiveSchoolName || '-'}
            </div>
            {(effectiveSchoolName || effectiveGradDisplay) &&
              (Boolean(person.visaExpiry) || mendanInfo.hasMendan) && (
                <div className="mt-0.5 text-[11px] font-semibold text-indigo-700">
                  🏫 {effectiveSchoolName || '-'}
                  {effectiveGradDisplay ? ` (${effectiveGradDisplay})` : ''}
                </div>
              )}
          </div>
        </div>

        {(person.naiteiCompany || person.expectedJoinDate || person.visaSubmissionDeadline) && (
          <div className="mt-2.5 flex flex-wrap items-center gap-x-4 gap-y-1.5 rounded-md border border-emerald-200 bg-emerald-50/70 px-3 py-2 text-xs">
            <span className="font-mono text-[10px] font-bold uppercase tracking-wider text-emerald-800">
              🎉 {t.drawer.naiteiBannerTitle}:
            </span>
            {person.naiteiCompany && (
              <span className="font-semibold text-[#0F172A]">
                {t.drawer.naiteiComp} {person.naiteiCompany}
              </span>
            )}
            {person.expectedJoinDate && (
              <span className="font-mono font-medium text-emerald-800 tabular-nums">
                {t.drawer.expectedJoin} {person.expectedJoinDate}
              </span>
            )}
            {person.visaSubmissionDeadline && (
              <span className="font-mono font-semibold text-amber-800 tabular-nums">
                {t.drawer.visaDeadline} {person.visaSubmissionDeadline}
              </span>
            )}
          </div>
        )}

        {(person.conversionGoal || person.salaryExpectation) && (
          <div className="mt-2.5 grid grid-cols-1 gap-2 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs sm:grid-cols-2">
            {person.conversionGoal && (
              <div>
                <span className="font-mono text-[10px] font-semibold uppercase text-sky-700">
                  {t.cardLabels.goal}{' '}
                </span>
                <span className="text-[#0F172A]">{person.conversionGoal}</span>
              </div>
            )}
            {person.salaryExpectation && (
              <div>
                <span className="font-mono text-[10px] font-semibold uppercase text-emerald-700">
                  {t.cardLabels.salaryExp}{' '}
                </span>
                <span className="text-[#0F172A]">{person.salaryExpectation}</span>
              </div>
            )}
          </div>
        )}

        {(person.negotiationLog || person.memo) && (
          <div className="mt-2.5 whitespace-pre-line rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2.5 text-xs leading-relaxed text-[#334155]">
            {person.negotiationLog && person.negotiationLog !== person.memo
              ? `${person.negotiationLog}${
                  person.memo ? `\n\n--- ${t.cardLabels.extraNotes} ---\n${person.memo}` : ''
                }`
              : person.memo || person.negotiationLog}
          </div>
        )}

        {person.lifecycleTimeline && person.lifecycleTimeline.length > 0 && (
          <div className="mt-2 rounded-md border border-indigo-100 bg-indigo-50/40 px-3 py-2 text-[11px]">
            <div className="font-bold text-indigo-900">
              {uiLang === 'jp' ? '🧭 ライフサイクル履歴' : '🧭 Dòng thời gian hồ sơ'}
            </div>
            <div className="mt-1 flex flex-wrap gap-2">
              {person.lifecycleTimeline.slice(0, 4).map((ev) => (
                <span
                  key={ev.id}
                  className="inline-flex items-center gap-1 rounded border border-indigo-200 bg-white px-2 py-0.5 text-[10px] text-[#334155]"
                >
                  <span className="font-mono font-semibold text-[#0F172A] tabular-nums">
                    {ev.date}
                  </span>
                  <span className="font-semibold text-indigo-700">
                    {uiLang === 'jp' ? ev.titleJa : ev.titleVi}
                  </span>
                  {ev.detail && <span className="text-[#64748B]">({ev.detail})</span>}
                </span>
              ))}
            </div>
          </div>
        )}

        {(() => {
          const histEntries = [...(person.proposalHistory || [])];
          const rawProp = String(person.proposedCompany || '').trim();
          const hasPropInHist =
            rawProp &&
            histEntries.some(
              (h) =>
                normalizeKyujinCompanyName(h.companyName).toLowerCase() ===
                  normalizeKyujinCompanyName(rawProp).toLowerCase() ||
                rawProp.toLowerCase().includes(normalizeKyujinCompanyName(h.companyName).toLowerCase())
            );
          if (rawProp && !hasPropInHist) {
            const mComp = kyujins.find(
              (k) =>
                normalizeKyujinCompanyName(k.companyName).toLowerCase() ===
                  normalizeKyujinCompanyName(rawProp).toLowerCase() ||
                rawProp.toLowerCase().includes(normalizeKyujinCompanyName(k.companyName).toLowerCase())
            );
            const mSlot = mComp?.areaBreakdown?.[0];
            histEntries.push({
              companyName: mComp?.companyName || rawProp,
              jobCode: mSlot?.jobCode,
              slotId: mSlot?.slotId,
              industry: mSlot?.industry || mComp?.industry || '',
              area: formatPublicArea(mSlot?.area || '') || mSlot?.area || '',
              actionType: 'proposed',
              date: person.proposalDate || person.lastContactDate || '-',
            });
          }
          if (histEntries.length === 0) return null;

          const ordered = [...histEntries].reverse();
          return (
            <div className="mt-2.5 rounded-md border border-indigo-200 bg-indigo-50/50 px-3 py-2 text-xs">
              <div className="mb-1.5 font-mono text-[10px] font-bold uppercase tracking-wider text-indigo-800">
                {uiLang === 'jp'
                  ? `送信・提案履歴（${ordered.length}件）`
                  : `Lịch sử gửi tin & Teian (${ordered.length})`}
              </div>
              <div className="space-y-1">
                {ordered.map((h, idx) => {
                  const matchedComp = kyujins.find(
                    (k) =>
                      (h.slotId && (k.areaBreakdown || []).some((s) => s.slotId === h.slotId)) ||
                      normalizeKyujinCompanyName(k.companyName).toLowerCase() ===
                        normalizeKyujinCompanyName(h.companyName).toLowerCase()
                  );
                  const matchedSlot =
                    (h.slotId &&
                      matchedComp?.areaBreakdown?.find((s) => s.slotId === h.slotId)) ||
                    matchedComp?.areaBreakdown?.[0];
                  const rawCode = String(
                    (h.slotId && matchedSlot?.jobCode) || h.jobCode || matchedSlot?.jobCode || ''
                  )
                    .replace(/^案件(?:番号)?[：:\s#No.]*/i, '')
                    .replace(/^#+/, '')
                    .trim();
                  const indText = h.industry || matchedSlot?.industry || matchedComp?.industry || '';
                  const areaText =
                    h.area ||
                    (matchedSlot?.area ? formatPublicArea(matchedSlot.area) || matchedSlot.area : '');
                  const metaParens = [indText, areaText].filter(Boolean).join(' / ');
                  const isProposedAction = h.actionType === 'proposed';

                  return (
                    <div
                      key={`${h.companyName}_${h.slotId || h.jobCode || idx}_${h.actionType || 's'}`}
                      className="flex flex-wrap items-center gap-1.5 text-[11px] text-[#1E293B]"
                    >
                      <span className="font-mono text-[10px] text-[#64748B] tabular-nums">
                        [{h.date || '-'}]
                      </span>
                      <span
                        className={`rounded px-1.5 py-0.5 text-[10px] font-bold ${
                          isProposedAction
                            ? 'bg-emerald-100 text-emerald-800'
                            : 'bg-sky-100 text-sky-800'
                        }`}
                      >
                        {isProposedAction
                          ? uiLang === 'jp'
                            ? '企業提案'
                            : 'Đã Teian'
                          : uiLang === 'jp'
                          ? '紹介文送信'
                          : 'Đã gửi mẫu'}
                      </span>
                      {rawCode && (
                        <span className="font-mono font-bold text-indigo-800">
                          {uiLang === 'jp' ? `求人番号 #${rawCode}` : `Mã đơn #${rawCode}`}
                        </span>
                      )}
                      <span className="font-semibold text-[#0F172A]">
                        {rawCode ? `— ${h.companyName}` : h.companyName}
                      </span>
                      {metaParens && (
                        <span className="text-[#475569]">({metaParens})</span>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })()}

        {/* Next Best Action Bar */}
        {(() => {
          const isInterviewPassed =
            Boolean(person.interviewDate && parseFlexibleDateToTimestamp(person.interviewDate) < Date.now()) ||
            /面接|内定/.test(String(person.progressStatus || ''));
          return (
            <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-emerald-700">
                  {t.cardLabels.nextAction}
                </span>
                {missingItems.length > 0 && (
                  <span className="font-medium text-amber-800">
                    {t.cardLabels.missingCount(
                      missingItems.length,
                      missingItems.map((m) => (uiLang === 'jp' ? m.ja : m.vi)).join(', ')
                    )}
                  </span>
                )}
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {missingItems.length > 0 && (
                  <button
                    type="button"
                    onClick={() =>
                      setReplyModal({ person, scenario: 'missing_info_request' })
                    }
                    className="rounded border border-amber-300 bg-amber-50 px-2.5 py-1 text-[11px] font-semibold text-amber-800 hover:bg-amber-100 whitespace-nowrap cursor-pointer"
                  >
                    {t.cardLabels.askMissingBtn}
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setReplyModal({ person, scenario: 'recommend_job' })}
                  className="rounded border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                >
                  {t.cardLabels.send3JobsBtn}
                </button>
                {isInterviewPassed && (
                  <button
                    type="button"
                    onClick={() =>
                      setReplyModal({ person, scenario: 'post_interview_followup' })
                    }
                    className="rounded border border-sky-200 bg-sky-50 px-2.5 py-1 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                  >
                    {t.cardLabels.postInterviewBtn}
                  </button>
                )}
              </div>
            </div>
          );
        })()}

        {declineReason && (
          <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2 rounded-md border border-rose-200 bg-rose-50 px-3 py-2 text-xs">
            <span className="font-semibold text-rose-700">
              {t.cardLabels.declineReason}{' '}
              <span className="font-normal text-[#0F172A]">{declineReason}</span>
            </span>
            <button
              type="button"
              onClick={() =>
                setEditingPerson({
                  data: {
                    ...person,
                    schoolName: effectiveSchoolName || person.schoolName || '',
                    graduationDate: effectiveGradDate || person.graduationDate || '',
                  },
                  isSchool,
                  isNew: false,
                })
              }
              className="rounded border border-rose-200 bg-white px-2 py-0.5 text-[11px] font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
            >
              {t.cardLabels.editDeclineReason}
            </button>
          </div>
        )}

        {(matchingKyujins.length > 0 || Boolean(matchEval.noticeMessage)) &&
          (() => {
            const isInterviewOrWaiting = [
              '1次面接予定',
              '2次面接予定',
              '面接調整中',
              '結果待ち',
            ].includes(person.progressStatus || '');
            const showMatches = !isInterviewOrWaiting || isJobMatchExpanded;

            return (
              <div className="mt-3 border-t border-[#E2E8F0] pt-2.5">
                <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
                  <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                    {t.jobMatch.title} ({matchingKyujins.length})
                  </span>
                  <div className="flex items-center gap-1.5">
                    {isInterviewOrWaiting && matchingKyujins.length > 0 && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedJobMatchIds((prev) => ({
                            ...prev,
                            [person.id]: !prev[person.id],
                          }))
                        }
                        className="rounded border border-sky-200 bg-sky-50 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                      >
                        {isJobMatchExpanded
                          ? t.jobMatch.hideMatchesBtn
                          : t.jobMatch.showMatchesBtn(matchingKyujins.length)}
                      </button>
                    )}
                    {!isInterviewOrWaiting && matchingKyujins.length > 2 && (
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedJobMatchIds((prev) => ({
                            ...prev,
                            [person.id]: !prev[person.id],
                          }))
                        }
                        className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:border-sky-300 hover:bg-sky-50 whitespace-nowrap cursor-pointer"
                      >
                        {isJobMatchExpanded
                          ? t.jobMatch.collapse
                          : t.jobMatch.showMore(matchingKyujins.length - 2)}
                      </button>
                    )}
                  </div>
                </div>
                {showMatches && (
                  <>
                    {matchEval.noticeMessage && (
                      <div
                        className={`mb-2 rounded-md border px-3 py-2 text-[11px] ${
                          matchingKyujins.length > 0
                            ? 'border-amber-300 bg-amber-50 text-amber-800'
                            : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#64748B]'
                        }`}
                      >
                        {matchEval.noticeMessage}
                      </div>
                    )}
                    {visibleMatches.length > 0 && (
                      <div className="space-y-1.5">
                        {visibleMatches.map(({ company, slot, score, reasons }) => {
                          const isBaito = /baito|アルバイト|パート/i.test(
                            slot.employmentType || company.employmentType || ''
                          );
                          const isAlreadyProposedHere =
                            isActualProposedRecord(person) &&
                            String(proposedComp || '')
                              .toLowerCase()
                              .includes(company.companyName.toLowerCase());
                          const isAlreadySentHere = (person.proposalHistory || []).some(
                            (h) =>
                              h.slotId === slot.slotId ||
                              (h.companyName === company.companyName &&
                                (!h.jobCode || h.jobCode === slot.jobCode))
                          );

                          return (
                            <div
                              key={slot.slotId}
                              className="flex flex-wrap items-center justify-between gap-2 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs"
                            >
                              <div className="min-w-0 flex-1 space-y-1">
                                <div className="flex flex-wrap items-center gap-2">
                                  <span
                                    className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-bold tabular-nums ${
                                      score >= 75
                                        ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                                        : score >= 55
                                        ? 'border-sky-200 bg-sky-50 text-sky-700'
                                        : 'border-amber-300 bg-amber-50 text-amber-800'
                                    }`}
                                  >
                                    {t.jobMatch.matchPct(score)}
                                  </span>
                                  <span className="font-semibold text-[#0F172A]">
                                    {company.companyName}
                                  </span>
                                  {isAlreadyProposedHere && (
                                    <span className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-bold text-emerald-700">
                                      {t.jobMatch.alreadyProposedTag}
                                    </span>
                                  )}
                                  {isAlreadySentHere && (
                                    <span className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-bold text-sky-700">
                                      {t.jobMatch.alreadySentTag}
                                    </span>
                                  )}
                                  <span
                                    className={`rounded px-1.5 py-0.5 font-mono text-[10px] font-medium ${
                                      isBaito
                                        ? 'bg-sky-50 text-sky-700 border border-sky-200'
                                        : 'bg-slate-200/70 text-[#475569]'
                                    }`}
                                  >
                                    {isBaito ? 'Baito' : slot.employmentType || 'Tokutei'}
                                  </span>
                                  <span className="text-[#475569]">
                                    {formatPublicArea(slot.area)}
                                  </span>
                                  <span className="font-mono font-semibold text-emerald-700 tabular-nums">
                                    {(() => {
                                      const m = getKyujinSlotSalaryDisplayMeta(
                                        slot,
                                        slot.employmentType || company.employmentType || ''
                                      );
                                      return m.isHourly
                                        ? `${t.jobMatch.hourlyPrefix} ${m.displayValue}`
                                        : m.displayValue;
                                    })()}
                                  </span>
                                  <span className="font-mono text-[11px] text-[#64748B]">
                                    {slot.minJlpt}
                                  </span>
                                </div>
                                {reasons && reasons.length > 0 && (
                                  <div className="flex flex-wrap gap-1.5">
                                    {reasons.map((rs, rIdx) => (
                                      <span
                                        key={rIdx}
                                        className="rounded border border-[#E2E8F0] bg-white px-1.5 py-0.5 text-[10px] text-[#475569]"
                                      >
                                        {rs}
                                      </span>
                                    ))}
                                  </div>
                                )}
                              </div>
                              <div className="inline-flex flex-wrap items-center gap-1.5 shrink-0">
                                <button
                                  type="button"
                                  onClick={() =>
                                    void handleCopyAnonInviteForCandidate(
                                      person,
                                      isSchool,
                                      company,
                                      slot,
                                      score
                                    )
                                  }
                                  className="rounded border border-sky-200 bg-sky-50 px-2.5 py-1 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                                >
                                  {t.jobMatch.copyAnonInviteBtn}
                                </button>
                                <button
                                  type="button"
                                  onClick={() => {
                                    setPreviewModal({ company, slot, person, isSchool });
                                    setPreviewTargetCandidateId(person.id);
                                  }}
                                  className="rounded border border-[#E2E8F0] bg-white px-2.5 py-1 text-[11px] font-semibold text-[#475569] hover:border-[#CBD5E1] hover:text-[#0F172A] whitespace-nowrap cursor-pointer"
                                >
                                  {t.jobMatch.previewAnonBtn}
                                </button>
                                <button
                                  type="button"
                                  disabled={isAlreadyProposedHere}
                                  onClick={() =>
                                    handleProposeCompanyToCandidate(
                                      person,
                                      isSchool,
                                      company.companyName,
                                      slot
                                    )
                                  }
                                  className={`rounded border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap ${
                                    isAlreadyProposedHere
                                      ? 'border-emerald-200 bg-emerald-50 text-emerald-700 opacity-70 cursor-default'
                                      : 'border-emerald-200 bg-emerald-50 text-emerald-700 hover:bg-emerald-100 cursor-pointer'
                                  }`}
                                >
                                  {isAlreadyProposedHere
                                    ? t.jobMatch.alreadyProposedTag
                                    : t.jobMatch.proposeBtn}
                                </button>
                              </div>
                            </div>
                          );
                        })}
                        {!isInterviewOrWaiting &&
                          matchingKyujins.length > 2 &&
                          !isJobMatchExpanded && (
                            <button
                              type="button"
                              onClick={() =>
                                setExpandedJobMatchIds((prev) => ({
                                  ...prev,
                                  [person.id]: true,
                                }))
                              }
                              className="w-full rounded-md border border-dashed border-[#CBD5E1] bg-white py-1.5 text-center text-[11px] font-semibold text-sky-700 hover:border-sky-300 hover:bg-sky-50 cursor-pointer"
                            >
                              {t.jobMatch.showMore(matchingKyujins.length - 2)}
                            </button>
                          )}
                      </div>
                    )}
                  </>
                )}
              </div>
            );
          })()}
      </div>
    );
  };

  const crmSummaryForAi = useMemo(() => {
    const statusMap: Record<string, number> = {};
    allPeopleCombined.forEach((p) => {
      const st = String(p.progressStatus || '新規相談').trim();
      statusMap[st] = (statusMap[st] || 0) + 1;
    });
    const statusSummary = Object.entries(statusMap)
      .sort((a, b) => b[1] - a[1])
      .map(([st, cnt]) => `${st}:${cnt}`)
      .join(', ');

    const unconfirmedResigCount = resignations
      .map((r) => normalizeAndAutoComputeResignationDates(r))
      .filter(hasUnconfirmedResignationDate).length;

    const openCompanies = kyujins
      .filter((c) => c.recruitmentStatus !== '募集終了')
      .slice(0, 10)
      .map(
        (c) =>
          `${c.companyName} (${c.industry || '未設定'}, ${c.areaBreakdown?.[0]?.area || '全国'}, ${c.areaBreakdown?.length || 0}枠)`
      )
      .join('; ');

    const upcomingList = upcomingMendanAlerts
      .slice(0, 6)
      .map(
        ({ person, mendan }) =>
          `${getCandidateDisplayName(person, uiLang)} (${person.jlpt || '要確認'}, ${mendan.dateLabel || person.progressStatus || '調整中'})`
      )
      .join('; ');

    return [
      `=== CRM LIVE EXACT STATS (DO NOT GUESS OR ALTER NUMBERS) ===`,
      `総登録人材: ${allPeopleCombined.length}名 (FB個人:${personalCandidates.length}, FB会社公式:${companyCandidates.length}, LINE:${lineCandidates.length}, PT提携:${ptChannelCandidates.length}, その他:${otherCandidates.length}, 日本語学校・留学生:${schoolCandidates.length}名).`,
      `進捗ステータス内訳: ${statusSummary || 'なし'}. 推薦済み(実質): ${allProposedPeople.length}名 (進行中:${proposedStageCounts.in_progress}, 内定:${proposedStageCounts.naitei}, 辞退・終了:${proposedStageCounts.jitai}).`,
      `求人データベース: ${kyujinStats.totalCompanies}社・計${kyujinStats.totalSlots}ポジション (募集中:${kyujinStats.openSlots}枠, 募集終了:${kyujinStats.closedSlots}枠, 賞与あり:${kyujinStats.bonusSlots}枠, アルバイト:${kyujinStats.baitoSlots}枠).`,
      `退職者管理: 計${resignations.length}名 (期限アラート:${resignationAlerts.length}名, 期限<=3日/超過:${urgentResignationAlerts.length}名, 退職日未確定:${unconfirmedResigCount}名).`,
      `契約変更・転籍管理 (3-1-1 / 1-6別紙): 計${contractChanges.length}件 (期限アラート:${contractChangeAlerts.length}件, 期限<=3日/超過:${urgentContractChangeAlerts.length}件).`,
      `提携PT機関数: ${ptPartners.length}社. 要至急フォロー対象: ${urgentFollowUpList.length}名.`,
      `直近の面談・面接予定 (${upcomingMendanAlerts.length}名): ${upcomingList || 'なし'}.`,
      `主な募集中企業: ${openCompanies || 'なし'}.`,
    ].join('\n');
  }, [
    allPeopleCombined,
    personalCandidates.length,
    companyCandidates.length,
    lineCandidates.length,
    ptChannelCandidates.length,
    otherCandidates.length,
    schoolCandidates.length,
    allProposedPeople.length,
    proposedStageCounts,
    kyujinStats,
    kyujins,
    resignations,
    resignationAlerts.length,
    urgentResignationAlerts.length,
    contractChanges.length,
    contractChangeAlerts.length,
    urgentContractChangeAlerts.length,
    ptPartners.length,
    urgentFollowUpList.length,
    upcomingMendanAlerts,
    uiLang,
  ]);

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-[#0F172A]">
      {toastMsg && (
        <div className="fixed bottom-20 right-5 z-[10000] max-w-md rounded-lg border border-emerald-200 bg-white px-4 py-3 text-xs font-bold text-emerald-700 shadow-lg">
          {toastMsg}
        </div>
      )}

      {backupRestoreError && (
        <div
          role="alert"
          className="fixed bottom-5 right-5 z-[10001] max-w-lg rounded-xl border border-rose-300 bg-white p-4 shadow-xl"
        >
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-2.5">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" aria-hidden="true" />
              <div className="space-y-1">
                <p className="text-xs font-bold text-rose-700">
                  {uiLang === 'jp'
                    ? 'データ復元（データ復元）に失敗しました'
                    : 'Lỗi chi tiết khi khôi phục file backup (データ復元)'}
                </p>
                <p className="whitespace-pre-wrap break-words text-[11px] leading-relaxed text-[#334155]">
                  {backupRestoreError}
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={() => setBackupRestoreError(null)}
              className="rounded p-1 text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#0F172A] cursor-pointer"
              aria-label="Close"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}

      {pendingBackupRestore && (
        <div className="fixed inset-0 z-[10002] flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
          <div
            role="dialog"
            aria-modal="true"
            aria-labelledby="backup-restore-mode-title"
            className="w-full max-w-xl rounded-2xl border border-[#CBD5E1] bg-white shadow-2xl overflow-hidden"
          >
            <div className="flex items-center justify-between border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5">
              <div>
                <h3
                  id="backup-restore-mode-title"
                  className="text-sm font-bold text-[#0F172A]"
                >
                  📂{' '}
                  {uiLang === 'jp'
                    ? 'データ復元方法を選択（差分マージ推奨）'
                    : 'Chọn cách khôi phục dữ liệu (データ復元)'}
                </h3>
                <p className="mt-0.5 font-mono text-[11px] text-[#64748B]">
                  {pendingBackupRestore.fileName}
                  {pendingBackupRestore.exportedAt
                    ? ` · ${pendingBackupRestore.exportedAt.slice(0, 16).replace('T', ' ')}`
                    : ''}
                </p>
              </div>
              <button
                type="button"
                disabled={isApplyingBackupRestore}
                onClick={() => setPendingBackupRestore(null)}
                className="rounded-lg p-1.5 text-[#64748B] hover:bg-[#E2E8F0] hover:text-[#0F172A] cursor-pointer disabled:opacity-50"
                aria-label="Close"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="space-y-4 p-5">
              {/* Summary comparison: Current vs Backup */}
              <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                <div className="rounded-lg border border-sky-200 bg-sky-50/70 p-3">
                  <p className="text-[10px] font-bold uppercase tracking-wider text-sky-800">
                    {uiLang === 'jp' ? '現在のCRMデータ（画面上）' : 'Dữ liệu hiện có trên CRM'}
                  </p>
                  <p className="mt-1 text-xs font-bold text-[#0F172A] tabular-nums">
                    {uiLang === 'jp'
                      ? `相談者 ${candidates.length}名 · 留学生 ${schoolStudents.length}名 · 求人 ${kyujins.length}社`
                      : `Ứng viên ${candidates.length} · DHS ${schoolStudents.length} · Công ty ${kyujins.length}`}
                  </p>
                </div>
                <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
                  <p className="text-[10px] font-bold uppercase tracking-wider text-slate-600">
                    {uiLang === 'jp' ? 'バックアップファイル内' : 'Dữ liệu trong file Backup'}
                  </p>
                  <p className="mt-1 text-xs font-bold text-[#0F172A] tabular-nums">
                    {uiLang === 'jp'
                      ? `相談者 ${pendingBackupRestore.candidates.length}名 · 留学生 ${pendingBackupRestore.schoolStudents.length}名 · 求人 ${pendingBackupRestore.kyujins.length}社`
                      : `Ứng viên ${pendingBackupRestore.candidates.length} · DHS ${pendingBackupRestore.schoolStudents.length} · Công ty ${pendingBackupRestore.kyujins.length}`}
                  </p>
                </div>
              </div>

              {/* Option 1: Differential Merge (Default) */}
              <div className="rounded-xl border-2 border-emerald-400 bg-emerald-50/60 p-3.5">
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <div className="flex flex-wrap items-center gap-1.5">
                      <span className="rounded bg-emerald-600 px-1.5 py-0.5 text-[10px] font-bold text-white">
                        {uiLang === 'jp' ? 'デフォルト・推奨' : 'Mặc định · Đề xuất'}
                      </span>
                      <span className="text-xs font-bold text-emerald-900">
                        🔄{' '}
                        {uiLang === 'jp'
                          ? '差分マージ復元（Gộp thêm — giữ nguyên người mới thêm）'
                          : '差分マージ復元（Gộp thêm — giữ nguyên người mới thêm）'}
                      </span>
                    </div>
                    <p className="mt-1.5 text-[11px] leading-relaxed text-emerald-950/90">
                      {uiLang === 'jp'
                        ? '現在の全プロフィールを100%保持したまま、バックアップ内の不足・未登録データのみを追加・補完します。新しく登録した相談者が消えることはありません。'
                        : 'Giữ nguyên 100% toàn bộ hồ sơ hiện có trên màn hình và chỉ bổ sung/cập nhật thêm các hồ sơ từ file backup, tuyệt đối không xóa mất các ứng viên mới tạo.'}
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  autoFocus
                  disabled={isApplyingBackupRestore}
                  onClick={() => void handleConfirmBackupRestore('merge')}
                  className="mt-3 flex w-full items-center justify-center gap-2 rounded-lg bg-emerald-600 px-4 py-2.5 text-xs font-bold text-white shadow-sm hover:bg-emerald-700 cursor-pointer disabled:opacity-60"
                >
                  {isApplyingBackupRestore
                    ? uiLang === 'jp'
                      ? '復元・サーバー保存中...'
                      : 'Đang khôi phục & lưu lên Server...'
                    : '🔄 差分マージ復元（Gộp thêm — giữ nguyên người mới thêm）'}
                </button>
              </div>

              {/* Option 2: Complete Overwrite */}
              <div className="rounded-xl border border-rose-200 bg-rose-50/50 p-3.5">
                <p className="text-xs font-bold text-rose-900">
                  ⚠️{' '}
                  {uiLang === 'jp'
                    ? '完全上書き復元（Ghi đè toàn bộ）'
                    : '完全上書き復元（Ghi đè toàn bộ）'}
                </p>
                <p className="mt-1 text-[11px] leading-relaxed text-rose-900/90">
                  {uiLang === 'jp'
                    ? 'システム全体をこのバックアップ時点の内容に完全巻き戻しする場合のみ使用してください（現在のみに存在する新規データは置き換わります）。'
                    : 'Chỉ dùng khi muốn quay ngược toàn bộ hệ thống về đúng bản sao lưu cũ (các hồ sơ mới tạo sau thời điểm backup sẽ bị thay thế).'}
                </p>
                <button
                  type="button"
                  disabled={isApplyingBackupRestore}
                  onClick={() => void handleConfirmBackupRestore('overwrite')}
                  className="mt-2.5 flex w-full items-center justify-center gap-2 rounded-lg border border-rose-300 bg-white px-4 py-2 text-xs font-bold text-rose-700 hover:bg-rose-100 cursor-pointer disabled:opacity-60"
                >
                  ⚠️ 完全上書き復元（Ghi đè toàn bộ）
                </button>
              </div>
            </div>

            <div className="flex items-center justify-between border-t border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3">
              <span className="text-[11px] text-[#64748B]">
                {uiLang === 'jp'
                  ? '復元完了後、自動的にサーバー（POST /api/save）へ同期保存されます'
                  : 'Sau khi khôi phục, dữ liệu sẽ tự động đồng bộ lưu lên Server (POST /api/save)'}
              </span>
              <button
                type="button"
                disabled={isApplyingBackupRestore}
                onClick={() => setPendingBackupRestore(null)}
                className="rounded-lg border border-[#CBD5E1] bg-white px-3.5 py-1.5 text-xs font-bold text-[#475569] hover:bg-[#F1F5F9] cursor-pointer disabled:opacity-50"
              >
                {uiLang === 'jp' ? 'キャンセル' : 'Hủy'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Hidden File Inputs */}
      <input
        ref={backupInputRef}
        type="file"
        accept=".json,.csv,application/json,text/csv"
        onChange={handleImportBackupJson}
        className="hidden"
      />
      <input
        ref={candidateExcelInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleCandidateExcelFileSelect}
        className="hidden"
      />
      <datalist id="known-school-suggestions">
        {allKnownSchoolSuggestions.map((sch) => (
          <option key={sch} value={sch} />
        ))}
      </datalist>
      <input
        ref={kyujinFileInputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.pdf,.docx,.csv,.txt,image/*"
        onChange={handleImportKyujinFiles}
        className="hidden"
      />
      <input
        ref={rirekishoFileInputRef}
        type="file"
        accept=".pdf,.xlsx,.xls,.csv,.doc,.docx,image/*"
        onChange={handleImportExistingRirekishoFile}
        className="hidden"
      />
      <input
        ref={rirekishoPhotoInputRef}
        type="file"
        accept="image/*"
        onChange={handleUploadRirekishoPhoto}
        className="hidden"
      />

      {viewMode === 'home' ? (
        <HomePage
          candidateCount={nonSchoolCandidates.length}
          schoolCount={schoolCandidates.length}
          companyCount={kyujinStats.totalCompanies}
          slotCount={kyujinStats.totalSlots}
          ptCount={ptPartners.length}
          upcomingMendanCount={upcomingMendanAlerts.length}
          userEmail={authUser?.email || null}
          authLoading={authLoading}
          lang={uiLang}
          onChangeLang={setUiLang}
          onStartWorkspace={(targetTab) => {
            if (targetTab) setActiveTab(targetTab);
            setViewMode('workspace');
          }}
          onSignInGoogle={handleSignInGoogle}
          onSignOut={handleSignOut}
          onOpenChatbot={() => setChatbotOpen(true)}
        />
      ) : (
        <div className="flex min-h-screen flex-col lg:grid lg:h-screen lg:grid-cols-[240px_1fr_320px] lg:grid-rows-[64px_1fr] lg:overflow-hidden print:block print:h-auto print:overflow-visible">
          {/* TOP HEADER BAR */}
          <header className="flex min-h-[64px] flex-wrap items-center justify-between gap-3 border-b border-[#E2E8F0] bg-white px-5 py-2 shadow-[0_1px_2px_rgba(0,0,0,0.03)] lg:col-span-3 print:hidden">
            <div className="flex flex-wrap items-center gap-3">
              <button
                type="button"
                onClick={() => setViewMode('home')}
                className="flex items-center gap-2 text-sm font-bold tracking-tight text-[#0F172A] hover:text-[#16A34A] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                title={t.homeTooltip}
              >
                <svg
                  width="18"
                  height="18"
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2.2"
                  aria-hidden="true"
                >
                  <rect x="3" y="3" width="18" height="18" rx="2" />
                  <path d="M9 3v18" />
                  <path d="M3 9h18" />
                </svg>
                {t.brandTitle}
              </button>

              <button
                type="button"
                onClick={() => {
                  const next = !gasWriteLocked;
                  setGasWriteLocked(next);
                  showToast(next ? t.toasts.gasLockedOn : t.toasts.gasLockedOff);
                }}
                title={
                  uiLang === 'jp'
                    ? '【GAS → CRM】Googleシートからの自動上書きをロック保護中（CRM → サーバー保存は常にON）'
                    : '【Chiều GAS → CRM】Khóa chống ghi đè từ Google Sheet (Chiều CRM → Server luôn tự động lưu)'
                }
                className={`rounded px-2 py-0.5 font-mono text-[10px] font-bold uppercase tracking-wider transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  gasWriteLocked
                    ? 'bg-emerald-50 border border-emerald-200 text-emerald-700'
                    : 'border border-amber-300 bg-amber-50 text-amber-800'
                }`}
              >
                {gasWriteLocked ? t.gasLocked : t.gasUnlocked}
              </button>

              {(() => {
                const serverHm = formatSavedClockHm(lastServerSavedAt);
                const localHm = formatSavedClockHm(lastLocalSavedAt);
                if (authStatus === 'signed_in') {
                  if (serverSaveState === 'saving') {
                    return (
                      <span
                        className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-2 py-0.5 font-mono text-[10px] font-bold text-sky-700 whitespace-nowrap shrink-0"
                        title={
                          uiLang === 'jp'
                            ? 'CRMの変更内容をサーバーおよびローカルバックアップへ自動保存しています'
                            : 'Đang tự động lưu thay đổi lên Server & bản sao cục bộ'
                        }
                      >
                        🔄 {uiLang === 'jp' ? 'サーバー保存中...' : 'Đang lưu Server...'}
                      </span>
                    );
                  }
                  if (serverSaveState === 'error') {
                    return (
                      <button
                        type="button"
                        onClick={() => {
                          void executeServerSave().then((ok) => {
                            if (ok) {
                              showToast(
                                uiLang === 'jp'
                                  ? '✅ サーバーへ再保存しました'
                                  : '✅ Đã lưu lại lên Server thành công'
                              );
                            }
                          });
                        }}
                        title={
                          uiLang === 'jp'
                            ? 'ローカルバックアップは保存済み。クリックしてサーバーへ再同期します'
                            : 'Bản sao cục bộ đã lưu. Bấm để đồng bộ lại lên Server'
                        }
                        className="inline-flex items-center gap-1 rounded border border-amber-300 bg-amber-50 px-2 py-0.5 font-mono text-[10px] font-bold text-amber-800 hover:bg-amber-100 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        ⚠️{' '}
                        {uiLang === 'jp'
                          ? `ローカル保存済${localHm ? ` ${localHm}` : ''}（再保存）`
                          : `Lưu cục bộ${localHm ? ` ${localHm}` : ''}（Lưu lại Server）`}
                      </button>
                    );
                  }
                  const displayHm = serverHm || localHm;
                  return (
                    <button
                      type="button"
                      onClick={() => {
                        void executeServerSave().then((ok) => {
                          if (ok) {
                            showToast(
                              uiLang === 'jp'
                                ? '✅ サーバー保存＆ローカルバックアップ完了'
                                : '✅ Đã lưu Server & bản sao dự phòng cục bộ'
                            );
                          }
                        });
                      }}
                      title={
                        uiLang === 'jp'
                          ? `サーバー(${serverStorageMode || 'auto'})およびローカル自動バックアップに保存済み（クリックで即時再同期）`
                          : `Đã lưu tự động lên Server (${serverStorageMode || 'auto'}) & bản sao cục bộ (Bấm để đồng bộ ngay)`
                      }
                      className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-mono text-[10px] font-bold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap shrink-0 tabular-nums cursor-pointer"
                    >
                      ✅{' '}
                      {uiLang === 'jp'
                        ? `サーバー保存済${displayHm ? ` ${displayHm}` : ''}`
                        : `Đã lưu Server${displayHm ? ` ${displayHm}` : ''}`}
                    </button>
                  );
                }
                return (
                  <button
                    type="button"
                    onClick={handleSignInGoogle}
                    title={
                      uiLang === 'jp'
                        ? '現在はローカル自動保存中。別端末・ブラウザ間同期を行うにはGoogleログインしてください'
                        : 'Đang tự động lưu bản sao cục bộ. Đăng nhập Google để đồng bộ lên Server cho máy khác'
                    }
                    className="inline-flex items-center gap-1 rounded border border-slate-200 bg-slate-50 px-2 py-0.5 font-mono text-[10px] font-semibold text-slate-700 hover:border-emerald-300 hover:bg-emerald-50 whitespace-nowrap shrink-0 tabular-nums cursor-pointer"
                  >
                    💾{' '}
                    {uiLang === 'jp'
                      ? `ローカル保存済${localHm ? ` ${localHm}` : ''}（別端末同期はログイン）`
                      : `Lưu cục bộ${localHm ? ` ${localHm}` : ''}（Đăng nhập đồng bộ máy khác）`}
                  </button>
                );
              })()}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <span className="hidden font-mono text-[10px] uppercase tracking-wider text-[#64748B] xl:inline tabular-nums">
                {t.headerSummary(
                  candidates.length,
                  schoolStudents.length,
                  kyujinStats.totalCompanies,
                  kyujinStats.totalSlots
                )}
              </span>

              <button
                type="button"
                onClick={() => backupInputRef.current?.click()}
                className="rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-[11px] font-semibold text-[#475569] hover:border-[#CBD5E1] hover:bg-[#F8FAFC] hover:text-[#0F172A] whitespace-nowrap shrink-0 cursor-pointer"
              >
                {t.restoreData}
              </button>

              <button
                type="button"
                onClick={handleExportBackupJson}
                className="rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-[11px] font-semibold text-[#475569] hover:border-[#CBD5E1] hover:bg-[#F8FAFC] hover:text-[#0F172A] whitespace-nowrap shrink-0 cursor-pointer"
              >
                {t.backupJson}
              </button>

              <button
                type="button"
                onClick={openMessengerLinkModal}
                className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                  webhookStatus?.configured || fbPageLink
                    ? 'border-sky-200 bg-sky-50 text-sky-700 hover:bg-sky-100'
                    : 'border-[#E2E8F0] bg-white text-[#0F172A] hover:border-sky-300'
                }`}
                title={t.linkMessenger}
              >
                <span
                  className={`inline-block h-1.5 w-1.5 rounded-full ${
                    webhookStatus?.configured
                      ? 'bg-[#16A34A]'
                      : fbPageLink
                      ? 'bg-sky-500'
                      : 'bg-amber-500'
                  }`}
                />
                <Link2 className="h-3.5 w-3.5" aria-hidden="true" />
                {t.linkMessenger}
              </button>

              {/* Language Switcher [VI | JP] */}
              <div
                className="inline-flex items-center rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-0.5 shrink-0"
                role="group"
                aria-label="Language switcher"
              >
                <button
                  type="button"
                  onClick={() => setUiLang('vi')}
                  className={`rounded px-2 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                    uiLang === 'vi'
                      ? 'bg-white text-[#0F172A] shadow-sm'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  🇻🇳 VI
                </button>
                <button
                  type="button"
                  onClick={() => setUiLang('jp')}
                  className={`rounded px-2 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                    uiLang === 'jp'
                      ? 'bg-white text-[#0F172A] shadow-sm'
                      : 'text-[#64748B] hover:text-[#0F172A]'
                  }`}
                >
                  🇯🇵 JP
                </button>
              </div>

              <button
                type="button"
                onClick={() => setChatbotOpen(true)}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
              >
                <MessageSquareText className="h-3.5 w-3.5" aria-hidden="true" />
                {t.aiAssistant}
              </button>
            </div>
          </header>

          {/* MOBILE / TABLET TAB STRIP (< lg) */}
          <div className="flex items-center gap-1 overflow-x-auto border-b border-[#E2E8F0] bg-white px-4 py-2 lg:hidden print:hidden">
            {(
              [
                { id: 'all', label: `${t.tabs.allMobile} (${allPeopleCombined.length})` },
                { id: 'personal', label: `${t.tabs.personal} (${personalCandidates.length})` },
                { id: 'company', label: `${t.tabs.company} (${companyCandidates.length})` },
                { id: 'line', label: `${t.tabs.line} (${lineCandidates.length})` },
                { id: 'ptChannel', label: `${t.tabs.ptChannel} (${ptChannelCandidates.length})` },
                { id: 'other', label: `${t.tabs.other} (${otherCandidates.length})` },
                { id: 'school', label: `${t.tabs.schoolMobile} (${schoolCandidates.length})` },
                { id: 'mendan', label: `${t.tabs.mendan} (${mendanPeopleSorted.length})` },
                { id: 'proposed', label: `${t.tabs.proposed} (${allProposedPeople.length})` },
                { id: 'resignation', label: `${t.tabs.resignation} (${resignations.length})` },
                {
                  id: 'contract_change',
                  label:
                    urgentContractChangeAlerts.length > 0
                      ? `${t.tabs.contractChangeMobile} (${urgentContractChangeAlerts.length}⚠ / ${contractChanges.length})`
                      : `${t.tabs.contractChangeMobile} (${contractChanges.length})`,
                },
                {
                  id: 'weekly_followup',
                  label:
                    weeklyFollowupUrgentCount > 0
                      ? `${t.tabs.weeklyFollowupMobile} (${weeklyFollowupUrgentCount}🔴 / ${weeklyFollowups.length})`
                      : `${t.tabs.weeklyFollowupMobile} (${weeklyFollowups.length})`,
                },
                { id: 'pt', label: `${t.tabs.pt} (${ptPartners.length})` },
                { id: 'kyujin', label: `${t.tabs.kyujin} (${kyujinStats.totalCompanies})` },
                { id: 'report', label: t.tabs.report },
              ] as Array<{ id: MainTabId; label: string }>
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setActiveTab(tab.id)}
                className={`rounded-md px-2.5 py-1 text-xs font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                  activeTab === tab.id
                    ? 'bg-[#16A34A] text-white'
                    : 'text-[#64748B] hover:bg-[#F8FAFC] hover:text-[#0F172A]'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          {/* LEFT SIDEBAR (DESKTOP) */}
          <aside className="hidden border-r border-[#E2E8F0] bg-white py-4 lg:flex lg:flex-col lg:overflow-y-auto print:hidden">
            <div className="mb-6">
              <div className="px-5 pb-2 font-mono text-[10px] font-semibold uppercase tracking-widest text-[#64748B]">
                {t.sidebarDatabase}
              </div>
              {(
                [
                  { id: 'all', label: t.tabs.allDesktop, count: `${allPeopleCombined.length}` },
                  { id: 'personal', label: t.tabs.personal, count: `${personalCandidates.length}` },
                  { id: 'company', label: t.tabs.company, count: `${companyCandidates.length}` },
                  { id: 'line', label: t.tabs.line, count: `${lineCandidates.length}` },
                  { id: 'ptChannel', label: t.tabs.ptChannel, count: `${ptChannelCandidates.length}` },
                  { id: 'other', label: t.tabs.other, count: `${otherCandidates.length}` },
                  { id: 'school', label: t.tabs.school, count: `${schoolCandidates.length}` },
                ] as Array<{ id: MainTabId; label: string; count: string }>
              ).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setActiveTab(item.id)}
                  className={`flex w-full items-center justify-between px-5 py-2.5 text-left text-xs transition-colors cursor-pointer ${
                    activeTab === item.id
                      ? 'border-r-2 border-[#16A34A] bg-emerald-50 font-semibold text-emerald-700'
                      : 'text-[#64748B] hover:bg-[#F8FAFC] hover:text-[#0F172A]'
                  }`}
                >
                  <span>{item.label}</span>
                  <span className="font-mono text-[11px] tabular-nums">{item.count}</span>
                </button>
              ))}
            </div>

            <div className="mb-6">
              <div className="px-5 pb-2 font-mono text-[10px] font-semibold uppercase tracking-widest text-[#64748B]">
                {t.sidebarWorkflow}
              </div>
              {(
                [
                  { id: 'mendan', label: t.tabs.mendan, count: `${mendanPeopleSorted.length}` },
                  { id: 'proposed', label: t.tabs.proposed, count: `${allProposedPeople.length}` },
                  {
                    id: 'resignation',
                    label: t.tabs.resignation,
                    count:
                      resignationAlerts.length > 0
                        ? `${resignationAlerts.length} ${t.urgentShort} / ${resignations.length}`
                        : `${resignations.length}`,
                  },
                  {
                    id: 'contract_change',
                    label: t.tabs.contractChange,
                    count:
                      contractChangeAlerts.length > 0
                        ? `${contractChangeAlerts.length} ${t.urgentShort} / ${contractChanges.length}`
                        : `${contractChanges.length}`,
                    urgentCount: urgentContractChangeAlerts.length,
                  },
                  {
                    id: 'weekly_followup',
                    label: t.tabs.weeklyFollowup,
                    count:
                      weeklyFollowupUrgentCount > 0
                        ? `${weeklyFollowupUrgentCount} ${t.urgentShort} / ${weeklyFollowups.length}`
                        : `${weeklyFollowups.length}`,
                    urgentCount: weeklyFollowupUrgentCount,
                  },
                  { id: 'pt', label: t.tabs.pt, count: `${ptPartners.length}` },
                  { id: 'kyujin', label: t.tabs.kyujin, count: `${kyujinStats.totalCompanies}` },
                  { id: 'report', label: t.tabs.reportDesktop, count: `${kyujinStats.totalSlots}` },
                ] as Array<{ id: MainTabId; label: string; count: string; urgentCount?: number }>
              ).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => setActiveTab(item.id)}
                  className={`flex w-full items-center justify-between gap-2 px-5 py-2.5 text-left text-xs transition-colors cursor-pointer ${
                    activeTab === item.id
                      ? 'border-r-2 border-[#16A34A] bg-emerald-50 font-semibold text-emerald-700'
                      : 'text-[#64748B] hover:bg-[#F8FAFC] hover:text-[#0F172A]'
                  }`}
                >
                  <span className="truncate">{item.label}</span>
                  <span
                    className={`shrink-0 font-mono text-[11px] tabular-nums ${
                      item.urgentCount && item.urgentCount > 0 ? 'font-bold text-rose-600' : ''
                    }`}
                  >
                    {item.count}
                  </span>
                </button>
              ))}
            </div>

            <div className="mt-auto space-y-2 border-t border-[#E2E8F0] p-4">
              {authUser ? (
                <button
                  type="button"
                  onClick={handleSignOut}
                  title={authUser.email || ''}
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[11px] font-semibold text-[#0F172A] hover:border-[#CBD5E1] truncate cursor-pointer"
                >
                  {authUser.email ? `${authUser.email.split('@')[0]} · ${t.signOut}` : t.signOut}
                </button>
              ) : (
                <button
                  type="button"
                  disabled={authLoading}
                  onClick={handleSignInGoogle}
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[11px] font-semibold text-[#0F172A] hover:border-[#16A34A] disabled:opacity-60 cursor-pointer"
                >
                  {authLoading ? t.signingIn : t.signInGoogle}
                </button>
              )}

              <button
                type="button"
                onClick={() => setViewMode('home')}
                className="w-full rounded-md border border-transparent px-3 py-1.5 text-[11px] font-medium text-[#64748B] hover:border-[#E2E8F0] hover:text-[#0F172A] cursor-pointer"
              >
                {t.homeLink}
              </button>
            </div>
          </aside>

          {/* CENTER MAIN PANE */}
          <main className="min-w-0 bg-[#F8FAFC] p-5 lg:overflow-y-auto lg:border-r lg:border-[#E2E8F0] print:overflow-visible print:p-0 print:border-0">
            {['all', 'personal', 'company', 'line', 'ptChannel', 'other', 'school', 'mendan', 'proposed'].includes(
              activeTab
            ) && (
              <div className="space-y-4">
                {/* Control Row + Filter Bar */}
                <div className="space-y-3 rounded-lg border border-[#E2E8F0] bg-white p-3.5 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                  <div className="flex flex-wrap items-center gap-2">
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder={t.searchPlaceholder}
                      className="min-w-[220px] flex-1 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3.5 py-2 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                    />

                    <select
                      value={statusFilter}
                      onChange={(e) => setStatusFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs font-semibold text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                    >
                      <option value="all">{t.allStatuses}</option>
                      {PROGRESS_STATUSES.map((st) => (
                        <option key={st} value={st}>
                          {st}
                        </option>
                      ))}
                    </select>

                    <select
                      value={industryFilter}
                      onChange={(e) => setIndustryFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs font-semibold text-[#0F172A] focus:border-[#16A34A] focus:outline-none max-w-[240px]"
                    >
                      <option value="all">{t.allIndustries}</option>
                      {industryFilterOptions.map((opt) => (
                        <option key={opt.value} value={opt.value}>
                          {opt.label}
                        </option>
                      ))}
                    </select>

                    <select
                      value={nationalityFilter}
                      onChange={(e) => setNationalityFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs font-semibold text-[#0F172A] focus:border-[#16A34A] focus:outline-none max-w-[180px]"
                    >
                      <option value="all">{t.allNationalities}</option>
                      {nationalityFilterOptions.map((nat) => (
                        <option key={nat} value={nat}>
                          {nat}
                        </option>
                      ))}
                    </select>

                    <select
                      value={proposedCompanyFilter}
                      onChange={(e) => setProposedCompanyFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs font-semibold text-[#0F172A] focus:border-[#16A34A] focus:outline-none max-w-[210px]"
                    >
                      <option value="all">{t.allProposedCompanies}</option>
                      {proposedCompanyFilterOptions.map((comp) => (
                        <option key={comp} value={comp}>
                          {comp}
                        </option>
                      ))}
                    </select>

                    {activeTab === 'school' && schoolNameFilterOptions.length > 0 && (
                      <select
                        value={schoolNameFilter}
                        onChange={(e) => setSchoolNameFilter(e.target.value)}
                        aria-label={uiLang === 'jp' ? '学校名フィルター' : 'Lọc theo trường tiếng Nhật'}
                        className="rounded-md border border-indigo-200 bg-indigo-50 px-3 py-2 text-xs font-semibold text-indigo-800 focus:border-indigo-500 focus:outline-none max-w-[260px]"
                      >
                        <option value="all">
                          🏫 {uiLang === 'jp' ? 'すべての学校' : 'Tất cả trường'} ({schoolCandidates.length})
                        </option>
                        {schoolNameFilterOptions.map((opt) => (
                          <option key={opt.value} value={opt.value}>
                            {opt.label}
                          </option>
                        ))}
                        {schoolUnsetCount > 0 && (
                          <option value="__UNSET__">
                            {uiLang === 'jp' ? '学校名未設定' : 'Chưa rõ trường'} ({schoolUnsetCount})
                          </option>
                        )}
                      </select>
                    )}

                    {activeTab === 'proposed' && (
                      <select
                        value={proposedMonthFilter}
                        onChange={(e) => setProposedMonthFilter(e.target.value)}
                        className="rounded-md border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-700"
                      >
                        <option value="all">{t.allProposedMonths}</option>
                        {proposedMonthOptions.map((m) => (
                          <option key={m} value={m}>
                            {m}
                          </option>
                        ))}
                      </select>
                    )}

                    <select
                      value={residenceFilter}
                      onChange={(e) => setResidenceFilter(e.target.value)}
                      aria-label={uiLang === 'jp' ? '現在地フィルター' : 'Lọc theo nơi ở hiện tại'}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs font-semibold text-[#0F172A] focus:border-[#16A34A] focus:outline-none max-w-[230px]"
                    >
                      <option value="all">
                        📍 {uiLang === 'jp' ? '現在地: すべて' : 'Nơi ở: Tất cả'}
                      </option>
                      {residencePrefectureOptions.prefectures.map((pref) => (
                        <option key={pref.name} value={pref.name}>
                          📍 {pref.name}在住 ({pref.count})
                        </option>
                      ))}
                      <option value="unconfirmed">
                        ❓ 現在地未確認（未記入） ({residencePrefectureOptions.unconfirmedCount})
                      </option>
                    </select>

                    {(searchQuery ||
                      statusFilter !== 'all' ||
                      industryFilter !== 'all' ||
                      nationalityFilter !== 'all' ||
                      proposedCompanyFilter !== 'all' ||
                      residenceFilter !== 'all' ||
                      replyQueueFilter !== 'all' ||
                      triageStatusFilter !== 'all' ||
                      (activeTab === 'school' && schoolNameFilter !== 'all') ||
                      proposedMonthFilter !== 'all' ||
                      careFilter !== 'all' ||
                      freeJinzaiOnlyFilter ||
                      eigyoWaitingOnlyFilter ||
                      proposedStageFilter !== 'all') && (
                      <button
                        type="button"
                        onClick={() => {
                          setSearchQuery('');
                          setStatusFilter('all');
                          setIndustryFilter('all');
                          setNationalityFilter('all');
                          setProposedCompanyFilter('all');
                          setSchoolNameFilter('all');
                          setProposedMonthFilter('all');
                          setCareFilter('all');
                          setProposedStageFilter('all');
                          setFreeJinzaiOnlyFilter(false);
                          setEigyoWaitingOnlyFilter(false);
                          setDeclineReasonQuery('');
                          setReplyQueueFilter('all');
                          setTriageStatusFilter('all');
                          setResidenceFilter('all');
                        }}
                        className="rounded-md border border-[#E2E8F0] bg-white px-2.5 py-2 text-xs font-semibold text-[#64748B] hover:bg-[#F8FAFC] hover:text-[#0F172A] whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        {t.resetFilters}
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={async () => {
                        const ok = await copyTextSafely(SHARED_MENDAN_BOOKING_URL);
                        showToast(
                          ok
                            ? uiLang === 'jp'
                              ? `🗓️ 面談予約URLをコピーしました: ${SHARED_MENDAN_BOOKING_URL}`
                              : `🗓️ Đã copy link đặt lịch Mendan: ${SHARED_MENDAN_BOOKING_URL}`
                            : t.toasts.copyFailed
                        );
                      }}
                      title={SHARED_MENDAN_BOOKING_URL}
                      className="inline-flex items-center gap-1 rounded-md border border-indigo-300 bg-indigo-50 px-2.5 py-2 text-xs font-semibold text-indigo-800 hover:bg-indigo-100 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      🗓️ 面談予約URLコピー
                    </button>

                    <button
                      type="button"
                      onClick={handleOpenCandidateNationalityAudit}
                      className="inline-flex items-center gap-1 rounded-md border border-amber-300 bg-amber-50 px-2.5 py-2 text-xs font-semibold text-amber-800 hover:bg-amber-100 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
                      {t.autoFixNatBtn}
                    </button>

                    <button
                      type="button"
                      onClick={handleDataCleanupAndReclassify}
                      className="inline-flex items-center gap-1 rounded-md border border-sky-300 bg-sky-50 px-2.5 py-2 text-xs font-semibold text-sky-800 hover:bg-sky-100 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
                      {t.dataCleanupBtn}
                    </button>

                    <button
                      type="button"
                      onClick={handleMergeDuplicateProfiles}
                      className="inline-flex items-center gap-1 rounded-md border border-purple-300 bg-purple-50 px-2.5 py-2 text-xs font-semibold text-purple-800 hover:bg-purple-100 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      <Users className="h-3.5 w-3.5" aria-hidden="true" />
                      {t.mergeDupBtn}
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        setFbChatMode('new');
                        setFbChatChannel(
                          activeTab === 'company'
                            ? 'company'
                            : activeTab === 'line'
                            ? 'line'
                            : activeTab === 'ptChannel'
                            ? 'pt'
                            : activeTab === 'other'
                            ? 'other'
                            : activeTab === 'school'
                            ? 'school'
                            : 'personal'
                        );
                        setFbChatRawText('');
                        setFbChatModalOpen(true);
                      }}
                      className="rounded-md border border-[#E2E8F0] bg-white px-3 py-2 text-xs font-semibold text-[#0F172A] hover:border-[#CBD5E1] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      {t.fbChatRegister}
                    </button>

                    <button
                      type="button"
                      onClick={() => candidateExcelInputRef.current?.click()}
                      className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
                      title={
                        uiLang === 'jp'
                          ? 'Googleフォーム回答等のExcel(.xlsx/.csv)からRC担当フィルタ・重複チェック付きで一括取込'
                          : 'Import hàng loạt từ file Excel/CSV Google Form (tự lọc RC担当 & gộp trùng lặp)'
                      }
                    >
                      <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
                      {uiLang === 'jp' ? 'Excel/CSV読込' : 'Import Excel'}
                    </button>

                    <button
                      type="button"
                      onClick={() =>
                        setEditingPerson({
                          isSchool: activeTab === 'school',
                          isNew: true,
                          data: {
                            id: `cand_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
                            kintoneId: '',
                            name: '',
                            fbName: '',
                            fbProfileUrl: '',
                            channel:
                              activeTab === 'company'
                                ? 'company'
                                : activeTab === 'line'
                                ? 'line'
                                : activeTab === 'ptChannel'
                                ? 'pt'
                                : activeTab === 'other'
                                ? 'other'
                                : activeTab === 'school'
                                ? 'school'
                                : 'personal',
                            ptPartnerName: '',
                            nationality: '',
                            gender: '',
                            age: '',
                            birthDate: '',
                            jlpt: '要確認',
                            desiredIndustry: '',
                            desiredArea: '',
                            visaStatus: '',
                            visaExpiry: '',
                            passedExam: '',
                            japanExperience: '',
                            conversionGoal: '',
                            salaryExpectation: '',
                            startDate: '',
                            phone: '',
                            email: '',
                            address: '',
                            progressStatus: '新規相談',
                            proposedCompany: '',
                            mendanDate: '',
                            lastContactDate: new Date().toISOString().slice(0, 10),
                            negotiationLog: '',
                            memo: '',
                          },
                        })
                      }
                      className="rounded-md bg-[#16A34A] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      {t.newCandidate}
                    </button>
                  </div>

                  {/* Quick Care Filter Row + List/Card View Switcher */}
                  <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#E2E8F0] pt-2.5">
                    <div className="flex flex-wrap items-center gap-1.5">
                      {(
                        [
                          { id: 'all', label: t.careFilters.all },
                          { id: 'recent7', label: t.careFilters.recent7 },
                          { id: 'scheduled', label: t.careFilters.scheduled },
                          { id: 'recentMendan', label: t.careFilters.recentMendan },
                          { id: 'urgent', label: t.careFilters.urgent },
                          { id: 'declined', label: `${t.careFilters.declined} (${declinedPeopleCount})` },
                        ] as Array<{ id: CareFilterType; label: string }>
                      ).map((pill) => (
                        <button
                          key={pill.id}
                          type="button"
                          onClick={() => setCareFilter(pill.id)}
                          className={`rounded px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                            careFilter === pill.id
                              ? pill.id === 'declined'
                                ? 'bg-rose-600 text-white'
                                : 'bg-[#16A34A] text-white'
                              : 'border border-[#E2E8F0] bg-[#F8FAFC] text-[#64748B] hover:text-[#0F172A]'
                          }`}
                        >
                          {pill.label}
                        </button>
                      ))}

                      {careFilter === 'declined' && (
                        <input
                          type="text"
                          value={declineReasonQuery}
                          onChange={(e) => setDeclineReasonQuery(e.target.value)}
                          placeholder={t.declineReasonPlaceholder}
                          className="ml-1 w-60 rounded border border-rose-200 bg-rose-50/40 px-2.5 py-1 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:outline-none"
                        />
                      )}
                    </div>

                    {/* Segmented List / Card View Switcher + Sort Order */}
                    <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        onClick={() =>
                          setCandidateSortDir((prev) => (prev === 'newest' ? 'queue' : 'newest'))
                        }
                        className={`rounded border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap cursor-pointer ${
                          candidateSortDir === 'newest' || candidateSortDir === 'queue'
                            ? 'border-emerald-300 bg-emerald-50 text-emerald-800'
                            : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#64748B] hover:text-[#0F172A]'
                        }`}
                      >
                        ⬇️ 新しい順（直近・最新）
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          setCandidateSortDir((prev) => (prev === 'oldest' ? 'queue' : 'oldest'))
                        }
                        className={`rounded border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap cursor-pointer ${
                          candidateSortDir === 'oldest'
                            ? 'border-amber-400 bg-amber-50 text-amber-900'
                            : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#64748B] hover:text-[#0F172A]'
                        }`}
                      >
                        ⬆️ 古い順（最長未連絡順）
                      </button>

                      <div className="inline-flex items-center rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-0.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => setCandidateViewMode('list')}
                          className={`rounded px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                            candidateViewMode === 'list'
                              ? 'bg-white text-[#0F172A] shadow-sm'
                              : 'text-[#64748B] hover:text-[#0F172A]'
                          }`}
                        >
                          {t.viewMode.list}
                        </button>
                        <button
                          type="button"
                          onClick={() => setCandidateViewMode('card')}
                          className={`rounded px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                            candidateViewMode === 'card'
                              ? 'bg-white text-[#0F172A] shadow-sm'
                              : 'text-[#64748B] hover:text-[#0F172A]'
                          }`}
                        >
                          {t.viewMode.card}
                        </button>
                      </div>
                    </div>
                  </div>

                  {/* Queue Priority & Triage Filter Pills */}
                  <div className="flex flex-wrap items-center gap-1.5 border-t border-[#E2E8F0] pt-2">
                    {(
                      [
                        { id: 'unsent', label: '🆕 未送信のみ', activeClass: 'bg-sky-600 text-white' },
                        { id: 'replied', label: '🔥 返信ありのみ', activeClass: 'bg-rose-600 text-white' },
                        { id: 'waiting_reply', label: '📤 返信待ちのみ', activeClass: 'bg-slate-700 text-white' },
                        { id: 'proxy_referral', label: '👥 友人・第三者経由', activeClass: 'bg-indigo-600 text-white' },
                      ] as const
                    ).map((qp) => (
                      <button
                        key={qp.id}
                        type="button"
                        onClick={() =>
                          setReplyQueueFilter((prev) => (prev === qp.id ? 'all' : qp.id))
                        }
                        className={`rounded px-2 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                          replyQueueFilter === qp.id
                            ? qp.activeClass
                            : 'border border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:text-[#0F172A]'
                        }`}
                      >
                        {qp.label}
                      </button>
                    ))}
                    <span className="mx-1 text-[#CBD5E1]">|</span>
                    {(
                      [
                        { id: 'open_search', label: '🔍 オーダー開拓中' },
                        { id: 'paused_exam', label: '⏸️ 保留・試験待ち' },
                        { id: 'self_waiting', label: '💤 本人連絡待ち' },
                        {
                          id: 'consultation_closed',
                          label: `🗂️ 相談終了（未推薦） (${consultationClosedCount})`,
                        },
                        { id: 'other_accepted', label: '🎉 他社決定' },
                        { id: 'account_lost', label: '🔒 アカウント紛失' },
                        { id: 'no_response', label: '📵 連絡不通' },
                        { id: 'declined_all', label: `辞退者 (${declinedPeopleCount})` },
                        { id: 'show_all', label: 'すべて表示' },
                      ] as const
                    ).map((tp) => (
                      <button
                        key={tp.id}
                        type="button"
                        onClick={() =>
                          setTriageStatusFilter((prev) => (prev === tp.id ? 'all' : tp.id))
                        }
                        className={`rounded px-2 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap cursor-pointer ${
                          triageStatusFilter === tp.id
                            ? 'bg-[#0F172A] text-white'
                            : 'border border-[#E2E8F0] bg-white text-[#475569] hover:border-[#94A3B8] hover:text-[#0F172A]'
                        }`}
                      >
                        {tp.label}
                      </button>
                    ))}
                  </div>

                  {/* Japanese Language School Filter Pills when activeTab === 'school' */}
                  {activeTab === 'school' && schoolNameFilterOptions.length > 0 && (
                    <div className="flex flex-wrap items-center gap-1.5 border-t border-[#E2E8F0] pt-2.5">
                      <span className="mr-1 font-mono text-[10px] font-semibold uppercase tracking-wider text-indigo-700">
                        🏫 {uiLang === 'jp' ? '学校名:' : 'Trường:'}
                      </span>
                      <button
                        type="button"
                        onClick={() => setSchoolNameFilter('all')}
                        className={`rounded px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                          schoolNameFilter === 'all'
                            ? 'bg-indigo-600 text-white'
                            : 'border border-indigo-200 bg-indigo-50/50 text-indigo-800 hover:bg-indigo-100'
                        }`}
                      >
                        {uiLang === 'jp' ? 'すべて' : 'Tất cả'} ({schoolCandidates.length})
                      </button>
                      {schoolNameFilterOptions.map((opt) => (
                        <button
                          key={opt.value}
                          type="button"
                          onClick={() =>
                            setSchoolNameFilter((prev) =>
                              prev === opt.value ? 'all' : opt.value
                            )
                          }
                          className={`rounded px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                            schoolNameFilter === opt.value
                              ? 'bg-indigo-600 text-white shadow-xs'
                              : 'border border-[#E2E8F0] bg-[#F8FAFC] text-[#334155] hover:border-indigo-300 hover:bg-indigo-50 hover:text-indigo-800'
                          }`}
                        >
                          {opt.label}
                        </button>
                      ))}
                      {schoolUnsetCount > 0 && (
                        <button
                          type="button"
                          onClick={() =>
                            setSchoolNameFilter((prev) =>
                              prev === '__UNSET__' ? 'all' : '__UNSET__'
                            )
                          }
                          className={`rounded px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                            schoolNameFilter === '__UNSET__'
                              ? 'bg-slate-700 text-white'
                              : 'border border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100'
                          }`}
                        >
                          {uiLang === 'jp' ? '学校名未設定' : 'Chưa rõ trường'} ({schoolUnsetCount})
                        </button>
                      )}
                    </div>
                  )}

                  {/* Proposed Tab 3-Subtab Pipeline Bar */}
                  {activeTab === 'proposed' && (
                    <div className="space-y-2 border-t border-[#E2E8F0] pt-2.5">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="mr-1 font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                          {t.stageLabel}
                        </span>
                        {(
                          [
                            {
                              id: 'in_progress',
                              label: `${t.proposedGroups.inProgress} (${proposedStageCounts.in_progress})`,
                              activeClass: 'bg-sky-600 text-white',
                            },
                            {
                              id: 'naitei',
                              label: `${t.proposedGroups.naitei} (${proposedStageCounts.naitei})`,
                              activeClass: 'bg-[#16A34A] text-white',
                            },
                            {
                              id: 'failed',
                              label: `${t.proposedGroups.failed} (${proposedStageCounts.failed})`,
                              activeClass: 'bg-violet-600 text-white',
                            },
                            {
                              id: 'jitai',
                              label: `${t.proposedGroups.jitai} (${proposedStageCounts.jitai})`,
                              activeClass: 'bg-rose-600 text-white',
                            },
                            {
                              id: 'all',
                              label: `${t.proposedGroups.all} (${proposedStageCounts.all})`,
                              activeClass: 'bg-[#0F172A] text-white',
                            },
                          ] as Array<{
                            id: ProposedGroupFilter;
                            label: string;
                            activeClass: string;
                          }>
                        ).map((stPill) => (
                          <button
                            key={stPill.id}
                            type="button"
                            onClick={() => {
                              setProposedStageFilter(stPill.id);
                              if (stPill.id !== 'jitai') setJitaiSubFilter('all');
                            }}
                            className={`rounded px-3 py-1.5 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                              proposedStageFilter === stPill.id
                                ? stPill.activeClass
                                : 'border border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:text-[#0F172A]'
                            }`}
                          >
                            {stPill.label}
                          </button>
                        ))}
                        <button
                          type="button"
                          onClick={() => setFreeJinzaiOnlyFilter((prev) => !prev)}
                          title={
                            uiLang === 'jp'
                              ? 'フリー人材として営業提案した候補者のみ表示'
                              : 'Chỉ hiển thị ứng viên đang gửi ở chế độ Free Jinzai'
                          }
                          className={`rounded px-3 py-1.5 text-[11px] font-bold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                            freeJinzaiOnlyFilter
                              ? 'bg-amber-500 text-white shadow-xs'
                              : 'border border-amber-300 bg-amber-50 text-amber-900 hover:bg-amber-100'
                          }`}
                        >
                          🌟 フリー人材のみ ({proposedStageCounts.freeJinzai})
                        </button>
                        <button
                          type="button"
                          onClick={() => setEigyoWaitingOnlyFilter((prev) => !prev)}
                          title={
                            uiLang === 'jp'
                              ? '推薦から5日以上経過し、まだ面接日程・選考結果が出ていない候補者を抽出'
                              : 'Lọc nhanh hồ sơ đã đề xuất quá 5 ngày mà chưa có lịch PV hoặc kết quả mới'
                          }
                          className={`rounded px-3 py-1.5 text-[11px] font-bold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                            eigyoWaitingOnlyFilter
                              ? 'bg-orange-600 text-white shadow-xs'
                              : 'border border-orange-300 bg-orange-50 text-orange-900 hover:bg-orange-100'
                          }`}
                        >
                          ⏳ 営業返答待ち・要催促 ({proposedStageCounts.eigyoWaiting})
                        </button>
                      </div>

                      {proposedStageFilter === 'jitai' && (
                        <div className="flex flex-wrap items-center gap-1.5 pl-1">
                          {(
                            [
                              {
                                id: 'all',
                                label: `${t.jitaiSub.all} (${proposedStageCounts.jitai})`,
                                tone: 'neutral',
                              },
                              {
                                id: '内定辞退',
                                label: `⚠️ ${t.jitaiSub.naiteiJitai} (${proposedStageCounts.jitaiBreakdown['内定辞退']})`,
                                tone: 'orange',
                              },
                              {
                                id: '選考中辞退',
                                label: `${t.jitaiSub.midJitai} (${proposedStageCounts.jitaiBreakdown['選考中辞退']})`,
                                tone: 'amber',
                              },
                              {
                                id: '他社内定・支援終了',
                                label: `${t.jitaiSub.otherAccepted} (${proposedStageCounts.jitaiBreakdown['他社内定・支援終了']})`,
                                tone: 'rose',
                              },
                              {
                                id: '辞退・終了（連絡不通）',
                                label: `${t.jitaiSub.noResponseClose} (${proposedStageCounts.jitaiBreakdown['辞退・終了（連絡不通）']})`,
                                tone: 'rose',
                              },
                              ...(proposedStageCounts.jitaiBreakdown['辞退・終了'] > 0
                                ? [
                                    {
                                      id: '辞退・終了' as JitaiSubFilter,
                                      label: `${t.jitaiSub.legacyDecline} (${proposedStageCounts.jitaiBreakdown['辞退・終了']})`,
                                      tone: 'neutral',
                                    },
                                  ]
                                : []),
                            ] as Array<{ id: JitaiSubFilter; label: string; tone: string }>
                          ).map((sub) => (
                            <button
                              key={sub.id}
                              type="button"
                              onClick={() => setJitaiSubFilter(sub.id)}
                              className={`rounded border px-2.5 py-1 text-[11px] font-semibold transition-colors whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                                jitaiSubFilter === sub.id
                                  ? sub.tone === 'orange'
                                    ? 'border-orange-500 bg-orange-600 text-white'
                                    : sub.tone === 'rose'
                                    ? 'border-rose-600 bg-rose-600 text-white'
                                    : sub.tone === 'amber'
                                    ? 'border-amber-600 bg-amber-600 text-white'
                                    : 'border-[#0F172A] bg-[#0F172A] text-white'
                                  : sub.tone === 'orange'
                                  ? 'border-orange-300 bg-orange-50 text-orange-800 hover:bg-orange-100'
                                  : 'border-[#E2E8F0] bg-white text-[#475569] hover:border-[#CBD5E1]'
                              }`}
                            >
                              {sub.label}
                            </button>
                          ))}
                        </div>
                      )}
                    </div>
                  )}
                </div>

                {filteredCandidates.length === 0 ? (
                  <div className="rounded-lg border border-dashed border-[#CBD5E1] bg-white p-10 text-center text-sm font-semibold text-[#64748B]">
                    {t.noCandidateMatch}
                  </div>
                ) : candidateViewMode === 'list' ? (
                  <div className="overflow-x-auto rounded-lg border border-[#E2E8F0] bg-white shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                    <table className="w-full min-w-[820px] border-collapse text-left text-xs">
                      <thead className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                        <tr>
                          <th className="px-3.5 py-2.5">{t.listCols.nameNat}</th>
                          <th className="px-3 py-2.5">{t.listCols.companyIndustry}</th>
                          <th className="px-3 py-2.5">{t.listCols.status}</th>
                          <th className="px-3 py-2.5">{t.listCols.nextDateVisa}</th>
                          <th className="px-3.5 py-2.5">{t.listCols.latestNote}</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-[#E2E8F0]">
                        {visibleCandidates.map((person) => {
                          const isSchool = Boolean(person._isSchool || person.channel === 'school');
                          const displayName = getCandidateDisplayName(person, uiLang);
                          const proposedComp = getEffectiveProposedCompany(person);
                          const naiteiOrProposed = person.naiteiCompany || proposedComp;
                          const mendanInfo = extractNormalizedMendanInfo(person);
                          const fbMessengerUrl = getSafeFacebookMessengerUrl(person);
                          const st = person.progressStatus || '新規相談';
                          const isNaiteiJitai = st === '内定辞退';
                          const isNaitei = PROPOSED_NAITEI_STATUSES.includes(st);
                          const isFailed = PROPOSED_FAILED_STATUSES.includes(st);
                          const isJitai = PROPOSED_JITAI_STATUSES.includes(st);
                          const rawNote =
                            extractDeclineReason(person) ||
                            person.negotiationLog ||
                            person.memo ||
                            '';
                          const firstNoteLine = rawNote
                            .split('\n')
                            .map((s) => s.trim())
                            .find(Boolean) || '-';
                          const nextDateDisplay =
                            person.visaSubmissionDeadline
                              ? `🛂 ${person.visaSubmissionDeadline}`
                              : person.expectedJoinDate
                              ? `🎉 ${person.expectedJoinDate}`
                              : person.interviewDate ||
                                mendanInfo.dateLabel ||
                                person.lastContactDate ||
                                '-';

                          return (
                            <tr
                              key={person.id}
                              className={`transition-colors hover:bg-[#F8FAFC] ${
                                isNaiteiJitai ? 'bg-orange-50/30' : ''
                              }`}
                            >
                              <td className="px-3.5 py-2.5 align-top">
                                <div className="flex flex-wrap items-center gap-1.5">
                                  {person.kintoneId && (
                                    <span className="rounded border border-blue-200 bg-blue-50 px-1 py-0.2 font-mono text-[9px] font-bold text-blue-700">
                                      {person.kintoneId}
                                    </span>
                                  )}
                                  <button
                                    type="button"
                                    onClick={() => setDrawerCandidateId(person.id)}
                                    className="font-semibold text-[#0F172A] hover:text-[#16A34A] hover:underline text-left cursor-pointer"
                                  >
                                    {displayName}
                                  </button>
                                  {person.fbName &&
                                    !isInvalidDisplayName(person.fbName) &&
                                    person.fbName !== displayName && (
                                      <span className="font-mono text-[10px] font-medium text-sky-700">
                                        FB: {person.fbName}
                                      </span>
                                    )}
                                  <button
                                    type="button"
                                    onClick={() => handleToggleFbPersonalVsCompany(person, isSchool)}
                                    title={
                                      uiLang === 'jp'
                                        ? 'FB個人 ⇄ FB会社公式 を切替'
                                        : 'Đổi nhanh FB Cá nhân ⇄ FB Công ty'
                                    }
                                    className="rounded border border-sky-200 bg-sky-50 px-1 py-0.2 text-[9px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
                                  >
                                    ↔️ {person.channel === 'company' ? '会社' : '個人'}
                                  </button>
                                  {person.channel === 'pt' && (
                                    <span className="rounded border border-purple-200 bg-purple-50 px-1 py-0.2 text-[9px] font-semibold text-purple-800">
                                      🤝 {person.ptPartnerName || 'PT'}
                                    </span>
                                  )}
                                  {person.contactChannelType === 'friend_free' && (
                                    <span className="rounded border border-indigo-200 bg-indigo-50 px-1 py-0.2 text-[9px] font-semibold text-indigo-800">
                                      👥 友人経由{person.proxyContactName ? `: ${person.proxyContactName}` : ''}
                                    </span>
                                  )}
                                  {person.contactChannelType === 'third_party_paid' && (
                                    <span className="rounded border border-amber-300 bg-amber-50 px-1 py-0.2 text-[9px] font-semibold text-amber-900">
                                      🤝 第三者紹介{person.proxyContactName ? `: ${person.proxyContactName}` : ''}
                                    </span>
                                  )}
                                  {fbMessengerUrl ? (
                                    <a
                                      href={fbMessengerUrl}
                                      target="_blank"
                                      rel="noopener noreferrer"
                                      title={t.openMessengerBtn}
                                      className="inline-flex items-center rounded border border-sky-200 bg-sky-50 p-1 text-sky-700 hover:bg-sky-100 shrink-0"
                                    >
                                      <MessageCircle className="h-3 w-3" aria-hidden="true" />
                                    </a>
                                  ) : person.fbSenderId ? (
                                    <a
                                      href="https://business.facebook.com/latest/inbox/all"
                                      target="_blank"
                                      rel="noopener noreferrer"
                                      title={t.fbInboxBtn}
                                      className="inline-flex items-center rounded border border-sky-200 bg-sky-50 p-1 text-sky-700 hover:bg-sky-100 shrink-0"
                                    >
                                      <MessageCircle className="h-3 w-3" aria-hidden="true" />
                                    </a>
                                  ) : null}
                                </div>
                                <div className="mt-0.5 flex flex-wrap items-center gap-1.5 text-[11px] text-[#64748B]">
                                  <select
                                    aria-label={uiLang === 'jp' ? '国籍変更' : 'Sửa quốc tịch'}
                                    value={
                                      (CANDIDATE_NATIONALITIES as readonly string[]).includes(
                                        person.nationality || ''
                                      )
                                        ? person.nationality || ''
                                        : 'その他'
                                    }
                                    onChange={(e) => {
                                      const nextNat = e.target.value;
                                      const updater = (list: Candidate[]) =>
                                        list.map((c) =>
                                          c.id === person.id
                                            ? {
                                                ...c,
                                                nationality: nextNat,
                                                nationalityManuallyEdited: true,
                                              }
                                            : c
                                        );
                                      if (isSchool) setSchoolStudents(updater);
                                      else setCandidates(updater);
                                    }}
                                    className="rounded border border-transparent bg-transparent py-0.5 text-[11px] text-[#475569] hover:border-[#E2E8F0] hover:bg-white focus:border-[#16A34A] focus:bg-white focus:outline-none cursor-pointer"
                                  >
                                    {!(CANDIDATE_NATIONALITIES as readonly string[]).includes(
                                      person.nationality || ''
                                    ) &&
                                      person.nationality && (
                                        <option value={person.nationality}>
                                          {person.nationality}
                                        </option>
                                      )}
                                    {CANDIDATE_NATIONALITIES.map((nat) => (
                                      <option key={nat} value={nat}>
                                        {nat}
                                      </option>
                                    ))}
                                  </select>
                                  {person.jlpt && person.jlpt !== '要確認' && (
                                    <span className="rounded bg-emerald-50 px-1 py-0.2 font-mono text-[10px] font-semibold text-emerald-700">
                                      {person.jlpt}
                                    </span>
                                  )}
                                  {(() => {
                                    const vMeta = getVisaExpiryBadgeMeta(person.visaExpiry, uiLang);
                                    if (!vMeta.isUrgent) return null;
                                    return (
                                      <span
                                        className={`rounded border px-1 py-0.2 font-mono text-[9px] font-bold ${
                                          vMeta.isExpired || vMeta.daysLeft <= 30
                                            ? 'border-rose-300 bg-rose-50 text-rose-700'
                                            : 'border-amber-300 bg-amber-50 text-amber-800'
                                        }`}
                                      >
                                        {vMeta.label}
                                      </span>
                                    );
                                  })()}
                                  {isStale7DayProposal(person) && (
                                    <span className="rounded border border-rose-300 bg-rose-50 px-1 py-0.5 font-mono text-[9px] font-bold text-rose-700">
                                      {t.stale7DaysBadge}
                                    </span>
                                  )}
                                  {(() => {
                                    const confirmedPref = extractConfirmedResidencePrefecture(person.address);
                                    if (!confirmedPref) return null;
                                    return (
                                      <span className="rounded border border-emerald-200 bg-emerald-50 px-1 py-0.2 text-[9px] font-bold text-emerald-800">
                                        📍 {confirmedPref}在住
                                      </span>
                                    );
                                  })()}
                                  {(() => {
                                    const qSt = getEffectiveReplyQueueStatus(person);
                                    const sCount = person.sendAttemptCount || 0;
                                    const wDays = getWaitingReplyDays(person, getJstTodayYmd());
                                    if (qSt === 'replied') {
                                      return (
                                        <span className="rounded border border-rose-300 bg-rose-50 px-1 py-0.2 font-mono text-[9px] font-bold text-rose-700">
                                          🔥 返信あり
                                        </span>
                                      );
                                    }
                                    if (qSt === 'waiting_reply') {
                                      return (
                                        <>
                                          <span className="rounded border border-slate-300 bg-slate-100 px-1 py-0.2 font-mono text-[9px] font-bold text-slate-700">
                                            📤 送信{Math.max(1, sCount)}回
                                          </span>
                                          {wDays >= 3 && (
                                            <span className="rounded border border-amber-300 bg-amber-50 px-1 py-0.2 font-mono text-[9px] font-bold text-amber-800">
                                              ⏰ 未返信{wDays}日
                                            </span>
                                          )}
                                        </>
                                      );
                                    }
                                    return (
                                      <span className="rounded border border-sky-200 bg-sky-50 px-1 py-0.2 font-mono text-[9px] font-bold text-sky-700">
                                        🆕 未送信
                                      </span>
                                    );
                                  })()}
                                </div>
                                {(() => {
                                  const effSchool = getEffectiveCandidateSchoolName(person);
                                  const effGradDisplay = formatGraduationDateDisplay(
                                    getEffectiveCandidateGraduationDate(person)
                                  );
                                  if (!effSchool && !effGradDisplay) return null;
                                  return (
                                    <div className="mt-1 flex flex-wrap items-center gap-1">
                                      <span className="inline-flex items-center gap-1 rounded border border-indigo-200 bg-indigo-50 px-1.5 py-0.5 text-[10px] font-bold text-indigo-800">
                                        🏫 {effSchool || (uiLang === 'jp' ? '学校未設定' : 'Chưa rõ trường')}
                                        {effGradDisplay ? ` · 🎓 ${effGradDisplay}` : ''}
                                      </span>
                                    </div>
                                  );
                                })()}
                              </td>

                              <td className="px-3 py-2.5 align-top">
                                <div className="flex flex-wrap items-center gap-1.5">
                                  <span className="font-medium text-[#0F172A]">
                                    {naiteiOrProposed || '-'}
                                  </span>
                                  {isNaiteiJitai && (
                                    <span className="rounded border border-orange-300 bg-orange-100 px-1.5 py-0.5 text-[10px] font-bold text-orange-800 whitespace-nowrap">
                                      ⚠️ 内定辞退
                                    </span>
                                  )}
                                </div>
                                <div className="mt-0.5 text-[11px] text-[#64748B]">
                                  {person.desiredIndustry || t.cardLabels.unset}
                                  {person.desiredArea ? ` · ${person.desiredArea}` : ''}
                                </div>
                                {(() => {
                                  const matchEval = visibleJobMatchMap.get(person.id);
                                  const matchCount = matchEval?.matches?.length || 0;
                                  if (matchCount === 0) return null;
                                  return (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setQuickJobMatchPopup({
                                          personId: person.id,
                                          isSchool,
                                        })
                                      }
                                      title={
                                        uiLang === 'jp'
                                          ? '希望分野・エリア・日本語レベルに合致する公開求人を表示して提案'
                                          : 'Xem các đơn Kyujin khớp ngành, khu vực & JLPT để tiến cử nhanh'
                                      }
                                      className="mt-1 inline-flex items-center gap-1 rounded border border-emerald-300 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-bold text-emerald-800 hover:bg-emerald-100 cursor-pointer"
                                    >
                                      🎯 合致求人 {matchCount}件
                                    </button>
                                  );
                                })()}
                              </td>

                              <td className="px-3 py-2.5 align-top">
                                <div className="flex flex-wrap items-center gap-1">
                                  <select
                                    value={st}
                                    onChange={(e) =>
                                      handleStatusTransitionRequest(person, isSchool, e.target.value)
                                    }
                                    className={`rounded border px-2 py-1 text-[11px] font-semibold focus:border-[#16A34A] focus:outline-none cursor-pointer ${
                                      isNaiteiJitai
                                        ? 'border-orange-300 bg-orange-50 text-orange-800'
                                        : isNaitei
                                        ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                                        : isFailed
                                        ? 'border-violet-200 bg-violet-50 text-violet-800'
                                        : isJitai
                                        ? 'border-rose-200 bg-rose-50 text-rose-700'
                                        : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#0F172A]'
                                    }`}
                                  >
                                    {PROGRESS_STATUSES.map((opt) => (
                                      <option key={opt} value={opt}>
                                        {opt}
                                      </option>
                                    ))}
                                  </select>
                                  {(() => {
                                    const postIv = assessPostInterviewOverdue24h(person);
                                    if (postIv.isOverdue) {
                                      return (
                                        <div className="mt-1 flex w-full flex-wrap items-center gap-1">
                                          <span className="rounded border border-amber-300 bg-amber-50 px-1.5 py-0.5 text-[10px] font-bold text-amber-900 whitespace-nowrap">
                                            ⚠️ 面接結果未入力
                                          </span>
                                          <button
                                            type="button"
                                            onClick={() =>
                                              handleStatusTransitionRequest(person, isSchool, '内定')
                                            }
                                            className="rounded border border-emerald-400 bg-emerald-600 px-1.5 py-0.5 text-[10px] font-bold text-white hover:bg-emerald-700 whitespace-nowrap cursor-pointer"
                                          >
                                            🎉 内定
                                          </button>
                                          {st === '1次面接予定' && (
                                            <button
                                              type="button"
                                              onClick={() =>
                                                handleStatusTransitionRequest(
                                                  person,
                                                  isSchool,
                                                  '2次面接予定'
                                                )
                                              }
                                              className="rounded border border-sky-300 bg-sky-50 px-1.5 py-0.5 text-[10px] font-bold text-sky-800 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                                            >
                                              ➡️ 2次面接
                                            </button>
                                          )}
                                          <button
                                            type="button"
                                            onClick={() =>
                                              handleStatusTransitionRequest(
                                                person,
                                                isSchool,
                                                '不合格'
                                              )
                                            }
                                            className="rounded border border-rose-300 bg-rose-50 px-1.5 py-0.5 text-[10px] font-bold text-rose-700 hover:bg-rose-100 whitespace-nowrap cursor-pointer"
                                          >
                                            ❌ 不合格
                                          </button>
                                        </div>
                                      );
                                    }
                                    const shortcuts = getNextStepShortcuts(st);
                                    if (shortcuts.length === 0) return null;
                                    return shortcuts.map((sc) => (
                                      <button
                                        key={sc.nextStatus}
                                        type="button"
                                        onClick={() =>
                                          handleStatusTransitionRequest(
                                            person,
                                            isSchool,
                                            sc.nextStatus
                                          )
                                        }
                                        title={`${st} → ${sc.nextStatus}`}
                                        className={`rounded border px-1.5 py-0.5 text-[10px] font-bold whitespace-nowrap cursor-pointer ${
                                          sc.tone === 'emerald'
                                            ? 'border-emerald-300 bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                                            : sc.tone === 'rose'
                                            ? 'border-rose-300 bg-rose-50 text-rose-700 hover:bg-rose-100'
                                            : sc.tone === 'amber'
                                            ? 'border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
                                            : 'border-sky-300 bg-sky-50 text-sky-800 hover:bg-sky-100'
                                        }`}
                                      >
                                        {sc.labelJa}
                                      </button>
                                    ));
                                  })()}
                                </div>
                              </td>

                              <td className="px-3 py-2.5 align-top font-mono text-[11px] tabular-nums">
                                <div className="font-medium text-[#0F172A]">{nextDateDisplay}</div>
                                {!isJitai &&
                                  !isFailed &&
                                  (isActualProposedRecord(person) ||
                                    activeTab === 'proposed' ||
                                    Boolean(person.proposalDate)) && (
                                    <div className="mt-1 flex items-center gap-1 text-[10px] text-[#475569]">
                                      <span title={t.proposalDateLabel}>📤</span>
                                      <input
                                        type="date"
                                        aria-label={t.proposalDateLabel}
                                        value={person.proposalDate || ''}
                                        onChange={(e) =>
                                          handleQuickUpdateProposalDate(
                                            person.id,
                                            isSchool,
                                            e.target.value
                                          )
                                        }
                                        className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-1 py-0.5 font-mono text-[10px] text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                                      />
                                    </div>
                                  )}
                                {person.visaExpiry && (
                                  <div className="mt-0.5 text-[10px] text-rose-700">
                                    Visa: {person.visaExpiry}
                                  </div>
                                )}
                              </td>

                              <td className="px-3.5 py-2.5 align-top">
                                <div className="flex items-start justify-between gap-2">
                                  <span
                                    title={rawNote}
                                    className="line-clamp-2 max-w-[240px] text-[11px] text-[#475569]"
                                  >
                                    {firstNoteLine}
                                  </span>
                                  <div className="flex items-center gap-1 shrink-0">
                                    {['企業提案中', '書類選考中', '面接調整中', '結果待ち'].includes(st) && (
                                      <div className="inline-flex items-center gap-1">
                                        <button
                                          type="button"
                                          onClick={() => openEigyoFollowUpModal(person)}
                                          title={
                                            uiLang === 'jp'
                                              ? '営業確認メッセージをプレビュー・編集してコピー（Hỏi tiến độ Eigyo）'
                                              : 'Xem trước & chỉnh sửa tin nhắn hỏi tiến độ Eigyo'
                                          }
                                          className="rounded border border-sky-300 bg-sky-50 px-1.5 py-1 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                                        >
                                          {uiLang === 'jp' ? '📋 営業確認' : '📋 Hỏi tiến độ Eigyo'}
                                        </button>
                                        {(() => {
                                          const logs = Array.isArray(person.eigyoFollowUps)
                                            ? person.eigyoFollowUps
                                            : [];
                                          const wDays = getProposedWaitingDays(person);
                                          if (logs.length >= 1) {
                                            const last = logs[logs.length - 1];
                                            const mmdd =
                                              String(last?.date || '')
                                                .slice(5, 10)
                                                .replace('-', '/') || '--/--';
                                            return (
                                              <span className="rounded border border-indigo-200 bg-indigo-50 px-1.5 py-1 font-mono text-[10px] font-bold text-indigo-800 whitespace-nowrap">
                                                🔔 営業催促: {logs.length}回（最終 {mmdd}）
                                              </span>
                                            );
                                          }
                                          if (wDays !== null && wDays > 5) {
                                            return (
                                              <span className="rounded border border-amber-300 bg-amber-50 px-1.5 py-1 font-mono text-[10px] font-bold text-amber-800 whitespace-nowrap">
                                                ⚠️ 営業未催促（{wDays}日経過）
                                              </span>
                                            );
                                          }
                                          return (
                                            <span className="rounded border border-slate-200 bg-slate-50 px-1.5 py-1 font-mono text-[10px] font-semibold text-slate-600 whitespace-nowrap">
                                              営業催促: 0回
                                            </span>
                                          );
                                        })()}
                                      </div>
                                    )}
                                    {isNaitei && (
                                      <button
                                        type="button"
                                        onClick={() => handleTransferCandidateToWeeklyFollowup(person, isSchool)}
                                        title={
                                          uiLang === 'jp'
                                            ? '支援中特定技能一覧へコピー・移行（Chuyển sang đang shien）'
                                            : 'Chuyển sang danh sách Tokutei đang shien'
                                        }
                                        className={`rounded border px-1.5 py-1 text-[10px] font-semibold whitespace-nowrap cursor-pointer ${
                                          person.movedToWeeklyFollowupId
                                            ? 'border-teal-300 bg-teal-50 text-teal-800 hover:bg-teal-100'
                                            : 'border-emerald-500 bg-emerald-600 text-white hover:bg-emerald-700'
                                        }`}
                                      >
                                        {person.movedToWeeklyFollowupId
                                          ? uiLang === 'jp'
                                            ? '✅ 支援中'
                                            : '✅ Đang shien'
                                          : uiLang === 'jp'
                                          ? '🚀 支援中リストへ移行'
                                          : '🚀 Chuyển sang đang shien'}
                                      </button>
                                    )}
                                    {(person.contactAttemptCount || 0) > 0 && (
                                      <button
                                        type="button"
                                        onClick={() => handleQuickClearContactBadge(person, isSchool)}
                                        title={
                                          uiLang === 'jp'
                                            ? '1クリックで連絡済みに更新し、不通バッジを解除（Đã liên lạc）'
                                            : 'Đánh dấu Đã liên lạc hôm nay & xóa cảnh báo 📵'
                                        }
                                        className="rounded border border-emerald-300 bg-emerald-50 px-1.5 py-1 text-[10px] font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                                      >
                                        💬 {uiLang === 'jp' ? '連絡済' : 'Đã liên lạc'}
                                      </button>
                                    )}
                                    {(person.contactAttemptCount || 0) >= 3 &&
                                      ![...PROPOSED_NAITEI_STATUSES, ...PROPOSED_JITAI_STATUSES].includes(
                                        st
                                      ) && (
                                        <button
                                          type="button"
                                          onClick={() => {
                                            handleQuickStatusChange(
                                              person.id,
                                              isSchool,
                                              '辞退・終了（連絡不通）'
                                            );
                                            setReplyModal({
                                              person,
                                              scenario: 'no_response_close',
                                            });
                                          }}
                                          title={
                                            uiLang === 'jp'
                                              ? `${person.contactAttemptCount}回連絡済・連絡不通へ切替`
                                              : `Đã liên hệ ${person.contactAttemptCount} lần — Đóng mất liên lạc`
                                          }
                                          className="rounded border border-rose-300 bg-rose-50 px-1.5 py-1 text-[10px] font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap cursor-pointer"
                                        >
                                          📵 {person.contactAttemptCount}
                                        </button>
                                      )}
                                    {person.savedRirekisho?.draft && (
                                      <button
                                        type="button"
                                        onClick={() => openRirekishoModalForCandidate(person)}
                                        title={t.editSavedRirekishoBtn}
                                        className="rounded border border-emerald-300 bg-emerald-50 px-1.5 py-1 text-[10px] font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                                      >
                                        ✅ CV
                                      </button>
                                    )}
                                    <button
                                      type="button"
                                      onClick={() => setEigyoProposalModal({ person, isSchool })}
                                      title={
                                        uiLang === 'jp'
                                          ? '営業提案メッセージを作成・編集（企業指定 / フリー人材）'
                                          : 'Mở khung soạn tin nhắn tiến cử gửi Eigyo (Công ty / Free Jinzai)'
                                      }
                                      className="rounded border border-emerald-300 bg-emerald-50 px-1.5 py-1 text-[10px] font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                                    >
                                      📨 営業提案
                                    </button>
                                    {isFailed && (
                                      <button
                                        type="button"
                                        onClick={() => setFailureNoticeModal(person)}
                                        title={
                                          uiLang === 'jp'
                                            ? '不合格連絡文を作成してコピー'
                                            : 'Soạn tin nhắn báo kết quả Trượt để copy gửi ứng viên'
                                        }
                                        className="rounded border border-rose-300 bg-rose-50 px-1.5 py-1 text-[10px] font-semibold text-rose-800 hover:bg-rose-100 whitespace-nowrap cursor-pointer"
                                      >
                                        💬 不合格連絡作成
                                      </button>
                                    )}
                                    <button
                                      type="button"
                                      onClick={() =>
                                        handleMarkReplyQueueStatus(person, isSchool, 'replied')
                                      }
                                      title="🔥 返信あり（最優先表示）"
                                      className="rounded border border-rose-200 bg-white px-1.5 py-1 text-[10px] font-semibold text-rose-700 hover:bg-rose-50 whitespace-nowrap cursor-pointer"
                                    >
                                      💬 返信あり
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        handleMarkReplyQueueStatus(
                                          person,
                                          isSchool,
                                          'waiting_reply'
                                        )
                                      }
                                      title="📤 送信済（返信待ち・下段へ移動）"
                                      className="rounded border border-slate-300 bg-white px-1.5 py-1 text-[10px] font-semibold text-slate-700 hover:bg-slate-100 whitespace-nowrap cursor-pointer"
                                    >
                                      📤 送信済
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => setDrawerCandidateId(person.id)}
                                      className="rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A] hover:border-[#16A34A] hover:text-[#16A34A] whitespace-nowrap shrink-0 cursor-pointer"
                                    >
                                      {t.listCols.detailBtn}
                                    </button>
                                  </div>
                                </div>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                ) : (
                  <div className="space-y-3">{visibleCandidates.map(renderCandidateCard)}</div>
                )}

                {filteredCandidates.length > visibleCandidates.length && (
                  <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#E2E8F0] bg-white px-4 py-3 text-xs shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                    <span className="font-mono text-[11px] font-semibold text-[#64748B] tabular-nums">
                      {uiLang === 'jp'
                        ? `表示中: ${visibleCandidates.length}件 / 全${filteredCandidates.length}件`
                        : `Đang hiển thị ${visibleCandidates.length} / ${filteredCandidates.length} hồ sơ`}
                    </span>
                    <div className="flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setCandidateVisibleLimit((prev) => prev + 25)}
                        className="rounded-md border border-[#16A34A] bg-emerald-50 px-3 py-1.5 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 cursor-pointer"
                      >
                        {uiLang === 'jp'
                          ? `もっと見る (+25件 / 残り${filteredCandidates.length - visibleCandidates.length}件)`
                          : `Xem thêm (+25 / còn ${filteredCandidates.length - visibleCandidates.length})`}
                      </button>
                      <button
                        type="button"
                        onClick={() => setCandidateVisibleLimit(filteredCandidates.length)}
                        className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-[11px] font-semibold text-[#475569] hover:bg-white cursor-pointer"
                      >
                        {uiLang === 'jp' ? 'すべて表示' : 'Hiện tất cả'}
                      </button>
                    </div>
                  </div>
                )}
              </div>
            )}

            {/* KYUJIN MANAGEMENT TAB */}
            {activeTab === 'kyujin' && (
              <div
                className="space-y-4"
                onPaste={(e) => {
                  const img = extractFirstImageFromClipboard(e.clipboardData);
                  if (img) {
                    e.preventDefault();
                    void handleImportKyujinFileList([img]);
                  }
                }}
                onDragOver={(e) => e.preventDefault()}
                onDrop={(e) => {
                  e.preventDefault();
                  const dropped = Array.from(e.dataTransfer.files || []);
                  if (dropped.length > 0) {
                    void handleImportKyujinFileList(dropped);
                  }
                }}
              >
                <div className="space-y-3 rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        disabled={isImportingKyujin}
                        onClick={() => kyujinFileInputRef.current?.click()}
                        className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#15803D] disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                        {isImportingKyujin ? t.kyujin.analyzing : t.kyujin.importMultiBtn}
                      </button>

                      <button
                        type="button"
                        disabled={isImportingKyujin}
                        onClick={() => setKyujinRawModalOpen(true)}
                        className="inline-flex items-center gap-1.5 rounded-md border border-sky-200 bg-sky-50 px-3 py-2 text-xs font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        <ClipboardPaste className="h-3.5 w-3.5" aria-hidden="true" />
                        {t.kyujin.pasteTextBtn}
                      </button>

                      {selectedSlotIds.length > 0 && (
                        <button
                          type="button"
                          onClick={handleDeleteSelectedSlots}
                          className="rounded-md bg-rose-600 px-3 py-2 text-xs font-semibold text-white hover:bg-rose-700 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          {t.kyujin.deleteSelected(selectedSlotIds.length)}
                        </button>
                      )}

                      {kyujins.length > 0 && (
                        <button
                          type="button"
                          onClick={handleDeleteAllKyujins}
                          className="rounded-md border border-rose-200 bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          {t.kyujin.deleteAll}
                        </button>
                      )}
                    </div>

                    <input
                      type="text"
                      value={kyujinSearch}
                      onChange={(e) => setKyujinSearch(e.target.value)}
                      placeholder={t.kyujin.searchPlaceholder}
                      className="w-72 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                    />
                  </div>

                  {/* Screenshot Drag/Paste hint & progress bar */}
                  <div className="flex flex-wrap items-center justify-between gap-2 rounded-md border border-dashed border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[11px] text-[#64748B]">
                    <span className="inline-flex items-center gap-1.5">
                      <ImageIcon className="h-3.5 w-3.5 text-sky-600" aria-hidden="true" />
                      {t.kyujin.pasteTip}
                    </span>
                    {kyujinImportProgress && (
                      <span
                        className={`font-mono font-semibold tabular-nums ${
                          /OCR|scan/i.test(kyujinImportProgress.label)
                            ? 'text-sky-700'
                            : 'text-emerald-700'
                        }`}
                      >
                        {t.kyujin.processing(
                          kyujinImportProgress.current,
                          kyujinImportProgress.total,
                          kyujinImportProgress.label
                        )}
                      </span>
                    )}
                  </div>

                  {kyujinImportProgress && (
                    <div className="h-1.5 w-full overflow-hidden rounded-full bg-slate-200">
                      <div
                        className="h-full bg-[#16A34A] transition-all"
                        style={{
                          width: `${Math.round(
                            (kyujinImportProgress.current / Math.max(1, kyujinImportProgress.total)) * 100
                          )}%`,
                        }}
                      />
                    </div>
                  )}

                  <div className="flex flex-wrap items-center gap-2 border-t border-[#E2E8F0] pt-3">
                    <div className="flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-1">
                      <button
                        type="button"
                        onClick={() => setKyujinStatusFilter('all')}
                        className={`rounded px-2.5 py-1 text-xs font-semibold tabular-nums whitespace-nowrap shrink-0 cursor-pointer ${
                          kyujinStatusFilter === 'all'
                            ? 'bg-[#16A34A] text-white'
                            : 'text-[#64748B] hover:text-[#0F172A]'
                        }`}
                      >
                        {t.kyujin.statusAll(kyujinStats.totalSlots)}
                      </button>
                      <button
                        type="button"
                        onClick={() => setKyujinStatusFilter('open')}
                        className={`rounded px-2.5 py-1 text-xs font-semibold tabular-nums whitespace-nowrap shrink-0 cursor-pointer ${
                          kyujinStatusFilter === 'open'
                            ? 'bg-[#16A34A] text-white'
                            : 'text-[#64748B] hover:text-[#0F172A]'
                        }`}
                      >
                        {t.kyujin.statusOpen(kyujinStats.openSlots)}
                      </button>
                      <button
                        type="button"
                        onClick={() => setKyujinStatusFilter('closed')}
                        className={`rounded px-2.5 py-1 text-xs font-semibold tabular-nums whitespace-nowrap shrink-0 cursor-pointer ${
                          kyujinStatusFilter === 'closed'
                            ? 'bg-rose-600 text-white'
                            : 'text-[#64748B] hover:text-[#0F172A]'
                        }`}
                      >
                        {t.kyujin.statusClosed(kyujinStats.closedSlots)}
                      </button>
                    </div>

                    <button
                      type="button"
                      onClick={() => setKyujinBonusOnly((prev) => !prev)}
                      className={`rounded-md border px-3 py-1.5 text-xs font-semibold transition-colors tabular-nums whitespace-nowrap shrink-0 cursor-pointer ${
                        kyujinBonusOnly
                          ? 'border-amber-300 bg-amber-50 text-amber-800'
                          : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#64748B] hover:text-[#0F172A]'
                      }`}
                    >
                      {t.kyujin.hasBonus(kyujinStats.bonusSlots)}
                    </button>

                    <button
                      type="button"
                      onClick={() => setKyujinMissingSalaryOnly((prev) => !prev)}
                      className={`rounded-md border px-3 py-1.5 text-xs font-semibold transition-colors tabular-nums whitespace-nowrap shrink-0 cursor-pointer ${
                        kyujinMissingSalaryOnly
                          ? 'border-amber-400 bg-amber-100 text-amber-900'
                          : kyujinStats.missingSalarySlots > 0
                          ? 'border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
                          : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#64748B] hover:text-[#0F172A]'
                      }`}
                    >
                      {t.kyujin.missingSalary(kyujinStats.missingSalarySlots)}
                    </button>

                    <select
                      value={kyujinSectorFilter}
                      onChange={(e) => setKyujinSectorFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-xs font-semibold text-[#0F172A]"
                    >
                      <option value="all">{t.kyujin.allSectors}</option>
                      {SECTORS.map((sec) => (
                        <option key={sec} value={sec}>
                          {sec}
                        </option>
                      ))}
                    </select>

                    <select
                      value={kyujinIndustryFilter}
                      onChange={(e) => setKyujinIndustryFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-xs font-semibold text-[#0F172A]"
                    >
                      <option value="all">{t.kyujin.allIndustries}</option>
                      {INDUSTRIES.map((ind) => (
                        <option key={ind} value={ind}>
                          {ind}
                        </option>
                      ))}
                    </select>

                    <select
                      value={kyujinEmploymentTypeFilter}
                      onChange={(e) => setKyujinEmploymentTypeFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-xs font-semibold text-sky-700"
                    >
                      <option value="all">
                        {t.kyujin.allEmploymentTypes(kyujinStats.baitoSlots)}
                      </option>
                      {EMPLOYMENT_TYPES.map((emp) => (
                        <option key={emp} value={emp}>
                          {emp}
                        </option>
                      ))}
                    </select>

                    <select
                      value={kyujinFacilityFilter}
                      onChange={(e) => setKyujinFacilityFilter(e.target.value)}
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-xs font-semibold text-[#0F172A]"
                    >
                      <option value="all">{t.kyujin.allFacilities}</option>
                      {KAIGO_FACILITY_TYPES.map((ft) => (
                        <option key={ft} value={ft}>
                          {ft}
                        </option>
                      ))}
                    </select>

                    <select
                      value={kyujinShiftTypeFilter}
                      onChange={(e) =>
                        setKyujinShiftTypeFilter(
                          e.target.value as 'all' | '日勤のみ' | 'シフト制' | '夜勤あり'
                        )
                      }
                      className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-xs font-semibold text-[#0F172A]"
                    >
                      <option value="all">{t.kyujin.allShiftTypes}</option>
                      <option value="日勤のみ">{t.kyujin.shiftDayOnly}</option>
                      <option value="シフト制">{t.kyujin.shiftRotating}</option>
                      <option value="夜勤あり">{t.kyujin.shiftHasNight}</option>
                    </select>

                    <button
                      type="button"
                      onClick={() =>
                        setKyujinFbFilter((prev) =>
                          prev === 'never_posted' ? 'all' : 'never_posted'
                        )
                      }
                      className={`rounded-md border px-3 py-1.5 text-xs font-semibold whitespace-nowrap cursor-pointer ${
                        kyujinFbFilter === 'never_posted'
                          ? 'border-indigo-500 bg-indigo-600 text-white'
                          : 'border-indigo-200 bg-indigo-50 text-indigo-800 hover:bg-indigo-100'
                      }`}
                    >
                      🆕 FB未投稿のみ ({kyujinFbRotation.unpostedCount})
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setKyujinFbFilter((prev) =>
                          prev === 'not_this_week' ? 'all' : 'not_this_week'
                        )
                      }
                      className={`rounded-md border px-3 py-1.5 text-xs font-semibold whitespace-nowrap cursor-pointer ${
                        kyujinFbFilter === 'not_this_week'
                          ? 'border-sky-500 bg-sky-600 text-white'
                          : 'border-sky-200 bg-sky-50 text-sky-800 hover:bg-sky-100'
                      }`}
                    >
                      🔄 今週未投稿 ({kyujinFbRotation.dueCount})
                    </button>
                  </div>
                </div>

                {/* 7-Day Balanced FB Posting Recommendation Banner */}
                {kyujinFbRotation.recommendedToday.length > 0 && (
                  <div className="rounded-lg border border-indigo-200 bg-indigo-50/70 p-3.5 shadow-[0_1px_3px_rgba(0,0,0,0.04)]">
                    <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                      <div className="text-xs font-bold text-indigo-950">
                        📅 本日（{kyujinFbRotation.todayWeekdayJa}）のFB投稿おすすめ求人（
                        {kyujinFbRotation.recommendedToday.length}件）
                      </div>
                      <span className="font-mono text-[10px] font-semibold text-indigo-700">
                        未投稿 {kyujinFbRotation.unpostedCount}件 · 要再投稿 {kyujinFbRotation.dueCount}件
                      </span>
                    </div>
                    <div className="grid grid-cols-1 gap-2 md:grid-cols-2 lg:grid-cols-3">
                      {kyujinFbRotation.recommendedToday.map((rec) => (
                        <div
                          key={`rec_${rec.company.id}_${rec.slot.slotId}`}
                          className="flex flex-col justify-between gap-2 rounded-md border border-indigo-200 bg-white p-2.5 text-xs"
                        >
                          <div>
                            <div className="flex flex-wrap items-center gap-1.5">
                              <span className="rounded bg-indigo-100 px-1.5 py-0.5 font-mono text-[10px] font-bold text-indigo-800">
                                {formatAnonymousJobCodeBadge(rec.company, rec.slot)}
                              </span>
                              <span className="font-bold text-[#0F172A] truncate">
                                {rec.company.companyName}
                              </span>
                            </div>
                            <div className="mt-1 text-[11px] text-[#475569]">
                              {rec.slot.industry || rec.company.industry} ·{' '}
                              {formatPublicArea(rec.slot.area) || rec.slot.area || '全国'}
                            </div>
                          </div>
                          <div className="flex flex-wrap items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => openFbPostPreviewModal(rec.company, rec.slot)}
                              className="rounded border border-indigo-300 bg-indigo-50 px-2 py-1 text-[10px] font-bold text-indigo-800 hover:bg-indigo-100 cursor-pointer"
                            >
                              👁️ 投稿文プレビュー
                            </button>
                            <button
                              type="button"
                              onClick={async () => {
                                const txt = buildFbJobRecruitPostCopy(
                                  rec.company,
                                  rec.slot,
                                  uiLang === 'jp' ? 'jp' : 'vi'
                                );
                                const ok = await copyTextSafely(txt);
                                showToast(
                                  ok
                                    ? uiLang === 'jp'
                                      ? '📋 FB募集投稿文をコピーしました'
                                      : '📋 Đã copy bài đăng tuyển FB (kèm link Mendan)'
                                    : t.toasts.copyFailed
                                );
                              }}
                              className="flex-1 rounded border border-sky-300 bg-sky-50 px-2 py-1 text-[10px] font-bold text-sky-800 hover:bg-sky-100 cursor-pointer"
                            >
                              📋 投稿文コピー
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                handleMarkKyujinFbPosted(rec.company.id, rec.slot.slotId)
                              }
                              className="rounded border border-emerald-400 bg-emerald-600 px-2 py-1 text-[10px] font-bold text-white hover:bg-emerald-700 cursor-pointer"
                            >
                              ✅ 投稿完了チェック
                            </button>
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {filteredKyujinCompanies.length === 0 ? (
                  <div className="rounded-lg border border-dashed border-[#CBD5E1] bg-white p-10 text-center text-sm font-semibold text-[#64748B]">
                    {t.kyujin.emptyKyujin}
                  </div>
                ) : (
                  filteredKyujinCompanies.map((comp) => {
                    const allClosed = (comp.areaBreakdown || []).every(
                      (sl) => sl.recruitmentStatus === '募集終了'
                    );
                    return (
                      <div
                        key={comp.id}
                        className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]"
                      >
                        <div className="mb-3 flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] pb-2.5">
                          <div className="flex flex-wrap items-center gap-2.5">
                            <span className="text-base font-bold text-[#0F172A]">
                              {comp.companyName}
                            </span>
                            <span className="rounded bg-slate-100 border border-[#E2E8F0] px-2 py-0.5 font-mono text-[10px] font-medium text-[#475569]">
                              {comp.sector || detectSectorFromIndustryOrText(comp.industry)}
                            </span>
                            <span className="font-mono text-xs font-semibold text-emerald-700">
                              {comp.industry}
                            </span>
                            <span className="font-mono text-xs text-[#64748B] tabular-nums">
                              {t.kyujin.positionsCount(comp.areaBreakdown.length)}
                            </span>
                          </div>

                          <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                            <button
                              type="button"
                              onClick={() =>
                                handleToggleCompanyRecruitmentStatus(
                                  comp.id,
                                  comp.companyName,
                                  allClosed ? '募集中' : '募集終了'
                                )
                              }
                              className={`rounded border px-2.5 py-1 text-xs font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
                                allClosed
                                  ? 'border-emerald-200 bg-emerald-50 text-emerald-700 hover:bg-emerald-100'
                                  : 'border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
                              }`}
                            >
                              {allClosed ? t.kyujin.bulkResumeBtn : t.kyujin.bulkPauseBtn}
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDeleteSingleCompany(comp.id, comp.companyName)}
                              className="rounded border border-rose-200 bg-rose-50 px-2.5 py-1 text-xs font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              {t.kyujin.deleteCompany}
                            </button>
                          </div>
                        </div>

                        <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
                          {comp.areaBreakdown.map((sl) => {
                            const isChecked = selectedSlotIds.includes(sl.slotId);
                            const empType =
                              sl.employmentType ||
                              comp.employmentType ||
                              'Tokutei Ginou (特定技能)';
                            const isBaito = /baito|アルバイト|パート/i.test(empType);
                            const resolvedShiftType =
                              sl.shiftType ||
                              detectKyujinShiftType(sl.shiftTime, sl.jobDescription);
                            const isEditingJobCode =
                              editingKyujinField?.companyId === comp.id &&
                              editingKyujinField?.slotId === sl.slotId &&
                              editingKyujinField?.field === 'jobCode';
                            const isEditingArea =
                              editingKyujinField?.companyId === comp.id &&
                              editingKyujinField?.slotId === sl.slotId &&
                              editingKyujinField?.field === 'area';
                            const isEditingShift =
                              editingKyujinField?.companyId === comp.id &&
                              editingKyujinField?.slotId === sl.slotId &&
                              editingKyujinField?.field === 'shiftTime';

                            return (
                              <div
                                key={sl.slotId}
                                className={`rounded-md border p-3 transition-colors ${
                                  sl.recruitmentStatus === '募集終了'
                                    ? 'border-rose-200 bg-rose-50/50 opacity-85'
                                    : isBaito
                                    ? 'border-sky-200 bg-sky-50/30'
                                    : 'border-[#E2E8F0] bg-[#F8FAFC]'
                                }`}
                              >
                                <div className="mb-2 flex items-start justify-between gap-2">
                                  <div className="flex flex-wrap items-center gap-2">
                                    <input
                                      type="checkbox"
                                      checked={isChecked}
                                      onChange={() => toggleSelectSlot(sl.slotId)}
                                      className="h-4 w-4 rounded border-[#CBD5E1] bg-white accent-[#16A34A] cursor-pointer"
                                    />
                                    <span
                                      className={`rounded px-1.5 py-0.5 font-mono text-[10px] font-bold ${
                                        isBaito
                                          ? 'bg-sky-100 text-sky-800'
                                          : 'bg-emerald-100 text-emerald-800'
                                      }`}
                                    >
                                      {empType}
                                    </span>
                                    {isEditingJobCode ? (
                                      <input
                                        type="text"
                                        autoFocus
                                        value={editingKyujinField.value}
                                        placeholder="078 / LTC8"
                                        onChange={(e) =>
                                          setEditingKyujinField((prev) =>
                                            prev ? { ...prev, value: e.target.value } : null
                                          )
                                        }
                                        onKeyDown={(e) => {
                                          if (e.key === 'Enter') {
                                            e.preventDefault();
                                            handleSaveInlineKyujinField(
                                              comp.id,
                                              sl.slotId,
                                              'jobCode',
                                              editingKyujinField.value
                                            );
                                          } else if (e.key === 'Escape') {
                                            setEditingKyujinField(null);
                                          }
                                        }}
                                        onBlur={() =>
                                          handleSaveInlineKyujinField(
                                            comp.id,
                                            sl.slotId,
                                            'jobCode',
                                            editingKyujinField.value
                                          )
                                        }
                                        className="w-28 rounded border border-[#16A34A] bg-white px-1.5 py-0.5 font-mono text-xs font-bold text-[#0F172A] outline-none"
                                      />
                                    ) : (
                                      <button
                                        type="button"
                                        title={
                                          uiLang === 'jp'
                                            ? 'クリックして求人番号を編集'
                                            : 'Bấm để sửa mã đơn'
                                        }
                                        onClick={() =>
                                          setEditingKyujinField({
                                            companyId: comp.id,
                                            slotId: sl.slotId,
                                            field: 'jobCode',
                                            value: String(sl.jobCode || '').replace(/^#+/, ''),
                                          })
                                        }
                                        className="group inline-flex items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2 py-0.5 font-mono text-xs font-bold text-indigo-800 hover:bg-indigo-100 cursor-pointer"
                                      >
                                        <span>{formatAnonymousJobCodeBadge(comp, sl)}</span>
                                        <span className="text-[10px] opacity-60 group-hover:opacity-100">
                                          ✎
                                        </span>
                                      </button>
                                    )}
                                    {isEditingArea ? (
                                      <input
                                        type="text"
                                        autoFocus
                                        value={editingKyujinField.value}
                                        onChange={(e) =>
                                          setEditingKyujinField((prev) =>
                                            prev ? { ...prev, value: e.target.value } : null
                                          )
                                        }
                                        onKeyDown={(e) => {
                                          if (e.key === 'Enter') {
                                            e.preventDefault();
                                            handleSaveInlineKyujinField(
                                              comp.id,
                                              sl.slotId,
                                              'area',
                                              editingKyujinField.value
                                            );
                                          } else if (e.key === 'Escape') {
                                            setEditingKyujinField(null);
                                          }
                                        }}
                                        onBlur={() =>
                                          handleSaveInlineKyujinField(
                                            comp.id,
                                            sl.slotId,
                                            'area',
                                            editingKyujinField.value
                                          )
                                        }
                                        className="w-32 rounded border border-[#16A34A] bg-white px-1.5 py-0.5 text-xs font-semibold text-[#334155] outline-none"
                                      />
                                    ) : (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          setEditingKyujinField({
                                            companyId: comp.id,
                                            slotId: sl.slotId,
                                            field: 'area',
                                            value: sl.area || '',
                                          })
                                        }
                                        className="group inline-flex items-center gap-0.5 rounded px-1 py-0.5 text-xs font-semibold text-[#334155] hover:bg-slate-200/70 cursor-pointer"
                                      >
                                        <span>
                                          {formatPublicArea(sl.area) || sl.area || 'Nhật Bản'}
                                        </span>
                                        <span className="text-[10px] opacity-60 group-hover:opacity-100">
                                          ✎
                                        </span>
                                      </button>
                                    )}
                                    {sl.facilityName && (
                                      <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[11px] font-semibold text-slate-700">
                                        🏢 {sl.facilityName}
                                      </span>
                                    )}
                                    {sl.facilityType && (
                                      <span className="text-[11px] font-semibold text-purple-700">
                                        · {sl.facilityType}
                                      </span>
                                    )}
                                  </div>

                                  <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                                    {(() => {
                                      const dates = Array.isArray(sl.fbPostedDates) ? sl.fbPostedDates : [];
                                      const lastDate = sl.lastFbPostedDate || dates[dates.length - 1] || '';
                                      const postCount = sl.fbPostCount || dates.length;
                                      if (!lastDate || postCount === 0) {
                                        return (
                                          <span className="rounded border border-amber-300 bg-amber-50 px-1.5 py-0.5 text-[10px] font-bold text-amber-800 whitespace-nowrap">
                                            🆕 FB未投稿（優先）
                                          </span>
                                        );
                                      }
                                      const mmdd = String(lastDate).slice(5, 10).replace('-', '/');
                                      return (
                                        <span className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 font-mono text-[10px] font-bold text-emerald-800 whitespace-nowrap">
                                          ✅ FB投稿済（最終 {mmdd}・計{postCount}回）
                                        </span>
                                      );
                                    })()}
                                    <button
                                      type="button"
                                      onClick={() => openFbPostPreviewModal(comp, sl)}
                                      className="rounded border border-sky-300 bg-sky-50 px-2 py-1 text-[10px] font-bold text-sky-800 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                                    >
                                      👁️ 投稿文プレビュー
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => handleMarkKyujinFbPosted(comp.id, sl.slotId)}
                                      className="rounded border border-indigo-300 bg-indigo-50 px-2 py-1 text-[10px] font-bold text-indigo-800 hover:bg-indigo-100 whitespace-nowrap cursor-pointer"
                                    >
                                      📢 FB投稿済みにする
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setPreviewModal({ company: comp, slot: sl });
                                        setPreviewTargetCandidateId('');
                                      }}
                                      className="rounded bg-[#16A34A] px-2.5 py-1 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
                                    >
                                      {t.kyujin.exportAnon}
                                    </button>
                                  </div>
                                </div>

                                {/* Shift Time / Holidays / Overtime / Annual Salary Metadata Strip */}
                                <div className="mb-2 flex flex-wrap items-center gap-x-2.5 gap-y-1 rounded border border-[#E2E8F0] bg-white px-2.5 py-1.5 text-[11px]">
                                  {isEditingShift ? (
                                    <input
                                      type="text"
                                      autoFocus
                                      value={editingKyujinField.value}
                                      placeholder="例: ①08:00〜17:00 ②09:00〜18:00"
                                      onChange={(e) =>
                                        setEditingKyujinField((prev) =>
                                          prev ? { ...prev, value: e.target.value } : null
                                        )
                                      }
                                      onKeyDown={(e) => {
                                        if (e.key === 'Enter') {
                                          e.preventDefault();
                                          handleSaveInlineKyujinField(
                                            comp.id,
                                            sl.slotId,
                                            'shiftTime',
                                            editingKyujinField.value
                                          );
                                        } else if (e.key === 'Escape') {
                                          setEditingKyujinField(null);
                                        }
                                      }}
                                      onBlur={() =>
                                        handleSaveInlineKyujinField(
                                          comp.id,
                                          sl.slotId,
                                          'shiftTime',
                                          editingKyujinField.value
                                        )
                                      }
                                      className="min-w-[220px] flex-1 rounded border border-[#16A34A] bg-white px-2 py-0.5 font-mono text-[11px] text-[#0F172A] outline-none"
                                    />
                                  ) : (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setEditingKyujinField({
                                          companyId: comp.id,
                                          slotId: sl.slotId,
                                          field: 'shiftTime',
                                          value: sl.shiftTime || '',
                                        })
                                      }
                                      className={`group inline-flex items-center gap-1 rounded px-1 py-0.5 text-left font-medium cursor-pointer ${
                                        sl.shiftTime
                                          ? 'text-sky-800 hover:bg-sky-50'
                                          : 'text-amber-800 bg-amber-50 hover:bg-amber-100'
                                      }`}
                                    >
                                      <span>
                                        🕒 {sl.shiftTime || (uiLang === 'jp' ? '⚠️ 勤務時間: 要確認' : '⚠️ Giờ làm: Cần xác nhận')}
                                      </span>
                                      <span className="text-[10px] opacity-60 group-hover:opacity-100">
                                        ✎
                                      </span>
                                    </button>
                                  )}
                                  {resolvedShiftType && (
                                    <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-semibold text-[#475569]">
                                      {resolvedShiftType}
                                    </span>
                                  )}
                                  {sl.holidays && (
                                    <span className="text-[#475569]">
                                      📅 {uiLang === 'jp' ? '休日' : 'Nghỉ'}: {sl.holidays}
                                    </span>
                                  )}
                                  {sl.overtimeHours && (
                                    <span className="text-[#475569]">
                                      ⏱ {uiLang === 'jp' ? '残業' : 'OT'}: {sl.overtimeHours}
                                    </span>
                                  )}
                                  {sl.annualSalary && (
                                    <span className="font-mono font-semibold text-emerald-700">
                                      💴 {uiLang === 'jp' ? '想定年収' : 'Thu nhập năm'}: {sl.annualSalary}
                                    </span>
                                  )}
                                  {sl.recruitCount && (
                                    <span className="text-[#475569]">
                                      👥 {sl.recruitCount}
                                    </span>
                                  )}
                                  {sl.interviewProcess && (
                                    <span className="text-[#64748B]">
                                      🎯 {sl.interviewProcess}
                                    </span>
                                  )}
                                  {sl.specialBenefits && (
                                    <span className="text-emerald-700">
                                      ✨ {sl.specialBenefits}
                                    </span>
                                  )}
                                </div>

                              {/* Compensation & Experience Strip */}
                              {(() => {
                                const salaryMeta = getKyujinSlotSalaryDisplayMeta(sl, empType);
                                const isEditingThisSalary =
                                  editingKyujinSalary?.companyId === comp.id &&
                                  editingKyujinSalary?.slotId === sl.slotId;

                                return (
                                  <div className="mb-2 flex flex-wrap items-center gap-2.5 text-xs">
                                    {isEditingThisSalary ? (
                                      <div className="flex items-center gap-1.5">
                                        <span className="font-mono text-[11px] font-semibold text-[#64748B]">
                                          {salaryMeta.labelPrefix}:
                                        </span>
                                        <input
                                          type="text"
                                          autoFocus
                                          value={editingKyujinSalary.value}
                                          placeholder="VD: 230,000円 hoặc 1,250円"
                                          onChange={(e) =>
                                            setEditingKyujinSalary((prev) =>
                                              prev ? { ...prev, value: e.target.value } : null
                                            )
                                          }
                                          onKeyDown={(e) => {
                                            if (e.key === 'Enter') {
                                              e.preventDefault();
                                              handleSaveInlineKyujinSalary(
                                                comp.id,
                                                sl.slotId,
                                                editingKyujinSalary.value
                                              );
                                            } else if (e.key === 'Escape') {
                                              e.preventDefault();
                                              salaryEditCommitLockRef.current = `${comp.id}::${sl.slotId}`;
                                              setEditingKyujinSalary(null);
                                            }
                                          }}
                                          onBlur={() =>
                                            handleSaveInlineKyujinSalary(
                                              comp.id,
                                              sl.slotId,
                                              editingKyujinSalary.value
                                            )
                                          }
                                          className="w-48 rounded border border-[#16A34A] bg-white px-2 py-0.5 font-mono text-xs font-bold text-[#0F172A] outline-none ring-1 ring-emerald-200"
                                        />
                                        <span className="text-[10px] text-[#64748B]">
                                          {t.kyujin.enterToSave}
                                        </span>
                                      </div>
                                    ) : (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          handleStartInlineKyujinSalaryEdit(
                                            comp.id,
                                            sl.slotId,
                                            salaryMeta.editInitialValue
                                          )
                                        }
                                        className={`group inline-flex cursor-pointer items-center gap-1 rounded px-1.5 py-0.5 font-mono font-bold tabular-nums transition-colors ${
                                          salaryMeta.isMissing
                                            ? 'border border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
                                            : salaryMeta.isHourly
                                            ? 'text-sky-700 hover:bg-sky-50'
                                            : 'text-emerald-700 hover:bg-emerald-50'
                                        }`}
                                      >
                                        <span>
                                          {salaryMeta.labelPrefix}: {salaryMeta.displayValue}
                                        </span>
                                        {sl.salaryManuallyEdited && (
                                          <span className="text-[10px] opacity-80">🔒</span>
                                        )}
                                        <span className="text-[10px] opacity-0 transition-opacity group-hover:opacity-80">
                                          ✎
                                        </span>
                                      </button>
                                    )}

                                    {isBaito ? (
                                      <>
                                        {sl.commuteAllowance && (
                                          <span className="text-[#64748B]">
                                            {uiLang === 'jp' ? '交通費' : 'Đi lại'}: {sl.commuteAllowance}
                                          </span>
                                        )}
                                        {sl.shiftsPerWeek && (
                                          <span className="text-[#64748B]">
                                            {uiLang === 'jp' ? 'シフト' : 'Ca'}: {sl.shiftsPerWeek}
                                          </span>
                                        )}
                                      </>
                                    ) : (
                                      <>
                                        {sl.estimatedNetSalary && (
                                          <span className="font-mono text-[11px] font-medium text-sky-700">
                                            {uiLang === 'jp' ? '手取り' : 'Thực nhận'}: {sl.estimatedNetSalary}
                                          </span>
                                        )}
                                        {sl.nightShiftAllowance && (
                                          <span className="text-[11px] text-[#64748B]">
                                            {uiLang === 'jp' ? '夜勤手当' : 'Ca đêm'}: {sl.nightShiftAllowance}
                                          </span>
                                        )}
                                        {sl.bonus === '賞与あり' && (
                                          <span className="font-semibold text-amber-700">
                                            {uiLang === 'jp' ? '賞与' : 'Thưởng'}
                                            {sl.bonusDetail ? ` (${sl.bonusDetail})` : ''}
                                          </span>
                                        )}
                                      </>
                                    )}
                                  </div>
                                );
                              })()}

                              {sl.experienceRequirement && (
                                <div className="mb-2 flex flex-wrap items-center gap-1.5 text-[11px]">
                                  <span
                                    className={`rounded px-1.5 py-0.5 font-semibold ${
                                      /未経験/.test(sl.experienceRequirement)
                                        ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                                        : 'bg-amber-50 text-amber-800 border border-amber-300'
                                    }`}
                                  >
                                    {sl.experienceRequirement}
                                  </span>
                                  {sl.experienceDetail && (
                                    <span className="text-[#64748B]">{sl.experienceDetail}</span>
                                  )}
                                </div>
                              )}

                              <div className="mb-2 flex flex-wrap items-center gap-1.5 text-[10px]">
                                {(sl.requiredConditions || []).map((reqTag) => (
                                  <span
                                    key={reqTag}
                                    className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 font-semibold text-sky-700"
                                  >
                                    ✓ {reqTag}
                                  </span>
                                ))}
                                {(sl.ngConditions || []).map((ngTag) => (
                                  <span
                                    key={ngTag}
                                    className="rounded border border-rose-200 bg-rose-50 px-1.5 py-0.5 font-semibold text-rose-700"
                                  >
                                    🚫 {ngTag}
                                  </span>
                                ))}
                                <button
                                  type="button"
                                  onClick={() =>
                                    setKyujinConditionModal({
                                      companyId: comp.id,
                                      slotId: sl.slotId,
                                      companyName: comp.companyName,
                                      excludedNationalitiesText: (
                                        sl.excludedNationalities || []
                                      ).join(', '),
                                      excludedGenders: sl.excludedGenders || [],
                                      requiresInJapan: Boolean(sl.requiresInJapan),
                                      requiresTokutei: Boolean(sl.requiresTokutei),
                                      extraRequiredText: (sl.requiredConditions || []).join(', '),
                                      extraNgText: (sl.ngConditions || []).join(', '),
                                    })
                                  }
                                  className="rounded border border-[#E2E8F0] bg-white px-1.5 py-0.5 font-semibold text-[#64748B] hover:border-[#16A34A] hover:text-[#16A34A] cursor-pointer"
                                >
                                  ✎ {t.kyujinConds.editNgBtn}
                                </button>
                              </div>

                              <div className="mb-2 flex flex-wrap items-center gap-1.5">
                                <select
                                  value={sl.recruitmentStatus}
                                  onChange={(e) =>
                                    handleQuickUpdateSlotField(
                                      comp.id,
                                      sl.slotId,
                                      'recruitmentStatus',
                                      e.target.value
                                    )
                                  }
                                  className={`rounded border px-2 py-1 text-[11px] font-semibold ${
                                    sl.recruitmentStatus === '募集終了'
                                      ? 'border-rose-200 bg-rose-50 text-rose-700'
                                      : 'border-emerald-200 bg-emerald-50 text-emerald-700'
                                  }`}
                                >
                                  <option value="募集中">{t.kyujin.recruitingOpt}</option>
                                  <option value="募集終了">{t.kyujin.closedOpt}</option>
                                </select>

                                <select
                                  value={empType}
                                  onChange={(e) =>
                                    handleQuickUpdateSlotField(
                                      comp.id,
                                      sl.slotId,
                                      'employmentType',
                                      e.target.value
                                    )
                                  }
                                  className="rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-semibold text-sky-700"
                                >
                                  {EMPLOYMENT_TYPES.map((emp) => (
                                    <option key={emp} value={emp}>
                                      {emp}
                                    </option>
                                  ))}
                                </select>

                                <select
                                  value={sl.industry || comp.industry || '特定技能'}
                                  onChange={(e) =>
                                    handleQuickUpdateSlotField(
                                      comp.id,
                                      sl.slotId,
                                      'industry',
                                      e.target.value
                                    )
                                  }
                                  className="rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A]"
                                >
                                  {INDUSTRIES.map((ind) => (
                                    <option key={ind} value={ind}>
                                      {ind}
                                    </option>
                                  ))}
                                  <option value="特定技能">特定技能</option>
                                </select>

                                <select
                                  value={sl.minJlpt || '要確認'}
                                  onChange={(e) =>
                                    handleQuickUpdateSlotField(
                                      comp.id,
                                      sl.slotId,
                                      'minJlpt',
                                      e.target.value
                                    )
                                  }
                                  className="rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A]"
                                >
                                  {JLPT_LEVELS.map((lvl) => (
                                    <option key={lvl} value={lvl}>
                                      JLPT: {lvl}
                                    </option>
                                  ))}
                                </select>

                                <select
                                  value={sl.housingSupport || '⚠️ 要確認'}
                                  onChange={(e) =>
                                    handleQuickUpdateSlotField(
                                      comp.id,
                                      sl.slotId,
                                      'housingSupport',
                                      e.target.value
                                    )
                                  }
                                  className="rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A]"
                                >
                                  <option value="🏠 自社寮あり">
                                    {uiLang === 'jp' ? '🏠 自社寮あり' : '🏠 KTX công ty'}
                                  </option>
                                  <option value="🏠 借上げ宿舎あり">
                                    {uiLang === 'jp' ? '🏠 借上げ宿舎あり' : '🏠 Nhà thuê hỗ trợ'}
                                  </option>
                                  <option value="🏠 寮・社宅あり">
                                    {uiLang === 'jp' ? '🏠 寮・社宅あり' : '🏠 Có KTX/Nhà ở'}
                                  </option>
                                  <option value="❌ 提供無">
                                    {uiLang === 'jp' ? '❌ 提供無' : '❌ Tự túc nhà'}
                                  </option>
                                  <option value="⚠️ 要確認">
                                    {uiLang === 'jp' ? '⚠️ 住居要確認' : '⚠️ Nhà: Cần xác nhận'}
                                  </option>
                                </select>
                              </div>

                              {sl.jobDescription && (
                                <p className="text-xs leading-relaxed text-[#475569]">
                                  {sl.jobDescription}
                                </p>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    </div>
                    );
                  })
                )}
              </div>
            )}

            {/* RESIGNATION MANAGEMENT TAB */}
            {activeTab === 'resignation' && (
              <ResignationTab
                records={resignations}
                candidates={allPeopleCombined}
                companyMasters={nyukanCompanyMasters}
                supportOrgs={nyukanSupportOrgs}
                onSaveCompanyMasters={setNyukanCompanyMasters}
                onSaveSupportOrgs={setNyukanSupportOrgs}
                onOpenCandidateProfile={(cand) => setDrawerCandidateId(cand.id)}
                onCreateRirekishoFromResignation={handleCreateRirekishoFromResignation}
                getIdToken={getFirebaseIdToken}
                lang={uiLang}
                onSaveRecord={handleSaveResignation}
                onDeleteRecord={handleDeleteResignation}
                onStatusChange={handleResignationStatusChange}
                onBulkImport={handleBulkImportResignations}
                onBulkUpdateRecords={handleBulkUpdateResignations}
                onMarkResignationComplete={handleMarkResignationsComplete}
                onSyncCalendarSingle={handleSyncResignationCalendarSingle}
                onSyncCalendarBulk={handleBulkSyncResignationsCalendar}
                onConvertToCandidate={handleConvertResignationToCandidate}
                onTransferToContractChange={handleTransferResignationToContractChange}
                syncingCalendarIds={syncingResignationCalIds}
                isBulkCalendarSyncing={isBulkSyncingResignationsCal}
                onNotify={(msg) => showToast(msg)}
                hasGasUrl={Boolean(gasWebAppUrl.trim())}
                notificationPermission={notificationPermission}
                onRequestBrowserNotifications={() => void handleRequestBrowserNotifications()}
              />
            )}

            {/* CONTRACT CHANGE & TRANSFER TAB (契約変更・転籍管理 3-1-1 / 1-6) */}
            {activeTab === 'contract_change' && (
              <ContractChangeTab
                lang={uiLang}
                records={contractChanges}
                candidates={allPeopleCombined}
                companyMasters={nyukanCompanyMasters}
                supportOrgs={nyukanSupportOrgs}
                onSaveCompanyMasters={setNyukanCompanyMasters}
                onSaveSupportOrgs={setNyukanSupportOrgs}
                onOpenCandidateProfile={(cand) => setDrawerCandidateId(cand.id)}
                getIdToken={getFirebaseIdToken}
                onSaveRecord={handleSaveContractChange}
                onBulkUpdateRecords={handleBulkUpdateContractChanges}
                onMarkContractChangeComplete={handleMarkContractChangesComplete}
                onDeleteRecord={handleDeleteContractChange}
                onStatusChange={handleContractChangeStatusChange}
                onSyncCalendarSingle={handleSyncContractChangeCalendarSingle}
                onSyncCalendarBulk={handleBulkSyncContractChangesCalendar}
                syncingCalendarIds={syncingContractChangeCalIds}
                isBulkCalendarSyncing={isBulkSyncingContractChangesCal}
                onNotify={(msg) => showToast(msg)}
              />
            )}

            {/* WEEKLY FOLLOW-UP TAB (週1回フォロー連絡) */}
            {activeTab === 'weekly_followup' && (
              <WeeklyFollowupTab
                lang={uiLang}
                records={weeklyFollowups}
                candidates={allPeopleCombined}
                companyMasters={nyukanCompanyMasters}
                supportOrgs={nyukanSupportOrgs}
                getIdToken={getFirebaseIdToken}
                onSaveRecords={handleSaveWeeklyFollowups}
                onSaveSingleRecord={handleSaveSingleWeeklyFollowup}
                onDeleteRecord={handleDeleteWeeklyFollowup}
                onOpenCandidateProfile={(cand) => setDrawerCandidateId(cand.id)}
                onTransferToResignation={handleTransferWeeklyToResignation}
                onNotify={(msg) => showToast(msg)}
              />
            )}

            {/* PT PARTNERSHIP TAB */}
            {activeTab === 'pt' && (
              <div className="space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                  <div>
                    <h2 className="text-base font-bold text-[#0F172A]">{t.pt.title}</h2>
                    <p className="text-xs text-[#64748B]">{t.pt.subtitle}</p>
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      setPtModal({
                        isNew: true,
                        data: {
                          id: `pt_${Date.now()}`,
                          partnerName: '',
                          contactPerson: '',
                          phone: '',
                          email: '',
                          status: '提携中（稼働）',
                          specialty: '',
                          commissionTerms: '',
                          memo: '',
                        },
                      })
                    }
                    className="rounded-md bg-[#16A34A] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    {t.pt.addBtn}
                  </button>
                </div>

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  {ptPartners.map((pt) => {
                    const relatedPeople = allPeopleCombined.filter(
                      (p) =>
                        String(p.ptPartnerName || '').trim().toLowerCase() ===
                          pt.partnerName.trim().toLowerCase() ||
                        `${p.memo || ''} ${p.proposedCompany || ''}`.includes(pt.partnerName)
                    );
                    return (
                      <div
                        key={pt.id}
                        className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]"
                      >
                        <div className="mb-2 flex items-start justify-between gap-2">
                          <div>
                            <div className="flex items-center gap-2">
                              <span className="text-base font-bold text-[#0F172A]">
                                {pt.partnerName}
                              </span>
                              <span className="text-[#CBD5E1]" aria-hidden="true">
                                ·
                              </span>
                              <span className="font-mono text-xs font-semibold text-emerald-700">
                                {pt.status}
                              </span>
                            </div>
                            <p className="mt-1 text-xs text-[#64748B]">
                              {t.pt.contactLabel} {pt.contactPerson || t.cardLabels.unset} / TEL:{' '}
                              {pt.phone || '-'} / Email: {pt.email || '-'}
                            </p>
                          </div>
                          <div className="flex gap-1.5">
                            <button
                              type="button"
                              onClick={() => setPtModal({ isNew: false, data: { ...pt } })}
                              className="rounded border border-[#E2E8F0] bg-white px-2.5 py-1 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] hover:text-[#0F172A] whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              {t.editBtn}
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                setConfirmDialog({
                                  title: uiLang === 'jp' ? 'PT提携先の削除' : 'Xóa đối tác PT',
                                  message:
                                    uiLang === 'jp'
                                      ? `「${pt.partnerName}」を削除しますか？`
                                      : `Bạn có chắc muốn xóa đối tác "${pt.partnerName}"?`,
                                  onConfirm: () => {
                                    setPtPartners((prev) => prev.filter((x) => x.id !== pt.id));
                                    setConfirmDialog(null);
                                    showToast(
                                      uiLang === 'jp'
                                        ? '🗑️ PT提携先を削除しました'
                                        : '🗑️ Đã xóa đối tác PT'
                                    );
                                  },
                                })
                              }
                              className="rounded border border-rose-200 bg-rose-50 px-2.5 py-1 text-xs font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              {t.deleteBtn}
                            </button>
                          </div>
                        </div>

                        <div className="space-y-1.5 border-t border-[#E2E8F0] pt-2.5 text-xs text-[#64748B]">
                          <div>
                            <span className="font-semibold text-[#0F172A]">{t.pt.specialtyLabel} </span>
                            {pt.specialty || (uiLang === 'jp' ? '全分野対応' : 'Tất cả ngành')}
                          </div>
                          <div>
                            <span className="font-semibold text-[#0F172A]">{t.pt.termsLabel} </span>
                            {pt.commissionTerms || (uiLang === 'jp' ? '別途協議' : 'Thỏa thuận riêng')}
                          </div>
                          {pt.memo && <div className="text-[#64748B]">{pt.memo}</div>}
                        </div>

                        <div className="mt-2.5 font-mono text-xs font-semibold text-emerald-700 tabular-nums">
                          {t.pt.linkedCandidates(relatedPeople.length)}
                          {relatedPeople.length > 0 && (
                            <span className="ml-1 font-sans font-normal text-[#64748B]">
                              （{relatedPeople.map((r) => getCandidateDisplayName(r, uiLang)).join('、')}）
                            </span>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {/* ANALYTICS & ENTERPRISE REPORT TAB */}
            {activeTab === 'report' &&
              (() => {
                const totalPeopleCount = allPeopleCombined.length || 1;
                const channelBreakdown = [
                  {
                    label: t.tabs.personal,
                    count: personalCandidates.length,
                    pct: Math.round((personalCandidates.length / totalPeopleCount) * 100),
                    barClass: 'bg-[#16A34A]',
                    targetTab: 'personal' as MainTabId,
                  },
                  {
                    label: t.tabs.company,
                    count: companyCandidates.length,
                    pct: Math.round((companyCandidates.length / totalPeopleCount) * 100),
                    barClass: 'bg-sky-500',
                    targetTab: 'company' as MainTabId,
                  },
                  {
                    label: t.report.lineChannel,
                    count: lineCandidates.length,
                    pct: Math.round((lineCandidates.length / totalPeopleCount) * 100),
                    barClass: 'bg-emerald-400',
                    targetTab: 'line' as MainTabId,
                  },
                  {
                    label: t.report.ptChannel,
                    count: ptChannelCandidates.length,
                    pct: Math.round((ptChannelCandidates.length / totalPeopleCount) * 100),
                    barClass: 'bg-purple-500',
                    targetTab: 'ptChannel' as MainTabId,
                  },
                  {
                    label: t.report.otherChannel,
                    count: otherCandidates.length,
                    pct: Math.round((otherCandidates.length / totalPeopleCount) * 100),
                    barClass: 'bg-amber-500',
                    targetTab: 'other' as MainTabId,
                  },
                  {
                    label: t.tabs.school,
                    count: schoolCandidates.length,
                    pct: Math.round((schoolCandidates.length / totalPeopleCount) * 100),
                    barClass: 'bg-indigo-500',
                    targetTab: 'school' as MainTabId,
                  },
                ];
                const channelSum = channelBreakdown.reduce((acc, ch) => acc + ch.count, 0);

                // 6-stage normalized selection pipeline
                const pipelineOrder: Array<ReturnType<typeof normalizePipelineStage6>> = [
                  '新規相談',
                  '面談・調整中',
                  '企業提案中',
                  '面接選考中',
                  '内定・入社準備',
                  '保留・辞退・不合格',
                ];
                const pipelineCountsMap: Record<string, number> = {};
                pipelineOrder.forEach((st) => {
                  pipelineCountsMap[st] = 0;
                });
                allPeopleCombined.forEach((p) => {
                  const stage = normalizePipelineStage6(p);
                  pipelineCountsMap[stage] = (pipelineCountsMap[stage] || 0) + 1;
                });
                const statusChartRows = pipelineOrder.map((status) => ({
                  status,
                  count: pipelineCountsMap[status] || 0,
                  pct: Math.round(((pipelineCountsMap[status] || 0) / totalPeopleCount) * 100),
                }));

                const naiteiActiveCount = pipelineCountsMap['内定・入社準備'] || 0;

                // Monthly Naitei & Joined breakdown
                const monthlyMap: Record<string, { naitei: number; joined: number }> = {};
                allPeopleCombined.forEach((p) => {
                  const st = String(p.progressStatus || '').trim();
                  if (!PROPOSED_NAITEI_STATUSES.includes(st)) return;
                  const dateSrc =
                    p.expectedJoinDate || p.proposalDate || p.lastContactDate || getJstTodayYmd();
                  const ym = /^\d{4}-\d{2}/.test(dateSrc) ? dateSrc.slice(0, 7) : getJstTodayYmd().slice(0, 7);
                  if (!monthlyMap[ym]) monthlyMap[ym] = { naitei: 0, joined: 0 };
                  monthlyMap[ym].naitei += 1;
                  if (st === '入社済み' || st === '入社手続き中') {
                    monthlyMap[ym].joined += 1;
                  }
                });
                const monthlyStatsRows = Object.entries(monthlyMap)
                  .map(([ym, vals]) => ({ ym, ...vals }))
                  .sort((a, b) => b.ym.localeCompare(a.ym))
                  .slice(0, 6);

                const industryCountsMap: Record<string, number> = {};
                allPeopleCombined.forEach((p) => {
                  const parts = splitDesiredIndustriesSafely(p.desiredIndustry || '');
                  if (parts.length === 0) {
                    const fallback = t.cardLabels.unset;
                    industryCountsMap[fallback] = (industryCountsMap[fallback] || 0) + 1;
                  } else {
                    parts.forEach((part) => {
                      industryCountsMap[part] = (industryCountsMap[part] || 0) + 1;
                    });
                  }
                });
                const industryChartRows = Object.entries(industryCountsMap)
                  .map(([industry, count]) => ({
                    industry,
                    count,
                    pct: Math.round((count / totalPeopleCount) * 100),
                  }))
                  .sort((a, b) => b.count - a.count)
                  .slice(0, 12);

                const jlptOrder = ['N1', 'N2', 'N3', 'N4', 'N5', '日常会話', '要確認'];
                const jlptCountsMap: Record<string, number> = {};
                allPeopleCombined.forEach((p) => {
                  const lv = String(p.jlpt || '要確認').trim() || '要確認';
                  jlptCountsMap[lv] = (jlptCountsMap[lv] || 0) + 1;
                });
                const jlptChartRows = Object.entries(jlptCountsMap)
                  .map(([level, count]) => ({
                    level,
                    count,
                    pct: Math.round((count / totalPeopleCount) * 100),
                  }))
                  .sort((a, b) => {
                    const ia = jlptOrder.indexOf(a.level);
                    const ib = jlptOrder.indexOf(b.level);
                    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
                  });

                const nationalityCountsMap: Record<string, number> = {};
                allPeopleCombined.forEach((p) => {
                  const nat = String(p.nationality || t.cardLabels.unset).trim() || t.cardLabels.unset;
                  nationalityCountsMap[nat] = (nationalityCountsMap[nat] || 0) + 1;
                });
                const nationalityChartRows = Object.entries(nationalityCountsMap)
                  .map(([nat, count]) => ({
                    nat,
                    count,
                    pct: Math.round((count / totalPeopleCount) * 100),
                  }))
                  .sort((a, b) => b.count - a.count);

                const kyujinByIndustryMap: Record<
                  string,
                  { total: number; open: number; bonus: number }
                > = {};
                let housingAvailableSlots = 0;
                kyujins.forEach((c) => {
                  (c.areaBreakdown || []).forEach((sl) => {
                    const ind = String(sl.industry || c.industry || '特定技能').trim();
                    if (!kyujinByIndustryMap[ind]) {
                      kyujinByIndustryMap[ind] = { total: 0, open: 0, bonus: 0 };
                    }
                    kyujinByIndustryMap[ind].total += 1;
                    if (sl.recruitmentStatus !== '募集終了') kyujinByIndustryMap[ind].open += 1;
                    if (sl.bonus === '賞与あり') kyujinByIndustryMap[ind].bonus += 1;
                    if (String(sl.housingSupport || '').includes('あり')) housingAvailableSlots += 1;
                  });
                });
                const kyujinIndustryChartRows = Object.entries(kyujinByIndustryMap)
                  .map(([industry, stats]) => ({ industry, ...stats }))
                  .sort((a, b) => b.total - a.total);
                const totalSlotsSafe = kyujinStats.totalSlots || 1;

                // 退職者分析レポート
                const resigTotal = resignations.length;
                const resigCompleted = resignations.filter(
                  (r) => r.paperworkStatus === 'Hoàn tất'
                ).length;
                const resigCompletionRate =
                  resigTotal > 0 ? Math.round((resigCompleted / resigTotal) * 100) : 0;
                const resigConvertedCount = resignations.filter(
                  (r) =>
                    Boolean(r.convertedCandidateId) ||
                    Boolean(findMatchingCandidateForResignation(r, allPeopleCombined))
                ).length;
                const resigConversionRate =
                  resigTotal > 0 ? Math.round((resigConvertedCount / resigTotal) * 100) : 0;
                const resigMonthMap: Record<string, number> = {};
                const resigCompanyMap: Record<string, number> = {};
                const resigIndustryMap: Record<string, number> = {};
                const resigNatMap: Record<string, number> = {};
                resignations.forEach((r) => {
                  const ym = /^\d{4}-\d{2}/.test(String(r.resignationDate || ''))
                    ? String(r.resignationDate).slice(0, 7)
                    : uiLang === 'jp'
                    ? '退職日未定'
                    : 'Chưa rõ ngày';
                  resigMonthMap[ym] = (resigMonthMap[ym] || 0) + 1;
                  const comp =
                    getResignationCompanyLabel(r.previousCompany, uiLang) ||
                    (uiLang === 'jp' ? '企業未設定' : 'Chưa rõ công ty');
                  resigCompanyMap[comp] = (resigCompanyMap[comp] || 0) + 1;
                  const ind =
                    String(r.industry || '').trim() ||
                    (uiLang === 'jp' ? '未設定' : 'Chưa rõ');
                  resigIndustryMap[ind] = (resigIndustryMap[ind] || 0) + 1;
                  const nat =
                    normalizeResignationNationality(r.nationality) || '国籍不明';
                  resigNatMap[nat] = (resigNatMap[nat] || 0) + 1;
                });
                const resigMonthRows = Object.entries(resigMonthMap)
                  .map(([ym, count]) => ({ ym, count }))
                  .sort((a, b) => b.ym.localeCompare(a.ym))
                  .slice(0, 8);
                const resigCompanyRows = Object.entries(resigCompanyMap)
                  .map(([company, count]) => ({ company, count }))
                  .sort((a, b) => b.count - a.count)
                  .slice(0, 8);
                const resigIndustryRows = Object.entries(resigIndustryMap)
                  .map(([industry, count]) => ({ industry, count }))
                  .sort((a, b) => b.count - a.count)
                  .slice(0, 8);
                const resigNatRows = Object.entries(resigNatMap)
                  .map(([nat, count]) => ({ nat, count }))
                  .sort((a, b) => b.count - a.count);

                const candidateTrends = evaluateCandidateTrendsAndSupplyGap({
                  candidates: allPeopleCombined,
                  resignations,
                  kyujins,
                  todayYmd: getJstTodayYmd(),
                });
                const companyTurnoverRanking = evaluateCompanyTurnoverRanking({
                  resignations,
                  weeklyFollowups,
                  candidates: allPeopleCombined,
                });
                const declineAndLeadTime = evaluateDeclineAndLeadTimeAnalytics({
                  candidates: allPeopleCombined,
                  todayYmd: getJstTodayYmd(),
                });

                const handleCopyBossReport = async () => {
                  const todayStr = getJstTodayYmd();
                  const channelLines = channelBreakdown
                    .map((c) => `  - ${c.label}: ${c.count}${t.report.peopleUnit} (${c.pct}%)`)
                    .join('\n');
                  const pipeLines = statusChartRows
                    .map((r) => `  - ${r.status}: ${r.count}${t.report.peopleUnit} (${r.pct}%)`)
                    .join('\n');
                  const resigTopCompanies = resigCompanyRows
                    .slice(0, 4)
                    .map((c) => `${c.company}: ${c.count}${t.report.peopleUnit}`)
                    .join(' / ');
                  const pillar23Lines = buildThreePillarSummaryLines({
                    trends: candidateTrends,
                    turnoverRanking: companyTurnoverRanking,
                    lang: uiLang,
                  });
                  const liveKpiReport = evaluateMonthlyKpi({
                    candidates: allPeopleCombined,
                    weeklyFollowups,
                    monthYm: todayStr.slice(0, 7),
                    customTargets: kpiMonthlyTargets,
                    kpiSettings,
                    todayYmd: todayStr,
                  });
                  const kpiSectionText = buildMonthlyKpiReportCopyText(
                    liveKpiReport,
                    uiLang === 'jp' ? 'jp' : 'vi'
                  );
                  const summaryText =
                    uiLang === 'jp'
                      ? [
                          `【特定技能・人材紹介 進捗サマリー (${todayStr})】`,
                          `■ 総登録人材: ${allPeopleCombined.length}名`,
                          `■ 企業提案済み・選考中: ${allProposedPeople.length}名（内定・入社準備: ${naiteiActiveCount}名 / 進行中: ${proposedStageCounts.in_progress}名）`,
                          `■ 保有求人: ${kyujinStats.totalCompanies}社・${kyujinStats.totalSlots}枠（募集中: ${kyujinStats.openSlots}枠）`,
                          `■ 退職者サポート: ${resigTotal}名（手続完了: ${resigCompleted}名・${resigCompletionRate}% / 求職者転換: ${resigConvertedCount}名・${resigConversionRate}% / 期限注意: ${resignationAlerts.length}名）`,
                          resigTopCompanies ? `  └ 主な退職元企業: ${resigTopCompanies}` : '',
                          ``,
                          `【流入チャネル内訳 (計 ${channelSum}名)】`,
                          channelLines,
                          ``,
                          `【選考パイプライン (6段階)】`,
                          pipeLines,
                          ``,
                          kpiSectionText,
                          ``,
                          ...pillar23Lines,
                        ]
                          .filter((line) => line !== null && line !== undefined)
                          .join('\n')
                      : [
                          `【BÁO CÁO TÓM TẮT TUYỂN DỤNG TOKUTEI (${todayStr})】`,
                          `■ Tổng số ứng viên: ${allPeopleCombined.length} người`,
                          `■ Đã tiến cử / Đang tuyển: ${allProposedPeople.length} người (Naitei / Nhập công ty: ${naiteiActiveCount} người · Đang xử lý: ${proposedStageCounts.in_progress} người)`,
                          `■ Kho đơn hàng Kyujin: ${kyujinStats.totalCompanies} công ty · ${kyujinStats.totalSlots} vị trí (Đang mở: ${kyujinStats.openSlots})`,
                          `■ Hỗ trợ nghỉ việc: ${resigTotal} hồ sơ (Hoàn tất giấy tờ: ${resigCompleted} [${resigCompletionRate}%] · Chuyển sang ứng viên: ${resigConvertedCount} [${resigConversionRate}%] · Sắp đến hạn: ${resignationAlerts.length})`,
                          resigTopCompanies ? `  └ Công ty cũ nhiều nhất: ${resigTopCompanies}` : '',
                          ``,
                          `【Cơ cấu nguồn ứng viên (Tổng ${channelSum} người)】`,
                          channelLines,
                          ``,
                          `【Phễu tiến độ tuyển chọn (6 giai đoạn)】`,
                          pipeLines,
                          ``,
                          kpiSectionText,
                          ``,
                          ...pillar23Lines,
                        ]
                          .filter((line) => line !== null && line !== undefined)
                          .join('\n');
                  const ok = await copyTextSafely(summaryText);
                  showToast(ok ? t.report.copiedBossSummaryToast : t.toasts.copyFailed);
                };

                return (
                  <div className="space-y-4">
                    {/* Report Header + View Filter + Copy Boss Summary CTA */}
                    <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-[#E2E8F0] bg-white px-4 py-3 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                      <div>
                        <h2 className="text-sm font-bold text-[#0F172A]">
                          {t.tabs.reportDesktop}
                        </h2>
                        <p className="text-[11px] text-[#64748B]">
                          {uiLang === 'jp'
                            ? `全${allPeopleCombined.length}名 · チャネル合計一致確認済み（${channelSum}名）`
                            : `Tổng ${allPeopleCombined.length} hồ sơ · Đối soát chuẩn 6 kênh (${channelSum} người)`}
                        </p>
                      </div>
                      <div className="flex flex-wrap items-center gap-2">
                        <div className="flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-1">
                          {(
                            [
                              { id: 'all', ja: 'すべて表示', vi: 'Tất cả' },
                              { id: 'kpi', ja: '🎯 月別KPI・評価のみ', vi: '🎯 Chỉ KPI tháng' },
                              { id: 'analytics', ja: '📊 全体・退職集計のみ', vi: '📊 Báo cáo tổng' },
                            ] as const
                          ).map((modeBtn) => (
                            <button
                              key={modeBtn.id}
                              type="button"
                              onClick={() => setReportViewMode(modeBtn.id)}
                              className={`rounded px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
                                reportViewMode === modeBtn.id
                                  ? 'bg-[#0F172A] text-white'
                                  : 'text-[#475569] hover:text-[#0F172A]'
                              }`}
                            >
                              {uiLang === 'jp' ? modeBtn.ja : modeBtn.vi}
                            </button>
                          ))}
                        </div>
                        <button
                          type="button"
                          onClick={() => void handleCopyBossReport()}
                          className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer whitespace-nowrap"
                        >
                          <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                          {t.report.copyBossSummaryBtn}
                        </button>
                      </div>
                    </div>

                    {/* 月別KPI実績・パフォーマンス評価 (430人 / 150pt KPI Tracker & Evaluator) */}
                    {reportViewMode !== 'analytics' && (
                      <MonthlyKpiPanel
                        uiLang={uiLang}
                        candidates={allPeopleCombined}
                        weeklyFollowups={weeklyFollowups}
                        monthlyTargets={kpiMonthlyTargets}
                        kpiSettings={kpiSettings}
                        onUpdateKpiSettings={(next) => {
                          setKpiSettings(sanitizeKpiEvaluationSettings(next));
                          requestImmediateServerSave();
                        }}
                        onResetKpiSettings={() => {
                          setKpiSettings({ ...DEFAULT_KPI_SETTINGS });
                          requestImmediateServerSave();
                        }}
                        onUpdateMonthlyTarget={(ym, pts) => {
                          setKpiMonthlyTargets((prev) => ({
                            ...prev,
                            [ym]: pts,
                          }));
                          requestImmediateServerSave();
                        }}
                        onUpdateCandidateAcceptedDate={(cand, acceptedYmd) => {
                          const nowIso = new Date().toISOString();
                          const updater = (list: Candidate[]) =>
                            list.map((p) =>
                              p.id === cand.id
                                ? { ...p, naiteiAcceptedDate: acceptedYmd, updatedAt: nowIso }
                                : p
                            );
                          if (cand._isSchool) setSchoolStudents(updater);
                          else setCandidates(updater);
                          showToast(
                            uiLang === 'jp'
                              ? `📅 内定応諾日を更新しました: ${getCandidateDisplayName(cand, uiLang)} (${acceptedYmd || '解除'})`
                              : `📅 Đã cập nhật ngày nhận Naitei: ${getCandidateDisplayName(cand, uiLang)} (${acceptedYmd || 'Xóa'})`
                          );
                        }}
                        onOpenCandidateProfile={(cand) => setDrawerCandidateId(cand.id)}
                        onJumpToTab={(tab) => setActiveTab(tab)}
                        onNotify={(msg) => showToast(msg)}
                      />
                    )}

                    {reportViewMode !== 'kpi' && (
                      <div className="space-y-4">
                    {/* Tier-1: 4 Executive KPI Cards */}
                    <div className="grid grid-cols-2 gap-3 md:grid-cols-4">
                      <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                          {t.report.totalTalent}
                        </div>
                        <div className="mt-1 font-mono text-2xl font-bold text-[#0F172A] tabular-nums">
                          {allPeopleCombined.length} {t.report.peopleUnit}
                        </div>
                        <div className="mt-1 text-[11px] text-[#64748B] tabular-nums">
                          {uiLang === 'jp'
                            ? `SNS・PT等 ${nonSchoolCandidates.length}名 · 留学生 ${schoolCandidates.length}名`
                            : `FB/LINE/PT ${nonSchoolCandidates.length} · DHS ${schoolCandidates.length}`}
                        </div>
                      </div>
                      <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                          {t.report.proposedCount}
                        </div>
                        <div className="mt-1 font-mono text-2xl font-bold text-sky-700 tabular-nums">
                          {allProposedPeople.length} {t.report.peopleUnit}
                        </div>
                        <div className="mt-1 text-[11px] text-[#64748B] tabular-nums">
                          {uiLang === 'jp'
                            ? `進行中 ${proposedStageCounts.in_progress}名 · 面談予定 ${mendanPeopleSorted.length}名`
                            : `Đang xử lý ${proposedStageCounts.in_progress} · Mendan ${mendanPeopleSorted.length}`}
                        </div>
                      </div>
                      <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                          {uiLang === 'jp' ? '内定・入社準備' : 'Naitei & Nhập công ty'}
                        </div>
                        <div className="mt-1 font-mono text-2xl font-bold text-emerald-700 tabular-nums">
                          {naiteiActiveCount} {t.report.peopleUnit}
                        </div>
                        <div className="mt-1 text-[11px] text-[#64748B] tabular-nums">
                          {uiLang === 'jp'
                            ? `PT連携 ${ptPartners.length}社 · 退職サポート ${resignations.length}名`
                            : `PT ${ptPartners.length} đối tác · Nghỉ việc ${resignations.length}`}
                        </div>
                      </div>
                      <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                          {t.report.openSlots}
                        </div>
                        <div className="mt-1 font-mono text-2xl font-bold text-amber-700 tabular-nums">
                          {kyujinStats.openSlots} {t.report.slotsUnit}
                        </div>
                        <div className="mt-1 text-[11px] text-[#64748B] tabular-nums">
                          {kyujinStats.totalCompanies} {t.report.companiesUnit} · {t.report.bonusLabel} {kyujinStats.bonusSlots}
                        </div>
                      </div>
                    </div>

                    {/* Side-by-Side SVG Donut Charts: Channel Share & Nationality Share */}
                    {(() => {
                      const channelColorMap: Record<string, string> = {
                        personal: '#16A34A',
                        company: '#0284C7',
                        school: '#6366F1',
                        ptChannel: '#A855F7',
                        line: '#10B981',
                        other: '#F59E0B',
                      };
                      const channelDonutSlices: DonutSlice[] = channelBreakdown
                        .filter((ch) => ch.count > 0)
                        .sort((a, b) => b.count - a.count)
                        .map((ch) => ({
                          label: ch.label,
                          count: ch.count,
                          pct: ch.pct,
                          color: channelColorMap[ch.targetTab] || '#64748B',
                        }));

                      const topNamedNats = nationalityChartRows
                        .filter(
                          (r) =>
                            r.nat !== 'その他' &&
                            r.nat !== '国籍不明' &&
                            r.nat !== t.cardLabels.unset
                        )
                        .slice(0, 3);
                      const topNatSet = new Set(topNamedNats.map((r) => r.nat));
                      const otherNatCount = nationalityChartRows
                        .filter((r) => !topNatSet.has(r.nat))
                        .reduce((acc, r) => acc + r.count, 0);
                      const natColors = ['#16A34A', '#0284C7', '#F59E0B'];
                      const nationalityDonutSlices: DonutSlice[] = [
                        ...topNamedNats.map((r, idx) => ({
                          label: r.nat,
                          count: r.count,
                          pct: r.pct,
                          color: natColors[idx % natColors.length],
                        })),
                        ...(otherNatCount > 0
                          ? [
                              {
                                label: uiLang === 'jp' ? 'その他' : 'その他 (Khác)',
                                count: otherNatCount,
                                pct: Math.round((otherNatCount / totalPeopleCount) * 100),
                                color: '#94A3B8',
                              },
                            ]
                          : []),
                      ];

                      return (
                        <SourceAndNationalityDonuts
                          channelSlices={channelDonutSlices}
                          nationalitySlices={nationalityDonutSlices}
                          totalCandidates={allPeopleCombined.length}
                          uiLang={uiLang}
                        />
                      );
                    })()}

                    {/* Tier-2: Left (Pipeline & Monthly) / Right (6-Channel Table & Nationality) */}
                    <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                      {/* Left: 6-step Pipeline + Monthly Naitei */}
                      <div className="space-y-4 rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div>
                          <div className="mb-3 flex items-center justify-between">
                            <h3 className="text-sm font-bold text-[#0F172A]">
                              {t.report.statusPipeline}
                            </h3>
                            <span className="font-mono text-[10px] font-semibold text-[#64748B] tabular-nums">
                              {allPeopleCombined.length} {t.report.peopleUnit}
                            </span>
                          </div>
                          <div className="space-y-2.5">
                            {statusChartRows.map((row) => (
                              <div key={row.status} className="space-y-1">
                                <div className="flex items-center justify-between text-xs">
                                  <span className="font-semibold text-[#0F172A]">{row.status}</span>
                                  <span className="font-mono font-bold text-emerald-700 tabular-nums">
                                    {row.count} {t.report.peopleUnit} ({row.pct}%)
                                  </span>
                                </div>
                                <div className="h-2.5 w-full overflow-hidden rounded-full bg-slate-100">
                                  <div
                                    style={{ width: `${row.count > 0 ? Math.max(4, row.pct) : 0}%` }}
                                    className={`h-full rounded-full ${
                                      row.status === '内定・入社準備'
                                        ? 'bg-[#16A34A]'
                                        : row.status === '面接選考中' || row.status === '企業提案中'
                                        ? 'bg-sky-500'
                                        : row.status === '面談・調整中'
                                        ? 'bg-teal-500'
                                        : row.status === '保留・辞退・不合格'
                                        ? 'bg-rose-500'
                                        : 'bg-slate-400'
                                    }`}
                                  />
                                </div>
                              </div>
                            ))}
                          </div>
                        </div>

                        <div className="border-t border-[#E2E8F0] pt-3">
                          <h4 className="mb-2 text-xs font-bold text-[#0F172A]">
                            {t.report.monthlyStatsTitle}
                          </h4>
                          {monthlyStatsRows.length === 0 ? (
                            <p className="text-xs text-[#64748B]">
                              {uiLang === 'jp' ? '実績データはまだありません' : 'Chưa có dữ liệu tháng'}
                            </p>
                          ) : (
                            <div className="grid grid-cols-2 gap-2 sm:grid-cols-3">
                              {monthlyStatsRows.map((m) => (
                                <div
                                  key={m.ym}
                                  className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-2 text-xs"
                                >
                                  <div className="font-mono text-[11px] font-bold text-[#0F172A]">
                                    {m.ym}
                                  </div>
                                  <div className="mt-0.5 flex items-center justify-between text-[11px] tabular-nums">
                                    <span className="text-[#64748B]">{t.report.naiteiCountLabel}:</span>
                                    <span className="font-mono font-bold text-emerald-700">{m.naitei}</span>
                                  </div>
                                  <div className="flex items-center justify-between text-[11px] tabular-nums">
                                    <span className="text-[#64748B]">{t.report.joinedCountLabel}:</span>
                                    <span className="font-mono font-bold text-sky-700">{m.joined}</span>
                                  </div>
                                </div>
                              ))}
                            </div>
                          )}
                        </div>
                      </div>

                      {/* Right: 6-Channel Breakdown Table & Nationality */}
                      <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div className="mb-3 flex items-center justify-between">
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            {t.report.channelSummaryTitle}
                          </h3>
                          <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-emerald-700 tabular-nums">
                            {channelSum} {t.report.peopleUnit}
                          </span>
                        </div>

                        <div className="mb-3 flex h-3 w-full overflow-hidden rounded-full bg-slate-100">
                          {channelBreakdown.map((ch) =>
                            ch.count > 0 ? (
                              <div
                                key={ch.label}
                                style={{ width: `${Math.max(3, ch.pct)}%` }}
                                className={`${ch.barClass} transition-all`}
                                title={`${ch.label}: ${ch.count} (${ch.pct}%)`}
                              />
                            ) : null
                          )}
                        </div>

                        <div className="overflow-x-auto">
                          <table className="w-full border-collapse text-xs">
                            <thead>
                              <tr className="border-b border-[#E2E8F0] text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                                <th className="py-1.5 text-left">{t.report.sourceLabel}</th>
                                <th className="py-1.5 text-right">{t.report.countLabel}</th>
                                <th className="py-1.5 text-right">{t.report.ratioLabel}</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-[#F1F5F9]">
                              {channelBreakdown.map((ch) => (
                                <tr
                                  key={ch.label}
                                  onClick={() => setActiveTab(ch.targetTab)}
                                  className="cursor-pointer hover:bg-[#F8FAFC]"
                                >
                                  <td className="py-2 font-semibold text-[#0F172A]">
                                    <span className={`mr-2 inline-block h-2 w-2 rounded-full ${ch.barClass}`} />
                                    {ch.label}
                                  </td>
                                  <td className="py-2 text-right font-mono font-bold text-[#0F172A] tabular-nums">
                                    {ch.count} {t.report.peopleUnit}
                                  </td>
                                  <td className="py-2 text-right font-mono text-[#64748B] tabular-nums">
                                    {ch.pct}%
                                  </td>
                                </tr>
                              ))}
                              <tr className="border-t-2 border-[#E2E8F0] bg-[#F8FAFC] font-bold">
                                <td className="py-2 text-[#0F172A]">{t.report.totalLabel}</td>
                                <td className="py-2 text-right font-mono text-emerald-700 tabular-nums">
                                  {channelSum} {t.report.peopleUnit}
                                </td>
                                <td className="py-2 text-right font-mono text-emerald-700 tabular-nums">
                                  100%
                                </td>
                              </tr>
                            </tbody>
                          </table>
                        </div>

                        <div className="mt-4 border-t border-[#E2E8F0] pt-3">
                          <div className="mb-2 font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                            {t.report.nationalityBreakdown}
                          </div>
                          <div className="flex flex-wrap gap-2 text-xs">
                            {nationalityChartRows.map((item) => (
                              <div
                                key={item.nat}
                                className="flex items-center gap-1.5 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1"
                              >
                                <span className="font-semibold text-[#0F172A]">{item.nat}</span>
                                <span className="font-mono font-bold text-emerald-700 tabular-nums">
                                  {item.count} ({item.pct}%)
                                </span>
                              </div>
                            ))}
                          </div>
                        </div>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                      <div className="space-y-4 rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div>
                          <h3 className="mb-2.5 text-sm font-bold text-[#0F172A]">
                            {t.report.industryDist}
                          </h3>
                          <div className="space-y-2">
                            {industryChartRows.map((row) => (
                              <div key={row.industry} className="space-y-1">
                                <div className="flex items-center justify-between text-xs">
                                  <span className="font-semibold text-[#0F172A]">{row.industry}</span>
                                  <span className="font-mono font-bold text-emerald-700 tabular-nums">
                                    {row.count} {t.report.peopleUnit} ({row.pct}%)
                                  </span>
                                </div>
                                <div className="h-2 w-full overflow-hidden rounded-full bg-slate-100">
                                  <div
                                    style={{ width: `${Math.max(3, row.pct)}%` }}
                                    className="h-full rounded-full bg-[#16A34A]"
                                  />
                                </div>
                              </div>
                            ))}
                          </div>
                        </div>

                        <div className="border-t border-[#E2E8F0] pt-3">
                          <h3 className="mb-2.5 text-sm font-bold text-[#0F172A]">
                            {t.report.jlptDist}
                          </h3>
                          <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
                            {jlptChartRows.map((row) => (
                              <div
                                key={row.level}
                                className="rounded border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 text-center"
                              >
                                <div className="font-mono text-xs font-bold text-emerald-700">
                                  {row.level}
                                </div>
                                <div className="mt-0.5 font-mono text-lg font-bold text-[#0F172A] tabular-nums">
                                  {row.count}
                                </div>
                                <div className="font-mono text-[10px] font-semibold text-[#64748B] tabular-nums">
                                  {row.pct}%
                                </div>
                              </div>
                            ))}
                          </div>
                        </div>
                      </div>

                      <div className="space-y-4 rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                        <div className="flex items-center justify-between">
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            {t.report.kyujinStatsTitle}
                          </h3>
                          <span className="font-mono text-[11px] font-semibold text-[#64748B] tabular-nums">
                            {kyujinStats.totalCompanies} {t.report.companiesUnit} /{' '}
                            {kyujinStats.totalSlots} {t.report.slotsUnit}
                          </span>
                        </div>

                        <div className="grid grid-cols-3 gap-2 text-center">
                          <div className="rounded border border-emerald-200 bg-emerald-50 p-2.5">
                            <div className="text-[11px] font-semibold text-emerald-700">
                              {t.report.openLabel}
                            </div>
                            <div className="mt-0.5 font-mono text-lg font-bold text-[#0F172A] tabular-nums">
                              {kyujinStats.openSlots}
                            </div>
                            <div className="font-mono text-[10px] text-emerald-700 tabular-nums">
                              {Math.round((kyujinStats.openSlots / totalSlotsSafe) * 100)}%
                            </div>
                          </div>
                          <div className="rounded border border-amber-300 bg-amber-50 p-2.5">
                            <div className="text-[11px] font-semibold text-amber-800">
                              {t.report.bonusLabel}
                            </div>
                            <div className="mt-0.5 font-mono text-lg font-bold text-[#0F172A] tabular-nums">
                              {kyujinStats.bonusSlots}
                            </div>
                            <div className="font-mono text-[10px] text-amber-800 tabular-nums">
                              {Math.round((kyujinStats.bonusSlots / totalSlotsSafe) * 100)}%
                            </div>
                          </div>
                          <div className="rounded border border-sky-200 bg-sky-50 p-2.5">
                            <div className="text-[11px] font-semibold text-sky-700">
                              {t.report.housingLabel}
                            </div>
                            <div className="mt-0.5 font-mono text-lg font-bold text-[#0F172A] tabular-nums">
                              {housingAvailableSlots}
                            </div>
                            <div className="font-mono text-[10px] text-sky-700 tabular-nums">
                              {Math.round((housingAvailableSlots / totalSlotsSafe) * 100)}%
                            </div>
                          </div>
                        </div>

                        <div>
                          <div className="mb-2 text-xs font-bold text-[#64748B]">
                            {t.report.kyujinByIndTitle}
                          </div>
                          <div className="space-y-2.5">
                            {kyujinIndustryChartRows.map((row) => {
                              const pct = Math.round((row.total / totalSlotsSafe) * 100);
                              return (
                                <div key={row.industry} className="space-y-1">
                                  <div className="flex flex-wrap items-center justify-between gap-1 text-xs">
                                    <span className="font-semibold text-[#0F172A]">{row.industry}</span>
                                    <span className="font-mono font-bold text-[#0F172A] tabular-nums">
                                      {row.total} ({t.report.openLabel} {row.open} / {t.report.bonusLabel}{' '}
                                      {row.bonus})
                                    </span>
                                  </div>
                                  <div className="h-2 w-full overflow-hidden rounded-full bg-slate-100">
                                    <div
                                      style={{ width: `${Math.max(4, pct)}%` }}
                                      className="h-full rounded-full bg-amber-500"
                                    />
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      </div>
                    </div>

                    {/* 退職者分析レポート (Resignation Analytics) */}
                    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                      <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                        <div>
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '📊 退職者分析レポート（届出進捗・求職者転換率）'
                              : '📊 Báo cáo phân tích Người nghỉ việc (Tiến độ Nyukan & Tỉ lệ chuyển ứng viên)'}
                          </h3>
                          <p className="text-[11px] text-[#64748B]">
                            {uiLang === 'jp'
                              ? '退職者管理の総数・書類手続完了率・転職支援への転換状況を自動集計'
                              : 'Tự động tổng hợp số lượng, tỉ lệ hoàn tất giấy tờ và tỉ lệ chuyển sang tư vấn việc làm mới'}
                          </p>
                        </div>
                        <button
                          type="button"
                          onClick={() => setActiveTab('resignation')}
                          className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1 text-[11px] font-semibold text-[#0F172A] hover:border-[#16A34A] hover:text-[#16A34A] cursor-pointer"
                        >
                          {uiLang === 'jp' ? '退職者管理を開く →' : 'Mở Tab Nghỉ việc →'}
                        </button>
                      </div>

                      <div className="mb-4 grid grid-cols-2 gap-3 sm:grid-cols-4">
                        <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                          <div className="font-mono text-[10px] font-semibold uppercase text-[#64748B]">
                            {uiLang === 'jp' ? '退職者総数' : 'Tổng người nghỉ việc'}
                          </div>
                          <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
                            {resigTotal} {t.report.peopleUnit}
                          </div>
                        </div>
                        <div className="rounded-md border border-emerald-200 bg-emerald-50/70 p-3">
                          <div className="font-mono text-[10px] font-semibold uppercase text-emerald-700">
                            {uiLang === 'jp' ? '書類手続完了率' : 'Tỉ lệ hoàn tất giấy tờ'}
                          </div>
                          <div className="mt-1 font-mono text-xl font-bold text-emerald-700 tabular-nums">
                            {resigCompletionRate}%
                          </div>
                          <div className="text-[11px] text-emerald-800 tabular-nums">
                            {resigCompleted}/{resigTotal} {uiLang === 'jp' ? '完了' : 'hoàn tất'}
                          </div>
                        </div>
                        <div className="rounded-md border border-sky-200 bg-sky-50/70 p-3">
                          <div className="font-mono text-[10px] font-semibold uppercase text-sky-700">
                            {uiLang === 'jp' ? '求職者転換率' : 'Tỉ lệ chuyển thành Ứng viên'}
                          </div>
                          <div className="mt-1 font-mono text-xl font-bold text-sky-700 tabular-nums">
                            {resigConversionRate}%
                          </div>
                          <div className="text-[11px] text-sky-800 tabular-nums">
                            {resigConvertedCount}/{resigTotal} {uiLang === 'jp' ? '名連携済' : 'đã chuyển'}
                          </div>
                        </div>
                        <div className="rounded-md border border-amber-200 bg-amber-50/70 p-3">
                          <div className="font-mono text-[10px] font-semibold uppercase text-amber-800">
                            {uiLang === 'jp' ? '期限アラート中' : 'Hồ sơ sắp đến hạn'}
                          </div>
                          <div className="mt-1 font-mono text-xl font-bold text-amber-800 tabular-nums">
                            {resignationAlerts.length} {t.report.peopleUnit}
                          </div>
                        </div>
                      </div>

                      <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
                        <div className="rounded-md border border-[#E2E8F0] p-3">
                          <div className="mb-2 text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp' ? '月別 退職者推移' : 'Số người nghỉ theo tháng'}
                          </div>
                          <div className="space-y-1.5 text-xs">
                            {resigMonthRows.map((m) => (
                              <div key={m.ym} className="flex items-center justify-between">
                                <span className="font-mono text-[#475569]">{m.ym}</span>
                                <span className="font-mono font-bold text-[#0F172A] tabular-nums">
                                  {m.count} {t.report.peopleUnit}
                                </span>
                              </div>
                            ))}
                          </div>
                        </div>

                        <div className="rounded-md border border-[#E2E8F0] p-3">
                          <div className="mb-2 text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp' ? '退職元企業別（上位）' : 'Theo công ty cũ (Top)'}
                          </div>
                          <div className="space-y-1.5 text-xs">
                            {resigCompanyRows.map((c) => (
                              <div key={c.company} className="flex items-center justify-between gap-2">
                                <span className="truncate text-[#475569]" title={c.company}>
                                  {c.company}
                                </span>
                                <span className="font-mono font-bold text-[#0F172A] tabular-nums shrink-0">
                                  {c.count} {t.report.peopleUnit}
                                </span>
                              </div>
                            ))}
                          </div>
                        </div>

                        <div className="space-y-3 rounded-md border border-[#E2E8F0] p-3">
                          <div>
                            <div className="mb-1.5 text-xs font-bold text-[#0F172A]">
                              {uiLang === 'jp' ? '分野別' : 'Theo ngành nghề'}
                            </div>
                            <div className="flex flex-wrap gap-1.5 text-[11px]">
                              {resigIndustryRows.map((ind) => (
                                <span
                                  key={ind.industry}
                                  className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 font-medium text-[#0F172A]"
                                >
                                  {ind.industry}: <strong>{ind.count}</strong>
                                </span>
                              ))}
                            </div>
                          </div>
                          <div className="border-t border-[#E2E8F0] pt-2">
                            <div className="mb-1.5 text-xs font-bold text-[#0F172A]">
                              {uiLang === 'jp' ? '国籍別' : 'Theo quốc tịch'}
                            </div>
                            <div className="flex flex-wrap gap-1.5 text-[11px]">
                              {resigNatRows.map((n) => (
                                <span
                                  key={n.nat}
                                  className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-medium text-emerald-800"
                                >
                                  {n.nat}: <strong>{n.count}</strong>
                                </span>
                              ))}
                            </div>
                          </div>
                        </div>
                      </div>
                    </div>

                    {/* KHỐI 2: 📈 求職者トレンド・人気仕事傾向・需給ギャップ分析 (0ms Local Analytics) */}
                    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] space-y-4">
                      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#F1F5F9] pb-3">
                        <div>
                          <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-emerald-700">
                            {uiLang === 'jp' ? '第2の柱 · 求職者トレンド分析' : 'TRỤ CỘT 2 · XU HƯỚNG ỨNG VIÊN & CUNG CẦU'}
                          </div>
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '📈 求職者トレンド・人気仕事傾向・需給ギャップ分析'
                              : '📈 Phân tích xu hướng ứng viên, điều kiện job hot & chênh lệch cung cầu'}
                          </h3>
                          <p className="text-[11px] text-[#64748B]">
                            {uiLang === 'jp'
                              ? `当月(${candidateTrends.currentMonthYm}) vs 前月(${candidateTrends.prevMonthYm}) の登録・相談傾向をローカル即時集計`
                              : `Đối chiếu trực tiếp tháng này (${candidateTrends.currentMonthYm}) vs tháng trước (${candidateTrends.prevMonthYm}) · 0ms`}
                          </p>
                        </div>
                        <span className="rounded border border-emerald-200 bg-emerald-50 px-2.5 py-1 font-mono text-[11px] font-bold text-emerald-800 tabular-nums">
                          {uiLang === 'jp'
                            ? `登録 ${allPeopleCombined.length}名 (今月+${candidateTrends.currentMonthNewCount})`
                            : `Tổng ${allPeopleCombined.length} UV (Tháng này +${candidateTrends.currentMonthNewCount})`}
                        </span>
                      </div>

                      {/* Grouped Dual-Bar SVG Chart: Prev Month vs Current Month by Industry */}
                      <IndustryMomComparisonChart
                        industryTrends={candidateTrends.industryTrends}
                        currentMonthYm={candidateTrends.currentMonthYm}
                        prevMonthYm={candidateTrends.prevMonthYm}
                        uiLang={uiLang}
                      />

                      {/* Industry & Area MoM Trend Grid */}
                      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                        <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                          <div className="mb-2 text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '🏭 職種別 増減トレンド（前月比）'
                              : '🏭 Xu hướng tăng/giảm theo Ngành nghề'}
                          </div>
                          <div className="space-y-2">
                            {candidateTrends.industryTrends.slice(0, 6).map((row) => {
                              const vel = getTrendVelocityBadge(row.tag, uiLang);
                              return (
                                <div
                                  key={row.industry}
                                  className="flex items-center justify-between gap-2 rounded border border-[#E2E8F0] bg-white px-2.5 py-1.5 text-xs"
                                >
                                  <div className="min-w-0">
                                    <div className="truncate font-semibold text-[#0F172A]">
                                      {row.industry}
                                    </div>
                                    <div className="font-mono text-[10px] text-[#64748B] tabular-nums">
                                      {uiLang === 'jp'
                                        ? `累計 ${row.totalCount}名 (${row.sharePct}%) · 今月 ${row.currentMonthCount} / 先月 ${row.prevMonthCount}`
                                        : `Tổng ${row.totalCount} (${row.sharePct}%) · Tháng này ${row.currentMonthCount} / trước ${row.prevMonthCount}`}
                                    </div>
                                  </div>
                                  <span
                                    className={`rounded border px-2 py-0.5 text-[10px] font-bold whitespace-nowrap shrink-0 tabular-nums ${vel.badgeClass}`}
                                  >
                                    {vel.label} ({row.deltaCount >= 0 ? `+${row.deltaCount}` : row.deltaCount})
                                  </span>
                                </div>
                              );
                            })}
                          </div>
                        </div>

                        <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                          <div className="mb-2 text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '📍 エリア別 人気トレンド（前月比）'
                              : '📍 Xu hướng theo Khu vực mong muốn'}
                          </div>
                          <div className="space-y-2">
                            {candidateTrends.areaTrends.slice(0, 6).map((row) => {
                              const vel = getTrendVelocityBadge(row.tag, uiLang);
                              const areaDelta = row.currentMonthCount - row.prevMonthCount;
                              return (
                                <div
                                  key={row.area}
                                  className="flex items-center justify-between gap-2 rounded border border-[#E2E8F0] bg-white px-2.5 py-1.5 text-xs"
                                >
                                  <div className="min-w-0">
                                    <div className="truncate font-semibold text-[#0F172A]">
                                      {row.area}
                                    </div>
                                    <div className="font-mono text-[10px] text-[#64748B] tabular-nums">
                                      {uiLang === 'jp'
                                        ? `累計 ${row.totalCount}名 (${row.sharePct}%) · 今月 ${row.currentMonthCount} / 先月 ${row.prevMonthCount}`
                                        : `Tổng ${row.totalCount} (${row.sharePct}%) · Tháng này ${row.currentMonthCount} / trước ${row.prevMonthCount}`}
                                    </div>
                                  </div>
                                  <span
                                    className={`rounded border px-2 py-0.5 text-[10px] font-bold whitespace-nowrap shrink-0 tabular-nums ${vel.badgeClass}`}
                                  >
                                    {vel.label} ({areaDelta >= 0 ? `+${areaDelta}` : areaDelta})
                                  </span>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      </div>

                      {/* Residence & Desired Area Market Analysis */}
                      <ResidenceAreaMarketCard
                        analysis={evaluateResidenceAreaMarketAnalysis(allPeopleCombined)}
                        uiLang={uiLang}
                      />

                      {/* Top 5 Conditions + 5 Motives */}
                      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                        <div className="rounded-md border border-[#E2E8F0] p-3">
                          <div className="mb-2 text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '⭐ 候補者がよく求める人気労働条件 TOP5'
                              : '⭐ Top 5 điều kiện việc làm được ứng viên hỏi nhiều nhất'}
                          </div>
                          <div className="space-y-1.5">
                            {candidateTrends.topConditions.map((cond, idx) => (
                              <div key={cond.key} className="space-y-1">
                                <div className="flex items-center justify-between text-xs">
                                  <span className="font-semibold text-[#0F172A]">
                                    #{idx + 1} {uiLang === 'jp' ? cond.labelJa : cond.labelVi}
                                  </span>
                                  <span className="font-mono font-bold text-emerald-700 tabular-nums">
                                    {cond.demandCount} ({cond.demandPct}%)
                                  </span>
                                </div>
                                <div className="h-1.5 w-full overflow-hidden rounded-full bg-slate-100">
                                  <div
                                    style={{ width: `${Math.max(4, cond.demandPct)}%` }}
                                    className="h-full rounded-full bg-[#16A34A]"
                                  />
                                </div>
                              </div>
                            ))}
                          </div>
                        </div>

                        <div className="rounded-md border border-[#E2E8F0] p-3">
                          <div className="mb-2 text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '🧭 転職・求職の主な動機（5分類）'
                              : '🧭 5 nhóm lý do / động lực tìm việc chính'}
                          </div>
                          <div className="space-y-1.5">
                            {candidateTrends.motives.map((m) => (
                              <div key={m.key} className="space-y-1">
                                <div className="flex items-center justify-between text-xs">
                                  <span className="font-medium text-[#334155]">
                                    {uiLang === 'jp' ? m.labelJa : m.labelVi}
                                  </span>
                                  <span className="font-mono font-bold text-sky-700 tabular-nums">
                                    {m.count} ({m.pct}%)
                                  </span>
                                </div>
                                <div className="h-1.5 w-full overflow-hidden rounded-full bg-slate-100">
                                  <div
                                    style={{ width: `${Math.max(4, m.pct)}%` }}
                                    className="h-full rounded-full bg-sky-500"
                                  />
                                </div>
                              </div>
                            ))}
                          </div>
                        </div>
                      </div>

                      {/* Visual Supply vs Demand Dual-Bar Chart */}
                      <SupplyDemandComparisonChart
                        gaps={candidateTrends.supplyDemandGaps}
                        uiLang={uiLang}
                      />

                      {/* Supply vs Demand Gap & 3 Proposals */}
                      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
                        <div className="rounded-md border border-[#E2E8F0] p-3">
                          <div className="mb-2 text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '⚖️ 求職需要 vs 求人枠（需給ギャップ）'
                              : '⚖️ Chênh lệch Cung (Kyujin mở) - Cầu (Ứng viên)'}
                          </div>
                          <div className="overflow-x-auto">
                            <table className="w-full border-collapse text-left text-xs">
                              <thead>
                                <tr className="border-b border-[#E2E8F0] text-[10px] font-semibold uppercase text-[#64748B]">
                                  <th className="py-1.5 pr-2">{uiLang === 'jp' ? '分野' : 'Ngành'}</th>
                                  <th className="px-2 py-1.5 text-right">{uiLang === 'jp' ? '求職者' : 'Ứng viên'}</th>
                                  <th className="px-2 py-1.5 text-right">{uiLang === 'jp' ? '募集中枠' : 'Slot mở'}</th>
                                  <th className="py-1.5 pl-2 text-right">{uiLang === 'jp' ? '判定' : 'Trạng thái'}</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-[#F1F5F9]">
                                {candidateTrends.supplyDemandGaps.slice(0, 6).map((g) => (
                                  <tr key={g.industry}>
                                    <td className="py-1.5 pr-2 font-semibold text-[#0F172A]">{g.industry}</td>
                                    <td className="px-2 py-1.5 text-right font-mono tabular-nums">
                                      {g.candidateDemand}
                                    </td>
                                    <td className="px-2 py-1.5 text-right font-mono tabular-nums">
                                      {g.openKyujinSlots}
                                    </td>
                                    <td className="py-1.5 pl-2 text-right">
                                      <span
                                        className={`rounded border px-1.5 py-0.5 text-[10px] font-semibold ${
                                          g.status === 'need_more_jobs'
                                            ? 'border-rose-300 bg-rose-50 text-rose-700'
                                            : g.status === 'need_more_candidates'
                                            ? 'border-sky-300 bg-sky-50 text-sky-800'
                                            : 'border-emerald-200 bg-emerald-50 text-emerald-700'
                                        }`}
                                      >
                                        {g.status === 'need_more_jobs'
                                          ? uiLang === 'jp'
                                            ? '求人不足'
                                            : 'Thiếu đơn'
                                          : g.status === 'need_more_candidates'
                                          ? uiLang === 'jp'
                                            ? '候補者募集余地'
                                            : 'Dư đơn'
                                          : uiLang === 'jp'
                                          ? '均衡'
                                          : 'Cân bằng'}
                                      </span>
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        </div>

                        <div className="rounded-md border border-emerald-200 bg-emerald-50/40 p-3 space-y-2">
                          <div className="text-xs font-bold text-emerald-900">
                            {uiLang === 'jp'
                              ? '💡 採用・FB広告・企業営業の自動アクション提案（3案）'
                              : '💡 3 Đề xuất hành động ngay (Tuyển dụng · FB Ads · Eigyo)'}
                          </div>
                          {candidateTrends.proposals.map((prop) => (
                            <div
                              key={prop.id}
                              className="rounded border border-emerald-200 bg-white p-2.5 text-xs"
                            >
                              <div className="font-bold text-[#0F172A]">
                                {uiLang === 'jp' ? prop.titleJa : prop.titleVi}
                              </div>
                              <div className="mt-0.5 text-[11px] leading-relaxed text-[#475569]">
                                {uiLang === 'jp' ? prop.detailJa : prop.detailVi}
                              </div>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>

                    {/* KHỐI 3: 🏢 受入企業別 離職率・定着ランキング */}
                    {(() => {
                      const totalCompanies = companyTurnoverRanking.length;
                      const highTurnoverCount = companyTurnoverRanking.filter((r) => r.isHighTurnover).length;
                      const highAlertWatchCount = companyTurnoverRanking.filter((r) => r.isHighAlertWatch).length;
                      const displayedTurnoverRows = turnoverWatchlistOnly
                        ? companyTurnoverRanking.filter((r) => r.isHighAlertWatch)
                        : companyTurnoverRanking;
                      const sumResig = companyTurnoverRanking.reduce((s, r) => s + r.resignationCount, 0);
                      const sumRoster = companyTurnoverRanking.reduce((s, r) => s + r.totalRoster, 0);
                      const overallTurnoverRatePct =
                        sumRoster > 0 ? Math.round((sumResig / sumRoster) * 100) : 0;
                      return (
                    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] space-y-3">
                      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#F1F5F9] pb-3">
                        <div>
                          <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-rose-700">
                            {uiLang === 'jp' ? '第3の柱 · 定着・離職率ガバナンス' : 'TRỤ CỘT 3 · TỈ LỆ NGHỈ VIỆC & GIỮ CHÂN THEO CÔNG TY'}
                          </div>
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '🏢 受入企業別 離職率・定着ランキング（離職率25%以上アラート）'
                              : '🏢 Bảng xếp hạng Tỉ lệ nghỉ việc & Giữ chân theo Công ty tiếp nhận'}
                          </h3>
                        </div>
                        <div className="flex flex-wrap items-center gap-2 font-mono text-xs tabular-nums">
                          <span className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1 font-semibold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? `分析対象: ${totalCompanies}社`
                              : `${totalCompanies} công ty`}
                          </span>
                          <span className="rounded border border-amber-200 bg-amber-50 px-2.5 py-1 font-bold text-amber-800">
                            {uiLang === 'jp'
                              ? `全体離職率: ${overallTurnoverRatePct}%`
                              : `TB nghỉ: ${overallTurnoverRatePct}%`}
                          </span>
                          <span className="rounded border border-rose-200 bg-rose-50 px-2.5 py-1 font-bold text-rose-700">
                            {uiLang === 'jp'
                              ? `🚨 高離職警戒(≥25%): ${highTurnoverCount}社`
                              : `🚨 Cảnh báo ≥25%: ${highTurnoverCount} Cty`}
                          </span>
                        </div>
                      </div>

                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => setTurnoverWatchlistOnly(false)}
                            className={`rounded-md border px-2.5 py-1 text-[11px] font-bold transition-colors cursor-pointer ${
                              !turnoverWatchlistOnly
                                ? 'border-[#0F172A] bg-[#0F172A] text-white'
                                : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:border-[#CBD5E1]'
                            }`}
                          >
                            すべて表示 ({totalCompanies})
                          </button>
                          <button
                            type="button"
                            onClick={() => setTurnoverWatchlistOnly(true)}
                            className={`rounded-md border px-2.5 py-1 text-[11px] font-bold transition-colors cursor-pointer ${
                              turnoverWatchlistOnly
                                ? 'border-rose-600 bg-rose-600 text-white'
                                : 'border-rose-200 bg-rose-50 text-rose-700 hover:bg-rose-100'
                            }`}
                          >
                            🚨 重点警戒（受入3名以上 &amp; 離職率25%以上） ({highAlertWatchCount})
                          </button>
                        </div>
                        <span className="text-[11px] text-[#64748B]">
                          {uiLang === 'jp'
                            ? '※企業名クリックで支援中・退職者メンバー一覧を表示'
                            : '※ Bấm vào tên công ty để xem danh sách đang shien & đã nghỉ việc'}
                        </span>
                      </div>

                      {displayedTurnoverRows.length === 0 ? (
                        <p className="text-xs text-[#64748B]">
                          {turnoverWatchlistOnly
                            ? uiLang === 'jp'
                              ? '現在、重点警戒（受入3名以上 & 離職率25%以上）に該当する企業はありません。'
                              : 'Hiện không có công ty nào thuộc nhóm cảnh báo trọng điểm (từ 3 người & nghỉ ≥25%).'
                            : uiLang === 'jp'
                            ? '企業別の在籍・退職データが蓄積されると自動表示されます。'
                            : 'Chưa có đủ dữ liệu công ty để xếp hạng.'}
                        </p>
                      ) : (
                        <div className="overflow-x-auto">
                          <table className="w-full min-w-[760px] border-collapse text-left text-xs">
                            <thead>
                              <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-[10px] font-semibold uppercase text-[#64748B]">
                                <th className="px-3 py-2">{uiLang === 'jp' ? '受入企業名' : 'Công ty tiếp nhận'}</th>
                                <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '支援・配属母数' : 'Đang shien + Đã nghỉ'}</th>
                                <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '退職者数' : 'Số ca nghỉ'}</th>
                                <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '6ヶ月未満早期' : 'Nghỉ <6 tháng'}</th>
                                <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '離職率' : 'Tỉ lệ nghỉ'}</th>
                                <th className="px-3 py-2">{uiLang === 'jp' ? '主な離職理由' : 'Lý do chính'}</th>
                                <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '判定' : 'Đánh giá'}</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-[#E2E8F0]">
                              {displayedTurnoverRows.map((row) => {
                                const barWidthPct = Math.min(100, Math.max(0, row.turnoverRatePct));
                                const barColorClass =
                                  row.turnoverRatePct >= 50
                                    ? 'bg-rose-600'
                                    : row.turnoverRatePct >= 25
                                    ? 'bg-amber-500'
                                    : 'bg-emerald-500';
                                return (
                                  <tr
                                    key={row.companyName}
                                    className={row.isHighTurnover ? 'bg-rose-50/50 hover:bg-rose-50' : 'hover:bg-[#F8FAFC]'}
                                  >
                                    <td className="px-3 py-2 font-semibold text-[#0F172A]">
                                      <button
                                        type="button"
                                        onClick={() => setCompanyTurnoverDetailModal(row)}
                                        className="inline-flex items-center gap-1.5 text-left font-semibold text-[#0F172A] hover:text-emerald-700 hover:underline cursor-pointer"
                                        title={
                                          uiLang === 'jp'
                                            ? 'クリックして支援中・退職者の詳細を表示'
                                            : 'Bấm để xem chi tiết nhân sự đang shien và đã nghỉ việc'
                                        }
                                      >
                                        <span>{row.companyName}</span>
                                        <span className="text-[10px] text-[#64748B]">🔍</span>
                                      </button>
                                    </td>
                                    <td className="px-3 py-2 text-right font-mono tabular-nums">
                                      {row.totalRoster}{' '}
                                      <span className="text-[10px] text-[#64748B]">
                                        ({uiLang === 'jp' ? `在籍${row.activeSupportedCount}` : `shien ${row.activeSupportedCount}`})
                                      </span>
                                    </td>
                                    <td className="px-3 py-2 text-right font-mono font-bold text-[#0F172A] tabular-nums">
                                      {row.resignationCount}
                                    </td>
                                    <td className="px-3 py-2 text-right font-mono text-amber-800 tabular-nums">
                                      {row.earlyTurnoverCount}
                                    </td>
                                    <td className="px-3 py-2 text-right font-mono font-bold tabular-nums">
                                      <div className="ml-auto flex w-28 flex-col items-end gap-1">
                                        <span
                                          className={
                                            row.turnoverRatePct >= 50
                                              ? 'text-rose-700'
                                              : row.turnoverRatePct >= 25
                                              ? 'text-amber-700'
                                              : 'text-emerald-700'
                                          }
                                        >
                                          {row.turnoverRatePct}%
                                        </span>
                                        <div className="h-1.5 w-full overflow-hidden rounded-full bg-slate-200">
                                          <div
                                            className={`h-full rounded-full transition-all ${barColorClass}`}
                                            style={{ width: `${barWidthPct}%` }}
                                          />
                                        </div>
                                      </div>
                                    </td>
                                    <td className="px-3 py-2 text-[#475569]">
                                      {uiLang === 'jp' ? row.topReasonJa : row.topReasonVi}
                                    </td>
                                    <td className="px-3 py-2 text-right">
                                      {row.isHighTurnover ? (
                                        <span className="inline-flex items-center gap-1 rounded border border-rose-300 bg-rose-100 px-2 py-0.5 text-[10px] font-bold text-rose-800 whitespace-nowrap">
                                          {uiLang === 'jp' ? '🚨 離職率高 (≥25%)' : '🚨 Tỉ lệ nghỉ cao (≥25%)'}
                                        </span>
                                      ) : row.resignationCount === 0 ? (
                                        <span className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-700 whitespace-nowrap">
                                          {uiLang === 'jp' ? '🟢 定着良好' : '🟢 Giữ chân tốt'}
                                        </span>
                                      ) : (
                                        <span className="inline-flex items-center gap-1 rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[10px] font-semibold text-slate-600 whitespace-nowrap">
                                          {uiLang === 'jp' ? '🟡 要観察' : '🟡 Theo dõi'}
                                        </span>
                                      )}
                                    </td>
                                  </tr>
                                );
                              })}
                            </tbody>
                          </table>
                        </div>
                      )}
                    </div>
                      );
                    })()}

                    {/* KHỐI 4: 📉 辞退理由分析 ＆ 面接調整スピード（リードタイム） */}
                    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] space-y-4">
                      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#F1F5F9] pb-3">
                        <div>
                          <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-rose-700">
                            {uiLang === 'jp'
                              ? '第4の柱 · 辞退要因 & 面接調整リードタイム分析'
                              : 'TRỤ CỘT 4 · LÝ DO BỎ ĐƠN & TỐC ĐỘ SẮP LỊCH PV EIGYO'}
                          </div>
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            📉 辞退理由分析 ＆ 面接調整スピード（リードタイム）
                          </h3>
                        </div>
                        <div className="flex flex-wrap items-center gap-2 font-mono text-xs tabular-nums">
                          <span className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1 font-semibold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? `辞退・離脱計: ${declineAndLeadTime.totalDeclineCases}件`
                              : `Tổng bỏ đơn/rớt: ${declineAndLeadTime.totalDeclineCases} ca`}
                          </span>
                          <span className="rounded border border-rose-200 bg-rose-50 px-2.5 py-1 font-bold text-rose-700">
                            {uiLang === 'jp'
                              ? `⏳ 7日以上待ち離脱: ${declineAndLeadTime.longInterviewDelayCases}件 (${declineAndLeadTime.longInterviewDelayRatePct}%)`
                              : `⏳ Chờ PV ≥7 ngày: ${declineAndLeadTime.longInterviewDelayCases} ca (${declineAndLeadTime.longInterviewDelayRatePct}%)`}
                          </span>
                          <span className="rounded border border-sky-200 bg-sky-50 px-2.5 py-1 font-bold text-sky-800">
                            {uiLang === 'jp'
                              ? `全体平均調整: ${declineAndLeadTime.overallAvgLeadDays}日`
                              : `TB chờ PV: ${declineAndLeadTime.overallAvgLeadDays} ngày`}
                          </span>
                          <span className="rounded border border-rose-300 bg-rose-100 px-2.5 py-1 font-bold text-rose-800">
                            {uiLang === 'jp'
                              ? `🚨 7日超遅延企業: ${declineAndLeadTime.alertOver7DaysCompaniesCount}社`
                              : `🚨 Cty ngâm >7 ngày: ${declineAndLeadTime.alertOver7DaysCompaniesCount}`}
                          </span>
                        </div>
                      </div>

                      <div className="grid grid-cols-1 gap-4 lg:grid-cols-5">
                        {/* Left: Decline reason breakdown */}
                        <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5 lg:col-span-2 space-y-2.5">
                          <div className="text-xs font-bold text-[#0F172A]">
                            {uiLang === 'jp'
                              ? '辞退・選考離脱の内訳（特に7日以上の面接調整遅れ）'
                              : 'Tỷ lệ các nhóm lý do bỏ đơn / dừng tuyển'}
                          </div>
                          {declineAndLeadTime.totalDeclineCases === 0 ? (
                            <p className="text-xs text-[#64748B]">
                              {uiLang === 'jp'
                                ? '辞退・不合格データはまだありません。'
                                : 'Chưa có dữ liệu bỏ đơn / trượt để phân tích.'}
                            </p>
                          ) : (
                            <div className="space-y-2">
                              {declineAndLeadTime.reasonStats.map((stat) => {
                                const barColor =
                                  stat.tone === 'rose'
                                    ? 'bg-rose-600'
                                    : stat.tone === 'amber'
                                    ? 'bg-amber-500'
                                    : stat.tone === 'sky'
                                    ? 'bg-sky-500'
                                    : stat.tone === 'violet'
                                    ? 'bg-violet-500'
                                    : 'bg-slate-400';
                                return (
                                  <div key={stat.key} className="space-y-1 text-xs">
                                    <div className="flex items-center justify-between gap-2">
                                      <span
                                        className={
                                          stat.key === 'interview_delay_long'
                                            ? 'font-bold text-rose-800'
                                            : 'font-medium text-[#334155]'
                                        }
                                      >
                                        {uiLang === 'jp' ? stat.labelJa : stat.labelVi}
                                      </span>
                                      <span className="font-mono font-bold tabular-nums text-[#0F172A] shrink-0">
                                        {stat.count}件 ({stat.pct}%)
                                      </span>
                                    </div>
                                    <div className="h-2 w-full overflow-hidden rounded-full bg-slate-200">
                                      <div
                                        className={`h-full rounded-full transition-all ${barColor}`}
                                        style={{ width: `${Math.min(100, Math.max(0, stat.pct))}%` }}
                                      />
                                    </div>
                                  </div>
                                );
                              })}
                            </div>
                          )}
                        </div>

                        {/* Right: Company average interview lead time table */}
                        <div className="lg:col-span-3 space-y-2">
                          <div className="flex flex-wrap items-center justify-between gap-2">
                            <div className="text-xs font-bold text-[#0F172A]">
                              ⏱️ 企業別・平均面接調整日数（提出日 → 面接日 / 待機経過）
                            </div>
                            <span className="text-[11px] text-[#64748B]">
                              {uiLang === 'jp'
                                ? '※平均7日超の企業を赤色アラート表示'
                                : '※ Cảnh báo đỏ công ty ngâm lịch PV trung bình > 7 ngày'}
                            </span>
                          </div>
                          {declineAndLeadTime.companyLeadTimes.length === 0 ? (
                            <p className="rounded-lg border border-dashed border-[#E2E8F0] p-3 text-xs text-[#64748B]">
                              {uiLang === 'jp'
                                ? '推薦日（proposalDate）が登録された企業データが蓄積されると表示されます。'
                                : 'Cần dữ liệu ngày tiến cử (proposalDate) để tính tốc độ chờ PV theo doanh nghiệp.'}
                            </p>
                          ) : (
                            <div className="max-h-72 overflow-auto rounded-lg border border-[#E2E8F0]">
                              <table className="w-full min-w-[540px] border-collapse text-left text-xs">
                                <thead className="sticky top-0 bg-[#F8FAFC]">
                                  <tr className="border-b border-[#E2E8F0] text-[10px] font-semibold uppercase text-[#64748B]">
                                    <th className="px-3 py-2">{uiLang === 'jp' ? '受入企業名' : 'Doanh nghiệp'}</th>
                                    <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '件数 (待機中)' : 'Số hồ sơ (Đang chờ)'}</th>
                                    <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '7日超待ち' : 'Chờ ≥7 ngày'}</th>
                                    <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '平均調整日数' : 'TB ngày chờ PV'}</th>
                                    <th className="px-3 py-2 text-right">{uiLang === 'jp' ? '判定' : 'Cảnh báo'}</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-[#E2E8F0]">
                                  {declineAndLeadTime.companyLeadTimes.map((item) => (
                                    <tr
                                      key={item.companyName}
                                      className={
                                        item.isOver7DaysAlert
                                          ? 'bg-rose-50/70 hover:bg-rose-50'
                                          : 'hover:bg-[#F8FAFC]'
                                      }
                                    >
                                      <td className="px-3 py-2 font-semibold text-[#0F172A]">
                                        {item.companyName}
                                      </td>
                                      <td className="px-3 py-2 text-right font-mono tabular-nums">
                                        {item.sampleCount}{' '}
                                        {item.stillWaitingCount > 0 ? (
                                          <span className="text-[10px] text-amber-700">
                                            ({uiLang === 'jp' ? `待機${item.stillWaitingCount}` : `chờ ${item.stillWaitingCount}`})
                                          </span>
                                        ) : null}
                                      </td>
                                      <td className="px-3 py-2 text-right font-mono font-bold text-rose-700 tabular-nums">
                                        {item.longWait7PlusCount}
                                      </td>
                                      <td className="px-3 py-2 text-right font-mono font-bold tabular-nums">
                                        <span
                                          className={
                                            item.isOver7DaysAlert
                                              ? 'text-rose-700'
                                              : item.avgLeadDays >= 5
                                              ? 'text-amber-700'
                                              : 'text-emerald-700'
                                          }
                                        >
                                          {item.avgLeadDays}日
                                        </span>
                                        <span className="ml-1 text-[10px] font-normal text-[#64748B]">
                                          (max {item.maxLeadDays}日)
                                        </span>
                                      </td>
                                      <td className="px-3 py-2 text-right">
                                        {item.isOver7DaysAlert ? (
                                          <span className="inline-flex items-center rounded border border-rose-300 bg-rose-100 px-2 py-0.5 text-[10px] font-bold text-rose-800 whitespace-nowrap">
                                            🚨 平均7日超（対応遅延）
                                          </span>
                                        ) : item.avgLeadDays >= 5 ? (
                                          <span className="inline-flex items-center rounded border border-amber-200 bg-amber-50 px-2 py-0.5 text-[10px] font-semibold text-amber-800 whitespace-nowrap">
                                            🟡 やや遅め
                                          </span>
                                        ) : (
                                          <span className="inline-flex items-center rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-700 whitespace-nowrap">
                                            ⚡ 迅速 ({item.avgLeadDays}日)
                                          </span>
                                        )}
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          )}
                        </div>
                      </div>
                    </div>

                    {/* Facebook Messenger Webhook Panel */}
                    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="flex items-center gap-2">
                          <ShieldCheck className="h-4 w-4 text-emerald-700" aria-hidden="true" />
                          <h3 className="text-sm font-bold text-[#0F172A]">
                            Facebook Messenger Webhook (Meta Developers)
                          </h3>
                        </div>
                        <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-mono text-[10px] font-bold text-emerald-700">
                          {t.readyBadge}
                        </span>
                      </div>

                      <p className="mt-1.5 text-xs text-[#64748B]">
                        {uiLang === 'jp'
                          ? 'Fanpageからの新規メッセージは自動解析され「FB会社公式」に保存されます。'
                          : 'Tin nhắn mới từ ứng viên qua Fanpage sẽ được bóc tách tự động và lưu vào mục '}
                        {uiLang === 'vi' && <strong className="text-[#0F172A]">Fanpage cty</strong>}
                      </p>

                      <div className="mt-3 flex flex-wrap items-center gap-2">
                        <input
                          type="text"
                          readOnly
                          value={liveMessengerWebhookUrl}
                          aria-label="Webhook URL"
                          className="min-w-[260px] flex-1 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 font-mono text-xs text-[#0F172A]"
                        />
                        <button
                          type="button"
                          onClick={handleCopyWebhookUrl}
                          className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                          {t.copyUrl}
                        </button>
                        <button
                          type="button"
                          onClick={openMessengerLinkModal}
                          className="inline-flex items-center gap-1.5 rounded-md border border-sky-200 bg-sky-50 px-3 py-2 text-xs font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <Link2 className="h-3.5 w-3.5" aria-hidden="true" />
                          {t.linkMessenger}
                        </button>
                        <button
                          type="button"
                          disabled={isRefreshingSql}
                          onClick={() => void refreshCrmFromSql(false)}
                          className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-2 text-xs font-semibold text-[#0F172A] hover:bg-[#F8FAFC] disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <RefreshCw
                            className={`h-3.5 w-3.5 ${isRefreshingSql ? 'animate-spin' : ''}`}
                            aria-hidden="true"
                          />
                          {uiLang === 'jp' ? 'Messenger同期' : 'Đồng bộ Messenger'}
                        </button>
                      </div>

                      <div className="mt-3 flex flex-wrap gap-3 font-mono text-[10px] text-[#64748B]">
                        <span>
                          Verify Token:{' '}
                          <strong
                            className={
                              webhookStatus?.hasVerifyToken ? 'text-emerald-700' : 'text-sky-700'
                            }
                          >
                            {webhookStatus?.hasVerifyToken ? 'Configured' : 'Optional'}
                          </strong>
                        </span>
                        <span>·</span>
                        <span>
                          App Secret:{' '}
                          <strong
                            className={
                              webhookStatus?.hasAppSecret ? 'text-emerald-700' : 'text-sky-700'
                            }
                          >
                            {webhookStatus?.hasAppSecret ? 'HMAC Protected' : 'Optional'}
                          </strong>
                        </span>
                        <span>·</span>
                        <span>
                          Account:{' '}
                          <strong className="text-emerald-700">
                            {authUser?.email || 'Active'}
                          </strong>
                        </span>
                      </div>
                    </div>

                    <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <h3 className="text-sm font-bold text-[#0F172A]">{t.report.gasTitle}</h3>
                        <button
                          type="button"
                          onClick={async () => {
                            const ok = await copyTextSafely(GAS_CALENDAR_APP_SNIPPET);
                            showToast(ok ? `📋 ${t.report.copyGasCode}` : t.toasts.copyFailed);
                          }}
                          className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-2.5 py-1 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 cursor-pointer"
                        >
                          <Copy className="h-3 w-3" aria-hidden="true" />
                          {t.report.copyGasCode}
                        </button>
                      </div>
                      <p className="mt-1 text-xs text-[#64748B]">
                        {uiLang === 'jp'
                          ? '【GAS → CRM】Googleシートからの誤上書き防止のため初期状態は保護中です（CRM → サーバー／ローカル自動保存は常にON）。GASへ送信する場合のみヘッダーの保護ボタンを解除してください。'
                          : '【Chiều GAS → CRM】Mặc định khóa ghi đè từ Google Sheet để bảo vệ dữ liệu mới (Chiều CRM → Server & bản sao cục bộ luôn tự động lưu). Chỉ mở khóa khi cần đẩy dữ liệu sang GAS.'}
                      </p>
                      <div className="mt-3 flex flex-wrap items-center gap-2">
                        <input
                          type="text"
                          value={gasWebAppUrl}
                          onChange={(e) => setGasWebAppUrl(e.target.value)}
                          placeholder="https://script.google.com/macros/s/..."
                          className="min-w-[280px] flex-1 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                        />
                        <button
                          type="button"
                          disabled={gasWriteLocked || isSyncingGas}
                          onClick={handleSyncToGas}
                          className="rounded-md bg-[#16A34A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#15803D] disabled:opacity-40 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          {isSyncingGas ? t.report.sending : t.report.syncToGas}
                        </button>
                      </div>
                    </div>
                      </div>
                    )}
                  </div>
                );
              })()}
          </main>

          {/* RIGHT SYSTEM ALERTS PANE */}
          <aside className="border-t border-[#E2E8F0] bg-white p-5 lg:overflow-y-auto lg:border-t-0 print:hidden">
            <div className="mb-4 font-mono text-[10px] font-semibold uppercase tracking-widest text-[#64748B]">
              {t.systemAlerts}
            </div>

            {/* Messenger Webhook Quick Status Card */}
            <div className="mb-4 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
              <div className="flex items-center justify-between gap-2">
                <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                  {t.messengerWebhook}
                </span>
                <span className="rounded bg-emerald-50 border border-emerald-200 px-1.5 py-0.5 font-mono text-[10px] font-bold text-emerald-700">
                  {t.readyBadge}
                </span>
              </div>
              <div
                className="mt-2 truncate font-mono text-[10px] text-[#64748B]"
                title={liveMessengerWebhookUrl}
              >
                {liveMessengerWebhookUrl}
              </div>
              <div className="mt-2.5 flex flex-col gap-1.5">
                <button
                  type="button"
                  onClick={openMessengerLinkModal}
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded bg-sky-600 px-2.5 py-1.5 text-[11px] font-semibold text-white hover:bg-sky-700 whitespace-nowrap cursor-pointer"
                >
                  <Link2 className="h-3 w-3" aria-hidden="true" />
                  {t.linkMessenger}
                </button>
                <div className="flex gap-1.5">
                  <button
                    type="button"
                    onClick={handleCopyWebhookUrl}
                    className="inline-flex flex-1 items-center justify-center gap-1 rounded border border-[#E2E8F0] bg-white px-2.5 py-1 text-[10px] font-semibold text-[#0F172A] hover:border-emerald-300 whitespace-nowrap cursor-pointer"
                  >
                    <Copy className="h-3 w-3" aria-hidden="true" />
                    {t.copyUrl}
                  </button>
                  {fbPageLink && (
                    <a
                      href={fbPageLink}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-white px-2.5 py-1 text-[10px] font-semibold text-sky-700 hover:border-sky-300 whitespace-nowrap"
                    >
                      <ExternalLink className="h-3 w-3" aria-hidden="true" />
                      {t.openPage}
                    </a>
                  )}
                </div>
              </div>
            </div>

            {/* Alert Card 1: Integrated Weekly Schedule (Mon-Sun) + Upcoming PV / Mendan + Google Calendar Sync */}
            <div className="mb-4 space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                  {t.nextPvMendan}
                </span>
                <div className="flex items-center gap-1">
                  <div className="inline-flex rounded border border-[#E2E8F0] bg-[#F8FAFC] p-0.5 text-[10px] font-semibold">
                    <button
                      type="button"
                      onClick={() => setWeeklyScheduleViewMode('integrated')}
                      className={`rounded px-1.5 py-0.5 cursor-pointer ${
                        weeklyScheduleViewMode === 'integrated'
                          ? 'bg-white text-[#0F172A] shadow-xs'
                          : 'text-[#64748B] hover:text-[#0F172A]'
                      }`}
                    >
                      🗓️ {uiLang === 'jp' ? '今週(月〜日)' : 'Lịch 7 ngày'}
                    </button>
                    <button
                      type="button"
                      onClick={() => setWeeklyScheduleViewMode('cards')}
                      className={`rounded px-1.5 py-0.5 cursor-pointer ${
                        weeklyScheduleViewMode === 'cards'
                          ? 'bg-white text-[#0F172A] shadow-xs'
                          : 'text-[#64748B] hover:text-[#0F172A]'
                      }`}
                    >
                      📋 {uiLang === 'jp' ? '面談カード' : 'Thẻ PV'} ({upcomingMendanAlerts.length})
                    </button>
                  </div>
                  <button
                    type="button"
                    disabled={isBulkSyncingCalendar}
                    onClick={requestBulkSyncUpcomingCalendar}
                    className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-1 text-[10px] font-semibold text-emerald-700 hover:bg-emerald-100 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                    title={t.syncAllUpcoming}
                  >
                    <Calendar className="h-3 w-3" aria-hidden="true" />
                    {isBulkSyncingCalendar ? t.syncingCalendarBtn : t.syncAllUpcoming}
                  </button>
                </div>
              </div>

              {weeklyScheduleViewMode === 'integrated' ? (
                <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                  <div className="mb-2 flex flex-wrap items-center justify-between gap-1.5">
                    <span className="text-[11px] font-bold text-[#0F172A]">
                      📅{' '}
                      {uiLang === 'jp'
                        ? '今週の統合スケジュール（今日〜6日後）'
                        : 'Lịch trình tuần tích hợp (Hôm nay → +6 ngày)'}
                    </span>
                    <span className="font-mono text-[10px] font-semibold text-[#64748B] tabular-nums">
                      {weeklyIntegratedSchedule.counts.total}{' '}
                      {uiLang === 'jp' ? '件' : 'việc'}
                    </span>
                  </div>

                  {/* Legend & Filter Pills */}
                  <div className="mb-2.5 flex flex-wrap items-center gap-1">
                    {(
                      [
                        {
                          id: 'all',
                          label: uiLang === 'jp' ? `全 ${weeklyIntegratedSchedule.counts.total}` : `Tất cả (${weeklyIntegratedSchedule.counts.total})`,
                          activeCls: 'border-[#0F172A] bg-[#0F172A] text-white',
                        },
                        {
                          id: 'interview',
                          label: `🔵 ${uiLang === 'jp' ? '面談・面接' : 'Mendan/PV'} (${weeklyIntegratedSchedule.counts.interview})`,
                          activeCls: 'border-sky-600 bg-sky-600 text-white',
                        },
                        {
                          id: 'periodic_mendan',
                          label: `🟢 ${uiLang === 'jp' ? '定期3M' : 'Định kỳ 3T'} (${weeklyIntegratedSchedule.counts.periodicMendan})`,
                          activeCls: 'border-emerald-600 bg-emerald-600 text-white',
                        },
                        {
                          id: 'deadline',
                          label: `🔴 ${uiLang === 'jp' ? 'ビザ・退職期限' : 'Hạn Visa/Nghỉ'} (${weeklyIntegratedSchedule.counts.deadline})`,
                          activeCls: 'border-rose-600 bg-rose-600 text-white',
                        },
                      ] as const
                    ).map((f) => (
                      <button
                        key={f.id}
                        type="button"
                        onClick={() => setWeeklyScheduleFilter(f.id)}
                        className={`rounded border px-1.5 py-0.5 text-[10px] font-semibold transition-colors cursor-pointer ${
                          weeklyScheduleFilter === f.id
                            ? f.activeCls
                            : 'border-[#E2E8F0] bg-white text-[#475569] hover:border-[#CBD5E1]'
                        }`}
                      >
                        {f.label}
                      </button>
                    ))}
                  </div>

                  {/* 7-Day Bucket List */}
                  <div className="max-h-[340px] space-y-1.5 overflow-y-auto pr-0.5">
                    {weeklyIntegratedSchedule.days.map((day) => {
                      const visibleEvents =
                        weeklyScheduleFilter === 'all'
                          ? day.events
                          : day.events.filter((ev) => ev.eventType === weeklyScheduleFilter);
                      return (
                        <div
                          key={day.ymd}
                          className={`rounded-md border px-2.5 py-1.5 ${
                            day.isToday
                              ? 'border-emerald-300 bg-white shadow-[0_1px_2px_rgba(0,0,0,0.03)]'
                              : 'border-[#E2E8F0] bg-white/90'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2">
                            <div className="flex items-center gap-1.5">
                              <span
                                className={`font-mono text-[11px] font-bold tabular-nums ${
                                  day.isToday
                                    ? 'text-emerald-700'
                                    : day.isWeekend
                                    ? 'text-rose-700'
                                    : 'text-[#0F172A]'
                                }`}
                              >
                                {day.mmdd} ({uiLang === 'jp' ? day.weekdayJa : day.weekdayVi})
                              </span>
                              {day.isToday && (
                                <span className="rounded bg-emerald-100 px-1 py-0.2 text-[9px] font-bold text-emerald-800">
                                  {uiLang === 'jp' ? '今日' : 'Hôm nay'}
                                </span>
                              )}
                            </div>
                            {visibleEvents.length === 0 ? (
                              <span className="text-[10px] text-[#94A3B8]">
                                {uiLang === 'jp' ? '予定なし' : 'Trống'}
                              </span>
                            ) : (
                              <span className="font-mono text-[10px] font-semibold text-[#475569] tabular-nums">
                                {visibleEvents.length}
                              </span>
                            )}
                          </div>

                          {visibleEvents.length > 0 && (
                            <div className="mt-1.5 space-y-1">
                              {visibleEvents.map((ev) => {
                                const toneClasses =
                                  ev.eventType === 'deadline'
                                    ? 'border-rose-200 bg-rose-50/80 text-rose-900 hover:bg-rose-100'
                                    : ev.eventType === 'periodic_mendan'
                                    ? 'border-emerald-200 bg-emerald-50/80 text-emerald-900 hover:bg-emerald-100'
                                    : 'border-sky-200 bg-sky-50/80 text-sky-900 hover:bg-sky-100';
                                const dotIcon =
                                  ev.eventType === 'deadline'
                                    ? '🔴'
                                    : ev.eventType === 'periodic_mendan'
                                    ? '🟢'
                                    : '🔵';
                                return (
                                  <button
                                    key={ev.id}
                                    type="button"
                                    onClick={() => {
                                      if (ev.candidateId) {
                                        setDrawerCandidateId(ev.candidateId);
                                      } else {
                                        setActiveTab(ev.targetTab);
                                      }
                                    }}
                                    className={`flex w-full items-start gap-1.5 rounded border px-2 py-1 text-left transition-colors cursor-pointer ${toneClasses}`}
                                  >
                                    <span className="text-[10px] leading-tight">{dotIcon}</span>
                                    <div className="min-w-0 flex-1">
                                      <div className="truncate text-[11px] font-semibold leading-tight">
                                        {ev.timeLabel ? (
                                          <span className="mr-1 font-mono text-[10px]">
                                            {ev.timeLabel}
                                          </span>
                                        ) : null}
                                        {ev.title}
                                      </div>
                                      <div className="truncate text-[10px] opacity-80">
                                        {ev.subtitle}
                                      </div>
                                    </div>
                                  </button>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              ) : upcomingMendanAlerts.length > 0 ? (
                upcomingMendanAlerts.slice(0, 3).map(({ person, mendan }) => {
                  const isSchool = Boolean(person._isSchool || person.channel === 'school');
                  const hasSyncedCal = Boolean(person.googleCalendarEventId);
                  return (
                    <div
                      key={`mendan_${person.id}`}
                      className="rounded-lg border border-emerald-200 bg-white p-3.5 shadow-[0_1px_2px_rgba(0,0,0,0.03)]"
                    >
                      <div className="mb-1.5 flex items-center justify-between gap-2">
                        <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-emerald-700">
                          {t.nextPvMendan}
                        </span>
                        {hasSyncedCal && (
                          <span className="rounded bg-emerald-50 border border-emerald-200 px-1.5 py-0.5 font-mono text-[9px] font-bold text-emerald-700">
                            {t.calendarOk}
                          </span>
                        )}
                      </div>
                      <div className="flex items-center gap-2 text-xs font-semibold text-[#0F172A]">
                        <span className="inline-block h-2 w-2 rounded-full bg-[#16A34A]" />
                        <span className="truncate">{getCandidateDisplayName(person, uiLang)}</span>
                      </div>
                      <div className="mt-1 font-mono text-[11px] text-[#64748B] tabular-nums">
                        {person.interviewDate || mendan.dateLabel || person.progressStatus}
                      </div>
                      <div className="mt-3 flex flex-wrap gap-1.5">
                        <button
                          type="button"
                          onClick={() =>
                            setReplyModal({ person, scenario: 'remind_interview' })
                          }
                          className="flex-1 rounded bg-[#16A34A] px-2.5 py-1.5 text-[11px] font-semibold text-white hover:bg-[#15803D] whitespace-nowrap cursor-pointer"
                        >
                          {t.remindScheduleBtn}
                        </button>
                        <button
                          type="button"
                          onClick={() => handleMarkContactedToday(person, isSchool)}
                          className="flex-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1.5 text-[11px] font-semibold text-[#475569] hover:border-[#CBD5E1] hover:text-[#0F172A] whitespace-nowrap cursor-pointer"
                        >
                          {t.contactedShort}
                        </button>
                      </div>

                      <div className="mt-2 flex items-center gap-1.5 border-t border-dashed border-[#E2E8F0] pt-2">
                        <button
                          type="button"
                          disabled={syncingCalendarId === person.id}
                          onClick={() => requestSyncCandidateCalendar(person)}
                          className={`inline-flex flex-1 items-center justify-center gap-1 rounded border px-2 py-1 text-[10px] font-semibold transition-colors whitespace-nowrap cursor-pointer disabled:opacity-50 ${
                            hasSyncedCal
                              ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                              : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#0F172A] hover:border-emerald-300'
                          }`}
                        >
                          <Calendar className="h-3 w-3" aria-hidden="true" />
                          {syncingCalendarId === person.id
                            ? t.syncingCalendarBtn
                            : hasSyncedCal
                            ? t.updateCalendarBtn
                            : t.syncCalendarBtn}
                        </button>
                        {hasSyncedCal &&
                          isValidGoogleCalendarUrl(person.googleCalendarEventLink) && (
                            <a
                              href={person.googleCalendarEventLink}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-1 text-[10px] font-semibold text-[#64748B] hover:border-emerald-300 hover:text-emerald-700 whitespace-nowrap"
                              title={t.openCalendarBtn}
                            >
                              <ExternalLink className="h-3 w-3" aria-hidden="true" />
                              {t.openShort}
                            </a>
                          )}
                      </div>
                    </div>
                  );
                })
              ) : (
                <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
                  <div className="font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                    {t.nextPvMendan}
                  </div>
                  <p className="mt-1.5 text-xs text-[#64748B]">{t.noUpcomingMendan}</p>
                </div>
              )}
            </div>

            {/* Alert Card 2: Critical Follow-Up */}
            {urgentFollowUpList.length > 0 && (
              <div className="mb-4 rounded-lg border border-rose-200 bg-rose-50/70 p-3.5">
                <div className="mb-2 font-mono text-[10px] font-semibold uppercase tracking-wider text-rose-700">
                  {t.criticalFollowup} ({urgentFollowUpList.length})
                </div>
                <div className="space-y-2 text-xs">
                  {urgentFollowUpList.slice(0, 4).map(({ person, reason }) => (
                    <div
                      key={`urg_${person.id}`}
                      className="flex items-center justify-between gap-2"
                    >
                      <button
                        type="button"
                        onClick={() =>
                          setReplyModal({ person, scenario: 'followup_silent' })
                        }
                        className="truncate text-left font-medium text-[#0F172A] hover:text-rose-700 cursor-pointer"
                      >
                        <strong>{getCandidateDisplayName(person, uiLang)}</strong>{' '}
                        <span className="text-[#64748B]">({reason})</span>
                      </button>
                    </div>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setActiveTab('all');
                    setCareFilter((prev) => (prev === 'urgent' ? 'all' : 'urgent'));
                  }}
                  className="mt-3 text-[11px] font-semibold text-rose-700 underline cursor-pointer"
                >
                  {careFilter === 'urgent'
                    ? t.clearFilterArrow
                    : t.showAllUrgentArrow(urgentFollowUpList.length)}
                </button>
              </div>
            )}

            {/* Daily Focus Checklist (4 Collapsible Accordion Groups) */}
            <div className="mb-4 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3.5">
              <div className="mb-2.5 flex items-center justify-between gap-2">
                <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-emerald-700">
                  {t.dailyFocusTitle}
                </span>
                <span className="font-mono text-[10px] text-[#64748B] tabular-nums">
                  {dailyFocusItems.filter((i) => dailyFocusCompleted[i.id]).length}/
                  {dailyFocusItems.length}
                </span>
              </div>
              {dailyFocusItems.length === 0 ? (
                <p className="text-xs text-[#64748B]">{t.dailyFocusEmpty}</p>
              ) : (
                <div className="max-h-[420px] space-y-2 overflow-y-auto pr-1">
                  {dailyFocusGroups.map((group) => {
                    const isOpen = dailyFocusOpenGroups[group.id];
                    const doneCount = group.items.filter((i) => dailyFocusCompleted[i.id]).length;
                    return (
                      <div
                        key={group.id}
                        className="overflow-hidden rounded-md border border-[#E2E8F0] bg-white"
                      >
                        <button
                          type="button"
                          onClick={() =>
                            setDailyFocusOpenGroups((prev) => ({
                              ...prev,
                              [group.id]: !prev[group.id],
                            }))
                          }
                          className={`flex w-full items-center justify-between gap-2 border-b px-2.5 py-2 text-left text-[11px] font-bold transition-colors cursor-pointer ${
                            isOpen ? group.headerClass : 'border-transparent bg-white text-[#334155] hover:bg-[#F8FAFC]'
                          }`}
                        >
                          <span className="flex min-w-0 items-center gap-1.5">
                            {isOpen ? (
                              <ChevronDown className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                            ) : (
                              <ChevronRight className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                            )}
                            <span className="leading-snug">{group.label}</span>
                          </span>
                          <span
                            className={`shrink-0 rounded-full px-1.5 py-0.5 font-mono text-[10px] font-bold tabular-nums ${
                              group.items.length === 0
                                ? 'bg-slate-100 text-slate-400'
                                : group.badgeClass
                            }`}
                          >
                            {doneCount}/{group.items.length}
                          </span>
                        </button>

                        {isOpen && (
                          <div className="space-y-1.5 p-2">
                            {group.items.length === 0 ? (
                              <div className="py-1 text-center text-[11px] text-[#94A3B8]">
                                {uiLang === 'jp' ? '該当タスクなし' : 'Không có việc cần xử lý'}
                              </div>
                            ) : (
                              group.items.map((item) => {
                                const checked = Boolean(dailyFocusCompleted[item.id]);
                                return (
                                  <div
                                    key={item.id}
                                    className={`flex flex-wrap items-start gap-2 rounded border px-2.5 py-2 text-xs transition-colors ${
                                      checked
                                        ? 'border-[#E2E8F0] bg-white/60 opacity-60'
                                        : item.urgency === 'critical'
                                        ? 'border-rose-200 bg-rose-50/70'
                                        : 'border-[#E2E8F0] bg-white'
                                    }`}
                                  >
                                    <button
                                      type="button"
                                      onClick={() => toggleDailyFocusItem(item.id)}
                                      aria-label={item.title}
                                      className="mt-0.5 shrink-0 text-[#16A34A] cursor-pointer"
                                    >
                                      {checked ? (
                                        <CheckSquare className="h-4 w-4" aria-hidden="true" />
                                      ) : (
                                        <Square className="h-4 w-4 text-[#94A3B8]" aria-hidden="true" />
                                      )}
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setActiveTab(item.targetTab);
                                        if (item.category === 'visa_submission') {
                                          setProposedStageFilter('naitei');
                                        } else if (
                                          item.category === 'eigyo_proposal_followup' ||
                                          item.category === 'stale_proposed'
                                        ) {
                                          setProposedStageFilter('in_progress');
                                        }
                                        if (
                                          item.entityId &&
                                          item.category !== 'resignation' &&
                                          item.category !== 'resignation_unconfirmed' &&
                                          item.category !== 'resignation_exit_docs' &&
                                          item.category !== 'contract_change' &&
                                          item.category !== 'contract_change_unconfirmed' &&
                                          item.category !== 'self_support_3_3' &&
                                          item.category !== 'weekly_mendan'
                                        ) {
                                          setDrawerCandidateId(item.entityId);
                                        }
                                      }}
                                      className="min-w-0 flex-1 text-left cursor-pointer"
                                    >
                                      <div
                                        className={`font-semibold leading-snug ${
                                          checked
                                            ? 'line-through text-[#94A3B8]'
                                            : 'text-[#0F172A] hover:text-emerald-700'
                                        }`}
                                      >
                                        {item.title}
                                      </div>
                                      <div className="truncate text-[10px] text-[#64748B]">
                                        {item.subtitle}
                                      </div>
                                    </button>
                                    {(item.category === 'eigyo_proposal_followup' ||
                                      item.category === 'stale_proposed') &&
                                      item.entityId && (() => {
                                        const targetPerson = allPeopleCombined.find(
                                          (p) => p.id === item.entityId
                                        );
                                        if (!targetPerson) return null;
                                        return (
                                          <button
                                            type="button"
                                            onClick={(e) => {
                                              e.stopPropagation();
                                              openEigyoFollowUpModal(targetPerson);
                                            }}
                                            title={
                                              uiLang === 'jp'
                                                ? '営業確認メッセージ作成 / Hỏi tiến độ Eigyo'
                                                : 'Mở khung soạn tin hỏi tiến độ Eigyo'
                                            }
                                            className="shrink-0 rounded border border-sky-300 bg-sky-50 px-2 py-1 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                                          >
                                            {uiLang === 'jp'
                                              ? '📋 営業確認'
                                              : '📋 Hỏi tiến độ Eigyo'}
                                          </button>
                                        );
                                      })()}
                                    {item.category === 'resignation_exit_docs' && item.entityId && (
                                      <button
                                        type="button"
                                        onClick={(e) => {
                                          e.stopPropagation();
                                          handleCompleteAllResignationExitDocs(item.entityId!);
                                        }}
                                        title={
                                          uiLang === 'jp'
                                            ? '1クリックで退職後4書類をすべて回収済みにする'
                                            : '1-click đánh dấu đã thu đủ 4 giấy tờ sau nghỉ việc'
                                        }
                                        className="shrink-0 rounded border border-emerald-400 bg-emerald-50 px-2 py-1 text-[10px] font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                                      >
                                        ✅ 4書類完了
                                      </button>
                                    )}
                                  </div>
                                );
                              })
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Resignation Paperwork Deadline Alerts (<= 7 days / <= 3 days) */}
            {resignationAlerts.length > 0 && (
              <div className="mb-4 space-y-2.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-amber-800">
                    {t.tabs.resignation} ({resignationAlerts.length})
                  </span>
                  <button
                    type="button"
                    onClick={() => setActiveTab('resignation')}
                    className="text-[10px] font-semibold text-sky-700 hover:underline cursor-pointer"
                  >
                    {uiLang === 'jp' ? 'すべて表示 →' : 'Xem tất cả →'}
                  </button>
                </div>
                {resignationAlerts.slice(0, 3).map(({ record, assessment }) => {
                  const isCrit =
                    assessment.urgency === 'overdue' || assessment.urgency === 'urgent3';
                  return (
                    <div
                      key={`resig_alert_${record.id}`}
                      className={`rounded-lg border p-3 text-xs ${
                        isCrit
                          ? 'border-rose-200 bg-rose-50/60'
                          : 'border-amber-200 bg-amber-50/60'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-semibold text-[#0F172A] truncate">
                          {getResignationDisplayName(record, uiLang)}
                        </span>
                        <span
                          className={`rounded px-1.5 py-0.5 font-mono text-[9px] font-bold ${
                            isCrit
                              ? 'bg-rose-100 text-rose-700'
                              : 'bg-amber-100 text-amber-800'
                          }`}
                        >
                          {assessment.label}
                        </span>
                      </div>
                      <div className="mt-1 text-[11px] text-[#64748B] truncate">
                        {getResignationCompanyLabel(record.previousCompany, uiLang)}
                      </div>
                      <div className="mt-2.5 flex flex-wrap gap-1.5">
                        <button
                          type="button"
                          onClick={() => setResignationReminderModal(record)}
                          className="flex-1 rounded border border-amber-300 bg-amber-50 px-2 py-1 text-[10px] font-semibold text-amber-800 hover:bg-amber-100 whitespace-nowrap cursor-pointer"
                        >
                          {uiLang === 'jp' ? 'リマインド文' : 'Tạo tin nhắn nhắc'}
                        </button>
                        <button
                          type="button"
                          onClick={() => void handleSyncResignationCalendarSingle(record)}
                          className="rounded border border-emerald-200 bg-emerald-50 px-2 py-1 text-[10px] font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                          title={t.syncCalendarBtn}
                        >
                          <Calendar className="h-3 w-3" aria-hidden="true" />
                        </button>
                        <button
                          type="button"
                          onClick={() => handleConvertResignationToCandidate(record)}
                          className="rounded border border-sky-200 bg-sky-50 px-2 py-1 text-[10px] font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                          title={
                            uiLang === 'jp'
                              ? '求職者一覧へ転記'
                              : 'Chuyển sang Ứng viên tìm việc mới'
                          }
                        >
                          <UserPlus className="h-3 w-3" aria-hidden="true" />
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}

            {/* Contract Change Paperwork Deadline Alerts (3-1-1 / 1-6) */}
            {contractChangeAlerts.length > 0 && (
              <div className="mb-4 space-y-2.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-mono text-[10px] font-semibold uppercase tracking-wider text-indigo-800">
                    {t.tabs.contractChange} ({contractChangeAlerts.length})
                  </span>
                  <button
                    type="button"
                    onClick={() => setActiveTab('contract_change')}
                    className="text-[10px] font-semibold text-sky-700 hover:underline cursor-pointer"
                  >
                    {uiLang === 'jp' ? 'すべて表示 →' : 'Xem tất cả →'}
                  </button>
                </div>
                {contractChangeAlerts.slice(0, 3).map(({ record, assessment }) => {
                  const isCrit =
                    assessment.urgency === 'overdue' || assessment.urgency === 'urgent3';
                  return (
                    <div
                      key={`cc_alert_${record.id}`}
                      className={`rounded-lg border p-3 text-xs ${
                        isCrit
                          ? 'border-rose-200 bg-rose-50/60'
                          : 'border-indigo-200 bg-indigo-50/60'
                      }`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-semibold text-[#0F172A] truncate">
                          {record.fullName || record.fbName || '-'}
                        </span>
                        <span
                          className={`rounded px-1.5 py-0.5 font-mono text-[9px] font-bold ${
                            isCrit
                              ? 'bg-rose-100 text-rose-700'
                              : 'bg-indigo-100 text-indigo-800'
                          }`}
                        >
                          {assessment.label}
                        </span>
                      </div>
                      <div className="mt-1 text-[11px] text-[#64748B] truncate">
                        {record.companyName || '-'} ·{' '}
                        {getContractChangeProcedureLabel(record.procedureType, uiLang)}
                      </div>
                      <div className="mt-2 flex items-center gap-1.5">
                        <button
                          type="button"
                          onClick={() => setActiveTab('contract_change')}
                          className="flex-1 rounded border border-indigo-300 bg-white px-2 py-1 text-[10px] font-semibold text-indigo-800 hover:bg-indigo-50 cursor-pointer"
                        >
                          {t.viewAndHandleNow}
                        </button>
                        <button
                          type="button"
                          onClick={() => void handleSyncContractChangeCalendarSingle(record)}
                          className="rounded border border-emerald-200 bg-emerald-50 px-2 py-1 text-[10px] font-semibold text-emerald-700 hover:bg-emerald-100 cursor-pointer"
                          title={t.syncCalendarBtn}
                        >
                          <Calendar className="h-3 w-3" aria-hidden="true" />
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}

            {/* Alert Card 3: Incomplete Profiles */}
            {incompleteProfileAlerts.length > 0 && (
              <div className="space-y-3">
                {incompleteProfileAlerts.slice(0, 2).map(({ person, missing }) => (
                  <div
                    key={`inc_${person.id}`}
                    className="rounded-lg border border-dashed border-amber-300 bg-amber-50/50 p-3.5"
                  >
                    <div className="mb-1.5 font-mono text-[10px] font-semibold uppercase tracking-wider text-amber-800">
                      {uiLang === 'jp' ? '情報不足プロフィール' : 'Hồ sơ thiếu thông tin'}
                    </div>
                    <div className="text-xs font-semibold text-[#0F172A]">
                      {getCandidateDisplayName(person, uiLang)}
                    </div>
                    <div className="mt-1 font-mono text-[10px] text-[#64748B]">
                      {uiLang === 'jp' ? '不足: ' : 'Thiếu: '}
                      {missing.map((m) => (uiLang === 'jp' ? m.ja : m.vi)).join(', ')}
                    </div>
                    <button
                      type="button"
                      onClick={() => setReplyModal({ person, scenario: 'missing_info_request' })}
                      className="mt-3 w-full rounded border border-amber-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-amber-800 hover:bg-amber-100 cursor-pointer"
                    >
                      {t.cardLabels.askMissingBtn}
                    </button>
                  </div>
                ))}
              </div>
            )}
          </aside>
        </div>
      )}

      {/* MODAL 1: EDIT / CREATE CANDIDATE */}
      {editingPerson && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div
            className="max-h-[90vh] w-full max-w-3xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl"
            onPaste={(e) => {
              const img = extractFirstImageFromClipboard(e.clipboardData);
              if (img) {
                e.preventDefault();
                void handleExtractCandidateScreenshot(img, 'edit');
              }
            }}
          >
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <h3 className="text-base font-bold text-[#0F172A]">
                {editingPerson.isNew
                  ? uiLang === 'jp'
                    ? '＋ 新規相談者登録'
                    : '+ Thêm ứng viên mới'
                  : `${uiLang === 'jp' ? 'プロフィール編集' : 'Chỉnh sửa hồ sơ'}：${getCandidateDisplayName(
                      editingPerson.data,
                      uiLang
                    )}`}
              </h3>
              <button
                type="button"
                onClick={() => setEditingPerson(null)}
                className="rounded-lg bg-slate-100 px-3 py-1 font-semibold text-slate-700 hover:bg-slate-200 cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            {editingPerson.isNew &&
              (() => {
                const dup = findDuplicateCandidate(allPeopleCombined, {
                  id: editingPerson.data.id,
                  name: editingPerson.data.name,
                  fbName: editingPerson.data.fbName,
                  fbProfileUrl: editingPerson.data.fbProfileUrl,
                  phone: editingPerson.data.phone,
                });
                if (!dup) return null;
                const dupName = getCandidateDisplayName(dup, uiLang);
                const matchedBy =
                  editingPerson.data.fbProfileUrl && dup.fbProfileUrl
                    ? 'FB URL'
                    : editingPerson.data.phone && dup.phone
                      ? uiLang === 'jp'
                        ? '電話番号'
                        : 'SĐT'
                      : uiLang === 'jp'
                        ? '氏名 / FB名'
                        : 'Tên / Tên FB';
                return (
                  <div className="mb-3 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-[11px] text-amber-900">
                    <span className="font-semibold">
                      {uiLang === 'jp'
                        ? `⚠️ 重複候補を検出しました（一致項目: ${matchedBy}）:「${dupName}」(${dup.progressStatus || '新規相談'})`
                        : `⚠️ Phát hiện hồ sơ có thể bị trùng (khớp ${matchedBy}): "${dupName}" (${dup.progressStatus || '新規相談'})`}
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        setEditingPerson(null);
                        setDrawerCandidateId(dup.id);
                      }}
                      className="rounded border border-amber-400 bg-white px-2.5 py-0.5 font-semibold text-amber-900 hover:bg-amber-100 cursor-pointer"
                    >
                      {uiLang === 'jp' ? '既存プロフィールを開く' : 'Mở hồ sơ sẵn có'}
                    </button>
                  </div>
                );
              })()}

            <div className="mb-4 rounded-lg border border-sky-200 bg-sky-50/70 p-3">
              <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
                <span className="font-bold text-sky-950">
                  {uiLang === 'jp'
                    ? 'チャット・メモ貼り付け または スクリーンショット（Ctrl+V）で自動解析'
                    : 'Dán đoạn chat / ghi chú dài hoặc Ctrl+V ảnh chụp Messenger / Thẻ ngoại kiều'}
                </span>
                <div className="flex flex-wrap items-center gap-1.5">
                  <label className="inline-flex cursor-pointer items-center gap-1 rounded-md border border-emerald-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-50">
                    <FileText className="h-3.5 w-3.5" aria-hidden="true" />
                    {uiLang === 'jp' ? 'Excel/Word/CSV読込' : 'Đọc Excel/Word/CSV'}
                    <input
                      type="file"
                      accept=".xlsx,.xls,.docx,.csv,.txt"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        e.target.value = '';
                        if (f) void handleExtractCandidateDocumentFile(f, 'edit');
                      }}
                    />
                  </label>
                  <label className="inline-flex cursor-pointer items-center gap-1 rounded-md border border-indigo-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-indigo-800 hover:bg-indigo-50">
                    <CreditCard className="h-3.5 w-3.5" aria-hidden="true" />
                    {isReadingResidenceCard
                      ? uiLang === 'jp'
                        ? '読取中...'
                        : 'Đang đọc thẻ...'
                      : '🪪 在留カード・指定書から自動入力'}
                    <input
                      type="file"
                      multiple
                      accept="image/*,.pdf"
                      disabled={isReadingResidenceCard}
                      className="hidden"
                      onChange={(e) => {
                        const files = Array.from(e.target.files || []);
                        e.target.value = '';
                        if (files.length > 0) void handleResidenceCardFillCandidateEdit(files);
                      }}
                    />
                  </label>
                  <label className="inline-flex cursor-pointer items-center gap-1 rounded-md border border-sky-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-sky-800 hover:bg-sky-50">
                    <ImageIcon className="h-3.5 w-3.5" aria-hidden="true" />
                    {uiLang === 'jp' ? '画像をアップロード' : 'Tải ảnh chụp'}
                    <input
                      type="file"
                      accept="image/*"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        e.target.value = '';
                        if (f) void handleExtractCandidateScreenshot(f, 'edit');
                      }}
                    />
                  </label>
                  <button
                    type="button"
                    onClick={() => handleApplyQuickReplyToEditingPerson(editChatSnippet)}
                    className="inline-flex items-center gap-1 rounded-md border border-indigo-300 bg-indigo-50 px-2.5 py-1 text-[11px] font-semibold text-indigo-800 hover:bg-indigo-100 cursor-pointer"
                    title={
                      uiLang === 'jp'
                        ? '本名英字大文字・生年月日・電話・エリア・入社時期を即時反映（0ms）'
                        : 'Điền nhanh Họ tên IN HOA không dấu, Ngày sinh, SĐT, Khu vực, Thời điểm vào làm (0ms)'
                    }
                  >
                    ⚡ {uiLang === 'jp' ? '返信テキスト自動入力' : 'Điền nhanh phản hồi'}
                  </button>
                  <button
                    type="button"
                    disabled={isExtractingCandidateAi}
                    onClick={() => void handleApplyChatToEditingPerson()}
                    className="inline-flex items-center gap-1 rounded-md bg-sky-600 px-3 py-1 text-[11px] font-semibold text-white hover:bg-sky-700 disabled:opacity-60 cursor-pointer"
                  >
                    <Sparkles className="h-3 w-3" aria-hidden="true" />
                    {isExtractingCandidateAi
                      ? uiLang === 'jp'
                        ? '解析中...'
                        : 'Đang bóc tách...'
                      : uiLang === 'jp'
                      ? 'AI自動抽出（原文保持）'
                      : 'AI bóc tách nguyên văn'}
                  </button>
                </div>
              </div>
              {currentImageBase64 && (
                <div className="mb-2 flex items-center gap-3 rounded-lg border border-sky-200 bg-white p-2">
                  <img
                    src={currentImageBase64.dataUrl}
                    alt={currentImageBase64.fileName || (uiLang === 'jp' ? 'スクリーンショット' : 'Ảnh chụp màn hình')}
                    className="h-20 w-28 shrink-0 rounded border border-slate-200 object-cover"
                  />
                  <div className="min-w-0 flex-1">
                    <div className="truncate font-semibold text-slate-800">
                      📷 {currentImageBase64.fileName || (uiLang === 'jp' ? 'クリップボード画像' : 'Ảnh chụp từ Clipboard')}
                    </div>
                    <div className="mt-0.5 text-[11px] text-slate-500">
                      {uiLang === 'jp'
                        ? `最適化済み（${Math.max(1, Math.round((currentImageBase64.base64Data.length * 0.75) / 1024))} KB）• 必要に応じて「AI自動抽出」で再解析できます`
                        : `Đã tối ưu kích thước (${Math.max(1, Math.round((currentImageBase64.base64Data.length * 0.75) / 1024))} KB) • Bấm "AI bóc tách nguyên văn" để phân tích lại nếu cần`}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => {
                      setCurrentImageBase64(null);
                      setCandidateExtractBanner(null);
                    }}
                    className="inline-flex shrink-0 items-center gap-1 rounded border border-slate-200 bg-slate-50 px-2 py-1 text-[11px] font-semibold text-slate-600 hover:bg-slate-100 cursor-pointer"
                    title={uiLang === 'jp' ? '画像を削除' : 'Xóa ảnh đính kèm'}
                  >
                    <X className="h-3 w-3" aria-hidden="true" />
                    {uiLang === 'jp' ? '画像削除' : 'Xóa ảnh'}
                  </button>
                </div>
              )}
              <textarea
                rows={3}
                value={editChatSnippet}
                onChange={(e) => setEditChatSnippet(e.target.value)}
                placeholder={
                  uiLang === 'jp'
                    ? 'Messengerの会話内容、給与・条件交渉メモを貼り付けるか、Ctrl+Vでスクリーンショットを貼り付けてください...'
                    : 'Dán đoạn chat Messenger, ghi chú đàm phán lương/điều kiện hoặc nhấn Ctrl+V ảnh chụp màn hình vào đây...'
                }
                className="w-full rounded-lg border border-sky-200 bg-white p-2 text-xs"
              />
              {candidateExtractBanner && (
                <div
                  className={`mt-1.5 rounded border px-2.5 py-1.5 text-[11px] font-semibold ${
                    candidateExtractBanner.type === 'success'
                      ? 'border-emerald-300 bg-emerald-50 text-emerald-800'
                      : candidateExtractBanner.type === 'warning'
                      ? 'border-amber-300 bg-amber-50 text-amber-900'
                      : 'border-sky-300 bg-white text-sky-900'
                  }`}
                >
                  {candidateExtractBanner.text}
                </div>
              )}
              {!editingPerson.data.name && editingPerson.data.fbName && (
                <div className="mt-1.5 rounded border border-amber-200 bg-amber-50 px-2.5 py-1 text-[11px] font-medium text-amber-900">
                  {uiLang === 'jp'
                    ? `⚠️ 会話からはFacebook名（${editingPerson.data.fbName}）のみ取得され、本名が未確認です。そのまま保存するか、下欄に本名を入力できます。`
                    : `⚠️ Đoạn chat mới ghi nhận Tên Facebook (${editingPerson.data.fbName}), chưa thấy họ tên khai sinh. Có thể bấm Lưu để dùng tạm tên FB hoặc nhập họ tên thật bên dưới.`}
                </div>
              )}
            </div>

            <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
              <div>
                <label className="mb-1 block font-semibold">
                  {t.kintoneLabel}
                </label>
                <input
                  type="text"
                  placeholder="ENT-001119"
                  value={editingPerson.data.kintoneId || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, kintoneId: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5 font-mono"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '氏名（本名）' : 'Họ tên khai sinh'}
                </label>
                <input
                  type="text"
                  placeholder={uiLang === 'jp' ? 'FB名のみの場合は空欄可' : 'Để trống nếu mới có tên FB'}
                  value={editingPerson.data.name || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, name: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? 'FBアカウント名' : 'Tên nick Facebook'}
                </label>
                <input
                  type="text"
                  value={editingPerson.data.fbName || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, fbName: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div className="sm:col-span-3">
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? 'Facebook / Messenger リンク' : 'Link Facebook / Messenger'}
                </label>
                <input
                  type="url"
                  placeholder="https://m.me/... / https://facebook.com/..."
                  value={editingPerson.data.fbProfileUrl || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, fbProfileUrl: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div className="sm:col-span-3 grid grid-cols-1 gap-3 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 sm:grid-cols-3">
                <div>
                  <label className="mb-1 block font-semibold">
                    {uiLang === 'jp' ? '連絡窓口区分' : 'Phân loại đầu mối liên hệ'}
                  </label>
                  <select
                    value={editingPerson.data.contactChannelType || 'self'}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: {
                          ...editingPerson.data,
                          contactChannelType: e.target.value as ContactChannelType,
                        },
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                  >
                    <option value="self">👤 本人</option>
                    <option value="friend_free">👥 友人・知人経由（紹介料なし）</option>
                    <option value="third_party_paid">🤝 外部紹介・第三者（紹介料あり）</option>
                  </select>
                </div>
                <div>
                  <label className="mb-1 block font-semibold">
                    {uiLang === 'jp' ? '窓口担当者 / 紹介者名' : 'Tên người liên hệ đại diện'}
                  </label>
                  <input
                    type="text"
                    placeholder={uiLang === 'jp' ? '例：友人グエンさん' : 'Tên bạn / người giới thiệu'}
                    value={editingPerson.data.proxyContactName || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: { ...editingPerson.data, proxyContactName: e.target.value },
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold">
                    {uiLang === 'jp' ? '紹介手数料メモ / 再開予定日' : 'Ghi chú phí GT / Ngày nhắc lại'}
                  </label>
                  <div className="flex gap-1.5">
                    <input
                      type="text"
                      placeholder={uiLang === 'jp' ? '手数料メモ' : 'Ghi chú phí'}
                      value={editingPerson.data.referralFeeNote || ''}
                      onChange={(e) =>
                        setEditingPerson({
                          ...editingPerson,
                          data: { ...editingPerson.data, referralFeeNote: e.target.value },
                        })
                      }
                      className="w-1/2 rounded-lg border border-slate-300 bg-white px-2 py-1.5"
                    />
                    <input
                      type="date"
                      value={editingPerson.data.resumeReminderDate || ''}
                      onChange={(e) =>
                        setEditingPerson({
                          ...editingPerson,
                          data: { ...editingPerson.data, resumeReminderDate: e.target.value },
                        })
                      }
                      className="w-1/2 rounded-lg border border-slate-300 bg-white px-2 py-1.5 font-mono"
                    />
                  </div>
                </div>
              </div>
              <div className="sm:col-span-3">
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '流入チャネル（CRMルート切替）' : 'Nguồn kênh CRM (Chuyển đổi mượt)'}
                </label>
                <div className="flex flex-wrap gap-2">
                  {(
                    [
                      { id: 'personal', label: t.tabs.personal },
                      { id: 'company', label: t.tabs.company },
                      { id: 'line', label: t.tabs.line },
                      { id: 'pt', label: t.tabs.ptChannel },
                      { id: 'other', label: t.tabs.other },
                      { id: 'school', label: t.tabs.school },
                    ] as Array<{ id: ChannelType; label: string }>
                  ).map((ch) => (
                    <button
                      key={ch.id}
                      type="button"
                      onClick={() =>
                        setEditingPerson({
                          ...editingPerson,
                          isSchool: ch.id === 'school',
                          data: { ...editingPerson.data, channel: ch.id },
                        })
                      }
                      className={`rounded-lg border px-3 py-1.5 text-[11px] font-semibold transition-colors cursor-pointer ${
                        (editingPerson.data.channel || 'personal') === ch.id
                          ? 'border-indigo-500 bg-indigo-50 text-indigo-900'
                          : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      {ch.label}
                    </button>
                  ))}
                </div>
                {(editingPerson.data.channel || 'personal') === 'pt' && (
                  <div className="mt-2.5 rounded-lg border border-purple-200 bg-purple-50/70 p-2.5">
                    <label className="mb-1 block text-[11px] font-semibold text-purple-900">
                      🤝 {t.ptPartnerLabel}
                    </label>
                    <input
                      type="text"
                      list="pt-partner-suggestions"
                      placeholder={t.ptPartnerPlaceholder}
                      value={editingPerson.data.ptPartnerName || ''}
                      onChange={(e) =>
                        setEditingPerson({
                          ...editingPerson,
                          data: { ...editingPerson.data, ptPartnerName: e.target.value },
                        })
                      }
                      className="w-full rounded-lg border border-purple-300 bg-white px-2.5 py-1.5 text-xs"
                    />
                    <datalist id="pt-partner-suggestions">
                      {ptPartners.map((pt) => (
                        <option key={pt.id} value={pt.partnerName} />
                      ))}
                    </datalist>
                  </div>
                )}
                {((editingPerson.data.channel || 'personal') === 'school' ||
                  editingPerson.isSchool ||
                  Boolean(editingPerson.data.schoolName || editingPerson.data.graduationDate)) && (
                  <div className="mt-2.5 grid grid-cols-1 gap-2.5 rounded-lg border border-indigo-200 bg-indigo-50/70 p-2.5 sm:grid-cols-3">
                    <div className="sm:col-span-2">
                      <label className="mb-1 block text-[11px] font-semibold text-indigo-950">
                        🏫 {uiLang === 'jp' ? '日本語学校・専門学校名' : 'Tên trường tiếng Nhật / Senmon (学校名)'}
                      </label>
                      <div className="flex flex-col gap-1.5 sm:flex-row">
                        <select
                          aria-label={uiLang === 'jp' ? '学校名リストから選択' : 'Chọn từ danh sách trường'}
                          value={
                            allKnownSchoolSuggestions.includes(editingPerson.data.schoolName || '')
                              ? editingPerson.data.schoolName || ''
                              : ''
                          }
                          onChange={(e) => {
                            if (e.target.value) {
                              setEditingPerson({
                                ...editingPerson,
                                data: { ...editingPerson.data, schoolName: e.target.value },
                              });
                            }
                          }}
                          className="rounded-lg border border-indigo-300 bg-white px-2 py-1.5 text-xs sm:w-48"
                        >
                          <option value="">
                            {uiLang === 'jp' ? '-- 既存学校を選択 --' : '-- Chọn nhanh trường --'}
                          </option>
                          {allKnownSchoolSuggestions.map((sch) => (
                            <option key={sch} value={sch}>
                              {sch}
                            </option>
                          ))}
                        </select>
                        <input
                          type="text"
                          list="known-school-suggestions"
                          placeholder={
                            uiLang === 'jp'
                              ? '例: 東京ビジネス＆キャリア専門学校'
                              : 'VD: 東京ビジネス＆キャリア専門学校...'
                          }
                          value={editingPerson.data.schoolName || ''}
                          onChange={(e) =>
                            setEditingPerson({
                              ...editingPerson,
                              data: { ...editingPerson.data, schoolName: e.target.value },
                            })
                          }
                          className="flex-1 rounded-lg border border-indigo-300 bg-white px-2.5 py-1.5 text-xs"
                        />
                      </div>
                    </div>
                    <div>
                      <label className="mb-1 block text-[11px] font-semibold text-indigo-950">
                        🎓 {uiLang === 'jp' ? '卒業予定 (例: 2027-03)' : 'Dự kiến tốt nghiệp (卒業予定)'}
                      </label>
                      <input
                        type="text"
                        placeholder="2027-03"
                        value={editingPerson.data.graduationDate || ''}
                        onChange={(e) =>
                          setEditingPerson({
                            ...editingPerson,
                            data: { ...editingPerson.data, graduationDate: e.target.value },
                          })
                        }
                        className="w-full rounded-lg border border-indigo-300 bg-white px-2.5 py-1.5 font-mono text-xs"
                      />
                    </div>
                  </div>
                )}
              </div>

              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '国籍' : 'Quốc tịch'}
                </label>
                {(() => {
                  const currentNat = String(editingPerson.data.nationality || '').trim();
                  const isStandardNat =
                    !currentNat ||
                    (CANDIDATE_NATIONALITIES as readonly string[]).includes(currentNat);
                  const selectVal = isStandardNat ? currentNat : 'その他';
                  return (
                    <div className="space-y-1.5">
                      <select
                        value={selectVal}
                        onChange={(e) => {
                          const val = e.target.value;
                          setEditingPerson({
                            ...editingPerson,
                            data: {
                              ...editingPerson.data,
                              nationality:
                                val === 'その他'
                                  ? isStandardNat
                                    ? 'その他'
                                    : currentNat
                                  : val,
                              nationalityManuallyEdited: true,
                            },
                          });
                        }}
                        className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                      >
                        <option value="">
                          {uiLang === 'jp' ? '-- 未設定 --' : '-- Chưa chọn --'}
                        </option>
                        {CANDIDATE_NATIONALITIES.map((nat) => (
                          <option key={nat} value={nat}>
                            {nat}
                          </option>
                        ))}
                      </select>
                      {selectVal === 'その他' && (
                        <input
                          type="text"
                          placeholder={
                            uiLang === 'jp'
                              ? '国名を入力 (例: バングラデシュ)'
                              : 'Nhập quốc tịch khác...'
                          }
                          value={currentNat === 'その他' ? '' : currentNat}
                          onChange={(e) =>
                            setEditingPerson({
                              ...editingPerson,
                              data: {
                                ...editingPerson.data,
                                nationality: e.target.value || 'その他',
                                nationalityManuallyEdited: true,
                              },
                            })
                          }
                          className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                        />
                      )}
                    </div>
                  );
                })()}
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '年齢 / 生年月日 / 性別' : 'Tuổi / Ngày sinh / Giới tính'}
                </label>
                <div className="flex gap-1.5">
                  <input
                    type="text"
                    placeholder={uiLang === 'jp' ? '年齢' : 'Tuổi'}
                    value={editingPerson.data.age || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: { ...editingPerson.data, age: e.target.value },
                      })
                    }
                    className="w-14 rounded-lg border border-slate-300 px-2 py-1.5"
                  />
                  <input
                    type="text"
                    placeholder="YYYY-MM-DD"
                    value={editingPerson.data.birthDate || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: { ...editingPerson.data, birthDate: e.target.value },
                      })
                    }
                    className="flex-1 rounded-lg border border-slate-300 px-2 py-1.5 font-mono"
                  />
                  <select
                    aria-label={uiLang === 'jp' ? '性別' : 'Giới tính'}
                    value={editingPerson.data.gender || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: { ...editingPerson.data, gender: e.target.value },
                      })
                    }
                    className="w-16 rounded-lg border border-slate-300 bg-white px-1.5 py-1.5"
                  >
                    <option value="">--</option>
                    <option value="男">男</option>
                    <option value="女">女</option>
                  </select>
                </div>
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '日本語レベル' : 'Trình độ tiếng Nhật'}
                </label>
                <select
                  value={editingPerson.data.jlpt || '要確認'}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, jlpt: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                >
                  {JLPT_LEVELS.map((lvl) => (
                    <option key={lvl} value={lvl}>
                      {lvl}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '希望分野' : 'Ngành nghề mong muốn'}
                </label>
                <input
                  type="text"
                  value={editingPerson.data.desiredIndustry || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, desiredIndustry: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '希望勤務エリア' : 'Khu vực mong muốn'}
                </label>
                <input
                  type="text"
                  value={editingPerson.data.desiredArea || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, desiredArea: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '進捗ステータス' : 'Trạng thái tiến độ'}
                </label>
                <select
                  value={editingPerson.data.progressStatus || '新規相談'}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, progressStatus: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 font-semibold"
                >
                  {PROGRESS_STATUSES.map((st) => (
                    <option key={st} value={st}>
                      {st}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '在留資格 / 在留期限' : 'Tư cách lưu trú / Hạn visa'}
                </label>
                <div className="flex gap-1.5">
                  <input
                    type="text"
                    placeholder={uiLang === 'jp' ? '在留資格' : 'Loại visa'}
                    value={editingPerson.data.visaStatus || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: { ...editingPerson.data, visaStatus: e.target.value },
                      })
                    }
                    className="w-1/2 rounded-lg border border-slate-300 px-2 py-1.5"
                  />
                  <input
                    type="text"
                    placeholder={uiLang === 'jp' ? '期限 YYYY-MM-DD' : 'Hạn YYYY-MM-DD'}
                    value={editingPerson.data.visaExpiry || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: { ...editingPerson.data, visaExpiry: e.target.value },
                      })
                    }
                    className="w-1/2 rounded-lg border border-slate-300 px-2 py-1.5 font-mono"
                  />
                </div>
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '在留カード番号 / 前職企業名' : 'Số thẻ ngoại kiều / Công ty cũ'}
                </label>
                <div className="flex gap-1.5">
                  <input
                    type="text"
                    maxLength={12}
                    placeholder="LJ13063303MA"
                    value={editingPerson.data.residenceCardNumber || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: {
                          ...editingPerson.data,
                          residenceCardNumber: e.target.value
                            .replace(/[^A-Za-z0-9]/g, '')
                            .toUpperCase()
                            .slice(0, 12),
                        },
                      })
                    }
                    className="w-1/2 rounded-lg border border-slate-300 px-2 py-1.5 font-mono uppercase"
                  />
                  <input
                    type="text"
                    placeholder={uiLang === 'jp' ? '前職企業名' : 'Công ty cũ'}
                    value={editingPerson.data.previousCompany || ''}
                    onChange={(e) =>
                      setEditingPerson({
                        ...editingPerson,
                        data: { ...editingPerson.data, previousCompany: e.target.value },
                      })
                    }
                    className="w-1/2 rounded-lg border border-slate-300 px-2 py-1.5"
                  />
                </div>
              </div>
              <div className="sm:col-span-3">
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '現住所（住居地）' : 'Địa chỉ hiện tại (住居地 trên Thẻ ngoại kiều)'}
                </label>
                <input
                  type="text"
                  placeholder="東京都新宿区..."
                  value={editingPerson.data.address || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, address: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '合格済み試験・資格' : 'Kỳ thi / Chứng chỉ đã đỗ'}
                </label>
                <input
                  type="text"
                  value={editingPerson.data.passedExam || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, passedExam: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '提案先企業' : 'Công ty đang đề xuất'}
                </label>
                <input
                  type="text"
                  value={editingPerson.data.proposedCompany || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, proposedCompany: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '提案した日 (📤 提案日)' : 'Ngày đã đề xuất (📤 提案日)'}
                </label>
                <input
                  type="date"
                  value={editingPerson.data.proposalDate || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, proposalDate: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5 font-mono"
                />
              </div>

              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '面談日時 (YYYY-MM-DD HH:mm)' : 'Lịch Mendan (YYYY-MM-DD HH:mm)'}
                </label>
                <input
                  type="text"
                  placeholder="2026-11-25 14:00"
                  value={editingPerson.data.mendanDate || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, mendanDate: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp'
                    ? '企業面接日時 (YYYY-MM-DD HH:mm)'
                    : 'Lịch phỏng vấn công ty (YYYY-MM-DD HH:mm)'}
                </label>
                <input
                  type="text"
                  placeholder="2026-11-28 15:00"
                  value={editingPerson.data.interviewDate || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, interviewDate: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '電話番号 / LINE' : 'Số điện thoại / LINE'}
                </label>
                <input
                  type="text"
                  value={editingPerson.data.phone || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, phone: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '入社可能時期' : 'Thời điểm nhận việc'}
                </label>
                <input
                  type="text"
                  value={editingPerson.data.startDate || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, startDate: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
            </div>

            <div className="mt-3 grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp'
                    ? '日本での職歴・経験・資格詳細'
                    : 'Kinh nghiệm & Bằng cấp chi tiết tại Nhật'}
                </label>
                <input
                  type="text"
                  placeholder={
                    uiLang === 'jp'
                      ? '例：有料老人ホーム介護職3年経験、特定技能介護試験合格...'
                      : 'VD: Đang là Kaigo năm cuối, 3 năm viện có phí...'
                  }
                  value={editingPerson.data.japanExperience || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, japanExperience: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '給与希望・交渉ライン' : 'Lương kỳ vọng / Mốc đàm phán'}
                </label>
                <input
                  type="text"
                  placeholder={
                    uiLang === 'jp'
                      ? '例：家賃3万円控除後 手取り16万円以上希望'
                      : 'VD: Kỳ vọng thực nhận ~16 man sau trừ nhà 3 man'
                  }
                  value={editingPerson.data.salaryExpectation || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, salaryExpectation: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
            </div>

            <div className="mt-3">
              <label className="mb-1 block font-semibold">
                {uiLang === 'jp'
                  ? '転職・在留資格変更の目的・希望条件'
                  : 'Nhu cầu & Mục tiêu chuyển đổi việc / visa'}
              </label>
              <input
                type="text"
                placeholder={
                  uiLang === 'jp'
                    ? '例：介護分野で特定技能への在留資格変更希望'
                    : 'VD: Tìm công ty mới phỏng vấn chuyển đổi visa Tokutei ngành Kaigo'
                }
                value={editingPerson.data.conversionGoal || ''}
                onChange={(e) =>
                  setEditingPerson({
                    ...editingPerson,
                    data: { ...editingPerson.data, conversionGoal: e.target.value },
                  })
                }
                className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
              />
            </div>

            <div className="mt-3 grid grid-cols-1 gap-3 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block font-semibold">
                  {t.naiteiModal.companyLabel}
                </label>
                <input
                  type="text"
                  placeholder={t.naiteiModal.companyPlaceholder}
                  value={editingPerson.data.naiteiCompany || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, naiteiCompany: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {t.naiteiModal.joinDateLabel}
                </label>
                <input
                  type="date"
                  value={editingPerson.data.expectedJoinDate || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, expectedJoinDate: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 tabular-nums"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp'
                    ? '内定応諾日 (KPI集計基準日)'
                    : 'Ngày nhận Naitei (Tính KPI tháng)'}
                </label>
                <input
                  type="date"
                  value={editingPerson.data.naiteiAcceptedDate || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, naiteiAcceptedDate: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 tabular-nums"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {t.naiteiModal.visaDeadlineLabel}
                </label>
                <input
                  type="date"
                  value={editingPerson.data.visaSubmissionDeadline || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: {
                        ...editingPerson.data,
                        visaSubmissionDeadline: e.target.value,
                      },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 tabular-nums"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {t.jitaiModal.reasonLabel}
                </label>
                <input
                  type="text"
                  placeholder={t.jitaiModal.placeholder}
                  value={editingPerson.data.declineReason || ''}
                  onChange={(e) =>
                    setEditingPerson({
                      ...editingPerson,
                      data: { ...editingPerson.data, declineReason: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                />
              </div>
            </div>

            <div className="mt-3">
              <label className="mb-1 block font-semibold">
                {uiLang === 'jp'
                  ? '相談・条件交渉ログ（原文のまま保持）'
                  : 'Nhật ký & Tình trạng trao đổi nguyên văn (Không cắt bớt)'}
              </label>
              <textarea
                rows={4}
                value={editingPerson.data.negotiationLog || ''}
                onChange={(e) =>
                  setEditingPerson({
                    ...editingPerson,
                    data: { ...editingPerson.data, negotiationLog: e.target.value },
                  })
                }
                placeholder={
                  uiLang === 'jp'
                    ? '給与や条件の交渉経緯、応募中の求人、本人の返信内容などをそのまま記録...'
                    : 'Lưu nguyên văn các mốc đàm phán lương/điều kiện, đơn đang hỏi, phản hồi của ứng viên...'
                }
                className="w-full rounded-lg border border-slate-300 p-2.5"
              />
            </div>

            <div className="mt-3">
              <label className="mb-1 block font-semibold">
                {uiLang === 'jp' ? '補足メモ（面談記録・対応履歴）' : 'Ghi chú bổ sung (Lịch sử tư vấn)'}
              </label>
              <textarea
                rows={3}
                value={editingPerson.data.memo || ''}
                onChange={(e) =>
                  setEditingPerson({
                    ...editingPerson,
                    data: { ...editingPerson.data, memo: e.target.value },
                  })
                }
                className="w-full rounded-lg border border-slate-300 p-2.5"
              />
            </div>

            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setEditingPerson(null)}
                className="rounded-lg border border-slate-300 px-4 py-2 font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                onClick={handleSaveEditingPerson}
                className="rounded-lg bg-[#16A34A] px-5 py-2 font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {t.save}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 2: FB CHAT AUTO-REGISTER / UPDATE */}
      {fbChatModalOpen && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div
            className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl"
            onPaste={(e) => {
              const img = extractFirstImageFromClipboard(e.clipboardData);
              if (img) {
                e.preventDefault();
                void handleExtractCandidateScreenshot(img, 'fbChat');
              }
            }}
          >
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <h3 className="text-base font-bold text-[#0F172A]">
                {uiLang === 'jp'
                  ? 'FBチャットから自動登録・既存相談者の状況更新'
                  : 'Đăng ký tự động từ chat FB / Cập nhật hồ sơ có sẵn'}
              </h3>
              <button
                type="button"
                onClick={() => setFbChatModalOpen(false)}
                className="rounded-lg bg-slate-100 px-3 py-1 font-semibold text-slate-700 hover:bg-slate-200 cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            <div className="mb-3 flex flex-wrap gap-2">
              <button
                type="button"
                onClick={() => setFbChatMode('new')}
                className={`rounded-lg px-3 py-2 font-semibold cursor-pointer ${
                  fbChatMode === 'new'
                    ? 'bg-[#16A34A] text-white'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                {uiLang === 'jp' ? '＋ 新規相談者として登録' : '+ Đăng ký ứng viên mới'}
              </button>
              <button
                type="button"
                onClick={() => setFbChatMode('update')}
                className={`rounded-lg px-3 py-2 font-semibold cursor-pointer ${
                  fbChatMode === 'update'
                    ? 'bg-sky-600 text-white'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                {uiLang === 'jp' ? '既存相談者の状況を更新' : 'Cập nhật ứng viên hiện có'}
              </button>
            </div>

            {fbChatMode === 'update' && (
              <div className="mb-3">
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '更新対象の相談者を選択' : 'Chọn ứng viên cần cập nhật'}
                </label>
                <select
                  value={fbChatTargetId}
                  onChange={(e) => {
                    const nextId = e.target.value;
                    setFbChatTargetId(nextId);
                    const found = allPeopleCombined.find((p) => p.id === nextId);
                    if (found) {
                      setFbChatChannel(
                        found._isSchool || found.channel === 'school'
                          ? 'school'
                          : found.channel === 'company'
                          ? 'company'
                          : found.channel === 'line'
                          ? 'line'
                          : found.channel === 'other'
                          ? 'other'
                          : 'personal'
                      );
                    }
                  }}
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-semibold"
                >
                  <option value="">
                    {uiLang === 'jp' ? '-- 相談者を選択してください --' : '-- Chọn ứng viên --'}
                  </option>
                  {allPeopleCombined.map((p) => {
                    const disp = getCandidateDisplayName(p, uiLang);
                    return (
                      <option key={p.id} value={p.id}>
                        {disp} {p.fbName && p.fbName !== disp ? `(${p.fbName})` : ''} -{' '}
                        {p.progressStatus}
                      </option>
                    );
                  })}
                </select>
              </div>
            )}

            {fbChatMode === 'new' &&
              fbChatRawText.trim().length > 3 &&
              (() => {
                const previewParsed = parseChatIntoUpdates(fbChatRawText, uiLang);
                const dup = findDuplicateCandidate(allPeopleCombined, {
                  name: previewParsed.name,
                  fbName: previewParsed.fbName,
                  fbProfileUrl: previewParsed.fbProfileUrl,
                  phone: previewParsed.phone,
                });
                if (!dup) return null;
                const dupName = getCandidateDisplayName(dup, uiLang);
                const matchedBy =
                  previewParsed.fbProfileUrl && dup.fbProfileUrl
                    ? 'FB URL'
                    : previewParsed.phone && dup.phone
                      ? uiLang === 'jp'
                        ? '電話番号'
                        : 'SĐT'
                      : uiLang === 'jp'
                        ? '氏名 / FB名'
                        : 'Tên / Tên FB';
                return (
                  <div className="mb-3 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-[11px] text-amber-900">
                    <span className="font-semibold">
                      {uiLang === 'jp'
                        ? `⚠️ 既存データに一致する相談者があります（${matchedBy}）:「${dupName}」`
                        : `⚠️ Có hồ sơ trùng (${matchedBy}): "${dupName}"`}
                    </span>
                    <button
                      type="button"
                      onClick={() => {
                        setFbChatMode('update');
                        setFbChatTargetId(dup.id);
                      }}
                      className="rounded border border-amber-400 bg-white px-2.5 py-0.5 font-semibold text-amber-900 hover:bg-amber-100 cursor-pointer"
                    >
                      {uiLang === 'jp' ? 'この相談者を更新モードへ切替' : 'Chuyển sang Cập nhật hồ sơ này'}
                    </button>
                  </div>
                );
              })()}

            <div className="mb-3">
              <label className="mb-1 block font-semibold">
                {fbChatMode === 'new'
                  ? uiLang === 'jp'
                    ? '登録先チャネル'
                    : 'Chọn kênh nguồn lưu hồ sơ'
                  : uiLang === 'jp'
                  ? 'チャネル設定'
                  : 'Kênh lưu trữ'}
              </label>
              <div className="flex flex-wrap gap-2">
                {(
                  [
                    { id: 'personal', label: t.channelPersonal },
                    { id: 'company', label: t.channelCompany },
                    { id: 'line', label: t.channelLine },
                    { id: 'pt', label: t.channelPt },
                    { id: 'other', label: t.channelOther },
                    { id: 'school', label: t.tabs.school },
                  ] as Array<{ id: ChannelType; label: string }>
                ).map((ch) => (
                  <button
                    key={ch.id}
                    type="button"
                    onClick={() => setFbChatChannel(ch.id)}
                    className={`rounded-lg border px-3 py-1.5 font-semibold cursor-pointer ${
                      fbChatChannel === ch.id
                        ? 'border-emerald-300 bg-emerald-50 text-emerald-800'
                        : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    {ch.label}
                  </button>
                ))}
              </div>
            </div>

            <div>
              <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
                <label className="font-semibold">
                  {uiLang === 'jp'
                    ? 'Messenger履歴・メモ貼り付け または Excel/Word・画像'
                    : 'Dán đoạn chat Messenger, ghi chú hoặc tải Excel/Word/Ảnh'}
                </label>
                <div className="flex flex-wrap items-center gap-1.5">
                  <label className="inline-flex cursor-pointer items-center gap-1 rounded-md border border-emerald-300 bg-emerald-50 px-2.5 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-100">
                    <FileText className="h-3.5 w-3.5" aria-hidden="true" />
                    {uiLang === 'jp' ? 'Excel/Word/CSV読込' : 'Đọc Excel/Word/CSV'}
                    <input
                      type="file"
                      accept=".xlsx,.xls,.docx,.csv,.txt"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        e.target.value = '';
                        if (f) void handleExtractCandidateDocumentFile(f, 'fbChat');
                      }}
                    />
                  </label>
                  <label className="inline-flex cursor-pointer items-center gap-1 rounded-md border border-sky-300 bg-sky-50 px-2.5 py-1 text-[11px] font-semibold text-sky-800 hover:bg-sky-100">
                    <ImageIcon className="h-3.5 w-3.5" aria-hidden="true" />
                    {uiLang === 'jp' ? '画像を選択' : 'Chọn ảnh chụp màn hình'}
                    <input
                      type="file"
                      accept="image/*"
                      className="hidden"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        e.target.value = '';
                        if (f) void handleExtractCandidateScreenshot(f, 'fbChat');
                      }}
                    />
                  </label>
                </div>
              </div>
              <textarea
                rows={6}
                value={fbChatRawText}
                onChange={(e) => setFbChatRawText(e.target.value)}
                placeholder={
                  uiLang === 'jp'
                    ? '例：\nLê Thị Bích Phương (FB: Thị Bích Phương Lê)\n栃木で介護3年目、埼玉または群馬へ転職希望。在留期限 2027/04/09、JLPT N3...'
                    : 'VD:\nLê Thị Bích Phương (FB: Thị Bích Phương Lê)\nĐang là Kaigo năm cuối ở Tochigi, muốn chuyển sang Saitama hoặc Gunma. Hạn thẻ ngoại kiều 09/04/2027, JLPT N3...'
                }
                className="w-full rounded-lg border border-slate-300 p-3 text-xs"
              />
            </div>

            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setFbChatModalOpen(false)}
                className="rounded-lg border border-slate-300 px-4 py-2 font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                {t.close}
              </button>
              <button
                type="button"
                disabled={isExtractingFbChatAi}
                onClick={() => void handleSubmitFbChatModal()}
                className="rounded-lg bg-[#16A34A] px-5 py-2 font-semibold text-white hover:bg-[#15803D] disabled:opacity-60 cursor-pointer"
              >
                {isExtractingFbChatAi
                  ? uiLang === 'jp'
                    ? '解析・保存中...'
                    : 'Đang phân tích & lưu dữ liệu...'
                  : uiLang === 'jp'
                  ? 'AI抽出＆原文保存'
                  : 'AI bóc tách & Lưu nguyên văn'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 3: 2-COLUMN COMPANY STANDARD RIREKISHO */}
      {rirekishoModal && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[92vh] w-full max-w-6xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-slate-900 shadow-2xl">
            <div className="mb-3 flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-3">
              <div>
                <div className="flex flex-wrap items-center gap-2">
                  <h3 className="text-base font-bold text-slate-900">
                    {uiLang === 'jp'
                      ? '履歴書作成（企業提出用2カラム標準様式）'
                      : 'Tạo Rirekisho (Mẫu chuẩn 2 cột nộp công ty)'}
                    ：{getCandidateDisplayName(rirekishoModal.person, uiLang)}
                  </h3>
                  {rirekishoModal.lastSavedAt && (
                    <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-mono text-[10px] font-semibold text-emerald-700 tabular-nums">
                      ✅ {t.rirekisho.autoSavedLabel}{' '}
                      {new Date(rirekishoModal.lastSavedAt).toLocaleTimeString([], {
                        hour: '2-digit',
                        minute: '2-digit',
                      })}
                    </span>
                  )}
                </div>
                <p className="mt-0.5 text-[11px] text-slate-500">
                  {uiLang === 'jp'
                    ? '編集内容は自動保存され、次回はそのままPDF・Excel出力できます'
                    : 'Mọi chỉnh sửa được tự động lưu trực tiếp vào hồ sơ ứng viên để xuất PDF / Excel bất cứ lúc nào'}
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={handleSaveRirekishoManual}
                  className="rounded-lg bg-[#16A34A] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer whitespace-nowrap"
                >
                  💾 {t.rirekisho.saveBtn}
                </button>
                <button
                  type="button"
                  disabled={isParsingRirekisho}
                  onClick={() => rirekishoFileInputRef.current?.click()}
                  className="rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-semibold text-amber-800 hover:bg-amber-100 disabled:opacity-60 cursor-pointer whitespace-nowrap"
                >
                  {isParsingRirekisho
                    ? uiLang === 'jp'
                      ? '読込・解析中...'
                      : 'Đang đọc...'
                    : rirekishoModal.hasSavedVersion
                    ? t.rirekisho.overwriteUploadBtn
                    : uiLang === 'jp'
                    ? '既存履歴書ファイル読込'
                    : 'Tải file Rirekisho có sẵn'}
                </button>
                <label className="inline-flex cursor-pointer items-center gap-1 rounded-lg border border-sky-300 bg-sky-50 px-3 py-1.5 text-xs font-semibold text-sky-800 hover:bg-sky-100 whitespace-nowrap">
                  <CreditCard className="h-3.5 w-3.5" aria-hidden="true" />
                  {isReadingResidenceCard
                    ? uiLang === 'jp'
                      ? 'カード読取中...'
                      : 'Đang đọc thẻ...'
                    : '🪪 在留カード・指定書から自動入力'}
                  <input
                    type="file"
                    multiple
                    accept="image/*,.pdf"
                    disabled={isReadingResidenceCard}
                    className="hidden"
                    onChange={(e) => {
                      const files = Array.from(e.target.files || []);
                      e.target.value = '';
                      if (files.length > 0) void handleResidenceCardFillRirekisho(files);
                    }}
                  />
                </label>
                <button
                  type="button"
                  onClick={handleExportRirekishoExcel}
                  className="rounded-lg border border-emerald-300 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 cursor-pointer whitespace-nowrap"
                >
                  📊 {t.rirekisho.exportExcelBtn}
                </button>
                <button
                  type="button"
                  onClick={handlePrintRirekishoSafely}
                  className="rounded-lg bg-sky-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-700 cursor-pointer whitespace-nowrap"
                >
                  🖨️ {t.rirekisho.printPdfBtn}
                </button>
                <button
                  type="button"
                  onClick={handleDownloadRirekishoFile}
                  className="rounded-lg border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A] hover:bg-[#F8FAFC] cursor-pointer whitespace-nowrap"
                >
                  📥 {t.rirekisho.exportHtmlBtn}
                </button>
                <button
                  type="button"
                  onClick={handleCloseRirekishoModal}
                  className="rounded-lg bg-slate-100 px-3 py-1.5 font-semibold text-slate-700 hover:bg-slate-200 cursor-pointer"
                >
                  {t.close}
                </button>
              </div>
            </div>

            {rirekishoModal.hasSavedVersion && (
              <div className="mb-3 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-emerald-200 bg-emerald-50/70 px-3.5 py-2.5">
                <div className="space-y-0.5">
                  <div className="font-bold text-emerald-900">
                    ✅ {t.rirekisho.savedBannerTitle}
                  </div>
                  <div className="text-[11px] text-emerald-800">
                    {t.rirekisho.savedBannerSub}
                    {rirekishoModal.sourceFileName && (
                      <span className="ml-2 font-mono">
                        · {t.rirekisho.sourceFileTag} {rirekishoModal.sourceFileName}
                      </span>
                    )}
                    {rirekishoModal.exportedFileName && (
                      <span className="ml-2 font-mono">
                        · {t.rirekisho.lastExportTag} {rirekishoModal.exportedFileName}
                      </span>
                    )}
                  </div>
                </div>
                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    disabled={isParsingRirekisho}
                    onClick={() => rirekishoFileInputRef.current?.click()}
                    className="rounded-md border border-amber-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-amber-800 hover:bg-amber-50 cursor-pointer"
                  >
                    {t.rirekisho.overwriteUploadBtn}
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setRirekishoModal((prev) =>
                        prev ? { ...prev, showUploadTools: !prev.showUploadTools } : prev
                      )
                    }
                    className="rounded-md border border-[#E2E8F0] bg-white px-2.5 py-1 text-[11px] font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
                  >
                    {t.rirekisho.toggleChatFillBtn}
                  </button>
                </div>
              </div>
            )}

            {(!rirekishoModal.hasSavedVersion || rirekishoModal.showUploadTools) && (
              <div className="mb-3 flex flex-wrap items-center justify-between gap-3 rounded-lg border border-amber-300 bg-amber-50/80 p-3">
                <div>
                  <div className="font-bold text-amber-950">
                    {uiLang === 'jp'
                      ? '応募者が作成した既存の履歴書ファイルから自動入力'
                      : 'Tự động điền từ file Rirekisho có sẵn của ứng viên'}
                  </div>
                  <div className="mt-0.5 text-[11px] text-amber-900">
                    {uiLang === 'jp'
                      ? '対応形式：PDF・画像（JPG/PNG）・Excel（.xlsx / .xls）・Word（.docx）・CSV・Text'
                      : 'Định dạng hỗ trợ: PDF · Ảnh (JPG/PNG) · Excel (.xlsx / .xls) · Word (.docx) · CSV · Text'}
                  </div>
                </div>
                <button
                  type="button"
                  disabled={isParsingRirekisho}
                  onClick={() => rirekishoFileInputRef.current?.click()}
                  className="rounded-lg bg-amber-600 px-4 py-2 text-xs font-semibold text-white hover:bg-amber-700 disabled:opacity-60 cursor-pointer"
                >
                  {isParsingRirekisho
                    ? uiLang === 'jp'
                      ? 'ファイル解析中...'
                      : 'Đang phân tích file...'
                    : uiLang === 'jp'
                    ? 'ファイルを選択して自動反映（PDF / Excel / Word / 画像）'
                    : 'Chọn file để điền tự động (PDF / Excel / Word / Ảnh)'}
                </button>
              </div>
            )}

            {rirekishoStatusBanner &&
              !(
                rirekishoStatusBanner.type === 'error' &&
                /Không tìm thấy mục Rirekisho|履歴書項目を検出できませんでした/i.test(
                  rirekishoStatusBanner.text
                ) &&
                (rirekishoModal.draft.educationRows.some((r) => r.content.trim() || r.year.trim()) ||
                  rirekishoModal.draft.workRows.some((r) => r.content.trim() || r.year.trim()) ||
                  rirekishoModal.draft.licenseRows.some((r) => r.content.trim() || r.year.trim()) ||
                  Boolean(
                    rirekishoModal.sourceFileName &&
                      (rirekishoModal.draft.fullName.trim() || rirekishoModal.draft.birthDate.trim())
                  ))
              ) && (
              <div
                className={`mb-3 rounded-lg border px-3.5 py-2.5 text-xs font-semibold ${
                  rirekishoStatusBanner.type === 'loading'
                    ? 'border-indigo-200 bg-indigo-50 text-indigo-900'
                    : rirekishoStatusBanner.type === 'success'
                    ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                    : 'border-rose-200 bg-rose-50 text-rose-900'
                }`}
              >
                {rirekishoStatusBanner.text}
              </div>
            )}

            {(!rirekishoModal.hasSavedVersion || rirekishoModal.showUploadTools) && (
              <div className="mb-4 rounded-lg border border-indigo-200 bg-indigo-50/60 p-3">
                <div className="mb-1.5 flex flex-wrap items-center justify-between gap-2">
                  <span className="font-bold text-indigo-950">
                    {uiLang === 'jp'
                      ? '応募者のチャット・ヒアリングメモから自動入力'
                      : 'Tự động điền từ đoạn chat / ghi chú phỏng vấn ứng viên'}
                  </span>
                  <button
                    type="button"
                    disabled={isParsingRirekisho}
                    onClick={handleGenerateRirekishoFromChat}
                    className="rounded-md bg-indigo-600 px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-indigo-700 disabled:opacity-60 cursor-pointer"
                  >
                    {isParsingRirekisho
                      ? uiLang === 'jp'
                        ? 'AI解析中...'
                        : 'AI đang phân tích...'
                      : uiLang === 'jp'
                      ? 'チャットから履歴書を自動作成'
                      : 'Tạo tự động từ chat'}
                  </button>
                </div>
                <textarea
                  rows={2}
                  value={rirekishoChatInput}
                  onChange={(e) => setRirekishoChatInput(e.target.value)}
                  placeholder={
                    uiLang === 'jp'
                      ? '応募者とのFBメッセンジャーやり取りや面談メモを貼り付けてボタンを押すと、生年月日・国籍・在留期限・学歴職歴・資格・志望動機などを2カラム様式へ自動入力します...'
                      : 'Dán đoạn chat Messenger hoặc ghi chú phỏng vấn với ứng viên để AI tự điền ngày sinh, quốc tịch, hạn visa, học vấn, kinh nghiệm, chứng chỉ vào mẫu 2 cột...'
                  }
                  className="w-full rounded-lg border border-indigo-200 bg-white p-2 text-xs"
                />
              </div>
            )}

            <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
              <div className="space-y-3 rounded-lg border-2 border-slate-800 p-3.5">
                <div className="flex items-center justify-between border-b border-slate-400 pb-1.5">
                  <span className="text-lg font-bold tracking-widest">履 歴 書</span>
                  <input
                    type="text"
                    value={rirekishoModal.draft.dateStr}
                    onChange={(e) =>
                      setRirekishoModal({
                        ...rirekishoModal,
                        draft: { ...rirekishoModal.draft, dateStr: e.target.value },
                      })
                    }
                    className="w-44 border-b border-slate-400 text-right text-xs font-semibold"
                  />
                </div>

                <div className="flex flex-col gap-2 sm:flex-row sm:items-stretch">
                  <div className="grid flex-1 grid-cols-12 gap-2 border border-slate-400 p-2">
                    <div className="col-span-3 font-semibold text-slate-600">フリガナ</div>
                    <div className="col-span-9">
                      <input
                        type="text"
                        value={rirekishoModal.draft.furigana}
                        onChange={(e) =>
                          setRirekishoModal({
                            ...rirekishoModal,
                            draft: { ...rirekishoModal.draft, furigana: e.target.value },
                          })
                        }
                        className="w-full border-b border-slate-300 px-1"
                      />
                    </div>
                    <div className="col-span-3 font-semibold text-slate-600">氏名</div>
                    <div className="col-span-9">
                      <input
                        type="text"
                        value={rirekishoModal.draft.fullName}
                        onChange={(e) =>
                          setRirekishoModal({
                            ...rirekishoModal,
                            draft: { ...rirekishoModal.draft, fullName: e.target.value },
                          })
                        }
                        className="w-full border-b border-slate-300 px-1 text-sm font-bold"
                      />
                    </div>
                    <div className="col-span-3 font-semibold text-slate-600">生年月日</div>
                    <div className="col-span-9 flex flex-wrap items-center gap-1.5">
                      <input
                        type="text"
                        value={rirekishoModal.draft.birthDate}
                        onChange={(e) => {
                          const bd = e.target.value;
                          const autoAge = calcJapaneseAgeFromBirthDate(bd);
                          setRirekishoModal({
                            ...rirekishoModal,
                            draft: {
                              ...rirekishoModal.draft,
                              birthDate: bd,
                              age: autoAge || rirekishoModal.draft.age,
                            },
                          });
                        }}
                        placeholder="2000-01-01"
                        className="w-28 border-b border-slate-300 px-1"
                      />
                      <span>（満</span>
                      <input
                        type="text"
                        value={rirekishoModal.draft.age}
                        onChange={(e) =>
                          setRirekishoModal({
                            ...rirekishoModal,
                            draft: { ...rirekishoModal.draft, age: e.target.value },
                          })
                        }
                        className="w-8 border-b border-slate-300 text-center font-bold"
                      />
                      <span>歳）性別：</span>
                      <input
                        type="text"
                        value={rirekishoModal.draft.gender}
                        onChange={(e) =>
                          setRirekishoModal({
                            ...rirekishoModal,
                            draft: { ...rirekishoModal.draft, gender: e.target.value },
                          })
                        }
                        className="w-12 border-b border-slate-300 text-center"
                      />
                    </div>
                  </div>

                  {/* Portrait Photo Box (証明写真 3x4) */}
                  <div className="flex w-28 shrink-0 flex-col items-center justify-between gap-1.5 rounded border border-dashed border-slate-400 bg-slate-50 p-1.5">
                    {rirekishoModal.draft.photoDataUrl ? (
                      <img
                        src={rirekishoModal.draft.photoDataUrl}
                        alt={t.rirekisho.photoBoxTitle}
                        className="h-28 w-22 rounded border border-slate-300 object-cover"
                      />
                    ) : (
                      <button
                        type="button"
                        onClick={() => rirekishoPhotoInputRef.current?.click()}
                        className="flex h-28 w-22 flex-col items-center justify-center rounded border border-slate-200 bg-white text-[10px] font-semibold text-slate-500 hover:border-emerald-400 hover:text-emerald-700 cursor-pointer"
                      >
                        <ImageIcon className="mb-1 h-4 w-4" aria-hidden="true" />
                        <span>{t.rirekisho.photoBoxTitle}</span>
                      </button>
                    )}
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => rirekishoPhotoInputRef.current?.click()}
                        className="rounded border border-slate-300 bg-white px-1.5 py-0.5 text-[10px] font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
                      >
                        {rirekishoModal.draft.photoDataUrl
                          ? t.rirekisho.changePhotoBtn
                          : t.rirekisho.uploadPhotoBtn}
                      </button>
                      {rirekishoModal.draft.photoDataUrl && (
                        <button
                          type="button"
                          onClick={() =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, photoDataUrl: '' },
                            })
                          }
                          className="rounded border border-rose-200 bg-rose-50 px-1.5 py-0.5 text-[10px] font-semibold text-rose-700 hover:bg-rose-100 cursor-pointer"
                        >
                          {t.rirekisho.removePhotoBtn}
                        </button>
                      )}
                    </div>
                  </div>
                </div>

                <div className="grid grid-cols-12 gap-2 border border-slate-400 p-2">
                  <div className="col-span-3 font-semibold text-slate-600">現住所 〒</div>
                  <div className="col-span-9 space-y-1">
                    <input
                      type="text"
                      placeholder="000-0000"
                      value={rirekishoModal.draft.postalCode}
                      onChange={(e) =>
                        setRirekishoModal({
                          ...rirekishoModal,
                          draft: { ...rirekishoModal.draft, postalCode: e.target.value },
                        })
                      }
                      className="w-28 border-b border-slate-300 px-1"
                    />
                    <input
                      type="text"
                      value={rirekishoModal.draft.address}
                      onChange={(e) =>
                        setRirekishoModal({
                          ...rirekishoModal,
                          draft: { ...rirekishoModal.draft, address: e.target.value },
                        })
                      }
                      className="w-full border-b border-slate-300 px-1"
                    />
                  </div>
                  <div className="col-span-3 font-semibold text-slate-600">電話 / メール</div>
                  <div className="col-span-9 grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      placeholder="電話番号"
                      value={rirekishoModal.draft.phone}
                      onChange={(e) =>
                        setRirekishoModal({
                          ...rirekishoModal,
                          draft: { ...rirekishoModal.draft, phone: e.target.value },
                        })
                      }
                      className="border-b border-slate-300 px-1"
                    />
                    <input
                      type="text"
                      placeholder="Email"
                      value={rirekishoModal.draft.email}
                      onChange={(e) =>
                        setRirekishoModal({
                          ...rirekishoModal,
                          draft: { ...rirekishoModal.draft, email: e.target.value },
                        })
                      }
                      className="border-b border-slate-300 px-1"
                    />
                  </div>
                </div>

                <table className="w-full border-collapse border border-slate-500 text-center">
                  <thead>
                    <tr className="bg-slate-100 font-semibold">
                      <th className="border border-slate-400 p-1">国籍</th>
                      <th className="border border-slate-400 p-1">在留期限</th>
                      <th className="border border-slate-400 p-1">在留資格</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.nationality}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, nationality: e.target.value },
                            })
                          }
                          className="w-full text-center"
                        />
                      </td>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.visaExpiry}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, visaExpiry: e.target.value },
                            })
                          }
                          className="w-full text-center"
                        />
                      </td>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.visaStatus}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, visaStatus: e.target.value },
                            })
                          }
                          className="w-full text-center"
                        />
                      </td>
                    </tr>
                  </tbody>
                </table>

                <table className="w-full border-collapse border border-slate-500">
                  <thead>
                    <tr className="bg-slate-100 font-semibold">
                      <th className="w-14 border border-slate-400 p-1">年</th>
                      <th className="w-10 border border-slate-400 p-1">月</th>
                      <th className="border border-slate-400 p-1">学歴・職歴</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td
                        colSpan={3}
                        className="border border-slate-400 bg-slate-50 text-center font-semibold"
                      >
                        学 歴
                      </td>
                    </tr>
                    {rirekishoModal.draft.educationRows.map((row, idx) => (
                      <tr key={`edu_${idx}`}>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.year}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.educationRows];
                              next[idx] = { ...next[idx], year: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, educationRows: next },
                              });
                            }}
                            className="w-full text-center"
                          />
                        </td>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.month}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.educationRows];
                              next[idx] = { ...next[idx], month: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, educationRows: next },
                              });
                            }}
                            className="w-full text-center"
                          />
                        </td>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.content}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.educationRows];
                              next[idx] = { ...next[idx], content: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, educationRows: next },
                              });
                            }}
                            className="w-full"
                          />
                        </td>
                      </tr>
                    ))}
                    <tr>
                      <td
                        colSpan={3}
                        className="border border-slate-400 bg-slate-50 text-center font-semibold"
                      >
                        職 歴
                      </td>
                    </tr>
                    {rirekishoModal.draft.workRows.map((row, idx) => (
                      <tr key={`wrk_${idx}`}>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.year}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.workRows];
                              next[idx] = { ...next[idx], year: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, workRows: next },
                              });
                            }}
                            className="w-full text-center"
                          />
                        </td>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.month}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.workRows];
                              next[idx] = { ...next[idx], month: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, workRows: next },
                              });
                            }}
                            className="w-full text-center"
                          />
                        </td>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.content}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.workRows];
                              next[idx] = { ...next[idx], content: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, workRows: next },
                              });
                            }}
                            className="w-full"
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>

                <div className="border border-slate-500 p-2">
                  <div className="mb-1 font-semibold text-slate-700">
                    本人希望記入欄（特に給料・職種・勤務時間・勤務地・その他についての希望などがあれば記入）
                  </div>
                  <textarea
                    rows={3}
                    value={rirekishoModal.draft.personalRequests}
                    onChange={(e) =>
                      setRirekishoModal({
                        ...rirekishoModal,
                        draft: { ...rirekishoModal.draft, personalRequests: e.target.value },
                      })
                    }
                    className="w-full resize-none border border-slate-200 p-1.5"
                  />
                </div>
              </div>

              <div className="space-y-3 rounded-lg border-2 border-slate-800 p-3.5">
                <table className="w-full border-collapse border border-slate-500">
                  <thead>
                    <tr className="bg-slate-100 font-semibold">
                      <th className="w-14 border border-slate-400 p-1">年</th>
                      <th className="w-10 border border-slate-400 p-1">月</th>
                      <th className="border border-slate-400 p-1">免許・資格</th>
                    </tr>
                  </thead>
                  <tbody>
                    {rirekishoModal.draft.licenseRows.map((row, idx) => (
                      <tr key={`lic_${idx}`}>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.year}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.licenseRows];
                              next[idx] = { ...next[idx], year: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, licenseRows: next },
                              });
                            }}
                            className="w-full text-center"
                          />
                        </td>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.month}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.licenseRows];
                              next[idx] = { ...next[idx], month: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, licenseRows: next },
                              });
                            }}
                            className="w-full text-center"
                          />
                        </td>
                        <td className="border border-slate-400 p-1">
                          <input
                            type="text"
                            value={row.content}
                            onChange={(e) => {
                              const next = [...rirekishoModal.draft.licenseRows];
                              next[idx] = { ...next[idx], content: e.target.value };
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, licenseRows: next },
                              });
                            }}
                            className="w-full"
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>

                <table className="w-full border-collapse border border-slate-500">
                  <thead>
                    <tr className="bg-slate-100 font-semibold">
                      <th colSpan={2} className="border border-slate-400 p-1 text-left">
                        話せる言語
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td className="w-28 border border-slate-400 bg-slate-50 p-1 font-semibold">
                        母国語
                      </td>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.nativeLanguage}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, nativeLanguage: e.target.value },
                            })
                          }
                          className="w-full"
                        />
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-slate-400 bg-slate-50 p-1 font-semibold">
                        使用可能言語
                      </td>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.availableLanguages}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: {
                                ...rirekishoModal.draft,
                                availableLanguages: e.target.value,
                              },
                            })
                          }
                          className="w-full"
                        />
                      </td>
                    </tr>
                  </tbody>
                </table>

                <table className="w-full border-collapse border border-slate-500">
                  <thead>
                    <tr className="bg-slate-100 font-semibold">
                      <th colSpan={2} className="border border-slate-400 p-1 text-left">
                        日本語能力CA評価
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td className="w-28 border border-slate-400 bg-slate-50 p-1 font-semibold">
                        話す
                      </td>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.caSpeaking}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, caSpeaking: e.target.value },
                            })
                          }
                          className="w-full"
                        />
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-slate-400 bg-slate-50 p-1 font-semibold">
                        聞く
                      </td>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.caListening}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, caListening: e.target.value },
                            })
                          }
                          className="w-full"
                        />
                      </td>
                    </tr>
                  </tbody>
                </table>

                <div className="space-y-2 border border-slate-500 p-2">
                  <div className="font-semibold text-slate-700">志望の動機、自己PRなど</div>
                  <div>
                    <div className="text-[11px] font-bold text-indigo-800">＜志望動機＞</div>
                    <textarea
                      rows={3}
                      value={rirekishoModal.draft.motivation}
                      onChange={(e) =>
                        setRirekishoModal({
                          ...rirekishoModal,
                          draft: { ...rirekishoModal.draft, motivation: e.target.value },
                        })
                      }
                      className="w-full border border-slate-200 p-1.5"
                    />
                  </div>
                  <div>
                    <div className="text-[11px] font-bold text-indigo-800">＜自己PR＞</div>
                    <textarea
                      rows={3}
                      value={rirekishoModal.draft.selfPr}
                      onChange={(e) =>
                        setRirekishoModal({
                          ...rirekishoModal,
                          draft: { ...rirekishoModal.draft, selfPr: e.target.value },
                        })
                      }
                      className="w-full border border-slate-200 p-1.5"
                    />
                  </div>
                </div>

                <table className="w-full border-collapse border border-slate-500 text-center">
                  <thead>
                    <tr className="bg-slate-100 font-semibold">
                      <th className="border border-slate-400 p-1">アレルギー</th>
                      <th className="border border-slate-400 p-1">扶養家族数(配偶者を除く)</th>
                      <th className="border border-slate-400 p-1">配偶者 / 配偶者の扶養義務</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.allergy}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: { ...rirekishoModal.draft, allergy: e.target.value },
                            })
                          }
                          className="w-full text-center"
                        />
                      </td>
                      <td className="border border-slate-400 p-1">
                        <input
                          type="text"
                          value={rirekishoModal.draft.dependentsCount}
                          onChange={(e) =>
                            setRirekishoModal({
                              ...rirekishoModal,
                              draft: {
                                ...rirekishoModal.draft,
                                dependentsCount: e.target.value,
                              },
                            })
                          }
                          className="w-full text-center"
                        />
                      </td>
                      <td className="border border-slate-400 p-1">
                        <div className="flex items-center justify-center gap-1">
                          <input
                            type="text"
                            value={rirekishoModal.draft.spouse}
                            onChange={(e) =>
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: { ...rirekishoModal.draft, spouse: e.target.value },
                              })
                            }
                            className="w-12 border-b border-slate-300 text-center"
                          />
                          <span>/</span>
                          <input
                            type="text"
                            value={rirekishoModal.draft.spouseSupport}
                            onChange={(e) =>
                              setRirekishoModal({
                                ...rirekishoModal,
                                draft: {
                                  ...rirekishoModal.draft,
                                  spouseSupport: e.target.value,
                                },
                              })
                            }
                            className="w-12 border-b border-slate-300 text-center"
                          />
                        </div>
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 4: SMART REPLY MESSAGE GENERATOR */}
      {replyModal && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[90vh] w-full max-w-3xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <h3 className="text-base font-bold text-[#0F172A]">
                {uiLang === 'jp'
                  ? '返信文提案（VN / JP / EN / MM）'
                  : 'Gợi ý trả lời (VN / JP / EN / MM)'}
                ：{getCandidateDisplayName(replyModal.person, uiLang)}
              </h3>
              <button
                type="button"
                onClick={() => setReplyModal(null)}
                className="rounded-lg bg-slate-100 px-3 py-1 font-semibold text-slate-700 hover:bg-slate-200 cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            <div className="mb-3 flex flex-wrap gap-1.5">
              {(
                [
                  {
                    id: 'first_mendan',
                    label:
                      uiLang === 'jp'
                        ? '1. 初回挨拶・面談調整'
                        : '1. Chào & Hẹn Mendan đầu',
                  },
                  {
                    id: 'missing_info_request',
                    label: uiLang === 'jp' ? '2. 不足情報の確認' : '2. Xin thông tin thiếu',
                  },
                  {
                    id: 'recommend_job',
                    label:
                      uiLang === 'jp'
                        ? '3. 最適求人3件を提案'
                        : '3. Gửi 3 Job phù hợp nhất',
                  },
                  {
                    id: 'remind_interview',
                    label:
                      uiLang === 'jp'
                        ? '4. 面談・面接リマインド'
                        : '4. Nhắc lịch Mendan / PV',
                  },
                  {
                    id: 'post_interview_followup',
                    label:
                      uiLang === 'jp'
                        ? '5. 面接後フォロー'
                        : '5. Hỏi thăm sau phỏng vấn',
                  },
                  {
                    id: 'followup_silent',
                    label:
                      uiLang === 'jp'
                        ? '6. 未返信フォロー'
                        : '6. Chăm sóc lại / Chưa phản hồi',
                  },
                  {
                    id: 'other_company_accepted',
                    label:
                      uiLang === 'jp'
                        ? '7. 他社内定・支援終了'
                        : '7. Đậu cty khác / Kết thúc',
                  },
                  {
                    id: 'no_response_close',
                    label:
                      uiLang === 'jp'
                        ? '8. 連絡不通・終了案内'
                        : '8. Mất liên lạc / Kết thúc',
                  },
                  {
                    id: 'open_search_followup',
                    label:
                      uiLang === 'jp'
                        ? '9. 求人開拓中・近況フォロー'
                        : '9. Đang tìm đơn · Hỏi thăm tiến độ',
                  },
                  {
                    id: 'proxy_referral',
                    label:
                      uiLang === 'jp'
                        ? '10. 友人・代理相談への案内'
                        : '10. Nhờ bạn bè kết nối trực tiếp',
                  },
                ] as Array<{ id: ReplyScenario; label: string }>
              ).map((sc) => (
                <button
                  key={sc.id}
                  type="button"
                  onClick={() => setReplyModal({ ...replyModal, scenario: sc.id })}
                  className={`rounded-lg px-3 py-1.5 font-semibold transition-colors cursor-pointer ${
                    replyModal.scenario === sc.id
                      ? 'bg-[#16A34A] text-white'
                      : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  {sc.label}
                </button>
              ))}
            </div>

            {(() => {
              const msgs = buildSmartReplyMessages(
                replyModal.person,
                replyModal.scenario,
                kyujins
              );
              const isMyanmar =
                normalizeCandidateNationality(replyModal.person.nationality) === 'ミャンマー';
              const langCards = [
                {
                  key: 'vi',
                  lang: '🇻🇳 ベトナム語 (Tiếng Việt)',
                  text: msgs.vi,
                },
                {
                  key: 'jp',
                  lang: '🇯🇵 日本語 (Japanese)',
                  text: msgs.jp,
                },
                {
                  key: 'en',
                  lang: '🇬🇧 英語 (English)',
                  text: msgs.en,
                },
                {
                  key: 'mm',
                  lang: '🇲🇲 ミャンマー語 (မြန်မာဘာသာ)',
                  text: msgs.mm,
                },
              ];
              if (isMyanmar) {
                langCards.sort((a, b) => (a.key === 'mm' ? -1 : b.key === 'mm' ? 1 : 0));
              }
              return (
                <div className="space-y-3">
                  {langCards.map((item) => (
                    <div
                      key={item.key}
                      className={`rounded-lg border p-3 ${
                        item.key === 'mm' && isMyanmar
                          ? 'border-emerald-300 bg-emerald-50/40'
                          : 'border-[#E2E8F0] bg-[#F8FAFC]'
                      }`}
                    >
                      <div className="mb-1.5 flex items-center justify-between">
                        <span className="font-bold text-[#0F172A]">{item.lang}</span>
                        <button
                          type="button"
                          onClick={async () => {
                            const ok = await copyTextSafely(item.text);
                            showToast(
                              ok
                                ? uiLang === 'jp'
                                  ? `📋 ${item.lang} をコピーしました`
                                  : `📋 Đã sao chép ${item.lang}`
                                : t.toasts.copyFailed
                            );
                          }}
                          className="rounded-md bg-[#0F172A] px-3 py-1 text-[11px] font-semibold text-white hover:bg-slate-700 cursor-pointer"
                        >
                          {t.copy}
                        </button>
                      </div>
                      <pre className="whitespace-pre-wrap font-sans leading-relaxed text-[#334155]">
                        {item.text}
                      </pre>
                    </div>
                  ))}
                </div>
              );
            })()}
          </div>
        </div>
      )}

      {/* MODAL 4B: EIGYO FOLLOW-UP MESSAGE PREVIEW & AI REWRITE */}
      {eigyoFollowUpModal && (
        <EigyoMessagePreviewModal
          isOpen={Boolean(eigyoFollowUpModal)}
          onClose={() => setEigyoFollowUpModal(null)}
          modalTitle={
            uiLang === 'jp'
              ? `📨 営業確認メッセージ作成・編集：${getCandidateDisplayName(eigyoFollowUpModal.person, uiLang)}`
              : `📨 Tin nhắn hỏi tiến độ Eigyo：${getCandidateDisplayName(eigyoFollowUpModal.person, uiLang)}`
          }
          modalSubtitle={`${
            getEffectiveProposedCompany(eigyoFollowUpModal.person) ||
            (uiLang === 'jp' ? '推薦先企業未設定' : 'Chưa rõ công ty đề xuất')
          } ・ ${eigyoFollowUpModal.person.progressStatus || '企業提案中'}`}
          value={eigyoFollowUpModal.text}
          onChange={(nextText) =>
            setEigyoFollowUpModal((prev) => (prev ? { ...prev, text: nextText } : prev))
          }
          initialText={eigyoFollowUpModal.initialText}
          onReset={() =>
            setEigyoFollowUpModal((prev) => {
              if (!prev) return prev;
              const defaultPreset = getDefaultEigyoFollowUpPresetForCandidate(prev.person);
              const resetText = buildEigyoFollowUpPresetMessage(
                prev.person,
                defaultPreset,
                prev.msgLang
              );
              return {
                ...prev,
                activePresetId: defaultPreset,
                initialText: resetText,
                text: resetText,
              };
            })
          }
          presets={[
            { id: 'followup_screening', label: '🔍 書類選考の進捗確認' },
            { id: 'followup_interview_schedule', label: '📅 面接日程の調整確認' },
            { id: 'followup_result', label: '📝 面接結果の確認' },
            { id: 'followup_remind', label: '⚡ 丁寧なリマインド（再確認）' },
          ]}
          activePresetId={eigyoFollowUpModal.activePresetId}
          onSelectPreset={(presetId) => {
            const typedId = presetId as EigyoFollowUpPresetId;
            setEigyoFollowUpModal((prev) => {
              if (!prev) return prev;
              const nextMsg = buildEigyoFollowUpPresetMessage(
                prev.person,
                typedId,
                prev.msgLang
              );
              return { ...prev, text: nextMsg, activePresetId: typedId };
            });
          }}
          contextType="followup"
          metadata={{
            companyName: getEffectiveProposedCompany(eigyoFollowUpModal.person),
            candidateName: getCandidateDisplayName(eigyoFollowUpModal.person, 'jp'),
            status: eigyoFollowUpModal.person.progressStatus,
            dateStr:
              eigyoFollowUpModal.person.proposalDate ||
              eigyoFollowUpModal.person.interviewDate ||
              eigyoFollowUpModal.person.lastContactDate,
            daysElapsed: getEigyoProposalFollowUpDays(eigyoFollowUpModal.person) || undefined,
          }}
          lang={uiLang}
          onNotify={(msg) => showToast(msg)}
          onCopySuccess={() =>
            handleRecordEigyoFollowUp(eigyoFollowUpModal.person, '確認メッセージコピー送信')
          }
          extraHeaderRight={
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() =>
                  handleRecordEigyoFollowUp(eigyoFollowUpModal.person, '手動で催促済みに登録')
                }
                className="inline-flex items-center gap-1 rounded-lg border border-indigo-300 bg-indigo-50 px-2.5 py-1 text-[11px] font-bold text-indigo-800 hover:bg-indigo-100 cursor-pointer"
              >
                ✅ 営業へ催促済みにする
              </button>
              <div className="inline-flex rounded-lg border border-slate-300 bg-white p-0.5 text-[10px] font-semibold">
                <button
                  type="button"
                  onClick={() =>
                    setEigyoFollowUpModal((prev) => {
                      if (!prev || prev.msgLang === 'jp') return prev;
                      const nextMsg = buildEigyoFollowUpPresetMessage(
                        prev.person,
                        prev.activePresetId,
                        'jp'
                      );
                      return { ...prev, msgLang: 'jp', initialText: nextMsg, text: nextMsg };
                    })
                  }
                  className={`rounded-md px-2 py-0.5 cursor-pointer ${
                    eigyoFollowUpModal.msgLang === 'jp'
                      ? 'bg-[#0F172A] text-white'
                      : 'text-[#475569] hover:text-[#0F172A]'
                  }`}
                >
                  🇯🇵 日本語
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setEigyoFollowUpModal((prev) => {
                      if (!prev || prev.msgLang === 'vi') return prev;
                      const nextMsg = buildEigyoFollowUpPresetMessage(
                        prev.person,
                        prev.activePresetId,
                        'vi'
                      );
                      return { ...prev, msgLang: 'vi', initialText: nextMsg, text: nextMsg };
                    })
                  }
                  className={`rounded-md px-2 py-0.5 cursor-pointer ${
                    eigyoFollowUpModal.msgLang === 'vi'
                      ? 'bg-[#0F172A] text-white'
                      : 'text-[#475569] hover:text-[#0F172A]'
                  }`}
                >
                  🇻🇳 Tiếng Việt
                </button>
              </div>
            </div>
          }
          extraFooter={(() => {
            const logs = Array.isArray(eigyoFollowUpModal.person.eigyoFollowUps)
              ? [...eigyoFollowUpModal.person.eigyoFollowUps].reverse()
              : [];
            return (
              <div className="rounded-xl border border-indigo-200 bg-indigo-50/40 p-3.5 space-y-2 text-xs">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="font-bold text-indigo-950">
                    📜 過去の営業催促履歴 ({logs.length}回)
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      handleRecordEigyoFollowUp(eigyoFollowUpModal.person, '営業へ催促済み記録')
                    }
                    className="inline-flex items-center gap-1 rounded-lg bg-indigo-600 px-3 py-1.5 text-[11px] font-bold text-white hover:bg-indigo-700 cursor-pointer"
                  >
                    ✅ 営業へ催促済みにする
                  </button>
                </div>
                {logs.length === 0 ? (
                  <p className="text-[11px] text-[#64748B]">
                    まだ営業への催促履歴はありません。「📋 この内容をコピー」または「✅ 営業へ催促済みにする」を押すと自動で履歴が記録されます。
                  </p>
                ) : (
                  <div className="max-h-40 space-y-1.5 overflow-y-auto">
                    {logs.map((item, idx) => (
                      <div
                        key={item.id || `${item.date}_${item.time}_${idx}`}
                        className="flex items-center justify-between gap-2 rounded-lg border border-indigo-100 bg-white px-3 py-1.5"
                      >
                        <div className="min-w-0">
                          <span className="font-mono text-[11px] font-bold text-indigo-800">
                            {item.date} {item.time}
                          </span>
                          <span className="mx-1.5 text-[#94A3B8]">·</span>
                          <span className="font-semibold text-[#0F172A]">{item.company}</span>
                          {item.note ? (
                            <span className="ml-1.5 text-[11px] text-[#475569]">（{item.note}）</span>
                          ) : null}
                        </div>
                        <button
                          type="button"
                          onClick={() =>
                            handleDeleteEigyoFollowUp(eigyoFollowUpModal.person, {
                              id: item.id,
                              date: item.date,
                              time: item.time,
                            })
                          }
                          title={uiLang === 'jp' ? 'この催促履歴を削除' : 'Xóa dòng nhắc nhở này'}
                          className="rounded border border-rose-200 bg-rose-50 px-1.5 py-0.5 text-[10px] font-semibold text-rose-700 hover:bg-rose-100 shrink-0 cursor-pointer"
                        >
                          🗑️
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            );
          })()}
        />
      )}

      {/* MODAL 5: CANDIDATE-FACING KYUJIN PREVIEW */}
      {previewModal && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <h3 className="text-base font-bold text-[#0F172A]">
                {uiLang === 'jp'
                  ? '求職者用 紹介文プレビュー（企業名・詳細住所非公開）'
                  : 'Xem trước tin tuyển dụng ẩn danh (Ẩn tên công ty & địa chỉ chi tiết)'}
              </h3>
              <button
                type="button"
                onClick={() => setPreviewModal(null)}
                className="rounded-lg bg-slate-100 px-3 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-200 cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            {(() => {
              const liveCompany =
                kyujins.find((c) => c.id === previewModal.company.id) || previewModal.company;
              const liveSlot =
                liveCompany.areaBreakdown?.find((s) => s.slotId === previewModal.slot.slotId) ||
                previewModal.slot;
              const modalPerson = previewModal.person;
              const jpIntroText = buildAnonymousJobPostText(liveCompany, liveSlot, 'jp');
              const viIntroText = buildAnonymousJobPostText(liveCompany, liveSlot, 'vi');
              const anonCodeBadge = formatAnonymousJobCodeBadge(liveCompany, liveSlot);
              const activeTargetPerson =
                (previewTargetCandidateId &&
                  allPeopleCombined.find((p) => p.id === previewTargetCandidateId)) ||
                modalPerson ||
                null;

              const logSendHistoryIfSelected = () => {
                if (!activeTargetPerson) return;
                const isSchoolTarget = Boolean(
                  activeTargetPerson._isSchool || activeTargetPerson.channel === 'school'
                );
                recordCandidateJobHistory(
                  activeTargetPerson.id,
                  isSchoolTarget,
                  liveCompany,
                  liveSlot,
                  'sent'
                );
              };

              return (
                <div className="space-y-3 text-xs">
                  <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-indigo-200 bg-indigo-50/70 px-3 py-2">
                    <div className="flex items-center gap-2">
                      {previewEditingCode ? (
                        <div className="inline-flex items-center gap-1">
                          <input
                            type="text"
                            autoFocus
                            value={previewEditingCode.value}
                            placeholder="078 / LTC8"
                            onChange={(e) =>
                              setPreviewEditingCode({ value: e.target.value })
                            }
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                handleSaveSlotJobCode(
                                  liveCompany.id,
                                  liveSlot.slotId,
                                  previewEditingCode.value
                                );
                                setPreviewEditingCode(null);
                              } else if (e.key === 'Escape') {
                                setPreviewEditingCode(null);
                              }
                            }}
                            className="w-24 rounded border border-indigo-500 bg-white px-2 py-0.5 font-mono text-[11px] font-bold text-indigo-950 outline-none"
                          />
                          <button
                            type="button"
                            onClick={() => {
                              handleSaveSlotJobCode(
                                liveCompany.id,
                                liveSlot.slotId,
                                previewEditingCode.value
                              );
                              setPreviewEditingCode(null);
                            }}
                            className="rounded bg-indigo-600 px-2 py-0.5 text-[10px] font-bold text-white hover:bg-indigo-700 cursor-pointer"
                          >
                            {uiLang === 'jp' ? '保存' : 'Lưu'}
                          </button>
                          <button
                            type="button"
                            onClick={() => setPreviewEditingCode(null)}
                            className="rounded bg-slate-200 px-1.5 py-0.5 text-[10px] font-semibold text-slate-700 hover:bg-slate-300 cursor-pointer"
                          >
                            ✕
                          </button>
                        </div>
                      ) : (
                        <button
                          type="button"
                          title={
                            uiLang === 'jp'
                              ? 'クリックして求人番号を編集'
                              : 'Bấm để sửa mã đơn'
                          }
                          onClick={() =>
                            setPreviewEditingCode({
                              value: anonCodeBadge.replace(/^#+/, ''),
                            })
                          }
                          className="group inline-flex items-center gap-1 rounded bg-indigo-600 px-2 py-0.5 font-mono text-[11px] font-bold text-white hover:bg-indigo-700 cursor-pointer"
                        >
                          <span>{anonCodeBadge}</span>
                          <span className="text-[10px] opacity-80 group-hover:opacity-100">
                            ✎
                          </span>
                        </button>
                      )}
                      <span className="font-semibold text-indigo-950">
                        {uiLang === 'jp'
                          ? '送信履歴を記録する求職者（コピー時に自動保存）'
                          : 'Ghi lịch sử gửi cho ứng viên (Tự động lưu khi Copy)'}
                      </span>
                    </div>
                    <select
                      value={activeTargetPerson?.id || ''}
                      onChange={(e) => setPreviewTargetCandidateId(e.target.value)}
                      className="min-w-[200px] max-w-[280px] rounded-md border border-indigo-200 bg-white px-2.5 py-1 text-xs font-medium text-[#0F172A] focus:border-indigo-500 focus:outline-none"
                    >
                      <option value="">
                        {uiLang === 'jp'
                          ? '— 選択しない（プレビューコピーのみ）—'
                          : '— Không gắn ứng viên (Chỉ copy mẫu) —'}
                      </option>
                      {allPeopleCombined.map((cand) => (
                        <option key={cand.id} value={cand.id}>
                          {getCandidateDisplayName(cand, uiLang)}
                        </option>
                      ))}
                    </select>
                  </div>

                  <div className="rounded-lg border border-emerald-200 bg-emerald-50/50 p-3">
                    <div className="mb-1.5 flex items-center justify-between">
                      <span className="font-bold text-emerald-900">
                        {uiLang === 'jp'
                          ? 'ベトナム語紹介文（匿名）'
                          : 'Bản tóm tắt Tiếng Việt (Ẩn danh)'}
                      </span>
                      <button
                        type="button"
                        onClick={async () => {
                          const ok = await copyTextSafely(viIntroText);
                          if (ok) logSendHistoryIfSelected();
                          showToast(
                            ok
                              ? uiLang === 'jp'
                                ? `📋 ベトナム語紹介文 (${anonCodeBadge}) をコピーしました`
                                : `📋 Đã sao chép bản Tiếng Việt (${anonCodeBadge})`
                              : t.toasts.copyFailed
                          );
                        }}
                        className="rounded-md bg-[#16A34A] px-3 py-1 text-[11px] font-semibold text-white hover:bg-[#15803D] cursor-pointer"
                      >
                        {uiLang === 'jp' ? 'ベトナム語コピー' : 'Sao chép Tiếng Việt'}
                      </button>
                    </div>
                    <pre className="whitespace-pre-wrap font-sans leading-relaxed text-[#334155]">
                      {viIntroText}
                    </pre>
                  </div>

                  <div className="rounded-lg border border-sky-200 bg-sky-50/50 p-3">
                    <div className="mb-1.5 flex items-center justify-between">
                      <span className="font-bold text-sky-900">
                        {uiLang === 'jp'
                          ? '日本語紹介文（匿名）'
                          : 'Bản tóm tắt Tiếng Nhật (Ẩn danh)'}
                      </span>
                      <button
                        type="button"
                        onClick={async () => {
                          const ok = await copyTextSafely(jpIntroText);
                          if (ok) logSendHistoryIfSelected();
                          showToast(
                            ok
                              ? uiLang === 'jp'
                                ? `📋 日本語紹介文 (${anonCodeBadge}) をコピーしました`
                                : `📋 Đã sao chép bản Tiếng Nhật (${anonCodeBadge})`
                              : t.toasts.copyFailed
                          );
                        }}
                        className="rounded-md bg-sky-600 px-3 py-1 text-[11px] font-semibold text-white hover:bg-sky-700 cursor-pointer"
                      >
                        {uiLang === 'jp' ? '日本語コピー' : 'Sao chép Tiếng Nhật'}
                      </button>
                    </div>
                    <pre className="whitespace-pre-wrap font-sans leading-relaxed text-[#334155]">
                      {jpIntroText}
                    </pre>
                  </div>
                </div>
              );
            })()}
          </div>
        </div>
      )}

      {/* MODAL 5B: FB RECRUIT POST PREVIEW & DIRECT EDIT MODAL */}
      {fbPostPreviewModal && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-[#E2E8F0] bg-white text-[#0F172A] shadow-2xl">
            <div className="flex items-start justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5">
              <div>
                <h3 className="text-base font-bold text-[#0F172A]">
                  👁️{' '}
                  {uiLang === 'jp'
                    ? 'FB募集投稿文プレビュー・直接編集'
                    : 'Xem trước & Chỉnh sửa bài đăng FB'}
                </h3>
                <div className="mt-0.5 text-[11px] text-[#475569]">
                  {formatAnonymousJobCodeBadge(fbPostPreviewModal.company, fbPostPreviewModal.slot)} ·{' '}
                  {fbPostPreviewModal.company.companyName} ·{' '}
                  {formatPublicArea(fbPostPreviewModal.slot.area) || fbPostPreviewModal.slot.area || '全国'}
                </div>
              </div>
              <button
                type="button"
                onClick={() => setFbPostPreviewModal(null)}
                className="rounded-lg bg-slate-200 px-3 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-300 cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            <div className="flex-1 space-y-3 overflow-y-auto p-5 text-xs">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-1.5">
                  {(
                    [
                      { id: 'vi', label: '🇻🇳 Tiếng Việt' },
                      { id: 'jp', label: '🇯🇵 Tiếng Nhật' },
                      { id: 'en', label: '🇬🇧 Tiếng Anh' },
                      { id: 'mm', label: '🇲🇲 Tiếng Myanmar' },
                    ] as const
                  ).map((langOpt) => (
                    <button
                      key={langOpt.id}
                      type="button"
                      onClick={() =>
                        setFbPostPreviewModal((prev) =>
                          prev
                            ? {
                                ...prev,
                                lang: langOpt.id,
                                text: buildFbJobRecruitPostCopy(
                                  prev.company,
                                  prev.slot,
                                  langOpt.id
                                ),
                              }
                            : null
                        )
                      }
                      className={`rounded-md border px-2.5 py-1.5 text-[11px] font-bold transition-colors cursor-pointer ${
                        fbPostPreviewModal.lang === langOpt.id
                          ? 'border-indigo-600 bg-indigo-600 text-white'
                          : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#334155] hover:border-indigo-300 hover:bg-indigo-50'
                      }`}
                    >
                      {langOpt.label}
                    </button>
                  ))}
                </div>
                <button
                  type="button"
                  onClick={() =>
                    setFbPostPreviewModal((prev) =>
                      prev
                        ? {
                            ...prev,
                            text: buildFbJobRecruitPostCopy(prev.company, prev.slot, prev.lang),
                          }
                        : null
                    )
                  }
                  className="rounded border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
                >
                  🔄 {uiLang === 'jp' ? 'テンプレートに戻す' : 'Khôi phục mẫu gốc'}
                </button>
              </div>

              <textarea
                rows={15}
                value={fbPostPreviewModal.text}
                onChange={(e) =>
                  setFbPostPreviewModal((prev) =>
                    prev ? { ...prev, text: e.target.value } : null
                  )
                }
                className="w-full rounded-lg border border-[#CBD5E1] bg-white p-3 font-sans text-xs leading-relaxed text-[#0F172A] focus:border-indigo-500 focus:outline-none"
              />
            </div>

            <div className="flex flex-wrap items-center justify-end gap-2 border-t border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3">
              <button
                type="button"
                onClick={() => setFbPostPreviewModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-100 cursor-pointer"
              >
                {t.close}
              </button>
              <button
                type="button"
                onClick={async () => {
                  const ok = await copyTextSafely(fbPostPreviewModal.text);
                  showToast(
                    ok
                      ? uiLang === 'jp'
                        ? '📋 投稿文をコピーしました'
                        : '📋 Đã sao chép nội dung bài đăng FB'
                      : t.toasts.copyFailed
                  );
                }}
                className="rounded-md border border-sky-300 bg-sky-50 px-3 py-1.5 text-xs font-bold text-sky-800 hover:bg-sky-100 cursor-pointer"
              >
                📋 {uiLang === 'jp' ? 'コピーのみ' : 'Chỉ sao chép'}
              </button>
              <button
                type="button"
                onClick={async () => {
                  const ok = await copyTextSafely(fbPostPreviewModal.text);
                  handleMarkKyujinFbPosted(
                    fbPostPreviewModal.company.id,
                    fbPostPreviewModal.slot.slotId
                  );
                  setFbPostPreviewModal(null);
                  if (!ok) {
                    showToast(t.toasts.copyFailed);
                  }
                }}
                className="rounded-md bg-[#16A34A] px-4 py-1.5 text-xs font-bold text-white hover:bg-[#15803D] cursor-pointer"
              >
                📋 コピーして投稿済みにする
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 6: PT PARTNER EDIT / CREATE */}
      {ptModal && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[90vh] w-full max-w-lg overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2">
              <h3 className="text-base font-bold text-[#0F172A]">
                {ptModal.isNew
                  ? uiLang === 'jp'
                    ? '＋ 新規PT提携先登録'
                    : '+ Thêm đối tác PT mới'
                  : uiLang === 'jp'
                  ? 'PT提携先編集'
                  : 'Chỉnh sửa đối tác PT'}
              </h3>
              <button
                type="button"
                onClick={() => setPtModal(null)}
                className="rounded-lg bg-slate-100 px-3 py-1 font-semibold text-slate-700 hover:bg-slate-200 cursor-pointer"
              >
                {t.close}
              </button>
            </div>
            <div className="space-y-2.5">
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? 'PT団体・企業名 *' : 'Tên tổ chức / Công ty PT *'}
                </label>
                <input
                  type="text"
                  value={ptModal.data.partnerName}
                  onChange={(e) =>
                    setPtModal({
                      ...ptModal,
                      data: { ...ptModal.data, partnerName: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="mb-1 block font-semibold">
                    {uiLang === 'jp' ? '担当者名' : 'Người phụ trách'}
                  </label>
                  <input
                    type="text"
                    value={ptModal.data.contactPerson}
                    onChange={(e) =>
                      setPtModal({
                        ...ptModal,
                        data: { ...ptModal.data, contactPerson: e.target.value },
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold">
                    {uiLang === 'jp' ? '提携ステータス' : 'Trạng thái hợp tác'}
                  </label>
                  <select
                    value={ptModal.data.status}
                    onChange={(e) =>
                      setPtModal({
                        ...ptModal,
                        data: { ...ptModal.data, status: e.target.value },
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5"
                  >
                    <option value="提携中（稼働）">提携中（稼働）</option>
                    <option value="条件調整中">条件調整中</option>
                    <option value="休止・保留">休止・保留</option>
                  </select>
                </div>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="mb-1 block font-semibold">
                    {uiLang === 'jp' ? '電話番号' : 'Số điện thoại'}
                  </label>
                  <input
                    type="text"
                    value={ptModal.data.phone}
                    onChange={(e) =>
                      setPtModal({
                        ...ptModal,
                        data: { ...ptModal.data, phone: e.target.value },
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold">Email</label>
                  <input
                    type="text"
                    value={ptModal.data.email}
                    onChange={(e) =>
                      setPtModal({
                        ...ptModal,
                        data: { ...ptModal.data, email: e.target.value },
                      })
                    }
                    className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                  />
                </div>
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '得意分野' : 'Ngành thế mạnh'}
                </label>
                <input
                  type="text"
                  value={ptModal.data.specialty}
                  onChange={(e) =>
                    setPtModal({
                      ...ptModal,
                      data: { ...ptModal.data, specialty: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '契約・紹介シェア条件' : 'Điều kiện hợp tác / Hoa hồng'}
                </label>
                <input
                  type="text"
                  value={ptModal.data.commissionTerms}
                  onChange={(e) =>
                    setPtModal({
                      ...ptModal,
                      data: { ...ptModal.data, commissionTerms: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold">
                  {uiLang === 'jp' ? '備考メモ' : 'Ghi chú'}
                </label>
                <textarea
                  rows={2}
                  value={ptModal.data.memo}
                  onChange={(e) =>
                    setPtModal({
                      ...ptModal,
                      data: { ...ptModal.data, memo: e.target.value },
                    })
                  }
                  className="w-full rounded-lg border border-slate-300 p-2"
                />
              </div>
            </div>
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setPtModal(null)}
                className="rounded-lg border border-slate-300 px-4 py-2 font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                onClick={() => {
                  if (!ptModal.data.partnerName.trim()) {
                    showToast(
                      uiLang === 'jp'
                        ? '⚠️ PT団体名を入力してください'
                        : '⚠️ Vui lòng nhập tên đối tác PT'
                    );
                    return;
                  }
                  if (ptModal.isNew) {
                    setPtPartners((prev) => [ptModal.data, ...prev]);
                  } else {
                    setPtPartners((prev) =>
                      prev.map((x) => (x.id === ptModal.data.id ? ptModal.data : x))
                    );
                  }
                  setPtModal(null);
                  showToast(
                    uiLang === 'jp'
                      ? '✅ PT提携先を保存しました'
                      : '✅ Đã lưu thông tin đối tác PT'
                  );
                }}
                className="rounded-lg bg-[#16A34A] px-4 py-2 font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {t.save}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 7: CUSTOM CONFIRMATION DIALOG */}
      {confirmDialog && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="w-full max-w-md rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <h4 className="text-base font-bold text-[#0F172A]">{confirmDialog.title}</h4>
            <p className="mt-2 whitespace-pre-line text-xs leading-relaxed text-[#64748B]">
              {confirmDialog.message}
            </p>
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => {
                  confirmDialog.onCancel?.();
                  setConfirmDialog(null);
                }}
                className="rounded-md border border-[#E2E8F0] bg-white px-4 py-2 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] hover:text-[#0F172A] cursor-pointer"
              >
                {confirmDialog.cancelLabel || t.cancel}
              </button>
              <button
                type="button"
                onClick={confirmDialog.onConfirm}
                className={`rounded-md px-4 py-2 text-xs font-semibold cursor-pointer ${
                  confirmDialog.tone === 'accent'
                    ? 'bg-[#16A34A] text-white hover:bg-[#15803D]'
                    : 'bg-rose-600 text-white hover:bg-rose-700'
                }`}
              >
                {confirmDialog.confirmLabel ||
                  (uiLang === 'jp' ? '削除を実行する' : 'Xác nhận xóa')}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 8: FACEBOOK MESSENGER CONNECTION MODAL */}
      {messengerLinkModalOpen && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[90vh] w-full max-w-xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-6 text-xs text-[#0F172A] shadow-2xl">
            <div className="mb-4 flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <div className="flex items-center gap-2.5">
                <div className="flex h-8 w-8 items-center justify-center rounded-lg border border-sky-200 bg-sky-50 text-sky-700">
                  <Link2 className="h-4 w-4" aria-hidden="true" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-[#0F172A]">{t.linkMessenger}</h3>
                  <p className="text-[11px] text-[#64748B]">
                    {uiLang === 'jp'
                      ? 'FanpageとMeta Messenger Webhookを連携して自動登録します'
                      : 'Kết nối Fanpage & Meta Messenger Webhook tự động nhận hồ sơ ứng viên'}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setMessengerLinkModalOpen(false)}
                className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1.5 text-xs font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            {/* Connection Status Grid */}
            <div className="mb-4 grid grid-cols-3 gap-2">
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="font-mono text-[10px] uppercase text-[#64748B]">Webhook</div>
                <div className="mt-1 font-mono text-xs font-bold text-emerald-700">
                  {t.readyBadge}
                </div>
              </div>
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="font-mono text-[10px] uppercase text-[#64748B]">Verify Token</div>
                <div
                  className={`mt-1 font-mono text-xs font-bold ${
                    webhookStatus?.hasVerifyToken ? 'text-emerald-700' : 'text-sky-700'
                  }`}
                >
                  {webhookStatus?.hasVerifyToken ? 'Configured' : 'Optional'}
                </div>
              </div>
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="font-mono text-[10px] uppercase text-[#64748B]">App Secret</div>
                <div
                  className={`mt-1 font-mono text-xs font-bold ${
                    webhookStatus?.hasAppSecret ? 'text-emerald-700' : 'text-sky-700'
                  }`}
                >
                  {webhookStatus?.hasAppSecret ? 'HMAC Active' : 'Optional'}
                </div>
              </div>
            </div>

            {/* Webhook Callback URL */}
            <div className="mb-4 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-4">
              <label className="mb-1.5 block font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                Callback URL (Meta Developers &rarr; Messenger &rarr; Webhooks)
              </label>
              <div className="flex flex-wrap gap-2">
                <input
                  type="text"
                  readOnly
                  value={sharedMessengerWebhookUrl || liveMessengerWebhookUrl}
                  aria-label="Callback URL Messenger Webhook"
                  className="min-w-[240px] flex-1 rounded-md border border-[#E2E8F0] bg-white px-3 py-2 font-mono text-[11px] text-[#0F172A]"
                />
                <button
                  type="button"
                  onClick={() => {
                    const target = sharedMessengerWebhookUrl || liveMessengerWebhookUrl;
                    copyTextSafely(target);
                    showToast(`📋 ${target}`);
                  }}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
                >
                  <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                  {t.copyUrl}
                </button>
              </div>
              {sharedMessengerWebhookUrl && (
                <div className="mt-2 rounded border border-amber-300 bg-amber-50 px-3 py-2 text-[11px] leading-relaxed text-amber-900">
                  <strong>{uiLang === 'jp' ? 'ご注意:' : 'Lưu ý quan trọng:'}</strong>{' '}
                  {uiLang === 'jp'
                    ? 'Meta Developersから呼び出すにはShare / PublishしたURL（/api/webhooks/messenger）をご利用ください。'
                    : 'Để Meta Developers gọi Webhook từ bên ngoài, hãy dùng URL sau khi Share / Publish có đuôi /api/webhooks/messenger ở trên.'}
                </div>
              )}
              <p className="mt-2 text-[11px] leading-relaxed text-[#64748B]">
                {uiLang === 'jp'
                  ? 'Webhookイベント：messages、messaging_postbacks を有効にしてください。'
                  : 'Bật 2 trường đăng ký webhook: messages và messaging_postbacks.'}
              </p>
            </div>

            {/* Fanpage Messenger Quick Link */}
            <div className="mb-2 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-4">
              <label className="mb-1.5 block font-mono text-[10px] font-semibold uppercase tracking-wider text-[#64748B]">
                {uiLang === 'jp'
                  ? 'Fanpage Messengerリンク (m.me / Page ID)'
                  : 'Liên kết Fanpage Messenger (m.me / Page ID / Facebook URL)'}
              </label>
              <div className="flex flex-wrap gap-2">
                <input
                  type="text"
                  value={fbPageLinkDraft}
                  onChange={(e) => setFbPageLinkDraft(e.target.value)}
                  placeholder="VD: tokuteicareer hoặc https://m.me/tokuteicareer"
                  className="min-w-[220px] flex-1 rounded-md border border-[#E2E8F0] bg-white px-3 py-2 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-sky-500 focus:outline-none"
                />
                <button
                  type="button"
                  onClick={handleSaveFbPageLink}
                  className="rounded-md bg-sky-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-sky-700 cursor-pointer"
                >
                  {t.save}
                </button>
              </div>

              <div className="mt-3 flex flex-wrap gap-2">
                {fbPageLink && (
                  <a
                    href={fbPageLink}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1.5 rounded-md border border-sky-200 bg-sky-50 px-3 py-1.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-100"
                  >
                    <MessageCircle className="h-3.5 w-3.5" aria-hidden="true" />
                    {t.openPage}
                  </a>
                )}
                <a
                  href="https://business.facebook.com/latest/inbox/all"
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-[11px] font-semibold text-[#0F172A] hover:border-sky-300"
                >
                  <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                  Meta Business Inbox
                </a>
                <a
                  href="https://developers.facebook.com/apps/"
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-[11px] font-semibold text-[#0F172A] hover:border-emerald-300"
                >
                  <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                  Meta Developers
                </a>
                <button
                  type="button"
                  disabled={isTestingWebhook}
                  onClick={() => void handleTestMessengerWebhook()}
                  className="inline-flex items-center gap-1.5 rounded-md border border-sky-200 bg-sky-50 px-3 py-1.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 disabled:opacity-50 cursor-pointer"
                >
                  <MessageCircle className="h-3.5 w-3.5" aria-hidden="true" />
                  {isTestingWebhook
                    ? uiLang === 'jp'
                      ? 'テスト中...'
                      : 'Đang thử nghiệm...'
                    : uiLang === 'jp'
                    ? '受信テスト'
                    : 'Thử nhận tin nhắn Messenger'}
                </button>
                <button
                  type="button"
                  disabled={isRefreshingSql}
                  onClick={() => void refreshCrmFromSql(false)}
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-[11px] font-semibold text-emerald-700 hover:border-emerald-300 disabled:opacity-50 cursor-pointer"
                >
                  <RefreshCw
                    className={`h-3.5 w-3.5 ${isRefreshingSql ? 'animate-spin' : ''}`}
                    aria-hidden="true"
                  />
                  {uiLang === 'jp' ? '新着メッセージを同期' : 'Đồng bộ tin nhắn mới'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 9: KYUJIN RAW TEXT PASTE MODAL */}
      {kyujinRawModalOpen && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <div className="flex items-center gap-2">
                <FileText className="h-4 w-4 text-[#16A34A]" aria-hidden="true" />
                <h3 className="text-base font-bold text-[#0F172A]">
                  {t.kyujin.pasteTextBtn}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setKyujinRawModalOpen(false)}
                className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1 text-xs font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
              >
                {t.close}
              </button>
            </div>
            <p className="mb-2 text-[11px] text-[#64748B]">
              {uiLang === 'jp'
                ? '求人情報テキストを貼り付けてください（複数件は空行または---で区切り）。業種・雇用形態・給与・経験要件を自動抽出します。'
                : 'Dán nội dung tuyển dụng (tiếng Nhật hoặc tiếng Việt, hỗ trợ nhiều đơn cách nhau bằng dòng trống hoặc ---). Hệ thống tự chia Lĩnh vực, Ngành nghề, Hình thức, lương và yêu cầu kinh nghiệm.'}
            </p>
            <textarea
              rows={9}
              value={kyujinRawText}
              onChange={(e) => setKyujinRawText(e.target.value)}
              placeholder={
                'VD:\nCông ty ABC - Tuyển Baito Konbini tại Tokyo (Shinjuku)\n時給: 1,250円 / 交通費支給 / 週3〜5日OK / N3 / 未経験OK...'
              }
              className="w-full rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3 text-xs text-[#0F172A] placeholder:text-[#94A3B8] focus:border-[#16A34A] focus:bg-white focus:outline-none"
            />
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setKyujinRawModalOpen(false)}
                className="rounded-md border border-[#E2E8F0] px-4 py-2 font-semibold text-[#64748B] hover:text-[#0F172A] cursor-pointer"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                disabled={isImportingKyujin}
                onClick={() => void handleImportKyujinRawText()}
                className="rounded-md bg-[#16A34A] px-4 py-2 font-semibold text-white hover:bg-[#15803D] disabled:opacity-60 cursor-pointer"
              >
                {isImportingKyujin
                  ? t.kyujin.analyzing
                  : uiLang === 'jp'
                  ? '抽出して求人登録'
                  : 'Bóc tách & Nhập Kyujin'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 10: RESIGNATION PAPERWORK REMINDER MODAL (FROM RIGHT SIDEBAR) */}
      {resignationReminderModal && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <h3 className="text-base font-bold text-[#0F172A]">
                {uiLang === 'jp'
                  ? '退職者書類提出リマインド文'
                  : 'Nhắn nhắc nộp giấy tờ nghỉ việc'}
                : {getResignationDisplayName(resignationReminderModal, uiLang)}
              </h3>
              <button
                type="button"
                onClick={() => setResignationReminderModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1 text-xs font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
              >
                {t.close}
              </button>
            </div>
            {(() => {
              const msgs = buildResignationReminderMessages(resignationReminderModal);
              return (
                <div className="space-y-3">
                  {[
                    { label: 'Tiếng Việt', text: msgs.vi },
                    { label: '日本語 (Tiếng Nhật)', text: msgs.jp },
                  ].map((item) => (
                    <div
                      key={item.label}
                      className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3"
                    >
                      <div className="mb-1.5 flex items-center justify-between">
                        <span className="font-semibold text-emerald-700">{item.label}</span>
                        <button
                          type="button"
                          onClick={async () => {
                            const ok = await copyTextSafely(item.text);
                            showToast(ok ? `📋 ${item.label}` : t.toasts.copyFailed);
                          }}
                          className="rounded bg-[#16A34A] px-3 py-1 text-[11px] font-semibold text-white hover:bg-[#15803D] cursor-pointer"
                        >
                          {t.copy}
                        </button>
                      </div>
                      <pre className="whitespace-pre-wrap font-sans leading-relaxed text-[#334155]">
                        {item.text}
                      </pre>
                    </div>
                  ))}
                </div>
              );
            })()}
          </div>
        </div>
      )}

      {/* MODAL 11: 1-CLICK GOOGLE CALENDAR TEMPLATE LINK MODAL (ZERO OAUTH / 403) */}
      {resignationCalendarModal && (
        <div className="fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/50 backdrop-blur-[1px] p-4">
          <div className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <div className="flex items-center gap-2">
                <Calendar className="h-4 w-4 text-sky-600" aria-hidden="true" />
                <h3 className="text-base font-bold text-[#0F172A]">
                  {resignationCalendarModal.mode === 'bulk'
                    ? uiLang === 'jp'
                      ? `${resignationCalendarModal.items.length}件の書類提出期限をGoogleカレンダーへ保存`
                      : `Lưu ${resignationCalendarModal.items.length} hạn giấy tờ lên Google Calendar`
                    : uiLang === 'jp'
                    ? '書類提出期限をGoogleカレンダーへ保存'
                    : 'Lưu hạn nộp giấy tờ lên Google Calendar'}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setResignationCalendarModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1 text-xs font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            <p className="mb-3 text-[11px] leading-relaxed text-[#64748B]">
              {uiLang === 'jp'
                ? 'タイトルと退職日3日前の提出期限（Asia/Tokyo）が入力済みです。下のボタンから直接Googleカレンダーへ登録できます。'
                : 'Đã điền sẵn tiêu đề và ngày Hạn nộp giấy tờ (trước ngày nghỉ việc 3 ngày) theo múi giờ Asia/Tokyo. Bấm nút bên dưới để lưu trực tiếp vào Google Calendar.'}
            </p>

            <div className="space-y-2.5">
              {resignationCalendarModal.items.map(({ record, draft, templateUrl }) => (
                <div
                  key={record.id}
                  className="flex flex-col gap-2 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3 sm:flex-row sm:items-center sm:justify-between"
                >
                  <div className="min-w-0 space-y-0.5">
                    <div className="font-semibold text-[#0F172A]">{draft.eventTitle}</div>
                    <div className="text-[11px] text-amber-800">
                      {draft.dateIso} (09:00–10:00 JST) ·{' '}
                      {'companyName' in record
                        ? record.companyName || (uiLang === 'jp' ? '企業未設定' : 'Chưa rõ công ty')
                        : getResignationCompanyLabel(record.previousCompany, uiLang)}
                    </div>
                  </div>
                  <a
                    href={templateUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex shrink-0 items-center justify-center gap-1.5 rounded-md bg-[#16A34A] px-3.5 py-2 text-[11px] font-semibold text-white hover:bg-[#15803D] whitespace-nowrap"
                  >
                    <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                    {t.syncCalendarBtn}
                  </a>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {/* Auto-collapsing Corner Reminder Banner for Urgent Resignation & Contract Change Deadlines */}
      {totalUrgentCornerCount > 0 &&
        dismissedUrgentBannerSig !== combinedUrgentBannerSig &&
        (isUrgentBannerCollapsed ? (
          <button
            type="button"
            onClick={() => setIsUrgentBannerCollapsed(false)}
            className="fixed bottom-20 right-5 z-40 inline-flex items-center gap-1.5 rounded-full border border-rose-300 bg-white px-3.5 py-2 text-xs font-bold text-rose-700 shadow-lg hover:bg-rose-50 cursor-pointer print:hidden"
          >
            <Bell className="h-3.5 w-3.5 text-rose-600" aria-hidden="true" />
            <span>
              {uiLang === 'jp'
                ? `🔔 期限リマインド (${totalUrgentCornerCount})`
                : `🔔 Nhắc hạn (${totalUrgentCornerCount})`}
            </span>
          </button>
        ) : (
          <div className="fixed bottom-20 right-5 z-40 w-[calc(100vw-2.5rem)] max-w-sm rounded-xl border border-rose-200 bg-white p-3.5 text-xs text-[#0F172A] shadow-xl print:hidden">
            <div className="mb-2 flex items-start justify-between gap-2">
              <div className="flex items-center gap-1.5 font-bold text-rose-700">
                <AlertTriangle className="h-4 w-4 shrink-0 text-rose-600" aria-hidden="true" />
                <span>
                  {uiLang === 'jp'
                    ? `書類の提出期限リマインド (${totalUrgentCornerCount}件)`
                    : `Nhắc hạn nộp giấy tờ gấp (${totalUrgentCornerCount} hồ sơ)`}
                </span>
              </div>
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  onClick={() => setIsUrgentBannerCollapsed(true)}
                  title={uiLang === 'jp' ? '折りたたむ' : 'Thu gọn'}
                  className="rounded px-1.5 py-0.5 text-[10px] font-semibold text-[#64748B] hover:bg-slate-100 hover:text-[#0F172A] cursor-pointer"
                >
                  ▾
                </button>
                <button
                  type="button"
                  aria-label={t.close}
                  onClick={() => setDismissedUrgentBannerSig(combinedUrgentBannerSig)}
                  className="rounded p-0.5 text-[#64748B] hover:bg-slate-100 hover:text-[#0F172A] cursor-pointer"
                >
                  <X className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
              </div>
            </div>
            <div className="space-y-1.5 max-h-52 overflow-y-auto pr-0.5">
              {urgentResignationAlerts.slice(0, 3).map(({ record, assessment }) => (
                <div
                  key={`toast_resig_${record.id}`}
                  className="rounded border border-rose-200 bg-rose-50 px-2.5 py-1.5"
                >
                  <div className="font-semibold text-[#0F172A]">
                    {getResignationDisplayName(record, uiLang)}
                  </div>
                  <div className="text-[11px] text-rose-700">{assessment.label}</div>
                </div>
              ))}
              {urgentContractChangeAlerts.slice(0, 3).map(({ record, assessment }) => (
                <div
                  key={`toast_cc_${record.id}`}
                  className="rounded border border-indigo-200 bg-indigo-50 px-2.5 py-1.5"
                >
                  <div className="font-semibold text-[#0F172A]">
                    [3-1-1 / 1-6] {record.fullName || record.fbName || '-'}
                  </div>
                  <div className="text-[11px] text-indigo-800">{assessment.label}</div>
                </div>
              ))}
            </div>
            <div className="mt-2.5 flex flex-wrap items-center gap-1.5">
              {urgentResignationAlerts.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setViewMode('workspace');
                    setActiveTab('resignation');
                  }}
                  className="flex-1 rounded-md bg-rose-600 px-2.5 py-1.5 text-[11px] font-semibold text-white hover:bg-rose-700 cursor-pointer"
                >
                  {urgentContractChangeAlerts.length > 0
                    ? uiLang === 'jp'
                      ? '退職者管理'
                      : 'Nghỉ việc'
                    : t.viewAndHandleNow}
                </button>
              )}
              {urgentContractChangeAlerts.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setViewMode('workspace');
                    setActiveTab('contract_change');
                  }}
                  className="flex-1 rounded-md bg-indigo-600 px-2.5 py-1.5 text-[11px] font-semibold text-white hover:bg-indigo-700 cursor-pointer"
                >
                  {uiLang === 'jp' ? '契約変更 (3-1-1)' : 'Đổi HĐ (3-1-1)'}
                </button>
              )}
              {notificationPermission === 'default' && (
                <button
                  type="button"
                  onClick={() => void handleRequestBrowserNotifications()}
                  className="inline-flex items-center gap-1 rounded-md border border-amber-300 bg-amber-50 px-2.5 py-1.5 text-[11px] font-semibold text-amber-800 hover:bg-amber-100 cursor-pointer"
                >
                  <Bell className="h-3 w-3" aria-hidden="true" />
                  {t.enableNotify}
                </button>
              )}
            </div>
          </div>
        ))}

      {/* Floating Chatbot Launcher Button */}
      {!chatbotOpen && (
        <button
          type="button"
          onClick={() => setChatbotOpen(true)}
          aria-label={t.aiAssistant}
          className="fixed bottom-5 right-5 z-40 inline-flex items-center gap-2 rounded-full bg-[#16A34A] px-4 py-3 text-xs font-semibold text-white shadow-lg transition-transform hover:scale-[1.02] hover:bg-[#15803D] cursor-pointer print:hidden"
        >
          <MessageSquareText className="h-4 w-4" aria-hidden="true" />
          {t.aiAssistant}
        </button>
      )}

      {/* RIGHT SIDE DRAWER FOR CANDIDATE DETAILS */}
      {(() => {
        const drawerPerson = drawerCandidateId
          ? allPeopleCombined.find((p) => p.id === drawerCandidateId) || null
          : null;
        if (!drawerPerson) return null;
        const drawerDisplayName = getCandidateDisplayName(drawerPerson, uiLang);
        return (
          <div className="fixed inset-0 z-50 flex justify-end bg-slate-900/35 backdrop-blur-[1px]">
            <div
              className="flex-1"
              onClick={() => setDrawerCandidateId(null)}
              aria-hidden="true"
            />
            <aside className="relative flex h-full w-full max-w-3xl flex-col border-l border-[#E2E8F0] bg-[#F8FAFC] shadow-2xl">
              <div className="flex items-center justify-between gap-3 border-b border-[#E2E8F0] bg-white px-5 py-3.5">
                <div className="min-w-0">
                  <div className="font-mono text-[10px] font-semibold uppercase tracking-wider text-emerald-700">
                    {t.drawer.title}
                  </div>
                  <h3 className="truncate text-base font-bold text-[#0F172A]">
                    {drawerDisplayName}
                  </h3>
                </div>
                <button
                  type="button"
                  onClick={() => setDrawerCandidateId(null)}
                  className="inline-flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] hover:text-[#0F172A] cursor-pointer"
                >
                  <X className="h-3.5 w-3.5" aria-hidden="true" />
                  {t.close}
                </button>
              </div>
              <div className="flex-1 overflow-y-auto p-4 sm:p-5">
                {renderCandidateCard(drawerPerson)}
              </div>
            </aside>
          </div>
        );
      })()}

      {/* MODAL: NAITEI / VISA SCHEDULE PROMPT */}
      {naiteiPromptModal && (
        <div className="fixed inset-0 z-[60] flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-md rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <h3 className="text-base font-bold text-[#0F172A]">{t.naiteiModal.title}</h3>
            <p className="mt-1 text-xs leading-relaxed text-[#64748B]">
              {naiteiPromptModal.candidateName} ({naiteiPromptModal.targetStatus}) —{' '}
              {t.naiteiModal.subtitle}
            </p>
            <div className="mt-4 space-y-3 text-xs">
              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {t.naiteiModal.companyLabel}
                </label>
                <input
                  type="text"
                  placeholder={t.naiteiModal.companyPlaceholder}
                  value={naiteiPromptModal.naiteiCompany}
                  onChange={(e) =>
                    setNaiteiPromptModal({
                      ...naiteiPromptModal,
                      naiteiCompany: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {uiLang === 'jp'
                    ? '内定応諾日（KPI月次集計の基準日）'
                    : 'Ngày đồng ý nhận Naitei (Mốc tính điểm KPI)'}
                </label>
                <input
                  type="date"
                  value={naiteiPromptModal.naiteiAcceptedDate}
                  onChange={(e) =>
                    setNaiteiPromptModal({
                      ...naiteiPromptModal,
                      naiteiAcceptedDate: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] tabular-nums focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {t.naiteiModal.joinDateLabel}
                </label>
                <input
                  type="date"
                  value={naiteiPromptModal.expectedJoinDate}
                  onChange={(e) =>
                    setNaiteiPromptModal({
                      ...naiteiPromptModal,
                      expectedJoinDate: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] tabular-nums focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {t.naiteiModal.visaDeadlineLabel}
                </label>
                <input
                  type="date"
                  value={naiteiPromptModal.visaSubmissionDeadline}
                  onChange={(e) =>
                    setNaiteiPromptModal({
                      ...naiteiPromptModal,
                      visaSubmissionDeadline: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] tabular-nums focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setNaiteiPromptModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-white px-3.5 py-2 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                onClick={handleConfirmNaiteiPrompt}
                className="rounded-md bg-[#16A34A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {t.naiteiModal.confirmBtn}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: JITAI / FAIL REASON PROMPT */}
      {jitaiPromptModal && (
        <div className="fixed inset-0 z-[60] flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-md rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <h3 className="text-base font-bold text-[#0F172A]">{t.jitaiModal.title}</h3>
            <p className="mt-1 text-xs leading-relaxed text-[#64748B]">
              {jitaiPromptModal.candidateName} ({jitaiPromptModal.targetStatus}) —{' '}
              {t.jitaiModal.subtitle}
            </p>
            {jitaiPromptModal.waitingDays !== null && jitaiPromptModal.waitingDays !== undefined && (
              <div
                className={`mt-2 rounded-md border px-2.5 py-1.5 text-[11px] font-semibold ${
                  jitaiPromptModal.waitingDays >= 7
                    ? 'border-rose-300 bg-rose-50 text-rose-800'
                    : 'border-slate-200 bg-[#F8FAFC] text-[#475569]'
                }`}
              >
                ⏱️{' '}
                {uiLang === 'jp'
                  ? `提案からの待機日数: ${jitaiPromptModal.waitingDays}日${
                      jitaiPromptModal.waitingDays >= 7
                        ? '（7日以上経過のため日程調整長期化を自動選択）'
                        : ''
                    }`
                  : `Thời gian chờ từ lúc tiến cử: ${jitaiPromptModal.waitingDays} ngày${
                      jitaiPromptModal.waitingDays >= 7
                        ? ' (≥7 ngày chưa PV — tự động chọn sẵn lý do ngâm lịch)'
                        : ''
                    }`}
              </div>
            )}
            <div className="mt-3 flex flex-wrap gap-1.5">
              {JITAI_STANDARD_QUICK_REASONS.map((quickText) => {
                const isSelected = jitaiPromptModal.reason.trim() === quickText;
                return (
                  <button
                    key={quickText}
                    type="button"
                    onClick={() =>
                      setJitaiPromptModal({
                        ...jitaiPromptModal,
                        reason: quickText,
                      })
                    }
                    className={`rounded border px-2 py-1 text-[11px] font-semibold cursor-pointer ${
                      isSelected
                        ? 'border-rose-500 bg-rose-100 text-rose-900'
                        : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#334155] hover:border-rose-300 hover:bg-rose-50 hover:text-rose-700'
                    }`}
                  >
                    {quickText}
                  </button>
                );
              })}
            </div>
            <div className="mt-3 text-xs">
              <label className="mb-1 block font-semibold text-[#0F172A]">
                {t.jitaiModal.reasonLabel}
              </label>
              <textarea
                rows={3}
                placeholder={t.jitaiModal.placeholder}
                value={jitaiPromptModal.reason}
                onChange={(e) =>
                  setJitaiPromptModal({
                    ...jitaiPromptModal,
                    reason: e.target.value,
                  })
                }
                className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 text-[#0F172A] focus:border-rose-400 focus:bg-white focus:outline-none"
              />
            </div>
            <div className="mt-5 flex flex-wrap items-center justify-between gap-2">
              {PROPOSED_FAILED_STATUSES.includes(jitaiPromptModal.targetStatus) ? (
                <button
                  type="button"
                  onClick={() => {
                    const found = allPeopleCombined.find(
                      (p) => p.id === jitaiPromptModal.personId
                    );
                    if (found) {
                      setFailureNoticeModal({
                        ...found,
                        progressStatus: jitaiPromptModal.targetStatus,
                        declineReason:
                          jitaiPromptModal.reason.trim() || found.declineReason,
                      });
                    }
                  }}
                  className="rounded-md border border-rose-300 bg-rose-50 px-3 py-2 text-xs font-bold text-rose-800 hover:bg-rose-100 cursor-pointer"
                >
                  💬 不合格連絡作成
                </button>
              ) : (
                <span />
              )}
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setJitaiPromptModal(null)}
                  className="rounded-md border border-[#E2E8F0] bg-white px-3.5 py-2 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
                >
                  {t.cancel}
                </button>
                <button
                  type="button"
                  onClick={handleConfirmJitaiPrompt}
                  className="rounded-md bg-rose-600 px-4 py-2 text-xs font-semibold text-white hover:bg-rose-700 cursor-pointer"
                >
                  {t.jitaiModal.confirmBtn}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: KYUJIN CONDITION & NG EDITOR */}
      {kyujinConditionModal && (
        <div className="fixed inset-0 z-[60] flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-md rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <h3 className="text-base font-bold text-[#0F172A]">
              {kyujinConditionModal.companyName} — {t.kyujinConds.editNgBtn}
            </h3>
            <div className="mt-4 space-y-3 text-xs">
              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {uiLang === 'jp'
                    ? 'NG国籍（カンマ区切り・例: ネパール, ミャンマー）'
                    : 'Quốc tịch NG (cách nhau bằng dấu phẩy, VD: ネパール, ミャンマー)'}
                </label>
                <input
                  type="text"
                  placeholder="ネパール, インドネシア"
                  value={kyujinConditionModal.excludedNationalitiesText}
                  onChange={(e) =>
                    setKyujinConditionModal({
                      ...kyujinConditionModal,
                      excludedNationalitiesText: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>

              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {uiLang === 'jp' ? 'NG性別' : 'Giới tính NG'}
                </label>
                <div className="flex flex-wrap gap-3">
                  {(['男性', '女性'] as const).map((g) => {
                    const checked = kyujinConditionModal.excludedGenders.includes(g);
                    return (
                      <label key={g} className="inline-flex items-center gap-1.5 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={(e) => {
                            const next = e.target.checked
                              ? Array.from(new Set([...kyujinConditionModal.excludedGenders, g]))
                              : kyujinConditionModal.excludedGenders.filter((x) => x !== g);
                            setKyujinConditionModal({
                              ...kyujinConditionModal,
                              excludedGenders: next,
                            });
                          }}
                        />
                        <span className="font-medium text-[#0F172A]">{g}NG</span>
                      </label>
                    );
                  })}
                </div>
              </div>

              <div className="flex flex-wrap gap-4 pt-1">
                <label className="inline-flex items-center gap-1.5 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={kyujinConditionModal.requiresInJapan}
                    onChange={(e) =>
                      setKyujinConditionModal({
                        ...kyujinConditionModal,
                        requiresInJapan: e.target.checked,
                      })
                    }
                  />
                  <span className="font-medium text-[#0F172A]">
                    {uiLang === 'jp'
                      ? '日本国内在住限定（海外NG）'
                      : 'Chỉ tuyển trong nước Nhật (海外NG)'}
                  </span>
                </label>
                <label className="inline-flex items-center gap-1.5 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={kyujinConditionModal.requiresTokutei}
                    onChange={(e) =>
                      setKyujinConditionModal({
                        ...kyujinConditionModal,
                        requiresTokutei: e.target.checked,
                      })
                    }
                  />
                  <span className="font-medium text-[#0F172A]">
                    {uiLang === 'jp' ? '特定技能必須' : 'Yêu cầu Tokutei (特定技能)'}
                  </span>
                </label>
              </div>

              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {t.kyujinConds.requiredLabel}
                </label>
                <input
                  type="text"
                  value={kyujinConditionModal.extraRequiredText}
                  onChange={(e) =>
                    setKyujinConditionModal({
                      ...kyujinConditionModal,
                      extraRequiredText: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>

              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {t.kyujinConds.ngLabel}
                </label>
                <input
                  type="text"
                  value={kyujinConditionModal.extraNgText}
                  onChange={(e) =>
                    setKyujinConditionModal({
                      ...kyujinConditionModal,
                      extraNgText: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-rose-400 focus:bg-white focus:outline-none"
                />
              </div>
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setKyujinConditionModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-white px-3.5 py-2 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                onClick={handleSaveKyujinConditions}
                className="rounded-md bg-[#16A34A] px-4 py-2 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {t.save}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Candidate Nationality Audit Diff Modal */}
      {nationalityAuditModal && (
        <div className="fixed inset-0 z-[70] flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
          <div className="max-h-[85vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-xs text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <div>
                <h3 className="text-base font-bold text-[#0F172A]">
                  {uiLang === 'jp'
                    ? '🌐 国籍一括チェック・修正提案（確認後に反映）'
                    : '🌐 Kiểm tra & Đề xuất sửa Quốc tịch Ứng viên'}
                </h3>
                <p className="text-[11px] text-[#64748B]">
                  {uiLang === 'jp'
                    ? '氏名から自動判定した修正候補のみ表示しています（手動保護済みは除外）。'
                    : 'Chỉ hiển thị các hồ sơ có quốc tịch đề xuất khác hiện tại (đã bỏ qua hồ sơ bảo vệ thủ công).'}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setNationalityAuditModal(null)}
                className="rounded-lg bg-slate-100 px-3 py-1 font-semibold text-slate-700 hover:bg-slate-200 cursor-pointer"
              >
                {t.close}
              </button>
            </div>

            <div className="mb-2 flex items-center justify-between">
              <span className="font-mono text-[11px] font-semibold text-[#475569]">
                {nationalityAuditModal.selectedIds.length}/{nationalityAuditModal.items.length}{' '}
                {uiLang === 'jp' ? '件選択中' : 'đã chọn'}
              </span>
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() =>
                    setNationalityAuditModal({
                      ...nationalityAuditModal,
                      selectedIds: nationalityAuditModal.items.map((i) => i.id),
                    })
                  }
                  className="text-[11px] font-semibold text-emerald-700 underline cursor-pointer"
                >
                  {uiLang === 'jp' ? '全選択' : 'Chọn tất cả'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setNationalityAuditModal({
                      ...nationalityAuditModal,
                      selectedIds: [],
                    })
                  }
                  className="text-[11px] font-semibold text-slate-600 underline cursor-pointer"
                >
                  {uiLang === 'jp' ? '選択解除' : 'Bỏ chọn'}
                </button>
              </div>
            </div>

            <div className="max-h-80 space-y-1.5 overflow-y-auto pr-1">
              {nationalityAuditModal.items.map((item) => {
                const checked = nationalityAuditModal.selectedIds.includes(item.id);
                return (
                  <label
                    key={item.id}
                    className={`flex items-center justify-between gap-2 rounded-lg border px-3 py-2 cursor-pointer ${
                      checked
                        ? 'border-emerald-300 bg-emerald-50/50'
                        : 'border-[#E2E8F0] bg-white'
                    }`}
                  >
                    <div className="flex items-center gap-2 min-w-0">
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={(e) => {
                          const nextIds = e.target.checked
                            ? [...nationalityAuditModal.selectedIds, item.id]
                            : nationalityAuditModal.selectedIds.filter((id) => id !== item.id);
                          setNationalityAuditModal({
                            ...nationalityAuditModal,
                            selectedIds: nextIds,
                          });
                        }}
                      />
                      <div className="min-w-0">
                        <div className="truncate font-semibold text-[#0F172A]">
                          {item.name}
                          {item.fbName && item.fbName !== item.name ? ` (${item.fbName})` : ''}
                        </div>
                        <div className="truncate text-[10px] text-[#64748B]">{item.reason}</div>
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5 font-mono text-[11px] shrink-0">
                      <span className="rounded bg-slate-100 px-1.5 py-0.5 text-slate-600">
                        {item.currentNationality}
                      </span>
                      <span>→</span>
                      <span className="rounded bg-emerald-100 px-1.5 py-0.5 font-bold text-emerald-800">
                        {item.suggestedNationality}
                      </span>
                    </div>
                  </label>
                );
              })}
            </div>

            <div className="mt-4 flex justify-end gap-2 border-t border-[#E2E8F0] pt-3">
              <button
                type="button"
                onClick={() => setNationalityAuditModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-white px-3.5 py-2 font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                disabled={nationalityAuditModal.selectedIds.length === 0}
                onClick={handleConfirmCandidateNationalityAudit}
                className="rounded-md bg-[#16A34A] px-4 py-2 font-semibold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
              >
                {uiLang === 'jp'
                  ? `選択した ${nationalityAuditModal.selectedIds.length}件を修正する`
                  : `Áp dụng sửa ${nationalityAuditModal.selectedIds.length} hồ sơ`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Candidate Reply Pattern & Personality Diagnostic Modal */}
      {replyDiagCandidate && (
        <ReplyPersonalityModal
          isOpen={Boolean(replyDiagCandidate)}
          uiLang={uiLang}
          candidateName={getCandidateDisplayName(replyDiagCandidate.person, uiLang)}
          initialText={[replyDiagCandidate.person.negotiationLog, replyDiagCandidate.person.memo]
            .filter(Boolean)
            .join('\n')}
          existingInsight={replyDiagCandidate.person.replyPersonalityInsight}
          getIdToken={getFirebaseIdToken}
          onClose={() => setReplyDiagCandidate(null)}
          onSaveInsight={(insight: CandidateReplyInsight) => {
            const target = replyDiagCandidate;
            const nowIso = new Date().toISOString();
            const updater = (list: Candidate[]) =>
              list.map((p) =>
                p.id === target.person.id
                  ? { ...p, replyPersonalityInsight: insight, updatedAt: nowIso }
                  : p
              );
            if (target.isSchool) setSchoolStudents(updater);
            else setCandidates(updater);
            setReplyDiagCandidate(null);
          }}
          onNotify={(msg) => showToast(msg)}
        />
      )}

      {/* Nyukan 3-1-1号 & 1-6別紙 Modal triggered from Candidate Drawer (conditional mount) */}
      {drawerNyukanModal.isOpen && (
        <NyukanPaperworkModal
          isOpen={drawerNyukanModal.isOpen}
          onClose={() => setDrawerNyukanModal({ isOpen: false, candidate: null })}
          lang={uiLang}
          initialMode="3-1-1-and-1-6"
          initialCandidate={drawerNyukanModal.candidate}
          resignations={resignations}
          contractChanges={contractChanges}
          candidates={allPeopleCombined}
          companies={nyukanCompanyMasters}
          supportOrgs={nyukanSupportOrgs}
          onOpenCompanyMasterModal={() => setDrawerCompanyMasterOpen(true)}
          onMarkResignationComplete={handleMarkResignationsComplete}
          onMarkContractChangeComplete={handleMarkContractChangesComplete}
          getIdToken={getFirebaseIdToken}
          onNotify={(msg) => showToast(msg)}
        />
      )}

      {drawerCompanyMasterOpen && (
        <CompanyMasterModal
          isOpen={drawerCompanyMasterOpen}
          onClose={() => setDrawerCompanyMasterOpen(false)}
          lang={uiLang}
          companies={nyukanCompanyMasters}
          supportOrgs={nyukanSupportOrgs}
          onSaveCompanies={setNyukanCompanyMasters}
          onSaveSupportOrgs={setNyukanSupportOrgs}
          getIdToken={getFirebaseIdToken}
          onNotify={(msg) => showToast(msg)}
        />
      )}

      {/* QUICK JOB MATCH POPUP MODAL (TRIGGERED FROM 🎯 合致求人 X件 BADGE) */}
      {quickJobMatchPopup &&
        (() => {
          const targetPerson = allPeopleCombined.find(
            (p) => p.id === quickJobMatchPopup.personId
          );
          if (!targetPerson) return null;
          const isSchool = quickJobMatchPopup.isSchool;
          const matchEval = evaluateCandidateKyujinMatches(targetPerson, kyujins, uiLang);
          const proposedComp = getEffectiveProposedCompany(targetPerson);
          return (
            <div className="fixed inset-0 z-[70] flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
              <div className="max-h-[85vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-2xl">
                <div className="flex items-start justify-between gap-3 border-b border-[#E2E8F0] pb-3">
                  <div>
                    <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-emerald-700">
                      🎯 {uiLang === 'jp' ? '自動求人マッチング' : 'Gợi ý đơn hàng phù hợp'}
                    </div>
                    <h3 className="mt-0.5 text-base font-bold text-[#0F172A]">
                      {getCandidateDisplayName(targetPerson, uiLang)}
                    </h3>
                    <p className="mt-0.5 text-[11px] text-[#64748B]">
                      {uiLang === 'jp' ? '希望' : 'Nguyện vọng'}:{' '}
                      {targetPerson.desiredIndustry || '-'} · {targetPerson.desiredArea || '-'} ·{' '}
                      {targetPerson.jlpt || '要確認'}
                    </p>
                  </div>
                  <button
                    type="button"
                    onClick={() => setQuickJobMatchPopup(null)}
                    className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-1 text-xs font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
                  >
                    {t.close}
                  </button>
                </div>

                {matchEval.noticeMessage && (
                  <div className="mt-3 rounded-md border border-amber-200 bg-amber-50 px-3 py-2 text-[11px] font-medium text-amber-900">
                    {matchEval.noticeMessage}
                  </div>
                )}

                <div className="mt-3 space-y-2.5">
                  {matchEval.matches.map(({ score, reasons, company, slot }) => {
                    const isAlreadyProposedHere =
                      Boolean(proposedComp) &&
                      normalizeKyujinCompanyName(proposedComp).toLowerCase() ===
                        normalizeKyujinCompanyName(company.companyName).toLowerCase();
                    const areaLabel = formatPublicArea(slot.area || '') || slot.area || '-';
                    const salaryMeta = getKyujinSlotSalaryDisplayMeta(
                      slot,
                      slot.employmentType || company.employmentType || ''
                    );
                    return (
                      <div
                        key={`${company.id}_${slot.slotId}`}
                        className="flex flex-col gap-2 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3 sm:flex-row sm:items-center sm:justify-between"
                      >
                        <div className="min-w-0 flex-1">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="rounded bg-emerald-600 px-1.5 py-0.5 font-mono text-[10px] font-bold text-white tabular-nums">
                              {score}%
                            </span>
                            {slot.jobCode && (
                              <span className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10px] font-semibold text-slate-700">
                                #{String(slot.jobCode).replace(/^#+/, '')}
                              </span>
                            )}
                            <span className="font-bold text-xs text-[#0F172A]">
                              {company.companyName}
                            </span>
                            <span className="text-[11px] text-[#475569]">({areaLabel})</span>
                          </div>
                          <div className="mt-1 flex flex-wrap gap-1.5 text-[10px] text-[#475569]">
                            <span>{slot.industry || company.industry}</span>
                            {salaryMeta.displayValue ? (
                              <span>· 💰 {salaryMeta.displayValue}</span>
                            ) : null}
                            {slot.minJlpt ? <span>· 🗣️ {slot.minJlpt}</span> : null}
                            {slot.housingSupport ? <span>· 🏠 {slot.housingSupport}</span> : null}
                          </div>
                          {reasons.length > 0 && (
                            <div className="mt-1.5 flex flex-wrap gap-1">
                              {reasons.map((r, rIdx) => (
                                <span
                                  key={rIdx}
                                  className="rounded border border-emerald-200 bg-white px-1.5 py-0.5 text-[10px] font-medium text-emerald-800"
                                >
                                  {r}
                                </span>
                              ))}
                            </div>
                          )}
                        </div>
                        <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                          <button
                            type="button"
                            onClick={async () => {
                              const pitch = buildSingleJobCandidatePitch(
                                targetPerson,
                                company,
                                slot
                              );
                              const ok = await copyTextSafely(pitch.text);
                              if (ok) {
                                recordCandidateJobHistory(
                                  targetPerson.id,
                                  isSchool,
                                  company,
                                  slot,
                                  'sent'
                                );
                                handleMarkReplyQueueStatus(
                                  targetPerson,
                                  isSchool,
                                  'waiting_reply'
                                );
                              } else {
                                showToast(t.toasts.copyFailed);
                              }
                            }}
                            className="rounded-md border border-sky-300 bg-sky-50 px-2.5 py-1.5 text-xs font-bold text-sky-800 hover:bg-sky-100 whitespace-nowrap cursor-pointer"
                          >
                            📨 この求人を案内する（コピー）
                          </button>
                          <button
                            type="button"
                            disabled={isAlreadyProposedHere}
                            onClick={() => {
                              handleProposeCompanyToCandidate(
                                targetPerson,
                                isSchool,
                                company.companyName,
                                slot
                              );
                              setQuickJobMatchPopup(null);
                            }}
                            className={`rounded-md border px-3 py-1.5 text-xs font-bold whitespace-nowrap shrink-0 ${
                              isAlreadyProposedHere
                                ? 'border-emerald-200 bg-emerald-50 text-emerald-700 opacity-75 cursor-default'
                                : 'border-emerald-600 bg-emerald-600 text-white hover:bg-emerald-700 cursor-pointer'
                            }`}
                          >
                            {isAlreadyProposedHere
                              ? t.jobMatch.alreadyProposedTag
                              : 'この求人に提案する'}
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            </div>
          );
        })()}

      {/* EXAM / QUALIFICATION PAUSE REMINDER MODAL */}
      {examReminderPrompt && (
        <div className="fixed inset-0 z-[80] flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-md rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-2xl text-xs">
            <h3 className="text-sm font-bold text-[#0F172A]">
              ⏸️ 保留・連絡待ち（資格取得後再開）：{examReminderPrompt.candidateName}
            </h3>
            <p className="mt-1 text-[11px] text-[#64748B]">
              {uiLang === 'jp'
                ? '再連絡予定日を設定すると、その日に一覧へ自動的に再表示されます（空欄でも保留可）。'
                : 'Chọn ngày nhắc lại dự kiến (hệ thống tự động đưa hồ sơ hiện lại vào ngày này; có thể để trống).'}
            </p>
            <div className="mt-3 space-y-2.5">
              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {uiLang === 'jp' ? '再連絡予定日（任意）' : 'Ngày nhắc lại dự kiến (tùy chọn)'}
                </label>
                <input
                  type="date"
                  value={examReminderPrompt.resumeReminderDate}
                  onChange={(e) =>
                    setExamReminderPrompt({
                      ...examReminderPrompt,
                      resumeReminderDate: e.target.value,
                    })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 font-mono text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="mb-1 block font-semibold text-[#0F172A]">
                  {uiLang === 'jp' ? '保留メモ（任意）' : 'Ghi chú (tùy chọn)'}
                </label>
                <input
                  type="text"
                  placeholder={uiLang === 'jp' ? '例：N3試験結果待ち' : 'VD: Chờ kết quả thi N3'}
                  value={examReminderPrompt.note}
                  onChange={(e) =>
                    setExamReminderPrompt({ ...examReminderPrompt, note: e.target.value })
                  }
                  className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs text-[#0F172A]"
                />
              </div>
            </div>
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setExamReminderPrompt(null)}
                className="rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
              >
                {t.cancel}
              </button>
              <button
                type="button"
                onClick={() => {
                  handleOneClickTriageStatus(
                    { id: examReminderPrompt.personId } as Candidate,
                    examReminderPrompt.isSchool,
                    '保留・連絡待ち（資格取得後再開）',
                    {
                      resumeReminderDate: examReminderPrompt.resumeReminderDate,
                      reasonNote: examReminderPrompt.note,
                    }
                  );
                  setExamReminderPrompt(null);
                }}
                className="rounded-md bg-amber-600 px-4 py-1.5 font-semibold text-white hover:bg-amber-700 cursor-pointer"
              >
                ⏸️ 保留にする
              </button>
            </div>
          </div>
        </div>
      )}

      {/* EIGYO PROPOSAL PREVIEW & EDIT MODAL (企業指定提案 & フリー人材提案) */}
      {eigyoProposalModal && (
        <EigyoProposalModal
          isOpen={Boolean(eigyoProposalModal)}
          person={eigyoProposalModal.person}
          isSchool={eigyoProposalModal.isSchool}
          kyujins={kyujins}
          uiLang={uiLang}
          onClose={() => setEigyoProposalModal(null)}
          onSaveProfileAndCopy={handleSaveEigyoProposalAndCopy}
        />
      )}

      {/* FAILURE RESULT MESSAGE COMPOSER MODAL (書類選考不合格 & 企業面接不合格) */}
      {failureNoticeModal && (
        <FailureNoticeModal
          isOpen={Boolean(failureNoticeModal)}
          person={failureNoticeModal}
          uiLang={uiLang}
          onClose={() => setFailureNoticeModal(null)}
          onCopied={() => showToast('✅ 不合格連絡文をコピーしました')}
        />
      )}

      {/* CANDIDATE EXCEL / GOOGLE FORM IMPORT PREVIEW MODAL */}
      {candidateExcelPreview && (
        <CandidateExcelImportModal
          isOpen={Boolean(candidateExcelPreview)}
          preview={candidateExcelPreview}
          existingPeople={allPeopleCombined}
          uiLang={uiLang}
          onClose={() => setCandidateExcelPreview(null)}
          onConfirmImport={handleConfirmCandidateExcelImport}
        />
      )}

      {/* COMPANY TURNOVER DETAIL POPUP */}
      {companyTurnoverDetailModal && (
        <div className="fixed inset-0 z-[75] flex items-center justify-center bg-slate-900/50 p-3 sm:p-4 backdrop-blur-[1px]">
          <div className="flex max-h-[88vh] w-full max-w-2xl flex-col overflow-hidden rounded-xl border border-[#E2E8F0] bg-white shadow-2xl">
            <div className="flex items-start justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5">
              <div>
                <div className="font-mono text-[10px] font-bold uppercase tracking-wider text-[#64748B]">
                  {uiLang === 'jp'
                    ? '🏢 受入企業別 在籍・退職者内訳'
                    : '🏢 Chi tiết nhân sự Đang hỗ trợ & Đã nghỉ việc'}
                </div>
                <h3 className="mt-0.5 text-base font-bold text-[#0F172A]">
                  {companyTurnoverDetailModal.companyName}
                </h3>
                <div className="mt-1 flex flex-wrap items-center gap-2 font-mono text-[11px] tabular-nums">
                  <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-semibold text-emerald-800">
                    {uiLang === 'jp' ? '支援中' : 'Đang shien'}: {companyTurnoverDetailModal.activeSupportedCount}
                  </span>
                  <span className="rounded border border-rose-200 bg-rose-50 px-2 py-0.5 font-semibold text-rose-800">
                    {uiLang === 'jp' ? '退職者' : 'Đã nghỉ'}: {companyTurnoverDetailModal.resignationCount}
                  </span>
                  <span className="rounded border border-slate-200 bg-white px-2 py-0.5 font-bold text-[#0F172A]">
                    {uiLang === 'jp' ? '離職率' : 'Tỉ lệ nghỉ'}: {companyTurnoverDetailModal.turnoverRatePct}%
                  </span>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setCompanyTurnoverDetailModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:text-[#0F172A] cursor-pointer"
              >
                {uiLang === 'jp' ? '閉じる' : 'Đóng'}
              </button>
            </div>

            <div className="flex-1 space-y-4 overflow-y-auto p-4 sm:p-5 text-xs">
              <div>
                <h4 className="mb-2 flex items-center gap-1.5 text-xs font-bold text-emerald-800">
                  🟢 {uiLang === 'jp' ? '支援中（在籍中）' : 'Đang hỗ trợ (支援中)'} ({companyTurnoverDetailModal.activeMembers.length})
                </h4>
                {companyTurnoverDetailModal.activeMembers.length === 0 ? (
                  <p className="rounded-md border border-dashed border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[11px] text-[#64748B]">
                    {uiLang === 'jp' ? '現在支援中のメンバーはいません。' : 'Hiện không có nhân sự đang hỗ trợ.'}
                  </p>
                ) : (
                  <div className="divide-y divide-[#E2E8F0] rounded-lg border border-[#E2E8F0]">
                    {companyTurnoverDetailModal.activeMembers.map((m) => (
                      <div key={m.id} className="flex flex-wrap items-center justify-between gap-2 px-3 py-2">
                        <div className="font-semibold text-[#0F172A]">
                          {m.fullName}
                          {m.nationality ? (
                            <span className="ml-2 rounded border border-slate-200 bg-[#F8FAFC] px-1.5 py-0.5 text-[10px] font-medium text-[#475569]">
                              {m.nationality}
                            </span>
                          ) : null}
                        </div>
                        <div className="font-mono text-[11px] text-[#64748B]">
                          {m.joinDate ? `${uiLang === 'jp' ? '入社' : 'Vào'}: ${m.joinDate}` : ''}
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              <div>
                <h4 className="mb-2 flex items-center gap-1.5 text-xs font-bold text-rose-800">
                  🔴 {uiLang === 'jp' ? '退職者（離職済）' : 'Đã nghỉ việc (退職者)'} ({companyTurnoverDetailModal.resignedMembers.length})
                </h4>
                {companyTurnoverDetailModal.resignedMembers.length === 0 ? (
                  <p className="rounded-md border border-dashed border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-[11px] text-[#64748B]">
                    {uiLang === 'jp' ? '退職者の記録はありません。' : 'Chưa có ca nghỉ việc nào.'}
                  </p>
                ) : (
                  <div className="divide-y divide-[#E2E8F0] rounded-lg border border-rose-200 bg-rose-50/20">
                    {companyTurnoverDetailModal.resignedMembers.map((m) => (
                      <div key={m.id} className="space-y-0.5 px-3 py-2">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <div className="font-semibold text-[#0F172A]">
                            {m.fullName}
                            {m.nationality ? (
                              <span className="ml-2 rounded border border-slate-200 bg-white px-1.5 py-0.5 text-[10px] font-medium text-[#475569]">
                                {m.nationality}
                              </span>
                            ) : null}
                          </div>
                          <div className="font-mono text-[11px] text-[#64748B]">
                            {m.joinDate ? `${m.joinDate} → ` : ''}
                            {m.endDate || '-'}
                          </div>
                        </div>
                        {m.reason ? (
                          <div className="text-[11px] text-rose-700">
                            {uiLang === 'jp' ? '理由: ' : 'Lý do: '}
                            {m.reason}
                          </div>
                        ) : null}
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Multi-turn Gemini Chatbot Drawer (conditional mount) */}
      {chatbotOpen && (
        <GeminiChatbotDrawer
          isOpen={chatbotOpen}
          onClose={() => setChatbotOpen(false)}
          getIdToken={getFirebaseIdToken}
          userEmail={authUser?.email || null}
          isSignedIn={authStatus === 'signed_in'}
          crmSummary={crmSummaryForAi}
          onCopySuccess={(msg) => showToast(msg)}
          lang={uiLang}
        />
      )}
    </div>
  );
}
