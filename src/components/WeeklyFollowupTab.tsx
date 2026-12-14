import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Brain,
  Building2,
  Calendar,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  ClipboardPaste,
  Clock,
  Copy,
  CreditCard,
  Download,
  Eye,
  FileCheck2,
  FileSpreadsheet,
  History,
  Link2,
  Loader2,
  LogOut,
  MessageCircle,
  Plus,
  Printer,
  RefreshCw,
  RotateCcw,
  Save,
  Search,
  Trash2,
  Upload,
  UserCheck,
  X,
} from 'lucide-react';
import type {
  Candidate,
  CandidateReplyInsight,
  NyukanBilingualLang,
  NyukanCompanyMaster,
  RegisteredSupportOrgMaster,
  ResignationTurnoverReasonCategory,
  WeeklyFollowupContactState,
  WeeklyFollowupReaction,
  WeeklyFollowupRecord,
  WeeklyFollowupTopicIndex,
  WeeklyFollowupWeekday,
  WeeklyVisaProcedureType,
  WeeklyVisaRenewalStage,
} from '../types/crm';
import { RESIGNATION_NATIONALITIES, STORAGE_KEYS, VISA_STATUS_OPTIONS } from '../data/seedData';
import {
  addDaysToYmd,
  assessVisaExpiryForResignation,
  diffDaysFromYmd,
  getJstTodayYmd,
  normalizeFlexibleDateToYmd,
  normalizeResignationNationality,
  RESIGNATION_TURNOVER_REASONS,
  sanitizeResidenceCardNumber,
} from '../utils/resignationHelpers';
import {
  BILINGUAL_LANG_OPTIONS,
  normalizePersonNameKey,
} from '../utils/nyukanHelpers';
import {
  compressImageFileUnderLimit,
  deleteResidenceCardMedia,
  loadResidenceCardMedia,
  saveResidenceCardMediaSide,
  type StoredResidenceCardMedia,
} from '../utils/idbMediaStorage';
import {
  copyTextSafely,
  extractResidenceCardAndDesignationViaServer,
  formatFriendlyAiError,
  matchesNormalizedPhoneOrQuery,
} from '../utils/crmHelpers';
import {
  applyScannedResidenceCardToWeeklyRecord,
  applyVisaStageTransition,
  assessWeeklyMendanSchedule,
  assessWeeklyTenureAndJoinStatus,
  assessWeeklyVisaRenewalAlert,
  buildTransferConfirmationMessages,
  buildWeeklyCheckinMessage,
  buildWeeklyFollowupRecordsFromMatrix,
  buildWeeklyFollowupSummaryText,
  computeWeeklyFollowupScheduleStatus,
  DEFAULT_WEEKLY_MENDAN_BOOKING_URL,
  DEFAULT_WEEKLY_SENDER_BIRTH_YEAR,
  deletePeriodicMendanHistoryEntry,
  deletePeriodicTimelineEvent,
  deleteWeeklyHistoryLogEntry,
  editPeriodicMendanHistoryEntry,
  exportWeeklyFollowupsToExcel,
  getWeeklyDefaultLang,
  inspectWeeklyFollowupSpreadsheetFile,
  isNenmatsuChoseiSeason,
  isWeeklyRecentMendanExempt,
  markWeeklyRecordSent,
  matchWeeklyRecordToCandidate,
  mergeImportedWeeklyFollowupsPreservingExisting,
  normalizeWeeklyFollowupDates,
  parseBirthYearFromFlexibleInput,
  parseWeeklyFollowupCsvOrTsv,
  recordPeriodicMendanCompleted,
  recordWeeklyFollowupReply,
  resolveVietnamesePronouns,
  resolveWeeklyResidenceStatusBadge,
  resolveWeeklyVisaRenewalStage,
  updatePeriodicLastMendanDate,
  updatePeriodicNextMendanDate,
  updateWeeklyContactStateManual,
  WEEKLY_CHECKIN_TOPICS,
  WEEKLY_REACTION_META,
  WEEKLY_VISA_PROCEDURE_META,
  WEEKLY_VISA_PROCEDURE_OPTIONS,
  WEEKLY_VISA_STAGE_META,
  WEEKLY_VISA_STAGE_OPTIONS,
  WEEKLY_WEEKDAY_OPTIONS,
  type WeeklyFollowupSheetInspection,
  type WeeklyTransferToResignationOptions,
} from '../utils/weeklyFollowupHelpers';
import {
  buildSelfSupportTransitionMessages,
  exportNyukan33Excel,
  printNyukan33Form,
  printSupportHandoverConfirmation,
} from '../utils/selfSupportHelpers';
import { ReplyPersonalityModal } from './ReplyPersonalityModal';
import type { UiLang } from '../i18n/crmTranslations';

interface WeeklyFollowupTabProps {
  lang?: UiLang;
  records: WeeklyFollowupRecord[];
  candidates?: Candidate[];
  companyMasters?: NyukanCompanyMaster[];
  supportOrgs?: RegisteredSupportOrgMaster[];
  getIdToken?: () => Promise<string | null>;
  onSaveRecords: (next: WeeklyFollowupRecord[]) => void;
  onSaveSingleRecord: (record: WeeklyFollowupRecord, isNew?: boolean) => void;
  onDeleteRecord: (record: WeeklyFollowupRecord) => void;
  onOpenCandidateProfile?: (candidate: Candidate) => void;
  onTransferToResignation: (
    record: WeeklyFollowupRecord,
    resignationDate: string,
    options?: WeeklyTransferToResignationOptions
  ) => void;
  onTransferToContractChange?: (record: WeeklyFollowupRecord) => void;
  onHandoverToExternalStaff?: (record: WeeklyFollowupRecord, note?: string) => void;
  onNotify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

const PAGE_SIZE = 25;

const LANG_SELECTOR_OPTIONS: Array<{
  code: NyukanBilingualLang | 'jp';
  label: string;
}> = [
  ...BILINGUAL_LANG_OPTIONS.map((opt) => ({
    code: opt.code as NyukanBilingualLang | 'jp',
    label: opt.label,
  })),
  { code: 'jp', label: '🇯🇵 日本語' },
];

function getWeeklyCardMediaKey(recordId: string): string {
  return `weekly_card_${recordId}`;
}

function readStoredSenderBirthYear(): number {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.WEEKLY_SENDER_BIRTH_YEAR);
    const parsed = Number(raw);
    if (Number.isFinite(parsed) && parsed >= 1950 && parsed <= 2015) {
      return Math.round(parsed);
    }
  } catch {
    // ignore storage errors
  }
  return DEFAULT_WEEKLY_SENDER_BIRTH_YEAR;
}

function readStoredMendanBookingUrl(): string {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.WEEKLY_MENDAN_BOOKING_URL);
    if (raw && raw.trim()) return raw.trim();
  } catch {
    // ignore storage errors
  }
  return DEFAULT_WEEKLY_MENDAN_BOOKING_URL;
}

type WeeklyViewMode = 'list' | 'card' | 'company';

function SafeMendanDateInput({
  value,
  onCommit,
  ariaLabel,
  className,
}: {
  value: string;
  onCommit: (nextYmd: string) => void;
  ariaLabel: string;
  className?: string;
}) {
  const [draft, setDraft] = useState(value);
  useEffect(() => {
    setDraft(value);
  }, [value]);

  const isValidFullYmd = (v: string) =>
    /^(19|20)\d{2}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(v);

  return (
    <input
      type="date"
      aria-label={ariaLabel}
      value={draft}
      onChange={(e) => {
        const next = e.target.value;
        setDraft(next);
        if (!next) {
          onCommit('');
        } else if (isValidFullYmd(next)) {
          onCommit(next);
        }
      }}
      onBlur={() => {
        if (draft !== value) {
          if (!draft) onCommit('');
          else if (isValidFullYmd(draft)) onCommit(draft);
          else setDraft(value);
        }
      }}
      className={className}
    />
  );
}

export const WeeklyFollowupTab: React.FC<WeeklyFollowupTabProps> = ({
  lang = 'vi',
  records,
  candidates = [],
  companyMasters = [],
  supportOrgs = [],
  getIdToken,
  onSaveRecords,
  onSaveSingleRecord,
  onDeleteRecord,
  onOpenCandidateProfile,
  onTransferToResignation,
  onTransferToContractChange,
  onHandoverToExternalStaff,
  onNotify,
}) => {
  const isJp = lang === 'jp';
  const todayYmd = useMemo(() => getJstTodayYmd(), []);

  // Configurable sender birth year for automatic Vietnamese pronoun selection (default 1999)
  const [senderBirthYear, setSenderBirthYear] = useState<number>(() =>
    readStoredSenderBirthYear()
  );
  useEffect(() => {
    try {
      localStorage.setItem(
        STORAGE_KEYS.WEEKLY_SENDER_BIRTH_YEAR,
        String(senderBirthYear)
      );
    } catch {
      // ignore storage errors
    }
  }, [senderBirthYear]);

  // Configurable 3-month periodic Mendan Google Calendar appointment booking URL
  const [mendanBookingUrl, setMendanBookingUrl] = useState<string>(() =>
    readStoredMendanBookingUrl()
  );
  useEffect(() => {
    try {
      localStorage.setItem(
        STORAGE_KEYS.WEEKLY_MENDAN_BOOKING_URL,
        mendanBookingUrl.trim() || DEFAULT_WEEKLY_MENDAN_BOOKING_URL
      );
    } catch {
      // ignore storage errors
    }
  }, [mendanBookingUrl]);

  // Debounced search & pagination
  const [searchDraft, setSearchDraft] = useState('');
  const [debouncedSearch, setDebouncedSearch] = useState('');
  useEffect(() => {
    const timer = setTimeout(() => {
      setDebouncedSearch(searchDraft.trim().toLowerCase());
    }, 250);
    return () => clearTimeout(timer);
  }, [searchDraft]);

  const [weekdayFilter, setWeekdayFilter] = useState<'all' | WeeklyFollowupWeekday>('all');
  const [statusFilter, setStatusFilter] = useState<
    'all' | 'not_contacted' | 'waiting_reply' | 'reply_confirmed' | 'excluded' | 'self_support'
  >('all');
  const [visaFilter, setVisaFilter] = useState<
    'all' | 'action_needed' | WeeklyVisaRenewalStage
  >('all');
  const [procedureFilter, setProcedureFilter] = useState<'all' | WeeklyVisaProcedureType>('all');
  const [companyFilter, setCompanyFilter] = useState<'all' | string>('all');
  const [mendanFilter, setMendanFilter] = useState<'all' | 'due_soon'>('all');
  const [viewMode, setViewMode] = useState<WeeklyViewMode>('list');
  const [detailRecordId, setDetailRecordId] = useState<string | null>(null);
  const [externalHandoverModal, setExternalHandoverModal] = useState<{
    record: WeeklyFollowupRecord;
    note: string;
  } | null>(null);
  const [visibleCount, setVisibleCount] = useState(PAGE_SIZE);

  // Per-card message composer, reply draft, mendan draft, and history toggle state
  const [cardLangOverrides, setCardLangOverrides] = useState<
    Record<string, NyukanBilingualLang | 'jp'>
  >({});
  const [cardTopicOverrides, setCardTopicOverrides] = useState<
    Record<string, WeeklyFollowupTopicIndex>
  >({});
  const [cardMessageDrafts, setCardMessageDrafts] = useState<Record<string, string>>({});
  const [replyDrafts, setReplyDrafts] = useState<Record<string, string>>({});
  const [replyReactionDrafts, setReplyReactionDrafts] = useState<
    Record<string, WeeklyFollowupReaction>
  >({});
  const [mendanMethodDrafts, setMendanMethodDrafts] = useState<
    Record<string, '対面' | 'オンライン'>
  >({});
  const [mendanNoteDrafts, setMendanNoteDrafts] = useState<Record<string, string>>({});
  const [expandedHistoryIds, setExpandedHistoryIds] = useState<Record<string, boolean>>({});
  const [expandedTimelineIds, setExpandedTimelineIds] = useState<Record<string, boolean>>({});
  const [editingMendanLog, setEditingMendanLog] = useState<{
    recordId: string;
    entryId: string;
    date: string;
    method: '対面' | 'オンライン';
    note: string;
  } | null>(null);

  // Import / Multi-sheet Picker / Google Sheets Sync / Bulk Delete modals
  const [sheetsModalOpen, setSheetsModalOpen] = useState(false);
  const [sheetUrlInput, setSheetUrlInput] = useState('');
  const [sheetPasteText, setSheetPasteText] = useState('');
  const [isFetchingSheet, setIsFetchingSheet] = useState(false);
  const [sheetPickerModal, setSheetPickerModal] = useState<{
    fileName: string;
    sheets: WeeklyFollowupSheetInspection[];
    selectedIndex: number;
  } | null>(null);
  const [bulkDeleteConfirmOpen, setBulkDeleteConfirmOpen] = useState(false);
  const [weeklySummaryModal, setWeeklySummaryModal] = useState<string | null>(null);

  const fileImportRef = useRef<HTMLInputElement | null>(null);
  const batchCardInputRef = useRef<HTMLInputElement | null>(null);

  // Batch & single OCR state
  const [batchOcrProgress, setBatchOcrProgress] = useState<{
    current: number;
    total: number;
    fileName: string;
  } | null>(null);
  const [ocrLoadingId, setOcrLoadingId] = useState<string | null>(null);

  // Add new manual record modal
  const [addModalOpen, setAddModalOpen] = useState(false);
  const [newRecForm, setNewRecForm] = useState<{
    managementCode: string;
    fullName: string;
    nationality: string;
    visaStatus: string;
    gender: string;
    birthDate: string;
    birthYear: string;
    joinDate: string;
    companyName: string;
    workplaceName: string;
    weekdaySchedule: WeeklyFollowupWeekday;
    phone: string;
    fbName: string;
    visaExpiry: string;
    residenceCardNumber: string;
    memo: string;
  }>({
    managementCode: '',
    fullName: '',
    nationality: 'Việt Nam',
    visaStatus: '特定技能1号',
    gender: '',
    birthDate: '',
    birthYear: '',
    joinDate: '',
    companyName: '',
    workplaceName: '',
    weekdaySchedule: '火曜',
    phone: '',
    fbName: '',
    visaExpiry: '',
    residenceCardNumber: '',
    memo: '',
  });

  // Card image preview modal
  const [cardMediaModal, setCardMediaModal] = useState<{
    record: WeeklyFollowupRecord;
    media: StoredResidenceCardMedia | null;
  } | null>(null);

  // Transfer to resignation modal (with 3 dates + paid leave + turnover reason)
  const [transferModal, setTransferModal] = useState<{
    record: WeeklyFollowupRecord;
    lastWorkDate: string;
    paidLeaveDays: string;
    resignationDate: string;
    dormitoryMoveOutDate: string;
    turnoverReasonCategory: ResignationTurnoverReasonCategory;
    notes: string;
    transferred: boolean;
    candidateNativeMsg: string;
    eigyoJapaneseMsg: string;
  } | null>(null);

  // Switch to Company Self-Support (自社支援へ切替 - 3-3号 & 引き継ぎ確認書) modal
  const [selfSupportModal, setSelfSupportModal] = useState<{
    record: WeeklyFollowupRecord;
    supportEndDate: string;
    recipientName: string;
    handoverNote: string;
    confirmed: boolean;
    candidateNativeMsg: string;
    eigyoJapaneseMsg: string;
  } | null>(null);

  // Reply personality diagnostics modal
  const [replyDiagModal, setReplyDiagModal] = useState<{
    record: WeeklyFollowupRecord;
    initialText: string;
  } | null>(null);

  // Visa renewal completion modal (新カード反映・更新完了)
  const [visaCompleteModal, setVisaCompleteModal] = useState<{
    record: WeeklyFollowupRecord;
    newVisaExpiry: string;
    newCardNumber: string;
    renewedAt: string;
    note: string;
  } | null>(null);

  const normalizedRecords = useMemo(
    () => records.map((r) => normalizeWeeklyFollowupDates(r)),
    [records]
  );

  const nenmatsuSeasonActive = useMemo(() => isNenmatsuChoseiSeason(todayYmd), [todayYmd]);

  const dynamicCompanyOptions = useMemo(() => {
    const counts = new Map<string, number>();
    for (const r of normalizedRecords) {
      const comp = String(r.companyName || '').trim();
      if (!comp) continue;
      counts.set(comp, (counts.get(comp) || 0) + 1);
    }
    return Array.from(counts.entries())
      .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'ja'))
      .map(([name, count]) => ({ name, count }));
  }, [normalizedRecords]);

  // Summary KPIs
  const summaryStats = useMemo(() => {
    let notContacted = 0;
    let waitingReply = 0;
    let replyConfirmed = 0;
    let excluded = 0;
    let selfSupport = 0;
    let mendanDueCount = 0;
    const byWeekday: Record<WeeklyFollowupWeekday, number> = {
      火曜: 0,
      水曜: 0,
      木曜: 0,
      金曜: 0,
      未設定: 0,
    };
    const visaCounts = {
      actionNeeded: 0,
      normal: 0,
      intent_confirming: 0,
      preparing_docs: 0,
      nyukan_applying: 0,
      renewed_completed: 0,
    };
    const procedureCounts: Record<WeeklyVisaProcedureType, number> = {
      koshin: 0,
      henko: 0,
      company_change: 0,
    };
    let activeMonitorTotal = 0;
    for (const r of normalizedRecords) {
      if (
        r.reactionStatus === 'external_handover_excluded' ||
        r.supportManagementType === 'external_handover'
      ) {
        continue;
      }
      activeMonitorTotal += 1;
      byWeekday[r.weekdaySchedule] = (byWeekday[r.weekdaySchedule] || 0) + 1;
      const st = computeWeeklyFollowupScheduleStatus(r, todayYmd);
      if (st.kind === 'not_contacted') notContacted += 1;
      else if (st.kind === 'waiting_reply') waitingReply += 1;
      else if (st.kind === 'reply_confirmed') replyConfirmed += 1;
      else if (st.kind === 'self_support') selfSupport += 1;
      else excluded += 1;

      if (r.reactionStatus !== 'resigning_excluded') {
        const linkedCand = matchWeeklyRecordToCandidate(r, candidates);
        const visaInfo = resolveWeeklyVisaRenewalStage(r, linkedCand, todayYmd);
        visaCounts[visaInfo.stage] += 1;
        if (
          visaInfo.stage === 'intent_confirming' ||
          visaInfo.stage === 'preparing_docs' ||
          visaInfo.stage === 'nyukan_applying'
        ) {
          visaCounts.actionNeeded += 1;
        }
        const procType: WeeklyVisaProcedureType = r.visaProcedureType || 'koshin';
        procedureCounts[procType] = (procedureCounts[procType] || 0) + 1;
        if (r.reactionStatus !== 'self_support_switched') {
          const mendan = assessWeeklyMendanSchedule(r, todayYmd);
          if (mendan.isDueSoonOrOverdue) mendanDueCount += 1;
        }
      }
    }
    return {
      total: activeMonitorTotal,
      notContacted,
      waitingReply,
      replyConfirmed,
      excluded,
      selfSupport,
      mendanDueCount,
      byWeekday,
      visaCounts,
      procedureCounts,
    };
  }, [normalizedRecords, candidates, todayYmd]);

  const filteredAndSorted = useMemo(() => {
    const withStatus = normalizedRecords.map((record) => {
      const linkedCand = matchWeeklyRecordToCandidate(record, candidates);
      return {
        record,
        schedule: computeWeeklyFollowupScheduleStatus(record, todayYmd),
        visaInfo: resolveWeeklyVisaRenewalStage(record, linkedCand, todayYmd),
        mendanInfo: assessWeeklyMendanSchedule(record, todayYmd),
      };
    });

    const filtered = withStatus.filter(({ record, schedule, visaInfo, mendanInfo }) => {
      if (
        record.reactionStatus === 'external_handover_excluded' ||
        record.supportManagementType === 'external_handover'
      ) {
        return false;
      }
      if (weekdayFilter !== 'all' && record.weekdaySchedule !== weekdayFilter) return false;
      if (statusFilter !== 'all' && schedule.kind !== statusFilter) return false;
      if (procedureFilter !== 'all') {
        if (record.reactionStatus === 'resigning_excluded') return false;
        if ((record.visaProcedureType || 'koshin') !== procedureFilter) return false;
      }
      if (companyFilter !== 'all') {
        if (String(record.companyName || '').trim() !== companyFilter) return false;
      }
      if (mendanFilter === 'due_soon') {
        if (
          record.reactionStatus === 'resigning_excluded' ||
          record.reactionStatus === 'self_support_switched' ||
          !mendanInfo.isDueSoonOrOverdue
        ) {
          return false;
        }
      }
      if (visaFilter !== 'all') {
        if (record.reactionStatus === 'resigning_excluded') return false;
        if (visaFilter === 'action_needed') {
          if (
            visaInfo.stage !== 'intent_confirming' &&
            visaInfo.stage !== 'preparing_docs' &&
            visaInfo.stage !== 'nyukan_applying'
          ) {
            return false;
          }
        } else if (visaInfo.stage !== visaFilter) {
          return false;
        }
      }
      if (debouncedSearch) {
        const matched = matchesNormalizedPhoneOrQuery(
          [
            record.managementCode,
            record.fullName,
            record.companyName,
            record.workplaceName,
            record.nationality,
            record.residenceCardNumber,
            record.fbName,
            record.phone,
            record.memo,
            record.lastMendanNote,
            record.birthDate,
            record.birthYear ? String(record.birthYear) : '',
            record.joinDate,
          ],
          debouncedSearch
        );
        if (!matched) return false;
      }
      return true;
    });

    filtered.sort((a, b) => {
      if (a.schedule.sortPriority !== b.schedule.sortPriority) {
        return a.schedule.sortPriority - b.schedule.sortPriority;
      }
      return a.record.fullName.localeCompare(b.record.fullName, 'ja');
    });

    return filtered;
  }, [
    normalizedRecords,
    candidates,
    weekdayFilter,
    statusFilter,
    visaFilter,
    procedureFilter,
    companyFilter,
    mendanFilter,
    debouncedSearch,
    todayYmd,
  ]);

  useEffect(() => {
    setVisibleCount(PAGE_SIZE);
  }, [
    weekdayFilter,
    statusFilter,
    visaFilter,
    procedureFilter,
    companyFilter,
    mendanFilter,
    debouncedSearch,
  ]);

  const visibleItems = useMemo(
    () => filteredAndSorted.slice(0, visibleCount),
    [filteredAndSorted, visibleCount]
  );

  // Merge helper reused by Excel single/multi-sheet & Sheets import
  const applyImportedRows = (parsed: WeeklyFollowupRecord[], sourceLabel: string) => {
    if (parsed.length === 0) {
      onNotify(
        isJp
          ? '⚠️ 有効な対象者行が見つかりませんでした（*氏名 / 氏名列をご確認ください）。'
          : '⚠️ Không tìm thấy dòng nhân sự hợp lệ (vui lòng kiểm tra cột *氏名 / 氏名).',
        'error'
      );
      return;
    }
    const { merged, addedCount, updatedCount } =
      mergeImportedWeeklyFollowupsPreservingExisting(normalizedRecords, parsed, candidates);
    onSaveRecords(merged);
    onNotify(
      isJp
        ? `✅ ${sourceLabel} を取り込みました（新規 ${addedCount}件 / 更新 ${updatedCount}件）`
        : `✅ Đã nhập từ ${sourceLabel} (Thêm mới ${addedCount} / Cập nhật ${updatedCount})`,
      'success'
    );
  };

  // Import Spreadsheet (.xlsx / .csv) with Multi-Sheet detection & picker
  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const inspected = await inspectWeeklyFollowupSpreadsheetFile(file, candidates);
      if (!inspected.isCsv && inspected.sheets.length > 1) {
        setSheetPickerModal({
          fileName: file.name,
          sheets: inspected.sheets,
          selectedIndex: inspected.recommendedSheetIndex,
        });
        return;
      }
      const chosen = inspected.sheets[inspected.recommendedSheetIndex];
      applyImportedRows(chosen?.records || [], file.name);
    } catch (err) {
      onNotify(`⚠️ ${formatFriendlyAiError(err)}`, 'error');
    }
  };

  const handleConfirmSheetPickerImport = () => {
    if (!sheetPickerModal) return;
    const chosen = sheetPickerModal.sheets[sheetPickerModal.selectedIndex];
    const sheetLabel = `${sheetPickerModal.fileName} [${chosen?.sheetName || ''}]`;
    setSheetPickerModal(null);
    applyImportedRows(chosen?.records || [], sheetLabel);
  };

  // Bulk delete all weekly follow-up records
  const handleConfirmBulkDeleteAll = () => {
    const deletedCount = normalizedRecords.length;
    normalizedRecords.forEach((rec) => {
      void deleteResidenceCardMedia(getWeeklyCardMediaKey(rec.id));
    });
    onSaveRecords([]);
    setCardMessageDrafts({});
    setReplyDrafts({});
    setReplyReactionDrafts({});
    setExpandedHistoryIds({});
    setBulkDeleteConfirmOpen(false);
    onNotify(
      isJp
        ? `🗑️ フォローリスト全${deletedCount}件を一括削除しました`
        : `🗑️ Đã xóa sạch toàn bộ ${deletedCount} hồ sơ trong danh sách hỏi thăm tuần`,
      'info'
    );
  };

  // Fetch from Google Sheets URL
  const handleFetchGoogleSheet = async () => {
    const url = sheetUrlInput.trim();
    if (!url) return;
    setIsFetchingSheet(true);
    try {
      const headers: Record<string, string> = { 'Content-Type': 'application/json' };
      if (getIdToken) {
        const token = await getIdToken();
        if (token) headers.Authorization = `Bearer ${token}`;
      }
      const resp = await fetch('/api/weekly-followup/fetch-sheet', {
        method: 'POST',
        headers,
        body: JSON.stringify({ sheetUrl: url }),
      });
      const data = (await resp.json().catch(() => ({}))) as {
        csvText?: string;
        error?: string;
      };
      if (!resp.ok || !data.csvText) {
        throw new Error(data.error || `HTTP ${resp.status}`);
      }
      const matrix = parseWeeklyFollowupCsvOrTsv(data.csvText);
      const parsed = buildWeeklyFollowupRecordsFromMatrix(matrix, candidates);
      if (parsed.length === 0) {
        throw new Error(
          isJp
            ? 'シート内に有効なデータ行が見つかりませんでした。'
            : 'Không tìm thấy dòng dữ liệu hợp lệ trong Google Sheet.'
        );
      }
      const { merged, addedCount, updatedCount } =
        mergeImportedWeeklyFollowupsPreservingExisting(normalizedRecords, parsed, candidates);
      onSaveRecords(merged);
      setSheetsModalOpen(false);
      setSheetUrlInput('');
      onNotify(
        isJp
          ? `✅ Googleスプレッドシートと同期しました（新規 ${addedCount}件 / 更新 ${updatedCount}件）`
          : `✅ Đã đồng bộ Google Sheets (Thêm mới ${addedCount} / Cập nhật ${updatedCount})`,
        'success'
      );
    } catch (err) {
      onNotify(
        isJp
          ? `⚠️ シート取得失敗: ${err instanceof Error ? err.message : String(err)}（下の貼り付け欄もご利用いただけます）`
          : `⚠️ Không thể tải Google Sheet: ${err instanceof Error ? err.message : String(err)} (có thể dán trực tiếp bảng ở ô bên dưới)`,
        'error'
      );
    } finally {
      setIsFetchingSheet(false);
    }
  };

  // Import pasted CSV/TSV
  const handleImportPastedMatrix = () => {
    const raw = sheetPasteText.trim();
    if (!raw) return;
    const matrix = parseWeeklyFollowupCsvOrTsv(raw);
    const parsed = buildWeeklyFollowupRecordsFromMatrix(matrix, candidates);
    if (parsed.length === 0) {
      onNotify(
        isJp
          ? '⚠️ 貼り付けた内容から対象者を読み取れませんでした。'
          : '⚠️ Không đọc được dữ liệu từ nội dung vừa dán.',
        'error'
      );
      return;
    }
    const { merged, addedCount, updatedCount } =
      mergeImportedWeeklyFollowupsPreservingExisting(normalizedRecords, parsed, candidates);
    onSaveRecords(merged);
    setSheetsModalOpen(false);
    setSheetPasteText('');
    onNotify(
      isJp
        ? `✅ 貼り付けデータを取り込みました（新規 ${addedCount}件 / 更新 ${updatedCount}件）`
        : `✅ Đã nhập dữ liệu dán (Thêm mới ${addedCount} / Cập nhật ${updatedCount})`,
      'success'
    );
  };

  // Single Residence Card OCR
  const handleSingleResidenceCardOcr = async (
    record: WeeklyFollowupRecord,
    file: File
  ) => {
    setOcrLoadingId(record.id);
    try {
      const [compressedDataUrl, card] = await Promise.all([
        compressImageFileUnderLimit(file),
        extractResidenceCardAndDesignationViaServer([file], getIdToken, lang),
      ]);
      if (compressedDataUrl) {
        await saveResidenceCardMediaSide(
          getWeeklyCardMediaKey(record.id),
          'front',
          compressedDataUrl
        );
      }

      const { updated, autoCompletedRenewal } =
        applyScannedResidenceCardToWeeklyRecord(
          record,
          card,
          Boolean(compressedDataUrl),
          todayYmd
        );
      onSaveSingleRecord(updated, false);
      if (autoCompletedRenewal) {
        setCardMessageDrafts((prev) => {
          if (prev[record.id] === undefined) return prev;
          const next = { ...prev };
          delete next[record.id];
          return next;
        });
      }
      onNotify(
        autoCompletedRenewal
          ? isJp
            ? `🎉 新しい在留カード反映により「更新完了」に自動更新しました: ${updated.fullName}（新期限: ${updated.visaExpiry}）`
            : `🎉 Đã đọc thẻ mới & tự động chuyển sang「Đã xin xong Visa mới」cho ${updated.fullName} (Hạn mới: ${updated.visaExpiry})`
          : isJp
          ? `✅ 在留カード読込完了: ${updated.fullName}（${updated.residenceCardNumber || '番号未検出'}）`
          : `✅ Đã đọc thẻ ngoại kiều cho ${updated.fullName}`,
        'success'
      );
    } catch (err) {
      onNotify(`⚠️ ${formatFriendlyAiError(err)}`, 'error');
    } finally {
      setOcrLoadingId(null);
    }
  };

  // Batch Residence Card OCR
  const handleBatchResidenceCardOcr = async (
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const files = Array.from(e.target.files || []);
    e.target.value = '';
    if (files.length === 0) return;

    let workingList = [...normalizedRecords];
    let updatedCount = 0;
    let createdCount = 0;
    const autoCompletedIds: string[] = [];

    for (let idx = 0; idx < files.length; idx += 1) {
      const file = files[idx];
      setBatchOcrProgress({
        current: idx + 1,
        total: files.length,
        fileName: file.name,
      });
      try {
        const [compressedDataUrl, card] = await Promise.all([
          compressImageFileUnderLimit(file),
          extractResidenceCardAndDesignationViaServer([file], getIdToken, lang),
        ]);

        const cardNameKey = normalizePersonNameKey(card.fullName);
        const targetIdx = cardNameKey
          ? workingList.findIndex(
              (item) => normalizePersonNameKey(item.fullName) === cardNameKey
            )
          : -1;

        if (targetIdx >= 0) {
          const cur = workingList[targetIdx];
          if (compressedDataUrl) {
            await saveResidenceCardMediaSide(
              getWeeklyCardMediaKey(cur.id),
              'front',
              compressedDataUrl
            );
          }
          const { updated, autoCompletedRenewal } =
            applyScannedResidenceCardToWeeklyRecord(
              cur,
              card,
              Boolean(compressedDataUrl),
              todayYmd
            );
          workingList[targetIdx] = updated;
          if (autoCompletedRenewal) {
            autoCompletedIds.push(cur.id);
          }
          updatedCount += 1;
        } else {
          const newId = `wf_card_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`;
          if (compressedDataUrl) {
            await saveResidenceCardMediaSide(
              getWeeklyCardMediaKey(newId),
              'front',
              compressedDataUrl
            );
          }
          const linked = matchWeeklyRecordToCandidate(
            { fullName: card.fullName || file.name },
            candidates
          );
          const birthDateYmd =
            normalizeFlexibleDateToYmd(card.birthDate) ||
            normalizeFlexibleDateToYmd(linked?.birthDate) ||
            '';
          const created = normalizeWeeklyFollowupDates({
            id: newId,
            fullName: card.fullName || file.name.replace(/\.[^.]+$/, ''),
            nationality: card.nationality
              ? normalizeResignationNationality(card.nationality)
              : linked?.nationality || '',
            gender: card.gender || linked?.gender || '',
            birthDate: birthDateYmd,
            birthYear: parseBirthYearFromFlexibleInput(undefined, birthDateYmd),
            address: card.address || linked?.address || '',
            residenceCardNumber: sanitizeResidenceCardNumber(card.residenceCardNumber),
            visaStatus: card.visaStatus || '特定技能1号',
            visaExpiry: normalizeFlexibleDateToYmd(card.visaExpiry) || '',
            companyName: card.previousCompany || '',
            industry: card.industry || linked?.desiredIndustry || '',
            phone: linked?.phone || '',
            fbName: linked?.fbName || '',
            linkedCandidateId: linked?.id,
            weekdaySchedule: '未設定',
            contactState: 'not_contacted',
            topicIndex: 0,
            reactionStatus: 'good',
            hasFrontCardImage: Boolean(compressedDataUrl),
            updatedAt: new Date().toISOString(),
          });
          workingList = [created, ...workingList];
          createdCount += 1;
        }
      } catch (err) {
        onNotify(`⚠️ ${file.name}: ${formatFriendlyAiError(err)}`, 'error');
      }
    }

    setBatchOcrProgress(null);
    onSaveRecords(workingList);
    if (autoCompletedIds.length > 0) {
      setCardMessageDrafts((prev) => {
        const next = { ...prev };
        for (const id of autoCompletedIds) {
          delete next[id];
        }
        return next;
      });
    }
    onNotify(
      isJp
        ? `🪪 在留カード一括読込完了（既存更新 ${updatedCount}件 / 新規追加 ${createdCount}件${
            autoCompletedIds.length > 0 ? ` / 🎉 更新完了自動反映 ${autoCompletedIds.length}件` : ''
          }）`
        : `🪪 Đã đọc xong ${files.length} ảnh thẻ (Cập nhật ${updatedCount} / Thêm mới ${createdCount}${
            autoCompletedIds.length > 0 ? ` / 🎉 Tự động hoàn tất Visa ${autoCompletedIds.length} ca` : ''
          })`,
      'success'
    );
  };

  // Add manual record
  const handleSaveManualRecord = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newRecForm.fullName.trim()) {
      onNotify(isJp ? '⚠️ 氏名を入力してください。' : '⚠️ Vui lòng nhập họ tên.', 'error');
      return;
    }
    const cleanBirthDate = normalizeFlexibleDateToYmd(newRecForm.birthDate);
    const parsedYear = parseBirthYearFromFlexibleInput(newRecForm.birthYear, cleanBirthDate);
    const cleanJoinDate = normalizeFlexibleDateToYmd(newRecForm.joinDate);
    const draft: WeeklyFollowupRecord = normalizeWeeklyFollowupDates({
      id: `wf_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      managementCode: newRecForm.managementCode.trim(),
      fullName: newRecForm.fullName.trim(),
      nationality: newRecForm.nationality,
      visaStatus: newRecForm.visaStatus || '特定技能1号',
      gender: newRecForm.gender,
      birthDate: cleanBirthDate,
      birthYear: parsedYear,
      joinDate: cleanJoinDate,
      companyName: newRecForm.companyName.trim(),
      workplaceName: newRecForm.workplaceName.trim(),
      weekdaySchedule: newRecForm.weekdaySchedule,
      contactState: 'not_contacted',
      phone: newRecForm.phone.trim(),
      fbName: newRecForm.fbName.trim(),
      visaExpiry: normalizeFlexibleDateToYmd(newRecForm.visaExpiry),
      residenceCardNumber: sanitizeResidenceCardNumber(newRecForm.residenceCardNumber),
      memo: newRecForm.memo.trim(),
      topicIndex: 0,
      reactionStatus: 'good',
      updatedAt: new Date().toISOString(),
    });
    const linked = matchWeeklyRecordToCandidate(draft, candidates);
    if (linked) draft.linkedCandidateId = linked.id;

    onSaveSingleRecord(draft, true);
    setAddModalOpen(false);
    setNewRecForm({
      managementCode: '',
      fullName: '',
      nationality: 'Việt Nam',
      visaStatus: '特定技能1号',
      gender: '',
      birthDate: '',
      birthYear: '',
      joinDate: '',
      companyName: '',
      workplaceName: '',
      weekdaySchedule: '火曜',
      phone: '',
      fbName: '',
      visaExpiry: '',
      residenceCardNumber: '',
      memo: '',
    });
  };

  // Composer helpers
  const getActiveLang = (rec: WeeklyFollowupRecord): NyukanBilingualLang | 'jp' =>
    cardLangOverrides[rec.id] || getWeeklyDefaultLang(rec);

  const getActiveTopic = (rec: WeeklyFollowupRecord): WeeklyFollowupTopicIndex =>
    cardTopicOverrides[rec.id] !== undefined ? cardTopicOverrides[rec.id] : rec.topicIndex;

  const getActiveMessageText = (
    rec: WeeklyFollowupRecord,
    linkedCandidate?: Candidate
  ): string => {
    if (cardMessageDrafts[rec.id] !== undefined) return cardMessageDrafts[rec.id];
    return buildWeeklyCheckinMessage(
      rec,
      getActiveTopic(rec),
      getActiveLang(rec),
      senderBirthYear,
      linkedCandidate,
      todayYmd,
      mendanBookingUrl
    );
  };

  const handleSelectTopicOrLang = (
    rec: WeeklyFollowupRecord,
    nextTopic: WeeklyFollowupTopicIndex,
    nextLang: NyukanBilingualLang | 'jp',
    linkedCandidate?: Candidate
  ) => {
    setCardTopicOverrides((prev) => ({ ...prev, [rec.id]: nextTopic }));
    setCardLangOverrides((prev) => ({ ...prev, [rec.id]: nextLang }));
    setCardMessageDrafts((prev) => ({
      ...prev,
      [rec.id]: buildWeeklyCheckinMessage(
        rec,
        nextTopic,
        nextLang,
        senderBirthYear,
        linkedCandidate,
        todayYmd,
        mendanBookingUrl
      ),
    }));
  };

  const handleCopyAndMarkCompleted = async (
    rec: WeeklyFollowupRecord,
    linkedCandidate?: Candidate
  ) => {
    const topicUsed = getActiveTopic(rec);
    const text = getActiveMessageText(rec, linkedCandidate);
    await copyTextSafely(text);
    const updated = markWeeklyRecordSent(rec, topicUsed, text);
    onSaveSingleRecord(updated, false);
    setCardTopicOverrides((prev) => ({ ...prev, [rec.id]: updated.topicIndex }));
    setCardMessageDrafts((prev) => {
      const next = { ...prev };
      delete next[rec.id];
      return next;
    });
    onNotify(
      isJp
        ? `✅ コピー＆送信記録しました（${updated.lastSentAt} → 連絡済・返信待ち）`
        : `✅ Đã copy & ghi nhận đã nhắn (${updated.lastSentAt} → Đang chờ trả lời)`,
      'success'
    );
  };

  const handleRecordReplyClick = (rec: WeeklyFollowupRecord) => {
    const selectedReaction =
      replyReactionDrafts[rec.id] ||
      (rec.reactionStatus === 'resigning_excluded' ||
      rec.reactionStatus === 'self_support_switched'
        ? 'good'
        : rec.reactionStatus);
    const summaryText =
      replyDrafts[rec.id] !== undefined ? replyDrafts[rec.id] : rec.memo || '';
    const updated = recordWeeklyFollowupReply(rec, selectedReaction, summaryText);
    onSaveSingleRecord(updated, false);
    setReplyDrafts((prev) => {
      const next = { ...prev };
      delete next[rec.id];
      return next;
    });
    onNotify(
      isJp
        ? `💾 返信を記録しました（${updated.fullName} · ${updated.lastReplyAt}）`
        : `💾 Đã lưu phản hồi của ${updated.fullName} (${updated.lastReplyAt})`,
      'success'
    );
  };

  const handleChangeWeeklyContactState = (
    rec: WeeklyFollowupRecord,
    nextState: WeeklyFollowupContactState
  ) => {
    const updated = updateWeeklyContactStateManual(rec, nextState);
    onSaveSingleRecord(updated, false);
    if (nextState === 'not_contacted') {
      onNotify(
        isJp
          ? `↩️ ${rec.fullName}: 「🔴 未連絡（今週未送信）」に戻し、送信日時をクリアしました`
          : `↩️ ${rec.fullName}: Đã hoàn tác về 🔴 Chưa nhắn tuần này & xóa mốc giờ gửi`,
        'info'
      );
    } else if (nextState === 'waiting_reply') {
      onNotify(
        isJp
          ? `🟡 ${rec.fullName}: 「連絡済・返信待ち」に切り替えました`
          : `🟡 ${rec.fullName}: Đã chuyển sang Đã nhắn · Chờ trả lời`,
        'success'
      );
    } else {
      onNotify(
        isJp
          ? `🟢 ${rec.fullName}: 「返信確認済（今週完了）」に切り替えました`
          : `🟢 ${rec.fullName}: Đã chuyển sang Đã phản hồi (Hoàn tất tuần này)`,
        'success'
      );
    }
  };

  const handleDeleteHistoryLog = (rec: WeeklyFollowupRecord, entryId: string) => {
    const updated = deleteWeeklyHistoryLogEntry(rec, entryId);
    onSaveSingleRecord(updated, false);
    onNotify(
      isJp
        ? `🗑️ ${rec.fullName}: 連絡履歴を1件削除しました`
        : `🗑️ ${rec.fullName}: Đã xóa 1 dòng lịch sử liên lạc`,
      'info'
    );
  };

  const handleOpenCardMedia = async (rec: WeeklyFollowupRecord) => {
    const media = await loadResidenceCardMedia(getWeeklyCardMediaKey(rec.id));
    setCardMediaModal({ record: rec, media });
  };

  // Visa Renewal Stage Transition Handlers
  const handleChangeVisaStage = (
    rec: WeeklyFollowupRecord,
    nextStage: WeeklyVisaRenewalStage,
    options?: {
      appliedDate?: string;
      newExpiry?: string;
      newResidenceCardNumber?: string;
      renewedAt?: string;
      note?: string;
    }
  ) => {
    const updated = applyVisaStageTransition(rec, nextStage, options);
    onSaveSingleRecord(updated, false);
    setCardMessageDrafts((prev) => {
      if (prev[rec.id] === undefined) return prev;
      const next = { ...prev };
      delete next[rec.id];
      return next;
    });
    const stageMeta = WEEKLY_VISA_STAGE_META[nextStage];
    onNotify(
      isJp
        ? `🛂 ${rec.fullName}: ビザ状況を「${stageMeta.shortJa}」に更新しました`
        : `🛂 ${rec.fullName}: Đã chuyển trạng thái Visa sang「${stageMeta.shortVi}」`,
      'success'
    );
  };

  const handleOpenVisaCompleteModal = (
    rec: WeeklyFollowupRecord,
    linkedCandidate?: Candidate
  ) => {
    const alertInfo = assessWeeklyVisaRenewalAlert(rec, linkedCandidate, todayYmd);
    setVisaCompleteModal({
      record: rec,
      newVisaExpiry:
        alertInfo.daysLeft !== null && alertInfo.daysLeft > 120
          ? alertInfo.visaExpiryYmd
          : '',
      newCardNumber: rec.residenceCardNumber || '',
      renewedAt: rec.visaRenewedAt || todayYmd,
      note: '',
    });
  };

  const handleConfirmVisaRenewalComplete = (e: React.FormEvent) => {
    e.preventDefault();
    if (!visaCompleteModal) return;
    const cleanExpiry = normalizeFlexibleDateToYmd(visaCompleteModal.newVisaExpiry);
    if (!cleanExpiry) {
      onNotify(
        isJp
          ? '⚠️ 新しい在留期限（YYYY-MM-DD）を入力してください。'
          : '⚠️ Vui lòng nhập ngày hết hạn Visa mới (YYYY-MM-DD).',
        'error'
      );
      return;
    }
    const cleanCardNo = sanitizeResidenceCardNumber(visaCompleteModal.newCardNumber);
    const cleanRenewedAt =
      normalizeFlexibleDateToYmd(visaCompleteModal.renewedAt) || todayYmd;
    handleChangeVisaStage(visaCompleteModal.record, 'renewed_completed', {
      newExpiry: cleanExpiry,
      newResidenceCardNumber: cleanCardNo || undefined,
      renewedAt: cleanRenewedAt,
      note: visaCompleteModal.note.trim() || undefined,
    });
    setVisaCompleteModal(null);
  };

  const handleCompletePeriodicMendan = (rec: WeeklyFollowupRecord) => {
    const method = mendanMethodDrafts[rec.id] || rec.lastMendanMethod || 'オンライン';
    const note = (mendanNoteDrafts[rec.id] || '').trim();
    const updated = recordPeriodicMendanCompleted(rec, method, note, todayYmd, todayYmd);
    onSaveSingleRecord(updated, false);
    setMendanNoteDrafts((prev) => {
      if (prev[rec.id] === undefined) return prev;
      const next = { ...prev };
      delete next[rec.id];
      return next;
    });
    onNotify(
      isJp
        ? `🗓️ ${rec.fullName}: 本日の定期面談を記録しました（次回予定: ${updated.nextMendanDate} · 今週フォローも+7日自動繰越）`
        : `🗓️ ${rec.fullName}: Đã hoàn tất Mendan hôm nay (Lịch tới: ${updated.nextMendanDate} · Tự miễn nhắn tuần này +7 ngày)`,
      'success'
    );
  };

  const handleChangeLastMendanDate = (rec: WeeklyFollowupRecord, newDateYmd: string) => {
    if (
      newDateYmd &&
      !/^(19|20)\d{2}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(newDateYmd)
    ) {
      return;
    }
    const method = mendanMethodDrafts[rec.id] || rec.lastMendanMethod || 'オンライン';
    const note = (mendanNoteDrafts[rec.id] || '').trim();
    const updated = updatePeriodicLastMendanDate(rec, newDateYmd, method, note, todayYmd);
    onSaveSingleRecord(updated, false);
    if (updated.lastMendanDate) {
      const deferredNote = isWeeklyRecentMendanExempt(updated, todayYmd)
        ? isJp
          ? '（今週フォロー+7日自動繰越）'
          : ' (Tự miễn nhắn tuần này +7 ngày)'
        : '';
      onNotify(
        isJp
          ? `🗓️ ${rec.fullName}: 前回面談日を ${updated.lastMendanDate} に更新し、次回予定を ${updated.nextMendanDate} に自動計算しました${deferredNote}`
          : `🗓️ ${rec.fullName}: Đã cập nhật ngày Mendan gần nhất (${updated.lastMendanDate}) & tự tính lần tới: ${updated.nextMendanDate}${deferredNote}`,
        'success'
      );
    } else {
      onNotify(
        isJp
          ? `🗓️ ${rec.fullName}: 前回面談日をクリアしました`
          : `🗓️ ${rec.fullName}: Đã xóa ngày Mendan gần nhất`,
        'info'
      );
    }
  };

  const handleChangeNextMendanDate = (rec: WeeklyFollowupRecord, newNextYmd: string) => {
    if (
      newNextYmd &&
      !/^(19|20)\d{2}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/.test(newNextYmd)
    ) {
      return;
    }
    const updated = updatePeriodicNextMendanDate(rec, newNextYmd);
    onSaveSingleRecord(updated, false);
    onNotify(
      updated.nextMendanDate
        ? isJp
          ? `📅 ${rec.fullName}: 次回定期面談予定日を ${updated.nextMendanDate} に更新しました`
          : `📅 ${rec.fullName}: Đã chỉnh ngày Mendan tiếp theo thành ${updated.nextMendanDate}`
        : isJp
        ? `📅 ${rec.fullName}: 次回定期面談予定日の手動設定を解除しました`
        : `📅 ${rec.fullName}: Đã reset ngày Mendan tiếp theo`,
      'success'
    );
  };

  const handleSaveEditedMendanLog = (rec: WeeklyFollowupRecord) => {
    if (!editingMendanLog || editingMendanLog.recordId !== rec.id) return;
    const updated = editPeriodicMendanHistoryEntry(
      rec,
      editingMendanLog.entryId,
      editingMendanLog.date,
      editingMendanLog.method,
      editingMendanLog.note
    );
    onSaveSingleRecord(updated, false);
    setEditingMendanLog(null);
    onNotify(
      isJp
        ? `✏️ ${rec.fullName}: 定期面談履歴を更新しました（次回予定: ${updated.nextMendanDate || '未設定'}）`
        : `✏️ ${rec.fullName}: Đã sửa lịch sử Mendan (Lịch kế tiếp: ${updated.nextMendanDate || 'Chưa có'})`,
      'success'
    );
  };

  const handleDeleteMendanLog = (rec: WeeklyFollowupRecord, entryId: string) => {
    const updated = deletePeriodicMendanHistoryEntry(rec, entryId);
    onSaveSingleRecord(updated, false);
    if (editingMendanLog?.entryId === entryId) {
      setEditingMendanLog(null);
    }
    onNotify(
      isJp
        ? `🗑️ ${rec.fullName}: 定期面談履歴を削除し、予定日を再計算しました`
        : `🗑️ ${rec.fullName}: Đã xóa dòng lịch sử Mendan & tính lại lịch dự kiến`,
      'info'
    );
  };

  const handleDeleteTimelineEvent = (rec: WeeklyFollowupRecord, eventId: string) => {
    const updated = deletePeriodicTimelineEvent(rec, eventId);
    onSaveSingleRecord(updated, false);
    onNotify(
      isJp
        ? `🗑️ ${rec.fullName}: タイムライン項目を削除しました`
        : `🗑️ ${rec.fullName}: Đã xóa dòng khỏi Timeline`,
      'info'
    );
  };

  const handleOpenTransferModal = (rec: WeeklyFollowupRecord, suggestedResigDate: string) => {
    setTransferModal({
      record: rec,
      lastWorkDate: suggestedResigDate || todayYmd,
      paidLeaveDays: '0',
      resignationDate: suggestedResigDate || todayYmd,
      dormitoryMoveOutDate: suggestedResigDate || todayYmd,
      turnoverReasonCategory: 'salary_shift',
      notes: '',
      transferred: false,
      candidateNativeMsg: '',
      eigyoJapaneseMsg: '',
    });
  };

  const handleConfirmTransfer = () => {
    if (!transferModal) return;
    const cleanDate = normalizeFlexibleDateToYmd(transferModal.resignationDate) || todayYmd;
    const cleanLastWork =
      normalizeFlexibleDateToYmd(transferModal.lastWorkDate) || cleanDate;
    const cleanDormOut =
      normalizeFlexibleDateToYmd(transferModal.dormitoryMoveOutDate) || cleanDate;
    const parsedPaidLeave = Number(transferModal.paidLeaveDays);
    const paidLeaveDays = Number.isFinite(parsedPaidLeave) && parsedPaidLeave >= 0 ? Math.round(parsedPaidLeave) : 0;

    onTransferToResignation(transferModal.record, cleanDate, {
      lastWorkDate: cleanLastWork,
      paidLeaveDays,
      dormitoryMoveOutDate: cleanDormOut,
      turnoverReasonCategory: transferModal.turnoverReasonCategory,
      notes: transferModal.notes.trim() || undefined,
    });
    const msgs = buildTransferConfirmationMessages(
      transferModal.record,
      cleanDate,
      senderBirthYear
    );
    setTransferModal({
      ...transferModal,
      lastWorkDate: cleanLastWork,
      resignationDate: cleanDate,
      dormitoryMoveOutDate: cleanDormOut,
      transferred: true,
      candidateNativeMsg: msgs.candidateNativeMsg,
      eigyoJapaneseMsg: msgs.eigyoJapaneseMsg,
    });
  };

  const handleOpenSelfSupportModal = (rec: WeeklyFollowupRecord) => {
    const endDate = rec.supportEndDate || todayYmd;
    const recipient = rec.supportEndRecipientName || '';
    const note = rec.supportEndHandoverNote || '';
    const alreadySwitched = rec.reactionStatus === 'self_support_switched';
    const msgs = alreadySwitched
      ? buildSelfSupportTransitionMessages({
          record: rec,
          supportEndDate: endDate,
          recipientName: recipient,
          handoverNote: note,
          senderBirthYear,
        })
      : { candidateNativeMsg: '', eigyoJapaneseMsg: '' };
    setSelfSupportModal({
      record: rec,
      supportEndDate: endDate,
      recipientName: recipient,
      handoverNote: note,
      confirmed: alreadySwitched,
      candidateNativeMsg: msgs.candidateNativeMsg,
      eigyoJapaneseMsg: msgs.eigyoJapaneseMsg,
    });
  };

  const handleConfirmSelfSupport = () => {
    if (!selfSupportModal) return;
    const cleanEndDate =
      normalizeFlexibleDateToYmd(selfSupportModal.supportEndDate) || todayYmd;
    const legalDeadline = addDaysToYmd(cleanEndDate, 14);
    const updated: WeeklyFollowupRecord = normalizeWeeklyFollowupDates({
      ...selfSupportModal.record,
      reactionStatus: 'self_support_switched',
      supportEndDate: cleanEndDate,
      supportEndLegalDeadline: legalDeadline,
      supportEndRecipientName: selfSupportModal.recipientName.trim(),
      supportEndHandoverNote: selfSupportModal.handoverNote.trim(),
      updatedAt: new Date().toISOString(),
    });
    onSaveSingleRecord(updated, false);

    const msgs = buildSelfSupportTransitionMessages({
      record: updated,
      supportEndDate: cleanEndDate,
      recipientName: selfSupportModal.recipientName.trim(),
      handoverNote: selfSupportModal.handoverNote.trim(),
      senderBirthYear,
    });
    setSelfSupportModal({
      ...selfSupportModal,
      record: updated,
      supportEndDate: cleanEndDate,
      confirmed: true,
      candidateNativeMsg: msgs.candidateNativeMsg,
      eigyoJapaneseMsg: msgs.eigyoJapaneseMsg,
    });
    onNotify(
      isJp
        ? `🏢 「${updated.fullName}」を自社支援切替に更新しました（3-3号期限: ${legalDeadline} · 退職者管理には登録されません）`
        : `🏢 Đã chuyển "${updated.fullName}" sang Tự shien (Hạn 3-3: ${legalDeadline} · Không tạo hồ sơ nghỉ việc)`,
      'success'
    );
  };

  const handleCopyWeeklySummary = async () => {
    const summaryText = buildWeeklyFollowupSummaryText(
      normalizedRecords,
      todayYmd,
      isJp ? 'jp' : 'vi'
    );
    await copyTextSafely(summaryText);
    setWeeklySummaryModal(summaryText);
    onNotify(
      isJp
        ? '📋 週次フォローサマリーをコピーしました'
        : '📋 Đã copy báo cáo tổng hợp tuần vào khay nhớ tạm',
      'success'
    );
  };

  return (
    <div className="space-y-4">
      {/* HEADER CARD */}
      <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="flex flex-wrap items-center gap-2 text-base font-bold text-[#0F172A]">
              <MessageCircle className="h-5 w-5 text-emerald-600" />
              {isJp
                ? '支援中特定技能一覧（週次フォロー・ビザ・定期面談統合管理）'
                : 'DS Tokutei đang shien · 支援中特定技能一覧'}
              <span className="rounded-md border border-emerald-200 bg-emerald-50 px-2 py-0.5 font-mono text-xs font-bold text-emerald-700 tabular-nums">
                {summaryStats.total} {isJp ? '名' : 'nhân sự'}
              </span>
            </h2>
            <p className="mt-1 text-xs text-[#64748B]">
              {isJp
                ? '週次チェックイン（年末調整含む5トピック）・在留資格手続き種別・3ヶ月定期面談の次回予測を一画面で管理。'
                : 'Quản lý khép kín hỏi thăm hàng tuần (5 chủ đề gồm Nenmatsu Chosei), phân loại thủ tục Visa & Mendan định kỳ 3 tháng.'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Sender Birth Year setting */}
            <label
              title={
                isJp
                  ? '担当者（あなた）の生年：ベトナム語メッセージの anh/chị/bạn/em 自動判定に使用します'
                  : 'Năm sinh của bạn (người nhắn) để tự động chia xưng hô anh/chị/bạn/em'
              }
              className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1 text-xs font-semibold text-[#334155] whitespace-nowrap shrink-0"
            >
              <span>{isJp ? '担当者生年:' : 'Năm sinh người nhắn:'}</span>
              <input
                type="number"
                min={1950}
                max={2015}
                value={senderBirthYear}
                onChange={(e) => {
                  const val = Math.round(Number(e.target.value));
                  if (Number.isFinite(val)) {
                    setSenderBirthYear(val);
                  }
                }}
                className="w-16 rounded border border-[#CBD5E1] bg-white px-1.5 py-0.5 text-center font-mono text-xs font-bold text-[#0F172A] tabular-nums"
              />
            </label>

            {/* Periodic Mendan Calendar Booking Link setting */}
            <label
              title={
                isJp
                  ? 'トピック4（生活・面談フォロー）や定期面談リマインドに自動挿入される予約カレンダーURL'
                  : 'Link đặt lịch Google Calendar tự động chèn vào Chủ đề 4 & nhắc Mendan 3 tháng'
              }
              className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1 text-xs font-semibold text-[#334155] whitespace-nowrap shrink-0"
            >
              <span>🗓️ {isJp ? '面談予約URL:' : 'Link đặt lịch Mendan:'}</span>
              <input
                type="url"
                value={mendanBookingUrl}
                onChange={(e) => setMendanBookingUrl(e.target.value)}
                onBlur={() => {
                  if (!mendanBookingUrl.trim()) {
                    setMendanBookingUrl(DEFAULT_WEEKLY_MENDAN_BOOKING_URL);
                  }
                }}
                placeholder={DEFAULT_WEEKLY_MENDAN_BOOKING_URL}
                className="w-44 rounded border border-[#CBD5E1] bg-white px-2 py-0.5 font-mono text-[11px] text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
              />
            </label>

            <input
              ref={fileImportRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => void handleFileImport(e)}
            />
            <input
              ref={batchCardInputRef}
              type="file"
              accept="image/*,.pdf"
              multiple
              className="hidden"
              onChange={(e) => void handleBatchResidenceCardOcr(e)}
            />
            <button
              type="button"
              onClick={() => setAddModalOpen(true)}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Plus className="h-3.5 w-3.5" />
              {isJp ? '対象者追加' : 'Thêm người theo dõi'}
            </button>
            <button
              type="button"
              onClick={() => fileImportRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Upload className="h-3.5 w-3.5 text-emerald-600" />
              {isJp ? 'Excel / CSV読込' : 'Nhập Excel / CSV'}
            </button>
            <button
              type="button"
              onClick={() => setSheetsModalOpen(true)}
              className="inline-flex items-center gap-1.5 rounded-md border border-blue-200 bg-blue-50 px-3 py-1.5 text-xs font-semibold text-blue-700 hover:bg-blue-100 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Link2 className="h-3.5 w-3.5" />
              {isJp ? 'Googleシート同期 / 貼付' : 'Đồng bộ Google Sheet / Dán'}
            </button>
            <button
              type="button"
              disabled={Boolean(batchOcrProgress)}
              onClick={() => batchCardInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md border border-indigo-200 bg-indigo-50 px-3 py-1.5 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <CreditCard className="h-3.5 w-3.5" />
              {isJp ? '在留カード一括読込' : 'Đọc nhiều Thẻ Ngoại Kiều'}
            </button>
            {normalizedRecords.length > 0 && (
              <>
                <button
                  type="button"
                  onClick={() => void handleCopyWeeklySummary()}
                  className="inline-flex items-center gap-1.5 rounded-md border border-emerald-200 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <Copy className="h-3.5 w-3.5" />
                  {isJp ? '📋 週次サマリーコピー' : '📋 Copy báo cáo tuần'}
                </button>
                <button
                  type="button"
                  onClick={() => exportWeeklyFollowupsToExcel(normalizedRecords)}
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  {isJp ? 'Excel出力' : 'Xuất Excel'}
                </button>
                <button
                  type="button"
                  onClick={() => setBulkDeleteConfirmOpen(true)}
                  className="inline-flex items-center gap-1.5 rounded-md border border-rose-200 bg-rose-50 px-3 py-1.5 text-xs font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  {isJp ? '一括削除（リスト全消去）' : 'Xóa tất cả'}
                </button>
              </>
            )}
          </div>
        </div>

        {batchOcrProgress && (
          <div className="mt-3 flex items-center gap-2 rounded-md border border-indigo-200 bg-indigo-50 px-3 py-2 text-xs text-indigo-800">
            <Loader2 className="h-4 w-4 animate-spin shrink-0" />
            <span>
              {isJp
                ? `在留カードAI解析中 (${batchOcrProgress.current}/${batchOcrProgress.total}): ${batchOcrProgress.fileName}`
                : `Đang đọc thẻ ngoại kiều (${batchOcrProgress.current}/${batchOcrProgress.total}): ${batchOcrProgress.fileName}`}
            </span>
          </div>
        )}

        {/* KPI BAR (3 CONTACT STATES + EXCLUDED + SELF-SUPPORT) */}
        <div className="mt-4 grid grid-cols-2 gap-2.5 sm:grid-cols-5">
          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) =>
                prev === 'not_contacted' ? 'all' : 'not_contacted'
              )
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'not_contacted'
                ? 'border-rose-400 bg-rose-50'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-rose-200'
            }`}
          >
            <div className="text-[11px] font-semibold text-rose-700">
              {isJp ? '🔴 未連絡（今週未送信）' : '🔴 未連絡（Chưa nhắn tuần này）'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.notContacted}
            </div>
          </button>

          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) =>
                prev === 'waiting_reply' ? 'all' : 'waiting_reply'
              )
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'waiting_reply'
                ? 'border-amber-400 bg-amber-50'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-amber-200'
            }`}
          >
            <div className="text-[11px] font-semibold text-amber-800">
              {isJp ? '🟡 連絡済・返信待ち' : '🟡 連絡済・返信待ち（Chờ trả lời）'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.waitingReply}
            </div>
          </button>

          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) =>
                prev === 'reply_confirmed' ? 'all' : 'reply_confirmed'
              )
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'reply_confirmed'
                ? 'border-emerald-400 bg-emerald-50'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-emerald-200'
            }`}
          >
            <div className="text-[11px] font-semibold text-emerald-700">
              {isJp ? '🟢 返信確認済（今週完了）' : '🟢 返信確認済（Đã phản hồi）'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.replyConfirmed}
            </div>
          </button>

          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) => (prev === 'excluded' ? 'all' : 'excluded'))
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'excluded'
                ? 'border-slate-400 bg-slate-100'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-slate-300'
            }`}
          >
            <div className="text-[11px] font-semibold text-[#475569]">
              {isJp ? '📤 退職予定（対象外）' : '📤 Đã chuyển nghỉ việc'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.excluded}
            </div>
          </button>

          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) =>
                prev === 'self_support' ? 'all' : 'self_support'
              )
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'self_support'
                ? 'border-indigo-400 bg-indigo-50'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-indigo-200'
            }`}
          >
            <div className="text-[11px] font-semibold text-indigo-800">
              {isJp ? '🏢 自社支援切替（支援終了）' : '🏢 Tự shien (Kết thúc ủy thác)'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.selfSupport}
            </div>
          </button>
        </div>

        {/* FILTER & SEARCH BAR */}
        <div className="mt-3 flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              onClick={() => setWeekdayFilter('all')}
              className={`rounded-md px-2.5 py-1 text-xs font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                weekdayFilter === 'all'
                  ? 'bg-[#0F172A] text-white'
                  : 'border border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
              }`}
            >
              {isJp ? `すべて (${summaryStats.total})` : `Tất cả (${summaryStats.total})`}
            </button>
            {WEEKLY_WEEKDAY_OPTIONS.map((wd) => (
              <button
                key={wd}
                type="button"
                onClick={() => setWeekdayFilter(wd)}
                className={`rounded-md px-2.5 py-1 text-xs font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                  weekdayFilter === wd
                    ? 'bg-[#16A34A] text-white'
                    : 'border border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                }`}
              >
                {wd} ({summaryStats.byWeekday[wd] || 0})
              </button>
            ))}
            <button
              type="button"
              onClick={() =>
                setStatusFilter((prev) =>
                  prev === 'waiting_reply' ? 'all' : 'waiting_reply'
                )
              }
              className={`inline-flex items-center gap-1 rounded-md px-2.5 py-1 text-xs font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                statusFilter === 'waiting_reply'
                  ? 'border border-amber-500 bg-amber-500 text-white'
                  : 'border border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
              }`}
            >
              <Clock className="h-3 w-3" />
              {isJp
                ? `⏳ 返信待ちのみ (${summaryStats.waitingReply})`
                : `⏳ 返信待ちのみ (Chờ trả lời: ${summaryStats.waitingReply})`}
            </button>
            {(statusFilter !== 'all' ||
              visaFilter !== 'all' ||
              procedureFilter !== 'all' ||
              companyFilter !== 'all' ||
              mendanFilter !== 'all') && (
              <button
                type="button"
                onClick={() => {
                  setStatusFilter('all');
                  setVisaFilter('all');
                  setProcedureFilter('all');
                  setCompanyFilter('all');
                  setMendanFilter('all');
                }}
                className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-slate-100 px-2 py-1 text-[11px] font-semibold text-slate-700 hover:bg-slate-200 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <X className="h-3 w-3" />
                {isJp ? '絞込解除' : 'Hiện tất cả'}
              </button>
            )}
          </div>

          <div className="relative min-w-[240px] flex-1 max-w-sm">
            <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-[#94A3B8]" />
            <input
              type="text"
              value={searchDraft}
              onChange={(e) => setSearchDraft(e.target.value)}
              placeholder={
                isJp
                  ? '氏名・企業名・在留カード番号・メモで検索...'
                  : 'Tìm theo tên, công ty, số thẻ, năm sinh, ghi chú...'
              }
              className="w-full rounded-md border border-[#E2E8F0] bg-white py-1.5 pl-8 pr-7 text-xs text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
            />
            {searchDraft && (
              <button
                type="button"
                onClick={() => setSearchDraft('')}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-[#94A3B8] hover:text-[#0F172A] cursor-pointer"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* VISA RENEWAL QUICK FILTER BAR */}
        <div className="mt-2.5 flex flex-wrap items-center gap-1.5 border-t border-[#F1F5F9] pt-2.5">
          <span className="text-[11px] font-bold text-[#475569] whitespace-nowrap shrink-0">
            {isJp ? '🛂 ビザ更新管理:' : '🛂 Quản lý gia hạn Visa:'}
          </span>
          {(
            [
              {
                key: 'all',
                labelJa: 'すべて',
                labelVi: 'Tất cả',
                activeClass: 'bg-[#0F172A] text-white border-[#0F172A]',
                idleClass: 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]',
              },
              {
                key: 'action_needed',
                labelJa: `🛂 ビザ要対応のみ (${summaryStats.visaCounts.actionNeeded})`,
                labelVi: `🛂 Cần xử lý Visa (${summaryStats.visaCounts.actionNeeded})`,
                activeClass: 'border-rose-600 bg-rose-600 text-white',
                idleClass: 'border-rose-200 bg-rose-50 text-rose-700 hover:bg-rose-100',
              },
              {
                key: 'intent_confirming',
                labelJa: `🟠 意向確認前 (${summaryStats.visaCounts.intent_confirming})`,
                labelVi: `🟠 Chưa hỏi ý định (${summaryStats.visaCounts.intent_confirming})`,
                activeClass: 'border-amber-500 bg-amber-500 text-white',
                idleClass: 'border-amber-200 bg-amber-50 text-amber-800 hover:bg-amber-100',
              },
              {
                key: 'preparing_docs',
                labelJa: `📝 書類準備中 (${summaryStats.visaCounts.preparing_docs})`,
                labelVi: `📝 Chuẩn bị hồ sơ (${summaryStats.visaCounts.preparing_docs})`,
                activeClass: 'border-violet-600 bg-violet-600 text-white',
                idleClass: 'border-violet-200 bg-violet-50 text-violet-800 hover:bg-violet-100',
              },
              {
                key: 'nyukan_applying',
                labelJa: `🛂 申請中 (${summaryStats.visaCounts.nyukan_applying})`,
                labelVi: `🛂 Đang xin Nyukan (${summaryStats.visaCounts.nyukan_applying})`,
                activeClass: 'border-sky-600 bg-sky-600 text-white',
                idleClass: 'border-sky-200 bg-sky-50 text-sky-800 hover:bg-sky-100',
              },
              {
                key: 'renewed_completed',
                labelJa: `🎉 更新完了 (${summaryStats.visaCounts.renewed_completed})`,
                labelVi: `🎉 Đã xong Visa mới (${summaryStats.visaCounts.renewed_completed})`,
                activeClass: 'border-teal-600 bg-teal-600 text-white',
                idleClass: 'border-teal-200 bg-teal-50 text-teal-800 hover:bg-teal-100',
              },
            ] as const
          ).map((chip) => {
            const isActive = visaFilter === chip.key;
            return (
              <button
                key={chip.key}
                type="button"
                onClick={() =>
                  setVisaFilter((prev) =>
                    prev === chip.key && chip.key !== 'all' ? 'all' : chip.key
                  )
                }
                className={`rounded-md border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer transition-colors ${
                  isActive ? chip.activeClass : chip.idleClass
                }`}
              >
                {isJp ? chip.labelJa : chip.labelVi}
              </button>
            );
          })}
        </div>

        {/* PROCEDURE TYPE + MENDAN ALERT CHIPS */}
        <div className="mt-2 flex flex-wrap items-center gap-1.5 border-t border-[#F1F5F9] pt-2">
          <span className="text-[11px] font-bold text-[#475569] whitespace-nowrap shrink-0">
            {isJp ? '📑 手続き種別:' : '📑 Loại thủ tục:'}
          </span>
          <button
            type="button"
            onClick={() => setProcedureFilter('all')}
            className={`rounded-md border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
              procedureFilter === 'all'
                ? 'border-[#0F172A] bg-[#0F172A] text-white'
                : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
            }`}
          >
            {isJp ? 'すべて' : 'Tất cả'}
          </button>
          {WEEKLY_VISA_PROCEDURE_OPTIONS.map((proc) => {
            const meta = WEEKLY_VISA_PROCEDURE_META[proc];
            const active = procedureFilter === proc;
            return (
              <button
                key={proc}
                type="button"
                onClick={() =>
                  setProcedureFilter((prev) => (prev === proc ? 'all' : proc))
                }
                className={`rounded-md border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                  active
                    ? 'border-indigo-600 bg-indigo-600 text-white'
                    : `${meta.badgeClass} hover:opacity-90`
                }`}
              >
                {isJp ? meta.labelJa : meta.labelVi} ({summaryStats.procedureCounts[proc] || 0})
              </button>
            );
          })}

          <button
            type="button"
            onClick={() =>
              setMendanFilter((prev) => (prev === 'due_soon' ? 'all' : 'due_soon'))
            }
            className={`ml-auto rounded-md border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
              mendanFilter === 'due_soon'
                ? 'border-orange-600 bg-orange-600 text-white'
                : 'border-orange-200 bg-orange-50 text-orange-800 hover:bg-orange-100'
            }`}
          >
            {isJp
              ? `🗓️ 定期面談要対応 (${summaryStats.mendanDueCount})`
              : `🗓️ Cần Mendan định kỳ 3T (${summaryStats.mendanDueCount})`}
          </button>
        </div>

        {/* DYNAMIC RECEIVING COMPANY CHIPS */}
        {dynamicCompanyOptions.length > 0 && (
          <div className="mt-2 flex flex-wrap items-center gap-1.5 border-t border-[#F1F5F9] pt-2">
            <span className="text-[11px] font-bold text-[#475569] whitespace-nowrap shrink-0">
              {isJp ? '🏢 受入企業:' : '🏢 Công ty:'}
            </span>
            <button
              type="button"
              onClick={() => setCompanyFilter('all')}
              className={`rounded-md border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
                companyFilter === 'all'
                  ? 'border-[#16A34A] bg-emerald-50 text-[#16A34A]'
                  : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
              }`}
            >
              {isJp ? '全企業' : 'Tất cả'} ({dynamicCompanyOptions.length})
            </button>
            {dynamicCompanyOptions.map((c) => {
              const active = companyFilter === c.name;
              return (
                <button
                  key={c.name}
                  type="button"
                  onClick={() =>
                    setCompanyFilter((prev) => (prev === c.name ? 'all' : c.name))
                  }
                  className={`rounded-md border px-2 py-0.5 text-[11px] font-medium whitespace-nowrap shrink-0 tabular-nums cursor-pointer ${
                    active
                      ? 'border-[#16A34A] bg-[#16A34A] text-white font-semibold'
                      : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#334155] hover:bg-slate-100'
                  }`}
                >
                  {c.name} ({c.count})
                </button>
              );
            })}
          </div>
        )}
        {/* VIEW MODE SWITCHER BAR */}
        <div className="mt-2 flex flex-wrap items-center justify-between gap-2 border-t border-[#F1F5F9] pt-2">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="text-[11px] font-bold text-[#475569] whitespace-nowrap shrink-0">
              {isJp ? '🖥️ 表示切替:' : '🖥️ Chế độ hiển thị:'}
            </span>
            {(
              [
                { key: 'list', label: isJp ? '📋 リスト表示' : '📋 Danh sách gọn' },
                { key: 'card', label: isJp ? '🗂️ カード表示' : '🗂️ Dạng thẻ chi tiết' },
                { key: 'company', label: isJp ? '🏢 企業別表示' : '🏢 Theo công ty' },
              ] as const
            ).map((vm) => (
              <button
                key={vm.key}
                type="button"
                onClick={() => setViewMode(vm.key)}
                className={`rounded-md border px-2.5 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer transition-colors ${
                  viewMode === vm.key
                    ? 'border-[#0F172A] bg-[#0F172A] text-white'
                    : 'border-[#E2E8F0] bg-white text-[#475569] hover:bg-[#F8FAFC]'
                }`}
              >
                {vm.label}
              </button>
            ))}
          </div>
          <span className="text-[11px] text-[#64748B] tabular-nums">
            {isJp
              ? `表示中: ${visibleItems.length} / ${filteredAndSorted.length}名`
              : `Đang hiển thị: ${visibleItems.length} / ${filteredAndSorted.length} người`}
          </span>
        </div>
      </div>

      {/* CARDS / COMPACT LIST / COMPANY VIEW */}
      {filteredAndSorted.length === 0 ? (
        <div className="rounded-lg border border-dashed border-[#CBD5E1] bg-white p-10 text-center">
          <MessageCircle className="mx-auto h-8 w-8 text-[#94A3B8]" />
          <p className="mt-2 text-sm font-semibold text-[#334155]">
            {normalizedRecords.length === 0
              ? isJp
                ? '週1回フォロー対象者がまだ登録されていません。'
                : 'Chưa có danh sách nhân sự hỏi thăm hàng tuần.'
              : isJp
              ? '条件に一致する対象者がいません。'
              : 'Không có hồ sơ nào khớp điều kiện lọc.'}
          </p>
          <p className="mt-1 text-xs text-[#64748B]">
            {isJp
              ? '上の「Googleシート同期 / 貼付」「Excel / CSV読込」「対象者追加」からすぐ登録できます。'
              : 'Hãy dùng nút "Đồng bộ Google Sheet / Dán", "Nhập Excel / CSV" hoặc "Thêm người theo dõi" ở trên.'}
          </p>
        </div>
      ) : (() => {
        const renderSingleCard = ({
          record,
          schedule,
          mendanInfo,
        }: (typeof visibleItems)[number]) => {
            const linkedCand = matchWeeklyRecordToCandidate(record, candidates);
            const visaAlert = assessVisaExpiryForResignation(
              record.visaExpiry || linkedCand?.visaExpiry
            );
            const weeklyVisaAutoAlert = assessWeeklyVisaRenewalAlert(
              record,
              linkedCand,
              todayYmd
            );
            const residenceBadge = resolveWeeklyResidenceStatusBadge(
              record.visaStatus || linkedCand?.visaStatus
            );
            const procMeta = WEEKLY_VISA_PROCEDURE_META[record.visaProcedureType || 'koshin'];
            const activeTopic = getActiveTopic(record);
            const activeLang = getActiveLang(record);
            const messageText = getActiveMessageText(record, linkedCand);
            const isOcrBusy = ocrLoadingId === record.id;
            const pronounInfo = resolveVietnamesePronouns(record, senderBirthYear);
            const effectiveJoinDate =
              record.joinDate ||
              (linkedCand?.expectedJoinDate
                ? normalizeFlexibleDateToYmd(linkedCand.expectedJoinDate)
                : '') ||
              '';
            const tenureInfo = assessWeeklyTenureAndJoinStatus(effectiveJoinDate, todayYmd);
            const historyLogs = record.historyLogs || [];
            const latestHistoryLog = historyLogs[0];
            const latestRepliedLog = historyLogs.find((h) => Boolean(h.replyConfirmedAt || h.replySummary));
            const sentDayDiff = record.lastContactDate
              ? Math.max(0, diffDaysFromYmd(record.lastContactDate, todayYmd))
              : null;
            const isHistoryOpen = Boolean(expandedHistoryIds[record.id]);
            const isTimelineOpen = Boolean(expandedTimelineIds[record.id]);
            const timelineEvents = record.lifecycleTimeline || [];
            const mendanHistory = record.mendanHistory || [];
            const isExcludedOrSelfSupport =
              record.reactionStatus === 'resigning_excluded' ||
              record.reactionStatus === 'self_support_switched';
            const selectedReaction =
              replyReactionDrafts[record.id] ||
              (isExcludedOrSelfSupport ? 'good' : record.reactionStatus);
            const replyInputValue =
              replyDrafts[record.id] !== undefined
                ? replyDrafts[record.id]
                : record.memo || '';

            const scheduleBadgeClass =
              schedule.tone === 'rose'
                ? 'border-rose-200 bg-rose-50 text-rose-700'
                : schedule.tone === 'amber'
                ? 'border-amber-200 bg-amber-50 text-amber-800'
                : schedule.tone === 'emerald'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                : schedule.tone === 'indigo'
                ? 'border-indigo-200 bg-indigo-50 text-indigo-800'
                : 'border-slate-300 bg-slate-100 text-slate-600';

            return (
              <div
                key={record.id}
                className={`rounded-lg border bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] transition-colors ${
                  record.reactionStatus === 'resigning_excluded'
                    ? 'border-slate-300 bg-slate-50/60 opacity-85'
                    : record.reactionStatus === 'self_support_switched'
                    ? 'border-indigo-200 bg-indigo-50/20'
                    : schedule.tone === 'rose'
                    ? 'border-rose-200'
                    : 'border-[#E2E8F0]'
                }`}
              >
                {/* CARD HEADER (2-TIER LAYOUT TO PREVENT COLUMN SQUEEZE) */}
                <div className="flex flex-col gap-2">
                  {/* ROW 1: NAME + STATUS BADGES + WORKPLACE & CONTACT METADATA */}
                  <div className="w-full space-y-1.5">
                    <div className="flex flex-1 min-w-[280px] flex-wrap items-center gap-1.5">
                      {record.managementCode && (
                        <span className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-1.5 py-0.5 font-mono text-[11px] font-semibold text-[#475569] tabular-nums whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word]">
                          {record.managementCode}
                        </span>
                      )}
                      <h3 className="text-[1.1rem] leading-snug font-bold text-[#0F172A] whitespace-nowrap [word-break:keep-all] [overflow-wrap:break-word]">
                        {record.fullName}
                      </h3>
                      {record.nationality && (
                        <span className="rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[11px] font-medium text-[#334155] whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word]">
                          {record.nationality}
                        </span>
                      )}
                      <span
                        className={`rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word] ${residenceBadge.badgeClass}`}
                      >
                        {isJp ? residenceBadge.labelJa : residenceBadge.labelVi}
                      </span>
                      <span
                        className={`rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word] ${procMeta.badgeClass}`}
                      >
                        {isJp ? procMeta.labelJa : procMeta.labelVi}
                      </span>
                      {!isExcludedOrSelfSupport && (
                        <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[10px] font-bold text-emerald-800 whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word]">
                          {isJp ? '🏢 支援区分：自社管理' : '🏢 Hỗ trợ: Tự quản lý'}
                        </span>
                      )}
                      {isExcludedOrSelfSupport ? (
                        <span
                          className={`rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums [word-break:keep-all] [overflow-wrap:break-word] ${scheduleBadgeClass}`}
                        >
                          {isJp ? schedule.badgeJa : schedule.badgeVi}
                        </span>
                      ) : (
                        <div className="inline-flex flex-wrap items-center gap-1.5 shrink-0">
                          <select
                            aria-label={
                              isJp ? '週次連絡ステータス変更' : 'Đổi trạng thái liên lạc tuần'
                            }
                            value={
                              schedule.kind === 'waiting_reply' ||
                              schedule.kind === 'reply_confirmed'
                                ? schedule.kind
                                : 'not_contacted'
                            }
                            onChange={(e) =>
                              handleChangeWeeklyContactState(
                                record,
                                e.target.value as WeeklyFollowupContactState
                              )
                            }
                            title={
                              isJp
                                ? 'クリックして週次連絡ステータスを手動変更・取り消し'
                                : 'Bấm để đổi nhanh hoặc hoàn tác trạng thái liên lạc tuần'
                            }
                            className={`rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums cursor-pointer focus:outline-none ${scheduleBadgeClass}`}
                          >
                            <option value="not_contacted">
                              {schedule.kind === 'not_contacted'
                                ? isJp
                                  ? schedule.badgeJa
                                  : schedule.badgeVi
                                : isJp
                                ? '🔴 未連絡（今週未送信）'
                                : '🔴 未連絡（Chưa nhắn tuần này）'}
                            </option>
                            <option value="waiting_reply">
                              {schedule.kind === 'waiting_reply'
                                ? isJp
                                  ? schedule.badgeJa
                                  : schedule.badgeVi
                                : isJp
                                ? '🟡 連絡済・返信待ち'
                                : '🟡 連絡済・返信待ち（Chờ trả lời）'}
                            </option>
                            <option value="reply_confirmed">
                              {schedule.kind === 'reply_confirmed'
                                ? isJp
                                  ? schedule.badgeJa
                                  : schedule.badgeVi
                                : isJp
                                ? '🟢 返信確認済（今週完了）'
                                : '🟢 返信確認済（Đã phản hồi）'}
                            </option>
                          </select>
                          {(schedule.kind === 'waiting_reply' ||
                            schedule.kind === 'reply_confirmed') && (
                            <button
                              type="button"
                              onClick={() =>
                                handleChangeWeeklyContactState(record, 'not_contacted')
                              }
                              title={
                                isJp
                                  ? '誤送信・誤記録を取り消して「🔴 未連絡」に戻す（送信日時もクリア）'
                                  : 'Hoàn tác về 🔴 Chưa nhắn tuần này & xóa mốc giờ gửi'
                              }
                              className="inline-flex items-center gap-1 rounded border border-rose-200 bg-rose-50 px-2 py-0.5 text-[11px] font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                            >
                              {isJp ? '↩️ 未連絡に戻す' : '↩️ Hoàn tác chưa nhắn'}
                            </button>
                          )}
                        </div>
                      )}
                      {isWeeklyRecentMendanExempt(record, todayYmd) && (
                        <span
                          title={
                            isJp
                              ? `直近（${record.lastMendanDate || ''}）に定期面談実施済みのため今週の週次連絡を自動スキップ（次回: ${record.nextScheduledDate || ''}）`
                              : `Đã Mendan định kỳ (${record.lastMendanDate || ''}) nên tự miễn nhắn tuần này (lịch tới: ${record.nextScheduledDate || ''})`
                          }
                          className="inline-flex items-center gap-1 rounded border border-teal-300 bg-teal-50 px-2 py-0.5 text-[11px] font-bold text-teal-800 whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word]"
                        >
                          ✨ 直近面談済・今週フォロー免除
                        </span>
                      )}
                      {weeklyVisaAutoAlert.isAlert && (
                        <span
                          className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums [word-break:keep-all] [overflow-wrap:break-word] ${
                            weeklyVisaAutoAlert.tone === 'rose'
                              ? 'border-rose-300 bg-rose-50 text-rose-700'
                              : weeklyVisaAutoAlert.tone === 'sky'
                              ? 'border-sky-300 bg-sky-50 text-sky-800'
                              : weeklyVisaAutoAlert.tone === 'violet'
                              ? 'border-violet-300 bg-violet-50 text-violet-800'
                              : weeklyVisaAutoAlert.tone === 'emerald'
                              ? 'border-teal-300 bg-teal-50 text-teal-800'
                              : 'border-amber-300 bg-amber-50 text-amber-800'
                          }`}
                        >
                          {isJp ? weeklyVisaAutoAlert.badgeJa : weeklyVisaAutoAlert.badgeVi}
                        </span>
                      )}
                      {!weeklyVisaAutoAlert.isAlert && visaAlert && (
                        <span
                          className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums [word-break:keep-all] [overflow-wrap:break-word] ${
                            visaAlert.status === 'expired' || visaAlert.status === 'critical'
                              ? 'border-rose-300 bg-rose-50 text-rose-700'
                              : 'border-amber-300 bg-amber-50 text-amber-800'
                          }`}
                        >
                          <AlertTriangle className="h-3 w-3" />
                          {visaAlert.label}
                        </span>
                      )}
                      {record.reactionStatus === 'self_support_switched' &&
                        record.supportEndLegalDeadline && (
                          <span className="inline-flex items-center gap-1 rounded border border-indigo-300 bg-indigo-50 px-2 py-0.5 font-mono text-[11px] font-bold text-indigo-800 whitespace-nowrap shrink-0 tabular-nums [word-break:keep-all] [overflow-wrap:break-word]">
                            {record.supportEndHandoverCompleted
                              ? `✅ 3-3済 (${record.supportEndDate || ''})`
                              : `⏰ 3-3期限: ${record.supportEndLegalDeadline}`}
                          </span>
                        )}
                      {record.replyPersonalityInsight && (
                        <span
                          className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word] ${
                            record.replyPersonalityInsight.riskLevel === 'high'
                              ? 'border-rose-300 bg-rose-50 text-rose-700'
                              : record.replyPersonalityInsight.riskLevel === 'medium'
                              ? 'border-amber-300 bg-amber-50 text-amber-800'
                              : 'border-emerald-300 bg-emerald-50 text-emerald-700'
                          }`}
                          title={
                            isJp
                              ? record.replyPersonalityInsight.criteria4Advice.approachJa
                              : record.replyPersonalityInsight.criteria4Advice.approachVi
                          }
                        >
                          🧠{' '}
                          {isJp
                            ? record.replyPersonalityInsight.personalityTypeJa
                            : record.replyPersonalityInsight.personalityTypeVi}
                        </span>
                      )}
                      {tenureInfo.isUnder3Months && !isExcludedOrSelfSupport && (
                        <span className="inline-flex items-center gap-1 rounded border border-amber-300 bg-amber-50 px-2 py-0.5 text-[11px] font-bold text-amber-800 whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word]">
                          {isJp ? tenureInfo.newHireBadgeJa : tenureInfo.newHireBadgeVi}
                        </span>
                      )}
                      {linkedCand && onOpenCandidateProfile && (
                        <button
                          type="button"
                          onClick={() => onOpenCandidateProfile(linkedCand)}
                          className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap shrink-0 [word-break:keep-all] [overflow-wrap:break-word] cursor-pointer"
                        >
                          <UserCheck className="h-3 w-3" />
                          {isJp ? 'CRMプロフィール' : 'Mở hồ sơ CRM'}
                        </button>
                      )}
                    </div>

                    <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-[#475569] [word-break:keep-all] [overflow-wrap:break-word]">
                      <span className="[word-break:keep-all] [overflow-wrap:break-word]">
                        🏢{' '}
                        <strong className="text-[#0F172A] [word-break:keep-all] [overflow-wrap:break-word]">
                          {record.companyName || (isJp ? '企業未設定' : 'Chưa rõ công ty')}
                        </strong>
                        {record.workplaceName ? ` · ${record.workplaceName}` : ''}
                      </span>
                      <span className="font-mono tabular-nums whitespace-nowrap [word-break:keep-all] [overflow-wrap:break-word]">
                        <Calendar className="mr-1 inline h-3 w-3 text-[#64748B]" />
                        {isJp ? '前回:' : 'Nhắn gần nhất:'}{' '}
                        <strong>{record.lastSentAt || record.lastContactDate || '—'}</strong> →{' '}
                        {isJp ? '次回:' : 'Lịch tới:'}{' '}
                        <strong>{record.nextScheduledDate || '—'}</strong>
                      </span>
                      {record.lastReplyAt && (
                        <span className="font-mono text-emerald-700 tabular-nums whitespace-nowrap [word-break:keep-all] [overflow-wrap:break-word]">
                          💬 {isJp ? '最終返信:' : 'Phản hồi:'} <strong>{record.lastReplyAt}</strong>
                        </span>
                      )}
                      {record.residenceCardNumber && (
                        <span className="font-mono tabular-nums whitespace-nowrap [word-break:keep-all] [overflow-wrap:break-word]">
                          🪪 {record.residenceCardNumber}
                          {record.visaExpiry ? ` (${record.visaExpiry})` : ''}
                        </span>
                      )}
                      {record.fbName && (
                        <span className="[word-break:keep-all] [overflow-wrap:break-word]">
                          💬 FB: {record.fbName}
                        </span>
                      )}
                      {record.phone && (
                        <span className="font-mono whitespace-nowrap [word-break:keep-all] [overflow-wrap:break-word]">
                          📞 {record.phone}
                        </span>
                      )}
                    </div>

                    {/* INLINE BIRTH YEAR / BIRTHDATE / GENDER FOR PRONOUNS */}
                    <div className="flex flex-wrap items-center gap-2 pt-1 text-[11px] [word-break:keep-all] [overflow-wrap:break-word]">
                      <label className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[#475569] whitespace-nowrap">
                        <span>{isJp ? '生年:' : 'Năm sinh:'}</span>
                        <input
                          type="number"
                          min={1950}
                          max={2015}
                          placeholder="1998"
                          value={record.birthYear || ''}
                          onChange={(e) => {
                            const rawVal = e.target.value;
                            const yr = parseBirthYearFromFlexibleInput(rawVal);
                            onSaveSingleRecord(
                              {
                                ...record,
                                birthYear: yr,
                                updatedAt: new Date().toISOString(),
                              },
                              false
                            );
                          }}
                          className="w-14 rounded border border-[#CBD5E1] bg-white px-1 py-0.5 text-center font-mono text-[11px] font-semibold text-[#0F172A] tabular-nums"
                        />
                      </label>

                      <label className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[#475569] whitespace-nowrap">
                        <span>{isJp ? '生年月日:' : 'Ngày sinh:'}</span>
                        <input
                          type="date"
                          value={record.birthDate || ''}
                          onChange={(e) => {
                            const val = e.target.value;
                            onSaveSingleRecord(
                              {
                                ...record,
                                birthDate: val,
                                birthYear:
                                  parseBirthYearFromFlexibleInput(undefined, val) ||
                                  record.birthYear,
                                updatedAt: new Date().toISOString(),
                              },
                              false
                            );
                          }}
                          className="rounded border border-[#CBD5E1] bg-white px-1 py-0.5 font-mono text-[11px] text-[#0F172A]"
                        />
                      </label>

                      <label className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[#475569] whitespace-nowrap">
                        <span>{isJp ? '性別:' : 'Giới tính:'}</span>
                        <select
                          value={record.gender || ''}
                          onChange={(e) =>
                            onSaveSingleRecord(
                              {
                                ...record,
                                gender: e.target.value,
                                updatedAt: new Date().toISOString(),
                              },
                              false
                            )
                          }
                          className="rounded border border-[#CBD5E1] bg-white px-1.5 py-0.5 text-[11px] font-semibold text-[#0F172A] cursor-pointer"
                        >
                          <option value="">{isJp ? '未設定' : 'Chưa rõ'}</option>
                          <option value="男">{isJp ? '男 (Nam)' : 'Nam (男)'}</option>
                          <option value="女">{isJp ? '女 (Nữ)' : 'Nữ (女)'}</option>
                        </select>
                      </label>

                      <label className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[#475569] whitespace-nowrap">
                        <span>{isJp ? '在留資格:' : 'Visa:'}</span>
                        <select
                          value={record.visaStatus || linkedCand?.visaStatus || '特定技能1号'}
                          onChange={(e) =>
                            onSaveSingleRecord(
                              {
                                ...record,
                                visaStatus: e.target.value,
                                updatedAt: new Date().toISOString(),
                              },
                              false
                            )
                          }
                          className="rounded border border-[#CBD5E1] bg-white px-1.5 py-0.5 text-[11px] font-semibold text-[#0F172A] cursor-pointer"
                        >
                          {Boolean(record.visaStatus || linkedCand?.visaStatus) &&
                            !(VISA_STATUS_OPTIONS as readonly string[]).includes(
                              record.visaStatus || linkedCand?.visaStatus || ''
                            ) && (
                              <option value={record.visaStatus || linkedCand?.visaStatus}>
                                {record.visaStatus || linkedCand?.visaStatus}
                              </option>
                            )}
                          {VISA_STATUS_OPTIONS.map((v) => (
                            <option key={v} value={v}>
                              {v}
                            </option>
                          ))}
                        </select>
                      </label>

                      <label className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[#475569] whitespace-nowrap">
                        <span>{isJp ? '入社日:' : 'Ngày vào cty:'}</span>
                        <input
                          type="date"
                          aria-label={isJp ? '入社日（または入社予定日）' : 'Ngày vào công ty (hoặc dự kiến)'}
                          value={effectiveJoinDate}
                          onChange={(e) => {
                            const val = normalizeFlexibleDateToYmd(e.target.value) || '';
                            onSaveSingleRecord(
                              {
                                ...record,
                                joinDate: val,
                                updatedAt: new Date().toISOString(),
                              },
                              false
                            );
                          }}
                          className="rounded border border-[#CBD5E1] bg-white px-1 py-0.5 font-mono text-[11px] text-[#0F172A]"
                        />
                      </label>

                      {tenureInfo.status !== 'none' && (
                        <span
                          className={`rounded border px-2 py-0.5 font-mono text-[11px] font-semibold tabular-nums whitespace-nowrap [word-break:keep-all] [overflow-wrap:break-word] ${
                            tenureInfo.status === 'scheduled'
                              ? 'border-sky-200 bg-sky-50 text-sky-800'
                              : tenureInfo.isUnder3Months
                              ? 'border-amber-300 bg-amber-50 text-amber-800'
                              : 'border-emerald-200 bg-emerald-50 text-emerald-700'
                          }`}
                        >
                          {isJp ? tenureInfo.badgeJa : tenureInfo.badgeVi}
                        </span>
                      )}

                      {activeLang === 'vi' && (
                        <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-emerald-700 whitespace-nowrap [word-break:keep-all] [overflow-wrap:break-word]">
                          🗣️ {pronounInfo.ruleSummary}
                        </span>
                      )}
                    </div>
                  </div>

                  {/* ROW 2: DEDICATED HORIZONTAL ACTION TOOLBAR (NO COLUMN COMPRESSION) */}
                  <div className="mt-2 flex flex-wrap items-center gap-2 border-t border-[#F1F5F9] pt-2">
                    <select
                      aria-label={isJp ? '連絡曜日' : 'Thứ hỏi thăm'}
                      value={record.weekdaySchedule}
                      onChange={(e) =>
                        onSaveSingleRecord(
                          {
                            ...record,
                            weekdaySchedule: e.target.value as WeeklyFollowupWeekday,
                            updatedAt: new Date().toISOString(),
                          },
                          false
                        )
                      }
                      className="rounded-md border border-[#E2E8F0] bg-white px-2 py-1 text-xs font-semibold text-[#0F172A] cursor-pointer"
                    >
                      {WEEKLY_WEEKDAY_OPTIONS.map((wd) => (
                        <option key={wd} value={wd}>
                          {wd}
                        </option>
                      ))}
                    </select>

                    <label className="inline-flex items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 py-1 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 whitespace-nowrap shrink-0 [word-break:keep-all] cursor-pointer">
                      {isOcrBusy ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <CreditCard className="h-3.5 w-3.5" />
                      )}
                      {isJp ? '在留カード読込' : 'Đọc Thẻ'}
                      <input
                        type="file"
                        accept="image/*,.pdf"
                        className="hidden"
                        disabled={isOcrBusy}
                        onChange={(e) => {
                          const f = e.target.files?.[0];
                          e.target.value = '';
                          if (f) void handleSingleResidenceCardOcr(record, f);
                        }}
                      />
                    </label>

                    {(record.hasFrontCardImage || record.hasBackCardImage) && (
                      <button
                        type="button"
                        onClick={() => void handleOpenCardMedia(record)}
                        className="inline-flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-white px-2 py-1 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0 [word-break:keep-all] cursor-pointer"
                      >
                        <Eye className="h-3.5 w-3.5" />
                        {isJp ? 'カード画像' : 'Ảnh thẻ'}
                      </button>
                    )}

                    <button
                      type="button"
                      disabled={record.reactionStatus === 'resigning_excluded'}
                      onClick={() => handleOpenTransferModal(record, todayYmd)}
                      className="inline-flex items-center gap-1 rounded-md border border-rose-200 bg-rose-50 px-2.5 py-1 text-xs font-semibold text-rose-700 hover:bg-rose-100 disabled:opacity-50 whitespace-nowrap shrink-0 [word-break:keep-all] cursor-pointer"
                    >
                      <LogOut className="h-3.5 w-3.5" />
                      {record.reactionStatus === 'resigning_excluded'
                        ? isJp
                          ? '退職移行済'
                          : 'Đã chuyển nghỉ'
                        : isJp
                        ? '退職手続きへ移行'
                        : 'Chuyển sang Nghỉ việc'}
                    </button>

                    <button
                      type="button"
                      disabled={record.reactionStatus === 'resigning_excluded'}
                      onClick={() => handleOpenSelfSupportModal(record)}
                      className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1 text-xs font-semibold whitespace-nowrap shrink-0 [word-break:keep-all] cursor-pointer disabled:opacity-50 ${
                        record.reactionStatus === 'self_support_switched'
                          ? 'border-indigo-400 bg-indigo-600 text-white hover:bg-indigo-700'
                          : 'border-indigo-200 bg-indigo-50 text-indigo-800 hover:bg-indigo-100'
                      }`}
                    >
                      <Building2 className="h-3.5 w-3.5" />
                      {record.reactionStatus === 'self_support_switched'
                        ? isJp
                          ? '🏢 自社支援済・3-3出力'
                          : '🏢 Tự shien · Xuất 3-3'
                        : isJp
                        ? '🏢 自社支援へ切替'
                        : '🏢 Chuyển sang Tự shien'}
                    </button>

                    {onTransferToContractChange && (
                      <button
                        type="button"
                        disabled={record.reactionStatus === 'resigning_excluded'}
                        onClick={() => onTransferToContractChange(record)}
                        title={
                          isJp
                            ? '契約変更・就業場所変更 (3-1-1 / 1-6) 管理へ移行'
                            : 'Chuyển sang tab Thay đổi hợp đồng (3-1-1 / 1-6)'
                        }
                        className="inline-flex items-center gap-1 rounded-md border border-violet-200 bg-violet-50 px-2.5 py-1 text-xs font-semibold text-violet-800 hover:bg-violet-100 disabled:opacity-50 whitespace-nowrap shrink-0 [word-break:keep-all] cursor-pointer"
                      >
                        <FileCheck2 className="h-3.5 w-3.5" />
                        {isJp ? '契約変更あり (3-1-1)' : 'Thay đổi HĐ (3-1-1)'}
                      </button>
                    )}

                    {onHandoverToExternalStaff && (
                      <button
                        type="button"
                        disabled={record.reactionStatus === 'resigning_excluded'}
                        onClick={() =>
                          setExternalHandoverModal({
                            record,
                            note: record.handoverTargetNote || '',
                          })
                        }
                        title={
                          isJp
                            ? '他担当・他部署へ引継ぎ、週次フォロー及び定期面談の管理対象外にします（レポートの入社実績は維持）'
                            : 'Bàn giao sang nhân sự / bộ phận khác để ngừng nhắc định kỳ trong DS đang shien (vẫn giữ thành tích nhập cty trong Báo cáo)'
                        }
                        className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-slate-50 px-2.5 py-1 text-xs font-semibold text-slate-700 hover:border-amber-400 hover:bg-amber-50 hover:text-amber-900 disabled:opacity-50 whitespace-nowrap shrink-0 [word-break:keep-all] cursor-pointer"
                      >
                        {isJp
                          ? '🔄 他担当へ引継ぎ（管理対象外にする）'
                          : '🔄 Bàn giao người khác (Ngừng theo dõi)'}
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={() => {
                        void deleteResidenceCardMedia(getWeeklyCardMediaKey(record.id));
                        onDeleteRecord(record);
                      }}
                      title={isJp ? '削除' : 'Xóa'}
                      className="ml-auto rounded-md border border-transparent p-1.5 text-[#94A3B8] hover:border-rose-200 hover:bg-rose-50 hover:text-rose-600 cursor-pointer"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>

                {/* VISA RENEWAL WORKFLOW & INTENT CONFIRMATION BAR */}
                {record.reactionStatus !== 'resigning_excluded' && (
                  <div className="mt-3 flex flex-wrap items-center justify-between gap-2 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="text-[11px] font-bold text-[#334155] whitespace-nowrap shrink-0">
                        {isJp ? '🛂 ビザ更新:' : '🛂 Trạng thái Visa:'}
                      </span>
                      <select
                        aria-label={isJp ? 'ビザ更新ステータス' : 'Trạng thái gia hạn Visa'}
                        value={weeklyVisaAutoAlert.stage}
                        onChange={(e) => {
                          const nextStage = e.target.value as WeeklyVisaRenewalStage;
                          if (nextStage === 'renewed_completed') {
                            handleOpenVisaCompleteModal(record, linkedCand);
                            return;
                          }
                          handleChangeVisaStage(record, nextStage);
                        }}
                        className={`rounded-md border px-2 py-1 text-[11px] font-semibold cursor-pointer ${
                          WEEKLY_VISA_STAGE_META[weeklyVisaAutoAlert.stage].badgeClass
                        }`}
                      >
                        {WEEKLY_VISA_STAGE_OPTIONS.map((stageKey) => (
                          <option key={stageKey} value={stageKey}>
                            {isJp
                              ? WEEKLY_VISA_STAGE_META[stageKey].labelJa
                              : WEEKLY_VISA_STAGE_META[stageKey].labelVi}
                          </option>
                        ))}
                      </select>

                      <span className="text-[11px] font-bold text-[#334155] whitespace-nowrap shrink-0">
                        {isJp ? '📑 手続き:' : '📑 Loại:'}
                      </span>
                      <select
                        aria-label={isJp ? '在留手続き種別' : 'Loại thủ tục Visa'}
                        value={record.visaProcedureType || 'koshin'}
                        onChange={(e) => {
                          const nextProc = e.target.value as WeeklyVisaProcedureType;
                          const updated = normalizeWeeklyFollowupDates({
                            ...record,
                            visaProcedureType: nextProc,
                            updatedAt: new Date().toISOString(),
                          });
                          onSaveSingleRecord(updated, false);
                          setCardMessageDrafts((prev) => {
                            if (prev[record.id] === undefined) return prev;
                            const next = { ...prev };
                            delete next[record.id];
                            return next;
                          });
                        }}
                        className={`rounded-md border px-2 py-1 text-[11px] font-semibold cursor-pointer ${procMeta.badgeClass}`}
                      >
                        {WEEKLY_VISA_PROCEDURE_OPTIONS.map((pKey) => (
                          <option key={pKey} value={pKey}>
                            {isJp
                              ? WEEKLY_VISA_PROCEDURE_META[pKey].labelJa
                              : WEEKLY_VISA_PROCEDURE_META[pKey].labelVi}
                          </option>
                        ))}
                      </select>

                      {weeklyVisaAutoAlert.visaExpiryYmd && (
                        <span className="font-mono text-[11px] font-semibold text-[#475569] tabular-nums whitespace-nowrap shrink-0">
                          {isJp ? '期限:' : 'Hạn thẻ:'}{' '}
                          <strong className="text-[#0F172A]">
                            {weeklyVisaAutoAlert.visaExpiryYmd}
                          </strong>
                          {weeklyVisaAutoAlert.stage !== 'renewed_completed' &&
                          weeklyVisaAutoAlert.daysLeft !== null
                            ? weeklyVisaAutoAlert.daysLeft < 0
                              ? isJp
                                ? `（超過 ${Math.abs(weeklyVisaAutoAlert.daysLeft)}日）`
                                : ` (Quá ${Math.abs(weeklyVisaAutoAlert.daysLeft)} ngày)`
                              : isJp
                              ? `（残 ${weeklyVisaAutoAlert.daysLeft}日）`
                              : ` (Còn ${weeklyVisaAutoAlert.daysLeft} ngày)`
                            : ''}
                        </span>
                      )}

                      {weeklyVisaAutoAlert.stage === 'nyukan_applying' && (
                        <label className="inline-flex items-center gap-1 rounded border border-sky-200 bg-white px-2 py-0.5 text-[11px] text-sky-900">
                          <span className="font-semibold">
                            {isJp ? '申請日:' : 'Ngày nộp:'}
                          </span>
                          <input
                            type="date"
                            value={record.visaAppliedDate || ''}
                            onChange={(e) => {
                              const val = e.target.value;
                              const updated = normalizeWeeklyFollowupDates({
                                ...record,
                                visaRenewalStage: 'nyukan_applying',
                                visaAppliedDate: val,
                                updatedAt: new Date().toISOString(),
                              });
                              onSaveSingleRecord(updated, false);
                              setCardMessageDrafts((prev) => {
                                if (prev[record.id] === undefined) return prev;
                                const next = { ...prev };
                                delete next[record.id];
                                return next;
                              });
                            }}
                            className="rounded border border-sky-200 px-1 py-0.5 font-mono text-[11px] text-[#0F172A]"
                          />
                        </label>
                      )}

                      {record.visaRenewalHistory && record.visaRenewalHistory.length > 0 && (
                        <span
                          title={record.visaRenewalHistory
                            .map(
                              (h) =>
                                `${h.updatedAt} | ${WEEKLY_VISA_STAGE_META[h.stage].shortJa}${
                                  h.newExpiry
                                    ? ` (${h.previousExpiry || '—'} → ${h.newExpiry})`
                                    : ''
                                }${h.note ? ` · ${h.note}` : ''}`
                            )
                            .join('\n')}
                          className="inline-flex items-center gap-1 rounded border border-slate-200 bg-white px-2 py-0.5 font-mono text-[10px] font-semibold text-[#475569] tabular-nums cursor-help whitespace-nowrap shrink-0"
                        >
                          🕒{' '}
                          {isJp
                            ? `更新履歴 ${record.visaRenewalHistory.length}件`
                            : `Lịch sử Visa: ${record.visaRenewalHistory.length}`}
                        </span>
                      )}
                    </div>

                    {/* 1-CLICK STAGE ACTION BUTTONS */}
                    <div className="flex flex-wrap items-center gap-1.5">
                      {weeklyVisaAutoAlert.stage === 'intent_confirming' && (
                        <>
                          <button
                            type="button"
                            onClick={() =>
                              handleChangeVisaStage(record, 'preparing_docs', {
                                note: '更新希望あり確認済',
                              })
                            }
                            className="inline-flex items-center gap-1 rounded-md border border-emerald-300 bg-emerald-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-emerald-700 whitespace-nowrap shrink-0 cursor-pointer"
                          >
                            {isJp
                              ? '✅ 更新希望あり（→ 書類準備中へ）'
                              : '✅ Có gia hạn (→ Chuẩn bị HS)'}
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              handleOpenTransferModal(
                                record,
                                weeklyVisaAutoAlert.visaExpiryYmd || todayYmd
                              )
                            }
                            className="inline-flex items-center gap-1 rounded-md border border-rose-300 bg-rose-50 px-2.5 py-1 text-[11px] font-semibold text-rose-700 hover:bg-rose-100 whitespace-nowrap shrink-0 cursor-pointer"
                          >
                            {isJp
                              ? '❌ 更新希望なし（→ 退職・満了手続きへ）'
                              : '❌ Không gia hạn (→ Nghỉ/Hết HĐ)'}
                          </button>
                        </>
                      )}

                      {weeklyVisaAutoAlert.stage === 'preparing_docs' && (
                        <button
                          type="button"
                          onClick={() =>
                            handleChangeVisaStage(record, 'nyukan_applying', {
                              appliedDate: todayYmd,
                              note: '入管へ更新申請提出',
                            })
                          }
                          className="inline-flex items-center gap-1 rounded-md border border-sky-300 bg-sky-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-sky-700 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          {isJp
                            ? '🛂 入管申請済にする'
                            : '🛂 Đánh dấu Đã nộp Nyukan'}
                        </button>
                      )}

                      {weeklyVisaAutoAlert.stage !== 'normal' &&
                        weeklyVisaAutoAlert.stage !== 'renewed_completed' && (
                          <button
                            type="button"
                            onClick={() => handleOpenVisaCompleteModal(record, linkedCand)}
                            className="inline-flex items-center gap-1 rounded-md border border-teal-300 bg-teal-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-teal-700 whitespace-nowrap shrink-0 cursor-pointer"
                          >
                            {isJp
                              ? '🎉 更新完了（新カード反映）'
                              : '🎉 Đã xong Visa (Cập nhật thẻ mới)'}
                          </button>
                        )}
                    </div>
                  </div>
                )}

                {/* INLINE LATEST CONTACT & REPLY SUMMARY PANEL */}
                <div className="mt-2.5 grid grid-cols-1 gap-2 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 text-xs sm:grid-cols-2">
                  <div className="min-w-0">
                    <div className="text-[10px] font-bold text-[#475569]">
                      {isJp ? '📤 最終連絡（直近送信）' : '📤 Liên lạc gần nhất (Đã nhắn)'}
                    </div>
                    {record.lastSentAt || record.lastContactDate ? (
                      <div className="mt-0.5 text-[#0F172A]">
                        <span className="font-mono font-semibold tabular-nums">
                          {record.lastSentAt || record.lastContactDate}
                        </span>
                        {latestHistoryLog?.topicLabel && (
                          <span className="ml-1.5 rounded border border-slate-200 bg-white px-1.5 py-0.5 text-[10px] font-medium text-[#334155]">
                            {latestHistoryLog.topicLabel}
                          </span>
                        )}
                        {latestHistoryLog?.messagePreview && (
                          <div className="mt-0.5 truncate text-[11px] text-[#64748B]">
                            {latestHistoryLog.messagePreview}
                          </div>
                        )}
                      </div>
                    ) : (
                      <div className="mt-0.5 text-[11px] text-rose-600 font-medium">
                        {isJp ? '未連絡（まだ送信履歴がありません）' : 'Chưa có lịch sử nhắn tin'}
                      </div>
                    )}
                  </div>

                  <div className="min-w-0 border-t border-[#E2E8F0] pt-1.5 sm:border-l sm:border-t-0 sm:pl-3 sm:pt-0">
                    <div className="text-[10px] font-bold text-[#475569]">
                      {isJp ? '📥 最終返信（直近反応）' : '📥 Phản hồi gần nhất'}
                    </div>
                    {record.lastReplyAt || latestRepliedLog?.replySummary || record.memo ? (
                      <div className="mt-0.5 text-[#0F172A]">
                        {record.lastReplyAt && (
                          <span className="font-mono font-semibold text-emerald-700 tabular-nums">
                            {record.lastReplyAt}
                          </span>
                        )}
                        {(latestRepliedLog?.replySummary || record.memo) && (
                          <div className="mt-0.5 line-clamp-2 text-[11px] text-[#334155]">
                            {latestRepliedLog?.replySummary || record.memo}
                          </div>
                        )}
                      </div>
                    ) : record.contactState === 'waiting_reply' && sentDayDiff !== null ? (
                      <div className="mt-0.5 text-[11px] font-semibold text-amber-700 tabular-nums">
                        {isJp
                          ? `⏳ 未返信（送信から ${sentDayDiff}日経過）`
                          : `⏳ Chưa trả lời (đã qua ${sentDayDiff} ngày từ lúc gửi)`}
                      </div>
                    ) : (
                      <div className="mt-0.5 text-[11px] text-[#64748B]">
                        {isJp ? '返信記録なし' : 'Chưa ghi nhận phản hồi'}
                      </div>
                    )}
                  </div>
                </div>

                {/* 3-MONTH PERIODIC MENDAN TRACKING BAR */}
                {!isExcludedOrSelfSupport && (
                  <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2 rounded-md border border-[#E2E8F0] bg-white px-3 py-2 text-xs">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="text-[11px] font-bold text-[#334155] whitespace-nowrap shrink-0">
                        {isJp ? '🗓️ 定期面談:' : '🗓️ Mendan định kỳ (3 tháng):'}
                      </span>
                      <span
                        className={`rounded border px-2 py-0.5 font-mono text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums [word-break:keep-all] [overflow-wrap:break-word] ${
                          mendanInfo.tone === 'rose'
                            ? 'border-rose-300 bg-rose-50 text-rose-700'
                            : mendanInfo.tone === 'amber'
                            ? 'border-amber-300 bg-amber-50 text-amber-800'
                            : mendanInfo.tone === 'emerald'
                            ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                            : 'border-slate-200 bg-slate-50 text-slate-600'
                        }`}
                      >
                        {isJp ? mendanInfo.badgeJa : mendanInfo.badgeVi}
                      </span>
                      <div className="flex flex-wrap items-center gap-1.5 font-mono text-[11px] text-[#475569] tabular-nums">
                        <label className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-0.5">
                          <span className="font-sans text-[11px] font-semibold text-[#334155]">
                            {isJp ? '前回面談日:' : 'Lần trước:'}
                          </span>
                          <SafeMendanDateInput
                            ariaLabel={isJp ? '前回面談日' : 'Ngày Mendan gần nhất'}
                            value={record.lastMendanDate || ''}
                            onCommit={(val) => handleChangeLastMendanDate(record, val)}
                            className="rounded border border-transparent bg-transparent px-1 py-0.5 font-mono text-[11px] font-bold text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none cursor-pointer"
                          />
                          {record.lastMendanDate && (
                            <button
                              type="button"
                              onClick={() => handleChangeLastMendanDate(record, '')}
                              title={isJp ? '前回面談日をクリア' : 'Xóa ngày Mendan gần nhất'}
                              className="rounded px-1 text-[10px] text-slate-400 hover:bg-slate-200 hover:text-slate-700 cursor-pointer"
                            >
                              ✕
                            </button>
                          )}
                        </label>
                        {record.lastMendanMethod && (
                          <span className="text-[10px] text-[#64748B]">
                            ({record.lastMendanMethod})
                          </span>
                        )}
                        <span className="text-[#94A3B8]">→</span>
                        <label className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50/60 px-2 py-0.5">
                          <span className="font-sans text-[11px] font-semibold text-emerald-900">
                            {mendanInfo.isSuggestedFromJoin
                              ? isJp
                                ? '次回予定日(目安):'
                                : 'Dự kiến (+3T):'
                              : isJp
                              ? '次回予定日:'
                              : 'Lần tiếp theo:'}
                          </span>
                          <SafeMendanDateInput
                            ariaLabel={isJp ? '次回予定日' : 'Ngày Mendan tiếp theo'}
                            value={record.nextMendanDate || mendanInfo.nextMendanDate || ''}
                            onCommit={(val) => handleChangeNextMendanDate(record, val)}
                            className="rounded border border-transparent bg-transparent px-1 py-0.5 font-mono text-[11px] font-bold text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none cursor-pointer"
                          />
                        </label>
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center gap-1.5">
                      <select
                        aria-label={isJp ? '面談方法' : 'Hình thức Mendan định kỳ'}
                        value={mendanMethodDrafts[record.id] || record.lastMendanMethod || 'オンライン'}
                        onChange={(e) =>
                          setMendanMethodDrafts((prev) => ({
                            ...prev,
                            [record.id]: e.target.value as '対面' | 'オンライン',
                          }))
                        }
                        className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A] cursor-pointer"
                      >
                        <option value="オンライン">💻 オンライン</option>
                        <option value="対面">🤝 対面</option>
                      </select>
                      <input
                        type="text"
                        value={mendanNoteDrafts[record.id] || ''}
                        onChange={(e) =>
                          setMendanNoteDrafts((prev) => ({
                            ...prev,
                            [record.id]: e.target.value,
                          }))
                        }
                        placeholder={
                          isJp ? '面談メモ（任意）...' : 'Ghi chú buổi gặp (tùy chọn)...'
                        }
                        className="w-40 rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-1 text-[11px] text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                      />
                      <button
                        type="button"
                        onClick={() => handleCompletePeriodicMendan(record)}
                        title={
                          isJp
                            ? '本日定期面談完了 (+3ヶ月) / Xong Mendan hôm nay'
                            : 'Đánh dấu đã hoàn thành Mendan định kỳ hôm nay (+3 tháng)'
                        }
                        className="inline-flex items-center gap-1 rounded-md border border-emerald-600 bg-emerald-50 px-2.5 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        {isJp ? '✅ 本日定期面談完了 (+3ヶ月)' : '✅ Xong Mendan hôm nay (+3T)'}
                      </button>
                      {(timelineEvents.length > 0 || mendanHistory.length > 0) && (
                        <button
                          type="button"
                          onClick={() =>
                            setExpandedTimelineIds((prev) => ({
                              ...prev,
                              [record.id]: !prev[record.id],
                            }))
                          }
                          className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-1 text-[11px] font-semibold text-[#475569] hover:bg-slate-100 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          🧭 {timelineEvents.length + mendanHistory.length}
                        </button>
                      )}
                    </div>
                  </div>
                )}

                {isTimelineOpen && (timelineEvents.length > 0 || mendanHistory.length > 0) && (
                  <div className="mt-2 rounded-md border border-slate-200 bg-slate-50/70 p-2.5 text-[11px]">
                    <div className="font-bold text-[#334155]">
                      {isJp ? '🧭 支援・定期面談タイムライン' : '🧭 Dòng thời gian Shien & Mendan định kỳ'}
                    </div>
                    <div className="mt-1.5 space-y-1">
                      {timelineEvents.slice(0, 20).map((ev) => (
                        <div key={ev.id} className="flex flex-wrap items-center gap-2 text-[#475569]">
                          <span className="font-mono font-semibold text-[#0F172A] tabular-nums">
                            {ev.date}
                          </span>
                          <span className="font-semibold text-indigo-700">
                            {isJp ? ev.titleJa : ev.titleVi}
                          </span>
                          {ev.detail && <span>· {ev.detail}</span>}
                          <button
                            type="button"
                            onClick={() => handleDeleteTimelineEvent(record, ev.id)}
                            title={isJp ? 'この履歴を削除' : 'Xóa dòng lịch sử này'}
                            className="rounded px-1 py-0.2 text-[10px] text-rose-600 hover:bg-rose-100 cursor-pointer"
                          >
                            🗑️
                          </button>
                        </div>
                      ))}
                      {mendanHistory.slice(0, 12).map((m) => {
                        const isEditingRow =
                          editingMendanLog?.recordId === record.id &&
                          editingMendanLog?.entryId === m.id;
                        if (isEditingRow && editingMendanLog) {
                          return (
                            <div
                              key={m.id}
                              className="flex flex-wrap items-center gap-1.5 rounded border border-indigo-200 bg-white p-1.5"
                            >
                              <input
                                type="date"
                                value={editingMendanLog.date}
                                onChange={(e) =>
                                  setEditingMendanLog({
                                    ...editingMendanLog,
                                    date: e.target.value,
                                  })
                                }
                                className="rounded border border-slate-300 px-1.5 py-0.5 font-mono text-[11px]"
                              />
                              <select
                                value={editingMendanLog.method}
                                onChange={(e) =>
                                  setEditingMendanLog({
                                    ...editingMendanLog,
                                    method: e.target.value as '対面' | 'オンライン',
                                  })
                                }
                                className="rounded border border-slate-300 px-1.5 py-0.5 text-[11px]"
                              >
                                <option value="オンライン">💻 オンライン</option>
                                <option value="対面">🤝 対面</option>
                              </select>
                              <input
                                type="text"
                                value={editingMendanLog.note}
                                onChange={(e) =>
                                  setEditingMendanLog({
                                    ...editingMendanLog,
                                    note: e.target.value,
                                  })
                                }
                                placeholder={isJp ? 'メモ...' : 'Ghi chú...'}
                                className="w-36 rounded border border-slate-300 px-1.5 py-0.5 text-[11px]"
                              />
                              <button
                                type="button"
                                onClick={() => handleSaveEditedMendanLog(record)}
                                className="rounded bg-[#16A34A] px-2 py-0.5 text-[10px] font-bold text-white hover:bg-[#15803D] cursor-pointer"
                              >
                                {isJp ? '保存' : 'Lưu'}
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingMendanLog(null)}
                                className="rounded border border-slate-300 bg-slate-50 px-2 py-0.5 text-[10px] font-semibold text-slate-600 hover:bg-slate-100 cursor-pointer"
                              >
                                {isJp ? '取消' : 'Hủy'}
                              </button>
                            </div>
                          );
                        }
                        return (
                          <div key={m.id} className="flex flex-wrap items-center gap-2 text-[#475569]">
                            <span className="font-mono font-semibold text-emerald-700 tabular-nums">
                              {m.date}
                            </span>
                            <span>🗓️ {m.method}</span>
                            {m.note && <span>· {m.note}</span>}
                            <button
                              type="button"
                              onClick={() =>
                                setEditingMendanLog({
                                  recordId: record.id,
                                  entryId: m.id,
                                  date: m.date,
                                  method: m.method,
                                  note: m.note || '',
                                })
                              }
                              title={isJp ? '日付・メモを修正' : 'Sửa ngày / ghi chú Mendan'}
                              className="rounded px-1 py-0.2 text-[10px] text-indigo-700 hover:bg-indigo-100 cursor-pointer"
                            >
                              ✏️
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDeleteMendanLog(record, m.id)}
                              title={isJp ? 'この定期面談履歴を削除' : 'Xóa dòng Mendan này'}
                              className="rounded px-1 py-0.2 text-[10px] text-rose-600 hover:bg-rose-100 cursor-pointer"
                            >
                              🗑️
                            </button>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}

                {/* REACTION RECORDING BAR (💾 返信を記録) */}
                <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-[#F1F5F9] pt-2.5">
                  <div className="flex flex-wrap items-center gap-1">
                    {(['good', 'needs_followup', 'needs_interview'] as WeeklyFollowupReaction[]).map(
                      (reactionKey) => {
                        const meta = WEEKLY_REACTION_META[reactionKey];
                        const active = selectedReaction === reactionKey;
                        return (
                          <button
                            key={reactionKey}
                            type="button"
                            onClick={() => {
                              setReplyReactionDrafts((prev) => ({
                                ...prev,
                                [record.id]: reactionKey,
                              }));
                              onSaveSingleRecord(
                                {
                                  ...record,
                                  reactionStatus: reactionKey,
                                  updatedAt: new Date().toISOString(),
                                },
                                false
                              );
                            }}
                            className={`rounded-md border px-2 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
                              active
                                ? meta.badgeClass
                                : 'border-[#E2E8F0] bg-white text-[#64748B] hover:bg-[#F8FAFC]'
                            }`}
                          >
                            {isJp ? meta.labelJa : meta.labelVi}
                          </button>
                        );
                      }
                    )}
                  </div>

                  <input
                    type="text"
                    value={replyInputValue}
                    onChange={(e) =>
                      setReplyDrafts((prev) => ({
                        ...prev,
                        [record.id]: e.target.value,
                      }))
                    }
                    placeholder={
                      isJp
                        ? '本人の返信内容を要約して入力...'
                        : 'Tóm tắt câu trả lời của bạn ấy rồi bấm Lưu phản hồi...'
                    }
                    className="min-w-[200px] flex-1 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1 text-xs text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />

                  <button
                    type="button"
                    onClick={() => handleRecordReplyClick(record)}
                    className="inline-flex items-center gap-1.5 rounded-md border border-emerald-600 bg-emerald-600 px-3 py-1 text-xs font-semibold text-white hover:bg-emerald-700 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    <Save className="h-3.5 w-3.5" />
                    {isJp ? '💾 返信を記録' : '💾 Lưu phản hồi'}
                  </button>

                  <button
                    type="button"
                    onClick={() => {
                      const latestReply = historyLogs
                        .map((h) => h.replySummary)
                        .filter(Boolean)
                        .join('\n');
                      const sample = [replyInputValue, latestReply].filter(Boolean).join('\n');
                      setReplyDiagModal({ record, initialText: sample });
                    }}
                    className="inline-flex items-center gap-1 rounded-md border border-violet-300 bg-violet-50 px-2.5 py-1 text-xs font-semibold text-violet-800 hover:bg-violet-100 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    <Brain className="h-3.5 w-3.5" />
                    {isJp
                      ? '🧠 返信から性格・志望度を分析'
                      : '🧠 Phân tích tính cách & độ quyết tâm'}
                  </button>
                </div>

                {/* 5-TOPIC ROTATING CHECK-IN COMPOSER (INCLUDING TOPIC 5 NENMATSU CHOSEI) */}
                {!isExcludedOrSelfSupport && (
                  <div className="mt-3 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex flex-wrap items-center gap-1">
                        {WEEKLY_CHECKIN_TOPICS.map((topic) => {
                          const isCur = activeTopic === topic.index;
                          const isNenmatsuTopic = topic.index === 4;
                          return (
                            <button
                              key={topic.index}
                              type="button"
                              onClick={() =>
                                handleSelectTopicOrLang(
                                  record,
                                  topic.index,
                                  activeLang,
                                  linkedCand
                                )
                              }
                              className={`rounded px-2 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
                                isCur
                                  ? isNenmatsuTopic
                                    ? 'bg-amber-700 text-white'
                                    : 'bg-[#0F172A] text-white'
                                  : isNenmatsuTopic && nenmatsuSeasonActive
                                  ? 'border border-amber-400 bg-amber-50 text-amber-900 hover:bg-amber-100'
                                  : 'border border-[#E2E8F0] bg-white text-[#475569] hover:bg-slate-50'
                              }`}
                            >
                              {isJp ? topic.titleJa : topic.titleVi}
                              {isNenmatsuTopic && nenmatsuSeasonActive && (
                                <span className="ml-1 rounded bg-amber-200 px-1 py-0.5 text-[9px] font-bold text-amber-900">
                                  🍁 9/15~10/25
                                </span>
                              )}
                            </button>
                          );
                        })}
                      </div>

                      <div className="flex items-center gap-1.5">
                        <select
                          aria-label={isJp ? 'メッセージ言語' : 'Ngôn ngữ tin nhắn'}
                          value={activeLang}
                          onChange={(e) =>
                            handleSelectTopicOrLang(
                              record,
                              activeTopic,
                              e.target.value as NyukanBilingualLang | 'jp',
                              linkedCand
                            )
                          }
                          className="rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A] cursor-pointer"
                        >
                          {LANG_SELECTOR_OPTIONS.map((opt) => (
                            <option key={opt.code} value={opt.code}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                        <button
                          type="button"
                          onClick={() =>
                            handleSelectTopicOrLang(record, activeTopic, activeLang, linkedCand)
                          }
                          title={isJp ? '初期文面に戻す' : 'Khôi phục mẫu gốc'}
                          className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-medium text-[#475569] hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <RotateCcw className="h-3 w-3" />
                        </button>
                      </div>
                    </div>

                    <textarea
                      rows={activeTopic === 4 ? 8 : weeklyVisaAutoAlert.isAlert ? 4 : 2}
                      value={messageText}
                      onChange={(e) =>
                        setCardMessageDrafts((prev) => ({
                          ...prev,
                          [record.id]: e.target.value,
                        }))
                      }
                      className="mt-2 w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs leading-relaxed text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                    />

                    <div className="mt-2 flex flex-wrap items-center justify-between gap-2">
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedHistoryIds((prev) => ({
                            ...prev,
                            [record.id]: !prev[record.id],
                          }))
                        }
                        className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-2.5 py-1 text-xs font-semibold text-[#334155] hover:bg-slate-50 whitespace-nowrap shrink-0 tabular-nums cursor-pointer"
                      >
                        <History className="h-3.5 w-3.5 text-indigo-600" />
                        {isJp
                          ? `📜 過去の連絡履歴（${historyLogs.length}件）`
                          : `📜 Lịch sử hỏi thăm（${historyLogs.length} lần）`}
                        {isHistoryOpen ? (
                          <ChevronUp className="h-3.5 w-3.5" />
                        ) : (
                          <ChevronDown className="h-3.5 w-3.5" />
                        )}
                      </button>

                      <div className="flex flex-wrap items-center gap-2">
                        <button
                          type="button"
                          onClick={async () => {
                            await copyTextSafely(messageText);
                            onNotify(
                              isJp
                                ? '📋 メッセージをコピーしました'
                                : '📋 Đã copy tin nhắn',
                              'info'
                            );
                          }}
                          className="inline-flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-white px-2.5 py-1 text-xs font-semibold text-[#334155] hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <Copy className="h-3.5 w-3.5" />
                          {isJp ? 'コピーのみ' : 'Chỉ copy'}
                        </button>

                        <button
                          type="button"
                          onClick={() => void handleCopyAndMarkCompleted(record, linkedCand)}
                          className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3 py-1 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <CheckCircle2 className="h-3.5 w-3.5" />
                          {isJp
                            ? 'コピー＆今週連絡済みにする (+7日)'
                            : 'Copy & Đánh dấu đã nhắn tuần này (+7 ngày)'}
                        </button>
                      </div>
                    </div>
                  </div>
                )}

                {/* HISTORY LOG FOR EXCLUDED / SELF-SUPPORT RECORD OR EXPANDED HISTORY DRAWER */}
                {isExcludedOrSelfSupport && historyLogs.length > 0 && (
                  <div className="mt-2">
                    <button
                      type="button"
                      onClick={() =>
                        setExpandedHistoryIds((prev) => ({
                          ...prev,
                          [record.id]: !prev[record.id],
                        }))
                      }
                      className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-2.5 py-1 text-xs font-semibold text-[#334155] hover:bg-slate-50 tabular-nums cursor-pointer"
                    >
                      <History className="h-3.5 w-3.5 text-indigo-600" />
                      {isJp
                        ? `📜 過去の連絡履歴（${historyLogs.length}件）`
                        : `📜 Lịch sử hỏi thăm（${historyLogs.length} lần）`}
                      {isHistoryOpen ? (
                        <ChevronUp className="h-3.5 w-3.5" />
                      ) : (
                        <ChevronDown className="h-3.5 w-3.5" />
                      )}
                    </button>
                  </div>
                )}

                {isHistoryOpen && (
                  <div className="mt-2.5 rounded-md border border-indigo-100 bg-indigo-50/40 p-3">
                    <div className="mb-2 text-[11px] font-bold text-indigo-900">
                      {isJp
                        ? '📜 過去の連絡・返信履歴ログ'
                        : '📜 Nhật ký lịch sử nhắn tin & phản hồi'}
                    </div>
                    {historyLogs.length === 0 ? (
                      <p className="text-xs text-[#64748B]">
                        {isJp
                          ? 'まだ履歴はありません。「コピー＆今週連絡済みにする」または「返信を記録」で自動記録されます。'
                          : 'Chưa có lịch sử. Hệ thống sẽ tự lưu khi bạn bấm Copy & Đánh dấu đã nhắn hoặc Lưu phản hồi.'}
                      </p>
                    ) : (
                      <div className="space-y-2">
                        {historyLogs.slice(0, 20).map((entry) => {
                          const reactMeta = entry.reactionStatus
                            ? WEEKLY_REACTION_META[entry.reactionStatus]
                            : null;
                          return (
                            <div
                              key={entry.id}
                              className="rounded border border-[#E2E8F0] bg-white p-2 text-xs"
                            >
                              <div className="flex flex-wrap items-center justify-between gap-2">
                                <span className="font-mono text-[11px] font-bold text-[#0F172A] tabular-nums">
                                  📤 {entry.sentAt} · {entry.topicLabel}
                                </span>
                                <div className="flex items-center gap-1.5">
                                  {entry.replyConfirmedAt ? (
                                    <span
                                      className={`rounded border px-1.5 py-0.5 text-[10px] font-semibold ${
                                        reactMeta?.badgeClass ||
                                        'border-emerald-200 bg-emerald-50 text-emerald-700'
                                      }`}
                                    >
                                      ✅ {entry.replyConfirmedAt} ·{' '}
                                      {reactMeta
                                        ? isJp
                                          ? reactMeta.labelJa
                                          : reactMeta.labelVi
                                        : ''}
                                    </span>
                                  ) : (
                                    <span className="rounded border border-amber-200 bg-amber-50 px-1.5 py-0.5 text-[10px] font-semibold text-amber-800">
                                      ⏳ {isJp ? '返信待ち' : 'Đang chờ trả lời'}
                                    </span>
                                  )}
                                  <button
                                    type="button"
                                    onClick={() => handleDeleteHistoryLog(record, entry.id)}
                                    title={
                                      isJp
                                        ? 'この連絡履歴を削除'
                                        : 'Xóa dòng lịch sử liên lạc này'
                                    }
                                    className="rounded px-1.5 py-0.5 text-[11px] text-rose-600 hover:bg-rose-100 cursor-pointer"
                                  >
                                    🗑️
                                  </button>
                                </div>
                              </div>
                              {entry.replySummary && (
                                <div className="mt-1 text-xs font-medium text-[#1E293B]">
                                  💬 {entry.replySummary}
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                )}
              </div>
            );
        };

        const detailEntry = detailRecordId
          ? filteredAndSorted.find((item) => item.record.id === detailRecordId) ||
            (() => {
              const foundRec = normalizedRecords.find((r) => r.id === detailRecordId);
              if (!foundRec) return null;
              const linkedCand = matchWeeklyRecordToCandidate(foundRec, candidates);
              return {
                record: foundRec,
                schedule: computeWeeklyFollowupScheduleStatus(foundRec, todayYmd),
                visaInfo: resolveWeeklyVisaRenewalStage(foundRec, linkedCand, todayYmd),
                mendanInfo: assessWeeklyMendanSchedule(foundRec, todayYmd),
              };
            })()
          : null;

        const companyGroups =
          viewMode === 'company'
            ? (() => {
                const map = new Map<string, typeof visibleItems>();
                visibleItems.forEach((item) => {
                  const key =
                    String(item.record.companyName || '').trim() ||
                    (isJp ? '企業未設定' : 'Chưa rõ công ty');
                  const arr = map.get(key) || [];
                  arr.push(item);
                  map.set(key, arr);
                });
                return Array.from(map.entries());
              })()
            : [];

        return (
          <>
            {viewMode === 'list' ? (
              <div className="overflow-x-auto rounded-lg border border-[#E2E8F0] bg-white shadow-sm">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-[#E2E8F0] bg-[#F8FAFC] text-[11px] font-bold text-[#475569]">
                      <th className="px-3 py-2.5 whitespace-nowrap">
                        {isJp ? '氏名・国籍' : 'Họ tên · Quốc tịch'}
                      </th>
                      <th className="px-3 py-2.5 whitespace-nowrap">
                        {isJp ? '受入企業・連絡曜日' : 'Công ty · Lịch tuần'}
                      </th>
                      <th className="px-3 py-2.5 whitespace-nowrap">
                        {isJp ? '今週フォロー状態' : 'Trạng thái tuần này'}
                      </th>
                      <th className="px-3 py-2.5 whitespace-nowrap">
                        {isJp ? '在留期限・次回定期面談日' : 'Hạn Visa · Mendan tới'}
                      </th>
                      <th className="px-3 py-2.5 whitespace-nowrap">
                        {isJp ? '最新メモ・操作' : 'Ghi chú · Thao tác'}
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {visibleItems.map((item) => {
                      const { record, schedule, mendanInfo } = item;
                      const linkedCand = matchWeeklyRecordToCandidate(record, candidates);
                      const visaAlert = assessVisaExpiryForResignation(
                        record.visaExpiry || linkedCand?.visaExpiry
                      );
                      const residenceBadge = resolveWeeklyResidenceStatusBadge(
                        record.visaStatus || linkedCand?.visaStatus
                      );
                      const isExcludedOrSelfSupport =
                        record.reactionStatus === 'resigning_excluded' ||
                        record.reactionStatus === 'self_support_switched';
                      const latestReplyText =
                        record.historyLogs?.[0]?.replySummary || record.memo || '';
                      const scheduleBadgeClass =
                        schedule.tone === 'rose'
                          ? 'border-rose-200 bg-rose-50 text-rose-700'
                          : schedule.tone === 'amber'
                          ? 'border-amber-200 bg-amber-50 text-amber-800'
                          : schedule.tone === 'emerald'
                          ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                          : schedule.tone === 'indigo'
                          ? 'border-indigo-200 bg-indigo-50 text-indigo-800'
                          : 'border-slate-300 bg-slate-100 text-slate-600';

                      return (
                        <tr
                          key={record.id}
                          onClick={() => setDetailRecordId(record.id)}
                          className={`cursor-pointer transition-colors hover:bg-emerald-50/40 ${
                            record.reactionStatus === 'resigning_excluded'
                              ? 'bg-slate-50/70 opacity-75'
                              : schedule.tone === 'rose'
                              ? 'bg-rose-50/20'
                              : ''
                          }`}
                        >
                          <td className="px-3 py-2 align-middle">
                            <div className="flex flex-wrap items-center gap-1.5">
                              {record.managementCode && (
                                <span className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-1 py-0.5 font-mono text-[10px] font-semibold text-[#475569]">
                                  {record.managementCode}
                                </span>
                              )}
                              <span className="font-bold text-[#0F172A] whitespace-nowrap">
                                {record.fullName}
                              </span>
                              {record.nationality && (
                                <span className="rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 text-[10px] font-medium text-[#334155] whitespace-nowrap">
                                  {record.nationality}
                                </span>
                              )}
                              <span
                                className={`rounded border px-1.5 py-0.5 text-[10px] font-semibold whitespace-nowrap ${residenceBadge.badgeClass}`}
                              >
                                {isJp ? residenceBadge.labelJa : residenceBadge.labelVi}
                              </span>
                            </div>
                          </td>

                          <td className="px-3 py-2 align-middle">
                            <div className="flex flex-wrap items-center gap-1.5">
                              <span className="font-medium text-[#0F172A]">
                                {record.companyName || '—'}
                              </span>
                              {record.workplaceName && (
                                <span className="text-[11px] text-[#64748B]">
                                  ({record.workplaceName})
                                </span>
                              )}
                              <span className="rounded border border-indigo-200 bg-indigo-50 px-1.5 py-0.5 text-[10px] font-semibold text-indigo-700 whitespace-nowrap">
                                {record.weekdaySchedule}
                              </span>
                            </div>
                          </td>

                          <td
                            className="px-3 py-2 align-middle"
                            onClick={(e) => e.stopPropagation()}
                          >
                            {isExcludedOrSelfSupport ? (
                              <span
                                className={`inline-block rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap ${scheduleBadgeClass}`}
                              >
                                {isJp ? schedule.badgeJa : schedule.badgeVi}
                              </span>
                            ) : (
                              <div className="flex flex-wrap items-center gap-1">
                                <select
                                  aria-label={isJp ? '週次連絡ステータス' : 'Trạng thái tuần'}
                                  value={
                                    schedule.kind === 'waiting_reply' ||
                                    schedule.kind === 'reply_confirmed'
                                      ? schedule.kind
                                      : 'not_contacted'
                                  }
                                  onChange={(e) =>
                                    handleChangeWeeklyContactState(
                                      record,
                                      e.target.value as WeeklyFollowupContactState
                                    )
                                  }
                                  className={`rounded border px-1.5 py-0.5 text-[11px] font-semibold cursor-pointer ${scheduleBadgeClass}`}
                                >
                                  <option value="not_contacted">
                                    {schedule.kind === 'not_contacted'
                                      ? isJp
                                        ? schedule.badgeJa
                                        : schedule.badgeVi
                                      : isJp
                                      ? '未連絡'
                                      : 'Chưa nhắn'}
                                  </option>
                                  <option value="waiting_reply">
                                    {schedule.kind === 'waiting_reply'
                                      ? isJp
                                        ? schedule.badgeJa
                                        : schedule.badgeVi
                                      : isJp
                                      ? '送信済・返信待ち'
                                      : 'Đã gửi · Chờ trả lời'}
                                  </option>
                                  <option value="reply_confirmed">
                                    {schedule.kind === 'reply_confirmed'
                                      ? isJp
                                        ? schedule.badgeJa
                                        : schedule.badgeVi
                                      : isJp
                                      ? '返信確認済'
                                      : 'Đã phản hồi'}
                                  </option>
                                </select>
                                <button
                                  type="button"
                                  onClick={() =>
                                    void handleCopyAndMarkCompleted(record, linkedCand)
                                  }
                                  title={
                                    isJp
                                      ? 'メッセージをコピーして今週連絡済みにする'
                                      : 'Copy tin nhắn & đánh dấu đã nhắn tuần này'
                                  }
                                  className="rounded border border-emerald-600 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap cursor-pointer"
                                >
                                  📋 {isJp ? 'コピー完了' : 'Copy&Xong'}
                                </button>
                              </div>
                            )}
                          </td>

                          <td className="px-3 py-2 align-middle font-mono text-[11px] tabular-nums">
                            <div className="flex flex-col gap-0.5">
                              <span
                                className={
                                  visaAlert.status === 'critical' ||
                                  visaAlert.status === 'expired' ||
                                  visaAlert.status === 'warning'
                                    ? 'font-bold text-rose-700'
                                    : 'text-[#334155]'
                                }
                              >
                                🪪 {record.visaExpiry || linkedCand?.visaExpiry || '—'}
                              </span>
                              <span
                                className={
                                  mendanInfo.tone === 'rose'
                                    ? 'font-bold text-rose-700'
                                    : mendanInfo.tone === 'amber'
                                    ? 'font-semibold text-amber-700'
                                    : 'text-[#475569]'
                                }
                              >
                                🗓️{' '}
                                {record.nextMendanDate ||
                                  mendanInfo.nextMendanDate ||
                                  (isJp ? '未設定' : 'Chưa có')}
                                {record.lastMendanDate ? ` (前回 ${record.lastMendanDate})` : ''}
                              </span>
                            </div>
                          </td>

                          <td
                            className="px-3 py-2 align-middle"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <div className="flex items-center justify-between gap-2">
                              <span className="max-w-[170px] truncate text-[11px] text-[#475569]">
                                {latestReplyText || '—'}
                              </span>
                              <div className="flex items-center gap-1 shrink-0">
                                {onHandoverToExternalStaff &&
                                  record.reactionStatus !== 'resigning_excluded' && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setExternalHandoverModal({
                                          record,
                                          note: record.handoverTargetNote || '',
                                        })
                                      }
                                      title={
                                        isJp
                                          ? '他担当へ引継ぎ（管理対象外にする）'
                                          : 'Bàn giao người khác (Ngừng theo dõi)'
                                      }
                                      className="rounded border border-slate-300 bg-slate-50 px-1.5 py-1 text-[10px] font-semibold text-slate-700 hover:border-amber-400 hover:bg-amber-50 hover:text-amber-900 whitespace-nowrap shrink-0 cursor-pointer"
                                    >
                                      {isJp ? '🔄 他担当引継ぎ' : '🔄 Bàn giao'}
                                    </button>
                                  )}
                                <button
                                  type="button"
                                  onClick={() => setDetailRecordId(record.id)}
                                  className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0 cursor-pointer"
                                >
                                  <Eye className="h-3 w-3 text-emerald-600" />
                                  {isJp ? '詳細・メッセージ' : 'Chi tiết & Tin nhắn'}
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
            ) : viewMode === 'company' ? (
              <div className="space-y-4">
                {companyGroups.map(([compName, groupItems]) => (
                  <div
                    key={compName}
                    className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3 space-y-2.5"
                  >
                    <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-2">
                      <h4 className="flex items-center gap-2 text-sm font-bold text-[#0F172A]">
                        <Building2 className="h-4 w-4 text-[#16A34A]" />
                        {compName}
                      </h4>
                      <span className="rounded bg-white border border-[#E2E8F0] px-2 py-0.5 text-[11px] font-bold text-[#334155] tabular-nums">
                        {groupItems.length}
                        {isJp ? '名' : ' người'}
                      </span>
                    </div>
                    <div className="space-y-3">
                      {groupItems.map((item) => renderSingleCard(item))}
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <div className="space-y-3">
                {visibleItems.map((item) => renderSingleCard(item))}
              </div>
            )}

            {visibleCount < filteredAndSorted.length && (
              <div className="flex justify-center pt-2">
                <button
                  type="button"
                  onClick={() => setVisibleCount((prev) => prev + PAGE_SIZE)}
                  className="rounded-md border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-semibold text-[#0F172A] hover:bg-[#F8FAFC] cursor-pointer"
                >
                  {isJp
                    ? `もっと見る（残り ${filteredAndSorted.length - visibleCount}件）`
                    : `Xem thêm (còn ${filteredAndSorted.length - visibleCount} người)`}
                </button>
              </div>
            )}

            {detailEntry && (
              <div
                className="fixed inset-0 z-50 flex items-start justify-center overflow-y-auto bg-slate-900/55 p-4 sm:p-6"
                onClick={() => setDetailRecordId(null)}
              >
                <div
                  className="relative w-full max-w-4xl rounded-xl border border-[#E2E8F0] bg-[#F8FAFC] p-4 shadow-2xl my-4"
                  onClick={(e) => e.stopPropagation()}
                >
                  <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2">
                    <h3 className="text-sm font-bold text-[#0F172A]">
                      {isJp
                        ? `👤 ${detailEntry.record.fullName} — 詳細・定期面談・メッセージ送信`
                        : `👤 ${detailEntry.record.fullName} — Chi tiết & Nhắn tin tuần`}
                    </h3>
                    <button
                      type="button"
                      onClick={() => setDetailRecordId(null)}
                      className="inline-flex items-center gap-1 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs font-semibold text-[#334155] hover:bg-slate-100 cursor-pointer"
                    >
                      <X className="h-3.5 w-3.5" />
                      {isJp ? '閉じる' : 'Đóng'}
                    </button>
                  </div>
                  {renderSingleCard(detailEntry)}
                </div>
              </div>
            )}
          </>
        );
      })()}

      {/* MULTI-SHEET EXCEL PICKER MODAL */}
      {sheetPickerModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-lg rounded-lg border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <h3 className="flex items-center gap-2 text-sm font-bold text-[#0F172A]">
                <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                {isJp
                  ? `Excelシート選択（${sheetPickerModal.fileName}）`
                  : `Chọn Sheet nhập dữ liệu (${sheetPickerModal.fileName})`}
              </h3>
              <button
                type="button"
                onClick={() => setSheetPickerModal(null)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <p className="mt-2.5 text-xs text-[#475569]">
              {isJp
                ? '「*氏名 / 氏名」と「所属機関 / 企業名」を含むシートを自動で優先選択しました。事業所名シートはスキップ対象です。'
                : 'Hệ thống đã tự động ưu tiên sheet có cột "*氏名 / 氏名" & "所属機関 / 企業名" và bỏ qua sheet danh sách công ty/chi nhánh.'}
            </p>

            <div className="mt-3 max-h-64 space-y-2 overflow-y-auto">
              {sheetPickerModal.sheets.map((s) => {
                const isSelected = sheetPickerModal.selectedIndex === s.sheetIndex;
                return (
                  <button
                    key={s.sheetName}
                    type="button"
                    onClick={() =>
                      setSheetPickerModal((prev) =>
                        prev ? { ...prev, selectedIndex: s.sheetIndex } : prev
                      )
                    }
                    className={`flex w-full items-center justify-between gap-2 rounded-md border p-3 text-left transition-colors cursor-pointer ${
                      isSelected
                        ? 'border-emerald-500 bg-emerald-50'
                        : 'border-[#E2E8F0] bg-white hover:bg-[#F8FAFC]'
                    }`}
                  >
                    <div className="min-w-0">
                      <div className="text-xs font-bold text-[#0F172A]">
                        {s.sheetName}
                      </div>
                      <div className="mt-1 flex flex-wrap items-center gap-1.5 text-[10px]">
                        {s.hasNameCol && (
                          <span className="rounded bg-emerald-100 px-1.5 py-0.5 font-semibold text-emerald-800">
                            ✓ 氏名列あり
                          </span>
                        )}
                        {s.hasCompanyCol && (
                          <span className="rounded bg-blue-100 px-1.5 py-0.5 font-semibold text-blue-800">
                            ✓ 所属機関・企業列あり
                          </span>
                        )}
                        {s.isCompanyOnlySheet && (
                          <span className="rounded bg-slate-200 px-1.5 py-0.5 font-semibold text-slate-700">
                            ⚠️ 事業所・企業一覧シート（スキップ推奨）
                          </span>
                        )}
                      </div>
                    </div>
                    <span className="shrink-0 font-mono text-xs font-bold text-[#0F172A] tabular-nums">
                      {s.rowCount} {isJp ? '名' : 'người'}
                    </span>
                  </button>
                );
              })}
            </div>

            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setSheetPickerModal(null)}
                className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] cursor-pointer"
              >
                {isJp ? 'キャンセル' : 'Hủy'}
              </button>
              <button
                type="button"
                onClick={handleConfirmSheetPickerImport}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                <Upload className="h-3.5 w-3.5" />
                {isJp ? 'このシートを取り込む' : 'Nhập sheet đã chọn'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* BULK DELETE CONFIRMATION MODAL */}
      {bulkDeleteConfirmOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-md rounded-lg border border-rose-200 bg-white p-5 shadow-xl">
            <div className="flex items-center gap-2 text-rose-700">
              <AlertTriangle className="h-5 w-5 shrink-0" />
              <h3 className="text-sm font-bold">
                {isJp
                  ? `現在のフォローリスト（全${normalizedRecords.length}件）をすべて削除しますか？`
                  : `Bạn có chắc muốn xóa sạch danh sách hỏi thăm（toàn bộ ${normalizedRecords.length} người）?`}
              </h3>
            </div>
            <p className="mt-2 text-xs text-[#475569]">
              {isJp
                ? '誤って取り込んだシートをやり直す際にご利用ください。削除後は新しいExcel / Googleシートをすぐ再読込できます。（他のタブの応募者・退職者データは保持されます）'
                : 'Dùng để xóa nhanh danh sách nạp nhầm trước khi nhập lại file Excel mới. (Dữ liệu Ứng viên và Nghỉ việc ở các tab khác vẫn được giữ nguyên 100%).'}
            </p>
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setBulkDeleteConfirmOpen(false)}
                className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
              >
                {isJp ? 'キャンセル' : 'Hủy'}
              </button>
              <button
                type="button"
                onClick={handleConfirmBulkDeleteAll}
                className="inline-flex items-center gap-1.5 rounded-md bg-rose-600 px-4 py-1.5 text-xs font-semibold text-white hover:bg-rose-700 cursor-pointer"
              >
                <Trash2 className="h-3.5 w-3.5" />
                {isJp ? `全${normalizedRecords.length}件を削除する` : `Xác nhận xóa ${normalizedRecords.length} người`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* GOOGLE SHEETS SYNC / PASTE MODAL */}
      {sheetsModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-xl rounded-lg border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <h3 className="flex items-center gap-2 text-sm font-bold text-[#0F172A]">
                <FileSpreadsheet className="h-4 w-4 text-emerald-600" />
                {isJp
                  ? 'Googleスプレッドシート同期・コピー貼付インポート'
                  : 'Đồng bộ Google Sheet hoặc Dán bảng trực tiếp'}
              </h3>
              <button
                type="button"
                onClick={() => setSheetsModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-4 space-y-4">
              <div>
                <label className="block text-xs font-semibold text-[#334155]">
                  {isJp
                    ? '① Googleスプレッドシート URL（「リンクを知っている全員が閲覧可」の設定時）'
                    : '① URL Google Sheets (khi sheet bật chế độ chia sẻ xem)'}
                </label>
                <div className="mt-1.5 flex gap-2">
                  <input
                    type="url"
                    value={sheetUrlInput}
                    onChange={(e) => setSheetUrlInput(e.target.value)}
                    placeholder="https://docs.google.com/spreadsheets/d/..."
                    className="flex-1 rounded-md border border-[#CBD5E1] px-3 py-1.5 text-xs text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  />
                  <button
                    type="button"
                    disabled={isFetchingSheet || !sheetUrlInput.trim()}
                    onClick={() => void handleFetchGoogleSheet()}
                    className="inline-flex items-center gap-1.5 rounded-md bg-blue-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-blue-700 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
                  >
                    {isFetchingSheet ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <RefreshCw className="h-3.5 w-3.5" />
                    )}
                    {isJp ? 'シート取得' : 'Tải Sheet'}
                  </button>
                </div>
              </div>

              <div className="border-t border-[#E2E8F0] pt-3">
                <label className="block text-xs font-semibold text-[#334155]">
                  {isJp
                    ? '② またはスプレッドシートから範囲コピーして直接貼り付け（非公開シートでも利用可能）'
                    : '② Hoặc copy vùng bảng từ Google Sheets/Excel rồi dán vào đây (dùng được cho sheet nội bộ)'}
                </label>
                <textarea
                  rows={6}
                  value={sheetPasteText}
                  onChange={(e) => setSheetPasteText(e.target.value)}
                  placeholder="管理番号&#9;氏名&#9;生年月日&#9;性別&#9;企業名&#9;店舗&#9;国籍&#9;連絡曜日&#9;前回連絡日&#9;メモ"
                  className="mt-1.5 w-full rounded-md border border-[#CBD5E1] p-2.5 font-mono text-xs text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                />
                <div className="mt-2 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setSheetsModalOpen(false)}
                    className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
                  >
                    {isJp ? '閉じる' : 'Đóng'}
                  </button>
                  <button
                    type="button"
                    disabled={!sheetPasteText.trim()}
                    onClick={handleImportPastedMatrix}
                    className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
                  >
                    <ClipboardPaste className="h-3.5 w-3.5" />
                    {isJp ? '貼り付けを取り込む' : 'Nhập dữ liệu vừa dán'}
                  </button>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ADD NEW TARGET MODAL */}
      {addModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <form
            onSubmit={handleSaveManualRecord}
            className="w-full max-w-lg rounded-lg border border-[#E2E8F0] bg-white p-5 shadow-xl"
          >
            <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <h3 className="text-sm font-bold text-[#0F172A]">
                {isJp ? '＋ 週1回フォロー対象者を追加' : '＋ Thêm nhân sự hỏi thăm hàng tuần'}
              </h3>
              <button
                type="button"
                onClick={() => setAddModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-3 grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '氏名 *' : 'Họ tên *'}
                </label>
                <input
                  type="text"
                  required
                  value={newRecForm.fullName}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, fullName: e.target.value }))
                  }
                  placeholder="NGUYEN VAN A"
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '国籍' : 'Quốc tịch'}
                </label>
                <select
                  value={newRecForm.nationality}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, nationality: e.target.value }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                >
                  {RESIGNATION_NATIONALITIES.map((nat) => (
                    <option key={nat} value={nat}>
                      {nat}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '在留資格' : 'Tư cách lưu trú (Visa)'}
                </label>
                <select
                  value={newRecForm.visaStatus}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, visaStatus: e.target.value }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                >
                  {VISA_STATUS_OPTIONS.map((v) => (
                    <option key={v} value={v}>
                      {v}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '生年 (例: 1997)' : 'Năm sinh (VD: 1997)'}
                </label>
                <input
                  type="number"
                  min={1950}
                  max={2015}
                  placeholder="1997"
                  value={newRecForm.birthYear}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, birthYear: e.target.value }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 font-mono text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '性別' : 'Giới tính'}
                </label>
                <select
                  value={newRecForm.gender}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, gender: e.target.value }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                >
                  <option value="">{isJp ? '未設定' : 'Chưa rõ'}</option>
                  <option value="男">{isJp ? '男 (Nam)' : 'Nam (男)'}</option>
                  <option value="女">{isJp ? '女 (Nữ)' : 'Nữ (女)'}</option>
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '生年月日' : 'Ngày sinh (tùy chọn)'}
                </label>
                <input
                  type="date"
                  value={newRecForm.birthDate}
                  onChange={(e) =>
                    setNewRecForm((p) => ({
                      ...p,
                      birthDate: e.target.value,
                      birthYear:
                        p.birthYear ||
                        String(parseBirthYearFromFlexibleInput(undefined, e.target.value) || ''),
                    }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 font-mono text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '入社日 / 入社予定日' : 'Ngày vào công ty (hoặc dự kiến)'}
                </label>
                <input
                  type="date"
                  value={newRecForm.joinDate}
                  onChange={(e) =>
                    setNewRecForm((p) => ({
                      ...p,
                      joinDate: e.target.value,
                    }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 font-mono text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '連絡曜日' : 'Thứ hỏi thăm'}
                </label>
                <select
                  value={newRecForm.weekdaySchedule}
                  onChange={(e) =>
                    setNewRecForm((p) => ({
                      ...p,
                      weekdaySchedule: e.target.value as WeeklyFollowupWeekday,
                    }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                >
                  {WEEKLY_WEEKDAY_OPTIONS.map((wd) => (
                    <option key={wd} value={wd}>
                      {wd}
                    </option>
                  ))}
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '受入企業名' : 'Công ty tiếp nhận'}
                </label>
                <input
                  type="text"
                  value={newRecForm.companyName}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, companyName: e.target.value }))
                  }
                  placeholder="株式会社〇〇"
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '店舗・配属先' : 'Cửa hàng / Nơi làm việc'}
                </label>
                <input
                  type="text"
                  value={newRecForm.workplaceName}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, workplaceName: e.target.value }))
                  }
                  placeholder="新宿店"
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  FB / Messenger
                </label>
                <input
                  type="text"
                  value={newRecForm.fbName}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, fbName: e.target.value }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? '電話番号' : 'Số điện thoại'}
                </label>
                <input
                  type="text"
                  value={newRecForm.phone}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, phone: e.target.value }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                />
              </div>
              <div className="sm:col-span-2">
                <label className="block text-[11px] font-semibold text-[#475569]">
                  {isJp ? 'メモ' : 'Ghi chú'}
                </label>
                <input
                  type="text"
                  value={newRecForm.memo}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, memo: e.target.value }))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-2.5 py-1.5 text-xs text-[#0F172A]"
                />
              </div>
            </div>

            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setAddModalOpen(false)}
                className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] cursor-pointer"
              >
                {isJp ? 'キャンセル' : 'Hủy'}
              </button>
              <button
                type="submit"
                className="rounded-md bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {isJp ? '登録する' : 'Lưu đối tượng'}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* RESIDENCE CARD MEDIA PREVIEW MODAL */}
      {cardMediaModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4">
          <div className="w-full max-w-lg rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-2">
              <h3 className="text-sm font-bold text-[#0F172A]">
                🪪 {cardMediaModal.record.fullName}
              </h3>
              <button
                type="button"
                onClick={() => setCardMediaModal(null)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <div className="mt-3 space-y-3">
              {cardMediaModal.media?.frontDataUrl ? (
                <img
                  src={cardMediaModal.media.frontDataUrl}
                  alt="Residence card front"
                  className="mx-auto max-h-72 rounded border border-[#E2E8F0] object-contain"
                />
              ) : (
                <p className="py-6 text-center text-xs text-[#64748B]">
                  {isJp
                    ? 'この端末のIndexedDBに保存されている画像がありません。'
                    : 'Chưa có ảnh thẻ lưu trong IndexedDB trên thiết bị này.'}
                </p>
              )}
            </div>
          </div>
        </div>
      )}

      {/* 1-CLICK TRANSFER TO RESIGNATION MODAL */}
      {transferModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-2xl rounded-lg border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <h3 className="flex items-center gap-2 text-sm font-bold text-[#0F172A]">
                <LogOut className="h-4 w-4 text-rose-600" />
                {isJp
                  ? `退職手続きへ移行（${transferModal.record.fullName}）`
                  : `Chuyển sang Quản lý Nghỉ việc (${transferModal.record.fullName})`}
              </h3>
              <button
                type="button"
                onClick={() => setTransferModal(null)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {!transferModal.transferred ? (
              <div className="mt-4 space-y-3">
                <p className="text-xs text-[#475569]">
                  {isJp
                    ? '最終出社日・有給休暇残日数・有給消化後の正式退職日・寮退去日・離職理由を入力して確定すると、退職者管理タブへ自動登録（退職日＋14日以内の入管届出・退職後4書類リマインド付）されます。'
                    : 'Nhập ngày đi làm cuối cùng, số ngày Yukyu còn, ngày nghỉ việc chính thức sau Yukyu, ngày ra KTX & lý do nghỉ để chuyển sang Quản lý nghỉ việc (tự tính hạn 14 ngày Nyukan & checklist 4 giấy tờ).'}
                </p>
                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label className="block text-xs font-semibold text-[#334155]">
                      {isJp ? '① 最終出社日' : '① Ngày đi làm cuối cùng'}
                    </label>
                    <input
                      type="date"
                      value={transferModal.lastWorkDate}
                      onChange={(e) => {
                        const nextLastWork = e.target.value;
                        const paidNum = Math.max(0, Math.round(Number(transferModal.paidLeaveDays) || 0));
                        const autoResig =
                          nextLastWork && paidNum > 0
                            ? addDaysToYmd(nextLastWork, paidNum)
                            : nextLastWork || transferModal.resignationDate;
                        setTransferModal((prev) =>
                          prev
                            ? {
                                ...prev,
                                lastWorkDate: nextLastWork,
                                resignationDate: autoResig,
                              }
                            : prev
                        );
                      }}
                      className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs text-[#0F172A]"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-[#334155]">
                      {isJp ? '② 有給休暇残日数（日）' : '② Số ngày Yukyu còn lại'}
                    </label>
                    <input
                      type="number"
                      min={0}
                      max={60}
                      value={transferModal.paidLeaveDays}
                      onChange={(e) => {
                        const val = e.target.value;
                        const paidNum = Math.max(0, Math.round(Number(val) || 0));
                        const baseWork = transferModal.lastWorkDate;
                        setTransferModal((prev) =>
                          prev
                            ? {
                                ...prev,
                                paidLeaveDays: val,
                                resignationDate:
                                  baseWork && paidNum >= 0
                                    ? addDaysToYmd(baseWork, paidNum)
                                    : prev.resignationDate,
                              }
                            : prev
                        );
                      }}
                      className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs text-[#0F172A] tabular-nums"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-[#334155]">
                      {isJp ? '③ 有給消化後の正式退職日 *' : '③ Ngày nghỉ chính thức sau Yukyu *'}
                    </label>
                    <input
                      type="date"
                      value={transferModal.resignationDate}
                      onChange={(e) =>
                        setTransferModal((prev) =>
                          prev ? { ...prev, resignationDate: e.target.value } : prev
                        )
                      }
                      className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs text-[#0F172A]"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-semibold text-[#334155]">
                      {isJp ? '④ 寮退去日' : '④ Ngày trả phòng KTX'}
                    </label>
                    <input
                      type="date"
                      value={transferModal.dormitoryMoveOutDate}
                      onChange={(e) =>
                        setTransferModal((prev) =>
                          prev ? { ...prev, dormitoryMoveOutDate: e.target.value } : prev
                        )
                      }
                      className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs text-[#0F172A]"
                    />
                  </div>
                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-[#334155]">
                      {isJp ? '⑤ 離職理由カテゴリ（定着分析連動）' : '⑤ Phân loại lý do nghỉ việc (Liên kết báo cáo)'}
                    </label>
                    <select
                      value={transferModal.turnoverReasonCategory}
                      onChange={(e) =>
                        setTransferModal((prev) =>
                          prev
                            ? {
                                ...prev,
                                turnoverReasonCategory: e.target.value as ResignationTurnoverReasonCategory,
                              }
                            : prev
                        )
                      }
                      className="mt-1 w-full rounded-md border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A]"
                    >
                      {RESIGNATION_TURNOVER_REASONS.map((r) => (
                        <option key={r.key} value={r.key}>
                          {isJp ? r.labelJa : r.labelVi}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="sm:col-span-2">
                    <label className="block text-xs font-semibold text-[#334155]">
                      {isJp ? '引継ぎ・退職メモ（任意）' : 'Ghi chú bàn giao (tùy chọn)'}
                    </label>
                    <input
                      type="text"
                      value={transferModal.notes}
                      onChange={(e) =>
                        setTransferModal((prev) =>
                          prev ? { ...prev, notes: e.target.value } : prev
                        )
                      }
                      placeholder={
                        isJp ? '例: 退職証明書・離職票の発行依頼済...' : 'VD: Đã dặn xin gensen + rishokuhyo...'
                      }
                      className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 text-xs text-[#0F172A]"
                    />
                  </div>
                  <div className="sm:col-span-2 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 text-xs text-[#475569]">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <span>
                        🏢 {transferModal.record.companyName || '—'}
                        {transferModal.record.workplaceName
                          ? ` (${transferModal.record.workplaceName})`
                          : ''}
                      </span>
                      <span className="font-mono tabular-nums">
                        ⏰ {isJp ? '入管14日法定期限 (3-1号):' : 'Hạn 14 ngày Nyukan (3-1号):'}{' '}
                        <strong className="text-rose-700">
                          {addDaysToYmd(transferModal.resignationDate || todayYmd, 14)}
                        </strong>
                      </span>
                    </div>
                  </div>
                </div>

                <div className="flex justify-end gap-2 pt-2">
                  <button
                    type="button"
                    onClick={() => setTransferModal(null)}
                    className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] cursor-pointer"
                  >
                    {isJp ? 'キャンセル' : 'Hủy'}
                  </button>
                  <button
                    type="button"
                    onClick={handleConfirmTransfer}
                    className="inline-flex items-center gap-1.5 rounded-md bg-rose-600 px-4 py-1.5 text-xs font-semibold text-white hover:bg-rose-700 cursor-pointer"
                  >
                    <LogOut className="h-3.5 w-3.5" />
                    {isJp ? '退職手続きへ移行確定' : 'Xác nhận chuyển sang Nghỉ việc'}
                  </button>
                </div>
              </div>
            ) : (
              <div className="mt-4 space-y-4">
                <div className="rounded-md border border-emerald-200 bg-emerald-50 p-3 text-xs font-semibold text-emerald-800">
                  ✅{' '}
                  {isJp
                    ? '退職者管理タブへ移行し、確認用メッセージ2通を作成しました。'
                    : 'Đã chuyển sang tab Quản lý nghỉ việc và tạo sẵn 2 mẫu tin nhắn xác nhận.'}
                </div>

                <div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-[#0F172A]">
                      {isJp
                        ? '① 本人向け確認メッセージ（母国語）'
                        : '① Tin nhắn gửi ứng viên (Ngôn ngữ bản địa)'}
                    </label>
                    <button
                      type="button"
                      onClick={async () => {
                        await copyTextSafely(transferModal.candidateNativeMsg);
                        onNotify(
                          isJp
                            ? '📋 本人向け文面をコピーしました'
                            : '📋 Đã copy tin nhắn cho ứng viên',
                          'success'
                        );
                      }}
                      className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] px-2.5 py-1 text-[11px] font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                    >
                      <Copy className="h-3 w-3" />
                      {isJp ? 'コピー' : 'Copy'}
                    </button>
                  </div>
                  <textarea
                    rows={3}
                    value={transferModal.candidateNativeMsg}
                    onChange={(e) =>
                      setTransferModal((p) =>
                        p ? { ...p, candidateNativeMsg: e.target.value } : p
                      )
                    }
                    className="mt-1.5 w-full rounded-md border border-[#CBD5E1] p-2.5 text-xs text-[#0F172A]"
                  />
                </div>

                <div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-[#0F172A]">
                      {isJp
                        ? '② 営業・受入企業向け報告メッセージ（日本語・14日期限案内付）'
                        : '② Tin nhắn báo Eigyo / Công ty (Tiếng Nhật + Nhắc hạn 14 ngày)'}
                    </label>
                    <button
                      type="button"
                      onClick={async () => {
                        await copyTextSafely(transferModal.eigyoJapaneseMsg);
                        onNotify(
                          isJp
                            ? '📋 営業向け報告文をコピーしました'
                            : '📋 Đã copy báo cáo cho Eigyo',
                          'success'
                        );
                      }}
                      className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] px-2.5 py-1 text-[11px] font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                    >
                      <Copy className="h-3 w-3" />
                      {isJp ? 'コピー' : 'Copy'}
                    </button>
                  </div>
                  <textarea
                    rows={6}
                    value={transferModal.eigyoJapaneseMsg}
                    onChange={(e) =>
                      setTransferModal((p) =>
                        p ? { ...p, eigyoJapaneseMsg: e.target.value } : p
                      )
                    }
                    className="mt-1.5 w-full rounded-md border border-[#CBD5E1] p-2.5 text-xs text-[#0F172A]"
                  />
                </div>

                <div className="flex justify-end">
                  <button
                    type="button"
                    onClick={() => setTransferModal(null)}
                    className="rounded-md bg-[#0F172A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-slate-800 cursor-pointer"
                  >
                    {isJp ? '完了・閉じる' : 'Xong & Đóng'}
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* WEEKLY SUMMARY REPORT MODAL */}
      {weeklySummaryModal !== null && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-2xl rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <div className="flex items-center justify-between gap-2">
              <h3 className="text-sm font-bold text-[#0F172A]">
                {isJp
                  ? '📋 週次フォローサマリー（プレビュー＆編集）'
                  : '📋 Báo cáo tổng hợp follow tuần (Xem trước & Sửa trước khi gửi)'}
              </h3>
              <button
                type="button"
                onClick={() => setWeeklySummaryModal(null)}
                className="text-[#64748B] hover:text-[#0F172A] cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <p className="mt-1 text-xs text-[#64748B]">
              {isJp
                ? 'クリップボードにコピー済みです。必要に応じて追記・修正して再コピーできます。'
                : 'Nội dung đã được copy sẵn vào bộ nhớ tạm. Bạn có thể sửa trực tiếp bên dưới rồi copy lại.'}
            </p>
            <textarea
              rows={14}
              value={weeklySummaryModal}
              onChange={(e) => setWeeklySummaryModal(e.target.value)}
              className="mt-3 w-full rounded-md border border-[#CBD5E1] bg-[#F8FAFC] p-3 font-mono text-xs leading-relaxed text-[#0F172A] focus:border-emerald-500 focus:bg-white focus:outline-none"
            />
            <div className="mt-3 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setWeeklySummaryModal(null)}
                className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
              >
                {isJp ? '閉じる' : 'Đóng'}
              </button>
              <button
                type="button"
                onClick={async () => {
                  await copyTextSafely(weeklySummaryModal);
                  onNotify(
                    isJp
                      ? '📋 サマリーを再コピーしました'
                      : '📋 Đã copy lại báo cáo tuần',
                    'success'
                  );
                }}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                <Copy className="h-3.5 w-3.5" />
                {isJp ? 'この内容をコピー' : 'Copy nội dung này'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* COMPANY SELF-SUPPORT SWITCH (🏢 自社支援へ切替 & 第3-3号) MODAL */}
      {selfSupportModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-lg border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <div className="flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <h3 className="flex items-center gap-2 text-sm font-bold text-[#0F172A]">
                <Building2 className="h-4 w-4 text-indigo-600" />
                {isJp
                  ? `自社支援へ切替（支援委託終了 · ${selfSupportModal.record.fullName}）`
                  : `Chuyển sang Công ty Tự Shien (${selfSupportModal.record.fullName})`}
              </h3>
              <button
                type="button"
                onClick={() => setSelfSupportModal(null)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="mt-3 rounded-md border border-indigo-200 bg-indigo-50/70 p-3 text-xs text-indigo-900">
              {isJp
                ? '※ 本人への就労継続のため「退職者管理」には登録しません。週次フォローのみ「自社支援切替（支援終了）」へ切り替え、参考様式第3-3号（14日以内届出）および引き継ぎ確認書を出力できます。'
                : '※ Vì nhân sự vẫn tiếp tục làm việc (chỉ chuyển sang công ty tự shien), hệ thống KHÔNG tạo hồ sơ bên Nghỉ việc. Chỉ dừng nhắc lịch hỏi thăm tuần và xuất mẫu Nyukan 3-3号 (hạn 14 ngày) + Giấy bàn giao.'}
            </div>

            <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="block text-xs font-semibold text-[#334155]">
                  {isJp ? '支援委託終了日 *' : 'Ngày kết thúc ủy thác shien *'}
                </label>
                <input
                  type="date"
                  value={selfSupportModal.supportEndDate}
                  onChange={(e) =>
                    setSelfSupportModal((prev) =>
                      prev ? { ...prev, supportEndDate: e.target.value } : prev
                    )
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs text-[#0F172A] tabular-nums"
                />
              </div>

              <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 text-xs text-[#475569]">
                <div>
                  🏢 {selfSupportModal.record.companyName || '—'}
                  {selfSupportModal.record.workplaceName
                    ? ` (${selfSupportModal.record.workplaceName})`
                    : ''}
                </div>
                <div className="mt-1 font-mono tabular-nums">
                  ⏰ {isJp ? '参考様式第3-3号 届出期限(14日以内):' : 'Hạn nộp Nyukan 3-3号 (14 ngày):'}{' '}
                  <strong className="text-indigo-700">
                    {addDaysToYmd(selfSupportModal.supportEndDate || todayYmd, 14)}
                  </strong>
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-[#334155]">
                  {isJp ? '企業側・引き継ぎ担当者名' : 'Người phụ trách tiếp nhận (phía công ty)'}
                </label>
                <input
                  type="text"
                  value={selfSupportModal.recipientName}
                  onChange={(e) =>
                    setSelfSupportModal((prev) =>
                      prev ? { ...prev, recipientName: e.target.value } : prev
                    )
                  }
                  placeholder={isJp ? '例：山田 太郎' : 'VD: Yamada Taro'}
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 text-xs text-[#0F172A]"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-[#334155]">
                  {isJp ? '引き継ぎ・申し送り事項' : 'Ghi chú bàn giao (Visa / Sinh hoạt...)'}
                </label>
                <input
                  type="text"
                  value={selfSupportModal.handoverNote}
                  onChange={(e) =>
                    setSelfSupportModal((prev) =>
                      prev ? { ...prev, handoverNote: e.target.value } : prev
                    )
                  }
                  placeholder={
                    isJp
                      ? '例：次回ビザ更新期限・定期面談資料共有済'
                      : 'VD: Đã bàn giao lịch gia hạn visa & hồ sơ mendan'
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 text-xs text-[#0F172A]"
                />
              </div>
            </div>

            <div className="mt-4 flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setSelfSupportModal(null)}
                className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] cursor-pointer"
              >
                {isJp ? '閉じる' : 'Đóng'}
              </button>
              <button
                type="button"
                onClick={handleConfirmSelfSupport}
                className="inline-flex items-center gap-1.5 rounded-md bg-indigo-600 px-4 py-1.5 text-xs font-semibold text-white hover:bg-indigo-700 cursor-pointer"
              >
                <Building2 className="h-3.5 w-3.5" />
                {selfSupportModal.confirmed
                  ? isJp
                    ? '切替内容・期限を更新'
                    : 'Cập nhật ngày / thông tin bàn giao'
                  : isJp
                  ? '切替確定・書類＆連絡文を作成'
                  : 'Xác nhận Tự shien · Tạo giấy tờ & tin nhắn'}
              </button>
            </div>

            {selfSupportModal.confirmed && (
              <div className="mt-4 space-y-4 border-t border-[#E2E8F0] pt-4">
                {/* Export & Print buttons for 3-3号 & Handover */}
                <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                  <div className="mb-2 text-xs font-bold text-[#0F172A]">
                    {isJp
                      ? '📄 入管届出（第3-3号）・支援引き継ぎ確認書の出力'
                      : '📄 Xuất mẫu Nyukan (3-3号) & Giấy bàn giao Tự Shien'}
                  </div>
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() =>
                        void exportNyukan33Excel({
                          record: selfSupportModal.record,
                          supportEndDate: selfSupportModal.supportEndDate,
                          recipientName: selfSupportModal.recipientName,
                          handoverNote: selfSupportModal.handoverNote,
                          companyMasters,
                          supportOrgs,
                        })
                      }
                      className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
                    >
                      <Download className="h-3.5 w-3.5" />
                      {isJp
                        ? '参考様式第3-3号 Excel (.xlsx)'
                        : 'Xuất Excel 第3-3号 (.xlsx)'}
                    </button>

                    <button
                      type="button"
                      onClick={() =>
                        printNyukan33Form({
                          record: selfSupportModal.record,
                          supportEndDate: selfSupportModal.supportEndDate,
                          recipientName: selfSupportModal.recipientName,
                          handoverNote: selfSupportModal.handoverNote,
                          companyMasters,
                          supportOrgs,
                        })
                      }
                      className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                    >
                      <Printer className="h-3.5 w-3.5 text-indigo-600" />
                      {isJp ? '参考様式第3-3号 PDF/印刷' : 'In PDF 第3-3号'}
                    </button>

                    <button
                      type="button"
                      onClick={() =>
                        printSupportHandoverConfirmation({
                          record: selfSupportModal.record,
                          supportEndDate: selfSupportModal.supportEndDate,
                          recipientName: selfSupportModal.recipientName,
                          handoverNote: selfSupportModal.handoverNote,
                          companyMasters,
                          supportOrgs,
                        })
                      }
                      className="inline-flex items-center gap-1.5 rounded-md border border-indigo-200 bg-indigo-50 px-3 py-1.5 text-xs font-semibold text-indigo-800 hover:bg-indigo-100 cursor-pointer"
                    >
                      <Printer className="h-3.5 w-3.5" />
                      {isJp ? '支援引き継ぎ確認書 PDF/印刷' : 'In Giấy xác nhận bàn giao'}
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        const nextDone = !selfSupportModal.record.supportEndHandoverCompleted;
                        const updatedRec: WeeklyFollowupRecord = {
                          ...selfSupportModal.record,
                          supportEndHandoverCompleted: nextDone,
                          updatedAt: new Date().toISOString(),
                        };
                        onSaveSingleRecord(updatedRec, false);
                        setSelfSupportModal((p) => (p ? { ...p, record: updatedRec } : p));
                        onNotify(
                          nextDone
                            ? isJp
                              ? '✅ 第3-3号届出・引き継ぎ完了として記録しました'
                              : '✅ Đã đánh dấu hoàn tất nộp 3-3号 & bàn giao'
                            : isJp
                            ? '↩️ 完了マークを解除しました'
                            : '↩️ Đã bỏ đánh dấu hoàn tất',
                          'success'
                        );
                      }}
                      className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-1.5 text-xs font-semibold cursor-pointer ${
                        selfSupportModal.record.supportEndHandoverCompleted
                          ? 'border-emerald-400 bg-emerald-600 text-white'
                          : 'border-emerald-200 bg-white text-emerald-700 hover:bg-emerald-50'
                      }`}
                    >
                      <FileCheck2 className="h-3.5 w-3.5" />
                      {selfSupportModal.record.supportEndHandoverCompleted
                        ? isJp
                          ? '✅ 3-3号・引継完了済'
                          : '✅ Đã xong 3-3 & bàn giao'
                        : isJp
                        ? '3-3号届出・引き継ぎ完了にする'
                        : 'Đánh dấu đã nộp 3-3号'}
                    </button>
                  </div>
                </div>

                {/* 2 Copyable Messages */}
                <div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-[#0F172A]">
                      {isJp
                        ? '① 本人向け案内メッセージ（自社支援切替のご案内）'
                        : '① Tin nhắn gửi ứng viên (Thông báo chuyển sang công ty tự shien)'}
                    </label>
                    <button
                      type="button"
                      onClick={async () => {
                        await copyTextSafely(selfSupportModal.candidateNativeMsg);
                        onNotify(
                          isJp
                            ? '📋 本人向け文面をコピーしました'
                            : '📋 Đã copy tin nhắn cho ứng viên',
                          'success'
                        );
                      }}
                      className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] px-2.5 py-1 text-[11px] font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                    >
                      <Copy className="h-3 w-3" />
                      {isJp ? 'コピー' : 'Copy'}
                    </button>
                  </div>
                  <textarea
                    rows={4}
                    value={selfSupportModal.candidateNativeMsg}
                    onChange={(e) =>
                      setSelfSupportModal((p) =>
                        p ? { ...p, candidateNativeMsg: e.target.value } : p
                      )
                    }
                    className="mt-1.5 w-full rounded-md border border-[#CBD5E1] p-2.5 text-xs text-[#0F172A]"
                  />
                </div>

                <div>
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-[#0F172A]">
                      {isJp
                        ? '② 営業・受入企業向け連絡文（日本語・3-3号14日期限＆引継書案内付）'
                        : '② Tin nhắn gửi Eigyo / Công ty (Tiếng Nhật · Kèm nhắc hạn 14 ngày 3-3号)'}
                    </label>
                    <button
                      type="button"
                      onClick={async () => {
                        await copyTextSafely(selfSupportModal.eigyoJapaneseMsg);
                        onNotify(
                          isJp
                            ? '📋 営業・企業向け文面をコピーしました'
                            : '📋 Đã copy tin nhắn cho Eigyo / Công ty',
                          'success'
                        );
                      }}
                      className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] px-2.5 py-1 text-[11px] font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                    >
                      <Copy className="h-3 w-3" />
                      {isJp ? 'コピー' : 'Copy'}
                    </button>
                  </div>
                  <textarea
                    rows={6}
                    value={selfSupportModal.eigyoJapaneseMsg}
                    onChange={(e) =>
                      setSelfSupportModal((p) =>
                        p ? { ...p, eigyoJapaneseMsg: e.target.value } : p
                      )
                    }
                    className="mt-1.5 w-full rounded-md border border-[#CBD5E1] p-2.5 text-xs text-[#0F172A]"
                  />
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* VISA RENEWAL COMPLETION MODAL (新カード反映・更新完了) */}
      {visaCompleteModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
          <div className="w-full max-w-md rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <div className="flex items-start justify-between gap-2">
              <div>
                <h3 className="text-sm font-bold text-[#0F172A]">
                  {isJp
                    ? `🎉 ビザ更新完了・新カード反映（${visaCompleteModal.record.fullName}）`
                    : `🎉 Hoàn tất gia hạn & Cập nhật thẻ mới (${visaCompleteModal.record.fullName})`}
                </h3>
                <p className="mt-1 text-xs text-[#64748B]">
                  {isJp
                    ? '新しい在留期限を入力すると、期限切れ警告が解除され、お祝いメッセージへ自動切替されます。'
                    : 'Nhập hạn thẻ ngoại kiều mới để tắt cảnh báo hết hạn và tự động chuyển tin nhắn tuần sang mẫu chúc mừng.'}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setVisaCompleteModal(null)}
                className="rounded p-1 text-[#94A3B8] hover:bg-[#F1F5F9] cursor-pointer"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <form onSubmit={handleConfirmVisaRenewalComplete} className="mt-4 space-y-3">
              {visaCompleteModal.record.visaExpiry && (
                <div className="rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-[#475569]">
                  {isJp ? '旧在留期限:' : 'Hạn thẻ cũ:'}{' '}
                  <strong className="font-mono text-[#0F172A]">
                    {visaCompleteModal.record.visaExpiry}
                  </strong>
                </div>
              )}

              <div>
                <label className="block text-xs font-semibold text-[#334155]">
                  {isJp ? '新しい在留期限 *' : 'Ngày hết hạn Visa mới *'}
                </label>
                <input
                  type="date"
                  required
                  value={visaCompleteModal.newVisaExpiry}
                  onChange={(e) =>
                    setVisaCompleteModal((p) =>
                      p ? { ...p, newVisaExpiry: e.target.value } : p
                    )
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs text-[#0F172A] focus:border-teal-500 focus:outline-none"
                />
              </div>

              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <div>
                  <label className="block text-xs font-semibold text-[#334155]">
                    {isJp ? '新在留カード番号（任意）' : 'Số thẻ mới (nếu đổi)'}
                  </label>
                  <input
                    type="text"
                    placeholder="AB12345678CD"
                    value={visaCompleteModal.newCardNumber}
                    onChange={(e) =>
                      setVisaCompleteModal((p) =>
                        p ? { ...p, newCardNumber: e.target.value } : p
                      )
                    }
                    className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs uppercase text-[#0F172A] focus:border-teal-500 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-[#334155]">
                    {isJp ? '受領日' : 'Ngày nhận thẻ'}
                  </label>
                  <input
                    type="date"
                    value={visaCompleteModal.renewedAt}
                    onChange={(e) =>
                      setVisaCompleteModal((p) =>
                        p ? { ...p, renewedAt: e.target.value } : p
                      )
                    }
                    className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 font-mono text-xs text-[#0F172A] focus:border-teal-500 focus:outline-none"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-[#334155]">
                  {isJp ? '更新メモ（任意）' : 'Ghi chú (tùy chọn)'}
                </label>
                <input
                  type="text"
                  placeholder={
                    isJp ? '例: 1年許可・オンライン申請完了' : 'VD: Gia hạn được 1 năm / đã nhận thẻ mới'
                  }
                  value={visaCompleteModal.note}
                  onChange={(e) =>
                    setVisaCompleteModal((p) => (p ? { ...p, note: e.target.value } : p))
                  }
                  className="mt-1 w-full rounded-md border border-[#CBD5E1] px-3 py-1.5 text-xs text-[#0F172A] focus:border-teal-500 focus:outline-none"
                />
              </div>

              <div className="flex items-center justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setVisaCompleteModal(null)}
                  className="rounded-md border border-[#E2E8F0] px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
                >
                  {isJp ? 'キャンセル' : 'Hủy'}
                </button>
                <button
                  type="submit"
                  className="inline-flex items-center gap-1.5 rounded-md bg-teal-600 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-teal-700 cursor-pointer"
                >
                  <CheckCircle2 className="h-3.5 w-3.5" />
                  {isJp ? '更新完了として保存' : 'Lưu hoàn tất Visa mới'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* REPLY PERSONALITY & INTENT DIAGNOSTIC MODAL */}
      {replyDiagModal && (
        <ReplyPersonalityModal
          isOpen={Boolean(replyDiagModal)}
          uiLang={lang}
          candidateName={replyDiagModal.record.fullName}
          initialText={replyDiagModal.initialText}
          existingInsight={replyDiagModal.record.replyPersonalityInsight}
          getIdToken={getIdToken}
          onClose={() => setReplyDiagModal(null)}
          onSaveInsight={(insight: CandidateReplyInsight) => {
            onSaveSingleRecord(
              {
                ...replyDiagModal.record,
                replyPersonalityInsight: insight,
                updatedAt: new Date().toISOString(),
              },
              false
            );
            setReplyDiagModal(null);
          }}
          onNotify={(msg) => onNotify(msg, 'success')}
        />
      )}

      {/* EXTERNAL HANDOVER CONFIRM MODAL */}
      {externalHandoverModal && onHandoverToExternalStaff && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-md rounded-xl border border-[#E2E8F0] bg-white p-5 shadow-xl">
            <h3 className="text-base font-bold text-[#0F172A]">
              {isJp
                ? '🔄 他担当へ引継ぎ（管理対象外にする）'
                : '🔄 Bàn giao cho người khác (Ngừng theo dõi định kỳ)'}
            </h3>
            <p className="mt-1.5 text-xs leading-relaxed text-[#475569]">
              {isJp
                ? `「${externalHandoverModal.record.fullName}」さんを他担当・他部署へ引き継ぎ、支援中一覧の定期連絡・面談リマインド対象から外します。（推薦済みの「入社完了（引継ぎ済）」及びレポートの入社実績にはそのまま残ります）`
                : `Bàn giao "${externalHandoverModal.record.fullName}" sang nhân sự/bộ phận khác và đưa khỏi danh sách nhắc lịch định kỳ của tab Đang shien (vẫn giữ nguyên trong Báo cáo nhập công ty & ngăn Đã nhập cty - Bàn giao).`}
            </p>
            <div className="mt-3">
              <label className="mb-1 block text-xs font-semibold text-[#0F172A]">
                {isJp ? '引継ぎ先担当者・部署メモ（任意）' : 'Ghi chú người/bộ phận tiếp nhận (tùy chọn)'}
              </label>
              <input
                type="text"
                value={externalHandoverModal.note}
                onChange={(e) =>
                  setExternalHandoverModal({
                    ...externalHandoverModal,
                    note: e.target.value,
                  })
                }
                placeholder={isJp ? '例：支援部・佐藤担当へ引継ぎ' : 'VD: Bàn giao cho bộ phận Shien khác'}
                className="w-full rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
              />
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setExternalHandoverModal(null)}
                className="rounded-md border border-[#E2E8F0] bg-white px-3.5 py-1.5 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] cursor-pointer"
              >
                {isJp ? 'キャンセル' : 'Hủy'}
              </button>
              <button
                type="button"
                onClick={() => {
                  onHandoverToExternalStaff(
                    externalHandoverModal.record,
                    externalHandoverModal.note
                  );
                  if (detailRecordId === externalHandoverModal.record.id) {
                    setDetailRecordId(null);
                  }
                  setExternalHandoverModal(null);
                }}
                className="rounded-md bg-amber-600 px-4 py-1.5 text-xs font-bold text-white hover:bg-amber-700 cursor-pointer"
              >
                {isJp ? '✅ 引継ぎ完了・管理対象外にする' : '✅ Xác nhận bàn giao'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

function recKey(id: string): string {
  return id;
}
