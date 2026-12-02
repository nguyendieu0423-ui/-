import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Calendar,
  CheckCircle2,
  ClipboardPaste,
  Copy,
  CreditCard,
  Download,
  Eye,
  FileSpreadsheet,
  Link2,
  Loader2,
  LogOut,
  MessageCircle,
  Plus,
  RefreshCw,
  RotateCcw,
  Search,
  Trash2,
  Upload,
  UserCheck,
  X,
} from 'lucide-react';
import type {
  Candidate,
  NyukanBilingualLang,
  WeeklyFollowupReaction,
  WeeklyFollowupRecord,
  WeeklyFollowupWeekday,
} from '../types/crm';
import { RESIGNATION_NATIONALITIES } from '../data/seedData';
import {
  addDaysToYmd,
  assessVisaExpiryForResignation,
  getJstTodayYmd,
  normalizeFlexibleDateToYmd,
  normalizeResignationNationality,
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
} from '../utils/crmHelpers';
import {
  buildTransferConfirmationMessages,
  buildWeeklyCheckinMessage,
  buildWeeklyFollowupRecordsFromMatrix,
  computeWeeklyFollowupScheduleStatus,
  exportWeeklyFollowupsToExcel,
  getWeeklyDefaultLang,
  matchWeeklyRecordToCandidate,
  mergeImportedWeeklyFollowupsPreservingExisting,
  normalizeWeeklyFollowupDates,
  parseWeeklyFollowupCsvOrTsv,
  parseWeeklyFollowupSpreadsheetFile,
  WEEKLY_CHECKIN_TOPICS,
  WEEKLY_REACTION_META,
  WEEKLY_WEEKDAY_OPTIONS,
} from '../utils/weeklyFollowupHelpers';
import type { UiLang } from '../i18n/crmTranslations';

interface WeeklyFollowupTabProps {
  lang?: UiLang;
  records: WeeklyFollowupRecord[];
  candidates?: Candidate[];
  getIdToken?: () => Promise<string | null>;
  onSaveRecords: (next: WeeklyFollowupRecord[]) => void;
  onSaveSingleRecord: (record: WeeklyFollowupRecord, isNew?: boolean) => void;
  onDeleteRecord: (record: WeeklyFollowupRecord) => void;
  onOpenCandidateProfile?: (candidate: Candidate) => void;
  onTransferToResignation: (
    record: WeeklyFollowupRecord,
    resignationDate: string
  ) => void;
  onNotify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

const PAGE_SIZE = 20;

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

export const WeeklyFollowupTab: React.FC<WeeklyFollowupTabProps> = ({
  lang = 'vi',
  records,
  candidates = [],
  getIdToken,
  onSaveRecords,
  onSaveSingleRecord,
  onDeleteRecord,
  onOpenCandidateProfile,
  onTransferToResignation,
  onNotify,
}) => {
  const isJp = lang === 'jp';
  const todayYmd = useMemo(() => getJstTodayYmd(), []);

  // Debounced search & pagination
  const [searchDraft, setSearchDraft] = useState('');
  const [debouncedSearch, setDebouncedSearch] = useState('');
  useEffect(() => {
    const timer = setTimeout(() => {
      setDebouncedSearch(searchDraft.trim().toLowerCase());
    }, 300);
    return () => clearTimeout(timer);
  }, [searchDraft]);

  const [weekdayFilter, setWeekdayFilter] = useState<'all' | WeeklyFollowupWeekday>('all');
  const [statusFilter, setStatusFilter] = useState<
    'all' | 'overdue_or_today' | 'upcoming' | 'done_this_week' | 'excluded'
  >('all');
  const [visibleCount, setVisibleCount] = useState(PAGE_SIZE);

  // Per-card message composer draft state
  const [cardLangOverrides, setCardLangOverrides] = useState<
    Record<string, NyukanBilingualLang | 'jp'>
  >({});
  const [cardTopicOverrides, setCardTopicOverrides] = useState<
    Record<string, 0 | 1 | 2 | 3>
  >({});
  const [cardMessageDrafts, setCardMessageDrafts] = useState<Record<string, string>>({});

  // Import / Google Sheets Sync modal
  const [sheetsModalOpen, setSheetsModalOpen] = useState(false);
  const [sheetUrlInput, setSheetUrlInput] = useState('');
  const [sheetPasteText, setSheetPasteText] = useState('');
  const [isFetchingSheet, setIsFetchingSheet] = useState(false);
  const fileImportRef = useRef<HTMLInputElement | null>(null);
  const batchCardInputRef = useRef<HTMLInputElement | null>(null);

  // Batch & single OCR state
  const [batchOcrProgress, setBatchOcrProgress] = useState<{
    current: number;
    total: number;
    fileName: string;
  } | null>(null);
  const [ocrLoadingId, setOcrLoadingId] = useState<string | null>(null);

  // Add / Edit modal
  const [addModalOpen, setAddModalOpen] = useState(false);
  const [newRecForm, setNewRecForm] = useState<{
    managementCode: string;
    fullName: string;
    nationality: string;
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

  // Transfer to resignation modal
  const [transferModal, setTransferModal] = useState<{
    record: WeeklyFollowupRecord;
    resignationDate: string;
    transferred: boolean;
    candidateNativeMsg: string;
    eigyoJapaneseMsg: string;
  } | null>(null);

  const normalizedRecords = useMemo(
    () => records.map((r) => normalizeWeeklyFollowupDates(r)),
    [records]
  );

  // Summary KPIs
  const summaryStats = useMemo(() => {
    let overdueOrToday = 0;
    let upcoming = 0;
    let doneThisWeek = 0;
    let excluded = 0;
    const byWeekday: Record<WeeklyFollowupWeekday, number> = {
      火曜: 0,
      水曜: 0,
      木曜: 0,
      金曜: 0,
      未設定: 0,
    };
    for (const r of normalizedRecords) {
      byWeekday[r.weekdaySchedule] = (byWeekday[r.weekdaySchedule] || 0) + 1;
      const st = computeWeeklyFollowupScheduleStatus(r, todayYmd);
      if (st.kind === 'overdue_or_today') overdueOrToday += 1;
      else if (st.kind === 'upcoming') upcoming += 1;
      else if (st.kind === 'done_this_week') doneThisWeek += 1;
      else excluded += 1;
    }
    return {
      total: normalizedRecords.length,
      overdueOrToday,
      upcoming,
      doneThisWeek,
      excluded,
      byWeekday,
    };
  }, [normalizedRecords, todayYmd]);

  const filteredAndSorted = useMemo(() => {
    const withStatus = normalizedRecords.map((record) => ({
      record,
      schedule: computeWeeklyFollowupScheduleStatus(record, todayYmd),
    }));

    const filtered = withStatus.filter(({ record, schedule }) => {
      if (weekdayFilter !== 'all' && record.weekdaySchedule !== weekdayFilter) return false;
      if (statusFilter !== 'all' && schedule.kind !== statusFilter) return false;
      if (debouncedSearch) {
        const hay = [
          record.managementCode,
          record.fullName,
          record.companyName,
          record.workplaceName,
          record.nationality,
          record.residenceCardNumber,
          record.fbName,
          record.phone,
          record.memo,
        ]
          .filter(Boolean)
          .join(' ')
          .toLowerCase();
        if (!hay.includes(debouncedSearch)) return false;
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
  }, [normalizedRecords, weekdayFilter, statusFilter, debouncedSearch, todayYmd]);

  useEffect(() => {
    setVisibleCount(PAGE_SIZE);
  }, [weekdayFilter, statusFilter, debouncedSearch]);

  const visibleItems = useMemo(
    () => filteredAndSorted.slice(0, visibleCount),
    [filteredAndSorted, visibleCount]
  );

  // Import Spreadsheet (.xlsx / .csv)
  const handleFileImport = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const parsed = await parseWeeklyFollowupSpreadsheetFile(file, candidates);
      if (parsed.length === 0) {
        onNotify(
          isJp
            ? '⚠️ 有効な対象者行が見つかりませんでした（氏名列をご確認ください）。'
            : '⚠️ Không tìm thấy dòng nhân sự hợp lệ trong file (vui lòng kiểm tra cột 氏名).',
          'error'
        );
        return;
      }
      const { merged, addedCount, updatedCount } =
        mergeImportedWeeklyFollowupsPreservingExisting(normalizedRecords, parsed, candidates);
      onSaveRecords(merged);
      onNotify(
        isJp
          ? `✅ 週1フォロー表を取り込みました（新規 ${addedCount}件 / 更新 ${updatedCount}件）`
          : `✅ Đã nhập danh sách hỏi thăm tuần (Thêm mới ${addedCount} / Cập nhật ${updatedCount})`,
        'success'
      );
    } catch (err) {
      onNotify(`⚠️ ${formatFriendlyAiError(err)}`, 'error');
    }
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

      const updated: WeeklyFollowupRecord = normalizeWeeklyFollowupDates({
        ...record,
        residenceCardNumber:
          sanitizeResidenceCardNumber(card.residenceCardNumber) ||
          record.residenceCardNumber,
        visaExpiry:
          normalizeFlexibleDateToYmd(card.visaExpiry) || record.visaExpiry,
        birthDate:
          normalizeFlexibleDateToYmd(card.birthDate) || record.birthDate,
        nationality: card.nationality
          ? normalizeResignationNationality(card.nationality)
          : record.nationality,
        address: card.address || record.address,
        gender: card.gender || record.gender,
        hasFrontCardImage: Boolean(compressedDataUrl) || record.hasFrontCardImage,
        updatedAt: new Date().toISOString(),
      });
      onSaveSingleRecord(updated, false);
      onNotify(
        isJp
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
          workingList[targetIdx] = normalizeWeeklyFollowupDates({
            ...cur,
            residenceCardNumber:
              sanitizeResidenceCardNumber(card.residenceCardNumber) ||
              cur.residenceCardNumber,
            visaExpiry: normalizeFlexibleDateToYmd(card.visaExpiry) || cur.visaExpiry,
            birthDate: normalizeFlexibleDateToYmd(card.birthDate) || cur.birthDate,
            nationality: card.nationality
              ? normalizeResignationNationality(card.nationality)
              : cur.nationality,
            address: card.address || cur.address,
            gender: card.gender || cur.gender,
            hasFrontCardImage: Boolean(compressedDataUrl) || cur.hasFrontCardImage,
            updatedAt: new Date().toISOString(),
          });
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
          const created = normalizeWeeklyFollowupDates({
            id: newId,
            fullName: card.fullName || file.name.replace(/\.[^.]+$/, ''),
            nationality: card.nationality
              ? normalizeResignationNationality(card.nationality)
              : linked?.nationality || '',
            gender: card.gender || '',
            birthDate: normalizeFlexibleDateToYmd(card.birthDate) || '',
            address: card.address || '',
            residenceCardNumber: sanitizeResidenceCardNumber(card.residenceCardNumber),
            visaStatus: card.visaStatus || '特定技能1号',
            visaExpiry: normalizeFlexibleDateToYmd(card.visaExpiry) || '',
            companyName: card.previousCompany || '',
            industry: card.industry || linked?.desiredIndustry || '',
            phone: linked?.phone || '',
            fbName: linked?.fbName || '',
            linkedCandidateId: linked?.id,
            weekdaySchedule: '未設定',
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
    onNotify(
      isJp
        ? `🪪 在留カード一括読込完了（既存更新 ${updatedCount}件 / 新規追加 ${createdCount}件）`
        : `🪪 Đã đọc xong ${files.length} ảnh thẻ (Cập nhật ${updatedCount} / Thêm mới ${createdCount})`,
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
    const draft: WeeklyFollowupRecord = normalizeWeeklyFollowupDates({
      id: `wf_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      managementCode: newRecForm.managementCode.trim(),
      fullName: newRecForm.fullName.trim(),
      nationality: newRecForm.nationality,
      companyName: newRecForm.companyName.trim(),
      workplaceName: newRecForm.workplaceName.trim(),
      weekdaySchedule: newRecForm.weekdaySchedule,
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

  const getActiveTopic = (rec: WeeklyFollowupRecord): 0 | 1 | 2 | 3 =>
    cardTopicOverrides[rec.id] !== undefined ? cardTopicOverrides[rec.id] : rec.topicIndex;

  const getActiveMessageText = (rec: WeeklyFollowupRecord): string => {
    if (cardMessageDrafts[rec.id] !== undefined) return cardMessageDrafts[rec.id];
    return buildWeeklyCheckinMessage(rec, getActiveTopic(rec), getActiveLang(rec));
  };

  const handleSelectTopicOrLang = (
    rec: WeeklyFollowupRecord,
    nextTopic: 0 | 1 | 2 | 3,
    nextLang: NyukanBilingualLang | 'jp'
  ) => {
    setCardTopicOverrides((prev) => ({ ...prev, [rec.id]: nextTopic }));
    setCardLangOverrides((prev) => ({ ...prev, [rec.id]: nextLang }));
    setCardMessageDrafts((prev) => ({
      ...prev,
      [rec.id]: buildWeeklyCheckinMessage(rec, nextTopic, nextLang),
    }));
  };

  const handleCopyAndMarkCompleted = async (rec: WeeklyFollowupRecord) => {
    const text = getActiveMessageText(rec);
    await copyTextSafely(text);
    const today = getJstTodayYmd();
    const nextTopic = (((getActiveTopic(rec) + 1) % 4) as 0 | 1 | 2 | 3);
    const updated = normalizeWeeklyFollowupDates({
      ...rec,
      lastContactDate: today,
      nextScheduledDate: addDaysToYmd(today, 7),
      topicIndex: nextTopic,
      reactionStatus:
        rec.reactionStatus === 'resigning_excluded' ? 'good' : rec.reactionStatus,
      updatedAt: new Date().toISOString(),
    });
    onSaveSingleRecord(updated, false);
    setCardTopicOverrides((prev) => ({ ...prev, [rec.id]: nextTopic }));
    setCardMessageDrafts((prev) => {
      const next = { ...prev };
      delete next[rec.id];
      return next;
    });
    onNotify(
      isJp
        ? `✅ コピー＆今週完了記録しました（次回予定: ${updated.nextScheduledDate}）`
        : `✅ Đã copy tin nhắn & đánh dấu hoàn thành tuần này (lần tới: ${updated.nextScheduledDate})`,
      'success'
    );
  };

  const handleOpenCardMedia = async (rec: WeeklyFollowupRecord) => {
    const media = await loadResidenceCardMedia(getWeeklyCardMediaKey(rec.id));
    setCardMediaModal({ record: rec, media });
  };

  const handleConfirmTransfer = () => {
    if (!transferModal) return;
    const cleanDate = normalizeFlexibleDateToYmd(transferModal.resignationDate) || todayYmd;
    onTransferToResignation(transferModal.record, cleanDate);
    const msgs = buildTransferConfirmationMessages(transferModal.record, cleanDate);
    setTransferModal({
      ...transferModal,
      resignationDate: cleanDate,
      transferred: true,
      candidateNativeMsg: msgs.candidateNativeMsg,
      eigyoJapaneseMsg: msgs.eigyoJapaneseMsg,
    });
  };

  return (
    <div className="space-y-4">
      {/* HEADER CARD */}
      <div className="rounded-lg border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="flex items-center gap-2 text-base font-bold text-[#0F172A]">
              <MessageCircle className="h-5 w-5 text-emerald-600" />
              {isJp
                ? '週1回フォロー連絡（火曜〜金曜 定期チェックイン）'
                : 'Hỏi thăm hàng tuần (Lịch Thứ 3 ~ Thứ 6 & Chuyển nghỉ việc 1-click)'}
            </h2>
            <p className="mt-1 text-xs text-[#64748B]">
              {isJp
                ? '4週ローテーション（体調・職場・シフト給与・生活面談）で1-click連絡＆次回予定（+7日）を自動計算します。退職申し出があればそのまま退職者管理タブへ移行できます。'
                : 'Tự động xoay vòng 4 chủ đề hỏi thăm (Sức khỏe, Công việc, Ca & Lương, Đời sống), tính lịch +7 ngày tiếp theo và chuyển thẳng sang Quản lý nghỉ việc kèm 2 mẫu tin nhắn.'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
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
              <button
                type="button"
                onClick={() => exportWeeklyFollowupsToExcel(normalizedRecords)}
                className="inline-flex items-center gap-1.5 rounded-md border border-[#E2E8F0] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                {isJp ? 'Excel出力' : 'Xuất Excel'}
              </button>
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

        {/* KPI BAR */}
        <div className="mt-4 grid grid-cols-2 gap-2.5 sm:grid-cols-4">
          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) =>
                prev === 'overdue_or_today' ? 'all' : 'overdue_or_today'
              )
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'overdue_or_today'
                ? 'border-rose-400 bg-rose-50'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-rose-200'
            }`}
          >
            <div className="text-[11px] font-semibold text-rose-700">
              {isJp ? '🔴 本日連絡・期限超過' : '🔴 Cần hỏi hôm nay / Quá hạn'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.overdueOrToday}
            </div>
          </button>

          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) => (prev === 'upcoming' ? 'all' : 'upcoming'))
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'upcoming'
                ? 'border-amber-400 bg-amber-50'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-amber-200'
            }`}
          >
            <div className="text-[11px] font-semibold text-amber-800">
              {isJp ? '🟡 3日以内に連絡予定' : '🟡 Sắp tới lịch (≤ 3 ngày)'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.upcoming}
            </div>
          </button>

          <button
            type="button"
            onClick={() =>
              setStatusFilter((prev) =>
                prev === 'done_this_week' ? 'all' : 'done_this_week'
              )
            }
            className={`rounded-lg border p-3 text-left transition-colors cursor-pointer ${
              statusFilter === 'done_this_week'
                ? 'border-emerald-400 bg-emerald-50'
                : 'border-[#E2E8F0] bg-[#F8FAFC] hover:border-emerald-200'
            }`}
          >
            <div className="text-[11px] font-semibold text-emerald-700">
              {isJp ? '🟢 今週連絡完了済' : '🟢 Đã hỏi thăm tuần này'}
            </div>
            <div className="mt-1 font-mono text-xl font-bold text-[#0F172A] tabular-nums">
              {summaryStats.doneThisWeek}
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
                  : 'Tìm theo tên, công ty, số thẻ, FB, ghi chú...'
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
      </div>

      {/* CARDS LIST */}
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
      ) : (
        <div className="space-y-3">
          {visibleItems.map(({ record, schedule }) => {
            const linkedCand = matchWeeklyRecordToCandidate(record, candidates);
            const visaAlert = assessVisaExpiryForResignation(record.visaExpiry);
            const activeTopic = getActiveTopic(record);
            const activeLang = getActiveLang(record);
            const messageText = getActiveMessageText(record);
            const isOcrBusy = ocrLoadingId === record.id;

            const scheduleBadgeClass =
              schedule.tone === 'rose'
                ? 'border-rose-200 bg-rose-50 text-rose-700'
                : schedule.tone === 'amber'
                ? 'border-amber-200 bg-amber-50 text-amber-800'
                : schedule.tone === 'emerald'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                : 'border-slate-300 bg-slate-100 text-slate-600';

            return (
              <div
                key={record.id}
                className={`rounded-lg border bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] transition-colors ${
                  record.reactionStatus === 'resigning_excluded'
                    ? 'border-slate-300 bg-slate-50/60 opacity-85'
                    : schedule.tone === 'rose'
                    ? 'border-rose-200'
                    : 'border-[#E2E8F0]'
                }`}
              >
                {/* CARD HEADER */}
                <div className="flex flex-wrap items-start justify-between gap-2">
                  <div className="min-w-0 flex-1 space-y-1">
                    <div className="flex flex-wrap items-center gap-2">
                      {record.managementCode && (
                        <span className="rounded border border-[#E2E8F0] bg-[#F8FAFC] px-1.5 py-0.5 font-mono text-[11px] font-semibold text-[#475569] tabular-nums">
                          {record.managementCode}
                        </span>
                      )}
                      <h3 className="text-sm font-bold text-[#0F172A]">
                        {record.fullName}
                      </h3>
                      {record.nationality && (
                        <span className="rounded border border-slate-200 bg-slate-50 px-2 py-0.5 text-[11px] font-medium text-[#334155]">
                          {record.nationality}
                        </span>
                      )}
                      <span
                        className={`rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums ${scheduleBadgeClass}`}
                      >
                        {isJp ? schedule.badgeJa : schedule.badgeVi}
                      </span>
                      {visaAlert && (
                        <span
                          className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap shrink-0 tabular-nums ${
                            visaAlert.status === 'expired' || visaAlert.status === 'critical'
                              ? 'border-rose-300 bg-rose-50 text-rose-700'
                              : 'border-amber-300 bg-amber-50 text-amber-800'
                          }`}
                        >
                          <AlertTriangle className="h-3 w-3" />
                          {visaAlert.label}
                        </span>
                      )}
                      {linkedCand && onOpenCandidateProfile && (
                        <button
                          type="button"
                          onClick={() => onOpenCandidateProfile(linkedCand)}
                          className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <UserCheck className="h-3 w-3" />
                          {isJp ? 'CRMプロフィール' : 'Mở hồ sơ CRM'}
                        </button>
                      )}
                    </div>

                    <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-[#475569]">
                      <span>
                        🏢{' '}
                        <strong className="text-[#0F172A]">
                          {record.companyName || (isJp ? '企業未設定' : 'Chưa rõ công ty')}
                        </strong>
                        {record.workplaceName ? ` · ${record.workplaceName}` : ''}
                      </span>
                      <span className="font-mono tabular-nums">
                        <Calendar className="mr-1 inline h-3 w-3 text-[#64748B]" />
                        {isJp ? '前回:' : 'Lần trước:'}{' '}
                        <strong>{record.lastContactDate || '—'}</strong> →{' '}
                        {isJp ? '次回:' : 'Lần tới:'}{' '}
                        <strong>{record.nextScheduledDate || '—'}</strong>
                      </span>
                      {record.residenceCardNumber && (
                        <span className="font-mono tabular-nums">
                          🪪 {record.residenceCardNumber}
                          {record.visaExpiry ? ` (${record.visaExpiry})` : ''}
                        </span>
                      )}
                      {record.fbName && <span>💬 FB: {record.fbName}</span>}
                      {record.phone && <span className="font-mono">📞 {record.phone}</span>}
                    </div>
                  </div>

                  {/* TOP-RIGHT QUICK CONTROLS */}
                  <div className="flex flex-wrap items-center gap-1.5">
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

                    <label className="inline-flex items-center gap-1 rounded-md border border-indigo-200 bg-indigo-50 px-2.5 py-1 text-xs font-semibold text-indigo-700 hover:bg-indigo-100 whitespace-nowrap shrink-0 cursor-pointer">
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
                        className="inline-flex items-center gap-1 rounded-md border border-[#E2E8F0] bg-white px-2 py-1 text-xs font-semibold text-[#475569] hover:bg-[#F8FAFC] whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        <Eye className="h-3.5 w-3.5" />
                        {isJp ? 'カード画像' : 'Ảnh thẻ'}
                      </button>
                    )}

                    <button
                      type="button"
                      disabled={record.reactionStatus === 'resigning_excluded'}
                      onClick={() =>
                        setTransferModal({
                          record,
                          resignationDate: todayYmd,
                          transferred: false,
                          candidateNativeMsg: '',
                          eigyoJapaneseMsg: '',
                        })
                      }
                      className="inline-flex items-center gap-1 rounded-md border border-rose-200 bg-rose-50 px-2.5 py-1 text-xs font-semibold text-rose-700 hover:bg-rose-100 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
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
                      onClick={() => {
                        void deleteResidenceCardMedia(getWeeklyCardMediaKey(record.id));
                        onDeleteRecord(record);
                      }}
                      title={isJp ? '削除' : 'Xóa'}
                      className="rounded-md border border-transparent p-1 text-[#94A3B8] hover:border-rose-200 hover:bg-rose-50 hover:text-rose-600 cursor-pointer"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>

                {/* REACTION STATUS & MEMO BAR */}
                <div className="mt-3 flex flex-wrap items-center gap-2 border-t border-[#F1F5F9] pt-2.5">
                  <div className="flex flex-wrap items-center gap-1">
                    {(['good', 'needs_followup', 'needs_interview'] as WeeklyFollowupReaction[]).map(
                      (reactionKey) => {
                        const meta = WEEKLY_REACTION_META[reactionKey];
                        const active = record.reactionStatus === reactionKey;
                        return (
                          <button
                            key={reactionKey}
                            type="button"
                            onClick={() =>
                              onSaveSingleRecord(
                                {
                                  ...record,
                                  reactionStatus: reactionKey,
                                  updatedAt: new Date().toISOString(),
                                },
                                false
                              )
                            }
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
                    value={record.memo || ''}
                    onChange={(e) =>
                      onSaveSingleRecord(
                        {
                          ...record,
                          memo: e.target.value,
                          updatedAt: new Date().toISOString(),
                        },
                        false
                      )
                    }
                    placeholder={
                      isJp
                        ? 'フォローメモ・本人の反応を入力...'
                        : 'Ghi chú phản hồi của ứng viên...'
                    }
                    className="min-w-[200px] flex-1 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1 text-xs text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>

                {/* 4-TOPIC ROTATING CHECK-IN COMPOSER */}
                {record.reactionStatus !== 'resigning_excluded' && (
                  <div className="mt-3 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <div className="flex flex-wrap items-center gap-1">
                        {WEEKLY_CHECKIN_TOPICS.map((topic) => {
                          const isCur = activeTopic === topic.index;
                          return (
                            <button
                              key={topic.index}
                              type="button"
                              onClick={() =>
                                handleSelectTopicOrLang(record, topic.index, activeLang)
                              }
                              className={`rounded px-2 py-1 text-[11px] font-semibold whitespace-nowrap shrink-0 cursor-pointer ${
                                isCur
                                  ? 'bg-[#0F172A] text-white'
                                  : 'border border-[#E2E8F0] bg-white text-[#475569] hover:bg-slate-50'
                              }`}
                            >
                              {isJp ? topic.titleJa : topic.titleVi}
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
                              e.target.value as NyukanBilingualLang | 'jp'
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
                            handleSelectTopicOrLang(record, activeTopic, activeLang)
                          }
                          title={isJp ? '初期文面に戻す' : 'Khôi phục mẫu gốc'}
                          className="inline-flex items-center gap-1 rounded border border-[#E2E8F0] bg-white px-2 py-1 text-[11px] font-medium text-[#475569] hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <RotateCcw className="h-3 w-3" />
                        </button>
                      </div>
                    </div>

                    <textarea
                      rows={2}
                      value={messageText}
                      onChange={(e) =>
                        setCardMessageDrafts((prev) => ({
                          ...prev,
                          [record.id]: e.target.value,
                        }))
                      }
                      className="mt-2 w-full rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs leading-relaxed text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                    />

                    <div className="mt-2 flex flex-wrap items-center justify-end gap-2">
                      <button
                        type="button"
                        onClick={async () => {
                          await copyTextSafely(messageText);
                          onNotify(
                            isJp ? '📋 メッセージをコピーしました' : '📋 Đã copy tin nhắn',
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
                        onClick={() => void handleCopyAndMarkCompleted(record)}
                        className="inline-flex items-center gap-1.5 rounded-md bg-[#16A34A] px-3 py-1 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        <CheckCircle2 className="h-3.5 w-3.5" />
                        {isJp
                          ? 'コピー＆今週連絡済みにする (+7日)'
                          : 'Copy & Đánh dấu xong tuần này (+7 ngày)'}
                      </button>
                    </div>
                  </div>
                )}
              </div>
            );
          })}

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
                  placeholder={
                    isJp
                      ? '管理番号\t氏名\t企業名\t店舗\t国籍\t連絡曜日\t前回連絡日\tメモ...'
                      : '管理番号\t氏名\t企業名\t店舗\t国籍\t連絡曜日\t前回連絡日\tメモ...'
                  }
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
                  {isJp ? '管理番号' : 'Mã quản lý'}
                </label>
                <input
                  type="text"
                  value={newRecForm.managementCode}
                  onChange={(e) =>
                    setNewRecForm((p) => ({ ...p, managementCode: e.target.value }))
                  }
                  placeholder="K-001"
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
                    ? '退職予定日を確定すると、退職者管理タブへ自動登録（退職日＋14日以内の入管届出リマインド付）され、週次フォローリスト上は「退職予定（対象外）」に切り替わります。'
                    : 'Khi xác nhận ngày nghỉ việc, hệ thống sẽ tự tạo hồ sơ bên Quản lý nghỉ việc (kèm nhắc hạn 14 ngày Nyukan), đồng thời chuyển trạng thái người này thành "Sắp nghỉ việc (Đã chuyển)".'}
                </p>
                <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <div>
                    <label className="block text-xs font-semibold text-[#334155]">
                      {isJp ? '退職予定日 *' : 'Ngày dự kiến nghỉ việc *'}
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
                  <div className="rounded-md border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 text-xs text-[#475569]">
                    <div>
                      🏢 {transferModal.record.companyName || '—'}
                      {transferModal.record.workplaceName
                        ? ` (${transferModal.record.workplaceName})`
                        : ''}
                    </div>
                    <div className="mt-1 font-mono tabular-nums">
                      ⏰ {isJp ? '入管14日法定期限:' : 'Hạn 14 ngày Nyukan:'}{' '}
                      <strong className="text-rose-700">
                        {addDaysToYmd(transferModal.resignationDate || todayYmd, 14)}
                      </strong>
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
                        onNotify(isJp ? '📋 本人向け文面をコピーしました' : '📋 Đã copy tin nhắn cho ứng viên', 'success');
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
                        onNotify(isJp ? '📋 営業向け報告文をコピーしました' : '📋 Đã copy báo cáo cho Eigyo', 'success');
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
    </div>
  );
};
