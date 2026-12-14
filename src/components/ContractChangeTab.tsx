import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Building2,
  Calendar,
  CalendarCheck,
  CheckCircle2,
  ChevronDown,
  ClipboardPaste,
  Copy,
  CreditCard,
  Download,
  Edit3,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  Layers,
  Loader2,
  Lock,
  Plus,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import type {
  Candidate,
  ContractChangeProcedureType,
  ContractChangeRecord,
  NyukanCompanyMaster,
  RegisteredSupportOrgMaster,
  WorkplaceLocationEntry,
} from '../types/crm';
import {
  INDUSTRIES,
  JLPT_LEVELS,
  RESIGNATION_NATIONALITIES,
  RESIGNATION_STATUSES,
  VISA_STATUS_OPTIONS,
} from '../data/seedData';
import {
  addDaysToYmd,
  assessVisaExpiryForResignation,
  getResignationStatusLabel,
  mapIndustryToDefaultJobCategory,
  normalizeResignationNationality,
  NYUKAN_SUBMISSION_METHODS,
  subtractDaysFromYmd,
} from '../utils/resignationHelpers';
import {
  applyManualProtectionOnContractChangeSave,
  assessContractChangeDeadline,
  buildContractChangeEigyoMessage,
  buildContractChangeEigyoPresetMessage,
  CONTRACT_CHANGE_PROCEDURE_OPTIONS,
  exportContractChangesToExcel,
  getContractChangeProcedureLabel,
  getContractChangeProcedureShortLabel,
  hasUnconfirmedContractChangeDate,
  mergePastedContractChangesPreservingExisting,
  normalizeAndAutoComputeContractChangeDates,
  parseContractChangeSpreadsheetFile,
  parseGoogleSheetsContractChangePaste,
  type ContractChangeEigyoPresetId,
  type ContractChangeImportPreviewRow,
} from '../utils/contractChangeHelpers';
import {
  findMatchingCandidateForResignation,
  findMatchingCompanyMaster,
  loadSavedCompanyWorkplaces,
  normalizeCompanyMatchKey,
} from '../utils/nyukanHelpers';
import {
  compressImageFileUnderLimit,
  deleteResidenceCardMedia,
  loadResidenceCardMedia,
  saveResidenceCardMediaSide,
} from '../utils/idbMediaStorage';
import {
  extractResidenceCardAndDesignationViaServer,
  formatFriendlyAiError,
} from '../utils/crmHelpers';
import { isValidGoogleCalendarUrl } from '../utils/calendarHelpers';
import { CompanyMasterModal } from './CompanyMasterModal';
import { EigyoMessagePreviewModal } from './EigyoMessageComposer';
import { NyukanPaperworkModal, type NyukanModalMode } from './NyukanPaperworkModal';
import type { UiLang } from '../i18n/crmTranslations';

interface ContractChangeTabProps {
  lang?: UiLang;
  records: ContractChangeRecord[];
  candidates?: Candidate[];
  companyMasters?: NyukanCompanyMaster[];
  supportOrgs?: RegisteredSupportOrgMaster[];
  onSaveCompanyMasters?: (next: NyukanCompanyMaster[]) => void;
  onSaveSupportOrgs?: (next: RegisteredSupportOrgMaster[]) => void;
  onOpenCandidateProfile?: (candidate: Candidate) => void;
  getIdToken?: () => Promise<string | null>;
  onSaveRecord: (record: ContractChangeRecord, isNew: boolean) => Promise<void> | void;
  onBulkUpdateRecords?: (updated: ContractChangeRecord[]) => Promise<void> | void;
  onMarkContractChangeComplete?: (ids: string[]) => Promise<void> | void;
  onDeleteRecord: (record: ContractChangeRecord) => Promise<void> | void;
  onStatusChange: (record: ContractChangeRecord, nextStatus: string) => Promise<void> | void;
  onSyncCalendarSingle: (record: ContractChangeRecord) => Promise<void> | void;
  onSyncCalendarBulk: () => Promise<void> | void;
  syncingCalendarIds: Record<string, boolean>;
  isBulkCalendarSyncing: boolean;
  onNotify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

const PAGE_SIZE = 20;

const EMPTY_CC_FORM: Omit<ContractChangeRecord, 'id'> = {
  managementCode: '',
  fullName: '',
  nationality: '国籍不明',
  gender: '男',
  birthDate: '',
  address: '',
  residenceCardNumber: '',
  visaStatus: '特定技能1号',
  visaPeriod: '',
  visaExpiry: '',
  companyName: '',
  procedureType: 'contract_change',
  changeDate: '',
  paperworkDeadline: '',
  legalDeadline: '',
  paperworkStatus: 'Chưa làm',
  industry: '',
  jobCategory: '',
  jlpt: 'N3',
  changeDetails: '就業場所・労働条件の変更（参考様式第3-1-1号 / 1-6別紙）',
  handoverNotes: '',
  phone: '',
  fbName: '',
  submissionMethod: '電子申請',
  hasFrontCardImage: false,
  hasBackCardImage: false,
};

export const ContractChangeTab: React.FC<ContractChangeTabProps> = ({
  lang = 'vi',
  records,
  candidates = [],
  companyMasters = [],
  supportOrgs = [],
  onSaveCompanyMasters,
  onSaveSupportOrgs,
  onOpenCandidateProfile,
  getIdToken,
  onSaveRecord,
  onBulkUpdateRecords,
  onMarkContractChangeComplete,
  onDeleteRecord,
  onStatusChange,
  onSyncCalendarSingle,
  onSyncCalendarBulk,
  syncingCalendarIds,
  isBulkCalendarSyncing,
  onNotify,
}) => {
  const isJp = lang === 'jp';
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const frontCardInputRef = useRef<HTMLInputElement | null>(null);
  const backCardInputRef = useRef<HTMLInputElement | null>(null);
  const ocrMultiInputRef = useRef<HTMLInputElement | null>(null);

  // Debounced search & pagination
  const [searchInput, setSearchInput] = useState('');
  const [debouncedSearch, setDebouncedSearch] = useState('');
  const [procedureFilter, setProcedureFilter] = useState<'all' | ContractChangeProcedureType>('all');
  const [statusFilter, setStatusFilter] = useState('all');
  const [nationalityFilter, setNationalityFilter] = useState('all');
  const [unconfirmedOnly, setUnconfirmedOnly] = useState(false);
  const [visibleLimit, setVisibleLimit] = useState(PAGE_SIZE);

  useEffect(() => {
    const timer = window.setTimeout(() => {
      setDebouncedSearch(searchInput);
    }, 300);
    return () => window.clearTimeout(timer);
  }, [searchInput]);

  useEffect(() => {
    setVisibleLimit(PAGE_SIZE);
  }, [debouncedSearch, procedureFilter, statusFilter, nationalityFilter, unconfirmedOnly]);

  // Add/Edit Modal State
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [editingRecord, setEditingRecord] = useState<ContractChangeRecord | null>(null);
  const [draftRecordId, setDraftRecordId] = useState<string>('');
  const [formState, setFormState] = useState<Omit<ContractChangeRecord, 'id'>>(EMPTY_CC_FORM);
  const [customNationalityInput, setCustomNationalityInput] = useState('');
  const [selectedCandidatePick, setSelectedCandidatePick] = useState('');
  const [frontCardPreview, setFrontCardPreview] = useState<string>('');
  const [backCardPreview, setBackCardPreview] = useState<string>('');
  const [isReadingOcr, setIsReadingOcr] = useState(false);

  // Batch & Modals State
  const [selectedIdsForBatch, setSelectedIdsForBatch] = useState<string[]>([]);
  const [isCompanyMasterOpen, setIsCompanyMasterOpen] = useState(false);
  const [nyukanModalState, setNyukanModalState] = useState<{
    isOpen: boolean;
    mode: NyukanModalMode;
    contractChanges: ContractChangeRecord[];
  }>({ isOpen: false, mode: '3-1-1-and-1-6', contractChanges: [] });

  // Excel/CSV & Paste Import Modals
  const [isPasteModalOpen, setIsPasteModalOpen] = useState(false);
  const [pasteRawText, setPasteRawText] = useState('');
  const [importPreviewRows, setImportPreviewRows] = useState<ContractChangeImportPreviewRow[]>([]);
  const [importSheetName, setImportSheetName] = useState('');
  const [isImportModalOpen, setIsImportModalOpen] = useState(false);

  // Eigyo Message Preview Modal
  const [eigyoModal, setEigyoModal] = useState<{
    recordIds: string[];
    companyName: string;
    peopleNames: string[];
    changeDate: string;
    legalDeadline: string;
    procedureType: ContractChangeProcedureType;
    visaExpiry?: string;
    workplaces?: WorkplaceLocationEntry[];
    initialText: string;
    text: string;
    activePresetId: ContractChangeEigyoPresetId;
  } | null>(null);

  const stats = useMemo(() => {
    let overdueOrUrgent = 0;
    let warn7 = 0;
    let done = 0;
    let unconfirmedCount = 0;
    let incompleteAll = 0;
    let byChange = 0;
    let byTermination = 0;
    let byNew = 0;

    records.forEach((r) => {
      if (r.procedureType === 'contract_termination') byTermination += 1;
      else if (r.procedureType === 'contract_new') byNew += 1;
      else byChange += 1;

      const a = assessContractChangeDeadline(
        r.paperworkDeadline,
        r.legalDeadline,
        r.paperworkStatus,
        lang
      );
      if (a.urgency === 'done') {
        done += 1;
      } else {
        incompleteAll += 1;
        if (a.urgency === 'overdue' || a.urgency === 'urgent3') overdueOrUrgent += 1;
        else if (a.urgency === 'warn7') warn7 += 1;
      }
      if (hasUnconfirmedContractChangeDate(r)) unconfirmedCount += 1;
    });

    return {
      total: records.length,
      overdueOrUrgent,
      warn7,
      done,
      unconfirmedCount,
      incompleteAll,
      byChange,
      byTermination,
      byNew,
    };
  }, [records, lang]);

  const filteredRecords = useMemo(() => {
    const q = debouncedSearch.trim().toLowerCase();
    return [...records]
      .filter((r) => {
        if (procedureFilter !== 'all' && r.procedureType !== procedureFilter) return false;
        if (unconfirmedOnly && !hasUnconfirmedContractChangeDate(r)) return false;
        if (statusFilter === 'incomplete_all') {
          if (r.paperworkStatus === 'Hoàn tất') return false;
        } else if (statusFilter !== 'all' && r.paperworkStatus !== statusFilter) {
          return false;
        }
        const nat = normalizeResignationNationality(r.nationality);
        if (nationalityFilter !== 'all' && nat !== nationalityFilter) return false;
        if (!q) return true;
        return [
          r.fullName,
          r.companyName,
          nat,
          r.residenceCardNumber,
          r.industry,
          r.jobCategory,
          r.changeDetails,
          r.handoverNotes,
          r.managementCode,
          r.phone,
          r.fbName,
        ]
          .filter(Boolean)
          .some((v) => String(v).toLowerCase().includes(q));
      })
      .sort((a, b) => {
        const rank = (rec: ContractChangeRecord) => {
          const u = assessContractChangeDeadline(
            rec.paperworkDeadline,
            rec.legalDeadline,
            rec.paperworkStatus,
            lang
          ).urgency;
          if (u === 'overdue') return 0;
          if (u === 'urgent3') return 1;
          if (u === 'warn7') return 2;
          if (u === 'normal') return 3;
          return 4;
        };
        return rank(a) - rank(b);
      });
  }, [
    records,
    debouncedSearch,
    procedureFilter,
    unconfirmedOnly,
    statusFilter,
    nationalityFilter,
    lang,
  ]);

  const displayedRecords = useMemo(
    () => filteredRecords.slice(0, visibleLimit),
    [filteredRecords, visibleLimit]
  );

  const openAddModal = () => {
    const newId = `cc_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    setEditingRecord(null);
    setDraftRecordId(newId);
    setFormState({ ...EMPTY_CC_FORM });
    setCustomNationalityInput('');
    setSelectedCandidatePick('');
    setFrontCardPreview('');
    setBackCardPreview('');
    setIsModalOpen(true);
  };

  const openEditModal = async (rec: ContractChangeRecord) => {
    const normalized = normalizeAndAutoComputeContractChangeDates(rec);
    const normNat = normalizeResignationNationality(normalized.nationality);
    const isPresetNat = RESIGNATION_NATIONALITIES.includes(
      normNat as (typeof RESIGNATION_NATIONALITIES)[number]
    );
    setEditingRecord(rec);
    setDraftRecordId(rec.id);
    setFormState({
      managementCode: normalized.managementCode || '',
      fullName: normalized.fullName,
      nationality: isPresetNat ? normNat : 'その他',
      gender: normalized.gender || '男',
      birthDate: normalized.birthDate || '',
      address: normalized.address || '',
      residenceCardNumber: normalized.residenceCardNumber || '',
      visaStatus: normalized.visaStatus || '特定技能1号',
      visaPeriod: normalized.visaPeriod || '',
      visaExpiry: normalized.visaExpiry || '',
      companyName: normalized.companyName || '',
      procedureType: normalized.procedureType || 'contract_change',
      changeDate: normalized.changeDate || '',
      changeDateRaw: normalized.changeDateRaw,
      paperworkDeadline: normalized.paperworkDeadline || '',
      legalDeadline: normalized.legalDeadline || '',
      paperworkStatus: normalized.paperworkStatus || 'Chưa làm',
      industry: normalized.industry || '',
      jobCategory:
        normalized.jobCategory || mapIndustryToDefaultJobCategory(normalized.industry || ''),
      jlpt: normalized.jlpt || 'N3',
      changeDetails: normalized.changeDetails || '',
      handoverNotes: normalized.handoverNotes || '',
      phone: normalized.phone || '',
      fbName: normalized.fbName || '',
      submissionMethod: normalized.submissionMethod || '電子申請',
      hasFrontCardImage: normalized.hasFrontCardImage,
      hasBackCardImage: normalized.hasBackCardImage,
      linkedCandidateId: normalized.linkedCandidateId,
      sourceResignationId: normalized.sourceResignationId,
      googleCalendarEventId: normalized.googleCalendarEventId,
      googleCalendarEventLink: normalized.googleCalendarEventLink,
      manualProtectedFields: normalized.manualProtectedFields,
      gasProtected: normalized.gasProtected,
    });
    setCustomNationalityInput(isPresetNat ? '' : normNat === 'その他' ? '' : normNat);
    setSelectedCandidatePick(normalized.linkedCandidateId || '');
    setFrontCardPreview('');
    setBackCardPreview('');
    setIsModalOpen(true);

    const media = await loadResidenceCardMedia(rec.id);
    if (media) {
      setFrontCardPreview(media.frontDataUrl || '');
      setBackCardPreview(media.backDataUrl || '');
    }
  };

  const handleCandidatePickChange = (candId: string) => {
    setSelectedCandidatePick(candId);
    const cand = candidates.find((c) => c.id === candId);
    if (!cand) return;
    const draft = cand.savedRirekisho?.draft;
    const nat = normalizeResignationNationality(draft?.nationality || cand.nationality || '');
    const isPresetNat = RESIGNATION_NATIONALITIES.includes(
      nat as (typeof RESIGNATION_NATIONALITIES)[number]
    );
    const ind = cand.desiredIndustry || '';
    const compHint = cand.naiteiCompany || cand.proposedCompany || '';

    setFormState((prev) => ({
      ...prev,
      fullName: draft?.fullName || cand.name || prev.fullName,
      nationality: nat && nat !== '国籍不明' ? (isPresetNat ? nat : 'その他') : prev.nationality,
      gender: draft?.gender || cand.gender || prev.gender,
      birthDate: draft?.birthDate || cand.birthDate || prev.birthDate,
      address: draft?.address || cand.address || prev.address,
      residenceCardNumber: cand.residenceCardNumber || prev.residenceCardNumber,
      visaExpiry: draft?.visaExpiry || cand.visaExpiry || prev.visaExpiry,
      visaStatus: draft?.visaStatus || cand.visaStatus || prev.visaStatus || '特定技能1号',
      companyName: prev.companyName || compHint,
      industry: ind || prev.industry,
      jobCategory: prev.jobCategory || mapIndustryToDefaultJobCategory(ind),
      jlpt: cand.jlpt || prev.jlpt,
      phone: draft?.phone || cand.phone || prev.phone,
      fbName: cand.fbName || prev.fbName,
      linkedCandidateId: cand.id,
    }));
    if (nat && !isPresetNat && nat !== 'その他') {
      setCustomNationalityInput(nat);
    }
  };

  const handleOcrAndStoreCardImages = async (
    files: File[],
    sideHint?: 'front' | 'back' | 'auto'
  ) => {
    if (files.length === 0) return;
    setIsReadingOcr(true);
    try {
      const targetRecordId = editingRecord?.id || draftRecordId || `cc_${Date.now()}`;
      if (!draftRecordId) setDraftRecordId(targetRecordId);

      // Client-side compression (<150KB) & IndexedDB persistence for images
      let storedFront = Boolean(formState.hasFrontCardImage);
      let storedBack = Boolean(formState.hasBackCardImage);

      for (let idx = 0; idx < files.length; idx += 1) {
        const f = files[idx];
        const compressed = await compressImageFileUnderLimit(f);
        if (compressed) {
          const targetSide: 'front' | 'back' =
            sideHint === 'front'
              ? 'front'
              : sideHint === 'back'
              ? 'back'
              : idx === 0 && !storedFront
              ? 'front'
              : 'back';
          await saveResidenceCardMediaSide(targetRecordId, targetSide, compressed);
          if (targetSide === 'front') {
            setFrontCardPreview(compressed);
            storedFront = true;
          } else {
            setBackCardPreview(compressed);
            storedBack = true;
          }
        }
      }

      const card = await extractResidenceCardAndDesignationViaServer(files, getIdToken, lang);
      const normNat = card.nationality
        ? normalizeResignationNationality(card.nationality)
        : '';
      const isPresetNat = normNat
        ? RESIGNATION_NATIONALITIES.includes(
            normNat as (typeof RESIGNATION_NATIONALITIES)[number]
          )
        : true;
      const matchedIndustry = card.industry
        ? INDUSTRIES.find((ind) => ind === card.industry) ||
          INDUSTRIES.find((ind) => ind.includes(card.industry) || card.industry.includes(ind)) ||
          card.industry
        : '';
      const resolvedJobCategory =
        card.jobCategory ||
        (matchedIndustry ? mapIndustryToDefaultJobCategory(matchedIndustry) : '');

      setFormState((prev) => ({
        ...prev,
        fullName: card.fullName || prev.fullName,
        gender: card.gender || prev.gender,
        birthDate: card.birthDate || prev.birthDate,
        nationality: normNat ? (isPresetNat ? normNat : 'その他') : prev.nationality,
        residenceCardNumber: card.residenceCardNumber || prev.residenceCardNumber,
        visaExpiry: card.visaExpiry || prev.visaExpiry,
        visaStatus: card.visaStatus || prev.visaStatus || '特定技能1号',
        address: card.address || prev.address,
        companyName: prev.companyName || card.previousCompany || '',
        industry: matchedIndustry || prev.industry,
        jobCategory: resolvedJobCategory || prev.jobCategory,
        hasFrontCardImage: storedFront,
        hasBackCardImage: storedBack,
      }));
      if (normNat && !isPresetNat && normNat !== 'その他') {
        setCustomNationalityInput(normNat);
      }

      const parts = [
        card.fullName,
        card.residenceCardNumber ? `#${card.residenceCardNumber}` : '',
        card.visaExpiry ? `期限:${card.visaExpiry}` : '',
      ].filter(Boolean);
      onNotify(
        isJp
          ? `🪪 在留カードOCR完了（画像圧縮保存済）: ${parts.join(' / ') || '反映完了'}`
          : `🪪 Đã đọc xong Thẻ ngoại kiều & lưu ảnh nén <150KB: ${parts.join(' / ') || 'Hoàn tất'}`,
        'success'
      );
    } catch (err) {
      onNotify(formatFriendlyAiError(err, lang), 'error');
    } finally {
      setIsReadingOcr(false);
    }
  };

  const handleSubmitForm = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!formState.fullName.trim() || !formState.companyName.trim()) {
      onNotify(
        isJp
          ? '氏名と受入企業名を入力してください。'
          : 'Vui lòng nhập đầy đủ Họ tên và Tên công ty tiếp nhận.',
        'error'
      );
      return;
    }

    const isNew = !editingRecord;
    const resolvedNat =
      formState.nationality === 'その他' && customNationalityInput.trim()
        ? customNationalityInput.trim()
        : normalizeResignationNationality(formState.nationality);
    const id = editingRecord?.id || draftRecordId || `cc_${Date.now()}`;

    const rawSaved = normalizeAndAutoComputeContractChangeDates({
      id,
      ...formState,
      nationality: resolvedNat,
      fullName: formState.fullName.trim(),
      companyName: formState.companyName.trim(),
      updatedAt: new Date().toISOString(),
    });
    const saved = applyManualProtectionOnContractChangeSave(editingRecord, rawSaved);
    setIsModalOpen(false);
    await onSaveRecord(saved, isNew);
  };

  const handleSelectSameCompanyBatch = (targetCompanyName: string) => {
    const targetNorm = normalizeCompanyMatchKey(targetCompanyName);
    const matchedIds = records
      .filter((r) => {
        if (r.paperworkStatus === 'Hoàn tất') return false;
        const rNorm = normalizeCompanyMatchKey(r.companyName);
        if (
          rNorm &&
          targetNorm &&
          (rNorm === targetNorm || rNorm.includes(targetNorm) || targetNorm.includes(rNorm))
        ) {
          return true;
        }
        const m1 = findMatchingCompanyMaster(r.companyName, companyMasters);
        const m2 = findMatchingCompanyMaster(targetCompanyName, companyMasters);
        return Boolean(m1 && m2 && m1.id === m2.id);
      })
      .map((r) => r.id);

    if (matchedIds.length === 0) {
      onNotify(
        isJp ? '該当する未完了案件が見つかりませんでした。' : 'Không tìm thấy hồ sơ chưa hoàn tất cùng công ty.',
        'info'
      );
      return;
    }
    setSelectedIdsForBatch(matchedIds);
    onNotify(
      isJp
        ? `📦 同一企業（${targetCompanyName}）の ${matchedIds.length}名を一括選択しました`
        : `📦 Đã chọn gộp ${matchedIds.length} nhân sự cùng công ty (${targetCompanyName})`,
      'info'
    );
  };

  const handleOpenEigyoMessageForRecords = (targetRecs: ContractChangeRecord[]) => {
    if (targetRecs.length === 0) return;
    const primary = targetRecs[0];
    const matchedComp = findMatchingCompanyMaster(primary.companyName, companyMasters);
    const companyName = matchedComp?.companyName || primary.companyName || '受入企業';
    const peopleNames = targetRecs.map((r) => r.fullName).filter(Boolean);
    const legalDeadline =
      primary.legalDeadline || (primary.changeDate ? addDaysToYmd(primary.changeDate, 14) : '');
    const resolvedVisaExpiry =
      targetRecs.find((r) => r.visaExpiry)?.visaExpiry ||
      (() => {
        const mc = findMatchingCandidateForResignation(
          { fullName: primary.fullName } as any,
          candidates
        );
        return mc?.visaExpiry || '';
      })();
    const cachedWorkplaces = loadSavedCompanyWorkplaces(companyName);
    const defaultPreset: ContractChangeEigyoPresetId =
      targetRecs.length > 1 ? 'cc_batch' : 'cc_std';
    const msg = buildContractChangeEigyoMessage({
      companyName,
      peopleNames,
      changeDate: primary.changeDate,
      legalDeadline,
      procedureType: primary.procedureType,
      mode: defaultPreset,
      visaExpiry: resolvedVisaExpiry,
      workplaces: cachedWorkplaces,
    });

    setEigyoModal({
      recordIds: targetRecs.map((r) => r.id),
      companyName,
      peopleNames,
      changeDate: primary.changeDate,
      legalDeadline,
      procedureType: primary.procedureType,
      visaExpiry: resolvedVisaExpiry,
      workplaces: cachedWorkplaces,
      initialText: msg,
      text: msg,
      activePresetId: defaultPreset,
    });
  };

  const pasteParseResult = useMemo(
    () =>
      parseGoogleSheetsContractChangePaste(pasteRawText, {
        existingRecords: records,
        candidates,
      }),
    [pasteRawText, records, candidates]
  );

  const handleConfirmPasteImport = async () => {
    const incoming = pasteParseResult.includedRows.map((r) => r.record);
    if (incoming.length === 0) return;
    const { mergedList, addedCount, updatedCount } = mergePastedContractChangesPreservingExisting(
      records,
      incoming
    );
    if (onBulkUpdateRecords) {
      await onBulkUpdateRecords(mergedList);
    } else {
      for (const item of incoming) {
        await onSaveRecord(item, true);
      }
    }
    setIsPasteModalOpen(false);
    setPasteRawText('');
    onNotify(
      isJp
        ? `✅ 取込完了（新規: ${addedCount}件 / 重複補完: ${updatedCount}件）`
        : `✅ Đã nhập từ Google Sheets: Thêm mới ${addedCount} hồ sơ, gộp bổ sung ${updatedCount} hồ sơ`,
      'success'
    );
  };

  const handleSpreadsheetUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const { rows, sheetName } = await parseContractChangeSpreadsheetFile(file);
      if (rows.length === 0) {
        onNotify(
          isJp ? 'Excel/CSV内に有効なデータが見つかりません。' : 'Không tìm thấy dòng hợp lệ trong file.',
          'error'
        );
        return;
      }
      setImportPreviewRows(rows);
      setImportSheetName(sheetName);
      setIsImportModalOpen(true);
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi đọc file Excel/CSV', 'error');
    } finally {
      e.target.value = '';
    }
  };

  const handleConfirmExcelImport = async () => {
    if (importPreviewRows.length === 0) return;
    const clean = importPreviewRows.map(({ _rowIndex: _i, _isValid: _v, _warning: _w, ...rest }) => rest);
    const { mergedList, addedCount, updatedCount } = mergePastedContractChangesPreservingExisting(
      records,
      clean
    );
    if (onBulkUpdateRecords) {
      await onBulkUpdateRecords(mergedList);
    } else {
      for (const item of clean) await onSaveRecord(item, true);
    }
    setIsImportModalOpen(false);
    setImportPreviewRows([]);
    onNotify(
      isJp
        ? `✅ Excel取込完了（新規: ${addedCount}件 / 重複補完: ${updatedCount}件）`
        : `✅ Đã nhập Excel: Thêm mới ${addedCount}, gộp bổ sung ${updatedCount}`,
      'success'
    );
  };

  return (
    <div className="space-y-4">
      {/* Header & Top Action Toolbar */}
      <div className="flex flex-col gap-3 rounded-xl border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h2 className="text-base font-bold text-[#0F172A]">
            {isJp
              ? '契約変更・転籍管理（参考様式第3-1-1号 / 1-6別紙）'
              : 'Quản lý Chuyển đổi Hợp đồng / Nơi làm (3-1-1号 / 1-6別紙)'}
          </h2>
          <p className="text-xs text-[#64748B]">
            {isJp
              ? '社内準備期限（変更日−3日）と入管法定期限（変更日＋14日・2週間以内）を自動計算し、同一企業一括届出・在留カードOCRに対応。'
              : 'Tự động tính hạn nội bộ (Ngày thay đổi − 3 ngày) và hạn luật định Nyukan (Ngày thay đổi + 14 ngày), hỗ trợ OCR Thẻ ngoại kiều & xuất gộp cùng công ty.'}
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleSpreadsheetUpload}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A] hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-[#16A34A]" aria-hidden="true" />
            {isJp ? 'Excel / CSV一括読込' : 'Nhập Excel / CSV'}
          </button>
          <button
            type="button"
            onClick={() => {
              const fileName = exportContractChangesToExcel(filteredRecords, lang);
              onNotify(
                isJp ? `📊 「${fileName}」を出力しました` : `📊 Đã xuất file "${fileName}"`,
                'success'
              );
            }}
            className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            {isJp ? 'Excel出力' : 'Xuất Excel'}
          </button>
          <button
            type="button"
            onClick={onSyncCalendarBulk}
            disabled={isBulkCalendarSyncing}
            className="inline-flex items-center gap-1.5 rounded-lg border border-sky-200 bg-sky-50 px-3 py-1.5 text-xs font-semibold text-sky-700 hover:bg-sky-100 disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            {isBulkCalendarSyncing ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
            ) : (
              <Calendar className="h-3.5 w-3.5" aria-hidden="true" />
            )}
            {isJp ? 'Googleカレンダー一括同期' : 'Đồng bộ Lịch Google'}
          </button>
          <button
            type="button"
            onClick={() => setIsCompanyMasterOpen(true)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A] hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Building2 className="h-3.5 w-3.5 text-[#16A34A]" aria-hidden="true" />
            🏢 届出用企業マスタ管理
          </button>
          <button
            type="button"
            onClick={() =>
              setNyukanModalState({
                isOpen: true,
                mode: '3-1-1-and-1-6',
                contractChanges: [],
              })
            }
            className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileText className="h-3.5 w-3.5" aria-hidden="true" />
            📝 契約変更届 (3-1-1号) &amp; 1-6別紙作成
          </button>
          <button
            type="button"
            onClick={() => setIsPasteModalOpen(true)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-sky-300 bg-sky-50 px-3 py-1.5 text-xs font-semibold text-sky-800 hover:bg-sky-100 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <ClipboardPaste className="h-3.5 w-3.5" aria-hidden="true" />
            📋 シートから一括貼付・取込
          </button>
          <button
            type="button"
            onClick={openAddModal}
            className="inline-flex items-center gap-1.5 rounded-lg bg-[#16A34A] px-3 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden="true" />
            {isJp ? '＋ 契約変更者を追加' : '＋ Thêm hồ sơ đổi HĐ'}
          </button>
        </div>
      </div>

      {/* Same-company batch action bar */}
      {selectedIdsForBatch.length > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-emerald-300 bg-emerald-50 px-4 py-2.5 text-xs text-emerald-900 shadow-sm">
          <div className="font-semibold">
            {isJp
              ? `${selectedIdsForBatch.length}名を選択中 — 3-1-1号・1-6別紙や営業共有メッセージを一括生成できます`
              : `Đang chọn ${selectedIdsForBatch.length} người — có thể xuất hồ sơ 3-1-1 / 1-6別紙 hoặc tạo tin báo Eigyo gộp`}
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setSelectedIdsForBatch([])}
              className="rounded border border-emerald-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-50 cursor-pointer"
            >
              {isJp ? '選択解除' : 'Bỏ chọn'}
            </button>
            <button
              type="button"
              onClick={() => {
                const chosen = records.filter((r) => selectedIdsForBatch.includes(r.id));
                handleOpenEigyoMessageForRecords(chosen);
              }}
              className="inline-flex items-center gap-1 rounded-lg border border-sky-300 bg-white px-3 py-1.5 text-[11px] font-semibold text-sky-800 hover:bg-sky-50 cursor-pointer"
            >
              <Copy className="h-3.5 w-3.5" aria-hidden="true" />
              📋 {selectedIdsForBatch.length}名分の営業共有文を作成
            </button>
            <button
              type="button"
              onClick={() => {
                const chosen = records.filter((r) => selectedIdsForBatch.includes(r.id));
                setNyukanModalState({
                  isOpen: true,
                  mode: '3-1-1-and-1-6',
                  contractChanges: chosen,
                });
              }}
              className="inline-flex items-center gap-1 rounded-lg bg-[#16A34A] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#15803D] cursor-pointer"
            >
              <FileText className="h-3.5 w-3.5" aria-hidden="true" />
              📄 {selectedIdsForBatch.length}名の3-1-1号・1-6別紙を作成
            </button>
          </div>
        </div>
      )}

      {/* Urgent alert banner */}
      {stats.overdueOrUrgent > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-rose-200 bg-rose-50 px-4 py-2.5 text-xs text-rose-800 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="flex items-center gap-2 font-semibold">
            <AlertTriangle className="h-4 w-4 shrink-0 text-rose-600" aria-hidden="true" />
            <span>
              {isJp
                ? `契約変更アラート：変更届の提出期限まで3日以内または超過の案件が ${stats.overdueOrUrgent} 件あります（本日のタスク最上部に固定表示中）`
                : `Cảnh báo: Có ${stats.overdueOrUrgent} hồ sơ đổi hợp đồng sắp đến hạn (≤ 3 ngày) hoặc quá hạn — đã ghim lên đầu Việc cần làm hôm nay!`}
            </span>
          </div>
          <span className="rounded border border-rose-200 bg-white px-2 py-0.5 font-mono text-[10px] font-bold text-rose-700">
            準備=変更日-3日 / 法定=変更日+14日
          </span>
        </div>
      )}

      {/* KPI Strip */}
      <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-5">
        <button
          type="button"
          onClick={() => {
            setUnconfirmedOnly(false);
            setStatusFilter('all');
          }}
          className="rounded-lg border border-[#E2E8F0] bg-white px-3.5 py-2.5 text-left shadow-[0_1px_3px_rgba(0,0,0,0.05)] hover:border-[#CBD5E1] cursor-pointer"
        >
          <div className="text-[11px] font-medium text-[#64748B]">
            {isJp ? '登録総数' : 'Tổng hồ sơ'}
          </div>
          <div className="mt-0.5 text-lg font-bold text-[#0F172A] tabular-nums">{stats.total}</div>
        </button>
        <div className="rounded-lg border border-rose-200 bg-rose-50/70 px-3.5 py-2.5 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="text-[11px] font-semibold text-rose-700">
            {isJp ? '至急（3日以内・超過）' : 'Gấp ≤ 3 ngày / Quá hạn'}
          </div>
          <div className="mt-0.5 text-lg font-bold text-rose-700 tabular-nums">
            {stats.overdueOrUrgent}
          </div>
        </div>
        <div className="rounded-lg border border-amber-200 bg-amber-50/70 px-3.5 py-2.5 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="text-[11px] font-semibold text-amber-800">
            {isJp ? '期限間近（7日以内）' : 'Sắp đến hạn (≤ 7 ngày)'}
          </div>
          <div className="mt-0.5 text-lg font-bold text-amber-700 tabular-nums">{stats.warn7}</div>
        </div>
        <button
          type="button"
          onClick={() => setUnconfirmedOnly((v) => !v)}
          className={`rounded-lg border px-3.5 py-2.5 text-left shadow-[0_1px_3px_rgba(0,0,0,0.05)] transition cursor-pointer ${
            unconfirmedOnly
              ? 'border-orange-500 bg-orange-100 ring-1 ring-orange-400'
              : 'border-orange-200 bg-orange-50/70 hover:bg-orange-100/70'
          }`}
        >
          <div className="text-[11px] font-semibold text-orange-800">
            {isJp ? '⚠️ 変更日未確定・要確認' : '⚠️ Chưa chốt ngày đổi'}
          </div>
          <div className="mt-0.5 text-lg font-bold text-orange-700 tabular-nums">
            {stats.unconfirmedCount}
          </div>
        </button>
        <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 px-3.5 py-2.5 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="text-[11px] font-semibold text-emerald-700">
            {isJp ? '✅ 手続完了' : '✅ Đã hoàn tất'}
          </div>
          <div className="mt-0.5 text-lg font-bold text-emerald-700 tabular-nums">{stats.done}</div>
        </div>
      </div>

      {/* Filters & Procedure Classification */}
      <div className="space-y-2.5 rounded-xl border border-[#E2E8F0] bg-white p-3 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
        <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
          <span className="font-semibold text-[#64748B]">
            {isJp ? '手続内容で絞り込み:' : 'Phân loại thủ tục:'}
          </span>
          {[
            { key: 'all' as const, label: isJp ? 'すべて' : 'Tất cả', count: stats.total },
            {
              key: 'contract_change' as const,
              label: '契約変更（就業場所・労働条件）',
              count: stats.byChange,
            },
            {
              key: 'contract_termination' as const,
              label: '契約終了（3-1-1号）',
              count: stats.byTermination,
            },
            {
              key: 'contract_new' as const,
              label: '新規契約締結（3-1-1号）',
              count: stats.byNew,
            },
          ].map((tab) => (
            <button
              key={tab.key}
              type="button"
              onClick={() => setProcedureFilter(tab.key)}
              className={`rounded-md border px-2.5 py-1 font-semibold transition cursor-pointer ${
                procedureFilter === tab.key
                  ? 'border-[#16A34A] bg-emerald-50 text-[#16A34A]'
                  : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-slate-100'
              }`}
            >
              {tab.label} ({tab.count})
            </button>
          ))}
        </div>

        <div className="flex flex-col gap-2 sm:flex-row sm:items-center">
          <div className="relative flex-1">
            <Search
              className="pointer-events-none absolute left-2.5 top-2.5 h-3.5 w-3.5 text-[#64748B]"
              aria-hidden="true"
            />
            <input
              type="text"
              value={searchInput}
              onChange={(e) => setSearchInput(e.target.value)}
              placeholder={
                isJp
                  ? '氏名・受入企業・在留カード番号・変更内容・メモで検索...'
                  : 'Tìm theo Họ tên, Công ty, Số thẻ ngoại kiều, Nội dung đổi HĐ...'
              }
              className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] py-1.5 pl-8 pr-3 text-xs text-[#0F172A] placeholder:text-[#64748B] focus:border-[#16A34A] focus:bg-white focus:outline-none"
            />
          </div>
          <select
            value={nationalityFilter}
            onChange={(e) => setNationalityFilter(e.target.value)}
            className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
          >
            <option value="all">{isJp ? 'すべての国籍' : 'Tất cả quốc tịch'}</option>
            {RESIGNATION_NATIONALITIES.map((nat) => (
              <option key={nat} value={nat}>
                {nat}
              </option>
            ))}
          </select>
          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
            className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
          >
            <option value="all">
              {isJp ? `すべての進捗 (${records.length})` : `Tất cả trạng thái (${records.length})`}
            </option>
            <option value="incomplete_all">
              {isJp ? `未完了すべて (${stats.incompleteAll})` : `Chưa hoàn tất (${stats.incompleteAll})`}
            </option>
            {RESIGNATION_STATUSES.map((st) => (
              <option key={st} value={st}>
                {getResignationStatusLabel(st, lang)}
              </option>
            ))}
          </select>
        </div>
      </div>

      {/* Records List */}
      {filteredRecords.length === 0 ? (
        <div className="rounded-xl border border-dashed border-[#CBD5E1] bg-white p-8 text-center text-xs text-[#64748B] shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          {isJp
            ? '契約変更・転籍案件はまだありません。「＋ 契約変更者を追加」、または「退職者管理」のカード上の「🔄 契約変更管理へ移動」から追加できます。'
            : 'Chưa có hồ sơ chuyển đổi hợp đồng nào. Nhấn "＋ Thêm hồ sơ đổi HĐ" hoặc chuyển trực tiếp từ thẻ Quản lý nghỉ việc.'}
        </div>
      ) : (
        <div className="space-y-3">
          {displayedRecords.map((rec) => {
            const deadlineInfo = assessContractChangeDeadline(
              rec.paperworkDeadline,
              rec.legalDeadline,
              rec.paperworkStatus,
              lang
            );
            const isUnconfirmed = hasUnconfirmedContractChangeDate(rec);
            const isSyncing = Boolean(syncingCalendarIds[rec.id]);
            const hasCalendarLink = Boolean(rec.googleCalendarEventId);
            const matchedCandidate = findMatchingCandidateForResignation(
              { fullName: rec.fullName } as never,
              candidates
            );
            const matchedCompany = findMatchingCompanyMaster(rec.companyName, companyMasters);
            const visaAlert = assessVisaExpiryForResignation(rec.visaExpiry, lang);
            const isSelected = selectedIdsForBatch.includes(rec.id);

            const urgencyClass =
              deadlineInfo.urgency === 'overdue' || deadlineInfo.urgency === 'urgent3'
                ? 'border-rose-200 bg-rose-50 text-rose-700'
                : deadlineInfo.urgency === 'warn7'
                ? 'border-amber-300 bg-amber-50 text-amber-800'
                : deadlineInfo.urgency === 'done'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                : 'border-[#E2E8F0] bg-slate-100 text-[#475569]';

            const procBadgeClass =
              rec.procedureType === 'contract_termination'
                ? 'border-rose-200 bg-rose-50 text-rose-800'
                : rec.procedureType === 'contract_new'
                ? 'border-sky-200 bg-sky-50 text-sky-800'
                : 'border-indigo-200 bg-indigo-50 text-indigo-800';

            return (
              <div
                key={rec.id}
                className={`rounded-xl border bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] transition ${
                  isSelected
                    ? 'border-emerald-400 ring-1 ring-emerald-300'
                    : 'border-[#E2E8F0] hover:border-[#CBD5E1]'
                }`}
              >
                <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between">
                  <div className="space-y-2 flex-1 min-w-0">
                    <div className="flex flex-wrap items-center gap-2">
                      <input
                        type="checkbox"
                        checked={isSelected}
                        aria-label={`Select ${rec.fullName}`}
                        onChange={(e) =>
                          setSelectedIdsForBatch((prev) =>
                            e.target.checked
                              ? Array.from(new Set([...prev, rec.id]))
                              : prev.filter((id) => id !== rec.id)
                          )
                        }
                        className="h-3.5 w-3.5 accent-[#16A34A] cursor-pointer"
                      />
                      <span className={`rounded border px-2 py-0.5 text-[10px] font-bold ${procBadgeClass}`}>
                        {getContractChangeProcedureShortLabel(rec.procedureType, lang)}
                      </span>
                      <h3 className="text-sm font-bold text-[#0F172A]">{rec.fullName}</h3>
                      {matchedCandidate && onOpenCandidateProfile && (
                        <button
                          type="button"
                          onClick={() => onOpenCandidateProfile(matchedCandidate)}
                          className="inline-flex items-center gap-1 rounded border border-emerald-300 bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-800 hover:bg-emerald-100 cursor-pointer"
                        >
                          ✅ CRM紐付済
                        </button>
                      )}
                      {rec.nationality && rec.nationality !== '国籍不明' && (
                        <span className="rounded border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-0.5 text-[11px] font-semibold text-[#0F172A]">
                          {rec.nationality}
                        </span>
                      )}
                      {rec.residenceCardNumber && (
                        <span className="rounded border border-slate-300 bg-slate-50 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#0F172A]">
                          🪪 {rec.residenceCardNumber}
                        </span>
                      )}
                      {(rec.hasFrontCardImage || rec.hasBackCardImage) && (
                        <button
                          type="button"
                          onClick={() => void openEditModal(rec)}
                          className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-700 hover:bg-sky-100 cursor-pointer"
                        >
                          🖼️ カード画像保存済
                        </button>
                      )}
                      {visaAlert.label && (
                        <span
                          className={`rounded border px-1.5 py-0.5 font-mono text-[10px] font-semibold ${
                            visaAlert.status === 'expired' || visaAlert.status === 'critical'
                              ? 'border-rose-300 bg-rose-50 text-rose-700'
                              : visaAlert.status === 'warning'
                              ? 'border-amber-300 bg-amber-50 text-amber-800'
                              : 'border-slate-200 bg-slate-50 text-slate-700'
                          }`}
                        >
                          {visaAlert.label}
                        </span>
                      )}
                      {rec.gasProtected && (
                        <span className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700">
                          <Lock className="h-2.5 w-2.5" aria-hidden="true" />
                          GAS保護中
                        </span>
                      )}
                      <span
                        className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-semibold ${urgencyClass}`}
                      >
                        {(deadlineInfo.urgency === 'overdue' ||
                          deadlineInfo.urgency === 'urgent3' ||
                          deadlineInfo.urgency === 'warn7') && (
                          <AlertTriangle className="h-3 w-3" aria-hidden="true" />
                        )}
                        {deadlineInfo.urgency === 'done' && (
                          <CheckCircle2 className="h-3 w-3" aria-hidden="true" />
                        )}
                        {deadlineInfo.label}
                      </span>
                      {isUnconfirmed && (
                        <span className="inline-flex items-center gap-1 rounded border border-orange-300 bg-orange-50 px-2 py-0.5 text-[10px] font-semibold text-orange-800">
                          ⚠️ 変更日未確定・要確認
                        </span>
                      )}
                    </div>

                    <div className="grid grid-cols-1 gap-x-4 gap-y-1 text-xs text-[#475569] sm:grid-cols-2">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="text-[#64748B]">
                          {isJp ? '受入企業:' : 'Công ty tiếp nhận:'}{' '}
                        </span>
                        <span className="font-semibold text-[#0F172A]">{rec.companyName}</span>
                        {matchedCompany && (
                          <span className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700">
                            🏢 {matchedCompany.companyName}
                          </span>
                        )}
                        <button
                          type="button"
                          onClick={() => handleSelectSameCompanyBatch(rec.companyName)}
                          className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-700 hover:bg-sky-100 cursor-pointer"
                        >
                          <Layers className="h-2.5 w-2.5" aria-hidden="true" />
                          📦 同一企業を一括選択
                        </button>
                      </div>
                      <div>
                        <span className="text-[#64748B]">
                          {isJp ? '手続種別:' : 'Thủ tục:'}{' '}
                        </span>
                        <span className="font-medium text-[#0F172A]">
                          {getContractChangeProcedureLabel(rec.procedureType, lang)}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">
                          {isJp ? '変更年月日:' : 'Ngày thay đổi / HĐ:'}{' '}
                        </span>
                        <span className="font-semibold text-[#0F172A] tabular-nums">
                          {rec.changeDate || rec.changeDateRaw || (isJp ? '未設定' : 'Chưa đặt')}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">
                          {isJp ? '社内準備期限 (-3日):' : 'Hạn chuẩn bị (-3 ngày):'}{' '}
                        </span>
                        <span className="font-semibold text-amber-700 tabular-nums">
                          {rec.paperworkDeadline || (isJp ? '未設定' : 'Chưa đặt')}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">
                          {isJp ? '入管法定期限 (+14日):' : 'Hạn luật định (+14 ngày):'}{' '}
                        </span>
                        <span className="font-semibold text-rose-700 tabular-nums">
                          {rec.legalDeadline ||
                            (rec.changeDate ? addDaysToYmd(rec.changeDate, 14) : isJp ? '未設定' : 'Chưa đặt')}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">
                          {isJp ? '分野 / 業務区分:' : 'Ngành / Nghiệp vụ:'}{' '}
                        </span>
                        <span className="text-[#0F172A]">
                          {[
                            rec.industry,
                            rec.jobCategory || mapIndustryToDefaultJobCategory(rec.industry || ''),
                          ]
                            .filter(Boolean)
                            .join(' · ') || '-'}
                        </span>
                      </div>
                      {rec.address && (
                        <div className="sm:col-span-2">
                          <span className="text-[#64748B]">
                            {isJp ? '住居地:' : 'Địa chỉ:'}{' '}
                          </span>
                          <span className="text-[#0F172A]">{rec.address}</span>
                        </div>
                      )}
                    </div>

                    {rec.changeDetails && (
                      <div className="rounded-lg border border-indigo-100 bg-indigo-50/40 p-2 text-xs text-[#1E293B]">
                        <span className="font-semibold text-indigo-800">
                          {isJp ? '変更内容: ' : 'Nội dung thay đổi: '}
                        </span>
                        <span>{rec.changeDetails}</span>
                      </div>
                    )}

                    {rec.handoverNotes && (
                      <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-2 text-xs text-[#334155]">
                        <span className="font-semibold text-[#64748B]">
                          {isJp ? 'メモ: ' : 'Ghi chú: '}
                        </span>
                        <span className="whitespace-pre-wrap">{rec.handoverNotes}</span>
                      </div>
                    )}
                  </div>

                  {/* Right Actions */}
                  <div className="flex shrink-0 flex-col items-stretch gap-2 sm:w-56">
                    <select
                      value={rec.paperworkStatus}
                      onChange={(e) => onStatusChange(rec, e.target.value)}
                      className="rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-semibold text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                    >
                      {RESIGNATION_STATUSES.map((st) => (
                        <option key={st} value={st}>
                          {isJp ? '進捗:' : 'Trạng thái:'} {getResignationStatusLabel(st, lang)}
                        </option>
                      ))}
                    </select>

                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => onSyncCalendarSingle(rec)}
                        disabled={isSyncing || rec.paperworkStatus === 'Hoàn tất'}
                        className={`flex flex-1 items-center justify-center gap-1 rounded-lg border px-2 py-1.5 text-[11px] font-semibold transition disabled:opacity-45 cursor-pointer ${
                          hasCalendarLink
                            ? 'border-emerald-200 bg-emerald-50 text-emerald-700 hover:bg-emerald-100'
                            : 'border-sky-200 bg-sky-50 text-sky-700 hover:bg-sky-100'
                        }`}
                      >
                        {isSyncing ? (
                          <Loader2 className="h-3 w-3 animate-spin" aria-hidden="true" />
                        ) : hasCalendarLink ? (
                          <CalendarCheck className="h-3 w-3" aria-hidden="true" />
                        ) : (
                          <Calendar className="h-3 w-3" aria-hidden="true" />
                        )}
                        {hasCalendarLink
                          ? isJp
                            ? 'カレンダー更新'
                            : 'Cập nhật Lịch GG'
                          : isJp
                          ? 'Googleカレンダー同期'
                          : 'Đồng bộ Lịch Google'}
                      </button>

                      {isValidGoogleCalendarUrl(rec.googleCalendarEventLink) && (
                        <a
                          href={rec.googleCalendarEventLink}
                          target="_blank"
                          rel="noopener noreferrer"
                          className="inline-flex items-center justify-center rounded-lg border border-[#CBD5E1] bg-white p-1.5 text-[#475569] hover:bg-slate-50 hover:text-[#0F172A]"
                        >
                          <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                        </a>
                      )}
                    </div>

                    <button
                      type="button"
                      onClick={() =>
                        setNyukanModalState({
                          isOpen: true,
                          mode: '3-1-1-and-1-6',
                          contractChanges: [rec],
                        })
                      }
                      className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-2.5 py-1.5 text-[11px] font-semibold text-indigo-800 hover:bg-indigo-100 cursor-pointer"
                    >
                      <FileText className="h-3 w-3" aria-hidden="true" />
                      📄 3-1-1号・1-6別紙作成
                    </button>

                    <button
                      type="button"
                      onClick={() => handleOpenEigyoMessageForRecords([rec])}
                      className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#334155] hover:bg-slate-50 cursor-pointer"
                    >
                      <Copy className="h-3 w-3" aria-hidden="true" />
                      📋 営業共有文作成
                    </button>

                    <div className="flex items-center justify-end gap-1.5 pt-1">
                      <button
                        type="button"
                        onClick={() => void openEditModal(rec)}
                        className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#334155] hover:bg-slate-50 cursor-pointer"
                      >
                        <Edit3 className="h-3 w-3" aria-hidden="true" />
                        {isJp ? '編集' : 'Sửa'}
                      </button>
                      <button
                        type="button"
                        onClick={async () => {
                          await deleteResidenceCardMedia(rec.id);
                          await onDeleteRecord(rec);
                        }}
                        className="inline-flex items-center gap-1 rounded border border-rose-200 bg-rose-50 px-2 py-1 text-[11px] font-semibold text-rose-700 hover:bg-rose-100 cursor-pointer"
                      >
                        <Trash2 className="h-3 w-3" aria-hidden="true" />
                        {isJp ? '削除' : 'Xóa'}
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            );
          })}

          {filteredRecords.length > displayedRecords.length && (
            <div className="flex justify-center pt-1">
              <button
                type="button"
                onClick={() => setVisibleLimit((prev) => prev + PAGE_SIZE)}
                className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
              >
                <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
                {isJp
                  ? `もっと見る (+${Math.min(PAGE_SIZE, filteredRecords.length - displayedRecords.length)}件 / 残り${filteredRecords.length - displayedRecords.length}件)`
                  : `Xem thêm (+${Math.min(PAGE_SIZE, filteredRecords.length - displayedRecords.length)} / còn ${filteredRecords.length - displayedRecords.length})`}
              </button>
            </div>
          )}
        </div>
      )}

      {/* Add / Edit Modal with Residence Card OCR (<150KB IDB storage) */}
      {isModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
          <div className="max-h-[92vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-4 flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <h3 className="text-sm font-bold text-[#0F172A]">
                {editingRecord
                  ? isJp
                    ? '契約変更・転籍情報の編集'
                    : 'Cập nhật hồ sơ Chuyển đổi Hợp đồng'
                  : isJp
                  ? '新規 契約変更・転籍者の登録'
                  : 'Thêm hồ sơ Chuyển đổi Hợp đồng / Nơi làm'}
              </h3>
              <button
                type="button"
                onClick={() => setIsModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>

            <form onSubmit={handleSubmitForm} className="space-y-3 text-xs">
              {/* Candidate Quick-Pick */}
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-2.5">
                <label className="mb-1 block font-semibold text-[#475569]">
                  {isJp
                    ? '👤 既存の求職者一覧から基本情報を引用（任意）'
                    : '👤 Lấy nhanh thông tin từ Danh sách Ứng viên (tùy chọn)'}
                </label>
                <select
                  value={selectedCandidatePick}
                  onChange={(e) => handleCandidatePickChange(e.target.value)}
                  className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs text-[#0F172A]"
                >
                  <option value="">
                    {isJp ? '-- 求職者から選択（手入力も可） --' : '-- Chọn từ danh sách ứng viên --'}
                  </option>
                  {candidates.map((cand) => (
                    <option key={cand.id} value={cand.id}>
                      {cand.name} ({cand.nationality || '?'} / {cand.desiredIndustry || '-'})
                    </option>
                  ))}
                </select>
              </div>

              {/* Residence Card OCR Upload + Compressed IDB Preview */}
              <div className="rounded-lg border border-dashed border-sky-300 bg-sky-50/60 p-3 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <CreditCard className="h-4 w-4 text-sky-700 shrink-0" aria-hidden="true" />
                    <div>
                      <div className="font-bold text-[#0F172A]">
                        🪪 在留カードOCR読取（表面・裏面 / PDF・画像圧縮保存）
                      </div>
                      <div className="text-[10px] text-[#64748B]">
                        {isJp
                          ? 'アップロード画像は150KB以下に自動圧縮しIndexedDBへ保存。氏名・生年月日・性別・住居地・カード番号・在留期限を自動抽出します。'
                          : 'Ảnh thẻ tự động nén <150KB lưu vào IndexedDB & AI trích xuất tự động Họ tên, Ngày sinh, Giới tính, Địa chỉ, Số thẻ, Hạn visa.'}
                      </div>
                    </div>
                  </div>
                  <input
                    ref={ocrMultiInputRef}
                    type="file"
                    multiple
                    accept="image/*,.pdf"
                    onChange={(e) => {
                      const files = Array.from(e.target.files || []);
                      if (files.length > 0) void handleOcrAndStoreCardImages(files, 'auto');
                      e.target.value = '';
                    }}
                    className="hidden"
                  />
                  <button
                    type="button"
                    disabled={isReadingOcr}
                    onClick={() => ocrMultiInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-sky-600 px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-sky-700 disabled:opacity-50 cursor-pointer"
                  >
                    {isReadingOcr ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                    ) : (
                      <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                    )}
                    在留カード読取（表・裏一括）
                  </button>
                </div>

                <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                  {/* Front Image */}
                  <div className="rounded-lg border border-sky-200 bg-white p-2 flex items-center justify-between gap-2">
                    <input
                      ref={frontCardInputRef}
                      type="file"
                      accept="image/*,.pdf"
                      onChange={(e) => {
                        const files = Array.from(e.target.files || []);
                        if (files.length > 0) void handleOcrAndStoreCardImages(files, 'front');
                        e.target.value = '';
                      }}
                      className="hidden"
                    />
                    <div className="flex items-center gap-2 min-w-0">
                      {frontCardPreview ? (
                        <img
                          src={frontCardPreview}
                          alt="Front Residence Card"
                          className="h-10 w-16 rounded border object-cover shrink-0"
                        />
                      ) : (
                        <div className="flex h-10 w-16 items-center justify-center rounded border bg-slate-50 text-[10px] text-[#64748B] shrink-0">
                          表面
                        </div>
                      )}
                      <div className="truncate text-[11px] font-medium text-[#334155]">
                        {frontCardPreview ? '表面 保存済' : '表面（写真・番号）'}
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={isReadingOcr}
                      onClick={() => frontCardInputRef.current?.click()}
                      className="rounded border border-sky-300 bg-sky-50 px-2 py-1 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 shrink-0 cursor-pointer"
                    >
                      読取
                    </button>
                  </div>

                  {/* Back Image */}
                  <div className="rounded-lg border border-sky-200 bg-white p-2 flex items-center justify-between gap-2">
                    <input
                      ref={backCardInputRef}
                      type="file"
                      accept="image/*,.pdf"
                      onChange={(e) => {
                        const files = Array.from(e.target.files || []);
                        if (files.length > 0) void handleOcrAndStoreCardImages(files, 'back');
                        e.target.value = '';
                      }}
                      className="hidden"
                    />
                    <div className="flex items-center gap-2 min-w-0">
                      {backCardPreview ? (
                        <img
                          src={backCardPreview}
                          alt="Back Residence Card"
                          className="h-10 w-16 rounded border object-cover shrink-0"
                        />
                      ) : (
                        <div className="flex h-10 w-16 items-center justify-center rounded border bg-slate-50 text-[10px] text-[#64748B] shrink-0">
                          裏面
                        </div>
                      )}
                      <div className="truncate text-[11px] font-medium text-[#334155]">
                        {backCardPreview ? '裏面 保存済' : '裏面（住居地変更）'}
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={isReadingOcr}
                      onClick={() => backCardInputRef.current?.click()}
                      className="rounded border border-sky-300 bg-sky-50 px-2 py-1 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 shrink-0 cursor-pointer"
                    >
                      読取
                    </button>
                  </div>
                </div>
              </div>

              {/* Form Fields */}
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    氏名（ローマ字） *
                  </label>
                  <input
                    required
                    type="text"
                    value={formState.fullName}
                    onChange={(e) => setFormState((s) => ({ ...s, fullName: e.target.value }))}
                    placeholder="NGUYEN VAN A"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">国籍・地域</label>
                  <select
                    value={normalizeResignationNationality(formState.nationality)}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, nationality: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 focus:border-[#16A34A] focus:outline-none"
                  >
                    {RESIGNATION_NATIONALITIES.map((nat) => (
                      <option key={nat} value={nat}>
                        {nat}
                      </option>
                    ))}
                  </select>
                  {formState.nationality === 'その他' && (
                    <input
                      type="text"
                      value={customNationalityInput}
                      onChange={(e) => setCustomNationalityInput(e.target.value)}
                      placeholder="インド、ブラジル..."
                      className="mt-1.5 w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-1.5"
                    />
                  )}
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">性別</label>
                  <select
                    value={formState.gender || '男'}
                    onChange={(e) => setFormState((s) => ({ ...s, gender: e.target.value }))}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2"
                  >
                    <option value="男">男</option>
                    <option value="女">女</option>
                  </select>
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">生年月日</label>
                  <input
                    type="date"
                    value={formState.birthDate || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, birthDate: e.target.value }))}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    在留カード番号（12桁）
                  </label>
                  <input
                    type="text"
                    maxLength={12}
                    value={formState.residenceCardNumber || ''}
                    onChange={(e) =>
                      setFormState((s) => ({
                        ...s,
                        residenceCardNumber: e.target.value
                          .replace(/[^A-Za-z0-9]/g, '')
                          .toUpperCase()
                          .slice(0, 12),
                      }))
                    }
                    placeholder="LJ13063303MA"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono uppercase"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">在留期限</label>
                  <input
                    type="date"
                    value={formState.visaExpiry || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, visaExpiry: e.target.value }))}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono"
                  />
                </div>
                <div className="sm:col-span-2">
                  <label className="mb-1 block font-semibold text-[#475569]">
                    在留資格（対象ビザ）
                  </label>
                  <select
                    value={formState.visaStatus || '特定技能1号'}
                    onChange={(e) => setFormState((s) => ({ ...s, visaStatus: e.target.value }))}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2"
                  >
                    {Boolean(formState.visaStatus) &&
                      !(VISA_STATUS_OPTIONS as readonly string[]).includes(
                        formState.visaStatus || ''
                      ) && (
                        <option value={formState.visaStatus}>{formState.visaStatus}</option>
                      )}
                    {VISA_STATUS_OPTIONS.map((v) => (
                      <option key={v} value={v}>
                        {v}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="sm:col-span-2">
                  <label className="mb-1 block font-semibold text-[#475569]">
                    住居地（在留カード）
                  </label>
                  <input
                    type="text"
                    value={formState.address || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, address: e.target.value }))}
                    placeholder="東京都新宿区..."
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2"
                  />
                </div>

                {/* Company Master Link & Name */}
                <div className="sm:col-span-2">
                  <div className="mb-1 flex items-center justify-between gap-2">
                    <label className="font-semibold text-[#475569]">受入企業名 *</label>
                    <button
                      type="button"
                      onClick={() => setIsCompanyMasterOpen(true)}
                      className="text-[11px] font-semibold text-[#16A34A] hover:underline cursor-pointer"
                    >
                      🏢 届出用企業マスタ管理を開く
                    </button>
                  </div>
                  {companyMasters.length > 0 && (
                    <select
                      value={
                        findMatchingCompanyMaster(formState.companyName, companyMasters)?.id || ''
                      }
                      onChange={(e) => {
                        const comp = companyMasters.find((m) => m.id === e.target.value);
                        if (comp) {
                          setFormState((s) => ({ ...s, companyName: comp.companyName }));
                        }
                      }}
                      className="mb-1.5 w-full rounded-lg border border-emerald-200 bg-emerald-50/40 px-3 py-1.5 text-xs font-medium text-[#0F172A]"
                    >
                      <option value="">-- ③ 受入企業マスタから選択（自動補完） --</option>
                      {companyMasters.map((cm) => (
                        <option key={cm.id} value={cm.id}>
                          {cm.companyName} ({cm.corporateNumber || '法人番号未登録'})
                        </option>
                      ))}
                    </select>
                  )}
                  <input
                    required
                    type="text"
                    value={formState.companyName}
                    onChange={(e) => setFormState((s) => ({ ...s, companyName: e.target.value }))}
                    placeholder="株式会社..."
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">手続区分 *</label>
                  <select
                    value={formState.procedureType}
                    onChange={(e) =>
                      setFormState((s) => ({
                        ...s,
                        procedureType: e.target.value as ContractChangeProcedureType,
                      }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 font-semibold"
                  >
                    {CONTRACT_CHANGE_PROCEDURE_OPTIONS.map((opt) => (
                      <option key={opt.value} value={opt.value}>
                        {isJp ? opt.labelJa : opt.labelVi}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">変更年月日</label>
                  <input
                    type="date"
                    value={formState.changeDate}
                    onChange={(e) => {
                      const nextDate = e.target.value;
                      setFormState((s) => ({
                        ...s,
                        changeDate: nextDate,
                        paperworkDeadline: nextDate ? subtractDaysFromYmd(nextDate, 3) : '',
                        legalDeadline: nextDate ? addDaysToYmd(nextDate, 14) : '',
                      }));
                    }}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    社内準備期限（変更日 − 3日）
                  </label>
                  <input
                    type="date"
                    value={formState.paperworkDeadline}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, paperworkDeadline: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-rose-700">
                    入管法定期限（変更日 ＋ 14日）
                  </label>
                  <input
                    type="date"
                    value={formState.legalDeadline}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, legalDeadline: e.target.value }))
                    }
                    className="w-full rounded-lg border border-rose-200 bg-rose-50/40 px-3 py-2 font-mono"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    進捗ステータス
                  </label>
                  <select
                    value={formState.paperworkStatus}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, paperworkStatus: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2"
                  >
                    {RESIGNATION_STATUSES.map((st) => (
                      <option key={st} value={st}>
                        {getResignationStatusLabel(st, lang)}
                      </option>
                    ))}
                  </select>
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    特定産業分野 / JLPT
                  </label>
                  <div className="flex gap-2">
                    <select
                      value={formState.industry || ''}
                      onChange={(e) => {
                        const ind = e.target.value;
                        setFormState((s) => ({
                          ...s,
                          industry: ind,
                          jobCategory: s.jobCategory || mapIndustryToDefaultJobCategory(ind),
                        }));
                      }}
                      className="flex-1 rounded-lg border border-[#CBD5E1] bg-white px-2 py-2"
                    >
                      <option value="">-- 分野を選択 --</option>
                      {INDUSTRIES.map((ind) => (
                        <option key={ind} value={ind}>
                          {ind}
                        </option>
                      ))}
                    </select>
                    <select
                      value={formState.jlpt || 'N3'}
                      onChange={(e) => setFormState((s) => ({ ...s, jlpt: e.target.value }))}
                      className="w-20 rounded-lg border border-[#CBD5E1] bg-white px-2 py-2"
                    >
                      {JLPT_LEVELS.map((lv) => (
                        <option key={lv} value={lv}>
                          {lv}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">業務区分</label>
                  <input
                    type="text"
                    value={formState.jobCategory || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, jobCategory: e.target.value }))}
                    placeholder="身体介護等 / 外食業全般"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">届出方法</label>
                  <select
                    value={formState.submissionMethod || '電子申請'}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, submissionMethod: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2"
                  >
                    {NYUKAN_SUBMISSION_METHODS.map((m) => (
                      <option key={m} value={m}>
                        {m}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="sm:col-span-2">
                  <label className="mb-1 block font-semibold text-[#475569]">
                    変更内容の詳細（3-1-1号用）
                  </label>
                  <input
                    type="text"
                    value={formState.changeDetails || ''}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, changeDetails: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2"
                  />
                </div>

                <div className="sm:col-span-2">
                  <label className="mb-1 block font-semibold text-[#475569]">メモ・備考</label>
                  <textarea
                    rows={2}
                    value={formState.handoverNotes || ''}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, handoverNotes: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2"
                  />
                </div>
              </div>

              <div className="flex justify-end gap-2 border-t border-[#E2E8F0] pt-3">
                <button
                  type="button"
                  onClick={() => setIsModalOpen(false)}
                  className="rounded-lg border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
                >
                  {isJp ? 'キャンセル' : 'Hủy'}
                </button>
                <button
                  type="submit"
                  className="rounded-lg bg-[#16A34A] px-5 py-2 text-xs font-bold text-white hover:bg-[#15803D] cursor-pointer"
                >
                  {isJp ? '保存して期限同期' : 'Lưu & Đồng bộ nhắc lịch'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Paste from Google Sheets Modal */}
      {isPasteModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
          <div className="flex max-h-[88vh] w-full max-w-4xl flex-col rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <div>
                <h3 className="text-sm font-bold">📋 Googleスプレッドシートから一括貼付・取込</h3>
                <p className="text-xs text-[#64748B]">
                  氏名・受入企業名・手続区分・変更年月日・在留カード番号等を含む表をそのまま貼り付けて取込できます。
                </p>
              </div>
              <button
                type="button"
                onClick={() => setIsPasteModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
            <textarea
              rows={7}
              value={pasteRawText}
              onChange={(e) => setPasteRawText(e.target.value)}
              placeholder="Googleスプレッドシートで行範囲をコピー (Ctrl+C) してここに貼り付け (Ctrl+V) してください..."
              className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] p-3 font-mono text-xs focus:border-[#16A34A] focus:bg-white focus:outline-none"
            />
            {pasteParseResult.includedRows.length > 0 && (
              <div className="mt-3 max-h-60 overflow-auto rounded-lg border border-[#E2E8F0]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 bg-slate-50 text-[#475569]">
                    <tr>
                      <th className="border-b px-2.5 py-2">氏名</th>
                      <th className="border-b px-2.5 py-2">受入企業</th>
                      <th className="border-b px-2.5 py-2">手続区分</th>
                      <th className="border-b px-2.5 py-2">変更日</th>
                      <th className="border-b px-2.5 py-2">法定期限(+14日)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {pasteParseResult.includedRows.map((row) => (
                      <tr key={row.rowIndex}>
                        <td className="px-2.5 py-1.5 font-semibold">{row.record.fullName}</td>
                        <td className="px-2.5 py-1.5">{row.record.companyName}</td>
                        <td className="px-2.5 py-1.5">
                          {getContractChangeProcedureShortLabel(row.record.procedureType, lang)}
                        </td>
                        <td className="px-2.5 py-1.5 tabular-nums">
                          {row.record.changeDate || '未定'}
                        </td>
                        <td className="px-2.5 py-1.5 tabular-nums">
                          {row.record.legalDeadline || '-'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setIsPasteModalOpen(false)}
                className="rounded-lg border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-semibold text-[#475569] cursor-pointer"
              >
                {isJp ? '閉じる' : 'Đóng'}
              </button>
              <button
                type="button"
                disabled={pasteParseResult.includedRows.length === 0}
                onClick={() => void handleConfirmPasteImport()}
                className="rounded-lg bg-[#16A34A] px-4 py-2 text-xs font-bold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
              >
                {pasteParseResult.includedRows.length}件を一括取込
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Excel Import Preview Modal */}
      {isImportModalOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
          <div className="flex max-h-[85vh] w-full max-w-3xl flex-col rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b pb-2">
              <h3 className="text-sm font-bold">
                Excel / CSV 読込プレビュー（{importSheetName} · {importPreviewRows.length}件）
              </h3>
              <button
                type="button"
                onClick={() => setIsImportModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
            <div className="flex-1 overflow-auto rounded-lg border">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 bg-slate-50">
                  <tr>
                    <th className="border-b px-2.5 py-2">氏名</th>
                    <th className="border-b px-2.5 py-2">企業名</th>
                    <th className="border-b px-2.5 py-2">区分</th>
                    <th className="border-b px-2.5 py-2">変更日</th>
                    <th className="border-b px-2.5 py-2">期限(+14日)</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {importPreviewRows.map((row) => (
                    <tr key={row._rowIndex}>
                      <td className="px-2.5 py-1.5 font-semibold">{row.fullName}</td>
                      <td className="px-2.5 py-1.5">{row.companyName}</td>
                      <td className="px-2.5 py-1.5">
                        {getContractChangeProcedureShortLabel(row.procedureType, lang)}
                      </td>
                      <td className="px-2.5 py-1.5 tabular-nums">{row.changeDate || '-'}</td>
                      <td className="px-2.5 py-1.5 tabular-nums">{row.legalDeadline || '-'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="mt-4 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setIsImportModalOpen(false)}
                className="rounded-lg border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-semibold text-[#475569] cursor-pointer"
              >
                キャンセル
              </button>
              <button
                type="button"
                onClick={() => void handleConfirmExcelImport()}
                className="rounded-lg bg-[#16A34A] px-4 py-2 text-xs font-bold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {importPreviewRows.length}件を一括登録
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Company & Support Org Master Modal */}
      {isCompanyMasterOpen && (
        <CompanyMasterModal
          isOpen={isCompanyMasterOpen}
          onClose={() => setIsCompanyMasterOpen(false)}
          lang={lang}
          companies={companyMasters}
          supportOrgs={supportOrgs}
          onSaveCompanies={(next) => onSaveCompanyMasters?.(next)}
          onSaveSupportOrgs={(next) => onSaveSupportOrgs?.(next)}
          getIdToken={getIdToken}
          onNotify={onNotify}
        />
      )}

      {/* Nyukan 3-1-1 & 1-6 Besshi Paperwork Modal */}
      {nyukanModalState.isOpen && (
        <NyukanPaperworkModal
          isOpen={nyukanModalState.isOpen}
          onClose={() =>
            setNyukanModalState((prev) => ({ ...prev, isOpen: false }))
          }
          lang={lang}
          initialMode={nyukanModalState.mode}
          initialContractChanges={nyukanModalState.contractChanges}
          contractChanges={records}
          candidates={candidates}
          companies={companyMasters}
          supportOrgs={supportOrgs}
          onOpenCompanyMasterModal={() => setIsCompanyMasterOpen(true)}
          onMarkContractChangeComplete={onMarkContractChangeComplete}
          getIdToken={getIdToken}
          onNotify={onNotify}
        />
      )}

      {/* Eigyo Message Preview Modal */}
      {eigyoModal && (
        <EigyoMessagePreviewModal
          isOpen={Boolean(eigyoModal)}
          onClose={() => setEigyoModal(null)}
          modalTitle={`営業共有メッセージ（3-1-1 / 1-6別紙）— ${eigyoModal.peopleNames.join(', ')}`}
          modalSubtitle={`企業: ${eigyoModal.companyName} · 入管法定期限: ${
            eigyoModal.legalDeadline || '変更日から14日以内'
          }`}
          value={eigyoModal.text}
          onChange={(nextText) =>
            setEigyoModal((prev) => (prev ? { ...prev, text: nextText } : null))
          }
          initialText={eigyoModal.initialText}
          activePresetId={eigyoModal.activePresetId}
          presets={[
            { id: 'cc_std', label: '📄 標準依頼（1名・2週間期限）' },
            { id: 'cc_batch', label: '👥 複数名まとめ共有' },
            { id: 'cc_urgent', label: '⏰ 提出期限リマインド・至急' },
            { id: 'cc_internal_overdue_legal_ok', label: '⚠️ 社内期限超過・法定期限内フォロー' },
            { id: 'cc_expired_permit_collect', label: '📄 営業許可証の最新版回収依頼' },
          ]}
          onSelectPreset={(presetId) => {
            const pId = presetId as ContractChangeEigyoPresetId;
            setEigyoModal((prev) => {
              if (!prev) return null;
              const nextMsg = buildContractChangeEigyoPresetMessage(pId, {
                companyName: prev.companyName,
                peopleNames: prev.peopleNames,
                changeDate: prev.changeDate,
                legalDeadline: prev.legalDeadline,
                procedureType: prev.procedureType,
                visaExpiry: prev.visaExpiry,
                workplaces: prev.workplaces,
              });
              return { ...prev, activePresetId: pId, text: nextMsg };
            });
          }}
          onReset={() =>
            setEigyoModal((prev) =>
              prev ? { ...prev, text: prev.initialText } : null
            )
          }
          contextType="nyukan"
          metadata={{
            companyName: eigyoModal.companyName,
            candidateName: eigyoModal.peopleNames.join(', '),
            peopleCount: eigyoModal.peopleNames.length,
            dateStr: eigyoModal.changeDate,
            formTypeLabel: '参考様式第3-1-1号・第1-6号別紙',
          }}
          lang={lang}
          onNotify={onNotify}
          extraHeaderRight={
            onMarkContractChangeComplete && eigyoModal.recordIds.length > 0 ? (
              <button
                type="button"
                onClick={async () => {
                  await onMarkContractChangeComplete(eigyoModal.recordIds);
                  setEigyoModal(null);
                  onNotify(
                    isJp
                      ? '✅ ステータスを「手続完了」に更新しました'
                      : '✅ Đã chuyển trạng thái sang "Hoàn tất thủ tục"',
                    'success'
                  );
                }}
                className="inline-flex items-center gap-1 rounded-lg border border-emerald-300 bg-emerald-50 px-2.5 py-1.5 text-[11px] font-bold text-emerald-800 hover:bg-emerald-100 cursor-pointer"
              >
                ✅ 手続完了にする
              </button>
            ) : undefined
          }
        />
      )}
    </div>
  );
};
