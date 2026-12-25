import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRightLeft,
  Bell,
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
  GitMerge,
  Globe,
  Loader2,
  Lock,
  MessageSquare,
  Plus,
  Printer,
  Search,
  Sparkles,
  Trash2,
  Upload,
  UserPlus,
  X,
} from 'lucide-react';
import type {
  Candidate,
  NyukanCompanyMaster,
  RegisteredSupportOrgMaster,
  ResignationExitDocKey,
  ResignationRecord,
  ResignationTurnoverReasonCategory,
} from '../types/crm';
import {
  INDUSTRIES,
  JLPT_LEVELS,
  RESIGNATION_NATIONALITIES,
  RESIGNATION_STATUSES,
} from '../data/seedData';
import {
  applyManualProtectionOnResignationSave,
  assessPostResignationExitDocs,
  assessResignationDeadline,
  assessVisaExpiryForResignation,
  auditResignationsNationalities,
  buildEigyoResignationShareMessage,
  buildNyukanEigyoPresetMessage,
  buildResignationDateConfirmMessages,
  buildResignationReminderMessages,
  DEFAULT_NYUKAN_REASON_CODE,
  exportResignationsToExcel,
  extractResignationDateFromText,
  getResignationCompanyLabel,
  getResignationStatusLabel,
  getTurnoverReasonLabel,
  hasUnconfirmedResignationDate,
  inferTurnoverReasonCategory,
  mapIndustryToDefaultJobCategory,
  normalizeAndAutoComputeResignationDates,
  normalizeResignationNationality,
  NYUKAN_REASON_OPTIONS,
  NYUKAN_SUBMISSION_METHODS,
  parseResignationSpreadsheetFile,
  requiresForm34ForReason,
  RESIGNATION_EXIT_DOC_ITEMS,
  RESIGNATION_TURNOVER_REASONS,
  subtractDaysFromYmd,
  suggestNationalityFromName,
  type NyukanEigyoPresetId,
  type ResignationImportPreviewRow,
  type ResignationNationalityAuditItem,
} from '../utils/resignationHelpers';
import {
  findDuplicateResignationGroups,
  findMatchingCandidateForResignation,
  findMatchingCompanyMaster,
  mergeDuplicateResignationsList,
  mergePastedResignationsPreservingExisting,
  parseGoogleSheetsResignationPaste,
  type DuplicateResignationGroup,
} from '../utils/nyukanHelpers';
import { CompanyMasterModal } from './CompanyMasterModal';
import { NyukanPaperworkModal, type NyukanModalMode } from './NyukanPaperworkModal';
import { EigyoMessagePreviewModal } from './EigyoMessageComposer';
import {
  copyTextSafely,
  extractResidenceCardAndDesignationViaServer,
  formatFriendlyAiError,
  matchesNormalizedPhoneOrQuery,
} from '../utils/crmHelpers';
import { isValidGoogleCalendarUrl } from '../utils/calendarHelpers';
import { calculateTenureMonthsBetweenYmd } from '../utils/weeklyFollowupHelpers';
import { getResignationDisplayName, type UiLang } from '../i18n/crmTranslations';
import type { NyukanTemplateMeta } from '../types/crm';
import {
  buildOnlineBulkExportFileName,
  evaluateResignationsForOnlineBulkExport,
  exportOnlineBulkFilingByCompany,
  exportOnlineBulkFilingExcel,
  getSavedOnlineBulkTemplateBuffer,
  getSavedOnlineBulkTemplateMeta,
  groupOnlineBulkItemsByCompany,
  inspectOnlineBulkTemplateBuffer,
  parseOnlineBulkRowTblData,
  removeSavedOnlineBulkTemplate,
  validateAndSaveOnlineBulkTemplate,
  type OnlineBulkTemplateInfo,
} from '../utils/onlineBulkFilingExport';

interface ResignationTabProps {
  lang?: UiLang;
  records: ResignationRecord[];
  candidates?: Candidate[];
  companyMasters?: NyukanCompanyMaster[];
  supportOrgs?: RegisteredSupportOrgMaster[];
  onSaveCompanyMasters?: (next: NyukanCompanyMaster[]) => void;
  onSaveSupportOrgs?: (next: RegisteredSupportOrgMaster[]) => void;
  onOpenCandidateProfile?: (candidate: Candidate) => void;
  onCreateRirekishoFromResignation?: (record: ResignationRecord) => void;
  getIdToken?: () => Promise<string | null>;
  onSaveRecord: (record: ResignationRecord, isNew: boolean) => Promise<void> | void;
  onBulkUpdateRecords?: (updated: ResignationRecord[]) => Promise<void> | void;
  onMarkResignationComplete?: (resignationIds: string[]) => Promise<void> | void;
  onDeleteRecord: (record: ResignationRecord) => Promise<void> | void;
  onStatusChange: (record: ResignationRecord, nextStatus: string) => Promise<void> | void;
  onBulkImport: (rows: ResignationRecord[]) => Promise<void> | void;
  onSyncCalendarSingle: (record: ResignationRecord) => Promise<void> | void;
  onSyncCalendarBulk: () => Promise<void> | void;
  onConvertToCandidate: (record: ResignationRecord) => void;
  onTransferToContractChange?: (record: ResignationRecord) => void;
  syncingCalendarIds: Record<string, boolean>;
  isBulkCalendarSyncing: boolean;
  onNotify: (msg: string, type?: 'success' | 'error' | 'info') => void;
  hasGasUrl?: boolean;
  notificationPermission?: NotificationPermission | 'unsupported';
  onRequestBrowserNotifications?: () => void;
}

const EMPTY_FORM: Omit<ResignationRecord, 'id'> = {
  fullName: '',
  nationality: '国籍不明',
  previousCompany: '',
  lastWorkDate: '',
  paidLeaveDays: 0,
  resignationDate: '',
  dormitoryMoveOutDate: '',
  paperworkDeadline: '',
  paperworkStatus: 'Chưa làm',
  turnoverReasonCategory: 'salary_shift',
  handoverNotes: '',
  newJobNeed: '',
  phone: '',
  fbName: '',
  industry: '',
  jlpt: 'N3',
  birthDate: '',
  gender: '男',
  residenceCardNumber: '',
  visaExpiry: '',
  address: '',
  jobCategory: '',
  supportEndDate: '',
  submissionMethod: '電子申請',
  resignationReasonCode: DEFAULT_NYUKAN_REASON_CODE,
};

const RESIG_COPY = {
  vi: {
    title: 'Quản lý Người nghỉ việc & Thủ tục Giấy tờ',
    subtitleGas:
      'Tự động tính hạn giấy tờ = Ngày nghỉ việc - 3 ngày, cảnh báo nội bộ khi ≤ 3 ngày & đồng bộ Google Calendar (ưu tiên GAS CalendarApp).',
    subtitleLink:
      'Tự động tính hạn giấy tờ = Ngày nghỉ việc - 3 ngày, cảnh báo nội bộ khi ≤ 3 ngày & đồng bộ Google Calendar (tạo lịch 1-click).',
    enableNotifyBtn: 'Bật nhắc lịch trình duyệt',
    importExcelBtn: 'Nhập Excel / CSV hàng loạt',
    exportExcelBtn: 'Xuất Excel / CSV',
    printListBtn: 'In danh sách',
    autoFixNatBtn: 'Chuẩn hóa Quốc tịch',
    autoFixNatResult: (n: number) =>
      n > 0
        ? `✅ Đã tự động chỉnh quốc tịch cho ${n} hồ sơ nghỉ việc.`
        : 'ℹ️ Tất cả hồ sơ nghỉ việc đã có quốc tịch phù hợp.',
    syncBulkCalBtn: 'Đồng bộ toàn bộ Lịch Google',
    addBtn: 'Thêm người nghỉ việc',
    urgentBanner: (n: number) =>
      `Cảnh báo tự động: Có ${n} hồ sơ sắp đến hạn nộp giấy tờ (≤ 3 ngày) hoặc đã quá hạn — đã ghim lên đầu Việc cần làm hôm nay!`,
    ruleTag: 'Hạn = Nghỉ việc - 3 ngày',
    kpiTotal: 'Tổng hồ sơ',
    kpiUrgent: 'Gấp ≤ 3 ngày / Quá hạn',
    kpiWarn: 'Sắp đến hạn (≤ 7 ngày)',
    kpiUnconfirmed: '⚠️ Chưa chốt ngày nghỉ',
    kpiDone: 'Đã hoàn tất giấy tờ',
    monthFilterLabel: 'Tháng nghỉ việc:',
    industryFilterLabel: 'Ngành nghề:',
    allChip: 'Tất cả',
    unconfirmedMonthChip: 'Chưa xác định',
    unassignedIndustry: 'Chưa phân ngành',
    searchPlaceholder: 'Tìm theo Họ tên, Công ty cũ, Quốc tịch, Ghi chú bàn giao...',
    allNat: 'Tất cả quốc tịch',
    needsNatReview: (n: number) => `⚠️ Cần rà soát quốc tịch (${n})`,
    unknownNatShort: 'Chưa rõ quốc tịch',
    unknownNatOpt: 'Chưa rõ quốc tịch',
    otherNatInputLabel: 'Nhập quốc tịch khác:',
    otherNatPlaceholder: 'VD: インド, ブラジル...',
    allStatus: (n: number) => `Tất cả trạng thái (${n})`,
    emptyMsg:
      'Chưa có hồ sơ nghỉ việc nào khớp bộ lọc. Nhấn "Thêm người nghỉ việc" hoặc "Nhập Excel / CSV hàng loạt".',
    natAria: (name: string) => `Quốc tịch của ${name}`,
    suggestNatTitle: 'Nhận diện theo tên — bấm để sửa nhanh và khóa bảo vệ GAS',
    suggestNatBtn: (nat: string) => `Gợi ý: ${nat} (Sửa nhanh)`,
    gasProtectedTitle: (fields: string) =>
      `Trường đã chỉnh thủ công không bị GAS ghi đè: ${fields}`,
    gasProtectedBadge: 'Bảo vệ GAS',
    unconfirmedDateBadge: '⚠️ Chưa xác định ngày nghỉ / Hạn giấy tờ',
    prevCompanyLabel: 'Công ty cũ:',
    resigDateLabel: 'Ngày nghỉ việc:',
    deadlineLabel: 'Hạn giấy tờ:',
    contactIndLabel: 'Liên hệ / Ngành:',
    unset: 'Chưa cập nhật',
    noDeadline: 'Chưa đặt hạn',
    handoverLabel: 'Ghi chú bàn giao:',
    newJobLabel: 'Nhu cầu chuyển việc mới:',
    statusPrefix: 'Trạng thái:',
    updateCalBtn: 'Cập nhật Lịch GG',
    syncCalBtn: 'Đồng bộ Lịch Google',
    openCalTitle: 'Mở sự kiện trên Google Calendar',
    createReminderBtn: 'Tạo tin nhắn nhắc nộp giấy tờ',
    askDateBtn: '📩 Tạo tin nhắn hỏi ngày nghỉ',
    convertedBtn: '🔄 Đã sao chép tìm việc mới (Tạo lại UV)',
    convertBtn: '🔄 Muốn tìm việc mới (Sao chép sang Ứng viên)',
    editBtn: 'Sửa',
    deleteBtn: 'Xóa',
    modalEditTitle: 'Cập nhật hồ sơ nghỉ việc',
    modalAddTitle: 'Thêm hồ sơ Người nghỉ việc',
    nameLabel: 'Họ và tên *',
    namePlaceholder: 'Ví dụ: LE THI BICH PHUONG',
    natLabel: 'Quốc tịch',
    suggestByNameBtn: (nat: string) => `Gợi ý theo tên: chọn ${nat}`,
    prevCompanyInputLabel: 'Công ty cũ đang làm việc *',
    prevCompanyPlaceholder: 'Tên công ty / cơ sở sắp nghỉ việc',
    resigDateInputLabel: 'Ngày nghỉ việc chính thức',
    deadlineInputLabel: 'Hạn chót làm & nộp giấy tờ',
    calcMinus3Btn: 'Tính = Nghỉ việc - 3 ngày',
    autoDeadlineHint: (ymd: string) => `Mặc định tự động: ${ymd} (trước ngày nghỉ việc 3 ngày)`,
    paperworkStatusLabel: 'Trạng thái giấy tờ',
    indJlptLabel: 'Ngành / JLPT (phục vụ chuyển UV)',
    selectIndOpt: '-- Chọn ngành --',
    phoneLabel: 'Số điện thoại',
    fbNameLabel: 'Tên Facebook',
    fbNamePlaceholder: 'Tên hiển thị Messenger',
    handoverNotesLabel: 'Ghi chú bàn giao & giấy tờ',
    detectedDateBtn: (d: string, dl: string) =>
      `Tách được ngày nghỉ ${d} (Hạn: ${dl}) → Áp dụng`,
    handoverPlaceholder:
      'Ví dụ: Dự kiến nghỉ việc 11月30日 / 12月末. Đang chờ công ty cũ gửi 退職証明書, 源泉徴収票...',
    newJobNeedLabel: 'Nhu cầu chuyển việc mới',
    newJobPlaceholder: 'Ví dụ: Tìm đơn Kaigo lương thực nhận >= 17 man tại Saitama / Tochigi...',
    cancelBtn: 'Hủy',
    saveSyncBtn: 'Lưu & Đồng bộ nhắc lịch',
    importTitle: (sheet: string) => `Xem trước dữ liệu nhập từ Excel / CSV (${sheet})`,
    importDesc: (n: number) =>
      `Đã tự động ánh xạ ${n} dòng. Kiểm tra trước khi bấm Xác nhận nhập hàng loạt.`,
    thName: 'Họ tên',
    thNat: 'Quốc tịch',
    thPrevComp: 'Công ty cũ',
    thInd: 'Ngành',
    thResigDate: 'Ngày nghỉ',
    thDeadline: 'Hạn giấy tờ',
    thStatus: 'Trạng thái',
    thNotes: 'Ghi chú / Nhu cầu',
    closeBtn: 'Đóng',
    confirmImportBtn: (n: number) => `Xác nhận nhập ${n} hồ sơ`,
    reminderTitle: (name: string) => `Tin nhắn nhắc nộp giấy tờ nghỉ việc — ${name}`,
    dateConfirmTitle: (name: string) => `Tin nhắn xác nhận ngày nghỉ việc — ${name}`,
    viLabel: 'Tiếng Việt',
    jpLabel: 'Tiếng Nhật (日本語)',
    copyBtn: 'Sao chép',
    notifyMissingFields: 'Vui lòng nhập đầy đủ Họ tên và Công ty cũ.',
    notifyNoValidRows: 'Không tìm thấy dòng dữ liệu hợp lệ trong file Excel/CSV.',
    notifyImportErr: (msg: string) => `Lỗi đọc file Excel/CSV: ${msg}`,
    notifyCopiedVi: 'Đã sao chép tin nhắn nhắc giấy tờ (Tiếng Việt)!',
    notifyCopiedJp: 'Đã sao chép tin nhắn nhắc giấy tờ (Tiếng Nhật)!',
    notifyCopiedDateVi: 'Đã sao chép tin nhắn hỏi ngày nghỉ (Tiếng Việt)!',
    notifyCopiedDateJp: 'Đã sao chép tin nhắn hỏi ngày nghỉ (Tiếng Nhật)!',
    notifyExportedExcel: (file: string) => `📊 Đã xuất file "${file}"`,
    printTitle: 'DANH SÁCH QUẢN LÝ NGƯỜI NGHỈ VIỆC & HẠN GIẤY TỜ',
    printMeta: (n: number, d: string) => `Tổng số: ${n} hồ sơ · Ngày in: ${d}`,
  },
  jp: {
    title: '退職者管理・書類提出期限フォロー',
    subtitleGas:
      '提出期限＝退職日−3日を自動算出し、3日以内・超過を内部アラート表示＆Googleカレンダー同期（GAS CalendarApp優先）。',
    subtitleLink:
      '提出期限＝退職日−3日を自動算出し、3日以内・超過を内部アラート表示＆Googleカレンダー登録（1クリック）。',
    enableNotifyBtn: 'ブラウザ通知を有効化',
    importExcelBtn: 'Excel / CSV一括読込',
    exportExcelBtn: 'Excel / CSV出力',
    printListBtn: 'リスト印刷',
    autoFixNatBtn: '国籍を一括自動補正',
    autoFixNatResult: (n: number) =>
      n > 0
        ? `✅ ${n}名の退職者データの国籍を自動補正しました。`
        : 'ℹ️ 補正が必要な退職者データはありませんでした。',
    syncBulkCalBtn: 'Googleカレンダー一括同期',
    addBtn: '＋ 退職者を追加',
    urgentBanner: (n: number) =>
      `自動アラート：提出期限まで3日以内または期限超過の案件が ${n} 件あります（本日のタスク最上部に固定表示中）`,
    ruleTag: '提出期限 = 退職日 - 3日',
    kpiTotal: '登録総数',
    kpiUrgent: '至急（3日以内・超過）',
    kpiWarn: '期限間近（7日以内）',
    kpiUnconfirmed: '⚠️ 退職日未確定・要確認',
    kpiDone: '書類手続完了',
    monthFilterLabel: '退職月別:',
    industryFilterLabel: '分野別内訳:',
    allChip: 'すべて',
    unconfirmedMonthChip: '未定',
    unassignedIndustry: '未分類',
    searchPlaceholder: '氏名・前職企業名・国籍・引継ぎメモで検索...',
    allNat: 'すべての国籍',
    needsNatReview: (n: number) => `⚠️ 国籍要確認 (${n})`,
    unknownNatShort: '国籍不明',
    unknownNatOpt: '国籍不明',
    otherNatInputLabel: 'その他の国籍を入力:',
    otherNatPlaceholder: '例: インド、ブラジル...',
    allStatus: (n: number) => `すべての進捗 (${n})`,
    emptyMsg:
      '条件に一致する退職者データがありません。「＋ 退職者を追加」または「Excel / CSV一括読込」をご利用ください。',
    natAria: (name: string) => `${name} の国籍`,
    suggestNatTitle: '氏名から国籍を推定 — クリックで修正＆GAS上書き保護',
    suggestNatBtn: (nat: string) => `候補: ${nat} (ワンクリック修正)`,
    gasProtectedTitle: (fields: string) => `手動修正済み（GAS上書き保護）: ${fields}`,
    gasProtectedBadge: 'GAS保護中',
    unconfirmedDateBadge: '⚠️ 退職日・提出期限未確定',
    prevCompanyLabel: '前職企業:',
    resigDateLabel: '退職日:',
    deadlineLabel: '書類提出期限:',
    contactIndLabel: '連絡先・分野:',
    unset: '未設定',
    noDeadline: '期限未設定',
    handoverLabel: '引継ぎ・書類メモ:',
    newJobLabel: '転職希望条件:',
    statusPrefix: '進捗:',
    updateCalBtn: 'カレンダー更新',
    syncCalBtn: 'Googleカレンダー同期',
    openCalTitle: 'Googleカレンダーで予定を開く',
    createReminderBtn: '書類リマインド文を作成',
    askDateBtn: '📩 退職日確認文を作成',
    convertedBtn: '🔄 再就職複製済（求職者一覧へ再作成）',
    convertBtn: '🔄 再就職希望（求職者一覧へ複製）',
    editBtn: '編集',
    deleteBtn: '削除',
    modalEditTitle: '退職者情報の編集',
    modalAddTitle: '新規退職者の登録',
    nameLabel: '氏名 *',
    namePlaceholder: '例: LE THI BICH PHUONG',
    natLabel: '国籍',
    suggestByNameBtn: (nat: string) => `氏名から推定: ${nat} を選択`,
    prevCompanyInputLabel: '退職予定・前職の企業名 *',
    prevCompanyPlaceholder: '退職元の企業名・施設名',
    resigDateInputLabel: '正式な退職日',
    deadlineInputLabel: '書類作成・提出期限',
    calcMinus3Btn: '退職日 − 3日で自動計算',
    autoDeadlineHint: (ymd: string) => `自動計算目安: ${ymd}（退職日の3日前）`,
    paperworkStatusLabel: '書類手続ステータス',
    indJlptLabel: '希望分野 / JLPT（求職者移行用）',
    selectIndOpt: '-- 分野を選択 --',
    phoneLabel: '電話番号',
    fbNameLabel: 'Facebook表示名',
    fbNamePlaceholder: 'Messengerの表示名',
    handoverNotesLabel: '引継ぎ・書類メモ',
    detectedDateBtn: (d: string, dl: string) =>
      `メモから退職日 ${d} を検出（期限: ${dl}）→ 適用`,
    handoverPlaceholder:
      '例: 11月30日退職予定。退職証明書・源泉徴収票の発行待ち...',
    newJobNeedLabel: '次の転職希望',
    newJobPlaceholder: '例: 埼玉・栃木で介護（手取り17万円以上）を希望...',
    cancelBtn: 'キャンセル',
    saveSyncBtn: '保存してリマインド同期',
    importTitle: (sheet: string) => `Excel / CSV 読込プレビュー（${sheet}）`,
    importDesc: (n: number) =>
      `${n} 行を自動マッピングしました。内容を確認して一括登録を実行してください。`,
    thName: '氏名',
    thNat: '国籍',
    thPrevComp: '前職企業',
    thInd: '分野',
    thResigDate: '退職日',
    thDeadline: '提出期限',
    thStatus: '進捗',
    thNotes: 'メモ・希望',
    closeBtn: '閉じる',
    confirmImportBtn: (n: number) => `${n} 件を一括登録する`,
    reminderTitle: (name: string) => `退職書類リマインド文面 — ${name}`,
    dateConfirmTitle: (name: string) => `退職日・書類確認メッセージ — ${name}`,
    viLabel: 'ベトナム語 (Tiếng Việt)',
    jpLabel: '日本語',
    copyBtn: 'コピー',
    notifyMissingFields: '氏名と前職企業名を入力してください。',
    notifyNoValidRows: 'Excel/CSV内に有効なデータ行が見つかりませんでした。',
    notifyImportErr: (msg: string) => `Excel/CSV読込エラー: ${msg}`,
    notifyCopiedVi: 'リマインド文（ベトナム語）をコピーしました！',
    notifyCopiedJp: 'リマインド文（日本語）をコピーしました！',
    notifyCopiedDateVi: '退職日確認文（ベトナム語）をコピーしました！',
    notifyCopiedDateJp: '退職日確認文（日本語）をコピーしました！',
    notifyExportedExcel: (file: string) => `📊 Excelファイル「${file}」を出力しました`,
    printTitle: '退職者管理・書類提出期限一覧表',
    printMeta: (n: number, d: string) => `対象件数: ${n}名 · 出力日: ${d}`,
  },
} as const;

export const ResignationTab: React.FC<ResignationTabProps> = ({
  lang = 'vi',
  records,
  candidates = [],
  companyMasters = [],
  supportOrgs = [],
  onSaveCompanyMasters,
  onSaveSupportOrgs,
  onOpenCandidateProfile,
  onCreateRirekishoFromResignation,
  getIdToken,
  onSaveRecord,
  onBulkUpdateRecords,
  onMarkResignationComplete,
  onDeleteRecord,
  onStatusChange,
  onBulkImport,
  onSyncCalendarSingle,
  onSyncCalendarBulk,
  onConvertToCandidate,
  onTransferToContractChange,
  syncingCalendarIds,
  isBulkCalendarSyncing,
  onNotify,
  hasGasUrl = false,
  notificationPermission = 'unsupported',
  onRequestBrowserNotifications,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const residenceCardInputRef = useRef<HTMLInputElement | null>(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [debouncedSearchQuery, setDebouncedSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState('all');
  const [nationalityFilter, setNationalityFilter] = useState('all');
  const [unconfirmedOnly, setUnconfirmedOnly] = useState(false);
  const [resigMonthFilter, setResigMonthFilter] = useState('all');
  const [resigIndustryFilter, setResigIndustryFilter] = useState('all');
  const [visibleLimit, setVisibleLimit] = useState(25);

  useEffect(() => {
    const t = window.setTimeout(() => setDebouncedSearchQuery(searchQuery), 250);
    return () => window.clearTimeout(t);
  }, [searchQuery]);

  useEffect(() => {
    setVisibleLimit(25);
  }, [
    debouncedSearchQuery,
    statusFilter,
    nationalityFilter,
    unconfirmedOnly,
    resigMonthFilter,
    resigIndustryFilter,
  ]);

  const [editingRecord, setEditingRecord] = useState<ResignationRecord | null>(null);
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [formState, setFormState] = useState<Omit<ResignationRecord, 'id'>>(EMPTY_FORM);
  const [customNationalityInput, setCustomNationalityInput] = useState('');
  const [isReadingResidenceCard, setIsReadingResidenceCard] = useState(false);
  const [isDraggingResidenceCard, setIsDraggingResidenceCard] = useState(false);

  const [importPreviewRows, setImportPreviewRows] = useState<ResignationImportPreviewRow[]>([]);
  const [importSheetName, setImportSheetName] = useState('');
  const [isImportModalOpen, setIsImportModalOpen] = useState(false);
  const [isImporting, setIsImporting] = useState(false);

  // Google Sheets Tab-Separated Paste Modal State (Part 2)
  const [isPasteSheetModalOpen, setIsPasteSheetModalOpen] = useState(false);
  const [pasteSheetRawText, setPasteSheetRawText] = useState('');
  const [pasteMinDateFilter, setPasteMinDateFilter] = useState('2026-10-01');
  const [pasteIncludeUnconfirmed, setPasteIncludeUnconfirmed] = useState(true);

  // Batch Selection & Nyukan / Company Master Modals (Part 3 & 4)
  const [selectedIdsFor312, setSelectedIdsFor312] = useState<string[]>([]);
  const [isCompanyMasterOpen, setIsCompanyMasterOpen] = useState(false);
  const [nyukanModalState, setNyukanModalState] = useState<{
    isOpen: boolean;
    mode: NyukanModalMode;
    resignations: ResignationRecord[];
  }>({ isOpen: false, mode: '3-1-2', resignations: [] });

  // Nationality Audit & Duplicate Merge Modals
  const [natAuditModalOpen, setNatAuditModalOpen] = useState(false);
  const [natAuditItems, setNatAuditItems] = useState<ResignationNationalityAuditItem[]>([]);
  const [natAuditSelectedIds, setNatAuditSelectedIds] = useState<Record<string, boolean>>({});
  const [dupModalOpen, setDupModalOpen] = useState(false);
  const [dupGroups, setDupGroups] = useState<DuplicateResignationGroup[]>([]);
  const [dupSelectedKeys, setDupSelectedKeys] = useState<Record<string, boolean>>({});

  // Online Bulk Filing (電子申請) Pre-export Audit Modal
  const [onlineBulkModalOpen, setOnlineBulkModalOpen] = useState(false);
  const [onlineBulkIncludeCompleted, setOnlineBulkIncludeCompleted] = useState(false);
  const [onlineBulkCompanyFilter, setOnlineBulkCompanyFilter] = useState('ALL');
  const [onlineBulkSelectedIds, setOnlineBulkSelectedIds] = useState<Record<string, boolean>>({});
  const [isExportingOnlineBulk, setIsExportingOnlineBulk] = useState(false);
  const [onlineBulkTemplateMeta, setOnlineBulkTemplateMeta] = useState<NyukanTemplateMeta | null>(null);
  const [onlineBulkTemplateInfo, setOnlineBulkTemplateInfo] = useState<OnlineBulkTemplateInfo | null>(null);
  const [onlineBulkTemplateLoading, setOnlineBulkTemplateLoading] = useState(false);
  const [onlineBulkReasonOverride, setOnlineBulkReasonOverride] = useState('');
  const onlineBulkTemplateInputRef = useRef<HTMLInputElement | null>(null);

  const refreshOnlineBulkTemplateState = async () => {
    setOnlineBulkTemplateLoading(true);
    try {
      const meta = getSavedOnlineBulkTemplateMeta();
      const buf = await getSavedOnlineBulkTemplateBuffer();
      if (buf) {
        const info = await inspectOnlineBulkTemplateBuffer(buf);
        setOnlineBulkTemplateMeta(meta);
        setOnlineBulkTemplateInfo(info);
      } else {
        setOnlineBulkTemplateMeta(null);
        setOnlineBulkTemplateInfo(null);
      }
    } catch {
      setOnlineBulkTemplateMeta(null);
      setOnlineBulkTemplateInfo(null);
    } finally {
      setOnlineBulkTemplateLoading(false);
    }
  };

  const handleUploadOnlineBulkTemplateFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setOnlineBulkTemplateLoading(true);
    try {
      const { meta, info } = await validateAndSaveOnlineBulkTemplate(file);
      setOnlineBulkTemplateMeta(meta);
      setOnlineBulkTemplateInfo(info);
      setOnlineBulkReasonOverride('');
      onNotify(
        lang === 'jp'
          ? `✅ テンプレート「${meta.fileName}」を登録しました（シート: ${info.targetSheetName}）`
          : `✅ Đã nạp mẫu gốc「${meta.fileName}」(sheet: ${info.targetSheetName})`,
        'success'
      );
    } catch (err) {
      onNotify(
        `⚠️ ${err instanceof Error ? err.message : 'テンプレート読込エラー'}`,
        'error'
      );
    } finally {
      setOnlineBulkTemplateLoading(false);
    }
  };

  const onlineBulkAudit = useMemo(() => {
    if (!onlineBulkModalOpen) return null;
    return evaluateResignationsForOnlineBulkExport({
      records,
      companyMasters,
      supportOrgs,
      includeCompleted: onlineBulkIncludeCompleted,
    });
  }, [onlineBulkModalOpen, records, companyMasters, supportOrgs, onlineBulkIncludeCompleted]);

  const handleOpenOnlineBulkModal = () => {
    // ALWAYS exclude 手続完了 (Hoàn tất) by default unless user checks the box
    const audit = evaluateResignationsForOnlineBulkExport({
      records,
      companyMasters,
      supportOrgs,
      includeCompleted: false,
    });
    const initSelected: Record<string, boolean> = {};
    audit.exportable.forEach((item) => {
      initSelected[item.record.id] = true;
    });
    setOnlineBulkIncludeCompleted(false);
    setOnlineBulkCompanyFilter('ALL');
    setOnlineBulkSelectedIds(initSelected);
    setOnlineBulkReasonOverride('');
    setOnlineBulkModalOpen(true);
    void refreshOnlineBulkTemplateState();
  };

  const [reminderTarget, setReminderTarget] = useState<ResignationRecord | null>(null);
  const [dateConfirmTarget, setDateConfirmTarget] = useState<ResignationRecord | null>(null);
  const [eigyoPreviewModal, setEigyoPreviewModal] = useState<{
    companyName: string;
    peopleNames: string[];
    formTypeLabel: string;
    initialText: string;
    text: string;
    activePresetId: NyukanEigyoPresetId;
  } | null>(null);

  const c = RESIG_COPY[lang];

  const pasteParseResult = useMemo(
    () =>
      parseGoogleSheetsResignationPaste(pasteSheetRawText, {
        minResignationDate: pasteMinDateFilter.trim(),
        includeUnconfirmedDates: pasteIncludeUnconfirmed,
        existingRecords: records,
        candidates,
      }),
    [pasteSheetRawText, pasteMinDateFilter, pasteIncludeUnconfirmed, records, candidates]
  );

  const handleConfirmSheetPasteImport = async () => {
    const incoming = pasteParseResult.includedRows.map((r) => r.record);
    if (incoming.length === 0) return;
    const { mergedList, addedCount, updatedCount } = mergePastedResignationsPreservingExisting(
      records,
      incoming
    );
    if (onBulkUpdateRecords) {
      await onBulkUpdateRecords(mergedList);
    } else {
      await onBulkImport(incoming);
    }
    setIsPasteSheetModalOpen(false);
    setPasteSheetRawText('');
    onNotify(
      lang === 'jp'
        ? `✅ シートから一括取込完了（新規: ${addedCount}件 / 空欄補完更新: ${updatedCount}件・既存保護済）`
        : `✅ Đã nhập từ Google Sheets: Thêm mới ${addedCount} hồ sơ, bổ sung ô trống ${updatedCount} hồ sơ (bảo toàn 100% dữ liệu cũ)`,
      'success'
    );
  };

  const needsNationalityReview = (r: ResignationRecord): boolean => {
    const nat = normalizeResignationNationality(r.nationality);
    if (nat === '国籍不明') return true;
    if (nat === 'ベトナム' && !r.manualProtectedFields?.includes('nationality')) {
      const suggested = suggestNationalityFromName(r.fullName);
      if (suggested && suggested !== 'ベトナム') return true;
    }
    return false;
  };

  const stats = useMemo(() => {
    let overdueOrUrgent = 0;
    let warn7 = 0;
    let done = 0;
    let reviewNatCount = 0;
    let unconfirmedCount = 0;
    const monthCounts = new Map<string, number>();
    let unconfirmedMonthCount = 0;
    const industryCounts = new Map<string, number>();

    let incompleteAll = 0;
    let notStartedCount = 0;
    let collectingSubmittedCount = 0;

    records.forEach((r) => {
      const a = assessResignationDeadline(r.paperworkDeadline, r.paperworkStatus, lang);
      if (a.urgency === 'done') done += 1;
      else {
        incompleteAll += 1;
        if (r.paperworkStatus === 'Chưa làm') notStartedCount += 1;
        else if (r.paperworkStatus === 'Đang thu thập' || r.paperworkStatus === 'Đã nộp') {
          collectingSubmittedCount += 1;
        }
        if (a.urgency === 'overdue' || a.urgency === 'urgent3') overdueOrUrgent += 1;
        else if (a.urgency === 'warn7') warn7 += 1;
      }
      if (needsNationalityReview(r)) reviewNatCount += 1;
      if (hasUnconfirmedResignationDate(r)) unconfirmedCount += 1;

      const ym = String(r.resignationDate || '').match(/^(\d{4}-\d{2})/)?.[1];
      if (ym) {
        monthCounts.set(ym, (monthCounts.get(ym) || 0) + 1);
      } else {
        unconfirmedMonthCount += 1;
      }

      const indKey = String(r.industry || '').trim() || '__empty__';
      industryCounts.set(indKey, (industryCounts.get(indKey) || 0) + 1);
    });

    const monthBreakdown = Array.from(monthCounts.entries())
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([ym, count]) => {
        const [y, m] = ym.split('-');
        return {
          key: ym,
          label: lang === 'jp' ? `${y}年${Number(m)}月` : `T${Number(m)}/${y}`,
          count,
        };
      });

    const industryBreakdown = Array.from(industryCounts.entries())
      .sort((a, b) => b[1] - a[1])
      .map(([key, count]) => ({
        key,
        label: key === '__empty__' ? c.unassignedIndustry : key,
        count,
      }));

    return {
      total: records.length,
      overdueOrUrgent,
      warn7,
      done,
      incompleteAll,
      notStartedCount,
      collectingSubmittedCount,
      reviewNatCount,
      unconfirmedCount,
      unconfirmedMonthCount,
      monthBreakdown,
      industryBreakdown,
    };
  }, [records, lang, c.unassignedIndustry]);

  const filteredRecords = useMemo(() => {
    const q = debouncedSearchQuery.trim().toLowerCase();
    return [...records]
      .filter((r) => {
        if (unconfirmedOnly && !hasUnconfirmedResignationDate(r)) return false;
        if (resigMonthFilter === 'unconfirmed') {
          if (String(r.resignationDate || '').match(/^\d{4}-\d{2}/)) return false;
        } else if (resigMonthFilter !== 'all') {
          if (!String(r.resignationDate || '').startsWith(resigMonthFilter)) return false;
        }
        if (resigIndustryFilter === '__empty__') {
          if (String(r.industry || '').trim()) return false;
        } else if (resigIndustryFilter !== 'all') {
          if (String(r.industry || '').trim() !== resigIndustryFilter) return false;
        }
        if (statusFilter === 'incomplete_all') {
          if (r.paperworkStatus === 'Hoàn tất') return false;
        } else if (statusFilter === 'collecting_submitted') {
          if (r.paperworkStatus !== 'Đang thu thập' && r.paperworkStatus !== 'Đã nộp') return false;
        } else if (statusFilter !== 'all' && r.paperworkStatus !== statusFilter) {
          return false;
        }
        const normalizedNat = normalizeResignationNationality(r.nationality);
        if (nationalityFilter === 'needs_review') {
          if (!needsNationalityReview(r)) return false;
        } else if (nationalityFilter !== 'all' && normalizedNat !== nationalityFilter) {
          return false;
        }
        if (!q) return true;
        return matchesNormalizedPhoneOrQuery(
          [
            r.fullName,
            r.previousCompany,
            normalizedNat,
            r.handoverNotes,
            r.newJobNeed,
            r.fbName,
            r.phone,
            r.industry,
            r.residenceCardNumber,
            r.managementCode,
            r.jobCategory,
            r.resignationReasonCode,
          ],
          q
        );
      })
      .sort((a, b) => {
        const rank = (r: ResignationRecord) => {
          const u = assessResignationDeadline(r.paperworkDeadline, r.paperworkStatus, lang).urgency;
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
    debouncedSearchQuery,
    statusFilter,
    nationalityFilter,
    unconfirmedOnly,
    resigMonthFilter,
    resigIndustryFilter,
    lang,
  ]);

  const displayedRecords = useMemo(
    () => filteredRecords.slice(0, visibleLimit),
    [filteredRecords, visibleLimit]
  );

  const openAddModal = () => {
    setEditingRecord(null);
    setFormState({ ...EMPTY_FORM });
    setCustomNationalityInput('');
    setIsModalOpen(true);
  };

  const openEditModal = (rec: ResignationRecord) => {
    const normalized = normalizeAndAutoComputeResignationDates(rec);
    const normNat = normalizeResignationNationality(normalized.nationality);
    const isPresetNat = RESIGNATION_NATIONALITIES.includes(
      normNat as (typeof RESIGNATION_NATIONALITIES)[number]
    );
    setEditingRecord(rec);
    setFormState({
      fullName: normalized.fullName,
      nationality: isPresetNat ? normNat : 'その他',
      previousCompany: normalized.previousCompany,
      lastWorkDate: normalized.lastWorkDate || '',
      paidLeaveDays: normalized.paidLeaveDays ?? 0,
      resignationDate: normalized.resignationDate || '',
      dormitoryMoveOutDate: normalized.dormitoryMoveOutDate || '',
      paperworkDeadline: normalized.paperworkDeadline || '',
      paperworkStatus: normalized.paperworkStatus || 'Chưa làm',
      turnoverReasonCategory:
        normalized.turnoverReasonCategory || inferTurnoverReasonCategory(normalized),
      handoverNotes: normalized.handoverNotes || '',
      newJobNeed: normalized.newJobNeed || '',
      phone: normalized.phone || '',
      fbName: normalized.fbName || '',
      fbProfileUrl: normalized.fbProfileUrl || '',
      industry: normalized.industry || '',
      jlpt: normalized.jlpt || 'N3',
      birthDate: normalized.birthDate || '',
      gender: normalized.gender || '男',
      residenceCardNumber: normalized.residenceCardNumber || '',
      visaExpiry: normalized.visaExpiry || '',
      address: normalized.address || '',
      jobCategory:
        normalized.jobCategory || mapIndustryToDefaultJobCategory(normalized.industry || ''),
      supportEndDate: normalized.supportEndDate || normalized.resignationDate || '',
      submissionMethod: normalized.submissionMethod || '電子申請',
      resignationReasonCode: normalized.resignationReasonCode || DEFAULT_NYUKAN_REASON_CODE,
      convertedCandidateId: normalized.convertedCandidateId,
      googleCalendarEventId: normalized.googleCalendarEventId,
      googleCalendarEventLink: normalized.googleCalendarEventLink,
      exitDocsChecklist: normalized.exitDocsChecklist,
      lifecycleTimeline: normalized.lifecycleTimeline,
      manualProtectedFields: normalized.manualProtectedFields,
      gasProtected: normalized.gasProtected,
    });
    setCustomNationalityInput(isPresetNat ? '' : normNat === 'その他' ? '' : normNat);
    setIsModalOpen(true);
  };

  const handleResidenceCardUpload = async (files: File[]) => {
    setIsReadingResidenceCard(true);
    try {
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
        address: card.address || prev.address,
        previousCompany: card.previousCompany || prev.previousCompany,
        industry: matchedIndustry || prev.industry,
        jobCategory: resolvedJobCategory || prev.jobCategory,
      }));
      if (normNat && !isPresetNat && normNat !== 'その他') {
        setCustomNationalityInput(normNat);
      }

      const summaryParts = [
        card.fullName,
        card.residenceCardNumber ? `#${card.residenceCardNumber}` : '',
        card.visaExpiry ? `期限:${card.visaExpiry}` : '',
        card.previousCompany ? `前職:${card.previousCompany}` : '',
        matchedIndustry ? `分野:${matchedIndustry}` : '',
      ].filter(Boolean);
      onNotify(
        lang === 'jp'
          ? `🪪 在留カード・指定書を読み取りました: ${summaryParts.join(' / ') || '完了'}`
          : `🪪 Đã đọc xong Thẻ ngoại kiều / 指定書: ${summaryParts.join(' / ') || 'Hoàn tất'}`,
        'success'
      );
    } catch (err) {
      onNotify(formatFriendlyAiError(err, lang), 'error');
    } finally {
      setIsReadingResidenceCard(false);
    }
  };

  const handleQuickNationalityChange = async (
    rec: ResignationRecord,
    nextNationality: string
  ) => {
    const normalized = normalizeResignationNationality(nextNationality);
    const updated = applyManualProtectionOnResignationSave(
      rec,
      {
        ...rec,
        nationality: normalized,
        updatedAt: new Date().toISOString(),
      },
      ['nationality']
    );
    await onSaveRecord(updated, false);
  };

  const handleOpenNationalityAudit = () => {
    const items = auditResignationsNationalities(records);
    if (items.length === 0) {
      onNotify(c.autoFixNatResult(0), 'info');
      return;
    }
    const sel: Record<string, boolean> = {};
    items.forEach((it) => {
      sel[it.id] = true;
    });
    setNatAuditItems(items);
    setNatAuditSelectedIds(sel);
    setNatAuditModalOpen(true);
  };

  const handleApplyNationalityAudit = async () => {
    const chosenMap = new Map<string, string>();
    natAuditItems.forEach((it) => {
      if (natAuditSelectedIds[it.id]) {
        chosenMap.set(it.id, it.suggestedNationality);
      }
    });
    if (chosenMap.size === 0) {
      setNatAuditModalOpen(false);
      return;
    }
    const nowIso = new Date().toISOString();
    const updated = records.map((rec) => {
      const nextNat = chosenMap.get(rec.id);
      if (!nextNat) return rec;
      return applyManualProtectionOnResignationSave(
        rec,
        { ...rec, nationality: nextNat, updatedAt: nowIso },
        ['nationality']
      );
    });
    if (onBulkUpdateRecords) {
      await onBulkUpdateRecords(updated);
    } else {
      for (const rec of updated) {
        if (chosenMap.has(rec.id)) await onSaveRecord(rec, false);
      }
    }
    setNatAuditModalOpen(false);
    onNotify(c.autoFixNatResult(chosenMap.size), 'success');
  };

  const handleOpenDuplicateCheck = () => {
    const groups = findDuplicateResignationGroups(records);
    if (groups.length === 0) {
      onNotify(
        lang === 'jp'
          ? 'ℹ️ 重複している退職者レコードは見つかりませんでした。'
          : 'ℹ️ Không phát hiện hồ sơ nghỉ việc nào bị trùng lặp.',
        'info'
      );
      return;
    }
    const sel: Record<string, boolean> = {};
    groups.forEach((g) => {
      sel[g.key] = true;
    });
    setDupGroups(groups);
    setDupSelectedKeys(sel);
    setDupModalOpen(true);
  };

  const handleConfirmDuplicateMerge = async () => {
    const keys = new Set(
      Object.entries(dupSelectedKeys)
        .filter(([, checked]) => checked)
        .map(([k]) => k)
    );
    if (keys.size === 0) {
      setDupModalOpen(false);
      return;
    }
    const { mergedList, removedCount } = mergeDuplicateResignationsList(records, keys);
    if (onBulkUpdateRecords) {
      await onBulkUpdateRecords(mergedList);
    }
    setDupModalOpen(false);
    onNotify(
      lang === 'jp'
        ? `✅ ${removedCount}件の重複レコードを安全に統合しました`
        : `✅ Đã gộp thành công ${removedCount} bản ghi trùng lặp (giữ nguyên dữ liệu đã nhập tay)`,
      'success'
    );
  };

  const handleSubmitForm = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!formState.fullName.trim() || !formState.previousCompany.trim()) {
      onNotify(c.notifyMissingFields, 'error');
      return;
    }
    const isNew = !editingRecord;
    const resolvedNat =
      formState.nationality === 'その他' && customNationalityInput.trim()
        ? customNationalityInput.trim()
        : normalizeResignationNationality(formState.nationality);
    const rawSaved = normalizeAndAutoComputeResignationDates({
      id: editingRecord?.id || `resig_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      ...formState,
      nationality: resolvedNat,
      fullName: formState.fullName.trim(),
      previousCompany: formState.previousCompany.trim(),
      updatedAt: new Date().toISOString(),
    });
    const saved = applyManualProtectionOnResignationSave(editingRecord, rawSaved);
    setIsModalOpen(false);
    await onSaveRecord(saved, isNew);
  };

  const handleSpreadsheetUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const { rows, sheetName } = await parseResignationSpreadsheetFile(file);
      if (rows.length === 0) {
        onNotify(c.notifyNoValidRows, 'error');
        return;
      }
      setImportPreviewRows(rows);
      setImportSheetName(sheetName);
      setIsImportModalOpen(true);
    } catch (err) {
      onNotify(
        c.notifyImportErr(err instanceof Error ? err.message : 'Unknown error'),
        'error'
      );
    } finally {
      e.target.value = '';
    }
  };

  const handleConfirmImport = async () => {
    if (importPreviewRows.length === 0) return;
    setIsImporting(true);
    try {
      const cleanRecords: ResignationRecord[] = importPreviewRows.map(
        ({ _rowIndex: _ri, _isValid: _iv, _warning: _w, ...rest }) => ({
          ...rest,
          updatedAt: new Date().toISOString(),
        })
      );
      if (onBulkUpdateRecords) {
        const { mergedList, addedCount, updatedCount } = mergePastedResignationsPreservingExisting(
          records,
          cleanRecords
        );
        await onBulkUpdateRecords(mergedList);
        onNotify(
          lang === 'jp'
            ? `✅ Excel取込完了（新規: ${addedCount}件 / 重複マージ補完: ${updatedCount}件・既存保護済）`
            : `✅ Đã nhập Excel thông minh: Thêm mới ${addedCount} hồ sơ, gộp bổ sung ${updatedCount} hồ sơ (không tạo trùng)`,
          'success'
        );
      } else {
        await onBulkImport(cleanRecords);
      }
      setIsImportModalOpen(false);
      setImportPreviewRows([]);
    } finally {
      setIsImporting(false);
    }
  };

  const reminderMsgs = useMemo(
    () => (reminderTarget ? buildResignationReminderMessages(reminderTarget) : null),
    [reminderTarget]
  );

  const dateConfirmMsgs = useMemo(
    () => (dateConfirmTarget ? buildResignationDateConfirmMessages(dateConfirmTarget) : null),
    [dateConfirmTarget]
  );

  const printDateStr = useMemo(
    () => new Date(Date.now() + 9 * 60 * 60 * 1000).toISOString().slice(0, 10),
    []
  );

  return (
    <div className="space-y-4">
      {/* Header & Top Action Bar */}
      <div className="print:hidden flex flex-col gap-3 rounded-xl border border-[#E2E8F0] bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h2 className="text-base font-bold text-[#0F172A]">{c.title}</h2>
          <p className="text-xs text-[#64748B]">
            {hasGasUrl ? c.subtitleGas : c.subtitleLink}
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          {notificationPermission === 'default' && onRequestBrowserNotifications && (
            <button
              type="button"
              onClick={onRequestBrowserNotifications}
              className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-semibold text-amber-800 hover:bg-amber-100 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Bell className="h-3.5 w-3.5" aria-hidden="true" />
              {c.enableNotifyBtn}
            </button>
          )}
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
            {c.importExcelBtn}
          </button>
          <button
            type="button"
            onClick={() => {
              const fileName = exportResignationsToExcel(filteredRecords, lang);
              onNotify(c.notifyExportedExcel(fileName), 'success');
            }}
            className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-700 hover:bg-emerald-100 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            {c.exportExcelBtn}
          </button>
          <button
            type="button"
            onClick={handleOpenOnlineBulkModal}
            title={
              lang === 'jp'
                ? '電子申請・退職日確定・不備チェック済みの対象者のみを一括Excel出力'
                : 'Kiểm tra lỗi trước khi xuất Excel hàng loạt cho hồ sơ 電子申請 hợp lệ'
            }
            className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-600 bg-indigo-600 px-3 py-1.5 text-xs font-bold text-white hover:bg-indigo-700 whitespace-nowrap shrink-0 cursor-pointer shadow-xs"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            📥 一括届出Excel出力 (オンライン)
          </button>
          <button
            type="button"
            onClick={() => window.print()}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#0F172A] hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Printer className="h-3.5 w-3.5 text-[#475569]" aria-hidden="true" />
            {c.printListBtn}
          </button>
          <button
            type="button"
            onClick={handleOpenNationalityAudit}
            className="inline-flex items-center gap-1.5 rounded-lg border border-sky-200 bg-sky-50 px-3 py-1.5 text-xs font-semibold text-sky-700 hover:bg-sky-100 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Globe className="h-3.5 w-3.5" aria-hidden="true" />
            🌐 {lang === 'jp' ? '国籍一括チェック・修正提案' : 'Kiểm tra & Đề xuất Quốc tịch'}
          </button>
          <button
            type="button"
            onClick={handleOpenDuplicateCheck}
            className="inline-flex items-center gap-1.5 rounded-lg border border-amber-200 bg-amber-50 px-3 py-1.5 text-xs font-semibold text-amber-800 hover:bg-amber-100 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <GitMerge className="h-3.5 w-3.5" aria-hidden="true" />
            🔄 {lang === 'jp' ? '重複チェック・統合' : 'Kiểm tra & Gộp trùng'}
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
            {c.syncBulkCalBtn}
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
            onClick={() => setIsPasteSheetModalOpen(true)}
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
            {c.addBtn}
          </button>
        </div>
      </div>

      {selectedIdsFor312.length > 0 && (
        <div className="print:hidden flex flex-wrap items-center justify-between gap-2 rounded-xl border border-emerald-300 bg-emerald-50 px-4 py-2.5 text-xs text-emerald-900 shadow-sm">
          <div className="font-semibold">
            {lang === 'jp'
              ? `${selectedIdsFor312.length}名を選択中 — 同一企業なら「参考様式第3-1号別紙」付きで一括生成できます`
              : `Đang chọn ${selectedIdsFor312.length} người — có thể xuất gộp 3-1-2号 + Phụ lục nhiều người (3-1号別紙)`}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setSelectedIdsFor312([])}
              className="rounded border border-emerald-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-emerald-800 hover:bg-emerald-50 cursor-pointer"
            >
              {lang === 'jp' ? '選択解除' : 'Bỏ chọn'}
            </button>
            <button
              type="button"
              onClick={() => {
                const chosen = records.filter((r) => selectedIdsFor312.includes(r.id));
                setNyukanModalState({
                  isOpen: true,
                  mode: '3-1-2',
                  resignations: chosen,
                });
              }}
              className="inline-flex items-center gap-1 rounded-lg bg-[#16A34A] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#15803D] cursor-pointer"
            >
              <FileText className="h-3.5 w-3.5" aria-hidden="true" />
              📄 {selectedIdsFor312.length}名の3-1-2号（別紙付）作成
            </button>
          </div>
        </div>
      )}

      {stats.overdueOrUrgent > 0 && (
        <div className="print:hidden flex flex-wrap items-center justify-between gap-2 rounded-xl border border-rose-200 bg-rose-50 px-4 py-2.5 text-xs text-rose-800 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="flex items-center gap-2 font-semibold">
            <AlertTriangle className="h-4 w-4 shrink-0 text-rose-600" aria-hidden="true" />
            <span>{c.urgentBanner(stats.overdueOrUrgent)}</span>
          </div>
          <span className="rounded border border-rose-200 bg-white px-2 py-0.5 font-mono text-[10px] font-bold text-rose-700">
            {c.ruleTag}
          </span>
        </div>
      )}

      {/* KPI Strip */}
      <div className="print:hidden grid grid-cols-2 gap-2.5 sm:grid-cols-5">
        <button
          type="button"
          onClick={() => {
            setUnconfirmedOnly(false);
            setStatusFilter('all');
          }}
          className="rounded-lg border border-[#E2E8F0] bg-white px-3.5 py-2.5 text-left shadow-[0_1px_3px_rgba(0,0,0,0.05)] hover:border-[#CBD5E1] cursor-pointer"
        >
          <div className="text-[11px] font-medium text-[#64748B]">{c.kpiTotal}</div>
          <div className="mt-0.5 text-lg font-bold text-[#0F172A] tabular-nums">{stats.total}</div>
        </button>
        <div className="rounded-lg border border-rose-200 bg-rose-50/70 px-3.5 py-2.5 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="text-[11px] font-semibold text-rose-700">{c.kpiUrgent}</div>
          <div className="mt-0.5 text-lg font-bold text-rose-700 tabular-nums">
            {stats.overdueOrUrgent}
          </div>
        </div>
        <div className="rounded-lg border border-amber-200 bg-amber-50/70 px-3.5 py-2.5 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="text-[11px] font-semibold text-amber-800">{c.kpiWarn}</div>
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
          <div className="text-[11px] font-semibold text-orange-800">{c.kpiUnconfirmed}</div>
          <div className="mt-0.5 text-lg font-bold text-orange-700 tabular-nums">
            {stats.unconfirmedCount}
          </div>
        </button>
        <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 px-3.5 py-2.5 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          <div className="text-[11px] font-semibold text-emerald-700">{c.kpiDone}</div>
          <div className="mt-0.5 text-lg font-bold text-emerald-700 tabular-nums">{stats.done}</div>
        </div>
      </div>

      {/* Search & Filter */}
      <div className="print:hidden space-y-2.5 rounded-xl border border-[#E2E8F0] bg-white p-3 shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
        <div className="flex flex-col gap-2 sm:flex-row sm:items-center">
          <div className="relative flex-1">
            <Search
              className="pointer-events-none absolute left-2.5 top-2.5 h-3.5 w-3.5 text-[#64748B]"
              aria-hidden="true"
            />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder={c.searchPlaceholder}
              className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] py-1.5 pl-8 pr-3 text-xs text-[#0F172A] placeholder:text-[#64748B] focus:border-[#16A34A] focus:bg-white focus:outline-none"
            />
          </div>
          <select
            value={nationalityFilter}
            onChange={(e) => setNationalityFilter(e.target.value)}
            className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
          >
            <option value="all">{c.allNat}</option>
            {stats.reviewNatCount > 0 && (
              <option value="needs_review">{c.needsNatReview(stats.reviewNatCount)}</option>
            )}
            {RESIGNATION_NATIONALITIES.map((nat) => (
              <option key={nat} value={nat}>
                {nat === '国籍不明' ? c.unknownNatOpt : nat}
              </option>
            ))}
          </select>
          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
            className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
          >
            <option value="all">{c.allStatus(records.length)}</option>
            <option value="incomplete_all">
              {lang === 'jp'
                ? `未完了すべて (${stats.incompleteAll})`
                : `Chưa hoàn tất (${stats.incompleteAll})`}
            </option>
            <option value="collecting_submitted">
              {lang === 'jp'
                ? `書類収集中・提出済 (${stats.collectingSubmittedCount})`
                : `Đang thu thập & Đã nộp (${stats.collectingSubmittedCount})`}
            </option>
            {RESIGNATION_STATUSES.map((st) => (
              <option key={st} value={st}>
                {getResignationStatusLabel(st, lang)}
              </option>
            ))}
          </select>
        </div>

        {/* 1-Click Paperwork Status Filter Chips */}
        <div className="flex flex-wrap items-center gap-1.5 border-t border-[#E2E8F0] pt-2 text-[11px]">
          <span className="font-semibold text-[#64748B]">
            {lang === 'jp' ? '進捗クイック絞り込み:' : 'Lọc nhanh tiến độ:'}
          </span>
          {[
            { key: 'all', label: lang === 'jp' ? 'すべて' : 'Tất cả', count: stats.total },
            {
              key: 'incomplete_all',
              label: lang === 'jp' ? '未完了すべて' : 'Chưa hoàn tất',
              count: stats.incompleteAll,
            },
            {
              key: 'Chưa làm',
              label: lang === 'jp' ? '未着手' : 'Chưa làm',
              count: stats.notStartedCount,
            },
            {
              key: 'collecting_submitted',
              label: lang === 'jp' ? '書類収集中・提出済' : 'Đang thu thập / Đã nộp',
              count: stats.collectingSubmittedCount,
            },
            {
              key: 'Hoàn tất',
              label: lang === 'jp' ? '✅ 手続完了' : '✅ Đã hoàn tất',
              count: stats.done,
            },
          ].map((chip) => (
            <button
              key={chip.key}
              type="button"
              onClick={() => setStatusFilter(chip.key)}
              className={`rounded-md border px-2.5 py-0.5 font-semibold transition cursor-pointer ${
                statusFilter === chip.key
                  ? chip.key === 'Hoàn tất'
                    ? 'border-emerald-500 bg-emerald-100 text-emerald-900'
                    : 'border-[#16A34A] bg-emerald-50 text-[#16A34A]'
                  : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-slate-100'
              }`}
            >
              {chip.label} ({chip.count})
            </button>
          ))}
        </div>

        {/* Monthly & Industry Breakdown Filter Chips */}
        <div className="space-y-1.5 border-t border-[#E2E8F0] pt-2 text-[11px]">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="font-semibold text-[#64748B]">{c.monthFilterLabel}</span>
            <button
              type="button"
              onClick={() => setResigMonthFilter('all')}
              className={`rounded-md border px-2 py-0.5 font-medium transition cursor-pointer ${
                resigMonthFilter === 'all'
                  ? 'border-[#16A34A] bg-emerald-50 font-semibold text-[#16A34A]'
                  : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-slate-100'
              }`}
            >
              {c.allChip} ({records.length})
            </button>
            {stats.monthBreakdown.map((m) => (
              <button
                key={m.key}
                type="button"
                onClick={() =>
                  setResigMonthFilter((cur) => (cur === m.key ? 'all' : m.key))
                }
                className={`rounded-md border px-2 py-0.5 font-medium transition cursor-pointer ${
                  resigMonthFilter === m.key
                    ? 'border-[#16A34A] bg-emerald-50 font-semibold text-[#16A34A]'
                    : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-slate-100'
                }`}
              >
                {m.label} ({m.count})
              </button>
            ))}
            {stats.unconfirmedMonthCount > 0 && (
              <button
                type="button"
                onClick={() =>
                  setResigMonthFilter((cur) => (cur === 'unconfirmed' ? 'all' : 'unconfirmed'))
                }
                className={`rounded-md border px-2 py-0.5 font-medium transition cursor-pointer ${
                  resigMonthFilter === 'unconfirmed'
                    ? 'border-orange-500 bg-orange-50 font-semibold text-orange-700'
                    : 'border-orange-200 bg-orange-50/60 text-orange-700 hover:bg-orange-100'
                }`}
              >
                {c.unconfirmedMonthChip} ({stats.unconfirmedMonthCount})
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <span className="font-semibold text-[#64748B]">{c.industryFilterLabel}</span>
            <button
              type="button"
              onClick={() => setResigIndustryFilter('all')}
              className={`rounded-md border px-2 py-0.5 font-medium transition cursor-pointer ${
                resigIndustryFilter === 'all'
                  ? 'border-[#16A34A] bg-emerald-50 font-semibold text-[#16A34A]'
                  : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-slate-100'
              }`}
            >
              {c.allChip} ({records.length})
            </button>
            {stats.industryBreakdown.map((ind) => (
              <button
                key={ind.key}
                type="button"
                onClick={() =>
                  setResigIndustryFilter((cur) => (cur === ind.key ? 'all' : ind.key))
                }
                className={`rounded-md border px-2 py-0.5 font-medium transition cursor-pointer ${
                  resigIndustryFilter === ind.key
                    ? 'border-[#16A34A] bg-emerald-50 font-semibold text-[#16A34A]'
                    : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569] hover:bg-slate-100'
                }`}
              >
                {ind.label} ({ind.count})
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Cards List */}
      {filteredRecords.length === 0 ? (
        <div className="print:hidden rounded-xl border border-dashed border-[#CBD5E1] bg-white p-8 text-center text-xs text-[#64748B] shadow-[0_1px_3px_rgba(0,0,0,0.05)]">
          {c.emptyMsg}
        </div>
      ) : (
        <div className="print:hidden space-y-3">
          {displayedRecords.map((rec) => {
            const displayName = getResignationDisplayName(rec, lang);
            const deadlineInfo = assessResignationDeadline(
              rec.paperworkDeadline,
              rec.paperworkStatus,
              lang
            );
            const isUnconfirmedDate = hasUnconfirmedResignationDate(rec);
            const isSyncing = Boolean(syncingCalendarIds[rec.id]);
            const hasCalendarLink = Boolean(rec.googleCalendarEventId);
            const currentNat = normalizeResignationNationality(rec.nationality);
            const isCustomNat = !RESIGNATION_NATIONALITIES.includes(
              currentNat as (typeof RESIGNATION_NATIONALITIES)[number]
            );
            const suggestedNat = suggestNationalityFromName(rec.fullName);
            const showNatSuggestion =
              Boolean(suggestedNat) &&
              ((currentNat === '国籍不明' && suggestedNat !== null) ||
                (currentNat === 'ベトナム' &&
                  suggestedNat !== 'ベトナム' &&
                  !rec.manualProtectedFields?.includes('nationality')));
            const isProtected =
              Boolean(rec.gasProtected) ||
              Boolean(rec.manualProtectedFields && rec.manualProtectedFields.length > 0);

            const urgencyClass =
              deadlineInfo.urgency === 'overdue' || deadlineInfo.urgency === 'urgent3'
                ? 'border-rose-200 bg-rose-50 text-rose-700'
                : deadlineInfo.urgency === 'warn7'
                ? 'border-amber-300 bg-amber-50 text-amber-800'
                : deadlineInfo.urgency === 'done'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-700'
                : 'border-[#E2E8F0] bg-slate-100 text-[#475569]';

            const matchedCandidate = findMatchingCandidateForResignation(rec, candidates);
            const matchedCompany = findMatchingCompanyMaster(rec.previousCompany, companyMasters);
            const isSelected312 = selectedIdsFor312.includes(rec.id);
            const needsForm34 = requiresForm34ForReason(rec.resignationReasonCode);
            const visaAlert = assessVisaExpiryForResignation(rec.visaExpiry, lang);
            const resolvedJobCategory =
              rec.jobCategory || mapIndustryToDefaultJobCategory(rec.industry || '');
            const resolvedSupportEndDate = rec.supportEndDate || rec.resignationDate || '';
            const turnoverReason =
              rec.turnoverReasonCategory || inferTurnoverReasonCategory(rec);
            const exitDocsStatus = assessPostResignationExitDocs(rec);

            return (
              <div
                key={rec.id}
                className={`rounded-xl border bg-white p-4 shadow-[0_1px_3px_rgba(0,0,0,0.05)] transition ${
                  isSelected312
                    ? 'border-emerald-400 ring-1 ring-emerald-300'
                    : 'border-[#E2E8F0] hover:border-[#CBD5E1]'
                }`}
              >
                <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between">
                  <div className="space-y-2">
                    <div className="flex flex-wrap items-center gap-2">
                      <input
                        type="checkbox"
                        checked={isSelected312}
                        aria-label={`Select ${displayName} for 3-1-2`}
                        onChange={(e) =>
                          setSelectedIdsFor312((prev) =>
                            e.target.checked
                              ? Array.from(new Set([...prev, rec.id]))
                              : prev.filter((id) => id !== rec.id)
                          )
                        }
                        className="h-3.5 w-3.5 accent-[#16A34A] cursor-pointer"
                      />
                      {rec.managementCode && (
                        <span className="rounded border border-slate-300 bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] font-bold text-[#334155]">
                          {rec.managementCode}
                        </span>
                      )}
                      <h3 className="text-sm font-bold text-[#0F172A]">{displayName}</h3>
                      {matchedCandidate ? (
                        <button
                          type="button"
                          onClick={() => onOpenCandidateProfile?.(matchedCandidate)}
                          className="inline-flex items-center gap-1 rounded border border-emerald-300 bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-800 hover:bg-emerald-100 cursor-pointer"
                          title={
                            lang === 'jp'
                              ? '求職者一覧と自動照合済 — クリックで詳細を開く'
                              : 'Đã khớp với Ứng viên trong CRM — bấm để xem hồ sơ'
                          }
                        >
                          ✅ 履歴書登録済
                        </button>
                      ) : (
                        <span className="inline-flex items-center gap-1.5">
                          <span className="rounded border border-slate-200 bg-slate-100 px-1.5 py-0.5 text-[10px] font-semibold text-slate-600">
                            📝 履歴書未作成
                          </span>
                          {onCreateRirekishoFromResignation && (
                            <button
                              type="button"
                              onClick={() => onCreateRirekishoFromResignation(rec)}
                              className="rounded border border-sky-300 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
                            >
                              [+ 履歴書作成へ]
                            </button>
                          )}
                        </span>
                      )}
                      <select
                        aria-label={c.natAria(displayName)}
                        value={currentNat}
                        onChange={(e) =>
                          void handleQuickNationalityChange(rec, e.target.value)
                        }
                        className={`rounded border px-2 py-0.5 text-[11px] font-semibold focus:border-[#16A34A] focus:outline-none ${
                          currentNat === '国籍不明'
                            ? 'border-amber-300 bg-amber-50 text-amber-800'
                            : 'border-[#CBD5E1] bg-[#F8FAFC] text-[#0F172A]'
                        }`}
                      >
                        {isCustomNat && <option value={currentNat}>{currentNat}</option>}
                        {RESIGNATION_NATIONALITIES.map((nat) => (
                          <option key={nat} value={nat}>
                            {nat === '国籍不明' ? c.unknownNatShort : nat}
                          </option>
                        ))}
                      </select>
                      {showNatSuggestion && suggestedNat && (
                        <button
                          type="button"
                          onClick={() => void handleQuickNationalityChange(rec, suggestedNat)}
                          title={c.suggestNatTitle}
                          className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-700 hover:bg-sky-100 cursor-pointer"
                        >
                          <Sparkles className="h-2.5 w-2.5" aria-hidden="true" />
                          {c.suggestNatBtn(suggestedNat)}
                        </button>
                      )}
                      {rec.jlpt && (
                        <span className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[11px] font-semibold text-emerald-700">
                          {rec.jlpt}
                        </span>
                      )}
                      {rec.residenceCardNumber && (
                        <span
                          title={lang === 'jp' ? '在留カード番号' : 'Số Thẻ ngoại kiều'}
                          className="inline-flex items-center gap-1 rounded border border-slate-300 bg-slate-50 px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#0F172A]"
                        >
                          🪪 {rec.residenceCardNumber}
                        </span>
                      )}
                      {visaAlert.label && (
                        <span
                          className={`inline-flex items-center gap-1 rounded border px-1.5 py-0.5 font-mono text-[10px] font-semibold tabular-nums ${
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
                      {isProtected && (
                        <span
                          title={c.gasProtectedTitle(
                            (rec.manualProtectedFields || ['nationality']).join(', ')
                          )}
                          className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700"
                        >
                          <Lock className="h-2.5 w-2.5" aria-hidden="true" />
                          {c.gasProtectedBadge}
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
                      {needsForm34 && (
                        <span className="inline-flex items-center gap-1 rounded border border-rose-300 bg-rose-50 px-2 py-0.5 text-[10px] font-bold text-rose-700">
                          ⚠️ 第3-4号（受入れ困難届）も必要
                        </span>
                      )}
                      {isUnconfirmedDate && (
                        <span className="inline-flex items-center gap-1 rounded border border-orange-300 bg-orange-50 px-2 py-0.5 text-[10px] font-semibold text-orange-800">
                          {rec.resignationDateRaw
                            ? `⚠️ 退職日未確定・要確認 (${rec.resignationDateRaw})`
                            : '⚠️ 退職日未確定・要確認'}
                        </span>
                      )}
                    </div>

                    <div className="grid grid-cols-1 gap-x-4 gap-y-1 text-xs text-[#475569] sm:grid-cols-2">
                      <div>
                        <span className="text-[#64748B]">{c.prevCompanyLabel} </span>
                        <span className="font-semibold text-[#0F172A]">
                          {getResignationCompanyLabel(rec.previousCompany, lang)}
                        </span>
                        {matchedCompany && (
                          <span className="ml-1.5 rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700">
                            🏢 {matchedCompany.companyName}
                          </span>
                        )}
                      </div>
                      <div>
                        <span className="text-[#64748B]">{c.resigDateLabel} </span>
                        <span className="font-semibold text-[#0F172A] tabular-nums">
                          {rec.resignationDate || rec.resignationDateRaw || c.unset}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">{c.deadlineLabel} </span>
                        <span className="font-semibold text-amber-700 tabular-nums">
                          {rec.paperworkDeadline || c.noDeadline}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">{c.contactIndLabel} </span>
                        <span className="text-[#0F172A]">
                          {[
                            rec.phone,
                            rec.fbName,
                            rec.industry,
                            rec.recruitmentCategory ? `区分:${rec.recruitmentCategory}` : '',
                            rec.supportStaff ? `担当:${rec.supportStaff}` : '',
                          ]
                            .filter(Boolean)
                            .join(' • ') || c.unset}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">
                          {lang === 'jp' ? '生年月日 / 性別:' : 'Ngày sinh / Giới tính:'}{' '}
                        </span>
                        <span className="text-[#0F172A] tabular-nums">
                          {[rec.birthDate, rec.gender].filter(Boolean).join(' / ') || c.unset}
                        </span>
                      </div>
                      <div>
                        <span className="text-[#64748B]">
                          {lang === 'jp' ? '業務区分 / 届出:' : 'Nghiệp vụ / Hình thức nộp:'}{' '}
                        </span>
                        <span className="text-[#0F172A]">
                          {[resolvedJobCategory, rec.submissionMethod || '電子申請']
                            .filter(Boolean)
                            .join(' · ')}
                        </span>
                      </div>
                      {resolvedSupportEndDate && (
                        <div>
                          <span className="text-[#64748B]">
                            {lang === 'jp' ? '支援委託終了日:' : 'Kết thúc ủy thác hỗ trợ:'}{' '}
                          </span>
                          <span className="font-mono text-[#0F172A] tabular-nums">
                            {resolvedSupportEndDate}
                          </span>
                        </div>
                      )}
                      <div>
                        <span className="text-[#64748B]">
                          {lang === 'jp' ? '終了事由(入管):' : 'Lý do nghỉ (Nyukan):'}{' '}
                        </span>
                        <span className="text-[#0F172A]">
                          {rec.resignationReasonCode || DEFAULT_NYUKAN_REASON_CODE}
                        </span>
                      </div>
                      {(() => {
                        const resolvedTenureMonths =
                          rec.joinDate
                            ? calculateTenureMonthsBetweenYmd(
                                rec.joinDate,
                                rec.lastWorkDate || rec.resignationDate
                              ) ?? rec.tenureMonths
                            : rec.tenureMonths;
                        if (
                          !rec.joinDate &&
                          resolvedTenureMonths === undefined &&
                          !rec.lastWorkDate &&
                          typeof rec.paidLeaveDays !== 'number' &&
                          !rec.dormitoryMoveOutDate
                        ) {
                          return null;
                        }
                        return (
                          <div className="sm:col-span-2 flex flex-wrap items-center gap-x-4 gap-y-1 rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1.5 text-[11px]">
                            {rec.joinDate && (
                              <span className="font-mono tabular-nums">
                                <strong className="text-[#475569]">
                                  {lang === 'jp' ? '入社日:' : 'Ngày vào cty:'}
                                </strong>{' '}
                                {rec.joinDate}
                              </span>
                            )}
                            {typeof resolvedTenureMonths === 'number' && (
                              <span
                                className={`font-mono font-semibold tabular-nums ${
                                  resolvedTenureMonths < 6
                                    ? 'text-rose-700'
                                    : 'text-[#0F172A]'
                                }`}
                              >
                                <strong className="text-[#475569]">
                                  {lang === 'jp' ? '勤続:' : 'Thâm niên:'}
                                </strong>{' '}
                                {resolvedTenureMonths}
                                {lang === 'jp' ? 'ヶ月' : ' tháng'}
                                {resolvedTenureMonths < 6
                                  ? lang === 'jp'
                                    ? ' (6ヶ月未満早期)'
                                    : ' (<6 tháng)'
                                  : ''}
                              </span>
                            )}
                            {rec.lastWorkDate && (
                              <span className="font-mono tabular-nums">
                                <strong className="text-[#475569]">
                                  {lang === 'jp' ? '最終出社:' : 'Làm cuối:'}
                                </strong>{' '}
                                {rec.lastWorkDate}
                              </span>
                            )}
                            {typeof rec.paidLeaveDays === 'number' && (
                              <span className="font-mono tabular-nums">
                                <strong className="text-[#475569]">
                                  {lang === 'jp' ? '有給残:' : 'Yukyu:'}
                                </strong>{' '}
                                {rec.paidLeaveDays}
                                {lang === 'jp' ? '日' : ' ngày'}
                              </span>
                            )}
                            {rec.dormitoryMoveOutDate && (
                              <span className="font-mono tabular-nums">
                                <strong className="text-[#475569]">
                                  {lang === 'jp' ? '寮退去:' : 'Ra KTX:'}
                                </strong>{' '}
                                {rec.dormitoryMoveOutDate}
                              </span>
                            )}
                          </div>
                        );
                      })()}
                      <div className="sm:col-span-2 flex flex-wrap items-center gap-2">
                        <span className="text-[#64748B]">
                          {lang === 'jp' ? '離職理由分析:' : 'Phân loại lý do nghỉ:'}
                        </span>
                        <select
                          aria-label={lang === 'jp' ? '離職理由カテゴリ' : 'Phân loại lý do nghỉ'}
                          value={turnoverReason}
                          onChange={(e) => {
                            const nextReason = e.target.value as ResignationTurnoverReasonCategory;
                            const updated = applyManualProtectionOnResignationSave(rec, {
                              ...rec,
                              turnoverReasonCategory: nextReason,
                              updatedAt: new Date().toISOString(),
                            });
                            void onSaveRecord(updated, false);
                          }}
                          className="rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-[11px] font-semibold text-[#0F172A] cursor-pointer"
                        >
                          {RESIGNATION_TURNOVER_REASONS.map((opt) => (
                            <option key={opt.key} value={opt.key}>
                              {getTurnoverReasonLabel(opt.key, lang)}
                            </option>
                          ))}
                        </select>
                      </div>
                      {rec.address && (
                        <div className="sm:col-span-2">
                          <span className="text-[#64748B]">
                            {lang === 'jp' ? '住居地:' : 'Địa chỉ (在留カード):'}{' '}
                          </span>
                          <span className="text-[#0F172A]">{rec.address}</span>
                        </div>
                      )}
                    </div>

                    {/* POST-RESIGNATION 4-DOCUMENTS CHECKLIST */}
                    <div
                      className={`rounded-lg border p-2.5 text-xs ${
                        exitDocsStatus.isReminderWindow
                          ? 'border-amber-300 bg-amber-50/70'
                          : exitDocsStatus.completedCount === exitDocsStatus.totalCount
                          ? 'border-emerald-200 bg-emerald-50/40'
                          : 'border-[#E2E8F0] bg-[#F8FAFC]'
                      }`}
                    >
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <div className="flex flex-wrap items-center gap-2">
                          <span className="text-[11px] font-bold text-[#0F172A]">
                            {lang === 'jp'
                              ? `📄 退職後必要書類チェック（${exitDocsStatus.completedCount}/${exitDocsStatus.totalCount}）`
                              : `📄 4 giấy tờ sau nghỉ việc (${exitDocsStatus.completedCount}/${exitDocsStatus.totalCount})`}
                          </span>
                          {exitDocsStatus.isReminderWindow && (
                            <span className="rounded border border-rose-300 bg-rose-50 px-1.5 py-0.5 text-[10px] font-bold text-rose-700 tabular-nums">
                              {lang === 'jp'
                                ? `⏰ 退職から${exitDocsStatus.daysSinceResig ?? 0}日経過・未回収あり`
                                : `⏰ Đã ${exitDocsStatus.daysSinceResig ?? 0} ngày sau nghỉ · Còn thiếu`}
                            </span>
                          )}
                        </div>
                        <button
                          type="button"
                          onClick={async () => {
                            await copyTextSafely(exitDocsStatus.workerGuidanceMsg);
                            onNotify(
                              lang === 'jp'
                                ? '📋 退職後4書類の案内文（日越）をコピーしました'
                                : '📋 Đã copy tin nhắn hướng dẫn 4 giấy tờ (Việt + Nhật)',
                              'success'
                            );
                          }}
                          className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-0.5 text-[10px] font-semibold text-[#334155] hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                        >
                          <Copy className="h-3 w-3" aria-hidden="true" />
                          {lang === 'jp' ? '4書類案内コピー' : 'Copy nhắc 4 giấy tờ'}
                        </button>
                      </div>
                      <div className="mt-2 grid grid-cols-1 gap-1.5 sm:grid-cols-2">
                        {RESIGNATION_EXIT_DOC_ITEMS.map((doc) => {
                          const checked = Boolean(rec.exitDocsChecklist?.[doc.key]);
                          return (
                            <label
                              key={doc.key}
                              className="inline-flex items-center gap-1.5 text-[11px] text-[#334155] cursor-pointer"
                            >
                              <input
                                type="checkbox"
                                checked={checked}
                                onChange={(e) => {
                                  const nextChecklist: Partial<Record<ResignationExitDocKey, boolean>> = {
                                    ...(rec.exitDocsChecklist || {}),
                                    [doc.key]: e.target.checked,
                                  };
                                  const updated = applyManualProtectionOnResignationSave(rec, {
                                    ...rec,
                                    exitDocsChecklist: nextChecklist,
                                    updatedAt: new Date().toISOString(),
                                  });
                                  void onSaveRecord(updated, false);
                                }}
                                className="h-3.5 w-3.5 accent-[#16A34A] cursor-pointer"
                              />
                              <span className={checked ? 'line-through text-[#64748B]' : 'font-medium text-[#0F172A]'}>
                                {lang === 'jp' ? doc.labelJa : doc.labelVi}
                              </span>
                            </label>
                          );
                        })}
                      </div>
                    </div>

                    {rec.lifecycleTimeline && rec.lifecycleTimeline.length > 0 && (
                      <div className="rounded-lg border border-indigo-100 bg-indigo-50/40 p-2 text-[11px]">
                        <div className="font-bold text-indigo-900">
                          {lang === 'jp' ? '🧭 ライフサイクル履歴' : '🧭 Dòng thời gian hồ sơ'}
                        </div>
                        <div className="mt-1 space-y-0.5">
                          {rec.lifecycleTimeline.slice(0, 5).map((ev) => (
                            <div key={ev.id} className="flex flex-wrap items-center gap-1.5 text-[#334155]">
                              <span className="font-mono font-semibold text-[#0F172A] tabular-nums">
                                {ev.date}
                              </span>
                              <span className="font-semibold text-indigo-700">
                                {lang === 'jp' ? ev.titleJa : ev.titleVi}
                              </span>
                              {ev.detail && <span>· {ev.detail}</span>}
                            </div>
                          ))}
                        </div>
                      </div>
                    )}

                    {rec.handoverNotes && (
                      <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-2.5 text-xs text-[#334155]">
                        <span className="font-semibold text-[#64748B]">{c.handoverLabel} </span>
                        <span className="whitespace-pre-wrap">{rec.handoverNotes}</span>
                      </div>
                    )}

                    {rec.newJobNeed && (
                      <div className="rounded-lg border border-emerald-200 bg-emerald-50/60 p-2.5 text-xs text-emerald-900">
                        <span className="font-semibold text-emerald-700">{c.newJobLabel} </span>
                        <span className="whitespace-pre-wrap">{rec.newJobNeed}</span>
                      </div>
                    )}
                  </div>

                  {/* Right Action Controls */}
                  <div className="flex shrink-0 flex-col items-stretch gap-2 sm:w-56">
                    <select
                      value={rec.paperworkStatus}
                      onChange={(e) => onStatusChange(rec, e.target.value)}
                      className="rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-xs font-semibold text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                    >
                      {RESIGNATION_STATUSES.map((st) => (
                        <option key={st} value={st}>
                          {c.statusPrefix} {getResignationStatusLabel(st, lang)}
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
                        {hasCalendarLink ? c.updateCalBtn : c.syncCalBtn}
                      </button>

                      {isValidGoogleCalendarUrl(rec.googleCalendarEventLink) && (
                        <a
                          href={rec.googleCalendarEventLink}
                          target="_blank"
                          rel="noopener noreferrer"
                          title={c.openCalTitle}
                          className="inline-flex items-center justify-center rounded-lg border border-[#CBD5E1] bg-white p-1.5 text-[#475569] hover:bg-slate-50 hover:text-[#0F172A]"
                        >
                          <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                        </a>
                      )}
                    </div>

                    <button
                      type="button"
                      onClick={() => setReminderTarget(rec)}
                      className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-2.5 py-1.5 text-[11px] font-semibold text-amber-800 hover:bg-amber-100 cursor-pointer"
                    >
                      <MessageSquare className="h-3 w-3" aria-hidden="true" />
                      {c.createReminderBtn}
                    </button>

                    {isUnconfirmedDate && (
                      <button
                        type="button"
                        onClick={() => setDateConfirmTarget(rec)}
                        className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-orange-300 bg-orange-50 px-2.5 py-1.5 text-[11px] font-semibold text-orange-800 hover:bg-orange-100 cursor-pointer"
                      >
                        {c.askDateBtn}
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={() =>
                        setNyukanModalState({
                          isOpen: true,
                          mode: '3-1-2',
                          resignations: [rec],
                        })
                      }
                      className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-2.5 py-1.5 text-[11px] font-semibold text-indigo-800 hover:bg-indigo-100 cursor-pointer"
                    >
                      <FileText className="h-3 w-3" aria-hidden="true" />
                      {needsForm34 ? '📄 3-1-2号・3-4号作成' : '📄 3-1-2号作成'}
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        const compName = matchedCompany?.companyName || rec.previousCompany || '貴社';
                        const formLabel = needsForm34
                          ? '参考様式第3-1-2号・第3-4号'
                          : '参考様式第3-1-2号（雇用契約終了届）';
                        const msg = buildEigyoResignationShareMessage({
                          companyName: compName,
                          peopleNames: [rec.fullName],
                          resignationDate: rec.resignationDate,
                          formTypeLabel: formLabel,
                        });
                        setEigyoPreviewModal({
                          companyName: compName,
                          peopleNames: [rec.fullName],
                          formTypeLabel: formLabel,
                          initialText: msg,
                          text: msg,
                          activePresetId: 'nyukan_single',
                        });
                      }}
                      className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#334155] hover:bg-slate-50 cursor-pointer"
                    >
                      <Copy className="h-3 w-3" aria-hidden="true" />
                      {lang === 'jp' ? '📋 営業共有文コピー' : '📋 Copy tin báo Eigyo'}
                    </button>

                    <button
                      type="button"
                      onClick={() => onConvertToCandidate(rec)}
                      className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-2.5 py-1.5 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 cursor-pointer"
                    >
                      <UserPlus className="h-3 w-3" aria-hidden="true" />
                      {rec.convertedCandidateId ? c.convertedBtn : c.convertBtn}
                    </button>

                    {onTransferToContractChange && (
                      <button
                        type="button"
                        onClick={() => onTransferToContractChange(rec)}
                        className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-sky-200 bg-sky-50 px-2.5 py-1.5 text-[11px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
                      >
                        <ArrowRightLeft className="h-3 w-3" aria-hidden="true" />
                        🔄 契約変更管理へ移動
                      </button>
                    )}

                    <div className="flex items-center justify-end gap-1.5 pt-1">
                      <button
                        type="button"
                        onClick={() => openEditModal(rec)}
                        className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#334155] hover:bg-slate-50 cursor-pointer"
                      >
                        <Edit3 className="h-3 w-3" aria-hidden="true" />
                        {c.editBtn}
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteRecord(rec)}
                        className="inline-flex items-center gap-1 rounded border border-rose-200 bg-rose-50 px-2 py-1 text-[11px] font-semibold text-rose-700 hover:bg-rose-100 cursor-pointer"
                      >
                        <Trash2 className="h-3 w-3" aria-hidden="true" />
                        {c.deleteBtn}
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
                onClick={() => setVisibleLimit((prev) => prev + 25)}
                className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-4 py-2 text-xs font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
              >
                <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
                {lang === 'jp'
                  ? `もっと見る (+${Math.min(25, filteredRecords.length - displayedRecords.length)}件 / 残り${filteredRecords.length - displayedRecords.length}件)`
                  : `Xem thêm (+${Math.min(25, filteredRecords.length - displayedRecords.length)} / còn ${filteredRecords.length - displayedRecords.length})`}
              </button>
            </div>
          )}
        </div>
      )}

      {/* Add/Edit Resignation Modal */}
      {isModalOpen && (
        <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]">
          <div className="max-h-[90vh] w-full max-w-2xl overflow-y-auto rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-4 flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <h3 className="text-sm font-bold text-[#0F172A]">
                {editingRecord ? c.modalEditTitle : c.modalAddTitle}
              </h3>
              <button
                type="button"
                onClick={() => setIsModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 hover:text-[#0F172A] cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>

            <form onSubmit={handleSubmitForm} className="space-y-3 text-xs">
              {/* Residence Card AI OCR Banner */}
              <div
                onDragOver={(e) => {
                  e.preventDefault();
                  setIsDraggingResidenceCard(true);
                }}
                onDragLeave={() => setIsDraggingResidenceCard(false)}
                onDrop={(e) => {
                  e.preventDefault();
                  setIsDraggingResidenceCard(false);
                  const files = Array.from(e.dataTransfer.files || []);
                  if (files.length > 0) void handleResidenceCardUpload(files);
                }}
                className={`flex flex-wrap items-center justify-between gap-2 rounded-lg border border-dashed px-3 py-2.5 transition ${
                  isDraggingResidenceCard
                    ? 'border-[#16A34A] bg-emerald-50'
                    : 'border-sky-300 bg-sky-50/60'
                }`}
              >
                <div className="flex items-center gap-2 text-[#0F172A]">
                  <CreditCard className="h-4 w-4 text-sky-700 shrink-0" aria-hidden="true" />
                  <div>
                    <div className="font-semibold">
                      {lang === 'jp'
                        ? '在留カード（旧・新様式）＆指定書をドラッグ＆ドロップまたは複数選択で自動入力'
                        : 'Kéo thả hoặc chọn 1–nhiều ảnh / PDF Thẻ ngoại kiều (mẫu cũ & mới) + 指定書'}
                    </div>
                    <div className="text-[10px] text-[#64748B]">
                      {lang === 'jp'
                        ? '氏名・性別・生年月日・国籍・住居地・カード番号12桁・期限・指定書の受入企業名・分野まで一括抽出します'
                        : 'Tự động đọc Họ tên, Giới tính, Ngày sinh, Quốc tịch, Địa chỉ, Số thẻ 12 ký tự, Hạn thẻ + Công ty & Ngành trên 指定書'}
                    </div>
                  </div>
                </div>
                <input
                  ref={residenceCardInputRef}
                  type="file"
                  multiple
                  accept="image/*,.pdf"
                  onChange={(e) => {
                    const files = Array.from(e.target.files || []);
                    if (files.length > 0) void handleResidenceCardUpload(files);
                    e.target.value = '';
                  }}
                  className="hidden"
                />
                <button
                  type="button"
                  disabled={isReadingResidenceCard}
                  onClick={() => residenceCardInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-sky-300 bg-white px-3 py-1.5 text-[11px] font-semibold text-sky-800 hover:bg-sky-50 disabled:opacity-50 cursor-pointer"
                >
                  {isReadingResidenceCard ? (
                    <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                  ) : (
                    <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                  )}
                  🪪 在留カード・指定書から自動入力
                </button>
              </div>

              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">{c.nameLabel}</label>
                  <input
                    required
                    type="text"
                    value={formState.fullName}
                    onChange={(e) => setFormState((s) => ({ ...s, fullName: e.target.value }))}
                    placeholder={c.namePlaceholder}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">{c.natLabel}</label>
                  <select
                    value={normalizeResignationNationality(formState.nationality)}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, nationality: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  >
                    {formState.nationality &&
                      !RESIGNATION_NATIONALITIES.includes(
                        normalizeResignationNationality(
                          formState.nationality
                        ) as (typeof RESIGNATION_NATIONALITIES)[number]
                      ) && (
                        <option value={formState.nationality}>{formState.nationality}</option>
                      )}
                    {RESIGNATION_NATIONALITIES.map((nat) => (
                      <option key={nat} value={nat}>
                        {nat === '国籍不明' ? c.unknownNatOpt : nat}
                      </option>
                    ))}
                  </select>
                  {formState.nationality === 'その他' && (
                    <input
                      type="text"
                      value={customNationalityInput}
                      onChange={(e) => setCustomNationalityInput(e.target.value)}
                      placeholder={c.otherNatPlaceholder}
                      aria-label={c.otherNatInputLabel}
                      className="mt-1.5 w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-1.5 text-xs text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                    />
                  )}
                  {(() => {
                    const suggested = suggestNationalityFromName(formState.fullName);
                    const cur = normalizeResignationNationality(formState.nationality);
                    if (suggested && cur !== suggested && cur === '国籍不明') {
                      return (
                        <button
                          type="button"
                          onClick={() =>
                            setFormState((s) => ({ ...s, nationality: suggested }))
                          }
                          className="mt-1 inline-flex items-center gap-1 text-[11px] font-semibold text-sky-700 hover:text-sky-800 cursor-pointer"
                        >
                          <Sparkles className="h-3 w-3" aria-hidden="true" />
                          {c.suggestByNameBtn(suggested)}
                        </button>
                      );
                    }
                    return null;
                  })()}
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '性別' : 'Giới tính (性別)'}
                  </label>
                  <select
                    value={formState.gender || '男'}
                    onChange={(e) => setFormState((s) => ({ ...s, gender: e.target.value }))}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  >
                    <option value="男">男</option>
                    <option value="女">女</option>
                  </select>
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '生年月日 (YYYY-MM-DD)' : 'Ngày sinh (生年月日)'}
                  </label>
                  <input
                    type="date"
                    value={formState.birthDate || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, birthDate: e.target.value }))}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '在留カード番号（12桁）' : 'Số Thẻ ngoại kiều (在留カード番号 · 12 ký tự)'}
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
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono uppercase text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
                <div>
                  <div className="mb-1 flex items-center justify-between gap-2">
                    <label className="block font-semibold text-[#475569]">
                      {lang === 'jp' ? '在留期限 (YYYY-MM-DD)' : 'Hạn visa / lưu trú (在留期限)'}
                    </label>
                    {(() => {
                      const alert = assessVisaExpiryForResignation(formState.visaExpiry, lang);
                      if (!alert.label || alert.status === 'normal' || alert.status === 'none') {
                        return null;
                      }
                      return (
                        <span
                          className={`rounded border px-1.5 py-0.5 text-[10px] font-bold ${
                            alert.status === 'expired' || alert.status === 'critical'
                              ? 'border-rose-300 bg-rose-50 text-rose-700'
                              : 'border-amber-300 bg-amber-50 text-amber-800'
                          }`}
                        >
                          {alert.label}
                        </span>
                      );
                    })()}
                  </div>
                  <input
                    type="date"
                    value={formState.visaExpiry || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, visaExpiry: e.target.value }))}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>

                <div className="sm:col-span-2">
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '住居地（在留カード）' : 'Địa chỉ cư trú (住居地 trên Thẻ ngoại kiều)'}
                  </label>
                  <input
                    type="text"
                    value={formState.address || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, address: e.target.value }))}
                    placeholder="東京都新宿区..."
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>

                <div className="sm:col-span-2">
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {c.prevCompanyInputLabel}
                  </label>
                  <input
                    required
                    type="text"
                    value={formState.previousCompany}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, previousCompany: e.target.value }))
                    }
                    placeholder={c.prevCompanyPlaceholder}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '最終出社日' : 'Ngày đi làm cuối cùng'}
                  </label>
                  <input
                    type="date"
                    value={formState.lastWorkDate || ''}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, lastWorkDate: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 font-mono text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '有給休暇残日数 / 寮退去日' : 'Ngày Yukyu còn / Ngày trả phòng KTX'}
                  </label>
                  <div className="flex gap-2">
                    <input
                      type="number"
                      min={0}
                      max={60}
                      value={formState.paidLeaveDays ?? 0}
                      onChange={(e) =>
                        setFormState((s) => ({
                          ...s,
                          paidLeaveDays: Math.max(0, Math.round(Number(e.target.value) || 0)),
                        }))
                      }
                      className="w-20 rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2 py-2 font-mono text-[#0F172A] tabular-nums focus:border-[#16A34A] focus:bg-white focus:outline-none"
                    />
                    <input
                      type="date"
                      aria-label={lang === 'jp' ? '寮退去日' : 'Ngày trả phòng KTX'}
                      value={formState.dormitoryMoveOutDate || ''}
                      onChange={(e) =>
                        setFormState((s) => ({ ...s, dormitoryMoveOutDate: e.target.value }))
                      }
                      className="flex-1 rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-2 font-mono text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                    />
                  </div>
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {c.resigDateInputLabel}
                  </label>
                  <input
                    type="date"
                    value={formState.resignationDate}
                    onChange={(e) => {
                      const nextResig = e.target.value;
                      setFormState((s) => {
                        if (!nextResig) {
                          return {
                            ...s,
                            resignationDate: '',
                            paperworkDeadline: '',
                            supportEndDate: '',
                          };
                        }
                        const prevAuto = subtractDaysFromYmd(s.resignationDate, 3);
                        const shouldAutoFillDeadline =
                          !s.paperworkDeadline ||
                          s.paperworkDeadline === s.resignationDate ||
                          (prevAuto && s.paperworkDeadline === prevAuto);
                        const shouldAutoFillSupportEnd =
                          !s.supportEndDate || s.supportEndDate === s.resignationDate;
                        return {
                          ...s,
                          resignationDate: nextResig,
                          paperworkDeadline: shouldAutoFillDeadline
                            ? subtractDaysFromYmd(nextResig, 3)
                            : s.paperworkDeadline,
                          supportEndDate: shouldAutoFillSupportEnd ? nextResig : s.supportEndDate,
                        };
                      });
                    }}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
                <div>
                  <div className="mb-1 flex items-center justify-between gap-2">
                    <label className="block font-semibold text-[#475569]">
                      {c.deadlineInputLabel}
                    </label>
                    {formState.resignationDate && (
                      <button
                        type="button"
                        onClick={() =>
                          setFormState((s) => ({
                            ...s,
                            paperworkDeadline: subtractDaysFromYmd(s.resignationDate, 3),
                          }))
                        }
                        className="text-[10px] font-semibold text-[#16A34A] hover:underline cursor-pointer"
                      >
                        {c.calcMinus3Btn}
                      </button>
                    )}
                  </div>
                  <input
                    type="date"
                    value={formState.paperworkDeadline}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, paperworkDeadline: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                  {formState.resignationDate && (
                    <p className="mt-1 text-[10px] text-[#64748B]">
                      {c.autoDeadlineHint(subtractDaysFromYmd(formState.resignationDate, 3))}
                    </p>
                  )}
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {c.paperworkStatusLabel}
                  </label>
                  <select
                    value={formState.paperworkStatus}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, paperworkStatus: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  >
                    {RESIGNATION_STATUSES.map((st) => (
                      <option key={st} value={st}>
                        {getResignationStatusLabel(st, lang)}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">{c.indJlptLabel}</label>
                  <div className="flex gap-2">
                    <select
                      value={formState.industry || ''}
                      onChange={(e) => {
                        const nextInd = e.target.value;
                        setFormState((s) => {
                          const prevAutoCat = mapIndustryToDefaultJobCategory(s.industry || '');
                          const nextAutoCat = mapIndustryToDefaultJobCategory(nextInd);
                          const shouldUpdateCat =
                            !s.jobCategory || s.jobCategory === prevAutoCat;
                          return {
                            ...s,
                            industry: nextInd,
                            jobCategory: shouldUpdateCat ? nextAutoCat : s.jobCategory,
                          };
                        });
                      }}
                      className="flex-1 rounded-lg border border-[#CBD5E1] bg-white px-2 py-2 text-[#0F172A]"
                    >
                      <option value="">{c.selectIndOpt}</option>
                      {INDUSTRIES.map((ind) => (
                        <option key={ind} value={ind}>
                          {ind}
                        </option>
                      ))}
                    </select>
                    <select
                      value={formState.jlpt || 'N3'}
                      onChange={(e) =>
                        setFormState((s) => ({ ...s, jlpt: e.target.value }))
                      }
                      className="w-24 rounded-lg border border-[#CBD5E1] bg-white px-2 py-2 text-[#0F172A]"
                    >
                      {JLPT_LEVELS.map((j) => (
                        <option key={j} value={j}>
                          {j}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '業務区分（分野連動）' : 'Phân loại nghiệp vụ (業務区分)'}
                  </label>
                  <input
                    type="text"
                    list="resig-job-category-options"
                    value={formState.jobCategory || ''}
                    onChange={(e) =>
                      setFormState((s) => ({ ...s, jobCategory: e.target.value }))
                    }
                    placeholder="外食全般 / 身体介護等 / 建築物内部の清掃..."
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                  <datalist id="resig-job-category-options">
                    <option value="外食全般" />
                    <option value="建築物内部の清掃" />
                    <option value="身体介護等" />
                    <option value="宿泊サービス" />
                    <option value="飲食料品製造全般" />
                    <option value="土木" />
                    <option value="建築" />
                    <option value="ライフライン・設備" />
                  </datalist>
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '支援委託契約終了日 / 届出方法' : 'Ngày kết thúc ủy thác hỗ trợ / Hình thức nộp'}
                  </label>
                  <div className="flex gap-2">
                    <input
                      type="date"
                      aria-label={lang === 'jp' ? '支援委託契約終了日' : 'Ngày kết thúc ủy thác hỗ trợ'}
                      value={formState.supportEndDate || ''}
                      onChange={(e) =>
                        setFormState((s) => ({ ...s, supportEndDate: e.target.value }))
                      }
                      className="flex-1 rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-2 font-mono text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                    />
                    <select
                      aria-label={lang === 'jp' ? '届出方法' : 'Hình thức nộp'}
                      value={formState.submissionMethod || '電子申請'}
                      onChange={(e) =>
                        setFormState((s) => ({ ...s, submissionMethod: e.target.value }))
                      }
                      className="w-28 rounded-lg border border-[#CBD5E1] bg-white px-2 py-2 text-[#0F172A]"
                    >
                      {NYUKAN_SUBMISSION_METHODS.map((m) => (
                        <option key={m} value={m}>
                          {m}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
                <div className="sm:col-span-2">
                  <div className="mb-1 flex flex-wrap items-center justify-between gap-2">
                    <label className="block font-semibold text-[#475569]">
                      {lang === 'jp'
                        ? '雇用契約終了事由（入管標準コード）'
                        : 'Lý do kết thúc hợp đồng chuẩn Nyukan'}
                    </label>
                    {requiresForm34ForReason(formState.resignationReasonCode) && (
                      <span className="rounded border border-rose-300 bg-rose-50 px-2 py-0.5 text-[10px] font-bold text-rose-700">
                        ⚠️ 第3-4号（受入れ困難届）も必要
                      </span>
                    )}
                  </div>
                  <select
                    value={formState.resignationReasonCode || DEFAULT_NYUKAN_REASON_CODE}
                    onChange={(e) =>
                      setFormState((s) => ({
                        ...s,
                        resignationReasonCode: e.target.value,
                      }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  >
                    {NYUKAN_REASON_OPTIONS.map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="sm:col-span-2">
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {lang === 'jp' ? '離職理由カテゴリ（離職率分析用）' : 'Phân loại lý do nghỉ việc (Báo cáo phân tích)'}
                  </label>
                  <select
                    value={formState.turnoverReasonCategory || 'salary_shift'}
                    onChange={(e) =>
                      setFormState((s) => ({
                        ...s,
                        turnoverReasonCategory: e.target.value as ResignationTurnoverReasonCategory,
                      }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  >
                    {RESIGNATION_TURNOVER_REASONS.map((r) => (
                      <option key={r.key} value={r.key}>
                        {lang === 'jp' ? r.labelJa : r.labelVi}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">{c.phoneLabel}</label>
                  <input
                    type="text"
                    value={formState.phone || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, phone: e.target.value }))}
                    placeholder="080-xxxx-xxxx"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">{c.fbNameLabel}</label>
                  <input
                    type="text"
                    value={formState.fbName || ''}
                    onChange={(e) => setFormState((s) => ({ ...s, fbName: e.target.value }))}
                    placeholder={c.fbNamePlaceholder}
                    className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                  />
                </div>
              </div>

              <div>
                <div className="mb-1 flex items-center justify-between gap-2">
                  <label className="block font-semibold text-[#475569]">
                    {c.handoverNotesLabel}
                  </label>
                  {(() => {
                    const detected = extractResignationDateFromText(formState.handoverNotes);
                    if (detected && detected !== formState.resignationDate) {
                      return (
                        <button
                          type="button"
                          onClick={() =>
                            setFormState((s) => ({
                              ...s,
                              resignationDate: detected,
                              paperworkDeadline: subtractDaysFromYmd(detected, 3),
                            }))
                          }
                          className="inline-flex items-center gap-1 text-[10px] font-semibold text-sky-700 hover:underline cursor-pointer"
                        >
                          <Sparkles className="h-3 w-3" aria-hidden="true" />
                          {c.detectedDateBtn(detected, subtractDaysFromYmd(detected, 3))}
                        </button>
                      );
                    }
                    return null;
                  })()}
                </div>
                <textarea
                  rows={3}
                  value={formState.handoverNotes || ''}
                  onChange={(e) => {
                    const nextNotes = e.target.value;
                    const detected = extractResignationDateFromText(nextNotes);
                    setFormState((s) => {
                      const nextResig = !s.resignationDate && detected ? detected : s.resignationDate;
                      const nextDeadline =
                        !s.resignationDate &&
                        detected &&
                        (!s.paperworkDeadline || s.paperworkDeadline === detected)
                          ? subtractDaysFromYmd(detected, 3)
                          : s.paperworkDeadline;
                      return {
                        ...s,
                        handoverNotes: nextNotes,
                        resignationDate: nextResig,
                        paperworkDeadline: nextDeadline,
                      };
                    });
                  }}
                  placeholder={c.handoverPlaceholder}
                  className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>

              <div>
                <label className="mb-1 block font-semibold text-[#475569]">{c.newJobNeedLabel}</label>
                <textarea
                  rows={2}
                  value={formState.newJobNeed || ''}
                  onChange={(e) =>
                    setFormState((s) => ({ ...s, newJobNeed: e.target.value }))
                  }
                  placeholder={c.newJobPlaceholder}
                  className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
                />
              </div>

              <div className="flex justify-end gap-2 border-t border-[#E2E8F0] pt-3">
                <button
                  type="button"
                  onClick={() => setIsModalOpen(false)}
                  className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
                >
                  {c.cancelBtn}
                </button>
                <button
                  type="submit"
                  className="rounded-lg bg-[#16A34A] px-4 py-1.5 font-semibold text-white hover:bg-[#15803D] cursor-pointer"
                >
                  {c.saveSyncBtn}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Excel/CSV Preview Table Modal before Bulk Import */}
      {isImportModalOpen && (
        <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]">
          <div className="flex max-h-[88vh] w-full max-w-5xl flex-col rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <div>
                <h3 className="text-sm font-bold text-[#0F172A]">
                  {c.importTitle(importSheetName)}
                </h3>
                <p className="text-xs text-[#64748B]">{c.importDesc(importPreviewRows.length)}</p>
              </div>
              <button
                type="button"
                onClick={() => setIsImportModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>

            <div className="flex-1 overflow-auto rounded-lg border border-[#E2E8F0]">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 bg-[#F8FAFC] text-[#475569]">
                  <tr>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">#</th>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">{c.thName}</th>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">{c.thNat}</th>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">{c.thPrevComp}</th>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">{c.thResigDate}</th>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">{c.thDeadline}</th>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">{c.thStatus}</th>
                    <th className="border-b border-[#E2E8F0] px-2.5 py-2">{c.thNotes}</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#E2E8F0] text-[#0F172A]">
                  {importPreviewRows.map((row, idx) => {
                    const rowNat = normalizeResignationNationality(row.nationality);
                    return (
                      <tr key={row.id} className="hover:bg-slate-50">
                        <td className="px-2.5 py-2 text-[#64748B]">{row._rowIndex}</td>
                        <td className="px-2.5 py-2 font-semibold">{row.fullName}</td>
                        <td className="px-2.5 py-2">
                          <select
                            aria-label={`${c.thNat} ${row._rowIndex}`}
                            value={rowNat}
                            onChange={(e) => {
                              const nextNat = normalizeResignationNationality(e.target.value);
                              setImportPreviewRows((prev) =>
                                prev.map((item, i) =>
                                  i === idx
                                    ? {
                                        ...item,
                                        nationality: nextNat,
                                        manualProtectedFields: ['nationality'],
                                        gasProtected: true,
                                      }
                                    : item
                                )
                              );
                            }}
                            className={`rounded border px-1.5 py-1 text-[11px] font-medium focus:border-[#16A34A] focus:outline-none ${
                              rowNat === '国籍不明'
                                ? 'border-amber-300 bg-amber-50 text-amber-800'
                                : 'border-[#CBD5E1] bg-white text-[#0F172A]'
                            }`}
                          >
                            {RESIGNATION_NATIONALITIES.map((nat) => (
                              <option key={nat} value={nat}>
                                {nat === '国籍不明' ? c.unknownNatShort : nat}
                              </option>
                            ))}
                          </select>
                        </td>
                        <td className="px-2.5 py-2">{row.previousCompany}</td>
                        <td className="px-2.5 py-2 tabular-nums">{row.resignationDate || '-'}</td>
                        <td className="px-2.5 py-2 font-semibold text-amber-700 tabular-nums">
                          {row.paperworkDeadline || '-'}
                        </td>
                        <td className="px-2.5 py-2">{row.paperworkStatus}</td>
                        <td className="max-w-xs px-2.5 py-2 text-[11px] text-[#64748B]">
                          {[row.handoverNotes, row.newJobNeed, row._warning]
                            .filter(Boolean)
                            .join(' | ') || '-'}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <div className="mt-4 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setIsImportModalOpen(false)}
                className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
              >
                {c.closeBtn}
              </button>
              <button
                type="button"
                disabled={isImporting}
                onClick={handleConfirmImport}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
              >
                {isImporting && <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />}
                {c.confirmImportBtn(importPreviewRows.length)}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Reminder Message Modal */}
      {reminderTarget && reminderMsgs && (
        <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-xl rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <h3 className="text-sm font-bold text-[#0F172A]">
                {c.reminderTitle(getResignationDisplayName(reminderTarget, lang))}
              </h3>
              <button
                type="button"
                onClick={() => setReminderTarget(null)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
            <div className="space-y-3 text-xs">
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="mb-1.5 flex items-center justify-between">
                  <span className="font-semibold text-[#16A34A]">{c.viLabel}</span>
                  <button
                    type="button"
                    onClick={async () => {
                      await copyTextSafely(reminderMsgs.vi);
                      onNotify(c.notifyCopiedVi, 'success');
                    }}
                    className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-1 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 cursor-pointer"
                  >
                    <Copy className="h-3 w-3" aria-hidden="true" />
                    {c.copyBtn}
                  </button>
                </div>
                <p className="whitespace-pre-wrap text-[#0F172A]">{reminderMsgs.vi}</p>
              </div>
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="mb-1.5 flex items-center justify-between">
                  <span className="font-semibold text-sky-700">{c.jpLabel}</span>
                  <button
                    type="button"
                    onClick={async () => {
                      await copyTextSafely(reminderMsgs.jp);
                      onNotify(c.notifyCopiedJp, 'success');
                    }}
                    className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-2 py-1 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 cursor-pointer"
                  >
                    <Copy className="h-3 w-3" aria-hidden="true" />
                    {c.copyBtn}
                  </button>
                </div>
                <p className="whitespace-pre-wrap text-[#0F172A]">{reminderMsgs.jp}</p>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Confirm Resignation Date Modal */}
      {dateConfirmTarget && dateConfirmMsgs && (
        <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]">
          <div className="w-full max-w-xl rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <h3 className="text-sm font-bold text-[#0F172A]">
                {c.dateConfirmTitle(getResignationDisplayName(dateConfirmTarget, lang))}
              </h3>
              <button
                type="button"
                onClick={() => setDateConfirmTarget(null)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
            <div className="space-y-3 text-xs">
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="mb-1.5 flex items-center justify-between">
                  <span className="font-semibold text-[#16A34A]">{c.viLabel}</span>
                  <button
                    type="button"
                    onClick={async () => {
                      await copyTextSafely(dateConfirmMsgs.vi);
                      onNotify(c.notifyCopiedDateVi, 'success');
                    }}
                    className="inline-flex items-center gap-1 rounded border border-emerald-200 bg-emerald-50 px-2 py-1 text-[11px] font-semibold text-emerald-700 hover:bg-emerald-100 cursor-pointer"
                  >
                    <Copy className="h-3 w-3" aria-hidden="true" />
                    {c.copyBtn}
                  </button>
                </div>
                <p className="whitespace-pre-wrap text-[#0F172A]">{dateConfirmMsgs.vi}</p>
              </div>
              <div className="rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3">
                <div className="mb-1.5 flex items-center justify-between">
                  <span className="font-semibold text-sky-700">{c.jpLabel}</span>
                  <button
                    type="button"
                    onClick={async () => {
                      await copyTextSafely(dateConfirmMsgs.jp);
                      onNotify(c.notifyCopiedDateJp, 'success');
                    }}
                    className="inline-flex items-center gap-1 rounded border border-sky-200 bg-sky-50 px-2 py-1 text-[11px] font-semibold text-sky-700 hover:bg-sky-100 cursor-pointer"
                  >
                    <Copy className="h-3 w-3" aria-hidden="true" />
                    {c.copyBtn}
                  </button>
                </div>
                <p className="whitespace-pre-wrap text-[#0F172A]">{dateConfirmMsgs.jp}</p>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Printable A4 Landscape Table */}
      <div className="hidden print:block bg-white text-black">
        <div className="mb-3 flex items-baseline justify-between border-b-2 border-slate-800 pb-2">
          <h1 className="text-base font-bold">{c.printTitle}</h1>
          <span className="text-xs text-slate-700">
            {c.printMeta(filteredRecords.length, printDateStr)}
          </span>
        </div>
        <table className="w-full border-collapse text-[10px]">
          <thead>
            <tr className="bg-slate-100">
              <th className="border border-slate-400 px-1.5 py-1 text-left">#</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thName}</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thNat}</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thPrevComp}</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thInd}</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thResigDate}</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thDeadline}</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thStatus}</th>
              <th className="border border-slate-400 px-1.5 py-1 text-left">{c.thNotes}</th>
            </tr>
          </thead>
          <tbody>
            {filteredRecords.map((rec, idx) => (
              <tr key={rec.id}>
                <td className="border border-slate-300 px-1.5 py-1">{idx + 1}</td>
                <td className="border border-slate-300 px-1.5 py-1 font-semibold">
                  {getResignationDisplayName(rec, lang)}
                </td>
                <td className="border border-slate-300 px-1.5 py-1">
                  {normalizeResignationNationality(rec.nationality)}
                </td>
                <td className="border border-slate-300 px-1.5 py-1">
                  {getResignationCompanyLabel(rec.previousCompany, lang)}
                </td>
                <td className="border border-slate-300 px-1.5 py-1">{rec.industry || '-'}</td>
                <td className="border border-slate-300 px-1.5 py-1 tabular-nums">
                  {rec.resignationDate || '-'}
                </td>
                <td className="border border-slate-300 px-1.5 py-1 font-semibold tabular-nums">
                  {rec.paperworkDeadline || '-'}
                </td>
                <td className="border border-slate-300 px-1.5 py-1">
                  {getResignationStatusLabel(rec.paperworkStatus, lang)}
                </td>
                <td className="border border-slate-300 px-1.5 py-1">
                  {[rec.handoverNotes, rec.newJobNeed].filter(Boolean).join(' / ') || '-'}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Google Sheets Tab-Separated Paste Import Modal (Part 2) */}
      {isPasteSheetModalOpen && (
        <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
          <div className="flex max-h-[90vh] w-full max-w-5xl flex-col rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-3">
              <div>
                <h3 className="text-sm font-bold text-[#0F172A]">
                  📋 シートから一括貼付・取込（Google Sheets 退職者シート A〜O列対応）
                </h3>
                <p className="text-xs text-[#64748B]">
                  {lang === 'jp'
                    ? '管理番号 | 企業名 | 氏名 | 生年月日 | 入社日 | 退社日 | 区分(招/転) | 連絡先 | ... | メモ | 支援担当者 | RCメモ をコピーしてそのまま貼り付けてください。'
                    : 'Copy các dòng (A→O) từ Google Sheets 退職者 rồi Ctrl+V vào đây. Hệ thống tự lọc ngày nghỉ, gắn cờ "?", khớp hồ sơ Rirekisho và chỉ điền ô trống khi trùng.'}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setIsPasteSheetModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>

            <textarea
              rows={5}
              value={pasteSheetRawText}
              onChange={(e) => setPasteSheetRawText(e.target.value)}
              placeholder={
                '例:\nK-101\tRBH\tNGUYEN VAN A\t1998/05/12\t2024/04/01\t2026/11/30\t転\t080-1234-5678\t\t\t\t\t自己都合退職予定\t田中\t履歴書あり'
              }
              className="mb-3 w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] p-3 font-mono text-[11px] text-[#0F172A] focus:border-[#16A34A] focus:bg-white focus:outline-none"
            />

            {/* Date Filter Bar */}
            <div className="mb-3 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <label className="font-semibold text-[#475569]">
                  退職日フィルター（この日以降のみ取込）:
                </label>
                <input
                  type="date"
                  value={pasteMinDateFilter}
                  onChange={(e) => setPasteMinDateFilter(e.target.value)}
                  className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-xs"
                />
                {pasteMinDateFilter && (
                  <button
                    type="button"
                    onClick={() => setPasteMinDateFilter('')}
                    className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#475569] hover:bg-slate-100 cursor-pointer"
                  >
                    フィルター解除（全件）
                  </button>
                )}
                <label className="inline-flex items-center gap-1.5 text-[11px] font-medium text-[#334155] cursor-pointer">
                  <input
                    type="checkbox"
                    checked={pasteIncludeUnconfirmed}
                    onChange={(e) => setPasteIncludeUnconfirmed(e.target.checked)}
                  />
                  退社日が未確定（?・空欄）も含める
                </label>
              </div>
              <div className="text-[11px] font-semibold text-[#475569]">
                対象: <span className="text-[#16A34A]">{pasteParseResult.includedRows.length}件</span>
                {pasteParseResult.filteredOutBeforeDateCount > 0 && (
                  <span className="ml-2 text-slate-500">
                    （条件外除外: {pasteParseResult.filteredOutBeforeDateCount}件）
                  </span>
                )}
              </div>
            </div>

            <div className="flex-1 overflow-auto rounded-lg border border-[#E2E8F0]">
              <table className="w-full border-collapse text-left text-[11px]">
                <thead className="sticky top-0 bg-[#F8FAFC] text-[#475569]">
                  <tr>
                    <th className="border-b px-2.5 py-2">管理番号</th>
                    <th className="border-b px-2.5 py-2">企業名</th>
                    <th className="border-b px-2.5 py-2">氏名</th>
                    <th className="border-b px-2.5 py-2">生年月日 / 入社日</th>
                    <th className="border-b px-2.5 py-2">退社日</th>
                    <th className="border-b px-2.5 py-2">履歴書連携</th>
                    <th className="border-b px-2.5 py-2">取込方法</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#E2E8F0]">
                  {pasteParseResult.includedRows.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="px-4 py-6 text-center text-[#64748B]">
                        Google Sheetsの行を貼り付けるとここにプレビューが表示されます。
                      </td>
                    </tr>
                  ) : (
                    pasteParseResult.includedRows.map((row) => (
                      <tr key={`${row.rowNumber}_${row.record.fullName}`} className="hover:bg-slate-50">
                        <td className="px-2.5 py-1.5 font-mono">{row.record.managementCode || '-'}</td>
                        <td className="px-2.5 py-1.5">{row.record.previousCompany}</td>
                        <td className="px-2.5 py-1.5 font-semibold">{row.record.fullName}</td>
                        <td className="px-2.5 py-1.5 tabular-nums text-[#64748B]">
                          {[row.record.birthDate, row.record.joinDate].filter(Boolean).join(' / ') || '-'}
                        </td>
                        <td className="px-2.5 py-1.5">
                          {row.isUnconfirmedDate ? (
                            <span className="rounded border border-orange-300 bg-orange-50 px-1.5 py-0.5 text-[10px] font-semibold text-orange-800">
                              ⚠️ 退職日未確定・要確認 {row.record.resignationDateRaw ? `(${row.record.resignationDateRaw})` : ''}
                            </span>
                          ) : (
                            <span className="font-semibold tabular-nums">{row.record.resignationDate}</span>
                          )}
                        </td>
                        <td className="px-2.5 py-1.5">
                          {row.matchedCandidateId ? (
                            <span className="text-emerald-700 font-semibold">✅ 履歴書登録済</span>
                          ) : (
                            <span className="text-slate-500">📝 履歴書未作成</span>
                          )}
                        </td>
                        <td className="px-2.5 py-1.5">
                          {row.matchedExistingId ? (
                            <span className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-700">
                              重複：空欄のみ補完
                            </span>
                          ) : (
                            <span className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700">
                              新規追加
                            </span>
                          )}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>

            <div className="mt-4 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setIsPasteSheetModalOpen(false)}
                className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
              >
                {c.closeBtn}
              </button>
              <button
                type="button"
                disabled={pasteParseResult.includedRows.length === 0}
                onClick={() => void handleConfirmSheetPasteImport()}
                className="inline-flex items-center gap-1.5 rounded-lg bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
              >
                <ClipboardPaste className="h-3.5 w-3.5" aria-hidden="true" />
                {pasteParseResult.includedRows.length}件を取込実行（重複は安全マージ）
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Company Master & Support Org Modal (Part 3) */}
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

      {/* Nyukan 3-1-2号 / 3-1-1号 & 1-6別紙 Automated Generator Modal (Part 3 & 4) */}
      <NyukanPaperworkModal
        isOpen={nyukanModalState.isOpen}
        onClose={() => setNyukanModalState((s) => ({ ...s, isOpen: false }))}
        lang={lang}
        initialMode={nyukanModalState.mode}
        initialResignations={nyukanModalState.resignations}
        resignations={records}
        candidates={candidates}
        companies={companyMasters}
        supportOrgs={supportOrgs}
        onOpenCompanyMasterModal={() => setIsCompanyMasterOpen(true)}
        onMarkResignationComplete={onMarkResignationComplete}
        getIdToken={getIdToken}
        onNotify={onNotify}
      />

      {/* Eigyo Share Message Preview & AI Rewrite Modal */}
      {eigyoPreviewModal && (
        <EigyoMessagePreviewModal
          isOpen={Boolean(eigyoPreviewModal)}
          onClose={() => setEigyoPreviewModal(null)}
          modalTitle={
            lang === 'jp'
              ? `📨 営業共有メッセージ（プレビュー＆編集）`
              : `📨 Xem trước & Chỉnh sửa tin nhắn gửi Eigyo`
          }
          modalSubtitle={`${eigyoPreviewModal.companyName} — ${eigyoPreviewModal.peopleNames.join(', ')}`}
          value={eigyoPreviewModal.text}
          onChange={(nextText) =>
            setEigyoPreviewModal((prev) => (prev ? { ...prev, text: nextText } : prev))
          }
          initialText={eigyoPreviewModal.initialText}
          onReset={() =>
            setEigyoPreviewModal((prev) =>
              prev
                ? {
                    ...prev,
                    text: prev.initialText,
                    activePresetId: 'nyukan_single',
                  }
                : prev
            )
          }
          presets={[
            { id: 'nyukan_single', label: '📄 退職届（1名・標準）' },
            { id: 'nyukan_batch', label: '👥 複数名まとめ連絡' },
            { id: 'nyukan_change', label: '🏢 事業所変更' },
            { id: 'nyukan_urgent', label: '⚡ 至急・早め対応依頼' },
          ]}
          activePresetId={eigyoPreviewModal.activePresetId}
          onSelectPreset={(presetId) => {
            const typedId = presetId as NyukanEigyoPresetId;
            setEigyoPreviewModal((prev) => {
              if (!prev) return prev;
              const nextMsg = buildNyukanEigyoPresetMessage(typedId, {
                companyName: prev.companyName,
                peopleNames: prev.peopleNames,
                formTypeLabel: prev.formTypeLabel,
                currentText: prev.text,
              });
              return { ...prev, text: nextMsg, activePresetId: typedId };
            });
          }}
          contextType="nyukan"
          metadata={{
            companyName: eigyoPreviewModal.companyName,
            candidateName: eigyoPreviewModal.peopleNames[0],
            peopleCount: eigyoPreviewModal.peopleNames.length,
            formTypeLabel: eigyoPreviewModal.formTypeLabel,
          }}
          lang={lang}
          onNotify={onNotify}
        />
      )}

      {/* Nationality Audit Review Modal */}
      {natAuditModalOpen && (
        <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
          <div className="flex max-h-[85vh] w-full max-w-3xl flex-col rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <div>
                <h3 className="text-sm font-bold text-[#0F172A]">
                  🌐 {lang === 'jp' ? '国籍一括チェック・修正提案' : 'Kiểm tra & Đề xuất sửa Quốc tịch (退職者管理)'}
                </h3>
                <p className="text-xs text-[#64748B]">
                  {lang === 'jp'
                    ? `${natAuditItems.length}件の確認候補が見つかりました。チェックを入れた項目のみ更新されます。`
                    : `Tìm thấy ${natAuditItems.length} hồ sơ có thể sai/thiếu quốc tịch. Chỉ những dòng được chọn mới cập nhật.`}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setNatAuditModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
            <div className="flex-1 overflow-auto rounded-lg border border-[#E2E8F0]">
              <table className="w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 bg-[#F8FAFC] text-[#475569]">
                  <tr>
                    <th className="border-b px-2.5 py-2 w-10">適用</th>
                    <th className="border-b px-2.5 py-2">氏名</th>
                    <th className="border-b px-2.5 py-2">企業名</th>
                    <th className="border-b px-2.5 py-2">現在</th>
                    <th className="border-b px-2.5 py-2">修正案</th>
                    <th className="border-b px-2.5 py-2">根拠</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#E2E8F0]">
                  {natAuditItems.map((it) => (
                    <tr key={it.id} className="hover:bg-slate-50">
                      <td className="px-2.5 py-2 text-center">
                        <input
                          type="checkbox"
                          checked={Boolean(natAuditSelectedIds[it.id])}
                          onChange={(e) =>
                            setNatAuditSelectedIds((prev) => ({
                              ...prev,
                              [it.id]: e.target.checked,
                            }))
                          }
                          className="accent-[#16A34A]"
                        />
                      </td>
                      <td className="px-2.5 py-2 font-semibold">{it.fullName}</td>
                      <td className="px-2.5 py-2 text-[#475569]">{it.previousCompany}</td>
                      <td className="px-2.5 py-2 text-rose-700 font-medium">{it.currentNationality}</td>
                      <td className="px-2.5 py-2 text-emerald-700 font-bold">
                        {it.suggestedNationality}
                      </td>
                      <td className="px-2.5 py-2 text-[11px] text-[#64748B]">{it.reason}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="mt-4 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setNatAuditModalOpen(false)}
                className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
              >
                {c.cancelBtn}
              </button>
              <button
                type="button"
                onClick={() => void handleApplyNationalityAudit()}
                className="rounded-lg bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {lang === 'jp' ? '選択した変更を反映（GAS保護付）' : 'Áp dụng các dòng đã chọn'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Duplicate Resignation Check & Merge Modal */}
      {dupModalOpen && (
        <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
          <div className="flex max-h-[85vh] w-full max-w-3xl flex-col rounded-xl border border-[#E2E8F0] bg-white p-5 text-[#0F172A] shadow-2xl">
            <div className="mb-3 flex items-center justify-between border-b border-[#E2E8F0] pb-2.5">
              <div>
                <h3 className="text-sm font-bold text-[#0F172A]">
                  🔄 {lang === 'jp' ? '重複チェック・統合（退職者管理）' : 'Kiểm tra & Gộp hồ sơ trùng (退職者管理)'}
                </h3>
                <p className="text-xs text-[#64748B]">
                  {lang === 'jp'
                    ? `${dupGroups.length}組の重複候補が見つかりました。在留カード番号や手入力情報を優先保持して空欄のみ補完統合します。`
                    : `Tìm thấy ${dupGroups.length} nhóm trùng lặp. Dữ liệu đã nhập tay & số thẻ sẽ được ưu tiên giữ lại.`}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setDupModalOpen(false)}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
            <div className="flex-1 overflow-auto space-y-2">
              {dupGroups.map((g) => (
                <label
                  key={g.key}
                  className="flex items-start gap-2.5 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] p-3 text-xs cursor-pointer hover:bg-slate-50"
                >
                  <input
                    type="checkbox"
                    checked={Boolean(dupSelectedKeys[g.key])}
                    onChange={(e) =>
                      setDupSelectedKeys((prev) => ({ ...prev, [g.key]: e.target.checked }))
                    }
                    className="mt-0.5 accent-[#16A34A]"
                  />
                  <div className="space-y-1 flex-1">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="font-bold text-[#0F172A]">{g.primary.fullName}</span>
                      <span className="rounded border border-amber-300 bg-amber-50 px-1.5 py-0.5 text-[10px] font-semibold text-amber-800">
                        {g.reason}
                      </span>
                      <span className="text-[11px] text-[#64748B]">
                        統合後 1件（重複 {g.duplicates.length}件削除）
                      </span>
                    </div>
                    <div className="text-[11px] text-[#475569]">
                      主レコード：{g.primary.previousCompany} / 退職日:{' '}
                      {g.primary.resignationDate || '未定'} / ステータス:{' '}
                      {getResignationStatusLabel(g.primary.paperworkStatus, lang)}
                    </div>
                    <div className="text-[11px] text-[#64748B]">
                      統合対象：{g.duplicates.map((d) => `${d.fullName} (${d.previousCompany}, ${d.resignationDate || '未定'})`).join(' ・ ')}
                    </div>
                  </div>
                </label>
              ))}
            </div>
            <div className="mt-4 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setDupModalOpen(false)}
                className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
              >
                {c.cancelBtn}
              </button>
              <button
                type="button"
                onClick={() => void handleConfirmDuplicateMerge()}
                className="rounded-lg bg-[#16A34A] px-4 py-1.5 text-xs font-semibold text-white hover:bg-[#15803D] cursor-pointer"
              >
                {lang === 'jp' ? '選択した重複を統合する' : 'Gộp các nhóm đã chọn'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ONLINE BULK FILING (電子申請) PRE-EXPORT VALIDATION MODAL */}
      {onlineBulkModalOpen && onlineBulkAudit && (() => {
        const companyOptions = Array.from(
          new Set(onlineBulkAudit.exportable.map((item) => item.companyName))
        ).sort((a, b) => a.localeCompare(b, 'ja'));

        const visibleExportable = onlineBulkAudit.exportable.filter((item) => {
          if (onlineBulkCompanyFilter !== 'ALL' && item.companyName !== onlineBulkCompanyFilter) {
            return false;
          }
          return true;
        });

        const visibleExcludedIssues = onlineBulkAudit.excludedIssues.filter((ex) => {
          if (onlineBulkCompanyFilter !== 'ALL' && ex.companyName !== onlineBulkCompanyFilter) {
            return false;
          }
          return true;
        });

        const selectedToExport = visibleExportable.filter(
          (item) => onlineBulkSelectedIds[item.record.id]
        );
        const selectedCompanyGroups = groupOnlineBulkItemsByCompany(selectedToExport);
        const isSingleCompanySelected = selectedCompanyGroups.length === 1;
        const isMultiCompanySelected = selectedCompanyGroups.length > 1;
        const singleTargetCompanyName = isSingleCompanySelected
          ? selectedCompanyGroups[0].companyName
          : onlineBulkCompanyFilter !== 'ALL'
          ? onlineBulkCompanyFilter
          : undefined;

        const completedHiddenCount = onlineBulkAudit.skippedCompletedCount;

        const expectedFileName = buildOnlineBulkExportFileName(
          onlineBulkAudit.todayYmd,
          singleTargetCompanyName
        );
        const hasValidTemplate = Boolean(onlineBulkTemplateMeta && onlineBulkTemplateInfo);

        const handleConfirmOnlineExportSingle = async () => {
          if (!hasValidTemplate) {
            onNotify(
              lang === 'jp'
                ? '先に公式テンプレート「online taishoku.xlsx」を登録してください'
                : 'Vui lòng nạp file mẫu gốc「online taishoku.xlsx」trước khi xuất',
              'error'
            );
            return;
          }
          if (selectedToExport.length === 0) {
            onNotify(
              lang === 'jp'
                ? '出力対象者を1名以上選択してください'
                : 'Vui lòng chọn ít nhất 1 hồ sơ hợp lệ để xuất Excel',
              'error'
            );
            return;
          }
          if (isMultiCompanySelected) {
            onNotify(
              lang === 'jp'
                ? '複数企業の混在出力は禁止されています。1社に絞るか「🏢 企業ごとに分けてDL」を押してください。'
                : 'Không được trộn nhiều công ty vào chung 1 file. Vui lòng chọn 1 công ty hoặc bấm「🏢 企業ごとに分けてDL」.',
              'error'
            );
            return;
          }
          try {
            setIsExportingOnlineBulk(true);
            const fileName = await exportOnlineBulkFilingExcel({
              selectedItems: selectedToExport,
              todayYmd: onlineBulkAudit.todayYmd,
              reasonOverride: onlineBulkReasonOverride || undefined,
            });
            onNotify(
              lang === 'jp'
                ? `📥 出力完了（${selectedToExport.length}名）: ${fileName}`
                : `📥 Đã xuất file mẫu gốc (${selectedToExport.length} hồ sơ): ${fileName}`,
              'success'
            );
            setOnlineBulkModalOpen(false);
          } catch (err) {
            onNotify(
              `⚠️ Excel出力エラー: ${err instanceof Error ? err.message : 'Error'}`,
              'error'
            );
          } finally {
            setIsExportingOnlineBulk(false);
          }
        };

        const handleConfirmOnlineExportByCompany = async () => {
          if (!hasValidTemplate) {
            onNotify(
              lang === 'jp'
                ? '先に公式テンプレート「online taishoku.xlsx」を登録してください'
                : 'Vui lòng nạp file mẫu gốc「online taishoku.xlsx」trước khi xuất',
              'error'
            );
            return;
          }
          if (selectedToExport.length === 0) {
            onNotify(
              lang === 'jp'
                ? '出力対象者を1名以上選択してください'
                : 'Vui lòng chọn ít nhất 1 hồ sơ hợp lệ để xuất Excel',
              'error'
            );
            return;
          }
          try {
            setIsExportingOnlineBulk(true);
            const results = await exportOnlineBulkFilingByCompany({
              selectedItems: selectedToExport,
              todayYmd: onlineBulkAudit.todayYmd,
              reasonOverride: onlineBulkReasonOverride || undefined,
            });
            const namesSummary = results.map((r) => `${r.companyName}(${r.count}名)`).join('・');
            onNotify(
              lang === 'jp'
                ? `🏢 企業別ファイルを${results.length}件ダウンロードしました: ${namesSummary}`
                : `🏢 Đã tải riêng ${results.length} file theo từng công ty: ${namesSummary}`,
              'success'
            );
            setOnlineBulkModalOpen(false);
          } catch (err) {
            onNotify(
              `⚠️ 企業別出力エラー: ${err instanceof Error ? err.message : 'Error'}`,
              'error'
            );
          } finally {
            setIsExportingOnlineBulk(false);
          }
        };

        return (
          <div className="print:hidden fixed inset-0 z-[9999] flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
            <div className="flex max-h-[92vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-[#CBD5E1] bg-white text-xs text-[#0F172A] shadow-2xl">
              {/* Hidden file input for online taishoku.xlsx */}
              <input
                ref={onlineBulkTemplateInputRef}
                type="file"
                accept=".xlsx,.xlsm"
                onChange={(e) => void handleUploadOnlineBulkTemplateFile(e)}
                className="hidden"
              />

              {/* Header */}
              <div className="flex flex-wrap items-start justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5">
                <div>
                  <h3 className="text-base font-bold text-[#0F172A]">
                    📥 一括届出Excel出力 (オンライン・電子申請) — 事前チェック
                  </h3>
                  <p className="mt-0.5 text-[11px] text-[#475569]">
                    {lang === 'jp'
                      ? `公式テンプレート「online taishoku.xlsx」のシート「届出(一括)」21行目から直接流し込みます（全シート・結合・罫線・入力規則・C列VLOOKUP・マスタ100%保持）。出力ファイル名: ${expectedFileName}`
                      : `Đổ trực tiếp từ dòng 21 sheet「届出(一括)」của file mẫu gốc「online taishoku.xlsx」(giữ nguyên 100% sheet, merge, border, validation, master & công thức VLOOKUP cột C). Tên file: ${expectedFileName}`}
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setOnlineBulkModalOpen(false)}
                  className="inline-flex items-center gap-1 rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs font-semibold text-[#475569] hover:bg-slate-100 cursor-pointer"
                >
                  <X className="h-3.5 w-3.5" aria-hidden="true" />
                  {lang === 'jp' ? '閉じる' : 'Đóng'}
                </button>
              </div>

              {/* Body */}
              <div className="flex-1 space-y-4 overflow-y-auto p-5">
                {/* Template Status & Upload Bar (Strict: never generate fake fallback tables) */}
                <div
                  className={`flex flex-wrap items-center justify-between gap-3 rounded-xl border p-3 ${
                    hasValidTemplate
                      ? 'border-sky-200 bg-sky-50/70'
                      : 'border-amber-300 bg-amber-50'
                  }`}
                >
                  <div className="min-w-0 space-y-1">
                    <div className="flex flex-wrap items-center gap-2 font-bold text-[#0F172A]">
                      <span>
                        {hasValidTemplate
                          ? `📄 テンプレート登録済: ${onlineBulkTemplateMeta?.fileName}`
                          : '⚠️ 公式テンプレート「online taishoku.xlsx」が未登録です'}
                      </span>
                      {onlineBulkTemplateLoading && (
                        <Loader2 className="h-3.5 w-3.5 animate-spin text-sky-700" aria-hidden="true" />
                      )}
                    </div>
                    {hasValidTemplate && onlineBulkTemplateInfo ? (
                      <div className="flex flex-wrap items-center gap-x-3 gap-y-0.5 text-[11px] text-sky-900">
                        <span>シート: <b>{onlineBulkTemplateInfo.targetSheetName}</b>（21行目〜）</span>
                        <span>
                          全シート保持: <b>{onlineBulkTemplateInfo.sheetNames.length}枚</b>
                        </span>
                        <span>
                          C列VLOOKUP:{' '}
                          <b>{onlineBulkTemplateInfo.hasColCVlookup ? '✅ 検出・そのまま保持' : '原本をそのまま保持'}</b>
                        </span>
                        <span>
                          事由マスタ: <b>{onlineBulkTemplateInfo.reasonOptions.length}件</b>
                        </span>
                      </div>
                    ) : (
                      <p className="text-[11px] text-amber-900">
                        {lang === 'jp'
                          ? '独自表の作成やシート追加は行わないため、必ずお手元の「online taishoku.xlsx」（中長期在留者の受入れに関する届出(一括)(2026/06/04版)）を登録してください。一度登録すればブラウザに保存されます。'
                          : 'Hệ thống không tự kẻ bảng hoặc thêm sheet phụ. Vui lòng nạp file gốc「online taishoku.xlsx」(中長期在留者の受入れに関する届出(一括)(2026/06/04版)) một lần để lưu sẵn trên trình duyệt.'}
                      </p>
                    )}
                    {hasValidTemplate && onlineBulkTemplateInfo && onlineBulkTemplateInfo.reasonOptions.length > 0 && (
                      <div className="flex flex-wrap items-center gap-2 pt-1 text-[11px]">
                        <span className="font-semibold text-sky-900">
                          {lang === 'jp' ? 'B列（事由）指定:' : 'Cột B (事由):'}
                        </span>
                        <select
                          value={onlineBulkReasonOverride}
                          onChange={(e) => setOnlineBulkReasonOverride(e.target.value)}
                          className="rounded border border-sky-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-[#0F172A]"
                        >
                          <option value="">
                            {lang === 'jp' ? '各レコードから自動判定（マスタ一致）' : 'Tự động khớp từ hồ sơ (theo master)'}
                          </option>
                          {onlineBulkTemplateInfo.reasonOptions.map((opt) => (
                            <option key={opt} value={opt}>
                              {opt}
                            </option>
                          ))}
                        </select>
                      </div>
                    )}
                  </div>
                  <div className="flex shrink-0 items-center gap-1.5">
                    <button
                      type="button"
                      disabled={onlineBulkTemplateLoading}
                      onClick={() => onlineBulkTemplateInputRef.current?.click()}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-sky-300 bg-white px-3 py-1.5 text-[11px] font-bold text-sky-800 hover:bg-sky-100 disabled:opacity-50 cursor-pointer"
                    >
                      <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                      {hasValidTemplate
                        ? lang === 'jp'
                          ? 'テンプレート差し替え'
                          : 'Đổi file mẫu'
                        : lang === 'jp'
                        ? 'online taishoku.xlsx を登録'
                        : 'Nạp online taishoku.xlsx'}
                    </button>
                    {hasValidTemplate && (
                      <button
                        type="button"
                        title={lang === 'jp' ? '登録テンプレートを削除' : 'Xóa file mẫu đã lưu'}
                        onClick={async () => {
                          await removeSavedOnlineBulkTemplate();
                          setOnlineBulkTemplateMeta(null);
                          setOnlineBulkTemplateInfo(null);
                          setOnlineBulkReasonOverride('');
                        }}
                        className="rounded-lg border border-rose-200 bg-white p-1.5 text-rose-700 hover:bg-rose-50 cursor-pointer"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    )}
                  </div>
                </div>

                {/* Summary Strip */}
                <div className="grid grid-cols-2 gap-2.5 sm:grid-cols-4">
                  <div className="rounded-lg border border-emerald-200 bg-emerald-50 p-2.5">
                    <div className="text-[11px] font-semibold text-emerald-800">
                      ✅ {lang === 'jp' ? '出力可能（検証OK）' : 'Hợp lệ để xuất'}
                    </div>
                    <div className="mt-0.5 font-mono text-lg font-bold text-emerald-900">
                      {onlineBulkAudit.exportable.length}
                      <span className="ml-1 text-xs font-semibold">{lang === 'jp' ? '名' : 'người'}</span>
                    </div>
                  </div>
                  <div className="rounded-lg border border-rose-200 bg-rose-50 p-2.5">
                    <div className="text-[11px] font-semibold text-rose-800">
                      ⚠️ {lang === 'jp' ? '除外（エラー・不備）' : 'Loại trừ (Lỗi/Thiếu)'}
                    </div>
                    <div className="mt-0.5 font-mono text-lg font-bold text-rose-900">
                      {onlineBulkAudit.excludedIssues.length}
                      <span className="ml-1 text-xs font-semibold">{lang === 'jp' ? '名' : 'người'}</span>
                    </div>
                  </div>
                  <div className="rounded-lg border border-slate-200 bg-slate-50 p-2.5">
                    <div className="text-[11px] font-semibold text-slate-700">
                      📮 {lang === 'jp' ? '窓口・郵送（対象外）' : 'Không phải 電子申請'}
                    </div>
                    <div className="mt-0.5 font-mono text-lg font-bold text-slate-800">
                      {onlineBulkAudit.skippedNonOnline.length}
                      <span className="ml-1 text-xs font-semibold">{lang === 'jp' ? '名' : 'người'}</span>
                    </div>
                  </div>
                  <div className="rounded-lg border border-indigo-200 bg-indigo-50 p-2.5">
                    <div className="text-[11px] font-semibold text-indigo-800">
                      📥 {lang === 'jp' ? '今回の出力選択' : 'Đang chọn xuất'}
                    </div>
                    <div className="mt-0.5 font-mono text-lg font-bold text-indigo-900">
                      {selectedToExport.length}
                      <span className="ml-1 text-xs font-semibold">{lang === 'jp' ? '名' : 'người'}</span>
                    </div>
                  </div>
                </div>

                {/* Filter Bar */}
                <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2">
                  <div className="flex flex-wrap items-center gap-3">
                    <label className="inline-flex items-center gap-1.5 font-semibold text-[#334155] cursor-pointer">
                      <input
                        type="checkbox"
                        checked={onlineBulkIncludeCompleted}
                        onChange={(e) => {
                          const next = e.target.checked;
                          setOnlineBulkIncludeCompleted(next);
                          if (next) {
                            const withCompleted = evaluateResignationsForOnlineBulkExport({
                              records,
                              companyMasters,
                              supportOrgs,
                              includeCompleted: true,
                            });
                            setOnlineBulkSelectedIds((prev) => {
                              const copy = { ...prev };
                              withCompleted.exportable.forEach((it) => {
                                if (it.isCompleted && !(it.record.id in copy)) {
                                  copy[it.record.id] = true;
                                }
                              });
                              return copy;
                            });
                          }
                        }}
                        className="h-3.5 w-3.5 accent-indigo-600 cursor-pointer"
                      />
                      <span>
                        {lang === 'jp'
                          ? `手続完了済みも表示（${completedHiddenCount}名）`
                          : `手続完了済みも表示 (hồ sơ đã hoàn tất: ${completedHiddenCount})`}
                      </span>
                    </label>
                    <select
                      value={onlineBulkCompanyFilter}
                      onChange={(e) => setOnlineBulkCompanyFilter(e.target.value)}
                      className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#0F172A]"
                    >
                      <option value="ALL">
                        {lang === 'jp' ? '全企業（企業別に分割出力）' : 'Tất cả công ty (tách file theo công ty)'} ({onlineBulkAudit.exportable.length})
                      </option>
                      {companyOptions.map((cn) => (
                        <option key={cn} value={cn}>
                          {cn} ({onlineBulkAudit.exportable.filter((x) => x.companyName === cn).length})
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        const next: Record<string, boolean> = { ...onlineBulkSelectedIds };
                        visibleExportable.forEach((it) => {
                          next[it.record.id] = true;
                        });
                        setOnlineBulkSelectedIds(next);
                      }}
                      className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#334155] hover:bg-slate-100 cursor-pointer"
                    >
                      {lang === 'jp' ? '表示中を全選択' : 'Chọn tất cả'}
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        const next: Record<string, boolean> = { ...onlineBulkSelectedIds };
                        visibleExportable.forEach((it) => {
                          next[it.record.id] = false;
                        });
                        setOnlineBulkSelectedIds(next);
                      }}
                      className="rounded border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-semibold text-[#334155] hover:bg-slate-100 cursor-pointer"
                    >
                      {lang === 'jp' ? '選択解除' : 'Bỏ chọn'}
                    </button>
                  </div>
                </div>

                {/* Company separation notice when multiple companies are selected */}
                {isMultiCompanySelected && (
                  <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-[11px] text-amber-950">
                    <div>
                      <span className="font-bold">
                        ⚠️ {lang === 'jp'
                          ? `複数企業（${selectedCompanyGroups.length}社）が選択されています — 1ファイル混在は禁止`
                          : `Đang chọn ${selectedCompanyGroups.length} công ty — Cấm gộp chung 1 file`}
                      </span>
                      <div className="mt-1 flex flex-wrap gap-1.5">
                        {selectedCompanyGroups.map((g) => (
                          <span
                            key={g.companyName}
                            className="rounded border border-amber-300 bg-white px-2 py-0.5 text-[10px] font-semibold text-slate-800"
                          >
                            {g.companyName}: {g.items.length}名
                          </span>
                        ))}
                      </div>
                    </div>
                    <span className="font-semibold text-amber-900">
                      {lang === 'jp'
                        ? '右下の「🏢 企業ごとに分けてDL」で個別出力してください'
                        : 'Hãy bấm「🏢 企業ごとに分けてDL」để xuất từng file riêng'}
                    </span>
                  </div>
                )}

                {/* Section 1: Exportable OK List */}
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between">
                    <h4 className="font-bold text-emerald-900">
                      ✅ 出力対象一覧（電子申請・検証OK — Excelに出力されます：{visibleExportable.length}名）
                    </h4>
                  </div>
                  {visibleExportable.length === 0 ? (
                    <div className="rounded-lg border border-dashed border-emerald-300 bg-emerald-50/40 px-4 py-5 text-center text-[11px] text-emerald-800">
                      {lang === 'jp'
                        ? '条件に一致する出力可能なレコードはありません。下のエラー一覧を確認・修正してください（または「手続完了済みも表示」をオンにしてください）。'
                        : 'Không có hồ sơ hợp lệ nào khớp bộ lọc hiện tại. Vui lòng kiểm tra danh sách lỗi bên dưới (hoặc bật "Hiện cả hồ sơ đã hoàn tất").'}
                    </div>
                  ) : (
                    <div className="max-h-60 overflow-auto rounded-lg border border-emerald-200">
                      <table className="w-full min-w-[920px] border-collapse text-left text-[11px]">
                        <thead className="sticky top-0 bg-emerald-100/90 text-emerald-950">
                          <tr>
                            <th className="w-8 px-2 py-1.5 text-center">選</th>
                            <th className="px-2 py-1.5">氏名（O列英大文字）</th>
                            <th className="px-2 py-1.5">受入企業名（L列全角）</th>
                            <th className="px-2 py-1.5">番地等（AA列全角≤80）</th>
                            <th className="px-2 py-1.5 text-center">X列</th>
                            <th className="px-2 py-1.5">B列（事由）</th>
                            <th className="px-2 py-1.5">在留カード（AB列12桁）</th>
                            <th className="px-2 py-1.5">退職日（D/F/H）</th>
                            <th className="px-2 py-1.5 text-center">状態</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-emerald-100 bg-white">
                          {visibleExportable.map((item) => {
                            const checked = Boolean(onlineBulkSelectedIds[item.record.id]);
                            const parsed = parseOnlineBulkRowTblData(
                              item,
                              onlineBulkTemplateInfo?.reasonOptions || [],
                              onlineBulkReasonOverride || undefined
                            );
                            const colO = parsed?.colO || String(item.record.fullName || '').toUpperCase();
                            const colL = parsed?.colL || item.companyName;
                            const colAA = parsed?.colAA || '';
                            const aaLen = parsed?.meta.address.length ?? 0;
                            const aaTruncated = Boolean(parsed?.meta.address.truncated);
                            const aaPostalStripped = Boolean(parsed?.meta.address.postalPrefixStripped);
                            const colAB = parsed?.colAB || item.cardNumberNormalized;
                            const colB = parsed?.colB || '';
                            return (
                              <tr key={item.record.id} className="hover:bg-emerald-50/40">
                                <td className="px-2 py-1.5 text-center">
                                  <input
                                    type="checkbox"
                                    checked={checked}
                                    onChange={(e) =>
                                      setOnlineBulkSelectedIds((prev) => ({
                                        ...prev,
                                        [item.record.id]: e.target.checked,
                                      }))
                                    }
                                    className="h-3.5 w-3.5 accent-indigo-600 cursor-pointer"
                                  />
                                </td>
                                <td className="px-2 py-1.5 font-mono font-semibold text-[#0F172A]">
                                  {colO}
                                </td>
                                <td className="px-2 py-1.5 text-[#334155]">{colL}</td>
                                <td className="max-w-[230px] px-2 py-1.5 text-[#334155]">
                                  <div className="truncate" title={colAA}>
                                    {colAA}
                                  </div>
                                  <div className="mt-0.5 flex flex-wrap items-center gap-1 text-[10px]">
                                    <span className="font-mono text-slate-500">{aaLen}/80</span>
                                    {aaPostalStripped && (
                                      <span className="rounded bg-sky-100 px-1 py-0.5 font-semibold text-sky-800">
                                        〒除去済
                                      </span>
                                    )}
                                    {aaTruncated && (
                                      <span className="rounded bg-amber-100 px-1 py-0.5 font-bold text-amber-800">
                                        80文字切詰
                                      </span>
                                    )}
                                  </div>
                                </td>
                                <td className="px-2 py-1.5 text-center font-mono text-[10px] text-slate-400">
                                  空欄
                                </td>
                                <td className="px-2 py-1.5 text-[#334155]">{colB}</td>
                                <td className="px-2 py-1.5 font-mono text-[#0F172A]">
                                  {colAB}
                                </td>
                                <td className="px-2 py-1.5 whitespace-nowrap">
                                  <div className="font-mono text-indigo-800">{item.resignationDate}</div>
                                  {item.isVisaExpiringSoon && (
                                    <span className="rounded bg-amber-100 px-1 py-0.5 text-[10px] font-bold text-amber-800">
                                      在留期限 残{item.visaDaysLeft}日
                                    </span>
                                  )}
                                </td>
                                <td className="px-2 py-1.5 text-center">
                                  <span
                                    className={`rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                                      item.isCompleted
                                        ? 'bg-emerald-100 text-emerald-800'
                                        : 'bg-sky-100 text-sky-800'
                                    }`}
                                  >
                                    {getResignationStatusLabel(item.record.paperworkStatus, lang)}
                                  </span>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>

                {/* Section 2: Excluded Error/Warning List (UI ONLY — NOT EXPORTED) */}
                <div className="space-y-1.5 rounded-xl border border-rose-200 bg-rose-50/40 p-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <h4 className="font-bold text-rose-900">
                      ⚠️ エラー・警告一覧（UI確認専用・Excel出力ファイルには含まれません：{visibleExcludedIssues.length}名）
                    </h4>
                    <span className="rounded border border-rose-300 bg-white px-2 py-0.5 text-[10px] font-bold text-rose-700">
                      {lang === 'jp' ? '自動除外済み' : 'Đã tự động loại khỏi file xuất'}
                    </span>
                  </div>
                  {visibleExcludedIssues.length === 0 ? (
                    <div className="rounded bg-white/80 px-3 py-2 text-[11px] text-emerald-700 font-semibold">
                      🎉 {lang === 'jp' ? '対象レコードにエラー・不備はありません。' : 'Không có hồ sơ chưa hoàn tất nào bị lỗi hoặc thiếu thông tin.'}
                    </div>
                  ) : (
                    <div className="max-h-64 overflow-auto rounded-lg border border-rose-200 bg-white">
                      <table className="w-full min-w-[740px] border-collapse text-left text-[11px]">
                        <thead className="sticky top-0 bg-rose-100 text-rose-950">
                          <tr>
                            <th className="px-2 py-1.5">氏名</th>
                            <th className="px-2 py-1.5">受入企業名</th>
                            <th className="px-2 py-1.5">検出されたエラー・不足項目</th>
                            <th className="px-2 py-1.5 text-center">状態</th>
                            <th className="w-20 px-2 py-1.5 text-center">操作</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-rose-100">
                          {visibleExcludedIssues.map((ex) => (
                            <tr key={ex.record.id} className="hover:bg-rose-50/40">
                              <td className="px-2 py-1.5 font-semibold text-[#0F172A]">
                                {ex.record.fullName || '（氏名未入力）'}
                              </td>
                              <td className="px-2 py-1.5 text-[#334155]">{ex.companyName}</td>
                              <td className="px-2 py-1.5">
                                <div className="flex flex-wrap gap-1">
                                  {ex.reasons.map((rs) => (
                                    <span
                                      key={rs.key}
                                      title={rs.detail}
                                      className={`inline-flex items-center gap-1 rounded border px-1.5 py-0.5 text-[10px] font-bold ${
                                        rs.key === 'missing_resignation_date' ||
                                        rs.key === 'visa_expired'
                                          ? 'border-rose-300 bg-rose-100 text-rose-900'
                                          : 'border-amber-300 bg-amber-100 text-amber-900'
                                      }`}
                                    >
                                      {lang === 'jp' ? rs.labelJa : `${rs.labelJa} (${rs.labelVi})`}
                                      <span className="font-normal opacity-80">[{rs.detail}]</span>
                                    </span>
                                  ))}
                                </div>
                              </td>
                              <td className="px-2 py-1.5 text-center text-[10px] text-[#475569]">
                                {getResignationStatusLabel(ex.record.paperworkStatus, lang)}
                              </td>
                              <td className="px-2 py-1.5 text-center">
                                <button
                                  type="button"
                                  onClick={() => {
                                    setOnlineBulkModalOpen(false);
                                    openEditModal(ex.record);
                                  }}
                                  className="rounded border border-slate-300 bg-white px-2 py-0.5 text-[10px] font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
                                >
                                  ✏️ {lang === 'jp' ? '修正' : 'Sửa'}
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              </div>

              {/* Footer */}
              <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3">
                <span className="text-[11px] font-semibold text-rose-700">
                  ※ {lang === 'jp'
                    ? 'エラー・警告のレコードはExcelファイルに一切含まれません。'
                    : 'Hồ sơ lỗi/cảnh báo tuyệt đối KHÔNG được đưa vào file Excel xuất ra.'}
                </span>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setOnlineBulkModalOpen(false)}
                    className="rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-semibold text-[#475569] hover:bg-slate-50 cursor-pointer"
                  >
                    {c.cancelBtn}
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleConfirmOnlineExportByCompany()}
                    disabled={!hasValidTemplate || selectedToExport.length === 0 || isExportingOnlineBulk}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3.5 py-1.5 text-xs font-bold text-white hover:bg-emerald-700 disabled:opacity-50 cursor-pointer"
                  >
                    {isExportingOnlineBulk ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                    ) : (
                      <Building2 className="h-3.5 w-3.5" aria-hidden="true" />
                    )}
                    🏢 企業ごとに分けてDL ({selectedCompanyGroups.length}社 / {selectedToExport.length}名)
                  </button>
                  <button
                    type="button"
                    onClick={() => void handleConfirmOnlineExportSingle()}
                    disabled={
                      !hasValidTemplate ||
                      selectedToExport.length === 0 ||
                      !isSingleCompanySelected ||
                      isExportingOnlineBulk
                    }
                    title={
                      isMultiCompanySelected
                        ? lang === 'jp'
                          ? '複数企業の混在出力は禁止されています。1社に絞るか「🏢 企業ごとに分けてDL」を使用してください。'
                          : 'Không được trộn nhiều công ty vào chung 1 file.'
                        : expectedFileName
                    }
                    className="inline-flex items-center gap-1.5 rounded-lg bg-indigo-600 px-4 py-1.5 text-xs font-bold text-white hover:bg-indigo-700 disabled:opacity-50 cursor-pointer"
                  >
                    {isExportingOnlineBulk ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                    ) : (
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                    )}
                    📥 {isSingleCompanySelected
                      ? `${expectedFileName} (${selectedToExport.length}名)`
                      : lang === 'jp'
                      ? '1社選択時のみ単体出力可'
                      : 'Chọn 1 công ty để xuất đơn'}
                  </button>
                </div>
              </div>
            </div>
          </div>
        );
      })()}
    </div>
  );
};
