export type ChannelType = 'personal' | 'company' | 'line' | 'pt' | 'other' | 'school';

export type MainTabId =
  | 'all'
  | 'personal'
  | 'company'
  | 'line'
  | 'ptChannel'
  | 'other'
  | 'school'
  | 'mendan'
  | 'proposed'
  | 'resignation'
  | 'contract_change'
  | 'weekly_followup'
  | 'pt'
  | 'kyujin'
  | 'report';

export type CareFilterType =
  | 'all'
  | 'recent7'
  | 'scheduled'
  | 'recentMendan'
  | 'urgent'
  | 'declined';

export type ReplyScenario =
  | 'first_mendan'
  | 'recommend_job'
  | 'remind_interview'
  | 'followup_silent'
  | 'missing_info_request'
  | 'post_interview_followup'
  | 'other_company_accepted'
  | 'no_response_close'
  | 'open_search_followup'
  | 'proxy_referral'
  | 'screening_follow'
  | 'screening_passed_schedule'
  | 'rejected_alternative_jobs'
  | 'decline_smooth_followup'
  | 'naitei_visa_docs'
  | 'expand_conditions';

export type ContactChannelType = 'self' | 'friend_free' | 'third_party_paid' | 'pt_partner';
export type ReplyQueueStatus = 'replied' | 'unsent' | 'waiting_reply';

export type CandidateViewMode = 'list' | 'card';

export type ProposedGroupFilter =
  | 'in_progress'
  | 'naitei'
  | 'joined_handover'
  | 'failed'
  | 'jitai'
  | 'all';

export type PostNaiteiStage = 'docs_prep' | 'visa_pending' | 'visa_approved';

export type NaiteiSubFilter = 'all' | PostNaiteiStage | 'joined';

export type JitaiSubFilter =
  | 'all'
  | '他社内定・支援終了'
  | '辞退・終了（連絡不通）'
  | '内定辞退'
  | '選考中辞退'
  | '不合格'
  | '辞退・終了';

export interface Candidate {
  id: string;
  fbSenderId?: string;
  fbProfileUrl?: string;
  name: string;
  fbName?: string;
  furigana?: string;
  channel: ChannelType | string;
  schoolName?: string;
  graduationDate?: string;
  nationality?: string;
  gender?: string;
  genderInferred?: boolean;
  genderInferenceEvidence?: string;
  genderManuallyEdited?: boolean;
  age?: string;
  birthDate?: string;
  postalCode?: string;
  jlpt?: string;
  desiredIndustry?: string;
  desiredArea?: string;
  conversionGoal?: string;
  visaStatus?: string;
  visaExpiry?: string;
  residenceCardNumber?: string;
  previousCompany?: string;
  passedExam?: string;
  japanExperience?: string;
  salaryExpectation?: string;
  jobChangeReason?: string;
  negotiationLog?: string;
  startDate?: string;
  phone?: string;
  email?: string;
  address?: string;
  progressStatus?: string;
  proposedCompany?: string;
  proposalDate?: string;
  naiteiCompany?: string;
  expectedJoinDate?: string;
  visaSubmissionDeadline?: string;
  mendanDate?: string;
  mendanBookedDate?: string;
  interviewDate?: string;
  lastContactDate?: string;
  registeredDate?: string;
  firstContactDate?: string;
  contactAttemptCount?: number;
  declineReason?: string;
  memo?: string;
  nationalityManuallyEdited?: boolean;
  channelManuallyEdited?: boolean;
  manualProtectedFields?: string[];
  updatedAt?: string;
  googleCalendarEventId?: string;
  googleCalendarEventLink?: string;
  kintoneId?: string;
  ptPartnerName?: string;
  proposalHistory?: Array<{
    companyName: string;
    jobCode?: string;
    slotId?: string;
    industry?: string;
    area?: string;
    actionType?: 'sent' | 'proposed';
    date: string;
  }>;
  eigyoFollowUps?: EigyoFollowUpEntry[];
  savedRirekisho?: SavedRirekishoRecord;
  naiteiAcceptedDate?: string; // YYYY-MM-DD (内定応諾日)
  replyPersonalityInsight?: CandidateReplyInsight;
  movedToWeeklyFollowupId?: string;
  supportManagementType?: 'self_managed' | 'external_handover';
  handoverDate?: string;
  handoverTargetNote?: string;
  lifecycleTimeline?: LifecycleTimelineEvent[];
  contactChannelType?: ContactChannelType;
  proxyContactName?: string;
  referralFeeNote?: string;
  replyQueueStatus?: ReplyQueueStatus;
  sendAttemptCount?: number;
  lastSentAt?: string;
  resumeReminderDate?: string;
  autoDeclinedReason?: string;
  accountLostNote?: string;
  wasFreeJinzai?: boolean;
  freeJinzaiStartDate?: string;
  freeJinzaiConvertedDate?: string;
  freeJinzaiConvertedCompany?: string;
  freeJinzaiConversionOrigin?: 'existing_kyujin' | 'new_eigyo_kyujin';
  freeJinzaiStream?: 'reproposal' | 'eigyo_kaitaku';
  freeJinzaiStreamTag?: string;
  freeJinzaiReproposalSource?: FreeJinzaiReproposalSource;
  postNaiteiStage?: PostNaiteiStage;
  _isSchool?: boolean;
}

export type FreeJinzaiStreamType = 'reproposal' | 'eigyo_kaitaku';
export type FreeJinzaiReproposalSource = '別案件案内' | '旧求人再開確認';

export interface EigyoFollowUpEntry {
  id?: string;
  date: string; // YYYY-MM-DD
  time: string; // HH:MM
  company: string;
  note?: string;
}

export interface LifecycleTimelineEvent {
  id: string;
  date: string; // YYYY-MM-DD
  stage:
    | 'registered'
    | 'proposed'
    | 'naitei'
    | 'weekly_support'
    | 'mendan'
    | 'visa'
    | 'contract_change'
    | 'resignation'
    | 'reemployment';
  titleJa: string;
  titleVi: string;
  detail?: string;
}

export interface CandidateReplyInsight {
  analyzedAt: string;
  sourceMode: 'rules' | 'gemini';
  personalityTypeJa: string;
  personalityTypeVi: string;
  riskLevel: 'low' | 'medium' | 'high';
  criteria1SpeedPoliteness: {
    rating: 'high' | 'medium' | 'low';
    badgeJa: string;
    badgeVi: string;
    detailJa: string;
    detailVi: string;
  };
  criteria2Clarity: {
    rating: 'high' | 'medium' | 'low';
    badgeJa: string;
    badgeVi: string;
    detailJa: string;
    detailVi: string;
  };
  criteria3HesitationRisk: {
    rating: 'low' | 'medium' | 'high';
    badgeJa: string;
    badgeVi: string;
    detailJa: string;
    detailVi: string;
  };
  criteria4Advice: {
    approachJa: string;
    approachVi: string;
    suggestedReply: string;
  };
  rawSample?: string;
}

export type KpiMonthlyTargetMap = Record<string, number>;

export interface KpiEvaluationSettings {
  personalPoints: number; // 個人FB (default 2.0)
  referralPoints: number; // リファーラル (default 1.5)
  companySnsPtPoints: number; // 会社SNS・PT・日本語学校 (default 1.0)
  periodTargetPoints: number; // 通期目標ポイント (default 150)
  periodTargetNaitei: number; // 来期目標内定者数 (default 430)
}

export type KyujinEmploymentType =
  | 'Tokutei Ginou (特定技能)'
  | 'Nhân viên chính thức / Chuyển đổi visa (正社員・登用)'
  | 'Baito / Làm thêm (アルバイト・パート)'
  | string;

export interface KyujinSlot {
  slotId: string;
  sector?: string;
  industry?: string;
  employmentType?: KyujinEmploymentType;
  jobCode?: string;
  facilityName?: string;
  area?: string;
  shiftTime?: string;
  shiftType?: string;
  holidays?: string;
  overtimeHours?: string;
  salary?: string;
  nightShiftAllowance?: string;
  estimatedNetSalary?: string;
  annualSalary?: string;
  hourlyWage?: string;
  commuteAllowance?: string;
  shiftsPerWeek?: string;
  bonus?: string;
  bonusDetail?: string;
  salaryRaise?: string;
  movingAllowance?: string;
  mealSupport?: string;
  minJlpt?: string;
  housingSupport?: string;
  recruitmentStatus?: string;
  recruitCount?: string;
  interviewProcess?: string;
  specialBenefits?: string;
  careQualification?: string;
  facilityType?: string;
  experienceRequirement?: string;
  experienceDetail?: string;
  jobDescription?: string;
  targetNationalities?: string[];
  excludedNationalities?: string[];
  excludedGenders?: string[];
  requiresInJapan?: boolean;
  requiresTokutei?: boolean;
  requiredConditions?: string[];
  ngConditions?: string[];
  targetVisa?: string;
  acceptedVisas?: string[];
  trialPeriodNote?: string;
  overseasRecruitOk?: string;
  salaryManuallyEdited?: boolean;
  manualProtectedFields?: string[];
  fbPostedDates?: string[];
  fbPostCount?: number;
  lastFbPostedDate?: string;
  createdAt?: string;
}

export interface KyujinCompany {
  id: string;
  companyName: string;
  sector?: string;
  industry: string;
  employmentType?: KyujinEmploymentType;
  recruitmentStatus: string;
  targetNationalities?: string[];
  excludedNationalities?: string[];
  excludedGenders?: string[];
  requiresInJapan?: boolean;
  requiresTokutei?: boolean;
  requiredConditions?: string[];
  ngConditions?: string[];
  targetVisa?: string;
  acceptedVisas?: string[];
  createdAt?: string;
  areaBreakdown: KyujinSlot[];
}

export interface PtPartner {
  id: string;
  partnerName: string;
  contactPerson: string;
  phone: string;
  email: string;
  status: string;
  specialty: string;
  commissionTerms: string;
  memo: string;
}

export type ResignationPaperworkStatus =
  | 'Chưa làm'
  | 'Đang thu thập'
  | 'Đã gửi công ty'
  | 'Hoàn tất';

export type ResignationProtectedField =
  | 'nationality'
  | 'resignationDate'
  | 'paperworkDeadline'
  | 'paperworkStatus';

export type ResignationTurnoverReasonCategory =
  | 'salary_shift'
  | 'relations_env'
  | 'heavy_night'
  | 'dorm_commute'
  | 'family_return';

export type ResignationExitDocKey =
  | 'gensen'
  | 'rishokuhyo'
  | 'shakaihoken_loss'
  | 'final_payslip';

export interface ResignationRecord {
  id: string;
  managementCode?: string; // 管理番号
  fullName: string;
  nationality?: string;
  previousCompany: string;
  birthDate?: string; // YYYY-MM-DD (生年月日)
  joinDate?: string; // YYYY-MM-DD (入社日)
  lastWorkDate?: string; // YYYY-MM-DD (最終出社日)
  tenureMonths?: number; // 勤続月数（入社日〜最終出社日/退職日）
  paidLeaveDays?: number; // 有給休暇残日数
  resignationDate: string; // YYYY-MM-DD (有給消化後の正式退職日)
  dormitoryMoveOutDate?: string; // YYYY-MM-DD (寮退去日)
  resignationDateRaw?: string; // Raw text from sheet e.g. "2026-11-30 ?"
  paperworkDeadline: string; // YYYY-MM-DD (書類提出期限)
  paperworkStatus: ResignationPaperworkStatus | string;
  recruitmentCategory?: string; // 区分(招/転)
  supportStaff?: string; // 支援担当者
  rcMemo?: string; // RCメモ
  gender?: string; // 性別
  residenceCardNumber?: string; // 在留カード番号 (12桁)
  visaExpiry?: string; // YYYY-MM-DD (在留期限)
  jobCategory?: string; // 業務区分
  resignationReasonCode?: string; // 終了事由 (e.g. 10. 自己都合退職（本人からの申出による退職）)
  turnoverReasonCategory?: ResignationTurnoverReasonCategory; // 離職分析用カテゴリ
  exitDocsChecklist?: Partial<Record<ResignationExitDocKey, boolean>>; // 退職後受領4書類
  lifecycleTimeline?: LifecycleTimelineEvent[];
  supportEndDate?: string; // YYYY-MM-DD (支援委託契約終了日)
  supportEndLegalDeadline?: string; // YYYY-MM-DD (supportEndDate + 14日)
  submissionMethod?: string; // 届出方法 ('電子申請' | '窓口・郵送')
  address?: string; // 住居地（在留カード）
  handoverNotes?: string;
  newJobNeed?: string;
  phone?: string;
  fbName?: string;
  fbProfileUrl?: string;
  industry?: string;
  jlpt?: string;
  convertedCandidateId?: string;
  googleCalendarEventId?: string;
  googleCalendarEventLink?: string;
  manualProtectedFields?: ResignationProtectedField[];
  gasProtected?: boolean;
  completedAt?: string;
  updatedAt?: string;
}

export type ContractChangeProcedureType =
  | 'contract_change'
  | 'contract_termination'
  | 'contract_new';

export type ContractChangeProtectedField =
  | 'nationality'
  | 'changeDate'
  | 'paperworkDeadline'
  | 'legalDeadline'
  | 'paperworkStatus'
  | 'procedureType';

export interface ContractChangeRecord {
  id: string;
  managementCode?: string;
  fullName: string;
  nationality?: string;
  gender?: string;
  birthDate?: string;
  address?: string;
  residenceCardNumber?: string;
  visaStatus?: string;
  visaPeriod?: string;
  visaExpiry?: string;
  companyName: string;
  procedureType: ContractChangeProcedureType;
  changeDate: string; // YYYY-MM-DD (変更年月日)
  changeDateRaw?: string;
  paperworkDeadline: string; // YYYY-MM-DD (変更年月日 - 3日)
  legalDeadline: string; // YYYY-MM-DD (変更年月日 + 14日: 入管法定2週間)
  paperworkStatus: ResignationPaperworkStatus | string;
  industry?: string;
  jobCategory?: string;
  jlpt?: string;
  changeDetails?: string;
  handoverNotes?: string;
  phone?: string;
  fbName?: string;
  submissionMethod?: string;
  hasFrontCardImage?: boolean;
  hasBackCardImage?: boolean;
  linkedCandidateId?: string;
  sourceResignationId?: string;
  googleCalendarEventId?: string;
  googleCalendarEventLink?: string;
  manualProtectedFields?: ContractChangeProtectedField[];
  gasProtected?: boolean;
  completedAt?: string;
  updatedAt?: string;
}

export interface NyukanCompanyMaster {
  id: string;
  corporateNumber: string; // 法人番号 (13桁)
  companyName: string; // 機関の氏名又は名称
  postalCode?: string;
  address: string; // 住所（本店）
  contactPerson?: string; // 担当者
  phone?: string; // 電話番号
  aliases: string[]; // 別名・略称 (例: RBH, フジオフード)
  sourceFileName?: string;
  updatedAt?: string;
}

export interface RegisteredSupportOrgMaster {
  id: string;
  registrationNumber: string; // 登録番号 (例: 19登-000123)
  corporateNumber: string; // 法人番号 (13桁)
  organizationName: string; // 機関の氏名又は名称
  postalCode?: string;
  address: string;
  phone?: string;
  isDefault?: boolean;
  sourceFileName?: string;
  updatedAt?: string;
}

export type NyukanTemplateType =
  | '3-1-2'
  | '3-1-1'
  | '3-1-besshi'
  | '1-6-besshi'
  | '3-4'
  | 'online-bulk';

export interface NyukanTemplateMeta {
  type: NyukanTemplateType;
  fileName: string;
  uploadedAt: string;
  sizeBytes: number;
}

export type NyukanBilingualLang = 'vi' | 'my' | 'ne' | 'id' | 'zh' | 'en';

export interface WorkplaceLocationEntry {
  id: string;
  businessOwnerName?: string; // 営業者氏名 (from 営業許可証)
  storeNameJa: string; // 事業所の名称 (日本語)
  addressJa: string; // 所在地 (日本語)
  storeNameTranslated: string; // 翻訳後事業所名
  addressTranslated: string; // 翻訳後所在地
  phone?: string; // 連絡先（電話番号）
  permitType?: 'permit' | 'notification'; // 営業許可証 vs 営業届出の証明書（無期限）
  permitNumber?: string; // 許可番号・届出受付番号
  permitIssueDate?: string; // 交付年月日・届出受付年月日 (YYYY-MM-DD)
  isIndefinite?: boolean; // 届出制等による無期限フラグ
  validUntil?: string; // 営業許可証 有効期間 (YYYY-MM-DD)
  permitMediaId?: string; // IndexedDB key for optional compressed permit image
}

export type Form16WorkplaceMode = 'add_store' | 'change_store';

export interface Form16SalaryComponent {
  id: string;
  name: string;
  labelJa?: string;
  amount: number;
}

export interface Form16EmploymentData {
  workplaceMode: Form16WorkplaceMode;
  createdDate?: string; // Blank by default (  年  月  日)
  // I. Employment Period
  periodChanged?: boolean;
  contractPeriodType?: 'fixed' | 'indefinite';
  contractStartDate?: string;
  contractEndDate?: string;
  contractRenewalNote?: string;
  periodStart?: string;
  periodEnd?: string;
  renewalRule?: string;
  // II. Workplaces
  oldWorkplaceNameJa: string;
  oldWorkplaceAddressJa: string;
  oldWorkplacePhone?: string;
  oldWorkplaceNameTr?: string;
  oldWorkplaceAddressTr?: string;
  newWorkplaceNameJa: string;
  newWorkplaceAddressJa: string;
  newWorkplacePhone?: string;
  newWorkplaceNameTr?: string;
  newWorkplaceAddressTr?: string;
  // III. Work Content
  jobChanged?: boolean;
  industryJa: string;
  jobCategoryJa: string;
  jobDetailJa: string;
  // IV. Working hours
  hoursChanged: boolean;
  workStartTime?: string;
  workEndTime?: string;
  breakMinutes?: string;
  hasShiftOrFlex?: boolean;
  shiftNoteJa?: string;
  hasOvertime?: boolean;
  overtimeNoteJa?: string;
  // V. Holidays
  holidaysChanged: boolean;
  regularHolidaysJa?: string;
  annualHolidaysDays?: string;
  // VI. Leave
  leaveChanged: boolean;
  annualPaidLeaveNoteJa?: string;
  otherLeaveNoteJa?: string;
  // VII & 別紙1. Wages
  wagesChanged?: boolean;
  baseWageType?: 'monthly' | 'daily' | 'hourly';
  baseWageAmount: number;
  allowances: Form16SalaryComponent[];
  fixedOvertimeHours?: number;
  fixedOvertimeAmount?: number;
  deductions: Form16SalaryComponent[];
  wageClosingDay?: string;
  wagePaymentDay?: string;
  wagePaymentMethod?: string;
  // VIII & IX
  retirementChanged?: boolean;
  retirementAgeNote?: string;
  socialInsuranceChanged?: boolean;
  socialInsuranceNote?: string;
  employmentManagerName?: string;
  employmentManagerTitle?: string;
  signatureImageDataUrl?: string;
}

export type WeeklyFollowupWeekday = '火曜' | '水曜' | '木曜' | '金曜' | '未設定';

export type WeeklyFollowupReaction =
  | 'good'
  | 'needs_followup'
  | 'needs_interview'
  | 'resigning_excluded'
  | 'self_support_switched'
  | 'external_handover_excluded';

export type WeeklyFollowupContactState =
  | 'not_contacted'
  | 'waiting_reply'
  | 'reply_confirmed';

export type WeeklyVisaRenewalStage =
  | 'normal'
  | 'intent_confirming'
  | 'preparing_docs'
  | 'nyukan_applying'
  | 'renewed_completed';

export type WeeklyVisaProcedureType = 'koshin' | 'henko' | 'company_change';

export type WeeklyFollowupTopicIndex = 0 | 1 | 2 | 3 | 4;

export interface WeeklyMendanLogEntry {
  id: string;
  date: string; // YYYY-MM-DD
  method: '対面' | 'オンライン';
  note?: string;
}

export interface WeeklyVisaRenewalLogEntry {
  id: string;
  updatedAt: string; // YYYY-MM-DD HH:mm
  stage: WeeklyVisaRenewalStage;
  previousExpiry?: string;
  newExpiry?: string;
  appliedDate?: string;
  note?: string;
}

export interface WeeklyFollowupHistoryEntry {
  id: string;
  sentAt: string; // YYYY-MM-DD HH:mm
  sentDateYmd: string; // YYYY-MM-DD
  topicIndex: WeeklyFollowupTopicIndex;
  topicLabel: string;
  messagePreview?: string;
  replyConfirmedAt?: string; // YYYY-MM-DD HH:mm
  reactionStatus?: WeeklyFollowupReaction;
  replySummary?: string;
}

export interface WeeklyFollowupRecord {
  id: string;
  managementCode?: string;
  fullName: string;
  nationality?: string;
  gender?: string;
  birthDate?: string;
  birthYear?: number;
  joinDate?: string; // YYYY-MM-DD (入社日 / 入社予定日)
  address?: string;
  residenceCardNumber?: string;
  visaStatus?: string;
  visaExpiry?: string;
  visaProcedureType?: WeeklyVisaProcedureType;
  visaRenewalStage?: WeeklyVisaRenewalStage;
  visaAppliedDate?: string; // 申請日 (YYYY-MM-DD)
  visaRenewedAt?: string; // 更新完了・新カード受領日 (YYYY-MM-DD)
  visaRenewalHistory?: WeeklyVisaRenewalLogEntry[];
  companyName?: string;
  workplaceName?: string;
  industry?: string;
  phone?: string;
  fbName?: string;
  weekdaySchedule: WeeklyFollowupWeekday;
  contactState?: WeeklyFollowupContactState;
  lastContactDate?: string; // YYYY-MM-DD
  nextScheduledDate?: string; // YYYY-MM-DD (lastContactDate + 7 days)
  lastSentAt?: string; // YYYY-MM-DD HH:mm
  lastReplyAt?: string; // YYYY-MM-DD HH:mm
  topicIndex: WeeklyFollowupTopicIndex;
  reactionStatus: WeeklyFollowupReaction;
  memo?: string;
  historyLogs?: WeeklyFollowupHistoryEntry[];
  lastMendanDate?: string; // YYYY-MM-DD (前回定期面談完了日)
  nextMendanDate?: string; // YYYY-MM-DD (次回定期面談予定日 = +3ヶ月)
  lastMendanMethod?: '対面' | 'オンライン';
  lastMendanNote?: string;
  mendanHistory?: WeeklyMendanLogEntry[];
  lifecycleTimeline?: LifecycleTimelineEvent[];
  linkedCandidateId?: string;
  hasFrontCardImage?: boolean;
  hasBackCardImage?: boolean;
  transferredResignationId?: string;
  supportEndDate?: string; // YYYY-MM-DD (支援委託終了日)
  supportEndLegalDeadline?: string; // YYYY-MM-DD (supportEndDate + 14日)
  supportEndRecipientName?: string; // 引き継ぎ先（受入企業担当者名）
  supportEndHandoverNote?: string;
  supportEndHandoverCompleted?: boolean;
  supportManagementType?: 'self_managed' | 'external_handover';
  handedOverAt?: string;
  handoverTargetNote?: string;
  replyPersonalityInsight?: CandidateReplyInsight;
  weeklyFollowupSkippedReason?: string;
  weeklyExemptUntil?: string;
  updatedAt?: string;
}

export type DailyFocusCompletionMap = Record<string, boolean>;

export interface DailyFocusItem {
  id: string;
  category:
    | 'mendan'
    | 'uncontacted'
    | 'eigyo_proposal_followup'
    | 'visa_expiry'
    | 'resignation'
    | 'resignation_unconfirmed'
    | 'resignation_exit_docs'
    | 'contract_change'
    | 'contract_change_unconfirmed'
    | 'self_support_3_3'
    | 'weekly_mendan'
    | 'visa_submission'
    | 'stale_proposed';
  urgency: 'critical' | 'warning';
  title: string;
  subtitle: string;
  targetTab: MainTabId;
  entityId?: string;
}

export interface RirekishoRow {
  year: string;
  month: string;
  content: string;
}

export interface RirekishoDraft {
  dateStr: string;
  furigana: string;
  fullName: string;
  birthDate: string;
  age: string;
  gender: string;
  postalCode: string;
  address: string;
  phone: string;
  email: string;
  nationality: string;
  visaExpiry: string;
  visaStatus: string;
  educationRows: RirekishoRow[];
  workRows: RirekishoRow[];
  licenseRows: RirekishoRow[];
  nativeLanguage: string;
  availableLanguages: string;
  caSpeaking: string;
  caListening: string;
  motivation: string;
  selfPr: string;
  personalRequests: string;
  allergy: string;
  dependentsCount: string;
  spouse: string;
  spouseSupport: string;
  photoDataUrl?: string;
}

export interface SavedRirekishoRecord {
  draft: RirekishoDraft;
  sourceFileName?: string;
  exportedFileName?: string;
  exportedAt?: string;
  updatedAt: string;
}

export interface MissingInfoItem {
  key: string;
  ja: string;
  vi: string;
  en: string;
}

export interface KyujinMatchResult {
  score: number;
  reasons: string[];
  company: KyujinCompany;
  slot: KyujinSlot;
  industryMatched?: boolean;
  areaMatched?: boolean;
}

export interface KyujinMatchEvaluation {
  matches: KyujinMatchResult[];
  hasCandidateIndustry: boolean;
  hasCandidateArea: boolean;
  hasExactIndustryAndAreaMatch: boolean;
  noticeMessage: string;
}

export interface ExcelAnchor {
  c1: number;
  r1: number;
  c2: number;
  r2: number;
}

export type CustomDropdownCategory =
  | 'targetVisas'
  | 'sectors'
  | 'industries'
  | 'employmentTypes'
  | 'kaigoFacilityTypes'
  | 'shiftTypes'
  | 'jlptLevels'
  | 'experienceLevels';

export type CustomDropdownOptionsMap = Record<CustomDropdownCategory, string[]>;
