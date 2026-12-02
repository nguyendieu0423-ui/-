import React, { useEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  Building2,
  CheckCircle2,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FileText,
  Globe,
  Loader2,
  Plus,
  Printer,
  RefreshCw,
  Trash2,
  Upload,
  Users,
  X,
} from 'lucide-react';
import type {
  Candidate,
  ContractChangeRecord,
  NyukanBilingualLang,
  NyukanCompanyMaster,
  NyukanTemplateMeta,
  NyukanTemplateType,
  RegisteredSupportOrgMaster,
  ResignationRecord,
  WorkplaceLocationEntry,
} from '../types/crm';
import {
  BILINGUAL_LANG_OPTIONS,
  extractWorkplaceListFromExcelLocal,
  findMatchingCandidateForResignation,
  findMatchingCompanyMaster,
  getBilingualLangForNationality,
  hasWrongLanguageLeak,
  normalizeCompanyMatchKey,
  stripForeignAnnotationsFromJaText,
  stripPlaceholderExampleValue,
  translateWorkplaceEntryLocally,
  workbookBufferToPlainText,
} from '../utils/nyukanHelpers';
import {
  BUNDLED_OFFICIAL_TEMPLATE_URLS,
  exportNyukan16BesshiExcel,
  exportNyukan311Excel,
  exportNyukan312And34Bundle,
  exportNyukan312Excel,
  exportNyukan34Excel,
  extractUnified16BesshiPreviewModel,
  ISA_OFFICIAL_FORM_URL,
  loadNyukanTemplateMetaMap,
  NYUKAN_TEMPLATE_LABELS,
  removeOfficialNyukanTemplate,
  saveOfficialNyukanTemplate,
  type NyukanPersonData,
  type Unified16BesshiPreviewModel,
} from '../utils/nyukanTemplateStorage';
import {
  buildEigyoResignationShareMessage,
  buildNyukanEigyoPresetMessage,
  DEFAULT_NYUKAN_REASON_CODE,
  formatDateSeireki,
  getJstTodayYmd,
  isValidResidenceCardNumber,
  mapIndustryToDefaultJobCategory,
  normalizeResignationNationality,
  NYUKAN_REASON_OPTIONS,
  NYUKAN_SUBMISSION_METHODS,
  requiresForm34ForReason,
  sanitizeResidenceCardNumber,
  type NyukanEigyoPresetId,
} from '../utils/resignationHelpers';
import { buildContractChangeEigyoMessage } from '../utils/contractChangeHelpers';
import {
  extractPlainTextFromLocalDocumentFile,
  formatFriendlyAiError,
} from '../utils/crmHelpers';
import { EigyoMessageComposer } from './EigyoMessageComposer';
import type { UiLang } from '../i18n/crmTranslations';

export type NyukanModalMode = '3-1-2' | '3-1-1-and-1-6';

const PCT_WIDTH_CLASS: Record<number, string> = {
  1: 'w-[1%]', 2: 'w-[2%]', 3: 'w-[3%]', 4: 'w-[4%]', 5: 'w-[5%]',
  6: 'w-[6%]', 7: 'w-[7%]', 8: 'w-[8%]', 9: 'w-[9%]', 10: 'w-[10%]',
  11: 'w-[11%]', 12: 'w-[12%]', 13: 'w-[13%]', 14: 'w-[14%]', 15: 'w-[15%]',
  16: 'w-[16%]', 17: 'w-[17%]', 18: 'w-[18%]', 19: 'w-[19%]', 20: 'w-[20%]',
  21: 'w-[21%]', 22: 'w-[22%]', 23: 'w-[23%]', 24: 'w-[24%]', 25: 'w-[25%]',
  26: 'w-[26%]', 27: 'w-[27%]', 28: 'w-[28%]', 29: 'w-[29%]', 30: 'w-[30%]',
  31: 'w-[31%]', 32: 'w-[32%]', 33: 'w-[33%]', 34: 'w-[34%]', 35: 'w-[35%]',
  36: 'w-[36%]', 37: 'w-[37%]', 38: 'w-[38%]', 39: 'w-[39%]', 40: 'w-[40%]',
};

export interface NyukanPaperworkModalProps {
  isOpen: boolean;
  onClose: () => void;
  lang: UiLang;
  initialMode: NyukanModalMode;
  initialResignations?: ResignationRecord[];
  initialContractChanges?: ContractChangeRecord[];
  initialCandidate?: Candidate | null;
  resignations?: ResignationRecord[];
  contractChanges?: ContractChangeRecord[];
  candidates: Candidate[];
  companies: NyukanCompanyMaster[];
  supportOrgs: RegisteredSupportOrgMaster[];
  onOpenCompanyMasterModal: () => void;
  onMarkResignationComplete?: (resignationIds: string[]) => Promise<void> | void;
  onMarkContractChangeComplete?: (contractChangeIds: string[]) => Promise<void> | void;
  getIdToken?: () => Promise<string | null>;
  onNotify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

function readFileAsBase64Data(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const res = String(reader.result || '');
      const idx = res.indexOf(',');
      resolve(idx >= 0 ? res.slice(idx + 1) : res);
    };
    reader.onerror = () => reject(reader.error || new Error('File read error'));
    reader.readAsDataURL(file);
  });
}

function resolveCanonicalNyukanReason(raw?: string): string {
  const s = String(raw || '').trim();
  if (!s) return DEFAULT_NYUKAN_REASON_CODE;
  const codePrefix = s.match(/^(\d{2})/)?.[1];
  if (codePrefix) {
    const match = NYUKAN_REASON_OPTIONS.find((opt) => opt.startsWith(codePrefix));
    if (match) return match;
  }
  return s;
}

function buildDefaultReason34Text(reasonCode: string): string {
  if (/^02/.test(reasonCode)) {
    return '受入機関の経営上の都合により、特定技能雇用契約の継続が困難となったため。';
  }
  if (/^07/.test(reasonCode)) {
    return '特定技能外国人本人の病気・怪我により、現在の業務での就労継続が困難となったため。';
  }
  if (/^08/.test(reasonCode)) {
    return '特定技能外国人本人の行方不明により連絡が取れず、受入れの継続が困難となったため。';
  }
  if (/^11/.test(reasonCode)) {
    return 'その他やむを得ない事由により、特定技能雇用契約の継続が困難となったため。';
  }
  return '本人からの自己都合退職の申出により、特定技能雇用契約の継続が困難となったため。';
}

function buildPersonDataFromCandidate(c?: Candidate, resig?: ResignationRecord): NyukanPersonData {
  const draft = c?.savedRirekisho?.draft;
  const fullName = stripPlaceholderExampleValue(resig?.fullName || draft?.fullName || c?.name || '');
  const nationality = normalizeResignationNationality(
    resig?.nationality || draft?.nationality || c?.nationality || ''
  );
  const industry = stripPlaceholderExampleValue(resig?.industry || c?.desiredIndustry || '');
  const rawCard = stripPlaceholderExampleValue(resig?.residenceCardNumber || c?.residenceCardNumber || '');
  return {
    fullName,
    gender: resig?.gender || draft?.gender || c?.gender || '男',
    birthDate: resig?.birthDate || draft?.birthDate || c?.birthDate || '',
    nationality: nationality === '国籍不明' ? '' : nationality,
    residenceCardNumber: sanitizeResidenceCardNumber(rawCard) || '',
    visaExpiry: resig?.visaExpiry || draft?.visaExpiry || c?.visaExpiry || '',
    address: stripPlaceholderExampleValue(resig?.address || draft?.address || c?.address || ''),
    visaStatus: '特定技能1号',
    visaPeriod: '',
    industry,
    jobCategory: stripPlaceholderExampleValue(resig?.jobCategory) || mapIndustryToDefaultJobCategory(industry),
  };
}

function buildPersonDataFromContractChange(
  cc: ContractChangeRecord,
  cand?: Candidate
): NyukanPersonData {
  const draft = cand?.savedRirekisho?.draft;
  const fullName = stripPlaceholderExampleValue(cc.fullName || draft?.fullName || cand?.name || '');
  const nationality = normalizeResignationNationality(
    cc.nationality || draft?.nationality || cand?.nationality || ''
  );
  const industry = stripPlaceholderExampleValue(cc.industry || cand?.desiredIndustry || '');
  const rawCard = stripPlaceholderExampleValue(cc.residenceCardNumber || cand?.residenceCardNumber || '');
  return {
    fullName,
    gender: cc.gender || draft?.gender || cand?.gender || '男',
    birthDate: cc.birthDate || draft?.birthDate || cand?.birthDate || '',
    nationality: nationality === '国籍不明' ? '' : nationality,
    residenceCardNumber: sanitizeResidenceCardNumber(rawCard) || '',
    visaExpiry: cc.visaExpiry || draft?.visaExpiry || cand?.visaExpiry || '',
    address: stripPlaceholderExampleValue(cc.address || draft?.address || cand?.address || ''),
    visaStatus: stripPlaceholderExampleValue(cc.visaStatus) || '特定技能1号',
    visaPeriod: stripPlaceholderExampleValue(cc.visaPeriod) || '',
    industry,
    jobCategory: stripPlaceholderExampleValue(cc.jobCategory) || mapIndustryToDefaultJobCategory(industry),
  };
}

export const NyukanPaperworkModal: React.FC<NyukanPaperworkModalProps> = ({
  isOpen,
  onClose,
  lang,
  initialMode,
  initialResignations = [],
  initialContractChanges = [],
  initialCandidate = null,
  resignations = [],
  contractChanges = [],
  candidates,
  companies,
  supportOrgs,
  onOpenCompanyMasterModal,
  onMarkResignationComplete,
  onMarkContractChangeComplete,
  getIdToken,
  onNotify,
}) => {
  const isJp = lang === 'jp';
  const [mode, setMode] = useState<NyukanModalMode>(initialMode);
  const [showTemplateMgr, setShowTemplateMgr] = useState(false);
  const [templateMetaMap, setTemplateMetaMap] = useState<
    Partial<Record<NyukanTemplateType, NyukanTemplateMeta>>
  >(() => loadNyukanTemplateMetaMap());
  const templateFileInputRef = useRef<HTMLInputElement | null>(null);
  const [uploadingTemplateType, setUploadingTemplateType] = useState<NyukanTemplateType | null>(
    null
  );

  // Person & Batch state
  const [selectedPersonSelectValue, setSelectedPersonSelectValue] = useState<string>('');
  const [selectedResigIds, setSelectedResigIds] = useState<string[]>([]);
  const [selectedCcIds, setSelectedCcIds] = useState<string[]>([]);
  const [markCompleteOnExport, setMarkCompleteOnExport] = useState<boolean>(false);
  const [completedStatusNotice, setCompletedStatusNotice] = useState<string>('');
  const [eigyoShareText, setEigyoShareText] = useState<string>('');
  const [eigyoShareEdited, setEigyoShareEdited] = useState<boolean>(false);
  const [activeEigyoPreset, setActiveEigyoPreset] = useState<NyukanEigyoPresetId>(
    initialMode === '3-1-1-and-1-6' ? 'nyukan_change' : 'nyukan_single'
  );
  const [person, setPerson] = useState<NyukanPersonData>({
    fullName: '',
    gender: '男',
    birthDate: '',
    nationality: '',
    residenceCardNumber: '',
    address: '',
    visaStatus: '特定技能1号',
    visaPeriod: '',
    industry: '',
    jobCategory: '',
  });
  const [batchPeople, setBatchPeople] = useState<NyukanPersonData[]>([]);

  // Company & Support Org state
  const [selectedCompanyId, setSelectedCompanyId] = useState<string>('');
  const [companyFields, setCompanyFields] = useState<Partial<NyukanCompanyMaster>>({
    corporateNumber: '',
    companyName: '',
    postalCode: '',
    address: '',
    contactPerson: '',
    phone: '',
  });
  const [selectedSupportId, setSelectedSupportId] = useState<string>('');
  const [supportFields, setSupportFields] = useState<Partial<RegisteredSupportOrgMaster>>({
    registrationNumber: '',
    corporateNumber: '',
    organizationName: '',
    postalCode: '',
    address: '',
    phone: '',
  });

  // 3-1-2 & 3-4 specific fields
  const [terminationDate, setTerminationDate] = useState('');
  const [supportEndDate, setSupportEndDate] = useState('');
  const [submissionMethod, setSubmissionMethod] = useState<string>('電子申請');
  const [reasonCategory, setReasonCategory] = useState<'foreigner' | 'employer'>('foreigner');
  const [reasonCode, setReasonCode] = useState<string>(DEFAULT_NYUKAN_REASON_CODE);
  const [reasonDetailNote, setReasonDetailNote] = useState('本人の自己都合による退職のため。');
  const [occurrenceDate34, setOccurrenceDate34] = useState('');
  const [reason34Detail, setReason34Detail] = useState(
    '本人からの自己都合退職の申出により、特定技能雇用契約の継続が困難となったため。'
  );
  const [transferSupportMeasures, setTransferSupportMeasures] = useState(
    '登録支援機関において本人の希望条件を聴取し、新たな受入先企業の紹介・履歴書作成支援および在留資格変更手続の案内を実施。'
  );

  // 3-1-1 & 1-6 specific fields
  const [changeDate, setChangeDate] = useState(getJstTodayYmd());
  const [changeSummary, setChangeSummary] = useState(
    '就業の場所の追加・変更（参考様式第1-6号別紙のとおり）'
  );
  const [bilingualLang, setBilingualLang] = useState<NyukanBilingualLang>('vi');
  const [workplaces, setWorkplaces] = useState<WorkplaceLocationEntry[]>([]);
  const [isExtractingLicense, setIsExtractingLicense] = useState(false);
  const [isTranslating, setIsTranslating] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [includeSubmissionDate, setIncludeSubmissionDate] = useState(false);
  const [printPreviewMode, setPrintPreviewMode] = useState<
    'none' | '3-1-2' | '3-1-2-and-3-4' | '3-1-1' | '1-6'
  >('none');
  const [unified16Preview, setUnified16Preview] = useState<Unified16BesshiPreviewModel | null>(null);
  const licenseInputRef = useRef<HTMLInputElement | null>(null);
  const prevInitKeyRef = useRef<string>('');

  useEffect(() => {
    return () => {
      if (typeof document !== 'undefined') {
        document.body.classList.remove('nyukan-printing');
        document.getElementById('nyukan-dynamic-page-style')?.remove();
      }
    };
  }, []);

  // Sync defaults ONLY when modal opens or target subject changes (never reset on master edits)
  useEffect(() => {
    if (!isOpen) {
      prevInitKeyRef.current = '';
      return;
    }
    const initKey = `${initialMode}::${initialResignations.map((r) => r.id).join(',')}::${initialContractChanges.map((cc) => cc.id).join(',')}::${initialCandidate?.id || ''}`;
    if (prevInitKeyRef.current === initKey) return;
    prevInitKeyRef.current = initKey;

    setMode(initialMode);
    setIncludeSubmissionDate(false);
    setTemplateMetaMap(loadNyukanTemplateMetaMap());
    setPrintPreviewMode('none');
    setCompletedStatusNotice('');
    setEigyoShareText('');
    setEigyoShareEdited(false);
    setActiveEigyoPreset(
      initialMode === '3-1-1-and-1-6'
        ? 'nyukan_change'
        : initialResignations.length > 1
        ? 'nyukan_batch'
        : 'nyukan_single'
    );

    // Default Support Org
    const defSupport = supportOrgs.find((s) => s.isDefault) || supportOrgs[0];
    if (defSupport) {
      setSelectedSupportId(defSupport.id);
      setSupportFields({ ...defSupport });
    } else {
      setSelectedSupportId('');
    }

    if (initialMode === '3-1-1-and-1-6' && initialContractChanges.length > 0) {
      const primaryCc = initialContractChanges[0];
      const matchedCand = findMatchingCandidateForResignation(
        { fullName: primaryCc.fullName } as ResignationRecord,
        candidates
      );
      setSelectedPersonSelectValue(`cc:${primaryCc.id}`);
      setSelectedResigIds([]);
      setSelectedCcIds(initialContractChanges.map((cItem) => cItem.id));
      const pData = buildPersonDataFromContractChange(primaryCc, matchedCand);
      setPerson(pData);
      setBilingualLang(getBilingualLangForNationality(pData.nationality));
      if (initialContractChanges.length > 1) {
        setBatchPeople(
          initialContractChanges.map((cItem) => {
            const mc = findMatchingCandidateForResignation(
              { fullName: cItem.fullName } as ResignationRecord,
              candidates
            );
            return buildPersonDataFromContractChange(cItem, mc);
          })
        );
      } else {
        setBatchPeople([]);
      }
      setChangeDate(primaryCc.changeDate || getJstTodayYmd());
      setChangeSummary(
        primaryCc.changeDetails || '就業場所の追加・変更（参考様式第1-6号別紙のとおり）'
      );
      const matchedComp = findMatchingCompanyMaster(primaryCc.companyName, companies);
      if (matchedComp) {
        setSelectedCompanyId(matchedComp.id);
        setCompanyFields({ ...matchedComp });
      } else {
        setSelectedCompanyId('');
        setCompanyFields({
          corporateNumber: '',
          companyName: primaryCc.companyName || '',
          postalCode: '',
          address: '',
          contactPerson: '',
          phone: '',
        });
      }
    } else if (initialMode === '3-1-2' && initialResignations.length > 0) {
      setSelectedCcIds([]);
      const primary = initialResignations[0];
      const matchedCand = findMatchingCandidateForResignation(primary, candidates);
      setSelectedPersonSelectValue(`resig:${primary.id}`);
      setSelectedResigIds(initialResignations.map((r) => r.id));
      setPerson(buildPersonDataFromCandidate(matchedCand, primary));

      if (initialResignations.length > 1) {
        setBatchPeople(
          initialResignations.map((r) => {
            const mc = findMatchingCandidateForResignation(r, candidates);
            return buildPersonDataFromCandidate(mc, r);
          })
        );
      } else {
        setBatchPeople([]);
      }

      const resolvedReason = resolveCanonicalNyukanReason(primary.resignationReasonCode);
      const tDate = primary.resignationDate || '';
      setTerminationDate(tDate);
      setSupportEndDate(primary.supportEndDate || tDate);
      setSubmissionMethod(primary.submissionMethod || '電子申請');
      setReasonCode(resolvedReason);
      setReasonCategory(/^02/.test(resolvedReason) ? 'employer' : 'foreigner');
      setOccurrenceDate34(tDate || getJstTodayYmd());
      setReason34Detail(buildDefaultReason34Text(resolvedReason));
      const supName = defSupport?.organizationName || '登録支援機関';
      setTransferSupportMeasures(
        primary.newJobNeed
          ? `${supName}にて転職希望条件（${primary.newJobNeed}）を確認の上、新たな受入先の紹介・履歴書作成支援および在留資格変更手続の案内を実施。`
          : `${supName}にて本人の希望条件を聴取し、新たな受入先企業の紹介・履歴書作成支援および在留資格変更手続の案内を実施。`
      );

      const matchedComp = findMatchingCompanyMaster(primary.previousCompany, companies);
      if (matchedComp) {
        setSelectedCompanyId(matchedComp.id);
        setCompanyFields({ ...matchedComp });
      } else {
        setSelectedCompanyId('');
        setCompanyFields({
          corporateNumber: '',
          companyName: primary.previousCompany || '',
          postalCode: '',
          address: '',
          contactPerson: '',
          phone: '',
        });
      }
    } else {
      setSelectedCcIds([]);
      const cand = initialCandidate || candidates[0];
      const fallbackResig = !initialCandidate && resignations.length > 0 && initialMode === '3-1-2'
        ? resignations[0]
        : null;
      if (fallbackResig) {
        const mc = findMatchingCandidateForResignation(fallbackResig, candidates);
        setSelectedPersonSelectValue(`resig:${fallbackResig.id}`);
        setSelectedResigIds([fallbackResig.id]);
        const pData = buildPersonDataFromCandidate(mc, fallbackResig);
        setPerson(pData);
        setBatchPeople([]);
        setBilingualLang(getBilingualLangForNationality(pData.nationality));
        const tDate = fallbackResig.resignationDate || '';
        setTerminationDate(tDate);
        setSupportEndDate(fallbackResig.supportEndDate || tDate);
        const resolvedReason = resolveCanonicalNyukanReason(fallbackResig.resignationReasonCode);
        setReasonCode(resolvedReason);
        setReasonCategory(/^02/.test(resolvedReason) ? 'employer' : 'foreigner');
        setOccurrenceDate34(tDate || getJstTodayYmd());
        setReason34Detail(buildDefaultReason34Text(resolvedReason));
        const matchedComp = findMatchingCompanyMaster(fallbackResig.previousCompany, companies);
        if (matchedComp) {
          setSelectedCompanyId(matchedComp.id);
          setCompanyFields({ ...matchedComp });
        } else {
          setSelectedCompanyId('');
          setCompanyFields({
            corporateNumber: '',
            companyName: fallbackResig.previousCompany || '',
            postalCode: '',
            address: '',
            contactPerson: '',
            phone: '',
          });
        }
      } else {
        setSelectedPersonSelectValue(cand ? `cand:${cand.id}` : '');
        setSelectedResigIds([]);
        const pData = buildPersonDataFromCandidate(cand || undefined);
        setPerson(pData);
        setBatchPeople([]);
        setBilingualLang(getBilingualLangForNationality(pData.nationality));
        setChangeDate(getJstTodayYmd());

        const targetCompanyHint = cand?.naiteiCompany || cand?.proposedCompany || '';
        const matchedComp = findMatchingCompanyMaster(targetCompanyHint, companies);
        if (matchedComp) {
          setSelectedCompanyId(matchedComp.id);
          setCompanyFields({ ...matchedComp });
        } else if (companies[0]) {
          setSelectedCompanyId(companies[0].id);
          setCompanyFields({ ...companies[0] });
        } else {
          setSelectedCompanyId('');
          setCompanyFields({
            corporateNumber: '',
            companyName: targetCompanyHint,
            postalCode: '',
            address: '',
            contactPerson: '',
            phone: '',
          });
        }
      }
    }
  }, [isOpen, initialMode, initialResignations, initialContractChanges, initialCandidate, resignations, contractChanges, candidates, companies, supportOrgs]);

  // Lightweight live sync when user edits Company Master inside CompanyMasterModal (never resets Support Org or other form state)
  useEffect(() => {
    if (!isOpen || !selectedCompanyId) return;
    const updated = companies.find((c) => c.id === selectedCompanyId);
    if (updated) {
      setCompanyFields({ ...updated });
    }
  }, [isOpen, companies, selectedCompanyId]);

  // Lightweight live sync when user edits Support Org Master (never touches Company Master)
  useEffect(() => {
    if (!isOpen || !selectedSupportId) return;
    const updated = supportOrgs.find((s) => s.id === selectedSupportId);
    if (updated) {
      setSupportFields({ ...updated });
    }
  }, [isOpen, supportOrgs, selectedSupportId]);

  const sameCompanyResignations = useMemo(() => {
    const targetComp = String(companyFields.companyName || '').trim();
    if (!targetComp || resignations.length === 0) return [];
    const targetNorm = normalizeCompanyMatchKey(targetComp);
    return resignations.filter((r) => {
      if (!r.previousCompany) return false;
      const rNorm = normalizeCompanyMatchKey(r.previousCompany);
      if (rNorm && targetNorm && (rNorm === targetNorm || rNorm.includes(targetNorm) || targetNorm.includes(rNorm))) {
        return true;
      }
      const matched = findMatchingCompanyMaster(r.previousCompany, companies);
      return Boolean(matched && normalizeCompanyMatchKey(matched.companyName) === targetNorm);
    });
  }, [resignations, companyFields.companyName, companies]);

  const sameCompanyContractChanges = useMemo(() => {
    const targetComp = String(companyFields.companyName || '').trim();
    if (!targetComp || contractChanges.length === 0) return [];
    const targetNorm = normalizeCompanyMatchKey(targetComp);
    return contractChanges.filter((cc) => {
      if (!cc.companyName) return false;
      const rNorm = normalizeCompanyMatchKey(cc.companyName);
      if (rNorm && targetNorm && (rNorm === targetNorm || rNorm.includes(targetNorm) || targetNorm.includes(rNorm))) {
        return true;
      }
      const matched = findMatchingCompanyMaster(cc.companyName, companies);
      return Boolean(matched && normalizeCompanyMatchKey(matched.companyName) === targetNorm);
    });
  }, [contractChanges, companyFields.companyName, companies]);

  const targetNamesList = useMemo(
    () =>
      batchPeople.length > 1
        ? batchPeople.map((b) => b.fullName).filter(Boolean)
        : [person.fullName].filter(Boolean),
    [batchPeople, person.fullName]
  );

  const defaultEigyoPresetId: NyukanEigyoPresetId = useMemo(() => {
    if (mode === '3-1-1-and-1-6') return 'nyukan_change';
    if (targetNamesList.length > 1) return 'nyukan_batch';
    return 'nyukan_single';
  }, [mode, targetNamesList.length]);

  const defaultEigyoShareText = useMemo(
    () =>
      mode === '3-1-1-and-1-6' && selectedCcIds.length > 0
        ? buildContractChangeEigyoMessage({
            companyName: companyFields.companyName,
            peopleNames: targetNamesList,
            changeDate,
            procedureType: initialContractChanges[0]?.procedureType || 'contract_change',
            mode: targetNamesList.length > 1 ? 'cc_batch' : 'cc_std',
          })
        : buildEigyoResignationShareMessage({
            companyName: companyFields.companyName,
            peopleNames: targetNamesList,
            resignationDate: mode === '3-1-2' ? terminationDate : changeDate,
            isChangeNotice: mode === '3-1-1-and-1-6',
            formTypeLabel:
              mode === '3-1-2' ? '参考様式第3-1-2号' : '参考様式第3-1-1号・1-6別紙',
          }),
    [
      companyFields.companyName,
      targetNamesList,
      mode,
      terminationDate,
      changeDate,
      selectedCcIds.length,
      initialContractChanges,
    ]
  );

  useEffect(() => {
    if (!isOpen || eigyoShareEdited) return;
    setEigyoShareText(defaultEigyoShareText);
    setActiveEigyoPreset(defaultEigyoPresetId);
  }, [isOpen, eigyoShareEdited, defaultEigyoShareText, defaultEigyoPresetId]);

  if (!isOpen) return null;

  const applyResignationSelection = (resig: ResignationRecord) => {
    const matchedCand = findMatchingCandidateForResignation(resig, candidates);
    setSelectedPersonSelectValue(`resig:${resig.id}`);
    setSelectedResigIds([resig.id]);
    setBatchPeople([]);
    const pData = buildPersonDataFromCandidate(matchedCand, resig);
    setPerson(pData);
    setBilingualLang(getBilingualLangForNationality(pData.nationality));
    const resolvedReason = resolveCanonicalNyukanReason(resig.resignationReasonCode);
    const tDate = resig.resignationDate || '';
    setTerminationDate(tDate);
    setSupportEndDate(resig.supportEndDate || tDate);
    setSubmissionMethod(resig.submissionMethod || '電子申請');
    setReasonCode(resolvedReason);
    setReasonCategory(/^02/.test(resolvedReason) ? 'employer' : 'foreigner');
    setOccurrenceDate34(tDate || getJstTodayYmd());
    setReason34Detail(buildDefaultReason34Text(resolvedReason));
    const matchedComp = findMatchingCompanyMaster(resig.previousCompany, companies);
    if (matchedComp) {
      setSelectedCompanyId(matchedComp.id);
      setCompanyFields({ ...matchedComp });
    } else if (resig.previousCompany) {
      setSelectedCompanyId('');
      setCompanyFields((prev) => ({
        ...prev,
        companyName: resig.previousCompany,
      }));
    }
    setCompletedStatusNotice('');
  };

  const applyContractChangeSelection = (cc: ContractChangeRecord) => {
    const matchedCand = findMatchingCandidateForResignation(
      { fullName: cc.fullName } as ResignationRecord,
      candidates
    );
    setSelectedPersonSelectValue(`cc:${cc.id}`);
    setSelectedResigIds([]);
    setSelectedCcIds([cc.id]);
    setBatchPeople([]);
    const pData = buildPersonDataFromContractChange(cc, matchedCand);
    setPerson(pData);
    setBilingualLang(getBilingualLangForNationality(pData.nationality));
    setChangeDate(cc.changeDate || getJstTodayYmd());
    if (cc.changeDetails) setChangeSummary(cc.changeDetails);
    const matchedComp = findMatchingCompanyMaster(cc.companyName, companies);
    if (matchedComp) {
      setSelectedCompanyId(matchedComp.id);
      setCompanyFields({ ...matchedComp });
    } else if (cc.companyName) {
      setSelectedCompanyId('');
      setCompanyFields((prev) => ({
        ...prev,
        companyName: cc.companyName,
      }));
    }
    setCompletedStatusNotice('');
  };

  const handleSelectCandidateChange = (val: string) => {
    setSelectedPersonSelectValue(val);
    if (!val) return;
    if (val.startsWith('cc:')) {
      const cId = val.slice(3);
      const found =
        contractChanges.find((r) => r.id === cId) ||
        initialContractChanges.find((r) => r.id === cId);
      if (found) applyContractChangeSelection(found);
      return;
    }
    if (val.startsWith('resig:')) {
      const rId = val.slice(6);
      const resig = resignations.find((r) => r.id === rId) || initialResignations.find((r) => r.id === rId);
      if (resig) applyResignationSelection(resig);
      return;
    }
    const candId = val.startsWith('cand:') ? val.slice(5) : val;
    const cand = candidates.find((c) => c.id === candId);
    if (!cand) return;
    setSelectedResigIds([]);
    setSelectedCcIds([]);
    setBatchPeople([]);
    const pData = buildPersonDataFromCandidate(cand);
    setPerson(pData);
    setBilingualLang(getBilingualLangForNationality(pData.nationality));
    const compHint = cand.naiteiCompany || cand.proposedCompany || '';
    const matchedComp = findMatchingCompanyMaster(compHint, companies);
    if (matchedComp) {
      setSelectedCompanyId(matchedComp.id);
      setCompanyFields({ ...matchedComp });
    }
    setCompletedStatusNotice('');
  };

  const handleToggleBatchResignation = (rec: ResignationRecord, checked: boolean) => {
    const nextIds = checked
      ? Array.from(new Set([...selectedResigIds, rec.id]))
      : selectedResigIds.filter((id) => id !== rec.id);
    setSelectedResigIds(nextIds);
    setSelectedCcIds([]);
    if (nextIds.length === 0) {
      setBatchPeople([]);
      return;
    }
    const chosenRecords = nextIds
      .map((id) => resignations.find((r) => r.id === id))
      .filter((r): r is ResignationRecord => Boolean(r));
    if (chosenRecords.length > 0) {
      const primary = chosenRecords[0];
      setSelectedPersonSelectValue(`resig:${primary.id}`);
      const mc0 = findMatchingCandidateForResignation(primary, candidates);
      setPerson(buildPersonDataFromCandidate(mc0, primary));
    }
    if (chosenRecords.length > 1) {
      setBatchPeople(
        chosenRecords.map((r) => {
          const mc = findMatchingCandidateForResignation(r, candidates);
          return buildPersonDataFromCandidate(mc, r);
        })
      );
    } else {
      setBatchPeople([]);
    }
  };

  const handleToggleBatchContractChange = (rec: ContractChangeRecord, checked: boolean) => {
    const nextIds = checked
      ? Array.from(new Set([...selectedCcIds, rec.id]))
      : selectedCcIds.filter((id) => id !== rec.id);
    setSelectedCcIds(nextIds);
    setSelectedResigIds([]);
    if (nextIds.length === 0) {
      setBatchPeople([]);
      return;
    }
    const chosenRecords = nextIds
      .map(
        (id) =>
          contractChanges.find((r) => r.id === id) ||
          initialContractChanges.find((r) => r.id === id)
      )
      .filter((r): r is ContractChangeRecord => Boolean(r));
    if (chosenRecords.length > 0) {
      const primary = chosenRecords[0];
      setSelectedPersonSelectValue(`cc:${primary.id}`);
      const mc0 = findMatchingCandidateForResignation(
        { fullName: primary.fullName } as ResignationRecord,
        candidates
      );
      setPerson(buildPersonDataFromContractChange(primary, mc0));
    }
    if (chosenRecords.length > 1) {
      setBatchPeople(
        chosenRecords.map((r) => {
          const mc = findMatchingCandidateForResignation(
            { fullName: r.fullName } as ResignationRecord,
            candidates
          );
          return buildPersonDataFromContractChange(r, mc);
        })
      );
    } else {
      setBatchPeople([]);
    }
  };

  const handleSelectCompanyMaster = (compId: string) => {
    setSelectedCompanyId(compId);
    const found = companies.find((c) => c.id === compId);
    if (found) {
      setCompanyFields({ ...found });
    }
  };

  const handleSelectSupportOrg = (supId: string) => {
    setSelectedSupportId(supId);
    const found = supportOrgs.find((s) => s.id === supId);
    if (found) {
      setSupportFields({ ...found });
    }
  };

  const handleUploadTemplateFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    const targetType = uploadingTemplateType;
    if (!file || !targetType) return;
    try {
      const meta = await saveOfficialNyukanTemplate(targetType, file);
      setTemplateMetaMap(loadNyukanTemplateMetaMap());
      onNotify(
        isJp
          ? `✅ ${NYUKAN_TEMPLATE_LABELS[targetType].code} の様式を更新しました（${meta.fileName}）`
          : `✅ Đã cập nhật mẫu chuẩn ${NYUKAN_TEMPLATE_LABELS[targetType].code} (${meta.fileName})`,
        'success'
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi tải file mẫu Excel', 'error');
    } finally {
      setUploadingTemplateType(null);
      e.target.value = '';
    }
  };

  const handleUploadLicenseOrBesshi = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    if (files.length === 0) return;
    setIsExtractingLicense(true);

    try {
      const parts: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }> = [];
      const localEntries: WorkplaceLocationEntry[] = [];

      for (const file of files) {
        const lower = file.name.toLowerCase();
        if (lower.endsWith('.xlsx') || lower.endsWith('.xls')) {
          const buf = await file.arrayBuffer();
          const extractedLocal = extractWorkplaceListFromExcelLocal(buf, bilingualLang);
          if (extractedLocal.length > 0) {
            localEntries.push(...extractedLocal);
          } else {
            const plain = workbookBufferToPlainText(buf);
            if (plain.trim()) parts.push({ text: `File ${file.name}:\n${plain}` });
          }
        } else if (lower.endsWith('.pdf') || file.type.startsWith('image/')) {
          const b64 = await readFileAsBase64Data(file);
          parts.push({
            inlineData: {
              mimeType: file.type || (lower.endsWith('.pdf') ? 'application/pdf' : 'image/png'),
              data: b64,
            },
          });
          const localDoc = await extractPlainTextFromLocalDocumentFile(file).catch(() => null);
          const txt = typeof localDoc === 'string' ? localDoc : localDoc?.text || '';
          if (txt.trim()) {
            parts.push({ text: `OCR/Text (${file.name}):\n${txt}` });
          }
        } else {
          const localDoc = await extractPlainTextFromLocalDocumentFile(file).catch(() => null);
          const txt =
            (typeof localDoc === 'string' ? localDoc : localDoc?.text || '') ||
            (await file.text().catch(() => ''));
          if (txt.trim()) parts.push({ text: `File ${file.name}:\n${txt}` });
        }
      }

      let aiEntries: WorkplaceLocationEntry[] = [];
      if (parts.length > 0) {
        try {
          const token = getIdToken ? await getIdToken() : null;
          const headers: Record<string, string> = { 'Content-Type': 'application/json' };
          if (token) headers.Authorization = `Bearer ${token}`;
          const resp = await fetch('/api/gemini/extract-business-license', {
            method: 'POST',
            headers,
            body: JSON.stringify({
              parts,
              targetLang: bilingualLang,
              existingCompanyName: companyFields.companyName || '',
            }),
          });
          if (resp.ok) {
            const json = (await resp.json()) as {
              entries?: Array<{
                businessOwnerName?: string;
                storeNameJa?: string;
                addressJa?: string;
                storeNameTranslated?: string;
                addressTranslated?: string;
              }>;
            };
            aiEntries = (json.entries || [])
              .filter((item) => item && (item.storeNameJa || item.addressJa))
              .map((item, idx) => {
                const sJa = stripForeignAnnotationsFromJaText(String(item.storeNameJa || ''));
                const aJa = stripForeignAnnotationsFromJaText(String(item.addressJa || ''));
                const fallbackTr = translateWorkplaceEntryLocally(sJa, aJa, bilingualLang);
                const rawStoreTr = String(item.storeNameTranslated || '').trim();
                const rawAddrTr = String(item.addressTranslated || '').trim();
                return {
                  id: `wp_ai_${Date.now()}_${idx}`,
                  businessOwnerName: String(item.businessOwnerName || '').trim(),
                  storeNameJa: sJa,
                  addressJa: aJa,
                  storeNameTranslated:
                    rawStoreTr && !hasWrongLanguageLeak(rawStoreTr, bilingualLang)
                      ? rawStoreTr
                      : fallbackTr.storeNameTranslated,
                  addressTranslated:
                    rawAddrTr && !hasWrongLanguageLeak(rawAddrTr, bilingualLang)
                      ? rawAddrTr
                      : fallbackTr.addressTranslated,
                };
              });
          } else {
            const errJson = await resp.json().catch(() => ({}));
            if (localEntries.length === 0) {
              throw new Error(errJson?.error || `HTTP ${resp.status}`);
            }
          }
        } catch (aiErr) {
          if (localEntries.length === 0) {
            throw aiErr;
          }
          onNotify(formatFriendlyAiError(aiErr, lang), 'info');
        }
      }

      const combined = [...localEntries, ...aiEntries];
      if (combined.length === 0) {
        onNotify(
          isJp
            ? '⚠️ 営業許可証または1-6別紙から店舗情報を読み取れませんでした。'
            : '⚠️ Không trích xuất được thông tin cửa hàng từ 営業許可証 / file 1-6別紙.',
          'error'
        );
      } else {
        setWorkplaces((prev) => {
          const existingSig = new Set(
            prev.map((w) => `${w.storeNameJa.trim()}::${w.addressJa.trim()}`)
          );
          const uniqueAdded = combined.filter(
            (item) => !existingSig.has(`${item.storeNameJa.trim()}::${item.addressJa.trim()}`)
          );
          return [...prev, ...uniqueAdded];
        });
        onNotify(
          isJp
            ? `✅ 営業許可証/別紙から ${combined.length} 件の就業場所を追記しました！`
            : `✅ Đã đọc và thêm ${combined.length} địa điểm từ Giấy phép kinh doanh / 1-6別紙!`,
          'success'
        );
      }
    } catch (err) {
      onNotify(formatFriendlyAiError(err, lang), 'error');
    } finally {
      setIsExtractingLicense(false);
      e.target.value = '';
    }
  };

  const handleRetranslateAllWorkplaces = async (nextLang: NyukanBilingualLang) => {
    setBilingualLang(nextLang);
    if (workplaces.length === 0) return;
    setIsTranslating(true);
    try {
      const cleanedWorkplaces = workplaces.map((wp) => ({
        ...wp,
        storeNameJa: stripForeignAnnotationsFromJaText(wp.storeNameJa),
        addressJa: stripForeignAnnotationsFromJaText(wp.addressJa),
      }));

      const token = getIdToken ? await getIdToken() : null;
      const headers: Record<string, string> = { 'Content-Type': 'application/json' };
      if (token) headers.Authorization = `Bearer ${token}`;

      const resp = await fetch('/api/gemini/translate-workplace-besshi', {
        method: 'POST',
        headers,
        body: JSON.stringify({ entries: cleanedWorkplaces, targetLang: nextLang }),
      });

      if (resp.ok) {
        const json = (await resp.json()) as {
          translations?: Array<{
            id: string;
            storeNameTranslated?: string;
            addressTranslated?: string;
          }>;
        };
        const map = new Map((json.translations || []).map((t) => [t.id, t]));
        setWorkplaces(
          cleanedWorkplaces.map((wp) => {
            const tr = map.get(wp.id);
            const fb = translateWorkplaceEntryLocally(wp.storeNameJa, wp.addressJa, nextLang);
            const aiStore = String(tr?.storeNameTranslated || '').trim();
            const aiAddr = String(tr?.addressTranslated || '').trim();
            return {
              ...wp,
              storeNameTranslated:
                aiStore && !hasWrongLanguageLeak(aiStore, nextLang)
                  ? aiStore
                  : fb.storeNameTranslated,
              addressTranslated:
                aiAddr && !hasWrongLanguageLeak(aiAddr, nextLang)
                  ? aiAddr
                  : fb.addressTranslated,
            };
          })
        );
        onNotify(
          isJp
            ? `🌐 「${BILINGUAL_LANG_OPTIONS.find((l) => l.code === nextLang)?.label}」で一括翻訳しました`
            : `🌐 Đã dịch song ngữ sang ${BILINGUAL_LANG_OPTIONS.find((l) => l.code === nextLang)?.label}`,
          'success'
        );
        return;
      }
      throw new Error(`HTTP ${resp.status}`);
    } catch {
      // Clean offline dictionary/romaji fallback
      setWorkplaces((prev) =>
        prev.map((wp) => {
          const cleanStoreJa = stripForeignAnnotationsFromJaText(wp.storeNameJa);
          const cleanAddrJa = stripForeignAnnotationsFromJaText(wp.addressJa);
          return {
            ...wp,
            storeNameJa: cleanStoreJa,
            addressJa: cleanAddrJa,
            ...translateWorkplaceEntryLocally(cleanStoreJa, cleanAddrJa, nextLang),
          };
        })
      );
      onNotify(
        isJp
          ? 'ℹ️ ローカル辞書で母国語表記を更新しました（必要に応じてセルを手修正できます）'
          : 'ℹ️ Đã cập nhật bản dịch cơ bản cục bộ (bạn có thể chỉnh sửa trực tiếp từng ô bên dưới)',
        'info'
      );
    } finally {
      setIsTranslating(false);
    }
  };

  const getEffectiveSupportOrg = (): Partial<RegisteredSupportOrgMaster> => {
    if (supportFields.organizationName || supportFields.registrationNumber) {
      return supportFields;
    }
    return supportOrgs.find((s) => s.isDefault) || supportOrgs[0] || supportFields;
  };

  const handleMarkSelectedComplete = async () => {
    if (selectedResigIds.length > 0 && onMarkResignationComplete) {
      await onMarkResignationComplete(selectedResigIds);
    } else if (selectedCcIds.length > 0 && onMarkContractChangeComplete) {
      await onMarkContractChangeComplete(selectedCcIds);
    } else {
      return;
    }
    const count = Math.max(selectedResigIds.length, selectedCcIds.length);
    const namesLabel =
      batchPeople.length > 1 ? `${batchPeople.length}名` : person.fullName || `${count}名`;
    const msg = isJp
      ? `✅ ${namesLabel}の書類ステータスを『手続完了』に更新しました`
      : `✅ Đã chuyển trạng thái của ${namesLabel} sang "Hoàn tất thủ tục"`;
    setCompletedStatusNotice(msg);
    onNotify(msg, 'success');
  };

  const finalizePostExportActions = async (formTypeLabel: string, refDate?: string) => {
    const names =
      batchPeople.length > 1
        ? batchPeople.map((b) => b.fullName).filter(Boolean)
        : [person.fullName].filter(Boolean);
    if (!eigyoShareEdited) {
      const isChange = /3-1-1|変更|1-6|就業場所/.test(formTypeLabel);
      const shareMsg =
        isChange && selectedCcIds.length > 0
          ? buildContractChangeEigyoMessage({
              companyName: companyFields.companyName,
              peopleNames: names,
              changeDate: refDate || changeDate,
              procedureType: initialContractChanges[0]?.procedureType || 'contract_change',
              mode: names.length > 1 ? 'cc_batch' : 'cc_std',
            })
          : buildEigyoResignationShareMessage({
              companyName: companyFields.companyName,
              peopleNames: names,
              resignationDate: refDate || terminationDate || changeDate,
              formTypeLabel,
              isChangeNotice: isChange,
            });
      setEigyoShareText(shareMsg);
      setActiveEigyoPreset(
        isChange ? 'nyukan_change' : names.length > 1 ? 'nyukan_batch' : 'nyukan_single'
      );
    }

    if (markCompleteOnExport) {
      if (selectedResigIds.length > 0 && onMarkResignationComplete) {
        await onMarkResignationComplete(selectedResigIds);
      }
      if (selectedCcIds.length > 0 && onMarkContractChangeComplete) {
        await onMarkContractChangeComplete(selectedCcIds);
      }
      if (selectedResigIds.length > 0 || selectedCcIds.length > 0) {
        const msg = isJp
          ? '✅ Excel出力と同時に『手続完了』へ更新しました'
          : '✅ Đã tự động chuyển sang "Hoàn tất" cùng lúc xuất Excel';
        setCompletedStatusNotice(msg);
      }
    }
  };

  const selectedSubmissionDate = includeSubmissionDate ? getJstTodayYmd() : '';

  const handleExportExcel312 = async () => {
    setIsExporting(true);
    try {
      const effectiveSupport = getEffectiveSupportOrg();
      const file = await exportNyukan312Excel({
        person,
        batchPeople: batchPeople.length > 1 ? batchPeople : undefined,
        terminationDate,
        supportEndDate,
        submissionMethod,
        reasonCode,
        reasonCategory,
        reasonDetailNote,
        company: companyFields,
        supportOrg: effectiveSupport,
        submissionDate: selectedSubmissionDate,
      });
      await finalizePostExportActions(
        batchPeople.length > 1
          ? `参考様式第3-1-2号・第3-1号別紙（${batchPeople.length}名）`
          : '参考様式第3-1-2号（特定技能雇用契約終了届）',
        terminationDate
      );
      onNotify(
        isJp ? `📊 「${file}」を出力しました` : `📊 Đã xuất file "${file}"`,
        'success'
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi xuất Excel 3-1-2号', 'error');
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportExcel34Only = async () => {
    setIsExporting(true);
    try {
      const effectiveSupport = getEffectiveSupportOrg();
      const file = await exportNyukan34Excel({
        person,
        occurrenceDate: occurrenceDate34 || terminationDate || getJstTodayYmd(),
        reasonCode,
        reasonDetailNote: reason34Detail || reasonDetailNote,
        transferSupportMeasures,
        submissionMethod,
        company: companyFields,
        supportOrg: effectiveSupport,
        submissionDate: selectedSubmissionDate,
      });
      await finalizePostExportActions(
        '参考様式第3-4号（受入れ困難に係る届出書）',
        occurrenceDate34 || terminationDate
      );
      onNotify(
        isJp ? `📊 「${file}」を出力しました` : `📊 Đã xuất file "${file}"`,
        'success'
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi xuất Excel 3-4号', 'error');
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportExcel312And34Bundle = async () => {
    setIsExporting(true);
    try {
      const effectiveSupport = getEffectiveSupportOrg();
      const files = await exportNyukan312And34Bundle(
        {
          person,
          batchPeople: batchPeople.length > 1 ? batchPeople : undefined,
          terminationDate,
          supportEndDate,
          submissionMethod,
          reasonCode,
          reasonCategory,
          reasonDetailNote,
          company: companyFields,
          supportOrg: effectiveSupport,
          submissionDate: selectedSubmissionDate,
        },
        {
          person,
          occurrenceDate: occurrenceDate34 || terminationDate || getJstTodayYmd(),
          reasonCode,
          reasonDetailNote: reason34Detail || reasonDetailNote,
          transferSupportMeasures,
          submissionMethod,
          company: companyFields,
          supportOrg: effectiveSupport,
          submissionDate: selectedSubmissionDate,
        }
      );
      await finalizePostExportActions(
        '参考様式第3-1-2号 ＋ 第3-4号（一式）',
        terminationDate
      );
      onNotify(
        isJp
          ? `📊 一括出力完了：${files.join(' ＋ ')}`
          : `📊 Đã xuất trọn bộ: ${files.join(' + ')}`,
        'success'
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi xuất trọn bộ 3-1-2 + 3-4', 'error');
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportExcel311 = async () => {
    setIsExporting(true);
    try {
      const effectiveSupport = getEffectiveSupportOrg();
      const targetPeople = batchPeople.length > 1 ? batchPeople : [person];
      const files: string[] = [];
      for (const p of targetPeople) {
        const file = await exportNyukan311Excel({
          person: p,
          changeDate,
          changeSummary,
          company: companyFields,
          supportOrg: effectiveSupport,
          submissionDate: selectedSubmissionDate,
        });
        files.push(file);
      }
      await finalizePostExportActions('参考様式第3-1-1号（雇用契約変更届）', changeDate);
      onNotify(
        files.length > 1
          ? isJp
            ? `📊 ${files.length}名分の 3-1-1号 を一括出力しました`
            : `📊 Đã xuất ${files.length} file 3-1-1号`
          : isJp
          ? `📊 「${files[0]}」を出力しました`
          : `📊 Đã xuất file "${files[0]}"`,
        'success'
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi xuất Excel 3-1-1号', 'error');
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportExcel16 = async () => {
    setIsExporting(true);
    try {
      const file = await exportNyukan16BesshiExcel({
        personName: person.fullName,
        nationality: person.nationality,
        bilingualLang,
        companyName: companyFields.companyName || '',
        workplaces,
        submissionDate: selectedSubmissionDate,
      });
      await finalizePostExportActions('参考様式第1-6号別紙（就業場所一覧）', changeDate);
      onNotify(
        isJp ? `📊 「${file}」を出力しました` : `📊 Đã xuất file "${file}"`,
        'success'
      );
    } catch (err) {
      onNotify(err instanceof Error ? err.message : 'Lỗi xuất Excel 1-6別紙', 'error');
    } finally {
      setIsExporting(false);
    }
  };

  const triggerSafePrint = async (target: '3-1-2' | '3-1-2-and-3-4' | '3-1-1' | '1-6') => {
    if (target === '1-6') {
      try {
        const model = await extractUnified16BesshiPreviewModel({
          personName: person.fullName,
          nationality: person.nationality,
          bilingualLang,
          companyName: companyFields.companyName || '',
          workplaces,
          submissionDate: selectedSubmissionDate,
        });
        setUnified16Preview(model);
      } catch {
        setUnified16Preview(null);
      }
    }
    setPrintPreviewMode(target);
    document.body.classList.add('nyukan-printing');
    const existingStyle = document.getElementById('nyukan-dynamic-page-style');
    if (existingStyle) existingStyle.remove();
    const pageStyle = document.createElement('style');
    pageStyle.id = 'nyukan-dynamic-page-style';
    pageStyle.textContent =
      target === '1-6'
        ? '@page { size: A4 landscape; margin: 7mm 9mm; }'
        : '@page { size: A4 portrait; margin: 10mm 12mm; }';
    document.head.appendChild(pageStyle);

    const cleanup = () => {
      document.body.classList.remove('nyukan-printing');
      document.getElementById('nyukan-dynamic-page-style')?.remove();
      window.removeEventListener('afterprint', cleanup);
    };
    window.addEventListener('afterprint', cleanup, { once: true });

    setTimeout(() => {
      window.print();
      setTimeout(cleanup, 2000);
    }, 160);
  };

  const needsForm34 = requiresForm34ForReason(reasonCode);

  return (
    <>
      <div className="print:hidden fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
        <div className="flex max-h-[93vh] w-full max-w-5xl flex-col rounded-xl border border-[#E2E8F0] bg-white text-[#0F172A] shadow-2xl">
          {/* Header */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] px-5 py-3.5">
            <div className="flex items-center gap-2.5">
              <FileText className="h-4 w-4 text-[#16A34A]" aria-hidden="true" />
              <div>
                <h3 className="text-sm font-bold text-[#0F172A]">
                  {isJp
                    ? '出入国在留管理庁（入管）届出書類 自動作成センター'
                    : 'Trung tâm Tạo Hồ sơ Nyukan Tự động (3-1-2号 / 3-1-1号 / 1-6別紙)'}
                </h3>
                <p className="text-[11px] text-[#64748B]">
                  {isJp
                    ? '企業マスタ・登録支援機関・営業許可証OCR・母国語対訳からExcel(.xlsx)と印刷用PDFを一括生成'
                    : 'Tự động điền từ Danh bạ DN, Tổ chức hỗ trợ, OCR 営業許可証 & dịch song ngữ (Việt / Myanmar / Anh / Trung)'}
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={onOpenCompanyMasterModal}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-slate-50 px-2.5 py-1.5 text-[11px] font-semibold text-[#0F172A] hover:bg-slate-100 cursor-pointer"
              >
                <Building2 className="h-3.5 w-3.5 text-[#16A34A]" aria-hidden="true" />
                {isJp ? '企業マスタ管理' : 'Danh bạ DN / Hỗ trợ'}
              </button>
              <button
                type="button"
                onClick={() => setShowTemplateMgr((v) => !v)}
                className={`inline-flex items-center gap-1 rounded-lg border px-2.5 py-1.5 text-[11px] font-semibold cursor-pointer ${
                  showTemplateMgr
                    ? 'border-sky-400 bg-sky-100 text-sky-900'
                    : 'border-sky-200 bg-sky-50 text-sky-800 hover:bg-sky-100'
                }`}
              >
                <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
                {isJp ? '🔄 最新Nyukan様式管理・差し替え' : '🔄 Quản lý & Cập nhật Mẫu Nyukan'}
              </button>
              <button
                type="button"
                onClick={onClose}
                className="rounded p-1 text-[#64748B] hover:bg-slate-100 hover:text-[#0F172A] cursor-pointer"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
          </div>

          {/* Mode Tabs */}
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-2 text-xs">
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => setMode('3-1-2')}
                className={`rounded-lg border px-3 py-1.5 font-semibold transition cursor-pointer ${
                  mode === '3-1-2'
                    ? 'border-[#16A34A] bg-emerald-50 text-[#16A34A]'
                    : 'border-[#CBD5E1] bg-white text-[#475569] hover:bg-slate-50'
                }`}
              >
                📄 参考様式第3-1-2号（{isJp ? '雇用契約終了届' : 'Báo nghỉ việc'}
                {batchPeople.length > 1 ? ` · ${batchPeople.length}名一括別紙` : ''}）
              </button>
              <button
                type="button"
                onClick={() => setMode('3-1-1-and-1-6')}
                className={`rounded-lg border px-3 py-1.5 font-semibold transition cursor-pointer ${
                  mode === '3-1-1-and-1-6'
                    ? 'border-[#16A34A] bg-emerald-50 text-[#16A34A]'
                    : 'border-[#CBD5E1] bg-white text-[#475569] hover:bg-slate-50'
                }`}
              >
                📝 参考様式第3-1-1号 &amp; 1-6別紙（
                {isJp ? '契約変更・就業場所対訳' : 'Đổi hợp đồng & Nơi làm việc'}）
              </button>
            </div>

            {printPreviewMode !== 'none' && (
              <span className="text-[11px] font-medium text-emerald-700">
                ✓ {isJp ? '印刷プレビュー生成済み' : 'Đã chuẩn bị bản in PDF'}
              </span>
            )}
          </div>

          {/* Body */}
          <div className="flex-1 space-y-4 overflow-y-auto p-5 text-xs">
            {/* Part 4: Latest Nyukan Official Excel Template Manager */}
            {showTemplateMgr && (
              <div className="rounded-xl border border-sky-200 bg-sky-50/70 p-4 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h4 className="font-bold text-sky-900">
                      {isJp
                        ? '🔄 最新入管庁（ISA）公式Excel様式管理・ラベル自動照合エンジン'
                        : '🔄 Quản lý File Excel Mẫu Chuẩn Nyukan (Nhận diện ô tự động theo nhãn)'}
                    </h4>
                    <p className="text-[11px] text-sky-800">
                      {isJp
                        ? '最新の公式Excel(.xlsx)を一度アップロードすると、罫線・チェック欄を保持したままラベル名（「氏名」「法人番号」等）を自動スキャンして書き出します。'
                        : 'Chỉ cần tải lên file .xlsx chuẩn mới nhất của Nyukan (ISA): hệ thống giữ nguyên khung viền, ô check ☑ và tự động quét nhãn chữ để điền chuẩn xác kể cả khi Nyukan đổi vị trí dòng/cột.'}
                    </p>
                  </div>
                  <a
                    href={ISA_OFFICIAL_FORM_URL}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-1 rounded-lg border border-sky-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                  >
                    <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
                    {isJp ? '出入国在留管理庁 公式ページ' : 'Trang tải mẫu chính thức ISA'}
                  </a>
                </div>

                <input
                  ref={templateFileInputRef}
                  type="file"
                  accept=".xlsx"
                  onChange={(e) => void handleUploadTemplateFile(e)}
                  className="hidden"
                />

                <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                  {(Object.keys(NYUKAN_TEMPLATE_LABELS) as NyukanTemplateType[]).map((tKey) => {
                    const info = NYUKAN_TEMPLATE_LABELS[tKey];
                    const meta = templateMetaMap[tKey];
                    return (
                      <div
                        key={tKey}
                        className="flex items-center justify-between gap-2 rounded-lg border border-sky-200 bg-white p-2.5"
                      >
                        <div className="min-w-0">
                          <div className="font-bold text-[#0F172A]">{info.code}</div>
                          <div className="truncate text-[11px] text-[#64748B]">
                            {isJp ? info.titleJa : info.titleVi}
                          </div>
                          {meta ? (
                            <div className="mt-0.5 flex items-center gap-1 text-[10px] font-semibold text-emerald-700">
                              <CheckCircle2 className="h-3 w-3" aria-hidden="true" />
                              <span className="truncate">{meta.fileName}</span>
                              <span className="text-[#64748B]">
                                ({meta.uploadedAt.slice(0, 10)})
                              </span>
                            </div>
                          ) : BUNDLED_OFFICIAL_TEMPLATE_URLS[tKey] ? (
                            <div className="mt-0.5 flex items-center gap-1 text-[10px] font-semibold text-sky-700">
                              <CheckCircle2 className="h-3 w-3" aria-hidden="true" />
                              <span>
                                {isJp
                                  ? '法務省(ISA)公式Excel様式 標準搭載済み'
                                  : 'Đã tích hợp sẵn file Excel mẫu chuẩn Bộ Tư pháp (Nyukan)'}
                              </span>
                            </div>
                          ) : (
                            <div className="mt-0.5 text-[10px] text-slate-500">
                              {isJp ? '内蔵標準テンプレート使用中' : 'Đang dùng mẫu tích hợp chuẩn'}
                            </div>
                          )}
                        </div>
                        <div className="flex shrink-0 items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              setUploadingTemplateType(tKey);
                              templateFileInputRef.current?.click();
                            }}
                            className="inline-flex items-center gap-1 rounded border border-sky-300 bg-sky-50 px-2 py-1 text-[11px] font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer"
                          >
                            <Upload className="h-3 w-3" aria-hidden="true" />
                            {isJp ? '更新' : 'Tải mẫu mới'}
                          </button>
                          {meta && (
                            <button
                              type="button"
                              title={isJp ? '内蔵テンプレートに戻す' : 'Khôi phục mẫu tích hợp'}
                              onClick={async () => {
                                await removeOfficialNyukanTemplate(tKey);
                                setTemplateMetaMap(loadNyukanTemplateMetaMap());
                              }}
                              className="rounded border border-rose-200 bg-rose-50 p-1 text-rose-700 hover:bg-rose-100 cursor-pointer"
                            >
                              <Trash2 className="h-3 w-3" aria-hidden="true" />
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {/* Common Section: Combined Resignation + Candidate Selector + ① Foreign National Info */}
            <div className="rounded-xl border border-[#E2E8F0] bg-[#F8FAFC] p-4 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <h4 className="font-bold text-[#0F172A]">
                  ① {isJp ? '届出の対象となる特定技能外国人' : 'Thông tin Ứng viên / Người nghỉ việc (特定技能外国人)'}
                </h4>
                <select
                  value={selectedPersonSelectValue}
                  onChange={(e) => handleSelectCandidateChange(e.target.value)}
                  className="max-w-sm rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs font-medium text-[#0F172A]"
                >
                  <option value="">
                    {isJp
                      ? '-- 契約変更・退職者・求職者から選択して補完 --'
                      : '-- Chọn từ Đổi HĐ / Nghỉ việc / Ứng viên để tự điền --'}
                  </option>
                  {contractChanges.length > 0 && (
                    <optgroup label={`【契約変更・転籍管理】 (${contractChanges.length})`}>
                      {contractChanges.map((cc) => (
                        <option key={`cc:${cc.id}`} value={`cc:${cc.id}`}>
                          {cc.fullName}（{cc.companyName || '企業未設定'} / {cc.changeDate || '変更日未定'}）
                        </option>
                      ))}
                    </optgroup>
                  )}
                  {resignations.length > 0 && (
                    <optgroup label={`【退職者管理】 (${resignations.length})`}>
                      {resignations.map((rec) => (
                        <option key={`resig:${rec.id}`} value={`resig:${rec.id}`}>
                          {rec.fullName}（{rec.previousCompany || '企業未設定'} / {rec.resignationDate || '退職日未定'}）
                        </option>
                      ))}
                    </optgroup>
                  )}
                  <optgroup label={`【求職者一覧】 (${candidates.length})`}>
                    {candidates.map((cand) => (
                      <option key={`cand:${cand.id}`} value={`cand:${cand.id}`}>
                        {cand.name} ({cand.nationality || '?'})
                      </option>
                    ))}
                  </optgroup>
                </select>
              </div>

              {mode === '3-1-1-and-1-6' && sameCompanyContractChanges.length >= 2 && (
                <div className="rounded-lg border border-sky-200 bg-sky-50/80 p-2.5 space-y-1.5">
                  <div className="flex items-center justify-between gap-2 text-[11px] font-bold text-sky-900">
                    <span className="inline-flex items-center gap-1">
                      <Users className="h-3.5 w-3.5" aria-hidden="true" />
                      {isJp
                        ? `同一企業（${companyFields.companyName}）の契約変更対象者を複数選択（3-1-1号一括作成）`
                        : `Chọn nhiều nhân sự cùng công ty (${companyFields.companyName}) để xuất gộp 3-1-1`}
                    </span>
                    <span className="text-[10px] font-semibold text-sky-700">
                      {selectedCcIds.length}名選択中
                    </span>
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {sameCompanyContractChanges.map((cc) => {
                      const checked = selectedCcIds.includes(cc.id);
                      return (
                        <label
                          key={cc.id}
                          className={`inline-flex items-center gap-1.5 rounded border px-2 py-1 text-[11px] cursor-pointer ${
                            checked
                              ? 'border-emerald-400 bg-emerald-50 font-semibold text-emerald-900'
                              : 'border-slate-300 bg-white text-[#334155]'
                          }`}
                        >
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={(e) => handleToggleBatchContractChange(cc, e.target.checked)}
                            className="accent-[#16A34A]"
                          />
                          <span>{cc.fullName}</span>
                          {cc.changeDate && (
                            <span className="text-[10px] text-[#64748B]">({cc.changeDate})</span>
                          )}
                        </label>
                      );
                    })}
                  </div>
                </div>
              )}

              {mode === '3-1-2' && sameCompanyResignations.length >= 2 && (
                <div className="rounded-lg border border-sky-200 bg-sky-50/80 p-2.5 space-y-1.5">
                  <div className="flex items-center justify-between gap-2 text-[11px] font-bold text-sky-900">
                    <span className="inline-flex items-center gap-1">
                      <Users className="h-3.5 w-3.5" aria-hidden="true" />
                      {isJp
                        ? `同一企業（${companyFields.companyName}）の退職者を複数選択（3-1号別紙自動作成）`
                        : `Chọn nhiều người cùng công ty (${companyFields.companyName}) để tạo 3-1号別紙`}
                    </span>
                    <span className="text-[10px] font-semibold text-sky-700">
                      {selectedResigIds.length}名選択中
                    </span>
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {sameCompanyResignations.map((r) => {
                      const checked = selectedResigIds.includes(r.id);
                      return (
                        <label
                          key={r.id}
                          className={`inline-flex items-center gap-1.5 rounded border px-2 py-1 text-[11px] cursor-pointer ${
                            checked
                              ? 'border-emerald-400 bg-emerald-50 font-semibold text-emerald-900'
                              : 'border-slate-300 bg-white text-[#334155]'
                          }`}
                        >
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={(e) => handleToggleBatchResignation(r, e.target.checked)}
                            className="accent-[#16A34A]"
                          />
                          <span>{r.fullName}</span>
                          {r.resignationDate && (
                            <span className="text-[10px] text-[#64748B]">({r.resignationDate})</span>
                          )}
                        </label>
                      );
                    })}
                  </div>
                </div>
              )}

              {batchPeople.length > 1 ? (
                <div className="space-y-2">
                  <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-[11px] font-semibold text-emerald-800">
                    {isJp
                      ? `✅ 同一企業の退職者 ${batchPeople.length}名が選択されています（参考様式第3-1号別紙を自動添付）`
                      : `✅ Đang chọn ${batchPeople.length} người cùng công ty — sẽ tự động tạo thêm Phụ lục danh sách (参考様式第3-1号別紙)`}
                  </div>
                  <div className="overflow-x-auto rounded-lg border border-[#E2E8F0] bg-white">
                    <table className="w-full border-collapse text-left text-[11px]">
                      <thead className="bg-slate-50 text-[#475569]">
                        <tr>
                          <th className="border-b px-2 py-1.5">氏名（ローマ字）</th>
                          <th className="border-b px-2 py-1.5">性別</th>
                          <th className="border-b px-2 py-1.5">生年月日</th>
                          <th className="border-b px-2 py-1.5">国籍</th>
                          <th className="border-b px-2 py-1.5">在留カード番号</th>
                          <th className="border-b px-2 py-1.5">住居地</th>
                          <th className="border-b px-2 py-1.5">特定産業分野</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y">
                        {batchPeople.map((bp, idx) => (
                          <tr key={`${bp.fullName}_${idx}`}>
                            <td className="px-2 py-1.5 font-semibold">{bp.fullName}</td>
                            <td className="px-2 py-1.5">
                              <input
                                type="text"
                                value={bp.gender}
                                onChange={(e) =>
                                  setBatchPeople((prev) =>
                                    prev.map((item, i) =>
                                      i === idx ? { ...item, gender: e.target.value } : item
                                    )
                                  )
                                }
                                className="w-12 rounded border px-1 py-0.5"
                              />
                            </td>
                            <td className="px-2 py-1.5">
                              <input
                                type="date"
                                value={bp.birthDate}
                                onChange={(e) =>
                                  setBatchPeople((prev) =>
                                    prev.map((item, i) =>
                                      i === idx ? { ...item, birthDate: e.target.value } : item
                                    )
                                  )
                                }
                                className="rounded border px-1 py-0.5"
                              />
                            </td>
                            <td className="px-2 py-1.5">{bp.nationality}</td>
                            <td className="px-2 py-1.5">
                              <input
                                type="text"
                                value={bp.residenceCardNumber}
                                onChange={(e) =>
                                  setBatchPeople((prev) =>
                                    prev.map((item, i) =>
                                      i === idx
                                        ? { ...item, residenceCardNumber: e.target.value.toUpperCase() }
                                        : item
                                    )
                                  )
                                }
                                placeholder="AB12345678CD"
                                className="w-28 rounded border px-1 py-0.5 font-mono"
                              />
                            </td>
                            <td className="px-2 py-1.5">
                              <input
                                type="text"
                                value={bp.address || ''}
                                onChange={(e) =>
                                  setBatchPeople((prev) =>
                                    prev.map((item, i) =>
                                      i === idx ? { ...item, address: e.target.value } : item
                                    )
                                  )
                                }
                                className="w-36 rounded border px-1 py-0.5"
                              />
                            </td>
                            <td className="px-2 py-1.5">{bp.industry || '-'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              ) : (
                <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-4">
                  <div className="sm:col-span-2">
                    <label className="mb-0.5 block font-semibold text-[#475569]">
                      氏名（ローマ字）
                    </label>
                    <input
                      type="text"
                      value={person.fullName}
                      onChange={(e) => setPerson((p) => ({ ...p, fullName: e.target.value }))}
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">性別</label>
                    <select
                      value={/女/.test(person.gender) ? '女' : '男'}
                      onChange={(e) => setPerson((p) => ({ ...p, gender: e.target.value }))}
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    >
                      <option value="男">男</option>
                      <option value="女">女</option>
                    </select>
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">生年月日</label>
                    <input
                      type="date"
                      value={person.birthDate}
                      onChange={(e) => setPerson((p) => ({ ...p, birthDate: e.target.value }))}
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                    {person.birthDate && (
                      <div className="mt-0.5 text-[10px] text-[#64748B]">
                        西暦: {formatDateSeireki(person.birthDate, 'spaced')}
                      </div>
                    )}
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">国籍・地域</label>
                    <input
                      type="text"
                      value={person.nationality}
                      onChange={(e) => {
                        const val = e.target.value;
                        const nextLang = getBilingualLangForNationality(val);
                        setPerson((p) => ({ ...p, nationality: val }));
                        setBilingualLang(nextLang);
                        if (nextLang !== bilingualLang && workplaces.length > 0) {
                          setWorkplaces((prev) =>
                            prev.map((wp) => {
                              const cleanStoreJa = stripForeignAnnotationsFromJaText(wp.storeNameJa);
                              const cleanAddrJa = stripForeignAnnotationsFromJaText(wp.addressJa);
                              return {
                                ...wp,
                                storeNameJa: cleanStoreJa,
                                addressJa: cleanAddrJa,
                                ...translateWorkplaceEntryLocally(cleanStoreJa, cleanAddrJa, nextLang),
                              };
                            })
                          );
                        }
                      }}
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">
                      在留カード番号
                    </label>
                    <input
                      type="text"
                      maxLength={12}
                      value={person.residenceCardNumber}
                      onChange={(e) =>
                        setPerson((p) => ({
                          ...p,
                          residenceCardNumber: e.target.value
                            .replace(/[^A-Za-z0-9]/g, '')
                            .toUpperCase()
                            .slice(0, 12),
                        }))
                      }
                      placeholder="AB12345678CD"
                      className={`w-full rounded-lg border px-2.5 py-1.5 font-mono ${
                        person.residenceCardNumber &&
                        !isValidResidenceCardNumber(person.residenceCardNumber)
                          ? 'border-rose-400 bg-rose-50'
                          : 'border-[#CBD5E1] bg-white'
                      }`}
                    />
                    {person.residenceCardNumber &&
                      !isValidResidenceCardNumber(person.residenceCardNumber) && (
                        <div className="mt-0.5 text-[10px] font-semibold text-rose-700">
                          ⚠️ 英字2桁＋数字8桁＋英字2桁の12桁を入力してください
                        </div>
                      )}
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">在留期限</label>
                    <input
                      type="date"
                      value={person.visaExpiry || ''}
                      onChange={(e) => setPerson((p) => ({ ...p, visaExpiry: e.target.value }))}
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                    {person.visaExpiry && (
                      <div className="mt-0.5 text-[10px] text-[#64748B]">
                        西暦: {formatDateSeireki(person.visaExpiry, 'spaced')}
                      </div>
                    )}
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">在留期間</label>
                    <input
                      type="text"
                      value={person.visaPeriod ?? ''}
                      onChange={(e) => setPerson((p) => ({ ...p, visaPeriod: e.target.value }))}
                      placeholder="1年 / 3年（未入力時は在留期限）"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">在留資格</label>
                    <input
                      type="text"
                      value={person.visaStatus ?? ''}
                      onChange={(e) => setPerson((p) => ({ ...p, visaStatus: e.target.value }))}
                      placeholder="特定技能1号"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                  </div>
                  <div className="sm:col-span-2">
                    <label className="mb-0.5 block font-semibold text-[#475569]">
                      住居地（在留カード）
                    </label>
                    <input
                      type="text"
                      value={person.address || ''}
                      onChange={(e) => setPerson((p) => ({ ...p, address: e.target.value }))}
                      placeholder="東京都新宿区..."
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">特定産業分野</label>
                    <input
                      type="text"
                      value={person.industry}
                      onChange={(e) => {
                        const ind = e.target.value;
                        setPerson((p) => ({
                          ...p,
                          industry: ind,
                          jobCategory: p.jobCategory || mapIndustryToDefaultJobCategory(ind),
                        }));
                      }}
                      placeholder="外食業 / 介護..."
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">業務区分</label>
                    <input
                      type="text"
                      value={person.jobCategory}
                      onChange={(e) => setPerson((p) => ({ ...p, jobCategory: e.target.value }))}
                      placeholder="外食全般 / 身体介護等"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                    />
                  </div>
                </div>
              )}
            </div>

            {/* Section ②: Form-Specific Details */}
            {mode === '3-1-2' ? (
              <div className="space-y-4">
                <div className="rounded-xl border border-[#E2E8F0] bg-white p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <h4 className="font-bold text-[#0F172A]">
                      ② {isJp ? '特定技能雇用契約の終了の内容（自動チェック）' : 'Nội dung chấm dứt hợp đồng (参考様式第3-1-2号)'}
                    </h4>
                    {needsForm34 && (
                      <span className="rounded border border-amber-300 bg-amber-50 px-2 py-0.5 text-[11px] font-bold text-amber-800">
                        ⚠️ 第3-4号（受入れ困難届）も必要
                      </span>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-2 text-[11px]">
                    <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-1 font-semibold text-emerald-800">
                      ☑ 特定技能雇用契約の終了
                    </span>
                    <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-1 font-semibold text-emerald-800">
                      ☑ Ａ 契約の終了
                    </span>
                  </div>
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-4">
                    <div>
                      <label className="mb-0.5 block font-semibold text-[#475569]">
                        雇用契約終了年月日
                      </label>
                      <input
                        type="date"
                        value={terminationDate}
                        onChange={(e) => {
                          const v = e.target.value;
                          setTerminationDate(v);
                          if (!supportEndDate || supportEndDate === terminationDate) {
                            setSupportEndDate(v);
                          }
                          if (!occurrenceDate34 || occurrenceDate34 === terminationDate) {
                            setOccurrenceDate34(v);
                          }
                        }}
                        className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5"
                      />
                    </div>
                    <div>
                      <label className="mb-0.5 block font-semibold text-[#475569]">
                        支援委託契約終了日
                      </label>
                      <input
                        type="date"
                        value={supportEndDate}
                        onChange={(e) => setSupportEndDate(e.target.value)}
                        className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5"
                      />
                    </div>
                    <div>
                      <label className="mb-0.5 block font-semibold text-[#475569]">届出方法</label>
                      <select
                        value={submissionMethod}
                        onChange={(e) => setSubmissionMethod(e.target.value)}
                        className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                      >
                        {NYUKAN_SUBMISSION_METHODS.map((m) => (
                          <option key={m} value={m}>
                            {m}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="mb-0.5 block font-semibold text-[#475569]">終了区分</label>
                      <select
                        value={reasonCategory}
                        onChange={(e) =>
                          setReasonCategory(e.target.value as 'foreigner' | 'employer')
                        }
                        className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                      >
                        <option value="foreigner">☑ 外国人の都合による終了</option>
                        <option value="employer">☑ 受入機関の都合による終了</option>
                      </select>
                    </div>
                  </div>
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                    <div>
                      <label className="mb-0.5 block font-semibold text-[#475569]">終了事由コード</label>
                      <select
                        value={reasonCode}
                        onChange={(e) => {
                          const nextCode = e.target.value;
                          setReasonCode(nextCode);
                          if (/^02/.test(nextCode)) setReasonCategory('employer');
                          else setReasonCategory('foreigner');
                          setReason34Detail(buildDefaultReason34Text(nextCode));
                        }}
                        className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5"
                      >
                        {!NYUKAN_REASON_OPTIONS.includes(reasonCode as (typeof NYUKAN_REASON_OPTIONS)[number]) && (
                          <option value={reasonCode}>☑ {reasonCode}</option>
                        )}
                        {NYUKAN_REASON_OPTIONS.map((opt) => (
                          <option key={opt} value={opt}>
                            ☑ {opt}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="mb-0.5 block font-semibold text-[#475569]">
                        具体的理由・備考（3-1-2号用）
                      </label>
                      <input
                        type="text"
                        value={reasonDetailNote}
                        onChange={(e) => setReasonDetailNote(e.target.value)}
                        className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5"
                      />
                    </div>
                  </div>
                </div>

                {needsForm34 && (
                  <div className="rounded-xl border border-amber-300 bg-amber-50/50 p-4 space-y-2.5">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <h4 className="font-bold text-amber-900">
                        📄 参考様式第3-4号（受入れ困難に係る届出書 · 期間満了以外の途中退職用）
                      </h4>
                      <span className="rounded border border-amber-300 bg-white px-2 py-0.5 text-[10px] font-semibold text-amber-800">
                        {isJp ? '3-1-2号と一括出力可能' : 'Xuất kèm tự động cùng 3-1-2号'}
                      </span>
                    </div>
                    <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-3">
                      <div>
                        <label className="mb-0.5 block font-semibold text-amber-950">
                          受入れ困難事由発生年月日
                        </label>
                        <input
                          type="date"
                          value={occurrenceDate34}
                          onChange={(e) => setOccurrenceDate34(e.target.value)}
                          className="w-full rounded-lg border border-amber-300 bg-white px-2.5 py-1.5"
                        />
                      </div>
                      <div className="sm:col-span-2">
                        <label className="mb-0.5 block font-semibold text-amber-950">
                          受入れが困難となった理由
                        </label>
                        <input
                          type="text"
                          value={reason34Detail}
                          onChange={(e) => setReason34Detail(e.target.value)}
                          className="w-full rounded-lg border border-amber-300 bg-white px-2.5 py-1.5"
                        />
                      </div>
                    </div>
                    <div>
                      <label className="mb-0.5 block font-semibold text-amber-950">
                        転職支援・その他講じた措置（登録支援機関によるフォロー内容）
                      </label>
                      <textarea
                        rows={2}
                        value={transferSupportMeasures}
                        onChange={(e) => setTransferSupportMeasures(e.target.value)}
                        className="w-full rounded-lg border border-amber-300 bg-white px-2.5 py-1.5"
                      />
                    </div>
                  </div>
                )}
              </div>
            ) : (
              <div className="space-y-4">
                {/* 3-1-1 Details */}
                <div className="rounded-xl border border-[#E2E8F0] bg-white p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <h4 className="font-bold text-[#0F172A]">
                      ② 参考様式第3-1-1号（契約変更の内容）
                    </h4>
                    <span className="rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-emerald-800">
                      ☑ II. 就業の場所（自動チェック）
                    </span>
                  </div>
                  <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                    <div>
                      <label className="mb-0.5 block font-semibold text-[#475569]">
                        変更年月日
                      </label>
                      <input
                        type="date"
                        value={changeDate}
                        onChange={(e) => setChangeDate(e.target.value)}
                        className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5"
                      />
                    </div>
                    <div className="sm:col-span-2">
                      <label className="mb-0.5 block font-semibold text-[#475569]">
                        変更内容の概要
                      </label>
                      <input
                        type="text"
                        value={changeSummary}
                        onChange={(e) => setChangeSummary(e.target.value)}
                        className="w-full rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5"
                      />
                    </div>
                  </div>
                </div>

                {/* 1-6別紙 Bilingual Workplace List + 営業許可証 OCR */}
                <div className="rounded-xl border border-emerald-200 bg-emerald-50/30 p-4 space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div>
                      <h4 className="font-bold text-[#0F172A]">
                        Ⅱ．就業の場所の一覧（参考様式第1-6号別紙 · 日英/日越/日緬/日中 対訳）
                      </h4>
                      <p className="text-[11px] text-[#64748B]">
                        {isJp
                          ? '「営業許可証」(PDF/画像) や既存の「1-6別紙」(.xlsx/.pdf) を一括読み込みして自動翻訳・追記できます。'
                          : 'Tải lên 1 hoặc nhiều ảnh/PDF 営業許可証 (hoặc file 1-6別紙 cũ) để AI đọc 営業所の名称・所在地 và dịch song ngữ ngay.'}
                      </p>
                    </div>

                    <div className="flex flex-wrap items-center gap-2">
                      <div className="inline-flex items-center gap-1 rounded-lg border border-[#CBD5E1] bg-white px-2 py-1">
                        <Globe className="h-3.5 w-3.5 text-[#16A34A]" aria-hidden="true" />
                        <select
                          value={bilingualLang}
                          onChange={(e) =>
                            void handleRetranslateAllWorkplaces(e.target.value as NyukanBilingualLang)
                          }
                          className="bg-transparent text-[11px] font-semibold text-[#0F172A] focus:outline-none"
                        >
                          {BILINGUAL_LANG_OPTIONS.map((opt) => (
                            <option key={opt.code} value={opt.code}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>

                      <input
                        ref={licenseInputRef}
                        type="file"
                        multiple
                        accept=".pdf,.xlsx,.xls,image/*"
                        onChange={(e) => void handleUploadLicenseOrBesshi(e)}
                        className="hidden"
                      />
                      <button
                        type="button"
                        disabled={isExtractingLicense}
                        onClick={() => licenseInputRef.current?.click()}
                        className="inline-flex items-center gap-1.5 rounded-lg bg-[#16A34A] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
                      >
                        {isExtractingLicense ? (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                        ) : (
                          <Upload className="h-3.5 w-3.5" aria-hidden="true" />
                        )}
                        {isJp
                          ? '営業許可証 / 旧1-6別紙を読込 (複数可)'
                          : 'Đọc 営業許可証 / 1-6別紙 (nhiều file)'}
                      </button>

                      <button
                        type="button"
                        disabled={isTranslating || workplaces.length === 0}
                        onClick={() => void handleRetranslateAllWorkplaces(bilingualLang)}
                        className="inline-flex items-center gap-1 rounded-lg border border-sky-300 bg-sky-50 px-2.5 py-1.5 text-[11px] font-semibold text-sky-800 hover:bg-sky-100 disabled:opacity-50 cursor-pointer"
                      >
                        {isTranslating && (
                          <Loader2 className="h-3 w-3 animate-spin" aria-hidden="true" />
                        )}
                        {isJp ? 'AI再翻訳' : 'Dịch lại bảng'}
                      </button>

                      <button
                        type="button"
                        onClick={() =>
                          setWorkplaces((prev) => [
                            ...prev,
                            {
                              id: `wp_manual_${Date.now()}`,
                              storeNameJa: '',
                              addressJa: '',
                              storeNameTranslated: '',
                              addressTranslated: '',
                              phone: '',
                            },
                          ])
                        }
                        className="inline-flex items-center gap-1 rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[11px] font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                      >
                        <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                        {isJp ? '行を追加' : 'Thêm dòng'}
                      </button>
                    </div>
                  </div>

                  {workplaces.length === 0 ? (
                    <div className="rounded-lg border border-dashed border-emerald-300 bg-white p-5 text-center text-[#64748B]">
                      {isJp
                        ? '上の「営業許可証 / 旧1-6別紙を読込」または「行を追加」から就業場所を追加してください。'
                        : 'Chưa có địa điểm làm việc nào. Hãy tải 営業許可証 hoặc bấm "Thêm dòng" để nhập.'}
                    </div>
                  ) : (
                    <div className="overflow-x-auto rounded-lg border border-[#E2E8F0] bg-white">
                      <table className="w-full border-collapse text-left text-[11px]">
                        <thead className="bg-slate-50 text-[#475569]">
                          <tr>
                            <th className="border-b px-2 py-1.5 w-8">#</th>
                            <th className="border-b px-2 py-1.5">事業所の名称（日本語）</th>
                            <th className="border-b px-2 py-1.5">事業所の名称（母国語対訳）</th>
                            <th className="border-b px-2 py-1.5">所在地（日本語）</th>
                            <th className="border-b px-2 py-1.5">所在地（母国語対訳）</th>
                            <th className="border-b px-2 py-1.5 w-32">連絡先（電話番号）</th>
                            <th className="border-b px-2 py-1.5 w-8"></th>
                          </tr>
                        </thead>
                        <tbody className="divide-y">
                          {workplaces.map((wp, idx) => (
                            <tr key={wp.id}>
                              <td className="px-2 py-1.5 text-[#64748B]">{idx + 1}</td>
                              <td className="px-1.5 py-1">
                                <input
                                  type="text"
                                  value={wp.storeNameJa}
                                  onChange={(e) =>
                                    setWorkplaces((prev) =>
                                      prev.map((row) =>
                                        row.id === wp.id
                                          ? { ...row, storeNameJa: e.target.value }
                                          : row
                                      )
                                    )
                                  }
                                  className="w-full rounded border border-[#CBD5E1] px-2 py-1"
                                />
                              </td>
                              <td className="px-1.5 py-1">
                                <input
                                  type="text"
                                  value={wp.storeNameTranslated}
                                  onChange={(e) =>
                                    setWorkplaces((prev) =>
                                      prev.map((row) =>
                                        row.id === wp.id
                                          ? { ...row, storeNameTranslated: e.target.value }
                                          : row
                                      )
                                    )
                                  }
                                  className="w-full rounded border border-[#CBD5E1] px-2 py-1"
                                />
                              </td>
                              <td className="px-1.5 py-1">
                                <input
                                  type="text"
                                  value={wp.addressJa}
                                  onChange={(e) =>
                                    setWorkplaces((prev) =>
                                      prev.map((row) =>
                                        row.id === wp.id
                                          ? { ...row, addressJa: e.target.value }
                                          : row
                                      )
                                    )
                                  }
                                  className="w-full rounded border border-[#CBD5E1] px-2 py-1"
                                />
                              </td>
                              <td className="px-1.5 py-1">
                                <input
                                  type="text"
                                  value={wp.addressTranslated}
                                  onChange={(e) =>
                                    setWorkplaces((prev) =>
                                      prev.map((row) =>
                                        row.id === wp.id
                                          ? { ...row, addressTranslated: e.target.value }
                                          : row
                                      )
                                    )
                                  }
                                  className="w-full rounded border border-[#CBD5E1] px-2 py-1"
                                />
                              </td>
                              <td className="px-1.5 py-1">
                                <input
                                  type="text"
                                  value={wp.phone || ''}
                                  placeholder={isJp ? '空欄可（手書き用）' : 'Để trống / tự điền'}
                                  onChange={(e) =>
                                    setWorkplaces((prev) =>
                                      prev.map((row) =>
                                        row.id === wp.id
                                          ? { ...row, phone: e.target.value }
                                          : row
                                      )
                                    )
                                  }
                                  className="w-full rounded border border-[#CBD5E1] px-2 py-1 font-mono text-[10px]"
                                />
                              </td>
                              <td className="px-1.5 py-1 text-center">
                                <button
                                  type="button"
                                  onClick={() =>
                                    setWorkplaces((prev) => prev.filter((row) => row.id !== wp.id))
                                  }
                                  className="rounded p-1 text-rose-600 hover:bg-rose-50 cursor-pointer"
                                >
                                  <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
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
            )}

            {/* Section ③ Company & c Support Org */}
            <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
              <div className="rounded-xl border border-[#E2E8F0] bg-[#F8FAFC] p-4 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <h4 className="font-bold text-[#0F172A]">
                    ③ 届出機関（受入企業）
                  </h4>
                  <select
                    value={selectedCompanyId}
                    onChange={(e) => handleSelectCompanyMaster(e.target.value)}
                    className="max-w-[210px] rounded-lg border border-[#CBD5E1] bg-white px-2 py-1 text-[11px]"
                  >
                    <option value="">-- 企業マスタから選択 --</option>
                    {companies.map((cItem) => (
                      <option key={cItem.id} value={cItem.id}>
                        {cItem.companyName}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">法人番号（13桁）</label>
                    <input
                      type="text"
                      value={companyFields.corporateNumber || ''}
                      onChange={(e) =>
                        setCompanyFields((f) => ({ ...f, corporateNumber: e.target.value }))
                      }
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1 font-mono"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">担当者</label>
                    <input
                      type="text"
                      value={companyFields.contactPerson || ''}
                      onChange={(e) =>
                        setCompanyFields((f) => ({ ...f, contactPerson: e.target.value }))
                      }
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1"
                    />
                  </div>
                </div>
                <div>
                  <label className="mb-0.5 block font-semibold text-[#475569]">
                    機関の氏名又は名称
                  </label>
                  <input
                    type="text"
                    value={companyFields.companyName || ''}
                    onChange={(e) =>
                      setCompanyFields((f) => ({ ...f, companyName: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1"
                  />
                </div>
                <div className="grid grid-cols-3 gap-2">
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">郵便番号</label>
                    <input
                      type="text"
                      value={companyFields.postalCode || ''}
                      onChange={(e) =>
                        setCompanyFields((f) => ({ ...f, postalCode: e.target.value }))
                      }
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2 py-1"
                    />
                  </div>
                  <div className="col-span-2">
                    <label className="mb-0.5 block font-semibold text-[#475569]">電話番号</label>
                    <input
                      type="text"
                      value={companyFields.phone || ''}
                      onChange={(e) =>
                        setCompanyFields((f) => ({ ...f, phone: e.target.value }))
                      }
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2 py-1"
                    />
                  </div>
                </div>
                <div>
                  <label className="mb-0.5 block font-semibold text-[#475569]">機関の住所</label>
                  <input
                    type="text"
                    value={companyFields.address || ''}
                    onChange={(e) =>
                      setCompanyFields((f) => ({ ...f, address: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1"
                  />
                </div>
              </div>

              <div className="rounded-xl border border-[#E2E8F0] bg-[#F8FAFC] p-4 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <h4 className="font-bold text-[#0F172A]">
                    ｃ 登録支援機関
                  </h4>
                  <select
                    value={selectedSupportId}
                    onChange={(e) => handleSelectSupportOrg(e.target.value)}
                    className="max-w-[210px] rounded-lg border border-[#CBD5E1] bg-white px-2 py-1 text-[11px]"
                  >
                    <option value="">-- 登録支援機関を選択 --</option>
                    {supportOrgs.map((sup) => (
                      <option key={sup.id} value={sup.id}>
                        {sup.organizationName} {sup.isDefault ? '★' : ''}
                      </option>
                    ))}
                  </select>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">登録番号</label>
                    <input
                      type="text"
                      value={supportFields.registrationNumber || ''}
                      onChange={(e) =>
                        setSupportFields((f) => ({ ...f, registrationNumber: e.target.value }))
                      }
                      placeholder="19登-000000"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1 font-mono"
                    />
                  </div>
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">法人番号（13桁）</label>
                    <input
                      type="text"
                      value={supportFields.corporateNumber || ''}
                      onChange={(e) =>
                        setSupportFields((f) => ({ ...f, corporateNumber: e.target.value }))
                      }
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1 font-mono"
                    />
                  </div>
                </div>
                <div>
                  <label className="mb-0.5 block font-semibold text-[#475569]">
                    機関の氏名又は名称
                  </label>
                  <input
                    type="text"
                    value={supportFields.organizationName || ''}
                    onChange={(e) =>
                      setSupportFields((f) => ({ ...f, organizationName: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1"
                  />
                </div>
                <div className="grid grid-cols-3 gap-2">
                  <div>
                    <label className="mb-0.5 block font-semibold text-[#475569]">郵便番号</label>
                    <input
                      type="text"
                      value={supportFields.postalCode || ''}
                      onChange={(e) =>
                        setSupportFields((f) => ({ ...f, postalCode: e.target.value }))
                      }
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2 py-1"
                    />
                  </div>
                  <div className="col-span-2">
                    <label className="mb-0.5 block font-semibold text-[#475569]">電話番号</label>
                    <input
                      type="text"
                      value={supportFields.phone || ''}
                      onChange={(e) =>
                        setSupportFields((f) => ({ ...f, phone: e.target.value }))
                      }
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2 py-1"
                    />
                  </div>
                </div>
                <div>
                  <label className="mb-0.5 block font-semibold text-[#475569]">機関の住所</label>
                  <input
                    type="text"
                    value={supportFields.address || ''}
                    onChange={(e) =>
                      setSupportFields((f) => ({ ...f, address: e.target.value }))
                    }
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1"
                  />
                </div>
              </div>
            </div>
            {/* Always-Visible Eigyo Share Message Composer */}
            <div className="space-y-2.5">
              {completedStatusNotice && (
                <div className="rounded-lg border border-emerald-300 bg-emerald-50 px-3 py-1.5 text-xs font-bold text-emerald-800">
                  {completedStatusNotice}
                </div>
              )}
              <EigyoMessageComposer
                title={
                  isJp
                    ? '📨 営業共有用メッセージ（プレビュー＆直接編集）'
                    : '📨 Tin nhắn báo Eigyo (Xem trước & Chỉnh sửa trực tiếp)'
                }
                subtitle={
                  isJp
                    ? '出力前後いつでも文面調整・ワンクリック切替・AI書き換えができます。'
                    : 'Luôn hiển thị sẵn để kiểm tra, chỉnh nhanh 1-click hoặc nhờ AI viết lại trước khi copy.'
                }
                value={eigyoShareText}
                onChange={(nextVal) => {
                  setEigyoShareText(nextVal);
                  setEigyoShareEdited(true);
                }}
                initialText={defaultEigyoShareText}
                onReset={() => {
                  setEigyoShareEdited(false);
                  setEigyoShareText(defaultEigyoShareText);
                  setActiveEigyoPreset(defaultEigyoPresetId);
                }}
                presets={[
                  { id: 'nyukan_single', label: '📄 退職届（1名・標準）' },
                  { id: 'nyukan_batch', label: '👥 複数名まとめ連絡' },
                  { id: 'nyukan_change', label: '🏢 事業所変更' },
                  { id: 'nyukan_urgent', label: '⚡ 至急・早め対応依頼' },
                ]}
                activePresetId={activeEigyoPreset}
                onSelectPreset={(presetId) => {
                  const typedId = presetId as NyukanEigyoPresetId;
                  setActiveEigyoPreset(typedId);
                  setEigyoShareEdited(true);
                  const nextMsg = buildNyukanEigyoPresetMessage(typedId, {
                    companyName: companyFields.companyName,
                    peopleNames: targetNamesList,
                    formTypeLabel:
                      mode === '3-1-2'
                        ? '参考様式第3-1-2号'
                        : '参考様式第3-1-1号・1-6別紙',
                    currentText: eigyoShareText,
                  });
                  setEigyoShareText(nextMsg);
                }}
                contextType="nyukan"
                metadata={{
                  companyName: companyFields.companyName,
                  candidateName: person.fullName,
                  peopleCount: targetNamesList.length || 1,
                  formTypeLabel:
                    mode === '3-1-2'
                      ? '参考様式第3-1-2号・第3-4号'
                      : '参考様式第3-1-1号・1-6別紙',
                }}
                lang={lang}
                rows={6}
                onNotify={onNotify}
              />
            </div>
          </div>

          {/* Footer Action Bar */}
          <div className="flex flex-col gap-2 border-t border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3 text-xs">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-3">
                <span className="text-[11px] text-[#64748B]">
                  ※ 公式Excel様式保持・西暦出力・作成年月日・署名欄はデフォルト空欄です。
                </span>
                <label className="inline-flex items-center gap-1.5 rounded border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-[#334155] cursor-pointer">
                  <input
                    type="checkbox"
                    checked={includeSubmissionDate}
                    onChange={(e) => setIncludeSubmissionDate(e.target.checked)}
                    className="accent-[#16A34A]"
                  />
                  {isJp
                    ? '届出日・作成日を今日の日付で自動入力'
                    : 'Điền sẵn ngày lập đơn (mặc định để trống)'}
                </label>
                {((selectedResigIds.length > 0 && onMarkResignationComplete) ||
                  (selectedCcIds.length > 0 && onMarkContractChangeComplete)) && (
                  <label className="inline-flex items-center gap-1.5 rounded border border-emerald-200 bg-white px-2 py-1 text-[11px] font-semibold text-emerald-800 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={markCompleteOnExport}
                      onChange={(e) => setMarkCompleteOnExport(e.target.checked)}
                      className="accent-[#16A34A]"
                    />
                    Excel出力と同時に『手続完了』にする
                  </label>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {((selectedResigIds.length > 0 && onMarkResignationComplete) ||
                  (selectedCcIds.length > 0 && onMarkContractChangeComplete)) && (
                  <button
                    type="button"
                    onClick={() => void handleMarkSelectedComplete()}
                    className="inline-flex items-center gap-1 rounded-lg border border-emerald-500 bg-emerald-100 px-3 py-2 text-[11px] font-bold text-emerald-900 hover:bg-emerald-200 cursor-pointer"
                  >
                    <CheckCircle2 className="h-3.5 w-3.5" aria-hidden="true" />
                    {Math.max(selectedResigIds.length, selectedCcIds.length) > 1
                      ? `✅ ${Math.max(selectedResigIds.length, selectedCcIds.length)}名の書類を『手続完了』にする`
                      : '✅ この人の書類を『手続完了』にする'}
                  </button>
                )}
              </div>
            </div>

            {mode === '3-1-2' ? (
              <div className="flex flex-wrap items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => void triggerSafePrint('3-1-2')}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                >
                  <Printer className="h-3.5 w-3.5" aria-hidden="true" />
                  🖨️ PDF / 印刷 (3-1-2号)
                </button>
                <button
                  type="button"
                  disabled={isExporting}
                  onClick={() => void handleExportExcel312()}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-600 bg-emerald-50 px-3 py-2 font-semibold text-emerald-800 hover:bg-emerald-100 disabled:opacity-50 cursor-pointer"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
                  📥 3-1-2号 (.xlsx)
                </button>
                {needsForm34 && (
                  <>
                    <button
                      type="button"
                      onClick={() => void triggerSafePrint('3-1-2-and-3-4')}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 font-semibold text-amber-900 hover:bg-amber-100 cursor-pointer"
                    >
                      <Printer className="h-3.5 w-3.5" aria-hidden="true" />
                      🖨️ PDF/印刷 (3-1-2＋3-4)
                    </button>
                    <button
                      type="button"
                      disabled={isExporting}
                      onClick={() => void handleExportExcel34Only()}
                      className="inline-flex items-center gap-1 rounded-lg border border-amber-400 bg-white px-3 py-2 font-semibold text-amber-800 hover:bg-amber-50 disabled:opacity-50 cursor-pointer"
                    >
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                      📥 3-4号 (.xlsx)
                    </button>
                    <button
                      type="button"
                      disabled={isExporting}
                      onClick={() => void handleExportExcel312And34Bundle()}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-[#16A34A] px-3.5 py-2 font-semibold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
                    >
                      {isExporting ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                      ) : (
                        <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
                      )}
                      📦 一括出力: 3-1-2号＋3-4号 (.xlsx)
                    </button>
                  </>
                )}
              </div>
            ) : (
              <div className="flex flex-wrap items-center justify-end gap-2">
                <button
                  type="button"
                  onClick={() => void triggerSafePrint('3-1-1')}
                  className="inline-flex items-center gap-1 rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                >
                  <Printer className="h-3.5 w-3.5" aria-hidden="true" />
                  🖨️ PDF/印刷 (3-1-1)
                </button>
                <button
                  type="button"
                  disabled={isExporting}
                  onClick={() => void handleExportExcel311()}
                  className="inline-flex items-center gap-1 rounded-lg border border-emerald-600 bg-emerald-50 px-3 py-2 font-semibold text-emerald-800 hover:bg-emerald-100 disabled:opacity-50 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  📥 3-1-1号 (.xlsx)
                </button>
                <button
                  type="button"
                  onClick={() => void triggerSafePrint('1-6')}
                  className="inline-flex items-center gap-1 rounded-lg border border-[#CBD5E1] bg-white px-3 py-2 font-semibold text-[#0F172A] hover:bg-slate-50 cursor-pointer"
                >
                  <Printer className="h-3.5 w-3.5" aria-hidden="true" />
                  🖨️ PDF/印刷 (1-6別紙)
                </button>
                <button
                  type="button"
                  disabled={isExporting}
                  onClick={() => void handleExportExcel16()}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-[#16A34A] px-3.5 py-2 font-semibold text-white hover:bg-[#15803D] disabled:opacity-50 cursor-pointer"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
                  📥 1-6別紙 Excel出力 (.xlsx)
                </button>
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Dedicated Clean Print-Only Sheet mounted on document.body (isolated from #root so CRM never prints behind it) */}
      {printPreviewMode !== 'none' &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className={`nyukan-print-sheet hidden print:block bg-white text-black ${
              printPreviewMode === '1-6' ? 'nyukan-print-1-6 p-1 text-[9.5px]' : 'nyukan-print-portrait p-4 text-[11px]'
            }`}
          >
            {(printPreviewMode === '3-1-2' || printPreviewMode === '3-1-2-and-3-4') && (
              <div className="space-y-4">
                <div className="flex items-baseline justify-between border-b-2 border-black pb-2">
                  <span className="font-bold">参考様式第３－１－２号</span>
                  <h1 className="text-base font-bold">特定技能雇用契約の終了に係る届出書</h1>
                  <span>
                    届出方法：{submissionMethod} ／ 届出日：
                    {selectedSubmissionDate ? formatDateSeireki(selectedSubmissionDate, 'spaced') : '　　　年　　月　　日'}
                  </span>
                </div>
                <table className="w-full border-collapse border border-black">
                  <tbody>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold w-40">氏名（ローマ字）</td>
                      <td className="border border-black p-1.5">{person.fullName}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold w-28">性別</td>
                      <td className="border border-black p-1.5">{/女/.test(person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">生年月日</td>
                      <td className="border border-black p-1.5">{person.birthDate || '-'}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">国籍・地域</td>
                      <td className="border border-black p-1.5">{person.nationality}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">在留カード番号</td>
                      <td className="border border-black p-1.5 font-mono">{person.residenceCardNumber || '-'}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">在留期限</td>
                      <td className="border border-black p-1.5">{person.visaExpiry || '-'}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">特定産業分野</td>
                      <td className="border border-black p-1.5">{person.industry || '-'}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">業務区分</td>
                      <td className="border border-black p-1.5">{person.jobCategory || '-'}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">届出内容</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        ☑ 特定技能雇用契約の終了　／　☑ Ａ 契約の終了（終了日：{terminationDate || '未定'} ／ 支援委託終了日：{supportEndDate || terminationDate || '未定'}）
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">終了事由</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        {reasonCategory === 'employer' ? '☑ 受入機関の都合' : '☑ 外国人の都合による終了'}　→　☑ {reasonCode}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">ｃ 登録支援機関</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        登録番号：{supportFields.registrationNumber || '-'} ／ 法人番号：{supportFields.corporateNumber || '-'} ／ {supportFields.organizationName || '-'}（〒{supportFields.postalCode || ''} {supportFields.address || ''} · TEL: {supportFields.phone || ''}）
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">③ 届出機関</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        法人番号：{companyFields.corporateNumber || '-'} ／ {companyFields.companyName || '-'}（〒{companyFields.postalCode || ''} {companyFields.address || ''} · 担当: {companyFields.contactPerson || ''} · TEL: {companyFields.phone || ''}）
                      </td>
                    </tr>
                  </tbody>
                </table>
                {batchPeople.length > 1 && (
                  <div>
                    <h2 className="mb-1 font-bold">参考様式第３－１号（別紙）対象者一覧</h2>
                    <table className="w-full border-collapse border border-black text-[10px]">
                      <thead>
                        <tr className="bg-slate-100">
                          <th className="border border-black p-1">No</th>
                          <th className="border border-black p-1">氏名</th>
                          <th className="border border-black p-1">性別</th>
                          <th className="border border-black p-1">生年月日</th>
                          <th className="border border-black p-1">国籍</th>
                          <th className="border border-black p-1">在留カード</th>
                          <th className="border border-black p-1">分野</th>
                        </tr>
                      </thead>
                      <tbody>
                        {batchPeople.map((bp, i) => (
                          <tr key={i}>
                            <td className="border border-black p-1">{i + 1}</td>
                            <td className="border border-black p-1">{bp.fullName}</td>
                            <td className="border border-black p-1">{bp.gender}</td>
                            <td className="border border-black p-1">{bp.birthDate}</td>
                            <td className="border border-black p-1">{bp.nationality}</td>
                            <td className="border border-black p-1">{bp.residenceCardNumber}</td>
                            <td className="border border-black p-1">{bp.industry}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
                <div className="pt-8 flex justify-end">
                  <div className="w-64 border-b border-black pb-6 text-left">届出機関署名：</div>
                </div>
              </div>
            )}

            {printPreviewMode === '3-1-2-and-3-4' && (
              <div className="break-before-page space-y-4 pt-4">
                <div className="flex items-baseline justify-between border-b-2 border-black pb-2">
                  <span className="font-bold">参考様式第３－４号</span>
                  <h1 className="text-base font-bold">受入れ困難に係る届出書</h1>
                  <span>
                    届出方法：{submissionMethod} ／ 届出日：
                    {selectedSubmissionDate ? formatDateSeireki(selectedSubmissionDate, 'spaced') : '　　　年　　月　　日'}
                  </span>
                </div>
                <table className="w-full border-collapse border border-black">
                  <tbody>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold w-44">氏名（ローマ字）</td>
                      <td className="border border-black p-1.5">{person.fullName}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold w-28">性別</td>
                      <td className="border border-black p-1.5">{/女/.test(person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">生年月日</td>
                      <td className="border border-black p-1.5">{person.birthDate || '-'}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">国籍・地域</td>
                      <td className="border border-black p-1.5">{person.nationality}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">在留カード番号</td>
                      <td className="border border-black p-1.5 font-mono">{person.residenceCardNumber || '-'}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">在留期限</td>
                      <td className="border border-black p-1.5">{person.visaExpiry || '-'}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">特定産業分野・業務区分</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        {person.industry || '-'} ／ {person.jobCategory || '-'}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">受入れ困難事由発生年月日</td>
                      <td className="border border-black p-1.5">{occurrenceDate34 || terminationDate || '未定'}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">事由区分</td>
                      <td className="border border-black p-1.5">{reasonCode}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">受入れが困難となった理由</td>
                      <td className="border border-black p-1.5" colSpan={3}>{reason34Detail}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">転職支援・講じた措置</td>
                      <td className="border border-black p-1.5" colSpan={3}>{transferSupportMeasures}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">ｃ 登録支援機関</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        登録番号：{supportFields.registrationNumber || '-'} ／ 法人番号：{supportFields.corporateNumber || '-'} ／ {supportFields.organizationName || '-'}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">③ 届出機関</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        法人番号：{companyFields.corporateNumber || '-'} ／ {companyFields.companyName || '-'}（〒{companyFields.postalCode || ''} {companyFields.address || ''} · 担当: {companyFields.contactPerson || ''} · TEL: {companyFields.phone || ''}）
                      </td>
                    </tr>
                  </tbody>
                </table>
                <div className="pt-8 flex justify-end">
                  <div className="w-64 border-b border-black pb-6 text-left">届出機関署名：</div>
                </div>
              </div>
            )}

            {printPreviewMode === '3-1-1' && (
              <div className="space-y-4">
                <div className="flex items-baseline justify-between border-b-2 border-black pb-2">
                  <span className="font-bold">参考様式第３－１－１号</span>
                  <h1 className="text-base font-bold">特定技能雇用契約の変更に係る届出書</h1>
                  <span>
                    届出日：
                    {selectedSubmissionDate ? formatDateSeireki(selectedSubmissionDate, 'spaced') : '　　　年　　月　　日'}
                  </span>
                </div>
                <table className="w-full border-collapse border border-black">
                  <tbody>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold w-40">氏名（ローマ字）</td>
                      <td className="border border-black p-1.5">{person.fullName}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold w-28">国籍・地域</td>
                      <td className="border border-black p-1.5">{person.nationality}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">生年月日</td>
                      <td className="border border-black p-1.5">{person.birthDate || '-'}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">在留カード番号</td>
                      <td className="border border-black p-1.5 font-mono">{person.residenceCardNumber || '-'}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">変更年月日</td>
                      <td className="border border-black p-1.5">{changeDate}</td>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">変更箇所</td>
                      <td className="border border-black p-1.5">☑ II. 就業の場所</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">変更内容</td>
                      <td className="border border-black p-1.5" colSpan={3}>{changeSummary}</td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">ｃ 登録支援機関</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        登録番号：{supportFields.registrationNumber || '-'} ／ 法人番号：{supportFields.corporateNumber || '-'} ／ {supportFields.organizationName || '-'}
                      </td>
                    </tr>
                    <tr>
                      <td className="border border-black bg-slate-100 p-1.5 font-bold">③ 届出機関</td>
                      <td className="border border-black p-1.5" colSpan={3}>
                        法人番号：{companyFields.corporateNumber || '-'} ／ {companyFields.companyName || '-'}（〒{companyFields.postalCode || ''} {companyFields.address || ''} · 担当: {companyFields.contactPerson || ''} · TEL: {companyFields.phone || ''}）
                      </td>
                    </tr>
                  </tbody>
                </table>
                <div className="pt-8 flex justify-end">
                  <div className="w-64 border-b border-black pb-6 text-left">届出機関署名：</div>
                </div>
              </div>
            )}

            {printPreviewMode === '1-6' && unified16Preview && (
              <div
                className={`w-full ${
                  workplaces.length > 16
                    ? 'text-[7.5px] leading-tight'
                    : workplaces.length > 9
                    ? 'text-[8.5px] leading-snug'
                    : 'text-[9.5px] leading-snug'
                }`}
              >
                <table className="w-full table-fixed border-collapse text-black">
                  <colgroup>
                    {unified16Preview.colWidthsPct.map((pct, cIdx) => (
                      <col key={cIdx} className={PCT_WIDTH_CLASS[Math.min(40, Math.max(1, pct))] || 'w-auto'} />
                    ))}
                  </colgroup>
                  <tbody>
                    {unified16Preview.rows.map((row) => {
                      if (row.kind === 'spacer') {
                        return (
                          <tr key={row.rowIndex}>
                            <td colSpan={unified16Preview.totalCols} className="h-2 border-0 p-0" />
                          </tr>
                        );
                      }
                      const cellPad = workplaces.length > 15 ? 'px-1 py-0.5' : 'px-1.5 py-1';
                      return (
                        <tr key={row.rowIndex} className={row.kind === 'tableHeader' ? 'bg-slate-200 font-bold' : ''}>
                          {row.cells.map((cell, ci) => {
                            if (cell.isTitle) {
                              return (
                                <td
                                  key={ci}
                                  colSpan={cell.colSpan}
                                  rowSpan={cell.rowSpan}
                                  className={`border-0 ${cellPad} font-bold ${
                                    cell.align === 'center' ? 'text-center text-[12px]' : 'text-left text-[10px]'
                                  }`}
                                >
                                  {cell.text}
                                </td>
                              );
                            }
                            if (cell.isSectionTitle) {
                              return (
                                <td
                                  key={ci}
                                  colSpan={cell.colSpan}
                                  rowSpan={cell.rowSpan}
                                  className="border-0 px-0.5 pt-1.5 pb-1 text-left font-bold text-[10px]"
                                >
                                  {cell.text}
                                </td>
                              );
                            }
                            if (cell.isConfirmation) {
                              return (
                                <td
                                  key={ci}
                                  colSpan={cell.colSpan}
                                  rowSpan={cell.rowSpan}
                                  className="border-0 px-1 pt-2 pb-1 text-left font-semibold whitespace-pre-wrap"
                                >
                                  {cell.text}
                                </td>
                              );
                            }
                            const Tag = cell.isHeader ? 'th' : 'td';
                            return (
                              <Tag
                                key={ci}
                                colSpan={cell.colSpan}
                                rowSpan={cell.rowSpan}
                                className={`border border-black ${cellPad} break-words whitespace-pre-wrap align-middle ${
                                  cell.isHeader || cell.isMetaLabel
                                    ? 'bg-slate-100 font-bold text-center'
                                    : cell.align === 'center'
                                    ? 'text-center'
                                    : 'text-left'
                                }`}
                              >
                                {cell.text || '\u00A0'}
                              </Tag>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>,
          document.body
        )}
    </>
  );
};
