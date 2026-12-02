import React, { useRef, useState } from 'react';
import {
  Building2,
  CheckCircle2,
  Edit3,
  FileUp,
  Loader2,
  Plus,
  ShieldCheck,
  Star,
  Trash2,
  X,
} from 'lucide-react';
import type { NyukanCompanyMaster, RegisteredSupportOrgMaster } from '../types/crm';
import {
  cleanCompanyMasterRecord,
  extractCompanyAndSupportFromTextLocal,
  extractCompanyMasterFromWorkbookLocal,
  workbookBufferToPlainText,
} from '../utils/nyukanHelpers';
import { extractPlainTextFromLocalDocumentFile, formatFriendlyAiError } from '../utils/crmHelpers';
import { extractPdfWithOcrFallback } from '../utils/pdfExtractor';
import type { UiLang } from '../i18n/crmTranslations';

interface CompanyMasterModalProps {
  isOpen: boolean;
  onClose: () => void;
  lang: UiLang;
  companies: NyukanCompanyMaster[];
  supportOrgs: RegisteredSupportOrgMaster[];
  onSaveCompanies: (next: NyukanCompanyMaster[]) => void;
  onSaveSupportOrgs: (next: RegisteredSupportOrgMaster[]) => void;
  getIdToken?: () => Promise<string | null>;
  onNotify: (msg: string, type?: 'success' | 'error' | 'info') => void;
}

const EMPTY_COMPANY: Omit<NyukanCompanyMaster, 'id'> = {
  corporateNumber: '',
  companyName: '',
  postalCode: '',
  address: '',
  contactPerson: '',
  phone: '',
  aliases: [],
};

const EMPTY_SUPPORT: Omit<RegisteredSupportOrgMaster, 'id'> = {
  registrationNumber: '',
  corporateNumber: '',
  organizationName: '',
  postalCode: '',
  address: '',
  phone: '',
  isDefault: false,
};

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

export const CompanyMasterModal: React.FC<CompanyMasterModalProps> = ({
  isOpen,
  onClose,
  lang,
  companies,
  supportOrgs,
  onSaveCompanies,
  onSaveSupportOrgs,
  getIdToken,
  onNotify,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [activeSection, setActiveSection] = useState<'company' | 'support'>('company');
  const [isExtracting, setIsExtracting] = useState(false);

  const [editingCompanyId, setEditingCompanyId] = useState<string | null>(null);
  const [companyForm, setCompanyForm] = useState<Omit<NyukanCompanyMaster, 'id'>>(EMPTY_COMPANY);
  const [aliasesText, setAliasesText] = useState('');

  const [editingSupportId, setEditingSupportId] = useState<string | null>(null);
  const [supportForm, setSupportForm] = useState<Omit<RegisteredSupportOrgMaster, 'id'>>(EMPTY_SUPPORT);

  if (!isOpen) return null;

  const isJp = lang === 'jp';

  const resetCompanyForm = () => {
    setEditingCompanyId(null);
    setCompanyForm(EMPTY_COMPANY);
    setAliasesText('');
  };

  const resetSupportForm = () => {
    setEditingSupportId(null);
    setSupportForm(EMPTY_SUPPORT);
  };

  const handleSaveCompanySubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!companyForm.companyName.trim()) {
      onNotify(
        isJp ? '企業名（機関の氏名又は名称）を入力してください。' : 'Vui lòng nhập Tên pháp nhân doanh nghiệp.',
        'error'
      );
      return;
    }
    const aliases = aliasesText
      .split(/[,、\n]/)
      .map((s) => s.trim())
      .filter(Boolean);
    const cleanCorpNo = companyForm.corporateNumber.replace(/\D/g, '').slice(0, 13);
    const item = cleanCompanyMasterRecord({
      id: editingCompanyId || `nyukan_comp_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
      corporateNumber: cleanCorpNo,
      companyName: companyForm.companyName.trim(),
      postalCode: (companyForm.postalCode || '').trim(),
      address: companyForm.address.trim(),
      contactPerson: (companyForm.contactPerson || '').trim(),
      phone: (companyForm.phone || '').trim(),
      aliases,
      sourceFileName: companyForm.sourceFileName,
      updatedAt: new Date().toISOString(),
    });

    const next = editingCompanyId
      ? companies.map((c) => (c.id === editingCompanyId ? item : c))
      : [item, ...companies];
    onSaveCompanies(next);
    resetCompanyForm();
    onNotify(
      isJp
        ? `✅ 企業マスタ「${item.companyName}」を保存しました`
        : `✅ Đã lưu doanh nghiệp "${item.companyName}" vào Danh bạ Nyukan`,
      'success'
    );
  };

  const handleSaveSupportSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!supportForm.organizationName.trim()) {
      onNotify(
        isJp ? '登録支援機関名を入力してください。' : 'Vui lòng nhập Tên Tổ chức hỗ trợ (登録支援機関).',
        'error'
      );
      return;
    }
    const cleanCorpNo = supportForm.corporateNumber.replace(/\D/g, '').slice(0, 13);
    const shouldBeDefault = supportForm.isDefault || supportOrgs.length === 0;
    const item: RegisteredSupportOrgMaster = {
      id: editingSupportId || `nyukan_sup_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
      registrationNumber: supportForm.registrationNumber.trim(),
      corporateNumber: cleanCorpNo,
      organizationName: supportForm.organizationName.trim(),
      postalCode: (supportForm.postalCode || '').trim(),
      address: supportForm.address.trim(),
      phone: (supportForm.phone || '').trim(),
      isDefault: shouldBeDefault,
      sourceFileName: supportForm.sourceFileName,
      updatedAt: new Date().toISOString(),
    };

    const base = editingSupportId
      ? supportOrgs.map((s) => (s.id === editingSupportId ? item : s))
      : [item, ...supportOrgs];
    const next = shouldBeDefault
      ? base.map((s) => ({ ...s, isDefault: s.id === item.id }))
      : base;
    onSaveSupportOrgs(next);
    resetSupportForm();
    onNotify(
      isJp
        ? `✅ 登録支援機関「${item.organizationName}」を保存しました`
        : `✅ Đã lưu Tổ chức hỗ trợ "${item.organizationName}"`,
      'success'
    );
  };

  const handleUploadExtractMaster = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setIsExtracting(true);
    try {
      const lower = file.name.toLowerCase();
      const parts: Array<{ text?: string; inlineData?: { mimeType: string; data: string } }> = [];
      let localCompany: Partial<NyukanCompanyMaster> = {};
      let localSupport: Partial<RegisteredSupportOrgMaster> = {};

      if (lower.endsWith('.xlsx') || lower.endsWith('.xls')) {
        const buf = await file.arrayBuffer();
        const localRes = extractCompanyMasterFromWorkbookLocal(buf, file.name);
        localCompany = localRes.company;
        localSupport = localRes.supportOrg;
        const plain = workbookBufferToPlainText(buf);
        if (plain.trim()) {
          parts.push({ text: `File: ${file.name}\n\n${plain}` });
        }
      } else if (lower.endsWith('.pdf') || file.type.startsWith('image/')) {
        const base64 = await readFileAsBase64Data(file);
        parts.push({
          inlineData: {
            mimeType: file.type || (lower.endsWith('.pdf') ? 'application/pdf' : 'image/png'),
            data: base64,
          },
        });
        if (lower.endsWith('.pdf') || file.type === 'application/pdf') {
          const pdfResult = await extractPdfWithOcrFallback(file, undefined, {
            includeVisualImages: false,
          }).catch(() => null);
          const pdfTxt = pdfResult?.text || '';
          if (pdfTxt.trim()) {
            const localRes = extractCompanyAndSupportFromTextLocal(pdfTxt, file.name);
            localCompany = localRes.company;
            localSupport = localRes.supportOrg;
            parts.push({ text: `Extracted PDF text:\n${pdfTxt}` });
          }
        } else {
          const localDoc = await extractPlainTextFromLocalDocumentFile(file).catch(() => null);
          const txt = typeof localDoc === 'string' ? localDoc : localDoc?.text || '';
          if (txt.trim()) {
            parts.push({ text: `Extracted text:\n${txt}` });
          }
        }
      } else {
        const localDoc = await extractPlainTextFromLocalDocumentFile(file).catch(() => null);
        const txt =
          (typeof localDoc === 'string' ? localDoc : localDoc?.text || '') ||
          (await file.text().catch(() => ''));
        if (txt.trim()) {
          const localRes = extractCompanyAndSupportFromTextLocal(txt, file.name);
          localCompany = localRes.company;
          localSupport = localRes.supportOrg;
          parts.push({ text: txt });
        }
      }

      let aiCompany: Partial<NyukanCompanyMaster> = {};
      let aiSupport: Partial<RegisteredSupportOrgMaster> = {};

      if (parts.length > 0) {
        try {
          const token = getIdToken ? await getIdToken() : null;
          const headers: Record<string, string> = { 'Content-Type': 'application/json' };
          if (token) headers.Authorization = `Bearer ${token}`;
          const resp = await fetch('/api/gemini/extract-company-master', {
            method: 'POST',
            headers,
            body: JSON.stringify({ parts }),
          });
          if (resp.ok) {
            const json = (await resp.json()) as {
              extracted?: {
                company?: Partial<NyukanCompanyMaster>;
                supportOrg?: Partial<RegisteredSupportOrgMaster>;
              };
            };
            aiCompany = json.extracted?.company || {};
            aiSupport = json.extracted?.supportOrg || {};
          } else {
            const errJson = await resp.json().catch(() => ({}));
            if (
              !localCompany.companyName &&
              !localSupport.organizationName &&
              !localSupport.registrationNumber
            ) {
              throw new Error(errJson?.error || `HTTP ${resp.status}`);
            }
          }
        } catch (aiErr) {
          if (
            !localCompany.companyName &&
            !localSupport.organizationName &&
            !localSupport.registrationNumber
          ) {
            throw aiErr;
          }
          onNotify(formatFriendlyAiError(aiErr, lang), 'info');
        }
      }

      const normHw = (v: unknown) =>
        String(v || '')
          .replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
          .replace(/[‐‑–—−－]/g, '-')
          .replace(/(\d|登)\s*ー\s*(\d)/g, '$1-$2')
          .trim();

      const mergedCompName = String(aiCompany.companyName || localCompany.companyName || '').trim();
      const mergedCompCorp = normHw(aiCompany.corporateNumber || localCompany.corporateNumber || '')
        .replace(/\D/g, '')
        .slice(0, 13);
      const mergedCompPostal = normHw(aiCompany.postalCode || localCompany.postalCode || '').replace(
        /^〒\s*/,
        ''
      );
      const mergedCompAddr = String(aiCompany.address || localCompany.address || '').trim();
      const mergedCompContact = String(
        aiCompany.contactPerson || localCompany.contactPerson || ''
      ).trim();
      const mergedCompPhone = normHw(aiCompany.phone || localCompany.phone || '');
      const mergedAliases = Array.from(
        new Set(
          [
            ...(Array.isArray(aiCompany.aliases) ? aiCompany.aliases : []),
            ...(Array.isArray(localCompany.aliases) ? localCompany.aliases : []),
          ]
            .map((a) => String(a).trim())
            .filter(Boolean)
        )
      );

      const mergedSupReg = normHw(
        aiSupport.registrationNumber || localSupport.registrationNumber || ''
      ).replace(/\s+/g, '');
      const mergedSupCorp = normHw(aiSupport.corporateNumber || localSupport.corporateNumber || '')
        .replace(/\D/g, '')
        .slice(0, 13);
      const mergedSupName = String(
        aiSupport.organizationName || localSupport.organizationName || ''
      ).trim();
      const mergedSupPostal = normHw(aiSupport.postalCode || localSupport.postalCode || '').replace(
        /^〒\s*/,
        ''
      );
      const mergedSupAddr = String(aiSupport.address || localSupport.address || '').trim();
      const mergedSupPhone = normHw(aiSupport.phone || localSupport.phone || '');

      let savedCompanyRecord: NyukanCompanyMaster | null = null;
      const validCompanyName =
        mergedCompName && !/^(?:登録支援機関|受入機関|届出機関)$/.test(mergedCompName)
          ? mergedCompName
          : '';
      if (validCompanyName || mergedCompCorp) {
        const normKey = (s: string) => s.replace(/\s+/g, '').toLowerCase();
        const existingComp = companies.find(
          (c) =>
            (mergedCompCorp && c.corporateNumber === mergedCompCorp) ||
            (validCompanyName && normKey(c.companyName) === normKey(validCompanyName))
        );
        const nowIso = new Date().toISOString();
        savedCompanyRecord = cleanCompanyMasterRecord({
          id:
            existingComp?.id ||
            `nyukan_comp_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
          corporateNumber: mergedCompCorp || existingComp?.corporateNumber || '',
          companyName: validCompanyName || existingComp?.companyName || '',
          postalCode: mergedCompPostal || existingComp?.postalCode || '',
          address: mergedCompAddr || existingComp?.address || '',
          contactPerson: mergedCompContact || existingComp?.contactPerson || '',
          phone: mergedCompPhone || existingComp?.phone || '',
          aliases: Array.from(new Set([...(existingComp?.aliases || []), ...mergedAliases])),
          sourceFileName: file.name,
          updatedAt: nowIso,
        });
        const nextCompanies = existingComp
          ? companies.map((c) => (c.id === existingComp.id ? savedCompanyRecord! : c))
          : [savedCompanyRecord, ...companies];
        onSaveCompanies(nextCompanies);

        setCompanyForm({
          corporateNumber: savedCompanyRecord.corporateNumber,
          companyName: savedCompanyRecord.companyName,
          postalCode: savedCompanyRecord.postalCode || '',
          address: savedCompanyRecord.address,
          contactPerson: savedCompanyRecord.contactPerson || '',
          phone: savedCompanyRecord.phone || '',
          aliases: savedCompanyRecord.aliases || [],
          sourceFileName: file.name,
        });
        setAliasesText((savedCompanyRecord.aliases || []).join(', '));
        setEditingCompanyId(savedCompanyRecord.id);
      }

      let savedSupportRecord: RegisteredSupportOrgMaster | null = null;
      let autoSetDefault = false;
      const hasValidSupReg = /\d{2}登-\d{4,7}/.test(mergedSupReg);
      const hasValidSupName =
        Boolean(mergedSupName) && !/^(?:登録支援機関|受入機関|届出機関)$/.test(mergedSupName);
      if (hasValidSupReg || (hasValidSupName && Boolean(mergedSupCorp || mergedSupAddr || mergedSupPhone))) {
        const normKey = (s: string) => s.replace(/\s+/g, '').toLowerCase();
        const existingSup = supportOrgs.find(
          (s) =>
            (mergedSupReg && s.registrationNumber === mergedSupReg) ||
            (mergedSupCorp && s.corporateNumber === mergedSupCorp) ||
            (hasValidSupName && normKey(s.organizationName) === normKey(mergedSupName))
        );
        const hasAnyDefault = supportOrgs.some((s) => Boolean(s.isDefault));
        autoSetDefault = !hasAnyDefault;
        const preservedIsDefault = existingSup ? Boolean(existingSup.isDefault) : autoSetDefault;
        const nowIso = new Date().toISOString();
        savedSupportRecord = {
          id:
            existingSup?.id ||
            `nyukan_sup_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
          registrationNumber: mergedSupReg || existingSup?.registrationNumber || '',
          corporateNumber: mergedSupCorp || existingSup?.corporateNumber || '',
          organizationName:
            (hasValidSupName ? mergedSupName : '') || existingSup?.organizationName || mergedSupReg || '登録支援機関',
          postalCode: mergedSupPostal || existingSup?.postalCode || '',
          address: mergedSupAddr || existingSup?.address || '',
          phone: mergedSupPhone || existingSup?.phone || '',
          isDefault: preservedIsDefault,
          sourceFileName: file.name,
          updatedAt: nowIso,
        };
        const baseSupport = existingSup
          ? supportOrgs.map((s) => (s.id === existingSup.id ? savedSupportRecord! : s))
          : [savedSupportRecord, ...supportOrgs];
        onSaveSupportOrgs(baseSupport);

        setSupportForm({
          registrationNumber: savedSupportRecord.registrationNumber,
          corporateNumber: savedSupportRecord.corporateNumber,
          organizationName: savedSupportRecord.organizationName,
          postalCode: savedSupportRecord.postalCode || '',
          address: savedSupportRecord.address,
          phone: savedSupportRecord.phone || '',
          isDefault: savedSupportRecord.isDefault,
          sourceFileName: file.name,
        });
        setEditingSupportId(savedSupportRecord.id);
      }

      if (!savedCompanyRecord && !savedSupportRecord) {
        onNotify(
          isJp
            ? '⚠️ ファイルから企業・支援機関情報を抽出できませんでした。手入力でご登録ください。'
            : '⚠️ Chưa tách được thông tin Doanh nghiệp/Tổ chức hỗ trợ từ file. Bạn vui lòng nhập tay bên dưới.',
          'error'
        );
      } else {
        if (!savedCompanyRecord && savedSupportRecord) {
          setActiveSection('support');
        }
        const summaryParts: string[] = [];
        if (savedCompanyRecord?.companyName) {
          summaryParts.push(`③ ${savedCompanyRecord.companyName}`);
        }
        if (savedSupportRecord) {
          summaryParts.push(
            `c ${savedSupportRecord.organizationName}${
              savedSupportRecord.registrationNumber
                ? ` (${savedSupportRecord.registrationNumber})`
                : ''
            }${autoSetDefault ? (isJp ? '・デフォルト設定済' : ' · Đã đặt mặc định') : ''}`
          );
        }
        onNotify(
          isJp
            ? `✅ 「${file.name}」から自動抽出＆保存しました: ${summaryParts.join(' ／ ')}`
            : `✅ Đã đọc & tự động lưu từ "${file.name}": ${summaryParts.join(' | ')}`,
          'success'
        );
      }
    } catch (err) {
      onNotify(formatFriendlyAiError(err, lang), 'error');
    } finally {
      setIsExtracting(false);
      e.target.value = '';
    }
  };

  return (
    <div className="print:hidden fixed inset-0 z-[80] flex items-center justify-center bg-slate-900/55 p-4 backdrop-blur-[1px]">
      <div className="flex max-h-[92vh] w-full max-w-4xl flex-col rounded-xl border border-[#E2E8F0] bg-white text-[#0F172A] shadow-2xl">
        <div className="flex items-center justify-between border-b border-[#E2E8F0] px-5 py-3.5">
          <div className="flex items-center gap-2">
            <Building2 className="h-4 w-4 text-[#16A34A]" aria-hidden="true" />
            <div>
              <h3 className="text-sm font-bold text-[#0F172A]">
                {isJp
                  ? '🏢 届出用企業・登録支援機関マスタ管理'
                  : '🏢 Danh bạ Doanh nghiệp & Tổ chức hỗ trợ (③ 届出機関 / c 登録支援機関)'}
              </h3>
              <p className="text-[11px] text-[#64748B]">
                {isJp
                  ? '3-1-2号 / 3-1-1号 / 1-6別紙ファイル（Excel/PDF）をアップロードして法人番号・住所・担当者を自動学習できます。'
                  : 'Tải file 3-1-2号 / 3-1-1号 / 1-6別紙 đã từng nộp (.xlsx/.pdf) để AI tự học Mã DN 13 số, Tên pháp nhân, Địa chỉ và Tổ chức hỗ trợ.'}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-1 text-[#64748B] hover:bg-slate-100 hover:text-[#0F172A] cursor-pointer"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>

        {/* AI Extract Bar */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-2.5 text-xs">
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setActiveSection('company')}
              className={`rounded-lg border px-3 py-1.5 font-semibold transition cursor-pointer ${
                activeSection === 'company'
                  ? 'border-[#16A34A] bg-emerald-50 text-[#16A34A]'
                  : 'border-[#CBD5E1] bg-white text-[#475569] hover:bg-slate-50'
              }`}
            >
              ③ {isJp ? '受入企業マスタ' : 'Doanh nghiệp tiếp nhận'} ({companies.length})
            </button>
            <button
              type="button"
              onClick={() => setActiveSection('support')}
              className={`rounded-lg border px-3 py-1.5 font-semibold transition cursor-pointer ${
                activeSection === 'support'
                  ? 'border-[#16A34A] bg-emerald-50 text-[#16A34A]'
                  : 'border-[#CBD5E1] bg-white text-[#475569] hover:bg-slate-50'
              }`}
            >
              c {isJp ? '登録支援機関' : 'Tổ chức hỗ trợ'} ({supportOrgs.length})
            </button>
          </div>

          <div className="flex items-center gap-2">
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.pdf,image/*"
              onChange={(e) => void handleUploadExtractMaster(e)}
              className="hidden"
            />
            <button
              type="button"
              disabled={isExtracting}
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-sky-300 bg-sky-50 px-3 py-1.5 text-xs font-semibold text-sky-800 hover:bg-sky-100 disabled:opacity-50 cursor-pointer"
            >
              {isExtracting ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
              ) : (
                <FileUp className="h-3.5 w-3.5" aria-hidden="true" />
              )}
              {isJp
                ? '既存届出書 (.xlsx / .pdf) から自動読込'
                : 'Đọc tự động từ file 3-1-2 / 3-1-1 / 1-6 (.xlsx / .pdf)'}
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto p-5 text-xs">
          {activeSection === 'company' ? (
            <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
              <form
                onSubmit={handleSaveCompanySubmit}
                className="space-y-3 rounded-xl border border-[#E2E8F0] bg-[#F8FAFC] p-4 lg:col-span-5"
              >
                <div className="flex items-center justify-between">
                  <h4 className="font-bold text-[#0F172A]">
                    {editingCompanyId
                      ? isJp
                        ? '企業マスタを編集'
                        : 'Chỉnh sửa thông tin Doanh nghiệp'
                      : isJp
                      ? '新規企業を登録'
                      : 'Thêm mới Doanh nghiệp (③ 届出機関)'}
                  </h4>
                  {editingCompanyId && (
                    <button
                      type="button"
                      onClick={resetCompanyForm}
                      className="text-[11px] font-semibold text-sky-700 hover:underline cursor-pointer"
                    >
                      {isJp ? '新規へ切替' : 'Hủy sửa'}
                    </button>
                  )}
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {isJp ? '法人番号（13桁）' : 'Mã số doanh nghiệp (法人番号 13桁)'}
                  </label>
                  <input
                    type="text"
                    value={companyForm.corporateNumber}
                    onChange={(e) =>
                      setCompanyForm((s) => ({ ...s, corporateNumber: e.target.value }))
                    }
                    placeholder="例: 1234567890123"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 font-mono text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {isJp ? '機関の氏名又は名称 *' : 'Tên pháp nhân chính thức (機関の氏名又は名称) *'}
                  </label>
                  <input
                    required
                    type="text"
                    value={companyForm.companyName}
                    onChange={(e) =>
                      setCompanyForm((s) => ({ ...s, companyName: e.target.value }))
                    }
                    placeholder="例: アールビー・ホスピタリティ株式会社"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  />
                </div>

                <div className="grid grid-cols-3 gap-2">
                  <div>
                    <label className="mb-1 block font-semibold text-[#475569]">
                      {isJp ? '郵便番号' : 'Mã bưu điện'}
                    </label>
                    <input
                      type="text"
                      value={companyForm.postalCode || ''}
                      onChange={(e) =>
                        setCompanyForm((s) => ({ ...s, postalCode: e.target.value }))
                      }
                      placeholder="100-0001"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                    />
                  </div>
                  <div className="col-span-2">
                    <label className="mb-1 block font-semibold text-[#475569]">
                      {isJp ? '電話番号' : 'Số điện thoại (電話番号)'}
                    </label>
                    <input
                      type="text"
                      value={companyForm.phone || ''}
                      onChange={(e) =>
                        setCompanyForm((s) => ({ ...s, phone: e.target.value }))
                      }
                      placeholder="03-xxxx-xxxx"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                    />
                  </div>
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {isJp ? '住所（本店所在地）' : 'Địa chỉ trụ sở chính (住所)'}
                  </label>
                  <input
                    type="text"
                    value={companyForm.address}
                    onChange={(e) =>
                      setCompanyForm((s) => ({ ...s, address: e.target.value }))
                    }
                    placeholder="東京都..."
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {isJp ? '担当者氏名' : 'Người phụ trách (担当者)'}
                  </label>
                  <input
                    type="text"
                    value={companyForm.contactPerson || ''}
                    onChange={(e) =>
                      setCompanyForm((s) => ({ ...s, contactPerson: e.target.value }))
                    }
                    placeholder="例: 山田 太郎"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  />
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {isJp
                      ? 'シート略称・別名（カンマ区切り）'
                      : 'Tên viết tắt trên Google Sheets (cách nhau bằng dấu phẩy)'}
                  </label>
                  <input
                    type="text"
                    value={aliasesText}
                    onChange={(e) => setAliasesText(e.target.value)}
                    placeholder="例: RBH, アールビー・ホスピタリティ"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-[#0F172A] focus:border-[#16A34A] focus:outline-none"
                  />
                </div>

                <button
                  type="submit"
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg bg-[#16A34A] px-3 py-2 font-semibold text-white hover:bg-[#15803D] cursor-pointer"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  {editingCompanyId
                    ? isJp
                      ? '変更を保存'
                      : 'Cập nhật Doanh nghiệp'
                    : isJp
                    ? '企業マスタに登録'
                    : 'Lưu vào Danh bạ Doanh nghiệp'}
                </button>
              </form>

              <div className="space-y-2.5 lg:col-span-7">
                {companies.length === 0 ? (
                  <div className="rounded-xl border border-dashed border-[#CBD5E1] p-6 text-center text-[#64748B]">
                    {isJp
                      ? 'まだ企業が登録されていません。左のフォームまたは「既存届出書から自動読込」で追加してください。'
                      : 'Chưa có doanh nghiệp nào được lưu. Hãy thêm ở form bên trái hoặc bấm nút đọc tự động từ file 3-1-2 / 3-1-1 / 1-6 ở trên.'}
                  </div>
                ) : (
                  companies.map((comp) => (
                    <div
                      key={comp.id}
                      className="rounded-xl border border-[#E2E8F0] bg-white p-3.5 shadow-sm"
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div className="space-y-1">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="font-bold text-[#0F172A]">{comp.companyName}</span>
                            {comp.corporateNumber && (
                              <span className="rounded border border-slate-200 bg-slate-100 px-1.5 py-0.5 font-mono text-[10px] text-[#334155]">
                                法人番号: {comp.corporateNumber}
                              </span>
                            )}
                          </div>
                          <div className="text-[11px] text-[#475569]">
                            {comp.postalCode ? `〒${comp.postalCode} ` : ''}
                            {comp.address || '-'}
                          </div>
                          <div className="text-[11px] text-[#64748B]">
                            {isJp ? '担当:' : 'Phụ trách:'} {comp.contactPerson || '-'} · TEL:{' '}
                            {comp.phone || '-'}
                          </div>
                          {comp.aliases && comp.aliases.length > 0 && (
                            <div className="flex flex-wrap gap-1 pt-0.5">
                              {comp.aliases.map((al) => (
                                <span
                                  key={al}
                                  className="rounded border border-emerald-200 bg-emerald-50 px-1.5 py-0.5 text-[10px] font-medium text-emerald-700"
                                >
                                  {al}
                                </span>
                              ))}
                            </div>
                          )}
                        </div>
                        <div className="flex shrink-0 items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              setEditingCompanyId(comp.id);
                              setCompanyForm({
                                corporateNumber: comp.corporateNumber,
                                companyName: comp.companyName,
                                postalCode: comp.postalCode || '',
                                address: comp.address,
                                contactPerson: comp.contactPerson || '',
                                phone: comp.phone || '',
                                aliases: comp.aliases || [],
                                sourceFileName: comp.sourceFileName,
                              });
                              setAliasesText((comp.aliases || []).join(', '));
                            }}
                            className="rounded border border-[#CBD5E1] bg-white p-1.5 text-[#475569] hover:bg-slate-50 cursor-pointer"
                          >
                            <Edit3 className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              onSaveCompanies(companies.filter((c) => c.id !== comp.id))
                            }
                            className="rounded border border-rose-200 bg-rose-50 p-1.5 text-rose-700 hover:bg-rose-100 cursor-pointer"
                          >
                            <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        </div>
                      </div>
                    </div>
                  ))
                )}
              </div>
            </div>
          ) : (
            <div className="grid grid-cols-1 gap-5 lg:grid-cols-12">
              <form
                onSubmit={handleSaveSupportSubmit}
                className="space-y-3 rounded-xl border border-[#E2E8F0] bg-[#F8FAFC] p-4 lg:col-span-5"
              >
                <div className="flex items-center justify-between">
                  <h4 className="font-bold text-[#0F172A]">
                    {editingSupportId
                      ? isJp
                        ? '登録支援機関を編集'
                        : 'Sửa Tổ chức hỗ trợ'
                      : isJp
                      ? '登録支援機関を登録（c欄用）'
                      : 'Thêm Tổ chức hỗ trợ (Mục c)'}
                  </h4>
                  {editingSupportId && (
                    <button
                      type="button"
                      onClick={resetSupportForm}
                      className="text-[11px] font-semibold text-sky-700 hover:underline cursor-pointer"
                    >
                      {isJp ? '新規へ切替' : 'Hủy sửa'}
                    </button>
                  )}
                </div>

                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-1 block font-semibold text-[#475569]">
                      {isJp ? '登録番号' : 'Số ĐK (〇〇登-〇〇)'}
                    </label>
                    <input
                      type="text"
                      value={supportForm.registrationNumber}
                      onChange={(e) =>
                        setSupportForm((s) => ({ ...s, registrationNumber: e.target.value }))
                      }
                      placeholder="19登-000000"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-mono text-[#0F172A]"
                    />
                  </div>
                  <div>
                    <label className="mb-1 block font-semibold text-[#475569]">
                      {isJp ? '法人番号（13桁）' : '法人番号 (13桁)'}
                    </label>
                    <input
                      type="text"
                      value={supportForm.corporateNumber}
                      onChange={(e) =>
                        setSupportForm((s) => ({ ...s, corporateNumber: e.target.value }))
                      }
                      placeholder="1234567890123"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 font-mono text-[#0F172A]"
                    />
                  </div>
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {isJp ? '登録支援機関名 *' : 'Tên Tổ chức hỗ trợ *'}
                  </label>
                  <input
                    required
                    type="text"
                    value={supportForm.organizationName}
                    onChange={(e) =>
                      setSupportForm((s) => ({ ...s, organizationName: e.target.value }))
                    }
                    placeholder="株式会社〇〇（登録支援機関）"
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-[#0F172A]"
                  />
                </div>

                <div className="grid grid-cols-3 gap-2">
                  <div>
                    <label className="mb-1 block font-semibold text-[#475569]">
                      {isJp ? '郵便番号' : 'Mã bưu điện'}
                    </label>
                    <input
                      type="text"
                      value={supportForm.postalCode || ''}
                      onChange={(e) =>
                        setSupportForm((s) => ({ ...s, postalCode: e.target.value }))
                      }
                      placeholder="100-0001"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[#0F172A]"
                    />
                  </div>
                  <div className="col-span-2">
                    <label className="mb-1 block font-semibold text-[#475569]">
                      {isJp ? '電話番号' : 'Số điện thoại'}
                    </label>
                    <input
                      type="text"
                      value={supportForm.phone || ''}
                      onChange={(e) =>
                        setSupportForm((s) => ({ ...s, phone: e.target.value }))
                      }
                      placeholder="03-xxxx-xxxx"
                      className="w-full rounded-lg border border-[#CBD5E1] bg-white px-2.5 py-1.5 text-[#0F172A]"
                    />
                  </div>
                </div>

                <div>
                  <label className="mb-1 block font-semibold text-[#475569]">
                    {isJp ? '所在地・住所' : 'Địa chỉ Tổ chức hỗ trợ'}
                  </label>
                  <input
                    type="text"
                    value={supportForm.address}
                    onChange={(e) =>
                      setSupportForm((s) => ({ ...s, address: e.target.value }))
                    }
                    placeholder="東京都..."
                    className="w-full rounded-lg border border-[#CBD5E1] bg-white px-3 py-1.5 text-[#0F172A]"
                  />
                </div>

                <label className="flex items-center gap-2 cursor-pointer text-[11px] font-medium text-[#334155]">
                  <input
                    type="checkbox"
                    checked={Boolean(supportForm.isDefault)}
                    onChange={(e) =>
                      setSupportForm((s) => ({ ...s, isDefault: e.target.checked }))
                    }
                  />
                  {isJp
                    ? 'デフォルトの登録支援機関に設定（3-1-2号 / 3-1-1号へ自動入力）'
                    : 'Đặt làm mặc định (tự động điền vào Mục c trên 3-1-2号 / 3-1-1号)'}
                </label>

                <button
                  type="submit"
                  className="inline-flex w-full items-center justify-center gap-1.5 rounded-lg bg-[#16A34A] px-3 py-2 font-semibold text-white hover:bg-[#15803D] cursor-pointer"
                >
                  <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
                  {isJp ? '登録支援機関を保存' : 'Lưu Tổ chức hỗ trợ'}
                </button>
              </form>

              <div className="space-y-2.5 lg:col-span-7">
                {supportOrgs.length === 0 ? (
                  <div className="rounded-xl border border-dashed border-[#CBD5E1] p-6 text-center text-[#64748B]">
                    {isJp
                      ? '登録支援機関が未登録です。左のフォームまたは既存届出書から追加すると、毎回の手入力が不要になります。'
                      : 'Chưa có Tổ chức hỗ trợ nào. Lưu 1 lần tại đây để tự động điền Mục c cho tất cả đơn 3-1-2号 & 3-1-1号.'}
                  </div>
                ) : (
                  supportOrgs.map((sup) => (
                    <div
                      key={sup.id}
                      className={`rounded-xl border p-3.5 shadow-sm ${
                        sup.isDefault
                          ? 'border-emerald-300 bg-emerald-50/40'
                          : 'border-[#E2E8F0] bg-white'
                      }`}
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div className="space-y-1">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="font-bold text-[#0F172A]">
                              {sup.organizationName}
                            </span>
                            {sup.isDefault && (
                              <span className="inline-flex items-center gap-1 rounded border border-emerald-300 bg-emerald-100 px-1.5 py-0.5 text-[10px] font-bold text-emerald-800">
                                <CheckCircle2 className="h-3 w-3" aria-hidden="true" />
                                {isJp ? 'デフォルト' : 'Mặc định'}
                              </span>
                            )}
                            {sup.registrationNumber && (
                              <span className="rounded border border-sky-200 bg-sky-50 px-1.5 py-0.5 font-mono text-[10px] text-sky-700">
                                {sup.registrationNumber}
                              </span>
                            )}
                          </div>
                          <div className="text-[11px] text-[#475569]">
                            {sup.postalCode ? `〒${sup.postalCode} ` : ''}
                            {sup.address || '-'}
                          </div>
                          <div className="text-[11px] text-[#64748B]">
                            法人番号: {sup.corporateNumber || '-'} · TEL: {sup.phone || '-'}
                          </div>
                        </div>
                        <div className="flex shrink-0 items-center gap-1">
                          {!sup.isDefault && (
                            <button
                              type="button"
                              title={isJp ? 'デフォルトにする' : 'Đặt làm mặc định'}
                              onClick={() =>
                                onSaveSupportOrgs(
                                  supportOrgs.map((s) => ({ ...s, isDefault: s.id === sup.id }))
                                )
                              }
                              className="rounded border border-amber-200 bg-amber-50 p-1.5 text-amber-700 hover:bg-amber-100 cursor-pointer"
                            >
                              <Star className="h-3.5 w-3.5" aria-hidden="true" />
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => {
                              setEditingSupportId(sup.id);
                              setSupportForm({
                                registrationNumber: sup.registrationNumber,
                                corporateNumber: sup.corporateNumber,
                                organizationName: sup.organizationName,
                                postalCode: sup.postalCode || '',
                                address: sup.address,
                                phone: sup.phone || '',
                                isDefault: sup.isDefault,
                                sourceFileName: sup.sourceFileName,
                              });
                            }}
                            className="rounded border border-[#CBD5E1] bg-white p-1.5 text-[#475569] hover:bg-slate-50 cursor-pointer"
                          >
                            <Edit3 className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              onSaveSupportOrgs(supportOrgs.filter((s) => s.id !== sup.id))
                            }
                            className="rounded border border-rose-200 bg-rose-50 p-1.5 text-rose-700 hover:bg-rose-100 cursor-pointer"
                          >
                            <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                          </button>
                        </div>
                      </div>
                    </div>
                  ))
                )}
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
