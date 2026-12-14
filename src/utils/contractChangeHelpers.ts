import * as XLSX from 'xlsx';
import type {
  Candidate,
  ContractChangeProcedureType,
  ContractChangeProtectedField,
  ContractChangeRecord,
  ResignationRecord,
  WorkplaceLocationEntry,
} from '../types/crm';
import {
  addDaysToYmd,
  assessResignationDeadline,
  getJstTodayYmd,
  getResignationStatusLabel,
  mapIndustryToDefaultJobCategory,
  normalizeFlexibleDateToYmd,
  normalizeResignationNationality,
  sanitizeResidenceCardNumber,
  subtractDaysFromYmd,
  type ResignationDeadlineAssessment,
} from './resignationHelpers';
import {
  assessBusinessPermitExpiry,
  findMatchingCandidateForResignation,
  normalizePersonNameKey,
  parseTabSeparatedMatrix,
  stripPlaceholderExampleValue,
} from './nyukanHelpers';
import type { UiLang } from '../i18n/crmTranslations';

export const CONTRACT_CHANGE_PROCEDURE_OPTIONS: Array<{
  value: ContractChangeProcedureType;
  labelJa: string;
  labelVi: string;
  shortJa: string;
  shortVi: string;
}> = [
  {
    value: 'contract_change',
    labelJa: '契約変更（就業場所・労働条件）',
    labelVi: 'Thay đổi HĐ (Nơi làm việc / Điều kiện LĐ)',
    shortJa: '契約変更 (3-1-1 / 1-6)',
    shortVi: 'Đổi HĐ (3-1-1 / 1-6)',
  },
  {
    value: 'contract_termination',
    labelJa: '契約終了（3-1-1号）',
    labelVi: 'Kết thúc HĐ (Mẫu 3-1-1)',
    shortJa: '契約終了 (3-1-1)',
    shortVi: 'Kết thúc HĐ (3-1-1)',
  },
  {
    value: 'contract_new',
    labelJa: '新規契約締結（3-1-1号）',
    labelVi: 'Ký HĐ mới (Mẫu 3-1-1)',
    shortJa: '新規契約 (3-1-1)',
    shortVi: 'HĐ mới (3-1-1)',
  },
];

export function getContractChangeProcedureLabel(
  procedureType?: ContractChangeProcedureType | string,
  lang: UiLang = 'jp'
): string {
  const found =
    CONTRACT_CHANGE_PROCEDURE_OPTIONS.find((opt) => opt.value === procedureType) ||
    CONTRACT_CHANGE_PROCEDURE_OPTIONS[0];
  return lang === 'jp' ? found.labelJa : found.labelVi;
}

export function getContractChangeProcedureShortLabel(
  procedureType?: ContractChangeProcedureType | string,
  lang: UiLang = 'jp'
): string {
  const found =
    CONTRACT_CHANGE_PROCEDURE_OPTIONS.find((opt) => opt.value === procedureType) ||
    CONTRACT_CHANGE_PROCEDURE_OPTIONS[0];
  return lang === 'jp' ? found.shortJa : found.shortVi;
}

export function normalizeProcedureType(raw?: string): ContractChangeProcedureType {
  const s = String(raw || '').trim();
  if (s === 'contract_termination' || /終了|解除|退職/.test(s)) {
    return 'contract_termination';
  }
  if (s === 'contract_new' || /新規|転籍先|締結|入社/.test(s)) {
    return 'contract_new';
  }
  return 'contract_change';
}

export function normalizeAndAutoComputeContractChangeDates(
  rec: ContractChangeRecord
): ContractChangeRecord {
  const protectedFields = new Set(rec.manualProtectedFields || []);
  const effectiveChangeDate = normalizeFlexibleDateToYmd(rec.changeDate);
  const rawChangeStr = String(rec.changeDate || '').trim();
  const isUnconfirmed = !effectiveChangeDate && Boolean(rawChangeStr);
  const changeDateRaw = rec.changeDateRaw || (isUnconfirmed ? rawChangeStr : '');

  const existingDeadline = normalizeFlexibleDateToYmd(rec.paperworkDeadline);
  const existingLegal = normalizeFlexibleDateToYmd(rec.legalDeadline);

  let paperworkDeadline = existingDeadline;
  if (
    !protectedFields.has('paperworkDeadline') &&
    effectiveChangeDate &&
    (!paperworkDeadline || paperworkDeadline === effectiveChangeDate)
  ) {
    paperworkDeadline = subtractDaysFromYmd(effectiveChangeDate, 3);
  }

  let legalDeadline = existingLegal;
  if (!protectedFields.has('legalDeadline') && effectiveChangeDate && !legalDeadline) {
    legalDeadline = addDaysToYmd(effectiveChangeDate, 14);
  }

  return {
    ...rec,
    fullName: stripPlaceholderExampleValue(rec.fullName),
    companyName: stripPlaceholderExampleValue(rec.companyName),
    address: stripPlaceholderExampleValue(rec.address),
    residenceCardNumber: sanitizeResidenceCardNumber(
      stripPlaceholderExampleValue(rec.residenceCardNumber)
    ),
    visaStatus: stripPlaceholderExampleValue(rec.visaStatus) || '特定技能1号',
    nationality: normalizeResignationNationality(rec.nationality),
    procedureType: normalizeProcedureType(rec.procedureType),
    changeDate: effectiveChangeDate,
    changeDateRaw: changeDateRaw || undefined,
    paperworkDeadline,
    legalDeadline,
    paperworkStatus: rec.paperworkStatus || 'Chưa làm',
    submissionMethod: rec.submissionMethod || '電子申請',
  };
}

export function hasUnconfirmedContractChangeDate(
  rec: Partial<ContractChangeRecord>
): boolean {
  if (rec.paperworkStatus === 'Hoàn tất') return false;
  const hasChange = Boolean(normalizeFlexibleDateToYmd(rec.changeDate));
  const hasDeadline = Boolean(normalizeFlexibleDateToYmd(rec.paperworkDeadline));
  if (!hasChange || !hasDeadline) return true;
  if (rec.changeDateRaw && /[?？未確定未定]/.test(rec.changeDateRaw)) return true;
  return false;
}

export function assessContractChangeDeadline(
  paperworkDeadline: string,
  legalDeadline: string,
  paperworkStatus: string,
  lang: UiLang = 'vi'
): {
  urgency: ResignationDeadlineAssessment['urgency'];
  daysUntilInternal: number | null;
  daysUntilLegal: number | null;
  label: string;
} {
  const base = assessResignationDeadline(paperworkDeadline, paperworkStatus, lang);
  let daysUntilLegal: number | null = null;
  const legalNorm = normalizeFlexibleDateToYmd(legalDeadline);
  if (legalNorm) {
    const today = getJstTodayYmd();
    const t0 = new Date(`${today}T00:00:00+09:00`).getTime();
    const t1 = new Date(`${legalNorm}T00:00:00+09:00`).getTime();
    if (!Number.isNaN(t0) && !Number.isNaN(t1)) {
      daysUntilLegal = Math.round((t1 - t0) / 86400000);
    }
  }
  return {
    urgency: base.urgency,
    daysUntilInternal: base.daysLeft,
    daysUntilLegal,
    label: base.label,
  };
}

export function applyManualProtectionOnContractChangeSave(
  prev: ContractChangeRecord | null,
  next: ContractChangeRecord,
  explicitProtected: ContractChangeProtectedField[] = []
): ContractChangeRecord {
  const fields = new Set<ContractChangeProtectedField>([
    ...(prev?.manualProtectedFields || []),
    ...explicitProtected,
  ]);
  if (!prev) {
    if (next.nationality && next.nationality !== '国籍不明') fields.add('nationality');
    if (next.changeDate) fields.add('changeDate');
    if (next.paperworkDeadline) fields.add('paperworkDeadline');
    if (next.legalDeadline) fields.add('legalDeadline');
    if (next.paperworkStatus) fields.add('paperworkStatus');
    if (next.procedureType) fields.add('procedureType');
  } else {
    if (prev.nationality !== next.nationality) fields.add('nationality');
    if (prev.changeDate !== next.changeDate) fields.add('changeDate');
    if (prev.paperworkDeadline !== next.paperworkDeadline) fields.add('paperworkDeadline');
    if (prev.legalDeadline !== next.legalDeadline) fields.add('legalDeadline');
    if (prev.paperworkStatus !== next.paperworkStatus) fields.add('paperworkStatus');
    if (prev.procedureType !== next.procedureType) fields.add('procedureType');
  }
  const arr = Array.from(fields);
  return {
    ...next,
    manualProtectedFields: arr,
    gasProtected: arr.length > 0,
  };
}

export function convertResignationToContractChangeRecord(
  resig: ResignationRecord,
  procedureType: ContractChangeProcedureType = 'contract_change'
): ContractChangeRecord {
  const changeDate = resig.resignationDate || '';
  const paperworkDeadline = changeDate
    ? subtractDaysFromYmd(changeDate, 3)
    : resig.paperworkDeadline || '';
  const legalDeadline = changeDate ? addDaysToYmd(changeDate, 14) : '';
  const id = `cc_from_${resig.id}`;

  return normalizeAndAutoComputeContractChangeDates({
    id,
    managementCode: resig.managementCode,
    fullName: resig.fullName,
    nationality: resig.nationality,
    gender: resig.gender || '男',
    birthDate: resig.birthDate || '',
    address: resig.address || '',
    residenceCardNumber: resig.residenceCardNumber || '',
    visaStatus: '特定技能1号',
    visaExpiry: resig.visaExpiry || '',
    companyName: resig.previousCompany || '',
    procedureType,
    changeDate,
    changeDateRaw: resig.resignationDateRaw,
    paperworkDeadline,
    legalDeadline,
    paperworkStatus: resig.paperworkStatus === 'Hoàn tất' ? 'Hoàn tất' : 'Chưa làm',
    industry: resig.industry || '',
    jobCategory:
      resig.jobCategory || mapIndustryToDefaultJobCategory(resig.industry || ''),
    jlpt: resig.jlpt || 'N3',
    changeDetails:
      procedureType === 'contract_change'
        ? '就業場所・労働条件の変更（参考様式第3-1-1号 / 1-6別紙）'
        : procedureType === 'contract_termination'
        ? '特定技能雇用契約の終了（参考様式第3-1-1号）'
        : '新規特定技能雇用契約の締結（参考様式第3-1-1号）',
    handoverNotes: resig.handoverNotes || '',
    phone: resig.phone || '',
    fbName: resig.fbName || '',
    submissionMethod: resig.submissionMethod || '電子申請',
    sourceResignationId: resig.id,
    updatedAt: new Date().toISOString(),
  });
}

export type ContractChangeEigyoPresetId =
  | 'cc_std'
  | 'cc_batch'
  | 'cc_urgent'
  | 'cc_internal_overdue_legal_ok'
  | 'cc_expired_permit_collect';

export function buildContractChangeEigyoMessage(params: {
  companyName?: string;
  peopleNames: string[];
  changeDate?: string;
  legalDeadline?: string;
  procedureType?: ContractChangeProcedureType;
  mode?: ContractChangeEigyoPresetId;
  visaExpiry?: string;
  workplaces?: WorkplaceLocationEntry[];
}): string {
  const rawComp =
    String(params.companyName || '')
      .replace(/^\[?\s*\d+\s*\]?\s*/, '')
      .trim() || '受入企業';
  const comp = rawComp.replace(/\s*株式会社\s*/g, '（株）').replace(/\s*\(株\)\s*/g, '（株）').trim();
  const cleanNames = params.peopleNames.map((n) => n.trim()).filter(Boolean);
  const count = cleanNames.length || 1;
  const targetLabel =
    count > 1
      ? `${cleanNames[0]} 様ほか計${count}名`
      : cleanNames[0]
      ? `${cleanNames[0]} 様`
      : '対象者';
  const nameBullets =
    count > 1 ? `\n・対象者一覧（${count}名）:\n  ${cleanNames.map((n) => `・${n} 様`).join('\n  ')}` : '';

  const changeDisplay = params.changeDate ? `${params.changeDate}` : '確認中';
  const legalDisplay =
    params.legalDeadline ||
    (params.changeDate ? addDaysToYmd(params.changeDate, 14) : '変更日から14日以内');
  const internalDeadlineDisplay = params.changeDate
    ? addDaysToYmd(params.changeDate, -3)
    : '変更日の3日前';
  const procLabel = getContractChangeProcedureLabel(params.procedureType, 'jp');
  const docLabel =
    params.procedureType === 'contract_change'
      ? '参考様式第3-1-1号（契約変更届）および第1-6号別紙（就業場所一覧）'
      : '参考様式第3-1-1号（特定技能雇用契約の変更・終了・締結に係る届出書）';

  if (params.mode === 'cc_internal_overdue_legal_ok') {
    const normVisaExpiry = normalizeFlexibleDateToYmd(params.visaExpiry || '');
    const todayYmd = getJstTodayYmd();
    const isVisaExpired = Boolean(normVisaExpiry && normVisaExpiry < todayYmd);

    return [
      '営業担当者様（※社内期限超過・法定期限内フォローのお願い）',
      '',
      'お疲れ様です。書類担当です。',
      `【${comp}】様（${targetLabel}）の「${procLabel}」につきまして、`,
      `社内準備目安（変更日の3日前：${internalDeadlineDisplay}）は経過しておりますが、`,
      `出入国在留管理局への【法定期限：${legalDisplay}（変更日から14日以内）】にはまだ間に合う状況です。`,
      '',
      `・変更年月日：${changeDisplay}`,
      `・入管届出の最終法定期限：${legalDisplay}（必着・厳守）`,
      nameBullets,
      '',
      '大変お手数ですが、法定提出期限内の届出完了に向けて、企業様への提出状況のご確認・フォローをお願いいたします。',
      ...(isVisaExpired
        ? [
            `※あわせて、対象者の在留期限（${normVisaExpiry}）が経過しておりますため、更新・変更後の【新しい在留カードの両面写し】の回収もよろしくお願いいたします。`,
          ]
        : []),
    ]
      .filter((l) => l !== undefined && !(l === '' && nameBullets === '' && false))
      .join('\n')
      .replace(/\n{3,}/g, '\n\n');
  }

  if (params.mode === 'cc_expired_permit_collect') {
    const expiredWorkplaces = (params.workplaces || []).filter((wp) => {
      const assess = assessBusinessPermitExpiry(wp.validUntil, 'jp', {
        permitType: wp.permitType,
        isIndefinite: wp.isIndefinite,
      });
      return assess.status === 'expired';
    });

    const expiredStoreLines =
      expiredWorkplaces.length > 0
        ? expiredWorkplaces.map(
            (wp, idx) =>
              `  ${idx + 1}. ${wp.storeNameJa || '事業所名未入力'}（記載有効期限：${wp.validUntil} 切れ）`
          )
        : [
            '  ※現在1-6別紙一覧にて有効期限切れが確認された店舗（例：〇〇店）の最新版写しをご確認ください。',
            '  （※集団給食施設等の「営業届出済（無期限）」店舗は除外しております）',
          ];

    return [
      '営業担当者様（営業許可証の最新版回収依頼）',
      '',
      'お疲れ様です。書類担当です。',
      `【${comp}】様の「参考様式第1-6号別紙（就業の場所の一覧）」作成・確認にあたり、以下の店舗にて営業許可証の有効期限切れが確認されました。`,
      '',
      '■ 最新版 営業許可証のご回収をお願いしたい店舗',
      ...expiredStoreLines,
      '',
      '恐れ入りますが、先方企業様へ更新済みの【最新営業許可証（写し・PDFまたは写真）】をご依頼・回収のうえご共有いただけますでしょうか。よろしくお願いいたします。',
    ].join('\n');
  }

  if (params.mode === 'cc_urgent') {
    return [
      '営業担当者様（※至急・提出期限リマインド）',
      '',
      'お疲れ様です。書類担当です。',
      `【${comp}】様（${targetLabel}）の「${procLabel}」について、出入国在留管理局への届出書類（${docLabel}）を作成いたしました。`,
      '',
      `・変更年月日：${changeDisplay}`,
      `・入管届出の法定提出期限：${legalDisplay}（変更日から2週間以内）`,
      nameBullets,
      '',
      '法定提出期限（変更日から2週間以内）が迫っております。',
      '内容をご確認のうえ、企業様へ至急ご提出・ご対応の共有をお願いいたします。',
    ]
      .filter((l) => l !== undefined && !(l === '' && nameBullets === '' && false))
      .join('\n')
      .replace(/\n{3,}/g, '\n\n');
  }

  if (params.mode === 'cc_batch' || count > 1) {
    return [
      '営業担当者様',
      '',
      'お疲れ様です。書類担当です。',
      `【${comp}】様（計${count}名一括）の「${procLabel}」につきまして、`,
      `入管届出書類（${docLabel}）を作成いたしましたのでお送りいたします。`,
      '',
      `・対象人数：${count}名`,
      `・変更年月日：${changeDisplay}`,
      `・入管届出の法定期限：${legalDisplay}（変更日から2週間以内）`,
      nameBullets,
      '',
      '添付ファイルをご確認のうえ、企業様へのご共有および期限内の届出対応をお願いいたします。',
    ]
      .join('\n')
      .replace(/\n{3,}/g, '\n\n');
  }

  return [
    '営業担当者様',
    '',
    'お疲れ様です。書類担当です。',
    `【${comp}】様（${targetLabel}）の「${procLabel}」につきまして、`,
    `入管届出書類（${docLabel}）を作成いたしましたので送付いたします。`,
    '',
    `・変更年月日：${changeDisplay}`,
    `・入管届出の法定期限：${legalDisplay}（変更日から2週間以内）`,
    '',
    '内容をご確認のうえ、企業様へお渡しいただき、変更日から2週間以内の提出フォローをお願いいたします。',
  ].join('\n');
}

export function buildContractChangeEigyoPresetMessage(
  presetId: ContractChangeEigyoPresetId,
  params: {
    companyName?: string;
    peopleNames: string[];
    changeDate?: string;
    legalDeadline?: string;
    procedureType?: ContractChangeProcedureType;
    visaExpiry?: string;
    workplaces?: WorkplaceLocationEntry[];
  }
): string {
  return buildContractChangeEigyoMessage({
    ...params,
    mode: presetId,
  });
}

export interface ContractChangeImportPreviewRow extends ContractChangeRecord {
  _rowIndex: number;
  _isValid: boolean;
  _warning?: string;
}

export function parseContractChangeSpreadsheetFile(file: File): Promise<{
  rows: ContractChangeImportPreviewRow[];
  sheetName: string;
}> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buffer = e.target?.result;
        const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
        const sheetName = wb.SheetNames[0] || 'Sheet1';
        const ws = wb.Sheets[sheetName];
        if (!ws) {
          resolve({ rows: [], sheetName });
          return;
        }
        const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
          header: 1,
          raw: true,
          defval: '',
        });
        if (!matrix || matrix.length === 0) {
          resolve({ rows: [], sheetName });
          return;
        }
        const text = matrix
          .map((row) => (Array.isArray(row) ? row.map((v) => String(v ?? '')).join('\t') : ''))
          .join('\n');
        const parsed = parseGoogleSheetsContractChangePaste(text, {
          existingRecords: [],
          candidates: [],
        });
        const rows: ContractChangeImportPreviewRow[] = parsed.includedRows.map((item, idx) => ({
          ...item.record,
          _rowIndex: idx + 1,
          _isValid: Boolean(item.record.fullName && item.record.companyName),
        }));
        resolve({ rows, sheetName });
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(reader.error || new Error('File read error'));
    reader.readAsArrayBuffer(file);
  });
}

export interface PastedContractChangePreviewRow {
  rowIndex: number;
  record: ContractChangeRecord;
  isDuplicate: boolean;
}

export function parseGoogleSheetsContractChangePaste(
  rawText: string,
  options: {
    existingRecords: ContractChangeRecord[];
    candidates?: Candidate[];
  }
): {
  totalRowsParsed: number;
  includedRows: PastedContractChangePreviewRow[];
} {
  const matrix = parseTabSeparatedMatrix(rawText);
  if (matrix.length === 0) {
    return { totalRowsParsed: 0, includedRows: [] };
  }

  let headerIdx = -1;
  const colIdx = {
    mgmt: -1,
    name: -1,
    nat: -1,
    company: -1,
    procedure: -1,
    changeDate: -1,
    deadline: -1,
    status: -1,
    cardNo: -1,
    visaExpiry: -1,
    industry: -1,
    notes: -1,
  };

  for (let i = 0; i < Math.min(8, matrix.length); i += 1) {
    const joined = matrix[i].join(' ').toLowerCase();
    if (/氏名|名前|họ tên|企業|会社|công ty|変更|契約/.test(joined)) {
      headerIdx = i;
      matrix[i].forEach((cell, c) => {
        const h = cell.trim().toLowerCase();
        if (/管理番号|no\.?|コード/.test(h) && colIdx.mgmt < 0) colIdx.mgmt = c;
        else if (/氏名|名前|họ.*tên|full\s*name/.test(h) && colIdx.name < 0) colIdx.name = c;
        else if (/国籍|quốc tịch/.test(h) && colIdx.nat < 0) colIdx.nat = c;
        else if (/企業|会社|受入|công ty/.test(h) && colIdx.company < 0) colIdx.company = c;
        else if (/手続き|区分|種別|契約|loại/.test(h) && colIdx.procedure < 0) colIdx.procedure = c;
        else if (/変更日|変更年月日|退職日|ngày/.test(h) && colIdx.changeDate < 0) colIdx.changeDate = c;
        else if (/期限|提出|hạn/.test(h) && colIdx.deadline < 0) colIdx.deadline = c;
        else if (/進捗|ステータス|trạng thái/.test(h) && colIdx.status < 0) colIdx.status = c;
        else if (/在留カード|カード番号|card/.test(h) && colIdx.cardNo < 0) colIdx.cardNo = c;
        else if (/在留期限|満了/.test(h) && colIdx.visaExpiry < 0) colIdx.visaExpiry = c;
        else if (/分野|業種|ngành/.test(h) && colIdx.industry < 0) colIdx.industry = c;
        else if (/メモ|備考|内容|ghi chú/.test(h) && colIdx.notes < 0) colIdx.notes = c;
      });
      break;
    }
  }

  const startRow = headerIdx >= 0 ? headerIdx + 1 : 0;
  const existingKeys = new Set(
    options.existingRecords.map((r) => normalizePersonNameKey(r.fullName))
  );
  const includedRows: PastedContractChangePreviewRow[] = [];

  for (let r = startRow; r < matrix.length; r += 1) {
    const row = matrix[r];
    if (!row || row.every((v) => !v.trim())) continue;

    const fullName =
      (colIdx.name >= 0 ? row[colIdx.name] : row[1] || row[0] || '').trim();
    if (!fullName || /^[-ー]+$/.test(fullName)) continue;

    const companyName =
      (colIdx.company >= 0 ? row[colIdx.company] : row[3] || row[2] || '').trim() || '未設定企業';
    const rawChangeDate =
      (colIdx.changeDate >= 0 ? row[colIdx.changeDate] : row[4] || '').trim();
    const rawProc = colIdx.procedure >= 0 ? row[colIdx.procedure] : '';
    const rawNat = colIdx.nat >= 0 ? row[colIdx.nat] : '';

    const tempRec: ContractChangeRecord = normalizeAndAutoComputeContractChangeDates({
      id: `cc_${Date.now()}_${r}_${Math.random().toString(36).slice(2, 6)}`,
      managementCode: colIdx.mgmt >= 0 ? row[colIdx.mgmt].trim() : undefined,
      fullName,
      nationality: rawNat || '国籍不明',
      companyName,
      procedureType: normalizeProcedureType(rawProc),
      changeDate: rawChangeDate,
      paperworkDeadline: colIdx.deadline >= 0 ? row[colIdx.deadline].trim() : '',
      legalDeadline: '',
      paperworkStatus: (colIdx.status >= 0 && row[colIdx.status].trim()) || 'Chưa làm',
      residenceCardNumber: colIdx.cardNo >= 0 ? row[colIdx.cardNo].trim() : '',
      visaExpiry: colIdx.visaExpiry >= 0 ? normalizeFlexibleDateToYmd(row[colIdx.visaExpiry]) : '',
      industry: colIdx.industry >= 0 ? row[colIdx.industry].trim() : '',
      handoverNotes: colIdx.notes >= 0 ? row[colIdx.notes].trim() : '',
      updatedAt: new Date().toISOString(),
    });

    if (options.candidates && options.candidates.length > 0) {
      const mc = findMatchingCandidateForResignation(
        { fullName: tempRec.fullName } as ResignationRecord,
        options.candidates
      );
      if (mc) {
        if (!tempRec.residenceCardNumber && mc.residenceCardNumber) {
          tempRec.residenceCardNumber = sanitizeResidenceCardNumber(mc.residenceCardNumber);
        }
        if (!tempRec.birthDate && mc.birthDate) tempRec.birthDate = mc.birthDate;
        if (!tempRec.gender && mc.gender) tempRec.gender = mc.gender;
        if (!tempRec.address && mc.address) tempRec.address = mc.address;
        if (!tempRec.visaExpiry && mc.visaExpiry) tempRec.visaExpiry = mc.visaExpiry;
        if ((!tempRec.nationality || tempRec.nationality === '国籍不明') && mc.nationality) {
          tempRec.nationality = normalizeResignationNationality(mc.nationality);
        }
        tempRec.linkedCandidateId = mc.id;
      }
    }

    includedRows.push({
      rowIndex: r + 1,
      record: tempRec,
      isDuplicate: existingKeys.has(normalizePersonNameKey(fullName)),
    });
  }

  return {
    totalRowsParsed: Math.max(0, matrix.length - startRow),
    includedRows,
  };
}

export function mergePastedContractChangesPreservingExisting(
  existing: ContractChangeRecord[],
  incoming: ContractChangeRecord[]
): {
  mergedList: ContractChangeRecord[];
  addedCount: number;
  updatedCount: number;
} {
  const result = [...existing];
  let addedCount = 0;
  let updatedCount = 0;

  incoming.forEach((inc) => {
    const normInc = normalizeAndAutoComputeContractChangeDates(inc);
    const key = normalizePersonNameKey(normInc.fullName);
    const idx = result.findIndex(
      (ex) =>
        normalizePersonNameKey(ex.fullName) === key &&
        (!ex.companyName ||
          !normInc.companyName ||
          ex.companyName.toLowerCase() === normInc.companyName.toLowerCase())
    );
    if (idx < 0) {
      result.unshift(normInc);
      addedCount += 1;
    } else {
      const ex = result[idx];
      const prot = new Set(ex.manualProtectedFields || []);
      result[idx] = {
        ...ex,
        managementCode: ex.managementCode || normInc.managementCode,
        nationality:
          prot.has('nationality') || (ex.nationality && ex.nationality !== '国籍不明')
            ? ex.nationality
            : normInc.nationality,
        gender: ex.gender || normInc.gender,
        birthDate: ex.birthDate || normInc.birthDate,
        address: ex.address || normInc.address,
        residenceCardNumber: ex.residenceCardNumber || normInc.residenceCardNumber,
        visaExpiry: ex.visaExpiry || normInc.visaExpiry,
        changeDate: prot.has('changeDate') ? ex.changeDate : ex.changeDate || normInc.changeDate,
        paperworkDeadline: prot.has('paperworkDeadline')
          ? ex.paperworkDeadline
          : ex.paperworkDeadline || normInc.paperworkDeadline,
        legalDeadline: prot.has('legalDeadline')
          ? ex.legalDeadline
          : ex.legalDeadline || normInc.legalDeadline,
        industry: ex.industry || normInc.industry,
        jobCategory: ex.jobCategory || normInc.jobCategory,
        changeDetails: ex.changeDetails || normInc.changeDetails,
        handoverNotes: ex.handoverNotes || normInc.handoverNotes,
        phone: ex.phone || normInc.phone,
        fbName: ex.fbName || normInc.fbName,
        updatedAt: new Date().toISOString(),
      };
      updatedCount += 1;
    }
  });

  return { mergedList: result, addedCount, updatedCount };
}

export function exportContractChangesToExcel(
  records: ContractChangeRecord[],
  lang: UiLang = 'vi'
): string {
  const rows = records.map((r, idx) => ({
    No: idx + 1,
    [lang === 'jp' ? '管理番号' : 'Mã QL']: r.managementCode || '',
    [lang === 'jp' ? '氏名' : 'Họ tên']: r.fullName,
    [lang === 'jp' ? '国籍' : 'Quốc tịch']: r.nationality || '',
    [lang === 'jp' ? '性別' : 'Giới tính']: r.gender || '',
    [lang === 'jp' ? '生年月日' : 'Ngày sinh']: r.birthDate || '',
    [lang === 'jp' ? '在留カード番号' : 'Số Thẻ ngoại kiều']: r.residenceCardNumber || '',
    [lang === 'jp' ? '在留期限' : 'Hạn visa']: r.visaExpiry || '',
    [lang === 'jp' ? '受入企業' : 'Công ty tiếp nhận']: r.companyName,
    [lang === 'jp' ? '手続区分' : 'Loại thủ tục']: getContractChangeProcedureLabel(r.procedureType, lang),
    [lang === 'jp' ? '変更年月日' : 'Ngày thay đổi / HĐ']: r.changeDate || r.changeDateRaw || '',
    [lang === 'jp' ? '社内準備期限(-3日)' : 'Hạn chuẩn bị (-3 ngày)']: r.paperworkDeadline || '',
    [lang === 'jp' ? '入管法定期限(+14日)' : 'Hạn luật định Nyukan (+14 ngày)']: r.legalDeadline || '',
    [lang === 'jp' ? '進捗ステータス' : 'Trạng thái']: getResignationStatusLabel(r.paperworkStatus, lang),
    [lang === 'jp' ? '変更内容' : 'Nội dung thay đổi']: r.changeDetails || '',
    [lang === 'jp' ? 'メモ' : 'Ghi chú']: r.handoverNotes || '',
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, lang === 'jp' ? '契約変更管理' : 'ContractChanges');
  const fileName = `契約変更・転籍管理_${getJstTodayYmd()}.xlsx`;
  XLSX.writeFile(wb, fileName);
  return fileName;
}
