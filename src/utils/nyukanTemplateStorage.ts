import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import type {
  NyukanBilingualLang,
  NyukanCompanyMaster,
  NyukanTemplateMeta,
  NyukanTemplateType,
  RegisteredSupportOrgMaster,
  WorkplaceLocationEntry,
} from '../types/crm';
import { STORAGE_KEYS } from '../data/seedData';
import {
  BILINGUAL_LANG_OPTIONS,
  getSignatureBilingualLabel,
  sanitizePostalCode,
  stripForeignAnnotationsFromJaText,
  stripPlaceholderExampleValue,
} from './nyukanHelpers';
import {
  abbreviateCompanyKabushiki,
  formatDateSeireki,
  sanitizeResidenceCardNumber,
  toSeirekiParts,
} from './resignationHelpers';
import {
  extractBase64FromDataUrl,
  getPngDimensionsFromDataUrl,
} from './signatureImageHelper';

const IDB_NAME = 'tokutei_crm_nyukan_tpl_idb';
const IDB_VERSION = 1;
const IDB_STORE = 'nyukan_templates';

export const BUNDLED_OFFICIAL_TEMPLATE_URLS: Partial<Record<NyukanTemplateType, string>> = {
  '3-1-2': '/templates/nyukan/001378824_3-1-2.xlsx',
  '3-1-1': '/templates/nyukan/001340519_3-1-1.xlsx',
  '3-1-besshi': '/templates/nyukan/001340520_3-1-besshi.xlsx',
  '3-4': '/templates/nyukan/001340525_3-4.xlsx',
};

export const ISA_OFFICIAL_FORM_URL =
  'https://www.moj.go.jp/isa/applications/procedures/nyuukokukanri07_00187.html';

export const NYUKAN_TEMPLATE_LABELS: Record<
  NyukanTemplateType,
  { code: string; titleJa: string; titleVi: string }
> = {
  '3-1-2': {
    code: '参考様式第3-1-2号',
    titleJa: '特定技能雇用契約の終了に係る届出書',
    titleVi: 'Thông báo chấm dứt hợp đồng (Mẫu 3-1-2)',
  },
  '3-1-besshi': {
    code: '参考様式第3-1号（別紙）',
    titleJa: '届出対象となる特定技能外国人の一覧（複数名一括用）',
    titleVi: 'Phụ lục danh sách nhiều người (Mẫu 3-1 別紙)',
  },
  '3-1-1': {
    code: '参考様式第3-1-1号',
    titleJa: '特定技能雇用契約の変更に係る届出書',
    titleVi: 'Thông báo thay đổi hợp đồng (Mẫu 3-1-1)',
  },
  '1-6-besshi': {
    code: '参考様式第1-6号（別紙）',
    titleJa: '雇用条件書（別紙）Ⅱ. 就業の場所の一覧',
    titleVi: 'Phụ lục điều kiện lao động / Danh sách nơi làm việc (1-6別紙)',
  },
  '3-4': {
    code: '参考様式第3-4号',
    titleJa: '受入れ困難に係る届出書',
    titleVi: 'Thông báo khó tiếp nhận tiếp khi nghỉ trước hạn (Mẫu 3-4)',
  },
};

export interface NyukanPersonData {
  fullName: string;
  gender: string; // 男 / 女 / 男性 / 女性
  birthDate: string; // YYYY-MM-DD
  nationality: string;
  address?: string; // 住居地（在留カード）
  residenceCardNumber: string;
  visaStatus?: string; // 在留資格 (e.g. 特定技能1号)
  visaPeriod?: string; // 在留期間 (e.g. 1年)
  visaExpiry?: string; // YYYY-MM-DD
  industry: string; // 特定産業分野
  jobCategory: string; // 業務区分
  resignationDate?: string; // 対象者ごとの退職日（YYYY-MM-DD）
  supportEndDate?: string; // 対象者ごとの支援終了日（YYYY-MM-DD）
  reasonCode?: string; // 対象者ごとの退職事由コード
}

export interface Nyukan312FormData {
  person: NyukanPersonData;
  batchPeople?: NyukanPersonData[]; // When exporting 3-1号別紙 or batch ZIP for multiple leavers
  terminationDate: string; // YYYY-MM-DD (雇用契約終了年月日)
  supportEndDate?: string; // YYYY-MM-DD (支援委託契約終了日)
  submissionMethod?: string; // 電子申請 / 窓口・郵送
  reasonCode: string; // e.g. '10. 自己都合退職（本人からの申出による退職）'
  reasonCategory: 'foreigner' | 'employer'; // 外国人の都合による終了 vs 受入機関の都合
  reasonDetailNote?: string;
  company: Partial<NyukanCompanyMaster>;
  supportOrg: Partial<RegisteredSupportOrgMaster>;
  submissionDate?: string; // YYYY-MM-DD
}

export interface Nyukan34FormData {
  person: NyukanPersonData;
  batchPeople?: NyukanPersonData[];
  occurrenceDate: string; // YYYY-MM-DD (受入れ困難事由発生年月日)
  reasonCode: string;
  reasonDetailNote: string; // 受入れが困難となった理由
  transferSupportMeasures: string; // 転職支援・講じた措置
  submissionMethod?: string;
  company: Partial<NyukanCompanyMaster>;
  supportOrg: Partial<RegisteredSupportOrgMaster>;
  submissionDate?: string; // YYYY-MM-DD
}

export interface Nyukan311FormData {
  person: NyukanPersonData;
  changeDate: string; // YYYY-MM-DD (変更年月日)
  changeSummary?: string;
  company: Partial<NyukanCompanyMaster>;
  supportOrg: Partial<RegisteredSupportOrgMaster>;
  submissionDate?: string;
}

export interface Nyukan16BesshiFormData {
  personName: string;
  nationality: string;
  bilingualLang: NyukanBilingualLang;
  companyName: string;
  workplaces: WorkplaceLocationEntry[];
  eventDate?: string;
  submissionDate?: string;
  signatureImageDataUrl?: string;
}

// ============================================================================
// INDEXEDDB TEMPLATE STORAGE (SAFE AGAINST LOCALSTORAGE QUOTA)
// ============================================================================

const isIdbAvailable = () =>
  typeof window !== 'undefined' && typeof window.indexedDB !== 'undefined';

function openTemplateDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (!isIdbAvailable()) {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = window.indexedDB.open(IDB_NAME, IDB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE, { keyPath: 'type' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Failed to open template DB'));
  });
}

export function loadNyukanTemplateMetaMap(): Partial<Record<NyukanTemplateType, NyukanTemplateMeta>> {
  if (typeof localStorage === 'undefined') return {};
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.NYUKAN_TEMPLATE_META);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Partial<Record<NyukanTemplateType, NyukanTemplateMeta>>;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function saveNyukanTemplateMetaMap(
  map: Partial<Record<NyukanTemplateType, NyukanTemplateMeta>>
): void {
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.setItem(STORAGE_KEYS.NYUKAN_TEMPLATE_META, JSON.stringify(map));
  } catch {
    // ignore storage quota
  }
}

export async function saveOfficialNyukanTemplate(
  type: NyukanTemplateType,
  file: File
): Promise<NyukanTemplateMeta> {
  const buffer = await file.arrayBuffer();
  // Validate readable workbook
  const wb = XLSX.read(buffer, { type: 'array' });
  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    throw new Error('File Excel mẫu không có sheet hợp lệ.');
  }

  const meta: NyukanTemplateMeta = {
    type,
    fileName: file.name,
    uploadedAt: new Date().toISOString(),
    sizeBytes: buffer.byteLength,
  };

  if (isIdbAvailable()) {
    const db = await openTemplateDb();
    try {
      await new Promise<void>((resolve, reject) => {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).put({ type, buffer, meta });
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error || new Error('IDB write failed'));
      });
    } finally {
      db.close();
    }
  }

  const currentMap = loadNyukanTemplateMetaMap();
  currentMap[type] = meta;
  saveNyukanTemplateMetaMap(currentMap);
  return meta;
}

export async function getOfficialNyukanTemplateBuffer(
  type: NyukanTemplateType
): Promise<ArrayBuffer | null> {
  if (isIdbAvailable()) {
    let db: IDBDatabase | null = null;
    try {
      db = await openTemplateDb();
      const idbBuf = await new Promise<ArrayBuffer | null>((resolve) => {
        const tx = db!.transaction(IDB_STORE, 'readonly');
        const req = tx.objectStore(IDB_STORE).get(type);
        req.onsuccess = () => {
          const res = req.result as { buffer?: ArrayBuffer } | undefined;
          resolve(res?.buffer instanceof ArrayBuffer ? res.buffer : null);
        };
        req.onerror = () => resolve(null);
      });
      if (idbBuf) return idbBuf;
    } catch {
      // fall through to bundled official template
    } finally {
      if (db) db.close();
    }
  }

  const bundledUrl = BUNDLED_OFFICIAL_TEMPLATE_URLS[type];
  if (bundledUrl && typeof fetch === 'function') {
    try {
      const resp = await fetch(bundledUrl);
      if (resp.ok) {
        return await resp.arrayBuffer();
      }
    } catch {
      // fall through
    }
  }
  return null;
}

export async function removeOfficialNyukanTemplate(type: NyukanTemplateType): Promise<void> {
  if (isIdbAvailable()) {
    let db: IDBDatabase | null = null;
    try {
      db = await openTemplateDb();
      await new Promise<void>((resolve) => {
        const tx = db!.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).delete(type);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      });
    } catch {
      // ignore
    } finally {
      if (db) db.close();
    }
  }
  const currentMap = loadNyukanTemplateMetaMap();
  delete currentMap[type];
  saveNyukanTemplateMetaMap(currentMap);
}

// ============================================================================
// LABEL-BASED EXCEL TEMPLATE SCANNER & XML PRESERVING WRITER (PART 4)
// ============================================================================

function colIndexToLetters(colIdx: number): string {
  let n = colIdx + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

function lettersToColIndex(letters: string): number {
  let col = 0;
  for (let i = 0; i < letters.length; i += 1) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return col - 1;
}

function escapeXmlText(val: string): string {
  return String(val || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function formatJpDateFields(ymd?: string): string {
  const s = String(ymd || '').trim();
  if (!s) return '';
  return formatDateSeireki(s, 'spaced');
}

function stripLeadingItemNumber(label: string): string {
  return String(label || '')
    .replace(/^[①-⑳]\s*/, '')
    .replace(/^[（(]\s*[0-9０-９]+\s*[）)]\s*/, '')
    .replace(/^[0-9０-９]+[\.．、]\s*/, '')
    .trim();
}

function cleanOrgAddressWithoutDuplicates(
  rawAddress?: string,
  orgName?: string,
  rawPostal?: string
): { postal: string; address: string } {
  const postal = sanitizePostalCode(rawPostal) || sanitizePostalCode(rawAddress);
  let addr = String(rawAddress || '')
    .replace(/〒\s*\d{3}\s*[-−ー]\s*\d{4}(?:[a-zA-Z]-\d{4})?/g, ' ')
    .replace(/^\s*\d{3}-\d{4}\s*/, '')
    .replace(/\s+/g, ' ')
    .trim();
  const cleanOrg = String(orgName || '').trim();
  if (cleanOrg && addr.startsWith(cleanOrg)) {
    addr = addr.slice(cleanOrg.length).replace(/^[\s　,，:：]+/, '').trim();
  }
  return { postal, address: addr };
}

export interface ExcelCellPatch {
  sheetName: string;
  r: number; // 0-indexed
  c: number; // 0-indexed
  value: string;
  allowEmpty?: boolean;
}

function buildMergeResolver(ws: XLSX.WorkSheet): (r: number, c: number) => { r: number; c: number } {
  const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
  return (r: number, c: number) => {
    for (const m of merges) {
      if (r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c) {
        return { r: m.s.r, c: m.s.c };
      }
    }
    return { r, c };
  };
}

function readCellText(ws: XLSX.WorkSheet, r: number, c: number): string {
  const addr = XLSX.utils.encode_cell({ r, c });
  const cell = ws[addr] as XLSX.CellObject | undefined;
  if (!cell) return '';
  return String(cell.w ?? cell.v ?? '').replace(/\s+/g, ' ').trim();
}

const KNOWN_LABEL_RX =
  /^(?:[①-⑳]\s*|[（(]\s*[0-9０-９]+\s*[）)]\s*)?(?:氏名|氏\s*名|性別|生年月日|国籍・地域|国籍|住居地|居住地|現住所|在留カード番号|在留資格|在留期間|在留期限|特定産業分野|業務区分|法人番号|機関の氏名又は名称|機関の名称|受入機関|企業名|郵便番号|機関の住所|所在地|住所|電話番号|担当者|登録番号|雇用契約終了年月日|委託契約終了年月日|支援委託契約|受入れ困難事由発生年月日|事由発生日|事案の概要|変更年月日|契約終了事由|届出日|届出年月日|作成日|作成年月日|提出日|確認日|確認年月日)/;

function findValueTargetAnchor(
  ws: XLSX.WorkSheet,
  resolveAnchor: (r: number, c: number) => { r: number; c: number },
  labelR: number,
  labelC: number,
  maxRow: number,
  maxCol: number
): { r: number; c: number } | null {
  const labelAnchor = resolveAnchor(labelR, labelC);
  const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
  const labelMerge = merges.find(
    (m) => labelR >= m.s.r && labelR <= m.e.r && labelC >= m.s.c && labelC <= m.e.c
  );

  // 1. Scan right on the same row skipping cells inside the same merge box
  for (let c = labelC + 1; c <= Math.min(maxCol, labelC + 14); c += 1) {
    const candidateAnchor = resolveAnchor(labelR, c);
    if (candidateAnchor.r === labelAnchor.r && candidateAnchor.c === labelAnchor.c) {
      continue;
    }
    const existingText = readCellText(ws, candidateAnchor.r, candidateAnchor.c);
    if (existingText && KNOWN_LABEL_RX.test(existingText)) {
      break;
    }

    // If the label is a merged cell (e.g. V28:Z29 業務区分) and the cell immediately after it (AA28)
    // is an unmerged empty 1-column spacer followed directly by a multi-column merged box (AB28:AI29),
    // skip the spacer column and target the real merged value box.
    const candMerge = merges.find(
      (m) =>
        candidateAnchor.r >= m.s.r &&
        candidateAnchor.r <= m.e.r &&
        candidateAnchor.c >= m.s.c &&
        candidateAnchor.c <= m.e.c
    );
    if (labelMerge && !candMerge && !existingText && c + 1 <= maxCol) {
      const nextAnchor = resolveAnchor(labelR, c + 1);
      const nextMerge = merges.find(
        (m) =>
          nextAnchor.r >= m.s.r &&
          nextAnchor.r <= m.e.r &&
          nextAnchor.c >= m.s.c &&
          nextAnchor.c <= m.e.c &&
          m.e.c > m.s.c
      );
      const nextText = readCellText(ws, nextAnchor.r, nextAnchor.c);
      if (nextMerge && (!nextText || !KNOWN_LABEL_RX.test(nextText))) {
        return nextAnchor;
      }
    }

    return candidateAnchor;
  }

  // 2. Fallback: cell directly below
  if (labelR + 1 <= maxRow) {
    const belowAnchor = resolveAnchor(labelR + 1, labelC);
    if (belowAnchor.r !== labelAnchor.r || belowAnchor.c !== labelAnchor.c) {
      return belowAnchor;
    }
  }
  return null;
}

export interface OfficialTemplateApplyOptions {
  hideRows1BasedBySheet?: Record<string, number[]>;
  landscapeFitOnePage?: boolean;
  pageOrientation?: 'portrait' | 'landscape';
  fitToHeight?: number;
}

export interface Unified16PreviewRowCell {
  text: string;
  colSpan: number;
  rowSpan: number;
  align?: 'left' | 'center' | 'right';
  isHeader?: boolean;
  isMetaLabel?: boolean;
  isTitle?: boolean;
  isSectionTitle?: boolean;
  isConfirmation?: boolean;
  isEmptyBordered?: boolean;
}

export interface Unified16PreviewRow {
  rowIndex: number;
  kind: 'header' | 'tableHeader' | 'tableData' | 'confirmation' | 'spacer';
  cells: Unified16PreviewRowCell[];
}

export interface Unified16BesshiPreviewModel {
  source: 'uploaded-template' | 'builtin-standard';
  colWidthsPct: number[];
  totalCols: number;
  rows: Unified16PreviewRow[];
  bilingualLabel: string;
}

export interface PatchInputData {
  person?: NyukanPersonData;
  batchPeople?: NyukanPersonData[];
  terminationDate?: string;
  supportEndDate?: string;
  occurrenceDate?: string;
  changeDate?: string;
  submissionDate?: string;
  reasonCode?: string;
  reasonCategory?: 'foreigner' | 'employer';
  reasonDetailNote?: string;
  transferSupportMeasures?: string;
  company?: Partial<NyukanCompanyMaster>;
  supportOrg?: Partial<RegisteredSupportOrgMaster>;
  workplaces?: WorkplaceLocationEntry[];
  bilingualLang?: NyukanBilingualLang;
}

interface InternalPatchResult {
  patches: ExcelCellPatch[];
  hideRows1BasedBySheet: Record<string, number[]>;
  besshiMetaBySheet: Record<
    string,
    {
      headerRow: number;
      tableEnd: number;
      hasSubheader: boolean;
      hasPhoneCol: boolean;
    }
  >;
}

/**
 * Label-based scanner: finds cells matching Nyukan labels regardless of exact row/col numbers
 * and maps values into adjacent boxes. Distinguishes ③ 届出機関 vs c 登録支援機関 sections.
 */
export function computeLabelBasedPatches(
  templateBuffer: ArrayBuffer,
  formType: NyukanTemplateType,
  data: PatchInputData
): ExcelCellPatch[] {
  return computeLabelBasedPatchesWithPlan(templateBuffer, formType, data).patches;
}

function computeLabelBasedPatchesWithPlan(
  templateBuffer: ArrayBuffer,
  formType: NyukanTemplateType,
  data: PatchInputData
): InternalPatchResult {
  const wb = XLSX.read(templateBuffer, { type: 'array', cellDates: false });
  const patches: ExcelCellPatch[] = [];
  const usedTargets = new Set<string>();
  const hideRows1BasedBySheet: Record<string, number[]> = {};
  const besshiMetaBySheet: InternalPatchResult['besshiMetaBySheet'] = {};

  const pushPatch = (sheetName: string, r: number, c: number, value: string, allowEmpty = false) => {
    if (!value && !allowEmpty) return;
    const key = `${sheetName}::${r}::${c}`;
    if (usedTargets.has(key)) return;
    usedTargets.add(key);
    patches.push({ sheetName, r, c, value, allowEmpty });
  };

  const patchDateTarget = (
    sheetName: string,
    ws: XLSX.WorkSheet,
    resolveAnchor: (r: number, c: number) => { r: number; c: number },
    labelR: number,
    labelC: number,
    maxRow: number,
    maxCol: number,
    rawYmd?: string
  ) => {
    const parts = toSeirekiParts(rawYmd);
    if (!parts) return;
    const labelAnchor = resolveAnchor(labelR, labelC);
    const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];

    // Scan columns to the right for explicit "年", "月", "日" label cells
    let cYear = -1;
    let cMonth = -1;
    let cDay = -1;
    for (let c = labelC + 1; c <= Math.min(maxCol, labelC + 34); c += 1) {
      const a = resolveAnchor(labelR, c);
      if (a.r === labelAnchor.r && a.c === labelAnchor.c) continue;
      if (a.r !== labelR || a.c !== c) continue;
      const txt = readCellText(ws, a.r, a.c);
      if (txt && KNOWN_LABEL_RX.test(txt)) break;
      if (/^年$/.test(txt) && cYear < 0) cYear = c;
      else if (/^月$/.test(txt) && cYear >= 0 && cMonth < 0) cMonth = c;
      else if (/^日$/.test(txt) && cMonth >= 0 && cDay < 0) {
        cDay = c;
        break;
      }
    }

    if (cYear > labelC && cMonth > cYear && cDay > cMonth) {
      // Find the input anchor immediately to the LEFT of a unit cell (official ISA layout: [box] 年 [box] 月 [box] 日)
      const findBoxLeftOfUnit = (unitCol: number, minLeftCol: number, fallbackOffset: number) => {
        const directLeftCol = unitCol - 1;
        if (directLeftCol >= minLeftCol) {
          const directAnchor = resolveAnchor(labelR, directLeftCol);
          const isMerged = merges.some(
            (m) => labelR >= m.s.r && labelR <= m.e.r && directLeftCol >= m.s.c && directLeftCol <= m.e.c
          );
          if (isMerged && directAnchor.c >= minLeftCol && !readCellText(ws, directAnchor.r, directAnchor.c)) {
            return directAnchor;
          }
          // Unmerged narrow columns (like bottom 作成年月日 R117: V..X before Y117="年")
          const targetC = Math.max(minLeftCol, unitCol - fallbackOffset);
          return { r: labelR, c: targetC };
        }
        return null;
      };

      const labelEndCol = (() => {
        const m = merges.find(
          (mg) => labelR >= mg.s.r && labelR <= mg.e.r && labelC >= mg.s.c && labelC <= mg.e.c
        );
        return m ? m.e.c : labelC;
      })();

      const yearBox = findBoxLeftOfUnit(cYear, labelEndCol + 1, 3);
      const monthBox = findBoxLeftOfUnit(cMonth, cYear + 1, 2);
      const dayBox = findBoxLeftOfUnit(cDay, cMonth + 1, 2);

      if (yearBox && monthBox && dayBox) {
        pushPatch(sheetName, yearBox.r, yearBox.c, parts.year);
        pushPatch(sheetName, monthBox.r, monthBox.c, parts.month);
        pushPatch(sheetName, dayBox.r, dayBox.c, parts.day);
        return;
      }
    }

    // Fallback for single-cell or custom templates (Western calendar ONLY, never 令和)
    const target = findValueTargetAnchor(ws, resolveAnchor, labelR, labelC, maxRow, maxCol);
    if (target) {
      pushPatch(sheetName, target.r, target.c, formatDateSeireki(rawYmd, 'spaced'));
    }
  };

  // Helper to locate 12-box Residence Card or 13-box Corporate Number horizontal grids
  const findCharGridBoxes = (
    ws: XLSX.WorkSheet,
    labelR: number,
    labelC: number,
    expectedCount: number
  ): Array<{ r: number; c: number }> => {
    const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
    const candidatesByRow = new Map<number, Array<{ r: number; c: number; tall: boolean }>>();

    for (const m of merges) {
      if (m.s.r >= labelR && m.s.r <= labelR + 2 && m.s.c > labelC && m.e.c - m.s.c <= 2) {
        const arr = candidatesByRow.get(m.s.r) || [];
        arr.push({ r: m.s.r, c: m.s.c, tall: m.e.r > m.s.r });
        candidatesByRow.set(m.s.r, arr);
      }
    }

    const validRows = Array.from(candidatesByRow.entries())
      .map(([rowIdx, boxes]) => ({
        rowIdx,
        boxes: boxes.sort((a, b) => a.c - b.c),
        hasTall: boxes.some((b) => b.tall),
      }))
      .filter((entry) => entry.boxes.length >= expectedCount)
      .sort((a, b) => Number(b.hasTall) - Number(a.hasTall) || a.rowIdx - b.rowIdx);

    if (validRows.length > 0) {
      return validRows[0].boxes.slice(0, expectedCount).map((b) => ({ r: b.r, c: b.c }));
    }
    return [];
  };

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) continue;
    const range = XLSX.utils.decode_range(ws['!ref']);
    const resolveAnchor = buildMergeResolver(ws);

    // Explicit table fill for official 参考様式第3-1号（別紙）(001340520)
    if (formType === '3-1-besshi' && data.batchPeople && data.batchPeople.length > 0) {
      const comp = data.company;
      if (comp?.corporateNumber) pushPatch(sheetName, 3, 2, String(comp.corporateNumber).replace(/\D/g, ''));
      if (comp?.companyName) pushPatch(sheetName, 4, 2, comp.companyName);
      if (comp?.address || comp?.postalCode) {
        const { postal, address } = cleanOrgAddressWithoutDuplicates(
          comp.address,
          comp.companyName,
          comp.postalCode
        );
        pushPatch(sheetName, 5, 2, postal ? `〒${postal} ${address}` : address);
      }

      const termParts = toSeirekiParts(data.terminationDate);
      const isEmployer = data.reasonCategory === 'employer';
      const firstCellA12 = readCellText(ws, 11, 0);
      if (firstCellA12 === '1') {
        data.batchPeople.slice(0, 21).forEach((p, idx) => {
          const rIdx = 11 + idx;
          pushPatch(sheetName, rIdx, 1, '特定技能雇用契約の終了');
          if (termParts) {
            pushPatch(sheetName, rIdx, 2, termParts.year);
            pushPatch(sheetName, rIdx, 4, termParts.month);
            pushPatch(sheetName, rIdx, 6, termParts.day);
          }
          pushPatch(
            sheetName,
            rIdx,
            11,
            isEmployer ? '特定技能所属機関の都合' : '特定技能外国人の都合'
          );
          pushPatch(sheetName, rIdx, 12, data.reasonCode || '10.自己都合退職');
          pushPatch(sheetName, rIdx, 15, p.fullName);
          pushPatch(sheetName, rIdx, 16, /女/.test(p.gender) ? '女' : '男');
          pushPatch(sheetName, rIdx, 17, p.nationality);
          const bp = toSeirekiParts(p.birthDate);
          if (bp) {
            pushPatch(sheetName, rIdx, 18, bp.year);
            pushPatch(sheetName, rIdx, 20, bp.month);
            pushPatch(sheetName, rIdx, 22, bp.day);
          }
          const safeCard = sanitizeResidenceCardNumber(p.residenceCardNumber);
          if (safeCard) pushPatch(sheetName, rIdx, 24, safeCard);
          if (p.industry) pushPatch(sheetName, rIdx, 27, p.industry);
          if (p.jobCategory) pushPatch(sheetName, rIdx, 30, p.jobCategory);
        });
        continue;
      }
    }

    // Detect 1-6別紙 table bounds upfront so generic row loop does not overwrite table headers/data
    let besshiTableStart = -1;
    let besshiTableEnd = -1;
    let besshiHeaderRow = -1;
    let besshiHasSubheader = false;
    let besshiNoCol = -1;
    let besshiStoreJaCol = -1;
    let besshiStoreTrCol = -1;
    let besshiAddrJaCol = -1;
    let besshiAddrTrCol = -1;
    let besshiPhoneCol = -1;

    if (formType === '1-6-besshi') {
      for (let r = range.s.r; r <= range.e.r; r += 1) {
        let sawStore = false;
        let sawAddr = false;
        for (let c = range.s.c; c <= range.e.c; c += 1) {
          const anchor = resolveAnchor(r, c);
          const txt = readCellText(ws, anchor.r, anchor.c);
          if (/事業所の名称|営業所の名称|店舗名|就業の場所/.test(txt)) sawStore = true;
          if (/所在地|住所/.test(txt) && !/本店/.test(txt)) sawAddr = true;
        }
        if (sawStore && sawAddr) {
          besshiHeaderRow = r;
          break;
        }
      }

      if (besshiHeaderRow >= 0) {
        besshiTableStart = besshiHeaderRow;
        // Check if headerRow + 1 is a subheader row (日本語 / 母国語対訳)
        if (besshiHeaderRow + 1 <= range.e.r) {
          const subTexts: string[] = [];
          for (let c = range.s.c; c <= range.e.c; c += 1) {
            const t = readCellText(ws, besshiHeaderRow + 1, c);
            if (t) subTexts.push(t);
          }
          if (subTexts.some((t) => /^(?:日本語|母国語対訳|母国語|対訳|翻訳)$/.test(t))) {
            besshiHasSubheader = true;
          }
        }

        for (let c = range.s.c; c <= range.e.c; c += 1) {
          const anchor = resolveAnchor(besshiHeaderRow, c);
          const hTxt = readCellText(ws, anchor.r, anchor.c);
          const subTxt = besshiHasSubheader ? readCellText(ws, besshiHeaderRow + 1, c) : '';
          const combinedTxt = `${hTxt} ${subTxt}`.trim();
          if (!combinedTxt) continue;

          if (/連絡先|電話番号|TEL/i.test(combinedTxt)) {
            if (besshiPhoneCol < 0) besshiPhoneCol = c;
            continue;
          }

          if (/^(?:No\.?|番号|#)$/i.test(hTxt) && besshiNoCol < 0) {
            besshiNoCol = c;
          } else if (/事業所の名称|営業所の名称|店舗名|就業の場所/.test(hTxt)) {
            if (/母国語|対訳|翻訳/.test(combinedTxt)) {
              if (besshiStoreTrCol < 0) besshiStoreTrCol = c;
            } else if (besshiStoreJaCol < 0) {
              besshiStoreJaCol = c;
            }
          } else if (/所在地|住所/.test(hTxt) && !/本店/.test(hTxt)) {
            if (/母国語|対訳|翻訳/.test(combinedTxt)) {
              if (besshiAddrTrCol < 0) besshiAddrTrCol = c;
            } else if (besshiAddrJaCol < 0) {
              besshiAddrJaCol = c;
            }
          }
        }

        const dataStart = besshiHasSubheader ? besshiHeaderRow + 2 : besshiHeaderRow + 1;
        besshiTableEnd = range.e.r;
        for (let r = dataStart; r <= range.e.r; r += 1) {
          const rowVals: string[] = [];
          for (let c = range.s.c; c <= range.e.c; c += 1) {
            const t = readCellText(ws, r, c);
            if (t) rowVals.push(t);
          }
          const joined = rowVals.join(' ');
          if (/上記.*確認|本人署名|特定技能外国人.*署名|確認年月日|作成年月日|記載要領/.test(joined)) {
            besshiTableEnd = r - 1;
            break;
          }
        }

        besshiMetaBySheet[sheetName] = {
          headerRow: besshiHeaderRow,
          tableEnd: besshiTableEnd,
          hasSubheader: besshiHasSubheader,
          hasPhoneCol: besshiPhoneCol >= 0,
        };
      }
    }

    let section: 'person' | 'support' | 'company' = 'person';
    let form34Branch: 'none' | 'employer' | 'foreigner' | 'status' | 'will' | 'action' = 'none';

    for (let r = range.s.r; r <= range.e.r; r += 1) {
      if (formType === '1-6-besshi' && besshiTableStart >= 0 && r >= besshiTableStart && r <= besshiTableEnd) {
        continue;
      }
      const rowTexts: string[] = [];
      for (let c = range.s.c; c <= range.e.c; c += 1) {
        const txt = readCellText(ws, r, c);
        if (txt) rowTexts.push(txt);
      }
      const rowJoined = rowTexts.join(' ');
      if ((/記載要領/.test(rowJoined) || /（注）本書中/.test(rowJoined)) && r > 50) {
        // Stop before footnotes & instructions section on page 2 (記載要領)
        break;
      }
      if (/登録支援機関|c\s*委託契約|（c）|ｃ\s*委託契約/.test(rowJoined)) {
        section = 'support';
      } else if (/[③⑤]\s*届出機関|^届出機関$|届出機関の氏名|特定技能所属機関の欄|受入機関/.test(rowJoined)) {
        section = 'company';
      }

      if (formType === '3-4') {
        if (/^Ａ\s*特定技能所属機関の都合/.test(rowJoined)) form34Branch = 'employer';
        else if (/^Ｂ\s*特定技能外国人の都合/.test(rowJoined)) form34Branch = 'foreigner';
        else if (/^③\s*特定技能外国人の現状/.test(rowJoined)) form34Branch = 'status';
        else if (/^Ａ\s*活動継続の意思/.test(rowJoined)) form34Branch = 'will';
        else if (/^Ｂ\s*措置内容/.test(rowJoined)) form34Branch = 'action';
      }

      // Bottom creation/submission date row: "年  月  日" on R117 (3-1-2), R67 (3-1-1), R120 (3-4)
      // Leave BLANK by default unless data.submissionDate is explicitly provided (skip 確認年月日 on 1-6-besshi)
      const explicitSubDate = formType === '1-6-besshi' ? '' : String(data.submissionDate || '').trim();
      if (explicitSubDate) {
        if (/^年$/.test(readCellText(ws, r, 24)) && /^月$/.test(readCellText(ws, r, 28)) && /^日$/.test(readCellText(ws, r, 32))) {
          const subParts = toSeirekiParts(explicitSubDate);
          if (subParts) {
            pushPatch(sheetName, r, 21, subParts.year);
            pushPatch(sheetName, r, 26, subParts.month);
            pushPatch(sheetName, r, 30, subParts.day);
          }
        } else if (r > 15 && /\b年\b/.test(rowJoined) && /\b月\b/.test(rowJoined) && /\b日\b/.test(rowJoined)) {
          let yrUnitC = -1;
          let moUnitC = -1;
          let dyUnitC = -1;
          for (let cc = range.s.c; cc <= range.e.c; cc += 1) {
            const uTxt = readCellText(ws, r, cc);
            if (/^年$/.test(uTxt) && yrUnitC < 0) yrUnitC = cc;
            else if (/^月$/.test(uTxt) && yrUnitC >= 0 && moUnitC < 0) moUnitC = cc;
            else if (/^日$/.test(uTxt) && moUnitC >= 0 && dyUnitC < 0) {
              dyUnitC = cc;
              break;
            }
          }
          const subParts = toSeirekiParts(explicitSubDate);
          if (subParts && yrUnitC > 0 && moUnitC > yrUnitC && dyUnitC > moUnitC) {
            const yTarget = resolveAnchor(r, yrUnitC - 1);
            const mTarget = resolveAnchor(r, moUnitC - 1);
            const dTarget = resolveAnchor(r, dyUnitC - 1);
            if (!readCellText(ws, yTarget.r, yTarget.c)) pushPatch(sheetName, yTarget.r, yTarget.c, subParts.year);
            if (!readCellText(ws, mTarget.r, mTarget.c)) pushPatch(sheetName, mTarget.r, mTarget.c, subParts.month);
            if (!readCellText(ws, dTarget.r, dTarget.c)) pushPatch(sheetName, dTarget.r, dTarget.c, subParts.day);
          }
        }
      }

      for (let c = range.s.c; c <= range.e.c; c += 1) {
        const anchor = resolveAnchor(r, c);
        if (anchor.r !== r || anchor.c !== c) continue;
        const rawCellText = readCellText(ws, r, c);
        if (!rawCellText) continue;
        const cellText = stripLeadingItemNumber(rawCellText);

        // On 1-6別紙, explicitly remove 確認年月日 and enrich 特定技能外国人署名 with native label
        if (formType === '1-6-besshi') {
          if (/確認年月日/.test(rawCellText)) {
            pushPatch(sheetName, r, c, '', true);
            for (let cc = c + 1; cc <= Math.min(range.e.c, c + 8); cc += 1) {
              const adjAnchor = resolveAnchor(r, cc);
              const adjText = readCellText(ws, adjAnchor.r, adjAnchor.c);
              if (/^[年月の日\s　]+$/.test(adjText)) {
                pushPatch(sheetName, adjAnchor.r, adjAnchor.c, '', true);
              }
            }
            continue;
          }
          if (/特定技能外国人署名/.test(rawCellText) && data.bilingualLang) {
            const sigTr = getSignatureBilingualLabel(data.bilingualLang);
            if (!rawCellText.includes(sigTr)) {
              pushPatch(sheetName, r, c, `特定技能外国人署名：\n${sigTr}`);
            }
            continue;
          }
        }

        // Top/bottom submission/confirmation date (届出日 / 作成年月日) — leave BLANK unless explicitly provided
        if (/^(?:届出日|届出年月日|作成日|作成年月日|提出日|確認日|確認年月日)/.test(cellText)) {
          if (explicitSubDate) {
            patchDateTarget(
              sheetName,
              ws,
              resolveAnchor,
              r,
              c,
              range.e.r,
              range.e.c,
              explicitSubDate
            );
          }
          continue;
        }

        // Checkboxes (☐ / □ -> ☑), supporting both inline text AND adjacent column labels (e.g. B33="□", C33="特定技能雇用契約の終了")
        if (/[☐□]/.test(rawCellText)) {
          const inlineLabel = rawCellText.replace(/[☐□]/g, '').trim();
          const adjacentLabel = inlineLabel || readCellText(ws, r, c + 1);
          let shouldCheck = false;
          let customLabelReplacement: string | null = null;

          if (formType === '3-1-2') {
            if (/^特定技能雇用契約の終了$|Ａ\s*契約の終了|A\s*契約の終了|[１12２3３]?[\s.．、]*特定技能雇用契約の終了/.test(adjacentLabel)) {
              shouldCheck = true;
            }
            const rc = data.reasonCode || '10.自己都合退職';
            const rcNum = rc.match(/^(\d{2})/)?.[1];
            const rcKeyword = rc.replace(/^\d+\.?/, '').replace(/（.*）$/, '').trim();
            const isPeriodExpiry = rcNum === '01';

            if (isPeriodExpiry && /^01\.雇用契約の期間満了/.test(adjacentLabel)) {
              shouldCheck = true;
            } else if (!isPeriodExpiry) {
              if (
                data.reasonCategory !== 'employer' &&
                /外国人の都合による終了|外国人本人の都合/.test(adjacentLabel)
              ) {
                shouldCheck = true;
              }
              if (
                data.reasonCategory === 'employer' &&
                /特定技能所属機関の都合による終了|受入機関.*都合/.test(adjacentLabel)
              ) {
                shouldCheck = true;
              }
              if (
                (rcNum && new RegExp(`^${rcNum}[\\.．\\s]`).test(adjacentLabel)) ||
                (rcKeyword && adjacentLabel.includes(rcKeyword))
              ) {
                shouldCheck = true;
              }
            }
          } else if (formType === '3-1-1') {
            if (/II\s*[\.．]?\s*就業の場所|Ⅱ\s*[\.．]?\s*就業の場所|^就業の場所$/.test(adjacentLabel)) {
              shouldCheck = true;
            }
          } else if (formType === '3-4') {
            const rc = data.reasonCode || '10.自己都合退職';
            const rcNum = rc.match(/^(\d{2})/)?.[1];
            const isEmployer = data.reasonCategory === 'employer';

            if (r < 42) {
              if (isEmployer && /特定技能所属機関の都合/.test(adjacentLabel)) shouldCheck = true;
              if (!isEmployer && /特定技能外国人の都合/.test(adjacentLabel)) shouldCheck = true;
            } else if (form34Branch === 'employer' && isEmployer) {
              if (rcNum === '02' && /経営上の都合/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum === '03' && /基準不適合/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum === '04' && /死亡/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum !== '02' && rcNum !== '03' && rcNum !== '04' && /^その他/.test(adjacentLabel)) {
                shouldCheck = true;
                if (data.reasonDetailNote) {
                  customLabelReplacement = `その他（${data.reasonDetailNote.slice(0, 24)}）`;
                }
              }
            } else if (form34Branch === 'foreigner' && !isEmployer) {
              if (rcNum === '06' && /^死亡$/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum === '07' && /病気・怪我/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum === '08' && /行方不明/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum === '09' && /重責解雇/.test(adjacentLabel)) shouldCheck = true;
              else if (!['06', '07', '08', '09'].includes(rcNum || '') && /^その他/.test(adjacentLabel)) {
                shouldCheck = true;
                customLabelReplacement = 'その他（自己都合退職（本人からの申出による退職））';
              }
            } else if (form34Branch === 'status') {
              if (rcNum === '08' && /連絡不可能/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum !== '08' && /連絡可能/.test(adjacentLabel)) shouldCheck = true;
            } else if (form34Branch === 'will') {
              if (rcNum === '08' && /確認不可能/.test(adjacentLabel)) shouldCheck = true;
              else if (rcNum !== '08' && /活動継続の意思なし（転職希望）/.test(adjacentLabel)) shouldCheck = true;
            } else if (form34Branch === 'action') {
              if (rcNum === '08' && /雇用契約解除予定/.test(adjacentLabel)) shouldCheck = true;
              else if (
                rcNum !== '08' &&
                (/転職支援実施予定/.test(adjacentLabel) || /雇用契約解除予定/.test(adjacentLabel))
              ) {
                shouldCheck = true;
              }
            }
          }

          if (shouldCheck) {
            pushPatch(sheetName, r, c, rawCellText.replace(/[☐□]/g, '☑'));
            if (customLabelReplacement && !inlineLabel) {
              pushPatch(sheetName, r, c + 1, customLabelReplacement);
            }
            continue;
          }
        }

        const target = findValueTargetAnchor(ws, resolveAnchor, r, c, range.e.r, range.e.c);
        if (!target) continue;

        const person = data.person;
        const comp = data.company;
        const sup = data.supportOrg;
        const safeCardNo = sanitizeResidenceCardNumber(
          stripPlaceholderExampleValue(person?.residenceCardNumber)
        );

        if (person && section === 'person') {
          const cleanName = stripPlaceholderExampleValue(person.fullName);
          const cleanNat = stripPlaceholderExampleValue(person.nationality);
          const cleanAddr = stripPlaceholderExampleValue(person.address);
          const cleanStatus = stripPlaceholderExampleValue(person.visaStatus);
          const cleanPeriod = stripPlaceholderExampleValue(person.visaPeriod);
          const cleanIndustry = stripPlaceholderExampleValue(person.industry);
          const cleanJobCat = stripPlaceholderExampleValue(person.jobCategory);

          if (/氏名\s*[（(]ローマ字[）)]|^氏\s*名$|特定技能外国人氏名/.test(cellText)) {
            if (cleanName) pushPatch(sheetName, target.r, target.c, cleanName);
          } else if (/^性\s*別$/.test(cellText)) {
            const gLabel = /女/.test(person.gender) ? '女' : /男/.test(person.gender) ? '男' : person.gender;
            const curVal = readCellText(ws, target.r, target.c);
            if (curVal.includes('男') && curVal.includes('女')) {
              const marked = /女/.test(gLabel)
                ? curVal.replace(/[☐□☑]?\s*女/, '☑ 女')
                : curVal.replace(/[☐□☑]?\s*男/, '☑ 男');
              pushPatch(sheetName, target.r, target.c, marked);
            } else if (gLabel) {
              pushPatch(sheetName, target.r, target.c, gLabel);
            }
          } else if (/生年月日/.test(cellText)) {
            if (person.birthDate) {
              patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, person.birthDate);
            }
          } else if (/国籍・地域|^国\s*籍$/.test(cellText)) {
            if (cleanNat) pushPatch(sheetName, target.r, target.c, cleanNat);
          } else if (/住居地|居住地|^現住所$/.test(cellText)) {
            if (cleanAddr) {
              pushPatch(sheetName, target.r, target.c, cleanAddr);
            }
          } else if (/在留カード番号/.test(cellText)) {
            if (safeCardNo) {
              const boxes = findCharGridBoxes(ws, r, c, 12);
              if (boxes.length === 12) {
                boxes.forEach((box, idx) => pushPatch(sheetName, box.r, box.c, safeCardNo[idx]));
              } else {
                pushPatch(sheetName, target.r, target.c, safeCardNo);
              }
            }
          } else if (/^在留資格(?:[（(][^）)]*[）)])?$/.test(cellText)) {
            // (7) 在留資格: ONLY residence status (never append industry name)
            const pureStatus = cleanStatus.replace(/\s*[（(].*$/, '').trim() || '特定技能1号';
            pushPatch(sheetName, target.r, target.c, pureStatus);
          } else if (/^在留期間(?:[（(][^）)]*[）)])?$/.test(cellText)) {
            // (8) 在留期間: ONLY residence period (e.g. 1年/3年) or expiry date, NEVER jobCategory
            let rowHasYmd = false;
            let seenY = false;
            let seenM = false;
            for (let cc = c + 1; cc <= Math.min(range.e.c, c + 34); cc += 1) {
              const txt = readCellText(ws, r, cc);
              if (txt && KNOWN_LABEL_RX.test(txt)) break;
              if (/^年$/.test(txt)) seenY = true;
              else if (/^月$/.test(txt) && seenY) seenM = true;
              else if (/^日$/.test(txt) && seenM) {
                rowHasYmd = true;
                break;
              }
            }
            if (rowHasYmd) {
              if (person.visaExpiry) {
                patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, person.visaExpiry);
              }
            } else if (cleanPeriod) {
              pushPatch(sheetName, target.r, target.c, cleanPeriod);
            }
          } else if (/在留期限|在留期間の満了日/.test(cellText) && person.visaExpiry) {
            patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, person.visaExpiry);
          } else if (/^特定産業分野(?:[（(][^）)]*[）)])?$/.test(cellText)) {
            if (cleanIndustry) pushPatch(sheetName, target.r, target.c, cleanIndustry);
          } else if (/^業務区分(?:[（(][^）)]*[）)])?$/.test(cellText)) {
            if (cleanJobCat) pushPatch(sheetName, target.r, target.c, cleanJobCat);
          }
        }

        if (/支援委託契約.*終了|委託契約終了年月日/.test(cellText) && (data.supportEndDate || data.terminationDate)) {
          patchDateTarget(
            sheetName,
            ws,
            resolveAnchor,
            r,
            c,
            range.e.r,
            range.e.c,
            data.supportEndDate || data.terminationDate
          );
        } else if (/雇用契約終了年月日|契約終了年月日/.test(cellText) && data.terminationDate) {
          patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, data.terminationDate);
        } else if (/受入れ困難事由発生年月日|事由発生日/.test(cellText) && (data.occurrenceDate || data.terminationDate)) {
          const isTargetBranch =
            formType !== '3-4' ||
            (data.reasonCategory === 'employer' && form34Branch === 'employer') ||
            (data.reasonCategory !== 'employer' && form34Branch === 'foreigner');
          if (isTargetBranch) {
            patchDateTarget(
              sheetName,
              ws,
              resolveAnchor,
              r,
              c,
              range.e.r,
              range.e.c,
              data.occurrenceDate || data.terminationDate
            );
          }
        } else if (/事案の概要|受入れが困難となった理由|困難となった理由|具体的理由/.test(cellText)) {
          const isTargetBranch =
            formType !== '3-4' ||
            (data.reasonCategory === 'employer' && form34Branch === 'employer') ||
            (data.reasonCategory !== 'employer' && form34Branch === 'foreigner');
          if (isTargetBranch) {
            const summary20 = (data.reasonDetailNote || '自己都合退職の申出による受入れ困難')
              .replace(/\s+/g, '')
              .slice(0, 20);
            pushPatch(sheetName, target.r, target.c, summary20);
          }
        } else if (/転職支援|講じた措置|支援措置/.test(cellText) && data.transferSupportMeasures) {
          pushPatch(sheetName, target.r, target.c, data.transferSupportMeasures);
        } else if (/^変更年月日$/.test(cellText) && data.changeDate) {
          patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, data.changeDate);
        }

        // Section-aware company & support org fields
        if (section === 'support' && sup) {
          if (/登録番号/.test(cellText) && sup.registrationNumber) {
            pushPatch(sheetName, target.r, target.c, sup.registrationNumber);
          } else if (/法人番号/.test(cellText) && sup.corporateNumber) {
            const corpDigits = String(sup.corporateNumber).replace(/\D/g, '').slice(0, 13);
            const boxes = findCharGridBoxes(ws, r, c, 13);
            if (boxes.length === 13) {
              boxes.forEach((box, idx) => {
                if (corpDigits[idx]) pushPatch(sheetName, box.r, box.c, corpDigits[idx]);
              });
            } else if (corpDigits) {
              pushPatch(sheetName, target.r, target.c, corpDigits);
            }
          } else if (/機関の氏名又は名称|機関の名称/.test(cellText) && sup.organizationName) {
            pushPatch(sheetName, target.r, target.c, sup.organizationName);
          } else if (/郵便番号/.test(cellText) && sup.postalCode) {
            pushPatch(sheetName, target.r, target.c, sanitizePostalCode(sup.postalCode) || sup.postalCode);
          } else if (/機関の住所|所在地|^住所/.test(cellText) && (sup.address || sup.postalCode)) {
            const existingAddrTxt = readCellText(ws, target.r, target.c);
            const { postal, address } = cleanOrgAddressWithoutDuplicates(
              sup.address,
              sup.organizationName,
              sup.postalCode
            );
            const formatted = existingAddrTxt.includes('〒')
              ? `${postal ? `〒${postal}` : '〒　　　-'}\n${address}`
              : address;
            if (formatted.trim()) pushPatch(sheetName, target.r, target.c, formatted);
          } else if (/^(?:※\s*)?(?:電話番号|連絡先)$/.test(cellText) && sup.phone) {
            pushPatch(sheetName, target.r, target.c, sup.phone);
          }
        } else if (comp && (section === 'company' || section === 'person')) {
          if (/法人番号/.test(cellText) && comp.corporateNumber) {
            const corpDigits = String(comp.corporateNumber).replace(/\D/g, '').slice(0, 13);
            const boxes = findCharGridBoxes(ws, r, c, 13);
            if (boxes.length === 13) {
              boxes.forEach((box, idx) => {
                if (corpDigits[idx]) pushPatch(sheetName, box.r, box.c, corpDigits[idx]);
              });
            } else if (corpDigits) {
              pushPatch(sheetName, target.r, target.c, corpDigits);
            }
          } else if (/機関の氏名又は名称|届出機関名|受入機関(?:（企業名）)?|^企業名$/.test(cellText) && comp.companyName) {
            pushPatch(sheetName, target.r, target.c, comp.companyName);
          } else if (/郵便番号/.test(cellText) && comp.postalCode) {
            pushPatch(sheetName, target.r, target.c, sanitizePostalCode(comp.postalCode) || comp.postalCode);
          } else if (/機関の住所|住所（本店）|^住所/.test(cellText) && (comp.address || comp.postalCode)) {
            const existingAddrTxt = readCellText(ws, target.r, target.c);
            const { postal, address } = cleanOrgAddressWithoutDuplicates(
              comp.address,
              comp.companyName,
              comp.postalCode
            );
            const formatted = existingAddrTxt.includes('〒')
              ? `${postal ? `〒${postal}` : '〒　　　-'}\n${address}`
              : address;
            if (formatted.trim()) pushPatch(sheetName, target.r, target.c, formatted);
          } else if (/^担当者$/.test(cellText) && comp.contactPerson) {
            pushPatch(sheetName, target.r, target.c, comp.contactPerson);
          } else if (/^(?:※\s*)?(?:電話番号|連絡先)$/.test(cellText) && comp.phone) {
            pushPatch(sheetName, target.r, target.c, comp.phone);
          }
        }
      }
    }

    // Fallback Table fill: 3-1号別紙 (for custom uploaded templates with generic column names)
    if (formType === '3-1-besshi' && data.batchPeople && data.batchPeople.length > 0) {
      let headerRow = -1;
      let nameCol = -1;
      let genderCol = -1;
      let birthCol = -1;
      let natCol = -1;
      let cardCol = -1;
      let indCol = -1;
      let termCol = -1;
      let supCol = -1;
      let reasonCol = -1;

      for (let r = range.s.r; r <= range.e.r; r += 1) {
        let foundName = -1;
        let foundNat = -1;
        for (let c = range.s.c; c <= range.e.c; c += 1) {
          const txt = readCellText(ws, r, c);
          if (/氏名/.test(txt)) foundName = c;
          if (/国籍/.test(txt)) foundNat = c;
          if (/性別/.test(txt)) genderCol = c;
          if (/生年月日/.test(txt)) birthCol = c;
          if (/在留カード/.test(txt)) cardCol = c;
          if (/特定産業分野|業務区分/.test(txt)) indCol = c;
          if (/雇用契約終了|契約終了年月日|退職日/.test(txt)) termCol = c;
          if (/支援委託.*終了|委託契約終了/.test(txt)) supCol = c;
          if (/終了事由|事由区分/.test(txt)) reasonCol = c;
        }
        if (foundName >= 0 && foundNat >= 0) {
          headerRow = r;
          nameCol = foundName;
          natCol = foundNat;
          break;
        }
      }

      if (headerRow >= 0) {
        data.batchPeople.forEach((p, idx) => {
          const rowIdx = headerRow + 1 + idx;
          if (rowIdx > range.e.r) return;
          const indTermDate = String(p.resignationDate || '').trim();
          const indSupDate = String(p.supportEndDate || '').trim() || indTermDate;
          if (nameCol >= 0) pushPatch(sheetName, rowIdx, nameCol, p.fullName);
          if (genderCol >= 0) pushPatch(sheetName, rowIdx, genderCol, p.gender);
          if (birthCol >= 0) pushPatch(sheetName, rowIdx, birthCol, formatJpDateFields(p.birthDate));
          if (natCol >= 0) pushPatch(sheetName, rowIdx, natCol, p.nationality);
          if (cardCol >= 0) {
            const safeC = sanitizeResidenceCardNumber(p.residenceCardNumber);
            if (safeC) pushPatch(sheetName, rowIdx, cardCol, safeC);
          }
          if (indCol >= 0) pushPatch(sheetName, rowIdx, indCol, p.industry);
          if (termCol >= 0) pushPatch(sheetName, rowIdx, termCol, formatJpDateFields(indTermDate));
          if (supCol >= 0) pushPatch(sheetName, rowIdx, supCol, formatJpDateFields(indSupDate));
          if (reasonCol >= 0) {
            pushPatch(sheetName, rowIdx, reasonCol, p.reasonCode || data.reasonCode || '');
          }
        });
      }
    }

    // Table fill: 1-6号別紙 (Ⅱ. 就業の場所の一覧) — preserves custom 1－6別紙.xlsx layout & confirmation block
    if (formType === '1-6-besshi' && besshiHeaderRow >= 0) {
      const dataStart = besshiHasSubheader ? besshiHeaderRow + 2 : besshiHeaderRow + 1;
      const availableRows: number[] = [];
      const seenAnchors = new Set<number>();

      for (let r = dataStart; r <= besshiTableEnd; r += 1) {
        const refCol = besshiStoreJaCol >= 0 ? besshiStoreJaCol : besshiAddrJaCol;
        if (refCol < 0) break;
        const anchor = resolveAnchor(r, refCol);
        if (seenAnchors.has(anchor.r)) continue;
        // Handle 2-row-per-item stacked layout where row r has No. and r+1 is the blank translation row under it
        if (
          besshiNoCol >= 0 &&
          besshiStoreTrCol < 0 &&
          availableRows.length > 0 &&
          !readCellText(ws, r, besshiNoCol) &&
          r + 1 <= besshiTableEnd &&
          /^\d+$/.test(readCellText(ws, r + 1, besshiNoCol))
        ) {
          continue;
        }
        seenAnchors.add(anchor.r);
        availableRows.push(anchor.r);
      }

      const wpList = data.workplaces || [];
      wpList.forEach((wp, idx) => {
        if (idx >= availableRows.length) return;
        const rowIdx = availableRows[idx];
        const cleanStoreJa = stripForeignAnnotationsFromJaText(wp.storeNameJa);
        const cleanAddrJa = stripForeignAnnotationsFromJaText(wp.addressJa);
        const storeTr = String(wp.storeNameTranslated || '').trim();
        const addrTr = String(wp.addressTranslated || '').trim();
        const cleanPhone = String(wp.phone || '').trim();

        if (besshiNoCol >= 0) {
          const noAnchor = resolveAnchor(rowIdx, besshiNoCol);
          if (!readCellText(ws, noAnchor.r, noAnchor.c)) {
            pushPatch(sheetName, noAnchor.r, noAnchor.c, String(idx + 1));
          }
        }

        if (besshiStoreJaCol >= 0 && besshiStoreTrCol >= 0) {
          const sJaAnchor = resolveAnchor(rowIdx, besshiStoreJaCol);
          const sTrAnchor = resolveAnchor(rowIdx, besshiStoreTrCol);
          if (cleanStoreJa) pushPatch(sheetName, sJaAnchor.r, sJaAnchor.c, cleanStoreJa);
          if (storeTr) pushPatch(sheetName, sTrAnchor.r, sTrAnchor.c, storeTr);
        } else if (besshiStoreJaCol >= 0) {
          const sAnchor = resolveAnchor(rowIdx, besshiStoreJaCol);
          const combinedStore = storeTr ? `${cleanStoreJa}\n(${storeTr})` : cleanStoreJa;
          if (combinedStore) pushPatch(sheetName, sAnchor.r, sAnchor.c, combinedStore);
        }

        if (besshiAddrJaCol >= 0 && besshiAddrTrCol >= 0) {
          const aJaAnchor = resolveAnchor(rowIdx, besshiAddrJaCol);
          const aTrAnchor = resolveAnchor(rowIdx, besshiAddrTrCol);
          if (cleanAddrJa) pushPatch(sheetName, aJaAnchor.r, aJaAnchor.c, cleanAddrJa);
          if (addrTr) pushPatch(sheetName, aTrAnchor.r, aTrAnchor.c, addrTr);
        } else if (besshiAddrJaCol >= 0) {
          const aAnchor = resolveAnchor(rowIdx, besshiAddrJaCol);
          const combinedAddr = addrTr ? `${cleanAddrJa}\n(${addrTr})` : cleanAddrJa;
          if (combinedAddr) pushPatch(sheetName, aAnchor.r, aAnchor.c, combinedAddr);
        }

        if (besshiPhoneCol >= 0 && cleanPhone) {
          const pAnchor = resolveAnchor(rowIdx, besshiPhoneCol);
          pushPatch(sheetName, pAnchor.r, pAnchor.c, cleanPhone);
        }
      });

      // Hide excess empty trailing template rows below actual workplaces so confirmation block sits right beneath
      const keepSlots = Math.max(1, wpList.length);
      if (availableRows.length > keepSlots) {
        const firstHiddenRow0 = availableRows[keepSlots];
        const rowsToHide: number[] = [];
        for (let rHide = firstHiddenRow0; rHide <= besshiTableEnd; rHide += 1) {
          rowsToHide.push(rHide + 1); // 1-based for OOXML <row r="N">
        }
        if (rowsToHide.length > 0) {
          hideRows1BasedBySheet[sheetName] = rowsToHide;
        }
      }
    }
  }

  return { patches, hideRows1BasedBySheet, besshiMetaBySheet };
}

function extractStyleIndexFromCellTag(xml: string, cellRef: string): string {
  const existingCellRx = new RegExp(
    `<c\\b([^>]*?\\br="${cellRef}"(?:[^>/]|/(?!>))*)(?:/>|>(?:(?!</c>)[\\s\\S])*</c>)`
  );
  const m = xml.match(existingCellRx);
  if (!m) return '0';
  const sMatch = (m[1] || '').match(/\bs="([^"]*)"/);
  return sMatch ? sMatch[1] : '0';
}

function createCenteredShrinkToFitStyleXml(
  stylesXml: string,
  sourceStyleIndices: Iterable<string>
): { updatedStylesXml: string; styleMap: Map<string, string> } {
  const styleMap = new Map<string, string>();
  const uniqueSources = Array.from(new Set(sourceStyleIndices)).filter((s) => /^\d+$/.test(s));
  if (uniqueSources.length === 0) {
    return { updatedStylesXml: stylesXml, styleMap };
  }

  const cellXfsRx = /(<cellXfs\b[^>]*\bcount="(\d+)"[^>]*>)([\s\S]*?)(<\/cellXfs>)/;
  const cellXfsMatch = stylesXml.match(cellXfsRx);
  if (!cellXfsMatch) {
    return { updatedStylesXml: stylesXml, styleMap };
  }

  const openTag = cellXfsMatch[1];
  const origCount = Number.parseInt(cellXfsMatch[2], 10);
  const inner = cellXfsMatch[3];
  const closeTag = cellXfsMatch[4];

  const xfItems: string[] = [];
  const xfRx = /<xf\b(?:[^>/]|\/(?!>))*(?:\/>|>[\s\S]*?<\/xf>)/g;
  let xm: RegExpExecArray | null;
  while ((xm = xfRx.exec(inner)) !== null) {
    xfItems.push(xm[0]);
  }
  if (xfItems.length === 0) {
    return { updatedStylesXml: stylesXml, styleMap };
  }

  const appendedXfs: string[] = [];
  let nextIdx = Number.isFinite(origCount) ? Math.max(origCount, xfItems.length) : xfItems.length;

  for (const srcIdxStr of uniqueSources) {
    const srcIdx = Number.parseInt(srcIdxStr, 10);
    const baseXf = xfItems[srcIdx] || xfItems[0];
    if (!baseXf) continue;

    let clonedXf = baseXf;
    if (clonedXf.endsWith('/>')) {
      const attrs = clonedXf.slice(3, -2);
      const cleanAttrs = attrs.replace(/\s*\bapplyAlignment="[^"]*"/g, '');
      clonedXf = `<xf${cleanAttrs} applyAlignment="1"><alignment horizontal="center" vertical="center" shrinkToFit="1"/></xf>`;
    } else {
      const openEnd = clonedXf.indexOf('>');
      const openAttrs = clonedXf.slice(3, openEnd).replace(/\s*\bapplyAlignment="[^"]*"/g, '');
      let xfBody = clonedXf.slice(openEnd + 1, -'</xf>'.length);
      if (/<alignment\b[^>]*\/>/.test(xfBody)) {
        xfBody = xfBody.replace(
          /<alignment\b[^>]*\/>/,
          '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'
        );
      } else if (/<alignment\b[^>]*>[\s\S]*?<\/alignment>/.test(xfBody)) {
        xfBody = xfBody.replace(
          /<alignment\b[^>]*>[\s\S]*?<\/alignment>/,
          '<alignment horizontal="center" vertical="center" shrinkToFit="1"/>'
        );
      } else {
        xfBody = `${xfBody}<alignment horizontal="center" vertical="center" shrinkToFit="1"/>`;
      }
      clonedXf = `<xf${openAttrs} applyAlignment="1">${xfBody}</xf>`;
    }

    styleMap.set(srcIdxStr, String(nextIdx));
    appendedXfs.push(clonedXf);
    nextIdx += 1;
  }

  const updatedOpenTag = openTag.replace(/\bcount="\d+"/, `count="${nextIdx}"`);
  const updatedCellXfs = `${updatedOpenTag}${inner}${appendedXfs.join('')}${closeTag}`;
  const updatedStylesXml = stylesXml.replace(cellXfsRx, updatedCellXfs);
  return { updatedStylesXml, styleMap };
}

function patchCellInWorksheetXml(
  xml: string,
  cellRef: string,
  rowNumber1Based: number,
  value: string,
  styleOverrideMap?: Map<string, string>
): string {
  const safeVal = escapeXmlText(value);
  const inlineCellTag = (styleAttr: string) =>
    `<c r="${cellRef}"${styleAttr} t="inlineStr"><is><t xml:space="preserve">${safeVal}</t></is></c>`;

  // Replace existing <c r="CELL"...>...</c> or self-closing <c r="CELL".../>
  const existingCellRx = new RegExp(
    `<c\\b([^>]*?\\br="${cellRef}"(?:[^>/]|/(?!>))*)(?:/>|>(?:(?!</c>)[\\s\\S])*</c>)`
  );
  const existingMatch = xml.match(existingCellRx);
  if (existingMatch) {
    const openTagAttrs = existingMatch[1] || '';
    const styleMatch = openTagAttrs.match(/\bs="([^"]*)"/);
    const origStyle = styleMatch ? styleMatch[1] : '0';
    const mappedStyle = styleOverrideMap?.get(origStyle) || (styleMatch ? styleMatch[1] : '');
    const styleAttr = mappedStyle ? ` s="${mappedStyle}"` : '';
    return xml.replace(existingCellRx, inlineCellTag(styleAttr));
  }

  const defaultStyle = styleOverrideMap?.get('0');
  const fallbackStyleAttr = defaultStyle ? ` s="${defaultStyle}"` : '';

  // Insert inside existing <row r="N"...>...</row>
  const rowRx = new RegExp(`(<row\\b[^>]*\\br="${rowNumber1Based}"[^>]*>)([\\s\\S]*?)(</row>)`);
  const rowMatch = xml.match(rowRx);
  if (rowMatch) {
    const targetColIdx = lettersToColIndex(cellRef.replace(/\d+$/, ''));
    const inner = rowMatch[2];
    const newCell = inlineCellTag(fallbackStyleAttr);
    // Insert at sorted column position
    const cellRegex = /<c\b[^>]*?\br="([A-Z]+)\d+"(?:[^>/]|\/(?!>))*(?:\/>|>(?:(?!<\/c>)[\s\S])*<\/c>)/g;
    let insertPos = inner.length;
    let m: RegExpExecArray | null;
    while ((m = cellRegex.exec(inner)) !== null) {
      if (lettersToColIndex(m[1]) > targetColIdx) {
        insertPos = m.index;
        break;
      }
    }
    const updatedInner = inner.slice(0, insertPos) + newCell + inner.slice(insertPos);
    return xml.replace(rowRx, `${rowMatch[1]}${updatedInner}${rowMatch[3]}`);
  }

  // Append new <row> inside <sheetData>...</sheetData>
  const sheetDataEnd = '</sheetData>';
  const idx = xml.indexOf(sheetDataEnd);
  if (idx >= 0) {
    const newRow = `<row r="${rowNumber1Based}">${inlineCellTag(fallbackStyleAttr)}</row>`;
    return xml.slice(0, idx) + newRow + xml.slice(idx);
  }
  return xml;
}

function hideRowInWorksheetXml(xml: string, rowNumber1Based: number): string {
  const rowOpenRx = new RegExp(`<row\\b([^>]*\\br="${rowNumber1Based}"[^>]*)>`);
  return xml.replace(rowOpenRx, (_m, attrs: string) => {
    const cleaned = attrs.replace(/\s*\bhidden="[^"]*"/g, '');
    return `<row${cleaned} hidden="1">`;
  });
}

function insertBeforeWorksheetTags(xml: string, elementXml: string, candidateNextTags: string[]): string {
  let insertIdx = -1;
  for (const tag of candidateNextTags) {
    const i = xml.indexOf(tag);
    if (i >= 0 && (insertIdx < 0 || i < insertIdx)) {
      insertIdx = i;
    }
  }
  if (insertIdx < 0) insertIdx = xml.length;
  return xml.slice(0, insertIdx) + elementXml + xml.slice(insertIdx);
}

function enforcePageSetupFitOnePageInWorksheetXml(
  xml: string,
  orientation: 'portrait' | 'landscape' = 'portrait',
  fitToHeight = 1
): string {
  let out = xml;

  // 1. Remove manual page breaks so template authors' forced breaks cannot split output into 2-3 pages
  out = out
    .replace(/<rowBreaks\b[\s\S]*?<\/rowBreaks>/g, '')
    .replace(/<rowBreaks\b[^>]*\/>/g, '')
    .replace(/<colBreaks\b[\s\S]*?<\/colBreaks>/g, '')
    .replace(/<colBreaks\b[^>]*\/>/g, '');

  // 2. Ensure <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  if (/<sheetPr\b[^>]*\/>/.test(out)) {
    out = out.replace(/<sheetPr\b([^>]*)\/>/, (_m, attrs: string) => `<sheetPr${attrs}><pageSetUpPr fitToPage="1"/></sheetPr>`);
  } else if (/<sheetPr\b[^>]*>[\s\S]*?<\/sheetPr>/.test(out)) {
    out = out.replace(/<sheetPr\b([^>]*)>([\s\S]*?)<\/sheetPr>/, (_m, attrs: string, inner: string) => {
      const updatedInner = /<pageSetUpPr\b/.test(inner)
        ? inner.replace(/<pageSetUpPr\b([^>]*)\/?>/, '<pageSetUpPr fitToPage="1"/>')
        : `${inner}<pageSetUpPr fitToPage="1"/>`;
      return `<sheetPr${attrs}>${updatedInner}</sheetPr>`;
    });
  } else {
    out = out.replace(/<worksheet\b([^>]*)>/, '<worksheet$1><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  }

  // 3. Ensure <printOptions horizontalCentered="1"/>
  const printOptsRx = /<printOptions\b[^>]*\/>/;
  if (printOptsRx.test(out)) {
    out = out.replace(printOptsRx, (tag) =>
      /\bhorizontalCentered=/.test(tag)
        ? tag.replace(/\bhorizontalCentered="[^"]*"/, 'horizontalCentered="1"')
        : tag.replace(/\/>$/, ' horizontalCentered="1"/>')
    );
  } else {
    out = insertBeforeWorksheetTags(out, '<printOptions horizontalCentered="1"/>', [
      '<pageMargins',
      '<pageSetup',
      '<headerFooter',
      '<drawing',
      '<legacyDrawing',
      '<extLst',
      '</worksheet>',
    ]);
  }

  // 4. Compact A4 margins (0.3 - 0.35 in)
  const newMargins = '<pageMargins left="0.3" right="0.3" top="0.35" bottom="0.35" header="0.2" footer="0.2"/>';
  if (/<pageMargins\b[^>]*\/>/.test(out)) {
    out = out.replace(/<pageMargins\b[^>]*\/>/, newMargins);
  } else {
    out = insertBeforeWorksheetTags(out, newMargins, [
      '<pageSetup',
      '<headerFooter',
      '<drawing',
      '<legacyDrawing',
      '<extLst',
      '</worksheet>',
    ]);
  }

  // 5. A4 (paperSize="9"), Portrait or Landscape, fitToWidth="1", fitToHeight
  const newPageSetup = `<pageSetup paperSize="9" orientation="${orientation}" fitToWidth="1" fitToHeight="${fitToHeight}" horizontalDpi="300" verticalDpi="300"/>`;
  if (/<pageSetup\b[^>]*\/>/.test(out)) {
    out = out.replace(/<pageSetup\b[^>]*\/>/, newPageSetup);
  } else {
    out = insertBeforeWorksheetTags(out, newPageSetup, [
      '<headerFooter',
      '<drawing',
      '<legacyDrawing',
      '<extLst',
      '</worksheet>',
    ]);
  }

  return out;
}

export async function applyPatchesToOfficialExcelTemplate(
  templateBuffer: ArrayBuffer,
  patches: ExcelCellPatch[],
  options?: OfficialTemplateApplyOptions
): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(templateBuffer);
  const workbookXmlFile = zip.file('xl/workbook.xml');
  const relsXmlFile = zip.file('xl/_rels/workbook.xml.rels');

  if (!workbookXmlFile || !relsXmlFile) {
    throw new Error('Template XLSX cấu trúc không hợp lệ.');
  }

  const workbookXml = await workbookXmlFile.async('string');
  const relsXml = await relsXmlFile.async('string');

  // Map rId -> target path
  const relTargetMap = new Map<string, string>();
  const relRx = /<Relationship\b[^>]*>/g;
  let relM: RegExpExecArray | null;
  while ((relM = relRx.exec(relsXml)) !== null) {
    const tag = relM[0];
    const id = tag.match(/\bId="([^"]+)"/)?.[1];
    const target = tag.match(/\bTarget="([^"]+)"/)?.[1];
    if (id && target) {
      const normalizedPath = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\/?xl\//, '')}`;
      relTargetMap.set(id, normalizedPath);
    }
  }

  // Map sheetName -> zip entry path
  const sheetPathMap = new Map<string, string>();
  const sheetRx = /<sheet\b[^>]*>/g;
  let shM: RegExpExecArray | null;
  while ((shM = sheetRx.exec(workbookXml)) !== null) {
    const tag = shM[0];
    const name = tag.match(/\bname="([^"]+)"/)?.[1];
    const rid = tag.match(/\br:id="([^"]+)"/)?.[1];
    if (name && rid && relTargetMap.has(rid)) {
      sheetPathMap.set(name, relTargetMap.get(rid)!);
    }
  }

  // Group patches by sheet file path
  const patchesByPath = new Map<string, ExcelCellPatch[]>();
  patches.forEach((p) => {
    const sheetPath = sheetPathMap.get(p.sheetName);
    if (!sheetPath) return;
    const arr = patchesByPath.get(sheetPath) || [];
    arr.push(p);
    patchesByPath.set(sheetPath, arr);
  });

  // Collect all worksheet paths that need patches, hidden rows, or landscape pageSetup
  const targetSheetPaths = new Set<string>(patchesByPath.keys());
  const hideRowsByPath = new Map<string, number[]>();
  if (options?.hideRows1BasedBySheet) {
    for (const [sName, rows] of Object.entries(options.hideRows1BasedBySheet)) {
      const sp = sheetPathMap.get(sName);
      if (sp && rows.length > 0) {
        hideRowsByPath.set(sp, rows);
        targetSheetPaths.add(sp);
      }
    }
  }
  const requestedOrientation: 'portrait' | 'landscape' | undefined =
    options?.pageOrientation || (options?.landscapeFitOnePage ? 'landscape' : undefined);

  if (requestedOrientation) {
    for (const sp of sheetPathMap.values()) {
      targetSheetPaths.add(sp);
    }
  }

  // Load original worksheet XMLs so we can preserve and clone cell styles with center + shrinkToFit
  const sheetXmlCache = new Map<string, string>();
  const usedStyleIndices = new Set<string>(['0']);
  for (const [sheetPath, sheetPatches] of patchesByPath.entries()) {
    const sf = zip.file(sheetPath);
    if (!sf) continue;
    const xml = await sf.async('string');
    sheetXmlCache.set(sheetPath, xml);
    for (const p of sheetPatches) {
      const cellRef = `${colIndexToLetters(p.c)}${p.r + 1}`;
      usedStyleIndices.add(extractStyleIndexFromCellTag(xml, cellRef));
    }
  }

  let styleOverrideMap: Map<string, string> | undefined;
  const stylesFile = zip.file('xl/styles.xml');
  if (stylesFile && patches.length > 0) {
    const origStylesXml = await stylesFile.async('string');
    const styleResult = createCenteredShrinkToFitStyleXml(origStylesXml, usedStyleIndices);
    if (styleResult.styleMap.size > 0) {
      styleOverrideMap = styleResult.styleMap;
      zip.file('xl/styles.xml', styleResult.updatedStylesXml);
    }
  }

  for (const sheetPath of targetSheetPaths) {
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;
    let xml = sheetXmlCache.get(sheetPath) ?? (await sheetFile.async('string'));
    const sheetPatches = patchesByPath.get(sheetPath) || [];
    for (const p of sheetPatches) {
      const cellRef = `${colIndexToLetters(p.c)}${p.r + 1}`;
      xml = patchCellInWorksheetXml(xml, cellRef, p.r + 1, p.value, styleOverrideMap);
    }
    const rowsToHide = hideRowsByPath.get(sheetPath) || [];
    for (const row1Based of rowsToHide) {
      xml = hideRowInWorksheetXml(xml, row1Based);
    }
    if (requestedOrientation) {
      xml = enforcePageSetupFitOnePageInWorksheetXml(
        xml,
        requestedOrientation,
        options?.fitToHeight ?? 1
      );
    }
    zip.file(sheetPath, xml);
  }

  return await zip.generateAsync({ type: 'uint8array' });
}

function sanitizeFileNameToken(raw: string, fallback: string): string {
  const cleaned = String(raw || '')
    .trim()
    .replace(/[\\/:*?"<>|\s]+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
  return cleaned || fallback;
}

export function buildNyukanExportFileName(
  formLabel: string,
  companyName: string | undefined,
  personName: string | undefined,
  eventDate?: string
): string {
  const formPart = sanitizeFileNameToken(formLabel, '届出書');
  const abbrComp = abbreviateCompanyKabushiki(companyName || '');
  const parts: string[] = [formPart];
  if (abbrComp) parts.push(sanitizeFileNameToken(abbrComp, '企業'));
  if (personName) parts.push(sanitizeFileNameToken(personName, '対象者'));
  const cleanDate = String(eventDate || '').trim();
  if (cleanDate) parts.push(sanitizeFileNameToken(cleanDate, ''));
  return `${parts.filter(Boolean).join('_')}.xlsx`;
}

export function triggerUint8ArrayExcelDownload(bytes: Uint8Array, fileName: string): void {
  const blob = new Blob([bytes.buffer as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function triggerUint8ArrayZipDownload(bytes: Uint8Array, fileName: string): void {
  const blob = new Blob([bytes.buffer as ArrayBuffer], {
    type: 'application/zip',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ============================================================================
// BUILT-IN FAITHFUL NYUKAN EXCEL GENERATORS (WHEN NO CUSTOM TEMPLATE SAVED)
// ============================================================================

export function buildBuiltin312Workbook(form: Nyukan312FormData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const reasonOptions = [
    '01.雇用契約の期間満了',
    '02.経営上の都合',
    '07.病気・怪我',
    '08.行方不明',
    '10.自己都合退職',
    '11.その他',
  ];
  const selectedReason = form.reasonCode || '10. 自己都合退職（本人からの申出による退職）';
  const safeCardNo = sanitizeResidenceCardNumber(stripPlaceholderExampleValue(form.person.residenceCardNumber));
  const subDateStr = form.submissionDate ? formatJpDateFields(form.submissionDate) : '　　　年　　月　　日';

  const rows: unknown[][] = [
    ['参考様式第３－１－２号', '', '', '特定技能雇用契約の終了に係る届出書'],
    [
      '出入国在留管理庁長官 殿',
      '',
      `届出方法：${form.submissionMethod || '電子申請'}`,
      `届出日：${subDateStr}`,
    ],
    [''],
    ['① 届出の対象となる特定技能外国人', '', '', ''],
    ['氏名（ローマ字）', stripPlaceholderExampleValue(form.person.fullName), '性別', /女/.test(form.person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'],
    ['生年月日', formatJpDateFields(form.person.birthDate), '国籍・地域', stripPlaceholderExampleValue(form.person.nationality)],
    ['住居地', stripPlaceholderExampleValue(form.person.address), '在留資格', stripPlaceholderExampleValue(form.person.visaStatus) || '特定技能1号'],
    ['在留カード番号', safeCardNo, '在留期間（満了日）', stripPlaceholderExampleValue(form.person.visaPeriod) || formatJpDateFields(form.person.visaExpiry) || ''],
    ['特定産業分野', stripPlaceholderExampleValue(form.person.industry), '業務区分', stripPlaceholderExampleValue(form.person.jobCategory)],
    [''],
    ['② 特定技能雇用契約の終了の内容', '', '', ''],
    ['届出区分', '☑ １ 特定技能雇用契約の終了　☐ ２ 特定技能雇用契約の締結　☐ ３ 登録支援機関との委託契約', '', ''],
    [
      '該当項目',
      '☑ Ａ 契約の終了',
      '雇用契約終了年月日',
      formatJpDateFields(form.terminationDate),
    ],
    [
      '支援委託契約終了日',
      formatJpDateFields(form.supportEndDate || form.terminationDate),
      '',
      '',
    ],
    [
      '終了事由区分',
      form.reasonCategory === 'employer'
        ? '☐ 外国人の都合による終了　☑ 受入機関の都合による終了'
        : '☑ 外国人の都合による終了　☐ 受入機関の都合による終了',
      '',
      '',
    ],
    [
      '詳細事由',
      reasonOptions
        .map((opt) => (selectedReason.startsWith(opt.slice(0, 2)) ? `☑ ${opt}` : `☐ ${opt}`))
        .join('　'),
      '',
      '',
    ],
    ['具体的な理由・備考', form.reasonDetailNote || '本人の自己都合による退職のため。', '', ''],
    [''],
    ['ｃ 登録支援機関（該当する場合）', '', '', ''],
    ['登録番号', form.supportOrg.registrationNumber || '', '法人番号（13桁）', form.supportOrg.corporateNumber || ''],
    ['機関の氏名又は名称', form.supportOrg.organizationName || '', '電話番号', form.supportOrg.phone || ''],
    ['郵便番号', form.supportOrg.postalCode || '', '機関の住所', form.supportOrg.address || ''],
    [''],
    ['③ 届出機関（特定技能所属機関）', '', '', ''],
    ['法人番号（13桁）', form.company.corporateNumber || '', '担当者', form.company.contactPerson || ''],
    ['機関の氏名又は名称', form.company.companyName || '', '電話番号', form.company.phone || ''],
    ['郵便番号', form.company.postalCode || '', '機関の住所', form.company.address || ''],
    [''],
    ['以上の記載内容は事実と相違ありません。', '', `作成年月日：${subDateStr}`, '届出機関署名：（手書き署名欄）'],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 24 }, { wch: 36 }, { wch: 22 }, { wch: 36 }];
  XLSX.utils.book_append_sheet(wb, ws, '参考様式第3-1-2号');

  if (form.batchPeople && form.batchPeople.length > 1) {
    const besshi = build31BesshiSheetData(form);
    const wsBesshi = XLSX.utils.aoa_to_sheet(besshi.rows);
    wsBesshi['!cols'] = besshi.colWidths.map((wch) => ({ wch }));
    XLSX.utils.book_append_sheet(wb, wsBesshi, besshi.name);
  }

  return wb;
}

export function buildBuiltin311Workbook(form: Nyukan311FormData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const safeCardNo = sanitizeResidenceCardNumber(stripPlaceholderExampleValue(form.person.residenceCardNumber));
  const subDateStr = form.submissionDate ? formatJpDateFields(form.submissionDate) : '　　　年　　月　　日';
  const rows: unknown[][] = [
    ['参考様式第３－１－１号', '', '', '特定技能雇用契約の変更に係る届出書'],
    ['出入国在留管理庁長官 殿', '', '', `届出日：${subDateStr}`],
    [''],
    ['① 届出の対象となる特定技能外国人', '', '', ''],
    ['氏名（ローマ字）', stripPlaceholderExampleValue(form.person.fullName), '性別', /女/.test(form.person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'],
    ['生年月日', formatJpDateFields(form.person.birthDate), '国籍・地域', stripPlaceholderExampleValue(form.person.nationality)],
    ['住居地', stripPlaceholderExampleValue(form.person.address), '在留資格', stripPlaceholderExampleValue(form.person.visaStatus) || '特定技能1号'],
    ['在留カード番号', safeCardNo, '特定産業分野', stripPlaceholderExampleValue(form.person.industry)],
    ['業務区分', stripPlaceholderExampleValue(form.person.jobCategory), '', ''],
    [''],
    ['② 特定技能雇用契約の変更の内容', '', '', ''],
    ['変更年月日', formatJpDateFields(form.changeDate), '', ''],
    ['変更箇所', '☐ I.雇用期間　☑ II.就業の場所　☐ III.業務の内容　☐ IV.労働時間　☐ V.賃金', '', ''],
    ['変更内容詳細', form.changeSummary || '就業の場所の追加・変更（別紙「参考様式第1-6号別紙」のとおり）', '', ''],
    [''],
    ['ｃ 登録支援機関（該当する場合）', '', '', ''],
    ['登録番号', form.supportOrg.registrationNumber || '', '法人番号（13桁）', form.supportOrg.corporateNumber || ''],
    ['機関の氏名又は名称', form.supportOrg.organizationName || '', '電話番号', form.supportOrg.phone || ''],
    ['郵便番号', form.supportOrg.postalCode || '', '機関の住所', form.supportOrg.address || ''],
    [''],
    ['③ 届出機関（特定技能所属機関）', '', '', ''],
    ['法人番号（13桁）', form.company.corporateNumber || '', '担当者', form.company.contactPerson || ''],
    ['機関の氏名又は名称', form.company.companyName || '', '電話番号', form.company.phone || ''],
    ['郵便番号', form.company.postalCode || '', '機関の住所', form.company.address || ''],
    [''],
    ['以上の記載内容は事実と相違ありません。', '', `作成年月日：${subDateStr}`, '届出機関署名：（手書き署名欄）'],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 24 }, { wch: 36 }, { wch: 20 }, { wch: 36 }];
  XLSX.utils.book_append_sheet(wb, ws, '参考様式第3-1-1号');
  return wb;
}

interface Builtin16RowModel {
  rows: string[][];
  dataStartIdx: number;
  dataEndIdx: number;
  confirmRowStartIdx: number;
  subDateStr: string;
  langLabel: string;
  translatedHeader: string;
}

function buildCanonical16BesshiGrid(form: Nyukan16BesshiFormData): Builtin16RowModel {
  const langMeta = BILINGUAL_LANG_OPTIONS.find((o) => o.code === form.bilingualLang);
  const translatedHeader = langMeta?.nativeTitle || 'List of Workplaces';
  const langLabel = langMeta?.label || form.bilingualLang;
  const sigBilingualLabel = getSignatureBilingualLabel(form.bilingualLang);

  const effectiveWorkplaces: WorkplaceLocationEntry[] =
    form.workplaces.length > 0
      ? form.workplaces
      : [
          {
            id: 'empty_row',
            storeNameJa: '',
            storeNameTranslated: '',
            addressJa: '',
            addressTranslated: '',
            phone: '',
          },
        ];

  const rows: string[][] = [
    ['参考様式第１－６号（別紙）', '', `雇用条件書（別紙） / ${translatedHeader}`, '', '', ''],
    ['受入機関（企業名）', form.companyName || '', '', '特定技能外国人氏名', form.personName || '', ''],
    ['国籍・地域', form.nationality || '', '', '対訳言語', langLabel, ''],
    ['Ⅱ．就業の場所の一覧', '', '', '', '', ''],
    [
      'No.',
      '事業所の名称（日本語）',
      '事業所の名称（母国語対訳）',
      '所在地（日本語）',
      '所在地（母国語対訳）',
      '連絡先（電話番号）',
    ],
    ...effectiveWorkplaces.map((wp, idx) => [
      String(idx + 1),
      stripForeignAnnotationsFromJaText(wp.storeNameJa),
      String(wp.storeNameTranslated || '').trim(),
      stripForeignAnnotationsFromJaText(wp.addressJa),
      String(wp.addressTranslated || '').trim(),
      String(wp.phone || '').trim(),
    ]),
    ['', '', '', '', '', ''],
    ['上記就業の場所について説明を受け、十分に理解しました。', '', '', '', '', ''],
    [`特定技能外国人署名：\n${sigBilingualLabel}`, '', '', '', '', ''],
  ];

  const dataStartIdx = 5;
  const dataEndIdx = 5 + effectiveWorkplaces.length - 1;
  const confirmRowStartIdx = dataEndIdx + 2;

  return {
    rows,
    dataStartIdx,
    dataEndIdx,
    confirmRowStartIdx,
    subDateStr: '',
    langLabel,
    translatedHeader,
  };
}

export function buildBuiltin16BesshiWorkbook(form: Nyukan16BesshiFormData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const { rows } = buildCanonical16BesshiGrid(form);
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [
    { wch: 5.5 },
    { wch: 18 },
    { wch: 20 },
    { wch: 22 },
    { wch: 24 },
    { wch: 15 },
  ];
  ws['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 1 } },
    { s: { r: 0, c: 2 }, e: { r: 0, c: 5 } },
    { s: { r: 1, c: 1 }, e: { r: 1, c: 2 } },
    { s: { r: 1, c: 4 }, e: { r: 1, c: 5 } },
    { s: { r: 2, c: 1 }, e: { r: 2, c: 2 } },
    { s: { r: 2, c: 4 }, e: { r: 2, c: 5 } },
    { s: { r: 3, c: 0 }, e: { r: 3, c: 5 } },
  ];
  XLSX.utils.book_append_sheet(wb, ws, '1-6別紙_就業の場所');
  return wb;
}

export async function buildBuiltin16BesshiOoxmlBytes(form: Nyukan16BesshiFormData): Promise<Uint8Array> {
  const grid = buildCanonical16BesshiGrid(form);
  const { rows, dataStartIdx, dataEndIdx, confirmRowStartIdx } = grid;
  const colWidths = [5.5, 18, 20, 22, 24, 15];

  const wb = new ExcelJS.Workbook();
  const fitToHeight = form.workplaces.length > 26 ? 0 : 1;
  const ws = wb.addWorksheet('1-6別紙_就業の場所', {
    pageSetup: {
      paperSize: 9,
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight,
      horizontalCentered: true,
      margins: {
        left: 0.3,
        right: 0.3,
        top: 0.35,
        bottom: 0.35,
        header: 0.2,
        footer: 0.2,
      },
    },
  });

  ws.columns = colWidths.map((w) => ({ width: w }));

  const thinBlack: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FF1E293B' } };
  const fullBorder: Partial<ExcelJS.Borders> = {
    top: thinBlack,
    left: thinBlack,
    bottom: thinBlack,
    right: thinBlack,
  };

  const estimateRowHeight = (cells: string[], minH: number) => {
    let maxLines = 1;
    cells.forEach((txt, ci) => {
      if (!txt) return;
      const w = Math.max(8, colWidths[ci] || 18);
      const explicitLines = txt.split('\n');
      let lines = 0;
      explicitLines.forEach((ln) => {
        lines += Math.max(1, Math.ceil(ln.length / Math.max(6, w * 0.72)));
      });
      if (lines > maxLines) maxLines = lines;
    });
    return Math.max(minH, maxLines * 14.5 + 8);
  };

  rows.forEach((rowVals, rIdx) => {
    const r1 = rIdx + 1;
    const row = ws.getRow(r1);
    rowVals.forEach((val, cIdx) => {
      row.getCell(cIdx + 1).value = val;
    });

    if (rIdx === 0) {
      row.height = 26;
      row.getCell(1).font = { name: 'Yu Gothic', size: 10, bold: true };
      row.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };
      row.getCell(3).font = { name: 'Yu Gothic', size: 11.5, bold: true };
      row.getCell(3).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    } else if (rIdx === 1 || rIdx === 2) {
      row.height = 22;
      for (let c = 1; c <= 6; c += 1) {
        const cell = row.getCell(c);
        cell.border = fullBorder;
        if (c === 1 || c === 4) {
          cell.font = { name: 'Yu Gothic', size: 9.5, bold: true };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } else {
          cell.font = { name: 'Yu Gothic', size: 9.5 };
          cell.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
        }
      }
    } else if (rIdx === 3) {
      row.height = 22;
      row.getCell(1).font = { name: 'Yu Gothic', size: 10, bold: true };
      row.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };
    } else if (rIdx === 4) {
      row.height = 28;
      for (let c = 1; c <= 6; c += 1) {
        const cell = row.getCell(c);
        cell.border = fullBorder;
        cell.font = { name: 'Yu Gothic', size: 9.5, bold: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      }
    } else if (rIdx >= dataStartIdx && rIdx <= dataEndIdx) {
      row.height = estimateRowHeight(rowVals, 24);
      for (let c = 1; c <= 6; c += 1) {
        const cell = row.getCell(c);
        cell.border = fullBorder;
        cell.font = { name: 'Yu Gothic', size: 9 };
        cell.alignment = {
          horizontal: 'center',
          vertical: 'middle',
          shrinkToFit: true,
        };
      }
    } else if (rIdx === dataEndIdx + 1) {
      row.height = 10;
    } else if (rIdx === confirmRowStartIdx) {
      row.height = 22;
      row.getCell(1).font = { name: 'Yu Gothic', size: 9.5 };
      row.getCell(1).alignment = { horizontal: 'left', vertical: 'middle' };
    } else if (rIdx === confirmRowStartIdx + 1) {
      row.height = 46;
      row.getCell(1).font = { name: 'Yu Gothic', size: 9.5, bold: true };
      row.getCell(1).alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    }
  });

  const c1 = confirmRowStartIdx + 1;
  const c2 = confirmRowStartIdx + 2;
  ws.mergeCells('A1:B1');
  ws.mergeCells('C1:F1');
  ws.mergeCells('B2:C2');
  ws.mergeCells('E2:F2');
  ws.mergeCells('B3:C3');
  ws.mergeCells('E3:F3');
  ws.mergeCells('A4:F4');
  ws.mergeCells(`A${c1}:F${c1}`);
  ws.mergeCells(`A${c2}:C${c2}`);
  ws.mergeCells(`D${c2}:F${c2}`);

  const cleanSigBase64 = extractBase64FromDataUrl(form.signatureImageDataUrl);
  if (cleanSigBase64) {
    const dims = getPngDimensionsFromDataUrl(form.signatureImageDataUrl);
    const ratio = Math.min(140 / Math.max(1, dims.width), 42 / Math.max(1, dims.height), 1);
    const sigWidth = Math.max(40, Math.round(dims.width * ratio));
    const sigHeight = Math.max(18, Math.round(dims.height * ratio));
    const imgId = wb.addImage({
      base64: cleanSigBase64,
      extension: 'png',
    });
    ws.addImage(imgId, {
      tl: { col: 3.1, row: confirmRowStartIdx + 1.08 },
      ext: { width: sigWidth, height: sigHeight },
      editAs: 'oneCell',
    });
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

async function buildExcelJsBufferFromAoaSheet(
  sheets: Array<{
    name: string;
    rows: unknown[][];
    colWidths: number[];
    dataColIndices?: number[];
  }>
): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const thinBorder: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FFCBD5E1' } };
  const fullBorder: Partial<ExcelJS.Borders> = {
    top: thinBorder,
    left: thinBorder,
    bottom: thinBorder,
    right: thinBorder,
  };

  for (const s of sheets) {
    const ws = wb.addWorksheet(s.name, {
      pageSetup: {
        paperSize: 9,
        orientation: 'portrait',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1,
        horizontalCentered: true,
      },
    });
    ws.columns = s.colWidths.map((w) => ({ width: w }));
    s.rows.forEach((rowVals, rIdx) => {
      const row = ws.getRow(rIdx + 1);
      const isSectionHeader =
        rowVals.length > 0 &&
        /^[①②③④⑤ｃc]\s/.test(String(rowVals[0] || '').trim());
      const isTableHeaderRow =
        s.name.includes('別紙') &&
        rowVals.some((v) => String(v || '') === '氏名（ローマ字）');
      const isEmptySpacer = rowVals.every((v) => String(v ?? '').trim() === '');

      rowVals.forEach((val, cIdx) => {
        const cell = row.getCell(cIdx + 1);
        cell.value = val as ExcelJS.CellValue;
        if (isEmptySpacer) return;
        cell.border = fullBorder;

        if (rIdx === 0 || isSectionHeader || isTableHeaderRow) {
          cell.font = { name: 'Yu Gothic', size: rIdx === 0 ? 11 : 9.5, bold: true };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: isTableHeaderRow ? 'FFE2E8F0' : 'FFF1F5F9' },
          };
          cell.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
        } else if (
          !s.name.includes('別紙') &&
          (cIdx === 0 || cIdx === 2) &&
          rIdx >= 4 &&
          rIdx < s.rows.length - 1
        ) {
          cell.font = { name: 'Yu Gothic', size: 9.5, bold: true };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
          cell.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
        } else {
          cell.font = { name: 'Yu Gothic', size: 9.5 };
          cell.alignment = { horizontal: 'center', vertical: 'middle', shrinkToFit: true };
        }
      });
      if (!isEmptySpacer) row.height = rIdx === 0 ? 24 : 20;
    });
  }

  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer as ArrayBuffer);
}

async function generate312SinglePersonBytes(
  form: Nyukan312FormData,
  personOverride?: NyukanPersonData
): Promise<Uint8Array> {
  const effectivePerson = personOverride || form.person;
  const effectiveTerminationDate = effectivePerson.resignationDate || form.terminationDate;
  const effectiveSupportEndDate =
    effectivePerson.supportEndDate || form.supportEndDate || effectiveTerminationDate;
  const effectiveReasonCode = effectivePerson.reasonCode || form.reasonCode;
  const effectiveReasonCategory =
    effectivePerson.reasonCode && /^02/.test(effectivePerson.reasonCode)
      ? 'employer'
      : form.reasonCategory;

  const customTpl = await getOfficialNyukanTemplateBuffer('3-1-2');
  if (customTpl) {
    const patches = computeLabelBasedPatches(customTpl, '3-1-2', {
      person: effectivePerson,
      terminationDate: effectiveTerminationDate,
      supportEndDate: effectiveSupportEndDate,
      submissionDate: form.submissionDate,
      reasonCode: effectiveReasonCode,
      reasonCategory: effectiveReasonCategory,
      reasonDetailNote: form.reasonDetailNote,
      company: form.company,
      supportOrg: form.supportOrg,
    });
    return await applyPatchesToOfficialExcelTemplate(customTpl, patches);
  }

  const wbSheetJs = buildBuiltin312Workbook({
    ...form,
    person: effectivePerson,
    batchPeople: undefined,
    terminationDate: effectiveTerminationDate,
    supportEndDate: effectiveSupportEndDate,
    reasonCode: effectiveReasonCode,
    reasonCategory: effectiveReasonCategory,
  });
  const ws = wbSheetJs.Sheets['参考様式第3-1-2号'];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  return await buildExcelJsBufferFromAoaSheet([
    { name: '参考様式第3-1-2号', rows, colWidths: [24, 36, 22, 36] },
  ]);
}

export function resolveIndividualTerminationDate(
  person: NyukanPersonData,
  form: Pick<Nyukan312FormData, 'person' | 'batchPeople' | 'terminationDate'>
): string {
  const ownDate = String(person.resignationDate || '').trim();
  if (ownDate) return ownDate;
  const isSingle = !form.batchPeople || form.batchPeople.length <= 1;
  if (isSingle) return String(form.terminationDate || '').trim();
  const matchesPrimary =
    String(person.fullName || '').trim().toUpperCase() ===
      String(form.person?.fullName || '').trim().toUpperCase() &&
    sanitizeResidenceCardNumber(person.residenceCardNumber) ===
      sanitizeResidenceCardNumber(form.person?.residenceCardNumber);
  return matchesPrimary ? String(form.terminationDate || '').trim() : '';
}

export const NYUKAN_31_BESSHI_SHEET_NAME = '別紙（3-1号）';

export function build31BesshiSheetData(form: Nyukan312FormData): {
  name: string;
  rows: unknown[][];
  colWidths: number[];
} {
  const people = form.batchPeople && form.batchPeople.length > 0 ? form.batchPeople : [form.person];
  const rows: unknown[][] = [
    ['参考様式第３－１号（別紙）', '届出対象となる特定技能外国人の一覧（一括届出）', '', '', '', '', '', '', '', '', ''],
    [
      '届出機関（特定技能所属機関）',
      form.company.companyName || '',
      '対象人数',
      `${people.length}名`,
      '備考',
      '雇用契約終了年月日は各対象者の個別退職日を記載',
      '',
      '',
      '',
      '',
      '',
    ],
    [
      'No.',
      '氏名（ローマ字）',
      '性別',
      '生年月日',
      '国籍・地域',
      '在留カード番号',
      '特定産業分野',
      '業務区分',
      '雇用契約終了年月日（退職日）',
      '支援委託契約終了日',
      '終了事由区分',
    ],
    ...people.map((p, idx) => {
      const indTermDate = resolveIndividualTerminationDate(p, form);
      const indSupportEndDate = String(p.supportEndDate || '').trim() || indTermDate;
      const indReason = p.reasonCode || form.reasonCode || '10. 自己都合退職';
      return [
        idx + 1,
        stripPlaceholderExampleValue(p.fullName),
        p.gender || '',
        formatJpDateFields(p.birthDate),
        stripPlaceholderExampleValue(p.nationality),
        sanitizeResidenceCardNumber(stripPlaceholderExampleValue(p.residenceCardNumber)),
        stripPlaceholderExampleValue(p.industry),
        stripPlaceholderExampleValue(p.jobCategory),
        formatJpDateFields(indTermDate),
        formatJpDateFields(indSupportEndDate),
        indReason,
      ];
    }),
  ];
  return {
    name: NYUKAN_31_BESSHI_SHEET_NAME,
    rows,
    colWidths: [6, 26, 8, 17, 14, 18, 16, 20, 24, 20, 24],
  };
}

function sanitizeUniqueExcelSheetName(raw: string, usedNames: Set<string>): string {
  const cleaned = String(raw || 'Sheet')
    .replace(/[\\/?*[\]:]/g, '_')
    .trim() || 'Sheet';
  let base = cleaned.slice(0, 31);
  if (!usedNames.has(base)) {
    usedNames.add(base);
    return base;
  }
  let suffixIdx = 2;
  while (suffixIdx < 999) {
    const suffix = `_${suffixIdx}`;
    const candidate = `${base.slice(0, 31 - suffix.length)}${suffix}`;
    if (!usedNames.has(candidate)) {
      usedNames.add(candidate);
      return candidate;
    }
    suffixIdx += 1;
  }
  return base;
}

function buildInlineStrWorksheetXml(
  rows: unknown[][],
  colWidths: number[]
): string {
  const colsXml = colWidths
    .map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`)
    .join('');
  const rowXml = rows
    .map((rowVals, rIdx) => {
      const cellsXml = rowVals
        .map((val, cIdx) => {
          const ref = `${colIndexToLetters(cIdx)}${rIdx + 1}`;
          if (typeof val === 'number' && Number.isFinite(val)) {
            return `<c r="${ref}"><v>${val}</v></c>`;
          }
          const txt = escapeXmlText(String(val ?? ''));
          return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${txt}</t></is></c>`;
        })
        .join('');
      return `<row r="${rIdx + 1}" ht="${rIdx === 0 ? 24 : 20}" customHeight="1">${cellsXml}</row>`;
    })
    .join('');
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<sheetViews><sheetView workbookViewId="0"/></sheetViews>` +
    `<sheetFormatPr defaultRowHeight="18"/>` +
    `<cols>${colsXml}</cols>` +
    `<sheetData>${rowXml}</sheetData>` +
    `<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>` +
    `</worksheet>`
  );
}

async function appendSheetsToXlsxZipBytes(
  baseXlsxBytes: Uint8Array,
  extraSheets: Array<{ name: string; rows: unknown[][]; colWidths: number[] }>
): Promise<Uint8Array> {
  if (extraSheets.length === 0) return baseXlsxBytes;
  const zip = await JSZip.loadAsync(baseXlsxBytes);
  const workbookFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  const contentTypesFile = zip.file('[Content_Types].xml');
  if (!workbookFile || !relsFile || !contentTypesFile) return baseXlsxBytes;

  let workbookXml = await workbookFile.async('string');
  let relsXml = await relsFile.async('string');
  let contentTypesXml = await contentTypesFile.async('string');

  const usedNames = new Set<string>();
  const existingSheetNameRx = /<sheet\b[^>]*\bname="([^"]+)"/g;
  let snMatch: RegExpExecArray | null;
  while ((snMatch = existingSheetNameRx.exec(workbookXml)) !== null) {
    usedNames.add(snMatch[1]);
  }

  let maxSheetId = 0;
  const sheetIdRx = /\bsheetId="(\d+)"/g;
  let sidMatch: RegExpExecArray | null;
  while ((sidMatch = sheetIdRx.exec(workbookXml)) !== null) {
    maxSheetId = Math.max(maxSheetId, Number(sidMatch[1]) || 0);
  }

  let maxRidNum = 0;
  const ridRx = /\bId="rId(\d+)"/g;
  let ridMatch: RegExpExecArray | null;
  while ((ridMatch = ridRx.exec(relsXml)) !== null) {
    maxRidNum = Math.max(maxRidNum, Number(ridMatch[1]) || 0);
  }

  let maxSheetFileNum = 0;
  zip.forEach((path) => {
    const m = path.match(/^xl\/worksheets\/sheet(\d+)\.xml$/i);
    if (m) maxSheetFileNum = Math.max(maxSheetFileNum, Number(m[1]) || 0);
  });

  for (const extra of extraSheets) {
    const safeName = sanitizeUniqueExcelSheetName(extra.name, usedNames);
    maxSheetId += 1;
    maxRidNum += 1;
    maxSheetFileNum += 1;
    const sheetPath = `xl/worksheets/sheet${maxSheetFileNum}.xml`;
    const rId = `rId${maxRidNum}`;

    zip.file(sheetPath, buildInlineStrWorksheetXml(extra.rows, extra.colWidths));
    workbookXml = workbookXml.replace(
      '</sheets>',
      `<sheet name="${escapeXmlText(safeName)}" sheetId="${maxSheetId}" r:id="${rId}"/></sheets>`
    );
    relsXml = relsXml.replace(
      '</Relationships>',
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${maxSheetFileNum}.xml"/></Relationships>`
    );
    contentTypesXml = contentTypesXml.replace(
      '</Types>',
      `<Override PartName="/${sheetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`
    );
  }

  zip.file('xl/workbook.xml', workbookXml);
  zip.file('xl/_rels/workbook.xml.rels', relsXml);
  zip.file('[Content_Types].xml', contentTypesXml);
  return await zip.generateAsync({ type: 'uint8array' });
}

export async function build312CombinedWorkbookBytes(form: Nyukan312FormData): Promise<Uint8Array> {
  const isBatch = Boolean(form.batchPeople && form.batchPeople.length > 1);
  if (!isBatch || !form.batchPeople) {
    return await generate312SinglePersonBytes(form);
  }

  const besshi = build31BesshiSheetData(form);
  const distinctDates = new Set(
    form.batchPeople
      .map((p) => resolveIndividualTerminationDate(p, form))
      .filter(Boolean)
  );
  const customTpl = await getOfficialNyukanTemplateBuffer('3-1-2');

  if (customTpl) {
    const primaryBytes = await generate312SinglePersonBytes(form);
    return await appendSheetsToXlsxZipBytes(primaryBytes, [besshi]);
  }

  const usedSheetNames = new Set<string>(['参考様式第3-1-2号', besshi.name]);
  const primaryTerminationDisplay =
    distinctDates.size > 1
      ? ''
      : resolveIndividualTerminationDate(form.person, form) || form.terminationDate;

  const mainWb = buildBuiltin312Workbook({
    ...form,
    batchPeople: undefined,
    terminationDate: primaryTerminationDisplay,
    supportEndDate:
      distinctDates.size > 1 ? '' : form.supportEndDate || primaryTerminationDisplay,
  });
  const mainWs = mainWb.Sheets['参考様式第3-1-2号'];
  const mainRows = XLSX.utils.sheet_to_json<unknown[]>(mainWs, { header: 1, defval: '' });
  if (distinctDates.size > 1) {
    mainRows.forEach((row) => {
      for (let c = 0; c < row.length; c += 1) {
        if (String(row[c] || '').trim() === '雇用契約終了年月日' && c + 1 < row.length) {
          row[c + 1] = `別紙（3-1号）参照（全${form.batchPeople!.length}名・個別記載）`;
        }
        if (String(row[c] || '').trim() === '支援委託契約終了日' && c + 1 < row.length) {
          row[c + 1] = `別紙（3-1号）参照（全${form.batchPeople!.length}名・個別記載）`;
        }
      }
    });
  }

  const sheetsToBuild: Array<{
    name: string;
    rows: unknown[][];
    colWidths: number[];
  }> = [
    { name: '参考様式第3-1-2号', rows: mainRows, colWidths: [24, 36, 22, 36] },
    besshi,
  ];

  // When batch leavers have differing resignation dates, also include an individual 3-1-2 sheet per person
  if (distinctDates.size > 1) {
    form.batchPeople.forEach((p, idx) => {
      const indTermDate = resolveIndividualTerminationDate(p, form);
      const indSupportEndDate = String(p.supportEndDate || '').trim() || indTermDate;
      const indReasonCode = p.reasonCode || form.reasonCode;
      const indReasonCategory =
        p.reasonCode && /^02/.test(p.reasonCode) ? 'employer' : form.reasonCategory;
      const indWb = buildBuiltin312Workbook({
        ...form,
        person: p,
        batchPeople: undefined,
        terminationDate: indTermDate,
        supportEndDate: indSupportEndDate,
        reasonCode: indReasonCode,
        reasonCategory: indReasonCategory,
      });
      const indWs = indWb.Sheets['参考様式第3-1-2号'];
      const indRows = XLSX.utils.sheet_to_json<unknown[]>(indWs, { header: 1, defval: '' });
      const shortName = String(p.fullName || `対象者${idx + 1}`).replace(/\s+/g, ' ').trim();
      const sName = sanitizeUniqueExcelSheetName(`個別_${idx + 1}_${shortName}`, usedSheetNames);
      sheetsToBuild.push({
        name: sName,
        rows: indRows,
        colWidths: [24, 36, 22, 36],
      });
    });
  }

  return await buildExcelJsBufferFromAoaSheet(sheetsToBuild);
}

async function generate34SinglePersonBytes(
  form: Nyukan34FormData,
  personOverride?: NyukanPersonData
): Promise<Uint8Array> {
  const effectivePerson = personOverride || form.person;
  const effectiveOccDate = effectivePerson.resignationDate || form.occurrenceDate;
  const effectiveReasonCode = effectivePerson.reasonCode || form.reasonCode;
  const effectiveCategory = /^0[2-5]/.test(effectiveReasonCode || '') ? 'employer' : 'foreigner';

  const customTpl = await getOfficialNyukanTemplateBuffer('3-4');
  if (customTpl) {
    const patches = computeLabelBasedPatches(customTpl, '3-4', {
      person: effectivePerson,
      occurrenceDate: effectiveOccDate,
      submissionDate: form.submissionDate,
      reasonCode: effectiveReasonCode,
      reasonCategory: effectiveCategory,
      reasonDetailNote: form.reasonDetailNote,
      transferSupportMeasures: form.transferSupportMeasures,
      company: form.company,
      supportOrg: form.supportOrg,
    });
    return await applyPatchesToOfficialExcelTemplate(customTpl, patches);
  }

  const wbSheetJs = buildBuiltin34Workbook({
    ...form,
    person: effectivePerson,
    occurrenceDate: effectiveOccDate,
    reasonCode: effectiveReasonCode,
  });
  const ws = wbSheetJs.Sheets['参考様式第3-4号'];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  return await buildExcelJsBufferFromAoaSheet([
    { name: '参考様式第3-4号', rows, colWidths: [26, 42, 22, 36] },
  ]);
}

export async function exportNyukan312Excel(form: Nyukan312FormData): Promise<string> {
  const isBatch = Boolean(form.batchPeople && form.batchPeople.length > 1);
  if (isBatch && form.batchPeople) {
    const distinctDates = new Set(
      form.batchPeople
        .map((p) => resolveIndividualTerminationDate(p, form))
        .filter(Boolean)
    );
    const fileName = buildNyukanExportFileName(
      '参考様式第3-1-2号',
      form.company.companyName,
      `${form.batchPeople.length}名_別紙付`,
      distinctDates.size === 1 ? Array.from(distinctDates)[0] : ''
    );
    const combinedBytes = await build312CombinedWorkbookBytes(form);
    triggerUint8ArrayExcelDownload(combinedBytes, fileName);
    return fileName;
  }

  const fileName = buildNyukanExportFileName(
    '参考様式第3-1-2号',
    form.company.companyName,
    form.person.fullName,
    form.terminationDate || form.person.resignationDate
  );
  const bytes = await generate312SinglePersonBytes(form);
  triggerUint8ArrayExcelDownload(bytes, fileName);
  return fileName;
}

export function buildBuiltin34Workbook(form: Nyukan34FormData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const safeCardNo = sanitizeResidenceCardNumber(stripPlaceholderExampleValue(form.person.residenceCardNumber));
  const subDateStr = form.submissionDate ? formatJpDateFields(form.submissionDate) : '　　　年　　月　　日';
  const rows: unknown[][] = [
    ['参考様式第３－４号', '', '', '受入れ困難に係る届出書'],
    [
      '出入国在留管理庁長官 殿',
      '',
      `届出方法：${form.submissionMethod || '電子申請'}`,
      `届出日：${subDateStr}`,
    ],
    [''],
    ['① 受入れが困難となった特定技能外国人', '', '', ''],
    ['氏名（ローマ字）', stripPlaceholderExampleValue(form.person.fullName), '性別', /女/.test(form.person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'],
    ['生年月日', formatJpDateFields(form.person.birthDate), '国籍・地域', stripPlaceholderExampleValue(form.person.nationality)],
    ['住居地', stripPlaceholderExampleValue(form.person.address), '在留資格', stripPlaceholderExampleValue(form.person.visaStatus) || '特定技能1号'],
    ['在留カード番号', safeCardNo, '在留期限', formatJpDateFields(form.person.visaExpiry) || ''],
    ['特定産業分野', stripPlaceholderExampleValue(form.person.industry), '業務区分', stripPlaceholderExampleValue(form.person.jobCategory)],
    [''],
    ['② 受入れが困難となった事由等', '', '', ''],
    ['受入れ困難事由発生年月日', formatJpDateFields(form.occurrenceDate), '事由区分', form.reasonCode],
    ['受入れが困難となった理由', form.reasonDetailNote, '', ''],
    ['転職支援その他講じた措置', form.transferSupportMeasures, '', ''],
    [''],
    ['ｃ 登録支援機関（該当する場合）', '', '', ''],
    ['登録番号', form.supportOrg.registrationNumber || '', '法人番号（13桁）', form.supportOrg.corporateNumber || ''],
    ['機関の氏名又は名称', form.supportOrg.organizationName || '', '電話番号', form.supportOrg.phone || ''],
    ['郵便番号', form.supportOrg.postalCode || '', '機関の住所', form.supportOrg.address || ''],
    [''],
    ['③ 届出機関（特定技能所属機関）', '', '', ''],
    ['法人番号（13桁）', form.company.corporateNumber || '', '担当者', form.company.contactPerson || ''],
    ['機関の氏名又は名称', form.company.companyName || '', '電話番号', form.company.phone || ''],
    ['郵便番号', form.company.postalCode || '', '機関の住所', form.company.address || ''],
    [''],
    ['以上の記載内容は事実と相違ありません。', '', `作成年月日：${subDateStr}`, '届出機関署名：（手書き署名欄）'],
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 26 }, { wch: 42 }, { wch: 22 }, { wch: 36 }];
  XLSX.utils.book_append_sheet(wb, ws, '参考様式第3-4号');
  return wb;
}

export async function exportNyukan34Excel(form: Nyukan34FormData): Promise<string> {
  const isBatch = Boolean(form.batchPeople && form.batchPeople.length > 1);
  if (isBatch && form.batchPeople) {
    const distinctDates = new Set(
      form.batchPeople.map((p) => (p.resignationDate || form.occurrenceDate || '').trim()).filter(Boolean)
    );
    if (distinctDates.size > 1) {
      const zip = new JSZip();
      for (const p of form.batchPeople) {
        const bytes = await generate34SinglePersonBytes(form, p);
        const fName = buildNyukanExportFileName(
          '参考様式第3-4号',
          form.company.companyName,
          p.fullName,
          p.resignationDate || form.occurrenceDate
        );
        zip.file(fName, bytes);
      }
      const zipBytes = await zip.generateAsync({ type: 'uint8array' });
      const abbrComp = sanitizeFileNameToken(
        abbreviateCompanyKabushiki(form.company.companyName || ''),
        'Company'
      );
      const zipName = `参考様式第3-4号_${abbrComp}_${form.batchPeople.length}名_一括.zip`;
      triggerUint8ArrayZipDownload(zipBytes, zipName);
      return zipName;
    }
  }

  const fileName = buildNyukanExportFileName(
    '参考様式第3-4号',
    form.company.companyName,
    form.person.fullName,
    form.occurrenceDate || form.person.resignationDate
  );
  const bytes = await generate34SinglePersonBytes(form);
  triggerUint8ArrayExcelDownload(bytes, fileName);
  return fileName;
}

export async function exportNyukan312And34Bundle(
  form312: Nyukan312FormData,
  form34: Nyukan34FormData
): Promise<string[]> {
  const people = form312.batchPeople && form312.batchPeople.length > 1 ? form312.batchPeople : null;
  if (people) {
    const distinctDates = new Set(
      people.map((p) => resolveIndividualTerminationDate(p, form312)).filter(Boolean)
    );
    if (distinctDates.size > 1) {
      const zip = new JSZip();
      const fileNames: string[] = [];

      // Always include the unified 3-1-2 + 別紙（3-1号） workbook inside the bundle ZIP
      const combinedBytes = await build312CombinedWorkbookBytes(form312);
      const combinedName = buildNyukanExportFileName(
        '参考様式第3-1-2号',
        form312.company.companyName,
        `${people.length}名_別紙付`,
        ''
      );
      zip.file(combinedName, combinedBytes);
      fileNames.push(combinedName);

      for (const p of people) {
        const indTerm = resolveIndividualTerminationDate(p, form312);
        const bytes312 = await generate312SinglePersonBytes(form312, p);
        const f312 = buildNyukanExportFileName(
          '参考様式第3-1-2号',
          form312.company.companyName,
          p.fullName,
          indTerm
        );
        zip.file(f312, bytes312);
        fileNames.push(f312);

        const bytes34 = await generate34SinglePersonBytes(form34, p);
        const f34 = buildNyukanExportFileName(
          '参考様式第3-4号',
          form34.company.companyName,
          p.fullName,
          indTerm || form34.occurrenceDate
        );
        zip.file(f34, bytes34);
        fileNames.push(f34);
      }
      const zipBytes = await zip.generateAsync({ type: 'uint8array' });
      const abbrComp = sanitizeFileNameToken(
        abbreviateCompanyKabushiki(form312.company.companyName || ''),
        'Company'
      );
      const zipName = `参考様式第3-1-2号_第3-4号_${abbrComp}_${people.length}名_一括.zip`;
      triggerUint8ArrayZipDownload(zipBytes, zipName);
      return [zipName];
    }
  }

  const f1 = await exportNyukan312Excel(form312);
  const f2 = await exportNyukan34Excel(form34);
  return [f1, f2];
}

export async function exportNyukan311Excel(form: Nyukan311FormData): Promise<string> {
  const fileName = buildNyukanExportFileName(
    '参考様式第3-1-1号',
    form.company.companyName,
    form.person.fullName,
    form.changeDate
  );

  const customTpl = await getOfficialNyukanTemplateBuffer('3-1-1');
  if (customTpl) {
    const patches = computeLabelBasedPatches(customTpl, '3-1-1', {
      person: form.person,
      changeDate: form.changeDate,
      submissionDate: form.submissionDate,
      company: form.company,
      supportOrg: form.supportOrg,
    });
    const outBytes = await applyPatchesToOfficialExcelTemplate(customTpl, patches);
    triggerUint8ArrayExcelDownload(outBytes, fileName);
    return fileName;
  }

  const wb = buildBuiltin311Workbook(form);
  const ws = wb.Sheets['参考様式第3-1-1号'];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  const outBytes = await buildExcelJsBufferFromAoaSheet([
    { name: '参考様式第3-1-1号', rows, colWidths: [24, 36, 20, 36] },
  ]);
  triggerUint8ArrayExcelDownload(outBytes, fileName);
  return fileName;
}

function buildUnified16PreviewFromCanonical(form: Nyukan16BesshiFormData): Unified16BesshiPreviewModel {
  const { rows, dataStartIdx, dataEndIdx, confirmRowStartIdx, langLabel } = buildCanonical16BesshiGrid(form);
  const colWidthsPct = [5, 17, 19, 22, 24, 13];

  const previewRows: Unified16PreviewRow[] = rows.map((rowVals, rIdx) => {
    if (rIdx === 0) {
      return {
        rowIndex: rIdx,
        kind: 'header',
        cells: [
          { text: rowVals[0], colSpan: 2, rowSpan: 1, align: 'left', isTitle: true },
          { text: rowVals[2], colSpan: 4, rowSpan: 1, align: 'center', isTitle: true },
        ],
      };
    }
    if (rIdx === 1 || rIdx === 2) {
      return {
        rowIndex: rIdx,
        kind: 'header',
        cells: [
          { text: rowVals[0], colSpan: 1, rowSpan: 1, align: 'center', isMetaLabel: true },
          { text: rowVals[1], colSpan: 2, rowSpan: 1, align: 'left', isEmptyBordered: true },
          { text: rowVals[3], colSpan: 1, rowSpan: 1, align: 'center', isMetaLabel: true },
          { text: rowVals[4], colSpan: 2, rowSpan: 1, align: 'left', isEmptyBordered: true },
        ],
      };
    }
    if (rIdx === 3) {
      return {
        rowIndex: rIdx,
        kind: 'header',
        cells: [{ text: rowVals[0], colSpan: 6, rowSpan: 1, align: 'left', isSectionTitle: true }],
      };
    }
    if (rIdx === 4) {
      return {
        rowIndex: rIdx,
        kind: 'tableHeader',
        cells: rowVals.map((t) => ({ text: t, colSpan: 1, rowSpan: 1, align: 'center', isHeader: true })),
      };
    }
    if (rIdx >= dataStartIdx && rIdx <= dataEndIdx) {
      return {
        rowIndex: rIdx,
        kind: 'tableData',
        cells: rowVals.map((t, ci) => ({
          text: t,
          colSpan: 1,
          rowSpan: 1,
          align: ci === 0 || ci === 5 ? 'center' : 'left',
          isEmptyBordered: true,
        })),
      };
    }
    if (rIdx === dataEndIdx + 1) {
      return { rowIndex: rIdx, kind: 'spacer', cells: [] };
    }
    if (rIdx === confirmRowStartIdx) {
      return {
        rowIndex: rIdx,
        kind: 'confirmation',
        cells: [{ text: rowVals[0], colSpan: 6, rowSpan: 1, align: 'left', isConfirmation: true }],
      };
    }
    return {
      rowIndex: rIdx,
      kind: 'confirmation',
      cells: [
        { text: rowVals[0], colSpan: 3, rowSpan: 1, align: 'left', isConfirmation: true },
        { text: '', colSpan: 3, rowSpan: 1, align: 'left', isConfirmation: true },
      ],
    };
  });

  return {
    source: 'builtin-standard',
    colWidthsPct,
    totalCols: 6,
    rows: previewRows,
    bilingualLabel: langLabel,
  };
}

export async function extractUnified16BesshiPreviewModel(
  form: Nyukan16BesshiFormData
): Promise<Unified16BesshiPreviewModel> {
  const customTpl = await getOfficialNyukanTemplateBuffer('1-6-besshi');
  if (!customTpl) {
    return buildUnified16PreviewFromCanonical(form);
  }

  const plan = computeLabelBasedPatchesWithPlan(customTpl, '1-6-besshi', {
    person: {
      fullName: form.personName,
      gender: '',
      birthDate: '',
      nationality: form.nationality,
      residenceCardNumber: '',
      industry: '',
      jobCategory: '',
    },
    workplaces: form.workplaces,
    company: { companyName: form.companyName },
    bilingualLang: form.bilingualLang,
  });

  const fitToHeight = form.workplaces.length > 26 ? 0 : 1;
  const patchedBytes = await applyPatchesToOfficialExcelTemplate(customTpl, plan.patches, {
    hideRows1BasedBySheet: plan.hideRows1BasedBySheet,
    pageOrientation: 'portrait',
    fitToHeight,
  });

  const wb = XLSX.read(patchedBytes, { type: 'array', cellDates: false });
  const sheetName = wb.SheetNames[0];
  const ws = sheetName ? wb.Sheets[sheetName] : undefined;
  if (!ws || !ws['!ref']) {
    return buildUnified16PreviewFromCanonical(form);
  }

  const range = XLSX.utils.decode_range(ws['!ref']);
  const merges = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
  const meta = plan.besshiMetaBySheet[sheetName];
  const hiddenSet = new Set<number>((plan.hideRows1BasedBySheet[sheetName] || []).map((r1) => r1 - 1));
  const langMeta = BILINGUAL_LANG_OPTIONS.find((o) => o.code === form.bilingualLang);

  // Compute effective max column that actually contains text or merges on visible rows
  let maxCol = range.s.c;
  for (let r = range.s.r; r <= range.e.r; r += 1) {
    if (hiddenSet.has(r)) continue;
    for (let c = range.s.c; c <= range.e.c; c += 1) {
      if (readCellText(ws, r, c)) {
        if (c > maxCol) maxCol = c;
        const m = merges.find((mg) => r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c);
        if (m && m.e.c > maxCol) maxCol = m.e.c;
      }
    }
  }
  const totalCols = Math.max(1, maxCol - range.s.c + 1);
  const rawCols = Array.isArray(ws['!cols']) ? ws['!cols'] : [];
  const rawWidths = Array.from({ length: totalCols }, (_, i) => {
    const info = rawCols[range.s.c + i] as { wch?: number; wpx?: number } | undefined;
    if (info?.wch && info.wch > 0) return info.wch;
    if (info?.wpx && info.wpx > 0) return info.wpx / 7;
    return 12;
  });
  const widthSum = rawWidths.reduce((s, v) => s + v, 0) || totalCols * 12;
  const colWidthsPct = rawWidths.map((w) => Math.max(2, Math.round((w / widthSum) * 100)));
  const pctDiff = 100 - colWidthsPct.reduce((s, v) => s + v, 0);
  if (pctDiff !== 0 && colWidthsPct.length > 0) {
    let maxIdx = 0;
    for (let i = 1; i < colWidthsPct.length; i += 1) {
      if (colWidthsPct[i] > colWidthsPct[maxIdx]) maxIdx = i;
    }
    colWidthsPct[maxIdx] = Math.max(4, colWidthsPct[maxIdx] + pctDiff);
  }

  const visibleRowIndices: number[] = [];
  for (let r = range.s.r; r <= range.e.r; r += 1) {
    if (hiddenSet.has(r)) continue;
    let rowJoined = '';
    for (let c = range.s.c; c <= maxCol; c += 1) {
      const t = readCellText(ws, r, c);
      if (t) rowJoined += ` ${t}`;
    }
    if ((/記載要領/.test(rowJoined) || /（注）本書中/.test(rowJoined)) && r > (meta?.headerRow ?? 5)) {
      break;
    }
    visibleRowIndices.push(r);
  }

  const visibleRowSet = new Set(visibleRowIndices);
  const covered = new Set<string>();
  const rows: Unified16PreviewRow[] = [];

  for (const r of visibleRowIndices) {
    const headerStart = meta?.headerRow ?? -1;
    const headerEnd = meta ? (meta.hasSubheader ? meta.headerRow + 1 : meta.headerRow) : -1;
    const tableEnd = meta?.tableEnd ?? -1;

    let kind: Unified16PreviewRow['kind'] = 'header';
    if (headerStart >= 0 && r >= headerStart && r <= headerEnd) kind = 'tableHeader';
    else if (headerStart >= 0 && r > headerEnd && r <= tableEnd) kind = 'tableData';
    else if (tableEnd >= 0 && r > tableEnd) kind = 'confirmation';

    const rowCells: Unified16PreviewRowCell[] = [];
    let hasAnyTextInRow = false;

    for (let c = range.s.c; c <= maxCol; c += 1) {
      const key = `${r}:${c}`;
      if (covered.has(key)) continue;

      const m = merges.find((mg) => r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c);
      const anchorR = m ? m.s.r : r;
      const anchorC = m ? m.s.c : c;
      const colSpan = m ? Math.min(maxCol, m.e.c) - c + 1 : 1;

      let rowSpan = 1;
      if (m && m.e.r > r) {
        for (let rr = r + 1; rr <= m.e.r; rr += 1) {
          if (visibleRowSet.has(rr)) rowSpan += 1;
        }
      }

      if (m) {
        for (let rr = r; rr <= m.e.r; rr += 1) {
          for (let cc = c; cc <= Math.min(maxCol, m.e.c); cc += 1) {
            covered.add(`${rr}:${cc}`);
          }
        }
      } else {
        covered.add(key);
      }

      const addr = XLSX.utils.encode_cell({ r: anchorR, c: anchorC });
      const cellObj = ws[addr] as XLSX.CellObject | undefined;
      const rawTxt = cellObj ? String(cellObj.w ?? cellObj.v ?? '').trim() : '';
      if (rawTxt) hasAnyTextInRow = true;

      const isTitle = kind === 'header' && /参考様式|雇用条件書|就業の場所の一覧/.test(rawTxt);
      const isMetaLabel =
        kind === 'header' && /^(?:受入機関|企業名|氏名|特定技能外国人|国籍|対訳言語)/.test(rawTxt);
      const isTableCell = kind === 'tableHeader' || kind === 'tableData';

      rowCells.push({
        text: rawTxt,
        colSpan,
        rowSpan,
        align:
          kind === 'tableHeader' || (kind === 'tableData' && c === range.s.c) || isMetaLabel
            ? 'center'
            : 'left',
        isHeader: kind === 'tableHeader',
        isMetaLabel,
        isTitle,
        isSectionTitle: kind === 'header' && /Ⅱ\s*[\.．]/.test(rawTxt),
        isConfirmation: kind === 'confirmation',
        isEmptyBordered: isTableCell || (kind === 'header' && !isTitle && colWidthsPct.length > 0),
      });
    }

    if (!hasAnyTextInRow && kind !== 'tableData') {
      rows.push({ rowIndex: r, kind: 'spacer', cells: [] });
    } else if (rowCells.length > 0) {
      rows.push({ rowIndex: r, kind, cells: rowCells });
    }
  }

  return {
    source: 'uploaded-template',
    colWidthsPct,
    totalCols,
    rows,
    bilingualLabel: langMeta?.label || form.bilingualLang,
  };
}

export async function exportNyukan16BesshiExcel(form: Nyukan16BesshiFormData): Promise<string> {
  const fileName = buildNyukanExportFileName(
    '参考様式第1-6号別紙',
    form.companyName,
    form.personName,
    form.eventDate
  );
  const fitToHeight = form.workplaces.length > 26 ? 0 : 1;

  const customTpl = await getOfficialNyukanTemplateBuffer('1-6-besshi');
  if (customTpl) {
    const plan = computeLabelBasedPatchesWithPlan(customTpl, '1-6-besshi', {
      person: {
        fullName: form.personName,
        gender: '',
        birthDate: '',
        nationality: form.nationality,
        residenceCardNumber: '',
        industry: '',
        jobCategory: '',
      },
      workplaces: form.workplaces,
      company: { companyName: form.companyName },
      bilingualLang: form.bilingualLang,
    });
    const outBytes = await applyPatchesToOfficialExcelTemplate(customTpl, plan.patches, {
      hideRows1BasedBySheet: plan.hideRows1BasedBySheet,
      pageOrientation: 'portrait',
      fitToHeight,
    });
    triggerUint8ArrayExcelDownload(outBytes, fileName);
    return fileName;
  }

  const outBytes = await buildBuiltin16BesshiOoxmlBytes(form);
  triggerUint8ArrayExcelDownload(outBytes, fileName);
  return fileName;
}
