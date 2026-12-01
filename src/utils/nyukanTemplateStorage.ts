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
import { BILINGUAL_LANG_OPTIONS } from './nyukanHelpers';
import {
  formatDateWareki,
  getJstTodayYmd,
  sanitizeResidenceCardNumber,
  toWarekiParts,
} from './resignationHelpers';

const IDB_NAME = 'tokutei_crm_nyukan_tpl_idb';
const IDB_VERSION = 1;
const IDB_STORE = 'nyukan_templates';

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
}

export interface Nyukan312FormData {
  person: NyukanPersonData;
  batchPeople?: NyukanPersonData[]; // When exporting 3-1号別紙 for multiple leavers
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
  if (!isIdbAvailable()) return null;
  let db: IDBDatabase | null = null;
  try {
    db = await openTemplateDb();
    return await new Promise<ArrayBuffer | null>((resolve) => {
      const tx = db!.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(type);
      req.onsuccess = () => {
        const res = req.result as { buffer?: ArrayBuffer } | undefined;
        resolve(res?.buffer instanceof ArrayBuffer ? res.buffer : null);
      };
      req.onerror = () => resolve(null);
    });
  } catch {
    return null;
  } finally {
    if (db) db.close();
  }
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
  return formatDateWareki(s, 'spaced');
}

export interface ExcelCellPatch {
  sheetName: string;
  r: number; // 0-indexed
  c: number; // 0-indexed
  value: string;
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
  /^(?:氏名|氏\s*名（ローマ字）|性別|生年月日|国籍・地域|国籍|住居地|居住地|現住所|在留カード番号|在留資格|在留期間|在留期限|特定産業分野|業務区分|法人番号|機関の氏名又は名称|郵便番号|機関の住所|住所|電話番号|担当者|登録番号|雇用契約終了年月日|支援委託契約|受入れ困難事由発生年月日|変更年月日|契約終了事由)/;

function findValueTargetAnchor(
  ws: XLSX.WorkSheet,
  resolveAnchor: (r: number, c: number) => { r: number; c: number },
  labelR: number,
  labelC: number,
  maxRow: number,
  maxCol: number
): { r: number; c: number } | null {
  const labelAnchor = resolveAnchor(labelR, labelC);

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

/**
 * Label-based scanner: finds cells matching Nyukan labels regardless of exact row/col numbers
 * and maps values into adjacent boxes. Distinguishes ③ 届出機関 vs c 登録支援機関 sections.
 */
export function computeLabelBasedPatches(
  templateBuffer: ArrayBuffer,
  formType: NyukanTemplateType,
  data: {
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
  }
): ExcelCellPatch[] {
  const wb = XLSX.read(templateBuffer, { type: 'array', cellDates: false });
  const patches: ExcelCellPatch[] = [];
  const usedTargets = new Set<string>();

  const pushPatch = (sheetName: string, r: number, c: number, value: string) => {
    if (!value) return;
    const key = `${sheetName}::${r}::${c}`;
    if (usedTargets.has(key)) return;
    usedTargets.add(key);
    patches.push({ sheetName, r, c, value });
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
    const parts = toWarekiParts(rawYmd);
    if (!parts) return;
    const labelAnchor = resolveAnchor(labelR, labelC);
    const anchorsRight: Array<{ r: number; c: number; text: string }> = [];
    const seen = new Set<string>();

    for (let c = labelC + 1; c <= Math.min(maxCol, labelC + 18); c += 1) {
      const a = resolveAnchor(labelR, c);
      if (a.r === labelAnchor.r && a.c === labelAnchor.c) continue;
      const k = `${a.r}::${a.c}`;
      if (seen.has(k)) continue;
      seen.add(k);
      const txt = readCellText(ws, a.r, a.c);
      if (txt && KNOWN_LABEL_RX.test(txt)) break;
      anchorsRight.push({ ...a, text: txt });
      if (anchorsRight.length >= 8) break;
    }

    const yearIdx = anchorsRight.findIndex((x) => /年/.test(x.text) && !/月/.test(x.text));
    const monthIdx = anchorsRight.findIndex((x) => /月/.test(x.text) && !/日/.test(x.text));
    const dayIdx = anchorsRight.findIndex((x) => /日/.test(x.text) && !/月/.test(x.text));

    if (yearIdx >= 0 && monthIdx >= 0 && dayIdx >= 0) {
      const eraCellBefore = yearIdx > 0 ? anchorsRight[yearIdx - 1] : null;
      const yearCell = anchorsRight[yearIdx];
      if (eraCellBefore && /(?:令和|平成|昭和|元号)/.test(eraCellBefore.text)) {
        pushPatch(sheetName, eraCellBefore.r, eraCellBefore.c, parts.era);
        pushPatch(sheetName, yearCell.r, yearCell.c, `${parts.eraYearStr} 年`);
      } else if (/(?:令和|平成|昭和)/.test(yearCell.text)) {
        pushPatch(sheetName, yearCell.r, yearCell.c, `${parts.era} ${parts.eraYearStr} 年`);
      } else {
        pushPatch(sheetName, yearCell.r, yearCell.c, `${parts.era}${parts.eraYearStr}年`);
      }
      pushPatch(sheetName, anchorsRight[monthIdx].r, anchorsRight[monthIdx].c, `${parts.month} 月`);
      pushPatch(sheetName, anchorsRight[dayIdx].r, anchorsRight[dayIdx].c, `${parts.day} 日`);
      return;
    }

    const target = findValueTargetAnchor(ws, resolveAnchor, labelR, labelC, maxRow, maxCol);
    if (target) {
      pushPatch(sheetName, target.r, target.c, formatJpDateFields(rawYmd));
    }
  };

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) continue;
    const range = XLSX.utils.decode_range(ws['!ref']);
    const resolveAnchor = buildMergeResolver(ws);

    let section: 'person' | 'support' | 'company' = 'person';

    // Section markers scan + label scan top-to-bottom
    for (let r = range.s.r; r <= range.e.r; r += 1) {
      const rowTexts: string[] = [];
      for (let c = range.s.c; c <= range.e.c; c += 1) {
        const txt = readCellText(ws, r, c);
        if (txt) rowTexts.push(txt);
      }
      const rowJoined = rowTexts.join(' ');
      if (/登録支援機関|c\s*登録支援|（c）|ｃ\s*委託契約/.test(rowJoined)) {
        section = 'support';
      } else if (/③\s*届出機関|届出機関の氏名|特定技能所属機関の欄|受入機関/.test(rowJoined)) {
        section = 'company';
      }

      for (let c = range.s.c; c <= range.e.c; c += 1) {
        const anchor = resolveAnchor(r, c);
        if (anchor.r !== r || anchor.c !== c) continue;
        const cellText = readCellText(ws, r, c);
        if (!cellText) continue;

        // Top submission date (届出日) if present in header area
        if (/^(?:届出日|作成日|提出日)/.test(cellText)) {
          patchDateTarget(
            sheetName,
            ws,
            resolveAnchor,
            r,
            c,
            range.e.r,
            range.e.c,
            data.submissionDate || getJstTodayYmd()
          );
          continue;
        }

        // Checkboxes (☐ -> ☑)
        if (/[☐□]/.test(cellText)) {
          let shouldCheck = false;
          if (formType === '3-1-2') {
            if (
              /特定技能雇用契約の終了|Ａ\s*契約の終了|A\s*契約の終了|[☐□]\s*[１1][\s.．、]*特定技能雇用契約/.test(
                cellText
              )
            ) {
              shouldCheck = true;
            }
            if (
              data.reasonCategory !== 'employer' &&
              /外国人の都合による終了|外国人本人の都合/.test(cellText)
            ) {
              shouldCheck = true;
            }
            if (
              data.reasonCategory === 'employer' &&
              /受入機関.*都合|特定技能所属機関.*都合/.test(cellText)
            ) {
              shouldCheck = true;
            }
            const rc = data.reasonCode || '10.自己都合退職';
            const rcNum = rc.match(/^(\d{2})/)?.[1];
            const rcKeyword = rc.replace(/^\d+\.?/, '').replace(/（.*）$/, '').trim();
            if (
              (rcNum && new RegExp(`(?:^|\\D)${rcNum}[\\.．\\s]`).test(cellText)) ||
              (rcKeyword && cellText.includes(rcKeyword))
            ) {
              shouldCheck = true;
            }
          } else if (formType === '3-1-1') {
            if (/II\s*[\.．]?\s*就業の場所|Ⅱ\s*[\.．]?\s*就業の場所|^就業の場所$/.test(cellText)) {
              shouldCheck = true;
            }
          }
          if (shouldCheck) {
            pushPatch(sheetName, r, c, cellText.replace(/[☐□]/g, '☑'));
            continue;
          }
        }

        // Gender inline checkboxes or text
        const target = findValueTargetAnchor(ws, resolveAnchor, r, c, range.e.r, range.e.c);
        if (!target) continue;

        const person = data.person;
        const comp = data.company;
        const sup = data.supportOrg;
        const safeCardNo = sanitizeResidenceCardNumber(person?.residenceCardNumber);

        if (person && section === 'person') {
          if (/氏名（ローマ字）|^氏\s*名$/.test(cellText)) {
            pushPatch(sheetName, target.r, target.c, person.fullName);
          } else if (/^性\s*別$/.test(cellText)) {
            const gLabel = /女/.test(person.gender) ? '女' : /男/.test(person.gender) ? '男' : person.gender;
            const curVal = readCellText(ws, target.r, target.c);
            if (curVal.includes('男') && curVal.includes('女')) {
              pushPatch(
                sheetName,
                target.r,
                target.c,
                /女/.test(gLabel) ? curVal.replace(/[☐□]?\s*女/, '☑ 女') : curVal.replace(/[☐□]?\s*男/, '☑ 男')
              );
            } else if (gLabel) {
              pushPatch(sheetName, target.r, target.c, gLabel);
            }
          } else if (/生年月日/.test(cellText)) {
            patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, person.birthDate);
          } else if (/国籍・地域|^国\s*籍$/.test(cellText)) {
            pushPatch(sheetName, target.r, target.c, person.nationality);
          } else if (/住居地|居住地|^現住所$/.test(cellText)) {
            if (person.address) {
              pushPatch(sheetName, target.r, target.c, person.address);
            }
          } else if (/在留カード番号/.test(cellText)) {
            if (safeCardNo) {
              pushPatch(sheetName, target.r, target.c, safeCardNo);
            }
          } else if (/^在留資格$/.test(cellText) || /\(\d\)\s*在留資格/.test(cellText)) {
            pushPatch(sheetName, target.r, target.c, person.visaStatus || '特定技能1号');
          } else if (/^在留期間$/.test(cellText) || /\(\d\)\s*在留期間/.test(cellText)) {
            if (person.visaPeriod) {
              pushPatch(sheetName, target.r, target.c, person.visaPeriod);
            } else if (person.visaExpiry) {
              patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, person.visaExpiry);
            }
          } else if (/在留期限|在留期間の満了日/.test(cellText) && person.visaExpiry) {
            patchDateTarget(sheetName, ws, resolveAnchor, r, c, range.e.r, range.e.c, person.visaExpiry);
          } else if (/特定産業分野/.test(cellText)) {
            pushPatch(sheetName, target.r, target.c, person.industry);
          } else if (/業務区分/.test(cellText)) {
            pushPatch(sheetName, target.r, target.c, person.jobCategory);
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
        } else if (/受入れ困難事由発生年月日|事由発生年月日/.test(cellText) && (data.occurrenceDate || data.terminationDate)) {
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
        } else if (/受入れが困難となった理由|困難となった理由|具体的理由/.test(cellText) && data.reasonDetailNote) {
          pushPatch(sheetName, target.r, target.c, data.reasonDetailNote);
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
            pushPatch(sheetName, target.r, target.c, sup.corporateNumber);
          } else if (/機関の氏名又は名称|名称/.test(cellText) && sup.organizationName) {
            pushPatch(sheetName, target.r, target.c, sup.organizationName);
          } else if (/郵便番号/.test(cellText) && sup.postalCode) {
            pushPatch(sheetName, target.r, target.c, sup.postalCode);
          } else if (/機関の住所|所在地|^住所/.test(cellText) && sup.address) {
            pushPatch(sheetName, target.r, target.c, sup.address);
          } else if (/電話番号|連絡先/.test(cellText) && sup.phone) {
            pushPatch(sheetName, target.r, target.c, sup.phone);
          }
        } else if (comp && (section === 'company' || section === 'person')) {
          if (/法人番号/.test(cellText) && comp.corporateNumber) {
            pushPatch(sheetName, target.r, target.c, comp.corporateNumber);
          } else if (/機関の氏名又は名称|届出機関名/.test(cellText) && comp.companyName) {
            pushPatch(sheetName, target.r, target.c, comp.companyName);
          } else if (/郵便番号/.test(cellText) && comp.postalCode) {
            pushPatch(sheetName, target.r, target.c, comp.postalCode);
          } else if (/機関の住所|住所（本店）|^住所/.test(cellText) && comp.address) {
            pushPatch(sheetName, target.r, target.c, comp.address);
          } else if (/担当者/.test(cellText) && comp.contactPerson) {
            pushPatch(sheetName, target.r, target.c, comp.contactPerson);
          } else if (/電話番号|連絡先/.test(cellText) && comp.phone) {
            pushPatch(sheetName, target.r, target.c, comp.phone);
          }
        }
      }
    }

    // Table fill: 3-1号別紙 (batchPeople)
    if (formType === '3-1-besshi' && data.batchPeople && data.batchPeople.length > 0) {
      let headerRow = -1;
      let nameCol = -1;
      let genderCol = -1;
      let birthCol = -1;
      let natCol = -1;
      let cardCol = -1;
      let indCol = -1;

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
          if (nameCol >= 0) pushPatch(sheetName, rowIdx, nameCol, p.fullName);
          if (genderCol >= 0) pushPatch(sheetName, rowIdx, genderCol, p.gender);
          if (birthCol >= 0) pushPatch(sheetName, rowIdx, birthCol, formatJpDateFields(p.birthDate));
          if (natCol >= 0) pushPatch(sheetName, rowIdx, natCol, p.nationality);
          if (cardCol >= 0) pushPatch(sheetName, rowIdx, cardCol, p.residenceCardNumber);
          if (indCol >= 0) pushPatch(sheetName, rowIdx, indCol, p.industry);
        });
      }
    }

    // Table fill: 1-6号別紙 (Ⅱ. 就業の場所の一覧)
    if (formType === '1-6-besshi' && data.workplaces && data.workplaces.length > 0) {
      let headerRow = -1;
      let storeCol = -1;
      let addrCol = -1;

      for (let r = range.s.r; r <= range.e.r; r += 1) {
        let fStore = -1;
        let fAddr = -1;
        for (let c = range.s.c; c <= range.e.c; c += 1) {
          const txt = readCellText(ws, r, c);
          if (/事業所の名称|営業所の名称|店舗名/.test(txt)) fStore = c;
          if (/所在地|住所/.test(txt)) fAddr = c;
        }
        if (fStore >= 0 && fAddr >= 0) {
          headerRow = r;
          storeCol = fStore;
          addrCol = fAddr;
          break;
        }
      }

      if (headerRow >= 0) {
        data.workplaces.forEach((wp, idx) => {
          const rowIdx = headerRow + 1 + idx;
          if (rowIdx > range.e.r) return;
          const bilingualStore = wp.storeNameTranslated
            ? `${wp.storeNameJa}\n(${wp.storeNameTranslated})`
            : wp.storeNameJa;
          const bilingualAddr = wp.addressTranslated
            ? `${wp.addressJa}\n(${wp.addressTranslated})`
            : wp.addressJa;
          if (storeCol >= 0) pushPatch(sheetName, rowIdx, storeCol, bilingualStore);
          if (addrCol >= 0) pushPatch(sheetName, rowIdx, addrCol, bilingualAddr);
        });
      }
    }
  }

  return patches;
}

function patchCellInWorksheetXml(xml: string, cellRef: string, rowNumber1Based: number, value: string): string {
  const safeVal = escapeXmlText(value);
  const inlineCellTag = (styleAttr: string) =>
    `<c r="${cellRef}"${styleAttr} t="inlineStr"><is><t xml:space="preserve">${safeVal}</t></is></c>`;

  // Replace existing <c r="CELL"...>...</c> or self-closing <c r="CELL".../>
  const existingCellRx = new RegExp(
    `<c\\b[^>]*\\br="${cellRef}"([^>]*)(?:/>|>[\\s\\S]*?</c>)`
  );
  const existingMatch = xml.match(existingCellRx);
  if (existingMatch) {
    const attrString = existingMatch[1] || '';
    const styleMatch = attrString.match(/\bs="[^"]*"/);
    const styleAttr = styleMatch ? ` ${styleMatch[0]}` : '';
    return xml.replace(existingCellRx, inlineCellTag(styleAttr));
  }

  // Insert inside existing <row r="N"...>...</row>
  const rowRx = new RegExp(`(<row\\b[^>]*\\br="${rowNumber1Based}"[^>]*>)([\\s\\S]*?)(</row>)`);
  const rowMatch = xml.match(rowRx);
  if (rowMatch) {
    const targetColIdx = lettersToColIndex(cellRef.replace(/\d+$/, ''));
    const inner = rowMatch[2];
    const newCell = inlineCellTag('');
    // Insert at sorted column position
    const cellRegex = /<c\b[^>]*\br="([A-Z]+)\d+"[^>]*(?:\/>|>[\s\S]*?<\/c>)/g;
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
    const newRow = `<row r="${rowNumber1Based}">${inlineCellTag('')}</row>`;
    return xml.slice(0, idx) + newRow + xml.slice(idx);
  }
  return xml;
}

export async function applyPatchesToOfficialExcelTemplate(
  templateBuffer: ArrayBuffer,
  patches: ExcelCellPatch[]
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

  for (const [sheetPath, sheetPatches] of patchesByPath.entries()) {
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;
    let xml = await sheetFile.async('string');
    for (const p of sheetPatches) {
      const cellRef = `${colIndexToLetters(p.c)}${p.r + 1}`;
      xml = patchCellInWorksheetXml(xml, cellRef, p.r + 1, p.value);
    }
    zip.file(sheetPath, xml);
  }

  return await zip.generateAsync({ type: 'uint8array' });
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
  const safeCardNo = sanitizeResidenceCardNumber(form.person.residenceCardNumber);
  const subDateWareki = formatJpDateFields(form.submissionDate || getJstTodayYmd());

  const rows: unknown[][] = [
    ['参考様式第３－１－２号', '', '', '特定技能雇用契約の終了に係る届出書'],
    [
      '出入国在留管理庁長官 殿',
      '',
      `届出方法：${form.submissionMethod || '電子申請'}`,
      `届出日：${subDateWareki}`,
    ],
    [''],
    ['① 届出の対象となる特定技能外国人', '', '', ''],
    ['氏名（ローマ字）', form.person.fullName, '性別', /女/.test(form.person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'],
    ['生年月日', formatJpDateFields(form.person.birthDate), '国籍・地域', form.person.nationality],
    ['住居地', form.person.address || '', '在留資格', form.person.visaStatus || '特定技能1号'],
    ['在留カード番号', safeCardNo, '在留期間（満了日）', formatJpDateFields(form.person.visaExpiry) || form.person.visaPeriod || ''],
    ['特定産業分野', form.person.industry, '業務区分', form.person.jobCategory],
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
    ['以上の記載内容は事実と相違ありません。', '', '届出機関署名', '（手書き署名欄）'],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 24 }, { wch: 36 }, { wch: 22 }, { wch: 36 }];
  XLSX.utils.book_append_sheet(wb, ws, '参考様式第3-1-2号');

  if (form.batchPeople && form.batchPeople.length > 1) {
    const besshiRows: unknown[][] = [
      ['参考様式第３－１号（別紙）', '届出対象となる特定技能外国人の一覧'],
      [''],
      ['No.', '氏名（ローマ字）', '性別', '生年月日', '国籍・地域', '在留カード番号', '特定産業分野', '業務区分'],
      ...form.batchPeople.map((p, idx) => [
        idx + 1,
        p.fullName,
        p.gender,
        formatJpDateFields(p.birthDate),
        p.nationality,
        sanitizeResidenceCardNumber(p.residenceCardNumber),
        p.industry,
        p.jobCategory,
      ]),
    ];
    const wsBesshi = XLSX.utils.aoa_to_sheet(besshiRows);
    wsBesshi['!cols'] = [
      { wch: 6 },
      { wch: 28 },
      { wch: 8 },
      { wch: 18 },
      { wch: 14 },
      { wch: 18 },
      { wch: 18 },
      { wch: 22 },
    ];
    XLSX.utils.book_append_sheet(wb, wsBesshi, '参考様式第3-1号別紙');
  }

  return wb;
}

export function buildBuiltin311Workbook(form: Nyukan311FormData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const safeCardNo = sanitizeResidenceCardNumber(form.person.residenceCardNumber);
  const subDateWareki = formatJpDateFields(form.submissionDate || getJstTodayYmd());
  const rows: unknown[][] = [
    ['参考様式第３－１－１号', '', '', '特定技能雇用契約の変更に係る届出書'],
    ['出入国在留管理庁長官 殿', '', '', `届出日：${subDateWareki}`],
    [''],
    ['① 届出の対象となる特定技能外国人', '', '', ''],
    ['氏名（ローマ字）', form.person.fullName, '性別', /女/.test(form.person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'],
    ['生年月日', formatJpDateFields(form.person.birthDate), '国籍・地域', form.person.nationality],
    ['住居地', form.person.address || '', '在留資格', form.person.visaStatus || '特定技能1号'],
    ['在留カード番号', safeCardNo, '特定産業分野', form.person.industry],
    ['業務区分', form.person.jobCategory, '', ''],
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
    ['以上の記載内容は事実と相違ありません。', '', '届出機関署名', '（手書き署名欄）'],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 24 }, { wch: 36 }, { wch: 20 }, { wch: 36 }];
  XLSX.utils.book_append_sheet(wb, ws, '参考様式第3-1-1号');
  return wb;
}

export function buildBuiltin16BesshiWorkbook(form: Nyukan16BesshiFormData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const langMeta = BILINGUAL_LANG_OPTIONS.find((o) => o.code === form.bilingualLang);
  const translatedHeader = langMeta?.nativeTitle || 'List of Workplaces';

  const rows: unknown[][] = [
    ['参考様式第１－６号（別紙）', '', '', `雇用条件書（別紙） / ${translatedHeader}`],
    ['受入機関（企業名）', form.companyName, '特定技能外国人氏名', form.personName],
    ['国籍・地域', form.nationality, '対訳言語', langMeta?.label || form.bilingualLang],
    [''],
    ['Ⅱ．就業の場所の一覧', '', '', ''],
    [
      'No.',
      '事業所の名称（日本語）',
      '事業所の名称（母国語対訳）',
      '所在地（日本語）',
      '所在地（母国語対訳）',
    ],
    ...form.workplaces.map((wp, idx) => [
      idx + 1,
      wp.storeNameJa,
      wp.storeNameTranslated,
      wp.addressJa,
      wp.addressTranslated,
    ]),
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [
    { wch: 6 },
    { wch: 32 },
    { wch: 34 },
    { wch: 42 },
    { wch: 44 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, '1-6別紙_就業の場所');
  return wb;
}

export async function exportNyukan312Excel(form: Nyukan312FormData): Promise<string> {
  const isBatch = Boolean(form.batchPeople && form.batchPeople.length > 1);
  const safeName = (isBatch ? `${form.company.companyName || 'Company'}_${form.batchPeople!.length}名` : form.person.fullName || 'Candidate')
    .replace(/[\\/:*?"<>|\s]+/g, '_');
  const fileName = `参考様式第3-1-2号_${safeName}.xlsx`;

  const customTpl = await getOfficialNyukanTemplateBuffer('3-1-2');
  if (customTpl) {
    const patches = computeLabelBasedPatches(customTpl, '3-1-2', {
      person: form.person,
      terminationDate: form.terminationDate,
      supportEndDate: form.supportEndDate,
      submissionDate: form.submissionDate,
      reasonCode: form.reasonCode,
      reasonCategory: form.reasonCategory,
      reasonDetailNote: form.reasonDetailNote,
      company: form.company,
      supportOrg: form.supportOrg,
    });
    const outBytes = await applyPatchesToOfficialExcelTemplate(customTpl, patches);
    triggerUint8ArrayExcelDownload(outBytes, fileName);

    if (isBatch && form.batchPeople) {
      const besshiTpl = await getOfficialNyukanTemplateBuffer('3-1-besshi');
      if (besshiTpl) {
        const besshiPatches = computeLabelBasedPatches(besshiTpl, '3-1-besshi', {
          batchPeople: form.batchPeople,
          company: form.company,
          supportOrg: form.supportOrg,
        });
        const besshiBytes = await applyPatchesToOfficialExcelTemplate(besshiTpl, besshiPatches);
        triggerUint8ArrayExcelDownload(besshiBytes, `参考様式第3-1号別紙_${safeName}.xlsx`);
      } else {
        const wbB = XLSX.utils.book_new();
        const wsB = XLSX.utils.aoa_to_sheet([
          ['参考様式第３－１号（別紙）', '届出対象となる特定技能外国人の一覧'],
          ['No.', '氏名（ローマ字）', '性別', '生年月日', '国籍・地域', '在留カード番号', '特定産業分野', '業務区分'],
          ...form.batchPeople.map((p, idx) => [
            idx + 1,
            p.fullName,
            p.gender,
            formatJpDateFields(p.birthDate),
            p.nationality,
            sanitizeResidenceCardNumber(p.residenceCardNumber),
            p.industry,
            p.jobCategory,
          ]),
        ]);
        XLSX.utils.book_append_sheet(wbB, wsB, '参考様式第3-1号別紙');
        XLSX.writeFile(wbB, `参考様式第3-1号別紙_${safeName}.xlsx`);
      }
    }
    return fileName;
  }

  const wb = buildBuiltin312Workbook(form);
  XLSX.writeFile(wb, fileName);
  return fileName;
}

export function buildBuiltin34Workbook(form: Nyukan34FormData): XLSX.WorkBook {
  const wb = XLSX.utils.book_new();
  const safeCardNo = sanitizeResidenceCardNumber(form.person.residenceCardNumber);
  const subDateWareki = formatJpDateFields(form.submissionDate || getJstTodayYmd());
  const rows: unknown[][] = [
    ['参考様式第３－４号', '', '', '受入れ困難に係る届出書'],
    [
      '出入国在留管理庁長官 殿',
      '',
      `届出方法：${form.submissionMethod || '電子申請'}`,
      `届出日：${subDateWareki}`,
    ],
    [''],
    ['① 受入れが困難となった特定技能外国人', '', '', ''],
    ['氏名（ローマ字）', form.person.fullName, '性別', /女/.test(form.person.gender) ? '☐ 男 / ☑ 女' : '☑ 男 / ☐ 女'],
    ['生年月日', formatJpDateFields(form.person.birthDate), '国籍・地域', form.person.nationality],
    ['住居地', form.person.address || '', '在留資格', form.person.visaStatus || '特定技能1号'],
    ['在留カード番号', safeCardNo, '在留期限', formatJpDateFields(form.person.visaExpiry) || ''],
    ['特定産業分野', form.person.industry, '業務区分', form.person.jobCategory],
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
    ['以上の記載内容は事実と相違ありません。', '', '届出機関署名', '（手書き署名欄）'],
  ];
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 26 }, { wch: 42 }, { wch: 22 }, { wch: 36 }];
  XLSX.utils.book_append_sheet(wb, ws, '参考様式第3-4号');
  return wb;
}

export async function exportNyukan34Excel(form: Nyukan34FormData): Promise<string> {
  const safeName = (form.person.fullName || 'Candidate').replace(/[\\/:*?"<>|\s]+/g, '_');
  const fileName = `参考様式第3-4号_${safeName}.xlsx`;

  const customTpl = await getOfficialNyukanTemplateBuffer('3-4');
  if (customTpl) {
    const patches = computeLabelBasedPatches(customTpl, '3-4', {
      person: form.person,
      occurrenceDate: form.occurrenceDate,
      submissionDate: form.submissionDate,
      reasonCode: form.reasonCode,
      reasonDetailNote: form.reasonDetailNote,
      transferSupportMeasures: form.transferSupportMeasures,
      company: form.company,
      supportOrg: form.supportOrg,
    });
    const outBytes = await applyPatchesToOfficialExcelTemplate(customTpl, patches);
    triggerUint8ArrayExcelDownload(outBytes, fileName);
    return fileName;
  }

  const wb = buildBuiltin34Workbook(form);
  XLSX.writeFile(wb, fileName);
  return fileName;
}

export async function exportNyukan312And34Bundle(
  form312: Nyukan312FormData,
  form34: Nyukan34FormData
): Promise<string[]> {
  const f1 = await exportNyukan312Excel(form312);
  const f2 = await exportNyukan34Excel(form34);
  return [f1, f2];
}

export async function exportNyukan311Excel(form: Nyukan311FormData): Promise<string> {
  const safeName = (form.person.fullName || 'Candidate').replace(/[\\/:*?"<>|\s]+/g, '_');
  const fileName = `参考様式第3-1-1号_${safeName}.xlsx`;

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
  XLSX.writeFile(wb, fileName);
  return fileName;
}

export async function exportNyukan16BesshiExcel(form: Nyukan16BesshiFormData): Promise<string> {
  const safeName = (form.personName || form.companyName || 'Workplace').replace(/[\\/:*?"<>|\s]+/g, '_');
  const fileName = `参考様式第1-6号別紙_${safeName}.xlsx`;

  const customTpl = await getOfficialNyukanTemplateBuffer('1-6-besshi');
  if (customTpl) {
    const patches = computeLabelBasedPatches(customTpl, '1-6-besshi', {
      workplaces: form.workplaces,
      company: { companyName: form.companyName },
    });
    const outBytes = await applyPatchesToOfficialExcelTemplate(customTpl, patches);
    triggerUint8ArrayExcelDownload(outBytes, fileName);
    return fileName;
  }

  const wb = buildBuiltin16BesshiWorkbook(form);
  XLSX.writeFile(wb, fileName);
  return fileName;
}
