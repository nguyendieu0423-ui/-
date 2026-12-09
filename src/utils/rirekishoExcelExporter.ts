import ExcelJS from 'exceljs';
import type { Candidate, RirekishoDraft, RirekishoRow } from '../types/crm';
import { calcJapaneseAgeFromBirthDate } from './crmHelpers';

function formatBirthDateJapanese(birthDate = '', ageStr = ''): string {
  const clean = String(birthDate || '').trim();
  const computedAge = String(ageStr || '').trim() || calcJapaneseAgeFromBirthDate(clean);
  const m = clean.match(/^(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    return computedAge
      ? `${y}年${mo}月${d}日（満 ${computedAge} 歳）`
      : `${y}年${mo}月${d}日`;
  }
  if (clean && computedAge) return `${clean}（満 ${computedAge} 歳）`;
  if (clean) return clean;
  if (computedAge) return `満 ${computedAge} 歳`;
  return '';
}

function resolveCountryTagForNationality(nationality = ''): string {
  const nat = String(nationality || '').trim();
  if (/ベトナム|viet/i.test(nat)) return 'ベトナム';
  if (/ミャンマー|myanmar/i.test(nat)) return 'ミャンマー';
  if (/インドネシア|indonesia/i.test(nat)) return 'インドネシア';
  if (/フィリピン|philippines/i.test(nat)) return 'フィリピン';
  if (/ネパール|nepal/i.test(nat)) return 'ネパール';
  if (/カンボジア|cambodia/i.test(nat)) return 'カンボジア';
  if (/中国|china/i.test(nat)) return '中国';
  if (/スリランカ|sri/i.test(nat)) return 'スリランカ';
  if (/バングラデシュ|bangladesh/i.test(nat)) return 'バングラデシュ';
  return nat || '母国';
}

function formatHistoryContentWithCountryPrefix(
  content: string,
  nationality = '',
  defaultKind: 'edu' | 'work'
): string {
  const clean = String(content || '').trim();
  if (!clean) return '';
  if (/^(?:現在に至る|以上)$/.test(clean)) return clean;
  if (/^【[^】]+】/.test(clean)) return clean;

  const isJapanEntry =
    /日本|株式会社|有限会社|合同会社|医療法人|社会福祉法人|協同組合|日本語学校|日本語学院|学院|専門学校|東京|大阪|埼玉|千葉|神奈川|愛知|福岡|沖縄|北海道|兵庫|京都|静岡|広島|茨城|栃木|群馬|アルバイト|特定技能|技能実習|特養|デイサービス|グループホーム|有料老人/i.test(
      clean
    );

  const country = isJapanEntry ? '日本' : resolveCountryTagForNationality(nationality);
  if (defaultKind === 'edu' && !clean.startsWith('【')) {
    return `【${country}】${clean}`;
  }
  if (defaultKind === 'work' && !clean.startsWith('【')) {
    return `【${country}】${clean}`;
  }
  return clean;
}

function buildAutoMotivationJp(draft: RirekishoDraft, candidate?: Partial<Candidate>): string {
  const existing = String(draft.motivation || '').trim();
  if (existing) return existing;
  const industry = String(candidate?.desiredIndustry || '').trim() || '介護・特定技能分野';
  return `日本の職場環境や高い専門技術に魅力を感じており、これまで培った経験と日本語力を活かして${industry}の現場で長期的に貢献したいと考え、志望いたしました。周囲と協調しながら責任感を持って業務に取り組んでまいります。`;
}

function buildAutoSelfPrJp(draft: RirekishoDraft, candidate?: Partial<Candidate>): string {
  const existing = String(draft.selfPr || '').trim();
  if (existing) return existing;
  const exp = String(candidate?.japanExperience || '').trim();
  const expPrefix = exp ? `これまで${exp}の経験があり、` : '';
  return `${expPrefix}時間やルールを厳守し、何事にも前向きに丁寧に取り組むことが私の強みです。職場の方々とのコミュニケーションを大切にし、一日も早く即戦力としてお役に立てるよう努力いたします。`;
}

const THIN_BORDER: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: 'FF334155' } };
const MEDIUM_BORDER: Partial<ExcelJS.Border> = { style: 'medium', color: { argb: 'FF0F172A' } };

const CELL_BOX_BORDER: Partial<ExcelJS.Borders> = {
  top: THIN_BORDER,
  left: THIN_BORDER,
  bottom: THIN_BORDER,
  right: THIN_BORDER,
};

const LABEL_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFF1F5F9' },
};

const SUBHEADER_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFE2E8F0' },
};

function applyBorderToRange(
  ws: ExcelJS.Worksheet,
  r1: number,
  c1: number,
  r2: number,
  c2: number,
  options?: { fill?: ExcelJS.Fill; outerMedium?: boolean }
) {
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const cell = ws.getCell(r, c);
      cell.border = {
        top: options?.outerMedium && r === r1 ? MEDIUM_BORDER : THIN_BORDER,
        bottom: options?.outerMedium && r === r2 ? MEDIUM_BORDER : THIN_BORDER,
        left: options?.outerMedium && c === c1 ? MEDIUM_BORDER : THIN_BORDER,
        right: options?.outerMedium && c === c2 ? MEDIUM_BORDER : THIN_BORDER,
      };
      if (options?.fill) {
        cell.fill = options.fill;
      }
    }
  }
}

export async function buildRirekishoStandardWorkbookBuffer(
  draft: RirekishoDraft,
  candidate?: Partial<Candidate>
): Promise<{ buffer: Uint8Array; fileName: string }> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Tokutei CRM';
  wb.created = new Date();

  const ws = wb.addWorksheet('resume', {
    pageSetup: {
      paperSize: 9, // A4
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: {
        left: 0.3,
        right: 0.3,
        top: 0.35,
        bottom: 0.35,
        header: 0.15,
        footer: 0.15,
      },
    },
    views: [{ showGridLines: true }],
  });

  // 14 columns: Left A..F (1..6), Gutter G (7), Right H..N (8..14)
  ws.columns = [
    { width: 9 }, // A: Year / Label
    { width: 6 }, // B: Month / Label cont
    { width: 20 }, // C: Value
    { width: 12 }, // D: Value / Sub-label
    { width: 14 }, // E: Value
    { width: 15 }, // F: Photo / Right of left block
    { width: 2.5 }, // G: Center Gutter
    { width: 9 }, // H: Year / Label
    { width: 6 }, // I: Month / Label cont
    { width: 16 }, // J: Value
    { width: 14 }, // K: Value / Sub-label
    { width: 13 }, // L: Value
    { width: 13 }, // M: Value
    { width: 13 }, // N: Value
  ];

  const baseFont: Partial<ExcelJS.Font> = { name: 'Meiryo', size: 9.5, color: { argb: 'FF0F172A' } };
  const labelFont: Partial<ExcelJS.Font> = { name: 'Meiryo', size: 9, bold: true, color: { argb: 'FF1E293B' } };

  // -------------------- LEFT SIDE: HEADER & PERSONAL INFO --------------------
  ws.getRow(1).height = 24;
  ws.mergeCells('A1:C1');
  ws.getCell('A1').value = '履　歴　書';
  ws.getCell('A1').font = { name: 'Meiryo', size: 16, bold: true };
  ws.getCell('A1').alignment = { vertical: 'middle', horizontal: 'left' };

  ws.mergeCells('D1:F1');
  ws.getCell('D1').value = String(draft.dateStr || '').trim() || `${new Date().getFullYear()}年${new Date().getMonth() + 1}月${new Date().getDate()}日現在`;
  ws.getCell('D1').font = { name: 'Meiryo', size: 9 };
  ws.getCell('D1').alignment = { vertical: 'middle', horizontal: 'right' };

  // Row 2: Furigana + Photo box (F2:F6)
  ws.getRow(2).height = 20;
  ws.mergeCells('A2:B2');
  ws.getCell('A2').value = 'フリガナ';
  ws.getCell('A2').font = labelFont;
  ws.getCell('A2').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('C2:E2');
  ws.getCell('C2').value = String(draft.furigana || '').trim();
  ws.getCell('C2').font = baseFont;
  ws.getCell('C2').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, 2, 1, 2, 2, { fill: LABEL_FILL });
  applyBorderToRange(ws, 2, 3, 2, 5);

  // Row 3-4: 氏名（ローマ字）
  ws.getRow(3).height = 24;
  ws.getRow(4).height = 18;
  ws.mergeCells('A3:B4');
  ws.getCell('A3').value = '氏名\n（ローマ字）';
  ws.getCell('A3').font = labelFont;
  ws.getCell('A3').alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  ws.mergeCells('C3:E4');
  ws.getCell('C3').value = String(draft.fullName || '').trim().toUpperCase();
  ws.getCell('C3').font = { name: 'Meiryo', size: 13, bold: true };
  ws.getCell('C3').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, 3, 1, 4, 2, { fill: LABEL_FILL });
  applyBorderToRange(ws, 3, 3, 4, 5);

  // Row 5: 生年月日 + 性別
  ws.getRow(5).height = 22;
  ws.mergeCells('A5:B5');
  ws.getCell('A5').value = '生年月日';
  ws.getCell('A5').font = labelFont;
  ws.getCell('A5').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('C5:D5');
  ws.getCell('C5').value = formatBirthDateJapanese(draft.birthDate, draft.age);
  ws.getCell('C5').font = baseFont;
  ws.getCell('C5').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  ws.getCell('E5').value = `性別：${String(draft.gender || '').trim() || '-'}`;
  ws.getCell('E5').font = baseFont;
  ws.getCell('E5').alignment = { vertical: 'middle', horizontal: 'center' };
  applyBorderToRange(ws, 5, 1, 5, 2, { fill: LABEL_FILL });
  applyBorderToRange(ws, 5, 3, 5, 5);

  // Photo cell F2:F6
  ws.getRow(6).height = 20;
  ws.mergeCells('F2:F6');
  ws.getCell('F2').value = draft.photoDataUrl ? '' : '証明写真';
  ws.getCell('F2').font = { name: 'Meiryo', size: 8.5, color: { argb: 'FF64748B' } };
  ws.getCell('F2').alignment = { vertical: 'middle', horizontal: 'center' };
  applyBorderToRange(ws, 2, 6, 6, 6);

  if (draft.photoDataUrl && draft.photoDataUrl.startsWith('data:image/')) {
    try {
      const m = draft.photoDataUrl.match(/^data:image\/(png|jpeg|jpg);base64,(.+)$/i);
      if (m) {
        const ext = m[1].toLowerCase() === 'png' ? 'png' : 'jpeg';
        const imgId = wb.addImage({
          base64: m[2],
          extension: ext,
        });
        ws.addImage(imgId, {
          tl: { col: 5.05, row: 1.05 } as unknown as ExcelJS.Anchor,
          br: { col: 5.95, row: 5.95 } as unknown as ExcelJS.Anchor,
        });
      }
    } catch {
      ws.getCell('F2').value = '証明写真';
    }
  }

  // Row 6 (left cols A..E): 現住所
  ws.mergeCells('A6:B6');
  ws.getCell('A6').value = '〒 / 現住所';
  ws.getCell('A6').font = labelFont;
  ws.getCell('A6').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('C6:E6');
  const postal = String(draft.postalCode || '').trim();
  const addr = String(draft.address || '').trim();
  ws.getCell('C6').value = [postal ? `〒${postal}` : '', addr].filter(Boolean).join(' ');
  ws.getCell('C6').font = baseFont;
  ws.getCell('C6').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, 6, 1, 6, 2, { fill: LABEL_FILL });
  applyBorderToRange(ws, 6, 3, 6, 5);

  // Row 7: 電話 & メール
  ws.getRow(7).height = 20;
  ws.mergeCells('A7:B7');
  ws.getCell('A7').value = '電話 / メール';
  ws.getCell('A7').font = labelFont;
  ws.getCell('A7').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('C7:D7');
  ws.getCell('C7').value = `TEL: ${String(draft.phone || '').trim() || '-'}`;
  ws.getCell('C7').font = baseFont;
  ws.getCell('C7').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  ws.mergeCells('E7:F7');
  ws.getCell('E7').value = `Mail: ${String(draft.email || '').trim() || '-'}`;
  ws.getCell('E7').font = baseFont;
  ws.getCell('E7').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, 7, 1, 7, 2, { fill: LABEL_FILL });
  applyBorderToRange(ws, 7, 3, 7, 6);

  // Row 8-9: 国籍 / 在留期限 / 在留資格
  ws.getRow(8).height = 17;
  ws.getRow(9).height = 20;
  ws.mergeCells('A8:B8');
  ws.getCell('A8').value = '国籍';
  ws.getCell('A8').font = labelFont;
  ws.getCell('A8').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('C8:D8');
  ws.getCell('C8').value = '在留期限';
  ws.getCell('C8').font = labelFont;
  ws.getCell('C8').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('E8:F8');
  ws.getCell('E8').value = '在留資格';
  ws.getCell('E8').font = labelFont;
  ws.getCell('E8').alignment = { vertical: 'middle', horizontal: 'center' };
  applyBorderToRange(ws, 8, 1, 8, 6, { fill: LABEL_FILL });

  ws.mergeCells('A9:B9');
  ws.getCell('A9').value = String(draft.nationality || '').trim();
  ws.getCell('A9').font = baseFont;
  ws.getCell('A9').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('C9:D9');
  ws.getCell('C9').value = String(draft.visaExpiry || '').trim();
  ws.getCell('C9').font = baseFont;
  ws.getCell('C9').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('E9:F9');
  ws.getCell('E9').value = String(draft.visaStatus || '').trim();
  ws.getCell('E9').font = baseFont;
  ws.getCell('E9').alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  applyBorderToRange(ws, 9, 1, 9, 6);

  // Row 10..26: 学歴・職歴 (17 rows total on left)
  ws.getRow(10).height = 19;
  ws.getCell('A10').value = '年';
  ws.getCell('B10').value = '月';
  ws.mergeCells('C10:F10');
  ws.getCell('C10').value = '学歴・職歴';
  ['A10', 'B10', 'C10'].forEach((addrRef) => {
    ws.getCell(addrRef).font = labelFont;
    ws.getCell(addrRef).alignment = { vertical: 'middle', horizontal: 'center' };
  });
  applyBorderToRange(ws, 10, 1, 10, 6, { fill: LABEL_FILL });

  const nationalityVal = String(draft.nationality || candidate?.nationality || '').trim();
  const eduCleaned: RirekishoRow[] = (draft.educationRows || [])
    .filter((r) => r.year?.trim() || r.month?.trim() || r.content?.trim())
    .map((r) => ({
      year: String(r.year || '').trim(),
      month: String(r.month || '').trim(),
      content: formatHistoryContentWithCountryPrefix(r.content || '', nationalityVal, 'edu'),
    }));

  const workCleaned: RirekishoRow[] = (draft.workRows || [])
    .filter((r) => r.year?.trim() || r.month?.trim() || r.content?.trim())
    .map((r) => ({
      year: String(r.year || '').trim(),
      month: String(r.month || '').trim(),
      content: formatHistoryContentWithCountryPrefix(r.content || '', nationalityVal, 'work'),
    }));

  type LeftHistorySlot =
    | { kind: 'subhead'; title: string }
    | { kind: 'row'; year: string; month: string; content: string; alignRight?: boolean }
    | { kind: 'blank' };

  const leftSlots: LeftHistorySlot[] = [{ kind: 'subhead', title: '学　歴' }];
  if (eduCleaned.length > 0) {
    eduCleaned.forEach((r) =>
      leftSlots.push({ kind: 'row', year: r.year, month: r.month, content: r.content })
    );
  } else {
    leftSlots.push({ kind: 'blank' });
  }
  leftSlots.push({ kind: 'subhead', title: '職　歴' });
  if (workCleaned.length > 0) {
    workCleaned.forEach((r) =>
      leftSlots.push({ kind: 'row', year: r.year, month: r.month, content: r.content })
    );
    const lastContent = workCleaned[workCleaned.length - 1]?.content || '';
    if (!/現在に至る|以上/.test(lastContent)) {
      leftSlots.push({ kind: 'row', year: '', month: '', content: '現在に至る', alignRight: true });
    }
  } else {
    leftSlots.push({ kind: 'row', year: '', month: '', content: 'なし（現在に至る）' });
  }

  const LEFT_START_ROW = 11;
  const LEFT_TOTAL_ROWS = Math.max(16, leftSlots.length);
  for (let i = 0; i < LEFT_TOTAL_ROWS; i++) {
    const r = LEFT_START_ROW + i;
    ws.getRow(r).height = Math.max(ws.getRow(r).height || 0, 19);
    const slot = leftSlots[i] || { kind: 'blank' };
    ws.mergeCells(r, 3, r, 6);
    if (slot.kind === 'subhead') {
      ws.getCell(r, 1).value = '';
      ws.getCell(r, 2).value = '';
      ws.getCell(r, 3).value = slot.title;
      ws.getCell(r, 3).font = labelFont;
      ws.getCell(r, 3).alignment = { vertical: 'middle', horizontal: 'center' };
      applyBorderToRange(ws, r, 1, r, 6, { fill: SUBHEADER_FILL });
    } else if (slot.kind === 'row') {
      ws.getCell(r, 1).value = slot.year;
      ws.getCell(r, 2).value = slot.month;
      ws.getCell(r, 3).value = slot.content;
      ws.getCell(r, 1).font = baseFont;
      ws.getCell(r, 2).font = baseFont;
      ws.getCell(r, 3).font = baseFont;
      ws.getCell(r, 1).alignment = { vertical: 'middle', horizontal: 'center' };
      ws.getCell(r, 2).alignment = { vertical: 'middle', horizontal: 'center' };
      ws.getCell(r, 3).alignment = {
        vertical: 'middle',
        horizontal: slot.alignRight ? 'right' : 'left',
        wrapText: true,
      };
      applyBorderToRange(ws, r, 1, r, 6);
    } else {
      applyBorderToRange(ws, r, 1, r, 6);
    }
  }

  // -------------------- RIGHT SIDE (Cols H..N) --------------------
  // Row 1: 免許・資格 Header
  ws.getCell('H1').value = '年';
  ws.getCell('I1').value = '月';
  ws.mergeCells('J1:N1');
  ws.getCell('J1').value = '免許・資格';
  ['H1', 'I1', 'J1'].forEach((addrRef) => {
    ws.getCell(addrRef).font = labelFont;
    ws.getCell(addrRef).alignment = { vertical: 'middle', horizontal: 'center' };
  });
  applyBorderToRange(ws, 1, 8, 1, 14, { fill: LABEL_FILL });

  const licCleaned: RirekishoRow[] = (draft.licenseRows || []).filter(
    (r) => r.year?.trim() || r.month?.trim() || r.content?.trim()
  );
  const LICENSE_ROWS = Math.max(5, licCleaned.length);
  for (let i = 0; i < LICENSE_ROWS; i++) {
    const r = 2 + i;
    ws.getRow(r).height = Math.max(ws.getRow(r).height || 0, 19);
    const lic = licCleaned[i];
    ws.mergeCells(r, 10, r, 14);
    ws.getCell(r, 8).value = lic?.year || '';
    ws.getCell(r, 9).value = lic?.month || '';
    ws.getCell(r, 10).value = lic?.content || '';
    ws.getCell(r, 8).font = baseFont;
    ws.getCell(r, 9).font = baseFont;
    ws.getCell(r, 10).font = baseFont;
    ws.getCell(r, 8).alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getCell(r, 9).alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getCell(r, 10).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    applyBorderToRange(ws, r, 8, r, 14);
  }

  let curRightRow = 2 + LICENSE_ROWS;

  // 話せる言語 Section
  ws.getRow(curRightRow).height = Math.max(ws.getRow(curRightRow).height || 0, 19);
  ws.mergeCells(curRightRow, 8, curRightRow, 14);
  ws.getCell(curRightRow, 8).value = '話せる言語';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'left' };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 14, { fill: LABEL_FILL });
  curRightRow += 1;

  ws.getRow(curRightRow).height = Math.max(ws.getRow(curRightRow).height || 0, 20);
  ws.mergeCells(curRightRow, 8, curRightRow, 9);
  ws.getCell(curRightRow, 8).value = '母国語';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells(curRightRow, 10, curRightRow, 14);
  ws.getCell(curRightRow, 10).value = String(draft.nativeLanguage || '').trim();
  ws.getCell(curRightRow, 10).font = baseFont;
  ws.getCell(curRightRow, 10).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 9, { fill: SUBHEADER_FILL });
  applyBorderToRange(ws, curRightRow, 10, curRightRow, 14);
  curRightRow += 1;

  ws.getRow(curRightRow).height = Math.max(ws.getRow(curRightRow).height || 0, 20);
  ws.mergeCells(curRightRow, 8, curRightRow, 9);
  ws.getCell(curRightRow, 8).value = '使用可能言語';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells(curRightRow, 10, curRightRow, 14);
  ws.getCell(curRightRow, 10).value = String(draft.availableLanguages || '').trim();
  ws.getCell(curRightRow, 10).font = baseFont;
  ws.getCell(curRightRow, 10).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 9, { fill: SUBHEADER_FILL });
  applyBorderToRange(ws, curRightRow, 10, curRightRow, 14);
  curRightRow += 1;

  // 日本語能力CA評価
  ws.getRow(curRightRow).height = Math.max(ws.getRow(curRightRow).height || 0, 19);
  ws.mergeCells(curRightRow, 8, curRightRow, 14);
  ws.getCell(curRightRow, 8).value = '日本語能力CA評価';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'left' };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 14, { fill: LABEL_FILL });
  curRightRow += 1;

  ws.getRow(curRightRow).height = Math.max(ws.getRow(curRightRow).height || 0, 20);
  ws.mergeCells(curRightRow, 8, curRightRow, 9);
  ws.getCell(curRightRow, 8).value = '話す';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells(curRightRow, 10, curRightRow, 14);
  ws.getCell(curRightRow, 10).value = String(draft.caSpeaking || '').trim() || '日常会話可能';
  ws.getCell(curRightRow, 10).font = baseFont;
  ws.getCell(curRightRow, 10).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 9, { fill: SUBHEADER_FILL });
  applyBorderToRange(ws, curRightRow, 10, curRightRow, 14);
  curRightRow += 1;

  ws.getRow(curRightRow).height = Math.max(ws.getRow(curRightRow).height || 0, 20);
  ws.mergeCells(curRightRow, 8, curRightRow, 9);
  ws.getCell(curRightRow, 8).value = '聞く';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells(curRightRow, 10, curRightRow, 14);
  ws.getCell(curRightRow, 10).value = String(draft.caListening || '').trim() || '基本的な指示理解可能';
  ws.getCell(curRightRow, 10).font = baseFont;
  ws.getCell(curRightRow, 10).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 9, { fill: SUBHEADER_FILL });
  applyBorderToRange(ws, curRightRow, 10, curRightRow, 14);
  curRightRow += 1;

  // 志望の動機、自己ＰＲなど
  ws.getRow(curRightRow).height = Math.max(ws.getRow(curRightRow).height || 0, 19);
  ws.mergeCells(curRightRow, 8, curRightRow, 14);
  ws.getCell(curRightRow, 8).value = '志望の動機、自己ＰＲなど';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'left' };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 14, { fill: LABEL_FILL });
  curRightRow += 1;

  const motivationText = buildAutoMotivationJp(draft, candidate);
  const selfPrText = buildAutoSelfPrJp(draft, candidate);
  const prStartRow = curRightRow;
  const prEndRow = curRightRow + 4;
  for (let r = prStartRow; r <= prEndRow; r++) {
    ws.getRow(r).height = Math.max(ws.getRow(r).height || 0, 24);
  }
  ws.mergeCells(prStartRow, 8, prEndRow, 14);
  ws.getCell(prStartRow, 8).value = `＜志望動機＞\n${motivationText}\n\n＜自己ＰＲ＞\n${selfPrText}`;
  ws.getCell(prStartRow, 8).font = baseFont;
  ws.getCell(prStartRow, 8).alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, prStartRow, 8, prEndRow, 14);
  curRightRow = prEndRow + 1;

  // アレルギー / 扶養家族数 / 配偶者 / 配偶者の扶養義務
  ws.getRow(curRightRow).height = 20;
  ws.mergeCells(curRightRow, 8, curRightRow, 9);
  ws.getCell(curRightRow, 8).value = 'アレルギー';
  ws.mergeCells(curRightRow, 10, curRightRow, 11);
  ws.getCell(curRightRow, 10).value = '扶養家族数（配偶者を除く）';
  ws.getCell(curRightRow, 12).value = '配偶者';
  ws.mergeCells(curRightRow, 13, curRightRow, 14);
  ws.getCell(curRightRow, 13).value = '配偶者の扶養義務';
  [8, 10, 12, 13].forEach((c) => {
    ws.getCell(curRightRow, c).font = { name: 'Meiryo', size: 8.5, bold: true };
    ws.getCell(curRightRow, c).alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  });
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 14, { fill: LABEL_FILL });
  curRightRow += 1;

  ws.getRow(curRightRow).height = 22;
  ws.mergeCells(curRightRow, 8, curRightRow, 9);
  const rawAllergy = String(draft.allergy || '').trim();
  ws.getCell(curRightRow, 8).value = !rawAllergy || rawAllergy === '特になし' ? '無し' : rawAllergy;
  ws.mergeCells(curRightRow, 10, curRightRow, 11);
  ws.getCell(curRightRow, 10).value = String(draft.dependentsCount || '').trim() || '0人';
  ws.getCell(curRightRow, 12).value = String(draft.spouse || '').trim() || '無';
  ws.mergeCells(curRightRow, 13, curRightRow, 14);
  ws.getCell(curRightRow, 13).value = String(draft.spouseSupport || '').trim() || '無';
  [8, 10, 12, 13].forEach((c) => {
    ws.getCell(curRightRow, c).font = baseFont;
    ws.getCell(curRightRow, c).alignment = { vertical: 'middle', horizontal: 'center' };
  });
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 14);
  curRightRow += 1;

  // 本人希望記入欄
  const leftLastRow = LEFT_START_ROW + LEFT_TOTAL_ROWS - 1;
  ws.getRow(curRightRow).height = 19;
  ws.mergeCells(curRightRow, 8, curRightRow, 14);
  ws.getCell(curRightRow, 8).value = '本人希望記入欄（給料・職種・勤務時間・勤務地・その他についての希望）';
  ws.getCell(curRightRow, 8).font = labelFont;
  ws.getCell(curRightRow, 8).alignment = { vertical: 'middle', horizontal: 'left' };
  applyBorderToRange(ws, curRightRow, 8, curRightRow, 14, { fill: LABEL_FILL });
  curRightRow += 1;

  const reqStart = curRightRow;
  const reqEnd = Math.max(reqStart + 3, leftLastRow);
  for (let r = reqStart; r <= reqEnd; r++) {
    ws.getRow(r).height = Math.max(ws.getRow(r).height || 0, 21);
  }
  ws.mergeCells(reqStart, 8, reqEnd, 14);
  ws.getCell(reqStart, 8).value =
    String(draft.personalRequests || '').trim() || '貴社規定に従います。';
  ws.getCell(reqStart, 8).font = baseFont;
  ws.getCell(reqStart, 8).alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
  applyBorderToRange(ws, reqStart, 8, reqEnd, 14);

  // Align outer frame borders cleanly
  const maxRow = Math.max(leftLastRow, reqEnd);
  ws.getCell(1, 1).border = { ...CELL_BOX_BORDER, top: MEDIUM_BORDER, left: MEDIUM_BORDER };
  for (let r = 2; r <= maxRow; r++) {
    ws.getRow(r).height = ws.getRow(r).height || 19;
  }

  const rawBuf = await wb.xlsx.writeBuffer();
  const buffer = rawBuf instanceof Uint8Array ? rawBuf : new Uint8Array(rawBuf);
  const safeName = String(draft.fullName || '応募者')
    .replace(/[\\/:*?"<>|\s]+/g, '_')
    .trim();
  const dateTag = new Date().toISOString().slice(0, 10);
  const fileName = `履歴書_${safeName}_${dateTag}.xlsx`;
  return { buffer, fileName };
}

export async function exportRirekishoStandardExcel(
  draft: RirekishoDraft,
  candidate?: Partial<Candidate>
): Promise<string> {
  const { buffer, fileName } = await buildRirekishoStandardWorkbookBuffer(draft, candidate);
  const arrayCopy = new Uint8Array(buffer.byteLength);
  arrayCopy.set(buffer);
  const blob = new Blob([arrayCopy], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return fileName;
}
