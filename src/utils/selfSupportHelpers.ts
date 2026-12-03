import ExcelJS from 'exceljs';
import type {
  NyukanCompanyMaster,
  RegisteredSupportOrgMaster,
  WeeklyFollowupRecord,
} from '../types/crm';
import {
  addDaysToYmd,
  formatDateSeireki,
  getJstTodayYmd,
  normalizeFlexibleDateToYmd,
  normalizeResignationNationality,
  sanitizeResidenceCardNumber,
} from './resignationHelpers';
import { normalizeCompanyMatchKey } from './nyukanHelpers';
import {
  DEFAULT_WEEKLY_SENDER_BIRTH_YEAR,
  getWeeklyDefaultLang,
  resolveVietnamesePronouns,
} from './weeklyFollowupHelpers';

function escapeHtml(raw: unknown): string {
  return String(raw || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function triggerHiddenIframePrint(htmlContent: string): void {
  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  iframe.srcdoc = htmlContent;
  document.body.appendChild(iframe);
  iframe.onload = () => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      setTimeout(() => {
        if (document.body.contains(iframe)) document.body.removeChild(iframe);
      }, 2500);
    }
  };
}

export function matchCompanyAndSupportOrgForWeekly(
  record: WeeklyFollowupRecord,
  companyMasters: NyukanCompanyMaster[] = [],
  supportOrgs: RegisteredSupportOrgMaster[] = []
): {
  company: Partial<NyukanCompanyMaster>;
  supportOrg: Partial<RegisteredSupportOrgMaster>;
} {
  const compKey = normalizeCompanyMatchKey(record.companyName);
  const matchedCompany: Partial<NyukanCompanyMaster> =
    companyMasters.find((c) => {
      const mk = normalizeCompanyMatchKey(c.companyName);
      if (mk && compKey && (mk === compKey || mk.includes(compKey) || compKey.includes(mk))) {
        return true;
      }
      return (c.aliases || []).some((al) => {
        const ak = normalizeCompanyMatchKey(al);
        return ak && compKey && (ak === compKey || ak.includes(compKey) || compKey.includes(ak));
      });
    }) || {};

  const matchedSupportOrg: Partial<RegisteredSupportOrgMaster> =
    supportOrgs.find((s) => s.isDefault) || supportOrgs[0] || {};

  return {
    company: {
      companyName: matchedCompany.companyName || record.companyName || '',
      corporateNumber: matchedCompany.corporateNumber || '',
      address: matchedCompany.address || '',
      phone: matchedCompany.phone || '',
      contactPerson: matchedCompany.contactPerson || '',
    },
    supportOrg: {
      organizationName: matchedSupportOrg.organizationName || '',
      registrationNumber: matchedSupportOrg.registrationNumber || '',
      corporateNumber: matchedSupportOrg.corporateNumber || '',
      address: matchedSupportOrg.address || '',
      phone: matchedSupportOrg.phone || '',
    },
  };
}

export function buildSelfSupportTransitionMessages(params: {
  record: WeeklyFollowupRecord;
  supportEndDate: string;
  recipientName?: string;
  handoverNote?: string;
  senderBirthYear?: number;
}): {
  candidateNativeMsg: string;
  eigyoJapaneseMsg: string;
} {
  const {
    record,
    supportEndDate,
    recipientName = '',
    handoverNote = '',
    senderBirthYear = DEFAULT_WEEKLY_SENDER_BIRTH_YEAR,
  } = params;

  const cleanEndDate = normalizeFlexibleDateToYmd(supportEndDate) || getJstTodayYmd();
  const legal14DayDeadline = addDaysToYmd(cleanEndDate, 14);
  const name = record.fullName || record.fbName || 'bạn';
  const company = record.companyName || '（受入企業未設定）';
  const workplace = record.workplaceName ? `（${record.workplaceName}）` : '';
  const lang = getWeeklyDefaultLang(record);
  const recipientSuffixVi = recipientName ? ` (người phụ trách mới: ${recipientName})` : '';
  const recipientSuffixJp = recipientName ? `（ご担当者: ${recipientName}様）` : '';

  let candidateNativeMsg = '';
  if (lang === 'vi') {
    const p = resolveVietnamesePronouns(record, senderBirthYear);
    const greeting = p.senderPronoun === 'em' ? 'Em chào' : 'Chào';
    const polite = p.senderPronoun === 'em' ? 'ạ' : 'nhé';
    candidateNativeMsg = `${greeting} ${p.addressedTarget}, bên ${p.senderPronoun} xin thông báo một tin quan trọng ${polite}: Từ ngày ${cleanEndDate}, công ty ${company}${workplace} sẽ chuyển sang hình thức TỰ HỖ TRỢ TRỰC TIẾP（自社支援）${recipientSuffixVi} thay cho việc ủy thác qua bên ${p.senderPronoun}. Sau ngày này, nếu có vấn đề về sinh hoạt, giấy tờ hay gia hạn visa, ${p.addressedTarget} hãy liên hệ trực tiếp với người phụ trách của công ty nhé. Chúc ${p.addressedTarget} luôn mạnh khỏe và làm việc thật tốt tại ${company}!`;
  } else if (lang === 'en') {
    candidateNativeMsg = `Hi ${name}, please be informed that starting from ${cleanEndDate}, ${company}${workplace} will transition to direct in-house support (自社支援)${recipientName ? ` (contact: ${recipientName})` : ''}. Going forward, please contact your company's support staff directly regarding daily life, procedures, or visa matters. Wishing you all the best!`;
  } else if (lang === 'id') {
    candidateNativeMsg = `Halo ${name}, mulai tanggal ${cleanEndDate}, perusahaan ${company}${workplace} akan beralih ke dukungan mandiri langsung (自社支援)${recipientName ? ` (PIC: ${recipientName})` : ''}. Selanjutnya untuk urusan kehidupan sehari-hari atau perpanjangan visa, silakan hubungi penanggung jawab perusahaan secara langsung. Semoga sehat dan sukses selalu!`;
  } else if (lang === 'ne') {
    candidateNativeMsg = `नमस्ते ${name} जी, मिति ${cleanEndDate} देखि ${company}${workplace} ले प्रत्यक्ष आन्तरिक सहायता (自社支援) सुरु गर्ने भएको छ। अबदेखि भिसा र दैनिक जीवन सम्बन्धी परामर्शका लागि कम्पनीको जिम्मेवार व्यक्तिसँग सिधै सम्पर्क गर्नुहोला।`;
  } else if (lang === 'my') {
    candidateNativeMsg = `မင်္ဂလာပါ ${name}။ ${cleanEndDate} ရက်နေ့မှစ၍ ${company}${workplace} မှ တိုက်ရိုက်ပံ့ပိုးမှု (自社支援) သို့ ပြောင်းလဲမည်ဖြစ်ကြောင်း အကြောင်းကြားအပ်ပါသည်။ နောက်ပိုင်းတွင် ကုမ္ပဏီတာဝန်ရှိသူထံ တိုက်ရိုက်ဆက်သွယ်နိုင်ပါသည်။`;
  } else if (lang === 'zh') {
    candidateNativeMsg = `${name} 你好！通知您自 ${cleanEndDate} 起，${company}${workplace} 将转为企业直接支援（自社支援）${recipientName ? `（负责人：${recipientName}）` : ''}。今后生活及签证手续等事宜请直接联系公司负责人。祝您工作顺利！`;
  } else {
    candidateNativeMsg = `${name}様、いつもお疲れ様です。${cleanEndDate}をもちまして、受入企業「${company}${workplace}」による自社支援へ切り替わることとなりました${recipientSuffixJp}。今後は生活・在留資格に関するご相談は企業のご担当者様へ直接ご連絡ください。引き続き応援しております。`;
  }

  const eigyoJapaneseMsg = [
    `お世話になっております。`,
    `下記1名の特定技能外国人につきまして、「退職」ではなく「受入企業様の自社支援への切替（支援委託契約の終了）」として処理いたしましたのでご報告いたします。`,
    ``,
    `■ 対象者：${record.fullName}${record.nationality ? `（${normalizeResignationNationality(record.nationality)}）` : ''}`,
    `■ 受入企業・配属先：${company}${workplace}`,
    `■ 支援委託契約終了日：${cleanEndDate}`,
    `■ 入管届出 法定期限（第3-3号・終了日＋14日以内）：${legal14DayDeadline}`,
    recipientName ? `■ 企業側引き継ぎ担当者：${recipientName}` : '',
    record.residenceCardNumber ? `■ 在留カード番号：${record.residenceCardNumber}` : '',
    handoverNote ? `■ 引き継ぎ申し送り事項：${handoverNote}` : '',
    ``,
    `「参考様式第3-3号（支援委託契約の終了に関する届出書）」および「支援引き継ぎ確認書」を出力・添付準備いたしました。入管への14日以内の届出・先方への引き継ぎ確認をよろしくお願いいたします。`,
  ]
    .filter((line, idx, arr) => !(line === '' && arr[idx - 1] === ''))
    .join('\n');

  return {
    candidateNativeMsg,
    eigyoJapaneseMsg,
  };
}

export async function exportNyukan33Excel(params: {
  record: WeeklyFollowupRecord;
  supportEndDate: string;
  recipientName?: string;
  handoverNote?: string;
  companyMasters?: NyukanCompanyMaster[];
  supportOrgs?: RegisteredSupportOrgMaster[];
}): Promise<void> {
  const {
    record,
    supportEndDate,
    recipientName = '',
    handoverNote = '',
    companyMasters = [],
    supportOrgs = [],
  } = params;

  const cleanEndDate = normalizeFlexibleDateToYmd(supportEndDate) || getJstTodayYmd();
  const legalDeadline = addDaysToYmd(cleanEndDate, 14);
  const { company, supportOrg } = matchCompanyAndSupportOrgForWeekly(
    record,
    companyMasters,
    supportOrgs
  );
  const nationality = record.nationality
    ? normalizeResignationNationality(record.nationality)
    : '';
  const cardNo = sanitizeResidenceCardNumber(record.residenceCardNumber) || record.residenceCardNumber || '';

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('参考様式第3-3号');
  ws.pageSetup = {
    paperSize: 9,
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1,
  };
  ws.columns = [
    { width: 26 },
    { width: 28 },
    { width: 20 },
    { width: 24 },
  ];

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin' },
    left: { style: 'thin' },
    bottom: { style: 'thin' },
    right: { style: 'thin' },
  };
  const headerFill: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFF1F5F9' },
  };

  ws.mergeCells('A1:C1');
  ws.getCell('A1').value = '参考様式第３－３号（規則第１９条の１６第４号関係）';
  ws.getCell('A1').font = { name: 'MS PGothic', size: 10, bold: true };
  ws.getCell('D1').value = '３－３';
  ws.getCell('D1').alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getCell('D1').font = { name: 'MS PGothic', size: 11, bold: true };
  ws.getCell('D1').border = thinBorder;

  ws.mergeCells('A2:D2');
  ws.getCell('A2').value = '支援委託契約の終了に関する届出書';
  ws.getCell('A2').font = { name: 'MS PGothic', size: 15, bold: true };
  ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(2).height = 28;

  ws.mergeCells('A3:D3');
  ws.getCell('A3').value = '出入国在留管理庁長官　殿';
  ws.getCell('A3').font = { name: 'MS PGothic', size: 11, bold: true };

  ws.mergeCells('A4:D4');
  ws.getCell('A4').value = `届出日（作成目安）：${formatDateSeireki(getJstTodayYmd(), 'spaced')}　／　法定期限（終了日から14日以内）：${formatDateSeireki(legalDeadline, 'spaced')}`;
  ws.getCell('A4').font = { name: 'MS PGothic', size: 10 };
  ws.getCell('A4').alignment = { horizontal: 'right' };

  const addSectionTitle = (rowIdx: number, title: string) => {
    ws.mergeCells(`A${rowIdx}:D${rowIdx}`);
    const cell = ws.getCell(`A${rowIdx}`);
    cell.value = title;
    cell.font = { name: 'MS PGothic', size: 11, bold: true };
    cell.fill = headerFill;
    for (let c = 1; c <= 4; c += 1) {
      ws.getCell(rowIdx, c).border = thinBorder;
    }
    ws.getRow(rowIdx).height = 22;
  };

  const addPairRow = (
    rowIdx: number,
    l1: string,
    v1: string,
    l2: string,
    v2: string
  ) => {
    ws.getCell(rowIdx, 1).value = l1;
    ws.getCell(rowIdx, 1).fill = headerFill;
    ws.getCell(rowIdx, 1).font = { name: 'MS PGothic', size: 10, bold: true };
    ws.getCell(rowIdx, 2).value = v1;
    ws.getCell(rowIdx, 2).font = { name: 'MS PGothic', size: 10 };
    ws.getCell(rowIdx, 3).value = l2;
    ws.getCell(rowIdx, 3).fill = headerFill;
    ws.getCell(rowIdx, 3).font = { name: 'MS PGothic', size: 10, bold: true };
    ws.getCell(rowIdx, 4).value = v2;
    ws.getCell(rowIdx, 4).font = { name: 'MS PGothic', size: 10 };
    for (let c = 1; c <= 4; c += 1) {
      ws.getCell(rowIdx, c).border = thinBorder;
      ws.getCell(rowIdx, c).alignment = { vertical: 'middle', wrapText: true };
    }
    ws.getRow(rowIdx).height = 24;
  };

  const addWideRow = (rowIdx: number, label: string, val: string, height = 24) => {
    ws.getCell(rowIdx, 1).value = label;
    ws.getCell(rowIdx, 1).fill = headerFill;
    ws.getCell(rowIdx, 1).font = { name: 'MS PGothic', size: 10, bold: true };
    ws.getCell(rowIdx, 1).border = thinBorder;
    ws.mergeCells(`B${rowIdx}:D${rowIdx}`);
    ws.getCell(rowIdx, 2).value = val;
    ws.getCell(rowIdx, 2).font = { name: 'MS PGothic', size: 10 };
    for (let c = 1; c <= 4; c += 1) {
      ws.getCell(rowIdx, c).border = thinBorder;
      ws.getCell(rowIdx, c).alignment = { vertical: 'middle', wrapText: true };
    }
    ws.getRow(rowIdx).height = height;
  };

  addSectionTitle(6, '① 支援委託契約終了の対象となる特定技能外国人');
  addPairRow(7, '氏名（ローマ字）', record.fullName || '', '性別', record.gender || '');
  addPairRow(
    8,
    '生年月日（西暦）',
    record.birthDate ? formatDateSeireki(record.birthDate, 'spaced') : '',
    '国籍・地域',
    nationality
  );
  addPairRow(
    9,
    '在留カード番号',
    cardNo,
    '在留期限',
    record.visaExpiry ? formatDateSeireki(record.visaExpiry, 'spaced') : ''
  );
  addWideRow(10, '住居地', record.address || '');
  addPairRow(
    11,
    '特定産業分野',
    record.industry || '',
    '配属店舗・事業所',
    record.workplaceName || ''
  );

  addSectionTitle(13, '② 支援委託契約の終了に関する事項');
  addPairRow(
    14,
    '支援委託契約終了年月日',
    formatDateSeireki(cleanEndDate, 'spaced'),
    '届出期限（14日以内）',
    formatDateSeireki(legalDeadline, 'spaced')
  );
  addWideRow(
    15,
    '終了事由',
    '受入機関（特定技能所属機関）による自社支援への切替のため（特定技能雇用契約は継続）',
    28
  );
  addWideRow(
    16,
    '自社支援引き継ぎ備考',
    [
      recipientName ? `企業側支援担当者: ${recipientName}` : '',
      handoverNote || '',
    ]
      .filter(Boolean)
      .join(' ／ '),
    32
  );

  addSectionTitle(18, '③ 特定技能所属機関（受入企業）');
  addWideRow(19, '機関の氏名又は名称', company.companyName || record.companyName || '');
  addPairRow(
    20,
    '法人番号（13桁）',
    company.corporateNumber || '',
    '電話番号',
    company.phone || ''
  );
  addWideRow(21, '本店所在地', company.address || '');

  addSectionTitle(23, '④ 支援を委託していた登録支援機関');
  addWideRow(24, '登録支援機関の名称', supportOrg.organizationName || '');
  addPairRow(
    25,
    '登録番号',
    supportOrg.registrationNumber || '',
    '法人番号（13桁）',
    supportOrg.corporateNumber || ''
  );
  addWideRow(26, '所在地・電話番号', [supportOrg.address, supportOrg.phone].filter(Boolean).join(' ／ '));

  const outBuf = await wb.xlsx.writeBuffer();
  const blob = new Blob([outBuf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  const safeName = (record.fullName || 'candidate').replace(/[^\w\u3040-\u30ff\u4e00-\u9faf-]+/g, '_');
  a.download = `参考様式第3-3号_支援委託終了届_${safeName}_${cleanEndDate}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function printNyukan33Form(params: {
  record: WeeklyFollowupRecord;
  supportEndDate: string;
  recipientName?: string;
  handoverNote?: string;
  companyMasters?: NyukanCompanyMaster[];
  supportOrgs?: RegisteredSupportOrgMaster[];
}): void {
  const {
    record,
    supportEndDate,
    recipientName = '',
    handoverNote = '',
    companyMasters = [],
    supportOrgs = [],
  } = params;

  const cleanEndDate = normalizeFlexibleDateToYmd(supportEndDate) || getJstTodayYmd();
  const legalDeadline = addDaysToYmd(cleanEndDate, 14);
  const { company, supportOrg } = matchCompanyAndSupportOrgForWeekly(
    record,
    companyMasters,
    supportOrgs
  );
  const nationality = record.nationality
    ? normalizeResignationNationality(record.nationality)
    : '';
  const cardNo = sanitizeResidenceCardNumber(record.residenceCardNumber) || record.residenceCardNumber || '';

  const html = `<!DOCTYPE html>
<html lang="ja"><head><meta charset="UTF-8"><title>参考様式第3-3号</title>
<style>
  @page { size: A4 portrait; margin: 14mm; }
  body { font-family: "MS PGothic", "Hiragino Kaku Gothic ProN", sans-serif; color: #111; font-size: 11px; line-height: 1.5; }
  .top { display: flex; justify-content: space-between; align-items: center; }
  .code-box { border: 1.5px solid #111; padding: 3px 12px; font-weight: bold; font-size: 13px; }
  h1 { text-align: center; font-size: 18px; margin: 8px 0 12px; letter-spacing: 0.08em; }
  table { width: 100%; border-collapse: collapse; margin-bottom: 12px; }
  th, td { border: 1px solid #111; padding: 6px 8px; text-align: left; vertical-align: middle; }
  th { background: #f3f4f6; width: 22%; font-weight: bold; }
  .sec { background: #e5e7eb; font-weight: bold; font-size: 11.5px; }
  .sign-row { margin-top: 18px; text-align: right; }
</style></head><body>
  <div class="top">
    <span>参考様式第３－３号（規則第１９条の１６第４号関係）</span>
    <span class="code-box">３－３</span>
  </div>
  <h1>支援委託契約の終了に関する届出書</h1>
  <p>出入国在留管理庁長官　殿</p>
  <p style="text-align:right;">作成日：${escapeHtml(formatDateSeireki(getJstTodayYmd(), 'spaced'))} ／ 法定期限：<strong>${escapeHtml(formatDateSeireki(legalDeadline, 'spaced'))}</strong></p>

  <table>
    <tr><td colspan="4" class="sec">① 対象となる特定技能外国人</td></tr>
    <tr><th>氏名</th><td>${escapeHtml(record.fullName)}</td><th>性別</th><td>${escapeHtml(record.gender || '')}</td></tr>
    <tr><th>生年月日</th><td>${escapeHtml(record.birthDate ? formatDateSeireki(record.birthDate, 'spaced') : '')}</td><th>国籍・地域</th><td>${escapeHtml(nationality)}</td></tr>
    <tr><th>在留カード番号</th><td>${escapeHtml(cardNo)}</td><th>在留期限</th><td>${escapeHtml(record.visaExpiry ? formatDateSeireki(record.visaExpiry, 'spaced') : '')}</td></tr>
    <tr><th>住居地</th><td colspan="3">${escapeHtml(record.address || '')}</td></tr>
    <tr><th>特定産業分野</th><td>${escapeHtml(record.industry || '')}</td><th>配属事業所</th><td>${escapeHtml(record.workplaceName || '')}</td></tr>
  </table>

  <table>
    <tr><td colspan="4" class="sec">② 支援委託契約の終了内容</td></tr>
    <tr><th>支援委託契約終了日</th><td><strong>${escapeHtml(formatDateSeireki(cleanEndDate, 'spaced'))}</strong></td><th>入管届出期限(14日以内)</th><td><strong>${escapeHtml(formatDateSeireki(legalDeadline, 'spaced'))}</strong></td></tr>
    <tr><th>終了事由</th><td colspan="3">受入機関（特定技能所属機関）による自社支援への切替のため（特定技能雇用契約は継続）</td></tr>
    <tr><th>引き継ぎ備考</th><td colspan="3">${escapeHtml([recipientName ? `企業側支援担当者: ${recipientName}` : '', handoverNote].filter(Boolean).join(' ／ '))}</td></tr>
  </table>

  <table>
    <tr><td colspan="4" class="sec">③ 特定技能所属機関（受入企業）</td></tr>
    <tr><th>機関名</th><td colspan="3">${escapeHtml(company.companyName || record.companyName || '')}</td></tr>
    <tr><th>法人番号</th><td>${escapeHtml(company.corporateNumber || '')}</td><th>電話番号</th><td>${escapeHtml(company.phone || '')}</td></tr>
    <tr><th>所在地</th><td colspan="3">${escapeHtml(company.address || '')}</td></tr>
  </table>

  <table>
    <tr><td colspan="4" class="sec">④ 登録支援機関（委託終了元）</td></tr>
    <tr><th>機関名</th><td colspan="3">${escapeHtml(supportOrg.organizationName || '')}</td></tr>
    <tr><th>登録番号</th><td>${escapeHtml(supportOrg.registrationNumber || '')}</td><th>法人番号</th><td>${escapeHtml(supportOrg.corporateNumber || '')}</td></tr>
    <tr><th>所在地・連絡先</th><td colspan="3">${escapeHtml([supportOrg.address, supportOrg.phone].filter(Boolean).join(' ／ '))}</td></tr>
  </table>

  <div class="sign-row">
    届出機関名：${escapeHtml(company.companyName || record.companyName || '')}<br/>
    作成責任者署名：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿　（印）
  </div>
</body></html>`;

  triggerHiddenIframePrint(html);
}

export function printSupportHandoverConfirmation(params: {
  record: WeeklyFollowupRecord;
  supportEndDate: string;
  recipientName?: string;
  handoverNote?: string;
  companyMasters?: NyukanCompanyMaster[];
  supportOrgs?: RegisteredSupportOrgMaster[];
}): void {
  const {
    record,
    supportEndDate,
    recipientName = '',
    handoverNote = '',
    companyMasters = [],
    supportOrgs = [],
  } = params;

  const cleanEndDate = normalizeFlexibleDateToYmd(supportEndDate) || getJstTodayYmd();
  const { company, supportOrg } = matchCompanyAndSupportOrgForWeekly(
    record,
    companyMasters,
    supportOrgs
  );
  const cardNo = sanitizeResidenceCardNumber(record.residenceCardNumber) || record.residenceCardNumber || '';

  const historyRowsHtml = (record.historyLogs || [])
    .slice(0, 6)
    .map(
      (h) =>
        `<tr><td>${escapeHtml(h.sentAt)}</td><td>${escapeHtml(h.topicLabel)}</td><td>${escapeHtml(
          h.replyConfirmedAt ? `${h.replyConfirmedAt}: ${h.replySummary || '返信済'}` : '記録のみ'
        )}</td></tr>`
    )
    .join('');

  const html = `<!DOCTYPE html>
<html lang="ja"><head><meta charset="UTF-8"><title>支援引き継ぎ確認書</title>
<style>
  @page { size: A4 portrait; margin: 15mm; }
  body { font-family: "MS PGothic", "Hiragino Kaku Gothic ProN", sans-serif; color: #111; font-size: 11px; line-height: 1.55; }
  h1 { text-align: center; font-size: 18px; border-bottom: 2px solid #111; padding-bottom: 6px; margin-bottom: 14px; }
  table { width: 100%; border-collapse: collapse; margin-bottom: 12px; }
  th, td { border: 1px solid #333; padding: 6px 8px; text-align: left; vertical-align: top; }
  th { background: #f3f4f6; width: 26%; }
  .sec { background: #e2e8f0; font-weight: bold; }
  .sign-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-top: 18px; }
  .sign-box { border: 1px solid #333; padding: 10px 12px; min-height: 86px; }
</style></head><body>
  <h1>特定技能外国人 支援業務引き継ぎ確認書（自社支援切替）</h1>
  <p style="text-align:right;">発行日：${escapeHtml(formatDateSeireki(getJstTodayYmd(), 'spaced'))}</p>

  <table>
    <tr><td colspan="4" class="sec">1. 対象特定技能外国人・切替情報</td></tr>
    <tr><th>氏名</th><td>${escapeHtml(record.fullName)}</td><th>管理番号</th><td>${escapeHtml(record.managementCode || '-')}</td></tr>
    <tr><th>在留カード番号</th><td>${escapeHtml(cardNo)}</td><th>在留期限</th><td>${escapeHtml(record.visaExpiry || '-')}</td></tr>
    <tr><th>受入企業名</th><td>${escapeHtml(company.companyName || record.companyName || '')}</td><th>配属店舗</th><td>${escapeHtml(record.workplaceName || '-')}</td></tr>
    <tr><th>支援委託終了日</th><td><strong>${escapeHtml(cleanEndDate)}</strong></td><th>企業側引き継ぎ担当</th><td>${escapeHtml(recipientName || '＿＿＿＿＿＿＿＿')}</td></tr>
  </table>

  <table>
    <tr><td colspan="2" class="sec">2. 引き継ぎ資料・確認チェックリスト</td></tr>
    <tr><th style="width:8%;">□</th><td>支援計画書（1号特定技能外国人支援計画）及び実施記録一式</td></tr>
    <tr><th>□</th><td>定期面談報告書・週次フォロー連絡履歴ログ（下記参照）</td></tr>
    <tr><th>□</th><td>在留カード写し（両面）・パスポート写し・雇用条件書（第1-6号）控え</td></tr>
    <tr><th>□</th><td>生活オリエンテーション実施確認書・緊急連絡先リスト（本人TEL: ${escapeHtml(record.phone || '-')} / FB: ${escapeHtml(record.fbName || '-')}）</td></tr>
    <tr><th>□</th><td>入管「参考様式第3-3号（支援委託契約終了届出書）」提出期限（${escapeHtml(addDaysToYmd(cleanEndDate, 14))}）共有済</td></tr>
  </table>

  <table>
    <tr><td colspan="3" class="sec">3. 直近の定期フォロー連絡履歴（引き継ぎ参照用）</td></tr>
    <tr><th style="width:24%;">連絡日時</th><th style="width:28%;">確認テーマ</th><th>本人反応・メモ</th></tr>
    ${historyRowsHtml || `<tr><td colspan="3">${escapeHtml(record.memo || '引き継ぎ特記事項なし')}</td></tr>`}
  </table>

  ${
    handoverNote
      ? `<table><tr><td class="sec">4. 申し送り・特記事項</td></tr><tr><td>${escapeHtml(handoverNote)}</td></tr></table>`
      : ''
  }

  <div class="sign-grid">
    <div class="sign-box">
      <strong>【引き継ぎ元（登録支援機関）】</strong><br/>
      ${escapeHtml(supportOrg.organizationName || '登録支援機関')}<br/>
      登録番号：${escapeHtml(supportOrg.registrationNumber || '-')}<br/><br/>
      担当者署名：＿＿＿＿＿＿＿＿＿＿＿　印
    </div>
    <div class="sign-box">
      <strong>【引き継ぎ先（受入企業・自社支援）】</strong><br/>
      ${escapeHtml(company.companyName || record.companyName || '受入企業')}<br/>
      受領日：　　　年　　月　　日<br/><br/>
      受領者署名：＿＿＿＿＿＿＿＿＿＿＿　印
    </div>
  </div>
</body></html>`;

  triggerHiddenIframePrint(html);
}
