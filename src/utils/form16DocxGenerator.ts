import JSZip from 'jszip';
import type {
  Form16EmploymentData,
  Form16SalaryComponent,
  NyukanBilingualLang,
  NyukanCompanyMaster,
  WorkplaceLocationEntry,
} from '../types/crm';
import {
  getSignatureBilingualLabel,
  stripForeignAnnotationsFromJaText,
  translateWorkplaceEntryLocally,
} from './nyukanHelpers';
import type { NyukanPersonData } from './nyukanTemplateStorage';
import {
  decodeDataUrlToUint8Array,
  getPngDimensionsFromDataUrl,
} from './signatureImageHelper';

export interface Form16WageSummary {
  baseWageAmount: number;
  allowancesTotal: number;
  fixedOvertimePay: number;
  grossPay: number; // 3 = 1 + 2 (+ fixedOvertime)
  deductionsTotal: number; // 4
  netPay: number; // 3 - 4
}

export function computeForm16WageSummary(data: Form16EmploymentData): Form16WageSummary {
  const baseWageAmount = Math.max(0, Math.round(Number(data.baseWageAmount) || 0));
  const allowancesTotal = (data.allowances || []).reduce(
    (sum, item) => sum + Math.max(0, Math.round(Number(item.amount) || 0)),
    0
  );
  const fixedOvertimePay = Math.max(0, Math.round(Number(data.fixedOvertimeAmount) || 0));
  const grossPay = baseWageAmount + allowancesTotal + fixedOvertimePay;
  const deductionsTotal = (data.deductions || []).reduce(
    (sum, item) => sum + Math.max(0, Math.round(Number(item.amount) || 0)),
    0
  );
  const netPay = grossPay - deductionsTotal;

  return {
    baseWageAmount,
    allowancesTotal,
    fixedOvertimePay,
    grossPay,
    deductionsTotal,
    netPay,
  };
}

interface BilingualDictionary {
  docTitle: string;
  employerLabel: string;
  workerLabel: string;
  sec1: string;
  sec2: string;
  sec3: string;
  sec4: string;
  sec5: string;
  sec6: string;
  sec7: string;
  sec8: string;
  sec9: string;
  noChange: string;
  hasChange: string;
  directEmployment: string;
  changeScope: string;
  noScopeChange: string;
  addedWorkplaceTag: string;
  changedWorkplaceTag: string;
  storeName: string;
  address: string;
  phone: string;
  contractPeriodFixed: string;
  contractPeriodIndefinite: string;
  workHours: string;
  breakTime: string;
  holidays: string;
  paidLeave: string;
  wageDetailSeeBesshi1: string;
  retirementNote: string;
  otherNote: string;
  recipientSign: string;
  besshi1Title: string;
  baseSalary: string;
  allowancesHeader: string;
  fixedOvertime: string;
  grossTotal: string;
  deductionsHeader: string;
  netPayLabel: string;
  closingPayNote: string;
}

const DICT_BY_LANG: Record<NyukanBilingualLang, BilingualDictionary> = {
  vi: {
    docTitle: 'ĐIỀU KIỆN TUYỂN DỤNG (Hợp đồng lao động)',
    employerLabel: 'Cơ quan tiếp nhận (Công ty)',
    workerLabel: 'Người lao động kỹ năng đặc định',
    sec1: 'I. Thời hạn hợp đồng',
    sec2: 'II. Nơi làm việc',
    sec3: 'III. Nội dung công việc',
    sec4: 'IV. Thời gian làm việc',
    sec5: 'V. Ngày nghỉ',
    sec6: 'VI. Nghỉ phép',
    sec7: 'VII. Tiền lương',
    sec8: 'VIII. Nghỉ việc / Chấm dứt hợp đồng',
    sec9: 'IX. Các quy định khác',
    noChange: 'Không thay đổi',
    hasChange: 'Có thay đổi (xem chi tiết)',
    directEmployment: 'Tuyển dụng trực tiếp',
    changeScope: 'Phạm vi thay đổi',
    noScopeChange: 'Không có khả năng thay đổi',
    addedWorkplaceTag: 'Nơi làm việc được bổ sung',
    changedWorkplaceTag: 'Nơi làm việc mới sau khi chuyển đổi',
    storeName: 'Tên cơ sở / cửa hàng',
    address: 'Địa chỉ',
    phone: 'Số điện thoại',
    contractPeriodFixed: 'Có thời hạn',
    contractPeriodIndefinite: 'Không xác định thời hạn',
    workHours: 'Giờ làm việc',
    breakTime: 'Nghỉ giải lao',
    holidays: 'Ngày nghỉ định kỳ',
    paidLeave: 'Nghỉ phép năm',
    wageDetailSeeBesshi1: 'Chi tiết theo Phụ lục 1 (別紙１)',
    retirementNote: 'Báo trước ít nhất 30 ngày theo quy chế công ty',
    otherNote: 'Tham gia đầy đủ BHXH, BHYT, BH thất nghiệp & khám sức khỏe định kỳ',
    recipientSign: getSignatureBilingualLabel('vi'),
    besshi1Title: 'Phụ lục 1: Thanh toán tiền lương',
    baseSalary: '1. Lương cơ bản',
    allowancesHeader: '2. Các khoản phụ cấp',
    fixedOvertime: 'Phụ cấp làm thêm cố định',
    grossTotal: '3. Tổng lương trước khấu trừ (1 + 2)',
    deductionsHeader: '4. Các khoản khấu trừ hàng tháng',
    netPayLabel: 'Thực lĩnh dự kiến (3 - 4)',
    closingPayNote: 'Chốt lương / Ngày trả lương / Hình thức trả',
  },
  my: {
    docTitle: 'အလုပ်အကိုင် စည်းကမ်းချက်များ',
    employerLabel: 'လက်ခံသည့်ကုမ္ပဏီ',
    workerLabel: 'အထူးကျွမ်းကျင်လုပ်သားအမည်',
    sec1: '၁။ အလုပ်ခန့်ထားမှုကာလ',
    sec2: '၂။ အလုပ်လုပ်ကိုင်မည့်နေရာ',
    sec3: '၃။ လုပ်ကိုင်ရမည့်အလုပ်အမျိုးအစား',
    sec4: '၄။ အလုပ်ချိန်',
    sec5: '၅။ အလုပ်ပိတ်ရက်',
    sec6: '၆။ ခွင့်ရက်',
    sec7: '၇။ လစာ',
    sec8: '၈။ အလုပ်ထွက်ခြင်းဆိုင်ရာ',
    sec9: '၉။ အခြား',
    noChange: 'အပြောင်းအလဲမရှိပါ',
    hasChange: 'အပြောင်းအလဲရှိသည်',
    directEmployment: 'တိုက်ရိုက်ခန့်အပ်မှု',
    changeScope: 'ပြောင်းလဲနိုင်သည့်နယ်ပယ်',
    noScopeChange: 'ပြောင်းလဲနိုင်ခြေမရှိပါ',
    addedWorkplaceTag: 'ထပ်တိုးအလုပ်နေရာ',
    changedWorkplaceTag: 'အလုပ်နေရာအသစ်',
    storeName: 'ဆိုင် / စက်ရုံအမည်',
    address: 'လိပ်စာ',
    phone: 'ဖုန်းနံပါတ်',
    contractPeriodFixed: 'သတ်မှတ်ကာလရှိ',
    contractPeriodIndefinite: 'ကာလအကန့်အသတ်မရှိ',
    workHours: 'အလုပ်ချိန်',
    breakTime: 'နားချိန်',
    holidays: 'ပုံမှန်ပိတ်ရက်',
    paidLeave: 'နှစ်စဉ်လစာဖြင့်ခွင့်',
    wageDetailSeeBesshi1: 'နောက်ဆက်တွဲ (၁) အတိုင်း',
    retirementNote: 'အလုပ်ထွက်လိုပါက ရက် ၃၀ ကြိုတင်အကြောင်းကြားရန်',
    otherNote: 'လူမှုဖူလုံရေး၊ ကျန်းမာရေးအာမခံနှင့် နှစ်စဉ်ကျန်းမာရေးစစ်ဆေးမှု ပါဝင်သည်',
    recipientSign: getSignatureBilingualLabel('my'),
    besshi1Title: 'နောက်ဆက်တွဲ (၁) လစာပေးချေမှု',
    baseSalary: '၁။ အခြေခံလစာ',
    allowancesHeader: '၂။ ထောက်ပံ့ကြေးများ',
    fixedOvertime: 'ပုံသေအချိန်ပိုကြေး',
    grossTotal: '၃။ စုစုပေါင်းလစာ (၁+၂)',
    deductionsHeader: '၄။ နုတ်ယူမည့်ငွေများ',
    netPayLabel: 'လက်ထဲရရှိမည့်လစာ (၃-၄)',
    closingPayNote: 'စာရင်းပိတ်ရက် / လစာထုတ်ရက် / ပေးချေပုံ',
  },
  ne: {
    docTitle: 'रोजगारीका सर्तहरू (नियुक्ति पत्र)',
    employerLabel: 'रोजगारदाता संस्था (कम्पनी)',
    workerLabel: 'निर्दिष्ट सीपयुक्त कामदार',
    sec1: 'I. रोजगारी अवधि',
    sec2: 'II. कार्यस्थल',
    sec3: 'III. कामको विवरण',
    sec4: 'IV. काम गर्ने समय',
    sec5: 'V. बिदाका दिनहरू',
    sec6: 'VI. वार्षिक बिदा',
    sec7: 'VII. तलब',
    sec8: 'VIII. अवकाश सम्बन्धी',
    sec9: 'IX. अन्य विषयहरू',
    noChange: 'परिवर्तन नभएको',
    hasChange: 'परिवर्तन भएको',
    directEmployment: 'प्रत्यक्ष रोजगारी',
    changeScope: 'परिवर्तनको दायरा',
    noScopeChange: 'परिवर्तन हुने सम्भावना छैन',
    addedWorkplaceTag: 'थपिएको कार्यस्थल',
    changedWorkplaceTag: 'नयाँ कार्यस्थल',
    storeName: 'कार्यस्थल / शाखाको नाम',
    address: 'ठेगाना',
    phone: 'सम्पर्क फोन',
    contractPeriodFixed: 'निश्चित अवधिको',
    contractPeriodIndefinite: 'अनिश्चित अवधिको',
    workHours: 'काम गर्ने समय',
    breakTime: 'विश्राम समय',
    holidays: 'साप्ताहिक बिदा',
    paidLeave: 'वार्षिक तलबी बिदा',
    wageDetailSeeBesshi1: 'अनुसूची १ (別紙１) अनुसार',
    retirementNote: 'राजीनामा दिनुअघि कम्तीमा ३० दिन अगावै जानकारी गराउनुपर्नेछ',
    otherNote: 'सामाजिक बीमा, स्वास्थ्य बीमा तथा वार्षिक स्वास्थ्य परीक्षण समावेश',
    recipientSign: getSignatureBilingualLabel('ne'),
    besshi1Title: 'अनुसूची १: तलब भुक्तानी विवरण',
    baseSalary: '१. आधारभूत तलब',
    allowancesHeader: '२. भत्ताहरू',
    fixedOvertime: 'निश्चित ओभरटाइम भत्ता',
    grossTotal: '३. कुल तलब (१ + २)',
    deductionsHeader: '४. कट्टी रकमहरू',
    netPayLabel: 'हातमा प्राप्त हुने तलब (३ - ४)',
    closingPayNote: 'तलब हिसाब मिति / भुक्तानी मिति / माध्यम',
  },
  id: {
    docTitle: 'SYARAT KETENTUAN KERJA',
    employerLabel: 'Perusahaan Penerima',
    workerLabel: 'Pekerja Berketerampilan Khusus',
    sec1: 'I. Masa Kerja',
    sec2: 'II. Tempat Kerja',
    sec3: 'III. Rincian Pekerjaan',
    sec4: 'IV. Jam Kerja',
    sec5: 'V. Hari Libur',
    sec6: 'VI. Cuti',
    sec7: 'VII. Upah / Gaji',
    sec8: 'VIII. Pengunduran Diri',
    sec9: 'IX. Lain-lain',
    noChange: 'Tidak ada perubahan',
    hasChange: 'Ada perubahan',
    directEmployment: 'Kerja langsung',
    changeScope: 'Cakupan perubahan',
    noScopeChange: 'Tidak ada kemungkinan perubahan',
    addedWorkplaceTag: 'Tempat kerja tambahan',
    changedWorkplaceTag: 'Tempat kerja baru',
    storeName: 'Nama Cabang / Lokasi',
    address: 'Alamat',
    phone: 'Nomor Telepon',
    contractPeriodFixed: 'Jangka waktu tertentu',
    contractPeriodIndefinite: 'Tanpa batas waktu',
    workHours: 'Jam kerja',
    breakTime: 'Istirahat',
    holidays: 'Hari libur rutin',
    paidLeave: 'Cuti tahunan berbayar',
    wageDetailSeeBesshi1: 'Sesuai Lampiran 1 (別紙１)',
    retirementNote: 'Pemberitahuan minimal 30 hari sebelum pengunduran diri',
    otherNote: 'Termasuk asuransi sosial, kesehatan, ketenagakerjaan & medical check-up',
    recipientSign: getSignatureBilingualLabel('id'),
    besshi1Title: 'Lampiran 1: Pembayaran Upah',
    baseSalary: '1. Gaji Pokok',
    allowancesHeader: '2. Tunjangan',
    fixedOvertime: 'Tunjangan Lembur Tetap',
    grossTotal: '3. Total Gaji Kotor (1 + 2)',
    deductionsHeader: '4. Potongan Bulanan',
    netPayLabel: 'Gaji Bersih Diterima (3 - 4)',
    closingPayNote: 'Tutup buku / Tanggal gajian / Metode bayar',
  },
  zh: {
    docTitle: '雇用条件书',
    employerLabel: '接收机构（公司）',
    workerLabel: '特定技能外国人',
    sec1: 'I. 雇用期间',
    sec2: 'II. 工作场所',
    sec3: 'III. 从事业务内容',
    sec4: 'IV. 工作时间等',
    sec5: 'V. 休息日',
    sec6: 'VI. 休假',
    sec7: 'VII. 工资',
    sec8: 'VIII. 退职相关事项',
    sec9: 'IX. 其他',
    noChange: '无变更',
    hasChange: '有变更',
    directEmployment: '直接雇用',
    changeScope: '变更范围',
    noScopeChange: '无变更可能',
    addedWorkplaceTag: '新增工作场所',
    changedWorkplaceTag: '变更后新工作场所',
    storeName: '营业所/店铺名称',
    address: '所在地',
    phone: '联系电话',
    contractPeriodFixed: '有固定期限',
    contractPeriodIndefinite: '无固定期限',
    workHours: '工作时间',
    breakTime: '休息时间',
    holidays: '定期休息日',
    paidLeave: '带薪年假',
    wageDetailSeeBesshi1: '详见附表1（別紙１）',
    retirementNote: '依公司就业规则提前30天提出书面申请',
    otherNote: '依法加入社会保险、雇用保险并接受定期健康检查',
    recipientSign: getSignatureBilingualLabel('zh'),
    besshi1Title: '附表1：工资支付明细',
    baseSalary: '1. 基本工资',
    allowancesHeader: '2. 各项津贴',
    fixedOvertime: '固定加班费',
    grossTotal: '3. 应发工资总额（1+2）',
    deductionsHeader: '4. 工资扣除项目',
    netPayLabel: '实发净额（3-4）',
    closingPayNote: '结算日 / 发薪日 / 支付方式',
  },
  en: {
    docTitle: 'EMPLOYMENT CONDITIONS',
    employerLabel: 'Affiliated Organization (Company)',
    workerLabel: 'Specified Skilled Worker',
    sec1: 'I. Period of Employment',
    sec2: 'II. Place of Employment',
    sec3: 'III. Description of Duties',
    sec4: 'IV. Working Hours',
    sec5: 'V. Days Off',
    sec6: 'VI. Leave',
    sec7: 'VII. Wages',
    sec8: 'VIII. Matters Concerning Retirement',
    sec9: 'IX. Others',
    noChange: 'No change',
    hasChange: 'Changed (see details)',
    directEmployment: 'Direct employment',
    changeScope: 'Scope of change',
    noScopeChange: 'No possibility of change',
    addedWorkplaceTag: 'Additional workplace',
    changedWorkplaceTag: 'New workplace after transfer',
    storeName: 'Facility / Store Name',
    address: 'Address',
    phone: 'Phone Number',
    contractPeriodFixed: 'Fixed term',
    contractPeriodIndefinite: 'Indefinite term',
    workHours: 'Working hours',
    breakTime: 'Break time',
    holidays: 'Scheduled days off',
    paidLeave: 'Annual paid leave',
    wageDetailSeeBesshi1: 'As detailed in Attachment 1 (別紙１)',
    retirementNote: 'Written notice at least 30 days prior to resignation',
    otherNote: 'Covered by Social/Health/Employment Insurance & annual health check',
    recipientSign: getSignatureBilingualLabel('en'),
    besshi1Title: 'Attachment 1: Payment of Wages',
    baseSalary: '1. Basic Wage',
    allowancesHeader: '2. Allowances',
    fixedOvertime: 'Fixed Overtime Pay',
    grossTotal: '3. Gross Monthly Pay (1 + 2)',
    deductionsHeader: '4. Deductions',
    netPayLabel: 'Net Take-Home Pay (3 - 4)',
    closingPayNote: 'Closing date / Payday / Payment method',
  },
};

function getDict(lang: NyukanBilingualLang): BilingualDictionary {
  return DICT_BY_LANG[lang] || DICT_BY_LANG.en;
}

export function formatJpDateOrBlankBoxes(ymd?: string): string {
  const clean = String(ymd || '').trim();
  const m = clean.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!m) return '　　　年　　月　　日';
  return `${m[1]}年 ${Number(m[2])}月 ${Number(m[3])}日`;
}

export function createDefaultForm16Data(
  person: Pick<NyukanPersonData, 'industry' | 'jobCategory'>,
  company: Partial<NyukanCompanyMaster>,
  workplaces: WorkplaceLocationEntry[] = []
): Form16EmploymentData {
  const wp0 = workplaces[0];
  const wp1 = workplaces[1];
  return {
    createdDate: '', // Blank by default per Nyukan requirement
    workplaceMode: 'add_store',
    oldWorkplaceNameJa: stripForeignAnnotationsFromJaText(wp0?.storeNameJa || ''),
    oldWorkplaceNameTr: String(wp0?.storeNameTranslated || '').trim(),
    oldWorkplaceAddressJa: stripForeignAnnotationsFromJaText(wp0?.addressJa || ''),
    oldWorkplaceAddressTr: String(wp0?.addressTranslated || '').trim(),
    oldWorkplacePhone: String(wp0?.phone || '').trim(),
    newWorkplaceNameJa: stripForeignAnnotationsFromJaText(wp1?.storeNameJa || wp0?.storeNameJa || ''),
    newWorkplaceNameTr: String(wp1?.storeNameTranslated || wp0?.storeNameTranslated || '').trim(),
    newWorkplaceAddressJa: stripForeignAnnotationsFromJaText(wp1?.addressJa || wp0?.addressJa || ''),
    newWorkplaceAddressTr: String(wp1?.addressTranslated || wp0?.addressTranslated || '').trim(),
    newWorkplacePhone: String(wp1?.phone || wp0?.phone || '').trim(),
    contractPeriodType: 'fixed',
    contractStartDate: '',
    contractEndDate: '',
    contractRenewalNote: '',
    industryJa: String(person.industry || '').trim(),
    jobCategoryJa: String(person.jobCategory || '').trim(),
    jobDetailJa: '',
    hoursChanged: false,
    workStartTime: '09:00',
    workEndTime: '18:00',
    breakMinutes: '60',
    shiftNoteJa: '',
    overtimeNoteJa: '',
    holidaysChanged: false,
    regularHolidaysJa: '',
    annualHolidaysDays: '',
    leaveChanged: false,
    annualPaidLeaveNoteJa: '',
    baseWageType: 'monthly',
    baseWageAmount: 0,
    allowances: [],
    fixedOvertimeHours: 0,
    fixedOvertimeAmount: 0,
    deductions: [],
    wageClosingDay: '',
    wagePaymentDay: '',
    wagePaymentMethod: '銀行振込',
    employmentManagerName: String(company.contactPerson || '').trim(),
    employmentManagerTitle: '',
    socialInsuranceNote: '健康保険・厚生年金保険・雇用保険・労災保険 加入',
  };
}

export interface Form16PrintModel {
  dict: BilingualDictionary;
  bilingualLang: NyukanBilingualLang;
  createdDateText: string;
  workerName: string;
  companyName: string;
  companyAddressLine: string;
  companyPhone: string;
  employerManagerLine: string;
  contractPeriodJa: string;
  contractPeriodTr: string;
  workplaceMode: Form16EmploymentData['workplaceMode'];
  leftWorkplace: {
    nameJa: string;
    nameTr: string;
    addrJa: string;
    addrTr: string;
    phone: string;
  };
  rightWorkplace: {
    noChangeChecked: boolean;
    nameJa: string;
    nameTr: string;
    addrJa: string;
    addrTr: string;
    phone: string;
  };
  jobSummaryJa: string;
  jobDetailJa: string;
  hoursChanged: boolean;
  hoursDetailJa: string;
  holidaysChanged: boolean;
  holidaysDetailJa: string;
  leaveChanged: boolean;
  leaveDetailJa: string;
  wageClosingLineJa: string;
  socialInsuranceLineJa: string;
  baseWageLabelJa: string;
  wageSummary: Form16WageSummary;
  allowances: Form16SalaryComponent[];
  deductions: Form16SalaryComponent[];
  fixedOvertimeHours: number;
  signatureImageDataUrl?: string;
}

export function buildForm16PrintModel(
  data: Form16EmploymentData,
  company: Partial<NyukanCompanyMaster>,
  person: Pick<NyukanPersonData, 'fullName' | 'industry' | 'jobCategory'>,
  bilingualLang: NyukanBilingualLang
): Form16PrintModel {
  const dict = getDict(bilingualLang);

  // Fill translations locally if missing so line-by-line bilingual alignment is clean
  const oldTrFallback = translateWorkplaceEntryLocally(
    data.oldWorkplaceNameJa,
    data.oldWorkplaceAddressJa,
    bilingualLang
  );
  const newTrFallback = translateWorkplaceEntryLocally(
    data.newWorkplaceNameJa,
    data.newWorkplaceAddressJa,
    bilingualLang
  );

  const oldWp = {
    nameJa: stripForeignAnnotationsFromJaText(data.oldWorkplaceNameJa),
    nameTr: String(data.oldWorkplaceNameTr || '').trim() || oldTrFallback.storeNameTranslated,
    addrJa: stripForeignAnnotationsFromJaText(data.oldWorkplaceAddressJa),
    addrTr: String(data.oldWorkplaceAddressTr || '').trim() || oldTrFallback.addressTranslated,
    phone: String(data.oldWorkplacePhone || '').trim(),
  };

  const newWp = {
    nameJa: stripForeignAnnotationsFromJaText(data.newWorkplaceNameJa),
    nameTr: String(data.newWorkplaceNameTr || '').trim() || newTrFallback.storeNameTranslated,
    addrJa: stripForeignAnnotationsFromJaText(data.newWorkplaceAddressJa),
    addrTr: String(data.newWorkplaceAddressTr || '').trim() || newTrFallback.addressTranslated,
    phone: String(data.newWorkplacePhone || '').trim(),
  };

  const leftWorkplace = data.workplaceMode === 'change_store' ? newWp : oldWp;
  const rightWorkplace =
    data.workplaceMode === 'change_store'
      ? {
          noChangeChecked: true,
          nameJa: '',
          nameTr: '',
          addrJa: '',
          addrTr: '',
          phone: '',
        }
      : {
          noChangeChecked: false,
          ...newWp,
        };

  const companyAddr = [
    company.postalCode ? `〒${company.postalCode}` : '',
    String(company.address || '').trim(),
  ]
    .filter(Boolean)
    .join(' ');

  const contractStart = data.contractStartDate ? formatJpDateOrBlankBoxes(data.contractStartDate) : '';
  const contractEnd = data.contractEndDate ? formatJpDateOrBlankBoxes(data.contractEndDate) : '';
  const contractPeriodJa =
    data.contractPeriodType === 'indefinite'
      ? `☑ 期間の定めなし${contractStart ? `（入社日: ${contractStart}）` : ''}`
      : `☑ 期間の定めあり${
          contractStart || contractEnd ? `（${contractStart || '　'} ～ ${contractEnd || '　'}）` : ''
        }${data.contractRenewalNote ? ` / ${data.contractRenewalNote}` : ''}`;
  const contractPeriodTr =
    data.contractPeriodType === 'indefinite' ? dict.contractPeriodIndefinite : dict.contractPeriodFixed;

  const effIndustry = String(data.industryJa || person.industry || '').trim();
  const effJobCat = String(data.jobCategoryJa || person.jobCategory || '').trim();
  const jobSummaryJa = [
    effIndustry ? `特定産業分野：${effIndustry}` : '',
    effJobCat ? `業務区分：${effJobCat}` : '',
  ]
    .filter(Boolean)
    .join('　／　');

  const hoursDetailJa = data.hoursChanged
    ? [
        data.workStartTime || data.workEndTime
          ? `始業 ${data.workStartTime || '--:--'} ～ 終業 ${data.workEndTime || '--:--'}`
          : '',
        data.breakMinutes ? `休憩 ${data.breakMinutes}分` : '',
        data.shiftNoteJa,
        data.overtimeNoteJa ? `時間外労働：${data.overtimeNoteJa}` : '',
      ]
        .filter(Boolean)
        .join('　／　')
    : '';

  const holidaysDetailJa = data.holidaysChanged
    ? [
        data.regularHolidaysJa ? `所定休日：${data.regularHolidaysJa}` : '',
        data.annualHolidaysDays ? `年間休日：${data.annualHolidaysDays}日` : '',
      ]
        .filter(Boolean)
        .join('　／　')
    : '';

  const leaveDetailJa = data.leaveChanged ? String(data.annualPaidLeaveNoteJa || '').trim() : '';

  const baseTypeJa =
    data.baseWageType === 'hourly' ? '時給' : data.baseWageType === 'daily' ? '日給' : '月給';

  const wageClosingLineJa = [
    data.wageClosingDay ? `賃金締切日：${data.wageClosingDay}` : '',
    data.wagePaymentDay ? `賃金支払日：${data.wagePaymentDay}` : '',
    data.wagePaymentMethod ? `支払方法：${data.wagePaymentMethod}` : '',
  ]
    .filter(Boolean)
    .join('　／　');

  const employerManagerLine = [
    data.employmentManagerTitle ? `役職：${data.employmentManagerTitle}` : '',
    data.employmentManagerName ? `氏名：${data.employmentManagerName}` : '',
  ]
    .filter(Boolean)
    .join('　');

  return {
    dict,
    bilingualLang,
    createdDateText: formatJpDateOrBlankBoxes(data.createdDate),
    workerName: String(person.fullName || '').trim(),
    companyName: String(company.companyName || '').trim(),
    companyAddressLine: companyAddr,
    companyPhone: String(company.phone || '').trim(),
    employerManagerLine,
    contractPeriodJa,
    contractPeriodTr,
    workplaceMode: data.workplaceMode,
    leftWorkplace,
    rightWorkplace,
    jobSummaryJa,
    jobDetailJa: String(data.jobDetailJa || '').trim(),
    hoursChanged: data.hoursChanged,
    hoursDetailJa,
    holidaysChanged: data.holidaysChanged,
    holidaysDetailJa,
    leaveChanged: data.leaveChanged,
    leaveDetailJa,
    wageClosingLineJa,
    socialInsuranceLineJa:
      String(data.socialInsuranceNote || '').trim() ||
      '健康保険・厚生年金保険・雇用保険・労災保険 加入',
    baseWageLabelJa: `1. 基本賃金（${baseTypeJa}）`,
    wageSummary: computeForm16WageSummary(data),
    allowances: (data.allowances || []).filter((a) => a.name.trim() || a.amount > 0),
    deductions: (data.deductions || []).filter((d) => d.name.trim() || d.amount > 0),
    fixedOvertimeHours: Math.max(0, Number(data.fixedOvertimeHours) || 0),
    signatureImageDataUrl: data.signatureImageDataUrl,
  };
}

/**
 * Reads an existing `.docx` employment contract locally via JSZip and extracts plain text
 * plus immediate heuristic fields (hours, wages, workplace) to populate or feed Gemini parser.
 */
export async function extractEmploymentContractFromDocxLocal(
  buffer: ArrayBuffer
): Promise<{ plainText: string; heuristics: Partial<Form16EmploymentData> }> {
  const zip = await JSZip.loadAsync(buffer);
  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error('File .docx không hợp lệ (không tìm thấy word/document.xml).');
  }
  const xml = await docXmlFile.async('string');
  // Preserve paragraph / row boundaries cleanly
  const normalized = xml
    .replace(/<\/w:tc>/g, ' | ')
    .replace(/<\/w:tr>/g, '\n')
    .replace(/<\/w:p>/g, '\n')
    .replace(/<w:tab\/>/g, ' ')
    .replace(/<w:br\b[^>]*\/>/g, '\n')
    .replace(/<[^>]+>/g, '');

  const plainText = normalized
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .split('\n')
    .map((line) => line.replace(/\s+/g, ' ').trim())
    .filter(Boolean)
    .join('\n');

  const heuristics: Partial<Form16EmploymentData> = {};
  const timeMatch = plainText.match(/(\d{1,2}[:：]\d{2})\s*[〜～~－-]\s*(\d{1,2}[:：]\d{2})/);
  if (timeMatch) {
    heuristics.workStartTime = timeMatch[1].replace('：', ':');
    heuristics.workEndTime = timeMatch[2].replace('：', ':');
  }
  const breakMatch = plainText.match(/休憩[^\d]{0,10}(\d{2,3})\s*分/);
  if (breakMatch) heuristics.breakMinutes = breakMatch[1];

  const baseWageMatch = plainText.match(/(?:基本給|基本賃金)[^\d]{0,20}([\d,]{5,7})\s*円/);
  if (baseWageMatch) {
    const amt = Number(baseWageMatch[1].replace(/,/g, ''));
    if (Number.isFinite(amt) && amt > 0) heuristics.baseWageAmount = amt;
  }

  return { plainText, heuristics };
}

// ============================================================================
// OOXML WORD (.docx) GENERATOR FOR OFFICIAL FORM 1-6 + BESSHI 1 (NO BESSHI 2)
// ============================================================================

function xmlEsc(text: unknown): string {
  return String(text ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function wRun(
  text: string,
  opts: {
    sizeHalfPt?: number;
    bold?: boolean;
    color?: string;
    italic?: boolean;
  } = {}
): string {
  const sz = opts.sizeHalfPt ?? 18; // 9pt
  const rPr = [
    '<w:rFonts w:ascii="MS Mincho" w:eastAsia="ＭＳ 明朝" w:hAnsi="MS Mincho" w:cs="MS Mincho"/>',
    opts.bold ? '<w:b/>' : '',
    opts.italic ? '<w:i/>' : '',
    opts.color ? `<w:color w:val="${opts.color}"/>` : '',
    `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`,
  ]
    .filter(Boolean)
    .join('');

  const lines = String(text ?? '').split('\n');
  return lines
    .map((line, idx) => {
      const br = idx > 0 ? '<w:br/>' : '';
      return `<w:r><w:rPr>${rPr}</w:rPr>${br}<w:t xml:space="preserve">${xmlEsc(line)}</w:t></w:r>`;
    })
    .join('');
}

function wPara(
  runsXml: string,
  opts: {
    align?: 'left' | 'center' | 'right';
    spaceBefore?: number;
    spaceAfter?: number;
    lineRule?: number;
  } = {}
): string {
  const alignXml = opts.align ? `<w:jc w:val="${opts.align}"/>` : '';
  const sb = opts.spaceBefore ?? 20;
  const sa = opts.spaceAfter ?? 20;
  const line = opts.lineRule ?? 260;
  return `<w:p><w:pPr><w:spacing w:before="${sb}" w:after="${sa}" w:line="${line}" w:lineRule="auto"/>${alignXml}</w:pPr>${runsXml}</w:p>`;
}

function wCell(
  paragraphsXml: string,
  opts: {
    widthTwips: number;
    fill?: string;
    gridSpan?: number;
    vMerge?: 'restart' | 'continue';
    vAlign?: 'top' | 'center' | 'bottom';
    padTop?: number;
    padBottom?: number;
    padLeft?: number;
    padRight?: number;
    noBorders?: boolean;
  }
): string {
  const spanXml = opts.gridSpan && opts.gridSpan > 1 ? `<w:gridSpan w:val="${opts.gridSpan}"/>` : '';
  const mergeXml =
    opts.vMerge === 'restart'
      ? '<w:vMerge w:val="restart"/>'
      : opts.vMerge === 'continue'
      ? '<w:vMerge/>'
      : '';
  const shdXml = opts.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${opts.fill}"/>` : '';
  const bordersXml = opts.noBorders
    ? `<w:tcBorders>
        <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>
      </w:tcBorders>`
    : '';
  const vAlignXml = `<w:vAlign w:val="${opts.vAlign || 'center'}"/>`;
  const mar = `<w:tcMar>
    <w:top w:w="${opts.padTop ?? 70}" w:type="dxa"/>
    <w:bottom w:w="${opts.padBottom ?? 70}" w:type="dxa"/>
    <w:left w:w="${opts.padLeft ?? 110}" w:type="dxa"/>
    <w:right w:w="${opts.padRight ?? 110}" w:type="dxa"/>
  </w:tcMar>`;

  return `<w:tc>
    <w:tcPr>
      <w:tcW w:w="${opts.widthTwips}" w:type="dxa"/>
      ${spanXml}${mergeXml}${bordersXml}${shdXml}${mar}${vAlignXml}
    </w:tcPr>
    ${paragraphsXml || wPara(wRun(''))}
  </w:tc>`;
}

function wTable(colWidthsTwips: number[], rowsXml: string[], bordered = true): string {
  const totalW = colWidthsTwips.reduce((a, b) => a + b, 0);
  const gridXml = colWidthsTwips.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
  const borders = bordered
    ? `<w:tblBorders>
        <w:top w:val="single" w:sz="6" w:space="0" w:color="111827"/>
        <w:left w:val="single" w:sz="6" w:space="0" w:color="111827"/>
        <w:bottom w:val="single" w:sz="6" w:space="0" w:color="111827"/>
        <w:right w:val="single" w:sz="6" w:space="0" w:color="111827"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="374151"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="374151"/>
      </w:tblBorders>`
    : `<w:tblBorders>
        <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>
        <w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
      </w:tblBorders>`;

  return `<w:tbl>
    <w:tblPr>
      <w:tblW w:w="${totalW}" w:type="dxa"/>
      <w:tblLayout w:type="fixed"/>
      ${borders}
    </w:tblPr>
    <w:tblGrid>${gridXml}</w:tblGrid>
    ${rowsXml.join('')}
  </w:tbl>`;
}

function wDrawingParagraph(rId: string, pxWidth: number, pxHeight: number): string {
  // Fit nicely inside signature box (max width ~ 160px / ~42mm, max height ~ 46px / ~12mm)
  const scale = Math.min(160 / Math.max(1, pxWidth), 46 / Math.max(1, pxHeight), 1);
  const cx = Math.max(450000, Math.round(pxWidth * scale * 9525));
  const cy = Math.max(160000, Math.round(pxHeight * scale * 9525));

  return `<w:p>
    <w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="left"/></w:pPr>
    <w:r>
      <w:drawing>
        <wp:inline distT="0" distB="0" distL="0" distR="0"
          xmlns:wp="http://schemas.openxmlformats.org/drawingml/wordprocessingDrawing">
          <wp:extent cx="${cx}" cy="${cy}"/>
          <wp:docPr id="1" name="WorkerSignature"/>
          <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:nvPicPr>
                  <pic:cNvPr id="1" name="signature.png"/>
                  <pic:cNvPicPr/>
                </pic:nvPicPr>
                <pic:blipFill>
                  <a:blip r:embed="${rId}"/>
                  <a:stretch><a:fillRect/></a:stretch>
                </pic:blipFill>
                <pic:spPr>
                  <a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                </pic:spPr>
              </pic:pic>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    </w:r>
  </w:p>`;
}

function formatYen(amount: number): string {
  return `${Math.round(amount).toLocaleString('ja-JP')} 円`;
}

export async function buildForm16DocxBytes(
  data: Form16EmploymentData,
  company: Partial<NyukanCompanyMaster>,
  person: Pick<NyukanPersonData, 'fullName' | 'industry' | 'jobCategory'>,
  bilingualLang: NyukanBilingualLang
): Promise<Uint8Array> {
  const model = buildForm16PrintModel(data, company, person, bilingualLang);
  const { dict } = model;

  const sigBytes = decodeDataUrlToUint8Array(model.signatureImageDataUrl);
  const sigDims = getPngDimensionsFromDataUrl(model.signatureImageDataUrl);
  const hasSignatureImage = Boolean(sigBytes && sigBytes.length > 32);

  // Page usable width = 11906 - 2 * 794 = 10318 twips (~182mm)
  const W_FULL = 10318;
  const W_LABEL = 2500;
  const W_LEFT = 3909;
  const W_RIGHT = 3909;

  const wpLinesXml = (wp: {
    nameJa: string;
    nameTr: string;
    addrJa: string;
    addrTr: string;
    phone: string;
  }) => {
    const parts: string[] = [];
    if (wp.nameJa || wp.nameTr) {
      parts.push(
        wPara(
          wRun(`事業所名：${wp.nameJa || '　'}`, { sizeHalfPt: 17, bold: true }) +
            (wp.nameTr ? '\n' : '') +
            (wp.nameTr ? wRun(`${dict.storeName}: ${wp.nameTr}`, { sizeHalfPt: 15, color: '334155' }) : ''),
          { spaceBefore: 15, spaceAfter: 15 }
        )
      );
    }
    if (wp.addrJa || wp.addrTr) {
      parts.push(
        wPara(
          wRun(`所在地：${wp.addrJa || '　'}`, { sizeHalfPt: 17 }) +
            (wp.addrTr ? '\n' : '') +
            (wp.addrTr ? wRun(`${dict.address}: ${wp.addrTr}`, { sizeHalfPt: 15, color: '334155' }) : ''),
          { spaceBefore: 15, spaceAfter: 15 }
        )
      );
    }
    if (wp.phone) {
      parts.push(
        wPara(
          wRun(`連絡先（TEL）：${wp.phone}`, { sizeHalfPt: 17 }) +
            wRun(`\n${dict.phone}: ${wp.phone}`, { sizeHalfPt: 15, color: '334155' }),
          { spaceBefore: 15, spaceAfter: 15 }
        )
      );
    }
    return parts.join('') || wPara(wRun('　', { sizeHalfPt: 17 }));
  };

  // Top Header Table
  const topHeaderRow = `<w:tr>${wCell(
    wPara(wRun('参考様式第１－６号', { sizeHalfPt: 18, bold: true }), { align: 'left' }),
    { widthTwips: 3600, noBorders: true }
  )}${wCell(
    wPara(
      wRun('雇　用　条　件　書', { sizeHalfPt: 26, bold: true }) +
        wRun(`\n${dict.docTitle}`, { sizeHalfPt: 17, color: '334155' }),
      { align: 'center' }
    ),
    { widthTwips: 4318, noBorders: true }
  )}${wCell(
    wPara(wRun(model.createdDateText, { sizeHalfPt: 17 }), { align: 'right' }),
    { widthTwips: 2400, noBorders: true }
  )}</w:tr>`;

  // Parties Table (Applicant & Employer)
  const partiesRows = [
    `<w:tr>${wCell(
      wPara(
        wRun('特定技能外国人氏名（殿）', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.workerLabel}`, { sizeHalfPt: 14, color: '475569' }),
        { align: 'left' }
      ),
      { widthTwips: W_LABEL, fill: 'F1F5F9' }
    )}${wCell(
      wPara(wRun(model.workerName || '　', { sizeHalfPt: 20, bold: true })),
      { widthTwips: W_FULL - W_LABEL }
    )}</w:tr>`,
    `<w:tr>${wCell(
      wPara(
        wRun('特定技能所属機関（事業主）', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.employerLabel}`, { sizeHalfPt: 14, color: '475569' }),
        { align: 'left' }
      ),
      { widthTwips: W_LABEL, fill: 'F1F5F9' }
    )}${wCell(
      wPara(
        wRun(model.companyName || '　', { sizeHalfPt: 18, bold: true }) +
          (model.companyAddressLine ? wRun(`\n所在地：${model.companyAddressLine}`, { sizeHalfPt: 16 }) : '') +
          (model.companyPhone ? wRun(`　TEL：${model.companyPhone}`, { sizeHalfPt: 16 }) : '')
      ),
      { widthTwips: W_FULL - W_LABEL }
    )}</w:tr>`,
  ];

  // Main Sections I - IX
  const bodyRows: string[] = [];

  // I. 雇用期間
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅰ．雇用期間', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec1}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun(model.contractPeriodJa, { sizeHalfPt: 17 }) +
          wRun(`\n${model.contractPeriodTr}`, { sizeHalfPt: 14, color: '334155' })
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // II. 就業の場所 (2 columns: 直接雇用 vs 変更の範囲)
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅱ．就業の場所', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec2}`, { sizeHalfPt: 14, color: '475569' }) +
          wRun(
            model.workplaceMode === 'add_store'
              ? `\n[事業所の追加 / ${dict.addedWorkplaceTag}]`
              : `\n[事業所の変更 / ${dict.changedWorkplaceTag}]`,
            { sizeHalfPt: 13, bold: true, color: '1E40AF' }
          )
      ),
      { widthTwips: W_LABEL, fill: 'EFF6FF', vAlign: 'top' }
    )}${wCell(
      wPara(
        wRun('（雇入れ直後 / 直接雇用）', { sizeHalfPt: 16, bold: true }) +
          wRun(` (${dict.directEmployment})`, { sizeHalfPt: 14, color: '475569' }),
        { spaceAfter: 40 }
      ) + wpLinesXml(model.leftWorkplace),
      { widthTwips: W_LEFT, vAlign: 'top' }
    )}${wCell(
      wPara(
        wRun('（変更の範囲）', { sizeHalfPt: 16, bold: true }) +
          wRun(` (${dict.changeScope})`, { sizeHalfPt: 14, color: '475569' }),
        { spaceAfter: 40 }
      ) +
        (model.rightWorkplace.noChangeChecked
          ? wPara(
              wRun('☑ 変更の可能性なし', { sizeHalfPt: 18, bold: true }) +
                wRun(`\n${dict.noScopeChange}`, { sizeHalfPt: 15, color: '334155' })
            )
          : wpLinesXml(model.rightWorkplace)),
      { widthTwips: W_RIGHT, vAlign: 'top' }
    )}</w:tr>`
  );

  // III. 従事すべき業務の内容
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅲ．従事すべき業務の内容', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec3}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun(model.jobSummaryJa || '　', { sizeHalfPt: 17, bold: true }) +
          (model.jobDetailJa ? wRun(`\n${model.jobDetailJa}`, { sizeHalfPt: 16 }) : '')
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // IV. 労働時間等
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅳ．労働時間等', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec4}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun(
          model.hoursChanged
            ? `☐ 変更なし　☑ 変更あり（${model.hoursDetailJa || '詳細は下記のとおり'}）`
            : '☑ 変更なし（現行雇用条件のとおり）　☐ 変更あり',
          { sizeHalfPt: 17 }
        ) +
          wRun(`\n${model.hoursChanged ? dict.hasChange : dict.noChange}`, {
            sizeHalfPt: 14,
            color: '334155',
          })
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // V. 休日
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅴ．休日', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec5}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun(
          model.holidaysChanged
            ? `☐ 変更なし　☑ 変更あり（${model.holidaysDetailJa || '詳細は下記のとおり'}）`
            : '☑ 変更なし（現行雇用条件のとおり）　☐ 変更あり',
          { sizeHalfPt: 17 }
        ) +
          wRun(`\n${model.holidaysChanged ? dict.hasChange : dict.noChange}`, {
            sizeHalfPt: 14,
            color: '334155',
          })
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // VI. 休暇
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅵ．休暇', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec6}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun(
          model.leaveChanged
            ? `☐ 変更なし　☑ 変更あり（${model.leaveDetailJa || '年次有給休暇ほか'}）`
            : '☑ 変更なし（現行雇用条件のとおり）　☐ 変更あり',
          { sizeHalfPt: 17 }
        ) +
          wRun(`\n${model.leaveChanged ? dict.hasChange : dict.noChange}`, {
            sizeHalfPt: 14,
            color: '334155',
          })
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // VII. 賃金
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅶ．賃金', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec7}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun(
          `${model.baseWageLabelJa}：${
            model.wageSummary.baseWageAmount > 0 ? formatYen(model.wageSummary.baseWageAmount) : '別紙１記載'
          }　／　賃金総額：${
            model.wageSummary.grossPay > 0 ? formatYen(model.wageSummary.grossPay) : '別紙１記載'
          }（詳細は別紙１（賃金の支払）のとおり）`,
          { sizeHalfPt: 17 }
        ) +
          (model.wageClosingLineJa ? wRun(`\n${model.wageClosingLineJa}`, { sizeHalfPt: 15 }) : '') +
          wRun(`\n${dict.wageDetailSeeBesshi1}`, { sizeHalfPt: 14, color: '334155' })
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // VIII. 退職に関する事項
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅷ．退職に関する事項', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec8}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun('自己都合退職の手続：退職する少なくとも30日前までに届け出ること。定年・解雇は就業規則による。', {
          sizeHalfPt: 16,
        }) + wRun(`\n${dict.retirementNote}`, { sizeHalfPt: 14, color: '334155' })
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // IX. その他
  bodyRows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('Ⅸ．その他', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.sec9}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: W_LABEL, fill: 'F8FAFC' }
    )}${wCell(
      wPara(
        wRun(model.socialInsuranceLineJa, { sizeHalfPt: 16 }) +
          (model.employerManagerLine ? wRun(`\n雇用労務責任者：${model.employerManagerLine}`, { sizeHalfPt: 16 }) : '') +
          wRun(`\n${dict.otherNote}`, { sizeHalfPt: 14, color: '334155' })
      ),
      { widthTwips: W_FULL - W_LABEL, gridSpan: 2 }
    )}</w:tr>`
  );

  // Recipient signature block
  const sigParagraphs =
    wPara(
      wRun('以上の雇用条件について説明を受け、十分に理解した上で同意しました。', { sizeHalfPt: 16 }),
      { spaceAfter: 30 }
    ) +
    wPara(
      wRun('受取人（署名）：', { sizeHalfPt: 18, bold: true }) +
        wRun(` ${dict.recipientSign}`, { sizeHalfPt: 15, color: '334155' }),
      { spaceAfter: 20 }
    ) +
    (hasSignatureImage
      ? wDrawingParagraph('rIdSig', sigDims.width, sigDims.height)
      : wPara(wRun('\n', { sizeHalfPt: 18 })));

  const signatureTable = wTable(
    [W_FULL],
    [`<w:tr>${wCell(sigParagraphs, { widthTwips: W_FULL, padTop: 80, padBottom: 90 })}</w:tr>`]
  );

  // Page 2: 別紙１（賃金の支払） ONLY — NO 別紙2
  const b1Cols = [3800, 4218, 2300];
  const b1Rows: string[] = [];

  b1Rows.push(
    `<w:tr>${wCell(
      wPara(
        wRun(`${model.baseWageLabelJa}`, { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.baseSalary}`, { sizeHalfPt: 14, color: '475569' })
      ),
      { widthTwips: b1Cols[0], fill: 'F8FAFC' }
    )}${wCell(
      wPara(wRun('基本給（所定労働時間に対する賃金）', { sizeHalfPt: 17 })),
      { widthTwips: b1Cols[1] }
    )}${wCell(
      wPara(
        wRun(model.wageSummary.baseWageAmount > 0 ? formatYen(model.wageSummary.baseWageAmount) : '　', {
          sizeHalfPt: 18,
          bold: true,
        }),
        { align: 'right' }
      ),
      { widthTwips: b1Cols[2] }
    )}</w:tr>`
  );

  // 2. 諸手当
  const allowanceRowsCount = Math.max(1, model.allowances.length + (model.fixedOvertimeHours > 0 || model.wageSummary.fixedOvertimePay > 0 ? 1 : 0));
  const allowanceItems: Array<{ name: string; amount: number }> = [
    ...model.allowances.map((a) => ({ name: a.name || '手当', amount: a.amount })),
    ...(model.fixedOvertimeHours > 0 || model.wageSummary.fixedOvertimePay > 0
      ? [
          {
            name: `固定残業代（${model.fixedOvertimeHours}時間分 / ${dict.fixedOvertime}）`,
            amount: model.wageSummary.fixedOvertimePay,
          },
        ]
      : []),
  ];
  if (allowanceItems.length === 0) {
    allowanceItems.push({ name: '（該当なし / なし）', amount: 0 });
  }

  allowanceItems.forEach((item, idx) => {
    b1Rows.push(
      `<w:tr>${
        idx === 0
          ? wCell(
              wPara(
                wRun('2. 諸手当の額及び計算方法', { sizeHalfPt: 17, bold: true }) +
                  wRun(`\n${dict.allowancesHeader}`, { sizeHalfPt: 14, color: '475569' })
              ),
              { widthTwips: b1Cols[0], fill: 'F8FAFC', vMerge: 'restart' }
            )
          : wCell('', { widthTwips: b1Cols[0], fill: 'F8FAFC', vMerge: 'continue' })
      }${wCell(wPara(wRun(item.name, { sizeHalfPt: 17 })), { widthTwips: b1Cols[1] })}${wCell(
        wPara(wRun(item.amount > 0 ? formatYen(item.amount) : '0 円', { sizeHalfPt: 17 }), { align: 'right' }),
        { widthTwips: b1Cols[2] }
      )}</w:tr>`
    );
  });
  void allowanceRowsCount;

  // 3. 賃金総額 (1 + 2)
  b1Rows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('3. 毎月支払われる賃金総額（１＋２）', { sizeHalfPt: 17, bold: true }) +
          wRun(`\n${dict.grossTotal}`, { sizeHalfPt: 14, color: '1E3A8A' })
      ),
      { widthTwips: b1Cols[0] + b1Cols[1], gridSpan: 2, fill: 'EFF6FF' }
    )}${wCell(
      wPara(wRun(formatYen(model.wageSummary.grossPay), { sizeHalfPt: 19, bold: true }), { align: 'right' }),
      { widthTwips: b1Cols[2], fill: 'EFF6FF' }
    )}</w:tr>`
  );

  // 4. 控除項目
  const deductionItems =
    model.deductions.length > 0 ? model.deductions : [{ id: 'none', name: '所得税・社会保険料等', amount: 0 }];
  deductionItems.forEach((item, idx) => {
    b1Rows.push(
      `<w:tr>${
        idx === 0
          ? wCell(
              wPara(
                wRun('4. 賃金支払時に控除する項目', { sizeHalfPt: 17, bold: true }) +
                  wRun(`\n${dict.deductionsHeader}`, { sizeHalfPt: 14, color: '475569' })
              ),
              { widthTwips: b1Cols[0], fill: 'F8FAFC', vMerge: 'restart' }
            )
          : wCell('', { widthTwips: b1Cols[0], fill: 'F8FAFC', vMerge: 'continue' })
      }${wCell(wPara(wRun(item.name, { sizeHalfPt: 17 })), { widthTwips: b1Cols[1] })}${wCell(
        wPara(wRun(item.amount > 0 ? formatYen(item.amount) : '0 円', { sizeHalfPt: 17 }), { align: 'right' }),
        { widthTwips: b1Cols[2] }
      )}</w:tr>`
    );
  });

  // 控除計 & 手取り支給額 (3 - 4)
  b1Rows.push(
    `<w:tr>${wCell(
      wPara(wRun('控除合計（４）', { sizeHalfPt: 17, bold: true })),
      { widthTwips: b1Cols[0] + b1Cols[1], gridSpan: 2, fill: 'F8FAFC' }
    )}${wCell(
      wPara(wRun(formatYen(model.wageSummary.deductionsTotal), { sizeHalfPt: 18, bold: true }), { align: 'right' }),
      { widthTwips: b1Cols[2], fill: 'F8FAFC' }
    )}</w:tr>`
  );
  b1Rows.push(
    `<w:tr>${wCell(
      wPara(
        wRun('手取り支給額（３－４）', { sizeHalfPt: 18, bold: true }) +
          wRun(`\n${dict.netPayLabel}`, { sizeHalfPt: 14, color: '065F46' })
      ),
      { widthTwips: b1Cols[0] + b1Cols[1], gridSpan: 2, fill: 'ECFDF5' }
    )}${wCell(
      wPara(wRun(formatYen(model.wageSummary.netPay), { sizeHalfPt: 20, bold: true, color: '065F46' }), {
        align: 'right',
      }),
      { widthTwips: b1Cols[2], fill: 'ECFDF5' }
    )}</w:tr>`
  );

  // Payment schedule footer row inside Besshi 1
  if (model.wageClosingLineJa) {
    b1Rows.push(
      `<w:tr>${wCell(
        wPara(
          wRun(model.wageClosingLineJa, { sizeHalfPt: 16 }) +
            wRun(`\n${dict.closingPayNote}`, { sizeHalfPt: 13, color: '475569' })
        ),
        { widthTwips: W_FULL, gridSpan: 3 }
      )}</w:tr>`
    );
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${wTable([3600, 4318, 2400], [topHeaderRow], false)}
    ${wPara(wRun('', { sizeHalfPt: 8 }), { spaceBefore: 0, spaceAfter: 30 })}
    ${wTable([W_LABEL, W_FULL - W_LABEL], partiesRows, true)}
    ${wPara(wRun('', { sizeHalfPt: 8 }), { spaceBefore: 0, spaceAfter: 30 })}
    ${wTable([W_LABEL, W_LEFT, W_RIGHT], bodyRows, true)}
    ${wPara(wRun('', { sizeHalfPt: 8 }), { spaceBefore: 0, spaceAfter: 40 })}
    ${signatureTable}
    <w:p><w:r><w:br w:type="page"/></w:r></w:p>
    ${wPara(
      wRun('別紙１（賃金の支払）', { sizeHalfPt: 22, bold: true }) +
        wRun(`\n${dict.besshi1Title}`, { sizeHalfPt: 16, color: '334155' }),
      { align: 'center', spaceBefore: 40, spaceAfter: 80 }
    )}
    ${wTable(b1Cols, b1Rows, true)}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="794" w:right="794" w:bottom="794" w:left="794" w:header="400" w:footer="400" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="MS Mincho" w:eastAsia="ＭＳ 明朝" w:hAnsi="MS Mincho" w:cs="MS Mincho"/>
        <w:sz w:val="18"/><w:szCs w:val="18"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${hasSignatureImage ? '<Default Extension="png" ContentType="image/png"/>' : ''}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`.replace(
    'spreadsheetml.styles+xml',
    'wordprocessingml.styles+xml'
  );

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  ${
    hasSignatureImage
      ? '<Relationship Id="rIdSig" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/signature.png"/>'
      : ''
  }
</Relationships>`;

  const zip = new JSZip();
  zip.file('[Content_Types].xml', contentTypesXml);
  zip.file('_rels/.rels', rootRelsXml);
  zip.file('word/document.xml', documentXml);
  zip.file('word/styles.xml', stylesXml);
  zip.file('word/_rels/document.xml.rels', docRelsXml);
  if (hasSignatureImage && sigBytes) {
    zip.file('word/media/signature.png', sigBytes);
  }

  return await zip.generateAsync({ type: 'uint8array' });
}

export async function exportForm16Docx(
  data: Form16EmploymentData,
  company: Partial<NyukanCompanyMaster>,
  person: Pick<NyukanPersonData, 'fullName' | 'industry' | 'jobCategory'>,
  bilingualLang: NyukanBilingualLang
): Promise<string> {
  const safeName = (person.fullName || company.companyName || 'Worker').replace(/[\\/:*?"<>|\s]+/g, '_');
  const fileName = `参考様式第1-6号_雇用条件書_${safeName}.docx`;
  const bytes = await buildForm16DocxBytes(data, company, person, bilingualLang);

  const blob = new Blob([bytes.buffer as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
  return fileName;
}
