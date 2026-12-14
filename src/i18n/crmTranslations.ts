import { STORAGE_KEYS } from '../data/seedData';
import type { Candidate, ResignationRecord } from '../types/crm';

export type UiLang = 'vi' | 'jp';

export function readStoredUiLang(): UiLang {
  try {
    const saved = localStorage.getItem(STORAGE_KEYS.UI_LANG);
    if (saved === 'jp' || saved === 'vi') return saved;
  } catch {
    // ignore storage errors
  }
  return 'vi';
}

export function saveStoredUiLang(lang: UiLang): void {
  try {
    localStorage.setItem(STORAGE_KEYS.UI_LANG, lang);
  } catch {
    // ignore storage errors
  }
}

export function isInvalidDisplayName(raw?: string | null): boolean {
  const s = String(raw || '').replace(/\s+/g, ' ').trim();
  if (!s) return true;
  const lower = s.toLowerCase();
  if (lower === 'undefined' || lower === 'null' || lower === 'none' || lower === 'n/a' || lower === '-') {
    return true;
  }
  // Reject date periods like "05/2026 – 10/2026", "2026/05 - 2026/10", "2025-04-01", "2026年5月"
  if (/^\d{1,4}\s*[\/.\-年]\s*\d{1,4}(\s*[–\-〜~～]\s*\d{1,4}(\s*[\/.\-年]\s*\d{1,4})*)?$/i.test(s)) {
    return true;
  }
  if (/\d{1,2}\/\d{4}\s*[–\-〜~～]\s*\d{1,2}\/\d{4}/.test(s)) {
    return true;
  }
  if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(s) && !/[A-Za-z\u3040-\u30ff\u4e00-\u9faf]{2,}/.test(s)) {
    return true;
  }
  // Pure digits / symbols
  if (/^[\d\s\/\-–—.,:;()~〜]+$/.test(s)) return true;
  return false;
}

export function getCandidateDisplayName(
  person: Partial<Candidate> | null | undefined,
  lang: UiLang = 'vi'
): string {
  const legal = String(person?.name || '').trim();
  if (!isInvalidDisplayName(legal)) return legal;
  const fb = String(person?.fbName || '').trim();
  if (!isInvalidDisplayName(fb)) return fb;
  return lang === 'jp' ? '名前未設定' : 'Chưa rõ tên';
}

export function getResignationDisplayName(
  record: Partial<ResignationRecord> | null | undefined,
  lang: UiLang = 'vi'
): string {
  const full = String(record?.fullName || '').trim();
  if (!isInvalidDisplayName(full)) return full;
  const fb = String(record?.fbName || '').trim();
  if (!isInvalidDisplayName(fb)) return fb;
  return lang === 'jp' ? '名前未設定' : 'Chưa rõ tên';
}

export const CRM_I18N = {
  vi: {
    brandTitle: 'Tokutei CRM',
    homeTooltip: 'Trang chủ',
    gasLocked: 'Khóa ghi đè GAS',
    gasUnlocked: 'Cho phép đồng bộ GAS',
    restoreData: 'Khôi phục dữ liệu',
    backupJson: 'Sao lưu JSON',
    linkMessenger: 'Liên kết Messenger FB',
    aiAssistant: 'Trợ lý AI',
    headerSummary: (candCount: number, schoolCount: number, compCount: number, slotCount: number) =>
      `Ứng viên ${candCount} · DHS ${schoolCount} · Tin tuyển dụng ${compCount} cty (${slotCount} vị trí)`,
    sidebarDatabase: 'Dữ liệu nguồn',
    sidebarWorkflow: 'Quy trình & Báo cáo',
    tabs: {
      allMobile: 'Ứng viên',
      allDesktop: 'Tất cả ứng viên',
      personal: 'FB cá nhân',
      company: 'Fanpage công ty',
      line: 'LINE',
      ptChannel: 'PT提携',
      other: 'Nguồn khác',
      school: 'Trường Nhật ngữ / DHS',
      schoolMobile: 'Trường Nhật ngữ',
      mendan: 'Lịch Mendan / PV',
      proposed: 'Đã tiến cử',
      resignation: 'Quản lý nghỉ việc',
      contractChange: 'Chuyển đổi HĐ / Nơi làm (3-1-1 / 1-6)',
      contractChangeMobile: 'Đổi HĐ (3-1-1)',
      weeklyFollowup: 'DS Tokutei đang shien (支援中)',
      weeklyFollowupMobile: 'Đang shien',
      pt: 'Đối tác PT',
      kyujin: 'Tin tuyển dụng',
      report: 'Báo cáo',
      reportDesktop: 'Báo cáo phân tích',
    },
    urgentShort: 'gấp',
    signOut: 'Đăng xuất',
    signInGoogle: 'Đăng nhập Google',
    signingIn: 'Đang đăng nhập...',
    homeLink: 'Trang chủ',

    // Filters
    searchPlaceholder: 'Tìm nhanh (Họ tên, FB, Mã Kintone, Mã đơn #078, Quốc tịch, Ngành, Công ty)...',
    allStatuses: 'Tất cả tiến độ',
    allIndustries: 'Ngành nghề (Tất cả)',
    allNationalities: 'Quốc tịch (Tất cả)',
    allProposedCompanies: 'Công ty đề xuất (Tất cả)',
    allProposedMonths: 'Tháng tiến cử (Tất cả)',
    resetFilters: 'Đặt lại lọc',
    autoFixNatBtn: 'Chuẩn hóa Quốc tịch tự động',
    autoFixNatToast: (n: number) =>
      n > 0
        ? `✅ Đã tự động chuẩn hóa quốc tịch cho ${n} hồ sơ.`
        : 'ℹ️ Toàn bộ hồ sơ đã có quốc tịch phù hợp.',
    dataCleanupBtn: 'Dọn dẹp dữ liệu (Lọc trùng & Phân loại kênh)',
    dataCleanupToast: (
      movedOther: number,
      movedCompany: number,
      movedLine: number,
      movedSchool: number,
      deduped: number,
      totalUnique: number,
      movedPt = 0
    ) => {
      const totalChanges = movedOther + movedCompany + movedLine + movedSchool + movedPt + deduped;
      if (totalChanges === 0) {
        return `ℹ️ Dữ liệu đã gọn gàng (${totalUnique} ứng viên, không có trùng lặp hay sai kênh).`;
      }
      return `✅ Đã dọn dữ liệu (${totalUnique} hồ sơ): Khác +${movedOther}, Fanpage +${movedCompany}, LINE +${movedLine}, PT +${movedPt}, Trường +${movedSchool}, gộp trùng ${deduped}.`;
    },
    mergeDupBtn: 'Gộp hồ sơ trùng tên',
    mergeDupToast: (mergedCount: number, totalAfter: number) =>
      mergedCount > 0
        ? `✅ Đã gộp ${mergedCount} hồ sơ trùng tên thành công (Còn ${totalAfter} ứng viên duy nhất).`
        : `ℹ️ Không phát hiện hồ sơ trùng tên nào (Tổng ${totalAfter} ứng viên).`,
    fbChatRegister: 'Đăng ký từ chat FB / LINE',
    newCandidate: '+ Thêm ứng viên',
    careFilters: {
      all: 'Tất cả',
      recent7: '7 ngày gần đây',
      scheduled: 'Có lịch hẹn',
      recentMendan: 'Mendan gần nhất',
      urgent: 'Cần follow-up gấp',
      declined: 'Từ chối',
    },
    declineReasonPlaceholder: 'Lọc theo lý do từ chối...',
    stageLabel: 'Giai đoạn:',
    stages: {
      all: 'Tất cả',
      proposed: 'Đang đề xuất',
      firstInterview: 'PV vòng 1',
      secondInterview: 'PV vòng 2',
      offer: 'Đậu (Naitei)',
      declined: 'Từ chối',
    },
    noCandidateMatch: 'Không có hồ sơ ứng viên nào khớp bộ lọc hiện tại.',

    // Candidate Card
    channelPersonal: 'FB cá nhân',
    channelCompany: 'Fanpage cty',
    channelLine: 'LINE',
    channelPt: 'PT提携',
    channelOther: 'Nguồn khác',
    channelSchool: 'Du học sinh',
    kintoneLabel: 'Mã Kintone',
    ptPartnerLabel: 'Tên đối tác PT',
    ptPartnerPlaceholder: 'Chọn hoặc nhập tên đối tác PT...',
    proposalDateLabel: 'Ngày đề xuất',
    visaRemainBadge: (days: number) => `🪪 Hạn thẻ còn ${days} ngày`,
    visaExpiredBadge: (days: number) => `🪪 Thẻ quá hạn ${days} ngày`,
    quickChannelTitle: 'Chuyển nhanh kênh nguồn',
    contactedPrefix: 'ĐÃ LIÊN HỆ',
    lastContactPrefix: 'LIÊN HỆ CUỐI:',
    proposedPrefix: 'ĐỀ XUẤT:',
    proposedCandidateBadge: '📋 Đề xuất dự kiến / Đang tư vấn:',
    stale7DaysBadge: '⏰ Quá 7 ngày - Cần kiểm tra',
    statusPrefix: 'TRẠNG THÁI:',
    quickStatusTitle: 'Đổi nhanh trạng thái tiến độ',
    contactedTodayBtn: '💬 Đã liên lạc hôm nay',
    markContactedTodayBtn: '💬 Đã liên lạc',
    suggestReplyBtn: 'Gợi ý trả lời',
    createRirekishoBtn: 'Tạo Rirekisho',
    editSavedRirekishoBtn: 'Xem / Sửa 履歴書 đã lưu',
    syncCalendarBtn: 'Đồng bộ Google Calendar',
    syncedCalendarBtn: 'Đã đồng bộ Calendar',
    syncingCalendarBtn: 'Đang đồng bộ...',
    syncCalendarTitleSynced: 'Đã đồng bộ Google Calendar · Bấm để cập nhật',
    syncCalendarTitleNew: 'Đồng bộ lịch Mendan / Phỏng vấn lên Google Calendar',
    openMessengerBtn: 'Mở Messenger',
    fbInboxBtn: 'Hộp thư FB',
    openCalendarBtn: 'Mở Calendar',
    editBtn: 'Sửa',
    deleteBtn: 'Xóa',
    cardLabels: {
      fbName: 'Tên Facebook',
      natVisa: 'Quốc tịch / Visa',
      langCert: 'Tiếng Nhật & Chứng chỉ',
      fieldArea: 'Ngành & Khu vực mong muốn',
      visaExp: 'Hạn thẻ ngoại kiều',
      mendan: 'Lịch Mendan / PV',
      school: 'Trường học',
      unset: 'Chưa cập nhật',
      ageUnit: 'tuổi',
      goal: 'Mục tiêu:',
      salaryExp: 'Lương kỳ vọng:',
      extraNotes: 'Ghi chú thêm',
      nextAction: 'Gợi ý tiếp theo:',
      missingCount: (n: number, items: string) => `Thiếu ${n} mục (${items})`,
      askMissingBtn: 'Xin thông tin thiếu',
      send3JobsBtn: 'Gửi 3 Job phù hợp nhất',
      postInterviewBtn: 'Hỏi thăm sau phỏng vấn',
      declineReason: 'Lý do từ chối:',
      editDeclineReason: 'Bổ sung / Sửa lý do',
    },
    jobMatch: {
      title: 'Gợi ý việc làm phù hợp',
      matchPct: (score: number) => `Khớp ${score}%`,
      hourlyPrefix: 'Lương giờ',
      createInviteBtn: 'Tạo tin mời ứng tuyển',
      copyAnonInviteBtn: '📩 Copy tin ẩn danh',
      alreadySentTag: 'Đã gửi tin',
      previewAnonBtn: 'Xem ẩn danh',
      proposeBtn: 'Đề xuất',
      alreadyProposedTag: '✅ Đã tiến cử',
      showMatchesBtn: (n: number) => `Hiện gợi ý việc làm phù hợp (${n})`,
      hideMatchesBtn: 'Thu gọn gợi ý việc làm',
      showMore: (moreCount: number) => `Xem thêm (+${moreCount} việc làm)`,
      collapse: 'Thu gọn',
    },

    // Right Sidebar
    systemAlerts: 'Cảnh báo hệ thống',
    messengerWebhook: 'Messenger Webhook',
    readyBadge: 'Sẵn sàng',
    copyUrl: 'Sao chép URL',
    openPage: 'Mở Page',
    nextPvMendan: 'Lịch PV / Mendan sắp tới',
    syncAllUpcoming: 'Đồng bộ toàn bộ lịch sắp tới',
    calendarOk: 'Calendar OK',
    remindScheduleBtn: 'Nhắn nhắc lịch',
    contactedShort: '💬 Đã liên lạc',
    updateCalendarBtn: 'Cập nhật Google Calendar',
    openShort: 'Mở',
    noUpcomingMendan: 'Hiện không có lịch Mendan / Phỏng vấn sắp tới.',
    criticalFollowup: 'Cần follow-up khẩn',
    clearFilterArrow: 'Bỏ lọc →',
    showAllUrgentArrow: (n: number) => `Xem tất cả ${n} hồ sơ →`,
    dailyFocusTitle: 'Việc cần làm hôm nay',
    dailyFocusEmpty: 'Tuyệt vời! Hiện không có việc quá hạn hay gấp trong hôm nay.',
    dailyFocusLabels: {
      overdue: (days: number, name: string) => `⚠️ Quá hạn nộp giấy tờ ${days} ngày: ${name}`,
      dueToday: (name: string) => `⚠️ Hạn nộp giấy tờ HÔM NAY: ${name}`,
      dueInDays: (days: number, name: string) => `⚠️ Sắp đến hạn nộp giấy tờ trong ${days} ngày: ${name}`,
      resigSub: (deadline: string, resigDate: string, comp: string) =>
        `Hạn ${deadline || '-'} (Nghỉ ${resigDate || '-'}) · ${comp}`,
      today: 'Hôm nay',
      tomorrow: 'Ngày mai',
      mendanFallback: 'Lịch Mendan',
      resigWarn: (name: string) => `Giấy tờ nghỉ việc: ${name}`,
      followup: (name: string) => `Follow-up: ${name}`,
      uncontactedFallback: 'Chưa liên hệ > 3 ngày',
      eigyoFollowup: (days: number, name: string) => `Hỏi tiến độ Eigyo (${days} ngày): ${name}`,
      visaExp: (name: string) => `Hạn thẻ ngoại kiều: ${name}`,
      visaExpired: (days: number, exp: string) => `Đã hết hạn ${days} ngày (${exp})`,
      visaRemain: (days: number, exp: string) => `Còn ${days} ngày (${exp})`,
    },

    // Kyujin Tab
    kyujin: {
      importMultiBtn: 'Nhập nhiều file (Excel / PDF / Word / CSV / Ảnh)',
      analyzing: 'Đang phân tích Kyujin...',
      pasteTextBtn: 'Dán văn bản Kyujin / Baito',
      deleteSelected: (n: number) => `Xóa đã chọn (${n})`,
      deleteAll: 'Xóa tất cả',
      searchPlaceholder: 'Tìm mã đơn (#078), công ty, khu vực, lĩnh vực, baito...',
      pasteTip:
        'Mẹo: Nhấn Ctrl+V để dán trực tiếp ảnh chụp màn hình tin tuyển dụng / Baito hoặc kéo thả nhiều file vào đây.',
      processing: (cur: number, total: number, label: string) =>
        `Đang xử lý ${cur}/${total}: ${label}`,
      statusAll: (n: number) => `Tất cả (${n})`,
      statusOpen: (n: number) => `Đang tuyển (${n})`,
      statusClosed: (n: number) => `Đã đóng (${n})`,
      hasBonus: (n: number) => `Có thưởng (${n})`,
      missingSalary: (n: number) => `⚠️ Lương: Cần xác nhận (${n})`,
      allSectors: 'Lĩnh vực lớn (Tất cả)',
      allIndustries: 'Ngành nghề (Tất cả)',
      allEmploymentTypes: (baitoCount: number) =>
        `Hình thức tuyển dụng (Tất cả · ${baitoCount} Baito)`,
      allFacilities: 'Loại hình Kaigo (Tất cả)',
      allShiftTypes: 'Hình thức ca làm (Tất cả)',
      shiftDayOnly: 'Chỉ ca ngày (日勤のみ)',
      shiftRotating: 'Ca xoay (シフト制)',
      shiftHasNight: 'Có ca đêm (夜勤あり)',
      emptyKyujin:
        'Chưa có tin tuyển dụng khớp bộ lọc. Bạn có thể tải nhiều file Excel/PDF/Word/CSV/Ảnh, dán văn bản hoặc nhấn Ctrl+V ảnh chụp tin tuyển dụng.',
      positionsCount: (n: number) => `${n} vị trí`,
      bulkPauseBtn: '⏸ Tạm dừng toàn bộ',
      bulkResumeBtn: '▶️ Mở lại toàn bộ',
      deleteCompany: 'Xóa công ty',
      exportAnon: 'Xuất ẩn danh',
      enterToSave: 'Enter để lưu',
      recruitingOpt: 'Đang tuyển',
      closedOpt: 'Đã đóng',
    },

    // PT Tab
    pt: {
      title: 'Quản lý Đối tác PT & Liên kết giới thiệu',
      subtitle: 'Quản lý tập trung thông tin liên hệ, điều kiện hoa hồng và ứng viên đang liên kết.',
      addBtn: '+ Thêm đối tác PT mới',
      contactLabel: 'Phụ trách:',
      specialtyLabel: 'Thế mạnh:',
      termsLabel: 'Điều kiện hợp tác / Chia sẻ:',
      linkedCandidates: (n: number) => `Ứng viên đang liên kết: ${n} người`,
    },

    // Report Tab
    report: {
      totalTalent: 'Tổng số nhân sự đăng ký',
      proposedCount: 'Đã tiến cử / Đang tuyển chọn',
      openSlots: 'Vị trí đang tuyển (Đang mở)',
      ptCount: 'Số đối tác PT liên kết',
      channelDist: (n: number) => `Cơ cấu nguồn ứng viên & Quốc tịch (Tổng ${n} người)`,
      lineChannel: 'LINE',
      ptChannel: 'PT提携',
      otherChannel: 'Nguồn khác / Giới thiệu',
      nationalityBreakdown: 'Chi tiết theo quốc tịch',
      statusPipeline: 'Phễu tiến độ tuyển chọn (6 giai đoạn chuẩn)',
      peopleUnit: 'người',
      companiesUnit: 'công ty',
      slotsUnit: 'vị trí',
      industryDist: 'Phân bố theo ngành nghề mong muốn',
      jlptDist: 'Phân bố theo trình độ tiếng Nhật (JLPT)',
      kyujinStatsTitle: 'Phân tích Trạng thái Đơn hàng, Thưởng & Nhà ở',
      openLabel: 'Đang tuyển',
      bonusLabel: 'Có thưởng',
      housingLabel: 'Có KTX / Nhà ở',
      kyujinByIndTitle: 'Số vị trí theo ngành (Đang tuyển / Có thưởng)',
      gasTitle: 'Cấu hình kết nối Google Apps Script (GAS)',
      copyGasCode: 'Sao chép mã GAS CalendarApp',
      syncToGas: 'Đồng bộ lên GAS',
      sending: 'Đang gửi...',
      copyBossSummaryBtn: '📋 Copy báo cáo tóm tắt cho sếp',
      copiedBossSummaryToast: '✅ Đã sao chép báo cáo tóm tắt gửi sếp!',
      monthlyStatsTitle: 'Thống kê Naitei & Nhập công ty theo tháng',
      channelSummaryTitle: 'Cơ cấu nguồn ứng viên (6 kênh)',
      sourceLabel: 'Kênh nguồn',
      countLabel: 'Số lượng',
      ratioLabel: 'Tỷ lệ',
      totalLabel: 'Tổng cộng',
      naiteiCountLabel: 'Naitei (Đậu)',
      joinedCountLabel: 'Nhập công ty / Chuẩn bị',
    },

    // View Switcher & List View & Drawer & Naitei/Jitai
    viewMode: {
      list: '📋 Dạng Bảng gọn',
      card: '🗂️ Dạng Thẻ',
    },
    listCols: {
      nameNat: 'Tên & Quốc tịch',
      companyIndustry: 'Công ty đề xuất & Ngành',
      status: 'Trạng thái tiến độ',
      nextDateVisa: 'Lịch hẹn / Hạn Visa',
      latestNote: 'Ghi chú gần nhất',
      detailBtn: 'Chi tiết',
    },
    proposedGroups: {
      inProgress: 'Đang xử lý',
      naitei: 'Đã có Naitei',
      joinedHandover: 'Đã nhập cty (Bàn giao)',
      failed: 'Trượt (Chờ đơn khác)',
      jitai: 'Jitai / Kết thúc',
      all: 'Tất cả',
    },
    jitaiSub: {
      all: 'Tất cả',
      otherAccepted: 'Đậu cty khác',
      noResponseClose: 'Mất liên lạc (≥3 lần)',
      naiteiJitai: 'Bỏ Naitei',
      midJitai: 'Hủy ngang',
      fail: 'Trượt',
      legacyDecline: 'Từ chối khác',
    },
    naiteiModal: {
      title: 'Cập nhật thông tin Naitei / Nhập công ty',
      subtitle: 'Lưu công ty nhận Naitei, lịch nhập công ty và hạn nộp hồ sơ Visa để hệ thống tự động nhắc trước 7 ngày.',
      companyLabel: 'Tên công ty nhận Naitei',
      companyPlaceholder: 'VD: ケアパートナー株式会社',
      joinDateLabel: 'Ngày dự kiến nhập công ty',
      visaDeadlineLabel: 'Hạn nộp hồ sơ xin Visa (nhắc trước 7 ngày)',
      confirmBtn: 'Lưu thông tin Naitei',
    },
    jitaiModal: {
      title: 'Ghi nhận lý do Jitai / Không đạt',
      subtitle: 'Hồ sơ sẽ tự động được chuyển sang tab [Jitai / Không đạt] để danh sách đang xử lý luôn gọn gàng.',
      reasonLabel: 'Lý do Jitai / Trượt',
      placeholder: 'VD: Lương chưa phù hợp, đổi ý chọn đơn gần nhà hơn, không đạt vòng phỏng vấn...',
      quickReasons: [
        'Lương / Điều kiện chưa đạt kỳ vọng',
        'Chọn công ty / đơn hàng khác',
        'Khu vực / Di chuyển xa',
        'Không đạt phỏng vấn (不合格)',
        'Lý do gia đình / Cá nhân',
      ],
      confirmBtn: 'Xác nhận & Chuyển tab Jitai',
    },
    drawer: {
      title: 'Hồ sơ chi tiết ứng viên',
      naiteiBannerTitle: 'Thông tin Naitei & Hồ sơ xin Visa',
      naiteiComp: 'Công ty nhận Naitei:',
      expectedJoin: 'Dự kiến nhập công ty:',
      visaDeadline: 'Hạn nộp hồ sơ Visa:',
    },
    visaSubLabels: {
      overdue: (days: number, name: string) => `⚠️ Quá hạn nộp hồ sơ xin Visa ${days} ngày: ${name}`,
      dueToday: (name: string) => `⚠️ Hạn nộp hồ sơ xin Visa HÔM NAY: ${name}`,
      dueInDays: (days: number, name: string) => `🛂 Sắp đến hạn nộp hồ sơ Visa (${days} ngày): ${name}`,
    },
    kyujinConds: {
      requiredLabel: 'Điều kiện bắt buộc:',
      ngLabel: 'Điều kiện NG:',
      editNgBtn: 'Sửa ĐK / NG',
    },
    rirekisho: {
      saveBtn: 'Lưu bản sửa CV (履歴書を保存)',
      autoSavedLabel: 'Đã tự động lưu',
      savedBannerTitle: 'Đang mở bản Rirekisho đã lưu',
      savedBannerSub: 'Bạn có thể xem, chỉnh sửa thêm hoặc xuất PDF / Excel ngay lập tức mà không cần tải lại file gốc.',
      overwriteUploadBtn: 'Tải lên CV mới để ghi đè',
      toggleChatFillBtn: 'Điền bổ sung từ Chat / Ghi chú',
      exportExcelBtn: 'Xuất Excel (.xlsx)',
      exportHtmlBtn: 'Tải HTML',
      printPdfBtn: 'Xuất / In PDF',
      photoBoxTitle: 'Ảnh chân dung',
      uploadPhotoBtn: 'Tải ảnh 3×4',
      changePhotoBtn: 'Đổi ảnh',
      removePhotoBtn: 'Xóa ảnh',
      sourceFileTag: 'File gốc:',
      lastExportTag: 'Đã xuất gần nhất:',
      savedToast: '✅ Đã lưu bản sửa CV (履歴書) vào hồ sơ ứng viên!',
      photoUploadedToast: '📸 Đã cập nhật & tự động lưu ảnh chân dung vào Rirekisho',
      excelExportedToast: (fileName: string) => `📊 Đã xuất file Excel "${fileName}"`,
    },

    // Common & Toasts
    close: 'Đóng',
    cancel: 'Hủy',
    save: 'Lưu',
    copy: 'Sao chép',
    cornerResigTitle: (n: number) => `Nhắc hạn giấy tờ nghỉ việc (${n} hồ sơ)`,
    viewAndHandleNow: 'Xem & xử lý ngay',
    enableNotify: 'Bật thông báo',
    toasts: {
      contactedUpdated: (name: string, date: string) =>
        `✅ Đã cập nhật ngày liên hệ cuối của ${name} thành hôm nay (${date})`,
      statusUpdated: (st: string) => `✅ Đã chuyển trạng thái sang "${st}"`,
      proposedSet: (name: string, company: string) =>
        `📨 Đã đánh dấu đề xuất "${company}" cho ${name}`,
      gasLockedOn: '🔒 Đã bật khóa bảo vệ ghi đè GAS',
      gasLockedOff: '🔓 Đã mở khóa đồng bộ GAS',
      profileSavedNew: '✅ Đã thêm hồ sơ ứng viên mới',
      profileSavedEdit: '✅ Đã cập nhật hồ sơ ứng viên',
      deletedCandidate: '🗑️ Đã xóa hồ sơ ứng viên',
      copiedInvite: (score: number) => `📋 Đã tạo & sao chép tin mời ứng tuyển (${score}% khớp)`,
      copyFailed: '⚠️ Không thể sao chép tự động',
    },
  },

  jp: {
    brandTitle: 'Tokutei CRM',
    homeTooltip: 'ホーム',
    gasLocked: 'GAS上書き保護中',
    gasUnlocked: 'GAS同期許可中',
    restoreData: 'データ復元',
    backupJson: 'バックアップ保存',
    linkMessenger: 'FB Messenger連携',
    aiAssistant: 'AIアシスタント',
    headerSummary: (candCount: number, schoolCount: number, compCount: number, slotCount: number) =>
      `相談者 ${candCount}名 · 留学生 ${schoolCount}名 · 求人 ${compCount}社 (${slotCount}枠)`,
    sidebarDatabase: 'データベース',
    sidebarWorkflow: 'ワークフロー',
    tabs: {
      allMobile: '求職者一覧',
      allDesktop: 'すべての求職者',
      personal: 'FB個人',
      company: 'FB会社公式',
      line: 'LINE',
      ptChannel: 'PT提携',
      other: 'その他・直接紹介',
      school: '日本語学校・留学生',
      schoolMobile: '日本語学校',
      mendan: '面談・面接予定',
      proposed: '推薦済み',
      resignation: '退職者管理',
      contractChange: '契約変更・転籍管理 (3-1-1 / 1-6)',
      contractChangeMobile: '契約変更 (3-1-1)',
      weeklyFollowup: '支援中特定技能一覧',
      weeklyFollowupMobile: '支援中一覧',
      pt: 'PT提携管理',
      kyujin: '求人一覧',
      report: 'レポート',
      reportDesktop: '分析レポート',
    },
    urgentShort: '急',
    signOut: 'ログアウト',
    signInGoogle: 'Googleでログイン',
    signingIn: 'ログイン中...',
    homeLink: 'ホーム',

    // Filters
    searchPlaceholder: 'クイック検索（氏名・FB名・Kintone番号・求人番号 #078・国籍・分野・企業名）...',
    allStatuses: 'すべての進捗',
    allIndustries: '希望分野（すべて）',
    allNationalities: '国籍（すべて）',
    allProposedCompanies: '推薦企業（すべて）',
    allProposedMonths: '提案月（すべて）',
    resetFilters: 'リセット',
    autoFixNatBtn: '国籍を一括自動補正',
    autoFixNatToast: (n: number) =>
      n > 0
        ? `✅ ${n}名の国籍を自動補正しました。`
        : 'ℹ️ 補正が必要なプロフィールはありませんでした。',
    dataCleanupBtn: 'データ整理（重複・流入経路の自動再分類）',
    dataCleanupToast: (
      movedOther: number,
      movedCompany: number,
      movedLine: number,
      movedSchool: number,
      deduped: number,
      totalUnique: number,
      movedPt = 0
    ) => {
      const totalChanges = movedOther + movedCompany + movedLine + movedSchool + movedPt + deduped;
      if (totalChanges === 0) {
        return `ℹ️ 重複や流入経路の誤分類はありません（全${totalUnique}名）。`;
      }
      return `✅ データ整理完了（合計${totalUnique}名）: その他へ ${movedOther}名 / FB会社公式へ ${movedCompany}名 / LINEへ ${movedLine}名 / PT提携へ ${movedPt}名 / 日本語学校へ ${movedSchool}名 / 重複統合 ${deduped}件`;
    },
    mergeDupBtn: '重複プロフィール統合',
    mergeDupToast: (mergedCount: number, totalAfter: number) =>
      mergedCount > 0
        ? `✅ ${mergedCount}件の重複プロフィールを統合しました（現在 ${totalAfter}名）。`
        : `ℹ️ 重複する氏名のプロフィールはありませんでした（全${totalAfter}名）。`,
    fbChatRegister: 'FB / LINEチャット登録',
    newCandidate: '+ 新規相談者登録',
    careFilters: {
      all: 'すべて表示',
      recent7: '最近7日',
      scheduled: '面談予定あり',
      recentMendan: '直近面談順',
      urgent: '要至急フォロー',
      declined: '辞退者',
    },
    declineReasonPlaceholder: '辞退理由で絞り込み...',
    stageLabel: '選考段階:',
    stages: {
      all: 'すべて',
      proposed: '企業提案中',
      firstInterview: '1次面接',
      secondInterview: '2次面接',
      offer: '内定',
      declined: '辞退',
    },
    noCandidateMatch: '条件に一致する相談者データがありません。',

    // Candidate Card
    channelPersonal: 'FB個人',
    channelCompany: 'FB会社公式',
    channelLine: 'LINE',
    channelPt: 'PT提携',
    channelOther: 'その他',
    channelSchool: '留学生',
    kintoneLabel: 'Kintone管理番号',
    ptPartnerLabel: 'PTパートナー名',
    ptPartnerPlaceholder: 'PTパートナー名を選択または入力...',
    proposalDateLabel: '提案日',
    visaRemainBadge: (days: number) => `🪪 在留期限残り${days}日`,
    visaExpiredBadge: (days: number) => `🪪 在留期限超過${days}日`,
    quickChannelTitle: 'チャネルを切り替え',
    contactedPrefix: '連絡済',
    lastContactPrefix: '最終連絡:',
    proposedPrefix: '推薦企業:',
    proposedCandidateBadge: '📋 提案候補・求人提示中:',
    stale7DaysBadge: '⏰ 7日経過・要確認',
    statusPrefix: '進捗:',
    quickStatusTitle: '進捗ステータスを1タップ変更',
    contactedTodayBtn: '本日連絡済',
    markContactedTodayBtn: '今日連絡済み',
    suggestReplyBtn: '返信文提案',
    createRirekishoBtn: '履歴書作成',
    editSavedRirekishoBtn: '保存済み履歴書を確認・編集',
    syncCalendarBtn: 'Googleカレンダー同期',
    syncedCalendarBtn: 'カレンダー同期済',
    syncingCalendarBtn: '同期中...',
    syncCalendarTitleSynced: 'Googleカレンダー同期済・クリックで更新',
    syncCalendarTitleNew: '面談・面接予定をGoogleカレンダーに同期',
    openMessengerBtn: 'Messengerを開く',
    fbInboxBtn: 'FBメッセージ',
    openCalendarBtn: 'カレンダーを開く',
    editBtn: '編集',
    deleteBtn: '削除',
    cardLabels: {
      fbName: 'FBアカウント名',
      natVisa: '国籍・在留資格',
      langCert: '日本語・資格',
      fieldArea: '希望分野・エリア',
      visaExp: '在留期限',
      mendan: '面談・面接予定',
      school: '在籍校',
      unset: '未設定',
      ageUnit: '歳',
      goal: '目標:',
      salaryExp: '希望給与:',
      extraNotes: '補足メモ',
      nextAction: '次のアクション:',
      missingCount: (n: number, items: string) => `未確認 ${n}件 (${items})`,
      askMissingBtn: '不足情報を確認',
      send3JobsBtn: '最適求人3件を送信',
      postInterviewBtn: '面接後フォロー',
      declineReason: '辞退理由:',
      editDeclineReason: '理由を追記・修正',
    },
    jobMatch: {
      title: 'おすすめ求人マッチング',
      matchPct: (score: number) => `一致 ${score}%`,
      hourlyPrefix: '時給',
      createInviteBtn: '応募案内文を作成',
      copyAnonInviteBtn: '📩 匿名求人をコピー',
      alreadySentTag: '既提案',
      previewAnonBtn: '匿名プレビュー',
      proposeBtn: '推薦する',
      alreadyProposedTag: '✅ 推薦済み',
      showMatchesBtn: (n: number) => `おすすめ求人マッチングを表示 (${n}件)`,
      hideMatchesBtn: 'マッチング求人を閉じる',
      showMore: (moreCount: number) => `もっと見る (+${moreCount}件)`,
      collapse: '閉じる',
    },

    // Right Sidebar
    systemAlerts: 'システムアラート',
    messengerWebhook: 'Messenger Webhook',
    readyBadge: '稼働中',
    copyUrl: 'URLコピー',
    openPage: 'ページを開く',
    nextPvMendan: '直近の面談・面接',
    syncAllUpcoming: '直近予定を一括同期',
    calendarOk: '同期済',
    remindScheduleBtn: 'リマインド文',
    contactedShort: '連絡済',
    updateCalendarBtn: 'Googleカレンダー更新',
    openShort: '開く',
    noUpcomingMendan: '直近の面談・面接予定はありません。',
    criticalFollowup: '要至急フォロー',
    clearFilterArrow: '絞り込みを解除 →',
    showAllUrgentArrow: (n: number) => `全${n}名を表示 →`,
    dailyFocusTitle: '本日のタスク',
    dailyFocusEmpty: '本日対応が必要な期限切れ・至急タスクはありません。',
    dailyFocusLabels: {
      overdue: (days: number, name: string) => `⚠️ 書類期限超過（${days}日）: ${name}`,
      dueToday: (name: string) => `⚠️ 書類提出期限 本日: ${name}`,
      dueInDays: (days: number, name: string) => `⚠️ 書類提出期限まで残り${days}日: ${name}`,
      resigSub: (deadline: string, resigDate: string, comp: string) =>
        `期限 ${deadline || '-'} (退職 ${resigDate || '-'}) · ${comp}`,
      today: '本日',
      tomorrow: '明日',
      mendanFallback: '面談予定',
      resigWarn: (name: string) => `退職書類手続: ${name}`,
      followup: (name: string) => `フォロー: ${name}`,
      uncontactedFallback: '3日以上未連絡',
      eigyoFollowup: (days: number, name: string) => `営業へ進捗確認（${days}日経過）: ${name}`,
      visaExp: (name: string) => `在留期限注意: ${name}`,
      visaExpired: (days: number, exp: string) => `期限切れ ${days}日 (${exp})`,
      visaRemain: (days: number, exp: string) => `残り ${days}日 (${exp})`,
    },

    // Kyujin Tab
    kyujin: {
      importMultiBtn: '複数ファイル一括読込 (Excel / PDF / Word / CSV / 画像)',
      analyzing: '求人票を解析中...',
      pasteTextBtn: '求人テキスト貼り付け',
      deleteSelected: (n: number) => `選択削除 (${n})`,
      deleteAll: '全件削除',
      searchPlaceholder: '案件番号(#078)・企業名・エリア・業種・仕事内容で検索...',
      pasteTip:
        'ヒント：求人画面のスクリーンショットを Ctrl+V で貼り付け、または複数ファイルをドラッグ＆ドロップできます。',
      processing: (cur: number, total: number, label: string) =>
        `処理中 ${cur}/${total}: ${label}`,
      statusAll: (n: number) => `すべて (${n})`,
      statusOpen: (n: number) => `募集中 (${n})`,
      statusClosed: (n: number) => `募集終了 (${n})`,
      hasBonus: (n: number) => `賞与あり (${n})`,
      missingSalary: (n: number) => `⚠️ 給与: 要確認 (${n})`,
      allSectors: '大分類（すべて）',
      allIndustries: '業種（すべて）',
      allEmploymentTypes: (baitoCount: number) =>
        `雇用形態（すべて · アルバイト ${baitoCount}件）`,
      allFacilities: '介護施設形態（すべて）',
      allShiftTypes: '勤務形態（すべて）',
      shiftDayOnly: '日勤のみ',
      shiftRotating: 'シフト制',
      shiftHasNight: '夜勤あり',
      emptyKyujin:
        '条件に一致する求人情報がありません。Excel/PDF/Word/CSV/画像の読み込み、テキスト貼り付け、またはCtrl+Vで登録できます。',
      positionsCount: (n: number) => `${n}枠`,
      bulkPauseBtn: '⏸ 一括募集終了',
      bulkResumeBtn: '▶️ 一括再開',
      deleteCompany: '企業を削除',
      exportAnon: '匿名求人出力',
      enterToSave: 'Enterで保存',
      recruitingOpt: '募集中',
      closedOpt: '募集終了',
    },

    // PT Tab
    pt: {
      title: 'PT提携・連携管理（パートナー機関・紹介連携）',
      subtitle: '提携PTの連絡先・報酬条件・関連相談者や求人の連携状況を一元管理します。',
      addBtn: '＋ 新規PT提携先を追加',
      contactLabel: '担当:',
      specialtyLabel: '得意分野:',
      termsLabel: '契約・シェア条件:',
      linkedCandidates: (n: number) => `連携中の相談者: ${n} 名`,
    },

    // Report Tab
    report: {
      totalTalent: '登録人材総数',
      proposedCount: '企業提案済み・選考中',
      openSlots: '保有求人枠（募集中）',
      ptCount: '提携PT機関数',
      channelDist: (n: number) => `チャネル別・国籍別 登録人材構成（計 ${n} 名）`,
      lineChannel: 'LINE',
      ptChannel: 'PT提携',
      otherChannel: 'その他・直接紹介',
      nationalityBreakdown: '国籍別内訳',
      statusPipeline: '選考パイプライン（6段階）',
      peopleUnit: '名',
      companiesUnit: '社',
      slotsUnit: '枠',
      industryDist: '希望分野別 人材分布',
      jlptDist: '日本語レベル（JLPT）別 人材分布',
      kyujinStatsTitle: '求人票ステータス・賞与・住宅サポート分析',
      openLabel: '募集中',
      bonusLabel: '賞与あり',
      housingLabel: '寮・社宅あり',
      kyujinByIndTitle: '分野別 求人枠数（募集中 / 賞与あり内訳）',
      gasTitle: 'Google Apps Script (GAS) 連携設定',
      copyGasCode: 'GAS CalendarAppコードをコピー',
      syncToGas: 'GASへ同期送信',
      sending: '送信中...',
      copyBossSummaryBtn: '📋 上司報告用サマリーをコピー',
      copiedBossSummaryToast: '✅ 上司報告用サマリーをコピーしました！',
      monthlyStatsTitle: '月別 内定・入社実績',
      channelSummaryTitle: '流入チャネル別内訳（全6チャネル）',
      sourceLabel: 'チャネル',
      countLabel: '人数',
      ratioLabel: '構成比',
      totalLabel: '合計',
      naiteiCountLabel: '内定',
      joinedCountLabel: '入社・準備',
    },

    // View Switcher & List View & Drawer & Naitei/Jitai
    viewMode: {
      list: '📋 リスト表示',
      card: '🗂️ カード表示',
    },
    listCols: {
      nameNat: '氏名・国籍',
      companyIndustry: '推薦先企業・分野',
      status: '進捗ステータス',
      nextDateVisa: '次回予定・在留期限',
      latestNote: '最新メモ',
      detailBtn: '詳細',
    },
    proposedGroups: {
      inProgress: '進行中',
      naitei: '内定・入社準備',
      joinedHandover: '入社完了（引継ぎ済）',
      failed: '不合格 (他案件可)',
      jitai: '辞退・他社決定',
      all: 'すべて',
    },
    jitaiSub: {
      all: 'すべて',
      otherAccepted: '他社内定・支援終了',
      noResponseClose: '辞退・終了（連絡不通）',
      naiteiJitai: '内定辞退',
      midJitai: '選考中辞退',
      fail: '不合格',
      legacyDecline: 'その他辞退',
    },
    naiteiModal: {
      title: '内定・入社準備情報の登録',
      subtitle: '内定先企業名・入社予定日・ビザ申請書類の提出期限を登録すると、期限7日前に「本日のタスク」へ自動通知されます。',
      companyLabel: '内定先企業名',
      companyPlaceholder: '例：ケアパートナー株式会社',
      joinDateLabel: '入社予定日',
      visaDeadlineLabel: 'ビザ申請書類の提出期限（7日前自動リマインド）',
      confirmBtn: '内定情報を保存',
    },
    jitaiModal: {
      title: '辞退・不合格理由の記録',
      subtitle: '保存後、求職者は自動的に「辞退・終了」タブへ移動し、進行中リストが整理されます。',
      reasonLabel: '辞退・不合格理由',
      placeholder: '例：給与条件が合わず、他社選考を優先、面接不合格など...',
      quickReasons: [
        '給与・待遇条件が合わなかった',
        '他社・別案件に決定',
        '勤務エリア・通勤条件',
        '企業面接で不合格',
        '家庭・個人の都合',
      ],
      confirmBtn: '確定して辞退・終了へ移動',
    },
    drawer: {
      title: '求職者詳細プロフィール',
      naiteiBannerTitle: '内定・ビザ申請スケジュール',
      naiteiComp: '内定先:',
      expectedJoin: '入社予定:',
      visaDeadline: 'ビザ書類期限:',
    },
    visaSubLabels: {
      overdue: (days: number, name: string) => `⚠️ ビザ申請書類 期限超過（${days}日）: ${name}`,
      dueToday: (name: string) => `⚠️ ビザ申請書類 提出期限 本日: ${name}`,
      dueInDays: (days: number, name: string) => `🛂 ビザ申請書類 提出期限まで残り${days}日: ${name}`,
    },
    kyujinConds: {
      requiredLabel: '必須条件:',
      ngLabel: 'NG・除外条件:',
      editNgBtn: '条件・NG編集',
    },
    rirekisho: {
      saveBtn: '履歴書を保存',
      autoSavedLabel: '自動保存済',
      savedBannerTitle: '保存済みの履歴書を表示中',
      savedBannerSub: '再アップロード不要で、このまま内容の編集やPDF・Excel出力がすぐに行えます。',
      overwriteUploadBtn: '新しいCVで上書き',
      toggleChatFillBtn: 'チャットから追記',
      exportExcelBtn: 'Excel出力 (.xlsx)',
      exportHtmlBtn: 'HTML保存',
      printPdfBtn: '印刷 / PDF保存',
      photoBoxTitle: '証明写真',
      uploadPhotoBtn: '写真を選択',
      changePhotoBtn: '写真変更',
      removePhotoBtn: '削除',
      sourceFileTag: '元ファイル:',
      lastExportTag: '最終出力:',
      savedToast: '✅ 編集した履歴書を求職者データに保存しました！',
      photoUploadedToast: '📸 証明写真を更新し、履歴書へ自動保存しました',
      excelExportedToast: (fileName: string) => `📊 Excelファイル「${fileName}」を出力しました`,
    },

    // Common & Toasts
    close: '閉じる',
    cancel: 'キャンセル',
    save: '保存',
    copy: 'コピー',
    cornerResigTitle: (n: number) => `退職者書類の提出期限リマインド (${n}件)`,
    viewAndHandleNow: '確認・対応する',
    enableNotify: '通知を有効化',
    toasts: {
      contactedUpdated: (name: string, date: string) =>
        `✅ ${name} さんの最終連絡日を本日（${date}）に更新しました`,
      statusUpdated: (st: string) => `✅ ステータスを「${st}」に更新しました`,
      proposedSet: (name: string, company: string) =>
        `📨 ${name} さんに「${company}」を推薦済みに設定しました`,
      gasLockedOn: '🔒 GAS上書き保護を有効にしました',
      gasLockedOff: '🔓 GAS上書き保護を解除しました（同期可能）',
      profileSavedNew: '✅ 新規相談者を登録しました',
      profileSavedEdit: '✅ プロフィールを更新しました',
      deletedCandidate: '🗑️ 削除しました',
      copiedInvite: (score: number) =>
        `📋 匿名応募案内文を作成＆コピーしました（一致度 ${score}%）`,
      copyFailed: '⚠️ クリップボードへのコピーに失敗しました',
    },
  },
} as const;
