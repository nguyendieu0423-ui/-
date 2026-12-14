import type {
  Candidate,
  ContractChangeRecord,
  KyujinCompany,
  ResignationRecord,
  WeeklyFollowupRecord,
} from '../types/crm';
import {
  getEffectiveProposedCompany,
  isActualProposedRecord,
  mapJobChangeReasonToShortLabel,
  normalizeCandidateVisaStatus,
  normalizeKyujinCompanyName,
} from './crmHelpers';
import { toUppercaseUnaccentedName } from './dailySpeedupHelpers';
import { aggregateKyujinRankSummary } from './kyujinBenchmarkHelpers';
import { getJstTodayYmd, normalizeFlexibleDateToYmd } from './resignationHelpers';

export interface DailyNippoSummaryStats {
  targetYmd: string;
  snsInquiryCount: number;
  mendanHeldCount: number;
  mendanBookedCount: number;
  proposedCount: number;
  rirekishoCount: number;
  fbPostedCompanyCount: number;
  fbPostedSlotCount: number;
  shienFollowupCount: number;
}

export interface DailyNippoResult {
  reportText: string;
  stats: DailyNippoSummaryStats;
  postedCompanies: string[];
}

const VI_DIACRITIC_RX =
  /[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđÀÁẠẢÃÂẦẤẬẨẪĂẰẮẶẲẴÈÉẸẺẼÊỀẾỆỂỄÌÍỊỈĨÒÓỌỎÕÔỒỐỘỔỖƠỜỚỢỞỠÙÚỤỦŨƯỪỨỰỬỮỲÝỴỶỸĐ]/g;

const VI_ASCII_FRAGMENT_RX =
  /\b(?:anh|em|chi|ban|minh|muon|luong|khu vuc|tim viec|chuyen viec|nhan viec|cong ty|da nghi|tot nghiep|hien tai|mong muon|ung vien|kinh nghiem|du hoc sinh|thuc tap sinh|chua co|thang|khong|duoc|nhung|nguoi|lam viec|nha hang|khach san|dieu duong|thuc pham|xay dung|ve sinh|tuyen|ho so|phong van|lien he|chu nhat|thu hai|thu ba|thu tu|thu nam|thu sau|thu bay)\b/i;

const JP_WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'] as const;

export function formatNippoJapaneseDateHeader(ymd: string): string {
  const clean = normalizeFlexibleDateToYmd(ymd) || getJstTodayYmd();
  const [y, m, d] = clean.split('-').map(Number);
  const dt = new Date(Date.UTC(y, (m || 1) - 1, d || 1));
  const wd = JP_WEEKDAYS[dt.getUTCDay()] || '';
  return `${m}月${d}日（${wd}）`;
}

export function utcIsoToJstYmd(iso?: string): string {
  const s = String(iso || '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const ms = Date.parse(s);
  if (!Number.isFinite(ms)) return normalizeFlexibleDateToYmd(s);
  return new Date(ms + 9 * 60 * 60 * 1000).toISOString().slice(0, 10);
}

function stripVietnameseDiacritics(str: string): string {
  return String(str || '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function containsVietnameseContent(str: string): boolean {
  const s = String(str || '');
  return VI_DIACRITIC_RX.test(s) || VI_ASCII_FRAGMENT_RX.test(s);
}

function hasMemoDateMention(memo: string | undefined, targetYmd: string, pattern?: RegExp): boolean {
  const text = String(memo || '');
  if (!text || !targetYmd) return false;
  const [y, m, d] = targetYmd.split('-');
  const slashFull = `${y}/${m}/${d}`;
  const shortSlash = `${Number(m)}/${Number(d)}`;
  const lines = text.split(/\r?\n/);
  return lines.some((line) => {
    const hasDate =
      line.includes(targetYmd) ||
      line.includes(slashFull) ||
      new RegExp(`(?:^|\\[|\\s)${shortSlash}(?:\\b|\\s|\\])`).test(line);
    if (!hasDate) return false;
    return pattern ? pattern.test(line) : true;
  });
}

function mapSingleIndustryToPureJapanese(rawToken: string): string {
  const s = String(rawToken || '').trim();
  if (!s) return '';
  if (/^(?:未設定|未入力|未定|不明|要確認|なし|無|-+|—+)$/i.test(s)) return '';

  if (
    /技人国|技術[・･\s]*人文知識|国際業務|通訳|翻訳|事務|エンジニア|システム開発|IT|kỹ\s*sư|phiên\s*dịch|biên\s*dịch|văn\s*phòng|kinh\s*doanh|bán\s*hàng/i.test(
      s
    )
  ) {
    return '技術・人文知識・国際業務';
  }
  if (/介護|特養|老健|デイサービス|グループホーム|有料老人|初任者研修|介護福祉士|kaigo|điều\s*dưỡng|dieu\s*duong|hộ\s*lý|ho\s*ly/i.test(s)) {
    return '介護';
  }
  if (/外食|飲食(?!料品)|レストラン|居酒屋|カフェ|ホール|キッチン|調理|nhà\s*hàng|nha\s*hang|quán\s*ăn|ẩm\s*thực/i.test(s)) {
    return '外食業';
  }
  if (/宿泊|ホテル|旅館|フロント|客室|ベッドメイク|khách\s*sạn|khach\s*san|lưu\s*trú/i.test(s)) {
    return '宿泊';
  }
  if (/飲食料品|食品製造|食品加工|食品工場|弁当|惣菜|製菓|精肉|食品|飲料|thực\s*phẩm|thuc\s*pham|chế\s*biến|che\s*bien|bento/i.test(s)) {
    return '飲食料品製造業';
  }
  if (/ビルクリーニング|ビルメン|建物清掃|ビル清掃|清掃|vệ\s*sinh|ve\s*sinh|cleaning/i.test(s)) {
    return 'ビルクリーニング';
  }
  if (/自動車運送|運送|トラック|ドライバー|配送|宅配|バス|タクシー|vận\s*tải|van\s*tai|lái\s*xe|lai\s*xe|tài\s*xế/i.test(s)) {
    return '自動車運送業';
  }
  if (/自動車整備|整備士|車整備|bảo\s*dưỡng\s*xe|sửa\s*xe/i.test(s)) {
    return '自動車整備';
  }
  if (/建設|建築|土木|足場|とび|型枠|鉄筋|内装|配管|電気工事|xây\s*dựng|xay\s*dung/i.test(s)) {
    return '建設';
  }
  if (/物流|倉庫|梱包|ピッキング|仕分け|kho\s*(?:vận|bãi)|logistics/i.test(s)) {
    return '物流・倉庫';
  }
  if (/素形材|産業機械|電気電子|製造業|工場|cơ\s*khí|điện\s*tử|nhà\s*máy/i.test(s)) {
    return '製造業';
  }
  if (/農業|農作業|耕種|畜産|酪農|nông\s*nghiệp|nong\s*nghiep/i.test(s)) {
    return '農業';
  }
  if (/漁業|養殖|ngư\s*nghiệp/i.test(s)) {
    return '漁業';
  }
  if (/航空|空港/i.test(s)) {
    return '航空';
  }
  if (/造船|舶用/i.test(s)) {
    return '造船・舶用工業';
  }
  if (/リネンサプライ|リネン/i.test(s)) {
    return 'リネンサプライ';
  }

  // Only keep literal industry if it contains Japanese characters and zero Vietnamese
  if (!containsVietnameseContent(s) && /[\u3040-\u30ff\u4e00-\u9faf]/.test(s) && s.length <= 20) {
    return s;
  }
  return '';
}

export function resolveJapaneseIndustryForNippo(person: Partial<Candidate> = {}): string {
  const rawInd = String(person.desiredIndustry || '').trim();
  if (rawInd) {
    const tokens = rawInd.split(/[,、・\/／\n|｜]+/).map((t) => t.trim()).filter(Boolean);
    for (const tok of tokens) {
      const mapped = mapSingleIndustryToPureJapanese(tok);
      if (mapped) return mapped;
    }
    const wholeMapped = mapSingleIndustryToPureJapanese(rawInd);
    if (wholeMapped) return wholeMapped;
  }

  const visa = normalizeCandidateVisaStatus(person.visaStatus || '');
  if (visa === '技術・人文知識・国際業務（技人国）') return '技術・人文知識・国際業務';
  if (visa === '介護（介護福祉士）') return '介護';

  const goalOrExam = `${person.conversionGoal || ''} ${person.passedExam || ''}`;
  const goalMapped = mapSingleIndustryToPureJapanese(goalOrExam);
  if (goalMapped) return goalMapped;

  return 'その他';
}

export function resolveJapaneseCandidateNameForNippo(person: Partial<Candidate> = {}): string {
  const isPlaceholderName = (v: string) =>
    !v ||
    /^(?:chưa\s*có|không\s*có|未登録|本名未登録|要確認|不明|-+)$/i.test(v) ||
    /chưa\s*có\s*họ\s*tên/i.test(v);

  const rawLegal = String(person.name || '')
    .replace(/\[[^\]]*\]/g, '')
    .trim();
  const rawFb = String(person.fbName || '')
    .replace(/\[[^\]]*\]/g, '')
    .trim();

  const chosen = !isPlaceholderName(rawLegal)
    ? rawLegal
    : !isPlaceholderName(rawFb)
    ? rawFb
    : '候補者';

  // Keep pure Japanese/Katakana names intact if they contain no Vietnamese diacritics; otherwise uppercase unaccented ASCII
  if (
    /[\u3040-\u30ff\u4e00-\u9faf]/.test(chosen) &&
    !containsVietnameseContent(chosen)
  ) {
    return chosen.replace(/\s+/g, ' ').trim();
  }

  const romaji = toUppercaseUnaccentedName(chosen)
    .replace(/[^A-Z0-9\s.-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return romaji || '候補者';
}

export function sanitizeJapaneseCompanyNameForNippo(rawName = ''): string {
  const normalized = normalizeKyujinCompanyName(String(rawName || '').trim());
  if (!normalized) return '';
  // Remove parenthetical or slash fragments that contain Vietnamese text
  let cleaned = normalized
    .replace(/[（(][^）)]*[）)]/g, (m) => (containsVietnameseContent(m) ? '' : m))
    .split(/[\/／|｜]/)
    .filter((part) => !containsVietnameseContent(part))
    .join(' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!cleaned) {
    cleaned = stripVietnameseDiacritics(normalized).replace(/\s+/g, ' ').trim();
  }
  if (VI_ASCII_FRAGMENT_RX.test(cleaned)) {
    cleaned = cleaned.replace(VI_ASCII_FRAGMENT_RX, '').replace(/\s+/g, ' ').trim();
  }
  return cleaned;
}

function summarizeIndustryMap(counts: Map<string, number>): string {
  const entries = Array.from(counts.entries()).sort((a, b) => {
    if (a[0] === 'その他' && b[0] !== 'その他') return 1;
    if (b[0] === 'その他' && a[0] !== 'その他') return -1;
    return b[1] - a[1];
  });
  return entries.map(([ind, cnt]) => `${ind} ${cnt}名`).join('、');
}

function summarizeIndustryMapCompact(counts: Map<string, number>): string {
  const entries = Array.from(counts.entries()).sort((a, b) => {
    if (a[0] === 'その他' && b[0] !== 'その他') return 1;
    if (b[0] === 'その他' && a[0] !== 'その他') return -1;
    return b[1] - a[1];
  });
  if (entries.length === 1) return entries[0][0];
  return entries.map(([ind, cnt]) => `${ind} ${cnt}名`).join('、');
}

function countByIndustry(people: Candidate[]): Map<string, number> {
  const map = new Map<string, number>();
  for (const p of people) {
    const ind = resolveJapaneseIndustryForNippo(p);
    map.set(ind, (map.get(ind) || 0) + 1);
  }
  return map;
}

function enforcePureJapaneseOutput(text: string): string {
  return String(text || '')
    .split('\n')
    .map((line) => {
      let out = line;
      if (VI_DIACRITIC_RX.test(out)) {
        out = stripVietnameseDiacritics(out);
      }
      if (VI_ASCII_FRAGMENT_RX.test(out)) {
        out = out.replace(VI_ASCII_FRAGMENT_RX, '').replace(/\s{2,}/g, ' ').trim();
      }
      return out;
    })
    .join('\n');
}

export function buildDailyNippoReport(params: {
  targetYmd: string;
  candidates: Candidate[];
  schoolStudents?: Candidate[];
  kyujins: KyujinCompany[];
  weeklyFollowups?: WeeklyFollowupRecord[];
  resignations?: ResignationRecord[];
  contractChanges?: ContractChangeRecord[];
}): DailyNippoResult {
  const targetYmd = normalizeFlexibleDateToYmd(params.targetYmd) || getJstTodayYmd();

  // Deduplicate combined candidates by id
  const candMap = new Map<string, Candidate>();
  [...(params.candidates || []), ...(params.schoolStudents || [])].forEach((c) => {
    if (c && c.id && !candMap.has(c.id)) {
      candMap.set(c.id, c);
    }
  });
  const allPeople = Array.from(candMap.values());

  // 1. SNS問い合わせ対応 (inquiry/contact handled on targetYmd)
  const snsInquiryPeople = allPeople.filter((c) => {
    if (normalizeFlexibleDateToYmd(c.lastContactDate) === targetYmd) return true;
    if (utcIsoToJstYmd(c.lastSentAt) === targetYmd) return true;
    if (!c.lastContactDate && utcIsoToJstYmd(c.updatedAt) === targetYmd) return true;
    if (
      hasMemoDateMention(
        c.memo,
        targetYmd,
        /新規|連絡|返信|問い合わせ|相談|FB|LINE|登録|送信済/i
      )
    ) {
      return true;
    }
    return false;
  });
  const snsIndMap = countByIndustry(snsInquiryPeople);
  const snsBreakdown = summarizeIndustryMap(snsIndMap);

  // 2. Direct Mendan scheduled/held on targetYmd (keep candidate name)
  const mendanHeldPeople = allPeople
    .filter((c) => normalizeFlexibleDateToYmd(c.mendanDate) === targetYmd)
    .sort((a, b) => String(a.mendanDate || '').localeCompare(String(b.mendanDate || '')));

  // 3. New Mendan appointments booked ON targetYmd
  const mendanBookedPeople = allPeople.filter((c) => {
    const mendanRaw = String(c.mendanDate || '').trim();
    if (!mendanRaw) return false;
    const mendanYmd = normalizeFlexibleDateToYmd(mendanRaw);
    if (normalizeFlexibleDateToYmd(c.mendanBookedDate) === targetYmd) return true;
    if (
      Array.isArray(c.lifecycleTimeline) &&
      c.lifecycleTimeline.some(
        (ev) => ev.stage === 'mendan' && normalizeFlexibleDateToYmd(ev.date) === targetYmd
      )
    ) {
      return true;
    }
    if (
      hasMemoDateMention(
        c.memo,
        targetYmd,
        /日程更新|面談:|面談予定|面談予約|面談設定|面談調整/
      )
    ) {
      return true;
    }
    if (
      !c.mendanBookedDate &&
      mendanYmd &&
      mendanYmd >= targetYmd &&
      (normalizeFlexibleDateToYmd(c.lastContactDate) === targetYmd ||
        utcIsoToJstYmd(c.updatedAt) === targetYmd)
    ) {
      return true;
    }
    return false;
  });
  const mendanBookedCompact = summarizeIndustryMapCompact(countByIndustry(mendanBookedPeople));

  // 4. Rirekisho created/updated on targetYmd (count + industry only, no names)
  const rirekishoPeople = allPeople.filter((c) => {
    if (utcIsoToJstYmd(c.savedRirekisho?.updatedAt) === targetYmd) return true;
    if (utcIsoToJstYmd(c.savedRirekisho?.exportedAt) === targetYmd) return true;
    if (
      hasMemoDateMention(c.memo, targetYmd, /履歴書/) &&
      (normalizeFlexibleDateToYmd(c.lastContactDate) === targetYmd ||
        utcIsoToJstYmd(c.updatedAt) === targetYmd)
    ) {
      return true;
    }
    return false;
  });
  const rirekishoBreakdown = summarizeIndustryMap(countByIndustry(rirekishoPeople));

  // 5. Eigyo Proposals made on targetYmd (count + industry only)
  const proposedPeople = allPeople.filter((c) => {
    const st = String(c.progressStatus || '').trim();
    if (
      st === '相談終了・未推薦（相談段階見送り）' ||
      st === '面談済・提案不可（条件不一致・終了）'
    ) {
      return false;
    }
    const propYmd = normalizeFlexibleDateToYmd(c.proposalDate);
    if (propYmd === targetYmd && (isActualProposedRecord(c) || Boolean(getEffectiveProposedCompany(c)))) {
      return true;
    }
    if (
      Array.isArray(c.proposalHistory) &&
      c.proposalHistory.some((h) => normalizeFlexibleDateToYmd(h.date) === targetYmd)
    ) {
      return true;
    }
    return false;
  });
  const proposedIndCounts = countByIndustry(proposedPeople);
  const proposedBreakdown = summarizeIndustryMap(proposedIndCounts);
  const proposedCompact = summarizeIndustryMapCompact(proposedIndCounts);

  // Eigyo follow-up reminders sent on targetYmd
  let eigyoFollowUpCount = 0;
  allPeople.forEach((c) => {
    (c.eigyoFollowUps || []).forEach((f) => {
      if (normalizeFlexibleDateToYmd(f.date) === targetYmd) {
        eigyoFollowUpCount += 1;
      }
    });
  });

  // 6. Company interviews scheduled/held on targetYmd (count + industry only)
  const companyInterviewPeople = allPeople.filter(
    (c) => normalizeFlexibleDateToYmd(c.interviewDate) === targetYmd
  );
  const companyInterviewBreakdown = summarizeIndustryMap(countByIndustry(companyInterviewPeople));

  // 7. Naitei accepted on targetYmd
  const naiteiTodayPeople = allPeople.filter(
    (c) => normalizeFlexibleDateToYmd(c.naiteiAcceptedDate) === targetYmd
  );
  const naiteiCompact = summarizeIndustryMapCompact(countByIndustry(naiteiTodayPeople));

  // 8. Kyujin companies marked FB投稿済み on targetYmd
  const postedCompanyNames: string[] = [];
  const seenPostedCompany = new Set<string>();
  let fbPostedSlotCount = 0;
  (params.kyujins || []).forEach((comp) => {
    let compPostedToday = false;
    (comp.areaBreakdown || []).forEach((sl) => {
      const dates = Array.isArray(sl.fbPostedDates) ? sl.fbPostedDates : [];
      if (dates.includes(targetYmd) || normalizeFlexibleDateToYmd(sl.lastFbPostedDate) === targetYmd) {
        compPostedToday = true;
        fbPostedSlotCount += 1;
      }
    });
    if (compPostedToday) {
      const cleanCompName = sanitizeJapaneseCompanyNameForNippo(comp.companyName);
      if (cleanCompName && !seenPostedCompany.has(cleanCompName)) {
        seenPostedCompany.add(cleanCompName);
        postedCompanyNames.push(cleanCompName);
      }
    }
  });

  // 9. Support (Shien) activities on targetYmd
  const weeklyContactIds = new Set<string>();
  const weeklyPeriodicMendanIds = new Set<string>();
  (params.weeklyFollowups || []).forEach((rec) => {
    const contactedToday =
      normalizeFlexibleDateToYmd(rec.lastContactDate) === targetYmd ||
      utcIsoToJstYmd(rec.lastSentAt) === targetYmd ||
      (Array.isArray(rec.historyLogs) &&
        rec.historyLogs.some((h) => normalizeFlexibleDateToYmd(h.sentDateYmd) === targetYmd));
    if (contactedToday) weeklyContactIds.add(rec.id);

    const mendanToday =
      normalizeFlexibleDateToYmd(rec.lastMendanDate) === targetYmd ||
      (Array.isArray(rec.mendanHistory) &&
        rec.mendanHistory.some((m) => normalizeFlexibleDateToYmd(m.date) === targetYmd));
    if (mendanToday) weeklyPeriodicMendanIds.add(rec.id);
  });

  let paperworkUpdateCount = 0;
  (params.resignations || []).forEach((r) => {
    if (
      utcIsoToJstYmd(r.completedAt) === targetYmd ||
      utcIsoToJstYmd(r.updatedAt) === targetYmd
    ) {
      paperworkUpdateCount += 1;
    }
  });
  (params.contractChanges || []).forEach((cc) => {
    if (
      utcIsoToJstYmd(cc.completedAt) === targetYmd ||
      utcIsoToJstYmd(cc.updatedAt) === targetYmd
    ) {
      paperworkUpdateCount += 1;
    }
  });

  const shienFollowupCount =
    weeklyContactIds.size + weeklyPeriodicMendanIds.size + paperworkUpdateCount;

  // Build 100% Pure Japanese Business Daily Report
  const lines: string[] = [];
  lines.push(formatNippoJapaneseDateHeader(targetYmd));
  lines.push('');
  lines.push('9:00〜18:00');

  if (snsInquiryPeople.length > 0) {
    lines.push(`・SNS問い合わせ対応（${snsBreakdown}）`);
  } else {
    lines.push('・SNS問い合わせ対応（新規対応 0名）');
  }

  mendanHeldPeople.forEach((p) => {
    const candName = resolveJapaneseCandidateNameForNippo(p);
    const ind = resolveJapaneseIndustryForNippo(p);
    lines.push(`・【面談】${candName}さん（${ind}）`);
  });

  if (rirekishoPeople.length > 0) {
    lines.push(
      `・履歴書作成・応募書類整理（${rirekishoPeople.length}名：${rirekishoBreakdown}）`
    );
  }

  if (proposedPeople.length > 0 || eigyoFollowUpCount > 0) {
    const proposalDetails: string[] = [];
    if (proposedPeople.length > 0) {
      proposalDetails.push(`新規提案 ${proposedPeople.length}名：${proposedBreakdown}`);
    }
    if (eigyoFollowUpCount > 0) {
      proposalDetails.push(`進捗確認・催促 ${eigyoFollowUpCount}件`);
    }
    lines.push(`・営業担当への人材提案・進捗確認（${proposalDetails.join('／')}）`);
  }

  if (companyInterviewPeople.length > 0) {
    lines.push(
      `・企業面接調整・選考フォロー（${companyInterviewPeople.length}名：${companyInterviewBreakdown}）`
    );
  }

  if (postedCompanyNames.length > 0) {
    lines.push(`・SNS求人投稿・募集業務（${postedCompanyNames.length}社・${fbPostedSlotCount}件）`);
  }

  if (shienFollowupCount > 0) {
    const shienParts: string[] = [];
    if (weeklyContactIds.size > 0) shienParts.push(`週次フォロー ${weeklyContactIds.size}名`);
    if (weeklyPeriodicMendanIds.size > 0)
      shienParts.push(`定期面談 ${weeklyPeriodicMendanIds.size}名`);
    if (paperworkUpdateCount > 0) shienParts.push(`届出・事務手続き ${paperworkUpdateCount}件`);
    lines.push(`・既存支援対象者フォロー・労務手続き対応（${shienParts.join('、')}）`);
  } else {
    lines.push('・求人情報確認・候補者進捗管理');
  }

  // 10. Summarize 転職理由 of today's inquiry & mendan candidates in pure Japanese
  const reasonCandidatesMap = new Map<string, Candidate>();
  [...snsInquiryPeople, ...mendanHeldPeople].forEach((c) => {
    if (c && c.id && !reasonCandidatesMap.has(c.id)) {
      reasonCandidatesMap.set(c.id, c);
    }
  });
  const reasonCountMap = new Map<string, number>();
  reasonCandidatesMap.forEach((c) => {
    const rawReason = String(c.jobChangeReason || '').trim();
    if (!rawReason) return;
    const shortJp = mapJobChangeReasonToShortLabel(rawReason);
    if (!shortJp || containsVietnameseContent(shortJp)) return;
    reasonCountMap.set(shortJp, (reasonCountMap.get(shortJp) || 0) + 1);
  });
  const reasonBreakdown = Array.from(reasonCountMap.entries())
    .sort((a, b) => b[1] - a[1])
    .map(([lbl, cnt]) => `${lbl} ${cnt}名`)
    .join('、');

  const kyujinRankSummary = aggregateKyujinRankSummary(params.kyujins || []);

  lines.push('');
  lines.push('その他');
  lines.push(
    `・面談予定者数：${mendanBookedPeople.length}名${
      mendanBookedCompact ? `（${mendanBookedCompact}）` : ''
    }`
  );
  lines.push(
    `・営業提案者数：${proposedPeople.length}名${
      proposedCompact ? `（${proposedCompact}）` : ''
    }`
  );
  if (naiteiTodayPeople.length > 0) {
    lines.push(`・内定承諾者数：${naiteiTodayPeople.length}名（${naiteiCompact}）`);
  }
  if (reasonBreakdown) {
    lines.push(`・本日の新規相談・面談者の主な転職理由：${reasonBreakdown}`);
  }
  lines.push(
    `・募集企業名：${postedCompanyNames.length > 0 ? postedCompanyNames.join('、') : '該当なし'}`
  );
  if (kyujinRankSummary.totalOpenSlots > 0) {
    const rc = kyujinRankSummary.rankCounts;
    lines.push(
      `・保有求人採用力ランク集計（募集中 ${kyujinRankSummary.totalOpenSlots}件・平均${kyujinRankSummary.avgScore}点）：S ${rc.S}件 / A ${rc.A}件 / B ${rc.B}件 / C ${rc.C}件`
    );
    const urgentList = kyujinRankSummary.priorityItems.slice(0, 4).map((it) => {
      const cleanComp =
        sanitizeJapaneseCompanyNameForNippo(it.company.companyName) || '対象企業';
      const cleanCode = it.jobCodeTag;
      return `${cleanComp}${cleanCode}(${it.evaluation.rank}・${it.evaluation.score}点)`;
    });
    if (urgentList.length > 0) {
      lines.push(
        `・要優先見直し求人（Cランク・記載不備 上位）：${urgentList.join('、')}`
      );
    }
  }

  const reportText = enforcePureJapaneseOutput(lines.join('\n'));

  return {
    reportText,
    stats: {
      targetYmd,
      snsInquiryCount: snsInquiryPeople.length,
      mendanHeldCount: mendanHeldPeople.length,
      mendanBookedCount: mendanBookedPeople.length,
      proposedCount: proposedPeople.length,
      rirekishoCount: rirekishoPeople.length,
      fbPostedCompanyCount: postedCompanyNames.length,
      fbPostedSlotCount,
      shienFollowupCount,
    },
    postedCompanies: postedCompanyNames,
  };
}
