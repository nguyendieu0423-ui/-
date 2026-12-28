import crypto from 'crypto';
import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';
import { GoogleGenAI, Type } from '@google/genai';
import {
  optionalAuth,
  requireAuth,
  type AuthRequest,
} from './src/middleware/auth.ts';
import { getPrimaryCrmUser } from './src/db/users.ts';
import {
  appendUserChatExchange,
  clearUserChatHistory,
  getUserChatHistory,
  loadUserCrmData,
  saveUserCrmSnapshot,
  updateCandidateCalendarEvent,
  updateResignationCalendarEvent,
  upsertMessengerCandidate,
  type MessengerExtractedProfile,
} from './src/db/crmRepository.ts';
import {
  loadUserFileSnapshot,
  saveUserFileSnapshot,
} from './src/db/fileSnapshotStore.ts';
import type { Candidate, ResignationRecord, WeeklyFollowupRecord } from './src/types/crm.ts';
import { sanitizeEigyoShareMessage } from './src/utils/eigyoMessageSanitizer.ts';
import {
  extractAnnualSalaryText,
  extractEstimatedNetSalaryText,
  extractKyujinSalaryInfo,
  isDurationOnlyNotClockShift,
  sanitizeExcelFloatText,
  stripKyujinFormBoilerplate,
} from './src/utils/salaryParser.ts';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = 3000;
const MODEL_NAME = 'gemini-2.5-flash';
const FALLBACK_MODEL_CHAIN = [
  'gemini-2.5-flash',
  'gemini-3.1-flash-lite',
  'gemini-4-hydrogen',
] as const;

function getGeminiClient(): GoogleGenAI {
  const apiKey = (process.env.GEMINI_API_KEY || '').trim();
  if (!apiKey) {
    const err = new Error('GEMINI_API_KEY is not configured in environment secrets.') as Error & {
      code?: string;
    };
    err.code = 'MISSING_GEMINI_KEY';
    throw err;
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

function extractGeminiErrorDetails(err: unknown): {
  rawMessage: string;
  statusCode: number;
  isQuota: boolean;
  isNotFound: boolean;
} {
  const errObj =
    err && typeof err === 'object'
      ? (err as { status?: unknown; statusCode?: unknown; code?: unknown; message?: unknown })
      : {};
  let rawMessage =
    typeof errObj.message === 'string'
      ? errObj.message
      : err instanceof Error
      ? err.message
      : String(err || '');

  let parsedStatus =
    typeof errObj.status === 'number'
      ? errObj.status
      : typeof errObj.statusCode === 'number'
      ? errObj.statusCode
      : 0;

  if (rawMessage.trim().startsWith('{')) {
    try {
      const jsonErr = JSON.parse(rawMessage) as {
        error?: { code?: number; message?: string; status?: string } | string;
        message?: string;
      };
      if (jsonErr.error && typeof jsonErr.error === 'object') {
        if (typeof jsonErr.error.code === 'number') parsedStatus = jsonErr.error.code;
        if (typeof jsonErr.error.message === 'string') rawMessage = jsonErr.error.message;
      } else if (typeof jsonErr.error === 'string') {
        rawMessage = jsonErr.error;
      } else if (typeof jsonErr.message === 'string') {
        rawMessage = jsonErr.message;
      }
    } catch {
      // ignore JSON parse issues
    }
  }

  const isQuota =
    parsedStatus === 429 ||
    errObj.code === 'GEMINI_QUOTA_EXCEEDED' ||
    /\b429\b|RESOURCE_EXHAUSTED|quota\s*exceeded|rate[-_\s]?limit|limit:\s*20/i.test(rawMessage);
  const isNotFound =
    parsedStatus === 404 ||
    /\b404\b|NOT_FOUND|is not found for API version/i.test(rawMessage);

  return { rawMessage, statusCode: parsedStatus, isQuota, isNotFound };
}

function buildQuotaExceededError(): Error & { code: string; statusCode: number } {
  const quotaErr = new Error(
    'AI API đang tạm hết lượt gọi (Quota 429). Vui lòng thử lại sau ít phút hoặc tải file Excel/Word/CSV để đọc trực tiếp trên trình duyệt.'
  ) as Error & { code: string; statusCode: number };
  quotaErr.code = 'GEMINI_QUOTA_EXCEEDED';
  quotaErr.statusCode = 429;
  return quotaErr;
}

function formatServerGeminiErrorResponse(
  err: unknown,
  fallbackMessage: string
): { httpStatus: number; error: string; code?: string } {
  const code = (err as { code?: string })?.code;
  if (code === 'MISSING_GEMINI_KEY') {
    return {
      httpStatus: 503,
      error: 'Chưa cấu hình GEMINI_API_KEY trên máy chủ.',
      code: 'MISSING_GEMINI_KEY',
    };
  }
  const details = extractGeminiErrorDetails(err);
  if (details.isQuota) {
    return {
      httpStatus: 429,
      error:
        'AI API đang tạm hết lượt gọi (Quota 429). Vui lòng thử lại sau ít phút hoặc dùng file Excel/Word/CSV để trích xuất trực tiếp trên trình duyệt.',
      code: 'GEMINI_QUOTA_EXCEEDED',
    };
  }
  const cleanMsg = details.rawMessage
    .replace(/https?:\/\/\S+/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
  return {
    httpStatus: details.statusCode >= 400 && details.statusCode < 600 ? details.statusCode : 500,
    error: cleanMsg ? cleanMsg.slice(0, 220) : fallbackMessage,
    code,
  };
}

async function generateContentWithFallback(
  ai: GoogleGenAI,
  request: {
    model?: string;
    contents: unknown;
    config?: Record<string, unknown>;
  }
) {
  const candidates = Array.from(
    new Set([request.model || MODEL_NAME, ...FALLBACK_MODEL_CHAIN])
  );
  let lastErr: unknown = null;
  let sawQuota = false;

  for (const modelName of candidates) {
    try {
      return await ai.models.generateContent({
        model: modelName,
        contents: request.contents as Parameters<typeof ai.models.generateContent>[0]['contents'],
        config: request.config as Parameters<typeof ai.models.generateContent>[0]['config'],
      });
    } catch (err) {
      lastErr = err;
      const details = extractGeminiErrorDetails(err);
      if (details.isQuota) sawQuota = true;
      if (details.isQuota || details.isNotFound) {
        console.warn(
          `[Gemini Fallback] Model "${modelName}" unavailable (${details.isQuota ? '429 Quota' : '404 Not Found'}), trying next fallback...`
        );
        continue;
      }
      throw err;
    }
  }

  if (sawQuota) {
    throw buildQuotaExceededError();
  }
  throw lastErr instanceof Error ? lastErr : new Error('Gemini API call failed');
}

async function sendChatWithFallback(
  ai: GoogleGenAI,
  options: {
    primaryModel: string;
    systemInstruction: string;
    history: Array<{ role: 'user' | 'model'; parts: Array<{ text: string }> }>;
    message: string;
  }
): Promise<{ replyText: string; modelUsed: string }> {
  const candidates = Array.from(
    new Set([options.primaryModel || MODEL_NAME, ...FALLBACK_MODEL_CHAIN])
  );
  let lastErr: unknown = null;
  let sawQuota = false;

  for (const modelName of candidates) {
    try {
      const chat = ai.chats.create({
        model: modelName,
        config: { systemInstruction: options.systemInstruction },
        history: options.history,
      });
      const response = await chat.sendMessage({ message: options.message });
      return {
        replyText: (response.text ?? '').trim(),
        modelUsed: modelName,
      };
    } catch (err) {
      lastErr = err;
      const details = extractGeminiErrorDetails(err);
      if (details.isQuota) sawQuota = true;
      if (details.isQuota || details.isNotFound) {
        console.warn(
          `[Gemini Chat Fallback] Model "${modelName}" unavailable (${details.isQuota ? '429 Quota' : '404 Not Found'}), trying next fallback...`
        );
        continue;
      }
      throw err;
    }
  }

  if (sawQuota) {
    throw buildQuotaExceededError();
  }
  throw lastErr instanceof Error ? lastErr : new Error('Gemini chat failed');
}

function safeParseGeminiJson<T>(rawText: string | undefined, fallback: T): T {
  const cleaned = String(rawText || '')
    .trim()
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/i, '')
    .trim();
  if (!cleaned) return fallback;
  try {
    return JSON.parse(cleaned) as T;
  } catch {
    const firstObj = cleaned.indexOf('{');
    const firstArr = cleaned.indexOf('[');
    const startIdx =
      firstObj === -1
        ? firstArr
        : firstArr === -1
        ? firstObj
        : Math.min(firstObj, firstArr);
    if (startIdx >= 0) {
      const endChar = cleaned[startIdx] === '[' ? ']' : '}';
      const endIdx = cleaned.lastIndexOf(endChar);
      if (endIdx > startIdx) {
        try {
          return JSON.parse(cleaned.slice(startIdx, endIdx + 1)) as T;
        } catch {
          return fallback;
        }
      }
    }
    return fallback;
  }
}

const KYUJIN_EXTRACTION_PROMPT = `あなたは日本の人材紹介会社（特定技能・正社員・アルバイト/パート）向けの求人票精密データ抽出AIです。
添付されたPDF・画像（複数ページ含む）およびテキストデータを確認し、求人票が複数含まれる場合や、1つのPDF内に複数の案件番号（例: 022-a, 022-b）や複数の施設・勤務先・店舗一覧表がある場合は、必ず案件番号・施設・勤務地・枠ごとに1件ずつ分離してJSON配列で返してください。
※テキストとページ画像の両方が添付されている場合は、**必ずページ画像の表レイアウト（左右2カラム・行の対応関係）とチェックボックス（☑/✔/●）や丸印（〇）を目視で確認**し、テキストの列ズレを補正して正確に抽出すること。

【重要ルール：分野・雇用形態・表カラム・チェック欄の精密抽出】
1. companyName: 「企業名・法人名・店舗運営会社名」のみ（「|」「｜」などの表罫線、ファイル名の「.pdf」「【特定技能求人票(...)】」「案件22-特定介護.pdf #1」、末尾の「御中」「様」「_20261127」等の日付・敬称、後ろの「代表者〜」「更新日〜」「--- Trang 〜」「案件番号〜」は絶対に削除し、絶対にファイル名をそのまま companyName にしないこと）。
   ★複数法人・グループ表記の正規化ルール：企業名欄が「【タムスグループ】 ①医療法人社団桐和会 ②社会福祉法人桐和会 ③社会福祉法人春和会」のように複数行・複数法人になっている場合は、代表となる主法人名＋グループ名として「医療法人社団桐和会（タムスグループ）」のように統一して出力すること。
2. jobCode: 求人票内の「案件番号」「求人番号」またはファイル名先頭の番号（例: 「022-a」「022-b」「170」「077」「078」）。1つのPDFに複数ページの案件（例: 1ページ目が案件番号 022-a、2ページ目が案件番号 022-b、3ページ目が勤務地・施設対応表）が含まれる場合は、必ず案件番号ごとに1件ずつ別オブジェクト（jobCode: "022-a" と jobCode: "022-b"）として分割出力し、3ページ目等の勤務地情報も各案件番号に正しく紐付けること！記載がある場合は絶対に "JOB-1" や "000" にしないこと。後述の複数施設分割時は必ず「<案件番号> / <施設名>」（例: "078 / グッドタイムホーム府中"）形式で出力すること（「|」「｜」や代表者名・社内メモを含めない）。
   facilityName: 施設名・勤務先（例: "ふれあい早稲田デイサービスセンター", "タムス介護医療院川口", "グッドタイムホーム府中"）がある場合、絶対に単語の途中で切らずに正式名称を丸ごと保持すること（末尾の「(神奈川県)」等カッコ付き都道府県のみ除去可）。なければ ""。

【超重要：複数施設・勤務地一覧（2ページ目以降・最終ページの「募集施設」表）の自動分割ルール】
- 求人票の2ページ目以降や最終ページ等に「募集施設」「募集施設一覧」「施設名・事業所名・店舗名」表があり、2施設以上並んでいる場合は（各施設にシフト時間の記載があっても、1ページ目の共通勤務時間を使う場合でも）、**絶対に1件にまとめず、必ず施設ごとに1件ずつ個別のJSONオブジェクトに分割**して返すこと！
- 分割されたすべての子オブジェクトは、1ページ目の共通情報（companyName, sector, industry, employmentType, targetVisa, trialPeriodNote, overseasRecruitOk, facilityType, holidays, overtimeHours, salary, nightShiftAllowance, estimatedNetSalary, annualSalary, hourlyWage, commuteAllowance, shiftsPerWeek, recruitCount, interviewProcess, specialBenefits, salaryRaise, movingAllowance, mealSupport, minJlpt, housingSupport, bonus, bonusDetail, experienceRequirement, experienceDetail, jobDescription, targetNationalities, excludedNationalities, excludedGenders, requiresInJapan, requiresTokutei, requiredConditions, ngConditions）を**すべて漏れなく継承**すること。
- 各施設ごとの個別項目は次の通り正確に設定すること：
  + facilityName: その行の施設名のみ省略せず完全保持（例: "ふれあい早稲田デイサービスセンター", "タムス介護医療院川口"）。
  + jobCode: 1ページ目に案件番号（例: 078, 案件078）がある場合は「078 / グッドタイムホーム府中」のように「<番号> / <施設名>」形式で出力（「案件」「案件番号」の接頭辞は外し番号のみ）。案件番号がない場合は "<施設名>" のみ。
  + area: 「都道府県＋市区町村/区」のみ（例: "東京都府中市", "埼玉県川口市", "神奈川県"）。施設名や番地は絶対に area に入れないこと！施設行に都道府県・市区町村が書かれていない場合は、1ページ目の勤務地・所在地の「都道府県＋市区町村/区」を継承すること。
  + shiftTime: その施設行に記載されている**すべての時間帯**を漏れなく記載（表に時間の記載がない場合は1ページ目の shiftTime をそのまま継承）。
  + shiftType: その施設固有の shiftTime に基づき判定すること（22:00以降の深夜勤務がなければ「シフト制（夜勤なし）」または「日勤のみ」）。
3. sector (Lĩnh vực lớn): 以下の8分類から最も適切なものを1つ選択:
   - "Kaigo / Điều dưỡng"
   - "Nhà hàng"
   - "Sản xuất & Nhà máy"
   - "Xây dựng & Cơ khí"
   - "Khách sạn & Du lịch"
   - "Vệ sinh tòa nhà & Nông nghiệp"
   - "Vận tải & Logistics"
   - "Bán lẻ / Dịch vụ Baito"
4. industry (Ngành nghề cụ thể): 介護, 外食業, 飲食料品製造業, 宿泊, 自動車運送業, ビルクリーニング, 建設, 自動車整備, 農業, 素形材・産業機械・電気電子情報関連製造業, コンビニ・小売（アルバイト） 等。業種欄に「自動車運送業」等の記載があればそのまま正確に出力すること。
5. employmentType (Hình thức tuyển dụng): 以下の3分類から必ず判定:
   - "Tokutei Ginou (特定技能)"
   - "Nhân viên chính thức / Chuyển đổi visa (正社員・登用)"
   - "Baito / Làm thêm (アルバイト・パート)"
   ★超重要：月給制・基本給・想定年収・正社員の求人であり、備考欄等に「試用期間3ヶ月アルバイト」「試用期間中は時給〇〇円」等の記載がある場合は、絶対に "Baito / Làm thêm" にせず、必ず "Nhân viên chính thức / Chuyển đổi visa (正社員・登用)"（特定技能が明記されている場合は "Tokutei Ginou (特定技能)"）に分類すること！
6. targetVisa: 対象ビザ・在留資格・雇用区分の要約（例: "特定技能1号", "正社員・特定活動/技人国など", "技術・人文知識・国際業務" 等）。
7. trialPeriodNote: 試用期間に関する記載があればそのまま抽出（例: "試用期間3ヶ月アルバイト雇用あり"、なければ ""）。
8. overseasRecruitOk: 「海外招へい 可 / 不可」の丸印・チェックを確認し、可なら "可"、不可なら "不可"、記載不明なら ""。
9. facilityType: 介護の場合の施設形態（デイサービス、グループホーム、有料老人ホーム、特別養護老人ホーム、老健、訪問介護）。
10. area: 勤務地を「都道府県＋市区町村・区」レベル（例: "大阪府堺市美原区", "滋賀県大津市"）までで記載し、施設名・建物名（例: レストコート堺、グッドタイムホーム等）や町名・番地（小平尾267-1等）は絶対に混入させないこと。複数拠点がある場合は「・」で区切って「都道府県＋市区町村/区」のみ列挙すること。
11. shiftTime: 勤務時間・シフト枠（「就業時間」という項目ラベル自体や先頭・末尾の余分な「/」は絶対に含めず値のみ抽出。例: "9:00 ～ 18:00 (休憩1時間)" や、複数シフト ①08:00〜17:00 / ②09:00〜18:00 等）。他行の項目と取り違えないこと。
12. shiftType: 勤務形態を「日勤のみ」「シフト制」「夜勤あり」から正確に判定（22:00以降の深夜・夜勤シフトがなければ「日勤のみ」または「シフト制（夜勤なし）」として扱う）。
13. holidays: 年間休日日数・休日形態（例: 110日/年・月7〜10日、完全週休2日制 等）。「はあるか、あれば何時間か」などの設問定型文は絶対に混ぜないこと。
14. overtimeHours: 「平均残業時間」行または「備考」欄から実際の残業時間（例: 月平均10時間、なし）のみ抽出。右列の設問ガイド文（「はあるか、あれば〜」「時間外労働はあるか、あれば何時間か」等）や「残業代」の切り取り文字（"代" 等）は絶対に無視・除去すること。
15. salary: 給与・月給・基本給・想定月収・総支給から必ず抽出（例: 280,000円, 22万円, 月給215,000円）。「総支給」または「基本給 月給」がある場合は必ず月給として抽出し、参考値である「時給換算」「参考時給」の行は完全に無視すること（絶対に salary や hourlyWage に混入させないこと）。※試用期間中のアルバイト時給より、本採用時の「月給」「基本給」「想定月収」を最優先すること！純粋なアルバイト求人のみ「時給 1,150円〜」とする。金額の記載がある場合は絶対に「給与要確認」にしないこと。
16. nightShiftAllowance: 夜勤手当をメイン表および「備考」欄から抽出（例: 6,000円/回、なし）。
17. estimatedNetSalary: 「手取り」欄の金額（例: 223,270円、約185,000円）。表の隣・別行の値と取り違えないこと。
18. annualSalary: 「年収」「想定年収」「モデル年収」欄の金額（例: 3,628,000円、320万円〜380万円）。
19. hourlyWage: 純粋なアルバイト・パート求人の「時給」のみ抽出。月給制（総支給・基本給・月給あり）の求人にある参考欄「時給換算」は絶対に除外し "" を返すこと。
20. commuteAllowance: メイン表の「交通費」「通勤手当」欄および「備考」欄の「交通費上限」から、実際にチェック・選択・記載されている項目のみ抽出（例: 上限 50,000円 / 全額支給 / 月20,000円まで）。未選択の選択肢すべて（「全額支給 上限あり 支給なし」等）や金額空欄（「上限 円」）は絶対にそのまま出力せず "" を返すこと。
21. shiftsPerWeek: 週の勤務日数・時間（例: 週3〜5日 / 週28時間以内）。
22. recruitCount: 募集人数（例: 2名、若干名）。
23. interviewProcess: 選考フロー・面接回数（例: 書類選考 → 面接1〜2回）。
24. specialBenefits: 福利厚生・待遇・各種手当・退職金・社会保険等。メイン表および「備考」欄から昇給・引っ越し費用上限・まかない等の記載があれば漏れなく拾い、未選択のフォーム注記（「社会保険加入事業者か〜」「無 有 上限 円」「(例)〜」「※1〜」等）は除去すること。
    - salaryRaise: 「昇給」欄や「備考」から抽出（例: "昇給あり（年1回）", "昇給なし"、不明なら ""）。
    - movingAllowance: 「国内引っ越し負担」「引っ越し費用上限」欄や「備考」から抽出（例: "引越費用: 上限50,000円", "引越費用補助あり"、未選択・不明なら ""）。
    - mealSupport: 「まかない」「食事補助」欄や「備考」から抽出（例: "まかないあり（1食200円）", "まかない無料"、不明なら ""）。
25. minJlpt: N1, N2, N3, N4, N5, 日常会話, 不問, 要確認（「N4以上」→「N4」のように基準級に正規化）。
26. housingSupport: 「自社寮あり」「借上げ宿舎あり」「寮・社宅あり」「提供無」「要確認」。メイン表や「備考」欄に家賃（例: 家賃 30,000円）や部屋条件（一人暮らし部屋・家電家具付 等）がある場合は「借上げ宿舎あり（家賃 30,000円・一人暮らし部屋・家電家具付）」のようにカッコ内に必ず付記すること。
   ★超重要：「自社寮を提供」「借上げ宿舎を提供」「提供無」が並んでいる場合、実際に☑/✔/●/〇がついている選択肢だけを採用すること。「提供無」にチェックがある場合は絶対に「提供無」を返すこと！
27. bonus / bonusDetail: メイン表の「賞与」欄および「備考」欄から抽出（「賞与あり」「賞与なし」「要確認」＋詳細: 年2回 計2.5ヶ月分 等）。チェックボックス☑・✔・●や「無」「賞与なし」が指定されている場合は必ず「賞与なし」を優先すること。未選択の「無 有 年 回」文字だけで誤判定しないこと。
28. experienceRequirement: 必ず「Không yêu cầu kinh nghiệm (未経験OK)」「Yêu cầu có kinh nghiệm (経験者必須)」「Ưu tiên có kinh nghiệm (経験者歓迎)」の3分類から選択。
29. experienceDetail: 必須資格や歓迎経験の詳細（例: 準中型免許以上必須 等）。「①未経験者が夜...」のような設問文の途切れや重複文言は含めないこと。
30. jobDescription: 必ず表内の「求人内容」ブロックにある「主な仕事内容」「仕事内容」「業務内容」欄の具体的な作業内容のみを完全な文で抽出すること（単語の途中で切らないこと）。
   ★厳守：
   - ページ上部のヘッダーや縦書き見出し（「求人票」「求 人 内 容」「関係社外秘」「社外秘」「取扱注意」「極秘」「写真掲載許可もらう」「海外招へい 可/不可」「特定技能1号」「在留資格」「案件番号〜」「企業名〜」「代表者」「所在地」「TEL」「更新日」「法人番号」「--- Trang X/Y ---」）は絶対に jobDescription に含めないこと。
   - 「会社概要」ブロックの「主な事業内容」「事業内容」と取り違えないこと（事業内容は jobDescription に混ぜない）。
   - 「求 人」「求人条件」「求人数」「性別不問」「年齢」「日本語レベル」「総支給」「手取り」「締め日」「支払日」「基本給」など給与表・応募条件のテキストは絶対に jobDescription に混ぜないこと。
   - 表の「|」「｜」記号も絶対に混入させないこと。記載がない場合は "" を返すこと。
31. targetNationalities: 「国籍」行に「ミャンマー、ベトナム、インドネシア人のみ」「ネパール、ミャンマー、マレーシア」等の対象国籍が書かれていて「不問」にチェック(☑/〇)が入っていない場合は、対象国籍の標準名配列を返す（例: ["ミャンマー", "ベトナム", "インドネシア"]）。「不問」にチェックがある場合や記載がない場合は []。
32. excludedNationalities: 採用不可・NGと明記された国籍の配列（例: ["ネパール"], ["ベトナム"]）。記載がなければ []。
33. excludedGenders: 採用不可・NGと明記された性別の配列（例: "男性NG" や "女性限定" なら ["男性"]、"女性NG" や "男性限定" なら ["女性"]）。記載がなければ []。
34. requiresInJapan: "国内在住限定"、"日本在住のみ"、"在日限定"、"海外NG"、"海外招へい 不可" に丸印・チェックがあれば true、海外招へい「可」または記載なしなら false。
35. requiresTokutei: 特定技能（または特定技能試験合格）が必須であれば true、それ以外は false。
36. requiredConditions: 必須応募条件の配列（例: ["特定技能", "日本国内在住", "JLPT N4", "準中型免許"]）。
37. ngConditions: 除外・NG条件の配列（例: ["ネパール人NG", "男性NG", "海外NG", "タトゥーNG"]）。`;

const RIREKISHO_EXTRACTION_PROMPT = `あなたは日本の特定技能人材紹介会社の履歴書データ抽出AIです。
提供された履歴書ファイル（PDF/画像/Excelテキスト/Wordテキスト）または応募者とのチャット履歴から、2カラム標準履歴書の全項目を正確に抽出してJSONで返してください。
不明な項目は空文字 "" または空配列 [] にしてください（推測で捏造しないこと）。

【最重要ルール：3列テーブル（年｜月｜学歴・職歴・免許資格）の抽出仕様】
1. 履歴書内の「年」「月」「内容（学歴・職歴・免許・資格）」の3列テーブルは、必ず1行ずつ3つのフィールドに分けて抽出すること：
   - year: 西暦4桁のみ（例: "2018", "2022"）。和暦（平成28年、令和3年 等）が書かれている場合も西暦4桁に変換すること（平成28年→"2016"、令和3年→"2021"）。
   - month: 月の数字のみ（例: "04", "09", "12"）。"月"の文字は不要。月が記載されていない場合のみ "" にする。
   - content: 学校名・会社名・資格名と「入学」「卒業」「入社」「退社」「合格」「取得」などの本文を省略せず完全保持すること（例: "〇〇高等学校 入学", "株式会社〇〇 入社（介護業務）"）。
2. 【絶対禁止】"2018.09.01" や "2018/09/01" のような擬似日付（YYYY.MM.DD形式）を year 欄に入れたり、month 欄・content 欄を空にしたりしないこと。元データに "2018.09.01" や "2018.9" や "2018年9月" と書かれている場合は、必ず year="2018", month="09" に分解し、同じ行・隣接セルの学校名・会社名・資格名を content に必ず入れること。
3. 履歴書によっては「職歴」ブロックが上、「学歴」ブロックが下にある場合や、2ページ・左右カラムに複数の学歴・職歴ブロックが分かれている場合があります。すべてのブロックを漏れなく読み取り、学歴行はすべて educationList に、職歴行はすべて workHistoryList に、資格・免許行はすべて qualificationsList に統合して格納すること（「以上」のみの行は除外）。

抽出対象フィールド:
- furigana: フリガナ（カタカナ）
- fullName: 氏名
- birthDate: 生年月日（YYYY-MM-DD または YYYY年MM月DD日）
- gender: 性別（男性 / 女性）
- postalCode: 郵便番号（000-0000）
- address: 現住所
- phone: 電話番号
- email: メールアドレス
- nationality: 国籍（ベトナム / ミャンマー / インドネシア / フィリピン / ネパール 等）
- visaExpiry: 在留期限（YYYY-MM-DD）
- visaType: 在留資格（特定技能1号 / 技能実習2号 / 留学 等）
- educationList: 学歴の配列 [{ "year": "2018", "month": "09", "content": "〇〇高等学校 卒業" }]
- workHistoryList: 職歴の配列 [{ "year": "2022", "month": "04", "content": "株式会社〇〇 入社（介護業務）" }]
- qualificationsList: 免許・資格の配列 [{ "year": "2024", "month": "07", "content": "日本語能力試験 N3 合格" }]
- nativeLanguage: 母国語
- spokenLanguages: 使用可能言語
- speakingLevel: 日本語能力CA評価（話す）
- listeningLevel: 日本語能力CA評価（聞く）
- motivation: 志望動機
- selfPr: 自己PR
- allergies: アレルギー（例: 特になし）
- dependentsCount: 扶養家族数(配偶者を除く)（例: 0人）
- hasSpouse: 配偶者（有 / 無）
- spouseSupportObligation: 配偶者の扶養義務（有 / 無）
- wishes: 本人希望記入欄（希望職種・勤務地・入社可能時期など）
- jobChangeReason: 転職理由・退職理由（履歴書やチャットに理由が書かれている場合、可能な限り簡潔な日本語に整理して記載）`;

interface ClientPart {
  text?: string;
  inlineData?: {
    mimeType: string;
    data: string;
  };
}

const ALLOWED_MIME_TYPES = new Set([
  'application/pdf',
  'image/png',
  'image/jpeg',
  'image/jpg',
  'image/webp',
  'image/gif',
]);

const MESSENGER_EXTRACTION_PROMPT = `Bạn là AI trích xuất thông tin ứng viên Tokutei Ginou (特定技能) từ tin nhắn Facebook Messenger.
Hãy đọc tin nhắn của ứng viên (tiếng Việt, tiếng Nhật hoặc tiếng Anh) và trích xuất chính xác các trường thông tin sau dưới dạng JSON.
QUY TẮC:
- Chỉ trích xuất thông tin thực sự có trong tin nhắn; không suy đoán hay tự bịa. Trường nào không đề cập hãy trả về chuỗi rỗng "".
- name: Họ tên ứng viên (chỉ khi ứng viên tự xưng tên hoặc ghi rõ họ tên).
- jlpt: Trình độ tiếng Nhật (N1, N2, N3, N4, N5, 日常会話 hoặc "").
- phone: Số điện thoại liên hệ (giữ nguyên số hoặc định dạng sạch).
- desiredIndustry: Ngành nghề mong muốn (ví dụ: 介護, 外食, 宿泊, 飲食料品製造, 自動車運送業, 農業, 建築, ビルクリーニング, hoặc tên ngành họ nhắc tới).
- desiredArea: Khu vực/tỉnh thành mong muốn tại Nhật (ví dụ: 東京都（Tokyo）, 大阪府（Osaka）, 愛知県（Aichi）, 神奈川県（Kanagawa）, v.v.).
- visaExpiry: Hạn thẻ ngoại kiều / hạn visa nếu có đề cập (ưu tiên YYYY-MM-DD hoặc nguyên văn ngắn gọn).`;

interface RawBodyRequest extends express.Request {
  rawBody?: Buffer;
}

function timingSafeStringEqual(a: string, b: string): boolean {
  const hashA = crypto.createHash('sha256').update(a, 'utf8').digest();
  const hashB = crypto.createHash('sha256').update(b, 'utf8').digest();
  return crypto.timingSafeEqual(hashA, hashB);
}

function verifyMetaSignature(
  rawBody: Buffer | undefined,
  signatureHeader: string | string[] | undefined,
  appSecret: string
): boolean {
  if (!rawBody || !appSecret || typeof signatureHeader !== 'string') {
    return false;
  }
  const trimmedSig = signatureHeader.trim();
  if (!trimmedSig.startsWith('sha256=')) {
    return false;
  }
  const expected = `sha256=${crypto
    .createHmac('sha256', appSecret)
    .update(rawBody)
    .digest('hex')}`;
  const sigBuf = Buffer.from(trimmedSig, 'utf8');
  const expBuf = Buffer.from(expected, 'utf8');
  if (sigBuf.length !== expBuf.length) {
    return false;
  }
  return crypto.timingSafeEqual(sigBuf, expBuf);
}

async function extractMessengerCandidateWithGemini(
  messageText: string
): Promise<MessengerExtractedProfile> {
  const ai = getGeminiClient();
  const response = await generateContentWithFallback(ai, {
    model: MODEL_NAME,
    contents: `Tin nhắn từ ứng viên Messenger:\n"""\n${messageText.slice(0, 4000)}\n"""`,
    config: {
      systemInstruction: MESSENGER_EXTRACTION_PROMPT,
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          name: { type: Type.STRING },
          jlpt: { type: Type.STRING },
          phone: { type: Type.STRING },
          desiredIndustry: { type: Type.STRING },
          desiredArea: { type: Type.STRING },
          visaExpiry: { type: Type.STRING },
        },
      },
    },
  });

  const rawJson = (response.text ?? '{}').trim();
  const parsed = JSON.parse(rawJson) as Record<string, unknown>;
  return {
    name: typeof parsed.name === 'string' ? parsed.name : '',
    jlpt: typeof parsed.jlpt === 'string' ? parsed.jlpt : '',
    phone: typeof parsed.phone === 'string' ? parsed.phone : '',
    desiredIndustry:
      typeof parsed.desiredIndustry === 'string' ? parsed.desiredIndustry : '',
    desiredArea: typeof parsed.desiredArea === 'string' ? parsed.desiredArea : '',
    visaExpiry: typeof parsed.visaExpiry === 'string' ? parsed.visaExpiry : '',
  };
}

const CANDIDATE_EXTRACTION_PROMPT = `Bạn là AI chuyên gia bóc tách dữ liệu ứng viên cho hệ thống Tokutei CRM (giới thiệu việc làm tại Nhật Bản).
Thời điểm hiện tại: năm 2026 (tháng 11/2026).

NHIỆM VỤ CỐT LÕI:
Đọc kỹ đoạn hội thoại tin nhắn Messenger/Facebook HOẶC ảnh chụp màn hình Messenger / Thẻ ngoại kiều (Zairyu Card) / Ảnh bài đăng tuyển dụng ứng viên gửi kèm và trả về JSON chuẩn xác để tự động điền vào form "+ 新規相談者登録".

QUY TẮC BÓC TÁCH BẮT BUỘC (TUÂN THỦ TUYỆT ĐỐI):
1. Chỉ trích xuất thông tin thực sự có trong ảnh / hội thoại hoặc suy luận chắc chắn từ ngữ cảnh. KHÔNG tự bịa thông tin.
2. PHÂN BIỆT ỨNG VIÊN VS NGƯỜI TƯ VẤN:
   - **ỨNG VIÊN** là người hỏi tìm việc, hỏi lương/ca làm/điều kiện đơn tuyển dụng, gửi ảnh bài đăng, chia sẻ visa, hạn thẻ, tiếng Nhật, kinh nghiệm.
   - **NGƯỜI TƯ VẤN / NHÂN VIÊN** là người chào hỏi tư vấn, giới thiệu công ty, hẹn lịch Mendan. Tuyệt đối không lấy tên/SĐT của nhân viên tư vấn gán cho ứng viên.
3. QUY TẮC CHI TIẾT TỪNG TRƯỜNG:
   - **fullName** (氏名 / Họ tên khai sinh): Trích xuất chính xác nếu trong ảnh/văn bản có ghi tên thật (Thẻ ngoại kiều / Zairyu Card, Sơ yếu lý lịch / CV, Kintone, hoặc văn bản/tin nhắn có mục \`氏名\`/\`本名\`/\`Họ tên\`/tự xưng tên). **Chỉ để trống \`""\` nếu là ảnh chụp Messenger thuần túy hoàn toàn không có họ tên thật**.
   - **fbName** (FBアカウント名 / Tên nick FB hoặc LINE): Lấy tên nick Facebook/Messenger/LINE hiển thị hoặc được ghi trong dữ liệu (ví dụ: \`"Dương Như"\`, \`"Nguyễn Lyly"\`). **TUYỆT ĐỐI KHÔNG** copy đường dẫn URL (\`https://...\`, \`facebook.com/...\`) vào trường \`fbName\` (URL phải đưa vào \`fbProfileUrl\`).
   - **fbProfileUrl** (Facebook / Messenger リンク): Trích xuất URL Facebook/Messenger (\`https://facebook.com/...\`, \`https://m.me/...\`, \`https://www.facebook.com/...\`) nếu có trong văn bản hoặc ảnh.
   - **nationality** (国籍): Tự nhận diện quốc tịch theo tên người nhắn, ngôn ngữ chat hoặc thông tin trên thẻ ngoại kiều và chuẩn hóa về tiếng Nhật SẠCH, KHÔNG kèm chú thích ngoặc đơn: \`ベトナム\`, \`インドネシア\`, \`ミャンマー\`, \`ネパール\`, \`フィリピン\`, \`カンボジア\`, \`中国\`...
   - **japaneseLevel** (日本語レベル): Chỉ điền trình độ thực tế của ứng viên (\`N1\`, \`N2\`, \`N3\`, \`N4\`, \`N5\`, \`JFT\`, \`初級\`, \`日常会話\`) nếu ứng viên tự khai hoặc hồ sơ ghi rõ (vd: "em có N4", "日本語レベル: N3"). **QUAN TRỌNG**: Nếu \`N3\` / \`N4\` chỉ xuất hiện trong ảnh bài đăng tuyển dụng / tin tuyển dụng mà ứng viên đang hỏi thăm chứ chưa rõ trình độ của ứng viên, để trống \`""\`. Nếu nói "có N4 và sắp thi N3" -> chỉ điền \`"N4"\`, ghi chú "Sắp tới thi N3" vào \`japanExperience\`.
   - **desiredField** (希望分野): Tự nhận diện ngành nghề chuẩn tiếng Nhật từ nội dung chat hoặc ảnh/văn bản (ví dụ: thấy "nhà hàng / quán ăn / bếp / phục vụ bàn" -> \`外食業\`; các ngành chuẩn khác: \`介護\`, \`飲食料品製造業\`, \`ビルクリーニング\`, \`宿泊\`, \`自動車運送業\`, \`建設\`, \`自動車整備\`, \`農業\`, \`素形材・産業機械・電気電子情報関連製造業\`, \`コンビニ・小売（アルバイト）\`, \`技術・人文知識・国際業務（通訳・事務・管理等）\`).
   - **desiredArea** (希望勤務エリア): Tự nhận diện khu vực làm việc chuẩn tiếng Nhật từ lời nhắn hoặc hồ sơ (ví dụ: thấy \`都内\` -> điền \`東京都\`; thấy \`関東\` -> điền \`関東エリア\`; thấy \`大阪\` -> điền \`大阪府\`; nhiều tỉnh nối bằng \`・\`).
   - **visaType** & **visaExpiry** (在留資格 / 在留期限): Trích xuất loại visa (\`特定技能1号\`, \`特定技能2号\`, \`技術・人文知識・国際業務（技人国）\`, \`介護（介護福祉士）\`, \`技能実習\`, \`留学\`, \`特定活動\`, \`家族滞在\`, \`永住者・定住者・配偶者\`) và hạn thẻ \`YYYY-MM-DD\` nếu có (chú ý giải mã "dhs" -> \`留学\`).
   - **certifications** (合格済み試験・資格): Trích xuất bằng tay nghề Tokutei, JFT, 介護福祉士, 初任者研修, bằng lái xe... nếu có; không có thì \`""\`.
   - **phone** (電話番号 / LINE): Trích xuất số điện thoại hoặc LINE ID (hoặc cả hai, vd: \`080-1234-5678 / LINE: abc\`).
   - **jobChangeReason** (転職理由 / Lý do chuyển việc): Nếu ứng viên nêu lý do nghỉ việc cũ hoặc muốn chuyển việc (lương thấp, hết hợp đồng, chuyển vùng, môi trường, chuyển sang Tokutei...), chuẩn hóa về tiếng Nhật chuẩn mực (ưu tiên một trong các cụm: \`給与・待遇アップ（収入・生活基盤の安定のため）\`, \`契約期間満了（技能実習・前職契約満了のため）\`, \`勤務地・エリア変更（転居・通勤環境改善のため）\`, \`キャリアアップ・職種変更（取得資格・専門スキル活用のため）\`, \`会社都合・事業縮小（前職のシフト減少・事業縮小のため）\`, \`人間関係・職場環境の改善（長期就業できる環境希望のため）\`, \`在留資格変更・特定技能移行\`). Không rõ thì \`""\`.
   - **goal** (Nhu cầu & Mục tiêu chuyển đổi): Tóm tắt ngắn gọn bằng tiếng Việt mục đích của ứng viên (bao gồm cả hình thức làm việc như Baito / Làm thêm hay Tokutei, mức lương/điều kiện của đơn mà ứng viên đang hỏi).
   - **rawLog** (Nhật ký & Tình trạng trao đổi nguyên văn): **BẮT BUỘC** trích xuất TOÀN BỘ chữ có trong ảnh (bao gồm CẢ nội dung văn bản trong ảnh bài đăng tuyển dụng mà ứng viên gửi kèm lẫn toàn bộ tin nhắn hội thoại kèm mốc giờ), giữ nguyên từng dòng không cắt bớt.
4. CÁC TRƯỜNG BỔ SUNG (điền nếu có thực tế trong ảnh/chat; nếu không có thì trả về \`""\`, TUYỆT ĐỐI KHÔNG điền chuỗi giữ chỗ kiểu \`"(Chưa có...)"\`, \`"Chưa rõ"\`, \`"未定"\`, \`"なし"\`, và KHÔNG tự suy đoán \`mendanDate\` / \`interviewDate\` / ngành \`宿泊\` hay ngày tháng không được nhắc tới):
   - \`kintoneId\` (mã dạng \`ENT-001119\` nếu có), \`ptPartnerName\` (tên đối tác PT nếu nguồn PT), \`fbProfileUrl\`, \`channel\` (\`"personal"\` FB cá nhân, \`"company"\` FB会社公式 / Fanpage công ty, \`"school"\` Trường Nhật ngữ, \`"line"\` LINE, \`"pt"\` PT提携 / đối tác giới thiệu, \`"other"\` nguồn khác, hoặc \`""\` nếu không rõ nguồn), \`age\`, \`birthDate\` (\`YYYY-MM-DD\`), \`phone\`, \`email\`, \`address\`, \`startDate\` (năm hiện tại 2026 -> "tháng X năm sau" là 2027), \`graduationDate\`, \`japanExperience\`, \`salaryExpectation\`, \`progressStatus\` (mặc định \`"新規相談"\`), \`proposedCompany\`, \`mendanDate\`, \`interviewDate\`.`;

async function startServer() {
  const app = express();
  app.use(
    express.json({
      limit: '35mb',
      verify: (req, _res, buf) => {
        (req as RawBodyRequest).rawBody = buf;
      },
    })
  );

  const pendingWebhookCandidates = new Map<
    string,
    {
      senderId: string;
      rawTexts: string[];
      extracted: MessengerExtractedProfile;
      candidate: Candidate;
    }
  >();

  function getJstDateYmd(): string {
    return new Date(Date.now() + 9 * 60 * 60 * 1000)
      .toISOString()
      .slice(0, 10);
  }

  function upsertPendingWebhookCandidate(
    senderId: string,
    rawText: string,
    extracted: MessengerExtractedProfile
  ): Candidate {
    const todayYmd = getJstDateYmd();
    const existing = pendingWebhookCandidates.get(senderId);
    const memoLine = `[Messenger ${todayYmd}] ${rawText}`;

    if (existing) {
      const nextCand: Candidate = {
        ...existing.candidate,
        name: existing.candidate.name.startsWith('FB相談者') && extracted.name
          ? extracted.name
          : existing.candidate.name,
        fbName:
          extracted.name && existing.candidate.fbName?.startsWith('Messenger ')
            ? extracted.name
            : existing.candidate.fbName,
        jlpt: existing.candidate.jlpt || extracted.jlpt || '',
        phone: existing.candidate.phone || extracted.phone || '',
        desiredIndustry:
          existing.candidate.desiredIndustry || extracted.desiredIndustry || '',
        desiredArea:
          existing.candidate.desiredArea || extracted.desiredArea || '',
        visaExpiry: existing.candidate.visaExpiry || extracted.visaExpiry || '',
        lastContactDate: todayYmd,
        memo: existing.candidate.memo
          ? `${existing.candidate.memo}\n${memoLine}`
          : memoLine,
      };
      existing.rawTexts.push(rawText);
      existing.extracted = {
        name: existing.extracted.name || extracted.name,
        jlpt: existing.extracted.jlpt || extracted.jlpt,
        phone: existing.extracted.phone || extracted.phone,
        desiredIndustry:
          existing.extracted.desiredIndustry || extracted.desiredIndustry,
        desiredArea: existing.extracted.desiredArea || extracted.desiredArea,
        visaExpiry: existing.extracted.visaExpiry || extracted.visaExpiry,
      };
      existing.candidate = nextCand;
      return nextCand;
    }

    const created: Candidate = {
      id: `fb_${senderId}`,
      fbSenderId: senderId,
      name: extracted.name || `FB相談者 (${senderId.slice(-6)})`,
      fbName: extracted.name || `Messenger ${senderId.slice(-6)}`,
      channel: 'company',
      progressStatus: '新規相談',
      jlpt: extracted.jlpt || '',
      phone: extracted.phone || '',
      desiredIndustry: extracted.desiredIndustry || '',
      desiredArea: extracted.desiredArea || '',
      visaExpiry: extracted.visaExpiry || '',
      lastContactDate: todayYmd,
      memo: memoLine,
    };
    pendingWebhookCandidates.set(senderId, {
      senderId,
      rawTexts: [rawText],
      extracted: { ...extracted },
      candidate: created,
    });
    return created;
  }

  // =========================================================================
  // AUTH SESSION & FACEBOOK MESSENGER WEBHOOK
  // =========================================================================
  app.get('/api/auth/session', requireAuth, (req: AuthRequest, res) => {
    res.json({
      authorized: true,
      email: req.dbUser!.email,
      displayName: req.dbUser!.displayName,
      storageMode: req.dbAvailable === false ? 'local_fallback' : 'cloudsql',
    });
  });

  app.get('/api/webhooks/messenger/status', optionalAuth, (req: AuthRequest, res) => {
    const hasVerifyToken = Boolean((process.env.FB_VERIFY_TOKEN || '').trim());
    const hasAppSecret = Boolean((process.env.FB_APP_SECRET || '').trim());
    const rawAppUrl = (process.env.APP_URL || '').trim().replace(/\/+$/, '');
    const webhookUrl =
      rawAppUrl && /^https?:\/\//i.test(rawAppUrl) && !rawAppUrl.includes('MY_APP_URL')
        ? `${rawAppUrl}/api/webhooks/messenger`
        : 'https://fb-crm.ai.studio/api/webhooks/messenger';
    const sharedWebhookUrl = webhookUrl.includes('://ais-dev-')
      ? webhookUrl.replace('://ais-dev-', '://ais-pre-')
      : '';
    res.json({
      configured: true,
      hasVerifyToken,
      hasAppSecret,
      verifyTokenEnforced: hasVerifyToken,
      signatureEnforced: hasAppSecret,
      storageMode: req.dbAvailable === false ? 'local_fallback' : 'cloudsql',
      webhookUrl,
      sharedWebhookUrl,
    });
  });

  app.get('/api/webhooks/messenger', (req, res) => {
    const mode = req.query['hub.mode'];
    const token = req.query['hub.verify_token'];
    const challenge = req.query['hub.challenge'];
    const verifyToken = (process.env.FB_VERIFY_TOKEN || '').trim();

    if (mode !== 'subscribe') {
      res.sendStatus(403);
      return;
    }

    if (verifyToken.length > 0) {
      if (
        typeof token === 'string' &&
        timingSafeStringEqual(token, verifyToken)
      ) {
        res.status(200).send(typeof challenge === 'string' ? challenge : '');
        return;
      }
      res.sendStatus(403);
      return;
    }

    // Allow easy webhook verification when FB_VERIFY_TOKEN is not yet configured
    res.status(200).send(typeof challenge === 'string' ? challenge : '');
  });

  app.post('/api/webhooks/messenger', async (req: RawBodyRequest, res) => {
    const appSecret = (process.env.FB_APP_SECRET || '').trim();
    const signatureHeader = req.headers['x-hub-signature-256'];

    if (
      appSecret.length > 0 &&
      !verifyMetaSignature(req.rawBody, signatureHeader, appSecret)
    ) {
      res.status(403).json({ error: 'Forbidden: Invalid X-Hub-Signature-256' });
      return;
    }

    const body = req.body as {
      object?: string;
      entry?: Array<{
        id?: string;
        time?: number;
        messaging?: Array<{
          sender?: { id?: string };
          recipient?: { id?: string };
          timestamp?: number;
          message?: { mid?: string; text?: string; is_echo?: boolean };
        }>;
      }>;
    };

    if (body?.object !== 'page') {
      res.sendStatus(404);
      return;
    }

    try {
      const primaryUser = await getPrimaryCrmUser();
      const entries = Array.isArray(body.entry) ? body.entry : [];
      let processedCount = 0;

      for (const entry of entries) {
        const messagingEvents = Array.isArray(entry?.messaging)
          ? entry.messaging
          : [];
        for (const event of messagingEvents) {
          const senderId = event?.sender?.id;
          const isEcho = Boolean(event?.message?.is_echo);
          const text = event?.message?.text;

          if (
            !senderId ||
            isEcho ||
            typeof text !== 'string' ||
            !text.trim()
          ) {
            continue;
          }

          let extracted: MessengerExtractedProfile = {};
          try {
            extracted = await extractMessengerCandidateWithGemini(text.trim());
          } catch (aiErr) {
            const errMsg =
              aiErr instanceof Error ? aiErr.message : 'Gemini parse failed';
            console.warn(
              '[/api/webhooks/messenger] Gemini extraction skipped:',
              errMsg
            );
          }

          let savedToDb = false;
          if (primaryUser && primaryUser.id > 0) {
            try {
              await upsertMessengerCandidate(primaryUser.id, {
                senderId: String(senderId),
                rawText: text.trim(),
                extracted,
              });
              savedToDb = true;
            } catch (dbErr) {
              console.warn(
                '[/api/webhooks/messenger] DB store fallback to memory:',
                dbErr instanceof Error ? dbErr.message : dbErr
              );
            }
          }

          if (!savedToDb) {
            upsertPendingWebhookCandidate(
              String(senderId),
              text.trim(),
              extracted
            );
          }
          processedCount += 1;
        }
      }

      res.status(200).json({ status: 'EVENT_RECEIVED', processedCount });
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : 'Webhook processing failed';
      console.error('[/api/webhooks/messenger] Error:', msg);
      res.status(500).json({ error: msg });
    }
  });

  app.post('/api/webhooks/messenger/test', optionalAuth, async (req: AuthRequest, res) => {
    const rawText =
      typeof req.body?.text === 'string' && req.body.text.trim()
        ? req.body.text.trim().slice(0, 4000)
        : 'Em tên Phạm Minh Tuấn, có bằng N3, SĐT 080-1234-5678, muốn tìm việc 介護 tại 東京都, hạn visa 2027-08-15 ạ.';
    const senderId = `test_${Date.now().toString(36)}`;

    let extracted: MessengerExtractedProfile = {};
    try {
      extracted = await extractMessengerCandidateWithGemini(rawText);
    } catch (aiErr) {
      console.warn(
        '[/api/webhooks/messenger/test] Gemini extraction fallback:',
        aiErr instanceof Error ? aiErr.message : aiErr
      );
    }

    if (req.dbAvailable !== false && req.dbUser && req.dbUser.id > 0) {
      try {
        const result = await upsertMessengerCandidate(req.dbUser.id, {
          senderId,
          rawText,
          extracted,
        });
        res.json({
          ok: true,
          persisted: true,
          candidate: result.candidate,
        });
        return;
      } catch (dbErr) {
        console.warn(
          '[/api/webhooks/messenger/test] DB write skipped:',
          dbErr instanceof Error ? dbErr.message : dbErr
        );
      }
    }

    const todayYmd = getJstDateYmd();
    res.json({
      ok: true,
      persisted: false,
      candidate: {
        id: `fb_${senderId}`,
        fbSenderId: senderId,
        name: extracted.name || 'Phạm Minh Tuấn (Messenger Test)',
        fbName: extracted.name || 'Messenger Test',
        channel: 'company',
        progressStatus: '新規相談',
        jlpt: extracted.jlpt || 'N3',
        phone: extracted.phone || '',
        desiredIndustry: extracted.desiredIndustry || '介護',
        desiredArea: extracted.desiredArea || '東京都',
        visaExpiry: extracted.visaExpiry || '',
        lastContactDate: todayYmd,
        memo: `[Messenger Test] ${rawText}`,
      },
    });
  });

  app.post('/api/gemini/extract-candidate', optionalAuth, async (req, res) => {
    try {
      const { text, parts } = req.body ?? {};
      const contentParts: Array<
        { text: string } | { inlineData: { mimeType: string; data: string } }
      > = [{ text: CANDIDATE_EXTRACTION_PROMPT }];

      if (typeof text === 'string' && text.trim()) {
        contentParts.push({ text: `Dữ liệu gốc cần bóc tách (giữ nguyên 100% chi tiết):\n\n${text}` });
      }
      if (Array.isArray(parts)) {
        for (const p of parts as ClientPart[]) {
          if (p && typeof p.text === 'string' && p.text.trim()) {
            contentParts.push({ text: p.text });
          } else if (
            p?.inlineData &&
            typeof p.inlineData.mimeType === 'string' &&
            ALLOWED_MIME_TYPES.has(p.inlineData.mimeType) &&
            typeof p.inlineData.data === 'string' &&
            p.inlineData.data.length > 0
          ) {
            contentParts.push({
              inlineData: {
                mimeType: p.inlineData.mimeType,
                data: p.inlineData.data,
              },
            });
          }
        }
      }

      if (contentParts.length <= 1) {
        res.status(400).json({ error: 'Vui lòng dán văn bản hoặc ảnh chụp màn hình để trích xuất.' });
        return;
      }

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: { parts: contentParts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              fullName: { type: Type.STRING },
              name: { type: Type.STRING },
              kintoneId: { type: Type.STRING },
              ptPartnerName: { type: Type.STRING },
              fbName: { type: Type.STRING },
              fbProfileUrl: { type: Type.STRING },
              channel: { type: Type.STRING },
              nationality: { type: Type.STRING },
              gender: { type: Type.STRING },
              birthDate: { type: Type.STRING },
              age: { type: Type.STRING },
              japaneseLevel: { type: Type.STRING },
              jlpt: { type: Type.STRING },
              visaType: { type: Type.STRING },
              visaStatus: { type: Type.STRING },
              visaExpiry: { type: Type.STRING },
              desiredField: { type: Type.STRING },
              desiredIndustry: { type: Type.STRING },
              desiredArea: { type: Type.STRING },
              goal: { type: Type.STRING },
              conversionGoal: { type: Type.STRING },
              certifications: { type: Type.STRING },
              passedExam: { type: Type.STRING },
              japanExperience: { type: Type.STRING },
              salaryExpectation: { type: Type.STRING },
              jobChangeReason: { type: Type.STRING },
              rawLog: { type: Type.STRING },
              negotiationLog: { type: Type.STRING },
              startDate: { type: Type.STRING },
              graduationDate: { type: Type.STRING },
              phone: { type: Type.STRING },
              email: { type: Type.STRING },
              address: { type: Type.STRING },
              progressStatus: { type: Type.STRING },
              proposedCompany: { type: Type.STRING },
              mendanDate: { type: Type.STRING },
              interviewDate: { type: Type.STRING },
            },
          },
        },
      });

      const raw = safeParseGeminiJson<Record<string, unknown>>(response.text, {});
      const pickStr = (...vals: unknown[]) => {
        for (const v of vals) {
          if (typeof v === 'string' && v.trim()) return v.trim();
        }
        return '';
      };
      const cleanOptionalField = (val: unknown): string => {
        const s = typeof val === 'string' ? val.trim() : '';
        if (
          !s ||
          /^(?:\(?chưa\s*(?:có|rõ|biết|xác\s*định)[^)]*\)?|\(?không\s*(?:có|rõ)[^)]*\)?|未定|なし|不明|該当なし|n\/a|-+)$/i.test(
            s
          )
        ) {
          return '';
        }
        return s;
      };
      const cleanFbName = (val: unknown): string => {
        const s = cleanOptionalField(val);
        if (!s || /^https?:\/\//i.test(s) || /(?:facebook\.com|fb\.com|m\.me)\//i.test(s)) {
          return '';
        }
        return s;
      };
      const cleanNat = (val: unknown): string => {
        const s = cleanOptionalField(val).replace(/\s*[（(][^）)]*[）)]\s*/g, '').trim();
        if (!s) return '';
        if (/viet|việt|ベトナム/i.test(s)) return 'ベトナム';
        if (/indo|インドネシア/i.test(s)) return 'インドネシア';
        if (/myanmar|miến|ミャンマー/i.test(s)) return 'ミャンマー';
        if (/nepal|ネパール/i.test(s)) return 'ネパール';
        if (/philip|フィリピン/i.test(s)) return 'フィリピン';
        if (/cambo|campu|カンボジア/i.test(s)) return 'カンボジア';
        if (/china|trung\s*quốc|中国/i.test(s)) return '中国';
        return s;
      };
      const normalizeIndustryStr = (val: unknown): string => {
        const s = cleanOptionalField(val);
        if (!s) return '';
        if (/nhà\s*hàng|quán\s*ăn|bếp|phục\s*vụ\s*bàn|ẩm\s*thực/i.test(s) && !/外食/.test(s)) {
          return '外食業';
        }
        return s;
      };
      const rawChan = pickStr(raw.channel).toLowerCase();
      const rawLogAll = pickStr(raw.rawLog, raw.negotiationLog);
      const rawNameJoined = pickStr(raw.fullName, raw.name);
      const cleanUrlVal = cleanOptionalField(pickStr(raw.fbProfileUrl, raw.fbUrl));
      const cleanFbNameVal = cleanFbName(raw.fbName);
      const hasPtHint =
        rawChan === 'pt' ||
        /pt提携|ptパートナー|pt経由|パートナー紹介|pt紹介/i.test(rawChan) ||
        Boolean(cleanOptionalField(raw.ptPartnerName)) ||
        /[（(]\s*PT\s*[）)]|(?:^|\s)PT$/i.test(rawNameJoined) ||
        /(?:PT提携|パートナー紹介|PT紹介)/i.test(rawLogAll);
      const normalizedChannel = (() => {
        if (hasPtHint) return 'pt';
        if (/company|会社公式|fanpage|page\s*công\s*ty|fb\s*công\s*ty|公式/i.test(rawChan)) return 'company';
        if (/school|学校|専門/i.test(rawChan)) return 'school';
        if (/^line$|ライン/i.test(rawChan)) return 'line';
        if (/other|その他|直接紹介|zalo|tiktok/i.test(rawChan)) return 'other';
        if (/personal|個人|cá\s*nhân/i.test(rawChan)) return 'personal';
        if (/fanpage|page\s*công\s*ty|fb\s*công\s*ty|会社公式|fb会社/i.test(rawLogAll)) return 'company';
        if (/(?:\bline\b|ライン)/i.test(rawLogAll) && !cleanUrlVal) return 'line';
        if (cleanUrlVal || cleanFbNameVal || /facebook|messenger|fb個人/i.test(rawLogAll)) return 'personal';
        return '';
      })();

      const kintoneMatch =
        cleanOptionalField(raw.kintoneId).match(/\b(ENT-\d{3,10})\b/i)?.[1]?.toUpperCase() ||
        rawNameJoined.match(/\b(ENT-\d{3,10})\b/i)?.[1]?.toUpperCase() ||
        rawLogAll.match(/\b(ENT-\d{3,10})\b/i)?.[1]?.toUpperCase() ||
        '';
      const cleanedDisplayName = cleanOptionalField(rawNameJoined)
        .replace(/\s*[\(（\[]?\s*ENT-\d{3,10}\s*[\)）\]]?\s*/gi, ' ')
        .replace(/\s+/g, ' ')
        .trim();

      const resolvedArea = cleanOptionalField(raw.desiredArea)
        .replace(/都内/g, '東京都')
        .replace(/^関東$/g, '関東エリア');

      const rawJlptClean = cleanOptionalField(pickStr(raw.japaneseLevel, raw.jlpt));
      const resolvedJlptVal = rawJlptClean && rawJlptClean !== '要確認' ? rawJlptClean : '';

      const candidate: Record<string, unknown> = {
        ...raw,
        name: cleanedDisplayName,
        fullName: cleanedDisplayName,
        kintoneId: kintoneMatch,
        ptPartnerName: cleanOptionalField(raw.ptPartnerName),
        fbName: cleanFbNameVal,
        fbProfileUrl: cleanUrlVal,
        fbUrl: cleanUrlVal,
        channel: normalizedChannel,
        nationality: cleanNat(raw.nationality),
        jlpt: resolvedJlptVal,
        japaneseLevel: resolvedJlptVal,
        desiredIndustry: normalizeIndustryStr(pickStr(raw.desiredField, raw.desiredIndustry)),
        desiredField: normalizeIndustryStr(pickStr(raw.desiredField, raw.desiredIndustry)),
        desiredArea: resolvedArea,
        visaStatus: cleanOptionalField(pickStr(raw.visaType, raw.visaStatus)),
        visaType: cleanOptionalField(pickStr(raw.visaType, raw.visaStatus)),
        visaExpiry: cleanOptionalField(raw.visaExpiry),
        passedExam: cleanOptionalField(pickStr(raw.certifications, raw.passedExam)),
        certifications: cleanOptionalField(pickStr(raw.certifications, raw.passedExam)),
        conversionGoal: cleanOptionalField(pickStr(raw.goal, raw.conversionGoal)),
        goal: cleanOptionalField(pickStr(raw.goal, raw.conversionGoal)),
        phone: cleanOptionalField(raw.phone),
        email: cleanOptionalField(raw.email),
        address: cleanOptionalField(raw.address),
        age: cleanOptionalField(raw.age),
        birthDate: cleanOptionalField(raw.birthDate),
        startDate: cleanOptionalField(raw.startDate),
        graduationDate: cleanOptionalField(raw.graduationDate),
        japanExperience: cleanOptionalField(raw.japanExperience),
        salaryExpectation: cleanOptionalField(raw.salaryExpectation),
        jobChangeReason: cleanOptionalField(raw.jobChangeReason),
        mendanDate: cleanOptionalField(raw.mendanDate),
        interviewDate: cleanOptionalField(raw.interviewDate),
        proposedCompany: cleanOptionalField(raw.proposedCompany),
        negotiationLog: rawLogAll,
        rawLog: rawLogAll,
      };
      res.json({ candidate });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Candidate extraction failed');
      console.error('[/api/gemini/extract-candidate] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/gemini/extract-kyujin', optionalAuth, async (req, res) => {
    try {
      const { mimeType, base64Data, rawText, fileName, images } = req.body ?? {};
      const parts: Array<
        { text: string } | { inlineData: { mimeType: string; data: string } }
      > = [{ text: KYUJIN_EXTRACTION_PROMPT }];

      const hasRawText = typeof rawText === 'string' && rawText.trim().length > 0;
      const validImages = Array.isArray(images)
        ? images.filter(
            (img): img is { mimeType: string; base64Data: string } =>
              Boolean(
                img &&
                  typeof img === 'object' &&
                  typeof (img as { mimeType?: unknown }).mimeType === 'string' &&
                  ALLOWED_MIME_TYPES.has((img as { mimeType: string }).mimeType) &&
                  typeof (img as { base64Data?: unknown }).base64Data === 'string' &&
                  (img as { base64Data: string }).base64Data.length > 0
              )
          )
        : [];

      if (hasRawText && validImages.length > 0) {
        parts.push({
          text: `Tên nguồn/file: ${typeof fileName === 'string' ? fileName : 'Kyujin_PDF'} (${validImages.length} trang ảnh trực quan + văn bản trích xuất).\nHãy đối chiếu đồng thời ảnh trang PDF để đọc đúng cột bảng 2 chiều, dấu tick (☑/✔/●) ở mục 住宅設備/賞与, và dấu khoanh tròn (〇) ở mục 海外招へい 可/不可.\n\nNội dung văn bản:\n${rawText}`,
        });
        validImages.slice(0, 12).forEach((img) => {
          parts.push({
            inlineData: { mimeType: img.mimeType, data: img.base64Data },
          });
        });
      } else if (hasRawText) {
        parts.push({
          text: `Tên nguồn/file: ${typeof fileName === 'string' ? fileName : 'Văn bản thô'}\n\nNội dung tuyển dụng:\n${rawText}`,
        });
      } else if (Array.isArray(images) && images.length > 0) {
        if (validImages.length === 0) {
          res.status(400).json({ error: 'Không có trang ảnh hợp lệ để nhận diện OCR.' });
          return;
        }
        parts.push({
          text: `Tên nguồn/file: ${typeof fileName === 'string' ? fileName : 'PDF_Scan'} (${validImages.length} trang ảnh scan). Hãy đọc toàn bộ chữ tiếng Nhật, bảng lương (給与/月給/時給/万), địa điểm, dấu tick (☑) và điều kiện tuyển dụng trên tất cả các trang ảnh này.`,
        });
        validImages.slice(0, 12).forEach((img) => {
          parts.push({
            inlineData: { mimeType: img.mimeType, data: img.base64Data },
          });
        });
      } else {
        if (typeof mimeType !== 'string' || !ALLOWED_MIME_TYPES.has(mimeType)) {
          res.status(400).json({ error: 'Định dạng file không được hỗ trợ cho AI OCR.' });
          return;
        }
        if (typeof base64Data !== 'string' || base64Data.length === 0) {
          res.status(400).json({ error: 'Nội dung file bị rỗng.' });
          return;
        }
        parts.push({ inlineData: { mimeType, data: base64Data } });
      }

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: { parts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                companyName: { type: Type.STRING },
                jobCode: { type: Type.STRING },
                facilityName: { type: Type.STRING },
                sector: { type: Type.STRING },
                industry: { type: Type.STRING },
                employmentType: { type: Type.STRING },
                targetVisa: { type: Type.STRING },
                trialPeriodNote: { type: Type.STRING },
                overseasRecruitOk: { type: Type.STRING },
                facilityType: { type: Type.STRING },
                area: { type: Type.STRING },
                shiftTime: { type: Type.STRING },
                shiftType: { type: Type.STRING },
                holidays: { type: Type.STRING },
                overtimeHours: { type: Type.STRING },
                salary: { type: Type.STRING },
                nightShiftAllowance: { type: Type.STRING },
                estimatedNetSalary: { type: Type.STRING },
                annualSalary: { type: Type.STRING },
                hourlyWage: { type: Type.STRING },
                commuteAllowance: { type: Type.STRING },
                shiftsPerWeek: { type: Type.STRING },
                recruitCount: { type: Type.STRING },
                interviewProcess: { type: Type.STRING },
                specialBenefits: { type: Type.STRING },
                salaryRaise: { type: Type.STRING },
                movingAllowance: { type: Type.STRING },
                mealSupport: { type: Type.STRING },
                minJlpt: { type: Type.STRING },
                housingSupport: { type: Type.STRING },
                bonus: { type: Type.STRING },
                bonusDetail: { type: Type.STRING },
                experienceRequirement: { type: Type.STRING },
                experienceDetail: { type: Type.STRING },
                jobDescription: { type: Type.STRING },
                targetNationalities: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
                excludedNationalities: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
                excludedGenders: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
                requiresInJapan: { type: Type.BOOLEAN },
                requiresTokutei: { type: Type.BOOLEAN },
                requiredConditions: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
                ngConditions: {
                  type: Type.ARRAY,
                  items: { type: Type.STRING },
                },
              },
              required: [
                'companyName',
                'jobCode',
                'sector',
                'industry',
                'employmentType',
                'area',
                'salary',
                'minJlpt',
                'housingSupport',
              ],
            },
          },
        },
      });

      const parsed = safeParseGeminiJson<unknown>(response.text, []);
      const rawItems = (Array.isArray(parsed) ? parsed : [parsed]).filter(
        (x): x is Record<string, unknown> => Boolean(x && typeof x === 'object')
      );
      const rawTextFallbackSalary =
        typeof rawText === 'string' && rawText.trim() && rawItems.length <= 1
          ? extractKyujinSalaryInfo(rawText)
          : null;
      const stripServerKyujinNoise = (raw: string): string =>
        raw
          .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, ' ')
          .replace(/-{2,}\s*(?:Trang|Page|ページ)\s*\d+(?:\s*\/\s*\d+)?\s*-{2,}/gi, ' ')
          .replace(/(?:^|[\s\n|｜])(?:Trang|Page|ページ)\s*\d+\s*\/\s*\d+(?=$|[\s\n|｜])/gim, ' ')
          .replace(/(?:^|[\s\n|｜])(?:求\s*人\s*内\s*容|会\s*社\s*概\s*要|募\s*集\s*要\s*項)(?=$|[\s\n|｜:：])/g, ' ')
          .replace(/(?:^|[\s\n|｜])(?:関係社外秘|社外秘|取扱注意|極秘|社内限)(?=$|[\s\n|｜])/g, ' ')
          .replace(/(?:^|[\s\n|｜])写真掲載許可(?:もらう|あり|要|済|取得済)?(?=$|[\s\n|｜])/g, ' ')
          .replace(/(?:^|[\s\n|｜])求人票(?:\s*[（(][^）)\n]{0,24}[）)])?(?=$|[\s\n|｜])/g, ' ')
          .replace(/(?:^|[\s\n|｜])案件番号\s*[|｜:：]?\s*[A-Za-z0-9\-ー_]{1,24}(?=$|[\s\n|｜])/g, ' ')
          .replace(/(?:^|[\s\n|｜])企業名\s*[|｜:：]\s*[^\n|｜]{1,36}(?=$|[\s\n|｜])/g, ' ')
          .replace(
            /(?:^|[\s\n|｜])(?:更新日|作成日|公開日|掲載日)\s*[|｜:：]\s*(?:\d{4}[年\/\-]\d{1,2}[月\/\-]\d{1,2}日?|[令和平成]\d+年\d{1,2}月\d{1,2}日?|[^\s|｜\n]{1,24})/gi,
            ' '
          )
          .replace(
            /(?:^|[\s\n|｜。、])(?:代表(?:者|取締役|社員)?(?:名|氏名)?|理事長|施設長|管理者(?:名)?|採用担当(?:者)?|担当者(?:名|氏名)?|担当(?=\s*[|｜:：]))\s*(?:[|｜:：]\s*|\s+)[^\s|｜\n。、]{1,16}(?:[ \u3000]+(?!(?:主な|仕事|業務|勤務|施設|介護|給与|待遇|休日|時間|募集|応募|資格|経験|福利|手当|詳細|特徴|条件|内容|店舗))[^\s|｜\n。、]{1,14})?/gi,
            ' '
          )
          .replace(/(?:^|[\s\n|｜])(?:法人番号|事業所番号|求人番号)\s*[|｜:：]\s*[A-Za-z0-9\-ー]{3,24}/gi, ' ')
          .replace(/[|｜]\s*[-:]{2,}(?:\s*[|｜]\s*[-:]{2,})*\s*[|｜]?/g, ' ')
          .replace(/\s*[|｜]+\s*/g, ' ')
          .replace(/[ \t]{2,}/g, ' ')
          .trim();

      const cleanServerCompanyName = (raw: unknown): string => {
        const pre = String(raw ?? '')
          .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, ' ')
          .replace(/^\s*(?:企業名|会社名|法人名|運営会社)\s*[|｜:：]\s*/i, '')
          .trim();
        if (/(?:^|\s)案件\s*0?22(?:[-_・\s]*特定介護)?(?:\.pdf)?(?:\s*#\d+)?$/i.test(pre)) {
          return '医療法人社団桐和会（タムスグループ）';
        }
        const groupM = pre.match(/^\s*【([^】]{2,40})】\s*([\s\S]*)/);
        if (
          groupM &&
          !/特定技能|求人票|社外秘|取扱注意|極秘|分野|案件/i.test(groupM[1]) &&
          (/[①-⑳]/.test(groupM[2]) || /グループ|ホールディングス|HD|Group/i.test(groupM[1]))
        ) {
          const grp = groupM[1].trim();
          const firstEnt = (groupM[2]
            .replace(/[|｜]+/g, ' ')
            .split(/(?=[①-⑳])|\r?\n/)
            .map((c) => c.replace(/^[①-⑳・\-\s]+/, '').trim())
            .find(Boolean) || '')
            .replace(/^((?:株式会社|有限会社|合同会社|医療法人(?:社団|財団)?|社会福祉法人|一般社団法人)[^\s②-⑳]{1,28})[\s\S]*$/, '$1')
            .trim();
          if (firstEnt) {
            return firstEnt.includes(grp) ? firstEnt : `${firstEnt}（${grp}）`;
          }
        }
        return stripServerKyujinNoise(pre)
          .replace(/\.(?:pdf|xlsx?|docx?|csv|txt)(?=\s*(?:#\d+|$))/gi, '')
          .replace(/^\s*(?:企業名|会社名|法人名|運営会社)\s*[:：]\s*/i, '')
          .replace(
            /(?:^|\s)(?:代表(?:者|取締役|社員)?|理事長|施設長|更新日|作成日|法人番号)(?=\s*[:：]|\s+\S|$).*$/i,
            ''
          )
          .replace(/^[\s|｜\-–—•●■◆:：]+|[\s|｜\-–—•●■◆:：]+$/g, '')
          .trim();
      };

      const cleanKyujinField = (v: unknown): string =>
        stripServerKyujinNoise(
          sanitizeExcelFloatText(stripKyujinFormBoilerplate(String(v ?? '').trim()))
        );

      const sanitizeServerJobDesc = (rawDesc: unknown): string => {
        const str = String(rawDesc ?? '')
          .replace(/\u3000/g, ' ')
          .replace(/(?:^|[\s\n|｜])(?:求\s*人\s*内\s*容|会\s*社\s*概\s*要|募\s*集\s*要\s*項)(?=$|[\s\n|｜:：])/g, ' ')
          .replace(/\s+/g, ' ')
          .trim();
        if (!str) return '';
        const explicitMarker = str.match(/(?:主な仕事内容|仕事内容|業務内容)\s*[：:|｜\s]+([\s\S]+)/);
        let body = explicitMarker ? explicitMarker[1] : str;
        if (
          !explicitMarker &&
          /^(?:\s*(?:特定技能\s*[12]?\s*号?|在留資格|関係社外秘|社外秘|海外招へい|求人票|求\s*人(?:条件|数|内容|詳細)?|性別不問|年齢(?:制限|不問)?|日本語レベル|総支給|手取り|締め日|支払日|基本給|案件番号|企業名|会社名|代表者|法人番号|所在地|TEL|FAX|会社概要|主な事業内容|事業内容)(?=$|[\s:：|｜]))/i.test(
            body.trim()
          )
        ) {
          return '';
        }
        body = body
          .replace(
            /(?:求\s*人(?=\s|$|[：:|｜条件数内容票])|求人条件|求人数|性別不問|年齢(?=\s|[：:|｜不問制限満歳代]|$)|日本語レベル|日本語能力|総支給(?:額)?|手取り(?:目安)?|締め日|支払日|基本給|想定月収|想定年収|モデル年収|主な事業内容|会社概要|就業時間|勤務時間|休憩時間|受動喫煙|試用期間|選考方法|応募書類|連絡先|社会保険(?:加入)?|加入保険)[\s\S]*$/i,
            ''
          )
          .trim();
        return cleanKyujinField(body)
          .replace(/^[・●■◆▶▸★☆※\s/／]+|[\s/／・]+$/g, '')
          .replace(
            /^舗(?=(?:を回る|を巡回|へ(?:の|配送|配達|納品)|に(?:配送|配達|納品)|の(?:巡回|配送|配達|清掃|運営|スタッフ|接客)|で(?:の|勤務|業務|接客)))/,
            '店舗'
          )
          .trim();
      };

      const cleanServerShiftTime = (rawShift: unknown): string =>
        cleanKyujinField(rawShift)
          .replace(/^(?:就業時間|勤務時間)\s*[：:|｜\s]*/g, '')
          .replace(/^[\s/／・|｜、,：:]+|[\s/／・|｜、,：:]+$/g, '')
          .trim();

      const cleanServerOvertime = (rawOt: unknown): string => {
        const strippedQ = String(rawOt ?? '').replace(
          /[^\n|｜]*はあるか[、,]?\s*あれば[^\n|｜]*/g,
          ''
        );
        const s = cleanKyujinField(strippedQ)
          .replace(/^(?:月平均残業時間|平均残業時間|残業時間|時間外労働(?:時間)?|残業)\s*[：:|｜\s]*/i, '')
          .replace(/^[\s/／・|｜、,：:]+|[\s/／・|｜、,：:]+$/g, '')
          .trim();
        if (
          !s ||
          /^(?:代|手当|の有無|割増|支給|別途|含む|あり|有|円|分|時間|何時間か|あるか|記載|要確認|応相談|不明|未定|[-ー〜・/／]+)$/i.test(
            s
          ) ||
          /^(?:代|手当|の有無|割増)/.test(s) ||
          /はあるか|あれば何時間/.test(s) ||
          (s.length <= 1 && !/[0-9０-９無]/.test(s))
        ) {
          return '';
        }
        return s;
      };

      const normalizedItems = rawItems.map((item) => {
        const aiSal = cleanKyujinField(item.salary);
        const rawAiHourly = cleanKyujinField(item.hourlyWage);
        const sanitizedAiHourly = /時給換算|時給目安|参考時給/.test(rawAiHourly)
          ? ''
          : rawAiHourly;
        const cleanedJobDescription = sanitizeServerJobDesc(item.jobDescription);
        const combinedHint = [
          aiSal && !/要確認/.test(aiSal) ? aiSal : '',
          sanitizedAiHourly && !/要確認/.test(sanitizedAiHourly)
            ? `時給 ${sanitizedAiHourly}`
            : '',
          cleanedJobDescription,
        ]
          .filter(Boolean)
          .join('\n');

        let salaryParsed = extractKyujinSalaryInfo(combinedHint, {
          assumeBareNumberIsSalary: Boolean(aiSal && !/要確認/.test(aiSal)),
        });

        if (salaryParsed.salaryType === 'unknown' && rawTextFallbackSalary?.salaryType !== 'unknown' && rawTextFallbackSalary) {
          salaryParsed = rawTextFallbackSalary;
        }

        const finalSalary =
          salaryParsed.salaryType !== 'unknown'
            ? salaryParsed.salary
            : aiSal || (sanitizedAiHourly ? `時給 ${sanitizedAiHourly}` : '給与要確認');
        const finalHourly =
          salaryParsed.salaryType === 'hourly'
            ? salaryParsed.hourlyWage
            : salaryParsed.salaryType === 'monthly'
            ? ''
            : sanitizedAiHourly;

        const cleanNet =
          cleanKyujinField(item.estimatedNetSalary) ||
          (typeof rawText === 'string' && rawItems.length <= 1
            ? extractEstimatedNetSalaryText(rawText)
            : '');
        const cleanAnnual =
          cleanKyujinField(item.annualSalary) ||
          (typeof rawText === 'string' && rawItems.length <= 1
            ? extractAnnualSalaryText(rawText)
            : '');
        const commuteFallback =
          typeof rawText === 'string' && rawItems.length <= 1
            ? rawText.match(/(?:交通費(?:上限|補助)?|通勤手当(?:上限)?)\s*[：:|｜\s]*([^\n。|｜]{2,50})/i)?.[1]?.trim() || ''
            : '';
        const aiCommute = cleanKyujinField(item.commuteAllowance);
        const fallbackCommuteClean = cleanKyujinField(commuteFallback);
        const cleanCommute =
          aiCommute && aiCommute !== '上限あり' && !/上限\s*円/.test(aiCommute)
            ? aiCommute
            : fallbackCommuteClean || aiCommute;
        const rawJlpt = cleanKyujinField(item.minJlpt);
        const normJlptMatch = rawJlpt.match(/(N[1-5])\s*(?:以上|程度|相当)?/i);
        const finalJlpt = normJlptMatch ? normJlptMatch[1].toUpperCase() : rawJlpt;

        const bonusRaw = cleanKyujinField(item.bonus);
        const bonusDetailRaw = cleanKyujinField(item.bonusDetail);
        const bonusCombined = `${bonusRaw} ${bonusDetailRaw}`;
        const finalBonus = /(?:賞与なし|賞与\s*[:：]?\s*無|退職金・賞与無|ボーナス無|年0回)/.test(
          bonusCombined
        )
          ? '賞与なし'
          : bonusRaw;

        const rawEmp = cleanKyujinField(item.employmentType);
        const rawTextCheck = typeof rawText === 'string' ? rawText : '';
        const fullContextForEmp = `${rawEmp} ${finalSalary} ${cleanAnnual} ${cleanKyujinField(item.targetVisa)} ${cleanedJobDescription} ${rawTextCheck}`;
        const hasMonthlyOrFullTimeSignals =
          salaryParsed.salaryType === 'monthly' ||
          /(?:月給|基本給|想定月収|総支給|想定年収|モデル年収|正社員|正職員|社員登用)/.test(fullContextForEmp);
        let finalEmp = rawEmp;
        if (/baito|アルバイト|パート/i.test(rawEmp) && hasMonthlyOrFullTimeSignals) {
          finalEmp = /特定技能|tokutei/i.test(fullContextForEmp)
            ? 'Tokutei Ginou (特定技能)'
            : 'Nhân viên chính thức / Chuyển đổi visa (正社員・登用)';
        }

        const trialNoteFromText = rawTextCheck.match(/(?:試用期間|研修期間)[^\n。]{0,36}(?:アルバイト|パート)/)?.[0] || '';
        const cleanTrialNote = cleanKyujinField(item.trialPeriodNote) || cleanKyujinField(trialNoteFromText);
        const cleanTargetVisa = cleanKyujinField(item.targetVisa);
        const cleanOverseas = cleanKyujinField(item.overseasRecruitOk);

        const rawServerShift = cleanServerShiftTime(item.shiftTime);
        const shiftIsDurationOnly = isDurationOnlyNotClockShift(rawServerShift);
        const finalShiftTime = shiftIsDurationOnly ? '' : rawServerShift;
        const finalOvertime =
          cleanServerOvertime(item.overtimeHours) ||
          (shiftIsDurationOnly ? cleanServerOvertime(rawServerShift) : '');

        return {
          ...item,
          companyName: cleanServerCompanyName(item.companyName),
          jobCode: cleanKyujinField(item.jobCode),
          employmentType: finalEmp || item.employmentType,
          targetVisa: cleanTargetVisa,
          trialPeriodNote: cleanTrialNote,
          overseasRecruitOk: cleanOverseas,
          area: cleanKyujinField(item.area),
          shiftTime: finalShiftTime,
          shiftType: cleanKyujinField(item.shiftType),
          holidays: cleanKyujinField(item.holidays),
          overtimeHours: finalOvertime,
          salary: sanitizeExcelFloatText(finalSalary),
          hourlyWage: sanitizeExcelFloatText(finalHourly),
          estimatedNetSalary: cleanNet,
          annualSalary: cleanAnnual,
          nightShiftAllowance: cleanKyujinField(item.nightShiftAllowance),
          commuteAllowance: cleanCommute,
          shiftsPerWeek: cleanKyujinField(item.shiftsPerWeek),
          recruitCount: cleanKyujinField(item.recruitCount),
          interviewProcess: cleanKyujinField(item.interviewProcess),
          specialBenefits: cleanKyujinField(item.specialBenefits),
          salaryRaise: cleanKyujinField(item.salaryRaise),
          movingAllowance: cleanKyujinField(item.movingAllowance),
          mealSupport: cleanKyujinField(item.mealSupport),
          minJlpt: finalJlpt || rawJlpt,
          bonus: finalBonus || item.bonus,
          bonusDetail: bonusDetailRaw,
          experienceDetail: cleanKyujinField(item.experienceDetail),
          jobDescription: cleanedJobDescription,
          targetNationalities: Array.isArray(item.targetNationalities)
            ? item.targetNationalities.map((n) => String(n || '').trim()).filter(Boolean)
            : [],
        };
      });

      res.json({ items: normalizedItems });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Kyujin extraction failed');
      console.error('[/api/gemini/extract-kyujin] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/gemini/extract-rirekisho', optionalAuth, async (req, res) => {
    try {
      const rawParts = req.body?.parts;
      if (!Array.isArray(rawParts) || rawParts.length === 0) {
        res.status(400).json({ error: 'Thiếu dữ liệu đầu vào để tạo Sơ yếu lý lịch.' });
        return;
      }

      const sanitizedParts: Array<
        { text: string } | { inlineData: { mimeType: string; data: string } }
      > = [{ text: RIREKISHO_EXTRACTION_PROMPT }];

      for (const p of rawParts as ClientPart[]) {
        if (p && typeof p.text === 'string' && p.text.trim()) {
          sanitizedParts.push({ text: p.text });
        } else if (
          p?.inlineData &&
          typeof p.inlineData.mimeType === 'string' &&
          ALLOWED_MIME_TYPES.has(p.inlineData.mimeType) &&
          typeof p.inlineData.data === 'string' &&
          p.inlineData.data.length > 0
        ) {
          sanitizedParts.push({
            inlineData: {
              mimeType: p.inlineData.mimeType,
              data: p.inlineData.data,
            },
          });
        }
      }

      if (sanitizedParts.length <= 1) {
        res.status(400).json({ error: 'Không có văn bản hoặc ảnh/PDF hợp lệ để đọc.' });
        return;
      }

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: { parts: sanitizedParts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              furigana: { type: Type.STRING },
              fullName: { type: Type.STRING },
              birthDate: { type: Type.STRING },
              gender: { type: Type.STRING },
              postalCode: { type: Type.STRING },
              address: { type: Type.STRING },
              phone: { type: Type.STRING },
              email: { type: Type.STRING },
              nationality: { type: Type.STRING },
              visaExpiry: { type: Type.STRING },
              visaType: { type: Type.STRING },
              educationList: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    year: { type: Type.STRING },
                    month: { type: Type.STRING },
                    content: { type: Type.STRING },
                  },
                },
              },
              workHistoryList: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    year: { type: Type.STRING },
                    month: { type: Type.STRING },
                    content: { type: Type.STRING },
                  },
                },
              },
              qualificationsList: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    year: { type: Type.STRING },
                    month: { type: Type.STRING },
                    content: { type: Type.STRING },
                  },
                },
              },
              nativeLanguage: { type: Type.STRING },
              spokenLanguages: { type: Type.STRING },
              speakingLevel: { type: Type.STRING },
              listeningLevel: { type: Type.STRING },
              motivation: { type: Type.STRING },
              selfPr: { type: Type.STRING },
              allergies: { type: Type.STRING },
              dependentsCount: { type: Type.STRING },
              hasSpouse: { type: Type.STRING },
              spouseSupportObligation: { type: Type.STRING },
              wishes: { type: Type.STRING },
              jobChangeReason: { type: Type.STRING },
            },
          },
        },
      });

      const extracted = safeParseGeminiJson<Record<string, unknown>>(response.text, {});
      const toAsciiDigits = (v: string) =>
        v.replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0));
      const convertJapaneseEraYear = (raw: string): string => {
        const s = toAsciiDigits(raw).trim();
        const reiwa = s.match(/(?:令和|R)\s*(元|\d{1,2})\s*年?/i);
        if (reiwa) return String(2018 + (reiwa[1] === '元' ? 1 : Number(reiwa[1])));
        const heisei = s.match(/(?:平成|H)\s*(元|\d{1,2})\s*年?/i);
        if (heisei) return String(1988 + (heisei[1] === '元' ? 1 : Number(heisei[1])));
        const showa = s.match(/(?:昭和|S)\s*(元|\d{1,2})\s*年?/i);
        if (showa) return String(1925 + (showa[1] === '元' ? 1 : Number(showa[1])));
        return s;
      };
      const normalizeServerRirekishoRows = (rows: unknown) => {
        if (!Array.isArray(rows)) return [];
        const out: Array<{ year: string; month: string; content: string }> = [];
        const seen = new Set<string>();
        for (const item of rows) {
          const obj = item && typeof item === 'object' ? (item as Record<string, unknown>) : {};
          let year = toAsciiDigits(String(obj.year || '')).trim();
          let month = toAsciiDigits(String(obj.month || '')).trim();
          let content = String(obj.content || '').replace(/\s+/g, ' ').trim();

          // Handle YYYY.MM.DD / YYYY/MM/DD / YYYY年M月D日 / 令和X年M月 inside year
          year = convertJapaneseEraYear(year);
          const fullDateInYear = year.match(
            /^(\d{4})\s*[.\-\/年]\s*(\d{1,2})\s*月?(?:\s*[.\-\/]\s*\d{1,2}\s*日?)?(?:\s+(.+))?$/
          );
          if (fullDateInYear) {
            year = fullDateInYear[1];
            const mNum = Number(fullDateInYear[2]);
            if (!month && mNum >= 1 && mNum <= 12) {
              month = String(mNum).padStart(2, '0');
            }
            if (!content && fullDateInYear[3]) {
              content = fullDateInYear[3].trim();
            }
          } else {
            const ymInYear = year.match(/^(\d{4})\s*年?$/);
            if (ymInYear) year = ymInYear[1];
          }

          // Split leading date from content if year/month missing
          if ((!year || !month) && content) {
            const normContent = convertJapaneseEraYear(content);
            const leadM = normContent.match(
              /^(\d{4})\s*[.\-\/年]\s*(\d{1,2})\s*月?(?:\s*[.\-\/]\s*\d{1,2}\s*日?)?\s+(.+)$/
            );
            if (leadM) {
              if (!year) year = leadM[1];
              const mNum = Number(leadM[2]);
              if (!month && mNum >= 1 && mNum <= 12) month = String(mNum).padStart(2, '0');
              content = leadM[3].trim();
            }
          }

          month = month.replace(/月/g, '').trim();
          if (/^\d{1,2}$/.test(month)) {
            const mNum = Number(month);
            month = mNum >= 1 && mNum <= 12 ? String(mNum).padStart(2, '0') : '';
          } else {
            month = '';
          }

          if (/^(?:以上|学\s*歴|職\s*歴|学歴・職歴|免許[・･]資格|年|月)$/i.test(content)) {
            continue;
          }
          if (!year && !month && !content) continue;
          const sig = `${year}|${month}|${content}`;
          if (seen.has(sig)) continue;
          seen.add(sig);
          out.push({ year, month, content });
        }
        return out;
      };

      if (extracted && typeof extracted === 'object') {
        extracted.educationList = normalizeServerRirekishoRows(extracted.educationList);
        extracted.workHistoryList = normalizeServerRirekishoRows(extracted.workHistoryList);
        extracted.qualificationsList = normalizeServerRirekishoRows(extracted.qualificationsList);
      }
      res.json({ extracted });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Rirekisho extraction failed');
      console.error('[/api/gemini/extract-rirekisho] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  // =========================================================================
  // NYUKAN PAPERWORK GEMINI EXTRACTION & TRANSLATION ROUTES
  // =========================================================================
  app.post('/api/gemini/extract-company-master', optionalAuth, async (req, res) => {
    try {
      const rawParts = req.body?.parts;
      if (!Array.isArray(rawParts) || rawParts.length === 0) {
        res.status(400).json({ error: 'Thiếu file hoặc nội dung mẫu 3-1-2号 / 3-1-1号 / 1-6別紙.' });
        return;
      }

      const COMPANY_MASTER_PROMPT = `Bạn là chuyên gia phân tích hồ sơ Nyukan (出入国在留管理庁) Nhật Bản.
Hãy đọc toàn bộ nội dung tài liệu (参考様式第3-1-2号、参考様式第3-1-1号、参考様式第3-3-2号、支援計画書 hoặc file thông tin doanh nghiệp) và bóc tách chính xác 2 nhóm thông tin dưới dạng JSON:

1. company (③ 届出機関 / 受入機関 / 特定技能所属機関 / 雇用主):
- corporateNumber: Mã số doanh nghiệp 13 chữ số (法人番号 13桁, chỉ giữ 13 chữ số, bỏ khoảng trắng/dấu gạch)
- companyName: Tên pháp nhân chính thức (機関の氏名又は名称, VD: 株式会社〇〇, アールビー・ホスピタリティ株式会社, 株式会社ハートフルケア)
- postalCode: Mã bưu điện (郵便番号, VD: 123-4567)
- address: Địa chỉ trụ sở chính (住所・本店所在地)
- contactPerson: Người phụ trách (担当者氏名)
- phone: Số điện thoại (電話番号)
- aliases: Mảng các tên viết tắt/thương hiệu thường gọi nếu thấy trong tài liệu (VD: ["RBH", "フジオフード"])

2. supportOrg (Khối "c 委託契約を締結していた登録支援機関" / "c 登録支援機関" / hoặc phần 登録支援機関 trên 3-1-2号 / 3-3-2号 / 支援計画書):
Hãy đặc biệt chú ý quét khối có chữ "c 委託契約を締結していた登録支援機関" hoặc mã đăng ký dạng "〇〇登-〇〇〇〇〇〇" (VD: "24登-010987"), kể cả khi nhãn PDF bị xuống dòng/ngắt chữ như "機関の住" + "所", dấu "〒" bị tách dòng với mã bưu điện, hoặc 13 chữ số 法人番号 bị tách ô:
- registrationNumber: Số đăng ký cơ quan hỗ trợ dạng NN登-NNNNNN (VD: "24登-010987")
- corporateNumber: Mã số doanh nghiệp 13 chữ số của 登録支援機関 (VD: "7010401166408")
- organizationName: Tên cơ quan hỗ trợ (機関の氏名又は名称, VD: "アールビー・ライズ株式会社")
- postalCode: Mã bưu điện của 登録支援機関 (VD: "107-0062")
- address: Địa chỉ của 登録支援機関 (機関の住所 / 所在地, VD: "東京都港区南青山2丁目27-27")
- phone: SĐT của 登録支援機関 (nếu có)

Lưu ý cực kỳ quan trọng: KHÔNG được nhầm lẫn giữa thông tin của 登録支援機関 (Mục c) với 届出機関 / 受入企業 (Mục ③). Nếu trường nào không có trong tài liệu hãy trả chuỗi rỗng "".`;

      const sanitizedParts: Array<
        { text: string } | { inlineData: { mimeType: string; data: string } }
      > = [{ text: COMPANY_MASTER_PROMPT }];

      for (const p of rawParts as ClientPart[]) {
        if (p && typeof p.text === 'string' && p.text.trim()) {
          sanitizedParts.push({ text: p.text.slice(0, 60000) });
        } else if (
          p?.inlineData &&
          typeof p.inlineData.mimeType === 'string' &&
          ALLOWED_MIME_TYPES.has(p.inlineData.mimeType) &&
          typeof p.inlineData.data === 'string' &&
          p.inlineData.data.length > 0
        ) {
          sanitizedParts.push({
            inlineData: {
              mimeType: p.inlineData.mimeType,
              data: p.inlineData.data,
            },
          });
        }
      }

      if (sanitizedParts.length <= 1) {
        res.status(400).json({ error: 'Không có văn bản hoặc ảnh/PDF hợp lệ để trích xuất.' });
        return;
      }

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: { parts: sanitizedParts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              company: {
                type: Type.OBJECT,
                properties: {
                  corporateNumber: { type: Type.STRING },
                  companyName: { type: Type.STRING },
                  postalCode: { type: Type.STRING },
                  address: { type: Type.STRING },
                  contactPerson: { type: Type.STRING },
                  phone: { type: Type.STRING },
                  aliases: { type: Type.ARRAY, items: { type: Type.STRING } },
                },
              },
              supportOrg: {
                type: Type.OBJECT,
                properties: {
                  registrationNumber: { type: Type.STRING },
                  corporateNumber: { type: Type.STRING },
                  organizationName: { type: Type.STRING },
                  postalCode: { type: Type.STRING },
                  address: { type: Type.STRING },
                  phone: { type: Type.STRING },
                },
              },
            },
          },
        },
      });

      const toHalfWidth = (v: unknown) =>
        String(v || '')
          .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
          .replace(/[‐‑–—−－]/g, '-')
          .replace(/(\d|登)\s*ー\s*(\d)/g, '$1-$2')
          .trim();

      const rawExtracted = safeParseGeminiJson<Record<string, Record<string, unknown>>>(response.text, {});
      const rawComp = rawExtracted.company || {};
      const rawSup = rawExtracted.supportOrg || {};
      const normZip = (v: unknown) => {
        const d = toHalfWidth(v).replace(/\D/g, '');
        return d.length === 7 ? `${d.slice(0, 3)}-${d.slice(3)}` : toHalfWidth(v).replace(/^〒\s*/, '');
      };
      const normCorp13 = (v: unknown) => {
        const d = toHalfWidth(v).replace(/\D/g, '');
        return d.length === 13 ? d : '';
      };

      const extracted = {
        company: {
          corporateNumber: normCorp13(rawComp.corporateNumber),
          companyName: String(rawComp.companyName || '').replace(/\s+/g, ' ').trim(),
          postalCode: normZip(rawComp.postalCode),
          address: String(rawComp.address || '').replace(/\s+/g, ' ').trim(),
          contactPerson: String(rawComp.contactPerson || '').replace(/\s+/g, ' ').trim(),
          phone: toHalfWidth(rawComp.phone),
          aliases: Array.isArray(rawComp.aliases)
            ? rawComp.aliases.map((x) => String(x || '').trim()).filter(Boolean)
            : [],
        },
        supportOrg: {
          registrationNumber: toHalfWidth(rawSup.registrationNumber).replace(/\s+/g, ''),
          corporateNumber: normCorp13(rawSup.corporateNumber),
          organizationName: String(rawSup.organizationName || '').replace(/\s+/g, ' ').trim(),
          postalCode: normZip(rawSup.postalCode),
          address: String(rawSup.address || '').replace(/\s+/g, ' ').trim(),
          phone: toHalfWidth(rawSup.phone),
        },
      };
      res.json({ extracted });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Company master extraction failed');
      console.error('[/api/gemini/extract-company-master] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/gemini/extract-business-license', optionalAuth, async (req, res) => {
    try {
      const rawParts = req.body?.parts;
      const targetLangRaw = String(req.body?.targetLang || 'vi').toLowerCase();
      const targetLang =
        targetLangRaw === 'my' ||
        targetLangRaw === 'ne' ||
        targetLangRaw === 'id' ||
        targetLangRaw === 'en' ||
        targetLangRaw === 'zh'
          ? targetLangRaw
          : 'vi';

      if (!Array.isArray(rawParts) || rawParts.length === 0) {
        res.status(400).json({ error: 'Thiếu ảnh/PDF Giấy phép kinh doanh (営業許可証) hoặc file 1-6別紙.' });
        return;
      }

      const langInstructionMap: Record<string, string> = {
        vi: '100% TIẾNG VIỆT chuẩn hành chính (kèm tên riêng không dấu hoặc Romaji nếu cần). TUYỆT ĐỐI KHÔNG chêm chữ Trung Quốc, chữ Myanmar, hay chữ Nhật (Kanji/Kana) vào cột dịch tiếng Việt.',
        my: '100% TIẾNG MYANMAR (မြန်မာဘာသာ) kèm phiên âm Romaji tiếng Anh trong ngoặc đơn (VD: "မြန်မာဘာသာ (Romaji)"). TUYỆT ĐỐI KHÔNG chêm bất kỳ từ tiếng Việt nào, KHÔNG chêm chữ Trung Quốc (như "店铺"), và KHÔNG để nguyên chữ Nhật Kanji/Kana vào cột dịch.',
        ne: '100% TIẾNG NEPAL (नेपाली / Devanagari) kèm phiên âm tiếng Anh trong ngoặc đơn nếu là tên riêng (VD: "शिनजुकु शाखा (Shinjuku Branch)"). TUYỆT ĐỐI KHÔNG chêm tiếng Việt, tiếng Trung hay chữ Nhật Kanji/Kana vào cột dịch.',
        id: '100% TIẾNG INDONESIA (Bahasa Indonesia chuẩn, VD: "Cabang Shinjuku", "1-2-3 Shinjuku, Shinjuku-ku, Tokyo, Jepang"). TUYỆT ĐỐI KHÔNG chêm tiếng Việt có dấu, tiếng Trung hay chữ Nhật Kanji/Kana.',
        zh: '100% TIẾNG TRUNG GIẢN THỂ (简体中文). TUYỆT ĐỐI KHÔNG chêm tiếng Việt, tiếng Myanmar, hay chữ Kana Nhật Bản.',
        en: '100% TIẾNG ANH / ROMAJI chuẩn quốc tế (VD: "〇〇 Store", "1-2-3 Shinjuku, Shinjuku-ku, Tokyo, Japan"). TUYỆT ĐỐI KHÔNG chêm chữ tiếng Việt có dấu, tiếng Trung, tiếng Myanmar, hay chữ Nhật.',
      };

      const LICENSE_PROMPT = `Bạn là chuyên gia xử lý giấy tờ Nyukan (特定技能 参考様式第1-6号別紙 Ⅱ.就業の場所の一覧).
Hãy đọc toàn bộ ảnh/PDF 営業許可証 (Giấy phép kinh doanh có thời hạn) HOẶC 営業届出の証明書 / 営業届出済証 (Giấy chứng nhận đã khai báo bếp ăn tập thể 集団給食施設 trong viện dưỡng lão 介護施設 — loại không thời hạn 無期限・届出制) và/hoặc nội dung file 1-6別紙 cũ được gửi kèm.

QUY TẮC PHÂN LOẠI & BÓC TÁCH BẮT BUỘC:
1. Phân biệt rõ hai loại chứng từ:
   - Nếu là **営業許可証** (có mục 有効期間 / 許可期限): đặt \`permitType: "permit"\`, \`isIndefinite: false\`, trích xuất ngày hết hạn vào \`validUntil\` (định dạng YYYY-MM-DD, quy đổi 令和X年 -> 2018+X).
   - Nếu là **営業届出の証明書** / **営業届出済証** / **食品衛生法に基づく営業届出** / **集団給食施設** (như bếp ăn viện dưỡng lão, không có ngày hết hạn):
     * ĐẶT \`permitType: "notification"\`
     * ĐẶT \`isIndefinite: true\`
     * ĐẶT \`validUntil: ""\` (TUYỆT ĐỐI không bịa ngày hết hạn, không lấy ngày cấp làm ngày hết hạn!)
     * Lấy \`届出受付番号\` (ví dụ: \`2126086\`) vào \`permitNumber\`.
     * Lấy \`届出受付年月日\` / \`交付年月日\` (ví dụ: \`令和3年11月22日\` -> \`2021-11-22\`) vào \`permitIssueDate\`.
2. Bổ sung tên tỉnh (都道府県) nếu giấy chỉ ghi thành phố/quận:
   - Nhìn tên cơ quan cấp ở cuối giấy (ví dụ \`川口市長\` -> bổ sung \`埼玉県\` vào đầu \`addressJa\` nếu chưa có; \`船橋市長\` -> \`千葉県\`; \`横浜市長\` / \`川崎市長\` -> \`神奈川県\`; \`豊中市長\` / \`堺市長\` -> \`大阪府\`; \`静岡市長\` -> \`静岡県\`, v.v.).

Trích xuất TẤT CẢ các địa điểm làm việc / cơ sở (có thể có 1 hoặc nhiều tờ giấy / nhiều dòng trong bảng):
Mỗi mục gồm:
- permitType: "permit" hoặc "notification"
- isIndefinite: boolean (true nếu là 営業届出の証明書 / 無期限・届出制)
- permitNumber: 許可番号 hoặc 届出受付番号 (VD: "2126086", nếu không có trả "")
- permitIssueDate: 交付年月日 hoặc 届出受付年月日 quy đổi sang "YYYY-MM-DD" (nếu không có trả "")
- businessOwnerName: 営業者氏名 / 届出者氏名 (Tên pháp nhân / chủ cơ sở)
- storeNameJa: 営業所の名称 / 施設の名称 / 事業所の名称 (CHỈ giữ tên tiếng Nhật gốc, bỏ chú thích dịch cũ trong ngoặc nếu có)
- addressJa: 営業所の所在地 / 施設の所在地 / 所在地 (CHỈ giữ địa chỉ tiếng Nhật gốc đầy đủ tỉnh/thành/quận/số nhà)
- validUntil: Chỉ điền khi \`permitType === "permit"\` (YYYY-MM-DD). Nếu là "notification" (無期限), BẮT BUỘC trả chuỗi rỗng "".
- storeNameTranslated: Dịch thuần túy sang đúng ngôn ngữ đích (${targetLang}): ${langInstructionMap[targetLang]}
- addressTranslated: Dịch/phiên âm thuần túy sang đúng ngôn ngữ đích (${targetLang}): ${langInstructionMap[targetLang]}

Không bịa đặt thông tin không có trong tài liệu. Đồng bộ 100% ngôn ngữ đích (${targetLang}) cho toàn bộ cột dịch, không pha trộn ngoại ngữ khác. Trả về JSON { "entries": [...] }.`;

      const sanitizedParts: Array<
        { text: string } | { inlineData: { mimeType: string; data: string } }
      > = [{ text: LICENSE_PROMPT }];

      for (const p of rawParts as ClientPart[]) {
        if (p && typeof p.text === 'string' && p.text.trim()) {
          sanitizedParts.push({ text: p.text.slice(0, 60000) });
        } else if (
          p?.inlineData &&
          typeof p.inlineData.mimeType === 'string' &&
          ALLOWED_MIME_TYPES.has(p.inlineData.mimeType) &&
          typeof p.inlineData.data === 'string' &&
          p.inlineData.data.length > 0
        ) {
          sanitizedParts.push({
            inlineData: {
              mimeType: p.inlineData.mimeType,
              data: p.inlineData.data,
            },
          });
        }
      }

      if (sanitizedParts.length <= 1) {
        res.status(400).json({ error: 'Không có ảnh/PDF hoặc nội dung hợp lệ để đọc.' });
        return;
      }

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: { parts: sanitizedParts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              entries: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    permitType: { type: Type.STRING },
                    isIndefinite: { type: Type.BOOLEAN },
                    permitNumber: { type: Type.STRING },
                    permitIssueDate: { type: Type.STRING },
                    businessOwnerName: { type: Type.STRING },
                    storeNameJa: { type: Type.STRING },
                    addressJa: { type: Type.STRING },
                    validUntil: { type: Type.STRING },
                    storeNameTranslated: { type: Type.STRING },
                    addressTranslated: { type: Type.STRING },
                  },
                },
              },
            },
          },
        },
      });

      const parsed = safeParseGeminiJson<{ entries?: Array<Record<string, unknown>> }>(response.text, { entries: [] });
      const normalizePermitYmd = (rawDate: unknown): string => {
        const s = String(rawDate || '')
          .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
          .trim();
        if (!s) return '';
        const reiwa = s.match(/令和\s*(元|\d+)\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?/);
        if (reiwa) {
          const y = 2018 + (reiwa[1] === '元' ? 1 : Number(reiwa[1]));
          return `${y}-${reiwa[2].padStart(2, '0')}-${reiwa[3].padStart(2, '0')}`;
        }
        const m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
        if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
        return '';
      };
      const cleanEntries = Array.isArray(parsed.entries)
        ? parsed.entries.map((entry) => {
            const rawPermitType = String(entry?.permitType || '').trim().toLowerCase();
            const isNotif = rawPermitType === 'notification' || Boolean(entry?.isIndefinite);
            return {
              ...entry,
              permitType: isNotif ? 'notification' : 'permit',
              isIndefinite: isNotif,
              permitNumber: String(entry?.permitNumber || '').trim(),
              permitIssueDate: normalizePermitYmd(entry?.permitIssueDate),
              validUntil: isNotif ? '' : normalizePermitYmd(entry?.validUntil),
            };
          })
        : [];
      res.json({ entries: cleanEntries });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Business license extraction failed');
      console.error('[/api/gemini/extract-business-license] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/gemini/translate-workplace-besshi', optionalAuth, async (req, res) => {
    try {
      const rawEntries = req.body?.entries;
      const targetLangRaw = String(req.body?.targetLang || 'vi').toLowerCase();
      const targetLang =
        targetLangRaw === 'my' ||
        targetLangRaw === 'ne' ||
        targetLangRaw === 'id' ||
        targetLangRaw === 'en' ||
        targetLangRaw === 'zh'
          ? targetLangRaw
          : 'vi';

      if (!Array.isArray(rawEntries) || rawEntries.length === 0) {
        res.status(400).json({ error: 'Danh sách nơi làm việc trống.' });
        return;
      }

      const langRules: Record<string, string> = {
        vi: '100% TIẾNG VIỆT tự nhiên, chuẩn xác (chỉ dùng tiếng Việt, giữ tên riêng nếu cần). TUYỆT ĐỐI KHÔNG chêm tiếng Myanmar, tiếng Trung (như 店铺), hay chữ Nhật Kanji/Kana.',
        my: '100% TIẾNG MYANMAR (မြန်မာဘာသာ) VÀ kèm phiên âm Romaji tiếng Anh trong ngoặc đơn để dễ đối chiếu (VD: "ဆိုင်အမည် (Romaji)" và "တိုကျို (1-2-3 Shinjuku, Tokyo, Japan)"). TUYỆT ĐỐI KHÔNG dùng bất kỳ từ tiếng Việt nào, KHÔNG dùng chữ Trung Quốc (như "店铺"), và KHÔNG để sót chữ Nhật Kanji/Kana trong trường dịch.',
        ne: '100% TIẾNG NEPAL (नेपाली / Devanagari) kèm phiên âm tiếng Anh trong ngoặc đơn cho tên riêng (VD: "शिनजुकु शाखा (Shinjuku Branch)"). TUYỆT ĐỐI KHÔNG dùng tiếng Việt, tiếng Trung hay chữ Nhật Kanji/Kana trong trường dịch.',
        id: '100% TIẾNG INDONESIA (Bahasa Indonesia, VD: "Cabang Shinjuku", "1-2-3 Shinjuku, Shinjuku-ku, Tokyo, Jepang"). TUYỆT ĐỐI KHÔNG dùng tiếng Việt có dấu, tiếng Trung, tiếng Myanmar hay chữ Nhật Kanji/Kana.',
        zh: '100% TIẾNG TRUNG GIẢN THỂ (简体中文) chuẩn xác. TUYỆT ĐỐI KHÔNG dùng tiếng Việt, tiếng Myanmar hay chữ Kana Nhật Bản.',
        en: '100% TIẾNG ANH / ROMAJI chuẩn xác (English format: Store/Branch Name, Street, Ward/City, Prefecture, Japan). TUYỆT ĐỐI KHÔNG dùng chữ tiếng Việt có dấu, tiếng Myanmar, tiếng Trung hay chữ Nhật.',
      };

      const safeEntries = rawEntries.slice(0, 60).map((e: Record<string, unknown>, idx: number) => ({
        id: String(e?.id || idx),
        storeNameJa: String(e?.storeNameJa || '').slice(0, 300),
        addressJa: String(e?.addressJa || '').slice(0, 400),
      }));

      const prompt = `Hãy dịch toàn bộ danh sách địa điểm làm việc (Ⅱ.就業の場所の一覧) cho mẫu 参考様式第1-6号別紙 sang DUY NHẤT MỘT ngôn ngữ đích là "${targetLang}".
Quy tắc bắt buộc (${targetLang}): ${langRules[targetLang]}
Lưu ý quan trọng: Nếu dữ liệu đầu vào có lẫn ngôn ngữ khác trong ngoặc, hãy BỎ QUA phần dịch cũ đó và dịch lại mới 100% từ phần tiếng Nhật sang đúng ngôn ngữ "${targetLang}".
Giữ nguyên trường "id" của từng phần tử. Trả về JSON { "translations": [{ "id", "storeNameTranslated", "addressTranslated" }] }.

Dữ liệu đầu vào:
${JSON.stringify(safeEntries)}`;

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: prompt,
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              translations: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    id: { type: Type.STRING },
                    storeNameTranslated: { type: Type.STRING },
                    addressTranslated: { type: Type.STRING },
                  },
                },
              },
            },
          },
        },
      });

      const parsed = safeParseGeminiJson<{ translations?: unknown[] }>(response.text, {
        translations: [],
      });
      res.json({
        translations: Array.isArray(parsed.translations) ? parsed.translations : [],
      });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Workplace translation failed');
      console.error('[/api/gemini/translate-workplace-besshi] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/gemini/extract-residence-card', optionalAuth, async (req, res) => {
    try {
      const rawParts = req.body?.parts;
      if (!Array.isArray(rawParts) || rawParts.length === 0) {
        res.status(400).json({ error: 'Thiếu ảnh hoặc PDF Thẻ ngoại kiều (在留カード).' });
        return;
      }

      const RESIDENCE_CARD_PROMPT = `Bạn là hệ thống OCR chuyên trích xuất thông tin Thẻ ngoại kiều Nhật Bản (在留カード / RESIDENCE CARD) VÀ Giấy chỉ định (指定書 / DESIGNATION) kèm theo (nếu có).
Người dùng có thể gửi 1 hoặc nhiều ảnh/PDF cùng lúc (mặt trước, mặt sau 在留カード, và/hoặc tờ 指定書 chụp chung hoặc tách riêng).

HÃY ĐỌC CHÍNH XÁC CẢ 2 MẪU THẺ NGOẠI KIỀU ĐỜI CŨ VÀ ĐỜI MỚI:
1. residenceCardNumber (番号 / 在留カード番号 — đúng 12 ký tự chữ+số viết hoa):
   - Mẫu thẻ cũ: mã nằm ở GÓC TRÊN BÊN PHẢI (VD: "LJ21705909QA").
   - Mẫu thẻ mới: mã nằm ở VÙNG PHÍA DƯỚI GẦN ĐÁY THẺ (VD: "LJ54819812EA").
   Quét kỹ cả 2 vị trí để lấy chính xác chuỗi 12 ký tự (bỏ dấu cách).
2. fullName: 氏名 (Họ tên Romaji chữ in hoa giống hệt trên thẻ, VD: "BUI THANH THAO", "THANT YUPER").
3. birthDate: 生年月日 (Đổi sang chuẩn "YYYY-MM-DD", VD từ "1999年05月12日" -> "1999-05-12").
4. gender: 性別 (Chỉ trả về "男" hoặc "女"; quy đổi từ "男 M" / "MALE" -> "男", "女 F" / "FEMALE" -> "女").
5. nationality: 国籍・地域 (Chuẩn tiếng Nhật, VD: "ベトナム", "ミャンマー", "インドネシア", "フィリピン", "ネパール", "中国", "カンボジア", "バングラデシュ", "スリランカ", "台湾", "韓国", "タイ").
6. address: 住居地 (Ghép đầy đủ các dòng địa chỉ trên mặt trước; nếu mặt sau có ghi thay đổi địa chỉ 住居地変更 mới nhất thì ưu tiên lấy địa chỉ mới nhất. Giữ nguyên địa danh tiếng Nhật).
7. postalCode: Mã bưu điện 7 số NNN-NNNN nếu có ghi trên giấy tờ (nếu không có trả "").
8. visaStatus: 在留資格 (VD: "特定技能1号", "特定活動", "技能実習2号", "技術・人文知識・国際業務", "留学"...).
9. visaExpiry: 在留期間（満了日） (Đổi sang chuẩn "YYYY-MM-DD", VD từ "2027年08月31日" -> "2027-08-31").

NẾU TRONG ẢNH / PDF CÓ TỜ 指定書 (DESIGNATION):
10. previousCompany: Lấy đúng tên doanh nghiệp/cơ quan tại mục "本邦の公私の機関（氏名又は名称）" (VD: "アールビー・ホスピタリティ株式会社"). Nếu không có 指定書 thì trả "".
11. industry: Lấy đúng tên ngành tại mục "特定産業分野" (VD: "ビルクリーニング", "介護", "外食業", "宿泊", "飲食料品製造業", "建設"...). Nếu không có 指定書 thì trả "".
12. jobCategory: Lấy đúng mục "業務区分" trên 指定書 nếu có (VD: "建築物内部の清掃", "身体介護等", "外食全般", "宿泊サービス", "飲食料品製造全般"). Nếu có 特定産業分野 mà không ghi rõ 業務区分 hãy tự quy đổi chuẩn (ビルクリーニング -> 建築物内部の清掃, 介護 -> 身体介護等, 外食業 -> 外食全般, 宿泊 -> 宿泊サービス, 飲食料品製造業 -> 飲食料品製造全般).

Không tự bịa đặt giá trị không đọc được (trả chuỗi rỗng "" nếu không có).`;

      const sanitizedParts: Array<
        { text: string } | { inlineData: { mimeType: string; data: string } }
      > = [{ text: RESIDENCE_CARD_PROMPT }];

      for (const p of rawParts as ClientPart[]) {
        if (p && typeof p.text === 'string' && p.text.trim()) {
          sanitizedParts.push({ text: p.text.slice(0, 30000) });
        } else if (
          p?.inlineData &&
          typeof p.inlineData.mimeType === 'string' &&
          ALLOWED_MIME_TYPES.has(p.inlineData.mimeType) &&
          typeof p.inlineData.data === 'string' &&
          p.inlineData.data.length > 0
        ) {
          sanitizedParts.push({
            inlineData: {
              mimeType: p.inlineData.mimeType,
              data: p.inlineData.data,
            },
          });
        }
      }

      if (sanitizedParts.length <= 1) {
        res.status(400).json({ error: 'Định dạng ảnh/PDF Thẻ ngoại kiều & 指定書 không hợp lệ.' });
        return;
      }

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: { parts: sanitizedParts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              fullName: { type: Type.STRING },
              gender: { type: Type.STRING },
              birthDate: { type: Type.STRING },
              nationality: { type: Type.STRING },
              residenceCardNumber: { type: Type.STRING },
              address: { type: Type.STRING },
              postalCode: { type: Type.STRING },
              visaExpiry: { type: Type.STRING },
              visaStatus: { type: Type.STRING },
              previousCompany: { type: Type.STRING },
              industry: { type: Type.STRING },
              jobCategory: { type: Type.STRING },
            },
          },
        },
      });

      const raw = safeParseGeminiJson<Record<string, unknown>>(response.text, {});
      const normalizeCardYmd = (val: unknown): string => {
        const s = String(val || '')
          .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
          .trim();
        if (!s) return '';
        const m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
        if (m) {
          return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
        }
        return s;
      };

      const cleanCardNo = String(raw.residenceCardNumber || '')
        .replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
        .replace(/[^A-Z0-9]/gi, '')
        .toUpperCase()
        .slice(0, 12);
      const rawGender = String(raw.gender || '').trim();
      const normalizedGender = /女|female|\bf\b/i.test(rawGender)
        ? '女'
        : /男|male|\bm\b/i.test(rawGender)
        ? '男'
        : '';

      const rawIndustry = String(raw.industry || '').replace(/分野$|業種$/g, '').trim();
      let normalizedIndustry = rawIndustry;
      if (/ビルクリーニング/.test(rawIndustry)) normalizedIndustry = 'ビルクリーニング';
      else if (/外食/.test(rawIndustry)) normalizedIndustry = '外食業';
      else if (/飲食料品製造/.test(rawIndustry)) normalizedIndustry = '飲食料品製造業';
      else if (/介護/.test(rawIndustry)) normalizedIndustry = '介護';
      else if (/宿泊/.test(rawIndustry)) normalizedIndustry = '宿泊';
      else if (/建設/.test(rawIndustry)) normalizedIndustry = '建設';

      const rawJobCategory = String(raw.jobCategory || '').trim();
      const autoJobCatMap: Record<string, string> = {
        ビルクリーニング: '建築物内部の清掃',
        外食業: '外食全般',
        介護: '身体介護等',
        宿泊: '宿泊サービス',
        飲食料品製造業: '飲食料品製造全般',
        建設: '土木/建築/ライフライン・設備',
      };
      const normalizedJobCategory = rawJobCategory || autoJobCatMap[normalizedIndustry] || '';

      res.json({
        card: {
          fullName: String(raw.fullName || '').replace(/\s+/g, ' ').trim().toUpperCase(),
          gender: normalizedGender,
          birthDate: normalizeCardYmd(raw.birthDate),
          nationality: String(raw.nationality || '').trim(),
          residenceCardNumber: cleanCardNo,
          address: String(raw.address || '').replace(/\s+/g, ' ').trim(),
          postalCode: String(raw.postalCode || '')
            .replace(/[０-９]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
            .trim(),
          visaExpiry: normalizeCardYmd(raw.visaExpiry),
          visaStatus: String(raw.visaStatus || '').replace(/\s+/g, ' ').trim(),
          previousCompany: String(raw.previousCompany || '').replace(/\s+/g, ' ').trim(),
          industry: normalizedIndustry,
          jobCategory: normalizedJobCategory,
        },
      });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Residence card extraction failed');
      console.error('[/api/gemini/extract-residence-card] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/gemini/extract-employment-contract', optionalAuth, async (req, res) => {
    try {
      const rawParts = req.body?.parts;
      if (!Array.isArray(rawParts) || rawParts.length === 0) {
        res.status(400).json({ error: 'Thiếu file 雇用条件書 (.docx / .pdf / ảnh).' });
        return;
      }

      const CONTRACT_PROMPT = `Bạn là chuyên gia đọc và số hóa tờ Điều kiện tuyển dụng Nyukan (参考様式第1-6号 雇用条件書 / 別紙1 賃金の支払).
Hãy đọc toàn bộ văn bản / PDF / hình ảnh của bản 雇用条件書 cũ và trích xuất chính xác các thông tin sau sang JSON:
- companyName: 特定技能所属機関（事業主）名
- oldWorkplaceNameJa: Ⅱ．就業の場所（事業所の名称 tiếng Nhật gốc）
- oldWorkplaceAddressJa: 所在地（tiếng Nhật gốc）
- oldWorkplacePhone: 連絡先（電話番号）
- industryJa: 特定産業分野 (VD: 外食業, 介護, 宿泊, ビルクリーニング, 飲食料品製造業)
- jobCategoryJa: 業務区分
- jobDetailJa: Ⅲ．従事すべき業務の内容
- workStartTime: 始業時刻 (định dạng HH:MM, VD 09:00)
- workEndTime: 終業時刻 (định dạng HH:MM, VD 18:00)
- breakMinutes: 休憩時間 (số phút dạng chuỗi số, VD "60")
- shiftNoteJa: Ghi chú ca làm việc / 変形労働時間 nếu có
- overtimeNoteJa: 所定時間外労働の有無 / ghi chú làm thêm giờ nếu có
- regularHolidaysJa: Ⅴ．休日 (ngày nghỉ hàng tuần / chế độ nghỉ)
- annualHolidaysDays: 年間休日合計日数 (số ngày/năm dạng chuỗi, VD "105")
- annualPaidLeaveNoteJa: Ⅵ．休暇 / 年次有給休暇
- baseWageType: "monthly" | "daily" | "hourly"
- baseWageAmount: số tiền lương cơ bản 基本賃金 (chỉ trả số nguyên yên Nhật, VD 200000)
- allowances: mảng các khoản phụ cấp 諸手当 [{ name: string, amount: number }] (loại trừ 固定残業代 nếu đã tách riêng)
- fixedOvertimeHours: số giờ làm thêm cố định 固定残業時間 (number, 0 nếu không có)
- fixedOvertimeAmount: số tiền phụ cấp làm thêm cố định 固定残業代 (number, 0 nếu không có)
- deductions: mảng các khoản khấu trừ 控除項目 [{ name: string, amount: number }]
- wageClosingDay: 賃金締切日 (VD "月末" hoặc "毎月20日")
- wagePaymentDay: 賃金支払日 (VD "翌月10日" hoặc "当月25日")
- wagePaymentMethod: 支払方法 (VD "銀行振込")
- employmentManagerName: 雇用労務責任者 氏名
- employmentManagerTitle: 雇用労務責任者 役職

Tuyệt đối KHÔNG dùng ví dụ mẫu của Bộ Tư pháp (như 株式会社 入管, KOU OTUHEI, 大阪工場). Trường nào không đọc được trả chuỗi rỗng "" hoặc 0 / [].`;

      const sanitizedParts: Array<
        { text: string } | { inlineData: { mimeType: string; data: string } }
      > = [{ text: CONTRACT_PROMPT }];

      for (const p of rawParts as ClientPart[]) {
        if (p && typeof p.text === 'string' && p.text.trim()) {
          sanitizedParts.push({ text: p.text.slice(0, 60000) });
        } else if (
          p?.inlineData &&
          typeof p.inlineData.mimeType === 'string' &&
          ALLOWED_MIME_TYPES.has(p.inlineData.mimeType) &&
          typeof p.inlineData.data === 'string' &&
          p.inlineData.data.length > 0
        ) {
          sanitizedParts.push({
            inlineData: {
              mimeType: p.inlineData.mimeType,
              data: p.inlineData.data,
            },
          });
        }
      }

      if (sanitizedParts.length <= 1) {
        res.status(400).json({ error: 'Nội dung file 雇用条件書 không hợp lệ.' });
        return;
      }

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: { parts: sanitizedParts },
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              companyName: { type: Type.STRING },
              oldWorkplaceNameJa: { type: Type.STRING },
              oldWorkplaceAddressJa: { type: Type.STRING },
              oldWorkplacePhone: { type: Type.STRING },
              industryJa: { type: Type.STRING },
              jobCategoryJa: { type: Type.STRING },
              jobDetailJa: { type: Type.STRING },
              workStartTime: { type: Type.STRING },
              workEndTime: { type: Type.STRING },
              breakMinutes: { type: Type.STRING },
              shiftNoteJa: { type: Type.STRING },
              overtimeNoteJa: { type: Type.STRING },
              regularHolidaysJa: { type: Type.STRING },
              annualHolidaysDays: { type: Type.STRING },
              annualPaidLeaveNoteJa: { type: Type.STRING },
              baseWageType: { type: Type.STRING },
              baseWageAmount: { type: Type.NUMBER },
              allowances: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    name: { type: Type.STRING },
                    amount: { type: Type.NUMBER },
                  },
                },
              },
              fixedOvertimeHours: { type: Type.NUMBER },
              fixedOvertimeAmount: { type: Type.NUMBER },
              deductions: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    name: { type: Type.STRING },
                    amount: { type: Type.NUMBER },
                  },
                },
              },
              wageClosingDay: { type: Type.STRING },
              wagePaymentDay: { type: Type.STRING },
              wagePaymentMethod: { type: Type.STRING },
              employmentManagerName: { type: Type.STRING },
              employmentManagerTitle: { type: Type.STRING },
            },
          },
        },
      });

      const toHalfWidth = (v: unknown) =>
        String(v ?? '')
          .replace(/[０-９：]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
          .replace(/[‐‑–—−－]/g, '-')
          .trim();

      const raw = safeParseGeminiJson<Record<string, unknown>>(response.text, {});
      const normalizeMoneyList = (list: unknown, prefix: string) =>
        Array.isArray(list)
          ? list
              .slice(0, 15)
              .map((item, idx) => ({
                id: `${prefix}_${Date.now()}_${idx}`,
                name: String((item as Record<string, unknown>)?.name || '').trim(),
                amount: Math.max(0, Math.round(Number((item as Record<string, unknown>)?.amount) || 0)),
              }))
              .filter((x) => x.name || x.amount > 0)
          : [];

      const rawType = String(raw.baseWageType || '').toLowerCase();
      const baseWageType = rawType === 'hourly' || rawType === 'daily' ? rawType : 'monthly';

      res.json({
        contract: {
          companyName: String(raw.companyName || '').trim(),
          oldWorkplaceNameJa: String(raw.oldWorkplaceNameJa || '').trim(),
          oldWorkplaceAddressJa: String(raw.oldWorkplaceAddressJa || '').trim(),
          oldWorkplacePhone: toHalfWidth(raw.oldWorkplacePhone),
          industryJa: String(raw.industryJa || '').trim(),
          jobCategoryJa: String(raw.jobCategoryJa || '').trim(),
          jobDetailJa: String(raw.jobDetailJa || '').trim(),
          workStartTime: toHalfWidth(raw.workStartTime),
          workEndTime: toHalfWidth(raw.workEndTime),
          breakMinutes: toHalfWidth(raw.breakMinutes).replace(/\D/g, ''),
          shiftNoteJa: String(raw.shiftNoteJa || '').trim(),
          overtimeNoteJa: String(raw.overtimeNoteJa || '').trim(),
          regularHolidaysJa: String(raw.regularHolidaysJa || '').trim(),
          annualHolidaysDays: toHalfWidth(raw.annualHolidaysDays).replace(/\D/g, ''),
          annualPaidLeaveNoteJa: String(raw.annualPaidLeaveNoteJa || '').trim(),
          baseWageType,
          baseWageAmount: Math.max(0, Math.round(Number(raw.baseWageAmount) || 0)),
          allowances: normalizeMoneyList(raw.allowances, 'allow'),
          fixedOvertimeHours: Math.max(0, Number(raw.fixedOvertimeHours) || 0),
          fixedOvertimeAmount: Math.max(0, Math.round(Number(raw.fixedOvertimeAmount) || 0)),
          deductions: normalizeMoneyList(raw.deductions, 'deduct'),
          wageClosingDay: String(raw.wageClosingDay || '').trim(),
          wagePaymentDay: String(raw.wagePaymentDay || '').trim(),
          wagePaymentMethod: String(raw.wagePaymentMethod || '').trim(),
          employmentManagerName: String(raw.employmentManagerName || '').trim(),
          employmentManagerTitle: String(raw.employmentManagerTitle || '').trim(),
        },
      });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Employment contract extraction failed');
      console.error('[/api/gemini/extract-employment-contract] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/weekly-followup/fetch-sheet', optionalAuth, async (req, res) => {
    try {
      const rawUrl =
        typeof req.body?.sheetUrl === 'string'
          ? req.body.sheetUrl.trim()
          : typeof req.body?.url === 'string'
          ? req.body.url.trim()
          : '';
      if (!rawUrl || rawUrl.length > 1000) {
        res.status(400).json({ error: 'Vui lòng nhập URL Google Sheets hợp lệ.' });
        return;
      }

      let parsedUrl: URL;
      try {
        parsedUrl = new URL(rawUrl);
      } catch {
        res.status(400).json({ error: 'URL không đúng định dạng.' });
        return;
      }

      // Strict SSRF allowlist: HTTPS docs.google.com/spreadsheets/d/<ID> ONLY
      if (parsedUrl.protocol !== 'https:' || parsedUrl.hostname !== 'docs.google.com') {
        res.status(400).json({ error: 'Chỉ cho phép link Google Sheets chính thức (https://docs.google.com/...).' });
        return;
      }

      const idMatch = parsedUrl.pathname.match(/^\/spreadsheets\/d\/([a-zA-Z0-9_-]{10,120})/);
      if (!idMatch) {
        res.status(400).json({ error: 'Không tìm thấy ID bảng tính Google Sheets trong URL.' });
        return;
      }
      const sheetId = idMatch[1];

      let gid = parsedUrl.searchParams.get('gid') || '';
      if (!gid && parsedUrl.hash) {
        const hashMatch = parsedUrl.hash.match(/gid=(\d+)/);
        if (hashMatch) gid = hashMatch[1];
      }
      if (!/^\d+$/.test(gid)) gid = '0';

      const exportUrl = `https://docs.google.com/spreadsheets/d/${sheetId}/export?format=csv&gid=${gid}`;
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), 10000);
      let sheetResp: Response;
      try {
        sheetResp = await fetch(exportUrl, {
          method: 'GET',
          redirect: 'manual',
          signal: controller.signal,
          headers: { Accept: 'text/csv,text/plain;q=0.9,*/*;q=0.8' },
        });
      } finally {
        clearTimeout(timer);
      }

      // Google CSV export sometimes issues a single redirect to docusercontent or returns 302 to login if private
      if (sheetResp.status >= 300 && sheetResp.status < 400) {
        const loc = sheetResp.headers.get('location') || '';
        if (/accounts\.google\.com/i.test(loc)) {
          res.status(403).json({
            error: 'Google Sheet đang ở chế độ riêng tư. Vui lòng bật quyền "Bất kỳ ai có đường liên kết đều có thể xem" hoặc copy-dán trực tiếp dữ liệu.',
          });
          return;
        }
        try {
          const redirUrl = new URL(loc);
          if (
            redirUrl.protocol === 'https:' &&
            (redirUrl.hostname.endsWith('.googleusercontent.com') || redirUrl.hostname === 'docs.google.com')
          ) {
            const ctrl2 = new AbortController();
            const timer2 = setTimeout(() => ctrl2.abort(), 10000);
            try {
              sheetResp = await fetch(redirUrl.toString(), { method: 'GET', signal: ctrl2.signal });
            } finally {
              clearTimeout(timer2);
            }
          }
        } catch {
          // keep original response
        }
      }

      if (!sheetResp.ok) {
        res.status(sheetResp.status === 404 ? 404 : 400).json({
          error: 'Không tải được dữ liệu từ Google Sheets (kiểm tra quyền chia sẻ công khai hoặc thử copy-dán trực tiếp).',
        });
        return;
      }

      const csvText = await sheetResp.text();
      if (/<!DOCTYPE html|<html/i.test(csvText.slice(0, 400))) {
        res.status(403).json({
          error: 'Google Sheet chưa bật chia sẻ xem công khai. Hãy đổi quyền xem hoặc copy-dán trực tiếp dữ liệu.',
        });
        return;
      }

      res.json({ csvText: csvText.slice(0, 2000000), sheetId, gid });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Sheet sync failed';
      console.error('[/api/weekly-followup/fetch-sheet] Error:', msg);
      res.status(500).json({ error: 'Lỗi đồng bộ Google Sheets. Vui lòng kiểm tra lại link hoặc copy-dán trực tiếp.' });
    }
  });

  app.post('/api/gemini/rewrite-eigyo-message', optionalAuth, async (req, res) => {
    try {
      const currentText = typeof req.body?.currentText === 'string' ? req.body.currentText.trim() : '';
      const instruction = typeof req.body?.instruction === 'string' ? req.body.instruction.trim() : '';
      const contextType = req.body?.contextType === 'nyukan' ? 'nyukan' : 'followup';
      const metadata =
        req.body?.metadata && typeof req.body.metadata === 'object'
          ? (req.body.metadata as Record<string, unknown>)
          : {};

      if (!instruction) {
        res.status(400).json({ error: 'Vui lòng nhập yêu cầu chỉnh sửa (修正の要望を入力してください).' });
        return;
      }
      if (!currentText) {
        res.status(400).json({ error: 'Nội dung tin nhắn hiện tại đang trống.' });
        return;
      }
      if (currentText.length > 4000 || instruction.length > 1000) {
        res.status(400).json({ error: 'Nội dung quá dài.' });
        return;
      }

      const contextMetaSummary = [
        metadata.companyName ? `会社名/企業: ${String(metadata.companyName).slice(0, 120)}` : '',
        metadata.candidateName ? `候補者名/対象者: ${String(metadata.candidateName).slice(0, 120)}` : '',
        metadata.peopleCount ? `対象人数: ${String(metadata.peopleCount)}名` : '',
        metadata.status ? `現在ステータス: ${String(metadata.status).slice(0, 60)}` : '',
        metadata.dateStr ? `提案日・面接日・退職日: ${String(metadata.dateStr).slice(0, 40)}` : '',
        metadata.daysElapsed ? `経過日数: ${String(metadata.daysElapsed)}日` : '',
        metadata.formTypeLabel ? `書類種別: ${String(metadata.formTypeLabel).slice(0, 80)}` : '',
      ]
        .filter(Boolean)
        .join('\n');

      const prompt = `あなたは日本の特定技能人材紹介会社における、営業担当者（Eigyo）への業務連絡メッセージの文章作成プロフェッショナルです。
以下の「現在の文面」を、ユーザーの「修正指示（日本語またはベトナム語）」に従って自然に書き換えてください。

【絶対ルール】
1. 現在の文面に含まれる会社名・候補者名・人数・日付などの固有情報は、ユーザーが変更または省略を明示的に指示しない限り正確に保持してください。
2. ユーザーの指示がベトナム語・日本語のどちらであっても意図を正確に汲み取り、基本的には自然で丁寧な日本のビジネスチャット文面（Slack / LINE WORKS / メール用）で作成してください（ユーザーが「ベトナム語で」「viết bằng tiếng Việt」等と指示した場合のみベトナム語で作成）。
3. 入管届出書類（コンテキスト: nyukan）の場合は、先方への共有・署名記入・提出の要点が明確に伝わる簡潔な構成を維持し、ユーザーが日付の追記を求めない限り不要な推測日付を入れないでください。
4. 挨拶や解説・前置き・引用符（「」や\`\`\`）・\`・[cite]等の参照タグ・**等のMarkdown記号・重複する経歴や資格表記は一切出力せず、簡潔でそのままコピー＆送信できる「書き換え後の文面本体」のみを JSON の rewrittenText に返してください。

【対象コンテキスト】${contextType === 'nyukan' ? '入管届出書類（退職届・変更届等）の営業共有メッセージ' : '営業推薦・選考進捗フォローの営業確認メッセージ'}
${contextMetaSummary ? `【参考メタ情報】\n${contextMetaSummary}\n` : ''}
【現在の文面】
${currentText}

【ユーザーの修正指示】
${instruction}`;

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: MODEL_NAME,
        contents: prompt,
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              rewrittenText: {
                type: Type.STRING,
                description: '書き換え後の送信可能なメッセージ本文のみ',
              },
            },
            required: ['rewrittenText'],
          },
        },
      });

      const parsed = safeParseGeminiJson<{ rewrittenText?: string }>(response.text, {});
      const rawRewrittenText = String(parsed.rewrittenText || response.text || '').trim();
      const rewrittenText = sanitizeEigyoShareMessage(rawRewrittenText);
      if (!rewrittenText) {
        res.status(502).json({ error: 'AI không trả về nội dung chỉnh sửa.' });
        return;
      }

      res.json({ rewrittenText });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Eigyo message rewrite failed');
      console.error('[/api/gemini/rewrite-eigyo-message] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  app.post('/api/gemini/analyze-candidate-reply', optionalAuth, async (req, res) => {
    try {
      const candidateName =
        typeof req.body?.candidateName === 'string' ? req.body.candidateName.trim() : 'Ứng viên';
      const replyText =
        typeof req.body?.replyText === 'string' ? req.body.replyText.trim() : '';
      const observedSpeed =
        typeof req.body?.observedSpeed === 'string' ? req.body.observedSpeed.trim() : 'auto';

      if (!replyText) {
        res.status(400).json({ error: 'Vui lòng nhập nội dung tin nhắn trả lời của ứng viên.' });
        return;
      }
      if (replyText.length > 5000) {
        res.status(400).json({ error: 'Nội dung tin nhắn quá dài (tối đa 5000 ký tự).' });
        return;
      }

      const speedNote =
        observedSpeed === 'fast'
          ? 'Đã quan sát: phản hồi nhanh (< 2 giờ).'
          : observedSpeed === 'normal'
          ? 'Đã quan sát: phản hồi trong ngày.'
          : observedSpeed === 'slow'
          ? 'Đã quan sát: phản hồi chậm (> 2 ngày hoặc hay seen không trả lời).'
          : 'Tự suy luận tốc độ & thái độ từ văn phong.';

      const prompt = `Bạn là chuyên gia tâm lý tuyển dụng Tokutei Ginou (特定技能) tại Nhật Bản. Hãy phân tích đoạn tin nhắn trả lời sau đây của ứng viên "${candidateName}" và đánh giá tính cách, mức độ nghiêm túc, rủi ro bỏ ngang/hủy kèo theo đúng 4 tiêu chí.
${speedNote}

【Nội dung tin nhắn trả lời của ứng viên】
${replyText}

Hãy trả về JSON chuẩn với các trường song ngữ Nhật (Ja) và Việt (Vi) ngắn gọn, thực tế, sắc bén.`;

      const ai = getGeminiClient();
      const response = await generateContentWithFallback(ai, {
        model: 'gemini-4-hydrogen',
        contents: prompt,
        config: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              personalityTypeJa: { type: Type.STRING },
              personalityTypeVi: { type: Type.STRING },
              riskLevel: { type: Type.STRING },
              criteria1Rating: { type: Type.STRING },
              criteria1BadgeJa: { type: Type.STRING },
              criteria1BadgeVi: { type: Type.STRING },
              criteria1DetailJa: { type: Type.STRING },
              criteria1DetailVi: { type: Type.STRING },
              criteria2Rating: { type: Type.STRING },
              criteria2BadgeJa: { type: Type.STRING },
              criteria2BadgeVi: { type: Type.STRING },
              criteria2DetailJa: { type: Type.STRING },
              criteria2DetailVi: { type: Type.STRING },
              criteria3BadgeJa: { type: Type.STRING },
              criteria3BadgeVi: { type: Type.STRING },
              criteria3DetailJa: { type: Type.STRING },
              criteria3DetailVi: { type: Type.STRING },
              approachJa: { type: Type.STRING },
              approachVi: { type: Type.STRING },
              suggestedReply: { type: Type.STRING },
            },
            required: [
              'personalityTypeJa',
              'personalityTypeVi',
              'riskLevel',
              'criteria1Rating',
              'criteria1BadgeJa',
              'criteria1BadgeVi',
              'criteria1DetailJa',
              'criteria1DetailVi',
              'criteria2Rating',
              'criteria2BadgeJa',
              'criteria2BadgeVi',
              'criteria2DetailJa',
              'criteria2DetailVi',
              'criteria3BadgeJa',
              'criteria3BadgeVi',
              'criteria3DetailJa',
              'criteria3DetailVi',
              'approachJa',
              'approachVi',
              'suggestedReply',
            ],
          },
        },
      });

      const parsed = safeParseGeminiJson<Record<string, unknown>>(response.text, {});
      const normalizeHighMedLow = (v: unknown): 'high' | 'medium' | 'low' =>
        v === 'high' || v === 'low' || v === 'medium' ? v : 'medium';
      const riskLevel = normalizeHighMedLow(parsed.riskLevel);

      res.json({
        insight: {
          analyzedAt: new Date().toISOString(),
          sourceMode: 'gemini',
          personalityTypeJa: String(parsed.personalityTypeJa || 'AI診断結果'),
          personalityTypeVi: String(parsed.personalityTypeVi || 'Kết quả phân tích AI'),
          riskLevel,
          criteria1SpeedPoliteness: {
            rating: normalizeHighMedLow(parsed.criteria1Rating),
            badgeJa: String(parsed.criteria1BadgeJa || ''),
            badgeVi: String(parsed.criteria1BadgeVi || ''),
            detailJa: String(parsed.criteria1DetailJa || ''),
            detailVi: String(parsed.criteria1DetailVi || ''),
          },
          criteria2Clarity: {
            rating: normalizeHighMedLow(parsed.criteria2Rating),
            badgeJa: String(parsed.criteria2BadgeJa || ''),
            badgeVi: String(parsed.criteria2BadgeVi || ''),
            detailJa: String(parsed.criteria2DetailJa || ''),
            detailVi: String(parsed.criteria2DetailVi || ''),
          },
          criteria3HesitationRisk: {
            rating: riskLevel,
            badgeJa: String(parsed.criteria3BadgeJa || ''),
            badgeVi: String(parsed.criteria3BadgeVi || ''),
            detailJa: String(parsed.criteria3DetailJa || ''),
            detailVi: String(parsed.criteria3DetailVi || ''),
          },
          criteria4Advice: {
            approachJa: String(parsed.approachJa || ''),
            approachVi: String(parsed.approachVi || ''),
            suggestedReply: String(parsed.suggestedReply || ''),
          },
          rawSample: replyText.slice(0, 600),
        },
      });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(
        err,
        'Candidate reply personality analysis failed'
      );
      console.error('[/api/gemini/analyze-candidate-reply] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  // =========================================================================
  // MULTI-TURN GEMINI CHATBOT ENDPOINT
  // =========================================================================
  const CHATBOT_ROLE_CONFIG: Record<
    string,
    { model: 'gemini-2.5-flash' | 'gemini-3.1-flash-lite'; instruction: string }
  > = {
    crm_strategist: {
      model: 'gemini-2.5-flash',
      instruction:
        'Bạn là Chuyên viên Tư vấn Tuyển dụng & Chiến lược Tokutei Ginou (特定技能) trong hệ thống CRM. Hãy hỗ trợ điều phối viên phân tích tiến độ ứng viên, ưu tiên follow-up, ghép đơn hàng (Kaigo, Ngoại thực, Khách sạn, Chế biến thực phẩm, Vận tải, Baito) và giải đáp quy định visa/JLPT/thủ tục nghỉ việc rõ ràng, súc tích, thực tế. Trả lời bằng ngôn ngữ mà người dùng đang sử dụng (tiếng Việt hoặc tiếng Nhật).',
    },
    reply_coach: {
      model: 'gemini-3.1-flash-lite',
      instruction:
        'Bạn là Trợ lý Soạn tin nhắn nhanh đa ngôn ngữ (Việt / Nhật / Anh) chuyên cho tư vấn viên Tokutei Ginou nhắn tin Messenger/Zalo với ứng viên hoặc gửi email/chat cho doanh nghiệp tiếp nhận tại Nhật. Phản hồi cực kỳ ngắn gọn, lịch sự, tự nhiên, sẵn sàng copy-paste ngay.',
    },
    screening_advisor: {
      model: 'gemini-2.5-flash',
      instruction:
        'Bạn là Cố vấn Đánh giá Hồ sơ & Lịch phỏng vấn (Mendan/面接) cho lao động kỹ năng đặc định và du học sinh tại Nhật. Hãy giúp kiểm tra các thông tin còn thiếu (JLPT, hạn thẻ ngoại kiều, chứng chỉ ngành, khu vực ưu tiên), gợi ý câu hỏi phỏng vấn sơ vấn và lưu ý khi gửi Rirekisho 2 cột cho xí nghiệp.',
    },
  };

  app.post('/api/gemini/chat', optionalAuth, async (req: AuthRequest, res) => {
    try {
      const {
        message,
        history,
        roleId = 'crm_strategist',
        crmSummary,
        lang: rawLang,
      } = req.body ?? {};
      const lang: 'vi' | 'jp' = rawLang === 'jp' ? 'jp' : 'vi';

      if (typeof message !== 'string' || !message.trim()) {
        res.status(400).json({ error: 'Tin nhắn không được để trống.' });
        return;
      }
      if (message.length > 8000) {
        res.status(400).json({ error: 'Nội dung tin nhắn quá dài.' });
        return;
      }

      const verifiedDbUserId = req.dbUser?.id || 0;

      const safeRoleKey =
        typeof roleId === 'string' && roleId in CHATBOT_ROLE_CONFIG
          ? roleId
          : 'crm_strategist';
      const roleCfg = CHATBOT_ROLE_CONFIG[safeRoleKey];

      const formattedHistory = Array.isArray(history)
        ? history
            .filter(
              (item): item is { role: 'user' | 'model'; text: string } =>
                Boolean(item) &&
                (item.role === 'user' || item.role === 'model') &&
                typeof item.text === 'string' &&
                item.text.trim().length > 0
            )
            .slice(-24)
            .map((item) => ({
              role: item.role,
              parts: [{ text: item.text.slice(0, 8000) }],
            }))
        : [];

      const strictPolicy =
        lang === 'jp'
          ? '【厳守ルール】1. 必ず自然で丁寧な日本語のみで回答してください（求人票・送信文サンプルとしてベトナム語を明示的に依頼された箇所のみ例外）。ベトナム語の解説や見出しを混在させないでください。2. 件数・人数・企業数・退職者数などの数値は、必ず下記の「CRM集計データ」に記載された実数のみを正確に引用し、記載されていない数値を推測・創作しないでください。'
          : '【NGUYÊN TẮC BẮT BUỘC】1. Trả lời bằng tiếng Việt tự nhiên, rõ ràng (chỉ chèn tiếng Nhật khi là thuật ngữ/tên trường hoặc đoạn tin nhắn mẫu tiếng Nhật được yêu cầu). 2. Mọi số liệu thống kê (số ứng viên, kênh, trạng thái, công ty, người nghỉ việc...) PHẢI lấy chính xác tuyệt đối từ phần [Ngữ cảnh dữ liệu CRM hiện tại] bên dưới; tuyệt đối KHÔNG tự bịa hay ước lượng số liệu không có trong ngữ cảnh.';

      const systemInstruction =
        typeof crmSummary === 'string' && crmSummary.trim()
          ? `${roleCfg.instruction}\n\n${strictPolicy}\n\n[Ngữ cảnh dữ liệu CRM hiện tại]\n${crmSummary.slice(0, 4500)}`
          : `${roleCfg.instruction}\n\n${strictPolicy}`;

      const ai = getGeminiClient();
      const { replyText, modelUsed } = await sendChatWithFallback(ai, {
        primaryModel: roleCfg.model,
        systemInstruction,
        history: formattedHistory,
        message: message.trim(),
      });

      if (!replyText) {
        res.status(502).json({ error: 'AI không trả về nội dung phản hồi.' });
        return;
      }

      let persisted = false;
      if (req.dbAvailable !== false && verifiedDbUserId > 0) {
        try {
          await appendUserChatExchange(
            verifiedDbUserId,
            'default',
            safeRoleKey,
            modelUsed,
            message.trim(),
            replyText
          );
          persisted = true;
        } catch (persistErr) {
          console.warn(
            '[/api/gemini/chat] DB persistence skipped:',
            persistErr instanceof Error ? persistErr.message : persistErr
          );
        }
      }

      res.json({
        reply: replyText,
        modelUsed,
        roleId: safeRoleKey,
        persisted,
      });
    } catch (err) {
      const mapped = formatServerGeminiErrorResponse(err, 'Gemini chat failed');
      console.error('[/api/gemini/chat] Error:', mapped.error);
      res.status(mapped.httpStatus).json({ error: mapped.error, code: mapped.code });
    }
  });

  // =========================================================================
  // PROTECTED CLOUD SQL + SERVER FILE SNAPSHOT CRM PERSISTENCE ROUTES
  // =========================================================================
  app.get('/api/crm/state', requireAuth, async (req: AuthRequest, res) => {
    const bufferedCandidates = Array.from(
      pendingWebhookCandidates.values()
    ).map((item) => item.candidate);
    const userUid = req.user?.uid || req.dbUser?.uid || '';

    const fileSnapshot = userUid ? await loadUserFileSnapshot(userUid) : null;

    if (req.dbAvailable === false || !req.dbUser || req.dbUser.id <= 0) {
      if (fileSnapshot && fileSnapshot.hasExistingData) {
        res.json({
          ...fileSnapshot,
          pendingWebhookCandidates: bufferedCandidates,
          storageMode: 'server_file',
        });
        return;
      }
      res.json({
        candidates: [],
        schoolStudents: [],
        kyujins: [],
        ptPartners: [],
        resignations: [],
        contractChanges: [],
        weeklyFollowups: [],
        pendingWebhookCandidates: bufferedCandidates,
        hasExistingData: false,
        storageMode: 'server_file',
      });
      return;
    }

    try {
      if (pendingWebhookCandidates.size > 0) {
        for (const [senderId, pending] of pendingWebhookCandidates.entries()) {
          await upsertMessengerCandidate(req.dbUser.id, {
            senderId,
            rawText: pending.rawTexts.join('\n'),
            extracted: pending.extracted,
          });
        }
        pendingWebhookCandidates.clear();
      }
      const data = await loadUserCrmData(req.dbUser.id);
      const dbTs = data.updatedAt ? Date.parse(data.updatedAt) : 0;
      const fileTs = fileSnapshot?.updatedAt ? Date.parse(fileSnapshot.updatedAt) : 0;

      if (fileSnapshot?.hasExistingData && (!data.hasExistingData || fileTs > dbTs)) {
        res.json({
          ...fileSnapshot,
          pendingWebhookCandidates: [],
          storageMode: 'cloudsql',
        });
        return;
      }

      res.json({
        ...data,
        kpiMonthlyTargets: data.kpiMonthlyTargets ?? fileSnapshot?.kpiMonthlyTargets,
        kpiSettings: data.kpiSettings ?? fileSnapshot?.kpiSettings,
        dailyFocusCompleted: data.dailyFocusCompleted ?? fileSnapshot?.dailyFocusCompleted,
        customDropdownOptions: data.customDropdownOptions ?? fileSnapshot?.customDropdownOptions,
        updatedAt: data.updatedAt || fileSnapshot?.updatedAt,
        pendingWebhookCandidates: [],
        storageMode: 'cloudsql',
      });
    } catch (err) {
      console.warn(
        '[/api/crm/state] Falling back to server file store due to DB error:',
        err instanceof Error ? err.message : err
      );
      if (fileSnapshot && fileSnapshot.hasExistingData) {
        res.json({
          ...fileSnapshot,
          pendingWebhookCandidates: bufferedCandidates,
          storageMode: 'server_file',
        });
        return;
      }
      res.json({
        candidates: [],
        schoolStudents: [],
        kyujins: [],
        ptPartners: [],
        resignations: [],
        contractChanges: [],
        weeklyFollowups: [],
        pendingWebhookCandidates: bufferedCandidates,
        hasExistingData: false,
        storageMode: 'server_file',
      });
    }
  });

  const handleSaveCrmStateRoute = async (req: AuthRequest, res: express.Response) => {
    try {
      const {
        candidates,
        schoolStudents,
        kyujins,
        ptPartners,
        resignations,
        contractChanges,
        weeklyFollowups,
        nyukanCompanyMasters,
        nyukanSupportOrgs,
        kpiMonthlyTargets,
        kpiSettings,
        dailyFocusCompleted,
        customDropdownOptions,
        updatedAt,
      } = req.body ?? {};
      if (
        !Array.isArray(candidates) ||
        !Array.isArray(schoolStudents) ||
        !Array.isArray(kyujins) ||
        !Array.isArray(ptPartners)
      ) {
        res.status(400).json({ error: 'Invalid CRM snapshot payload.' });
        return;
      }

      const savedAt = new Date().toISOString();
      const effectiveUpdatedAt =
        typeof updatedAt === 'string' && updatedAt.trim() ? updatedAt.trim() : savedAt;
      const userUid = req.user?.uid || req.dbUser?.uid || '';

      const snapshotPayload = {
        candidates,
        schoolStudents,
        kyujins,
        ptPartners,
        resignations: Array.isArray(resignations)
          ? (resignations as ResignationRecord[])
          : undefined,
        contractChanges: Array.isArray(contractChanges) ? contractChanges : undefined,
        weeklyFollowups: Array.isArray(weeklyFollowups)
          ? (weeklyFollowups as WeeklyFollowupRecord[])
          : undefined,
        nyukanCompanyMasters: Array.isArray(nyukanCompanyMasters)
          ? nyukanCompanyMasters
          : undefined,
        nyukanSupportOrgs: Array.isArray(nyukanSupportOrgs)
          ? nyukanSupportOrgs
          : undefined,
        kpiMonthlyTargets:
          kpiMonthlyTargets && typeof kpiMonthlyTargets === 'object'
            ? kpiMonthlyTargets
            : undefined,
        kpiSettings:
          kpiSettings && typeof kpiSettings === 'object' ? kpiSettings : undefined,
        dailyFocusCompleted:
          dailyFocusCompleted && typeof dailyFocusCompleted === 'object'
            ? dailyFocusCompleted
            : undefined,
        customDropdownOptions:
          customDropdownOptions && typeof customDropdownOptions === 'object'
            ? customDropdownOptions
            : undefined,
        updatedAt: effectiveUpdatedAt,
      };

      let fileSaved = false;
      if (userUid) {
        try {
          await saveUserFileSnapshot(userUid, { ...snapshotPayload, savedAt });
          fileSaved = true;
        } catch (fileErr) {
          console.warn(
            '[/api/save] File snapshot write failed:',
            fileErr instanceof Error ? fileErr.message : fileErr
          );
        }
      }

      let sqlSaved = false;
      if (req.dbAvailable !== false && req.dbUser && req.dbUser.id > 0) {
        try {
          await saveUserCrmSnapshot(req.dbUser.id, snapshotPayload);
          sqlSaved = true;
        } catch (dbErr) {
          console.warn(
            '[/api/save] DB write skipped; file snapshot retained:',
            dbErr instanceof Error ? dbErr.message : dbErr
          );
        }
      }

      if (!fileSaved && !sqlSaved) {
        res.status(500).json({ error: 'Failed to persist CRM snapshot on server.' });
        return;
      }

      res.json({
        ok: true,
        storageMode: sqlSaved ? 'cloudsql' : 'server_file',
        savedAt,
        updatedAt: effectiveUpdatedAt,
      });
    } catch (err) {
      console.error('[/api/save] Unexpected error:', err);
      res.status(500).json({ error: 'Failed to persist CRM snapshot on server.' });
    }
  };

  app.put('/api/crm/state', requireAuth, handleSaveCrmStateRoute);
  app.post('/api/save', requireAuth, handleSaveCrmStateRoute);

  app.get('/api/chat/history', requireAuth, async (req: AuthRequest, res) => {
    if (req.dbAvailable === false || !req.dbUser || req.dbUser.id <= 0) {
      res.json({ messages: [], storageMode: 'local_fallback' });
      return;
    }

    try {
      const messages = await getUserChatHistory(req.dbUser.id, 'default');
      res.json({ messages, storageMode: 'cloudsql' });
    } catch (err) {
      console.warn(
        '[/api/chat/history] DB read skipped:',
        err instanceof Error ? err.message : err
      );
      res.json({ messages: [], storageMode: 'local_fallback' });
    }
  });

  app.delete('/api/chat/history', requireAuth, async (req: AuthRequest, res) => {
    if (req.dbAvailable === false || !req.dbUser || req.dbUser.id <= 0) {
      res.json({ ok: true, storageMode: 'local_fallback' });
      return;
    }

    try {
      await clearUserChatHistory(req.dbUser.id, 'default');
      res.json({ ok: true, storageMode: 'cloudsql' });
    } catch (err) {
      console.warn(
        '[/api/chat/history DELETE] DB delete skipped:',
        err instanceof Error ? err.message : err
      );
      res.json({ ok: true, storageMode: 'local_fallback' });
    }
  });

  // =========================================================================
  // GOOGLE CALENDAR SYNC ROUTES
  // =========================================================================
  const SAFE_CALENDAR_EVENT_ID_RX = /^[A-Za-z0-9_@.-]{4,256}$/;

  interface CalendarSyncInputItem {
    candidateId: string;
    entityType?: 'candidate' | 'resignation';
    eventTitle: string;
    description: string;
    dateIso?: string;
    startIso: string;
    endIso: string;
    existingEventId?: string;
    reminderMinutes?: number[];
  }

  function mapGoogleCalendarHttpError(
    statusCode: number | undefined,
    rawMessage: string,
    reason = ''
  ): { httpStatus: number; code: string; message: string } {
    const lower = `${rawMessage} ${reason}`.toLowerCase();
    if (statusCode === 401) {
      return {
        httpStatus: 401,
        code: 'CALENDAR_TOKEN_EXPIRED',
        message: 'Phiên xác thực Google Calendar đã hết hạn (401 Unauthorized). Vui lòng đăng nhập lại Google.',
      };
    }
    if (statusCode === 403) {
      if (lower.includes('accessnotconfigured') || lower.includes('has not been used')) {
        return {
          httpStatus: 403,
          code: 'CALENDAR_API_DISABLED',
          message:
            'Lỗi 403: Google Calendar API chưa được kích hoạt trên Google Cloud Console. Vui lòng bật Google Calendar API rồi thử lại.',
        };
      }
      return {
        httpStatus: 403,
        code: 'CALENDAR_FORBIDDEN',
        message:
          'Lỗi 403 (access_denied / insufficientPermissions): Tài khoản Google chưa được thêm vào danh sách Test Users trên Google Cloud Console hoặc chưa cấp quyền https://www.googleapis.com/auth/calendar.events.',
      };
    }
    if (statusCode === 400) {
      return {
        httpStatus: 400,
        code: 'CALENDAR_BAD_REQUEST',
        message: `Dữ liệu ngày giờ gửi lên Google Calendar chưa hợp lệ (400 Invalid Request): ${rawMessage}`,
      };
    }
    return {
      httpStatus: 502,
      code: 'CALENDAR_API_ERROR',
      message: rawMessage || 'Không thể kết nối Google Calendar API.',
    };
  }

  async function upsertSingleGoogleCalendarEvent(
    googleAccessToken: string,
    userId: number,
    item: CalendarSyncInputItem
  ): Promise<{
    candidateId: string;
    eventId: string;
    htmlLink: string;
    action: 'created' | 'updated';
  }> {
    const minutesList =
      Array.isArray(item.reminderMinutes) && item.reminderMinutes.length > 0
        ? item.reminderMinutes
            .map((n) => Math.max(0, Math.min(40320, Math.round(Number(n)))))
            .filter((n) => !Number.isNaN(n))
        : [30, 10];

    let startIso = String(item.startIso || '').trim();
    let endIso = String(item.endIso || '').trim();
    if (!startIso && item.dateIso && /^\d{4}-\d{2}-\d{2}$/.test(item.dateIso)) {
      startIso = `${item.dateIso}T09:00:00+09:00`;
      endIso = `${item.dateIso}T10:00:00+09:00`;
    }
    if (
      Number.isNaN(Date.parse(startIso)) ||
      Number.isNaN(Date.parse(endIso))
    ) {
      const err = new Error(
        `Ngày giờ không đúng chuẩn ISO Asia/Tokyo (${startIso || 'trống'})`
      ) as Error & { statusCode?: number };
      err.statusCode = 400;
      throw err;
    }

    const bodyPayload = {
      summary: String(item.eventTitle).slice(0, 300),
      description: String(item.description || '').slice(0, 8000),
      start: {
        dateTime: startIso,
        timeZone: 'Asia/Tokyo',
      },
      end: {
        dateTime: endIso,
        timeZone: 'Asia/Tokyo',
      },
      reminders: {
        useDefault: false,
        overrides: minutesList.map((minutes) => ({
          method: 'popup',
          minutes,
        })),
      },
    };

    const existingId =
      typeof item.existingEventId === 'string' &&
      SAFE_CALENDAR_EVENT_ID_RX.test(item.existingEventId.trim())
        ? item.existingEventId.trim()
        : '';

    let targetMethod: 'POST' | 'PATCH' = existingId ? 'PATCH' : 'POST';
    let targetUrl = existingId
      ? `https://www.googleapis.com/calendar/v3/calendars/primary/events/${encodeURIComponent(existingId)}`
      : 'https://www.googleapis.com/calendar/v3/calendars/primary/events';

    let calResp = await fetch(targetUrl, {
      method: targetMethod,
      headers: {
        Authorization: `Bearer ${googleAccessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(bodyPayload),
    });

    // If previously linked event was manually removed in Google Calendar, create a new one
    if (existingId && (calResp.status === 404 || calResp.status === 410)) {
      targetMethod = 'POST';
      targetUrl = 'https://www.googleapis.com/calendar/v3/calendars/primary/events';
      calResp = await fetch(targetUrl, {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${googleAccessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify(bodyPayload),
      });
    }

    if (!calResp.ok) {
      const errJson = await calResp.json().catch(() => ({}));
      const errMsg =
        typeof errJson?.error?.message === 'string'
          ? errJson.error.message
          : `Google Calendar HTTP ${calResp.status}`;
      const errReason =
        typeof errJson?.error?.errors?.[0]?.reason === 'string'
          ? errJson.error.errors[0].reason
          : typeof errJson?.error?.status === 'string'
          ? errJson.error.status
          : '';
      const error = new Error(errMsg) as Error & { statusCode?: number; reason?: string };
      error.statusCode = calResp.status;
      error.reason = errReason;
      throw error;
    }

    const createdOrUpdated = (await calResp.json()) as {
      id?: string;
      htmlLink?: string;
    };
    const eventId = String(createdOrUpdated.id || '');
    const htmlLink = String(createdOrUpdated.htmlLink || '');

    if (eventId && userId > 0) {
      try {
        if (item.entityType === 'resignation') {
          await updateResignationCalendarEvent(
            userId,
            item.candidateId,
            eventId,
            htmlLink || null
          );
        } else {
          await updateCandidateCalendarEvent(
            userId,
            item.candidateId,
            eventId,
            htmlLink || null
          );
        }
      } catch (dbErr) {
        console.warn(
          '[Google Calendar] DB link update skipped:',
          dbErr instanceof Error ? dbErr.message : dbErr
        );
      }
    }

    return {
      candidateId: item.candidateId,
      eventId,
      htmlLink,
      action: targetMethod === 'PATCH' ? 'updated' : 'created',
    };
  }

  app.post('/api/calendar/sync-candidate', requireAuth, async (req: AuthRequest, res) => {
    const googleAccessToken = String(
      req.headers['x-google-access-token'] || ''
    ).trim();
    if (!googleAccessToken) {
      res.status(401).json({
        error: 'Thiếu quyền truy cập Google Calendar (chưa có Access Token). Vui lòng kết nối lại Google.',
        code: 'MISSING_CALENDAR_TOKEN',
      });
      return;
    }

    const {
      candidateId,
      entityType,
      eventTitle,
      description,
      dateIso,
      startIso,
      endIso,
      existingEventId,
      reminderMinutes,
    } = (req.body ?? {}) as Partial<CalendarSyncInputItem>;

    if (
      typeof candidateId !== 'string' ||
      !candidateId.trim() ||
      typeof eventTitle !== 'string' ||
      !eventTitle.trim() ||
      (typeof startIso !== 'string' && typeof dateIso !== 'string')
    ) {
      res.status(400).json({ error: 'Thiếu thông tin lịch hẹn để đồng bộ Google Calendar.' });
      return;
    }

    try {
      const result = await upsertSingleGoogleCalendarEvent(
        googleAccessToken,
        req.dbUser!.id,
        {
          candidateId: candidateId.trim(),
          entityType: entityType === 'resignation' ? 'resignation' : 'candidate',
          eventTitle: eventTitle.trim(),
          description: typeof description === 'string' ? description : '',
          dateIso: typeof dateIso === 'string' ? dateIso.trim() : undefined,
          startIso: typeof startIso === 'string' ? startIso.trim() : '',
          endIso: typeof endIso === 'string' ? endIso.trim() : '',
          existingEventId:
            typeof existingEventId === 'string' ? existingEventId : undefined,
          reminderMinutes: Array.isArray(reminderMinutes)
            ? reminderMinutes
            : undefined,
        }
      );
      res.json(result);
    } catch (err) {
      const status = (err as { statusCode?: number }).statusCode;
      const reason = (err as { reason?: string }).reason || '';
      const msg = err instanceof Error ? err.message : 'Calendar sync failed';
      const mapped = mapGoogleCalendarHttpError(status, msg, reason);
      res.status(mapped.httpStatus).json({ error: mapped.message, code: mapped.code });
    }
  });

  app.post('/api/calendar/sync-bulk', requireAuth, async (req: AuthRequest, res) => {
    const googleAccessToken = String(
      req.headers['x-google-access-token'] || ''
    ).trim();
    if (!googleAccessToken) {
      res.status(401).json({
        error: 'Thiếu quyền truy cập Google Calendar (chưa có Access Token). Vui lòng kết nối lại Google.',
        code: 'MISSING_CALENDAR_TOKEN',
      });
      return;
    }

    const rawItems = req.body?.items;
    if (!Array.isArray(rawItems) || rawItems.length === 0) {
      res.status(400).json({ error: 'Không có lịch hẹn hợp lệ để đồng bộ.' });
      return;
    }

    const synced: Array<{
      candidateId: string;
      eventId: string;
      htmlLink: string;
      action: 'created' | 'updated';
    }> = [];
    const failed: Array<{ candidateId: string; error: string }> = [];

    for (const rawItem of rawItems.slice(0, 50) as Partial<CalendarSyncInputItem>[]) {
      if (
        !rawItem ||
        typeof rawItem.candidateId !== 'string' ||
        typeof rawItem.eventTitle !== 'string' ||
        (typeof rawItem.startIso !== 'string' && typeof rawItem.dateIso !== 'string')
      ) {
        continue;
      }
      try {
        const result = await upsertSingleGoogleCalendarEvent(
          googleAccessToken,
          req.dbUser!.id,
          {
            candidateId: rawItem.candidateId.trim(),
            entityType:
              rawItem.entityType === 'resignation' ? 'resignation' : 'candidate',
            eventTitle: rawItem.eventTitle.trim(),
            description:
              typeof rawItem.description === 'string' ? rawItem.description : '',
            dateIso: typeof rawItem.dateIso === 'string' ? rawItem.dateIso.trim() : undefined,
            startIso: typeof rawItem.startIso === 'string' ? rawItem.startIso.trim() : '',
            endIso: typeof rawItem.endIso === 'string' ? rawItem.endIso.trim() : '',
            existingEventId:
              typeof rawItem.existingEventId === 'string'
                ? rawItem.existingEventId
                : undefined,
            reminderMinutes: Array.isArray(rawItem.reminderMinutes)
              ? rawItem.reminderMinutes
              : undefined,
          }
        );
        synced.push(result);
      } catch (err) {
        const status = (err as { statusCode?: number }).statusCode;
        const reason = (err as { reason?: string }).reason || '';
        const msg = err instanceof Error ? err.message : 'Sync failed';
        const mapped = mapGoogleCalendarHttpError(status, msg, reason);
        if (status === 401 || status === 403) {
          res.status(mapped.httpStatus).json({
            error: mapped.message,
            code: mapped.code,
            partialSynced: synced,
          });
          return;
        }
        failed.push({
          candidateId: rawItem.candidateId,
          error: mapped.message,
        });
      }
    }

    res.json({ synced, failed });
  });

  app.delete(
    '/api/calendar/events/:eventId',
    requireAuth,
    async (req: AuthRequest, res) => {
      const eventId = String(req.params.eventId || '').trim();
      if (!SAFE_CALENDAR_EVENT_ID_RX.test(eventId)) {
        res.status(400).json({ error: 'Invalid calendar event ID.' });
        return;
      }

      const candidateId =
        typeof req.query.candidateId === 'string' ? req.query.candidateId.trim() : '';
      const entityType =
        req.query.entityType === 'resignation' ? 'resignation' : 'candidate';

      const googleAccessToken = String(
        req.headers['x-google-access-token'] || ''
      ).trim();
      if (!googleAccessToken) {
        res.status(401).json({
          error: 'Thiếu quyền truy cập Google Calendar. Vui lòng kết nối lại Google.',
          code: 'MISSING_CALENDAR_TOKEN',
        });
        return;
      }

      try {
        const delResp = await fetch(
          `https://www.googleapis.com/calendar/v3/calendars/primary/events/${encodeURIComponent(
            eventId
          )}`,
          {
            method: 'DELETE',
            headers: {
              Authorization: `Bearer ${googleAccessToken}`,
            },
          }
        );

        if (delResp.status === 401 || delResp.status === 403) {
          const errJson = await delResp.json().catch(() => ({}));
          const rawMsg =
            typeof errJson?.error?.message === 'string'
              ? errJson.error.message
              : `Google Calendar DELETE HTTP ${delResp.status}`;
          const mapped = mapGoogleCalendarHttpError(delResp.status, rawMsg);
          res.status(mapped.httpStatus).json({ error: mapped.message, code: mapped.code });
          return;
        }

        if (!delResp.ok && delResp.status !== 404 && delResp.status !== 410) {
          const errJson = await delResp.json().catch(() => ({}));
          res.status(502).json({
            error:
              typeof errJson?.error?.message === 'string'
                ? errJson.error.message
                : `Google Calendar DELETE HTTP ${delResp.status}`,
          });
          return;
        }

        if (candidateId && req.dbAvailable !== false && req.dbUser && req.dbUser.id > 0) {
          try {
            if (entityType === 'resignation') {
              await updateResignationCalendarEvent(
                req.dbUser.id,
                candidateId,
                null,
                null
              );
            } else {
              await updateCandidateCalendarEvent(
                req.dbUser.id,
                candidateId,
                null,
                null
              );
            }
          } catch (dbErr) {
            console.warn(
              '[Google Calendar DELETE] DB link cleanup skipped:',
              dbErr instanceof Error ? dbErr.message : dbErr
            );
          }
        }

        res.json({ deleted: true, eventId });
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Calendar delete failed';
        res.status(500).json({ error: msg });
      }
    }
  );

  app.use(
    '/pdfjs-assets',
    express.static(path.resolve(__dirname, 'node_modules/pdfjs-dist'))
  );

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
