import type { CandidateReplyInsight } from '../types/crm';

export type ObservedReplySpeed = 'auto' | 'fast' | 'normal' | 'slow';

export function analyzeCandidateReplyByRules(params: {
  candidateName?: string;
  replyText: string;
  observedSpeed?: ObservedReplySpeed;
}): CandidateReplyInsight {
  const raw = String(params.replyText || '').trim();
  const lower = raw.toLowerCase();
  const observedSpeed = params.observedSpeed || 'auto';
  const callName = params.candidateName ? params.candidateName.trim() : 'bạn';

  // 1. Speed & Politeness markers
  const politeMarkers = (
    lower.match(
      /\b(dạ|vâng|ạ|cảm ơn|cam on|em chào|chào anh|chào chị|mong anh|mong chị|giúp em|làm phiền|xin lỗi)\b|よろしく|ありがとう|お疲れ様|すみません|申し訳|お願い/g
    ) || []
  ).length;
  const proactiveQuestions = (
    lower.match(
      /lương|thực nhận|tăng ca|ca làm|ký túc|nhà ở|thưởng|chế độ|bảo hiểm|phỏng vấn|khi nào|bao nhiêu|ở đâu|給料|手取り|残業|シフト|寮|ボーナス|面接|いつ|どこ|\?/g
    ) || []
  ).length;
  const casualAbrupt =
    raw.length > 0 &&
    raw.length < 18 &&
    politeMarkers === 0 &&
    /^(ok|uk|ừ|uh|k|ko|đc|rồi|có|không|はい|うん|okです)$/i.test(raw);

  let speedPoliteScore = 0;
  if (observedSpeed === 'fast') speedPoliteScore += 2;
  else if (observedSpeed === 'normal') speedPoliteScore += 1;
  else if (observedSpeed === 'slow') speedPoliteScore -= 2;

  if (politeMarkers >= 2) speedPoliteScore += 2;
  else if (politeMarkers === 1) speedPoliteScore += 1;
  if (proactiveQuestions >= 2) speedPoliteScore += 2;
  else if (proactiveQuestions === 1) speedPoliteScore += 1;
  if (casualAbrupt) speedPoliteScore -= 2;

  const criteria1Rating: 'high' | 'medium' | 'low' =
    speedPoliteScore >= 3 ? 'high' : speedPoliteScore >= 1 ? 'medium' : 'low';

  // 2. Clarity of goal & desired conditions
  const hasArea =
    /tokyo|osaka|kanagawa|saitama|chiba|aichi|nagoya|fukuoka|hokkaido|kyoto|hyogo|shizuoka|gunma|tochigi|ibaraki|okinawa|kanto|kansai|東京|大阪|神奈川|埼玉|千葉|愛知|福岡|京都|兵庫|静岡|沖縄|群馬|栃木|関東|関西|gần ga|khu vực/i.test(
      raw
    );
  const hasIndustry =
    /kaigo|điều dưỡng|nhà hàng|ngoại thực|quán ăn|thực phẩm|bento|cơm hộp|khách sạn|vận tải|lái xe|xây dựng|cơ khí|nông nghiệp|vệ sinh|baito|介護|外食|飲食|宿泊|運送|建設|整備|農業|ビルクリーニング|工場/i.test(
      raw
    );
  const hasTimingOrSalary =
    /tháng\s*\d+|tuần\s*(?:này|tới|sau)|ngày\s*\d+|ngay lập tức|sớm nhất|sau tết|ra trường|tốt nghiệp|\d+\s*(?:man|vạn|yên|円)|即日|\d+月|\d+日|万円/i.test(
      raw
    );
  const hasVisaOrJlpt =
    /n[1-5]|jft|tokutei|kỹ năng đặc định|thực tập sinh|du học|gia đình|特定技能|実習|留学|N[1-5]/i.test(
      raw
    );

  const clarityHits = [hasArea, hasIndustry, hasTimingOrSalary, hasVisaOrJlpt].filter(
    Boolean
  ).length;
  const criteria2Rating: 'high' | 'medium' | 'low' =
    clarityHits >= 2 ? 'high' : clarityHits === 1 ? 'medium' : 'low';

  // 3. Hesitation / Ghosting / No-show risk
  const hesitationHits = (
    lower.match(
      /để em xem|xem lại|chưa chắc|chưa biết|suy nghĩ|hỏi gia đình|hỏi bạn|chỗ khác|bên khác|nhiều bên|đang cân nhắc|bận lắm|khi nào rảnh|chưa quyết định|từ từ|đợi thêm|考えます|検討|わからない|迷って|他社|別の|忙しい|未定|そのうち/g
    ) || []
  ).length;
  const avoidanceHits = (
    lower.match(
      /để sau|khó sắp xếp|chưa có lịch|không chắc|hủy|bỏ|thôi|キャンセル|また連絡|厳しい/g
    ) || []
  ).length;
  const enthusiasticConfirmation = (
    lower.match(
      /em đồng ý|ok ạ|chốt|được ạ|rảnh vào|có thể phỏng vấn|gửi giúp em|đăng ký|em muốn ứng tuyển|応募したい|面接お願い|大丈夫です|希望します/g
    ) || []
  ).length;

  let riskScore = hesitationHits * 2 + avoidanceHits * 2;
  if (observedSpeed === 'slow') riskScore += 2;
  if (casualAbrupt) riskScore += 2;
  if (raw.length > 0 && raw.length < 25 && clarityHits === 0) riskScore += 1;
  riskScore -= Math.min(2, enthusiasticConfirmation);

  const riskLevel: 'low' | 'medium' | 'high' =
    riskScore >= 3 ? 'high' : riskScore >= 1 ? 'medium' : 'low';

  // 4. Personality classification & actionable advice
  let personalityTypeJa = 'バランス・一般型（標準フォロー）';
  let personalityTypeVi = 'Nhóm cân bằng · Cần khai thác thêm điều kiện';
  let approachJa =
    '希望条件（エリア・手取り・入社時期）を2〜3問に絞って確認し、候補求人を2社提示して反応を見るとスムーズです。';
  let approachVi =
    'Nên hỏi gọn 2–3 ý còn thiếu (khu vực, lương thực nhận, thời gian đi làm) rồi gửi 2 đơn hàng phù hợp để chốt lịch phỏng vấn.';
  let suggestedReply = `Chào ${callName}, cảm ơn bạn đã phản hồi nhé! Để bên mình lọc nhanh 2 công việc Tokutei sát nhất với nguyện vọng, bạn nhắn giúp mình: ① Khu vực ưu tiên ② Mức lương thực nhận mong muốn ③ Thời gian có thể phỏng vấn trong tuần này nhé!`;

  if (riskLevel === 'high') {
    personalityTypeJa = '迷い・ドタキャン警戒型（推薦前フォロー必須）';
    personalityTypeVi = 'Nhóm hay do dự / Nguy cơ hủy kèo cao (Cần gọi điện chốt tâm lý)';
    approachJa =
      'メッセージだけで推薦すると面接ドタキャン・内定辞退になりやすい傾向です。必ず電話（5分程度）で本音（他社選考状況・懸念点）を聞き出してから企業推薦してください。';
    approachVi =
      'Ứng viên đang trả lời ngắn/do dự hoặc tham khảo nhiều nơi. Tuyệt đối không tiến cử vội chỉ qua tin nhắn — nên gọi điện trực tiếp 5 phút hỏi rõ băn khoăn (lương, nhà, chỗ khác) và chốt cam kết trước khi gửi CV cho xí nghiệp.';
    suggestedReply = `Chào ${callName}, thấy bạn đang cân nhắc khá kỹ nên mình muốn gọi nhanh khoảng 5 phút để nghe rõ mong muốn của bạn (về lương, chỗ ở hoặc lịch phỏng vấn) và tư vấn công việc phù hợp nhất chứ không ép bạn chọn vội đâu ạ. Tối nay tầm 19h–20h bạn nghe máy được không?`;
  } else if (criteria1Rating === 'high' && criteria2Rating === 'high') {
    personalityTypeJa = '積極・目的明確型（内定辞退リスク低）';
    personalityTypeVi = 'Nhóm chủ động · Mục tiêu rõ ràng (Độ tin cậy cao)';
    approachJa =
      '礼儀正しく条件も明確な優良候補者です。スピード感が大切なため、24時間以内に求人票（手取り試算・シフト・寮情報付）を送り、第1希望企業の面接日程を即確定させましょう。';
    approachVi =
      'Ứng viên lịch sự, hỏi thẳng vào điều kiện thực tế và nêu rõ mục tiêu. Đây là nhóm ít rủi ro hủy kèo nhất — hãy phản hồi nhanh trong ngày kèm 2–3 job có bảng lương thực nhận chi tiết và chốt ngay lịch phỏng vấn sơ vấn.';
    suggestedReply = `Cảm ơn ${callName} đã chia sẻ rất rõ ràng nhé! Với điều kiện bạn mong muốn, bên mình đang có 2 đơn hàng phù hợp khớp tiêu chí lương và khu vực của bạn. Mình gửi thông tin chi tiết ngay dưới đây, bạn xem qua nếu ưng thì mình chốt lịch phỏng vấn luôn tuần này nhé!`;
  } else if (criteria1Rating === 'high' || proactiveQuestions >= 1) {
    personalityTypeJa = '慎重・条件重視型（詳細データ提示が有効）';
    personalityTypeVi = 'Nhóm cẩn trọng · Quan tâm kỹ chế độ đãi ngộ';
    approachJa =
      '質問が多く真面目なタイプです。曖昧な回答は不安につながるため、基本給・控除後の手取り目安・残業平均・寮費を具体的に提示すると信頼獲得と推薦承諾につながります。';
    approachVi =
      'Ứng viên kỹ tính và hỏi rõ quyền lợi trước khi quyết định. Đừng trả lời chung chung — hãy gửi con số cụ thể (lương cơ bản, thực nhận sau trừ thuế/nhà, giờ làm ca) để tạo niềm tin và chốt hồ sơ chắc chắn.';
    suggestedReply = `Cảm ơn ${callName} đã hỏi rất kỹ nhé! Để bạn yên tâm cân nhắc, mình gửi bạn bảng chi tiết mức lương thực nhận dự kiến sau khi trừ thuế/bảo hiểm và chi phí ký túc xá tại đơn này. Bạn xem kỹ rồi có thắc mắc điểm nào nhắn lại mình giải thích từng mục nhé!`;
  }

  const missingClarityParts: string[] = [];
  if (!hasArea) missingClarityParts.push('khu vực');
  if (!hasIndustry) missingClarityParts.push('ngành');
  if (!hasTimingOrSalary) missingClarityParts.push('thời điểm/lương');

  const speedLabelJa =
    observedSpeed === 'fast'
      ? '返信が速く'
      : observedSpeed === 'slow'
      ? '返信が遅めで'
      : '';
  const speedLabelVi =
    observedSpeed === 'fast'
      ? 'Phản hồi nhanh, '
      : observedSpeed === 'slow'
      ? 'Phản hồi chậm, '
      : '';

  return {
    analyzedAt: new Date().toISOString(),
    sourceMode: 'rules',
    personalityTypeJa,
    personalityTypeVi,
    riskLevel,
    criteria1SpeedPoliteness: {
      rating: criteria1Rating,
      badgeJa:
        criteria1Rating === 'high'
          ? '礼儀・意欲高（内定辞退リスク低）'
          : criteria1Rating === 'medium'
          ? '標準的（条件確認あり）'
          : '素っ気ない・注意要（リスク警戒）',
      badgeVi:
        criteria1Rating === 'high'
          ? 'Lịch sự, chủ động · Rủi ro hủy kèo thấp (内定辞退リスク低)'
          : criteria1Rating === 'medium'
          ? 'Thái độ bình thường · Cần khai thác thêm'
          : 'Trả lời cộc/chậm · Cần chú ý chốt lại thiện chí',
      detailJa: `${speedLabelJa}敬語・挨拶キーワード ${politeMarkers}件、条件への具体的質問 ${proactiveQuestions}件を検出。`,
      detailVi: `${speedLabelVi}phát hiện ${politeMarkers} từ ngữ lịch sự và ${proactiveQuestions} câu hỏi chủ động về điều kiện làm việc/lương.`,
    },
    criteria2Clarity: {
      rating: criteria2Rating,
      badgeJa:
        criteria2Rating === 'high'
          ? '希望条件明確（即マッチング可能）'
          : criteria2Rating === 'medium'
          ? '一部明確（不足項目あり）'
          : '条件曖昧（ヒアリング必要）',
      badgeVi:
        criteria2Rating === 'high'
          ? 'Mục tiêu rõ ràng · Dễ khớp Job nhanh'
          : criteria2Rating === 'medium'
          ? 'Rõ một phần · Cần hỏi bổ sung'
          : 'Mục tiêu còn mơ hồ · Cần hỏi lại rõ ràng',
      detailJa:
        missingClarityParts.length === 0
          ? '希望エリア・希望職種・時期/給与の主要条件が揃っています。'
          : `エリア:${hasArea ? '〇' : '未'} / 職種:${hasIndustry ? '〇' : '未'} / 時期・給与:${hasTimingOrSalary ? '〇' : '未'}`,
      detailVi:
        missingClarityParts.length === 0
          ? 'Ứng viên nêu rõ đầy đủ khu vực, ngành nghề và thời gian/lương mong muốn.'
          : `Thông tin còn thiếu để khớp Job nhanh: ${missingClarityParts.join(', ')}.`,
    },
    criteria3HesitationRisk: {
      rating: riskLevel,
      badgeJa:
        riskLevel === 'low'
          ? '迷い少・安定（推薦スムーズ）'
          : riskLevel === 'medium'
          ? 'やや迷いあり（事前確認推奨）'
          : '迷い・ドタキャン傾向あり（推薦前フォロー必須）',
      badgeVi:
        riskLevel === 'low'
          ? 'Ít do dự · Độ ổn định cao'
          : riskLevel === 'medium'
          ? 'Hơi phân vân · Cần xác nhận kỹ trước khi gửi hồ sơ'
          : 'Có dấu hiệu do dự/hỏi nhiều nơi · Cần gọi điện chốt kỹ (推薦前フォロー必須)',
      detailJa:
        riskLevel === 'low'
          ? '日程先送りや曖昧表現は見られず、前向きなやり取りです。'
          : `迷い・先送り表現 ${hesitationHits + avoidanceHits}件を検出。面接日程の確定前に対面/電話での意思確認をおすすめします。`,
      detailVi:
        riskLevel === 'low'
          ? 'Không thấy dấu hiệu né tránh lịch hẹn hay so sánh nhiều bên.'
          : `Phát hiện ${hesitationHits + avoidanceHits} dấu hiệu phân vân/né tránh lịch hoặc câu trả lời quá ngắn. Nên gọi điện chốt tâm lý kỹ trước khi tiến cử.`,
    },
    criteria4Advice: {
      approachJa,
      approachVi,
      suggestedReply,
    },
    rawSample: raw.slice(0, 600),
  };
}
