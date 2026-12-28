/**
 * Shared sanitizer for Eigyo share messages (営業共有メッセージ).
 * Removes AI formatting artifacts (``` fences, inline backticks, [cite...] tags,
 * markdown bold/headings) and deduplicates repeated career/qualification entries.
 */

const normalizeComparisonKey = (value: string): string =>
  String(value || '')
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s・、,。./／\\\-‐–—:：()（）【】\[\]「」『』]+/g, '')
    .trim();

export function stripAiFormattingNoise(raw = ''): string {
  const input = String(raw ?? '');
  if (!input) return '';

  return input
    .replace(/\r\n?/g, '\n')
    // Remove standalone fenced code block opener/closer lines (e.g. ```markdown, ```text, ```)
    .replace(/^[ \t]*`{3,}[a-zA-Z0-9_-]*[ \t]*$/gm, '')
    // Remove any inline triple/single backticks while preserving wrapped text
    .replace(/`{3,}/g, '')
    .replace(/`([^`\n]+)`/g, '$1')
    .replace(/`/g, '')
    // Remove Gemini/AI citation markers: [cite], [cite: 1, 2], [cite_start], [cite_end], [citation: ...], [source: ...], [ref: ...]
    .replace(/\[\s*(?:cite(?:_start|_end)?|citation|source|ref|出典|引用)(?:\s*[:：][^\]]*)?\s*\]/gi, '')
    .replace(/【\s*(?:出典|引用|参照)(?:\s*[:：][^】]*)?\s*】/g, '')
    // Remove double-bracket numeric refs like [[1]] and standalone numeric refs like [1][2] right after text/punctuation
    .replace(/\[\[\s*\d+(?:\s*[,、\-–]\s*\d+)*\s*\]\]/g, '')
    .replace(/(?<=[。、.,!?！？）)ぁ-んァ-ヶ一-龥A-Za-z0-9])(?:\[\d{1,3}(?:\s*[,、\-–]\s*\d{1,3})*\])+/g, '')
    // Strip markdown heading hashes at start of line
    .replace(/^[ \t]*#{1,6}[ \t]+/gm, '')
    // Strip markdown bold/italic wrappers while keeping content
    .replace(/\*\*([^*\n]+)\*\*/g, '$1')
    .replace(/__([^_\n]+)__/g, '$1')
    .replace(/\*{2,}/g, '')
    // Remove stray zero-width chars
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    // Collapse horizontal whitespace artifacts caused by removed tags
    .replace(/[ \t]{2,}/g, ' ')
    .replace(/[ \t]+([。、，．.,!?！？])/g, '$1')
    .replace(/[ \t]+$/gm, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function dedupeCareerTokens(raw = '', separator = '・'): string {
  const cleaned = stripAiFormattingNoise(raw);
  if (!cleaned) return '';

  const parts = cleaned
    .split(/[\n・／\/、,;|｜；]+/)
    .map((part) => part.trim())
    .filter(Boolean);

  if (parts.length <= 1) return parts[0] || '';

  // Pass 1: exact normalized duplicate removal (preserving order)
  const uniqueItems: Array<{ text: string; key: string }> = [];
  const seenKeys = new Set<string>();
  for (const part of parts) {
    const key = normalizeComparisonKey(part);
    if (!key || seenKeys.has(key)) continue;
    seenKeys.add(key);
    uniqueItems.push({ text: part, key });
  }

  // Pass 2: drop a shorter item when a longer kept item already subsumes it
  const kept = uniqueItems.filter((item, idx) => {
    const isAsciiOnly = /^[a-z0-9]+$/.test(item.key);
    const minLen = isAsciiOnly ? 6 : 4;
    if (item.key.length < minLen) return true;

    return !uniqueItems.some((other, otherIdx) => {
      if (otherIdx === idx) return false;
      if (other.key.length <= item.key.length) return false;
      return other.key.includes(item.key);
    });
  });

  return kept.map((item) => item.text).join(separator);
}

const CAREER_LABELED_LINE_RX =
  /^((?:[・\-]\s*)?(?:取得資格|アピールポイント|アピール|強み\/経験|強み|職歴|業務経歴|経歴|日本経験|経験|資格|試験合格|Điểm mạnh\/KN|Điểm mạnh|Kinh nghiệm|Chứng chỉ)\s*[:：]\s*)(.+)$/;

export function sanitizeEigyoShareMessage(raw = ''): string {
  const stripped = stripAiFormattingNoise(raw);
  if (!stripped) return '';

  const rawLines = stripped.split('\n');
  const seenLines = new Set<string>();
  const outLines: string[] = [];

  for (const rawLine of rawLines) {
    const trimmed = rawLine.trim();
    if (!trimmed) {
      if (outLines.length > 0 && outLines[outLines.length - 1] !== '') {
        outLines.push('');
      }
      continue;
    }

    let processedLine = rawLine.replace(/[ \t]+$/g, '');
    const labelMatch = trimmed.match(CAREER_LABELED_LINE_RX);
    if (labelMatch) {
      const prefix = labelMatch[1];
      const body = labelMatch[2];
      if (body.includes('／') || body.includes(' / ')) {
        const sep = body.includes('／') ? ' ／ ' : ' / ';
        const seenSeg = new Set<string>();
        const cleanedSegs = body
          .split(/\s*(?:／|\/)\s*/)
          .map((seg) => {
            const subLabel = seg.match(/^([^:：]{1,12}[:：]\s*)(.+)$/);
            if (subLabel) {
              return `${subLabel[1]}${dedupeCareerTokens(subLabel[2], '・')}`;
            }
            return dedupeCareerTokens(seg, '・');
          })
          .filter((seg) => {
            const k = normalizeComparisonKey(seg);
            if (!k || seenSeg.has(k)) return false;
            seenSeg.add(k);
            return true;
          });
        processedLine = `${prefix}${cleanedSegs.join(sep)}`;
      } else {
        processedLine = `${prefix}${dedupeCareerTokens(body, '・')}`;
      }
    }

    const lineKey = normalizeComparisonKey(processedLine);
    // Avoid duplicating identical non-empty content lines inside a single message
    if (lineKey && seenLines.has(lineKey)) {
      continue;
    }
    if (lineKey) seenLines.add(lineKey);
    outLines.push(processedLine);
  }

  return outLines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}
