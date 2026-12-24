import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import type {
  Candidate,
  KyujinCompany,
  KyujinSlot,
  ResignationRecord,
  WeeklyFollowupRecord,
} from '../types/crm';
import {
  buildGenderJlptCrossTab,
  normalizeGenderBucket,
  normalizeJlptBucket,
} from './genderInferenceHelpers';
import {
  buildFreeJinzaiBreakdownRows,
  summarizeFreeJinzaiBreakdownRows,
  type FreeJinzaiBreakdownRow,
} from './dailySpeedupHelpers';
import {
  canonicalizeReportIndustry,
  evaluateCandidateTrendsAndSupplyGap,
  evaluateCompanyTurnoverRanking,
  evaluateDeclineAndLeadTimeAnalytics,
  evaluateMultiMetricPeriodReport,
  getTrendVelocityBadge,
  type CandidateTrendsAnalysis,
  type CompanyTurnoverItem,
  type DeclineAndLeadTimeAnalytics,
  type MultiMetricPeriodReport,
  type ReportPeriodRange,
} from './reportAnalyticsHelpers';
import {
  KYUJIN_BOTTLENECK_META,
  buildIndustryGroupedEigyoProposalReport,
  buildShortageEigyoRequestMessage,
  detectKyujinNationalityRestriction,
  evaluateKyujinMarketBenchmark,
} from './kyujinBenchmarkHelpers';
import {
  getEffectiveProposedCompany,
  getMissingInfoForCandidate,
  normalizePipelineStage6,
} from './crmHelpers';
import {
  getJstTodayYmd,
  getResignationCompanyLabel,
  normalizeResignationNationality,
} from './resignationHelpers';

export interface DeadlineAlertExportItem {
  category: '退職者届出' | '契約変更届出';
  fullName: string;
  companyName: string;
  eventDate: string;
  paperworkDeadline: string;
  daysLeft: number | null;
  urgency: string;
  status: string;
  note: string;
}

export interface ComprehensiveReportExcelParams {
  allCandidates: Candidate[];
  periodCandidates: Candidate[];
  periodResignations: ResignationRecord[];
  weeklyFollowups: WeeklyFollowupRecord[];
  kyujins: KyujinCompany[];
  periodRange: ReportPeriodRange;
  resignationAlerts?: DeadlineAlertExportItem[];
  contractChangeAlerts?: DeadlineAlertExportItem[];
  freeJinzaiRows?: FreeJinzaiBreakdownRow[];
  multiMetricReport?: MultiMetricPeriodReport;
  candidateTrends?: CandidateTrendsAnalysis;
  companyTurnoverRanking?: CompanyTurnoverItem[];
  declineAndLeadTime?: DeclineAndLeadTimeAnalytics;
  todayYmd?: string;
}

// ============================================================================
// STYLE PALETTE & HELPERS
// ============================================================================
const C_NAVY = 'FF0F172A';
const C_SLATE_DARK = 'FF1E293B';
const C_SLATE_SUB = 'FF334155';
const C_HEADER_BG = 'FFE2E8F0';
const C_ZEBRA = 'FFF8FAFC';
const C_TOTAL_BG = 'FFDCFCE7';
const C_TOTAL_TEXT = 'FF14532D';
const C_BORDER = 'FFCBD5E1';
const C_WHITE = 'FFFFFFFF';

const C_ROSE_BG = 'FFFFE4E6';
const C_ROSE_TEXT = 'FF9F1239';
const C_AMBER_BG = 'FFFEF3C7';
const C_AMBER_TEXT = 'FF92400E';
const C_SKY_BG = 'FFE0F2FE';
const C_SKY_TEXT = 'FF075985';
const C_GREEN_BG = 'FFDCFCE7';
const C_GREEN_TEXT = 'FF166534';
const C_INDIGO_BG = 'FFE0E7FF';
const C_INDIGO_TEXT = 'FF3730A3';

const FONT_NAME = 'Yu Gothic';

const THIN_SIDE: Partial<ExcelJS.Border> = { style: 'thin', color: { argb: C_BORDER } };
const CELL_BORDER: Partial<ExcelJS.Borders> = {
  top: THIN_SIDE,
  left: THIN_SIDE,
  bottom: THIN_SIDE,
  right: THIN_SIDE,
};
const HEADER_BORDER: Partial<ExcelJS.Borders> = {
  top: THIN_SIDE,
  left: THIN_SIDE,
  bottom: { style: 'medium', color: { argb: C_NAVY } },
  right: THIN_SIDE,
};

function colLetter(col1Based: number): string {
  let n = col1Based;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function xmlEscape(str: string): string {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function xmlFormulaEscape(str: string): string {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function estimateRowHeight(texts: string[], colWidths: number[], baseHeight = 20): number {
  let maxLines = 1;
  texts.forEach((raw, idx) => {
    const s = String(raw || '');
    if (!s) return;
    const width = Math.max(8, colWidths[idx] || 14);
    const charPerLine = Math.max(6, Math.floor(width * 0.72)); // conservative for Japanese full-width
    const segments = s.split(/\r?\n/);
    let lines = 0;
    segments.forEach((seg) => {
      // Weight full-width chars as ~1.8 ASCII chars
      let visualLen = 0;
      for (let i = 0; i < seg.length; i++) {
        visualLen += seg.charCodeAt(i) > 255 ? 1.8 : 1;
      }
      lines += Math.max(1, Math.ceil(visualLen / Math.max(6, charPerLine * 1.45)));
    });
    if (lines > maxLines) maxLines = lines;
  });
  return Math.min(320, Math.max(baseHeight, maxLines * 14.5 + 6));
}

function addSheetBanner(
  ws: ExcelJS.Worksheet,
  colCount: number,
  title: string,
  subtitle: string
): number {
  const lastCol = colLetter(colCount);
  ws.mergeCells(`A1:${lastCol}1`);
  const c1 = ws.getCell('A1');
  c1.value = title;
  c1.font = { name: FONT_NAME, size: 13, bold: true, color: { argb: C_WHITE } };
  c1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_NAVY } };
  c1.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 29;

  ws.mergeCells(`A2:${lastCol}2`);
  const c2 = ws.getCell('A2');
  c2.value = subtitle;
  c2.font = { name: FONT_NAME, size: 9.5, color: { argb: C_SLATE_SUB } };
  c2.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  c2.alignment = { vertical: 'middle', horizontal: 'left', indent: 1, wrapText: true };
  c2.border = { bottom: { style: 'thin', color: { argb: C_BORDER } } };
  ws.getRow(2).height = 21;

  ws.getRow(3).height = 8;
  return 4;
}

function addSectionHeader(
  ws: ExcelJS.Worksheet,
  rowNum: number,
  colCount: number,
  text: string,
  bgArgb = C_SLATE_DARK
): number {
  const lastCol = colLetter(colCount);
  ws.mergeCells(`A${rowNum}:${lastCol}${rowNum}`);
  const cell = ws.getCell(`A${rowNum}`);
  cell.value = text;
  cell.font = { name: FONT_NAME, size: 10.5, bold: true, color: { argb: C_WHITE } };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
  cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(rowNum).height = 23;
  return rowNum + 1;
}

function styleTableHeaderRow(
  ws: ExcelJS.Worksheet,
  rowNum: number,
  headers: string[],
  bgArgb = C_HEADER_BG
): number {
  const row = ws.getRow(rowNum);
  headers.forEach((h, i) => {
    const cell = row.getCell(i + 1);
    cell.value = h;
    cell.font = { name: FONT_NAME, size: 9.5, bold: true, color: { argb: C_NAVY } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = HEADER_BORDER;
  });
  row.height = 24;
  return rowNum + 1;
}

function applyDataRowStyle(
  row: ExcelJS.Row,
  colCount: number,
  isZebra: boolean,
  aligns: Array<ExcelJS.Alignment['horizontal']> = [],
  wrapText = false
): void {
  for (let i = 1; i <= colCount; i++) {
    const cell = row.getCell(i);
    cell.font = { name: FONT_NAME, size: 9.5, color: { argb: C_NAVY } };
    if (isZebra) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_ZEBRA } };
    }
    cell.border = CELL_BORDER;
    cell.alignment = {
      vertical: 'middle',
      horizontal: aligns[i - 1] || 'left',
      wrapText,
    };
  }
}

function applyTotalRowStyle(
  row: ExcelJS.Row,
  colCount: number,
  aligns: Array<ExcelJS.Alignment['horizontal']> = []
): void {
  for (let i = 1; i <= colCount; i++) {
    const cell = row.getCell(i);
    cell.font = { name: FONT_NAME, size: 9.5, bold: true, color: { argb: C_TOTAL_TEXT } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_TOTAL_BG } };
    cell.border = {
      top: { style: 'thin', color: { argb: C_TOTAL_TEXT } },
      bottom: { style: 'double', color: { argb: C_TOTAL_TEXT } },
      left: THIN_SIDE,
      right: THIN_SIDE,
    };
    cell.alignment = {
      vertical: 'middle',
      horizontal: aligns[i - 1] || 'left',
    };
  }
  row.height = 21;
}

function configurePrintLandscape(ws: ExcelJS.Worksheet): void {
  ws.pageSetup = {
    paperSize: 9, // A4
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: {
      left: 0.35,
      right: 0.35,
      top: 0.45,
      bottom: 0.45,
      header: 0.2,
      footer: 0.2,
    },
  };
}

function channelDisplayJa(cand: Candidate): string {
  if (cand._isSchool || cand.channel === 'school') return '日本語学校';
  if (cand.channel === 'company') return '自社FB';
  if (cand.channel === 'line') return 'LINE';
  if (cand.channel === 'pt' || cand.contactChannelType === 'pt_partner') {
    return cand.ptPartnerName ? `PT (${cand.ptPartnerName})` : 'PTパートナー';
  }
  if (cand.channel === 'other') return 'その他・知人紹介';
  return '個人FB';
}

function channelGroupJa(cand: Candidate): string {
  if (cand._isSchool || cand.channel === 'school') return '日本語学校';
  if (cand.channel === 'company') return '自社FB';
  if (cand.channel === 'line') return 'LINE';
  if (cand.channel === 'pt') return 'PTパートナー';
  if (cand.channel === 'other') return 'その他・知人紹介';
  return '個人FB';
}

const CLOSED_CANDIDATE_STATUS_RX =
  /^(?:入社済み|入社済み（他部署引継ぎ完了）|他社決定|辞退|辞退（連絡途絶）|連絡途絶（対応終了）|見送り（面談前）|面談後・提案不可|不合格|お見送り)$/;

// ============================================================================
// OOXML NATIVE BAR CHART INJECTOR (FOR SHEET 03_求人・需給ギャップ)
// ============================================================================
interface SupplyGapChartData {
  sheetName: string;
  headerRow: number;
  dataStartRow: number;
  dataEndRow: number;
  anchorTopRow0: number; // 0-indexed Excel row
  anchorBottomRow0: number; // 0-indexed Excel row
  categories: string[];
  demandValues: number[];
  supplyValues: number[];
}

function buildClusteredColumnChartXml(spec: SupplyGapChartData): string {
  const escSheet = `'${spec.sheetName.replace(/'/g, "''")}'`;
  const catRange = `${escSheet}!$A$${spec.dataStartRow}:$A$${spec.dataEndRow}`;
  const demandRange = `${escSheet}!$B$${spec.dataStartRow}:$B$${spec.dataEndRow}`;
  const supplyRange = `${escSheet}!$C$${spec.dataStartRow}:$C$${spec.dataEndRow}`;
  const count = spec.categories.length;

  const strCachePts = spec.categories
    .map((c, idx) => `<c:pt idx="${idx}"><c:v>${xmlEscape(c)}</c:v></c:pt>`)
    .join('');
  const demandCachePts = spec.demandValues
    .map((v, idx) => `<c:pt idx="${idx}"><c:v>${Number.isFinite(v) ? v : 0}</c:v></c:pt>`)
    .join('');
  const supplyCachePts = spec.supplyValues
    .map((v, idx) => `<c:pt idx="${idx}"><c:v>${Number.isFinite(v) ? v : 0}</c:v></c:pt>`)
    .join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:date1904 val="0"/>
  <c:lang val="ja-JP"/>
  <c:roundedCorners val="0"/>
  <c:chart>
    <c:title>
      <c:tx>
        <c:rich>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:pPr><a:defRPr sz="1150" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:latin typeface="Yu Gothic"/><a:ea typeface="Yu Gothic"/></a:defRPr></a:pPr>
            <a:r>
              <a:rPr lang="ja-JP" sz="1150" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill><a:latin typeface="Yu Gothic"/><a:ea typeface="Yu Gothic"/></a:rPr>
              <a:t>業種別 需給ギャップ比較（求職者需要 vs 募集中求人枠）</a:t>
            </a:r>
          </a:p>
        </c:rich>
      </c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:autoTitleDeleted val="0"/>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:varyColors val="0"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          <c:tx>
            <c:strRef>
              <c:f>${xmlFormulaEscape(`${escSheet}!$B$${spec.headerRow}`)}</c:f>
              <c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>求職者需要（名）</c:v></c:pt></c:strCache>
            </c:strRef>
          </c:tx>
          <c:spPr>
            <a:solidFill><a:srgbClr val="E11D48"/></a:solidFill>
            <a:ln><a:noFill/></a:ln>
          </c:spPr>
          <c:dLbls>
            <c:showLegendKey val="0"/>
            <c:showVal val="1"/>
            <c:showCatName val="0"/>
            <c:showSerName val="0"/>
            <c:showPercent val="0"/>
            <c:showBubbleSize val="0"/>
          </c:dLbls>
          <c:cat>
            <c:strRef>
              <c:f>${xmlFormulaEscape(catRange)}</c:f>
              <c:strCache><c:ptCount val="${count}"/>${strCachePts}</c:strCache>
            </c:strRef>
          </c:cat>
          <c:val>
            <c:numRef>
              <c:f>${xmlFormulaEscape(demandRange)}</c:f>
              <c:numCache><c:formatCode>#,##0</c:formatCode><c:ptCount val="${count}"/>${demandCachePts}</c:numCache>
            </c:numRef>
          </c:val>
        </c:ser>
        <c:ser>
          <c:idx val="1"/>
          <c:order val="1"/>
          <c:tx>
            <c:strRef>
              <c:f>${xmlFormulaEscape(`${escSheet}!$C$${spec.headerRow}`)}</c:f>
              <c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>募集中求人枠（枠）</c:v></c:pt></c:strCache>
            </c:strRef>
          </c:tx>
          <c:spPr>
            <a:solidFill><a:srgbClr val="2563EB"/></a:solidFill>
            <a:ln><a:noFill/></a:ln>
          </c:spPr>
          <c:dLbls>
            <c:showLegendKey val="0"/>
            <c:showVal val="1"/>
            <c:showCatName val="0"/>
            <c:showSerName val="0"/>
            <c:showPercent val="0"/>
            <c:showBubbleSize val="0"/>
          </c:dLbls>
          <c:cat>
            <c:strRef>
              <c:f>${xmlFormulaEscape(catRange)}</c:f>
              <c:strCache><c:ptCount val="${count}"/>${strCachePts}</c:strCache>
            </c:strRef>
          </c:cat>
          <c:val>
            <c:numRef>
              <c:f>${xmlFormulaEscape(supplyRange)}</c:f>
              <c:numCache><c:formatCode>#,##0</c:formatCode><c:ptCount val="${count}"/>${supplyCachePts}</c:numCache>
            </c:numRef>
          </c:val>
        </c:ser>
        <c:gapWidth val="120"/>
        <c:overlap val="-15"/>
        <c:axId val="111111"/>
        <c:axId val="222222"/>
      </c:barChart>
      <c:catAx>
        <c:axId val="111111"/>
        <c:scaling><c:orientation val="minMax"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="b"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:txPr>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:pPr><a:defRPr sz="850"><a:latin typeface="Yu Gothic"/><a:ea typeface="Yu Gothic"/></a:defRPr></a:pPr></a:p>
        </c:txPr>
        <c:crossAx val="222222"/>
        <c:crosses val="autoZero"/>
        <c:auto val="1"/>
        <c:lblAlgn val="ctr"/>
        <c:lblOffset val="100"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="222222"/>
        <c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling>
        <c:delete val="0"/>
        <c:axPos val="l"/>
        <c:majorGridlines>
          <c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill></a:ln></c:spPr>
        </c:majorGridlines>
        <c:numFmt formatCode="#,##0" sourceLinked="0"/>
        <c:majorTickMark val="none"/>
        <c:minorTickMark val="none"/>
        <c:tickLblPos val="nextTo"/>
        <c:crossAx val="111111"/>
        <c:crosses val="autoZero"/>
        <c:crossBetween val="between"/>
      </c:valAx>
    </c:plotArea>
    <c:legend>
      <c:legendPos val="b"/>
      <c:overlay val="0"/>
      <c:txPr>
        <a:bodyPr/>
        <a:lstStyle/>
        <a:p><a:pPr><a:defRPr sz="900"><a:latin typeface="Yu Gothic"/><a:ea typeface="Yu Gothic"/></a:defRPr></a:pPr></a:p>
      </c:txPr>
    </c:legend>
    <c:plotVisOnly val="1"/>
    <c:dispBlanksAs val="gap"/>
  </c:chart>
  <c:spPr>
    <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
    <a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln>
  </c:spPr>
</c:chartSpace>`;
}

function buildChartDrawingXml(anchorTopRow0: number, anchorBottomRow0: number): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor editAs="oneCell">
    <xdr:from>
      <xdr:col>0</xdr:col><xdr:colOff>12700</xdr:colOff>
      <xdr:row>${anchorTopRow0}</xdr:row><xdr:rowOff>12700</xdr:rowOff>
    </xdr:from>
    <xdr:to>
      <xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff>
      <xdr:row>${anchorBottomRow0}</xdr:row><xdr:rowOff>0</xdr:rowOff>
    </xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="2" name="SupplyDemandBarChart"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`;
}

async function injectSupplyGapChartIntoWorkbook(
  rawBytes: Uint8Array,
  spec: SupplyGapChartData
): Promise<Uint8Array> {
  if (spec.categories.length === 0 || spec.dataEndRow < spec.dataStartRow) {
    return rawBytes;
  }
  const zip = await JSZip.loadAsync(rawBytes);

  // Locate actual sheet path for spec.sheetName via workbook.xml + workbook.xml.rels
  const wbXml = await zip.file('xl/workbook.xml')?.async('string');
  const wbRelsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!wbXml || !wbRelsXml) return rawBytes;

  const sheetTagRe = new RegExp(
    `<sheet[^>]*name="${xmlEscape(spec.sheetName)}"[^>]*r:id="([^"]+)"`,
    'i'
  );
  const sheetMatch = wbXml.match(sheetTagRe);
  if (!sheetMatch) return rawBytes;
  const targetRelId = sheetMatch[1];

  const relTagRe = new RegExp(
    `<Relationship[^>]*Id="${targetRelId}"[^>]*Target="([^"]+)"`,
    'i'
  );
  const relMatch = wbRelsXml.match(relTagRe);
  if (!relMatch) return rawBytes;

  const sheetTarget = relMatch[1].replace(/^\/?xl\//, '').replace(/^\//, '');
  const sheetPath = `xl/${sheetTarget}`;
  const sheetFile = zip.file(sheetPath);
  if (!sheetFile) return rawBytes;

  const sheetXml = await sheetFile.async('string');

  // Add chart1.xml, drawing1.xml, drawing1.xml.rels
  zip.file('xl/charts/chart1.xml', buildClusteredColumnChartXml(spec));
  zip.file('xl/drawings/drawing1.xml', buildChartDrawingXml(spec.anchorTopRow0, spec.anchorBottomRow0));
  zip.file(
    'xl/drawings/_rels/drawing1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`
  );

  // Update sheet rels
  const sheetFileName = sheetTarget.split('/').pop() || 'sheet3.xml';
  const sheetRelsPath = `xl/worksheets/_rels/${sheetFileName}.rels`;
  const existingRels = await zip.file(sheetRelsPath)?.async('string');
  const drawingRelId = 'rIdSupplyGapChart';
  const drawingRelEntry = `<Relationship Id="${drawingRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>`;
  if (existingRels) {
    if (!existingRels.includes(drawingRelId)) {
      zip.file(sheetRelsPath, existingRels.replace('</Relationships>', `${drawingRelEntry}</Relationships>`));
    }
  } else {
    zip.file(
      sheetRelsPath,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${drawingRelEntry}
</Relationships>`
    );
  }

  // Inject <drawing r:id="..."/> in OOXML schema order (before <tableParts> / <extLst> / </worksheet>)
  let updatedSheetXml = sheetXml;
  if (!updatedSheetXml.includes('rIdSupplyGapChart')) {
    // Ensure xmlns:r exists on <worksheet>
    if (!/xmlns:r="/.test(updatedSheetXml)) {
      updatedSheetXml = updatedSheetXml.replace(
        '<worksheet ',
        '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      );
    }
    const drawingTag = `<drawing r:id="${drawingRelId}"/>`;
    if (updatedSheetXml.includes('<tableParts')) {
      updatedSheetXml = updatedSheetXml.replace('<tableParts', `${drawingTag}<tableParts`);
    } else if (updatedSheetXml.includes('<extLst')) {
      updatedSheetXml = updatedSheetXml.replace('<extLst', `${drawingTag}<extLst`);
    } else {
      updatedSheetXml = updatedSheetXml.replace('</worksheet>', `${drawingTag}</worksheet>`);
    }
    zip.file(sheetPath, updatedSheetXml);
  }

  // Register Content Types
  const ctPath = '[Content_Types].xml';
  const ctXml = await zip.file(ctPath)?.async('string');
  if (ctXml) {
    let nextCt = ctXml;
    const drawingCt =
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>';
    const chartCt =
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>';
    if (!nextCt.includes('/xl/drawings/drawing1.xml')) {
      nextCt = nextCt.replace('</Types>', `${drawingCt}</Types>`);
    }
    if (!nextCt.includes('/xl/charts/chart1.xml')) {
      nextCt = nextCt.replace('</Types>', `${chartCt}</Types>`);
    }
    zip.file(ctPath, nextCt);
  }

  return await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}

// ============================================================================
// MAIN BUILDER (7 SHEETS, NO KPI)
// ============================================================================
export async function buildComprehensiveReportWorkbookBuffer(
  params: ComprehensiveReportExcelParams
): Promise<Uint8Array> {
  const {
    allCandidates,
    periodCandidates,
    periodResignations,
    weeklyFollowups,
    kyujins,
    periodRange,
    resignationAlerts = [],
    contractChangeAlerts = [],
    todayYmd = getJstTodayYmd(),
  } = params;

  const multiMetricReport =
    params.multiMetricReport ||
    evaluateMultiMetricPeriodReport({
      candidates: allCandidates,
      weeklyFollowups,
      resignations: periodResignations,
      range: periodRange,
      todayYmd,
    });
  const candidateTrends =
    params.candidateTrends ||
    evaluateCandidateTrendsAndSupplyGap({
      candidates: periodCandidates,
      resignations: periodResignations,
      kyujins,
      todayYmd,
    });
  const companyTurnoverRanking =
    params.companyTurnoverRanking ||
    evaluateCompanyTurnoverRanking({
      resignations: periodResignations,
      weeklyFollowups,
      candidates: periodCandidates,
    });
  const declineAndLeadTime =
    params.declineAndLeadTime ||
    evaluateDeclineAndLeadTimeAnalytics({
      candidates: periodCandidates,
      kyujins,
      todayYmd,
    });
  const freeRows =
    params.freeJinzaiRows || buildFreeJinzaiBreakdownRows(periodCandidates, todayYmd, kyujins);
  const freeSummary = summarizeFreeJinzaiBreakdownRows(freeRows);
  const industryEigyoReport = buildIndustryGroupedEigyoProposalReport({
    candidates: allCandidates,
    kyujins,
    trends: candidateTrends,
    periodRangeLabel: periodRange.labelJa,
  });
  const genderJlptCrossTab = buildGenderJlptCrossTab(periodCandidates);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Tokutei CRM';
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;

  // ==========================================================================
  // SHEET 1: 01_全体・トレンド集計
  // ==========================================================================
  const ws1 = wb.addWorksheet('01_全体・トレンド集計', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  ws1.columns = [
    { width: 28 },
    { width: 13 },
    { width: 13 },
    { width: 13 },
    { width: 13 },
    { width: 13 },
    { width: 15 },
    { width: 18 },
  ];
  configurePrintLandscape(ws1);

  let r = addSheetBanner(
    ws1,
    8,
    '特定技能CRM 総合分析レポート — 01_全体・トレンド集計',
    `出力日: ${todayYmd} ｜ 集計期間: ${periodRange.labelJa} ｜ 対象求職者: ${periodCandidates.length}名（全期間累計 ${allCandidates.length}名） ｜ 保有求人: ${kyujins.length}社 ※KPI除外`
  );

  // Section 1A: 工程別実績サマリー（6段階パイプライン）
  r = addSectionHeader(ws1, r, 8, '1. 工程別実績（6段階選考パイプライン）');
  r = styleTableHeaderRow(ws1, r, ['選考ステージ', '人数（名）', '構成比', '', '主要ファネル実績', '件数', '', '備考']);
  const pipelineOrder: Array<ReturnType<typeof normalizePipelineStage6>> = [
    '新規相談',
    '面談・調整中',
    '企業提案中',
    '面接選考中',
    '内定・入社準備',
    '保留・辞退・不合格',
  ];
  const pipelineMap: Record<string, number> = {};
  pipelineOrder.forEach((st) => {
    pipelineMap[st] = 0;
  });
  periodCandidates.forEach((c) => {
    const st = normalizePipelineStage6(c);
    pipelineMap[st] = (pipelineMap[st] || 0) + 1;
  });
  const funnelRows: Array<[string, number, string]> = [
    ['登録数', multiMetricReport.registeredCount, '期間内新規登録'],
    ['面談実施', multiMetricReport.mendanCount, '面談実施済み'],
    ['企業提案', multiMetricReport.proposedCount, '企業提案実績あり'],
    ['面接実施', multiMetricReport.interviewCount, '企業面接実績あり'],
    ['内定', multiMetricReport.naiteiCount, '内定決定'],
    ['入社', multiMetricReport.joinedCount, '入社・手続き完了'],
  ];
  const pipeStart = r;
  for (let i = 0; i < pipelineOrder.length; i++) {
    const stage = pipelineOrder[i];
    const funnel = funnelRows[i];
    const row = ws1.getRow(r);
    row.getCell(1).value = stage;
    row.getCell(2).value = pipelineMap[stage] || 0;
    row.getCell(2).numFmt = '#,##0';
    row.getCell(3).value = {
      formula: `IF(SUM($B$${pipeStart}:$B$${pipeStart + pipelineOrder.length - 1})=0,0,B${r}/SUM($B$${pipeStart}:$B$${pipeStart + pipelineOrder.length - 1}))`,
    };
    row.getCell(3).numFmt = '0.0%';
    row.getCell(5).value = funnel ? funnel[0] : '';
    row.getCell(6).value = funnel ? funnel[1] : '';
    if (funnel) row.getCell(6).numFmt = '#,##0';
    row.getCell(8).value = funnel ? funnel[2] : '';
    applyDataRowStyle(row, 8, i % 2 === 1, ['left', 'right', 'right', 'center', 'left', 'right', 'center', 'left']);
    row.height = 19;
    r++;
  }
  const pipeEnd = r - 1;
  const pipeTotalRow = ws1.getRow(r);
  pipeTotalRow.getCell(1).value = '合計';
  pipeTotalRow.getCell(2).value = { formula: `SUM(B${pipeStart}:B${pipeEnd})` };
  pipeTotalRow.getCell(2).numFmt = '#,##0';
  pipeTotalRow.getCell(3).value = { formula: `SUM(C${pipeStart}:C${pipeEnd})` };
  pipeTotalRow.getCell(3).numFmt = '0.0%';
  pipeTotalRow.getCell(5).value = '提案前クローズ';
  pipeTotalRow.getCell(6).value = multiMetricReport.preProposalClosedCount;
  pipeTotalRow.getCell(6).numFmt = '#,##0';
  pipeTotalRow.getCell(8).value = `面談後提案不可: ${multiMetricReport.postMendanUnproposableCount}名`;
  applyTotalRowStyle(pipeTotalRow, 8, ['left', 'right', 'right', 'center', 'left', 'right', 'center', 'left']);
  r += 2;

  // Section 1B: 月別推移
  r = addSectionHeader(ws1, r, 8, '2. 月別推移（登録・面談・提案・面接・内定・入社・退職参考）');
  r = styleTableHeaderRow(ws1, r, ['対象月', '登録', '面談', '企業提案', '面接', '内定', '入社', '退職（参考）']);
  const mStart = r;
  if (multiMetricReport.monthlyRows.length === 0) {
    const row = ws1.getRow(r);
    row.getCell(1).value = '対象期間データなし';
    applyDataRowStyle(row, 8, false);
    r++;
  } else {
    multiMetricReport.monthlyRows.forEach((mr, i) => {
      const row = ws1.getRow(r);
      row.getCell(1).value = mr.monthYm;
      row.getCell(2).value = mr.registeredCount;
      row.getCell(3).value = mr.mendanCount;
      row.getCell(4).value = mr.proposedCount;
      row.getCell(5).value = mr.interviewCount;
      row.getCell(6).value = mr.naiteiCount;
      row.getCell(7).value = mr.joinedCount;
      row.getCell(8).value = mr.resignedCount;
      for (let c = 2; c <= 8; c++) row.getCell(c).numFmt = '#,##0';
      applyDataRowStyle(row, 8, i % 2 === 1, ['center', 'right', 'right', 'right', 'right', 'right', 'right', 'right']);
      row.height = 19;
      r++;
    });
    const mEnd = r - 1;
    const mTotal = ws1.getRow(r);
    mTotal.getCell(1).value = '合計';
    for (let c = 2; c <= 8; c++) {
      const col = colLetter(c);
      mTotal.getCell(c).value = { formula: `SUM(${col}${mStart}:${col}${mEnd})` };
      mTotal.getCell(c).numFmt = '#,##0';
    }
    applyTotalRowStyle(mTotal, 8, ['center', 'right', 'right', 'right', 'right', 'right', 'right', 'right']);
    r++;
  }
  r += 1;

  // Section 1C: 流入チャネル別 & Section 1D: 国籍別
  r = addSectionHeader(ws1, r, 8, '3. 流入チャネル別 ＆ 国籍別集計');
  r = styleTableHeaderRow(ws1, r, ['流入チャネル', '人数（名）', '構成比', '', '国籍', '人数（名）', '構成比', '']);
  const chOrder = ['個人FB', '自社FB', 'LINE', 'PTパートナー', 'その他・知人紹介', '日本語学校'];
  const chMap: Record<string, number> = {};
  chOrder.forEach((ch) => {
    chMap[ch] = 0;
  });
  const natMap: Record<string, number> = {};
  periodCandidates.forEach((c) => {
    const ch = channelGroupJa(c);
    chMap[ch] = (chMap[ch] || 0) + 1;
    const nat = String(c.nationality || '未設定').trim() || '未設定';
    natMap[nat] = (natMap[nat] || 0) + 1;
  });
  const natRows = Object.entries(natMap).sort((a, b) => b[1] - a[1]);
  const chNatStart = r;
  const maxChNat = Math.max(chOrder.length, natRows.length);
  const chEnd = chNatStart + chOrder.length - 1;
  const natEnd = chNatStart + Math.max(1, natRows.length) - 1;
  for (let i = 0; i < maxChNat; i++) {
    const row = ws1.getRow(r);
    if (i < chOrder.length) {
      row.getCell(1).value = chOrder[i];
      row.getCell(2).value = chMap[chOrder[i]] || 0;
      row.getCell(2).numFmt = '#,##0';
      row.getCell(3).value = {
        formula: `IF(SUM($B$${chNatStart}:$B$${chEnd})=0,0,B${r}/SUM($B$${chNatStart}:$B$${chEnd}))`,
      };
      row.getCell(3).numFmt = '0.0%';
    }
    if (i < natRows.length) {
      row.getCell(5).value = natRows[i][0];
      row.getCell(6).value = natRows[i][1];
      row.getCell(6).numFmt = '#,##0';
      row.getCell(7).value = {
        formula: `IF(SUM($F$${chNatStart}:$F$${natEnd})=0,0,F${r}/SUM($F$${chNatStart}:$F$${natEnd}))`,
      };
      row.getCell(7).numFmt = '0.0%';
    }
    applyDataRowStyle(row, 8, i % 2 === 1, ['left', 'right', 'right', 'center', 'left', 'right', 'right', 'left']);
    row.height = 19;
    r++;
  }
  const chNatTotal = ws1.getRow(r);
  chNatTotal.getCell(1).value = 'チャネル合計';
  chNatTotal.getCell(2).value = { formula: `SUM(B${chNatStart}:B${chEnd})` };
  chNatTotal.getCell(2).numFmt = '#,##0';
  chNatTotal.getCell(3).value = { formula: `SUM(C${chNatStart}:C${chEnd})` };
  chNatTotal.getCell(3).numFmt = '0.0%';
  chNatTotal.getCell(5).value = '国籍合計';
  chNatTotal.getCell(6).value = { formula: `SUM(F${chNatStart}:F${natEnd})` };
  chNatTotal.getCell(6).numFmt = '#,##0';
  chNatTotal.getCell(7).value = { formula: `SUM(G${chNatStart}:G${natEnd})` };
  chNatTotal.getCell(7).numFmt = '0.0%';
  applyTotalRowStyle(chNatTotal, 8, ['left', 'right', 'right', 'center', 'left', 'right', 'right', 'left']);
  r += 2;

  // Section 1E: 希望分野別トレンド
  r = addSectionHeader(ws1, r, 8, `4. 希望分野別トレンド（${candidateTrends.prevMonthYm} → ${candidateTrends.currentMonthYm}）`);
  r = styleTableHeaderRow(ws1, r, ['希望分野', '今月（名）', '前月（名）', '増減', '期間合計（名）', '構成比', '前月比伸び率', '勢い判定']);
  const itStart = r;
  candidateTrends.industryTrends.forEach((it, i) => {
    const row = ws1.getRow(r);
    const badge = getTrendVelocityBadge(it.tag, 'jp');
    row.getCell(1).value = it.industry;
    row.getCell(2).value = it.currentMonthCount;
    row.getCell(3).value = it.prevMonthCount;
    row.getCell(4).value = { formula: `B${r}-C${r}` };
    row.getCell(5).value = it.totalCount;
    row.getCell(6).value = {
      formula: `IF(SUM($E$${itStart}:$E$${itStart + candidateTrends.industryTrends.length - 1})=0,0,E${r}/SUM($E$${itStart}:$E$${itStart + candidateTrends.industryTrends.length - 1}))`,
    };
    row.getCell(7).value = { formula: `IF(C${r}=0,IF(B${r}>0,1,0),(B${r}-C${r})/C${r})` };
    row.getCell(8).value = badge.label;
    row.getCell(2).numFmt = '#,##0';
    row.getCell(3).numFmt = '#,##0';
    row.getCell(4).numFmt = '+0;-0;0';
    row.getCell(5).numFmt = '#,##0';
    row.getCell(6).numFmt = '0.0%';
    row.getCell(7).numFmt = '+0.0%;-0.0%;0.0%';
    applyDataRowStyle(row, 8, i % 2 === 1, ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'center']);
    row.height = 19;
    r++;
  });
  if (candidateTrends.industryTrends.length > 0) {
    const itEnd = r - 1;
    const itTotal = ws1.getRow(r);
    itTotal.getCell(1).value = '延べ合計（複数希望含む）';
    itTotal.getCell(2).value = { formula: `SUM(B${itStart}:B${itEnd})` };
    itTotal.getCell(3).value = { formula: `SUM(C${itStart}:C${itEnd})` };
    itTotal.getCell(4).value = { formula: `B${r}-C${r}` };
    itTotal.getCell(5).value = { formula: `SUM(E${itStart}:E${itEnd})` };
    itTotal.getCell(6).value = { formula: `SUM(F${itStart}:F${itEnd})` };
    itTotal.getCell(7).value = { formula: `IF(C${r}=0,0,(B${r}-C${r})/C${r})` };
    itTotal.getCell(2).numFmt = '#,##0';
    itTotal.getCell(3).numFmt = '#,##0';
    itTotal.getCell(4).numFmt = '+0;-0;0';
    itTotal.getCell(5).numFmt = '#,##0';
    itTotal.getCell(6).numFmt = '0.0%';
    itTotal.getCell(7).numFmt = '+0.0%;-0.0%;0.0%';
    applyTotalRowStyle(itTotal, 8, ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'center']);
    r++;
  }
  r += 1;

  // Section 1F: 希望地域トレンド
  r = addSectionHeader(ws1, r, 8, '5. 希望地域別トレンド');
  r = styleTableHeaderRow(ws1, r, ['希望地域', '今月（名）', '前月（名）', '増減', '期間合計（名）', '構成比', '', '勢い判定']);
  const atStart = r;
  candidateTrends.areaTrends.forEach((at, i) => {
    const row = ws1.getRow(r);
    const badge = getTrendVelocityBadge(at.tag, 'jp');
    row.getCell(1).value = at.area;
    row.getCell(2).value = at.currentMonthCount;
    row.getCell(3).value = at.prevMonthCount;
    row.getCell(4).value = { formula: `B${r}-C${r}` };
    row.getCell(5).value = at.totalCount;
    row.getCell(6).value = {
      formula: `IF(SUM($E$${atStart}:$E$${atStart + candidateTrends.areaTrends.length - 1})=0,0,E${r}/SUM($E$${atStart}:$E$${atStart + candidateTrends.areaTrends.length - 1}))`,
    };
    row.getCell(8).value = badge.label;
    row.getCell(2).numFmt = '#,##0';
    row.getCell(3).numFmt = '#,##0';
    row.getCell(4).numFmt = '+0;-0;0';
    row.getCell(5).numFmt = '#,##0';
    row.getCell(6).numFmt = '0.0%';
    applyDataRowStyle(row, 8, i % 2 === 1, ['left', 'right', 'right', 'right', 'right', 'right', 'center', 'center']);
    row.height = 19;
    r++;
  });
  r += 1;

  // Section 1G: 希望条件・転職動機
  r = addSectionHeader(ws1, r, 8, '6. 希望条件ランキング ＆ 転職・求職動機');
  r = styleTableHeaderRow(ws1, r, ['希望条件', '希望者（名）', '比率', '該当募集中求人枠', '転職・求職動機', '人数（名）', '比率', '']);
  const maxCondMotive = Math.max(candidateTrends.topConditions.length, candidateTrends.motives.length);
  for (let i = 0; i < maxCondMotive; i++) {
    const row = ws1.getRow(r);
    const cond = candidateTrends.topConditions[i];
    const mot = candidateTrends.motives[i];
    if (cond) {
      row.getCell(1).value = cond.labelJa;
      row.getCell(2).value = cond.demandCount;
      row.getCell(2).numFmt = '#,##0';
      row.getCell(3).value = cond.demandPct / 100;
      row.getCell(3).numFmt = '0.0%';
      row.getCell(4).value = cond.openKyujinCount;
      row.getCell(4).numFmt = '#,##0';
    }
    if (mot) {
      row.getCell(5).value = mot.labelJa;
      row.getCell(6).value = mot.count;
      row.getCell(6).numFmt = '#,##0';
      row.getCell(7).value = mot.pct / 100;
      row.getCell(7).numFmt = '0.0%';
    }
    applyDataRowStyle(row, 8, i % 2 === 1, ['left', 'right', 'right', 'right', 'left', 'right', 'right', 'left']);
    row.height = 19;
    r++;
  }

  // ==========================================================================
  // SHEET 2: 02_JLPT・人材分布
  // ==========================================================================
  const ws2Cols = [8, 13, 22, 18, 15, 13, 10, 10, 22, 15, 18, 18, 16, 22, 12, 48];
  const ws2 = wb.addWorksheet('02_JLPT・人材分布', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  ws2.columns = ws2Cols.map((width) => ({ width }));
  configurePrintLandscape(ws2);

  let r2 = addSheetBanner(
    ws2,
    16,
    '特定技能CRM 総合分析レポート — 02_JLPT・人材分布（性別クロス集計・備考全文）',
    `出力日: ${todayYmd} ｜ 対象人数: ${genderJlptCrossTab.totals.total}名（男 ${genderJlptCrossTab.totals.male}名 / 女 ${genderJlptCrossTab.totals.female}名 / 未確認 ${genderJlptCrossTab.totals.unconfirmed}名・うち推定 ${genderJlptCrossTab.totals.inferredMale + genderJlptCrossTab.totals.inferredFemale}名）`
  );

  r2 = addSectionHeader(ws2, r2, 16, '1. JLPT × 性別 クロス集計（原文表記・省略なし）');
  r2 = styleTableHeaderRow(ws2, r2, [
    'JLPT区分（原文）',
    '男性（確定＋推定）',
    'うち推定男',
    '女性（確定＋推定）',
    'うち推定女',
    '未確認',
    '合計',
    '構成比',
    '', '', '', '', '', '', '', '',
  ]);
  const jStart = r2;
  const activeJlptRows = genderJlptCrossTab.rows.filter((jr) => jr.total > 0);
  const jEnd = jStart + Math.max(1, activeJlptRows.length) - 1;
  activeJlptRows.forEach((jr, i) => {
    const row = ws2.getRow(r2);
    row.getCell(1).value = jr.jlpt;
    row.getCell(2).value = jr.male;
    row.getCell(3).value = jr.inferredMale;
    row.getCell(4).value = jr.female;
    row.getCell(5).value = jr.inferredFemale;
    row.getCell(6).value = jr.unconfirmed;
    row.getCell(7).value = { formula: `B${r2}+D${r2}+F${r2}` };
    row.getCell(8).value = {
      formula: `IF(SUM($G$${jStart}:$G$${jEnd})=0,0,G${r2}/SUM($G$${jStart}:$G$${jEnd}))`,
    };
    for (let c = 2; c <= 7; c++) row.getCell(c).numFmt = '#,##0';
    row.getCell(8).numFmt = '0.0%';
    applyDataRowStyle(row, 16, i % 2 === 1, [
      'left', 'right', 'right', 'right', 'right', 'right', 'right', 'right',
    ], true);
    row.height = estimateRowHeight([jr.jlpt], [ws2Cols[0]], 20);
    r2++;
  });
  if (activeJlptRows.length > 0) {
    const jTot = ws2.getRow(r2);
    jTot.getCell(1).value = '合計';
    for (let c = 2; c <= 7; c++) {
      const col = colLetter(c);
      jTot.getCell(c).value = { formula: `SUM(${col}${jStart}:${col}${jEnd})` };
      jTot.getCell(c).numFmt = '#,##0';
    }
    jTot.getCell(8).value = { formula: `SUM(H${jStart}:H${jEnd})` };
    jTot.getCell(8).numFmt = '0.0%';
    applyTotalRowStyle(jTot, 16, ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'right']);
    r2++;
  }
  r2 += 1;

  // Section 2B: Full candidate list with full remark/memo (備考全文)
  r2 = addSectionHeader(ws2, r2, 16, `2. 対象求職者一覧（備考全文保持・${periodCandidates.length}名）`);
  r2 = styleTableHeaderRow(ws2, r2, [
    'No', '管理番号', '氏名', 'FB名', '流入チャネル', '国籍', '性別', '推定区分',
    '日本語レベル（原文）', '在留資格', '進捗ステータス', '希望分野', '希望地域',
    '推薦先企業', '最終連絡日', '備考全文（メモ・交渉履歴省略なし）',
  ]);
  periodCandidates.forEach((c, idx) => {
    const row = ws2.getRow(r2);
    const gBucket = normalizeGenderBucket(c.gender);
    const fullRemarks = [c.memo, c.negotiationLog, c.japanExperience, c.passedExam]
      .map((s) => String(s || '').trim())
      .filter(Boolean)
      .join('\n---\n');
    const vals = [
      idx + 1,
      c.kintoneId || '',
      c.name || '',
      c.fbName || '',
      channelDisplayJa(c),
      c.nationality || '',
      gBucket,
      c.genderInferred ? '名前推定' : gBucket === '未確認' ? '未確認' : '登録済',
      normalizeJlptBucket(c.jlpt),
      c.visaStatus || '',
      c.progressStatus || '',
      c.desiredIndustry || '',
      c.desiredArea || '',
      getEffectiveProposedCompany(c) || '',
      c.lastContactDate || '',
      fullRemarks,
    ];
    vals.forEach((v, i) => {
      row.getCell(i + 1).value = v;
    });
    applyDataRowStyle(
      row,
      16,
      idx % 2 === 1,
      ['center', 'center', 'left', 'left', 'left', 'left', 'center', 'center', 'left', 'left', 'left', 'left', 'left', 'left', 'center', 'left'],
      true
    );
    row.height = estimateRowHeight(
      [String(vals[2]), String(vals[8]), String(vals[11]), String(vals[15])],
      [ws2Cols[2], ws2Cols[8], ws2Cols[11], ws2Cols[15]],
      20
    );
    r2++;
  });

  // ==========================================================================
  // SHEET 3: 03_求人・需給ギャップ (WITH FORMULAS + NATIVE BAR CHART)
  // ==========================================================================
  const ws3Cols = [24, 14, 14, 16, 14, 18, 16, 16, 32];
  const ws3 = wb.addWorksheet('03_求人・需給ギャップ', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  ws3.columns = ws3Cols.map((width) => ({ width }));
  configurePrintLandscape(ws3);

  let totalKyujinSlots = 0;
  let openKyujinSlots = 0;
  let closedKyujinSlots = 0;
  let bonusKyujinSlots = 0;
  let housingKyujinSlots = 0;
  const kyujinByInd = new Map<
    string,
    { companies: Set<string>; total: number; open: number; bonus: number; housing: number }
  >();
  const flatSlots: Array<{ company: KyujinCompany; slot: KyujinSlot; canonInd: string }> = [];

  kyujins.forEach((comp) => {
    (comp.areaBreakdown || []).forEach((sl) => {
      totalKyujinSlots++;
      const isOpen = sl.recruitmentStatus !== '募集終了';
      if (isOpen) openKyujinSlots++;
      else closedKyujinSlots++;
      const hasBonus = sl.bonus === '賞与あり';
      if (hasBonus) bonusKyujinSlots++;
      const hasHousing = String(sl.housingSupport || '').includes('あり');
      if (hasHousing) housingKyujinSlots++;

      const rawInd = String(sl.industry || comp.industry || '特定技能').trim();
      const canonInd = canonicalizeReportIndustry(rawInd)[0] || rawInd;
      if (!kyujinByInd.has(canonInd)) {
        kyujinByInd.set(canonInd, { companies: new Set(), total: 0, open: 0, bonus: 0, housing: 0 });
      }
      const bucket = kyujinByInd.get(canonInd)!;
      bucket.companies.add(comp.companyName);
      bucket.total++;
      if (isOpen) bucket.open++;
      if (hasBonus) bucket.bonus++;
      if (hasHousing) bucket.housing++;
      flatSlots.push({ company: comp, slot: sl, canonInd });
    });
  });

  let r3 = addSheetBanner(
    ws3,
    9,
    '特定技能CRM 総合分析レポート — 03_求人・需給ギャップ（数式・判定・棒グラフ）',
    `出力日: ${todayYmd} ｜ 保有企業: ${kyujins.length}社 ｜ 総枠: ${totalKyujinSlots}枠（募集中 ${openKyujinSlots}枠 / 募集終了 ${closedKyujinSlots}枠） ｜ 賞与あり: ${bonusKyujinSlots}枠 ｜ 寮・住居支援あり: ${housingKyujinSlots}枠`
  );

  // 3A: 業種別 求人ステータス・賞与・寮集計
  r3 = addSectionHeader(ws3, r3, 9, '1. 業種別 求人ステータス・賞与・寮（住居支援）集計');
  r3 = styleTableHeaderRow(ws3, r3, [
    '業種', '企業数', '総枠数', '募集中', '募集終了（数式）', '賞与あり', '賞与率（数式）', '寮・住居支援あり', '住居支援率（数式）',
  ]);
  const kiStart = r3;
  const kyujinIndEntries = Array.from(kyujinByInd.entries()).sort((a, b) => b[1].total - a[1].total);
  kyujinIndEntries.forEach(([ind, st], i) => {
    const row = ws3.getRow(r3);
    row.getCell(1).value = ind;
    row.getCell(2).value = st.companies.size;
    row.getCell(3).value = st.total;
    row.getCell(4).value = st.open;
    row.getCell(5).value = { formula: `C${r3}-D${r3}` };
    row.getCell(6).value = st.bonus;
    row.getCell(7).value = { formula: `IF(C${r3}=0,0,F${r3}/C${r3})` };
    row.getCell(8).value = st.housing;
    row.getCell(9).value = { formula: `IF(C${r3}=0,0,H${r3}/C${r3})` };
    for (const c of [2, 3, 4, 5, 6, 8]) row.getCell(c).numFmt = '#,##0';
    row.getCell(7).numFmt = '0.0%';
    row.getCell(9).numFmt = '0.0%';
    applyDataRowStyle(row, 9, i % 2 === 1, ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'right']);
    row.height = 19;
    r3++;
  });
  if (kyujinIndEntries.length > 0) {
    const kiEnd = r3 - 1;
    const kiTot = ws3.getRow(r3);
    kiTot.getCell(1).value = '合計';
    kiTot.getCell(2).value = kyujins.length;
    kiTot.getCell(3).value = { formula: `SUM(C${kiStart}:C${kiEnd})` };
    kiTot.getCell(4).value = { formula: `SUM(D${kiStart}:D${kiEnd})` };
    kiTot.getCell(5).value = { formula: `SUM(E${kiStart}:E${kiEnd})` };
    kiTot.getCell(6).value = { formula: `SUM(F${kiStart}:F${kiEnd})` };
    kiTot.getCell(7).value = { formula: `IF(C${r3}=0,0,F${r3}/C${r3})` };
    kiTot.getCell(8).value = { formula: `SUM(H${kiStart}:H${kiEnd})` };
    kiTot.getCell(9).value = { formula: `IF(C${r3}=0,0,H${r3}/C${r3})` };
    for (const c of [2, 3, 4, 5, 6, 8]) kiTot.getCell(c).numFmt = '#,##0';
    kiTot.getCell(7).numFmt = '0.0%';
    kiTot.getCell(9).numFmt = '0.0%';
    applyTotalRowStyle(kiTot, 9, ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'right']);
    r3++;
  }
  r3 += 1;

  // 3B: 需給ギャップ（数式・判定・ネイティブ棒グラフ）
  r3 = addSectionHeader(ws3, r3, 9, '2. 業種別 需給ギャップ分析（Excel数式・自動判定・棒グラフ付）');
  const gapHeaderRow = r3;
  r3 = styleTableHeaderRow(ws3, r3, [
    '業種', '求職者需要（名）', '募集中求人枠（枠）', 'ギャップ（需要−供給）', '求人充足率', '判定', '', '', '推奨アクション',
  ]);
  const gapStart = r3;
  const gapRows = candidateTrends.supplyDemandGaps;
  gapRows.forEach((g, i) => {
    const row = ws3.getRow(r3);
    row.getCell(1).value = g.industry;
    row.getCell(2).value = g.candidateDemand;
    row.getCell(3).value = g.openKyujinSlots;
    row.getCell(4).value = { formula: `B${r3}-C${r3}` };
    row.getCell(5).value = { formula: `IF(B${r3}=0,IF(C${r3}>0,1,0),C${r3}/B${r3})` };
    row.getCell(6).value = {
      formula: `IF(B${r3}-C${r3}>=3,"🔴 求人不足（開拓優先）",IF(B${r3}-C${r3}>0,"🟡 やや不足",IF(C${r3}-B${r3}>=3,"🔵 求職者不足（集客強化）","🟢 均衡")))`,
    };
    const actionText =
      g.candidateDemand - g.openKyujinSlots >= 3
        ? '営業部へ新規求人開拓を優先依頼'
        : g.candidateDemand > g.openKyujinSlots
        ? '条件緩和・追加枠の確認'
        : g.openKyujinSlots - g.candidateDemand >= 3
        ? 'FB広告・紹介で集客強化'
        : '現行バランス維持';
    row.getCell(9).value = actionText;
    row.getCell(2).numFmt = '#,##0';
    row.getCell(3).numFmt = '#,##0';
    row.getCell(4).numFmt = '+0;-0;0';
    row.getCell(5).numFmt = '0.0%';
    applyDataRowStyle(row, 9, i % 2 === 1, ['left', 'right', 'right', 'right', 'right', 'center', 'center', 'center', 'left']);

    // Visual status highlight on 判定 cell
    const diff = g.candidateDemand - g.openKyujinSlots;
    const judgeCell = row.getCell(6);
    if (diff >= 3) {
      judgeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_ROSE_BG } };
      judgeCell.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_ROSE_TEXT } };
    } else if (diff > 0) {
      judgeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_AMBER_BG } };
      judgeCell.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_AMBER_TEXT } };
    } else if (diff <= -3) {
      judgeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_SKY_BG } };
      judgeCell.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_SKY_TEXT } };
    } else {
      judgeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_GREEN_BG } };
      judgeCell.font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_GREEN_TEXT } };
    }
    row.height = 20;
    r3++;
  });
  const gapEnd = r3 - 1;
  if (gapRows.length > 0) {
    const gapTot = ws3.getRow(r3);
    gapTot.getCell(1).value = '合計';
    gapTot.getCell(2).value = { formula: `SUM(B${gapStart}:B${gapEnd})` };
    gapTot.getCell(3).value = { formula: `SUM(C${gapStart}:C${gapEnd})` };
    gapTot.getCell(4).value = { formula: `B${r3}-C${r3}` };
    gapTot.getCell(5).value = { formula: `IF(B${r3}=0,0,C${r3}/B${r3})` };
    gapTot.getCell(2).numFmt = '#,##0';
    gapTot.getCell(3).numFmt = '#,##0';
    gapTot.getCell(4).numFmt = '+0;-0;0';
    gapTot.getCell(5).numFmt = '0.0%';
    applyTotalRowStyle(gapTot, 9, ['left', 'right', 'right', 'right', 'right', 'center', 'center', 'center', 'left']);
    r3++;
  }

  // Reserve space for native clustered bar chart right below the Supply/Demand table
  const chartTopRow0 = r3; // 0-indexed row right after total row
  const chartBottomRow0 = chartTopRow0 + 18;
  r3 = chartBottomRow0 + 2;

  // 3C: 求人案件一覧明細
  r3 = addSectionHeader(ws3, r3, 9, `3. 企業・拠点別 求人一覧明細（全${flatSlots.length}枠）`);
  r3 = styleTableHeaderRow(ws3, r3, [
    '企業名', '業種', 'エリア', '募集状況', '給与', '賞与', '寮・住居支援', '日本語要件', '休日・特記事項',
  ]);
  flatSlots.forEach(({ company, slot, canonInd }, i) => {
    const row = ws3.getRow(r3);
    const note = [slot.holidays ? `休日:${slot.holidays}` : '', slot.specialBenefits || '', slot.overtimeHours ? `残業:${slot.overtimeHours}` : '']
      .filter(Boolean)
      .join(' / ');
    row.getCell(1).value = company.companyName || '';
    row.getCell(2).value = canonInd;
    row.getCell(3).value = slot.area || '';
    row.getCell(4).value = slot.recruitmentStatus || company.recruitmentStatus || '募集中';
    row.getCell(5).value = slot.salary || slot.hourlyWage || '';
    row.getCell(6).value = slot.bonus || '';
    row.getCell(7).value = slot.housingSupport || '';
    row.getCell(8).value = slot.minJlpt || '';
    row.getCell(9).value = note;
    applyDataRowStyle(row, 9, i % 2 === 1, ['left', 'left', 'left', 'center', 'left', 'center', 'left', 'center', 'left'], true);
    row.height = estimateRowHeight([company.companyName || '', slot.area || '', note], [ws3Cols[0], ws3Cols[2], ws3Cols[8]], 19);
    r3++;
  });

  // ==========================================================================
  // SHEET 4: 04_要件緩和シミュレーション
  // ==========================================================================
  const ws4Cols = [22, 12, 12, 12, 14, 13, 14, 14, 13, 12, 13, 42];
  const ws4 = wb.addWorksheet('04_要件緩和シミュレーション', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  ws4.columns = ws4Cols.map((width) => ({ width }));
  configurePrintLandscape(ws4);

  let r4 = addSheetBanner(
    ws4,
    12,
    '特定技能CRM 総合分析レポート — 04_要件緩和シミュレーション（N2除外・国籍制限解除）',
    `出力日: ${todayYmd} ｜ 対象求職者母数: ${allCandidates.length}名（募集中求人と業種別実数照合）`
  );

  r4 = addSectionHeader(ws4, r4, 12, '1. 業種別 要件緩和シミュレーション結果（実数試算）');
  r4 = styleTableHeaderRow(ws4, r4, [
    '業種', '需要（名）', '稼働母数（名）', '募集中枠', '現行実マッチ', 'N2除外（名）',
    '国籍制限除外', '緩和後マッチ', '拡大人数（数式）', '拡大倍率', '平均適合スコア', '主な課題・ボトルネック',
  ]);
  const simStart = r4;
  industryEigyoReport.industries.forEach((ind, i) => {
    const row = ws4.getRow(r4);
    row.getCell(1).value = ind.industry;
    row.getCell(2).value = ind.demandCount;
    row.getCell(3).value = ind.activePoolCount;
    row.getCell(4).value = ind.openSlots;
    row.getCell(5).value = ind.matchedExactCount;
    row.getCell(6).value = ind.excludedByN2Count;
    row.getCell(7).value = ind.excludedByNatCount;
    row.getCell(8).value = ind.relaxedMatchCount;
    row.getCell(9).value = { formula: `H${r4}-E${r4}` };
    row.getCell(10).value = { formula: `IF(E${r4}=0,IF(H${r4}>0,"新規発生","-"),H${r4}/E${r4})` };
    row.getCell(11).value = ind.avgScore;
    row.getCell(12).value = ind.bottleneckSummaryJa || '大きな課題なし';
    for (const c of [2, 3, 4, 5, 6, 7, 8, 9, 11]) row.getCell(c).numFmt = '#,##0';
    row.getCell(9).numFmt = '+0;-0;0';
    row.getCell(10).numFmt = '0.0"倍"';
    applyDataRowStyle(row, 12, i % 2 === 1, ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'center', 'right', 'left'], true);
    if (ind.relaxedMatchCount > ind.matchedExactCount) {
      row.getCell(9).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_AMBER_BG } };
      row.getCell(9).font = { name: FONT_NAME, size: 9.5, bold: true, color: { argb: C_AMBER_TEXT } };
    }
    row.height = estimateRowHeight([ind.bottleneckSummaryJa], [ws4Cols[11]], 20);
    r4++;
  });
  if (industryEigyoReport.industries.length > 0) {
    const simEnd = r4 - 1;
    const simTot = ws4.getRow(r4);
    simTot.getCell(1).value = '合計';
    for (const c of [2, 3, 4, 5, 6, 7, 8, 9]) {
      const col = colLetter(c);
      simTot.getCell(c).value = { formula: `SUM(${col}${simStart}:${col}${simEnd})` };
      simTot.getCell(c).numFmt = c === 9 ? '+0;-0;0' : '#,##0';
    }
    simTot.getCell(10).value = { formula: `IF(E${r4}=0,"-",H${r4}/E${r4})` };
    simTot.getCell(10).numFmt = '0.0"倍"';
    simTot.getCell(11).value = { formula: `AVERAGE(K${simStart}:K${simEnd})` };
    simTot.getCell(11).numFmt = '0.0';
    applyTotalRowStyle(simTot, 12, ['left', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'right', 'center', 'right', 'left']);
    r4++;
  }
  r4 += 1;

  // 4B: 対象案件別 要件・ボトルネック・緩和提案メモ
  r4 = addSectionHeader(ws4, r4, 12, '2. 対象案件別 ボトルネック・要件緩和メモ（募集中求人）');
  r4 = styleTableHeaderRow(ws4, r4, [
    '企業名', '業種', 'エリア', 'ランク', 'スコア', '日本語要件', '国籍制限', '寮・住居支援',
    '給与', '休日', 'ボトルネック', '要件緩和・改善提案メモ',
  ]);
  const openSlots = flatSlots.filter((x) => x.slot.recruitmentStatus !== '募集終了');
  openSlots.forEach(({ company, slot, canonInd }, i) => {
    const bench = evaluateKyujinMarketBenchmark(company, slot);
    const natRes = detectKyujinNationalityRestriction(company, slot);
    const bnLabels = bench.bottlenecks.map((k) => KYUJIN_BOTTLENECK_META[k]?.labelJa || k).join(' / ');
    const memoParts: string[] = [];
    if (/N2|N1/i.test(String(slot.minJlpt || ''))) {
      memoParts.push('日本語要件をN3〜N4程度へ緩和することで母数拡大可');
    }
    if (natRes.hasRestriction) {
      memoParts.push(natRes.barrierTextJa || '国籍制限の緩和（多国籍受入可）を検討');
    }
    bench.metrics
      .filter((m) => m.status === 'fail' || m.status === 'warn')
      .forEach((m) => {
        if (m.noteJa && !memoParts.includes(m.noteJa)) memoParts.push(m.noteJa);
      });
    const natText = natRes.hasRestriction
      ? natRes.onlyNationalities.length > 0
        ? `${natRes.onlyNationalities.join('・')}のみ`
        : natRes.excludedNationalities.length > 0
        ? `${natRes.excludedNationalities.join('・')}NG`
        : '国籍制限あり'
      : '国籍不問';
    const memoText = memoParts.join(' ／ ') || '標準条件（大きな障壁なし）';
    const row = ws4.getRow(r4);
    row.getCell(1).value = company.companyName || '';
    row.getCell(2).value = canonInd;
    row.getCell(3).value = slot.area || '';
    row.getCell(4).value = bench.rank;
    row.getCell(5).value = bench.score;
    row.getCell(6).value = slot.minJlpt || '指定なし';
    row.getCell(7).value = natText;
    row.getCell(8).value = slot.housingSupport || '';
    row.getCell(9).value = slot.salary || slot.hourlyWage || '';
    row.getCell(10).value = slot.holidays || '';
    row.getCell(11).value = bnLabels || 'なし';
    row.getCell(12).value = memoText;
    row.getCell(5).numFmt = '#,##0';
    applyDataRowStyle(row, 12, i % 2 === 1, ['left', 'left', 'left', 'center', 'right', 'center', 'center', 'left', 'left', 'left', 'left', 'left'], true);
    if (natRes.hasRestriction) {
      row.getCell(7).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_ROSE_BG } };
      row.getCell(7).font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_ROSE_TEXT } };
    }
    row.height = estimateRowHeight([company.companyName || '', bnLabels, memoText], [ws4Cols[0], ws4Cols[10], ws4Cols[11]], 20);
    r4++;
  });

  // ==========================================================================
  // SHEET 5: 05_退職者・離職率分析
  // ==========================================================================
  const ws5Cols = [8, 28, 13, 12, 13, 14, 14, 13, 24, 22, 34];
  const ws5 = wb.addWorksheet('05_退職者・離職率分析', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  ws5.columns = ws5Cols.map((width) => ({ width }));
  configurePrintLandscape(ws5);

  const resigTotal = periodResignations.length;
  const resigDone = periodResignations.filter((x) => x.paperworkStatus === 'Hoàn tất').length;
  const resigConv = periodResignations.filter((x) => Boolean(x.convertedCandidateId)).length;

  let r5 = addSheetBanner(
    ws5,
    11,
    '特定技能CRM 総合分析レポート — 05_退職者・離職率分析',
    `出力日: ${todayYmd} ｜ 集計期間: ${periodRange.labelJa} ｜ 退職者総数: ${resigTotal}名 ｜ 手続完了: ${resigDone}名 ｜ 求職者転換: ${resigConv}名 ｜ 期限アラート: ${resignationAlerts.length}件`
  );

  // 5A: 月別退職者推移
  const resigMonthMap: Record<string, number> = {};
  const resigPrevCompMap: Record<string, number> = {};
  periodResignations.forEach((rec) => {
    const ym = /^\d{4}-\d{2}/.test(String(rec.resignationDate || ''))
      ? String(rec.resignationDate).slice(0, 7)
      : '退職日未定';
    resigMonthMap[ym] = (resigMonthMap[ym] || 0) + 1;
    const compLabel = getResignationCompanyLabel(rec.previousCompany, 'jp') || '企業未設定';
    resigPrevCompMap[compLabel] = (resigPrevCompMap[compLabel] || 0) + 1;
  });
  const resigMonthRows = Object.entries(resigMonthMap).sort((a, b) => b[0].localeCompare(a[0]));
  const resigPrevCompRows = Object.entries(resigPrevCompMap).sort((a, b) => b[1] - a[1]);

  r5 = addSectionHeader(ws5, r5, 11, '1. 月別 退職者推移 ＆ 退職元企業別集計');
  r5 = styleTableHeaderRow(ws5, r5, [
    'No', '対象月', '退職者数', '構成比', '', '退職元企業', '退職者数', '構成比', '', '', '',
  ]);
  const rmStart = r5;
  const maxRM = Math.max(1, resigMonthRows.length, resigPrevCompRows.length);
  const rmEnd = rmStart + Math.max(1, resigMonthRows.length) - 1;
  const rcEnd = rmStart + Math.max(1, resigPrevCompRows.length) - 1;
  for (let i = 0; i < maxRM; i++) {
    const row = ws5.getRow(r5);
    row.getCell(1).value = i + 1;
    if (i < resigMonthRows.length) {
      row.getCell(2).value = resigMonthRows[i][0];
      row.getCell(3).value = resigMonthRows[i][1];
      row.getCell(3).numFmt = '#,##0';
      row.getCell(4).value = {
        formula: `IF(SUM($C$${rmStart}:$C$${rmEnd})=0,0,C${r5}/SUM($C$${rmStart}:$C$${rmEnd}))`,
      };
      row.getCell(4).numFmt = '0.0%';
    }
    if (i < resigPrevCompRows.length) {
      row.getCell(6).value = resigPrevCompRows[i][0];
      row.getCell(7).value = resigPrevCompRows[i][1];
      row.getCell(7).numFmt = '#,##0';
      row.getCell(8).value = {
        formula: `IF(SUM($G$${rmStart}:$G$${rcEnd})=0,0,G${r5}/SUM($G$${rmStart}:$G$${rcEnd}))`,
      };
      row.getCell(8).numFmt = '0.0%';
    }
    applyDataRowStyle(row, 11, i % 2 === 1, ['center', 'center', 'right', 'right', 'center', 'left', 'right', 'right', 'left', 'left', 'left']);
    row.height = 19;
    r5++;
  }
  const rmTot = ws5.getRow(r5);
  rmTot.getCell(2).value = '月別合計';
  rmTot.getCell(3).value = { formula: `SUM(C${rmStart}:C${rmEnd})` };
  rmTot.getCell(3).numFmt = '#,##0';
  rmTot.getCell(4).value = { formula: `SUM(D${rmStart}:D${rmEnd})` };
  rmTot.getCell(4).numFmt = '0.0%';
  rmTot.getCell(6).value = '元企業別合計';
  rmTot.getCell(7).value = { formula: `SUM(G${rmStart}:G${rcEnd})` };
  rmTot.getCell(7).numFmt = '#,##0';
  rmTot.getCell(8).value = { formula: `SUM(H${rmStart}:H${rcEnd})` };
  rmTot.getCell(8).numFmt = '0.0%';
  applyTotalRowStyle(rmTot, 11, ['center', 'center', 'right', 'right', 'center', 'left', 'right', 'right']);
  r5 += 2;

  // 5B: 受入企業別 離職率ランキング
  r5 = addSectionHeader(ws5, r5, 11, '2. 受入企業別 離職率ランキング（離職率25%以上ハイライト）');
  r5 = styleTableHeaderRow(ws5, r5, [
    '順位', '受入企業名', '支援中（名）', '内定（名）', '退職者数（名）', '6ヶ月未満早期',
    '総在籍母数', '離職率（数式）', '主な退職理由', '警戒判定（数式）', '対象退職者メモ',
  ]);
  companyTurnoverRanking.forEach((item, i) => {
    const row = ws5.getRow(r5);
    const resignedNames = item.resignedMembers
      .map((m) => `${m.fullName}${m.endDate ? `(${m.endDate})` : ''}`)
      .join('、');
    row.getCell(1).value = i + 1;
    row.getCell(2).value = item.companyName;
    row.getCell(3).value = item.activeSupportedCount;
    row.getCell(4).value = item.naiteiCount;
    row.getCell(5).value = item.resignationCount;
    row.getCell(6).value = item.earlyTurnoverCount;
    row.getCell(7).value = item.totalRoster;
    row.getCell(8).value = { formula: `IF(G${r5}=0,0,E${r5}/G${r5})` };
    row.getCell(9).value = item.topReasonJa || '未分類';
    row.getCell(10).value = {
      formula: `IF(AND(G${r5}>=3,H${r5}>=0.25),"🔴 要注意（25%以上）",IF(H${r5}>=0.25,"🟡 経過観察","🟢 安定"))`,
    };
    row.getCell(11).value = resignedNames || '—';
    for (const c of [3, 4, 5, 6, 7]) row.getCell(c).numFmt = '#,##0';
    row.getCell(8).numFmt = '0.0%';
    applyDataRowStyle(row, 11, i % 2 === 1, ['center', 'left', 'right', 'right', 'right', 'right', 'right', 'right', 'left', 'center', 'left'], true);
    if (item.isHighAlertWatch) {
      row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_ROSE_BG } };
      row.getCell(10).font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_ROSE_TEXT } };
    } else if (item.isHighTurnover) {
      row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_AMBER_BG } };
      row.getCell(10).font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_AMBER_TEXT } };
    }
    row.height = estimateRowHeight([item.companyName, resignedNames], [ws5Cols[1], ws5Cols[10]], 20);
    r5++;
  });
  r5 += 1;

  // 5C: 退職者個別明細
  r5 = addSectionHeader(ws5, r5, 11, `3. 退職者個別データ明細（${resigTotal}名）`);
  r5 = styleTableHeaderRow(ws5, r5, [
    'No', '氏名', '国籍', '性別', '元企業', '分野', '入社日', '退職日', '提出期限', '手続状況', 'メモ・終了事由',
  ]);
  periodResignations.forEach((rec, i) => {
    const row = ws5.getRow(r5);
    const memo = [rec.resignationReasonCode || '', rec.rcMemo || '', rec.handoverNotes || '']
      .filter(Boolean)
      .join(' / ');
    row.getCell(1).value = i + 1;
    row.getCell(2).value = rec.fullName || '';
    row.getCell(3).value = normalizeResignationNationality(rec.nationality);
    row.getCell(4).value = rec.gender || '';
    row.getCell(5).value = getResignationCompanyLabel(rec.previousCompany, 'jp') || '';
    row.getCell(6).value = rec.industry || '';
    row.getCell(7).value = rec.joinDate || '';
    row.getCell(8).value = rec.resignationDate || '';
    row.getCell(9).value = rec.paperworkDeadline || '';
    row.getCell(10).value = rec.paperworkStatus || '';
    row.getCell(11).value = memo;
    applyDataRowStyle(row, 11, i % 2 === 1, ['center', 'left', 'left', 'center', 'left', 'left', 'center', 'center', 'center', 'center', 'left'], true);
    row.height = estimateRowHeight([rec.fullName || '', memo], [ws5Cols[1], ws5Cols[10]], 19);
    r5++;
  });

  // ==========================================================================
  // SHEET 6: 06_辞退・リードタイム・フリー
  // ==========================================================================
  const ws6Cols = [7, 13, 22, 13, 18, 16, 18, 18, 16, 13, 10, 12, 11, 24, 24, 34];
  const ws6 = wb.addWorksheet('06_辞退・リードタイム・フリー', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  ws6.columns = ws6Cols.map((width) => ({ width }));
  configurePrintLandscape(ws6);

  let r6 = addSheetBanner(
    ws6,
    16,
    '特定技能CRM 総合分析レポート — 06_辞退理由・リードタイム・フリー人材一覧',
    `出力日: ${todayYmd} ｜ 辞退・離脱計: ${declineAndLeadTime.totalDeclineCases}件 ｜ 全体平均面接調整日数: ${declineAndLeadTime.overallAvgLeadDays}日 ｜ 7日超遅延企業: ${declineAndLeadTime.alertOver7DaysCompaniesCount}社 ｜ フリー人材: ${freeSummary.totalCount}名`
  );

  // 6A: 辞退理由内訳
  r6 = addSectionHeader(ws6, r6, 16, '1. 辞退・離脱理由内訳');
  r6 = styleTableHeaderRow(ws6, r6, [
    'No', '辞退・離脱理由', '', '件数', '構成比（数式）', '', '比較区分', '対象数', '平均待機日数', '面接済', '辞退・他社決定', '辞退率', '', '', '', '',
  ]);
  const drStart = r6;
  const fj = declineAndLeadTime.freeJinzaiComparison.freeJinzai;
  const dn = declineAndLeadTime.freeJinzaiComparison.directNomination;
  const compareRows: Array<[string, number, number, number, number, number]> = [
    ['🌟 フリー人材', fj.totalCount, fj.avgWaitDays, fj.interviewedCount, fj.declineOrOtherCount, fj.declineOrOtherRatePct / 100],
    ['🏢 企業指定推薦', dn.totalCount, dn.avgWaitDays, dn.interviewedCount, dn.declineOrOtherCount, dn.declineOrOtherRatePct / 100],
  ];
  const maxDR = Math.max(declineAndLeadTime.reasonStats.length, compareRows.length);
  const drEnd = drStart + Math.max(1, declineAndLeadTime.reasonStats.length) - 1;
  for (let i = 0; i < maxDR; i++) {
    const row = ws6.getRow(r6);
    const rs = declineAndLeadTime.reasonStats[i];
    const cr = compareRows[i];
    row.getCell(1).value = i + 1;
    if (rs) {
      row.getCell(2).value = rs.labelJa;
      row.getCell(4).value = rs.count;
      row.getCell(4).numFmt = '#,##0';
      row.getCell(5).value = {
        formula: `IF(SUM($D$${drStart}:$D$${drEnd})=0,0,D${r6}/SUM($D$${drStart}:$D$${drEnd}))`,
      };
      row.getCell(5).numFmt = '0.0%';
    }
    if (cr) {
      row.getCell(7).value = cr[0];
      row.getCell(8).value = cr[1];
      row.getCell(9).value = cr[2];
      row.getCell(10).value = cr[3];
      row.getCell(11).value = cr[4];
      row.getCell(12).value = cr[5];
      row.getCell(8).numFmt = '#,##0';
      row.getCell(9).numFmt = '0.0"日"';
      row.getCell(10).numFmt = '#,##0';
      row.getCell(11).numFmt = '#,##0';
      row.getCell(12).numFmt = '0.0%';
    }
    applyDataRowStyle(row, 16, i % 2 === 1, ['center', 'left', 'left', 'right', 'right', 'center', 'left', 'right', 'right', 'right', 'right', 'right']);
    row.height = 19;
    r6++;
  }
  r6 += 1;

  // 6B: 企業別 面接調整リードタイム（平均調整日数）
  r6 = addSectionHeader(ws6, r6, 16, '2. 企業別 平均面接調整日数（リードタイム）ランキング');
  r6 = styleTableHeaderRow(ws6, r6, [
    '順位', '企業名', '', 'サンプル数', '面接実施済', '待機中', '7日以上遅延', '平均調整日数', '最大調整日数', '遅延判定（数式）', '', '', '', '', '', '',
  ]);
  declineAndLeadTime.companyLeadTimes.forEach((lt, i) => {
    const row = ws6.getRow(r6);
    row.getCell(1).value = i + 1;
    row.getCell(2).value = lt.companyName;
    row.getCell(4).value = lt.sampleCount;
    row.getCell(5).value = lt.interviewedCount;
    row.getCell(6).value = lt.stillWaitingCount;
    row.getCell(7).value = lt.longWait7PlusCount;
    row.getCell(8).value = lt.avgLeadDays;
    row.getCell(9).value = lt.maxLeadDays;
    row.getCell(10).value = { formula: `IF(H${r6}>=7,"🔴 7日超アラート","🟢 正常")` };
    for (const c of [4, 5, 6, 7]) row.getCell(c).numFmt = '#,##0';
    row.getCell(8).numFmt = '0.0"日"';
    row.getCell(9).numFmt = '0"日"';
    applyDataRowStyle(row, 16, i % 2 === 1, ['center', 'left', 'left', 'right', 'right', 'right', 'right', 'right', 'right', 'center']);
    if (lt.isOver7DaysAlert) {
      row.getCell(10).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_ROSE_BG } };
      row.getCell(10).font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_ROSE_TEXT } };
    }
    row.height = 19;
    r6++;
  });
  r6 += 1;

  // 6C: フリー人材一覧
  r6 = addSectionHeader(ws6, r6, 16, `3. フリー人材一覧（${freeRows.length}名 · 再提案 ${freeSummary.reproposalCount} / 営業開拓 ${freeSummary.eigyoKaitakuCount} / 催促超過 ${freeSummary.overdueFollowUpCount}）`);
  r6 = styleTableHeaderRow(ws6, r6, [
    'No', '管理番号', '氏名', '国籍', 'JLPT', '希望地域', '区分', '経路・タグ', '進捗ステータス',
    '提案日', '催促回数', '最終催促日', '経過日数', '不足項目', 'マッチング課題', '案内・最新メモ',
  ]);
  freeRows.forEach((fr, i) => {
    const row = ws6.getRow(r6);
    const memo = [fr.guidanceMemo, fr.latestMemo].filter(Boolean).join(' / ');
    const vals = [
      i + 1,
      fr.kintoneId || '',
      fr.name || '',
      fr.nationality || '',
      fr.jlpt || '',
      fr.desiredArea || '',
      fr.streamLabel || '',
      [fr.sourceBadgeLabel, fr.tag].filter(Boolean).join(' / '),
      fr.progressStatus || '',
      fr.proposalDate || '',
      fr.followUpCount,
      fr.lastFollowUpDate || '',
      fr.daysSinceLastFollowUp ?? '',
      fr.missingLabels || '',
      fr.matchIssueLabel || '',
      memo,
    ];
    vals.forEach((v, idx) => {
      row.getCell(idx + 1).value = v;
    });
    row.getCell(11).numFmt = '#,##0';
    if (typeof fr.daysSinceLastFollowUp === 'number') row.getCell(13).numFmt = '0"日"';
    applyDataRowStyle(
      row,
      16,
      i % 2 === 1,
      ['center', 'center', 'left', 'left', 'left', 'left', 'center', 'left', 'left', 'center', 'right', 'center', 'right', 'left', 'left', 'left'],
      true
    );
    row.height = estimateRowHeight([fr.missingLabels, fr.matchIssueLabel, memo], [ws6Cols[13], ws6Cols[14], ws6Cols[15]], 20);
    r6++;
  });

  // ==========================================================================
  // SHEET 7: 07_営業共有・アラート
  // ==========================================================================
  const ws7Cols = [16, 22, 22, 13, 13, 12, 16, 52];
  const ws7 = wb.addWorksheet('07_営業共有・アラート', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });
  ws7.columns = ws7Cols.map((width) => ({ width }));
  configurePrintLandscape(ws7);

  let r7 = addSheetBanner(
    ws7,
    8,
    '特定技能CRM 総合分析レポート — 07_営業共有・アラート（求人開拓依頼文・期限/遅延/情報不足）',
    `出力日: ${todayYmd} ｜ 対象期間: ${periodRange.labelJa} ｜ 書類期限アラート: ${resignationAlerts.length + contractChangeAlerts.length}件 ｜ 遅延企業: ${declineAndLeadTime.alertOver7DaysCompaniesCount}社`
  );

  // 7A: 営業部向け求人開拓依頼文
  const shortageGaps = candidateTrends.supplyDemandGaps.filter(
    (g) => g.status === 'need_more_jobs' || g.candidateDemand > g.openKyujinSlots
  );
  const gapTargets = shortageGaps.length > 0 ? shortageGaps : candidateTrends.supplyDemandGaps.slice(0, 4);
  const fbPersonalPct =
    periodCandidates.length > 0
      ? Math.round((periodCandidates.filter((c) => c.channel === 'personal').length / periodCandidates.length) * 100)
      : 0;

  r7 = addSectionHeader(ws7, r7, 8, '1. 営業部向け 求人開拓依頼文（業種別・標準版／4行短縮版）');
  r7 = styleTableHeaderRow(ws7, r7, [
    '業種', '需要（名）', '求人枠（枠）', '不足数（数式）', 'ステータス', 'チャネル構成', '4行短縮版（コピー用）', '標準レポート版（営業部送信文）',
  ]);
  gapTargets.forEach((g, i) => {
    const tRow = candidateTrends.industryTrends.find((it) => it.industry === g.industry);
    const stdMsg = buildShortageEigyoRequestMessage({
      gapItem: g,
      periodCandidates,
      periodRangeLabel: periodRange.labelJa,
      prevMonthCount: tRow?.prevMonthCount,
      currentMonthCount: tRow?.currentMonthCount,
      fbPersonalSharePct: fbPersonalPct,
      mode: 'standard',
    });
    const shortMsg = buildShortageEigyoRequestMessage({
      gapItem: g,
      periodCandidates,
      periodRangeLabel: periodRange.labelJa,
      prevMonthCount: tRow?.prevMonthCount,
      currentMonthCount: tRow?.currentMonthCount,
      fbPersonalSharePct: fbPersonalPct,
      mode: 'short',
    });
    const row = ws7.getRow(r7);
    row.getCell(1).value = g.industry;
    row.getCell(2).value = g.candidateDemand;
    row.getCell(3).value = g.openKyujinSlots;
    row.getCell(4).value = { formula: `MAX(0,B${r7}-C${r7})` };
    row.getCell(5).value = g.candidateDemand > g.openKyujinSlots ? '求人不足' : '均衡/充足';
    row.getCell(6).value = `FB個人 ${fbPersonalPct}%`;
    row.getCell(7).value = shortMsg;
    row.getCell(8).value = stdMsg;
    row.getCell(2).numFmt = '#,##0';
    row.getCell(3).numFmt = '#,##0';
    row.getCell(4).numFmt = '#,##0';
    applyDataRowStyle(row, 8, i % 2 === 1, ['left', 'right', 'right', 'right', 'center', 'center', 'left', 'left'], true);
    row.height = estimateRowHeight([shortMsg, stdMsg], [ws7Cols[6], ws7Cols[7]], 60);
    r7++;
  });
  if (industryEigyoReport.fullCopyTextJa) {
    ws7.mergeCells(`A${r7}:H${r7}`);
    const fullCell = ws7.getCell(`A${r7}`);
    fullCell.value = `【全業種まとめ 営業部共有用レポート全文】\n${industryEigyoReport.fullCopyTextJa}`;
    fullCell.font = { name: FONT_NAME, size: 9, color: { argb: C_NAVY } };
    fullCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_INDIGO_BG } };
    fullCell.border = CELL_BORDER;
    fullCell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
    ws7.getRow(r7).height = estimateRowHeight(
      [String(fullCell.value)],
      [ws7Cols.reduce((a, b) => a + b, 0)],
      80
    );
    r7++;
  }
  r7 += 1;

  // 7B: 書類提出期限アラート（退職者＋契約変更）
  const combinedDeadlineAlerts = [...resignationAlerts, ...contractChangeAlerts];
  r7 = addSectionHeader(ws7, r7, 8, `2. 期限アラート（退職者・契約変更届出 期限接近/超過：${combinedDeadlineAlerts.length}件）`, 'FF9F1239');
  r7 = styleTableHeaderRow(ws7, r7, [
    '種別', '氏名', '企業名', '退職/変更日', '書類提出期限', '残日数', '緊急度', '手続状況・備考',
  ], C_ROSE_BG);
  if (combinedDeadlineAlerts.length === 0) {
    const row = ws7.getRow(r7);
    row.getCell(1).value = '該当アラートなし';
    applyDataRowStyle(row, 8, false);
    r7++;
  } else {
    combinedDeadlineAlerts.forEach((al, i) => {
      const row = ws7.getRow(r7);
      row.getCell(1).value = al.category;
      row.getCell(2).value = al.fullName;
      row.getCell(3).value = al.companyName;
      row.getCell(4).value = al.eventDate;
      row.getCell(5).value = al.paperworkDeadline;
      row.getCell(6).value = al.daysLeft ?? '';
      if (typeof al.daysLeft === 'number') row.getCell(6).numFmt = '0"日"';
      row.getCell(7).value = al.urgency;
      row.getCell(8).value = [al.status, al.note].filter(Boolean).join(' / ');
      applyDataRowStyle(row, 8, i % 2 === 1, ['center', 'left', 'left', 'center', 'center', 'right', 'center', 'left'], true);
      if (al.daysLeft !== null && al.daysLeft < 0) {
        row.getCell(7).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_ROSE_BG } };
        row.getCell(7).font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_ROSE_TEXT } };
      } else if (al.daysLeft !== null && al.daysLeft <= 3) {
        row.getCell(7).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: C_AMBER_BG } };
        row.getCell(7).font = { name: FONT_NAME, size: 9, bold: true, color: { argb: C_AMBER_TEXT } };
      }
      row.height = 19;
      r7++;
    });
  }
  r7 += 1;

  // 7C: 遅延アラート（面接調整7日超企業）
  const delayedCompanies = declineAndLeadTime.companyLeadTimes.filter(
    (lt) => lt.isOver7DaysAlert || lt.longWait7PlusCount > 0
  );
  r7 = addSectionHeader(ws7, r7, 8, `3. 遅延アラート（面接調整 7日以上遅延企業：${delayedCompanies.length}社）`, 'FF92400E');
  r7 = styleTableHeaderRow(ws7, r7, [
    '区分', '企業名', 'サンプル数', '面接済', '待機中', '7日超件数', '平均調整日数', '対応メモ（催促推奨）',
  ], C_AMBER_BG);
  if (delayedCompanies.length === 0) {
    const row = ws7.getRow(r7);
    row.getCell(1).value = '該当遅延企業なし';
    applyDataRowStyle(row, 8, false);
    r7++;
  } else {
    delayedCompanies.forEach((lt, i) => {
      const row = ws7.getRow(r7);
      row.getCell(1).value = lt.isOver7DaysAlert ? '🔴 要催促' : '🟡 注意';
      row.getCell(2).value = lt.companyName;
      row.getCell(3).value = lt.sampleCount;
      row.getCell(4).value = lt.interviewedCount;
      row.getCell(5).value = lt.stillWaitingCount;
      row.getCell(6).value = lt.longWait7PlusCount;
      row.getCell(7).value = lt.avgLeadDays;
      row.getCell(7).numFmt = '0.0"日"';
      row.getCell(8).value = `最大待機 ${lt.maxLeadDays}日。営業担当経由で面接日程の早期回答を催促推奨。`;
      applyDataRowStyle(row, 8, i % 2 === 1, ['center', 'left', 'right', 'right', 'right', 'right', 'right', 'left'], true);
      row.height = 19;
      r7++;
    });
  }
  r7 += 1;

  // 7D: 情報不足アラート（未クローズ候補者）
  const missingInfoAlerts = periodCandidates
    .filter((c) => !CLOSED_CANDIDATE_STATUS_RX.test(String(c.progressStatus || '').trim()))
    .map((c) => ({ candidate: c, missing: getMissingInfoForCandidate(c) }))
    .filter((x) => x.missing.length > 0)
    .sort((a, b) => b.missing.length - a.missing.length);

  r7 = addSectionHeader(ws7, r7, 8, `4. 情報不足アラート（未クローズ求職者の不足項目一覧：${missingInfoAlerts.length}名）`, 'FF334155');
  r7 = styleTableHeaderRow(ws7, r7, [
    'チャネル', '氏名', '進捗ステータス', '国籍', '日本語レベル', '不足件数', '最終連絡日', '不足項目一覧・要確認メモ',
  ]);
  missingInfoAlerts.forEach(({ candidate: c, missing }, i) => {
    const row = ws7.getRow(r7);
    const missingText = missing.map((m) => m.ja).join('、');
    row.getCell(1).value = channelDisplayJa(c);
    row.getCell(2).value = c.name || c.fbName || '';
    row.getCell(3).value = c.progressStatus || '';
    row.getCell(4).value = c.nationality || '未設定';
    row.getCell(5).value = normalizeJlptBucket(c.jlpt);
    row.getCell(6).value = missing.length;
    row.getCell(6).numFmt = '#,##0';
    row.getCell(7).value = c.lastContactDate || '';
    row.getCell(8).value = missingText;
    applyDataRowStyle(row, 8, i % 2 === 1, ['left', 'left', 'left', 'left', 'left', 'right', 'center', 'left'], true);
    row.height = estimateRowHeight([missingText], [ws7Cols[7]], 19);
    r7++;
  });

  // Generate raw ExcelJS buffer and inject native OOXML bar chart on Sheet 03
  const rawBuffer = new Uint8Array(await wb.xlsx.writeBuffer());
  const chartSpec: SupplyGapChartData = {
    sheetName: '03_求人・需給ギャップ',
    headerRow: gapHeaderRow,
    dataStartRow: gapStart,
    dataEndRow: gapEnd,
    anchorTopRow0: chartTopRow0,
    anchorBottomRow0: chartBottomRow0,
    categories: gapRows.map((g) => g.industry),
    demandValues: gapRows.map((g) => g.candidateDemand),
    supplyValues: gapRows.map((g) => g.openKyujinSlots),
  };

  return await injectSupplyGapChartIntoWorkbook(rawBuffer, chartSpec);
}

export async function exportComprehensiveReportExcel(
  params: ComprehensiveReportExcelParams
): Promise<string> {
  const bytes = await buildComprehensiveReportWorkbookBuffer(params);
  const stamp = (params.todayYmd || getJstTodayYmd()).replace(/-/g, '');
  const fileName = `TokuteiCRM_総合分析レポート_${stamp}.xlsx`;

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
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  return fileName;
}
