import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  type IDocumentBody,
  type IDocumentData,
  type ITextStyle,
  TextDecoration,
  Tools,
} from '@univerjs/core';
import type {
  DocPageOrientation,
  DocSeparatorDashStyle,
  DocUnderlineStyle,
  IDocAreaRegion,
  IDocBookmark,
  IDocCalloutBlock,
  IDocCellBorderEdgeSpec,
  IDocCommentThread,
  IDocCornerBadge,
  IDocEmbedBlock,
  IDocEmbeddedBarcodeEntry,
  IDocEmbeddedChart,
  IDocEmbeddedMedicalFormulaEntry,
  IDocEmbeddedShape,
  IDocLabelBadge,
  IDocLatexFormulaSpec,
  IDocListParagraphInfo,
  IDocNoteEntry,
  IDocParagraphBorderShadingSpec,
  IDocParagraphPaginationSpec,
  IDocPrintConfig,
  IDocQuoteBlock,
  IDocSmartArtSpec,
  IDocStyledSeparatorEntry,
  IDocTableCellBorders,
  IDocTabStop,
  IDocTemplateMetadata,
} from '../types/doc-sdt';
import { inflateRawSync } from './doc-legacy-compat';
import {
  listDocCommentsFromSnapshot,
  sanitizeDocHyperlinkUrl,
} from '../utils/doc-round3-enhancements';
import {
  getDocParagraphDirection,
  getDocTableCellProperties,
  getDocTableDirection,
} from '../utils/doc-bidi-and-editing';
import {
  getDocListsFromSnapshot,
  listDocNotesFromSnapshot,
} from '../utils/doc-notes-and-lists';
import {
  getDocAreasFromSnapshot,
  getDocLabelBadgesFromSnapshot,
  getDocMainBadgeFromSnapshot,
} from '../utils/doc-areas-and-badges';
import {
  getDocEmbedBlocksFromSnapshot,
  sanitizeDocEmbedUrl,
} from '../utils/doc-cascade-and-particles';
import { UNIVER_DOC_CHART_PALETTE } from '../utils/doc-charts-and-shapes';
import {
  getColumnGroupConfigFromSnapshot,
  getDocLineNumberingFromSnapshot,
  parseParagraphBorderLine,
} from '../utils/doc-layout-and-typography';
import {
  buildQrMatrix,
  encodeCode128Bars,
  resolveBarcodeBlockPayload,
} from '../utils/doc-medical-and-blocks';
import {
  findMergedMasterInTableRows,
  listLiveSmartArts,
  normalizeSmartArtNodes,
} from '../utils/doc-smartart-and-fields';
import {
  evaluateDocTableFormulas,
  extractDocFieldInstruction,
  fillDatasetIntoDocSnapshot,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  spliceDocumentBodySpan,
} from '../utils/doc-sdt-utils';
import {
  listDocBookmarks,
  listDocCallouts,
  listDocQuotes,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  resolveTableHeaderRowCount,
} from '../utils/doc-v204-enhancements';
import { insertDocMiniSheetInSnapshot } from '../utils/doc-pro-enhancements';

export interface IDocPdfExportOptions extends Partial<IDocPrintConfig> {
  /** Optional business dataset filled prior to pagination */
  data?: Record<string, unknown>;
  /** Government Red-Header Banner (`公文红头版头`) rendered on page 1 with double red vector lines */
  redHeaderText?: string;
  /** Alias for `redHeaderText` */
  redHeaderTitle?: string;
  /** Render legal left-gutter line numbers (`1, 2, 3...`) */
  showLineNumbers?: boolean;
  /** Render tiled diagonal anti-counterfeit watermark across every page */
  watermarkText?: string;
  /** Render background image watermark data URL across every page */
  imageWatermarkDataUrl?: string;
  /** Image watermark opacity (`0..1`) */
  imageWatermarkOpacity?: number;
  /** Render cross-page vector straddle seal (`跨页骑缝章`) sliced `[i/N, (i+1)/N]` on right page edge */
  straddleSealText?: string;
  /** Optional handwritten signature PNG/JPEG/SVG data URL appended at sign-off */
  signatureImageDataUrl?: string;
  /** Render page footer with page numbers (`Page i / N`). Default: `true` */
  showPageFooter?: boolean;
  /** Pre-printed certificate mode: hides static boilerplate text while keeping filled SDT & dynamic bound values at exact layout positions */
  printFieldsOnly?: boolean;
}

interface IRgbTriplet {
  r: number;
  g: number;
  b: number;
}

export interface IPdfRasterImageAsset {
  key: string;
  pdfName: string;
  widthPx: number;
  heightPx: number;
  colorSpace: '/DeviceRGB' | '/DeviceGray' | '/DeviceCMYK';
  bitsPerComponent: number;
  filter?: '/DCTDecode';
  dataBytes: Uint8Array;
  smaskBytes?: Uint8Array;
}

interface IPdfDecodedSvgSource {
  svgText: string;
  viewBoxW: number;
  viewBoxH: number;
}

interface IPdfVectorWidget {
  medicalFormula?: IDocEmbeddedMedicalFormulaEntry;
  barcode?: {
    entry: IDocEmbeddedBarcodeEntry;
    payload: string;
  };
  latexFormula?: IDocLatexFormulaSpec;
  docChart?: IDocEmbeddedChart & { id: string };
  docShape?: IDocEmbeddedShape & { id: string };
  smartArt?: IDocSmartArtSpec & { id: string };
  labelBadge?: IDocLabelBadge;
  embedBlock?: IDocEmbedBlock;
  inlineImage?: {
    pdfImageName?: string;
    svgSource?: IPdfDecodedSvgSource;
    widthPt: number;
    heightPt: number;
  };
}

interface IPdfStyledSegment {
  text: string;
  fontSize: number;
  baseFontSize?: number;
  scriptMode?: 'super' | 'sub';
  bold: boolean;
  color: IRgbTriplet;
  bgColor?: IRgbTriplet;
  borderColor?: IRgbTriplet;
  underline?: boolean;
  underlineStyle?: DocUnderlineStyle;
  underlineColor?: IRgbTriplet;
  strikethrough?: boolean;
  isDynamicField?: boolean;
  noteRefEntry?: IDocNoteEntry;
  hyperlinkUrl?: string;
  bookmarkNames?: string[];
  fixedWidthPt?: number;
  fixedHeightPt?: number;
  vectorWidget?: IPdfVectorWidget;
}

interface IPdfWrappedToken {
  text: string;
  widthPt: number;
  fontSize: number;
  baseFontSize?: number;
  scriptMode?: 'super' | 'sub';
  bold: boolean;
  color: IRgbTriplet;
  bgColor?: IRgbTriplet;
  borderColor?: IRgbTriplet;
  underline?: boolean;
  underlineStyle?: DocUnderlineStyle;
  underlineColor?: IRgbTriplet;
  strikethrough?: boolean;
  isDynamicField?: boolean;
  noteRefEntry?: IDocNoteEntry;
  hyperlinkUrl?: string;
  bookmarkNames?: string[];
  fixedHeightPt?: number;
  vectorWidget?: IPdfVectorWidget;
}

interface IPdfWrappedLine {
  tokens: IPdfWrappedToken[];
  totalWidthPt: number;
  lineHeightPt: number;
  maxFontSize: number;
  align: 'left' | 'center' | 'right';
}

function fmtNum(n: number): string {
  return (Math.round(n * 100) / 100).toFixed(2).replace(/\.00$/, '');
}

function parseHexToPdfRgb(
  hex?: string | null | void,
  fallback: IRgbTriplet = { r: 0.06, g: 0.09, b: 0.16 }
): IRgbTriplet {
  if (!hex) return fallback;
  const clean = hex.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) {
    return {
      r: parseInt(clean.slice(0, 2), 16) / 255,
      g: parseInt(clean.slice(2, 4), 16) / 255,
      b: parseInt(clean.slice(4, 6), 16) / 255,
    };
  }
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return {
      r: parseInt(clean[0] + clean[0], 16) / 255,
      g: parseInt(clean[1] + clean[1], 16) / 255,
      b: parseInt(clean[2] + clean[2], 16) / 255,
    };
  }
  return fallback;
}

function escapePdfAsciiLiteral(str: string): string {
  return str
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)')
    .replace(/[\r\n]/g, ' ');
}

function encodeUtf16BeHexWithBom(str: string): string {
  let hex = 'FEFF';
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    hex += code.toString(16).toUpperCase().padStart(4, '0');
  }
  return `<${hex}>`;
}

function isPrintableAsciiChar(code: number): boolean {
  return code >= 0x20 && code <= 0x7e;
}

function measureCharWidthPt(ch: string, fontSize: number): number {
  const code = ch.charCodeAt(0);
  if (code >= 0x20 && code <= 0x7e) {
    if ('il.,:;!|\' '.includes(ch)) return fontSize * 0.3;
    if ('mwMW@%'.includes(ch)) return fontSize * 0.75;
    return fontSize * 0.54;
  }
  return fontSize * 1.0;
}

function measureTextWidthPt(str: string, fontSize: number): number {
  let w = 0;
  for (let i = 0; i < str.length; i++) {
    w += measureCharWidthPt(str[i], fontSize);
  }
  return w;
}

/**
 * Emits PDF 1.4 text operators switching cleanly between `/F1` | `/F2` (`/Helvetica` | `/Helvetica-Bold`)
 * for ASCII runs and `/F3` (`Type0 /STSong-Light /UniGB-UTF16-H` `<FEFF...>`) for CJK / Unicode runs.
 */
function emitPdfMixedTextOps(
  ops: string[],
  text: string,
  x: number,
  y: number,
  fontSize: number,
  bold: boolean,
  color: IRgbTriplet
): number {
  if (!text) return 0;
  ops.push(`${fmtNum(color.r)} ${fmtNum(color.g)} ${fmtNum(color.b)} rg`);

  let curX = x;
  let idx = 0;
  while (idx < text.length) {
    const isAscii = isPrintableAsciiChar(text.charCodeAt(idx));
    let end = idx + 1;
    while (end < text.length && isPrintableAsciiChar(text.charCodeAt(end)) === isAscii) {
      end++;
    }
    const chunk = text.slice(idx, end);
    const chunkW = measureTextWidthPt(chunk, fontSize);
    if (isAscii) {
      const fontName = bold ? '/F2' : '/F1';
      ops.push(
        `BT ${fontName} ${fmtNum(fontSize)} Tf ${fmtNum(curX)} ${fmtNum(y)} Td (${escapePdfAsciiLiteral(chunk)}) Tj ET`
      );
    } else {
      ops.push(
        `BT /F3 ${fmtNum(fontSize)} Tf ${fmtNum(curX)} ${fmtNum(y)} Td ${encodeUtf16BeHexWithBom(chunk)} Tj ET`
      );
    }
    curX += chunkW;
    idx = end;
  }

  return curX - x;
}

function emitBezierCirclePath(ops: string[], cx: number, cy: number, r: number): void {
  const k = 0.55228475 * r;
  ops.push(`${fmtNum(cx + r)} ${fmtNum(cy)} m`);
  ops.push(`${fmtNum(cx + r)} ${fmtNum(cy + k)} ${fmtNum(cx + k)} ${fmtNum(cy + r)} ${fmtNum(cx)} ${fmtNum(cy + r)} c`);
  ops.push(`${fmtNum(cx - k)} ${fmtNum(cy + r)} ${fmtNum(cx - r)} ${fmtNum(cy + k)} ${fmtNum(cx - r)} ${fmtNum(cy)} c`);
  ops.push(`${fmtNum(cx - r)} ${fmtNum(cy - k)} ${fmtNum(cx - k)} ${fmtNum(cy - r)} ${fmtNum(cx)} ${fmtNum(cy - r)} c`);
  ops.push(`${fmtNum(cx + k)} ${fmtNum(cy - r)} ${fmtNum(cx + r)} ${fmtNum(cy - k)} ${fmtNum(cx + r)} ${fmtNum(cy)} c`);
}

function emitFivePointStarFill(ops: string[], cx: number, cy: number, outerR: number, innerR: number): void {
  for (let i = 0; i < 10; i++) {
    const angle = Math.PI / 2 + (i * Math.PI) / 5;
    const radius = i % 2 === 0 ? outerR : innerR;
    const vx = cx + radius * Math.cos(angle);
    const vy = cy + radius * Math.sin(angle);
    ops.push(`${fmtNum(vx)} ${fmtNum(vy)} ${i === 0 ? 'm' : 'l'}`);
  }
  ops.push('h f');
}

function findBodyRunStyle(body: IDocumentBody, offset: number): ITextStyle | undefined {
  for (const run of body.textRuns ?? []) {
    if (offset >= run.st && offset < run.ed) {
      return run.ts;
    }
  }
  return undefined;
}

function emitPdfVectorWidgetOps(
  ops: string[],
  widget: IPdfVectorWidget,
  x: number,
  baselineY: number,
  widthPt: number
): void {
  const dark: IRgbTriplet = { r: 0.06, g: 0.09, b: 0.16 };
  if (widget.medicalFormula) {
    const spec = widget.medicalFormula.spec;
    const midY = baselineY + 5;
    ops.push('0.06 0.09 0.16 RG 0.9 w');
    if (spec.kind === 'dentalQuadrant') {
      const ul = String(spec.upperLeft ?? '87');
      const ur = String(spec.upperRight ?? '6');
      const ll = String(spec.lowerLeft ?? '5');
      const lr = String(spec.lowerRight ?? '4');
      const midX = x + widthPt * 0.5;
      ops.push(`${fmtNum(x + 2)} ${fmtNum(midY)} m ${fmtNum(x + widthPt - 2)} ${fmtNum(midY)} l S`);
      ops.push(`${fmtNum(midX)} ${fmtNum(midY - 12)} m ${fmtNum(midX)} ${fmtNum(midY + 13)} l S`);
      emitPdfMixedTextOps(ops, ul, Math.max(x + 2, midX - 4 - measureTextWidthPt(ul, 8.5)), midY + 3, 8.5, false, dark);
      emitPdfMixedTextOps(ops, ur, midX + 4, midY + 3, 8.5, false, dark);
      emitPdfMixedTextOps(ops, ll, Math.max(x + 2, midX - 4 - measureTextWidthPt(ll, 8.5)), midY - 10, 8.5, false, dark);
      emitPdfMixedTextOps(ops, lr, midX + 4, midY - 10, 8.5, false, dark);
    } else if (spec.kind === 'menstrualHistory') {
      const mAge = String(spec.menarcheAge ?? '14');
      const dur = String(spec.durationDays ?? '5-6');
      const cyc = String(spec.cycleDays ?? '28-30');
      const last = String(spec.lastPeriodOrMenopause ?? '');
      const leftW = measureTextWidthPt(mAge, 9.5) + 4;
      emitPdfMixedTextOps(ops, mAge, x + 2, midY - 3, 9.5, false, dark);
      const fx1 = x + leftW + 3;
      const fracW = Math.max(22, measureTextWidthPt(dur, 8), measureTextWidthPt(cyc, 8)) + 8;
      const fx2 = fx1 + fracW;
      ops.push(`${fmtNum(fx1)} ${fmtNum(midY)} m ${fmtNum(fx2)} ${fmtNum(midY)} l S`);
      emitPdfMixedTextOps(ops, dur, fx1 + (fracW - measureTextWidthPt(dur, 8)) / 2, midY + 3, 8, false, dark);
      emitPdfMixedTextOps(ops, cyc, fx1 + (fracW - measureTextWidthPt(cyc, 8)) / 2, midY - 9, 8, false, dark);
      if (last) {
        emitPdfMixedTextOps(ops, last, fx2 + 4, midY - 3, 9, false, dark);
      }
    } else {
      emitPdfMixedTextOps(ops, widget.medicalFormula.plainSummary, x + 1, baselineY, 9, false, dark);
    }
    return;
  }

  if (widget.barcode) {
    const { entry, payload } = widget.barcode;
    ops.push('0.06 0.09 0.16 rg');
    if (entry.spec.kind === 'barcode') {
      const { bars, totalModules } = encodeCode128Bars(payload);
      const scaleX = widthPt / Math.max(1, totalModules);
      const barH = Math.max(18, (entry.heightPt || 36) - 10);
      for (const b of bars) {
        ops.push(
          `${fmtNum(x + b.x * scaleX)} ${fmtNum(baselineY + 4)} ${fmtNum(b.w * scaleX)} ${fmtNum(barH)} re f`
        );
      }
      emitPdfMixedTextOps(ops, payload.slice(0, 28), x + 2, baselineY - 5, 7.5, false, dark);
    } else {
      const matrix = buildQrMatrix(payload);
      const n = matrix.length;
      const box = Math.min(widthPt, entry.heightPt || 48);
      const cell = box / Math.max(1, n + 2);
      const topY = baselineY + box - 6;
      for (let r = 0; r < n; r++) {
        for (let c = 0; c < n; c++) {
          if (matrix[r][c]) {
            ops.push(
              `${fmtNum(x + (c + 1) * cell)} ${fmtNum(topY - (r + 1) * cell)} ${fmtNum(cell)} ${fmtNum(cell)} re f`
            );
          }
        }
      }
    }
    return;
  }

  if (widget.latexFormula) {
    const fml = widget.latexFormula;
    const textRgb = parseHexToPdfRgb(fml.color || '#1B1C1F');
    const summary = fml.latex.trim();
    const fracMatch = summary.match(/^\\frac\{([^{}]+)\}\{([^{}]+)\}$/);
    if (fracMatch) {
      const midY = baselineY + 5;
      const numW = measureTextWidthPt(fracMatch[1], 8.5);
      const denW = measureTextWidthPt(fracMatch[2], 8.5);
      const barW = Math.max(22, numW, denW) + 8;
      ops.push(`${fmtNum(textRgb.r)} ${fmtNum(textRgb.g)} ${fmtNum(textRgb.b)} RG 0.9 w`);
      ops.push(`${fmtNum(x + 2)} ${fmtNum(midY)} m ${fmtNum(x + 2 + barW)} ${fmtNum(midY)} l S`);
      emitPdfMixedTextOps(ops, fracMatch[1], x + 2 + (barW - numW) / 2, midY + 3, 8.5, false, textRgb);
      emitPdfMixedTextOps(ops, fracMatch[2], x + 2 + (barW - denW) / 2, midY - 9, 8.5, false, textRgb);
    } else {
      emitPdfMixedTextOps(ops, summary, x + 2, baselineY, 10, false, textRgb);
    }
    return;
  }

  if (widget.docChart) {
    const ch = widget.docChart;
    const hPt = Math.max(90, ch.height ?? 160);
    const boxBottom = baselineY - 4;
    ops.push(`% DocChart:${ch.chartType || 'bar'}`);
    // Card background & border
    ops.push('1 1 1 rg');
    ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re f`);
    ops.push('0.89 0.9 0.92 RG 0.8 w');
    ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re S`);
    if (ch.title) {
      emitPdfMixedTextOps(
        ops,
        ch.title,
        x + 8,
        boxBottom + hPt - 16,
        10,
        true,
        parseHexToPdfRgb('#1B1C1F')
      );
    }
    const vals = (ch.series?.[0]?.values ?? []).map((v) => Math.max(0, Number(v) || 0));
    const maxV = Math.max(1, ...vals);
    const plotX = x + 16;
    const plotY = boxBottom + 16;
    const plotW = Math.max(40, widthPt - 32);
    const plotH = Math.max(30, hPt - 40);
    const slotW = plotW / Math.max(1, vals.length);
    const primaryCol = parseHexToPdfRgb(
      ch.series?.[0]?.color || UNIVER_DOC_CHART_PALETTE[0]
    );
    if (ch.chartType === 'line' || ch.chartType === 'area' || ch.chartType === 'scatter') {
      ops.push(`${fmtNum(primaryCol.r)} ${fmtNum(primaryCol.g)} ${fmtNum(primaryCol.b)} RG 1.4 w`);
      ops.push(`${fmtNum(primaryCol.r)} ${fmtNum(primaryCol.g)} ${fmtNum(primaryCol.b)} rg`);
      vals.forEach((v, idx) => {
        const px = plotX + (idx + 0.5) * slotW;
        const py = plotY + (v / maxV) * plotH;
        if (ch.chartType !== 'scatter') {
          if (idx === 0) ops.push(`${fmtNum(px)} ${fmtNum(py)} m`);
          else ops.push(`${fmtNum(px)} ${fmtNum(py)} l`);
        }
      });
      if (ch.chartType !== 'scatter' && vals.length > 0) {
        ops.push('S');
      }
      vals.forEach((v, idx) => {
        const px = plotX + (idx + 0.5) * slotW;
        const py = plotY + (v / maxV) * plotH;
        ops.push(`${fmtNum(px - 2)} ${fmtNum(py - 2)} 4 4 re f`);
      });
    } else if (ch.chartType === 'radar' && vals.length >= 3) {
      const cx = plotX + plotW * 0.5;
      const cy = plotY + plotH * 0.5;
      const maxR = Math.min(plotW, plotH) * 0.42;
      ops.push(`${fmtNum(primaryCol.r)} ${fmtNum(primaryCol.g)} ${fmtNum(primaryCol.b)} RG 1.3 w`);
      vals.forEach((v, idx) => {
        const ang = Math.PI / 2 - (idx * Math.PI * 2) / vals.length;
        const r = (v / maxV) * maxR;
        const px = cx + r * Math.cos(ang);
        const py = cy + r * Math.sin(ang);
        ops.push(`${fmtNum(px)} ${fmtNum(py)} ${idx === 0 ? 'm' : 'l'}`);
      });
      ops.push('s');
    } else {
      vals.forEach((v, idx) => {
        const col = parseHexToPdfRgb(
          ch.series?.[0]?.color || UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length]
        );
        const bh = (v / maxV) * plotH;
        ops.push(`${fmtNum(col.r)} ${fmtNum(col.g)} ${fmtNum(col.b)} rg`);
        ops.push(
          `${fmtNum(plotX + idx * slotW + slotW * 0.2)} ${fmtNum(plotY)} ${fmtNum(Math.max(4, slotW * 0.6))} ${fmtNum(Math.max(1, bh))} re f`
        );
      });
    }
    return;
  }

  if (widget.docShape) {
    const sh = widget.docShape;
    const hPt = Math.max(24, sh.height ?? 42);
    const fillRgb = parseHexToPdfRgb(sh.fillColor || '#F3F5FF');
    const strokeRgb = parseHexToPdfRgb(sh.strokeColor || '#2C53F1');
    const textRgb = parseHexToPdfRgb(sh.textColor || '#1B1C1F');
    const bottomY = baselineY - 4;
    ops.push(`${fmtNum(fillRgb.r)} ${fmtNum(fillRgb.g)} ${fmtNum(fillRgb.b)} rg`);
    ops.push(`${fmtNum(strokeRgb.r)} ${fmtNum(strokeRgb.g)} ${fmtNum(strokeRgb.b)} RG 1.1 w`);
    ops.push(`${fmtNum(x)} ${fmtNum(bottomY)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re B`);
    if (sh.text) {
      const tw = measureTextWidthPt(sh.text, 9.5);
      emitPdfMixedTextOps(
        ops,
        sh.text,
        x + Math.max(4, (widthPt - tw) / 2),
        bottomY + hPt / 2 - 3,
        9.5,
        true,
        textRgb
      );
    }
    return;
  }

  if (widget.smartArt) {
    emitPdfSmartArtWidgetOps(ops, widget.smartArt, x, baselineY - 4, widthPt);
    return;
  }

  if (widget.labelBadge) {
    const lbl = widget.labelBadge;
    const hPt = Math.max(15, lbl.heightPt || 17);
    const r = Math.min(hPt / 2, widthPt / 2, 8);
    const k = 0.55228475 * r;
    const bottomY = baselineY - 3;
    const topY = bottomY + hPt;
    const leftX = x;
    const rightX = x + widthPt;
    const bgRgb = parseHexToPdfRgb(lbl.backgroundColor || '#F3F5FF');
    const bdrRgb = parseHexToPdfRgb(lbl.borderColor || '#D2DAFA');
    const fgRgb = parseHexToPdfRgb(lbl.color || '#2C53F1');

    ops.push('q');
    ops.push(`% LabelBadge:${lbl.id}:${lbl.tone}`);
    ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
    ops.push(`${fmtNum(bdrRgb.r)} ${fmtNum(bdrRgb.g)} ${fmtNum(bdrRgb.b)} RG 0.8 w`);
    ops.push(`${fmtNum(leftX + r)} ${fmtNum(bottomY)} m`);
    ops.push(`${fmtNum(rightX - r)} ${fmtNum(bottomY)} l`);
    ops.push(
      `${fmtNum(rightX - r + k)} ${fmtNum(bottomY)} ${fmtNum(rightX)} ${fmtNum(bottomY + r - k)} ${fmtNum(rightX)} ${fmtNum(bottomY + r)} c`
    );
    ops.push(`${fmtNum(rightX)} ${fmtNum(topY - r)} l`);
    ops.push(
      `${fmtNum(rightX)} ${fmtNum(topY - r + k)} ${fmtNum(rightX - r + k)} ${fmtNum(topY)} ${fmtNum(rightX - r)} ${fmtNum(topY)} c`
    );
    ops.push(`${fmtNum(leftX + r)} ${fmtNum(topY)} l`);
    ops.push(
      `${fmtNum(leftX + r - k)} ${fmtNum(topY)} ${fmtNum(leftX)} ${fmtNum(topY - r + k)} ${fmtNum(leftX)} ${fmtNum(topY - r)} c`
    );
    ops.push(`${fmtNum(leftX)} ${fmtNum(bottomY + r)} l`);
    ops.push(
      `${fmtNum(leftX)} ${fmtNum(bottomY + r - k)} ${fmtNum(leftX + r - k)} ${fmtNum(bottomY)} ${fmtNum(leftX + r)} ${fmtNum(bottomY)} c`
    );
    ops.push('h B');
    const tw = measureTextWidthPt(lbl.text, 8.5);
    emitPdfMixedTextOps(
      ops,
      lbl.text,
      leftX + Math.max(3, (widthPt - tw) / 2),
      bottomY + hPt / 2 - 3,
      8.5,
      true,
      fgRgb
    );
    ops.push('Q');
    return;
  }

  if (widget.embedBlock) {
    const eb = widget.embedBlock;
    const hPt = Math.max(54, Math.min(180, eb.heightPt || 96));
    const boxBottom = baselineY - 4;
    const bgRgb = parseHexToPdfRgb('#F9FAFB');
    const bdrRgb = parseHexToPdfRgb('#D2DAFA');
    const accentRgb = parseHexToPdfRgb('#2C53F1');
    ops.push('q');
    ops.push(`% EmbedBlock:${eb.kind}:${eb.id}`);
    ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
    ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re f`);
    ops.push(`${fmtNum(bdrRgb.r)} ${fmtNum(bdrRgb.g)} ${fmtNum(bdrRgb.b)} RG 0.9 w`);
    ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re S`);
    ops.push(`${fmtNum(accentRgb.r)} ${fmtNum(accentRgb.g)} ${fmtNum(accentRgb.b)} rg`);
    ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} 3.2 ${fmtNum(hPt)} re f`);

    const tagText = eb.kind === 'video' ? '[VIDEO]' : '[IFRAME]';
    emitPdfMixedTextOps(ops, tagText, x + 10, boxBottom + hPt - 18, 9, true, accentRgb);
    emitPdfMixedTextOps(
      ops,
      (eb.title || eb.kind).slice(0, 36),
      x + 58,
      boxBottom + hPt - 18,
      10,
      true,
      parseHexToPdfRgb('#1B1C1F')
    );
    emitPdfMixedTextOps(
      ops,
      sanitizeDocEmbedUrl(eb.url).slice(0, 68),
      x + 10,
      boxBottom + Math.max(10, hPt - 36),
      8.5,
      false,
      parseHexToPdfRgb('#4E5565')
    );
    ops.push('Q');
    return;
  }

  if (widget.inlineImage) {
    const img = widget.inlineImage;
    const hPt = Math.max(12, img.heightPt || 36);
    const bottomY = baselineY - 3;
    if (img.pdfImageName) {
      ops.push('q');
      ops.push(
        `${fmtNum(widthPt)} 0 0 ${fmtNum(hPt)} ${fmtNum(x)} ${fmtNum(bottomY)} cm /${img.pdfImageName} Do`
      );
      ops.push('Q');
    } else if (img.svgSource) {
      emitDecodedSvgOps(ops, img.svgSource, x, bottomY, widthPt, hPt);
    }
  }
}

function paethPredictor(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

function decodeBase64Bytes(b64: string): Uint8Array | null {
  try {
    const bin = atob(b64.replace(/\s+/g, ''));
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  } catch {
    return null;
  }
}

function decodeSvgDataUrl(dataUrl: string): IPdfDecodedSvgSource | null {
  let svgText = '';
  if (/^data:image\/svg\+xml;base64,/i.test(dataUrl)) {
    const raw = decodeBase64Bytes(dataUrl.replace(/^data:image\/svg\+xml;base64,/i, ''));
    if (!raw) return null;
    svgText = new TextDecoder().decode(raw);
  } else if (/^data:image\/svg\+xml/i.test(dataUrl)) {
    const commaIdx = dataUrl.indexOf(',');
    if (commaIdx < 0) return null;
    try {
      svgText = decodeURIComponent(dataUrl.slice(commaIdx + 1));
    } catch {
      svgText = dataUrl.slice(commaIdx + 1);
    }
  } else {
    return null;
  }
  const vbMatch = svgText.match(/viewBox="[\s]*(-?[\d.]+)[\s,]+(-?[\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)"/i);
  const wMatch = svgText.match(/\bwidth="([\d.]+)/i);
  const hMatch = svgText.match(/\bheight="([\d.]+)/i);
  const viewBoxW = Math.max(10, Number(vbMatch?.[3] ?? wMatch?.[1] ?? 200));
  const viewBoxH = Math.max(10, Number(vbMatch?.[4] ?? hMatch?.[1] ?? 100));
  return { svgText, viewBoxW, viewBoxH };
}

function emitDecodedSvgOps(
  ops: string[],
  svg: IPdfDecodedSvgSource,
  x: number,
  bottomY: number,
  widthPt: number,
  heightPt: number
): void {
  const sx = widthPt / Math.max(1, svg.viewBoxW);
  const sy = heightPt / Math.max(1, svg.viewBoxH);
  const mapX = (vx: number) => x + vx * sx;
  const mapY = (vy: number) => bottomY + heightPt - vy * sy;

  ops.push('q');
  for (const rm of svg.svgText.matchAll(/<rect\b([^>]*)\/?>/gi)) {
    const a = rm[1] || '';
    const rx = Number(a.match(/\bx="([\d.-]+)"/)?.[1] ?? 0);
    const ry = Number(a.match(/\by="([\d.-]+)"/)?.[1] ?? 0);
    const rw = Number(a.match(/\bwidth="([\d.-]+)"/)?.[1] ?? svg.viewBoxW);
    const rh = Number(a.match(/\bheight="([\d.-]+)"/)?.[1] ?? svg.viewBoxH);
    const fillStr = a.match(/\bfill="([^"]+)"/)?.[1];
    const strokeStr = a.match(/\bstroke="([^"]+)"/)?.[1];
    const sw = Number(a.match(/\bstroke-width="([\d.]+)"/)?.[1] ?? 1) * Math.min(sx, sy);
    const hasFill = Boolean(fillStr && fillStr !== 'none' && fillStr !== 'transparent');
    const hasStroke = Boolean(strokeStr && strokeStr !== 'none' && strokeStr !== 'transparent');
    if (!hasFill && !hasStroke) continue;
    if (hasFill) {
      const f = parseHexToPdfRgb(fillStr);
      ops.push(`${fmtNum(f.r)} ${fmtNum(f.g)} ${fmtNum(f.b)} rg`);
    }
    if (hasStroke) {
      const s = parseHexToPdfRgb(strokeStr);
      ops.push(`${fmtNum(s.r)} ${fmtNum(s.g)} ${fmtNum(s.b)} RG ${fmtNum(Math.max(0.4, sw))} w`);
    }
    const op = hasFill && hasStroke ? 'B' : hasFill ? 'f' : 'S';
    ops.push(`${fmtNum(mapX(rx))} ${fmtNum(mapY(ry + rh))} ${fmtNum(rw * sx)} ${fmtNum(rh * sy)} re ${op}`);
  }
  for (const cm of svg.svgText.matchAll(/<circle\b([^>]*)\/?>/gi)) {
    const a = cm[1] || '';
    const cx = Number(a.match(/\bcx="([\d.-]+)"/)?.[1] ?? 0);
    const cy = Number(a.match(/\bcy="([\d.-]+)"/)?.[1] ?? 0);
    const cr = Number(a.match(/\br="([\d.-]+)"/)?.[1] ?? 10) * Math.min(sx, sy);
    const strokeStr = a.match(/\bstroke="([^"]+)"/)?.[1];
    const fillStr = a.match(/\bfill="([^"]+)"/)?.[1];
    const hasFill = Boolean(fillStr && fillStr !== 'none' && fillStr !== 'transparent');
    const hasStroke = Boolean(strokeStr && strokeStr !== 'none' && strokeStr !== 'transparent');
    if (hasFill) {
      const f = parseHexToPdfRgb(fillStr);
      ops.push(`${fmtNum(f.r)} ${fmtNum(f.g)} ${fmtNum(f.b)} rg`);
    }
    if (hasStroke) {
      const s = parseHexToPdfRgb(strokeStr);
      ops.push(`${fmtNum(s.r)} ${fmtNum(s.g)} ${fmtNum(s.b)} RG 1 w`);
    }
    emitBezierCirclePath(ops, mapX(cx), mapY(cy), cr);
    ops.push(hasFill && hasStroke ? 'B' : hasFill ? 'f' : 'S');
  }
  for (const lm of svg.svgText.matchAll(/<line\b([^>]*)\/?>/gi)) {
    const a = lm[1] || '';
    const x1 = Number(a.match(/\bx1="([\d.-]+)"/)?.[1] ?? 0);
    const y1 = Number(a.match(/\by1="([\d.-]+)"/)?.[1] ?? 0);
    const x2 = Number(a.match(/\bx2="([\d.-]+)"/)?.[1] ?? 0);
    const y2 = Number(a.match(/\by2="([\d.-]+)"/)?.[1] ?? 0);
    const s = parseHexToPdfRgb(a.match(/\bstroke="([^"]+)"/)?.[1] || '#1B1C1F');
    const sw = Number(a.match(/\bstroke-width="([\d.]+)"/)?.[1] ?? 1.2) * Math.min(sx, sy);
    ops.push(`${fmtNum(s.r)} ${fmtNum(s.g)} ${fmtNum(s.b)} RG ${fmtNum(Math.max(0.5, sw))} w`);
    ops.push(`${fmtNum(mapX(x1))} ${fmtNum(mapY(y1))} m ${fmtNum(mapX(x2))} ${fmtNum(mapY(y2))} l S`);
  }
  for (const pm of svg.svgText.matchAll(/<path\b([^>]*)\/?>/gi)) {
    const a = pm[1] || '';
    const d = a.match(/\bd="([^"]+)"/)?.[1] || '';
    if (!d) continue;
    const s = parseHexToPdfRgb(a.match(/\bstroke="([^"]+)"/)?.[1] || '#1B1C1F');
    const sw = Number(a.match(/\bstroke-width="([\d.]+)"/)?.[1] ?? 1.6) * Math.min(sx, sy);
    ops.push(`${fmtNum(s.r)} ${fmtNum(s.g)} ${fmtNum(s.b)} RG ${fmtNum(Math.max(0.5, sw))} w 1 J 1 j`);
    const pathTokens = d.match(/[MLQCAZmlqcaz]|-?\d+(?:\.\d+)?/g) ?? [];
    const segOps: string[] = [];
    let ti = 0;
    let cmd = 'M';
    while (ti < pathTokens.length) {
      if (/^[A-Za-z]$/.test(pathTokens[ti])) {
        cmd = pathTokens[ti++];
        if (cmd === 'Z' || cmd === 'z') segOps.push('h');
        continue;
      }
      if ((cmd === 'M' || cmd === 'L') && ti + 1 < pathTokens.length) {
        const px = mapX(Number(pathTokens[ti++]));
        const py = mapY(Number(pathTokens[ti++]));
        segOps.push(`${fmtNum(px)} ${fmtNum(py)} ${cmd === 'M' ? 'm' : 'l'}`);
        if (cmd === 'M') cmd = 'L';
      } else if (cmd === 'Q' && ti + 3 < pathTokens.length) {
        const qx = mapX(Number(pathTokens[ti++]));
        const qy = mapY(Number(pathTokens[ti++]));
        const ex = mapX(Number(pathTokens[ti++]));
        const ey = mapY(Number(pathTokens[ti++]));
        segOps.push(`${fmtNum(qx)} ${fmtNum(qy)} ${fmtNum(ex)} ${fmtNum(ey)} v`);
      } else if (cmd === 'C' && ti + 5 < pathTokens.length) {
        const c1x = mapX(Number(pathTokens[ti++]));
        const c1y = mapY(Number(pathTokens[ti++]));
        const c2x = mapX(Number(pathTokens[ti++]));
        const c2y = mapY(Number(pathTokens[ti++]));
        const ex = mapX(Number(pathTokens[ti++]));
        const ey = mapY(Number(pathTokens[ti++]));
        segOps.push(`${fmtNum(c1x)} ${fmtNum(c1y)} ${fmtNum(c2x)} ${fmtNum(c2y)} ${fmtNum(ex)} ${fmtNum(ey)} c`);
      } else {
        ti++;
      }
    }
    if (segOps.length > 0) {
      ops.push(`${segOps.join(' ')} S`);
    }
  }
  for (const tm of svg.svgText.matchAll(/<text\b([^>]*)>([\s\S]*?)<\/text>/gi)) {
    const a = tm[1] || '';
    const txt = (tm[2] || '').replace(/<[^>]+>/g, '').trim();
    if (!txt) continue;
    const tx = Number(a.match(/\bx="([\d.-]+)"/)?.[1] ?? svg.viewBoxW / 2);
    const ty = Number(a.match(/\by="([\d.-]+)"/)?.[1] ?? svg.viewBoxH / 2);
    const fs = Math.max(7, Number(a.match(/\bfont-size="([\d.]+)"/)?.[1] ?? 14) * Math.min(sx, sy));
    const anchor = a.match(/\btext-anchor="([^"]+)"/)?.[1] || 'start';
    const col = parseHexToPdfRgb(a.match(/\bfill="([^"]+)"/)?.[1] || '#2C53F1');
    const tw = measureTextWidthPt(txt, fs);
    const drawX =
      anchor === 'middle' ? mapX(tx) - tw / 2 : anchor === 'end' ? mapX(tx) - tw : mapX(tx);
    emitPdfMixedTextOps(ops, txt, drawX, mapY(ty), fs, true, col);
  }
  ops.push('Q');
}

/**
 * Pure-TS decoder turning `data:image/png;base64,...` or `data:image/jpeg;base64,...` into a PDF 1.4 `/Subtype /Image` XObject!
 */
export function decodeImageDataUrlForPdf(
  dataUrl: string,
  pdfName: string
): IPdfRasterImageAsset | null {
  const m = dataUrl.match(/^data:image\/(png|jpe?g);base64,([\s\S]+)$/i);
  if (!m) return null;
  const fmt = m[1].toLowerCase();
  const bytes = decodeBase64Bytes(m[2]);
  if (!bytes || bytes.length < 16) return null;

  if (fmt === 'jpg' || fmt === 'jpeg') {
    if (bytes[0] !== 0xff || bytes[1] !== 0xd8) return null;
    let pos = 2;
    while (pos + 9 < bytes.length) {
      if (bytes[pos] !== 0xff) {
        pos++;
        continue;
      }
      while (pos < bytes.length && bytes[pos] === 0xff) pos++;
      if (pos >= bytes.length) break;
      const marker = bytes[pos++];
      if (marker === 0xd9 || marker === 0xda) break;
      if (pos + 2 > bytes.length) break;
      const segLen = (bytes[pos] << 8) | bytes[pos + 1];
      if (segLen < 2 || pos + segLen > bytes.length) break;
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb)
      ) {
        const bpc = bytes[pos + 2] || 8;
        const heightPx = (bytes[pos + 3] << 8) | bytes[pos + 4];
        const widthPx = (bytes[pos + 5] << 8) | bytes[pos + 6];
        const comps = bytes[pos + 7] || 3;
        if (widthPx > 0 && heightPx > 0) {
          return {
            key: dataUrl,
            pdfName,
            widthPx,
            heightPx,
            colorSpace:
              comps === 1 ? '/DeviceGray' : comps === 4 ? '/DeviceCMYK' : '/DeviceRGB',
            bitsPerComponent: bpc,
            filter: '/DCTDecode',
            dataBytes: bytes,
          };
        }
      }
      pos += segLen;
    }
    return null;
  }

  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (
    bytes[0] !== 0x89 ||
    bytes[1] !== 0x50 ||
    bytes[2] !== 0x4e ||
    bytes[3] !== 0x47
  ) {
    return null;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let widthPx = 0;
  let heightPx = 0;
  let bitDepth = 8;
  let colorType = 2;
  let interlace = 0;
  let palette: Uint8Array | null = null;
  let trns: Uint8Array | null = null;
  const idatParts: Uint8Array[] = [];
  let offset = 8;

  while (offset + 8 <= bytes.length) {
    const chunkLen = view.getUint32(offset, false);
    const type = String.fromCharCode(
      bytes[offset + 4],
      bytes[offset + 5],
      bytes[offset + 6],
      bytes[offset + 7]
    );
    const dataStart = offset + 8;
    if (dataStart + chunkLen > bytes.length) break;
    const chunkData = bytes.subarray(dataStart, dataStart + chunkLen);

    if (type === 'IHDR' && chunkLen >= 13) {
      widthPx = view.getUint32(dataStart, false);
      heightPx = view.getUint32(dataStart + 4, false);
      bitDepth = chunkData[8];
      colorType = chunkData[9];
      interlace = chunkData[12];
    } else if (type === 'PLTE') {
      palette = chunkData;
    } else if (type === 'tRNS') {
      trns = chunkData;
    } else if (type === 'IDAT') {
      idatParts.push(chunkData);
    } else if (type === 'IEND') {
      break;
    }
    offset = dataStart + chunkLen + 4;
  }

  if (widthPx <= 0 || heightPx <= 0 || idatParts.length === 0 || interlace !== 0) {
    return null;
  }

  const totalIdat = idatParts.reduce((s, p) => s + p.byteLength, 0);
  if (totalIdat <= 2) return null;
  const zlibBytes = new Uint8Array(totalIdat);
  let zPos = 0;
  for (const part of idatParts) {
    zlibBytes.set(part, zPos);
    zPos += part.byteLength;
  }
  // Skip 2-byte zlib header (+ 4-byte FDICT if preset dictionary bit is set)
  const fdict = (zlibBytes[1] & 0x20) !== 0 ? 4 : 0;
  let rawInflated: Uint8Array;
  try {
    rawInflated = inflateRawSync(zlibBytes.subarray(2 + fdict), false);
  } catch {
    return null;
  }

  const samplesPerPixel =
    colorType === 6 ? 4 : colorType === 2 ? 3 : colorType === 4 ? 2 : 1;
  const bitsPerPixel = samplesPerPixel * bitDepth;
  const bytesPerPixel = Math.max(1, Math.ceil(bitsPerPixel / 8));
  const rowBytes = Math.ceil((widthPx * bitsPerPixel) / 8);
  const expectedLen = heightPx * (1 + rowBytes);
  if (rawInflated.length < expectedLen) return null;

  const unfiltered = new Uint8Array(heightPx * rowBytes);
  for (let y = 0; y < heightPx; y++) {
    const filterType = rawInflated[y * (1 + rowBytes)];
    const srcRow = y * (1 + rowBytes) + 1;
    const dstRow = y * rowBytes;
    const prevRow = (y - 1) * rowBytes;
    for (let x = 0; x < rowBytes; x++) {
      const rawByte = rawInflated[srcRow + x];
      const left = x >= bytesPerPixel ? unfiltered[dstRow + x - bytesPerPixel] : 0;
      const up = y > 0 ? unfiltered[prevRow + x] : 0;
      const upLeft = y > 0 && x >= bytesPerPixel ? unfiltered[prevRow + x - bytesPerPixel] : 0;
      let recon = rawByte;
      if (filterType === 1) recon = (rawByte + left) & 0xff;
      else if (filterType === 2) recon = (rawByte + up) & 0xff;
      else if (filterType === 3) recon = (rawByte + ((left + up) >> 1)) & 0xff;
      else if (filterType === 4) recon = (rawByte + paethPredictor(left, up, upLeft)) & 0xff;
      unfiltered[dstRow + x] = recon;
    }
  }

  const rgbBytes = new Uint8Array(widthPx * heightPx * 3);
  const alphaBytes = new Uint8Array(widthPx * heightPx);
  let hasAlpha = false;

  const readSample8 = (rowStart: number, sampleIndex: number): number => {
    if (bitDepth === 8) return unfiltered[rowStart + sampleIndex];
    if (bitDepth === 16) return unfiltered[rowStart + sampleIndex * 2];
    const totalBit = sampleIndex * bitDepth;
    const byteIdx = rowStart + (totalBit >> 3);
    const shift = 8 - bitDepth - (totalBit & 7);
    const mask = (1 << bitDepth) - 1;
    const val = (unfiltered[byteIdx] >> shift) & mask;
    return colorType === 3 ? val : Math.round((val * 255) / mask);
  };

  for (let y = 0; y < heightPx; y++) {
    const rowStart = y * rowBytes;
    for (let x = 0; x < widthPx; x++) {
      const pxIdx = y * widthPx + x;
      let r = 0;
      let g = 0;
      let b = 0;
      let a = 255;
      if (colorType === 6) {
        r = readSample8(rowStart, x * 4);
        g = readSample8(rowStart, x * 4 + 1);
        b = readSample8(rowStart, x * 4 + 2);
        a = readSample8(rowStart, x * 4 + 3);
      } else if (colorType === 2) {
        r = readSample8(rowStart, x * 3);
        g = readSample8(rowStart, x * 3 + 1);
        b = readSample8(rowStart, x * 3 + 2);
      } else if (colorType === 4) {
        r = g = b = readSample8(rowStart, x * 2);
        a = readSample8(rowStart, x * 2 + 1);
      } else if (colorType === 0) {
        r = g = b = readSample8(rowStart, x);
      } else if (colorType === 3 && palette) {
        const pIdx = readSample8(rowStart, x);
        r = palette[pIdx * 3] ?? 0;
        g = palette[pIdx * 3 + 1] ?? 0;
        b = palette[pIdx * 3 + 2] ?? 0;
        if (trns && pIdx < trns.length) {
          a = trns[pIdx];
        }
      }
      rgbBytes[pxIdx * 3] = r;
      rgbBytes[pxIdx * 3 + 1] = g;
      rgbBytes[pxIdx * 3 + 2] = b;
      alphaBytes[pxIdx] = a;
      if (a < 255) hasAlpha = true;
    }
  }

  return {
    key: dataUrl,
    pdfName,
    widthPx,
    heightPx,
    colorSpace: '/DeviceRGB',
    bitsPerComponent: 8,
    dataBytes: rgbBytes,
    ...(hasAlpha ? { smaskBytes: alphaBytes } : {}),
  };
}

function resolvePdfUnderlineSpec(ul?: ITextStyle['ul']): {
  enabled: boolean;
  style: DocUnderlineStyle;
  color?: IRgbTriplet;
} {
  if (!ul || ul.s !== 1) return { enabled: false, style: 'single' };
  const custom = (ul as unknown as Record<string, unknown>).style;
  let style: DocUnderlineStyle = 'single';
  if (custom === 'double' || ul.t === TextDecoration.DOUBLE) style = 'double';
  else if (custom === 'dashed' || custom === 'dash' || ul.t === TextDecoration.DASH) style = 'dashed';
  else if (custom === 'dotted' || ul.t === TextDecoration.DOTTED) style = 'dotted';
  else if (custom === 'wave' || custom === 'wavy' || ul.t === TextDecoration.WAVE) style = 'wave';
  const color = ul.c !== 0 && ul.cl?.rgb ? parseHexToPdfRgb(ul.cl.rgb) : undefined;
  return { enabled: true, style, color };
}

function emitPdfSmartArtWidgetOps(
  ops: string[],
  sa: IDocSmartArtSpec,
  x: number,
  boxBottom: number,
  widthPt: number
): void {
  const hPt = Math.max(110, sa.height ?? 160);
  const accentHex = sa.accentColor || '#2C53F1';
  const accentRgb = parseHexToPdfRgb(accentHex);
  const softRgb = parseHexToPdfRgb('#F3F5FF');
  const darkText = parseHexToPdfRgb('#1B1C1F');
  const subText = parseHexToPdfRgb('#64748B');
  const nodes = normalizeSmartArtNodes(sa.nodes);

  ops.push('q');
  ops.push(`% SmartArt:${sa.layout}`);
  ops.push('1 1 1 rg');
  ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re f`);
  ops.push('0.89 0.9 0.92 RG 0.8 w');
  ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re S`);
  const topOffset = sa.title ? 22 : 10;
  if (sa.title) {
    emitPdfMixedTextOps(ops, sa.title, x + 10, boxBottom + hPt - 15, 10, true, darkText);
  }
  const innerTop = boxBottom + hPt - topOffset;
  const innerH = Math.max(60, hPt - topOffset - 10);

  if (sa.layout === 'hierarchy' && nodes.length > 0) {
    const root = nodes[0]!;
    const children = root.children?.length ? root.children : nodes.slice(1);
    const rw = Math.min(130, widthPt - 40);
    const rh = 28;
    const rx = x + (widthPt - rw) / 2;
    const ry = innerTop - rh - 4;
    const rFill = parseHexToPdfRgb(root.color || accentHex);
    ops.push(`${fmtNum(rFill.r)} ${fmtNum(rFill.g)} ${fmtNum(rFill.b)} rg`);
    ops.push(`${fmtNum(rx)} ${fmtNum(ry)} ${fmtNum(rw)} ${fmtNum(rh)} re f`);
    const rlw = measureTextWidthPt(root.label, 8.5);
    emitPdfMixedTextOps(ops, root.label, rx + Math.max(3, (rw - rlw) / 2), ry + rh / 2 - 3, 8.5, true, {
      r: 1,
      g: 1,
      b: 1,
    });
    if (children.length > 0) {
      const cCount = children.length;
      const padX = 12;
      const gap = 8;
      const cw = Math.max(38, (widthPt - padX * 2 - gap * (cCount - 1)) / cCount);
      const ch = 28;
      const cy = boxBottom + 12;
      const midY = (ry + cy + ch) / 2;
      ops.push(`${fmtNum(accentRgb.r)} ${fmtNum(accentRgb.g)} ${fmtNum(accentRgb.b)} RG 0.9 w`);
      ops.push(`${fmtNum(x + widthPt / 2)} ${fmtNum(ry)} m ${fmtNum(x + widthPt / 2)} ${fmtNum(midY)} l S`);
      children.forEach((child, idx) => {
        const cx = x + padX + idx * (cw + gap);
        const centerCx = cx + cw / 2;
        ops.push(`${fmtNum(x + widthPt / 2)} ${fmtNum(midY)} m ${fmtNum(centerCx)} ${fmtNum(midY)} l ${fmtNum(centerCx)} ${fmtNum(cy + ch)} l S`);
        const cStroke = parseHexToPdfRgb(child.color || accentHex);
        ops.push(`${fmtNum(softRgb.r)} ${fmtNum(softRgb.g)} ${fmtNum(softRgb.b)} rg`);
        ops.push(`${fmtNum(cStroke.r)} ${fmtNum(cStroke.g)} ${fmtNum(cStroke.b)} RG 0.9 w`);
        ops.push(`${fmtNum(cx)} ${fmtNum(cy)} ${fmtNum(cw)} ${fmtNum(ch)} re B`);
        const clw = measureTextWidthPt(child.label, 8);
        emitPdfMixedTextOps(
          ops,
          child.label,
          cx + Math.max(2, (cw - clw) / 2),
          cy + (child.subLabel ? ch - 11 : ch / 2 - 3),
          8,
          true,
          darkText
        );
        if (child.subLabel) {
          const slw = measureTextWidthPt(child.subLabel, 6.8);
          emitPdfMixedTextOps(ops, child.subLabel, cx + Math.max(2, (cw - slw) / 2), cy + 4, 6.8, false, subText);
        }
      });
    }
    ops.push('Q');
    return;
  }

  if (sa.layout === 'matrix' && nodes.length > 0) {
    const qNodes = nodes.slice(0, 4);
    const padX = 12;
    const gap = 8;
    const cw = Math.max(48, (widthPt - padX * 2 - gap) / 2);
    const ch = Math.max(26, (innerH - gap) / 2);
    qNodes.forEach((nd, idx) => {
      const col = idx % 2;
      const row = Math.floor(idx / 2);
      const qx = x + padX + col * (cw + gap);
      const qy = innerTop - (row + 1) * ch - row * gap;
      const nStroke = parseHexToPdfRgb(nd.color || accentHex);
      ops.push(`${fmtNum(softRgb.r)} ${fmtNum(softRgb.g)} ${fmtNum(softRgb.b)} rg`);
      ops.push(`${fmtNum(nStroke.r)} ${fmtNum(nStroke.g)} ${fmtNum(nStroke.b)} RG 0.9 w`);
      ops.push(`${fmtNum(qx)} ${fmtNum(qy)} ${fmtNum(cw)} ${fmtNum(ch)} re B`);
      emitPdfMixedTextOps(ops, nd.label, qx + 8, qy + ch - 12, 8.5, true, darkText);
      if (nd.subLabel) {
        emitPdfMixedTextOps(ops, nd.subLabel, qx + 8, qy + 6, 7.2, false, subText);
      }
    });
    ops.push('Q');
    return;
  }

  if (sa.layout === 'list' && nodes.length > 0) {
    const count = Math.min(5, nodes.length);
    const gap = 5;
    const rh = Math.max(18, (innerH - gap * (count - 1)) / count);
    nodes.slice(0, count).forEach((nd, idx) => {
      const ry = innerTop - (idx + 1) * rh - idx * gap;
      const rx = x + 12;
      const rw = widthPt - 24;
      const barRgb = parseHexToPdfRgb(nd.color || accentHex);
      ops.push(`${fmtNum(softRgb.r)} ${fmtNum(softRgb.g)} ${fmtNum(softRgb.b)} rg`);
      ops.push(`${fmtNum(rx)} ${fmtNum(ry)} ${fmtNum(rw)} ${fmtNum(rh)} re f`);
      ops.push(`${fmtNum(barRgb.r)} ${fmtNum(barRgb.g)} ${fmtNum(barRgb.b)} rg`);
      ops.push(`${fmtNum(rx)} ${fmtNum(ry)} 4 ${fmtNum(rh)} re f`);
      emitPdfMixedTextOps(ops, nd.label, rx + 10, ry + rh / 2 - 3, 8.5, true, darkText);
      if (nd.subLabel) {
        const lw = measureTextWidthPt(nd.label, 8.5);
        emitPdfMixedTextOps(ops, nd.subLabel, rx + 18 + lw, ry + rh / 2 - 3, 7.5, false, subText);
      }
    });
    ops.push('Q');
    return;
  }

  const n = Math.max(1, nodes.length);
  const padX = 12;
  const gap = 10;
  const nw = Math.max(36, (widthPt - padX * 2 - gap * (n - 1)) / n);
  const nh = Math.min(48, Math.max(28, innerH - 12));
  const ny = boxBottom + (innerH - nh) / 2 + 6;
  nodes.forEach((nd, idx) => {
    const nx = x + padX + idx * (nw + gap);
    const nodeHex = nd.color || accentHex;
    const fill = idx === 0 ? parseHexToPdfRgb(nodeHex) : softRgb;
    const stroke = parseHexToPdfRgb(nodeHex);
    const txtCol = idx === 0 ? { r: 1, g: 1, b: 1 } : darkText;
    ops.push(`${fmtNum(fill.r)} ${fmtNum(fill.g)} ${fmtNum(fill.b)} rg`);
    ops.push(`${fmtNum(stroke.r)} ${fmtNum(stroke.g)} ${fmtNum(stroke.b)} RG 0.9 w`);
    ops.push(`${fmtNum(nx)} ${fmtNum(ny)} ${fmtNum(nw)} ${fmtNum(nh)} re B`);
    const lw = measureTextWidthPt(nd.label, 8.5);
    emitPdfMixedTextOps(
      ops,
      nd.label,
      nx + Math.max(2, (nw - lw) / 2),
      ny + (nd.subLabel ? nh - 13 : nh / 2 - 3),
      8.5,
      true,
      txtCol
    );
    if (nd.subLabel) {
      const slw = measureTextWidthPt(nd.subLabel, 7);
      emitPdfMixedTextOps(
        ops,
        nd.subLabel,
        nx + Math.max(2, (nw - slw) / 2),
        ny + 5,
        7,
        false,
        idx === 0 ? { r: 0.9, g: 0.94, b: 1 } : subText
      );
    }
    if (idx < n - 1) {
      const ax1 = nx + nw + 1.5;
      const ax2 = nx + nw + gap - 1.5;
      const ay = ny + nh / 2;
      ops.push(`${fmtNum(accentRgb.r)} ${fmtNum(accentRgb.g)} ${fmtNum(accentRgb.b)} RG 1 w`);
      ops.push(`${fmtNum(ax1)} ${fmtNum(ay)} m ${fmtNum(ax2)} ${fmtNum(ay)} l S`);
    }
  });
  ops.push('Q');
}

function emitPdfUnderlineOps(
  ops: string[],
  x: number,
  baselineY: number,
  widthPt: number,
  style: DocUnderlineStyle,
  color: IRgbTriplet
): void {
  if (widthPt <= 0) return;
  ops.push('q');
  ops.push(`% Underline:${style}`);
  ops.push(`${fmtNum(color.r)} ${fmtNum(color.g)} ${fmtNum(color.b)} RG`);
  const y = baselineY - 2;
  if (style === 'double') {
    ops.push('0.55 w');
    ops.push(`${fmtNum(x)} ${fmtNum(baselineY - 1.5)} m ${fmtNum(x + widthPt)} ${fmtNum(baselineY - 1.5)} l S`);
    ops.push(`${fmtNum(x)} ${fmtNum(baselineY - 3.3)} m ${fmtNum(x + widthPt)} ${fmtNum(baselineY - 3.3)} l S`);
  } else if (style === 'dashed') {
    ops.push('0.65 w [3.5 2] 0 d');
    ops.push(`${fmtNum(x)} ${fmtNum(y)} m ${fmtNum(x + widthPt)} ${fmtNum(y)} l S`);
  } else if (style === 'dotted') {
    ops.push('0.8 w 1 J [0.8 2.2] 0 d');
    ops.push(`${fmtNum(x)} ${fmtNum(y)} m ${fmtNum(x + widthPt)} ${fmtNum(y)} l S`);
  } else if (style === 'wave') {
    ops.push('0.6 w');
    const step = 4;
    const amp = 1.3;
    let wx = x;
    let dir = 1;
    ops.push(`${fmtNum(x)} ${fmtNum(y)} m`);
    while (wx < x + widthPt) {
      const nx = Math.min(x + widthPt, wx + step);
      const cx1 = wx + (nx - wx) * 0.35;
      const cx2 = wx + (nx - wx) * 0.65;
      const cy = y + dir * amp;
      ops.push(`${fmtNum(cx1)} ${fmtNum(cy)} ${fmtNum(cx2)} ${fmtNum(cy)} ${fmtNum(nx)} ${fmtNum(y)} c`);
      wx = nx;
      dir = -dir;
    }
    ops.push('S');
  } else {
    ops.push('0.6 w');
    ops.push(`${fmtNum(x)} ${fmtNum(y)} m ${fmtNum(x + widthPt)} ${fmtNum(y)} l S`);
  }
  ops.push('Q');
}

interface ISpanBuildContext {
  fieldsOnly?: boolean;
  dynamicFieldSpans?: Array<{ start: number; end: number }>;
  forceDynamic?: boolean;
  templateMeta?: IDocTemplateMetadata;
  resolvedData?: Record<string, unknown>;
  drawings?: Record<string, any>;
  registerImageDataUrl?: (dataUrl: string) => {
    pdfImageName?: string;
    svgSource?: IPdfDecodedSvgSource;
  };
  noteById?: Map<string, IDocNoteEntry>;
  excludeSdtIds?: Set<string>;
  latexMap?: Map<string, IDocLatexFormulaSpec>;
  chartMap?: Map<string, IDocEmbeddedChart & { id: string }>;
  shapeMap?: Map<string, IDocEmbeddedShape & { id: string }>;
  smartArtMap?: Map<string, IDocSmartArtSpec & { id: string }>;
  labelBadgeMap?: Map<string, IDocLabelBadge>;
  embedBlockMap?: Map<string, IDocEmbedBlock>;
  bookmarks?: IDocBookmark[];
  comments?: IDocCommentThread[];
  includeComments?: boolean;
}

function buildStyledSegmentsForSpan(
  body: IDocumentBody,
  spanStart: number,
  spanEndExclusive: number,
  defaultFontSize = 11,
  ctx?: ISpanBuildContext
): Array<IPdfStyledSegment | { pageBreak: true }> {
  const stream = body.dataStream || '';
  const sdtRanges = (body.customRanges ?? []).filter(
    (r) =>
      r.rangeType === CustomRangeType.SDT &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive &&
      !ctx?.excludeSdtIds?.has(r.rangeId)
  );
  const hyperlinkRanges = (body.customRanges ?? []).filter(
    (r) =>
      r.rangeType === CustomRangeType.HYPERLINK &&
      r.endIndex >= spanStart &&
      r.startIndex < spanEndExclusive
  );
  const noteRanges = (body.customRanges ?? []).filter(
    (r) =>
      (r.rangeType === CustomRangeType.FOOTNOTE || r.rangeType === CustomRangeType.ENDNOTE) &&
      r.startIndex >= spanStart &&
      r.endIndex < spanEndExclusive
  );
  const customBlocks = body.customBlocks ?? [];
  const fieldsOnly = Boolean(ctx?.fieldsOnly);
  const dynamicSpans = ctx?.dynamicFieldSpans ?? [];
  const isPosDynamic = (pos: number): boolean =>
    Boolean(ctx?.forceDynamic) || dynamicSpans.some((sp) => pos >= sp.start && pos < sp.end);

  const out: Array<IPdfStyledSegment | { pageBreak: true }> = [];
  let cursor = spanStart;

  const emitInlineMarkersAt = (pos: number) => {
    if (ctx?.bookmarks?.length) {
      const hitBms = ctx.bookmarks.filter((bm) => bm.startOffset === pos).map((bm) => bm.name);
      if (hitBms.length > 0) {
        out.push({
          text: '',
          fontSize: defaultFontSize,
          bold: false,
          color: { r: 0, g: 0, b: 0 },
          bookmarkNames: hitBms,
        });
      }
    }
    if (ctx?.includeComments && ctx.comments?.length && !fieldsOnly) {
      ctx.comments.forEach((cmt, cIdx) => {
        if (cmt.endIndex + 1 === pos) {
          out.push({
            text: `[C${cIdx + 1}]`,
            fontSize: Math.round(defaultFontSize * 0.68 * 100) / 100,
            baseFontSize: defaultFontSize,
            scriptMode: 'super',
            bold: true,
            color: parseHexToPdfRgb('#b45309'),
            bgColor: parseHexToPdfRgb('#fef3c7'),
            isDynamicField: false,
          });
        }
      });
    }
  };

  while (cursor < spanEndExclusive) {
    emitInlineMarkersAt(cursor);
    if (stream[cursor] === DataStreamTreeTokenType.PAGE_BREAK) {
      out.push({ pageBreak: true });
      cursor++;
      continue;
    }

    const noteRng = noteRanges.find((r) => r.startIndex === cursor);
    if (noteRng) {
      const noteId = String(noteRng.properties?.noteId || '');
      const noteEntry = ctx?.noteById?.get(noteId);
      const markerTxt =
        stream.slice(noteRng.startIndex, noteRng.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '') ||
        noteEntry?.formattedMark ||
        '1';
      out.push({
        text: `[${markerTxt}]`,
        fontSize: Math.max(7.5, defaultFontSize * 0.76),
        bold: true,
        color: parseHexToPdfRgb('#2C53F1'),
        isDynamicField: false,
        noteRefEntry: noteEntry,
      });
      cursor = noteRng.endIndex + 1;
      continue;
    }

    if (stream[cursor] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
      const blk = customBlocks.find((b) => b.startIndex === cursor);
      if (blk) {
        if ((blk.noteType === 'footnote' || blk.noteType === 'endnote') && blk.noteId) {
          const noteEntry = ctx?.noteById?.get(blk.noteId);
          out.push({
            text: `[${noteEntry?.formattedMark || '1'}]`,
            fontSize: Math.max(7.5, defaultFontSize * 0.76),
            bold: true,
            color: parseHexToPdfRgb('#2C53F1'),
            isDynamicField: false,
            noteRefEntry: noteEntry,
          });
          cursor++;
          continue;
        }
        const med = ctx?.templateMeta?.medicalFormulas?.[blk.blockId];
        const bar = ctx?.templateMeta?.barcodeBlocks?.[blk.blockId];
        const ltx = ctx?.latexMap?.get(blk.blockId);
        const chr = ctx?.chartMap?.get(blk.blockId);
        const shp = ctx?.shapeMap?.get(blk.blockId);
        const sa = ctx?.smartArtMap?.get(blk.blockId);
        if (med) {
          out.push({
            text: med.plainSummary,
            fontSize: defaultFontSize,
            bold: false,
            color: { r: 0.06, g: 0.09, b: 0.16 },
            isDynamicField: false,
            fixedWidthPt: med.widthPt,
            fixedHeightPt: med.heightPt,
            vectorWidget: { medicalFormula: med },
          });
        } else if (bar) {
          const payload = resolveBarcodeBlockPayload(bar.spec, ctx?.resolvedData);
          out.push({
            text: payload,
            fontSize: 8.5,
            bold: false,
            color: { r: 0.06, g: 0.09, b: 0.16 },
            isDynamicField: Boolean(bar.spec.bindingPath),
            fixedWidthPt: bar.widthPt,
            fixedHeightPt: bar.heightPt,
            vectorWidget: { barcode: { entry: bar, payload } },
          });
        } else if (ltx) {
          out.push({
            text: ltx.latex,
            fontSize: defaultFontSize,
            bold: false,
            color: parseHexToPdfRgb(ltx.color || '#1B1C1F'),
            isDynamicField: false,
            fixedWidthPt: ltx.widthPt ?? 90,
            fixedHeightPt: ltx.heightPt ?? 28,
            vectorWidget: { latexFormula: ltx },
          });
        } else if (chr) {
          out.push({
            text: chr.title || 'Chart',
            fontSize: 10,
            bold: true,
            color: parseHexToPdfRgb('#1B1C1F'),
            isDynamicField: false,
            fixedWidthPt: Math.min(440, chr.width ?? 340),
            fixedHeightPt: Math.max(90, chr.height ?? 160),
            vectorWidget: { docChart: chr },
          });
        } else if (shp) {
          out.push({
            text: shp.text || 'Shape',
            fontSize: 9.5,
            bold: true,
            color: parseHexToPdfRgb(shp.textColor || '#1B1C1F'),
            isDynamicField: false,
            fixedWidthPt: shp.width ?? 120,
            fixedHeightPt: shp.height ?? 44,
            vectorWidget: { docShape: shp },
          });
        } else if (sa) {
          out.push({
            text: sa.title || 'SmartArt',
            fontSize: 10,
            bold: true,
            color: parseHexToPdfRgb('#1B1C1F'),
            isDynamicField: false,
            fixedWidthPt: Math.min(440, sa.width ?? 400),
            fixedHeightPt: Math.max(110, sa.height ?? 160),
            vectorWidget: { smartArt: sa },
          });
        } else if (ctx?.labelBadgeMap?.has(blk.blockId)) {
          const lbl = ctx.labelBadgeMap.get(blk.blockId)!;
          out.push({
            text: lbl.text,
            fontSize: 8.5,
            bold: true,
            color: parseHexToPdfRgb(lbl.color || '#2C53F1'),
            isDynamicField: false,
            fixedWidthPt: lbl.widthPt || 48,
            fixedHeightPt: lbl.heightPt || 18,
            vectorWidget: { labelBadge: lbl },
          });
        } else if (ctx?.embedBlockMap?.has(blk.blockId)) {
          const eb = ctx.embedBlockMap.get(blk.blockId)!;
          out.push({
            text: eb.title || eb.url,
            fontSize: 9.5,
            bold: true,
            color: parseHexToPdfRgb('#1B1C1F'),
            isDynamicField: false,
            fixedWidthPt: Math.min(440, eb.widthPt || 420),
            fixedHeightPt: Math.max(54, Math.min(180, eb.heightPt || 96)),
            vectorWidget: { embedBlock: eb },
          });
        } else {
          const drw = ctx?.drawings?.[blk.blockId];
          const src = drw?.source || drw?.imageSource;
          if (typeof src === 'string' && src.startsWith('data:image/') && ctx?.registerImageDataUrl) {
            const reg = ctx.registerImageDataUrl(src);
            if (reg.pdfImageName || reg.svgSource) {
              const wPt = Math.min(420, Math.max(16, Number(drw?.docTransform?.size?.width ?? 110)));
              const hPt = Math.min(320, Math.max(14, Number(drw?.docTransform?.size?.height ?? 56)));
              out.push({
                text: blk.blockId,
                fontSize: defaultFontSize,
                bold: false,
                color: { r: 0.06, g: 0.09, b: 0.16 },
                isDynamicField: Boolean(ctx?.forceDynamic),
                fixedWidthPt: wPt,
                fixedHeightPt: hPt,
                vectorWidget: {
                  inlineImage: {
                    pdfImageName: reg.pdfImageName,
                    svgSource: reg.svgSource,
                    widthPt: wPt,
                    heightPt: hPt,
                  },
                },
              });
            }
          }
        }
      }
      cursor++;
      continue;
    }

    const sdt = sdtRanges.find((r) => r.startIndex === cursor);
    if (sdt) {
      const resolved = parseSdtRangeToResolved(body, sdt);
      const rawSlice = stream.slice(sdt.startIndex, sdt.endIndex + 1);
      if (
        (resolved?.kind === 'picture' ||
          resolved?.kind === 'signature' ||
          resolved?.kind === 'group' ||
          resolved?.kind === 'richText') &&
        (rawSlice.includes(DataStreamTreeTokenType.CUSTOM_BLOCK) ||
          resolved?.kind === 'group' ||
          resolved?.kind === 'richText')
      ) {
        const nextExcl = new Set(ctx?.excludeSdtIds ?? []);
        nextExcl.add(sdt.rangeId);
        const childItems = buildStyledSegmentsForSpan(
          body,
          sdt.startIndex,
          sdt.endIndex + 1,
          defaultFontSize,
          {
            ...(ctx ?? {}),
            excludeSdtIds: nextExcl,
            forceDynamic: !resolved?.showingPlaceholder,
          }
        );
        out.push(...childItems);
        cursor = sdt.endIndex + 1;
        continue;
      }

      const rawText = rawSlice.replace(/[\r\n\u0000-\u001F]/g, '');
      if (rawText) {
        const sdtRunTs = findBodyRunStyle(body, sdt.startIndex);
        const ulSpec = resolvePdfUnderlineSpec(sdtRunTs?.ul);
        const fs = sdtRunTs?.fs ? Math.max(8, sdtRunTs.fs) : defaultFontSize;
        const isBold = sdtRunTs?.bl === 1;
        const hitRule = resolved?.matchedHighlight;
        if (fieldsOnly) {
          out.push({
            text: rawText,
            fontSize: fs,
            bold: isBold,
            color: { r: 0.06, g: 0.09, b: 0.16 },
            isDynamicField: !resolved?.showingPlaceholder,
          });
        } else if (hitRule) {
          const isWarn = hitRule.level === 'warning';
          out.push({
            text: rawText,
            fontSize: fs,
            bold: true,
            color: parseHexToPdfRgb(hitRule.textColor || (isWarn ? '#b45309' : '#b91c1c')),
            bgColor: parseHexToPdfRgb(hitRule.backgroundColor || (isWarn ? '#fef3c7' : '#fee2e2')),
            borderColor: parseHexToPdfRgb(isWarn ? '#f59e0b' : '#ef4444'),
            isDynamicField: !resolved?.showingPlaceholder,
          });
        } else {
          const chrome = resolved?.visualChrome ?? 'highlight';
          const wantUl =
            chrome === 'highlight' ||
            chrome === 'underline' ||
            Boolean(resolved?.underlineBlank) ||
            ulSpec.enabled;
          out.push({
            text: rawText,
            fontSize: fs,
            bold: isBold,
            color: resolved?.showingPlaceholder
              ? { r: 0.39, g: 0.45, b: 0.55 }
              : sdtRunTs?.cl?.rgb
                ? parseHexToPdfRgb(sdtRunTs.cl.rgb)
                : { r: 0.06, g: 0.14, b: 0.32 },
            bgColor: chrome === 'highlight' ? { r: 0.94, g: 0.96, b: 1.0 } : undefined,
            underline: wantUl,
            underlineStyle: ulSpec.enabled ? ulSpec.style : 'single',
            underlineColor: ulSpec.color,
            strikethrough: sdtRunTs?.st?.s === 1,
            isDynamicField: !resolved?.showingPlaceholder,
          });
        }
      }
      cursor = sdt.endIndex + 1;
      continue;
    }

    const nextSdtStart =
      sdtRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextNoteStart =
      noteRanges
        .filter((r) => r.startIndex > cursor)
        .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEndExclusive;
    const nextHyperlinkBoundary =
      hyperlinkRanges
        .flatMap((r) => [r.startIndex, r.endIndex + 1])
        .filter((pos) => pos > cursor && pos < spanEndExclusive)
        .sort((a, b) => a - b)[0] ?? spanEndExclusive;
    const nextBookmarkBoundary =
      (ctx?.bookmarks ?? [])
        .map((b) => b.startOffset)
        .filter((pos) => pos > cursor && pos < spanEndExclusive)
        .sort((a, b) => a - b)[0] ?? spanEndExclusive;
    const nextCommentBoundary =
      ctx?.includeComments && ctx.comments?.length
        ? ctx.comments
            .map((c) => c.endIndex + 1)
            .filter((pos) => pos > cursor && pos < spanEndExclusive)
            .sort((a, b) => a - b)[0] ?? spanEndExclusive
        : spanEndExclusive;
    const stopLimit = Math.min(
      nextSdtStart,
      nextNoteStart,
      nextHyperlinkBoundary,
      nextBookmarkBoundary,
      nextCommentBoundary
    );

    const ts = findBodyRunStyle(body, cursor);
    const curDyn = isPosDynamic(cursor);
    const activeLink = hyperlinkRanges.find(
      (r) => cursor >= r.startIndex && cursor <= r.endIndex
    );
    let endRun = cursor + 1;
    while (
      endRun < stopLimit &&
      stream[endRun] !== DataStreamTreeTokenType.PAGE_BREAK &&
      stream[endRun] !== DataStreamTreeTokenType.CUSTOM_BLOCK &&
      findBodyRunStyle(body, endRun) === ts &&
      isPosDynamic(endRun) === curDyn
    ) {
      endRun++;
    }

    const chunk = stream
      .slice(cursor, endRun)
      .replace(/\t/g, '    ')
      .replace(/[\r\n\u0000-\u0008\u000B-\u001F]/g, '');
    if (chunk) {
      const ulSpec = resolvePdfUnderlineSpec(ts?.ul);
      const rawBaseFs = ts?.fs ? Math.max(8, ts.fs) : defaultFontSize;
      const scriptMode: 'super' | 'sub' | undefined =
        ts?.va === 3 ? 'super' : ts?.va === 2 ? 'sub' : undefined;
      const effectiveFs = scriptMode ? Math.round(rawBaseFs * 0.68 * 100) / 100 : rawBaseFs;
      const safeLinkUrl = activeLink
        ? sanitizeDocHyperlinkUrl(String((activeLink.properties as any)?.url ?? ''))
        : '';
      const hasLink = Boolean(safeLinkUrl) && !fieldsOnly;
      const segColor = hasLink
        ? parseHexToPdfRgb(ts?.cl?.rgb || '#2563eb')
        : parseHexToPdfRgb(ts?.cl?.rgb);
      out.push({
        text: chunk,
        fontSize: effectiveFs,
        ...(scriptMode ? { baseFontSize: rawBaseFs, scriptMode } : {}),
        bold: ts?.bl === 1,
        color: segColor,
        bgColor: !fieldsOnly && ts?.bg?.rgb ? parseHexToPdfRgb(ts.bg.rgb) : undefined,
        underline: !fieldsOnly && (ulSpec.enabled || hasLink),
        underlineStyle: ulSpec.enabled ? ulSpec.style : 'single',
        underlineColor: ulSpec.color ?? (hasLink ? segColor : undefined),
        strikethrough: !fieldsOnly && ts?.st?.s === 1,
        isDynamicField: curDyn,
        ...(hasLink ? { hyperlinkUrl: safeLinkUrl } : {}),
      });
    }
    cursor = endRun;
  }

  emitInlineMarkersAt(spanEndExclusive);

  return out;
}

function isAsciiAlpha(ch: string): boolean {
  const c = ch.charCodeAt(0);
  return (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
}

function wrapSegmentsToLines(
  segments: IPdfStyledSegment[],
  maxWidthPt: number,
  align: 'left' | 'center' | 'right' = 'left',
  autoHyphenation = false
): IPdfWrappedLine[] {
  if (segments.length === 0) {
    return [
      {
        tokens: [],
        totalWidthPt: 0,
        lineHeightPt: 18,
        maxFontSize: 11,
        align,
      },
    ];
  }

  const lines: IPdfWrappedLine[] = [];
  let curTokens: IPdfWrappedToken[] = [];
  let curWidth = 0;
  let curMaxFs = 11;
  let curMaxFixedH = 0;

  const flushLine = () => {
    lines.push({
      tokens: curTokens,
      totalWidthPt: curWidth,
      lineHeightPt: Math.max(17, Math.round(curMaxFs * 1.62), curMaxFixedH + 6),
      maxFontSize: curMaxFs,
      align,
    });
    curTokens = [];
    curWidth = 0;
    curMaxFs = 11;
    curMaxFixedH = 0;
  };

  for (const seg of segments) {
    if (seg.bookmarkNames?.length && !seg.text && !seg.vectorWidget) {
      curTokens.push({
        text: '',
        widthPt: 0,
        fontSize: seg.fontSize,
        bold: false,
        color: seg.color,
        bookmarkNames: seg.bookmarkNames,
      });
      continue;
    }
    if (seg.vectorWidget && seg.fixedWidthPt) {
      const wPt = seg.fixedWidthPt;
      if (curWidth + wPt > maxWidthPt && curTokens.length > 0) {
        flushLine();
      }
      curTokens.push({
        text: seg.text,
        widthPt: wPt,
        fontSize: seg.fontSize,
        bold: seg.bold,
        color: seg.color,
        isDynamicField: seg.isDynamicField,
        fixedHeightPt: seg.fixedHeightPt,
        vectorWidget: seg.vectorWidget,
      });
      curWidth += wPt;
      curMaxFs = Math.max(curMaxFs, seg.fontSize);
      curMaxFixedH = Math.max(curMaxFixedH, seg.fixedHeightPt ?? 28);
      continue;
    }

    let buf = '';
    let bufW = 0;

    const pushBuf = () => {
      if (!buf) return;
      curTokens.push({
        text: buf,
        widthPt: bufW,
        fontSize: seg.fontSize,
        baseFontSize: seg.baseFontSize,
        scriptMode: seg.scriptMode,
        bold: seg.bold,
        color: seg.color,
        bgColor: seg.bgColor,
        borderColor: seg.borderColor,
        underline: seg.underline,
        underlineStyle: seg.underlineStyle,
        underlineColor: seg.underlineColor,
        strikethrough: seg.strikethrough,
        isDynamicField: seg.isDynamicField,
        noteRefEntry: seg.noteRefEntry,
        hyperlinkUrl: seg.hyperlinkUrl,
        bookmarkNames: seg.bookmarkNames,
      });
      curWidth += bufW;
      curMaxFs = Math.max(curMaxFs, seg.baseFontSize ?? seg.fontSize);
      buf = '';
      bufW = 0;
    };

    for (let i = 0; i < seg.text.length; i++) {
      const ch = seg.text[i];
      const cw = measureCharWidthPt(ch, seg.fontSize);
      if (curWidth + bufW + cw > maxWidthPt && (curTokens.length > 0 || buf.length > 0)) {
        if (autoHyphenation && isAsciiAlpha(ch)) {
          let tailAlpha = 0;
          while (tailAlpha < buf.length && isAsciiAlpha(buf[buf.length - 1 - tailAlpha])) {
            tailAlpha++;
          }
          let aheadAlpha = 0;
          while (i + aheadAlpha < seg.text.length && isAsciiAlpha(seg.text[i + aheadAlpha])) {
            aheadAlpha++;
          }
          const hyphenW = measureCharWidthPt('-', seg.fontSize);
          if (tailAlpha >= 3 && aheadAlpha >= 3 && curWidth + bufW + hyphenW <= maxWidthPt) {
            buf += '-';
            bufW += hyphenW;
            pushBuf();
            flushLine();
            buf += ch;
            bufW += cw;
            continue;
          }
          if (tailAlpha >= 4 && aheadAlpha >= 2) {
            const carryCh = buf[buf.length - 1];
            const carryW = measureCharWidthPt(carryCh, seg.fontSize);
            if (curWidth + bufW - carryW + hyphenW <= maxWidthPt) {
              buf = `${buf.slice(0, -1)}-`;
              bufW = bufW - carryW + hyphenW;
              pushBuf();
              flushLine();
              buf = carryCh + ch;
              bufW = carryW + cw;
              continue;
            }
          }
        }
        pushBuf();
        flushLine();
      }
      buf += ch;
      bufW += cw;
    }
    pushBuf();
  }

  if (curTokens.length > 0 || lines.length === 0) {
    flushLine();
  }

  return lines;
}

interface IPdfPageLinkAnnot {
  rect: [number, number, number, number];
  url: string;
  destBookmark?: {
    pageIndex: number;
    xPt: number;
    yPt: number;
  };
}

interface IPdfCompiledPage {
  ops: string[];
  pageW: number;
  pageH: number;
  watermarkOpacity?: number;
  images?: IPdfRasterImageAsset[];
  linkAnnots?: IPdfPageLinkAnnot[];
}

function emitParagraphBorderEdge(
  ops: string[],
  specStr: string | undefined,
  x1: number,
  y1: number,
  x2: number,
  y2: number
): void {
  if (!specStr || specStr === 'none') return;
  const parsed = parseParagraphBorderLine(specStr);
  if (!parsed) return;
  const rgb = parseHexToPdfRgb(parsed.color);
  const w = Math.max(0.5, parsed.widthPt || 1);
  ops.push('q');
  ops.push('% ParagraphBorder');
  ops.push(`${fmtNum(rgb.r)} ${fmtNum(rgb.g)} ${fmtNum(rgb.b)} RG ${fmtNum(w)} w`);
  if (parsed.style === 'dashed') {
    ops.push('[4 2.5] 0 d');
  }
  ops.push(`${fmtNum(x1)} ${fmtNum(y1)} m ${fmtNum(x2)} ${fmtNum(y2)} l S`);
  if (parsed.style === 'double') {
    const dx = y1 === y2 ? 0 : 2.2;
    const dy = x1 === x2 ? 0 : -2.2;
    ops.push(`${fmtNum(x1 + dx)} ${fmtNum(y1 + dy)} m ${fmtNum(x2 + dx)} ${fmtNum(y2 + dy)} l S`);
  }
  ops.push('Q');
}

function readParagraphPaginationFlags(p: any): Required<IDocParagraphPaginationSpec> {
  const custom = (p?.paragraphStyle?.yudaoPagination ?? {}) as IDocParagraphPaginationSpec;
  const ps = p?.paragraphStyle ?? {};
  return {
    keepLines: Boolean(custom.keepLines ?? ps.keepLines === BooleanNumber.TRUE),
    keepNext: Boolean(custom.keepNext ?? ps.keepNext === BooleanNumber.TRUE),
    widowControl:
      custom.widowControl !== undefined
        ? Boolean(custom.widowControl)
        : ps.widowControl !== undefined
          ? ps.widowControl === BooleanNumber.TRUE
          : false,
    pageBreakBefore: Boolean(custom.pageBreakBefore ?? ps.pageBreakBefore === BooleanNumber.TRUE),
  };
}

function paginateSingleDocToPdfPages(
  rawSnapshot: IDocumentData,
  options?: IDocPdfExportOptions,
  imageNamePrefix = 'Im'
): IPdfCompiledPage[] {
  const fieldsOnly = Boolean(options?.printFieldsOnly);
  const dynamicFieldSpans: Array<{ start: number; end: number }> = [];
  let snapshot = evaluateDocTableFormulas(
    options?.data
      ? fillDatasetIntoDocSnapshot(rawSnapshot, options.data, {
          dynamicFieldSpansOut: fieldsOnly ? dynamicFieldSpans : undefined,
        })
      : rawSnapshot
  );
  const initialPdfMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (initialPdfMeta.miniSheets && Object.keys(initialPdfMeta.miniSheets).length > 0) {
    const existingTblIds = new Set((snapshot.body?.tables ?? []).map((t) => t.tableId));
    for (const ms of Object.values(initialPdfMeta.miniSheets)) {
      if (!ms) continue;
      const expectedTblId = ms.tableId || `tbl_ms_${ms.id}`;
      if (!existingTblIds.has(expectedTblId)) {
        const ins = insertDocMiniSheetInSnapshot(
          snapshot,
          { ...ms, tableId: expectedTblId },
          ms.anchorIndex
        );
        snapshot = ins.snapshot;
        existingTblIds.add(ins.miniSheet.tableId!);
      }
    }
  }
  const templateMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const printCfg = templateMeta.printConfig ?? {};
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };
  const stream = body.dataStream || '\r\n';
  const rawStyleW = snapshot.documentStyle?.pageSize?.width ?? 595.28;
  const rawStyleH = snapshot.documentStyle?.pageSize?.height ?? 841.89;
  const portraitW = Math.min(rawStyleW, rawStyleH);
  const portraitH = Math.max(rawStyleW, rawStyleH);

  // Determine section orientations across section breaks (`sbParas` + `__trailing__`)
  const sortedParasInit = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const sbParasInit = sortedParasInit.filter((p) => (p.paragraphStyle as any)?.yudaoSectionBreakType);
  const hasExplicitTrailing = Boolean(templateMeta.sectionOrientations?.__trailing__);
  const resolveSectionOrient = (sectionIdx: number): DocPageOrientation => {
    if (sbParasInit.length === 0) {
      return (
        templateMeta.sectionOrientations?.__trailing__ ??
        templateMeta.sectionOrientations?.__default__ ??
        (rawStyleW > rawStyleH ? 'landscape' : 'portrait')
      );
    }
    if (hasExplicitTrailing) {
      if (sectionIdx < sbParasInit.length) {
        const pid = sbParasInit[sectionIdx]?.paragraphId;
        return (
          (pid && templateMeta.sectionOrientations?.[pid]) ||
          ((sbParasInit[sectionIdx]?.paragraphStyle as any)?.yudaoSectionOrientation as DocPageOrientation) ||
          'portrait'
        );
      }
      return templateMeta.sectionOrientations!.__trailing__!;
    }
    if (sectionIdx === 0) {
      return rawStyleW > rawStyleH ? 'landscape' : 'portrait';
    }
    const prevSb = sbParasInit[Math.min(sectionIdx - 1, sbParasInit.length - 1)];
    const pid = prevSb?.paragraphId;
    return (
      (pid && templateMeta.sectionOrientations?.[pid]) ||
      ((prevSb?.paragraphStyle as any)?.yudaoSectionOrientation as DocPageOrientation) ||
      (rawStyleW > rawStyleH ? 'landscape' : 'portrait')
    );
  };
  let activeSectionIdx = 0;
  const initialOrient = resolveSectionOrient(0);

  let curPageW = initialOrient === 'landscape' ? portraitH : portraitW;
  let curPageH = initialOrient === 'landscape' ? portraitW : portraitH;

  const gutterPt = Math.max(0, Number(options?.gutterPt ?? printCfg.gutterPt ?? 0) || 0);
  const gutterPosition: 'left' | 'top' =
    (options?.gutterPosition ?? printCfg.gutterPosition) === 'top' ? 'top' : 'left';
  const pagelessMode = Boolean(options?.pagelessMode ?? printCfg.pagelessMode);
  const autoHyphenation = Boolean(options?.autoHyphenation ?? printCfg.autoHyphenation);
  const lnCfg = getDocLineNumberingFromSnapshot(snapshot);
  const showLineNumbers = Boolean(
    options?.showLineNumbers ?? (lnCfg.enabled || printCfg.showLineNumbers)
  );
  const lineNumberStart = Math.max(
    1,
    Number(options?.lineNumberStart ?? lnCfg.start ?? printCfg.lineNumberStart ?? 1) || 1
  );
  const lineNumberCountBy = Math.max(
    1,
    Number(options?.lineNumberCountBy ?? lnCfg.countBy ?? printCfg.lineNumberCountBy ?? 1) || 1
  );
  const lineNumberRestart =
    options?.lineNumberRestart ?? lnCfg.restart ?? printCfg.lineNumberRestart ?? 'newPage';
  const lineNumberOffsetPt = Math.max(
    8,
    Math.min(26, Math.round(((lnCfg.distanceDxa ?? 360) / 20) * 0.55))
  );
  const pageBorder = !fieldsOnly ? (options?.pageBorder ?? printCfg.pageBorder) : undefined;
  const imageWatermarkDataUrl = fieldsOnly
    ? ''
    : String(options?.imageWatermarkDataUrl ?? printCfg.imageWatermarkDataUrl ?? '').trim();
  const imageWatermarkOpacity = Math.max(
    0.04,
    Math.min(1, Number(options?.imageWatermarkOpacity ?? printCfg.imageWatermarkOpacity ?? 0.18) || 0.18)
  );
  const imageWatermarkRotationDeg = Number(
    options?.imageWatermarkRotationDeg ?? printCfg.imageWatermarkRotationDeg ?? 0
  ) || 0;
  const imageWatermarkRepeat = Boolean(
    options?.imageWatermarkRepeat ?? printCfg.imageWatermarkRepeat
  );
  const imageWatermarkGapPt = Math.max(
    20,
    Number(options?.imageWatermarkGapPt ?? printCfg.imageWatermarkGapPt ?? 64) || 64
  );

  const marginTop = 58 + (gutterPosition === 'top' ? gutterPt : 0);
  const baseMarginBottom = pagelessMode ? -1e7 : 56;
  const marginLeft =
    (showLineNumbers && !fieldsOnly ? 76 : 58) + (gutterPosition === 'left' ? gutterPt : 0);
  const marginRight = 58;
  const getContentWidth = () => Math.max(160, curPageW - marginLeft - marginRight);
  const getUsablePageBodyH = () => Math.max(120, curPageH - marginTop - 56);

  // Multi-column layout state (`getColumnGroupConfigFromSnapshot`)
  const colCfg = !pagelessMode ? getColumnGroupConfigFromSnapshot(snapshot) : undefined;
  const colCount = colCfg && colCfg.columnCount > 1 ? colCfg.columnCount : 1;
  const colGapPt = colCfg?.gapPt ?? 24;
  const getColGeometry = () => {
    const cw = getContentWidth();
    if (colCount <= 1) {
      return { widths: [cw], lefts: [marginLeft] };
    }
    const avail = Math.max(120, cw - colGapPt * (colCount - 1));
    const ratios =
      colCfg?.widthRatios?.length === colCount
        ? colCfg.widthRatios
        : Array.from({ length: colCount }, () => 1 / colCount);
    const rSum = ratios.reduce((a, b) => a + b, 0) || 1;
    const widths = ratios.map((r) => (r / rSum) * avail);
    const lefts: number[] = [];
    let lx = marginLeft;
    for (const w of widths) {
      lefts.push(lx);
      lx += w + colGapPt;
    }
    return { widths, lefts };
  };

  // Raster & SVG image registry across this document
  const rasterAssetsByKey = new Map<string, IPdfRasterImageAsset>();
  const svgCache = new Map<string, IPdfDecodedSvgSource>();
  let imgCounter = 1;
  const registerImageDataUrl = (
    dataUrl: string,
    preferredName?: string
  ): { pdfImageName?: string; svgSource?: IPdfDecodedSvgSource } => {
    if (!dataUrl) return {};
    if (/^data:image\/svg\+xml/i.test(dataUrl)) {
      let cached = svgCache.get(dataUrl);
      if (!cached) {
        const parsed = decodeSvgDataUrl(dataUrl);
        if (parsed) {
          svgCache.set(dataUrl, parsed);
          cached = parsed;
        }
      }
      return cached ? { svgSource: cached } : {};
    }
    const existing = rasterAssetsByKey.get(dataUrl);
    if (existing) return { pdfImageName: existing.pdfName };
    const pdfName = preferredName || `${imageNamePrefix}${imgCounter++}`;
    const decoded = decodeImageDataUrlForPdf(dataUrl, pdfName);
    if (!decoded) return {};
    rasterAssetsByKey.set(dataUrl, decoded);
    return { pdfImageName: decoded.pdfName };
  };

  const redHeader = fieldsOnly
    ? ''
    : (options?.redHeaderText || options?.redHeaderTitle || printCfg.redHeaderTitle || '').trim();
  const watermark = fieldsOnly ? '' : (options?.watermarkText || printCfg.watermarkText || '').trim();
  const watermarkLayer: 'behind' | 'front' =
    (options?.watermarkLayer ?? printCfg.watermarkLayer) === 'front' ? 'front' : 'behind';
  const textWatermarkColor = options?.watermarkColor || printCfg.watermarkColor || '#94a3b8';
  const textWatermarkOpacity = Math.max(
    0.04,
    Math.min(
      1,
      Number(
        options?.watermarkOpacity ??
          printCfg.watermarkOpacity ??
          (watermarkLayer === 'front' ? 0.22 : 0.28)
      ) || 0.25
    )
  );
  const textWatermarkFs = Math.max(
    8,
    Number(options?.watermarkFontSizePt ?? printCfg.watermarkFontSizePt ?? 18) || 18
  );
  const textWatermarkRotDeg =
    options?.watermarkRotationDeg !== undefined
      ? Number(options.watermarkRotationDeg)
      : printCfg.watermarkRotationDeg !== undefined
        ? Number(printCfg.watermarkRotationDeg)
        : 30;
  const textWatermarkRepeat = (options?.watermarkRepeat ?? printCfg.watermarkRepeat) !== false;
  const textWatermarkGapPt = Math.max(
    24,
    Number(options?.watermarkGapPt ?? printCfg.watermarkGapPt ?? 130) || 130
  );
  const includeComments =
    !fieldsOnly && Boolean(options?.includeComments ?? printCfg.includeComments);
  const liveComments = listDocCommentsFromSnapshot(snapshot);
  const liveBookmarks = listDocBookmarks(snapshot);
  const straddleSeal = (options?.straddleSealText || printCfg.straddleSealText || '').trim();
  const sigImgDataUrl = String(
    options?.signatureImageDataUrl ?? printCfg.signatureImageDataUrl ?? ''
  ).trim();

  // Footnotes & Endnotes separation
  const allStructuredNotes = fieldsOnly ? [] : listDocNotesFromSnapshot(snapshot);
  const noteById = new Map<string, IDocNoteEntry>(allStructuredNotes.map((n) => [n.id, n]));
  const allFootnotes = allStructuredNotes.filter((n) => n.noteType === 'footnote');
  const allEndnotes = allStructuredNotes.filter((n) => n.noteType === 'endnote');
  const listInfoByParaId = new Map<string, IDocListParagraphInfo>(
    getDocListsFromSnapshot(snapshot).map((li) => [li.paragraphId, li])
  );

  const pageStreams: string[][] = [[]];
  const pageLinkAnnots: IPdfPageLinkAnnot[][] = [[]];
  const bookmarkDestinations = new Map<string, { pageIndex: number; xPt: number; yPt: number }>();
  const pageSizes: Array<{ w: number; h: number; hasMultiColBody?: boolean; colTopY?: number }> = [
    { w: curPageW, h: curPageH },
  ];
  let cursorY = curPageH - marginTop;
  let activeColIdx = 0;
  let currentPageColTopY = curPageH - marginTop;
  let globalLineNo = lineNumberStart;
  let lnRenderedIndex = 0;

  let currentPageFootnotes: IDocNoteEntry[] = [];
  const emittedFootnoteIds = new Set<string>();
  const getEffectiveMarginBottom = () =>
    pagelessMode ? -1e7 : baseMarginBottom + (currentPageFootnotes.length > 0 ? 14 + currentPageFootnotes.length * 14 : 0);

  const currentOps = () => pageStreams[pageStreams.length - 1];

  const flushCurrentPageFootnotes = () => {
    if (fieldsOnly || currentPageFootnotes.length === 0) return;
    const ops = currentOps();
    const fnCount = currentPageFootnotes.length;
    const blockTopY = Math.max(baseMarginBottom + 2, 42 + fnCount * 13 + 8);
    ops.push('q');
    ops.push('% FootnoteSeparator');
    ops.push('0.68 0.73 0.80 RG 0.6 w');
    ops.push(`${fmtNum(marginLeft)} ${fmtNum(blockTopY)} m ${fmtNum(marginLeft + 160)} ${fmtNum(blockTopY)} l S`);
    ops.push('Q');
    let fnY = blockTopY - 11;
    for (const fn of currentPageFootnotes) {
      const txt = `[${fn.formattedMark || fn.number}] ${fn.text}`;
      emitPdfMixedTextOps(ops, txt.slice(0, 96), marginLeft, fnY, 8.5, false, {
        r: 0.31,
        g: 0.36,
        b: 0.44,
      });
      fnY -= 12.5;
    }
    currentPageFootnotes = [];
  };

  const emitColumnSeparatorsOnCurrentPage = (topY: number, bottomY: number) => {
    if (colCount <= 1 || !colCfg?.separatorLine || fieldsOnly) return;
    const { widths, lefts } = getColGeometry();
    const ops = currentOps();
    ops.push('q');
    ops.push('% ColumnSeparator');
    ops.push('0.80 0.83 0.88 RG 0.6 w');
    for (let c = 0; c < colCount - 1; c++) {
      const sepX = lefts[c] + widths[c] + colGapPt / 2;
      ops.push(`${fmtNum(sepX)} ${fmtNum(topY)} m ${fmtNum(sepX)} ${fmtNum(bottomY)} l S`);
    }
    ops.push('Q');
  };

  const startNewPage = (overrideOrient?: DocPageOrientation, isSectionBreak = false) => {
    if (pagelessMode) return;
    if (colCount > 1 && pageSizes[pageSizes.length - 1]?.hasMultiColBody) {
      emitColumnSeparatorsOnCurrentPage(currentPageColTopY, Math.max(baseMarginBottom, 56));
    }
    flushCurrentPageFootnotes();
    if (overrideOrient === 'landscape') {
      curPageW = portraitH;
      curPageH = portraitW;
    } else if (overrideOrient === 'portrait') {
      curPageW = portraitW;
      curPageH = portraitH;
    }
    pageStreams.push([]);
    pageLinkAnnots.push([]);
    pageSizes.push({ w: curPageW, h: curPageH });
    cursorY = curPageH - marginTop;
    currentPageColTopY = cursorY;
    activeColIdx = 0;
    if (
      lineNumberRestart === 'newPage' ||
      (isSectionBreak && lineNumberRestart === 'newSection')
    ) {
      globalLineNo = lineNumberStart;
      lnRenderedIndex = 0;
    }
  };

  const advanceColumnOrPage = () => {
    if (pagelessMode) return;
    if (colCount > 1 && activeColIdx < colCount - 1) {
      pageSizes[pageSizes.length - 1].hasMultiColBody = true;
      pageSizes[pageSizes.length - 1].colTopY = currentPageColTopY;
      activeColIdx++;
      cursorY = currentPageColTopY;
      return;
    }
    startNewPage();
  };

  // Optional Page 1 Government Red-Header Banner + Double Red Vector Lines
  if (redHeader) {
    const ops = currentOps();
    const titleFs = 21;
    const titleW = measureTextWidthPt(redHeader, titleFs);
    const titleX = Math.max(marginLeft, (curPageW - titleW) / 2);
    const titleY = cursorY - titleFs;
    emitPdfMixedTextOps(ops, redHeader, titleX, titleY, titleFs, true, {
      r: 0.86,
      g: 0.15,
      b: 0.15,
    });
    const line1Y = titleY - 10;
    const line2Y = line1Y - 3.2;
    ops.push('0.86 0.15 0.15 RG');
    ops.push(`2.2 w ${fmtNum(marginLeft)} ${fmtNum(line1Y)} m ${fmtNum(curPageW - marginRight)} ${fmtNum(line1Y)} l S`);
    ops.push(`0.8 w ${fmtNum(marginLeft)} ${fmtNum(line2Y)} m ${fmtNum(curPageW - marginRight)} ${fmtNum(line2Y)} l S`);
    cursorY = line2Y - 18;
    currentPageColTopY = cursorY;
  }

  const liveCallouts = listDocCallouts(snapshot);
  const liveQuotes = listDocQuotes(snapshot);
  const liveAreas = getDocAreasFromSnapshot(snapshot).filter((a) => !a.hide);
  const areaById = new Map<string, IDocAreaRegion>(liveAreas.map((a) => [a.id, a]));
  const renderedAreaBadges = new Set<string>();
  const liveMainBadge = getDocMainBadgeFromSnapshot(snapshot);
  const spanCtxBase: ISpanBuildContext = {
    fieldsOnly,
    dynamicFieldSpans,
    templateMeta,
    resolvedData: options?.data ?? templateMeta.sampleData,
    drawings: snapshot.drawings as Record<string, any> | undefined,
    registerImageDataUrl: (url) => registerImageDataUrl(url),
    noteById,
    latexMap: new Map(listLiveLatexFormulas(snapshot).map((f) => [f.id, f])),
    chartMap: new Map(listLiveDocCharts(snapshot).map((c) => [c.id, c])),
    shapeMap: new Map(listLiveDocShapes(snapshot).map((s) => [s.id, s])),
    smartArtMap: new Map(listLiveSmartArts(snapshot).map((s) => [s.id, s])),
    labelBadgeMap: new Map(getDocLabelBadgesFromSnapshot(snapshot).map((b) => [b.id, b])),
    embedBlockMap: new Map(getDocEmbedBlocksFromSnapshot(snapshot).map((e) => [e.id, e])),
    bookmarks: liveBookmarks,
    comments: liveComments,
    includeComments,
  };

  const emitCornerBadgePdfOps = (
    ops: string[],
    badge: IDocCornerBadge,
    commentTag: string,
    defaultLeftX: number,
    defaultTopY: number
  ) => {
    const labelStr = badge.text || (badge.imageDataUrl ? 'BADGE' : '');
    if (!labelStr) return;
    const badgeW = Math.max(44, badge.widthPt ?? measureTextWidthPt(labelStr, 8.5) + 16);
    const badgeH = Math.max(16, badge.heightPt ?? 18);
    const bx = typeof badge.leftPt === 'number' ? badge.leftPt : defaultLeftX - badgeW;
    const by = typeof badge.topPt === 'number' ? curPageH - badge.topPt - badgeH : defaultTopY - badgeH;
    const bgRgb = parseHexToPdfRgb(badge.backgroundColor || '#F3F5FF');
    const bdrRgb = parseHexToPdfRgb(badge.borderColor || '#D2DAFA');
    const fgRgb = parseHexToPdfRgb(badge.color || '#2C53F1');
    ops.push('q');
    ops.push(`% ${commentTag}`);
    ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
    ops.push(`${fmtNum(bdrRgb.r)} ${fmtNum(bdrRgb.g)} ${fmtNum(bdrRgb.b)} RG 0.8 w`);
    ops.push(`${fmtNum(bx)} ${fmtNum(by)} ${fmtNum(badgeW)} ${fmtNum(badgeH)} re B`);
    const tw = measureTextWidthPt(labelStr, 8.5);
    emitPdfMixedTextOps(
      ops,
      labelStr,
      bx + Math.max(3, (badgeW - tw) / 2),
      by + badgeH / 2 - 3,
      8.5,
      true,
      fgRgb
    );
    ops.push('Q');
  };

  const renderTokensRowAt = (
    ops: string[],
    tokens: IPdfWrappedToken[],
    startX: number,
    baselineY: number,
    explicitPageIndex?: number
  ) => {
    let tokX = startX;
    const curPageIndex = explicitPageIndex ?? pageStreams.length - 1;
    for (const tok of tokens) {
      if (tok.bookmarkNames?.length) {
        for (const bmName of tok.bookmarkNames) {
          if (!bookmarkDestinations.has(bmName)) {
            bookmarkDestinations.set(bmName, {
              pageIndex: curPageIndex,
              xPt: tokX,
              yPt: baselineY + tok.fontSize + 4,
            });
          }
        }
        if (!tok.text && !tok.vectorWidget) {
          continue;
        }
      }

      if (
        explicitPageIndex === undefined &&
        tok.noteRefEntry &&
        tok.noteRefEntry.noteType === 'footnote'
      ) {
        if (!emittedFootnoteIds.has(tok.noteRefEntry.id)) {
          emittedFootnoteIds.add(tok.noteRefEntry.id);
          currentPageFootnotes.push(tok.noteRefEntry);
        }
      }

      if (fieldsOnly && !tok.isDynamicField) {
        tokX += tok.widthPt;
        continue;
      }

      if (tok.hyperlinkUrl && tok.widthPt > 0 && !fieldsOnly) {
        pageLinkAnnots[curPageIndex]!.push({
          rect: [
            Math.max(0, tokX - 1),
            Math.max(0, baselineY - 3),
            tokX + tok.widthPt + 1,
            baselineY + (tok.baseFontSize ?? tok.fontSize) + 3,
          ],
          url: tok.hyperlinkUrl,
        });
      }

      if (tok.vectorWidget) {
        emitPdfVectorWidgetOps(ops, tok.vectorWidget, tokX, baselineY, tok.widthPt);
        tokX += tok.widthPt;
        continue;
      }

      const baseFsForShift = tok.baseFontSize ?? tok.fontSize;
      const glyphY =
        tok.scriptMode === 'super'
          ? baselineY + 0.36 * baseFsForShift
          : tok.scriptMode === 'sub'
            ? baselineY - 0.18 * baseFsForShift
            : tok.noteRefEntry
              ? baselineY + 3
              : baselineY;

      if (tok.bgColor) {
        ops.push(`${fmtNum(tok.bgColor.r)} ${fmtNum(tok.bgColor.g)} ${fmtNum(tok.bgColor.b)} rg`);
        ops.push(
          `${fmtNum(tokX - 1.5)} ${fmtNum(glyphY - 2)} ${fmtNum(tok.widthPt + 3)} ${fmtNum(tok.fontSize + 3.5)} re f`
        );
      }
      if (tok.borderColor) {
        ops.push(`${fmtNum(tok.borderColor.r)} ${fmtNum(tok.borderColor.g)} ${fmtNum(tok.borderColor.b)} RG 0.7 w`);
        ops.push(
          `${fmtNum(tokX - 1.5)} ${fmtNum(glyphY - 2)} ${fmtNum(tok.widthPt + 3)} ${fmtNum(tok.fontSize + 3.5)} re S`
        );
      }

      emitPdfMixedTextOps(
        ops,
        tok.text,
        tokX,
        glyphY,
        tok.fontSize,
        tok.bold,
        tok.color
      );

      if (tok.underline) {
        emitPdfUnderlineOps(
          ops,
          tokX,
          glyphY,
          tok.widthPt,
          tok.underlineStyle ?? 'single',
          tok.underlineColor ?? tok.color
        );
      }
      if (tok.strikethrough) {
        const strikeY = glyphY + tok.fontSize * 0.34;
        ops.push(`${fmtNum(tok.color.r)} ${fmtNum(tok.color.g)} ${fmtNum(tok.color.b)} RG 0.8 w`);
        ops.push(
          `${fmtNum(tokX)} ${fmtNum(strikeY)} m ${fmtNum(tokX + tok.widthPt)} ${fmtNum(strikeY)} l S`
        );
      }

      tokX += tok.widthPt;
    }
  };

  const renderWrappedLineAt = (line: IPdfWrappedLine, xBase: number, availW: number, countLineNumber: boolean) => {
    if (!pagelessMode && cursorY - line.lineHeightPt < getEffectiveMarginBottom()) {
      advanceColumnOrPage();
    }
    if (colCount > 1) {
      pageSizes[pageSizes.length - 1].hasMultiColBody = true;
      pageSizes[pageSizes.length - 1].colTopY = currentPageColTopY;
    }
    const ops = currentOps();
    const baselineY = cursorY - line.maxFontSize;

    if (countLineNumber && showLineNumbers && !fieldsOnly && activeColIdx === 0) {
      const curLn = globalLineNo++;
      const shouldShow =
        lineNumberCountBy <= 1 ? true : curLn % lineNumberCountBy === 0;
      lnRenderedIndex++;
      if (shouldShow) {
        const lnStr = String(curLn);
        const lnW = measureTextWidthPt(lnStr, 8.5);
        ops.push(`% LineNumber:${curLn}`);
        emitPdfMixedTextOps(
          ops,
          lnStr,
          marginLeft - lineNumberOffsetPt - lnW,
          baselineY + 1,
          8.5,
          false,
          { r: 0.52, g: 0.58, b: 0.67 }
        );
      }
    }

    let lineX = xBase;
    if (line.align === 'center') {
      lineX = xBase + Math.max(0, (availW - line.totalWidthPt) / 2);
    } else if (line.align === 'right') {
      lineX = xBase + Math.max(0, availW - line.totalWidthPt);
    }

    renderTokensRowAt(ops, line.tokens, lineX, baselineY);
    cursorY -= line.lineHeightPt;
  };

  const renderParagraphBlock = (
    p: any,
    spanStart: number,
    spanEnd: number,
    nextBlockKeepMinH = 0
  ) => {
    const contentWidth = getContentWidth();
    const usablePageBodyH = getUsablePageBodyH();
    const marginBottom = getEffectiveMarginBottom();
    const { widths: colWidthsArr, lefts: colLeftsArr } = getColGeometry();
    const colBaseX = colLeftsArr[activeColIdx] ?? marginLeft;
    const colBaseW = colWidthsArr[activeColIdx] ?? contentWidth;

    const pagination = readParagraphPaginationFlags(p);
    if (!pagelessMode && pagination.pageBreakBefore && currentOps().length > 0) {
      startNewPage();
    }

    const triggerSectionBreakAfterIfNeeded = () => {
      const sbType = p?.paragraphStyle?.yudaoSectionBreakType as string | undefined;
      if (!sbType || pagelessMode) return;
      activeSectionIdx++;
      const nextOrient = resolveSectionOrient(activeSectionIdx);
      if (sbType !== 'continuous' || nextOrient !== resolveSectionOrient(activeSectionIdx - 1)) {
        startNewPage(nextOrient, true);
      } else if (lineNumberRestart === 'newSection') {
        globalLineNo = lineNumberStart;
        lnRenderedIndex = 0;
      }
    };

    const styledSep = p?.paragraphStyle?.yudaoStyledSeparator as
      | IDocStyledSeparatorEntry
      | undefined;
    if (styledSep && !fieldsOnly) {
      if (!pagelessMode && cursorY - 18 < getEffectiveMarginBottom()) {
        advanceColumnOrPage();
      }
      const ops = currentOps();
      const sepY = cursorY - 8;
      const strokeRgb = parseHexToPdfRgb(styledSep.color || '#7D8698');
      const sw = Math.max(0.6, styledSep.strokeWidthPt || 1.2);
      const x1 = colBaseX;
      const x2 = colBaseX + Math.min(colBaseW, styledSep.spanWidthPt || colBaseW);
      const ds: DocSeparatorDashStyle = styledSep.dashStyle || 'single';

      ops.push('q');
      ops.push(`% StyledSeparator:${ds}`);
      ops.push(`${fmtNum(strokeRgb.r)} ${fmtNum(strokeRgb.g)} ${fmtNum(strokeRgb.b)} RG ${fmtNum(sw)} w`);

      if (ds === 'double') {
        ops.push(`${fmtNum(x1)} ${fmtNum(sepY + 1.4)} m ${fmtNum(x2)} ${fmtNum(sepY + 1.4)} l S`);
        ops.push(`${fmtNum(x1)} ${fmtNum(sepY - 1.4)} m ${fmtNum(x2)} ${fmtNum(sepY - 1.4)} l S`);
      } else if (ds === 'wavy') {
        const step = 8;
        const amp = 2.4;
        let curWaveX = x1;
        let waveDir = 1;
        ops.push(`${fmtNum(x1)} ${fmtNum(sepY)} m`);
        while (curWaveX < x2) {
          const nx = Math.min(x2, curWaveX + step / 2);
          const cx1 = curWaveX + (nx - curWaveX) * 0.35;
          const cx2 = curWaveX + (nx - curWaveX) * 0.65;
          const cy = sepY + waveDir * amp;
          ops.push(
            `${fmtNum(cx1)} ${fmtNum(cy)} ${fmtNum(cx2)} ${fmtNum(cy)} ${fmtNum(nx)} ${fmtNum(sepY)} c`
          );
          curWaveX = nx;
          waveDir = -waveDir;
        }
        ops.push('S');
      } else {
        if (ds === 'dot') {
          ops.push('1 J [1.2 3.2] 0 d');
        } else if (ds === 'dashSmallGap') {
          ops.push('[5 2.5] 0 d');
        } else if (ds === 'dashLargeGap') {
          ops.push('[10 6] 0 d');
        } else if (ds === 'dashDot') {
          ops.push('[7 3 1.5 3] 0 d');
        } else if (ds === 'dashDotDot') {
          ops.push('[7 2.5 1.5 2.5 1.5 2.5] 0 d');
        }
        ops.push(`${fmtNum(x1)} ${fmtNum(sepY)} m ${fmtNum(x2)} ${fmtNum(sepY)} l S`);
      }

      ops.push('Q');
      cursorY -= 16;
      triggerSectionBreakAfterIfNeeded();
      return;
    }

    const dividerStyle = p?.paragraphStyle?.yudaoHorizontalDivider as
      | 'single'
      | 'double'
      | 'dashed'
      | undefined;
    if (dividerStyle && !fieldsOnly) {
      if (!pagelessMode && cursorY - 16 < getEffectiveMarginBottom()) {
        advanceColumnOrPage();
      }
      const ops = currentOps();
      const divY = cursorY - 7;
      ops.push('q');
      ops.push(`% HorizontalDivider:${dividerStyle}`);
      ops.push('0.62 0.66 0.73 RG 1 w');
      if (dividerStyle === 'dashed') {
        ops.push('[4 3] 0 d');
      }
      ops.push(`${fmtNum(colBaseX)} ${fmtNum(divY)} m ${fmtNum(colBaseX + colBaseW)} ${fmtNum(divY)} l S`);
      if (dividerStyle === 'double') {
        ops.push(
          `${fmtNum(colBaseX)} ${fmtNum(divY - 2.6)} m ${fmtNum(colBaseX + colBaseW)} ${fmtNum(divY - 2.6)} l S`
        );
      }
      ops.push('Q');
      cursorY -= 14;
      triggerSectionBreakAfterIfNeeded();
      return;
    }

    const isRtl =
      Boolean(p?.paragraphId && getDocParagraphDirection(snapshot, p.paragraphId) === 'rtl') ||
      p?.paragraphStyle?.yudaoTextDirection === 'rtl';
    const namedType = Number(p?.paragraphStyle?.namedStyleType ?? 0);
    const baseFs =
      namedType === 1
        ? 18
        : namedType === 2
          ? 15
          : namedType >= 3 && namedType <= 5
            ? 13
            : 11;
    const hAlign = p?.paragraphStyle?.horizontalAlign;
    const align: 'left' | 'center' | 'right' =
      hAlign === 2 ? 'center' : hAlign === 3 ? 'right' : isRtl ? 'right' : 'left';

    const hitCallout: IDocCalloutBlock | undefined = !fieldsOnly
      ? liveCallouts.find(
          (c) =>
            c.startIndex !== undefined &&
            c.endIndex !== undefined &&
            c.startIndex >= spanStart &&
            c.endIndex < spanEnd
        )
      : undefined;
    const hitQuote: IDocQuoteBlock | undefined = !fieldsOnly
      ? liveQuotes.find(
          (q) =>
            q.startIndex !== undefined &&
            q.endIndex !== undefined &&
            q.startIndex >= spanStart &&
            q.endIndex < spanEnd
        )
      : undefined;

    const bdrShd = !fieldsOnly
      ? (p?.paragraphStyle?.yudaoBorderShading as IDocParagraphBorderShadingSpec | undefined)
      : undefined;
    const bdrPad = bdrShd ? Math.max(2, bdrShd.paddingPt ?? 4) : 0;
    const listInfo = !fieldsOnly && p?.paragraphId ? listInfoByParaId.get(p.paragraphId) : undefined;
    const listIndent = listInfo ? (listInfo.nestingLevel + 1) * 18 : 0;

    const blockIndent = (hitCallout ? 12 : hitQuote ? 18 : 0) + bdrPad + listIndent;
    const effX = colBaseX + blockIndent;
    const effW = Math.max(60, colBaseW - blockIndent - (hitCallout ? 10 : 0) - bdrPad);

    // Tab stops with dot/hyphen/underscore leaders (`<w:tabs>` & automatic TOC dot leaders)
    const tabStops: IDocTabStop[] = Array.isArray(p?.paragraphStyle?.yudaoTabStops)
      ? [...(p.paragraphStyle.yudaoTabStops as IDocTabStop[])].sort(
          (a, b) => a.positionPt - b.positionPt
        )
      : [];
    const rawSpanText = stream.slice(spanStart, spanEnd);
    if (tabStops.length > 0 && rawSpanText.includes('\t')) {
      const subRanges: Array<{ start: number; end: number }> = [];
      let segStart = spanStart;
      for (let pos = spanStart; pos < spanEnd; pos++) {
        if (stream[pos] === '\t') {
          subRanges.push({ start: segStart, end: pos });
          segStart = pos + 1;
        }
      }
      subRanges.push({ start: segStart, end: spanEnd });

      const subWrapped = subRanges.map((rg) => {
        const segs = buildStyledSegmentsForSpan(body, rg.start, rg.end, baseFs, spanCtxBase)
          .filter((it): it is IPdfStyledSegment => 'text' in it)
          .map((s) => (namedType >= 1 && namedType <= 5 ? { ...s, bold: true } : s));
        return wrapSegmentsToLines(segs, effW, 'left', autoHyphenation)[0];
      });

      const rowLineH = Math.max(18, ...subWrapped.map((l) => l.lineHeightPt)) + bdrPad * 2;
      const keepReqH = rowLineH + 4 + (pagination.keepNext ? nextBlockKeepMinH : 0);
      if (
        !pagelessMode &&
        currentOps().length > 0 &&
        keepReqH <= usablePageBodyH &&
        cursorY - keepReqH < getEffectiveMarginBottom()
      ) {
        advanceColumnOrPage();
      } else if (!pagelessMode && cursorY - rowLineH < getEffectiveMarginBottom()) {
        advanceColumnOrPage();
      }

      const ops = currentOps();
      if (bdrShd) {
        const boxTop = cursorY + 2;
        const boxBottom = boxTop - rowLineH;
        if (bdrShd.shadingFill) {
          const shRgb = parseHexToPdfRgb(bdrShd.shadingFill);
          ops.push('% ParagraphShading');
          ops.push(`${fmtNum(shRgb.r)} ${fmtNum(shRgb.g)} ${fmtNum(shRgb.b)} rg`);
          ops.push(`${fmtNum(colBaseX)} ${fmtNum(boxBottom)} ${fmtNum(colBaseW)} ${fmtNum(rowLineH)} re f`);
        }
        emitParagraphBorderEdge(ops, bdrShd.topBorder, colBaseX, boxTop, colBaseX + colBaseW, boxTop);
        emitParagraphBorderEdge(ops, bdrShd.bottomBorder, colBaseX, boxBottom, colBaseX + colBaseW, boxBottom);
        emitParagraphBorderEdge(ops, bdrShd.leftBorder, colBaseX, boxBottom, colBaseX, boxTop);
        emitParagraphBorderEdge(
          ops,
          bdrShd.rightBorder,
          colBaseX + colBaseW,
          boxBottom,
          colBaseX + colBaseW,
          boxTop
        );
      }

      cursorY -= bdrPad;
      const maxFs = Math.max(11, ...subWrapped.map((l) => l.maxFontSize));
      const baselineY = cursorY - maxFs;

      let curX = effX;
      if (subWrapped[0]) {
        renderTokensRowAt(ops, subWrapped[0].tokens, curX, baselineY);
        curX += subWrapped[0].totalWidthPt;
      }

      for (let k = 1; k < subWrapped.length; k++) {
        const subLn = subWrapped[k];
        const ts = tabStops[Math.min(k - 1, tabStops.length - 1)];
        const stopAnchorX = Math.min(effX + effW, effX + Math.max(0, ts.positionPt));
        let targetX = stopAnchorX;
        if (ts.alignment === 'right') {
          targetX = stopAnchorX - subLn.totalWidthPt;
        } else if (ts.alignment === 'center') {
          targetX = stopAnchorX - subLn.totalWidthPt / 2;
        } else if (ts.alignment === 'decimal') {
          const joined = subLn.tokens.map((t) => t.text).join('');
          const dotIdx = joined.indexOf('.');
          const preW =
            dotIdx >= 0
              ? measureTextWidthPt(joined.slice(0, dotIdx), subLn.maxFontSize)
              : subLn.totalWidthPt;
          targetX = stopAnchorX - preW;
        }
        targetX = Math.max(curX + 8, Math.min(effX + effW - subLn.totalWidthPt, targetX));

        const leaderKind = ts.leader ?? 'none';
        if (!fieldsOnly && leaderKind !== 'none' && targetX - curX > 8) {
          const lx1 = curX + 4;
          const lx2 = targetX - 4;
          ops.push('q');
          ops.push(`% TabLeader:${leaderKind}`);
          if (leaderKind === 'dot') {
            ops.push('0.55 0.60 0.68 RG 1.1 w [1.2 3.2] 0 d');
            ops.push(`${fmtNum(lx1)} ${fmtNum(baselineY + 2)} m ${fmtNum(lx2)} ${fmtNum(baselineY + 2)} l S`);
          } else if (leaderKind === 'hyphen') {
            ops.push('0.55 0.60 0.68 RG 0.8 w [4 3] 0 d');
            ops.push(
              `${fmtNum(lx1)} ${fmtNum(baselineY + 3.2)} m ${fmtNum(lx2)} ${fmtNum(baselineY + 3.2)} l S`
            );
          } else if (leaderKind === 'underscore') {
            ops.push('0.55 0.60 0.68 RG 0.7 w');
            ops.push(
              `${fmtNum(lx1)} ${fmtNum(baselineY - 1.5)} m ${fmtNum(lx2)} ${fmtNum(baselineY - 1.5)} l S`
            );
          }
          ops.push('Q');
        }

        renderTokensRowAt(ops, subLn.tokens, targetX, baselineY);
        curX = targetX + subLn.totalWidthPt;
      }

      cursorY -= rowLineH - bdrPad + 4;
      triggerSectionBreakAfterIfNeeded();
      return;
    }

    const rawItems = buildStyledSegmentsForSpan(body, spanStart, spanEnd, baseFs, spanCtxBase);
    let pendingSegs: IPdfStyledSegment[] = [];
    let listMarkerEmitted = false;

    const flushPending = (isLastChunk: boolean) => {
      const activeColGeom = getColGeometry();
      const dynBaseX = activeColGeom.lefts[activeColIdx] ?? marginLeft;
      const dynBaseW = activeColGeom.widths[activeColIdx] ?? getContentWidth();
      const dynEffX = dynBaseX + blockIndent;
      const dynEffW = Math.max(60, dynBaseW - blockIndent - (hitCallout ? 10 : 0) - bdrPad);

      const wrapped = wrapSegmentsToLines(
        pendingSegs.map((s) =>
          namedType >= 1 && namedType <= 5
            ? { ...s, bold: true }
            : hitCallout
              ? { ...s, bgColor: undefined }
              : s
        ),
        dynEffW,
        align,
        autoHyphenation
      );

      const linesH = wrapped.reduce((acc, l) => acc + l.lineHeightPt, 0);
      const boxExtraH = hitCallout || hitQuote ? 8 : bdrShd ? bdrPad * 2 : 0;
      const paraTotalH = linesH + boxExtraH + 4;

      if (!pagelessMode && currentOps().length > 0) {
        if (
          pagination.keepLines &&
          paraTotalH <= getUsablePageBodyH() &&
          cursorY - paraTotalH < getEffectiveMarginBottom()
        ) {
          advanceColumnOrPage();
        }
        if (
          isLastChunk &&
          pagination.keepNext &&
          nextBlockKeepMinH > 0 &&
          paraTotalH + nextBlockKeepMinH <= getUsablePageBodyH() &&
          cursorY - (paraTotalH + nextBlockKeepMinH) < getEffectiveMarginBottom()
        ) {
          advanceColumnOrPage();
        }
        if (
          pagination.widowControl &&
          wrapped.length >= 2 &&
          cursorY - (wrapped[0].lineHeightPt + wrapped[1].lineHeightPt) < getEffectiveMarginBottom()
        ) {
          advanceColumnOrPage();
        }
      }

      if (isRtl) {
        currentOps().push('% Direction:rtl');
      }

      if (hitCallout || hitQuote) {
        const totalBlockH = linesH + 8;
        if (!pagelessMode && cursorY - totalBlockH < getEffectiveMarginBottom()) {
          advanceColumnOrPage();
        }
        const gNow = getColGeometry();
        const bx = gNow.lefts[activeColIdx] ?? marginLeft;
        const bw = gNow.widths[activeColIdx] ?? getContentWidth();
        const ops = currentOps();
        const boxTop = cursorY + 2;
        const boxBottom = boxTop - totalBlockH;
        if (hitCallout) {
          const bgRgb = parseHexToPdfRgb(hitCallout.backgroundColor || '#F3F5FF');
          const bdrRgb = parseHexToPdfRgb(hitCallout.borderColor || '#2C53F1');
          ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
          ops.push(`${fmtNum(bx)} ${fmtNum(boxBottom)} ${fmtNum(bw)} ${fmtNum(totalBlockH)} re f`);
          ops.push('0.82 0.85 0.98 RG 0.6 w');
          ops.push(`${fmtNum(bx)} ${fmtNum(boxBottom)} ${fmtNum(bw)} ${fmtNum(totalBlockH)} re S`);
          ops.push(`${fmtNum(bdrRgb.r)} ${fmtNum(bdrRgb.g)} ${fmtNum(bdrRgb.b)} rg`);
          ops.push(`${fmtNum(bx)} ${fmtNum(boxBottom)} 3.2 ${fmtNum(totalBlockH)} re f`);
        } else if (hitQuote) {
          const lineRgb = parseHexToPdfRgb(hitQuote.lineColor || '#2C53F1');
          ops.push(`${fmtNum(lineRgb.r)} ${fmtNum(lineRgb.g)} ${fmtNum(lineRgb.b)} rg`);
          ops.push(`${fmtNum(bx + 4)} ${fmtNum(boxBottom)} 2.8 ${fmtNum(totalBlockH)} re f`);
        }
        cursorY -= 3;
      } else if (bdrShd) {
        const totalBlockH = linesH + bdrPad * 2;
        if (!pagelessMode && cursorY - totalBlockH < getEffectiveMarginBottom()) {
          advanceColumnOrPage();
        }
        const gNow = getColGeometry();
        const bx = gNow.lefts[activeColIdx] ?? marginLeft;
        const bw = gNow.widths[activeColIdx] ?? getContentWidth();
        const ops = currentOps();
        const boxTop = cursorY + 2;
        const boxBottom = boxTop - totalBlockH;
        const hitAreaId = p?.paragraphStyle?.yudaoAreaId as string | undefined;
        const hitArea = hitAreaId ? areaById.get(hitAreaId) : undefined;
        if (hitArea) {
          ops.push(`% DocArea:${hitArea.id}:${hitArea.mode}`);
        }
        if (bdrShd.shadingFill) {
          const shRgb = parseHexToPdfRgb(bdrShd.shadingFill);
          ops.push('% ParagraphShading');
          ops.push(`${fmtNum(shRgb.r)} ${fmtNum(shRgb.g)} ${fmtNum(shRgb.b)} rg`);
          ops.push(`${fmtNum(bx)} ${fmtNum(boxBottom)} ${fmtNum(bw)} ${fmtNum(totalBlockH)} re f`);
        }
        emitParagraphBorderEdge(ops, bdrShd.topBorder, bx, boxTop, bx + bw, boxTop);
        emitParagraphBorderEdge(ops, bdrShd.bottomBorder, bx, boxBottom, bx + bw, boxBottom);
        emitParagraphBorderEdge(ops, bdrShd.leftBorder, bx, boxBottom, bx, boxTop);
        emitParagraphBorderEdge(ops, bdrShd.rightBorder, bx + bw, boxBottom, bx + bw, boxTop);
        if (hitArea?.badge && !renderedAreaBadges.has(hitArea.id)) {
          renderedAreaBadges.add(hitArea.id);
          emitCornerBadgePdfOps(
            ops,
            hitArea.badge,
            `DocAreaBadge:${hitArea.id}`,
            bx + bw - 4,
            boxTop - 2
          );
        }
        cursorY -= bdrPad;
      }

      for (let li = 0; li < wrapped.length; li++) {
        // Widow control: avoid leaving single trailing line alone on next page
        if (
          !pagelessMode &&
          pagination.widowControl &&
          wrapped.length >= 3 &&
          li === wrapped.length - 2 &&
          currentOps().length > 0 &&
          cursorY - wrapped[li].lineHeightPt >= marginBottom &&
          cursorY - wrapped[li].lineHeightPt - wrapped[li + 1].lineHeightPt < getEffectiveMarginBottom()
        ) {
          advanceColumnOrPage();
        }
        const gLine = getColGeometry();
        const lineEffX = (gLine.lefts[activeColIdx] ?? marginLeft) + blockIndent;
        const lineEffW = Math.max(
          60,
          (gLine.widths[activeColIdx] ?? getContentWidth()) - blockIndent - (hitCallout ? 10 : 0) - bdrPad
        );

        if (listInfo && !listMarkerEmitted && li === 0) {
          if (!pagelessMode && cursorY - wrapped[li].lineHeightPt < getEffectiveMarginBottom()) {
            advanceColumnOrPage();
          }
          const gM = getColGeometry();
          const mEffX = (gM.lefts[activeColIdx] ?? marginLeft) + blockIndent;
          const mOps = currentOps();
          const mBaseY = cursorY - wrapped[li].maxFontSize;
          mOps.push(`% ListMarker:${listInfo.glyphType}:lvl=${listInfo.nestingLevel}`);
          if (listInfo.glyphType === 'checkbox') {
            const boxX = mEffX - 13;
            const boxY = mBaseY;
            mOps.push('q');
            if (listInfo.checked) {
              mOps.push('0.17 0.33 0.95 rg 0.17 0.33 0.95 RG 0.8 w');
              mOps.push(`${fmtNum(boxX)} ${fmtNum(boxY)} 8.5 8.5 re B`);
              mOps.push('1 1 1 RG 1.2 w');
              mOps.push(
                `${fmtNum(boxX + 1.8)} ${fmtNum(boxY + 4.3)} m ${fmtNum(boxX + 3.8)} ${fmtNum(boxY + 2)} l ${fmtNum(boxX + 7)} ${fmtNum(boxY + 6.6)} l S`
              );
            } else {
              mOps.push('0.49 0.53 0.60 RG 0.8 w');
              mOps.push(`${fmtNum(boxX)} ${fmtNum(boxY)} 8.5 8.5 re S`);
            }
            mOps.push('Q');
          } else {
            const mW = measureTextWidthPt(listInfo.marker, baseFs);
            emitPdfMixedTextOps(
              mOps,
              listInfo.marker,
              Math.max((gM.lefts[activeColIdx] ?? marginLeft), mEffX - mW - 4),
              mBaseY,
              baseFs,
              false,
              parseHexToPdfRgb('#31363F')
            );
          }
          listMarkerEmitted = true;
          renderWrappedLineAt(
            wrapped[li],
            mEffX,
            Math.max(
              60,
              (gM.widths[activeColIdx] ?? getContentWidth()) - blockIndent - (hitCallout ? 10 : 0) - bdrPad
            ),
            true
          );
          continue;
        }

        renderWrappedLineAt(wrapped[li], lineEffX, lineEffW, true);
      }
      if (bdrShd && !hitCallout && !hitQuote) {
        cursorY -= bdrPad;
      }
      pendingSegs = [];
    };

    if (rawItems.length === 0) {
      flushPending(true);
    } else {
      for (const item of rawItems) {
        if ('pageBreak' in item && item.pageBreak) {
          if (pendingSegs.length > 0) {
            flushPending(false);
          }
          startNewPage();
        } else if ('text' in item) {
          pendingSegs.push(item);
        }
      }
      if (pendingSegs.length > 0) {
        flushPending(true);
      }
    }

    cursorY -= 4;
    triggerSectionBreakAfterIfNeeded();
  };

  const paragraphs = [...(body.paragraphs ?? [{ startIndex: Math.max(0, stream.length - 2), paragraphId: 'p0' }])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const tables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);

  const estimateNextBlockKeepMinHeight = (
    nextParaArrayIdx: number,
    nextBlockStartCursor: number,
    nextTblCandidate: (typeof tables)[number] | null,
    depth = 0
  ): number => {
    if (depth > 3) return 0;
    if (
      nextTblCandidate &&
      (nextParaArrayIdx >= paragraphs.length ||
        paragraphs[nextParaArrayIdx].startIndex >= nextTblCandidate.startIndex)
    ) {
      return 32;
    }
    if (nextParaArrayIdx >= paragraphs.length) return 0;
    const np = paragraphs[nextParaArrayIdx];
    const npNamed = Number(np?.paragraphStyle?.namedStyleType ?? 0);
    const npFs =
      npNamed === 1 ? 18 : npNamed === 2 ? 15 : npNamed >= 3 && npNamed <= 5 ? 13 : 11;
    const npSegs = buildStyledSegmentsForSpan(
      body,
      Math.max(0, nextBlockStartCursor),
      np.startIndex,
      npFs,
      spanCtxBase
    ).filter((it): it is IPdfStyledSegment => 'text' in it);
    const npWrapped = wrapSegmentsToLines(npSegs, getContentWidth(), 'left', autoHyphenation);
    const npPag = readParagraphPaginationFlags(np);
    let minH = npWrapped[0]?.lineHeightPt ?? 18;
    if (npPag.keepLines) {
      minH = npWrapped.reduce((s, l) => s + l.lineHeightPt, 0);
    } else if (npPag.widowControl && npWrapped.length >= 2) {
      minH = npWrapped[0].lineHeightPt + npWrapped[1].lineHeightPt;
    }
    minH += 6;
    if (npPag.keepNext) {
      minH += estimateNextBlockKeepMinHeight(
        nextParaArrayIdx + 1,
        np.startIndex + 1,
        nextTblCandidate,
        depth + 1
      );
    }
    return minH;
  };

  let cursor = 0;
  let tIdx = 0;
  let pIdx = 0;

  while (pIdx < paragraphs.length || tIdx < tables.length) {
    const nextTbl = tIdx < tables.length ? tables[tIdx] : null;
    const nextPara = pIdx < paragraphs.length ? paragraphs[pIdx] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.startIndex) {
        const p = paragraphs[pIdx++];
        const keepMinH = estimateNextBlockKeepMinHeight(pIdx, p.startIndex + 1, nextTbl);
        renderParagraphBlock(p, cursor, p.startIndex, keepMinH);
        cursor = p.startIndex + 1;
      }
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.endIndex) {
        pIdx++;
      }

      // Render Table with border presets, RTL column order, diagonal cell slash, verticalAlign & multi-page header repeat
      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const tblDir = getDocTableDirection(snapshot, nextTbl.tableId);
      const tblBorderPreset = templateMeta.tableBorderPresets?.[nextTbl.tableId];
      const tblColGeom = getColGeometry();
      const tblLeftBase = tblColGeom.lefts[activeColIdx] ?? marginLeft;
      const tblAvailW = tblColGeom.widths[activeColIdx] ?? getContentWidth();
      const tblColCount = Math.max(
        1,
        tblDef?.tableColumns?.length || 0,
        ...parsedRows.map((r) => r.cells.length)
      );
      const rawColWidths = Array.from(
        { length: tblColCount },
        (_, cIdx) => tblDef?.tableColumns?.[cIdx]?.size?.width?.v ?? tblAvailW / tblColCount
      );
      const sumRawW = rawColWidths.reduce((a, b) => a + b, 0) || tblAvailW;
      const colWidths = rawColWidths.map((w) => (w / sumRawW) * tblAvailW);
      const colLeftOffsets: number[] = new Array(tblColCount).fill(tblLeftBase);
      if (tblDir === 'rtl') {
        let colAccX = tblLeftBase + tblAvailW;
        for (let ci = 0; ci < tblColCount; ci++) {
          colAccX -= colWidths[ci];
          colLeftOffsets[ci] = colAccX;
        }
      } else {
        let colAccX = tblLeftBase;
        for (let ci = 0; ci < tblColCount; ci++) {
          colLeftOffsets[ci] = colAccX;
          colAccX += colWidths[ci];
        }
      }
      const hdrCount = resolveTableHeaderRowCount(snapshot, nextTbl.tableId);
      const repeatHeader = hdrCount > 0;
      const totalTableRows = parsedRows.length;

      // Pre-wrap every non-covered cell and compute exact per-row heights (`rowHeights`)
      const cellWrappedByRow: IPdfWrappedLine[][][] = parsedRows.map((rSpan, rIndex) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        const isHeaderFill = rIndex < hdrCount && repeatHeader;
        return rSpan.cells.map((cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          const master = findMergedMasterInTableRows(tblDef?.tableRows, rIndex, cIdx);
          if (
            (cellDef && (cellDef.rowSpan === 0 || cellDef.columnSpan === 0)) ||
            (master && (master.row !== rIndex || master.col !== cIdx))
          ) {
            return [];
          }
          const spanCols = master ? master.colSpan : Math.max(1, cellDef?.columnSpan ?? 1);
          let spannedW = 0;
          for (let k = 0; k < spanCols && cIdx + k < colWidths.length; k++) {
            spannedW += colWidths[cIdx + k];
          }
          if (spannedW <= 0) spannedW = tblAvailW / tblColCount;
          const cellParas = paragraphs.filter(
            (cp) => cp.startIndex >= cSpan.contentStart && cp.startIndex <= cSpan.textEndExclusive
          );
          const cellW = Math.max(24, spannedW - 10);
          if (cellParas.length > 1) {
            const allCellLines: IPdfWrappedLine[] = [];
            let pStart = cSpan.contentStart;
            for (const cp of cellParas) {
              const pSegs = buildStyledSegmentsForSpan(body, pStart, cp.startIndex, 10, spanCtxBase).filter(
                (s): s is IPdfStyledSegment => 'text' in s
              );
              allCellLines.push(
                ...wrapSegmentsToLines(
                  isHeaderFill ? pSegs.map((s) => ({ ...s, bold: true })) : pSegs,
                  cellW,
                  tblDir === 'rtl' ? 'right' : 'left',
                  autoHyphenation
                )
              );
              pStart = cp.startIndex + 1;
            }
            return allCellLines;
          }
          const segs = buildStyledSegmentsForSpan(
            body,
            cSpan.contentStart,
            cSpan.textEndExclusive,
            10,
            spanCtxBase
          ).filter((s): s is IPdfStyledSegment => 'text' in s);
          return wrapSegmentsToLines(
            isHeaderFill ? segs.map((s) => ({ ...s, bold: true })) : segs,
            cellW,
            tblDir === 'rtl' ? 'right' : 'left',
            autoHyphenation
          );
        });
      });

      const rowHeights: number[] = parsedRows.map((rSpan, rIndex) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        const defRowH = rowDef?.trHeight?.val?.v ?? 0;
        let maxSingleRowLines = 1;
        rSpan.cells.forEach((_cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          const master = findMergedMasterInTableRows(tblDef?.tableRows, rIndex, cIdx);
          if (
            (cellDef && (cellDef.rowSpan === 0 || cellDef.columnSpan === 0)) ||
            (master && (master.row !== rIndex || master.col !== cIdx))
          ) {
            return;
          }
          const effRowSpan = master ? master.rowSpan : Math.max(1, cellDef?.rowSpan ?? 1);
          if (effRowSpan === 1) {
            maxSingleRowLines = Math.max(maxSingleRowLines, cellWrappedByRow[rIndex]?.[cIdx]?.length ?? 1);
          }
        });
        return Math.max(22, defRowH, maxSingleRowLines * 15 + 8);
      });

      // Ensure multi-row master cells have enough combined vertical height across their spanned rows
      parsedRows.forEach((rSpan, rIndex) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        rSpan.cells.forEach((_cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          const master = findMergedMasterInTableRows(tblDef?.tableRows, rIndex, cIdx);
          if (
            (cellDef && (cellDef.rowSpan === 0 || cellDef.columnSpan === 0)) ||
            (master && (master.row !== rIndex || master.col !== cIdx))
          ) {
            return;
          }
          const effRowSpan = master ? master.rowSpan : Math.max(1, cellDef?.rowSpan ?? 1);
          if (effRowSpan > 1) {
            const endRow = Math.min(totalTableRows - 1, rIndex + effRowSpan - 1);
            let curSum = 0;
            for (let rr = rIndex; rr <= endRow; rr++) curSum += rowHeights[rr]!;
            const needed = (cellWrappedByRow[rIndex]?.[cIdx]?.length ?? 1) * 15 + 8;
            if (needed > curSum) {
              rowHeights[endRow] = rowHeights[endRow]! + (needed - curSum);
            }
          }
        });
      });

      const emitPdfCellBorderEdge = (
        ops: string[],
        customEdge: IDocCellBorderEdgeSpec | undefined,
        defaultOn: boolean,
        x1: number,
        y1: number,
        x2: number,
        y2: number,
        doubleShiftX: number,
        doubleShiftY: number
      ) => {
        if (customEdge) {
          if (customEdge.style === 'none' || customEdge.widthPt === 0) return;
          const rgb = parseHexToPdfRgb(customEdge.color || '#cbd5e1');
          const lw = Math.max(0.4, customEdge.widthPt ?? 0.6);
          ops.push('q');
          ops.push(`${fmtNum(rgb.r)} ${fmtNum(rgb.g)} ${fmtNum(rgb.b)} RG ${fmtNum(lw)} w`);
          if (customEdge.style === 'dashed') {
            ops.push('[3 2] 0 d');
          } else if (customEdge.style === 'dotted') {
            ops.push('[1.2 1.8] 0 d');
          }
          ops.push(`${fmtNum(x1)} ${fmtNum(y1)} m ${fmtNum(x2)} ${fmtNum(y2)} l S`);
          if (customEdge.style === 'double') {
            ops.push(
              `${fmtNum(x1 + doubleShiftX)} ${fmtNum(y1 + doubleShiftY)} m ${fmtNum(x2 + doubleShiftX)} ${fmtNum(y2 + doubleShiftY)} l S`
            );
          }
          ops.push('Q');
          return;
        }
        if (!defaultOn) return;
        ops.push('q');
        ops.push('0.78 0.82 0.87 RG 0.6 w');
        if (tblBorderPreset === 'dash') {
          ops.push('[3 2] 0 d');
        }
        ops.push(`${fmtNum(x1)} ${fmtNum(y1)} m ${fmtNum(x2)} ${fmtNum(y2)} l S`);
        ops.push('Q');
      };

      let currentPageSliceStartRow = 0;

      const drawTableRow = (
        rSpan: (typeof parsedRows)[number],
        rIndex: number,
        isHeaderFill: boolean,
        isRepeatingClone = false
      ) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        const rowHeight = rowHeights[rIndex] ?? 22;

        if (!pagelessMode && !isRepeatingClone && cursorY - rowHeight < getEffectiveMarginBottom()) {
          advanceColumnOrPage();
          currentPageSliceStartRow = rIndex;
          if (repeatHeader && rIndex >= hdrCount) {
            for (let hr = 0; hr < Math.min(hdrCount, parsedRows.length); hr++) {
              drawTableRow(parsedRows[hr], hr, true, true);
            }
          }
        }

        // Determine last row of this table that fits on the current page (`pageEndRow`)
        let pageEndRow = rIndex;
        if (!isRepeatingClone) {
          let simY = cursorY - rowHeight;
          while (
            pageEndRow + 1 < totalTableRows &&
            (pagelessMode || simY - (rowHeights[pageEndRow + 1] ?? 22) >= getEffectiveMarginBottom())
          ) {
            simY -= rowHeights[pageEndRow + 1] ?? 22;
            pageEndRow++;
          }
        } else {
          pageEndRow = Math.min(totalTableRows - 1, Math.max(rIndex, hdrCount - 1));
        }

        const ops = currentOps();
        const rowTop = cursorY;

        rSpan.cells.forEach((_cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          const master = findMergedMasterInTableRows(tblDef?.tableRows, rIndex, cIdx);
          const isContinuationAtPageTop =
            !isRepeatingClone &&
            rIndex === currentPageSliceStartRow &&
            Boolean(master && master.row < rIndex && master.col === cIdx);

          if (
            !isContinuationAtPageTop &&
            ((cellDef && (cellDef.rowSpan === 0 || cellDef.columnSpan === 0)) ||
              (master && (master.row !== rIndex || master.col !== cIdx)))
          ) {
            // Covered/shadow cell: skip completely so zero interior horizontal/vertical border lines cut through merged region!
            return;
          }

          const masterRowIdx = master ? master.row : rIndex;
          const masterColIdx = master ? master.col : cIdx;
          const masterCellDef =
            tblDef?.tableRows?.[masterRowIdx]?.tableCells?.[masterColIdx] ?? cellDef;
          const cellProps = getDocTableCellProperties(
            snapshot,
            nextTbl.tableId,
            masterRowIdx,
            masterColIdx
          );
          const spanCols = master ? master.colSpan : Math.max(1, cellDef?.columnSpan ?? 1);
          const effRowSpan = master ? master.rowSpan : Math.max(1, cellDef?.rowSpan ?? 1);
          const mergeLastRow = Math.min(totalTableRows - 1, masterRowIdx + effRowSpan - 1);
          const sliceEndRow = Math.min(pageEndRow, mergeLastRow);

          let mergedHeight = 0;
          for (let rr = rIndex; rr <= sliceEndRow; rr++) {
            mergedHeight += rowHeights[rr] ?? 22;
          }
          if (mergedHeight <= 0) mergedHeight = rowHeight;

          const cellBottom = rowTop - mergedHeight;

          let cellW = 0;
          for (let k = 0; k < spanCols && cIdx + k < colWidths.length; k++) {
            cellW += colWidths[cIdx + k];
          }
          if (cellW <= 0) cellW = tblAvailW / tblColCount;
          const cellLeft =
            tblDir === 'rtl'
              ? (colLeftOffsets[Math.min(colLeftOffsets.length - 1, cIdx + spanCols - 1)] ?? tblLeftBase)
              : (colLeftOffsets[cIdx] ?? tblLeftBase + (cIdx * tblAvailW) / tblColCount);

          if (!fieldsOnly) {
            const bgHex =
              cellProps?.backgroundColor ||
              masterCellDef?.backgroundColor?.rgb ||
              (isHeaderFill ? '#f1f5f9' : undefined);
            if (bgHex) {
              const bgRgb = parseHexToPdfRgb(bgHex);
              ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
              ops.push(`${fmtNum(cellLeft)} ${fmtNum(cellBottom)} ${fmtNum(cellW)} ${fmtNum(mergedHeight)} re f`);
            }

            const cellBorders: IDocTableCellBorders | undefined = cellProps?.borders;
            const hasAnyCustomBorder = Boolean(
              cellBorders &&
                (cellBorders.top || cellBorders.bottom || cellBorders.left || cellBorders.right)
            );
            if (tblBorderPreset !== 'empty' || hasAnyCustomBorder) {
              if (tblBorderPreset) ops.push(`% TableBorderPreset:${tblBorderPreset}`);
              const isOuterTop = masterRowIdx === 0;
              const isOuterBot = sliceEndRow === totalTableRows - 1;
              const isOuterLeft = cIdx === 0;
              const isOuterRight = cIdx + spanCols >= tblColCount;

              let defTop = true;
              let defBot = true;
              let defLeft = true;
              let defRight = true;
              if (tblBorderPreset === 'empty') {
                defTop = defBot = defLeft = defRight = false;
              } else if (tblBorderPreset === 'external') {
                defTop = isOuterTop;
                defBot = isOuterBot;
                defLeft = isOuterLeft;
                defRight = isOuterRight;
              } else if (tblBorderPreset === 'internal') {
                defTop = !isOuterTop;
                defBot = !isOuterBot;
                defLeft = !isOuterLeft;
                defRight = !isOuterRight;
              }

              emitPdfCellBorderEdge(
                ops,
                cellBorders?.top,
                defTop,
                cellLeft,
                rowTop,
                cellLeft + cellW,
                rowTop,
                0,
                -1.6
              );
              emitPdfCellBorderEdge(
                ops,
                cellBorders?.bottom,
                defBot,
                cellLeft,
                cellBottom,
                cellLeft + cellW,
                cellBottom,
                0,
                1.6
              );
              emitPdfCellBorderEdge(
                ops,
                cellBorders?.left,
                defLeft,
                cellLeft,
                cellBottom,
                cellLeft,
                rowTop,
                1.6,
                0
              );
              emitPdfCellBorderEdge(
                ops,
                cellBorders?.right,
                defRight,
                cellLeft + cellW,
                cellBottom,
                cellLeft + cellW,
                rowTop,
                -1.6,
                0
              );
            }

            const diagDownSpec =
              cellProps?.diagonalDown ??
              cellBorders?.diagonalDown ??
              (cellProps?.slashType === 'back' || cellProps?.slashType === 'both'
                ? { style: 'single' as const, widthPt: 0.7, color: '#94A3B8' }
                : undefined);
            const diagUpSpec =
              cellProps?.diagonalUp ??
              cellBorders?.diagonalUp ??
              (cellProps?.slashType === 'forward' || cellProps?.slashType === 'both'
                ? { style: 'single' as const, widthPt: 0.7, color: '#94A3B8' }
                : undefined);
            const hasDiagDown = Boolean(
              diagDownSpec && diagDownSpec.style !== 'none' && diagDownSpec.widthPt !== 0
            );
            const hasDiagUp = Boolean(
              diagUpSpec && diagUpSpec.style !== 'none' && diagUpSpec.widthPt !== 0
            );

            if (!isContinuationAtPageTop && (hasDiagDown || hasDiagUp)) {
              const slashLabel =
                cellProps?.slashType && cellProps.slashType !== 'none'
                  ? cellProps.slashType
                  : hasDiagDown && hasDiagUp
                    ? 'both'
                    : hasDiagDown
                      ? 'tl2br'
                      : 'tr2bl';
              ops.push('q');
              ops.push(`% CellSlash:${slashLabel}`);
              if (hasDiagDown && diagDownSpec) {
                const rgb = parseHexToPdfRgb(diagDownSpec.color || '#94A3B8');
                const w = Math.max(0.4, diagDownSpec.widthPt ?? 0.75);
                ops.push('q');
                ops.push(`${fmtNum(rgb.r)} ${fmtNum(rgb.g)} ${fmtNum(rgb.b)} RG ${fmtNum(w)} w`);
                if (diagDownSpec.style === 'dashed') ops.push('[4 2] 0 d');
                else if (diagDownSpec.style === 'dotted') ops.push('[1.2 2.4] 0 d');
                ops.push(
                  `${fmtNum(cellLeft)} ${fmtNum(rowTop)} m ${fmtNum(cellLeft + cellW)} ${fmtNum(cellBottom)} l S`
                );
                ops.push('Q');
              }
              if (hasDiagUp && diagUpSpec) {
                const rgb = parseHexToPdfRgb(diagUpSpec.color || '#94A3B8');
                const w = Math.max(0.4, diagUpSpec.widthPt ?? 0.75);
                ops.push('q');
                ops.push(`${fmtNum(rgb.r)} ${fmtNum(rgb.g)} ${fmtNum(rgb.b)} RG ${fmtNum(w)} w`);
                if (diagUpSpec.style === 'dashed') ops.push('[4 2] 0 d');
                else if (diagUpSpec.style === 'dotted') ops.push('[1.2 2.4] 0 d');
                ops.push(
                  `${fmtNum(cellLeft + cellW)} ${fmtNum(rowTop)} m ${fmtNum(cellLeft)} ${fmtNum(cellBottom)} l S`
                );
                ops.push('Q');
              }
              ops.push('Q');
            }
          }

          if (!isContinuationAtPageTop) {
            const lines = cellWrappedByRow[rIndex]?.[cIdx] ?? [];
            const textBlockH = lines.length * 15;
            let textY = rowTop - 13;
            if (cellProps?.verticalAlign === 'center') {
              textY = rowTop - Math.max(12, (mergedHeight - textBlockH) / 2 + 10);
            } else if (cellProps?.verticalAlign === 'bottom') {
              textY = cellBottom + Math.max(5, textBlockH - 5);
            }
            for (const ln of lines) {
              const tx =
                ln.align === 'right'
                  ? cellLeft + Math.max(5, cellW - 5 - ln.totalWidthPt)
                  : cellLeft + 5;
              renderTokensRowAt(ops, ln.tokens, tx, textY);
              textY -= 15;
            }
          }
        });

        cursorY -= rowHeight;
      };

      parsedRows.forEach((rSpan, rIndex) => {
        drawTableRow(rSpan, rIndex, rIndex < hdrCount && repeatHeader);
      });
      cursorY -= 8;

      cursor = nextTbl.endIndex;
      tIdx++;
      continue;
    }

    if (nextPara) {
      pIdx++;
      const keepMinH = estimateNextBlockKeepMinHeight(pIdx, nextPara.startIndex + 1, nextTbl);
      renderParagraphBlock(nextPara, Math.max(0, cursor), nextPara.startIndex, keepMinH);
      cursor = nextPara.startIndex + 1;
    }
  }

  // Emit column separators on final body page if multi-column
  if (colCount > 1 && pageSizes[pageSizes.length - 1]?.hasMultiColBody) {
    emitColumnSeparatorsOnCurrentPage(currentPageColTopY, Math.max(baseMarginBottom, 56));
  }

  // Render any standalone `YUDAO_DOCS_SMARTART` diagrams stored in metadata without inline `\b` customBlocks
  if (!fieldsOnly && templateMeta.smartArts) {
    const inlineBlockIds = new Set((body.customBlocks ?? []).map((b) => b.blockId));
    for (const [saId, saSpec] of Object.entries(templateMeta.smartArts)) {
      if (!saSpec || inlineBlockIds.has(saId)) continue;
      const saH = Math.max(110, saSpec.height ?? 160);
      const saW = Math.min(getContentWidth(), saSpec.width ?? 400);
      if (!pagelessMode && cursorY - (saH + 12) < getEffectiveMarginBottom()) {
        startNewPage();
      }
      const ops = currentOps();
      const boxBottom = cursorY - saH - 4;
      emitPdfSmartArtWidgetOps(ops, saSpec, marginLeft, boxBottom, saW);
      cursorY = boxBottom - 8;
    }
  }

  // Render handwritten signature (`signatureImageDataUrl`) at sign-off when provided
  if (sigImgDataUrl) {
    const sigReg = registerImageDataUrl(sigImgDataUrl);
    if (sigReg.pdfImageName || sigReg.svgSource) {
      const sigH = 44;
      const sigW = 112;
      if (!pagelessMode && cursorY - (sigH + 16) < getEffectiveMarginBottom()) {
        startNewPage();
      }
      const ops = currentOps();
      cursorY -= 8;
      const sigRightX = curPageW - marginRight;
      const sigImgX = sigRightX - sigW;
      const sigBottomY = cursorY - sigH;
      ops.push('% HandwrittenSignature');
      if (!fieldsOnly) {
        const lbl = '签署人手写签名：';
        const lw = measureTextWidthPt(lbl, 10);
        emitPdfMixedTextOps(ops, lbl, sigImgX - lw - 6, sigBottomY + 14, 10, true, {
          r: 0.2,
          g: 0.25,
          b: 0.33,
        });
      }
      if (sigReg.pdfImageName) {
        ops.push('q');
        ops.push(
          `${fmtNum(sigW)} 0 0 ${fmtNum(sigH)} ${fmtNum(sigImgX)} ${fmtNum(sigBottomY)} cm /${sigReg.pdfImageName} Do`
        );
        ops.push('Q');
      } else if (sigReg.svgSource) {
        emitDecodedSvgOps(ops, sigReg.svgSource, sigImgX, sigBottomY, sigW, sigH);
      }
      cursorY = sigBottomY - 8;
    }
  }

  // Flush any remaining footnotes (including unreferenced `snapshot.notes` footnotes) onto the bottom of the current page
  if (!fieldsOnly) {
    for (const fn of allFootnotes) {
      if (!emittedFootnoteIds.has(fn.id)) {
        emittedFootnoteIds.add(fn.id);
        currentPageFootnotes.push(fn);
      }
    }
    flushCurrentPageFootnotes();
  }

  // Render document-end endnotes (`allEndnotes`)
  if (!fieldsOnly && allEndnotes.length > 0) {
    activeColIdx = 0;
    cursorY -= 8;
    if (!pagelessMode && cursorY < getEffectiveMarginBottom() + 42) startNewPage();
    const ops = currentOps();
    ops.push('% EndnotesSection');
    ops.push('0.75 0.79 0.85 RG 0.6 w [3 2] 0 d');
    ops.push(`${fmtNum(marginLeft)} ${fmtNum(cursorY)} m ${fmtNum(marginLeft + getContentWidth())} ${fmtNum(cursorY)} l S`);
    ops.push('[] 0 d');
    cursorY -= 14;
    emitPdfMixedTextOps(ops, '尾注', marginLeft, cursorY, 10.5, true, parseHexToPdfRgb('#1B1C1F'));
    cursorY -= 6;
    for (const en of allEndnotes) {
      if (!en.text) continue;
      const wrapped = wrapSegmentsToLines(
        [
          {
            text: `[${en.formattedMark || en.number}] ${en.text}`,
            fontSize: 9,
            bold: false,
            color: { r: 0.35, g: 0.41, b: 0.49 },
          },
        ],
        getContentWidth(),
        'left',
        autoHyphenation
      );
      for (const ln of wrapped) {
        renderWrappedLineAt(ln, marginLeft, getContentWidth(), false);
      }
    }
  }

  // Render optional Comments Summary (`includeComments === true`)
  if (includeComments && liveComments.length > 0) {
    activeColIdx = 0;
    cursorY -= 8;
    if (!pagelessMode && cursorY < getEffectiveMarginBottom() + 42) startNewPage();
    const ops = currentOps();
    ops.push('% CommentsSection');
    ops.push('0.89 0.90 0.92 RG 0.6 w');
    ops.push(
      `${fmtNum(marginLeft)} ${fmtNum(cursorY)} m ${fmtNum(marginLeft + getContentWidth())} ${fmtNum(cursorY)} l S`
    );
    cursorY -= 14;
    emitPdfMixedTextOps(
      ops,
      `文档批注 (${liveComments.length})`,
      marginLeft,
      cursorY,
      10.5,
      true,
      parseHexToPdfRgb('#1B1C1F')
    );
    cursorY -= 6;
    liveComments.forEach((cmt, cIdx) => {
      const statusTag = cmt.resolved ? ' [已解决]' : '';
      const quoteStr = cmt.quoteText ? `「${cmt.quoteText}」 ` : '';
      const summaryLines = [
        `[C${cIdx + 1}] ${cmt.author}${statusTag}: ${quoteStr}${cmt.content}`,
        ...(cmt.replies ?? []).map((rep) => `    -> ${rep.author}: ${rep.content}`),
      ];
      for (const lineStr of summaryLines) {
        const wrapped = wrapSegmentsToLines(
          [
            {
              text: lineStr,
              fontSize: 9,
              bold: false,
              color: parseHexToPdfRgb('#31363F'),
            },
          ],
          getContentWidth(),
          'left',
          autoHyphenation
        );
        for (const ln of wrapped) {
          renderWrappedLineAt(ln, marginLeft, getContentWidth(), false);
        }
      }
    });
  }

  // Pageless continuous height adjustment on single continuous page
  if (pagelessMode && pageStreams.length === 1) {
    const shiftY = 56 - cursorY;
    pageSizes[0].h = Math.max(240, curPageH + shiftY);
    pageStreams[0] = [
      '% PagelessMode:true',
      'q',
      `1 0 0 1 0 ${fmtNum(shiftY)} cm`,
      ...pageStreams[0],
      'Q',
    ];
    for (const annot of pageLinkAnnots[0] ?? []) {
      annot.rect[1] += shiftY;
      annot.rect[3] += shiftY;
    }
    for (const dest of bookmarkDestinations.values()) {
      if (dest.pageIndex === 0) {
        dest.yPt += shiftY;
      }
    }
  }

  // Register real Image Watermark (`imageWatermarkDataUrl`: PNG/JPEG XObject `/ImWm` or real SVG!)
  const wmAsset = imageWatermarkDataUrl
    ? registerImageDataUrl(imageWatermarkDataUrl, `${imageNamePrefix}Wm`)
    : {};

  // Page numbering formatter (`arabic` | `chinese`, `fromPageNo`, `startPageNo`, `pageNumberFormat`, `pageNumberAlign`)
  const pageNumberFormat = options?.pageNumberFormat ?? printCfg.pageNumberFormat;
  const pageNumberType = options?.pageNumberType ?? printCfg.pageNumberType ?? 'arabic';
  const pageNumberAlign = options?.pageNumberAlign ?? printCfg.pageNumberAlign ?? 'center';
  const fromPageNo = Math.max(1, Number(options?.fromPageNo ?? printCfg.fromPageNo ?? 1) || 1);
  const startPageNo = Math.max(1, Number(options?.startPageNo ?? printCfg.startPageNo ?? 1) || 1);
  const toChinesePageNumber = (num: number): string => {
    const digits = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    if (num <= 0) return '零';
    if (num < 10) return digits[num];
    if (num === 10) return '十';
    if (num < 20) return `十${digits[num % 10]}`;
    if (num < 100) {
      const tens = Math.floor(num / 10);
      const ones = num % 10;
      return `${digits[tens]}十${ones === 0 ? '' : digits[ones]}`;
    }
    return String(num);
  };
  const toRomanPageNumber = (num: number, upper: boolean): string => {
    if (num <= 0 || num >= 4000) return String(num);
    const pairs: Array<[number, string]> = [
      [1000, 'M'],
      [900, 'CM'],
      [500, 'D'],
      [400, 'CD'],
      [100, 'C'],
      [90, 'XC'],
      [50, 'L'],
      [40, 'XL'],
      [10, 'X'],
      [9, 'IX'],
      [5, 'V'],
      [4, 'IV'],
      [1, 'I'],
    ];
    let rem = Math.floor(num);
    let out = '';
    for (const [val, sym] of pairs) {
      while (rem >= val) {
        out += sym;
        rem -= val;
      }
    }
    return upper ? out : out.toLowerCase();
  };
  const fmtPgToken = (num: number) =>
    pageNumberType === 'chinese' ? toChinesePageNumber(num) : String(num);
  const formatDynamicFieldPageNumber = (num: number, rawInstr: string): string => {
    if (/\\?\*\s*ROMAN\b/.test(rawInstr)) return toRomanPageNumber(num, true);
    if (/\\?\*\s*roman\b/.test(rawInstr)) return toRomanPageNumber(num, false);
    if (/\\?\*\s*CHINESENUM/i.test(rawInstr)) return toChinesePageNumber(num);
    if (/\\?\*\s*ARABIC\b/i.test(rawInstr)) return String(num);
    return fmtPgToken(num);
  };

  const docStyle = snapshot.documentStyle ?? {};
  const useFirstPageHf = docStyle.useFirstPageHeaderFooter === BooleanNumber.TRUE;
  const useEvenOddHf = docStyle.evenAndOddHeaders === BooleanNumber.TRUE;

  const resolvePageHeaderBody = (pageIndex: number): IDocumentBody | undefined => {
    const hdrs = snapshot.headers;
    if (!hdrs) return undefined;
    if (pageIndex === 0 && useFirstPageHf) {
      const firstId = docStyle.firstPageHeaderId;
      return (firstId ? hdrs[firstId]?.body : undefined) ?? hdrs.firstPageHeader?.body;
    }
    if (useEvenOddHf && (pageIndex + 1) % 2 === 0) {
      const evenId = docStyle.evenPageHeaderId;
      const evenBody = (evenId ? hdrs[evenId]?.body : undefined) ?? hdrs.evenPageHeader?.body;
      if (evenBody) return evenBody;
    }
    const defId = docStyle.defaultHeaderId;
    if (defId && hdrs[defId]?.body) return hdrs[defId]!.body;
    if (hdrs.defaultHeader?.body) return hdrs.defaultHeader.body;
    const fallbackKey = Object.keys(hdrs).find(
      (k) => k !== 'firstPageHeader' && k !== 'evenPageHeader'
    );
    return fallbackKey ? hdrs[fallbackKey]?.body : Object.values(hdrs)[0]?.body;
  };

  const resolvePageFooterBody = (pageIndex: number): IDocumentBody | undefined => {
    const ftrs = snapshot.footers;
    if (!ftrs) return undefined;
    if (pageIndex === 0 && useFirstPageHf) {
      const firstId = docStyle.firstPageFooterId;
      return (firstId ? ftrs[firstId]?.body : undefined) ?? ftrs.firstPageFooter?.body;
    }
    if (useEvenOddHf && (pageIndex + 1) % 2 === 0) {
      const evenId = docStyle.evenPageFooterId;
      const evenBody = (evenId ? ftrs[evenId]?.body : undefined) ?? ftrs.evenPageFooter?.body;
      if (evenBody) return evenBody;
    }
    const defId = docStyle.defaultFooterId;
    if (defId && ftrs[defId]?.body) return ftrs[defId]!.body;
    if (ftrs.defaultFooter?.body) return ftrs.defaultFooter.body;
    const fallbackKey = Object.keys(ftrs).find(
      (k) => k !== 'firstPageFooter' && k !== 'evenPageFooter'
    );
    return fallbackKey ? ftrs[fallbackKey]?.body : Object.values(ftrs)[0]?.body;
  };

  const materializeHeaderFooterPageFields = (
    rawStoryBody: IDocumentBody,
    logicalPageNo: number,
    totalPageCount: number
  ): IDocumentBody => {
    let nextBody = Tools.deepClone(rawStoryBody);
    const dynamicRanges = [...(nextBody.customRanges ?? [])]
      .map((r) => ({ range: r, instr: extractDocFieldInstruction(r) }))
      .filter((item): item is { range: NonNullable<IDocumentBody['customRanges']>[number]; instr: string } => {
        if (!item.instr) return false;
        const firstTok = (item.instr.trim().replace(/^\\+/, '').split(/[\s\\]+/)[0] || '').toUpperCase();
        return firstTok === 'PAGE' || firstTok === 'NUMPAGES' || firstTok === 'SECTIONPAGES';
      })
      .sort((a, b) => b.range.startIndex - a.range.startIndex);

    for (const { range, instr } of dynamicRanges) {
      const firstTok = (instr.trim().replace(/^\\+/, '').split(/[\s\\]+/)[0] || '').toUpperCase();
      const evaluated =
        firstTok === 'PAGE'
          ? formatDynamicFieldPageNumber(logicalPageNo, instr)
          : formatDynamicFieldPageNumber(totalPageCount, instr);
      const existingTs = findBodyRunStyle(nextBody, range.startIndex);
      const isEditorFieldHighlight =
        existingTs?.bg?.rgb?.toLowerCase() === '#f3f5ff' &&
        existingTs?.cl?.rgb?.toLowerCase() === '#2c53f1' &&
        !(range.properties as any)?.field?.preserveStyle;
      const cleanStyle: ITextStyle | undefined = isEditorFieldHighlight
        ? {
            ...existingTs,
            cl: undefined,
            bg: undefined,
          }
        : existingTs;
      nextBody = spliceDocumentBodySpan(nextBody, range.startIndex, range.endIndex, evaluated, {
        targetRangeId: range.rangeId,
        updatedRangeProperties: range.properties,
        ...(cleanStyle ? { textStyle: cleanStyle } : {}),
      });
    }
    return nextBody;
  };

  const renderStorySegmentIntoMarginOps = (
    targetOps: string[],
    rawStoryBody: IDocumentBody,
    role: 'header' | 'footer',
    pageIndex: number,
    pgW: number,
    pgH: number,
    logicalPageNo: number,
    totalPageCount: number
  ): boolean => {
    const resolvedStory = materializeHeaderFooterPageFields(
      rawStoryBody,
      logicalPageNo,
      totalPageCount
    );
    const storyStream = resolvedStory.dataStream || '';
    const hasVisibleText =
      storyStream.replace(/[\r\n\u0000-\u001F]/g, '').trim().length > 0;
    const hasInlineBlocks = (resolvedStory.customBlocks ?? []).length > 0;
    if (!hasVisibleText && !hasInlineBlocks) return false;

    const availW = Math.max(120, pgW - marginLeft - marginRight);
    const hfCtx: ISpanBuildContext = {
      ...spanCtxBase,
      dynamicFieldSpans: [],
      bookmarks: [],
      comments: [],
      includeComments: false,
    };

    const collectedRows: Array<
      | { kind: 'single'; line: IPdfWrappedLine; xBase: number; width: number }
      | {
          kind: 'columns';
          cells: Array<{ line: IPdfWrappedLine; xBase: number; width: number }>;
          lineHeightPt: number;
          maxFontSize: number;
        }
    > = [];

    const storyTables = [...(resolvedStory.tables ?? [])].sort(
      (a, b) => a.startIndex - b.startIndex
    );
    const isOffsetInStoryTable = (offset: number) =>
      storyTables.some((t) => offset >= t.startIndex && offset < t.endIndex);

    const storyParas = [...(resolvedStory.paragraphs ?? [])].sort(
      (a, b) => a.startIndex - b.startIndex
    );

    type StoryItem =
      | { kind: 'table'; pos: number; tbl: NonNullable<IDocumentBody['tables']>[number] }
      | { kind: 'para'; pos: number; pStart: number; pEnd: number; para: any };
    const storyItems: StoryItem[] = [];
    for (const tbl of storyTables) {
      storyItems.push({ kind: 'table', pos: tbl.startIndex, tbl });
    }
    for (let pi = 0; pi < storyParas.length; pi++) {
      const para = storyParas[pi]!;
      const pEnd = para.startIndex;
      if (isOffsetInStoryTable(pEnd)) continue;
      let pStart = pi === 0 ? 0 : storyParas[pi - 1]!.startIndex + 1;
      for (const tbl of storyTables) {
        if (tbl.endIndex > pStart && tbl.endIndex <= pEnd) {
          pStart = tbl.endIndex;
        }
      }
      if (pEnd < pStart) continue;
      storyItems.push({ kind: 'para', pos: pStart, pStart, pEnd, para });
    }
    storyItems.sort((a, b) => a.pos - b.pos);

    const normalizeHfSegments = (segs: Array<IPdfStyledSegment | { pageBreak: true }>): IPdfStyledSegment[] =>
      segs
        .filter((it): it is IPdfStyledSegment => 'text' in it)
        .map((s) => {
          const isDefaultDark =
            Math.abs(s.color.r - 0.06) < 0.01 &&
            Math.abs(s.color.g - 0.09) < 0.01 &&
            Math.abs(s.color.b - 0.16) < 0.01;
          return isDefaultDark
            ? { ...s, color: { r: 0.35, g: 0.41, b: 0.49 } }
            : s;
        });

    for (const item of storyItems) {
      if (item.kind === 'table') {
        const parsedRows = parseTableRowsInStream(
          storyStream,
          item.tbl.startIndex,
          item.tbl.endIndex
        );
        const tblDef = snapshot.tableSource?.[item.tbl.tableId];
        for (const rSpan of parsedRows) {
          if (rSpan.cells.length === 0) continue;
          const rawColWidths = rSpan.cells.map((_, ci) =>
            Math.max(24, Number(tblDef?.tableColumns?.[ci]?.size?.width?.v ?? availW / rSpan.cells.length))
          );
          const sumW = rawColWidths.reduce((a, b) => a + b, 0) || 1;
          let curCellX = marginLeft;
          const rowCells: Array<{ line: IPdfWrappedLine; xBase: number; width: number }> = [];
          let maxLh = 12;
          let maxFs = 9;
          rSpan.cells.forEach((cell, ci) => {
            const cw = (rawColWidths[ci]! / sumW) * availW;
            const cellParas = storyParas.filter(
              (cp) => cp.startIndex >= cell.contentStart && cp.startIndex < cell.cellEndInclusive
            );
            const hAlign = cellParas[0]?.paragraphStyle?.horizontalAlign;
            const cellAlign: 'left' | 'center' | 'right' =
              hAlign === 2 ? 'center' : hAlign === 3 ? 'right' : 'left';
            const segs = normalizeHfSegments(
              buildStyledSegmentsForSpan(resolvedStory, cell.contentStart, cell.textEndExclusive, 9, hfCtx)
            );
            const wrapped = wrapSegmentsToLines(segs, Math.max(24, cw - 4), cellAlign, autoHyphenation);
            const firstLine = wrapped[0]!;
            maxLh = Math.max(maxLh, Math.min(20, firstLine.lineHeightPt * 0.78));
            maxFs = Math.max(maxFs, firstLine.maxFontSize);
            rowCells.push({ line: firstLine, xBase: curCellX, width: cw });
            curCellX += cw;
          });
          collectedRows.push({
            kind: 'columns',
            cells: rowCells,
            lineHeightPt: maxLh,
            maxFontSize: maxFs,
          });
        }
      } else {
        const rawSlice = storyStream.slice(item.pStart, item.pEnd);
        if (
          rawSlice.replace(/[\r\n\u0000-\u001F]/g, '').trim().length === 0 &&
          !rawSlice.includes(DataStreamTreeTokenType.CUSTOM_BLOCK)
        ) {
          continue;
        }
        const hAlign = item.para?.paragraphStyle?.horizontalAlign;
        const align: 'left' | 'center' | 'right' =
          hAlign === 2 ? 'center' : hAlign === 3 ? 'right' : 'left';

        if (rawSlice.includes('\t')) {
          const tabRanges: Array<{ start: number; end: number }> = [];
          let segSt = item.pStart;
          for (let pos = item.pStart; pos < item.pEnd; pos++) {
            if (storyStream[pos] === '\t') {
              tabRanges.push({ start: segSt, end: pos });
              segSt = pos + 1;
            }
          }
          tabRanges.push({ start: segSt, end: item.pEnd });
          const zoneCount = tabRanges.length;
          const zoneCells: Array<{ line: IPdfWrappedLine; xBase: number; width: number }> = [];
          let maxFs = 9;
          tabRanges.forEach((rg, zIdx) => {
            const zAlign: 'left' | 'center' | 'right' =
              zoneCount === 2
                ? zIdx === 0
                  ? 'left'
                  : 'right'
                : zIdx === 0
                  ? 'left'
                  : zIdx === zoneCount - 1
                    ? 'right'
                    : 'center';
            const segs = normalizeHfSegments(
              buildStyledSegmentsForSpan(resolvedStory, rg.start, rg.end, 9, hfCtx)
            );
            const ln = wrapSegmentsToLines(segs, availW, zAlign, autoHyphenation)[0]!;
            maxFs = Math.max(maxFs, ln.maxFontSize);
            zoneCells.push({ line: ln, xBase: marginLeft, width: availW });
          });
          collectedRows.push({
            kind: 'columns',
            cells: zoneCells,
            lineHeightPt: Math.max(12, Math.round(maxFs * 1.35)),
            maxFontSize: maxFs,
          });
        } else {
          const segs = normalizeHfSegments(
            buildStyledSegmentsForSpan(resolvedStory, item.pStart, item.pEnd, 9, hfCtx)
          );
          const wrappedLines = wrapSegmentsToLines(segs, availW, align, autoHyphenation);
          for (const ln of wrappedLines) {
            if (ln.tokens.length === 0) continue;
            collectedRows.push({
              kind: 'single',
              line: ln,
              xBase: marginLeft,
              width: availW,
            });
          }
        }
      }
    }

    if (collectedRows.length === 0) return false;

    targetOps.push('q');
    targetOps.push(`% DocStory:${role}:page=${pageIndex + 1}`);
    const marginDist =
      role === 'header'
        ? Math.max(16, Math.min(42, Number(docStyle.marginHeader ?? 24) || 24))
        : Math.max(18, Math.min(40, Number(docStyle.marginFooter ?? 24) || 24));
    let rowY =
      role === 'header'
        ? pgH - marginDist - 9
        : marginDist + (collectedRows.length - 1) * 12;

    for (const row of collectedRows) {
      if (row.kind === 'single') {
        const ln = row.line;
        let lx = row.xBase;
        if (ln.align === 'center') {
          lx = row.xBase + Math.max(0, (row.width - ln.totalWidthPt) / 2);
        } else if (ln.align === 'right') {
          lx = row.xBase + Math.max(0, row.width - ln.totalWidthPt);
        }
        renderTokensRowAt(targetOps, ln.tokens, lx, rowY, pageIndex);
        rowY -= Math.max(12, Math.min(18, ln.lineHeightPt * 0.78));
      } else {
        for (const cell of row.cells) {
          const ln = cell.line;
          if (ln.tokens.length === 0) continue;
          let lx = cell.xBase;
          if (ln.align === 'center') {
            lx = cell.xBase + Math.max(0, (cell.width - ln.totalWidthPt) / 2);
          } else if (ln.align === 'right') {
            lx = cell.xBase + Math.max(0, cell.width - ln.totalWidthPt);
          }
          renderTokensRowAt(targetOps, ln.tokens, lx, rowY, pageIndex);
        }
        rowY -= row.lineHeightPt;
      }
    }
    targetOps.push('Q');
    return true;
  };

  // Decorate every finalized page with Binding Gutter, Page Border, Real Image/Text Watermark, Header/Footer & Sliced Straddle Seal!
  const totalPages = pageStreams.length;
  const effectiveTotalNumbered = Math.max(1, totalPages - (fromPageNo - 1) + (startPageNo - 1));

  for (let pageIdx = 0; pageIdx < totalPages; pageIdx++) {
    const pgW = pageSizes[pageIdx]?.w ?? curPageW;
    const pgH = pageSizes[pageIdx]?.h ?? curPageH;
    const logicalPageNo = Math.max(1, pageIdx + 1 - (fromPageNo - 1) + (startPageNo - 1));
    const preOps: string[] = [];
    const postOps: string[] = [];

    // 0. Binding Gutter metadata & subtle guide line
    if (gutterPt > 0 && !fieldsOnly) {
      preOps.push(`% BindingGutter:${gutterPosition}:${fmtNum(gutterPt)}`);
      preOps.push('q 0.89 0.90 0.92 RG 0.5 w [3 3] 0 d');
      if (gutterPosition === 'left') {
        preOps.push(`${fmtNum(gutterPt)} 20 m ${fmtNum(gutterPt)} ${fmtNum(pgH - 20)} l S`);
      } else {
        preOps.push(
          `20 ${fmtNum(pgH - gutterPt)} m ${fmtNum(pgW - 20)} ${fmtNum(pgH - gutterPt)} l S`
        );
      }
      preOps.push('Q');
    }

    const wmOpsTarget = watermarkLayer === 'front' ? postOps : preOps;

    // 1a. Real Image Watermark (`imageWatermarkDataUrl` + `/GSWm` transparency + PNG/JPEG XObject or SVG)
    if (imageWatermarkDataUrl && (wmAsset.pdfImageName || wmAsset.svgSource)) {
      wmOpsTarget.push('q');
      wmOpsTarget.push(`% WatermarkLayer:${watermarkLayer}`);
      wmOpsTarget.push(`/GSWm gs % ImageWatermark opacity=${fmtNum(imageWatermarkOpacity)}`);
      const rad = (imageWatermarkRotationDeg * Math.PI) / 180;
      const cosA = Math.cos(rad);
      const sinA = Math.sin(rad);

      const emitOneWmTile = (cx: number, cy: number, tileW: number, tileH: number) => {
        wmOpsTarget.push('q');
        if (Math.abs(imageWatermarkRotationDeg) > 0.01) {
          wmOpsTarget.push(
            `${fmtNum(cosA)} ${fmtNum(sinA)} ${fmtNum(-sinA)} ${fmtNum(cosA)} ${fmtNum(cx)} ${fmtNum(cy)} cm`
          );
          if (wmAsset.pdfImageName) {
            wmOpsTarget.push(
              `${fmtNum(tileW)} 0 0 ${fmtNum(tileH)} ${fmtNum(-tileW / 2)} ${fmtNum(-tileH / 2)} cm /${wmAsset.pdfImageName} Do`
            );
          } else if (wmAsset.svgSource) {
            emitDecodedSvgOps(wmOpsTarget, wmAsset.svgSource, -tileW / 2, -tileH / 2, tileW, tileH);
          }
        } else if (wmAsset.pdfImageName) {
          wmOpsTarget.push(
            `${fmtNum(tileW)} 0 0 ${fmtNum(tileH)} ${fmtNum(cx - tileW / 2)} ${fmtNum(cy - tileH / 2)} cm /${wmAsset.pdfImageName} Do`
          );
        } else if (wmAsset.svgSource) {
          emitDecodedSvgOps(wmOpsTarget, wmAsset.svgSource, cx - tileW / 2, cy - tileH / 2, tileW, tileH);
        }
        wmOpsTarget.push('Q');
      };

      if (imageWatermarkRepeat) {
        const tileW = 130;
        const tileH = 78;
        const stepX = tileW + imageWatermarkGapPt;
        const stepY = tileH + imageWatermarkGapPt;
        for (let wy = 90; wy < pgH - 40; wy += stepY) {
          for (let wx = 90; wx < pgW - 40; wx += stepX) {
            emitOneWmTile(wx, wy, tileW, tileH);
          }
        }
      } else {
        emitOneWmTile(pgW / 2, pgH / 2, 220, 120);
      }
      wmOpsTarget.push('Q');
    }

    // 1b. Tiled or Centered Diagonal Anti-Counterfeit Watermark (`watermarkText` supporting `{pageNo}` / `{pageCount}` & `/GSWm`)
    if (watermark) {
      const resolvedWm = watermark
        .replace(/\{pageNo\}/g, fmtPgToken(logicalPageNo))
        .replace(/\{pageCount\}/g, fmtPgToken(effectiveTotalNumbered));
      const wmRgb = parseHexToPdfRgb(textWatermarkColor);
      const wmRad = (textWatermarkRotDeg * Math.PI) / 180;
      const wmCos = Math.cos(wmRad);
      const wmSin = Math.sin(wmRad);
      wmOpsTarget.push('q');
      wmOpsTarget.push(`% WatermarkLayer:${watermarkLayer}`);
      wmOpsTarget.push(`/GSWm gs % TextWatermark opacity=${fmtNum(textWatermarkOpacity)}`);
      wmOpsTarget.push(`${fmtNum(wmRgb.r)} ${fmtNum(wmRgb.g)} ${fmtNum(wmRgb.b)} rg`);
      if (textWatermarkRepeat) {
        const stepY = Math.max(120, textWatermarkGapPt + textWatermarkFs * 2);
        const stepX = Math.max(150, textWatermarkGapPt + 80);
        for (let wy = 160; wy < pgH - 40; wy += stepY) {
          for (let wx = 90; wx < pgW - 40; wx += stepX) {
            wmOpsTarget.push(
              `BT /F3 ${fmtNum(textWatermarkFs)} Tf ${fmtNum(wmCos)} ${fmtNum(wmSin)} ${fmtNum(-wmSin)} ${fmtNum(wmCos)} ${fmtNum(wx)} ${fmtNum(wy)} Tm ${encodeUtf16BeHexWithBom(resolvedWm)} Tj ET`
            );
          }
        }
      } else {
        const estW = measureTextWidthPt(resolvedWm, textWatermarkFs);
        const cx = pgW / 2 - (estW / 2) * wmCos;
        const cy = pgH / 2 - (estW / 2) * wmSin;
        wmOpsTarget.push(
          `BT /F3 ${fmtNum(textWatermarkFs)} Tf ${fmtNum(wmCos)} ${fmtNum(wmSin)} ${fmtNum(-wmSin)} ${fmtNum(wmCos)} ${fmtNum(cx)} ${fmtNum(cy)} Tm ${encodeUtf16BeHexWithBom(resolvedWm)} Tj ET`
        );
      }
      wmOpsTarget.push('Q');
    }

    // 2. Page Border (`pageBorder`)
    if (
      pageBorder &&
      pageBorder.style !== 'none' &&
      (pageBorder.scope !== 'firstPageOnly' || pageIdx === 0)
    ) {
      const bm = Math.max(8, pageBorder.marginPt ?? 24);
      const bw = Math.max(0.5, pageBorder.widthPt || 1);
      const bRgb = parseHexToPdfRgb(pageBorder.color || '#1B1C1F');
      const bStyle = pageBorder.style || 'single';
      postOps.push('q');
      postOps.push(`% PageBorder:${bStyle}`);
      if (bStyle === 'dashed') {
        postOps.push('[5 3] 0 d');
      }
      postOps.push(`${fmtNum(bRgb.r)} ${fmtNum(bRgb.g)} ${fmtNum(bRgb.b)} RG ${fmtNum(bw)} w`);
      postOps.push(
        `${fmtNum(bm)} ${fmtNum(bm)} ${fmtNum(pgW - bm * 2)} ${fmtNum(pgH - bm * 2)} re S`
      );
      if (bStyle === 'double') {
        const inset = bm + 3.2;
        postOps.push(
          `${fmtNum(inset)} ${fmtNum(inset)} ${fmtNum(pgW - inset * 2)} ${fmtNum(pgH - inset * 2)} re S`
        );
      }
      postOps.push('Q');
    }

    // 3. Cross-Page Vector Straddle Seal (`straddleSealText`) sliced `[i/N, (i+1)/N]` on right margin!
    if (straddleSeal) {
      const sealRadius = 56;
      const sealDiameter = sealRadius * 2;
      const sliceWidth = sealDiameter / totalPages;
      const clipX = pgW - sliceWidth;
      const sealCy = pgH * 0.48;
      const clipY = sealCy - sealRadius - 4;
      const sealCx = pgW + sealRadius - (pageIdx + 1) * sliceWidth;

      postOps.push('q');
      postOps.push(`% StraddleSeal slice [${pageIdx}/${totalPages}, ${pageIdx + 1}/${totalPages}]`);
      postOps.push(
        `${fmtNum(clipX)} ${fmtNum(clipY)} ${fmtNum(sliceWidth)} ${fmtNum(sealDiameter + 8)} re W n`
      );
      postOps.push('0.86 0.15 0.15 RG');
      postOps.push('0.86 0.15 0.15 rg');
      postOps.push('2.6 w');
      emitBezierCirclePath(postOps, sealCx, sealCy, 54);
      postOps.push('S');
      postOps.push('0.9 w');
      emitBezierCirclePath(postOps, sealCx, sealCy, 49);
      postOps.push('S');
      emitFivePointStarFill(postOps, sealCx, sealCy + 2, 16, 6.5);

      const topLabel = straddleSeal.slice(0, 10);
      const topLabelW = measureTextWidthPt(topLabel, 9.5);
      emitPdfMixedTextOps(
        postOps,
        topLabel,
        sealCx - topLabelW / 2,
        sealCy + 24,
        9.5,
        true,
        { r: 0.86, g: 0.15, b: 0.15 }
      );
      const subLabel = '合同骑缝专用章';
      const subLabelW = measureTextWidthPt(subLabel, 8.5);
      emitPdfMixedTextOps(
        postOps,
        subLabel,
        sealCx - subLabelW / 2,
        sealCy - 32,
        8.5,
        true,
        { r: 0.86, g: 0.15, b: 0.15 }
      );
      postOps.push('Q');
    }

    // 3b. Document Main Corner Badge (`mainBadge` on Page 1)
    if (pageIdx === 0 && liveMainBadge && !fieldsOnly) {
      const defaultBadgeRightX =
        liveMainBadge.position === 'top-left'
          ? marginLeft + (liveMainBadge.widthPt ?? 80)
          : pgW - marginRight;
      emitCornerBadgePdfOps(
        postOps,
        liveMainBadge,
        'DocMainBadge',
        defaultBadgeRightX,
        pgH - 18
      );
    }

    // 3c. Freehand Graffiti Vector Annotation Layer (`m ... l S`)
    const pageStrokes = !fieldsOnly
      ? (templateMeta.graffitiStrokes ?? []).filter(
          (s) => s.pageIndex === pageIdx && s.points.length > 0
        )
      : [];
    for (const stroke of pageStrokes) {
      const sRgb = parseHexToPdfRgb(stroke.color || '#2C53F1');
      const sw = Math.max(0.5, stroke.widthPt || 1.8);
      postOps.push('q');
      postOps.push(`% GraffitiStroke:${stroke.id}:page=${pageIdx}`);
      postOps.push('1 J 1 j');
      postOps.push(`${fmtNum(sRgb.r)} ${fmtNum(sRgb.g)} ${fmtNum(sRgb.b)} RG ${fmtNum(sw)} w`);
      if (stroke.points.length === 1) {
        const p0 = stroke.points[0];
        const py0 = pgH - p0.yPt;
        postOps.push(`${fmtNum(p0.xPt)} ${fmtNum(py0)} m ${fmtNum(p0.xPt + 0.5)} ${fmtNum(py0)} l S`);
      } else {
        const segOps = stroke.points.map((pt, idx) => {
          const py = pgH - pt.yPt;
          return `${fmtNum(pt.xPt)} ${fmtNum(py)} ${idx === 0 ? 'm' : 'l'}`;
        });
        postOps.push(`${segOps.join(' ')} S`);
      }
      postOps.push('Q');
    }

    // 4a. Document Header & Footer Stories (`snapshot.headers` / `snapshot.footers` with per-page `PAGE` & `NUMPAGES`)
    let renderedExplicitDocFooter = false;
    if (!fieldsOnly && !pagelessMode) {
      const pageHdrBody = resolvePageHeaderBody(pageIdx);
      if (pageHdrBody) {
        renderStorySegmentIntoMarginOps(
          postOps,
          pageHdrBody,
          'header',
          pageIdx,
          pgW,
          pgH,
          logicalPageNo,
          totalPages
        );
      }
      const pageFtrBody = resolvePageFooterBody(pageIdx);
      if (pageFtrBody) {
        renderedExplicitDocFooter = renderStorySegmentIntoMarginOps(
          postOps,
          pageFtrBody,
          'footer',
          pageIdx,
          pgW,
          pgH,
          logicalPageNo,
          totalPages
        );
      }
    }

    // 4b. Synthetic Page Footer (`Page i / N` or explicit `options.pageNumberFormat`)
    const hasExplicitOptionPageFormat = Boolean(options?.pageNumberFormat);
    const shouldShowFooter =
      (!renderedExplicitDocFooter || hasExplicitOptionPageFormat) &&
      (fieldsOnly
        ? options?.showPageFooter === true
        : !pagelessMode && options?.showPageFooter !== false) &&
      pageIdx + 1 >= fromPageNo;
    if (shouldShowFooter) {
      const fmtTemplate = pageNumberFormat || 'Page {pageNo} / {pageCount}';
      const footerLabel = fmtTemplate
        .replace(/\{pageNo\}/g, fmtPgToken(logicalPageNo))
        .replace(/\{pageCount\}/g, fmtPgToken(effectiveTotalNumbered));
      const fw = measureTextWidthPt(footerLabel, 9);
      const fx =
        pageNumberAlign === 'left'
          ? marginLeft
          : pageNumberAlign === 'right'
            ? pgW - marginRight - fw
            : (pgW - fw) / 2;
      const syntheticFooterY = renderedExplicitDocFooter ? 12 : 26;
      emitPdfMixedTextOps(
        postOps,
        footerLabel,
        fx,
        syntheticFooterY,
        9,
        false,
        { r: 0.45, g: 0.51, b: 0.59 }
      );
    }

    pageStreams[pageIdx] = [...preOps, ...pageStreams[pageIdx], ...postOps];
  }

  const allDocImages = Array.from(rasterAssetsByKey.values());
  const effectiveGsWmOpacity = imageWatermarkDataUrl
    ? imageWatermarkOpacity
    : watermark
      ? textWatermarkOpacity
      : undefined;

  return pageStreams.map((ops, idx) => {
    const resolvedAnnots = (pageLinkAnnots[idx] ?? []).map((ann) => {
      if (ann.url.startsWith('#') && ann.url.length > 1) {
        const dest = bookmarkDestinations.get(ann.url.slice(1));
        if (dest) {
          return { ...ann, destBookmark: dest };
        }
      }
      return ann;
    });
    return {
      ops,
      pageW: pageSizes[idx]?.w ?? curPageW,
      pageH: pageSizes[idx]?.h ?? curPageH,
      watermarkOpacity: effectiveGsWmOpacity,
      images: allDocImages.length > 0 ? allDocImages : undefined,
      linkAnnots: resolvedAnnots.length > 0 ? resolvedAnnots : undefined,
    };
  });
}

function escapePdfLiteralString(raw: string): string {
  return raw
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)')
    .replace(/[\r\n]/g, '');
}

function compilePdfPagesToBinary(pages: IPdfCompiledPage[], title: string): Uint8Array {
  const totalPages = Math.max(1, pages.length);
  const safePages: IPdfCompiledPage[] =
    pages.length > 0 ? pages : [{ ops: [], pageW: 595.28, pageH: 841.89 }];

  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const objOffsets: number[] = [0]; // index 0 unused (free entry)
  let byteOffset = 0;

  const appendRaw = (str: string) => {
    const encoded = encoder.encode(str);
    chunks.push(encoded);
    byteOffset += encoded.byteLength;
  };

  const appendBytes = (raw: Uint8Array) => {
    chunks.push(raw);
    byteOffset += raw.byteLength;
  };

  const writeObj = (id: number, bodyStr: string) => {
    objOffsets[id] = byteOffset;
    appendRaw(`${id} 0 obj\n${bodyStr}\nendobj\n`);
  };

  const writeBinaryStreamObj = (id: number, dictStr: string, rawBytes: Uint8Array) => {
    objOffsets[id] = byteOffset;
    appendRaw(`${id} 0 obj\n${dictStr}\nstream\n`);
    appendBytes(rawBytes);
    appendRaw('\nendstream\nendobj\n');
  };

  appendRaw('%PDF-1.4\n%\u00E2\u00E3\u00CF\u00D3\n');

  const pageObjIds = Array.from({ length: totalPages }, (_, k) => 9 + k * 2);
  let nextDynamicObjId = 9 + totalPages * 2;

  // Deduplicate raster image XObjects across all pages
  const uniqueImages = new Map<string, IPdfRasterImageAsset>();
  for (const pg of safePages) {
    for (const img of pg.images ?? []) {
      if (!uniqueImages.has(img.pdfName)) {
        uniqueImages.set(img.pdfName, img);
      }
    }
  }
  const imageObjIdByName = new Map<string, { imgObjId: number; smaskObjId?: number }>();
  for (const [pdfName, img] of uniqueImages.entries()) {
    const smaskObjId = img.smaskBytes ? nextDynamicObjId++ : undefined;
    const imgObjId = nextDynamicObjId++;
    imageObjIdByName.set(pdfName, { imgObjId, smaskObjId });
  }
  const pageAnnotObjIds: number[][] = safePages.map((pg) =>
    (pg.linkAnnots ?? []).map(() => nextDynamicObjId++)
  );

  writeObj(1, '<< /Type /Catalog /Pages 2 0 R >>');
  writeObj(
    2,
    `<< /Type /Pages /Count ${totalPages} /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(' ')}] >>`
  );
  writeObj(3, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  writeObj(4, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
  writeObj(
    5,
    '<< /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [-250 -143 600 857] /ItalicAngle 0 /Ascent 857 /Descent -143 /CapHeight 857 /StemV 91 >>'
  );
  writeObj(
    6,
    '<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /FontDescriptor 5 0 R /DW 1000 >>'
  );
  writeObj(
    7,
    '<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UTF16-H /DescendantFonts [6 0 R] >>'
  );
  writeObj(
    8,
    `<< /Title ${encodeUtf16BeHexWithBom(title || 'Contract Document')} /Producer (Yudao Univer Docs Pure-TS PDF 1.4 Compiler) >>`
  );

  for (let k = 0; k < totalPages; k++) {
    const pg = safePages[k];
    const pageObjId = 9 + k * 2;
    const streamObjId = 10 + k * 2;
    const streamContent = pg.ops.join('\n');
    const streamByteLen = encoder.encode(streamContent).byteLength;
    const extGStateEntry =
      pg.watermarkOpacity !== undefined
        ? ` /ExtGState << /GSWm << /Type /ExtGState /ca ${fmtNum(pg.watermarkOpacity)} /CA ${fmtNum(pg.watermarkOpacity)} >> >>`
        : '';
    const xObjectEntries = (pg.images ?? [])
      .map((im) => {
        const ref = imageObjIdByName.get(im.pdfName);
        return ref ? `/${im.pdfName} ${ref.imgObjId} 0 R` : '';
      })
      .filter(Boolean);
    const xObjectDict =
      xObjectEntries.length > 0 ? ` /XObject << ${xObjectEntries.join(' ')} >>` : '';
    const pAnnotIds = pageAnnotObjIds[k] ?? [];
    const annotsDict =
      pAnnotIds.length > 0
        ? ` /Annots [${pAnnotIds.map((aid) => `${aid} 0 R`).join(' ')}]`
        : '';

    writeObj(
      pageObjId,
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fmtNum(pg.pageW)} ${fmtNum(pg.pageH)}] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 7 0 R >>${extGStateEntry}${xObjectDict} >>${annotsDict} /Contents ${streamObjId} 0 R >>`
    );
    writeObj(streamObjId, `<< /Length ${streamByteLen} >>\nstream\n${streamContent}\nendstream`);
  }

  for (let k = 0; k < totalPages; k++) {
    const pg = safePages[k]!;
    const pAnnotIds = pageAnnotObjIds[k] ?? [];
    const annots = pg.linkAnnots ?? [];
    for (let ai = 0; ai < annots.length; ai++) {
      const ann = annots[ai]!;
      const annotObjId = pAnnotIds[ai]!;
      const [x1, y1, x2, y2] = ann.rect;
      const rectStr = `[${fmtNum(x1)} ${fmtNum(y1)} ${fmtNum(x2)} ${fmtNum(y2)}]`;
      if (ann.destBookmark) {
        const destPageIdx = Math.min(totalPages - 1, Math.max(0, ann.destBookmark.pageIndex));
        const destPageObjId = pageObjIds[destPageIdx]!;
        writeObj(
          annotObjId,
          `<< /Type /Annot /Subtype /Link /Rect ${rectStr} /Border [0 0 0] /Dest [${destPageObjId} 0 R /XYZ ${fmtNum(ann.destBookmark.xPt)} ${fmtNum(ann.destBookmark.yPt)} null] >>`
        );
      } else if (ann.url.startsWith('#')) {
        const destPageObjId = pageObjIds[0]!;
        writeObj(
          annotObjId,
          `<< /Type /Annot /Subtype /Link /Rect ${rectStr} /Border [0 0 0] /Dest [${destPageObjId} 0 R /XYZ 0 ${fmtNum(pg.pageH)} null] >>`
        );
      } else {
        const safeUri = escapePdfLiteralString(sanitizeDocHyperlinkUrl(ann.url));
        writeObj(
          annotObjId,
          `<< /Type /Annot /Subtype /Link /Rect ${rectStr} /Border [0 0 0] /A << /Type /Action /S /URI /URI (${safeUri}) >> >>`
        );
      }
    }
  }

  for (const [pdfName, img] of uniqueImages.entries()) {
    const ids = imageObjIdByName.get(pdfName)!;
    if (ids.smaskObjId && img.smaskBytes) {
      writeBinaryStreamObj(
        ids.smaskObjId,
        `<< /Type /XObject /Subtype /Image /Width ${img.widthPx} /Height ${img.heightPx} /ColorSpace /DeviceGray /BitsPerComponent 8 /Length ${img.smaskBytes.byteLength} >>`,
        img.smaskBytes
      );
    }
    const filterPart = img.filter ? ` /Filter ${img.filter}` : '';
    const smaskPart = ids.smaskObjId ? ` /SMask ${ids.smaskObjId} 0 R` : '';
    writeBinaryStreamObj(
      ids.imgObjId,
      `<< /Type /XObject /Subtype /Image /Width ${img.widthPx} /Height ${img.heightPx} /ColorSpace ${img.colorSpace} /BitsPerComponent ${img.bitsPerComponent}${filterPart}${smaskPart} /Length ${img.dataBytes.byteLength} >>`,
      img.dataBytes
    );
  }

  const totalObjCount = nextDynamicObjId;
  const xrefOffset = byteOffset;
  let xrefStr = `xref\n0 ${totalObjCount}\n0000000000 65535 f \n`;
  for (let id = 1; id < totalObjCount; id++) {
    xrefStr += `${String(objOffsets[id] ?? 0).padStart(10, '0')} 00000 n \n`;
  }
  appendRaw(xrefStr);
  appendRaw(
    `trailer\n<< /Size ${totalObjCount} /Root 1 0 R /Info 8 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`
  );

  const out = new Uint8Array(byteOffset);
  let pos = 0;
  for (const chunk of chunks) {
    out.set(chunk, pos);
    pos += chunk.byteLength;
  }
  return out;
}

/**
 * 100% zero-dependency pure-TS PDF 1.4 binary compiler (`Uint8Array`).
 * Paginates Univer `IDocumentData` onto A4 pages (`595.28 x 841.89 pt`) with selectable ASCII (`/Helvetica`)
 * + CJK (`Type0 /STSong-Light /UniGB-UTF16-H` `<FEFF...>`) text, tables, SDT visualChrome & risk highlights,
 * `printFieldsOnly` certificate overprinting, Government Red-Header banner, legal line numbers,
 * real PNG/JPEG/SVG watermark & signature XObjects, and `[i/N, (i+1)/N]` sliced cross-page straddle seal!
 */
export function exportDocToPdfBytes(
  rawSnapshot: IDocumentData,
  options?: IDocPdfExportOptions
): Uint8Array {
  const pages = paginateSingleDocToPdfPages(rawSnapshot, options, 'Im');
  return compilePdfPagesToBinary(pages, rawSnapshot.title || 'Contract Document');
}

/**
 * Batch mail-merge multi-record PDF 1.4 compiler:
 * expands `templateSnapshot` for every record in `records` (including table row loops, `visibleIf`,
 * `computedExpr`, and in-table formulas) and compiles all records into a single continuous `%PDF-1.4` binary
 * with independent per-record page numbering (`Page 1 / N_r`) and per-record sliced straddle seal (`[i/N_r, (i+1)/N_r]`)!
 */
export function exportBatchDocPdfBytes(
  templateSnapshot: IDocumentData,
  records: Array<Record<string, unknown>>,
  options?: Omit<IDocPdfExportOptions, 'data'>
): Uint8Array {
  const effectiveRecords = records.length > 0 ? records : [{}];
  const allPages: IPdfCompiledPage[] = [];

  effectiveRecords.forEach((record, idx) => {
    const docPages = paginateSingleDocToPdfPages(
      templateSnapshot,
      {
        ...options,
        data: record,
      },
      `ImR${idx + 1}_`
    );
    allPages.push(...docPages);
  });

  return compilePdfPagesToBinary(
    allPages,
    `${templateSnapshot.title || 'Batch Mail-Merge'} (${effectiveRecords.length})`
  );
}

export interface IPdfExtractedPageText {
  pageIndex: number;
  pageNumber: number;
  spans: string[];
  text: string;
}

function unescapePdfAsciiLiteral(raw: string): string {
  let out = '';
  for (let i = 0; i < raw.length; i++) {
    if (raw[i] === '\\' && i + 1 < raw.length) {
      const next = raw[++i]!;
      if (next === 'n') out += '\n';
      else if (next === 'r') out += '\r';
      else if (next === 't') out += '\t';
      else out += next;
    } else {
      out += raw[i]!;
    }
  }
  return out;
}

function decodePdfHexUtf16Be(hexRaw: string): string {
  const clean = hexRaw.replace(/\s+/g, '');
  const start = clean.toUpperCase().startsWith('FEFF') ? 4 : 0;
  let out = '';
  for (let i = start; i + 3 < clean.length; i += 4) {
    const code = parseInt(clean.slice(i, i + 4), 16);
    if (!Number.isNaN(code)) {
      out += String.fromCharCode(code);
    }
  }
  return out;
}

/**
 * Extracts native PDF 1.4 text spans per page (`(ascii) Tj` and `<FEFF...> Tj` operators)
 * from compiled PDF bytes in page order (`1..N`).
 */
export function extractNativeTextSpansFromPdfBytes(
  pdfBytes: Uint8Array
): IPdfExtractedPageText[] {
  const rawPdf = new TextDecoder('latin1').decode(pdfBytes);
  const objects = new Map<number, string>();
  const objRe = /(\d+)\s+0\s+obj\r?\n([\s\S]*?)\r?\nendobj/g;
  let om: RegExpExecArray | null;
  while ((om = objRe.exec(rawPdf)) !== null) {
    objects.set(Number(om[1]), om[2]!);
  }

  let pageObjIds: number[] = [];
  for (const bodyStr of objects.values()) {
    if (/\/Type\s*\/Pages\b/.test(bodyStr)) {
      const kidsMatch = bodyStr.match(/\/Kids\s*\[([^\]]*)\]/);
      if (kidsMatch) {
        pageObjIds = Array.from(kidsMatch[1]!.matchAll(/(\d+)\s+0\s+R/g)).map((m) =>
          Number(m[1])
        );
        break;
      }
    }
  }
  if (pageObjIds.length === 0) {
    for (const [id, bodyStr] of objects.entries()) {
      if (/\/Type\s*\/Page\b/.test(bodyStr)) {
        pageObjIds.push(id);
      }
    }
    pageObjIds.sort((a, b) => a - b);
  }

  return pageObjIds.map((pageObjId, pageIndex) => {
    const pageDict = objects.get(pageObjId) || '';
    const contentsId = Number(pageDict.match(/\/Contents\s+(\d+)\s+0\s+R/)?.[1] ?? 0);
    const streamObj = objects.get(contentsId) || '';
    const streamMatch = streamObj.match(/stream\r?\n([\s\S]*?)\r?\nendstream/);
    const streamBody = streamMatch ? streamMatch[1]! : '';

    const spans: string[] = [];
    const tjRe = /\(((?:\\.|[^\\)])*)\)\s*Tj|<([0-9A-Fa-f\s]+)>\s*Tj/g;
    let tm: RegExpExecArray | null;
    while ((tm = tjRe.exec(streamBody)) !== null) {
      if (tm[1] !== undefined) {
        spans.push(unescapePdfAsciiLiteral(tm[1]));
      } else if (tm[2] !== undefined) {
        spans.push(decodePdfHexUtf16Be(tm[2]));
      }
    }
    return {
      pageIndex,
      pageNumber: pageIndex + 1,
      spans,
      text: spans.join(''),
    };
  });
}
