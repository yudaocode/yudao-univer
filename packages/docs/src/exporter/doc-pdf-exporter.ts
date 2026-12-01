import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  type IDocumentBody,
  type IDocumentData,
  type ITextStyle,
} from '@univerjs/core';
import type {
  DocSeparatorDashStyle,
  IDocAreaRegion,
  IDocCalloutBlock,
  IDocCornerBadge,
  IDocEmbedBlock,
  IDocEmbeddedBarcodeEntry,
  IDocEmbeddedChart,
  IDocEmbeddedMedicalFormulaEntry,
  IDocEmbeddedShape,
  IDocLabelBadge,
  IDocLatexFormulaSpec,
  IDocParagraphBorderShadingSpec,
  IDocParagraphPaginationSpec,
  IDocPrintConfig,
  IDocQuoteBlock,
  IDocSmartArtSpec,
  IDocStyledSeparatorEntry,
  IDocTabStop,
  IDocTemplateMetadata,
} from '../types/doc-sdt';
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
import { parseParagraphBorderLine } from '../utils/doc-layout-and-typography';
import {
  buildQrMatrix,
  encodeCode128Bars,
  resolveBarcodeBlockPayload,
} from '../utils/doc-medical-and-blocks';
import { listLiveSmartArts } from '../utils/doc-smartart-and-fields';
import {
  evaluateDocTableFormulas,
  fillDatasetIntoDocSnapshot,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
} from '../utils/doc-sdt-utils';
import {
  listDocCallouts,
  listDocQuotes,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  resolveTableHeaderRowCount,
} from '../utils/doc-v204-enhancements';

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
}

interface IPdfStyledSegment {
  text: string;
  fontSize: number;
  bold: boolean;
  color: IRgbTriplet;
  bgColor?: IRgbTriplet;
  borderColor?: IRgbTriplet;
  underline?: boolean;
  strikethrough?: boolean;
  isDynamicField?: boolean;
  fixedWidthPt?: number;
  fixedHeightPt?: number;
  vectorWidget?: IPdfVectorWidget;
}

interface IPdfWrappedToken {
  text: string;
  widthPt: number;
  fontSize: number;
  bold: boolean;
  color: IRgbTriplet;
  bgColor?: IRgbTriplet;
  borderColor?: IRgbTriplet;
  underline?: boolean;
  strikethrough?: boolean;
  isDynamicField?: boolean;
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
    const sa = widget.smartArt;
    const hPt = Math.max(110, sa.height ?? 160);
    const boxBottom = baselineY - 4;
    ops.push(`% SmartArt:${sa.layout}`);
    ops.push('1 1 1 rg');
    ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re f`);
    ops.push('0.89 0.9 0.92 RG 0.8 w');
    ops.push(`${fmtNum(x)} ${fmtNum(boxBottom)} ${fmtNum(widthPt)} ${fmtNum(hPt)} re S`);
    if (sa.title) {
      emitPdfMixedTextOps(ops, sa.title, x + 10, boxBottom + hPt - 16, 10, true, parseHexToPdfRgb('#1B1C1F'));
    }
    const nodes = sa.nodes ?? [];
    const n = Math.max(1, nodes.length);
    const padX = 12;
    const gap = 8;
    const nw = Math.max(36, (widthPt - padX * 2 - gap * (n - 1)) / n);
    const nh = Math.min(48, Math.max(28, hPt - 40));
    const ny = boxBottom + (hPt - nh) / 2 - (sa.title ? 4 : 0);
    nodes.forEach((nd, idx) => {
      const nx = x + padX + idx * (nw + gap);
      const fill = idx === 0 ? parseHexToPdfRgb('#2C53F1') : parseHexToPdfRgb('#F3F5FF');
      const stroke = parseHexToPdfRgb('#2C53F1');
      const txtCol = idx === 0 ? { r: 1, g: 1, b: 1 } : parseHexToPdfRgb('#1B1C1F');
      ops.push(`${fmtNum(fill.r)} ${fmtNum(fill.g)} ${fmtNum(fill.b)} rg`);
      ops.push(`${fmtNum(stroke.r)} ${fmtNum(stroke.g)} ${fmtNum(stroke.b)} RG 0.9 w`);
      ops.push(`${fmtNum(nx)} ${fmtNum(ny)} ${fmtNum(nw)} ${fmtNum(nh)} re B`);
      const lw = measureTextWidthPt(nd.label, 8.5);
      emitPdfMixedTextOps(
        ops,
        nd.label,
        nx + Math.max(2, (nw - lw) / 2),
        ny + nh / 2 - 3,
        8.5,
        true,
        txtCol
      );
    });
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
  }
}

interface ISpanBuildContext {
  fieldsOnly?: boolean;
  dynamicFieldSpans?: Array<{ start: number; end: number }>;
  forceDynamic?: boolean;
  templateMeta?: IDocTemplateMetadata;
  resolvedData?: Record<string, unknown>;
  latexMap?: Map<string, IDocLatexFormulaSpec>;
  chartMap?: Map<string, IDocEmbeddedChart & { id: string }>;
  shapeMap?: Map<string, IDocEmbeddedShape & { id: string }>;
  smartArtMap?: Map<string, IDocSmartArtSpec & { id: string }>;
  labelBadgeMap?: Map<string, IDocLabelBadge>;
  embedBlockMap?: Map<string, IDocEmbedBlock>;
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
    (r) => r.rangeType === CustomRangeType.SDT && r.startIndex >= spanStart && r.endIndex < spanEndExclusive
  );
  const customBlocks = body.customBlocks ?? [];
  const fieldsOnly = Boolean(ctx?.fieldsOnly);
  const dynamicSpans = ctx?.dynamicFieldSpans ?? [];
  const isPosDynamic = (pos: number): boolean =>
    Boolean(ctx?.forceDynamic) || dynamicSpans.some((sp) => pos >= sp.start && pos < sp.end);

  const out: Array<IPdfStyledSegment | { pageBreak: true }> = [];
  let cursor = spanStart;

  while (cursor < spanEndExclusive) {
    if (stream[cursor] === DataStreamTreeTokenType.PAGE_BREAK) {
      out.push({ pageBreak: true });
      cursor++;
      continue;
    }

    if (stream[cursor] === DataStreamTreeTokenType.CUSTOM_BLOCK) {
      const blk = customBlocks.find((b) => b.startIndex === cursor);
      if (blk) {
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
        }
      }
      cursor++;
      continue;
    }

    const sdt = sdtRanges.find((r) => r.startIndex === cursor);
    if (sdt) {
      const resolved = parseSdtRangeToResolved(body, sdt);
      const rawText = stream.slice(sdt.startIndex, sdt.endIndex + 1).replace(/[\r\n\u0000-\u001F]/g, '');
      if (rawText) {
        const hitRule = resolved?.matchedHighlight;
        if (fieldsOnly) {
          out.push({
            text: rawText,
            fontSize: defaultFontSize,
            bold: false,
            color: { r: 0.06, g: 0.09, b: 0.16 },
            isDynamicField: !resolved?.showingPlaceholder,
          });
        } else if (hitRule) {
          const isWarn = hitRule.level === 'warning';
          out.push({
            text: rawText,
            fontSize: defaultFontSize,
            bold: true,
            color: parseHexToPdfRgb(hitRule.textColor || (isWarn ? '#b45309' : '#b91c1c')),
            bgColor: parseHexToPdfRgb(hitRule.backgroundColor || (isWarn ? '#fef3c7' : '#fee2e2')),
            borderColor: parseHexToPdfRgb(isWarn ? '#f59e0b' : '#ef4444'),
            isDynamicField: !resolved?.showingPlaceholder,
          });
        } else {
          const chrome = resolved?.visualChrome ?? 'highlight';
          out.push({
            text: rawText,
            fontSize: defaultFontSize,
            bold: false,
            color: resolved?.showingPlaceholder
              ? { r: 0.39, g: 0.45, b: 0.55 }
              : { r: 0.06, g: 0.14, b: 0.32 },
            bgColor: chrome === 'highlight' ? { r: 0.94, g: 0.96, b: 1.0 } : undefined,
            underline: chrome === 'highlight' || chrome === 'underline',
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

    const ts = findBodyRunStyle(body, cursor);
    const curDyn = isPosDynamic(cursor);
    let endRun = cursor + 1;
    while (
      endRun < nextSdtStart &&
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
      out.push({
        text: chunk,
        fontSize: ts?.fs ? Math.max(8, ts.fs) : defaultFontSize,
        bold: ts?.bl === 1,
        color: parseHexToPdfRgb(ts?.cl?.rgb),
        bgColor: !fieldsOnly && ts?.bg?.rgb ? parseHexToPdfRgb(ts.bg.rgb) : undefined,
        underline: !fieldsOnly && ts?.ul?.s === 1,
        strikethrough: !fieldsOnly && ts?.st?.s === 1,
        isDynamicField: curDyn,
      });
    }
    cursor = endRun;
  }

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
        bold: seg.bold,
        color: seg.color,
        bgColor: seg.bgColor,
        borderColor: seg.borderColor,
        underline: seg.underline,
        strikethrough: seg.strikethrough,
        isDynamicField: seg.isDynamicField,
      });
      curWidth += bufW;
      curMaxFs = Math.max(curMaxFs, seg.fontSize);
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

interface IPdfCompiledPage {
  ops: string[];
  pageW: number;
  pageH: number;
  watermarkOpacity?: number;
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
  options?: IDocPdfExportOptions
): IPdfCompiledPage[] {
  const fieldsOnly = Boolean(options?.printFieldsOnly);
  const dynamicFieldSpans: Array<{ start: number; end: number }> = [];
  const snapshot = evaluateDocTableFormulas(
    options?.data
      ? fillDatasetIntoDocSnapshot(rawSnapshot, options.data, {
          dynamicFieldSpansOut: fieldsOnly ? dynamicFieldSpans : undefined,
        })
      : rawSnapshot
  );
  const templateMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const printCfg = templateMeta.printConfig ?? {};
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };
  const stream = body.dataStream || '\r\n';
  const pageW = snapshot.documentStyle?.pageSize?.width ?? 595.28;
  const basePageH = snapshot.documentStyle?.pageSize?.height ?? 841.89;

  const gutterPt = Math.max(0, Number(options?.gutterPt ?? printCfg.gutterPt ?? 0) || 0);
  const gutterPosition: 'left' | 'top' =
    (options?.gutterPosition ?? printCfg.gutterPosition) === 'top' ? 'top' : 'left';
  const pagelessMode = Boolean(options?.pagelessMode ?? printCfg.pagelessMode);
  const autoHyphenation = Boolean(options?.autoHyphenation ?? printCfg.autoHyphenation);
  const pageBorder = !fieldsOnly ? (options?.pageBorder ?? printCfg.pageBorder) : undefined;
  const imageWatermarkDataUrl = fieldsOnly
    ? ''
    : String(options?.imageWatermarkDataUrl ?? printCfg.imageWatermarkDataUrl ?? '').trim();
  const imageWatermarkOpacity = Math.max(
    0.04,
    Math.min(1, Number(options?.imageWatermarkOpacity ?? printCfg.imageWatermarkOpacity ?? 0.18) || 0.18)
  );

  const marginTop = 58 + (gutterPosition === 'top' ? gutterPt : 0);
  const marginBottom = pagelessMode ? -1e7 : 56;
  const marginLeft =
    (options?.showLineNumbers && !fieldsOnly ? 76 : 58) + (gutterPosition === 'left' ? gutterPt : 0);
  const marginRight = 58;
  const contentWidth = Math.max(160, pageW - marginLeft - marginRight);
  const usablePageBodyH = Math.max(120, basePageH - marginTop - 56);

  const redHeader = fieldsOnly
    ? ''
    : (options?.redHeaderText || options?.redHeaderTitle || printCfg.redHeaderTitle || '').trim();
  const watermark = fieldsOnly ? '' : (options?.watermarkText || printCfg.watermarkText || '').trim();
  const straddleSeal = (options?.straddleSealText || printCfg.straddleSealText || '').trim();

  const pageStreams: string[][] = [[]];
  let cursorY = basePageH - marginTop;
  let globalLineNo = 1;

  const currentOps = () => pageStreams[pageStreams.length - 1];
  const startNewPage = () => {
    if (pagelessMode) return;
    pageStreams.push([]);
    cursorY = basePageH - marginTop;
  };

  // Optional Page 1 Government Red-Header Banner + Double Red Vector Lines
  if (redHeader) {
    const ops = currentOps();
    const titleFs = 21;
    const titleW = measureTextWidthPt(redHeader, titleFs);
    const titleX = Math.max(marginLeft, (pageW - titleW) / 2);
    const titleY = cursorY - titleFs;
    emitPdfMixedTextOps(ops, redHeader, titleX, titleY, titleFs, true, {
      r: 0.86,
      g: 0.15,
      b: 0.15,
    });
    const line1Y = titleY - 10;
    const line2Y = line1Y - 3.2;
    ops.push('0.86 0.15 0.15 RG');
    ops.push(`2.2 w ${fmtNum(marginLeft)} ${fmtNum(line1Y)} m ${fmtNum(pageW - marginRight)} ${fmtNum(line1Y)} l S`);
    ops.push(`0.8 w ${fmtNum(marginLeft)} ${fmtNum(line2Y)} m ${fmtNum(pageW - marginRight)} ${fmtNum(line2Y)} l S`);
    cursorY = line2Y - 18;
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
    latexMap: new Map(listLiveLatexFormulas(snapshot).map((f) => [f.id, f])),
    chartMap: new Map(listLiveDocCharts(snapshot).map((c) => [c.id, c])),
    shapeMap: new Map(listLiveDocShapes(snapshot).map((s) => [s.id, s])),
    smartArtMap: new Map(listLiveSmartArts(snapshot).map((s) => [s.id, s])),
    labelBadgeMap: new Map(getDocLabelBadgesFromSnapshot(snapshot).map((b) => [b.id, b])),
    embedBlockMap: new Map(getDocEmbedBlocksFromSnapshot(snapshot).map((e) => [e.id, e])),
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
    const by = typeof badge.topPt === 'number' ? basePageH - badge.topPt - badgeH : defaultTopY - badgeH;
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
    baselineY: number
  ) => {
    let tokX = startX;
    for (const tok of tokens) {
      if (fieldsOnly && !tok.isDynamicField) {
        tokX += tok.widthPt;
        continue;
      }

      if (tok.vectorWidget) {
        emitPdfVectorWidgetOps(ops, tok.vectorWidget, tokX, baselineY, tok.widthPt);
        tokX += tok.widthPt;
        continue;
      }

      if (tok.bgColor) {
        ops.push(`${fmtNum(tok.bgColor.r)} ${fmtNum(tok.bgColor.g)} ${fmtNum(tok.bgColor.b)} rg`);
        ops.push(
          `${fmtNum(tokX - 1.5)} ${fmtNum(baselineY - 3)} ${fmtNum(tok.widthPt + 3)} ${fmtNum(tok.fontSize + 4)} re f`
        );
      }
      if (tok.borderColor) {
        ops.push(`${fmtNum(tok.borderColor.r)} ${fmtNum(tok.borderColor.g)} ${fmtNum(tok.borderColor.b)} RG 0.7 w`);
        ops.push(
          `${fmtNum(tokX - 1.5)} ${fmtNum(baselineY - 3)} ${fmtNum(tok.widthPt + 3)} ${fmtNum(tok.fontSize + 4)} re S`
        );
      }

      emitPdfMixedTextOps(ops, tok.text, tokX, baselineY, tok.fontSize, tok.bold, tok.color);

      if (tok.underline) {
        ops.push(`${fmtNum(tok.color.r)} ${fmtNum(tok.color.g)} ${fmtNum(tok.color.b)} RG 0.6 w`);
        ops.push(
          `${fmtNum(tokX)} ${fmtNum(baselineY - 2)} m ${fmtNum(tokX + tok.widthPt)} ${fmtNum(baselineY - 2)} l S`
        );
      }
      if (tok.strikethrough) {
        const strikeY = baselineY + tok.fontSize * 0.34;
        ops.push(`${fmtNum(tok.color.r)} ${fmtNum(tok.color.g)} ${fmtNum(tok.color.b)} RG 0.8 w`);
        ops.push(
          `${fmtNum(tokX)} ${fmtNum(strikeY)} m ${fmtNum(tokX + tok.widthPt)} ${fmtNum(strikeY)} l S`
        );
      }

      tokX += tok.widthPt;
    }
  };

  const renderWrappedLineAt = (line: IPdfWrappedLine, xBase: number, availW: number, countLineNumber: boolean) => {
    if (!pagelessMode && cursorY - line.lineHeightPt < marginBottom) {
      startNewPage();
    }
    const ops = currentOps();
    const baselineY = cursorY - line.maxFontSize;

    if (countLineNumber && options?.showLineNumbers && !fieldsOnly) {
      const lnStr = String(globalLineNo++);
      const lnW = measureTextWidthPt(lnStr, 8.5);
      emitPdfMixedTextOps(
        ops,
        lnStr,
        marginLeft - 10 - lnW,
        baselineY + 1,
        8.5,
        false,
        { r: 0.58, g: 0.64, b: 0.72 }
      );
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
    const pagination = readParagraphPaginationFlags(p);
    if (!pagelessMode && pagination.pageBreakBefore && currentOps().length > 0) {
      startNewPage();
    }

    const styledSep = p?.paragraphStyle?.yudaoStyledSeparator as
      | IDocStyledSeparatorEntry
      | undefined;
    if (styledSep && !fieldsOnly) {
      if (!pagelessMode && cursorY - 18 < marginBottom) {
        startNewPage();
      }
      const ops = currentOps();
      const sepY = cursorY - 8;
      const strokeRgb = parseHexToPdfRgb(styledSep.color || '#7D8698');
      const sw = Math.max(0.6, styledSep.strokeWidthPt || 1.2);
      const x1 = marginLeft;
      const x2 = marginLeft + Math.min(contentWidth, styledSep.spanWidthPt || contentWidth);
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
      return;
    }

    const dividerStyle = p?.paragraphStyle?.yudaoHorizontalDivider as
      | 'single'
      | 'double'
      | 'dashed'
      | undefined;
    if (dividerStyle && !fieldsOnly) {
      if (!pagelessMode && cursorY - 16 < marginBottom) {
        startNewPage();
      }
      const ops = currentOps();
      const divY = cursorY - 7;
      ops.push('q');
      ops.push(`% HorizontalDivider:${dividerStyle}`);
      ops.push('0.62 0.66 0.73 RG 1 w');
      if (dividerStyle === 'dashed') {
        ops.push('[4 3] 0 d');
      }
      ops.push(`${fmtNum(marginLeft)} ${fmtNum(divY)} m ${fmtNum(marginLeft + contentWidth)} ${fmtNum(divY)} l S`);
      if (dividerStyle === 'double') {
        ops.push(
          `${fmtNum(marginLeft)} ${fmtNum(divY - 2.6)} m ${fmtNum(marginLeft + contentWidth)} ${fmtNum(divY - 2.6)} l S`
        );
      }
      ops.push('Q');
      cursorY -= 14;
      return;
    }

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
      hAlign === 2 ? 'center' : hAlign === 3 ? 'right' : 'left';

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

    const blockIndent = (hitCallout ? 12 : hitQuote ? 18 : 0) + bdrPad;
    const effX = marginLeft + blockIndent;
    const effW = Math.max(80, contentWidth - blockIndent - (hitCallout ? 10 : 0) - bdrPad);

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
        cursorY - keepReqH < marginBottom
      ) {
        startNewPage();
      } else if (!pagelessMode && cursorY - rowLineH < marginBottom) {
        startNewPage();
      }

      const ops = currentOps();
      if (bdrShd) {
        const boxTop = cursorY + 2;
        const boxBottom = boxTop - rowLineH;
        if (bdrShd.shadingFill) {
          const shRgb = parseHexToPdfRgb(bdrShd.shadingFill);
          ops.push('% ParagraphShading');
          ops.push(`${fmtNum(shRgb.r)} ${fmtNum(shRgb.g)} ${fmtNum(shRgb.b)} rg`);
          ops.push(`${fmtNum(marginLeft)} ${fmtNum(boxBottom)} ${fmtNum(contentWidth)} ${fmtNum(rowLineH)} re f`);
        }
        emitParagraphBorderEdge(ops, bdrShd.topBorder, marginLeft, boxTop, marginLeft + contentWidth, boxTop);
        emitParagraphBorderEdge(ops, bdrShd.bottomBorder, marginLeft, boxBottom, marginLeft + contentWidth, boxBottom);
        emitParagraphBorderEdge(ops, bdrShd.leftBorder, marginLeft, boxBottom, marginLeft, boxTop);
        emitParagraphBorderEdge(
          ops,
          bdrShd.rightBorder,
          marginLeft + contentWidth,
          boxBottom,
          marginLeft + contentWidth,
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
      return;
    }

    const rawItems = buildStyledSegmentsForSpan(body, spanStart, spanEnd, baseFs, spanCtxBase);
    let pendingSegs: IPdfStyledSegment[] = [];

    const flushPending = (isLastChunk: boolean) => {
      const wrapped = wrapSegmentsToLines(
        pendingSegs.map((s) =>
          namedType >= 1 && namedType <= 5
            ? { ...s, bold: true }
            : hitCallout
              ? { ...s, bgColor: undefined }
              : s
        ),
        effW,
        align,
        autoHyphenation
      );

      const linesH = wrapped.reduce((acc, l) => acc + l.lineHeightPt, 0);
      const boxExtraH = hitCallout || hitQuote ? 8 : bdrShd ? bdrPad * 2 : 0;
      const paraTotalH = linesH + boxExtraH + 4;

      if (!pagelessMode && currentOps().length > 0) {
        if (pagination.keepLines && paraTotalH <= usablePageBodyH && cursorY - paraTotalH < marginBottom) {
          startNewPage();
        }
        if (
          isLastChunk &&
          pagination.keepNext &&
          nextBlockKeepMinH > 0 &&
          paraTotalH + nextBlockKeepMinH <= usablePageBodyH &&
          cursorY - (paraTotalH + nextBlockKeepMinH) < marginBottom
        ) {
          startNewPage();
        }
        if (
          pagination.widowControl &&
          wrapped.length >= 2 &&
          cursorY - (wrapped[0].lineHeightPt + wrapped[1].lineHeightPt) < marginBottom
        ) {
          startNewPage();
        }
      }

      if (hitCallout || hitQuote) {
        const totalBlockH = linesH + 8;
        if (!pagelessMode && cursorY - totalBlockH < marginBottom) {
          startNewPage();
        }
        const ops = currentOps();
        const boxTop = cursorY + 2;
        const boxBottom = boxTop - totalBlockH;
        if (hitCallout) {
          const bgRgb = parseHexToPdfRgb(hitCallout.backgroundColor || '#F3F5FF');
          const bdrRgb = parseHexToPdfRgb(hitCallout.borderColor || '#2C53F1');
          ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
          ops.push(`${fmtNum(marginLeft)} ${fmtNum(boxBottom)} ${fmtNum(contentWidth)} ${fmtNum(totalBlockH)} re f`);
          ops.push('0.82 0.85 0.98 RG 0.6 w');
          ops.push(`${fmtNum(marginLeft)} ${fmtNum(boxBottom)} ${fmtNum(contentWidth)} ${fmtNum(totalBlockH)} re S`);
          ops.push(`${fmtNum(bdrRgb.r)} ${fmtNum(bdrRgb.g)} ${fmtNum(bdrRgb.b)} rg`);
          ops.push(`${fmtNum(marginLeft)} ${fmtNum(boxBottom)} 3.2 ${fmtNum(totalBlockH)} re f`);
        } else if (hitQuote) {
          const lineRgb = parseHexToPdfRgb(hitQuote.lineColor || '#2C53F1');
          ops.push(`${fmtNum(lineRgb.r)} ${fmtNum(lineRgb.g)} ${fmtNum(lineRgb.b)} rg`);
          ops.push(`${fmtNum(marginLeft + 4)} ${fmtNum(boxBottom)} 2.8 ${fmtNum(totalBlockH)} re f`);
        }
        cursorY -= 3;
      } else if (bdrShd) {
        const totalBlockH = linesH + bdrPad * 2;
        if (!pagelessMode && cursorY - totalBlockH < marginBottom) {
          startNewPage();
        }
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
          ops.push(`${fmtNum(marginLeft)} ${fmtNum(boxBottom)} ${fmtNum(contentWidth)} ${fmtNum(totalBlockH)} re f`);
        }
        emitParagraphBorderEdge(ops, bdrShd.topBorder, marginLeft, boxTop, marginLeft + contentWidth, boxTop);
        emitParagraphBorderEdge(ops, bdrShd.bottomBorder, marginLeft, boxBottom, marginLeft + contentWidth, boxBottom);
        emitParagraphBorderEdge(ops, bdrShd.leftBorder, marginLeft, boxBottom, marginLeft, boxTop);
        emitParagraphBorderEdge(
          ops,
          bdrShd.rightBorder,
          marginLeft + contentWidth,
          boxBottom,
          marginLeft + contentWidth,
          boxTop
        );
        if (hitArea?.badge && !renderedAreaBadges.has(hitArea.id)) {
          renderedAreaBadges.add(hitArea.id);
          emitCornerBadgePdfOps(
            ops,
            hitArea.badge,
            `DocAreaBadge:${hitArea.id}`,
            marginLeft + contentWidth - 4,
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
          cursorY - wrapped[li].lineHeightPt - wrapped[li + 1].lineHeightPt < marginBottom
        ) {
          startNewPage();
        }
        renderWrappedLineAt(wrapped[li], effX, effW, true);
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
    const npWrapped = wrapSegmentsToLines(npSegs, contentWidth, 'left', autoHyphenation);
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

      // Render Table with cell borders, merged spans & multi-page header repeat
      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const colCount = Math.max(
        1,
        tblDef?.tableColumns?.length || 0,
        ...parsedRows.map((r) => r.cells.length)
      );
      const rawColWidths = Array.from(
        { length: colCount },
        (_, cIdx) => tblDef?.tableColumns?.[cIdx]?.size?.width?.v ?? contentWidth / colCount
      );
      const sumRawW = rawColWidths.reduce((a, b) => a + b, 0) || contentWidth;
      const colWidths = rawColWidths.map((w) => (w / sumRawW) * contentWidth);
      const colLeftOffsets: number[] = [];
      let colAccX = marginLeft;
      for (const w of colWidths) {
        colLeftOffsets.push(colAccX);
        colAccX += w;
      }
      const hdrCount = resolveTableHeaderRowCount(snapshot, nextTbl.tableId);
      const repeatHeader = hdrCount > 0;

      const drawTableRow = (
        rSpan: (typeof parsedRows)[number],
        rIndex: number,
        isHeaderFill: boolean,
        isRepeatingClone = false
      ) => {
        const rowDef = tblDef?.tableRows?.[rIndex];
        const cellWrapped = rSpan.cells.map((cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          if (cellDef && (cellDef.rowSpan === 0 || cellDef.columnSpan === 0)) {
            return [];
          }
          const spanCols = Math.max(1, cellDef?.columnSpan ?? 1);
          let spannedW = 0;
          for (let k = 0; k < spanCols && cIdx + k < colWidths.length; k++) {
            spannedW += colWidths[cIdx + k];
          }
          if (spannedW <= 0) spannedW = contentWidth / colCount;
          const segs = buildStyledSegmentsForSpan(
            body,
            cSpan.contentStart,
            cSpan.textEndExclusive,
            10,
            spanCtxBase
          ).filter((s): s is IPdfStyledSegment => 'text' in s);
          const cellW = Math.max(24, spannedW - 10);
          return wrapSegmentsToLines(
            isHeaderFill ? segs.map((s) => ({ ...s, bold: true })) : segs,
            cellW,
            'left',
            autoHyphenation
          );
        });
        const maxLines = Math.max(1, ...cellWrapped.map((lines) => lines.length));
        const rowHeight = Math.max(22, maxLines * 15 + 8);

        if (!pagelessMode && !isRepeatingClone && cursorY - rowHeight < marginBottom) {
          startNewPage();
          if (repeatHeader && rIndex >= hdrCount) {
            for (let hr = 0; hr < Math.min(hdrCount, parsedRows.length); hr++) {
              drawTableRow(parsedRows[hr], hr, true, true);
            }
          }
        }

        const ops = currentOps();
        const rowTop = cursorY;
        const rowBottom = cursorY - rowHeight;

        rSpan.cells.forEach((_cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
          if (cellDef && (cellDef.rowSpan === 0 || cellDef.columnSpan === 0)) {
            return;
          }
          const cellLeft = colLeftOffsets[cIdx] ?? marginLeft + (cIdx * contentWidth) / colCount;
          const spanCols = Math.max(1, cellDef?.columnSpan ?? 1);
          let cellW = 0;
          for (let k = 0; k < spanCols && cIdx + k < colWidths.length; k++) {
            cellW += colWidths[cIdx + k];
          }
          if (cellW <= 0) cellW = contentWidth / colCount;

          if (!fieldsOnly) {
            const bgHex = cellDef?.backgroundColor?.rgb || (isHeaderFill ? '#f1f5f9' : undefined);
            if (bgHex) {
              const bgRgb = parseHexToPdfRgb(bgHex);
              ops.push(`${fmtNum(bgRgb.r)} ${fmtNum(bgRgb.g)} ${fmtNum(bgRgb.b)} rg`);
              ops.push(`${fmtNum(cellLeft)} ${fmtNum(rowBottom)} ${fmtNum(cellW)} ${fmtNum(rowHeight)} re f`);
            }

            ops.push('0.78 0.82 0.87 RG 0.6 w');
            ops.push(`${fmtNum(cellLeft)} ${fmtNum(rowBottom)} ${fmtNum(cellW)} ${fmtNum(rowHeight)} re S`);
          }

          const lines = cellWrapped[cIdx] ?? [];
          let textY = rowTop - 13;
          for (const ln of lines) {
            let tx = cellLeft + 5;
            for (const tok of ln.tokens) {
              if (!fieldsOnly || tok.isDynamicField) {
                emitPdfMixedTextOps(ops, tok.text, tx, textY, tok.fontSize, tok.bold, tok.color);
              }
              tx += tok.widthPt;
            }
            textY -= 15;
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

  // Render footnotes summary at bottom of last page if present
  const notesList = fieldsOnly ? [] : Object.values(snapshot.notes ?? {});
  if (notesList.length > 0) {
    cursorY -= 6;
    if (!pagelessMode && cursorY < marginBottom + 36) startNewPage();
    const ops = currentOps();
    ops.push('0.75 0.79 0.85 RG 0.5 w');
    ops.push(`${fmtNum(marginLeft)} ${fmtNum(cursorY)} m ${fmtNum(marginLeft + 160)} ${fmtNum(cursorY)} l S`);
    cursorY -= 4;
    notesList.forEach((note, idx) => {
      const noteText = (note.body?.dataStream || '').replace(/[\r\n\u0000-\u001F]/g, '').trim();
      if (!noteText) return;
      const wrapped = wrapSegmentsToLines(
        [
          {
            text: `[${idx + 1}] ${noteText}`,
            fontSize: 9,
            bold: false,
            color: { r: 0.35, g: 0.41, b: 0.49 },
          },
        ],
        contentWidth,
        'left',
        autoHyphenation
      );
      for (const ln of wrapped) {
        renderWrappedLineAt(ln, marginLeft, contentWidth, false);
      }
    });
  }

  // Pageless continuous height adjustment on single continuous page
  let finalPageH = basePageH;
  if (pagelessMode && pageStreams.length === 1) {
    const shiftY = 56 - cursorY;
    finalPageH = Math.max(240, basePageH + shiftY);
    pageStreams[0] = [
      '% PagelessMode:true',
      'q',
      `1 0 0 1 0 ${fmtNum(shiftY)} cm`,
      ...pageStreams[0],
      'Q',
    ];
  }

  // Decorate every finalized page with Binding Gutter, Page Border, Image/Text Watermark, Header/Footer & Sliced Straddle Seal!
  const totalPages = pageStreams.length;

  for (let pageIdx = 0; pageIdx < totalPages; pageIdx++) {
    const preOps: string[] = [];
    const postOps: string[] = [];

    // 0. Binding Gutter metadata & subtle guide line
    if (gutterPt > 0 && !fieldsOnly) {
      preOps.push(`% BindingGutter:${gutterPosition}:${fmtNum(gutterPt)}`);
      preOps.push('q 0.89 0.90 0.92 RG 0.5 w [3 3] 0 d');
      if (gutterPosition === 'left') {
        preOps.push(`${fmtNum(gutterPt)} 20 m ${fmtNum(gutterPt)} ${fmtNum(finalPageH - 20)} l S`);
      } else {
        preOps.push(
          `20 ${fmtNum(finalPageH - gutterPt)} m ${fmtNum(pageW - 20)} ${fmtNum(finalPageH - gutterPt)} l S`
        );
      }
      preOps.push('Q');
    }

    // 1a. Image Watermark (`imageWatermarkDataUrl` + `/GSWm` transparency)
    if (imageWatermarkDataUrl) {
      const wmCx = pageW / 2;
      const wmCy = finalPageH / 2;
      const wmW = 220;
      const wmH = 120;
      preOps.push('q');
      preOps.push(`/GSWm gs % ImageWatermark opacity=${fmtNum(imageWatermarkOpacity)}`);
      preOps.push('0.17 0.33 0.95 RG 0.17 0.33 0.95 rg 1.6 w');
      preOps.push(
        `${fmtNum(wmCx - wmW / 2)} ${fmtNum(wmCy - wmH / 2)} ${fmtNum(wmW)} ${fmtNum(wmH)} re S`
      );
      emitBezierCirclePath(preOps, wmCx, wmCy, 38);
      preOps.push('S');
      emitPdfMixedTextOps(preOps, 'WATERMARK', wmCx - 42, wmCy - 5, 13, true, {
        r: 0.17,
        g: 0.33,
        b: 0.95,
      });
      preOps.push('Q');
    }

    // 1b. Tiled Diagonal Anti-Counterfeit Watermark (`watermarkText`)
    if (watermark) {
      preOps.push('q');
      preOps.push('0.86 0.89 0.92 rg');
      const rowsY = [190, 420, 650];
      const colsX = [95, 315];
      for (const wy of rowsY) {
        for (const wx of colsX) {
          preOps.push(
            `BT /F3 18 Tf 0.866 0.5 -0.5 0.866 ${fmtNum(wx)} ${fmtNum(wy)} Tm ${encodeUtf16BeHexWithBom(watermark)} Tj ET`
          );
        }
      }
      preOps.push('Q');
    }

    // 2. Page Border (`pageBorder`)
    if (pageBorder) {
      const bm = Math.max(8, pageBorder.marginPt ?? 24);
      const bw = Math.max(0.5, pageBorder.widthPt || 1);
      const bRgb = parseHexToPdfRgb(pageBorder.color || '#1B1C1F');
      const bStyle = pageBorder.style || 'single';
      postOps.push('q');
      postOps.push(`% PageBorder:${bStyle}`);
      postOps.push(`${fmtNum(bRgb.r)} ${fmtNum(bRgb.g)} ${fmtNum(bRgb.b)} RG ${fmtNum(bw)} w`);
      postOps.push(
        `${fmtNum(bm)} ${fmtNum(bm)} ${fmtNum(pageW - bm * 2)} ${fmtNum(finalPageH - bm * 2)} re S`
      );
      if (bStyle === 'double') {
        const inset = bm + 3.2;
        postOps.push(
          `${fmtNum(inset)} ${fmtNum(inset)} ${fmtNum(pageW - inset * 2)} ${fmtNum(finalPageH - inset * 2)} re S`
        );
      }
      postOps.push('Q');
    }

    // 3. Cross-Page Vector Straddle Seal (`straddleSealText`) sliced `[i/N, (i+1)/N]` on right margin!
    if (straddleSeal) {
      const sealRadius = 56;
      const sealDiameter = sealRadius * 2;
      const sliceWidth = sealDiameter / totalPages;
      const clipX = pageW - sliceWidth;
      const sealCy = finalPageH * 0.48;
      const clipY = sealCy - sealRadius - 4;
      const sealCx = pageW + sealRadius - (pageIdx + 1) * sliceWidth;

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
          : pageW - marginRight;
      emitCornerBadgePdfOps(
        postOps,
        liveMainBadge,
        'DocMainBadge',
        defaultBadgeRightX,
        finalPageH - 18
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
        const py0 = finalPageH - p0.yPt;
        postOps.push(`${fmtNum(p0.xPt)} ${fmtNum(py0)} m ${fmtNum(p0.xPt + 0.5)} ${fmtNum(py0)} l S`);
      } else {
        const segOps = stroke.points.map((pt, idx) => {
          const py = finalPageH - pt.yPt;
          return `${fmtNum(pt.xPt)} ${fmtNum(py)} ${idx === 0 ? 'm' : 'l'}`;
        });
        postOps.push(`${segOps.join(' ')} S`);
      }
      postOps.push('Q');
    }

    // 4. Page Footer (`Page i / N`)
    const shouldShowFooter = fieldsOnly
      ? options?.showPageFooter === true
      : !pagelessMode && options?.showPageFooter !== false;
    if (shouldShowFooter) {
      const footerLabel = `Page ${pageIdx + 1} / ${totalPages}`;
      const fw = measureTextWidthPt(footerLabel, 9);
      emitPdfMixedTextOps(
        postOps,
        footerLabel,
        (pageW - fw) / 2,
        26,
        9,
        false,
        { r: 0.45, g: 0.51, b: 0.59 }
      );
    }

    pageStreams[pageIdx] = [...preOps, ...pageStreams[pageIdx], ...postOps];
  }

  return pageStreams.map((ops) => ({
    ops,
    pageW,
    pageH: finalPageH,
    watermarkOpacity: imageWatermarkDataUrl ? imageWatermarkOpacity : undefined,
  }));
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

  const writeObj = (id: number, bodyStr: string) => {
    objOffsets[id] = byteOffset;
    appendRaw(`${id} 0 obj\n${bodyStr}\nendobj\n`);
  };

  appendRaw('%PDF-1.4\n%\u00E2\u00E3\u00CF\u00D3\n');

  const pageObjIds = Array.from({ length: totalPages }, (_, k) => 9 + k * 2);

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

    writeObj(
      pageObjId,
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fmtNum(pg.pageW)} ${fmtNum(pg.pageH)}] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 7 0 R >>${extGStateEntry} >> /Contents ${streamObjId} 0 R >>`
    );
    writeObj(streamObjId, `<< /Length ${streamByteLen} >>\nstream\n${streamContent}\nendstream`);
  }

  const totalObjCount = 9 + totalPages * 2;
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
 * diagonal watermark, and `[i/N, (i+1)/N]` sliced cross-page straddle seal!
 */
export function exportDocToPdfBytes(
  rawSnapshot: IDocumentData,
  options?: IDocPdfExportOptions
): Uint8Array {
  const pages = paginateSingleDocToPdfPages(rawSnapshot, options);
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

  for (const record of effectiveRecords) {
    const docPages = paginateSingleDocToPdfPages(templateSnapshot, {
      ...options,
      data: record,
    });
    allPages.push(...docPages);
  }

  return compilePdfPagesToBinary(
    allPages,
    `${templateSnapshot.title || 'Batch Mail-Merge'} (${effectiveRecords.length})`
  );
}
