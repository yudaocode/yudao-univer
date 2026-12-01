import {
  BooleanNumber,
  CustomRangeType,
  DataStreamTreeTokenType,
  type IDocumentBody,
  type IDocumentData,
  type ITextStyle,
} from '@univerjs/core';
import type {
  IDocCalloutBlock,
  IDocEmbeddedBarcodeEntry,
  IDocEmbeddedChart,
  IDocEmbeddedMedicalFormulaEntry,
  IDocEmbeddedShape,
  IDocLatexFormulaSpec,
  IDocQuoteBlock,
  IDocTemplateMetadata,
} from '../types/doc-sdt';
import { UNIVER_DOC_CHART_PALETTE } from '../utils/doc-charts-and-shapes';
import {
  buildQrMatrix,
  encodeCode128Bars,
  resolveBarcodeBlockPayload,
} from '../utils/doc-medical-and-blocks';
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

export interface IDocPdfExportOptions {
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

    const chunk = stream.slice(cursor, endRun).replace(/[\r\n\u0000-\u001F]/g, '');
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

function wrapSegmentsToLines(
  segments: IPdfStyledSegment[],
  maxWidthPt: number,
  align: 'left' | 'center' | 'right' = 'left'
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
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };
  const stream = body.dataStream || '\r\n';
  const pageW = snapshot.documentStyle?.pageSize?.width ?? 595.28;
  const pageH = snapshot.documentStyle?.pageSize?.height ?? 841.89;
  const marginTop = 58;
  const marginBottom = 56;
  const marginLeft = options?.showLineNumbers && !fieldsOnly ? 76 : 58;
  const marginRight = 58;
  const contentWidth = Math.max(160, pageW - marginLeft - marginRight);

  const redHeader = fieldsOnly ? '' : (options?.redHeaderText || options?.redHeaderTitle || '').trim();
  const watermark = fieldsOnly ? '' : (options?.watermarkText || '').trim();
  const straddleSeal = (options?.straddleSealText || '').trim();

  const pageStreams: string[][] = [[]];
  let cursorY = pageH - marginTop;
  let globalLineNo = 1;

  const currentOps = () => pageStreams[pageStreams.length - 1];
  const startNewPage = () => {
    pageStreams.push([]);
    cursorY = pageH - marginTop;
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
  const spanCtxBase: ISpanBuildContext = {
    fieldsOnly,
    dynamicFieldSpans,
    templateMeta,
    resolvedData: options?.data ?? templateMeta.sampleData,
    latexMap: new Map(listLiveLatexFormulas(snapshot).map((f) => [f.id, f])),
    chartMap: new Map(listLiveDocCharts(snapshot).map((c) => [c.id, c])),
    shapeMap: new Map(listLiveDocShapes(snapshot).map((s) => [s.id, s])),
  };

  const renderWrappedLineAt = (line: IPdfWrappedLine, xBase: number, availW: number, countLineNumber: boolean) => {
    if (cursorY - line.lineHeightPt < marginBottom) {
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

    let tokX = lineX;
    for (const tok of line.tokens) {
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

    cursorY -= line.lineHeightPt;
  };

  const renderParagraphBlock = (p: any, spanStart: number, spanEnd: number) => {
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

    const blockIndent = hitCallout ? 12 : hitQuote ? 18 : 0;
    const effX = marginLeft + blockIndent;
    const effW = Math.max(80, contentWidth - blockIndent - (hitCallout ? 10 : 0));

    const rawItems = buildStyledSegmentsForSpan(body, spanStart, spanEnd, baseFs, spanCtxBase);
    let pendingSegs: IPdfStyledSegment[] = [];

    const flushPending = () => {
      const wrapped = wrapSegmentsToLines(
        pendingSegs.map((s) =>
          namedType >= 1 && namedType <= 5
            ? { ...s, bold: true }
            : hitCallout
              ? { ...s, bgColor: undefined }
              : s
        ),
        effW,
        align
      );

      if (hitCallout || hitQuote) {
        const totalBlockH = wrapped.reduce((acc, l) => acc + l.lineHeightPt, 0) + 8;
        if (cursorY - totalBlockH < marginBottom) {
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
      }

      for (const ln of wrapped) {
        renderWrappedLineAt(ln, effX, effW, true);
      }
      pendingSegs = [];
    };

    if (rawItems.length === 0) {
      flushPending();
    } else {
      for (const item of rawItems) {
        if ('pageBreak' in item && item.pageBreak) {
          if (pendingSegs.length > 0) {
            flushPending();
          }
          startNewPage();
        } else if ('text' in item) {
          pendingSegs.push(item);
        }
      }
      if (pendingSegs.length > 0) {
        flushPending();
      }
    }

    cursorY -= 4;
  };

  const paragraphs = [...(body.paragraphs ?? [{ startIndex: Math.max(0, stream.length - 2), paragraphId: 'p0' }])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const tables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);

  let cursor = 0;
  let tIdx = 0;
  let pIdx = 0;

  while (pIdx < paragraphs.length || tIdx < tables.length) {
    const nextTbl = tIdx < tables.length ? tables[tIdx] : null;
    const nextPara = pIdx < paragraphs.length ? paragraphs[pIdx] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.startIndex) {
        const p = paragraphs[pIdx++];
        renderParagraphBlock(p, cursor, p.startIndex);
        cursor = p.startIndex + 1;
      }
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.endIndex) {
        pIdx++;
      }

      // Render Table with cell borders & multi-page header repeat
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
          const segs = buildStyledSegmentsForSpan(
            body,
            cSpan.contentStart,
            cSpan.textEndExclusive,
            10,
            spanCtxBase
          ).filter((s): s is IPdfStyledSegment => 'text' in s);
          const cellW = Math.max(24, (colWidths[cIdx] ?? contentWidth / colCount) - 10);
          return wrapSegmentsToLines(
            isHeaderFill ? segs.map((s) => ({ ...s, bold: true })) : segs,
            cellW,
            'left'
          );
        });
        const maxLines = Math.max(1, ...cellWrapped.map((lines) => lines.length));
        const rowHeight = Math.max(22, maxLines * 15 + 8);

        if (!isRepeatingClone && cursorY - rowHeight < marginBottom) {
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
        let cellLeft = marginLeft;

        rSpan.cells.forEach((_cSpan, cIdx) => {
          const cellDef = rowDef?.tableCells?.[cIdx];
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

          cellLeft += cellW;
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
      renderParagraphBlock(nextPara, Math.max(0, cursor), nextPara.startIndex);
      cursor = nextPara.startIndex + 1;
    }
  }

  // Render footnotes summary at bottom of last page if present
  const notesList = fieldsOnly ? [] : Object.values(snapshot.notes ?? {});
  if (notesList.length > 0) {
    cursorY -= 6;
    if (cursorY < marginBottom + 36) startNewPage();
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
        'left'
      );
      for (const ln of wrapped) {
        renderWrappedLineAt(ln, marginLeft, contentWidth, false);
      }
    });
  }

  // Decorate every finalized page of this document with Header/Footer, Diagonal Watermark, and Sliced Straddle Seal `[i/N, (i+1)/N]`!
  const totalPages = pageStreams.length;

  for (let pageIdx = 0; pageIdx < totalPages; pageIdx++) {
    const preOps: string[] = [];
    const postOps: string[] = [];

    // 1. Tiled Diagonal Anti-Counterfeit Watermark (`watermarkText`)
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

    // 2. Cross-Page Vector Straddle Seal (`straddleSealText`) sliced `[i/N, (i+1)/N]` on right margin!
    if (straddleSeal) {
      const sealRadius = 56;
      const sealDiameter = sealRadius * 2;
      const sliceWidth = sealDiameter / totalPages;
      const clipX = pageW - sliceWidth;
      const sealCy = pageH * 0.48;
      const clipY = sealCy - sealRadius - 4;
      // Map seal local slice `[-R + i * sliceW, -R + (i+1) * sliceW]` flush to `[pageW - sliceW, pageW]`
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

    // 3. Page Footer (`第 i / N 页`)
    const shouldShowFooter = fieldsOnly ? options?.showPageFooter === true : options?.showPageFooter !== false;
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

  return pageStreams.map((ops) => ({ ops, pageW, pageH }));
}

function compilePdfPagesToBinary(pages: IPdfCompiledPage[], title: string): Uint8Array {
  const totalPages = Math.max(1, pages.length);
  const safePages: IPdfCompiledPage[] =
    pages.length > 0 ? pages : [{ ops: [], pageW: 595.28, pageH: 841.89 }];

  // Assemble PDF 1.4 object graph with byte-exact `xref` table
  // Object IDs:
  // 1: Catalog
  // 2: Pages
  // 3: Font /F1 (/Helvetica)
  // 4: Font /F2 (/Helvetica-Bold)
  // 5: FontDescriptor (/STSong-Light)
  // 6: CIDFontType0 (/STSong-Light)
  // 7: Font /F3 (Type0 /STSong-Light /UniGB-UTF16-H)
  // 8: Info dictionary
  // 9 + 2*k: Page k
  // 10 + 2*k: Contents stream k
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

    writeObj(
      pageObjId,
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fmtNum(pg.pageW)} ${fmtNum(pg.pageH)}] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 7 0 R >> >> /Contents ${streamObjId} 0 R >>`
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
