import { Tools } from '@univerjs/core';
import {
  beginText,
  closePath,
  endText,
  fill,
  fillAndStroke,
  lineTo,
  moveText,
  moveTo,
  PDFDocument,
  type PDFFont,
  PDFHexString,
  type PDFName,
  type PDFPage,
  type PDFRef,
  PDFString,
  popGraphicsState,
  pushGraphicsState,
  rgb,
  setFillingRgbColor,
  setFontAndSize,
  setLineWidth,
  setStrokingRgbColor,
  showText,
  StandardFonts,
  stroke,
} from 'pdf-lib';
import {
  getShapePolygonPoints,
  renderSlidePageToSvg,
  resolveChartPalette,
  resolveConnectorEndpoints,
  resolveGroupChildrenInWorld,
} from '../renderers/slide-vector-renderers';
import {
  compileSlidesWithDataset,
  type ICompileSlideTemplateOptions,
} from '../template/slide-template-engine';
import {
  documentDataToPlainText,
  type ISlideChartElement,
  type ISlideElement,
  type ISlidePage,
  type ISlidePrintOptions,
  type ISlidePrintPageRange,
  type ISlideSmartArtElement,
  type ISlideTheme,
  type ISlideUnitData,
  type ISmartArtPresentationShape,
  rebuildSmartArtPresentationShapes,
  ShapeTypeEnum,
  SLIDE_THEME_PRESETS,
  SlidePrintHandoutOrder,
  SlidePrintLayoutType,
  SmartArtPresentationShapeRoleEnum,
  smartArtItemsToData,
} from '../types/slide-data';

export interface ISlidePdfExportOptions {
  /** Whether to include slides marked `hidden: true` (default `false`) */
  includeHiddenSlides?: boolean;
  /**
   * When `true`, exports A4 portrait speaker handout pages (`595.28 x 841.89 pt`)
   * with the vector slide rendered on top and `speakerNotes` printed below.
   */
  handoutNotesMode?: boolean;
  /** Structured print options (full-page, 1/2/3/4/6/9-up handout, or notes-pages) */
  printOptions?: ISlidePrintOptions;
  /** Optional datasets compiled via `compileSlidesWithDataset` before rendering */
  datasets?: Record<string, unknown>;
  templateOptions?: ICompileSlideTemplateOptions;
}

/**
 * Resolves 0-based slide indices from a 1-based range string (`"1-3, 5"`) or `ISlidePrintPageRange[]`.
 */
export function resolvePrintSlideIndices(
  slideCount: number,
  range?: string | ISlidePrintPageRange[]
): number[] {
  if (slideCount <= 0) return [];
  if (Array.isArray(range)) {
    if (range.length === 0) return Array.from({ length: slideCount }, (_, i) => i);
    const seen = new Set<number>();
    const out: number[] = [];
    for (const r of range) {
      const start = Math.max(1, Math.min(r.from, r.to));
      const end = Math.min(slideCount, Math.max(r.from, r.to));
      for (let oneBased = start; oneBased <= end; oneBased++) {
        const idx = oneBased - 1;
        if (idx >= 0 && idx < slideCount && !seen.has(idx)) {
          seen.add(idx);
          out.push(idx);
        }
      }
    }
    return out.length > 0 ? out : Array.from({ length: slideCount }, (_, i) => i);
  }
  if (!range || !range.trim()) {
    return Array.from({ length: slideCount }, (_, i) => i);
  }
  const seen = new Set<number>();
  const result: number[] = [];
  const parts = range.split(',');
  for (const rawPart of parts) {
    const part = rawPart.trim();
    if (!part) continue;
    const rangeMatch = /^(\d+)\s*-\s*(\d+)$/.exec(part);
    if (rangeMatch) {
      const a = Number(rangeMatch[1]);
      const b = Number(rangeMatch[2]);
      const start = Math.max(1, Math.min(a, b));
      const end = Math.min(slideCount, Math.max(a, b));
      for (let oneBased = start; oneBased <= end; oneBased++) {
        const idx = oneBased - 1;
        if (idx >= 0 && idx < slideCount && !seen.has(idx)) {
          seen.add(idx);
          result.push(idx);
        }
      }
    } else if (/^\d+$/.test(part)) {
      const oneBased = Number(part);
      const idx = oneBased - 1;
      if (idx >= 0 && idx < slideCount && !seen.has(idx)) {
        seen.add(idx);
        result.push(idx);
      }
    }
  }
  return result.length > 0 ? result : Array.from({ length: slideCount }, (_, i) => i);
}

function getHandoutGridSpec(slidesPerPage: 1 | 2 | 3 | 4 | 6 | 9): { cols: number; rows: number; noteLinesBeside: boolean } {
  switch (slidesPerPage) {
    case 1:
      return { cols: 1, rows: 1, noteLinesBeside: false };
    case 2:
      return { cols: 1, rows: 2, noteLinesBeside: false };
    case 3:
      return { cols: 2, rows: 3, noteLinesBeside: true };
    case 4:
      return { cols: 2, rows: 2, noteLinesBeside: false };
    case 9:
      return { cols: 3, rows: 3, noteLinesBeside: false };
    case 6:
    default:
      return { cols: 2, rows: 3, noteLinesBeside: false };
  }
}

function escapePrintHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Generates standalone vector print HTML supporting full-page slides, 1/2/3/4/6/9-up handouts, and notes pages.
 */
export function buildSlidesPrintHtml(
  snapshot: ISlideUnitData,
  printOptions?: ISlidePrintOptions
): string {
  const includeHidden = Boolean(printOptions?.includeHidden ?? printOptions?.includeHiddenSlides);
  const candidateSlides = snapshot.slideOrder
    .map((id) => snapshot.slides[id])
    .filter((s): s is ISlidePage => Boolean(s && (includeHidden || !s.hidden)));
  const selectedIndices = resolvePrintSlideIndices(candidateSlides.length, printOptions?.range);
  const entries = selectedIndices.map((idx) => ({
    slide: candidateSlides[idx],
    number: idx + 1,
  }));

  const layout = printOptions?.layout ?? SlidePrintLayoutType.FullPageSlides;
  const frameAttr = printOptions?.frameSlides ? 'border:1px solid #94a3b8;' : '';
  const showNumber = printOptions?.showSlideNumber !== false;

  const pagesHtml: string[] = [];

  if (layout === SlidePrintLayoutType.NotesPages) {
    for (const entry of entries) {
      const svg = renderSlidePageToSvg(entry.slide, snapshot, showNumber ? entry.number : undefined);
      const notes = escapePrintHtml(entry.slide.speakerNotes || '');
      pagesHtml.push(
        `<section class="print-page notes-page"><div class="slide-box" style="${frameAttr}">${svg}</div><div class="notes-box"><h4>${escapePrintHtml(entry.slide.title)}</h4><pre>${notes}</pre></div></section>`
      );
    }
  } else if (layout === SlidePrintLayoutType.Handout) {
    const perPage = printOptions?.slidesPerPage ?? 6;
    const grid = getHandoutGridSpec(perPage);
    const order = printOptions?.handoutOrder ?? SlidePrintHandoutOrder.Horizontal;
    for (let offset = 0; offset < entries.length; offset += perPage) {
      const chunk = entries.slice(offset, offset + perPage);
      if (grid.noteLinesBeside) {
        const rowsMarkup = chunk
          .map(({ slide, number }) => {
            const svg = renderSlidePageToSvg(slide, snapshot, showNumber ? number : undefined);
            return `<div class="handout-3-row"><div class="slide-box" style="${frameAttr}">${svg}</div><div class="ruled-lines"><span></span><span></span><span></span><span></span><span></span></div></div>`;
          })
          .join('');
        pagesHtml.push(`<section class="print-page handout-page handout-3">${rowsMarkup}</section>`);
      } else {
        const slots: Array<(typeof entries)[number] | undefined> = new Array(grid.rows * grid.cols).fill(undefined);
        chunk.forEach((item, k) => {
          const r = order === SlidePrintHandoutOrder.Vertical ? k % grid.rows : Math.floor(k / grid.cols);
          const c = order === SlidePrintHandoutOrder.Vertical ? Math.floor(k / grid.rows) : k % grid.cols;
          const flat = r * grid.cols + c;
          if (flat < slots.length) slots[flat] = item;
        });
        const cellsMarkup = slots
          .map((item) => {
            if (!item) return `<div class="handout-cell empty"></div>`;
            const svg = renderSlidePageToSvg(item.slide, snapshot, showNumber ? item.number : undefined);
            return `<div class="handout-cell" style="${frameAttr}">${svg}</div>`;
          })
          .join('');
        pagesHtml.push(
          `<section class="print-page handout-page" style="display:grid;grid-template-columns:repeat(${grid.cols},1fr);grid-template-rows:repeat(${grid.rows},1fr);gap:16px;">${cellsMarkup}</section>`
        );
      }
    }
  } else {
    for (const entry of entries) {
      const svg = renderSlidePageToSvg(entry.slide, snapshot, showNumber ? entry.number : undefined);
      pagesHtml.push(`<section class="print-page full-slide-page" style="${frameAttr}">${svg}</section>`);
    }
  }

  return [
    '<!DOCTYPE html>',
    '<html><head><meta charset="utf-8"/>',
    `<title>${escapePrintHtml(snapshot.name || 'Univer Slides Print')}</title>`,
    '<style>@media print{.print-page{page-break-after:always;}}.print-page{padding:16px;box-sizing:border-box;}svg{width:100%;height:auto;display:block;}.handout-3-row{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:16px;align-items:center;}.ruled-lines span{display:block;border-bottom:1px solid #cbd5e1;height:22px;}</style>',
    `</head><body>${pagesHtml.join('')}</body></html>`,
  ].join('');
}

interface IRgbTriplet {
  r: number;
  g: number;
  b: number;
}

function parseColorRgb(color: string | undefined, fallback: IRgbTriplet = { r: 0.06, g: 0.09, b: 0.16 }): IRgbTriplet {
  if (!color) return fallback;
  const trimmed = color.trim();
  const hexMatch = trimmed.match(/^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$/);
  if (hexMatch) {
    let h = hexMatch[1];
    if (h.length === 3) h = `${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`;
    return {
      r: parseInt(h.slice(0, 2), 16) / 255,
      g: parseInt(h.slice(2, 4), 16) / 255,
      b: parseInt(h.slice(4, 6), 16) / 255,
    };
  }
  const rgbMatch = trimmed.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgbMatch) {
    return {
      r: Math.max(0, Math.min(255, Number(rgbMatch[1]))) / 255,
      g: Math.max(0, Math.min(255, Number(rgbMatch[2]))) / 255,
      b: Math.max(0, Math.min(255, Number(rgbMatch[3]))) / 255,
    };
  }
  return fallback;
}

function lerpColor(a: IRgbTriplet, b: IRgbTriplet, t: number): IRgbTriplet {
  return {
    r: a.r + (b.r - a.r) * t,
    g: a.g + (b.g - a.g) * t,
    b: a.b + (b.b - a.b) * t,
  };
}

function containsNonWinAnsi(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    if (text.charCodeAt(i) > 0x7e) return true;
  }
  return false;
}

function estimateTextWidthPt(text: string, fontSize: number): number {
  let w = 0;
  for (const ch of text) {
    w += ch.charCodeAt(0) > 0xff ? fontSize * 0.98 : fontSize * 0.54;
  }
  return w;
}

function encodeUtf16BeHex(text: string): string {
  let hex = '';
  for (let i = 0; i < text.length; i++) {
    hex += text.charCodeAt(i).toString(16).padStart(4, '0').toUpperCase();
  }
  return hex;
}

interface IPdfRenderContext {
  pdfDoc: PDFDocument;
  fontRegular: PDFFont;
  fontBold: PDFFont;
  cjkFontRef: PDFRef;
  pageCjkFontKey: WeakMap<PDFPage, PDFName>;
}

function registerCjkType0Font(pdfDoc: PDFDocument): PDFRef {
  const fontDescriptorRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'FontDescriptor',
      FontName: 'STSong-Light',
      Flags: 4,
      FontBBox: [-250, -143, 1000, 857],
      ItalicAngle: 0,
      Ascent: 857,
      Descent: -143,
      CapHeight: 857,
      StemV: 80,
    })
  );
  const cidFontRef = pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'Font',
      Subtype: 'CIDFontType2',
      BaseFont: 'STSong-Light',
      CIDSystemInfo: {
        Registry: PDFString.of('Adobe'),
        Ordering: PDFString.of('GB1'),
        Supplement: 4,
      },
      FontDescriptor: fontDescriptorRef,
      DW: 1000,
    })
  );
  return pdfDoc.context.register(
    pdfDoc.context.obj({
      Type: 'Font',
      Subtype: 'Type0',
      BaseFont: 'STSong-Light',
      Encoding: 'UniGB-UTF16-H',
      DescendantFonts: [cidFontRef],
    })
  );
}

interface ISlideFrameTransform {
  originX: number;
  originYTop: number;
  scale: number;
  slideHeightPt: number;
}

function createCoordinateMapper(tf: ISlideFrameTransform) {
  return {
    x: (sx: number) => tf.originX + sx * tf.scale,
    y: (sy: number) => tf.originYTop - sy * tf.scale,
    rectY: (sy: number, sh: number) => tf.originYTop - (sy + sh) * tf.scale,
    len: (v: number) => v * tf.scale,
  };
}

function drawSafeTextLine(
  page: PDFPage,
  ctx: IPdfRenderContext,
  text: string,
  pdfX: number,
  pdfBaselineY: number,
  fontSizePt: number,
  color: IRgbTriplet,
  bold = false,
  align: 'left' | 'center' | 'right' = 'left'
): void {
  const clean = text.replace(/\r/g, '');
  if (!clean) return;
  const estW = estimateTextWidthPt(clean, fontSizePt);
  const drawX =
    align === 'center' ? pdfX - estW / 2 : align === 'right' ? pdfX - estW : pdfX;

  if (!containsNonWinAnsi(clean)) {
    const font = bold ? ctx.fontBold : ctx.fontRegular;
    const exactW = font.widthOfTextAtSize(clean, fontSizePt);
    const alignedX =
      align === 'center' ? pdfX - exactW / 2 : align === 'right' ? pdfX - exactW : pdfX;
    page.drawText(clean, {
      x: alignedX,
      y: pdfBaselineY,
      size: fontSizePt,
      font,
      color: rgb(color.r, color.g, color.b),
    });
    return;
  }

  let fontKey = ctx.pageCjkFontKey.get(page);
  if (!fontKey) {
    fontKey = page.node.newFontDictionary('FCjk', ctx.cjkFontRef);
    ctx.pageCjkFontKey.set(page, fontKey);
  }
  const hexPayload = encodeUtf16BeHex(clean);
  page.pushOperators(
    pushGraphicsState(),
    beginText(),
    setFillingRgbColor(color.r, color.g, color.b),
    setFontAndSize(fontKey, fontSizePt),
    moveText(drawX, pdfBaselineY),
    showText(PDFHexString.of(hexPayload)),
    endText(),
    popGraphicsState()
  );
}

function drawPolygonPdf(
  page: PDFPage,
  pointsPdf: Array<{ x: number; y: number }>,
  fillRgb: IRgbTriplet | null,
  strokeRgb: IRgbTriplet | null,
  strokeWidthPt: number
): void {
  if (pointsPdf.length < 3) return;
  const ops = [
    pushGraphicsState(),
    moveTo(pointsPdf[0].x, pointsPdf[0].y),
    ...pointsPdf.slice(1).map((p) => lineTo(p.x, p.y)),
    closePath(),
  ];
  if (fillRgb) ops.push(setFillingRgbColor(fillRgb.r, fillRgb.g, fillRgb.b));
  if (strokeRgb && strokeWidthPt > 0) {
    ops.push(setStrokingRgbColor(strokeRgb.r, strokeRgb.g, strokeRgb.b), setLineWidth(strokeWidthPt));
  }
  if (fillRgb && strokeRgb && strokeWidthPt > 0) ops.push(fillAndStroke());
  else if (fillRgb) ops.push(fill());
  else if (strokeRgb && strokeWidthPt > 0) ops.push(stroke());
  ops.push(popGraphicsState());
  page.pushOperators(...ops);
}

function renderVectorChartOntoPdf(
  page: PDFPage,
  ctx: IPdfRenderContext,
  chart: ISlideChartElement,
  theme: ISlideTheme,
  tf: ISlideFrameTransform
): void {
  const m = createCoordinateMapper(tf);
  const palette = resolveChartPalette(chart.colors, theme);
  const textCol = parseColorRgb(theme.colors.text);
  const mutedCol = { r: 0.4, g: 0.45, b: 0.53 };
  const gridCol = { r: 0.85, g: 0.88, b: 0.92 };

  // Card background
  page.drawRectangle({
    x: m.x(chart.x),
    y: m.rectY(chart.y, chart.height),
    width: m.len(chart.width),
    height: m.len(chart.height),
    color: rgb(1, 1, 1),
    borderColor: rgb(0.82, 0.86, 0.91),
    borderWidth: Math.max(0.5, m.len(0.8)),
  });

  const titleOffset = chart.title ? 26 : 10;
  if (chart.title) {
    drawSafeTextLine(
      page,
      ctx,
      chart.title,
      m.x(chart.x + chart.width / 2),
      m.y(chart.y + 19),
      m.len(12),
      textCol,
      true,
      'center'
    );
  }

  const categories = chart.categories.length > 0 ? chart.categories : ['Q1', 'Q2', 'Q3', 'Q4'];
  const series =
    chart.series.length > 0
      ? chart.series
      : [{ name: 'Series 1', values: categories.map((_, i) => (i + 1) * 20) }];
  const legendSpace = chart.showLegend !== false ? 24 : 8;

  if (chart.chartType === 'pie' || chart.chartType === 'doughnut' || chart.chartType === 'pie3d' || chart.chartType === 'sunburst') {
    const vals = categories.map((_, idx) => Math.max(0, Number(series[0]?.values[idx] ?? 0)));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = chart.x + chart.width * 0.42;
    const cy = chart.y + titleOffset + (chart.height - titleOffset - 8) / 2;
    const outerR = Math.min(chart.width * 0.3, (chart.height - titleOffset - 20) / 2);

    let startA = -Math.PI / 2;
    vals.forEach((v, idx) => {
      const sweep = (v / total) * Math.PI * 2;
      const steps = Math.max(8, Math.ceil((sweep / (Math.PI * 2)) * 40));
      const pts: Array<{ x: number; y: number }> = [{ x: m.x(cx), y: m.y(cy) }];
      for (let s = 0; s <= steps; s++) {
        const a = startA + (sweep * s) / steps;
        pts.push({ x: m.x(cx + outerR * Math.cos(a)), y: m.y(cy + outerR * Math.sin(a)) });
      }
      const col = parseColorRgb(palette[idx % palette.length]);
      drawPolygonPdf(page, pts, col, { r: 1, g: 1, b: 1 }, m.len(1));
      startA += sweep;
    });

    if (chart.chartType === 'doughnut') {
      page.drawCircle({
        x: m.x(cx),
        y: m.y(cy),
        size: m.len(outerR * 0.52),
        color: rgb(1, 1, 1),
      });
    }

    if (chart.showLegend !== false) {
      categories.slice(0, 6).forEach((cat, idx) => {
        const ly = chart.y + titleOffset + 18 + idx * 18;
        const lx = chart.x + chart.width * 0.72;
        const col = parseColorRgb(palette[idx % palette.length]);
        page.drawRectangle({
          x: m.x(lx),
          y: m.rectY(ly - 8, 8),
          width: m.len(8),
          height: m.len(8),
          color: rgb(col.r, col.g, col.b),
        });
        drawSafeTextLine(page, ctx, cat, m.x(lx + 12), m.y(ly - 1), m.len(9.5), textCol, false, 'left');
      });
    }
    return;
  }

  const plotLeft = chart.x + 42;
  const plotRight = chart.x + chart.width - 16;
  const plotTop = chart.y + titleOffset + 8;
  const plotBottom = chart.y + chart.height - legendSpace - 18;
  const plotW = Math.max(30, plotRight - plotLeft);
  const plotH = Math.max(30, plotBottom - plotTop);

  let maxVal = 0;
  for (const s of series) {
    for (const v of s.values) {
      if (Number(v) > maxVal) maxVal = Number(v);
    }
  }
  maxVal = maxVal > 0 ? maxVal * 1.15 : 100;

  for (let t = 0; t <= 4; t++) {
    const gy = plotBottom - (plotH * t) / 4;
    page.drawLine({
      start: { x: m.x(plotLeft), y: m.y(gy) },
      end: { x: m.x(plotRight), y: m.y(gy) },
      thickness: Math.max(0.4, m.len(0.6)),
      color: rgb(gridCol.r, gridCol.g, gridCol.b),
    });
  }

  const slotW = plotW / Math.max(1, categories.length);
  categories.forEach((cat, idx) => {
    const cx = plotLeft + idx * slotW + slotW / 2;
    drawSafeTextLine(page, ctx, cat, m.x(cx), m.y(plotBottom + 12), m.len(9), mutedCol, false, 'center');
  });

  if (chart.chartType === 'bar' || chart.chartType === 'barStacked' || chart.chartType === 'bar3d') {
    const slotH = plotH / Math.max(1, categories.length);
    const barH = Math.max(4, (slotH * 0.68) / series.length);
    categories.forEach((_, cIdx) => {
      series.forEach((s, sIdx) => {
        const val = Math.max(0, Number(s.values[cIdx] ?? 0));
        const bw = (val / maxVal) * plotW;
        const by = plotTop + cIdx * slotH + slotH * 0.16 + sIdx * barH;
        const col = parseColorRgb(s.color || palette[sIdx % palette.length]);
        page.drawRectangle({
          x: m.x(plotLeft),
          y: m.rectY(by, barH - 1),
          width: m.len(Math.max(1, bw)),
          height: m.len(Math.max(2, barH - 1)),
          color: rgb(col.r, col.g, col.b),
        });
      });
    });
  } else {
    const colSeries =
      chart.chartType === 'column' || chart.chartType === 'columnStacked' || chart.chartType === 'column3d' || chart.chartType === 'histogram' || chart.chartType === 'waterfall' || chart.chartType === 'funnel' || chart.chartType === 'treemap' || chart.chartType === 'heatmap' || chart.chartType === 'boxplot' || chart.chartType === 'candlestick' || chart.chartType === 'gauge' || chart.chartType === 'sankey'
        ? series.map((s, idx) => ({ s, idx }))
        : chart.chartType === 'combo'
          ? series
              .map((s, idx) => ({ s, idx }))
              .filter((x) => (x.s.seriesType ?? (x.idx === series.length - 1 && series.length > 1 ? 'line' : 'column')) === 'column')
          : [];
    const lnSeries =
      chart.chartType === 'line' || chart.chartType === 'area' || chart.chartType === 'scatter' || chart.chartType === 'bubble' || chart.chartType === 'radar'
        ? series.map((s, idx) => ({ s, idx }))
        : chart.chartType === 'combo'
          ? series
              .map((s, idx) => ({ s, idx }))
              .filter((x) => (x.s.seriesType ?? (x.idx === series.length - 1 && series.length > 1 ? 'line' : 'column')) === 'line')
          : [];

    if (colSeries.length > 0) {
      const groupW = slotW * 0.66;
      const barW = Math.max(3, groupW / colSeries.length - 2);
      categories.forEach((_, cIdx) => {
        const gLeft = plotLeft + cIdx * slotW + (slotW - groupW) / 2;
        colSeries.forEach(({ s, idx }, subIdx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          const bh = (val / maxVal) * plotH;
          const bx = gLeft + subIdx * (barW + 2);
          const col = parseColorRgb(s.color || palette[idx % palette.length]);
          page.drawRectangle({
            x: m.x(bx),
            y: m.rectY(plotBottom - bh, bh),
            width: m.len(barW),
            height: m.len(Math.max(1, bh)),
            color: rgb(col.r, col.g, col.b),
          });
        });
      });
    }

    for (const { s, idx } of lnSeries) {
      const col = parseColorRgb(s.color || palette[idx % palette.length]);
      const pts = categories.map((_, cIdx) => {
        const val = Math.max(0, Number(s.values[cIdx] ?? 0));
        return {
          sx: plotLeft + cIdx * slotW + slotW / 2,
          sy: plotBottom - (val / maxVal) * plotH,
        };
      });
      if (chart.chartType !== 'scatter') {
        for (let i = 0; i < pts.length - 1; i++) {
          page.drawLine({
            start: { x: m.x(pts[i].sx), y: m.y(pts[i].sy) },
            end: { x: m.x(pts[i + 1].sx), y: m.y(pts[i + 1].sy) },
            thickness: Math.max(1, m.len(2)),
            color: rgb(col.r, col.g, col.b),
          });
        }
      }
      for (const p of pts) {
        page.drawCircle({
          x: m.x(p.sx),
          y: m.y(p.sy),
          size: Math.max(1.5, m.len(3)),
          color: rgb(col.r, col.g, col.b),
        });
      }
    }
  }

  if (chart.showLegend !== false) {
    const itemW = Math.min(100, (chart.width - 20) / Math.max(1, series.length));
    const startX = chart.x + (chart.width - itemW * series.length) / 2;
    const ly = chart.y + chart.height - 8;
    series.forEach((s, idx) => {
      const col = parseColorRgb(s.color || palette[idx % palette.length]);
      const ix = startX + idx * itemW;
      page.drawRectangle({
        x: m.x(ix),
        y: m.rectY(ly - 7, 7),
        width: m.len(7),
        height: m.len(7),
        color: rgb(col.r, col.g, col.b),
      });
      drawSafeTextLine(page, ctx, s.name, m.x(ix + 10), m.y(ly - 1), m.len(8.5), textCol, false, 'left');
    });
  }
}

function renderSmartArtOntoPdf(
  page: PDFPage,
  ctx: IPdfRenderContext,
  smartArt: ISlideSmartArtElement,
  theme: ISlideTheme,
  tf: ISlideFrameTransform
): void {
  const m = createCoordinateMapper(tf);
  const palette = resolveChartPalette(
    smartArt.accentColor ? [smartArt.accentColor, ...resolveChartPalette(undefined, theme)] : undefined,
    theme
  );
  const items = smartArt.items && smartArt.items.length > 0 ? smartArt.items : [{ id: '1', title: '步骤 1' }];
  const topPad = smartArt.title ? 26 : 4;
  const bodyH = Math.max(40, smartArt.height - topPad - 4);

  if (smartArt.title) {
    drawSafeTextLine(
      page,
      ctx,
      smartArt.title,
      m.x(smartArt.x + smartArt.width / 2),
      m.y(smartArt.y + 18),
      m.len(12),
      parseColorRgb(theme.colors.text),
      true,
      'center'
    );
  }

  let presShapes: Record<string, ISmartArtPresentationShape> | undefined =
    smartArt.presentationShapes && Object.keys(smartArt.presentationShapes).length > 0
      ? smartArt.presentationShapes
      : smartArt.smartArtData?.presentationShapes &&
          Object.keys(smartArt.smartArtData.presentationShapes).length > 0
        ? smartArt.smartArtData.presentationShapes
        : undefined;
  let presOrder: string[] =
    smartArt.presentationShapeOrder && smartArt.presentationShapeOrder.length > 0
      ? smartArt.presentationShapeOrder
      : smartArt.smartArtData?.presentationShapeOrder ?? [];
  let vpW = smartArt.smartArtData?.viewport?.width || smartArt.width || 600;
  let vpH = smartArt.smartArtData?.viewport?.height || bodyH;

  if (!presShapes) {
    const computed = smartArt.smartArtData
      ? rebuildSmartArtPresentationShapes(smartArt.smartArtData, smartArt.width, bodyH, palette)
      : smartArtItemsToData({
          layout: smartArt.layout ?? smartArt.smartArtType ?? 'process',
          layoutId: smartArt.layoutId,
          items,
          width: smartArt.width,
          height: bodyH,
          rebuildFromItems: true,
        });
    presShapes = computed.presentationShapes;
    presOrder = computed.presentationShapeOrder;
    vpW = computed.viewport?.width || smartArt.width || 600;
    vpH = computed.viewport?.height || bodyH;
  }

  const order = presOrder.length > 0 ? presOrder : Object.keys(presShapes);
  const sx = Math.max(1, smartArt.width) / Math.max(1, vpW);
  const sy = bodyH / Math.max(1, vpH);

  // Pass 1: Vector connectors, arrows, hierarchy tree branches & timeline spines
  for (const sid of order) {
    const ps = presShapes[sid];
    if (!ps || ps.role === SmartArtPresentationShapeRoleEnum.Node) continue;
    const pTf = ps.transform;
    const x1 = smartArt.x + (pTf.flipX ? pTf.left + pTf.width : pTf.left) * sx;
    const y1 = smartArt.y + topPad + (pTf.flipY ? pTf.top + pTf.height : pTf.top) * sy;
    const x2 = smartArt.x + (pTf.flipX ? pTf.left : pTf.left + pTf.width) * sx;
    const y2 = smartArt.y + topPad + (pTf.flipY ? pTf.top : pTf.top + pTf.height) * sy;
    const lineCol = parseColorRgb(ps.shapeData.stroke?.color, { r: 0.39, g: 0.45, b: 0.55 });
    const thickness = Math.max(0.6, m.len(ps.shapeData.stroke?.width ?? 1.5));
    const st = String(ps.shapeData.shapeType || '');

    if (st === ShapeTypeEnum.BentConnector3) {
      if (Math.abs(y2 - y1) >= Math.abs(x2 - x1)) {
        const midY = (y1 + y2) / 2;
        page.drawLine({
          start: { x: m.x(x1), y: m.y(y1) },
          end: { x: m.x(x1), y: m.y(midY) },
          thickness,
          color: rgb(lineCol.r, lineCol.g, lineCol.b),
        });
        page.drawLine({
          start: { x: m.x(x1), y: m.y(midY) },
          end: { x: m.x(x2), y: m.y(midY) },
          thickness,
          color: rgb(lineCol.r, lineCol.g, lineCol.b),
        });
        page.drawLine({
          start: { x: m.x(x2), y: m.y(midY) },
          end: { x: m.x(x2), y: m.y(y2) },
          thickness,
          color: rgb(lineCol.r, lineCol.g, lineCol.b),
        });
      } else {
        const midX = (x1 + x2) / 2;
        page.drawLine({
          start: { x: m.x(x1), y: m.y(y1) },
          end: { x: m.x(midX), y: m.y(y1) },
          thickness,
          color: rgb(lineCol.r, lineCol.g, lineCol.b),
        });
        page.drawLine({
          start: { x: m.x(midX), y: m.y(y1) },
          end: { x: m.x(midX), y: m.y(y2) },
          thickness,
          color: rgb(lineCol.r, lineCol.g, lineCol.b),
        });
        page.drawLine({
          start: { x: m.x(midX), y: m.y(y2) },
          end: { x: m.x(x2), y: m.y(y2) },
          thickness,
          color: rgb(lineCol.r, lineCol.g, lineCol.b),
        });
      }
    } else if (st === ShapeTypeEnum.RightArrow) {
      const cy = (y1 + y2) / 2;
      page.drawLine({
        start: { x: m.x(x1), y: m.y(cy) },
        end: { x: m.x(x2), y: m.y(cy) },
        thickness,
        color: rgb(lineCol.r, lineCol.g, lineCol.b),
      });
      const dir = x2 >= x1 ? 1 : -1;
      const headPts = [
        { x: m.x(x2), y: m.y(cy) },
        { x: m.x(x2 - dir * 5), y: m.y(cy - 3.5) },
        { x: m.x(x2 - dir * 5), y: m.y(cy + 3.5) },
      ];
      drawPolygonPdf(page, headPts, lineCol, null, 0);
    } else {
      page.drawLine({
        start: { x: m.x(x1), y: m.y(y1) },
        end: { x: m.x(x2), y: m.y(y2) },
        thickness,
        color: rgb(lineCol.r, lineCol.g, lineCol.b),
      });
    }
  }

  // Pass 2: Vector node shapes (chevrons, ellipses, trapezoids, gears, quadrants, hierarchy boxes) & recursive labels
  let nodeIdx = 0;
  for (const sid of order) {
    const ps = presShapes[sid];
    if (!ps || ps.role !== SmartArtPresentationShapeRoleEnum.Node) continue;
    const cx = smartArt.x + ps.transform.left * sx;
    const cy = smartArt.y + topPad + ps.transform.top * sy;
    const sw = Math.max(14, ps.transform.width * sx);
    const sh = Math.max(12, ps.transform.height * sy);
    const fillCol = parseColorRgb(
      ps.shapeData.fill?.color || smartArt.accentColor || palette[nodeIdx % palette.length]
    );
    const strokeCol = parseColorRgb(ps.shapeData.stroke?.color, { r: 1, g: 1, b: 1 });
    const strokeW = m.len(ps.shapeData.stroke?.width ?? 1);
    const st = String(ps.shapeData.shapeType || ShapeTypeEnum.RoundRect);
    nodeIdx += 1;

    if (st === ShapeTypeEnum.Ellipse) {
      page.drawEllipse({
        x: m.x(cx + sw / 2),
        y: m.y(cy + sh / 2),
        xScale: m.len(sw / 2),
        yScale: m.len(sh / 2),
        color: rgb(fillCol.r, fillCol.g, fillCol.b),
        borderColor: rgb(strokeCol.r, strokeCol.g, strokeCol.b),
        borderWidth: strokeW,
      });
    } else if (st === ShapeTypeEnum.Chevron) {
      const notch = Math.min(sw * 0.2, sh * 0.42);
      const midY = cy + sh / 2;
      const pts = [
        { x: m.x(cx), y: m.y(cy) },
        { x: m.x(cx + sw - notch), y: m.y(cy) },
        { x: m.x(cx + sw), y: m.y(midY) },
        { x: m.x(cx + sw - notch), y: m.y(cy + sh) },
        { x: m.x(cx), y: m.y(cy + sh) },
        { x: m.x(cx + notch), y: m.y(midY) },
      ];
      drawPolygonPdf(page, pts, fillCol, strokeCol, strokeW);
    } else if (st === ShapeTypeEnum.Trapezoid) {
      const inset = Math.min(sw * 0.16, 26);
      const pts = [
        { x: m.x(cx + inset), y: m.y(cy) },
        { x: m.x(cx + sw - inset), y: m.y(cy) },
        { x: m.x(cx + sw), y: m.y(cy + sh) },
        { x: m.x(cx), y: m.y(cy + sh) },
      ];
      drawPolygonPdf(page, pts, fillCol, strokeCol, strokeW);
    } else if (st === ShapeTypeEnum.NonIsoscelesTrapezoid) {
      const inset = Math.min(sw * 0.16, 26);
      const pts = [
        { x: m.x(cx), y: m.y(cy) },
        { x: m.x(cx + sw), y: m.y(cy) },
        { x: m.x(cx + sw - inset), y: m.y(cy + sh) },
        { x: m.x(cx + inset), y: m.y(cy + sh) },
      ];
      drawPolygonPdf(page, pts, fillCol, strokeCol, strokeW);
    } else if (st === ShapeTypeEnum.Parallelogram) {
      const skew = Math.min(sw * 0.1, sh * 0.35);
      const pts = [
        { x: m.x(cx + skew), y: m.y(cy) },
        { x: m.x(cx + sw), y: m.y(cy) },
        { x: m.x(cx + sw - skew), y: m.y(cy + sh) },
        { x: m.x(cx), y: m.y(cy + sh) },
      ];
      drawPolygonPdf(page, pts, fillCol, strokeCol, strokeW);
    } else if (st === ShapeTypeEnum.Gear6) {
      const teeth = 8;
      const pts: Array<{ x: number; y: number }> = [];
      for (let i = 0; i < teeth * 2; i++) {
        const ang = -Math.PI / 2 + (i * Math.PI * 2) / (teeth * 2);
        const rx = (sw / 2) * (i % 2 === 0 ? 1 : 0.76);
        const ry = (sh / 2) * (i % 2 === 0 ? 1 : 0.76);
        pts.push({
          x: m.x(cx + sw / 2 + rx * Math.cos(ang)),
          y: m.y(cy + sh / 2 + ry * Math.sin(ang)),
        });
      }
      drawPolygonPdf(page, pts, fillCol, strokeCol, strokeW);
    } else {
      page.drawRectangle({
        x: m.x(cx),
        y: m.rectY(cy, sh),
        width: m.len(sw),
        height: m.len(sh),
        color: rgb(fillCol.r, fillCol.g, fillCol.b),
        borderColor: rgb(strokeCol.r, strokeCol.g, strokeCol.b),
        borderWidth: strokeW,
      });
    }

    const rawText =
      ps.shapeData.shapeText?.text ??
      documentDataToPlainText(ps.shapeData.shapeText?.dataModel?.doc) ??
      '';
    if (rawText) {
      const lines = rawText.split('\n').filter((l) => l.length > 0);
      const titleLine = lines[0] ?? '';
      const subLine = lines.length > 1 ? lines.slice(1).join(' ') : '';
      const titleFs = sh < 22 ? 8.5 : 10.5;
      drawSafeTextLine(
        page,
        ctx,
        titleLine,
        m.x(cx + sw / 2),
        m.y(cy + sh / 2 + (subLine && sh >= 28 ? -2 : 3.5)),
        m.len(titleFs),
        { r: 1, g: 1, b: 1 },
        true,
        'center'
      );
      if (subLine && sh >= 28) {
        drawSafeTextLine(
          page,
          ctx,
          subLine,
          m.x(cx + sw / 2),
          m.y(cy + sh / 2 + 11),
          m.len(8.5),
          { r: 0.92, g: 0.95, b: 1 },
          false,
          'center'
        );
      }
    }
  }
}

async function renderSingleElementOntoPdf(
  page: PDFPage,
  ctx: IPdfRenderContext,
  el: ISlideElement,
  elementsMap: Record<string, ISlideElement>,
  theme: ISlideTheme,
  tf: ISlideFrameTransform
): Promise<void> {
  if (!el || el.hidden) return;
  const m = createCoordinateMapper(tf);

  if (el.type === 'group') {
    const worldChildren = resolveGroupChildrenInWorld(el);
    const childMap: Record<string, ISlideElement> = {};
    for (const ch of worldChildren) {
      childMap[ch.id] = ch;
    }
    for (const ch of worldChildren) {
      await renderSingleElementOntoPdf(page, ctx, ch, childMap, theme, tf);
    }
    return;
  }

  if (el.type === 'shape') {
    const fillCol = parseColorRgb(el.gradientFrom || el.fillColor, parseColorRgb(theme.colors.accent1));
    const strokeCol = el.strokeWidth > 0 ? parseColorRgb(el.strokeColor) : null;
    if (el.shapeType === 'custom' && el.customPolygons && el.customPolygons.length > 0) {
      for (const ring of el.customPolygons) {
        const pdfPts = ring.map((p) => ({
          x: m.x(el.x + p.x * el.width),
          y: m.y(el.y + p.y * el.height),
        }));
        drawPolygonPdf(page, pdfPts, fillCol, strokeCol, m.len(el.strokeWidth));
      }
    } else if (el.shapeType === 'ellipse') {
      page.drawEllipse({
        x: m.x(el.x + el.width / 2),
        y: m.y(el.y + el.height / 2),
        xScale: m.len(el.width / 2),
        yScale: m.len(el.height / 2),
        color: rgb(fillCol.r, fillCol.g, fillCol.b),
        ...(strokeCol ? { borderColor: rgb(strokeCol.r, strokeCol.g, strokeCol.b), borderWidth: m.len(el.strokeWidth) } : {}),
      });
    } else if (el.shapeType === 'rect' || el.shapeType === 'roundRect') {
      page.drawRectangle({
        x: m.x(el.x),
        y: m.rectY(el.y, el.height),
        width: m.len(el.width),
        height: m.len(el.height),
        color: rgb(fillCol.r, fillCol.g, fillCol.b),
        ...(strokeCol ? { borderColor: rgb(strokeCol.r, strokeCol.g, strokeCol.b), borderWidth: m.len(el.strokeWidth) } : {}),
      });
    } else {
      const localPts = getShapePolygonPoints(el.shapeType, el.width, el.height);
      const pdfPts = localPts.map((p) => ({ x: m.x(el.x + p.x), y: m.y(el.y + p.y) }));
      drawPolygonPdf(page, pdfPts, fillCol, strokeCol, m.len(el.strokeWidth));
    }

    if (el.text) {
      const lines = el.text.split('\n');
      const fs = el.fontSize ?? 15;
      const totalTextH = lines.length * fs * 1.25;
      const startY = el.y + (el.height - totalTextH) / 2 + fs * 0.9;
      const tCol = parseColorRgb(el.textColor, { r: 1, g: 1, b: 1 });
      lines.forEach((ln, idx) => {
        drawSafeTextLine(
          page,
          ctx,
          ln,
          m.x(el.x + el.width / 2),
          m.y(startY + idx * fs * 1.25),
          m.len(fs),
          tCol,
          el.fontWeight === 'bold',
          'center'
        );
      });
    }
  } else if (el.type === 'connector') {
    const geom = resolveConnectorEndpoints(el, elementsMap);
    const sCol = parseColorRgb(el.strokeColor, parseColorRgb(theme.colors.accent1));
    const thick = Math.max(0.8, m.len(el.strokeWidth || 2));
    if (el.connectorType === 'elbow') {
      page.drawLine({ start: { x: m.x(geom.x1), y: m.y(geom.y1) }, end: { x: m.x(geom.midX), y: m.y(geom.y1) }, thickness: thick, color: rgb(sCol.r, sCol.g, sCol.b) });
      page.drawLine({ start: { x: m.x(geom.midX), y: m.y(geom.y1) }, end: { x: m.x(geom.midX), y: m.y(geom.y2) }, thickness: thick, color: rgb(sCol.r, sCol.g, sCol.b) });
      page.drawLine({ start: { x: m.x(geom.midX), y: m.y(geom.y2) }, end: { x: m.x(geom.x2), y: m.y(geom.y2) }, thickness: thick, color: rgb(sCol.r, sCol.g, sCol.b) });
    } else {
      page.drawLine({ start: { x: m.x(geom.x1), y: m.y(geom.y1) }, end: { x: m.x(geom.x2), y: m.y(geom.y2) }, thickness: thick, color: rgb(sCol.r, sCol.g, sCol.b) });
    }
    if (el.endArrow) {
      const aLen = 7;
      const a1 = geom.endAngleRad + Math.PI * 0.82;
      const a2 = geom.endAngleRad - Math.PI * 0.82;
      drawPolygonPdf(
        page,
        [
          { x: m.x(geom.x2), y: m.y(geom.y2) },
          { x: m.x(geom.x2 + aLen * Math.cos(a1)), y: m.y(geom.y2 + aLen * Math.sin(a1)) },
          { x: m.x(geom.x2 + aLen * Math.cos(a2)), y: m.y(geom.y2 + aLen * Math.sin(a2)) },
        ],
        sCol,
        null,
        0
      );
    }
    if (el.label) {
      drawSafeTextLine(
        page,
        ctx,
        el.label,
        m.x(geom.midX),
        m.y(geom.midY - 5),
        m.len(10),
        parseColorRgb(el.labelColor || el.strokeColor),
        false,
        'center'
      );
    }
  } else if (el.type === 'text') {
    if (el.fillColor) {
      const fCol = parseColorRgb(el.fillColor, { r: 1, g: 1, b: 1 });
      page.drawRectangle({
        x: m.x(el.x),
        y: m.rectY(el.y, el.height),
        width: m.len(el.width),
        height: m.len(el.height),
        color: rgb(fCol.r, fCol.g, fCol.b),
        ...(el.strokeColor && (el.strokeWidth ?? 0) > 0
          ? {
              borderColor: rgb(
                parseColorRgb(el.strokeColor).r,
                parseColorRgb(el.strokeColor).g,
                parseColorRgb(el.strokeColor).b
              ),
              borderWidth: m.len(el.strokeWidth ?? 1),
            }
          : {}),
      });
    }

    const fs = el.fontSize ?? 18;
    const lh = fs * (el.lineHeight ?? 1.35);
    const lines = (el.text || '').split('\n');
    const pad = el.paddingPt ?? 6;
    const totalH = lines.length * lh;
    const startSy =
      el.verticalAlign === 'middle'
        ? el.y + (el.height - totalH) / 2 + fs * 0.88
        : el.verticalAlign === 'bottom'
          ? el.y + el.height - totalH - pad + fs * 0.88
          : el.y + pad + fs * 0.92;
    const textCol = parseColorRgb(
      el.wordArt?.enabled ? el.wordArt.gradientFrom : el.color || theme.colors.text
    );
    const align = el.align === 'center' ? 'center' : el.align === 'right' ? 'right' : 'left';
    const anchorX =
      align === 'center'
        ? el.x + el.width / 2
        : align === 'right'
          ? el.x + el.width - pad
          : el.x + pad;
    const isBold =
      el.fontWeight === 'bold' || (typeof el.fontWeight === 'number' && el.fontWeight >= 600);

    lines.forEach((line, idx) => {
      const prefix = el.bullet ? (el.bullet === 'number' ? `${idx + 1}. ` : '• ') : '';
      drawSafeTextLine(
        page,
        ctx,
        prefix + line,
        m.x(anchorX),
        m.y(startSy + idx * lh),
        m.len(fs),
        textCol,
        isBold,
        align
      );
    });
  } else if (el.type === 'table') {
    const borderCol = parseColorRgb(el.borderColor || '#cbd5e1');
    let curY = el.y;
    for (let r = 0; r < el.rows; r++) {
      const rh = el.rowHeights[r] ?? el.height / Math.max(1, el.rows);
      let curX = el.x;
      const isHeader = el.headerRow !== false && r === 0;
      for (let c = 0; c < el.cols; c++) {
        const cw = el.colWidths[c] ?? el.width / Math.max(1, el.cols);
        const cell = el.cells[r]?.[c];
        if (!cell?.mergedInto) {
          const bgCol = parseColorRgb(
            cell?.bg ||
              (isHeader
                ? el.headerBg || theme.colors.primary
                : r % 2 === 1
                  ? el.zebraBg || '#f8fafc'
                  : '#ffffff')
          );
          const fgCol = parseColorRgb(
            cell?.color || (isHeader ? el.headerColor || '#ffffff' : theme.colors.text)
          );
          page.drawRectangle({
            x: m.x(curX),
            y: m.rectY(curY, rh),
            width: m.len(cw),
            height: m.len(rh),
            color: rgb(bgCol.r, bgCol.g, bgCol.b),
            borderColor: rgb(borderCol.r, borderCol.g, borderCol.b),
            borderWidth: Math.max(0.4, m.len(0.75)),
          });
          if (cell?.text) {
            const cellAlign = cell.align ?? 'left';
            const tx =
              cellAlign === 'center'
                ? curX + cw / 2
                : cellAlign === 'right'
                  ? curX + cw - 8
                  : curX + 8;
            const cfs = cell.fontSize ?? 11;
            drawSafeTextLine(
              page,
              ctx,
              cell.text,
              m.x(tx),
              m.y(curY + rh / 2 + cfs * 0.35),
              m.len(cfs),
              fgCol,
              Boolean(cell.bold || isHeader),
              cellAlign
            );
          }
        }
        curX += cw;
      }
      curY += rh;
    }
  } else if (el.type === 'chart') {
    renderVectorChartOntoPdf(page, ctx, el, theme, tf);
  } else if (el.type === 'smartArt') {
    renderSmartArtOntoPdf(page, ctx, el, theme, tf);
  } else if (el.type === 'image' && el.src.startsWith('data:image/')) {
    try {
      const comma = el.src.indexOf(',');
      const header = el.src.slice(0, comma);
      const b64 = el.src.slice(comma + 1);
      const bytes =
        typeof Buffer !== 'undefined'
          ? new Uint8Array(Buffer.from(b64, 'base64'))
          : Uint8Array.from(atob(b64), (ch) => ch.charCodeAt(0));
      if (header.includes('png')) {
        const img = await ctx.pdfDoc.embedPng(bytes);
        page.drawImage(img, {
          x: m.x(el.x),
          y: m.rectY(el.y, el.height),
          width: m.len(el.width),
          height: m.len(el.height),
        });
      } else if (header.includes('jpeg') || header.includes('jpg')) {
        const img = await ctx.pdfDoc.embedJpg(bytes);
        page.drawImage(img, {
          x: m.x(el.x),
          y: m.rectY(el.y, el.height),
          width: m.len(el.width),
          height: m.len(el.height),
        });
      }
    } catch {
      // Ignore unsupported inline image formats gracefully
    }
  } else if (el.type === 'codeBlock') {
    page.drawRectangle({
      x: m.x(el.x),
      y: m.rectY(el.y, el.height),
      width: m.len(el.width),
      height: m.len(el.height),
      color: rgb(0.06, 0.09, 0.16),
    });
    el.code.split('\n').slice(0, 12).forEach((ln, idx) => {
      drawSafeTextLine(
        page,
        ctx,
        ln,
        m.x(el.x + 12),
        m.y(el.y + 24 + idx * 15),
        m.len(el.fontSize ?? 11),
        { r: 0.89, g: 0.91, b: 0.94 },
        false,
        'left'
      );
    });
  } else if (el.type === 'sheetEmbed') {
    page.drawRectangle({
      x: m.x(el.x),
      y: m.rectY(el.y, el.height),
      width: m.len(el.width),
      height: m.len(el.height),
      color: rgb(1, 1, 1),
      borderColor: rgb(0.06, 0.72, 0.5),
      borderWidth: m.len(1),
    });
    if (el.title) {
      drawSafeTextLine(
        page,
        ctx,
        el.title,
        m.x(el.x + 10),
        m.y(el.y + 18),
        m.len(12),
        parseColorRgb(el.accentColor || '#059669'),
        true,
        'left'
      );
    }
  } else if (el.type === 'video' || el.type === 'audio') {
    const accentCol = parseColorRgb(theme.colors.accent1);
    page.drawRectangle({
      x: m.x(el.x),
      y: m.rectY(el.y, el.height),
      width: m.len(el.width),
      height: m.len(el.height),
      color: el.type === 'video' ? rgb(0.06, 0.09, 0.16) : rgb(0.12, 0.16, 0.23),
      borderColor: rgb(0.28, 0.33, 0.41),
      borderWidth: Math.max(0.6, m.len(1)),
    });
    const cx = el.type === 'video' ? el.x + el.width / 2 : el.x + 28;
    const cy = el.y + el.height / 2;
    const r = el.type === 'video' ? Math.min(20, Math.min(el.width, el.height) * 0.15) : 13;
    page.drawCircle({
      x: m.x(cx),
      y: m.y(cy),
      size: m.len(r),
      color: rgb(accentCol.r, accentCol.g, accentCol.b),
    });
    drawPolygonPdf(
      page,
      [
        { x: m.x(cx - r * 0.3), y: m.y(cy - r * 0.42) },
        { x: m.x(cx - r * 0.3), y: m.y(cy + r * 0.42) },
        { x: m.x(cx + r * 0.46), y: m.y(cy) },
      ],
      { r: 1, g: 1, b: 1 },
      null,
      0
    );
    drawSafeTextLine(
      page,
      ctx,
      el.name || (el.type === 'video' ? '视频媒体 (VIDEO)' : '音频媒体 (AUDIO)'),
      m.x(el.type === 'video' ? el.x + 12 : cx + r + 10),
      m.y(el.type === 'video' ? el.y + el.height - 10 : cy + 4),
      m.len(10.5),
      { r: 0.92, g: 0.95, b: 0.98 },
      true,
      'left'
    );
  }
}

async function renderSlideOntoPdfFrame(
  page: PDFPage,
  ctx: IPdfRenderContext,
  slide: ISlidePage,
  snapshot: ISlideUnitData,
  slideIndexOneBased: number,
  tf: ISlideFrameTransform
): Promise<void> {
  const m = createCoordinateMapper(tf);
  const slideW = snapshot.slideSize.widthPt || 960;
  const slideH = snapshot.slideSize.heightPt || 540;
  const theme = snapshot.theme ?? SLIDE_THEME_PRESETS[0];
  const matchedLayout = snapshot.layouts?.find((l) => l.id === slide.layoutId);
  const master =
    (matchedLayout
      ? snapshot.masters.find((ms) => ms.id === matchedLayout.masterId)
      : undefined) ?? snapshot.masters[0];

  // Background
  const bg =
    slide.background ??
    matchedLayout?.background ??
    master?.background ?? { type: 'solid', color: theme.colors.background };
  if (bg.type === 'gradient' && bg.gradientFrom && bg.gradientTo) {
    const c1 = parseColorRgb(bg.gradientFrom);
    const c2 = parseColorRgb(bg.gradientTo);
    const bands = 24;
    const bandH = slideH / bands;
    for (let i = 0; i < bands; i++) {
      const col = lerpColor(c1, c2, i / (bands - 1));
      page.drawRectangle({
        x: m.x(0),
        y: m.rectY(i * bandH, bandH + 0.5),
        width: m.len(slideW),
        height: m.len(bandH + 0.5),
        color: rgb(col.r, col.g, col.b),
      });
    }
  } else {
    const bgCol = parseColorRgb(bg.color || theme.colors.background, { r: 1, g: 1, b: 1 });
    page.drawRectangle({
      x: m.x(0),
      y: m.rectY(0, slideH),
      width: m.len(slideW),
      height: m.len(slideH),
      color: rgb(bgCol.r, bgCol.g, bgCol.b),
    });
  }

  if (master?.accentBar) {
    const pCol = parseColorRgb(theme.colors.primary);
    page.drawRectangle({
      x: m.x(0),
      y: m.rectY(0, 4),
      width: m.len(slideW),
      height: m.len(4),
      color: rgb(pCol.r, pCol.g, pCol.b),
    });
  }

  // Master global elements behind slide elements
  if (master?.masterElements && master.masterElements.length > 0) {
    const masterMap: Record<string, ISlideElement> = {};
    for (const mEl of master.masterElements) {
      if (mEl) masterMap[mEl.id] = mEl;
    }
    for (const mEl of master.masterElements) {
      await renderSingleElementOntoPdf(page, ctx, mEl, masterMap, theme, tf);
    }
  }

  // Optional layout elements behind slide elements
  if (matchedLayout?.layoutElements && matchedLayout.layoutElements.length > 0) {
    const layoutMap: Record<string, ISlideElement> = {};
    for (const lEl of matchedLayout.layoutElements) {
      if (lEl) layoutMap[lEl.id] = lEl;
    }
    for (const lEl of matchedLayout.layoutElements) {
      await renderSingleElementOntoPdf(page, ctx, lEl, layoutMap, theme, tf);
    }
  }

  // Slide elements in layer order
  for (const elId of slide.elementOrder) {
    const el = slide.elements[elId];
    if (!el || el.hidden) continue;
    await renderSingleElementOntoPdf(page, ctx, el, slide.elements, theme, tf);
  }

  // Master footer text
  if (master?.footerText) {
    drawSafeTextLine(
      page,
      ctx,
      master.footerText,
      m.x(18),
      m.y(slideH - 14),
      m.len(9.5),
      { r: 0.4, g: 0.45, b: 0.53 },
      false,
      'left'
    );
  }

  // Slide number
  if (slide.showSlideNumber !== false) {
    drawSafeTextLine(
      page,
      ctx,
      String(slideIndexOneBased),
      m.x(slideW - 18),
      m.y(slideH - 14),
      m.len(10),
      { r: 0.4, g: 0.45, b: 0.53 },
      false,
      'right'
    );
  }
}

/**
 * Exports an `ISlideUnitData` presentation snapshot directly to crisp vector PDF bytes (`Uint8Array`) using `pdf-lib`.
 */
export async function exportSlidesToPdfBytes(
  rawSnapshot: ISlideUnitData,
  options?: ISlidePdfExportOptions
): Promise<Uint8Array> {
  const snapshot = options?.datasets
    ? compileSlidesWithDataset(rawSnapshot, options.datasets, options.templateOptions)
    : Tools.deepClone(rawSnapshot);

  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(snapshot.name || 'Univer Slides Presentation');
  pdfDoc.setCreator('Univer Slides (@yudaocode/univer-slides)');

  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const cjkFontRef = registerCjkType0Font(pdfDoc);

  const ctx: IPdfRenderContext = {
    pdfDoc,
    fontRegular,
    fontBold,
    cjkFontRef,
    pageCjkFontKey: new WeakMap(),
  };

  const includeHidden =
    options?.printOptions?.includeHidden !== undefined
      ? options.printOptions.includeHidden
      : options?.printOptions?.includeHiddenSlides !== undefined
        ? options.printOptions.includeHiddenSlides
        : Boolean(options?.includeHiddenSlides);

  const candidateSlides = snapshot.slideOrder
    .map((id) => snapshot.slides[id])
    .filter((s): s is ISlidePage => Boolean(s && (includeHidden || !s.hidden)));

  const slideW = snapshot.slideSize.widthPt || 960;
  const slideH = snapshot.slideSize.heightPt || 540;

  if (candidateSlides.length === 0 && snapshot.slideOrder.length > 0) {
    const fallback = snapshot.slides[snapshot.slideOrder[0]];
    if (fallback) candidateSlides.push(fallback);
  }

  const selectedIndices = resolvePrintSlideIndices(candidateSlides.length, options?.printOptions?.range);
  const visibleSlides = selectedIndices.map((i) => ({ slide: candidateSlides[i], oneBasedNumber: i + 1 }));

  const effectiveLayout =
    options?.printOptions?.layout ??
    (options?.handoutNotesMode ? SlidePrintLayoutType.NotesPages : SlidePrintLayoutType.FullPageSlides);
  const frameSlides = Boolean(options?.printOptions?.frameSlides);
  const overrideShowNumber = options?.printOptions?.showSlideNumber;

  if (effectiveLayout === SlidePrintLayoutType.Handout) {
    const perPage = options?.printOptions?.slidesPerPage ?? 6;
    const grid = getHandoutGridSpec(perPage);
    const order = options?.printOptions?.handoutOrder ?? SlidePrintHandoutOrder.Horizontal;
    const pageW = perPage === 4 || perPage === 9 ? 841.89 : 595.28;
    const pageH = perPage === 4 || perPage === 9 ? 595.28 : 841.89;
    const margin = 32;
    const gap = 16;

    for (let offset = 0; offset < visibleSlides.length; offset += perPage) {
      const chunk = visibleSlides.slice(offset, offset + perPage);
      const page = pdfDoc.addPage([pageW, pageH]);
      const cols = grid.cols;
      const rows = grid.rows;
      const cellW = (pageW - margin * 2 - gap * (cols - 1)) / cols;
      const cellH = (pageH - margin * 2 - gap * (rows - 1)) / rows;

      for (let k = 0; k < chunk.length; k++) {
        const entry = chunk[k];
        const r = grid.noteLinesBeside
          ? k
          : order === SlidePrintHandoutOrder.Vertical
            ? k % rows
            : Math.floor(k / cols);
        const c = grid.noteLinesBeside
          ? 0
          : order === SlidePrintHandoutOrder.Vertical
            ? Math.floor(k / rows)
            : k % cols;

        const boxLeft = margin + c * (cellW + gap);
        const boxTopPdfY = pageH - margin - r * (cellH + gap);
        const scale = Math.min(cellW / slideW, cellH / slideH);
        const renderedW = slideW * scale;
        const renderedH = slideH * scale;
        const frameX = boxLeft + (cellW - renderedW) / 2;
        const frameTopPdfY = boxTopPdfY - (cellH - renderedH) / 2;

        const slideForRender =
          overrideShowNumber !== undefined
            ? { ...entry.slide, showSlideNumber: overrideShowNumber }
            : entry.slide;

        await renderSlideOntoPdfFrame(page, ctx, slideForRender, snapshot, entry.oneBasedNumber, {
          originX: frameX,
          originYTop: frameTopPdfY,
          scale,
          slideHeightPt: slideH,
        });

        if (frameSlides || perPage > 1) {
          page.drawRectangle({
            x: frameX,
            y: frameTopPdfY - renderedH,
            width: renderedW,
            height: renderedH,
            borderColor: rgb(0.75, 0.8, 0.86),
            borderWidth: 0.7,
          });
        }

        if (grid.noteLinesBeside) {
          const linesLeft = margin + cellW + gap;
          const lineCount = 6;
          const lineSpacing = renderedH / (lineCount + 1);
          for (let ln = 1; ln <= lineCount; ln++) {
            const ly = frameTopPdfY - ln * lineSpacing;
            page.drawLine({
              start: { x: linesLeft, y: ly },
              end: { x: linesLeft + cellW, y: ly },
              thickness: 0.6,
              color: rgb(0.78, 0.82, 0.88),
            });
          }
        }
      }
    }
    return await pdfDoc.save();
  }

  for (let idx = 0; idx < visibleSlides.length; idx++) {
    const { slide: rawSlide, oneBasedNumber } = visibleSlides[idx];
    const slide =
      overrideShowNumber !== undefined
        ? { ...rawSlide, showSlideNumber: overrideShowNumber }
        : rawSlide;
    if (effectiveLayout === SlidePrintLayoutType.NotesPages) {
      // A4 Portrait Speaker Handout Mode (`595.28 x 841.89 pt`)
      const pageW = 595.28;
      const pageH = 841.89;
      const page = pdfDoc.addPage([pageW, pageH]);
      const margin = 36;
      const availW = pageW - margin * 2;
      const scale = Math.min(availW / slideW, 340 / slideH);
      const renderedW = slideW * scale;
      const renderedH = slideH * scale;
      const frameX = (pageW - renderedW) / 2;
      const frameTopPdfY = pageH - 58;

      drawSafeTextLine(
        page,
        ctx,
        `${snapshot.name}  ·  Slide ${oneBasedNumber} / ${candidateSlides.length}`,
        margin,
        pageH - 36,
        10,
        { r: 0.35, g: 0.4, b: 0.48 },
        true,
        'left'
      );

      await renderSlideOntoPdfFrame(page, ctx, slide, snapshot, oneBasedNumber, {
        originX: frameX,
        originYTop: frameTopPdfY,
        scale,
        slideHeightPt: slideH,
      });

      // Slide frame border
      page.drawRectangle({
        x: frameX,
        y: frameTopPdfY - renderedH,
        width: renderedW,
        height: renderedH,
        borderColor: rgb(0.75, 0.8, 0.86),
        borderWidth: 0.8,
      });

      // Speaker Notes Box in bottom half
      const notesTopY = frameTopPdfY - renderedH - 24;
      const notesBoxH = Math.max(120, notesTopY - margin);
      page.drawRectangle({
        x: margin,
        y: notesTopY - notesBoxH,
        width: availW,
        height: notesBoxH,
        color: rgb(0.98, 0.99, 1),
        borderColor: rgb(0.82, 0.86, 0.91),
        borderWidth: 0.8,
      });
      drawSafeTextLine(
        page,
        ctx,
        `演讲者备注 (Speaker Notes) — ${slide.title}`,
        margin + 14,
        notesTopY - 22,
        11,
        { r: 0.11, g: 0.3, b: 0.85 },
        true,
        'left'
      );
      const noteLines = (slide.speakerNotes || '（本页暂无演讲者备注）').split('\n');
      noteLines.slice(0, 16).forEach((ln, lIdx) => {
        drawSafeTextLine(
          page,
          ctx,
          ln,
          margin + 14,
          notesTopY - 44 - lIdx * 16,
          10.5,
          { r: 0.15, g: 0.2, b: 0.28 },
          false,
          'left'
        );
      });
    } else {
      const page = pdfDoc.addPage([slideW, slideH]);
      await renderSlideOntoPdfFrame(page, ctx, slide, snapshot, oneBasedNumber, {
        originX: 0,
        originYTop: slideH,
        scale: 1,
        slideHeightPt: slideH,
      });
      if (frameSlides) {
        page.drawRectangle({
          x: 0.5,
          y: 0.5,
          width: slideW - 1,
          height: slideH - 1,
          borderColor: rgb(0.6, 0.65, 0.72),
          borderWidth: 1,
        });
      }
    }
  }

  return await pdfDoc.save();
}
