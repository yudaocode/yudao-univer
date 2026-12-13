import { Tools } from '@univerjs/core';
import { PDFDocument, type PDFFont, type PDFPage, rgb, StandardFonts } from 'pdf-lib';
import {
  formatInlineLatexPlainText,
  latexToPlainText,
} from '../engine/board-latex-renderer';
import { computeBoardConnectorPath } from '../engine/connector-router';
import { isMindmapNodeCollapsedHidden } from '../engine/mindmap-layout';
import {
  extractConnectorLabelText,
  extractElementPlainText,
  isContainerLikeElement,
  isSpatialParentLink,
  resolveElementWorldPosition,
  syncBoardSnapshotHierarchy,
} from '../presets/board-element-factories';
import {
  type IBoardChartElement,
  type IBoardConnectorElement,
  type IBoardContainerElement,
  type IBoardElement,
  type IBoardFrameElement,
  type IBoardSwimlaneElement,
  type IBoardTableElement,
  type IBoardUnitData,
  isElementConcealedByFrame,
  resolveStickyPalette,
} from '../types/board-data';
import { computeBoardBounds, type IBoardBounds } from './board-svg-exporter';

export interface IExportBoardPdfOptions {
  /** `'full'` renders a single full-board bounds page; `'frames'` renders one PDF page per `Frame` in `frameOrder` */
  mode?: 'full' | 'frames';
  /** Alias for `mode: 'frames'` */
  perFrame?: boolean;
  /** Optional explicit single frame ID to export */
  frameId?: string;
  /** Optional explicit subset of element IDs to export */
  elementIds?: string[];
  /** Optional orientation preference */
  orientation?: 'landscape' | 'portrait';
  padding?: number;
}

const PDF_CHART_PALETTE = [
  '#2563EB',
  '#7C3AED',
  '#10B981',
  '#F59E0B',
  '#EC4899',
  '#0891B2',
  '#EA580C',
];

function parseHexRgb(color: string | undefined, fallback = { r: 0.97, g: 0.98, b: 0.99 }) {
  if (!color || color === 'transparent' || color === 'none') {
    return rgb(fallback.r, fallback.g, fallback.b);
  }
  const hex = color.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(hex)) {
    const r = parseInt(hex.slice(0, 2), 16) / 255;
    const g = parseInt(hex.slice(2, 4), 16) / 255;
    const b = parseInt(hex.slice(4, 6), 16) / 255;
    return rgb(r, g, b);
  }
  if (/^[0-9a-fA-F]{3}$/.test(hex)) {
    const r = parseInt(hex[0] + hex[0], 16) / 255;
    const g = parseInt(hex[1] + hex[1], 16) / 255;
    const b = parseInt(hex[2] + hex[2], 16) / 255;
    return rgb(r, g, b);
  }
  return rgb(fallback.r, fallback.g, fallback.b);
}

/**
 * Ensures text passed to `pdf-lib` StandardFonts (WinAnsi) never throws encoding errors
 * when CJK or extended Unicode characters are present without external font files.
 */
const MATH_UNICODE_TO_ASCII: Record<string, string> = {
  '\u03B1': 'alpha',
  '\u03B2': 'beta',
  '\u03B3': 'gamma',
  '\u03B4': 'delta',
  '\u03B5': 'epsilon',
  '\u03F5': 'epsilon',
  '\u03B8': 'theta',
  '\u03BB': 'lambda',
  '\u03BC': 'mu',
  '\u03C0': 'pi',
  '\u03C3': 'sigma',
  '\u03C4': 'tau',
  '\u03C6': 'phi',
  '\u03D5': 'phi',
  '\u03C9': 'omega',
  '\u0394': 'Delta',
  '\u03A3': 'Sigma',
  '\u03A9': 'Omega',
  '\u2211': 'sum',
  '\u220F': 'prod',
  '\u222B': 'int',
  '\u00B1': '+/-',
  '\u00D7': 'x',
  '\u00F7': '/',
  '\u2264': '<=',
  '\u2265': '>=',
  '\u2260': '!=',
  '\u2248': '~=',
  '\u221E': 'inf',
  '\u2192': '->',
  '\u21D2': '=>',
  '\u2190': '<-',
};

function toWinAnsiSafe(raw: string): string {
  if (!raw) return '';
  let out = '';
  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i];
    if (ch in MATH_UNICODE_TO_ASCII) {
      out += MATH_UNICODE_TO_ASCII[ch];
      continue;
    }
    const code = raw.charCodeAt(i);
    if (code >= 0x20 && code <= 0x7e) {
      out += ch;
    } else if (code === 0x0a || code === 0x0d || code === 0x09) {
      out += ' ';
    } else if (code >= 0xa0 && code <= 0xff) {
      out += ch;
    } else if (code === 0x00b7 || code === 0x2022) {
      out += '-';
    } else {
      out += '?';
    }
  }
  const collapsed = out.replace(/\?{2,}/g, (m) => `[CJKx${m.length}]`);
  return collapsed.trim();
}

function drawSafeText(
  page: PDFPage,
  text: string,
  x: number,
  y: number,
  size: number,
  font: PDFFont,
  colorHex: string,
  maxWidth?: number
): void {
  const safe = toWinAnsiSafe(text);
  if (!safe) return;
  let rendered = safe;
  if (maxWidth && maxWidth > 16 && font.widthOfTextAtSize(rendered, size) > maxWidth) {
    let base = safe;
    while (base.length > 1 && font.widthOfTextAtSize(`${base}..`, size) > maxWidth) {
      base = base.slice(0, -1);
    }
    rendered = `${base}..`;
  }
  page.drawText(rendered, {
    x,
    y,
    size,
    font,
    color: parseHexRgb(colorHex, { r: 0.1, g: 0.14, b: 0.2 }),
  });
}

function getContainerAncestorDepth(
  el: IBoardElement,
  elements: Record<string, IBoardElement>
): number {
  let depth = 0;
  let curr: IBoardElement | undefined = el;
  const seen = new Set<string>();
  while (curr?.parentId && isSpatialParentLink(curr, elements) && !seen.has(curr.id)) {
    seen.add(curr.id);
    depth += 1;
    curr = elements[curr.parentId];
  }
  return depth;
}

function isHiddenByCollapsedContainer(
  el: IBoardElement,
  elements: Record<string, IBoardElement>
): boolean {
  let curr: IBoardElement | undefined = el;
  const seen = new Set<string>();
  while (curr?.parentId && isSpatialParentLink(curr, elements) && !seen.has(curr.id)) {
    seen.add(curr.id);
    const parent: IBoardElement | undefined = elements[curr.parentId];
    if (!parent) break;
    if (parent.type === 'container') {
      if (parent.containerData?.collapsed) {
        return true;
      }
      if (curr.laneId && parent.containerData?.swimlane?.lanes) {
        const lane = parent.containerData.swimlane.lanes.find((l) => l.id === curr!.laneId);
        if (lane?.collapsed) {
          return true;
        }
      }
    }
    curr = parent;
  }
  return false;
}

function renderContainerToPdf(
  page: PDFPage,
  el: IBoardContainerElement,
  wx: number,
  wy: number,
  toPdfX: (bx: number) => number,
  toPdfY: (by: number, h?: number) => number,
  fontRegular: PDFFont,
  fontBold: PDFFont
): void {
  const cd = el.containerData;
  const fillHex = cd?.shapeData?.fill?.color ?? el.backgroundColor ?? '#FFFFFF';
  const strokeHex = cd?.shapeData?.stroke?.color ?? el.borderColor ?? '#CBD5E1';
  const strokeW = cd?.shapeData?.stroke?.width ?? 1.2;
  const headerFillHex =
    cd?.headerFillColor ?? cd?.style?.headerFillColor ?? '#F8FAFC';
  const title = cd?.title ?? el.title ?? '';

  page.drawRectangle({
    x: toPdfX(wx),
    y: toPdfY(wy, el.height),
    width: el.width,
    height: el.height,
    color: parseHexRgb(fillHex, { r: 1, g: 1, b: 1 }),
    borderColor: parseHexRgb(strokeHex, { r: 0.8, g: 0.84, b: 0.88 }),
    borderWidth: strokeW,
  });

  const sw = cd?.swimlane;
  if ((cd?.kind === 'swimlane' || (sw && sw.lanes.length > 0)) && sw) {
    const headerH = Math.min(el.height, sw.headerSize ?? cd?.headerSize ?? 40);
    page.drawRectangle({
      x: toPdfX(wx),
      y: toPdfY(wy, headerH),
      width: el.width,
      height: headerH,
      color: parseHexRgb(headerFillHex, { r: 0.97, g: 0.98, b: 0.99 }),
      borderColor: parseHexRgb(strokeHex, { r: 0.8, g: 0.84, b: 0.88 }),
      borderWidth: 1,
    });
    if (title) {
      drawSafeText(
        page,
        title,
        toPdfX(wx) + 14,
        toPdfY(wy, headerH * 0.64),
        11.5,
        fontBold,
        '#0F172A',
        el.width - 28
      );
    }

    if (cd?.collapsed || el.height <= headerH + 4) {
      return;
    }

    const collapsedSize = sw.collapsedLaneSize ?? 36;
    const sortedLanes = [...sw.lanes].sort((a, b) => a.order - b.order);
    const totalSpan = Math.max(
      1,
      sortedLanes.reduce((s, l) => s + (l.collapsed ? collapsedSize : l.size), 0)
    );
    const borderRgb = parseHexRgb(strokeHex, { r: 0.8, g: 0.84, b: 0.88 });

    if (sw.orientation === 'vertical') {
      const ly = wy + headerH;
      const lh = Math.max(20, el.height - headerH);
      const laneBandH = Math.min(28, lh);
      let cursorX = wx;
      sortedLanes.forEach((lane, idx) => {
        const colW = ((lane.collapsed ? collapsedSize : lane.size) / totalSpan) * el.width;
        if (lane.color && lane.color !== 'transparent') {
          page.drawRectangle({
            x: toPdfX(cursorX),
            y: toPdfY(ly, lh),
            width: colW,
            height: lh,
            color: parseHexRgb(lane.color, { r: 1, g: 1, b: 1 }),
            opacity: 0.55,
          });
        }
        page.drawRectangle({
          x: toPdfX(cursorX),
          y: toPdfY(ly, laneBandH),
          width: colW,
          height: laneBandH,
          color: parseHexRgb('#F1F5F9', { r: 0.95, g: 0.96, b: 0.98 }),
          borderColor: borderRgb,
          borderWidth: 0.9,
        });
        if (idx > 0) {
          page.drawLine({
            start: { x: toPdfX(cursorX), y: toPdfY(ly) },
            end: { x: toPdfX(cursorX), y: toPdfY(ly + lh) },
            thickness: 1,
            color: borderRgb,
          });
        }
        drawSafeText(
          page,
          lane.title,
          toPdfX(cursorX) + 8,
          toPdfY(ly, laneBandH * 0.68),
          10,
          fontBold,
          '#334155',
          Math.max(18, colW - 16)
        );
        cursorX += colW;
      });
    } else {
      const bodyH = Math.max(24, el.height - headerH);
      const laneHeaderW = Math.min(112, Math.max(48, el.width * 0.24));
      let cursorY = wy + headerH;
      sortedLanes.forEach((lane, idx) => {
        const rowH = ((lane.collapsed ? collapsedSize : lane.size) / totalSpan) * bodyH;
        if (lane.color && lane.color !== 'transparent') {
          page.drawRectangle({
            x: toPdfX(wx),
            y: toPdfY(cursorY, rowH),
            width: el.width,
            height: rowH,
            color: parseHexRgb(lane.color, { r: 1, g: 1, b: 1 }),
            opacity: 0.55,
          });
        }
        page.drawRectangle({
          x: toPdfX(wx),
          y: toPdfY(cursorY, rowH),
          width: laneHeaderW,
          height: rowH,
          color: parseHexRgb('#F1F5F9', { r: 0.95, g: 0.96, b: 0.98 }),
          borderColor: borderRgb,
          borderWidth: 0.9,
        });
        if (idx > 0) {
          page.drawLine({
            start: { x: toPdfX(wx), y: toPdfY(cursorY) },
            end: { x: toPdfX(wx + el.width), y: toPdfY(cursorY) },
            thickness: 1,
            color: borderRgb,
          });
        }
        drawSafeText(
          page,
          lane.title,
          toPdfX(wx) + 8,
          toPdfY(cursorY, rowH / 2 + 3.5),
          10,
          fontBold,
          '#334155',
          Math.max(18, laneHeaderW - 16)
        );
        cursorY += rowH;
      });
    }
    void fontRegular;
    return;
  }

  if (cd?.titleVisible !== false && title) {
    const headerH = Math.min(el.height, cd?.headerSize ?? 34);
    page.drawRectangle({
      x: toPdfX(wx),
      y: toPdfY(wy, headerH),
      width: el.width,
      height: headerH,
      color: parseHexRgb(headerFillHex, { r: 0.97, g: 0.98, b: 0.99 }),
      borderColor: parseHexRgb(strokeHex, { r: 0.8, g: 0.84, b: 0.88 }),
      borderWidth: 0.8,
    });
    drawSafeText(
      page,
      title,
      toPdfX(wx) + 14,
      toPdfY(wy, headerH * 0.64),
      11.5,
      fontBold,
      '#0F172A',
      el.width - 28
    );
  }
}

function renderLegacySwimlaneToPdf(
  page: PDFPage,
  el: IBoardSwimlaneElement,
  wx: number,
  wy: number,
  toPdfX: (bx: number) => number,
  toPdfY: (by: number, h?: number) => number,
  fontBold: PDFFont
): void {
  const headerH = Math.min(el.height, el.headerSize ?? 38);
  const borderHex = el.borderColor ?? '#94A3B8';
  const borderRgb = parseHexRgb(borderHex);

  page.drawRectangle({
    x: toPdfX(wx),
    y: toPdfY(wy, el.height),
    width: el.width,
    height: el.height,
    color: parseHexRgb(el.backgroundColor ?? '#FFFFFF', { r: 1, g: 1, b: 1 }),
    borderColor: borderRgb,
    borderWidth: 1.4,
  });
  page.drawRectangle({
    x: toPdfX(wx),
    y: toPdfY(wy, headerH),
    width: el.width,
    height: headerH,
    color: parseHexRgb('#F1F5F9'),
    borderColor: borderRgb,
    borderWidth: 1,
  });
  drawSafeText(
    page,
    el.title,
    toPdfX(wx) + 12,
    toPdfY(wy, headerH * 0.64),
    11.5,
    fontBold,
    '#0F172A',
    el.width - 24
  );

  const lanes = el.lanes.length > 0 ? el.lanes : [{ id: 'l1', title: 'Lane 1', size: 160 }];
  if (el.orientation === 'vertical') {
    const colW = el.width / lanes.length;
    const ly = wy + headerH;
    const lh = Math.max(20, el.height - headerH);
    const bandH = Math.min(26, lh);
    lanes.forEach((lane, idx) => {
      const lx = wx + idx * colW;
      page.drawRectangle({
        x: toPdfX(lx),
        y: toPdfY(ly, bandH),
        width: colW,
        height: bandH,
        color: parseHexRgb(lane.color ?? '#F8FAFC'),
        borderColor: borderRgb,
        borderWidth: 0.9,
      });
      if (idx > 0) {
        page.drawLine({
          start: { x: toPdfX(lx), y: toPdfY(ly) },
          end: { x: toPdfX(lx), y: toPdfY(ly + lh) },
          thickness: 1,
          color: borderRgb,
        });
      }
      drawSafeText(
        page,
        lane.title,
        toPdfX(lx) + 8,
        toPdfY(ly, bandH * 0.68),
        10,
        fontBold,
        '#334155',
        Math.max(18, colW - 16)
      );
    });
  } else {
    const bodyH = Math.max(24, el.height - headerH);
    const rowH = bodyH / lanes.length;
    const hdrW = Math.min(112, Math.max(48, el.width * 0.24));
    lanes.forEach((lane, idx) => {
      const ly = wy + headerH + idx * rowH;
      page.drawRectangle({
        x: toPdfX(wx),
        y: toPdfY(ly, rowH),
        width: hdrW,
        height: rowH,
        color: parseHexRgb(lane.color ?? '#F8FAFC'),
        borderColor: borderRgb,
        borderWidth: 0.9,
      });
      if (idx > 0) {
        page.drawLine({
          start: { x: toPdfX(wx), y: toPdfY(ly) },
          end: { x: toPdfX(wx + el.width), y: toPdfY(ly) },
          thickness: 1,
          color: borderRgb,
        });
      }
      drawSafeText(
        page,
        lane.title,
        toPdfX(wx) + 8,
        toPdfY(ly, rowH / 2 + 3.5),
        10,
        fontBold,
        '#334155',
        Math.max(18, hdrW - 16)
      );
    });
  }
}

function renderTableToPdf(
  page: PDFPage,
  el: IBoardTableElement,
  wx: number,
  wy: number,
  toPdfX: (bx: number) => number,
  toPdfY: (by: number, h?: number) => number,
  fontRegular: PDFFont,
  fontBold: PDFFont
): void {
  const matrix: string[][] =
    el.tableData?.cells && el.tableData.cells.length > 0
      ? el.tableData.cells.map((row) => row.map((c) => c?.text ?? ''))
      : [el.headers ?? [], ...(el.rows ?? [])];
  const headerRow = matrix[0] ?? [];
  const dataRows = matrix.slice(1);
  const colCount = Math.max(
    1,
    headerRow.length,
    ...dataRows.map((r) => r.length)
  );
  const totalRows = Math.max(1, 1 + dataRows.length);
  const titleH = el.title ? Math.min(26, el.height * 0.25) : 0;
  const gridH = Math.max(24, el.height - titleH);
  const rowH = gridH / totalRows;
  const colW = el.width / colCount;
  const borderHex = el.tableData?.borderStyle?.color ?? el.borderColor ?? '#CBD5E1';
  const borderRgb = parseHexRgb(borderHex);

  page.drawRectangle({
    x: toPdfX(wx),
    y: toPdfY(wy, el.height),
    width: el.width,
    height: el.height,
    color: rgb(1, 1, 1),
    borderColor: borderRgb,
    borderWidth: 1.2,
  });

  if (el.title && titleH > 0) {
    drawSafeText(
      page,
      el.title,
      toPdfX(wx) + 10,
      toPdfY(wy, titleH * 0.72),
      10.5,
      fontBold,
      '#0F172A',
      el.width - 20
    );
  }

  const gridTop = wy + titleH;
  page.drawRectangle({
    x: toPdfX(wx),
    y: toPdfY(gridTop, rowH),
    width: el.width,
    height: rowH,
    color: parseHexRgb(el.headerFill ?? '#EFF6FF'),
    borderColor: borderRgb,
    borderWidth: 0.9,
  });

  for (let cIdx = 0; cIdx < colCount; cIdx += 1) {
    const cx = wx + cIdx * colW;
    if (cIdx > 0) {
      page.drawLine({
        start: { x: toPdfX(cx), y: toPdfY(gridTop) },
        end: { x: toPdfX(cx), y: toPdfY(wy + el.height) },
        thickness: 0.8,
        color: borderRgb,
      });
    }
    const hdrText = headerRow[cIdx] ?? '';
    drawSafeText(
      page,
      hdrText,
      toPdfX(cx) + 6,
      toPdfY(gridTop, rowH / 2 + 3.5),
      9.5,
      fontBold,
      '#1E293B',
      Math.max(16, colW - 12)
    );
  }

  dataRows.forEach((row, rIdx) => {
    const ry = gridTop + (rIdx + 1) * rowH;
    page.drawLine({
      start: { x: toPdfX(wx), y: toPdfY(ry) },
      end: { x: toPdfX(wx + el.width), y: toPdfY(ry) },
      thickness: 0.8,
      color: borderRgb,
    });
    for (let cIdx = 0; cIdx < colCount; cIdx += 1) {
      const cellText = row[cIdx] ?? '';
      drawSafeText(
        page,
        cellText,
        toPdfX(wx + cIdx * colW) + 6,
        toPdfY(ry, rowH / 2 + 3.5),
        9,
        fontRegular,
        '#334155',
        Math.max(16, colW - 12)
      );
    }
  });
}

function renderChartToPdf(
  page: PDFPage,
  el: IBoardChartElement,
  wx: number,
  wy: number,
  toPdfX: (bx: number) => number,
  toPdfY: (by: number, h?: number) => number,
  fontRegular: PDFFont,
  fontBold: PDFFont
): void {
  const title = el.chartData?.title ?? el.title ?? 'Chart';
  const subtitle = el.chartData?.subtitle ?? el.subtitle;
  const chartType = String(el.chartData?.chartType ?? el.chartType ?? 'column');
  const categories =
    el.chartData?.categories?.length
      ? el.chartData.categories
      : el.categories.length > 0
        ? el.categories
        : ['C1', 'C2', 'C3', 'C4'];
  const seriesList =
    el.chartData?.series?.length
      ? el.chartData.series
      : el.series.length > 0
        ? el.series
        : [{ name: 'Series 1', values: [30, 45, 60, 50] }];

  page.drawRectangle({
    x: toPdfX(wx),
    y: toPdfY(wy, el.height),
    width: el.width,
    height: el.height,
    color: rgb(1, 1, 1),
    borderColor: parseHexRgb('#CBD5E1'),
    borderWidth: 1.2,
  });

  drawSafeText(
    page,
    title,
    toPdfX(wx) + 12,
    toPdfY(wy, 18),
    10.5,
    fontBold,
    '#0F172A',
    el.width - 24
  );
  if (subtitle) {
    drawSafeText(
      page,
      subtitle,
      toPdfX(wx) + 12,
      toPdfY(wy, 30),
      8.5,
      fontRegular,
      '#64748B',
      el.width - 24
    );
  }

  const headerOffset = subtitle ? 38 : 28;
  const plotX = wx + 18;
  const plotY = wy + headerOffset;
  const plotW = Math.max(48, el.width - 36);
  const plotH = Math.max(36, el.height - headerOffset - 24);
  const allValues = seriesList.flatMap((s) => s.values.map((v) => Math.abs(v)));
  const maxVal = Math.max(1, ...allValues);
  const axisRgb = parseHexRgb('#CBD5E1');

  const lowerType = chartType.toLowerCase();
  if (lowerType.includes('pie') || lowerType.includes('donut') || lowerType.includes('doughnut')) {
    const vals = seriesList[0]?.values?.length ? seriesList[0].values : [40, 35, 25];
    const total = Math.max(1, vals.reduce((acc, v) => acc + Math.max(0, v), 0));
    const cx = plotX + plotW * 0.36;
    const cy = plotY + plotH / 2;
    const radius = Math.max(12, Math.min(plotW * 0.32, plotH * 0.44));
    let angle = -Math.PI / 2;

    vals.forEach((rawV, idx) => {
      const val = Math.max(0, rawV);
      const span = (val / total) * Math.PI * 2;
      const sliceColor = parseHexRgb(PDF_CHART_PALETTE[idx % PDF_CHART_PALETTE.length]);
      const steps = Math.max(3, Math.ceil((span / (Math.PI * 2)) * 20));
      for (let st = 0; st < steps; st += 1) {
        const aMid = angle + ((st + 0.5) / steps) * span;
        page.drawLine({
          start: { x: toPdfX(cx), y: toPdfY(cy) },
          end: {
            x: toPdfX(cx + Math.cos(aMid) * radius),
            y: toPdfY(cy + Math.sin(aMid) * radius),
          },
          thickness: Math.max(2, (2 * Math.PI * radius) / 22),
          color: sliceColor,
        });
      }
      const legendY = plotY + 12 + idx * 14;
      if (legendY < wy + el.height - 8) {
        const lx = plotX + plotW * 0.68;
        page.drawRectangle({
          x: toPdfX(lx),
          y: toPdfY(legendY, 8),
          width: 8,
          height: 8,
          color: sliceColor,
        });
        drawSafeText(
          page,
          `${categories[idx] ?? `S${idx + 1}`}: ${rawV}`,
          toPdfX(lx + 12),
          toPdfY(legendY, 7),
          8,
          fontRegular,
          '#334155',
          Math.max(20, plotW * 0.32 - 14)
        );
      }
      angle += span;
    });
    if (lowerType.includes('donut') || lowerType.includes('doughnut')) {
      page.drawCircle({
        x: toPdfX(cx),
        y: toPdfY(cy),
        size: radius * 0.5,
        color: rgb(1, 1, 1),
      });
    }
    return;
  }

  // Baseline axes
  page.drawLine({
    start: { x: toPdfX(plotX), y: toPdfY(plotY + plotH) },
    end: { x: toPdfX(plotX + plotW), y: toPdfY(plotY + plotH) },
    thickness: 1,
    color: axisRgb,
  });
  page.drawLine({
    start: { x: toPdfX(plotX), y: toPdfY(plotY) },
    end: { x: toPdfX(plotX), y: toPdfY(plotY + plotH) },
    thickness: 1,
    color: axisRgb,
  });

  if (lowerType.includes('line') || lowerType.includes('area')) {
    const catCount = Math.max(1, categories.length);
    seriesList.forEach((s, sIdx) => {
      const sColor = parseHexRgb(
        s.color ?? PDF_CHART_PALETTE[sIdx % PDF_CHART_PALETTE.length]
      );
      const pts = categories.map((_, cIdx) => ({
        x: plotX + (catCount === 1 ? plotW / 2 : (cIdx * plotW) / (catCount - 1)),
        y: plotY + plotH - (Math.max(0, s.values[cIdx] ?? 0) / maxVal) * plotH,
      }));
      for (let i = 0; i < pts.length - 1; i += 1) {
        page.drawLine({
          start: { x: toPdfX(pts[i].x), y: toPdfY(pts[i].y) },
          end: { x: toPdfX(pts[i + 1].x), y: toPdfY(pts[i + 1].y) },
          thickness: 2,
          color: sColor,
        });
      }
      for (const p of pts) {
        page.drawCircle({
          x: toPdfX(p.x),
          y: toPdfY(p.y),
          size: 2.6,
          color: rgb(1, 1, 1),
          borderColor: sColor,
          borderWidth: 1.5,
        });
      }
    });
  } else {
    const catCount = Math.max(1, categories.length);
    const sCount = Math.max(1, seriesList.length);
    const groupW = plotW / catCount;
    const barAreaW = groupW * 0.74;
    const barW = Math.max(3, barAreaW / sCount - 2);
    categories.forEach((cat, cIdx) => {
      const gx = plotX + cIdx * groupW + groupW * 0.13;
      seriesList.forEach((s, sIdx) => {
        const val = Math.max(0, s.values[cIdx] ?? 0);
        const bh = Math.max(2, (val / maxVal) * plotH);
        const bx = gx + sIdx * (barW + 2);
        const by = plotY + plotH - bh;
        page.drawRectangle({
          x: toPdfX(bx),
          y: toPdfY(by, bh),
          width: barW,
          height: bh,
          color: parseHexRgb(s.color ?? PDF_CHART_PALETTE[sIdx % PDF_CHART_PALETTE.length]),
        });
      });
      drawSafeText(
        page,
        cat,
        toPdfX(plotX + cIdx * groupW + 4),
        toPdfY(plotY + plotH + 12),
        7.5,
        fontRegular,
        '#64748B',
        Math.max(16, groupW - 4)
      );
    });
  }
}

function renderElementsToPdfPage(
  page: PDFPage,
  bounds: IBoardBounds,
  elements: IBoardElement[],
  snapshot: IBoardUnitData,
  fontRegular: PDFFont,
  fontBold: PDFFont
): void {
  const pageH = bounds.height;
  const toPdfX = (bx: number) => bx - bounds.x;
  const toPdfY = (by: number, h = 0) => pageH - (by - bounds.y) - h;

  // Background
  page.drawRectangle({
    x: 0,
    y: 0,
    width: bounds.width,
    height: bounds.height,
    color: parseHexRgb(snapshot.backgroundColor || '#F8FAFC'),
  });

  const visibleElements = elements.filter(
    (e) => !isHiddenByCollapsedContainer(e, snapshot.elements)
  );

  const frames = visibleElements.filter((e): e is IBoardFrameElement => e.type === 'frame');
  const containersAndSwimlanes = visibleElements
    .filter(
      (e): e is IBoardContainerElement | IBoardSwimlaneElement =>
        e.type === 'container' || e.type === 'swimlane'
    )
    .sort(
      (a, b) =>
        getContainerAncestorDepth(a, snapshot.elements) -
        getContainerAncestorDepth(b, snapshot.elements)
    );
  const mindmaps = visibleElements.filter(
    (e) => e.type === 'mindmap' && !isMindmapNodeCollapsedHidden(e, snapshot.elements)
  );
  const connectors = visibleElements.filter(
    (e): e is IBoardConnectorElement => e.type === 'connector'
  );
  const others = visibleElements.filter(
    (e) =>
      e.type !== 'frame' &&
      e.type !== 'container' &&
      e.type !== 'swimlane' &&
      e.type !== 'mindmap' &&
      e.type !== 'connector'
  );

  for (const frame of frames) {
    const fw = resolveElementWorldPosition(frame, snapshot.elements);
    page.drawRectangle({
      x: toPdfX(fw.x),
      y: toPdfY(fw.y, frame.height),
      width: frame.width,
      height: frame.height,
      color: parseHexRgb(frame.backgroundColor || '#FFFFFF', { r: 1, g: 1, b: 1 }),
      borderColor: parseHexRgb(frame.borderColor || '#CBD5E1', { r: 0.8, g: 0.84, b: 0.88 }),
      borderWidth: 1.5,
    });
    drawSafeText(
      page,
      frame.title,
      toPdfX(fw.x) + 12,
      toPdfY(fw.y, 20),
      12,
      fontBold,
      '#0F172A',
      frame.width - 24
    );
    if (frame.concealed) {
      const maskW = Math.max(40, frame.width - 20);
      const maskH = Math.max(32, frame.height - 46);
      page.drawRectangle({
        x: toPdfX(fw.x + 10),
        y: toPdfY(fw.y + 36, maskH),
        width: maskW,
        height: maskH,
        color: parseHexRgb('#F1F5F9'),
        borderColor: parseHexRgb('#94A3B8'),
        borderWidth: 1,
      });
      drawSafeText(
        page,
        '[Concealed Frame]',
        toPdfX(fw.x + frame.width / 2 - 48),
        toPdfY(fw.y + frame.height / 2),
        11,
        fontBold,
        '#475569'
      );
    }
  }

  // Containers & Multi-Lane Swimlanes (drawn before nested children)
  for (const cEl of containersAndSwimlanes) {
    const cw = resolveElementWorldPosition(cEl, snapshot.elements);
    if (cEl.type === 'container') {
      renderContainerToPdf(page, cEl, cw.x, cw.y, toPdfX, toPdfY, fontRegular, fontBold);
    } else {
      renderLegacySwimlaneToPdf(page, cEl, cw.x, cw.y, toPdfX, toPdfY, fontBold);
    }
  }

  // Mindmap branches
  for (const mm of mindmaps) {
    if (mm.type !== 'mindmap' || !mm.parentId) continue;
    const parent = snapshot.elements[mm.parentId];
    if (!parent || parent.type !== 'mindmap' || parent.collapsed) continue;
    const isLeft = mm.x + mm.width / 2 < parent.x + parent.width / 2;
    const sx = toPdfX(isLeft ? parent.x : parent.x + parent.width);
    const sy = toPdfY(parent.y + parent.height / 2);
    const ex = toPdfX(isLeft ? mm.x + mm.width : mm.x);
    const ey = toPdfY(mm.y + mm.height / 2);
    const mx = (sx + ex) / 2;
    const color = parseHexRgb(mm.branchColor || parent.branchColor || '#2563EB');
    page.drawLine({ start: { x: sx, y: sy }, end: { x: mx, y: sy }, thickness: 2, color });
    page.drawLine({ start: { x: mx, y: sy }, end: { x: mx, y: ey }, thickness: 2, color });
    page.drawLine({ start: { x: mx, y: ey }, end: { x: ex, y: ey }, thickness: 2, color });
  }

  for (const el of others) {
    const wPos = resolveElementWorldPosition(el, snapshot.elements);
    const wx = wPos.x;
    const wy = wPos.y;

    if (el.type === 'sticky') {
      const pal = resolveStickyPalette(el.color);
      page.drawRectangle({
        x: toPdfX(wx),
        y: toPdfY(wy, el.height),
        width: el.width,
        height: el.height,
        color: parseHexRgb(pal.fill),
        borderColor: parseHexRgb(pal.border),
        borderWidth: 1.2,
      });
      drawSafeText(
        page,
        formatInlineLatexPlainText(extractElementPlainText(el)),
        toPdfX(wx) + 10,
        toPdfY(wy, el.height / 2),
        11,
        fontRegular,
        pal.text,
        el.width - 20
      );
      if (el.votes.length > 0) {
        drawSafeText(
          page,
          `+${el.votes.length}`,
          toPdfX(wx + el.width - 34),
          toPdfY(wy + el.height - 16),
          9,
          fontBold,
          pal.text
        );
      }
    } else if (el.type === 'shape') {
      const shapeFill = el.shapeData?.fill?.color ?? el.fill;
      const shapeStroke = el.shapeData?.stroke?.color ?? el.stroke;
      const shapeStrokeW = el.shapeData?.stroke?.width ?? el.strokeWidth ?? 1.5;
      const shapeTextColor = el.shapeData?.shapeText?.color ?? el.textColor ?? '#1E293B';
      const shapeFontSize = el.shapeData?.shapeText?.fontSize ?? el.fontSize ?? 11;
      const shapeText = extractElementPlainText(el);

      if (el.shapeType === 'ellipse') {
        page.drawEllipse({
          x: toPdfX(wx + el.width / 2),
          y: toPdfY(wy + el.height / 2),
          xScale: el.width / 2,
          yScale: el.height / 2,
          color: parseHexRgb(shapeFill, { r: 1, g: 1, b: 1 }),
          borderColor: parseHexRgb(shapeStroke, { r: 0.15, g: 0.39, b: 0.92 }),
          borderWidth: shapeStrokeW || 1.5,
        });
      } else {
        page.drawRectangle({
          x: toPdfX(wx),
          y: toPdfY(wy, el.height),
          width: el.width,
          height: el.height,
          color: parseHexRgb(shapeFill, { r: 1, g: 1, b: 1 }),
          ...(shapeStrokeW > 0 && shapeStroke !== 'transparent'
            ? {
                borderColor: parseHexRgb(shapeStroke, { r: 0.15, g: 0.39, b: 0.92 }),
                borderWidth: shapeStrokeW,
              }
            : {}),
        });
      }
      drawSafeText(
        page,
        formatInlineLatexPlainText(shapeText),
        toPdfX(wx) + 10,
        toPdfY(wy, el.height / 2 + 4),
        shapeFontSize,
        fontBold,
        shapeTextColor,
        el.width - 20
      );
    } else if (el.type === 'entityCard') {
      const headerH = 30;
      page.drawRectangle({
        x: toPdfX(wx),
        y: toPdfY(wy, el.height),
        width: el.width,
        height: el.height,
        color: rgb(1, 1, 1),
        borderColor: parseHexRgb('#CBD5E1'),
        borderWidth: 1.2,
      });
      page.drawRectangle({
        x: toPdfX(wx),
        y: toPdfY(wy, headerH),
        width: el.width,
        height: headerH,
        color: parseHexRgb(el.headerColor || '#1D4ED8'),
      });
      drawSafeText(
        page,
        el.title,
        toPdfX(wx) + 10,
        toPdfY(wy, 20),
        11,
        fontBold,
        '#FFFFFF',
        el.width - 20
      );
      el.fields.forEach((f, idx) => {
        const fy = wy + headerH + 18 + idx * 20;
        if (fy < wy + el.height - 6) {
          const prefix = f.pk ? 'PK ' : f.fk ? 'FK ' : '';
          drawSafeText(
            page,
            `${prefix}${f.name}: ${f.type}`,
            toPdfX(wx) + 10,
            toPdfY(fy),
            9.5,
            fontRegular,
            '#1E293B',
            el.width - 20
          );
        }
      });
    } else if (el.type === 'table') {
      renderTableToPdf(page, el, wx, wy, toPdfX, toPdfY, fontRegular, fontBold);
    } else if (el.type === 'chart') {
      renderChartToPdf(page, el, wx, wy, toPdfX, toPdfY, fontRegular, fontBold);
    } else if (el.type === 'text') {
      drawSafeText(
        page,
        formatInlineLatexPlainText(extractElementPlainText(el)),
        toPdfX(wx),
        toPdfY(wy, el.fontSize),
        el.fontSize,
        el.fontWeight === 'bold' ? fontBold : fontRegular,
        el.color,
        el.width
      );
    } else if (el.type === 'latex') {
      page.drawRectangle({
        x: toPdfX(wx),
        y: toPdfY(wy, el.height),
        width: el.width,
        height: el.height,
        color: parseHexRgb(el.backgroundColor || '#FFFFFF', { r: 1, g: 1, b: 1 }),
        borderColor: parseHexRgb(el.borderColor || '#CBD5E1', { r: 0.8, g: 0.84, b: 0.88 }),
        borderWidth: 1.2,
      });
      const mathExpr = latexToPlainText(el.latex) || el.latex;
      drawSafeText(
        page,
        mathExpr,
        toPdfX(wx) + 12,
        toPdfY(wy, el.height / 2 + 4),
        Math.min(16, el.fontSize ?? 14),
        fontBold,
        el.color || '#0F172A',
        el.width - 24
      );
    } else if (el.type === 'image') {
      page.drawRectangle({
        x: toPdfX(wx),
        y: toPdfY(wy, el.height),
        width: el.width,
        height: el.height,
        color: parseHexRgb('#F8FAFC'),
        borderColor: parseHexRgb('#CBD5E1'),
        borderWidth: 1,
      });
      if (el.caption || el.resourceUri) {
        drawSafeText(
          page,
          el.caption || el.resourceUri || 'Image',
          toPdfX(wx) + 8,
          toPdfY(wy, el.height / 2 + 4),
          9.5,
          fontRegular,
          '#334155',
          el.width - 16
        );
      }
    } else if (el.type === 'ink' && el.points.length >= 2) {
      const color = parseHexRgb(el.stroke);
      for (let i = 0; i < el.points.length - 1; i += 1) {
        page.drawLine({
          start: { x: toPdfX(el.points[i].x), y: toPdfY(el.points[i].y) },
          end: { x: toPdfX(el.points[i + 1].x), y: toPdfY(el.points[i + 1].y) },
          thickness: el.strokeWidth || 2,
          color,
          opacity: el.opacity ?? 1,
        });
      }
    }
  }

  // Mindmap nodes
  for (const mm of mindmaps) {
    if (mm.type !== 'mindmap') continue;
    const isRoot = !mm.parentId;
    page.drawRectangle({
      x: toPdfX(mm.x),
      y: toPdfY(mm.y, mm.height),
      width: mm.width,
      height: mm.height,
      color: parseHexRgb(mm.fill || (isRoot ? '#2563EB' : '#FFFFFF')),
      borderColor: parseHexRgb(mm.branchColor || '#2563EB'),
      borderWidth: isRoot ? 2 : 1.4,
    });
    drawSafeText(
      page,
      mm.text,
      toPdfX(mm.x) + 10,
      toPdfY(mm.y, mm.height / 2 + 4),
      isRoot ? 11.5 : 10,
      isRoot ? fontBold : fontRegular,
      mm.textColor || (isRoot ? '#FFFFFF' : '#0F172A'),
      mm.width - 20
    );
  }

  // Connectors + vector arrowheads
  for (const conn of connectors) {
    const routed = computeBoardConnectorPath(conn, snapshot.elements);
    const color = parseHexRgb(conn.stroke || '#475569');
    const pts = routed.points;
    for (let i = 0; i < pts.length - 1; i += 1) {
      page.drawLine({
        start: { x: toPdfX(pts[i].x), y: toPdfY(pts[i].y) },
        end: { x: toPdfX(pts[i + 1].x), y: toPdfY(pts[i + 1].y) },
        thickness: conn.strokeWidth || 1.8,
        color,
        ...(conn.dashed ? { dashArray: [5, 4] } : {}),
      });
    }

    if (conn.endMarker && conn.endMarker !== 'none' && pts.length >= 2) {
      const tip = pts[pts.length - 1];
      const prev = pts[pts.length - 2];
      const angle = Math.atan2(toPdfY(tip.y) - toPdfY(prev.y), toPdfX(tip.x) - toPdfX(prev.x));
      const len = 8;
      const spread = 0.48;
      const tx = toPdfX(tip.x);
      const ty = toPdfY(tip.y);
      page.drawLine({
        start: { x: tx, y: ty },
        end: { x: tx - len * Math.cos(angle - spread), y: ty - len * Math.sin(angle - spread) },
        thickness: conn.strokeWidth || 1.8,
        color,
      });
      page.drawLine({
        start: { x: tx, y: ty },
        end: { x: tx - len * Math.cos(angle + spread), y: ty - len * Math.sin(angle + spread) },
        thickness: conn.strokeWidth || 1.8,
        color,
      });
    }

    const labelText =
      conn.connectorData?.labels && conn.connectorData.labels.length > 0
        ? extractConnectorLabelText(conn.connectorData.labels[0].content)
        : conn.label;
    if (labelText) {
      drawSafeText(
        page,
        labelText,
        toPdfX(routed.labelPosition.x) - 16,
        toPdfY(routed.labelPosition.y) + 3,
        9,
        fontBold,
        '#334155',
        120
      );
    }
  }
  void isContainerLikeElement;
}

/**
 * Exports a board snapshot to vector PDF bytes (`Uint8Array`) via `pdf-lib`.
 * Supports either a single full-board bounds page (`mode: 'full'`) OR one PDF page
 * per `Frame` in `frameOrder` (`mode: 'frames'` / `perFrame: true`).
 */
export async function exportBoardToPdfBytes(
  rawSnapshot: IBoardUnitData,
  options?: IExportBoardPdfOptions
): Promise<Uint8Array> {
  const snapshot = syncBoardSnapshotHierarchy(Tools.deepClone(rawSnapshot));
  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(toWinAnsiSafe(snapshot.name || 'Univer Board') || 'Univer Board');
  pdfDoc.setCreator('Univer Boards');

  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  const filterSet =
    options?.elementIds && options.elementIds.length > 0
      ? new Set<string>(options.elementIds)
      : null;

  const orderedElements = (
    snapshot.elementOrder.length ? snapshot.elementOrder : Object.keys(snapshot.elements)
  )
    .map((id) => snapshot.elements[id])
    .filter(
      (el): el is IBoardElement =>
        Boolean(
          el &&
            !el.hidden &&
            !isElementConcealedByFrame(el, snapshot) &&
            (!filterSet || filterSet.has(el.id))
        )
    );

  const useFramesMode =
    (options?.mode === 'frames' || options?.perFrame === true) && !options?.frameId;

  if (options?.frameId) {
    const frameBounds = computeBoardBounds(snapshot, options.frameId, options.padding ?? 0);
    const frame = snapshot.elements[options.frameId];
    const scoped = orderedElements.filter((el) => {
      if (!frame || frame.type !== 'frame') return true;
      if (el.id === frame.id || el.frameId === frame.id) return true;
      const wPos = resolveElementWorldPosition(el, snapshot.elements);
      const cx = wPos.x + el.width / 2;
      const cy = wPos.y + el.height / 2;
      return (
        cx >= frame.x &&
        cx <= frame.x + frame.width &&
        cy >= frame.y &&
        cy <= frame.y + frame.height
      );
    });
    const page = pdfDoc.addPage([frameBounds.width, frameBounds.height]);
    renderElementsToPdfPage(page, frameBounds, scoped, snapshot, fontRegular, fontBold);
    return await pdfDoc.save();
  }

  if (useFramesMode) {
    const frames = snapshot.frameOrder
      .map((fid) => snapshot.elements[fid])
      .filter((el): el is IBoardFrameElement => Boolean(el && el.type === 'frame' && !el.hidden));

    if (frames.length > 0) {
      for (const frame of frames) {
        const frameBounds: IBoardBounds = {
          x: frame.x,
          y: frame.y,
          width: Math.max(120, frame.width),
          height: Math.max(120, frame.height),
        };
        const scoped = orderedElements.filter((el) => {
          if (el.id === frame.id || el.frameId === frame.id) return true;
          if (el.type === 'frame') return false;
          const wPos = resolveElementWorldPosition(el, snapshot.elements);
          const cx = wPos.x + el.width / 2;
          const cy = wPos.y + el.height / 2;
          return (
            cx >= frame.x &&
            cx <= frame.x + frame.width &&
            cy >= frame.y &&
            cy <= frame.y + frame.height
          );
        });
        const page = pdfDoc.addPage([frameBounds.width, frameBounds.height]);
        renderElementsToPdfPage(page, frameBounds, scoped, snapshot, fontRegular, fontBold);
      }
      return await pdfDoc.save();
    }
  }

  const fullBounds = computeBoardBounds(snapshot, undefined, options?.padding ?? 40);
  const page = pdfDoc.addPage([fullBounds.width, fullBounds.height]);
  renderElementsToPdfPage(page, fullBounds, orderedElements, snapshot, fontRegular, fontBold);
  return await pdfDoc.save();
}
