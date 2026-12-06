import type {
  ICellData,
  IDocumentData,
  IRange,
  IStyleData,
  IWorkbookData,
  IWorksheetData,
  Nullable,
} from '@univerjs/core';
import {
  computeBaseDashboard,
  computeBasePivotView,
  type IBaseUnitData,
  queryBaseTableView,
} from '@yudaocode/univer-bases';
import {
  computeBoardConnectorPath,
  exportBoardToSvg,
  type IBoardConnectorElement,
  type IBoardElement,
  type IBoardPoint,
  type IBoardRect,
  type IBoardUnitData,
  isMindmapNodeCollapsedHidden,
} from '@yudaocode/univer-boards';
import {
  listDocCallouts,
  listDocQuotes,
  listDocTables,
} from '@yudaocode/univer-docs';
import {
  buildPdfApprovalStampSvg,
  type IPdfBarcodeElement,
  type IPdfPageElement,
  type IPdfStampElement,
  type IPdfTableElement,
  type IPdfTextElement,
  type IPdfUnitData,
  renderBarcodeSvgByFormat,
  wrapPdfTextLines,
} from '@yudaocode/univer-pdfs';
import {
  cellCoordsToA1,
  colIndexToLetter,
  evaluateBasicSheetFormulas,
  exportWorkbookChartSvg,
  type ISheetFloatingChart,
  parseA1Range,
} from '@yudaocode/univer-sheets';
import {
  type ISlideElement,
  type ISlideGroupElement,
  type ISlidePage,
  type ISlideShapeElement,
  type ISlideTextElement,
  type ISlideUnitData,
  renderSlidePageToSvg,
} from '@yudaocode/univer-slides';
import { createEmbedRegistry } from './embed-manager';
import { deepCloneSnapshot, extractDocParagraphs } from './history-compare';
import { getSharedStaticResourceCatalog, isStaticResourceRef } from './resource-catalog';
import type { DesignerType } from './types';

// ============================================================================
// Shared Geometry & SVG Helpers
// ============================================================================

export interface IScreenshotBounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface IScreenshotEmbeddedUnitItem {
  id?: string;
  targetUnitId: string;
  targetUnitType: DesignerType;
  snapshot: unknown;
  bounds?: IScreenshotBounds;
  pageId?: string;
  subUnitId?: string;
}

export interface IUnitScreenshotOptions {
  /** Excel: worksheet ID or name */
  sheetId?: string;
  /** Excel: A1 range (defaults to used range up to A1:J25) */
  rangeA1?: string;
  /** Excel: optional explicit floating charts to overlay */
  charts?: ISheetFloatingChart[];
  /** Word / PDF: 1-based page numbers to render (defaults to all pages) */
  pageNumbers?: number[];
  /** Slides: single slide ID */
  slideId?: string;
  /** Slides: 0-based slide index */
  slideIndex?: number;
  /** Slides: contact-sheet grid column count (e.g. 2 or 3 for multi-slide contact sheet) */
  contactSheetColumns?: number;
  /** Slides: include hidden slides in contact sheet */
  includeHiddenSlides?: boolean;
  /** Bases: target table ID */
  tableId?: string;
  /** Bases: target view ID */
  viewId?: string;
  /** Bases: explicit rendering mode */
  mode?: 'auto' | 'grid' | 'pivot' | 'dashboard';
  /** Boards: scope to a specific frame ID */
  frameId?: string;
  /** Boards: scope to specific element IDs */
  elementIds?: string[];
  /** Boards: exact viewport crop bounds (e.g. returned by inspectBoardConnectorRouteLint) */
  focusBounds?: IScreenshotBounds;
  /** Cross-unit formula reference snapshots (`[Unit]Sheet!A1`) evaluated prior to screenshot rendering */
  formulaReferenceUnits?: Record<
    string,
    | Partial<IWorkbookData>
    | IBaseUnitData
    | { unitType?: DesignerType; snapshot: unknown }
    | unknown
  >;
  /** Embedded child units rendered inside host screenshot overlays */
  embeddedUnits?:
    | IScreenshotEmbeddedUnitItem[]
    | Record<
        string,
        {
          unitType: DesignerType;
          snapshot: unknown;
          bounds?: IScreenshotBounds;
        }
      >;
  /** Output scale factor (clamped to `[0.1, 4]`) */
  scale?: number;
  /** Maximum number of pages/slides rendered in multi-page or contact-sheet output */
  maxPages?: number;
  /** Maximum output pixel budget (`width * height`); auto-downscales dimensions when exceeded */
  maxPixels?: number;
}

export interface IBoardScreenshotLayoutAnalysis {
  elementCount: number;
  connectorCount: number;
  overlapCount: number;
  density: number;
  contentBounds: IScreenshotBounds;
  connectorLint: IBoardConnectorRouteLintReport;
}

export interface IResolvedUnitScreenshotImageAsset {
  id: string;
  unitType: DesignerType;
  source: string;
  kind: 'data-uri' | 'static-resource' | 'external-url';
  resolvedDataUri?: string;
  valid: boolean;
}

export interface IUnitScreenshotResult {
  unitType: DesignerType;
  svg: string;
  dataUri: string;
  width: number;
  height: number;
  pageCount: number;
  metadata: Record<string, unknown>;
  layoutAnalysis?: IBoardScreenshotLayoutAnalysis;
}

function escapeXml(raw: unknown): string {
  return String(raw ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

function svgToDataUriUtf8(svg: string): string {
  const bytes = new TextEncoder().encode(svg);
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return `data:image/svg+xml;base64,${btoa(binary)}`;
}

function stripOuterSvgTag(svgMarkup: string): string {
  return svgMarkup
    .trim()
    .replace(/^<svg\b[^>]*>/i, '')
    .replace(/<\/svg>\s*$/i, '');
}

function namespaceSvgInternalIds(svgMarkup: string, prefix: string): string {
  return svgMarkup
    .replace(/\bid="([^"]+)"/g, `id="${prefix}$1"`)
    .replace(/url\(#([^)]+)\)/g, `url(#${prefix}$1)`)
    .replace(/\bhref="#([^"]+)"/g, `href="#${prefix}$1"`);
}

function isCjkCodePoint(code: number): boolean {
  return (
    (code >= 0x2e80 && code <= 0x9fff) ||
    (code >= 0xf900 && code <= 0xfaff) ||
    (code >= 0xff00 && code <= 0xffef) ||
    (code >= 0x3000 && code <= 0x303f)
  );
}

function measureRunGlyphWidth(text: string, fontSizePt: number, bold = false): number {
  let width = 0;
  const boldFactor = bold ? 1.06 : 1;
  for (const ch of text) {
    if (ch === '\r' || ch === '\n') continue;
    const cp = ch.codePointAt(0) ?? 0;
    if (ch === ' ') {
      width += fontSizePt * 0.32;
    } else if (isCjkCodePoint(cp)) {
      width += fontSizePt * 1.02 * boldFactor;
    } else if (cp >= 0x41 && cp <= 0x5a) {
      width += fontSizePt * 0.66 * boldFactor;
    } else {
      width += fontSizePt * 0.56 * boldFactor;
    }
  }
  return width;
}

function wrapTextWithGlyphMetrics(
  rawText: string,
  maxLineWidthPt: number,
  fontSizePt: number,
  bold = false
): Array<{ text: string; widthPt: number }> {
  const paragraphs = rawText.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  const lines: Array<{ text: string; widthPt: number }> = [];
  const safeMax = Math.max(fontSizePt * 0.8, maxLineWidthPt);

  for (const para of paragraphs) {
    if (para.length === 0) {
      lines.push({ text: '', widthPt: 0 });
      continue;
    }

    // Tokenize into CJK single characters and contiguous Latin/word/space runs
    const tokens = para.match(/[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]|\S+|\s+/g) ?? [
      para,
    ];
    let currentText = '';
    let currentWidth = 0;

    for (const tok of tokens) {
      const tokW = measureRunGlyphWidth(tok, fontSizePt, bold);
      if (currentText.length === 0) {
        currentText = tok;
        currentWidth = tokW;
        continue;
      }
      if (currentWidth + tokW <= safeMax + 0.25) {
        currentText += tok;
        currentWidth += tokW;
      } else {
        const trimmedEnd = currentText.replace(/\s+$/, '');
        lines.push({
          text: trimmedEnd,
          widthPt: measureRunGlyphWidth(trimmedEnd, fontSizePt, bold),
        });
        const trimmedStart = tok.replace(/^\s+/, '');
        if (trimmedStart.length > 0) {
          currentText = trimmedStart;
          currentWidth = measureRunGlyphWidth(trimmedStart, fontSizePt, bold);
        } else {
          currentText = '';
          currentWidth = 0;
        }
      }
    }

    if (currentText.length > 0) {
      const trimmedEnd = currentText.replace(/\s+$/, '');
      lines.push({
        text: trimmedEnd,
        widthPt: measureRunGlyphWidth(trimmedEnd, fontSizePt, bold),
      });
    }
  }

  return lines;
}

function rotateRectAroundPoint(
  rect: IScreenshotBounds,
  cx: number,
  cy: number,
  angleDeg: number
): IScreenshotBounds {
  const norm = ((angleDeg % 360) + 360) % 360;
  if (norm < 1e-6 || Math.abs(norm - 360) < 1e-6) {
    return {
      x: round2(rect.x),
      y: round2(rect.y),
      width: round2(rect.width),
      height: round2(rect.height),
    };
  }
  const rad = (norm * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const corners = [
    { x: rect.x, y: rect.y },
    { x: rect.x + rect.width, y: rect.y },
    { x: rect.x + rect.width, y: rect.y + rect.height },
    { x: rect.x, y: rect.y + rect.height },
  ].map((p) => {
    const dx = p.x - cx;
    const dy = p.y - cy;
    return {
      x: cx + dx * cos - dy * sin,
      y: cy + dx * sin + dy * cos,
    };
  });

  const minX = Math.min(...corners.map((c) => c.x));
  const maxX = Math.max(...corners.map((c) => c.x));
  const minY = Math.min(...corners.map((c) => c.y));
  const maxY = Math.max(...corners.map((c) => c.y));
  return {
    x: round2(minX),
    y: round2(minY),
    width: round2(maxX - minX),
    height: round2(maxY - minY),
  };
}

// ============================================================================
// 1. Deterministic 6-Engine Unit Screenshot Renderer (`renderUnitScreenshotSvg`)
// ============================================================================

function resolveCellStyle(
  workbook: Partial<IWorkbookData>,
  cell: Nullable<ICellData> | undefined
): Nullable<IStyleData> | undefined {
  if (!cell?.s) return undefined;
  if (typeof cell.s === 'string') {
    return workbook.styles?.[cell.s];
  }
  return cell.s;
}

function extractWorkbookFloatingCharts(
  workbook: Partial<IWorkbookData>,
  explicitCharts?: ISheetFloatingChart[]
): ISheetFloatingChart[] {
  const collected: ISheetFloatingChart[] = [...(explicitCharts ?? [])];
  const anyWb = workbook as Record<string, unknown>;
  if (Array.isArray(anyWb.charts)) {
    collected.push(...(anyWb.charts as ISheetFloatingChart[]));
  }

  for (const res of workbook.resources ?? []) {
    if (!res?.data) continue;
    try {
      const parsed = JSON.parse(res.data);
      if (Array.isArray(parsed?.charts)) {
        collected.push(...(parsed.charts as ISheetFloatingChart[]));
      } else if (res.name === 'SHEET_DRAWING_PLUGIN' && parsed && typeof parsed === 'object') {
        for (const [sid, entry] of Object.entries<any>(parsed)) {
          for (const [did, d] of Object.entries<any>(entry?.data ?? {})) {
            if (d?.data?.chartType || d?.componentKey === 'ExternalSheetChart') {
              collected.push({
                id: d.data?.id ?? did,
                sheetId: sid,
                chartType: d.data?.chartType ?? 'column',
                title: d.data?.title ?? '',
                dataRange: d.data?.dataRange ?? 'A1:B5',
                position: {
                  x: d.transform?.left ?? 260,
                  y: d.transform?.top ?? 60,
                  width: d.transform?.width ?? 360,
                  height: d.transform?.height ?? 220,
                },
                ...(d.data ?? {}),
              } as ISheetFloatingChart);
            }
          }
        }
      }
    } catch {
      // Ignore non-JSON resource payloads
    }
  }
  return collected;
}

function renderExcelScreenshotSvg(
  workbook: Partial<IWorkbookData>,
  options: IUnitScreenshotOptions
): IUnitScreenshotResult {
  const sheets = workbook.sheets ?? {};
  const requestedSheet = options.sheetId;
  let sheetKey = workbook.sheetOrder?.[0] ?? Object.keys(sheets)[0] ?? 'sheet-1';
  if (requestedSheet) {
    if (sheets[requestedSheet]) {
      sheetKey = requestedSheet;
    } else {
      const found = Object.entries(sheets).find(
        ([, s]) => s?.id === requestedSheet || s?.name === requestedSheet
      );
      if (found) sheetKey = found[0];
    }
  }

  const sheet: Partial<IWorksheetData> = sheets[sheetKey] ?? {
    id: sheetKey,
    name: 'Sheet1',
    cellData: {},
  };
  const sheetId = sheet.id ?? sheetKey;
  const sheetName = sheet.name ?? sheetId;

  const evaluatedCells = deepCloneSnapshot(sheet.cellData ?? {}) as Record<
    number,
    Record<number, ICellData>
  >;
  if (options.formulaReferenceUnits && Object.keys(options.formulaReferenceUnits).length > 0) {
    const tempReg = createEmbedRegistry();
    for (const [refKey, rawUnit] of Object.entries(options.formulaReferenceUnits)) {
      if (!rawUnit || typeof rawUnit !== 'object') continue;
      const obj = rawUnit as Record<string, unknown>;
      if ('snapshot' in obj && obj.snapshot) {
        tempReg.registerUnit(
          refKey,
          (obj.unitType as DesignerType | undefined) ?? 'excel',
          obj.snapshot,
          { alias: refKey }
        );
      } else if ('tables' in obj) {
        tempReg.registerUnit(refKey, 'bases', rawUnit, { alias: refKey });
      } else {
        tempReg.registerUnit(refKey, 'excel', rawUnit, { alias: refKey });
      }
    }
    for (const rowObj of Object.values(evaluatedCells)) {
      for (const cell of Object.values(rowObj ?? {})) {
        if (cell?.f && cell.f.includes('[')) {
          const val = tempReg.evaluateCrossUnitFormula(cell.f);
          cell.v = typeof val === 'boolean' ? (val ? 1 : 0) : (val as string | number);
        }
      }
    }
  }
  evaluateBasicSheetFormulas(evaluatedCells, undefined, sheet.mergeData);

  let startRow = 0;
  let endRow = 5;
  let startCol = 0;
  let endCol = 4;

  if (options.rangeA1) {
    const parsed = parseA1Range(options.rangeA1);
    if (parsed) {
      startRow = parsed.startRow;
      endRow = parsed.endRow;
      startCol = parsed.startColumn;
      endCol = parsed.endColumn;
    }
  } else {
    let maxR = 4;
    let maxC = 3;
    for (const [rk, rowObj] of Object.entries(evaluatedCells)) {
      const r = Number(rk);
      if (!Number.isFinite(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (!Number.isFinite(c) || !cell) continue;
        if (cell.v !== undefined || cell.f || cell.s || cell.p?.body?.dataStream) {
          maxR = Math.max(maxR, r);
          maxC = Math.max(maxC, c);
        }
      }
    }
    for (const m of sheet.mergeData ?? []) {
      maxR = Math.max(maxR, m.endRow);
      maxC = Math.max(maxC, m.endColumn);
    }
    endRow = Math.min(24, maxR);
    endCol = Math.min(9, maxC);
  }

  const defaultColW = sheet.defaultColumnWidth ?? 88;
  const defaultRowH = sheet.defaultRowHeight ?? 24;
  const rowHeaderW = 42;
  const colHeaderH = 24;
  const titleBarH = 32;
  const outerPad = 12;

  const colWidths: number[] = [];
  const colOffsets: number[] = [];
  let accX = outerPad + rowHeaderW;
  for (let c = startCol; c <= endCol; c++) {
    colOffsets.push(accX);
    const w = Math.max(40, sheet.columnData?.[c]?.w ?? defaultColW);
    colWidths.push(w);
    accX += w;
  }

  const rowHeights: number[] = [];
  const rowOffsets: number[] = [];
  let accY = outerPad + titleBarH + colHeaderH;
  for (let r = startRow; r <= endRow; r++) {
    rowOffsets.push(accY);
    const h = Math.max(20, sheet.rowData?.[r]?.h ?? defaultRowH);
    rowHeights.push(h);
    accY += h;
  }

  const charts = extractWorkbookFloatingCharts(workbook, options.charts).filter(
    (ch) => !ch.sheetId || ch.sheetId === sheetId || ch.sheetId === sheetKey || ch.sheetId === sheetName
  );

  let totalW = accX + outerPad;
  let totalH = accY + outerPad;
  for (const ch of charts) {
    const pos = (ch as unknown as { position?: IScreenshotBounds }).position;
    const cx = outerPad + rowHeaderW + (pos?.x ?? 220);
    const cy = outerPad + titleBarH + colHeaderH + (pos?.y ?? 40);
    const cw = pos?.width ?? 360;
    const chH = pos?.height ?? 220;
    totalW = Math.max(totalW, cx + cw + outerPad);
    totalH = Math.max(totalH, cy + chH + outerPad);
  }

  const merges: IRange[] = sheet.mergeData ?? [];
  const coveredCells = new Set<string>();
  const anchorMergeMap = new Map<string, IRange>();
  for (const m of merges) {
    anchorMergeMap.set(`${m.startRow}:${m.startColumn}`, m);
    for (let r = m.startRow; r <= m.endRow; r++) {
      for (let c = m.startColumn; c <= m.endColumn; c++) {
        if (r !== m.startRow || c !== m.startColumn) {
          coveredCells.add(`${r}:${c}`);
        }
      }
    }
  }

  const parts: string[] = [];
  parts.push(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-unit-screenshot="excel" data-sheet-id="${escapeXml(sheetId)}">`
  );
  parts.push(`<rect x="0" y="0" width="${totalW}" height="${totalH}" fill="#f8fafc" />`);

  // Title banner
  const rangeLabel = `${cellCoordsToA1(startRow, startCol)}:${cellCoordsToA1(endRow, endCol)}`;
  parts.push(
    `<rect x="${outerPad}" y="${outerPad}" width="${accX - outerPad}" height="${titleBarH}" rx="6" fill="#0f172a" />`
  );
  parts.push(
    `<text x="${outerPad + 12}" y="${outerPad + 20}" fill="#ffffff" font-family="Inter, PingFang SC, sans-serif" font-size="12" font-weight="600">${escapeXml(
      workbook.name || workbook.id || 'Workbook'
    )} · ${escapeXml(sheetName)} (${escapeXml(rangeLabel)})</text>`
  );

  // Corner box + Column letter headers
  const gridTop = outerPad + titleBarH;
  parts.push(
    `<rect x="${outerPad}" y="${gridTop}" width="${rowHeaderW}" height="${colHeaderH}" fill="#e2e8f0" stroke="#cbd5e1" stroke-width="1" />`
  );
  for (let ci = 0; ci < colWidths.length; ci++) {
    const cx = colOffsets[ci];
    const cw = colWidths[ci];
    const letter = colIndexToLetter(startCol + ci);
    parts.push(
      `<rect x="${cx}" y="${gridTop}" width="${cw}" height="${colHeaderH}" fill="#f1f5f9" stroke="#cbd5e1" stroke-width="1" />`
    );
    parts.push(
      `<text x="${cx + cw / 2}" y="${gridTop + 16}" text-anchor="middle" fill="#475569" font-family="Inter, sans-serif" font-size="11" font-weight="600">${letter}</text>`
    );
  }

  // Row number headers
  for (let ri = 0; ri < rowHeights.length; ri++) {
    const ry = rowOffsets[ri];
    const rh = rowHeights[ri];
    parts.push(
      `<rect x="${outerPad}" y="${ry}" width="${rowHeaderW}" height="${rh}" fill="#f1f5f9" stroke="#cbd5e1" stroke-width="1" />`
    );
    parts.push(
      `<text x="${outerPad + rowHeaderW / 2}" y="${ry + rh / 2 + 4}" text-anchor="middle" fill="#475569" font-family="Inter, sans-serif" font-size="11">${
        startRow + ri + 1
      }</text>`
    );
  }

  // Grid cells + Merged cells
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startCol; c <= endCol; c++) {
      if (coveredCells.has(`${r}:${c}`)) continue;
      const ri = r - startRow;
      const ci = c - startCol;
      const x = colOffsets[ci];
      const y = rowOffsets[ri];

      const merge = anchorMergeMap.get(`${r}:${c}`);
      let w = colWidths[ci];
      let h = rowHeights[ri];
      if (merge) {
        w = 0;
        for (let mc = merge.startColumn; mc <= Math.min(endCol, merge.endColumn); mc++) {
          w += colWidths[mc - startCol] ?? defaultColW;
        }
        h = 0;
        for (let mr = merge.startRow; mr <= Math.min(endRow, merge.endRow); mr++) {
          h += rowHeights[mr - startRow] ?? defaultRowH;
        }
      }

      const cell = evaluatedCells[r]?.[c];
      const style = resolveCellStyle(workbook, cell);
      const bg = style?.bg?.rgb || '#ffffff';
      parts.push(
        `<rect data-cell="${cellCoordsToA1(r, c)}" x="${x}" y="${y}" width="${w}" height="${h}" fill="${escapeXml(
          bg
        )}" stroke="#e2e8f0" stroke-width="1" />`
      );

      const rawText =
        cell?.v !== undefined && cell?.v !== null
          ? String(cell.v)
          : cell?.p?.body?.dataStream?.replace(/\r\n$/, '') ?? '';
      if (rawText !== '') {
        const fontSize = style?.fs ?? 11;
        const isBold = style?.bl === 1;
        const isItalic = style?.it === 1;
        const textColor = style?.cl?.rgb ?? '#0f172a';
        const ht = style?.ht;
        const isRight = ht === 3 || (ht === undefined && typeof cell?.v === 'number');
        const isCenter = ht === 2;
        const tx = isCenter ? x + w / 2 : isRight ? x + w - 6 : x + 6;
        const anchor = isCenter ? 'middle' : isRight ? 'end' : 'start';
        const ty = y + h / 2 + fontSize * 0.36;
        parts.push(
          `<text x="${round2(tx)}" y="${round2(ty)}" text-anchor="${anchor}" fill="${escapeXml(
            textColor
          )}" font-family="Inter, PingFang SC, Microsoft YaHei, sans-serif" font-size="${fontSize}"${
            isBold ? ' font-weight="700"' : ''
          }${isItalic ? ' font-style="italic"' : ''}>${escapeXml(rawText)}</text>`
        );
      }
    }
  }

  // Floating chart SVG overlays
  let renderedChartsCount = 0;
  for (let idx = 0; idx < charts.length; idx++) {
    const ch = charts[idx];
    const chartSvg = exportWorkbookChartSvg(workbook, charts, sheetId, ch.id);
    if (!chartSvg) continue;
    renderedChartsCount++;
    const pos = (ch as unknown as { position?: IScreenshotBounds }).position;
    const cx = outerPad + rowHeaderW + (pos?.x ?? 220);
    const cy = outerPad + titleBarH + colHeaderH + (pos?.y ?? 40);
    const cw = pos?.width ?? 360;
    const chH = pos?.height ?? 220;
    const inner = namespaceSvgInternalIds(stripOuterSvgTag(chartSvg), `xlchart${idx}-`);
    parts.push(
      `<g data-floating-chart="${escapeXml(ch.id)}" transform="translate(${cx}, ${cy})">` +
        `<rect x="0" y="0" width="${cw}" height="${chH}" rx="8" fill="#ffffff" stroke="#cbd5e1" stroke-width="1.2" />` +
        `<svg x="0" y="0" width="${cw}" height="${chH}" viewBox="0 0 ${cw} ${chH}">${inner}</svg>` +
        `</g>`
    );
  }

  parts.push('</svg>');
  const svg = parts.join('');
  return {
    unitType: 'excel',
    svg,
    dataUri: svgToDataUriUtf8(svg),
    width: totalW,
    height: totalH,
    pageCount: 1,
    metadata: {
      sheetId,
      sheetName,
      rangeA1: rangeLabel,
      mergedCellCount: merges.length,
      chartOverlayCount: renderedChartsCount,
    },
  };
}

function renderWordScreenshotSvg(
  doc: Partial<IDocumentData>,
  options: IUnitScreenshotOptions
): IUnitScreenshotResult {
  const pageW = doc.documentStyle?.pageSize?.width ?? 595.28;
  const pageH = doc.documentStyle?.pageSize?.height ?? 841.89;
  const marginX = doc.documentStyle?.marginLeft ?? 56;
  const marginTop = doc.documentStyle?.marginTop ?? 56;
  const marginBottom = doc.documentStyle?.marginBottom ?? 56;
  const contentW = Math.max(180, pageW - marginX * 2);

  interface IWordRenderBlock {
    kind: 'heading' | 'paragraph' | 'table' | 'callout' | 'drawing';
    height: number;
    render: (x: number, y: number) => string;
  }

  const blocks: IWordRenderBlock[] = [];
  if (doc.title && doc.title.trim()) {
    const titleText = doc.title.trim();
    blocks.push({
      kind: 'heading',
      height: 36,
      render: (x, y) =>
        `<text x="${x}" y="${y + 22}" fill="#0f172a" font-family="PingFang SC, Microsoft YaHei, sans-serif" font-size="20" font-weight="700">${escapeXml(
          titleText
        )}</text>`,
    });
  }

  const callouts = listDocCallouts(doc as IDocumentData);
  for (const co of callouts) {
    blocks.push({
      kind: 'callout',
      height: 44,
      render: (x, y) =>
        `<g data-word-callout="${escapeXml(co.id)}">` +
        `<rect x="${x}" y="${y}" width="${contentW}" height="36" rx="6" fill="#eff6ff" stroke="#93c5fd" stroke-width="1" />` +
        `<rect x="${x}" y="${y}" width="4" height="36" rx="2" fill="#2563eb" />` +
        `<text x="${x + 14}" y="${y + 22}" fill="#1e3a8a" font-family="PingFang SC, sans-serif" font-size="11.5" font-weight="600">${escapeXml(
          co.text || co.title || '提示块'
        )}</text>` +
        `</g>`,
    });
  }

  const quotes = listDocQuotes(doc as IDocumentData);
  for (const qt of quotes) {
    blocks.push({
      kind: 'callout',
      height: 40,
      render: (x, y) =>
        `<g data-word-quote="${escapeXml(qt.id)}">` +
        `<line x1="${x + 2}" y1="${y + 4}" x2="${x + 2}" y2="${y + 32}" stroke="#64748b" stroke-width="3" />` +
        `<text x="${x + 12}" y="${y + 22}" fill="#475569" font-style="italic" font-family="PingFang SC, sans-serif" font-size="11.5">${escapeXml(
          qt.text
        )}</text>` +
        `</g>`,
    });
  }

  const paragraphs = extractDocParagraphs(doc);
  const paraMeta = doc.body?.paragraphs ?? [];
  paragraphs.forEach((pText, idx) => {
    const clean = pText.replace(/[\x00-\x1f]/g, '').trim();
    if (!clean) return;
    const namedStyle = paraMeta[idx]?.paragraphStyle?.namedStyleType;
    const isHeading = namedStyle === 2 || namedStyle === 3 || clean.startsWith('# ');
    const fontSize = isHeading ? 16 : 11.5;
    const lineH = fontSize * 1.5;
    const lines = wrapTextWithGlyphMetrics(clean.replace(/^#+\s*/, ''), contentW, fontSize, isHeading);
    const blockH = Math.max(22, lines.length * lineH + 8);
    blocks.push({
      kind: isHeading ? 'heading' : 'paragraph',
      height: blockH,
      render: (x, y) =>
        lines
          .map(
            (ln, li) =>
              `<text x="${x}" y="${round2(y + fontSize + li * lineH)}" fill="#0f172a" font-family="PingFang SC, Microsoft YaHei, sans-serif" font-size="${fontSize}"${
                isHeading ? ' font-weight="700"' : ''
              }>${escapeXml(ln.text)}</text>`
          )
          .join(''),
    });
  });

  const tables = listDocTables(doc);
  for (const tbl of tables) {
    const rowCount = tbl.rows.length;
    const colCount = Math.max(1, tbl.rows[0]?.cellTexts.length ?? 1);
    const cellW = contentW / colCount;
    const rowH = 24;
    const tblH = rowCount * rowH + 12;
    blocks.push({
      kind: 'table',
      height: tblH,
      render: (x, y) => {
        const out: string[] = [`<g data-word-table="${escapeXml(tbl.tableId)}">`];
        tbl.rows.forEach((row, ri) => {
          row.cellTexts.forEach((txt, ci) => {
            const cx = x + ci * cellW;
            const cy = y + ri * rowH;
            out.push(
              `<rect x="${round2(cx)}" y="${round2(cy)}" width="${round2(cellW)}" height="${rowH}" fill="${
                ri === 0 ? '#f1f5f9' : '#ffffff'
              }" stroke="#cbd5e1" stroke-width="1" />`
            );
            out.push(
              `<text x="${round2(cx + 6)}" y="${round2(cy + 16)}" fill="#0f172a" font-family="PingFang SC, sans-serif" font-size="10.5"${
                ri === 0 ? ' font-weight="600"' : ''
              }>${escapeXml(txt.trim())}</text>`
            );
          });
        });
        out.push('</g>');
        return out.join('');
      },
    });
  }

  for (const [did, drw] of Object.entries<any>(doc.drawings ?? {})) {
    const dw = Math.min(contentW, drw?.docTransform?.size?.width ?? 220);
    const dh = Math.min(200, drw?.docTransform?.size?.height ?? 110);
    const rawSrc = String(drw?.source ?? drw?.imageSource ?? '');
    let resolvedHref = rawSrc;
    if (isStaticResourceRef(rawSrc)) {
      try {
        resolvedHref = getSharedStaticResourceCatalog().resolveDataUri(rawSrc);
      } catch {
        resolvedHref = '';
      }
    }
    blocks.push({
      kind: 'drawing',
      height: dh + 12,
      render: (x, y) =>
        resolvedHref.startsWith('data:image/')
          ? `<image data-word-drawing="${escapeXml(did)}" x="${x}" y="${y}" width="${dw}" height="${dh}" href="${escapeXml(
              resolvedHref
            )}" />`
          : `<g data-word-drawing="${escapeXml(did)}"><rect x="${x}" y="${y}" width="${dw}" height="${dh}" rx="6" fill="#f8fafc" stroke="#94a3b8" stroke-dasharray="4 3" /><text x="${
              x + dw / 2
            }" y="${y + dh / 2 + 4}" text-anchor="middle" fill="#475569" font-size="11">内嵌图形 (${escapeXml(
              did
            )})</text></g>`,
    });
  }

  // Paginate blocks across A4 pages
  const usablePageH = Math.max(180, pageH - marginTop - marginBottom);
  const pages: IWordRenderBlock[][] = [[]];
  let curH = 0;
  for (const blk of blocks) {
    if (curH > 0 && curH + blk.height > usablePageH) {
      pages.push([blk]);
      curH = blk.height;
    } else {
      pages[pages.length - 1].push(blk);
      curH += blk.height;
    }
  }

  const selectedIndices = options.pageNumbers?.length
    ? options.pageNumbers
        .map((n) => n - 1)
        .filter((idx) => idx >= 0 && idx < pages.length)
    : pages.map((_, idx) => idx);
  const cappedIndices =
    options.maxPages && options.maxPages > 0
      ? selectedIndices.slice(0, Math.max(1, Math.floor(options.maxPages)))
      : selectedIndices;
  const finalIndices = cappedIndices.length > 0 ? cappedIndices : [0];

  const pageGap = 20;
  const outerPad = 16;
  const svgW = round2(pageW + outerPad * 2);
  const svgH = round2(finalIndices.length * pageH + (finalIndices.length - 1) * pageGap + outerPad * 2);

  const svgParts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}" data-unit-screenshot="word">`,
    `<rect x="0" y="0" width="${svgW}" height="${svgH}" fill="#e2e8f0" />`,
  ];

  finalIndices.forEach((pageIdx, renderOrder) => {
    const pageTop = outerPad + renderOrder * (pageH + pageGap);
    svgParts.push(
      `<g data-word-page="${pageIdx + 1}">`,
      `<rect x="${outerPad}" y="${round2(pageTop)}" width="${round2(pageW)}" height="${round2(
        pageH
      )}" fill="#ffffff" stroke="#cbd5e1" stroke-width="1" />`
    );
    let yCursor = pageTop + marginTop;
    for (const blk of pages[pageIdx] ?? []) {
      svgParts.push(blk.render(outerPad + marginX, yCursor));
      yCursor += blk.height;
    }
    svgParts.push(
      `<text x="${round2(outerPad + pageW - marginX)}" y="${round2(
        pageTop + pageH - 22
      )}" text-anchor="end" fill="#94a3b8" font-size="10">第 ${pageIdx + 1} / ${
        pages.length
      } 页</text>`,
      `</g>`
    );
  });

  svgParts.push('</svg>');
  const svg = svgParts.join('');
  return {
    unitType: 'word',
    svg,
    dataUri: svgToDataUriUtf8(svg),
    width: svgW,
    height: svgH,
    pageCount: pages.length,
    metadata: {
      renderedPages: finalIndices.map((i) => i + 1),
      tableCount: tables.length,
      calloutCount: callouts.length,
    },
  };
}

function renderSlidesScreenshotSvg(
  deck: Partial<ISlideUnitData>,
  options: IUnitScreenshotOptions
): IUnitScreenshotResult {
  const fullDeck = deck as ISlideUnitData;
  const slideW = deck.slideSize?.widthPt ?? 960;
  const slideH = deck.slideSize?.heightPt ?? 540;
  const slides = deck.slides ?? {};
  const slideOrder = deck.slideOrder?.length ? deck.slideOrder : Object.keys(slides);

  const visibleEntries = slideOrder
    .map((id, index) => ({ id, slide: slides[id], index }))
    .filter(
      (item): item is { id: string; slide: ISlidePage; index: number } =>
        Boolean(item.slide && (options.includeHiddenSlides || !item.slide.hidden))
    );

  // Contact sheet multi-slide grid mode
  if (options.contactSheetColumns && options.contactSheetColumns > 0) {
    const cols = Math.max(1, Math.floor(options.contactSheetColumns));
    const items =
      options.maxPages && options.maxPages > 0
        ? visibleEntries.slice(0, Math.max(1, Math.floor(options.maxPages)))
        : visibleEntries;
    const rows = Math.max(1, Math.ceil(items.length / cols));
    const thumbScale = 0.45;
    const cellW = Math.round(slideW * thumbScale);
    const cellH = Math.round(slideH * thumbScale);
    const headerH = 26;
    const gap = 18;
    const pad = 20;

    const totalW = pad * 2 + cols * cellW + (cols - 1) * gap;
    const totalH = pad * 2 + rows * (cellH + headerH) + (rows - 1) * gap;

    const parts: string[] = [
      `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-unit-screenshot="slides" data-contact-sheet="true" data-columns="${cols}">`,
      `<rect x="0" y="0" width="${totalW}" height="${totalH}" fill="#f1f5f9" />`,
    ];

    items.forEach((entry, i) => {
      const r = Math.floor(i / cols);
      const c = i % cols;
      const x = pad + c * (cellW + gap);
      const y = pad + r * (cellH + headerH + gap);
      const rawSlideSvg = renderSlidePageToSvg(entry.slide, fullDeck, entry.index + 1);
      const inner = namespaceSvgInternalIds(stripOuterSvgTag(rawSlideSvg), `cs${i}-`);

      parts.push(
        `<g data-contact-slide="${escapeXml(entry.id)}" data-slide-index="${entry.index + 1}">`,
        `<rect x="${x}" y="${y}" width="${cellW}" height="${cellH + headerH}" rx="8" fill="#ffffff" stroke="#cbd5e1" stroke-width="1.2" />`,
        `<rect x="${x + 8}" y="${y + 5}" width="22" height="16" rx="8" fill="#2563eb" />`,
        `<text x="${x + 19}" y="${y + 16.5}" text-anchor="middle" fill="#ffffff" font-family="Inter, sans-serif" font-size="10.5" font-weight="700">${
          entry.index + 1
        }</text>`,
        `<text x="${x + 36}" y="${y + 17}" fill="#0f172a" font-family="PingFang SC, sans-serif" font-size="11.5" font-weight="600">${escapeXml(
          entry.slide.title || entry.id
        )}</text>`,
        `<svg x="${x}" y="${y + headerH}" width="${cellW}" height="${cellH}" viewBox="0 0 ${slideW} ${slideH}">${inner}</svg>`,
        `</g>`
      );
    });

    parts.push('</svg>');
    const svg = parts.join('');
    return {
      unitType: 'slides',
      svg,
      dataUri: svgToDataUriUtf8(svg),
      width: totalW,
      height: totalH,
      pageCount: items.length,
      metadata: {
        mode: 'contact-sheet',
        columns: cols,
        rows,
        slideIds: items.map((e) => e.id),
      },
    };
  }

  // Single slide mode
  const targetId =
    options.slideId ??
    (typeof options.slideIndex === 'number' ? slideOrder[options.slideIndex] : undefined) ??
    deck.activeSlideId ??
    slideOrder[0];
  const slide = (targetId ? slides[targetId] : undefined) ?? visibleEntries[0]?.slide;
  if (!slide) {
    const emptySvg = `<svg xmlns="http://www.w3.org/2000/svg" width="${slideW}" height="${slideH}" viewBox="0 0 ${slideW} ${slideH}" data-unit-screenshot="slides"><rect width="${slideW}" height="${slideH}" fill="#ffffff"/></svg>`;
    return {
      unitType: 'slides',
      svg: emptySvg,
      dataUri: svgToDataUriUtf8(emptySvg),
      width: slideW,
      height: slideH,
      pageCount: 0,
      metadata: { mode: 'single' },
    };
  }

  const orderIdx = Math.max(0, slideOrder.indexOf(slide.id));
  const rawSvg = renderSlidePageToSvg(slide, fullDeck, orderIdx + 1).replace(
    /^<svg\b/,
    '<svg data-unit-screenshot="slides"'
  );
  return {
    unitType: 'slides',
    svg: rawSvg,
    dataUri: svgToDataUriUtf8(rawSvg),
    width: slideW,
    height: slideH,
    pageCount: visibleEntries.length,
    metadata: {
      mode: 'single',
      slideId: slide.id,
      slideIndex: orderIdx,
      title: slide.title,
    },
  };
}

function renderBasesScreenshotSvg(
  base: Partial<IBaseUnitData>,
  options: IUnitScreenshotOptions
): IUnitScreenshotResult {
  const fullBase = base as IBaseUnitData;
  const tables = fullBase.tables ?? {};
  const tableId = options.tableId || fullBase.activeTableId || fullBase.tableOrder?.[0] || Object.keys(tables)[0];
  const table = tableId ? tables[tableId] : undefined;

  if (
    options.mode === 'dashboard' ||
    (!options.mode && !options.tableId && fullBase.workspaceMode === 'dashboard' && fullBase.dashboards?.length)
  ) {
    const dash = fullBase.dashboards?.[0];
    const widgets = dash ? computeBaseDashboard(fullBase, dash.id) : [];
    const totalW = 860;
    const totalH = Math.max(220, 64 + Math.ceil(Math.max(1, widgets.length) / 2) * 120);
    const parts: string[] = [
      `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-unit-screenshot="bases" data-bases-mode="dashboard">`,
      `<rect width="${totalW}" height="${totalH}" fill="#f8fafc" />`,
      `<text x="20" y="34" fill="#0f172a" font-family="PingFang SC, sans-serif" font-size="16" font-weight="700">${escapeXml(
        dash?.name || fullBase.name || '多维表仪表盘'
      )}</text>`,
    ];
    widgets.forEach((w, idx) => {
      const col = idx % 2;
      const row = Math.floor(idx / 2);
      const bx = 20 + col * 415;
      const by = 52 + row * 112;
      parts.push(
        `<rect x="${bx}" y="${by}" width="400" height="98" rx="8" fill="#ffffff" stroke="#cbd5e1" />`,
        `<text x="${bx + 14}" y="${by + 26}" fill="#475569" font-size="12" font-weight="600">${escapeXml(
          w.title
        )}</text>`,
        `<text x="${bx + 14}" y="${by + 64}" fill="#2563eb" font-size="22" font-weight="700">${escapeXml(
          w.formattedTotal ?? String(w.totalValue ?? w.series?.[0]?.value ?? 0)
        )}</text>`
      );
    });
    parts.push('</svg>');
    const svg = parts.join('');
    return {
      unitType: 'bases',
      svg,
      dataUri: svgToDataUriUtf8(svg),
      width: totalW,
      height: totalH,
      pageCount: 1,
      metadata: { mode: 'dashboard', widgetCount: widgets.length },
    };
  }

  if (!table) {
    const emptySvg = `<svg xmlns="http://www.w3.org/2000/svg" width="640" height="200" viewBox="0 0 640 200" data-unit-screenshot="bases"><rect width="640" height="200" fill="#ffffff"/></svg>`;
    return {
      unitType: 'bases',
      svg: emptySvg,
      dataUri: svgToDataUriUtf8(emptySvg),
      width: 640,
      height: 200,
      pageCount: 1,
      metadata: { mode: 'empty' },
    };
  }

  const activeViewId = options.viewId || table.activeViewId || table.viewOrder?.[0];
  const activeView = activeViewId ? table.views?.[activeViewId] : undefined;

  if (options.mode === 'pivot' || (options.mode !== 'grid' && activeView?.type === 'pivot')) {
    const pivot = computeBasePivotView(fullBase, table.id, activeView?.id);
    const cols = pivot.columnHeaders.length > 0 ? pivot.columnHeaders.map((c) => c.label) : ['汇总值'];
    const colW = 140;
    const rowHeaderW = 160;
    const rowH = 28;
    const pad = 16;
    const totalW = pad * 2 + rowHeaderW + cols.length * colW;
    const totalH = pad * 2 + 40 + (pivot.rowHeaders.length + 2) * rowH;

    const parts: string[] = [
      `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-unit-screenshot="bases" data-bases-mode="pivot">`,
      `<rect width="${totalW}" height="${totalH}" fill="#f8fafc" />`,
      `<text x="${pad}" y="${pad + 22}" fill="#0f172a" font-family="PingFang SC, sans-serif" font-size="14" font-weight="700">${escapeXml(
        `${fullBase.name || 'Base'} · ${table.name} (透视表)`
      )}</text>`,
    ];
    const topY = pad + 36;
    parts.push(
      `<rect x="${pad}" y="${topY}" width="${rowHeaderW}" height="${rowH}" fill="#e2e8f0" stroke="#cbd5e1" />`
    );
    cols.forEach((cl, ci) => {
      const cx = pad + rowHeaderW + ci * colW;
      parts.push(
        `<rect x="${cx}" y="${topY}" width="${colW}" height="${rowH}" fill="#f1f5f9" stroke="#cbd5e1" />`,
        `<text x="${cx + 8}" y="${topY + 18}" fill="#1e293b" font-size="11" font-weight="600">${escapeXml(
          cl
        )}</text>`
      );
    });
    pivot.rowHeaders.forEach((rh, ri) => {
      const ry = topY + (ri + 1) * rowH;
      parts.push(
        `<rect x="${pad}" y="${ry}" width="${rowHeaderW}" height="${rowH}" fill="#ffffff" stroke="#e2e8f0" />`,
        `<text x="${pad + 8}" y="${ry + 18}" fill="#0f172a" font-size="11" font-weight="500">${escapeXml(
          rh.label
        )}</text>`
      );
      cols.forEach((_, ci) => {
        const cx = pad + rowHeaderW + ci * colW;
        const cellVal = pivot.matrix[ri]?.[ci]?.formattedPrimaryValue ?? '0';
        parts.push(
          `<rect x="${cx}" y="${ry}" width="${colW}" height="${rowH}" fill="#ffffff" stroke="#e2e8f0" />`,
          `<text x="${cx + colW - 8}" y="${ry + 18}" text-anchor="end" fill="#0f172a" font-size="11">${escapeXml(
            cellVal
          )}</text>`
        );
      });
    });
    parts.push('</svg>');
    const svg = parts.join('');
    return {
      unitType: 'bases',
      svg,
      dataUri: svgToDataUriUtf8(svg),
      width: totalW,
      height: totalH,
      pageCount: 1,
      metadata: { mode: 'pivot', tableId: table.id, rowCount: pivot.rowHeaders.length },
    };
  }

  // Standard Grid View with typed pills
  const query = queryBaseTableView(fullBase, table.id, activeView?.id);
  const fields = query.visibleFields.slice(0, 8);
  const rows = query.rows.slice(0, 20);
  const colW = 136;
  const idxW = 38;
  const rowH = 30;
  const headerH = 32;
  const bannerH = 34;
  const pad = 14;
  const totalW = pad * 2 + idxW + Math.max(1, fields.length) * colW;
  const totalH = pad * 2 + bannerH + headerH + Math.max(1, rows.length) * rowH;

  const parts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-unit-screenshot="bases" data-bases-mode="grid" data-table-id="${escapeXml(
      table.id
    )}">`,
    `<rect width="${totalW}" height="${totalH}" fill="#f8fafc" />`,
    `<rect x="${pad}" y="${pad}" width="${totalW - pad * 2}" height="${bannerH}" rx="6" fill="#4f46e5" />`,
    `<text x="${pad + 12}" y="${pad + 22}" fill="#ffffff" font-family="PingFang SC, sans-serif" font-size="12.5" font-weight="700">${escapeXml(
      `${fullBase.name || '多维表'} · ${table.name} (${query.filteredRecordCount} 条记录)`
    )}</text>`,
  ];

  const gridTop = pad + bannerH;
  parts.push(
    `<rect x="${pad}" y="${gridTop}" width="${idxW}" height="${headerH}" fill="#f1f5f9" stroke="#cbd5e1" />`,
    `<text x="${pad + idxW / 2}" y="${gridTop + 20}" text-anchor="middle" fill="#64748b" font-size="11" font-weight="600">#</text>`
  );

  fields.forEach((f, fi) => {
    const fx = pad + idxW + fi * colW;
    parts.push(
      `<rect x="${fx}" y="${gridTop}" width="${colW}" height="${headerH}" fill="#f1f5f9" stroke="#cbd5e1" />`,
      `<text x="${fx + 8}" y="${gridTop + 20}" fill="#1e293b" font-family="PingFang SC, sans-serif" font-size="11" font-weight="600">${escapeXml(
        `${f.name} (${f.type})`
      )}</text>`
    );
  });

  rows.forEach((row, ri) => {
    const ry = gridTop + headerH + ri * rowH;
    parts.push(
      `<rect x="${pad}" y="${ry}" width="${idxW}" height="${rowH}" fill="#ffffff" stroke="#e2e8f0" />`,
      `<text x="${pad + idxW / 2}" y="${ry + 19}" text-anchor="middle" fill="#64748b" font-size="10.5">${
        ri + 1
      }</text>`
    );

    fields.forEach((f, fi) => {
      const fx = pad + idxW + fi * colW;
      const disp = row.displayValues[f.id] ?? '';
      parts.push(
        `<rect x="${fx}" y="${ry}" width="${colW}" height="${rowH}" fill="#ffffff" stroke="#e2e8f0" />`
      );
      if (disp && (f.type === 'singleSelect' || f.type === 'multiSelect' || f.type === 'link')) {
        const pillW = Math.min(colW - 14, Math.max(40, measureRunGlyphWidth(disp, 10.5) + 16));
        parts.push(
          `<rect data-typed-pill="${escapeXml(f.type)}" x="${fx + 6}" y="${ry + 6}" width="${round2(
            pillW
          )}" height="18" rx="9" fill="#ede9fe" stroke="#c4b5fd" />`,
          `<text x="${fx + 14}" y="${ry + 18.5}" fill="#5b21b6" font-family="PingFang SC, sans-serif" font-size="10.5" font-weight="600">${escapeXml(
            disp
          )}</text>`
        );
      } else if (f.type === 'checkbox') {
        const checked = Boolean(row.values[f.id]);
        parts.push(
          `<rect data-typed-pill="checkbox" x="${fx + 10}" y="${ry + 8}" width="14" height="14" rx="3" fill="${
            checked ? '#16a34a' : '#ffffff'
          }" stroke="${checked ? '#16a34a' : '#94a3b8'}" />`
        );
      } else {
        parts.push(
          `<text x="${fx + 8}" y="${ry + 19}" fill="#0f172a" font-family="PingFang SC, sans-serif" font-size="11">${escapeXml(
            disp
          )}</text>`
        );
      }
    });
  });

  parts.push('</svg>');
  const svg = parts.join('');
  return {
    unitType: 'bases',
    svg,
    dataUri: svgToDataUriUtf8(svg),
    width: totalW,
    height: totalH,
    pageCount: 1,
    metadata: {
      mode: 'grid',
      tableId: table.id,
      recordCount: query.filteredRecordCount,
      fieldCount: fields.length,
    },
  };
}

function renderBoardsScreenshotSvg(
  board: Partial<IBoardUnitData>,
  options: IUnitScreenshotOptions
): IUnitScreenshotResult {
  const fullBoard: IBoardUnitData = {
    id: board.id ?? 'board-1',
    name: board.name ?? 'Board',
    rev: board.rev ?? 1,
    backgroundColor: board.backgroundColor ?? '#f8fafc',
    gridStyle: board.gridStyle ?? 'dots',
    viewport: board.viewport ?? { panX: 0, panY: 0, zoom: 1 },
    elements: board.elements ?? {},
    elementOrder: board.elementOrder ?? Object.keys(board.elements ?? {}),
    frameOrder: board.frameOrder ?? [],
    comments: board.comments ?? [],
  };

  let svg = exportBoardToSvg(fullBoard, {
    frameId: options.frameId,
    elementIds: options.elementIds,
  });

  let width = 1200;
  let height = 800;

  if (options.focusBounds) {
    const fb = options.focusBounds;
    const fw = Math.max(10, round2(fb.width));
    const fh = Math.max(10, round2(fb.height));
    const fx = round2(fb.x);
    const fy = round2(fb.y);
    width = fw;
    height = fh;
    svg = svg
      .replace(/(<svg\b[^>]*?\bwidth=")[^"]*(")/, `$1${fw}$2`)
      .replace(/(<svg\b[^>]*?\bheight=")[^"]*(")/, `$1${fh}$2`)
      .replace(/(<svg\b[^>]*?\bviewBox=")[^"]*(")/, `$1${fx} ${fy} ${fw} ${fh}$2`);
  } else {
    const wMatch = /<svg\b[^>]*?\bwidth="([^"]+)"/.exec(svg);
    const hMatch = /<svg\b[^>]*?\bheight="([^"]+)"/.exec(svg);
    if (wMatch) width = Number(wMatch[1]) || width;
    if (hMatch) height = Number(hMatch[1]) || height;
  }

  svg = svg.replace(/^<svg\b/, '<svg data-unit-screenshot="boards"');

  const visibleEls = fullBoard.elementOrder
    .map((eid) => fullBoard.elements[eid])
    .filter((el): el is IBoardElement => Boolean(el && !el.hidden));
  const nonConnectors = visibleEls.filter(
    (el) => el.type !== 'connector' && el.type !== 'frame' && el.type !== 'swimlane'
  );
  const connectorCount = visibleEls.filter((el) => el.type === 'connector').length;

  let overlapCount = 0;
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  let areaSum = 0;

  for (let i = 0; i < nonConnectors.length; i++) {
    const a = nonConnectors[i];
    minX = Math.min(minX, a.x);
    minY = Math.min(minY, a.y);
    maxX = Math.max(maxX, a.x + a.width);
    maxY = Math.max(maxY, a.y + a.height);
    areaSum += Math.max(0, a.width * a.height);
    for (let j = i + 1; j < nonConnectors.length; j++) {
      const b = nonConnectors[j];
      if (
        rectsOverlapBy(
          { x: a.x, y: a.y, width: a.width, height: a.height },
          { x: b.x, y: b.y, width: b.width, height: b.height },
          2
        )
      ) {
        overlapCount++;
      }
    }
  }

  const contentBounds: IScreenshotBounds =
    nonConnectors.length > 0 && Number.isFinite(minX)
      ? {
          x: round2(minX),
          y: round2(minY),
          width: round2(Math.max(1, maxX - minX)),
          height: round2(Math.max(1, maxY - minY)),
        }
      : { x: 0, y: 0, width, height };
  const canvasArea = Math.max(1, contentBounds.width * contentBounds.height);
  const connectorLint = inspectBoardConnectorRouteLint(fullBoard);
  const layoutAnalysis: IBoardScreenshotLayoutAnalysis = {
    elementCount: visibleEls.length,
    connectorCount,
    overlapCount,
    density: round2(Math.min(1, areaSum / canvasArea)),
    contentBounds,
    connectorLint,
  };

  return {
    unitType: 'boards',
    svg,
    dataUri: svgToDataUriUtf8(svg),
    width,
    height,
    pageCount: 1,
    metadata: {
      elementCount: fullBoard.elementOrder.length,
      ...(options.focusBounds ? { focusBounds: { ...options.focusBounds } } : {}),
      ...(options.frameId ? { frameId: options.frameId } : {}),
    },
    layoutAnalysis,
  };
}

function renderPdfElementSvg(el: IPdfPageElement, idx: number): string {
  const { left, top, width, height, angle } = el.transform;
  const cx = left + width / 2;
  const cy = top + height / 2;
  const rotAttr = angle ? ` transform="rotate(${round2(angle)} ${round2(cx)} ${round2(cy)})"` : '';

  if (el.type === 'text') {
    const tEl = el as IPdfTextElement;
    const text =
      tEl.richSpans && tEl.richSpans.length > 0
        ? tEl.richSpans.map((s) => s.text).join('')
        : tEl.content ?? '';
    const fs = tEl.style?.fontSize ?? 11;
    const color = tEl.style?.color ?? '#0f172a';
    const bg = tEl.style?.backgroundColor;
    const lines = wrapPdfTextLines(text, Math.max(12, width - 8), fs, tEl.style?.fontWeight === 'bold');
    return (
      `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="text"${rotAttr}>` +
      (bg
        ? `<rect x="${round2(left)}" y="${round2(top)}" width="${round2(width)}" height="${round2(
            height
          )}" fill="${escapeXml(bg)}" />`
        : '') +
      lines
        .map(
          (ln, li) =>
            `<text x="${round2(left + 4)}" y="${round2(
              top + fs + 2 + li * fs * 1.3
            )}" fill="${escapeXml(
              color
            )}" font-family="PingFang SC, Helvetica, sans-serif" font-size="${fs}">${escapeXml(
              ln
            )}</text>`
        )
        .join('') +
      `</g>`
    );
  }

  if (el.type === 'table') {
    const tbl = el as IPdfTableElement;
    const cols = tbl.columns ?? [];
    const colCount = Math.max(1, cols.length || (tbl.rows?.[0]?.length ?? 1));
    const colW = width / colCount;
    const allRows = [cols.map((c) => c.header), ...(tbl.rows ?? [])];
    const rowH = Math.max(14, height / Math.max(1, allRows.length));
    const cellsSvg: string[] = [];
    allRows.forEach((rCells, ri) => {
      for (let ci = 0; ci < colCount; ci++) {
        const cxCell = left + ci * colW;
        const cyCell = top + ri * rowH;
        cellsSvg.push(
          `<rect x="${round2(cxCell)}" y="${round2(cyCell)}" width="${round2(
            colW
          )}" height="${round2(rowH)}" fill="${
            ri === 0 ? '#f1f5f9' : '#ffffff'
          }" stroke="#cbd5e1" stroke-width="0.8" />`,
          `<text x="${round2(cxCell + 4)}" y="${round2(
            cyCell + rowH * 0.68
          )}" fill="#0f172a" font-family="PingFang SC, sans-serif" font-size="9.5"${
            ri === 0 ? ' font-weight="600"' : ''
          }>${escapeXml(rCells?.[ci] ?? '')}</text>`
        );
      }
    });
    return `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="table"${rotAttr}>${cellsSvg.join(
      ''
    )}</g>`;
  }

  if (el.type === 'stamp') {
    const st = el as IPdfStampElement;
    try {
      const stampSvg = buildPdfApprovalStampSvg({
        title: st.primaryText || '电子签章',
        subtitle: st.secondaryText || '已核准',
        color: st.color || '#dc2626',
        shape: st.stampShape === 'rect' ? 'rect' : st.stampShape === 'oval' ? 'pill' : 'circle',
      });
      const inner = namespaceSvgInternalIds(stripOuterSvgTag(stampSvg), `pdfst${idx}-`);
      return `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="stamp"${rotAttr}><svg x="${round2(
        left
      )}" y="${round2(top)}" width="${round2(width)}" height="${round2(
        height
      )}" viewBox="0 0 160 160">${inner}</svg></g>`;
    } catch {
      return `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="stamp"${rotAttr}><circle cx="${round2(
        cx
      )}" cy="${round2(cy)}" r="${round2(
        Math.min(width, height) / 2
      )}" fill="none" stroke="#dc2626" stroke-width="2" /></g>`;
    }
  }

  if (el.type === 'barcode' || el.type === 'qrcode') {
    const bc = el as IPdfBarcodeElement;
    try {
      const fmt = el.type === 'qrcode' ? 'QR_CODE' : (bc.barcodeFormat ?? 'CODE128');
      const bcSvg = renderBarcodeSvgByFormat(fmt, bc.content || '12345678', {
        height,
      });
      const inner = namespaceSvgInternalIds(stripOuterSvgTag(bcSvg), `pdfbc${idx}-`);
      return `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="${el.type}"${rotAttr}><svg x="${round2(
        left
      )}" y="${round2(top)}" width="${round2(width)}" height="${round2(height)}">${inner}</svg></g>`;
    } catch {
      return `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="${el.type}"${rotAttr}><rect x="${round2(
        left
      )}" y="${round2(top)}" width="${round2(width)}" height="${round2(
        height
      )}" fill="#f8fafc" stroke="#334155" /><text x="${round2(cx)}" y="${round2(
        cy + 4
      )}" text-anchor="middle" font-size="9">${escapeXml(bc.content ?? el.type)}</text></g>`;
    }
  }

  if (el.type === 'image' || el.type === 'svg') {
    const anyImg = el as unknown as Record<string, unknown>;
    const rawSrc = String(anyImg.src ?? anyImg.content ?? '');
    const href = isStaticResourceRef(rawSrc)
      ? (() => {
          try {
            return getSharedStaticResourceCatalog().resolveDataUri(rawSrc);
          } catch {
            return '';
          }
        })()
      : rawSrc;
    if (href.startsWith('data:image/')) {
      return `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="${el.type}"${rotAttr}><image x="${round2(
        left
      )}" y="${round2(top)}" width="${round2(width)}" height="${round2(height)}" href="${escapeXml(
        href
      )}" /></g>`;
    }
  }

  return (
    `<g data-pdf-element="${escapeXml(el.id)}" data-pdf-type="${escapeXml(el.type)}"${rotAttr}>` +
    `<rect x="${round2(left)}" y="${round2(top)}" width="${round2(width)}" height="${round2(
      height
    )}" fill="rgba(241, 245, 249, 0.7)" stroke="#64748b" stroke-width="1" />` +
    `</g>`
  );
}

function renderPdfScreenshotSvg(
  pdf: Partial<IPdfUnitData>,
  options: IUnitScreenshotOptions
): IUnitScreenshotResult {
  const defaultSize = pdf.document?.pageSize ?? { width: 595.28, height: 841.89 };
  const pageOrder =
    pdf.document?.pageOrder?.length
      ? pdf.document.pageOrder
      : Object.keys(pdf.document?.pages ?? {});
  const effectivePages = pageOrder.length > 0 ? pageOrder : ['page-1'];

  const selectedIndices = options.pageNumbers?.length
    ? options.pageNumbers
        .map((n) => n - 1)
        .filter((idx) => idx >= 0 && idx < effectivePages.length)
    : effectivePages.map((_, idx) => idx);
  const cappedPdfIndices =
    options.maxPages && options.maxPages > 0
      ? selectedIndices.slice(0, Math.max(1, Math.floor(options.maxPages)))
      : selectedIndices;
  const finalIndices = cappedPdfIndices.length > 0 ? cappedPdfIndices : [0];

  const pad = 16;
  const pageGap = 20;
  let maxPageW = defaultSize.width;
  let totalH = pad * 2;
  const pageGeometries: Array<{ pageId: string; pageNum: number; width: number; height: number; topY: number }> =
    [];

  finalIndices.forEach((idx, renderPos) => {
    const pid = effectivePages[idx];
    const pSize = pdf.document?.pages?.[pid]?.pageSize ?? defaultSize;
    maxPageW = Math.max(maxPageW, pSize.width);
    const topY = totalH - pad + (renderPos > 0 ? pageGap : 0);
    pageGeometries.push({
      pageId: pid,
      pageNum: idx + 1,
      width: pSize.width,
      height: pSize.height,
      topY: renderPos === 0 ? pad : topY,
    });
    totalH = (renderPos === 0 ? pad : topY) + pSize.height + pad;
  });

  const svgW = round2(maxPageW + pad * 2);
  const svgH = round2(totalH);
  const parts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}" data-unit-screenshot="pdf">`,
    `<rect width="${svgW}" height="${svgH}" fill="#e2e8f0" />`,
  ];

  let elementCounter = 0;
  for (const pg of pageGeometries) {
    const pageLeft = round2((svgW - pg.width) / 2);
    parts.push(
      `<g data-pdf-page="${escapeXml(pg.pageId)}" data-page-number="${pg.pageNum}" transform="translate(${pageLeft}, ${round2(
        pg.topY
      )})">`,
      `<rect x="0" y="0" width="${round2(pg.width)}" height="${round2(
        pg.height
      )}" fill="#ffffff" stroke="#cbd5e1" stroke-width="1" />`
    );

    // Native text spans
    const nativeSpans = pdf.editState?.nativeTextSpansByPage?.[pg.pageId] ?? [];
    for (const sp of nativeSpans) {
      if (sp.suppressed) continue;
      parts.push(
        `<text data-pdf-native-span="${escapeXml(sp.id)}" x="${round2(sp.left)}" y="${round2(
          sp.top + (sp.fontSize ?? 11)
        )}" fill="#0f172a" font-family="PingFang SC, Helvetica, sans-serif" font-size="${
          sp.fontSize ?? 11
        }">${escapeXml(sp.text)}</text>`
      );
    }

    // Page elements in z-order
    const elMap = pdf.editState?.elementsByPage?.[pg.pageId] ?? {};
    const order =
      pdf.editState?.elementOrderByPage?.[pg.pageId]?.length
        ? pdf.editState.elementOrderByPage[pg.pageId]
        : Object.keys(elMap);
    for (const eid of order) {
      const el = elMap[eid];
      if (!el || el.hidden) continue;
      parts.push(renderPdfElementSvg(el, elementCounter++));
    }

    parts.push('</g>');
  }

  parts.push('</svg>');
  const svg = parts.join('');
  return {
    unitType: 'pdf',
    svg,
    dataUri: svgToDataUriUtf8(svg),
    width: svgW,
    height: svgH,
    pageCount: effectivePages.length,
    metadata: {
      renderedPages: pageGeometries.map((p) => p.pageNum),
      renderedElementCount: elementCounter,
    },
  };
}

function normalizeEmbeddedUnitsOption(
  embeddedUnits: IUnitScreenshotOptions['embeddedUnits']
): IScreenshotEmbeddedUnitItem[] {
  if (!embeddedUnits) return [];
  if (Array.isArray(embeddedUnits)) return embeddedUnits;
  return Object.entries(embeddedUnits).map(([targetUnitId, item]) => ({
    targetUnitId,
    targetUnitType: item.unitType,
    snapshot: item.snapshot,
    bounds: item.bounds,
  }));
}

/**
 * Inspects and resolves image / SVG / `#resource=...` assets referenced in a unit snapshot prior to screenshot export.
 */
export function resolveUnitScreenshotImageAssets(
  unitType: DesignerType,
  snapshot: unknown
): IResolvedUnitScreenshotImageAsset[] {
  const assets: IResolvedUnitScreenshotImageAsset[] = [];
  const snap = (snapshot ?? {}) as Record<string, unknown>;
  const catalog = getSharedStaticResourceCatalog();

  const pushAsset = (id: string, rawSrc: unknown) => {
    const src: string = typeof rawSrc === 'string' ? rawSrc.trim() : '';
    if (!src) return;
    if (isStaticResourceRef(rawSrc)) {
      try {
        const uri = catalog.resolveDataUri(src);
        assets.push({
          id,
          unitType,
          source: src,
          kind: 'static-resource',
          resolvedDataUri: uri,
          valid: true,
        });
      } catch {
        assets.push({
          id,
          unitType,
          source: src,
          kind: 'static-resource',
          valid: false,
        });
      }
      return;
    }
    if (src.startsWith('data:image/')) {
      assets.push({
        id,
        unitType,
        source: src,
        kind: 'data-uri',
        resolvedDataUri: src,
        valid: true,
      });
      return;
    }
    assets.push({
      id,
      unitType,
      source: src,
      kind: 'external-url',
      valid: /^https?:\/\/|^\//.test(src),
    });
  };

  if (unitType === 'word') {
    const drawings = (snap as Partial<IDocumentData>).drawings ?? {};
    for (const [did, drw] of Object.entries<any>(drawings)) {
      pushAsset(did, drw?.source ?? drw?.imageSource);
    }
  } else if (unitType === 'slides') {
    const deck = snap as Partial<ISlideUnitData>;
    for (const slide of Object.values(deck.slides ?? {})) {
      for (const el of Object.values(slide?.elements ?? {})) {
        if (el && (el.type === 'image' || 'src' in el)) {
          pushAsset(el.id, (el as unknown as { src?: string }).src);
        }
      }
    }
  } else if (unitType === 'boards') {
    const board = snap as Partial<IBoardUnitData>;
    for (const el of Object.values(board.elements ?? {})) {
      if (!el) continue;
      const anyEl = el as unknown as Record<string, unknown>;
      if (anyEl.src || anyEl.resourceUri || anyEl.uri) {
        pushAsset(el.id, anyEl.src ?? anyEl.resourceUri ?? anyEl.uri);
      }
    }
  } else if (unitType === 'pdf') {
    const pdf = snap as Partial<IPdfUnitData>;
    for (const pageEls of Object.values(pdf.editState?.elementsByPage ?? {})) {
      for (const el of Object.values(pageEls ?? {})) {
        if (el && (el.type === 'image' || el.type === 'svg')) {
          const anyEl = el as unknown as Record<string, unknown>;
          pushAsset(el.id, anyEl.src ?? anyEl.content);
        }
      }
    }
  } else if (unitType === 'excel') {
    const wb = snap as Partial<IWorkbookData>;
    for (const res of wb.resources ?? []) {
      if (!res?.data) continue;
      try {
        const parsed = JSON.parse(res.data);
        for (const sheetEntry of Object.values<any>(parsed ?? {})) {
          for (const [did, drw] of Object.entries<any>(sheetEntry?.data ?? {})) {
            if (drw?.source || drw?.imageSource) {
              pushAsset(did, drw.source ?? drw.imageSource);
            }
          }
        }
      } catch {
        // Ignore non-JSON resource blocks
      }
    }
  }

  return assets;
}

/**
 * Deterministically renders any of the 6 suite engines (`excel`, `word`, `pdf`, `bases`, `slides`, `boards`)
 * into a standalone vector SVG screenshot and `data:image/svg+xml;base64,...` URI in pure TypeScript.
 */
export function renderUnitScreenshotSvg(
  unitType: DesignerType,
  snapshot: unknown,
  options: IUnitScreenshotOptions = {}
): IUnitScreenshotResult {
  const safeSnap = (snapshot ?? {}) as Record<string, unknown>;
  let baseResult: IUnitScreenshotResult;
  switch (unitType) {
    case 'excel':
      baseResult = renderExcelScreenshotSvg(safeSnap as Partial<IWorkbookData>, options);
      break;
    case 'word':
      baseResult = renderWordScreenshotSvg(safeSnap as Partial<IDocumentData>, options);
      break;
    case 'slides':
      baseResult = renderSlidesScreenshotSvg(safeSnap as Partial<ISlideUnitData>, options);
      break;
    case 'bases':
      baseResult = renderBasesScreenshotSvg(safeSnap as Partial<IBaseUnitData>, options);
      break;
    case 'boards':
      baseResult = renderBoardsScreenshotSvg(safeSnap as Partial<IBoardUnitData>, options);
      break;
    case 'pdf':
      baseResult = renderPdfScreenshotSvg(safeSnap as Partial<IPdfUnitData>, options);
      break;
    default:
      throw new Error(`Unsupported unitType for renderUnitScreenshotSvg: ${String(unitType)}`);
  }

  let { svg, width, height } = baseResult;
  const embeddedList = normalizeEmbeddedUnitsOption(options.embeddedUnits);
  if (embeddedList.length > 0) {
    const overlayGroups: string[] = [];
    embeddedList.forEach((emb, idx) => {
      const childShot = renderUnitScreenshotSvg(emb.targetUnitType, emb.snapshot);
      const b = emb.bounds ?? {
        x: 24 + idx * 24,
        y: 44 + idx * 24,
        width: Math.min(280, Math.max(120, width * 0.4)),
        height: Math.min(180, Math.max(80, height * 0.3)),
      };
      const inner = namespaceSvgInternalIds(stripOuterSvgTag(childShot.svg), `emb${idx}-`);
      overlayGroups.push(
        `<g data-embedded-unit="${escapeXml(emb.targetUnitId)}" transform="translate(${round2(
          b.x
        )}, ${round2(b.y)})">` +
          `<rect x="0" y="0" width="${round2(b.width)}" height="${round2(
            b.height
          )}" rx="6" fill="#ffffff" stroke="#64748b" stroke-width="1" />` +
          `<svg x="0" y="0" width="${round2(b.width)}" height="${round2(
            b.height
          )}" viewBox="0 0 ${childShot.width} ${childShot.height}">${inner}</svg>` +
          `</g>`
      );
    });
    svg = svg.replace(/<\/svg>\s*$/i, `${overlayGroups.join('')}</svg>`);
    baseResult.metadata = {
      ...baseResult.metadata,
      embeddedUnitCount: embeddedList.length,
    };
  }

  const clampedScale =
    options.scale !== undefined && Number.isFinite(options.scale)
      ? Math.min(4, Math.max(0.1, options.scale))
      : 1;
  let outW = round2(width * clampedScale);
  let outH = round2(height * clampedScale);

  if (options.maxPixels !== undefined && Number.isFinite(options.maxPixels) && options.maxPixels > 0) {
    const curPixels = outW * outH;
    if (curPixels > options.maxPixels) {
      const ratio = Math.sqrt(options.maxPixels / curPixels);
      outW = Math.max(1, Math.floor(outW * ratio));
      outH = Math.max(1, Math.floor(outH * ratio));
    }
  }

  if (outW !== width || outH !== height || embeddedList.length > 0) {
    svg = svg
      .replace(/(<svg\b[^>]*?\bwidth=")[^"]*(")/, `$1${outW}$2`)
      .replace(/(<svg\b[^>]*?\bheight=")[^"]*(")/, `$1${outH}$2`);
    return {
      ...baseResult,
      svg,
      dataUri: svgToDataUriUtf8(svg),
      width: outW,
      height: outH,
      metadata: {
        ...baseResult.metadata,
        ...(options.scale !== undefined ? { scale: clampedScale } : {}),
        ...(options.maxPixels !== undefined ? { maxPixels: options.maxPixels } : {}),
      },
    };
  }

  return baseResult;
}

// ============================================================================
// 2. Slide Glyph-Ink Layout Lint (`inspectSlideGlyphInkLint`)
// ============================================================================

export type SlideGlyphInkLintRule =
  | 'text-off-page'
  | 'text-escapes-container'
  | 'text-overlaps-text';

export interface ISlideElementGlyphInkBox {
  slideId: string;
  slideIndex: number;
  elementId: string;
  groupId?: string;
  elementType: 'text' | 'shape';
  lineCount: number;
  containerBounds: IScreenshotBounds;
  inkBounds: IScreenshotBounds;
}

export interface ISlideGlyphInkIssue {
  rule: SlideGlyphInkLintRule;
  severity: 'error' | 'warning';
  slideId: string;
  slideIndex: number;
  elementId: string;
  otherElementId?: string;
  groupId?: string;
  fingerprint: string;
  message: string;
  inkBounds: IScreenshotBounds;
  containerBounds: IScreenshotBounds;
}

export interface ISlideGlyphInkLintOptions {
  slideId?: string;
  tolerancePt?: number;
}

export interface ISlideGlyphInkLintReport {
  healthy: boolean;
  issueCount: number;
  slidesChecked: number;
  elementsChecked: number;
  fingerprint: string;
  coverage: {
    pages: string[];
    rules: SlideGlyphInkLintRule[];
  };
  issues: ISlideGlyphInkIssue[];
  inkBoxes: ISlideElementGlyphInkBox[];
}

interface IWorldTransformContext {
  offsetX: number;
  offsetY: number;
  scaleX: number;
  scaleY: number;
  groupRotationDeg: number;
  groupCenter?: { x: number; y: number };
  rootGroupId?: string;
}

function extractSlideTextContentAndTypography(el: ISlideTextElement | ISlideShapeElement): {
  text: string;
  fontSize: number;
  lineHeight: number;
  bold: boolean;
  paddingPt: number;
  align: 'left' | 'center' | 'right' | 'justify';
  verticalAlign: 'top' | 'middle' | 'bottom';
} {
  if (el.type === 'text') {
    let text = el.text ?? '';
    let maxFontSize = el.fontSize ?? 18;
    let isBold = el.fontWeight === 'bold' || (typeof el.fontWeight === 'number' && el.fontWeight >= 600);
    if (!text && el.paragraphs?.length) {
      text = el.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n');
    }
    for (const p of el.paragraphs ?? []) {
      for (const r of p.runs ?? []) {
        if (typeof r.fontSize === 'number' && r.fontSize > maxFontSize) maxFontSize = r.fontSize;
        if (r.bold) isBold = true;
      }
    }
    return {
      text,
      fontSize: maxFontSize,
      lineHeight: el.lineHeight ?? 1.3,
      bold: isBold,
      paddingPt: el.paddingPt ?? 6,
      align: el.align ?? 'left',
      verticalAlign: el.verticalAlign ?? 'top',
    };
  }

  return {
    text: el.text ?? '',
    fontSize: el.fontSize ?? 14,
    lineHeight: 1.3,
    bold: el.fontWeight === 'bold',
    paddingPt: 8,
    align: el.textAlign ?? 'center',
    verticalAlign: 'middle',
  };
}

function collectSlideGlyphInkBoxesRecursive(
  elements: ISlideElement[],
  slideId: string,
  slideIndex: number,
  ctx: IWorldTransformContext,
  out: ISlideElementGlyphInkBox[]
): number {
  let checkedCount = 0;

  for (const el of elements) {
    if (!el || el.hidden) continue;

    const worldX = ctx.offsetX + el.x * ctx.scaleX;
    const worldY = ctx.offsetY + el.y * ctx.scaleY;
    const worldW = el.width * ctx.scaleX;
    const worldH = el.height * ctx.scaleY;

    if (el.type === 'group') {
      const grp = el as ISlideGroupElement;
      const extW = grp.childExtentWidth && grp.childExtentWidth > 0 ? grp.childExtentWidth : grp.width || 1;
      const extH =
        grp.childExtentHeight && grp.childExtentHeight > 0 ? grp.childExtentHeight : grp.height || 1;
      const childScaleX = worldW / extW;
      const childScaleY = worldH / extH;
      const grpRotation = ctx.groupRotationDeg + (grp.rotation ?? 0);
      checkedCount += collectSlideGlyphInkBoxesRecursive(
        grp.children ?? [],
        slideId,
        slideIndex,
        {
          offsetX: worldX,
          offsetY: worldY,
          scaleX: childScaleX,
          scaleY: childScaleY,
          groupRotationDeg: grpRotation,
          groupCenter: ctx.groupCenter ?? { x: worldX + worldW / 2, y: worldY + worldH / 2 },
          rootGroupId: ctx.rootGroupId ?? grp.id,
        },
        out
      );
      continue;
    }

    if (el.type !== 'text' && el.type !== 'shape') {
      continue;
    }

    const typo = extractSlideTextContentAndTypography(el);
    if (!typo.text || typo.text.trim().length === 0) {
      continue;
    }

    checkedCount++;
    const scaleFont = (ctx.scaleX + ctx.scaleY) / 2;
    const fontSizePt = Math.max(1, typo.fontSize * scaleFont);
    const pad = Math.min(worldW * 0.25, typo.paddingPt * scaleFont);
    const innerW = Math.max(4, worldW - pad * 2);

    const wrappedLines = wrapTextWithGlyphMetrics(typo.text, innerW, fontSizePt, typo.bold);
    const nonEmptyLines = wrappedLines.filter((l) => l.text.trim().length > 0);
    if (nonEmptyLines.length === 0) continue;

    const maxLineInkW = Math.max(...wrappedLines.map((l) => l.widthPt));
    const lineStepPt = fontSizePt * typo.lineHeight;
    const totalInkH =
      wrappedLines.length === 1
        ? fontSizePt * 1.12
        : (wrappedLines.length - 1) * lineStepPt + fontSizePt * 1.12;

    let unrotatedInkX = worldX + pad;
    if (typo.align === 'center') {
      unrotatedInkX = worldX + (worldW - maxLineInkW) / 2;
    } else if (typo.align === 'right') {
      unrotatedInkX = worldX + worldW - pad - maxLineInkW;
    }

    let unrotatedInkY = worldY + pad;
    if (typo.verticalAlign === 'middle') {
      unrotatedInkY = worldY + (worldH - totalInkH) / 2;
    } else if (typo.verticalAlign === 'bottom') {
      unrotatedInkY = worldY + worldH - pad - totalInkH;
    }

    const localRot = el.rotation ?? 0;
    const elCenterX = worldX + worldW / 2;
    const elCenterY = worldY + worldH / 2;

    let containerBounds = rotateRectAroundPoint(
      { x: worldX, y: worldY, width: worldW, height: worldH },
      elCenterX,
      elCenterY,
      localRot
    );
    let inkBounds = rotateRectAroundPoint(
      { x: unrotatedInkX, y: unrotatedInkY, width: maxLineInkW, height: totalInkH },
      elCenterX,
      elCenterY,
      localRot
    );

    if (ctx.groupRotationDeg && ctx.groupCenter) {
      containerBounds = rotateRectAroundPoint(
        containerBounds,
        ctx.groupCenter.x,
        ctx.groupCenter.y,
        ctx.groupRotationDeg
      );
      inkBounds = rotateRectAroundPoint(
        inkBounds,
        ctx.groupCenter.x,
        ctx.groupCenter.y,
        ctx.groupRotationDeg
      );
    }

    // Store unrotated overflow check alongside rotated slide-space ink bounds
    out.push({
      slideId,
      slideIndex,
      elementId: el.id,
      ...(ctx.rootGroupId ? { groupId: ctx.rootGroupId } : {}),
      elementType: el.type,
      lineCount: wrappedLines.length,
      containerBounds,
      inkBounds,
    });
  }

  return checkedCount;
}

/**
 * Inspects tight glyph-ink bounding boxes on slide presentations (including recursive `'group'` children)
 * to detect `'text-off-page'`, `'text-escapes-container'`, and `'text-overlaps-text'` with deterministic fingerprints.
 */
export function inspectSlideGlyphInkLint(
  deck: Partial<ISlideUnitData>,
  options: ISlideGlyphInkLintOptions = {}
): ISlideGlyphInkLintReport {
  const slideW = deck.slideSize?.widthPt ?? 960;
  const slideH = deck.slideSize?.heightPt ?? 540;
  const tolerance = options.tolerancePt ?? 0.75;
  const slides = deck.slides ?? {};
  const slideOrder = deck.slideOrder?.length ? deck.slideOrder : Object.keys(slides);

  const issues: ISlideGlyphInkIssue[] = [];
  const allInkBoxes: ISlideElementGlyphInkBox[] = [];
  const coveredPages: string[] = [];
  let slidesChecked = 0;
  let elementsChecked = 0;

  for (let idx = 0; idx < slideOrder.length; idx++) {
    const slideId = slideOrder[idx];
    if (options.slideId && slideId !== options.slideId) continue;
    const slide = slides[slideId];
    if (!slide || slide.hidden) continue;

    slidesChecked++;
    coveredPages.push(slideId);
    const orderedEls = (
      slide.elementOrder?.length ? slide.elementOrder : Object.keys(slide.elements ?? {})
    )
      .map((eid) => slide.elements?.[eid])
      .filter((e): e is ISlideElement => Boolean(e));

    const slideInkBoxes: ISlideElementGlyphInkBox[] = [];
    elementsChecked += collectSlideGlyphInkBoxesRecursive(
      orderedEls,
      slideId,
      idx,
      {
        offsetX: 0,
        offsetY: 0,
        scaleX: 1,
        scaleY: 1,
        groupRotationDeg: 0,
      },
      slideInkBoxes
    );

    for (const box of slideInkBoxes) {
      allInkBoxes.push(box);
      const { inkBounds: ink, containerBounds: cont } = box;

      // Rule 1: text-off-page
      if (
        ink.x < -tolerance ||
        ink.y < -tolerance ||
        ink.x + ink.width > slideW + tolerance ||
        ink.y + ink.height > slideH + tolerance
      ) {
        issues.push({
          rule: 'text-off-page',
          severity: 'error',
          slideId,
          slideIndex: idx,
          elementId: box.elementId,
          ...(box.groupId ? { groupId: box.groupId } : {}),
          fingerprint: `${slideId}:text-off-page:${box.elementId}`,
          message: `Glyph ink box (${ink.x}, ${ink.y}, ${ink.width}x${ink.height}pt) of element "${box.elementId}" extends outside slide "${slideId}" (${slideW}x${slideH}pt).`,
          inkBounds: ink,
          containerBounds: cont,
        });
      }

      // Rule 2: text-escapes-container
      const escapesLeft = ink.x < cont.x - tolerance;
      const escapesTop = ink.y < cont.y - tolerance;
      const escapesRight = ink.x + ink.width > cont.x + cont.width + tolerance;
      const escapesBottom = ink.y + ink.height > cont.y + cont.height + tolerance;
      if (escapesLeft || escapesTop || escapesRight || escapesBottom) {
        issues.push({
          rule: 'text-escapes-container',
          severity: 'warning',
          slideId,
          slideIndex: idx,
          elementId: box.elementId,
          ...(box.groupId ? { groupId: box.groupId } : {}),
          fingerprint: `${slideId}:text-escapes-container:${box.elementId}`,
          message: `Rendered glyph ink (${ink.width}x${ink.height}pt across ${box.lineCount} lines) overflows container box (${cont.width}x${cont.height}pt) on element "${box.elementId}".`,
          inkBounds: ink,
          containerBounds: cont,
        });
      }
    }

    // Rule 3: text-overlaps-text (pairwise tight glyph-ink intersection)
    const emittedPairs = new Set<string>();
    for (let i = 0; i < slideInkBoxes.length; i++) {
      const a = slideInkBoxes[i];
      for (let j = i + 1; j < slideInkBoxes.length; j++) {
        const b = slideInkBoxes[j];
        if (a.elementId === b.elementId) continue;

        const overlapX =
          Math.min(a.inkBounds.x + a.inkBounds.width, b.inkBounds.x + b.inkBounds.width) -
          Math.max(a.inkBounds.x, b.inkBounds.x);
        const overlapY =
          Math.min(a.inkBounds.y + a.inkBounds.height, b.inkBounds.y + b.inkBounds.height) -
          Math.max(a.inkBounds.y, b.inkBounds.y);

        if (overlapX > 1 && overlapY > 1) {
          const [id1, id2] = [a.elementId, b.elementId].sort();
          const fp = `${slideId}:text-overlaps-text:${id1}:${id2}`;
          if (emittedPairs.has(fp)) continue;
          emittedPairs.add(fp);

          issues.push({
            rule: 'text-overlaps-text',
            severity: 'error',
            slideId,
            slideIndex: idx,
            elementId: id1,
            otherElementId: id2,
            fingerprint: fp,
            message: `Glyph ink of "${id1}" and "${id2}" overlap on slide "${slideId}" by ${round2(
              overlapX
            )}x${round2(overlapY)}pt.`,
            inkBounds: id1 === a.elementId ? a.inkBounds : b.inkBounds,
            containerBounds: id1 === a.elementId ? a.containerBounds : b.containerBounds,
          });
        }
      }
    }
  }

  issues.sort((a, b) => a.fingerprint.localeCompare(b.fingerprint));

  const rulesCovered: SlideGlyphInkLintRule[] = [
    'text-off-page',
    'text-escapes-container',
    'text-overlaps-text',
  ];
  const reportSeed = `${coveredPages.join(',')}|${issues.map((i) => i.fingerprint).join(';')}`;
  let hash = 2166136261;
  for (let i = 0; i < reportSeed.length; i++) {
    hash ^= reportSeed.charCodeAt(i);
    hash = Math.imul(hash, 16777619) >>> 0;
  }
  const reportFingerprint = `slide-lint-${hash.toString(16).padStart(8, '0')}`;

  return {
    healthy: issues.length === 0,
    issueCount: issues.length,
    slidesChecked,
    elementsChecked,
    fingerprint: reportFingerprint,
    coverage: {
      pages: coveredPages,
      rules: rulesCovered,
    },
    issues,
    inkBoxes: allInkBoxes,
  };
}

// ============================================================================
// 3. Board Rendered Connector Route Lint (`inspectBoardConnectorRouteLint`)
// ============================================================================

export type BoardConnectorLintRule =
  | 'connector-crosses-element'
  | 'connector-intersection'
  | 'colliding-arrowheads'
  | 'conflicting-labels';

export interface IBoardConnectorLintIssue {
  rule: BoardConnectorLintRule;
  severity: 'error' | 'warning';
  connectorId: string;
  otherId: string;
  fingerprint: string;
  message: string;
  focusBounds: IScreenshotBounds;
}

export interface IBoardConnectorRouteLintOptions {
  focusPadding?: number;
}

export interface IBoardConnectorRouteLintReport {
  healthy: boolean;
  issueCount: number;
  connectorsChecked: number;
  issues: IBoardConnectorLintIssue[];
}

function buildPaddedFocusBounds(
  rawBox: IScreenshotBounds,
  padding = 48
): IScreenshotBounds {
  const minW = 140;
  const minH = 100;
  const paddedW = Math.max(minW, rawBox.width + padding * 2);
  const paddedH = Math.max(minH, rawBox.height + padding * 2);
  const cx = rawBox.x + rawBox.width / 2;
  const cy = rawBox.y + rawBox.height / 2;
  return {
    x: round2(cx - paddedW / 2),
    y: round2(cy - paddedH / 2),
    width: round2(paddedW),
    height: round2(paddedH),
  };
}

function pointInsideRectStrict(p: IBoardPoint, rect: IBoardRect, inset = 1.5): boolean {
  return (
    p.x > rect.x + inset &&
    p.x < rect.x + rect.width - inset &&
    p.y > rect.y + inset &&
    p.y < rect.y + rect.height - inset
  );
}

function segmentsProperIntersect(
  a1: IBoardPoint,
  a2: IBoardPoint,
  b1: IBoardPoint,
  b2: IBoardPoint
): IBoardPoint | null {
  const dax = a2.x - a1.x;
  const day = a2.y - a1.y;
  const dbx = b2.x - b1.x;
  const dby = b2.y - b1.y;

  const denom = dax * dby - day * dbx;
  if (Math.abs(denom) < 1e-6) {
    return null;
  }

  const dx = b1.x - a1.x;
  const dy = b1.y - a1.y;
  const t = (dx * dby - dy * dbx) / denom;
  const u = (dx * day - dy * dax) / denom;

  if (t >= 0 && t <= 1 && u >= 0 && u <= 1) {
    return {
      x: a1.x + t * dax,
      y: a1.y + t * day,
    };
  }
  return null;
}

function segmentCrossesInteriorAABB(
  p1: IBoardPoint,
  p2: IBoardPoint,
  box: IBoardRect,
  inset = 2
): boolean {
  if (box.width <= inset * 2 || box.height <= inset * 2) return false;
  const inner: IBoardRect = {
    x: box.x + inset,
    y: box.y + inset,
    width: box.width - inset * 2,
    height: box.height - inset * 2,
  };

  // Fast AABB reject
  const minX = Math.min(p1.x, p2.x);
  const maxX = Math.max(p1.x, p2.x);
  const minY = Math.min(p1.y, p2.y);
  const maxY = Math.max(p1.y, p2.y);
  if (
    maxX < inner.x ||
    minX > inner.x + inner.width ||
    maxY < inner.y ||
    minY > inner.y + inner.height
  ) {
    return false;
  }

  if (pointInsideRectStrict(p1, box, inset) || pointInsideRectStrict(p2, box, inset)) {
    return true;
  }

  const tl = { x: inner.x, y: inner.y };
  const tr = { x: inner.x + inner.width, y: inner.y };
  const br = { x: inner.x + inner.width, y: inner.y + inner.height };
  const bl = { x: inner.x, y: inner.y + inner.height };

  return Boolean(
    segmentsProperIntersect(p1, p2, tl, tr) ||
      segmentsProperIntersect(p1, p2, tr, br) ||
      segmentsProperIntersect(p1, p2, br, bl) ||
      segmentsProperIntersect(p1, p2, bl, tl)
  );
}

function rectsOverlapBy(a: IScreenshotBounds, b: IScreenshotBounds, minOverlap = 1.5): boolean {
  const ox = Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x);
  const oy = Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y);
  return ox > minOverlap && oy > minOverlap;
}

function unionRects(a: IScreenshotBounds, b: IScreenshotBounds): IScreenshotBounds {
  const minX = Math.min(a.x, b.x);
  const minY = Math.min(a.y, b.y);
  const maxX = Math.max(a.x + a.width, b.x + b.width);
  const maxY = Math.max(a.y + a.height, b.y + b.height);
  return {
    x: minX,
    y: minY,
    width: maxX - minX,
    height: maxY - minY,
  };
}

function normalizeAngleDeltaDeg(radA: number, radB: number): number {
  const degA = (((radA * 180) / Math.PI) % 360 + 360) % 360;
  const degB = (((radB * 180) / Math.PI) % 360 + 360) % 360;
  const diff = Math.abs(degA - degB);
  return Math.min(diff, 360 - diff);
}

/**
 * Inspects rendered board connector polylines (`computeBoardConnectorPath`) to detect:
 * - `'connector-crosses-element'`
 * - `'connector-intersection'`
 * - `'colliding-arrowheads'`
 * - `'conflicting-labels'`
 * returning deterministic fingerprints and `focusBounds` ready for `renderUnitScreenshotSvg('boards', board, { focusBounds })`.
 */
export function inspectBoardConnectorRouteLint(
  board: Partial<IBoardUnitData>,
  options: IBoardConnectorRouteLintOptions = {}
): IBoardConnectorRouteLintReport {
  const elements = board.elements ?? {};
  const pad = options.focusPadding ?? 48;
  const order = board.elementOrder?.length ? board.elementOrder : Object.keys(elements);

  const visibleObstacles: IBoardElement[] = [];
  const routedConnectors: Array<{
    connector: IBoardConnectorElement;
    points: IBoardPoint[];
    endAngleRad: number;
    bounds: IScreenshotBounds;
    labelBox?: IScreenshotBounds;
  }> = [];

  for (const eid of order) {
    const el = elements[eid];
    if (!el || el.hidden) continue;
    if (el.type === 'mindmap' && isMindmapNodeCollapsedHidden(el, elements)) continue;

    if (el.type === 'connector') {
      const conn = el as IBoardConnectorElement;
      const computed = computeBoardConnectorPath(conn, elements);
      if (computed.points.length < 2) continue;

      let labelBox: IScreenshotBounds | undefined;
      if (conn.label && conn.label.trim()) {
        const fs = (conn as unknown as { fontSize?: number }).fontSize ?? 12;
        const lw = Math.max(28, measureRunGlyphWidth(conn.label.trim(), fs, true) + 16);
        const lh = fs + 10;
        labelBox = {
          x: round2(computed.labelPosition.x - lw / 2),
          y: round2(computed.labelPosition.y - lh / 2),
          width: round2(lw),
          height: round2(lh),
        };
      }

      routedConnectors.push({
        connector: conn,
        points: computed.points,
        endAngleRad: computed.endAngleRad,
        bounds: computed.bounds,
        labelBox,
      });
    } else if (el.type !== 'frame' && el.type !== 'swimlane' && el.type !== 'ink') {
      visibleObstacles.push(el);
    }
  }

  const issues: IBoardConnectorLintIssue[] = [];
  const emittedFingerprints = new Set<string>();

  const pushIssue = (issue: IBoardConnectorLintIssue) => {
    if (emittedFingerprints.has(issue.fingerprint)) return;
    emittedFingerprints.add(issue.fingerprint);
    issues.push(issue);
  };

  // 1. connector-crosses-element & label-overlaps-element
  for (const rc of routedConnectors) {
    const { connector, points, labelBox } = rc;
    const fromId = connector.from?.elementId;
    const toId = connector.to?.elementId;

    for (const obs of visibleObstacles) {
      const obsRect: IScreenshotBounds = {
        x: obs.x,
        y: obs.y,
        width: obs.width,
        height: obs.height,
      };

      if (obs.id !== fromId && obs.id !== toId) {
        let crossed = false;
        for (let s = 0; s < points.length - 1; s++) {
          if (segmentCrossesInteriorAABB(points[s], points[s + 1], obsRect, 2)) {
            crossed = true;
            break;
          }
        }
        if (crossed) {
          pushIssue({
            rule: 'connector-crosses-element',
            severity: 'error',
            connectorId: connector.id,
            otherId: obs.id,
            fingerprint: `connector:${connector.id}:connector-crosses-element:${obs.id}`,
            message: `Routed connector "${connector.id}" crosses through unrelated board element "${obs.id}".`,
            focusBounds: buildPaddedFocusBounds(unionRects(rc.bounds, obsRect), pad),
          });
        }
      }

      if (labelBox && rectsOverlapBy(labelBox, obsRect, 2)) {
        pushIssue({
          rule: 'conflicting-labels',
          severity: 'warning',
          connectorId: connector.id,
          otherId: obs.id,
          fingerprint: `connector:${connector.id}:conflicting-labels:${obs.id}`,
          message: `Label "${connector.label}" on connector "${connector.id}" overlaps board element "${obs.id}".`,
          focusBounds: buildPaddedFocusBounds(unionRects(labelBox, obsRect), pad),
        });
      }
    }
  }

  // 2. Pairwise connector checks: connector-intersection, colliding-arrowheads, conflicting-labels
  for (let i = 0; i < routedConnectors.length; i++) {
    const a = routedConnectors[i];
    const aStart = a.points[0];
    const aEnd = a.points[a.points.length - 1];

    for (let j = i + 1; j < routedConnectors.length; j++) {
      const b = routedConnectors[j];
      const bStart = b.points[0];
      const bEnd = b.points[b.points.length - 1];
      const [id1, id2] = [a.connector.id, b.connector.id].sort();

      // 2a. Segment crossings (ignoring shared port endpoints within 3px)
      let crossingPt: IBoardPoint | null = null;
      for (let sa = 0; sa < a.points.length - 1 && !crossingPt; sa++) {
        for (let sb = 0; sb < b.points.length - 1; sb++) {
          const hit = segmentsProperIntersect(
            a.points[sa],
            a.points[sa + 1],
            b.points[sb],
            b.points[sb + 1]
          );
          if (!hit) continue;
          const nearSharedStart =
            Math.hypot(hit.x - aStart.x, hit.y - aStart.y) <= 3 &&
            Math.hypot(hit.x - bStart.x, hit.y - bStart.y) <= 3;
          const nearSharedEnd =
            Math.hypot(hit.x - aEnd.x, hit.y - aEnd.y) <= 3 &&
            Math.hypot(hit.x - bEnd.x, hit.y - bEnd.y) <= 3;
          const nearStartToEnd =
            (Math.hypot(hit.x - aStart.x, hit.y - aStart.y) <= 3 &&
              Math.hypot(hit.x - bEnd.x, hit.y - bEnd.y) <= 3) ||
            (Math.hypot(hit.x - aEnd.x, hit.y - aEnd.y) <= 3 &&
              Math.hypot(hit.x - bStart.x, hit.y - bStart.y) <= 3);

          if (!nearSharedStart && !nearSharedEnd && !nearStartToEnd) {
            crossingPt = hit;
            break;
          }
        }
      }

      if (crossingPt) {
        pushIssue({
          rule: 'connector-intersection',
          severity: 'warning',
          connectorId: id1,
          otherId: id2,
          fingerprint: `connector:${id1}:connector-intersection:${id2}`,
          message: `Connectors "${id1}" and "${id2}" intersect at (${round2(
            crossingPt.x
          )}, ${round2(crossingPt.y)}).`,
          focusBounds: buildPaddedFocusBounds(
            { x: crossingPt.x - 16, y: crossingPt.y - 16, width: 32, height: 32 },
            pad
          ),
        });
      }

      // 2b. Colliding arrowheads (< 10px endpoint distance + < 28deg approach angle difference)
      const hasArrowA = (a.connector.endMarker ?? 'arrow') !== 'none';
      const hasArrowB = (b.connector.endMarker ?? 'arrow') !== 'none';
      if (hasArrowA || hasArrowB) {
        const endDist = Math.hypot(aEnd.x - bEnd.x, aEnd.y - bEnd.y);
        const angleDiffDeg = normalizeAngleDeltaDeg(a.endAngleRad, b.endAngleRad);
        if (endDist < 10 && angleDiffDeg < 28) {
          pushIssue({
            rule: 'colliding-arrowheads',
            severity: 'warning',
            connectorId: id1,
            otherId: id2,
            fingerprint: `connector:${id1}:colliding-arrowheads:${id2}`,
            message: `Connectors "${id1}" and "${id2}" have colliding arrowheads (${round2(
              endDist
            )}px apart, ${round2(angleDiffDeg)}° angle delta).`,
            focusBounds: buildPaddedFocusBounds(
              {
                x: Math.min(aEnd.x, bEnd.x) - 12,
                y: Math.min(aEnd.y, bEnd.y) - 12,
                width: Math.abs(aEnd.x - bEnd.x) + 24,
                height: Math.abs(aEnd.y - bEnd.y) + 24,
              },
              pad
            ),
          });
        }
      }

      // 2c. Conflictingconnector labels
      if (a.labelBox && b.labelBox && rectsOverlapBy(a.labelBox, b.labelBox, 1.5)) {
        pushIssue({
          rule: 'conflicting-labels',
          severity: 'warning',
          connectorId: id1,
          otherId: id2,
          fingerprint: `connector:${id1}:conflicting-labels:${id2}`,
          message: `Midpoint labels on connectors "${id1}" ("${a.connector.label}") and "${id2}" ("${b.connector.label}") overlap.`,
          focusBounds: buildPaddedFocusBounds(unionRects(a.labelBox, b.labelBox), pad),
        });
      }
    }
  }

  issues.sort((a, b) => a.fingerprint.localeCompare(b.fingerprint));

  return {
    healthy: issues.length === 0,
    issueCount: issues.length,
    connectorsChecked: routedConnectors.length,
    issues,
  };
}
