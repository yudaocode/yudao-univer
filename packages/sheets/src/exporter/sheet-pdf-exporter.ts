import type {
  ICellData,
  IStyleData,
  IWorkbookData,
  IWorksheetData,
  Nullable,
} from '@univerjs/core';
import type {
  ISheetPhysicalPageSlice,
  ISheetPrintConfig,
  SheetPrintPaperPreset,
} from '../types/sheet-report';
import {
  compileWorkbookWithDataset,
  evaluateBasicSheetFormulas,
  parseA1Range,
} from '../utils/sheet-dataset-engine';
import {
  evaluatePageScopedExpressionsOnPages,
  rowHasPageScopedExpression,
} from '../utils/sheet-page-and-conditions';
import { formatCnMoney, getCellYudaoMeta } from '../utils/sheet-pro-analytics';

export interface ISheetPdfExportOptions {
  data?: Record<string, unknown>;
  sheetId?: string;
  printConfig?: Partial<ISheetPrintConfig>;
  paperOrientation?: SheetPrintPaperPreset;
  repeatHeaderRow?: number | null;
  watermarkText?: string;
  headerTitle?: string;
  showGridlines?: boolean;
}

function getPaperDimensionsPt(preset: SheetPrintPaperPreset): { width: number; height: number } {
  switch (preset) {
    case 'A4_PORTRAIT':
      return { width: 595.28, height: 841.89 };
    case 'A3_LANDSCAPE':
      return { width: 1190.55, height: 841.89 };
    case 'INVOICE_240_140':
      return { width: 680.31, height: 396.85 };
    case 'INVOICE_240_93':
      return { width: 680.31, height: 263.62 };
    case 'A4_LANDSCAPE':
    default:
      return { width: 841.89, height: 595.28 };
  }
}

function parseHexToRgb01(hex?: Nullable<string>): [number, number, number] | null {
  if (!hex) return null;
  const clean = hex.trim().replace(/^#/, '');
  let r = 0;
  let g = 0;
  let b = 0;
  if (/^[0-9a-fA-F]{6}$/.test(clean)) {
    r = parseInt(clean.slice(0, 2), 16);
    g = parseInt(clean.slice(2, 4), 16);
    b = parseInt(clean.slice(4, 6), 16);
  } else if (/^[0-9a-fA-F]{8}$/.test(clean)) {
    r = parseInt(clean.slice(2, 4), 16);
    g = parseInt(clean.slice(4, 6), 16);
    b = parseInt(clean.slice(6, 8), 16);
  } else if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    r = parseInt(clean[0] + clean[0], 16);
    g = parseInt(clean[1] + clean[1], 16);
    b = parseInt(clean[2] + clean[2], 16);
  } else {
    return null;
  }
  return [
    Math.round((r / 255) * 1000) / 1000,
    Math.round((g / 255) * 1000) / 1000,
    Math.round((b / 255) * 1000) / 1000,
  ];
}

function isPurePrintableAscii(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code < 0x20 || code > 0x7e) return false;
  }
  return true;
}

function escapePdfAsciiLiteral(text: string): string {
  return text
    .replace(/\\/g, '\\\\')
    .replace(/\(/g, '\\(')
    .replace(/\)/g, '\\)')
    .replace(/\r/g, '\\r')
    .replace(/\n/g, '\\n');
}

function encodeUtf16BeBomHex(text: string): string {
  let hex = 'FEFF';
  for (let i = 0; i < text.length; i++) {
    hex += text.charCodeAt(i).toString(16).toUpperCase().padStart(4, '0');
  }
  return `<${hex}>`;
}

function estimateTextWidthPt(text: string, fontSize: number): number {
  let width = 0;
  for (let i = 0; i < text.length; i++) {
    width += text.charCodeAt(i) > 0x7f ? fontSize : fontSize * 0.54;
  }
  return width;
}

function truncateTextToWidth(text: string, maxWidthPt: number, fontSize: number): string {
  if (!text || maxWidthPt <= 4) return '';
  if (estimateTextWidthPt(text, fontSize) <= maxWidthPt) return text;
  let acc = 0;
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const w = text.charCodeAt(i) > 0x7f ? fontSize : fontSize * 0.54;
    if (acc + w > maxWidthPt - fontSize * 0.6) {
      return `${out}..`;
    }
    out += text[i];
    acc += w;
  }
  return out;
}

function buildTextOp(
  text: string,
  x: number,
  y: number,
  fontSize: number,
  rgb: [number, number, number]
): string {
  if (!text) return '';
  const colorStr = `${rgb[0]} ${rgb[1]} ${rgb[2]} rg`;
  if (isPurePrintableAscii(text)) {
    return `BT /F1 ${fontSize.toFixed(1)} Tf ${colorStr} 1 0 0 1 ${x.toFixed(2)} ${y.toFixed(2)} Tm (${escapePdfAsciiLiteral(text)}) Tj ET`;
  }
  return `BT /F2 ${fontSize.toFixed(1)} Tf ${colorStr} 1 0 0 1 ${x.toFixed(2)} ${y.toFixed(2)} Tm ${encodeUtf16BeBomHex(text)} Tj ET`;
}

function resolveStyle(
  cell: Nullable<ICellData>,
  stylesMap: Record<string, Nullable<IStyleData>>
): Nullable<IStyleData> {
  if (!cell?.s) return null;
  if (typeof cell.s === 'string') return stylesMap[cell.s] ?? null;
  return cell.s;
}

/**
 * 100% zero-dependency pure-TS PDF 1.4 vector workbook exporter.
 * Supports multi-page A4/A3/240x140mm layouts, vector gridlines & borders, RGB fills,
 * merged cells, Chinese diagonal split headers, rotated watermarks, repeating header rows,
 * and selectable ASCII (`/Helvetica`) + Chinese CJK (`Type0 /STSong-Light /UniGB-UTF16-H`) text.
 */
export function exportWorkbookToPdfBytes(
  rawSnapshot: IWorkbookData,
  options?: ISheetPdfExportOptions
): Uint8Array {
  const snapshot = options?.data
    ? compileWorkbookWithDataset(rawSnapshot, options.data)
    : rawSnapshot;

  const pCfg = options?.printConfig ?? {};
  const preset: SheetPrintPaperPreset =
    options?.paperOrientation ?? pCfg.paperOrientation ?? 'A4_LANDSCAPE';
  const repeatHeaderRow =
    options?.repeatHeaderRow !== undefined
      ? options.repeatHeaderRow
      : (pCfg.repeatHeaderRow ?? null);
  const watermarkText = options?.watermarkText ?? pCfg.watermarkText ?? '';
  const headerTitle = options?.headerTitle ?? pCfg.headerTitle ?? (snapshot.name || '');
  const showGridlines = options?.showGridlines ?? pCfg.showGridlines ?? true;
  const showPageFooter = pCfg.showPageFooter ?? true;
  const shouldShowPageNumbers = pCfg.showPageNumbers ?? showPageFooter;
  const pageNumberAlign = pCfg.pageNumberAlign ?? 'right';
  const pageNumberStartPage = Math.max(1, Math.floor(pCfg.pageNumberStartPage ?? 1));
  const startPageNum = pCfg.startPageNumber ?? 1;
  const trimBlank = pCfg.trimBlank ?? true;
  const scaleMode = pCfg.scaleMode ?? 'all';
  const currentPageIndex = Math.max(1, Math.floor(pCfg.currentPageIndex ?? 1));
  const repeatFooterRows = Math.max(0, Math.floor(pCfg.repeatFooterRows ?? 0));
  const pinFooterRow = pCfg.pinFooterRow ?? null;
  const pinFooterToBottom = Boolean(pCfg.pinFooterToBottom);
  const pageBreakAfterGroup = Boolean(pCfg.pageBreakAfterGroup);

  const { width: pageW, height: pageH } = getPaperDimensionsPt(preset);
  const marginX = 28;
  const marginTop = headerTitle ? 40 : 28;
  const marginBottom = shouldShowPageNumbers || showPageFooter ? 32 : 24;
  const usableW = Math.max(100, pageW - marginX * 2);
  const usableH = Math.max(80, pageH - marginTop - marginBottom);

  const sheetIds = options?.sheetId
    ? [options.sheetId]
    : snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {});

  const stylesMap = snapshot.styles ?? {};
  const allPageStreams: string[] = [];

  for (const sid of sheetIds) {
    const sheet: Partial<IWorksheetData> | undefined = snapshot.sheets?.[sid];
    if (!sheet) continue;
    const cells = sheet.cellData ?? {};
    const merges = sheet.mergeData ?? [];
    evaluateBasicSheetFormulas(cells, undefined, merges);

    const rowNums = Object.keys(cells)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);

    let maxR = rowNums.length > 0 ? rowNums[rowNums.length - 1] : 0;
    let maxC = 0;
    for (const r of rowNums) {
      for (const ck of Object.keys(cells[r] ?? {}).map(Number)) {
        if (!Number.isNaN(ck) && ck > maxC) maxC = ck;
      }
    }
    for (const m of merges) {
      if (m.endRow > maxR) maxR = m.endRow;
      if (m.endColumn > maxC) maxC = m.endColumn;
    }

    if (trimBlank) {
      while (maxR > 0) {
        const hasVal = Object.values(cells[maxR] ?? {}).some(
          (c) =>
            (c?.v != null && String(c.v).trim() !== '') ||
            Boolean(c?.f) ||
            Boolean(getCellYudaoMeta(c)?.diagonal) ||
            Boolean(getCellYudaoMeta(c)?.sparkline) ||
            Boolean(c?.s)
        );
        if (hasVal) break;
        maxR--;
      }
    }

    // Raw natural column widths & row heights
    const rawColWidths: number[] = [];
    for (let c = 0; c <= maxC; c++) {
      rawColWidths.push(Math.max(28, (sheet.columnData?.[c]?.w ?? 96) * 0.75));
    }
    const rawTotalW = rawColWidths.reduce((a, b) => a + b, 0) || usableW;

    const getNaturalRowHeightPt = (r: number): number =>
      Math.max(15, Math.min(180, (sheet.rowData?.[r]?.h ?? 24) * 0.75));

    const repeatMaxIdx =
      repeatHeaderRow != null && repeatHeaderRow >= 1
        ? Math.min(maxR, repeatHeaderRow - 1)
        : -1;

    const headerRowIndices: number[] = [];
    for (let r = 0; r <= repeatMaxIdx; r++) {
      if (sheet.rowData?.[r]?.hd === 1) continue;
      headerRowIndices.push(r);
    }

    const nonHeaderVisibleRows: number[] = [];
    for (let r = repeatMaxIdx + 1; r <= maxR; r++) {
      if (sheet.rowData?.[r]?.hd === 1) continue;
      nonHeaderVisibleRows.push(r);
    }

    // Extract repeated/pinned tail footer rows (`repeatFooterRows`, `pinFooterRow`, or trailing `=PAGE*` summary rows)
    let footerRowIndices: number[] = [];
    let bodyRowIndices: number[] = nonHeaderVisibleRows;
    if (repeatFooterRows > 0 && nonHeaderVisibleRows.length > repeatFooterRows) {
      footerRowIndices = nonHeaderVisibleRows.slice(-repeatFooterRows);
      bodyRowIndices = nonHeaderVisibleRows.slice(0, nonHeaderVisibleRows.length - repeatFooterRows);
    } else if (pinFooterRow != null && pinFooterRow >= 1) {
      const fStart0 = pinFooterRow - 1;
      footerRowIndices = nonHeaderVisibleRows.filter((r) => r >= fStart0);
      bodyRowIndices = nonHeaderVisibleRows.filter((r) => r < fStart0);
    } else {
      let trailingPageCount = 0;
      for (let i = nonHeaderVisibleRows.length - 1; i >= 0; i--) {
        if (rowHasPageScopedExpression(cells[nonHeaderVisibleRows[i]])) {
          trailingPageCount++;
        } else {
          break;
        }
      }
      if (trailingPageCount > 0 && trailingPageCount < nonHeaderVisibleRows.length) {
        footerRowIndices = nonHeaderVisibleRows.slice(-trailingPageCount);
        bodyRowIndices = nonHeaderVisibleRows.slice(0, nonHeaderVisibleRows.length - trailingPageCount);
      }
    }

    // Determine row & column scaling per `scaleMode`
    const allVisibleRows = [...headerRowIndices, ...bodyRowIndices, ...footerRowIndices];
    const rawTotalAllRowsH = allVisibleRows.reduce((s, r) => s + getNaturalRowHeightPt(r), 0) || usableH;

    let colScale = 1;
    let rowScale = 1;
    let colBands: number[][] = [];

    if (scaleMode === 'fitSinglePage') {
      colScale = rawTotalW > usableW ? usableW / rawTotalW : 1;
      rowScale = rawTotalAllRowsH > usableH ? usableH / rawTotalAllRowsH : 1;
      colBands = [Array.from({ length: maxC + 1 }, (_, c) => c)];
    } else if (scaleMode === 'fitWidth' || scaleMode === 'currentPage') {
      colScale = rawTotalW > usableW ? usableW / rawTotalW : 1;
      rowScale = 1;
      colBands = [Array.from({ length: maxC + 1 }, (_, c) => c)];
    } else {
      // `scaleMode === 'all'`: preserve 100% column width and split horizontally across column bands if wider than usableW
      colScale = 1;
      rowScale = 1;
      if (rawTotalW <= usableW) {
        colBands = [Array.from({ length: maxC + 1 }, (_, c) => c)];
      } else {
        let curBand: number[] = [];
        let curBandW = 0;
        for (let c = 0; c <= maxC; c++) {
          const cw = Math.min(usableW, rawColWidths[c]);
          if (curBand.length > 0 && curBandW + cw > usableW) {
            colBands.push(curBand);
            curBand = [c];
            curBandW = cw;
          } else {
            curBand.push(c);
            curBandW += cw;
          }
        }
        if (curBand.length > 0) colBands.push(curBand);
      }
    }

    const getRowHeightPt = (r: number): number => getNaturalRowHeightPt(r) * rowScale;

    const headerHeightTotal = headerRowIndices.reduce((s, r) => s + getRowHeightPt(r), 0);
    const effectiveHeaderRows =
      scaleMode === 'fitSinglePage' || headerHeightTotal < usableH * 0.45 ? headerRowIndices : [];
    const effectiveHeaderH = effectiveHeaderRows.length > 0 ? headerHeightTotal : 0;

    const footerHeightTotal = footerRowIndices.reduce((s, r) => s + getRowHeightPt(r), 0);
    const effectiveFooterRows =
      scaleMode === 'fitSinglePage' || footerHeightTotal < usableH * 0.45 ? footerRowIndices : [];
    const effectiveFooterH = effectiveFooterRows.length > 0 ? footerHeightTotal : 0;

    let allBodyRows =
      effectiveHeaderRows.length === 0 && headerRowIndices.length > 0
        ? [...headerRowIndices, ...bodyRowIndices]
        : [...bodyRowIndices];
    if (effectiveFooterRows.length === 0 && footerRowIndices.length > 0) {
      allBodyRows = [...allBodyRows, ...footerRowIndices];
    }

    // Identify top-level vertical group end rows for `pageBreakAfterGroup`
    const groupEndRows = new Set<number>();
    if (pageBreakAfterGroup) {
      for (const r of allBodyRows) {
        if ((sheet.rowData?.[r] as Record<string, unknown> | undefined)?.yudaoGroupEnd === true) {
          groupEndRows.add(r);
        }
      }
      if (groupEndRows.size === 0 && merges.length > 0) {
        const vertMerges = merges.filter((m) => m.startColumn === m.endColumn && m.endRow > m.startRow);
        if (vertMerges.length > 0) {
          const topGroupCol = Math.min(...vertMerges.map((m) => m.startColumn));
          for (const vm of vertMerges) {
            if (vm.startColumn !== topGroupCol) continue;
            const nextRowFirstCell = cells[vm.endRow + 1]?.[topGroupCol];
            const hasSubRow =
              (nextRowFirstCell?.custom as Record<string, unknown> | undefined)?.yudaoSubtotalRow === true;
            groupEndRows.add(hasSubRow ? vm.endRow + 1 : vm.endRow);
          }
        }
      }
    }

    // Paginate body rows into vertical slices
    const rowPages: number[][] = [];
    if (scaleMode === 'fitSinglePage') {
      rowPages.push(allBodyRows);
    } else if (allBodyRows.length === 0) {
      rowPages.push([]);
    } else {
      const maxBodyAndHeaderH = Math.max(24, usableH - effectiveFooterH);
      let curPageRows: number[] = [];
      let curH = effectiveHeaderH;
      allBodyRows.forEach((r, idx) => {
        const rowMetaObj = (sheet.rowData?.[r] ?? {}) as Record<string, unknown>;
        if (rowMetaObj.yudaoPageBreakBefore === true && curPageRows.length > 0) {
          rowPages.push(curPageRows);
          curPageRows = [];
          curH = effectiveHeaderH;
        }
        const rh = getRowHeightPt(r);
        if (curPageRows.length > 0 && curH + rh > maxBodyAndHeaderH) {
          rowPages.push(curPageRows);
          curPageRows = [r];
          curH = effectiveHeaderH + rh;
        } else {
          curPageRows.push(r);
          curH += rh;
        }
        const forceBreakAfter =
          rowMetaObj.yudaoPageBreakAfter === true ||
          (pageBreakAfterGroup && groupEndRows.has(r));
        if (forceBreakAfter && idx < allBodyRows.length - 1) {
          rowPages.push(curPageRows);
          curPageRows = [];
          curH = effectiveHeaderH;
        }
      });
      if (curPageRows.length > 0) {
        rowPages.push(curPageRows);
      }
    }

    const fontScale = Math.min(1, Math.max(0.45, Math.min(colScale, rowScale)));

    // Pre-evaluate physical page-scoped formulas (`=PAGESUM`, `=PAGEAVG`, `=PAGECOUNT`, `=PAGEMAX`, `=PAGEMIN`, `=PAGENUM`, `=PAGETOTAL`, `=PAGEROWS`) per physical page
    const rawPhysicalSlices: Array<{
      bodySlice: number[];
      colBand: number[];
      slice: ISheetPhysicalPageSlice;
    }> = [];
    const sheetPhysicalTotal = Math.max(1, rowPages.length * colBands.length);
    for (const bodySlice of rowPages) {
      for (const colBand of colBands) {
        const physPageIdx1 = rawPhysicalSlices.length + 1;
        rawPhysicalSlices.push({
          bodySlice,
          colBand,
          slice: {
            sheet,
            bodyRows: bodySlice,
            headerRows: effectiveHeaderRows,
            footerRows: effectiveFooterRows,
            pageNumber: physPageIdx1,
            totalPages: sheetPhysicalTotal,
          },
        });
      }
    }
    const evaluatedSlices = evaluatePageScopedExpressionsOnPages(
      rawPhysicalSlices.map((item) => item.slice)
    );

    for (let pSlot = 0; pSlot < rawPhysicalSlices.length; pSlot++) {
      const { bodySlice, colBand } = rawPhysicalSlices[pSlot];
      const pageCells = evaluatedSlices[pSlot]?.sheet.cellData ?? cells;
      {
        const bandMinCol = colBand[0] ?? 0;
        const bandMaxCol = colBand[colBand.length - 1] ?? 0;
        const colWidthsMap = new Map<number, number>();
        const colLeftMap = new Map<number, number>();
        let accX = marginX;
        for (const c of colBand) {
          const cw = Math.min(usableW, rawColWidths[c] * colScale);
          colWidthsMap.set(c, cw);
          colLeftMap.set(c, accX);
          accX += cw;
        }

        const topAndBodyRows = [...effectiveHeaderRows, ...bodySlice];
        const pageRows = [...topAndBodyRows, ...effectiveFooterRows];
        const rowPosMap = new Map<number, { topPdf: number; height: number }>();
        let curTopFromTop = marginTop;
        for (const r of topAndBodyRows) {
          const rh = getRowHeightPt(r);
          const topPdf = pageH - curTopFromTop;
          rowPosMap.set(r, { topPdf, height: rh });
          curTopFromTop += rh;
        }

        if (effectiveFooterRows.length > 0) {
          let footerTopFromTop =
            pinFooterToBottom && scaleMode !== 'fitSinglePage'
              ? Math.max(curTopFromTop, pageH - marginBottom - effectiveFooterH)
              : curTopFromTop;
          for (const fr of effectiveFooterRows) {
            const rh = getRowHeightPt(fr);
            const topPdf = pageH - footerTopFromTop;
            rowPosMap.set(fr, { topPdf, height: rh });
            footerTopFromTop += rh;
          }
        }

        const ops: string[] = [];

        // Optional header title banner above table
        if (headerTitle) {
          ops.push(
            buildTextOp(
              `${headerTitle}${sheet.name ? ` · ${sheet.name}` : ''}`,
              marginX,
              pageH - 24,
              10,
              [0.2, 0.25, 0.33]
            )
          );
        }

        // Track covered merged cells within this page & column band (keeping header/body/footer groups separate)
        const coveredOnPage = new Set<string>();
        const masterSpanOnPage = new Map<string, { width: number; height: number }>();

        for (const sectionRows of [effectiveHeaderRows, bodySlice, effectiveFooterRows]) {
          if (sectionRows.length === 0) continue;
          for (const m of merges) {
            if (m.endColumn < bandMinCol || m.startColumn > bandMaxCol) continue;
            const visibleRowsInMerge = sectionRows.filter((r) => r >= m.startRow && r <= m.endRow);
            if (visibleRowsInMerge.length === 0) continue;
            const firstVisRow = visibleRowsInMerge[0];
            const firstVisCol = Math.max(bandMinCol, m.startColumn);
            const lastVisCol = Math.min(bandMaxCol, m.endColumn);
            let spanW = 0;
            for (let cc = firstVisCol; cc <= lastVisCol; cc++) {
              spanW += colWidthsMap.get(cc) ?? 0;
            }
            const spanH = visibleRowsInMerge.reduce(
              (sum, rr) => sum + (rowPosMap.get(rr)?.height ?? 0),
              0
            );
            masterSpanOnPage.set(`${firstVisRow}_${firstVisCol}`, {
              width: spanW,
              height: spanH,
            });
            for (const rr of visibleRowsInMerge) {
              for (let cc = firstVisCol; cc <= lastVisCol; cc++) {
                if (rr !== firstVisRow || cc !== firstVisCol) {
                  coveredOnPage.add(`${rr}_${cc}`);
                }
              }
            }
          }
        }

        // Render cells on this page
        for (const r of pageRows) {
          const rPos = rowPosMap.get(r)!;
          for (const c of colBand) {
            const cellKey = `${r}_${c}`;
            if (coveredOnPage.has(cellKey)) continue;

            const span = masterSpanOnPage.get(cellKey);
            const x = colLeftMap.get(c) ?? marginX;
            const w = span ? span.width : (colWidthsMap.get(c) ?? 60);
            const h = span ? span.height : rPos.height;
            const topY = rPos.topPdf;
            const bottomY = topY - h;

            // Resolve master cell if merged across page/band break
            let cell = pageCells[r]?.[c];
            if (!cell) {
              const hitM = merges.find(
                (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
              );
              if (hitM) cell = pageCells[hitM.startRow]?.[hitM.startColumn];
            }

            const st = resolveStyle(cell, stylesMap);
            const meta = getCellYudaoMeta(cell);

            // 1. Background fill
            const bgRgb = parseHexToRgb01(st?.bg?.rgb);
            if (bgRgb) {
              ops.push(
                `q ${bgRgb[0]} ${bgRgb[1]} ${bgRgb[2]} rg ${x.toFixed(2)} ${bottomY.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re f Q`
              );
            }

            // 2. Vector cell borders / gridlines
            const hasCustomBorder = Boolean(st?.bd?.t || st?.bd?.b || st?.bd?.l || st?.bd?.r);
            if (hasCustomBorder) {
              const drawEdge = (
                edge: Nullable<{ s?: number; cl?: { rgb?: Nullable<string> } }>,
                x1: number,
                y1: number,
                x2: number,
                y2: number
              ) => {
                if (!edge || edge.s === 0) return;
                const eRgb = parseHexToRgb01(edge.cl?.rgb) ?? [0.25, 0.3, 0.38];
                const lw = edge.s && edge.s >= 8 ? 1.3 : 0.65;
                ops.push(
                  `q ${lw} w ${eRgb[0]} ${eRgb[1]} ${eRgb[2]} RG ${x1.toFixed(2)} ${y1.toFixed(2)} m ${x2.toFixed(2)} ${y2.toFixed(2)} l S Q`
                );
              };
              drawEdge(st?.bd?.t, x, topY, x + w, topY);
              drawEdge(st?.bd?.b, x, bottomY, x + w, bottomY);
              drawEdge(st?.bd?.l, x, bottomY, x, topY);
              drawEdge(st?.bd?.r, x + w, bottomY, x + w, topY);
            } else if (showGridlines) {
              ops.push(
                `q 0.45 w 0.85 0.88 0.92 RG ${x.toFixed(2)} ${bottomY.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re S Q`
              );
            }

            const fgRgb = parseHexToRgb01(st?.cl?.rgb) ?? [0.06, 0.09, 0.16];
            const baseFontSize = Math.max(7, Math.min(14, (st?.fs ?? 9.5) * 0.92));
            const fontSize = Math.max(4.5, baseFontSize * fontScale);

            // 3. Diagonal header vector lines + split labels
            if (meta?.diagonal) {
              const parts = meta.diagonal.text.split('|').map((s) => s.trim());
              if (meta.diagonal.type === 'double' || parts.length >= 3) {
                ops.push(
                  `q 0.7 w 0.39 0.45 0.55 RG ${x.toFixed(2)} ${topY.toFixed(2)} m ${(x + w).toFixed(2)} ${(topY - h * 0.55).toFixed(2)} l ${x.toFixed(2)} ${topY.toFixed(2)} m ${(x + w * 0.55).toFixed(2)} ${bottomY.toFixed(2)} l S Q`
                );
                const subFs = Math.max(4.5, fontSize - 1.5);
                if (parts[2]) {
                  const tw = estimateTextWidthPt(parts[2], subFs);
                  ops.push(
                    buildTextOp(parts[2], Math.max(x + 2, x + w - tw - 3), topY - subFs - 2, subFs, fgRgb)
                  );
                }
                if (parts[1]) {
                  const tw = estimateTextWidthPt(parts[1], subFs);
                  ops.push(
                    buildTextOp(parts[1], Math.max(x + 2, x + w - tw - 3), bottomY + 3, subFs, fgRgb)
                  );
                }
                if (parts[0]) {
                  ops.push(buildTextOp(parts[0], x + 3, bottomY + 3, subFs, fgRgb));
                }
              } else {
                ops.push(
                  `q 0.7 w 0.39 0.45 0.55 RG ${x.toFixed(2)} ${topY.toFixed(2)} m ${(x + w).toFixed(2)} ${bottomY.toFixed(2)} l S Q`
                );
                const subFs = Math.max(4.5, fontSize - 1);
                if (parts[1]) {
                  const tw = estimateTextWidthPt(parts[1], subFs);
                  ops.push(
                    buildTextOp(parts[1], Math.max(x + 2, x + w - tw - 3), topY - subFs - 2, subFs, fgRgb)
                  );
                }
                if (parts[0]) {
                  ops.push(buildTextOp(parts[0], x + 3, bottomY + 3, subFs, fgRgb));
                }
              }
              continue;
            }

            // 3b. Vector Sparklines (`line`, `bar`, `winLoss`) + High/Low/First/Last point markers
            if (meta?.sparkline) {
              const spark = meta.sparkline;
              const sRng = parseA1Range(spark.dataRange);
              if (sRng) {
                const sVals: number[] = [];
                for (let sr = sRng.startRow; sr <= sRng.endRow; sr++) {
                  for (let sc = sRng.startColumn; sc <= sRng.endColumn; sc++) {
                    const n = Number(cells[sr]?.[sc]?.v ?? 0);
                    sVals.push(Number.isFinite(n) ? n : 0);
                  }
                }
                if (sVals.length > 0) {
                  const posRgb = parseHexToRgb01(spark.color || '#2C53F1') ?? [0.173, 0.325, 0.945];
                  const negRgb = parseHexToRgb01(spark.negativeColor || '#7D8698') ?? [0.49, 0.525, 0.596];
                  const accentRgb: [number, number, number] = [0.106, 0.11, 0.122]; // #1B1C1F
                  const maxSV = Math.max(...sVals);
                  const minSV = Math.min(...sVals);
                  const highIdx = sVals.indexOf(maxSV);
                  const lowIdx = sVals.indexOf(minSV);
                  const padX = Math.min(4, w * 0.08);
                  const padY = Math.min(3, h * 0.14);
                  const innerW = Math.max(8, w - padX * 2);
                  const innerH = Math.max(6, h - padY * 2);
                  const midY = bottomY + h / 2;

                  const isMarkerIdx = (idx: number) =>
                    (spark.showHighPoint && idx === highIdx) ||
                    (spark.showLowPoint && idx === lowIdx) ||
                    (spark.showFirstPoint && idx === 0) ||
                    (spark.showLastPoint && idx === sVals.length - 1);

                  if (spark.type === 'winLoss' || spark.type === 'winloss') {
                    // Baseline
                    ops.push(
                      `q 0.45 w 0.89 0.90 0.92 RG ${(x + padX).toFixed(2)} ${midY.toFixed(2)} m ${(x + padX + innerW).toFixed(2)} ${midY.toFixed(2)} l S Q`
                    );
                    const slotW = innerW / sVals.length;
                    const barW = Math.max(1.5, slotW * 0.72);
                    const blockH = Math.max(2, innerH * 0.38);
                    sVals.forEach((sv, idx) => {
                      if (sv === 0) return;
                      const bx = x + padX + idx * slotW + (slotW - barW) / 2;
                      const by = sv > 0 ? midY + 0.8 : midY - blockH - 0.8;
                      const fillRgb = isMarkerIdx(idx) ? accentRgb : sv > 0 ? posRgb : negRgb;
                      ops.push(
                        `q ${fillRgb[0]} ${fillRgb[1]} ${fillRgb[2]} rg ${bx.toFixed(2)} ${by.toFixed(2)} ${barW.toFixed(2)} ${blockH.toFixed(2)} re f Q`
                      );
                    });
                  } else if (spark.type === 'bar') {
                    const bMin = Math.min(0, minSV);
                    const bMax = Math.max(1, maxSV);
                    const bSpan = bMax - bMin || 1;
                    const zeroY = bottomY + padY + ((0 - bMin) / bSpan) * innerH;
                    const slotW = innerW / sVals.length;
                    const barW = Math.max(1.5, slotW * 0.72);
                    sVals.forEach((sv, idx) => {
                      const bx = x + padX + idx * slotW + (slotW - barW) / 2;
                      const valY = bottomY + padY + ((sv - bMin) / bSpan) * innerH;
                      const by = Math.min(zeroY, valY);
                      const bh = Math.max(1.2, Math.abs(valY - zeroY));
                      const fillRgb = isMarkerIdx(idx) ? accentRgb : sv >= 0 ? posRgb : negRgb;
                      ops.push(
                        `q ${fillRgb[0]} ${fillRgb[1]} ${fillRgb[2]} rg ${bx.toFixed(2)} ${by.toFixed(2)} ${barW.toFixed(2)} ${bh.toFixed(2)} re f Q`
                      );
                    });
                  } else {
                    const lMin = Math.min(0, minSV);
                    const lMax = Math.max(1, maxSV);
                    const lSpan = lMax - lMin || 1;
                    const coords = sVals.map((sv, idx) => {
                      const px =
                        sVals.length === 1
                          ? x + padX + innerW / 2
                          : x + padX + (idx / (sVals.length - 1)) * innerW;
                      const py = bottomY + padY + ((sv - lMin) / lSpan) * innerH;
                      return { px, py, sv, idx };
                    });
                    const pathCmds = coords
                      .map((pt, idx) =>
                        idx === 0
                          ? `${pt.px.toFixed(2)} ${pt.py.toFixed(2)} m`
                          : `${pt.px.toFixed(2)} ${pt.py.toFixed(2)} l`
                      )
                      .join(' ');
                    ops.push(
                      `q 1.1 w ${posRgb[0]} ${posRgb[1]} ${posRgb[2]} RG ${pathCmds} S Q`
                    );
                    for (const pt of coords) {
                      if (isMarkerIdx(pt.idx) || (pt.sv < 0 && spark.negativeColor)) {
                        const mRgb = pt.sv < 0 && spark.negativeColor ? negRgb : accentRgb;
                        ops.push(
                          `q ${mRgb[0]} ${mRgb[1]} ${mRgb[2]} rg ${(pt.px - 1.4).toFixed(2)} ${(pt.py - 1.4).toFixed(2)} 2.80 2.80 re f Q`
                        );
                      }
                    }
                  }
                  continue;
                }
              }
            }

            // 4. Selectable cell text
            let displayStr = '';
            if (meta?.renderType === 'cnMoney' && cell?.v != null && String(cell.v) !== '') {
              displayStr = formatCnMoney(cell.v as number | string);
            } else if (cell?.v != null && String(cell.v) !== '') {
              displayStr =
                typeof cell.v === 'number'
                  ? String(Math.round(cell.v * 10000) / 10000)
                  : String(cell.v);
            }

            if (displayStr) {
              const cleanLine = displayStr.replace(/\r?\n/g, ' ');
              const fitted = truncateTextToWidth(cleanLine, w - 4, fontSize);
              const tw = estimateTextWidthPt(fitted, fontSize);
              let tx = x + 3;
              if (st?.ht === 2) {
                tx = x + Math.max(2, (w - tw) / 2);
              } else if (st?.ht === 3 || (st?.ht === undefined && typeof cell?.v === 'number')) {
                tx = x + Math.max(2, w - tw - 3);
              }
              const ty = bottomY + Math.max(2, (h - fontSize) / 2 + 1.0);
              ops.push(buildTextOp(fitted, tx, ty, fontSize, fgRgb));
            }
          }
        }

        // 5. Rotated tiled watermark text
        if (watermarkText) {
          const angleRad = (28 * Math.PI) / 180;
          const cosA = Math.cos(angleRad).toFixed(4);
          const sinA = Math.sin(angleRad).toFixed(4);
          const negSinA = (-Math.sin(angleRad)).toFixed(4);
          const wmPayload = isPurePrintableAscii(watermarkText)
            ? `/F1 18 Tf 0.82 0.85 0.90 rg`
            : `/F2 18 Tf 0.82 0.85 0.90 rg`;
          const wmStr = isPurePrintableAscii(watermarkText)
            ? `(${escapePdfAsciiLiteral(watermarkText)})`
            : encodeUtf16BeBomHex(watermarkText);

          for (let wy = pageH * 0.22; wy < pageH * 0.88; wy += 170) {
            for (let wx = pageW * 0.12; wx < pageW * 0.88; wx += 240) {
              ops.push(
                `q BT ${wmPayload} ${cosA} ${sinA} ${negSinA} ${cosA} ${wx.toFixed(1)} ${wy.toFixed(1)} Tm ${wmStr} Tj ET Q`
              );
            }
          }
        }

        allPageStreams.push(ops.join('\n'));
      }
    }
  }

  if (allPageStreams.length === 0) {
    allPageStreams.push('');
  }

  const docTotalPages = allPageStreams.length;
  const pageStreams =
    scaleMode === 'currentPage'
      ? [allPageStreams[Math.min(docTotalPages - 1, currentPageIndex - 1)]]
      : allPageStreams;

  // Append page footer numbers (`Page X / Y`) honoring `showPageNumbers`, `pageNumberAlign`, and `pageNumberStartPage`
  const totalPages = pageStreams.length;
  if (shouldShowPageNumbers) {
    const numberedTotal = Math.max(1, docTotalPages - (pageNumberStartPage - 1));
    for (let i = 0; i < totalPages; i++) {
      const physPage =
        scaleMode === 'currentPage' ? Math.min(docTotalPages, currentPageIndex) : i + 1;
      if (physPage < pageNumberStartPage) {
        continue;
      }
      const numberedIdx = physPage - pageNumberStartPage;
      const footerLabel = `Page ${startPageNum + numberedIdx} / ${startPageNum + numberedTotal - 1}`;
      const labelW = estimateTextWidthPt(footerLabel, 8.5);
      const footerX =
        pageNumberAlign === 'left'
          ? marginX
          : pageNumberAlign === 'center'
            ? Math.max(marginX, (pageW - labelW) / 2)
            : Math.max(marginX, pageW - marginX - labelW);
      const footerOp = buildTextOp(footerLabel, footerX, 14, 8.5, [0.4, 0.45, 0.53]);
      pageStreams[i] = pageStreams[i] ? `${pageStreams[i]}\n${footerOp}` : footerOp;
    }
  }

  // Assemble PDF 1.4 binary with exact byte offsets
  // Object layout:
  // 1: Catalog
  // 2: Pages
  // 3: Font /F1 (/Helvetica)
  // 4: Font /F2 (Type0 /STSong-Light /UniGB-UTF16-H)
  // 5: Descendant CIDFontType0 /STSong-Light
  // For page i (0..totalPages-1):
  //   pageObjId = 6 + i * 2
  //   contentObjId = 7 + i * 2
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const offsets: number[] = [0]; // index 0 unused (free object 0)
  let byteLength = 0;

  const pushRawBytes = (b: Uint8Array) => {
    chunks.push(b);
    byteLength += b.byteLength;
  };
  const pushAscii = (s: string) => {
    pushRawBytes(encoder.encode(s));
  };

  // PDF 1.4 Header + 4 high-bit binary comment bytes
  pushRawBytes(
    new Uint8Array([
      0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34, 0x0a,
      0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a,
    ])
  );

  const writeObj = (id: number, body: string) => {
    offsets[id] = byteLength;
    pushAscii(`${id} 0 obj\n${body}\nendobj\n`);
  };

  const pageObjIds = pageStreams.map((_, idx) => 6 + idx * 2);

  writeObj(1, '<< /Type /Catalog /Pages 2 0 R >>');
  writeObj(
    2,
    `<< /Type /Pages /Count ${totalPages} /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(' ')}] >>`
  );
  writeObj(
    3,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'
  );
  writeObj(
    4,
    '<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UTF16-H /DescendantFonts [5 0 R] >>'
  );
  writeObj(
    5,
    '<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /DW 1000 >>'
  );

  pageStreams.forEach((streamStr, idx) => {
    const pageId = 6 + idx * 2;
    const contentId = 7 + idx * 2;
    const streamBytes = encoder.encode(streamStr);

    writeObj(
      pageId,
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW.toFixed(2)} ${pageH.toFixed(2)}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentId} 0 R >>`
    );

    offsets[contentId] = byteLength;
    pushAscii(`${contentId} 0 obj\n<< /Length ${streamBytes.byteLength} >>\nstream\n`);
    pushRawBytes(streamBytes);
    pushAscii('\nendstream\nendobj\n');
  });

  const totalObjCount = 6 + totalPages * 2;
  const xrefOffset = byteLength;
  const xrefLines: string[] = [
    'xref',
    `0 ${totalObjCount}`,
    '0000000000 65535 f ',
  ];
  for (let id = 1; id < totalObjCount; id++) {
    xrefLines.push(`${String(offsets[id] ?? 0).padStart(10, '0')} 00000 n `);
  }
  pushAscii(`${xrefLines.join('\n')}\n`);
  pushAscii(
    `trailer\n<< /Size ${totalObjCount} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`
  );

  const out = new Uint8Array(byteLength);
  let pos = 0;
  for (const ch of chunks) {
    out.set(ch, pos);
    pos += ch.byteLength;
  }
  return out;
}

/** Alias for `exportWorkbookToPdfBytes` */
export const exportSheetToPdfBytes = exportWorkbookToPdfBytes;
