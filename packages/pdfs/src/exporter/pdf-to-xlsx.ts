import {
  type IPdfDocumentData,
  type IPdfNativeTextSpan,
  type IPdfPageElement,
  type IPdfTableElement,
  type IPdfTableMerge,
  PdfElementType,
} from '../types/pdf-data';
import {
  convertPdfToSheetStructure,
  exportPdfToWorkbookSnapshot,
} from './pdf-convert-and-compliance';
import { formatPdfTableCell, resolveDynamicTableRawRows, resolveTemplateString } from './pdf-exporter';
import { importPdfBytesToUnit, type IPdfImportBytesOptions } from './pdf-importer';

export interface IPdfToXlsxOptions {
  /**
   * Worksheet generation strategy:
   * - `'per-table'` (default): creates one dedicated worksheet per detected table (explicit `TABLE` element
   *   or multi-column native-span grid), falling back to `'per-page'` worksheets when no table grid exists.
   * - `'per-page'`: creates one worksheet per PDF page in `pageOrder`.
   */
  sheetMode?: 'per-table' | 'per-page';
  /** Optional workbook display name */
  workbookName?: string;
  /** Optional runtime dataset values used when resolving dynamic `TABLE` / `TEXT` elements */
  data?: Record<string, unknown>;
}

const XLSX_CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function computeXlsxCrc32(data: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    crc = XLSX_CRC32_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function buildXlsxZipArchive(entries: Array<{ path: string; data: Uint8Array }>): Uint8Array {
  const enc = new TextEncoder();
  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = enc.encode(entry.path);
    const data = entry.data;
    const crc = computeXlsxCrc32(data);

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0x21, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, data.byteLength, true);
    lv.setUint32(22, data.byteLength, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x21, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, data.byteLength, true);
    cv.setUint32(24, data.byteLength, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    localParts.push(localHeader, data);
    centralParts.push(centralHeader);
    offset += localHeader.byteLength + data.byteLength;
  }

  const centralSize = centralParts.reduce((sum, part) => sum + part.byteLength, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const out = new Uint8Array(offset + centralSize + eocd.byteLength);
  let pos = 0;
  for (const part of localParts) {
    out.set(part, pos);
    pos += part.byteLength;
  }
  for (const part of centralParts) {
    out.set(part, pos);
    pos += part.byteLength;
  }
  out.set(eocd, pos);
  return out;
}

function escapeSpreadsheetXml(raw: string): string {
  // Strip invalid XML 1.0 control characters while preserving tab/CR/LF
  const safe = raw.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
  return safe
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function xlsxColumnIndexToLetters(colIndex: number): string {
  let n = Math.max(0, Math.floor(colIndex)) + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters || 'A';
}

function sanitizeSheetName(raw: string, fallbackIndex: number, usedLowerNames: Set<string>): string {
  let base = (raw || '')
    .replace(/[\\/?*[\]:]/g, ' ')
    .replace(/^'+|'+$/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!base) {
    base = `Sheet${fallbackIndex + 1}`;
  }
  if (base.length > 31) {
    base = base.slice(0, 31).trim();
  }
  let candidate = base;
  let suffix = 2;
  while (usedLowerNames.has(candidate.toLowerCase())) {
    const tag = ` (${suffix++})`;
    const maxPrefix = Math.max(1, 31 - tag.length);
    candidate = `${base.slice(0, maxPrefix)}${tag}`;
  }
  usedLowerNames.add(candidate.toLowerCase());
  return candidate;
}

function parseSpreadsheetNumericValue(raw: string): { value: number; hasDecimalOrCurrency: boolean } | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;

  const hasCurrency = /^(?:[¥$€£]|USD\s+|CNY\s+|RMB\s+|EUR\s+)/i.test(trimmed);
  const stripped = trimmed.replace(/^(?:USD|CNY|RMB|EUR)\s+/i, '').replace(/[¥$€£,\s]/g, '');
  if (!stripped) return null;

  // Preserve leading-zero identifiers (e.g. "00128", zip codes, serial codes) as text
  if (/^[+-]?0\d+$/.test(stripped)) {
    return null;
  }

  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(stripped)) {
    return null;
  }

  const num = Number(stripped);
  if (!Number.isFinite(num)) return null;

  return {
    value: num,
    hasDecimalOrCurrency: hasCurrency || stripped.includes('.'),
  };
}

function estimateDisplayCharWidth(text: string): number {
  let width = 0;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    width += code > 0x7f ? 2.1 : 1.05;
  }
  return width;
}

interface IXlsxIntermediateSheet {
  name: string;
  rows: string[][];
  headerRowIndices: Set<number>;
  titleRowIndices: Set<number>;
  merges: Array<{ startRow: number; startCol: number; endRow: number; endCol: number }>;
  columnWidths?: number[];
}

interface IClusteredTextLine {
  topPt: number;
  bottomPt: number;
  fontSize: number;
  bold: boolean;
  cells: Array<{ left: number; right: number; text: string }>;
}

function collectPageTextLines(
  unit: IPdfDocumentData,
  pageId: string,
  pageIndex: number,
  sampleData?: Record<string, unknown>
): {
  lines: IClusteredTextLine[];
  explicitTables: Array<{ topPt: number; el: IPdfTableElement }>;
} {
  const suppressed = new Set(unit.editState.suppressedSourceIds ?? []);
  const layersById = new Map((unit.layers ?? []).map((l) => [l.id, l]));
  const rawSpans: IPdfNativeTextSpan[] =
    unit.metadata?.nativeTextSpansByPage?.[pageId] ??
    unit.editState.nativeTextSpansByPage?.[pageId] ??
    [];

  const fragments: Array<{
    text: string;
    left: number;
    top: number;
    width: number;
    height: number;
    fontSize: number;
    bold: boolean;
  }> = rawSpans
    .filter((s) => !s.suppressed && !suppressed.has(s.id) && s.text.trim().length > 0)
    .map((s) => ({
      text: s.text.trim(),
      left: s.left,
      top: s.top,
      width: s.width,
      height: s.height,
      fontSize: s.fontSize || 11,
      bold: (s.fontSize || 11) >= 14,
    }));

  const explicitTables: Array<{ topPt: number; el: IPdfTableElement }> = [];
  const pageCtx = { pageNumber: pageIndex + 1, totalPages: Math.max(1, unit.document.pageOrder.length) };
  const elMap = unit.editState.elementsByPage[pageId] ?? {};
  const elOrder = unit.editState.elementOrderByPage[pageId] ?? Object.keys(elMap);

  for (const elId of elOrder) {
    const el: IPdfPageElement | undefined = elMap[elId];
    if (!el || el.hidden) continue;
    if (el.layerId) {
      const layer = layersById.get(el.layerId);
      if (layer && layer.visible === false && layer.printable === false) continue;
    }

    if (el.type === PdfElementType.TABLE) {
      explicitTables.push({ topPt: el.transform.top, el });
    } else if (el.type === PdfElementType.TEXT) {
      const resolved = resolveTemplateString(
        el.content ?? '',
        el.fieldKey || el.bindingField,
        sampleData,
        pageCtx
      ).trim();
      if (!resolved) continue;
      const fs = el.style?.fontSize ?? 12;
      const lineH = fs * (el.style?.lineHeight ?? 1.35);
      resolved.split('\n').forEach((ln, lIdx) => {
        if (!ln.trim()) return;
        fragments.push({
          text: ln.trim(),
          left: el.transform.left,
          top: el.transform.top + lIdx * lineH,
          width: el.transform.width,
          height: lineH,
          fontSize: fs,
          bold: el.style?.fontWeight === 'bold' || fs >= 15,
        });
      });
    } else if (el.type === PdfElementType.CHECKBOX) {
      fragments.push({
        text: `${el.checked ? '[X]' : '[ ]'} ${el.label || el.name || ''}`.trim(),
        left: el.transform.left,
        top: el.transform.top,
        width: el.transform.width,
        height: el.transform.height,
        fontSize: el.style?.fontSize ?? 10.5,
        bold: false,
      });
    } else if (el.type === PdfElementType.SELECT || el.type === PdfElementType.RADIO_GROUP) {
      if (el.value) {
        fragments.push({
          text: `${el.name ? `${el.name}: ` : ''}${el.value}`,
          left: el.transform.left,
          top: el.transform.top,
          width: el.transform.width,
          height: el.transform.height,
          fontSize: el.style?.fontSize ?? 10.5,
          bold: false,
        });
      }
    }
  }

  fragments.sort((a, b) => a.top - b.top || a.left - b.left);
  const grouped: Array<typeof fragments> = [];
  for (const frag of fragments) {
    const cy = frag.top + frag.height / 2;
    const match = grouped.find((line) => {
      const ref = line[0];
      const refCy = ref.top + ref.height / 2;
      const tol = Math.max(4.5, Math.min(frag.height, ref.height) * 0.5);
      return Math.abs(cy - refCy) <= tol;
    });
    if (match) {
      match.push(frag);
    } else {
      grouped.push([frag]);
    }
  }

  const lines: IClusteredTextLine[] = grouped.map((items) => {
    items.sort((a, b) => a.left - b.left);
    const cells: Array<{ left: number; right: number; text: string }> = [];
    for (const it of items) {
      const prev = cells[cells.length - 1];
      if (prev && it.left - prev.right <= 12) {
        prev.text = `${prev.text} ${it.text}`.trim();
        prev.right = Math.max(prev.right, it.left + it.width);
      } else {
        cells.push({
          left: it.left,
          right: it.left + it.width,
          text: it.text,
        });
      }
    }
    return {
      topPt: Math.min(...items.map((x) => x.top)),
      bottomPt: Math.max(...items.map((x) => x.top + x.height)),
      fontSize: Math.max(...items.map((x) => x.fontSize)),
      bold: items.some((x) => x.bold),
      cells,
    };
  });

  explicitTables.sort((a, b) => a.topPt - b.topPt);
  return { lines, explicitTables };
}

function alignClusteredTableLines(tableLines: IClusteredTextLine[]): string[][] {
  const xAnchors: number[] = [];
  for (const ln of tableLines) {
    for (const c of ln.cells) {
      if (!xAnchors.some((ax) => Math.abs(ax - c.left) <= 22)) {
        xAnchors.push(c.left);
      }
    }
  }
  xAnchors.sort((a, b) => a - b);

  const colCount = Math.max(xAnchors.length, ...tableLines.map((l) => l.cells.length), 1);
  return tableLines.map((ln) => {
    if (xAnchors.length <= 1) {
      const row = ln.cells.map((c) => c.text);
      while (row.length < colCount) row.push('');
      return row;
    }
    const row = new Array<string>(xAnchors.length).fill('');
    for (const cell of ln.cells) {
      let bestIdx = 0;
      let bestDist = Infinity;
      xAnchors.forEach((ax, idx) => {
        const d = Math.abs(ax - cell.left);
        if (d < bestDist) {
          bestDist = d;
          bestIdx = idx;
        }
      });
      row[bestIdx] = row[bestIdx] ? `${row[bestIdx]} ${cell.text}` : cell.text;
    }
    return row;
  });
}

function buildExplicitTableSheet(
  el: IPdfTableElement,
  sheetLabel: string,
  leadingTitle: string | undefined,
  sampleData?: Record<string, unknown>
): IXlsxIntermediateSheet {
  const cols = el.columns?.length
    ? el.columns
    : [{ id: 'col-1', header: 'Column 1', field: 'col1', widthRatio: 1 }];
  const showHead = el.showHead !== false;
  const rawRows = resolveDynamicTableRawRows(el, sampleData);
  const formattedBody = rawRows.map((r) => cols.map((col, ci) => formatPdfTableCell(r[ci], col)));

  const rows: string[][] = [];
  const headerRowIndices = new Set<number>();
  const titleRowIndices = new Set<number>();
  const merges: IXlsxIntermediateSheet['merges'] = [];

  if (leadingTitle && cols.length >= 2) {
    const titleRow = new Array<string>(cols.length).fill('');
    titleRow[0] = leadingTitle;
    titleRowIndices.add(0);
    rows.push(titleRow);
    merges.push({
      startRow: 0,
      startCol: 0,
      endRow: 0,
      endCol: cols.length - 1,
    });
  }

  const headerOffset = rows.length;
  if (showHead) {
    headerRowIndices.add(rows.length);
    rows.push(cols.map((c) => c.header ?? ''));
  }

  const bodyRowOffset = rows.length;
  for (const r of formattedBody) {
    rows.push(r);
  }

  // Map explicit IPdfTableMerge descriptors onto body rows
  if (Array.isArray(el.merges)) {
    for (const m of el.merges as IPdfTableMerge[]) {
      const rSpan = Math.max(1, Math.floor(m.rowSpan || 1));
      const cSpan = Math.max(1, Math.floor(m.colSpan || 1));
      if (rSpan <= 1 && cSpan <= 1) continue;
      const sRow = bodyRowOffset + Math.max(0, Math.floor(m.row || 0));
      const sCol = Math.max(0, Math.floor(m.col || 0));
      const eRow = Math.min(Math.max(sRow, rows.length - 1), sRow + rSpan - 1);
      const eCol = Math.min(Math.max(sCol, cols.length - 1), sCol + cSpan - 1);
      if (eRow > sRow || eCol > sCol) {
        merges.push({ startRow: sRow, startCol: sCol, endRow: eRow, endCol: eCol });
      }
    }
  }
  void headerOffset;

  const totalRatio = cols.reduce((s, c) => s + Math.max(0.2, c.widthRatio || 1), 0) || cols.length;
  const totalWidthPt = Math.max(180, el.transform.width || 450);
  const columnWidths = cols.map((col, ci) => {
    const ratioChars = ((Math.max(0.2, col.widthRatio || 1) / totalRatio) * totalWidthPt) / 5.6;
    let maxContentWidth = estimateDisplayCharWidth(col.header ?? '') + 4;
    for (const r of formattedBody) {
      maxContentWidth = Math.max(maxContentWidth, estimateDisplayCharWidth(r[ci] ?? '') + 3);
    }
    return Math.round(Math.min(60, Math.max(10, Math.max(ratioChars, maxContentWidth))) * 100) / 100;
  });

  return {
    name: sheetLabel,
    rows,
    headerRowIndices,
    titleRowIndices,
    merges,
    columnWidths,
  };
}

function buildPerPageSheets(unit: IPdfDocumentData): IXlsxIntermediateSheet[] {
  const sheetStruct = convertPdfToSheetStructure(unit);
  const wbSnap = exportPdfToWorkbookSnapshot(unit);
  void wbSnap;

  if (sheetStruct.sheets.length === 0) {
    return [
      {
        name: 'Page 1',
        rows: [],
        headerRowIndices: new Set(),
        titleRowIndices: new Set(),
        merges: [],
      },
    ];
  }

  return sheetStruct.sheets.map((sh) => {
    const colCount = Math.max(1, sh.columnCount, ...sh.rows.map((r) => r.length));
    const headerRowIndices = new Set<number>();
    const titleRowIndices = new Set<number>();
    const merges: IXlsxIntermediateSheet['merges'] = [];

    const normalizedRows = sh.rows.map((r) => {
      const copy = [...r];
      while (copy.length < colCount) copy.push('');
      return copy;
    });

    // Detect single-cell leading title rows above multi-column tabular rows
    let firstMultiColRow = -1;
    for (let rIdx = 0; rIdx < normalizedRows.length; rIdx++) {
      const nonEmptyIndices: number[] = [];
      normalizedRows[rIdx].forEach((val, cIdx) => {
        if ((val ?? '').trim().length > 0) nonEmptyIndices.push(cIdx);
      });

      if (nonEmptyIndices.length === 1 && nonEmptyIndices[0] === 0 && colCount >= 2 && firstMultiColRow < 0) {
        titleRowIndices.add(rIdx);
        merges.push({
          startRow: rIdx,
          startCol: 0,
          endRow: rIdx,
          endCol: colCount - 1,
        });
      } else if (nonEmptyIndices.length >= 2 && firstMultiColRow < 0) {
        firstMultiColRow = rIdx;
        headerRowIndices.add(rIdx);
      }
    }

    if (firstMultiColRow < 0 && normalizedRows.length > 1 && !titleRowIndices.has(0)) {
      headerRowIndices.add(0);
    }

    return {
      name: sh.sheetName || `Page ${sh.pageIndex + 1}`,
      rows: normalizedRows,
      headerRowIndices,
      titleRowIndices,
      merges,
    };
  });
}

function buildPerTableSheets(
  unit: IPdfDocumentData,
  sampleData?: Record<string, unknown>
): IXlsxIntermediateSheet[] {
  const detectedSheets: IXlsxIntermediateSheet[] = [];
  let tableCounter = 0;

  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const { lines, explicitTables } = collectPageTextLines(unit, pageId, pageIndex, sampleData);

    // 1. Explicit PdfElementType.TABLE elements on this page
    explicitTables.forEach(({ topPt, el }, tIdx) => {
      tableCounter++;
      // Attach closest single-cell heading line above the first explicit table on this page if present
      let leadingTitle: string | undefined;
      if (tIdx === 0) {
        const headingAbove = [...lines]
          .filter((ln) => ln.bottomPt <= topPt + 4 && ln.cells.length === 1 && (ln.fontSize >= 14 || ln.bold))
          .pop();
        if (headingAbove) {
          leadingTitle = headingAbove.cells[0]?.text;
        }
      }
      const rawName =
        el.name && el.name !== 'Table' && el.name !== '表格'
          ? el.name
          : `Table ${tableCounter} (P${pageIndex + 1})`;
      detectedSheets.push(buildExplicitTableSheet(el, rawName, leadingTitle, sampleData));
    });

    // 2. Native-span / text-box multi-column table clusters (>= 2 consecutive lines with >= 2 columns)
    let idx = 0;
    while (idx < lines.length) {
      const line = lines[idx];
      if (line.cells.length >= 2 && idx + 1 < lines.length && lines[idx + 1].cells.length >= 2) {
        const cluster: IClusteredTextLine[] = [line];
        let nextIdx = idx + 1;
        while (nextIdx < lines.length && lines[nextIdx].cells.length >= 2) {
          cluster.push(lines[nextIdx]);
          nextIdx++;
        }

        tableCounter++;
        const alignedRows = alignClusteredTableLines(cluster);
        const colCount = Math.max(1, ...alignedRows.map((r) => r.length));
        const rows: string[][] = [];
        const headerRowIndices = new Set<number>();
        const titleRowIndices = new Set<number>();
        const merges: IXlsxIntermediateSheet['merges'] = [];

        // If immediately preceded by a single-cell title/heading line, include as merged title row
        const prevLine = idx > 0 ? lines[idx - 1] : undefined;
        if (
          prevLine &&
          prevLine.cells.length === 1 &&
          colCount >= 2 &&
          line.topPt - prevLine.bottomPt <= 48 &&
          explicitTables.length === 0
        ) {
          const titleRow = new Array<string>(colCount).fill('');
          titleRow[0] = prevLine.cells[0].text;
          titleRowIndices.add(0);
          rows.push(titleRow);
          merges.push({
            startRow: 0,
            startCol: 0,
            endRow: 0,
            endCol: colCount - 1,
          });
        }

        headerRowIndices.add(rows.length);
        for (const r of alignedRows) {
          const padded = [...r];
          while (padded.length < colCount) padded.push('');
          rows.push(padded);
        }

        const sheetTitle =
          prevLine && prevLine.cells.length === 1 && prevLine.cells[0].text.length <= 24
            ? prevLine.cells[0].text
            : `Table ${tableCounter} (P${pageIndex + 1})`;

        detectedSheets.push({
          name: sheetTitle,
          rows,
          headerRowIndices,
          titleRowIndices,
          merges,
        });

        idx = nextIdx;
        continue;
      }
      idx++;
    }
  });

  if (detectedSheets.length === 0) {
    return buildPerPageSheets(unit);
  }
  return detectedSheets;
}

function computeWorksheetColumnWidths(sheet: IXlsxIntermediateSheet, colCount: number): number[] {
  if (sheet.columnWidths && sheet.columnWidths.length >= colCount) {
    return sheet.columnWidths.slice(0, colCount);
  }
  const widths = new Array<number>(colCount).fill(12);
  sheet.rows.forEach((row, rIdx) => {
    // Skip merged single-cell title rows so they don't artificially inflate column A width
    if (sheet.titleRowIndices.has(rIdx)) return;
    for (let cIdx = 0; cIdx < colCount; cIdx++) {
      const txt = (row[cIdx] ?? '').trim();
      if (!txt) continue;
      const w = Math.min(56, Math.max(10, estimateDisplayCharWidth(txt) + 3.5));
      if (w > widths[cIdx]) {
        widths[cIdx] = Math.round(w * 100) / 100;
      }
    }
  });
  return widths;
}

/**
 * Pure-TS synchronous OOXML `.xlsx` SpreadsheetML ZIP archive generator from an `IPdfDocumentData` unit.
 */
export function convertPdfUnitToXlsxBytes(
  unit: IPdfDocumentData,
  options?: IPdfToXlsxOptions
): Uint8Array {
  const enc = new TextEncoder();
  const sheetMode = options?.sheetMode ?? 'per-table';
  const sampleData = options?.data ?? unit.metadata?.sampleData;

  const rawSheets =
    sheetMode === 'per-page' ? buildPerPageSheets(unit) : buildPerTableSheets(unit, sampleData);

  const usedNames = new Set<string>();
  const sharedStrings: string[] = [];
  const sharedStringMap = new Map<string, number>();
  let totalSharedStringRefs = 0;

  const internString = (text: string): number => {
    totalSharedStringRefs++;
    const existing = sharedStringMap.get(text);
    if (existing !== undefined) return existing;
    const idx = sharedStrings.length;
    sharedStrings.push(text);
    sharedStringMap.set(text, idx);
    return idx;
  };

  const worksheetEntries: Array<{ sheetName: string; xml: string }> = rawSheets.map((sheet, sIdx) => {
    const sheetName = sanitizeSheetName(sheet.name, sIdx, usedNames);
    const colCount = Math.max(1, ...sheet.rows.map((r) => r.length));
    const rowCount = Math.max(1, sheet.rows.length);
    const colWidths = computeWorksheetColumnWidths(sheet, colCount);

    const colsXml = `<cols>${colWidths
      .map(
        (w, ci) =>
          `<col min="${ci + 1}" max="${ci + 1}" width="${w}" customWidth="1"/>`
      )
      .join('')}</cols>`;

    const rowsXmlParts: string[] = [];
    sheet.rows.forEach((row, rIdx) => {
      const rNum = rIdx + 1;
      const isHeader = sheet.headerRowIndices.has(rIdx);
      const isTitle = sheet.titleRowIndices.has(rIdx);
      const rowHeightAttr = isTitle ? ' ht="26" customHeight="1"' : isHeader ? ' ht="22" customHeight="1"' : '';
      const cellParts: string[] = [];

      for (let cIdx = 0; cIdx < row.length; cIdx++) {
        const cellRef = `${xlsxColumnIndexToLetters(cIdx)}${rNum}`;
        const rawVal = row[cIdx] ?? '';
        const trimmed = rawVal.trim();

        if (!trimmed) {
          // Emit styled blank cells inside merged title/header ranges for consistent borders/fills
          if (isHeader) {
            cellParts.push(`<c r="${cellRef}" s="1"/>`);
          }
          continue;
        }

        if (!isHeader && !isTitle) {
          const parsedNum = parseSpreadsheetNumericValue(trimmed);
          if (parsedNum !== null) {
            const numStyleIdx = parsedNum.hasDecimalOrCurrency ? 4 : 3;
            cellParts.push(`<c r="${cellRef}" s="${numStyleIdx}"><v>${parsedNum.value}</v></c>`);
            continue;
          }
        }

        const sstIdx = internString(trimmed);
        const styleIdx = isTitle ? 2 : isHeader ? 1 : 0;
        cellParts.push(`<c r="${cellRef}" t="s" s="${styleIdx}"><v>${sstIdx}</v></c>`);
      }

      if (cellParts.length > 0) {
        rowsXmlParts.push(`<row r="${rNum}"${rowHeightAttr}>${cellParts.join('')}</row>`);
      }
    });

    const lastColLetters = xlsxColumnIndexToLetters(colCount - 1);
    const dimensionRef = `A1:${lastColLetters}${rowCount}`;

    const mergeCellsXml =
      sheet.merges.length > 0
        ? `<mergeCells count="${sheet.merges.length}">${sheet.merges
            .map(
              (m) =>
                `<mergeCell ref="${xlsxColumnIndexToLetters(m.startCol)}${m.startRow + 1}:${xlsxColumnIndexToLetters(m.endCol)}${m.endRow + 1}"/>`
            )
            .join('')}</mergeCells>`
        : '';

    const wsXml = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
      `  <dimension ref="${dimensionRef}"/>`,
      '  <sheetViews><sheetView workbookViewId="0"/></sheetViews>',
      '  <sheetFormatPr defaultRowHeight="18"/>',
      `  ${colsXml}`,
      `  <sheetData>${rowsXmlParts.join('')}</sheetData>`,
      ...(mergeCellsXml ? [`  ${mergeCellsXml}`] : []),
      '</worksheet>',
    ].join('\n');

    return { sheetName, xml: wsXml };
  });

  const contentTypesXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '  <Default Extension="xml" ContentType="application/xml"/>',
    '  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    '  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
    ...worksheetEntries.map(
      (_, i) =>
        `  <Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    ),
    '</Types>',
  ].join('\n');

  const rootRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>',
    '</Relationships>',
  ].join('\n');

  const workbookXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
    '  <sheets>',
    ...worksheetEntries.map(
      (ws, i) =>
        `    <sheet name="${escapeSpreadsheetXml(ws.sheetName)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`
    ),
    '  </sheets>',
    '</workbook>',
  ].join('\n');

  const stylesRelId = worksheetEntries.length + 1;
  const sstRelId = worksheetEntries.length + 2;
  const workbookRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    ...worksheetEntries.map(
      (_, i) =>
        `  <Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
    ),
    `  <Relationship Id="rId${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    `  <Relationship Id="rId${sstRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`,
    '</Relationships>',
  ].join('\n');

  const stylesXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    '  <fonts count="3">',
    '    <font><sz val="11"/><color rgb="FF1B1C1F"/><name val="Calibri"/></font>',
    '    <font><b/><sz val="11"/><color rgb="FF1B1C1F"/><name val="Calibri"/></font>',
    '    <font><b/><sz val="14"/><color rgb="FF1B1C1F"/><name val="Calibri"/></font>',
    '  </fonts>',
    '  <fills count="3">',
    '    <fill><patternFill patternType="none"/></fill>',
    '    <fill><patternFill patternType="gray125"/></fill>',
    '    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>',
    '  </fills>',
    '  <borders count="2">',
    '    <border><left/><right/><top/><bottom/><diagonal/></border>',
    '    <border>',
    '      <left style="thin"><color rgb="FFCBD5E1"/></left>',
    '      <right style="thin"><color rgb="FFCBD5E1"/></right>',
    '      <top style="thin"><color rgb="FFCBD5E1"/></top>',
    '      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>',
    '      <diagonal/>',
    '    </border>',
    '  </borders>',
    '  <cellStyleXfs count="1">',
    '    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>',
    '  </cellStyleXfs>',
    '  <cellXfs count="5">',
    '    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
    '    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>',
    '    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
    '    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
    '    <xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>',
    '  </cellXfs>',
    '  <cellStyles count="1">',
    '    <cellStyle name="Normal" xfId="0" builtinId="0"/>',
    '  </cellStyles>',
    '</styleSheet>',
  ].join('\n');

  const sharedStringsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${totalSharedStringRefs}" uniqueCount="${sharedStrings.length}">`,
    ...sharedStrings.map((s) => `  <si><t xml:space="preserve">${escapeSpreadsheetXml(s)}</t></si>`),
    '</sst>',
  ].join('\n');

  const archiveEntries: Array<{ path: string; data: Uint8Array }> = [
    { path: '[Content_Types].xml', data: enc.encode(contentTypesXml) },
    { path: '_rels/.rels', data: enc.encode(rootRelsXml) },
    { path: 'xl/workbook.xml', data: enc.encode(workbookXml) },
    { path: 'xl/_rels/workbook.xml.rels', data: enc.encode(workbookRelsXml) },
    { path: 'xl/styles.xml', data: enc.encode(stylesXml) },
    { path: 'xl/sharedStrings.xml', data: enc.encode(sharedStringsXml) },
    ...worksheetEntries.map((ws, i) => ({
      path: `xl/worksheets/sheet${i + 1}.xml`,
      data: enc.encode(ws.xml),
    })),
  ];

  return buildXlsxZipArchive(archiveEntries);
}

/**
 * Converts raw PDF binary bytes (`Uint8Array`, including password-protected PDFs via `options.password`)
 * into an editable OOXML `.xlsx` archive (`Uint8Array`).
 */
export async function convertPdfBytesToXlsxBytes(
  pdfBytes: Uint8Array,
  options?: IPdfToXlsxOptions & IPdfImportBytesOptions
): Promise<Uint8Array> {
  const unit = await importPdfBytesToUnit(pdfBytes, options);
  return convertPdfUnitToXlsxBytes(unit, options);
}
