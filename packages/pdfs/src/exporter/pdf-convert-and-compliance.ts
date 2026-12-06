import { generateRandomId, Tools } from '@univerjs/core';
import {
  clip,
  concatTransformationMatrix,
  decodePDFRawStream,
  drawObject,
  endPath,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRawStream,
  PDFRef,
  PDFStream,
  PDFString,
  popGraphicsState,
  pushGraphicsState,
  rectangle,
} from 'pdf-lib';
import { createDefaultPdfUnitData } from '../models/pdf-unit-model';
import {
  type IPdfAttachment,
  type IPdfDocumentData,
  type IPdfNativeTextSpan,
  type IPdfPageElement,
  type IPdfPageSize,
  type IPdfSignatureEnvelope,
  type IPdfSignerInfo,
  type IPdfTableColumn,
  type IPdfUnitData,
  mmToPt,
  PDF_PAGE_PRESETS,
  type PdfBatesPosition,
  PdfElementType,
  type PdfPageRotation,
  ptToMm,
} from '../types/pdf-data';
import {
  computeExifTransformMatrix,
  isExifDimensionsSwapped,
  readJpegExifOrientation,
  wrapPdfTextLines,
} from '../utils/pdf-schema-enhancements';
import { importAcroFormPdfToUnit } from './pdf-advanced-tools';
import { canonicalJsonStringify, sha256HexSync } from './pdf-audit-seal';
import {
  computeImageFitPlacement,
  exportPdfBytes,
  formatPdfTableCell,
  type IPdfExportOptions,
} from './pdf-exporter';
import {
  importPdfBytesToUnit,
  type IPdfImportBytesOptions,
  verifyAndDecryptPdfBytes,
} from './pdf-importer';
import { parsePdfPageRange } from './pdf-native-text';
import {
  convertPdfBytesToPptxBytes,
  convertPdfUnitToPptxBytes,
  PPTX_EMU_PER_PT,
  ptToPptxEmu,
} from './pdf-to-pptx';
import {
  convertPdfBytesToXlsxBytes,
  convertPdfUnitToXlsxBytes,
  type IPdfToXlsxOptions,
  xlsxColumnIndexToLetters,
} from './pdf-to-xlsx';

export {
  convertPdfBytesToPptxBytes,
  convertPdfBytesToXlsxBytes,
  convertPdfUnitToPptxBytes,
  convertPdfUnitToXlsxBytes,
  type IPdfToXlsxOptions,
  parsePdfPageRange,
  PPTX_EMU_PER_PT,
  ptToPptxEmu,
  xlsxColumnIndexToLetters,
};

export type IPdfWordBlock =
  | {
      type: 'heading' | 'paragraph';
      text: string;
      fontSize: number;
      bold?: boolean;
      pageIndex: number;
      topPt: number;
    }
  | {
      type: 'list';
      ordered: boolean;
      items: string[];
      pageIndex: number;
      topPt: number;
    }
  | {
      type: 'table';
      headers: string[];
      rows: string[][];
      pageIndex: number;
      topPt: number;
    }
  | {
      type: 'image';
      altText: string;
      widthPt: number;
      heightPt: number;
      src?: string;
      pageIndex: number;
      topPt: number;
    };

export interface IPdfWordConvertedPage {
  pageIndex: number;
  pageId: string;
  blocks: IPdfWordBlock[];
}

export interface IPdfWordConvertedStructure {
  title: string;
  pages: IPdfWordConvertedPage[];
  blocks: IPdfWordBlock[];
}

export interface IPdfSheetConvertedTable {
  sheetName: string;
  pageIndex: number;
  rows: string[][];
  columnCount: number;
}

export interface IPdfSheetConvertedStructure {
  name: string;
  sheets: IPdfSheetConvertedTable[];
}

export interface IPdfDocxDocumentSnapshot {
  id: string;
  title: string;
  body: {
    dataStream: string;
    textRuns: Array<{ st: number; ed: number; ts?: { fs?: number; bl?: 0 | 1 } }>;
    paragraphs: Array<{ startIndex: number; paragraphStyle?: { headingId?: string } }>;
    sectionBreaks: Array<{ startIndex: number }>;
    tables?: Array<{ rows: string[][]; headers: string[] }>;
  };
  documentStyle: {
    pageSize: { width: number; height: number };
    marginTop: number;
    marginBottom: number;
    marginLeft: number;
    marginRight: number;
  };
}

export interface IPdfWorkbookCell {
  v: string | number;
  t: 1 | 2;
  s?: string;
}

export interface IPdfWorkbookSnapshot {
  id: string;
  name: string;
  appVersion: string;
  sheetOrder: string[];
  styles: Record<string, { bl?: 0 | 1; bg?: { rgb: string } }>;
  sheets: Record<
    string,
    {
      id: string;
      name: string;
      rowCount: number;
      columnCount: number;
      cellData: Record<number, Record<number, IPdfWorkbookCell>>;
    }
  >;
}

interface IPositionedTextFragment {
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  fontSize: number;
  bold: boolean;
}

function collectOrderedPageFragments(
  unit: IPdfDocumentData,
  pageId: string,
  pageIndex: number
): {
  textFragments: IPositionedTextFragment[];
  explicitBlocks: IPdfWordBlock[];
} {
  const suppressed = new Set(unit.editState.suppressedSourceIds ?? []);
  const layersById = new Map((unit.layers ?? []).map((l) => [l.id, l]));
  const rawSpans =
    unit.metadata?.nativeTextSpansByPage?.[pageId] ??
    unit.editState.nativeTextSpansByPage?.[pageId] ??
    [];

  const textFragments: IPositionedTextFragment[] = rawSpans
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

  const explicitBlocks: IPdfWordBlock[] = [];
  const map = unit.editState.elementsByPage[pageId] ?? {};
  const order = unit.editState.elementOrderByPage[pageId] ?? Object.keys(map);

  for (const id of order) {
    const el = map[id];
    if (!el || el.hidden) continue;
    if (el.layerId) {
      const layer = layersById.get(el.layerId);
      if (layer && layer.visible === false && layer.printable === false) continue;
    }

    if (el.type === PdfElementType.TEXT) {
      const txt = (el.content ?? '').trim();
      if (!txt) continue;
      const lines = txt.split('\n');
      const fs = el.style?.fontSize ?? 12;
      const lineH = fs * (el.style?.lineHeight ?? 1.35);
      lines.forEach((line, lIdx) => {
        if (!line.trim()) return;
        textFragments.push({
          text: line.trim(),
          left: el.transform.left,
          top: el.transform.top + lIdx * lineH,
          width: el.transform.width,
          height: lineH,
          fontSize: fs,
          bold: el.style?.fontWeight === 'bold',
        });
      });
    } else if (el.type === PdfElementType.CHECKBOX) {
      textFragments.push({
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
        textFragments.push({
          text: `${el.name ? `${el.name}: ` : ''}${el.value}`,
          left: el.transform.left,
          top: el.transform.top,
          width: el.transform.width,
          height: el.transform.height,
          fontSize: el.style?.fontSize ?? 10.5,
          bold: false,
        });
      }
    } else if (el.type === PdfElementType.TABLE) {
      const headers = el.columns.map((c) => c.header);
      const formattedRows = (el.rows ?? []).map((r) =>
        el.columns.map((col, ci) => formatPdfTableCell(r[ci], col))
      );
      explicitBlocks.push({
        type: 'table',
        headers,
        rows: formattedRows,
        pageIndex,
        topPt: el.transform.top,
      });
    } else if (el.type === PdfElementType.LIST) {
      explicitBlocks.push({
        type: 'list',
        ordered: el.listType === 'ordered',
        items: [...(el.items ?? [])],
        pageIndex,
        topPt: el.transform.top,
      });
    } else if (el.type === PdfElementType.IMAGE) {
      explicitBlocks.push({
        type: 'image',
        altText: el.altText || el.name || 'Image',
        widthPt: el.transform.width,
        heightPt: el.transform.height,
        src: el.src,
        pageIndex,
        topPt: el.transform.top,
      });
    }
  }

  return { textFragments, explicitBlocks };
}

interface IClusteredLine {
  topPt: number;
  bottomPt: number;
  fontSize: number;
  bold: boolean;
  cells: Array<{ left: number; right: number; text: string }>;
}

function clusterFragmentsIntoLines(fragments: IPositionedTextFragment[]): IClusteredLine[] {
  if (fragments.length === 0) return [];
  const sorted = [...fragments].sort((a, b) => a.top - b.top || a.left - b.left);
  const rawLines: IPositionedTextFragment[][] = [];

  for (const frag of sorted) {
    const centerY = frag.top + frag.height / 2;
    const hit = rawLines.find((line) => {
      const lineRef = line[0];
      const lineCenterY = lineRef.top + lineRef.height / 2;
      const tol = Math.max(4.5, Math.min(frag.height, lineRef.height) * 0.5);
      return Math.abs(centerY - lineCenterY) <= tol;
    });
    if (hit) {
      hit.push(frag);
    } else {
      rawLines.push([frag]);
    }
  }

  return rawLines.map((items) => {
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
}

/**
 * Extracts native text spans + overlay `TEXT` / `TABLE` / `LIST` / `IMAGE` elements sorted top-to-bottom
 * and clusters aligned horizontal baselines & X-columns into structured Word paragraphs, headings, tables, lists, and images.
 */
export function convertPdfToWordStructure(unit: IPdfDocumentData): IPdfWordConvertedStructure {
  const pages: IPdfWordConvertedPage[] = [];
  const allBlocks: IPdfWordBlock[] = [];

  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const { textFragments, explicitBlocks } = collectOrderedPageFragments(unit, pageId, pageIndex);
    const lines = clusterFragmentsIntoLines(textFragments);
    const synthesizedBlocks: IPdfWordBlock[] = [...explicitBlocks];

    let idx = 0;
    while (idx < lines.length) {
      const line = lines[idx];

      // Detect multi-column tabular cluster (>= 2 consecutive lines with >= 2 separated X-columns)
      if (line.cells.length >= 2 && idx + 1 < lines.length && lines[idx + 1].cells.length >= 2) {
        const tableLines: IClusteredLine[] = [line];
        let nextIdx = idx + 1;
        while (nextIdx < lines.length && lines[nextIdx].cells.length >= 2) {
          tableLines.push(lines[nextIdx]);
          nextIdx++;
        }
        const colCount = Math.max(...tableLines.map((l) => l.cells.length));
        const normalizedRows = tableLines.map((tl) => {
          const row = tl.cells.map((c) => c.text);
          while (row.length < colCount) row.push('');
          return row;
        });
        synthesizedBlocks.push({
          type: 'table',
          headers: normalizedRows[0],
          rows: normalizedRows.slice(1),
          pageIndex,
          topPt: line.topPt,
        });
        idx = nextIdx;
        continue;
      }

      const lineText = line.cells.map((c) => c.text).join('   ');
      const isHeading = line.fontSize >= 15 || (line.bold && line.fontSize >= 13.5);
      if (isHeading) {
        synthesizedBlocks.push({
          type: 'heading',
          text: lineText,
          fontSize: line.fontSize,
          bold: true,
          pageIndex,
          topPt: line.topPt,
        });
        idx++;
        continue;
      }

      // Merge consecutive body lines with close vertical spacing into a single paragraph
      const paraParts = [lineText];
      let cursorBottom = line.bottomPt;
      const baseLeft = line.cells[0]?.left ?? 0;
      let pIdx = idx + 1;
      while (pIdx < lines.length) {
        const cand = lines[pIdx];
        if (cand.cells.length >= 2 && pIdx + 1 < lines.length && lines[pIdx + 1].cells.length >= 2) break;
        if (cand.fontSize >= 15) break;
        const vGap = cand.topPt - cursorBottom;
        const leftDiff = Math.abs((cand.cells[0]?.left ?? 0) - baseLeft);
        if (vGap <= line.fontSize * 1.15 && leftDiff <= 24) {
          paraParts.push(cand.cells.map((c) => c.text).join(' '));
          cursorBottom = cand.bottomPt;
          pIdx++;
        } else {
          break;
        }
      }

      synthesizedBlocks.push({
        type: 'paragraph',
        text: paraParts.join(' '),
        fontSize: line.fontSize,
        bold: line.bold,
        pageIndex,
        topPt: line.topPt,
      });
      idx = pIdx;
    }

    synthesizedBlocks.sort((a, b) => a.topPt - b.topPt);
    pages.push({ pageIndex, pageId, blocks: synthesizedBlocks });
    allBlocks.push(...synthesizedBlocks);
  });

  return {
    title: unit.name || 'Converted Document',
    pages,
    blocks: allBlocks,
  };
}

/**
 * Converts a PDF unit into structured Sheet rows & columns per page (aligning X-column intervals & explicit `TABLE` elements).
 */
export function convertPdfToSheetStructure(unit: IPdfDocumentData): IPdfSheetConvertedStructure {
  const sheets: IPdfSheetConvertedTable[] = [];

  unit.document.pageOrder.forEach((pageId, pageIndex) => {
    const pageMeta = unit.document.pages[pageId];
    const { textFragments, explicitBlocks } = collectOrderedPageFragments(unit, pageId, pageIndex);
    const lines = clusterFragmentsIntoLines(textFragments);

    type RowEntry = { topPt: number; cells: string[] };
    const rowEntries: RowEntry[] = [];

    // Align multi-cell text lines using global X column anchors when present
    const xAnchors: number[] = [];
    for (const line of lines) {
      for (const cell of line.cells) {
        if (!xAnchors.some((ax) => Math.abs(ax - cell.left) <= 22)) {
          xAnchors.push(cell.left);
        }
      }
    }
    xAnchors.sort((a, b) => a - b);

    for (const line of lines) {
      if (line.cells.length === 1 || xAnchors.length <= 1) {
        rowEntries.push({ topPt: line.topPt, cells: line.cells.map((c) => c.text) });
      } else {
        const row = new Array<string>(xAnchors.length).fill('');
        for (const cell of line.cells) {
          let bestIdx = 0;
          let bestDist = Infinity;
          xAnchors.forEach((ax, ai) => {
            const d = Math.abs(ax - cell.left);
            if (d < bestDist) {
              bestDist = d;
              bestIdx = ai;
            }
          });
          row[bestIdx] = row[bestIdx] ? `${row[bestIdx]} ${cell.text}` : cell.text;
        }
        // Trim trailing empty cells
        while (row.length > 1 && row[row.length - 1] === '') row.pop();
        rowEntries.push({ topPt: line.topPt, cells: row });
      }
    }

    for (const blk of explicitBlocks) {
      if (blk.type === 'table') {
        rowEntries.push({ topPt: blk.topPt, cells: [...blk.headers] });
        blk.rows.forEach((r, ri) => {
          rowEntries.push({ topPt: blk.topPt + 0.1 * (ri + 1), cells: [...r] });
        });
      } else if (blk.type === 'list') {
        blk.items.forEach((it, li) => {
          rowEntries.push({
            topPt: blk.topPt + 0.1 * li,
            cells: [blk.ordered ? `${li + 1}. ${it}` : it],
          });
        });
      }
    }

    rowEntries.sort((a, b) => a.topPt - b.topPt);
    const rows = rowEntries.map((e) => e.cells);
    const columnCount = rows.reduce((max, r) => Math.max(max, r.length), 1);

    sheets.push({
      sheetName: pageMeta?.title || `Page ${pageIndex + 1}`,
      pageIndex,
      rows,
      columnCount,
    });
  });

  return {
    name: unit.name || 'Converted Workbook',
    sheets,
  };
}

/**
 * Exports an `IPdfDocumentData` unit into a `.docx`-compatible Univer `IDocumentData`-shaped JSON snapshot.
 */
export function exportPdfToDocxSnapshot(unit: IPdfDocumentData): IPdfDocxDocumentSnapshot {
  const word = convertPdfToWordStructure(unit);
  let dataStream = '';
  const textRuns: IPdfDocxDocumentSnapshot['body']['textRuns'] = [];
  const paragraphs: IPdfDocxDocumentSnapshot['body']['paragraphs'] = [];
  const tables: Array<{ headers: string[]; rows: string[][] }> = [];

  const appendParagraph = (text: string, fontSize = 11, bold = false, headingId?: string) => {
    const clean = text.replace(/[\r\n]/g, ' ');
    const st = dataStream.length;
    dataStream += clean;
    const ed = dataStream.length;
    if (ed > st) {
      textRuns.push({
        st,
        ed,
        ts: {
          fs: fontSize,
          ...(bold ? { bl: 1 } : {}),
        },
      });
    }
    const pIdx = dataStream.length;
    dataStream += '\r';
    paragraphs.push({
      startIndex: pIdx,
      ...(headingId ? { paragraphStyle: { headingId } } : {}),
    });
  };

  for (const blk of word.blocks) {
    if (blk.type === 'heading') {
      appendParagraph(blk.text, blk.fontSize, true, blk.fontSize >= 18 ? 'Heading1' : 'Heading2');
    } else if (blk.type === 'paragraph') {
      appendParagraph(blk.text, blk.fontSize, Boolean(blk.bold));
    } else if (blk.type === 'list') {
      blk.items.forEach((it, idx) => {
        appendParagraph(`${blk.ordered ? `${idx + 1}. ` : '• '}${it}`, 11, false);
      });
    } else if (blk.type === 'table') {
      tables.push({ headers: [...blk.headers], rows: blk.rows.map((r) => [...r]) });
      appendParagraph(blk.headers.join('\t'), 10.5, true);
      for (const row of blk.rows) {
        appendParagraph(row.join('\t'), 10, false);
      }
    } else if (blk.type === 'image') {
      appendParagraph(`[Image: ${blk.altText}]`, 10, false);
    }
  }

  if (paragraphs.length === 0) {
    appendParagraph('', 11, false);
  }

  const sectionIndex = dataStream.length;
  dataStream += '\n';

  return {
    id: `doc-${unit.id || generateRandomId(6)}`,
    title: word.title,
    body: {
      dataStream,
      textRuns,
      paragraphs,
      sectionBreaks: [{ startIndex: sectionIndex }],
      ...(tables.length > 0 ? { tables } : {}),
    },
    documentStyle: {
      pageSize: {
        width: unit.document.pageSize.width,
        height: unit.document.pageSize.height,
      },
      marginTop: 54,
      marginBottom: 54,
      marginLeft: 54,
      marginRight: 54,
    },
  };
}

/**
 * Exports an `IPdfDocumentData` unit into an `.xlsx`-compatible Univer `IWorkbookData`-shaped JSON snapshot.
 */
export function exportPdfToWorkbookSnapshot(unit: IPdfDocumentData): IPdfWorkbookSnapshot {
  const converted = convertPdfToSheetStructure(unit);
  const sheetOrder: string[] = [];
  const sheets: IPdfWorkbookSnapshot['sheets'] = {};

  converted.sheets.forEach((sh, idx) => {
    const sheetId = `sheet-${idx + 1}`;
    sheetOrder.push(sheetId);
    const cellData: Record<number, Record<number, IPdfWorkbookCell>> = {};

    sh.rows.forEach((row, rIdx) => {
      cellData[rIdx] = {};
      row.forEach((rawCell, cIdx) => {
        const trimmed = (rawCell ?? '').trim();
        if (!trimmed) return;
        const cleanedNum = trimmed.replace(/[¥$€£,\s]/g, '');
        const isPureNum = /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(cleanedNum);
        if (isPureNum) {
          cellData[rIdx][cIdx] = { v: Number(cleanedNum), t: 2 };
        } else {
          cellData[rIdx][cIdx] = {
            v: trimmed,
            t: 1,
            ...(rIdx === 0 && sh.rows.length > 1 ? { s: 'headerStyle' } : {}),
          };
        }
      });
    });

    sheets[sheetId] = {
      id: sheetId,
      name: sh.sheetName,
      rowCount: Math.max(50, sh.rows.length + 10),
      columnCount: Math.max(12, sh.columnCount + 4),
      cellData,
    };
  });

  return {
    id: `wb-${unit.id || generateRandomId(6)}`,
    name: converted.name,
    appVersion: '1.6.204',
    sheetOrder,
    styles: {
      headerStyle: {
        bl: 1,
        bg: { rgb: '#F9FAFB' },
      },
    },
    sheets,
  };
}

const CRC32_TABLE = (() => {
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

function crc32Bytes(data: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    crc = CRC32_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

/**
 * Pure-TypeScript PKZIP archive builder (Method 0 STORE, zero Node `zlib`/`fs` dependencies).
 */
function buildPureZipArchive(entries: Array<{ path: string; data: Uint8Array }>): Uint8Array {
  const enc = new TextEncoder();
  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = enc.encode(entry.path);
    const data = entry.data;
    const crc = crc32Bytes(data);

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true); // Local file header signature
    lv.setUint16(4, 20, true); // Version needed to extract (2.0)
    lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
    lv.setUint16(8, 0, true); // Compression method 0 (STORE)
    lv.setUint16(10, 0, true); // Mod time
    lv.setUint16(12, 0x21, true); // Mod date
    lv.setUint32(14, crc, true);
    lv.setUint32(18, data.byteLength, true);
    lv.setUint32(22, data.byteLength, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true); // Central directory signature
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

  const centralSize = centralParts.reduce((s, p) => s + p.byteLength, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true); // End of central directory signature
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const totalLen = offset + centralSize + eocd.byteLength;
  const out = new Uint8Array(totalLen);
  let pos = 0;
  for (const p of localParts) {
    out.set(p, pos);
    pos += p.byteLength;
  }
  for (const p of centralParts) {
    out.set(p, pos);
    pos += p.byteLength;
  }
  out.set(eocd, pos);
  return out;
}

function escapeOpenXml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Pure-TS synchronous `.docx` OpenXML WordprocessingML ZIP archive generator directly from an `IPdfDocumentData` unit.
 */
export function convertPdfUnitToDocxBytes(unit: IPdfDocumentData): Uint8Array {
  const word = convertPdfToWordStructure(unit);
  const enc = new TextEncoder();

  const bodyXmlParts: string[] = [];
  for (const blk of word.blocks) {
    if (blk.type === 'heading' || blk.type === 'paragraph') {
      const halfPt = Math.round((blk.fontSize || 11) * 2);
      const pPr =
        blk.type === 'heading'
          ? `<w:pPr><w:pStyle w:val="${blk.fontSize >= 18 ? 'Heading1' : 'Heading2'}"/></w:pPr>`
          : '';
      const rPr = `<w:rPr>${blk.bold ? '<w:b/>' : ''}<w:sz w:val="${halfPt}"/></w:rPr>`;
      bodyXmlParts.push(
        `<w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${escapeOpenXml(blk.text)}</w:t></w:r></w:p>`
      );
    } else if (blk.type === 'list') {
      blk.items.forEach((it, idx) => {
        const prefix = blk.ordered ? `${idx + 1}. ` : '• ';
        bodyXmlParts.push(
          `<w:p><w:r><w:t xml:space="preserve">${escapeOpenXml(`${prefix}${it}`)}</w:t></w:r></w:p>`
        );
      });
    } else if (blk.type === 'table') {
      const allRows = [blk.headers, ...blk.rows];
      const tblPr =
        '<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders></w:tblPr>';
      const trXml = allRows
        .map(
          (row, rIdx) =>
            `<w:tr>${row
              .map(
                (cell) =>
                  `<w:tc>${
                    rIdx === 0
                      ? '<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/></w:tcPr>'
                      : ''
                  }<w:p><w:r>${rIdx === 0 ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${escapeOpenXml(cell)}</w:t></w:r></w:p></w:tc>`
              )
              .join('')}</w:tr>`
        )
        .join('');
      bodyXmlParts.push(`<w:tbl>${tblPr}${trXml}</w:tbl>`);
    } else if (blk.type === 'image') {
      bodyXmlParts.push(
        `<w:p><w:r><w:t xml:space="preserve">${escapeOpenXml(`[Image: ${blk.altText}]`)}</w:t></w:r></w:p>`
      );
    }
  }

  const wTwips = Math.round(unit.document.pageSize.width * 20);
  const hTwips = Math.round(unit.document.pageSize.height * 20);
  const documentXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">',
    '  <w:body>',
    ...bodyXmlParts.map((p) => `    ${p}`),
    `    <w:sectPr><w:pgSz w:w="${wTwips}" w:h="${hTwips}"/></w:sectPr>`,
    '  </w:body>',
    '</w:document>',
  ].join('\n');

  const stylesXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">',
    '  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>',
    '  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>',
    '  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>',
    '</w:styles>',
  ].join('\n');

  const docRelsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    '</Relationships>',
  ].join('\n');

  const contentTypesXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '  <Default Extension="xml" ContentType="application/xml"/>',
    '  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
    '  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
    '</Types>',
  ].join('\n');

  const relsXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>',
    '</Relationships>',
  ].join('\n');

  return buildPureZipArchive([
    { path: '[Content_Types].xml', data: enc.encode(contentTypesXml) },
    { path: '_rels/.rels', data: enc.encode(relsXml) },
    { path: 'word/document.xml', data: enc.encode(documentXml) },
    { path: 'word/styles.xml', data: enc.encode(stylesXml) },
    { path: 'word/_rels/document.xml.rels', data: enc.encode(docRelsXml) },
  ]);
}

/**
 * Pure-TS `.docx` OpenXML ZIP archive generator from either raw `Uint8Array` PDF bytes or an `IPdfDocumentData` unit.
 */
export async function convertPdfBytesToDocxBytes(
  input: Uint8Array | IPdfDocumentData,
  options?: IPdfImportBytesOptions
): Promise<Uint8Array> {
  const unit = input instanceof Uint8Array ? await importPdfBytesToUnit(input, options) : input;
  return convertPdfUnitToDocxBytes(unit);
}

function escapeCsvCell(val: string): string {
  if (/[",\r\n]/.test(val)) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

/**
 * Synchronous RFC 4180 CSV serializer from an `IPdfDocumentData` unit.
 */
export function convertPdfUnitToCsv(unit: IPdfDocumentData): string {
  const sheetStruct = convertPdfToSheetStructure(unit);
  const lines: string[] = [];
  for (const sh of sheetStruct.sheets) {
    for (const row of sh.rows) {
      lines.push(row.map((c) => escapeCsvCell(c ?? '')).join(','));
    }
  }
  return lines.join('\n');
}

/**
 * Converts either raw `Uint8Array` PDF bytes or an `IPdfDocumentData` unit into RFC 4180 CSV text.
 */
export async function convertPdfBytesToCsv(
  input: Uint8Array | IPdfDocumentData
): Promise<string> {
  const unit = input instanceof Uint8Array ? await importAcroFormPdfToUnit(input) : input;
  return convertPdfUnitToCsv(unit);
}

// ============================================================================
// OCR Adapter SPI (`IPdfOcrAdapter`)
// ============================================================================

export interface IPdfOcrRecognizedBlock {
  text: string;
  xMm: number;
  yMm: number;
  widthMm: number;
  heightMm: number;
  confidence: number;
}

export interface IPdfOcrPageInfo {
  unitId: string;
  pageId: string;
  pageIndex: number;
  widthMm: number;
  heightMm: number;
  sourceDataUri?: string;
  snapshot: IPdfDocumentData;
}

export interface IPdfOcrAdapter {
  name?: string;
  recognizePage: (pageInfo: IPdfOcrPageInfo) => Promise<IPdfOcrRecognizedBlock[]> | IPdfOcrRecognizedBlock[];
}

let defaultRegisteredOcrAdapter: IPdfOcrAdapter | null = null;

/**
 * Registers a pluggable OCR recognition adapter (e.g. Tesseract.js / PaddleOCR / Cloud Vision bridge).
 */
export function registerOcrAdapter(adapter: IPdfOcrAdapter): void {
  defaultRegisteredOcrAdapter = adapter;
}

export function getRegisteredOcrAdapter(): IPdfOcrAdapter | null {
  return defaultRegisteredOcrAdapter;
}

/**
 * Applies OCR recognition on `pageIndex` using `adapter` (or the registered global `IPdfOcrAdapter`),
 * injecting either searchable invisible `3 Tr` spans (`'searchable'`) or editable `TEXT` boxes (`'editable'`).
 */
export async function applyOcrToUnitPage(
  unit: IPdfDocumentData,
  pageIndex: number,
  mode: 'searchable' | 'editable',
  adapter?: IPdfOcrAdapter
): Promise<{ unit: IPdfDocumentData; blocks: IPdfOcrRecognizedBlock[] }> {
  const activeAdapter = adapter ?? defaultRegisteredOcrAdapter;
  if (!activeAdapter) {
    throw new Error('[UniverPdfs] No IPdfOcrAdapter registered. Call registerOcrAdapter(adapter) first.');
  }

  const pageId = unit.document.pageOrder[pageIndex];
  if (!pageId) {
    throw new Error(`[UniverPdfs] Page index ${pageIndex} out of range.`);
  }

  const pageMeta = unit.document.pages[pageId];
  const pSize = pageMeta?.pageSize ?? unit.document.pageSize;

  const blocks = await activeAdapter.recognizePage({
    unitId: unit.id,
    pageId,
    pageIndex,
    widthMm: ptToMm(pSize.width),
    heightMm: ptToMm(pSize.height),
    sourceDataUri: unit.sourceDocumentRef?.dataUri,
    snapshot: Tools.deepClone(unit),
  });

  const next = Tools.deepClone(unit);
  if (!next.editState.elementsByPage[pageId]) next.editState.elementsByPage[pageId] = {};
  if (!next.editState.elementOrderByPage[pageId]) next.editState.elementOrderByPage[pageId] = [];

  if (mode === 'searchable') {
    const rawMap = Tools.deepClone(
      next.metadata?.nativeTextSpansByPage ?? next.editState.nativeTextSpansByPage ?? {}
    );
    if (!rawMap[pageId]) rawMap[pageId] = [];

    for (const blk of blocks) {
      if (!blk.text?.trim()) continue;
      const heightPt = Math.max(8, mmToPt(blk.heightMm || 5));
      const span: IPdfNativeTextSpan = {
        id: `ocr-span-${generateRandomId(6)}`,
        pageId,
        pageIndex,
        text: blk.text.trim(),
        left: mmToPt(blk.xMm),
        top: mmToPt(blk.yMm),
        width: Math.max(8, mmToPt(blk.widthMm || 20)),
        height: heightPt,
        fontSize: Math.round(Math.max(6, heightPt * 0.78) * 10) / 10,
        ocrSearchable: true,
        confidence: blk.confidence,
      };
      rawMap[pageId].push(span);
    }

    next.editState.nativeTextSpansByPage = Tools.deepClone(rawMap);
    next.metadata = {
      ...(next.metadata ?? {}),
      nativeTextSpansByPage: Tools.deepClone(rawMap),
    };
  } else {
    for (const blk of blocks) {
      if (!blk.text?.trim()) continue;
      const elId = `ocr-el-${generateRandomId(6)}`;
      const heightPt = Math.max(12, mmToPt(blk.heightMm || 6));
      const fontSize = Math.round(Math.max(8, Math.min(24, heightPt * 0.72)) * 10) / 10;
      next.editState.elementsByPage[pageId][elId] = {
        id: elId,
        type: PdfElementType.TEXT,
        name: 'OCR Text',
        content: blk.text.trim(),
        metadata: {
          ocrConfidence: blk.confidence,
        },
        style: {
          fontSize,
          color: '#1B1C1F',
          backgroundColor: '#FFFFFF',
          padding: 1,
          lineHeight: 1.2,
        },
        transform: {
          left: mmToPt(blk.xMm),
          top: mmToPt(blk.yMm),
          width: Math.max(16, mmToPt(blk.widthMm || 24)),
          height: heightPt,
          angle: 0,
        },
      };
      next.editState.elementOrderByPage[pageId].push(elId);
    }
  }

  next.rev = (next.rev || 1) + 1;
  return { unit: next, blocks };
}

// ============================================================================
// Metadata Sanitization, Stream Optimization & Action Wizard Batch Pipeline
// ============================================================================

export interface IPdfSanitizeOptions {
  stripComments?: boolean;
  stripAttachments?: boolean;
  stripAuthorHistory?: boolean;
  stripScripts?: boolean;
  stripSampleData?: boolean;
}

/**
 * Permanently strips hidden metadata, author history, review annotations/comments,
 * embedded scripts (`javascript:` URLs & `<script>` SVG nodes), and sensitive file attachments.
 */
export function sanitizePdfUnit(
  unit: IPdfDocumentData,
  options?: IPdfSanitizeOptions
): IPdfDocumentData {
  const stripComments = options?.stripComments !== false;
  const stripAttachments = options?.stripAttachments !== false;
  const stripAuthorHistory = options?.stripAuthorHistory !== false;
  const stripScripts = options?.stripScripts !== false;
  const stripSampleData = Boolean(options?.stripSampleData);

  const next = Tools.deepClone(unit);

  if (stripAttachments) {
    delete next.attachments;
  }
  // Content/metadata changed -> invalidate previous signature envelope
  delete next.signatureEnvelope;

  const prevMeta = next.metadata ?? {};
  const cleanMeta: Record<string, unknown> = {};

  const allowedMetaKeys = new Set([
    'datasets',
    ...(stripSampleData ? [] : ['sampleData']),
    'watermarkText',
    'watermarkConfig',
    'headerFooterConfig',
    'excludeBasePdfOnExport',
    'startPageNumber',
    'nativeTextSpansByPage',
    'bookmarks',
    'batesConfig',
    'pdfACompliant',
    'accessibilityTagged',
    'importedAcroFormBase',
    'basePdf',
    ...(stripAttachments ? [] : ['attachments']),
  ]);

  for (const [k, v] of Object.entries(prevMeta)) {
    if (!stripAuthorHistory || allowedMetaKeys.has(k)) {
      cleanMeta[k] = v;
    }
  }
  cleanMeta.sanitized = true;

  // Purge suppressed source spans permanently
  if (cleanMeta.nativeTextSpansByPage && typeof cleanMeta.nativeTextSpansByPage === 'object') {
    const suppressedSet = new Set(next.editState.suppressedSourceIds ?? []);
    const spansObj = cleanMeta.nativeTextSpansByPage as Record<string, IPdfNativeTextSpan[]>;
    for (const pid of Object.keys(spansObj)) {
      spansObj[pid] = (spansObj[pid] ?? []).filter((s) => !s.suppressed && !suppressedSet.has(s.id));
    }
    next.editState.nativeTextSpansByPage = Tools.deepClone(spansObj);
  }
  next.metadata = cleanMeta as IPdfDocumentData['metadata'];

  // Strip annotations, author metadata, and embedded scripts across all pages
  for (const pid of next.document.pageOrder) {
    const pageMap = next.editState.elementsByPage[pid] ?? {};
    const removedIds = new Set<string>();

    for (const [elId, el] of Object.entries(pageMap)) {
      if (stripComments && el.type === PdfElementType.ANNOTATION) {
        delete pageMap[elId];
        removedIds.add(elId);
        continue;
      }
      if (stripScripts) {
        if (el.linkUrl && /^\s*(?:javascript|vbscript|data):/i.test(el.linkUrl)) {
          delete el.linkUrl;
        }
        if (el.type === PdfElementType.SVG && el.svgContent) {
          el.svgContent = el.svgContent
            .replace(/<script[\s\S]*?<\/script>/gi, '')
            .replace(/\son\w+\s*=\s*(?:"[^"]*"|'[^']*')/gi, '');
        }
      }
      if (stripAuthorHistory && el.metadata) {
        const metaCopy = { ...el.metadata };
        delete metaCopy.author;
        delete metaCopy.createdBy;
        delete metaCopy.history;
        delete metaCopy.script;
        delete metaCopy.javascript;
        el.metadata = metaCopy;
      }
    }

    if (removedIds.size > 0) {
      next.editState.elementOrderByPage[pid] = (next.editState.elementOrderByPage[pid] ?? []).filter(
        (id) => !removedIds.has(id)
      );
    }
  }

  next.rev = (next.rev || 1) + 1;
  return next;
}

export interface IPdfSanitizeBytesOptions {
  /** Remove document/page/annotation `/JavaScript` trees, `/S /JavaScript` actions, and `javascript:` URIs (default `true`) */
  removeJavaScript?: boolean;
  /** Remove `/Names -> /EmbeddedFiles` trees, `/AF` associated files, and `/FileAttachment` annotations (default `true`) */
  removeEmbeddedFiles?: boolean;
  /** Remove catalog `/OpenAction`, catalog/page/annotation `/AA`, and `/Launch` / `/SubmitForm` / `/ImportData` actions (default `true`) */
  removeActions?: boolean;
  /** Clear document `/Info` sensitive fields, catalog/page `/Metadata` XMP streams, and `/PieceInfo` (default `true`) */
  clearMetadata?: boolean;
  /** Optional password when input PDF is encrypted */
  password?: string;
}

export interface IPdfSanitizeReport {
  removedJavaScriptCount: number;
  removedEmbeddedFilesCount: number;
  removedActionsCount: number;
  clearedMetadataKeys: string[];
  pageCount: number;
}

function decodePdfNameOrTextSafe(obj: unknown): string {
  if (!obj) return '';
  if (obj instanceof PDFName || obj instanceof PDFString || obj instanceof PDFHexString) {
    return obj.decodeText();
  }
  return '';
}

function countPdfNameTreeEntries(doc: PDFDocument, rootDict: PDFDict): number {
  const visited = new Set<string>();
  let count = 0;

  const walk = (node: PDFDict) => {
    const namesArr = doc.context.lookupMaybe(node.get(PDFName.of('Names')), PDFArray);
    if (namesArr) {
      count += Math.floor(namesArr.size() / 2);
    }
    const kidsArr = doc.context.lookupMaybe(node.get(PDFName.of('Kids')), PDFArray);
    if (kidsArr) {
      for (let i = 0; i < kidsArr.size(); i++) {
        const entry = kidsArr.get(i);
        if (entry instanceof PDFRef) {
          const refKey = `${entry.objectNumber}:${entry.generationNumber}`;
          if (visited.has(refKey)) continue;
          visited.add(refKey);
        }
        const childDict = doc.context.lookupMaybe(entry, PDFDict);
        if (childDict) walk(childDict);
      }
    }
  };

  walk(rootDict);
  return Math.max(1, count);
}

function isJsActionDict(doc: PDFDocument, actionDict: PDFDict | undefined, depth = 0): boolean {
  if (!actionDict || depth > 8) return false;
  const sType = decodePdfNameOrTextSafe(actionDict.get(PDFName.of('S')));
  if (sType === 'JavaScript' || actionDict.get(PDFName.of('JS')) !== undefined) {
    return true;
  }
  if (sType === 'URI') {
    const uriVal = decodePdfNameOrTextSafe(actionDict.get(PDFName.of('URI')));
    if (/^\s*(?:javascript|vbscript):/i.test(uriVal)) {
      return true;
    }
  }
  const nextObj = actionDict.get(PDFName.of('Next'));
  if (nextObj) {
    const nextDict = doc.context.lookupMaybe(nextObj, PDFDict);
    if (nextDict && isJsActionDict(doc, nextDict, depth + 1)) return true;
    const nextArr = doc.context.lookupMaybe(nextObj, PDFArray);
    if (nextArr) {
      for (let i = 0; i < nextArr.size(); i++) {
        const subDict = doc.context.lookupMaybe(nextArr.get(i), PDFDict);
        if (subDict && isJsActionDict(doc, subDict, depth + 1)) return true;
      }
    }
  }
  return false;
}

function isActiveExecutableActionDict(doc: PDFDocument, actionDict: PDFDict | undefined): boolean {
  if (!actionDict) return false;
  if (isJsActionDict(doc, actionDict)) return true;
  const sType = decodePdfNameOrTextSafe(actionDict.get(PDFName.of('S')));
  if (
    sType === 'Launch' ||
    sType === 'SubmitForm' ||
    sType === 'ImportData' ||
    sType === 'ResetForm' ||
    sType === 'Sound' ||
    sType === 'Movie' ||
    sType === 'Rendition' ||
    sType === 'RichMediaExecute'
  ) {
    return true;
  }
  if (sType === 'URI') {
    const uriVal = decodePdfNameOrTextSafe(actionDict.get(PDFName.of('URI')));
    if (/^\s*(?:javascript|vbscript|data):/i.test(uriVal)) {
      return true;
    }
  }
  return false;
}

function sweepUnreferencedObjects(doc: PDFDocument): void {
  const reachable = new Set<string>();
  const refKey = (r: PDFRef) => `${r.objectNumber}:${r.generationNumber}`;

  const visit = (node: unknown) => {
    if (!node) return;
    if (node instanceof PDFRef) {
      const k = refKey(node);
      if (reachable.has(k)) return;
      reachable.add(k);
      visit(doc.context.lookup(node));
      return;
    }
    if (node instanceof PDFDict) {
      for (const [, val] of node.entries()) {
        visit(val);
      }
      return;
    }
    if (node instanceof PDFArray) {
      for (let i = 0; i < node.size(); i++) {
        visit(node.get(i));
      }
      return;
    }
    if (node instanceof PDFRawStream || node instanceof PDFStream) {
      visit(node.dict);
    }
  };

  visit(doc.context.trailerInfo.Root);
  visit(doc.context.trailerInfo.Info);
  visit(doc.context.trailerInfo.Encrypt);

  for (const [ref] of doc.context.enumerateIndirectObjects()) {
    if (!reachable.has(refKey(ref))) {
      doc.context.delete(ref);
    }
  }
}

/**
 * Binary-level PDF sanitizer (`Uint8Array -> Uint8Array`) that inspects and removes active content
 * (`/OpenAction`, `/AA`, `/Names -> /JavaScript`, `/Names -> /EmbeddedFiles`, `/Launch` & `/JavaScript` annotations)
 * as well as sensitive document metadata (`/Info` fields, `/Metadata` XMP streams, and `/PieceInfo`).
 */
export async function sanitizePdfBytes(
  pdfBytes: Uint8Array,
  options?: IPdfSanitizeBytesOptions
): Promise<{ bytes: Uint8Array; report: IPdfSanitizeReport }> {
  const removeJavaScript = options?.removeJavaScript !== false;
  const removeEmbeddedFiles = options?.removeEmbeddedFiles !== false;
  const removeActions = options?.removeActions !== false;
  const clearMetadata = options?.clearMetadata !== false;

  const unlockedBytes = await verifyAndDecryptPdfBytes(pdfBytes, options?.password);
  const doc = await PDFDocument.load(unlockedBytes, {
    ignoreEncryption: true,
    updateMetadata: false,
  });

  let removedJavaScriptCount = 0;
  let removedEmbeddedFilesCount = 0;
  let removedActionsCount = 0;
  const clearedMetadataSet = new Set<string>();

  const sanitizeAdditionalActionsDict = (ownerDict: PDFDict) => {
    const aaRaw = ownerDict.get(PDFName.of('AA'));
    if (aaRaw === undefined) return;
    const aaDict = doc.context.lookupMaybe(aaRaw, PDFDict);
    if (aaDict) {
      const entries = Array.from(aaDict.entries());
      let removedAnyInAa = false;
      for (const [entryKey, entryVal] of entries) {
        const actDict = doc.context.lookupMaybe(entryVal, PDFDict);
        const isJs = isJsActionDict(doc, actDict);
        if ((isJs && removeJavaScript) || removeActions) {
          if (isJs && removeJavaScript) removedJavaScriptCount++;
          if (removeActions) removedActionsCount++;
          aaDict.delete(entryKey);
          removedAnyInAa = true;
        }
      }
      if (removeActions || (removedAnyInAa && Array.from(aaDict.entries()).length === 0)) {
        if (removeActions && entries.length === 0) {
          removedActionsCount++;
        }
        ownerDict.delete(PDFName.of('AA'));
      }
    } else if (removeActions) {
      removedActionsCount++;
      ownerDict.delete(PDFName.of('AA'));
    }
  };

  // 1. Document Catalog `/OpenAction` & `/AA`
  const openActionRaw = doc.catalog.get(PDFName.of('OpenAction'));
  if (openActionRaw !== undefined) {
    const openActionDict = doc.context.lookupMaybe(openActionRaw, PDFDict);
    const isJs = isJsActionDict(doc, openActionDict);
    if ((isJs && removeJavaScript) || removeActions) {
      if (isJs && removeJavaScript) removedJavaScriptCount++;
      if (removeActions) removedActionsCount++;
      doc.catalog.delete(PDFName.of('OpenAction'));
    }
  }
  sanitizeAdditionalActionsDict(doc.catalog);

  // 2. Document Catalog `/Names -> /JavaScript` & `/EmbeddedFiles`
  const namesDict = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('Names')), PDFDict);
  if (namesDict) {
    if (removeJavaScript) {
      const jsRaw = namesDict.get(PDFName.of('JavaScript'));
      if (jsRaw !== undefined) {
        const jsTree = doc.context.lookupMaybe(jsRaw, PDFDict);
        removedJavaScriptCount += jsTree ? countPdfNameTreeEntries(doc, jsTree) : 1;
        namesDict.delete(PDFName.of('JavaScript'));
      }
    }
    if (removeEmbeddedFiles) {
      const efRaw = namesDict.get(PDFName.of('EmbeddedFiles'));
      if (efRaw !== undefined) {
        const efTree = doc.context.lookupMaybe(efRaw, PDFDict);
        removedEmbeddedFilesCount += efTree ? countPdfNameTreeEntries(doc, efTree) : 1;
        namesDict.delete(PDFName.of('EmbeddedFiles'));
      }
    }
    if (Array.from(namesDict.entries()).length === 0) {
      doc.catalog.delete(PDFName.of('Names'));
    }
  }

  // Direct catalog `/JavaScript` or `/AF` fallbacks
  if (removeJavaScript && doc.catalog.get(PDFName.of('JavaScript')) !== undefined) {
    const directJs = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('JavaScript')), PDFDict);
    removedJavaScriptCount += directJs ? countPdfNameTreeEntries(doc, directJs) : 1;
    doc.catalog.delete(PDFName.of('JavaScript'));
  }
  if (removeEmbeddedFiles && doc.catalog.get(PDFName.of('AF')) !== undefined) {
    const afArr = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('AF')), PDFArray);
    if (afArr && removedEmbeddedFilesCount === 0) {
      removedEmbeddedFilesCount += afArr.size();
    }
    doc.catalog.delete(PDFName.of('AF'));
  }

  // 3. AcroForm field-level `/AA` and `/A`
  const visitedFieldRefs = new Set<string>();
  const sanitizeFieldTree = (fieldsArr: PDFArray | undefined) => {
    if (!fieldsArr) return;
    for (let i = 0; i < fieldsArr.size(); i++) {
      const item = fieldsArr.get(i);
      if (item instanceof PDFRef) {
        const fk = `${item.objectNumber}:${item.generationNumber}`;
        if (visitedFieldRefs.has(fk)) continue;
        visitedFieldRefs.add(fk);
      }
      const fDict = doc.context.lookupMaybe(item, PDFDict);
      if (!fDict) continue;
      sanitizeAdditionalActionsDict(fDict);
      const actRaw = fDict.get(PDFName.of('A'));
      if (actRaw !== undefined) {
        const actDict = doc.context.lookupMaybe(actRaw, PDFDict);
        const isJs = isJsActionDict(doc, actDict);
        const isExec = isActiveExecutableActionDict(doc, actDict);
        if ((isJs && removeJavaScript) || (isExec && removeActions)) {
          if (isJs && removeJavaScript) removedJavaScriptCount++;
          if (removeActions) removedActionsCount++;
          fDict.delete(PDFName.of('A'));
        }
      }
      sanitizeFieldTree(doc.context.lookupMaybe(fDict.get(PDFName.of('Kids')), PDFArray));
    }
  };
  const acroFormDict = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('AcroForm')), PDFDict);
  if (acroFormDict) {
    sanitizeFieldTree(doc.context.lookupMaybe(acroFormDict.get(PDFName.of('Fields')), PDFArray));
  }

  // 4. Page-level `/AA`, `/Annots` (`/A`, `/AA`, `/FileAttachment`), `/Metadata`, & `/PieceInfo`
  const pages = doc.getPages();
  const visitedAnnotRefs = new Set<string>();

  for (const page of pages) {
    sanitizeAdditionalActionsDict(page.node);

    const annotsArr = page.node.Annots();
    if (annotsArr) {
      for (let ai = annotsArr.size() - 1; ai >= 0; ai--) {
        const annotEntry = annotsArr.get(ai);
        if (annotEntry instanceof PDFRef) {
          const ak = `${annotEntry.objectNumber}:${annotEntry.generationNumber}`;
          if (visitedAnnotRefs.has(ak)) continue;
          visitedAnnotRefs.add(ak);
          // Skip if already sanitized as an AcroForm field widget above
          if (visitedFieldRefs.has(ak)) continue;
        }
        const annotDict = doc.context.lookupMaybe(annotEntry, PDFDict);
        if (!annotDict) continue;

        const subtype = decodePdfNameOrTextSafe(annotDict.get(PDFName.of('Subtype')));
        if (removeEmbeddedFiles && subtype === 'FileAttachment') {
          removedEmbeddedFilesCount++;
          annotsArr.remove(ai);
          continue;
        }

        sanitizeAdditionalActionsDict(annotDict);

        const actionRaw = annotDict.get(PDFName.of('A'));
        if (actionRaw !== undefined) {
          const actionDict = doc.context.lookupMaybe(actionRaw, PDFDict);
          const isJs = isJsActionDict(doc, actionDict);
          const isExec = isActiveExecutableActionDict(doc, actionDict);
          if ((isJs && removeJavaScript) || (isExec && removeActions)) {
            if (isJs && removeJavaScript) removedJavaScriptCount++;
            if (removeActions) removedActionsCount++;
            annotDict.delete(PDFName.of('A'));
          }
        }
      }
      if (annotsArr.size() === 0) {
        page.node.delete(PDFName.of('Annots'));
      }
    }

    if (clearMetadata) {
      if (page.node.get(PDFName.of('Metadata')) !== undefined) {
        page.node.delete(PDFName.of('Metadata'));
        clearedMetadataSet.add('Metadata');
      }
      if (page.node.get(PDFName.of('PieceInfo')) !== undefined) {
        page.node.delete(PDFName.of('PieceInfo'));
        clearedMetadataSet.add('PieceInfo');
      }
    }
  }

  // 5. Document `/Info` sensitive fields + Catalog `/Metadata` XMP stream & `/PieceInfo`
  if (clearMetadata) {
    const sensitiveInfoKeys = [
      'Author',
      'Creator',
      'Producer',
      'Subject',
      'Keywords',
      'CreationDate',
      'ModDate',
    ];
    const infoDict = doc.context.lookupMaybe(doc.context.trailerInfo.Info, PDFDict);
    if (infoDict) {
      for (const key of sensitiveInfoKeys) {
        if (infoDict.get(PDFName.of(key)) !== undefined) {
          infoDict.delete(PDFName.of(key));
          clearedMetadataSet.add(key);
        }
      }
      for (const [kName] of Array.from(infoDict.entries())) {
        const kStr = kName.decodeText();
        if (kStr !== 'Title') {
          infoDict.delete(kName);
          clearedMetadataSet.add(kStr);
        }
      }
    }

    if (doc.catalog.get(PDFName.of('Metadata')) !== undefined) {
      doc.catalog.delete(PDFName.of('Metadata'));
      clearedMetadataSet.add('Metadata');
    }
    if (doc.catalog.get(PDFName.of('PieceInfo')) !== undefined) {
      doc.catalog.delete(PDFName.of('PieceInfo'));
      clearedMetadataSet.add('PieceInfo');
    }
  }

  sweepUnreferencedObjects(doc);

  const sanitizedBytes = await doc.save({
    useObjectStreams: false,
    updateFieldAppearances: false,
  });

  return {
    bytes: sanitizedBytes,
    report: {
      removedJavaScriptCount,
      removedEmbeddedFilesCount,
      removedActionsCount,
      clearedMetadataKeys: Array.from(clearedMetadataSet),
      pageCount: pages.length,
    },
  };
}

export interface IPdfOptimizeUnitOptions {
  deduplicateResources?: boolean;
  pruneUnusedResources?: boolean;
  pruneOrphanedPages?: boolean;
}

/**
 * Optimizes an `IPdfDocumentData` unit by deduplicating inline image Data URIs into shared
 * `resourceBindings`, pruning unreferenced resources, and cleaning orphaned page state.
 */
export function optimizePdfUnit(
  unit: IPdfDocumentData,
  options?: IPdfOptimizeUnitOptions
): IPdfDocumentData {
  const dedup = options?.deduplicateResources !== false;
  const pruneRes = options?.pruneUnusedResources !== false;
  const prunePages = options?.pruneOrphanedPages !== false;

  const next = Tools.deepClone(unit);
  const validPageSet = new Set(next.document.pageOrder);

  if (prunePages) {
    for (const pid of Object.keys(next.document.pages)) {
      if (!validPageSet.has(pid)) delete next.document.pages[pid];
    }
    for (const pid of Object.keys(next.editState.elementsByPage)) {
      if (!validPageSet.has(pid)) delete next.editState.elementsByPage[pid];
    }
    for (const pid of Object.keys(next.editState.elementOrderByPage)) {
      if (!validPageSet.has(pid)) delete next.editState.elementOrderByPage[pid];
    }
  }

  if (!next.resourceBindings) next.resourceBindings = {};
  const hashToResId = new Map<string, string>();
  const oldResIdToCanonical = new Map<string, string>();

  if (dedup) {
    for (const [resId, res] of Object.entries(next.resourceBindings)) {
      const digest = sha256HexSync(`${res.type}|${res.mimeType}|${res.dataUri}`);
      const existing = hashToResId.get(digest);
      if (existing) {
        oldResIdToCanonical.set(resId, existing);
      } else {
        hashToResId.set(digest, resId);
        oldResIdToCanonical.set(resId, resId);
      }
    }

    for (const pid of next.document.pageOrder) {
      const map = next.editState.elementsByPage[pid] ?? {};
      for (const el of Object.values(map)) {
        if (el.type !== PdfElementType.IMAGE) continue;
        if (el.resourceId && oldResIdToCanonical.has(el.resourceId)) {
          el.resourceId = oldResIdToCanonical.get(el.resourceId);
        } else if (el.src && el.src.startsWith('data:image/') && el.src.length > 24) {
          const mimeMatch = el.src.match(/^data:([^;,]+)/);
          const mimeType = mimeMatch?.[1] || 'image/png';
          const digest = sha256HexSync(`image|${mimeType}|${el.src}`);
          let targetResId = hashToResId.get(digest);
          if (!targetResId) {
            targetResId = `res-${digest.slice(0, 10)}`;
            next.resourceBindings[targetResId] = {
              id: targetResId,
              type: 'image',
              mimeType,
              dataUri: el.src,
            };
            hashToResId.set(digest, targetResId);
          }
          el.resourceId = targetResId;
          el.src = '';
        }
      }
    }
  }

  if (pruneRes && next.resourceBindings) {
    const referencedResIds = new Set<string>();
    for (const pid of next.document.pageOrder) {
      const map = next.editState.elementsByPage[pid] ?? {};
      for (const el of Object.values(map)) {
        if (el.type === PdfElementType.IMAGE && el.resourceId) {
          referencedResIds.add(el.resourceId);
        }
      }
    }
      for (const resId of Object.keys(next.resourceBindings)) {
        if (!referencedResIds.has(resId)) {
          delete next.resourceBindings[resId];
        }
      }
    }

  next.rev = (next.rev || 1) + 1;
  return next;
}

export type IPdfBatchAction =
  | { type: 'rotatePages'; rotation: PdfPageRotation; pageIndices?: number[] }
  | { type: 'addWatermark'; text: string; opacity?: number; color?: string; fontSize?: number; angle?: number }
  | {
      type: 'applyBatesNumbering';
      prefix?: string;
      suffix?: string;
      startNumber?: number;
      digits?: number;
      position?: PdfBatesPosition;
      continueAcrossFiles?: boolean;
    }
  | { type: 'redactRegex'; pattern: string; flags?: string; overlayLabel?: string; fillColor?: string }
  | ({ type: 'sanitizeMetadata' } & IPdfSanitizeOptions)
  | { type: 'flattenForms' }
  | ({ type: 'optimizeSize' } & IPdfOptimizeUnitOptions);

export interface IPdfBatchPipelineFileInput {
  name: string;
  unit?: IPdfDocumentData;
  pdfBytes?: Uint8Array;
}

export interface IPdfBatchPipelineItemResult {
  name: string;
  unit: IPdfDocumentData;
  pdfBytes: Uint8Array;
  appliedActions: string[];
  byteLength: number;
}

function applyRedactRegexOnUnit(
  unit: IPdfDocumentData,
  pattern: string,
  flags = 'gi',
  overlayLabel = '[REDACTED]',
  fillColor = '#000000'
): IPdfDocumentData {
  const next = Tools.deepClone(unit);
  const safeFlags = flags.includes('g') ? flags : `${flags}g`;
  const re = new RegExp(pattern, safeFlags);

  const rawSpansMap = Tools.deepClone(
    next.metadata?.nativeTextSpansByPage ?? next.editState.nativeTextSpansByPage ?? {}
  );
  const suppressed = new Set(next.editState.suppressedSourceIds ?? []);

  for (const pid of next.document.pageOrder) {
    if (!next.editState.elementsByPage[pid]) next.editState.elementsByPage[pid] = {};
    if (!next.editState.elementOrderByPage[pid]) next.editState.elementOrderByPage[pid] = [];
    const pageMap = next.editState.elementsByPage[pid];
    const pageOrder = next.editState.elementOrderByPage[pid];

    for (const el of Object.values(pageMap)) {
      if (el.hidden || el.type !== PdfElementType.TEXT) continue;
      if (re.test(el.content)) {
        re.lastIndex = 0;
        const redId = `redact-${generateRandomId(6)}`;
        pageMap[redId] = {
          id: redId,
          type: PdfElementType.REDACTION,
          name: 'Batch Redaction',
          fillColor,
          overlayLabel,
          transform: { ...el.transform },
        };
        pageOrder.push(redId);
      }
      re.lastIndex = 0;
    }

    for (const span of rawSpansMap[pid] ?? []) {
      if (span.suppressed || suppressed.has(span.id)) continue;
      if (re.test(span.text)) {
        re.lastIndex = 0;
        const redId = `redact-${generateRandomId(6)}`;
        pageMap[redId] = {
          id: redId,
          type: PdfElementType.REDACTION,
          name: 'Batch Redaction',
          fillColor,
          overlayLabel,
          transform: {
            left: Math.max(0, span.left - 1),
            top: Math.max(0, span.top - 1),
            width: span.width + 4,
            height: span.height + 3,
            angle: 0,
          },
        };
        pageOrder.push(redId);
      }
      re.lastIndex = 0;
    }
  }

  return next;
}

function flattenFormsOnUnit(unit: IPdfDocumentData): IPdfDocumentData {
  const next = Tools.deepClone(unit);
  for (const pid of next.document.pageOrder) {
    const map = next.editState.elementsByPage[pid] ?? {};
    for (const [id, el] of Object.entries(map)) {
      delete el.fieldKey;
      delete el.formFieldName;
      el.locked = true;
      if (el.type === PdfElementType.SIGNATURE) {
        map[id] = {
          id: el.id,
          type: PdfElementType.TEXT,
          name: el.name || 'Flattened Signature',
          locked: true,
          content: el.signerName ? `Signed: ${el.signerName}` : (el.label ?? 'Signature'),
          style: {
            fontSize: 10,
            color: '#1B1C1F',
            borderColor: '#94A3B8',
            borderWidth: 0.75,
            padding: 3,
          },
          transform: { ...el.transform },
        };
      }
    }
  }
  if (next.metadata) {
    delete next.metadata.importedAcroFormBase;
  }
  return next;
}

/**
 * Executes a sequential multi-file Action Wizard pipeline (`rotatePages`, `addWatermark`,
 * `applyBatesNumbering`, `redactRegex`, `sanitizeMetadata`, `flattenForms`, `optimizeSize`).
 */
export async function runPdfBatchPipeline(
  files: IPdfBatchPipelineFileInput[],
  actions: IPdfBatchAction[],
  baseExportOptions?: IPdfExportOptions
): Promise<IPdfBatchPipelineItemResult[]> {
  const results: IPdfBatchPipelineItemResult[] = [];
  let runningBatesCursor: number | null = null;

  for (const file of files) {
    let workingUnit: IPdfDocumentData;
    if (file.unit) {
      workingUnit = Tools.deepClone(file.unit);
    } else if (file.pdfBytes) {
      workingUnit = await importAcroFormPdfToUnit(file.pdfBytes, { title: file.name });
    } else {
      throw new Error(`[UniverPdfs] Batch file "${file.name}" must supply either unit or pdfBytes.`);
    }

    let interactiveForm = baseExportOptions?.interactiveForm ?? false;
    let optimizeExportStreams = Boolean(baseExportOptions?.optimizeSize);
    const appliedActions: string[] = [];

    for (const action of actions) {
      appliedActions.push(action.type);
      switch (action.type) {
        case 'rotatePages': {
          const targetSet = action.pageIndices ? new Set(action.pageIndices) : null;
          workingUnit.document.pageOrder.forEach((pid, idx) => {
            if (targetSet && !targetSet.has(idx)) return;
            const pg = workingUnit.document.pages[pid];
            if (!pg) return;
            pg.rotation = ((((pg.rotation ?? 0) + action.rotation) % 360 + 360) % 360) as PdfPageRotation;
          });
          break;
        }
        case 'addWatermark': {
          workingUnit.metadata = {
            ...(workingUnit.metadata ?? {}),
            watermarkText: action.text,
            watermarkConfig: {
              enabled: true,
              text: action.text,
              opacity: action.opacity ?? 0.14,
              color: action.color,
              fontSize: action.fontSize ?? 16,
              angle: action.angle ?? 28,
              tiled: true,
            },
          };
          break;
        }
        case 'applyBatesNumbering': {
          const continueAcross = action.continueAcrossFiles !== false;
          const startNum: number =
            continueAcross && runningBatesCursor !== null
              ? runningBatesCursor
              : (action.startNumber ?? 1);
          workingUnit.metadata = {
            ...(workingUnit.metadata ?? {}),
            batesConfig: {
              enabled: true,
              prefix: action.prefix ?? 'BATES-',
              suffix: action.suffix ?? '',
              startNumber: startNum,
              digits: action.digits ?? 6,
              position: action.position ?? 'topRight',
            },
          };
          runningBatesCursor = startNum + Math.max(1, workingUnit.document.pageOrder.length);
          break;
        }
        case 'redactRegex': {
          workingUnit = applyRedactRegexOnUnit(
            workingUnit,
            action.pattern,
            action.flags,
            action.overlayLabel,
            action.fillColor
          );
          break;
        }
        case 'sanitizeMetadata': {
          workingUnit = sanitizePdfUnit(workingUnit, action);
          break;
        }
        case 'flattenForms': {
          workingUnit = flattenFormsOnUnit(workingUnit);
          interactiveForm = false;
          break;
        }
        case 'optimizeSize': {
          workingUnit = optimizePdfUnit(workingUnit, action);
          optimizeExportStreams = true;
          break;
        }
      }
    }

    const exportedBytes = await exportPdfBytes(workingUnit, undefined, {
      ...baseExportOptions,
      interactiveForm,
      optimizeSize: optimizeExportStreams,
    });

    results.push({
      name: file.name,
      unit: workingUnit,
      pdfBytes: exportedBytes,
      appliedActions,
      byteLength: exportedBytes.byteLength,
    });
  }

  return results;
}

// ============================================================================
// Embedded Attachments Extraction & Digital Signature Digest Envelope
// ============================================================================

function bytesToBase64Pure(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(bin);
}

/**
 * Extracts embedded `/Names << /EmbeddedFiles ... >>` `/Filespec` attachments from a PDF binary.
 */
export async function extractAttachmentsFromPdfBytes(pdfBytes: Uint8Array): Promise<IPdfAttachment[]> {
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const namesDict = doc.context.lookupMaybe(doc.catalog.get(PDFName.of('Names')), PDFDict);
  if (!namesDict) return [];
  const efTree = doc.context.lookupMaybe(namesDict.get(PDFName.of('EmbeddedFiles')), PDFDict);
  if (!efTree) return [];

  const out: IPdfAttachment[] = [];
  const collectFromNode = (node: PDFDict) => {
    const namesArr = doc.context.lookupMaybe(node.get(PDFName.of('Names')), PDFArray);
    if (namesArr) {
      for (let i = 0; i + 1 < namesArr.size(); i += 2) {
        const keyObj = namesArr.get(i);
        const fsDict = doc.context.lookupMaybe(namesArr.get(i + 1), PDFDict);
        if (!fsDict) continue;

        const ufObj = fsDict.get(PDFName.of('UF')) ?? fsDict.get(PDFName.of('F')) ?? keyObj;
        const fileName =
          ufObj instanceof PDFHexString || ufObj instanceof PDFString
            ? ufObj.decodeText()
            : String(ufObj);
        const descObj = fsDict.get(PDFName.of('Desc'));
        const description =
          descObj instanceof PDFHexString || descObj instanceof PDFString
            ? descObj.decodeText()
            : undefined;

        const efDict = doc.context.lookupMaybe(fsDict.get(PDFName.of('EF')), PDFDict);
        const streamEntry = efDict?.get(PDFName.of('UF')) ?? efDict?.get(PDFName.of('F'));
        const resolvedStream = streamEntry instanceof PDFRef ? doc.context.lookup(streamEntry) : streamEntry;
        if (!(resolvedStream instanceof PDFRawStream)) continue;
        const rawStream = resolvedStream;

        let decoded: Uint8Array;
        try {
          const res = decodePDFRawStream(rawStream).decode();
          decoded = res instanceof Uint8Array ? res : new Uint8Array(res);
        } catch {
          decoded = rawStream.contents;
        }

        const subObj = rawStream.dict.get(PDFName.of('Subtype'));
        const mimeType =
          subObj instanceof PDFName
            ? subObj.decodeText().replace(/#2F/gi, '/')
            : 'application/octet-stream';

        out.push({
          id: `att-${generateRandomId(6)}`,
          fileName,
          mimeType,
          dataBase64: bytesToBase64Pure(decoded),
          ...(description ? { description } : {}),
        });
      }
    }

    const kidsArr = doc.context.lookupMaybe(node.get(PDFName.of('Kids')), PDFArray);
    if (kidsArr) {
      for (let k = 0; k < kidsArr.size(); k++) {
        const child = doc.context.lookupMaybe(kidsArr.get(k), PDFDict);
        if (child) collectFromNode(child);
      }
    }
  };

  collectFromNode(efTree);
  return out;
}

export interface IPdfUnitSignatureVerificationResult {
  signed: boolean;
  valid: boolean;
  tampered: boolean;
  signerName?: string;
  certificateSubject?: string;
  certificateIssuer?: string;
  signedAt?: string;
  expectedContentDigestHex?: string;
  actualContentDigestHex?: string;
  envelopeDigestHex?: string;
}

function computeCanonicalUnitContentDigestHex(unit: IPdfDocumentData): string {
  const metaClone: Record<string, unknown> = { ...(unit.metadata ?? {}) };
  delete metaClone.signatureEnvelope;

  const attachments = unit.attachments ?? (unit.metadata?.attachments as IPdfAttachment[] | undefined) ?? [];
  const securityPermissions = unit.securityPermissions ?? unit.metadata?.securityPermissions ?? null;

  return sha256HexSync(
    canonicalJsonStringify({
      schema: 'univer-pdf-unit-sig-v1',
      id: unit.id,
      name: unit.name,
      sourceDocumentRef: unit.sourceDocumentRef ?? null,
      document: unit.document,
      editState: unit.editState,
      layers: unit.layers ?? [],
      attachments,
      securityPermissions,
      pdfACompliant: Boolean(unit.pdfACompliant ?? unit.metadata?.pdfACompliant),
      accessibilityTagged: Boolean(unit.accessibilityTagged ?? unit.metadata?.accessibilityTagged),
      metadata: metaClone,
    })
  );
}

function computeSignatureEnvelopeDigestHex(
  env: Omit<IPdfSignatureEnvelope, 'envelopeDigestHex'>
): string {
  return sha256HexSync(canonicalJsonStringify(env));
}

/**
 * Signs an `IPdfDocumentData` unit with a deterministic SHA-256 content hash and X.509-style signer certificate metadata.
 */
export function signPdfUnitWithDigest(
  unit: IPdfDocumentData,
  signerInfo: IPdfSignerInfo
): IPdfDocumentData {
  const signerName = (signerInfo?.signerName || '').trim();
  if (!signerName) {
    throw new Error('[UniverPdfs] signPdfUnitWithDigest requires a non-empty signerName.');
  }

  const next = Tools.deepClone(unit);
  const signedAt = signerInfo.signedAt || new Date().toISOString();
  const contentDigestHex = computeCanonicalUnitContentDigestHex(next);

  const partialEnv: Omit<IPdfSignatureEnvelope, 'envelopeDigestHex'> = {
    version: 1,
    algorithm: 'SHA-256',
    contentDigestHex,
    signerName,
    certificateSubject: signerInfo.certificateSubject || `CN=${signerName}`,
    certificateIssuer: signerInfo.certificateIssuer || 'CN=Univer Trusted Document CA',
    certificateSerial:
      signerInfo.certificateSerial || sha256HexSync(`${signerName}|${signedAt}`).slice(0, 16).toUpperCase(),
    certificateFingerprintSha256:
      signerInfo.certificateFingerprintSha256 || sha256HexSync(`cert:${signerName}`),
    ...(signerInfo.reason ? { reason: signerInfo.reason } : {}),
    ...(signerInfo.location ? { location: signerInfo.location } : {}),
    ...(signerInfo.contactInfo ? { contactInfo: signerInfo.contactInfo } : {}),
    signedAt,
  };

  const envelope: IPdfSignatureEnvelope = {
    ...partialEnv,
    envelopeDigestHex: computeSignatureEnvelopeDigestHex(partialEnv),
  };

  next.signatureEnvelope = Tools.deepClone(envelope);
  next.metadata = {
    ...(next.metadata ?? {}),
    signatureEnvelope: Tools.deepClone(envelope),
  };
  next.rev = (next.rev || 1) + 1;
  return next;
}

/**
 * Verifies the SHA-256 digital signature envelope of an `IPdfDocumentData` unit and detects any post-signing tampering.
 */
export function verifyPdfUnitSignature(
  unit: IPdfDocumentData
): IPdfUnitSignatureVerificationResult {
  const env = unit.signatureEnvelope ?? unit.metadata?.signatureEnvelope;
  if (!env) {
    return {
      signed: false,
      valid: false,
      tampered: false,
    };
  }

  const actualContentDigestHex = computeCanonicalUnitContentDigestHex(unit);
  const recomputedEnvelopeDigestHex = computeSignatureEnvelopeDigestHex({
    version: env.version,
    algorithm: env.algorithm,
    contentDigestHex: actualContentDigestHex,
    signerName: env.signerName,
    certificateSubject: env.certificateSubject,
    certificateIssuer: env.certificateIssuer,
    certificateSerial: env.certificateSerial,
    certificateFingerprintSha256: env.certificateFingerprintSha256,
    ...(env.reason ? { reason: env.reason } : {}),
    ...(env.location ? { location: env.location } : {}),
    ...(env.contactInfo ? { contactInfo: env.contactInfo } : {}),
    signedAt: env.signedAt,
  });

  const valid =
    env.version === 1 &&
    env.algorithm === 'SHA-256' &&
    actualContentDigestHex === env.contentDigestHex &&
    recomputedEnvelopeDigestHex === env.envelopeDigestHex;

  return {
    signed: true,
    valid,
    tampered: !valid,
    signerName: env.signerName,
    certificateSubject: env.certificateSubject,
    certificateIssuer: env.certificateIssuer,
    signedAt: env.signedAt,
    expectedContentDigestHex: env.contentDigestHex,
    actualContentDigestHex,
    envelopeDigestHex: env.envelopeDigestHex,
  };
}

export interface IPdfInspectedPageSize {
  pageNumber: number;
  pageIndex: number;
  widthPt: number;
  heightPt: number;
  widthMm: number;
  heightMm: number;
  rotation: number;
  orientation: 'portrait' | 'landscape';
  preset: string | null;
}

const KNOWN_PAPER_MM: Array<{ name: string; w: number; h: number }> = [
  { name: 'A3', w: 297, h: 420 },
  { name: 'A4', w: 210, h: 297 },
  { name: 'A5', w: 148, h: 210 },
  { name: 'A6', w: 105, h: 148 },
  { name: 'B4', w: 250, h: 353 },
  { name: 'B5', w: 176, h: 250 },
  { name: 'LETTER', w: 215.9, h: 279.4 },
  { name: 'LEGAL', w: 215.9, h: 355.6 },
  { name: 'TABLOID', w: 279.4, h: 431.8 },
  { name: 'INVOICE_240_140', w: 240, h: 140 },
  { name: 'WAYBILL_100_180', w: 100, h: 180 },
];

function matchPaperPresetMm(wMm: number, hMm: number, tolMm = 1.5): string | null {
  for (const item of KNOWN_PAPER_MM) {
    if (Math.abs(wMm - item.w) <= tolMm && Math.abs(hMm - item.h) <= tolMm) {
      return item.name;
    }
    if (Math.abs(wMm - item.h) <= tolMm && Math.abs(hMm - item.w) <= tolMm) {
      return `${item.name}_LANDSCAPE`;
    }
  }
  return null;
}

/**
 * Inspects every page of a PDF binary (`Uint8Array`) and returns point/millimeter dimensions,
 * rotation, orientation, and closest standard paper preset.
 */
export async function inspectPdfBytePageSizes(
  pdfBytes: Uint8Array,
  options?: { password?: string }
): Promise<IPdfInspectedPageSize[]> {
  const loadOpts: Record<string, unknown> = options?.password
    ? { password: options.password }
    : { ignoreEncryption: true };
  const doc = await PDFDocument.load(pdfBytes, loadOpts as any);
  const pages = doc.getPages();
  return pages.map((page, pageIndex) => {
    const sz = page.getSize();
    const rot = ((page.getRotation().angle % 360) + 360) % 360;
    const swapped = rot === 90 || rot === 270;
    const widthPt = Math.round((swapped ? sz.height : sz.width) * 100) / 100;
    const heightPt = Math.round((swapped ? sz.width : sz.height) * 100) / 100;
    const widthMm = ptToMm(widthPt);
    const heightMm = ptToMm(heightPt);
    return {
      pageNumber: pageIndex + 1,
      pageIndex,
      widthPt,
      heightPt,
      widthMm,
      heightMm,
      rotation: rot,
      orientation: widthPt > heightPt ? 'landscape' : 'portrait',
      preset: matchPaperPresetMm(widthMm, heightMm),
    };
  });
}

export interface IPdfRenderedPageImage {
  pageNumber: number;
  pageIndex: number;
  widthPx: number;
  heightPx: number;
  mimeType: 'image/png' | 'image/jpeg';
  bytes: Uint8Array;
  dataUri: string;
}

export interface IRenderPdfBytesToImagesOptions {
  scale?: number;
  format?: 'png' | 'jpeg';
  quality?: number;
  pageRange?: string | number[];
  maxDimensionPx?: number;
}

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let bin = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(bin);
}

function base64OrDataUriToBytes(raw: string): Uint8Array {
  const commaIdx = raw.indexOf(',');
  const b64 = commaIdx >= 0 ? raw.slice(commaIdx + 1) : raw;
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(b64, 'base64'));
  }
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function adler32Bytes(data: Uint8Array): number {
  let a = 1;
  let b = 0;
  const MOD = 65521;
  for (let i = 0; i < data.length; i++) {
    a = (a + data[i]) % MOD;
    b = (b + a) % MOD;
  }
  return ((b << 16) | a) >>> 0;
}

function buildPngChunk(typeAscii: string, payload: Uint8Array): Uint8Array {
  const chunk = new Uint8Array(12 + payload.length);
  const dv = new DataView(chunk.buffer);
  dv.setUint32(0, payload.length, false);
  for (let i = 0; i < 4; i++) {
    chunk[4 + i] = typeAscii.charCodeAt(i) & 0xff;
  }
  chunk.set(payload, 8);
  const crc = crc32Bytes(chunk.subarray(4, 8 + payload.length));
  dv.setUint32(8 + payload.length, crc, false);
  return chunk;
}

/**
 * Pure-TS RFC-2083 valid PNG encoder (RGB 8-bit, uncompressed zlib blocks) used as deterministic
 * headless Node fallback when browser `<canvas>` / `pdfjs-dist` rasterizer is unavailable.
 */
function buildSolidPreviewPng(widthPx: number, heightPx: number): Uint8Array {
  const w = Math.max(1, Math.min(512, Math.round(widthPx)));
  const h = Math.max(1, Math.min(512, Math.round(heightPx)));
  const rowStride = 1 + w * 3;
  const rawScanlines = new Uint8Array(rowStride * h);

  for (let y = 0; y < h; y++) {
    const rowOff = y * rowStride;
    rawScanlines[rowOff] = 0; // Filter 0 (None)
    const isBorderY = y === 0 || y === h - 1;
    for (let x = 0; x < w; x++) {
      const pxOff = rowOff + 1 + x * 3;
      const isBorder = isBorderY || x === 0 || x === w - 1;
      rawScanlines[pxOff] = isBorder ? 0xe3 : 0xff;
      rawScanlines[pxOff + 1] = isBorder ? 0xe5 : 0xff;
      rawScanlines[pxOff + 2] = isBorder ? 0xea : 0xff;
    }
  }

  // Wrap rawScanlines into uncompressed zlib blocks (max 65535 bytes per deflate stored block)
  const blockMax = 65535;
  const numBlocks = Math.max(1, Math.ceil(rawScanlines.length / blockMax));
  const zlibBuf = new Uint8Array(2 + numBlocks * 5 + rawScanlines.length + 4);
  zlibBuf[0] = 0x78;
  zlibBuf[1] = 0x01;
  let zPos = 2;
  for (let b = 0; b < numBlocks; b++) {
    const start = b * blockMax;
    const end = Math.min(rawScanlines.length, start + blockMax);
    const len = end - start;
    const isFinal = b === numBlocks - 1 ? 1 : 0;
    zlibBuf[zPos++] = isFinal;
    zlibBuf[zPos++] = len & 0xff;
    zlibBuf[zPos++] = (len >>> 8) & 0xff;
    const nlen = ~len & 0xffff;
    zlibBuf[zPos++] = nlen & 0xff;
    zlibBuf[zPos++] = (nlen >>> 8) & 0xff;
    zlibBuf.set(rawScanlines.subarray(start, end), zPos);
    zPos += len;
  }
  const adler = adler32Bytes(rawScanlines);
  new DataView(zlibBuf.buffer).setUint32(zPos, adler, false);

  const ihdrPayload = new Uint8Array(13);
  const ihdrView = new DataView(ihdrPayload.buffer);
  ihdrView.setUint32(0, w, false);
  ihdrView.setUint32(4, h, false);
  ihdrPayload[8] = 8; // bit depth 8
  ihdrPayload[9] = 2; // color type 2 (RGB)
  ihdrPayload[10] = 0;
  ihdrPayload[11] = 0;
  ihdrPayload[12] = 0;

  const sig = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = buildPngChunk('IHDR', ihdrPayload);
  const idat = buildPngChunk('IDAT', zlibBuf);
  const iend = buildPngChunk('IEND', new Uint8Array(0));

  const out = new Uint8Array(sig.length + ihdr.length + idat.length + iend.length);
  let pos = 0;
  for (const part of [sig, ihdr, idat, iend]) {
    out.set(part, pos);
    pos += part.length;
  }
  return out;
}

/**
 * Renders selected pages of a PDF binary (`Uint8Array`) to PNG/JPEG images.
 * Uses `pdfjs-dist` + HTML5 `<canvas>` in browser environments, and falls back to a valid
 * RFC-2083 PNG proportional page preview in headless Node environments.
 */
export async function renderPdfBytesToImages(
  pdfBytes: Uint8Array,
  options?: IRenderPdfBytesToImagesOptions
): Promise<IPdfRenderedPageImage[]> {
  const pageSizes = await inspectPdfBytePageSizes(pdfBytes);
  if (pageSizes.length === 0) return [];

  const targetIndices: number[] = Array.isArray(options?.pageRange)
    ? options!.pageRange
        .map((n) => Math.floor(n) - 1)
        .filter((idx) => idx >= 0 && idx < pageSizes.length)
    : options?.pageRange
      ? parsePdfPageRange(options.pageRange, pageSizes.length).map((n) => n - 1)
      : pageSizes.map((_, i) => i);

  const scale = Math.max(0.25, Math.min(4, options?.scale ?? 1.5));
  const fmt = options?.format === 'jpeg' ? 'image/jpeg' : 'image/png';
  const quality = Math.max(0.1, Math.min(1, options?.quality ?? 0.92));

  if (typeof document !== 'undefined') {
    try {
      // @ts-ignore Optional browser peer dependency
      const pdfjsLib: any = await import('pdfjs-dist');
      const getDoc = pdfjsLib?.getDocument ?? pdfjsLib?.default?.getDocument;
      if (typeof getDoc === 'function') {
        const globalAssets = (globalThis as Record<string, any>)?.__YUDAO_UNIVER_PDFJS_ASSETS__;
        const loadingTask = getDoc({
          data: pdfBytes.slice(),
          disableWorker: true,
          isEvalSupported: false,
          ...(globalAssets?.cMapUrl
            ? { cMapUrl: globalAssets.cMapUrl, cMapPacked: globalAssets.cMapPacked ?? true }
            : {}),
          ...(globalAssets?.standardFontDataUrl
            ? { standardFontDataUrl: globalAssets.standardFontDataUrl }
            : {}),
        });
        const pdfJsDoc = await loadingTask.promise;
        try {
          const rendered: IPdfRenderedPageImage[] = [];
          for (const pIdx of targetIndices) {
            const page = await pdfJsDoc.getPage(pIdx + 1);
            const rawVp = page.getViewport({ scale });
            let effScale = scale;
            if (options?.maxDimensionPx && Math.max(rawVp.width, rawVp.height) > options.maxDimensionPx) {
              effScale = (scale * options.maxDimensionPx) / Math.max(rawVp.width, rawVp.height);
            }
            const vp = page.getViewport({ scale: effScale });
            const canvas = document.createElement('canvas');
            canvas.width = Math.max(1, Math.ceil(vp.width));
            canvas.height = Math.max(1, Math.ceil(vp.height));
            const ctx = canvas.getContext('2d');
            if (ctx) {
              await page.render({ canvasContext: ctx, viewport: vp }).promise;
              const dataUri = canvas.toDataURL(fmt, quality);
              rendered.push({
                pageNumber: pIdx + 1,
                pageIndex: pIdx,
                widthPx: canvas.width,
                heightPx: canvas.height,
                mimeType: fmt,
                bytes: base64OrDataUriToBytes(dataUri),
                dataUri,
              });
            }
          }
          if (rendered.length === targetIndices.length) {
            return rendered;
          }
        } finally {
          if (typeof pdfJsDoc?.destroy === 'function') {
            await pdfJsDoc.destroy();
          }
        }
      }
    } catch {
      // Fall through to pure-TS RFC-2083 PNG fallback
    }
  }

  const maxFallbackDim = Math.min(256, options?.maxDimensionPx ?? 180);
  return targetIndices.map((pIdx) => {
    const info = pageSizes[pIdx];
    const rawW = Math.max(1, info.widthPt * scale);
    const rawH = Math.max(1, info.heightPt * scale);
    const clampRatio = Math.min(1, maxFallbackDim / Math.max(rawW, rawH));
    const widthPx = Math.max(1, Math.round(rawW * clampRatio));
    const heightPx = Math.max(1, Math.round(rawH * clampRatio));
    const pngBytes = buildSolidPreviewPng(widthPx, heightPx);
    return {
      pageNumber: pIdx + 1,
      pageIndex: pIdx,
      widthPx,
      heightPx,
      mimeType: 'image/png',
      bytes: pngBytes,
      dataUri: `data:image/png;base64,${bytesToBase64(pngBytes)}`,
    };
  });
}

export type PdfConvertibleImageInput =
  | Uint8Array
  | string
  | {
      bytes?: Uint8Array;
      dataUri?: string;
      fit?: 'contain' | 'cover' | 'fill';
      objectPosition?: string;
    };

export interface IConvertImagesToPdfOptions {
  pageSize?:
    | 'auto'
    | keyof typeof PDF_PAGE_PRESETS
    | string
    | { widthMm: number; heightMm: number }
    | { width: number; height: number };
  marginMm?: number;
  fit?: 'contain' | 'cover' | 'fill';
  objectPosition?: string;
}

function resolveConverterPageSizePt(
  spec: IConvertImagesToPdfOptions['pageSize']
): IPdfPageSize | 'auto' {
  if (!spec || spec === 'auto') return spec === 'auto' ? 'auto' : { ...PDF_PAGE_PRESETS.A4 };
  if (typeof spec === 'string') {
    const upper = spec.trim().toUpperCase() as keyof typeof PDF_PAGE_PRESETS;
    if (PDF_PAGE_PRESETS[upper]) {
      return { ...PDF_PAGE_PRESETS[upper] };
    }
    return { ...PDF_PAGE_PRESETS.A4 };
  }
  if ('widthMm' in spec && 'heightMm' in spec) {
    return { width: mmToPt(spec.widthMm), height: mmToPt(spec.heightMm) };
  }
  return { width: spec.width, height: spec.height };
}

function isPngSignature(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  );
}

/**
 * Converts one or more PNG / JPEG images (`Uint8Array` or `data:image/...` data URIs) into a multi-page PDF,
 * honoring JPEG EXIF orientation, `'auto'` or preset page dimensions, margins, `fit`, and `objectPosition`.
 */
export async function convertImagesToPdfBytes(
  images: PdfConvertibleImageInput[],
  options?: IConvertImagesToPdfOptions
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();
  const sizeSpec = resolveConverterPageSizePt(options?.pageSize ?? 'A4');
  const marginPt = mmToPt(Math.max(0, options?.marginMm ?? 0));

  if (!images.length) {
    const fallbackSz = sizeSpec === 'auto' ? PDF_PAGE_PRESETS.A4 : sizeSpec;
    pdfDoc.addPage([fallbackSz.width, fallbackSz.height]);
    return await pdfDoc.save();
  }

  for (const item of images) {
    let rawBytes: Uint8Array | null = null;
    let itemFit = options?.fit ?? 'contain';
    let itemPos = options?.objectPosition;

    if (item instanceof Uint8Array) {
      rawBytes = item;
    } else if (typeof item === 'string') {
      rawBytes = base64OrDataUriToBytes(item);
    } else if (item && typeof item === 'object') {
      if (item.bytes) rawBytes = item.bytes;
      else if (item.dataUri) rawBytes = base64OrDataUriToBytes(item.dataUri);
      if (item.fit) itemFit = item.fit;
      if (item.objectPosition) itemPos = item.objectPosition;
    }

    if (!rawBytes || rawBytes.length < 4) continue;

    const isPng = isPngSignature(rawBytes);
    const exif = isPng ? 1 : readJpegExifOrientation(rawBytes);
    const embedded = isPng ? await pdfDoc.embedPng(rawBytes) : await pdfDoc.embedJpg(rawBytes);
    const swapped = isExifDimensionsSwapped(exif);
    const intrinsicW = swapped ? embedded.height : embedded.width;
    const intrinsicH = swapped ? embedded.width : embedded.height;

    const pageW = sizeSpec === 'auto' ? Math.max(36, intrinsicW + marginPt * 2) : sizeSpec.width;
    const pageH = sizeSpec === 'auto' ? Math.max(36, intrinsicH + marginPt * 2) : sizeSpec.height;
    const page = pdfDoc.addPage([pageW, pageH]);

    const box = {
      x: marginPt,
      y: marginPt,
      width: Math.max(8, pageW - marginPt * 2),
      height: Math.max(8, pageH - marginPt * 2),
    };
    const placement = computeImageFitPlacement(
      box,
      intrinsicW,
      intrinsicH,
      sizeSpec === 'auto' ? 'fill' : itemFit,
      itemPos
    );

    if (exif !== 1) {
      const imgKey = page.node.newXObject('ImConv', embedded.ref);
      const [ma, mb, mc, md, me, mf] = computeExifTransformMatrix(
        exif,
        placement.drawX,
        placement.drawY,
        placement.drawWidth,
        placement.drawHeight
      );
      if (placement.needsClip) {
        page.pushOperators(
          pushGraphicsState(),
          rectangle(placement.clipX, placement.clipY, placement.clipWidth, placement.clipHeight),
          clip(),
          endPath(),
          concatTransformationMatrix(ma, mb, mc, md, me, mf),
          drawObject(imgKey),
          popGraphicsState()
        );
      } else {
        page.pushOperators(
          pushGraphicsState(),
          concatTransformationMatrix(ma, mb, mc, md, me, mf),
          drawObject(imgKey),
          popGraphicsState()
        );
      }
    } else if (placement.needsClip) {
      page.pushOperators(
        pushGraphicsState(),
        rectangle(placement.clipX, placement.clipY, placement.clipWidth, placement.clipHeight),
        clip(),
        endPath()
      );
      page.drawImage(embedded, {
        x: placement.drawX,
        y: placement.drawY,
        width: placement.drawWidth,
        height: placement.drawHeight,
      });
      page.pushOperators(popGraphicsState());
    } else {
      page.drawImage(embedded, {
        x: placement.drawX,
        y: placement.drawY,
        width: placement.drawWidth,
        height: placement.drawHeight,
      });
    }
  }

  if (pdfDoc.getPageCount() === 0) {
    const fallbackSz = sizeSpec === 'auto' ? PDF_PAGE_PRESETS.A4 : sizeSpec;
    pdfDoc.addPage([fallbackSz.width, fallbackSz.height]);
  }

  return await pdfDoc.save();
}

export interface IConvertMarkdownToPdfOptions {
  name?: string;
  pageSize?: keyof typeof PDF_PAGE_PRESETS | { width: number; height: number };
  marginsMm?: [number, number, number, number];
  baseFontSize?: number;
  exportOptions?: IPdfExportOptions;
}

function splitMarkdownTableRow(line: string): string[] {
  let trimmed = line.trim();
  if (trimmed.startsWith('|')) trimmed = trimmed.slice(1);
  if (trimmed.endsWith('|')) trimmed = trimmed.slice(0, -1);
  return trimmed.split('|').map((c) => c.trim());
}

function isMarkdownTableSeparator(line: string): boolean {
  const cells = splitMarkdownTableRow(line);
  return cells.length >= 1 && cells.every((c) => /^:?-{3,}:?$/.test(c));
}

/**
 * Converts a CommonMark / GitHub-Flavored Markdown document into a structured multi-page Univer `IPdfUnitData` unit
 * supporting headings (`#`..`######`), inline markdown (`**bold**`, `*italic*`, `~~strike~~`, `` `code` ``, `[link](url)`),
 * GFM pipe tables, bullet/ordered/task lists, fenced code blocks, blockquotes, horizontal rules, images, and page breaks.
 */
export function convertMarkdownToPdfUnit(
  markdown: string,
  options?: IConvertMarkdownToPdfOptions
): IPdfUnitData {
  const resolvedPageSize: IPdfPageSize =
    typeof options?.pageSize === 'string'
      ? { ...(PDF_PAGE_PRESETS[options.pageSize] ?? PDF_PAGE_PRESETS.A4) }
      : options?.pageSize
        ? { ...options.pageSize }
        : { ...PDF_PAGE_PRESETS.A4 };

  const marginsMm: [number, number, number, number] = options?.marginsMm ?? [18, 18, 18, 18];
  const marginTopPt = mmToPt(marginsMm[0]);
  const marginRightPt = mmToPt(marginsMm[1]);
  const marginBottomPt = mmToPt(marginsMm[2]);
  const marginLeftPt = mmToPt(marginsMm[3]);
  const contentWidthPt = Math.max(72, resolvedPageSize.width - marginLeftPt - marginRightPt);
  const maxPageBottomPt = Math.max(marginTopPt + 72, resolvedPageSize.height - marginBottomPt);
  const baseFs = Math.max(8, Math.min(20, options?.baseFontSize ?? 11));

  const pages: Record<string, { id: string; title: string; backgroundColor: string }> = {};
  const pageOrder: string[] = [];
  const elementsByPage: Record<string, Record<string, IPdfPageElement>> = {};
  const elementOrderByPage: Record<string, string[]> = {};

  let currentPageId = '';
  let cursorY = marginTopPt;
  let seq = 1;

  const startNewPage = () => {
    const idx = pageOrder.length + 1;
    const pid = `page-${idx}`;
    pages[pid] = { id: pid, title: `Page ${idx}`, backgroundColor: '#ffffff' };
    pageOrder.push(pid);
    elementsByPage[pid] = {};
    elementOrderByPage[pid] = [];
    currentPageId = pid;
    cursorY = marginTopPt;
  };
  startNewPage();

  const pushElement = (el: IPdfPageElement, gapAfterPt = 8) => {
    const neededH = el.transform.height;
    if (cursorY > marginTopPt + 2 && cursorY + neededH > maxPageBottomPt) {
      startNewPage();
    }
    const placed: IPdfPageElement = {
      ...el,
      transform: {
        ...el.transform,
        left: marginLeftPt,
        top: Math.round(cursorY * 100) / 100,
        width: el.transform.width || contentWidthPt,
      },
    };
    elementsByPage[currentPageId][placed.id] = placed;
    elementOrderByPage[currentPageId].push(placed.id);
    cursorY += placed.transform.height + gapAfterPt;
  };

  const lines = String(markdown ?? '').replace(/\r\n/g, '\n').split('\n');
  let docTitle = options?.name ?? '';
  let i = 0;

  while (i < lines.length) {
    const rawLine = lines[i];
    const trimmed = rawLine.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Explicit page break comment or form-feed
    if (/^<!--\s*page[-_\s]?break\s*-->$/i.test(trimmed) || trimmed === '\f') {
      startNewPage();
      i++;
      continue;
    }

    // Fenced code block ```
    if (trimmed.startsWith('```')) {
      const codeLines: string[] = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith('```')) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      const codeText = codeLines.join('\n') || ' ';
      const codeFs = Math.max(8, baseFs - 1.5);
      const wrapped = wrapPdfTextLines(codeText, contentWidthPt - 16, codeFs, false);
      const codeH = Math.max(24, wrapped.length * codeFs * 1.42 + 14);
      pushElement(
        {
          id: `md-el-${seq++}`,
          type: PdfElementType.TEXT,
          name: `code_${seq}`,
          content: codeText,
          style: {
            fontFamily: 'Courier',
            fontSize: codeFs,
            lineHeight: 1.4,
            color: '#1B1C1F',
            backgroundColor: '#F9FAFB',
            borderColor: '#E3E5EA',
            borderWidth: 0.75,
            padding: 7,
          },
          transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: codeH },
        },
        10
      );
      continue;
    }

    // Horizontal rule
    if (/^(?:-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      pushElement(
        {
          id: `md-el-${seq++}`,
          type: PdfElementType.LINE,
          name: `hr_${seq}`,
          strokeColor: '#E3E5EA',
          strokeWidth: 1,
          transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: 8 },
        },
        8
      );
      i++;
      continue;
    }

    // ATX Heading (# .. ######)
    const headingMatch = /^(#{1,6})\s+(.+)$/.exec(trimmed);
    if (headingMatch) {
      const level = headingMatch[1].length;
      const headingText = headingMatch[2].replace(/\s+#+\s*$/, '').trim();
      if (!docTitle && level === 1) {
        docTitle = headingText.replace(/[*_`~]/g, '');
      }
      const scaleMap = [22, 18, 15, 13, 11.8, 11];
      const hFs = scaleMap[level - 1] ?? baseFs;
      const wrapped = wrapPdfTextLines(headingText, contentWidthPt - 8, hFs, true);
      const hHeight = Math.max(hFs * 1.5 + 6, wrapped.length * hFs * 1.38 + 6);
      pushElement(
        {
          id: `md-el-${seq++}`,
          type: PdfElementType.TEXT,
          name: `h${level}_${seq}`,
          content: headingText,
          textFormat: 'inline-markdown',
          style: {
            fontSize: hFs,
            fontWeight: 'bold',
            lineHeight: 1.35,
            color: '#1B1C1F',
            padding: 2,
          },
          transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: hHeight },
        },
        level <= 2 ? 8 : 6
      );
      i++;
      continue;
    }

    // Standalone Markdown Image ![alt](src)
    const imgMatch = /^!\[([^\]]*)\]\(([^)]+)\)$/.exec(trimmed);
    if (imgMatch) {
      pushElement(
        {
          id: `md-el-${seq++}`,
          type: PdfElementType.IMAGE,
          name: imgMatch[1] || `img_${seq}`,
          altText: imgMatch[1] || 'Image',
          src: imgMatch[2].trim(),
          fit: 'contain',
          transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: 140 },
        },
        10
      );
      i++;
      continue;
    }

    // GFM Pipe Table
    if (trimmed.includes('|') && i + 1 < lines.length && isMarkdownTableSeparator(lines[i + 1])) {
      const headers = splitMarkdownTableRow(trimmed);
      const aligns = splitMarkdownTableRow(lines[i + 1]).map((sep): 'left' | 'center' | 'right' => {
        if (sep.startsWith(':') && sep.endsWith(':')) return 'center';
        if (sep.endsWith(':')) return 'right';
        return 'left';
      });
      i += 2;
      const rows: string[][] = [];
      while (i < lines.length && lines[i].trim().includes('|') && lines[i].trim() !== '') {
        const parsedRow = splitMarkdownTableRow(lines[i]);
        while (parsedRow.length < headers.length) parsedRow.push('');
        rows.push(parsedRow.slice(0, headers.length));
        i++;
      }
      const columns: IPdfTableColumn[] = headers.map((hdr, cIdx) => ({
        id: `col-${cIdx + 1}`,
        header: hdr,
        field: `col_${cIdx + 1}`,
        widthRatio: 1,
        align: aligns[cIdx] ?? 'left',
      }));
      const headerHeight = 24;
      const rowHeight = 22;
      const tableH = headerHeight + Math.max(1, rows.length) * rowHeight;
      pushElement(
        {
          id: `md-el-${seq++}`,
          type: PdfElementType.TABLE,
          name: `table_${seq}`,
          columns,
          rows,
          headerHeight,
          rowHeight,
          borderColor: '#E3E5EA',
          zebraStripeColor: '#F9FAFB',
          avoidOrphanHeader: true,
          transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: tableH },
        },
        10
      );
      continue;
    }

    // Bullet / Ordered / Task List
    if (/^(?:[-*+]\s+|\d+\.\s+)/.test(trimmed)) {
      const isOrdered = /^\d+\.\s+/.test(trimmed);
      const isTask = /^[-*+]\s+\[[ xX]\]\s+/.test(trimmed);
      const items: string[] = [];
      while (i < lines.length) {
        const l = lines[i].trim();
        if (!/^(?:[-*+]\s+|\d+\.\s+)/.test(l)) break;
        const stripped = l
          .replace(/^(?:[-*+]\s+\[[ xX]\]\s+|[-*+]\s+|\d+\.\s+)/, '')
          .trim();
        items.push(stripped);
        i++;
      }
      const listLineH = baseFs * 1.45;
      const estLines = items.reduce(
        (acc, it) => acc + wrapPdfTextLines(it, contentWidthPt - 20, baseFs, false).length,
        0
      );
      const listH = Math.max(22, estLines * listLineH + 8);
      pushElement(
        {
          id: `md-el-${seq++}`,
          type: PdfElementType.LIST,
          name: `list_${seq}`,
          listType: isTask ? 'check' : isOrdered ? 'ordered' : 'bullet',
          items,
          overflow: 'expand',
          style: {
            fontSize: baseFs,
            lineHeight: 1.45,
            color: '#1B1C1F',
            padding: 3,
          },
          transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: listH },
        },
        8
      );
      continue;
    }

    // Blockquote (> ...)
    if (trimmed.startsWith('>')) {
      const quoteLines: string[] = [];
      while (i < lines.length && lines[i].trim().startsWith('>')) {
        quoteLines.push(lines[i].trim().replace(/^>\s?/, ''));
        i++;
      }
      const quoteText = quoteLines.join('\n');
      const wrapped = wrapPdfTextLines(quoteText, contentWidthPt - 16, baseFs, false);
      const quoteH = Math.max(24, wrapped.length * baseFs * 1.42 + 12);
      pushElement(
        {
          id: `md-el-${seq++}`,
          type: PdfElementType.TEXT,
          name: `quote_${seq}`,
          content: quoteText,
          textFormat: 'inline-markdown',
          style: {
            fontSize: baseFs,
            italic: true,
            lineHeight: 1.42,
            color: '#31363F',
            backgroundColor: '#F3F5FF',
            borderColor: '#2C53F1',
            borderWidth: 0.75,
            padding: 6,
          },
          transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: quoteH },
        },
        8
      );
      continue;
    }

    // Standard Paragraph (with inline markdown)
    const paraLines: string[] = [];
    while (i < lines.length) {
      const l = lines[i];
      const t = l.trim();
      if (
        !t ||
        t.startsWith('#') ||
        t.startsWith('```') ||
        t.startsWith('>') ||
        /^(?:-{3,}|\*{3,}|_{3,})$/.test(t) ||
        /^(?:[-*+]\s+|\d+\.\s+)/.test(t) ||
        /^!\[([^\]]*)\]\(([^)]+)\)$/.test(t) ||
        (t.includes('|') && i + 1 < lines.length && isMarkdownTableSeparator(lines[i + 1]))
      ) {
        break;
      }
      paraLines.push(t);
      i++;
    }
    const paraText = paraLines.join(' ');
    const wrapped = wrapPdfTextLines(paraText, contentWidthPt - 8, baseFs, false);
    const paraH = Math.max(baseFs * 1.5 + 6, wrapped.length * baseFs * 1.45 + 6);
    pushElement(
      {
        id: `md-el-${seq++}`,
        type: PdfElementType.TEXT,
        name: `p_${seq}`,
        content: paraText,
        textFormat: 'inline-markdown',
        style: {
          fontSize: baseFs,
          lineHeight: 1.45,
          color: '#1B1C1F',
          padding: 2,
        },
        transform: { left: marginLeftPt, top: cursorY, width: contentWidthPt, height: paraH },
      },
      7
    );
  }

  return createDefaultPdfUnitData({
    name: docTitle || 'Markdown Document',
    document: {
      pageSize: resolvedPageSize,
      margins: [marginTopPt, marginRightPt, marginBottomPt, marginLeftPt],
      pages,
      pageOrder,
    },
    editState: {
      elementsByPage,
      elementOrderByPage,
    },
  });
}

/**
 * Compiles a CommonMark / GitHub-Flavored Markdown string directly into standard PDF bytes.
 */
export async function convertMarkdownToPdfBytes(
  markdown: string,
  options?: IConvertMarkdownToPdfOptions
): Promise<Uint8Array> {
  const unit = convertMarkdownToPdfUnit(markdown, options);
  let hasNonAsciiChar = false;
  for (let i = 0; i < markdown.length; i++) {
    if (markdown.charCodeAt(i) > 127) {
      hasNonAsciiChar = true;
      break;
    }
  }
  return await exportPdfBytes(unit, undefined, {
    ...(hasNonAsciiChar ? { cjkTextMode: 'cid-vector' } : {}),
    ...options?.exportOptions,
  });
}
