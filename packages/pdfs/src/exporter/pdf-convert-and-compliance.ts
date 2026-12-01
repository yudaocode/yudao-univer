import { generateRandomId, Tools } from '@univerjs/core';
import {
  decodePDFRawStream,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFName,
  PDFRawStream,
  PDFRef,
  PDFString,
} from 'pdf-lib';
import {
  type IPdfAttachment,
  type IPdfDocumentData,
  type IPdfNativeTextSpan,
  type IPdfPageElement,
  type IPdfSignatureEnvelope,
  type IPdfSignerInfo,
  mmToPt,
  type PdfBatesPosition,
  PdfElementType,
  type PdfPageRotation,
  ptToMm,
} from '../types/pdf-data';
import { importAcroFormPdfToUnit } from './pdf-advanced-tools';
import { canonicalJsonStringify, sha256HexSync } from './pdf-audit-seal';
import { exportPdfBytes, formatPdfTableCell, type IPdfExportOptions } from './pdf-exporter';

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
 * Pure-TS `.docx` OpenXML ZIP archive generator from either raw `Uint8Array` PDF bytes or an `IPdfDocumentData` unit.
 */
export async function convertPdfBytesToDocxBytes(
  input: Uint8Array | IPdfDocumentData
): Promise<Uint8Array> {
  const unit = input instanceof Uint8Array ? await importAcroFormPdfToUnit(input) : input;
  const word = convertPdfToWordStructure(unit);
  const enc = new TextEncoder();

  const bodyXmlParts: string[] = [];
  for (const blk of word.blocks) {
    if (blk.type === 'heading' || blk.type === 'paragraph') {
      const halfPt = Math.round((blk.fontSize || 11) * 2);
      const rPr = `<w:rPr>${blk.bold ? '<w:b/>' : ''}<w:sz w:val="${halfPt}"/></w:rPr>`;
      bodyXmlParts.push(
        `<w:p><w:r>${rPr}<w:t xml:space="preserve">${escapeOpenXml(blk.text)}</w:t></w:r></w:p>`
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
      const trXml = allRows
        .map(
          (row, rIdx) =>
            `<w:tr>${row
              .map(
                (cell) =>
                  `<w:tc><w:p><w:r>${rIdx === 0 ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${escapeOpenXml(cell)}</w:t></w:r></w:p></w:tc>`
              )
              .join('')}</w:tr>`
        )
        .join('');
      bodyXmlParts.push(`<w:tbl>${trXml}</w:tbl>`);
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

  const contentTypesXml = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
    '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '  <Default Extension="xml" ContentType="application/xml"/>',
    '  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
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
  ]);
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
