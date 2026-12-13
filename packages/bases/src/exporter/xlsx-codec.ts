import { generateRandomId } from '@univerjs/core';
import {
  extractHyperlinkValue,
  isRelationalLinkField,
  roundToPrecision,
  toNumericValue,
} from '../engine/base-formula-engine';
import { queryBaseTableView } from '../engine/base-query-engine';
import { createDefaultBaseUnitData } from '../presets/base-presets';
import type { IBaseHyperlinkValue, IBaseTable, IBaseUnitData } from '../types/base-data';
import { buildBaseTableFromGridRows, serializePeopleCellToken } from './csv-codec';

// ============================================================================
// Pure-TS CRC32, ZIP Reader/Writer & RFC-1951 Raw DEFLATE Decompressor
// (100% browser + Node compatible, zero Node built-in modules)
// ============================================================================

const UTF8_ENCODER = new TextEncoder();
const UTF8_DECODER = new TextDecoder('utf-8');

const CRC32_TABLE: Uint32Array = (() => {
  const tbl = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    tbl[i] = c >>> 0;
  }
  return tbl;
})();

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

interface IZipEntryInput {
  name: string;
  data: Uint8Array;
}

function buildZipStoreBytes(entries: IZipEntryInput[]): Uint8Array {
  const localParts: Uint8Array[] = [];
  const centralParts: Uint8Array[] = [];
  let localOffset = 0;

  for (const entry of entries) {
    const nameBytes = UTF8_ENCODER.encode(entry.name);
    const data = entry.data;
    const sum = crc32(data);

    // Local file header (30 bytes + filename)
    const lfh = new Uint8Array(30 + nameBytes.length);
    const ldv = new DataView(lfh.buffer);
    ldv.setUint32(0, 0x04034b50, true);
    ldv.setUint16(4, 20, true); // version needed
    ldv.setUint16(6, 0x0800, true); // UTF-8 flag
    ldv.setUint16(8, 0, true); // STORE (0)
    ldv.setUint16(10, 0, true); // mod time
    ldv.setUint16(12, 0x5821, true); // mod date
    ldv.setUint32(14, sum, true);
    ldv.setUint32(18, data.length, true);
    ldv.setUint32(22, data.length, true);
    ldv.setUint16(26, nameBytes.length, true);
    ldv.setUint16(28, 0, true);
    lfh.set(nameBytes, 30);

    localParts.push(lfh, data);

    // Central directory header (46 bytes + filename)
    const cdh = new Uint8Array(46 + nameBytes.length);
    const cdv = new DataView(cdh.buffer);
    cdv.setUint32(0, 0x02014b50, true);
    cdv.setUint16(4, 20, true);
    cdv.setUint16(6, 20, true);
    cdv.setUint16(8, 0x0800, true);
    cdv.setUint16(10, 0, true);
    cdv.setUint16(12, 0, true);
    cdv.setUint16(14, 0x5821, true);
    cdv.setUint32(16, sum, true);
    cdv.setUint32(20, data.length, true);
    cdv.setUint32(24, data.length, true);
    cdv.setUint16(28, nameBytes.length, true);
    cdv.setUint16(30, 0, true);
    cdv.setUint16(32, 0, true);
    cdv.setUint16(34, 0, true);
    cdv.setUint16(36, 0, true);
    cdv.setUint32(38, 0, true);
    cdv.setUint32(42, localOffset, true);
    cdh.set(nameBytes, 46);

    centralParts.push(cdh);
    localOffset += lfh.length + data.length;
  }

  const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
  const eocd = new Uint8Array(22);
  const edv = new DataView(eocd.buffer);
  edv.setUint32(0, 0x06054b50, true);
  edv.setUint16(4, 0, true);
  edv.setUint16(6, 0, true);
  edv.setUint16(8, entries.length, true);
  edv.setUint16(10, entries.length, true);
  edv.setUint32(12, centralSize, true);
  edv.setUint32(16, localOffset, true);
  edv.setUint16(20, 0, true);

  const totalSize = localOffset + centralSize + eocd.length;
  const out = new Uint8Array(totalSize);
  let pos = 0;
  for (const p of localParts) {
    out.set(p, pos);
    pos += p.length;
  }
  for (const p of centralParts) {
    out.set(p, pos);
    pos += p.length;
  }
  out.set(eocd, pos);
  return out;
}

// Compact RFC-1951 raw DEFLATE decompressor so third-party compressed .xlsx files also import cleanly
interface IHuffmanTree {
  counts: Uint16Array;
  symbols: Uint16Array;
}

function buildHuffman(lengths: Uint8Array): IHuffmanTree {
  const MAX_BITS = 15;
  const counts = new Uint16Array(MAX_BITS + 1);
  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] > 0) counts[lengths[i]]++;
  }
  const offsets = new Uint16Array(MAX_BITS + 1);
  let total = 0;
  for (let b = 1; b <= MAX_BITS; b++) {
    offsets[b] = total;
    total += counts[b];
  }
  const symbols = new Uint16Array(total);
  for (let sym = 0; sym < lengths.length; sym++) {
    const len = lengths[sym];
    if (len > 0) {
      symbols[offsets[len]++] = sym;
    }
  }
  return { counts, symbols };
}

const FIXED_LIT_TREE = (() => {
  const lens = new Uint8Array(288);
  lens.fill(8, 0, 144);
  lens.fill(9, 144, 256);
  lens.fill(7, 256, 280);
  lens.fill(8, 280, 288);
  return buildHuffman(lens);
})();

const FIXED_DIST_TREE = (() => {
  const lens = new Uint8Array(32);
  lens.fill(5);
  return buildHuffman(lens);
})();

const LEN_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
  35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258,
];
const LEN_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
  3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
  257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
  7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];
const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

function inflateRaw(src: Uint8Array, expectedSize?: number): Uint8Array {
  let out = new Uint8Array(Math.max(expectedSize || src.length * 3, 256));
  let outPos = 0;
  let bitBuf = 0;
  let bitCount = 0;
  let srcPos = 0;

  const ensureCap = (extra: number) => {
    if (outPos + extra <= out.length) return;
    let nextLen = out.length * 2;
    while (nextLen < outPos + extra) nextLen *= 2;
    const next = new Uint8Array(nextLen);
    next.set(out.subarray(0, outPos));
    out = next;
  };

  const readBits = (n: number): number => {
    while (bitCount < n) {
      bitBuf |= (src[srcPos++] ?? 0) << bitCount;
      bitCount += 8;
    }
    const val = bitBuf & ((1 << n) - 1);
    bitBuf >>>= n;
    bitCount -= n;
    return val;
  };

  const decodeSymbol = (tree: IHuffmanTree): number => {
    let code = 0;
    let first = 0;
    let index = 0;
    for (let len = 1; len <= 15; len++) {
      code |= readBits(1);
      const count = tree.counts[len];
      if (code - count < first) {
        return tree.symbols[index + (code - first)];
      }
      index += count;
      first += count;
      first <<= 1;
      code <<= 1;
    }
    throw new Error('[UniverBases] Invalid DEFLATE Huffman code');
  };

  let isFinal = 0;
  while (!isFinal) {
    isFinal = readBits(1);
    const btype = readBits(2);
    if (btype === 0) {
      // Stored block
      bitBuf = 0;
      bitCount = 0;
      const len = (src[srcPos] ?? 0) | ((src[srcPos + 1] ?? 0) << 8);
      srcPos += 4; // skip len + nlen
      ensureCap(len);
      out.set(src.subarray(srcPos, srcPos + len), outPos);
      srcPos += len;
      outPos += len;
    } else if (btype === 1 || btype === 2) {
      let litTree = FIXED_LIT_TREE;
      let distTree = FIXED_DIST_TREE;
      if (btype === 2) {
        const hlit = readBits(5) + 257;
        const hdist = readBits(5) + 1;
        const hclen = readBits(4) + 4;
        const clLens = new Uint8Array(19);
        for (let i = 0; i < hclen; i++) {
          clLens[CL_ORDER[i]] = readBits(3);
        }
        const clTree = buildHuffman(clLens);
        const totalCodes = hlit + hdist;
        const allLens = new Uint8Array(totalCodes);
        let idx = 0;
        while (idx < totalCodes) {
          const sym = decodeSymbol(clTree);
          if (sym < 16) {
            allLens[idx++] = sym;
          } else if (sym === 16) {
            const rep = readBits(2) + 3;
            const prev = allLens[idx - 1] ?? 0;
            for (let r = 0; r < rep; r++) allLens[idx++] = prev;
          } else if (sym === 17) {
            idx += readBits(3) + 3;
          } else {
            idx += readBits(7) + 11;
          }
        }
        litTree = buildHuffman(allLens.subarray(0, hlit));
        distTree = buildHuffman(allLens.subarray(hlit));
      }

      while (true) {
        const sym = decodeSymbol(litTree);
        if (sym === 256) break;
        if (sym < 256) {
          ensureCap(1);
          out[outPos++] = sym;
        } else {
          const lenIdx = sym - 257;
          const length = LEN_BASE[lenIdx] + readBits(LEN_EXTRA[lenIdx]);
          const distSym = decodeSymbol(distTree);
          const dist = DIST_BASE[distSym] + readBits(DIST_EXTRA[distSym]);
          ensureCap(length);
          let copySrc = outPos - dist;
          for (let k = 0; k < length; k++) {
            out[outPos++] = out[copySrc++];
          }
        }
      }
    } else {
      throw new Error('[UniverBases] Unsupported DEFLATE block type');
    }
  }

  return out.subarray(0, outPos);
}

function readZipEntries(bytes: Uint8Array): Map<string, Uint8Array> {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocdOffset = -1;
  const minPos = Math.max(0, bytes.length - 65558);
  for (let p = bytes.length - 22; p >= minPos; p--) {
    if (dv.getUint32(p, true) === 0x06054b50) {
      eocdOffset = p;
      break;
    }
  }
  if (eocdOffset < 0) {
    throw new Error('[UniverBases] Invalid .xlsx archive: ZIP End-of-Central-Directory not found.');
  }

  const totalEntries = dv.getUint16(eocdOffset + 10, true);
  let cdPos = dv.getUint32(eocdOffset + 16, true);
  const files = new Map<string, Uint8Array>();

  for (let i = 0; i < totalEntries; i++) {
    if (dv.getUint32(cdPos, true) !== 0x02014b50) break;
    const method = dv.getUint16(cdPos + 10, true);
    const compSize = dv.getUint32(cdPos + 20, true);
    const uncompSize = dv.getUint32(cdPos + 24, true);
    const nameLen = dv.getUint16(cdPos + 28, true);
    const extraLen = dv.getUint16(cdPos + 30, true);
    const commentLen = dv.getUint16(cdPos + 32, true);
    const localHeaderOffset = dv.getUint32(cdPos + 42, true);

    const fileName = UTF8_DECODER.decode(bytes.subarray(cdPos + 46, cdPos + 46 + nameLen));
    cdPos += 46 + nameLen + extraLen + commentLen;

    if (fileName.endsWith('/')) continue;

    const lfhNameLen = dv.getUint16(localHeaderOffset + 26, true);
    const lfhExtraLen = dv.getUint16(localHeaderOffset + 28, true);
    const dataStart = localHeaderOffset + 30 + lfhNameLen + lfhExtraLen;
    const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

    if (method === 0) {
      files.set(fileName, rawSlice);
    } else if (method === 8) {
      files.set(fileName, inflateRaw(rawSlice, uncompSize));
    } else {
      throw new Error(`[UniverBases] Unsupported ZIP compression method: ${method}`);
    }
  }

  return files;
}

// ============================================================================
// OpenXML SpreadsheetML Helpers
// ============================================================================

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXml(str: string): string {
  return str
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint( parseInt(hex, 16) ))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint( parseInt(dec, 10) ))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function colIndexToLetters(colIdxZeroBased: number): string {
  let n = colIdxZeroBased + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

function lettersToColIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.toUpperCase().charCodeAt(i);
    if (code >= 65 && code <= 90) {
      idx = idx * 26 + (code - 64);
    }
  }
  return Math.max(0, idx - 1);
}

function sanitizeSheetName(raw: string, used: Set<string>, index: number): string {
  const cleaned = raw.replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 28) || `Sheet${index + 1}`;
  let candidate = cleaned;
  let seq = 2;
  while (used.has(candidate.toLowerCase())) {
    candidate = `${cleaned.slice(0, 25)}_${seq++}`;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

export interface IExportBaseXlsxOptions {
  tableIds?: string[];
}

export function exportBaseToXlsxBytes(
  unitData: IBaseUnitData,
  options?: IExportBaseXlsxOptions
): Uint8Array {
  const targetTableIds =
    options?.tableIds && options.tableIds.length > 0
      ? options.tableIds.filter((id) => Boolean(unitData.tables[id]))
      : unitData.tableOrder.filter((id) => Boolean(unitData.tables[id]));

  const sharedStrings: string[] = [];
  const sharedStringIndex = new Map<string, number>();
  const internString = (s: string): number => {
    const existing = sharedStringIndex.get(s);
    if (existing !== undefined) return existing;
    const idx = sharedStrings.length;
    sharedStrings.push(s);
    sharedStringIndex.set(s, idx);
    return idx;
  };

  const usedSheetNames = new Set<string>();
  const sheetMetas: Array<{
    sheetId: number;
    rId: string;
    name: string;
    fileName: string;
    xml: string;
    relsFileName?: string;
    relsXml?: string;
  }> = [];

  targetTableIds.forEach((tid, sIdx) => {
    const query = queryBaseTableView(unitData, tid);
    const fields = query.visibleFields;
    const sheetName = sanitizeSheetName(query.table.name, usedSheetNames, sIdx);

    const colsXml = fields
      .map((f, cIdx) => {
        const charWidth = Math.max(12, Math.round((f.width ?? 140) / 8));
        return `<col min="${cIdx + 1}" max="${cIdx + 1}" width="${charWidth}" customWidth="1"/>`;
      })
      .join('');

    const rowsXml: string[] = [];
    const sheetHyperlinks: Array<{ ref: string; rId: string; target: string; display: string }> = [];

    // Row 1: Styled Header Row (s="1")
    const headerCells = fields
      .map((f, cIdx) => {
        const ref = `${colIndexToLetters(cIdx)}1`;
        const sstIdx = internString(f.name);
        return `<c r="${ref}" t="s" s="1"><v>${sstIdx}</v></c>`;
      })
      .join('');
    rowsXml.push(`<row r="1" ht="24" customHeight="1">${headerCells}</row>`);

    // Data Rows (Row 2..N)
    query.rows.forEach((row, rIdx) => {
      const excelRowNum = rIdx + 2;
      const cellTags = fields
        .map((field, cIdx) => {
          const ref = `${colIndexToLetters(cIdx)}${excelRowNum}`;
          const rawVal = row.values[field.id];
          const dispVal = row.displayValues[field.id] ?? '';

          if (field.type === 'checkbox') {
            return `<c r="${ref}" t="b"><v>${rawVal ? 1 : 0}</v></c>`;
          }

          if (field.type === 'progress') {
            const num = toNumericValue(rawVal);
            if (num !== null) {
              const isUnitFractionScale =
                (field.config?.end !== undefined && field.config.end <= 1) ||
                (field.config?.end === undefined && num > 0 && num < 1);
              const excelFrac = isUnitFractionScale
                ? roundToPrecision(num, 6)
                : roundToPrecision(num / 100, 6);
              return `<c r="${ref}" s="4"><v>${excelFrac}</v></c>`;
            }
          }

          if (field.type === 'person' || field.type === 'group') {
            const token = serializePeopleCellToken(rawVal, field.type);
            if (!token) return '';
            const sstIdx = internString(token);
            return `<c r="${ref}" t="s"><v>${sstIdx}</v></c>`;
          }

          const isHyperlinkField =
            field.type === 'url' ||
            (field.type === 'link' && !isRelationalLinkField(field)) ||
            Boolean(rawVal && typeof rawVal === 'object' && !Array.isArray(rawVal) && 'url' in rawVal);
          if (isHyperlinkField) {
            const hl = extractHyperlinkValue(rawVal);
            if (!hl || !hl.url) return '';
            const cellText = hl.text || hl.url;
            const sstIdx = internString(cellText);
            const hlRId = `rIdHl${sheetHyperlinks.length + 1}`;
            sheetHyperlinks.push({
              ref,
              rId: hlRId,
              target: hl.url,
              display: cellText,
            });
            return `<c r="${ref}" t="s"><v>${sstIdx}</v></c>`;
          }

          if (
            typeof rawVal === 'number' &&
            Number.isFinite(rawVal) &&
            (field.type === 'number' ||
              field.type === 'currency' ||
              field.type === 'percent' ||
              field.type === 'rating' ||
              field.type === 'autoNumber' ||
              field.type === 'numbering' ||
              field.type === 'count' ||
              field.type === 'rollup' ||
              field.type === 'formula')
          ) {
            const styleIdx = field.type === 'currency' ? 3 : 2;
            return `<c r="${ref}" s="${styleIdx}"><v>${rawVal}</v></c>`;
          }

          if (!dispVal) return '';
          const sstIdx = internString(dispVal);
          return `<c r="${ref}" t="s"><v>${sstIdx}</v></c>`;
        })
        .filter(Boolean)
        .join('');
      rowsXml.push(`<row r="${excelRowNum}">${cellTags}</row>`);
    });

    const lastCol = colIndexToLetters(Math.max(0, fields.length - 1));
    const lastRow = query.rows.length + 1;
    const hyperlinksXml =
      sheetHyperlinks.length > 0
        ? `<hyperlinks>` +
          sheetHyperlinks
            .map(
              (h) =>
                `<hyperlink ref="${h.ref}" r:id="${h.rId}" display="${escapeXml(h.display)}"/>`
            )
            .join('') +
          `</hyperlinks>`
        : '';
    const sheetXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<dimension ref="A1:${lastCol}${lastRow}"/>` +
      `<sheetViews><sheetView workbookViewId="0"/></sheetViews>` +
      `<cols>${colsXml}</cols>` +
      `<sheetData>${rowsXml.join('')}</sheetData>` +
      hyperlinksXml +
      `</worksheet>`;

    const sheetRelsXml =
      sheetHyperlinks.length > 0
        ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          sheetHyperlinks
            .map(
              (h) =>
                `<Relationship Id="${h.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeXml(h.target)}" TargetMode="External"/>`
            )
            .join('') +
          `</Relationships>`
        : undefined;

    sheetMetas.push({
      sheetId: sIdx + 1,
      rId: `rId${sIdx + 1}`,
      name: sheetName,
      fileName: `worksheets/sheet${sIdx + 1}.xml`,
      xml: sheetXml,
      relsFileName: sheetRelsXml ? `worksheets/_rels/sheet${sIdx + 1}.xml.rels` : undefined,
      relsXml: sheetRelsXml,
    });
  });

  const stylesRId = `rId${sheetMetas.length + 1}`;
  const sstRId = `rId${sheetMetas.length + 2}`;

  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
    `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>` +
    sheetMetas
      .map(
        (m) =>
          `<Override PartName="/xl/${m.fileName}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
      )
      .join('') +
    `</Types>`;

  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
    `</Relationships>`;

  const workbookXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheets>` +
    sheetMetas
      .map(
        (m) =>
          `<sheet name="${escapeXml(m.name)}" sheetId="${m.sheetId}" r:id="${m.rId}"/>`
      )
      .join('') +
    `</sheets>` +
    `</workbook>`;

  const workbookRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    sheetMetas
      .map(
        (m) =>
          `<Relationship Id="${m.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${m.fileName}"/>`
      )
      .join('') +
    `<Relationship Id="${stylesRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="${sstRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` +
    `</Relationships>`;

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;¥&quot;#,##0.00"/></numFmts>` +
    `<fonts count="2">` +
    `<font><sz val="11"/><name val="Calibri"/></font>` +
    `<font><b/><sz val="11"/><color rgb="FF1E3A8A"/><name val="Calibri"/></font>` +
    `</fonts>` +
    `<fills count="3">` +
    `<fill><patternFill patternType="none"/></fill>` +
    `<fill><patternFill patternType="gray125"/></fill>` +
    `<fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/><bgColor indexed="64"/></patternFill></fill>` +
    `</fills>` +
    `<borders count="2">` +
    `<border><left/><right/><top/><bottom/><diagonal/></border>` +
    `<border><left/><right/><top/><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>` +
    `</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="5">` +
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
    `<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>` +
    `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
    `<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
    `<xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
    `</cellXfs>` +
    `</styleSheet>`;

  const sstXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">` +
    sharedStrings
      .map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`)
      .join('') +
    `</sst>`;

  const zipInputs: IZipEntryInput[] = [
    { name: '[Content_Types].xml', data: UTF8_ENCODER.encode(contentTypesXml) },
    { name: '_rels/.rels', data: UTF8_ENCODER.encode(rootRelsXml) },
    { name: 'xl/workbook.xml', data: UTF8_ENCODER.encode(workbookXml) },
    { name: 'xl/_rels/workbook.xml.rels', data: UTF8_ENCODER.encode(workbookRelsXml) },
    { name: 'xl/styles.xml', data: UTF8_ENCODER.encode(stylesXml) },
    { name: 'xl/sharedStrings.xml', data: UTF8_ENCODER.encode(sstXml) },
    ...sheetMetas.flatMap((m) => {
      const items: IZipEntryInput[] = [
        {
          name: `xl/${m.fileName}`,
          data: UTF8_ENCODER.encode(m.xml),
        },
      ];
      if (m.relsFileName && m.relsXml) {
        items.push({
          name: `xl/${m.relsFileName}`,
          data: UTF8_ENCODER.encode(m.relsXml),
        });
      }
      return items;
    }),
  ];

  return buildZipStoreBytes(zipInputs);
}

// ============================================================================
// Pure-TS .xlsx Reader -> Multi-Table IBaseUnitData
// ============================================================================

function parseSharedStringsXml(xml: string): string[] {
  const result: string[] = [];
  const siRegex = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let siMatch: RegExpExecArray | null;
  while ((siMatch = siRegex.exec(xml)) !== null) {
    const inner = siMatch[1];
    const tRegex = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let tMatch: RegExpExecArray | null;
    let text = '';
    while ((tMatch = tRegex.exec(inner)) !== null) {
      text += unescapeXml(tMatch[1]);
    }
    result.push(text);
  }
  return result;
}

function parseStyleCategories(stylesXml?: string): {
  dateStyleIds: Set<number>;
  percentStyleIds: Set<number>;
} {
  const dateStyleIds = new Set<number>();
  const percentStyleIds = new Set<number>();
  if (!stylesXml) return { dateStyleIds, percentStyleIds };

  const customDateFmtIds = new Set<number>();
  const customPercentFmtIds = new Set<number>();
  const fmtRegex = /<numFmt\b([^>]*)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = fmtRegex.exec(stylesXml)) !== null) {
    const attrs = m[1];
    const idMatch = /\bnumFmtId="(\d+)"/.exec(attrs);
    const codeMatch = /\bformatCode="([^"]*)"/.exec(attrs);
    if (idMatch && codeMatch) {
      const fmtId = Number(idMatch[1]);
      const code = unescapeXml(codeMatch[1]).toLowerCase();
      if (code.includes('%')) {
        customPercentFmtIds.add(fmtId);
      } else if (/[ymd]/.test(code) && !/[#0]/.test(code)) {
        customDateFmtIds.add(fmtId);
      }
    }
  }

  const cellXfsMatch = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml);
  if (!cellXfsMatch) return { dateStyleIds, percentStyleIds };

  const xfRegex = /<xf\b([^>]*)(?:\/>|>[\s\S]*?<\/xf>)/g;
  let xfIdx = 0;
  while ((m = xfRegex.exec(cellXfsMatch[1])) !== null) {
    const numFmtMatch = /\bnumFmtId="(\d+)"/.exec(m[1]);
    if (numFmtMatch) {
      const fmtId = Number(numFmtMatch[1]);
      const isBuiltinDate = (fmtId >= 14 && fmtId <= 22) || (fmtId >= 45 && fmtId <= 47);
      const isBuiltinPercent = fmtId === 9 || fmtId === 10;
      if (isBuiltinPercent || customPercentFmtIds.has(fmtId)) {
        percentStyleIds.add(xfIdx);
      } else if (isBuiltinDate || customDateFmtIds.has(fmtId)) {
        dateStyleIds.add(xfIdx);
      }
    }
    xfIdx++;
  }
  return { dateStyleIds, percentStyleIds };
}

function excelSerialToIsoDate(serial: number): string {
  // Excel 1900 epoch (accounting for 1900 leap-year quirk)
  const utcDays = Math.floor(serial - 25569);
  const ms = utcDays * 86400000;
  return new Date(ms).toISOString().slice(0, 10);
}

function parseWorksheetHyperlinks(
  sheetXml: string,
  sheetRelsXml?: string
): Map<string, { url: string; display?: string }> {
  const relsById = new Map<string, string>();
  if (sheetRelsXml) {
    const relRegex = /<Relationship\b([^>]*)\/?>/g;
    let rm: RegExpExecArray | null;
    while ((rm = relRegex.exec(sheetRelsXml)) !== null) {
      const idM = /\bId="([^"]+)"/.exec(rm[1]);
      const targetM = /\bTarget="([^"]+)"/.exec(rm[1]);
      const typeM = /\bType="([^"]+)"/.exec(rm[1]);
      if (idM && targetM && (!typeM || typeM[1].toLowerCase().includes('hyperlink'))) {
        relsById.set(idM[1], unescapeXml(targetM[1]));
      }
    }
  }

  const out = new Map<string, { url: string; display?: string }>();
  const hlBlockMatch = /<hyperlinks\b[^>]*>([\s\S]*?)<\/hyperlinks>/.exec(sheetXml);
  if (!hlBlockMatch) return out;

  const hlRegex = /<hyperlink\b([^>]*)\/?>/g;
  let hm: RegExpExecArray | null;
  while ((hm = hlRegex.exec(hlBlockMatch[1])) !== null) {
    const attrs = hm[1];
    const refM = /\bref="([A-Za-z]+)(\d+)"/.exec(attrs);
    if (!refM) continue;
    const colIdx = lettersToColIndex(refM[1]);
    const rowIdx = Math.max(0, Number(refM[2]) - 1);
    const ridM = /\br:id="([^"]+)"/.exec(attrs);
    const locM = /\blocation="([^"]+)"/.exec(attrs);
    const dispM = /\bdisplay="([^"]*)"/.exec(attrs);
    const url = (ridM ? relsById.get(ridM[1]) : undefined) ?? (locM ? unescapeXml(locM[1]) : '');
    if (!url) continue;
    out.set(`${rowIdx}:${colIdx}`, {
      url,
      display: dispM ? unescapeXml(dispM[1]) : undefined,
    });
  }
  return out;
}

function parseWorksheetGrid(
  sheetXml: string,
  sharedStrings: string[],
  dateStyleIds: Set<number>,
  percentStyleIds: Set<number>,
  sheetRelsXml?: string
): { grid: string[][]; hyperlinksByCoord: Map<string, IBaseHyperlinkValue> } {
  const rawHyperlinks = parseWorksheetHyperlinks(sheetXml, sheetRelsXml);
  const hyperlinksByCoord = new Map<string, IBaseHyperlinkValue>();
  const grid: string[][] = [];
  const rowRegex = /<row\b([^>]*)>([\s\S]*?)<\/row>/g;
  let rowMatch: RegExpExecArray | null;
  let autoRowIdx = 0;

  while ((rowMatch = rowRegex.exec(sheetXml)) !== null) {
    const rAttr = /\br="(\d+)"/.exec(rowMatch[1]);
    const rowIndex = rAttr ? Math.max(0, Number(rAttr[1]) - 1) : autoRowIdx;
    autoRowIdx = rowIndex + 1;

    while (grid.length <= rowIndex) grid.push([]);
    const rowArr = grid[rowIndex];

    const cellRegex = /<c\b([^>]*)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let cellMatch: RegExpExecArray | null;
    let nextColIdx = 0;

    while ((cellMatch = cellRegex.exec(rowMatch[2])) !== null) {
      const cAttrs = cellMatch[1];
      const cBody = cellMatch[2] ?? '';
      const refMatch = /\br="([A-Za-z]+)\d+"/.exec(cAttrs);
      const colIdx = refMatch ? lettersToColIndex(refMatch[1]) : nextColIdx;
      nextColIdx = colIdx + 1;

      const typeMatch = /\bt="([^"]*)"/.exec(cAttrs);
      const styleMatch = /\bs="(\d+)"/.exec(cAttrs);
      const cellType = typeMatch ? typeMatch[1] : 'n';
      const styleIdx = styleMatch ? Number(styleMatch[1]) : 0;

      let strVal = '';
      if (cellType === 'inlineStr') {
        const tMatch = /<t\b[^>]*>([\s\S]*?)<\/t>/.exec(cBody);
        strVal = tMatch ? unescapeXml(tMatch[1]) : '';
      } else {
        const vMatch = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(cBody);
        const rawV = vMatch ? unescapeXml(vMatch[1]).trim() : '';
        if (cellType === 's') {
          const sstIdx = Number(rawV);
          strVal = sharedStrings[sstIdx] ?? '';
        } else if (cellType === 'b') {
          strVal = rawV === '1' || rawV.toLowerCase() === 'true' ? 'true' : 'false';
        } else if (cellType === 'str' || cellType === 'e') {
          strVal = rawV;
        } else if (rawV !== '') {
          const num = Number(rawV);
          if (percentStyleIds.has(styleIdx) && Number.isFinite(num)) {
            strVal = `${roundToPrecision(num * 100, 4)}%`;
          } else if (
            dateStyleIds.has(styleIdx) &&
            Number.isFinite(num) &&
            num > 20000 &&
            num < 80000
          ) {
            strVal = excelSerialToIsoDate(num);
          } else {
            strVal = rawV;
          }
        }
      }

      const coordKey = `${rowIndex}:${colIdx}`;
      const hl = rawHyperlinks.get(coordKey);
      if (hl && hl.url) {
        const displayText = strVal || hl.display || hl.url;
        hyperlinksByCoord.set(
          coordKey,
          displayText && displayText !== hl.url
            ? { text: displayText, url: hl.url }
            : { url: hl.url }
        );
        strVal = displayText && displayText !== hl.url ? `[${displayText}](${hl.url})` : hl.url;
      }

      while (rowArr.length <= colIdx) rowArr.push('');
      rowArr[colIdx] = strVal;
    }
  }

  return { grid, hyperlinksByCoord };
}

export interface IImportXlsxToBaseOptions {
  id?: string;
  name?: string;
}

export function importXlsxBytesToBase(
  bytes: Uint8Array,
  options?: IImportXlsxToBaseOptions
): IBaseUnitData {
  const zipMap = readZipEntries(bytes);
  const getText = (p: string): string | undefined => {
    const clean = p.replace(/^\/+/, '');
    const buf = zipMap.get(clean);
    return buf ? UTF8_DECODER.decode(buf) : undefined;
  };

  const workbookXml = getText('xl/workbook.xml');
  if (!workbookXml) {
    throw new Error('[UniverBases] Invalid .xlsx file: xl/workbook.xml missing.');
  }

  const sharedStringsXml = getText('xl/sharedStrings.xml');
  const sharedStrings = sharedStringsXml ? parseSharedStringsXml(sharedStringsXml) : [];
  const { dateStyleIds, percentStyleIds } = parseStyleCategories(getText('xl/styles.xml'));

  // Map rId -> Target worksheet path from xl/_rels/workbook.xml.rels
  const relsMap = new Map<string, string>();
  const workbookRelsXml = getText('xl/_rels/workbook.xml.rels') ?? '';
  const relRegex = /<Relationship\b([^>]*)\/?>/g;
  let relMatch: RegExpExecArray | null;
  while ((relMatch = relRegex.exec(workbookRelsXml)) !== null) {
    const idM = /\bId="([^"]+)"/.exec(relMatch[1]);
    const targetM = /\bTarget="([^"]+)"/.exec(relMatch[1]);
    if (idM && targetM) {
      const target = targetM[1].startsWith('/')
        ? targetM[1].slice(1)
        : `xl/${targetM[1].replace(/^\.\//, '')}`;
      relsMap.set(idM[1], target);
    }
  }

  const tables: Record<string, IBaseTable> = {};
  const tableOrder: string[] = [];

  const sheetTagRegex = /<sheet\b([^>]*)\/?>/g;
  let sheetMatch: RegExpExecArray | null;
  let sheetIdx = 0;

  while ((sheetMatch = sheetTagRegex.exec(workbookXml)) !== null) {
    const attrs = sheetMatch[1];
    const nameM = /\bname="([^"]+)"/.exec(attrs);
    const ridM = /\br:id="([^"]+)"/.exec(attrs);
    const sheetName = nameM ? unescapeXml(nameM[1]) : `数据表 ${sheetIdx + 1}`;
    const targetPath =
      (ridM ? relsMap.get(ridM[1]) : undefined) ??
      `xl/worksheets/sheet${sheetIdx + 1}.xml`;

    const wsXml = getText(targetPath);
    if (!wsXml) {
      sheetIdx++;
      continue;
    }

    const slashIdx = targetPath.lastIndexOf('/');
    const wsDir = slashIdx >= 0 ? targetPath.slice(0, slashIdx) : '';
    const wsBase = slashIdx >= 0 ? targetPath.slice(slashIdx + 1) : targetPath;
    const wsRelsPath = wsDir ? `${wsDir}/_rels/${wsBase}.rels` : `_rels/${wsBase}.rels`;
    const wsRelsXml = getText(wsRelsPath);

    const { grid, hyperlinksByCoord } = parseWorksheetGrid(
      wsXml,
      sharedStrings,
      dateStyleIds,
      percentStyleIds,
      wsRelsXml
    );
    const tid = `tbl_${sheetIdx + 1}_${generateRandomId(4)}`;
    const table = buildBaseTableFromGridRows(grid.length ? grid : [['标题']], {
      tableId: tid,
      tableName: sheetName,
      hyperlinksByCoord,
    });
    tables[tid] = table;
    tableOrder.push(tid);
    sheetIdx++;
  }

  if (tableOrder.length === 0) {
    const fallbackTbl = buildBaseTableFromGridRows([['标题']], {
      tableId: `tbl_1_${generateRandomId(4)}`,
      tableName: 'Sheet1',
    });
    tables[fallbackTbl.id] = fallbackTbl;
    tableOrder.push(fallbackTbl.id);
  }

  const firstTbl = tables[tableOrder[0]];
  return createDefaultBaseUnitData({
    id: options?.id || `base-${generateRandomId(6)}`,
    name: options?.name || '导入多维数据簿',
    activeTableId: firstTbl.id,
    activeViewId: firstTbl.activeViewId,
    tableOrder,
    tables,
  });
}
