import {
  BorderStyleTypes,
  CellValueType,
  generateRandomId,
  type IBorderStyleData,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  LocaleType,
  type Nullable,
  type Workbook,
} from '@univerjs/core';

export const ODS_MIME_TYPE = 'application/vnd.oasis.opendocument.spreadsheet';

const ODS_CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function odsCrc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = ODS_CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function isPureAscii(str: string): boolean {
  for (let i = 0; i < str.length; i++) {
    if (str.charCodeAt(i) > 0x7f) return false;
  }
  return true;
}

/**
 * Packs an ODF-compliant ZIP archive where entry 0 (`mimetype`) is stored uncompressed
 * at offset 30 with zero extra-field bytes per OASIS ODF 1.2 Part 3 §3.3.
 */
function packOdsZip(files: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
  const encoder = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = encoder.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? encoder.encode(f.content) : f.content;
    const flags = isPureAscii(f.name) ? 0x0000 : 0x0800;
    return {
      nameBytes,
      dataBytes,
      flags,
      crc: odsCrc32(dataBytes),
      offset: 0,
    };
  });

  let localTotal = 0;
  for (const e of entries) {
    e.offset = localTotal;
    localTotal += 30 + e.nameBytes.length + e.dataBytes.length;
  }

  let centralTotal = 0;
  for (const e of entries) {
    centralTotal += 46 + e.nameBytes.length;
  }

  const out = new Uint8Array(localTotal + centralTotal + 22);
  const view = new DataView(out.buffer);
  let pos = 0;

  for (const e of entries) {
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, e.flags, true);
    view.setUint16(pos + 8, 0, true); // Store method (uncompressed)
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0x5821, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.dataBytes.length, true);
    view.setUint32(pos + 22, e.dataBytes.length, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true); // Zero extra-field length (mandatory for ODF mimetype)
    pos += 30;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
    out.set(e.dataBytes, pos);
    pos += e.dataBytes.length;
  }

  const cdStart = pos;
  for (const e of entries) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 8, e.flags, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0, true);
    view.setUint16(pos + 14, 0x5821, true);
    view.setUint32(pos + 16, e.crc, true);
    view.setUint32(pos + 20, e.dataBytes.length, true);
    view.setUint32(pos + 24, e.dataBytes.length, true);
    view.setUint16(pos + 28, e.nameBytes.length, true);
    view.setUint16(pos + 30, 0, true);
    view.setUint16(pos + 32, 0, true);
    view.setUint16(pos + 34, 0, true);
    view.setUint16(pos + 36, 0, true);
    view.setUint32(pos + 38, 0, true);
    view.setUint32(pos + 42, e.offset, true);
    pos += 46;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
  }

  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 4, 0, true);
  view.setUint16(pos + 6, 0, true);
  view.setUint16(pos + 8, entries.length, true);
  view.setUint16(pos + 10, entries.length, true);
  view.setUint32(pos + 12, centralTotal, true);
  view.setUint32(pos + 16, cdStart, true);
  view.setUint16(pos + 20, 0, true);

  return out;
}

// ============================================================================
// Pure-TS Synchronous RFC 1951 DEFLATE Decompressor (Browser + Node Safe)
// ============================================================================

const FIXED_LIT_LENGTHS = (() => {
  const arr = new Uint8Array(288);
  for (let i = 0; i <= 143; i++) arr[i] = 8;
  for (let i = 144; i <= 255; i++) arr[i] = 9;
  for (let i = 256; i <= 279; i++) arr[i] = 7;
  for (let i = 280; i <= 287; i++) arr[i] = 8;
  return arr;
})();

const FIXED_DIST_LENGTHS = (() => {
  const arr = new Uint8Array(32);
  arr.fill(5);
  return arr;
})();

const LENGTH_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131,
  163, 195, 227, 258,
];
const LENGTH_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049,
  3073, 4097, 6145, 8193, 12289, 16385, 24577,
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
];
const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

interface IHuffmanTree {
  counts: Uint16Array;
  symbols: Uint16Array;
}

function buildHuffmanTree(lengths: Uint8Array): IHuffmanTree {
  const maxBits = 15;
  const counts = new Uint16Array(maxBits + 1);
  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] > 0) counts[lengths[i]]++;
  }
  const offsets = new Uint16Array(maxBits + 1);
  let total = 0;
  for (let bits = 1; bits <= maxBits; bits++) {
    offsets[bits] = total;
    total += counts[bits];
  }
  const symbols = new Uint16Array(lengths.length);
  for (let sym = 0; sym < lengths.length; sym++) {
    const len = lengths[sym];
    if (len > 0) {
      symbols[offsets[len]++] = sym;
    }
  }
  return { counts, symbols };
}

const FIXED_LIT_TREE = buildHuffmanTree(FIXED_LIT_LENGTHS);
const FIXED_DIST_TREE = buildHuffmanTree(FIXED_DIST_LENGTHS);

export function inflateRawSync(src: Uint8Array): Uint8Array {
  let bitPos = 0;
  const totalBits = src.length * 8;

  const readBits = (n: number): number => {
    let val = 0;
    for (let i = 0; i < n; i++) {
      if (bitPos >= totalBits) {
        throw new Error('Unexpected end of DEFLATE stream');
      }
      const byteIdx = bitPos >>> 3;
      const bitOffset = bitPos & 7;
      val |= ((src[byteIdx] >>> bitOffset) & 1) << i;
      bitPos++;
    }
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
      first = (first + count) << 1;
      code <<= 1;
    }
    throw new Error('Invalid Huffman code in DEFLATE stream');
  };

  let out = new Uint8Array(Math.max(256, src.length * 4));
  let outLen = 0;
  const ensureCap = (extra: number) => {
    if (outLen + extra <= out.length) return;
    let nextCap = out.length * 2;
    while (nextCap < outLen + extra) nextCap *= 2;
    const grown = new Uint8Array(nextCap);
    grown.set(out.subarray(0, outLen));
    out = grown;
  };

  let isFinal = 0;
  while (!isFinal) {
    isFinal = readBits(1);
    const bType = readBits(2);

    if (bType === 0) {
      // Uncompressed block: align to next byte boundary
      bitPos = (bitPos + 7) & ~7;
      const byteIdx = bitPos >>> 3;
      if (byteIdx + 4 > src.length) {
        throw new Error('Truncated uncompressed DEFLATE block');
      }
      const len = src[byteIdx] | (src[byteIdx + 1] << 8);
      const dataStart = byteIdx + 4;
      if (dataStart + len > src.length) {
        throw new Error('Corrupt uncompressed DEFLATE block length');
      }
      ensureCap(len);
      out.set(src.subarray(dataStart, dataStart + len), outLen);
      outLen += len;
      bitPos = (dataStart + len) * 8;
      continue;
    }

    let litTree: IHuffmanTree;
    let distTree: IHuffmanTree;

    if (bType === 1) {
      litTree = FIXED_LIT_TREE;
      distTree = FIXED_DIST_TREE;
    } else if (bType === 2) {
      const hlit = readBits(5) + 257;
      const hdist = readBits(5) + 1;
      const hclen = readBits(4) + 4;
      const clLengths = new Uint8Array(19);
      for (let i = 0; i < hclen; i++) {
        clLengths[CL_ORDER[i]] = readBits(3);
      }
      const clTree = buildHuffmanTree(clLengths);
      const allLengths = new Uint8Array(hlit + hdist);
      let idx = 0;
      while (idx < hlit + hdist) {
        const sym = decodeSymbol(clTree);
        if (sym < 16) {
          allLengths[idx++] = sym;
        } else if (sym === 16) {
          const prev = idx > 0 ? allLengths[idx - 1] : 0;
          const repeat = readBits(2) + 3;
          for (let r = 0; r < repeat; r++) allLengths[idx++] = prev;
        } else if (sym === 17) {
          const repeat = readBits(3) + 3;
          for (let r = 0; r < repeat; r++) allLengths[idx++] = 0;
        } else {
          const repeat = readBits(7) + 11;
          for (let r = 0; r < repeat; r++) allLengths[idx++] = 0;
        }
      }
      litTree = buildHuffmanTree(allLengths.subarray(0, hlit));
      distTree = buildHuffmanTree(allLengths.subarray(hlit));
    } else {
      throw new Error(`Invalid DEFLATE block type: ${bType}`);
    }

    while (true) {
      const sym = decodeSymbol(litTree);
      if (sym < 256) {
        ensureCap(1);
        out[outLen++] = sym;
      } else if (sym === 256) {
        break;
      } else {
        const lenIdx = sym - 257;
        const length = LENGTH_BASE[lenIdx] + readBits(LENGTH_EXTRA[lenIdx]);
        const distSym = decodeSymbol(distTree);
        const dist = DIST_BASE[distSym] + readBits(DIST_EXTRA[distSym]);
        if (dist > outLen) {
          throw new Error('Invalid DEFLATE lookback distance');
        }
        ensureCap(length);
        for (let k = 0; k < length; k++) {
          out[outLen] = out[outLen - dist];
          outLen++;
        }
      }
    }
  }

  return out.subarray(0, outLen);
}

function readOdsZipTextEntries(bytes: Uint8Array): Map<string, string> {
  if (!bytes || bytes.byteLength < 22) {
    throw new Error('Invalid ODS archive: byte length too short');
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const decoder = new TextDecoder();
  const files = new Map<string, string>();

  let eocdOffset = -1;
  for (let i = bytes.byteLength - 22; i >= Math.max(0, bytes.byteLength - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset < 0) {
    throw new Error('Invalid ODS archive: ZIP central directory not found');
  }

  const entryCount = view.getUint16(eocdOffset + 10, true);
  let cdOffset = view.getUint32(eocdOffset + 16, true);

  for (let idx = 0; idx < entryCount && cdOffset + 46 <= bytes.byteLength; idx++) {
    if (view.getUint32(cdOffset, true) !== 0x02014b50) {
      throw new Error('Corrupt ODS archive central directory');
    }
    const method = view.getUint16(cdOffset + 10, true);
    const compSize = view.getUint32(cdOffset + 20, true);
    const nameLen = view.getUint16(cdOffset + 28, true);
    const extraLen = view.getUint16(cdOffset + 30, true);
    const commentLen = view.getUint16(cdOffset + 32, true);
    const localHeaderOffset = view.getUint32(cdOffset + 42, true);
    const name = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));

    if (name === 'mimetype' || name.endsWith('.xml')) {
      const localNameLen = view.getUint16(localHeaderOffset + 26, true);
      const localExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
      const rawSlice = bytes.subarray(dataStart, dataStart + compSize);
      const uncompressed =
        method === 0
          ? rawSlice
          : method === 8
            ? inflateRawSync(rawSlice)
            : (() => {
                throw new Error(`Unsupported ZIP compression method in ODS: ${method}`);
              })();
      files.set(name, decoder.decode(uncompressed));
    }

    cdOffset += 46 + nameLen + extraLen + commentLen;
  }

  return files;
}

// ============================================================================
// XML & Style Helpers for OpenDocument Spreadsheet (`.ods`)
// ============================================================================

function escapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function normalizeHexColor(raw?: Nullable<string>): string | null {
  if (!raw) return null;
  const clean = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean.toUpperCase()}`;
  if (/^[0-9a-fA-F]{8}$/.test(clean)) return `#${clean.slice(-6).toUpperCase()}`;
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return `#${clean[0]}${clean[0]}${clean[1]}${clean[1]}${clean[2]}${clean[2]}`.toUpperCase();
  }
  return null;
}

function resolveCellStyle(
  cell: Nullable<ICellData>,
  stylesMap: Record<string, Nullable<IStyleData>>
): Nullable<IStyleData> {
  if (!cell?.s) return null;
  if (typeof cell.s === 'string') return stylesMap[cell.s] ?? null;
  return cell.s;
}

function formatOdsBorderSpec(edge?: Nullable<IBorderStyleData>): string | null {
  if (!edge || edge.s === BorderStyleTypes.NONE) return null;
  const color = normalizeHexColor(edge.cl?.rgb) ?? '#000000';
  const widthPt =
    edge.s === BorderStyleTypes.THICK
      ? '2pt'
      : edge.s === BorderStyleTypes.MEDIUM || edge.s === BorderStyleTypes.MEDIUM_DASHED
        ? '1.25pt'
        : '0.75pt';
  const lineStyle =
    edge.s === BorderStyleTypes.DOUBLE
      ? 'double'
      : edge.s === BorderStyleTypes.DASHED || edge.s === BorderStyleTypes.MEDIUM_DASHED
        ? 'dashed'
        : edge.s === BorderStyleTypes.DOTTED
          ? 'dotted'
          : 'solid';
  return `${widthPt} ${lineStyle} ${color}`;
}

function parseOdsBorderSpec(spec?: string): IBorderStyleData | undefined {
  if (!spec || spec.trim() === 'none') return undefined;
  const lower = spec.toLowerCase();
  const colorMatch = spec.match(/#([0-9a-fA-F]{3,8})/);
  const rgb = colorMatch ? normalizeHexColor(colorMatch[0]) ?? '#000000' : '#000000';
  let s = BorderStyleTypes.THIN;
  if (lower.includes('double')) s = BorderStyleTypes.DOUBLE;
  else if (lower.includes('dashed')) s = BorderStyleTypes.DASHED;
  else if (lower.includes('dotted')) s = BorderStyleTypes.DOTTED;
  else {
    const ptMatch = lower.match(/([0-9.]+)\s*pt/);
    if (ptMatch) {
      const pt = Number(ptMatch[1]);
      if (pt >= 1.8) s = BorderStyleTypes.THICK;
      else if (pt >= 1.1) s = BorderStyleTypes.MEDIUM;
    }
  }
  return { s, cl: { rgb } };
}

function parseOdsLengthToPx(raw?: string): number | undefined {
  if (!raw) return undefined;
  const m = raw.trim().match(/^([0-9.]+)\s*(pt|px|cm|mm|in)?$/i);
  if (!m) return undefined;
  const val = Number(m[1]);
  if (!Number.isFinite(val) || val <= 0) return undefined;
  const unit = (m[2] ?? 'pt').toLowerCase();
  if (unit === 'px') return Math.round(val * 10) / 10;
  if (unit === 'pt') return Math.round((val / 0.75) * 10) / 10;
  if (unit === 'in') return Math.round(val * 96 * 10) / 10;
  if (unit === 'cm') return Math.round((val / 2.54) * 96 * 10) / 10;
  if (unit === 'mm') return Math.round((val / 25.4) * 96 * 10) / 10;
  return Math.round(val);
}

function escapeOdsParagraphText(line: string): string {
  // Preserve runs of multiple spaces via <text:s text:c="N"/>
  return escapeXml(line).replace(/ {2,}/g, (spaces) => ` <text:s text:c="${spaces.length - 1}"/>`);
}

function parseOdsParagraphsToString(cellInnerXml: string): string {
  const paragraphs: string[] = [];
  for (const pm of cellInnerXml.matchAll(/<text:p\b[^>]*>([\s\S]*?)<\/text:p>/g)) {
    let pContent = pm[1]
      .replace(/<text:s\b[^>]*\btext:c="(\d+)"[^>]*\/>/g, (_m, cStr) => ' '.repeat(Number(cStr)))
      .replace(/<text:s\b[^>]*\/>/g, ' ')
      .replace(/<text:tab\b[^>]*\/>/g, '\t')
      .replace(/<text:line-break\b[^>]*\/>/g, '\n')
      .replace(/<[^>]+>/g, '');
    pContent = unescapeXml(pContent);
    paragraphs.push(pContent);
  }
  return paragraphs.join('\n');
}

function normalizeOdsFormulaToUniver(rawFormula: string): string {
  let f = unescapeXml(rawFormula).trim();
  f = f.replace(/^(?:of|oooc):/i, '').trim();
  if (!f.startsWith('=')) {
    f = `=${f}`;
  }

  // Convert OpenFormula bracketed cell/range references `[.B2:.B5]` or `[$Sheet2.A1]` to Excel A1 syntax
  f = f.replace(/\[([^\[\]]+)\]/g, (_m, inner: string) => {
    const convertEndpoint = (ep: string): { sheet?: string; cell: string } => {
      const trimmed = ep.trim();
      const dotIdx = trimmed.lastIndexOf('.');
      if (dotIdx < 0) return { cell: trimmed };
      const rawSheet = trimmed.slice(0, dotIdx).replace(/^\$/, '').trim();
      const cell = trimmed.slice(dotIdx + 1).trim();
      return rawSheet ? { sheet: rawSheet, cell } : { cell };
    };

    const colonIdx = inner.indexOf(':');
    if (colonIdx > 0) {
      const left = convertEndpoint(inner.slice(0, colonIdx));
      const right = convertEndpoint(inner.slice(colonIdx + 1));
      const sheetPrefix = left.sheet ? `${left.sheet}!` : '';
      return `${sheetPrefix}${left.cell}:${right.cell}`;
    }
    const single = convertEndpoint(inner);
    return single.sheet ? `${single.sheet}!${single.cell}` : single.cell;
  });

  // Convert OpenFormula `;` argument separators outside quoted strings into `,`
  let out = '';
  let quote: string | null = null;
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (quote) {
      out += ch;
      if (ch === quote) quote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      out += ch;
      continue;
    }
    out += ch === ';' ? ',' : ch;
  }

  return out;
}

// ============================================================================
// `exportOdsBytes`: Pure-TS OpenDocument `.ods` Writer
// ============================================================================

/**
 * Encodes a Univer `IWorkbookData` snapshot (or `Workbook`) into a valid zero-dependency
 * OpenDocument Spreadsheet (`.ods`) binary archive.
 */
export function exportOdsBytes(
  workbookInput: IWorkbookData | Partial<IWorkbookData> | Workbook
): Uint8Array {
  const snapshot: Partial<IWorkbookData> =
    workbookInput && typeof (workbookInput as Workbook).save === 'function'
      ? (workbookInput as Workbook).save()
      : (workbookInput as Partial<IWorkbookData>);

  const stylesMap = snapshot.styles ?? {};
  const sheetOrder =
    snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {});

  const colStyleXmlList: string[] = [];
  const colStyleByKey = new Map<string, string>();
  const getColStyleName = (widthPx: number): string => {
    const widthPt = (Math.max(20, widthPx) * 0.75).toFixed(2);
    const key = widthPt;
    const hit = colStyleByKey.get(key);
    if (hit) return hit;
    const name = `co${colStyleXmlList.length + 1}`;
    colStyleByKey.set(key, name);
    colStyleXmlList.push(
      `<style:style style:name="${name}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${widthPt}pt"/></style:style>`
    );
    return name;
  };

  const rowStyleXmlList: string[] = [];
  const rowStyleByKey = new Map<string, string>();
  const getRowStyleName = (heightPx: number): string => {
    const heightPt = (Math.max(12, heightPx) * 0.75).toFixed(2);
    const key = heightPt;
    const hit = rowStyleByKey.get(key);
    if (hit) return hit;
    const name = `ro${rowStyleXmlList.length + 1}`;
    rowStyleByKey.set(key, name);
    rowStyleXmlList.push(
      `<style:style style:name="${name}" style:family="table-row"><style:table-row-properties style:row-height="${heightPt}pt" fo:break-before="auto" style:use-optimal-row-height="false"/></style:style>`
    );
    return name;
  };

  const cellStyleXmlList: string[] = [];
  const cellStyleByKey = new Map<string, string>();
  const getCellStyleName = (st: Nullable<IStyleData>): string | null => {
    if (!st) return null;
    const cellProps: string[] = [];
    const paraProps: string[] = [];
    const textProps: string[] = [];

    const bgHex = normalizeHexColor(st.bg?.rgb);
    if (bgHex) cellProps.push(`fo:background-color="${bgHex}"`);
    if (st.tb === 3) cellProps.push('fo:wrap-option="wrap"');
    if (st.vt === 1) cellProps.push('style:vertical-align="top"');
    else if (st.vt === 2) cellProps.push('style:vertical-align="middle"');
    else if (st.vt === 3) cellProps.push('style:vertical-align="bottom"');

    const bdT = formatOdsBorderSpec(st.bd?.t);
    const bdB = formatOdsBorderSpec(st.bd?.b);
    const bdL = formatOdsBorderSpec(st.bd?.l);
    const bdR = formatOdsBorderSpec(st.bd?.r);
    if (bdT && bdT === bdB && bdT === bdL && bdT === bdR) {
      cellProps.push(`fo:border="${bdT}"`);
    } else {
      if (bdT) cellProps.push(`fo:border-top="${bdT}"`);
      if (bdB) cellProps.push(`fo:border-bottom="${bdB}"`);
      if (bdL) cellProps.push(`fo:border-left="${bdL}"`);
      if (bdR) cellProps.push(`fo:border-right="${bdR}"`);
    }

    if (st.ht === 2) paraProps.push('fo:text-align="center"');
    else if (st.ht === 3) paraProps.push('fo:text-align="end"');
    else if (st.ht === 1) paraProps.push('fo:text-align="start"');

    if (st.bl === 1) {
      textProps.push('fo:font-weight="bold"', 'style:font-weight-asian="bold"');
    }
    if (st.it === 1) {
      textProps.push('fo:font-style="italic"', 'style:font-style-asian="italic"');
    }
    if (st.ul?.s === 1) {
      textProps.push('style:text-underline-style="solid"');
    }
    if (st.st?.s === 1) {
      textProps.push('style:text-line-through-style="solid"');
    }
    const fgHex = normalizeHexColor(st.cl?.rgb);
    if (fgHex) textProps.push(`fo:color="${fgHex}"`);
    if (typeof st.fs === 'number' && st.fs > 0) {
      textProps.push(`fo:font-size="${st.fs}pt"`, `style:font-size-asian="${st.fs}pt"`);
    }
    if (st.ff) {
      textProps.push(`style:font-name="${escapeXml(st.ff)}"`);
    }

    if (cellProps.length === 0 && paraProps.length === 0 && textProps.length === 0) {
      return null;
    }

    const innerXml = [
      cellProps.length > 0 ? `<style:table-cell-properties ${cellProps.join(' ')}/>` : '',
      paraProps.length > 0 ? `<style:paragraph-properties ${paraProps.join(' ')}/>` : '',
      textProps.length > 0 ? `<style:text-properties ${textProps.join(' ')}/>` : '',
    ]
      .filter(Boolean)
      .join('');

    const existing = cellStyleByKey.get(innerXml);
    if (existing) return existing;
    const name = `ce${cellStyleXmlList.length + 1}`;
    cellStyleByKey.set(innerXml, name);
    cellStyleXmlList.push(
      `<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default">${innerXml}</style:style>`
    );
    return name;
  };

  const tableXmlList: string[] = [];

  sheetOrder.forEach((sid, sheetIdx) => {
    const sheet = snapshot.sheets?.[sid];
    if (!sheet) return;
    const sheetName = sheet.name || `Sheet${sheetIdx + 1}`;
    const cells = sheet.cellData ?? {};
    const merges = sheet.mergeData ?? [];

    let maxRow = -1;
    let maxCol = -1;

    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell) continue;
        if (
          (cell.v !== undefined && cell.v !== null && String(cell.v) !== '') ||
          cell.f ||
          cell.s
        ) {
          if (r > maxRow) maxRow = r;
          if (c > maxCol) maxCol = c;
        }
      }
    }
    for (const m of merges) {
      if (m.endRow > maxRow) maxRow = m.endRow;
      if (m.endColumn > maxCol) maxCol = m.endColumn;
    }
    for (const ck of Object.keys(sheet.columnData ?? {})) {
      const c = Number(ck);
      if (!Number.isNaN(c) && (sheet.columnData?.[c]?.w || sheet.columnData?.[c]?.hd === 1)) {
        if (c > maxCol) maxCol = c;
      }
    }
    for (const rk of Object.keys(sheet.rowData ?? {})) {
      const r = Number(rk);
      if (!Number.isNaN(r) && (sheet.rowData?.[r]?.h || sheet.rowData?.[r]?.hd === 1)) {
        if (r > maxRow) maxRow = r;
      }
    }

    if (maxRow < 0) maxRow = 0;
    if (maxCol < 0) maxCol = 0;

    // Build merge master & covered lookup
    const mergeMasterMap = new Map<string, { colSpan: number; rowSpan: number }>();
    const coveredSet = new Set<string>();
    for (const m of merges) {
      const colSpan = Math.max(1, m.endColumn - m.startColumn + 1);
      const rowSpan = Math.max(1, m.endRow - m.startRow + 1);
      if (colSpan === 1 && rowSpan === 1) continue;
      mergeMasterMap.set(`${m.startRow}:${m.startColumn}`, { colSpan, rowSpan });
      for (let rr = m.startRow; rr <= m.endRow; rr++) {
        for (let cc = m.startColumn; cc <= m.endColumn; cc++) {
          if (rr !== m.startRow || cc !== m.startColumn) {
            coveredSet.add(`${rr}:${cc}`);
          }
        }
      }
    }

    // Build `<table:table-column>` runs (grouping identical consecutive column styles)
    const colRuns: Array<{ styleName: string; hidden: boolean; count: number }> = [];
    for (let c = 0; c <= maxCol; c++) {
      const colCfg = sheet.columnData?.[c];
      const wPx = colCfg?.w ?? sheet.defaultColumnWidth ?? 88;
      const hidden = colCfg?.hd === 1;
      const styleName = getColStyleName(wPx);
      const prev = colRuns[colRuns.length - 1];
      if (prev && prev.styleName === styleName && prev.hidden === hidden) {
        prev.count++;
      } else {
        colRuns.push({ styleName, hidden, count: 1 });
      }
    }
    const colsXml = colRuns
      .map((run) => {
        const attrs = [`table:style-name="${run.styleName}"`];
        if (run.hidden) attrs.push('table:visibility="collapse"');
        if (run.count > 1) attrs.push(`table:number-columns-repeated="${run.count}"`);
        return `<table:table-column ${attrs.join(' ')}/>`;
      })
      .join('');

    // Build `<table:table-row>` elements
    const rowsXml: string[] = [];
    for (let r = 0; r <= maxRow; r++) {
      const rowCfg = sheet.rowData?.[r];
      const hPx = rowCfg?.h ?? sheet.defaultRowHeight ?? 24;
      const rowHidden = rowCfg?.hd === 1;
      const rStyleName = getRowStyleName(hPx);
      const rAttrs = [`table:style-name="${rStyleName}"`];
      if (rowHidden) rAttrs.push('table:visibility="collapse"');

      const cellXmlItems: string[] = [];
      for (let c = 0; c <= maxCol; c++) {
        const key = `${r}:${c}`;
        const cell = cells[r]?.[c];
        const st = resolveCellStyle(cell, stylesMap);
        const cStyleName = getCellStyleName(st);

        if (coveredSet.has(key)) {
          cellXmlItems.push(
            cStyleName
              ? `<table:covered-table-cell table:style-name="${cStyleName}"/>`
              : '<table:covered-table-cell/>'
          );
          continue;
        }

        const cAttrs: string[] = [];
        if (cStyleName) cAttrs.push(`table:style-name="${cStyleName}"`);

        const span = mergeMasterMap.get(key);
        if (span) {
          if (span.colSpan > 1) {
            cAttrs.push(`table:number-columns-spanned="${span.colSpan}"`);
          }
          if (span.rowSpan > 1) {
            cAttrs.push(`table:number-rows-spanned="${span.rowSpan}"`);
          }
        }

        if (cell?.f && cell.f.trim() !== '') {
          const cleanBody = cell.f.trim().replace(/^=/, '');
          cAttrs.push(`table:formula="of:=${escapeXml(cleanBody)}"`);
        }

        const rawVal = cell?.v;
        const isBool =
          cell?.t === CellValueType.BOOLEAN || typeof rawVal === 'boolean';
        const isNum =
          !isBool &&
          ((typeof rawVal === 'number' && Number.isFinite(rawVal)) ||
            (cell?.t === CellValueType.NUMBER &&
              rawVal !== undefined &&
              rawVal !== null &&
              String(rawVal).trim() !== '' &&
              Number.isFinite(Number(rawVal))));

        let innerP = '';
        if (isBool) {
          const b = Boolean(
            rawVal === true || rawVal === 1 || String(rawVal).toUpperCase() === 'TRUE'
          );
          cAttrs.push(
            'office:value-type="boolean"',
            `office:boolean-value="${b ? 'true' : 'false'}"`
          );
          innerP = `<text:p>${b ? 'TRUE' : 'FALSE'}</text:p>`;
        } else if (isNum) {
          const n = Number(rawVal);
          cAttrs.push('office:value-type="float"', `office:value="${n}"`);
          innerP = `<text:p>${escapeXml(String(n))}</text:p>`;
        } else if (rawVal !== undefined && rawVal !== null && String(rawVal) !== '') {
          const strVal = String(rawVal);
          cAttrs.push('office:value-type="string"');
          innerP = strVal
            .split(/\r?\n/)
            .map((line) => `<text:p>${escapeOdsParagraphText(line)}</text:p>`)
            .join('');
        }

        const attrPart = cAttrs.length > 0 ? ` ${cAttrs.join(' ')}` : '';
        cellXmlItems.push(
          innerP
            ? `<table:table-cell${attrPart}>${innerP}</table:table-cell>`
            : `<table:table-cell${attrPart}/>`
        );
      }

      rowsXml.push(`<table:table-row ${rAttrs.join(' ')}>${cellXmlItems.join('')}</table:table-row>`);
    }

    tableXmlList.push(
      `<table:table table:name="${escapeXml(sheetName)}">${colsXml}${rowsXml.join('')}</table:table>`
    );
  });

  const manifestXml = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="${ODS_MIME_TYPE}"/>
  <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.2">
  <office:styles>
    <style:default-style style:family="table-cell">
      <style:text-properties fo:font-size="11pt" style:font-name="Calibri"/>
    </style:default-style>
    <style:style style:name="Default" style:family="table-cell"/>
  </office:styles>
</office:document-styles>`;

  const autoStylesXml = [...colStyleXmlList, ...rowStyleXmlList, ...cellStyleXmlList].join('');

  const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.2">
  <office:automatic-styles>${autoStylesXml}</office:automatic-styles>
  <office:body>
    <office:spreadsheet>${tableXmlList.join('')}</office:spreadsheet>
  </office:body>
</office:document-content>`;

  return packOdsZip([
    { name: 'mimetype', content: ODS_MIME_TYPE },
    { name: 'META-INF/manifest.xml', content: manifestXml },
    { name: 'styles.xml', content: stylesXml },
    { name: 'content.xml', content: contentXml },
  ]);
}

// ============================================================================
// `importOdsBytes`: Pure-TS OpenDocument `.ods` Reader
// ============================================================================

interface IParsedOdsStyles {
  colWidthsByStyle: Map<string, number>;
  rowHeightsByStyle: Map<string, number>;
  cellStylesByName: Map<string, string>;
  univerStylesMap: Record<string, IStyleData>;
}

function parseOdsStylesFromXml(stylesXml: string, contentXml: string): IParsedOdsStyles {
  const colWidthsByStyle = new Map<string, number>();
  const rowHeightsByStyle = new Map<string, number>();
  const cellStylesByName = new Map<string, string>();
  const univerStylesMap: Record<string, IStyleData> = {};

  const combined = `${stylesXml}\n${contentXml}`;
  let styleSeq = 1;

  for (const sm of combined.matchAll(
    /<style:style\b([^>]*?)(?:\/>|>([\s\S]*?)<\/style:style>)/g
  )) {
    const attrs = sm[1];
    const body = sm[2] ?? '';
    const styleName = unescapeXml(attrs.match(/\bstyle:name="([^"]+)"/)?.[1] ?? '');
    const family = attrs.match(/\bstyle:family="([^"]+)"/)?.[1] ?? '';
    if (!styleName) continue;

    if (family === 'table-column') {
      const colW = body.match(/\bstyle:column-width="([^"]+)"/)?.[1];
      const px = parseOdsLengthToPx(colW);
      if (px !== undefined) colWidthsByStyle.set(styleName, Math.round(px));
      continue;
    }

    if (family === 'table-row') {
      const rowH =
        body.match(/\bstyle:row-height="([^"]+)"/)?.[1] ??
        body.match(/\bstyle:min-row-height="([^"]+)"/)?.[1];
      const px = parseOdsLengthToPx(rowH);
      if (px !== undefined) rowHeightsByStyle.set(styleName, px);
      continue;
    }

    if (family === 'table-cell') {
      const st: IStyleData = {};
      const cellProps = body.match(/<style:table-cell-properties\b([^>]*)\/?>/)?.[1] ?? '';
      const paraProps = body.match(/<style:paragraph-properties\b([^>]*)\/?>/)?.[1] ?? '';
      const textProps = body.match(/<style:text-properties\b([^>]*)\/?>/)?.[1] ?? '';

      const bgRaw = cellProps.match(/\bfo:background-color="([^"]+)"/)?.[1];
      if (bgRaw && bgRaw !== 'transparent') {
        const bgHex = normalizeHexColor(bgRaw);
        if (bgHex) st.bg = { rgb: bgHex };
      }

      if (/\bfo:wrap-option="wrap"/.test(cellProps)) {
        st.tb = 3;
      }

      const vAlign = cellProps.match(/\bstyle:vertical-align="([^"]+)"/)?.[1];
      if (vAlign === 'top') st.vt = 1;
      else if (vAlign === 'middle') st.vt = 2;
      else if (vAlign === 'bottom') st.vt = 3;

      const allBorder = parseOdsBorderSpec(cellProps.match(/\bfo:border="([^"]+)"/)?.[1]);
      const bdTop =
        parseOdsBorderSpec(cellProps.match(/\bfo:border-top="([^"]+)"/)?.[1]) ?? allBorder;
      const bdBottom =
        parseOdsBorderSpec(cellProps.match(/\bfo:border-bottom="([^"]+)"/)?.[1]) ?? allBorder;
      const bdLeft =
        parseOdsBorderSpec(cellProps.match(/\bfo:border-left="([^"]+)"/)?.[1]) ?? allBorder;
      const bdRight =
        parseOdsBorderSpec(cellProps.match(/\bfo:border-right="([^"]+)"/)?.[1]) ?? allBorder;
      if (bdTop || bdBottom || bdLeft || bdRight) {
        st.bd = {
          ...(bdTop ? { t: bdTop } : {}),
          ...(bdBottom ? { b: bdBottom } : {}),
          ...(bdLeft ? { l: bdLeft } : {}),
          ...(bdRight ? { r: bdRight } : {}),
        };
      }

      const hAlign = paraProps.match(/\bfo:text-align="([^"]+)"/)?.[1];
      if (hAlign === 'center') st.ht = 2;
      else if (hAlign === 'end' || hAlign === 'right') st.ht = 3;
      else if (hAlign === 'start' || hAlign === 'left') st.ht = 1;

      if (/\bfo:font-weight="bold"/.test(textProps)) st.bl = 1;
      if (/\bfo:font-style="italic"/.test(textProps)) st.it = 1;
      const ulVal = textProps.match(/\bstyle:text-underline-style="([^"]+)"/)?.[1];
      if (ulVal && ulVal !== 'none') st.ul = { s: 1 };
      const stVal = textProps.match(/\bstyle:text-line-through-style="([^"]+)"/)?.[1];
      if (stVal && stVal !== 'none') st.st = { s: 1 };

      const fgRaw = textProps.match(/\bfo:color="([^"]+)"/)?.[1];
      const fgHex = normalizeHexColor(fgRaw);
      if (fgHex) st.cl = { rgb: fgHex };

      const fsRaw = textProps.match(/\bfo:font-size="([0-9.]+)pt"/)?.[1];
      if (fsRaw) st.fs = Number(fsRaw);

      const ffRaw =
        textProps.match(/\bstyle:font-name="([^"]+)"/)?.[1] ??
        textProps.match(/\bfo:font-family="([^"]+)"/)?.[1];
      if (ffRaw) st.ff = unescapeXml(ffRaw.replace(/^'|'$/g, ''));

      if (Object.keys(st).length > 0) {
        const sId = `ods_s_${styleSeq++}`;
        univerStylesMap[sId] = st;
        cellStylesByName.set(styleName, sId);
      }
    }
  }

  return { colWidthsByStyle, rowHeightsByStyle, cellStylesByName, univerStylesMap };
}

interface IOdsCellToken {
  isCovered: boolean;
  attrs: string;
  innerXml: string;
}

function tokenizeRowCells(rowInnerXml: string): IOdsCellToken[] {
  const tokens: IOdsCellToken[] = [];
  const tagRegex =
    /<table:(table-cell|covered-table-cell)\b([^>]*?)(?:\/>|>([\s\S]*?)<\/table:\1>)/g;
  for (const m of rowInnerXml.matchAll(tagRegex)) {
    tokens.push({
      isCovered: m[1] === 'covered-table-cell',
      attrs: m[2] ?? '',
      innerXml: m[3] ?? '',
    });
  }
  return tokens;
}

/**
 * Parses an OpenDocument Spreadsheet (`.ods`) binary archive into a full Univer `IWorkbookData` snapshot.
 */
export function importOdsBytes(
  bytes: Uint8Array,
  workbookName = 'Imported ODS Workbook'
): IWorkbookData {
  const files = readOdsZipTextEntries(bytes);
  const contentXml = files.get('content.xml');
  if (!contentXml) {
    throw new Error('Invalid ODS archive: missing content.xml');
  }
  const stylesXml = files.get('styles.xml') ?? '';

  const { colWidthsByStyle, rowHeightsByStyle, cellStylesByName, univerStylesMap } =
    parseOdsStylesFromXml(stylesXml, contentXml);

  const sheetOrder: string[] = [];
  const sheets: Record<string, IWorksheetData> = {};
  let sheetSeq = 1;

  for (const tm of contentXml.matchAll(
    /<table:table\b([^>]*)>([\s\S]*?)<\/table:table>/g
  )) {
    const tableAttrs = tm[1];
    const tableInner = tm[2];
    const sheetId = `sheet-${sheetSeq}`;
    const sheetName = unescapeXml(
      tableAttrs.match(/\btable:name="([^"]*)"/)?.[1] || `Sheet${sheetSeq}`
    );
    sheetSeq++;
    sheetOrder.push(sheetId);

    const cellData: Record<number, Record<number, ICellData>> = {};
    const columnData: Record<number, { w?: number; hd?: 0 | 1 }> = {};
    const rowData: Record<number, { h?: number; hd?: 0 | 1 }> = {};
    const mergeData: IRange[] = [];

    let maxRowSeen = 0;
    let maxColSeen = 0;

    // 1. Parse `<table:table-column>` definitions (including `table:number-columns-repeated`)
    let colCursor = 0;
    for (const cm of tableInner.matchAll(/<table:table-column\b([^>]*)\/?>/g)) {
      const cAttrs = cm[1];
      const rawRepeat = Number(
        cAttrs.match(/\btable:number-columns-repeated="(\d+)"/)?.[1] ?? 1
      );
      const styleName = unescapeXml(cAttrs.match(/\btable:style-name="([^"]+)"/)?.[1] ?? '');
      const isHidden = /\btable:visibility="(?:collapse|filter)"/.test(cAttrs);
      const wPx = styleName ? colWidthsByStyle.get(styleName) : undefined;

      // Clamp trailing massive column repeat counts (e.g. 1024/16384 in LibreOffice) unless hidden
      const effectiveRepeat =
        rawRepeat > 256 && !isHidden ? Math.min(rawRepeat, 32) : Math.min(rawRepeat, 1024);

      if (wPx !== undefined || isHidden) {
        for (let i = 0; i < effectiveRepeat; i++) {
          const cIdx = colCursor + i;
          columnData[cIdx] = {
            ...(wPx !== undefined ? { w: wPx } : {}),
            ...(isHidden ? { hd: 1 } : {}),
          };
          if (rawRepeat <= 256 && cIdx > maxColSeen) {
            maxColSeen = cIdx;
          }
        }
      }
      colCursor += rawRepeat;
    }

    // 2. Parse `<table:table-row>` elements (including `table:number-rows-repeated`)
    let rowCursor = 0;
    for (const rm of tableInner.matchAll(
      /<table:table-row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/table:table-row>)/g
    )) {
      const rAttrs = rm[1];
      const rInner = rm[2] ?? '';
      const rawRowRepeat = Math.max(
        1,
        Number(rAttrs.match(/\btable:number-rows-repeated="(\d+)"/)?.[1] ?? 1)
      );
      const rStyleName = unescapeXml(rAttrs.match(/\btable:style-name="([^"]+)"/)?.[1] ?? '');
      const rowHidden = /\btable:visibility="(?:collapse|filter)"/.test(rAttrs);
      const hPx = rStyleName ? rowHeightsByStyle.get(rStyleName) : undefined;

      const cellTokens = tokenizeRowCells(rInner);

      // Parse single row template first to know whether it carries any non-empty content/merges
      const parsedRowCells: Record<number, ICellData> = {};
      const rowMerges: Array<{ startCol: number; colSpan: number; rowSpan: number }> = [];
      let cIdx = 0;
      let rowHasMeaningfulContent = false;

      cellTokens.forEach((tok, tokIdx) => {
        const isLastToken = tokIdx === cellTokens.length - 1;
        const rawCellRepeat = Math.max(
          1,
          Number(tok.attrs.match(/\btable:number-columns-repeated="(\d+)"/)?.[1] ?? 1)
        );
        const cellStyleName = unescapeXml(
          tok.attrs.match(/\btable:style-name="([^"]+)"/)?.[1] ?? ''
        );
        const mappedStyleId = cellStyleName ? cellStylesByName.get(cellStyleName) : undefined;

        if (tok.isCovered) {
          if (mappedStyleId) {
            const rep = isLastToken && rawCellRepeat > 256 ? 0 : Math.min(rawCellRepeat, 512);
            for (let k = 0; k < rep; k++) {
              parsedRowCells[cIdx + k] = { s: mappedStyleId };
              rowHasMeaningfulContent = true;
            }
          }
          cIdx += rawCellRepeat;
          return;
        }

        const colSpan = Math.max(
          1,
          Number(tok.attrs.match(/\btable:number-columns-spanned="(\d+)"/)?.[1] ?? 1)
        );
        const rowSpan = Math.max(
          1,
          Number(tok.attrs.match(/\btable:number-rows-spanned="(\d+)"/)?.[1] ?? 1)
        );
        if (colSpan > 1 || rowSpan > 1) {
          rowMerges.push({ startCol: cIdx, colSpan, rowSpan });
          rowHasMeaningfulContent = true;
        }

        const rawFormula = tok.attrs.match(/\btable:formula="([^"]+)"/)?.[1];
        const formula = rawFormula ? normalizeOdsFormulaToUniver(rawFormula) : undefined;

        const valType = tok.attrs.match(/\boffice:value-type="([^"]+)"/)?.[1] ?? '';
        const textFromP = parseOdsParagraphsToString(tok.innerXml);

        let cellTemplate: ICellData | null = null;
        if (valType === 'float' || valType === 'currency' || valType === 'percentage') {
          const valAttr = tok.attrs.match(/\boffice:value="([^"]+)"/)?.[1];
          const num = valAttr !== undefined ? Number(valAttr) : Number(textFromP);
          cellTemplate = {
            v: Number.isFinite(num) ? num : 0,
            t: CellValueType.NUMBER,
          };
        } else if (valType === 'boolean') {
          const boolAttr = tok.attrs.match(/\boffice:boolean-value="([^"]+)"/)?.[1];
          const b =
            boolAttr !== undefined
              ? boolAttr === 'true'
              : textFromP.trim().toUpperCase() === 'TRUE';
          cellTemplate = {
            v: b ? 1 : 0,
            t: CellValueType.BOOLEAN,
          };
        } else if (valType === 'date' || valType === 'time') {
          const dateAttr =
            tok.attrs.match(/\boffice:date-value="([^"]+)"/)?.[1] ??
            tok.attrs.match(/\boffice:time-value="([^"]+)"/)?.[1];
          const str = textFromP || (dateAttr ? unescapeXml(dateAttr) : '');
          if (str !== '') {
            cellTemplate = { v: str, t: CellValueType.STRING };
          }
        } else if (valType === 'string' || textFromP !== '') {
          const strAttr = tok.attrs.match(/\boffice:string-value="([^"]*)"/)?.[1];
          const str = textFromP !== '' ? textFromP : strAttr ? unescapeXml(strAttr) : '';
          if (str !== '' || valType === 'string') {
            cellTemplate = { v: str, t: CellValueType.STRING };
          }
        }

        if (formula) {
          cellTemplate = {
            ...(cellTemplate ?? {}),
            f: formula,
          };
        }
        if (mappedStyleId) {
          cellTemplate = {
            ...(cellTemplate ?? {}),
            s: mappedStyleId,
          };
        }

        const hasDataOrFormula = Boolean(
          formula ||
            (cellTemplate?.v !== undefined &&
              cellTemplate?.v !== null &&
              String(cellTemplate.v) !== '')
        );

        if (cellTemplate) {
          // Do not materialize 1000+ trailing blank styled-only cells at the far right of a sheet
          const effectiveCellRepeat =
            isLastToken && !hasDataOrFormula && rawCellRepeat > 128
              ? 0
              : Math.min(rawCellRepeat, 1024);
          if (effectiveCellRepeat > 0) {
            rowHasMeaningfulContent = true;
          }
          for (let k = 0; k < effectiveCellRepeat; k++) {
            const targetCol = cIdx + k;
            parsedRowCells[targetCol] = { ...cellTemplate };
            if (targetCol > maxColSeen) maxColSeen = targetCol;
          }
        }

        cIdx += rawCellRepeat;
      });

      // Ignore LibreOffice trailing 1,048,576 blank repeated rows at sheet bottom
      if (!rowHasMeaningfulContent && !rowHidden && rawRowRepeat > 1000) {
        break;
      }

      const effectiveRowRepeat = rowHasMeaningfulContent
        ? Math.min(rawRowRepeat, 5000)
        : rowHidden
          ? Math.min(rawRowRepeat, 5000)
          : Math.min(rawRowRepeat, 64);

      for (let rOff = 0; rOff < effectiveRowRepeat; rOff++) {
        const actualRow = rowCursor + rOff;
        if (hPx !== undefined || rowHidden) {
          rowData[actualRow] = {
            ...(hPx !== undefined ? { h: hPx } : {}),
            ...(rowHidden ? { hd: 1 } : {}),
          };
        }
        if (rowHasMeaningfulContent) {
          const clonedRow: Record<number, ICellData> = {};
          for (const [ck, cVal] of Object.entries(parsedRowCells)) {
            clonedRow[Number(ck)] = { ...cVal };
          }
          cellData[actualRow] = clonedRow;
          if (actualRow > maxRowSeen) maxRowSeen = actualRow;

          if (rOff === 0) {
            for (const m of rowMerges) {
              const endR = actualRow + m.rowSpan - 1;
              const endC = m.startCol + m.colSpan - 1;
              mergeData.push({
                startRow: actualRow,
                endRow: endR,
                startColumn: m.startCol,
                endColumn: endC,
              });
              if (endR > maxRowSeen) maxRowSeen = endR;
              if (endC > maxColSeen) maxColSeen = endC;
            }
          }
        }
      }

      rowCursor += rawRowRepeat;
    }

    sheets[sheetId] = {
      id: sheetId,
      name: sheetName,
      cellData,
      columnData,
      rowData,
      mergeData,
      rowCount: Math.max(50, maxRowSeen + 21),
      columnCount: Math.max(26, maxColSeen + 6),
    } as IWorksheetData;
  }

  if (sheetOrder.length === 0) {
    sheetOrder.push('sheet-1');
    sheets['sheet-1'] = {
      id: 'sheet-1',
      name: 'Sheet1',
      cellData: {},
      rowCount: 50,
      columnCount: 26,
    } as IWorksheetData;
  }

  return {
    id: `wb-${generateRandomId(6)}`,
    name: workbookName,
    appVersion: '1.6.301',
    locale: LocaleType.ZH_CN,
    styles: univerStylesMap,
    sheetOrder,
    sheets,
  };
}
