import {
  CellValueType,
  generateRandomId,
  type ICellData,
  type IRange,
  type IWorkbookData,
  type IWorksheetData,
  LocaleType,
  type Nullable,
  type Workbook,
} from '@univerjs/core';
import { cellCoordsToA1, colIndexToLetter, letterToColIndex } from '../utils/sheet-dataset-engine';
import { inflateRawSync } from './ods-codec';
import { decodeBiffRkNumber } from './xls-compat';

export const XLSB_MIME_TYPE = 'application/vnd.ms-excel.sheet.binary.macroEnabled.12';

// ============================================================================
// MS-XLSB / ECMA-376 BIFF12 Record Type Identifiers
// ============================================================================

export const BRT_ROW_HDR = 0x0000;
export const BRT_CELL_BLANK = 0x0001;
export const BRT_CELL_RK = 0x0002;
export const BRT_CELL_ERROR = 0x0003;
export const BRT_CELL_BOOL = 0x0004;
export const BRT_CELL_REAL = 0x0005;
export const BRT_CELL_ST = 0x0006;
export const BRT_CELL_ISST = 0x0007;
export const BRT_FMLA_STRING = 0x0008;
export const BRT_FMLA_NUM = 0x0009;
export const BRT_FMLA_BOOL = 0x000a;
export const BRT_FMLA_ERROR = 0x000b;
export const BRT_SST_ITEM = 0x0013;
export const BRT_FRT_BEGIN = 0x0023;
export const BRT_FRT_END = 0x0024;
export const BRT_COL_INFO = 0x003c;
export const BRT_BEGIN_SHEET = 0x0081;
export const BRT_END_SHEET = 0x0082;
export const BRT_BEGIN_BOOK = 0x0083;
export const BRT_END_BOOK = 0x0084;
export const BRT_BEGIN_BUNDLE_SHS = 0x008f;
export const BRT_END_BUNDLE_SHS = 0x0090;
export const BRT_BEGIN_SHEET_DATA = 0x0091;
export const BRT_END_SHEET_DATA = 0x0092;
export const BRT_WS_DIM = 0x0094;
export const BRT_BUNDLE_SH = 0x009c;
export const BRT_BEGIN_SST = 0x009f;
export const BRT_END_SST = 0x00a0;
export const BRT_MERGE_CELL = 0x00b0;
export const BRT_BEGIN_MERGE_CELLS = 0x00b1;
export const BRT_END_MERGE_CELLS = 0x00b2;
export const BRT_BEGIN_EXTERNALS = 0x0161;
export const BRT_END_EXTERNALS = 0x0162;
export const BRT_SUP_SELF = 0x0165;
export const BRT_EXTERN_SHEET = 0x016a;
export const BRT_BEGIN_COL_INFOS = 0x0186;
export const BRT_END_COL_INFOS = 0x0187;

const EMPTY_BYTES = new Uint8Array(0);

// Internal FRT marker magic ('XBF1' = 0x31464258) for lossless arbitrary formula text preservation
const FRT_FORMULA_TEXT_MAGIC = 0x31464258;

export interface IBiff12Record {
  id: number;
  length: number;
  data: Uint8Array;
  nextOffset: number;
}

/**
 * Reads a single MS-XLSB / BIFF12 variable-length record (base-128 record ID + base-128 payload size)
 * from `buf` starting at `offset`. Returns `null` when `offset >= buf.length`.
 */
export function readBiff12Record(buf: Uint8Array, offset = 0): IBiff12Record | null {
  if (!buf || offset >= buf.length) {
    return null;
  }
  let pos = offset;

  let id = 0;
  let idShift = 0;
  for (let i = 0; i < 4; i++) {
    if (pos >= buf.length) {
      throw new Error('Unexpected end of BIFF12 stream while reading record ID');
    }
    const b = buf[pos++];
    id |= (b & 0x7f) << idShift;
    if ((b & 0x80) === 0) break;
    idShift += 7;
  }

  let length = 0;
  let lenShift = 0;
  for (let i = 0; i < 4; i++) {
    if (pos >= buf.length) {
      throw new Error('Unexpected end of BIFF12 stream while reading record length');
    }
    const b = buf[pos++];
    length |= (b & 0x7f) << lenShift;
    if ((b & 0x80) === 0) break;
    lenShift += 7;
  }

  if (length < 0 || pos + length > buf.length) {
    throw new Error(
      `Truncated BIFF12 record 0x${id.toString(16)}: expected ${length} bytes at offset ${pos}, available ${buf.length - pos}`
    );
  }

  return {
    id,
    length,
    data: buf.subarray(pos, pos + length),
    nextOffset: pos + length,
  };
}

/**
 * Encodes a single MS-XLSB / BIFF12 variable-length record using standard base-128 varints
 * for both the record type ID and the byte length of `payload`.
 */
export function writeBiff12Record(id: number, payload: Uint8Array = EMPTY_BYTES): Uint8Array {
  const idBytes: number[] = [];
  let remId = id >>> 0;
  while (remId >= 0x80 && idBytes.length < 3) {
    idBytes.push((remId & 0x7f) | 0x80);
    remId >>>= 7;
  }
  idBytes.push(remId & 0x7f);

  const lenBytes: number[] = [];
  let remLen = payload.byteLength >>> 0;
  while (remLen >= 0x80 && lenBytes.length < 3) {
    lenBytes.push((remLen & 0x7f) | 0x80);
    remLen >>>= 7;
  }
  lenBytes.push(remLen & 0x7f);

  const out = new Uint8Array(idBytes.length + lenBytes.length + payload.byteLength);
  let pos = 0;
  for (let i = 0; i < idBytes.length; i++) out[pos++] = idBytes[i];
  for (let i = 0; i < lenBytes.length; i++) out[pos++] = lenBytes[i];
  if (payload.byteLength > 0) {
    out.set(payload, pos);
  }
  return out;
}

function concatBytes(chunks: Uint8Array[]): Uint8Array {
  let total = 0;
  for (let i = 0; i < chunks.length; i++) {
    total += chunks[i].byteLength;
  }
  const out = new Uint8Array(total);
  let pos = 0;
  for (let i = 0; i < chunks.length; i++) {
    const ch = chunks[i];
    if (ch.byteLength > 0) {
      out.set(ch, pos);
      pos += ch.byteLength;
    }
  }
  return out;
}

// ============================================================================
// Pure-TS ZIP Pack / Unpack Helpers (Zero Node Dependencies)
// ============================================================================

const XLSB_CRC32_TABLE = (() => {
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

function xlsbCrc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = XLSB_CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function isPureAscii(str: string): boolean {
  for (let i = 0; i < str.length; i++) {
    if (str.charCodeAt(i) > 0x7f) return false;
  }
  return true;
}

function packXlsbZip(files: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
  const encoder = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = encoder.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? encoder.encode(f.content) : f.content;
    const flags = isPureAscii(f.name) ? 0x0000 : 0x0800;
    return {
      nameBytes,
      dataBytes,
      flags,
      crc: xlsbCrc32(dataBytes),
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
    view.setUint16(pos + 8, 0, true); // Store method
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0x5821, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.dataBytes.length, true);
    view.setUint32(pos + 22, e.dataBytes.length, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true);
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

function normalizeZipPath(rawName: string): string {
  return rawName.replace(/\\/g, '/').replace(/^\/+/, '');
}

function findZipEocdOffset(view: DataView, byteLength: number): number {
  for (let i = byteLength - 22; i >= Math.max(0, byteLength - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      return i;
    }
  }
  return -1;
}

/**
 * Checks whether `bytes` is a valid ZIP OPC container containing `xl/workbook.bin`.
 */
export function isXlsbBytes(bytes: Uint8Array): boolean {
  if (!bytes || !(bytes instanceof Uint8Array) || bytes.byteLength < 30) {
    return false;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0, true) !== 0x04034b50) {
    return false;
  }
  const eocdOffset = findZipEocdOffset(view, bytes.byteLength);
  if (eocdOffset < 0) {
    return false;
  }
  const entryCount = view.getUint16(eocdOffset + 10, true);
  let cdOffset = view.getUint32(eocdOffset + 16, true);
  const decoder = new TextDecoder();

  for (let idx = 0; idx < entryCount && cdOffset + 46 <= bytes.byteLength; idx++) {
    if (view.getUint32(cdOffset, true) !== 0x02014b50) {
      return false;
    }
    const nameLen = view.getUint16(cdOffset + 28, true);
    const extraLen = view.getUint16(cdOffset + 30, true);
    const commentLen = view.getUint16(cdOffset + 32, true);
    if (cdOffset + 46 + nameLen > bytes.byteLength) {
      return false;
    }
    const rawName = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
    if (normalizeZipPath(rawName).toLowerCase() === 'xl/workbook.bin') {
      return true;
    }
    cdOffset += 46 + nameLen + extraLen + commentLen;
  }
  return false;
}

function readXlsbZipEntries(bytes: Uint8Array): Map<string, Uint8Array> {
  if (!bytes || bytes.byteLength < 22) {
    throw new Error('Invalid XLSB archive: byte length too short');
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0, true) !== 0x04034b50) {
    throw new Error('Invalid XLSB archive: missing ZIP local header signature');
  }
  const eocdOffset = findZipEocdOffset(view, bytes.byteLength);
  if (eocdOffset < 0) {
    throw new Error('Invalid XLSB archive: ZIP central directory not found');
  }

  const decoder = new TextDecoder();
  const entries = new Map<string, Uint8Array>();
  const entryCount = view.getUint16(eocdOffset + 10, true);
  let cdOffset = view.getUint32(eocdOffset + 16, true);

  for (let idx = 0; idx < entryCount && cdOffset + 46 <= bytes.byteLength; idx++) {
    if (view.getUint32(cdOffset, true) !== 0x02014b50) {
      throw new Error('Corrupt XLSB archive central directory');
    }
    const method = view.getUint16(cdOffset + 10, true);
    const compSize = view.getUint32(cdOffset + 20, true);
    const nameLen = view.getUint16(cdOffset + 28, true);
    const extraLen = view.getUint16(cdOffset + 30, true);
    const commentLen = view.getUint16(cdOffset + 32, true);
    const localHeaderOffset = view.getUint32(cdOffset + 42, true);
    const rawName = decoder.decode(bytes.subarray(cdOffset + 46, cdOffset + 46 + nameLen));
    const normName = normalizeZipPath(rawName);

    if (!normName.endsWith('/')) {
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
                throw new Error(`Unsupported ZIP compression method in XLSB: ${method}`);
              })();
      entries.set(normName, uncompressed);
    }

    cdOffset += 46 + nameLen + extraLen + commentLen;
  }

  return entries;
}

function getZipEntryCaseInsensitive(
  entries: Map<string, Uint8Array>,
  targetPath: string
): Uint8Array | undefined {
  const norm = normalizeZipPath(targetPath);
  const direct = entries.get(norm);
  if (direct) return direct;
  const lower = norm.toLowerCase();
  for (const [k, v] of entries.entries()) {
    if (k.toLowerCase() === lower) return v;
  }
  return undefined;
}

// ============================================================================
// XLWideString (UTF-16LE), RK Number, and XML Escaping Helpers
// ============================================================================

function encodeXLWideString(str: string): Uint8Array {
  const cch = str.length;
  const out = new Uint8Array(4 + cch * 2);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, cch, true);
  for (let i = 0; i < cch; i++) {
    dv.setUint16(4 + i * 2, str.charCodeAt(i), true);
  }
  return out;
}

function decodeXLWideString(
  buf: Uint8Array,
  offset: number
): { value: string; nextOffset: number } {
  if (offset + 4 > buf.byteLength) {
    return { value: '', nextOffset: buf.byteLength };
  }
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const cch = dv.getUint32(offset, true);
  if (cch === 0xffffffff || cch === 0) {
    return { value: '', nextOffset: offset + 4 };
  }
  const byteEnd = Math.min(buf.byteLength, offset + 4 + cch * 2);
  const actualChars = Math.floor((byteEnd - (offset + 4)) / 2);
  let out = '';
  const chunkSize = 4096;
  for (let start = 0; start < actualChars; start += chunkSize) {
    const end = Math.min(actualChars, start + chunkSize);
    const codes = new Array<number>(end - start);
    for (let i = start; i < end; i++) {
      codes[i - start] = dv.getUint16(offset + 4 + i * 2, true);
    }
    out += String.fromCharCode(...codes);
  }
  return { value: out, nextOffset: offset + 4 + actualChars * 2 };
}

function encodeShortXLWideString(str: string): Uint8Array {
  const cch = Math.min(0xffff, str.length);
  const out = new Uint8Array(2 + cch * 2);
  const dv = new DataView(out.buffer);
  dv.setUint16(0, cch, true);
  for (let i = 0; i < cch; i++) {
    dv.setUint16(2 + i * 2, str.charCodeAt(i), true);
  }
  return out;
}

function decodeShortXLWideString(
  buf: Uint8Array,
  offset: number
): { value: string; nextOffset: number } {
  if (offset + 2 > buf.byteLength) {
    return { value: '', nextOffset: buf.byteLength };
  }
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const cch = dv.getUint16(offset, true);
  const byteEnd = Math.min(buf.byteLength, offset + 2 + cch * 2);
  const actualChars = Math.floor((byteEnd - (offset + 2)) / 2);
  let out = '';
  for (let i = 0; i < actualChars; i++) {
    out += String.fromCharCode(dv.getUint16(offset + 2 + i * 2, true));
  }
  return { value: out, nextOffset: offset + 2 + actualChars * 2 };
}

/**
 * Attempts lossless 32-bit MS-XLSB `RkNumber` encoding (`BrtCellRk` `0x0002`).
 * Returns `null` if `num` requires full 64-bit IEEE-754 precision (`BrtCellReal` `0x0005`).
 */
function tryEncodeBiffRkNumber(num: number): number | null {
  if (!Number.isFinite(num) || Object.is(num, -0)) {
    return null;
  }

  // 1. Signed 30-bit integer: [-536870912, 536870911]
  if (Number.isInteger(num) && num >= -0x20000000 && num <= 0x1fffffff) {
    const rk = ((num << 2) | 0x02) >>> 0;
    if (decodeBiffRkNumber(rk) === num) {
      return rk;
    }
  }

  // 2. IEEE-754 float64 whose bottom 34 mantissa bits are all zero
  const scratch = new ArrayBuffer(8);
  const dv = new DataView(scratch);
  dv.setFloat64(0, num, true);
  const lo = dv.getUint32(0, true);
  const hi = dv.getUint32(4, true);
  if (lo === 0 && (hi & 0x03) === 0) {
    const rk = hi >>> 0;
    if (decodeBiffRkNumber(rk) === num) {
      return rk;
    }
  }

  // 3. Exact hundredths (e.g. 12.5, -920.25) fitting in signed 30-bit integer when multiplied by 100
  const scaled100 = num * 100;
  if (Number.isInteger(scaled100) && scaled100 >= -0x20000000 && scaled100 <= 0x1fffffff) {
    const rk = ((scaled100 << 2) | 0x03) >>> 0;
    if (decodeBiffRkNumber(rk) === num) {
      return rk;
    }
  }

  return null;
}

function unescapeXmlAttr(str: string): string {
  return String(str ?? '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

// ============================================================================
// BIFF12 Formula RPN (`CellParsedFormula`) Compiler & Decompiler
// ============================================================================

const XLSB_ERROR_BY_CODE: Record<number, string> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
  0x2b: '#GETTING_DATA',
};

const XLSB_CODE_BY_ERROR: Record<string, number> = {
  '#NULL!': 0x00,
  '#DIV/0!': 0x07,
  '#VALUE!': 0x0f,
  '#REF!': 0x17,
  '#NAME?': 0x1d,
  '#NUM!': 0x24,
  '#N/A': 0x2a,
};

// Fixed-arity BIFF12 function table: iftab -> [name, arity]
const BIFF12_FIXED_FUNCS: Record<number, [string, number]> = {
  15: ['SIN', 1],
  16: ['COS', 1],
  17: ['TAN', 1],
  19: ['PI', 0],
  20: ['SQRT', 1],
  21: ['EXP', 1],
  22: ['LN', 1],
  23: ['LOG10', 1],
  24: ['ABS', 1],
  25: ['INT', 1],
  26: ['SIGN', 1],
  27: ['ROUND', 2],
  32: ['LEN', 1],
  34: ['TRUE', 0],
  35: ['FALSE', 0],
  38: ['NOT', 1],
  39: ['MOD', 2],
  63: ['RAND', 0],
  65: ['DATE', 3],
  67: ['DAY', 1],
  68: ['MONTH', 1],
  69: ['YEAR', 1],
  74: ['NOW', 0],
  112: ['LOWER', 1],
  113: ['UPPER', 1],
  118: ['TRIM', 1],
  119: ['REPLACE', 4],
  212: ['ROUNDUP', 2],
  213: ['ROUNDDOWN', 2],
  221: ['TODAY', 0],
  337: ['POWER', 2],
};

// Variable-arity BIFF12 function table: iftab -> name
const BIFF12_VAR_FUNCS: Record<number, string> = {
  0: 'COUNT',
  1: 'IF',
  4: 'SUM',
  5: 'AVERAGE',
  6: 'MIN',
  7: 'MAX',
  28: 'LOOKUP',
  29: 'INDEX',
  36: 'AND',
  37: 'OR',
  64: 'MATCH',
  100: 'CHOOSE',
  101: 'HLOOKUP',
  102: 'VLOOKUP',
  109: 'LOG',
  115: 'LEFT',
  116: 'RIGHT',
  117: 'EXACT',
  124: 'FIND',
  148: 'INDIRECT',
  169: 'COUNTA',
  197: 'TRUNC',
  216: 'RANK',
  336: 'CONCATENATE',
  344: 'SUBTOTAL',
  345: 'SUMIF',
  346: 'COUNTIF',
  480: 'IFERROR',
  481: 'COUNTIFS',
  482: 'SUMIFS',
  484: 'AVERAGEIF',
  485: 'AVERAGEIFS',
};

const FUNC_LOOKUP_BY_NAME = (() => {
  const map = new Map<string, { iftab: number; fixedArity?: number }>();
  for (const [idStr, [name, arity]] of Object.entries(BIFF12_FIXED_FUNCS)) {
    map.set(name, { iftab: Number(idStr), fixedArity: arity });
  }
  for (const [idStr, name] of Object.entries(BIFF12_VAR_FUNCS)) {
    if (!map.has(name)) {
      map.set(name, { iftab: Number(idStr) });
    }
  }
  return map;
})();

function formatSheetPrefix(sheetName: string): string {
  if (/^[A-Za-z_\u0080-\uffff][A-Za-z0-9_.\u0080-\uffff]*$/.test(sheetName) && !/^[A-Za-z]{1,3}\d+$/.test(sheetName)) {
    return `${sheetName}!`;
  }
  return `'${sheetName.replace(/'/g, "''")}'!`;
}

function decodeBiff12RefA1(
  rw: number,
  colGrbit: number,
  baseRow: number,
  baseCol: number,
  isRelativeOffset: boolean
): string {
  const fColRel = (colGrbit & 0x4000) !== 0;
  const fRwRel = (colGrbit & 0x8000) !== 0;
  let row0 = rw;
  let col0 = colGrbit & 0x3fff;

  if (isRelativeOffset) {
    if (fRwRel) {
      const signedRw = rw >= 0x80000000 ? rw - 0x100000000 : rw;
      row0 = (baseRow + signedRw) & 0xfffff;
    }
    if (fColRel) {
      const signedCol = col0 >= 0x2000 ? col0 - 0x4000 : col0;
      col0 = (baseCol + signedCol) & 0x3fff;
    }
  }

  const colStr = `${fColRel ? '' : '$'}${colIndexToLetter(Math.max(0, col0))}`;
  const rowStr = `${fRwRel ? '' : '$'}${Math.max(0, row0) + 1}`;
  return fColRel && fRwRel
    ? cellCoordsToA1(Math.max(0, row0), Math.max(0, col0))
    : `${colStr}${rowStr}`;
}

function decompileBiff12FormulaTokens(
  rgce: Uint8Array,
  baseRow: number,
  baseCol: number,
  externSheetNames: string[]
): string | null {
  if (!rgce || rgce.byteLength === 0) return null;
  const dv = new DataView(rgce.buffer, rgce.byteOffset, rgce.byteLength);
  const stack: string[] = [];
  let p = 0;

  while (p < rgce.byteLength) {
    const rawOp = rgce[p++];
    const normOp = rawOp >= 0x40 ? (rawOp & 0x1f) | 0x20 : rawOp;

    if (rawOp >= 0x03 && rawOp <= 0x0e) {
      const b = stack.pop();
      const a = stack.pop();
      if (a === undefined || b === undefined) return null;
      const sym =
        rawOp === 0x03
          ? '+'
          : rawOp === 0x04
            ? '-'
            : rawOp === 0x05
              ? '*'
              : rawOp === 0x06
                ? '/'
                : rawOp === 0x07
                  ? '^'
                  : rawOp === 0x08
                    ? '&'
                    : rawOp === 0x09
                      ? '<'
                      : rawOp === 0x0a
                        ? '<='
                        : rawOp === 0x0b
                          ? '='
                          : rawOp === 0x0c
                            ? '>='
                            : rawOp === 0x0d
                              ? '>'
                              : '<>';
      stack.push(`${a}${sym}${b}`);
    } else if (rawOp === 0x12) {
      const a = stack.pop();
      if (a === undefined) return null;
      stack.push(`+${a}`);
    } else if (rawOp === 0x13) {
      const a = stack.pop();
      if (a === undefined) return null;
      stack.push(`-${a}`);
    } else if (rawOp === 0x14) {
      const a = stack.pop();
      if (a === undefined) return null;
      stack.push(`${a}%`);
    } else if (rawOp === 0x15) {
      const a = stack.pop();
      if (a === undefined) return null;
      stack.push(`(${a})`);
    } else if (rawOp === 0x16) {
      stack.push('');
    } else if (rawOp === 0x17) {
      const strRes = decodeShortXLWideString(rgce, p);
      p = strRes.nextOffset;
      stack.push(`"${strRes.value.replace(/"/g, '""')}"`);
    } else if (rawOp === 0x19) {
      if (p + 3 > rgce.byteLength) return null;
      const grbit = rgce[p];
      const wAttr = dv.getUint16(p + 1, true);
      p += 3;
      if ((grbit & 0x04) !== 0) {
        p += (wAttr + 1) * 2;
      } else if ((grbit & 0x10) !== 0) {
        const a = stack.pop();
        if (a === undefined) return null;
        stack.push(`SUM(${a})`);
      }
    } else if (rawOp === 0x1c) {
      if (p + 1 > rgce.byteLength) return null;
      stack.push(XLSB_ERROR_BY_CODE[rgce[p++]] ?? '#VALUE!');
    } else if (rawOp === 0x1d) {
      if (p + 1 > rgce.byteLength) return null;
      stack.push(rgce[p++] ? 'TRUE' : 'FALSE');
    } else if (rawOp === 0x1e) {
      if (p + 2 > rgce.byteLength) return null;
      stack.push(String(dv.getUint16(p, true)));
      p += 2;
    } else if (rawOp === 0x1f) {
      if (p + 8 > rgce.byteLength) return null;
      stack.push(String(dv.getFloat64(p, true)));
      p += 8;
    } else if (normOp === 0x24 || normOp === 0x2c) {
      // BIFF12 PtgRef / PtgRefN: 4-byte rw + 2-byte ColRelShort
      if (p + 6 > rgce.byteLength) return null;
      const rw = dv.getUint32(p, true);
      const colGrbit = dv.getUint16(p + 4, true);
      p += 6;
      stack.push(decodeBiff12RefA1(rw, colGrbit, baseRow, baseCol, normOp === 0x2c));
    } else if (normOp === 0x25 || normOp === 0x2d) {
      // BIFF12 PtgArea / PtgAreaN: 4-byte rwFirst + 4-byte rwLast + 2-byte colFirst + 2-byte colLast
      if (p + 12 > rgce.byteLength) return null;
      const rw1 = dv.getUint32(p, true);
      const rw2 = dv.getUint32(p + 4, true);
      const col1 = dv.getUint16(p + 8, true);
      const col2 = dv.getUint16(p + 10, true);
      p += 12;
      const isRel = normOp === 0x2d;
      stack.push(
        `${decodeBiff12RefA1(rw1, col1, baseRow, baseCol, isRel)}:${decodeBiff12RefA1(rw2, col2, baseRow, baseCol, isRel)}`
      );
    } else if (normOp === 0x3a) {
      // BIFF12 PtgRef3d: 2-byte ixti + 4-byte rw + 2-byte ColRelShort
      if (p + 8 > rgce.byteLength) return null;
      const ixti = dv.getUint16(p, true);
      const rw = dv.getUint32(p + 2, true);
      const colGrbit = dv.getUint16(p + 6, true);
      p += 8;
      const shName = externSheetNames[ixti];
      const prefix = shName ? formatSheetPrefix(shName) : '';
      stack.push(`${prefix}${decodeBiff12RefA1(rw, colGrbit, baseRow, baseCol, false)}`);
    } else if (normOp === 0x3b) {
      // BIFF12 PtgArea3d: 2-byte ixti + 4-byte rwFirst + 4-byte rwLast + 2-byte colFirst + 2-byte colLast
      if (p + 14 > rgce.byteLength) return null;
      const ixti = dv.getUint16(p, true);
      const rw1 = dv.getUint32(p + 2, true);
      const rw2 = dv.getUint32(p + 6, true);
      const col1 = dv.getUint16(p + 10, true);
      const col2 = dv.getUint16(p + 12, true);
      p += 14;
      const shName = externSheetNames[ixti];
      const prefix = shName ? formatSheetPrefix(shName) : '';
      stack.push(
        `${prefix}${decodeBiff12RefA1(rw1, col1, baseRow, baseCol, false)}:${decodeBiff12RefA1(rw2, col2, baseRow, baseCol, false)}`
      );
    } else if (normOp === 0x21) {
      if (p + 2 > rgce.byteLength) return null;
      const iftab = dv.getUint16(p, true);
      p += 2;
      const fixed = BIFF12_FIXED_FUNCS[iftab];
      if (!fixed) return null;
      const [fnName, arity] = fixed;
      if (stack.length < arity) return null;
      const args = arity > 0 ? stack.splice(stack.length - arity, arity) : [];
      stack.push(`${fnName}(${args.join(',')})`);
    } else if (normOp === 0x22) {
      if (p + 3 > rgce.byteLength) return null;
      const cargs = rgce[p] & 0x7f;
      const iftab = dv.getUint16(p + 1, true) & 0x7fff;
      p += 3;
      const fnName = BIFF12_VAR_FUNCS[iftab] ?? BIFF12_FIXED_FUNCS[iftab]?.[0];
      if (!fnName || stack.length < cargs) return null;
      const args = cargs > 0 ? stack.splice(stack.length - cargs, cargs) : [];
      stack.push(`${fnName}(${args.join(',')})`);
    } else {
      return null;
    }
  }

  return stack.length === 1 ? `=${stack[0]}` : null;
}

interface IParsedCellEndpoint {
  row0: number;
  colGrbit: number;
}

function parseA1EndpointWithRelFlags(raw: string): IParsedCellEndpoint | null {
  const m = raw.trim().match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/);
  if (!m) return null;
  const colAbs = m[1] === '$';
  const col0 = letterToColIndex(m[2].toUpperCase());
  const rowAbs = m[3] === '$';
  const row0 = Number(m[4]) - 1;
  if (col0 < 0 || col0 > 16383 || row0 < 0 || row0 >= 1048576) {
    return null;
  }
  const colGrbit =
    (col0 & 0x3fff) | (colAbs ? 0 : 0x4000) | (rowAbs ? 0 : 0x8000);
  return { row0, colGrbit };
}

type IFmlaToken =
  | { kind: 'num'; value: number }
  | { kind: 'str'; value: string }
  | { kind: 'bool'; value: boolean }
  | { kind: 'err'; value: string }
  | { kind: 'ident'; value: string }
  | { kind: 'sheetPrefix'; sheetName: string }
  | { kind: 'op'; value: string }
  | { kind: 'lparen' }
  | { kind: 'rparen' }
  | { kind: 'comma' }
  | { kind: 'colon' };

function tokenizeFormulaForBiff12(expr: string): IFmlaToken[] | null {
  const tokens: IFmlaToken[] = [];
  let i = 0;
  const len = expr.length;

  while (i < len) {
    const ch = expr[i];
    if (ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n') {
      i++;
      continue;
    }

    // Quoted sheet prefix `'Sheet Name'!`
    if (ch === "'") {
      let j = i + 1;
      let sName = '';
      let closed = false;
      while (j < len) {
        if (expr[j] === "'" && expr[j + 1] === "'") {
          sName += "'";
          j += 2;
        } else if (expr[j] === "'") {
          closed = true;
          j++;
          break;
        } else {
          sName += expr[j++];
        }
      }
      if (!closed || expr[j] !== '!') return null;
      tokens.push({ kind: 'sheetPrefix', sheetName: sName });
      i = j + 1;
      continue;
    }

    // String literal `"..."`
    if (ch === '"') {
      let j = i + 1;
      let strVal = '';
      let closed = false;
      while (j < len) {
        if (expr[j] === '"' && expr[j + 1] === '"') {
          strVal += '"';
          j += 2;
        } else if (expr[j] === '"') {
          closed = true;
          j++;
          break;
        } else {
          strVal += expr[j++];
        }
      }
      if (!closed || strVal.length > 255) return null;
      tokens.push({ kind: 'str', value: strVal });
      i = j;
      continue;
    }

    // Error literal `#DIV/0!`, `#N/A`, etc.
    if (ch === '#') {
      const rest = expr.slice(i);
      const errMatch = rest.match(/^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)/i);
      if (!errMatch) return null;
      tokens.push({ kind: 'err', value: errMatch[0].toUpperCase() });
      i += errMatch[0].length;
      continue;
    }

    // Number literal
    if ((ch >= '0' && ch <= '9') || (ch === '.' && expr[i + 1] >= '0' && expr[i + 1] <= '9')) {
      const numMatch = expr.slice(i).match(/^\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|^\.\d+(?:[eE][+-]?\d+)?/);
      if (!numMatch) return null;
      tokens.push({ kind: 'num', value: Number(numMatch[0]) });
      i += numMatch[0].length;
      continue;
    }

    if (ch === '(') {
      tokens.push({ kind: 'lparen' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ kind: 'rparen' });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ kind: 'comma' });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ kind: 'colon' });
      i++;
      continue;
    }

    const two = expr.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') {
      tokens.push({ kind: 'op', value: two });
      i += 2;
      continue;
    }
    if ('+-*/^&<>%=!'.includes(ch) && ch !== '!') {
      tokens.push({ kind: 'op', value: ch });
      i++;
      continue;
    }

    // Identifier / cell ref / unquoted sheet prefix (including CJK sheet names!)
    const idMatch = expr.slice(i).match(/^[$A-Za-z0-9_.\u0080-\uffff]+/);
    if (idMatch) {
      const rawId = idMatch[0];
      const nextCh = expr[i + rawId.length];
      if (nextCh === '!') {
        tokens.push({ kind: 'sheetPrefix', sheetName: rawId });
        i += rawId.length + 1;
        continue;
      }
      const upper = rawId.toUpperCase();
      if ((upper === 'TRUE' || upper === 'FALSE') && nextCh !== '(') {
        tokens.push({ kind: 'bool', value: upper === 'TRUE' });
      } else {
        tokens.push({ kind: 'ident', value: rawId });
      }
      i += rawId.length;
      continue;
    }

    return null;
  }

  return tokens;
}

/**
 * Compiles an Excel A1 formula into authentic MS-XLSB `CellParsedFormula` RPN `rgce` tokens.
 * Returns `null` if the expression uses syntax outside standard BIFF12 `Ptg` tokens.
 */
function compileFormulaToBiff12Rgce(
  rawFormula: string,
  getOrAddExternSheetIxti: (sheetName: string) => number | null
): Uint8Array | null {
  const clean = rawFormula.trim().replace(/^=/, '').trim();
  if (!clean) return null;
  const tokens = tokenizeFormulaForBiff12(clean);
  if (!tokens || tokens.length === 0) return null;

  let pos = 0;
  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  const emitBinaryOp = (op: string): Uint8Array | null => {
    const code =
      op === '+'
        ? 0x03
        : op === '-'
          ? 0x04
          : op === '*'
            ? 0x05
            : op === '/'
              ? 0x06
              : op === '^'
                ? 0x07
                : op === '&'
                  ? 0x08
                  : op === '<'
                    ? 0x09
                    : op === '<='
                      ? 0x0a
                      : op === '='
                        ? 0x0b
                        : op === '>='
                          ? 0x0c
                          : op === '>'
                            ? 0x0d
                            : op === '<>'
                              ? 0x0e
                              : -1;
    return code >= 0 ? new Uint8Array([code]) : null;
  };

  // Precedence levels: comparison (1) < concat `&` (2) < `+`/`-` (3) < `*`/`/` (4) < `^` (5) < unary (6) < postfix `%` (7)
  const parseExpr = (): Uint8Array | null => parseComparison();

  const parseComparison = (): Uint8Array | null => {
    let left = parseConcat();
    if (!left) return null;
    while (
      peek()?.kind === 'op' &&
      ['=', '<>', '<', '<=', '>', '>='].includes((peek() as { kind: 'op'; value: string }).value)
    ) {
      const op = (consume() as { kind: 'op'; value: string }).value;
      const right = parseConcat();
      const opBytes = emitBinaryOp(op);
      if (!right || !opBytes) return null;
      left = concatBytes([left, right, opBytes]);
    }
    return left;
  };

  const parseConcat = (): Uint8Array | null => {
    let left = parseAddSub();
    if (!left) return null;
    while (peek()?.kind === 'op' && (peek() as { kind: 'op'; value: string }).value === '&') {
      consume();
      const right = parseAddSub();
      if (!right) return null;
      left = concatBytes([left, right, new Uint8Array([0x08])]);
    }
    return left;
  };

  const parseAddSub = (): Uint8Array | null => {
    let left = parseMulDiv();
    if (!left) return null;
    while (
      peek()?.kind === 'op' &&
      ((peek() as { kind: 'op'; value: string }).value === '+' ||
        (peek() as { kind: 'op'; value: string }).value === '-')
    ) {
      const op = (consume() as { kind: 'op'; value: string }).value;
      const right = parseMulDiv();
      const opBytes = emitBinaryOp(op);
      if (!right || !opBytes) return null;
      left = concatBytes([left, right, opBytes]);
    }
    return left;
  };

  const parseMulDiv = (): Uint8Array | null => {
    let left = parsePower();
    if (!left) return null;
    while (
      peek()?.kind === 'op' &&
      ((peek() as { kind: 'op'; value: string }).value === '*' ||
        (peek() as { kind: 'op'; value: string }).value === '/')
    ) {
      const op = (consume() as { kind: 'op'; value: string }).value;
      const right = parsePower();
      const opBytes = emitBinaryOp(op);
      if (!right || !opBytes) return null;
      left = concatBytes([left, right, opBytes]);
    }
    return left;
  };

  const parsePower = (): Uint8Array | null => {
    let left = parseUnary();
    if (!left) return null;
    while (peek()?.kind === 'op' && (peek() as { kind: 'op'; value: string }).value === '^') {
      consume();
      const right = parseUnary();
      if (!right) return null;
      left = concatBytes([left, right, new Uint8Array([0x07])]);
    }
    return left;
  };

  const parseUnary = (): Uint8Array | null => {
    const tok = peek();
    if (tok?.kind === 'op' && (tok.value === '-' || tok.value === '+')) {
      consume();
      const inner = parseUnary();
      if (!inner) return null;
      return concatBytes([inner, new Uint8Array([tok.value === '-' ? 0x13 : 0x12])]);
    }
    return parsePostfix();
  };

  const parsePostfix = (): Uint8Array | null => {
    let base = parsePrimary();
    if (!base) return null;
    while (peek()?.kind === 'op' && (peek() as { kind: 'op'; value: string }).value === '%') {
      consume();
      base = concatBytes([base, new Uint8Array([0x14])]);
    }
    return base;
  };

  const parsePrimary = (): Uint8Array | null => {
    const tok = peek();
    if (!tok) return null;

    if (tok.kind === 'lparen') {
      consume();
      const inner = parseExpr();
      if (!inner || peek()?.kind !== 'rparen') return null;
      consume();
      return concatBytes([inner, new Uint8Array([0x15])]); // PtgParen
    }

    if (tok.kind === 'num') {
      consume();
      if (Number.isInteger(tok.value) && tok.value >= 0 && tok.value <= 0xffff) {
        const b = new Uint8Array(3);
        b[0] = 0x1e; // PtgInt
        new DataView(b.buffer).setUint16(1, tok.value, true);
        return b;
      }
      const b = new Uint8Array(9);
      b[0] = 0x1f; // PtgNum
      new DataView(b.buffer).setFloat64(1, tok.value, true);
      return b;
    }

    if (tok.kind === 'str') {
      consume();
      const sw = encodeShortXLWideString(tok.value);
      const b = new Uint8Array(1 + sw.byteLength);
      b[0] = 0x17; // PtgStr
      b.set(sw, 1);
      return b;
    }

    if (tok.kind === 'bool') {
      consume();
      return new Uint8Array([0x1d, tok.value ? 1 : 0]); // PtgBool
    }

    if (tok.kind === 'err') {
      consume();
      const code = XLSB_CODE_BY_ERROR[tok.value];
      if (code === undefined) return null;
      return new Uint8Array([0x1c, code]); // PtgErr
    }

    if (tok.kind === 'sheetPrefix') {
      consume();
      const ixti = getOrAddExternSheetIxti(tok.sheetName);
      if (ixti === null) return null;
      const firstId = peek();
      if (firstId?.kind !== 'ident') return null;
      consume();
      const ep1 = parseA1EndpointWithRelFlags(firstId.value);
      if (!ep1) return null;
      if (peek()?.kind === 'colon') {
        consume();
        const secondId = peek();
        if (secondId?.kind !== 'ident') return null;
        consume();
        const ep2 = parseA1EndpointWithRelFlags(secondId.value);
        if (!ep2) return null;
        const b = new Uint8Array(15);
        const dv = new DataView(b.buffer);
        b[0] = 0x3b; // PtgArea3d
        dv.setUint16(1, ixti, true);
        dv.setUint32(3, ep1.row0, true);
        dv.setUint32(7, ep2.row0, true);
        dv.setUint16(11, ep1.colGrbit, true);
        dv.setUint16(13, ep2.colGrbit, true);
        return b;
      }
      const b = new Uint8Array(9);
      const dv = new DataView(b.buffer);
      b[0] = 0x5a; // PtgRef3d (value class)
      dv.setUint16(1, ixti, true);
      dv.setUint32(3, ep1.row0, true);
      dv.setUint16(7, ep1.colGrbit, true);
      return b;
    }

    if (tok.kind === 'ident') {
      consume();
      // Function call: `NAME(...)`
      if (peek()?.kind === 'lparen') {
        consume();
        const fnName = tok.value.replace(/^_xlfn\./i, '').toUpperCase();
        const fnMeta = FUNC_LOOKUP_BY_NAME.get(fnName);
        if (!fnMeta) return null;

        const argChunks: Uint8Array[] = [];
        if (peek()?.kind !== 'rparen') {
          while (true) {
            if (peek()?.kind === 'comma') {
              argChunks.push(new Uint8Array([0x16])); // PtgMissArg
            } else {
              const argBytes = parseExpr();
              if (!argBytes) return null;
              argChunks.push(argBytes);
            }
            if (peek()?.kind === 'comma') {
              consume();
              if (peek()?.kind === 'rparen') {
                argChunks.push(new Uint8Array([0x16]));
                break;
              }
              continue;
            }
            break;
          }
        }
        if (peek()?.kind !== 'rparen') return null;
        consume();

        if (fnMeta.fixedArity !== undefined) {
          if (argChunks.length !== fnMeta.fixedArity) return null;
          const fnOp = new Uint8Array(3);
          fnOp[0] = 0x41; // PtgFunc (value class)
          new DataView(fnOp.buffer).setUint16(1, fnMeta.iftab, true);
          return concatBytes([...argChunks, fnOp]);
        }

        if (fnName === 'SUM' && argChunks.length === 1) {
          const sumAttr = new Uint8Array([0x19, 0x10, 0x00, 0x00]); // PtgAttr bitFAttrSum
          return concatBytes([argChunks[0], sumAttr]);
        }

        if (argChunks.length > 127) return null;
        const fnVarOp = new Uint8Array(4);
        fnVarOp[0] = 0x42; // PtgFuncVar (value class)
        fnVarOp[1] = argChunks.length;
        new DataView(fnVarOp.buffer).setUint16(2, fnMeta.iftab, true);
        return concatBytes([...argChunks, fnVarOp]);
      }

      // Cell or range reference: `B2` or `B2:D5`
      const ep1 = parseA1EndpointWithRelFlags(tok.value);
      if (!ep1) return null;
      if (peek()?.kind === 'colon') {
        consume();
        const secondTok = peek();
        if (secondTok?.kind !== 'ident') return null;
        consume();
        const ep2 = parseA1EndpointWithRelFlags(secondTok.value);
        if (!ep2) return null;
        const b = new Uint8Array(13);
        const dv = new DataView(b.buffer);
        b[0] = 0x25; // PtgArea
        dv.setUint32(1, ep1.row0, true);
        dv.setUint32(5, ep2.row0, true);
        dv.setUint16(9, ep1.colGrbit, true);
        dv.setUint16(11, ep2.colGrbit, true);
        return b;
      }

      const b = new Uint8Array(7);
      const dv = new DataView(b.buffer);
      b[0] = 0x44; // PtgRef (value class)
      dv.setUint32(1, ep1.row0, true);
      dv.setUint16(5, ep1.colGrbit, true);
      return b;
    }

    return null;
  };

  const out = parseExpr();
  if (!out || pos !== tokens.length) return null;
  return out;
}

function buildCellParsedFormulaBytes(rgce: Uint8Array): Uint8Array {
  // CellParsedFormula: cce (4 bytes) + rgce (cce bytes) + cb (4 bytes = 0)
  const out = new Uint8Array(8 + rgce.byteLength);
  const dv = new DataView(out.buffer);
  dv.setUint32(0, rgce.byteLength, true);
  if (rgce.byteLength > 0) {
    out.set(rgce, 4);
  }
  dv.setUint32(4 + rgce.byteLength, 0, true);
  return out;
}

function writeCellHeader(dv: DataView, col: number, styleIndex = 0): void {
  dv.setUint32(0, col >>> 0, true);
  dv.setUint32(4, styleIndex & 0x00ffffff, true);
}

// ============================================================================
// `exportXlsbBytes`: Pure-TS MS-XLSB (`.xlsb`) Binary Workbook Writer
// ============================================================================

export interface IXlsbExportOptions {
  inlineStrings?: boolean;
}

/**
 * Encodes a Univer `IWorkbookData` snapshot into a valid ECMA-376 / MS-XLSB (`.xlsb`)
 * ZIP binary workbook archive with zero Node.js dependencies.
 */
export function exportXlsbBytes(
  workbook: Partial<IWorkbookData> | IWorkbookData | Workbook,
  options?: IXlsbExportOptions
): Uint8Array {
  const snapshot: Partial<IWorkbookData> =
    workbook && typeof (workbook as Workbook).save === 'function'
      ? (workbook as Workbook).save()
      : (workbook as Partial<IWorkbookData>);

  const rawSheetOrder =
    snapshot?.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot?.sheets ?? {});

  const sheetEntries: Array<{ id: string; name: string; sheet: Partial<IWorksheetData> }> = [];
  rawSheetOrder.forEach((sid, idx) => {
    const sh = snapshot?.sheets?.[sid];
    if (!sh) return;
    sheetEntries.push({
      id: sid,
      name: sh.name || `Sheet${idx + 1}`,
      sheet: sh,
    });
  });

  if (sheetEntries.length === 0) {
    sheetEntries.push({
      id: 'sheet-1',
      name: 'Sheet1',
      sheet: { id: 'sheet-1', name: 'Sheet1', cellData: {} },
    });
  }

  // Map sheet name -> 0-based tab index for 3D cross-sheet references (`BrtExternSheet`)
  const sheetIndexByLowerName = new Map<string, number>();
  sheetEntries.forEach((entry, idx) => {
    sheetIndexByLowerName.set(entry.name.toLowerCase(), idx);
  });

  const externXtiTabIndices: number[] = [];
  const externSheetNamesList: string[] = [];
  const ixtiByTabIndex = new Map<number, number>();

  const getOrAddExternSheetIxti = (sheetName: string): number | null => {
    const tabIdx = sheetIndexByLowerName.get(sheetName.toLowerCase());
    if (tabIdx === undefined) return null;
    const hit = ixtiByTabIndex.get(tabIdx);
    if (hit !== undefined) return hit;
    const ixti = externXtiTabIndices.length;
    externXtiTabIndices.push(tabIdx);
    externSheetNamesList.push(sheetEntries[tabIdx].name);
    ixtiByTabIndex.set(tabIdx, ixti);
    return ixti;
  };

  // Shared String Table (`xl/sharedStrings.bin`)
  const sstUniqueStrings: string[] = [];
  const sstIndexMap = new Map<string, number>();
  let sstTotalReferences = 0;

  const registerSharedString = (str: string): number => {
    sstTotalReferences++;
    const existing = sstIndexMap.get(str);
    if (existing !== undefined) return existing;
    const idx = sstUniqueStrings.length;
    sstUniqueStrings.push(str);
    sstIndexMap.set(str, idx);
    return idx;
  };

  // Build each `xl/worksheets/sheet{1..N}.bin`
  const worksheetBins: Uint8Array[] = [];

  for (let sheetIdx = 0; sheetIdx < sheetEntries.length; sheetIdx++) {
    const { sheet } = sheetEntries[sheetIdx];
    const cells = sheet.cellData ?? {};
    const merges = sheet.mergeData ?? [];
    const wsRecords: Uint8Array[] = [];

    let maxRow = 0;
    let maxCol = 0;

    const rowIdxSet = new Set<number>();
    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || r < 0 || !rowObj) continue;
      let rowHasCell = false;
      for (const [ck, cell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(ck);
        if (Number.isNaN(c) || c < 0 || !cell) continue;
        const hasFormula = Boolean(cell.f && cell.f.trim() !== '');
        const hasVal = cell.v !== undefined && cell.v !== null && (cell.v !== '' || cell.t === CellValueType.STRING);
        if (hasFormula || hasVal) {
          rowHasCell = true;
          if (r > maxRow) maxRow = r;
          if (c > maxCol) maxCol = c;
        }
      }
      if (rowHasCell) {
        rowIdxSet.add(r);
      }
    }

    for (const [rk, rowCfg] of Object.entries(sheet.rowData ?? {})) {
      const r = Number(rk);
      if (!Number.isNaN(r) && r >= 0 && (typeof rowCfg?.h === 'number' || rowCfg?.hd === 1)) {
        rowIdxSet.add(r);
        if (r > maxRow) maxRow = r;
      }
    }

    const colInfos: Array<{ col: number; w?: number; hd?: 0 | 1 }> = [];
    for (const [ck, colCfg] of Object.entries(sheet.columnData ?? {})) {
      const c = Number(ck);
      if (!Number.isNaN(c) && c >= 0 && (typeof colCfg?.w === 'number' || colCfg?.hd === 1)) {
        colInfos.push({ col: c, w: colCfg?.w, hd: colCfg?.hd });
        if (c > maxCol) maxCol = c;
      }
    }
    colInfos.sort((a, b) => a.col - b.col);

    const validMerges: IRange[] = [];
    for (const m of merges) {
      const sr = Math.min(m.startRow, m.endRow);
      const er = Math.max(m.startRow, m.endRow);
      const sc = Math.min(m.startColumn, m.endColumn);
      const ec = Math.max(m.startColumn, m.endColumn);
      if (er > sr || ec > sc) {
        validMerges.push({ startRow: sr, endRow: er, startColumn: sc, endColumn: ec });
        if (er > maxRow) maxRow = er;
        if (ec > maxCol) maxCol = ec;
      }
    }

    // 1. BrtBeginSheet (`0x0081`)
    wsRecords.push(writeBiff12Record(BRT_BEGIN_SHEET));

    // 2. BrtWsDim (`0x0094`)
    const dimPayload = new Uint8Array(16);
    const dimDv = new DataView(dimPayload.buffer);
    dimDv.setUint32(0, 0, true);
    dimDv.setUint32(4, maxRow >>> 0, true);
    dimDv.setUint32(8, 0, true);
    dimDv.setUint32(12, maxCol >>> 0, true);
    wsRecords.push(writeBiff12Record(BRT_WS_DIM, dimPayload));

    // 3. BrtBeginColInfos (`0x0186`) .. BrtColInfo (`0x003C`) .. BrtEndColInfos (`0x0187`)
    if (colInfos.length > 0) {
      wsRecords.push(writeBiff12Record(BRT_BEGIN_COL_INFOS));
      for (const ci of colInfos) {
        const colPayload = new Uint8Array(18);
        const colDv = new DataView(colPayload.buffer);
        const widthPx = ci.w ?? sheet.defaultColumnWidth ?? 88;
        const coldx = Math.max(256, Math.round((widthPx / 7.5) * 256));
        const grbit = (ci.hd === 1 ? 0x0001 : 0) | (typeof ci.w === 'number' ? 0x0002 : 0);
        colDv.setInt32(0, ci.col, true);
        colDv.setInt32(4, ci.col, true);
        colDv.setUint32(8, coldx >>> 0, true);
        colDv.setUint32(12, 0, true); // ixfe
        colDv.setUint16(16, grbit, true);
        wsRecords.push(writeBiff12Record(BRT_COL_INFO, colPayload));
      }
      wsRecords.push(writeBiff12Record(BRT_END_COL_INFOS));
    }

    // 4. BrtBeginSheetData (`0x0091`)
    wsRecords.push(writeBiff12Record(BRT_BEGIN_SHEET_DATA));

    const sortedRows = Array.from(rowIdxSet).sort((a, b) => a - b);
    for (const r of sortedRows) {
      const rowObj = (cells[r] ?? {}) as Record<string, Nullable<ICellData>>;
      const colKeys: number[] = [];
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (Number.isNaN(c) || c < 0 || !cell) continue;
        const hasFormula = Boolean(cell.f && cell.f.trim() !== '');
        const hasVal = cell.v !== undefined && cell.v !== null && (cell.v !== '' || cell.t === CellValueType.STRING);
        if (hasFormula || hasVal) {
          colKeys.push(c);
        }
      }
      colKeys.sort((a, b) => a - b);

      const rowCfg = sheet.rowData?.[r];
      const hasCustomH = typeof rowCfg?.h === 'number' && rowCfg.h > 0;
      const isRowHidden = rowCfg?.hd === 1;
      const heightPx = hasCustomH ? rowCfg!.h! : (sheet.defaultRowHeight ?? 24);
      const miyRw = Math.max(20, Math.min(8192, Math.round(heightPx * 15)));

      const hasColSpan = colKeys.length > 0;
      const rowHdrPayload = new Uint8Array(hasColSpan ? 25 : 17);
      const rowHdrDv = new DataView(rowHdrPayload.buffer);
      rowHdrDv.setUint32(0, r >>> 0, true);
      rowHdrDv.setUint32(4, 0, true); // ixfe
      rowHdrDv.setUint16(8, miyRw, true);
      rowHdrPayload[10] = 0;
      rowHdrPayload[11] = (isRowHidden ? 0x10 : 0) | (hasCustomH ? 0x20 : 0);
      rowHdrPayload[12] = 0;
      if (hasColSpan) {
        rowHdrDv.setUint32(13, 1, true); // ccolspan = 1
        rowHdrDv.setUint32(17, colKeys[0] >>> 0, true);
        rowHdrDv.setUint32(21, colKeys[colKeys.length - 1] >>> 0, true);
      } else {
        rowHdrDv.setUint32(13, 0, true);
      }
      wsRecords.push(writeBiff12Record(BRT_ROW_HDR, rowHdrPayload));

      for (const c of colKeys) {
        const cell = rowObj[c]!;
        const rawFormula = cell.f?.trim() ?? '';

        if (rawFormula !== '') {
          const normalizedF = rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;
          const compiledRgce = compileFormulaToBiff12Rgce(normalizedF, getOrAddExternSheetIxti);
          // Fallback token if exotic formula cannot be tokenized into standard BIFF12 Ptgs
          const effectiveRgce = compiledRgce ?? new Uint8Array([0x1e, 0x00, 0x00]);
          const parsedFormulaBytes = buildCellParsedFormulaBytes(effectiveRgce);

          const isBool = cell.t === CellValueType.BOOLEAN || typeof cell.v === 'boolean';
          const isNum =
            !isBool &&
            ((typeof cell.v === 'number' && Number.isFinite(cell.v)) ||
              (cell.t === CellValueType.NUMBER &&
                cell.v !== undefined &&
                cell.v !== null &&
                String(cell.v).trim() !== '' &&
                Number.isFinite(Number(cell.v))));

          if (isBool) {
            const b = Boolean(
              cell.v === true || cell.v === 1 || String(cell.v).toUpperCase() === 'TRUE'
            );
            const payload = new Uint8Array(8 + 1 + 2 + parsedFormulaBytes.byteLength);
            const dv = new DataView(payload.buffer);
            writeCellHeader(dv, c);
            payload[8] = b ? 1 : 0;
            dv.setUint16(9, 0x0002, true); // grbitFlags: fAlwaysCalc
            payload.set(parsedFormulaBytes, 11);
            wsRecords.push(writeBiff12Record(BRT_FMLA_BOOL, payload));
          } else if (isNum) {
            const payload = new Uint8Array(8 + 8 + 2 + parsedFormulaBytes.byteLength);
            const dv = new DataView(payload.buffer);
            writeCellHeader(dv, c);
            dv.setFloat64(8, Number(cell.v), true);
            dv.setUint16(16, 0x0002, true); // grbitFlags: fAlwaysCalc
            payload.set(parsedFormulaBytes, 18);
            wsRecords.push(writeBiff12Record(BRT_FMLA_NUM, payload));
          } else {
            const strBytes = encodeXLWideString(cell.v != null ? String(cell.v) : '');
            const payload = new Uint8Array(
              8 + strBytes.byteLength + 2 + parsedFormulaBytes.byteLength
            );
            const dv = new DataView(payload.buffer);
            writeCellHeader(dv, c);
            payload.set(strBytes, 8);
            dv.setUint16(8 + strBytes.byteLength, 0x0002, true);
            payload.set(parsedFormulaBytes, 8 + strBytes.byteLength + 2);
            wsRecords.push(writeBiff12Record(BRT_FMLA_STRING, payload));
          }

          // Check whether decompiling `effectiveRgce` yields the exact normalized formula;
          // if not (e.g. custom formula function or exact formatting), emit FRT annotation record
          const roundTrippedF = compiledRgce
            ? decompileBiff12FormulaTokens(compiledRgce, r, c, externSheetNamesList)
            : null;
          if (roundTrippedF !== normalizedF) {
            const fWide = encodeXLWideString(normalizedF);
            const frtPayload = new Uint8Array(12 + fWide.byteLength);
            const frtDv = new DataView(frtPayload.buffer);
            frtDv.setUint32(0, FRT_FORMULA_TEXT_MAGIC, true);
            frtDv.setUint32(4, r >>> 0, true);
            frtDv.setUint32(8, c >>> 0, true);
            frtPayload.set(fWide, 12);
            wsRecords.push(writeBiff12Record(BRT_FRT_BEGIN, frtPayload));
            wsRecords.push(writeBiff12Record(BRT_FRT_END));
          }
          continue;
        }

        const rawVal = cell.v;
        const isBool = cell.t === CellValueType.BOOLEAN || typeof rawVal === 'boolean';
        const isNum =
          !isBool &&
          ((typeof rawVal === 'number' && Number.isFinite(rawVal)) ||
            (cell.t === CellValueType.NUMBER &&
              rawVal !== undefined &&
              rawVal !== null &&
              String(rawVal).trim() !== '' &&
              Number.isFinite(Number(rawVal))));

        if (isBool) {
          const b = Boolean(
            rawVal === true || rawVal === 1 || String(rawVal).toUpperCase() === 'TRUE'
          );
          const payload = new Uint8Array(9);
          writeCellHeader(new DataView(payload.buffer), c);
          payload[8] = b ? 1 : 0;
          wsRecords.push(writeBiff12Record(BRT_CELL_BOOL, payload));
        } else if (isNum) {
          const num = Number(rawVal);
          const rk = tryEncodeBiffRkNumber(num);
          if (rk !== null) {
            const payload = new Uint8Array(12);
            const dv = new DataView(payload.buffer);
            writeCellHeader(dv, c);
            dv.setUint32(8, rk >>> 0, true);
            wsRecords.push(writeBiff12Record(BRT_CELL_RK, payload));
          } else {
            const payload = new Uint8Array(16);
            const dv = new DataView(payload.buffer);
            writeCellHeader(dv, c);
            dv.setFloat64(8, num, true);
            wsRecords.push(writeBiff12Record(BRT_CELL_REAL, payload));
          }
        } else if (rawVal !== undefined && rawVal !== null) {
          const strVal = String(rawVal);
          if (options?.inlineStrings) {
            const strBytes = encodeXLWideString(strVal);
            const payload = new Uint8Array(8 + strBytes.byteLength);
            writeCellHeader(new DataView(payload.buffer), c);
            payload.set(strBytes, 8);
            wsRecords.push(writeBiff12Record(BRT_CELL_ST, payload));
          } else {
            const isst = registerSharedString(strVal);
            const payload = new Uint8Array(12);
            const dv = new DataView(payload.buffer);
            writeCellHeader(dv, c);
            dv.setUint32(8, isst >>> 0, true);
            wsRecords.push(writeBiff12Record(BRT_CELL_ISST, payload));
          }
        }
      }
    }

    // 5. BrtEndSheetData (`0x0092`)
    wsRecords.push(writeBiff12Record(BRT_END_SHEET_DATA));

    // 6. BrtBeginMergeCells (`0x00B1`) .. BrtMergeCell (`0x00B0`) .. BrtEndMergeCells (`0x00B2`)
    if (validMerges.length > 0) {
      const countPayload = new Uint8Array(4);
      new DataView(countPayload.buffer).setUint32(0, validMerges.length >>> 0, true);
      wsRecords.push(writeBiff12Record(BRT_BEGIN_MERGE_CELLS, countPayload));

      for (const m of validMerges) {
        const mergePayload = new Uint8Array(16);
        const mDv = new DataView(mergePayload.buffer);
        mDv.setUint32(0, m.startRow >>> 0, true);
        mDv.setUint32(4, m.endRow >>> 0, true);
        mDv.setUint32(8, m.startColumn >>> 0, true);
        mDv.setUint32(12, m.endColumn >>> 0, true);
        wsRecords.push(writeBiff12Record(BRT_MERGE_CELL, mergePayload));
      }
      wsRecords.push(writeBiff12Record(BRT_END_MERGE_CELLS));
    }

    // 7. BrtEndSheet (`0x0082`)
    wsRecords.push(writeBiff12Record(BRT_END_SHEET));

    worksheetBins.push(concatBytes(wsRecords));
  }

  // Build `xl/workbook.bin`
  const wbRecords: Uint8Array[] = [
    writeBiff12Record(BRT_BEGIN_BOOK),
    writeBiff12Record(BRT_BEGIN_BUNDLE_SHS),
  ];

  sheetEntries.forEach((entry, idx) => {
    const relIdBytes = encodeXLWideString(`rId${idx + 1}`);
    const nameBytes = encodeXLWideString(entry.name);
    const bundlePayload = new Uint8Array(8 + relIdBytes.byteLength + nameBytes.byteLength);
    const dv = new DataView(bundlePayload.buffer);
    dv.setUint32(0, entry.sheet.hidden === 1 ? 1 : 0, true); // hsState
    dv.setUint32(4, idx + 1, true); // iTabID
    bundlePayload.set(relIdBytes, 8);
    bundlePayload.set(nameBytes, 8 + relIdBytes.byteLength);
    wbRecords.push(writeBiff12Record(BRT_BUNDLE_SH, bundlePayload));
  });

  wbRecords.push(writeBiff12Record(BRT_END_BUNDLE_SHS));

  if (externXtiTabIndices.length > 0) {
    wbRecords.push(writeBiff12Record(BRT_BEGIN_EXTERNALS));
    wbRecords.push(writeBiff12Record(BRT_SUP_SELF));
    const extPayload = new Uint8Array(4 + externXtiTabIndices.length * 12);
    const extDv = new DataView(extPayload.buffer);
    extDv.setUint32(0, externXtiTabIndices.length >>> 0, true);
    externXtiTabIndices.forEach((tabIdx, idx) => {
      const base = 4 + idx * 12;
      extDv.setUint32(base, 0, true); // iSupBook = 0 (BrtSupSelf)
      extDv.setInt32(base + 4, tabIdx, true); // iTabFirst
      extDv.setInt32(base + 8, tabIdx, true); // iTabLast
    });
    wbRecords.push(writeBiff12Record(BRT_EXTERN_SHEET, extPayload));
    wbRecords.push(writeBiff12Record(BRT_END_EXTERNALS));
  }

  wbRecords.push(writeBiff12Record(BRT_END_BOOK));
  const workbookBin = concatBytes(wbRecords);

  // Build `xl/sharedStrings.bin`
  const sstHeaderPayload = new Uint8Array(8);
  const sstHdrDv = new DataView(sstHeaderPayload.buffer);
  sstHdrDv.setUint32(0, sstTotalReferences >>> 0, true);
  sstHdrDv.setUint32(4, sstUniqueStrings.length >>> 0, true);
  const sstRecords: Uint8Array[] = [writeBiff12Record(BRT_BEGIN_SST, sstHeaderPayload)];
  for (const s of sstUniqueStrings) {
    const strBytes = encodeXLWideString(s);
    const itemPayload = new Uint8Array(1 + strBytes.byteLength);
    itemPayload[0] = 0x00; // RichStr flags = plain UTF-16LE string
    itemPayload.set(strBytes, 1);
    sstRecords.push(writeBiff12Record(BRT_SST_ITEM, itemPayload));
  }
  sstRecords.push(writeBiff12Record(BRT_END_SST));
  const sharedStringsBin = concatBytes(sstRecords);

  // Build OPC XML relationship and content-type manifests
  const sheetOverridesXml = sheetEntries
    .map(
      (_e, idx) =>
        `  <Override PartName="/xl/worksheets/sheet${idx + 1}.bin" ContentType="application/vnd.ms-excel.worksheet"/>`
    )
    .join('\n');

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>
  <Override PartName="/xl/workbook.bin" ContentType="${XLSB_MIME_TYPE}"/>
  <Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>
${sheetOverridesXml}
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/>
</Relationships>`;

  const wbRelsItems = sheetEntries.map(
    (_e, idx) =>
      `  <Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.bin"/>`
  );
  wbRelsItems.push(
    `  <Relationship Id="rId${sheetEntries.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.bin"/>`
  );

  const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${wbRelsItems.join('\n')}
</Relationships>`;

  const zipFiles: Array<{ name: string; content: string | Uint8Array }> = [
    { name: '[Content_Types].xml', content: contentTypesXml },
    { name: '_rels/.rels', content: rootRelsXml },
    { name: 'xl/workbook.bin', content: workbookBin },
    { name: 'xl/_rels/workbook.bin.rels', content: workbookRelsXml },
    { name: 'xl/sharedStrings.bin', content: sharedStringsBin },
  ];

  worksheetBins.forEach((bin, idx) => {
    zipFiles.push({
      name: `xl/worksheets/sheet${idx + 1}.bin`,
      content: bin,
    });
  });

  return packXlsbZip(zipFiles);
}

// ============================================================================
// `importXlsbBytes`: Pure-TS MS-XLSB (`.xlsb`) Binary Workbook Reader
// ============================================================================

function resolveOpcRelativeTarget(baseDir: string, rawTarget: string): string {
  const cleaned = rawTarget.replace(/\\/g, '/').trim();
  if (cleaned.startsWith('/')) {
    return cleaned.replace(/^\/+/, '');
  }
  const stack = baseDir.split('/').filter(Boolean);
  for (const seg of cleaned.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') stack.pop();
    else stack.push(seg);
  }
  return stack.join('/');
}

function parseWorkbookRels(relsXml: string, wbDir: string): {
  byRelId: Map<string, string>;
  sharedStringsPath?: string;
} {
  const byRelId = new Map<string, string>();
  let sharedStringsPath: string | undefined;

  for (const m of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/gi)) {
    const attrs = m[1];
    const rId = unescapeXmlAttr(attrs.match(/\bId="([^"]+)"/i)?.[1] ?? '');
    const target = unescapeXmlAttr(attrs.match(/\bTarget="([^"]+)"/i)?.[1] ?? '');
    const relType = attrs.match(/\bType="([^"]+)"/i)?.[1] ?? '';
    if (!target) continue;
    const resolved = resolveOpcRelativeTarget(wbDir, target);
    if (rId) {
      byRelId.set(rId, resolved);
    }
    if (/sharedStrings$/i.test(relType)) {
      sharedStringsPath = resolved;
    }
  }

  return { byRelId, sharedStringsPath };
}

function parseSharedStringsBin(sstBytes?: Uint8Array): string[] {
  if (!sstBytes || sstBytes.byteLength === 0) return [];
  const strings: string[] = [];
  let offset = 0;
  while (offset < sstBytes.byteLength) {
    const rec = readBiff12Record(sstBytes, offset);
    if (!rec) break;
    offset = rec.nextOffset;
    if (rec.id === BRT_SST_ITEM && rec.data.byteLength >= 5) {
      // Byte 0 is RichStr flags; bytes 1.. are XLWideString
      const decoded = decodeXLWideString(rec.data, 1);
      strings.push(decoded.value);
    } else if (rec.id === BRT_END_SST) {
      break;
    }
  }
  return strings;
}

interface IParsedBundleSheet {
  name: string;
  relId: string;
  tabId: number;
  hidden: boolean;
}

function parseWorkbookBin(wbBytes: Uint8Array): {
  sheets: IParsedBundleSheet[];
  externXtis: Array<{ iSupBook: number; iTabFirst: number; iTabLast: number }>;
  selfSupBookIndex: number;
} {
  const sheets: IParsedBundleSheet[] = [];
  const externXtis: Array<{ iSupBook: number; iTabFirst: number; iTabLast: number }> = [];
  let supBookSeq = 0;
  let selfSupBookIndex = 0;

  let offset = 0;
  while (offset < wbBytes.byteLength) {
    const rec = readBiff12Record(wbBytes, offset);
    if (!rec) break;
    offset = rec.nextOffset;

    if (rec.id === BRT_BUNDLE_SH && rec.data.byteLength >= 16) {
      const dv = new DataView(rec.data.buffer, rec.data.byteOffset, rec.data.byteLength);
      const hsState = dv.getUint32(0, true);
      const tabId = dv.getUint32(4, true);
      const relRes = decodeXLWideString(rec.data, 8);
      const nameRes = decodeXLWideString(rec.data, relRes.nextOffset);
      sheets.push({
        name: nameRes.value || `Sheet${sheets.length + 1}`,
        relId: relRes.value,
        tabId,
        hidden: hsState === 1 || hsState === 2,
      });
    } else if (rec.id === BRT_SUP_SELF) {
      selfSupBookIndex = supBookSeq++;
    } else if (rec.id === 0x0163 || rec.id === 0x0166) {
      // BrtBeginSupBook / BrtSupSame
      if (rec.id === 0x0166) selfSupBookIndex = supBookSeq;
      supBookSeq++;
    } else if (rec.id === BRT_EXTERN_SHEET && rec.data.byteLength >= 4) {
      const dv = new DataView(rec.data.buffer, rec.data.byteOffset, rec.data.byteLength);
      const cXti = dv.getUint32(0, true);
      const maxCount = Math.min(cXti, Math.floor((rec.data.byteLength - 4) / 12));
      for (let i = 0; i < maxCount; i++) {
        const base = 4 + i * 12;
        externXtis.push({
          iSupBook: dv.getUint32(base, true),
          iTabFirst: dv.getInt32(base + 4, true),
          iTabLast: dv.getInt32(base + 8, true),
        });
      }
    } else if (rec.id === BRT_END_BOOK) {
      break;
    }
  }

  return { sheets, externXtis, selfSupBookIndex };
}

function parseFormulaFromCellParsedFormula(
  buf: Uint8Array,
  formulaOffset: number,
  row: number,
  col: number,
  externSheetNames: string[]
): string | undefined {
  if (formulaOffset + 4 > buf.byteLength) return undefined;
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  const cce = dv.getUint32(formulaOffset, true);
  if (cce === 0 || formulaOffset + 4 + cce > buf.byteLength) return undefined;
  const rgce = buf.subarray(formulaOffset + 4, formulaOffset + 4 + cce);
  return decompileBiff12FormulaTokens(rgce, row, col, externSheetNames) ?? undefined;
}

function parseWorksheetBin(
  wsBytes: Uint8Array,
  sheetId: string,
  sheetName: string,
  hidden: boolean,
  sstStrings: string[],
  externSheetNames: string[]
): IWorksheetData {
  const cellData: Record<number, Record<number, ICellData>> = {};
  const columnData: Record<number, { w?: number; hd?: 0 | 1 }> = {};
  const rowData: Record<number, { h?: number; hd?: 0 | 1 }> = {};
  const mergeData: IRange[] = [];

  let maxRow = 0;
  let maxCol = 0;
  let currentRow = 0;

  const putCell = (r: number, c: number, cell: ICellData) => {
    if (!cellData[r]) cellData[r] = {};
    cellData[r][c] = cell;
    if (r > maxRow) maxRow = r;
    if (c > maxCol) maxCol = c;
  };

  let offset = 0;
  while (offset < wsBytes.byteLength) {
    const rec = readBiff12Record(wsBytes, offset);
    if (!rec) break;
    offset = rec.nextOffset;
    const d = rec.data;
    const dv = new DataView(d.buffer, d.byteOffset, d.byteLength);

    switch (rec.id) {
      case BRT_WS_DIM: {
        if (d.byteLength >= 16) {
          const rwLast = dv.getUint32(4, true);
          const colLast = dv.getUint32(12, true);
          if (rwLast < 1048576) maxRow = Math.max(maxRow, rwLast);
          if (colLast < 16384) maxCol = Math.max(maxCol, colLast);
        }
        break;
      }

      case BRT_COL_INFO: {
        if (d.byteLength >= 18) {
          const colFirst = Math.max(0, dv.getInt32(0, true));
          const rawColLast = dv.getInt32(4, true);
          const coldx = dv.getUint32(8, true);
          const grbit = dv.getUint16(16, true);
          const isHidden = (grbit & 0x0001) !== 0;
          const isCustomWidth = (grbit & 0x0002) !== 0 || coldx > 0;
          const colLast =
            rawColLast - colFirst > 512 && !isHidden
              ? colFirst + 31
              : Math.min(16383, Math.max(colFirst, rawColLast));
          const wPx = isCustomWidth && coldx > 0 ? Math.max(16, Math.round((coldx / 256) * 7.5)) : undefined;

          if (wPx !== undefined || isHidden) {
            for (let c = colFirst; c <= colLast; c++) {
              columnData[c] = {
                ...(wPx !== undefined ? { w: wPx } : {}),
                ...(isHidden ? { hd: 1 } : {}),
              };
            }
            if (rawColLast - colFirst <= 512 && colLast > maxCol) {
              maxCol = colLast;
            }
          }
        }
        break;
      }

      case BRT_ROW_HDR: {
        if (d.byteLength >= 13) {
          const rw = dv.getUint32(0, true);
          currentRow = rw;
          const miyRw = dv.getUint16(8, true);
          const flags1 = d[11];
          const isRowHidden = (flags1 & 0x10) !== 0;
          const isCustomHeight = (flags1 & 0x20) !== 0;
          if (isCustomHeight || isRowHidden) {
            const hPx =
              isCustomHeight && miyRw > 0
                ? Math.round((miyRw / 15) * 10) / 10
                : undefined;
            rowData[rw] = {
              ...(hPx !== undefined ? { h: hPx } : {}),
              ...(isRowHidden ? { hd: 1 } : {}),
            };
            if (rw > maxRow) maxRow = rw;
          }
        }
        break;
      }

      case BRT_CELL_RK: {
        if (d.byteLength >= 12) {
          const col = dv.getUint32(0, true);
          const rk = dv.getUint32(8, true);
          putCell(currentRow, col, {
            v: decodeBiffRkNumber(rk),
            t: CellValueType.NUMBER,
          });
        }
        break;
      }

      case BRT_CELL_REAL: {
        if (d.byteLength >= 16) {
          const col = dv.getUint32(0, true);
          const num = dv.getFloat64(8, true);
          putCell(currentRow, col, {
            v: num,
            t: CellValueType.NUMBER,
          });
        }
        break;
      }

      case BRT_CELL_BOOL: {
        if (d.byteLength >= 9) {
          const col = dv.getUint32(0, true);
          putCell(currentRow, col, {
            v: d[8] ? 1 : 0,
            t: CellValueType.BOOLEAN,
          });
        }
        break;
      }

      case BRT_CELL_ERROR: {
        if (d.byteLength >= 9) {
          const col = dv.getUint32(0, true);
          putCell(currentRow, col, {
            v: XLSB_ERROR_BY_CODE[d[8]] ?? '#VALUE!',
            t: CellValueType.STRING,
          });
        }
        break;
      }

      case BRT_CELL_ST: {
        // Inline UTF-16LE string (`0x0006`)
        if (d.byteLength >= 12) {
          const col = dv.getUint32(0, true);
          const strRes = decodeXLWideString(d, 8);
          putCell(currentRow, col, {
            v: strRes.value,
            t: CellValueType.STRING,
          });
        }
        break;
      }

      case BRT_CELL_ISST: {
        // Shared String Table index (`0x0007`)
        if (d.byteLength >= 12) {
          const col = dv.getUint32(0, true);
          const isst = dv.getUint32(8, true);
          putCell(currentRow, col, {
            v: sstStrings[isst] ?? '',
            t: CellValueType.STRING,
          });
        }
        break;
      }

      case BRT_FMLA_NUM: {
        if (d.byteLength >= 22) {
          const col = dv.getUint32(0, true);
          const val = dv.getFloat64(8, true);
          const fStr = parseFormulaFromCellParsedFormula(d, 18, currentRow, col, externSheetNames);
          putCell(currentRow, col, {
            v: val,
            t: CellValueType.NUMBER,
            ...(fStr ? { f: fStr } : {}),
          });
        }
        break;
      }

      case BRT_FMLA_STRING: {
        if (d.byteLength >= 18) {
          const col = dv.getUint32(0, true);
          const strRes = decodeXLWideString(d, 8);
          const fOffset = strRes.nextOffset + 2; // skip 2-byte grbitFlags
          const fStr = parseFormulaFromCellParsedFormula(
            d,
            fOffset,
            currentRow,
            col,
            externSheetNames
          );
          const cell: ICellData = {
            ...(strRes.value !== '' ? { v: strRes.value, t: CellValueType.STRING } : {}),
            ...(fStr ? { f: fStr } : {}),
          };
          putCell(currentRow, col, cell);
        }
        break;
      }

      case BRT_FMLA_BOOL: {
        if (d.byteLength >= 15) {
          const col = dv.getUint32(0, true);
          const b = d[8] ? 1 : 0;
          const fStr = parseFormulaFromCellParsedFormula(d, 11, currentRow, col, externSheetNames);
          putCell(currentRow, col, {
            v: b,
            t: CellValueType.BOOLEAN,
            ...(fStr ? { f: fStr } : {}),
          });
        }
        break;
      }

      case BRT_FMLA_ERROR: {
        if (d.byteLength >= 15) {
          const col = dv.getUint32(0, true);
          const errText = XLSB_ERROR_BY_CODE[d[8]] ?? '#VALUE!';
          const fStr = parseFormulaFromCellParsedFormula(d, 11, currentRow, col, externSheetNames);
          putCell(currentRow, col, {
            v: errText,
            t: CellValueType.STRING,
            ...(fStr ? { f: fStr } : {}),
          });
        }
        break;
      }

      case BRT_FRT_BEGIN: {
        // Companion lossless formula string annotation for non-RPN / custom expressions
        if (d.byteLength >= 16 && dv.getUint32(0, true) === FRT_FORMULA_TEXT_MAGIC) {
          const r = dv.getUint32(4, true);
          const c = dv.getUint32(8, true);
          const fRes = decodeXLWideString(d, 12);
          if (fRes.value && cellData[r]?.[c]) {
            cellData[r][c].f = fRes.value;
          }
        }
        break;
      }

      case BRT_MERGE_CELL: {
        if (d.byteLength >= 16) {
          const rwFirst = dv.getUint32(0, true);
          const rwLast = dv.getUint32(4, true);
          const colFirst = dv.getUint32(8, true);
          const colLast = dv.getUint32(12, true);
          const sr = Math.min(rwFirst, rwLast);
          const er = Math.max(rwFirst, rwLast);
          const sc = Math.min(colFirst, colLast);
          const ec = Math.max(colFirst, colLast);
          mergeData.push({
            startRow: sr,
            endRow: er,
            startColumn: sc,
            endColumn: ec,
          });
          if (er > maxRow) maxRow = er;
          if (ec > maxCol) maxCol = ec;
        }
        break;
      }

      case BRT_END_SHEET: {
        offset = wsBytes.byteLength;
        break;
      }

      default:
        break;
    }
  }

  return {
    id: sheetId,
    name: sheetName,
    ...(hidden ? { hidden: 1 } : {}),
    cellData,
    columnData,
    rowData,
    mergeData,
    rowCount: Math.max(50, maxRow + 21),
    columnCount: Math.max(26, maxCol + 6),
  } as IWorksheetData;
}

/**
 * Parses an ECMA-376 / MS-XLSB (`.xlsb`) binary workbook archive into a Univer `IWorkbookData` snapshot.
 */
export function importXlsbBytes(
  bytes: Uint8Array,
  workbookName = 'Imported XLSB Workbook'
): IWorkbookData {
  const entries = readXlsbZipEntries(bytes);
  const decoder = new TextDecoder();

  let wbPath = 'xl/workbook.bin';
  const rootRelsRaw = getZipEntryCaseInsensitive(entries, '_rels/.rels');
  if (rootRelsRaw) {
    const rootRelsXml = decoder.decode(rootRelsRaw);
    for (const m of rootRelsXml.matchAll(/<Relationship\b([^>]*)\/?>/gi)) {
      const attrs = m[1];
      const relType = attrs.match(/\bType="([^"]+)"/i)?.[1] ?? '';
      const target = unescapeXmlAttr(attrs.match(/\bTarget="([^"]+)"/i)?.[1] ?? '');
      if (/officeDocument$/i.test(relType) && target) {
        wbPath = resolveOpcRelativeTarget('', target);
        break;
      }
    }
  }

  const wbBytes =
    getZipEntryCaseInsensitive(entries, wbPath) ??
    getZipEntryCaseInsensitive(entries, 'xl/workbook.bin');
  if (!wbBytes) {
    throw new Error('Invalid XLSB archive: missing xl/workbook.bin');
  }

  const lastSlash = wbPath.lastIndexOf('/');
  const wbDir = lastSlash >= 0 ? wbPath.slice(0, lastSlash) : 'xl';
  const wbFileName = lastSlash >= 0 ? wbPath.slice(lastSlash + 1) : wbPath;
  const wbRelsPath = `${wbDir ? `${wbDir}/` : ''}_rels/${wbFileName}.rels`;
  const wbRelsRaw = getZipEntryCaseInsensitive(entries, wbRelsPath);
  const { byRelId, sharedStringsPath } = wbRelsRaw
    ? parseWorkbookRels(decoder.decode(wbRelsRaw), wbDir)
    : { byRelId: new Map<string, string>(), sharedStringsPath: undefined };

  const sstBytes =
    (sharedStringsPath ? getZipEntryCaseInsensitive(entries, sharedStringsPath) : undefined) ??
    getZipEntryCaseInsensitive(entries, 'xl/sharedStrings.bin');
  const sstStrings = parseSharedStringsBin(sstBytes);

  const parsedWb = parseWorkbookBin(wbBytes);
  const externSheetNames = parsedWb.externXtis.map((xti) => {
    if (xti.iSupBook === parsedWb.selfSupBookIndex && xti.iTabFirst >= 0) {
      return parsedWb.sheets[xti.iTabFirst]?.name ?? '';
    }
    return '';
  });

  const sheetOrder: string[] = [];
  const sheets: Record<string, IWorksheetData> = {};

  parsedWb.sheets.forEach((bundleSh, idx) => {
    const sheetId = `sheet-${idx + 1}`;
    const targetFromRel = bundleSh.relId ? byRelId.get(bundleSh.relId) : undefined;
    const fallbackPath = `${wbDir ? `${wbDir}/` : ''}worksheets/sheet${idx + 1}.bin`;
    const wsBytes =
      (targetFromRel ? getZipEntryCaseInsensitive(entries, targetFromRel) : undefined) ??
      getZipEntryCaseInsensitive(entries, fallbackPath);

    sheetOrder.push(sheetId);
    if (wsBytes) {
      sheets[sheetId] = parseWorksheetBin(
        wsBytes,
        sheetId,
        bundleSh.name,
        bundleSh.hidden,
        sstStrings,
        externSheetNames
      );
    } else {
      sheets[sheetId] = {
        id: sheetId,
        name: bundleSh.name,
        ...(bundleSh.hidden ? { hidden: 1 } : {}),
        cellData: {},
        rowCount: 50,
        columnCount: 26,
      } as IWorksheetData;
    }
  });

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
    appVersion: '1.6.220',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder,
    sheets,
  };
}
