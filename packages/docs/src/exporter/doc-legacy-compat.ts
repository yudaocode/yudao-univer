import {
  CustomRangeType,
  DataStreamTreeTokenType,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ITextStyle,
} from '@univerjs/core';
import type { DocListGlyphType } from '../types/doc-sdt';
import { resolveListIdGlyphType } from '../utils/doc-notes-and-lists';
import { findMergedMasterInTableRows } from '../utils/doc-smartart-and-fields';
import {
  buildStructuredDocData,
  type DocBuilderBlockInput,
  evaluateDocTableFormulas,
  fillDatasetIntoDocSnapshot,
  type IDocBuilderParagraphInput,
  type IDocBuilderTableCellInput,
  parseSdtRangeToResolved,
  parseTableRowsInStream,
  readDocTemplateMetadataFromSnapshot,
  writeDocTemplateMetadataToSnapshot,
} from '../utils/doc-sdt-utils';

// ============================================================================
// Pure-TS Synchronous RFC 1951 DEFLATE Inflater & Store ZIP Helpers (Zero Node deps)
// ============================================================================

const FIXED_LIT_LENGTHS = (() => {
  const lens = new Uint8Array(288);
  lens.fill(8, 0, 144);
  lens.fill(9, 144, 256);
  lens.fill(7, 256, 280);
  lens.fill(8, 280, 288);
  return lens;
})();

const FIXED_DIST_LENGTHS = (() => {
  const lens = new Uint8Array(32);
  lens.fill(5);
  return lens;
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

interface IHuffmanTable {
  counts: Uint16Array;
  symbols: Uint16Array;
}

function buildHuffman(lengths: Uint8Array): IHuffmanTable {
  const counts = new Uint16Array(16);
  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] > 0) counts[lengths[i]]++;
  }
  const offsets = new Uint16Array(16);
  let sum = 0;
  for (let bits = 1; bits <= 15; bits++) {
    offsets[bits] = sum;
    sum += counts[bits];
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

export function inflateRawSync(src: Uint8Array, strict = false): Uint8Array {
  if (strict && src.length === 0) {
    throw new Error('Empty DEFLATE stream');
  }
  let bitPos = 0;
  const readBits = (n: number): number => {
    let val = 0;
    for (let i = 0; i < n; i++) {
      const byteIdx = bitPos >>> 3;
      const bitIdx = bitPos & 7;
      if (byteIdx < src.length) {
        val |= ((src[byteIdx] >>> bitIdx) & 1) << i;
      } else if (strict) {
        throw new Error('Unexpected end of DEFLATE stream');
      }
      bitPos++;
    }
    return val;
  };
  const decodeSym = (tbl: IHuffmanTable): number => {
    let code = 0;
    let first = 0;
    let index = 0;
    for (let len = 1; len <= 15; len++) {
      code |= readBits(1);
      const count = tbl.counts[len];
      if (code - count < first) {
        return tbl.symbols[index + (code - first)];
      }
      index += count;
      first = (first + count) << 1;
      code <<= 1;
    }
    if (strict) {
      throw new Error('Invalid Huffman code in DEFLATE stream');
    }
    return 0;
  };

  const out: number[] = [];
  let bfinal = 0;

  while (!bfinal && (bitPos >>> 3) <= src.length) {
    if (strict && (bitPos >>> 3) >= src.length) {
      throw new Error('Truncated DEFLATE block header');
    }
    bfinal = readBits(1);
    const btype = readBits(2);

    if (btype === 0) {
      // Uncompressed block: align to next byte boundary
      bitPos = (bitPos + 7) & ~7;
      const bytePos = bitPos >>> 3;
      if (bytePos + 4 > src.length) {
        if (strict) throw new Error('Truncated stored DEFLATE block');
        break;
      }
      const len = src[bytePos] | (src[bytePos + 1] << 8);
      const nlen = src[bytePos + 2] | (src[bytePos + 3] << 8);
      if (strict && ((len ^ 0xffff) !== nlen || bytePos + 4 + len > src.length)) {
        throw new Error('Corrupt stored DEFLATE block length');
      }
      bitPos = (bytePos + 4) * 8;
      for (let k = 0; k < len && bytePos + 4 + k < src.length; k++) {
        out.push(src[bytePos + 4 + k]);
      }
      bitPos += len * 8;
    } else if (btype === 1 || btype === 2) {
      let litTbl: IHuffmanTable;
      let distTbl: IHuffmanTable;
      if (btype === 1) {
        litTbl = buildHuffman(FIXED_LIT_LENGTHS);
        distTbl = buildHuffman(FIXED_DIST_LENGTHS);
      } else {
        const hlit = readBits(5) + 257;
        const hdist = readBits(5) + 1;
        const hclen = readBits(4) + 4;
        const clLens = new Uint8Array(19);
        for (let i = 0; i < hclen; i++) {
          clLens[CL_ORDER[i]] = readBits(3);
        }
        const clTbl = buildHuffman(clLens);
        const allLens = new Uint8Array(hlit + hdist);
        let idx = 0;
        while (idx < hlit + hdist) {
          const sym = decodeSym(clTbl);
          if (sym < 16) {
            allLens[idx++] = sym;
          } else if (sym === 16) {
            const repeat = readBits(2) + 3;
            const prev = idx > 0 ? allLens[idx - 1] : 0;
            for (let r = 0; r < repeat && idx < allLens.length; r++) allLens[idx++] = prev;
          } else if (sym === 17) {
            const repeat = readBits(3) + 3;
            for (let r = 0; r < repeat && idx < allLens.length; r++) allLens[idx++] = 0;
          } else {
            const repeat = readBits(7) + 11;
            for (let r = 0; r < repeat && idx < allLens.length; r++) allLens[idx++] = 0;
          }
        }
        litTbl = buildHuffman(allLens.subarray(0, hlit));
        distTbl = buildHuffman(allLens.subarray(hlit));
      }

      while (true) {
        const sym = decodeSym(litTbl);
        if (sym < 256) {
          out.push(sym);
        } else if (sym === 256) {
          break;
        } else {
          const lenIdx = sym - 257;
          if (strict && lenIdx >= LEN_BASE.length) {
            throw new Error('Invalid DEFLATE length symbol');
          }
          const length = (LEN_BASE[lenIdx] ?? 3) + readBits(LEN_EXTRA[lenIdx] ?? 0);
          const distSym = decodeSym(distTbl);
          if (strict && distSym >= DIST_BASE.length) {
            throw new Error('Invalid DEFLATE distance symbol');
          }
          const dist = (DIST_BASE[distSym] ?? 1) + readBits(DIST_EXTRA[distSym] ?? 0);
          const startIdx = out.length - dist;
          if (strict && startIdx < 0) {
            throw new Error('Invalid DEFLATE distance back-reference');
          }
          for (let k = 0; k < length; k++) {
            out.push(out[startIdx + k] ?? 0);
          }
        }
      }
    } else {
      if (strict) {
        throw new Error('Invalid DEFLATE block type 3');
      }
      break;
    }
  }

  if (strict && !bfinal) {
    throw new Error('Incomplete DEFLATE stream');
  }

  return new Uint8Array(out);
}

const CRC32_TABLE = (() => {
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

function crc32Bytes(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function packZipEntriesSync(files: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
  const enc = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = enc.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? enc.encode(f.content) : f.content;
    return { nameBytes, dataBytes, crc: crc32Bytes(dataBytes), offset: 0 };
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
    view.setUint16(pos + 6, 0x0800, true);
    view.setUint16(pos + 8, 0, true);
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
    view.setUint16(pos + 8, 0x0800, true);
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

function extractZipEntriesSync(bytes: Uint8Array): Map<string, Uint8Array> {
  const out = new Map<string, Uint8Array>();
  if (bytes.length < 22) return out;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const dec = new TextDecoder();

  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return out;

  const count = view.getUint16(eocd + 10, true);
  let cd = view.getUint32(eocd + 16, true);
  for (let idx = 0; idx < count && cd + 46 <= bytes.length; idx++) {
    if (view.getUint32(cd, true) !== 0x02014b50) break;
    const method = view.getUint16(cd + 10, true);
    const compSize = view.getUint32(cd + 20, true);
    const nameLen = view.getUint16(cd + 28, true);
    const extraLen = view.getUint16(cd + 30, true);
    const commentLen = view.getUint16(cd + 32, true);
    const lhOffset = view.getUint32(cd + 42, true);
    const name = dec.decode(bytes.subarray(cd + 46, cd + 46 + nameLen));

    if (lhOffset + 30 <= bytes.length) {
      const lNameLen = view.getUint16(lhOffset + 26, true);
      const lExtraLen = view.getUint16(lhOffset + 28, true);
      const dataStart = lhOffset + 30 + lNameLen + lExtraLen;
      if (dataStart + compSize <= bytes.length) {
        const rawSlice = bytes.subarray(dataStart, dataStart + compSize);
        if (method === 0) {
          out.set(name, new Uint8Array(rawSlice));
        } else if (method === 8) {
          out.set(name, inflateRawSync(rawSlice));
        }
      }
    }
    cd += 46 + nameLen + extraLen + commentLen;
  }
  return out;
}

function escapeXmlStr(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function unescapeEntities(str: string): string {
  return str
    .replace(/&nbsp;/gi, ' ')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;/gi, "'")
    .replace(/&mdash;/gi, '—')
    .replace(/&ndash;/gi, '–')
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_m, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&amp;/gi, '&');
}

// ============================================================================
// 1. RTF Parser (`{\rtf1...`)
// ============================================================================

interface IRtfState {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontSizePt?: number;
  colorIdx: number;
  ucSkip: number;
  inTable: boolean;
  skipDest: boolean;
  align?: number;
}

function decodeByteBufferFallback(buf: number[]): string {
  if (buf.length === 0) return '';
  const u8 = new Uint8Array(buf);
  try {
    const utf8 = new TextDecoder('utf-8', { fatal: true }).decode(u8);
    return utf8;
  } catch {
    try {
      return new TextDecoder('gb18030', { fatal: false }).decode(u8);
    } catch {
      return Array.from(u8)
        .map((b) => String.fromCharCode(b))
        .join('');
    }
  }
}

const SKIPPED_RTF_DESTINATIONS = new Set([
  'fonttbl',
  'colortbl',
  'stylesheet',
  'info',
  'pict',
  'object',
  'header',
  'footer',
  'headerl',
  'headerr',
  'headerf',
  'footerl',
  'footerr',
  'footerf',
  'fldinst',
  'listtable',
  'listoverridetable',
  'rsidtbl',
  'generator',
]);

function parseRtfStringToDocData(rtf: string, title: string): IDocumentData {
  // Pre-extract `\colortbl` entries (`;`, `\redR\greenG\blueB;`, ...)
  const colorTable: Array<string | undefined> = [];
  const ctMatch = rtf.match(/\{\\colortbl\b([^{}]*)\}/);
  if (ctMatch) {
    const parts = ctMatch[1].split(';');
    for (let i = 0; i < parts.length - 1; i++) {
      const seg = parts[i];
      const r = seg.match(/\\red(\d+)/);
      const g = seg.match(/\\green(\d+)/);
      const b = seg.match(/\\blue(\d+)/);
      if (r || g || b) {
        const hex = [Number(r?.[1] ?? 0), Number(g?.[1] ?? 0), Number(b?.[1] ?? 0)]
          .map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0'))
          .join('')
          .toUpperCase();
        colorTable.push(`#${hex}`);
      } else {
        colorTable.push(undefined);
      }
    }
  }

  const blocks: DocBuilderBlockInput[] = [];
  let curSegments: IDocBuilderParagraphInput['segments'] = [];
  let curAlign: number | undefined;
  let curTextBuf = '';
  let curRunStyleKey = '';
  let curRunStyleObj: ITextStyle | undefined;

  let curRowCells: IDocBuilderTableCellInput[] = [];
  let pendingTableRows: IDocBuilderTableCellInput[][] = [];

  const computeStyle = (st: IRtfState): { key: string; style?: ITextStyle } => {
    const ts: ITextStyle = {};
    let has = false;
    if (st.bold) {
      ts.bl = 1;
      has = true;
    }
    if (st.italic) {
      ts.it = 1;
      has = true;
    }
    if (st.underline) {
      ts.ul = { s: 1 };
      has = true;
    }
    if (st.fontSizePt) {
      ts.fs = st.fontSizePt;
      has = true;
    }
    const rgb = st.colorIdx > 0 ? colorTable[st.colorIdx] : undefined;
    if (rgb) {
      ts.cl = { rgb };
      has = true;
    }
    const key = has ? JSON.stringify(ts) : '';
    return { key, style: has ? ts : undefined };
  };

  const flushTextRun = () => {
    if (!curTextBuf) return;
    if (curRunStyleObj) {
      curSegments.push({ text: curTextBuf, style: curRunStyleObj });
    } else {
      curSegments.push(curTextBuf);
    }
    curTextBuf = '';
  };

  const emitChar = (ch: string, st: IRtfState) => {
    if (st.skipDest || !ch) return;
    const { key, style } = computeStyle(st);
    if (key !== curRunStyleKey) {
      flushTextRun();
      curRunStyleKey = key;
      curRunStyleObj = style;
    }
    curTextBuf += ch;
  };

  const flushPendingTable = () => {
    if (pendingTableRows.length === 0) return;
    const colCount = Math.max(1, ...pendingTableRows.map((r) => r.length));
    const padded = pendingTableRows.map((r) =>
      Array.from({ length: colCount }, (_, c) => r[c] ?? { text: '' })
    );
    blocks.push({
      kind: 'table',
      rows: padded,
      repeatHeaderRow: true,
    });
    pendingTableRows = [];
  };

  const flushParagraph = () => {
    flushTextRun();
    flushPendingTable();
    blocks.push({
      kind: 'paragraph',
      segments: curSegments.length > 0 ? curSegments : [''],
      ...(curAlign ? { paragraphStyle: { horizontalAlign: curAlign } } : {}),
    });
    curSegments = [];
  };

  const stateStack: IRtfState[] = [];
  let state: IRtfState = {
    bold: false,
    italic: false,
    underline: false,
    colorIdx: 0,
    ucSkip: 1,
    inTable: false,
    skipDest: false,
  };

  let i = 0;
  const len = rtf.length;
  let hexBytesBuf: number[] = [];
  const flushHexBytes = () => {
    if (hexBytesBuf.length === 0) return;
    const decoded = decodeByteBufferFallback(hexBytesBuf);
    hexBytesBuf = [];
    emitChar(decoded, state);
  };

  while (i < len) {
    const ch = rtf[i];

    if (ch !== '\\' || rtf[i + 1] !== "'") {
      flushHexBytes();
    }

    if (ch === '{') {
      stateStack.push({ ...state });
      i++;
      if (rtf[i] === '\\' && rtf[i + 1] === '*') {
        state.skipDest = true;
        i += 2;
      }
      continue;
    }
    if (ch === '}') {
      const popped = stateStack.pop();
      if (popped) state = popped;
      i++;
      continue;
    }
    if (ch === '\r' || ch === '\n') {
      i++;
      continue;
    }
    if (ch === '\\') {
      i++;
      if (i >= len) break;
      const next = rtf[i];

      if (next === '\\' || next === '{' || next === '}') {
        emitChar(next, state);
        i++;
        continue;
      }
      if (next === '~') {
        emitChar('\u00A0', state);
        i++;
        continue;
      }
      if (next === '-') {
        i++;
        continue;
      }
      if (next === '_') {
        emitChar('-', state);
        i++;
        continue;
      }
      if (next === "'") {
        const hex = rtf.slice(i + 1, i + 3);
        if (/^[0-9a-fA-F]{2}$/.test(hex)) {
          if (!state.skipDest) {
            hexBytesBuf.push(parseInt(hex, 16));
          }
          i += 3;
          continue;
        }
        i++;
        continue;
      }

      // Control word `\wordN`
      const wordMatch = rtf.slice(i).match(/^([a-zA-Z]+)(-?\d+)?(\s)?/);
      if (!wordMatch) {
        i++;
        continue;
      }
      const word = wordMatch[1];
      const numArg = wordMatch[2] !== undefined ? Number(wordMatch[2]) : undefined;
      i += wordMatch[0].length;

      if (SKIPPED_RTF_DESTINATIONS.has(word)) {
        state.skipDest = true;
        continue;
      }
      if (state.skipDest) continue;

      switch (word) {
        case 'uc':
          state.ucSkip = Math.max(0, numArg ?? 1);
          break;
        case 'u': {
          let codeUnit = numArg ?? 63;
          if (codeUnit < 0) codeUnit += 65536;
          // Skip replacement fallback chars (either `\'xx` or plain char)
          let toSkip = state.ucSkip;
          // Note: if delimiter space wasn't consumed and next is `?`, skip `toSkip` fallback tokens
          while (toSkip > 0 && i < len) {
            if (rtf[i] === '\\' && rtf[i + 1] === "'" && /^[0-9a-fA-F]{2}$/.test(rtf.slice(i + 2, i + 4))) {
              i += 4;
            } else if (rtf[i] !== '\\' && rtf[i] !== '{' && rtf[i] !== '}') {
              i += 1;
            } else {
              break;
            }
            toSkip--;
          }
          // Check UTF-16 surrogate pair (`\u-10179?\u-8948?` etc.)
          if (codeUnit >= 0xd800 && codeUnit <= 0xdbff) {
            const lowMatch = rtf.slice(i).match(/^\\u(-?\d+)\s?/);
            if (lowMatch) {
              let lowUnit = Number(lowMatch[1]);
              if (lowUnit < 0) lowUnit += 65536;
              if (lowUnit >= 0xdc00 && lowUnit <= 0xdfff) {
                i += lowMatch[0].length;
                let lowSkip = state.ucSkip;
                while (lowSkip > 0 && i < len && rtf[i] !== '\\' && rtf[i] !== '{' && rtf[i] !== '}') {
                  i++;
                  lowSkip--;
                }
                const cp = ((codeUnit - 0xd800) << 10) + (lowUnit - 0xdc00) + 0x10000;
                emitChar(String.fromCodePoint(cp), state);
                break;
              }
            }
          }
          emitChar(String.fromCharCode(codeUnit), state);
          break;
        }
        case 'b':
          state.bold = numArg !== 0;
          break;
        case 'i':
          state.italic = numArg !== 0;
          break;
        case 'ul':
          state.underline = numArg !== 0;
          break;
        case 'ulnone':
          state.underline = false;
          break;
        case 'plain':
          state.bold = false;
          state.italic = false;
          state.underline = false;
          state.fontSizePt = undefined;
          state.colorIdx = 0;
          break;
        case 'fs':
          if (numArg && numArg > 0) {
            state.fontSizePt = Math.max(6, Math.round((numArg / 2) * 10) / 10);
          }
          break;
        case 'cf':
          state.colorIdx = Math.max(0, numArg ?? 0);
          break;
        case 'pard':
          state.inTable = false;
          curAlign = undefined;
          break;
        case 'qc':
          curAlign = 2;
          break;
        case 'qr':
          curAlign = 3;
          break;
        case 'qj':
          curAlign = 4;
          break;
        case 'ql':
          curAlign = 1;
          break;
        case 'tab':
          flushTextRun();
          curSegments.push({ tab: true });
          break;
        case 'page':
          flushTextRun();
          curSegments.push({ pageBreak: true });
          break;
        case 'line':
        case 'par':
          if (state.inTable) {
            emitChar(' ', state);
          } else {
            flushParagraph();
          }
          break;
        case 'trowd':
          flushTextRun();
          if (curSegments.length > 0) {
            flushParagraph();
          }
          state.inTable = true;
          curRowCells = [];
          break;
        case 'intbl':
          state.inTable = true;
          break;
        case 'cell': {
          flushTextRun();
          const plainText = curSegments
            .map((s) => (typeof s === 'string' ? s : 'text' in s ? s.text : ''))
            .join('');
          const firstStyled = curSegments.find(
            (s): s is { text: string; style?: ITextStyle } => typeof s === 'object' && 'text' in s && Boolean(s.style)
          );
          curRowCells.push({
            text: plainText.trim(),
            ...(firstStyled?.style ? { style: firstStyled.style } : {}),
          });
          curSegments = [];
          break;
        }
        case 'row': {
          if (curRowCells.length > 0) {
            pendingTableRows.push(curRowCells);
            curRowCells = [];
          }
          state.inTable = false;
          break;
        }
      }
      continue;
    }

    emitChar(ch, state);
    i++;
  }

  flushHexBytes();
  flushTextRun();
  if (curRowCells.length > 0) {
    pendingTableRows.push(curRowCells);
  }
  flushPendingTable();
  if (curSegments.length > 0 || blocks.length === 0) {
    blocks.push({
      kind: 'paragraph',
      segments: curSegments.length > 0 ? curSegments : [''],
      ...(curAlign ? { paragraphStyle: { horizontalAlign: curAlign } } : {}),
    });
  }

  return buildStructuredDocData({ title, blocks });
}

// ============================================================================
// 2. Word 2003 WordprocessingML XML Parser (`<w:wordDocument>` / `<pkg:package>`)
// ============================================================================

function parseWord2003XmlToDocData(xml: string, title: string): IDocumentData {
  const bodyMatch = xml.match(/<w:body[\s>]([\s\S]*?)<\/w:body>/);
  const bodyXml = bodyMatch ? bodyMatch[1] : xml;

  const blocks: DocBuilderBlockInput[] = [];
  const tagRe = /<\/?w:(p|tbl)(?=[\s/>])[^>]*>/g;
  let depthP = 0;
  let depthTbl = 0;
  let curTag: 'p' | 'tbl' | null = null;
  let startIdx = -1;
  let m: RegExpExecArray | null;
  const topBlocks: Array<{ tag: 'p' | 'tbl'; xml: string }> = [];

  while ((m = tagRe.exec(bodyXml)) !== null) {
    const full = m[0];
    const name = m[1] as 'p' | 'tbl';
    const isClose = full.startsWith('</');
    const isSelf = full.endsWith('/>');
    if (!curTag) {
      if (!isClose) {
        if (isSelf) topBlocks.push({ tag: name, xml: full });
        else {
          curTag = name;
          startIdx = m.index;
          if (name === 'p') depthP = 1;
          else depthTbl = 1;
        }
      }
      continue;
    }
    if (isSelf) continue;
    if (name === 'p') depthP += isClose ? -1 : 1;
    else depthTbl += isClose ? -1 : 1;

    if (curTag === 'p' && depthP === 0) {
      topBlocks.push({ tag: 'p', xml: bodyXml.slice(startIdx, m.index + full.length) });
      curTag = null;
    } else if (curTag === 'tbl' && depthTbl === 0) {
      topBlocks.push({ tag: 'tbl', xml: bodyXml.slice(startIdx, m.index + full.length) });
      curTag = null;
    }
  }

  const parseRunStyle = (rXml: string): ITextStyle | undefined => {
    const rPr = rXml.match(/<w:rPr[\s>][\s\S]*?<\/w:rPr>/)?.[0];
    if (!rPr) return undefined;
    const style: ITextStyle = {};
    let has = false;
    if (/<w:b(?:\s|\/|>)/.test(rPr) && !/<w:b\s[^>]*w:val="(?:0|off|false)"/.test(rPr)) {
      style.bl = 1;
      has = true;
    }
    if (/<w:i(?:\s|\/|>)/.test(rPr) && !/<w:i\s[^>]*w:val="(?:0|off|false)"/.test(rPr)) {
      style.it = 1;
      has = true;
    }
    if (/<w:u(?:\s|\/|>)/.test(rPr) && !/<w:u\s[^>]*w:val="none"/.test(rPr)) {
      style.ul = { s: 1 };
      has = true;
    }
    const sz = rPr.match(/<w:sz\s[^>]*w:val="(\d+)"/);
    if (sz) {
      style.fs = Math.max(6, Number(sz[1]) / 2);
      has = true;
    }
    const col = rPr.match(/<w:color\s[^>]*w:val="([0-9a-fA-F]{6})"/);
    if (col) {
      style.cl = { rgb: `#${col[1].toUpperCase()}` };
      has = true;
    }
    return has ? style : undefined;
  };

  for (const blk of topBlocks) {
    if (blk.tag === 'p') {
      const segments: IDocBuilderParagraphInput['segments'] = [];
      const jc = blk.xml.match(/<w:jc\s[^>]*w:val="([^"]+)"/)?.[1];
      const pStyle: Record<string, unknown> = {};
      if (jc === 'center') pStyle.horizontalAlign = 2;
      else if (jc === 'right') pStyle.horizontalAlign = 3;
      else if (jc === 'both') pStyle.horizontalAlign = 4;

      const pStyleId = blk.xml.match(/<w:pStyle\s[^>]*w:val="([^"]+)"/)?.[1] || '';
      const hdMatch = pStyleId.match(/^(?:Heading|标题)\s*([1-6])$/i);
      if (hdMatch) pStyle.namedStyleType = Number(hdMatch[1]);

      for (const rm of blk.xml.matchAll(/<w:r(?=[\s>])[\s\S]*?<\/w:r>/g)) {
        const rXml = rm[0];
        const ts = parseRunStyle(rXml);
        const inlineRe = /<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/>|<w:br\b([^>]*)\/>/g;
        let im: RegExpExecArray | null;
        while ((im = inlineRe.exec(rXml)) !== null) {
          const tok = im[0];
          if (im[1] !== undefined) {
            const txt = unescapeEntities(im[1]);
            if (txt) {
              segments.push(ts ? { text: txt, style: ts } : txt);
            }
          } else if (tok.startsWith('<w:tab')) {
            segments.push({ tab: true });
          } else if (/w:type="page"/.test(im[2] || '')) {
            segments.push({ pageBreak: true });
          } else {
            segments.push('\n');
          }
        }
      }
      blocks.push({
        kind: 'paragraph',
        segments: segments.length > 0 ? segments : [''],
        ...(Object.keys(pStyle).length > 0 ? { paragraphStyle: pStyle } : {}),
      });
    } else {
      const trList = blk.xml.match(/<w:tr(?=[\s>])[\s\S]*?<\/w:tr>/g) ?? [];
      const rows: IDocBuilderTableCellInput[][] = [];
      const extractXmlRunsText = (fragment: string): string => {
        let buf = '';
        const inlineRe = /<w:t(?=[\s>])[^>]*>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/>|<w:br\b[^>]*\/>/g;
        let im: RegExpExecArray | null;
        while ((im = inlineRe.exec(fragment)) !== null) {
          if (im[1] !== undefined) {
            buf += unescapeEntities(im[1]);
          } else if (im[0].startsWith('<w:tab')) {
            buf += '\t';
          } else {
            buf += '\n';
          }
        }
        return buf;
      };
      for (const trXml of trList) {
        const tcList = trXml.match(/<w:tc(?=[\s>])[\s\S]*?<\/w:tc>/g) ?? [];
        const rowCells: IDocBuilderTableCellInput[] = [];
        for (const tcXml of tcList) {
          const span = Number(
            tcXml.match(/<w:(?:gridSpan|hmerge)\s[^>]*w:val="(\d+)"/)?.[1] ?? 1
          );
          const pMatches = tcXml.match(/<w:p(?:\s[^>]*)?\/>|<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g);
          const cellText =
            pMatches && pMatches.length > 0
              ? pMatches.map((pXml) => extractXmlRunsText(pXml)).join('\n')
              : extractXmlRunsText(tcXml);
          rowCells.push({ text: cellText, colSpan: Math.max(1, span) });
          for (let k = 1; k < span; k++) {
            rowCells.push({ text: '', colSpan: 0, rowSpan: 1 });
          }
        }
        if (rowCells.length > 0) rows.push(rowCells);
      }
      if (rows.length > 0) {
        blocks.push({ kind: 'table', rows });
      }
    }
  }

  return buildStructuredDocData({
    title,
    blocks: blocks.length > 0 ? blocks : [{ segments: [''] }],
  });
}

// ============================================================================
// 3. HTML-Wrapped `.doc` Parser (`<html xmlns:w="urn:schemas-microsoft-com:office:word">`)
// ============================================================================

function parseHtmlDocToDocData(html: string, title: string): IDocumentData {
  const titleMatch = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  const resolvedTitle = titleMatch ? unescapeEntities(titleMatch[1]).trim() || title : title;

  const bodyMatch = html.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
  const cleaned = (bodyMatch ? bodyMatch[1] : html)
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(?:script|style|xml|meta|link)\b[^>]*>[\s\S]*?<\/(?:script|style|xml|meta|link)>/gi, '')
    .replace(/<aside\b[^>]*class=["'][^"']*yudao-doc-comments[^"']*["'][^>]*>[\s\S]*?<\/aside>/gi, '')
    .replace(/<div\b[^>]*class=["'][^"']*yudao-doc-watermark[^"']*["'][^>]*>[\s\S]*?<\/div>/gi, '');

  const blocks: DocBuilderBlockInput[] = [];

  const parseTagInlineStyle = (tag: string, attrs: string, baseStyle?: ITextStyle): ITextStyle | undefined => {
    const style: ITextStyle = baseStyle ? { ...baseStyle } : {};
    if (tag === 'b' || tag === 'strong' || /font-weight\s*:\s*(?:bold|[6-9]00)/i.test(attrs)) {
      style.bl = 1;
    }
    if (tag === 'i' || tag === 'em' || /font-style\s*:\s*italic/i.test(attrs)) {
      style.it = 1;
    }
    if (tag === 'u' || /text-decoration[^;]*underline/i.test(attrs)) {
      style.ul = { s: 1 };
    }
    if (tag === 's' || tag === 'del' || tag === 'strike' || /text-decoration[^;]*line-through/i.test(attrs)) {
      style.st = { s: 1 };
    }
    if (tag === 'sup' || /vertical-align\s*:\s*super/i.test(attrs)) {
      style.va = 3;
    } else if (tag === 'sub' || /vertical-align\s*:\s*sub/i.test(attrs)) {
      style.va = 2;
    }
    const colMatch = attrs.match(/(?:^|;|"|\s)color\s*:\s*(#[0-9a-fA-F]{3,6})/i);
    if (colMatch) {
      style.cl = { rgb: colMatch[1] };
    }
    const fsMatch = attrs.match(/font-size\s*:\s*(\d+(?:\.\d+)?)\s*(pt|px)/i);
    if (fsMatch) {
      const rawN = Number(fsMatch[1]);
      style.fs = fsMatch[2].toLowerCase() === 'px' ? Math.round(rawN * 0.75 * 10) / 10 : rawN;
    }
    return Object.keys(style).length > 0 ? style : undefined;
  };

  const stripTagsWithInlineStyles = (
    fragment: string,
    inheritedStyle?: ITextStyle
  ): IDocBuilderParagraphInput['segments'] => {
    const segs: IDocBuilderParagraphInput['segments'] = [];
    const inlineRe =
      /<(a|sup|sub|b|strong|i|em|u|s|del|strike|span)\b([^>]*)>([\s\S]*?)<\/\1>|<br\s*\/?>|([^<]+)/gi;
    let im: RegExpExecArray | null;
    while ((im = inlineRe.exec(fragment)) !== null) {
      if (im[0].toLowerCase().startsWith('<br')) {
        segs.push(inheritedStyle ? { text: ' ', style: inheritedStyle } : ' ');
        continue;
      }
      if (im[4] !== undefined) {
        const txt = unescapeEntities(im[4]).replace(/\s+/g, ' ');
        if (txt) {
          segs.push(inheritedStyle ? { text: txt, style: inheritedStyle } : txt);
        }
        continue;
      }
      const tag = im[1].toLowerCase();
      const attrs = im[2] || '';
      const innerRaw = im[3] || '';
      const mergedStyle = parseTagInlineStyle(tag, attrs, inheritedStyle);

      if (tag === 'a') {
        const hrefMatch = attrs.match(/\bhref\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i);
        const titleAttrMatch = attrs.match(/\btitle\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
        const rawHref = unescapeEntities(hrefMatch?.[1] ?? hrefMatch?.[2] ?? hrefMatch?.[3] ?? '').trim();
        const rawTip = titleAttrMatch ? unescapeEntities(titleAttrMatch[1] ?? titleAttrMatch[2] ?? '').trim() : undefined;
        const innerSegs = stripTagsWithInlineStyles(innerRaw, mergedStyle).filter(
          (s) => typeof s !== 'string' || s.length > 0
        );
        if (rawHref && innerSegs.length > 0) {
          segs.push({
            hyperlink: {
              url: rawHref,
              ...(rawTip ? { tooltip: rawTip } : {}),
            },
            innerSegments: innerSegs,
          });
          continue;
        }
      }

      if (/<(?:a|sup|sub|b|strong|i|em|u|s|del|strike|span|br)\b/i.test(innerRaw)) {
        const nested = stripTagsWithInlineStyles(innerRaw, mergedStyle).filter(
          (s) => typeof s !== 'string' || s.length > 0
        );
        segs.push(...nested);
      } else {
        const innerTxt = unescapeEntities(innerRaw.replace(/<[^>]+>/g, '')).replace(/\s+/g, ' ');
        if (!innerTxt) continue;
        segs.push(mergedStyle ? { text: innerTxt, style: mergedStyle } : innerTxt);
      }
    }
    return segs.length > 0 ? segs : [''];
  };

  const blockTokenRe =
    /<table\b[^>]*>[\s\S]*?<\/table>|<(h[1-6]|p|div|blockquote|li)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
  let bm: RegExpExecArray | null;
  while ((bm = blockTokenRe.exec(cleaned)) !== null) {
    const full = bm[0];
    if (full.toLowerCase().startsWith('<table')) {
      const trMatches = full.match(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi) ?? [];
      const rows: IDocBuilderTableCellInput[][] = [];
      for (const trHtml of trMatches) {
        const cellMatches = trHtml.match(/<t[dh]\b[^>]*>[\s\S]*?<\/t[dh]>/gi) ?? [];
        const rowCells: IDocBuilderTableCellInput[] = [];
        for (const cellHtml of cellMatches) {
          const openTag = cellHtml.match(/^<t[dh]\b[^>]*>/i)?.[0] || '';
          const colSpan = Math.max(1, Number(openTag.match(/colspan=["']?(\d+)/i)?.[1] ?? 1));
          const isTh = /^<th\b/i.test(openTag);
          const innerPlain = unescapeEntities(
            cellHtml.replace(/^<t[dh]\b[^>]*>/i, '').replace(/<\/t[dh]>$/i, '').replace(/<[^>]+>/g, '')
          ).trim();
          rowCells.push({
            text: innerPlain,
            colSpan,
            ...(isTh ? { style: { bl: 1 } } : {}),
          });
          for (let k = 1; k < colSpan; k++) {
            rowCells.push({ text: '', colSpan: 0, rowSpan: 1 });
          }
        }
        if (rowCells.length > 0) rows.push(rowCells);
      }
      if (rows.length > 0) {
        blocks.push({ kind: 'table', rows });
      }
    } else {
      const tag = bm[1].toLowerCase();
      const attrs = bm[2] || '';
      const inner = bm[3] || '';
      // Avoid double-emitting wrapper divs that contain nested block paragraphs/tables
      if (tag === 'div' && /<(?:p|table|h[1-6])\b/i.test(inner)) {
        continue;
      }
      const pStyle: Record<string, unknown> = {};
      if (/^h([1-6])$/.test(tag)) {
        const lvl = Number(tag[1]);
        pStyle.namedStyleType = lvl;
      }
      if (/text-align\s*:\s*center/i.test(attrs)) pStyle.horizontalAlign = 2;
      else if (/text-align\s*:\s*right/i.test(attrs)) pStyle.horizontalAlign = 3;

      const segs = stripTagsWithInlineStyles(inner);
      if (pStyle.namedStyleType) {
        const hFs = pStyle.namedStyleType === 1 ? 18 : pStyle.namedStyleType === 2 ? 15 : 13;
        for (let k = 0; k < segs.length; k++) {
          const s = segs[k];
          if (typeof s === 'string') {
            segs[k] = { text: s, style: { bl: 1, fs: hFs } };
          } else if ('text' in s) {
            segs[k] = { ...s, style: { bl: 1, fs: hFs, ...(s.style ?? {}) } };
          }
        }
      }
      blocks.push({
        kind: 'paragraph',
        segments: segs,
        ...(Object.keys(pStyle).length > 0 ? { paragraphStyle: pStyle } : {}),
      });
    }
  }

  if (blocks.length === 0) {
    const rawLines = cleaned.trim() ? cleaned.trim().split(/\r?\n/) : [''];
    for (const ln of rawLines) {
      blocks.push({ kind: 'paragraph', segments: stripTagsWithInlineStyles(ln) });
    }
  }

  return buildStructuredDocData({ title: resolvedTitle, blocks });
}

export function importHtmlToDocData(html: string, title = '未命名文档'): IDocumentData {
  return parseHtmlDocToDocData(html, title);
}

// ============================================================================
// 4. OpenDocument Text `.odt` Importer & Exporter (`content.xml` & `styles.xml`)
// ============================================================================

interface IOdtRawStyleRecord {
  name: string;
  family?: string;
  parentName?: string;
  listStyleName?: string;
  outlineLevel?: number;
  textStyle?: ITextStyle;
  explicitBoldOff?: boolean;
  explicitItalicOff?: boolean;
  explicitUnderlineOff?: boolean;
  horizontalAlign?: number;
}

interface IOdtListStyleDef {
  defaultGlyph: DocListGlyphType;
  levels: Record<number, DocListGlyphType>;
}

interface IOdtXmlElement {
  tag: string;
  attrs: string;
  innerXml: string;
  fullXml: string;
}

function normalizeOdtHexColor(raw?: string | null | void): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.trim();
  const m6 = cleaned.match(/^#([0-9a-fA-F]{6})$/);
  if (m6) return `#${m6[1].toUpperCase()}`;
  const m3 = cleaned.match(/^#([0-9a-fA-F]{3})$/);
  if (m3) {
    const h = m3[1];
    return `#${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`.toUpperCase();
  }
  return undefined;
}

function buildOdtUniverListEntry(listId: string, glyphType: DocListGlyphType): Record<string, unknown> {
  const bullets = ['\u2022', '\u25E6', '-'];
  const nestingLevel = Array.from({ length: 9 }, (_, lvl) => ({
    startNumber: glyphType === 'bullet' || glyphType === 'checkbox' ? 0 : 1,
    glyphType: glyphType === 'bullet' || glyphType === 'checkbox' ? undefined : 2,
    glyphSymbol:
      glyphType === 'checkbox'
        ? '\u2610'
        : glyphType === 'bullet'
          ? bullets[lvl % bullets.length]
          : undefined,
    glyphFormat: glyphType === 'bullet' || glyphType === 'checkbox' ? ' %1' : ' %1.',
    hanging: { v: 18 },
    indentStart: { v: (lvl + 1) * 18 },
    paragraphProperties: {},
  }));
  return {
    listType: listId,
    nestingLevel,
  };
}

function scanOdtChildElements(xmlFragment: string): IOdtXmlElement[] {
  const elements: IOdtXmlElement[] = [];
  const tokenRe = /<!--[\s\S]*?-->|<\/?([a-zA-Z0-9_:-]+)(\s[^>]*)?>/g;
  let depth = 0;
  let openTag = '';
  let openAttrs = '';
  let openEnd = 0;
  let openStart = 0;
  let m: RegExpExecArray | null;

  while ((m = tokenRe.exec(xmlFragment)) !== null) {
    const rawTok = m[0];
    if (rawTok.startsWith('<!--')) continue;
    const isClose = rawTok.startsWith('</');
    const isSelf = !isClose && rawTok.endsWith('/>');
    const tagName = m[1] || '';
    const rawAttrs = m[2] || '';

    if (depth === 0) {
      if (isClose) continue;
      if (isSelf) {
        elements.push({
          tag: tagName,
          attrs: rawAttrs.replace(/\/\s*$/, ''),
          innerXml: '',
          fullXml: rawTok,
        });
      } else {
        depth = 1;
        openTag = tagName;
        openAttrs = rawAttrs;
        openStart = m.index;
        openEnd = m.index + rawTok.length;
      }
      continue;
    }

    if (isSelf) continue;
    if (tagName === openTag) {
      depth += isClose ? -1 : 1;
      if (depth === 0) {
        elements.push({
          tag: openTag,
          attrs: openAttrs,
          innerXml: xmlFragment.slice(openEnd, m.index),
          fullXml: xmlFragment.slice(openStart, m.index + rawTok.length),
        });
      }
    }
  }

  return elements;
}

function parseOdtStylesIntoMaps(
  xmlSource: string,
  styleRecords: Map<string, IOdtRawStyleRecord>,
  listStyles: Map<string, IOdtListStyleDef>
): void {
  if (!xmlSource) return;

  for (const sm of xmlSource.matchAll(/<style:style\b([^>]*)(?:\/>|>([\s\S]*?)<\/style:style>)/g)) {
    const attrs = sm[1] || '';
    const inner = sm[2] || '';
    const name = attrs.match(/style:name="([^"]+)"/)?.[1];
    if (!name) continue;

    const family = attrs.match(/style:family="([^"]+)"/)?.[1];
    const parentName = attrs.match(/style:parent-style-name="([^"]+)"/)?.[1];
    const listStyleName = attrs.match(/style:list-style-name="([^"]+)"/)?.[1];
    const rawOutline = attrs.match(/style:default-outline-level="(\d+)"/)?.[1];
    let outlineLevel = rawOutline ? Math.max(1, Math.min(6, Number(rawOutline))) : undefined;
    if (!outlineLevel) {
      const headingNameMatch = name.match(/^Heading(?:_20_|\s*)([1-6])$/i);
      if (headingNameMatch) {
        outlineLevel = Number(headingNameMatch[1]);
      }
    }

    const rec: IOdtRawStyleRecord = {
      name,
      ...(family ? { family } : {}),
      ...(parentName ? { parentName } : {}),
      ...(listStyleName ? { listStyleName } : {}),
      ...(outlineLevel ? { outlineLevel } : {}),
    };

    const tp = inner.match(/<style:text-properties\b([^>]*)\/?>/)?.[1] || '';
    if (tp) {
      const ts: ITextStyle = {};
      let has = false;
      if (
        /fo:font-weight="(?:bold|[6-9]00)"/.test(tp) ||
        /style:font-weight-asian="(?:bold|[6-9]00)"/.test(tp)
      ) {
        ts.bl = 1;
        has = true;
      } else if (/fo:font-weight="normal"/.test(tp)) {
        rec.explicitBoldOff = true;
      }

      if (
        /fo:font-style="(?:italic|oblique)"/.test(tp) ||
        /style:font-style-asian="(?:italic|oblique)"/.test(tp)
      ) {
        ts.it = 1;
        has = true;
      } else if (/fo:font-style="normal"/.test(tp)) {
        rec.explicitItalicOff = true;
      }

      if (
        /style:text-underline-style="(?!none)[^"]+"/.test(tp) ||
        /style:text-underline-type="(?!none)[^"]+"/.test(tp)
      ) {
        ts.ul = { s: 1 };
        has = true;
      } else if (/style:text-underline-style="none"/.test(tp)) {
        rec.explicitUnderlineOff = true;
      }

      if (
        /style:text-line-through-style="(?!none)[^"]+"/.test(tp) ||
        /style:text-line-through-type="(?!none)[^"]+"/.test(tp)
      ) {
        ts.st = { s: 1 };
        has = true;
      }

      const fsMatch = tp.match(/fo:font-size="(\d+(?:\.\d+)?)(pt|px)"/i);
      if (fsMatch) {
        const rawVal = Number(fsMatch[1]);
        ts.fs = fsMatch[2].toLowerCase() === 'px' ? Math.round(rawVal * 0.75 * 10) / 10 : rawVal;
        has = true;
      }

      const colRaw = tp.match(/fo:color="([^"]+)"/)?.[1];
      const colHex = normalizeOdtHexColor(colRaw);
      if (colHex) {
        ts.cl = { rgb: colHex };
        has = true;
      }

      const bgRaw = tp.match(/fo:background-color="([^"]+)"/)?.[1];
      const bgHex = normalizeOdtHexColor(bgRaw);
      if (bgHex) {
        ts.bg = { rgb: bgHex };
        has = true;
      }

      if (has) {
        rec.textStyle = ts;
      }
    }

    const pp = inner.match(/<style:paragraph-properties\b([^>]*)\/?>/)?.[1] || '';
    if (pp) {
      const ta = pp.match(/fo:text-align="([^"]+)"/)?.[1];
      if (ta === 'center') rec.horizontalAlign = 2;
      else if (ta === 'end' || ta === 'right') rec.horizontalAlign = 3;
      else if (ta === 'justify') rec.horizontalAlign = 4;
      else if (ta === 'start' || ta === 'left') rec.horizontalAlign = 1;
    }

    styleRecords.set(name, rec);
  }

  for (const lm of xmlSource.matchAll(/<text:list-style\b([^>]*)>([\s\S]*?)<\/text:list-style>/g)) {
    const lAttrs = lm[1] || '';
    const lInner = lm[2] || '';
    const lName = lAttrs.match(/style:name="([^"]+)"/)?.[1];
    if (!lName) continue;

    const levels: Record<number, DocListGlyphType> = {};
    let defaultGlyph: DocListGlyphType | undefined;

    for (const numLvl of lInner.matchAll(/<text:list-level-style-number\b([^>]*)\/?>/g)) {
      const na = numLvl[1] || '';
      const rawLvl = Math.max(0, Math.min(8, Number(na.match(/text:level="(\d+)"/)?.[1] ?? 1) - 1));
      const numFmt = na.match(/style:num-format="([^"]+)"/)?.[1] || '1';
      const glyph: DocListGlyphType =
        numFmt === 'a' || numFmt === 'A'
          ? 'lowerLetter'
          : numFmt === 'i' || numFmt === 'I'
            ? 'upperRoman'
            : numFmt === '一'
              ? 'chineseCounting'
              : 'decimal';
      levels[rawLvl] = glyph;
      if (!defaultGlyph) defaultGlyph = glyph;
    }

    for (const bulLvl of lInner.matchAll(/<text:list-level-style-bullet\b([^>]*)\/?>/g)) {
      const ba = bulLvl[1] || '';
      const rawLvl = Math.max(0, Math.min(8, Number(ba.match(/text:level="(\d+)"/)?.[1] ?? 1) - 1));
      const bChar = ba.match(/text:bullet-char="([^"]+)"/)?.[1] || '';
      const glyph: DocListGlyphType =
        bChar === '\u2610' || bChar === '\u2611' ? 'checkbox' : 'bullet';
      levels[rawLvl] = glyph;
      if (!defaultGlyph) defaultGlyph = glyph;
    }

    if (!defaultGlyph) {
      defaultGlyph = /order|decimal|num/i.test(lName) ? 'decimal' : 'bullet';
    }
    listStyles.set(lName, { defaultGlyph, levels });
  }
}

function mergeOdtTextStyle(
  base: ITextStyle | undefined,
  override: ITextStyle | undefined,
  rec?: IOdtRawStyleRecord
): ITextStyle | undefined {
  if (!base && !override) return undefined;
  const merged: ITextStyle = {
    ...(base ? { ...base } : {}),
    ...(override ? { ...override } : {}),
  };
  if (rec?.explicitBoldOff) delete merged.bl;
  if (rec?.explicitItalicOff) delete merged.it;
  if (rec?.explicitUnderlineOff) delete merged.ul;
  return Object.keys(merged).length > 0 ? merged : undefined;
}

function parseOdtZipBytesToDocData(
  bytes: Uint8Array,
  explicitTitle?: string,
  docId?: string
): IDocumentData {
  const entries = extractZipEntriesSync(bytes);
  const dec = new TextDecoder();

  let metaTitle = '';
  const metaBytes = entries.get('meta.xml');
  if (metaBytes) {
    const metaXml = dec.decode(metaBytes);
    const titleMatch = metaXml.match(/<dc:title\b[^>]*>([\s\S]*?)<\/dc:title>/);
    if (titleMatch) {
      metaTitle = unescapeEntities(titleMatch[1]).trim();
    }
  }
  const resolvedTitle = explicitTitle || metaTitle || 'Imported Document';

  const contentBytes = entries.get('content.xml');
  if (!contentBytes) {
    return buildStructuredDocData({
      ...(docId ? { id: docId } : {}),
      title: resolvedTitle,
      paragraphs: [{ segments: [''] }],
    });
  }

  const stylesBytes = entries.get('styles.xml');
  const stylesXml = stylesBytes ? dec.decode(stylesBytes) : '';
  const contentXml = dec.decode(contentBytes);

  const styleRecords = new Map<string, IOdtRawStyleRecord>();
  const listStyles = new Map<string, IOdtListStyleDef>();
  parseOdtStylesIntoMaps(stylesXml, styleRecords, listStyles);
  parseOdtStylesIntoMaps(contentXml, styleRecords, listStyles);

  const resolvedStyleCache = new Map<
    string,
    {
      textStyle?: ITextStyle;
      horizontalAlign?: number;
      outlineLevel?: number;
      listStyleName?: string;
    }
  >();

  const resolveOdtStyle = (
    styleName?: string,
    visited = new Set<string>()
  ): {
    textStyle?: ITextStyle;
    horizontalAlign?: number;
    outlineLevel?: number;
    listStyleName?: string;
  } => {
    if (!styleName) return {};
    if (resolvedStyleCache.has(styleName)) return resolvedStyleCache.get(styleName)!;
    const rec = styleRecords.get(styleName);
    if (!rec) {
      const headingFallback = styleName.match(/^Heading(?:_20_|\s*)([1-6])$/i);
      const fallback = headingFallback ? { outlineLevel: Number(headingFallback[1]) } : {};
      resolvedStyleCache.set(styleName, fallback);
      return fallback;
    }
    if (visited.has(styleName)) {
      return {
        textStyle: rec.textStyle,
        horizontalAlign: rec.horizontalAlign,
        outlineLevel: rec.outlineLevel,
        listStyleName: rec.listStyleName,
      };
    }
    visited.add(styleName);
    const parentResolved = rec.parentName ? resolveOdtStyle(rec.parentName, visited) : {};
    const out = {
      textStyle: mergeOdtTextStyle(parentResolved.textStyle, rec.textStyle, rec),
      horizontalAlign: rec.horizontalAlign ?? parentResolved.horizontalAlign,
      outlineLevel: rec.outlineLevel ?? parentResolved.outlineLevel,
      listStyleName: rec.listStyleName ?? parentResolved.listStyleName,
    };
    resolvedStyleCache.set(styleName, out);
    return out;
  };

  const resolveListGlyph = (styleName: string | undefined, level: number): DocListGlyphType => {
    const clampedLvl = Math.max(0, Math.min(8, level));
    if (styleName) {
      const direct = listStyles.get(styleName);
      if (direct) {
        return direct.levels[clampedLvl] ?? direct.defaultGlyph;
      }
      const viaParaStyle = resolveOdtStyle(styleName).listStyleName;
      if (viaParaStyle && listStyles.has(viaParaStyle)) {
        const ls = listStyles.get(viaParaStyle)!;
        return ls.levels[clampedLvl] ?? ls.defaultGlyph;
      }
      if (/order|decimal|num/i.test(styleName)) return 'decimal';
      if (/alpha|letter/i.test(styleName)) return 'lowerLetter';
      if (/roman/i.test(styleName)) return 'upperRoman';
    }
    return 'bullet';
  };

  const parseOdtInlineRuns = (
    pInner: string,
    inheritedStyle?: ITextStyle
  ): IDocBuilderParagraphInput['segments'] => {
    const segs: IDocBuilderParagraphInput['segments'] = [];
    const tokenRe = /<!--[\s\S]*?-->|<\/?([a-zA-Z0-9_:-]+)(\s[^>]*)?>|([^<]+)/g;
    let m: RegExpExecArray | null;

    while ((m = tokenRe.exec(pInner)) !== null) {
      const full = m[0];
      if (full.startsWith('<!--')) continue;
      if (m[3] !== undefined) {
        const txt = unescapeEntities(m[3]);
        if (txt) {
          segs.push(inheritedStyle ? { text: txt, style: inheritedStyle } : txt);
        }
        continue;
      }

      const isClose = full.startsWith('</');
      if (isClose) continue;
      const isSelf = full.endsWith('/>');
      const tag = m[1] || '';
      const attrs = (m[2] || '').replace(/\/\s*$/, '');

      if (tag === 'text:tab') {
        segs.push({ tab: true });
        continue;
      }
      if (tag === 'text:line-break') {
        segs.push(' ');
        continue;
      }
      if (tag === 'text:soft-page-break' || tag === 'soft-page-break') {
        segs.push({ pageBreak: true });
        continue;
      }
      if (tag === 'text:s') {
        const count = Math.max(1, Number(attrs.match(/text:c="(\d+)"/)?.[1] ?? 1));
        const spaces = ' '.repeat(count);
        segs.push(inheritedStyle ? { text: spaces, style: inheritedStyle } : spaces);
        continue;
      }

      if (!isSelf && (tag === 'text:span' || tag === 'text:a')) {
        // Scan balanced closing tag for nested `<text:span>` / `<text:a>`
        let nestedDepth = 1;
        const innerStart = m.index + full.length;
        let innerEnd = pInner.length;
        while (nestedDepth > 0 && (m = tokenRe.exec(pInner)) !== null) {
          const subRaw = m[0];
          if (subRaw.startsWith('<!--') || m[3] !== undefined) continue;
          const subClose = subRaw.startsWith('</');
          const subSelf = !subClose && subRaw.endsWith('/>');
          const subTag = m[1] || '';
          if (!subSelf && subTag === tag) {
            nestedDepth += subClose ? -1 : 1;
            if (nestedDepth === 0) {
              innerEnd = m.index;
              break;
            }
          }
        }

        const innerSlice = pInner.slice(innerStart, innerEnd);
        const sName = attrs.match(/text:style-name="([^"]+)"/)?.[1];
        const spanResolved = resolveOdtStyle(sName);
        const spanRec = sName ? styleRecords.get(sName) : undefined;
        const nextStyle = mergeOdtTextStyle(inheritedStyle, spanResolved.textStyle, spanRec);

        if (tag === 'text:a') {
          const href = unescapeEntities(attrs.match(/xlink:href="([^"]*)"/)?.[1] ?? '').trim();
          const innerSegs = parseOdtInlineRuns(innerSlice, nextStyle).filter(
            (s) => typeof s !== 'string' || s.length > 0
          );
          if (href && innerSegs.length > 0) {
            segs.push({
              hyperlink: { url: href },
              innerSegments: innerSegs,
            });
            continue;
          }
        }

        const nestedSegs = parseOdtInlineRuns(innerSlice, nextStyle).filter(
          (s) => typeof s !== 'string' || s.length > 0
        );
        segs.push(...nestedSegs);
      }
    }

    return segs.length > 0 ? segs : [''];
  };

  const buildParagraphBlockFromEl = (
    el: IOdtXmlElement,
    bulletCtx?: { listId: string; glyphType: DocListGlyphType; level: number }
  ): IDocBuilderParagraphInput => {
    const styleName = el.attrs.match(/text:style-name="([^"]+)"/)?.[1];
    const resolved = resolveOdtStyle(styleName);
    const pStyle: Record<string, unknown> = {};
    if (resolved.horizontalAlign) {
      pStyle.horizontalAlign = resolved.horizontalAlign;
    }

    let baseTs = resolved.textStyle;
    if (el.tag === 'text:h') {
      const explicitLvl = el.attrs.match(/text:outline-level="(\d+)"/)?.[1];
      const lvl = Math.max(
        1,
        Math.min(6, Number(explicitLvl ?? resolved.outlineLevel ?? 1) || 1)
      );
      pStyle.namedStyleType = lvl;
      const hFs = lvl === 1 ? 18 : lvl === 2 ? 15 : lvl === 3 ? 14 : 13;
      baseTs = { bl: 1, fs: hFs, ...(baseTs ?? {}) };
    } else if (resolved.outlineLevel && resolved.outlineLevel >= 1 && resolved.outlineLevel <= 6) {
      const lvl = resolved.outlineLevel;
      pStyle.namedStyleType = lvl;
      const hFs = lvl === 1 ? 18 : lvl === 2 ? 15 : lvl === 3 ? 14 : 13;
      baseTs = { bl: 1, fs: hFs, ...(baseTs ?? {}) };
    }

    let bulletProp: IParagraph['bullet'] | undefined;
    if (bulletCtx) {
      bulletProp = {
        listId: bulletCtx.listId,
        listType: bulletCtx.glyphType,
        nestingLevel: bulletCtx.level,
        textStyle: {},
      };
      pStyle.indentStart = { v: (bulletCtx.level + 1) * 18 };
    }

    return {
      kind: 'paragraph',
      segments: parseOdtInlineRuns(el.innerXml, baseTs),
      ...(Object.keys(pStyle).length > 0 ? { paragraphStyle: pStyle } : {}),
      ...(bulletProp ? { bullet: bulletProp } : {}),
    };
  };

  const importedLists: Record<
    string,
    { glyphType: DocListGlyphType; levels: Record<number, DocListGlyphType> }
  > = {};
  let listCounter = 0;

  const collectListParagraphs = (
    listEl: IOdtXmlElement,
    listId: string,
    inheritedStyleName: string | undefined,
    level: number,
    target: IDocBuilderParagraphInput[]
  ) => {
    const ownStyleName =
      listEl.attrs.match(/text:style-name="([^"]+)"/)?.[1] || inheritedStyleName;
    const glyphType = resolveListGlyph(ownStyleName, level);
    if (!importedLists[listId]) {
      importedLists[listId] = { glyphType, levels: { [level]: glyphType } };
    } else {
      importedLists[listId].levels[level] = glyphType;
    }

    for (const itemEl of scanOdtChildElements(listEl.innerXml)) {
      if (itemEl.tag !== 'text:list-item' && itemEl.tag !== 'text:list-header') continue;
      for (const childEl of scanOdtChildElements(itemEl.innerXml)) {
        if (childEl.tag === 'text:p' || childEl.tag === 'text:h') {
          target.push(
            buildParagraphBlockFromEl(childEl, {
              listId,
              glyphType,
              level,
            })
          );
        } else if (childEl.tag === 'text:list') {
          collectListParagraphs(
            childEl,
            listId,
            ownStyleName,
            Math.min(8, level + 1),
            target
          );
        }
      }
    }
  };

  const extractPlainTextFromSegments = (segs: IDocBuilderParagraphInput['segments']): string =>
    segs
      .map((s) => {
        if (typeof s === 'string') return s;
        if ('text' in s) return s.text;
        if ('tab' in s && s.tab) return '\t';
        if ('hyperlink' in s && Array.isArray(s.innerSegments)) {
          return extractPlainTextFromSegments(s.innerSegments);
        }
        return '';
      })
      .join('');

  const parseTableBlockFromEl = (tblEl: IOdtXmlElement): DocBuilderBlockInput | null => {
    const tblName = tblEl.attrs.match(/table:name="([^"]+)"/)?.[1];
    const rowElements: Array<{ el: IOdtXmlElement; isHeader: boolean }> = [];
    for (const child of scanOdtChildElements(tblEl.innerXml)) {
      if (child.tag === 'table:table-header-rows') {
        for (const hr of scanOdtChildElements(child.innerXml)) {
          if (hr.tag === 'table:table-row') {
            rowElements.push({ el: hr, isHeader: true });
          }
        }
      } else if (child.tag === 'table:table-row') {
        rowElements.push({ el: child, isHeader: false });
      }
    }

    const rows: IDocBuilderTableCellInput[][] = [];
    let headerRowCount = 0;

    for (const { el: rEl, isHeader } of rowElements) {
      const rowRepeat = Math.max(
        1,
        Math.min(32, Number(rEl.attrs.match(/table:number-rows-repeated="(\d+)"/)?.[1] ?? 1))
      );
      const cellChildren = scanOdtChildElements(rEl.innerXml);
      const rowCells: IDocBuilderTableCellInput[] = [];

      for (const cEl of cellChildren) {
        if (cEl.tag === 'table:covered-table-cell') {
          const covRepeat = Math.max(
            1,
            Math.min(32, Number(cEl.attrs.match(/table:number-columns-repeated="(\d+)"/)?.[1] ?? 1))
          );
          for (let r = 0; r < covRepeat; r++) {
            rowCells.push({ text: '', colSpan: 0, rowSpan: 1 });
          }
          continue;
        }
        if (cEl.tag !== 'table:table-cell') continue;

        const colSpan = Math.max(
          1,
          Number(cEl.attrs.match(/table:number-columns-spanned="(\d+)"/)?.[1] ?? 1)
        );
        const rowSpan = Math.max(
          1,
          Number(cEl.attrs.match(/table:number-rows-spanned="(\d+)"/)?.[1] ?? 1)
        );
        const colRepeat = Math.max(
          1,
          Math.min(32, Number(cEl.attrs.match(/table:number-columns-repeated="(\d+)"/)?.[1] ?? 1))
        );

        const cellParas: IDocBuilderParagraphInput[] = [];
        for (const cpEl of scanOdtChildElements(cEl.innerXml)) {
          if (cpEl.tag === 'text:p' || cpEl.tag === 'text:h') {
            cellParas.push(buildParagraphBlockFromEl(cpEl));
          } else if (cpEl.tag === 'text:list') {
            const cellListId = `odt_list_${++listCounter}`;
            collectListParagraphs(cpEl, cellListId, undefined, 0, cellParas);
          }
        }

        const plainText =
          cellParas.length > 0
            ? cellParas.map((cp) => extractPlainTextFromSegments(cp.segments)).join('\n')
            : unescapeEntities(cEl.innerXml.replace(/<[^>]+>/g, '')).trim();

        const effectiveRepeat = plainText.length === 0 && colRepeat > 16 ? 1 : colRepeat;
        for (let rep = 0; rep < effectiveRepeat; rep++) {
          rowCells.push({
            text: plainText,
            colSpan,
            rowSpan,
            ...(cellParas.length > 0 ? { paragraphs: cellParas } : {}),
          });
          for (let k = 1; k < colSpan; k++) {
            rowCells.push({ text: '', colSpan: 0, rowSpan: 1 });
          }
        }
      }

      if (rowCells.length > 0) {
        const hasAnyText = rowCells.some((c) => c.text.length > 0);
        const effRowRepeat = !hasAnyText && rowRepeat > 4 ? 1 : rowRepeat;
        for (let rr = 0; rr < effRowRepeat; rr++) {
          rows.push(rowCells.map((c) => ({ ...c })));
          if (isHeader) headerRowCount++;
        }
      }
    }

    if (rows.length === 0) return null;
    return {
      kind: 'table',
      ...(tblName ? { tableId: tblName } : {}),
      ...(headerRowCount > 0 ? { repeatHeaderRow: true, headerRowCount } : {}),
      rows,
    };
  };

  const officeTextMatch = contentXml.match(/<office:text\b[^>]*>([\s\S]*?)<\/office:text>/);
  const bodyXml = officeTextMatch ? officeTextMatch[1] : contentXml;

  const blocks: DocBuilderBlockInput[] = [];
  const walkBodyElements = (fragment: string) => {
    for (const el of scanOdtChildElements(fragment)) {
      if (el.tag === 'text:p' || el.tag === 'text:h') {
        blocks.push(buildParagraphBlockFromEl(el));
      } else if (el.tag === 'text:list') {
        const listId = `odt_list_${++listCounter}`;
        const listParas: IDocBuilderParagraphInput[] = [];
        collectListParagraphs(el, listId, undefined, 0, listParas);
        for (const lp of listParas) {
          blocks.push(lp);
        }
      } else if (el.tag === 'table:table') {
        const tblBlk = parseTableBlockFromEl(el);
        if (tblBlk) blocks.push(tblBlk);
      } else if (el.tag === 'text:section') {
        walkBodyElements(el.innerXml);
      }
    }
  };
  walkBodyElements(bodyXml);

  const docData = buildStructuredDocData({
    ...(docId ? { id: docId } : {}),
    title: resolvedTitle,
    blocks: blocks.length > 0 ? blocks : [{ segments: [''] }],
  });

  const listIds = Object.keys(importedLists);
  if (listIds.length > 0) {
    const listsTable: Record<string, any> = { ...(docData.lists ?? {}) };
    for (const lid of listIds) {
      listsTable[lid] = buildOdtUniverListEntry(lid, importedLists[lid].glyphType);
    }
    docData.lists = listsTable;

    const meta = readDocTemplateMetadataFromSnapshot(docData);
    writeDocTemplateMetadataToSnapshot(docData, {
      ...meta,
      listDefinitions: {
        ...(meta.listDefinitions ?? {}),
        ...importedLists,
      },
    });
  }

  return docData;
}

/**
 * Unpacks an OpenDocument Text (`.odt`) ZIP archive (`content.xml`, `styles.xml`, `meta.xml`)
 * and parses `<text:h>` headings (levels 1–6), `<text:p>` paragraphs, styled `<text:span>` runs,
 * `<table:table>` tables, and `<text:list>` lists into a Univer `IDocumentData` snapshot.
 */
export function importOdtBytes(bytes: Uint8Array, docId?: string): IDocumentData {
  if (!bytes || bytes.length === 0) {
    return buildStructuredDocData({
      ...(docId ? { id: docId } : {}),
      title: 'Imported Document',
      paragraphs: [{ segments: [''] }],
    });
  }
  return parseOdtZipBytesToDocData(bytes, undefined, docId);
}

// ============================================================================
// 5. Binary OLE2 `.doc` (`0xD0 0xCF 0x11 0xE0`) FIB / WordDocument Text Extractor
// ============================================================================

const CP1252_EXTRA: Record<number, number> = {
  0x80: 0x20ac,
  0x82: 0x201a,
  0x83: 0x0192,
  0x84: 0x201e,
  0x85: 0x2026,
  0x86: 0x2020,
  0x87: 0x2021,
  0x88: 0x02c6,
  0x89: 0x2030,
  0x8a: 0x0160,
  0x8b: 0x2039,
  0x8c: 0x0152,
  0x8e: 0x017d,
  0x91: 0x2018,
  0x92: 0x2019,
  0x93: 0x201c,
  0x94: 0x201d,
  0x95: 0x2022,
  0x96: 0x2013,
  0x97: 0x2014,
  0x98: 0x02dc,
  0x99: 0x2122,
  0x9a: 0x0161,
  0x9b: 0x203a,
  0x9c: 0x0153,
  0x9e: 0x017e,
  0x9f: 0x0178,
};

function decodeCp1252Bytes(slice: Uint8Array): string {
  let out = '';
  for (let i = 0; i < slice.length; i++) {
    const b = slice[i];
    if (b === 0x0d || b === 0x0a || b === 0x09 || b === 0x07 || b === 0x0c) {
      out += String.fromCharCode(b);
    } else if (b >= 0x20 && b <= 0x7e) {
      out += String.fromCharCode(b);
    } else if (b >= 0xa0) {
      out += String.fromCharCode(b);
    } else if (CP1252_EXTRA[b]) {
      out += String.fromCharCode(CP1252_EXTRA[b]);
    }
  }
  return out;
}

function extractOle2WordDocumentStream(bytes: Uint8Array): Uint8Array | null {
  if (bytes.length < 512) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(30, true);
  if (sectorShift < 7 || sectorShift > 16) return null;
  const sectorSize = 1 << sectorShift;
  const firstDirSec = view.getUint32(48, true);

  const sectorOffset = (secId: number): number => 512 + secId * sectorSize;

  // Read DIFAT[0..108] from header offset 76
  const fatSectors: number[] = [];
  for (let i = 0; i < 109 && 76 + i * 4 + 4 <= 512; i++) {
    const sec = view.getUint32(76 + i * 4, true);
    if (sec < 0xfffffffa) fatSectors.push(sec);
  }

  const readNextSec = (secId: number): number => {
    const entriesPerSec = sectorSize >>> 2;
    const fatIdx = Math.floor(secId / entriesPerSec);
    const inSecIdx = secId % entriesPerSec;
    const fatSec = fatSectors[fatIdx];
    if (fatSec === undefined) return 0xfffffffe;
    const off = sectorOffset(fatSec) + inSecIdx * 4;
    if (off + 4 > bytes.length) return 0xfffffffe;
    return view.getUint32(off, true);
  };

  const readChain = (startSec: number, maxBytes?: number): Uint8Array => {
    const chunks: Uint8Array[] = [];
    let total = 0;
    let cur = startSec;
    let guard = 0;
    while (cur < 0xfffffffa && guard++ < 65536) {
      const off = sectorOffset(cur);
      if (off < 0 || off >= bytes.length) break;
      const slice = bytes.subarray(off, Math.min(bytes.length, off + sectorSize));
      chunks.push(slice);
      total += slice.length;
      if (maxBytes && total >= maxBytes) break;
      cur = readNextSec(cur);
    }
    const merged = new Uint8Array(maxBytes ? Math.min(total, maxBytes) : total);
    let p = 0;
    for (const c of chunks) {
      const take = Math.min(c.length, merged.length - p);
      if (take <= 0) break;
      merged.set(c.subarray(0, take), p);
      p += take;
    }
    return merged;
  };

  if (firstDirSec >= 0xfffffffa) return null;
  const dirBytes = readChain(firstDirSec);
  const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);

  for (let off = 0; off + 128 <= dirBytes.length; off += 128) {
    const nameByteLen = dirView.getUint16(off + 64, true);
    if (nameByteLen < 2 || nameByteLen > 64) continue;
    let entryName = '';
    for (let k = 0; k + 2 < nameByteLen; k += 2) {
      entryName += String.fromCharCode(dirView.getUint16(off + k, true));
    }
    if (entryName === 'WordDocument') {
      const startSec = dirView.getUint32(off + 116, true);
      const streamSize = dirView.getUint32(off + 120, true);
      if (startSec < 0xfffffffa && streamSize > 0) {
        return readChain(startSec, streamSize);
      }
    }
  }

  return null;
}

function extractReadableTextFromWordBinaryStream(wordStream: Uint8Array): string {
  const view = new DataView(wordStream.buffer, wordStream.byteOffset, wordStream.byteLength);

  // Check standard Word 97-2003 FIB (`wIdent === 0xA5EC` or `0xA5DC`)
  if (wordStream.length >= 0x60) {
    const wIdent = view.getUint16(0, true);
    if (wIdent === 0xa5ec || wIdent === 0xa5dc) {
      const flags = view.getUint16(0x0a, true);
      const fcMin = view.getUint32(0x18, true);
      const fcMac = view.getUint32(0x1c, true);
      const ccpText = wordStream.length >= 0x50 ? view.getUint32(0x4c, true) : 0;

      if (fcMin > 0 && fcMin < wordStream.length) {
        const endOff =
          fcMac > fcMin && fcMac <= wordStream.length
            ? fcMac
            : ccpText > 0
              ? Math.min(wordStream.length, fcMin + ccpText * 2)
              : wordStream.length;
        const textRegion = wordStream.subarray(fcMin, endOff);

        // Detect UTF-16LE vs CP1252 inside `[fcMin, endOff)`:
        // UTF-16LE either has CJK pairs or ASCII interleaved with `0x00` high bytes
        let zeroOddCount = 0;
        let pairCount = Math.floor(textRegion.length / 2);
        for (let k = 0; k < pairCount; k++) {
          if (textRegion[k * 2 + 1] === 0) zeroOddCount++;
        }
        const isUtf16Le =
          (flags & 0x1000) !== 0 ||
          (pairCount >= 2 && (zeroOddCount / pairCount > 0.35 || (ccpText > 0 && textRegion.length === ccpText * 2)));

        if (isUtf16Le && textRegion.length >= 2) {
          const decoded = new TextDecoder('utf-16le').decode(
            textRegion.subarray(0, textRegion.length - (textRegion.length % 2))
          );
          if (decoded.trim()) return decoded;
        }
        const cp = decodeCp1252Bytes(textRegion);
        if (cp.trim()) return cp;
      }
    }
  }

  // Fallback scanner for compact/synthetic OLE2 `.doc` streams:
  // 1) Look for UTF-16LE runs (ASCII+0x00 or CJK range `0x4E00..0x9FFF`)
  let bestUtf16 = '';
  let curUtf16 = '';
  for (let off = 0; off + 1 < wordStream.length; off += 2) {
    const code = wordStream[off] | (wordStream[off + 1] << 8);
    const isReadable =
      code === 0x0d ||
      code === 0x0a ||
      code === 0x09 ||
      (code >= 0x20 && code <= 0x7e) ||
      (code >= 0x3000 && code <= 0x303f) ||
      (code >= 0x4e00 && code <= 0x9fff) ||
      (code >= 0xff00 && code <= 0xffef);
    if (isReadable) {
      curUtf16 += String.fromCharCode(code);
    } else {
      if (curUtf16.trim().length > bestUtf16.trim().length) {
        bestUtf16 = curUtf16;
      }
      curUtf16 = '';
    }
  }
  if (curUtf16.trim().length > bestUtf16.trim().length) {
    bestUtf16 = curUtf16;
  }

  // 2) Look for CP1252/ASCII printable runs (`>= 4` chars)
  const asciiRuns: string[] = [];
  let curAscii = '';
  for (let i = 0; i < wordStream.length; i++) {
    const b = wordStream[i];
    if (b === 0x0d || b === 0x0a || b === 0x09 || (b >= 0x20 && b <= 0x7e) || b >= 0xa0) {
      curAscii +=
        b >= 0x80 && CP1252_EXTRA[b] ? String.fromCharCode(CP1252_EXTRA[b]) : String.fromCharCode(b);
    } else {
      if (curAscii.trim().length >= 4 && curAscii.trim() !== 'WordDocument' && curAscii.trim() !== 'Root Entry') {
        asciiRuns.push(curAscii.trim());
      }
      curAscii = '';
    }
  }
  if (curAscii.trim().length >= 4 && curAscii.trim() !== 'WordDocument' && curAscii.trim() !== 'Root Entry') {
    asciiRuns.push(curAscii.trim());
  }
  const joinedAscii = asciiRuns.join('\n');

  // Prefer UTF-16LE when it contains CJK or longer coherent content
  if (/[\u4e00-\u9fff]/.test(bestUtf16) || bestUtf16.trim().length >= joinedAscii.trim().length) {
    if (bestUtf16.trim().length >= 2) return bestUtf16.trim();
  }
  return joinedAscii;
}

function parseBinaryOle2DocToDocData(bytes: Uint8Array, title: string): IDocumentData {
  const wordStream = extractOle2WordDocumentStream(bytes);
  const rawPayload = wordStream ?? (bytes.length > 512 ? bytes.subarray(512) : bytes);
  const extracted = extractReadableTextFromWordBinaryStream(rawPayload);

  const lines = extracted
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .split('\n')
    .map((ln) => ln.replace(/[\u0000-\u0006\u0008\u000B\u000E-\u001F]/g, '').trim())
    .filter((ln, idx, arr) => ln.length > 0 || arr.length === 1);

  const blocks: DocBuilderBlockInput[] = [];
  let pendingRowCells: string[][] = [];

  for (const ln of lines) {
    if (ln.includes('\x07')) {
      const cells = ln.split('\x07').filter((_, i, a) => i < a.length - 1);
      if (cells.length > 0) {
        pendingRowCells.push(cells);
      }
    } else {
      if (pendingRowCells.length > 0) {
        blocks.push({ kind: 'table', rows: pendingRowCells });
        pendingRowCells = [];
      }
      blocks.push({ kind: 'paragraph', segments: [ln] });
    }
  }
  if (pendingRowCells.length > 0) {
    blocks.push({ kind: 'table', rows: pendingRowCells });
  }

  return buildStructuredDocData({
    title,
    blocks: blocks.length > 0 ? blocks : [{ segments: [''] }],
  });
}

// ============================================================================
// Public Unified Auto-Detecting Legacy Importer (`importLegacyDocBytes`)
// ============================================================================

/**
 * Synchronously auto-detects and parses legacy/open office formats into Univer `IDocumentData`:
 * 1) RTF (`{\rtf1...` with `\par`, `\b`, `\i`, `\ul`, `\fsN`, `\uN?`, `\'xx`, `\trowd...\cell...\row`)
 * 2) Word 2003 WordprocessingML XML (`<?mso-application progid="Word.Document"?>` / `<w:wordDocument>`)
 * 3) HTML-wrapped `.doc` (`<html xmlns:w="urn:schemas-microsoft-com:office:word">`)
 * 4) OpenDocument Text `.odt` (`content.xml` inside ZIP `<text:h>`, `<text:p>`, `<table:table>`)
 * 5) Binary OLE2 `.doc` (`0xD0 0xCF 0x11 0xE0` FIB/WordDocument UTF-16LE & CP1252 text extraction)
 */
export function importLegacyDocBytes(
  bytes: Uint8Array,
  title = 'Imported Document'
): IDocumentData {
  if (!bytes || bytes.length === 0) {
    return buildStructuredDocData({ title, paragraphs: [{ segments: [''] }] });
  }

  // 1. Check binary OLE2 CFB magic (`D0 CF 11 E0 A1 B1 1A E1`)
  if (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0
  ) {
    return parseBinaryOle2DocToDocData(bytes, title);
  }

  // 2. Check ZIP magic (`50 4B 03 04`) -> OpenDocument Text `.odt`
  if (
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  ) {
    return parseOdtZipBytesToDocData(bytes, title);
  }

  // Decode text header (handling UTF-8 BOM or UTF-16LE BOM)
  let text: string;
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    text = new TextDecoder('utf-16le').decode(bytes.subarray(2));
  } else if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    text = new TextDecoder('utf-8').decode(bytes.subarray(3));
  } else {
    text = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
  }

  const trimmedStart = text.trimStart();

  // 3. Check RTF (`{\rtf`)
  if (trimmedStart.startsWith('{\\rtf')) {
    return parseRtfStringToDocData(trimmedStart, title);
  }

  // 4. Check Word 2003 WordprocessingML XML (`Word.Document` / `<w:wordDocument` / `<pkg:package`)
  if (
    /progid="Word\.Document"/i.test(trimmedStart.slice(0, 600)) ||
    /<w:wordDocument[\s>]/i.test(trimmedStart.slice(0, 1200)) ||
    /<pkg:package[\s>]/i.test(trimmedStart.slice(0, 1200))
  ) {
    return parseWord2003XmlToDocData(trimmedStart, title);
  }

  // 5. Check HTML-wrapped `.doc` (`<html` / `<!DOCTYPE html` / `urn:schemas-microsoft-com:office:word`)
  if (
    /^<!doctype\s+html/i.test(trimmedStart) ||
    /^<html[\s>]/i.test(trimmedStart) ||
    /urn:schemas-microsoft-com:office:word/i.test(trimmedStart.slice(0, 1500)) ||
    /^<(?:body|div|p|table|h[1-6])[\s>]/i.test(trimmedStart)
  ) {
    return parseHtmlDocToDocData(trimmedStart, title);
  }

  // Plain text fallback
  const lines = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  return buildStructuredDocData({
    title,
    paragraphs: lines.map((ln) => ({ segments: [ln] })),
  });
}

// ============================================================================
// Public RTF Exporter (`exportDocToRtf`)
// ============================================================================

function findStyleAt(body: IDocumentBody, pos: number): ITextStyle | undefined {
  for (const r of body.textRuns ?? []) {
    if (pos >= r.st && pos < r.ed) return r.ts;
  }
  return undefined;
}

function encodeRtfTextChunk(str: string): string {
  let out = '';
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    if (code === 0x5c) out += '\\\\';
    else if (code === 0x7b) out += '\\{';
    else if (code === 0x7d) out += '\\}';
    else if (code === 0x09) out += '\\tab ';
    else if (code === 0x0c) out += '\\page ';
    else if (code >= 0x20 && code <= 0x7e) {
      out += str[i];
    } else if (code >= 0x20) {
      const signed16 = code > 32767 ? code - 65536 : code;
      out += `\\u${signed16}?`;
    }
  }
  return out;
}

export function exportDocToRtf(
  rawSnapshot: IDocumentData,
  data?: Record<string, unknown>
): string {
  const snapshot = evaluateDocTableFormulas(
    data ? fillDatasetIntoDocSnapshot(rawSnapshot, data) : rawSnapshot
  );
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };
  const stream = body.dataStream || '\r\n';
  const paragraphs = [...(body.paragraphs ?? [{ startIndex: 0, paragraphId: 'p0' }])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const tables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);

  // Collect RGB color palette for `\colortbl`
  const colorList: string[] = [];
  const colorIndexMap = new Map<string, number>();
  const registerColor = (rgb?: string | null | void): number => {
    if (!rgb) return 0;
    const clean = rgb.trim().replace(/^#/, '').toUpperCase();
    if (!/^[0-9A-F]{6}$/.test(clean)) return 0;
    if (colorIndexMap.has(clean)) return colorIndexMap.get(clean)!;
    colorList.push(clean);
    const idx = colorList.length;
    colorIndexMap.set(clean, idx);
    return idx;
  };
  for (const r of body.textRuns ?? []) {
    registerColor(r.ts?.cl?.rgb);
  }

  const serializeSpanRtf = (spanStart: number, spanEnd: number): string => {
    const sdtRanges = (body.customRanges ?? []).filter(
      (r) => r.rangeType === CustomRangeType.SDT && r.startIndex >= spanStart && r.endIndex < spanEnd
    );
    const chunks: string[] = [];
    let cur = spanStart;
    while (cur < spanEnd) {
      const sdt = sdtRanges.find((r) => r.startIndex === cur);
      if (sdt) {
        const resolved = parseSdtRangeToResolved(body, sdt);
        const sdtTxt = stream
          .slice(sdt.startIndex, sdt.endIndex + 1)
          .replace(/[\r\n\u0000-\u0008\u000B\u000E-\u001F]/g, '');
        const ulFlag = resolved?.visualChrome === 'underline' ? '\\ul ' : '';
        chunks.push(`{${ulFlag}${encodeRtfTextChunk(sdtTxt)}}`);
        cur = sdt.endIndex + 1;
        continue;
      }

      const nextSdt =
        sdtRanges
          .filter((r) => r.startIndex > cur)
          .sort((a, b) => a.startIndex - b.startIndex)[0]?.startIndex ?? spanEnd;

      const ts = findStyleAt(body, cur);
      let endRun = cur + 1;
      while (endRun < nextSdt && findStyleAt(body, endRun) === ts) {
        endRun++;
      }
      const raw = stream
        .slice(cur, endRun)
        .replace(/[\r\n\u0000-\u0008\u000B\u000E-\u001F]/g, '');
      if (raw) {
        const flags: string[] = [];
        if (ts?.bl === 1) flags.push('\\b');
        if (ts?.it === 1) flags.push('\\i');
        if (ts?.ul?.s === 1) flags.push('\\ul');
        if (ts?.fs) flags.push(`\\fs${Math.round(ts.fs * 2)}`);
        const cIdx = registerColor(ts?.cl?.rgb);
        if (cIdx > 0) flags.push(`\\cf${cIdx}`);
        const encoded = encodeRtfTextChunk(raw);
        chunks.push(flags.length > 0 ? `{${flags.join('')} ${encoded}}` : encoded);
      }
      cur = endRun;
    }
    return chunks.join('');
  };

  const rtfBlocks: string[] = [];
  let cursor = 0;
  let pIdx = 0;
  let tIdx = 0;

  const renderParaRtf = (p: any, pStart: number, pEnd: number): string => {
    const align = p?.paragraphStyle?.horizontalAlign;
    const alignCmd = align === 2 ? '\\qc' : align === 3 ? '\\qr' : align === 4 ? '\\qj' : '\\ql';
    const content = serializeSpanRtf(pStart, pEnd);
    return `\\pard${alignCmd} ${content}\\par`;
  };

  while (pIdx < paragraphs.length || tIdx < tables.length) {
    const nextTbl = tIdx < tables.length ? tables[tIdx] : null;
    const nextPara = pIdx < paragraphs.length ? paragraphs[pIdx] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.startIndex) {
        const p = paragraphs[pIdx++];
        rtfBlocks.push(renderParaRtf(p, cursor, p.startIndex));
        cursor = p.startIndex + 1;
      }
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.endIndex) {
        pIdx++;
      }

      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const colCount = Math.max(
        1,
        tblDef?.tableColumns?.length || 0,
        ...parsedRows.map((r) => r.cells.length)
      );
      const colWidthsTwips = Array.from({ length: colCount }, (_, cIdx) => {
        const wPt = tblDef?.tableColumns?.[cIdx]?.size?.width?.v ?? Math.floor(460 / colCount);
        return Math.round(wPt * 20);
      });

      for (const rSpan of parsedRows) {
        let cumX = 0;
        const cellxDefs = colWidthsTwips
          .map((w) => {
            cumX += w;
            return `\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10\\cellx${cumX}`;
          })
          .join('');
        const cellsRtf = rSpan.cells
          .map(
            (cSpan) =>
              `\\pard\\intbl ${serializeSpanRtf(cSpan.contentStart, cSpan.textEndExclusive)}\\cell`
          )
          .join('');
        rtfBlocks.push(`\\trowd\\trgaph108${cellxDefs}\n${cellsRtf}\\row`);
      }

      cursor = nextTbl.endIndex;
      tIdx++;
      continue;
    }

    if (nextPara) {
      pIdx++;
      rtfBlocks.push(renderParaRtf(nextPara, Math.max(0, cursor), nextPara.startIndex));
      cursor = nextPara.startIndex + 1;
    }
  }

  const colorTblStr =
    colorList.length > 0
      ? `{\\colortbl ;${colorList
          .map((hex) => {
            const r = parseInt(hex.slice(0, 2), 16);
            const g = parseInt(hex.slice(2, 4), 16);
            const b = parseInt(hex.slice(4, 6), 16);
            return `\\red${r}\\green${g}\\blue${b};`;
          })
          .join('')}}`
      : '{\\colortbl ;}';

  const docStyle = snapshot.documentStyle;
  const paperW = Math.round((docStyle?.pageSize?.width ?? 595.28) * 20);
  const paperH = Math.round((docStyle?.pageSize?.height ?? 841.89) * 20);
  const margT = Math.round((docStyle?.marginTop ?? 56) * 20);
  const margB = Math.round((docStyle?.marginBottom ?? 56) * 20);
  const margL = Math.round((docStyle?.marginLeft ?? 64) * 20);
  const margR = Math.round((docStyle?.marginRight ?? 64) * 20);

  return [
    '{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0',
    '{\\fonttbl{\\f0\\fnil\\fcharset134 PingFang SC;}{\\f1\\fswiss\\fcharset0 Calibri;}}',
    colorTblStr,
    `\\paperw${paperW}\\paperh${paperH}\\margl${margL}\\margr${margR}\\margt${margT}\\margb${margB}`,
    ...rtfBlocks,
    '}',
  ].join('\n');
}

// ============================================================================
// Public OpenDocument Text `.odt` Exporter (`exportDocToOdtBytes`)
// ============================================================================

export function exportDocToOdtBytes(
  rawSnapshot: IDocumentData,
  data?: Record<string, unknown>
): Uint8Array {
  const snapshot = evaluateDocTableFormulas(
    data ? fillDatasetIntoDocSnapshot(rawSnapshot, data) : rawSnapshot
  );
  const body: IDocumentBody = snapshot.body ?? {
    dataStream: '\r\n',
    paragraphs: [{ startIndex: 0, paragraphId: 'p0' }],
  };
  const stream = body.dataStream || '\r\n';
  const paragraphs = [...(body.paragraphs ?? [{ startIndex: 0, paragraphId: 'p0' }])].sort(
    (a, b) => a.startIndex - b.startIndex
  );
  const tables = [...(body.tables ?? [])].sort((a, b) => a.startIndex - b.startIndex);

  const templateMeta = readDocTemplateMetadataFromSnapshot(snapshot);
  const autoStylesXml: string[] = [];
  const textStyleNameMap = new Map<string, string>();
  let tsCounter = 1;

  const ensureOdtTextStyle = (ts?: ITextStyle): string | null => {
    if (!ts) return null;
    const props: string[] = [];
    if (ts.bl === 1) props.push('fo:font-weight="bold" style:font-weight-asian="bold"');
    if (ts.it === 1) props.push('fo:font-style="italic" style:font-style-asian="italic"');
    if (ts.ul?.s === 1) props.push('style:text-underline-style="solid" style:text-underline-width="auto"');
    if (ts.st?.s === 1) {
      props.push('style:text-line-through-style="solid" style:text-line-through-type="single"');
    }
    if (ts.fs) props.push(`fo:font-size="${ts.fs}pt" style:font-size-asian="${ts.fs}pt"`);
    const fgHex = normalizeOdtHexColor(ts.cl?.rgb);
    if (fgHex) {
      props.push(`fo:color="${fgHex}"`);
    }
    const bgHex = normalizeOdtHexColor(ts.bg?.rgb);
    if (bgHex) {
      props.push(`fo:background-color="${bgHex}"`);
    }
    if (props.length === 0) return null;
    const key = props.join(' ');
    if (textStyleNameMap.has(key)) return textStyleNameMap.get(key)!;
    const name = `T${tsCounter++}`;
    textStyleNameMap.set(key, name);
    autoStylesXml.push(
      `<style:style style:name="${name}" style:family="text"><style:text-properties ${key}/></style:style>`
    );
    return name;
  };

  autoStylesXml.push(
    '<style:style style:name="P_center" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>',
    '<style:style style:name="P_right" style:family="paragraph"><style:paragraph-properties fo:text-align="end"/></style:style>',
    '<style:style style:name="P_justify" style:family="paragraph"><style:paragraph-properties fo:text-align="justify"/></style:style>'
  );

  const encodeOdtChars = (raw: string): string => {
    let res = '';
    for (let i = 0; i < raw.length; i++) {
      const ch = raw[i];
      if (ch === DataStreamTreeTokenType.TAB) {
        res += '<text:tab/>';
      } else if (ch === DataStreamTreeTokenType.PAGE_BREAK) {
        res += '<text:soft-page-break/>';
      } else if (ch >= ' ' || ch === '\u00A0') {
        res += escapeXmlStr(ch);
      }
    }
    return res;
  };

  const serializeSpanOdt = (spanStart: number, spanEnd: number): string => {
    const out: string[] = [];
    let cur = spanStart;
    while (cur < spanEnd) {
      const ts = findStyleAt(body, cur);
      let endRun = cur + 1;
      while (endRun < spanEnd && findStyleAt(body, endRun) === ts) {
        endRun++;
      }
      const raw = stream.slice(cur, endRun);
      const inner = encodeOdtChars(raw);
      if (inner) {
        const sName = ensureOdtTextStyle(ts);
        out.push(sName ? `<text:span text:style-name="${sName}">${inner}</text:span>` : inner);
      }
      cur = endRun;
    }
    return out.join('');
  };

  const renderParaOdt = (p: any, pStart: number, pEnd: number): string => {
    const namedType = Number(p?.paragraphStyle?.namedStyleType ?? 0);
    const align = p?.paragraphStyle?.horizontalAlign;
    const pStyleAttr =
      align === 2
        ? ' text:style-name="P_center"'
        : align === 3
          ? ' text:style-name="P_right"'
          : align === 4
            ? ' text:style-name="P_justify"'
            : '';
    const inner = serializeSpanOdt(pStart, pEnd);
    if (namedType >= 1 && namedType <= 6) {
      return `<text:h text:outline-level="${namedType}"${pStyleAttr}>${inner}</text:h>`;
    }
    return `<text:p${pStyleAttr}>${inner}</text:p>`;
  };

  const renderListGroupOdt = (
    items: Array<{ para: IParagraph; pStart: number; pEnd: number; glyphType: DocListGlyphType; level: number }>
  ): string => {
    if (items.length === 0) return '';
    const firstGlyph = items[0].glyphType;
    const rootStyleName =
      firstGlyph === 'decimal'
        ? 'L_decimal'
        : firstGlyph === 'lowerLetter'
          ? 'L_lowerLetter'
          : firstGlyph === 'upperRoman'
            ? 'L_upperRoman'
            : firstGlyph === 'chineseCounting'
              ? 'L_chineseCounting'
              : 'L_bullet';
    const itemXmls = items.map((it) => {
      let node = `<text:list-item>${renderParaOdt(it.para, it.pStart, it.pEnd)}</text:list-item>`;
      for (let d = 0; d < it.level; d++) {
        node = `<text:list-item><text:list>${node}</text:list></text:list-item>`;
      }
      return node;
    });
    return `<text:list text:style-name="${rootStyleName}">${itemXmls.join('')}</text:list>`;
  };

  const renderCellParagraphsOdt = (cellStart: number, cellEnd: number): string => {
    const cellParas: string[] = [];
    let segStart = cellStart;
    for (let pos = cellStart; pos < cellEnd; pos++) {
      if (stream[pos] === DataStreamTreeTokenType.PARAGRAPH) {
        cellParas.push(`<text:p>${serializeSpanOdt(segStart, pos)}</text:p>`);
        segStart = pos + 1;
      }
    }
    if (segStart < cellEnd || cellParas.length === 0) {
      cellParas.push(`<text:p>${serializeSpanOdt(segStart, cellEnd)}</text:p>`);
    }
    return cellParas.join('');
  };

  const bodyBlocks: string[] = [];
  let pendingListItems: Array<{
    listId: string;
    para: IParagraph;
    pStart: number;
    pEnd: number;
    glyphType: DocListGlyphType;
    level: number;
  }> = [];

  const flushPendingList = () => {
    if (pendingListItems.length === 0) return;
    bodyBlocks.push(renderListGroupOdt(pendingListItems));
    pendingListItems = [];
  };

  const emitBodyParagraph = (p: IParagraph, pStart: number, pEnd: number) => {
    if (p.bullet?.listId) {
      const lid = p.bullet.listId;
      const lvl = Math.max(0, Math.min(8, Number(p.bullet.nestingLevel ?? 0) || 0));
      const glyph = resolveListIdGlyphType(
        lid,
        lvl,
        templateMeta.listDefinitions,
        (p.bullet as Record<string, any>).listType
      );
      if (pendingListItems.length > 0 && pendingListItems[0].listId !== lid) {
        flushPendingList();
      }
      pendingListItems.push({ listId: lid, para: p, pStart, pEnd, glyphType: glyph, level: lvl });
    } else {
      flushPendingList();
      bodyBlocks.push(renderParaOdt(p, pStart, pEnd));
    }
  };

  let cursor = 0;
  let pIdx = 0;
  let tIdx = 0;

  while (pIdx < paragraphs.length || tIdx < tables.length) {
    const nextTbl = tIdx < tables.length ? tables[tIdx] : null;
    const nextPara = pIdx < paragraphs.length ? paragraphs[pIdx] : null;

    if (nextTbl && (!nextPara || nextTbl.startIndex <= cursor || nextPara.startIndex >= nextTbl.startIndex)) {
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.startIndex) {
        const p = paragraphs[pIdx++];
        emitBodyParagraph(p, cursor, p.startIndex);
        cursor = p.startIndex + 1;
      }
      flushPendingList();
      while (pIdx < paragraphs.length && paragraphs[pIdx].startIndex < nextTbl.endIndex) {
        pIdx++;
      }

      const parsedRows = parseTableRowsInStream(stream, nextTbl.startIndex, nextTbl.endIndex);
      const tblDef = snapshot.tableSource?.[nextTbl.tableId];
      const colCount = Math.max(
        1,
        tblDef?.tableColumns?.length || 0,
        ...parsedRows.map((r) => r.cells.length)
      );
      const colsXml = `<table:table-column table:number-columns-repeated="${colCount}"/>`;

      const rowsXml = parsedRows
        .map((rSpan, rIdx) => {
          const rowDef = tblDef?.tableRows?.[rIdx];
          const cellsXml = rSpan.cells
            .map((cSpan, cIdx) => {
              const cDef = rowDef?.tableCells?.[cIdx];
              const master = findMergedMasterInTableRows(tblDef?.tableRows, rIdx, cIdx);
              if (master && (master.row !== rIdx || master.col !== cIdx)) {
                return '<table:covered-table-cell/>';
              }
              const cs = Math.max(1, cDef?.columnSpan ?? 1);
              const rs = Math.max(1, cDef?.rowSpan ?? 1);
              const spanAttrs =
                (cs > 1 ? ` table:number-columns-spanned="${cs}"` : '') +
                (rs > 1 ? ` table:number-rows-spanned="${rs}"` : '');
              return `<table:table-cell office:value-type="string"${spanAttrs}>${renderCellParagraphsOdt(
                cSpan.contentStart,
                cSpan.textEndExclusive
              )}</table:table-cell>`;
            })
            .join('');
          return `<table:table-row>${cellsXml}</table:table-row>`;
        })
        .join('');

      bodyBlocks.push(`<table:table table:name="${escapeXmlStr(nextTbl.tableId)}">${colsXml}${rowsXml}</table:table>`);
      cursor = nextTbl.endIndex;
      tIdx++;
      continue;
    }

    if (nextPara) {
      pIdx++;
      emitBodyParagraph(nextPara, Math.max(0, cursor), nextPara.startIndex);
      cursor = nextPara.startIndex + 1;
    }
  }
  flushPendingList();

  const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
  office:version="1.2">
  <office:automatic-styles>
    ${autoStylesXml.join('\n    ')}
  </office:automatic-styles>
  <office:body>
    <office:text>
      ${bodyBlocks.join('\n      ')}
    </office:text>
  </office:body>
</office:document-content>`;

  const buildLevelsXml = (builder: (lvl: number) => string) =>
    Array.from({ length: 9 }, (_, i) => builder(i + 1)).join('\n      ');

  const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
  office:version="1.2">
  <office:styles>
    <style:default-style style:family="paragraph">
      <style:text-properties fo:font-size="11pt" style:font-name="PingFang SC"/>
    </style:default-style>
    <text:list-style style:name="L_bullet">
      ${buildLevelsXml((l) => `<text:list-level-style-bullet text:level="${l}" text:bullet-char="•"/>`)}
    </text:list-style>
    <text:list-style style:name="L_decimal">
      ${buildLevelsXml((l) => `<text:list-level-style-number text:level="${l}" style:num-format="1" style:num-suffix="."/>`)}
    </text:list-style>
    <text:list-style style:name="L_lowerLetter">
      ${buildLevelsXml((l) => `<text:list-level-style-number text:level="${l}" style:num-format="a" style:num-suffix="."/>`)}
    </text:list-style>
    <text:list-style style:name="L_upperRoman">
      ${buildLevelsXml((l) => `<text:list-level-style-number text:level="${l}" style:num-format="I" style:num-suffix="."/>`)}
    </text:list-style>
    <text:list-style style:name="L_chineseCounting">
      ${buildLevelsXml((l) => `<text:list-level-style-number text:level="${l}" style:num-format="一" style:num-suffix="、"/>`)}
    </text:list-style>
  </office:styles>
</office:document-styles>`;

  const metaXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-meta
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:dc="http://purl.org/dc/elements/1.1/"
  office:version="1.2">
  <office:meta>
    <dc:title>${escapeXmlStr(snapshot.title || 'Document')}</dc:title>
  </office:meta>
</office:document-meta>`;

  const manifestXml = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

  return packZipEntriesSync([
    { name: 'mimetype', content: 'application/vnd.oasis.opendocument.text' },
    { name: 'META-INF/manifest.xml', content: manifestXml },
    { name: 'styles.xml', content: stylesXml },
    { name: 'meta.xml', content: metaXml },
    { name: 'content.xml', content: contentXml },
  ]);
}
