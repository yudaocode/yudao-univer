import { generateRandomId, Tools } from '@univerjs/core';
import {
  decodePDFRawStream,
  degrees,
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFName,
  PDFNumber,
  type PDFPage,
  PDFRawStream,
  PDFRef,
  PDFStream,
} from 'pdf-lib';
import type {
  IPdfBookmarkItem,
  IPdfNativeTextSpan,
  IPdfPage,
  IPdfPageElement,
  IPdfUnitData,
} from '../types/pdf-data';
import { verifyAndDecryptPdfBytes } from './pdf-security';

type PdfMat = [number, number, number, number, number, number];

interface IFontDecodeInfo {
  subtype: string;
  encoding: string;
  isUtf16Cid: boolean;
  bytesPerCode: 1 | 2;
  toUnicode: Map<number, string>;
}

type StreamToken =
  | { type: 'number'; num: number; start: number; end: number }
  | { type: 'name'; value: string; start: number; end: number }
  | { type: 'literal'; bytes: Uint8Array; start: number; end: number }
  | { type: 'hex'; bytes: Uint8Array; start: number; end: number }
  | { type: 'array'; items: StreamToken[]; start: number; end: number }
  | { type: 'dictStart'; start: number; end: number }
  | { type: 'dictEnd'; start: number; end: number }
  | { type: 'op'; op: string; start: number; end: number };

export interface IParsedStreamTextOp {
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  fontSize: number;
  /** Byte range in the page's concatenated content stream (when top-level) */
  streamStartOffset?: number;
  streamEndOffset?: number;
}

const WIN_ANSI_EXTENDED: Record<number, number> = {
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

function multiplyPdfMatrix(m1: PdfMat, m2: PdfMat): PdfMat {
  return [
    m1[0] * m2[0] + m1[1] * m2[2],
    m1[0] * m2[1] + m1[1] * m2[3],
    m1[2] * m2[0] + m1[3] * m2[2],
    m1[2] * m2[1] + m1[3] * m2[3],
    m1[4] * m2[0] + m1[5] * m2[2] + m2[4],
    m1[4] * m2[1] + m1[5] * m2[3] + m2[5],
  ];
}

function decodeSingleStreamObject(doc: PDFDocument, objOrRef: unknown): Uint8Array {
  const resolved = objOrRef instanceof PDFRef ? doc.context.lookup(objOrRef) : objOrRef;
  if (!resolved) return new Uint8Array(0);
  if (resolved instanceof PDFRawStream) {
    try {
      const decoded = decodePDFRawStream(resolved).decode();
      return decoded instanceof Uint8Array ? decoded : new Uint8Array(decoded);
    } catch {
      return resolved.contents;
    }
  }
  if (resolved instanceof PDFStream) {
    const anyStream = resolved as unknown as { getUnencodedContents?: () => Uint8Array; getContents?: () => Uint8Array };
    if (typeof anyStream.getUnencodedContents === 'function') {
      return anyStream.getUnencodedContents();
    }
    if (typeof anyStream.getContents === 'function') {
      return anyStream.getContents();
    }
  }
  return new Uint8Array(0);
}

function decodeContentsEntry(doc: PDFDocument, contentsEntry: unknown): Uint8Array {
  const resolved = contentsEntry instanceof PDFRef ? doc.context.lookup(contentsEntry) : contentsEntry;
  if (!resolved) return new Uint8Array(0);
  if (resolved instanceof PDFArray) {
    const parts: Uint8Array[] = [];
    let total = 0;
    for (let i = 0; i < resolved.size(); i++) {
      const part = decodeSingleStreamObject(doc, resolved.get(i));
      if (part.byteLength > 0) {
        parts.push(part);
        total += part.byteLength + 1;
      }
    }
    const merged = new Uint8Array(total);
    let offset = 0;
    for (const part of parts) {
      merged.set(part, offset);
      offset += part.byteLength;
      merged[offset++] = 0x0a;
    }
    return merged;
  }
  return decodeSingleStreamObject(doc, resolved);
}

function bytesToLatin1String(bytes: Uint8Array): string {
  let out = '';
  const chunk = 0x4000;
  for (let i = 0; i < bytes.length; i += chunk) {
    out += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return out;
}

function decodeUtf16BeHex(hex: string): string {
  const cleaned = hex.replace(/\s+/g, '');
  if (!cleaned) return '';
  if (cleaned.length <= 2) {
    return String.fromCodePoint(parseInt(cleaned, 16) || 0x20);
  }
  const codeUnits: number[] = [];
  for (let i = 0; i + 3 < cleaned.length; i += 4) {
    codeUnits.push(parseInt(cleaned.slice(i, i + 4), 16));
  }
  return String.fromCharCode(...codeUnits);
}

function parseToUnicodeCMap(cmapText: string): { map: Map<number, string>; bytesPerCode: 1 | 2 } {
  const map = new Map<number, string>();
  let bytesPerCode: 1 | 2 = 1;

  const bfCharRe = /beginbfchar([\s\S]*?)endbfchar/g;
  let blockMatch: RegExpExecArray | null;
  while ((blockMatch = bfCharRe.exec(cmapText)) !== null) {
    const body = blockMatch[1];
    const pairRe = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g;
    let m: RegExpExecArray | null;
    while ((m = pairRe.exec(body)) !== null) {
      if (m[1].length >= 4) bytesPerCode = 2;
      const srcCode = parseInt(m[1], 16);
      const dstStr = decodeUtf16BeHex(m[2]);
      if (!Number.isNaN(srcCode) && dstStr) {
        map.set(srcCode, dstStr);
      }
    }
  }

  const bfRangeRe = /beginbfrange([\s\S]*?)endbfrange/g;
  while ((blockMatch = bfRangeRe.exec(cmapText)) !== null) {
    const body = blockMatch[1];
    const arrayRangeRe = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[([^\]]*)\]/g;
    let am: RegExpExecArray | null;
    while ((am = arrayRangeRe.exec(body)) !== null) {
      if (am[1].length >= 4) bytesPerCode = 2;
      const start = parseInt(am[1], 16);
      const end = parseInt(am[2], 16);
      const targets = Array.from(am[3].matchAll(/<([0-9A-Fa-f]+)>/g)).map((x) => decodeUtf16BeHex(x[1]));
      for (let code = start; code <= end && code - start < targets.length; code++) {
        if (targets[code - start]) {
          map.set(code, targets[code - start]);
        }
      }
    }

    const directRangeRe = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g;
    let dm: RegExpExecArray | null;
    while ((dm = directRangeRe.exec(body)) !== null) {
      if (dm[1].length >= 4) bytesPerCode = 2;
      const start = parseInt(dm[1], 16);
      const end = parseInt(dm[2], 16);
      const baseStr = decodeUtf16BeHex(dm[3]);
      const baseCp = baseStr.codePointAt(0) ?? 0x20;
      if (end >= start && end - start <= 0x4000) {
        for (let code = start; code <= end; code++) {
          map.set(code, String.fromCodePoint(baseCp + (code - start)));
        }
      }
    }
  }

  return { map, bytesPerCode };
}

function extractResourcesFontMap(doc: PDFDocument, resourcesDict?: PDFDict): Map<string, IFontDecodeInfo> {
  const fonts = new Map<string, IFontDecodeInfo>();
  if (!resourcesDict) return fonts;

  const fontObj = resourcesDict.get(PDFName.of('Font'));
  const fontDict = doc.context.lookupMaybe(fontObj, PDFDict);
  if (!fontDict) return fonts;

  for (const [keyObj, valObj] of fontDict.entries()) {
    const cleanKey = keyObj.decodeText ? keyObj.decodeText() : keyObj.asString().replace(/^\//, '');
    const fDict = doc.context.lookupMaybe(valObj, PDFDict);
    if (!fDict) continue;

    const subtypeObj = fDict.get(PDFName.of('Subtype'));
    const subtype = subtypeObj instanceof PDFName ? subtypeObj.decodeText() : '';

    const encObj = fDict.get(PDFName.of('Encoding'));
    const encoding = encObj instanceof PDFName ? encObj.decodeText() : '';
    const isUtf16Cid = /UTF16|UCS2/i.test(encoding);

    let toUnicode = new Map<number, string>();
    let bytesPerCode: 1 | 2 = subtype === 'Type0' ? 2 : 1;

    const toUniEntry = fDict.get(PDFName.of('ToUnicode'));
    if (toUniEntry) {
      const cmapBytes = decodeSingleStreamObject(doc, toUniEntry);
      if (cmapBytes.byteLength > 0) {
        const parsed = parseToUnicodeCMap(bytesToLatin1String(cmapBytes));
        toUnicode = parsed.map;
        if (parsed.bytesPerCode === 2 || subtype === 'Type0') {
          bytesPerCode = 2;
        }
      }
    }

    fonts.set(cleanKey, {
      subtype,
      encoding,
      isUtf16Cid,
      bytesPerCode,
      toUnicode,
    });
  }

  return fonts;
}

function decodeWinAnsiBytes(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i];
    if (b in WIN_ANSI_EXTENDED) {
      out += String.fromCharCode(WIN_ANSI_EXTENDED[b]);
    } else if (b >= 0x20 || b === 0x09 || b === 0x0a || b === 0x0d) {
      out += String.fromCharCode(b);
    }
  }
  return out;
}

function decodeUtf16BeBytes(bytes: Uint8Array, startOffset = 0): string {
  const units: number[] = [];
  for (let i = startOffset; i + 1 < bytes.length; i += 2) {
    const u = (bytes[i] << 8) | bytes[i + 1];
    if (u !== 0xfeff && u > 0) {
      units.push(u);
    }
  }
  return String.fromCharCode(...units);
}

function decodePdfStringBytes(bytes: Uint8Array, fontInfo?: IFontDecodeInfo): { text: string; glyphCount: number } {
  if (bytes.length === 0) return { text: '', glyphCount: 0 };

  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    const text = decodeUtf16BeBytes(bytes, 2);
    return { text, glyphCount: text.length };
  }

  if (fontInfo && fontInfo.toUnicode.size > 0) {
    if (fontInfo.bytesPerCode === 2 && bytes.length >= 2) {
      let out = '';
      let count = 0;
      for (let i = 0; i + 1 < bytes.length; i += 2) {
        const code = (bytes[i] << 8) | bytes[i + 1];
        count++;
        const mapped = fontInfo.toUnicode.get(code);
        if (mapped !== undefined) {
          out += mapped;
        } else if (code >= 0x20 && code !== 0xfeff) {
          out += String.fromCharCode(code);
        }
      }
      return { text: out, glyphCount: count };
    }
    let out = '';
    for (let i = 0; i < bytes.length; i++) {
      const code = bytes[i];
      const mapped = fontInfo.toUnicode.get(code);
      if (mapped !== undefined) {
        out += mapped;
      } else if (code in WIN_ANSI_EXTENDED) {
        out += String.fromCharCode(WIN_ANSI_EXTENDED[code]);
      } else if (code >= 0x20) {
        out += String.fromCharCode(code);
      }
    }
    return { text: out, glyphCount: bytes.length };
  }

  if (fontInfo?.isUtf16Cid || (fontInfo?.subtype === 'Type0' && bytes.length % 2 === 0)) {
    const text = decodeUtf16BeBytes(bytes, 0);
    return { text, glyphCount: Math.floor(bytes.length / 2) };
  }

  const text = decodeWinAnsiBytes(bytes);
  return { text, glyphCount: bytes.length };
}

function isPdfWhitespace(ch: number): boolean {
  return ch === 0x00 || ch === 0x09 || ch === 0x0a || ch === 0x0c || ch === 0x0d || ch === 0x20;
}

function isPdfDelimiter(ch: number): boolean {
  return (
    ch === 0x28 || // (
    ch === 0x29 || // )
    ch === 0x3c || // <
    ch === 0x3e || // >
    ch === 0x5b || // [
    ch === 0x5d || // ]
    ch === 0x7b || // {
    ch === 0x7d || // }
    ch === 0x2f || // /
    ch === 0x25 // %
  );
}

function hexCharVal(c: number): number {
  if (c >= 0x30 && c <= 0x39) return c - 0x30;
  if (c >= 0x41 && c <= 0x46) return c - 0x41 + 10;
  if (c >= 0x61 && c <= 0x66) return c - 0x61 + 10;
  return -1;
}

function tokenizeContentStream(bytes: Uint8Array): StreamToken[] {
  const len = bytes.length;
  let pos = 0;

  const readToken = (): StreamToken | null => {
    while (pos < len) {
      const c = bytes[pos];
      if (isPdfWhitespace(c)) {
        pos++;
        continue;
      }
      if (c === 0x25) {
        // % comment
        while (pos < len && bytes[pos] !== 0x0a && bytes[pos] !== 0x0d) {
          pos++;
        }
        continue;
      }
      break;
    }
    if (pos >= len) return null;

    const start = pos;
    const ch = bytes[pos];

    // Literal string (...)
    if (ch === 0x28) {
      pos++;
      let depth = 1;
      const out: number[] = [];
      while (pos < len && depth > 0) {
        const b = bytes[pos++];
        if (b === 0x5c) {
          if (pos >= len) break;
          const next = bytes[pos++];
          if (next === 0x6e) out.push(0x0a);
          else if (next === 0x72) out.push(0x0d);
          else if (next === 0x74) out.push(0x09);
          else if (next === 0x62) out.push(0x08);
          else if (next === 0x66) out.push(0x0c);
          else if (next === 0x28 || next === 0x29 || next === 0x5c) out.push(next);
          else if (next === 0x0d) {
            if (pos < len && bytes[pos] === 0x0a) pos++;
          } else if (next === 0x0a) {
            // Line continuation
          } else if (next >= 0x30 && next <= 0x37) {
            let oct = next - 0x30;
            for (let k = 0; k < 2 && pos < len && bytes[pos] >= 0x30 && bytes[pos] <= 0x37; k++) {
              oct = (oct << 3) + (bytes[pos++] - 0x30);
            }
            out.push(oct & 0xff);
          } else {
            out.push(next);
          }
        } else if (b === 0x28) {
          depth++;
          out.push(b);
        } else if (b === 0x29) {
          depth--;
          if (depth > 0) out.push(b);
        } else {
          out.push(b);
        }
      }
      return { type: 'literal', bytes: new Uint8Array(out), start, end: pos };
    }

    // Dict << or Hex string <...>
    if (ch === 0x3c) {
      if (pos + 1 < len && bytes[pos + 1] === 0x3c) {
        pos += 2;
        return { type: 'dictStart', start, end: pos };
      }
      pos++;
      const nibbles: number[] = [];
      while (pos < len && bytes[pos] !== 0x3e) {
        const hv = hexCharVal(bytes[pos++]);
        if (hv >= 0) nibbles.push(hv);
      }
      if (pos < len && bytes[pos] === 0x3e) pos++;
      if (nibbles.length % 2 === 1) nibbles.push(0);
      const hexBytes = new Uint8Array(nibbles.length / 2);
      for (let i = 0; i < hexBytes.length; i++) {
        hexBytes[i] = (nibbles[i * 2] << 4) | nibbles[i * 2 + 1];
      }
      return { type: 'hex', bytes: hexBytes, start, end: pos };
    }

    if (ch === 0x3e) {
      if (pos + 1 < len && bytes[pos + 1] === 0x3e) {
        pos += 2;
        return { type: 'dictEnd', start, end: pos };
      }
      pos++;
      return { type: 'op', op: '>', start, end: pos };
    }

    // Array [...]
    if (ch === 0x5b) {
      pos++;
      const items: StreamToken[] = [];
      while (pos < len) {
        while (pos < len && isPdfWhitespace(bytes[pos])) pos++;
        if (pos < len && bytes[pos] === 0x5d) {
          pos++;
          break;
        }
        const child = readToken();
        if (!child) break;
        items.push(child);
      }
      return { type: 'array', items, start, end: pos };
    }

    if (ch === 0x5d) {
      pos++;
      return { type: 'op', op: ']', start, end: pos };
    }

    // Name /Foo
    if (ch === 0x2f) {
      pos++;
      let name = '';
      while (pos < len && !isPdfWhitespace(bytes[pos]) && !isPdfDelimiter(bytes[pos])) {
        if (bytes[pos] === 0x23 && pos + 2 < len) {
          const h1 = hexCharVal(bytes[pos + 1]);
          const h2 = hexCharVal(bytes[pos + 2]);
          if (h1 >= 0 && h2 >= 0) {
            name += String.fromCharCode((h1 << 4) | h2);
            pos += 3;
            continue;
          }
        }
        name += String.fromCharCode(bytes[pos++]);
      }
      return { type: 'name', value: name, start, end: pos };
    }

    // Number or Operator
    let word = '';
    while (pos < len && !isPdfWhitespace(bytes[pos]) && !isPdfDelimiter(bytes[pos])) {
      word += String.fromCharCode(bytes[pos++]);
    }

    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(word)) {
      return { type: 'number', num: parseFloat(word), start, end: pos };
    }

    // Skip inline image binary payload `BI ... ID <data> EI`
    if (word === 'ID') {
      if (pos < len && isPdfWhitespace(bytes[pos])) pos++;
      while (pos + 1 < len) {
        if (
          bytes[pos] === 0x45 &&
          bytes[pos + 1] === 0x49 &&
          (pos === 0 || isPdfWhitespace(bytes[pos - 1])) &&
          (pos + 2 >= len || isPdfWhitespace(bytes[pos + 2]) || isPdfDelimiter(bytes[pos + 2]))
        ) {
          pos += 2;
          return { type: 'op', op: 'EI', start, end: pos };
        }
        pos++;
      }
    }

    return { type: 'op', op: word, start, end: pos };
  };

  const tokens: StreamToken[] = [];
  let tok: StreamToken | null;
  while ((tok = readToken()) !== null) {
    tokens.push(tok);
  }
  return tokens;
}

interface IGraphicsTextState {
  ctm: PdfMat;
  fontName: string;
  fontSize: number;
  charSpacing: number;
  wordSpacing: number;
  horizScaling: number;
  leading: number;
  textRise: number;
}

function estimateTextAdvanceInTextSpace(text: string, state: IGraphicsTextState): number {
  const fs = Math.abs(state.fontSize) || 12;
  const scaleH = state.horizScaling / 100;
  let adv = 0;
  for (const ch of text) {
    const cp = ch.codePointAt(0) ?? 0x20;
    const glyphW = cp > 127 ? fs : fs * 0.54;
    adv += (glyphW + state.charSpacing + (cp === 0x20 ? state.wordSpacing : 0)) * scaleH;
  }
  return adv;
}

export function parsePdfContentStreamTextOps(
  doc: PDFDocument,
  streamBytes: Uint8Array,
  resourcesDict: PDFDict | undefined,
  mediaBox: { x: number; y: number; width: number; height: number },
  initialCtm: PdfMat = [1, 0, 0, 1, 0, 0],
  isTopLevelStream = true,
  depth = 0
): IParsedStreamTextOp[] {
  if (streamBytes.byteLength === 0 || depth > 5) return [];

  const fonts = extractResourcesFontMap(doc, resourcesDict);
  const tokens = tokenizeContentStream(streamBytes);
  const results: IParsedStreamTextOp[] = [];

  const stateStack: IGraphicsTextState[] = [];
  let state: IGraphicsTextState = {
    ctm: [...initialCtm],
    fontName: '',
    fontSize: 12,
    charSpacing: 0,
    wordSpacing: 0,
    horizScaling: 100,
    leading: 0,
    textRise: 0,
  };

  let textMatrix: PdfMat = [1, 0, 0, 1, 0, 0];
  let textLineMatrix: PdfMat = [1, 0, 0, 1, 0, 0];
  const operands: StreamToken[] = [];

  const emitTextSpan = (rawText: string, textSpaceAdvance: number, opStart: number, opEnd: number) => {
    const trimmed = rawText.replace(/\0/g, '');
    if (!trimmed.trim()) {
      textMatrix = multiplyPdfMatrix([1, 0, 0, 1, textSpaceAdvance, 0], textMatrix);
      return;
    }

    const combined = multiplyPdfMatrix(textMatrix, state.ctm);
    const bx = combined[4];
    const by = combined[5] + state.textRise;
    const scaleX = Math.hypot(combined[0], combined[1]) || 1;
    const scaleY = Math.hypot(combined[2], combined[3]) || 1;
    const effectiveFontSize = Math.round(Math.max(1, (Math.abs(state.fontSize) || 12) * scaleY) * 100) / 100;

    const widthPt = Math.max(4, Math.abs(textSpaceAdvance * scaleX));
    const heightPt = Math.max(8, effectiveFontSize * 1.2);
    const left = Math.round((bx - mediaBox.x) * 100) / 100;
    const top = Math.round(Math.max(0, mediaBox.height - (by - mediaBox.y) - effectiveFontSize * 0.85) * 100) / 100;

    results.push({
      text: trimmed,
      left,
      top,
      width: Math.round(widthPt * 100) / 100,
      height: Math.round(heightPt * 100) / 100,
      fontSize: effectiveFontSize,
      ...(isTopLevelStream ? { streamStartOffset: opStart, streamEndOffset: opEnd } : {}),
    });

    textMatrix = multiplyPdfMatrix([1, 0, 0, 1, textSpaceAdvance, 0], textMatrix);
  };

  for (const tok of tokens) {
    if (tok.type !== 'op') {
      operands.push(tok);
      continue;
    }

    const op = tok.op;
    const opStart = operands.length > 0 ? operands[0].start : tok.start;
    const opEnd = tok.end;

    switch (op) {
      case 'q': {
        stateStack.push({ ...state, ctm: [...state.ctm] });
        break;
      }
      case 'Q': {
        const popped = stateStack.pop();
        if (popped) state = popped;
        break;
      }
      case 'cm': {
        if (operands.length >= 6) {
          const nums = operands.slice(-6).map((o) => (o.type === 'number' ? o.num : 0));
          const m: PdfMat = [nums[0], nums[1], nums[2], nums[3], nums[4], nums[5]];
          state.ctm = multiplyPdfMatrix(m, state.ctm);
        }
        break;
      }
      case 'BT': {
        textMatrix = [1, 0, 0, 1, 0, 0];
        textLineMatrix = [1, 0, 0, 1, 0, 0];
        break;
      }
      case 'ET': {
        break;
      }
      case 'Tf': {
        if (operands.length >= 2) {
          const nameTok = operands[operands.length - 2];
          const sizeTok = operands[operands.length - 1];
          if (nameTok.type === 'name') state.fontName = nameTok.value;
          if (sizeTok.type === 'number') state.fontSize = sizeTok.num;
        }
        break;
      }
      case 'Tc': {
        const last = operands[operands.length - 1];
        if (last?.type === 'number') state.charSpacing = last.num;
        break;
      }
      case 'Tw': {
        const last = operands[operands.length - 1];
        if (last?.type === 'number') state.wordSpacing = last.num;
        break;
      }
      case 'Tz': {
        const last = operands[operands.length - 1];
        if (last?.type === 'number') state.horizScaling = last.num;
        break;
      }
      case 'TL': {
        const last = operands[operands.length - 1];
        if (last?.type === 'number') state.leading = last.num;
        break;
      }
      case 'Ts': {
        const last = operands[operands.length - 1];
        if (last?.type === 'number') state.textRise = last.num;
        break;
      }
      case 'Td':
      case 'TD': {
        if (operands.length >= 2) {
          const txTok = operands[operands.length - 2];
          const tyTok = operands[operands.length - 1];
          const tx = txTok.type === 'number' ? txTok.num : 0;
          const ty = tyTok.type === 'number' ? tyTok.num : 0;
          if (op === 'TD') state.leading = -ty;
          textLineMatrix = multiplyPdfMatrix([1, 0, 0, 1, tx, ty], textLineMatrix);
          textMatrix = [...textLineMatrix];
        }
        break;
      }
      case 'Tm': {
        if (operands.length >= 6) {
          const nums = operands.slice(-6).map((o) => (o.type === 'number' ? o.num : 0));
          textMatrix = [nums[0], nums[1], nums[2], nums[3], nums[4], nums[5]];
          textLineMatrix = [...textMatrix];
        }
        break;
      }
      case 'T*': {
        textLineMatrix = multiplyPdfMatrix([1, 0, 0, 1, 0, -state.leading], textLineMatrix);
        textMatrix = [...textLineMatrix];
        break;
      }
      case 'Tj':
      case "'":
      case '"': {
        if (op === "'" || op === '"') {
          if (op === '"' && operands.length >= 3) {
            const twTok = operands[operands.length - 3];
            const tcTok = operands[operands.length - 2];
            if (twTok.type === 'number') state.wordSpacing = twTok.num;
            if (tcTok.type === 'number') state.charSpacing = tcTok.num;
          }
          textLineMatrix = multiplyPdfMatrix([1, 0, 0, 1, 0, -state.leading], textLineMatrix);
          textMatrix = [...textLineMatrix];
        }
        const strTok = operands[operands.length - 1];
        if (strTok && (strTok.type === 'literal' || strTok.type === 'hex')) {
          const fontInfo = fonts.get(state.fontName);
          const { text } = decodePdfStringBytes(strTok.bytes, fontInfo);
          const adv = estimateTextAdvanceInTextSpace(text, state);
          emitTextSpan(text, adv, opStart, opEnd);
        }
        break;
      }
      case 'TJ': {
        const arrTok = operands[operands.length - 1];
        if (arrTok?.type === 'array') {
          const fontInfo = fonts.get(state.fontName);
          const fs = Math.abs(state.fontSize) || 12;
          const scaleH = state.horizScaling / 100;
          let joined = '';
          let totalAdv = 0;

          for (const item of arrTok.items) {
            if (item.type === 'literal' || item.type === 'hex') {
              const { text } = decodePdfStringBytes(item.bytes, fontInfo);
              joined += text;
              totalAdv += estimateTextAdvanceInTextSpace(text, state);
            } else if (item.type === 'number') {
              const shift = (-item.num / 1000) * fs * scaleH;
              totalAdv += shift;
              if (item.num < -180 && joined.length > 0 && !joined.endsWith(' ')) {
                joined += ' ';
              }
            }
          }
          emitTextSpan(joined, totalAdv, opStart, opEnd);
        }
        break;
      }
      case 'Do': {
        const nameTok = operands[operands.length - 1];
        if (nameTok?.type === 'name' && resourcesDict) {
          const xObjEntry = resourcesDict.get(PDFName.of('XObject'));
          const xObjDict = doc.context.lookupMaybe(xObjEntry, PDFDict);
          const targetObj = xObjDict?.get(PDFName.of(nameTok.value));
          const resolvedXObj = targetObj instanceof PDFRef ? doc.context.lookup(targetObj) : targetObj;
          if (resolvedXObj instanceof PDFRawStream) {
            const subType = resolvedXObj.dict.get(PDFName.of('Subtype'));
            if (subType instanceof PDFName && subType.decodeText() === 'Form') {
              const formBytes = decodeSingleStreamObject(doc, resolvedXObj);
              const formRes =
                doc.context.lookupMaybe(resolvedXObj.dict.get(PDFName.of('Resources')), PDFDict) ?? resourcesDict;
              let formMat: PdfMat = [...state.ctm];
              const matArr = doc.context.lookupMaybe(resolvedXObj.dict.get(PDFName.of('Matrix')), PDFArray);
              if (matArr && matArr.size() >= 6) {
                const nums: number[] = [];
                for (let k = 0; k < 6; k++) {
                  const nObj = matArr.get(k);
                  nums.push(nObj instanceof PDFNumber ? nObj.asNumber() : 0);
                }
                formMat = multiplyPdfMatrix(
                  [nums[0], nums[1], nums[2], nums[3], nums[4], nums[5]],
                  state.ctm
                );
              }
              const subSpans = parsePdfContentStreamTextOps(
                doc,
                formBytes,
                formRes,
                mediaBox,
                formMat,
                false,
                depth + 1
              );
              results.push(...subSpans);
            }
          }
        }
        break;
      }
      default:
        break;
    }

    operands.length = 0;
  }

  return results;
}

async function tryExtractViaPdfjsFallback(
  pdfBytes: Uint8Array,
  pageIds: string[]
): Promise<Record<string, IPdfNativeTextSpan[]> | null> {
  const globalPdfjs = (globalThis as Record<string, any>)?.pdfjsLib;
  let pdfjsLib: any = globalPdfjs;

  if (!pdfjsLib && typeof window !== 'undefined' && typeof document !== 'undefined') {
    try {
      // @ts-ignore Optional browser peer dependency resolved at runtime
      pdfjsLib = await import('pdfjs-dist');
    } catch {
      pdfjsLib = null;
    }
  }

  if (!pdfjsLib || typeof pdfjsLib.getDocument !== 'function') return null;

  try {
    const globalAssets = (globalThis as Record<string, any>)?.__YUDAO_UNIVER_PDFJS_ASSETS__;
    const loadingTask = pdfjsLib.getDocument({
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
    const pdfDoc = await loadingTask.promise;
    const out: Record<string, IPdfNativeTextSpan[]> = {};

    for (let i = 0; i < pdfDoc.numPages; i++) {
      const pageId = pageIds[i] ?? `page-${i + 1}`;
      const page = await pdfDoc.getPage(i + 1);
      const viewport = page.getViewport({ scale: 1 });
      const content = await page.getTextContent();
      const spans: IPdfNativeTextSpan[] = [];

      let idx = 0;
      for (const item of content.items ?? []) {
        const str = typeof item.str === 'string' ? item.str : '';
        if (!str.trim() || !Array.isArray(item.transform)) continue;
        const tr = item.transform as number[];
        const fontSize = Math.round((Math.hypot(tr[2] ?? 0, tr[3] ?? 12) || 12) * 100) / 100;
        const width = Math.round(Math.max(4, Number(item.width) || str.length * fontSize * 0.55) * 100) / 100;
        const height = Math.round(Math.max(8, Number(item.height) || fontSize * 1.2) * 100) / 100;
        const left = Math.round((Number(tr[4]) || 0) * 100) / 100;
        const baselineFromBottom = Number(tr[5]) || 0;
        const top = Math.round(Math.max(0, viewport.height - baselineFromBottom - fontSize * 0.85) * 100) / 100;

        idx++;
        spans.push({
          id: `native-${pageId}-${idx}`,
          pageId,
          pageIndex: i,
          text: str,
          left,
          top,
          width,
          height,
          fontSize,
          suppressed: false,
        });
      }
      out[pageId] = spans;
    }
    if (typeof pdfDoc.destroy === 'function') {
      await pdfDoc.destroy();
    }
    return out;
  } catch {
    return null;
  }
}

/**
 * Extracts native text spans (`IPdfNativeTextSpan[]`) from raw PDF bytes (`Uint8Array`),
 * keyed by `pageId` (`pageIds[pageIndex] ?? 'page-${pageIndex + 1}'`).
 *
 * Uses a pure-TypeScript PDF content-stream parser (`BT ... ET`, `Tm`/`Td`/`TD`, `Tf`, `Tj`/`TJ`,
 * literal `(...)`, hex `<...>`, UTF-16BE, and `/ToUnicode` CMap decoding) and seamlessly merges/falls back
 * with `pdfjs-dist` `page.getTextContent()` when available in browser environments.
 */
export async function extractNativeTextSpansFromPdfBytes(
  pdfBytes: Uint8Array,
  pageIds?: string[]
): Promise<Record<string, IPdfNativeTextSpan[]>> {
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const pages = doc.getPages();
  const effectivePageIds = pages.map((_, idx) => pageIds?.[idx] || `page-${idx + 1}`);
  const spansByPage: Record<string, IPdfNativeTextSpan[]> = {};

  let anyPageEmpty = false;

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const page = pages[pIdx];
    const pageId = effectivePageIds[pIdx];
    const mediaBox = page.getMediaBox();
    const contentsBytes = decodeContentsEntry(doc, page.node.Contents());
    const resourcesDict = page.node.Resources();

    const rawOps = parsePdfContentStreamTextOps(doc, contentsBytes, resourcesDict, mediaBox);
    const pageSpans: IPdfNativeTextSpan[] = rawOps.map((op, sIdx) => ({
      id: `native-${pageId}-${sIdx + 1}`,
      pageId,
      pageIndex: pIdx,
      text: op.text,
      left: op.left,
      top: op.top,
      width: op.width,
      height: op.height,
      fontSize: op.fontSize,
      suppressed: false,
    }));

    if (pageSpans.length === 0 && contentsBytes.byteLength > 0) {
      anyPageEmpty = true;
    }
    spansByPage[pageId] = pageSpans;
  }

  if (anyPageEmpty) {
    const pdfjsResult = await tryExtractViaPdfjsFallback(pdfBytes, effectivePageIds);
    if (pdfjsResult) {
      for (const pageId of effectivePageIds) {
        if ((spansByPage[pageId]?.length ?? 0) === 0 && (pdfjsResult[pageId]?.length ?? 0) > 0) {
          spansByPage[pageId] = pdfjsResult[pageId];
        }
      }
    }
  }

  return spansByPage;
}

export function rectsIntersect(
  a: { left: number; top: number; width: number; height: number },
  b: { left: number; top: number; width: number; height: number }
): boolean {
  const ax2 = a.left + a.width;
  const ay2 = a.top + a.height;
  const bx2 = b.left + b.width;
  const by2 = b.top + b.height;
  return !(ax2 <= b.left || a.left >= bx2 || ay2 <= b.top || a.top >= by2);
}

/**
 * Permanently strips top-level `Tj`/`TJ`/`'`/`"` text operations in a copied `PDFPage`'s content stream
 * whose rendered bounding box intersects any redaction rectangle or matches a suppressed native text span.
 */
export function stripPdfPageNativeTextInRects(
  doc: PDFDocument,
  page: PDFPage,
  stripRects: Array<{ left: number; top: number; width: number; height: number }>
): number {
  if (!stripRects.length) return 0;
  const contentsBytes = decodeContentsEntry(doc, page.node.Contents());
  if (contentsBytes.byteLength === 0) return 0;

  const mediaBox = page.getMediaBox();
  const ops = parsePdfContentStreamTextOps(doc, contentsBytes, page.node.Resources(), mediaBox, [1, 0, 0, 1, 0, 0], true);
  const matchingOps = ops.filter(
    (op) =>
      op.streamStartOffset !== undefined &&
      op.streamEndOffset !== undefined &&
      stripRects.some((r) => rectsIntersect(op, r))
  );

  if (matchingOps.length === 0) return 0;

  const sanitized = contentsBytes.slice();
  for (const op of matchingOps) {
    for (let i = op.streamStartOffset!; i < op.streamEndOffset!; i++) {
      if (sanitized[i] !== 0x0a && sanitized[i] !== 0x0d) {
        sanitized[i] = 0x20;
      }
    }
  }

  const newStream = doc.context.flateStream(sanitized);
  const newRef = doc.context.register(newStream);
  page.node.set(PDFName.of('Contents'), newRef);
  return matchingOps.length;
}

/**
 * Merges multiple PDF binaries (`Uint8Array[]`) in sequence into a single standard PDF binary.
 */
export async function mergePdfBytes(pdfList: Uint8Array[]): Promise<Uint8Array> {
  if (!Array.isArray(pdfList) || pdfList.length === 0) {
    throw new Error('[UniverPdfs] mergePdfBytes requires at least one PDF Uint8Array.');
  }
  const mergedDoc = await PDFDocument.create();
  for (const rawBytes of pdfList) {
    const srcDoc = await PDFDocument.load(rawBytes, { ignoreEncryption: true });
    const indices = srcDoc.getPageIndices();
    if (indices.length > 0) {
      const copiedPages = await mergedDoc.copyPages(srcDoc, indices);
      for (const page of copiedPages) {
        mergedDoc.addPage(page);
      }
    }
  }
  return await mergedDoc.save();
}

/**
 * Splits a PDF binary (`Uint8Array`) into multiple PDF binaries according to 1-based inclusive page ranges.
 */
export async function splitPdfBytes(
  pdfBytes: Uint8Array,
  ranges: Array<{ startPage: number; endPage: number }>
): Promise<Uint8Array[]> {
  if (!Array.isArray(ranges) || ranges.length === 0) {
    return [];
  }
  const srcDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const totalPages = srcDoc.getPageCount();
  const outputs: Uint8Array[] = [];

  for (const range of ranges) {
    const start = Math.floor(range.startPage);
    const end = Math.floor(range.endPage);
    if (start < 1 || end < start || start > totalPages) {
      throw new Error(
        `[UniverPdfs] Invalid 1-based page range [${range.startPage}..${range.endPage}] for document with ${totalPages} page(s).`
      );
    }
    const clampedEnd = Math.min(totalPages, end);
    const indices: number[] = [];
    for (let p = start; p <= clampedEnd; p++) {
      indices.push(p - 1);
    }
    const subDoc = await PDFDocument.create();
    const copiedPages = await subDoc.copyPages(srcDoc, indices);
    for (const page of copiedPages) {
      subDoc.addPage(page);
    }
    outputs.push(await subDoc.save());
  }

  return outputs;
}

/**
 * Parses a human-readable 1-based page range expression (e.g. `"1-3, 5, 8-"`, `"all"`, `"*"`)
 * against `totalPages` and returns deduplicated 1-based page numbers in specified order.
 */
export function parsePdfPageRange(rangeExpr: string, totalPages: number): number[] {
  if (totalPages <= 0) return [];
  const trimmed = (rangeExpr ?? '').trim();
  if (!trimmed || trimmed.toLowerCase() === 'all' || trimmed === '*') {
    return Array.from({ length: totalPages }, (_, i) => i + 1);
  }

  const out: number[] = [];
  const seen = new Set<number>();
  const addPage = (p: number) => {
    if (p < 1 || p > totalPages) {
      throw new Error(`[UniverPdfs] Page number ${p} is out of bounds (1..${totalPages}).`);
    }
    if (!seen.has(p)) {
      seen.add(p);
      out.push(p);
    }
  };

  const parts = trimmed.split(',').map((s) => s.trim()).filter(Boolean);
  for (const part of parts) {
    const rangeMatch = /^(\d+)\s*-\s*(\d*)$/.exec(part);
    if (rangeMatch) {
      const start = parseInt(rangeMatch[1], 10);
      const end = rangeMatch[2] ? parseInt(rangeMatch[2], 10) : totalPages;
      if (start < 1 || end < start || end > totalPages) {
        throw new Error(`[UniverPdfs] Invalid page range "${part}" for ${totalPages}-page document.`);
      }
      for (let p = start; p <= end; p++) {
        addPage(p);
      }
      continue;
    }
    if (/^\d+$/.test(part)) {
      addPage(parseInt(part, 10));
      continue;
    }
    throw new Error(`[UniverPdfs] Invalid page range token "${part}".`);
  }

  return out;
}

function resolveOneBasedPages(pages: string | number[], totalPages: number): number[] {
  if (typeof pages === 'string') {
    return parsePdfPageRange(pages, totalPages);
  }
  const seen = new Set<number>();
  const out: number[] = [];
  for (const raw of pages) {
    const p = Math.floor(raw);
    if (p < 1 || p > totalPages) {
      throw new Error(`[UniverPdfs] Page number ${raw} is out of bounds (1..${totalPages}).`);
    }
    if (!seen.has(p)) {
      seen.add(p);
      out.push(p);
    }
  }
  return out;
}

/**
 * Removes 1-based pages (`"2, 4-5"` or `[2, 4, 5]`) from a PDF binary and returns the new PDF bytes.
 */
export async function removePdfPagesBytes(
  pdfBytes: Uint8Array,
  pagesToRemove: string | number[]
): Promise<Uint8Array> {
  const srcDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const totalPages = srcDoc.getPageCount();
  const removeSet = new Set(resolveOneBasedPages(pagesToRemove, totalPages));
  const keepIndices: number[] = [];
  for (let p = 1; p <= totalPages; p++) {
    if (!removeSet.has(p)) {
      keepIndices.push(p - 1);
    }
  }
  if (keepIndices.length === 0) {
    throw new Error('[UniverPdfs] Cannot remove all pages from a PDF document.');
  }
  const outDoc = await PDFDocument.create();
  const copied = await outDoc.copyPages(srcDoc, keepIndices);
  for (const page of copied) {
    outDoc.addPage(page);
  }
  return await outDoc.save();
}

/**
 * Inserts pages from `insertPdfBytes` into `basePdfBytes` at 0-based `atPageIndex` (defaults to appending at the end).
 */
export async function insertPdfPagesBytes(
  basePdfBytes: Uint8Array,
  insertPdfBytes: Uint8Array,
  atPageIndex?: number,
  sourcePages?: string | number[]
): Promise<Uint8Array> {
  const baseDoc = await PDFDocument.load(basePdfBytes, { ignoreEncryption: true });
  const insertDoc = await PDFDocument.load(insertPdfBytes, { ignoreEncryption: true });
  const baseCount = baseDoc.getPageCount();
  const insertTotal = insertDoc.getPageCount();
  const targetIdx =
    atPageIndex === undefined ? baseCount : Math.max(0, Math.min(baseCount, Math.floor(atPageIndex)));

  const srcOneBased = sourcePages
    ? resolveOneBasedPages(sourcePages, insertTotal)
    : Array.from({ length: insertTotal }, (_, i) => i + 1);

  const outDoc = await PDFDocument.create();
  const beforeIndices = Array.from({ length: targetIdx }, (_, i) => i);
  const afterIndices = Array.from({ length: baseCount - targetIdx }, (_, i) => targetIdx + i);

  if (beforeIndices.length > 0) {
    for (const pg of await outDoc.copyPages(baseDoc, beforeIndices)) {
      outDoc.addPage(pg);
    }
  }
  if (srcOneBased.length > 0) {
    for (const pg of await outDoc.copyPages(insertDoc, srcOneBased.map((p) => p - 1))) {
      outDoc.addPage(pg);
    }
  }
  if (afterIndices.length > 0) {
    for (const pg of await outDoc.copyPages(baseDoc, afterIndices)) {
      outDoc.addPage(pg);
    }
  }
  return await outDoc.save();
}

/**
 * Rotates specified 1-based pages (or all pages when omitted) in a PDF binary by `angleDeg` (`90 | 180 | 270 | -90 | 0`).
 * By default adds `angleDeg` to existing page rotation (`relative !== false`), or sets absolute rotation when `relative: false`.
 */
export async function rotatePdfPagesBytes(
  pdfBytes: Uint8Array,
  angleDeg: 0 | 90 | 180 | 270 | -90,
  pages?: string | number[],
  options?: { relative?: boolean }
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const totalPages = doc.getPageCount();
  const targets = pages
    ? resolveOneBasedPages(pages, totalPages)
    : Array.from({ length: totalPages }, (_, i) => i + 1);
  const isRelative = options?.relative !== false;

  for (const pNum of targets) {
    const page = doc.getPage(pNum - 1);
    const curAngle = page.getRotation().angle || 0;
    const nextAngle = isRelative
      ? (((curAngle + angleDeg) % 360) + 360) % 360
      : (((angleDeg % 360) + 360) % 360);
    page.setRotation(degrees(nextAngle));
  }
  return await doc.save();
}

/**
 * Moves a single 1-based page from `fromPage` to `toPage` in a PDF binary.
 */
export async function movePdfPageBytes(
  pdfBytes: Uint8Array,
  fromPage: number,
  toPage: number
): Promise<Uint8Array> {
  const srcDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const totalPages = srcDoc.getPageCount();
  const fromIdx = Math.floor(fromPage) - 1;
  const toIdx = Math.floor(toPage) - 1;
  if (fromIdx < 0 || fromIdx >= totalPages || toIdx < 0 || toIdx >= totalPages) {
    throw new Error(
      `[UniverPdfs] movePdfPageBytes indices (${fromPage} -> ${toPage}) out of bounds (1..${totalPages}).`
    );
  }
  if (fromIdx === toIdx) {
    return await srcDoc.save();
  }

  const order = Array.from({ length: totalPages }, (_, i) => i);
  const [moved] = order.splice(fromIdx, 1);
  order.splice(toIdx, 0, moved);

  const outDoc = await PDFDocument.create();
  for (const pg of await outDoc.copyPages(srcDoc, order)) {
    outDoc.addPage(pg);
  }
  return await outDoc.save();
}

export type IPdfOrganizePageSpec =
  | number
  | {
      /** 1-based page number from source PDF */
      pageNumber: number;
      /** Absolute clockwise rotation override (`0 | 90 | 180 | 270`) */
      rotation?: 0 | 90 | 180 | 270;
      /** Relative clockwise rotation delta (`90 | 180 | 270 | -90`) */
      addRotation?: number;
    };

export type IPdfOrganizeAction =
  | { type: 'remove'; pages: string | number[] }
  | { type: 'rotate'; angle: 0 | 90 | 180 | 270 | -90; pages?: string | number[]; relative?: boolean }
  | { type: 'move'; fromPage: number; toPage: number }
  | { type: 'duplicate'; pageNumber: number; insertAfter?: boolean };

/**
 * Reorganizes a PDF binary in a single atomic pass (reordering, duplicating, deleting, and rotating pages)
 * via either a declarative 1-based page plan (`[3, 1, { pageNumber: 2, rotation: 90 }]`) or sequential actions.
 */
export async function organizePdfBytes(
  pdfBytes: Uint8Array,
  planOrOptions:
    | IPdfOrganizePageSpec[]
    | { pages?: IPdfOrganizePageSpec[]; actions?: IPdfOrganizeAction[] }
): Promise<Uint8Array> {
  if (!Array.isArray(planOrOptions) && planOrOptions.actions?.length) {
    let working = pdfBytes;
    for (const act of planOrOptions.actions) {
      if (act.type === 'remove') {
        working = await removePdfPagesBytes(working, act.pages);
      } else if (act.type === 'rotate') {
        working = await rotatePdfPagesBytes(working, act.angle, act.pages, { relative: act.relative });
      } else if (act.type === 'move') {
        working = await movePdfPageBytes(working, act.fromPage, act.toPage);
      } else if (act.type === 'duplicate') {
        const doc = await PDFDocument.load(working, { ignoreEncryption: true });
        const total = doc.getPageCount();
        const p = Math.floor(act.pageNumber);
        if (p < 1 || p > total) {
          throw new Error(`[UniverPdfs] Cannot duplicate page ${act.pageNumber} (1..${total}).`);
        }
        const plan: number[] = [];
        for (let i = 1; i <= total; i++) {
          if (i === p && act.insertAfter === false) plan.push(p);
          plan.push(i);
          if (i === p && act.insertAfter !== false) plan.push(p);
        }
        working = await organizePdfBytes(working, plan);
      }
    }
    if (!planOrOptions.pages) {
      return working;
    }
    return organizePdfBytes(working, planOrOptions.pages);
  }

  const pageSpecs = Array.isArray(planOrOptions) ? planOrOptions : (planOrOptions.pages ?? []);
  if (pageSpecs.length === 0) {
    throw new Error('[UniverPdfs] organizePdfBytes requires at least one output page specification.');
  }

  const srcDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const totalPages = srcDoc.getPageCount();
  const outDoc = await PDFDocument.create();

  for (const spec of pageSpecs) {
    const pNum = typeof spec === 'number' ? Math.floor(spec) : Math.floor(spec.pageNumber);
    if (pNum < 1 || pNum > totalPages) {
      throw new Error(`[UniverPdfs] organizePdfBytes pageNumber ${pNum} out of bounds (1..${totalPages}).`);
    }
    const [copiedPage] = await outDoc.copyPages(srcDoc, [pNum - 1]);
    if (typeof spec === 'object') {
      if (spec.rotation !== undefined) {
        const absAngle = (((spec.rotation % 360) + 360) % 360);
        copiedPage.setRotation(degrees(absAngle));
      } else if (spec.addRotation !== undefined) {
        const curAngle = copiedPage.getRotation().angle || 0;
        const nextAngle = (((curAngle + spec.addRotation) % 360) + 360) % 360;
        copiedPage.setRotation(degrees(nextAngle));
      }
    }
    outDoc.addPage(copiedPage);
  }

  return await outDoc.save();
}

export interface IPdfParseRangeSpecOptions {
  everyNPages?: number;
}

export interface IPdfSplitUnitPart {
  label: string;
  pageIndices: number[];
  unit: IPdfUnitData;
}

export interface IPdfSplitBytesPart {
  label: string;
  pageCount: number;
  bytes: Uint8Array;
}

export function formatPdfPageIndicesLabel(pageIndices: number[]): string {
  if (pageIndices.length === 0) return '';
  const runs: string[] = [];
  let runStart = pageIndices[0] + 1;
  let runPrev = runStart;

  for (let i = 1; i < pageIndices.length; i++) {
    const p = pageIndices[i] + 1;
    if (p === runPrev + 1) {
      runPrev = p;
    } else {
      runs.push(runStart === runPrev ? `${runStart}` : `${runStart}-${runPrev}`);
      runStart = p;
      runPrev = p;
    }
  }
  runs.push(runStart === runPrev ? `${runStart}` : `${runStart}-${runPrev}`);
  return runs.join(',');
}

function chunkEveryNIndices(indices: number[], everyNPages: number): number[][] {
  const step = Math.floor(everyNPages);
  if (!Number.isFinite(step) || step < 1) {
    throw new Error(`[UniverPdfs] everyNPages must be an integer >= 1, received ${everyNPages}.`);
  }
  const chunks: number[][] = [];
  for (let i = 0; i < indices.length; i += step) {
    chunks.push(indices.slice(i, i + step));
  }
  return chunks;
}

/**
 * Parses a page-range split specification into an array of 0-based page index groups (`number[][]`).
 *
 * Supported formats:
 * - Comma/semicolon-separated 1-based groups: `"1-3, 5, 7-9"` -> `[[0, 1, 2], [4], [6, 7, 8]]`
 * - Combined non-contiguous group with `+`: `"1-2+5, 3-4"` -> `[[0, 1, 4], [2, 3]]`
 * - Open-ended trailing range: `"4-"` -> `[[3, ..., totalPages - 1]]`
 * - Parity keywords: `"odd"` -> `[[0, 2, 4, ...]]`, `"even"` -> `[[1, 3, 5, ...]]`, `"all"` / `"*"`
 * - Fixed-size chunking: `"every:2"` / `"every 2"` / `"every2"` / `"single"` or `options.everyNPages`
 */
export function parsePdfPageRangeSpec(
  spec: string,
  totalPages: number,
  options?: IPdfParseRangeSpecOptions
): number[][] {
  if (totalPages <= 0) return [];
  const allZeroBased = Array.from({ length: totalPages }, (_, i) => i);

  if (options?.everyNPages !== undefined) {
    const trimmedForChunk = (spec ?? '').trim();
    if (!trimmedForChunk || /^(all|\*|every.*)$/i.test(trimmedForChunk)) {
      return chunkEveryNIndices(allZeroBased, options.everyNPages);
    }
    const baseFlat = parsePdfPageRangeSpec(trimmedForChunk, totalPages).flat();
    return chunkEveryNIndices(baseFlat, options.everyNPages);
  }

  const trimmed = (spec ?? '').trim();
  if (!trimmed || trimmed.toLowerCase() === 'all' || trimmed === '*') {
    return [allZeroBased];
  }

  const everyMatch =
    /^every[\s:_-]*(\d+)(?:\s*pages?)?$/i.exec(trimmed) ??
    /^(\d+)\s*n$/i.exec(trimmed);
  if (everyMatch) {
    const step = parseInt(everyMatch[1], 10);
    return chunkEveryNIndices(allZeroBased, step);
  }
  if (/^(single|each)$/i.test(trimmed)) {
    return chunkEveryNIndices(allZeroBased, 1);
  }

  const parseSingleClause = (clause: string): number[] => {
    const lower = clause.toLowerCase();
    if (lower === 'all' || lower === '*') {
      return [...allZeroBased];
    }
    if (lower === 'odd') {
      const odds: number[] = [];
      for (let p = 1; p <= totalPages; p += 2) odds.push(p - 1);
      return odds;
    }
    if (lower === 'even') {
      const evens: number[] = [];
      for (let p = 2; p <= totalPages; p += 2) evens.push(p - 1);
      return evens;
    }

    const group: number[] = [];
    const seen = new Set<number>();
    const pushZeroBased = (oneBased: number) => {
      if (oneBased < 1 || oneBased > totalPages) {
        throw new Error(
          `[UniverPdfs] Page number ${oneBased} is out of bounds (1..${totalPages}).`
        );
      }
      const zeroIdx = oneBased - 1;
      if (!seen.has(zeroIdx)) {
        seen.add(zeroIdx);
        group.push(zeroIdx);
      }
    };

    const subTokens = clause
      .split('+')
      .map((s) => s.trim())
      .filter(Boolean);

    for (const sub of subTokens) {
      const rangeMatch = /^(\d+)\s*-\s*(\d*)$/.exec(sub);
      if (rangeMatch) {
        const start = parseInt(rangeMatch[1], 10);
        const end = rangeMatch[2] ? parseInt(rangeMatch[2], 10) : totalPages;
        if (start < 1 || end < start || end > totalPages) {
          throw new Error(
            `[UniverPdfs] Invalid page range "${sub}" for ${totalPages}-page document.`
          );
        }
        for (let p = start; p <= end; p++) {
          pushZeroBased(p);
        }
        continue;
      }
      if (/^\d+$/.test(sub)) {
        pushZeroBased(parseInt(sub, 10));
        continue;
      }
      throw new Error(`[UniverPdfs] Invalid page range token "${sub}".`);
    }

    return group;
  };

  const clauses = trimmed
    .split(/[,;]/)
    .map((s) => s.trim())
    .filter(Boolean);

  const groups: number[][] = [];
  for (const clause of clauses) {
    const parsed = parseSingleClause(clause);
    if (parsed.length > 0) {
      groups.push(parsed);
    }
  }
  return groups;
}

function resolveMultiSpecGroups(
  specs: string[],
  totalPages: number,
  everyNPages?: number
): Array<{ label: string; pageIndices: number[] }> {
  if (totalPages <= 0) return [];
  if (everyNPages !== undefined && (!specs || specs.length === 0)) {
    return parsePdfPageRangeSpec('', totalPages, { everyNPages }).map((pageIndices) => ({
      label: formatPdfPageIndicesLabel(pageIndices),
      pageIndices,
    }));
  }
  if (!Array.isArray(specs) || specs.length === 0) {
    return [];
  }
  if (specs.length === 1) {
    const groups = parsePdfPageRangeSpec(
      specs[0],
      totalPages,
      everyNPages !== undefined ? { everyNPages } : undefined
    );
    return groups.map((pageIndices) => ({
      label: formatPdfPageIndicesLabel(pageIndices),
      pageIndices,
    }));
  }

  const resolved: Array<{ label: string; pageIndices: number[] }> = [];
  for (const rawSpec of specs) {
    const trimmed = (rawSpec ?? '').trim();
    if (!trimmed) continue;
    const isChunkExpr =
      /^every[\s:_-]*\d+/i.test(trimmed) ||
      /^\d+\s*n$/i.test(trimmed) ||
      /^(single|each)$/i.test(trimmed);
    const subGroups = parsePdfPageRangeSpec(trimmed, totalPages);
    if (isChunkExpr) {
      for (const grp of subGroups) {
        resolved.push({ label: formatPdfPageIndicesLabel(grp), pageIndices: grp });
      }
    } else if (subGroups.length === 1) {
      resolved.push({
        label: formatPdfPageIndicesLabel(subGroups[0]),
        pageIndices: subGroups[0],
      });
    } else if (subGroups.length > 1) {
      const merged: number[] = [];
      const seen = new Set<number>();
      for (const g of subGroups) {
        for (const idx of g) {
          if (!seen.has(idx)) {
            seen.add(idx);
            merged.push(idx);
          }
        }
      }
      if (merged.length > 0) {
        resolved.push({
          label: formatPdfPageIndicesLabel(merged),
          pageIndices: merged,
        });
      }
    }
  }
  return resolved;
}

function remapBookmarksForSplit(
  bookmarks: IPdfBookmarkItem[] | undefined,
  oldIdxToNewIdx: Map<number, number>
): IPdfBookmarkItem[] {
  if (!bookmarks?.length) return [];
  const out: IPdfBookmarkItem[] = [];
  for (const bm of bookmarks) {
    const remappedChildren = remapBookmarksForSplit(bm.children, oldIdxToNewIdx);
    const mappedIdx = oldIdxToNewIdx.get(bm.pageIndex);
    if (mappedIdx !== undefined) {
      out.push({
        ...Tools.deepClone(bm),
        pageIndex: mappedIdx,
        ...(remappedChildren.length > 0 ? { children: remappedChildren } : { children: undefined }),
      });
    } else if (remappedChildren.length > 0) {
      out.push(...remappedChildren);
    }
  }
  return out;
}

/**
 * Splits an `IPdfUnitData` snapshot into standalone `IPdfUnitData` units according to page-range specs.
 */
export function splitPdfUnitByRanges(
  unitData: IPdfUnitData,
  specs: string[],
  options?: IPdfParseRangeSpecOptions
): IPdfSplitUnitPart[] {
  const srcPageOrder = unitData.document.pageOrder ?? [];
  const totalPages = srcPageOrder.length;
  const groups = resolveMultiSpecGroups(specs, totalPages, options?.everyNPages);
  const srcNativeSpans =
    unitData.metadata?.nativeTextSpansByPage ?? unitData.editState.nativeTextSpansByPage ?? {};
  const srcBookmarks = unitData.bookmarks ?? unitData.metadata?.bookmarks;

  return groups.map(({ label, pageIndices }, partIdx) => {
    const pages: Record<string, IPdfPage> = {};
    const pageOrder: string[] = [];
    const elementsByPage: Record<string, Record<string, IPdfPageElement>> = {};
    const elementOrderByPage: Record<string, string[]> = {};
    const nativeTextSpansByPage: Record<string, IPdfNativeTextSpan[]> = {};
    const oldIdxToNewIdx = new Map<number, number>();
    const usedPageIds = new Set<string>();

    pageIndices.forEach((origIdx, newIdx) => {
      if (!oldIdxToNewIdx.has(origIdx)) {
        oldIdxToNewIdx.set(origIdx, newIdx);
      }
      const origPageId = srcPageOrder[origIdx];
      const origPage = unitData.document.pages[origPageId];
      const targetPageId = usedPageIds.has(origPageId)
        ? `${origPageId}-copy-${generateRandomId(4)}`
        : origPageId;
      usedPageIds.add(targetPageId);
      pageOrder.push(targetPageId);

      pages[targetPageId] = {
        ...(origPage ? Tools.deepClone(origPage) : { id: targetPageId }),
        id: targetPageId,
        sourcePageNumber: origPage?.sourcePageNumber ?? origIdx + 1,
      };

      const origEls = unitData.editState.elementsByPage[origPageId] ?? {};
      const origOrder = unitData.editState.elementOrderByPage[origPageId] ?? Object.keys(origEls);
      elementsByPage[targetPageId] = Tools.deepClone(origEls);
      elementOrderByPage[targetPageId] = [...origOrder];

      const origSpans = srcNativeSpans[origPageId] ?? [];
      if (origSpans.length > 0) {
        nativeTextSpansByPage[targetPageId] = origSpans.map((sp) => ({
          ...Tools.deepClone(sp),
          pageId: targetPageId,
          pageIndex: newIdx,
        }));
      }
    });

    const firstPage = pageOrder[0] ? pages[pageOrder[0]] : undefined;
    const remappedBookmarks = remapBookmarksForSplit(srcBookmarks, oldIdxToNewIdx);
    const nextMetadata = Tools.deepClone(unitData.metadata ?? {});
    if (Object.keys(nativeTextSpansByPage).length > 0) {
      nextMetadata.nativeTextSpansByPage = Tools.deepClone(nativeTextSpansByPage);
    } else {
      delete nextMetadata.nativeTextSpansByPage;
    }
    if (remappedBookmarks.length > 0) {
      nextMetadata.bookmarks = Tools.deepClone(remappedBookmarks);
    } else {
      delete nextMetadata.bookmarks;
    }

    const splitUnit: IPdfUnitData = {
      ...Tools.deepClone(unitData),
      id: `${unitData.id || 'pdf'}-split-${partIdx + 1}-${generateRandomId(4)}`,
      rev: 1,
      name: `${unitData.name || 'Document'} (P${label})`,
      document: {
        ...Tools.deepClone(unitData.document),
        pageSize: Tools.deepClone(firstPage?.pageSize ?? unitData.document.pageSize),
        pages,
        pageOrder,
      },
      editState: {
        elementsByPage,
        elementOrderByPage,
        ...(unitData.editState.suppressedSourceIds
          ? { suppressedSourceIds: [...unitData.editState.suppressedSourceIds] }
          : {}),
        ...(Object.keys(nativeTextSpansByPage).length > 0
          ? { nativeTextSpansByPage: Tools.deepClone(nativeTextSpansByPage) }
          : {}),
      },
      ...(remappedBookmarks.length > 0 ? { bookmarks: remappedBookmarks } : { bookmarks: undefined }),
      metadata: nextMetadata,
    };

    return {
      label,
      pageIndices: [...pageIndices],
      unit: splitUnit,
    };
  });
}

/**
 * Splits an arbitrary PDF binary (`Uint8Array`, including password-encrypted PDFs when `options.password` is supplied)
 * into standalone valid PDF binaries using `pdf-lib` `copyPages`.
 */
export async function splitPdfBytesByRanges(
  pdfBytes: Uint8Array,
  specs: string[],
  options?: { password?: string; everyNPages?: number }
): Promise<IPdfSplitBytesPart[]> {
  const decryptedBytes = await verifyAndDecryptPdfBytes(pdfBytes, options?.password);
  const srcDoc = await PDFDocument.load(decryptedBytes, { ignoreEncryption: true });
  const totalPages = srcDoc.getPageCount();
  const groups = resolveMultiSpecGroups(specs, totalPages, options?.everyNPages);
  const outputs: IPdfSplitBytesPart[] = [];

  for (const { label, pageIndices } of groups) {
    const subDoc = await PDFDocument.create();
    const copiedPages = await subDoc.copyPages(srcDoc, pageIndices);
    for (const page of copiedPages) {
      subDoc.addPage(page);
    }
    const bytes = await subDoc.save();
    outputs.push({
      label,
      pageCount: pageIndices.length,
      bytes,
    });
  }

  return outputs;
}
