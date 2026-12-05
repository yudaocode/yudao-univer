import type {
  ICellData,
  IStyleData,
  IWorkbookData,
  IWorksheetData,
  Nullable,
} from '@univerjs/core';
import type {
  ISheetImageResolvedPayload,
  ISheetPhysicalPageSlice,
  ISheetPrintConfig,
  SheetPrintPaperPreset,
} from '../types/sheet-report';
import {
  applyQrCenterLogoQuietZone,
  buildFivePointStarPolygonPoints,
  computeQrCenterLogoQuietBox,
  decodeDataUriImageSync,
  encodeIndustrialBarcodeGeometry,
  encodeQrCodeMatrix,
  mixColorWithWhiteHex,
  normalizeSheetProgressPercent,
} from '../utils/sheet-barcode-encoder';
import {
  evaluateWorksheetConditionalVisuals,
  type ISheetEvaluatedIcon,
} from '../utils/sheet-conditional-and-views';
import {
  compileWorkbookWithDataset,
  evaluateBasicSheetFormulas,
  parseA1Range,
} from '../utils/sheet-dataset-engine';
import {
  evaluatePageScopedExpressionsOnPages,
  formatPrintHeaderFooterSlots,
  rowHasPageScopedExpression,
} from '../utils/sheet-page-and-conditions';
import { formatCnMoney, getCellYudaoMeta } from '../utils/sheet-pro-analytics';

export interface ISheetPdfExportOptions {
  data?: Record<string, unknown>;
  sheetId?: string;
  printConfig?: Partial<ISheetPrintConfig>;
  paperOrientation?: import('../types/sheet-report').SheetPrintPaperOrientation;
  repeatHeaderRow?: number | null;
  watermarkText?: string;
  headerTitle?: string;
  showGridlines?: boolean;
  /** Pre-resolved external/async images keyed by original cell/config URL */
  resolvedImages?: Map<string, ISheetImageResolvedPayload>;
}

interface IPdfEmbeddedImage {
  name: string;
  width: number;
  height: number;
  dictExtra: string;
  streamBytes: Uint8Array;
}

function inflateRawDeflateSync(data: Uint8Array): Uint8Array | null {
  let bitPos = 0;
  const totalBits = data.length * 8;
  const readBits = (n: number): number => {
    let val = 0;
    for (let i = 0; i < n; i++) {
      if (bitPos >= totalBits) return 0;
      const byteIdx = bitPos >>> 3;
      const bitIdx = bitPos & 7;
      val |= ((data[byteIdx] >>> bitIdx) & 1) << i;
      bitPos++;
    }
    return val;
  };
  const buildTree = (lengths: number[]) => {
    const maxBits = lengths.reduce((m, v) => (v > m ? v : m), 0);
    const blCount = new Int32Array(maxBits + 1);
    for (const l of lengths) if (l > 0) blCount[l]++;
    const nextCode = new Int32Array(maxBits + 1);
    let code = 0;
    for (let bits = 1; bits <= maxBits; bits++) {
      code = (code + blCount[bits - 1]) << 1;
      nextCode[bits] = code;
    }
    const map = new Map<number, number>();
    for (let sym = 0; sym < lengths.length; sym++) {
      const len = lengths[sym];
      if (len > 0) {
        const c = nextCode[len]++;
        map.set((len << 16) | c, sym);
      }
    }
    return { map, maxBits };
  };
  const decodeSym = (tree: { map: Map<number, number>; maxBits: number }): number => {
    let code = 0;
    for (let len = 1; len <= tree.maxBits; len++) {
      code = (code << 1) | readBits(1);
      const hit = tree.map.get((len << 16) | code);
      if (hit !== undefined) return hit;
    }
    return -1;
  };

  const fixedLitLengths = new Array<number>(288);
  for (let i = 0; i <= 143; i++) fixedLitLengths[i] = 8;
  for (let i = 144; i <= 255; i++) fixedLitLengths[i] = 9;
  for (let i = 256; i <= 279; i++) fixedLitLengths[i] = 7;
  for (let i = 280; i <= 287; i++) fixedLitLengths[i] = 8;
  const fixedDistLengths = new Array<number>(32).fill(5);
  const fixedLitTree = buildTree(fixedLitLengths);
  const fixedDistTree = buildTree(fixedDistLengths);

  const lenBase = [
    3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
    35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258,
  ];
  const lenExtra = [
    0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
    3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
  ];
  const distBase = [
    1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
    257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
  ];
  const distExtra = [
    0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
    7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
  ];
  const clOrder = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

  const out: number[] = [];
  let bfinal = 0;
  while (!bfinal && bitPos < totalBits) {
    bfinal = readBits(1);
    const btype = readBits(2);
    if (btype === 0) {
      bitPos = (bitPos + 7) & ~7;
      const byteIdx = bitPos >>> 3;
      if (byteIdx + 4 > data.length) return null;
      const len = data[byteIdx] | (data[byteIdx + 1] << 8);
      bitPos += 32;
      const start = bitPos >>> 3;
      if (start + len > data.length) return null;
      for (let i = 0; i < len; i++) out.push(data[start + i]);
      bitPos += len * 8;
    } else if (btype === 1 || btype === 2) {
      let litTree = fixedLitTree;
      let distTree = fixedDistTree;
      if (btype === 2) {
        const hlit = readBits(5) + 257;
        const hdist = readBits(5) + 1;
        const hclen = readBits(4) + 4;
        const clLengths = new Array<number>(19).fill(0);
        for (let i = 0; i < hclen; i++) clLengths[clOrder[i]] = readBits(3);
        const clTree = buildTree(clLengths);
        const allLengths: number[] = [];
        while (allLengths.length < hlit + hdist) {
          const s = decodeSym(clTree);
          if (s < 0) return null;
          if (s < 16) {
            allLengths.push(s);
          } else if (s === 16) {
            const rep = readBits(2) + 3;
            const prev = allLengths[allLengths.length - 1] ?? 0;
            for (let k = 0; k < rep; k++) allLengths.push(prev);
          } else if (s === 17) {
            const rep = readBits(3) + 3;
            for (let k = 0; k < rep; k++) allLengths.push(0);
          } else {
            const rep = readBits(7) + 11;
            for (let k = 0; k < rep; k++) allLengths.push(0);
          }
        }
        litTree = buildTree(allLengths.slice(0, hlit));
        distTree = buildTree(allLengths.slice(hlit, hlit + hdist));
      }
      while (true) {
        const sym = decodeSym(litTree);
        if (sym < 0) return null;
        if (sym === 256) break;
        if (sym < 256) {
          out.push(sym);
        } else {
          const lIdx = sym - 257;
          if (lIdx < 0 || lIdx >= lenBase.length) return null;
          const length = lenBase[lIdx] + readBits(lenExtra[lIdx]);
          const dSym = decodeSym(distTree);
          if (dSym < 0 || dSym >= distBase.length) return null;
          const dist = distBase[dSym] + readBits(distExtra[dSym]);
          if (dist <= 0 || dist > out.length) return null;
          for (let k = 0; k < length; k++) {
            out.push(out[out.length - dist]);
          }
        }
      }
    } else {
      return null;
    }
  }
  return new Uint8Array(out);
}

function buildPdfEmbeddedImagePayload(
  name: string,
  payload: ISheetImageResolvedPayload
): IPdfEmbeddedImage | null {
  const bytes = payload.bytes;
  if (!bytes || bytes.length < 16) return null;

  // 1. JPEG (`/DCTDecode`)
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    let colorSpace = '/DeviceRGB';
    let pos = 2;
    while (pos + 9 < bytes.length) {
      if (bytes[pos] !== 0xff) {
        pos++;
        continue;
      }
      const marker = bytes[pos + 1];
      if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
        const comps = bytes[pos + 9];
        if (comps === 1) colorSpace = '/DeviceGray';
        else if (comps === 4) colorSpace = '/DeviceCMYK';
        break;
      }
      const segLen = (bytes[pos + 2] << 8) | bytes[pos + 3];
      if (segLen < 2) break;
      pos += 2 + segLen;
    }
    return {
      name,
      width: Math.max(1, payload.width ?? 64),
      height: Math.max(1, payload.height ?? 64),
      dictExtra: `/ColorSpace ${colorSpace} /BitsPerComponent 8 /Filter /DCTDecode`,
      streamBytes: bytes,
    };
  }

  // 2. PNG (`0x89 50 4E 47`)
  if (
    bytes.length >= 33 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const width = view.getUint32(16, false) || Math.max(1, payload.width ?? 64);
    const height = view.getUint32(20, false) || Math.max(1, payload.height ?? 64);
    const bitDepth = bytes[24];
    const colorType = bytes[25];
    const idatParts: Uint8Array[] = [];
    let plteBytes: Uint8Array | null = null;
    let pos = 8;
    while (pos + 12 <= bytes.length) {
      const cLen = view.getUint32(pos, false);
      const cType =
        String.fromCharCode(bytes[pos + 4]) +
        String.fromCharCode(bytes[pos + 5]) +
        String.fromCharCode(bytes[pos + 6]) +
        String.fromCharCode(bytes[pos + 7]);
      const dataStart = pos + 8;
      if (dataStart + cLen > bytes.length) break;
      if (cType === 'IDAT') {
        idatParts.push(bytes.subarray(dataStart, dataStart + cLen));
      } else if (cType === 'PLTE') {
        plteBytes = bytes.subarray(dataStart, dataStart + cLen);
      } else if (cType === 'IEND') {
        break;
      }
      pos = dataStart + cLen + 4;
    }
    if (idatParts.length === 0) return null;
    const totalIdat = idatParts.reduce((s, p) => s + p.length, 0);
    const idat = new Uint8Array(totalIdat);
    let off = 0;
    for (const p of idatParts) {
      idat.set(p, off);
      off += p.length;
    }

    if ((colorType === 2 || colorType === 0) && bitDepth === 8) {
      const colors = colorType === 2 ? 3 : 1;
      const cs = colorType === 2 ? '/DeviceRGB' : '/DeviceGray';
      return {
        name,
        width,
        height,
        dictExtra: `/ColorSpace ${cs} /BitsPerComponent 8 /Filter /FlateDecode /DecodeParms << /Predictor 15 /Colors ${colors} /BitsPerComponent 8 /Columns ${width} >>`,
        streamBytes: idat,
      };
    }

    if (colorType === 3 && plteBytes && plteBytes.length >= 3) {
      const maxIndex = Math.min(255, Math.floor(plteBytes.length / 3) - 1);
      let hexPlte = '';
      for (let i = 0; i < (maxIndex + 1) * 3; i++) {
        hexPlte += plteBytes[i].toString(16).padStart(2, '0').toUpperCase();
      }
      return {
        name,
        width,
        height,
        dictExtra: `/ColorSpace [/Indexed /DeviceRGB ${maxIndex} <${hexPlte}>] /BitsPerComponent ${bitDepth} /Filter /FlateDecode /DecodeParms << /Predictor 15 /Colors 1 /BitsPerComponent ${bitDepth} /Columns ${width} >>`,
        streamBytes: idat,
      };
    }

    // RGBA (`colorType === 6`) or Gray+Alpha (`colorType === 4`) with 8-bit depth: unfilter & composite onto white RGB
    if ((colorType === 6 || colorType === 4) && bitDepth === 8 && idat.length > 6) {
      const rawDeflate = idat.subarray(2, idat.length - 4);
      const rawScanlines = inflateRawDeflateSync(rawDeflate);
      const bpp = colorType === 6 ? 4 : 2;
      const stride = width * bpp;
      if (rawScanlines && rawScanlines.length >= height * (1 + stride)) {
        const rgb = new Uint8Array(width * height * 3);
        const prevLine = new Uint8Array(stride);
        const curLine = new Uint8Array(stride);
        const paeth = (a: number, b: number, c: number) => {
          const p = a + b - c;
          const pa = Math.abs(p - a);
          const pb = Math.abs(p - b);
          const pc = Math.abs(p - c);
          if (pa <= pb && pa <= pc) return a;
          return pb <= pc ? b : c;
        };
        for (let y = 0; y < height; y++) {
          const rowOff = y * (1 + stride);
          const filterType = rawScanlines[rowOff];
          for (let i = 0; i < stride; i++) {
            const xByte = rawScanlines[rowOff + 1 + i];
            const left = i >= bpp ? curLine[i - bpp] : 0;
            const up = prevLine[i];
            const upLeft = i >= bpp ? prevLine[i - bpp] : 0;
            if (filterType === 1) curLine[i] = (xByte + left) & 0xff;
            else if (filterType === 2) curLine[i] = (xByte + up) & 0xff;
            else if (filterType === 3) curLine[i] = (xByte + ((left + up) >>> 1)) & 0xff;
            else if (filterType === 4) curLine[i] = (xByte + paeth(left, up, upLeft)) & 0xff;
            else curLine[i] = xByte;
          }
          prevLine.set(curLine);
          for (let x = 0; x < width; x++) {
            const dst = (y * width + x) * 3;
            if (colorType === 6) {
              const src = x * 4;
              const a = curLine[src + 3] / 255;
              rgb[dst] = Math.round(curLine[src] * a + 255 * (1 - a));
              rgb[dst + 1] = Math.round(curLine[src + 1] * a + 255 * (1 - a));
              rgb[dst + 2] = Math.round(curLine[src + 2] * a + 255 * (1 - a));
            } else {
              const src = x * 2;
              const a = curLine[src + 1] / 255;
              const g = Math.round(curLine[src] * a + 255 * (1 - a));
              rgb[dst] = g;
              rgb[dst + 1] = g;
              rgb[dst + 2] = g;
            }
          }
        }
        return {
          name,
          width,
          height,
          dictExtra: `/ColorSpace /DeviceRGB /BitsPerComponent 8`,
          streamBytes: rgb,
        };
      }
    }
  }

  return null;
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

function buildPdfRoundedRectPath(x: number, y: number, w: number, h: number, radius: number): string {
  const r = Math.max(0, Math.min(radius, w / 2, h / 2));
  if (r <= 0.2) {
    return `${x.toFixed(2)} ${y.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re`;
  }
  const k = 0.55228475 * r;
  const x0 = x;
  const y0 = y;
  const x1 = x + w;
  const y1 = y + h;
  return [
    `${(x0 + r).toFixed(2)} ${y0.toFixed(2)} m`,
    `${(x1 - r).toFixed(2)} ${y0.toFixed(2)} l`,
    `${(x1 - r + k).toFixed(2)} ${y0.toFixed(2)} ${x1.toFixed(2)} ${(y0 + r - k).toFixed(2)} ${x1.toFixed(2)} ${(y0 + r).toFixed(2)} c`,
    `${x1.toFixed(2)} ${(y1 - r).toFixed(2)} l`,
    `${x1.toFixed(2)} ${(y1 - r + k).toFixed(2)} ${(x1 - r + k).toFixed(2)} ${y1.toFixed(2)} ${(x1 - r).toFixed(2)} ${y1.toFixed(2)} c`,
    `${(x0 + r).toFixed(2)} ${y1.toFixed(2)} l`,
    `${(x0 + r - k).toFixed(2)} ${y1.toFixed(2)} ${x0.toFixed(2)} ${(y1 - r + k).toFixed(2)} ${x0.toFixed(2)} ${(y1 - r).toFixed(2)} c`,
    `${x0.toFixed(2)} ${(y0 + r).toFixed(2)} l`,
    `${x0.toFixed(2)} ${(y0 + r - k).toFixed(2)} ${(x0 + r - k).toFixed(2)} ${y0.toFixed(2)} ${(x0 + r).toFixed(2)} ${y0.toFixed(2)} c`,
    'h',
  ].join(' ');
}

function buildPdfCirclePath(cx: number, cy: number, r: number): string {
  const k = 0.55228475 * r;
  return [
    `${(cx + r).toFixed(2)} ${cy.toFixed(2)} m`,
    `${(cx + r).toFixed(2)} ${(cy + k).toFixed(2)} ${(cx + k).toFixed(2)} ${(cy + r).toFixed(2)} ${cx.toFixed(2)} ${(cy + r).toFixed(2)} c`,
    `${(cx - k).toFixed(2)} ${(cy + r).toFixed(2)} ${(cx - r).toFixed(2)} ${(cy + k).toFixed(2)} ${(cx - r).toFixed(2)} ${cy.toFixed(2)} c`,
    `${(cx - r).toFixed(2)} ${(cy - k).toFixed(2)} ${(cx - k).toFixed(2)} ${(cy - r).toFixed(2)} ${cx.toFixed(2)} ${(cy - r).toFixed(2)} c`,
    `${(cx + k).toFixed(2)} ${(cy - r).toFixed(2)} ${(cx + r).toFixed(2)} ${(cy - k).toFixed(2)} ${(cx + r).toFixed(2)} ${cy.toFixed(2)} c`,
    'h',
  ].join(' ');
}

function buildPdfConditionalIconOps(
  icon: ISheetEvaluatedIcon,
  cx: number,
  cy: number,
  size: number
): string[] {
  const rgb = parseHexToRgb01(icon.color) ?? [0.173, 0.325, 0.945];
  const r = size * 0.44;
  const colFill = `${rgb[0]} ${rgb[1]} ${rgb[2]} rg`;
  const colStroke = `${rgb[0]} ${rgb[1]} ${rgb[2]} RG`;

  switch (icon.shape) {
    case 'arrowUp':
      return [
        `q ${colFill} ${cx.toFixed(2)} ${(cy + r).toFixed(2)} m ${(cx + r * 0.85).toFixed(2)} ${(cy + r * 0.05).toFixed(2)} l ${(cx + r * 0.34).toFixed(2)} ${(cy + r * 0.05).toFixed(2)} l ${(cx + r * 0.34).toFixed(2)} ${(cy - r).toFixed(2)} l ${(cx - r * 0.34).toFixed(2)} ${(cy - r).toFixed(2)} l ${(cx - r * 0.34).toFixed(2)} ${(cy + r * 0.05).toFixed(2)} l ${(cx - r * 0.85).toFixed(2)} ${(cy + r * 0.05).toFixed(2)} l h f Q`,
      ];
    case 'arrowDown':
      return [
        `q ${colFill} ${cx.toFixed(2)} ${(cy - r).toFixed(2)} m ${(cx + r * 0.85).toFixed(2)} ${(cy - r * 0.05).toFixed(2)} l ${(cx + r * 0.34).toFixed(2)} ${(cy - r * 0.05).toFixed(2)} l ${(cx + r * 0.34).toFixed(2)} ${(cy + r).toFixed(2)} l ${(cx - r * 0.34).toFixed(2)} ${(cy + r).toFixed(2)} l ${(cx - r * 0.34).toFixed(2)} ${(cy - r * 0.05).toFixed(2)} l ${(cx - r * 0.85).toFixed(2)} ${(cy - r * 0.05).toFixed(2)} l h f Q`,
      ];
    case 'arrowRight':
      return [
        `q ${colFill} ${(cx + r).toFixed(2)} ${cy.toFixed(2)} m ${(cx + r * 0.05).toFixed(2)} ${(cy + r * 0.85).toFixed(2)} l ${(cx + r * 0.05).toFixed(2)} ${(cy + r * 0.34).toFixed(2)} l ${(cx - r).toFixed(2)} ${(cy + r * 0.34).toFixed(2)} l ${(cx - r).toFixed(2)} ${(cy - r * 0.34).toFixed(2)} l ${(cx + r * 0.05).toFixed(2)} ${(cy - r * 0.34).toFixed(2)} l ${(cx + r * 0.05).toFixed(2)} ${(cy - r * 0.85).toFixed(2)} l h f Q`,
      ];
    case 'arrowUpRight':
      return [
        `q 1.2 w ${colStroke} ${(cx - r * 0.7).toFixed(2)} ${(cy - r * 0.7).toFixed(2)} m ${(cx + r * 0.7).toFixed(2)} ${(cy + r * 0.7).toFixed(2)} l S ${colFill} ${(cx + r * 0.8).toFixed(2)} ${(cy + r * 0.8).toFixed(2)} m ${(cx + r * 0.8).toFixed(2)} ${(cy + r * 0.05).toFixed(2)} l ${(cx + r * 0.05).toFixed(2)} ${(cy + r * 0.8).toFixed(2)} l h f Q`,
      ];
    case 'arrowDownRight':
      return [
        `q 1.2 w ${colStroke} ${(cx - r * 0.7).toFixed(2)} ${(cy + r * 0.7).toFixed(2)} m ${(cx + r * 0.7).toFixed(2)} ${(cy - r * 0.7).toFixed(2)} l S ${colFill} ${(cx + r * 0.8).toFixed(2)} ${(cy - r * 0.8).toFixed(2)} m ${(cx + r * 0.8).toFixed(2)} ${(cy - r * 0.05).toFixed(2)} l ${(cx + r * 0.05).toFixed(2)} ${(cy - r * 0.8).toFixed(2)} l h f Q`,
      ];
    case 'symbolCheck':
      return [
        `q ${colFill} ${buildPdfCirclePath(cx, cy, r)} f Q`,
        `q 1.0 w 1 1 1 RG ${(cx - r * 0.45).toFixed(2)} ${cy.toFixed(2)} m ${(cx - r * 0.1).toFixed(2)} ${(cy - r * 0.38).toFixed(2)} l ${(cx + r * 0.5).toFixed(2)} ${(cy + r * 0.38).toFixed(2)} l S Q`,
      ];
    case 'symbolExclam':
      return [
        `q ${colFill} ${buildPdfCirclePath(cx, cy, r)} f Q`,
        `q 1.0 w 1 1 1 RG ${cx.toFixed(2)} ${(cy + r * 0.48).toFixed(2)} m ${cx.toFixed(2)} ${(cy - r * 0.1).toFixed(2)} l S 1 1 1 rg ${(cx - 0.55).toFixed(2)} ${(cy - r * 0.58).toFixed(2)} 1.10 1.10 re f Q`,
      ];
    case 'symbolCross':
      return [
        `q ${colFill} ${buildPdfCirclePath(cx, cy, r)} f Q`,
        `q 0.95 w 1 1 1 RG ${(cx - r * 0.38).toFixed(2)} ${(cy - r * 0.38).toFixed(2)} m ${(cx + r * 0.38).toFixed(2)} ${(cy + r * 0.38).toFixed(2)} l ${(cx - r * 0.38).toFixed(2)} ${(cy + r * 0.38).toFixed(2)} m ${(cx + r * 0.38).toFixed(2)} ${(cy - r * 0.38).toFixed(2)} l S Q`,
      ];
    case 'quarter0':
      return [`q 0.8 w ${colStroke} ${buildPdfCirclePath(cx, cy, r)} S Q`];
    case 'quarter1':
    case 'quarter2':
    case 'quarter3': {
      const k = 0.55228475 * r;
      const baseRing = `q 0.7 w 0.49 0.52 0.60 RG ${buildPdfCirclePath(cx, cy, r)} S Q`;
      if (icon.shape === 'quarter1') {
        return [
          baseRing,
          `q ${colFill} ${cx.toFixed(2)} ${cy.toFixed(2)} m ${cx.toFixed(2)} ${(cy + r).toFixed(2)} l ${(cx + k).toFixed(2)} ${(cy + r).toFixed(2)} ${(cx + r).toFixed(2)} ${(cy + k).toFixed(2)} ${(cx + r).toFixed(2)} ${cy.toFixed(2)} c h f Q`,
        ];
      }
      if (icon.shape === 'quarter2') {
        return [
          baseRing,
          `q ${colFill} ${cx.toFixed(2)} ${(cy + r).toFixed(2)} m ${(cx + k).toFixed(2)} ${(cy + r).toFixed(2)} ${(cx + r).toFixed(2)} ${(cy + k).toFixed(2)} ${(cx + r).toFixed(2)} ${cy.toFixed(2)} c ${(cx + r).toFixed(2)} ${(cy - k).toFixed(2)} ${(cx + k).toFixed(2)} ${(cy - r).toFixed(2)} ${cx.toFixed(2)} ${(cy - r).toFixed(2)} c h f Q`,
        ];
      }
      return [
        baseRing,
        `q ${colFill} ${cx.toFixed(2)} ${cy.toFixed(2)} m ${cx.toFixed(2)} ${(cy + r).toFixed(2)} l ${(cx + k).toFixed(2)} ${(cy + r).toFixed(2)} ${(cx + r).toFixed(2)} ${(cy + k).toFixed(2)} ${(cx + r).toFixed(2)} ${cy.toFixed(2)} c ${(cx + r).toFixed(2)} ${(cy - k).toFixed(2)} ${(cx + k).toFixed(2)} ${(cy - r).toFixed(2)} ${cx.toFixed(2)} ${(cy - r).toFixed(2)} c ${(cx - k).toFixed(2)} ${(cy - r).toFixed(2)} ${(cx - r).toFixed(2)} ${(cy - k).toFixed(2)} ${(cx - r).toFixed(2)} ${cy.toFixed(2)} c h f Q`,
      ];
    }
    case 'quarter4':
    case 'circleGreen':
    case 'circleYellow':
    case 'circleRed':
    default:
      return [`q ${colFill} ${buildPdfCirclePath(cx, cy, r)} f Q`];
  }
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
    ? compileWorkbookWithDataset(rawSnapshot, options.data, { printConfig: options?.printConfig })
    : rawSnapshot;

  let embeddedPrintCfg: Partial<ISheetPrintConfig> =
    ((snapshot as Record<string, any>).__templateMetadata?.printConfig as
      | Partial<ISheetPrintConfig>
      | undefined) ?? {};
  if (Object.keys(embeddedPrintCfg).length === 0 && Array.isArray(snapshot.resources)) {
    const metaRes = snapshot.resources.find((r) => r.name === 'SHEET_TEMPLATE_METADATA_PLUGIN');
    if (metaRes?.data) {
      try {
        embeddedPrintCfg = JSON.parse(metaRes.data)?.printConfig ?? {};
      } catch {
        // ignore
      }
    }
  }
  const pCfg: Partial<ISheetPrintConfig> = {
    ...embeddedPrintCfg,
    ...(options?.printConfig ?? {}),
  };
  const rawOrientation =
    options?.paperOrientation ?? pCfg.paperOrientation ?? pCfg.orientation ?? 'A4_LANDSCAPE';
  const preset: SheetPrintPaperPreset =
    rawOrientation === 'landscape'
      ? pCfg.paperSize === 'A3'
        ? 'A3_LANDSCAPE'
        : 'A4_LANDSCAPE'
      : rawOrientation === 'portrait'
        ? 'A4_PORTRAIT'
        : rawOrientation;
  const repeatHeaderRow =
    options?.repeatHeaderRow !== undefined
      ? options.repeatHeaderRow
      : (pCfg.repeatHeaderRow ?? null);
  const watermarkText = options?.watermarkText ?? pCfg.watermarkText ?? '';
  const watermarkImageUrl = (pCfg.watermarkImageUrl ?? '').trim();
  const backgroundImageUrl = (pCfg.backgroundImageUrl ?? '').trim();
  const repeatFreezeInPrint = Boolean(pCfg.repeatFreezeInPrint);
  const printScope = pCfg.printScope ?? (options?.sheetId ? 'activeSheet' : 'allSheets');
  const selectionRange = printScope === 'selection' && pCfg.selectionRange ? parseA1Range(pCfg.selectionRange) : null;
  const headerTitle = options?.headerTitle ?? pCfg.headerTitle ?? (snapshot.name || '');
  const hasAnyHeader = Boolean(
    pCfg.headerLeft || pCfg.headerCenter || pCfg.headerRight || headerTitle
  );
  const hasCustomFooterSlots = Boolean(
    pCfg.footerLeft || pCfg.footerCenter || pCfg.footerRight
  );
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
  const multiColumnCount =
    pCfg.multiColumnCount && pCfg.multiColumnCount >= 2 ? pCfg.multiColumnCount : 1;
  const columnMarginPt =
    pCfg.columnMarginPt !== undefined && Number.isFinite(pCfg.columnMarginPt)
      ? Math.max(0, Number(pCfg.columnMarginPt))
      : 12;
  const fixedRowsLimit =
    pCfg.fixedRowsPerPage !== undefined && Number(pCfg.fixedRowsPerPage) > 0
      ? Math.max(1, Math.floor(Number(pCfg.fixedRowsPerPage)))
      : 0;

  const { width: pageW, height: pageH } = getPaperDimensionsPt(preset);
  const marginX = 28;
  const marginTop = hasAnyHeader ? 40 : 28;
  const marginBottom = shouldShowPageNumbers || showPageFooter || hasCustomFooterSlots ? 32 : 24;
  const usableW = Math.max(100, pageW - marginX * 2);
  const usableH = Math.max(80, pageH - marginTop - marginBottom);

  const allOrderedIds =
    snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {});
  const visibleOrderedIds = allOrderedIds.filter((id) => snapshot.sheets?.[id]?.hidden !== 1);
  const activeCandidateId = options?.sheetId ?? visibleOrderedIds[0] ?? allOrderedIds[0];
  const sheetIds =
    printScope === 'allSheets'
      ? (visibleOrderedIds.length > 0 ? visibleOrderedIds : allOrderedIds)
      : activeCandidateId
        ? [activeCandidateId]
        : allOrderedIds;

  const embeddedImages: IPdfEmbeddedImage[] = [];
  const embeddedImageBySrc = new Map<string, IPdfEmbeddedImage | null>();
  const ensureEmbeddedImage = (rawSrc?: string): IPdfEmbeddedImage | null => {
    const src = (rawSrc ?? '').trim();
    if (!src) return null;
    if (embeddedImageBySrc.has(src)) {
      return embeddedImageBySrc.get(src) ?? null;
    }
    const resolved = options?.resolvedImages?.get(src) ?? decodeDataUriImageSync(src);
    if (!resolved) {
      embeddedImageBySrc.set(src, null);
      return null;
    }
    const name = `Im${embeddedImages.length + 1}`;
    const built = buildPdfEmbeddedImagePayload(name, resolved);
    if (built) {
      embeddedImages.push(built);
    }
    embeddedImageBySrc.set(src, built);
    return built;
  };

  const bgPdfImg = ensureEmbeddedImage(backgroundImageUrl);
  const wmPdfImg = ensureEmbeddedImage(watermarkImageUrl);

  const stylesMap = snapshot.styles ?? {};
  const allPageEntries: Array<{ stream: string; sheetName: string }> = [];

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

    let minR = selectionRange ? selectionRange.startRow : 0;
    let maxR = selectionRange
      ? selectionRange.endRow
      : rowNums.length > 0
        ? rowNums[rowNums.length - 1]
        : 0;
    let minC = selectionRange ? selectionRange.startColumn : 0;
    let maxC = selectionRange ? selectionRange.endColumn : 0;
    if (!selectionRange) {
      for (const r of rowNums) {
        for (const ck of Object.keys(cells[r] ?? {}).map(Number)) {
          if (!Number.isNaN(ck) && ck > maxC) maxC = ck;
        }
      }
      for (const m of merges) {
        if (m.endRow > maxR) maxR = m.endRow;
        if (m.endColumn > maxC) maxC = m.endColumn;
      }
    }

    if (trimBlank && !selectionRange) {
      while (maxR > 0) {
        const hasVal = Object.values(cells[maxR] ?? {}).some(
          (c) =>
            (c?.v != null && String(c.v).trim() !== '') ||
            Boolean(c?.f) ||
            Boolean(getCellYudaoMeta(c)?.diagonal) ||
            Boolean(getCellYudaoMeta(c)?.sparkline) ||
            Boolean(getCellYudaoMeta(c)?.renderType) ||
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
    let rawTotalW = 0;
    for (let c = minC; c <= maxC; c++) {
      rawTotalW += rawColWidths[c] ?? 60;
    }
    if (rawTotalW <= 0) rawTotalW = usableW;

    const getNaturalRowHeightPt = (r: number): number =>
      Math.max(15, Math.min(180, (sheet.rowData?.[r]?.h ?? 24) * 0.75));

    const effectiveRepeatHeaderRow =
      repeatHeaderRow != null
        ? repeatHeaderRow
        : repeatFreezeInPrint && (sheet.freeze?.ySplit ?? 0) > 0
          ? sheet.freeze!.ySplit
          : null;

    const repeatMaxIdx =
      !selectionRange && effectiveRepeatHeaderRow != null && effectiveRepeatHeaderRow >= 1
        ? Math.min(maxR, effectiveRepeatHeaderRow - 1)
        : minR - 1;

    const headerRowIndices: number[] = [];
    for (let r = minR; r <= repeatMaxIdx; r++) {
      if (sheet.rowData?.[r]?.hd === 1) continue;
      headerRowIndices.push(r);
    }

    const nonHeaderVisibleRows: number[] = [];
    for (let r = Math.max(minR, repeatMaxIdx + 1); r <= maxR; r++) {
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

    const allVisibleRows = [...headerRowIndices, ...bodyRowIndices, ...footerRowIndices];
    const rawTotalAllRowsH = allVisibleRows.reduce((s, r) => s + getNaturalRowHeightPt(r), 0) || usableH;

    let colScale = 1;
    let rowScale = 1;
    let colBands: number[][] = [];

    const visibleColsList = Array.from(
      { length: Math.max(0, maxC - minC + 1) },
      (_, idx) => minC + idx
    ).filter((c) => sheet.columnData?.[c]?.hd !== 1);
    const safeVisibleCols = visibleColsList.length > 0 ? visibleColsList : [minC];

    const multiColSlotW =
      multiColumnCount >= 2
        ? Math.max(40, (usableW - (multiColumnCount - 1) * columnMarginPt) / multiColumnCount)
        : usableW;
    const rowsPerMultiCol =
      fixedRowsLimit > 0
        ? fixedRowsLimit
        : Math.max(1, Math.floor(pCfg.multiColumnRowsPerCol ?? 25));

    if (multiColumnCount >= 2) {
      colScale = rawTotalW > multiColSlotW ? multiColSlotW / rawTotalW : 1;
      const sampleBodyH = bodyRowIndices
        .slice(0, rowsPerMultiCol)
        .reduce((s, r) => s + getNaturalRowHeightPt(r), 0);
      const naturalColH =
        headerRowIndices.reduce((s, r) => s + getNaturalRowHeightPt(r), 0) +
        sampleBodyH +
        footerRowIndices.reduce((s, r) => s + getNaturalRowHeightPt(r), 0);
      rowScale = naturalColH > usableH ? usableH / naturalColH : 1;
      colBands = [safeVisibleCols];
    } else if (scaleMode === 'fitSinglePage') {
      colScale = rawTotalW > usableW ? usableW / rawTotalW : 1;
      rowScale = rawTotalAllRowsH > usableH ? usableH / rawTotalAllRowsH : 1;
      colBands = [safeVisibleCols];
    } else if (scaleMode === 'fitWidth' || scaleMode === 'currentPage') {
      colScale = rawTotalW > usableW ? usableW / rawTotalW : 1;
      if (fixedRowsLimit > 0) {
        const sampleH =
          headerRowIndices.reduce((s, r) => s + getNaturalRowHeightPt(r), 0) +
          bodyRowIndices.slice(0, fixedRowsLimit).reduce((s, r) => s + getNaturalRowHeightPt(r), 0) +
          footerRowIndices.reduce((s, r) => s + getNaturalRowHeightPt(r), 0);
        rowScale = sampleH > usableH ? usableH / sampleH : 1;
      } else {
        rowScale = 1;
      }
      colBands = [safeVisibleCols];
    } else {
      colScale = 1;
      if (fixedRowsLimit > 0) {
        const sampleH =
          headerRowIndices.reduce((s, r) => s + getNaturalRowHeightPt(r), 0) +
          bodyRowIndices.slice(0, fixedRowsLimit).reduce((s, r) => s + getNaturalRowHeightPt(r), 0) +
          footerRowIndices.reduce((s, r) => s + getNaturalRowHeightPt(r), 0);
        rowScale = sampleH > usableH ? usableH / sampleH : 1;
      } else {
        rowScale = 1;
      }
      if (rawTotalW <= usableW) {
        colBands = [safeVisibleCols];
      } else {
        let curBand: number[] = [];
        let curBandW = 0;
        for (const c of safeVisibleCols) {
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
      scaleMode === 'fitSinglePage' || multiColumnCount >= 2 || headerHeightTotal < usableH * 0.45
        ? headerRowIndices
        : [];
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

    // Paginate body rows into physical page slices
    const rowPages: number[][] = [];
    if (scaleMode === 'fitSinglePage') {
      rowPages.push(allBodyRows);
    } else if (allBodyRows.length === 0) {
      rowPages.push([]);
    } else if (multiColumnCount >= 2) {
      const pageCap = multiColumnCount * rowsPerMultiCol;
      let curPageRows: number[] = [];
      allBodyRows.forEach((r, idx) => {
        const rowMetaObj = (sheet.rowData?.[r] ?? {}) as Record<string, unknown>;
        if (rowMetaObj.yudaoPageBreakBefore === true && curPageRows.length > 0) {
          rowPages.push(curPageRows);
          curPageRows = [];
        }
        if (curPageRows.length >= pageCap) {
          rowPages.push(curPageRows);
          curPageRows = [r];
        } else {
          curPageRows.push(r);
        }
        const forceBreakAfter =
          rowMetaObj.yudaoPageBreakAfter === true ||
          (pageBreakAfterGroup && groupEndRows.has(r));
        if (forceBreakAfter && idx < allBodyRows.length - 1) {
          rowPages.push(curPageRows);
          curPageRows = [];
        }
      });
      if (curPageRows.length > 0) {
        rowPages.push(curPageRows);
      }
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
        const exceedsPage =
          fixedRowsLimit > 0
            ? curPageRows.length >= fixedRowsLimit
            : curH + rh > maxBodyAndHeaderH;
        if (curPageRows.length > 0 && exceedsPage) {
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
      const pageCondVisuals = evaluateWorksheetConditionalVisuals(snapshot, sid, pageCells);
      const ops: string[] = [];

      if (bgPdfImg) {
        ops.push(
          `q ${usableW.toFixed(2)} 0 0 ${usableH.toFixed(2)} ${marginX.toFixed(2)} ${marginBottom.toFixed(2)} cm /${bgPdfImg.name} Do Q`
        );
      }

      const renderBandCellsBlock = (
        bandHeaderRows: number[],
        bandBodyRows: number[],
        bandFooterRows: number[],
        originX: number,
        maxBandW: number,
        startFromTop = marginTop
      ): number => {
        const bandMinCol = colBand[0] ?? 0;
        const bandMaxCol = colBand[colBand.length - 1] ?? 0;
        const colWidthsMap = new Map<number, number>();
        const colLeftMap = new Map<number, number>();
        let accX = originX;
        for (const c of colBand) {
          const cw = Math.min(maxBandW, rawColWidths[c] * colScale);
          colWidthsMap.set(c, cw);
          colLeftMap.set(c, accX);
          accX += cw;
        }

        const topAndBodyRows = [...bandHeaderRows, ...bandBodyRows];
        const blockRows = [...topAndBodyRows, ...bandFooterRows];
        const rowPosMap = new Map<number, { topPdf: number; height: number }>();
        let curTopFromTop = startFromTop;
        for (const r of topAndBodyRows) {
          const rh = getRowHeightPt(r);
          const topPdf = pageH - curTopFromTop;
          rowPosMap.set(r, { topPdf, height: rh });
          curTopFromTop += rh;
        }

        if (bandFooterRows.length > 0) {
          let footerTopFromTop =
            pinFooterToBottom && scaleMode !== 'fitSinglePage'
              ? Math.max(curTopFromTop, pageH - marginBottom - effectiveFooterH)
              : curTopFromTop;
          for (const fr of bandFooterRows) {
            const rh = getRowHeightPt(fr);
            const topPdf = pageH - footerTopFromTop;
            rowPosMap.set(fr, { topPdf, height: rh });
            footerTopFromTop += rh;
          }
          curTopFromTop = Math.max(curTopFromTop, footerTopFromTop);
        }

        const coveredOnBlock = new Set<string>();
        const masterSpanOnBlock = new Map<string, { width: number; height: number }>();

        for (const sectionRows of [bandHeaderRows, bandBodyRows, bandFooterRows]) {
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
            masterSpanOnBlock.set(`${firstVisRow}_${firstVisCol}`, {
              width: spanW,
              height: spanH,
            });
            for (const rr of visibleRowsInMerge) {
              for (let cc = firstVisCol; cc <= lastVisCol; cc++) {
                if (rr !== firstVisRow || cc !== firstVisCol) {
                  coveredOnBlock.add(`${rr}_${cc}`);
                }
              }
            }
          }
        }

        for (const r of blockRows) {
          const rPos = rowPosMap.get(r);
          if (!rPos) continue;
          for (const c of colBand) {
            const cellKey = `${r}_${c}`;
            if (coveredOnBlock.has(cellKey)) continue;

            const span = masterSpanOnBlock.get(cellKey);
            const x = colLeftMap.get(c) ?? originX;
            const w = span ? span.width : (colWidthsMap.get(c) ?? 60);
            const h = span ? span.height : rPos.height;
            const topY = rPos.topPdf;
            const bottomY = topY - h;

            let cell = pageCells[r]?.[c];
            if (!cell) {
              const hitM = merges.find(
                (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
              );
              if (hitM) cell = pageCells[hitM.startRow]?.[hitM.startColumn];
            }

            const st = resolveStyle(cell, stylesMap);
            const meta = getCellYudaoMeta(cell);
            const cfVis = pageCondVisuals.get(cellKey);

            // 1. Background fill (supporting conditional `colorScale` & `cellIs` overrides)
            const bgRgb = parseHexToRgb01(cfVis?.style?.bg ?? st?.bg?.rgb);
            if (bgRgb) {
              ops.push(
                `q ${bgRgb[0]} ${bgRgb[1]} ${bgRgb[2]} rg ${x.toFixed(2)} ${bottomY.toFixed(2)} ${w.toFixed(2)} ${h.toFixed(2)} re f Q`
              );
            }

            // 1b. Conditional `dataBar` proportional vector bar
            if (cfVis?.dataBar && cfVis.dataBar.percent > 0) {
              const barTintRgb =
                parseHexToRgb01(mixColorWithWhiteHex(cfVis.dataBar.color, 0.72)) ??
                [0.8, 0.86, 0.98];
              const barEdgeRgb = parseHexToRgb01(cfVis.dataBar.color) ?? [0.173, 0.325, 0.945];
              const barW = Math.max(1.2, (w - 2.4) * Math.min(1, cfVis.dataBar.percent));
              const barH = Math.max(2, h - 2.4);
              const barX = x + 1.2;
              const barY = bottomY + 1.2;
              ops.push(
                `q ${barTintRgb[0]} ${barTintRgb[1]} ${barTintRgb[2]} rg ${barX.toFixed(2)} ${barY.toFixed(2)} ${barW.toFixed(2)} ${barH.toFixed(2)} re f 0.45 w ${barEdgeRgb[0]} ${barEdgeRgb[1]} ${barEdgeRgb[2]} RG ${barX.toFixed(2)} ${barY.toFixed(2)} ${barW.toFixed(2)} ${barH.toFixed(2)} re S Q`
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

            const fgRgb =
              parseHexToRgb01(cfVis?.style?.fg ?? st?.cl?.rgb) ?? [0.06, 0.09, 0.16];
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

            // 3b. Vector Sparklines (`line`, `bar`, `winLoss`)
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
                  const accentRgb: [number, number, number] = [0.106, 0.11, 0.122];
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

            // 3c. Vector QR Code (+ Center Logo), Industrial Barcodes, Image XObjects, & Rich Renderers (`progress`, `rate`, `tag`)
            const rawCellStr = cell?.v != null ? String(cell.v).trim() : '';
            if (meta?.renderType === 'qrcode' && rawCellStr) {
              const effectiveEcc = meta.qrLogoDataUrl ? 'H' : (meta.qrErrorLevel ?? 'M');
              const qrRes = encodeQrCodeMatrix(rawCellStr, effectiveEcc);
              const n = qrRes.size;
              if (n > 0) {
                const activeModules = meta.qrLogoDataUrl
                  ? applyQrCenterLogoQuietZone(qrRes.modules, n, meta.qrLogoSizeRatio).modules
                  : qrRes.modules;
                const boxSize = Math.max(6, Math.min(w - 2.4, h - 2.4));
                const bx = x + (w - boxSize) / 2;
                const by = bottomY + (h - boxSize) / 2;
                const qrBg = parseHexToRgb01(meta.barcodeBgColor || '#FFFFFF');
                if (qrBg) {
                  ops.push(
                    `q ${qrBg[0]} ${qrBg[1]} ${qrBg[2]} rg ${bx.toFixed(2)} ${by.toFixed(2)} ${boxSize.toFixed(2)} ${boxSize.toFixed(2)} re f Q`
                  );
                }
                const qrFg = parseHexToRgb01(meta.barcodeColor || '#1B1C1F') ?? [0.106, 0.11, 0.122];
                const modSize = boxSize / (n + 2);
                const rects: string[] = [];
                for (let mr = 0; mr < n; mr++) {
                  const my = by + boxSize - (mr + 2) * modSize;
                  let mc = 0;
                  while (mc < n) {
                    if (activeModules[mr * n + mc] !== 1) {
                      mc++;
                      continue;
                    }
                    let run = 1;
                    while (mc + run < n && activeModules[mr * n + mc + run] === 1) run++;
                    const mx = bx + (mc + 1) * modSize;
                    rects.push(
                      `${mx.toFixed(2)} ${my.toFixed(2)} ${(run * modSize).toFixed(2)} ${modSize.toFixed(2)} re`
                    );
                    mc += run;
                  }
                }
                if (rects.length > 0) {
                  ops.push(`q ${qrFg[0]} ${qrFg[1]} ${qrFg[2]} rg ${rects.join(' ')} f Q`);
                }
                if (meta.qrLogoDataUrl) {
                  const qBox = computeQrCenterLogoQuietBox(n, meta.qrLogoSizeRatio);
                  if (qBox.boxMods > 0) {
                    const padSide = qBox.boxMods * modSize;
                    const px = bx + (qBox.startMod + 1) * modSize;
                    const py = by + boxSize - (qBox.startMod + 1 + qBox.boxMods) * modSize;
                    const bgPad = qrBg ?? [1, 1, 1];
                    ops.push(
                      `q ${bgPad[0]} ${bgPad[1]} ${bgPad[2]} rg ${px.toFixed(2)} ${py.toFixed(2)} ${padSide.toFixed(2)} ${padSide.toFixed(2)} re f Q`
                    );
                    const logoImg = ensureEmbeddedImage(meta.qrLogoDataUrl);
                    if (logoImg) {
                      const inset = modSize * 0.45;
                      const lw = Math.max(2, padSide - inset * 2);
                      const lh = lw;
                      const lx = px + (padSide - lw) / 2;
                      const ly = py + (padSide - lh) / 2;
                      ops.push(
                        `q ${lw.toFixed(2)} 0 0 ${lh.toFixed(2)} ${lx.toFixed(2)} ${ly.toFixed(2)} cm /${logoImg.name} Do Q`
                      );
                    }
                  }
                }
                continue;
              }
            }

            if (meta?.renderType === 'barcode' && rawCellStr) {
              const geom = encodeIndustrialBarcodeGeometry(
                rawCellStr,
                meta.barcodeFormat ?? 'CODE128'
              );
              const barFg = parseHexToRgb01(meta.barcodeColor || '#1B1C1F') ?? [0.106, 0.11, 0.122];
              const barBg = parseHexToRgb01(meta.barcodeBgColor);
              if (barBg) {
                ops.push(
                  `q ${barBg[0]} ${barBg[1]} ${barBg[2]} rg ${(x + 1).toFixed(2)} ${(bottomY + 1).toFixed(2)} ${Math.max(2, w - 2).toFixed(2)} ${Math.max(2, h - 2).toFixed(2)} re f Q`
                );
              }
              const dispTxt = geom.kind === '1d' ? geom.displayText : '';
              const showText = meta.showBarcodeText !== false && Boolean(dispTxt) && h >= 18;
              const textFont = Math.max(4.5, Math.min(7, fontSize * 0.8));
              const textReserve = showText ? textFont + 2 : 0;
              const padX = Math.min(3, w * 0.06);
              const padY = Math.min(2, h * 0.08);
              const drawW = Math.max(6, w - padX * 2);
              const drawH = Math.max(5, h - padY * 2 - textReserve);
              const drawBottom = bottomY + padY + textReserve;

              if (geom.kind === '2d') {
                const rows2d = Math.max(1, geom.rows);
                const cols2d = Math.max(1, geom.cols);
                const cw2 = drawW / cols2d;
                const ch2 = drawH / rows2d;
                const rects: string[] = [];
                for (let mr = 0; mr < rows2d; mr++) {
                  const my = drawBottom + drawH - (mr + 1) * ch2;
                  for (let mc = 0; mc < cols2d; mc++) {
                    if (geom.matrix[mr * cols2d + mc] !== 0) {
                      const mx = x + padX + mc * cw2;
                      rects.push(
                        `${mx.toFixed(2)} ${my.toFixed(2)} ${cw2.toFixed(2)} ${ch2.toFixed(2)} re`
                      );
                    }
                  }
                }
                if (rects.length > 0) {
                  ops.push(`q ${barFg[0]} ${barFg[1]} ${barFg[2]} rg ${rects.join(' ')} f Q`);
                }
              } else {
                const unitW = drawW / Math.max(1, geom.totalModules);
                const rects: string[] = [];
                for (const bar of geom.bars) {
                  const bx = x + padX + bar.x * unitW;
                  const bw = Math.max(0.35, bar.w * unitW);
                  const guardDrop = bar.isGuard && showText ? Math.min(2, textReserve * 0.35) : 0;
                  const by = drawBottom - guardDrop;
                  const bh = drawH + guardDrop;
                  rects.push(`${bx.toFixed(2)} ${by.toFixed(2)} ${bw.toFixed(2)} ${bh.toFixed(2)} re`);
                }
                if (rects.length > 0) {
                  ops.push(`q ${barFg[0]} ${barFg[1]} ${barFg[2]} rg ${rects.join(' ')} f Q`);
                }
              }

              if (showText && dispTxt) {
                const fittedLbl = truncateTextToWidth(dispTxt, drawW, textFont);
                const lblW = estimateTextWidthPt(fittedLbl, textFont);
                const lx = x + Math.max(1.5, (w - lblW) / 2);
                ops.push(buildTextOp(fittedLbl, lx, bottomY + padY + 0.8, textFont, barFg));
              }
              continue;
            }

            if (meta?.renderType === 'image' && rawCellStr) {
              const pdfImg = ensureEmbeddedImage(rawCellStr);
              if (pdfImg) {
                const pad = 1.5;
                const availW = Math.max(4, w - pad * 2);
                const availH = Math.max(4, h - pad * 2);
                const aspect = pdfImg.width / Math.max(1, pdfImg.height);
                let iw = availW;
                let ih = iw / aspect;
                if (ih > availH) {
                  ih = availH;
                  iw = ih * aspect;
                }
                const ix = x + (w - iw) / 2;
                const iy = bottomY + (h - ih) / 2;
                ops.push(
                  `q ${iw.toFixed(2)} 0 0 ${ih.toFixed(2)} ${ix.toFixed(2)} ${iy.toFixed(2)} cm /${pdfImg.name} Do Q`
                );
                continue;
              }
            }

            if (meta?.renderType === 'progress' && rawCellStr !== '') {
              const pct = normalizeSheetProgressPercent(cell?.v);
              const showPct = meta.progressShowText !== false;
              const pctStr = `${Math.round(pct)}%`;
              const pctFs = Math.max(4.5, fontSize * 0.85);
              const pctW = showPct ? estimateTextWidthPt(pctStr, pctFs) + 4 : 0;
              const padX = 3;
              const trackW = Math.max(8, w - padX * 2 - pctW);
              const trackH = Math.max(3.6, Math.min(7, h * 0.36));
              const trackX = x + padX;
              const trackY = bottomY + (h - trackH) / 2;
              const trackRgb = parseHexToRgb01(meta.progressTrackColor || '#EEEFF1') ?? [0.933, 0.937, 0.945];
              const fillRgb = parseHexToRgb01(meta.progressColor || '#2C53F1') ?? [0.173, 0.325, 0.945];
              ops.push(
                `q ${trackRgb[0]} ${trackRgb[1]} ${trackRgb[2]} rg ${buildPdfRoundedRectPath(trackX, trackY, trackW, trackH, trackH / 2)} f Q`
              );
              if (pct > 0) {
                const fillW = Math.max(trackH * 0.6, (trackW * pct) / 100);
                ops.push(
                  `q ${fillRgb[0]} ${fillRgb[1]} ${fillRgb[2]} rg ${buildPdfRoundedRectPath(trackX, trackY, Math.min(trackW, fillW), trackH, trackH / 2)} f Q`
                );
              }
              if (showPct) {
                const ty = bottomY + Math.max(2, (h - pctFs) / 2 + 0.8);
                ops.push(
                  buildTextOp(pctStr, trackX + trackW + 3, ty, pctFs, [0.306, 0.333, 0.396])
                );
              }
              continue;
            }

            if (meta?.renderType === 'rate' && rawCellStr !== '') {
              const maxStars = Math.max(1, Math.min(10, Math.round(meta.rateMax ?? 5)));
              const rawNum = Number(rawCellStr);
              const val = Number.isFinite(rawNum) ? Math.max(0, Math.min(maxStars, rawNum)) : 0;
              const activeRgb = parseHexToRgb01(meta.rateColor || '#F59E0B') ?? [0.961, 0.62, 0.043];
              const emptyRgb: [number, number, number] = [0.89, 0.898, 0.918];
              const availW = Math.max(10, w - 6);
              const starSize = Math.max(4.5, Math.min(h * 0.62, availW / maxStars - 1.5));
              const step = starSize + 1.5;
              const totalStarW = maxStars * step - 1.5;
              const startCx = x + Math.max(3, (w - totalStarW) / 2) + starSize / 2;
              const cy = bottomY + h / 2;
              const outerR = starSize * 0.48;
              const innerR = outerR * 0.42;

              for (let sIdx = 0; sIdx < maxStars; sIdx++) {
                const cx = startCx + sIdx * step;
                const pts = buildFivePointStarPolygonPoints(cx, cy, outerR, innerR, true);
                const polyCmd = pts
                  .map(([px, py], pIdx) =>
                    pIdx === 0 ? `${px.toFixed(2)} ${py.toFixed(2)} m` : `${px.toFixed(2)} ${py.toFixed(2)} l`
                  )
                  .concat('h')
                  .join(' ');
                const fillRatio = Math.max(0, Math.min(1, val - sIdx));
                if (fillRatio >= 0.99) {
                  ops.push(`q ${activeRgb[0]} ${activeRgb[1]} ${activeRgb[2]} rg ${polyCmd} f Q`);
                } else if (fillRatio <= 0.01) {
                  ops.push(`q ${emptyRgb[0]} ${emptyRgb[1]} ${emptyRgb[2]} rg ${polyCmd} f Q`);
                } else {
                  ops.push(`q ${emptyRgb[0]} ${emptyRgb[1]} ${emptyRgb[2]} rg ${polyCmd} f Q`);
                  const clipW = starSize * fillRatio;
                  ops.push(
                    `q ${(cx - outerR).toFixed(2)} ${(cy - outerR).toFixed(2)} ${clipW.toFixed(2)} ${(outerR * 2).toFixed(2)} re W n ${activeRgb[0]} ${activeRgb[1]} ${activeRgb[2]} rg ${polyCmd} f Q`
                  );
                }
              }
              continue;
            }

            if (meta?.renderType === 'tag' && rawCellStr !== '') {
              const accentHex = meta.tagColor || '#2C53F1';
              const pillBgRgb =
                parseHexToRgb01(mixColorWithWhiteHex(accentHex, 0.86)) ?? [0.953, 0.961, 1];
              const pillBdRgb =
                parseHexToRgb01(mixColorWithWhiteHex(accentHex, 0.55)) ?? [0.65, 0.72, 0.96];
              const pillTextRgb = parseHexToRgb01(accentHex) ?? [0.173, 0.325, 0.945];
              const tagFs = Math.max(4.5, fontSize * 0.88);
              const fittedTag = truncateTextToWidth(rawCellStr, Math.max(6, w - 10), tagFs);
              const tagTw = estimateTextWidthPt(fittedTag, tagFs);
              const pillW = Math.min(w - 3, Math.max(tagTw + 8, 14));
              const pillH = Math.min(h - 2.4, Math.max(tagFs + 4.5, 9));
              const pillX = x + (w - pillW) / 2;
              const pillY = bottomY + (h - pillH) / 2;
              const pillPath = buildPdfRoundedRectPath(pillX, pillY, pillW, pillH, pillH / 2);
              ops.push(
                `q ${pillBgRgb[0]} ${pillBgRgb[1]} ${pillBgRgb[2]} rg ${pillPath} f 0.55 w ${pillBdRgb[0]} ${pillBdRgb[1]} ${pillBdRgb[2]} RG ${pillPath} S Q`
              );
              const tx = pillX + Math.max(2, (pillW - tagTw) / 2);
              const ty = pillY + Math.max(1.5, (pillH - tagFs) / 2 + 0.8);
              ops.push(buildTextOp(fittedTag, tx, ty, tagFs, pillTextRgb));
              continue;
            }

            // 3d. Conditional `iconSet` vector icon
            let iconLeftReserve = 0;
            if (cfVis?.icon) {
              const iconSize = Math.max(5.5, Math.min(9.5, h * 0.56));
              const iconCx = cfVis.hideValue ? x + w / 2 : x + 3 + iconSize / 2;
              const iconCy = bottomY + h / 2;
              ops.push(...buildPdfConditionalIconOps(cfVis.icon, iconCx, iconCy, iconSize));
              if (!cfVis.hideValue) {
                iconLeftReserve = iconSize + 4;
              }
            }

            if (cfVis?.hideValue) {
              continue;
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
              const availTextW = Math.max(4, w - 4 - iconLeftReserve);
              const fitted = truncateTextToWidth(cleanLine, availTextW, fontSize);
              const tw = estimateTextWidthPt(fitted, fontSize);
              let tx = x + 3 + iconLeftReserve;
              if (st?.ht === 2) {
                tx = x + iconLeftReserve + Math.max(2, (w - iconLeftReserve - tw) / 2);
              } else if (st?.ht === 3 || (st?.ht === undefined && typeof cell?.v === 'number')) {
                tx = Math.max(x + 2 + iconLeftReserve, x + w - tw - 3);
              }
              const ty = bottomY + Math.max(2, (h - fontSize) / 2 + 1.0);
              ops.push(buildTextOp(fitted, tx, ty, fontSize, fgRgb));
            }
          }
        }

        return curTopFromTop;
      };

      if (multiColumnCount >= 2) {
        const subChunks: number[][] = [];
        for (let i = 0; i < bodySlice.length; i += rowsPerMultiCol) {
          subChunks.push(bodySlice.slice(i, i + rowsPerMultiCol));
        }
        if (subChunks.length === 0) subChunks.push([]);
        let maxBottomTop = marginTop;
        subChunks.forEach((subChunk, cIdx) => {
          const slotOriginX = marginX + cIdx * (multiColSlotW + columnMarginPt);
          const endTop = renderBandCellsBlock(
            effectiveHeaderRows,
            subChunk,
            [],
            slotOriginX,
            multiColSlotW,
            marginTop
          );
          if (endTop > maxBottomTop) maxBottomTop = endTop;
        });
        if (effectiveFooterRows.length > 0) {
          renderBandCellsBlock(
            [],
            [],
            effectiveFooterRows,
            marginX,
            multiColSlotW,
            maxBottomTop + 4
          );
        }
      } else {
        renderBandCellsBlock(
          effectiveHeaderRows,
          bodySlice,
          effectiveFooterRows,
          marginX,
          usableW,
          marginTop
        );
      }

      // 5. Tiled image watermark + rotated tiled watermark text
      if (wmPdfImg) {
        const wmW = 110;
        const wmH = Math.max(24, Math.min(110, (wmW * wmPdfImg.height) / Math.max(1, wmPdfImg.width)));
        for (let wy = pageH * 0.2; wy < pageH * 0.85; wy += 180) {
          for (let wx = pageW * 0.12; wx < pageW * 0.85; wx += 240) {
            ops.push(
              `q ${wmW.toFixed(2)} 0 0 ${wmH.toFixed(2)} ${wx.toFixed(2)} ${wy.toFixed(2)} cm /${wmPdfImg.name} Do Q`
            );
          }
        }
      }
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

      allPageEntries.push({
        stream: ops.join('\n'),
        sheetName: sheet.name || 'Sheet1',
      });
    }
  }

  if (allPageEntries.length === 0) {
    allPageEntries.push({ stream: '', sheetName: 'Sheet1' });
  }

  const docTotalPages = allPageEntries.length;
  const selectedEntries =
    scaleMode === 'currentPage'
      ? [allPageEntries[Math.min(docTotalPages - 1, currentPageIndex - 1)]]
      : allPageEntries;
  const pageStreams = selectedEntries.map((e) => e.stream);

  // Append 3-slot headers (`headerLeft/Center/Right` or `headerTitle`) & 3-slot footers / page numbers
  const totalPages = pageStreams.length;
  const numberedTotal = Math.max(1, docTotalPages - (pageNumberStartPage - 1));
  const hasExplicit3SlotHeader = Boolean(
    pCfg.headerLeft || pCfg.headerCenter || pCfg.headerRight
  );

  for (let i = 0; i < totalPages; i++) {
    const physPage =
      scaleMode === 'currentPage' ? Math.min(docTotalPages, currentPageIndex) : i + 1;
    const numberedIdx = Math.max(0, physPage - pageNumberStartPage);
    const dispCur = startPageNum + numberedIdx;
    const dispMax = startPageNum + numberedTotal - 1;
    const entrySheetName = selectedEntries[i]?.sheetName || 'Sheet1';
    const hfCtx = {
      pageNumber: dispCur,
      totalPages: dispMax,
      workbookName: snapshot.name || 'Spreadsheet Report',
      sheetName: entrySheetName,
    };
    const extraOps: string[] = [];

    if (hasExplicit3SlotHeader) {
      const hSlots = formatPrintHeaderFooterSlots(
        {
          left: pCfg.headerLeft,
          center: pCfg.headerCenter ?? headerTitle,
          right: pCfg.headerRight,
        },
        hfCtx
      );
      if (hSlots.left) {
        extraOps.push(buildTextOp(hSlots.left, marginX, pageH - 22, 9.5, [0.2, 0.25, 0.33]));
      }
      if (hSlots.center) {
        const cw = estimateTextWidthPt(hSlots.center, 9.5);
        extraOps.push(
          buildTextOp(
            hSlots.center,
            Math.max(marginX, (pageW - cw) / 2),
            pageH - 22,
            9.5,
            [0.2, 0.25, 0.33]
          )
        );
      }
      if (hSlots.right) {
        const rw = estimateTextWidthPt(hSlots.right, 9.5);
        extraOps.push(
          buildTextOp(
            hSlots.right,
            Math.max(marginX, pageW - marginX - rw),
            pageH - 22,
            9.5,
            [0.2, 0.25, 0.33]
          )
        );
      }
    } else if (headerTitle) {
      const legacyHeader = formatPrintHeaderFooterSlots(
        { left: `${headerTitle}${entrySheetName ? ` · ${entrySheetName}` : ''}` },
        hfCtx
      );
      if (legacyHeader.left) {
        extraOps.push(buildTextOp(legacyHeader.left, marginX, pageH - 24, 10, [0.2, 0.25, 0.33]));
      }
    }

    if (hasCustomFooterSlots) {
      const fSlots = formatPrintHeaderFooterSlots(
        {
          left: pCfg.footerLeft,
          center: pCfg.footerCenter,
          right: pCfg.footerRight,
        },
        hfCtx
      );
      if (fSlots.left) {
        extraOps.push(buildTextOp(fSlots.left, marginX, 14, 8.5, [0.4, 0.45, 0.53]));
      }
      if (fSlots.center) {
        const cw = estimateTextWidthPt(fSlots.center, 8.5);
        extraOps.push(
          buildTextOp(
            fSlots.center,
            Math.max(marginX, (pageW - cw) / 2),
            14,
            8.5,
            [0.4, 0.45, 0.53]
          )
        );
      }
      if (fSlots.right) {
        const rw = estimateTextWidthPt(fSlots.right, 8.5);
        extraOps.push(
          buildTextOp(
            fSlots.right,
            Math.max(marginX, pageW - marginX - rw),
            14,
            8.5,
            [0.4, 0.45, 0.53]
          )
        );
      }
    } else if (shouldShowPageNumbers && physPage >= pageNumberStartPage) {
      const footerLabel = `Page ${dispCur} / ${dispMax}`;
      const labelW = estimateTextWidthPt(footerLabel, 8.5);
      const footerX =
        pageNumberAlign === 'left'
          ? marginX
          : pageNumberAlign === 'center'
            ? Math.max(marginX, (pageW - labelW) / 2)
            : Math.max(marginX, pageW - marginX - labelW);
      extraOps.push(buildTextOp(footerLabel, footerX, 14, 8.5, [0.4, 0.45, 0.53]));
    }

    if (extraOps.length > 0) {
      pageStreams[i] = pageStreams[i]
        ? `${pageStreams[i]}\n${extraOps.join('\n')}`
        : extraOps.join('\n');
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
  // For embedded image k (0..embeddedImages.length-1):
  //   imageObjId = 6 + totalPages * 2 + k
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
  const firstImageObjId = 6 + totalPages * 2;
  const xObjectDictEntries = embeddedImages
    .map((img, idx) => `/${img.name} ${firstImageObjId + idx} 0 R`)
    .join(' ');
  const xObjectResStr =
    embeddedImages.length > 0 ? ` /XObject << ${xObjectDictEntries} >>` : '';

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
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW.toFixed(2)} ${pageH.toFixed(2)}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >>${xObjectResStr} >> /Contents ${contentId} 0 R >>`
    );

    offsets[contentId] = byteLength;
    pushAscii(`${contentId} 0 obj\n<< /Length ${streamBytes.byteLength} >>\nstream\n`);
    pushRawBytes(streamBytes);
    pushAscii('\nendstream\nendobj\n');
  });

  embeddedImages.forEach((img, idx) => {
    const imgObjId = firstImageObjId + idx;
    offsets[imgObjId] = byteLength;
    pushAscii(
      `${imgObjId} 0 obj\n<< /Type /XObject /Subtype /Image /Width ${img.width} /Height ${img.height} ${img.dictExtra} /Length ${img.streamBytes.byteLength} >>\nstream\n`
    );
    pushRawBytes(img.streamBytes);
    pushAscii('\nendstream\nendobj\n');
  });

  const totalObjCount = 6 + totalPages * 2 + embeddedImages.length;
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
