import type {
  ISheetImageResolvedPayload,
  ISheetImageResolver,
  SheetBarcodeFormat,
  SheetImageResolverFn,
} from '../types/sheet-report';

export interface IBarcodeRenderOptions {
  width?: number;
  height?: number;
  color?: string;
  bgColor?: string;
  showText?: boolean;
}

export interface IQrCodeRenderOptions {
  size?: number;
  errorLevel?: 'L' | 'M' | 'Q' | 'H';
  color?: string;
  bgColor?: string;
  margin?: number;
}

export interface IEncodedBarcodeGeometry1D {
  kind: '1d';
  format: SheetBarcodeFormat;
  bars: Array<{ x: number; w: number; isGuard?: boolean }>;
  totalModules: number;
  displayText: string;
}

export interface IEncodedBarcodeGeometry2D {
  kind: '2d';
  format: SheetBarcodeFormat;
  rows: number;
  cols: number;
  matrix: Uint8Array;
  rowModuleHeight?: number;
}

export type IEncodedBarcodeGeometry = IEncodedBarcodeGeometry1D | IEncodedBarcodeGeometry2D;

function escapeXmlText(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function wrap1DBarcodeSvg(
  geom: IEncodedBarcodeGeometry1D,
  options?: IBarcodeRenderOptions
): string {
  const color = options?.color || '#0f172a';
  const bgColor = options?.bgColor;
  const showText = options?.showText ?? false;
  const height = Math.max(20, options?.height ?? (showText ? 44 : 36));
  const textBand = showText && geom.displayText ? 10 : 0;
  const barTop = 2;
  const normalBarH = Math.max(10, height - 4 - textBand);
  const guardBarH = showText ? normalBarH + 3 : normalBarH;
  const vbW = Math.max(16, geom.totalModules);

  const bgRect =
    bgColor && bgColor !== 'transparent'
      ? `<rect x="0" y="0" width="${vbW}" height="${height}" fill="${escapeXmlText(bgColor)}"/>`
      : '';

  const rects = geom.bars
    .map((b) => {
      const h = b.isGuard ? guardBarH : normalBarH;
      return `<rect x="${b.x}" y="${barTop}" width="${b.w}" height="${h}" fill="${escapeXmlText(color)}"/>`;
    })
    .join('');

  const labelEl =
    showText && geom.displayText
      ? `<text x="${(vbW / 2).toFixed(1)}" y="${height - 2}" text-anchor="middle" font-family="monospace, sans-serif" font-size="8" fill="${escapeXmlText(color)}">${escapeXmlText(geom.displayText)}</text>`
      : '';

  return `<svg xmlns="http://www.w3.org/2000/svg" data-barcode-format="${geom.format}" viewBox="0 0 ${vbW} ${height}" preserveAspectRatio="none">${bgRect}${rects}${labelEl}</svg>`;
}

// ============================================================================
// 1. GS1 Mod-10 Check Digit & EAN-13 / EAN-8 / UPC-A (ISO/IEC 15420)
// ============================================================================

const EAN_L_CODES: readonly string[] = [
  '0001101', '0011001', '0010011', '0111101', '0100011',
  '0110001', '0101111', '0111011', '0110111', '0001011',
];

const EAN_G_CODES: readonly string[] = [
  '0100111', '0110011', '0011011', '0100001', '0011101',
  '0111001', '0000101', '0010001', '0001001', '0010111',
];

const EAN_R_CODES: readonly string[] = [
  '1110010', '1100110', '1101100', '1000010', '1011100',
  '1001110', '1010000', '1000100', '1001000', '1110100',
];

const EAN13_PARITY_TABLE: readonly string[] = [
  'LLLLLL', 'LLGLGG', 'LLGGLG', 'LLGGGL', 'LGLLGG',
  'LGGLLG', 'LGGGLL', 'LGLGLG', 'LGLGGL', 'LGGLGL',
];

export function computeGs1Mod10CheckDigit(digits: string): number {
  let sum = 0;
  const n = digits.length;
  for (let i = 0; i < n; i++) {
    const d = digits.charCodeAt(i) - 48;
    const weight = (n - 1 - i) % 2 === 0 ? 3 : 1;
    sum += d * weight;
  }
  return (10 - (sum % 10)) % 10;
}

function normalizeGs1Digits(raw: string, dataLen: number): string {
  const onlyDigits = (raw || '').replace(/\D+/g, '');
  let base: string;
  if (onlyDigits.length >= dataLen) {
    base = onlyDigits.slice(0, dataLen);
  } else {
    base = onlyDigits.padStart(dataLen, '0');
  }
  const check = computeGs1Mod10CheckDigit(base);
  return `${base}${check}`;
}

function bitsToRuns(
  bitGroups: Array<{ bits: string; isGuard?: boolean }>,
  quietLeft: number,
  quietRight: number
): { bars: Array<{ x: number; w: number; isGuard?: boolean }>; totalModules: number } {
  const bars: Array<{ x: number; w: number; isGuard?: boolean }> = [];
  let cursor = quietLeft;
  for (const grp of bitGroups) {
    let runStart = -1;
    for (let i = 0; i <= grp.bits.length; i++) {
      const isBar = i < grp.bits.length && grp.bits[i] === '1';
      if (isBar && runStart < 0) {
        runStart = i;
      } else if (!isBar && runStart >= 0) {
        bars.push({ x: cursor + runStart, w: i - runStart, isGuard: grp.isGuard });
        runStart = -1;
      }
    }
    cursor += grp.bits.length;
  }
  return { bars, totalModules: cursor + quietRight };
}

function encodeEan13Geometry(raw: string): IEncodedBarcodeGeometry1D {
  const full = normalizeGs1Digits(raw, 12);
  const first = full.charCodeAt(0) - 48;
  const parity = EAN13_PARITY_TABLE[first] ?? EAN13_PARITY_TABLE[0];

  let leftBits = '';
  for (let i = 0; i < 6; i++) {
    const d = full.charCodeAt(i + 1) - 48;
    leftBits += parity[i] === 'G' ? EAN_G_CODES[d] : EAN_L_CODES[d];
  }

  let rightBits = '';
  for (let i = 0; i < 6; i++) {
    const d = full.charCodeAt(i + 7) - 48;
    rightBits += EAN_R_CODES[d];
  }

  const { bars, totalModules } = bitsToRuns(
    [
      { bits: '101', isGuard: true },
      { bits: leftBits },
      { bits: '01010', isGuard: true },
      { bits: rightBits },
      { bits: '101', isGuard: true },
    ],
    7,
    7
  );

  return {
    kind: '1d',
    format: 'EAN13',
    bars,
    totalModules,
    displayText: full,
  };
}

function encodeEan8Geometry(raw: string): IEncodedBarcodeGeometry1D {
  const full = normalizeGs1Digits(raw, 7);
  let leftBits = '';
  for (let i = 0; i < 4; i++) {
    leftBits += EAN_L_CODES[full.charCodeAt(i) - 48];
  }
  let rightBits = '';
  for (let i = 4; i < 8; i++) {
    rightBits += EAN_R_CODES[full.charCodeAt(i) - 48];
  }
  const { bars, totalModules } = bitsToRuns(
    [
      { bits: '101', isGuard: true },
      { bits: leftBits },
      { bits: '01010', isGuard: true },
      { bits: rightBits },
      { bits: '101', isGuard: true },
    ],
    7,
    7
  );
  return {
    kind: '1d',
    format: 'EAN8',
    bars,
    totalModules,
    displayText: full,
  };
}

function encodeUpcAGeometry(raw: string): IEncodedBarcodeGeometry1D {
  const full = normalizeGs1Digits(raw, 11);
  let leftBits = '';
  for (let i = 0; i < 6; i++) {
    leftBits += EAN_L_CODES[full.charCodeAt(i) - 48];
  }
  let rightBits = '';
  for (let i = 6; i < 12; i++) {
    rightBits += EAN_R_CODES[full.charCodeAt(i) - 48];
  }
  const { bars, totalModules } = bitsToRuns(
    [
      { bits: '101', isGuard: true },
      { bits: leftBits },
      { bits: '01010', isGuard: true },
      { bits: rightBits },
      { bits: '101', isGuard: true },
    ],
    9,
    9
  );
  return {
    kind: '1d',
    format: 'UPC',
    bars,
    totalModules,
    displayText: full,
  };
}

// ============================================================================
// 2. ISO/IEC 16388 Code 39
// ============================================================================

const CODE39_PATTERNS: Record<string, string> = {
  '0': 'nnnwwnwnn', '1': 'wnnwnnnnw', '2': 'nnwwnnnnw', '3': 'wnwwnnnnn', '4': 'nnnwwnnnw',
  '5': 'wnnwwnnnn', '6': 'nnwwwnnnn', '7': 'nnnwnnwnw', '8': 'wnnwnnwnn', '9': 'nnwwnnwnn',
  A: 'wnnnnwnnw', B: 'nnwnnwnnw', C: 'wnwnnwnnn', D: 'nnnnwwnnw', E: 'wnnnwwnnn',
  F: 'nnwnwwnnn', G: 'nnnnnwwnw', H: 'wnnnnwwnn', I: 'nnwnnwwnn', J: 'nnnnwwwnn',
  K: 'wnnnnnnww', L: 'nnwnnnnww', M: 'wnwnnnnwn', N: 'nnnnwnnww', O: 'wnnnwnnwn',
  P: 'nnwnwnnwn', Q: 'nnnnnnwww', R: 'wnnnnnwwn', S: 'nnwnnnwwn', T: 'nnnnwnwwn',
  U: 'wwnnnnnnw', V: 'nwwnnnnnw', W: 'wwwnnnnnn', X: 'nwnnwnnnw', Y: 'wwnnwnnnn',
  Z: 'nwwnwnnnn', '-': 'nwnnnnwnw', '.': 'wwnnnnwnn', ' ': 'nwwnnnwnn', $: 'nwnwnwnnn',
  '/': 'nwnwnnnwn', '+': 'nwnnnwnwn', '%': 'nnnwnwnwn', '*': 'nwnnwnwnn',
};

function encodeCode39Geometry(raw: string): IEncodedBarcodeGeometry1D {
  const upper = (raw || '0').toUpperCase().replace(/\*/g, '');
  let cleaned = '';
  for (let i = 0; i < upper.length; i++) {
    const ch = upper[i];
    if (CODE39_PATTERNS[ch]) cleaned += ch;
  }
  if (!cleaned) cleaned = '0';

  const fullChars = `*${cleaned}*`;
  const bars: Array<{ x: number; w: number }> = [];
  let cursor = 6;

  for (let idx = 0; idx < fullChars.length; idx++) {
    const pat = CODE39_PATTERNS[fullChars[idx]] ?? CODE39_PATTERNS['0'];
    for (let e = 0; e < 9; e++) {
      const w = pat[e] === 'w' ? 3 : 1;
      if (e % 2 === 0) {
        bars.push({ x: cursor, w });
      }
      cursor += w;
    }
    if (idx < fullChars.length - 1) {
      cursor += 1; // Narrow inter-character gap
    }
  }

  return {
    kind: '1d',
    format: 'CODE39',
    bars,
    totalModules: cursor + 6,
    displayText: cleaned,
  };
}

// ============================================================================
// 3. GS1 ITF-14 (ISO/IEC 16390 Interleaved 2 of 5)
// ============================================================================

const ITF_DIGIT_WIDTHS: readonly string[] = [
  '11331', '31113', '13113', '33111', '11313',
  '31311', '13311', '11133', '31131', '13131',
];

function encodeItf14Geometry(raw: string): IEncodedBarcodeGeometry1D {
  const full = normalizeGs1Digits(raw, 13);
  const bars: Array<{ x: number; w: number }> = [];
  let cursor = 10; // GS1 10-module quiet zone

  // Start pattern: narrow bar, narrow space, narrow bar, narrow space (1111)
  bars.push({ x: cursor, w: 1 });
  cursor += 2;
  bars.push({ x: cursor, w: 1 });
  cursor += 2;

  for (let p = 0; p < 14; p += 2) {
    const dBar = full.charCodeAt(p) - 48;
    const dSpace = full.charCodeAt(p + 1) - 48;
    const patBar = ITF_DIGIT_WIDTHS[dBar] ?? ITF_DIGIT_WIDTHS[0];
    const patSpace = ITF_DIGIT_WIDTHS[dSpace] ?? ITF_DIGIT_WIDTHS[0];
    for (let k = 0; k < 5; k++) {
      const bw = Number(patBar[k]);
      const sw = Number(patSpace[k]);
      bars.push({ x: cursor, w: bw });
      cursor += bw + sw;
    }
  }

  // Stop pattern: wide bar (3), narrow space (1), narrow bar (1)
  bars.push({ x: cursor, w: 3 });
  cursor += 4;
  bars.push({ x: cursor, w: 1 });
  cursor += 1;

  return {
    kind: '1d',
    format: 'ITF14',
    bars,
    totalModules: cursor + 10,
    displayText: full,
  };
}

// ============================================================================
// 4. ISO/IEC 15417 Code 128 & GS1-128
// ============================================================================

const CODE128_PATTERNS: readonly string[] = [
  '212222', '222122', '222221', '121223', '121322', '131222', '122213', '122312',
  '132212', '221213', '221312', '231212', '112232', '122132', '122231', '113222',
  '123122', '123221', '223211', '221132', '221231', '213212', '223112', '312131',
  '311222', '321122', '321221', '312212', '322112', '322211', '212123', '212321',
  '232121', '111323', '131123', '131321', '112313', '132113', '132311', '211313',
  '231113', '231311', '112133', '112331', '132131', '113123', '113321', '133121',
  '313121', '211331', '231131', '213113', '213311', '213131', '311123', '311321',
  '331121', '312113', '312311', '332111', '314111', '221411', '431111', '111224',
  '111422', '121124', '121421', '141122', '141221', '112214', '112412', '122114',
  '122411', '142112', '142211', '241211', '221114', '413111', '241112', '134111',
  '111242', '121142', '121241', '114212', '124112', '124211', '411212', '421112',
  '421211', '212141', '214121', '412121', '111143', '111341', '131141', '114113',
  '114311', '411113', '411311', '113141', '114131', '311141', '411131', '211412',
  '211214', '211232', '2331112',
];

const GS1_FIXED_LENGTH_AIS = new Set([
  '00', '01', '02', '03', '04',
  '11', '12', '13', '14', '15', '16', '17', '18', '19', '20',
  '31', '32', '33', '34', '35', '36', '41',
]);

function encodeGs1Code128Codewords(rawText: string, includeLeadingFnc1: boolean): number[] {
  const codewords: number[] = [104]; // Start Code B
  if (includeLeadingFnc1) {
    codewords.push(102); // FNC1 right after Start symbol = GS1-128 indicator
  }

  const aiGroups = Array.from(rawText.matchAll(/\((\d{2,4})\)([^()]+)/g));
  if (includeLeadingFnc1 && aiGroups.length > 0) {
    aiGroups.forEach(([_, ai, val], idx) => {
      const seg = `${ai}${val}`;
      for (let i = 0; i < seg.length; i++) {
        const ch = seg.charCodeAt(i);
        if (ch >= 32 && ch <= 126) codewords.push(ch - 32);
      }
      const prefix2 = ai.slice(0, 2);
      if (idx < aiGroups.length - 1 && !GS1_FIXED_LENGTH_AIS.has(prefix2)) {
        codewords.push(102);
      }
    });
  } else {
    const clean = rawText.replace(/\x1d/g, '\u00f1');
    for (let i = 0; i < clean.length; i++) {
      const ch = clean.charCodeAt(i);
      if (ch === 0x00f1) {
        codewords.push(102);
      } else if (ch >= 32 && ch <= 126) {
        codewords.push(ch - 32);
      }
    }
  }

  let checksum = codewords[0];
  for (let i = 1; i < codewords.length; i++) {
    checksum = (checksum + codewords[i] * i) % 103;
  }
  codewords.push(checksum);
  codewords.push(106); // Stop pattern
  return codewords;
}

function encodeCode128OrGs1Geometry(rawText: string, isGs1: boolean): IEncodedBarcodeGeometry1D {
  const text = rawText || '00';
  const codewords = encodeGs1Code128Codewords(text, isGs1);
  const bars: Array<{ x: number; w: number }> = [];
  let cursor = 4;

  for (const cw of codewords) {
    const pat = CODE128_PATTERNS[cw] ?? CODE128_PATTERNS[0];
    for (let i = 0; i < pat.length; i++) {
      const w = Number(pat[i]);
      if (i % 2 === 0) {
        bars.push({ x: cursor, w });
      }
      cursor += w;
    }
  }
  return {
    kind: '1d',
    format: isGs1 ? 'GS1_128' : 'CODE128',
    bars,
    totalModules: cursor + 4,
    displayText: text,
  };
}

// ============================================================================
// 5. ISO/IEC 16022 ECC 200 Data Matrix 2D Matrix Generator
// ============================================================================

interface IDataMatrixSymbolSpec {
  symbolRows: number;
  symbolCols: number;
  regionDataRows: number;
  regionDataCols: number;
  horizRegions: number;
  vertRegions: number;
  dataCodewords: number;
  ecCodewords: number;
}

const DATAMATRIX_SPECS: readonly IDataMatrixSymbolSpec[] = [
  { symbolRows: 10, symbolCols: 10, regionDataRows: 8, regionDataCols: 8, horizRegions: 1, vertRegions: 1, dataCodewords: 3, ecCodewords: 5 },
  { symbolRows: 12, symbolCols: 12, regionDataRows: 10, regionDataCols: 10, horizRegions: 1, vertRegions: 1, dataCodewords: 5, ecCodewords: 7 },
  { symbolRows: 14, symbolCols: 14, regionDataRows: 12, regionDataCols: 12, horizRegions: 1, vertRegions: 1, dataCodewords: 8, ecCodewords: 10 },
  { symbolRows: 16, symbolCols: 16, regionDataRows: 14, regionDataCols: 14, horizRegions: 1, vertRegions: 1, dataCodewords: 12, ecCodewords: 12 },
  { symbolRows: 18, symbolCols: 18, regionDataRows: 16, regionDataCols: 16, horizRegions: 1, vertRegions: 1, dataCodewords: 18, ecCodewords: 14 },
  { symbolRows: 20, symbolCols: 20, regionDataRows: 18, regionDataCols: 18, horizRegions: 1, vertRegions: 1, dataCodewords: 22, ecCodewords: 18 },
  { symbolRows: 22, symbolCols: 22, regionDataRows: 20, regionDataCols: 20, horizRegions: 1, vertRegions: 1, dataCodewords: 30, ecCodewords: 20 },
  { symbolRows: 24, symbolCols: 24, regionDataRows: 22, regionDataCols: 22, horizRegions: 1, vertRegions: 1, dataCodewords: 36, ecCodewords: 24 },
  { symbolRows: 26, symbolCols: 26, regionDataRows: 24, regionDataCols: 24, horizRegions: 1, vertRegions: 1, dataCodewords: 44, ecCodewords: 28 },
  { symbolRows: 32, symbolCols: 32, regionDataRows: 14, regionDataCols: 14, horizRegions: 2, vertRegions: 2, dataCodewords: 62, ecCodewords: 36 },
  { symbolRows: 36, symbolCols: 36, regionDataRows: 16, regionDataCols: 16, horizRegions: 2, vertRegions: 2, dataCodewords: 86, ecCodewords: 42 },
  { symbolRows: 40, symbolCols: 40, regionDataRows: 18, regionDataCols: 18, horizRegions: 2, vertRegions: 2, dataCodewords: 114, ecCodewords: 48 },
];

const DM_GF_EXP = new Uint8Array(512);
const DM_GF_LOG = new Uint8Array(256);
(() => {
  let x = 1;
  for (let i = 0; i < 255; i++) {
    DM_GF_EXP[i] = x;
    DM_GF_EXP[i + 255] = x;
    DM_GF_LOG[x] = i;
    x <<= 1;
    if (x >= 256) x ^= 0x12d;
  }
})();

function dmGfMul(a: number, b: number): number {
  if (a === 0 || b === 0) return 0;
  return DM_GF_EXP[DM_GF_LOG[a] + DM_GF_LOG[b]];
}

function computeDataMatrixEcc200(data: number[], ecCount: number): number[] {
  const gen = new Array<number>(ecCount + 1).fill(0);
  gen[0] = 1;
  for (let i = 1; i <= ecCount; i++) {
    const factor = DM_GF_EXP[i];
    for (let j = i; j >= 1; j--) {
      gen[j] = gen[j - 1] ^ dmGfMul(gen[j], factor);
    }
    gen[0] = dmGfMul(gen[0], factor);
  }

  const ecc = new Array<number>(ecCount).fill(0);
  for (const byte of data) {
    const feedback = byte ^ ecc[ecCount - 1];
    for (let j = ecCount - 1; j > 0; j--) {
      ecc[j] = ecc[j - 1] ^ dmGfMul(feedback, gen[j]);
    }
    ecc[0] = dmGfMul(feedback, gen[0]);
  }
  return ecc.reverse();
}

function encodeDataMatrixCodewords(text: string): { codewords: number[]; spec: IDataMatrixSymbolSpec } {
  const utf8 = Array.from(new TextEncoder().encode(text || 'DM'));
  const rawCw: number[] = [];
  let i = 0;
  while (i < utf8.length) {
    const b0 = utf8[i];
    const b1 = utf8[i + 1];
    if (b0 >= 48 && b0 <= 57 && b1 !== undefined && b1 >= 48 && b1 <= 57) {
      rawCw.push(130 + (b0 - 48) * 10 + (b1 - 48));
      i += 2;
    } else if (b0 < 128) {
      rawCw.push(b0 + 1);
      i++;
    } else {
      rawCw.push(235);
      rawCw.push(b0 - 127);
      i++;
    }
  }

  const maxCap = DATAMATRIX_SPECS[DATAMATRIX_SPECS.length - 1].dataCodewords;
  const trimmedCw = rawCw.slice(0, maxCap);
  const spec =
    DATAMATRIX_SPECS.find((s) => s.dataCodewords >= trimmedCw.length) ??
    DATAMATRIX_SPECS[DATAMATRIX_SPECS.length - 1];

  if (trimmedCw.length < spec.dataCodewords) {
    trimmedCw.push(129);
    while (trimmedCw.length < spec.dataCodewords) {
      const pos = trimmedCw.length + 1;
      const pseudo = ((149 * pos) % 253) + 1;
      const padVal = 129 + pseudo;
      trimmedCw.push(padVal <= 254 ? padVal : padVal - 254);
    }
  }

  const ec = computeDataMatrixEcc200(trimmedCw, spec.ecCodewords);
  return { codewords: [...trimmedCw, ...ec], spec };
}

function placeDataMatrixModules(codewords: number[], numRows: number, numCols: number): Uint8Array {
  const grid = new Int8Array(numRows * numCols).fill(-1);

  const setModule = (row: number, col: number, cwIdx: number, bitIdx: number) => {
    let r = row;
    let c = col;
    if (r < 0) {
      r += numRows;
      c += 4 - ((numRows + 4) % 8);
    }
    if (c < 0) {
      c += numCols;
      r += 4 - ((numCols + 4) % 8);
    }
    if (r >= 0 && r < numRows && c >= 0 && c < numCols) {
      const cw = codewords[cwIdx] ?? 0;
      grid[r * numCols + c] = (cw >>> (7 - bitIdx)) & 1;
    }
  };

  const utah = (row: number, col: number, cwIdx: number) => {
    setModule(row - 2, col - 2, cwIdx, 0);
    setModule(row - 2, col - 1, cwIdx, 1);
    setModule(row - 1, col - 2, cwIdx, 2);
    setModule(row - 1, col - 1, cwIdx, 3);
    setModule(row - 1, col, cwIdx, 4);
    setModule(row, col - 2, cwIdx, 5);
    setModule(row, col - 1, cwIdx, 6);
    setModule(row, col, cwIdx, 7);
  };

  const corner1 = (cwIdx: number) => {
    setModule(numRows - 1, 0, cwIdx, 0);
    setModule(numRows - 1, 1, cwIdx, 1);
    setModule(numRows - 1, 2, cwIdx, 2);
    setModule(0, numCols - 2, cwIdx, 3);
    setModule(0, numCols - 1, cwIdx, 4);
    setModule(1, numCols - 1, cwIdx, 5);
    setModule(2, numCols - 1, cwIdx, 6);
    setModule(3, numCols - 1, cwIdx, 7);
  };

  const corner2 = (cwIdx: number) => {
    setModule(numRows - 3, 0, cwIdx, 0);
    setModule(numRows - 2, 0, cwIdx, 1);
    setModule(numRows - 1, 0, cwIdx, 2);
    setModule(0, numCols - 4, cwIdx, 3);
    setModule(0, numCols - 3, cwIdx, 4);
    setModule(0, numCols - 2, cwIdx, 5);
    setModule(0, numCols - 1, cwIdx, 6);
    setModule(1, numCols - 1, cwIdx, 7);
  };

  const corner3 = (cwIdx: number) => {
    setModule(numRows - 3, 0, cwIdx, 0);
    setModule(numRows - 2, 0, cwIdx, 1);
    setModule(numRows - 1, 0, cwIdx, 2);
    setModule(0, numCols - 2, cwIdx, 3);
    setModule(0, numCols - 1, cwIdx, 4);
    setModule(1, numCols - 1, cwIdx, 5);
    setModule(2, numCols - 1, cwIdx, 6);
    setModule(3, numCols - 1, cwIdx, 7);
  };

  const corner4 = (cwIdx: number) => {
    setModule(numRows - 1, 0, cwIdx, 0);
    setModule(numRows - 1, numCols - 1, cwIdx, 1);
    setModule(0, numCols - 3, cwIdx, 2);
    setModule(0, numCols - 2, cwIdx, 3);
    setModule(0, numCols - 1, cwIdx, 4);
    setModule(1, numCols - 3, cwIdx, 5);
    setModule(1, numCols - 2, cwIdx, 6);
    setModule(1, numCols - 1, cwIdx, 7);
  };

  let cwIdx = 0;
  let row = 4;
  let col = 0;

  do {
    if (row === numRows && col === 0) corner1(cwIdx++);
    if (row === numRows - 2 && col === 0 && numCols % 4 !== 0) corner2(cwIdx++);
    if (row === numRows - 2 && col === 0 && numCols % 8 === 4) corner3(cwIdx++);
    if (row === numRows + 4 && col === 2 && numCols % 8 === 0) corner4(cwIdx++);

    do {
      if (row < numRows && col >= 0 && grid[row * numCols + col] === -1) {
        utah(row, col, cwIdx++);
      }
      row -= 2;
      col += 2;
    } while (row >= 0 && col < numCols);
    row += 1;
    col += 3;

    do {
      if (row >= 0 && col < numCols && grid[row * numCols + col] === -1) {
        utah(row, col, cwIdx++);
      }
      row += 2;
      col -= 2;
    } while (row < numRows && col >= 0);
    row += 3;
    col += 1;
  } while (row < numRows || col < numCols);

  if (grid[numRows * numCols - 1] === -1) {
    grid[numRows * numCols - 1] = 1;
    grid[(numRows - 2) * numCols + (numCols - 2)] = 1;
  }

  const out = new Uint8Array(numRows * numCols);
  for (let i = 0; i < grid.length; i++) {
    out[i] = grid[i] === 1 ? 1 : 0;
  }
  return out;
}

function encodeDataMatrixGeometry(text: string): IEncodedBarcodeGeometry2D {
  const { codewords, spec } = encodeDataMatrixCodewords(text);
  const totalDataRows = spec.regionDataRows * spec.vertRegions;
  const totalDataCols = spec.regionDataCols * spec.horizRegions;
  const dataBits = placeDataMatrixModules(codewords, totalDataRows, totalDataCols);

  const symR = spec.symbolRows;
  const symC = spec.symbolCols;
  const matrix = new Uint8Array(symR * symC);

  const regFullR = spec.regionDataRows + 2;
  const regFullC = spec.regionDataCols + 2;

  for (let vr = 0; vr < spec.vertRegions; vr++) {
    for (let hr = 0; hr < spec.horizRegions; hr++) {
      const originR = vr * regFullR;
      const originC = hr * regFullC;

      for (let c = 0; c < regFullC; c++) {
        matrix[originR * symC + (originC + c)] = c % 2 === 0 ? 1 : 0;
        matrix[(originR + regFullR - 1) * symC + (originC + c)] = 1;
      }
      for (let r = 0; r < regFullR; r++) {
        matrix[(originR + r) * symC + originC] = 1;
        matrix[(originR + r) * symC + (originC + regFullC - 1)] = r % 2 === 1 ? 1 : 0;
      }

      for (let dr = 0; dr < spec.regionDataRows; dr++) {
        for (let dc = 0; dc < spec.regionDataCols; dc++) {
          const bit =
            dataBits[
              (vr * spec.regionDataRows + dr) * totalDataCols +
                (hr * spec.regionDataCols + dc)
            ];
          matrix[(originR + 1 + dr) * symC + (originC + 1 + dc)] = bit;
        }
      }
    }
  }

  return {
    kind: '2d',
    format: 'DATAMATRIX',
    rows: symR,
    cols: symC,
    matrix,
    rowModuleHeight: 1,
  };
}

function renderDataMatrixSvg(text: string, color: string, bgColor?: string): string {
  const geom = encodeDataMatrixGeometry(text);
  const quiet = 1;
  const vbW = geom.cols + quiet * 2;
  const vbH = geom.rows + quiet * 2;
  const bgRect =
    bgColor && bgColor !== 'transparent'
      ? `<rect x="0" y="0" width="${vbW}" height="${vbH}" fill="${escapeXmlText(bgColor)}"/>`
      : '';
  const pathParts: string[] = [];
  for (let r = 0; r < geom.rows; r++) {
    for (let c = 0; c < geom.cols; c++) {
      if (geom.matrix[r * geom.cols + c] === 1) {
        pathParts.push(`M${c + quiet},${r + quiet}h1v1h-1z`);
      }
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" data-barcode-format="DATAMATRIX" viewBox="0 0 ${vbW} ${vbH}" shape-rendering="crispEdges">${bgRect}<path d="${pathParts.join('')}" fill="${escapeXmlText(color)}"/></svg>`;
}

// ============================================================================
// 6. ISO/IEC 15438 PDF417 Stacked 2D Linear Barcode Generator
// ============================================================================

const PDF417_START_BITS = '11111111010101000';
const PDF417_STOP_BITS = '111111101000101001';

const PDF417_CLUSTER_PATTERNS: readonly [string[], string[], string[]] = (() => {
  const c0: string[] = [];
  const c3: string[] = [];
  const c6: string[] = [];

  const weights = new Int32Array(8);
  const walk = (idx: number, rem: number) => {
    if (idx === 7) {
      if (rem >= 1 && rem <= 6) {
        weights[7] = rem;
        const cluster =
          (((weights[0] - weights[1] + weights[2] - weights[3] + weights[4] - weights[5] + weights[6] - weights[7]) % 9) + 9) % 9;
        if (cluster === 0 || cluster === 3 || cluster === 6) {
          const target = cluster === 0 ? c0 : cluster === 3 ? c3 : c6;
          if (target.length < 929) {
            let bits = '';
            for (let k = 0; k < 8; k++) {
              bits += (k % 2 === 0 ? '1' : '0').repeat(weights[k]);
            }
            target.push(bits);
          }
        }
      }
      return;
    }
    const minNeededAfter = 7 - idx;
    const maxAllowedAfter = (7 - idx) * 6;
    const lo = Math.max(1, rem - maxAllowedAfter);
    const hi = Math.min(6, rem - minNeededAfter);
    for (let w = lo; w <= hi; w++) {
      weights[idx] = w;
      walk(idx + 1, rem - w);
      if (c0.length >= 929 && c3.length >= 929 && c6.length >= 929) return;
    }
  };
  walk(0, 17);
  return [c0, c3, c6];
})();

function computePdf417ErrorCorrection(dataCw: number[], ecLevel = 2): number[] {
  const k = 1 << (ecLevel + 1);
  const MOD = 929;
  const a = new Array<number>(k + 1).fill(0);
  a[0] = 1;
  let power3 = 3;
  for (let i = 1; i <= k; i++) {
    for (let j = i; j >= 1; j--) {
      a[j] = (a[j - 1] + MOD - ((a[j] * power3) % MOD)) % MOD;
    }
    a[0] = (MOD - ((a[0] * power3) % MOD)) % MOD;
    power3 = (power3 * 3) % MOD;
  }
  const e = new Array<number>(k).fill(0);
  for (const d of dataCw) {
    const t = (d + e[k - 1]) % MOD;
    for (let j = k - 1; j > 0; j--) {
      e[j] = (e[j - 1] + MOD - ((t * (MOD - a[j])) % MOD)) % MOD;
    }
    e[0] = (MOD - ((t * (MOD - a[0])) % MOD)) % MOD;
  }
  return e.reverse().map((v) => (v === 0 ? 0 : MOD - v));
}

function encodePdf417ByteCompaction(text: string): number[] {
  const bytes = Array.from(new TextEncoder().encode(text || 'PDF417'));
  const cw: number[] = [bytes.length % 6 === 0 ? 924 : 901];
  let idx = 0;
  while (idx + 6 <= bytes.length) {
    let val = 0n;
    for (let i = 0; i < 6; i++) {
      val = val * 256n + BigInt(bytes[idx + i]);
    }
    const group = new Array<number>(5);
    for (let i = 4; i >= 0; i--) {
      group[i] = Number(val % 900n);
      val /= 900n;
    }
    cw.push(...group);
    idx += 6;
  }
  while (idx < bytes.length) {
    cw.push(bytes[idx++]);
  }
  return cw;
}

function encodePdf417Geometry(text: string): IEncodedBarcodeGeometry2D {
  const payloadCw = encodePdf417ByteCompaction(text);
  const ecLevel = 2;
  const ecLen = 8;
  const cols = payloadCw.length > 24 ? 4 : payloadCw.length > 10 ? 3 : 2;
  const rawTotalNeeded = 1 + payloadCw.length + ecLen;
  const rows = Math.min(90, Math.max(3, Math.ceil(rawTotalNeeded / cols)));
  const dataCapacity = rows * cols - ecLen;

  const dataStream = [dataCapacity, ...payloadCw.slice(0, dataCapacity - 1)];
  while (dataStream.length < dataCapacity) {
    dataStream.push(900);
  }

  const ecCw = computePdf417ErrorCorrection(dataStream, ecLevel);
  const allCodewords = [...dataStream, ...ecCw];

  const rowWidthModules = 17 + (cols + 2) * 17 + 18;
  const matrix = new Uint8Array(rows * rowWidthModules);

  const z = ecLevel * 3 + Math.floor((rows - 1) / 3);
  const v = cols - 1;
  const xInd = Math.floor((rows - 1) / 3);

  for (let r = 0; r < rows; r++) {
    const clusterIdx = r % 3;
    const table = PDF417_CLUSTER_PATTERNS[clusterIdx];
    const rowMod3 = r % 3;

    const leftInd = 30 * xInd + (rowMod3 === 0 ? v : rowMod3 === 1 ? z : (rows - 1) % 3);
    const rightInd = 30 * xInd + (rowMod3 === 0 ? v : rowMod3 === 1 ? (rows - 1) % 3 : z);

    const rowCw = [
      leftInd % 929,
      ...allCodewords.slice(r * cols, (r + 1) * cols),
      rightInd % 929,
    ];

    const bitStr =
      PDF417_START_BITS +
      rowCw.map((cw) => table[cw % table.length] ?? table[0]).join('') +
      PDF417_STOP_BITS;

    for (let m = 0; m < rowWidthModules; m++) {
      matrix[r * rowWidthModules + m] = bitStr[m] === '1' ? 1 : 0;
    }
  }

  return {
    kind: '2d',
    format: 'PDF417',
    rows,
    cols: rowWidthModules,
    matrix,
    rowModuleHeight: 3,
  };
}

function renderPdf417Svg(text: string, color: string, bgColor?: string): string {
  const geom = encodePdf417Geometry(text);
  const quietX = 2;
  const quietY = 2;
  const rowHeight = geom.rowModuleHeight ?? 3;
  const vbW = geom.cols + quietX * 2;
  const vbH = geom.rows * rowHeight + quietY * 2;
  const bgRect =
    bgColor && bgColor !== 'transparent'
      ? `<rect x="0" y="0" width="${vbW}" height="${vbH}" fill="${escapeXmlText(bgColor)}"/>`
      : '';

  const rects: string[] = [];
  for (let r = 0; r < geom.rows; r++) {
    let runStart = -1;
    for (let m = 0; m <= geom.cols; m++) {
      const isBar = m < geom.cols && geom.matrix[r * geom.cols + m] === 1;
      if (isBar && runStart < 0) {
        runStart = m;
      } else if (!isBar && runStart >= 0) {
        rects.push(
          `<rect x="${quietX + runStart}" y="${quietY + r * rowHeight}" width="${m - runStart}" height="${rowHeight}" fill="${escapeXmlText(color)}"/>`
        );
        runStart = -1;
      }
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" data-barcode-format="PDF417" viewBox="0 0 ${vbW} ${vbH}" shape-rendering="crispEdges">${bgRect}${rects.join('')}</svg>`;
}

// ============================================================================
// 7. Unified Industrial Barcode Dispatcher (All 9 Symbologies)
// ============================================================================

export function encodeIndustrialBarcodeGeometry(
  text: string,
  format: SheetBarcodeFormat = 'CODE128'
): IEncodedBarcodeGeometry {
  switch (format) {
    case 'EAN13':
      return encodeEan13Geometry(text);
    case 'EAN8':
      return encodeEan8Geometry(text);
    case 'UPC':
      return encodeUpcAGeometry(text);
    case 'CODE39':
      return encodeCode39Geometry(text);
    case 'ITF14':
      return encodeItf14Geometry(text);
    case 'GS1_128':
      return encodeCode128OrGs1Geometry(text, true);
    case 'DATAMATRIX':
      return encodeDataMatrixGeometry(text);
    case 'PDF417':
      return encodePdf417Geometry(text);
    case 'CODE128':
    default:
      return encodeCode128OrGs1Geometry(text, false);
  }
}

/**
 * Pure-TS industrial 1D/2D barcode SVG generator supporting all 9 `SheetBarcodeFormat` symbologies
 * (`CODE128`, `EAN13`, `EAN8`, `UPC`, `CODE39`, `ITF14`, `GS1_128`, `DATAMATRIX`, `PDF417`)
 * with ZERO silent fallback between formats.
 */
export function renderIndustrialBarcodeSvg(
  text: string,
  format: SheetBarcodeFormat = 'CODE128',
  options?: IBarcodeRenderOptions
): string {
  const color = options?.color || '#0f172a';
  const bgColor = options?.bgColor;

  if (format === 'DATAMATRIX') {
    return renderDataMatrixSvg(text, color, bgColor);
  }
  if (format === 'PDF417') {
    return renderPdf417Svg(text, color, bgColor);
  }

  const geom = encodeIndustrialBarcodeGeometry(text, format) as IEncodedBarcodeGeometry1D;
  return wrap1DBarcodeSvg(geom, options);
}

/**
 * Returns a ready-to-bind `data:image/svg+xml;utf8,...` URI for any `SheetBarcodeFormat`.
 */
export function renderIndustrialBarcodeDataUri(
  text: string,
  format: SheetBarcodeFormat = 'CODE128',
  options?: IBarcodeRenderOptions
): string {
  const svg = renderIndustrialBarcodeSvg(text, format, options);
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

// ============================================================================
// 8. Pure-TS ISO/IEC 18004 QR Code Matrix & SVG Generator (Versions 1..10)
// ============================================================================

interface IQrBlockSpec {
  ecPerBlock: number;
  b1: number;
  d1: number;
  b2: number;
  d2: number;
}

const QR_VERSION_SPECS: ReadonlyArray<Record<'L' | 'M' | 'Q' | 'H', IQrBlockSpec>> = [
  // Index 0 unused (1-based versions 1..10)
  { L: { ecPerBlock: 7, b1: 1, d1: 19, b2: 0, d2: 0 }, M: { ecPerBlock: 10, b1: 1, d1: 16, b2: 0, d2: 0 }, Q: { ecPerBlock: 13, b1: 1, d1: 13, b2: 0, d2: 0 }, H: { ecPerBlock: 17, b1: 1, d1: 9, b2: 0, d2: 0 } },
  { L: { ecPerBlock: 7, b1: 1, d1: 19, b2: 0, d2: 0 }, M: { ecPerBlock: 10, b1: 1, d1: 16, b2: 0, d2: 0 }, Q: { ecPerBlock: 13, b1: 1, d1: 13, b2: 0, d2: 0 }, H: { ecPerBlock: 17, b1: 1, d1: 9, b2: 0, d2: 0 } },
  { L: { ecPerBlock: 10, b1: 1, d1: 34, b2: 0, d2: 0 }, M: { ecPerBlock: 16, b1: 1, d1: 28, b2: 0, d2: 0 }, Q: { ecPerBlock: 22, b1: 1, d1: 22, b2: 0, d2: 0 }, H: { ecPerBlock: 28, b1: 1, d1: 16, b2: 0, d2: 0 } },
  { L: { ecPerBlock: 15, b1: 1, d1: 55, b2: 0, d2: 0 }, M: { ecPerBlock: 26, b1: 1, d1: 44, b2: 0, d2: 0 }, Q: { ecPerBlock: 18, b1: 2, d1: 17, b2: 0, d2: 0 }, H: { ecPerBlock: 22, b1: 2, d1: 13, b2: 0, d2: 0 } },
  { L: { ecPerBlock: 20, b1: 1, d1: 80, b2: 0, d2: 0 }, M: { ecPerBlock: 18, b1: 2, d1: 32, b2: 0, d2: 0 }, Q: { ecPerBlock: 26, b1: 2, d1: 24, b2: 0, d2: 0 }, H: { ecPerBlock: 16, b1: 4, d1: 9, b2: 0, d2: 0 } },
  { L: { ecPerBlock: 26, b1: 1, d1: 108, b2: 0, d2: 0 }, M: { ecPerBlock: 24, b1: 2, d1: 43, b2: 0, d2: 0 }, Q: { ecPerBlock: 18, b1: 2, d1: 15, b2: 2, d2: 16 }, H: { ecPerBlock: 22, b1: 2, d1: 11, b2: 2, d2: 12 } },
  { L: { ecPerBlock: 18, b1: 2, d1: 68, b2: 0, d2: 0 }, M: { ecPerBlock: 16, b1: 4, d1: 27, b2: 0, d2: 0 }, Q: { ecPerBlock: 24, b1: 4, d1: 19, b2: 0, d2: 0 }, H: { ecPerBlock: 28, b1: 4, d1: 15, b2: 0, d2: 0 } },
  { L: { ecPerBlock: 20, b1: 2, d1: 78, b2: 0, d2: 0 }, M: { ecPerBlock: 18, b1: 4, d1: 31, b2: 0, d2: 0 }, Q: { ecPerBlock: 18, b1: 2, d1: 14, b2: 4, d2: 15 }, H: { ecPerBlock: 26, b1: 4, d1: 13, b2: 1, d2: 14 } },
  { L: { ecPerBlock: 24, b1: 2, d1: 97, b2: 0, d2: 0 }, M: { ecPerBlock: 22, b1: 2, d1: 38, b2: 2, d2: 39 }, Q: { ecPerBlock: 22, b1: 4, d1: 18, b2: 2, d2: 19 }, H: { ecPerBlock: 26, b1: 4, d1: 14, b2: 2, d2: 15 } },
  { L: { ecPerBlock: 30, b1: 2, d1: 116, b2: 0, d2: 0 }, M: { ecPerBlock: 22, b1: 3, d1: 36, b2: 2, d2: 37 }, Q: { ecPerBlock: 20, b1: 4, d1: 16, b2: 4, d2: 17 }, H: { ecPerBlock: 24, b1: 4, d1: 12, b2: 4, d2: 13 } },
  { L: { ecPerBlock: 18, b1: 2, d1: 68, b2: 2, d2: 69 }, M: { ecPerBlock: 26, b1: 4, d1: 43, b2: 1, d2: 44 }, Q: { ecPerBlock: 24, b1: 6, d1: 19, b2: 2, d2: 20 }, H: { ecPerBlock: 28, b1: 6, d1: 15, b2: 2, d2: 16 } },
];

const QR_ALIGN_CENTERS: ReadonlyArray<readonly number[]> = [
  [],
  [],
  [6, 18],
  [6, 22],
  [6, 26],
  [6, 30],
  [6, 34],
  [6, 22, 38],
  [6, 24, 42],
  [6, 26, 46],
  [6, 28, 50],
];

const QR_GF_EXP = new Uint8Array(512);
const QR_GF_LOG = new Uint8Array(256);
(() => {
  let x = 1;
  for (let i = 0; i < 255; i++) {
    QR_GF_EXP[i] = x;
    QR_GF_EXP[i + 255] = x;
    QR_GF_LOG[x] = i;
    x <<= 1;
    if (x >= 256) x ^= 0x11d; // ISO/IEC 18004 GF(256) primitive polynomial x^8 + x^4 + x^3 + x^2 + 1
  }
})();

function qrGfMul(a: number, b: number): number {
  if (a === 0 || b === 0) return 0;
  return QR_GF_EXP[QR_GF_LOG[a] + QR_GF_LOG[b]];
}

function computeQrReedSolomon(data: number[], ecLen: number): number[] {
  let gen = [1];
  for (let i = 0; i < ecLen; i++) {
    const root = QR_GF_EXP[i];
    const next = new Array<number>(gen.length + 1).fill(0);
    for (let j = 0; j < gen.length; j++) {
      next[j] ^= gen[j];
      next[j + 1] ^= qrGfMul(gen[j], root);
    }
    gen = next;
  }

  const rem = new Array<number>(ecLen).fill(0);
  for (const byte of data) {
    const factor = byte ^ rem[0];
    rem.shift();
    rem.push(0);
    if (factor !== 0) {
      for (let j = 0; j < ecLen; j++) {
        rem[j] ^= qrGfMul(gen[j + 1], factor);
      }
    }
  }
  return rem;
}

function computeQrFormatBits(errorLevel: 'L' | 'M' | 'Q' | 'H', mask: number): number {
  const ecIndicator = errorLevel === 'L' ? 1 : errorLevel === 'M' ? 0 : errorLevel === 'Q' ? 3 : 2;
  const data = (ecIndicator << 3) | (mask & 7);
  let rem = data << 10;
  for (let i = 14; i >= 10; i--) {
    if ((rem >>> i) & 1) {
      rem ^= 0x537 << (i - 10);
    }
  }
  return ((data << 10) | rem) ^ 0x5412;
}

function computeQrVersionBits(version: number): number {
  let rem = version << 12;
  for (let i = 17; i >= 12; i--) {
    if ((rem >>> i) & 1) {
      rem ^= 0x1f25 << (i - 12);
    }
  }
  return (version << 12) | rem;
}

function evaluateQrMaskPenalty(modules: Uint8Array, size: number): number {
  let penalty = 0;

  // Rule 1: 5+ consecutive modules of same color in row/col
  for (let r = 0; r < size; r++) {
    let runColor = modules[r * size];
    let runLen = 1;
    for (let c = 1; c < size; c++) {
      const bit = modules[r * size + c];
      if (bit === runColor) {
        runLen++;
      } else {
        if (runLen >= 5) penalty += 3 + (runLen - 5);
        runColor = bit;
        runLen = 1;
      }
    }
    if (runLen >= 5) penalty += 3 + (runLen - 5);
  }
  for (let c = 0; c < size; c++) {
    let runColor = modules[c];
    let runLen = 1;
    for (let r = 1; r < size; r++) {
      const bit = modules[r * size + c];
      if (bit === runColor) {
        runLen++;
      } else {
        if (runLen >= 5) penalty += 3 + (runLen - 5);
        runColor = bit;
        runLen = 1;
      }
    }
    if (runLen >= 5) penalty += 3 + (runLen - 5);
  }

  // Rule 2: 2x2 solid blocks
  for (let r = 0; r < size - 1; r++) {
    for (let c = 0; c < size - 1; c++) {
      const b = modules[r * size + c];
      if (
        b === modules[r * size + c + 1] &&
        b === modules[(r + 1) * size + c] &&
        b === modules[(r + 1) * size + c + 1]
      ) {
        penalty += 3;
      }
    }
  }

  // Rule 4: dark module balance
  let dark = 0;
  for (let i = 0; i < modules.length; i++) dark += modules[i];
  const pct = (dark * 100) / modules.length;
  penalty += Math.floor(Math.abs(pct - 50) / 5) * 10;

  return penalty;
}

export interface IQrCodeMatrixResult {
  size: number;
  version: number;
  errorLevel: 'L' | 'M' | 'Q' | 'H';
  modules: Uint8Array;
}

export function encodeQrCodeMatrix(
  text: string,
  errorLevel: 'L' | 'M' | 'Q' | 'H' = 'M'
): IQrCodeMatrixResult {
  const ec: 'L' | 'M' | 'Q' | 'H' =
    errorLevel === 'L' || errorLevel === 'M' || errorLevel === 'Q' || errorLevel === 'H'
      ? errorLevel
      : 'M';
  const rawUtf8 = Array.from(new TextEncoder().encode(text ?? ''));

  let chosenVersion = 10;
  for (let v = 1; v <= 10; v++) {
    const spec = QR_VERSION_SPECS[v][ec];
    const totalDataCap = spec.b1 * spec.d1 + spec.b2 * spec.d2;
    const countBits = v <= 9 ? 8 : 16;
    const neededBits = 4 + countBits + rawUtf8.length * 8;
    if (Math.ceil(neededBits / 8) <= totalDataCap) {
      chosenVersion = v;
      break;
    }
  }

  const spec = QR_VERSION_SPECS[chosenVersion][ec];
  const totalDataCw = spec.b1 * spec.d1 + spec.b2 * spec.d2;
  const countBits = chosenVersion <= 9 ? 8 : 16;
  const maxBytes = Math.max(0, Math.floor((totalDataCw * 8 - 4 - countBits) / 8));
  const payload = rawUtf8.slice(0, maxBytes);

  const bitBuf: number[] = [];
  const pushBits = (val: number, len: number) => {
    for (let i = len - 1; i >= 0; i--) {
      bitBuf.push((val >>> i) & 1);
    }
  };

  pushBits(0b0100, 4); // Byte mode
  pushBits(payload.length, countBits);
  for (const b of payload) pushBits(b, 8);

  const maxDataBits = totalDataCw * 8;
  const terminator = Math.min(4, maxDataBits - bitBuf.length);
  pushBits(0, terminator);
  while (bitBuf.length % 8 !== 0) bitBuf.push(0);

  const dataCw: number[] = [];
  for (let i = 0; i < bitBuf.length; i += 8) {
    let byte = 0;
    for (let k = 0; k < 8; k++) byte = (byte << 1) | bitBuf[i + k];
    dataCw.push(byte);
  }
  const padBytes = [0xec, 0x11];
  let padIdx = 0;
  while (dataCw.length < totalDataCw) {
    dataCw.push(padBytes[padIdx++ % 2]);
  }

  // Split into blocks & compute Reed-Solomon EC
  const dataBlocks: number[][] = [];
  const ecBlocks: number[][] = [];
  let offset = 0;
  for (let b = 0; b < spec.b1; b++) {
    const blk = dataCw.slice(offset, offset + spec.d1);
    offset += spec.d1;
    dataBlocks.push(blk);
    ecBlocks.push(computeQrReedSolomon(blk, spec.ecPerBlock));
  }
  for (let b = 0; b < spec.b2; b++) {
    const blk = dataCw.slice(offset, offset + spec.d2);
    offset += spec.d2;
    dataBlocks.push(blk);
    ecBlocks.push(computeQrReedSolomon(blk, spec.ecPerBlock));
  }

  const interleaved: number[] = [];
  const maxDataBlockLen = Math.max(spec.d1, spec.d2);
  for (let i = 0; i < maxDataBlockLen; i++) {
    for (const blk of dataBlocks) {
      if (i < blk.length) interleaved.push(blk[i]);
    }
  }
  for (let i = 0; i < spec.ecPerBlock; i++) {
    for (const blk of ecBlocks) {
      if (i < blk.length) interleaved.push(blk[i]);
    }
  }

  const size = 17 + chosenVersion * 4;
  const baseModules = new Uint8Array(size * size);
  const isFunc = new Uint8Array(size * size);

  const setFunc = (r: number, c: number, dark: boolean) => {
    if (r >= 0 && r < size && c >= 0 && c < size) {
      baseModules[r * size + c] = dark ? 1 : 0;
      isFunc[r * size + c] = 1;
    }
  };

  const drawFinder = (topR: number, leftC: number) => {
    for (let dr = -1; dr <= 7; dr++) {
      for (let dc = -1; dc <= 7; dc++) {
        const r = topR + dr;
        const c = leftC + dc;
        if (r < 0 || r >= size || c < 0 || c >= size) continue;
        const inOuter = dr >= 0 && dr <= 6 && dc >= 0 && dc <= 6;
        const onBorder = dr === 0 || dr === 6 || dc === 0 || dc === 6;
        const inCore = dr >= 2 && dr <= 4 && dc >= 2 && dc <= 4;
        setFunc(r, c, inOuter && (onBorder || inCore));
      }
    }
  };

  drawFinder(0, 0);
  drawFinder(0, size - 7);
  drawFinder(size - 7, 0);

  // Timing patterns
  for (let i = 8; i < size - 8; i++) {
    setFunc(6, i, i % 2 === 0);
    setFunc(i, 6, i % 2 === 0);
  }

  // Alignment patterns
  const centers = QR_ALIGN_CENTERS[chosenVersion];
  for (const cr of centers) {
    for (const cc of centers) {
      const overlapsFinder =
        (cr <= 8 && cc <= 8) ||
        (cr <= 8 && cc >= size - 9) ||
        (cr >= size - 9 && cc <= 8);
      if (overlapsFinder) continue;
      for (let dr = -2; dr <= 2; dr++) {
        for (let dc = -2; dc <= 2; dc++) {
          const dist = Math.max(Math.abs(dr), Math.abs(dc));
          setFunc(cr + dr, cc + dc, dist !== 1);
        }
      }
    }
  }

  // Reserve format info slots + dark module
  for (let i = 0; i <= 8; i++) {
    if (i !== 6) {
      isFunc[8 * size + i] = 1;
      isFunc[i * size + 8] = 1;
    }
  }
  for (let i = 0; i < 8; i++) {
    isFunc[8 * size + (size - 1 - i)] = 1;
  }
  for (let i = 0; i < 7; i++) {
    isFunc[(size - 1 - i) * size + 8] = 1;
  }
  setFunc(size - 8, 8, true);

  // Version info for v >= 7
  if (chosenVersion >= 7) {
    const vBits = computeQrVersionBits(chosenVersion);
    for (let i = 0; i < 18; i++) {
      const bit = ((vBits >>> i) & 1) === 1;
      const a = Math.floor(i / 3);
      const b = size - 11 + (i % 3);
      setFunc(a, b, bit);
      setFunc(b, a, bit);
    }
  }

  // Zigzag upward/downward module placement
  let bitIdx = 0;
  const totalBits = interleaved.length * 8;
  for (let right = size - 1; right >= 1; right -= 2) {
    if (right === 6) right = 5;
    for (let vert = 0; vert < size; vert++) {
      const upward = ((size - 1 - (right < 6 ? right + 1 : right)) & 2) === 0;
      const r = upward ? size - 1 - vert : vert;
      for (let j = 0; j < 2; j++) {
        const c = right - j;
        if (!isFunc[r * size + c]) {
          let dark = 0;
          if (bitIdx < totalBits) {
            dark = (interleaved[bitIdx >>> 3] >>> (7 - (bitIdx & 7))) & 1;
            bitIdx++;
          }
          baseModules[r * size + c] = dark;
        }
      }
    }
  }

  const writeFormatInfo = (grid: Uint8Array, mask: number) => {
    const fBits = computeQrFormatBits(ec, mask);
    const tlCoords: ReadonlyArray<[number, number]> = [
      [0, 8], [1, 8], [2, 8], [3, 8], [4, 8], [5, 8], [7, 8], [8, 8],
      [8, 7], [8, 5], [8, 4], [8, 3], [8, 2], [8, 1], [8, 0],
    ];
    for (let i = 0; i < 15; i++) {
      const bit = (fBits >>> i) & 1;
      const [r, c] = tlCoords[i];
      grid[r * size + c] = bit;
    }
    for (let i = 0; i < 8; i++) {
      grid[8 * size + (size - 1 - i)] = (fBits >>> i) & 1;
    }
    for (let i = 8; i < 15; i++) {
      grid[(size - 15 + i) * size + 8] = (fBits >>> i) & 1;
    }
    grid[(size - 8) * size + 8] = 1;
  };

  const maskTest = (mask: number, r: number, c: number): boolean => {
    switch (mask) {
      case 0: return (r + c) % 2 === 0;
      case 1: return r % 2 === 0;
      case 2: return c % 3 === 0;
      case 3: return (r + c) % 3 === 0;
      case 4: return (Math.floor(r / 2) + Math.floor(c / 3)) % 2 === 0;
      case 5: return ((r * c) % 2) + ((r * c) % 3) === 0;
      case 6: return (((r * c) % 2) + ((r * c) % 3)) % 2 === 0;
      default: return (((r + c) % 2) + ((r * c) % 3)) % 2 === 0;
    }
  };

  let bestGrid = baseModules;
  let bestPenalty = Number.POSITIVE_INFINITY;
  for (let mask = 0; mask < 8; mask++) {
    const candidate = new Uint8Array(baseModules);
    for (let r = 0; r < size; r++) {
      for (let c = 0; c < size; c++) {
        if (!isFunc[r * size + c] && maskTest(mask, r, c)) {
          candidate[r * size + c] ^= 1;
        }
      }
    }
    writeFormatInfo(candidate, mask);
    const pen = evaluateQrMaskPenalty(candidate, size);
    if (pen < bestPenalty) {
      bestPenalty = pen;
      bestGrid = candidate;
    }
  }

  return {
    size,
    version: chosenVersion,
    errorLevel: ec,
    modules: bestGrid,
  };
}

export function renderQrCodeSvg(text: string, options?: IQrCodeRenderOptions): string {
  const qr = encodeQrCodeMatrix(text, options?.errorLevel ?? 'M');
  const margin = Math.max(0, options?.margin ?? 2);
  const vb = qr.size + margin * 2;
  const color = options?.color || '#0f172a';
  const bgColor = options?.bgColor ?? '#ffffff';

  const bgRect =
    bgColor && bgColor !== 'transparent'
      ? `<rect x="0" y="0" width="${vb}" height="${vb}" fill="${escapeXmlText(bgColor)}"/>`
      : '';

  const pathParts: string[] = [];
  for (let r = 0; r < qr.size; r++) {
    for (let c = 0; c < qr.size; c++) {
      if (qr.modules[r * qr.size + c] === 1) {
        pathParts.push(`M${c + margin},${r + margin}h1v1h-1z`);
      }
    }
  }
  const sizeAttrs = options?.size ? ` width="${options.size}" height="${options.size}"` : '';
  return `<svg xmlns="http://www.w3.org/2000/svg" data-barcode-format="QRCODE" data-qr-ec="${qr.errorLevel}" viewBox="0 0 ${vb} ${vb}"${sizeAttrs} shape-rendering="crispEdges">${bgRect}<path d="${pathParts.join('')}" fill="${escapeXmlText(color)}"/></svg>`;
}

export function renderQrCodeDataUri(text: string, options?: IQrCodeRenderOptions): string {
  const svg = renderQrCodeSvg(text, options);
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

// ============================================================================
// 9. Pure-TS Uncompressed PNG Rasterizer & Image Resolver (`ISheetImageResolver`)
// ============================================================================

const PNG_CRC_TABLE = (() => {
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

function pngCrc32(bytes: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    c = PNG_CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function adler32(bytes: Uint8Array): number {
  let a = 1;
  let b = 0;
  for (let i = 0; i < bytes.length; i++) {
    a = (a + bytes[i]) % 65521;
    b = (b + a) % 65521;
  }
  return ((b << 16) | a) >>> 0;
}

function parseHexRgb(hex: string | undefined, fallback: [number, number, number]): [number, number, number] {
  if (!hex || hex === 'transparent') return fallback;
  const clean = hex.trim().replace(/^#/, '');
  if (clean.length === 3) {
    return [
      parseInt(clean[0] + clean[0], 16) || 0,
      parseInt(clean[1] + clean[1], 16) || 0,
      parseInt(clean[2] + clean[2], 16) || 0,
    ];
  }
  if (clean.length >= 6) {
    const start = clean.length === 8 ? 2 : 0;
    return [
      parseInt(clean.slice(start, start + 2), 16) || 0,
      parseInt(clean.slice(start + 2, start + 4), 16) || 0,
      parseInt(clean.slice(start + 4, start + 6), 16) || 0,
    ];
  }
  return fallback;
}

function makePngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length, false);
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i);
  out.set(data, 8);
  const crc = pngCrc32(out.subarray(4, 8 + data.length));
  view.setUint32(8 + data.length, crc, false);
  return out;
}

export function encodeRgbPixelsToPngBytes(
  width: number,
  height: number,
  rgbPixels: Uint8Array
): Uint8Array {
  const rowStride = 1 + width * 3;
  const rawScanlines = new Uint8Array(height * rowStride);
  for (let y = 0; y < height; y++) {
    const dstRow = y * rowStride;
    rawScanlines[dstRow] = 0; // Filter type 0 (None)
    const srcRow = y * width * 3;
    rawScanlines.set(rgbPixels.subarray(srcRow, srcRow + width * 3), dstRow + 1);
  }

  // Zlib stream with stored (BTYPE=00) deflate blocks (65535 max per block)
  const blockMax = 65535;
  const numBlocks = Math.max(1, Math.ceil(rawScanlines.length / blockMax));
  const zlib = new Uint8Array(2 + numBlocks * 5 + rawScanlines.length + 4);
  zlib[0] = 0x78;
  zlib[1] = 0x01;
  let pos = 2;
  for (let b = 0; b < numBlocks; b++) {
    const start = b * blockMax;
    const end = Math.min(rawScanlines.length, start + blockMax);
    const len = end - start;
    const isFinal = b === numBlocks - 1 ? 1 : 0;
    zlib[pos++] = isFinal;
    zlib[pos++] = len & 0xff;
    zlib[pos++] = (len >>> 8) & 0xff;
    const nlen = (~len) & 0xffff;
    zlib[pos++] = nlen & 0xff;
    zlib[pos++] = (nlen >>> 8) & 0xff;
    zlib.set(rawScanlines.subarray(start, end), pos);
    pos += len;
  }
  const adler = adler32(rawScanlines);
  new DataView(zlib.buffer).setUint32(pos, adler, false);

  const ihdr = new Uint8Array(13);
  const ihdrView = new DataView(ihdr.buffer);
  ihdrView.setUint32(0, width, false);
  ihdrView.setUint32(4, height, false);
  ihdr[8] = 8; // 8-bit depth
  ihdr[9] = 2; // RGB truecolor
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const sig = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);
  const cIhdr = makePngChunk('IHDR', ihdr);
  const cIdat = makePngChunk('IDAT', zlib);
  const cIend = makePngChunk('IEND', new Uint8Array(0));

  const total = sig.length + cIhdr.length + cIdat.length + cIend.length;
  const png = new Uint8Array(total);
  let off = 0;
  for (const part of [sig, cIhdr, cIdat, cIend]) {
    png.set(part, off);
    off += part.length;
  }
  return png;
}

/**
 * Pure-TS rasterizer turning any QR Code or 9-symbology industrial barcode into valid `image/png` bytes
 * for embedding into `.xlsx` (`xl/media/imageN.png`), `.docx` (`word/media/imageN.png`), or `.pdf`.
 */
export function renderBarcodeOrQrToPngBytes(params: {
  text: string;
  renderType: 'qrcode' | 'barcode';
  barcodeFormat?: SheetBarcodeFormat;
  qrErrorLevel?: 'L' | 'M' | 'Q' | 'H';
  color?: string;
  bgColor?: string;
}): { bytes: Uint8Array; width: number; height: number } {
  const fg = parseHexRgb(params.color, [15, 23, 42]);
  const bg = parseHexRgb(params.bgColor, [255, 255, 255]);

  if (params.renderType === 'qrcode') {
    const qr = encodeQrCodeMatrix(params.text, params.qrErrorLevel ?? 'M');
    const quiet = 2;
    const scale = 4;
    const grid = qr.size + quiet * 2;
    const w = grid * scale;
    const h = grid * scale;
    const rgb = new Uint8Array(w * h * 3);
    for (let i = 0; i < w * h; i++) {
      rgb[i * 3] = bg[0];
      rgb[i * 3 + 1] = bg[1];
      rgb[i * 3 + 2] = bg[2];
    }
    for (let r = 0; r < qr.size; r++) {
      for (let c = 0; c < qr.size; c++) {
        if (qr.modules[r * qr.size + c] === 1) {
          for (let dy = 0; dy < scale; dy++) {
            for (let dx = 0; dx < scale; dx++) {
              const py = (r + quiet) * scale + dy;
              const px = (c + quiet) * scale + dx;
              const idx = (py * w + px) * 3;
              rgb[idx] = fg[0];
              rgb[idx + 1] = fg[1];
              rgb[idx + 2] = fg[2];
            }
          }
        }
      }
    }
    return { bytes: encodeRgbPixelsToPngBytes(w, h, rgb), width: w, height: h };
  }

  const geom = encodeIndustrialBarcodeGeometry(params.text, params.barcodeFormat ?? 'CODE128');
  if (geom.kind === '2d') {
    const quiet = 2;
    const scaleX = geom.format === 'PDF417' ? 2 : 4;
    const scaleY = geom.format === 'PDF417' ? 4 : 4;
    const w = (geom.cols + quiet * 2) * scaleX;
    const h = (geom.rows + quiet * 2) * scaleY;
    const rgb = new Uint8Array(w * h * 3);
    for (let i = 0; i < w * h; i++) {
      rgb[i * 3] = bg[0];
      rgb[i * 3 + 1] = bg[1];
      rgb[i * 3 + 2] = bg[2];
    }
    for (let r = 0; r < geom.rows; r++) {
      for (let c = 0; c < geom.cols; c++) {
        if (geom.matrix[r * geom.cols + c] === 1) {
          for (let dy = 0; dy < scaleY; dy++) {
            for (let dx = 0; dx < scaleX; dx++) {
              const py = (r + quiet) * scaleY + dy;
              const px = (c + quiet) * scaleX + dx;
              const idx = (py * w + px) * 3;
              rgb[idx] = fg[0];
              rgb[idx + 1] = fg[1];
              rgb[idx + 2] = fg[2];
            }
          }
        }
      }
    }
    return { bytes: encodeRgbPixelsToPngBytes(w, h, rgb), width: w, height: h };
  }

  const scaleX = 2;
  const w = Math.max(32, geom.totalModules * scaleX);
  const h = 48;
  const rgb = new Uint8Array(w * h * 3);
  for (let i = 0; i < w * h; i++) {
    rgb[i * 3] = bg[0];
    rgb[i * 3 + 1] = bg[1];
    rgb[i * 3 + 2] = bg[2];
  }
  for (const bar of geom.bars) {
    const x0 = Math.max(0, bar.x * scaleX);
    const x1 = Math.min(w, (bar.x + bar.w) * scaleX);
    for (let py = 4; py < h - 4; py++) {
      for (let px = x0; px < x1; px++) {
        const idx = (py * w + px) * 3;
        rgb[idx] = fg[0];
        rgb[idx + 1] = fg[1];
        rgb[idx + 2] = fg[2];
      }
    }
  }
  return { bytes: encodeRgbPixelsToPngBytes(w, h, rgb), width: w, height: h };
}

export function detectImageMimeAndDimensions(
  bytes: Uint8Array,
  hintMime?: string
): { mimeType: string; width?: number; height?: number } {
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return {
      mimeType: 'image/png',
      width: view.getUint32(16, false),
      height: view.getUint32(20, false),
    };
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let pos = 2;
    while (pos + 9 < bytes.length) {
      if (bytes[pos] !== 0xff) {
        pos++;
        continue;
      }
      const marker = bytes[pos + 1];
      if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
        const height = (bytes[pos + 5] << 8) | bytes[pos + 6];
        const width = (bytes[pos + 7] << 8) | bytes[pos + 8];
        return { mimeType: 'image/jpeg', width, height };
      }
      if (marker === 0xd8 || marker === 0xd9 || (marker >= 0xd0 && marker <= 0xd7)) {
        pos += 2;
        continue;
      }
      const segLen = (bytes[pos + 2] << 8) | bytes[pos + 3];
      if (segLen < 2) break;
      pos += 2 + segLen;
    }
    return { mimeType: 'image/jpeg' };
  }
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    const width = bytes[6] | (bytes[7] << 8);
    const height = bytes[8] | (bytes[9] << 8);
    return { mimeType: 'image/gif', width, height };
  }
  return { mimeType: hintMime || 'image/png' };
}

function decodeBase64ToBytes(b64: string): Uint8Array {
  const clean = b64.replace(/\s+/g, '');
  if (typeof Buffer !== 'undefined') {
    return new Uint8Array(Buffer.from(clean, 'base64'));
  }
  const bin = atob(clean);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function encodeBytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return btoa(bin);
}

export function decodeDataUriImageSync(src: string): ISheetImageResolvedPayload | null {
  if (!src || !src.startsWith('data:image/')) return null;
  const commaIdx = src.indexOf(',');
  if (commaIdx < 0) return null;
  const meta = src.slice(5, commaIdx);
  const body = src.slice(commaIdx + 1);
  const mimeType = meta.split(';')[0] || 'image/png';
  const isBase64 = /;base64/i.test(meta);

  const bytes = isBase64
    ? decodeBase64ToBytes(body)
    : new TextEncoder().encode(decodeURIComponent(body));
  const detected = detectImageMimeAndDimensions(bytes, mimeType);
  return {
    bytes,
    mimeType: detected.mimeType,
    width: detected.width,
    height: detected.height,
    dataUri: src,
  };
}

/**
 * Resolves `data:image/*`, custom `ioAdapter.resolveImage(src)`, or safe `http(s)://` image URLs
 * into normalized binary bytes + dimensions for `.pdf`, `.xlsx`, `.docx`, and `.html` exporters.
 */
export async function resolveSheetImageBytes(
  src: string,
  resolver?: ISheetImageResolver | SheetImageResolverFn | null
): Promise<ISheetImageResolvedPayload | null> {
  const trimmed = String(src ?? '').trim();
  if (!trimmed) return null;

  if (trimmed.startsWith('data:image/')) {
    return decodeDataUriImageSync(trimmed);
  }

  const resolveFn: SheetImageResolverFn | undefined =
    typeof resolver === 'function' ? resolver : resolver?.resolveImage;

  if (resolveFn) {
    const custom = await resolveFn(trimmed);
    if (custom) {
      if (typeof custom === 'string') {
        if (custom.startsWith('data:image/')) {
          return decodeDataUriImageSync(custom);
        }
      } else if (custom instanceof Uint8Array || custom instanceof ArrayBuffer) {
        const bytes = custom instanceof Uint8Array ? custom : new Uint8Array(custom);
        const det = detectImageMimeAndDimensions(bytes);
        return {
          bytes,
          mimeType: det.mimeType,
          width: det.width,
          height: det.height,
          dataUri: `data:${det.mimeType};base64,${encodeBytesToBase64(bytes)}`,
        };
      } else if (typeof custom === 'object' && custom.bytes) {
        const det = detectImageMimeAndDimensions(custom.bytes, custom.mimeType);
        return {
          bytes: custom.bytes,
          mimeType: custom.mimeType || det.mimeType,
          width: custom.width ?? det.width,
          height: custom.height ?? det.height,
          dataUri:
            custom.dataUri ||
            `data:${custom.mimeType || det.mimeType};base64,${encodeBytesToBase64(custom.bytes)}`,
        };
      }
    }
  }

  if (/^https?:\/\//i.test(trimmed) && typeof fetch === 'function') {
    try {
      const controller = typeof AbortController !== 'undefined' ? new AbortController() : undefined;
      const timer = controller ? setTimeout(() => controller.abort(), 8000) : undefined;
      try {
        const resp = await fetch(trimmed, { signal: controller?.signal });
        if (!resp.ok) return null;
        const contentType = resp.headers.get('content-type')?.split(';')[0]?.trim();
        const bytes = new Uint8Array(await resp.arrayBuffer());
        const det = detectImageMimeAndDimensions(bytes, contentType || 'image/png');
        return {
          bytes,
          mimeType: det.mimeType,
          width: det.width,
          height: det.height,
          dataUri: `data:${det.mimeType};base64,${encodeBytesToBase64(bytes)}`,
        };
      } finally {
        if (timer) clearTimeout(timer);
      }
    } catch {
      return null;
    }
  }

  return null;
}
