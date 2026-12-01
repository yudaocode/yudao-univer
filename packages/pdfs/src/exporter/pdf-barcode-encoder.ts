import QRCode from 'qrcode';
import {
  encodeDataMatrix,
  encodeGs1DataMatrix,
  encodeGs1128,
  encodePdf417,
  type IBarcodeBarRun,
  type IDataMatrixEncodedResult,
  type IGs1DataMatrixEncodedResult,
  type IPdf417EncodedResult,
  svgToDataUri,
} from './pdf-2d-barcodes';

/**
 * Canonical 12 barcode symbologies supported across schema templates and PDF export.
 */
export const BARCODE_TYPES = [
  'qrcode',
  'japanpost',
  'ean13',
  'ean8',
  'code39',
  'code128',
  'nw7',
  'itf14',
  'upca',
  'upce',
  'gs1datamatrix',
  'pdf417',
] as const;

export type PdfCanonicalBarcodeType = (typeof BARCODE_TYPES)[number] | 'datamatrix' | 'gs1-128';

/**
 * Matrix and stacked 2D barcode types whose module aspect ratio must remain locked
 * (centered and letterboxed inside the element bounding box rather than stretched).
 */
export const ASPECT_RATIO_LOCKED_BARCODE_TYPES = [
  'qrcode',
  'datamatrix',
  'gs1datamatrix',
  'pdf417',
] as const;

export type AspectRatioLockedBarcodeType = (typeof ASPECT_RATIO_LOCKED_BARCODE_TYPES)[number];

export interface IBarcodeLayoutBox {
  x: number;
  y: number;
  width: number;
  height: number;
  letterboxed: boolean;
  scaleX: number;
  scaleY: number;
}

export interface INw7EncodedResult {
  raw: string;
  framedPayload: string;
  humanReadable: string;
  /** 7-element (4 bars, 3 spaces) module widths per character in `framedPayload` */
  elementWidthsPerChar: number[][];
  modules: boolean[];
  runs: IBarcodeBarRun[];
  widthModules: number;
}

export type JapanPostBarState = 'long' | 'ascender' | 'descender' | 'tracker';

export interface IJapanPostBar {
  index: number;
  xModule: number;
  widthModules: number;
  state: JapanPostBarState;
  /** Normalized vertical offset from top of bar track (`0` for long/ascender, `1/3` for descender/tracker) */
  topRatio: number;
  /** Normalized bar height fraction relative to full bar height (`1`, `2/3`, `2/3`, `1/3`) */
  heightRatio: number;
}

export interface IJapanPostEncodedResult {
  raw: string;
  normalizedInput: string;
  dataSymbols: string[];
  /** Modulo-19 check value (`0..18`) such that `(sum + checkValue) % 19 === 0` */
  checkValue: number;
  /** Japan Post table symbol at `checkValue` (`'0'..'9' | '-' | 'CC1'..'CC8'`) */
  checkSymbol: string;
  /** 1-based check code index label (`'CC1'..'CC19'`) */
  checkCode: string;
  bars: IJapanPostBar[];
  widthModules: number;
}

export interface ILinear1dEncodedResult {
  format: PdfCanonicalBarcodeType;
  raw: string;
  humanReadable: string;
  modules: boolean[];
  runs: IBarcodeBarRun[];
  widthModules: number;
}

export type IUnifiedBarcodeEncoded =
  | {
      kind: 'matrix';
      format: 'qrcode' | 'datamatrix' | 'gs1datamatrix';
      rows: number;
      cols: number;
      matrix: boolean[][];
      quietZone: number;
      intrinsicWidth: number;
      intrinsicHeight: number;
      humanReadable?: string;
      dataCodewords?: number[];
    }
  | {
      kind: 'stacked2d';
      format: 'pdf417';
      encoded: IPdf417EncodedResult;
      rowModuleHeight: number;
      intrinsicWidth: number;
      intrinsicHeight: number;
    }
  | {
      kind: '4state';
      format: 'japanpost';
      encoded: IJapanPostEncodedResult;
      intrinsicWidth: number;
      intrinsicHeight: number;
    }
  | {
      kind: '1d';
      format: Exclude<
        PdfCanonicalBarcodeType,
        'qrcode' | 'datamatrix' | 'gs1datamatrix' | 'pdf417' | 'japanpost'
      >;
      humanReadable: string;
      modules: boolean[];
      runs: IBarcodeBarRun[];
      widthModules: number;
      intrinsicWidth: number;
      intrinsicHeight: number;
    };

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function collapseModulesToRuns(modules: boolean[]): IBarcodeBarRun[] {
  const runs: IBarcodeBarRun[] = [];
  let i = 0;
  while (i < modules.length) {
    if (!modules[i]) {
      i++;
      continue;
    }
    const start = i;
    while (i < modules.length && modules[i]) {
      i++;
    }
    runs.push({ x: start, w: i - start });
  }
  return runs;
}

/**
 * Normalizes case and separator variations (including `'codabar'` -> `'nw7'`,
 * `'gs1_datamatrix'` -> `'gs1datamatrix'`, `'upc'` -> `'upca'`) into a canonical barcode type.
 */
export function normalizeBarcodeFormatType(format?: string): PdfCanonicalBarcodeType {
  const key = (format || 'code128').trim().toLowerCase().replace(/[\s_-]+/g, '');
  switch (key) {
    case 'nw7':
    case 'codabar':
      return 'nw7';
    case 'japanpost':
    case 'jpnpost':
    case 'customercode':
      return 'japanpost';
    case 'gs1datamatrix':
      return 'gs1datamatrix';
    case 'datamatrix':
      return 'datamatrix';
    case 'gs1128':
    case 'gs1code128':
      return 'gs1-128';
    case 'pdf417':
      return 'pdf417';
    case 'qrcode':
    case 'qr':
      return 'qrcode';
    case 'ean13':
      return 'ean13';
    case 'ean8':
      return 'ean8';
    case 'upca':
    case 'upc':
      return 'upca';
    case 'upce':
      return 'upce';
    case 'code39':
      return 'code39';
    case 'itf14':
    case 'itf':
      return 'itf14';
    case 'code128':
    default:
      return 'code128';
  }
}

export function isAspectRatioLockedBarcodeType(format?: string): boolean {
  const canonical = normalizeBarcodeFormatType(format);
  return (ASPECT_RATIO_LOCKED_BARCODE_TYPES as readonly string[]).includes(canonical);
}

/**
 * Computes the rendered target box for a barcode:
 * - For `ASPECT_RATIO_LOCKED_BARCODE_TYPES` (`qrcode`, `datamatrix`, `gs1datamatrix`, `pdf417`):
 *   centers and letterboxes at intrinsic aspect ratio so 2D modules are never distorted.
 * - For 1D & postal symbologies: stretches horizontally across the element bounding box.
 */
export function computeBarcodeLayoutBox(
  container: { x: number; y: number; width: number; height: number },
  format: string | undefined,
  intrinsic: { width: number; height: number }
): IBarcodeLayoutBox {
  const safeIntrinsicW = Math.max(1e-6, intrinsic.width);
  const safeIntrinsicH = Math.max(1e-6, intrinsic.height);

  if (isAspectRatioLockedBarcodeType(format)) {
    const scale = Math.min(container.width / safeIntrinsicW, container.height / safeIntrinsicH);
    const width = Math.round(safeIntrinsicW * scale * 10000) / 10000;
    const height = Math.round(safeIntrinsicH * scale * 10000) / 10000;
    const x = Math.round((container.x + (container.width - width) / 2) * 10000) / 10000;
    const y = Math.round((container.y + (container.height - height) / 2) * 10000) / 10000;
    return {
      x,
      y,
      width,
      height,
      letterboxed: true,
      scaleX: scale,
      scaleY: scale,
    };
  }

  return {
    x: container.x,
    y: container.y,
    width: container.width,
    height: container.height,
    letterboxed: false,
    scaleX: container.width / safeIntrinsicW,
    scaleY: container.height / safeIntrinsicH,
  };
}

// ============================================================================
// 1. NW-7 / Codabar (ANSI/AIM BC3-1995 & JIS X 0506 7-Element 4-Bar 3-Space)
// ============================================================================

/**
 * 7-element narrow(`0`)/wide(`1`) patterns `[b1, s1, b2, s2, b3, s3, b4]`:
 * - Digits & `-`, `$`: 1 wide bar + 1 wide space
 * - Extended `:`, `/`, `.`, `+`: 3 wide bars + 0 wide spaces
 * - Start/Stop `A`, `B`, `C`, `D`: 1 wide bar + 2 wide spaces
 */
const NW7_CHAR_PATTERNS: Readonly<Record<string, string>> = {
  '0': '0000011',
  '1': '0000110',
  '2': '0001001',
  '3': '1100000',
  '4': '0010010',
  '5': '1000010',
  '6': '0100001',
  '7': '0100100',
  '8': '0110000',
  '9': '1001000',
  '-': '0001100',
  '$': '0011000',
  ':': '1000101',
  '/': '1010001',
  '.': '1010100',
  '+': '0010101',
  A: '0011010',
  B: '0101001',
  C: '0001011',
  D: '0001110',
};

const NW7_START_STOP_ALIASES: Readonly<Record<string, string>> = {
  A: 'A',
  B: 'B',
  C: 'C',
  D: 'D',
  T: 'A',
  N: 'B',
  '*': 'C',
  E: 'D',
};

const NW7_DATA_CHARS = new Set(['0', '1', '2', '3', '4', '5', '6', '7', '8', '9', '-', '$', ':', '/', '.', '+']);

/**
 * Encodes a string in NW-7 (Codabar) 7-element symbology (`4 bars, 3 spaces`),
 * automatically framing with `'A'` start and `'A'` stop characters when omitted.
 */
export function encodeNw7(raw: string): INw7EncodedResult {
  const trimmed = (raw ?? '').trim().toUpperCase();
  if (!trimmed) {
    return encodeNw7('A12345678A');
  }

  const firstAlias = NW7_START_STOP_ALIASES[trimmed[0]];
  const lastAlias = trimmed.length >= 2 ? NW7_START_STOP_ALIASES[trimmed[trimmed.length - 1]] : undefined;

  const startChar = firstAlias ?? 'A';
  const stopChar = lastAlias ?? 'A';
  const innerStart = firstAlias ? 1 : 0;
  const innerEnd = lastAlias ? trimmed.length - 1 : trimmed.length;
  const rawBody = trimmed.slice(innerStart, innerEnd);

  let cleanBody = '';
  for (let i = 0; i < rawBody.length; i++) {
    const ch = rawBody[i];
    if (NW7_DATA_CHARS.has(ch)) {
      cleanBody += ch;
    }
  }
  if (!cleanBody && !firstAlias && !lastAlias) {
    cleanBody = '0';
  }

  const framedPayload = `${startChar}${cleanBody}${stopChar}`;
  const elementWidthsPerChar: number[][] = [];
  const quietZone = 8;
  const modules: boolean[] = new Array(quietZone).fill(false);

  for (let cIdx = 0; cIdx < framedPayload.length; cIdx++) {
    if (cIdx > 0) {
      // 1-module narrow inter-character space
      modules.push(false);
    }
    const ch = framedPayload[cIdx];
    const pattern = NW7_CHAR_PATTERNS[ch] ?? NW7_CHAR_PATTERNS['0'];
    const widths: number[] = [];
    for (let eIdx = 0; eIdx < 7; eIdx++) {
      const isBar = eIdx % 2 === 0;
      const moduleCount = pattern[eIdx] === '1' ? 3 : 1;
      widths.push(moduleCount);
      for (let m = 0; m < moduleCount; m++) {
        modules.push(isBar);
      }
    }
    elementWidthsPerChar.push(widths);
  }

  for (let q = 0; q < quietZone; q++) {
    modules.push(false);
  }

  return {
    raw,
    framedPayload,
    humanReadable: cleanBody || framedPayload,
    elementWidthsPerChar,
    modules,
    runs: collapseModulesToRuns(modules),
    widthModules: modules.length,
  };
}

export const encodeCodabar = encodeNw7;

// ============================================================================
// 2. Japan Post 4-State Customer Barcode (67 Bars + Modulo-19 Check Character)
// ============================================================================

const JAPAN_POST_STATE_GEOMETRY: Readonly<
  Record<JapanPostBarState, { topRatio: number; heightRatio: number }>
> = {
  long: { topRatio: 0, heightRatio: 1 },
  ascender: { topRatio: 0, heightRatio: 2 / 3 },
  descender: { topRatio: 1 / 3, heightRatio: 2 / 3 },
  tracker: { topRatio: 1 / 3, heightRatio: 1 / 3 },
};

interface IJapanPostSymbolDef {
  symbol: string;
  checkValue: number;
  bars: readonly [JapanPostBarState, JapanPostBarState, JapanPostBarState];
}

const JAPAN_POST_TABLE: readonly IJapanPostSymbolDef[] = [
  { symbol: '0', checkValue: 0, bars: ['long', 'tracker', 'tracker'] },
  { symbol: '1', checkValue: 1, bars: ['long', 'long', 'tracker'] },
  { symbol: '2', checkValue: 2, bars: ['long', 'descender', 'ascender'] },
  { symbol: '3', checkValue: 3, bars: ['descender', 'long', 'ascender'] },
  { symbol: '4', checkValue: 4, bars: ['long', 'ascender', 'descender'] },
  { symbol: '5', checkValue: 5, bars: ['long', 'tracker', 'long'] },
  { symbol: '6', checkValue: 6, bars: ['descender', 'ascender', 'long'] },
  { symbol: '7', checkValue: 7, bars: ['ascender', 'long', 'descender'] },
  { symbol: '8', checkValue: 8, bars: ['ascender', 'descender', 'long'] },
  { symbol: '9', checkValue: 9, bars: ['tracker', 'long', 'long'] },
  { symbol: '-', checkValue: 10, bars: ['tracker', 'long', 'tracker'] },
  { symbol: 'CC1', checkValue: 11, bars: ['descender', 'ascender', 'tracker'] },
  { symbol: 'CC2', checkValue: 12, bars: ['descender', 'tracker', 'ascender'] },
  { symbol: 'CC3', checkValue: 13, bars: ['ascender', 'descender', 'tracker'] },
  { symbol: 'CC4', checkValue: 14, bars: ['tracker', 'descender', 'ascender'] },
  { symbol: 'CC5', checkValue: 15, bars: ['ascender', 'tracker', 'descender'] },
  { symbol: 'CC6', checkValue: 16, bars: ['tracker', 'ascender', 'descender'] },
  { symbol: 'CC7', checkValue: 17, bars: ['tracker', 'tracker', 'long'] },
  { symbol: 'CC8', checkValue: 18, bars: ['long', 'long', 'long'] },
];

const JAPAN_POST_BY_SYMBOL: Readonly<Record<string, IJapanPostSymbolDef>> = Object.fromEntries(
  JAPAN_POST_TABLE.map((entry) => [entry.symbol, entry])
);

/**
 * Encodes a Japanese postal + block/building address string into a genuine 67-bar
 * Japan Post 4-state Customer Barcode with automatic modulo-19 check character.
 */
export function encodeJapanPost(raw: string): IJapanPostEncodedResult {
  const cleaned = (raw || '1000001-1-2-3')
    .toUpperCase()
    .replace(/〒/g, '')
    .replace(/[^0-9A-Z-]/g, '')
    .replace(/^-+|-+$/g, '')
    .replace(/-{2,}/g, '-');

  const normalizedInput = cleaned || '1000001';
  const expandedSymbols: string[] = [];

  for (let i = 0; i < normalizedInput.length && expandedSymbols.length < 20; i++) {
    const ch = normalizedInput[i];
    if ((ch >= '0' && ch <= '9') || ch === '-') {
      expandedSymbols.push(ch);
    } else if (ch >= 'A' && ch <= 'J') {
      expandedSymbols.push('CC1');
      if (expandedSymbols.length < 20) {
        expandedSymbols.push(String(ch.charCodeAt(0) - 65));
      }
    } else if (ch >= 'K' && ch <= 'T') {
      expandedSymbols.push('CC2');
      if (expandedSymbols.length < 20) {
        expandedSymbols.push(String(ch.charCodeAt(0) - 75));
      }
    } else if (ch >= 'U' && ch <= 'Z') {
      expandedSymbols.push('CC3');
      if (expandedSymbols.length < 20) {
        expandedSymbols.push(String(ch.charCodeAt(0) - 85));
      }
    }
  }

  while (expandedSymbols.length < 20) {
    expandedSymbols.push('CC4');
  }
  const dataSymbols = expandedSymbols.slice(0, 20);

  let sum = 0;
  for (const sym of dataSymbols) {
    sum += JAPAN_POST_BY_SYMBOL[sym]?.checkValue ?? 14;
  }
  const checkValue = (19 - (sum % 19)) % 19;
  const checkEntry = JAPAN_POST_TABLE[checkValue] ?? JAPAN_POST_TABLE[0];

  const stateList: JapanPostBarState[] = ['long', 'descender']; // 2-bar Start
  for (const sym of dataSymbols) {
    const def = JAPAN_POST_BY_SYMBOL[sym] ?? JAPAN_POST_BY_SYMBOL.CC4;
    stateList.push(def.bars[0], def.bars[1], def.bars[2]);
  }
  stateList.push(checkEntry.bars[0], checkEntry.bars[1], checkEntry.bars[2]); // 3-bar Check
  stateList.push('descender', 'long'); // 2-bar Stop (total 67 bars)

  const quietZone = 2;
  const bars: IJapanPostBar[] = stateList.map((state, index) => {
    const geom = JAPAN_POST_STATE_GEOMETRY[state];
    return {
      index,
      xModule: quietZone + index * 2,
      widthModules: 1,
      state,
      topRatio: geom.topRatio,
      heightRatio: geom.heightRatio,
    };
  });

  const widthModules = quietZone * 2 + stateList.length * 2 - 1;

  return {
    raw,
    normalizedInput,
    dataSymbols,
    checkValue,
    checkSymbol: checkEntry.symbol,
    checkCode: `CC${checkValue + 1}`,
    bars,
    widthModules,
  };
}

// ============================================================================
// 3. Pure-TS Standard 1D & QR Encoders (Headless Node + Browser Parity)
// ============================================================================

const CODE128_PATTERNS: readonly string[] = [
  '212222', '222122', '222221', '121223', '121322', '131222', '122213', '122312', '132212', '221213',
  '221312', '231212', '112232', '122132', '122231', '113222', '123122', '123221', '223211', '221132',
  '221231', '213212', '223112', '312131', '311222', '321122', '321221', '312212', '322112', '322211',
  '212123', '212321', '232121', '111323', '131123', '131321', '112313', '132113', '132311', '211313',
  '231113', '231311', '112133', '112331', '132131', '113123', '113321', '133121', '313121', '211331',
  '231131', '213113', '213311', '213131', '311123', '311321', '331121', '312113', '312311', '332111',
  '314111', '221411', '431111', '111224', '111422', '121124', '121421', '141122', '141221', '112214',
  '112412', '122114', '122411', '142112', '142211', '241211', '221114', '413111', '241112', '134111',
  '111242', '121142', '121241', '114212', '124112', '124211', '411212', '421112', '421211', '212141',
  '214121', '412121', '111143', '111341', '131141', '114113', '114311', '411113', '411311', '113141',
  '114131', '311141', '411131', '211412', '211214', '211232', '2331112',
];

function countDigitsAt(str: string, start: number): number {
  let count = 0;
  while (start + count < str.length) {
    const c = str.charCodeAt(start + count);
    if (c >= 48 && c <= 57) count++;
    else break;
  }
  return count;
}

export function encodeCode128(raw: string): ILinear1dEncodedResult {
  const payload = (raw || '12345678').replace(/[^\x20-\x7E]/g, '') || '12345678';
  const initDigits = countDigitsAt(payload, 0);
  let mode: 'B' | 'C' = initDigits >= 4 || (initDigits === payload.length && initDigits >= 2 && initDigits % 2 === 0) ? 'C' : 'B';
  const codewords: number[] = [mode === 'C' ? 105 : 104];

  let pos = 0;
  while (pos < payload.length) {
    const dRun = countDigitsAt(payload, pos);
    if (mode === 'C') {
      if (dRun >= 2) {
        codewords.push(parseInt(payload.slice(pos, pos + 2), 10));
        pos += 2;
        continue;
      }
      codewords.push(100);
      mode = 'B';
    } else if (dRun >= 4) {
      if (dRun % 2 === 1) {
        codewords.push(Math.max(0, Math.min(94, payload.charCodeAt(pos) - 32)));
        pos++;
      }
      codewords.push(99);
      mode = 'C';
      continue;
    }
    codewords.push(Math.max(0, Math.min(94, payload.charCodeAt(pos) - 32)));
    pos++;
  }

  let checksum = codewords[0];
  for (let i = 1; i < codewords.length; i++) {
    checksum = (checksum + i * codewords[i]) % 103;
  }
  codewords.push(checksum, 106);

  const modules: boolean[] = new Array(10).fill(false);
  for (const cw of codewords) {
    const pat = CODE128_PATTERNS[cw] ?? CODE128_PATTERNS[0];
    for (let p = 0; p < pat.length; p++) {
      const w = pat.charCodeAt(p) - 48;
      const isBar = p % 2 === 0;
      for (let m = 0; m < w; m++) modules.push(isBar);
    }
  }
  for (let q = 0; q < 10; q++) modules.push(false);

  return {
    format: 'code128',
    raw,
    humanReadable: payload,
    modules,
    runs: collapseModulesToRuns(modules),
    widthModules: modules.length,
  };
}

const CODE39_PATTERNS: Readonly<Record<string, string>> = {
  '0': '000110100', '1': '100100001', '2': '001100001', '3': '101100000',
  '4': '000110001', '5': '100110000', '6': '001110000', '7': '000100101',
  '8': '100100100', '9': '001100100', A: '100001001', B: '001001001',
  C: '101001000', D: '000011001', E: '100011000', F: '001011000',
  G: '000001101', H: '100001100', I: '001001100', J: '000011100',
  K: '100000011', L: '001000011', M: '101000010', N: '000010011',
  O: '100010010', P: '001010010', Q: '000000111', R: '100000110',
  S: '001000110', T: '000010110', U: '110000001', V: '011000001',
  W: '111000000', X: '010010001', Y: '110010000', Z: '011010000',
  '-': '010000101', '.': '110000100', ' ': '011000100', $: '010101000',
  '/': '010100010', '+': '010001010', '%': '000101010', '*': '010010100',
};

export function encodeCode39(raw: string): ILinear1dEncodedResult {
  const cleaned = (raw || 'CODE39')
    .toUpperCase()
    .replace(/^\*+|\*+$/g, '')
    .replace(/[^0-9A-Z\-. $/+%]/g, '') || 'CODE39';
  const framed = `*${cleaned}*`;
  const modules: boolean[] = new Array(10).fill(false);

  for (let i = 0; i < framed.length; i++) {
    if (i > 0) modules.push(false);
    const pat = CODE39_PATTERNS[framed[i]] ?? CODE39_PATTERNS['0'];
    for (let e = 0; e < 9; e++) {
      const isBar = e % 2 === 0;
      const w = pat[e] === '1' ? 3 : 1;
      for (let m = 0; m < w; m++) modules.push(isBar);
    }
  }
  for (let q = 0; q < 10; q++) modules.push(false);

  return {
    format: 'code39',
    raw,
    humanReadable: cleaned,
    modules,
    runs: collapseModulesToRuns(modules),
    widthModules: modules.length,
  };
}

const EAN_L_CODES = ['0001101', '0011001', '0010011', '0111101', '0100011', '0110001', '0101111', '0111011', '0110111', '0001011'];
const EAN_G_CODES = ['0100111', '0110011', '0011011', '0100001', '0011101', '0111001', '0000101', '0010001', '0001001', '0010111'];
const EAN_R_CODES = ['1110010', '1100110', '1101100', '1000010', '1011100', '1001110', '1010000', '1000100', '1001000', '1110100'];
const EAN13_PARITY = ['LLLLLL', 'LLGLGG', 'LLGGLG', 'LLGGGL', 'LGLLGG', 'LGGLLG', 'LGGGLL', 'LGLGLG', 'LGLGGL', 'LGGLGL'];
const UPCE_PARITY_NS0 = ['EEEOOO', 'EEOEOO', 'EEOOEO', 'EEOOOE', 'EOEEOO', 'EOOEEO', 'EOOOEE', 'EOEOEO', 'EOEOOE', 'EOOEOE'];

function computeGs1Mod10CheckDigit(digits: string): number {
  let sum = 0;
  for (let i = 0; i < digits.length; i++) {
    const d = digits.charCodeAt(digits.length - 1 - i) - 48;
    sum += d * (i % 2 === 0 ? 3 : 1);
  }
  return (10 - (sum % 10)) % 10;
}

function appendBitString(target: boolean[], bits: string): void {
  for (let i = 0; i < bits.length; i++) {
    target.push(bits[i] === '1');
  }
}

export function encodeEan13(raw: string): ILinear1dEncodedResult {
  const digits = (raw || '').replace(/\D/g, '');
  const base12 = (digits || '690123456789').padEnd(12, '0').slice(0, 12);
  const full13 = `${base12}${computeGs1Mod10CheckDigit(base12)}`;
  const parity = EAN13_PARITY[full13.charCodeAt(0) - 48] ?? 'LLLLLL';

  const modules: boolean[] = new Array(11).fill(false);
  appendBitString(modules, '101');
  for (let i = 0; i < 6; i++) {
    const d = full13.charCodeAt(i + 1) - 48;
    appendBitString(modules, parity[i] === 'G' ? EAN_G_CODES[d] : EAN_L_CODES[d]);
  }
  appendBitString(modules, '01010');
  for (let i = 7; i < 13; i++) {
    const d = full13.charCodeAt(i) - 48;
    appendBitString(modules, EAN_R_CODES[d]);
  }
  appendBitString(modules, '101');
  for (let q = 0; q < 7; q++) modules.push(false);

  return {
    format: 'ean13',
    raw,
    humanReadable: full13,
    modules,
    runs: collapseModulesToRuns(modules),
    widthModules: modules.length,
  };
}

export function encodeUpcA(raw: string): ILinear1dEncodedResult {
  const digits = (raw || '').replace(/\D/g, '');
  const base11 = (digits || '01234567890').padEnd(11, '0').slice(0, 11);
  const full12 = `${base11}${computeGs1Mod10CheckDigit(base11)}`;
  const ean13 = encodeEan13(`0${base11}`);
  return {
    ...ean13,
    format: 'upca',
    raw,
    humanReadable: full12,
  };
}

export function encodeEan8(raw: string): ILinear1dEncodedResult {
  const digits = (raw || '').replace(/\D/g, '');
  const base7 = (digits || '6901234').padEnd(7, '0').slice(0, 7);
  const full8 = `${base7}${computeGs1Mod10CheckDigit(base7)}`;

  const modules: boolean[] = new Array(7).fill(false);
  appendBitString(modules, '101');
  for (let i = 0; i < 4; i++) {
    appendBitString(modules, EAN_L_CODES[full8.charCodeAt(i) - 48]);
  }
  appendBitString(modules, '01010');
  for (let i = 4; i < 8; i++) {
    appendBitString(modules, EAN_R_CODES[full8.charCodeAt(i) - 48]);
  }
  appendBitString(modules, '101');
  for (let q = 0; q < 7; q++) modules.push(false);

  return {
    format: 'ean8',
    raw,
    humanReadable: full8,
    modules,
    runs: collapseModulesToRuns(modules),
    widthModules: modules.length,
  };
}

function expandUpcEToUpcA11(sixDigits: string, nsDigit = '0'): string {
  const d1 = sixDigits[0];
  const d2 = sixDigits[1];
  const d3 = sixDigits[2];
  const d4 = sixDigits[3];
  const d5 = sixDigits[4];
  const d6 = sixDigits[5];
  if (d6 === '0' || d6 === '1' || d6 === '2') {
    return `${nsDigit}${d1}${d2}${d6}0000${d3}${d4}${d5}`;
  }
  if (d6 === '3') {
    return `${nsDigit}${d1}${d2}${d3}00000${d4}${d5}`;
  }
  if (d6 === '4') {
    return `${nsDigit}${d1}${d2}${d3}${d4}00000${d5}`;
  }
  return `${nsDigit}${d1}${d2}${d3}${d4}${d5}0000${d6}`;
}

export function encodeUpcE(raw: string): ILinear1dEncodedResult {
  const digits = (raw || '').replace(/\D/g, '');
  let ns = '0';
  let body6: string;
  if (digits.length >= 7 && (digits[0] === '0' || digits[0] === '1')) {
    ns = digits[0];
    body6 = digits.slice(1, 7).padEnd(6, '0');
  } else {
    body6 = (digits || '123456').padEnd(6, '0').slice(0, 6);
  }
  const upcA11 = expandUpcEToUpcA11(body6, ns);
  const checkDigit = computeGs1Mod10CheckDigit(upcA11);
  const baseParity = UPCE_PARITY_NS0[checkDigit] ?? 'EEEOOO';
  const parity =
    ns === '1'
      ? baseParity
          .split('')
          .map((p) => (p === 'E' ? 'O' : 'E'))
          .join('')
      : baseParity;

  const modules: boolean[] = new Array(9).fill(false);
  appendBitString(modules, '101');
  for (let i = 0; i < 6; i++) {
    const d = body6.charCodeAt(i) - 48;
    appendBitString(modules, parity[i] === 'E' ? EAN_G_CODES[d] : EAN_L_CODES[d]);
  }
  appendBitString(modules, '010101');
  for (let q = 0; q < 7; q++) modules.push(false);

  return {
    format: 'upce',
    raw,
    humanReadable: `${ns}${body6}${checkDigit}`,
    modules,
    runs: collapseModulesToRuns(modules),
    widthModules: modules.length,
  };
}

const ITF_DIGIT_WEIGHTS = ['00110', '10001', '01001', '11000', '00101', '10100', '01100', '00011', '10010', '01010'];

export function encodeItf14(raw: string): ILinear1dEncodedResult {
  const digits = (raw || '').replace(/\D/g, '');
  const base13 = (digits || '1001234567890').padEnd(13, '0').slice(0, 13);
  const full14 = `${base13}${computeGs1Mod10CheckDigit(base13)}`;

  const modules: boolean[] = new Array(10).fill(false);
  // Start pattern: narrow bar, narrow space, narrow bar, narrow space
  modules.push(true, false, true, false);
  for (let i = 0; i < 14; i += 2) {
    const wBar = ITF_DIGIT_WEIGHTS[full14.charCodeAt(i) - 48];
    const wSpace = ITF_DIGIT_WEIGHTS[full14.charCodeAt(i + 1) - 48];
    for (let k = 0; k < 5; k++) {
      const barMods = wBar[k] === '1' ? 3 : 1;
      const spaceMods = wSpace[k] === '1' ? 3 : 1;
      for (let m = 0; m < barMods; m++) modules.push(true);
      for (let m = 0; m < spaceMods; m++) modules.push(false);
    }
  }
  // Stop pattern: wide bar (3), narrow space (1), narrow bar (1)
  modules.push(true, true, true, false, true);
  for (let q = 0; q < 10; q++) modules.push(false);

  return {
    format: 'itf14',
    raw,
    humanReadable: full14,
    modules,
    runs: collapseModulesToRuns(modules),
    widthModules: modules.length,
  };
}

export function encodeQrCodeMatrix(raw: string): IDataMatrixEncodedResult {
  const qr = QRCode.create(raw || 'https://univer.ai', { errorCorrectionLevel: 'M' });
  const size = qr.modules.size;
  const matrix: boolean[][] = [];
  for (let r = 0; r < size; r++) {
    const row: boolean[] = new Array(size);
    for (let c = 0; c < size; c++) {
      row[c] = Boolean(qr.modules.get(r, c));
    }
    matrix.push(row);
  }
  return { rows: size, cols: size, matrix };
}

/**
 * Unified pure-TS encoder covering all 12 `BARCODE_TYPES` plus `codabar`, `datamatrix`, and `gs1-128`.
 */
export function encodeBarcodeByFormat(format: string | undefined, raw: string): IUnifiedBarcodeEncoded {
  const canonical = normalizeBarcodeFormatType(format);

  if (canonical === 'qrcode') {
    const qr = encodeQrCodeMatrix(raw);
    const qz = 1;
    return {
      kind: 'matrix',
      format: 'qrcode',
      rows: qr.rows,
      cols: qr.cols,
      matrix: qr.matrix,
      quietZone: qz,
      intrinsicWidth: qr.cols + qz * 2,
      intrinsicHeight: qr.rows + qz * 2,
    };
  }

  if (canonical === 'datamatrix') {
    const dm = encodeDataMatrix(raw);
    const qz = 1;
    return {
      kind: 'matrix',
      format: 'datamatrix',
      rows: dm.rows,
      cols: dm.cols,
      matrix: dm.matrix,
      quietZone: qz,
      intrinsicWidth: dm.cols + qz * 2,
      intrinsicHeight: dm.rows + qz * 2,
    };
  }

  if (canonical === 'gs1datamatrix') {
    const gdm: IGs1DataMatrixEncodedResult = encodeGs1DataMatrix(raw);
    const qz = 1;
    return {
      kind: 'matrix',
      format: 'gs1datamatrix',
      rows: gdm.rows,
      cols: gdm.cols,
      matrix: gdm.matrix,
      quietZone: qz,
      intrinsicWidth: gdm.cols + qz * 2,
      intrinsicHeight: gdm.rows + qz * 2,
      humanReadable: gdm.humanReadable,
      dataCodewords: gdm.dataCodewords,
    };
  }

  if (canonical === 'pdf417') {
    const p417 = encodePdf417(raw);
    const rowModuleHeight = 3;
    return {
      kind: 'stacked2d',
      format: 'pdf417',
      encoded: p417,
      rowModuleHeight,
      intrinsicWidth: p417.widthModules,
      intrinsicHeight: p417.rows * rowModuleHeight,
    };
  }

  if (canonical === 'japanpost') {
    const jp = encodeJapanPost(raw);
    return {
      kind: '4state',
      format: 'japanpost',
      encoded: jp,
      intrinsicWidth: jp.widthModules,
      intrinsicHeight: 12,
    };
  }

  let lin: { humanReadable: string; modules: boolean[]; runs: IBarcodeBarRun[]; widthModules: number };
  if (canonical === 'nw7') {
    lin = encodeNw7(raw);
  } else if (canonical === 'gs1-128') {
    lin = encodeGs1128(raw);
  } else if (canonical === 'code39') {
    lin = encodeCode39(raw);
  } else if (canonical === 'ean13') {
    lin = encodeEan13(raw);
  } else if (canonical === 'ean8') {
    lin = encodeEan8(raw);
  } else if (canonical === 'upca') {
    lin = encodeUpcA(raw);
  } else if (canonical === 'upce') {
    lin = encodeUpcE(raw);
  } else if (canonical === 'itf14') {
    lin = encodeItf14(raw);
  } else {
    lin = encodeCode128(raw);
  }

  return {
    kind: '1d',
    format: canonical,
    humanReadable: lin.humanReadable,
    modules: lin.modules,
    runs: lin.runs,
    widthModules: lin.widthModules,
    intrinsicWidth: lin.widthModules,
    intrinsicHeight: 40,
  };
}

export function renderBarcodeSvgByFormat(
  format: string | undefined,
  raw: string,
  options?: {
    displayValue?: boolean;
    foregroundColor?: string;
    textColor?: string;
    backgroundColor?: string;
    height?: number;
  }
): string {
  const fg = options?.foregroundColor || '#1B1C1F';
  const txtCol = options?.textColor || fg;
  const bg = options?.backgroundColor || '#FFFFFF';
  const unified = encodeBarcodeByFormat(format, raw);

  if (unified.kind === 'matrix') {
    const qz = unified.quietZone;
    const viewW = unified.cols + qz * 2;
    const viewH = unified.rows + qz * 2;
    const rects: string[] = [];
    for (let r = 0; r < unified.rows; r++) {
      const runs = collapseModulesToRuns(unified.matrix[r]);
      for (const run of runs) {
        rects.push(`<rect x="${qz + run.x}" y="${qz + r}" width="${run.w}" height="1" fill="${escapeXml(fg)}"/>`);
      }
    }
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${viewH}" preserveAspectRatio="xMidYMid meet" shape-rendering="crispEdges"><rect width="${viewW}" height="${viewH}" fill="${escapeXml(bg)}"/>${rects.join('')}</svg>`;
  }

  if (unified.kind === 'stacked2d') {
    const { encoded, rowModuleHeight } = unified;
    const viewW = encoded.widthModules;
    const viewH = encoded.rows * rowModuleHeight;
    const rects: string[] = [];
    for (let r = 0; r < encoded.rows; r++) {
      const y = r * rowModuleHeight;
      for (const run of encoded.rowRuns[r]) {
        rects.push(`<rect x="${run.x}" y="${y}" width="${run.w}" height="${rowModuleHeight}" fill="${escapeXml(fg)}"/>`);
      }
    }
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${viewH}" preserveAspectRatio="xMidYMid meet" shape-rendering="crispEdges"><rect width="${viewW}" height="${viewH}" fill="${escapeXml(bg)}"/>${rects.join('')}</svg>`;
  }

  if (unified.kind === '4state') {
    const { encoded } = unified;
    const trackH = 36;
    const padY = 3;
    const showText = options?.displayValue ?? false;
    const totalH = showText ? trackH + padY * 2 + 14 : trackH + padY * 2;
    const viewW = encoded.widthModules;
    const rects = encoded.bars
      .map((bar) => {
        const y = (padY + bar.topRatio * trackH).toFixed(2);
        const h = (bar.heightRatio * trackH).toFixed(2);
        return `<rect x="${bar.xModule}" y="${y}" width="${bar.widthModules}" height="${h}" fill="${escapeXml(fg)}"/>`;
      })
      .join('');
    const labelSvg = showText
      ? `<text x="${(viewW / 2).toFixed(1)}" y="${trackH + padY + 12}" text-anchor="middle" font-family="monospace, sans-serif" font-size="9" fill="${escapeXml(txtCol)}">${escapeXml(encoded.normalizedInput)}</text>`
      : '';
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${totalH}" preserveAspectRatio="none" shape-rendering="crispEdges"><rect width="${viewW}" height="${totalH}" fill="${escapeXml(bg)}"/>${rects}${labelSvg}</svg>`;
  }

  const showText = options?.displayValue ?? true;
  const barH = Math.max(36, options?.height ?? 52);
  const totalH = showText ? barH + 18 : barH + 4;
  const viewW = unified.widthModules;
  const rects = unified.runs
    .map((r) => `<rect x="${r.x}" y="2" width="${r.w}" height="${barH - 2}" fill="${escapeXml(fg)}"/>`)
    .join('');
  const labelSvg = showText
    ? `<text x="${(viewW / 2).toFixed(1)}" y="${barH + 13}" text-anchor="middle" font-family="monospace, sans-serif" font-size="10" fill="${escapeXml(txtCol)}">${escapeXml(unified.humanReadable)}</text>`
    : '';
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${totalH}" preserveAspectRatio="none" shape-rendering="crispEdges"><rect width="${viewW}" height="${totalH}" fill="${escapeXml(bg)}"/>${rects}${labelSvg}</svg>`;
}

export function renderBarcodeSvgDataUrlByFormat(
  format: string | undefined,
  raw: string,
  options?: {
    displayValue?: boolean;
    foregroundColor?: string;
    textColor?: string;
    backgroundColor?: string;
    height?: number;
  }
): string {
  return svgToDataUri(renderBarcodeSvgByFormat(format, raw, options));
}
