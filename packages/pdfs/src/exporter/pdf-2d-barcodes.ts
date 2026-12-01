/**
 * Pure TypeScript 2D & Industrial Barcode Encoders (`GS1_128`, `DATAMATRIX` ECC 200, `PDF417`).
 * Zero Node.js native dependencies (`fs`, `zlib`, `path`), working identically in Browser and headless Node/Workers.
 */

export interface IBarcodeBarRun {
  /** Module X offset from left (0-based) */
  x: number;
  /** Consecutive dark module count */
  w: number;
}

export interface IGs1128EncodedResult {
  raw: string;
  humanReadable: string;
  modules: boolean[];
  runs: IBarcodeBarRun[];
  widthModules: number;
}

export interface IDataMatrixEncodedResult {
  rows: number;
  cols: number;
  matrix: boolean[][];
}

export interface IGs1DataMatrixEncodedResult extends IDataMatrixEncodedResult {
  humanReadable: string;
  dataCodewords: number[];
}

export interface IPdf417EncodedResult {
  rows: number;
  dataCols: number;
  securityLevel: number;
  widthModules: number;
  moduleRows: boolean[][];
  rowRuns: IBarcodeBarRun[][];
}

function encodeBase64Utf8(str: string): string {
  const bytes = new TextEncoder().encode(str);
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  if (typeof btoa === 'function') {
    return btoa(binary);
  }
  return Buffer.from(bytes).toString('base64');
}

export function svgToDataUri(svg: string): string {
  return `data:image/svg+xml;base64,${encodeBase64Utf8(svg)}`;
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function collapseRowToRuns(row: boolean[]): IBarcodeBarRun[] {
  const runs: IBarcodeBarRun[] = [];
  let i = 0;
  while (i < row.length) {
    if (!row[i]) {
      i++;
      continue;
    }
    const start = i;
    while (i < row.length && row[i]) {
      i++;
    }
    runs.push({ x: start, w: i - start });
  }
  return runs;
}

// ============================================================================
// 1. GS1-128 (ISO/IEC 15417 Code 128 + FNC1 Application Identifier Symbology)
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

const CODE128_CODE_C = 99;
const CODE128_CODE_B = 100;
const CODE128_FNC1 = 102;
const CODE128_START_B = 104;
const CODE128_START_C = 105;
const CODE128_STOP = 106;

/** Fixed total lengths (AI + data) for predefined fixed-length GS1 Application Identifiers */
const GS1_FIXED_AI_DATA_LENGTHS: Record<string, number> = {
  '00': 18,
  '01': 14,
  '02': 14,
  '11': 6,
  '12': 6,
  '13': 6,
  '15': 6,
  '16': 6,
  '17': 6,
  '20': 2,
};

interface IGs1Segment {
  ai: string;
  value: string;
  isFixedLength: boolean;
}

export function parseGs1ApplicationIdentifiers(raw: string): IGs1Segment[] {
  const trimmed = (raw || '(01)06901234567892(17)261231(10)LOT01').trim();
  const parenRegex = /\((\d{2,4})\)([^()]+)/g;
  const segments: IGs1Segment[] = [];
  let match: RegExpExecArray | null;

  if (trimmed.includes('(') && trimmed.includes(')')) {
    while ((match = parenRegex.exec(trimmed)) !== null) {
      const ai = match[1];
      const value = match[2].trim();
      if (value) {
        segments.push({
          ai,
          value,
          isFixedLength: ai in GS1_FIXED_AI_DATA_LENGTHS,
        });
      }
    }
    if (segments.length > 0) return segments;
  }

  // Fallback parser for raw unparenthesized GS1 strings starting with known fixed AIs
  let cursor = 0;
  while (cursor + 2 <= trimmed.length) {
    const ai2 = trimmed.slice(cursor, cursor + 2);
    const fixedLen = GS1_FIXED_AI_DATA_LENGTHS[ai2];
    if (fixedLen && cursor + 2 + fixedLen <= trimmed.length) {
      segments.push({
        ai: ai2,
        value: trimmed.slice(cursor + 2, cursor + 2 + fixedLen),
        isFixedLength: true,
      });
      cursor += 2 + fixedLen;
    } else if (ai2 === '10' || ai2 === '21' || ai2 === '30' || ai2 === '37') {
      const rest = trimmed.slice(cursor + 2);
      const gsIdx = rest.indexOf('\x1d');
      const val = gsIdx >= 0 ? rest.slice(0, gsIdx) : rest;
      if (val) {
        segments.push({ ai: ai2, value: val, isFixedLength: false });
      }
      cursor += 2 + val.length + (gsIdx >= 0 ? 1 : 0);
      if (gsIdx < 0) break;
    } else {
      break;
    }
  }

  if (segments.length === 0) {
    return [
      {
        ai: '01',
        value: trimmed.replace(/[^\x20-\x7E]/g, '') || '06901234567892',
        isFixedLength: false,
      },
    ];
  }
  return segments;
}

export function formatGs1HumanReadable(raw: string): string {
  const segments = parseGs1ApplicationIdentifiers(raw);
  return segments.map((s) => `(${s.ai})${s.value}`).join('');
}

function countLeadingAsciiDigits(str: string, start: number): number {
  let count = 0;
  while (start + count < str.length) {
    const code = str.charCodeAt(start + count);
    if (code >= 48 && code <= 57) count++;
    else break;
  }
  return count;
}

export function encodeGs1128(raw: string): IGs1128EncodedResult {
  const segments = parseGs1ApplicationIdentifiers(raw);
  const humanReadable = segments.map((s) => `(${s.ai})${s.value}`).join('');

  // Build token stream with FNC1 markers (`\x1d`) between variable-length segments
  const parts: string[] = [];
  segments.forEach((seg, idx) => {
    const cleanVal = seg.value.replace(/[^\x20-\x7E]/g, '');
    parts.push(`${seg.ai}${cleanVal}`);
    if (!seg.isFixedLength && idx < segments.length - 1) {
      parts.push('\x1d');
    }
  });
  const payload = parts.join('');

  const firstDigits = countLeadingAsciiDigits(payload, 0);
  let mode: 'B' | 'C' = firstDigits >= 4 ? 'C' : 'B';
  const codewords: number[] = [mode === 'C' ? CODE128_START_C : CODE128_START_B, CODE128_FNC1];

  let pos = 0;
  while (pos < payload.length) {
    if (payload[pos] === '\x1d') {
      codewords.push(CODE128_FNC1);
      pos++;
      continue;
    }

    const digitRun = countLeadingAsciiDigits(payload, pos);
    if (mode === 'C') {
      if (digitRun >= 2) {
        const pair = parseInt(payload.slice(pos, pos + 2), 10);
        codewords.push(pair);
        pos += 2;
        continue;
      }
      codewords.push(CODE128_CODE_B);
      mode = 'B';
    } else if (digitRun >= 4) {
      if (digitRun % 2 === 1) {
        const ch = payload.charCodeAt(pos);
        codewords.push(Math.max(0, Math.min(94, ch - 32)));
        pos++;
      }
      codewords.push(CODE128_CODE_C);
      mode = 'C';
      continue;
    }

    const ch = payload.charCodeAt(pos);
    codewords.push(Math.max(0, Math.min(94, ch - 32)));
    pos++;
  }

  let checksum = codewords[0];
  for (let i = 1; i < codewords.length; i++) {
    checksum = (checksum + i * codewords[i]) % 103;
  }
  codewords.push(checksum, CODE128_STOP);

  // Quiet zone of 10 modules on left & right
  const modules: boolean[] = new Array(10).fill(false);
  for (const cw of codewords) {
    const pattern = CODE128_PATTERNS[cw] ?? CODE128_PATTERNS[0];
    for (let p = 0; p < pattern.length; p++) {
      const width = pattern.charCodeAt(p) - 48;
      const isBar = p % 2 === 0;
      for (let m = 0; m < width; m++) {
        modules.push(isBar);
      }
    }
  }
  for (let q = 0; q < 10; q++) {
    modules.push(false);
  }

  return {
    raw,
    humanReadable,
    modules,
    runs: collapseRowToRuns(modules),
    widthModules: modules.length,
  };
}

export function renderGs1128Svg(
  raw: string,
  options?: {
    displayValue?: boolean;
    foregroundColor?: string;
    backgroundColor?: string;
    height?: number;
  }
): string {
  const encoded = encodeGs1128(raw);
  const fg = options?.foregroundColor || '#111827';
  const bg = options?.backgroundColor || '#ffffff';
  const showText = options?.displayValue ?? true;
  const barH = Math.max(36, options?.height ?? 56);
  const totalH = showText ? barH + 18 : barH + 4;
  const viewW = encoded.widthModules;

  const rects = encoded.runs
    .map((r) => `<rect x="${r.x}" y="2" width="${r.w}" height="${barH - 2}" fill="${escapeXml(fg)}"/>`)
    .join('');
  const labelSvg = showText
    ? `<text x="${(viewW / 2).toFixed(1)}" y="${barH + 13}" text-anchor="middle" font-family="monospace, sans-serif" font-size="10" fill="${escapeXml(fg)}">${escapeXml(encoded.humanReadable)}</text>`
    : '';

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${totalH}" preserveAspectRatio="none"><rect width="${viewW}" height="${totalH}" fill="${escapeXml(bg)}"/>${rects}${labelSvg}</svg>`;
}

export function renderGs1128SvgDataUrl(
  raw: string,
  options?: {
    displayValue?: boolean;
    foregroundColor?: string;
    backgroundColor?: string;
    height?: number;
  }
): string {
  return svgToDataUri(renderGs1128Svg(raw, options));
}

// ============================================================================
// 2. DataMatrix ECC 200 (ISO/IEC 16022 Pure-TS Matrix + GF(256) Reed-Solomon)
// ============================================================================

interface IDataMatrixSymbolSpec {
  rows: number;
  cols: number;
  regH: number;
  regV: number;
  dataCw: number;
  eccCw: number;
}

const DM_ECC200_SPECS: readonly IDataMatrixSymbolSpec[] = [
  { rows: 10, cols: 10, regH: 1, regV: 1, dataCw: 3, eccCw: 5 },
  { rows: 12, cols: 12, regH: 1, regV: 1, dataCw: 5, eccCw: 7 },
  { rows: 14, cols: 14, regH: 1, regV: 1, dataCw: 8, eccCw: 10 },
  { rows: 16, cols: 16, regH: 1, regV: 1, dataCw: 12, eccCw: 12 },
  { rows: 18, cols: 18, regH: 1, regV: 1, dataCw: 18, eccCw: 14 },
  { rows: 20, cols: 20, regH: 1, regV: 1, dataCw: 22, eccCw: 18 },
  { rows: 22, cols: 22, regH: 1, regV: 1, dataCw: 30, eccCw: 20 },
  { rows: 24, cols: 24, regH: 1, regV: 1, dataCw: 36, eccCw: 24 },
  { rows: 26, cols: 26, regH: 1, regV: 1, dataCw: 44, eccCw: 28 },
  { rows: 32, cols: 32, regH: 2, regV: 2, dataCw: 62, eccCw: 36 },
  { rows: 36, cols: 36, regH: 2, regV: 2, dataCw: 86, eccCw: 42 },
  { rows: 40, cols: 40, regH: 2, regV: 2, dataCw: 114, eccCw: 48 },
  { rows: 44, cols: 44, regH: 2, regV: 2, dataCw: 144, eccCw: 56 },
  { rows: 48, cols: 48, regH: 2, regV: 2, dataCw: 174, eccCw: 68 },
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
    if (x >= 256) {
      // Primitive polynomial for DataMatrix ECC 200: x^8 + x^5 + x^3 + x^2 + 1 = 0x12D (301)
      x ^= 0x12d;
    }
  }
})();

function dmGfMul(a: number, b: number): number {
  if (a === 0 || b === 0) return 0;
  return DM_GF_EXP[DM_GF_LOG[a] + DM_GF_LOG[b]];
}

function computeDataMatrixEcc(dataCw: number[], eccCount: number): number[] {
  // Generator polynomial: prod_{i=1..eccCount} (x + 2^i)
  const poly = new Uint8Array(eccCount + 1);
  poly[0] = 1;
  for (let i = 1; i <= eccCount; i++) {
    poly[i] = 1;
    const root = DM_GF_EXP[i];
    for (let j = i - 1; j > 0; j--) {
      poly[j] = poly[j - 1] ^ dmGfMul(poly[j], root);
    }
    poly[0] = dmGfMul(poly[0], root);
  }

  const ecc = new Uint8Array(eccCount);
  for (const byte of dataCw) {
    const factor = byte ^ ecc[eccCount - 1];
    for (let j = eccCount - 1; j > 0; j--) {
      ecc[j] = ecc[j - 1] ^ dmGfMul(factor, poly[j]);
    }
    ecc[0] = dmGfMul(factor, poly[0]);
  }
  return Array.from(ecc).reverse();
}

function encodeDataMatrixCodewords(text: string): number[] {
  const utf8 = new TextEncoder().encode(text || 'UNIVER');
  const cw: number[] = [];
  let i = 0;
  while (i < utf8.length) {
    const b0 = utf8[i];
    const b1 = i + 1 < utf8.length ? utf8[i + 1] : -1;
    if (b0 >= 48 && b0 <= 57 && b1 >= 48 && b1 <= 57) {
      cw.push(130 + (b0 - 48) * 10 + (b1 - 48));
      i += 2;
    } else if (b0 < 128) {
      cw.push(b0 + 1);
      i++;
    } else {
      cw.push(235, b0 - 127);
      i++;
    }
  }
  return cw;
}

function buildDataMatrixFromCodewords(rawDataCw: number[]): IDataMatrixEncodedResult {
  let dataCw = [...rawDataCw];
  const maxCap = DM_ECC200_SPECS[DM_ECC200_SPECS.length - 1].dataCw;
  if (dataCw.length > maxCap) {
    dataCw = dataCw.slice(0, maxCap);
  }

  const spec = DM_ECC200_SPECS.find((s) => s.dataCw >= dataCw.length) ?? DM_ECC200_SPECS[DM_ECC200_SPECS.length - 1];

  // Pad to spec.dataCw using ECC 200 253-state randomization
  if (dataCw.length < spec.dataCw) {
    dataCw.push(129);
    while (dataCw.length < spec.dataCw) {
      const pos = dataCw.length + 1;
      const pseudo = ((149 * pos) % 253) + 1;
      const padVal = 129 + pseudo;
      dataCw.push(padVal <= 254 ? padVal : padVal - 254);
    }
  }

  const eccCw = computeDataMatrixEcc(dataCw, spec.eccCw);
  const allCodewords = [...dataCw, ...eccCw];

  // Place codewords into inner mapping matrix (nrow x ncol) via ISO/IEC 16022 Annex F Utah placement
  const nrow = spec.rows - 2 * spec.regV;
  const ncol = spec.cols - 2 * spec.regH;
  const map = new Int8Array(nrow * ncol).fill(-1);

  const setModule = (r: number, c: number, cwVal: number, bitIndex: number) => {
    let rr = r;
    let cc = c;
    if (rr < 0) {
      rr += nrow;
      cc += 4 - ((nrow + 4) % 8);
    }
    if (cc < 0) {
      cc += ncol;
      rr += 4 - ((ncol + 4) % 8);
    }
    if (rr >= 0 && rr < nrow && cc >= 0 && cc < ncol) {
      map[rr * ncol + cc] = (cwVal >> (8 - bitIndex)) & 1;
    }
  };

  const utah = (r: number, c: number, cwVal: number) => {
    setModule(r - 2, c - 2, cwVal, 1);
    setModule(r - 2, c - 1, cwVal, 2);
    setModule(r - 1, c - 2, cwVal, 3);
    setModule(r - 1, c - 1, cwVal, 4);
    setModule(r - 1, c, cwVal, 5);
    setModule(r, c - 2, cwVal, 6);
    setModule(r, c - 1, cwVal, 7);
    setModule(r, c, cwVal, 8);
  };

  const corner1 = (cwVal: number) => {
    setModule(nrow - 1, 0, cwVal, 1);
    setModule(nrow - 1, 1, cwVal, 2);
    setModule(nrow - 1, 2, cwVal, 3);
    setModule(0, ncol - 2, cwVal, 4);
    setModule(0, ncol - 1, cwVal, 5);
    setModule(1, ncol - 1, cwVal, 6);
    setModule(2, ncol - 1, cwVal, 7);
    setModule(3, ncol - 1, cwVal, 8);
  };

  const corner2 = (cwVal: number) => {
    setModule(nrow - 3, 0, cwVal, 1);
    setModule(nrow - 2, 0, cwVal, 2);
    setModule(nrow - 1, 0, cwVal, 3);
    setModule(0, ncol - 4, cwVal, 4);
    setModule(0, ncol - 3, cwVal, 5);
    setModule(0, ncol - 2, cwVal, 6);
    setModule(0, ncol - 1, cwVal, 7);
    setModule(1, ncol - 1, cwVal, 8);
  };

  const corner3 = (cwVal: number) => {
    setModule(nrow - 3, 0, cwVal, 1);
    setModule(nrow - 2, 0, cwVal, 2);
    setModule(nrow - 1, 0, cwVal, 3);
    setModule(0, ncol - 2, cwVal, 4);
    setModule(0, ncol - 1, cwVal, 5);
    setModule(1, ncol - 1, cwVal, 6);
    setModule(2, ncol - 1, cwVal, 7);
    setModule(3, ncol - 1, cwVal, 8);
  };

  const corner4 = (cwVal: number) => {
    setModule(nrow - 1, 0, cwVal, 1);
    setModule(nrow - 1, ncol - 1, cwVal, 2);
    setModule(0, ncol - 3, cwVal, 3);
    setModule(0, ncol - 2, cwVal, 4);
    setModule(0, ncol - 1, cwVal, 5);
    setModule(1, ncol - 3, cwVal, 6);
    setModule(1, ncol - 2, cwVal, 7);
    setModule(1, ncol - 1, cwVal, 8);
  };

  let cwIdx = 0;
  let r = 4;
  let c = 0;
  do {
    if (r === nrow && c === 0 && cwIdx < allCodewords.length) corner1(allCodewords[cwIdx++]);
    if (r === nrow - 2 && c === 0 && ncol % 4 !== 0 && cwIdx < allCodewords.length) corner2(allCodewords[cwIdx++]);
    if (r === nrow - 2 && c === 0 && ncol % 8 === 4 && cwIdx < allCodewords.length) corner3(allCodewords[cwIdx++]);
    if (r === nrow + 4 && c === 2 && ncol % 8 === 0 && cwIdx < allCodewords.length) corner4(allCodewords[cwIdx++]);

    do {
      if (r < nrow && c >= 0 && map[r * ncol + c] < 0 && cwIdx < allCodewords.length) {
        utah(r, c, allCodewords[cwIdx++]);
      }
      r -= 2;
      c += 2;
    } while (r >= 0 && c < ncol);
    r += 1;
    c += 3;

    do {
      if (r >= 0 && c < ncol && map[r * ncol + c] < 0 && cwIdx < allCodewords.length) {
        utah(r, c, allCodewords[cwIdx++]);
      }
      r += 2;
      c -= 2;
    } while (r < nrow && c >= 0);
    r += 3;
    c += 1;
  } while (r < nrow || c < ncol);

  // Fixed dark pattern in bottom-right corner if untouched (e.g. 12x12, 16x16, ...)
  if (map[nrow * ncol - 1] < 0) {
    map[nrow * ncol - 1] = 1;
    map[(nrow - 1) * ncol - 2] = 1;
  }

  // Assemble full symbol matrix with L-shaped solid finder borders + alternating clock tracks per data region
  const matrix: boolean[][] = Array.from({ length: spec.rows }, () => new Array(spec.cols).fill(false));
  const subRows = spec.rows / spec.regV;
  const subCols = spec.cols / spec.regH;
  const dataSubRows = subRows - 2;
  const dataSubCols = subCols - 2;

  for (let rv = 0; rv < spec.regV; rv++) {
    for (let rh = 0; rh < spec.regH; rh++) {
      const topR = rv * subRows;
      const leftC = rh * subCols;

      // Top clock track (even columns dark) & Bottom solid finder border (all dark)
      for (let sc = 0; sc < subCols; sc++) {
        matrix[topR][leftC + sc] = sc % 2 === 0;
        matrix[topR + subRows - 1][leftC + sc] = true;
      }
      // Left solid finder border (all dark) & Right clock track (odd rows dark -> bottom corner dark)
      for (let sr = 0; sr < subRows; sr++) {
        matrix[topR + sr][leftC] = true;
        matrix[topR + sr][leftC + subCols - 1] = sr % 2 === 1;
      }

      // Copy inner data modules
      for (let dr = 0; dr < dataSubRows; dr++) {
        for (let dc = 0; dc < dataSubCols; dc++) {
          const val = map[(rv * dataSubRows + dr) * ncol + (rh * dataSubCols + dc)];
          matrix[topR + 1 + dr][leftC + 1 + dc] = val === 1;
        }
      }
    }
  }

  return { rows: spec.rows, cols: spec.cols, matrix };
}

export function encodeDataMatrix(text: string): IDataMatrixEncodedResult {
  return buildDataMatrixFromCodewords(encodeDataMatrixCodewords(text));
}

/**
 * Encodes GS1 DataMatrix (ISO/IEC 16022 ECC 200 with leading `FNC1` codeword `232`
 * and `FNC1` variable-length Application Identifier separators).
 */
export function encodeGs1DataMatrix(raw: string): IGs1DataMatrixEncodedResult {
  const segments = parseGs1ApplicationIdentifiers(raw);
  const humanReadable = segments.map((s) => `(${s.ai})${s.value}`).join('');
  const dataCodewords: number[] = [232]; // DataMatrix FNC1 in first position

  segments.forEach((seg, idx) => {
    const cleanVal = seg.value.replace(/[^\x20-\x7E]/g, '');
    dataCodewords.push(...encodeDataMatrixCodewords(`${seg.ai}${cleanVal}`));
    if (!seg.isFixedLength && idx < segments.length - 1) {
      dataCodewords.push(232); // FNC1 separator after variable-length AI element string
    }
  });

  const dm = buildDataMatrixFromCodewords(dataCodewords);
  return {
    ...dm,
    humanReadable,
    dataCodewords,
  };
}

export function renderDataMatrixSvg(
  text: string,
  options?: {
    foregroundColor?: string;
    backgroundColor?: string;
    quietZone?: number;
  }
): string {
  const dm = encodeDataMatrix(text);
  const fg = options?.foregroundColor || '#111827';
  const bg = options?.backgroundColor || '#ffffff';
  const qz = options?.quietZone ?? 1;
  const viewW = dm.cols + qz * 2;
  const viewH = dm.rows + qz * 2;

  const rects: string[] = [];
  for (let r = 0; r < dm.rows; r++) {
    const runs = collapseRowToRuns(dm.matrix[r]);
    for (const run of runs) {
      rects.push(`<rect x="${qz + run.x}" y="${qz + r}" width="${run.w}" height="1" fill="${escapeXml(fg)}"/>`);
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${viewH}" preserveAspectRatio="xMidYMid meet" shape-rendering="crispEdges"><rect width="${viewW}" height="${viewH}" fill="${escapeXml(bg)}"/>${rects.join('')}</svg>`;
}

export function renderDataMatrixSvgDataUrl(
  text: string,
  options?: {
    foregroundColor?: string;
    backgroundColor?: string;
  }
): string {
  return svgToDataUri(renderDataMatrixSvg(text, options));
}

export function renderGs1DataMatrixSvg(
  raw: string,
  options?: {
    foregroundColor?: string;
    backgroundColor?: string;
    quietZone?: number;
  }
): string {
  const dm = encodeGs1DataMatrix(raw);
  const fg = options?.foregroundColor || '#111827';
  const bg = options?.backgroundColor || '#ffffff';
  const qz = options?.quietZone ?? 1;
  const viewW = dm.cols + qz * 2;
  const viewH = dm.rows + qz * 2;

  const rects: string[] = [];
  for (let r = 0; r < dm.rows; r++) {
    const runs = collapseRowToRuns(dm.matrix[r]);
    for (const run of runs) {
      rects.push(`<rect x="${qz + run.x}" y="${qz + r}" width="${run.w}" height="1" fill="${escapeXml(fg)}"/>`);
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${viewH}" preserveAspectRatio="xMidYMid meet" shape-rendering="crispEdges"><rect width="${viewW}" height="${viewH}" fill="${escapeXml(bg)}"/>${rects.join('')}</svg>`;
}

export function renderGs1DataMatrixSvgDataUrl(
  raw: string,
  options?: {
    foregroundColor?: string;
    backgroundColor?: string;
  }
): string {
  return svgToDataUri(renderGs1DataMatrixSvg(raw, options));
}

// ============================================================================
// 3. PDF417 Stacked 2D Barcode (ISO/IEC 15438 Start/Left/Data+ECC/Right/Stop)
// ============================================================================

const PDF417_MOD = 929;
const PDF417_START_RUNS = [8, 1, 1, 1, 1, 1, 1, 3]; // 17 modules
const PDF417_STOP_RUNS = [7, 1, 1, 3, 1, 1, 1, 2, 1]; // 18 modules

let cachedPdf417Clusters: Record<0 | 3 | 6, Uint8Array[]> | null = null;

function getPdf417ClusterPatterns(): Record<0 | 3 | 6, Uint8Array[]> {
  if (cachedPdf417Clusters) return cachedPdf417Clusters;

  const tables: Record<0 | 3 | 6, Uint8Array[]> = { 0: [], 3: [], 6: [] };
  const cur = new Uint8Array(8);

  // Enumerate all 8-element bar/space width compositions of 17 modules (b1,s1,b2,s2,b3,s3,b4,s4 >= 1)
  const dfs = (idx: number, rem: number) => {
    if (tables[0].length >= 929 && tables[3].length >= 929 && tables[6].length >= 929) return;
    if (idx === 7) {
      if (rem >= 1 && rem <= 6) {
        cur[7] = rem;
        // ISO/IEC 15438 cluster discriminator: (b1 - b2 + b3 - b4 + 9) mod 9 in {0, 3, 6}
        const k = (cur[0] - cur[2] + cur[4] - cur[6] + 90) % 9;
        if ((k === 0 || k === 3 || k === 6) && tables[k].length < 929) {
          tables[k].push(cur.slice());
        }
      }
      return;
    }
    const maxW = Math.min(6, rem - (7 - idx));
    for (let w = 1; w <= maxW; w++) {
      cur[idx] = w;
      dfs(idx + 1, rem - w);
    }
  };
  dfs(0, 17);

  cachedPdf417Clusters = tables;
  return tables;
}

function appendRunPatternToBooleans(target: boolean[], runs: ArrayLike<number>): void {
  for (let i = 0; i < runs.length; i++) {
    const isBar = i % 2 === 0;
    const count = runs[i];
    for (let m = 0; m < count; m++) {
      target.push(isBar);
    }
  }
}

function encodePdf417ByteCompaction(bytes: Uint8Array): number[] {
  const cw: number[] = [];
  if (bytes.length === 0) {
    cw.push(901, 65);
    return cw;
  }
  cw.push(bytes.length % 6 === 0 ? 924 : 901);
  let i = 0;
  while (i + 6 <= bytes.length) {
    let val = 0n;
    for (let j = 0; j < 6; j++) {
      val = val * 256n + BigInt(bytes[i + j]);
    }
    const group = new Array<number>(5);
    for (let j = 4; j >= 0; j--) {
      group[j] = Number(val % 900n);
      val /= 900n;
    }
    cw.push(...group);
    i += 6;
  }
  while (i < bytes.length) {
    cw.push(bytes[i++]);
  }
  return cw;
}

function computePdf417Ecc(dataCw: number[], eccLevel: number): number[] {
  const eccCount = 1 << (eccLevel + 1); // Level 2 -> 8 codewords
  // Generator polynomial over GF(929): prod_{i=1..eccCount} (x - 3^i)
  const poly = new Int32Array(eccCount + 1);
  poly[0] = 1;
  let root = 3;
  for (let i = 1; i <= eccCount; i++) {
    for (let j = i; j >= 1; j--) {
      poly[j] = (poly[j - 1] - poly[j] * root) % PDF417_MOD;
      if (poly[j] < 0) poly[j] += PDF417_MOD;
    }
    poly[0] = (-poly[0] * root) % PDF417_MOD;
    if (poly[0] < 0) poly[0] += PDF417_MOD;
    root = (root * 3) % PDF417_MOD;
  }

  const ecc = new Int32Array(eccCount);
  for (const d of dataCw) {
    const t = (d + ecc[eccCount - 1]) % PDF417_MOD;
    for (let j = eccCount - 1; j >= 1; j--) {
      ecc[j] = (ecc[j - 1] - t * poly[j]) % PDF417_MOD;
      if (ecc[j] < 0) ecc[j] += PDF417_MOD;
    }
    ecc[0] = (-t * poly[0]) % PDF417_MOD;
    if (ecc[0] < 0) ecc[0] += PDF417_MOD;
  }

  const result = new Array<number>(eccCount);
  for (let i = 0; i < eccCount; i++) {
    const v = ecc[eccCount - 1 - i];
    result[i] = v === 0 ? 0 : PDF417_MOD - v;
  }
  return result;
}

export function encodePdf417(
  text: string,
  options?: { columns?: number; securityLevel?: number }
): IPdf417EncodedResult {
  const bytes = new TextEncoder().encode(text || 'UNIVER-PDF417');
  const bodyCw = encodePdf417ByteCompaction(bytes);
  const securityLevel = Math.max(0, Math.min(5, options?.securityLevel ?? 2));
  const eccCount = 1 << (securityLevel + 1);

  const dataCols = Math.max(2, Math.min(12, options?.columns ?? (bodyCw.length > 24 ? 5 : 3)));
  const minTotalCw = 1 + bodyCw.length + eccCount;
  const rows = Math.max(3, Math.min(90, Math.ceil(minTotalCw / dataCols)));
  const totalMatrixCw = rows * dataCols;
  const dataCapacity = totalMatrixCw - eccCount;

  const dataCw: number[] = [dataCapacity, ...bodyCw.slice(0, Math.max(0, dataCapacity - 1))];
  while (dataCw.length < dataCapacity) {
    dataCw.push(900); // Text Compaction Latch padding codeword per ISO/IEC 15438
  }

  const eccCw = computePdf417Ecc(dataCw, securityLevel);
  const fullCodewords = [...dataCw, ...eccCw];
  const clusters = getPdf417ClusterPatterns();

  const moduleRows: boolean[][] = [];
  const rowRuns: IBarcodeBarRun[][] = [];

  for (let r = 0; r < rows; r++) {
    const clusterIdx = ((r % 3) * 3) as 0 | 3 | 6;
    const clusterTable = clusters[clusterIdx];
    const rowGroup = Math.floor(r / 3);
    const rowCountInd = Math.floor((rows - 1) / 3);
    const rowRemInd = securityLevel * 3 + ((rows - 1) % 3);
    const colInd = dataCols - 1;

    let leftInd: number;
    let rightInd: number;
    if (clusterIdx === 0) {
      leftInd = 30 * rowGroup + rowCountInd;
      rightInd = 30 * rowGroup + colInd;
    } else if (clusterIdx === 3) {
      leftInd = 30 * rowGroup + rowRemInd;
      rightInd = 30 * rowGroup + rowCountInd;
    } else {
      leftInd = 30 * rowGroup + colInd;
      rightInd = 30 * rowGroup + rowRemInd;
    }

    const rowModules: boolean[] = [false, false]; // 2-module quiet zone left
    appendRunPatternToBooleans(rowModules, PDF417_START_RUNS);
    appendRunPatternToBooleans(rowModules, clusterTable[leftInd % 929]);
    for (let c = 0; c < dataCols; c++) {
      const cw = fullCodewords[r * dataCols + c] ?? 900;
      appendRunPatternToBooleans(rowModules, clusterTable[cw % 929]);
    }
    appendRunPatternToBooleans(rowModules, clusterTable[rightInd % 929]);
    appendRunPatternToBooleans(rowModules, PDF417_STOP_RUNS);
    rowModules.push(false, false); // 2-module quiet zone right

    moduleRows.push(rowModules);
    rowRuns.push(collapseRowToRuns(rowModules));
  }

  return {
    rows,
    dataCols,
    securityLevel,
    widthModules: moduleRows[0]?.length ?? 90,
    moduleRows,
    rowRuns,
  };
}

export function renderPdf417Svg(
  text: string,
  options?: {
    foregroundColor?: string;
    backgroundColor?: string;
    columns?: number;
    securityLevel?: number;
    rowHeight?: number;
  }
): string {
  const encoded = encodePdf417(text, options);
  const fg = options?.foregroundColor || '#111827';
  const bg = options?.backgroundColor || '#ffffff';
  const rowH = options?.rowHeight ?? 3;
  const viewW = encoded.widthModules;
  const viewH = encoded.rows * rowH + 4;

  const rects: string[] = [];
  for (let r = 0; r < encoded.rows; r++) {
    const y = 2 + r * rowH;
    for (const run of encoded.rowRuns[r]) {
      rects.push(`<rect x="${run.x}" y="${y}" width="${run.w}" height="${rowH}" fill="${escapeXml(fg)}"/>`);
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${viewW} ${viewH}" preserveAspectRatio="xMidYMid meet" shape-rendering="crispEdges"><rect width="${viewW}" height="${viewH}" fill="${escapeXml(bg)}"/>${rects.join('')}</svg>`;
}

export function renderPdf417SvgDataUrl(
  text: string,
  options?: {
    foregroundColor?: string;
    backgroundColor?: string;
    columns?: number;
    securityLevel?: number;
  }
): string {
  return svgToDataUri(renderPdf417Svg(text, options));
}
