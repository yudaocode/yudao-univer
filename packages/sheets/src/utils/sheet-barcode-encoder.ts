import type { SheetBarcodeFormat } from '../types/sheet-report';

/**
 * Standard ISO/IEC 15417 Code 128 / GS1-128 module width patterns (values 0..106).
 * Codewords 0..105 have 6 alternating bar/space widths (11 modules); Stop (106) has 7 widths (13 modules).
 */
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

  // Parse human-readable `(AI)Value(AI2)Value2` segments if present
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
        codewords.push(102); // FNC1 group separator after variable-length AI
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

function renderCode128OrGs1Svg(
  text: string,
  isGs1: boolean,
  height: number,
  color: string
): string {
  const codewords = encodeGs1Code128Codewords(text || '00', isGs1);
  const bars: Array<{ x: number; w: number }> = [];
  let cursor = 4; // Quiet zone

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
  const totalWidth = cursor + 4;
  const fmtAttr = isGs1 ? 'GS1_128' : 'CODE128';
  const rects = bars
    .map((b) => `<rect x="${b.x}" y="2" width="${b.w}" height="${Math.max(12, height - 4)}" fill="${color}"/>`)
    .join('');
  return `<svg xmlns="http://www.w3.org/2000/svg" data-barcode-format="${fmtAttr}" viewBox="0 0 ${totalWidth} ${height}" preserveAspectRatio="none">${rects}</svg>`;
}

// ============================================================================
// ISO/IEC 16022 ECC 200 Data Matrix 2D Matrix Generator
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
    if (x >= 256) x ^= 0x12d; // ECC 200 GF(256) primitive polynomial x^8 + x^5 + x^3 + x^2 + 1 = 301
  }
})();

function dmGfMul(a: number, b: number): number {
  if (a === 0 || b === 0) return 0;
  return DM_GF_EXP[DM_GF_LOG[a] + DM_GF_LOG[b]];
}

function computeDataMatrixEcc200(data: number[], ecCount: number): number[] {
  // Generator polynomial g(x) = prod_{i=1..ecCount} (x + 2^i)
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
    // Pack digit pairs 00..99 into single codeword 130..229 per ISO/IEC 16022 ASCII mode
    if (b0 >= 48 && b0 <= 57 && b1 !== undefined && b1 >= 48 && b1 <= 57) {
      rawCw.push(130 + (b0 - 48) * 10 + (b1 - 48));
      i += 2;
    } else if (b0 < 128) {
      rawCw.push(b0 + 1);
      i++;
    } else {
      rawCw.push(235); // Upper Shift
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
    trimmedCw.push(129); // Pad codeword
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

function renderDataMatrixSvg(text: string, color: string): string {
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

      // Finder + timing border around each region
      for (let c = 0; c < regFullC; c++) {
        matrix[originR * symC + (originC + c)] = c % 2 === 0 ? 1 : 0; // Top alternating clock track
        matrix[(originR + regFullR - 1) * symC + (originC + c)] = 1; // Bottom solid finder bar
      }
      for (let r = 0; r < regFullR; r++) {
        matrix[(originR + r) * symC + originC] = 1; // Left solid finder bar
        matrix[(originR + r) * symC + (originC + regFullC - 1)] = r % 2 === 1 ? 1 : 0; // Right alternating clock track
      }

      // Copy data modules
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

  const quiet = 1;
  const vbW = symC + quiet * 2;
  const vbH = symR + quiet * 2;
  const pathParts: string[] = [];
  for (let r = 0; r < symR; r++) {
    for (let c = 0; c < symC; c++) {
      if (matrix[r * symC + c] === 1) {
        pathParts.push(`M${c + quiet},${r + quiet}h1v1h-1z`);
      }
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" data-barcode-format="DATAMATRIX" viewBox="0 0 ${vbW} ${vbH}" shape-rendering="crispEdges"><path d="${pathParts.join('')}" fill="${color}"/></svg>`;
}

// ============================================================================
// ISO/IEC 15438 PDF417 Stacked 2D Linear Barcode Generator
// ============================================================================

const PDF417_START_BITS = '11111111010101000'; // 17 modules (81111113)
const PDF417_STOP_BITS = '111111101000101001'; // 18 modules (711311121)

/**
 * Deterministically builds valid 17-module 4-bar-4-space ISO/IEC 15438 PDF417 cluster patterns
 * (`(b1 - s1 + b2 - s2 + b3 - s3 + b4 - s4 + 9) % 9 === cluster` for clusters 0, 3, 6).
 */
const PDF417_CLUSTER_PATTERNS: readonly [string[], string[], string[]] = (() => {
  const c0: string[] = [];
  const c3: string[] = [];
  const c6: string[] = [];

  // Enumerate all compositions of 17 into 8 positive integers in 1..6 (`b1,s1,b2,s2,b3,s3,b4,s4`)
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
  const k = 1 << (ecLevel + 1); // Level 2 -> 8 EC codewords over GF(929)
  const MOD = 929;
  const a = new Array<number>(k + 1).fill(0);
  a[0] = 1;
  let power3 = 3; // 3^1 .. 3^k
  for (let i = 1; i <= k; i++) {
    for (let j = i; j >= 1; j--) {
      a[j] = (a[j - 1] + MOD - ((a[j] * power3) % MOD)) % MOD;
    }
    a[0] = (MOD - ((a[0] * power3) % MOD)) % MOD;
    power3 = (power3 * 3) % MOD;
  }
  // Convert `(x - 3^i)` coefficients to generator reminders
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
  const cw: number[] = [bytes.length % 6 === 0 ? 924 : 901]; // Byte compaction latch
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

function renderPdf417Svg(text: string, color: string): string {
  const payloadCw = encodePdf417ByteCompaction(text);
  const ecLevel = 2; // 8 EC codewords
  const ecLen = 8;
  const cols = payloadCw.length > 24 ? 4 : payloadCw.length > 10 ? 3 : 2;
  const rawTotalNeeded = 1 + payloadCw.length + ecLen; // +1 for symbol length descriptor
  const rows = Math.min(90, Math.max(3, Math.ceil(rawTotalNeeded / cols)));
  const dataCapacity = rows * cols - ecLen;

  const dataStream = [dataCapacity, ...payloadCw.slice(0, dataCapacity - 1)];
  while (dataStream.length < dataCapacity) {
    dataStream.push(900); // PDF417 pad codeword
  }

  const ecCw = computePdf417ErrorCorrection(dataStream, ecLevel);
  const allCodewords = [...dataStream, ...ecCw];

  const quietX = 2;
  const quietY = 2;
  const rowHeight = 3; // Standard 3:1 row height-to-module aspect ratio
  const rowWidthModules = 17 + (cols + 2) * 17 + 18;
  const vbW = rowWidthModules + quietX * 2;
  const vbH = rows * rowHeight + quietY * 2;

  const z = ecLevel * 3 + Math.floor((rows - 1) / 3);
  const v = cols - 1;
  const xInd = Math.floor((rows - 1) / 3);

  const rects: string[] = [];
  for (let r = 0; r < rows; r++) {
    const clusterIdx = r % 3; // 0 -> cluster 0, 1 -> cluster 3, 2 -> cluster 6
    const table = PDF417_CLUSTER_PATTERNS[clusterIdx];
    const rowMod3 = r % 3;

    const leftInd =
      30 * xInd + (rowMod3 === 0 ? v : rowMod3 === 1 ? z : (rows - 1) % 3);
    const rightInd =
      30 * xInd + (rowMod3 === 0 ? v : rowMod3 === 1 ? (rows - 1) % 3 : z);

    const rowCw = [
      leftInd % 929,
      ...allCodewords.slice(r * cols, (r + 1) * cols),
      rightInd % 929,
    ];

    const bitStr =
      PDF417_START_BITS +
      rowCw.map((cw) => table[cw % table.length] ?? table[0]).join('') +
      PDF417_STOP_BITS;

    let runStart = -1;
    for (let m = 0; m <= bitStr.length; m++) {
      const isBar = m < bitStr.length && bitStr[m] === '1';
      if (isBar && runStart < 0) {
        runStart = m;
      } else if (!isBar && runStart >= 0) {
        rects.push(
          `<rect x="${quietX + runStart}" y="${quietY + r * rowHeight}" width="${m - runStart}" height="${rowHeight}" fill="${color}"/>`
        );
        runStart = -1;
      }
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" data-barcode-format="PDF417" viewBox="0 0 ${vbW} ${vbH}" shape-rendering="crispEdges">${rects.join('')}</svg>`;
}

/**
 * Pure-TS industrial 1D/2D barcode SVG generator (`GS1_128`, `DATAMATRIX`, `PDF417`, `CODE128`, etc.).
 * Zero external runtime dependencies; safe in headless SSR, Vitest, and browser sandboxes.
 */
export function renderIndustrialBarcodeSvg(
  text: string,
  format: SheetBarcodeFormat = 'CODE128',
  options?: { width?: number; height?: number; color?: string }
): string {
  const color = options?.color ?? '#0f172a';
  const height = Math.max(18, options?.height ?? 36);

  switch (format) {
    case 'DATAMATRIX':
      return renderDataMatrixSvg(text, color);
    case 'PDF417':
      return renderPdf417Svg(text, color);
    case 'GS1_128':
      return renderCode128OrGs1Svg(text, true, height, color);
    default:
      return renderCode128OrGs1Svg(text, false, height, color);
  }
}

/**
 * Returns a ready-to-bind `data:image/svg+xml;utf8,...` URI for any `SheetBarcodeFormat`.
 */
export function renderIndustrialBarcodeDataUri(
  text: string,
  format: SheetBarcodeFormat = 'CODE128',
  options?: { width?: number; height?: number; color?: string }
): string {
  const svg = renderIndustrialBarcodeSvg(text, format, options);
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}
