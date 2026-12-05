import {
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  type IParagraph,
  type ITextRun,
  Tools,
} from '@univerjs/core';
import type {
  IDocBarcodeBlockSpec,
  IDocCodeBlockSpec,
  IDocEmbeddedBarcodeEntry,
  IDocEmbeddedCodeBlockEntry,
  IDocEmbeddedMedicalFormulaEntry,
  IDocMedicalFormulaSpec,
} from '../types/doc-sdt';
import { normalizeDocDrawingsAndPluginResource } from './doc-sdt-utils';

function escapeSvgXml(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function encodeUtf8Base64DataUri(mime: string, content: string): string {
  const bytes = new TextEncoder().encode(content);
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return `data:${mime};base64,${btoa(bin)}`;
}

function approxSvgTextWidth(text: string, fontSize: number): number {
  let w = 0;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    w += code >= 0x20 && code <= 0x7e ? fontSize * 0.58 : fontSize * 1.02;
  }
  return w;
}

export interface IMedicalFormulaLayoutResult {
  svg: string;
  dataUri: string;
  widthPt: number;
  heightPt: number;
  plainSummary: string;
}

/**
 * Computes vector SVG markup, base64 data URI, intrinsic point dimensions, and plain-text summary
 * for medical specialty & scientific formula blocks.
 */
export function layoutMedicalFormulaWidget(spec: IDocMedicalFormulaSpec): IMedicalFormulaLayoutResult {
  const stroke = spec.color || '#0f172a';
  const fontAttr = `font-family="'PingFang SC','Microsoft YaHei',Arial,sans-serif" fill="${escapeSvgXml(stroke)}"`;

  if (spec.kind === 'dentalQuadrant') {
    const ul = String(spec.upperLeft ?? '87').trim();
    const ur = String(spec.upperRight ?? '6').trim();
    const ll = String(spec.lowerLeft ?? '5').trim();
    const lr = String(spec.lowerRight ?? '4').trim();

    const fs = 12;
    const leftW = Math.max(22, approxSvgTextWidth(ul, fs), approxSvgTextWidth(ll, fs)) + 10;
    const rightW = Math.max(22, approxSvgTextWidth(ur, fs), approxSvgTextWidth(lr, fs)) + 10;
    const totalW = Math.round(leftW + rightW + 8);
    const totalH = 38;
    const midX = Math.round(leftW + 4);
    const midY = 19;

    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-formula-kind="dentalQuadrant">
  <rect x="0.5" y="0.5" width="${totalW - 1}" height="${totalH - 1}" rx="3" fill="#ffffff" fill-opacity="0.01" stroke="none"/>
  <line x1="4" y1="${midY}" x2="${totalW - 4}" y2="${midY}" stroke="${escapeSvgXml(stroke)}" stroke-width="1.3"/>
  <line x1="${midX}" y1="3" x2="${midX}" y2="${totalH - 3}" stroke="${escapeSvgXml(stroke)}" stroke-width="1.3"/>
  <text x="${midX - 5}" y="${midY - 5}" text-anchor="end" font-size="${fs}" ${fontAttr}>${escapeSvgXml(ul)}</text>
  <text x="${midX + 5}" y="${midY - 5}" text-anchor="start" font-size="${fs}" ${fontAttr}>${escapeSvgXml(ur)}</text>
  <text x="${midX - 5}" y="${midY + 14}" text-anchor="end" font-size="${fs}" ${fontAttr}>${escapeSvgXml(ll)}</text>
  <text x="${midX + 5}" y="${midY + 14}" text-anchor="start" font-size="${fs}" ${fontAttr}>${escapeSvgXml(lr)}</text>
</svg>`;
    const widthPt = Math.max(44, Math.round(totalW * 0.78));
    const heightPt = Math.round(totalH * 0.78);
    return {
      svg,
      dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
      widthPt,
      heightPt,
      plainSummary: `[牙位 ${ul}|${ur} / ${ll}|${lr}]`,
    };
  }

  if (spec.kind === 'menstrualHistory') {
    const menarche = String(spec.menarcheAge ?? '14').trim();
    const duration = String(spec.durationDays ?? '5-6').trim();
    const cycle = String(spec.cycleDays ?? '28-30').trim();
    const lastOrMeno = String(spec.lastPeriodOrMenopause ?? '2026-11-01').trim();

    const sideFs = 12.5;
    const fracFs = 10.5;
    const leftW = Math.max(18, approxSvgTextWidth(menarche, sideFs)) + 8;
    const fracW = Math.max(28, approxSvgTextWidth(duration, fracFs), approxSvgTextWidth(cycle, fracFs)) + 12;
    const rightW = Math.max(22, approxSvgTextWidth(lastOrMeno, sideFs)) + 8;
    const totalW = Math.round(leftW + fracW + rightW + 10);
    const totalH = 38;
    const midY = 19;
    const fracX1 = leftW + 4;
    const fracX2 = fracX1 + fracW;
    const fracCenter = (fracX1 + fracX2) / 2;

    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-formula-kind="menstrualHistory">
  <text x="${leftW}" y="${midY + 4}" text-anchor="end" font-size="${sideFs}" ${fontAttr}>${escapeSvgXml(menarche)}</text>
  <line x1="${fracX1}" y1="${midY}" x2="${fracX2}" y2="${midY}" stroke="${escapeSvgXml(stroke)}" stroke-width="1.25"/>
  <text x="${fracCenter}" y="${midY - 5}" text-anchor="middle" font-size="${fracFs}" ${fontAttr}>${escapeSvgXml(duration)}</text>
  <text x="${fracCenter}" y="${midY + 13}" text-anchor="middle" font-size="${fracFs}" ${fontAttr}>${escapeSvgXml(cycle)}</text>
  <text x="${fracX2 + 5}" y="${midY + 4}" text-anchor="start" font-size="${sideFs}" ${fontAttr}>${escapeSvgXml(lastOrMeno)}</text>
</svg>`;
    return {
      svg,
      dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
      widthPt: Math.max(68, Math.round(totalW * 0.78)),
      heightPt: Math.round(totalH * 0.78),
      plainSummary: `[月经史 ${menarche} (${duration}/${cycle}) ${lastOrMeno}]`,
    };
  }

  if (spec.kind === 'pupilLightReflex' || spec.kind === 'visualAcuity') {
    const od = String(spec.rightEye ?? spec.od ?? spec.upperRight ?? '1.0').trim();
    const os = String(spec.leftEye ?? spec.os ?? spec.lowerRight ?? '1.0').trim();
    const extraR = String(
      spec.kind === 'pupilLightReflex'
        ? (spec.lightReflexRight ?? spec.upperLeft ?? '3.0mm(+)')
        : (spec.intraocularPressureRight ?? spec.upperLeft ?? '15mmHg')
    ).trim();
    const extraL = String(
      spec.kind === 'pupilLightReflex'
        ? (spec.lightReflexLeft ?? spec.lowerLeft ?? '3.0mm(+)')
        : (spec.intraocularPressureLeft ?? spec.lowerLeft ?? '16mmHg')
    ).trim();

    const fs = 10.5;
    const col1W = 28;
    const col2W = Math.max(30, approxSvgTextWidth(od, fs), approxSvgTextWidth(os, fs)) + 10;
    const col3W = Math.max(36, approxSvgTextWidth(extraR, fs), approxSvgTextWidth(extraL, fs)) + 10;
    const totalW = Math.round(col1W + col2W + col3W + 8);
    const totalH = 38;
    const midY = 19;
    const sep1 = col1W + 2;
    const sep2 = sep1 + col2W;

    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-formula-kind="${spec.kind}">
  <line x1="3" y1="${midY}" x2="${totalW - 3}" y2="${midY}" stroke="${escapeSvgXml(stroke)}" stroke-width="1.15"/>
  <line x1="${sep1}" y1="3" x2="${sep1}" y2="${totalH - 3}" stroke="${escapeSvgXml(stroke)}" stroke-width="1.15"/>
  <line x1="${sep2}" y1="3" x2="${sep2}" y2="${totalH - 3}" stroke="${escapeSvgXml(stroke)}" stroke-width="1.0" stroke-dasharray="2,2"/>
  <text x="${sep1 - 4}" y="${midY - 5}" text-anchor="end" font-size="9.5" font-weight="700" ${fontAttr}>OD</text>
  <text x="${sep1 - 4}" y="${midY + 13}" text-anchor="end" font-size="9.5" font-weight="700" ${fontAttr}>OS</text>
  <text x="${(sep1 + sep2) / 2}" y="${midY - 5}" text-anchor="middle" font-size="${fs}" ${fontAttr}>${escapeSvgXml(od)}</text>
  <text x="${(sep1 + sep2) / 2}" y="${midY + 13}" text-anchor="middle" font-size="${fs}" ${fontAttr}>${escapeSvgXml(os)}</text>
  <text x="${sep2 + 5}" y="${midY - 5}" text-anchor="start" font-size="${fs}" ${fontAttr}>${escapeSvgXml(extraR)}</text>
  <text x="${sep2 + 5}" y="${midY + 13}" text-anchor="start" font-size="${fs}" ${fontAttr}>${escapeSvgXml(extraL)}</text>
</svg>`;
    const tagLabel = spec.kind === 'pupilLightReflex' ? '瞳孔对光' : '视力眼压';
    return {
      svg,
      dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
      widthPt: Math.max(76, Math.round(totalW * 0.78)),
      heightPt: Math.round(totalH * 0.78),
      plainSummary: `[${tagLabel} OD:${od}/${extraR} OS:${os}/${extraL}]`,
    };
  }

  // 4) `mathFraction`: general fraction + prefix + superscript + subscript
  const prefix = String(spec.prefix ?? '').trim();
  const sup = String(spec.superscript ?? '').trim();
  const sub = String(spec.subscript ?? '').trim();
  const num = String(spec.numerator ?? '').trim();
  const den = String(spec.denominator ?? '').trim();
  const hasFraction = Boolean(num || den);

  const mainFs = 12;
  const scriptFs = 8.5;
  const fracFs = 10.5;
  const prefixW = prefix ? approxSvgTextWidth(prefix, mainFs) + 4 : 0;
  const scriptW = sup || sub ? Math.max(approxSvgTextWidth(sup, scriptFs), approxSvgTextWidth(sub, scriptFs)) + 4 : 0;
  const fracW = hasFraction ? Math.max(24, approxSvgTextWidth(num, fracFs), approxSvgTextWidth(den, fracFs)) + 12 : 0;
  const totalW = Math.max(32, Math.round(prefixW + scriptW + fracW + 10));
  const totalH = 38;
  const midY = 19;

  const parts: string[] = [];
  let cursorX = 5;
  if (prefix) {
    parts.push(
      `<text x="${cursorX}" y="${midY + 4}" text-anchor="start" font-size="${mainFs}" ${fontAttr}>${escapeSvgXml(prefix)}</text>`
    );
    cursorX += prefixW;
  }
  if (sup || sub) {
    if (sup) {
      parts.push(
        `<text x="${cursorX}" y="${midY - 3}" text-anchor="start" font-size="${scriptFs}" ${fontAttr}>${escapeSvgXml(sup)}</text>`
      );
    }
    if (sub) {
      parts.push(
        `<text x="${cursorX}" y="${midY + 10}" text-anchor="start" font-size="${scriptFs}" ${fontAttr}>${escapeSvgXml(sub)}</text>`
      );
    }
    cursorX += scriptW;
  }
  if (hasFraction) {
    const fStart = cursorX + 2;
    const fEnd = fStart + fracW - 4;
    const fMid = (fStart + fEnd) / 2;
    parts.push(
      `<line x1="${fStart}" y1="${midY}" x2="${fEnd}" y2="${midY}" stroke="${escapeSvgXml(stroke)}" stroke-width="1.25"/>`
    );
    parts.push(
      `<text x="${fMid}" y="${midY - 5}" text-anchor="middle" font-size="${fracFs}" ${fontAttr}>${escapeSvgXml(num || '1')}</text>`
    );
    parts.push(
      `<text x="${fMid}" y="${midY + 13}" text-anchor="middle" font-size="${fracFs}" ${fontAttr}>${escapeSvgXml(den || '1')}</text>`
    );
  }

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-formula-kind="mathFraction">
  ${parts.join('\n  ')}
</svg>`;
  const summaryParts = [
    prefix,
    sup ? `^${sup}` : '',
    sub ? `_${sub}` : '',
    hasFraction ? `${prefix || sup || sub ? ' ' : ''}${num}/${den}` : '',
  ].join('');

  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt: Math.max(34, Math.round(totalW * 0.78)),
    heightPt: Math.round(totalH * 0.78),
    plainSummary: `[公式 ${summaryParts.trim() || 'a/b'}]`,
  };
}

/**
 * Generates clean vector `<svg>` string for medical specialty & scientific formulas:
 * `'dentalQuadrant'`, `'menstrualHistory'`, `'pupilLightReflex'`, `'visualAcuity'`, and `'mathFraction'`.
 */
export function buildMedicalFormulaSvg(spec: IDocMedicalFormulaSpec): string {
  return layoutMedicalFormulaWidget(spec).svg;
}

/**
 * Generates `data:image/svg+xml;base64,...` URI for medical specialty & scientific formulas.
 */
export function buildMedicalFormulaDataUri(spec: IDocMedicalFormulaSpec): string {
  return layoutMedicalFormulaWidget(spec).dataUri;
}

// ============================================================================
// Pure-TS Code128-B Barcode & ISO/IEC 18004 QR Matrix SVG Builders
// ============================================================================

/**
 * Standard Code128 bar/space width patterns (codes 0..106; 106 is 7-element 13-module Stop pattern).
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

function sanitizeAsciiCode128Payload(raw: string): string {
  let out = '';
  for (let i = 0; i < raw.length; i++) {
    const c = raw.charCodeAt(i);
    if (c >= 32 && c <= 126) {
      out += raw[i];
    } else {
      out += c.toString(16).toUpperCase();
    }
  }
  return out || 'DOC-0001';
}

/**
 * Encodes a string into Code128 Subset B bar segments (`[moduleOffset, moduleWidth][]`) with exact modulo-103 checksum.
 */
export function encodeCode128Bars(rawValue: string): { bars: Array<{ x: number; w: number }>; totalModules: number } {
  const clean = sanitizeAsciiCode128Payload(rawValue);
  const codes: number[] = [104]; // Start Code B
  let checksum = 104;
  for (let i = 0; i < clean.length; i++) {
    const val = clean.charCodeAt(i) - 32;
    codes.push(val);
    checksum += val * (i + 1);
  }
  codes.push(checksum % 103);
  codes.push(106); // Stop pattern

  const bars: Array<{ x: number; w: number }> = [];
  let cursor = 10; // Quiet zone (10 modules)
  for (const code of codes) {
    const pat = CODE128_PATTERNS[code] ?? CODE128_PATTERNS[0];
    for (let j = 0; j < pat.length; j++) {
      const w = Number(pat[j]);
      if (j % 2 === 0) {
        bars.push({ x: cursor, w });
      }
      cursor += w;
    }
  }
  cursor += 10; // Trailing quiet zone
  return { bars, totalModules: cursor };
}

export function buildCode128BarcodeSvg(
  value: string,
  options?: { width?: number; height?: number; label?: string }
): string {
  const payload = value.trim() || 'DOC-0001';
  const { bars, totalModules } = encodeCode128Bars(payload);
  const svgW = options?.width ?? Math.max(150, Math.round(totalModules * 1.35));
  const svgH = options?.height ?? 56;
  const caption = options?.label ?? payload;
  const barH = caption ? svgH - 18 : svgH - 8;

  const rects = bars
    .map((b) => `<rect x="${b.x}" y="4" width="${b.w}" height="${barH}"/>`)
    .join('');
  const textXml = caption
    ? `<text x="${totalModules / 2}" y="${svgH - 4}" text-anchor="middle" font-family="monospace,Arial,sans-serif" font-size="9.5" fill="#0f172a">${escapeSvgXml(caption.slice(0, 36))}</text>`
    : '';

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${totalModules} ${svgH}" data-block-kind="barcode">
  <rect x="0" y="0" width="${totalModules}" height="${svgH}" fill="#ffffff"/>
  <g fill="#0f172a">${rects}</g>
  ${textXml}
</svg>`;
}

// ---- ISO/IEC 18004 QR Code (Versions 1..4 Byte Mode, ECC Level L, GF(256) 0x11d) ----

interface IQrVersionSpec {
  version: number;
  size: number;
  dataCodewords: number;
  ecCodewords: number;
  alignmentCenters: number[];
}

const QR_LEVEL_L_SPECS: readonly IQrVersionSpec[] = [
  { version: 1, size: 21, dataCodewords: 19, ecCodewords: 7, alignmentCenters: [] },
  { version: 2, size: 25, dataCodewords: 34, ecCodewords: 10, alignmentCenters: [6, 18] },
  { version: 3, size: 29, dataCodewords: 55, ecCodewords: 15, alignmentCenters: [6, 22] },
  { version: 4, size: 33, dataCodewords: 80, ecCodewords: 20, alignmentCenters: [6, 26] },
];

const GF_EXP = new Uint8Array(512);
const GF_LOG = new Uint8Array(256);
(() => {
  let x = 1;
  for (let i = 0; i < 255; i++) {
    GF_EXP[i] = x;
    GF_LOG[x] = i;
    x <<= 1;
    if (x & 0x100) x ^= 0x11d;
  }
  for (let i = 255; i < 512; i++) {
    GF_EXP[i] = GF_EXP[i - 255];
  }
})();

function gfMul(a: number, b: number): number {
  if (a === 0 || b === 0) return 0;
  return GF_EXP[GF_LOG[a] + GF_LOG[b]];
}

function computeReedSolomonEcBytes(data: Uint8Array, ecLen: number): Uint8Array {
  let gen = new Uint8Array([1]);
  for (let i = 0; i < ecLen; i++) {
    const next = new Uint8Array(gen.length + 1);
    const root = GF_EXP[i];
    for (let j = 0; j < gen.length; j++) {
      next[j] ^= gen[j];
      next[j + 1] ^= gfMul(gen[j], root);
    }
    gen = next;
  }

  const rem = new Uint8Array(ecLen);
  for (let i = 0; i < data.length; i++) {
    const factor = data[i] ^ rem[0];
    rem.copyWithin(0, 1);
    rem[ecLen - 1] = 0;
    if (factor !== 0) {
      for (let j = 0; j < ecLen; j++) {
        rem[j] ^= gfMul(gen[j + 1], factor);
      }
    }
  }
  return rem;
}

/**
 * Generates an ISO/IEC 18004 boolean QR module matrix for `payload` (UTF-8 Byte mode, ECC Level L, Mask 0).
 */
export function buildQrMatrix(payload: string): boolean[][] {
  const rawBytes = new TextEncoder().encode(payload || 'https://yudao.iocoder.cn');
  const fittedBytes = rawBytes.length <= 78 ? rawBytes : rawBytes.subarray(0, 78);
  const spec =
    QR_LEVEL_L_SPECS.find((s) => fittedBytes.length + 2 <= s.dataCodewords) ??
    QR_LEVEL_L_SPECS[QR_LEVEL_L_SPECS.length - 1];

  const bits: number[] = [];
  const pushBits = (val: number, len: number) => {
    for (let i = len - 1; i >= 0; i--) {
      bits.push((val >>> i) & 1);
    }
  };

  pushBits(0b0100, 4); // Byte mode indicator
  pushBits(fittedBytes.length, 8); // 8-bit character count for V1..V9
  for (let i = 0; i < fittedBytes.length; i++) {
    pushBits(fittedBytes[i], 8);
  }

  const maxDataBits = spec.dataCodewords * 8;
  const terminator = Math.min(4, maxDataBits - bits.length);
  pushBits(0, terminator);
  while (bits.length % 8 !== 0) bits.push(0);

  const dataCodewords = new Uint8Array(spec.dataCodewords);
  const byteCount = Math.min(spec.dataCodewords, bits.length >>> 3);
  for (let i = 0; i < byteCount; i++) {
    let b = 0;
    for (let k = 0; k < 8; k++) {
      b = (b << 1) | bits[i * 8 + k];
    }
    dataCodewords[i] = b;
  }
  const padBytes = [0xec, 0x11];
  for (let i = byteCount; i < spec.dataCodewords; i++) {
    dataCodewords[i] = padBytes[(i - byteCount) & 1];
  }

  const ecBytes = computeReedSolomonEcBytes(dataCodewords, spec.ecCodewords);
  const allCodewords = new Uint8Array(dataCodewords.length + ecBytes.length);
  allCodewords.set(dataCodewords, 0);
  allCodewords.set(ecBytes, dataCodewords.length);

  const n = spec.size;
  const modules: boolean[][] = Array.from({ length: n }, () => Array<boolean>(n).fill(false));
  const reserved: boolean[][] = Array.from({ length: n }, () => Array<boolean>(n).fill(false));

  const setFunctionModule = (r: number, c: number, dark: boolean) => {
    if (r < 0 || r >= n || c < 0 || c >= n) return;
    modules[r][c] = dark;
    reserved[r][c] = true;
  };

  const placeFinder = (top: number, left: number) => {
    for (let dr = -1; dr <= 7; dr++) {
      for (let dc = -1; dc <= 7; dc++) {
        const inOuter = dr >= 0 && dr <= 6 && dc >= 0 && dc <= 6;
        const onRing = dr === 0 || dr === 6 || dc === 0 || dc === 6;
        const inCore = dr >= 2 && dr <= 4 && dc >= 2 && dc <= 4;
        setFunctionModule(top + dr, left + dc, inOuter && (onRing || inCore));
      }
    }
  };

  placeFinder(0, 0);
  placeFinder(0, n - 7);
  placeFinder(n - 7, 0);

  // Timing patterns
  for (let i = 8; i < n - 8; i++) {
    setFunctionModule(6, i, i % 2 === 0);
    setFunctionModule(i, 6, i % 2 === 0);
  }

  // Alignment patterns (V2+)
  if (spec.alignmentCenters.length > 0) {
    for (const ar of spec.alignmentCenters) {
      for (const ac of spec.alignmentCenters) {
        if ((ar === 6 && ac === 6) || (ar === 6 && ac === n - 7) || (ar === n - 7 && ac === 6)) {
          continue;
        }
        for (let dr = -2; dr <= 2; dr++) {
          for (let dc = -2; dc <= 2; dc++) {
            const dark = Math.max(Math.abs(dr), Math.abs(dc)) !== 1;
            setFunctionModule(ar + dr, ac + dc, dark);
          }
        }
      }
    }
  }

  // Dark module + reserve format info slots
  setFunctionModule(4 * spec.version + 9, 8, true);
  for (let i = 0; i <= 8; i++) {
    if (!reserved[8][i]) reserved[8][i] = true;
    if (!reserved[i][8]) reserved[i][8] = true;
  }
  for (let i = 0; i < 8; i++) {
    reserved[8][n - 1 - i] = true;
    reserved[n - 1 - i][8] = true;
  }

  // Place data + EC bits in upward/downward 2-column zigzag with Mask 0 (`(r + c) % 2 === 0`)
  let bitIdx = 0;
  const totalBits = allCodewords.length * 8;
  let upward = true;
  for (let rightCol = n - 1; rightCol >= 1; rightCol -= 2) {
    if (rightCol === 6) rightCol = 5;
    for (let step = 0; step < n; step++) {
      const r = upward ? n - 1 - step : step;
      for (let dc = 0; dc < 2; dc++) {
        const c = rightCol - dc;
        if (reserved[r][c]) continue;
        let dark = false;
        if (bitIdx < totalBits) {
          dark = ((allCodewords[bitIdx >>> 3] >>> (7 - (bitIdx & 7))) & 1) === 1;
          bitIdx++;
        }
        if ((r + c) % 2 === 0) dark = !dark;
        modules[r][c] = dark;
      }
    }
    upward = !upward;
  }

  // Format information for ECC Level L (`01`) + Mask 0 (`000`) => 15-bit BCH masked with 0x5412 = 0x77c4
  const formatBits = 0x77c4;
  for (let i = 0; i <= 5; i++) modules[8][i] = ((formatBits >>> i) & 1) === 1;
  modules[8][7] = ((formatBits >>> 6) & 1) === 1;
  modules[8][8] = ((formatBits >>> 7) & 1) === 1;
  modules[7][8] = ((formatBits >>> 8) & 1) === 1;
  for (let i = 9; i < 15; i++) modules[14 - i][8] = ((formatBits >>> i) & 1) === 1;

  for (let i = 0; i < 8; i++) modules[8][n - 1 - i] = ((formatBits >>> i) & 1) === 1;
  for (let i = 8; i < 15; i++) modules[n - 15 + i][8] = ((formatBits >>> i) & 1) === 1;

  return modules;
}

export function buildQrCodeSvg(
  value: string,
  options?: { size?: number; label?: string }
): string {
  const matrix = buildQrMatrix(value);
  const n = matrix.length;
  const quiet = 2;
  const grid = n + quiet * 2;
  const pxSize = options?.size ?? 84;
  const labelH = options?.label ? 12 : 0;

  let pathD = '';
  for (let r = 0; r < n; r++) {
    for (let c = 0; c < n; c++) {
      if (matrix[r][c]) {
        pathD += `M${c + quiet},${r + quiet}h1v1h-1z`;
      }
    }
  }

  const labelXml = options?.label
    ? `<text x="${grid / 2}" y="${grid + 3.2}" text-anchor="middle" font-family="Arial,sans-serif" font-size="2.6" fill="#334155">${escapeSvgXml(options.label.slice(0, 18))}</text>`
    : '';
  const viewH = options?.label ? grid + 4.5 : grid;

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${pxSize}" height="${pxSize + labelH}" viewBox="0 0 ${grid} ${viewH}" shape-rendering="crispEdges" data-block-kind="qrcode">
  <rect x="0" y="0" width="${grid}" height="${viewH}" fill="#ffffff"/>
  <path d="${pathD}" fill="#0f172a"/>
  ${labelXml}
</svg>`;
}

function lookupNestedDatasetValue(data: Record<string, unknown> | undefined, rawExpr?: string): string | undefined {
  if (!data || !rawExpr) return undefined;
  const cleaned = rawExpr
    .trim()
    .replace(/^(?:\$|#)\{([\s\S]+)\}$/, '$1')
    .trim();
  if (!cleaned) return undefined;
  if (Object.prototype.hasOwnProperty.call(data, cleaned) && data[cleaned] != null) {
    return String(data[cleaned]);
  }
  const parts = cleaned.replace(/\[(\d+)\]/g, '.$1').split('.').filter(Boolean);
  let cur: unknown = data;
  for (const k of parts) {
    if (cur == null || typeof cur !== 'object') return undefined;
    cur = (cur as Record<string, unknown>)[k];
  }
  return cur != null && typeof cur !== 'object' ? String(cur) : undefined;
}

export function resolveBarcodeBlockPayload(
  spec: IDocBarcodeBlockSpec,
  data?: Record<string, unknown>
): string {
  const fromData = lookupNestedDatasetValue(data, spec.bindingPath);
  if (fromData !== undefined && fromData.trim() !== '') {
    return fromData.trim();
  }
  if (spec.value && spec.value.trim() !== '') {
    return spec.value.trim();
  }
  if (spec.bindingPath?.trim()) {
    return spec.bindingPath.trim();
  }
  return 'DOC-2026-0001';
}

export function buildQrOrBarcodeSvg(
  spec: IDocBarcodeBlockSpec,
  data?: Record<string, unknown>
): string {
  const payload = resolveBarcodeBlockPayload(spec, data);
  if (spec.kind === 'barcode') {
    return buildCode128BarcodeSvg(payload, {
      width: spec.widthPt ? Math.round(spec.widthPt * 1.33) : undefined,
      height: spec.heightPt ? Math.round(spec.heightPt * 1.33) : undefined,
      label: spec.label ?? payload,
    });
  }
  return buildQrCodeSvg(payload, {
    size: spec.widthPt ? Math.round(spec.widthPt * 1.33) : 84,
    label: spec.label,
  });
}

export function buildQrOrBarcodeDataUri(
  spec: IDocBarcodeBlockSpec,
  data?: Record<string, unknown>
): string {
  return encodeUtf8Base64DataUri('image/svg+xml', buildQrOrBarcodeSvg(spec, data));
}

// ============================================================================
// Syntax-Styled Code Block & Inline Drawing Document Body Helpers
// ============================================================================

const CODE_KEYWORDS = new Set([
  // TypeScript / JavaScript
  'const', 'let', 'var', 'function', 'return', 'if', 'else', 'for', 'while', 'do', 'switch', 'case',
  'break', 'continue', 'async', 'await', 'import', 'from', 'export', 'default', 'interface',
  'type', 'class', 'extends', 'implements', 'new', 'try', 'catch', 'finally', 'throw', 'true',
  'false', 'null', 'undefined', 'readonly', 'keyof', 'typeof', 'instanceof', 'in', 'of', 'as', 'enum',
  // Java
  'public', 'private', 'protected', 'static', 'final', 'void', 'int', 'long', 'double', 'float',
  'boolean', 'char', 'byte', 'short', 'package', 'abstract', 'synchronized', 'volatile', 'throws',
  'super', 'this', 'String', 'List', 'Map', 'Set',
  // Python
  'def', 'elif', 'None', 'True', 'False', 'lambda', 'yield', 'with', 'pass', 'raise', 'except',
  'global', 'nonlocal', 'assert', 'del', 'and', 'or', 'not', 'is', 'self',
  // SQL
  'SELECT', 'FROM', 'WHERE', 'JOIN', 'LEFT', 'RIGHT', 'FULL', 'INNER', 'OUTER', 'ON', 'GROUP',
  'BY', 'ORDER', 'HAVING', 'INSERT', 'INTO', 'VALUES', 'UPDATE', 'SET', 'DELETE', 'CREATE',
  'TABLE', 'ALTER', 'DROP', 'INDEX', 'DISTINCT', 'UNION', 'ALL', 'AND', 'OR', 'AS', 'LIMIT',
  'OFFSET', 'COUNT', 'SUM', 'AVG', 'MIN', 'MAX', 'CASE', 'WHEN', 'THEN', 'END', 'NULL', 'LIKE',
  // Go
  'func', 'defer', 'go', 'chan', 'select', 'struct', 'map', 'range', 'fallthrough', 'var', 'type',
  'nil', 'iota', 'make', 'len', 'cap', 'append', 'error', 'string', 'int64', 'uint64', 'bool',
  // Rust
  'fn', 'mut', 'pub', 'impl', 'trait', 'match', 'use', 'mod', 'crate', 'super', 'where', 'move',
  'ref', 'loop', 'unsafe', 'extern', 'dyn', 'Some', 'Ok', 'Err', 'Option', 'Result', 'Vec', 'usize', 'i32', 'u32', 'f64',
  // Bash
  'echo', 'fi', 'then', 'done', 'esac', 'local', 'readonly', 'unset', 'shift', 'exit', 'source',
  // CSS / JSON
  'important', 'media', 'keyframes', 'display', 'flex', 'grid', 'color', 'background', 'border', 'margin', 'padding',
]);

export interface ICodeSyntaxToken {
  text: string;
  color: string;
  bold?: boolean;
  italic?: boolean;
  kind?: 'keyword' | 'string' | 'comment' | 'number' | 'tag' | 'plain';
}

/**
 * Lightweight zero-dependency syntax tokenizer for inline code blocks
 * (`TypeScript`, `JavaScript`, `Python`, `Java`, `SQL`, `JSON`, `HTML/CSS`, `Bash`, `Go`, `Rust`).
 */
export function tokenizeCodeLineForHighlight(line: string, language?: string): ICodeSyntaxToken[] {
  if (!line) return [];
  const lang = (language || '').trim().toLowerCase();
  const isMarkup = lang === 'html' || lang === 'html/css' || lang === 'xml';
  const isCss = lang === 'css' || lang === 'html/css';
  const tokens: ICodeSyntaxToken[] = [];
  let i = 0;

  while (i < line.length) {
    // HTML `<!-- ... -->` or CSS/JS `/* ... */` inline block comments
    if (line.slice(i, i + 4) === '<!--') {
      const closeIdx = line.indexOf('-->', i + 4);
      const end = closeIdx >= 0 ? closeIdx + 3 : line.length;
      tokens.push({ text: line.slice(i, end), color: '#64748b', italic: true, kind: 'comment' });
      i = end;
      continue;
    }
    if (line.slice(i, i + 2) === '/*') {
      const closeIdx = line.indexOf('*/', i + 2);
      const end = closeIdx >= 0 ? closeIdx + 2 : line.length;
      tokens.push({ text: line.slice(i, end), color: '#64748b', italic: true, kind: 'comment' });
      i = end;
      continue;
    }

    // Line comments (`//`, `--`, `#`) — avoid treating CSS hex colors `#2C53F1` as comments
    if (
      line.slice(i, i + 2) === '//' ||
      (!isMarkup && !isCss && line.slice(i, i + 2) === '--') ||
      (!isCss && line[i] === '#' && (i === 0 || /\s/.test(line[i - 1])) && !/^#[0-9a-fA-F]{3,8}\b/.test(line.slice(i)))
    ) {
      tokens.push({ text: line.slice(i), color: '#64748b', italic: true, kind: 'comment' });
      break;
    }

    // HTML / XML tags `<div ...>` or `</div>`
    if (isMarkup && line[i] === '<' && /^<\/?[A-Za-z!]/.test(line.slice(i, i + 4))) {
      let end = i + 1;
      while (
        end < line.length &&
        (/[A-Za-z0-9_:!-]/.test(line[end]) || (end === i + 1 && line[end] === '/'))
      ) {
        end++;
      }
      tokens.push({ text: line.slice(i, end), color: '#2563eb', bold: true, kind: 'tag' });
      i = end;
      continue;
    }

    // String literals
    if (line[i] === '"' || line[i] === "'" || line[i] === '`') {
      const quote = line[i];
      let end = i + 1;
      while (end < line.length) {
        if (line[end] === '\\') {
          end += 2;
          continue;
        }
        if (line[end] === quote) {
          end++;
          break;
        }
        end++;
      }
      tokens.push({ text: line.slice(i, end), color: '#059669', kind: 'string' });
      i = end;
      continue;
    }

    // Numbers (or CSS hex literals `#2C53F1`)
    if (isCss && line[i] === '#' && /^#[0-9a-fA-F]{3,8}\b/.test(line.slice(i))) {
      const m = line.slice(i).match(/^#[0-9a-fA-F]{3,8}\b/)!;
      tokens.push({ text: m[0], color: '#d97706', kind: 'number' });
      i += m[0].length;
      continue;
    }
    if (/[0-9]/.test(line[i]) && (i === 0 || !/[A-Za-z_$]/.test(line[i - 1]))) {
      let end = i + 1;
      while (end < line.length && /[0-9._xXa-fA-F%]/.test(line[end])) end++;
      tokens.push({ text: line.slice(i, end), color: '#d97706', kind: 'number' });
      i = end;
      continue;
    }

    // Identifiers / Keywords / Annotations (`@Override`, `$VAR`)
    if (/[A-Za-z_$@]/.test(line[i])) {
      let end = i + 1;
      while (end < line.length && /[A-Za-z0-9_$-]/.test(line[end])) end++;
      const word = line.slice(i, end);
      if (
        word.startsWith('@') ||
        CODE_KEYWORDS.has(word) ||
        (lang === 'sql' && CODE_KEYWORDS.has(word.toUpperCase()))
      ) {
        tokens.push({ text: word, color: '#2563eb', bold: true, kind: 'keyword' });
      } else {
        tokens.push({ text: word, color: '#0f172a', kind: 'plain' });
      }
      i = end;
      continue;
    }

    // Punctuation & whitespace
    let end = i + 1;
    while (
      end < line.length &&
      !/[A-Za-z0-9_$@"'`#<]/.test(line[end]) &&
      line.slice(end, end + 2) !== '//' &&
      line.slice(end, end + 2) !== '/*' &&
      line.slice(end, end + 2) !== '--'
    ) {
      end++;
    }
    tokens.push({ text: line.slice(i, end), color: '#334155', kind: 'plain' });
    i = end;
  }

  return tokens;
}

function clampSafeBodyInsertOffset(body: IDocumentBody, rawOffset?: number): number {
  const maxOffset = Math.max(0, body.dataStream.length - 2);
  let insertAt =
    typeof rawOffset === 'number' ? Math.min(Math.max(0, rawOffset), maxOffset) : maxOffset;
  for (const existing of body.customRanges ?? []) {
    if (insertAt > existing.startIndex && insertAt <= existing.endIndex) {
      insertAt = Math.min(existing.endIndex + 1, maxOffset);
    }
  }
  return insertAt;
}

/**
 * Inserts a `\b` (`CUSTOM_BLOCK`) inline image drawing into `sourceSnapshot` at `rawOffset`,
 * keeping `paragraphs`, `sectionBreaks`, `tables`, `customBlocks`, `customRanges`, `textRuns`,
 * and `drawings` 100% synchronized.
 */
export function insertInlineDrawingIntoSnapshot(
  sourceSnapshot: IDocumentData,
  params: {
    offset?: number;
    blockId?: string;
    dataUri: string;
    widthPt: number;
    heightPt: number;
    title?: string;
  }
): {
  snapshot: IDocumentData;
  blockId: string;
  insertOffset: number;
  endOffset: number;
} {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const insertAt = clampSafeBodyInsertOffset(body, params.offset);
  const blockId = params.blockId || `doc_blk_${generateRandomId(6)}`;
  const unitId = nextSnapshot.id || 'doc-1';

  body.dataStream =
    body.dataStream.slice(0, insertAt) +
    DataStreamTreeTokenType.CUSTOM_BLOCK +
    body.dataStream.slice(insertAt);

  if (body.paragraphs) {
    body.paragraphs = body.paragraphs.map((p) => ({
      ...p,
      startIndex: p.startIndex >= insertAt ? p.startIndex + 1 : p.startIndex,
    }));
  }
  if (body.sectionBreaks) {
    body.sectionBreaks = body.sectionBreaks.map((s) => ({
      ...s,
      startIndex: s.startIndex >= insertAt ? s.startIndex + 1 : s.startIndex,
    }));
  }
  if (body.tables) {
    body.tables = body.tables.map((t) => ({
      ...t,
      startIndex: t.startIndex >= insertAt ? t.startIndex + 1 : t.startIndex,
      endIndex: t.endIndex > insertAt ? t.endIndex + 1 : t.endIndex,
    }));
  }
  if (body.customRanges) {
    body.customRanges = body.customRanges.map((r) => {
      if (r.startIndex >= insertAt) {
        return { ...r, startIndex: r.startIndex + 1, endIndex: r.endIndex + 1 };
      }
      if (insertAt > r.startIndex && insertAt <= r.endIndex) {
        return { ...r, endIndex: r.endIndex + 1 };
      }
      return r;
    });
  }
  if (body.textRuns) {
    const shifted: ITextRun[] = [];
    for (const run of body.textRuns) {
      if (run.ed <= insertAt) {
        shifted.push(run);
      } else if (run.st >= insertAt) {
        shifted.push({ ...run, st: run.st + 1, ed: run.ed + 1 });
      } else {
        shifted.push({ ...run, ed: run.ed + 1 });
      }
    }
    body.textRuns = shifted;
  }

  const shiftedBlocks = (body.customBlocks ?? []).map((b) => ({
    ...b,
    blockType: b.blockType ?? 0,
    startIndex: b.startIndex >= insertAt ? b.startIndex + 1 : b.startIndex,
  }));
  shiftedBlocks.push({ startIndex: insertAt, blockId, blockType: 0 });
  shiftedBlocks.sort((a, b) => a.startIndex - b.startIndex);
  body.customBlocks = shiftedBlocks;

  const drawings = { ...((nextSnapshot.drawings as Record<string, any>) ?? {}) };
  drawings[blockId] = {
    unitId,
    subUnitId: unitId,
    drawingId: blockId,
    drawingType: 0,
    layoutType: 0,
    behindDoc: 0,
    wrapText: 0,
    distT: 0,
    distB: 0,
    distL: 0,
    distR: 0,
    imageSourceType: 'BASE64',
    title: params.title ?? '',
    description: '',
    source: params.dataUri,
    transform: {
      width: params.widthPt,
      height: params.heightPt,
      left: 0,
      top: 0,
      angle: 0,
    },
    docTransform: {
      size: { width: params.widthPt, height: params.heightPt },
      positionH: { relativeFrom: 0, posOffset: 0 },
      positionV: { relativeFrom: 0, posOffset: 0 },
      angle: 0,
    },
  };
  nextSnapshot.drawings = drawings;
  const order = [...(nextSnapshot.drawingsOrder ?? [])];
  if (!order.includes(blockId)) {
    order.push(blockId);
  }
  nextSnapshot.drawingsOrder = order;
  normalizeDocDrawingsAndPluginResource(nextSnapshot);

  return {
    snapshot: nextSnapshot,
    blockId,
    insertOffset: insertAt,
    endOffset: insertAt + 1,
  };
}

/**
 * Inserts a syntax-styled monospace code block (with light slate background `#f1f5f9`, border metadata,
 * and language header tag) into `sourceSnapshot` at `rawOffset`.
 */
export function insertSyntaxCodeBlockIntoSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocCodeBlockSpec,
  rawOffset?: number
): {
  snapshot: IDocumentData;
  entry: IDocEmbeddedCodeBlockEntry;
  endOffset: number;
} {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const insertAt = clampSafeBodyInsertOffset(body, rawOffset);

  const lang = (spec.language || 'ts').trim().toLowerCase();
  const normalizedCode = (spec.code ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const codeLines = normalizedCode.split('\n');
  const headerLine = `// [${lang.toUpperCase()}]`;
  const allLines = [headerLine, ...codeLines];

  // Join lines with `\r` so each code line becomes a genuine Univer paragraph with monospace runs
  const insertedStream = allLines.join(DataStreamTreeTokenType.PARAGRAPH);
  const delta = insertedStream.length;

  body.dataStream =
    body.dataStream.slice(0, insertAt) + insertedStream + body.dataStream.slice(insertAt);

  // Build new `IParagraph` entries for each internal `\r` inserted
  const newParas: IParagraph[] = [];
  const newRuns: ITextRun[] = [];
  let lineCursor = insertAt;

  allLines.forEach((lineText, idx) => {
    const lineStart = lineCursor;
    const lineEnd = lineStart + lineText.length;

    if (idx === 0) {
      if (lineEnd > lineStart) {
        newRuns.push({
          st: lineStart,
          ed: lineEnd,
          ts: {
            ff: 'Consolas',
            fs: 9,
            bl: 1,
            cl: { rgb: '#475569' },
            bg: { rgb: '#e2e8f0' },
          },
        });
      }
    } else if (lineEnd > lineStart) {
      const syntaxTokens = tokenizeCodeLineForHighlight(lineText, lang);
      let tokPos = lineStart;
      for (const tok of syntaxTokens) {
        const tokEnd = tokPos + tok.text.length;
        if (tokEnd > tokPos) {
          newRuns.push({
            st: tokPos,
            ed: tokEnd,
            ts: {
              ff: 'Consolas',
              fs: 9.5,
              bl: tok.bold ? 1 : 0,
              it: tok.italic ? 1 : 0,
              cl: { rgb: tok.color },
              bg: { rgb: '#f1f5f9' },
            },
          });
        }
        tokPos = tokEnd;
      }
    }

    if (idx < allLines.length - 1) {
      newParas.push({
        startIndex: lineEnd,
        paragraphId: `p_code_${generateRandomId(6)}`,
        paragraphStyle: {
          spaceAbove: { v: idx === 0 ? 4 : 0 },
          spaceBelow: { v: 0 },
        } as any,
      });
      lineCursor = lineEnd + 1;
    } else {
      lineCursor = lineEnd;
    }
  });

  // Shift existing paragraphs, sectionBreaks, customBlocks, tables, customRanges, textRuns
  body.paragraphs = [
    ...(body.paragraphs ?? []).filter((p) => p.startIndex < insertAt),
    ...newParas,
    ...(body.paragraphs ?? [])
      .filter((p) => p.startIndex >= insertAt)
      .map((p) => ({ ...p, startIndex: p.startIndex + delta })),
  ].sort((a, b) => a.startIndex - b.startIndex);

  if (body.sectionBreaks) {
    body.sectionBreaks = body.sectionBreaks.map((s) => ({
      ...s,
      startIndex: s.startIndex >= insertAt ? s.startIndex + delta : s.startIndex,
    }));
  }
  if (body.customBlocks) {
    body.customBlocks = body.customBlocks.map((b) => ({
      ...b,
      startIndex: b.startIndex >= insertAt ? b.startIndex + delta : b.startIndex,
    }));
  }
  if (body.tables) {
    body.tables = body.tables.map((t) => ({
      ...t,
      startIndex: t.startIndex >= insertAt ? t.startIndex + delta : t.startIndex,
      endIndex: t.endIndex > insertAt ? t.endIndex + delta : t.endIndex,
    }));
  }
  if (body.customRanges) {
    body.customRanges = body.customRanges.map((r) => {
      if (r.startIndex >= insertAt) {
        return { ...r, startIndex: r.startIndex + delta, endIndex: r.endIndex + delta };
      }
      if (insertAt > r.startIndex && insertAt <= r.endIndex) {
        return { ...r, endIndex: r.endIndex + delta };
      }
      return r;
    });
  }

  const shiftedRuns: ITextRun[] = [];
  for (const run of body.textRuns ?? []) {
    if (run.ed <= insertAt) {
      shiftedRuns.push(run);
    } else if (run.st >= insertAt) {
      shiftedRuns.push({ ...run, st: run.st + delta, ed: run.ed + delta });
    } else {
      shiftedRuns.push({ ...run, ed: insertAt });
      shiftedRuns.push({ ...run, st: insertAt + delta, ed: run.ed + delta });
    }
  }
  shiftedRuns.push(...newRuns);
  shiftedRuns.sort((a, b) => a.st - b.st || a.ed - b.ed);
  body.textRuns = shiftedRuns.filter((r) => r.ed > r.st);

  const entry: IDocEmbeddedCodeBlockEntry = {
    id: spec.id || `code_${generateRandomId(6)}`,
    language: lang,
    code: normalizedCode,
    startIndex: insertAt,
    endIndex: insertAt + delta,
  };

  return {
    snapshot: nextSnapshot,
    entry,
    endOffset: insertAt + delta,
  };
}

export type {
  IDocEmbeddedBarcodeEntry,
  IDocEmbeddedCodeBlockEntry,
  IDocEmbeddedMedicalFormulaEntry,
};
