import { Tools } from '@univerjs/core';
import {
  resolveElementWorldPosition,
  syncBoardSnapshotHierarchy,
} from '../presets/board-element-factories';
import {
  type IBoardUnitData,
  resolveStickyPalette,
} from '../types/board-data';
import type {
  IBoardScreenshotOptions,
  IBoardScreenshotResult,
} from '../types/board-pro-types';
import {
  computeBoardBounds,
  exportBoardToSvg,
  type IExportBoardSvgOptions,
} from './board-svg-exporter';

export interface IExportBoardRasterOptions extends IExportBoardSvgOptions {}

const BASE64_CHARS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

export function encodeBytesToBase64(bytes: Uint8Array): string {
  let out = '';
  const len = bytes.length;
  for (let i = 0; i < len; i += 3) {
    const b0 = bytes[i];
    const b1 = i + 1 < len ? bytes[i + 1] : 0;
    const b2 = i + 2 < len ? bytes[i + 2] : 0;
    const triplet = (b0 << 16) | (b1 << 8) | b2;
    out += BASE64_CHARS[(triplet >>> 18) & 0x3f];
    out += BASE64_CHARS[(triplet >>> 12) & 0x3f];
    out += i + 1 < len ? BASE64_CHARS[(triplet >>> 6) & 0x3f] : '=';
    out += i + 2 < len ? BASE64_CHARS[triplet & 0x3f] : '=';
  }
  return out;
}

function encodeUtf8ToBase64(str: string): string {
  return encodeBytesToBase64(new TextEncoder().encode(str));
}

const PNG_CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32Range(buf: Uint8Array, offset: number, length: number): number {
  let crc = 0xffffffff;
  const end = offset + length;
  for (let i = offset; i < end; i += 1) {
    crc = PNG_CRC32_TABLE[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function adler32(buf: Uint8Array): number {
  let s1 = 1;
  let s2 = 0;
  let i = 0;
  const len = buf.length;
  while (i < len) {
    const blockEnd = Math.min(len, i + 5552);
    while (i < blockEnd) {
      s1 += buf[i];
      s2 += s1;
      i += 1;
    }
    s1 %= 65521;
    s2 %= 65521;
  }
  return ((s2 << 16) | s1) >>> 0;
}

function parseHexToRgba(
  raw: string | undefined,
  fallback: [number, number, number, number]
): [number, number, number, number] {
  if (!raw || raw === 'transparent' || raw === 'none') {
    return fallback;
  }
  const clean = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) {
    return [
      parseInt(clean.slice(0, 2), 16),
      parseInt(clean.slice(2, 4), 16),
      parseInt(clean.slice(4, 6), 16),
      255,
    ];
  }
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return [
      parseInt(clean[0] + clean[0], 16),
      parseInt(clean[1] + clean[1], 16),
      parseInt(clean[2] + clean[2], 16),
      255,
    ];
  }
  return fallback;
}

export function encodeRgbaToPngBytes(
  width: number,
  height: number,
  rgba: Uint8Array
): Uint8Array {
  const w = Math.max(1, Math.floor(width));
  const h = Math.max(1, Math.floor(height));
  const rowStride = 1 + w * 4;
  const rawScanlines = new Uint8Array(h * rowStride);
  for (let y = 0; y < h; y += 1) {
    const dstOff = y * rowStride;
    rawScanlines[dstOff] = 0; // Filter type 0 (None)
    const srcOff = y * w * 4;
    rawScanlines.set(rgba.subarray(srcOff, srcOff + w * 4), dstOff + 1);
  }

  const maxBlock = 65535;
  const blockCount = Math.max(1, Math.ceil(rawScanlines.length / maxBlock));
  const zlibLen = 2 + blockCount * 5 + rawScanlines.length + 4;
  const zlibData = new Uint8Array(zlibLen);
  const zView = new DataView(zlibData.buffer);
  zlibData[0] = 0x78;
  zlibData[1] = 0x01;
  let zPos = 2;
  for (let b = 0; b < blockCount; b += 1) {
    const start = b * maxBlock;
    const end = Math.min(rawScanlines.length, start + maxBlock);
    const chunkLen = end - start;
    const isFinal = b === blockCount - 1 ? 1 : 0;
    zlibData[zPos] = isFinal;
    zView.setUint16(zPos + 1, chunkLen, true);
    zView.setUint16(zPos + 3, (~chunkLen) & 0xffff, true);
    zPos += 5;
    if (chunkLen > 0) {
      zlibData.set(rawScanlines.subarray(start, end), zPos);
      zPos += chunkLen;
    }
  }
  zView.setUint32(zPos, adler32(rawScanlines), false);

  // PNG file: 8-byte signature + IHDR (25B) + IDAT (12B + zlibLen) + IEND (12B)
  const totalLen = 8 + 25 + (12 + zlibLen) + 12;
  const png = new Uint8Array(totalLen);
  const view = new DataView(png.buffer);
  png.set([137, 80, 78, 71, 13, 10, 26, 10], 0);

  let pos = 8;
  const writeChunk = (typeAscii: string, data: Uint8Array) => {
    view.setUint32(pos, data.length, false);
    for (let i = 0; i < 4; i += 1) {
      png[pos + 4 + i] = typeAscii.charCodeAt(i);
    }
    if (data.length > 0) {
      png.set(data, pos + 8);
    }
    const crc = crc32Range(png, pos + 4, 4 + data.length);
    view.setUint32(pos + 8 + data.length, crc, false);
    pos += 12 + data.length;
  };

  const ihdr = new Uint8Array(13);
  const ihdrView = new DataView(ihdr.buffer);
  ihdrView.setUint32(0, w, false);
  ihdrView.setUint32(4, h, false);
  ihdr[8] = 8; // bit depth 8
  ihdr[9] = 6; // colorType 6 (RGBA)
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;
  writeChunk('IHDR', ihdr);
  writeChunk('IDAT', zlibData);
  writeChunk('IEND', new Uint8Array(0));

  return png;
}

export function encodeRgbaToPngDataUrl(
  width: number,
  height: number,
  rgba: Uint8Array
): string {
  return `data:image/png;base64,${encodeBytesToBase64(encodeRgbaToPngBytes(width, height, rgba))}`;
}

function rasterizeBoardFallbackPngDataUrl(
  snapshot: IBoardUnitData,
  bounds: { left: number; top: number; width: number; height: number },
  pixelWidth: number,
  pixelHeight: number,
  options?: IBoardScreenshotOptions
): string {
  const rgba = new Uint8Array(pixelWidth * pixelHeight * 4);
  const bgRgba: [number, number, number, number] =
    options?.includeBackground === false
      ? [0, 0, 0, 0]
      : parseHexToRgba(options?.backgroundColor ?? snapshot.backgroundColor ?? '#F8FAFC', [
          248, 250, 252, 255,
        ]);

  for (let i = 0; i < rgba.length; i += 4) {
    rgba[i] = bgRgba[0];
    rgba[i + 1] = bgRgba[1];
    rgba[i + 2] = bgRgba[2];
    rgba[i + 3] = bgRgba[3];
  }

  const scaleX = pixelWidth / Math.max(1, bounds.width);
  const scaleY = pixelHeight / Math.max(1, bounds.height);

  const fillRect = (
    wx: number,
    wy: number,
    ww: number,
    wh: number,
    fillColor: [number, number, number, number],
    borderColor?: [number, number, number, number]
  ) => {
    const x0 = Math.max(0, Math.min(pixelWidth, Math.floor((wx - bounds.left) * scaleX)));
    const y0 = Math.max(0, Math.min(pixelHeight, Math.floor((wy - bounds.top) * scaleY)));
    const x1 = Math.max(0, Math.min(pixelWidth, Math.ceil((wx + ww - bounds.left) * scaleX)));
    const y1 = Math.max(0, Math.min(pixelHeight, Math.ceil((wy + wh - bounds.top) * scaleY)));
    if (x1 <= x0 || y1 <= y0) return;

    for (let py = y0; py < y1; py += 1) {
      const isTopOrBot = py === y0 || py === y1 - 1;
      for (let px = x0; px < x1; px += 1) {
        const isBorder = borderColor && (isTopOrBot || px === x0 || px === x1 - 1);
        const c = isBorder ? borderColor : fillColor;
        if (c[3] === 0) continue;
        const idx = (py * pixelWidth + px) * 4;
        rgba[idx] = c[0];
        rgba[idx + 1] = c[1];
        rgba[idx + 2] = c[2];
        rgba[idx + 3] = c[3];
      }
    }
  };

  const filterIds =
    options?.elementIds && options.elementIds.length > 0 ? new Set(options.elementIds) : null;
  const order = snapshot.elementOrder.length
    ? snapshot.elementOrder
    : Object.keys(snapshot.elements);

  for (const id of order) {
    if (filterIds && !filterIds.has(id)) continue;
    const el = snapshot.elements[id];
    if (!el || el.hidden || el.type === 'connector' || el.type === 'ink') continue;
    const world = resolveElementWorldPosition(el, snapshot.elements);
    let fillHex: string | undefined = '#FFFFFF';
    let strokeHex: string | undefined = '#CBD5E1';
    if (el.type === 'sticky') {
      const pal = resolveStickyPalette(el.color);
      fillHex = pal.fill;
      strokeHex = pal.border;
    } else if (el.type === 'shape') {
      fillHex = el.fill;
      strokeHex = el.stroke;
    } else if (el.type === 'container') {
      fillHex = el.containerData?.shapeData?.fill?.color ?? el.backgroundColor;
      strokeHex = el.containerData?.shapeData?.stroke?.color ?? el.borderColor;
    } else if (el.type === 'frame' || el.type === 'swimlane') {
      fillHex = el.backgroundColor;
      strokeHex = el.borderColor;
    }
    fillRect(
      world.x,
      world.y,
      el.width,
      el.height,
      parseHexToRgba(fillHex, [255, 255, 255, 255]),
      parseHexToRgba(strokeHex, [148, 163, 184, 255])
    );
  }

  return encodeRgbaToPngDataUrl(pixelWidth, pixelHeight, rgba);
}

/**
 * Captures the requested world `bounds` at `scale` into `{ dataUrl: 'data:image/png;base64,...', width, height, bounds }`.
 * Uses `HTMLCanvasElement` rasterization when running in a browser with 2D canvas support,
 * and falls back cleanly to a pure-TS valid RGBA PNG encoder in headless/SSR environments.
 */
export async function captureBoardScreenshot(
  rawSnapshot: IBoardUnitData,
  options?: IBoardScreenshotOptions,
  customSvgScene?: string
): Promise<IBoardScreenshotResult> {
  const snapshot = syncBoardSnapshotHierarchy(Tools.deepClone(rawSnapshot));
  const pad = options?.padding ?? 24;
  let left: number;
  let top: number;
  let width: number;
  let height: number;

  if (options?.bounds && options.bounds.width > 0 && options.bounds.height > 0) {
    left = options.bounds.left ?? options.bounds.x ?? 0;
    top = options.bounds.top ?? options.bounds.y ?? 0;
    width = Math.max(1, options.bounds.width);
    height = Math.max(1, options.bounds.height);
  } else if (options?.elementIds && options.elementIds.length > 0) {
    const matched = options.elementIds
      .map((id) => snapshot.elements[id])
      .filter((el): el is NonNullable<typeof el> => Boolean(el && !el.hidden));
    if (matched.length > 0) {
      let minX = Infinity;
      let minY = Infinity;
      let maxX = -Infinity;
      let maxY = -Infinity;
      for (const el of matched) {
        const wPos = resolveElementWorldPosition(el, snapshot.elements);
        minX = Math.min(minX, wPos.x);
        minY = Math.min(minY, wPos.y);
        maxX = Math.max(maxX, wPos.x + el.width);
        maxY = Math.max(maxY, wPos.y + el.height);
      }
      left = minX - pad;
      top = minY - pad;
      width = Math.max(1, maxX - minX + pad * 2);
      height = Math.max(1, maxY - minY + pad * 2);
    } else {
      const b = computeBoardBounds(snapshot, options?.frameId, pad);
      left = b.x;
      top = b.y;
      width = b.width;
      height = b.height;
    }
  } else {
    const b = computeBoardBounds(snapshot, options?.frameId, pad);
    left = b.x;
    top = b.y;
    width = b.width;
    height = b.height;
  }

  const safeScale = Math.max(0.25, Math.min(4, options?.scale ?? 1));
  const pixelWidth = Math.max(1, Math.min(2048, Math.round(width * safeScale)));
  const pixelHeight = Math.max(1, Math.min(2048, Math.round(height * safeScale)));
  const resolvedBounds = {
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
  };

  if (typeof document !== 'undefined' && typeof Image !== 'undefined') {
    try {
      const canvas = document.createElement('canvas');
      canvas.width = pixelWidth;
      canvas.height = pixelHeight;
      const ctx = typeof canvas.getContext === 'function' ? canvas.getContext('2d') : null;
      if (ctx) {
        const baseSvg =
          customSvgScene ??
          exportBoardToSvg(snapshot, {
            frameId: options?.frameId,
            elementIds: options?.elementIds ? [...options.elementIds] : undefined,
            includeBackground: options?.includeBackground ?? true,
            includeGrid: options?.includeGrid ?? false,
            backgroundColorOverride: options?.backgroundColor,
          });
        const croppedSvg = baseSvg
          .replace(/\bviewBox="[^"]*"/, `viewBox="${left} ${top} ${width} ${height}"`)
          .replace(/\bwidth="[^"]*"/, `width="${pixelWidth}"`)
          .replace(/\bheight="[^"]*"/, `height="${pixelHeight}"`);
        const svgDataUrl = `data:image/svg+xml;base64,${encodeUtf8ToBase64(croppedSvg)}`;

        const dataUrl = await new Promise<string>((resolve, reject) => {
          const img = new Image();
          img.onload = () => {
            try {
              if (options?.includeBackground !== false) {
                ctx.fillStyle = options?.backgroundColor ?? snapshot.backgroundColor ?? '#F8FAFC';
                ctx.fillRect(0, 0, pixelWidth, pixelHeight);
              }
              ctx.drawImage(img, 0, 0, pixelWidth, pixelHeight);
              resolve(canvas.toDataURL('image/png'));
            } catch (err) {
              reject(err);
            }
          };
          img.onerror = () => reject(new Error('Image decode failed'));
          img.src = svgDataUrl;
        });

        if (typeof dataUrl === 'string' && dataUrl.startsWith('data:image/png;base64,')) {
          return {
            dataUrl,
            width: pixelWidth,
            height: pixelHeight,
            bounds: resolvedBounds,
          };
        }
      }
    } catch {
      // Fall through to pure-TS valid PNG encoder when running in jsdom / headless environment
    }
  }

  return {
    dataUrl: rasterizeBoardFallbackPngDataUrl(
      snapshot,
      resolvedBounds,
      pixelWidth,
      pixelHeight,
      options
    ),
    width: pixelWidth,
    height: pixelHeight,
    bounds: resolvedBounds,
  };
}

/**
 * Browser helper that renders `exportBoardToSvg` onto an HTML `<canvas>` and returns
 * a `data:image/png;base64,...` or `data:image/jpeg;base64,...` Data URL.
 * Gracefully returns a `data:image/svg+xml;base64,...` URL when invoked in headless Node without `<canvas>`.
 */
export async function exportBoardToRasterDataUrl(
  snapshot: IBoardUnitData,
  format: 'png' | 'jpeg' = 'png',
  scale = 2,
  options?: IExportBoardRasterOptions
): Promise<string> {
  const svg = exportBoardToSvg(snapshot, {
    includeBackground: options?.includeBackground ?? true,
    includeGrid: options?.includeGrid ?? true,
    ...options,
  });
  const svgDataUrl = `data:image/svg+xml;base64,${encodeUtf8ToBase64(svg)}`;

  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    return svgDataUrl;
  }

  const bounds = computeBoardBounds(snapshot, undefined, 40);
  const safeScale = Math.max(0.5, Math.min(4, scale));
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(bounds.width * safeScale);
  canvas.height = Math.round(bounds.height * safeScale);

  const ctx = typeof canvas.getContext === 'function' ? canvas.getContext('2d') : null;
  if (!ctx) {
    return svgDataUrl;
  }

  return await new Promise<string>((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      try {
        if (format === 'jpeg') {
          ctx.fillStyle = snapshot.backgroundColor || '#F8FAFC';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
        }
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
        resolve(canvas.toDataURL(mime, 0.92));
      } catch (err) {
        reject(err);
      }
    };
    img.onerror = () => reject(new Error('[UniverBoards] Failed to rasterize SVG onto canvas.'));
    img.src = svgDataUrl;
  });
}
