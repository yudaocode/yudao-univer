import type { IBoardUnitData } from '../types/board-data';
import {
  computeBoardBounds,
  exportBoardToSvg,
  type IExportBoardSvgOptions,
} from './board-svg-exporter';

export interface IExportBoardRasterOptions extends IExportBoardSvgOptions {}

function encodeUtf8ToBase64(str: string): string {
  const bytes = new TextEncoder().encode(str);
  if (typeof btoa === 'function') {
    let binary = '';
    for (let i = 0; i < bytes.length; i += 1) {
      binary += String.fromCharCode(bytes[i]);
    }
    return btoa(binary);
  }
  const BufferCtor = (globalThis as unknown as { Buffer?: { from(b: Uint8Array): { toString(enc: string): string } } }).Buffer;
  if (BufferCtor) {
    return BufferCtor.from(bytes).toString('base64');
  }
  return '';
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

  const ctx = canvas.getContext('2d');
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
