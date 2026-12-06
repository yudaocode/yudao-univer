import { renderSlidePageToSvg, svgToDataUri } from '../renderers/slide-vector-renderers';
import type { ISlidePage, ISlideUnitData } from '../types/slide-data';

export interface ISlideImageExportOptions {
  /** Output image format (`'png'` default, `'jpeg'`, or `'svg'`) */
  format?: 'png' | 'jpeg' | 'svg';
  /** High-DPI rasterization scale multiplier (default `2` for 2x crisp output) */
  scale?: number;
  /** JPEG compression quality in `[0, 1]` (default `0.92`) */
  quality?: number;
  /** Whether batch export includes slides marked `hidden: true` (default `false`) */
  includeHiddenSlides?: boolean;
}

export interface ISlideExportedImageItem {
  slideId: string;
  slideIndex: number;
  title: string;
  format: 'png' | 'jpeg' | 'svg';
  widthPx: number;
  heightPx: number;
  dataUrl: string;
}

function applyScaleToSvgDimensions(
  svgMarkup: string,
  widthPx: number,
  heightPx: number
): string {
  return svgMarkup
    .replace(/(<svg\b[^>]*?\swidth=")[^"]+(")/, `$1${widthPx}$2`)
    .replace(/(<svg\b[^>]*?\sheight=")[^"]+(")/, `$1${heightPx}$2`);
}

function rasterizeSvgInBrowserCanvas(
  svgDataUrl: string,
  widthPx: number,
  heightPx: number,
  format: 'png' | 'jpeg',
  quality: number
): Promise<string> {
  if (
    typeof document === 'undefined' ||
    typeof Image === 'undefined' ||
    typeof HTMLCanvasElement === 'undefined'
  ) {
    return Promise.resolve(svgDataUrl);
  }

  return new Promise<string>((resolve) => {
    try {
      const canvas = document.createElement('canvas');
      canvas.width = widthPx;
      canvas.height = heightPx;
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        resolve(svgDataUrl);
        return;
      }

      const img = new Image();
      img.onload = () => {
        try {
          if (format === 'jpeg') {
            ctx.fillStyle = '#ffffff';
            ctx.fillRect(0, 0, widthPx, heightPx);
          }
          ctx.drawImage(img, 0, 0, widthPx, heightPx);
          const mime = format === 'jpeg' ? 'image/jpeg' : 'image/png';
          const out =
            format === 'jpeg'
              ? canvas.toDataURL(mime, Math.max(0.1, Math.min(1, quality)))
              : canvas.toDataURL(mime);
          resolve(out && out.startsWith('data:') ? out : svgDataUrl);
        } catch {
          resolve(svgDataUrl);
        }
      };
      img.onerror = () => {
        resolve(svgDataUrl);
      };
      img.src = svgDataUrl;
    } catch {
      resolve(svgDataUrl);
    }
  });
}

/**
 * Exports a single slide page to a Data URL:
 * - In Browser environments, rasterizes high-DPI `image/png` or `image/jpeg` via HTML5 `<canvas>` (unless `format === 'svg'`);
 * - In headless Node / SSR environments without `<canvas>`, returns a crisp standalone `data:image/svg+xml;base64,...` Data URL cleanly.
 */
export async function exportSlidePageToDataUrl(
  snapshot: ISlideUnitData,
  slideId: string,
  options?: ISlideImageExportOptions
): Promise<string> {
  const slide = snapshot.slides[slideId];
  if (!slide) {
    throw new Error(`[UniverSlides] Slide "${slideId}" not found in presentation "${snapshot.id}".`);
  }

  const format = options?.format ?? 'png';
  const scale = Math.max(0.5, Math.min(8, options?.scale ?? 2));
  const quality = options?.quality ?? 0.92;
  const slideW = snapshot.slideSize.widthPt || 960;
  const slideH = snapshot.slideSize.heightPt || 540;
  const widthPx = Math.max(1, Math.round(slideW * scale));
  const heightPx = Math.max(1, Math.round(slideH * scale));

  const orderIdx = snapshot.slideOrder.indexOf(slideId);
  const slideNumber = orderIdx >= 0 ? orderIdx + 1 : 1;

  const rawSvg = renderSlidePageToSvg(slide, snapshot, slideNumber);
  const scaledSvg = applyScaleToSvgDimensions(rawSvg, widthPx, heightPx);
  const svgDataUrl = svgToDataUri(scaledSvg);

  if (format === 'svg') {
    return svgDataUrl;
  }

  return await rasterizeSvgInBrowserCanvas(svgDataUrl, widthPx, heightPx, format, quality);
}

/**
 * Batch-exports all visible (or all) slides in `snapshot.slideOrder` to image Data URLs.
 */
export async function exportAllSlidesToImages(
  snapshot: ISlideUnitData,
  options?: ISlideImageExportOptions
): Promise<ISlideExportedImageItem[]> {
  const format = options?.format ?? 'png';
  const scale = Math.max(0.5, Math.min(8, options?.scale ?? 2));
  const widthPx = Math.max(1, Math.round((snapshot.slideSize.widthPt || 960) * scale));
  const heightPx = Math.max(1, Math.round((snapshot.slideSize.heightPt || 540) * scale));

  const targetSlides = snapshot.slideOrder
    .map((id, idx) => ({ slide: snapshot.slides[id], idx }))
    .filter((entry): entry is { slide: ISlidePage; idx: number } =>
      Boolean(entry.slide && (options?.includeHiddenSlides || !entry.slide.hidden))
    );

  const results: ISlideExportedImageItem[] = [];
  for (const { slide, idx } of targetSlides) {
    const dataUrl = await exportSlidePageToDataUrl(snapshot, slide.id, options);
    const actualFormat: 'png' | 'jpeg' | 'svg' = dataUrl.startsWith('data:image/png')
      ? 'png'
      : dataUrl.startsWith('data:image/jpeg')
        ? 'jpeg'
        : format === 'svg' || dataUrl.startsWith('data:image/svg+xml')
          ? 'svg'
          : format;

    results.push({
      slideId: slide.id,
      slideIndex: idx,
      title: slide.title,
      format: actualFormat,
      widthPx,
      heightPx,
      dataUrl,
    });
  }

  return results;
}
