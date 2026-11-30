import type { IPdfPageSize } from '@yudao/univer-pdfs';
import * as pdfjsLib from 'pdfjs-dist';

let workerConfigured = false;

function ensurePdfjsWorker(): void {
  if (workerConfigured || typeof window === 'undefined') return;
  workerConfigured = true;
  try {
    if (!pdfjsLib.GlobalWorkerOptions.workerSrc) {
      pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
        'pdfjs-dist/build/pdf.worker.min.mjs',
        import.meta.url
      ).toString();
    }
  } catch {
    // Fallback handled by pdfjs-dist fake worker if bundler does not support import.meta.url
  }
}

function dataUriToUint8Array(dataUri: string): Uint8Array {
  const idx = dataUri.indexOf(',');
  const b64 = idx >= 0 ? dataUri.slice(idx + 1) : dataUri;
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

const docCache = new Map<string, Promise<pdfjsLib.PDFDocumentProxy>>();

function loadPdfDocument(dataUri: string): Promise<pdfjsLib.PDFDocumentProxy> {
  ensurePdfjsWorker();
  const cacheKey = dataUri.slice(0, 64) + ':' + dataUri.length;
  let promise = docCache.get(cacheKey);
  if (!promise) {
    const bytes = dataUriToUint8Array(dataUri);
    promise = pdfjsLib.getDocument({ data: bytes }).promise;
    docCache.set(cacheKey, promise);
  }
  return promise;
}

export async function inspectSourcePdfPages(dataUri: string): Promise<IPdfPageSize[]> {
  const doc = await loadPdfDocument(dataUri);
  const sizes: IPdfPageSize[] = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const vp = page.getViewport({ scale: 1 });
    sizes.push({
      width: Math.round(vp.width * 100) / 100,
      height: Math.round(vp.height * 100) / 100,
      preset: 'CUSTOM',
    });
  }
  return sizes;
}

export async function renderSourcePdfPageToCanvas(
  canvas: HTMLCanvasElement,
  dataUri: string,
  pageNumber: number,
  targetWidthPx: number,
  targetHeightPx: number
): Promise<void> {
  const doc = await loadPdfDocument(dataUri);
  const clampedPage = Math.min(Math.max(1, pageNumber), doc.numPages);
  const page = await doc.getPage(clampedPage);
  const baseViewport = page.getViewport({ scale: 1 });
  const dpr = typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1;
  const scale = (targetWidthPx / baseViewport.width) * dpr;
  const viewport = page.getViewport({ scale });

  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  canvas.style.width = `${targetWidthPx}px`;
  canvas.style.height = `${targetHeightPx}px`;

  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport }).promise;
}
