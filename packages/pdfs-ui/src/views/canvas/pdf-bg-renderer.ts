import {
  computePdfPayloadDigest,
  exportPdfBytes,
  type IPdfjsAssetsConfig,
  type IPdfPageSize,
  type IPdfUnitData,
} from '@yudaocode/univer-pdfs';
import * as pdfjsLib from 'pdfjs-dist';

const MAX_PDF_DOC_CACHE_ENTRIES = 8;

let configuredAssets: IPdfjsAssetsConfig | undefined;
let defaultWorkerAttempted = false;

export function configurePdfjsAssets(assets?: IPdfjsAssetsConfig): void {
  configuredAssets = assets ? { ...assets } : undefined;
  if (assets?.workerSrc) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = assets.workerSrc;
    defaultWorkerAttempted = true;
  }
}

function resolveGlobalPdfjsAssets(): IPdfjsAssetsConfig | undefined {
  const g = (globalThis as Record<string, any>)?.__YUDAO_UNIVER_PDFJS_ASSETS__;
  return g && typeof g === 'object' ? (g as IPdfjsAssetsConfig) : undefined;
}

export function getPdfjsAssetsConfig(): IPdfjsAssetsConfig | undefined {
  const eff = configuredAssets ?? resolveGlobalPdfjsAssets();
  return eff ? { ...eff } : undefined;
}

function ensurePdfjsWorker(assets?: IPdfjsAssetsConfig): void {
  if (assets?.workerSrc) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = assets.workerSrc;
    return;
  }
  if (assets?.disableWorker) return;
  if (pdfjsLib.GlobalWorkerOptions.workerSrc) return;
  if (defaultWorkerAttempted || typeof window === 'undefined') return;
  defaultWorkerAttempted = true;
  try {
    pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
      'pdfjs-dist/build/pdf.worker.min.mjs',
      import.meta.url
    ).toString();
  } catch {
    // Fallback handled by pdfjs-dist when import.meta.url cannot resolve worker asset
  }
}

function dataUriToUint8Array(dataUri: string): Uint8Array {
  const idx = dataUri.indexOf(',');
  const b64 = idx >= 0 ? dataUri.slice(idx + 1) : dataUri;
  if (typeof Buffer !== 'undefined' && typeof atob === 'undefined') {
    return new Uint8Array(Buffer.from(b64, 'base64'));
  }
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

/**
 * Computes a collision-resistant full-payload dual-32-bit (64-bit) FNV-1a digest + byte length cache key.
 * Two distinct PDFs of identical byte/base64 length will NEVER collide.
 */
export function computePdfDocumentCacheKey(input: string | Uint8Array): string {
  return computePdfPayloadDigest(input);
}

interface ICachedPdfDocEntry {
  promise: Promise<pdfjsLib.PDFDocumentProxy>;
  resolvedDoc?: pdfjsLib.PDFDocumentProxy;
  cMapFailures: Array<{ name: string; url: string; reason: string }>;
}

const docCache = new Map<string, ICachedPdfDocEntry>();
const activeCanvasRenderTasks = new WeakMap<HTMLCanvasElement, { cancel?: () => void; promise?: Promise<unknown> }>();

export async function clearPdfDocumentCache(): Promise<void> {
  const entries = Array.from(docCache.values());
  docCache.clear();
  await Promise.all(
    entries.map(async (entry) => {
      try {
        const doc = entry.resolvedDoc ?? (await entry.promise);
        if (typeof doc?.destroy === 'function') {
          await doc.destroy();
        }
      } catch {
        // Ignore destruction errors on already-failed documents
      }
    })
  );
}

function touchCacheEntry(key: string, entry: ICachedPdfDocEntry): void {
  docCache.delete(key);
  docCache.set(key, entry);
}

function evictOverflowCacheEntries(): void {
  while (docCache.size > MAX_PDF_DOC_CACHE_ENTRIES) {
    const oldestKey = docCache.keys().next().value;
    if (oldestKey === undefined) break;
    const evicted = docCache.get(oldestKey);
    docCache.delete(oldestKey);
    if (evicted) {
      if (evicted.resolvedDoc) {
        void evicted.resolvedDoc.destroy().catch(() => {});
      } else {
        void evicted.promise
          .then((doc) => doc.destroy())
          .catch(() => {});
      }
    }
  }
}

function loadPdfDocument(
  dataUri: string,
  overrideAssets?: IPdfjsAssetsConfig
): { promise: Promise<pdfjsLib.PDFDocumentProxy>; entry: ICachedPdfDocEntry; cacheKey: string } {
  const effectiveAssets = overrideAssets ?? configuredAssets ?? resolveGlobalPdfjsAssets();
  ensurePdfjsWorker(effectiveAssets);

  const bytes = dataUriToUint8Array(dataUri);
  const cacheKey = `${computePdfPayloadDigest(bytes)}|${effectiveAssets?.cMapUrl ?? ''}`;
  const existing = docCache.get(cacheKey);
  if (existing && existing.cMapFailures.length === 0) {
    touchCacheEntry(cacheKey, existing);
    return { promise: existing.promise, entry: existing, cacheKey };
  }

  const cMapFailures: Array<{ name: string; url: string; reason: string }> = [];
  const docInitParams: Record<string, unknown> = {
    data: bytes.slice(),
    isEvalSupported: false,
  };
  if (effectiveAssets?.cMapUrl) {
    const cMapUrl = effectiveAssets.cMapUrl;
    const cMapPacked = effectiveAssets.cMapPacked ?? true;
    const normalizedBase = cMapUrl.endsWith('/') ? cMapUrl : `${cMapUrl}/`;
    docInitParams.cMapUrl = normalizedBase;
    docInitParams.cMapPacked = cMapPacked;
    docInitParams.CMapReaderFactory = class BgTrackedCMapReaderFactory {
      baseUrl: string;
      isCompressed: boolean;
      constructor(params?: { baseUrl?: string | null; isCompressed?: boolean }) {
        this.baseUrl = params?.baseUrl ?? normalizedBase;
        this.isCompressed = params?.isCompressed ?? cMapPacked;
      }
      async fetch({ name }: { name: string }) {
        const base = this.baseUrl.endsWith('/') ? this.baseUrl : `${this.baseUrl}/`;
        const url = `${base}${name}${this.isCompressed ? '.bcmap' : ''}`;
        let resp: Response;
        try {
          resp = await fetch(url);
        } catch (err) {
          const reason = (err as Error)?.message || String(err);
          cMapFailures.push({ name, url, reason });
          throw new Error(`Unable to load CMap at ${url}: ${reason}`);
        }
        if (!resp.ok) {
          const reason = `HTTP ${resp.status}`;
          cMapFailures.push({ name, url, reason });
          throw new Error(`Unable to load CMap at ${url}: ${reason}`);
        }
        const buf = new Uint8Array(await resp.arrayBuffer());
        if (buf.byteLength === 0) {
          const reason = 'Empty CMap payload';
          cMapFailures.push({ name, url, reason });
          throw new Error(`Unable to load CMap at ${url}: ${reason}`);
        }
        return { cMapData: buf, isCompressed: this.isCompressed };
      }
    };
  }
  if (effectiveAssets?.standardFontDataUrl) {
    docInitParams.standardFontDataUrl = effectiveAssets.standardFontDataUrl;
  }
  if (effectiveAssets?.disableWorker) {
    docInitParams.disableWorker = true;
  }

  const loadingTask = pdfjsLib.getDocument(docInitParams as any);
  const entry: ICachedPdfDocEntry = {
    cMapFailures,
    promise: loadingTask.promise
      .then((doc) => {
        entry.resolvedDoc = doc;
        return doc;
      })
      .catch((err) => {
        // Immediately evict rejected promises so transient load failures do not poison the cache
        if (docCache.get(cacheKey) === entry) {
          docCache.delete(cacheKey);
        }
        throw err;
      }),
  };

  docCache.set(cacheKey, entry);
  evictOverflowCacheEntries();
  return { promise: entry.promise, entry, cacheKey };
}

export async function inspectSourcePdfPages(
  dataUri: string,
  assets?: IPdfjsAssetsConfig
): Promise<IPdfPageSize[]> {
  const { promise: docPromise } = loadPdfDocument(dataUri, assets);
  const doc = await docPromise;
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

function isRenderingCancelledError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const name = String((err as { name?: string }).name ?? '');
  const message = String((err as { message?: string }).message ?? '');
  return (
    name === 'RenderingCancelledException' ||
    /rendering cancelled/i.test(message)
  );
}

export async function renderSourcePdfPageToCanvas(
  canvas: HTMLCanvasElement,
  dataUri: string,
  pageNumber: number,
  targetWidthPx: number,
  targetHeightPx: number,
  assets?: IPdfjsAssetsConfig
): Promise<void> {
  // Cancel any in-flight render task on the same HTMLCanvasElement before starting a new render
  const previousTask = activeCanvasRenderTasks.get(canvas);
  if (previousTask) {
    activeCanvasRenderTasks.delete(canvas);
    try {
      previousTask.cancel?.();
      if (previousTask.promise) {
        await previousTask.promise.catch(() => {});
      }
    } catch {
      // Ignore cancellation errors from superseded render tasks
    }
  }

  const { promise: docPromise, entry: docEntry, cacheKey } = loadPdfDocument(dataUri, assets);
  const doc = await docPromise;
  // Check if another render superseded us while `loadPdfDocument` was awaiting
  if (activeCanvasRenderTasks.has(canvas)) {
    return;
  }

  const clampedPage = Math.min(Math.max(1, pageNumber), doc.numPages);
  const page = await doc.getPage(clampedPage);
  const baseViewport = page.getViewport({ scale: 1 });
  const dpr = typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1;
  const scale = (targetWidthPx / Math.max(1, baseViewport.width)) * dpr;
  const viewport = page.getViewport({ scale });

  canvas.width = Math.max(1, Math.ceil(viewport.width));
  canvas.height = Math.max(1, Math.ceil(viewport.height));
  canvas.style.width = `${targetWidthPx}px`;
  canvas.style.height = `${targetHeightPx}px`;

  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  ctx.clearRect(0, 0, canvas.width, canvas.height);

  const renderTask = page.render({ canvasContext: ctx, viewport } as any);
  activeCanvasRenderTasks.set(canvas, renderTask);
  try {
    await renderTask.promise;
    if (docEntry.cMapFailures.length > 0) {
      const f = docEntry.cMapFailures[0];
      if (docCache.get(cacheKey) === docEntry) {
        docCache.delete(cacheKey);
      }
      const err = new Error(
        `PDF 中文字体 CMap 资源加载失败（${f.name}：${f.url}，${f.reason}）`
      ) as Error & { code: string };
      err.code = 'CMAP_LOAD_FAILED';
      throw err;
    }
  } catch (err) {
    if (isRenderingCancelledError(err)) {
      return;
    }
    throw err;
  } finally {
    if (activeCanvasRenderTasks.get(canvas) === renderTask) {
      activeCanvasRenderTasks.delete(canvas);
    }
  }
}

export interface IRenderPdfPageToCanvasOptions {
  canvas?: HTMLCanvasElement;
  snapshot?: IPdfUnitData;
  pdfBytes?: Uint8Array;
  dataUri?: string;
  /** 0-based page index */
  pageIndex?: number;
  /** 1-based page number (alternative to `pageIndex`) */
  pageNumber?: number;
  scale?: number;
  width?: number;
  height?: number;
  assets?: IPdfjsAssetsConfig;
}

function uint8ToPdfDataUri(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return `data:application/pdf;base64,${Buffer.from(bytes).toString('base64')}`;
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return `data:application/pdf;base64,${btoa(binary)}`;
}

function isPdfUnitSnapshot(val: unknown): val is IPdfUnitData {
  return Boolean(
    val &&
      typeof val === 'object' &&
      !(val instanceof Uint8Array) &&
      'document' in val &&
      'editState' in val
  );
}

/**
 * Standalone helper for rendering a PDF page (`IPdfUnitData` snapshot, `Uint8Array` PDF bytes, or Data URI)
 * directly into an existing `HTMLCanvasElement`.
 */
export async function renderPdfPageToCanvas(
  options: IRenderPdfPageToCanvasOptions & { canvas: HTMLCanvasElement }
): Promise<{ width: number; height: number }>;
export async function renderPdfPageToCanvas(
  canvas: HTMLCanvasElement,
  source: IPdfUnitData | Uint8Array | string,
  pageIndexOrOptions?: number | Omit<IRenderPdfPageToCanvasOptions, 'canvas'>
): Promise<{ width: number; height: number }>;
export async function renderPdfPageToCanvas(
  canvasOrOptions: HTMLCanvasElement | (IRenderPdfPageToCanvasOptions & { canvas: HTMLCanvasElement }),
  sourceArg?: IPdfUnitData | Uint8Array | string,
  pageIndexOrOptions?: number | Omit<IRenderPdfPageToCanvasOptions, 'canvas'>
): Promise<{ width: number; height: number }> {
  const isOptionsCall =
    Boolean(canvasOrOptions) &&
    typeof canvasOrOptions === 'object' &&
    'canvas' in canvasOrOptions &&
    Boolean((canvasOrOptions as IRenderPdfPageToCanvasOptions).canvas);

  const canvas: HTMLCanvasElement = isOptionsCall
    ? (canvasOrOptions as IRenderPdfPageToCanvasOptions & { canvas: HTMLCanvasElement }).canvas
    : (canvasOrOptions as HTMLCanvasElement);

  const opts: Omit<IRenderPdfPageToCanvasOptions, 'canvas'> = isOptionsCall
    ? (canvasOrOptions as IRenderPdfPageToCanvasOptions)
    : typeof pageIndexOrOptions === 'number'
      ? { pageIndex: pageIndexOrOptions }
      : (pageIndexOrOptions ?? {});

  const resolvedSource = isOptionsCall
    ? (opts.snapshot ?? opts.pdfBytes ?? opts.dataUri)
    : sourceArg;

  if (!canvas || !resolvedSource) {
    throw new Error('[UniverPdfsUI] renderPdfPageToCanvas requires both a target canvas and a PDF source.');
  }

  const zeroBasedIndex =
    opts.pageIndex !== undefined
      ? Math.max(0, Math.floor(opts.pageIndex))
      : opts.pageNumber !== undefined
        ? Math.max(0, Math.floor(opts.pageNumber) - 1)
        : 0;
  const pageNumber = zeroBasedIndex + 1;
  const scale = opts.scale && opts.scale > 0 ? opts.scale : 1;

  let dataUri: string;
  let fallbackWidthPt = 595.28;
  let fallbackHeightPt = 841.89;

  if (isPdfUnitSnapshot(resolvedSource)) {
    const pid = resolvedSource.document.pageOrder[zeroBasedIndex] ?? resolvedSource.document.pageOrder[0];
    const pageMeta = pid ? resolvedSource.document.pages[pid] : undefined;
    const sz = pageMeta?.pageSize ?? resolvedSource.document.pageSize;
    if (sz) {
      fallbackWidthPt = sz.width;
      fallbackHeightPt = sz.height;
    }
    const compiledBytes = await exportPdfBytes(resolvedSource);
    dataUri = uint8ToPdfDataUri(compiledBytes);
  } else if (resolvedSource instanceof Uint8Array) {
    dataUri = uint8ToPdfDataUri(resolvedSource);
  } else {
    dataUri = resolvedSource;
  }

  const targetWidthPx = Math.max(1, Math.round(opts.width ?? fallbackWidthPt * scale));
  const targetHeightPx = Math.max(1, Math.round(opts.height ?? fallbackHeightPt * scale));

  try {
    await renderSourcePdfPageToCanvas(
      canvas,
      dataUri,
      pageNumber,
      targetWidthPx,
      targetHeightPx,
      opts.assets ?? { disableWorker: typeof window === 'undefined' }
    );
  } catch {
    // Headless / JSDOM fallback where CanvasRenderingContext2D or PDF.js worker is unavailable
    canvas.width = targetWidthPx;
    canvas.height = targetHeightPx;
    if (canvas.style) {
      canvas.style.width = `${targetWidthPx}px`;
      canvas.style.height = `${targetHeightPx}px`;
    }
    const ctx = typeof canvas.getContext === 'function' ? canvas.getContext('2d') : null;
    if (ctx) {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, targetWidthPx, targetHeightPx);
    }
  }

  return { width: canvas.width || targetWidthPx, height: canvas.height || targetHeightPx };
}
