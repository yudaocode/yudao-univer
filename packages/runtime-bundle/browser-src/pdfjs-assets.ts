import type { IPdfjsAssetsConfig } from '@yudaocode/univer-pdfs';

export interface IBrowserPdfjsAssetUrls {
  workerSrc: string;
  cMapUrl: string;
  cMapPacked: true;
  standardFontDataUrl: string;
}

function resolvePdfjsBaseUrl(): URL {
  const here = new URL(import.meta.url);
  return new URL(/\/chunks\/[^/]*$/.test(here.pathname) ? '../pdfjs/' : './pdfjs/', here);
}

/**
 * Resolves absolute URLs for the co-located `browser/pdfjs/` assets
 * (`pdf.worker.min.js`, `cmaps/`, `standard_fonts/`) relative to `import.meta.url`.
 */
export function getBrowserPdfjsAssetUrls(): IBrowserPdfjsAssetUrls {
  const base = resolvePdfjsBaseUrl();
  return {
    workerSrc: new URL('pdf.worker.min.js', base).href,
    cMapUrl: new URL('cmaps/', base).href,
    cMapPacked: true,
    standardFontDataUrl: new URL('standard_fonts/', base).href,
  };
}

/**
 * Installs default `browser/pdfjs/` asset locations globally so `@yudaocode/univer-pdfs`
 * and `@yudaocode/univer-pdfs-ui` resolve CMap, standard 14 fonts, and the `.js` worker
 * from the same CDN version directory unless overridden by the host.
 */
export function registerGlobalBrowserPdfjsAssets(overrides?: Partial<IPdfjsAssetsConfig>): IBrowserPdfjsAssetUrls {
  const defaults = getBrowserPdfjsAssetUrls();
  const globalObj = globalThis as Record<string, any>;
  if (!globalObj.__YUDAO_UNIVER_PDFJS_ASSETS__ || overrides) {
    globalObj.__YUDAO_UNIVER_PDFJS_ASSETS__ = {
      ...defaults,
      ...(overrides ?? {}),
    };
  }
  return defaults;
}

export function configureBrowserPdfjs(
  pdfjsLib: { GlobalWorkerOptions?: { workerSrc?: string } } | null | undefined,
  overrides?: Partial<IPdfjsAssetsConfig>
): IBrowserPdfjsAssetUrls {
  const defaults = registerGlobalBrowserPdfjsAssets(overrides);
  const workerOptions = pdfjsLib?.GlobalWorkerOptions;
  if (workerOptions) {
    if (overrides?.workerSrc) {
      workerOptions.workerSrc = overrides.workerSrc;
    } else if (!workerOptions.workerSrc) {
      workerOptions.workerSrc = defaults.workerSrc;
    }
  }
  return defaults;
}

export function getBrowserPdfjsDocumentParams(overrides?: Partial<IPdfjsAssetsConfig>): {
  cMapUrl: string;
  cMapPacked: boolean;
  standardFontDataUrl: string;
  isEvalSupported: false;
} {
  const defaults = getBrowserPdfjsAssetUrls();
  return {
    cMapUrl: overrides?.cMapUrl ?? defaults.cMapUrl,
    cMapPacked: overrides?.cMapPacked ?? true,
    standardFontDataUrl: overrides?.standardFontDataUrl ?? defaults.standardFontDataUrl,
    isEvalSupported: false,
  };
}

// Auto-register default asset paths on module load
registerGlobalBrowserPdfjsAssets();
