import { createDefaultPdfUnitData, type IPdfUnitData } from '@yudaocode/univer-pdfs';
import {
  browserPdfIo,
  BrowserPdfRuntimeError,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  createStrictPdfCanvasViewer,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  type IEncodePdfFromSnapshotOptions,
  type IMountStrictPdfViewOptions,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfBrowserFidelitySampleSet,
  type IPdfBrowserRenderOptions,
  type IPdfCjkFontSourcesOptions,
  type IPdfFailedFontEntry,
  type IPdfFontSource,
  type IPdfRenderWarning,
  type IPdfTablePaginationOptions,
  type IPdfTableRowCapacity,
  mountStrictPdfView,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfCjkTextMode,
  type PdfFontFailureKind,
  type PdfFontFallbackPolicy,
  type PdfMissingGlyphPolicy,
  PdfRenderError,
  type PdfTablePaginationMode,
  type PdfZebraParityMode,
} from './pdf-strict-viewer';
import {
  BROWSER_RUNTIME_VERSION,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  type IMarkSavedOptions,
  type ISnapshotWithSaveToken,
  UNIVER_BASE_VERSION,
} from './shared-hooks';
import './pdf-strict-viewer.css';

export const RUNTIME = Object.freeze({
  univer: UNIVER_BASE_VERSION,
  version: BROWSER_RUNTIME_VERSION,
  api: 1,
  entry: 'pdf',
});

export {
  browserPdfIo as io,
  BrowserPdfRuntimeError,
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  createStrictPdfCanvasViewer,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  type IEncodePdfFromSnapshotOptions,
  type IMarkSavedOptions,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfBrowserFidelitySampleSet,
  type IPdfBrowserRenderOptions,
  type IPdfCjkFontSourcesOptions,
  type IPdfFailedFontEntry,
  type IPdfFontSource,
  type IPdfRenderWarning,
  type IPdfTablePaginationOptions,
  type IPdfTableRowCapacity,
  type ISnapshotWithSaveToken,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfCjkTextMode,
  type PdfFontFailureKind,
  type PdfFontFallbackPolicy,
  type PdfMissingGlyphPolicy,
  PdfRenderError,
  type PdfTablePaginationMode,
  type PdfZebraParityMode,
};

export function createEmptySnapshot(overrides?: Partial<IPdfUnitData>): IPdfUnitData {
  return {
    ...createDefaultPdfUnitData({ id: overrides?.id || 'pdf-1', name: overrides?.name ?? '' }),
    ...(overrides ?? {}),
  };
}

export interface IBrowserPdfViewOptions extends IMountStrictPdfViewOptions {
  mode?: 'view';
}

export type IBrowserPdfViewMountConfig = IBrowserPdfViewOptions & {
  container: HTMLElement;
};

export async function mountPdf(
  containerOrConfig: HTMLElement | IBrowserPdfViewMountConfig,
  maybeOptions: IBrowserPdfViewOptions = {}
) {
  let container: HTMLElement;
  let options: IBrowserPdfViewOptions;
  if (
    containerOrConfig &&
    typeof containerOrConfig === 'object' &&
    !(containerOrConfig instanceof HTMLElement) &&
    'container' in containerOrConfig
  ) {
    const { container: extracted, ...rest } = containerOrConfig;
    container = extracted as HTMLElement;
    options = { ...rest, ...(maybeOptions ?? {}) };
  } else {
    container = containerOrConfig as HTMLElement;
    options = maybeOptions ?? {};
  }
  if (!(container instanceof HTMLElement)) {
    throw new BrowserPdfRuntimeError('INVALID_INPUT', 'mountPdf 需要传入有效的 HTMLElement 容器');
  }
  const mode = options.mode ?? 'view';
  if (mode !== 'view') {
    throw new BrowserPdfRuntimeError(
      'MODE_NOT_IN_ENTRY',
      `pdf 只读入口仅支持 mode="view"，当前传入 "${mode}"；设计器请加载 pdf-workbench 入口`
    );
  }
  return mountStrictPdfView(container, options);
}
