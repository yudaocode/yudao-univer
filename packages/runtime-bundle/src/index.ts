import type { DesignerType, IDesignerHandle, IMountDesignerOptions } from './types';

export {
  calculatePdfTableRowCapacity,
  clearPdfFontUrlCache,
  createPdfBrowserFidelityExpectations,
  createPdfBrowserFidelitySamples,
  createPdfCjkFontSources,
  DEFAULT_PDF_CJK_FONT_FAMILY,
  DEFAULT_PDF_CJK_FONT_FILES,
  DEFAULT_PDF_CJK_FONT_PACKAGE,
  DEFAULT_PDF_CJK_FONT_VERSION,
  type IPdfBrowserFidelityExpectationSuite,
  type IPdfCjkFontSourcesOptions,
  PDF_S1_S7_FIDELITY_EXPECTATIONS,
  type PdfFontFailureKind,
  PdfRenderError,
} from '@yudaocode/univer-pdfs';
export {
  DocTemplateProtocolError,
  type DocTemplateProtocolErrorCode,
  extractDocInlinePlaceholders,
  type IDocTemplateBindingEntry,
  type IDocTemplateSummary,
  INLINE_VALUE_TOKEN_RE,
  parseDocBindingKey,
  parseSdtRangeToResolved,
  readDocTemplateMetadataFromSnapshot,
  summarizeDocTemplate,
} from '@yudaocode/univer-docs';
export {
  anchorCellToSheetPx,
  bindWorkbookToHtml,
  exportXlsxBytesWithReport,
  type INormalizedWorkbookPrintConfig,
  type ISheetAllWorksheetsPaginationResult,
  type IXlsxAnchorCell,
  type IXlsxCellAnchorPoint,
  type IXlsxExportOptions,
  type IXlsxExportReport,
  type IXlsxExportWarning,
  type IXlsxFidelityDeclaration,
  normalizeWorkbookPrintConfig,
  paginateAllWorksheets,
  paginateWorkbookSnapshot,
  PRINT_CONFIG_CONFLICT_WARNING_CODE,
  resolveWorksheetPrintConfig,
  sheetPxToAnchorCell,
  XLSX_FIDELITY_DECLARATION,
  XlsxExportError,
} from '@yudaocode/univer-sheets';
export {
  type BrowserSaveToken,
  BrowserSaveTokenError,
  type BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadError,
  type BrowserSnapshotLoadErrorCode,
  type IBrowserDirtyStateMethods,
  type IMarkSavedOptions,
  type ISnapshotWithSaveToken,
} from '../browser-src/shared-hooks';
export * from './types';
export {
  createVueDesignerController,
  type IVueDesignerController,
  type IVueUniverBridgeProps,
} from './vue-bridge';
export * from './worktree-manager';
export * from './history-compare';
export * from './embed-manager';
export * from './permission-engine';
export * from './visual-inspection';
export * from './mcp-agent-tools';
export * from './collab-and-automation';

/**
 * Dynamically loads only the requested engine chunk (`excel` | `word` | `pdf`)
 * so Vue3 / Vben5 host pages incur zero initial bundle weight on unrelated routes.
 */
export async function loadUniverRuntime(type: 'excel'): Promise<typeof import('./excel-entry')>;
export async function loadUniverRuntime(type: 'word'): Promise<typeof import('./word-entry')>;
export async function loadUniverRuntime(type: 'pdf'): Promise<typeof import('./pdf-entry')>;
export async function loadUniverRuntime(type: DesignerType) {
  switch (type) {
    case 'excel':
      return import('./excel-entry');
    case 'word':
      return import('./word-entry');
    case 'pdf':
      return import('./pdf-entry');
    default:
      throw new Error(`Unsupported yudao-univer runtime type: ${String(type)}`);
  }
}

/**
 * Unified 1-call designer mounter (`excel` | `word` | `pdf`) aligned with
 * `yudao-univer-architecture.html` Plan B ("Dual-Mode Switchable Workbench SDK").
 */
export async function mountDesigner(
  container: HTMLElement,
  options: IMountDesignerOptions
): Promise<IDesignerHandle> {
  if (options.type === 'excel') {
    const mod = await import('./excel-entry');
    return mod.mountWorkbook(container, options);
  }
  if (options.type === 'word') {
    const mod = await import('./word-entry');
    return mod.mountDoc(container, options);
  }
  if (options.type === 'pdf') {
    const mod = await import('./pdf-entry');
    return mod.mountPdf(container, options);
  }
  throw new Error(`Unsupported designer type: ${(options as { type?: string }).type}`);
}
