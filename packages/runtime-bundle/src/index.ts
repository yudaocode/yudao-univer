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
  type CompileDocMarkdownFileOptions,
  type CompileDocMarkdownOptions,
  type CompileDocMarkdownReadOptions,
  type CompileDocMarkdownReadResult,
  type CompileDocMarkdownResult,
  type CompileDocMarkdownUpdateFileOptions,
  type CompileDocMarkdownUpdateOptions,
  compileDocMarkdown,
  compileDocMarkdownFile,
  compileDocMarkdownRead,
  compileDocMarkdownUpdate,
  compileDocMarkdownUpdateFile,
  DOC_MARKDOWN_SOURCE_MAP_RESOURCE,
  type DocMarkdownAsset,
  DocMarkdownCompileError,
  type DocMarkdownDiagnostic,
  type DocMarkdownReadAsset,
  type DocMarkdownReadDiagnostic,
  type DocMarkdownReadResult,
  type DocMarkdownSourceMapEntry,
  type DocMarkdownSourcePosition,
  DocTemplateProtocolError,
  type DocTemplateProtocolErrorCode,
  exportSnapshotToDocMarkdownReadResult,
  extractDocInlinePlaceholders,
  type IDocTemplateBindingEntry,
  type IDocTemplateSummary,
  INLINE_VALUE_TOKEN_RE,
  type MaterializedDocProgramResult,
  type MaterializeDocProgramInput,
  type MaterializeDocProgramOptions,
  materializeDocProgram,
  parseDocBindingKey,
  parseDocMarkdownReadResult,
  parseDocMarkdownSourceMap,
  parseSdtRangeToResolved,
  readDocMarkdown,
  type ReadDocMarkdownPorts,
  readDocTemplateMetadataFromSnapshot,
  registerDocMarkdownRuntime,
  type ResolveDocMarkdownReadAssetsOptions,
  resolveDocMarkdownReadAssets,
  summarizeDocTemplate,
  type WriteDocMarkdownExportOptions,
  writeDocMarkdownExport,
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
  type BaseFieldType,
  type BaseViewType,
  createDefaultBaseUnitData,
  createSampleProjectBaseData,
  exportBaseTableToCsv,
  exportBaseToXlsxBytes,
  type IBaseField,
  type IBaseRecord,
  type IBaseTable,
  type IBaseView,
  importCsvToBaseTable,
  importXlsxBytesToBase,
  UNIVER_BASE_SCHEMA,
} from '@yudaocode/univer-bases';
export {
  type BoardElementType,
  buildBrushSvgPath,
  buildInkCustomShapePayload,
  buildInkSvgPath,
  buildPenSvgPath,
  convertBrushModelToPenModel,
  createDefaultBoardElement,
  createDefaultBoardUnitData,
  createSampleArchitectureBoardData,
  cycleInkPenAnchorPointType,
  deleteInkPenAnchor,
  exportBoardToCsv,
  exportBoardToMermaid,
  exportBoardToPdfBytes,
  exportBoardToPptxBytes,
  exportBoardToSvg,
  findClosestInkPenHandle,
  findClosestInkPenSegment,
  getInkModelBounds,
  getInkPenPreviewModel,
  type IBeginInkModeParams,
  type IBoardElement,
  type IBoardFrameElement,
  type IBuildInkCustomShapePayloadParams,
  type ICreateInkCustomShapeParams,
  type IInkAnchorPoint,
  type IInkBrushModel,
  type IInkBrushSamplePoint,
  type IInkCustomShapePayload,
  type IInkHostAdapter,
  IInkHostAdapterService,
  IInkOutsideInteractionService,
  type IInkPenHandleHit,
  type IInkPenHandleRef,
  type IInkPenModel,
  type IInkPenPathHit,
  type IInkPoint,
  type IInkRect,
  type IInkSourceModel,
  type IInkStyle,
  type IInkUISession,
  type IInkUIState,
  IInkUIStateService,
  importCsvToBoardStickies,
  InkHostAdapterService,
  InkOutsideInteractionService,
  type InkPenHandleKind,
  type InkPenPointType,
  type InkToolType,
  InkUIService,
  InkUIStateService,
  insertInkPenAnchorAt,
  isInkPenHandleVisible,
  type MermaidDiagramKind,
  moveInkPenAnchorPoint,
  parseMermaidToBoardElements,
  setInkPenAnchorPointType,
  UNIVER_INK_PLUGIN_NAME,
  UNIVER_INK_UI_PLUGIN_NAME,
  UniverInkPlugin,
  UniverInkUIPlugin,
} from '@yudaocode/univer-boards';
export {
  compileSlidesWithDataset,
  createDefaultSlideUnitData,
  createSampleExecutiveDeckData,
  exportPptxBytes,
  exportSlidesToPdfBytes,
  type ISlideElement,
  type ISlidePage,
  type ISlideTheme,
  importPptxBytes,
  type SlideElementType,
  UNIVER_SLIDE_SCHEMA,
} from '@yudaocode/univer-slides';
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
export * from './worktree-review-ui';
export * from './history-compare';
export {
  attachComparisonFacade,
  createUnitComparisonFacade,
  FUnitComparison,
  type IFUniverComparisonMixin,
} from './history-compare';
export * from './embed-manager';
export * from './permission-engine';
export * from './visual-inspection';
export * from './mcp-agent-tools';
export * from './collab-and-automation';
export * from './realtime-collab';
export * from './collab-presence-ui';
export * from './html-data-binding';
export * from './version-history-ui';
export * from './embed-block-ui';
export * from './resource-catalog';
export * from './resource-picker-ui';
export * from './unit-screenshot-and-lint';
export * from './cli-sdk-facades';
export * from './runtime-facade';
export * from './runtime-presets';

/**
 * Dynamically loads only the requested engine chunk (`excel` | `word` | `pdf` | `bases` | `slides` | `boards`)
 * so Vue3 / Vben5 host pages incur zero initial bundle weight on unrelated routes.
 */
export async function loadUniverRuntime(type: 'excel'): Promise<typeof import('./excel-entry')>;
export async function loadUniverRuntime(type: 'word'): Promise<typeof import('./word-entry')>;
export async function loadUniverRuntime(type: 'pdf'): Promise<typeof import('./pdf-entry')>;
export async function loadUniverRuntime(type: 'bases'): Promise<typeof import('./bases-entry')>;
export async function loadUniverRuntime(type: 'slides'): Promise<typeof import('./slides-entry')>;
export async function loadUniverRuntime(type: 'boards'): Promise<typeof import('./boards-entry')>;
export async function loadUniverRuntime(type: DesignerType) {
  switch (type) {
    case 'excel':
      return import('./excel-entry');
    case 'word':
      return import('./word-entry');
    case 'pdf':
      return import('./pdf-entry');
    case 'bases':
      return import('./bases-entry');
    case 'slides':
      return import('./slides-entry');
    case 'boards':
      return import('./boards-entry');
    default:
      throw new Error(`Unsupported yudao-univer runtime type: ${String(type)}`);
  }
}

/**
 * Unified 1-call designer mounter (`excel` | `word` | `pdf` | `bases` | `slides` | `boards`) aligned with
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
  if (options.type === 'bases') {
    const mod = await import('./bases-entry');
    return mod.mountBases(container, options);
  }
  if (options.type === 'slides') {
    const mod = await import('./slides-entry');
    return mod.mountSlides(container, options);
  }
  if (options.type === 'boards') {
    const mod = await import('./boards-entry');
    return mod.mountBoards(container, options);
  }
  throw new Error(`Unsupported designer type: ${(options as { type?: string }).type}`);
}
