/**
 * Stable public TypeScript declarations and lifecycle contracts for CDN / self-hosted `browser/` entries
 * (`@yudaocode/univer-runtime-bundle/browser-types` and `browser/*.d.ts`).
 *
 * Evolution guarantee:
 * - Each entry's `RUNTIME.api` version evolves in lockstep with these types: while `api` is unchanged,
 *   existing fields, options, and handle methods are strictly additive and backward-compatible.
 *
 * Cross-entry handle lifecycle guarantees:
 * - `dispose()` is typed uniformly as `() => void | Promise<void>` across all 6 entries and is **idempotent**
 *   whether mounted via `createBrowserLoader` / `mountBrowserDesigner` or by calling an entry's `mount*` directly.
 *   Always tear down with `await handle.dispose()`.
 * - Before reading a spreadsheet snapshot during interactive cell editing, call `await handle.endEditing?.()`
 *   prior to `handle.getSnapshot()`.
 * - Read-only PDF handles (`pdf` entry, or `pdf-workbench` while `mode === 'view'`) reject `save()`, `stageImport()`,
 *   and `importFile()` with `BrowserPdfRuntimeError` (`code: 'READONLY'`).
 * - `loadSnapshot(snapshot)` is **strict and atomic** across all entries: invalid or failed snapshots throw
 *   `BrowserSnapshotLoadError` / `BrowserPdfRuntimeError` (`code: 'INVALID_SNAPSHOT' | 'LOAD_FAILED'`) and
 *   leave both the live content and template metadata/charts unchanged.
 * - Unsaved state tracking (`isDirty()`, `markSaved()`, `onDirtyChange(cb)`) is O(1) command/undo-stream based:
 *   starts `false` on mount, ignores `setDatasets` and view/selection operations, becomes `true` on user edits or
 *   successful `loadSnapshot()`, reverts to `false` when edits are undone back to the saved baseline, and resets
 *   to `false` when `markSaved()` is called after host persistence succeeds.
 */

import type { IDocumentData, IWorkbookData } from '@univerjs/core';
import type {
  BaseIoFormat,
  IBaseIoAdapter,
  IBaseUnitData,
} from '@yudaocode/univer-bases';
import type {
  BoardExportFormat,
  IBoardElement,
  IBoardIoAdapter,
  IBoardUnitData,
  IExportBoardMermaidOptions,
  IExportBoardPdfOptions,
  IExportBoardPptxOptions,
  IExportBoardSvgOptions,
  IParseMermaidOptions,
} from '@yudaocode/univer-boards';
import type {
  DocExportFormat,
  DocInlinePlaceholderSyntax,
  DocIoTarget,
  DocTemplateProtocolErrorCode,
  IDocxExportCapabilitiesReport,
  IDocxImportReport,
  IDocInlinePlaceholderMatch,
  IDocIoAdapter,
  IDocIoCapabilities,
  IDocIoService,
  IDocParsedBindingKey,
  IDocTableRowLoop,
  IDocTableRowLoopConfig,
  IDocTemplateBindingEntry,
  IDocTemplateMetadata,
  IDocTemplateSummary,
} from '@yudaocode/univer-docs';
import type { IDocIoModalConfig, IUniverDocsUIFeatures } from '@yudaocode/univer-docs-ui';
import type {
  IPdfBrowserFidelityExpectationSuite,
  IPdfBrowserFidelitySampleSet,
  IPdfBrowserRenderOptions,
  IPdfCjkFontSourcesOptions,
  IPdfExportCapabilitiesReport,
  IPdfFailedFontEntry,
  IPdfFontSource,
  IPdfIoAdapter,
  IPdfIoCapabilities,
  IPdfIoService,
  IPdfjsAssetsConfig,
  IPdfRenderWarning,
  IPdfTablePaginationOptions,
  IPdfTableRowCapacity,
  IPdfUnitData,
  PdfCjkTextMode,
  PdfFontFailureKind,
  PdfFontFallbackPolicy,
  PdfMissingGlyphPolicy,
  PdfTablePaginationMode,
  PdfZebraParityMode,
} from '@yudaocode/univer-pdfs';
import type { IPdfIoModalConfig, IUniverPdfsUIFeatures } from '@yudaocode/univer-pdfs-ui';
import type {
  INormalizedWorkbookPrintConfig,
  ISheetAllWorksheetsPaginationResult,
  ISheetCellYudaoMeta,
  ISheetIoAdapter,
  ISheetIoCapabilities,
  ISheetIoService,
  IWorkbookExportCapabilitiesReport,
  IXlsxAnchorCell,
  IXlsxCellAnchorPoint,
  IXlsxExportOptions,
  IXlsxExportReport,
  IXlsxExportWarning,
  IXlsxFidelityDeclaration,
  IXlsxImportReport,
  IXlsxSheetGeometry,
  scanWorkbookBoundCells,
  SheetCellMetaLayout,
  SheetExportFormat,
  SheetImplicitExpand,
  SheetIoTarget,
  SheetPlaceholderSyntax,
} from '@yudaocode/univer-sheets';
import type { ISheetIoModalConfig, IUniverSheetsUIFeatures } from '@yudaocode/univer-sheets-ui';
import type {
  ICompileSlideTemplateOptions,
  IPptxExportOptions,
  IPptxImportOptions,
  ISlideIoAdapter,
  ISlidePdfExportOptions,
  ISlideUnitData,
} from '@yudaocode/univer-slides';
import type { IBrowserBasesMountOptions } from '../browser-src/bases';
import type { IBrowserBasesWorkbenchOptions } from '../browser-src/bases-workbench';
import type { IBrowserBoardsMountOptions } from '../browser-src/boards';
import type { IBrowserBoardsWorkbenchOptions } from '../browser-src/boards-workbench';
import type {
  IBrowserDocsHostIo,
  IBrowserDocsMountOptions,
} from '../browser-src/docs';
import type { IBrowserDocsWorkbenchOptions } from '../browser-src/docs-workbench';
import type {
  BrowserEntryName,
  BrowserStyleReleasePolicy,
  IBrowserLoaderOptions,
  IBrowserManifest,
  IBrowserManifestEntry,
  IBrowserXlsxFidelitySummary,
  IFetchBrowserManifestOptions,
  ILoadBrowserEntryOptions,
  IMountBrowserDesignerOptions,
  IMountBrowserEntryOptions,
  IValidateBrowserManifestOptions,
} from '../browser-src/index';
import type { IBrowserPdfViewMountConfig, IBrowserPdfViewOptions } from '../browser-src/pdf';
import type {
  IBrowserPdfHostIo,
  IEncodePdfFromSnapshotOptions,
  IMountStrictPdfViewOptions,
  IPdfValidationProblem,
  PdfSnapshotValidator,
} from '../browser-src/pdf-strict-viewer';
import type {
  IBrowserPdfWorkbenchMountConfig,
  IBrowserPdfWorkbenchOptions,
} from '../browser-src/pdf-workbench';
import type {
  BrowserSaveToken,
  BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadErrorCode,
  HostDatasetInput,
  IBlockedCommandRecord,
  IBrowserDirtyStateMethods,
  ICommandGuardOptions,
  IMarkSavedOptions,
  ISnapshotWithSaveToken,
} from '../browser-src/shared-hooks';
import type {
  IBrowserSheetsHostIo,
  IBrowserSheetsMountOptions,
} from '../browser-src/sheets';
import type { IBrowserSheetsWorkbenchOptions } from '../browser-src/sheets-workbench';
import type { IBrowserSlidesMountOptions } from '../browser-src/slides';
import type { IBrowserSlidesWorkbenchOptions } from '../browser-src/slides-workbench';

export type IDocImportReport = Awaited<ReturnType<IDocIoService['importDocWithReport']>>;
export type IPdfImportReport = Awaited<ReturnType<IPdfIoService['importPdfWithReport']>>;
export type ISheetImportReport = Awaited<ReturnType<ISheetIoService['importSheetWithReport']>>;
export type ISheetBoundCellItem = ReturnType<typeof scanWorkbookBoundCells>[number];
export type IXlsxExportCapabilitiesReport = IWorkbookExportCapabilitiesReport;

export type {
  BaseIoFormat,
  BoardExportFormat,
  BrowserEntryName,
  BrowserSaveToken,
  BrowserSaveTokenErrorCode,
  BrowserSnapshotLoadErrorCode,
  BrowserStyleReleasePolicy,
  DocExportFormat,
  DocInlinePlaceholderSyntax,
  DocIoTarget,
  DocTemplateProtocolErrorCode,
  HostDatasetInput,
  IBaseIoAdapter,
  IBaseUnitData,
  IBlockedCommandRecord,
  IBoardElement,
  IBoardIoAdapter,
  IBoardUnitData,
  IBrowserBasesMountOptions,
  IBrowserBasesWorkbenchOptions,
  IBrowserBoardsMountOptions,
  IBrowserBoardsWorkbenchOptions,
  IBrowserDirtyStateMethods,
  IBrowserDocsHostIo,
  IBrowserDocsMountOptions,
  IBrowserDocsWorkbenchOptions,
  IBrowserLoaderOptions,
  IBrowserManifest,
  IBrowserManifestEntry,
  IBrowserPdfHostIo,
  IBrowserPdfViewMountConfig,
  IBrowserPdfViewOptions,
  IBrowserPdfWorkbenchMountConfig,
  IBrowserPdfWorkbenchOptions,
  IBrowserSheetsHostIo,
  IBrowserSheetsMountOptions,
  IBrowserSheetsWorkbenchOptions,
  IBrowserSlidesMountOptions,
  IBrowserSlidesWorkbenchOptions,
  IBrowserXlsxFidelitySummary,
  ICommandGuardOptions,
  ICompileSlideTemplateOptions,
  IDocInlinePlaceholderMatch,
  IDocIoAdapter,
  IDocIoCapabilities,
  IDocIoModalConfig,
  IDocParsedBindingKey,
  IDocTableRowLoop,
  IDocTableRowLoopConfig,
  IDocTemplateBindingEntry,
  IDocTemplateMetadata,
  IDocTemplateSummary,
  IDocumentData,
  IDocxExportCapabilitiesReport,
  IDocxImportReport,
  IEncodePdfFromSnapshotOptions,
  IFetchBrowserManifestOptions,
  ILoadBrowserEntryOptions,
  IMarkSavedOptions,
  IMountBrowserDesignerOptions,
  IMountBrowserEntryOptions,
  IMountStrictPdfViewOptions,
  INormalizedWorkbookPrintConfig,
  IPdfBrowserFidelityExpectationSuite,
  IPdfBrowserFidelitySampleSet,
  IPdfBrowserRenderOptions,
  IPdfCjkFontSourcesOptions,
  IPdfExportCapabilitiesReport,
  IPdfFailedFontEntry,
  IPdfFontSource,
  IPdfIoAdapter,
  IPdfIoCapabilities,
  IPdfIoModalConfig,
  IPdfjsAssetsConfig,
  IPdfRenderWarning,
  IPdfTablePaginationOptions,
  IPdfTableRowCapacity,
  IPdfUnitData,
  IPdfValidationProblem,
  IPptxExportOptions,
  IPptxImportOptions,
  ISheetAllWorksheetsPaginationResult,
  ISheetCellYudaoMeta,
  ISheetIoAdapter,
  ISheetIoCapabilities,
  ISheetIoModalConfig,
  ISlideIoAdapter,
  ISlidePdfExportOptions,
  ISlideUnitData,
  ISnapshotWithSaveToken,
  IUniverDocsUIFeatures,
  IUniverPdfsUIFeatures,
  IUniverSheetsUIFeatures,
  IValidateBrowserManifestOptions,
  IWorkbookData,
  IWorkbookExportCapabilitiesReport,
  IXlsxAnchorCell,
  IXlsxCellAnchorPoint,
  IXlsxExportOptions,
  IXlsxExportReport,
  IXlsxExportWarning,
  IXlsxFidelityDeclaration,
  IXlsxImportReport,
  IXlsxSheetGeometry,
  PdfCjkTextMode,
  PdfFontFailureKind,
  PdfFontFallbackPolicy,
  PdfMissingGlyphPolicy,
  PdfSnapshotValidator,
  PdfTablePaginationMode,
  PdfZebraParityMode,
  SheetCellMetaLayout,
  SheetExportFormat,
  SheetImplicitExpand,
  SheetIoTarget,
  SheetPlaceholderSyntax,
};

export interface IBrowserRuntimeMeta<TEntry extends string = string, TApi extends number = number> {
  readonly univer: string;
  readonly version: string;
  readonly api: TApi;
  readonly entry: TEntry;
}

export interface IBrowserActiveCellInfo {
  sheetId: string;
  row: number;
  column: number;
  value: unknown;
  formula: string;
  custom: Record<string, unknown>;
  merged: boolean;
}

export interface IBrowserSheetSelectionRange {
  sheetId: string;
  row: [number, number];
  column: [number, number];
}

export interface IBrowserDocActiveRowInfo {
  tableId: string;
  rowIndex: number;
  rowCount: number;
  text: string;
  setCodes: string[];
  loop: IDocTableRowLoopConfig | null;
}

export interface IBrowserSheetsIo {
  encodeXlsx(snapshot: IWorkbookData, options?: IXlsxExportOptions): Promise<Uint8Array>;
  encodeXlsxWithReport(snapshot: IWorkbookData, options?: IXlsxExportOptions): Promise<IXlsxExportReport>;
  decodeXlsx(
    bytes: Uint8Array | ArrayBuffer,
    name?: string
  ): Promise<{ snapshot: IWorkbookData; warnings: Array<{ code?: string; message: string } | string> }>;
  inspectXlsx(snapshot: IWorkbookData): IXlsxExportCapabilitiesReport;
  readonly xlsxFidelity: IXlsxFidelityDeclaration;
  encodeCsv(snapshot: IWorkbookData): string;
  encodeHtml(snapshot: IWorkbookData): string;
  encodePdf(snapshot: IWorkbookData): Promise<Uint8Array>;
  encodeDocx(snapshot: IWorkbookData): Promise<Uint8Array>;
  encodeXls(snapshot: IWorkbookData): Promise<Uint8Array>;
  compileWithDataset: typeof import('@yudaocode/univer-sheets').compileWorkbookWithDataset;
  anchorCellToSheetPx: typeof import('@yudaocode/univer-sheets').anchorCellToSheetPx;
  sheetPxToAnchorCell: typeof import('@yudaocode/univer-sheets').sheetPxToAnchorCell;
  paginateWorkbook: typeof import('@yudaocode/univer-sheets').paginateWorkbookSnapshot;
  paginateAllWorksheets: typeof import('@yudaocode/univer-sheets').paginateAllWorksheets;
  normalizePrintConfig: typeof import('@yudaocode/univer-sheets').normalizeWorkbookPrintConfig;
  resolveSheetPrintConfig: typeof import('@yudaocode/univer-sheets').resolveWorksheetPrintConfig;
  encryptXlsxBytes: typeof import('@yudaocode/univer-sheets').encryptXlsxBytes;
  decryptXlsxBytes: typeof import('@yudaocode/univer-sheets').decryptXlsxBytes;
  isEncryptedXlsxBytes: typeof import('@yudaocode/univer-sheets').isEncryptedXlsxBytes;
  exportWorkbookChartSvg: typeof import('@yudaocode/univer-sheets').exportWorkbookChartSvg;
}

export interface IBrowserDocsIo {
  encodeDocx(snapshot: IDocumentData, data?: Record<string, unknown>): Promise<Uint8Array>;
  decodeDocx(
    bytes: Uint8Array | ArrayBuffer,
    name?: string
  ): Promise<{ snapshot: IDocumentData; warnings: Array<{ code?: string; message: string } | string> }>;
  inspectDocx: typeof import('@yudaocode/univer-docs').inspectDocxExportCapabilities;
  fillTemplate: typeof import('@yudaocode/univer-docs').fillDatasetIntoDocSnapshot;
  stripEditorChrome: typeof import('@yudaocode/univer-docs').stripDocEditorChromeForView;
  encodeMarkdown(snapshot: IDocumentData, data?: Record<string, unknown>): string;
  encodeHtml(snapshot: IDocumentData, data?: Record<string, unknown>): string;
  encodePdf(snapshot: IDocumentData): Promise<Uint8Array>;
  readonly INLINE_VALUE_TOKEN_RE: RegExp;
  extractInlinePlaceholders: typeof import('@yudaocode/univer-docs').extractDocInlinePlaceholders;
  parseBindingKey: typeof import('@yudaocode/univer-docs').parseDocBindingKey;
  parseSdtRange: typeof import('@yudaocode/univer-docs').parseSdtRangeToResolved;
  readTemplateMetadata: typeof import('@yudaocode/univer-docs').readDocTemplateMetadataFromSnapshot;
  summarizeTemplate: typeof import('@yudaocode/univer-docs').summarizeDocTemplate;
  encryptDocxBytes: typeof import('@yudaocode/univer-docs').encryptDocxBytes;
  decryptDocxBytes: typeof import('@yudaocode/univer-docs').decryptDocxBytes;
  isEncryptedDocxBytes: typeof import('@yudaocode/univer-docs').isEncryptedDocxBytes;
  evaluateDocLiveFormula: typeof import('@yudaocode/univer-docs').evaluateLiveDocFormula;
  evaluateLiveDocFormula: typeof import('@yudaocode/univer-docs').evaluateLiveDocFormula;
}

export interface IBrowserPdfIo {
  encodePdf(snapshot: IPdfUnitData, options?: IEncodePdfFromSnapshotOptions): Promise<Uint8Array>;
  decodePdf: typeof import('../browser-src/pdf-strict-viewer').decodePdfBaseOverlay;
  convertPdfUnitToXlsxBytes: typeof import('@yudaocode/univer-pdfs').convertPdfUnitToXlsxBytes;
  convertPdfBytesToXlsxBytes: typeof import('@yudaocode/univer-pdfs').convertPdfBytesToXlsxBytes;
  convertPdfUnitToDocxBytes: typeof import('@yudaocode/univer-pdfs').convertPdfUnitToDocxBytes;
  convertPdfBytesToDocxBytes: typeof import('@yudaocode/univer-pdfs').convertPdfBytesToDocxBytes;
  convertPdfUnitToPptxBytes: typeof import('@yudaocode/univer-pdfs').convertPdfUnitToPptxBytes;
  convertPdfUnitToCsv: typeof import('@yudaocode/univer-pdfs').convertPdfUnitToCsv;
  sanitizePdfBytes: typeof import('@yudaocode/univer-pdfs').sanitizePdfBytes;
  sanitizePdfUnit: typeof import('@yudaocode/univer-pdfs').sanitizePdfUnit;
  inspectPdfAccessibility: typeof import('@yudaocode/univer-pdfs').inspectPdfAccessibility;
  autoFixPdfAccessibilityUnit: typeof import('@yudaocode/univer-pdfs').autoFixPdfAccessibilityUnit;
  inspectPdf(snapshot: IPdfUnitData): IPdfExportCapabilitiesReport;
  calculateTableRowCapacity: typeof import('@yudaocode/univer-pdfs').calculatePdfTableRowCapacity;
  clearFontUrlCache(): void;
  createCjkFontSources(options?: IPdfCjkFontSourcesOptions): IPdfFontSource[];
  createFidelitySamples(): IPdfBrowserFidelitySampleSet;
  createFidelityExpectations(): IPdfBrowserFidelityExpectationSuite;
}

export interface IBrowserBasesIo {
  encodeXlsx(snapshot: IBaseUnitData, options?: { tableIds?: string[] }): Promise<Uint8Array>;
  decodeXlsx(
    bytes: Uint8Array | ArrayBuffer,
    options?: { id?: string; name?: string }
  ): Promise<IBaseUnitData>;
  encodeCsv(
    snapshot: IBaseUnitData,
    tableId?: string,
    options?: { delimiter?: ',' | '\t'; viewId?: string; includeBom?: boolean }
  ): string;
  decodeCsv(
    csvText: string,
    options?: { id?: string; name?: string; tableId?: string; tableName?: string; delimiter?: ',' | '\t' }
  ): IBaseUnitData;
  exportBaseToPdfBytes: typeof import('@yudaocode/univer-bases').exportBaseToPdfBytes;
  exportBasePrintHtml: typeof import('@yudaocode/univer-bases').exportBasePrintHtml;
  computeBasePivotView: typeof import('@yudaocode/univer-bases').computeBasePivotView;
  computeBaseDashboard: typeof import('@yudaocode/univer-bases').computeBaseDashboard;
  computeBaseGanttTasks: typeof import('@yudaocode/univer-bases').computeBaseGanttTasks;
}

export interface IBrowserSlidesIo {
  decodePptx(
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions
  ): Promise<ISlideUnitData>;
  encodePptx(snapshot: ISlideUnitData, options?: IPptxExportOptions): Promise<Uint8Array>;
  encodePdf(snapshot: ISlideUnitData, options?: ISlidePdfExportOptions): Promise<Uint8Array>;
  compileTemplate(
    snapshot: ISlideUnitData,
    datasets: Record<string, unknown>,
    options?: ICompileSlideTemplateOptions
  ): ISlideUnitData;
  mergeSlideShapes: typeof import('@yudaocode/univer-slides').mergeSlideShapes;
  findSlideDeckText: typeof import('@yudaocode/univer-slides').findSlideDeckText;
  renderSlidePageToSvg: typeof import('@yudaocode/univer-slides').renderSlidePageToSvg;
  encryptPptxBytes: typeof import('@yudaocode/univer-slides').encryptPptxBytes;
  decryptPptxBytes: typeof import('@yudaocode/univer-slides').decryptPptxBytes;
  isEncryptedPptxBytes: typeof import('@yudaocode/univer-slides').isEncryptedPptxBytes;
}

export interface IBrowserBoardsIo {
  parseMermaid(mermaidCode: string, options?: IParseMermaidOptions): IBoardElement[];
  encodeMermaid(snapshot: IBoardUnitData, options?: IExportBoardMermaidOptions): string;
  encodeSvg(snapshot: IBoardUnitData, options?: IExportBoardSvgOptions): string;
  encodePdf(snapshot: IBoardUnitData, options?: IExportBoardPdfOptions): Promise<Uint8Array>;
  encodePptx(snapshot: IBoardUnitData, options?: IExportBoardPptxOptions): Uint8Array;
  encodeCsv(snapshot: IBoardUnitData): string;
  renderBoardLatexSvg: typeof import('@yudaocode/univer-boards').renderBoardLatexSvg;
  renderBoardLatexDataUri: typeof import('@yudaocode/univer-boards').renderBoardLatexDataUri;
  exportBoardPrintHtml: typeof import('@yudaocode/univer-boards').exportBoardPrintHtml;
  createBoardFromTemplate: typeof import('@yudaocode/univer-boards').createBoardFromTemplate;
}

/**
 * Handle returned by `browser/sheets.js` (`mountWorkbook`).
 * - Call `await handle.endEditing()` before `handle.getSnapshot()` when reading an edited workbook.
 * - `save()` synchronously returns a cloned `IWorkbookData` without triggering network requests.
 * - `dispose()` is idempotent.
 */
export interface IBrowserSheetsHandle extends IBrowserDirtyStateMethods {
  readonly type: 'excel';
  readonly mode: 'edit' | 'view';
  readonly univerAPI: any;
  readonly workbook: any;
  getActiveCell(): IBrowserActiveCellInfo | null;
  /** Synchronously returns a deep-cloned `IWorkbookData` (call `await endEditing()` first in edit mode). */
  getSnapshot(): IWorkbookData;
  /** Synchronously returns `{ snapshot, saveToken }` pairing the snapshot with its exact baseline token. */
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<IWorkbookData>;
  /** Alias for `getSnapshot()`; does NOT invoke host network callbacks. */
  save(): IWorkbookData;
  /** Atomically replaces workbook & charts; throws `BrowserSnapshotLoadError` and rolls back on invalid/failed input. */
  loadSnapshot(nextSnap: Partial<IWorkbookData>): Promise<IWorkbookData>;
  getIoCapabilities(): ISheetIoCapabilities;
  stageImport(
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { target?: SheetIoTarget; fileName?: string; signal?: AbortSignal }
  ): Promise<ISheetImportReport>;
  importFile(
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { target?: SheetIoTarget; fileName?: string; signal?: AbortSignal }
  ): Promise<IWorkbookData>;
  exportFile(options?: {
    format?: SheetExportFormat;
    target?: SheetIoTarget;
    data?: Record<string, unknown>;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;
  getBlocked(): IBlockedCommandRecord[];
  listBoundCells(): ISheetBoundCellItem[];
  bindCellDataset(
    row: number,
    column: number,
    expression: string,
    syntax?: SheetPlaceholderSyntax
  ): boolean;
  setCellMeta(row: number, column: number, meta: Partial<ISheetCellYudaoMeta> | null): boolean;
  /** Commits any active in-cell editor input before reading `getSnapshot()`. */
  endEditing(): Promise<void>;
  setCellValue(row: number, column: number, value: unknown): void;
  setCellCustom(row: number, column: number, patch: Record<string, unknown>): void;
  getSelectionRange(): IBrowserSheetSelectionRange | null;
  getRangeValues(
    sheetId: string,
    range: { row: [number, number]; column: [number, number] }
  ): Array<Array<{ v: unknown; m: string }>>;
  listCharts(): Array<{ id: string; sheetId: string; chart: any; box: any }>;
  addChart(chart: any, box: { left: number; top: number; width: number; height: number }): string | null;
  updateChart(id: string, chart: any): boolean;
  removeChart(id: string): boolean;
  /** Idempotent instance teardown (releases workbench styles when last instance disposes via loader). */
  dispose(): void | Promise<void>;
}

export type BrowserSheetsHandle = IBrowserSheetsHandle;

/**
 * Handle returned by `browser/sheets-workbench.js` (`mountWorkbench`).
 */
export interface IBrowserSheetsWorkbenchHandle extends Omit<IBrowserSheetsHandle, 'mode'> {
  readonly mode: 'workbench';
  isInspectorOpen(): boolean;
  setInspectorOpen(open: boolean): void;
  /** Updates sidebar dataset field tree in memory without dirtying the workbook or pushing undo history. */
  setDatasets(datasets?: HostDatasetInput[]): void;
}

export type BrowserSheetsWorkbenchHandle = IBrowserSheetsWorkbenchHandle;

/**
 * Handle returned by `browser/docs.js` (`mountDocument`).
 * - `save()` synchronously returns a cloned `IDocumentData` without invoking host network callbacks.
 * - `dispose()` is idempotent.
 */
export interface IBrowserDocsHandle extends IBrowserDirtyStateMethods {
  readonly type: 'word';
  readonly mode: 'edit' | 'view';
  readonly univerAPI: any;
  readonly document: any;
  getSnapshot(): IDocumentData;
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<IDocumentData>;
  save(): IDocumentData;
  /** Atomically replaces document & template metadata; throws `BrowserSnapshotLoadError` and rolls back on failure. */
  loadSnapshot(nextSnap: Partial<IDocumentData>): Promise<IDocumentData>;
  getIoCapabilities(): IDocIoCapabilities;
  stageImport(
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { target?: DocIoTarget; fileName?: string; signal?: AbortSignal }
  ): Promise<IDocImportReport>;
  importFile(
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { target?: DocIoTarget; fileName?: string; signal?: AbortSignal }
  ): Promise<IDocumentData>;
  exportFile(options?: {
    format?: DocExportFormat;
    target?: DocIoTarget;
    data?: Record<string, unknown>;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;
  getBlocked(): IBlockedCommandRecord[];
  insertText(text: string): boolean;
  getActiveRow(): IBrowserDocActiveRowInfo | null;
  setRowLoop(tableId: string, rowIndex: number, config: IDocTableRowLoopConfig | null): boolean;
  getRowLoops(): Record<string, IDocTableRowLoopConfig>;
  /** Idempotent instance teardown. */
  dispose(): void | Promise<void>;
}

export type BrowserDocsHandle = IBrowserDocsHandle;

/**
 * Handle returned by `browser/docs-workbench.js` (`mountWorkbench` / `mountDocument`).
 */
export interface IBrowserDocsWorkbenchHandle extends Omit<IBrowserDocsHandle, 'mode'> {
  readonly mode: 'workbench';
  /** Updates sidebar dataset field tree in memory without dirtying the document or pushing undo history. */
  setDatasets(datasets?: HostDatasetInput[]): void;
}

export type BrowserDocsWorkbenchHandle = IBrowserDocsWorkbenchHandle;

/**
 * Handle returned by `browser/pdf.js` (`mountPdf` strict read-only viewer).
 * - `getSnapshot()` returns `null` when mounted purely from server PDF bytes without an accompanying snapshot.
 * - `save()` and `importFile()` always reject with `BrowserPdfRuntimeError` (`code: 'READONLY'`).
 * - `dispose()` asynchronously releases PDF.js workers/tasks and is idempotent.
 */
export interface IBrowserPdfViewHandle extends IBrowserDirtyStateMethods {
  readonly type: 'pdf';
  readonly mode: 'view';
  getSnapshot(): IPdfUnitData | null;
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<IPdfUnitData | null>;
  loadSnapshot(
    snapshot: IPdfUnitData,
    data?: Record<string, unknown>,
    options?: { cjkTextMode?: PdfCjkTextMode; render?: IPdfBrowserRenderOptions }
  ): Promise<IPdfUnitData | null>;
  loadPdf(pdf: Uint8Array | ArrayBuffer | Blob | string, snapshot?: IPdfUnitData): Promise<number>;
  inspect(): (IPdfExportCapabilitiesReport & { problems: IPdfValidationProblem[] }) | null;
  setMode(nextMode: string): Promise<void>;
  exportFile(options?: {
    target?: 'auto' | 'browser' | 'server';
    data?: Record<string, unknown>;
    cjkTextMode?: PdfCjkTextMode;
    render?: IPdfBrowserRenderOptions;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;
  /** Always rejects with `BrowserPdfRuntimeError('READONLY')` in read-only `pdf` entry. */
  importFile(): Promise<never>;
  /** Always rejects with `BrowserPdfRuntimeError('READONLY')` in read-only `pdf` entry. */
  save(): Promise<never>;
  setZoom(value: number): number;
  getZoom(): number;
  getPageCount(): number;
  /** Idempotent async PDF.js viewer teardown. */
  dispose(): void | Promise<void>;
}

export type BrowserPdfViewHandle = IBrowserPdfViewHandle;
export type BrowserPdfHandle = IBrowserPdfViewHandle;

/**
 * Handle returned by `browser/pdf-workbench.js` (`mountPdf` / `mountWorkbench`).
 * - `save()` invokes `options.onSave?.(snapshot)` and resolves to `IPdfUnitData` in `'workbench'` mode;
 *   rejects with `BrowserPdfRuntimeError('READONLY')` when `mode === 'view'`.
 * - `dispose()` asynchronously tears down active workbench/viewer resources and is idempotent.
 */
export interface IBrowserPdfWorkbenchHandle extends IBrowserDirtyStateMethods {
  readonly type: 'pdf';
  readonly mode: 'workbench' | 'view';
  readonly univer: any;
  readonly univerAPI: any;
  getSnapshot(): IPdfUnitData | null;
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<IPdfUnitData | null>;
  /** Atomically replaces PDF snapshot & metadata; throws `BrowserPdfRuntimeError` and rolls back on failure. */
  loadSnapshot(snapshot: IPdfUnitData): Promise<IPdfUnitData>;
  getIoCapabilities(): IPdfIoCapabilities | null;
  stageImport(
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { target?: 'auto' | 'browser' | 'server'; signal?: AbortSignal }
  ): Promise<IPdfImportReport>;
  importFile(
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { target?: 'auto' | 'browser' | 'server'; signal?: AbortSignal }
  ): Promise<IPdfUnitData>;
  exportFile(options?: {
    target?: 'auto' | 'browser' | 'server';
    data?: Record<string, unknown>;
    cjkTextMode?: PdfCjkTextMode;
    render?: IPdfBrowserRenderOptions;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;
  setMode(
    nextMode: 'workbench' | 'view',
    options?: {
      pdf?: Uint8Array | ArrayBuffer | Blob | string;
      data?: Record<string, unknown>;
      cjkTextMode?: PdfCjkTextMode;
      render?: IPdfBrowserRenderOptions;
    }
  ): Promise<void>;
  /** Invokes `options.onSave?.(snapshot)` and returns the snapshot in `'workbench'` mode; throws `READONLY` in `'view'` mode. */
  save(): Promise<IPdfUnitData>;
  /** Updates dataset field tree without changing `isDirty()`; staged while in `'view'` mode and applied upon returning to `'workbench'`. */
  setDatasets(datasets?: HostDatasetInput[]): void;
  inspect():
    | (IPdfExportCapabilitiesReport & {
        problems: IPdfValidationProblem[];
        browserProblems: IPdfValidationProblem[];
      })
    | null;
  getBlocked(): IBlockedCommandRecord[];
  loadPdf(pdf: Uint8Array | ArrayBuffer | Blob | string): Promise<number>;
  setZoom(value: number): number;
  getLastImport(): { target: string; fileName: string; pageCount: number; warnings: string[] } | null;
  /** Idempotent async instance teardown. */
  dispose(): void | Promise<void>;
}

export type BrowserPdfWorkbenchHandle = IBrowserPdfWorkbenchHandle;

export interface IBrowserBasesHandle extends IBrowserDirtyStateMethods {
  readonly type: 'bases';
  readonly mode: 'edit' | 'view';
  readonly univerAPI: any;
  readonly unitId: string;
  readonly base: any;
  getSnapshot(): IBaseUnitData;
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<IBaseUnitData>;
  save(): IBaseUnitData;
  loadSnapshot(nextSnap: Partial<IBaseUnitData>): Promise<IBaseUnitData>;
  exportFile(options?: {
    format?: BaseIoFormat;
    tableId?: string;
    signal?: AbortSignal;
  }): Promise<Uint8Array | string>;
  importFile(
    file: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: { format?: BaseIoFormat; fileName?: string; signal?: AbortSignal }
  ): Promise<IBaseUnitData>;
  getBlocked(): IBlockedCommandRecord[];
  dispose(): void | Promise<void>;
}

export type BrowserBasesHandle = IBrowserBasesHandle;

export interface IBrowserBasesWorkbenchHandle extends Omit<IBrowserBasesHandle, 'mode'> {
  readonly mode: 'workbench';
}

export type BrowserBasesWorkbenchHandle = IBrowserBasesWorkbenchHandle;

export interface IBrowserSlidesHandle extends IBrowserDirtyStateMethods {
  readonly type: 'slides';
  readonly mode: 'edit' | 'view';
  readonly univerAPI: any;
  readonly unitId: string;
  readonly deck: any;
  getSnapshot(): ISlideUnitData;
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<ISlideUnitData>;
  save(): ISlideUnitData;
  loadSnapshot(nextSnap: Partial<ISlideUnitData>): Promise<ISlideUnitData>;
  exportFile(options?: {
    format?: 'pptx' | 'pdf';
    data?: Record<string, unknown>;
    signal?: AbortSignal;
  }): Promise<Uint8Array>;
  importFile(
    file: File | Blob | Uint8Array | ArrayBuffer,
    options?: { fileName?: string; signal?: AbortSignal }
  ): Promise<ISlideUnitData>;
  getBlocked(): IBlockedCommandRecord[];
  dispose(): void | Promise<void>;
}

export type BrowserSlidesHandle = IBrowserSlidesHandle;

export interface IBrowserSlidesWorkbenchHandle extends Omit<IBrowserSlidesHandle, 'mode'> {
  readonly mode: 'workbench';
}

export type BrowserSlidesWorkbenchHandle = IBrowserSlidesWorkbenchHandle;

export interface IBrowserBoardsHandle extends IBrowserDirtyStateMethods {
  readonly type: 'boards';
  readonly mode: 'edit' | 'view';
  readonly univerAPI: any;
  readonly unitId: string;
  readonly board: any;
  getSnapshot(): IBoardUnitData;
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<IBoardUnitData>;
  save(): IBoardUnitData;
  loadSnapshot(nextSnap: Partial<IBoardUnitData>): Promise<IBoardUnitData>;
  exportFile(options?: {
    format?: BoardExportFormat;
    signal?: AbortSignal;
  }): Promise<Uint8Array | string>;
  importFile(
    file: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: { fileName?: string; signal?: AbortSignal }
  ): Promise<IBoardUnitData>;
  getBlocked(): IBlockedCommandRecord[];
  dispose(): void | Promise<void>;
}

export type BrowserBoardsHandle = IBrowserBoardsHandle;

export interface IBrowserBoardsWorkbenchHandle extends Omit<IBrowserBoardsHandle, 'mode'> {
  readonly mode: 'workbench';
}

export type BrowserBoardsWorkbenchHandle = IBrowserBoardsWorkbenchHandle;

export type BrowserExcelHandle = BrowserSheetsHandle | BrowserSheetsWorkbenchHandle;
export type BrowserWordHandle = BrowserDocsHandle | BrowserDocsWorkbenchHandle;
export type BrowserAnyPdfHandle = BrowserPdfViewHandle | BrowserPdfWorkbenchHandle;
export type BrowserAnyBasesHandle = BrowserBasesHandle | BrowserBasesWorkbenchHandle;
export type BrowserAnySlidesHandle = BrowserSlidesHandle | BrowserSlidesWorkbenchHandle;
export type BrowserAnyBoardsHandle = BrowserBoardsHandle | BrowserBoardsWorkbenchHandle;
export type BrowserDesignerHandle =
  | BrowserExcelHandle
  | BrowserWordHandle
  | BrowserAnyPdfHandle
  | BrowserAnyBasesHandle
  | BrowserAnySlidesHandle
  | BrowserAnyBoardsHandle;

export interface BrowserEntryHandleMap {
  sheets: BrowserSheetsHandle;
  'sheets-workbench': BrowserSheetsWorkbenchHandle;
  docs: BrowserDocsHandle;
  'docs-workbench': BrowserDocsWorkbenchHandle;
  pdf: BrowserPdfViewHandle;
  'pdf-workbench': BrowserPdfWorkbenchHandle;
  bases: BrowserBasesHandle;
  'bases-workbench': BrowserBasesWorkbenchHandle;
  slides: BrowserSlidesHandle;
  'slides-workbench': BrowserSlidesWorkbenchHandle;
  boards: BrowserBoardsHandle;
  'boards-workbench': BrowserBoardsWorkbenchHandle;
}

export interface BrowserSheetsEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'sheets', 3>;
  readonly io: IBrowserSheetsIo;
  createEmptySnapshot(overrides?: Partial<IWorkbookData>): IWorkbookData;
  listCharts(
    snapshot: Partial<IWorkbookData>,
    chartComponentKey?: string
  ): Array<{ id: string; sheetId: string; chart: any; box: any }>;
  mountWorkbook(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IWorkbookData> | IBrowserSheetsMountOptions | null,
    maybeOptions?: IBrowserSheetsMountOptions
  ): Promise<BrowserSheetsHandle>;
}

export interface BrowserSheetsWorkbenchEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'sheets-workbench', 2>;
  readonly io: IBrowserSheetsIo;
  createEmptySnapshot(overrides?: Partial<IWorkbookData>): IWorkbookData;
  listCharts(
    snapshot: Partial<IWorkbookData>,
    chartComponentKey?: string
  ): Array<{ id: string; sheetId: string; chart: any; box: any }>;
  mountWorkbench(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IWorkbookData> | IBrowserSheetsWorkbenchOptions | null,
    maybeOptions?: IBrowserSheetsWorkbenchOptions
  ): Promise<BrowserSheetsWorkbenchHandle>;
  mountWorkbook: BrowserSheetsWorkbenchEntryModule['mountWorkbench'];
}

export interface BrowserDocsEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'docs', 1>;
  readonly io: IBrowserDocsIo;
  createEmptyDocument(overrides?: Partial<IDocumentData>): IDocumentData;
  extractReferencedDatasetCodes(text: string): string[];
  mountDocument(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IDocumentData> | IBrowserDocsMountOptions | null,
    maybeOptions?: IBrowserDocsMountOptions
  ): Promise<BrowserDocsHandle>;
}

export interface BrowserDocsWorkbenchEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'docs-workbench', 1>;
  readonly io: IBrowserDocsIo;
  createEmptyDocument(overrides?: Partial<IDocumentData>): IDocumentData;
  mountWorkbench(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IDocumentData> | IBrowserDocsWorkbenchOptions | null,
    maybeOptions?: IBrowserDocsWorkbenchOptions
  ): Promise<BrowserDocsWorkbenchHandle>;
  mountDocument: BrowserDocsWorkbenchEntryModule['mountWorkbench'];
}

export interface BrowserPdfEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'pdf', 1>;
  readonly io: IBrowserPdfIo;
  createEmptySnapshot(overrides?: Partial<IPdfUnitData>): IPdfUnitData;
  createPdfCjkFontSources(options?: IPdfCjkFontSourcesOptions): IPdfFontSource[];
  mountPdf(
    containerOrConfig: HTMLElement | IBrowserPdfViewMountConfig,
    options?: IBrowserPdfViewOptions
  ): Promise<BrowserPdfViewHandle>;
}

export interface BrowserPdfWorkbenchEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'pdf-workbench', 1>;
  readonly io: IBrowserPdfIo;
  createEmptySnapshot(overrides?: Partial<IPdfUnitData>): IPdfUnitData;
  createPdfCjkFontSources(options?: IPdfCjkFontSourcesOptions): IPdfFontSource[];
  mountPdf(
    containerOrConfig: HTMLElement | IBrowserPdfWorkbenchMountConfig,
    options?: IBrowserPdfWorkbenchOptions
  ): Promise<BrowserPdfWorkbenchHandle>;
  mountWorkbench: BrowserPdfWorkbenchEntryModule['mountPdf'];
}

export interface BrowserBasesEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'bases', 1>;
  readonly io: IBrowserBasesIo;
  createEmptySnapshot(overrides?: Partial<IBaseUnitData>): IBaseUnitData;
  mountBase(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IBaseUnitData> | IBrowserBasesMountOptions | null,
    maybeOptions?: IBrowserBasesMountOptions
  ): Promise<BrowserBasesHandle>;
}

export interface BrowserBasesWorkbenchEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'bases-workbench', 1>;
  readonly io: IBrowserBasesIo;
  createEmptySnapshot(overrides?: Partial<IBaseUnitData>): IBaseUnitData;
  mountWorkbench(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IBaseUnitData> | IBrowserBasesWorkbenchOptions | null,
    maybeOptions?: IBrowserBasesWorkbenchOptions
  ): Promise<BrowserBasesWorkbenchHandle>;
  mountBase: BrowserBasesWorkbenchEntryModule['mountWorkbench'];
}

export interface BrowserSlidesEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'slides', 1>;
  readonly io: IBrowserSlidesIo;
  createEmptySnapshot(overrides?: Partial<ISlideUnitData>): ISlideUnitData;
  mountSlides(
    container: HTMLElement,
    snapshotOrOptions?: Partial<ISlideUnitData> | IBrowserSlidesMountOptions | null,
    maybeOptions?: IBrowserSlidesMountOptions
  ): Promise<BrowserSlidesHandle>;
}

export interface BrowserSlidesWorkbenchEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'slides-workbench', 1>;
  readonly io: IBrowserSlidesIo;
  createEmptySnapshot(overrides?: Partial<ISlideUnitData>): ISlideUnitData;
  mountWorkbench(
    container: HTMLElement,
    snapshotOrOptions?: Partial<ISlideUnitData> | IBrowserSlidesWorkbenchOptions | null,
    maybeOptions?: IBrowserSlidesWorkbenchOptions
  ): Promise<BrowserSlidesWorkbenchHandle>;
  mountSlides: BrowserSlidesWorkbenchEntryModule['mountWorkbench'];
}

export interface BrowserBoardsEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'boards', 1>;
  readonly io: IBrowserBoardsIo;
  createEmptySnapshot(overrides?: Partial<IBoardUnitData>): IBoardUnitData;
  mountBoard(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IBoardUnitData> | IBrowserBoardsMountOptions | null,
    maybeOptions?: IBrowserBoardsMountOptions
  ): Promise<BrowserBoardsHandle>;
}

export interface BrowserBoardsWorkbenchEntryModule {
  readonly RUNTIME: IBrowserRuntimeMeta<'boards-workbench', 1>;
  readonly io: IBrowserBoardsIo;
  createEmptySnapshot(overrides?: Partial<IBoardUnitData>): IBoardUnitData;
  mountWorkbench(
    container: HTMLElement,
    snapshotOrOptions?: Partial<IBoardUnitData> | IBrowserBoardsWorkbenchOptions | null,
    maybeOptions?: IBrowserBoardsWorkbenchOptions
  ): Promise<BrowserBoardsWorkbenchHandle>;
  mountBoard: BrowserBoardsWorkbenchEntryModule['mountWorkbench'];
}

export interface BrowserEntryModuleMap {
  sheets: BrowserSheetsEntryModule;
  'sheets-workbench': BrowserSheetsWorkbenchEntryModule;
  docs: BrowserDocsEntryModule;
  'docs-workbench': BrowserDocsWorkbenchEntryModule;
  pdf: BrowserPdfEntryModule;
  'pdf-workbench': BrowserPdfWorkbenchEntryModule;
  bases: BrowserBasesEntryModule;
  'bases-workbench': BrowserBasesWorkbenchEntryModule;
  slides: BrowserSlidesEntryModule;
  'slides-workbench': BrowserSlidesWorkbenchEntryModule;
  boards: BrowserBoardsEntryModule;
  'boards-workbench': BrowserBoardsWorkbenchEntryModule;
}

export interface IBrowserTypedLoader {
  readonly baseUrl: string;
  getManifest(): Promise<IBrowserManifest>;
  loadEntry<K extends BrowserEntryName>(
    entryName: K,
    opts?: Omit<ILoadBrowserEntryOptions, 'baseUrl'>
  ): Promise<BrowserEntryModuleMap[K] & { manifest: IBrowserManifest }>;
  acquireEntryStyle(
    entryName: BrowserEntryName,
    opts?: {
      manifest?: IBrowserManifest | Promise<IBrowserManifest>;
      expectedVersion?: string;
      expectedName?: string;
      expectedManifestIntegrity?: string;
      expectedApi?: number;
      verifyIntegrity?: boolean;
      styleReleasePolicy?: BrowserStyleReleasePolicy;
    }
  ): Promise<() => void>;
  getStyleRefCount(entryName: BrowserEntryName): Promise<number>;
  mountEntry<K extends BrowserEntryName, THandle = BrowserEntryHandleMap[K]>(
    entryName: K,
    container: HTMLElement,
    opts?: IMountBrowserEntryOptions
  ): Promise<THandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'excel'; mode?: 'workbench' }
  ): Promise<BrowserSheetsWorkbenchHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'excel'; mode: 'edit' | 'view' }
  ): Promise<BrowserSheetsHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'word'; mode?: 'workbench' }
  ): Promise<BrowserDocsWorkbenchHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'word'; mode: 'edit' | 'view' }
  ): Promise<BrowserDocsHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'pdf'; mode?: 'workbench' | 'edit' }
  ): Promise<BrowserPdfWorkbenchHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'pdf'; mode: 'view' }
  ): Promise<BrowserPdfViewHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'bases'; mode?: 'workbench' }
  ): Promise<BrowserBasesWorkbenchHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'bases'; mode: 'edit' | 'view' }
  ): Promise<BrowserBasesHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'slides'; mode?: 'workbench' }
  ): Promise<BrowserSlidesWorkbenchHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'slides'; mode: 'edit' | 'view' }
  ): Promise<BrowserSlidesHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'boards'; mode?: 'workbench' }
  ): Promise<BrowserBoardsWorkbenchHandle>;
  mountDesigner(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions & { type: 'boards'; mode: 'edit' | 'view' }
  ): Promise<BrowserBoardsHandle>;
  mountDesigner<THandle = BrowserDesignerHandle>(
    container: HTMLElement,
    opts: IMountBrowserDesignerOptions
  ): Promise<THandle>;
}

export type IBrowserLoader = IBrowserTypedLoader;

export interface BrowserLoaderIndexModule {
  readonly DEFAULT_BROWSER_PACKAGE_NAME: '@yudaocode/univer-runtime-bundle';
  readonly RUNTIME: IBrowserRuntimeMeta<'index', 1>;
  isWorkbenchEntry(entryName: BrowserEntryName): boolean;
  shouldReleaseEntryStyle(entryName: BrowserEntryName, policy?: BrowserStyleReleasePolicy): boolean;
  normalizeBaseUrl(baseUrl?: string): string;
  verifyManifestIntegrity(
    rawManifest: string | Uint8Array | ArrayBuffer,
    expectedIntegrity: string
  ): Promise<void>;
  validateBrowserManifest(
    manifest: unknown,
    expectedVersionOrOptions?: string | IValidateBrowserManifestOptions,
    maybeExpectedName?: string
  ): IBrowserManifest;
  fetchBrowserManifest(
    baseUrl?: string,
    expectedVersionOrOptions?: string | IFetchBrowserManifestOptions
  ): Promise<IBrowserManifest>;
  resolveBrowserManifest(
    baseUrl?: string,
    providedManifest?: IBrowserManifest | Promise<IBrowserManifest>,
    expectedVersionOrOptions?: string | IFetchBrowserManifestOptions
  ): Promise<IBrowserManifest>;
  ensureStylesheetLoaded(href: string, integrity?: string): Promise<HTMLLinkElement>;
  acquireStylesheet(href: string, integrity?: string): Promise<(removeWhenUnused?: boolean) => void>;
  getStylesheetRefCount(href: string): number;
  ensureModulePreloaded(href: string, integrity?: string, chunkLabel?: string): Promise<void>;
  loadBrowserEntry<K extends BrowserEntryName>(
    entryName: K,
    options?: ILoadBrowserEntryOptions
  ): Promise<BrowserEntryModuleMap[K] & { manifest: IBrowserManifest }>;
  mountBrowserEntry<K extends BrowserEntryName, THandle = BrowserEntryHandleMap[K]>(
    entryName: K,
    container: HTMLElement,
    options?: IMountBrowserEntryOptions
  ): Promise<THandle>;
  resolveEntryForMount(
    type: 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards',
    mode?: 'workbench' | 'edit' | 'view'
  ): BrowserEntryName;
  mountBrowserDesigner<THandle = BrowserDesignerHandle>(
    container: HTMLElement,
    options: IMountBrowserDesignerOptions
  ): Promise<THandle>;
  createBrowserLoader(baseUrl?: string, options?: IBrowserLoaderOptions): IBrowserTypedLoader;
}

// Compile-time structural parity checks guaranteeing browser-types stay 100% synced with browser-src/*
type _AssertAssignable<TActual, TExpected> = TActual extends TExpected ? true : never;
type _CheckSheets = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/sheets').mountWorkbook>>,
  IBrowserSheetsHandle
>;
type _CheckSheetsWb = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/sheets-workbench').mountWorkbench>>,
  IBrowserSheetsWorkbenchHandle
>;
type _CheckDocs = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/docs').mountDocument>>,
  IBrowserDocsHandle
>;
type _CheckDocsWb = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/docs-workbench').mountWorkbench>>,
  IBrowserDocsWorkbenchHandle
>;
type _CheckPdfView = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/pdf').mountPdf>>,
  IBrowserPdfViewHandle
>;
type _CheckPdfWb = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/pdf-workbench').mountPdf>>,
  IBrowserPdfWorkbenchHandle
>;
type _CheckBases = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/bases').mountBase>>,
  IBrowserBasesHandle
>;
type _CheckBasesWb = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/bases-workbench').mountWorkbench>>,
  IBrowserBasesWorkbenchHandle
>;
type _CheckSlides = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/slides').mountSlides>>,
  IBrowserSlidesHandle
>;
type _CheckSlidesWb = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/slides-workbench').mountWorkbench>>,
  IBrowserSlidesWorkbenchHandle
>;
type _CheckBoards = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/boards').mountBoard>>,
  IBrowserBoardsHandle
>;
type _CheckBoardsWb = _AssertAssignable<
  Awaited<ReturnType<typeof import('../browser-src/boards-workbench').mountWorkbench>>,
  IBrowserBoardsWorkbenchHandle
>;
export type __BrowserTypeParityProof = [
  _CheckSheets,
  _CheckSheetsWb,
  _CheckDocs,
  _CheckDocsWb,
  _CheckPdfView,
  _CheckPdfWb,
  _CheckBases,
  _CheckBasesWb,
  _CheckSlides,
  _CheckSlidesWb,
  _CheckBoards,
  _CheckBoardsWb,
];
