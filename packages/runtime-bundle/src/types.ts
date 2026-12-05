import type { IDocumentData, IWorkbookData, Univer } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import type { DocIoTarget, IDocIoAdapter, IDocTemplateMetadata } from '@yudaocode/univer-docs';
import type { IDocIoModalConfig } from '@yudaocode/univer-docs-ui';
import type {
  IPdfBrowserRenderOptions,
  IPdfFailedFontEntry,
  IPdfFontSource,
  IPdfIoAdapter,
  IPdfRenderWarning,
  IPdfTableRowCapacity,
  IPdfUnitData,
  PdfCjkTextMode,
  PdfFontFailureKind,
  PdfFontFallbackPolicy,
  PdfIoTarget,
  PdfMissingGlyphPolicy,
  PdfTablePaginationMode,
  PdfZebraParityMode,
} from '@yudaocode/univer-pdfs';
import type { IPdfIoModalConfig } from '@yudaocode/univer-pdfs-ui';
import type {
  ISheetIoAdapter,
  ISheetTemplateMetadata,
  IXlsxExportOptions,
  IXlsxExportReport,
  IXlsxExportWarning,
  IXlsxFidelityDeclaration,
  SheetCellMetaLayout,
  SheetImplicitExpand,
  SheetIoTarget,
  SheetPlaceholderSyntax,
} from '@yudaocode/univer-sheets';
import type {
  BrowserSaveToken,
  IMarkSavedOptions,
  ISnapshotWithSaveToken,
} from '../browser-src/shared-hooks';
import type { ISheetIoModalConfig } from '@yudaocode/univer-sheets-ui';
import type { EmbedUnitLoader, IEmbedRegistry } from './embed-manager';

export type {
  IDocIoModalConfig,
  IPdfBrowserRenderOptions,
  IPdfFailedFontEntry,
  IPdfFontSource,
  IPdfIoModalConfig,
  IPdfRenderWarning,
  IPdfTableRowCapacity,
  ISheetIoModalConfig,
  IXlsxExportOptions,
  IXlsxExportReport,
  IXlsxExportWarning,
  IXlsxFidelityDeclaration,
  PdfCjkTextMode,
  PdfFontFailureKind,
  PdfFontFallbackPolicy,
  PdfMissingGlyphPolicy,
  PdfTablePaginationMode,
  PdfZebraParityMode,
  SheetCellMetaLayout,
  SheetImplicitExpand,
  SheetPlaceholderSyntax,
};

export type DesignerType = 'excel' | 'word' | 'pdf';
export type DesignerMode = 'workbench' | 'canvas' | 'view' | 'form' | 'fill';
export type PlaceholderSyntax = SheetPlaceholderSyntax;
export type UniverThemePreset = 'default' | 'green';
export type UniverSupportedLocale = 'zh-CN' | 'en-US';

export interface IHostDatasetField {
  key: string;
  label: string;
  type?: 'text' | 'number' | 'image' | 'qrcode' | 'barcode' | 'table';
  isListField?: boolean;
  sampleValue?: string | number;
  columns?: Array<{
    field: string;
    header: string;
    align?: 'left' | 'center' | 'right';
    widthRatio?: number;
  }>;
}

export interface IHostDatasetDefinition {
  code: string;
  name: string;
  isList?: boolean;
  fields: IHostDatasetField[];
  sampleRows?: Array<Record<string, unknown>>;
  sampleRecord?: Record<string, unknown>;
}

export interface IHostDictOption {
  label: string;
  value: string;
}

export interface IHostDictDefinition {
  dictType: string;
  name?: string;
  options: IHostDictOption[];
}

export interface IUnifiedIoWarning {
  code: string;
  message: string;
  count?: number;
}

export interface IUnifiedImportResult<TSnapshot = unknown> {
  snapshot: TSnapshot;
  warnings: IUnifiedIoWarning[];
  executedBy: 'browser' | 'server';
  fileName?: string;
}

export type HostImportReturn<TSnapshot = unknown> =
  | TSnapshot
  | {
      snapshot: TSnapshot;
      warnings?: Array<IUnifiedIoWarning | string>;
    };

export interface IUniverHostAdapter<TSnapshot = unknown> {
  datasets?: IHostDatasetDefinition[];
  dicts?: IHostDictDefinition[];
  placeholderSyntax?: PlaceholderSyntax;
  defaultIoTarget?: 'auto' | 'browser' | 'server';
  browserFormats?: { import?: string[]; export?: string[] } | boolean;
  serverFormats?: { import?: string[]; export?: string[] };
  readOnly?: boolean;
  theme?: UniverThemePreset;
  darkMode?: boolean;
  locale?: UniverSupportedLocale;
  onSave?: (snapshot: TSnapshot) => Promise<void> | void;
  onImport?: (
    file: File,
    target?: 'auto' | 'browser' | 'server',
    options?: { signal?: AbortSignal }
  ) => Promise<HostImportReturn<TSnapshot>>;
  onExport?: (params: {
    format: string;
    snapshot: TSnapshot;
    data?: Record<string, unknown>;
    target?: 'auto' | 'browser' | 'server';
    signal?: AbortSignal;
  }) => Promise<Uint8Array | ArrayBuffer | Blob | string | void>;
  renderChart?: (container: HTMLElement, chartConfig: Record<string, unknown>) => (() => void) | void;
  embedRegistry?: IEmbedRegistry;
  embedUnitLoader?: EmbedUnitLoader;
}

export interface IMountWorkbookOptions extends IUniverHostAdapter<Partial<IWorkbookData>> {
  mode?: DesignerMode;
  snapshot?: Partial<IWorkbookData>;
  metadata?: ISheetTemplateMetadata;
  ioAdapter?: ISheetIoAdapter;
  ioModal?: ISheetIoModalConfig;
  cellMetaLayout?: SheetCellMetaLayout;
  implicitExpand?: SheetImplicitExpand;
}

export interface IMountDocOptions extends IUniverHostAdapter<Partial<IDocumentData>> {
  mode?: DesignerMode;
  snapshot?: Partial<IDocumentData>;
  metadata?: IDocTemplateMetadata;
  ioAdapter?: IDocIoAdapter;
  ioModal?: IDocIoModalConfig;
}

export interface IMountPdfOptions extends IUniverHostAdapter<IPdfUnitData> {
  mode?: DesignerMode;
  snapshot?: Partial<IPdfUnitData>;
  data?: Record<string, unknown>;
  render?: IPdfBrowserRenderOptions;
  ioAdapter?: IPdfIoAdapter;
  ioModal?: IPdfIoModalConfig;
}

export type IMountDesignerOptions =
  | ({ type: 'excel' } & IMountWorkbookOptions)
  | ({ type: 'word' } & IMountDocOptions)
  | ({ type: 'pdf' } & IMountPdfOptions);

export interface IDesignerHandle<TSnapshot = unknown> {
  readonly type: DesignerType;
  readonly univer: Univer;
  readonly univerAPI: FUniver;
  readonly unitId: string;
  getSnapshot(): TSnapshot;
  getSnapshotWithSaveToken(): ISnapshotWithSaveToken<TSnapshot>;
  captureSaveToken(): BrowserSaveToken;
  loadSnapshot(snapshot: TSnapshot): Promise<void>;
  applyImportedSnapshot?(snapshot: TSnapshot): Promise<void>;
  isDirty(): boolean;
  markSaved(token?: BrowserSaveToken, options?: IMarkSavedOptions): boolean;
  onDirtyChange(listener: (dirty: boolean) => void): () => void;
  getIoCapabilities?(): unknown;
  stageImport?(
    file: File,
    options?: { target?: SheetIoTarget | DocIoTarget | PdfIoTarget; signal?: AbortSignal }
  ): Promise<IUnifiedImportResult<TSnapshot>>;
  setMode(mode: DesignerMode): Promise<void>;
  setDatasets?(datasets: IHostDatasetDefinition[]): void;
  exportFile(options?: {
    format?: string;
    target?: SheetIoTarget | DocIoTarget | PdfIoTarget;
    data?: Record<string, unknown>;
    render?: IPdfBrowserRenderOptions;
    signal?: AbortSignal;
  }): Promise<Uint8Array | string>;
  importFile(
    file: File,
    options?: { target?: SheetIoTarget | DocIoTarget | PdfIoTarget; signal?: AbortSignal }
  ): Promise<TSnapshot>;
  save(): Promise<void>;
  /** Idempotent instance teardown (returns `void` or `Promise<void>`). */
  dispose(): void | Promise<void>;
}
