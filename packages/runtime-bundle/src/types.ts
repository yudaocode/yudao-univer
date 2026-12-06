import type { IDocumentData, IWorkbookData, Univer } from '@univerjs/core';
import type { FUniver } from '@univerjs/core/facade';
import type { BaseIoFormat, IBaseIoAdapter, IBaseUnitData } from '@yudaocode/univer-bases';
import type { IUniverBasesUIConfig } from '@yudaocode/univer-bases-ui';
import type { BoardExportFormat, IBoardIoAdapter, IBoardUnitData } from '@yudaocode/univer-boards';
import type { IUniverBoardsUIConfig } from '@yudaocode/univer-boards-ui';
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
import type { ISheetIoModalConfig } from '@yudaocode/univer-sheets-ui';
import type { ISlideIoAdapter, ISlideUnitData } from '@yudaocode/univer-slides';
import type { IUniverSlidesUIConfig } from '@yudaocode/univer-slides-ui';
import type {
  BrowserSaveToken,
  IMarkSavedOptions,
  ISnapshotWithSaveToken,
} from '../browser-src/shared-hooks';
import type {
  ICollabPresenceBarHandle,
  IMountCollabPresenceOptions,
} from './collab-presence-ui';
import type { EmbedUnitLoader, IEmbedRegistry } from './embed-manager';
import type {
  IMountWorktreeReviewOptions,
  IWorktreeReviewDrawerHandle,
} from './worktree-review-ui';

export type {
  BaseIoFormat,
  BoardExportFormat,
  IBaseIoAdapter,
  IBaseUnitData,
  IBoardIoAdapter,
  IBoardUnitData,
  IDocIoModalConfig,
  IPdfBrowserRenderOptions,
  IPdfFailedFontEntry,
  IPdfFontSource,
  IPdfIoModalConfig,
  IPdfRenderWarning,
  IPdfTableRowCapacity,
  ISheetIoModalConfig,
  ISlideIoAdapter,
  ISlideUnitData,
  IUniverBasesUIConfig,
  IUniverBoardsUIConfig,
  IUniverSlidesUIConfig,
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

export type DesignerType = 'excel' | 'word' | 'pdf' | 'bases' | 'slides' | 'boards';
export type DesignerMode = 'workbench' | 'canvas' | 'view' | 'form' | 'fill';
export type PlaceholderSyntax = SheetPlaceholderSyntax;
export type UniverThemePreset =
  | 'default'
  | 'blue'
  | 'darkBlue'
  | 'green'
  | 'orange'
  | 'purple'
  | 'red'
  | 'yellow'
  | 'defaultTheme'
  | 'blueTheme'
  | 'darkBlueTheme'
  | 'greenTheme'
  | 'orangeTheme'
  | 'purpleTheme'
  | 'redTheme'
  | 'yellowTheme';
export type UniverSupportedLocale =
  | 'en-US'
  | 'fr-FR'
  | 'zh-CN'
  | 'ru-RU'
  | 'zh-TW'
  | 'zh-HK'
  | 'vi-VN'
  | 'fa-IR'
  | 'ja-JP'
  | 'ko-KR'
  | 'es-ES'
  | 'ca-ES'
  | 'sk-SK'
  | 'pt-BR'
  | 'de-DE'
  | 'it-IT'
  | 'id-ID'
  | 'pl-PL'
  | 'ar-SA';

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
  /** Optional Worktree Visual Diff Review floating trigger + slide-out drawer overlay */
  enableWorktreeReview?: boolean | IMountWorktreeReviewOptions<TSnapshot>;
  /** Optional real-time collaboration presence bar + live snapshot sync overlay */
  collab?: IMountCollabPresenceOptions<TSnapshot>;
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

export interface IMountBasesOptions extends IUniverHostAdapter<IBaseUnitData> {
  mode?: DesignerMode;
  snapshot?: Partial<IBaseUnitData>;
  ioAdapter?: IBaseIoAdapter;
  defaultOpenInspector?: boolean;
}

export interface IMountSlidesOptions extends IUniverHostAdapter<ISlideUnitData> {
  mode?: DesignerMode;
  snapshot?: Partial<ISlideUnitData>;
  data?: Record<string, unknown>;
  ioAdapter?: ISlideIoAdapter;
  defaultOpenInspector?: boolean;
  defaultZoom?: number;
}

export interface IMountBoardsOptions extends IUniverHostAdapter<IBoardUnitData> {
  mode?: DesignerMode;
  snapshot?: Partial<IBoardUnitData>;
  ioAdapter?: IBoardIoAdapter;
  defaultOpenInspector?: boolean;
}

export type IMountDesignerOptions =
  | ({ type: 'excel' } & IMountWorkbookOptions)
  | ({ type: 'word' } & IMountDocOptions)
  | ({ type: 'pdf' } & IMountPdfOptions)
  | ({ type: 'bases' } & IMountBasesOptions)
  | ({ type: 'slides' } & IMountSlidesOptions)
  | ({ type: 'boards' } & IMountBoardsOptions);

export interface IDesignerHandle<TSnapshot = unknown> {
  readonly type: DesignerType;
  readonly univer: Univer;
  readonly univerAPI: FUniver;
  readonly unitId: string;
  readonly worktreeReview?: IWorktreeReviewDrawerHandle<TSnapshot>;
  readonly collabBar?: ICollabPresenceBarHandle<TSnapshot>;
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
