export interface ISheetDatasetField {
  /** Expression key, e.g. `'order.no'` (scalar), `'#items.productName'` (vertical list), or `'#months.label'` (horizontal cross-tab) */
  key: string;
  label: string;
  isListField?: boolean;
  sampleValue?: string | number;
}

export interface ISheetDatasetGroup {
  id: string;
  name: string;
  isList?: boolean;
  fields: ISheetDatasetField[];
}

export type SheetPrintPaperPreset =
  | 'A4_PORTRAIT'
  | 'A4_LANDSCAPE'
  | 'A3_LANDSCAPE'
  | 'INVOICE_240_140'
  | 'INVOICE_240_93';

/** Kept as alias for backwards compatibility */
export type SheetPrintPaperOrientation = SheetPrintPaperPreset;

export interface ISheetDiagonalHeaderConfig {
  type: 'single' | 'double';
  /** Pipe-delimited segments, e.g. `'品类|季度'` (2 segments) or `'品类|销售额|季度'` (3 segments) */
  text: string;
  origin?: 'topLeft' | 'bottomLeft';
}

export type SheetRichRenderType = 'text' | 'qrcode' | 'barcode' | 'image' | 'cnMoney';

export type SheetBarcodeFormat =
  | 'CODE128'
  | 'EAN13'
  | 'EAN8'
  | 'UPC'
  | 'CODE39'
  | 'ITF14'
  | 'GS1_128'
  | 'DATAMATRIX'
  | 'PDF417';

export interface ISheetSparklineConfig {
  type: 'line' | 'bar' | 'winloss';
  /** A1 range of numeric values, e.g. `'C6:F6'` (row refs auto-shift during vertical list expansion) */
  dataRange: string;
  color?: string;
  negativeColor?: string;
}

export interface ISheetDrillDownConfig {
  mode: 'report' | 'url' | 'chart';
  /** Target reportCode, URL template (`https://...?no={value}`), or floating chart ID */
  target: string;
  /** Optional parameter name for the clicked cell value (default `'value'`) */
  paramName?: string;
}

export type SheetFillWidgetType =
  | 'text'
  | 'number'
  | 'money'
  | 'date'
  | 'select'
  | 'radio'
  | 'switch'
  | 'cascader'
  | 'imageUpload';

export interface ISheetCascaderOption {
  label: string;
  value: string;
  children?: ISheetCascaderOption[];
}

export interface ISheetFillCellConfig {
  editable: boolean;
  fieldKey: string;
  /** Optional alias for `fieldKey` */
  field?: string;
  widget: SheetFillWidgetType;
  required?: boolean;
  dictCode?: string;
  options?: string[];
  cascaderOptions?: ISheetCascaderOption[];
  min?: number;
  max?: number;
  regex?: string;
}

/**
 * Collapsible hierarchical tree report configuration (FineReport tree report parity).
 */
export interface ISheetTreeConfig {
  enabled: boolean;
  idField: string;
  parentIdField: string;
  indentSpaces?: number;
  defaultCollapsed?: boolean;
}

/**
 * Multi-row repeating block configuration (Chinese enterprise report `LoopBlock` / payslip / tag card parity).
 */
export interface ISheetLoopBlockConfig {
  id: string;
  sheetId?: string;
  /** 0-based inclusive start row of the repeating block */
  startRow: number;
  /** 0-based inclusive end row of the repeating block */
  endRow: number;
  /** Dataset list key, e.g. `'payslips'` */
  listKey: string;
  /** Optional blank separator rows inserted between cloned blocks */
  gapRows?: number;
}

/**
 * Per-cell enterprise report & Pro enhancement metadata stored under `cell.custom.yudaoMeta`.
 * Also compatible with top-level `cell.custom` keys (`expand`, `group`, `hideIf`) used by `ajreport`.
 */
export interface ISheetCellYudaoMeta {
  /** Expansion direction: `'v'` vertical down, `'h'` horizontal right (cross-tab), `'none'` static */
  expand?: 'v' | 'h' | 'none';
  /** Explicit FineReport-style left parent cell reference (e.g. `'A6'` or `'none'`) for multi-level nested group/detail expansion */
  leftParentCell?: string;
  /** Explicit FineReport-style top parent cell reference (e.g. `'B5'` or `'none'`) for multi-level cross headers */
  topParentCell?: string;
  /** Collapsible parent-child tree report config */
  treeConfig?: ISheetTreeConfig;
  /** Multi-row loop block span starting at this cell's row (e.g. `3` = clone 3 rows per item) */
  loopBlockSpanRows?: number;
  /** Blank separator rows inserted between multi-row loop blocks */
  loopBlockGapRows?: number;
  /** Auto-merge adjacent identical group values after expansion */
  group?: boolean;
  /** Group subtotal function — when set alongside a `group` column, inserts per-group subtotal rows */
  subtotal?: 'NONE' | 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT';
  /** Conditional row hiding rule: `'==0'`, `'<=0'`, `'<0'`, `'empty'` */
  hideIf?: string;
  /** Pad expanded detail rows with empty bordered rows to a multiple of N (pre-printed invoice forms) */
  padBlankRowsToMultipleOf?: number;
  /** Chinese-style diagonal split table header */
  diagonal?: ISheetDiagonalHeaderConfig;
  /** Inline rich cell renderer (`qrcode`, `barcode`, `image`, `cnMoney`) */
  renderType?: SheetRichRenderType;
  /** Industrial barcode symbology when `renderType === 'barcode'`. Default: `'CODE128'` */
  barcodeFormat?: SheetBarcodeFormat;
  /** Cell micro-chart sparkline configuration */
  sparkline?: ISheetSparklineConfig;
  /** Report drill-down / chart linkage trigger */
  drillDown?: ISheetDrillDownConfig;
  /** Online data entry / write-back validation & widget config */
  fillConfig?: ISheetFillCellConfig;
}

/** Alias for FineReport/Yudao cell report metadata */
export type IYudaoCellReportMeta = ISheetCellYudaoMeta;

export type SheetFloatingChartType =
  | 'bar'
  | 'stackedBar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'dualAxis'
  | 'radar'
  | 'funnel'
  | 'gauge';

export interface ISheetFloatingChart {
  id: string;
  sheetId?: string;
  title: string;
  chartType: SheetFloatingChartType;
  /** Category label range, e.g. `'B6:B9'` */
  categoryRange: string;
  /** Value series range, e.g. `'F6:F9'` */
  valueRange: string;
  left: number;
  top: number;
  width: number;
  height: number;
  palette?: string[];
  /** Active linkage filter highlighted via cell drill-down */
  activeFilterCategory?: string;
}

export interface ISheetResolvedChartData {
  categories: string[];
  series: Array<{ name: string; values: number[] }>;
}

export type SheetPivotAggFunc = 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT';

export interface ISheetPivotConfig {
  /** Optional A1 source range (defaults to full populated sheet range, row 0 = header) */
  sourceRange?: string;
  /** 0-based column indices used as Row Dimensions */
  rowDimCols: number[];
  /** 0-based column indices used as Column Dimensions */
  colDimCols: number[];
  /** 0-based column index aggregated as Measure */
  valueCol: number;
  aggFunc: SheetPivotAggFunc;
  showSubtotals?: boolean;
  targetSheetName?: string;
  /** Automatically generate a Pivot-driven floating chart on the new Pivot Sheet */
  withPivotChart?: boolean;
  pivotChartType?: SheetFloatingChartType;
}

export interface ISheetPrintConfig {
  paperOrientation: SheetPrintPaperPreset;
  /** 1-based row index (or null) to repeat as `<thead>` on every printed page */
  repeatHeaderRow: number | null;
  /** 1-based row index (or null) pinned as `<tfoot>` signature/summary tail */
  pinFooterRow?: number | null;
  showGridlines: boolean;
  /** Show dashed page-break guide lines directly on the designer canvas (FineReport parity) */
  showPageBreakLines?: boolean;
  /** Multi-column newspaper/catalog split count (`1` = normal, `2` | `3` | `4` = side-by-side split columns) */
  multiColumnCount?: 1 | 2 | 3 | 4;
  /** Number of detail rows per column before wrapping to the next split column (default `25`) */
  multiColumnRowsPerCol?: number;
  /** Word-style borderless form look (strips input chrome) */
  wordFormStyle?: boolean;
  headerTitle: string;
  showPageFooter: boolean;
  /** Starting page number offset (`Page X of Y`) */
  startPageNumber?: number;
  /** Semi-transparent tiled diagonal text watermark */
  watermarkText?: string;
  /** Physical pre-printed invoice/certificate background image URL for visual calibration */
  overlayBackgroundUrl?: string;
  /** Show background scan in designer preview, but automatically strip it during print/export */
  excludeBackgroundOnPrint?: boolean;
  /** Trim trailing blank rows & columns */
  trimBlank?: boolean;
}

export interface ISheetProtectionConfig {
  enabled: boolean;
  lockedSheet?: boolean;
  /** Allowed A1 cell/range references, e.g. `['B2:D10', 'F5']` or `'Sheet1!B2:D10'` */
  editableRanges?: string[];
  message?: string;
}

export interface ISheetPaginationOptions {
  page: number;
  pageSize: number;
  headerRows?: number;
  sheetId?: string;
}

export interface ISheetPaginationResult {
  snapshot: import('@univerjs/core').IWorkbookData;
  totalDataRows: number;
  totalPages: number;
  currentPage: number;
  pageSize: number;
  headerRows: number;
}

export interface ISheetAiCopilotContext {
  unitId?: string;
  sheetId?: string;
  activeCellRef?: string;
  datasets?: ISheetDatasetGroup[];
  snapshot?: Partial<import('@univerjs/core').IWorkbookData>;
}

export interface ISheetAiCopilotAdapter {
  name?: string;
  generateFormula?: (prompt: string, context?: ISheetAiCopilotContext) => Promise<string>;
  generateTemplate?: (
    prompt: string,
    context?: ISheetAiCopilotContext
  ) => Promise<Partial<import('@univerjs/core').IWorkbookData>>;
}

/** Alias for `ISheetAiCopilotAdapter` */
export type IAiCopilotAdapter = ISheetAiCopilotAdapter;

export interface ISheetDictOption {
  label: string;
  value: string;
}

export interface ISheetVersionSnapshot {
  id: string;
  unitId: string;
  label: string;
  author?: string;
  createdAt: string;
  summary: string;
  snapshot: import('@univerjs/core').IWorkbookData;
}

export interface ISheetTemplateMetadata {
  datasets?: ISheetDatasetGroup[];
  dicts?: Record<string, ISheetDictOption[]>;
  sampleData?: Record<string, unknown>;
  printConfig?: Partial<ISheetPrintConfig>;
  protection?: ISheetProtectionConfig;
  charts?: ISheetFloatingChart[];
  loopBlocks?: ISheetLoopBlockConfig[];
  placeholderSyntax?: 'dollar' | 'hash';
}

/** Alias for `ISheetTemplateMetadata` */
export type ISheetReportMetadata = ISheetTemplateMetadata;

export interface ISheetBoundCellInfo {
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
  cellRef: string;
  rawText: string;
  expressions: string[];
  kind: 'scalar' | 'list' | 'crossTab';
  listKey?: string;
}

export interface ISheetFillValidationError {
  sheetId: string;
  cellRef: string;
  row: number;
  col: number;
  fieldKey: string;
  message: string;
}

export interface ISheetFillValidationResult {
  valid: boolean;
  errors: ISheetFillValidationError[];
}

export interface ISheetFillSubmitPayload {
  unitId: string;
  fields: Record<string, unknown>;
  rows: Array<Record<string, unknown>>;
}

export interface ISheetFillChangeset {
  unitId?: string;
  fields: Record<string, unknown>;
  inserted: Array<Record<string, unknown>>;
  updated: Array<Record<string, unknown>>;
  deleted: Array<Record<string, unknown>>;
  rows: Array<Record<string, unknown>>;
}

export interface IImportExcelToFillOptions {
  sheetId?: string;
  headerRowIndex?: number;
  mode?: 'append' | 'replace';
  columnMapping?: Record<string, string>;
}

export interface IImportExcelToFillResult {
  snapshot: import('@univerjs/core').IWorkbookData;
  importedRowCount: number;
  validation: ISheetFillValidationResult;
}

export interface ISheetDrillDownEvent {
  unitId: string;
  sheetId: string;
  row: number;
  col: number;
  cellRef: string;
  cellValue: unknown;
  config: ISheetDrillDownConfig;
  rowValues: Record<string, unknown>;
}
