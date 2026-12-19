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

export type SheetPrintPaperSize = 'A4' | 'A3' | 'A5' | 'Letter' | 'Legal' | 'B5';

export type SheetPrintPaperPreset =
  | 'A4_PORTRAIT'
  | 'A4_LANDSCAPE'
  | 'A3_LANDSCAPE'
  | 'INVOICE_240_140'
  | 'INVOICE_240_93';

/** Paper preset or OOXML orientation (`'portrait' | 'landscape'`) */
export type SheetPrintPaperOrientation = SheetPrintPaperPreset | 'portrait' | 'landscape';

export interface ISheetDiagonalHeaderConfig {
  type: 'single' | 'double';
  /** Pipe-delimited segments, e.g. `'品类|季度'` (2 segments) or `'品类|销售额|季度'` (3 segments) */
  text: string;
  origin?: 'topLeft' | 'bottomLeft';
}

export type SheetRichRenderType =
  | 'text'
  | 'qrcode'
  | 'barcode'
  | 'image'
  | 'cnMoney'
  | 'progress'
  | 'rate'
  | 'tag';

export type SheetCellFilterOperator =
  | '=='
  | '!='
  | '>'
  | '>='
  | '<'
  | '<='
  | 'in'
  | 'notIn'
  | 'like'
  | 'contains';

export interface ISheetCellDatasetFilterCondition {
  id?: string;
  property: string;
  operator: SheetCellFilterOperator;
  value: unknown;
  join?: 'and' | 'or';
}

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

export const YUDAO_SHEETS_SPARKLINES = 'YUDAO_SHEETS_SPARKLINES';
export const YUDAO_SHEETS_OUTLINES = 'YUDAO_SHEETS_OUTLINES';
export const YUDAO_SHEETS_SHAPES = 'YUDAO_SHEETS_SHAPES';
export const YUDAO_SHEETS_PIVOTS = 'YUDAO_SHEETS_PIVOTS';
export const YUDAO_SHEETS_CHARTS = 'YUDAO_SHEETS_CHARTS';
export const YUDAO_SHEETS_SCENARIOS = 'YUDAO_SHEETS_SCENARIOS';
export const YUDAO_SHEETS_MACROS = 'YUDAO_SHEETS_MACROS';
export const YUDAO_SHEETS_SLICERS = 'YUDAO_SHEETS_SLICERS';
export const YUDAO_SHEETS_TIMELINES = 'YUDAO_SHEETS_TIMELINES';
export const YUDAO_SHEETS_NAMED_FUNCTIONS = 'YUDAO_SHEETS_NAMED_FUNCTIONS';
export const YUDAO_SHEETS_FILTER_VIEWS = 'YUDAO_SHEETS_FILTER_VIEWS';
export const YUDAO_SHEETS_DRAWING_COMMENTS = 'YUDAO_SHEETS_DRAWING_COMMENTS';

export interface ISheetSparklineConfig {
  /** Optional stable sparkline group identifier */
  groupId?: string;
  type: 'line' | 'bar' | 'column' | 'winLoss' | 'winloss' | 'pie';
  /** A1 range of numeric values, e.g. `'C6:F6'` or `'Sheet1!A1:D1'` (row refs auto-shift during vertical list expansion) */
  dataRange: string;
  /** Target cell A1 coordinate (`<xm:sqref>`), e.g. `'E1'` */
  location?: string;
  /** Target cell A1 coordinate (`<xm:sqref>`), e.g. `'E1'` */
  locationRef?: string;
  /** Alias for `locationRef` (`<xm:sqref>`) */
  sqref?: string;
  /** Optional worksheet subUnitId when stored in a flat resource list */
  sheetId?: string;
  color?: string;
  /** OOXML `<x14:colorSeries>` alias for `color` */
  colorSeries?: string;
  negativeColor?: string;
  /** OOXML `<x14:colorNegative>` alias for `negativeColor` */
  colorNegative?: string;
  markerColor?: string;
  /** OOXML `<x14:colorMarkers>` alias for `markerColor` */
  colorMarkers?: string;
  colorHigh?: string;
  colorLow?: string;
  colorFirst?: string;
  colorLast?: string;
  colorAxis?: string;
  displayXAxis?: boolean;
  displayHidden?: boolean;
  markers?: boolean;
  showHighPoint?: boolean;
  showLowPoint?: boolean;
  showFirstPoint?: boolean;
  showLastPoint?: boolean;
  /** Sparkline line stroke width */
  lineWidth?: number;
  lineWeight?: number;
  /** Sparkline theme type */
  themeType?: string;
  /** Extra group configuration stored via `FSparklineGroup.setConfig` */
  groupConfig?: Record<string, unknown>;
  proConfig?: Record<string, unknown>;
}

/** Alias for `ISheetSparklineConfig` */
export type ISheetSparklineEntry = ISheetSparklineConfig;

export interface ISheetDrillDownConfig {
  mode: 'report' | 'url' | 'chart';
  /** Target reportCode, URL template (`https://...?no={value}`), or floating chart ID */
  target: string;
  /** Optional parameter name for the clicked cell value (default `'value'`) */
  paramName?: string;
}

export type SheetFillWidgetType =
  | 'text'
  | 'textarea'
  | 'number'
  | 'money'
  | 'date'
  | 'datetime'
  | 'time'
  | 'select'
  | 'checkboxGroup'
  | 'radio'
  | 'switch'
  | 'cascader'
  | 'treeSelect'
  | 'userPicker'
  | 'deptPicker'
  | 'rolePicker'
  | 'location'
  | 'imageUpload'
  | 'fileUpload'
  | 'color';

export type SheetValidatorPreset =
  | 'idCard'
  | 'mobile'
  | 'creditCode'
  | 'plateNumber'
  | 'email'
  | 'postalCode';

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
  /** Built-in Chinese enterprise validation preset (`idCard`, `mobile`, `creditCode`, `plateNumber`, `email`, `postalCode`) */
  validatorPreset?: SheetValidatorPreset;
  /** Enforce in-sheet and async backend uniqueness check (`onCheckUnique`) */
  unique?: boolean;
  /** Optional alias for `unique` */
  checkUnique?: boolean;
}

/** Alias for `ISheetFillCellConfig` */
export type ISheetCellFillConfig = ISheetFillCellConfig;

export type SheetCalcExcludeMode = 'negatives' | 'zeros' | 'all';

export interface ISheetDataAlertRule {
  operator: '>' | '>=' | '<' | '<=' | '==' | '!=' | 'contains';
  threshold: number | string;
  fontColor?: string;
  bgColor?: string;
  bold?: boolean;
  scope?: 'cell' | 'row';
}

/**
 * Collapsible hierarchical tree report configuration.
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
  /** Optional 0-based inclusive start column of a card block (auto-detected when omitted) */
  startCol?: number;
  /** Optional 0-based inclusive end column of a card block (auto-detected when omitted) */
  endCol?: number;
  /** Dataset list key, e.g. `'payslips'` or `'orders'` */
  listKey: string;
  /** Optional blank separator rows inserted between cloned blocks */
  gapRows?: number;
  /** Nested sub-array property name inside each master item (e.g. `'items'` for batch order/voucher printing) */
  subListField?: string;
  /** Flat relational detail list key in `data[detailListKey]`, matched via `masterKeyField` == `detailForeignKeyField` */
  detailListKey?: string;
  /** Primary key field on each master item when joining with `detailListKey` */
  masterKeyField?: string;
  /** Foreign key field on each detail item in `data[detailListKey]` */
  detailForeignKeyField?: string;
  /** When `>= 2`, tiles repeating card blocks left-to-right across `tileColumns` columns before wrapping to a new row band */
  tileColumns?: number;
  /** Blank gap columns inserted between horizontal card tiles (default `0`) */
  tileGapCols?: number;
}

export type SheetCellMetaLayout = 'nested' | 'flat';
export type SheetPlaceholderSyntax = 'dollar' | 'hash';
export type SheetImplicitExpand = 'none' | 'v';

/**
 * Per-cell enterprise report & BI enhancement metadata stored under `cell.custom.yudaoMeta` (`cellMetaLayout: 'nested'`)
 * or top-level `cell.custom` keys `expand`, `group`, `hideIf`, `auto` (`cellMetaLayout: 'flat'`).
 */
export interface ISheetCellYudaoMeta {
  /** Expansion direction: `'v'` vertical down, `'h'` horizontal right (cross-tab), `'none'` static */
  expand?: 'v' | 'h' | 'none';
  /** Static companion cell auto-follow expansion flag (synced with `cell.custom.auto`) */
  auto?: boolean;
  /** Explicit left parent cell reference (e.g. `'A6'`, `'root'`, or `'none'`) for multi-level nested group/detail expansion */
  leftParentCell?: string;
  /** Explicit top parent cell reference (e.g. `'B5'`, `'root'`, or `'none'`) for multi-level cross headers */
  topParentCell?: string;
  /** Optional sort order when expanding dataset values or groups (`'asc' | 'desc' | 'none'`) */
  sortOrder?: 'asc' | 'desc' | 'none';
  /** Independent column-band expansion zone identifier so side-by-side list sub-tables expand without shifting adjacent zones */
  zoneId?: string;
  /** Marks this bound list cell/column band to expand independently within its own column zone */
  independentZone?: boolean;
  /** Zone expansion mode (`'independent'` isolates expansion to the sub-table's column band) */
  zoneMode?: 'shared' | 'independent';
  /** Auto-incrementing 1-based row serial number (`1, 2, 3...`), resetting per group when grouped */
  autoSeq?: boolean;
  /** Optional explicit group reset field or cell reference for `autoSeq` / `=SEQ(...)` */
  seqResetKey?: string;
  /** Collapsible parent-child tree report config */
  treeConfig?: ISheetTreeConfig;
  /** Multi-row loop block span starting at this cell's row (e.g. `3` = clone 3 rows per item) */
  loopBlockSpanRows?: number;
  /** Blank separator rows inserted between multi-row loop blocks */
  loopBlockGapRows?: number;
  /** Horizontal tile column count when cell-configured `loopBlockSpanRows` is used */
  loopBlockTileColumns?: number;
  /** Blank gap columns between horizontal tiles when `loopBlockTileColumns >= 2` */
  loopBlockTileGapCols?: number;
  /** Nested sub-array field name inside each master item for cell-configured LoopBlock */
  loopBlockSubListField?: string;
  /** Auto-merge adjacent identical group values after expansion */
  group?: boolean;
  /** Group subtotal function — when set alongside a `group` column, inserts per-group subtotal rows */
  subtotal?: 'NONE' | 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT';
  /** Conditional row hiding rule: `'==0'`, `'<=0'`, `'<0'`, `'empty'` */
  hideIf?: string;
  /** Pad expanded detail rows with empty bordered rows to a multiple of N (pre-printed invoice forms) */
  padBlankRowsToMultipleOf?: number;
  /** Exclude negative values, zero values, or the cell entirely from `SUM` / `AVERAGE` aggregations */
  calcExclude?: SheetCalcExcludeMode;
  /** Conditional cell or whole-row warning/alert style rules evaluated during dataset compilation */
  alertRules?: ISheetDataAlertRule[];
  /** Chinese-style diagonal split table header */
  diagonal?: ISheetDiagonalHeaderConfig;
  /** Inline rich cell renderer (`qrcode`, `barcode`, `image`, `cnMoney`, `progress`, `rate`, `tag`) */
  renderType?: SheetRichRenderType;
  /** Industrial barcode symbology when `renderType === 'barcode'`. Default: `'CODE128'` */
  barcodeFormat?: SheetBarcodeFormat;
  /** ISO/IEC 18004 QR error correction level when `renderType === 'qrcode'`. Default: `'M'` */
  qrErrorLevel?: 'L' | 'M' | 'Q' | 'H';
  /** Center logo image URL or `data:image/*` URI composited onto QR code (auto-upgrades ECC to `'H'`) */
  qrLogoDataUrl?: string;
  /** Center logo box ratio relative to QR matrix width (default `0.22`, clamped `0.12..0.28`) */
  qrLogoSizeRatio?: number;
  /** Progress bar fill color when `renderType === 'progress'` (default `'#2C53F1'`) */
  progressColor?: string;
  /** Progress bar track color when `renderType === 'progress'` (default `'#EEEFF1'`) */
  progressTrackColor?: string;
  /** Show percentage label alongside progress bar when `renderType === 'progress'` (default `true`) */
  progressShowText?: boolean;
  /** Maximum star count when `renderType === 'rate'` (default `5`) */
  rateMax?: number;
  /** Active star fill color when `renderType === 'rate'` (default `'#F59E0B'`) */
  rateColor?: string;
  /** Pill tag accent color when `renderType === 'tag'` (default `'#2C53F1'`) */
  tagColor?: string;
  /** Show human-readable value text beneath 1D barcodes */
  showBarcodeText?: boolean;
  /** Foreground bar/module color (default `'#000000'`) */
  barcodeColor?: string;
  /** Background color behind barcode/QR (default `'#FFFFFF'`) */
  barcodeBgColor?: string;
  /** Cell micro-chart sparkline configuration */
  sparkline?: ISheetSparklineConfig;
  /** Report drill-down / chart linkage trigger */
  drillDown?: ISheetDrillDownConfig;
  /** Parameterized drill-down hyperlink rule attached to cell */
  drillLink?: ISheetDrillLink;
  /** Dynamic cell condition property rules attached directly to cell */
  conditionProperties?: ISheetConditionPropertyRule[];
  /** Per-cell dataset slice filter conditions (supports `$param.xxx` substitution) */
  cellFilterConditions?: ISheetCellDatasetFilterCondition[];
  /** Custom value/range group bucketing definitions for grouped expansion */
  customGroupBuckets?: ISheetCustomGroupBucket[];
  /** Optional source field name evaluated for `customGroupBuckets` (defaults to bound field) */
  customGroupSourceField?: string;
  /** Online data entry / write-back validation & widget config */
  fillConfig?: ISheetFillCellConfig;
}

/** Alias for enterprise cell report metadata */
export type IYudaoCellReportMeta = ISheetCellYudaoMeta;

export type SheetFloatingChartType =
  // 1. Column & Bar (12)
  | 'column'
  | 'columnStacked'
  | 'columnPercentStacked'
  | 'column3d'
  | 'columnStacked3d'
  | 'columnPercentStacked3d'
  | 'bar'
  | 'barStacked'
  | 'barPercentStacked'
  | 'bar3d'
  | 'barStacked3d'
  | 'barPercentStacked3d'
  // 2. Line & Area (13)
  | 'line'
  | 'lineStacked'
  | 'linePercentStacked'
  | 'lineSmooth'
  | 'lineStackedSmooth'
  | 'linePercentStackedSmooth'
  | 'line3d'
  | 'area'
  | 'areaStacked'
  | 'areaPercentStacked'
  | 'area3d'
  | 'areaStacked3d'
  | 'areaPercentStacked3d'
  // 3. Pie & Donut (5)
  | 'pie'
  | 'doughnut'
  | 'pieOfPie'
  | 'barOfPie'
  | 'pie3d'
  // 4. Scatter, Bubble, Radar, Combo (4)
  | 'scatter'
  | 'bubble'
  | 'radar'
  | 'combo'
  // 5. Statistical (4)
  | 'histogram'
  | 'boxplot'
  | 'pareto'
  | 'candlestick'
  // 6. Hierarchical & Flow (4)
  | 'treemap'
  | 'sunburst'
  | 'funnel'
  | 'waterfall'
  // 7. Relational (3)
  | 'relation'
  | 'sankey'
  | 'chord'
  // 8. Heatmap, WordCloud, Gauge (3)
  | 'heatmap'
  | 'wordcloud'
  | 'gauge'
  // Backward-compatible legacy aliases
  | 'stackedBar'
  | 'horizontalBar'
  | 'dualAxis'
  | 'rose';

/** Alias for `SheetFloatingChartType` (45 enterprise SVG chart types + legacy aliases) */
export type SheetChartType = SheetFloatingChartType;

export type SheetChartTrendlineType =
  | 'none'
  | 'linear'
  | 'movingAverage'
  | 'movingAvg'
  | 'exponential'
  | 'polynomial';

export interface ISheetChartTrendlineObject {
  type: 'linear' | 'exponential' | 'polynomial' | 'movingAvg' | 'movingAverage';
  order?: number;
  period?: number;
  displayEquation?: boolean;
  displayRSqr?: boolean;
}

export interface ISheetChartErrorBarConfig {
  seriesIndex: number;
  direction?: 'x' | 'y';
  type?: 'both' | 'plus' | 'minus';
  valueType: 'percentage' | 'fixed' | 'stdev' | 'fixedVal' | 'stdDev';
  value?: number;
}

export interface ISheetChartErrorBarsShorthand {
  type: 'percentage' | 'fixedVal' | 'stdDev' | 'fixed' | 'stdev';
  value?: number;
  direction?: 'x' | 'y';
  barType?: 'both' | 'plus' | 'minus';
}

export interface ISheetChartThreeDConfig {
  rotX?: number;
  rotY?: number;
  perspective?: number;
  gapDepth?: number;
}

export type SheetChartLegendPosition = 'right' | 'top' | 'bottom' | 'left' | 'topRight';

export type SheetChartLegendPositionInput =
  | SheetChartLegendPosition
  | 'b'
  | 't'
  | 'l'
  | 'r'
  | 'none';

export type SheetChartDataLabelPosition =
  | 'bestFit'
  | 'b'
  | 'ctr'
  | 'inBase'
  | 'inEnd'
  | 'l'
  | 'outEnd'
  | 'r'
  | 't';

export interface ISheetChartDataLabels {
  showVal?: boolean;
  showCatName?: boolean;
  showSerName?: boolean;
  showPercent?: boolean;
  showLegendKey?: boolean;
  position?: SheetChartDataLabelPosition;
}

export interface ISheetChartSeries {
  /** Literal series title (`<c:tx><c:v>...</c:v></c:tx>`) when `nameRef` is not used */
  name?: string;
  /** Cell A1 ref for series title (`<c:tx><c:strRef><c:f>...</c:f></c:strRef></c:tx>`); `null` or `''` suppresses `<c:tx>` */
  nameRef?: string | null;
  /** Optional per-series category range (`<c:cat>`); defaults to `chart.categoryRange` */
  categoryRange?: string;
  /** Single-column or single-row A1 range for `<c:val>` */
  valueRange: string;
  /** Optional series hex color (`#RRGGBB` or `RRGGBB`) */
  color?: string;
  /** Per-series smooth curve flag on `<c:lineChart>` (`<c:smooth val="1|0"/>`) */
  smooth?: boolean;
  /** Optional series fill opacity (`0..1`) */
  fillOpacity?: number;
  /** Optional per-data-point color/opacity overrides keyed by 0-based data point index */
  dataPoints?: Record<number, { color?: string; fillOpacity?: number }>;
  /** Per-series marker visibility on `<c:lineChart>` */
  showMarker?: boolean;
  /** Per-series data label configuration (`<c:dLbls>`) */
  dataLabels?: ISheetChartDataLabels;
  /** Optional X-value range for `<c:scatterChart>` / `<c:bubbleChart>` */
  xValueRange?: string;
  /** Optional bubble size range for `<c:bubbleChart>` (`<c:bubbleSize>`) */
  bubbleSizeRange?: string;
}

export interface ISheetFloatingChart {
  id: string;
  sheetId?: string;
  /** Optional source worksheet ID (used by dedicated Chart Sheets or cross-sheet charts) */
  sourceSheetId?: string;
  /** Marks a full-tab dedicated Chart Sheet chart */
  isChartSheet?: boolean;
  /** Marks the primary chart created with a Chart Sheet */
  isPrimaryChart?: boolean;
  title: string;
  chartType: SheetFloatingChartType;
  /** Original Pro ChartTypeString when created via typed builder */
  proChartType?: string;
  /** Category label range, e.g. `'B6:B9'` */
  categoryRange: string;
  /** Value series range, e.g. `'F6:F9'` */
  valueRange: string;
  /** Optional combined data range reference (`'Sheet1'!$A$1:$C$5`) */
  dataRange?: string;
  left: number;
  top: number;
  width: number;
  height: number;
  palette?: string[];
  /** Smooth curve flag on line charts (`<c:smooth val="1|0"/>`) */
  smooth?: boolean;
  /** Legend visibility (`true` default; `false` omits `<c:legend>`) */
  showLegend?: boolean;
  /** Legend dock position (`'right'` default -> `r | t | b | l | tr`, or `'none'` to hide) */
  legendPosition?: SheetChartLegendPositionInput;
  /** Whether legend overlays the plot area (`<c:overlay val="1"/>`) */
  legendOverlay?: boolean;
  /** Series slicing orientation for rectangular `valueRange` (`'columns'` default) */
  seriesOrientation?: 'columns' | 'rows';
  /** Whether series have an implicit adjacent header cell (`false` suppresses implicit `<c:tx>` lookup) */
  hasSeriesHeader?: boolean;
  /** Explicit per-series definitions; takes precedence when non-empty while keeping `categoryRange` & `valueRange` populated */
  series?: ISheetChartSeries[];
  /** 0-based series indices plotted against the right secondary value axis (dual-axis / combo charts) */
  secondarySeriesIndices?: number[];
  /** 0-based series indices rendered as line series in `<c:barChart>` + `<c:lineChart>` combo charts */
  comboLineSeriesIndices?: number[];
  /** Chart-level data label configuration (`<c:dLbls>`) */
  dataLabels?: ISheetChartDataLabels;
  /** Shorthand boolean toggle for displaying numeric data labels */
  showDataLabels?: boolean;
  /** Optional linked PivotTable ID (`ISheetPivotConfig.id`) for dynamic PivotChart refresh */
  pivotId?: string;
  /** Active linkage filter highlighted via cell or series click */
  activeFilterCategory?: string;
  /** Optional drill-down target triggered when clicking a chart series/item */
  drillDown?: ISheetDrillDownConfig;
  /** Optional statistical trendline overlay (string shorthand or structured OOXML spec) */
  trendline?: SheetChartTrendlineType | ISheetChartTrendlineObject;
  /** Optional per-series or chart-level error bar whiskers */
  errorBars?: ISheetChartErrorBarConfig[] | ISheetChartErrorBarsShorthand;
  /** Value axis scaling mode (`'linear'` default or `'log'`) */
  yAxisScale?: 'linear' | 'log';
  /** Alias for `yAxisScale` (`'linear'` default or `'log'`) */
  valueAxisScale?: 'linear' | 'log';
  /** Logarithmic axis base (default `10`, clamped to `2..1000`, skips `<= 0` points) */
  logBase?: number;
  /** Alias for `logBase` (default `10`, clamped to `2..1000`, skips `<= 0` points) */
  valueAxisLogBase?: number;
  /** Isometric 3D projection parameters */
  threeD?: ISheetChartThreeDConfig;
  /** Multi-column category field indices */
  categoryFields?: number[];
  /** Render hierarchical multi-level category labels */
  multiLevelCategoryAxis?: boolean;
  /** Alias for `multiLevelCategoryAxis` (grouped multi-level category brackets) */
  multiLevelCategories?: boolean;
  /** Plot visible cells only (`true` default; when `false`, includes `hd === 1` hidden rows) */
  plotVisibleOnly?: boolean;
  /** Radar grid shape (`'polygon'` default or `'circle'`) */
  radarShape?: 'polygon' | 'circle';
  /** Fill radar series polygon interior (`true` default) */
  radarFill?: boolean;
  /** XLSX drawing anchor kind kept for native chart round-trip (`'oneCell'` default) */
  anchorType?: 'oneCell' | 'twoCell';
  /** Optional subtitle text or spec */
  subtitle?: string;
  /** Registered chart theme name */
  theme?: string;
  /** Chart appearance specification (background, border, font) */
  appearance?: Record<string, unknown>;
  /** Chart z-order index among floating elements on the worksheet */
  zIndex?: number;
  /** Explicit 0-based value field indices within `dataRange` */
  valueFields?: number[];
  /** Per-series independent category column mapping */
  seriesToCategory?: Record<number, number[]> | { enabled: boolean; categoryName?: string } | Record<string, any>;
  /** Full Pro builder spec / config metadata preserved across `toBuilder()` & `update()` */
  proSpec?: Record<string, unknown>;
  /** Thread comments attached to this chart */
  comments?: Array<Record<string, unknown>>;
}

/** Alias for `ISheetFloatingChart` */
export type ISheetChartConfig = ISheetFloatingChart;

export interface ISheetCategoryAxisGroup {
  label: string;
  startIndex: number;
  endIndex: number;
  children: string[];
}

export interface ISheetResolvedChartData {
  categories: string[];
  series: Array<{ name: string; values: number[] }>;
  categoryGroups?: ISheetCategoryAxisGroup[];
}

export type SheetPivotAggFunc =
  | 'SUM'
  | 'COUNT'
  | 'COUNTA'
  | 'AVG'
  | 'MAX'
  | 'MIN'
  | 'PRODUCT'
  | 'STDEV'
  | 'STDEVP'
  | 'VAR'
  | 'VARP'
  | 'sum'
  | 'count'
  | 'counta'
  | 'avg'
  | 'max'
  | 'min'
  | 'product'
  | 'stdev'
  | 'stdevp'
  | 'var'
  | 'varp';

export type SheetPivotValueShowAs =
  | 'normal'
  | 'percentOfGrandTotal'
  | 'percentOfRow'
  | 'percentOfRowTotal'
  | 'percentOfColumn'
  | 'percentOfColumnTotal'
  | 'runningTotal'
  | 'rankAsc'
  | 'rankDesc'
  | 'diffFromPrev';

export type SheetPivotDateGroupBy = 'year' | 'quarter' | 'month';

export interface ISheetPivotNumberGroup {
  start: number;
  end: number;
  step: number;
}

export interface ISheetPivotCalculatedField {
  name: string;
  formula: string;
}

export interface ISheetPivotCalculatedItem {
  fieldColumn: number | string;
  itemName: string;
  formula: string;
}

export interface ISheetPivotValueField {
  /** 0-based source column index (resolved from `field` header name when omitted) */
  colIndex?: number;
  /** Source column header name or 0-based index */
  field?: string | number;
  /** Display name in pivot output / OOXML `<dataField name="..."/>` */
  name?: string;
  aggFunc: SheetPivotAggFunc;
  /** Per-field value display calculation mode */
  showValuesAs?: SheetPivotValueShowAs;
  /** Alias for `showValuesAs` */
  valueShowAs?: SheetPivotValueShowAs;
  /** Optional number format pattern for value field display */
  numberFormat?: string;
}

export interface ISheetPivotFilterField {
  /** 0-based source column index (resolved from `field` header name when omitted) */
  colIndex?: number;
  /** Source column header name or 0-based index */
  field?: string | number;
  /** Allowed filter item strings (empty / undefined = all values) */
  selectedValues?: string[];
}

export interface ISheetPivotConfig {
  /** Unique PivotTable identifier (used by `YUDAO_SHEETS_PIVOTS` and `ISheetChartConfig.pivotId`) */
  id?: string;
  /** PivotTable name (`<pivotTableDefinition name="..."/>`) */
  name?: string;
  /** Optional A1 source range, e.g. `'Sheet1!A1:E20'` or `'A1:E20'` (defaults to full populated sheet range, row 0 = header) */
  sourceRange?: string;
  /** Source worksheet ID when `sourceRange` is unqualified */
  sourceSheetId?: string;
  /** Target worksheet ID where the PivotTable is placed */
  targetSheetId?: string;
  /** 0-based top-left anchor row on `targetSheetId` (default `0`) */
  targetRow?: number;
  /** 0-based top-left anchor column on `targetSheetId` (default `0`) */
  targetCol?: number;
  anchorRow?: number;
  anchorCol?: number;
  anchorCell?: string;
  /** Row quadrant fields (header names or 0-based column indices) */
  rowFields?: Array<string | number>;
  /** Column quadrant fields (header names or 0-based column indices) */
  columnFields?: Array<string | number>;
  /** Values quadrant field specs (`sum`, `count`, `avg`, `max`, `min`, etc.) */
  valueFields?: ISheetPivotValueField[];
  /** Filters quadrant (`<pageFields>`) field specs */
  filterFields?: ISheetPivotFilterField[];
  /** 0-based column indices used as Row Dimensions */
  rowDimCols?: number[];
  /** 0-based column indices used as Column Dimensions */
  colDimCols?: number[];
  /** 0-based column index aggregated as primary Measure */
  valueCol?: number;
  aggFunc?: SheetPivotAggFunc;
  valueShowAs?: SheetPivotValueShowAs;
  dateGroupBy?: SheetPivotDateGroupBy;
  numberGroup?: ISheetPivotNumberGroup;
  showSubtotals?: boolean;
  targetSheetName?: string;
  /** Automatically generate a Pivot-driven floating chart on the new Pivot Sheet */
  withPivotChart?: boolean;
  pivotChartType?: SheetFloatingChartType;
  /** Calculated fields computed per group from summed source field totals, e.g. `{ name: '毛利率', formula: 'profit / amount' }` */
  calculatedFields?: ISheetPivotCalculatedField[];
  /** Calculated dimension items derived from sibling dimension members, e.g. `{ fieldColumn: 'Quarter', itemName: 'H1 Total', formula: 'Q1 + Q2' }` */
  calculatedItems?: ISheetPivotCalculatedItem[];
  /** Report layout (`'compact' | 'outline' | 'tabular'`) */
  layout?: string;
  /** Pivot table options (`allowMultipleFilters`, etc.) */
  options?: Record<string, unknown>;
  /** Date grouping mode (`'Legacy' | 'ExcelLike'`) */
  dateGroupingMode?: string;
  /** Value position (`'None' | 'Column' | 'Row'`) and index */
  valuePosition?: { position: string; index: number };
  /** Per-field custom settings, sorts, manual filters, value filters, date filters, showDataAs, groups */
  proFieldSettings?: Record<string, Record<string, unknown>>;
  proLayout?: string;
  proOptions?: Record<string, unknown>;
  proShowDataAs?: Record<string, unknown>;
  proFilters?: Record<string, unknown>;
  proGroupConfigs?: Record<string, unknown>;
}

export interface ISheetPivotProvenance {
  sourceSheetId: string;
  config: ISheetPivotConfig;
}

export type SheetSlicerSelectionMode = 'include' | 'exclude';

export interface ISheetSlicerItem {
  value: string;
  selected: boolean;
  count: number;
}

export interface ISheetSlicerItemsResult {
  items: ISheetSlicerItem[];
  total: number;
  start: number;
  count: number;
}

export interface ISheetSlicerConfig {
  id: string;
  sheetId: string;
  sourceSheetId?: string;
  drawingId?: string;
  title: string;
  caption?: string;
  sourceRange: string;
  columnIndex: number;
  fieldId?: string;
  fieldName?: string;
  selectionMode?: SheetSlicerSelectionMode;
  selectedValues?: string[];
  columns?: number;
  left: number;
  top: number;
  width: number;
  height: number;
  tableId?: string;
  pivotId?: string;
  pivotChartId?: string;
  linkedPivotSheetId?: string;
  linkedChartId?: string;
  name?: string;
  style?: string;
  styleName?: string;
  showCaption?: boolean;
  lockedPosition?: boolean;
  rowHeight?: number;
  startItem?: number;
  zIndex?: number;
  cacheId?: string;
  cacheOptions?: Record<string, unknown>;
  connections?: any;
  typedSelection?: Record<string, unknown>;
  placement?: Record<string, unknown>;
}

export type SheetTimelineGranularity = 'year' | 'quarter' | 'month' | 'day';
export type SheetTimelineGranularityUpper = 'YEAR' | 'QUARTER' | 'MONTH' | 'DAY';
export type SheetTimelineGranularityInput =
  | SheetTimelineGranularity
  | SheetTimelineGranularityUpper;

export interface ISheetTimelineBucket {
  key: string;
  label: string;
  startIso: string;
  endIso: string;
  active: boolean;
  recordCount: number;
}

export interface ISheetTimelineConfig {
  id: string;
  sheetId: string;
  sourceSheetId?: string;
  drawingId?: string;
  title: string;
  caption?: string;
  sourceRange: string;
  dateColumnIndex: number;
  fieldId?: string;
  dateFieldName?: string;
  granularity: SheetTimelineGranularity;
  startDate?: string;
  endDate?: string;
  left: number;
  top: number;
  width: number;
  height: number;
  pivotId?: string;
  pivotChartId?: string;
  linkedPivotSheetId?: string;
  linkedChartId?: string;
  name?: string;
  style?: string;
  styleName?: string;
  selectionLevel?: SheetTimelineGranularity | string;
  scrollPosition?: number;
  showHeader?: boolean;
  showHorizontalScrollbar?: boolean;
  showSelectionLabel?: boolean;
  showTimeLevel?: boolean;
  useWholeDay?: boolean;
  startSerial?: number;
  endSerial?: number;
  zIndex?: number;
  cacheId?: string;
  connections?: any;
  dateCondition?: Record<string, unknown>;
  placement?: Record<string, unknown>;
}

export interface ISheetOutlineGroup {
  id: string;
  sheetId: string;
  dimension: 'row' | 'column';
  startIndex: number;
  endIndex: number;
  level: number;
  collapsed?: boolean;
}

export type SheetFloatingShapeType =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'diamond'
  | 'arrow'
  | 'rightArrow'
  | 'callout'
  | 'wedgeRoundRectCallout'
  | 'line'
  | 'connector';

export interface ISheetFloatingShape {
  id: string;
  sheetId: string;
  shapeType: SheetFloatingShapeType;
  text?: string;
  formula?: string;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  textColor?: string;
  fontSize?: number;
  left: number;
  top: number;
  width: number;
  height: number;
  /** Clockwise rotation angle in degrees (`0..360`), mapped to OOXML `<a:xfrm rot="..."/>` (`deg * 60000`) */
  rotation?: number;
  /** Optional connected source shape ID for `'line'` / `'connector'` shapes */
  startShapeId?: string;
  /** Optional connected target shape ID for `'line'` / `'connector'` shapes */
  endShapeId?: string;
  /** Render arrowhead at end of line/connector (`<a:tailEnd type="triangle"/>`) */
  arrowEnd?: boolean;
  /** Optional shape name */
  name?: string;
  /** Optional shape description / alt text */
  description?: string;
  /** Shape visibility (`true` default) */
  visible?: boolean;
  /** Shape selectability (`true` default) */
  selectable?: boolean;
  /** Floating z-order index */
  zIndex?: number;
  /** Rich shape data (`IBasicShapeData` / `ICxnShapeData` / `ISmartArtShapeData`) */
  shapeData?: Record<string, unknown>;
  /** Sheet drawing placement metadata (`Position`, `Both`, or `None`) */
  placement?: Record<string, unknown>;
  /** Thread comments attached to this shape */
  comments?: Array<Record<string, unknown>>;
}

export type SheetPrintScaleMode =
  | 'all'
  | 'currentPage'
  | 'fitWidth'
  | 'fitHeight'
  | 'fitPage'
  | 'fitSinglePage'
  | 'actual';

export interface ISheetPrintMargins {
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  header?: number;
  footer?: number;
  unit?: 'mm' | 'in' | 'px';
}

/**
 * Worksheet & workbook print configuration contract.
 *
 * ### Multi-Source Storage & Deterministic Precedence (Highest -> Lowest)
 * 1. Runtime call override: `options.printConfig` (`options.printConfig.bySheetId[sheetId]` > `options.printConfig` scalar fields)
 * 2. Worksheet-local storage: `snapshot.sheets[sheetId].custom.printConfig`
 * 3. Template metadata per-sheet map: `snapshot.__templateMetadata.printConfig.bySheetId[sheetId]`
 *    (falling back to `resources[SHEET_TEMPLATE_METADATA_PLUGIN].printConfig.bySheetId[sheetId]`)
 * 4. Print plugin resource per-sheet map: `snapshot.resources[YUDAO_SHEETS_PRINT_CONFIG].bySheetId[sheetId]`
 * 5. Explicit workbook-level defaults: `workbookDefaults` (`options.printConfig.workbookDefaults` >
 *    `__templateMetadata.printConfig.workbookDefaults` > `resources[YUDAO_SHEETS_PRINT_CONFIG].workbookDefaults`).
 *    Workbook defaults are inherited by worksheets **only** when `workbookDefaults` is explicitly set
 *    (or when migrating a legacy snapshot that contains only a workbook-level print object with neither
 *    `bySheetId` nor any `sheets[*].custom.printConfig`).
 *
 * When two or more snapshot storage locations define conflicting values for the same field on the same worksheet,
 * the higher-priority source wins and `PRINT_CONFIG_CONFLICT` is reported in `warnings`.
 *
 * ### Unset vs Explicitly Blank
 * - `undefined`: **Unset** — inherits from `workbookDefaults` when configured.
 * - `null`, `''`, `0` (for `repeatHeaderRow` / `repeatHeaderCol`), or `[]` (for `rowBreaks` / `colBreaks`):
 *   **Explicitly blank** — overrides `workbookDefaults` and suppresses the corresponding OOXML print output on that worksheet.
 */
export interface ISheetPrintConfig {
  paperOrientation: SheetPrintPaperOrientation;
  /** Standard OOXML paper size (`'A4'`, `'A3'`, `'A5'`, `'Letter'`, `'Legal'`, `'B5'`) */
  paperSize?: SheetPrintPaperSize;
  /** Explicit page orientation (`'portrait' | 'landscape'`) */
  orientation?: 'portrait' | 'landscape';
  /** Print & PDF/XLSX scaling mode (`'all'`, `'currentPage'`, `'fitWidth'`, `'fitHeight'`, `'fitPage'`, `'fitSinglePage'`, `'actual'`) */
  scaleMode?: SheetPrintScaleMode;
  /** Custom zoom percentage (`10..400`, e.g. `100`) when `scaleMode === 'actual'` */
  scale?: number;
  /** Explicit OOXML `<pageSetup fitToWidth="..."/>` count */
  fitToWidth?: number;
  /** Explicit OOXML `<pageSetup fitToHeight="..."/>` count */
  fitToHeight?: number;
  /** Center worksheet horizontally on page (`<printOptions horizontalCentered="1"/>`) */
  horizontalCentered?: boolean;
  /** Center worksheet vertically on page (`<printOptions verticalCentered="1"/>`) */
  verticalCentered?: boolean;
  /** Print row & column headings (`<printOptions headings="1"/>`) */
  headings?: boolean;
  /** Alias for `headings` (print row & column headers) */
  showRowColHeaders?: boolean;
  /** Page margins in `mm` (default), `in`, or `px`; pass `null` on a sheet to clear inherited margins */
  margins?: ISheetPrintMargins | null;
  /** OOXML page margins in `in` (default), `mm`, or `px`; pass `null` on a sheet to clear inherited margins */
  pageMargins?: ISheetPrintMargins | null;
  /** Default unit when interpreting `margins` (`'mm'` default) */
  marginUnit?: 'mm' | 'in' | 'px';
  /** Explicit print area range (`_xlnm.Print_Area`, e.g. `'A1:F40'`); pass `''` or `null` to explicitly clear */
  printArea?: string | null;
  /** 1-based page index exported when `scaleMode === 'currentPage'` (default `1`) */
  currentPageIndex?: number;
  /** 1-based row index (or `null` / `0` to explicitly clear) to repeat as `<thead>` / `_xlnm.Print_Titles` (`$1:$N`) */
  repeatHeaderRow: number | null;
  /** Optional explicit row range for `_xlnm.Print_Titles` (e.g. `'$2:$3'`); pass `''` or `null` to clear */
  repeatHeaderRowRange?: string | null;
  /** Optional repeated column count (1-based) or column range (e.g. `'$A:$B'`); pass `null`, `0`, or `''` to clear */
  repeatHeaderCol?: number | string | null;
  /** Manual horizontal row page breaks (`<rowBreaks><brk id="..."/></rowBreaks>`); pass `[]` or `null` to clear */
  rowBreaks?: number[] | null;
  /** Manual vertical column page breaks (`<colBreaks><brk id="..."/></colBreaks>`); pass `[]` or `null` to clear */
  colBreaks?: number[] | null;
  /** Optional per-worksheet print config map keyed by worksheet `id` (or worksheet `name`) */
  bySheetId?: Record<string, Partial<ISheetPrintConfig>>;
  /**
   * Explicit workbook-level default print settings inherited by worksheets whose corresponding field is unset (`undefined`).
   * Never auto-populated from `Sheet1` during XLSX import; worksheets may override any inherited field or clear it with `null`/`''`/`0`/`[]`.
   */
  workbookDefaults?: Partial<ISheetPrintConfig>;
  /** 1-based row index (or null) pinned as `<tfoot>` signature/summary tail */
  pinFooterRow?: number | null;
  /** Number of bottom rows repeated as page signature/auditor tail on every printed/PDF page */
  repeatFooterRows?: number;
  /** Position tail/repeated footer rows flush against the bottom margin of every printed/PDF page */
  pinFooterToBottom?: boolean;
  /** Insert an explicit page break at the end of each top-level vertical group */
  pageBreakAfterGroup?: boolean;
  /** Pad expanded detail rows (or each 1st-level group when `pageBreakAfterGroup` is active) with blank bordered rows to an exact multiple of `M` */
  padBlankRowsToMultipleOf?: number;
  showGridlines: boolean;
  /** Show dashed page-break guide lines directly on the designer canvas */
  showPageBreakLines?: boolean;
  /** Multi-column newspaper/catalog split count (`1` = normal, `2` | `3` | `4` = side-by-side split columns) */
  multiColumnCount?: 1 | 2 | 3 | 4;
  /** Number of detail rows per column before wrapping to the next split column (default `25`) */
  multiColumnRowsPerCol?: number;
  /** Horizontal gap in points between side-by-side newspaper print columns (default `12`) */
  columnMarginPt?: number;
  /** Fixed number of detail/body rows per physical page (or per newspaper column when `multiColumnCount >= 2`) */
  fixedRowsPerPage?: number;
  /** Word-style borderless form look (strips input chrome) */
  wordFormStyle?: boolean;
  headerTitle: string;
  /** Left slot of printed/PDF/OOXML page header; pass `''` or `null` to explicitly clear */
  headerLeft?: string | null;
  /** Center slot of printed/PDF/OOXML page header; pass `''` or `null` to explicitly clear */
  headerCenter?: string | null;
  /** Right slot of printed/PDF/OOXML page header; pass `''` or `null` to explicitly clear */
  headerRight?: string | null;
  /** Left slot of printed/PDF/OOXML page footer; pass `''` or `null` to explicitly clear */
  footerLeft?: string | null;
  /** Center slot of printed/PDF/OOXML page footer; pass `''` or `null` to explicitly clear */
  footerCenter?: string | null;
  /** Right slot of printed/PDF/OOXML page footer; pass `''` or `null` to explicitly clear */
  footerRight?: string | null;
  showPageFooter: boolean;
  /** Explicitly toggle page numbering in print/PDF footer */
  showPageNumbers?: boolean;
  /** Horizontal alignment of page numbers (`'left' | 'center' | 'right'`) */
  pageNumberAlign?: 'left' | 'center' | 'right';
  /** 1-based physical page index on which page numbering begins (e.g. `2` skips cover page 1) */
  pageNumberStartPage?: number;
  /** Starting page number offset (`Page X of Y`) */
  startPageNumber?: number;
  /** Semi-transparent tiled diagonal text watermark */
  watermarkText?: string;
  /** Optional watermark image URL or `data:image/*` URI rendered across printed/PDF pages */
  watermarkImageUrl?: string;
  /** Physical pre-printed invoice/certificate background image URL for visual calibration */
  overlayBackgroundUrl?: string;
  /** Alias for page/canvas background image URL (`overlayBackgroundUrl` compatible) */
  backgroundImageUrl?: string;
  /** Show background scan in designer preview, but automatically strip it during print/export */
  excludeBackgroundOnPrint?: boolean;
  /** Automatically repeat frozen top rows (`sheet.freeze.ySplit`) as page header rows during print/PDF export */
  repeatFreezeInPrint?: boolean;
  /** Print/export scope (`'activeSheet'` default, `'allSheets'`, or `'selection'`) */
  printScope?: 'activeSheet' | 'allSheets' | 'selection';
  /** Explicit A1 range when `printScope === 'selection'` (e.g. `'B2:F12'`) */
  selectionRange?: string;
  /** Automatically split exported `.xlsx` sheets into multiple tabs when row count exceeds `maxRowsPerSheet` */
  maxRowsPerSheet?: number;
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
  page?: number;
  pageSize: number;
  headerRows?: number;
  footerRows?: number;
  sheetId?: string;
}

export interface ISheetPaginationResult {
  snapshot: import('@univerjs/core').IWorkbookData;
  /** All evaluated physical page snapshots (`1..totalPages`), each with page-scoped formulas resolved */
  pages?: Array<import('@univerjs/core').IWorkbookData>;
  totalDataRows: number;
  totalPages: number;
  currentPage: number;
  pageSize: number;
  headerRows: number;
}

export interface ISheetWorksheetPageSet {
  pages: Array<import('@univerjs/core').IWorkbookData>;
  totalPages: number;
  rowRanges: Array<{ startRow: number; endRow: number }>;
}

export interface ISheetAllWorksheetsPaginationResult {
  sheetOrder: string[];
  activeSheetId: string;
  bySheetId: Record<string, ISheetWorksheetPageSet>;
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

export interface ISheetChartSheetMeta {
  isChartSheet: true;
  chartId: string;
  sourceSheetId: string;
}

export interface ISheetConditionalStyle {
  bg?: string;
  fg?: string;
  bold?: boolean;
  italic?: boolean;
}

export type SheetConditionalIconSetType =
  | '3Arrows'
  | '3TrafficLights1'
  | '3Symbols'
  | '4Arrows'
  | '5Quarters';

export interface ISheetConditionalValueStop {
  type: 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula';
  value?: number | string;
  color?: string;
  gte?: boolean;
}

export interface ISheetConditionalDataBarConfig {
  min?: ISheetConditionalValueStop;
  max?: ISheetConditionalValueStop;
  color?: string;
  positiveColor?: string;
  negativeColor?: string;
  showValue?: boolean;
  gradient?: boolean;
}

export interface ISheetConditionalColorScaleConfig {
  stops?: Array<{
    type?: 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula';
    value?: number | string;
    color: string;
  }>;
  min?: number;
  mid?: number;
  max?: number;
  minColor?: string;
  midColor?: string;
  maxColor?: string;
}

export interface ISheetConditionalIconSetConfig {
  iconSet: SheetConditionalIconSetType;
  reverse?: boolean;
  showValue?: boolean;
  stops?: ISheetConditionalValueStop[];
  thresholds?: number[];
}

export interface ISheetConditionalRule {
  id: string;
  range: string;
  priority: number;
  stopIfTrue?: boolean;
  ruleType:
    | 'cellIs'
    | 'containsText'
    | 'expression'
    | 'dataBar'
    | 'colorScale'
    | 'iconSet';
  operator?:
    | 'greaterThan'
    | 'greaterThanOrEqual'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'equal'
    | 'notEqual'
    | 'between'
    | 'notBetween'
    | 'containsText'
    | '>'
    | '>='
    | '<'
    | '<='
    | '=='
    | '!=';
  value?: number | string | [number | string, number | string];
  formula?: string;
  style?: ISheetConditionalStyle;
  dataBar?: ISheetConditionalDataBarConfig;
  colorScale?: ISheetConditionalColorScaleConfig;
  iconSet?: ISheetConditionalIconSetConfig;
}

export interface ISheetFilterCriterion {
  values?: Array<string | number>;
  operator?:
    | '>'
    | '>='
    | '<'
    | '<='
    | '=='
    | '!='
    | 'gt'
    | 'gte'
    | 'lt'
    | 'lte'
    | 'eq'
    | 'neq'
    | 'greaterThan'
    | 'greaterThanOrEqual'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'equal'
    | 'notEqual'
    | 'contains'
    | 'notContains';
  threshold?: number | string;
  value?: number | string;
  colorMode?: 'bg' | 'fg';
  targetColor?: string;
}

export interface ISheetFilterView {
  id: string;
  name: string;
  sheetId: string;
  range: string;
  criteriaByCol: Record<number, ISheetFilterCriterion | Array<string | number>>;
  sortSpec?: {
    colIndex: number;
    order?: 'asc' | 'desc';
    ascending?: boolean;
  };
  createdBy?: string;
  isActive?: boolean;
}

export interface ISheetStructuredTable {
  id: string;
  name: string;
  sheetId: string;
  range: string;
  hasHeader: boolean;
  hasTotalsRow: boolean;
  columns: string[];
}

export interface ISheetDefinedName {
  name: string;
  refersTo: string;
  localSheetId?: number;
  comment?: string;
}

export interface ISheetNamedFunction {
  name: string;
  params: string[];
  bodyExpr: string;
  description?: string;
}

export interface ISheetSpillRange {
  sheetId?: string;
  originRef: string;
  spilledRange: string;
}

export interface ISheetAuditingCellNode {
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
  cellRef: string;
  qualifiedRef: string;
  depth: number;
  formula?: string;
  value?: unknown;
}

export interface ISheetWatchItem {
  id: string;
  sheetId: string;
  row: number;
  col: number;
  cellRef?: string;
}

export interface ISheetWatchSnapshotItem {
  id: string;
  sheetId: string;
  sheetName: string;
  cellRef: string;
  formula: string;
  value: unknown;
}

export interface ISheetGoalSeekOptions {
  sheetId?: string;
  targetCell: string;
  targetValue: number;
  variableCell: string;
  maxIterations?: number;
  tolerance?: number;
}

export interface ISheetGoalSeekResult {
  converged: boolean;
  solution: number;
  achievedValue: number;
  error: number;
  iterations: number;
}

export interface ISheetWhatIfScenario {
  id: string;
  name: string;
  sheetId: string;
  cells: Record<string, number | string>;
  comment?: string;
}

export interface ISheetScenarioChangingCell {
  cellA1: string;
  value: number | string | boolean;
}

export interface ISheetScenario {
  id: string;
  name: string;
  comment?: string;
  author?: string;
  updatedAt?: string;
  sheetId?: string;
  changingCells: ISheetScenarioChangingCell[];
  resultCells?: string[];
}

export interface IOneVariableDataTableOptions {
  sheetId?: string;
  inputCellA1: string;
  inputValues: Array<number | string>;
  formulaCellsA1: string[];
  outputTopLeftA1?: string;
}

export interface IOneVariableDataTableResult {
  sheetId: string;
  inputCellA1: string;
  inputValues: Array<number | string>;
  formulaCellsA1: string[];
  baselineValues: Array<number | string | boolean>;
  /** Sensitivity matrix `[inputIdx][formulaIdx]` (`inputValues.length × formulaCellsA1.length`) */
  matrix: Array<Array<number | string | boolean>>;
  /** Alias for `matrix` */
  values: Array<Array<number | string | boolean>>;
  outputTopLeftA1?: string;
  outputRangeA1?: string;
  workbook: import('@univerjs/core').IWorkbookData;
}

export interface ITwoVariableDataTableOptions {
  sheetId?: string;
  rowInputCellA1: string;
  colInputCellA1: string;
  rowValues: Array<number | string>;
  colValues: Array<number | string>;
  targetFormulaA1: string;
  outputTopLeftA1?: string;
}

export interface ITwoVariableDataTableResult {
  sheetId: string;
  rowInputCellA1: string;
  colInputCellA1: string;
  rowValues: Array<number | string>;
  colValues: Array<number | string>;
  targetFormulaA1: string;
  baselineValue: number | string | boolean;
  /** 2D cross-sensitivity matrix `(colValues × rowValues)` -> `matrix[colIdx][rowIdx]` */
  matrix: Array<Array<number | string | boolean>>;
  /** Alias for `matrix` */
  values: Array<Array<number | string | boolean>>;
  outputTopLeftA1?: string;
  outputRangeA1?: string;
  workbook: import('@univerjs/core').IWorkbookData;
}

export interface ISheetMacroStep {
  commandId: string;
  params: Record<string, unknown>;
  timestamp: number;
  description?: string;
}

export interface ISheetRecordedMacro {
  id: string;
  name: string;
  description?: string;
  createdAt: string;
  steps: ISheetMacroStep[];
  generatedScript: string;
}

export interface ISheetCellNote {
  sheetId: string;
  row: number;
  col: number;
  cellRef: string;
  text: string;
  author?: string;
}

export interface ISheetDatasetJoinLink {
  id?: string;
  /** Left (primary) dataset array key in `data[leftDataset]` */
  leftDataset: string;
  /** Right (joined/detail) dataset array key in `data[rightDataset]` */
  rightDataset: string;
  /** Join key field on each left record */
  leftKey: string;
  /** Join key field on each right record */
  rightKey: string;
  /** Join semantics (`'left'` default or `'inner'`) */
  joinType?: 'left' | 'inner';
  /** Output dataset key (defaults to `leftDataset`, replacing or enriching it in-memory) */
  targetDataset?: string;
  /** When set, attaches matching right rows as a 1:N nested array `leftRow[childField]`; otherwise performs flat relational join */
  childField?: string;
  /** Optional prefix applied to right-side fields on flat join collisions */
  rightPrefix?: string;
}

export interface ISheetEmbeddedSubReport {
  id: string;
  /** Target worksheet ID in the host workbook (defaults to active/first worksheet) */
  sheetId?: string;
  /** Top-left anchor A1 cell or range where the compiled sub-report cells are embedded */
  rangeOrCell: string;
  /** Embedded sub-report workbook snapshot */
  templateSnapshot: Partial<import('@univerjs/core').IWorkbookData>;
  /** Optional mapping `{ subDatasetKey: hostDatasetKeyOrPath }` */
  datasetMapping?: Record<string, string>;
  /** Optional scalar parameter mapping `{ subParamKey: hostFieldOrValue }` */
  paramMapping?: Record<string, string>;
}

export interface ISheetImageResolvedPayload {
  bytes: Uint8Array;
  mimeType: string;
  width?: number;
  height?: number;
  dataUri?: string;
}

export type SheetImageResolverFn = (
  src: string
) =>
  | Promise<Uint8Array | ArrayBuffer | string | ISheetImageResolvedPayload | null | undefined>
  | Uint8Array
  | ArrayBuffer
  | string
  | ISheetImageResolvedPayload
  | null
  | undefined;

export interface ISheetImageResolver {
  resolveImage?: SheetImageResolverFn;
}

export interface ISheetCellClickEvent {
  unitId: string;
  sheetId: string;
  row: number;
  col: number;
  cellRef: string;
  value: unknown;
  meta?: ISheetCellYudaoMeta;
}

export interface ISheetBeforeCompileContext {
  snapshot: import('@univerjs/core').IWorkbookData;
  data: Record<string, unknown>;
  metadata?: ISheetTemplateMetadata;
  cancel?: boolean;
}

export interface ISheetAfterCompileContext {
  compiled: import('@univerjs/core').IWorkbookData;
  template: import('@univerjs/core').IWorkbookData;
  data: Record<string, unknown>;
  metadata?: ISheetTemplateMetadata;
}

export interface ISheetBeforeCompileEvent {
  unitId: string;
  subUnitId?: string;
  snapshot?: import('@univerjs/core').IWorkbookData;
  data: Record<string, unknown>;
  metadata?: ISheetTemplateMetadata;
  /** Set `cancel = true` (or call `preventDefault()`) to cancel compilation */
  cancel?: boolean;
  preventDefault?: () => void;
}

export interface ISheetAfterCompileEvent {
  unitId: string;
  subUnitId?: string;
  compiled:
    | import('@univerjs/core').IWorkbookData
    | Partial<import('@univerjs/core').IWorksheetData>;
  template?:
    | import('@univerjs/core').IWorkbookData
    | Partial<import('@univerjs/core').IWorksheetData>;
  data: Record<string, unknown>;
  metadata?: ISheetTemplateMetadata;
  expandedRowCount?: number;
}

export interface ISheetFillSubmittedEvent {
  unitId: string;
  payload: ISheetFillSubmitPayload;
  changeset?: ISheetFillChangeset;
  submittedToHost: boolean;
  submitted?: boolean;
  timestamp: number;
}

export interface ISheetPrintRenderConfig {
  showGridlines?: boolean;
  gridlines?: boolean;
  hCentered?: boolean;
  vCentered?: boolean;
  showPageBreakLines?: boolean;
  showPageNumbers?: boolean;
  showPageFooter?: boolean;
  watermarkText?: string;
  watermarkImageUrl?: string;
  backgroundImageUrl?: string;
  overlayBackgroundUrl?: string;
  excludeBackgroundOnPrint?: boolean;
  wordFormStyle?: boolean;
  headerLeft?: string | null;
  headerCenter?: string | null;
  headerRight?: string | null;
  footerLeft?: string | null;
  footerCenter?: string | null;
  footerRight?: string | null;
}

export interface ISheetBeforePrintOpenEvent {
  unitId: string;
  printConfig?: Partial<ISheetPrintConfig>;
  renderConfig?: Partial<ISheetPrintRenderConfig>;
  /** Set `cancel = true` (or call `preventDefault()`) to cancel opening print dialog */
  cancel?: boolean;
  preventDefault?: () => void;
}

export interface ISheetPrintEvent {
  unitId: string;
  printConfig?: Partial<ISheetPrintConfig>;
  renderConfig?: Partial<ISheetPrintRenderConfig>;
  timestamp: number;
}

export interface ISheetFormatCellDisplayContext {
  sheetId: string;
  row: number;
  col: number;
  cellRef: string;
  value: unknown;
  rawCell?: Record<string, any>;
  meta?: ISheetCellYudaoMeta;
}

/**
 * CSP-safe TypeScript callback hooks (never uses `eval` or `new Function`).
 */
export interface ISheetLifecycleHooks {
  onBeforeCompile?: (context: ISheetBeforeCompileContext) => Record<string, unknown> | void;
  onAfterCompile?: (
    context: ISheetAfterCompileContext
  ) => import('@univerjs/core').IWorkbookData | void;
  onCellClick?: (event: ISheetCellClickEvent) => void;
  formatCellDisplay?: (
    context: ISheetFormatCellDisplayContext
  ) => string | number | null | undefined;
}

export interface ISheetTemplateMetadata extends ISheetLifecycleHooks {
  datasets?: ISheetDatasetGroup[];
  dicts?: Record<string, ISheetDictOption[]>;
  sampleData?: Record<string, unknown>;
  printConfig?: Partial<ISheetPrintConfig>;
  protection?: ISheetProtectionConfig;
  charts?: ISheetFloatingChart[];
  chartSheets?: Record<string, ISheetChartSheetMeta>;
  loopBlocks?: ISheetLoopBlockConfig[];
  slicers?: ISheetSlicerConfig[];
  timelines?: ISheetTimelineConfig[];
  outlines?: ISheetOutlineGroup[];
  shapes?: ISheetFloatingShape[];
  pivots?: ISheetPivotConfig[];
  sparklines?: Record<string, ISheetSparklineConfig[]>;
  pivotSources?: Record<string, ISheetPivotProvenance>;
  cellMetaLayout?: SheetCellMetaLayout;
  placeholderSyntax?: SheetPlaceholderSyntax;
  implicitExpand?: SheetImplicitExpand;
  conditionalRules?: Record<string, ISheetConditionalRule[]>;
  filterViews?: ISheetFilterView[];
  activeFilterViewBySheet?: Record<string, string | null>;
  structuredTables?: ISheetStructuredTable[];
  definedNames?: ISheetDefinedName[];
  namedFunctions?: ISheetNamedFunction[];
  watchCells?: ISheetWatchItem[];
  scenarios?: ISheetWhatIfScenario[];
  scenarioList?: ISheetScenario[];
  macros?: ISheetRecordedMacro[];
  externalWorkbookCache?: Record<string, Record<string, Record<string, unknown>>>;
  workbookStructureLocked?: boolean;
  cellNotes?: ISheetCellNote[];
  /** Declarative report query filter parameter fields */
  queryParamFields?: ISheetQueryParamField[];
  /** Logical combinator across query filter conditions (`'AND'` default or `'OR'`) */
  queryMatchType?: 'AND' | 'OR';
  /** Additional structured query rule conditions */
  queryConditions?: ISheetQueryCondition[];
  /** Multi-dataset in-memory join & 1:N child expansion links */
  datasetLinks?: ISheetDatasetJoinLink[];
  /** Embedded sub-report definitions compiled into host worksheet anchors */
  subReports?: ISheetEmbeddedSubReport[];
  /** Parameterized drill-down hyperlink definitions */
  drillLinks?: ISheetDrillLink[];
  /** Dynamic cell condition property rules (`ConditionProperty`) */
  conditionProperties?: ISheetConditionPropertyRule[];
  /** Dataset-level custom bucket regrouping configs keyed by `datasetCode` or `datasetCode.field` */
  customGroupBuckets?: Record<string, ISheetCustomGroupBucket[]>;
  /** Floating over-grid drawing thread comments keyed by `drawingId` */
  drawingComments?: Record<string, Array<Record<string, any>>>;
}

export type SheetQueryParamWidget =
  | 'text'
  | 'number'
  | 'select'
  | 'multiSelect'
  | 'date'
  | 'dateRange'
  | 'cascader';

export type SheetQuerySearchMode =
  | 'exact'
  | 'ne'
  | 'fuzzy'
  | 'leftLike'
  | 'rightLike'
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'range'
  | 'in'
  | 'notIn'
  | 'empty'
  | 'notEmpty';

export interface ISheetQueryCondition {
  field: string;
  mode?: SheetQuerySearchMode;
  value?: unknown;
  datasetCode?: string;
}

export interface ISheetQueryParamField {
  name: string;
  label: string;
  widget: SheetQueryParamWidget;
  defaultValue?: unknown;
  required?: boolean;
  options?: Array<{ label: string; value: string }>;
  dictCode?: string;
  datasetCode?: string;
  targetField?: string;
  searchMode?: SheetQuerySearchMode;
}

export interface ISheetDrillLinkParam {
  name: string;
  valueExpr: string;
}

export interface ISheetDrillLink {
  id: string;
  rangeOrCell: string;
  linkType: 'url' | 'sheet';
  url?: string;
  targetSheetId?: string;
  targetWindow?: '_blank' | '_self' | 'dialog';
  params: ISheetDrillLinkParam[];
}

export interface ISheetResolvedDrillLink {
  id: string;
  linkType: 'url' | 'sheet';
  targetWindow: '_blank' | '_self' | 'dialog';
  resolvedParams: Record<string, string>;
  url?: string;
  targetSheetId?: string;
  sheetFilterPayload?: {
    targetSheetId: string;
    filters: Record<string, string>;
  };
}

export type SheetConditionOperator =
  | 'eq'
  | 'neq'
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'in'
  | 'notIn'
  | 'like';

export interface ISheetConditionItem {
  left?: 'current' | 'field' | 'expr';
  expr?: string;
  op: SheetConditionOperator;
  right: unknown;
  join?: 'and' | 'or';
}

export interface ISheetConditionCellStyle {
  fg?: string;
  bg?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  align?: 'left' | 'center' | 'right';
  numfmt?: string;
}

export interface ISheetConditionPaging {
  position: 'before' | 'after';
  lineCount?: number;
}

export interface ISheetConditionPropertyRule {
  id: string;
  name?: string;
  scopeRange?: string;
  conditions: ISheetConditionItem[];
  newValue?: string;
  rowHeight?: number;
  colWidth?: number;
  cellStyle?: ISheetConditionCellStyle;
  linkUrl?: string;
  linkParameters?: Array<{ name: string; valueExpr: string }>;
  paging?: ISheetConditionPaging;
}

export interface ISheetCustomGroupBucket {
  label: string;
  min?: number;
  minInclusive?: boolean;
  max?: number;
  maxInclusive?: boolean;
  values?: Array<string | number>;
  op?: SheetConditionOperator;
  value?: unknown;
  conditions?: ISheetConditionItem[];
  isDefault?: boolean;
}

export interface ISheetPhysicalPageSlice {
  sheet: Partial<import('@univerjs/core').IWorksheetData>;
  bodyRows?: number[];
  headerRows?: number[];
  footerRows?: number[];
  pageNumber?: number;
  totalPages?: number;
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

export interface ISheetReportPackage {
  format: 'yudao-sheet-package';
  version: string;
  exportedAt: string;
  workbook: import('@univerjs/core').IWorkbookData;
  metadata: ISheetTemplateMetadata;
  loopBlocks: ISheetLoopBlockConfig[];
  charts: ISheetFloatingChart[];
  printConfig?: Partial<ISheetPrintConfig>;
  protection?: ISheetProtectionConfig;
}

export interface ISheetCsvExportOptions {
  sheetId?: string;
  delimiter?: ',' | '\t';
}

export interface ISheetCsvImportOptions {
  delimiter?: ',' | '\t';
  sheetName?: string;
}

export type SheetDiffChangeType = 'added' | 'removed' | 'modified';

export interface ISheetCellDiffItem {
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
  cellRef: string;
  changeType: SheetDiffChangeType;
  /** Highlight accent (`#16A34A` green for added, `#DC2626` red for removed, `#2C53F1` blue for modified) */
  color: string;
  beforeValue?: unknown;
  afterValue?: unknown;
  beforeFormula?: string;
  afterFormula?: string;
}

export interface ISheetRowStructureDiff {
  sheetId: string;
  sheetName: string;
  type: 'inserted' | 'deleted';
  rowIndex: number;
  count: number;
}

export interface ISheetWorkbookDiffResult {
  hasChanges: boolean;
  addedSheets: string[];
  removedSheets: string[];
  rowChanges: ISheetRowStructureDiff[];
  cellChanges: ISheetCellDiffItem[];
  summary: {
    addedSheetsCount: number;
    removedSheetsCount: number;
    insertedRowsCount: number;
    deletedRowsCount: number;
    addedCellsCount: number;
    removedCellsCount: number;
    modifiedCellsCount: number;
    totalChanges: number;
  };
}
