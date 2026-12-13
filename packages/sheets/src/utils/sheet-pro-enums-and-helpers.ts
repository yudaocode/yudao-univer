import {
  createIdentifier,
  Disposable,
  type HorizontalAlign,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  Tools,
  type VerticalAlign,
} from '@univerjs/core';
import { type Observable, Subject } from 'rxjs';
import type { ISheetOutlineGroup } from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  colIndexToLetter,
  letterToColIndex,
  parseA1Range,
} from './sheet-dataset-engine';
import { parseFlexibleSheetDate } from './sheet-bi-workbench';

// ============================================================================
// 1. Chart Enums
// ============================================================================

export enum ChartTypeString {
  Line3D = 'line3D',
  Column3D = 'column3D',
  ColumnStacked3D = 'columnStacked3D',
  ColumnPercentStacked3D = 'columnPercentStacked3D',
  Bar3D = 'bar3D',
  BarStacked3D = 'barStacked3D',
  BarPercentStacked3D = 'barPercentStacked3D',
  Pie3D = 'pie3D',
  Area3D = 'area3D',
  AreaStacked3D = 'areaStacked3D',
  AreaPercentStacked3D = 'areaPercentStacked3D',
  Line = 'line',
  LineStacked = 'lineStacked',
  LinePercentStacked = 'linePercentStacked',
  Column = 'column',
  ColumnStacked = 'columnStacked',
  ColumnPercentStacked = 'columnPercentStacked',
  Bar = 'bar',
  BarStacked = 'barStacked',
  BarPercentStacked = 'barPercentStacked',
  Pie = 'pie',
  Donut = 'donut',
  PieOfPie = 'pieOfPie',
  BarOfPie = 'barOfPie',
  Area = 'area',
  AreaStacked = 'areaStacked',
  AreaPercentStacked = 'areaPercentStacked',
  Radar = 'radar',
  Scatter = 'scatter',
  Combination = 'combination',
  WordCloud = 'wordCloud',
  Funnel = 'funnel',
  Bubble = 'bubble',
  Relation = 'relation',
  Waterfall = 'waterfall',
  Pareto = 'pareto',
  Sankey = 'sankey',
  Heatmap = 'heatmap',
  Boxplot = 'boxplot',
  Candlestick = 'candlestick',
  Histogram = 'histogram',
  Treemap = 'treemap',
  Sunburst = 'sunburst',
  Gauge = 'gauge',
  Chord = 'chord',
}

export enum ChartSourceOrientation {
  Auto = 'auto',
  Row = 'rows',
  Column = 'columns',
  Rows = 'rows',
  Columns = 'columns',
  RowsAsSeries = 'rows',
  ColumnsAsSeries = 'columns',
}

export enum ChartRadarShape {
  Polygon = 'polygon',
  Circle = 'circle',
}

export enum ChartLegendPositionEnum {
  Top = 'top',
  Left = 'left',
  Right = 'right',
  Bottom = 'bottom',
  Hide = 'none',
}

export enum ChartTitlePositionEnum {
  Top = 'top',
  Left = 'left',
  Right = 'right',
  Bottom = 'bottom',
  Hide = 'hide',
}

export enum ChartTrendlineType {
  exp = 'exponential',
  linear = 'linear',
  log = 'logarithmic',
  movingAvg = 'movingAvg',
  poly = 'polynomial',
  pow = 'power',
  Linear = 'linear',
  Exponential = 'exponential',
  Polynomial = 'polynomial',
  MovingAverage = 'movingAverage',
}

export enum ChartThemeName {
  Default = 'default',
  Univer1 = 'univer1',
  Univer2 = 'univer2',
  Univer3 = 'univer3',
  Univer4 = 'univer4',
  Univer5 = 'univer5',
  Univer6 = 'univer6',
  UniverGradient1 = 'univerGradient1',
  UniverGradient2 = 'univerGradient2',
  UniverGradient3 = 'univerGradient3',
  UniverGradient4 = 'univerGradient4',
  UniverGradient5 = 'univerGradient5',
  UniverGradient6 = 'univerGradient6',
}

export enum ChartAggregationTarget {
  Aggregate = 'aggregate',
  TopN = 'topN',
}

export enum ChartAllSeriesStyleTarget {
  Border = 'border',
  Color = 'color',
  FillOpacity = 'fillOpacity',
  Label = 'label',
  Point = 'point',
  RightAxis = 'rightAxis',
}

export enum ChartAppearanceTarget {
  Background = 'background',
  Border = 'border',
  Font = 'font',
}

export enum ChartAreaLineStyle {
  Line = 'line',
  Smooth = 'smooth',
  Step = 'step',
}

export enum ChartAxisName {
  X = 'x',
  Y = 'y',
  RightY = 'rightY',
}

export enum ChartAxisPointerTarget {
  IndicatorLabelColor = 'indicatorLabelColor',
  IndicatorLabelTextColor = 'indicatorLabelTextColor',
  IndicatorLineColor = 'indicatorLineColor',
  IndicatorLineType = 'indicatorLineType',
}

export enum ChartAxisTarget {
  Min = 'min',
  Max = 'max',
  Reverse = 'reverse',
  Line = 'line',
  Tick = 'tick',
  Format = 'format',
  Label = 'label',
  GridLine = 'gridLine',
}

export enum ChartAxisTickPosition {
  Inside = 'inside',
  Outside = 'outside',
}

export enum ChartChordFocusMode {
  Adjacency = 'adjacency',
  Self = 'self',
  None = 'none',
}

export enum ChartChordLabelPosition {
  Inside = 'inside',
  Outside = 'outside',
}

export enum ChartChordRibbonColorMode {
  Source = 'source',
  Target = 'target',
  Gradient = 'gradient',
}

export enum ChartGaugeMode {
  Modern = 'modern',
  Classic = 'classic',
}

export enum ChartGaugePointerShape {
  Needle = 'needle',
  Slim = 'slim',
  Arrow = 'arrow',
}

export enum ChartInvalidValueType {
  Zero = 'zero',
  Break = 'break',
  Link = 'link',
}

export enum ChartLabelAlignEnum {
  Left = 'left',
  Right = 'right',
  Center = 'center',
}

export enum ChartLinePointShape {
  Dot = 'dot',
  Dash = 'dash',
  Circle = 'circle',
  Square = 'square',
  Triangle = 'triangle',
  Diamond = 'diamond',
  Rect = 'rect',
  RoundRect = 'roundRect',
  Pin = 'pin',
  Arrow = 'arrow',
  None = 'none',
  EmptyCircle = 'emptyCircle',
  EmptySquare = 'emptySquare',
  EmptyTriangle = 'emptyTriangle',
  EmptyDiamond = 'emptyDiamond',
  EmptyRect = 'emptyRect',
  EmptyRoundRect = 'emptyRoundRect',
  EmptyPin = 'emptyPin',
  EmptyArrow = 'emptyArrow',
}

export enum ChartMarkLineLabelPosition {
  Start = 'start',
  Middle = 'middle',
  End = 'end',
}

export enum ChartPieLabelPosition {
  Auto = 'auto',
  Inside = 'inside',
  Outside = 'outside',
}

export enum ChartPieSecondaryPlotType {
  Pie = 'pie',
  Bar = 'bar',
}

export enum ChartRelationChartLayoutEnum {
  None = 'none',
  Circular = 'circular',
  Force = 'force',
}

export enum ChartSelectModeEnum {
  Single = 'single',
  Multiple = 'multiple',
  Close = 'close',
}

export enum ChartSemanticAxis {
  Category = 'category',
  SecondaryCategory = 'secondaryCategory',
  PrimaryValue = 'primaryValue',
  SecondaryValue = 'secondaryValue',
}

export enum ChartSeriesAxis {
  Left = 'left',
  Right = 'right',
}

export enum ChartSeriesClearTarget {
  Border = 'border',
  Color = 'color',
  DataPoints = 'dataPoints',
  FillOpacity = 'fillOpacity',
  Label = 'label',
  Point = 'point',
  RightAxis = 'rightAxis',
}

export enum ChartSeriesLabelPosition {
  Auto = 'auto',
  Top = 'top',
  Bottom = 'bottom',
  Left = 'left',
  Right = 'right',
  Inside = 'inside',
  InsideBase = 'insideBase',
  InsideEnd = 'insideEnd',
  Outside = 'outside',
}

export enum ChartSeriesTypeString {
  Column = 'column',
  ColumnStacked = 'columnStacked',
  Line = 'line',
  Area = 'area',
  AreaStacked = 'areaStacked',
}

export enum ChartSunburstLabelPosition {
  Inside = 'inside',
  Outside = 'outside',
}

export enum ChartTreemapParentLabelLayout {
  Banner = 'banner',
  Overlapping = 'overlapping',
  None = 'none',
}

export enum ChartVisualMapType {
  Continuous = 'continuous',
  Piecewise = 'piecewise',
}

export enum ChartWaterfallPointRole {
  Change = 'change',
  Total = 'total',
}

export enum ChartWaterfallStackTypeEnum {
  Arrangement = 'arrangement',
  Stacked = 'stacked',
}

export enum ChartWaterfallStyleTarget {
  Positive = 'positive',
  Negative = 'negative',
  Subtotal = 'subtotal',
}

export enum ChartWordCloudShapeEnum {
  Cloud = 'cloud',
  Rect = 'rect',
  Circle = 'circle',
  Cardioid = 'cardioid',
  Heart = 'heart',
  Diamond = 'diamond',
  TriangleForward = 'triangle-forward',
  Triangle = 'triangle',
  Pentagon = 'pentagon',
  Star = 'star',
}

// ============================================================================
// 2. Outline Enums, Validation & Error Service
// ============================================================================

export enum DimensionOutlineAxis {
  ROW = 'row',
  COLUMN = 'column',
}

export enum DimensionOutlineErrorReason {
  INVALID_RANGE = 'INVALID_RANGE',
  OUT_OF_BOUNDS = 'OUT_OF_BOUNDS',
  CROSSING = 'CROSSING',
  MAX_DEPTH = 'MAX_DEPTH',
  MOVE_SPLITS_OUTLINE = 'MOVE_SPLITS_OUTLINE',
  CLEAR_RANGE_NOT_CONTAIN_OUTLINE = 'CLEAR_RANGE_NOT_CONTAIN_OUTLINE',
  UNKNOWN = 'UNKNOWN',
}

export interface IDimensionOutline {
  id: string;
  unitId: string;
  subUnitId: string;
  axis: DimensionOutlineAxis;
  start: number;
  end: number;
  level?: number;
  collapsed: boolean;
}

export interface IDimensionOutlineErrorEvent {
  unitId: string;
  subUnitId: string;
  axis: DimensionOutlineAxis;
  reason: DimensionOutlineErrorReason;
  message: string;
  start?: number;
  end?: number;
}

export interface ISheetsOutlineErrorService {
  readonly error$: Observable<IDimensionOutlineErrorEvent>;
  getLastError(): IDimensionOutlineErrorEvent | null;
  emitError(event: IDimensionOutlineErrorEvent): void;
}

export const ISheetsOutlineErrorService = createIdentifier<ISheetsOutlineErrorService>(
  'yudao.univer-sheets.outline-error.service'
);

export class SheetsOutlineErrorService extends Disposable implements ISheetsOutlineErrorService {
  private readonly _error$ = new Subject<IDimensionOutlineErrorEvent>();
  private _lastError: IDimensionOutlineErrorEvent | null = null;
  readonly error$ = this._error$.asObservable();

  constructor() {
    super();
    this.disposeWithMe({
      dispose: () => this._error$.complete(),
    });
  }

  getLastError(): IDimensionOutlineErrorEvent | null {
    return this._lastError;
  }

  emitError(event: IDimensionOutlineErrorEvent): void {
    this._lastError = event;
    this._error$.next(event);
  }
}

export const MAX_DIMENSION_OUTLINE_DEPTH = 8;

export function validateDimensionOutlineAdd(params: {
  existing: ISheetOutlineGroup[];
  sheetId: string;
  axis: DimensionOutlineAxis;
  start: number;
  count: number;
  maxBound: number;
  maxDepth?: number;
}): { ok: true; start: number; end: number } | { ok: false; reason: DimensionOutlineErrorReason; message: string } {
  const { existing, sheetId, axis, start, count, maxBound, maxDepth = MAX_DIMENSION_OUTLINE_DEPTH } = params;
  if (
    !Number.isInteger(start) ||
    !Number.isInteger(count) ||
    start < 0 ||
    count <= 0
  ) {
    return {
      ok: false,
      reason: DimensionOutlineErrorReason.INVALID_RANGE,
      message: `Invalid outline range: start=${start}, count=${count}`,
    };
  }
  const end = start + count - 1;
  if (end >= maxBound) {
    return {
      ok: false,
      reason: DimensionOutlineErrorReason.OUT_OF_BOUNDS,
      message: `Outline range [${start}, ${end}] exceeds worksheet bound ${maxBound - 1}`,
    };
  }

  const sameAxis = existing.filter((o) => o.sheetId === sheetId && o.dimension === axis);

  for (const g of sameAxis) {
    // Identical range is invalid / duplicate; partial overlap without containment is CROSSING
    if (g.startIndex === start && g.endIndex === end) {
      return {
        ok: false,
        reason: DimensionOutlineErrorReason.INVALID_RANGE,
        message: `Duplicate outline range [${start}, ${end}]`,
      };
    }
    const disjoint = end < g.startIndex || start > g.endIndex;
    const newContainsOld = start <= g.startIndex && end >= g.endIndex;
    const oldContainsNew = g.startIndex <= start && g.endIndex >= end;
    if (!disjoint && !newContainsOld && !oldContainsNew) {
      return {
        ok: false,
        reason: DimensionOutlineErrorReason.CROSSING,
        message: `Outline range [${start}, ${end}] crosses existing outline [${g.startIndex}, ${g.endIndex}]`,
      };
    }
  }

  // Verify max nesting depth across covered indices
  const candidate = [
    ...sameAxis.map((g) => ({ s: g.startIndex, e: g.endIndex })),
    { s: start, e: end },
  ];
  for (const item of candidate) {
    let depth = 0;
    for (const other of candidate) {
      if (other.s <= item.s && other.e >= item.e) {
        depth++;
      }
    }
    if (depth > maxDepth) {
      return {
        ok: false,
        reason: DimensionOutlineErrorReason.MAX_DEPTH,
        message: `Outline nesting depth ${depth} exceeds maximum ${maxDepth}`,
      };
    }
  }

  return { ok: true, start, end };
}

export function validateDimensionOutlineClear(params: {
  existing: ISheetOutlineGroup[];
  sheetId: string;
  axis: DimensionOutlineAxis;
  start: number;
  end: number;
  maxBound: number;
}):
  | { ok: true; removeIds: string[] }
  | { ok: false; reason: DimensionOutlineErrorReason; message: string } {
  const { existing, sheetId, axis, start, end, maxBound } = params;
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start) {
    return {
      ok: false,
      reason: DimensionOutlineErrorReason.INVALID_RANGE,
      message: `Invalid clear outline range [${start}, ${end}]`,
    };
  }
  if (end >= maxBound) {
    return {
      ok: false,
      reason: DimensionOutlineErrorReason.OUT_OF_BOUNDS,
      message: `Clear outline range [${start}, ${end}] exceeds worksheet bound ${maxBound - 1}`,
    };
  }

  const sameAxis = existing.filter((o) => o.sheetId === sheetId && o.dimension === axis);
  const removeIds: string[] = [];
  for (const g of sameAxis) {
    const disjoint = end < g.startIndex || start > g.endIndex;
    if (disjoint) continue;
    const fullyContained = start <= g.startIndex && end >= g.endIndex;
    if (!fullyContained) {
      return {
        ok: false,
        reason: DimensionOutlineErrorReason.CLEAR_RANGE_NOT_CONTAIN_OUTLINE,
        message: `Clear range [${start}, ${end}] partially intersects outline [${g.startIndex}, ${g.endIndex}]`,
      };
    }
    removeIds.push(g.id);
  }
  return { ok: true, removeIds };
}

// ============================================================================
// 3. Pivot, PivotChart, Slicer, Timeline, Print & Sparkline Enums
// ============================================================================

export enum DateSystem {
  Date1900 = '1900',
  Date1904 = '1904',
}

export enum PositionTypeEnum {
  Existing = 'existing',
  New = 'new',
}

export enum PivotCallbackEnum {
  onQueryStart = 'onQueryStart',
  onQueryEnd = 'onQueryEnd',
}

export enum PivotCellStyleTypeEnum {
  FilterAll = 'FilterAll',
  FilterPartial = 'FilterPartial',
  FilterSingle = 'FilterSingle',
  BlankValue = 'BlankValue',
  FilteredSortNone = 'FilteredSortNone',
  FilteredSortAsc = 'FilteredSortAsc',
  FilteredSortDesc = 'FilteredSortDesc',
  FilterNoneSortNone = 'FilterNoneSortNone',
  FilterNoneSortAsc = 'FilterNoneSortAsc',
  FilterNoneSortDesc = 'FilterNoneSortDesc',
  Collapse = 'Collapse',
  Expand = 'Expand',
  Subtotal = 'Subtotal',
  GrandTotal = 'GrandTotal',
  MultipleGrandTotal = 'MultipleGrandTotal',
}

export enum PivotDataFieldDataTypeEnum {
  text = 'text',
  number = 'number',
  boolean = 'boolean',
  date = 'date',
  blank = 'blank',
  other = 'other',
}

export enum PivotDataFieldSortOperatorEnum {
  ascending = 'ascending',
  descending = 'descending',
  custom = 'custom',
}

export enum PivotDataFieldSortTypeEnum {
  value = 'value',
  field = 'field',
}

export enum PivotDataFieldTypeEnum {
  defaultNormalField = 'defaultNormalField',
  numberGroupField = 'numberGroupField',
  dateGroupField = 'dateGroupField',
  textGroupField = 'textGroupField',
  customGroupField = 'customGroupField',
}

export enum PivotDateGroupFieldDateTypeEnum {
  Minute = 'Minute',
  Hour = 'Hour',
  HourMinute = 'HourMinute',
  Date = 'Date',
  Month = 'Month',
  MonthDate = 'MonthDate',
  Quarter = 'Quarter',
  Year = 'Year',
  YearMonth = 'YearMonth',
  YearQuarter = 'YearQuarter',
  YearMonthDate = 'YearMonthDate',
}

export enum PivotDateGroupingMode {
  Legacy = 'Legacy',
  ExcelLike = 'ExcelLike',
}

export enum PivotExcelDateGroupUnit {
  Year = 'Year',
  Quarter = 'Quarter',
  Month = 'Month',
  Day = 'Day',
  Hour = 'Hour',
  Minute = 'Minute',
  Second = 'Second',
}

export enum PivotFilterOperatorEnum {
  captionBeginsWith = 'captionBeginsWith',
  captionBetween = 'captionBetween',
  captionContains = 'captionContains',
  captionEndsWith = 'captionEndsWith',
  captionEqual = 'captionEqual',
  captionGreaterThan = 'captionGreaterThan',
  captionGreaterThanOrEqual = 'captionGreaterThanOrEqual',
  captionLessThan = 'captionLessThan',
  captionLessThanOrEqual = 'captionLessThanOrEqual',
  captionNotBeginsWith = 'captionNotBeginsWith',
  captionNotBetween = 'captionNotBetween',
  captionNotContains = 'captionNotContains',
  captionNotEndsWith = 'captionNotEndsWith',
  captionNotEqual = 'captionNotEqual',
  count = 'count',
  dateBetween = 'dateBetween',
  dateEqual = 'dateEqual',
  dateNewerThan = 'dateNewerThan',
  dateNewerThanOrEqual = 'dateNewerThanOrEqual',
  dateNotBetween = 'dateNotBetween',
  dateNotEqual = 'dateNotEqual',
  dateOlderThan = 'dateOlderThan',
  dateOlderThanOrEqual = 'dateOlderThanOrEqual',
  lastMonth = 'lastMonth',
  lastQuarter = 'lastQuarter',
  lastWeek = 'lastWeek',
  lastYear = 'lastYear',
  M1 = 'M1',
  M2 = 'M2',
  M3 = 'M3',
  M4 = 'M4',
  M5 = 'M5',
  M6 = 'M6',
  M7 = 'M7',
  M8 = 'M8',
  M9 = 'M9',
  M10 = 'M10',
  M11 = 'M11',
  M12 = 'M12',
  nextMonth = 'nextMonth',
  nextQuarter = 'nextQuarter',
  nextWeek = 'nextWeek',
  nextYear = 'nextYear',
  percent = 'percent',
  Q1 = 'Q1',
  Q2 = 'Q2',
  Q3 = 'Q3',
  Q4 = 'Q4',
  sum = 'sum',
  thisMonth = 'thisMonth',
  thisQuarter = 'thisQuarter',
  thisWeek = 'thisWeek',
  thisYear = 'thisYear',
  today = 'today',
  tomorrow = 'tomorrow',
  unknown = 'unknown',
  valueBetween = 'valueBetween',
  valueEqual = 'valueEqual',
  valueGreaterThan = 'valueGreaterThan',
  valueGreaterThanOrEqual = 'valueGreaterThanOrEqual',
  valueLessThan = 'valueLessThan',
  valueLessThanOrEqual = 'valueLessThanOrEqual',
  valueNotBetween = 'valueNotBetween',
  valueNotEqual = 'valueNotEqual',
  yearToDate = 'yearToDate',
  yesterday = 'yesterday',
}

export enum PivotFilterTypeEnum {
  CustomFilter = 'CustomFilter',
  ValueFilter = 'ValueFilter',
  ManualFilter = 'ManualFilter',
  RecordFilter = 'RecordFilter',
}

export enum PivotLayoutTypeEnum {
  compact = 'compact',
  outline = 'outline',
  tabular = 'tabular',
}

export enum PivotShowAsBaseItemTypeEnum {
  item = 'item',
  previous = 'previous',
  next = 'next',
}

export enum PivotShowAsTypeEnum {
  normal = 'normal',
  percentOfColumnTotal = 'percentOfColumnTotal',
  percentOfRowTotal = 'percentOfRowTotal',
  percentOfGrandTotal = 'percentOfGrandTotal',
  percentOfParentColumnTotal = 'percentOfParentColumnTotal',
  percentOfParentRowTotal = 'percentOfParentRowTotal',
  percentOfParentGrandTotal = 'percentOfParentGrandTotal',
  index = 'index',
  differenceFrom = 'differenceFrom',
  percentDifferenceFrom = 'percentDifferenceFrom',
  runningTotal = 'runningTotal',
  percentRunningTotal = 'percentRunningTotal',
  percentOf = 'percentOf',
  percentOfParent = 'percentOfParent',
  rankAscending = 'rankAscending',
  rankDescending = 'rankDescending',
}

export enum PivotSubtotalPositionEnum {
  top = 'top',
  bottom = 'bottom',
}

export enum PivotSubtotalTypeEnum {
  average = 'average',
  count = 'count',
  countNums = 'countNums',
  max = 'max',
  min = 'min',
  product = 'product',
  stdDev = 'stdDev',
  stdDevp = 'stdDevp',
  sum = 'sum',
  var = 'var',
  varp = 'varp',
}

export enum PivotTableChangeTypeEnum {
  AddField = 'AddField',
  SetSubtotalType = 'SetSubtotalType',
  RemoveField = 'RemoveField',
  RenameField = 'RenameField',
  SetFilterInfo = 'SetFilterInfo',
  SetSortInfo = 'SetSortInfo',
  UpdateFieldPosition = 'UpdateFieldPosition',
  UpdateValuePosition = 'UpdateValuePosition',
  SetOptions = 'SetOptions',
  SetFieldFormat = 'SetFieldFormat',
  SetCollapse = 'SetCollapse',
  UpdateSource = 'UpdateSource',
  SetValueFilter = 'SetValueFilter',
  SetLayout = 'SetLayout',
  SetShowDataAs = 'SetShowDataAs',
}

export enum PivotTableFiledAreaEnum {
  Column = 1,
  Row = 2,
  Value = 3,
  Filter = 4,
  Hidden = 5,
}

export enum PivotTableValuePositionEnum {
  None = -1,
  Column = 1,
  Row = 2,
}

export enum PivotViewCellValueTypeEnum {
  blank = 'blank',
  date = 'date',
  other = 'other',
}

export enum PivotChartSourceKind {
  Range = 'range',
  PivotTable = 'pivotTable',
}

export enum PrintAlign {
  Start = 'start',
  End = 'end',
  Middle = 'middle',
}

export enum PrintArea {
  CurrentSheet = 'CurrentSheet',
  workbook = 'workbook',
  CurrentSelection = 'CurrentSelection',
  AllSelection = 'AllSelection',
}

export enum PrintDirection {
  Portrait = 'portrait',
  Landscape = 'landscape',
}

export enum PrintFreeze {
  Row = 'Row',
  Column = 'Column',
}

export enum PrintHeaderFooter {
  PageSize = 'PageSize',
  WorkbookTitle = 'WorkbookTitle',
  WorksheetTitle = 'WorksheetTitle',
  Date = 'Date',
  Time = 'Time',
}

export enum PrintHeaderFooterSymbol {
  WorkbookTitle = '&F',
  WorksheetTitle = '&A',
  DateA = '&D',
  DateB = '&D',
  DateC = '&D',
  DateD = '&D',
  DateE = '&D',
  TimeA = '&T',
  TimeB = '&T',
  TimeC = '&T',
  TimeD = '&T',
  Page = '&P',
  SheetPage = '&P',
  PageTotal = '&N',
  SheetPageTotal = '&N',
}

export enum PrintPaperMargin {
  Normal = 'Normal',
  Narrow = 'Narrow',
  Wide = 'Wide',
  None = 'None',
  Custom = 'Custom',
}

export enum PrintPaperSize {
  Letter = 'Letter',
  Tabloid = 'Tabloid',
  Legal = 'Legal',
  Statement = 'Statement',
  Executive = 'Executive',
  Folio = 'Folio',
  A3 = 'A3',
  A4 = 'A4',
  A5 = 'A5',
  B4 = 'B4',
  B5 = 'B5',
}

export enum PrintScale {
  Origin = 'Origin',
  FitWidth = 'FitWidth',
  FitHeight = 'FitHeight',
  FitPage = 'FitPage',
  Custom = 'Custom',
}

export enum FilterSelectionMode {
  All = 'all',
  Include = 'include',
  Exclude = 'exclude',
}

export enum RecordValueType {
  Blank = 'blank',
  String = 'string',
  Number = 'number',
  Date = 'date',
  Boolean = 'boolean',
  Error = 'error',
}

export enum SlicerCacheCrossFilter {
  None = 'none',
  ShowItemsWithDataAtTop = 'showItemsWithDataAtTop',
  ShowItemsWithNoData = 'showItemsWithNoData',
}

export enum SlicerCacheSortOrder {
  Ascending = 'ascending',
  Descending = 'descending',
}

export enum SlicerChangedKind {
  Definition = 'definition',
  Cache = 'cache',
  Drawing = 'drawing',
  Filter = 'filter',
}

export enum SlicerControlKind {
  Slicer = 'slicer',
  Timeline = 'timeline',
}

export enum SlicerSourceKind {
  Table = 'table',
  Pivot = 'pivot',
}

export enum SlicerStyleType {
  UnselectedItemWithData = 'unselectedItemWithData',
  SelectedItemWithData = 'selectedItemWithData',
  UnselectedItemWithNoData = 'unselectedItemWithNoData',
  SelectedItemWithNoData = 'selectedItemWithNoData',
  HoveredUnselectedItemWithData = 'hoveredUnselectedItemWithData',
  HoveredSelectedItemWithData = 'hoveredSelectedItemWithData',
  HoveredUnselectedItemWithNoData = 'hoveredUnselectedItemWithNoData',
  HoveredSelectedItemWithNoData = 'hoveredSelectedItemWithNoData',
}

export enum SlicerTargetKind {
  Table = 'table',
  PivotTable = 'pivotTable',
  PivotChart = 'pivotChart',
  OwnedPivotChart = 'ownedPivotChart',
}

export enum TimelineLevel {
  Year = 'year',
  Quarter = 'quarter',
  Month = 'month',
  Day = 'day',
}

export enum TimelineStyleType {
  SelectionLabel = 'selectionLabel',
  TimeLevel = 'timeLevel',
  PeriodLabel1 = 'periodLabel1',
  PeriodLabel2 = 'periodLabel2',
  SelectedTimeBlock = 'selectedTimeBlock',
  UnselectedTimeBlock = 'unselectedTimeBlock',
  SelectedTimeBlockSpace = 'selectedTimeBlockSpace',
}

export enum SparklineTypeEnum {
  LINE_CHART = 'LINE_CHART',
  BAR_CHART = 'BAR_CHART',
  COLUMN_CHART = 'BAR_CHART',
  PROFIT_AND_LOSS_CHART = 'PROFIT_AND_LOSS_CHART',
  WIN_LOSS_CHART = 'PROFIT_AND_LOSS_CHART',
  PIE_CHART = 'PIE_CHART',
}

export enum SparklineThemeTypeEnum {
  DEFAULT = 'DEFAULT',
  CUSTOM = 'CUSTOM',
}

export enum ExchangeFormat {
  XLSX = 'xlsx',
  CSV = 'csv',
  TSV = 'tsv',
}

export enum FormulaReferenceType {
  SHEET_RANGE = 'sheetRange',
  TABLE_COLUMN = 'tableColumn',
}

export enum FormulaShapeResultStatus {
  EMPTY = 'EMPTY',
  PENDING = 'PENDING',
  SUCCESS = 'SUCCESS',
  ERROR = 'ERROR',
}

export enum SheetDrawingAnchorType {
  Position = '0',
  Both = '1',
  None = '2',
}

export enum DrawingType {
  UNRECOGNIZED = -1,
  DRAWING_SHAPE = 0,
  DRAWING_IMAGE = 1,
  DRAWING_CHART = 2,
  DRAWING_GROUP = 3,
  DRAWING_DOM = 4,
}

export enum ColumnSeparatorType {
  COLUMN_SEPARATOR_STYLE_UNSPECIFIED = 0,
  NONE = 1,
  BETWEEN_EACH_COLUMN = 2,
}

export enum DocumentFlavor {
  UNSPECIFIED = 0,
  TRADITIONAL = 1,
  MODERN = 2,
  DRAWINGML = 3,
}

export enum SectionType {
  SECTION_TYPE_UNSPECIFIED = 0,
  CONTINUOUS = 1,
  NEXT_COLUMN = 2,
  NEXT_PAGE = 3,
  EVEN_PAGE = 4,
  ODD_PAGE = 5,
}

export enum TableColumnFilterTypeEnum {
  manual = 'manual',
  condition = 'condition',
}

export enum TableConditionTypeEnum {
  logic = 'logic',
  string = 'string',
  number = 'number',
  date = 'date',
}

export enum TableDateCompareTypeEnum {
  Equal = 'equal',
  NotEqual = 'notEqual',
  After = 'after',
  AfterOrEqual = 'afterOrEqual',
  Before = 'before',
  BeforeOrEqual = 'beforeOrEqual',
  Between = 'between',
  NotBetween = 'notBetween',
  Today = 'today',
  Yesterday = 'yesterday',
  Tomorrow = 'tomorrow',
  ThisWeek = 'thisWeek',
  LastWeek = 'lastWeek',
  NextWeek = 'nextWeek',
  ThisMonth = 'thisMonth',
  LastMonth = 'lastMonth',
  NextMonth = 'nextMonth',
  ThisQuarter = 'thisQuarter',
  LastQuarter = 'lastQuarter',
  NextQuarter = 'nextQuarter',
  ThisYear = 'thisYear',
  LastYear = 'lastYear',
  NextYear = 'nextYear',
  YearToDate = 'yearToDate',
  M1 = 'M1',
  M2 = 'M2',
  M3 = 'M3',
  M4 = 'M4',
  M5 = 'M5',
  M6 = 'M6',
  M7 = 'M7',
  M8 = 'M8',
  M9 = 'M9',
  M10 = 'M10',
  M11 = 'M11',
  M12 = 'M12',
  Q1 = 'Q1',
  Q2 = 'Q2',
  Q3 = 'Q3',
  Q4 = 'Q4',
}

export enum TableNumberCompareTypeEnum {
  Equal = 'equal',
  NotEqual = 'notEqual',
  GreaterThan = 'greaterThan',
  GreaterThanOrEqual = 'greaterThanOrEqual',
  LessThan = 'lessThan',
  LessThanOrEqual = 'lessThanOrEqual',
  Between = 'between',
  NotBetween = 'notBetween',
}

export enum TableStringCompareTypeEnum {
  Equal = 'equal',
  NotEqual = 'notEqual',
  Contains = 'contains',
  NotContains = 'notContains',
  StartsWith = 'startsWith',
  EndsWith = 'endsWith',
}

// ============================================================================
// 4. Shape & SmartArt Enums and Sub-Types
// ============================================================================

export enum ShapeTypeEnum {
  None = 'none',
  SmartArt = 'smartArt',
  Rect = 'rect',
  RoundRect = 'roundRect',
  Ellipse = 'ellipse',
  Diamond = 'diamond',
  Triangle = 'triangle',
  RightTriangle = 'rtTriangle',
  Parallelogram = 'parallelogram',
  Trapezoid = 'trapezoid',
  Hexagon = 'hexagon',
  Octagon = 'octagon',
  Plus = 'plus',
  Star4 = 'star4',
  Star5 = 'star5',
  Star6 = 'star6',
  Star7 = 'star7',
  Star8 = 'star8',
  Star10 = 'star10',
  Star12 = 'star12',
  Star16 = 'star16',
  Star24 = 'star24',
  Star32 = 'star32',
  Round1Rect = 'round1Rect',
  Round2SameRect = 'round2SameRect',
  Round2DiagRect = 'round2DiagRect',
  Snip1Rect = 'snip1Rect',
  SnipRoundRect = 'snipRoundRect',
  Snip2SameRect = 'snip2SameRect',
  Snip2DiagRect = 'snip2DiagRect',
  Plaque = 'plaque',
  Frame = 'frame',
  HalfFrame = 'halfFrame',
  Corner = 'corner',
  DiagStripe = 'diagStripe',
  Chord = 'chord',
  Arc = 'arc',
  LeftCircularArrow = 'leftCircularArrow',
  LeftRightCircularArrow = 'leftRightCircularArrow',
  SwooshArrow = 'swooshArrow',
  LeftRightRibbon = 'leftRightRibbon',
  Heptagon = 'heptagon',
  HomePlate = 'homePlate',
  RightArrow = 'rightArrow',
  LeftArrow = 'leftArrow',
  UpArrow = 'upArrow',
  DownArrow = 'downArrow',
  LeftRightArrow = 'leftRightArrow',
  UpDownArrow = 'upDownArrow',
  QuadArrow = 'quadArrow',
  LeftRightUpArrow = 'leftRightUpArrow',
  BentArrow = 'bentArrow',
  UturnArrow = 'uturnArrow',
  LeftUpArrow = 'leftUpArrow',
  BentUpArrow = 'bentUpArrow',
  CurvedRightArrow = 'curvedRightArrow',
  CurvedLeftArrow = 'curvedLeftArrow',
  CurvedUpArrow = 'curvedUpArrow',
  CurvedDownArrow = 'curvedDownArrow',
  StripedRightArrow = 'stripedRightArrow',
  NotchedRightArrow = 'notchedRightArrow',
  Pentagon = 'pentagon',
  Chevron = 'chevron',
  RightArrowCallout = 'rightArrowCallout',
  DownArrowCallout = 'downArrowCallout',
  LeftArrowCallout = 'leftArrowCallout',
  UpArrowCallout = 'upArrowCallout',
  LeftRightArrowCallout = 'leftRightArrowCallout',
  UpDownArrowCallout = 'upDownArrowCallout',
  QuadArrowCallout = 'quadArrowCallout',
  CircularArrow = 'circularArrow',
  MathPlus = 'mathPlus',
  MathMinus = 'mathMinus',
  MathMultiply = 'mathMultiply',
  MathDivide = 'mathDivide',
  MathEqual = 'mathEqual',
  MathNotEqual = 'mathNotEqual',
  FlowchartProcess = 'flowChartProcess',
  FlowchartAlternateProcess = 'flowChartAlternateProcess',
  FlowchartDecision = 'flowChartDecision',
  FlowChartInputOutput = 'flowChartInputOutput',
  FlowchartPredefinedProcess = 'flowChartPredefinedProcess',
  FlowchartInternalStorage = 'flowChartInternalStorage',
  FlowchartDocument = 'flowChartDocument',
  FlowchartMultiDocument = 'flowChartMultidocument',
  FlowchartTerminator = 'flowChartTerminator',
  FlowchartPreparation = 'flowChartPreparation',
  FlowchartManualInput = 'flowChartManualInput',
  FlowchartManualOperation = 'flowChartManualOperation',
  FlowchartConnector = 'flowChartConnector',
  FlowchartOffPageConnector = 'flowChartOffpageConnector',
  FlowchartPunchedCard = 'flowChartPunchedCard',
  FlowchartPunchedTape = 'flowChartPunchedTape',
  FlowchartSummingJunction = 'flowChartSummingJunction',
  FlowchartOr = 'flowChartOr',
  FlowchartCollate = 'flowChartCollate',
  FlowchartSort = 'flowChartSort',
  FlowchartExtract = 'flowChartExtract',
  FlowchartMerge = 'flowChartMerge',
  FlowchartOnlineStorage = 'flowChartOnlineStorage',
  FlowChartOfflineStorage = 'flowChartOfflineStorage',
  FlowchartDelay = 'flowChartDelay',
  FlowchartMagneticTape = 'flowChartMagneticTape',
  FlowchartMagneticDisk = 'flowChartMagneticDisk',
  FlowchartMagneticDrum = 'flowChartMagneticDrum',
  FlowchartDisplay = 'flowChartDisplay',
  WedgeRectCallout = 'wedgeRectCallout',
  WedgeRoundRectCallout = 'wedgeRoundRectCallout',
  WedgeEllipseCallout = 'wedgeEllipseCallout',
  CloudCallout = 'cloudCallout',
  BorderCallout1 = 'borderCallout1',
  BorderCallout2 = 'borderCallout2',
  BorderCallout3 = 'borderCallout3',
  AccentCallout1 = 'accentCallout1',
  AccentCallout2 = 'accentCallout2',
  AccentCallout3 = 'accentCallout3',
  Callout1 = 'callout1',
  Callout2 = 'callout2',
  Callout3 = 'callout3',
  AccentBorderCallout1 = 'accentBorderCallout1',
  AccentBorderCallout2 = 'accentBorderCallout2',
  AccentBorderCallout3 = 'accentBorderCallout3',
  Ribbon = 'ribbon',
  Ribbon2 = 'ribbon2',
  EllipseRibbon = 'ellipseRibbon',
  EllipseRibbon2 = 'ellipseRibbon2',
  VerticalScroll = 'verticalScroll',
  HorizontalScroll = 'horizontalScroll',
  Wave = 'wave',
  DoubleWave = 'doubleWave',
  Cube = 'cube',
  Can = 'can',
  LightningBolt = 'lightningBolt',
  Heart = 'heart',
  Sun = 'sun',
  Moon = 'moon',
  SmileyFace = 'smileyFace',
  IrregularSeal1 = 'irregularSeal1',
  IrregularSeal2 = 'irregularSeal2',
  FoldedCorner = 'foldedCorner',
  Bevel = 'bevel',
  Donut = 'donut',
  NoSmoking = 'noSmoking',
  BlockArc = 'blockArc',
  Teardrop = 'teardrop',
  PieWedge = 'pieWedge',
  Pie = 'pie',
  Funnel = 'funnel',
  Gear6 = 'gear6',
  Gear9 = 'gear9',
  Decagon = 'decagon',
  Dodecagon = 'dodecagon',
  CornerTabs = 'cornerTabs',
  PlaqueTabs = 'plaqueTabs',
  SquareTabs = 'squareTabs',
  LeftBrace = 'leftBrace',
  RightBrace = 'rightBrace',
  LeftBracket = 'leftBracket',
  RightBracket = 'rightBracket',
  BracePair = 'bracePair',
  BracketPair = 'bracketPair',
  ActionButtonBackPrevious = 'actionButtonBackPrevious',
  ActionButtonForwardNext = 'actionButtonForwardNext',
  ActionButtonBeginning = 'actionButtonBeginning',
  ActionButtonEnd = 'actionButtonEnd',
  ActionButtonHome = 'actionButtonHome',
  ActionButtonInformation = 'actionButtonInformation',
  ActionButtonReturn = 'actionButtonReturn',
  ActionButtonMovie = 'actionButtonMovie',
  ActionButtonDocument = 'actionButtonDocument',
  ActionButtonSound = 'actionButtonSound',
  ActionButtonHelp = 'actionButtonHelp',
  ActionButtonBlank = 'actionButtonBlank',
  ChartPlus = 'chartPlus',
  ChartStar = 'chartStar',
  ChartX = 'chartX',
  Cloud = 'cloud',
  LineInv = 'lineInv',
  NonIsoscelesTrapezoid = 'nonIsoscelesTrapezoid',
  Line = 'line',
  StraightConnector1 = 'straightConnector1',
  BentConnector2 = 'bentConnector2',
  BentConnector3 = 'bentConnector3',
  BentConnector4 = 'bentConnector4',
  BentConnector5 = 'bentConnector5',
  CurvedConnector2 = 'curvedConnector2',
  CurvedConnector3 = 'curvedConnector3',
  CurvedConnector4 = 'curvedConnector4',
  CurvedConnector5 = 'curvedConnector5',
}

export enum ImageFillModeEnum {
  Stretch = 1,
  Tile = 2,
}

export const ShapeImageFillModeEnum = ImageFillModeEnum;

export enum ShapeImageSourceTypeEnum {
  URL = 'URL',
  UUID = 'UUID',
  BASE64 = 'BASE64',
}

export type ImageSourceTypeEnum = ShapeImageSourceTypeEnum | string;

export enum ShapeArrowSizeEnum {
  Small = 1,
  Medium = 2,
  Large = 3,
}

export enum ShapeArrowTypeEnum {
  None = 0,
  Arrow = 1,
  OpenArrow = 2,
  DiamondArrow = 3,
  StealthArrow = 4,
  OvalArrow = 5,
}

export enum ShapeFillEnum {
  NoFill = 1,
  SolidFill = 2,
  GradientFill = 3,
  PatternFill = 4,
  PictureFill = 5,
}

export enum ShapeGradientTypeEnum {
  Linear = 1,
  Radial = 2,
  Angular = 3,
  Diamond = 4,
}

export enum ShapeLineCapEnum {
  Flat = 1,
  Round = 2,
  Square = 3,
}

export enum ShapeLineDashEnum {
  Solid = 1,
  RoundDot = 2,
  SquareDot = 3,
  Dash = 4,
  DashDot = 5,
  LongDash = 6,
  LongDashDot = 7,
  LongDashDotDot = 8,
  SystemDash = 9,
  SystemDashDot = 10,
  SystemDashDotDot = 11,
}

export enum ShapeLineJoinEnum {
  Miter = 1,
  Round = 2,
  Bevel = 3,
}

export enum ShapeLineTypeEnum {
  NoLine = 1,
  SolidLine = 2,
  GradientLine = 3,
}

export enum ShapeSketchTypeEnum {
  None = 1,
  Curved = 2,
  Freehand = 3,
  HandDrawn = 4,
}

export enum ShapeCameraPresetEnum {
  OrthographicFront = 'orthographicFront',
  PerspectiveFront = 'perspectiveFront',
  IsometricTopUp = 'isometricTopUp',
}

export enum ShapeLightRigDirectionEnum {
  Top = 't',
  TopLeft = 'tl',
  TopRight = 'tr',
  Bottom = 'b',
  Left = 'l',
  Right = 'r',
}

export enum ShapeLightRigPresetEnum {
  ThreePt = 'threePt',
  Balanced = 'balanced',
  Soft = 'soft',
  Flat = 'flat',
}

export enum ShapeMaterialPresetEnum {
  WarmMatte = 'warmMatte',
  Plastic = 'plastic',
  Metal = 'metal',
  Flat = 'flat',
}

export enum ShapeBevelPresetEnum {
  Circle = 'circle',
  RelaxedInset = 'relaxedInset',
  Angle = 'angle',
  SoftRound = 'softRound',
}

export enum ShapeOperatorEnum {
  Val = 'val',
  Pin = 'pin',
  AddSub = '+-',
  MulDiv = '*/',
  AddDiv = '+/',
  Abs = 'abs',
  Max = 'max',
  Min = 'min',
  IfElse = '?:',
  Sin = 'sin',
  Cos = 'cos',
  Tan = 'tan',
  Atan2 = 'at2',
  Mod = 'mod',
  Sqrt = 'sqrt',
  Cat2 = 'cat2',
  Sat2 = 'sat2',
}

export enum ShapeTextAutoFitType {
  NoAutoFit = 'noAutoFit',
  NormAutoFit = 'normAutoFit',
  SpAutoFit = 'spAutoFit',
}

export enum ShapeTextDirection {
  Horz = 'horz',
  Vert = 'vert',
  Vert270 = 'vert270',
  WordArtVert = 'wordArtVert',
  EaVert = 'eaVert',
  MongolianVert = 'mongolianVert',
  WordArtVertRtl = 'wordArtVertRtl',
}

export enum ShapeTextWrapType {
  None = 'none',
  Square = 'square',
}

export enum SmartArtCategoryEnum {
  All = 'all',
  List = 'list',
  Process = 'process',
  Cycle = 'cycle',
  Hierarchy = 'hierarchy',
  Relationship = 'relationship',
  Matrix = 'matrix',
  Pyramid = 'pyramid',
  Picture = 'picture',
  Timeline = 'timeline',
  Team = 'team',
  TextCard = 'textCard',
}

export enum SmartArtDirectionEnum {
  LeftToRight = 'ltr',
  RightToLeft = 'rtl',
  Normal = 'norm',
  Reversed = 'rev',
}

export enum SmartArtInsertPositionEnum {
  Before = 'before',
  After = 'after',
  Above = 'above',
  Below = 'below',
  Child = 'child',
  Assistant = 'assistant',
}

export enum SmartArtNodeRoleEnum {
  Content = 'content',
  Node = 'node',
  Assistant = 'assistant',
}

export enum SmartArtTextFontSizeModeEnum {
  Auto = 'auto',
  Manual = 'manual',
  Fixed = 'fixed',
}

export interface IShapeLineStyle {
  color?: string;
  width?: number;
  opacity?: number;
  cornerRadius?: number;
  dashType?: ShapeLineDashEnum;
  capType?: ShapeLineCapEnum;
  lineJoinType?: ShapeLineJoinEnum;
  lineStrokeType?: ShapeLineTypeEnum;
  sketchType?: ShapeSketchTypeEnum;
}

export interface IShapeAdjustItem {
  type: 'ahXY' | 'ahPolar';
  gdRefX?: string;
  gdRefR?: string;
  minX?: string | number;
  maxX?: string | number;
  minR?: string | number;
  maxR?: string | number;
  gdRefY?: string;
  gdRefAng?: string;
  minY?: string | number;
  maxY?: string | number;
  minAng?: string | number;
  maxAng?: string | number;
  pos: { x: string | number; y: string | number };
}

export type PathCommandType = 'M' | 'L' | 'C' | 'Q' | 'A' | 'Z' | 'z';

export interface IGdContextBase {
  w: number;
  h: number;
  l: number;
  t: number;
  r: number;
  b: number;
}

export interface IGdContext extends IGdContextBase {
  [key: string]: number;
}

export interface IPathCommand {
  command: PathCommandType | string;
  points: Array<string | number>;
}

export interface IShapePath {
  w?: number;
  h?: number;
  fill?: 'none' | 'norm' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess' | 'evenodd';
  stroke?: boolean;
  extrusionOk?: boolean;
  data?: string;
  dataArray?: IPathCommand[];
}

export type ShapeOperatorValue = [ShapeOperatorEnum | string, ...(string | number)[]];

export interface IPresetShapeConfig {
  arcAngleMode?: 'visual' | 'parametric';
  adjustValues?: Record<string, ShapeOperatorValue | number>;
  gd?: Record<string, ShapeOperatorValue>;
  gdKeyList?: string[];
  ahLst?: IShapeAdjustItem[];
  cxnLst?: Array<{ ang: string | number; x: string | number; y: string | number }>;
  rect?: { l: string | number; t: string | number; r: string | number; b: string | number };
  pathLst?: IShapePath[];
}

export interface IShapeBevel3D {
  width?: number;
  height?: number;
  preset?: ShapeBevelPresetEnum;
}

export interface IShape3D {
  z?: number;
  extrusionHeight?: number;
  contourWidth?: number;
  material?: ShapeMaterialPresetEnum;
  topBevel?: IShapeBevel3D;
  bottomBevel?: IShapeBevel3D;
  extrusionColor?: string;
  contourColor?: string;
}

export interface IShape3DRotation {
  latitude?: number;
  longitude?: number;
  revolution?: number;
}

export interface IShape3DVector {
  x: number;
  y: number;
  z: number;
}

export interface IShape3DCameraProjection {
  rotation?: IShape3DRotation;
  verticalOffsetRatio?: number;
  verticalScale?: number;
}

export interface ISmartArtTransform {
  left: number;
  top: number;
  width: number;
  height: number;
  rotation?: number;
  flipX?: boolean;
  flipY?: boolean;
}

export interface IShapeScene3D {
  viewport?: { x: number; y: number; width: number; height: number } & Partial<ISmartArtTransform>;
  camera: {
    preset: ShapeCameraPresetEnum;
    fieldOfView?: number;
    zoom?: number;
    rotation?: IShape3DRotation;
    projection?: IShape3DCameraProjection;
  };
  lightRig: {
    preset: ShapeLightRigPresetEnum;
    direction: ShapeLightRigDirectionEnum;
    rotation?: IShape3DRotation;
  };
  backdrop?: {
    anchor: IShape3DVector;
    normal: IShape3DVector;
    upVector: IShape3DVector;
  };
}

export interface IShapeReflectionEffect {
  blurRadius?: number;
  startAlpha?: number;
  endAlpha?: number;
  distance?: number;
  direction?: number;
  scaleY?: number;
}

export interface IShapeSoftEdgeEffect {
  radius: number;
}

export interface IShapeTextRectPadding {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface IShapeTextAlign {
  hAlign?: HorizontalAlign;
  vAlign?: VerticalAlign;
  textDirection?: ShapeTextDirection;
}

export interface IShapeTextBodyBehavior {
  autoFitType?: ShapeTextAutoFitType;
  textWrap?: ShapeTextWrapType;
  padding?: Partial<IShapeTextRectPadding>;
}

export interface IShapeTextDataModel {
  dataStream?: string;
  textRuns?: Array<{ st: number; ed: number; ts?: Record<string, unknown> }>;
}

export interface IShapeText extends IShapeTextAlign, IShapeTextBodyBehavior {
  text?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  fontSize?: number;
  fontFamily?: string;
  color?: string;
  opacity?: number;
}

export interface ICustomShapeTextData extends IShapeTextAlign, IShapeTextBodyBehavior {
  text?: string;
  dataModel?: IShapeTextDataModel;
}

export type IShapeTextData = IShapeText | ICustomShapeTextData;

export interface IShapeFormulaBinding {
  formula: string;
  animationEnabled?: boolean;
  numberFormat?: { pattern: string };
  lastValue?: unknown;
  externalReferences?: Array<{
    qualifier: string;
    sourceUnitId: string;
    sourceUnitType?: number;
  }>;
}

export interface IShapeRelationItem {
  shapeId: string;
  connectionSiteIndex: number;
}

export interface IShapeRelation {
  from?: IShapeRelationItem;
  to?: IShapeRelationItem;
}

export interface IBasicShapeData {
  shapeType?: ShapeTypeEnum | string;
  isTextBox?: boolean;
  fill?: {
    color?: string;
    fillType?: ShapeFillEnum;
    opacity?: number;
    gradientType?: ShapeGradientTypeEnum;
    gradientAngle?: number;
    gradientPath?: 'circle' | 'rect' | 'shape';
    gradientStops?: Array<{ position: number; color: string; opacity?: number }>;
    fillImageSource?: string;
    fillImageSourceType?: ImageSourceTypeEnum;
    imageFillMode?: ImageFillModeEnum;
    imageOpacity?: number;
    imageRotateWithShape?: boolean;
  };
  stroke?: IShapeLineStyle;
  adjustValues?: Record<string, number>;
  isCustom?: boolean;
  customGeometry?: IPresetShapeConfig;
  reflection?: IShapeReflectionEffect;
  softEdge?: IShapeSoftEdgeEffect;
  scene3d?: IShapeScene3D;
  shape3d?: IShape3D;
  shapeText?: IShapeTextData;
  textRectPadding?: IShapeTextRectPadding;
  formulaBinding?: IShapeFormulaBinding;
}

export interface ICxnShapeData extends IBasicShapeData {
  points?: Array<{ x: number; y: number }>;
  relation?: IShapeRelation;
  ln?: IShapeLineStyle & {
    startArrow?: { type?: ShapeArrowTypeEnum; size?: ShapeArrowSizeEnum };
    endArrow?: { type?: ShapeArrowTypeEnum; size?: ShapeArrowSizeEnum };
  };
}

export interface ISmartArtDataNode {
  id: string;
  parentId?: string;
  text?: string;
  role?: SmartArtNodeRoleEnum;
  fontSizeMode?: SmartArtTextFontSizeModeEnum;
  children?: ISmartArtDataNode[];
}

export interface ISmartArtPresentationShape {
  id: string;
  nodeId?: string;
  shapeData?: IBasicShapeData;
  transform?: ISmartArtTransform;
}

export interface ISmartArtTopology {
  points?: Array<{ id: string; text?: string }>;
  connections?: Array<{ fromId: string; toId: string }>;
}

export interface ISmartArtDefinitions {
  layoutId?: string;
  category?: SmartArtCategoryEnum;
}

export interface ISmartArtEditCapabilities {
  canInsertNode?: boolean;
  canDeleteNode?: boolean;
  canPromoteDemote?: boolean;
}

export interface ISmartArtData {
  layoutId: string;
  category?: SmartArtCategoryEnum;
  direction?: SmartArtDirectionEnum;
  nodes: ISmartArtDataNode[];
  presentationShapes?: ISmartArtPresentationShape[];
  topology?: ISmartArtTopology;
  definitions?: ISmartArtDefinitions;
  capabilities?: ISmartArtEditCapabilities;
}

export interface ISmartArtShapeData extends IBasicShapeData {
  shapeType: ShapeTypeEnum.SmartArt;
  smartArt: ISmartArtData;
}

export type IShapeData = IBasicShapeData | ICxnShapeData | ISmartArtShapeData;

export function isConnectorShapeType(shapeType: string | undefined): boolean {
  if (!shapeType) return false;
  const lower = shapeType.toLowerCase();
  return (
    lower === 'connector' ||
    lower === 'line' ||
    lower === 'lineinv' ||
    lower.includes('connector')
  );
}

// ============================================================================
// 5. Built-in Slicer & Timeline Styles + Timeline Range / Condition Compilers
// ============================================================================

export const BUILT_IN_SLICER_STYLE_NAMES: readonly string[] = [
  'SlicerStyleLight1',
  'SlicerStyleLight2',
  'SlicerStyleLight3',
  'SlicerStyleLight4',
  'SlicerStyleLight5',
  'SlicerStyleLight6',
  'SlicerStyleDark1',
  'SlicerStyleDark2',
  'SlicerStyleDark3',
  'SlicerStyleDark4',
  'SlicerStyleDark5',
  'SlicerStyleDark6',
];

export const BUILT_IN_TIMELINE_STYLE_NAMES: readonly string[] = [
  'TimeSlicerStyleLight1',
  'TimeSlicerStyleLight2',
  'TimeSlicerStyleLight3',
  'TimeSlicerStyleLight4',
  'TimeSlicerStyleLight5',
  'TimeSlicerStyleLight6',
  'TimeSlicerStyleDark1',
  'TimeSlicerStyleDark2',
  'TimeSlicerStyleDark3',
  'TimeSlicerStyleDark4',
  'TimeSlicerStyleDark5',
  'TimeSlicerStyleDark6',
];

export interface ITimelineRange {
  startDate?: number | string;
  endDate?: number | string;
  useWholeDay?: boolean;
}

export interface ITimelineDateCondition {
  operator?: PivotFilterOperatorEnum | string;
  startDate?: number | string;
  endDate?: number | string;
  expected?: number | string;
  useWholeDay?: boolean;
}

const MS_PER_DAY = 86_400_000;
const EXCEL_1900_EPOCH_UTC = Date.UTC(1899, 11, 30);
const EXCEL_1904_EPOCH_UTC = Date.UTC(1904, 0, 1);

export function excelSerialToIsoDate(
  serial: number,
  dateSystem: DateSystem = DateSystem.Date1900
): string {
  const baseUtc = dateSystem === DateSystem.Date1904 ? EXCEL_1904_EPOCH_UTC : EXCEL_1900_EPOCH_UTC;
  const wholeDays = Math.floor(serial);
  const dt = new Date(baseUtc + wholeDays * MS_PER_DAY);
  const y = dt.getUTCFullYear();
  const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(dt.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function isoDateToExcelSerial(
  raw: string | number,
  dateSystem: DateSystem = DateSystem.Date1900
): number | undefined {
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    return raw;
  }
  const parsed = parseFlexibleSheetDate(raw);
  if (!parsed) return undefined;
  const utc = Date.UTC(parsed.year, parsed.month - 1, parsed.day);
  const baseUtc = dateSystem === DateSystem.Date1904 ? EXCEL_1904_EPOCH_UTC : EXCEL_1900_EPOCH_UTC;
  return Math.round((utc - baseUtc) / MS_PER_DAY);
}

export interface ICompiledTimelineRange {
  startSerial?: number;
  endSerial?: number;
  startIso?: string;
  endIso?: string;
  useWholeDay: boolean;
  matches: (candidate: unknown) => boolean;
}

/**
 * Compiles an `ITimelineRange` into normalized `[startSerial, endSerial)` bounds.
 * When `useWholeDay` is `true`, fractional bounds expand to whole days (`[floor(start), ceil(end))`)
 * while integer end bounds remain exclusive (`[start, end)`).
 */
export function compileTimelineRange(
  range: ITimelineRange | undefined,
  options?: { dateSystem?: DateSystem }
): ICompiledTimelineRange | undefined {
  if (!range || (range.startDate === undefined && range.endDate === undefined)) {
    return undefined;
  }
  const dateSystem = options?.dateSystem ?? DateSystem.Date1900;
  const useWholeDay = Boolean(range.useWholeDay);

  const rawStart =
    range.startDate !== undefined ? isoDateToExcelSerial(range.startDate, dateSystem) : undefined;
  const rawEnd =
    range.endDate !== undefined ? isoDateToExcelSerial(range.endDate, dateSystem) : undefined;

  let startSerial = rawStart;
  let endSerial = rawEnd;

  if (useWholeDay) {
    if (startSerial !== undefined) startSerial = Math.floor(startSerial);
    if (endSerial !== undefined) {
      // If caller passed an ISO string end date (which converts to an integer midnight serial),
      // keep ISO inclusive-day behavior only when input was string; for numeric serials follow Pro `[start, ceil(end))`!
      endSerial =
        typeof range.endDate === 'string' && Number.isInteger(endSerial)
          ? endSerial + 1
          : Math.ceil(endSerial);
    }
  } else if (typeof range.endDate === 'string' && endSerial !== undefined) {
    // String ISO date bounds represent inclusive calendar days in sheet timeline filters
    endSerial = endSerial + 1;
  }

  const startIso =
    startSerial !== undefined ? excelSerialToIsoDate(startSerial, dateSystem) : undefined;
  const endIso =
    endSerial !== undefined
      ? excelSerialToIsoDate(Math.max(startSerial ?? 0, endSerial - 1), dateSystem)
      : undefined;

  return {
    startSerial,
    endSerial,
    startIso,
    endIso,
    useWholeDay,
    matches: (candidate: unknown) => {
      const serial =
        typeof candidate === 'number' || typeof candidate === 'string'
          ? isoDateToExcelSerial(candidate, dateSystem)
          : undefined;
      if (serial === undefined) return false;
      if (startSerial !== undefined && serial < startSerial) return false;
      if (endSerial !== undefined && serial >= endSerial) return false;
      return true;
    },
  };
}

export interface ICompiledTimelineCondition {
  operator: string;
  startSerial?: number;
  endSerial?: number;
  useWholeDay: boolean;
  matches: (candidate: unknown) => boolean;
}

export function compileTimelineCondition(
  condition: ITimelineDateCondition | ITimelineRange | undefined,
  options?: { dateSystem?: DateSystem }
): ICompiledTimelineCondition | undefined {
  if (!condition) return undefined;
  const dateSystem = options?.dateSystem ?? DateSystem.Date1900;
  const cond = condition as ITimelineDateCondition;
  const op = cond.operator ?? PivotFilterOperatorEnum.dateBetween;

  if (
    op === PivotFilterOperatorEnum.dateBetween ||
    (!cond.operator && (cond.startDate !== undefined || cond.endDate !== undefined))
  ) {
    const compiled = compileTimelineRange(
      {
        startDate: cond.startDate,
        endDate: cond.endDate,
        useWholeDay: cond.useWholeDay,
      },
      { dateSystem }
    );
    if (!compiled) return undefined;
    return {
      operator: String(op),
      startSerial: compiled.startSerial,
      endSerial: compiled.endSerial,
      useWholeDay: compiled.useWholeDay,
      matches: compiled.matches,
    };
  }

  const expectedSerial =
    cond.expected !== undefined
      ? isoDateToExcelSerial(cond.expected, dateSystem)
      : cond.startDate !== undefined
        ? isoDateToExcelSerial(cond.startDate, dateSystem)
        : undefined;

  if (/^Q([1-4])$/.test(String(op))) {
    const targetQ = Number(String(op).slice(1));
    return {
      operator: String(op),
      useWholeDay: Boolean(cond.useWholeDay),
      matches: (candidate: unknown) => {
        const dt = parseFlexibleSheetDate(candidate);
        if (!dt) return false;
        return Math.floor((dt.month - 1) / 3) + 1 === targetQ;
      },
    };
  }

  if (/^M([1-9]|1[0-2])$/.test(String(op))) {
    const targetM = Number(String(op).slice(1));
    return {
      operator: String(op),
      useWholeDay: Boolean(cond.useWholeDay),
      matches: (candidate: unknown) => {
        const dt = parseFlexibleSheetDate(candidate);
        return dt ? dt.month === targetM : false;
      },
    };
  }

  return {
    operator: String(op),
    startSerial: expectedSerial,
    useWholeDay: Boolean(cond.useWholeDay),
    matches: (candidate: unknown) => {
      const serial =
        typeof candidate === 'number' || typeof candidate === 'string'
          ? isoDateToExcelSerial(candidate, dateSystem)
          : undefined;
      if (serial === undefined || expectedSerial === undefined) return false;
      switch (op) {
        case PivotFilterOperatorEnum.dateEqual:
          return cond.useWholeDay
            ? Math.floor(serial) === Math.floor(expectedSerial)
            : serial === expectedSerial;
        case PivotFilterOperatorEnum.dateNotEqual:
          return cond.useWholeDay
            ? Math.floor(serial) !== Math.floor(expectedSerial)
            : serial !== expectedSerial;
        case PivotFilterOperatorEnum.dateNewerThan:
          return serial > expectedSerial;
        case PivotFilterOperatorEnum.dateNewerThanOrEqual:
          return serial >= expectedSerial;
        case PivotFilterOperatorEnum.dateOlderThan:
          return serial < expectedSerial;
        case PivotFilterOperatorEnum.dateOlderThanOrEqual:
          return serial <= expectedSerial;
        default:
          return true;
      }
    },
  };
}

export function unionPivotViewRange(ranges: IRange[] | undefined): IRange | undefined {
  if (!ranges || ranges.length === 0) return undefined;
  let startRow = ranges[0].startRow;
  let endRow = ranges[0].endRow;
  let startColumn = ranges[0].startColumn;
  let endColumn = ranges[0].endColumn;
  for (let i = 1; i < ranges.length; i++) {
    startRow = Math.min(startRow, ranges[i].startRow);
    endRow = Math.max(endRow, ranges[i].endRow);
    startColumn = Math.min(startColumn, ranges[i].startColumn);
    endColumn = Math.max(endColumn, ranges[i].endColumn);
  }
  return { startRow, endRow, startColumn, endColumn };
}

// ============================================================================
// 6. Cross-Workbook External Reference Binding & Formula Diagnostics Helpers
// ============================================================================

export const YUDAO_SHEETS_EXTERNAL_REFERENCES = 'YUDAO_SHEETS_EXTERNAL_REFERENCES';

export interface IHostExternalReferenceBinding {
  referenceId: string;
  unitId: string;
  qualifier: string;
  sourceUnitId: string;
  sourceUnitType?: number;
}

export interface IBuildFormulaReferenceOptions {
  hostUnitId: string;
  unit: {
    unitId: string;
    formulaQualifier: string;
  };
  target:
    | {
        kind: FormulaReferenceType.SHEET_RANGE | 'sheetRange';
        sheetName: string;
        range: IRange;
      }
    | {
        kind: FormulaReferenceType.TABLE_COLUMN | 'tableColumn';
        tableName: string;
        columnName: string;
      };
}

export interface IUpsertHostExternalReferenceParams {
  unitId: string;
  qualifier: string;
  sourceUnitId: string;
  sourceUnitType?: number;
  referenceId?: string;
}

export interface IRemoveHostExternalReferenceParams {
  unitId: string;
  qualifier?: string;
  referenceId?: string;
}

const GLOBAL_EXT_REF_KEY = '__YUDAO_SHEETS_EXT_REF_REGISTRY__';

function getGlobalExtRefRegistry(): Map<string, IHostExternalReferenceBinding[]> {
  const g = globalThis as Record<string, unknown>;
  if (!(g[GLOBAL_EXT_REF_KEY] instanceof Map)) {
    g[GLOBAL_EXT_REF_KEY] = new Map<string, IHostExternalReferenceBinding[]>();
  }
  return g[GLOBAL_EXT_REF_KEY] as Map<string, IHostExternalReferenceBinding[]>;
}

const HOST_EXTERNAL_REF_REGISTRY = getGlobalExtRefRegistry();

function isNeedsSingleQuotes(name: string): boolean {
  return /[^A-Za-z0-9_.]/.test(name) || /^\d/.test(name);
}

export function validateExternalQualifier(qualifier: string): boolean {
  if (!qualifier || typeof qualifier !== 'string') return false;
  const trimmed = qualifier.trim();
  if (!trimmed) return false;
  // Reject brackets, single quotes, or positive integers reserved for Excel external link slots
  if (trimmed.includes('[') || trimmed.includes(']') || trimmed.includes("'")) return false;
  if (/^[1-9]\d*$/.test(trimmed)) return false;
  return true;
}

export function getHostExternalReferences(hostUnitId: string): IHostExternalReferenceBinding[] {
  return Tools.deepClone(HOST_EXTERNAL_REF_REGISTRY.get(hostUnitId) ?? []);
}

export function syncExternalReferencesToSnapshot(
  hostUnitId: string,
  snapshot: IWorkbookData | undefined
): void {
  if (!snapshot) return;
  const list = HOST_EXTERNAL_REF_REGISTRY.get(hostUnitId) ?? [];
  const others = (snapshot.resources ?? []).filter(
    (r) => r.name !== YUDAO_SHEETS_EXTERNAL_REFERENCES
  );
  if (list.length > 0) {
    others.push({
      name: YUDAO_SHEETS_EXTERNAL_REFERENCES,
      data: JSON.stringify(list),
    });
  }
  snapshot.resources = others;
}

export function upsertHostExternalReference(
  params: IUpsertHostExternalReferenceParams,
  snapshot?: IWorkbookData
): boolean {
  if (!params?.unitId || !params.sourceUnitId || !validateExternalQualifier(params.qualifier)) {
    return false;
  }
  const qualifier = params.qualifier.trim();
  const cur = HOST_EXTERNAL_REF_REGISTRY.get(params.unitId) ?? [];
  const existingIdx = cur.findIndex(
    (b) =>
      b.qualifier.toLowerCase() === qualifier.toLowerCase() ||
      (params.referenceId && b.referenceId === params.referenceId)
  );
  if (existingIdx >= 0) {
    const existing = cur[existingIdx];
    if (
      existing.sourceUnitId === params.sourceUnitId &&
      existing.qualifier === qualifier &&
      (params.sourceUnitType === undefined || existing.sourceUnitType === params.sourceUnitType)
    ) {
      syncExternalReferencesToSnapshot(params.unitId, snapshot);
      return true;
    }
    cur[existingIdx] = {
      ...existing,
      qualifier,
      sourceUnitId: params.sourceUnitId,
      ...(params.sourceUnitType !== undefined ? { sourceUnitType: params.sourceUnitType } : {}),
    };
  } else {
    cur.push({
      referenceId: params.referenceId || `extref_${params.unitId}_${cur.length + 1}`,
      unitId: params.unitId,
      qualifier,
      sourceUnitId: params.sourceUnitId,
      ...(params.sourceUnitType !== undefined ? { sourceUnitType: params.sourceUnitType } : {}),
    });
  }
  HOST_EXTERNAL_REF_REGISTRY.set(params.unitId, cur);
  syncExternalReferencesToSnapshot(params.unitId, snapshot);
  return true;
}

export function removeHostExternalReference(
  params: IRemoveHostExternalReferenceParams,
  snapshot?: IWorkbookData
): boolean {
  if (!params?.unitId) return false;
  const cur = HOST_EXTERNAL_REF_REGISTRY.get(params.unitId);
  if (!cur || cur.length === 0) return false;
  const qLower = params.qualifier?.trim().toLowerCase();
  const next = cur.filter((b) => {
    if (params.referenceId && b.referenceId === params.referenceId) return false;
    if (qLower && b.qualifier.toLowerCase() === qLower) return false;
    return true;
  });
  if (next.length === cur.length) return false;
  if (next.length === 0) {
    HOST_EXTERNAL_REF_REGISTRY.delete(params.unitId);
  } else {
    HOST_EXTERNAL_REF_REGISTRY.set(params.unitId, next);
  }
  syncExternalReferencesToSnapshot(params.unitId, snapshot);
  return true;
}

export function buildProFormulaReference(
  options: IBuildFormulaReferenceOptions,
  hostSnapshot?: IWorkbookData
): string {
  const isLocal = options.hostUnitId === options.unit.unitId;
  if (!isLocal) {
    if (!validateExternalQualifier(options.unit.formulaQualifier)) {
      throw new Error(`Invalid formulaQualifier: ${options.unit.formulaQualifier}`);
    }
    upsertHostExternalReference(
      {
        unitId: options.hostUnitId,
        qualifier: options.unit.formulaQualifier,
        sourceUnitId: options.unit.unitId,
      },
      hostSnapshot
    );
  }

  if (
    options.target.kind === FormulaReferenceType.TABLE_COLUMN ||
    (options.target.kind as string) === 'tableColumn'
  ) {
    const t = options.target as { tableName: string; columnName: string };
    const localPart = `${t.tableName}[${t.columnName}]`;
    if (isLocal) return localPart;
    return `[${options.unit.formulaQualifier.trim()}]!${localPart}`;
  }

  const r = options.target.range;
  const startA1 = cellCoordsToA1(r.startRow, r.startColumn);
  const endA1 = cellCoordsToA1(r.endRow, r.endColumn);
  const rangePart = startA1 === endA1 ? startA1 : `${startA1}:${endA1}`;
  const sheetName = options.target.sheetName;

  if (isLocal) {
    const escapedSheet = isNeedsSingleQuotes(sheetName)
      ? `'${sheetName.replace(/'/g, "''")}'`
      : sheetName;
    return `${escapedSheet}!${rangePart}`;
  }

  const qualifier = options.unit.formulaQualifier.trim();
  const combined = `[${qualifier}]${sheetName}`;
  const escapedCombined = `'${combined.replace(/'/g, "''")}'`;
  return `${escapedCombined}!${rangePart}`;
}

export interface IParsedStoredA1Reference {
  isExternal: boolean;
  qualifier?: string;
  sheetName?: string;
  endSheetName?: string;
  tableName?: string;
  columnName?: string;
  range?: IRange;
  isSpill: boolean;
  rawRange: string;
}

/**
 * Parses stored A1 formula reference fragments including:
 * - Local cell/range (`A1`, `B2:D10`, `Sheet1!A1:B5`, `'Q1 Sales'!$A$1:$C$10`)
 * - 3D sheet spans (`Jan:Mar!B2:C3`, `'Jan':'Mar'!B2`)
 * - Cross-workbook references (`'[Sales Source]Data'!A1:A10`, `[Sales.xlsx]Data!B2:B5`, `[Sales Base]!Orders[Amount]`)
 * - Dynamic array spill references (`A1#`, `Sheet1!B2#`)
 */
export function parseStoredA1Reference(reference: string): IParsedStoredA1Reference | null {
  if (!reference || typeof reference !== 'string') return null;
  const trimmed = reference.trim().replace(/^=/, '').trim();
  if (!trimmed) return null;

  // Base table structured reference: `[Qualifier]!Table[Col]` or `Table[Col]`
  const extTableMatch = trimmed.match(/^(?:\[([^\]]+)\]!)?([A-Za-z_][A-Za-z0-9_.]*)\[([^\]]+)\]$/);
  if (extTableMatch) {
    return {
      isExternal: Boolean(extTableMatch[1]),
      ...(extTableMatch[1] ? { qualifier: extTableMatch[1] } : {}),
      tableName: extTableMatch[2],
      columnName: extTableMatch[3],
      isSpill: false,
      rawRange: `${extTableMatch[2]}[${extTableMatch[3]}]`,
    };
  }

  let prefix = '';
  let rawRange = trimmed;
  const bangIdx = (() => {
    let inSingleQuote = false;
    for (let i = 0; i < trimmed.length; i++) {
      if (trimmed[i] === "'") {
        if (inSingleQuote && trimmed[i + 1] === "'") {
          i++;
          continue;
        }
        inSingleQuote = !inSingleQuote;
      } else if (trimmed[i] === '!' && !inSingleQuote) {
        return i;
      }
    }
    return -1;
  })();

  if (bangIdx >= 0) {
    prefix = trimmed.slice(0, bangIdx).trim();
    rawRange = trimmed.slice(bangIdx + 1).trim();
  }

  let isExternal = false;
  let qualifier: string | undefined;
  let sheetName: string | undefined;
  let endSheetName: string | undefined;

  if (prefix) {
    const unquoted =
      prefix.startsWith("'") && prefix.endsWith("'")
        ? prefix.slice(1, -1).replace(/''/g, "'")
        : prefix;
    const extMatch = unquoted.match(/^\[([^\]]+)\](.+)$/);
    if (extMatch) {
      isExternal = true;
      qualifier = extMatch[1];
      const shPart = extMatch[2];
      const colonIdx = shPart.indexOf(':');
      if (colonIdx > 0) {
        sheetName = shPart.slice(0, colonIdx).replace(/^'|'$/g, '');
        endSheetName = shPart.slice(colonIdx + 1).replace(/^'|'$/g, '');
      } else {
        sheetName = shPart;
      }
    } else {
      const colonIdx = unquoted.indexOf(':');
      if (colonIdx > 0) {
        sheetName = unquoted.slice(0, colonIdx).replace(/^'|'$/g, '');
        endSheetName = unquoted.slice(colonIdx + 1).replace(/^'|'$/g, '');
      } else {
        sheetName = unquoted;
      }
    }
  }

  const isSpill = rawRange.endsWith('#');
  const cleanRange = isSpill ? rawRange.slice(0, -1) : rawRange;
  const parsedRange = parseA1Range(cleanRange);
  if (!parsedRange) {
    const single = a1ToCellCoords(cleanRange);
    if (!single) return null;
    return {
      isExternal,
      ...(qualifier ? { qualifier } : {}),
      ...(sheetName ? { sheetName } : {}),
      ...(endSheetName ? { endSheetName } : {}),
      range: {
        startRow: single.row,
        endRow: single.row,
        startColumn: single.col,
        endColumn: single.col,
      },
      isSpill,
      rawRange,
    };
  }

  return {
    isExternal,
    ...(qualifier ? { qualifier } : {}),
    ...(sheetName ? { sheetName } : {}),
    ...(endSheetName ? { endSheetName } : {}),
    range: parsedRange,
    isSpill,
    rawRange,
  };
}

export const KNOWN_FORMULA_ERROR_TOKENS = new Set<string>([
  '#DIV/0!',
  '#NAME?',
  '#VALUE!',
  '#NUM!',
  '#N/A',
  '#CYCLE!',
  '#REF!',
  '#SPILL!',
  '#CALC!',
  '#ERROR!',
  '#GETTING_DATA',
  '#NULL!',
]);

export function isFormulaErrorToken(value: unknown): boolean {
  return typeof value === 'string' && KNOWN_FORMULA_ERROR_TOKENS.has(value);
}

export interface IFormulaErrorDiagnostic {
  unitId?: string;
  sheetId: string;
  sheetName: string;
  row: number;
  column: number;
  formula: string;
  errorType: string;
}

export function diagnoseRangeFormulaErrors(
  sheetData: Partial<IWorksheetData>,
  range?: IRange,
  sheetName?: string,
  unitId?: string
): IFormulaErrorDiagnostic[] {
  const out: IFormulaErrorDiagnostic[] = [];
  const cells = sheetData.cellData ?? {};
  const resolvedId = sheetData.id ?? 'sheet-1';
  const resolvedName = sheetName ?? sheetData.name ?? resolvedId;

  // Map shared/array formula IDs (`si`) to their origin formula strings
  const sharedFormulas = new Map<string, string>();
  for (const rowObj of Object.values(cells)) {
    if (!rowObj) continue;
    for (const cell of Object.values(rowObj as Record<string, ICellData>)) {
      if (cell?.si && cell?.f) {
        sharedFormulas.set(cell.si, cell.f);
      }
    }
  }

  for (const [rk, rowObj] of Object.entries(cells)) {
    const r = Number(rk);
    if (Number.isNaN(r) || !rowObj) continue;
    if (range && (r < range.startRow || r > range.endRow)) continue;
    for (const [ck, cell] of Object.entries(rowObj as Record<string, ICellData>)) {
      const c = Number(ck);
      if (Number.isNaN(c) || !cell) continue;
      if (range && (c < range.startColumn || c > range.endColumn)) continue;
      const formula = cell.f || (cell.si ? sharedFormulas.get(cell.si) : undefined);
      // Skip imported cells with cached error values that have no associated formula
      if (!formula) continue;
      if (isFormulaErrorToken(cell.v)) {
        out.push({
          ...(unitId ? { unitId } : {}),
          sheetId: resolvedId,
          sheetName: resolvedName,
          row: r,
          column: c,
          formula,
          errorType: String(cell.v),
        });
      }
    }
  }
  return out;
}

export function diagnoseWorkbookFormulaErrors(
  workbookData: Partial<IWorkbookData>
): IFormulaErrorDiagnostic[] {
  const out: IFormulaErrorDiagnostic[] = [];
  const sheets = workbookData.sheets ?? {};
  const order = workbookData.sheetOrder ?? Object.keys(sheets);
  for (const sid of order) {
    const sh = sheets[sid];
    if (!sh) continue;
    out.push(...diagnoseRangeFormulaErrors(sh, undefined, sh.name || sid, workbookData.id));
  }
  return out;
}

/**
 * Shifts A1 cell and range references in `formulaString` by `(refOffsetX, refOffsetY)`.
 * - Preserves leading `=`, string literals `"..."`, single-quoted sheet names `'...'`,
 *   unquoted sheet qualifiers `Sheet1!`, structured table brackets `Table[Col]`, and function names (`LOG10(`, `ATAN2(`).
 * - Respects `$` column/row anchors unless `ignoreAbsolute === true` (which shifts anchored refs while keeping `$`).
 * - Replaces any shifted reference or range endpoint whose column `< 0` (`> 16383`) or 1-based row `< 1` (`> 1048576`) with `#REF!`.
 */
export function moveFormulaRefOffset(
  formulaString: string,
  refOffsetX: number,
  refOffsetY: number,
  ignoreAbsolute = false
): string {
  if (!formulaString || typeof formulaString !== 'string') {
    return formulaString ?? '';
  }
  const dx = Number.isFinite(refOffsetX) ? Math.trunc(refOffsetX) : 0;
  const dy = Number.isFinite(refOffsetY) ? Math.trunc(refOffsetY) : 0;
  if (dx === 0 && dy === 0) {
    return formulaString;
  }

  let out = '';
  let i = 0;
  const len = formulaString.length;
  const isIdentChar = (c: string): boolean => /[A-Za-z0-9_.]/.test(c);

  while (i < len) {
    const ch = formulaString[i];

    // Double-quoted string literal `"..."` (with `""` escape)
    if (ch === '"') {
      let end = i + 1;
      while (end < len) {
        if (formulaString[end] === '"') {
          if (end + 1 < len && formulaString[end + 1] === '"') {
            end += 2;
            continue;
          }
          end++;
          break;
        }
        end++;
      }
      out += formulaString.slice(i, end);
      i = end;
      continue;
    }

    // Single-quoted sheet qualifier `'My Sheet'` (with `''` escape)
    if (ch === "'") {
      let end = i + 1;
      while (end < len) {
        if (formulaString[end] === "'") {
          if (end + 1 < len && formulaString[end + 1] === "'") {
            end += 2;
            continue;
          }
          end++;
          break;
        }
        end++;
      }
      out += formulaString.slice(i, end);
      i = end;
      continue;
    }

    // Formula error tokens (`#REF!`, `#N/A`, `#DIV/0!`, `#NAME?`, etc.)
    if (ch === '#') {
      const errMatch = formulaString.slice(i).match(/^#[A-Za-z0-9/_]+(?:!|\?)?/);
      if (errMatch) {
        out += errMatch[0];
        i += errMatch[0].length;
        continue;
      }
    }

    // Structured table bracket reference (`Table1[Col]`)
    if (ch === '[' && i > 0 && isIdentChar(formulaString[i - 1])) {
      let depth = 1;
      let end = i + 1;
      while (end < len && depth > 0) {
        if (formulaString[end] === '[') depth++;
        else if (formulaString[end] === ']') depth--;
        end++;
      }
      out += formulaString.slice(i, end);
      i = end;
      continue;
    }

    // External workbook qualifier `[Book1]`
    if (ch === '[') {
      const closeIdx = formulaString.indexOf(']', i + 1);
      if (closeIdx > i) {
        out += formulaString.slice(i, closeIdx + 1);
        i = closeIdx + 1;
        continue;
      }
    }

    const prevCh = i > 0 ? formulaString[i - 1] : '';
    const canStartToken = !prevCh || (!isIdentChar(prevCh) && prevCh !== '$');

    if (canStartToken) {
      const tail = formulaString.slice(i);

      // Unquoted sheet qualifier (`Sheet1!` or 3D `Jan:Mar!`)
      const sheetPrefixMatch = tail.match(
        /^[A-Za-z_][A-Za-z0-9_.]*(?::[A-Za-z_][A-Za-z0-9_.]*)?!/
      );
      if (sheetPrefixMatch) {
        out += sheetPrefixMatch[0];
        i += sheetPrefixMatch[0].length;
        continue;
      }

      // A1 cell reference token
      const cellMatch = tail.match(
        /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)(?![A-Za-z0-9_.(!\[])/
      );
      if (cellMatch) {
        const [fullRef, colDollar, colLetters, rowDollar, rowDigits] = cellMatch;
        const origCol = letterToColIndex(colLetters.toUpperCase());
        const origRow1 = Number.parseInt(rowDigits, 10);

        if (origCol >= 0 && origCol <= 16383 && origRow1 >= 1 && origRow1 <= 1048576) {
          const shiftCol = ignoreAbsolute === true || colDollar !== '$';
          const shiftRow = ignoreAbsolute === true || rowDollar !== '$';
          const nextCol = shiftCol ? origCol + dx : origCol;
          const nextRow1 = shiftRow ? origRow1 + dy : origRow1;

          if (nextCol < 0 || nextCol > 16383 || nextRow1 < 1 || nextRow1 > 1048576) {
            out += '#REF!';
          } else {
            out += `${colDollar}${colIndexToLetter(nextCol)}${rowDollar}${nextRow1}`;
          }
          i += fullRef.length;
          continue;
        }
      }
    }

    out += ch;
    i++;
  }

  return out;
}

// ============================================================================
// 7. Range Screenshot SVG/Data-URL Renderer & Snapshot JSON Exchange Helpers
// ============================================================================

export interface IRangeScreenshotOptions {
  includeHeaders?: boolean;
}

function encodeUtf8Base64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  let out = '';
  for (let i = 0; i < bytes.length; i += 3) {
    const b0 = bytes[i];
    const b1 = i + 1 < bytes.length ? bytes[i + 1] : 0;
    const b2 = i + 2 < bytes.length ? bytes[i + 2] : 0;
    const triple = (b0 << 16) | (b1 << 8) | b2;
    out += alphabet[(triple >> 18) & 0x3f];
    out += alphabet[(triple >> 12) & 0x3f];
    out += i + 1 < bytes.length ? alphabet[(triple >> 6) & 0x3f] : '=';
    out += i + 2 < bytes.length ? alphabet[triple & 0x3f] : '=';
  }
  return out;
}

function decodeUtf8Base64(b64: string): string {
  const clean = b64.replace(/[^A-Za-z0-9+/=]/g, '');
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  const lookup = new Uint8Array(128);
  for (let i = 0; i < alphabet.length; i++) lookup[alphabet.charCodeAt(i)] = i;
  const outBytes: number[] = [];
  for (let i = 0; i < clean.length; i += 4) {
    const c0 = lookup[clean.charCodeAt(i)];
    const c1 = lookup[clean.charCodeAt(i + 1)];
    const c2 = clean[i + 2] === '=' ? 0 : lookup[clean.charCodeAt(i + 2)];
    const c3 = clean[i + 3] === '=' ? 0 : lookup[clean.charCodeAt(i + 3)];
    const triple = (c0 << 18) | (c1 << 12) | (c2 << 6) | c3;
    outBytes.push((triple >> 16) & 0xff);
    if (clean[i + 2] !== '=') outBytes.push((triple >> 8) & 0xff);
    if (clean[i + 3] !== '=') outBytes.push(triple & 0xff);
  }
  return new TextDecoder().decode(new Uint8Array(outBytes));
}

function escapeXmlText(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function renderRangeScreenshotDataUrl(
  sheetData: Partial<IWorksheetData> | undefined,
  range: IRange | undefined,
  styles?: Record<string, Partial<IStyleData>>,
  options?: IRangeScreenshotOptions
): string | false {
  if (
    !sheetData ||
    !range ||
    !Number.isFinite(range.startRow) ||
    !Number.isFinite(range.endRow) ||
    !Number.isFinite(range.startColumn) ||
    !Number.isFinite(range.endColumn) ||
    range.startRow < 0 ||
    range.startColumn < 0 ||
    range.endRow < range.startRow ||
    range.endColumn < range.startColumn
  ) {
    return false;
  }

  const maxRows = sheetData.rowCount ?? 10000;
  const maxCols = sheetData.columnCount ?? 1000;
  if (range.endRow >= maxRows || range.endColumn >= maxCols) {
    return false;
  }

  const includeHeaders = Boolean(options?.includeHeaders);
  const defaultRowH = sheetData.defaultRowHeight ?? 24;
  const defaultColW = sheetData.defaultColumnWidth ?? 88;
  const rowHeaderW = includeHeaders ? 40 : 0;
  const colHeaderH = includeHeaders ? 24 : 0;

  const colWidths: number[] = [];
  for (let c = range.startColumn; c <= range.endColumn; c++) {
    const cw = sheetData.columnData?.[c]?.hd === 1 ? 0 : (sheetData.columnData?.[c]?.w ?? defaultColW);
    colWidths.push(Math.max(0, cw));
  }
  const rowHeights: number[] = [];
  for (let r = range.startRow; r <= range.endRow; r++) {
    const rh = sheetData.rowData?.[r]?.hd === 1 ? 0 : (sheetData.rowData?.[r]?.h ?? defaultRowH);
    rowHeights.push(Math.max(0, rh));
  }

  const totalW = Math.max(1, rowHeaderW + colWidths.reduce((a, b) => a + b, 0));
  const totalH = Math.max(1, colHeaderH + rowHeights.reduce((a, b) => a + b, 0));

  const parts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" viewBox="0 0 ${totalW} ${totalH}" data-range-screenshot="true" data-include-headers="${includeHeaders}">`,
    `<rect width="${totalW}" height="${totalH}" fill="#FFFFFF"/>`,
  ];

  if (includeHeaders) {
    parts.push(
      `<rect x="0" y="0" width="${rowHeaderW}" height="${colHeaderH}" fill="#F3F4F6" stroke="#D1D5DB" stroke-width="1"/>`
    );
    let cx = rowHeaderW;
    for (let i = 0; i < colWidths.length; i++) {
      const w = colWidths[i];
      if (w > 0) {
        const label = colIndexToLetter(range.startColumn + i);
        parts.push(
          `<g data-col-header="${label}"><rect x="${cx}" y="0" width="${w}" height="${colHeaderH}" fill="#F3F4F6" stroke="#D1D5DB" stroke-width="1"/><text x="${cx + w / 2}" y="${colHeaderH / 2 + 4}" text-anchor="middle" font-size="11" fill="#374151">${label}</text></g>`
        );
      }
      cx += w;
    }
    let ry = colHeaderH;
    for (let i = 0; i < rowHeights.length; i++) {
      const h = rowHeights[i];
      if (h > 0) {
        const label = String(range.startRow + i + 1);
        parts.push(
          `<g data-row-header="${label}"><rect x="0" y="${ry}" width="${rowHeaderW}" height="${h}" fill="#F3F4F6" stroke="#D1D5DB" stroke-width="1"/><text x="${rowHeaderW / 2}" y="${ry + h / 2 + 4}" text-anchor="middle" font-size="11" fill="#374151">${label}</text></g>`
        );
      }
      ry += h;
    }
  }

  let curY = colHeaderH;
  for (let ri = 0; ri < rowHeights.length; ri++) {
    const h = rowHeights[ri];
    const r = range.startRow + ri;
    if (h > 0) {
      let curX = rowHeaderW;
      for (let ci = 0; ci < colWidths.length; ci++) {
        const w = colWidths[ci];
        const c = range.startColumn + ci;
        if (w > 0) {
          const cell = sheetData.cellData?.[r]?.[c];
          const styleObj: Partial<IStyleData> | undefined =
            typeof cell?.s === 'string'
              ? styles?.[cell.s]
              : (cell?.s as Partial<IStyleData> | undefined);
          const bg = styleObj?.bg?.rgb || '#FFFFFF';
          const fg = styleObj?.cl?.rgb || '#111827';
          const fs = styleObj?.fs || 11;
          const fw = styleObj?.bl ? 'bold' : 'normal';
          const rawVal = cell?.v ?? '';
          const textVal = rawVal === null || rawVal === undefined ? '' : String(rawVal);

          parts.push(
            `<rect x="${curX}" y="${curY}" width="${w}" height="${h}" fill="${escapeXmlText(bg)}" stroke="#E5E7EB" stroke-width="1"/>`
          );
          if (textVal !== '') {
            parts.push(
              `<text x="${curX + 6}" y="${curY + h / 2 + 4}" font-size="${fs}" font-weight="${fw}" fill="${escapeXmlText(fg)}">${escapeXmlText(textVal)}</text>`
            );
          }
        }
        curX += w;
      }
    }
    curY += h;
  }

  parts.push('</svg>');
  const svg = parts.join('');
  return `data:image/svg+xml;base64,${encodeUtf8Base64(svg)}`;
}

export interface ISnapshotBlockJson {
  snapshot: {
    unitMeta: Omit<IWorkbookData, 'sheets'> & { sheetMeta: Record<string, Omit<Partial<IWorksheetData>, 'cellData'>> };
  };
  blocks: Record<string, { id: string; data: string }>;
}

export type ISnapshotBlockJsonResponse = ISnapshotBlockJson;

export function transformWorkbookDataToSnapshotJson(workbookData: IWorkbookData): ISnapshotBlockJson {
  const cloned = Tools.deepClone(workbookData);
  const { sheets = {}, ...restMeta } = cloned;
  const sheetMeta: Record<string, Omit<Partial<IWorksheetData>, 'cellData'>> = {};
  const blocks: Record<string, { id: string; data: string }> = {};

  for (const [sheetId, sh] of Object.entries(sheets)) {
    if (!sh) continue;
    const { cellData = {}, ...sheetHeader } = sh;
    sheetMeta[sheetId] = sheetHeader;
    blocks[sheetId] = {
      id: sheetId,
      data: encodeUtf8Base64(JSON.stringify(cellData)),
    };
  }

  return {
    snapshot: {
      unitMeta: {
        ...restMeta,
        sheetMeta,
      },
    },
    blocks,
  };
}

export function transformSnapshotJsonToWorkbookData(
  json: ISnapshotBlockJsonResponse
): IWorkbookData {
  const unitMeta = Tools.deepClone(json?.snapshot?.unitMeta ?? ({} as any));
  const { sheetMeta = {}, ...workbookRest } = unitMeta;
  const sheets: Record<string, Partial<IWorksheetData>> = {};

  for (const [sheetId, header] of Object.entries(sheetMeta)) {
    let cellData: Record<number, Record<number, ICellData>> = {};
    const block = json?.blocks?.[sheetId];
    if (block?.data) {
      try {
        cellData = JSON.parse(decodeUtf8Base64(block.data));
      } catch {
        cellData = {};
      }
    }
    sheets[sheetId] = {
      ...(header as object),
      id: sheetId,
      cellData,
    };
  }

  return {
    ...workbookRest,
    id: workbookRest.id || 'workbook-restored',
    name: workbookRest.name || 'Workbook',
    appVersion: workbookRest.appVersion || '1.6.3',
    locale: workbookRest.locale,
    styles: workbookRest.styles ?? {},
    sheetOrder: workbookRest.sheetOrder ?? Object.keys(sheets),
    sheets: sheets as IWorkbookData['sheets'],
  };
}

export function exportWorksheetTsv(sheetData: Partial<IWorksheetData>): string {
  const cells = sheetData.cellData ?? {};
  const rowIndices = Object.keys(cells)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  if (rowIndices.length === 0) return '';
  const maxRow = rowIndices[rowIndices.length - 1];
  let maxCol = 0;
  for (const r of rowIndices) {
    for (const ck of Object.keys(cells[r] ?? {}).map(Number)) {
      if (!Number.isNaN(ck)) maxCol = Math.max(maxCol, ck);
    }
  }
  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r++) {
    const rowVals: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const v = cells[r]?.[c]?.v;
      const str = v === undefined || v === null ? '' : String(v).replace(/\t|\r|\n/g, ' ');
      rowVals.push(str);
    }
    lines.push(rowVals.join('\t'));
  }
  return lines.join('\n');
}

export function importTsvToWorkbook(tsv: string, workbookName = 'Imported TSV'): IWorkbookData {
  const lines = tsv.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  if (lines.length > 1 && lines[lines.length - 1] === '') lines.pop();
  const cellData: Record<number, Record<number, ICellData>> = {};
  let maxCols = 1;
  lines.forEach((line, r) => {
    const cols = line.split('\t');
    maxCols = Math.max(maxCols, cols.length);
    cellData[r] = {};
    cols.forEach((raw, c) => {
      if (raw === '') return;
      const num = Number(raw);
      if (!Number.isNaN(num) && raw.trim() !== '') {
        cellData[r][c] = { v: num, t: 2 };
      } else {
        cellData[r][c] = { v: raw, t: 1 };
      }
    });
  });

  return {
    id: 'wb-imported-tsv',
    name: workbookName,
    appVersion: '1.6.3',
    locale: 'zhCN' as any,
    styles: {},
    sheetOrder: ['sheet-1'],
    sheets: {
      'sheet-1': {
        id: 'sheet-1',
        name: 'Sheet1',
        rowCount: Math.max(100, lines.length + 20),
        columnCount: Math.max(20, maxCols + 5),
        cellData,
      } as any,
    },
  };
}

export function triggerBrowserDownload(
  file: File | Blob,
  fileName = 'download',
  ext?: string
): string {
  const cleanExt = ext ? ext.replace(/^\./, '').trim() : '';
  const baseName = fileName.trim() || 'download';
  const finalName =
    cleanExt && !baseName.toLowerCase().endsWith(`.${cleanExt.toLowerCase()}`)
      ? `${baseName}.${cleanExt}`
      : baseName;

  if (
    typeof document !== 'undefined' &&
    typeof URL !== 'undefined' &&
    typeof URL.createObjectURL === 'function'
  ) {
    const url = URL.createObjectURL(file);
    try {
      const anchor = document.createElement('a');
      anchor.href = url;
      anchor.download = finalName;
      anchor.style.display = 'none';
      document.body?.appendChild(anchor);
      anchor.click();
      anchor.remove();
    } finally {
      URL.revokeObjectURL(url);
    }
  }
  return finalName;
}
