import {
  DashStyleType as CoreDashStyleType,
  type Injector,
  ListGlyphType,
  PositionedObjectLayoutType,
  PresetListType,
} from '@univerjs/core';
import { FEnum, FEventName, type FUniver, type IEventBase } from '@univerjs/core/facade';
import type { FShape } from './f-doc-blocks';

export enum DocsChartInsertAnchorKind {
  Selection = 'selection',
  BodyOffset = 'bodyOffset',
  Paragraph = 'paragraph',
  TextRange = 'textRange',
}

export const DocsChartLayoutType = {
  INLINE: PositionedObjectLayoutType.INLINE,
  WRAP_NONE: PositionedObjectLayoutType.WRAP_NONE,
  WRAP_POLYGON: PositionedObjectLayoutType.WRAP_POLYGON,
  WRAP_SQUARE: PositionedObjectLayoutType.WRAP_SQUARE,
  WRAP_THROUGH: PositionedObjectLayoutType.WRAP_THROUGH,
  WRAP_TIGHT: PositionedObjectLayoutType.WRAP_TIGHT,
  WRAP_TOP_AND_BOTTOM: PositionedObjectLayoutType.WRAP_TOP_AND_BOTTOM,
} as const;
export type DocsChartLayoutType =
  (typeof DocsChartLayoutType)[keyof typeof DocsChartLayoutType];

export enum DocsColumnPositionEnum {
  LEFT = 'left',
  RIGHT = 'right',
}

export enum DocsListSelectionMode {
  Item = 'item',
  Level = 'level',
  List = 'list',
}

export enum DocShapeAnchorPosition {
  PARAGRAPH_START = 'paragraphStart',
  PARAGRAPH_END = 'paragraphEnd',
  OFFSET = 'offset',
}

export const DashStyleType = {
  ...CoreDashStyleType,
  DASHED: CoreDashStyleType.DASH,
} as const;
export type DashStyleType = CoreDashStyleType;

export enum DocsTableBorderPreset {
  All = 'all',
  Inner = 'inner',
  Outer = 'outer',
  Top = 'top',
  Bottom = 'bottom',
  Left = 'left',
  Right = 'right',
  None = 'none',
  InnerHorizontal = 'innerHorizontal',
  InnerVertical = 'innerVertical',
}

export enum DocsTableColumnInsertPosition {
  Left = 'left',
  Right = 'right',
}

export enum DocsTableColumnType {
  Text = 'text',
  Number = 'number',
  Date = 'date',
  Checkbox = 'checkbox',
  Dropdown = 'dropdown',
}

export enum DocsTableInsertTablePosition {
  Selection = 'selection',
  DocumentEnd = 'documentEnd',
  Offset = 'offset',
}

export enum DocsTableRowInsertPosition {
  Above = 'above',
  Below = 'below',
}

export enum DocsTableSelectionKind {
  None = 'none',
  Text = 'text',
  Cell = 'cell',
  Range = 'range',
  Row = 'row',
  Column = 'column',
  Table = 'table',
}

export enum DocsTableSortDirection {
  Asc = 'asc',
  Desc = 'desc',
}

// ============================================================================
// Chart Enums (45 ChartTypeString members + 38 Chart* enums)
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

export enum ChartLegendPositionEnum {
  Top = 'top',
  Left = 'left',
  Right = 'right',
  Bottom = 'bottom',
  Hide = 'none',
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

export enum ChartRadarShape {
  Polygon = 'polygon',
  Circle = 'circle',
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

export enum ChartSourceOrientation {
  Auto = 'auto',
  Row = 'rows',
  Column = 'columns',
  Rows = 'rows',
  Columns = 'columns',
  RowsAsSeries = 'rows',
  ColumnsAsSeries = 'columns',
}

export enum ChartSunburstLabelPosition {
  Inside = 'inside',
  Outside = 'outside',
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

export enum ChartTitlePositionEnum {
  Top = 'top',
  Left = 'left',
  Right = 'right',
  Bottom = 'bottom',
  Hide = 'hide',
}

export enum ChartTreemapParentLabelLayout {
  Banner = 'banner',
  Overlapping = 'overlapping',
  None = 'none',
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
// Formula, Shape (189 OOXML preset shapes) & SmartArt Enums
// ============================================================================

export enum FormulaShapeResultStatus {
  EMPTY = 'EMPTY',
  PENDING = 'PENDING',
  SUCCESS = 'SUCCESS',
  ERROR = 'ERROR',
}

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

export enum ShapeFillEnum {
  NoFill = 1,
  SolidFill = 2,
  GradientFill = 3,
  PatternFill = 4,
  PictureFill = 5,
}

export enum ShapeLineTypeEnum {
  NoLine = 1,
  SolidLine = 2,
  GradientLine = 3,
}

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

export enum ShapeGradientTypeEnum {
  Linear = 1,
  Radial = 2,
  Angular = 3,
  Diamond = 4,
}

export enum ShapeImageFillModeEnum {
  Stretch = 1,
  Tile = 2,
}

export enum ShapeImageSourceTypeEnum {
  URL = 'URL',
  UUID = 'UUID',
  BASE64 = 'BASE64',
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
  LeftToRight = 'leftToRight',
  RightToLeft = 'rightToLeft',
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
  Node = 'node',
  Content = 'content',
  Assistant = 'assistant',
}

export enum SmartArtTextFontSizeModeEnum {
  Auto = 'auto',
  Fixed = 'fixed',
  Manual = 'manual',
}

export enum ExchangeDocType {
  TRADITIONAL = 'traditional',
  MODERN = 'modern',
}

export { ListGlyphType, PresetListType };

export interface IFDocsProEnumMixin {
  DocsChartInsertAnchorKind: typeof DocsChartInsertAnchorKind;
  DocsChartLayoutType: typeof DocsChartLayoutType;
  DocsColumnPositionEnum: typeof DocsColumnPositionEnum;
  DocsListSelectionMode: typeof DocsListSelectionMode;
  ListGlyphType: typeof ListGlyphType;
  PresetListType: typeof PresetListType;
  DocShapeAnchorPosition: typeof DocShapeAnchorPosition;
  DashStyleType: typeof DashStyleType;
  DocsTableBorderPreset: typeof DocsTableBorderPreset;
  DocsTableColumnInsertPosition: typeof DocsTableColumnInsertPosition;
  DocsTableColumnType: typeof DocsTableColumnType;
  DocsTableInsertTablePosition: typeof DocsTableInsertTablePosition;
  DocsTableRowInsertPosition: typeof DocsTableRowInsertPosition;
  DocsTableSelectionKind: typeof DocsTableSelectionKind;
  DocsTableSortDirection: typeof DocsTableSortDirection;
  ChartTypeString: typeof ChartTypeString;
  ChartAggregationTarget: typeof ChartAggregationTarget;
  ChartAllSeriesStyleTarget: typeof ChartAllSeriesStyleTarget;
  ChartAppearanceTarget: typeof ChartAppearanceTarget;
  ChartAreaLineStyle: typeof ChartAreaLineStyle;
  ChartAxisName: typeof ChartAxisName;
  ChartAxisPointerTarget: typeof ChartAxisPointerTarget;
  ChartAxisTarget: typeof ChartAxisTarget;
  ChartAxisTickPosition: typeof ChartAxisTickPosition;
  ChartChordFocusMode: typeof ChartChordFocusMode;
  ChartChordLabelPosition: typeof ChartChordLabelPosition;
  ChartChordRibbonColorMode: typeof ChartChordRibbonColorMode;
  ChartGaugeMode: typeof ChartGaugeMode;
  ChartGaugePointerShape: typeof ChartGaugePointerShape;
  ChartInvalidValueType: typeof ChartInvalidValueType;
  ChartLabelAlignEnum: typeof ChartLabelAlignEnum;
  ChartLegendPositionEnum: typeof ChartLegendPositionEnum;
  ChartLinePointShape: typeof ChartLinePointShape;
  ChartMarkLineLabelPosition: typeof ChartMarkLineLabelPosition;
  ChartPieLabelPosition: typeof ChartPieLabelPosition;
  ChartPieSecondaryPlotType: typeof ChartPieSecondaryPlotType;
  ChartRadarShape: typeof ChartRadarShape;
  ChartRelationChartLayoutEnum: typeof ChartRelationChartLayoutEnum;
  ChartSelectModeEnum: typeof ChartSelectModeEnum;
  ChartSemanticAxis: typeof ChartSemanticAxis;
  ChartSeriesAxis: typeof ChartSeriesAxis;
  ChartSeriesClearTarget: typeof ChartSeriesClearTarget;
  ChartSeriesLabelPosition: typeof ChartSeriesLabelPosition;
  ChartSeriesTypeString: typeof ChartSeriesTypeString;
  ChartSourceOrientation: typeof ChartSourceOrientation;
  ChartSunburstLabelPosition: typeof ChartSunburstLabelPosition;
  ChartThemeName: typeof ChartThemeName;
  ChartTitlePositionEnum: typeof ChartTitlePositionEnum;
  ChartTreemapParentLabelLayout: typeof ChartTreemapParentLabelLayout;
  ChartTrendlineType: typeof ChartTrendlineType;
  ChartVisualMapType: typeof ChartVisualMapType;
  ChartWaterfallPointRole: typeof ChartWaterfallPointRole;
  ChartWaterfallStackTypeEnum: typeof ChartWaterfallStackTypeEnum;
  ChartWaterfallStyleTarget: typeof ChartWaterfallStyleTarget;
  ChartWordCloudShapeEnum: typeof ChartWordCloudShapeEnum;
  FormulaShapeResultStatus: typeof FormulaShapeResultStatus;
  ShapeTypeEnum: typeof ShapeTypeEnum;
  ShapeFillEnum: typeof ShapeFillEnum;
  ShapeLineTypeEnum: typeof ShapeLineTypeEnum;
  ShapeArrowSizeEnum: typeof ShapeArrowSizeEnum;
  ShapeArrowTypeEnum: typeof ShapeArrowTypeEnum;
  ShapeGradientTypeEnum: typeof ShapeGradientTypeEnum;
  ShapeImageFillModeEnum: typeof ShapeImageFillModeEnum;
  ShapeImageSourceTypeEnum: typeof ShapeImageSourceTypeEnum;
  ShapeLineCapEnum: typeof ShapeLineCapEnum;
  ShapeLineDashEnum: typeof ShapeLineDashEnum;
  ShapeLineJoinEnum: typeof ShapeLineJoinEnum;
  ShapeOperatorEnum: typeof ShapeOperatorEnum;
  ShapeTextAutoFitType: typeof ShapeTextAutoFitType;
  ShapeTextDirection: typeof ShapeTextDirection;
  ShapeTextWrapType: typeof ShapeTextWrapType;
  SmartArtCategoryEnum: typeof SmartArtCategoryEnum;
  SmartArtDirectionEnum: typeof SmartArtDirectionEnum;
  SmartArtInsertPositionEnum: typeof SmartArtInsertPositionEnum;
  SmartArtNodeRoleEnum: typeof SmartArtNodeRoleEnum;
  SmartArtTextFontSizeModeEnum: typeof SmartArtTextFontSizeModeEnum;
  ExchangeDocType: typeof ExchangeDocType;
}

export class FDocsProEnumMixin extends FEnum implements IFDocsProEnumMixin {
  override get DocsChartInsertAnchorKind(): typeof DocsChartInsertAnchorKind {
    return DocsChartInsertAnchorKind;
  }

  override get DocsChartLayoutType(): typeof DocsChartLayoutType {
    return DocsChartLayoutType;
  }

  override get DocsColumnPositionEnum(): typeof DocsColumnPositionEnum {
    return DocsColumnPositionEnum;
  }

  override get DocsListSelectionMode(): typeof DocsListSelectionMode {
    return DocsListSelectionMode;
  }

  override get ListGlyphType(): typeof ListGlyphType {
    return ListGlyphType;
  }

  override get PresetListType(): typeof PresetListType {
    return PresetListType;
  }

  override get DocShapeAnchorPosition(): typeof DocShapeAnchorPosition {
    return DocShapeAnchorPosition;
  }

  override get DashStyleType(): typeof DashStyleType {
    return DashStyleType;
  }

  override get DocsTableBorderPreset(): typeof DocsTableBorderPreset {
    return DocsTableBorderPreset;
  }

  override get DocsTableColumnInsertPosition(): typeof DocsTableColumnInsertPosition {
    return DocsTableColumnInsertPosition;
  }

  override get DocsTableColumnType(): typeof DocsTableColumnType {
    return DocsTableColumnType;
  }

  override get DocsTableInsertTablePosition(): typeof DocsTableInsertTablePosition {
    return DocsTableInsertTablePosition;
  }

  override get DocsTableRowInsertPosition(): typeof DocsTableRowInsertPosition {
    return DocsTableRowInsertPosition;
  }

  override get DocsTableSelectionKind(): typeof DocsTableSelectionKind {
    return DocsTableSelectionKind;
  }

  override get DocsTableSortDirection(): typeof DocsTableSortDirection {
    return DocsTableSortDirection;
  }

  override get ChartTypeString(): typeof ChartTypeString {
    return ChartTypeString;
  }

  override get ChartAggregationTarget(): typeof ChartAggregationTarget {
    return ChartAggregationTarget;
  }

  override get ChartAllSeriesStyleTarget(): typeof ChartAllSeriesStyleTarget {
    return ChartAllSeriesStyleTarget;
  }

  override get ChartAppearanceTarget(): typeof ChartAppearanceTarget {
    return ChartAppearanceTarget;
  }

  override get ChartAreaLineStyle(): typeof ChartAreaLineStyle {
    return ChartAreaLineStyle;
  }

  override get ChartAxisName(): typeof ChartAxisName {
    return ChartAxisName;
  }

  override get ChartAxisPointerTarget(): typeof ChartAxisPointerTarget {
    return ChartAxisPointerTarget;
  }

  override get ChartAxisTarget(): typeof ChartAxisTarget {
    return ChartAxisTarget;
  }

  override get ChartAxisTickPosition(): typeof ChartAxisTickPosition {
    return ChartAxisTickPosition;
  }

  override get ChartChordFocusMode(): typeof ChartChordFocusMode {
    return ChartChordFocusMode;
  }

  override get ChartChordLabelPosition(): typeof ChartChordLabelPosition {
    return ChartChordLabelPosition;
  }

  override get ChartChordRibbonColorMode(): typeof ChartChordRibbonColorMode {
    return ChartChordRibbonColorMode;
  }

  override get ChartGaugeMode(): typeof ChartGaugeMode {
    return ChartGaugeMode;
  }

  override get ChartGaugePointerShape(): typeof ChartGaugePointerShape {
    return ChartGaugePointerShape;
  }

  override get ChartInvalidValueType(): typeof ChartInvalidValueType {
    return ChartInvalidValueType;
  }

  override get ChartLabelAlignEnum(): typeof ChartLabelAlignEnum {
    return ChartLabelAlignEnum;
  }

  override get ChartLegendPositionEnum(): typeof ChartLegendPositionEnum {
    return ChartLegendPositionEnum;
  }

  override get ChartLinePointShape(): typeof ChartLinePointShape {
    return ChartLinePointShape;
  }

  override get ChartMarkLineLabelPosition(): typeof ChartMarkLineLabelPosition {
    return ChartMarkLineLabelPosition;
  }

  override get ChartPieLabelPosition(): typeof ChartPieLabelPosition {
    return ChartPieLabelPosition;
  }

  override get ChartPieSecondaryPlotType(): typeof ChartPieSecondaryPlotType {
    return ChartPieSecondaryPlotType;
  }

  override get ChartRadarShape(): typeof ChartRadarShape {
    return ChartRadarShape;
  }

  override get ChartRelationChartLayoutEnum(): typeof ChartRelationChartLayoutEnum {
    return ChartRelationChartLayoutEnum;
  }

  override get ChartSelectModeEnum(): typeof ChartSelectModeEnum {
    return ChartSelectModeEnum;
  }

  override get ChartSemanticAxis(): typeof ChartSemanticAxis {
    return ChartSemanticAxis;
  }

  override get ChartSeriesAxis(): typeof ChartSeriesAxis {
    return ChartSeriesAxis;
  }

  override get ChartSeriesClearTarget(): typeof ChartSeriesClearTarget {
    return ChartSeriesClearTarget;
  }

  override get ChartSeriesLabelPosition(): typeof ChartSeriesLabelPosition {
    return ChartSeriesLabelPosition;
  }

  override get ChartSeriesTypeString(): typeof ChartSeriesTypeString {
    return ChartSeriesTypeString;
  }

  override get ChartSourceOrientation(): typeof ChartSourceOrientation {
    return ChartSourceOrientation;
  }

  override get ChartSunburstLabelPosition(): typeof ChartSunburstLabelPosition {
    return ChartSunburstLabelPosition;
  }

  override get ChartThemeName(): typeof ChartThemeName {
    return ChartThemeName;
  }

  override get ChartTitlePositionEnum(): typeof ChartTitlePositionEnum {
    return ChartTitlePositionEnum;
  }

  override get ChartTreemapParentLabelLayout(): typeof ChartTreemapParentLabelLayout {
    return ChartTreemapParentLabelLayout;
  }

  override get ChartTrendlineType(): typeof ChartTrendlineType {
    return ChartTrendlineType;
  }

  override get ChartVisualMapType(): typeof ChartVisualMapType {
    return ChartVisualMapType;
  }

  override get ChartWaterfallPointRole(): typeof ChartWaterfallPointRole {
    return ChartWaterfallPointRole;
  }

  override get ChartWaterfallStackTypeEnum(): typeof ChartWaterfallStackTypeEnum {
    return ChartWaterfallStackTypeEnum;
  }

  override get ChartWaterfallStyleTarget(): typeof ChartWaterfallStyleTarget {
    return ChartWaterfallStyleTarget;
  }

  override get ChartWordCloudShapeEnum(): typeof ChartWordCloudShapeEnum {
    return ChartWordCloudShapeEnum;
  }

  override get FormulaShapeResultStatus(): typeof FormulaShapeResultStatus {
    return FormulaShapeResultStatus;
  }

  override get ShapeTypeEnum(): typeof ShapeTypeEnum {
    return ShapeTypeEnum;
  }

  override get ShapeFillEnum(): typeof ShapeFillEnum {
    return ShapeFillEnum;
  }

  override get ShapeLineTypeEnum(): typeof ShapeLineTypeEnum {
    return ShapeLineTypeEnum;
  }

  override get ShapeArrowSizeEnum(): typeof ShapeArrowSizeEnum {
    return ShapeArrowSizeEnum;
  }

  override get ShapeArrowTypeEnum(): typeof ShapeArrowTypeEnum {
    return ShapeArrowTypeEnum;
  }

  override get ShapeGradientTypeEnum(): typeof ShapeGradientTypeEnum {
    return ShapeGradientTypeEnum;
  }

  override get ShapeImageFillModeEnum(): typeof ShapeImageFillModeEnum {
    return ShapeImageFillModeEnum;
  }

  override get ShapeImageSourceTypeEnum(): typeof ShapeImageSourceTypeEnum {
    return ShapeImageSourceTypeEnum;
  }

  override get ShapeLineCapEnum(): typeof ShapeLineCapEnum {
    return ShapeLineCapEnum;
  }

  override get ShapeLineDashEnum(): typeof ShapeLineDashEnum {
    return ShapeLineDashEnum;
  }

  override get ShapeLineJoinEnum(): typeof ShapeLineJoinEnum {
    return ShapeLineJoinEnum;
  }

  override get ShapeOperatorEnum(): typeof ShapeOperatorEnum {
    return ShapeOperatorEnum;
  }

  override get ShapeTextAutoFitType(): typeof ShapeTextAutoFitType {
    return ShapeTextAutoFitType;
  }

  override get ShapeTextDirection(): typeof ShapeTextDirection {
    return ShapeTextDirection;
  }

  override get ShapeTextWrapType(): typeof ShapeTextWrapType {
    return ShapeTextWrapType;
  }

  override get SmartArtCategoryEnum(): typeof SmartArtCategoryEnum {
    return SmartArtCategoryEnum;
  }

  override get SmartArtDirectionEnum(): typeof SmartArtDirectionEnum {
    return SmartArtDirectionEnum;
  }

  override get SmartArtInsertPositionEnum(): typeof SmartArtInsertPositionEnum {
    return SmartArtInsertPositionEnum;
  }

  override get SmartArtNodeRoleEnum(): typeof SmartArtNodeRoleEnum {
    return SmartArtNodeRoleEnum;
  }

  override get SmartArtTextFontSizeModeEnum(): typeof SmartArtTextFontSizeModeEnum {
    return SmartArtTextFontSizeModeEnum;
  }

  override get ExchangeDocType(): typeof ExchangeDocType {
    return ExchangeDocType;
  }
}

for (const name of Object.getOwnPropertyNames(FDocsProEnumMixin.prototype)) {
  if (name === 'constructor') continue;
  const existing = Object.getOwnPropertyDescriptor(FEnum.prototype, name);
  if (existing && existing.get && !existing.set && existing.configurable) {
    delete (FEnum.prototype as unknown as Record<string, unknown>)[name];
  }
}

FEnum.extend(FDocsProEnumMixin);

const enumSingleton = (FEnum as unknown as { _instance?: Record<string, unknown> })._instance;
if (enumSingleton) {
  for (const name of Object.getOwnPropertyNames(FDocsProEnumMixin.prototype)) {
    if (name !== 'constructor') {
      enumSingleton[name] = (FDocsProEnumMixin.prototype as unknown as Record<string, unknown>)[
        name
      ];
    }
  }
}

export interface IShapeRef {
  unitId: string;
  subUnitId: string;
  shapeId: string;
  hostType?: string;
}

export interface IFormulaShapeResult {
  status: FormulaShapeResultStatus;
  value: unknown;
  displayText: string;
}

/** Event payload emitted after a Formula Shape result actually changes. */
export interface IFormulaShapeResultChangedEventParams extends IEventBase {
  /** Live host-neutral Shape facade. */
  shape: FShape;
  /** Stable host and Shape identity. */
  shapeRef: IShapeRef;
  /** Newly applied result. */
  result: IFormulaShapeResult;
  /** Result visible before this change. */
  previousResult: IFormulaShapeResult;
  unitId?: string;
  subUnitId?: string;
  shapeId?: string;
  formula?: string;
  displayText?: string;
  previousDisplayText?: string;
}

export interface IFShapeFormulaEventNameMixin {
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
}

export interface IShapeFormulaEventParamConfig {
  FormulaShapeResultChanged: IFormulaShapeResultChangedEventParams;
}

export interface IFDocsProEventNameMixin extends IFShapeFormulaEventNameMixin {
  readonly FormulaShapeResultChanged: 'FormulaShapeResultChanged';
}

export class FDocsProEventNameMixin extends FEventName implements IFDocsProEventNameMixin {
  override get FormulaShapeResultChanged(): 'FormulaShapeResultChanged' {
    return 'FormulaShapeResultChanged' as const;
  }
}

export const FShapeFormulaEventNameMixin = FDocsProEventNameMixin;
export type FShapeFormulaEventNameMixin = FDocsProEventNameMixin;

for (const name of Object.getOwnPropertyNames(FDocsProEventNameMixin.prototype)) {
  if (name === 'constructor') continue;
  const existing = Object.getOwnPropertyDescriptor(FEventName.prototype, name);
  if (existing && existing.get && !existing.set && existing.configurable) {
    delete (FEventName.prototype as unknown as Record<string, unknown>)[name];
  }
}

FEventName.extend(FDocsProEventNameMixin);

const eventNameSingleton = (FEventName as unknown as { _instance?: Record<string, unknown> })
  ._instance;
if (eventNameSingleton) {
  for (const name of Object.getOwnPropertyNames(FDocsProEventNameMixin.prototype)) {
    if (name !== 'constructor') {
      eventNameSingleton[name] = (
        FDocsProEventNameMixin.prototype as unknown as Record<string, unknown>
      )[name];
    }
  }
}

const DOCS_FUNIVER_EVENT_TARGETS = new WeakMap<Injector, Set<FUniver>>();

export function registerDocsFacadeInstanceForEvents(injector: Injector, api: FUniver): void {
  let set = DOCS_FUNIVER_EVENT_TARGETS.get(injector);
  if (!set) {
    set = new Set<FUniver>();
    DOCS_FUNIVER_EVENT_TARGETS.set(injector, set);
  }
  set.add(api);
  api.disposeWithMe({
    dispose: () => {
      set?.delete(api);
    },
  });
}

export function fireDocsProEvent<K extends keyof IShapeFormulaEventParamConfig>(
  injector: Injector | undefined,
  eventName: K,
  params: IShapeFormulaEventParamConfig[K]
): boolean {
  if (!injector) return Boolean(params.cancel);
  const targets = DOCS_FUNIVER_EVENT_TARGETS.get(injector);
  if (!targets || targets.size === 0) return Boolean(params.cancel);
  for (const api of targets) {
    api.fireEvent(eventName as any, params as any);
  }
  return Boolean(params.cancel);
}

export function buildDocFormulaShapeResult(
  displayText: string | undefined | null,
  rawValue?: unknown,
  hasError?: boolean
): IFormulaShapeResult {
  const text = String(displayText ?? '');
  if (!text && (rawValue === undefined || rawValue === null || rawValue === '')) {
    return {
      status: FormulaShapeResultStatus.EMPTY,
      value: null,
      displayText: '',
    };
  }
  if (
    hasError ||
    /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|ERROR!|CALC!)/i.test(text.trim())
  ) {
    return {
      status: FormulaShapeResultStatus.ERROR,
      value: rawValue !== undefined ? rawValue : text,
      displayText: text,
    };
  }
  if (rawValue !== undefined) {
    return {
      status: FormulaShapeResultStatus.SUCCESS,
      value: rawValue,
      displayText: text,
    };
  }
  const trimmed = text.trim();
  const parsedNum = Number(trimmed);
  const resolvedValue = trimmed !== '' && !Number.isNaN(parsedNum) ? parsedNum : text;
  return {
    status: FormulaShapeResultStatus.SUCCESS,
    value: resolvedValue,
    displayText: text,
  };
}

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFDocsProEnumMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface FEventName extends IFDocsProEventNameMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface IEventParamConfig extends IShapeFormulaEventParamConfig {}
}
