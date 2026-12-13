import { FEnum } from '@univerjs/core/facade';
import {
  BaseConditionalColorOperator,
  BaseConditionalColorTarget,
  BaseConditionalDateMode,
  BaseEventSource,
  BaseFieldKeyEnum,
  BaseFieldType,
  BaseFilterConjunction,
  BaseFilterOperator,
  BaseHierarchyErrorCode,
  BaseHierarchyInvalidReason,
  BaseRecordLinkRole,
  BaseSortDirection,
  BaseViewType,
  ExchangeBaseExportMode,
  ExchangeBaseFormulaPolicy,
  ExchangeBaseImportMode,
  ExchangeFormat,
} from '@yudaocode/univer-bases';

// ============================================================================
// Shared FormulaShape, Chart (39), Shape (15+), and SmartArt (5) Enums
// ============================================================================

export enum FormulaShapeResultStatus {
  EMPTY = 'EMPTY',
  PENDING = 'PENDING',
  SUCCESS = 'SUCCESS',
  ERROR = 'ERROR',
}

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
  Team = 'team',
  TextCard = 'textCard',
  Timeline = 'timeline',
}

export enum SmartArtDirectionEnum {
  Normal = 'norm',
  Reversed = 'rev',
  LeftToRight = 'ltr',
  RightToLeft = 'rtl',
}

export enum SmartArtInsertPositionEnum {
  Before = 'before',
  After = 'after',
  Child = 'child',
  Above = 'above',
  Below = 'below',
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

export interface IFEnumBasesMixin {
  readonly BaseFieldType: typeof BaseFieldType;
  readonly BaseViewType: typeof BaseViewType;
  readonly BaseFieldKeyEnum: typeof BaseFieldKeyEnum;
  readonly BaseFilterConjunction: typeof BaseFilterConjunction;
  readonly BaseFilterOperator: typeof BaseFilterOperator;
  readonly BaseSortDirection: typeof BaseSortDirection;
  readonly BaseConditionalColorOperator: typeof BaseConditionalColorOperator;
  readonly BaseConditionalColorTarget: typeof BaseConditionalColorTarget;
  readonly BaseConditionalDateMode: typeof BaseConditionalDateMode;
  readonly BaseEventSource: typeof BaseEventSource;
  readonly BaseHierarchyErrorCode: typeof BaseHierarchyErrorCode;
  readonly BaseHierarchyInvalidReason: typeof BaseHierarchyInvalidReason;
  readonly BaseRecordLinkRole: typeof BaseRecordLinkRole;
  readonly ExchangeFormat: typeof ExchangeFormat;
  readonly ExchangeBaseImportMode: typeof ExchangeBaseImportMode;
  readonly ExchangeBaseExportMode: typeof ExchangeBaseExportMode;
  readonly ExchangeBaseFormulaPolicy: typeof ExchangeBaseFormulaPolicy;
}

export class FEnumBasesMixin extends FEnum implements IFEnumBasesMixin {
  override get BaseFieldType(): typeof BaseFieldType {
    return BaseFieldType;
  }

  override get BaseViewType(): typeof BaseViewType {
    return BaseViewType;
  }

  override get BaseFieldKeyEnum(): typeof BaseFieldKeyEnum {
    return BaseFieldKeyEnum;
  }

  override get BaseFilterConjunction(): typeof BaseFilterConjunction {
    return BaseFilterConjunction;
  }

  override get BaseFilterOperator(): typeof BaseFilterOperator {
    return BaseFilterOperator;
  }

  override get BaseSortDirection(): typeof BaseSortDirection {
    return BaseSortDirection;
  }

  override get BaseConditionalColorOperator(): typeof BaseConditionalColorOperator {
    return BaseConditionalColorOperator;
  }

  override get BaseConditionalColorTarget(): typeof BaseConditionalColorTarget {
    return BaseConditionalColorTarget;
  }

  override get BaseConditionalDateMode(): typeof BaseConditionalDateMode {
    return BaseConditionalDateMode;
  }

  override get BaseEventSource(): typeof BaseEventSource {
    return BaseEventSource;
  }

  override get BaseHierarchyErrorCode(): typeof BaseHierarchyErrorCode {
    return BaseHierarchyErrorCode;
  }

  override get BaseHierarchyInvalidReason(): typeof BaseHierarchyInvalidReason {
    return BaseHierarchyInvalidReason;
  }

  override get BaseRecordLinkRole(): typeof BaseRecordLinkRole {
    return BaseRecordLinkRole;
  }

  override get ExchangeFormat(): typeof ExchangeFormat {
    return ExchangeFormat;
  }

  override get ExchangeBaseImportMode(): typeof ExchangeBaseImportMode {
    return ExchangeBaseImportMode;
  }

  override get ExchangeBaseExportMode(): typeof ExchangeBaseExportMode {
    return ExchangeBaseExportMode;
  }

  override get ExchangeBaseFormulaPolicy(): typeof ExchangeBaseFormulaPolicy {
    return ExchangeBaseFormulaPolicy;
  }

  get FormulaShapeResultStatus() {
    return FormulaShapeResultStatus;
  }

  // 39 Shared Chart* Enums
  get ChartAggregationTarget() {
    return ChartAggregationTarget;
  }
  get ChartAllSeriesStyleTarget() {
    return ChartAllSeriesStyleTarget;
  }
  get ChartAppearanceTarget() {
    return ChartAppearanceTarget;
  }
  get ChartAreaLineStyle() {
    return ChartAreaLineStyle;
  }
  get ChartAxisName() {
    return ChartAxisName;
  }
  get ChartAxisPointerTarget() {
    return ChartAxisPointerTarget;
  }
  get ChartAxisTarget() {
    return ChartAxisTarget;
  }
  get ChartAxisTickPosition() {
    return ChartAxisTickPosition;
  }
  get ChartChordFocusMode() {
    return ChartChordFocusMode;
  }
  get ChartChordLabelPosition() {
    return ChartChordLabelPosition;
  }
  get ChartChordRibbonColorMode() {
    return ChartChordRibbonColorMode;
  }
  get ChartGaugeMode() {
    return ChartGaugeMode;
  }
  get ChartGaugePointerShape() {
    return ChartGaugePointerShape;
  }
  get ChartInvalidValueType() {
    return ChartInvalidValueType;
  }
  get ChartLabelAlignEnum() {
    return ChartLabelAlignEnum;
  }
  get ChartLegendPositionEnum() {
    return ChartLegendPositionEnum;
  }
  get ChartLinePointShape() {
    return ChartLinePointShape;
  }
  get ChartMarkLineLabelPosition() {
    return ChartMarkLineLabelPosition;
  }
  get ChartPieLabelPosition() {
    return ChartPieLabelPosition;
  }
  get ChartPieSecondaryPlotType() {
    return ChartPieSecondaryPlotType;
  }
  get ChartRadarShape() {
    return ChartRadarShape;
  }
  get ChartRelationChartLayoutEnum() {
    return ChartRelationChartLayoutEnum;
  }
  get ChartSelectModeEnum() {
    return ChartSelectModeEnum;
  }
  get ChartSemanticAxis() {
    return ChartSemanticAxis;
  }
  get ChartSeriesAxis() {
    return ChartSeriesAxis;
  }
  get ChartSeriesClearTarget() {
    return ChartSeriesClearTarget;
  }
  get ChartSeriesLabelPosition() {
    return ChartSeriesLabelPosition;
  }
  get ChartSeriesTypeString() {
    return ChartSeriesTypeString;
  }
  get ChartSunburstLabelPosition() {
    return ChartSunburstLabelPosition;
  }
  get ChartThemeName() {
    return ChartThemeName;
  }
  get ChartTitlePositionEnum() {
    return ChartTitlePositionEnum;
  }
  get ChartTreemapParentLabelLayout() {
    return ChartTreemapParentLabelLayout;
  }
  get ChartTrendlineType() {
    return ChartTrendlineType;
  }
  get ChartTypeString() {
    return ChartTypeString;
  }
  get ChartVisualMapType() {
    return ChartVisualMapType;
  }
  get ChartWaterfallPointRole() {
    return ChartWaterfallPointRole;
  }
  get ChartWaterfallStackTypeEnum() {
    return ChartWaterfallStackTypeEnum;
  }
  get ChartWaterfallStyleTarget() {
    return ChartWaterfallStyleTarget;
  }
  get ChartWordCloudShapeEnum() {
    return ChartWordCloudShapeEnum;
  }

  // 15+ Shared Shape* Enums
  get ImageFillModeEnum() {
    return ImageFillModeEnum;
  }
  get ShapeImageFillModeEnum() {
    return ShapeImageFillModeEnum;
  }
  get ShapeImageSourceTypeEnum() {
    return ShapeImageSourceTypeEnum;
  }
  get ShapeArrowSizeEnum() {
    return ShapeArrowSizeEnum;
  }
  get ShapeArrowTypeEnum() {
    return ShapeArrowTypeEnum;
  }
  get ShapeFillEnum() {
    return ShapeFillEnum;
  }
  get ShapeGradientTypeEnum() {
    return ShapeGradientTypeEnum;
  }
  get ShapeLineCapEnum() {
    return ShapeLineCapEnum;
  }
  get ShapeLineDashEnum() {
    return ShapeLineDashEnum;
  }
  get ShapeLineJoinEnum() {
    return ShapeLineJoinEnum;
  }
  get ShapeLineTypeEnum() {
    return ShapeLineTypeEnum;
  }
  get ShapeOperatorEnum() {
    return ShapeOperatorEnum;
  }
  get ShapeSketchTypeEnum() {
    return ShapeSketchTypeEnum;
  }
  get ShapeTextAutoFitType() {
    return ShapeTextAutoFitType;
  }
  get ShapeTextDirection() {
    return ShapeTextDirection;
  }
  get ShapeTextWrapType() {
    return ShapeTextWrapType;
  }
  get ShapeTypeEnum() {
    return ShapeTypeEnum;
  }

  // 5 Shared SmartArt* Enums
  get SmartArtCategoryEnum() {
    return SmartArtCategoryEnum;
  }
  get SmartArtDirectionEnum() {
    return SmartArtDirectionEnum;
  }
  get SmartArtInsertPositionEnum() {
    return SmartArtInsertPositionEnum;
  }
  get SmartArtNodeRoleEnum() {
    return SmartArtNodeRoleEnum;
  }
  get SmartArtTextFontSizeModeEnum() {
    return SmartArtTextFontSizeModeEnum;
  }
}

FEnum.extend(FEnumBasesMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FEnum extends IFEnumBasesMixin {}
}
