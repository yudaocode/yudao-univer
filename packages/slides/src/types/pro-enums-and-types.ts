import {
  BooleanNumber,
  generateRandomId,
  HorizontalAlign,
  type IDocumentData,
  type ITextStyle,
  Tools,
  VerticalAlign,
} from '@univerjs/core';
import type {
  ISlideBackground,
  ISlideChartElement,
  ISlideElement,
  ISlideLayout,
  ISlideMaster,
  ISlidePage,
  ISlideShapeElement,
  ISlideSize,
  ISlideSmartArtElement,
  ISlideSmartArtItem,
  ISlideTableCell,
  ISlideTableElement,
  ISlideTheme,
  ISlideTransition,
  ISlideUnitData,
  SlideChartType,
  SlideShapeKind,
  SlideSizePreset,
  SlideSmartArtLayout,
} from './slide-data';

// ============================================================================
// 1. Slides Core Enums & Aliases
// ============================================================================

export enum PageTypeEnum {
  Slide = 'slide',
  Master = 'master',
  Layout = 'layout',
  HandoutMaster = 'handoutMaster',
  NotesMaster = 'notesMaster',
}
export { PageTypeEnum as SlidePageTypeEnum };

export enum PageElementTypeEnum {
  Placeholder = 'placeholder',
  Text = 'text',
  Shape = 'shape',
  Image = 'image',
  Ole = 'ole',
  Chart = 'chart',
  Table = 'table',
  Diagram = 'diagram',
  Media = 'media',
  Group = 'group',
  Connector = 'connector',
}
export { PageElementTypeEnum as SlidePageElementTypeEnum };

export enum PlaceholderTypeEnum {
  Title = 'title',
  CenterTitle = 'centerTitle',
  Subtitle = 'subtitle',
  Body = 'body',
  Text = 'text',
  Object = 'object',
  Picture = 'picture',
  Chart = 'chart',
  Table = 'table',
  Diagram = 'diagram',
  Media = 'media',
  SlideNumber = 'slideNumber',
  Date = 'date',
  Footer = 'footer',
  Header = 'header',
}
export { PlaceholderTypeEnum as SlidePlaceholderTypeEnum };

export enum SlideBackgroundTypeEnum {
  None = 'none',
  Solid = 'solid',
  Gradient = 'gradient',
  Image = 'image',
  Pattern = 'pattern',
}

export enum SlidePageLayoutTypeEnum {
  Blank = 'blank',
  Title = 'title',
  TitleAndBody = 'titleAndBody',
  TitleOnly = 'titleOnly',
  SectionHeader = 'sectionHeader',
  TwoColumns = 'twoColumns',
  Comparison = 'comparison',
  PictureWithCaption = 'pictureWithCaption',
  Custom = 'custom',
}

export enum SlidePageSizePresetEnum {
  Standard4By3 = 'standard4By3',
  WideScreen16By9 = 'wideScreen16By9',
  WideScreen16By10 = 'wideScreen16By10',
  Custom = 'custom',
}

export enum SlidePresentationBackgroundGraphicFitEnum {
  Cover = 'cover',
  Contain = 'contain',
  Stretch = 'stretch',
  Repeat = 'repeat',
}

export type SlidePresentationBackgroundGraphicFitWithoutRepeatEnum = Exclude<
  SlidePresentationBackgroundGraphicFitEnum,
  SlidePresentationBackgroundGraphicFitEnum.Repeat
>;

export enum SlidePresentationBackgroundGraphicsTargetEnum {
  AllMasters = 'allMasters',
  AllMasterPages = 'allMasters',
  ActiveMaster = 'activeMaster',
  MasterPage = 'masterPage',
}

export enum SlideTransitionDirectionEnum {
  Left = 'left',
  Right = 'right',
  Up = 'up',
  Down = 'down',
}

export enum SlideTransitionSpeedEnum {
  Slow = 'slow',
  Medium = 'medium',
  Fast = 'fast',
}

export enum SlideTransitionTypeEnum {
  None = 'none',
  Fade = 'fade',
  Push = 'push',
  Wipe = 'wipe',
  Cut = 'cut',
  Cover = 'cover',
  Uncover = 'uncover',
  Reveal = 'reveal',
  Split = 'split',
  Zoom = 'zoom',
  Morph = 'morph',
}

export enum SlideMediaTypeEnum {
  Audio = 'audio',
  Video = 'video',
}

// ============================================================================
// 2. Slides Table Enums & Types
// ============================================================================

export enum SlideTableBorderDashEnum {
  Solid = 'solid',
  Dash = 'dash',
  Dot = 'dot',
  DashDot = 'dashDot',
  None = 'none',
}

export enum SlideTableBorderPresetEnum {
  All = 'all',
  Inner = 'inner',
  Inside = 'inner',
  Outer = 'outer',
  Outside = 'outer',
  Top = 'top',
  Bottom = 'bottom',
  Left = 'left',
  Right = 'right',
  None = 'none',
  InnerHorizontal = 'innerHorizontal',
  InsideHorizontal = 'innerHorizontal',
  InnerVertical = 'innerVertical',
  InsideVertical = 'innerVertical',
}

export enum SlideTableFillTypeEnum {
  None = 'none',
  Solid = 'solid',
  Gradient = 'gradient',
  Picture = 'picture',
}

export enum SlideTableGradientFillTypeEnum {
  Linear = 'linear',
  Radial = 'radial',
  Angular = 'angular',
  Diamond = 'diamond',
}

export enum SlideTablePictureFillModeEnum {
  Stretch = 'stretch',
  Tile = 'tile',
}

export enum SlideTableTextDirectionEnum {
  Horizontal = 'horizontal',
  Vertical = 'vertical',
  Vertical270 = 'vertical270',
  WordArtVertical = 'wordArtVertical',
}

export enum SlideTableVerticalAlignEnum {
  Top = 'top',
  Middle = 'middle',
  Bottom = 'bottom',
}

// ============================================================================
// 3. Engine Shape & SmartArt Enums & Types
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
  PlaqueTabs = 'plaqueTabs',
  SquareTabs = 'squareTabs',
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
  TextBox = 'textBox',
  CustomShape = 'custom',
}

export enum ShapeFillEnum {
  NoFill = 1,
  None = 1,
  SolidFill = 2,
  Solid = 2,
  GradientFill = 3,
  Gradient = 3,
  PatternFill = 4,
  Pattern = 4,
  PictureFill = 5,
  Image = 5,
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
  None = 1,
  SolidLine = 2,
  Solid = 2,
  GradientLine = 3,
  Gradient = 3,
}

export enum ShapeArrowTypeEnum {
  None = 0,
  Arrow = 1,
  Triangle = 1,
  OpenArrow = 2,
  DiamondArrow = 3,
  StealthArrow = 4,
  OvalArrow = 5,
}

export enum ShapeArrowSizeEnum {
  Small = 1,
  Sm = 1,
  Medium = 2,
  Med = 2,
  Large = 3,
  Lg = 3,
}

export enum ImageFillModeEnum {
  Stretch = 1,
  Tile = 2,
}
export { ImageFillModeEnum as ShapeImageFillModeEnum };

export enum ShapeSketchTypeEnum {
  None = 1,
  Curved = 2,
  Freehand = 3,
  HandDrawn = 4,
}

export enum ShapeOperatorEnum {
  Val = 'val',
  Pin = 'pin',
  AddSub = 'addSub',
  MulDiv = 'mulDiv',
  AddDiv = 'addDiv',
  Abs = 'abs',
  Max = 'max',
  Min = 'min',
  IfElse = 'ifelse',
  Sin = 'sin',
  Cos = 'cos',
  Tan = 'tan',
  Atan2 = 'at2',
  Mod = 'mod',
  Sqrt = 'sqrt',
  Cat2 = 'cat2',
  Sat2 = 'sat2',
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

export enum ShapeTextAutoFitType {
  NoAutoFit = 'noAutoFit',
  NormAutoFit = 'normAutoFit',
  SpAutoFit = 'spAutoFit',
}

export enum ShapeTextWrapType {
  None = 'none',
  Square = 'square',
}

export enum ShapeTextVerticalAlign {
  Top = 'top',
  Middle = 'middle',
  Bottom = 'bottom',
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
}

export enum SmartArtInsertPositionEnum {
  Before = 'before',
  After = 'after',
  Above = 'above',
  Below = 'below',
  Child = 'below',
  Assistant = 'assistant',
}

export enum SmartArtNodeRoleEnum {
  Content = 'content',
  Assistant = 'assistant',
}

export enum SmartArtTextFontSizeModeEnum {
  Auto = 'auto',
  Manual = 'manual',
}

export enum SmartArtPresentationShapeRoleEnum {
  Node = 'node',
  Connector = 'connector',
  Background = 'background',
  Decoration = 'decoration',
  Image = 'image',
  Text = 'text',
}
export { SmartArtPresentationShapeRoleEnum as SmartArtShapeRoleEnum };

export enum SmartArtLayoutPresetEnum {
  Process = 'process',
  Cycle = 'cycle',
  Hierarchy = 'hierarchy',
  List = 'list',
  Pyramid = 'pyramid',
  Matrix = 'matrix',
  Funnel = 'funnel',
  Timeline = 'timeline',
}

export enum SmartArtPresentationTextSourceEnum {
  DataNode = 'dataNode',
  Presentation = 'presentation',
}

export enum FormulaShapeResultStatus {
  EMPTY = 'EMPTY',
  PENDING = 'PENDING',
  SUCCESS = 'SUCCESS',
  ERROR = 'ERROR',
  INVALID_REF = 'INVALID_REF',
  CYCLE = 'CYCLE',
}

// ============================================================================
// 4. Engine Chart & Print Enums
// ============================================================================

export enum ChartTypeString {
  Line3D = 'line3d',
  Column3D = 'column3d',
  ColumnStacked3D = 'columnStacked3d',
  ColumnPercentStacked3D = 'columnPercentStacked3d',
  Bar3D = 'bar3d',
  BarStacked3D = 'barStacked3d',
  BarPercentStacked3D = 'barPercentStacked3d',
  Pie3D = 'pie3d',
  Area3D = 'area3d',
  AreaStacked3D = 'areaStacked3d',
  AreaPercentStacked3D = 'areaPercentStacked3d',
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

export enum ChartTypeBits {
  Line = 1,
  Column = 2,
  Bar = 4,
  Pie = 8,
  Area = 16,
  Radar = 32,
  Scatter = 64,
  Combination = 128,
  Donut = 256,
  Funnel = 512,
  Bubble = 1024,
  Waterfall = 2048,
  Treemap = 4096,
  Sunburst = 8192,
  Histogram = 16384,
  Boxplot = 32768,
  Sankey = 65536,
  Heatmap = 131072,
  Gauge = 262144,
  Candlestick = 524288,
  WordCloud = 1048576,
}

export enum SlidePrintLayoutType {
  FullPageSlides = 'fullPageSlides',
  Handout = 'handout',
  NotesPages = 'notesPages',
}

export enum SlidePrintHandoutOrder {
  Horizontal = 'horizontal',
  Vertical = 'vertical',
}

export interface ISlidePrintPageRange {
  from: number;
  to: number;
}

export interface ISlidePrintOptions {
  unitId?: string;
  range?: ISlidePrintPageRange[] | string;
  layout?: SlidePrintLayoutType;
  slidesPerPage?: 1 | 2 | 3 | 4 | 6 | 9;
  handoutOrder?: SlidePrintHandoutOrder;
  frameSlides?: boolean;
  showSlideNumber?: boolean;
  paperSize?: 'A4' | 'Letter' | 'Slide';
  direction?: 'portrait' | 'landscape';
  margin?: 'normal' | 'narrow' | 'wide' | 'none' | 'custom';
  marginCustom?: { top?: number; right?: number; bottom?: number; left?: number };
  includeHidden?: boolean;
  includeHiddenSlides?: boolean;
}

// ============================================================================
// 5. Pro Snapshot, Shape, SmartArt, Table & Chart Interfaces
// ============================================================================

export type SlideCustomData = Record<string, unknown> | null;

export interface ISlidePageSize {
  width: number;
  height: number;
  preset?: SlidePageSizePresetEnum;
}

export interface ISlideDrawingTransform {
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rotation?: number;
  scaleX?: number;
  scaleY?: number;
  skewX?: number;
  skewY?: number;
  flipX?: boolean;
  flipY?: boolean;
}

export type IShapeTransform = ISlideDrawingTransform;

export interface ISlideGradientStop {
  color: string;
  position: number;
  alpha?: number;
}

export interface ISlideImageFillRect {
  left?: number;
  top?: number;
  right?: number;
  bottom?: number;
}

export interface ISlideEmptyBackground {
  type: SlideBackgroundTypeEnum.None | 'none';
}

export interface ISlideSolidBackground {
  type: SlideBackgroundTypeEnum.Solid | 'solid';
  color: string;
  alpha?: number;
}

export interface ISlideGradientBackground {
  type: SlideBackgroundTypeEnum.Gradient | 'gradient';
  angle?: number;
  stops?: ISlideGradientStop[];
  gradientFrom?: string;
  gradientTo?: string;
  gradientAngleDeg?: number;
  colorInterpolation?: 'srgb' | 'gamma-corrected';
  gradientPath?: string;
  gradientFillToRect?: ISlideImageFillRect;
  shadeToTitle?: boolean;
}

export interface ISlideImageBackground {
  type: SlideBackgroundTypeEnum.Image | 'image';
  source?: string;
  imageSrc?: string;
  imageOpacity?: number;
  imageSourceType?: string | number;
  fit?: SlidePresentationBackgroundGraphicFitWithoutRepeatEnum;
  srcRect?: ISlideImageFillRect;
  stretchFillRect?: ISlideImageFillRect;
}

export interface ISlidePatternBackground {
  type: SlideBackgroundTypeEnum.Pattern | 'pattern';
  pattern: string;
  foregroundColor?: string;
  backgroundColor?: string;
}

export type ISlideBackgroundData =
  | ISlideEmptyBackground
  | ISlideSolidBackground
  | ISlideGradientBackground
  | ISlideImageBackground
  | ISlidePatternBackground
  | ISlideBackground;

export interface ISlideHeaderFooterSlot {
  enabled?: boolean;
  text?: string;
}

export interface ISlideHeaderFooterDateTimeSlot extends ISlideHeaderFooterSlot {
  mode?: 'auto' | 'fixed';
  format?: string;
}

export interface ISlideHeaderFooterData {
  header?: ISlideHeaderFooterSlot;
  footer?: ISlideHeaderFooterSlot;
  dateTime?: ISlideHeaderFooterDateTimeSlot;
  slideNumber?: ISlideHeaderFooterSlot;
}

export interface ISlidePlaceholderData {
  id: string;
  type: PlaceholderTypeEnum | string;
  index?: number;
  transform?: ISlideDrawingTransform;
  defaultText?: string;
  custom?: SlideCustomData;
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

export interface IShapeGradientStop {
  position: number;
  color: string;
  opacity?: number;
}

export interface IShapeTextRectPadding {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface IShapeTextBoxOptions {
  textDirection?: ShapeTextDirection;
  autoFitType?: ShapeTextAutoFitType;
  textWrap?: ShapeTextWrapType;
  padding?: Partial<IShapeTextRectPadding>;
}

export interface IResolvedShapeTextBoxOptions {
  textDirection: ShapeTextDirection;
  autoFitType: ShapeTextAutoFitType;
  textWrap: ShapeTextWrapType;
  padding: IShapeTextRectPadding;
}

export interface IShapeText {
  isRichText?: boolean;
  isHorizontal?: boolean;
  textDirection?: ShapeTextDirection;
  text?: string;
  color?: string;
  opacity?: number;
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  horizontalAlign?: HorizontalAlign;
  verticalAlign?: VerticalAlign;
  autoFitType?: ShapeTextAutoFitType;
  textWrap?: ShapeTextWrapType;
  dataModel?: {
    doc?: IDocumentData;
    ha?: HorizontalAlign;
    va?: VerticalAlign;
  };
  style?: ITextStyle;
  textBoxOptions?: IShapeTextBoxOptions;
  textFill?: {
    fillType?: ShapeFillEnum;
    color?: string;
    opacity?: number;
    gradientType?: ShapeGradientTypeEnum;
    gradientStops?: IShapeGradientStop[];
    gradientAngle?: number;
    fillImageSource?: string;
    fillImageSourceType?: string | number;
    fillMode?: ImageFillModeEnum;
    imageFillMode?: ImageFillModeEnum;
  };
}

export type IShapeTextData = IShapeText;

export type ShapeOperatorValue = [ShapeOperatorEnum | string, ...Array<string | number>];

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

export interface IShapeAdjustItemResolved {
  name: string;
  min: number;
  max: number;
  value: number;
  currentAdjustValues: Record<string, number>;
}

export interface IPathCommand {
  command: 'M' | 'L' | 'C' | 'Q' | 'A' | 'z';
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

export interface IShapeFormulaBinding {
  formula: string;
  animationEnabled?: boolean;
  numberFormat?: { pattern: string };
  lastValue?: { value?: string | number | boolean | null; formatted?: string };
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
    gradientStops?: IShapeGradientStop[];
    fillImageSource?: string;
    fillImageSourceType?: string | number;
    imageFillMode?: ImageFillModeEnum;
    imageOpacity?: number;
    imageRotateWithShape?: boolean;
  };
  stroke?: IShapeLineStyle;
  adjustValues?: Record<string, number>;
  isCustom?: boolean;
  customGeometry?: IPresetShapeConfig;
  outerShadow?: Record<string, unknown>;
  glow?: Record<string, unknown>;
  shapeText?: IShapeTextData;
  textRectPadding?: IShapeTextRectPadding;
  formulaBinding?: IShapeFormulaBinding;
}

export interface IShapeRelationItem {
  shapeId: string;
  cxnIndex: number;
}

export interface IShapeRelation {
  from?: IShapeRelationItem;
  to?: IShapeRelationItem;
}

export interface IConnectorArrow {
  type: ShapeArrowTypeEnum;
  size?: ShapeArrowSizeEnum;
}

export interface ICxnShapeData extends IBasicShapeData {
  points?: Array<{ x: number; y: number }>;
  relation?: IShapeRelation;
  ln?: IShapeLineStyle & {
    startArrow?: IConnectorArrow;
    endArrow?: IConnectorArrow;
  };
}

export interface ISmartArtDataNode {
  id: string;
  parentId?: string;
  childIds: string[];
  role: SmartArtNodeRoleEnum;
  text: IShapeTextData;
  fontSizeMode?: SmartArtTextFontSizeModeEnum;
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

export interface ISmartArtPresentationShape {
  id: string;
  name?: string;
  role: SmartArtPresentationShapeRoleEnum;
  dataNodeIds: string[];
  transform: ISmartArtTransform;
  shapeData: IBasicShapeData;
}

export interface ISmartArtEditCapabilities {
  maxDepth?: number;
  supportsAddAfter?: boolean;
  supportsAssistant: boolean;
}

export interface ISmartArtData {
  version: 1;
  viewport?: { width: number; height: number };
  layout: {
    id: string;
    category: SmartArtCategoryEnum;
    editCapabilities?: ISmartArtEditCapabilities;
  };
  style: {
    quickStyleId?: string;
    colorStyleId?: string;
  };
  direction: SmartArtDirectionEnum;
  rootNodeIds: string[];
  nodes: Record<string, ISmartArtDataNode>;
  presentationShapeOrder: string[];
  presentationShapes: Record<string, ISmartArtPresentationShape>;
  structureDirty?: boolean;
}

export interface ISmartArtShapeData extends IBasicShapeData {
  shapeType: ShapeTypeEnum.SmartArt;
  smartArt: ISmartArtData;
}

export type IShapeData = IBasicShapeData | ICxnShapeData | ISmartArtShapeData;

export interface IInsertSmartArtNodeOptions {
  targetNodeId: string;
  position: SmartArtInsertPositionEnum;
  node: ISmartArtDataNode;
}

export interface IMoveSmartArtNodeOptions {
  nodeId: string;
  targetNodeId: string;
  position: SmartArtInsertPositionEnum;
}

export interface IShapeCreateInput {
  id?: string;
  shapeType?: ShapeTypeEnum | string;
  transform?: ISlideDrawingTransform;
  name?: string;
  description?: string;
  visible?: boolean;
  selectable?: boolean;
  shapeData?: IShapeData;
  custom?: SlideCustomData;
}

export type IShapeUpdateInput = Partial<IShapeCreateInput>;

export interface IShapeSvgPathGeometryOptions {
  pathData: string;
  width?: number;
  height?: number;
  fill?: 'none' | 'norm' | 'evenodd';
  stroke?: boolean;
}

export interface IShapePoint {
  x: number;
  y: number;
}

export interface IShapeConnectionSite {
  index: number;
  x: number;
  y: number;
  angle: number;
}

export interface IConnectorEndpoint {
  point: IShapePoint;
  binding?: IShapeRelationItem | null;
}

// ============================================================================
// 6. Slide Table Types & Frozen Theme Helpers
// ============================================================================

export interface ISlideTableCellRange {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
  rowSpan?: number;
  colSpan?: number;
}
export type ISlideTableRange = ISlideTableCellRange;
export type ISlideTableRow = { height: number };
export type ISlideTableColumn = { width: number };
export type ISlideTableCellBorder = ISlideTableCellBorders;
export type ISlideTableCellSnapshot = ISlideTableCell & {
  rowSpan?: number;
  colSpan?: number;
  merged?: boolean;
};
export type ISmartArtNode = ISmartArtDataNode;
export type IConnectorPoint = IShapePoint;
export type ICustomShapePath = IShapeSvgPathGeometryOptions;
export interface IShapeAdjustHandle {
  name: string;
  value: number;
  min?: number;
  max?: number;
}
export interface IShapeConnectInfo {
  targetShapeId: string;
  connectionSiteIndex: number;
}
export type IConnectorEndpointInput =
  | { x: number; y: number }
  | { shapeId: string; connectionSiteIndex?: number };
export interface IShapeGradientFill {
  type?: ShapeFillEnum;
  fillType?: ShapeFillEnum;
  gradientType?: ShapeGradientTypeEnum;
  angle?: number;
  stops: Array<{ offset?: number; position?: number; color: string; opacity?: number }>;
}
export interface IShapeImageFill {
  type?: ShapeFillEnum;
  fillType?: ShapeFillEnum;
  imageUrl: string;
  fillMode?: ImageFillModeEnum;
}

export interface ISlideTableBorder {
  color?: string;
  width?: number;
  dash?: SlideTableBorderDashEnum;
}

export interface ISlideTableCellBorders {
  top?: ISlideTableBorder;
  bottom?: ISlideTableBorder;
  left?: ISlideTableBorder;
  right?: ISlideTableBorder;
}

export interface ISlideTableGradientFill {
  type: SlideTableGradientFillTypeEnum;
  angle?: number;
  stops: Array<{ color: string; offset: number; opacity?: number }>;
}

export interface ISlideTablePictureFill {
  source: string;
  mode?: SlideTablePictureFillModeEnum;
}

export interface ISlideTableFill {
  type?: SlideTableFillTypeEnum;
  color?: string;
  alpha?: number;
  gradient?: ISlideTableGradientFill;
  picture?: ISlideTablePictureFill;
}

export interface ISlideTableCellStyle {
  fill?: ISlideTableFill;
  textFill?: ISlideTableFill;
  borders?: ISlideTableCellBorders;
  margins?: { top?: number; right?: number; bottom?: number; left?: number };
  horizontalAlign?: HorizontalAlign;
  verticalAlign?: SlideTableVerticalAlignEnum;
  textDirection?: SlideTableTextDirectionEnum;
  textStyle?: ITextStyle;
}

export interface ISlideTableStyleOptions {
  firstRow?: boolean;
  lastRow?: boolean;
  firstCol?: boolean;
  lastCol?: boolean;
  bandRow?: boolean;
  bandCol?: boolean;
}

export interface ISlideTableFacadeStyle {
  fill?: ISlideTableFill;
  border?: ISlideTableBorder;
  options?: ISlideTableStyleOptions;
  styleId?: string | null;
}

export interface IFrozenSlideTableTheme {
  styleId: string;
  headerBg: string;
  headerTextColor: string;
  bandRowBg: string;
  borderColor: string;
  bodyBg: string;
  bodyTextColor: string;
}

export interface ISlideTableSnapshot {
  id: string;
  name?: string | null;
  description?: string | null;
  rows: number;
  columns: number;
  colWidths: number[];
  rowHeights: number[];
  cells: ISlideTableCell[][];
  styleId?: string | null;
  options?: ISlideTableStyleOptions;
  frozenTheme?: IFrozenSlideTableTheme;
  custom?: SlideCustomData;
}

export interface ISlideTableBuilderInfo {
  unitId: string;
  subUnitId: string;
  elementId: string;
  tableId: string;
  element: Partial<ISlideTableElement> & {
    id?: string;
    tableId?: string;
    transform?: ISlideDrawingTransform;
    placeholder?: ISlidePlaceholderData;
    name?: string;
    description?: string;
    custom?: SlideCustomData;
  };
  table: ISlideTableSnapshot;
}

export interface ICreateSlideTableOptions {
  id?: string;
  name?: string;
  description?: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rowHeight?: number;
  columnWidth?: number;
  styleId?: string;
  options?: ISlideTableStyleOptions;
}

export interface ISlideTableDescription {
  id: string;
  tableId: string;
  name?: string;
  rows: number;
  columns: number;
  headers: string[];
  sampleRows: string[][];
}

export function buildFrozenSlideTableTheme(
  styleId = 'univerPrimaryHeaderBandedRows',
  theme?: ISlideTheme
): IFrozenSlideTableTheme {
  const lower = (styleId || '').toLowerCase();
  let primary = theme?.colors.primary ?? '#1d4ed8';
  let bandRowBg = '#f8fafc';
  if (lower.includes('green')) {
    primary = '#059669';
    bandRowBg = '#ecfdf5';
  } else if (lower.includes('purple')) {
    primary = '#7c3aed';
    bandRowBg = '#f5f3ff';
  } else if (lower.includes('orange')) {
    primary = '#ea580c';
    bandRowBg = '#fff7ed';
  } else if (lower.includes('cyan')) {
    primary = '#0891b2';
    bandRowBg = '#ecfeff';
  } else if (lower.includes('pink')) {
    primary = '#db2777';
    bandRowBg = '#fdf2f8';
  } else if (lower.includes('neutral')) {
    primary = '#334155';
    bandRowBg = '#f1f5f9';
  } else if (lower.includes('blue')) {
    primary = '#2563eb';
    bandRowBg = '#eff6ff';
  }

  const isLight = lower.includes('light') || lower.includes('plaingrid') || lower.includes('softgrid');
  return {
    styleId,
    headerBg: isLight ? bandRowBg : primary,
    headerTextColor: isLight ? '#0f172a' : '#ffffff',
    bandRowBg,
    borderColor: '#cbd5e1',
    bodyBg: '#ffffff',
    bodyTextColor: theme?.colors.text ?? '#0f172a',
  };
}

export function freezeSlideTableTheme<T extends { styleId?: string | null; frozenTheme?: IFrozenSlideTableTheme }>(
  table: T,
  theme?: ISlideTheme
): T & { styleId: string; frozenTheme: IFrozenSlideTableTheme } {
  const styleId = table.styleId || 'univerPrimaryHeaderBandedRows';
  return {
    ...Tools.deepClone(table),
    styleId,
    frozenTheme: buildFrozenSlideTableTheme(styleId, theme),
  };
}

export function hasSlideTableStyleChanged(
  prev?: { styleId?: string | null; options?: ISlideTableStyleOptions } | null,
  next?: { styleId?: string | null; options?: ISlideTableStyleOptions } | null
): boolean {
  if (!prev && !next) return false;
  if (!prev || !next) return true;
  if ((prev.styleId ?? null) !== (next.styleId ?? null)) return true;
  const keys: Array<keyof ISlideTableStyleOptions> = [
    'firstRow',
    'lastRow',
    'firstCol',
    'lastCol',
    'bandRow',
    'bandCol',
  ];
  return keys.some((k) => Boolean(prev.options?.[k]) !== Boolean(next.options?.[k]));
}

// ============================================================================
// 7. Image, Chart, Presentation Background, Permission & ISlideData Types
// ============================================================================

export interface ISlideImageBuilderInfo {
  unitId: string;
  subUnitId: string;
  elementId: string;
  source: string;
  imageSourceType?: string | number;
  transform: ISlideDrawingTransform;
  crop?: { left?: number; top?: number; right?: number; bottom?: number };
  prstGeom?: ShapeTypeEnum | string;
  adjustValues?: Record<string, number>;
  shapeData?: Partial<IBasicShapeData> & Record<string, unknown>;
}

export interface ISlideImageInsertOptions {
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rotation?: number;
}

export interface IChartResourceSnapshot {
  id: string;
  dataSourceId: string;
  chartType: ChartTypeBits | ChartTypeString | number | string;
  context?: {
    header?: { band?: { startOffset?: number; endOffset?: number } };
    chartContext?: {
      categoryIndexes?: number[];
      seriesIndexes?: number[];
      multiLevelCategoryAxis?: boolean;
    };
  };
  title?: string | { text?: string; visible?: boolean };
  subtitle?: string | { text?: string; visible?: boolean };
  legend?: { visible?: boolean; position?: 'top' | 'bottom' | 'left' | 'right' };
  errorBars?: IChartErrorBars[];
  style?: {
    palette?: string[];
    theme?: string;
    fontFamily?: string;
    fontSize?: number;
    backgroundColor?: string;
    borderWidth?: number;
    borderColor?: string;
    autoGradientFill?: boolean;
  };
}

export interface IChartErrorBars {
  seriesIndex: number;
  direction?: 'x' | 'y';
  type?: 'both' | 'plus' | 'minus';
  valueType?: 'percentage' | 'fixed' | 'standardDeviation';
  value?: number;
}

export type ISlideChartDataSource =
  | Array<Array<string | number | boolean | null>>
  | {
      id?: string;
      name?: string;
      values?: Array<Array<string | number | boolean | null>>;
      categories?: string[];
      series?: Array<{ name: string; values: number[]; color?: string }>;
      unit?: { selector: string; type: string };
      part?: { kind: string; sheetName?: string; range?: string; ref?: string };
    };

export interface ISlideChartInfo {
  unitId?: string;
  subUnitId?: string;
  elementId?: string;
  chartId?: string;
  type: ChartTypeString | SlideChartType | string;
  source?: ISlideChartDataSource;
  title?: string | { text?: string; visible?: boolean };
  subtitle?: string | { text?: string; visible?: boolean };
  legend?: { visible?: boolean; position?: 'top' | 'bottom' | 'left' | 'right' };
  palette?: string[];
  theme?: string;
  appearance?: Record<string, unknown>;
  categoryFields?: number[];
  multiLevelCategoryAxis?: boolean;
  valueFields?: number[];
  seriesToCategory?: Record<number, number[]>;
  aggregation?: Record<string, unknown>;
  errorBars?: IChartErrorBars[];
  invalidValueStrategy?: string;
  autoGradientFill?: boolean;
  lineStyle?: Record<string, unknown>;
  doughnutHole?: number;
  transform?: ISlideDrawingTransform;
  placeholder?: ISlidePlaceholderData;
  stroke?: IShapeLineStyle;
  zOrder?: number;
}

export interface ISlidePresentationBackgroundGraphic {
  id?: string;
  source: string;
  imageSourceType?: string | number;
  fit?: SlidePresentationBackgroundGraphicFitEnum;
  opacity?: number;
  x?: number;
  y?: number;
  width?: number;
  height?: number;
}

export interface ISetPresentationBackgroundGraphicsOptions {
  target?: SlidePresentationBackgroundGraphicsTargetEnum;
  masterPageId?: string;
}

export interface ISlideFacadePageLayout {
  pageId: string;
  layoutPageId?: string;
  masterPageId?: string;
  pageSize: ISlidePageSize;
  elementOrder: string[];
  elementBounds: Record<string, { left: number; top: number; width: number; height: number; rotation: number }>;
}

export const SLIDE_MASTER_VIEW_PERMISSION_OBJECT_ID = 'slide:master-view';

export function getSlidePagePermissionObjectId(slideId: string): string {
  return `slide:page:${slideId}`;
}

export function getSlideElementPermissionObjectId(slideId: string, elementId: string): string {
  return `slide:element:${slideId}:${elementId}`;
}

export type SlideUnitPermissionAction = string | number;

export interface IObjectPermissionPolicy {
  edit: 'all' | 'owner' | 'members';
  collaborators?: unknown[];
  strategies?: unknown[];
}

export interface IObjectPermissionChange {
  objectId: string;
  policy: IObjectPermissionPolicy | null;
}

export interface IObjectPermissionBatchResult {
  succeeded: string[];
  failed: Array<{ objectId: string; error: string }>;
  refreshError?: string;
}

export interface ISlideResourceEntry {
  name: string;
  data: string;
}

export interface ISlideMasterPage {
  id: string;
  pageType: PageTypeEnum.Master;
  name: string;
  themeId?: string;
  pageSize?: ISlidePageSize;
  background?: ISlideBackgroundData;
  headerFooter?: ISlideHeaderFooterData;
  showMasterSp?: boolean;
  elementOrder: string[];
  elements: Record<string, Record<string, unknown>>;
  visible?: boolean;
  custom?: SlideCustomData;
}

export interface ISlideLayoutPage {
  id: string;
  pageType: PageTypeEnum.Layout;
  layoutType: SlidePageLayoutTypeEnum;
  masterPageId?: string;
  name: string;
  themeId?: string;
  pageSize?: ISlidePageSize;
  background?: ISlideBackgroundData;
  headerFooter?: ISlideHeaderFooterData;
  showMasterSp?: boolean;
  elementOrder: string[];
  elements: Record<string, Record<string, unknown>>;
  visible?: boolean;
  custom?: SlideCustomData;
}

export interface ISlideHandoutMasterPage {
  id: string;
  pageType: PageTypeEnum.HandoutMaster;
  name: string;
  elementOrder: string[];
  elements: Record<string, Record<string, unknown>>;
}

export interface ISlideNotesMasterPage {
  id: string;
  pageType: PageTypeEnum.NotesMaster;
  name: string;
  elementOrder: string[];
  elements: Record<string, Record<string, unknown>>;
}

export interface ISlideThemeData {
  id?: string;
  name?: string;
  colorScheme?: Record<string, string>;
  fontScheme?: { heading?: string; body?: string };
  custom?: SlideCustomData;
}

export interface ISlideAnimationEffect {
  id: string;
  targetElementId: string;
  effectType: string;
  duration: number;
  delay?: number;
  trigger?: 'onClick' | 'afterPrev' | 'withPrev';
  params?: Record<string, unknown>;
}

export interface ISlideAnimationSequence {
  id: string;
  effects: ISlideAnimationEffect[];
}

/**
 * Official Pro presentation snapshot interface (`ISlideData`), compatible bidirectionally with `ISlideUnitData`.
 */
export interface ISlideData {
  id: string;
  name: string;
  rev?: number;
  appVersion?: string;
  locale?: string;
  defaultPageSize?: ISlidePageSize;
  slideSize?: ISlideSize;
  slideOrder: string[];
  slides: Record<string, ISlidePage | Record<string, unknown>>;
  masterPageOrder?: string[];
  masterPages?: Record<string, ISlideMasterPage>;
  layoutPageOrder?: string[];
  layoutPages?: Record<string, ISlideLayoutPage>;
  handoutMasterPageOrder?: string[];
  handoutMasterPages?: Record<string, ISlideHandoutMasterPage>;
  notesMasterPageOrder?: string[];
  notesMasterPages?: Record<string, ISlideNotesMasterPage>;
  activeSlideId?: string;
  transitionRecords?: Record<string, ISlideTransition>;
  slideTransitionRefs?: Record<string, string>;
  theme?: ISlideTheme | ISlideThemeData;
  themes?: Record<string, ISlideThemeData>;
  zoomRatio?: number;
  resources?: ISlideResourceEntry[];
  custom?: SlideCustomData;
  masters?: ISlideMaster[];
  layouts?: ISlideLayout[];
}

// ============================================================================
// 8. SmartArt Helpers (`replaceSmartArtTextContent`, Tree & Presentation Sync)
// ============================================================================

export function replaceSmartArtTextContent(
  prevText: IShapeTextData | undefined,
  nextPlainText: string
): IShapeTextData {
  const plain = String(nextPlainText ?? '');
  const base: IShapeTextData = prevText
    ? Tools.deepClone(prevText)
    : {
        isRichText: false,
        isHorizontal: true,
        text: plain,
      };
  base.text = plain;
  base.isRichText = false;
  if (base.isHorizontal === undefined) {
    base.isHorizontal = true;
  }
  if (base.dataModel?.doc) {
    base.dataModel.doc = plainTextToDocumentData(plain);
  }
  return base;
}

export function plainTextToDocumentData(text: string, textStyle?: ITextStyle): IDocumentData {
  const normalized = String(text ?? '').replace(/\r\n/g, '\n');
  const dataStream = `${normalized}\r\n`;
  return {
    id: `doc-${generateRandomId(6)}`,
    body: {
      dataStream,
      textRuns:
        textStyle && normalized.length > 0
          ? [{ st: 0, ed: normalized.length, ts: Tools.deepClone(textStyle) }]
          : [],
      paragraphs: [{ startIndex: normalized.length, paragraphId: `p-${generateRandomId(4)}` } as never],
      sectionBreaks: [{ startIndex: normalized.length + 1, sectionId: `s-${generateRandomId(4)}` } as never],
    },
    documentStyle: {
      pageSize: { width: 400, height: 200 },
    },
  };
}

export function documentDataToPlainText(doc?: IDocumentData | null): string {
  if (!doc?.body?.dataStream) return '';
  return doc.body.dataStream.replace(/\r\n$/, '').replace(/\r/g, '\n');
}

export interface ISmartArtOfficeArtLayoutItem {
  urn: string;
  shortId: string;
  category: SmartArtCategoryEnum;
  internalLayout: SlideSmartArtLayout;
  groupKey: string;
  groupZh: string;
  groupEn: string;
  labelZh: string;
  labelEn: string;
}

export const SMARTART_OFFICEART_LAYOUT_CATALOG: readonly ISmartArtOfficeArtLayoutItem[] = [
  // 1. List (5)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/vList2',
    shortId: 'vList2',
    category: SmartArtCategoryEnum.List,
    internalLayout: 'list',
    groupKey: 'list',
    groupZh: '列表 (List)',
    groupEn: 'List',
    labelZh: '垂直块列表 (Vertical Block List)',
    labelEn: 'Vertical Block List',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/hList1',
    shortId: 'hList1',
    category: SmartArtCategoryEnum.List,
    internalLayout: 'list',
    groupKey: 'list',
    groupZh: '列表 (List)',
    groupEn: 'List',
    labelZh: '水平项目列表 (Horizontal Bullet List)',
    labelEn: 'Horizontal Bullet List',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/bList2',
    shortId: 'bList2',
    category: SmartArtCategoryEnum.List,
    internalLayout: 'list',
    groupKey: 'list',
    groupZh: '列表 (List)',
    groupEn: 'List',
    labelZh: '分组块列表 (Grouped Block List)',
    labelEn: 'Grouped Block List',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/pList1',
    shortId: 'pList1',
    category: SmartArtCategoryEnum.List,
    internalLayout: 'list',
    groupKey: 'list',
    groupZh: '列表 (List)',
    groupEn: 'List',
    labelZh: '梯形递进列表 (Trapezoid List)',
    labelEn: 'Trapezoid List',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/pictureAccentList',
    shortId: 'pictureAccentList',
    category: SmartArtCategoryEnum.Picture,
    internalLayout: 'list',
    groupKey: 'list',
    groupZh: '列表 (List)',
    groupEn: 'List',
    labelZh: '图片强调列表 (Picture Accent List)',
    labelEn: 'Picture Accent List',
  },
  // 2. Process (6)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/process1',
    shortId: 'process1',
    category: SmartArtCategoryEnum.Process,
    internalLayout: 'process',
    groupKey: 'process',
    groupZh: '流程 (Process)',
    groupEn: 'Process',
    labelZh: '基础块流程 (Basic Process)',
    labelEn: 'Basic Process',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/default',
    shortId: 'default',
    category: SmartArtCategoryEnum.Process,
    internalLayout: 'process',
    groupKey: 'process',
    groupZh: '流程 (Process)',
    groupEn: 'Process',
    labelZh: '燕尾递进流程 (Chevron Process)',
    labelEn: 'Chevron Process',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/accentProcess',
    shortId: 'accentProcess',
    category: SmartArtCategoryEnum.Process,
    internalLayout: 'process',
    groupKey: 'process',
    groupZh: '流程 (Process)',
    groupEn: 'Process',
    labelZh: '强调卡片流程 (Accent Process)',
    labelEn: 'Accent Process',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/stepDownProcess',
    shortId: 'stepDownProcess',
    category: SmartArtCategoryEnum.Process,
    internalLayout: 'process',
    groupKey: 'process',
    groupZh: '流程 (Process)',
    groupEn: 'Process',
    labelZh: '阶梯下行流程 (Step-Down Process)',
    labelEn: 'Step-Down Process',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/alternatingFlow',
    shortId: 'alternatingFlow',
    category: SmartArtCategoryEnum.Process,
    internalLayout: 'process',
    groupKey: 'process',
    groupZh: '流程 (Process)',
    groupEn: 'Process',
    labelZh: '交替流向流程 (Alternating Flow)',
    labelEn: 'Alternating Flow',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/continuousBlockProcess',
    shortId: 'continuousBlockProcess',
    category: SmartArtCategoryEnum.Process,
    internalLayout: 'process',
    groupKey: 'process',
    groupZh: '流程 (Process)',
    groupEn: 'Process',
    labelZh: '连续箭头块流程 (Continuous Block Process)',
    labelEn: 'Continuous Block Process',
  },
  // 3. Cycle (3)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/cycle1',
    shortId: 'cycle1',
    category: SmartArtCategoryEnum.Cycle,
    internalLayout: 'cycle',
    groupKey: 'cycle',
    groupZh: '循环 (Cycle)',
    groupEn: 'Cycle',
    labelZh: '基础闭环循环 (Basic Cycle)',
    labelEn: 'Basic Cycle',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/blockCycle',
    shortId: 'blockCycle',
    category: SmartArtCategoryEnum.Cycle,
    internalLayout: 'cycle',
    groupKey: 'cycle',
    groupZh: '循环 (Cycle)',
    groupEn: 'Cycle',
    labelZh: '区块循环 (Block Cycle)',
    labelEn: 'Block Cycle',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/textCycle',
    shortId: 'textCycle',
    category: SmartArtCategoryEnum.Cycle,
    internalLayout: 'cycle',
    groupKey: 'cycle',
    groupZh: '循环 (Cycle)',
    groupEn: 'Cycle',
    labelZh: '文本箭头循环 (Text Cycle)',
    labelEn: 'Text Cycle',
  },
  // 4. Hierarchy (3)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1',
    shortId: 'orgChart1',
    category: SmartArtCategoryEnum.Hierarchy,
    internalLayout: 'hierarchy',
    groupKey: 'hierarchy',
    groupZh: '层次结构 (Hierarchy)',
    groupEn: 'Hierarchy',
    labelZh: '组织结构图 (Organization Chart)',
    labelEn: 'Organization Chart',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1',
    shortId: 'hierarchy1',
    category: SmartArtCategoryEnum.Hierarchy,
    internalLayout: 'hierarchy',
    groupKey: 'hierarchy',
    groupZh: '层次结构 (Hierarchy)',
    groupEn: 'Hierarchy',
    labelZh: '多级垂直层次 (Vertical Hierarchy)',
    labelEn: 'Vertical Hierarchy',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/horizontalHierarchy',
    shortId: 'horizontalHierarchy',
    category: SmartArtCategoryEnum.Hierarchy,
    internalLayout: 'hierarchy',
    groupKey: 'hierarchy',
    groupZh: '层次结构 (Hierarchy)',
    groupEn: 'Hierarchy',
    labelZh: '水平分支层次 (Horizontal Hierarchy)',
    labelEn: 'Horizontal Hierarchy',
  },
  // 5. Relationship & Funnel (5)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/venn1',
    shortId: 'venn1',
    category: SmartArtCategoryEnum.Relationship,
    internalLayout: 'cycle',
    groupKey: 'relationship',
    groupZh: '关系与漏斗 (Relationship)',
    groupEn: 'Relationship',
    labelZh: '维恩交集图 (Basic Venn)',
    labelEn: 'Basic Venn',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/radial1',
    shortId: 'radial1',
    category: SmartArtCategoryEnum.Relationship,
    internalLayout: 'cycle',
    groupKey: 'relationship',
    groupZh: '关系与漏斗 (Relationship)',
    groupEn: 'Relationship',
    labelZh: '辐射发散图 (Basic Radial)',
    labelEn: 'Basic Radial',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/target1',
    shortId: 'target1',
    category: SmartArtCategoryEnum.Relationship,
    internalLayout: 'cycle',
    groupKey: 'relationship',
    groupZh: '关系与漏斗 (Relationship)',
    groupEn: 'Relationship',
    labelZh: '同心靶心图 (Nested Target)',
    labelEn: 'Nested Target',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/funnel1',
    shortId: 'funnel1',
    category: SmartArtCategoryEnum.Relationship,
    internalLayout: 'funnel',
    groupKey: 'relationship',
    groupZh: '关系与漏斗 (Relationship)',
    groupEn: 'Relationship',
    labelZh: '转化漏斗图 (Funnel)',
    labelEn: 'Funnel',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/gear1',
    shortId: 'gear1',
    category: SmartArtCategoryEnum.Relationship,
    internalLayout: 'cycle',
    groupKey: 'relationship',
    groupZh: '关系与漏斗 (Relationship)',
    groupEn: 'Relationship',
    labelZh: '咬合齿轮图 (Interlocking Gears)',
    labelEn: 'Interlocking Gears',
  },
  // 6. Matrix (3)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/matrix1',
    shortId: 'matrix1',
    category: SmartArtCategoryEnum.Matrix,
    internalLayout: 'matrix',
    groupKey: 'matrix',
    groupZh: '矩阵 (Matrix)',
    groupEn: 'Matrix',
    labelZh: '基础四象限矩阵 (Basic Matrix)',
    labelEn: 'Basic Matrix',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/gridMatrix',
    shortId: 'gridMatrix',
    category: SmartArtCategoryEnum.Matrix,
    internalLayout: 'matrix',
    groupKey: 'matrix',
    groupZh: '矩阵 (Matrix)',
    groupEn: 'Matrix',
    labelZh: '网格标题矩阵 (Grid Matrix)',
    labelEn: 'Grid Matrix',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/cycleMatrix',
    shortId: 'cycleMatrix',
    category: SmartArtCategoryEnum.Matrix,
    internalLayout: 'matrix',
    groupKey: 'matrix',
    groupZh: '矩阵 (Matrix)',
    groupEn: 'Matrix',
    labelZh: '循环四象限矩阵 (Cycle Matrix)',
    labelEn: 'Cycle Matrix',
  },
  // 7. Pyramid (2)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/pyramid1',
    shortId: 'pyramid1',
    category: SmartArtCategoryEnum.Pyramid,
    internalLayout: 'pyramid',
    groupKey: 'pyramid',
    groupZh: '棱锥图 (Pyramid)',
    groupEn: 'Pyramid',
    labelZh: '基础正金字塔 (Basic Pyramid)',
    labelEn: 'Basic Pyramid',
  },
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/invertedPyramid',
    shortId: 'invertedPyramid',
    category: SmartArtCategoryEnum.Pyramid,
    internalLayout: 'pyramid',
    groupKey: 'pyramid',
    groupZh: '棱锥图 (Pyramid)',
    groupEn: 'Pyramid',
    labelZh: '倒置金字塔 (Inverted Pyramid)',
    labelEn: 'Inverted Pyramid',
  },
  // 8. Timeline (1)
  {
    urn: 'urn:microsoft.com/office/officeart/2005/8/layout/timeline1',
    shortId: 'timeline1',
    category: SmartArtCategoryEnum.Timeline,
    internalLayout: 'timeline',
    groupKey: 'timeline',
    groupZh: '时间轴 (Timeline)',
    groupEn: 'Timeline',
    labelZh: '里程碑时间轴 (Basic Timeline)',
    labelEn: 'Basic Timeline',
  },
] as const;

export function getDefaultSmartArtUrnForLayout(layout: SlideSmartArtLayout | string): string {
  if (typeof layout === 'string' && layout.startsWith('urn:')) {
    return layout;
  }
  const urnMap: Record<SlideSmartArtLayout, string> = {
    process: 'urn:microsoft.com/office/officeart/2005/8/layout/process1',
    cycle: 'urn:microsoft.com/office/officeart/2005/8/layout/cycle1',
    hierarchy: 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1',
    list: 'urn:microsoft.com/office/officeart/2005/8/layout/vList2',
    pyramid: 'urn:microsoft.com/office/officeart/2005/8/layout/pyramid1',
    matrix: 'urn:microsoft.com/office/officeart/2005/8/layout/matrix1',
    funnel: 'urn:microsoft.com/office/officeart/2005/8/layout/funnel1',
    timeline: 'urn:microsoft.com/office/officeart/2005/8/layout/timeline1',
  };
  return urnMap[layout as SlideSmartArtLayout] ?? urnMap.process;
}

export function resolveSmartArtCategoryAndLayout(layoutIdOrUrn: string): {
  category: SmartArtCategoryEnum;
  internalLayout: SlideSmartArtLayout;
} {
  const raw = (layoutIdOrUrn || '').trim();
  const exact = SMARTART_OFFICEART_LAYOUT_CATALOG.find(
    (item) => item.urn.toLowerCase() === raw.toLowerCase() || item.shortId.toLowerCase() === raw.toLowerCase()
  );
  if (exact) {
    return { category: exact.category, internalLayout: exact.internalLayout };
  }
  const lower = raw.toLowerCase();
  if (lower.includes('orgchart') || lower.includes('hier')) {
    return { category: SmartArtCategoryEnum.Hierarchy, internalLayout: 'hierarchy' };
  }
  if (lower.includes('matrix')) {
    return { category: SmartArtCategoryEnum.Matrix, internalLayout: 'matrix' };
  }
  if (lower.includes('funnel')) {
    return { category: SmartArtCategoryEnum.Relationship, internalLayout: 'funnel' };
  }
  if (lower.includes('timeline') || lower.endsWith('/process3')) {
    return { category: SmartArtCategoryEnum.Timeline, internalLayout: 'timeline' };
  }
  if (lower.includes('venn') || lower.includes('radial') || lower.includes('target') || lower.includes('gear')) {
    return { category: SmartArtCategoryEnum.Relationship, internalLayout: 'cycle' };
  }
  if (lower.includes('cycle')) {
    return { category: SmartArtCategoryEnum.Cycle, internalLayout: 'cycle' };
  }
  if (lower.includes('pyramid')) {
    return { category: SmartArtCategoryEnum.Pyramid, internalLayout: 'pyramid' };
  }
  if (lower.includes('picture')) {
    return { category: SmartArtCategoryEnum.Picture, internalLayout: 'list' };
  }
  if (lower.includes('list') || lower.includes('vlist') || lower.includes('hlist') || lower.includes('blist') || lower.includes('plist')) {
    return { category: SmartArtCategoryEnum.List, internalLayout: 'list' };
  }
  return { category: SmartArtCategoryEnum.Process, internalLayout: 'process' };
}

const DEFAULT_SMARTART_PALETTE = [
  '#2563eb',
  '#0ea5e9',
  '#10b981',
  '#f59e0b',
  '#8b5cf6',
  '#ec4899',
  '#0d9488',
  '#ea580c',
];

export function rebuildSmartArtPresentationShapes(
  data: ISmartArtData,
  width = 720,
  height = 240,
  palette: string[] = DEFAULT_SMARTART_PALETTE
): ISmartArtData {
  const next = Tools.deepClone(data);
  const w = Math.max(120, width);
  const h = Math.max(80, height);
  next.viewport = { width: w, height: h };

  const layoutUrn = next.layout?.id || 'urn:microsoft.com/office/officeart/2005/8/layout/process1';
  const lowerUrn = layoutUrn.toLowerCase();
  const { category, internalLayout } = resolveSmartArtCategoryAndLayout(layoutUrn);
  next.layout = {
    ...next.layout,
    id: layoutUrn,
    category,
  };

  const colors = palette.length > 0 ? palette : DEFAULT_SMARTART_PALETTE;
  const isRtl = next.direction === SmartArtDirectionEnum.RightToLeft;

  const validRoots = next.rootNodeIds.filter((id) => Boolean(next.nodes[id]));
  const seenInTree = new Set<string>();
  const markSeen = (id: string) => {
    if (seenInTree.has(id) || !next.nodes[id]) return;
    seenInTree.add(id);
    for (const cid of next.nodes[id].childIds ?? []) markSeen(cid);
  };
  for (const rid of validRoots) markSeen(rid);
  for (const nid of Object.keys(next.nodes)) {
    if (!seenInTree.has(nid)) {
      validRoots.push(nid);
      markSeen(nid);
    }
  }
  const orderedRoots = isRtl ? [...validRoots].reverse() : validRoots;

  const shapes: Record<string, ISmartArtPresentationShape> = {};
  const shapeOrder: string[] = [];
  let nodeCounter = 0;
  let connCounter = 0;

  const pushNodeShape = (
    nid: string,
    left: number,
    top: number,
    sw: number,
    sh: number,
    shapeType: ShapeTypeEnum,
    colorIdx: number,
    fillOpacity = 1
  ) => {
    const node = next.nodes[nid];
    if (!node) return;
    nodeCounter += 1;
    const presId = `pres-${nid}`;
    const fillColor = colors[colorIdx % colors.length];
    if (!shapeOrder.includes(presId)) shapeOrder.push(presId);
    shapes[presId] = {
      id: presId,
      name: `Node ${nodeCounter}`,
      role: SmartArtPresentationShapeRoleEnum.Node,
      dataNodeIds: [nid],
      transform: {
        left: Number(Math.max(0, left).toFixed(2)),
        top: Number(Math.max(0, top).toFixed(2)),
        width: Number(Math.max(18, sw).toFixed(2)),
        height: Number(Math.max(16, sh).toFixed(2)),
        rotation: 0,
      },
      shapeData: {
        shapeType,
        fill: { fillType: ShapeFillEnum.SolidFill, color: fillColor, opacity: fillOpacity },
        stroke: { lineStrokeType: ShapeLineTypeEnum.SolidLine, color: '#ffffff', width: 1.2 },
        shapeText: Tools.deepClone(node.text),
      },
    };
  };

  const pushConnectorShape = (
    dataNodeIds: string[],
    x1: number,
    y1: number,
    x2: number,
    y2: number,
    shapeType: ShapeTypeEnum = ShapeTypeEnum.StraightConnector1,
    color = '#64748b'
  ) => {
    connCounter += 1;
    const cid = `pres-conn-${connCounter}`;
    shapeOrder.push(cid);
    const left = Math.min(x1, x2);
    const top = Math.min(y1, y2);
    const cw = Math.max(2, Math.abs(x2 - x1));
    const ch = Math.max(2, Math.abs(y2 - y1));
    shapes[cid] = {
      id: cid,
      name: `Connector ${connCounter}`,
      role: SmartArtPresentationShapeRoleEnum.Connector,
      dataNodeIds,
      transform: {
        left: Number(left.toFixed(2)),
        top: Number(top.toFixed(2)),
        width: Number(cw.toFixed(2)),
        height: Number(ch.toFixed(2)),
        rotation: 0,
        flipX: x2 < x1,
        flipY: y2 < y1,
      },
      shapeData: {
        shapeType,
        fill: { fillType: ShapeFillEnum.NoFill },
        stroke: { lineStrokeType: ShapeLineTypeEnum.SolidLine, color, width: 1.6 },
      },
    };
  };

  const collectSubtreeFlat = (rootId: string, startDepth = 1): Array<{ id: string; depth: number }> => {
    const out: Array<{ id: string; depth: number }> = [];
    const walk = (nid: string, d: number) => {
      const n = next.nodes[nid];
      if (!n) return;
      for (const cid of n.childIds ?? []) {
        if (next.nodes[cid]) {
          out.push({ id: cid, depth: d });
          walk(cid, d + 1);
        }
      }
    };
    walk(rootId, startDepth);
    return out;
  };

  // 1. Hierarchy layouts (`orgChart1`, `hierarchy1`, `horizontalHierarchy`)
  if (internalLayout === 'hierarchy') {
    const isHorizontal = lowerUrn.includes('horizontal');
    const getMaxDepth = (nid: string, d: number): number => {
      const children = (next.nodes[nid]?.childIds ?? []).filter((cid) => Boolean(next.nodes[cid]));
      if (children.length === 0) return d;
      return Math.max(...children.map((cid) => getMaxDepth(cid, d + 1)));
    };
    const countLeaves = (nid: string): number => {
      const children = (next.nodes[nid]?.childIds ?? []).filter((cid) => Boolean(next.nodes[cid]));
      if (children.length === 0) return 1;
      return children.reduce((sum, cid) => sum + countLeaves(cid), 0);
    };

    const maxDepth = orderedRoots.length > 0 ? Math.max(...orderedRoots.map((r) => getMaxDepth(r, 0))) : 0;
    const totalLeaves = Math.max(1, orderedRoots.reduce((s, r) => s + countLeaves(r), 0));
    const levelCount = maxDepth + 1;
    const pad = 10;

    if (isHorizontal) {
      const colGap = levelCount > 1 ? Math.min(28, (w - pad * 2) * 0.12 / (levelCount - 1)) : 0;
      const colW = Math.max(48, (w - pad * 2 - colGap * (levelCount - 1)) / levelCount);
      const slotH = (h - pad * 2) / totalLeaves;
      const boxH = Math.max(20, Math.min(48, slotH - 6));

      const placeHoriz = (nid: string, depth: number, leafStart: number, colorIdx: number): { cx: number; cy: number; right: number; left: number } => {
        const span = countLeaves(nid);
        const cy = pad + (leafStart + span / 2) * slotH;
        const left = pad + depth * (colW + colGap);
        const top = cy - boxH / 2;
        pushNodeShape(nid, left, top, colW, boxH, ShapeTypeEnum.RoundRect, colorIdx);
        let curLeaf = leafStart;
        const children = (next.nodes[nid]?.childIds ?? []).filter((cid) => Boolean(next.nodes[cid]));
        children.forEach((cid, idx) => {
          const childPos = placeHoriz(cid, depth + 1, curLeaf, colorIdx + idx + 1);
          pushConnectorShape([nid, cid], left + colW, cy, childPos.left, childPos.cy, ShapeTypeEnum.BentConnector3);
          curLeaf += countLeaves(cid);
        });
        return { cx: left + colW / 2, cy, right: left + colW, left };
      };

      let curLeaf = 0;
      orderedRoots.forEach((rid, idx) => {
        placeHoriz(rid, 0, curLeaf, idx);
        curLeaf += countLeaves(rid);
      });
    } else {
      const rowGap = levelCount > 1 ? Math.min(26, (h - pad * 2) * 0.22 / (levelCount - 1)) : 0;
      const boxH = Math.max(22, Math.min(54, (h - pad * 2 - rowGap * (levelCount - 1)) / levelCount));
      const slotW = (w - pad * 2) / totalLeaves;
      const boxW = Math.max(44, Math.min(168, slotW - 8));

      const placeVert = (nid: string, depth: number, leafStart: number, colorIdx: number): { cx: number; top: number; bottom: number } => {
        const span = countLeaves(nid);
        const cx = pad + (leafStart + span / 2) * slotW;
        const left = cx - boxW / 2;
        const top = pad + depth * (boxH + rowGap);
        pushNodeShape(nid, left, top, boxW, boxH, ShapeTypeEnum.RoundRect, colorIdx);
        let curLeaf = leafStart;
        const children = (next.nodes[nid]?.childIds ?? []).filter((cid) => Boolean(next.nodes[cid]));
        children.forEach((cid, idx) => {
          const childPos = placeVert(cid, depth + 1, curLeaf, depth === 0 ? idx + 1 : colorIdx);
          pushConnectorShape([nid, cid], cx, top + boxH, childPos.cx, childPos.top, ShapeTypeEnum.BentConnector3);
          curLeaf += countLeaves(cid);
        });
        return { cx, top, bottom: top + boxH };
      };

      let curLeaf = 0;
      orderedRoots.forEach((rid, idx) => {
        placeVert(rid, 0, curLeaf, idx);
        curLeaf += countLeaves(rid);
      });
    }
  } else if (lowerUrn.includes('venn')) {
    // Venn overlapping circles
    const n = Math.max(1, orderedRoots.length);
    const r = Math.max(28, Math.min(w / (n + 0.8), (h - 24) * 0.44));
    const stepX = n > 1 ? Math.min(r * 1.18, (w - r * 2 - 20) / (n - 1)) : 0;
    const totalW = r * 2 + stepX * (n - 1);
    const startX = (w - totalW) / 2;
    const cy = h * 0.46;
    orderedRoots.forEach((rid, idx) => {
      const left = startX + idx * stepX;
      pushNodeShape(rid, left, cy - r, r * 2, r * 2, ShapeTypeEnum.Ellipse, idx, 0.78);
      const subs = collectSubtreeFlat(rid);
      subs.forEach((sub, sIdx) => {
        pushNodeShape(
          sub.id,
          left + 8 + (sub.depth - 1) * 10,
          Math.min(h - 24, cy + r * 0.45 + sIdx * 22),
          Math.max(40, r * 2 - 16),
          20,
          ShapeTypeEnum.RoundRect,
          idx
        );
      });
    });
  } else if (lowerUrn.includes('radial')) {
    // Central hub + radial satellites
    const cx = w / 2;
    const cy = h / 2;
    const hubId = orderedRoots[0];
    const satellites: string[] = [
      ...orderedRoots.slice(1),
      ...(hubId ? collectSubtreeFlat(hubId).map((s) => s.id) : []),
    ];
    for (const rid of orderedRoots.slice(1)) {
      for (const s of collectSubtreeFlat(rid)) {
        if (!satellites.includes(s.id)) satellites.push(s.id);
      }
    }
    const hubR = Math.max(24, Math.min(w, h) * 0.18);
    if (hubId) {
      pushNodeShape(hubId, cx - hubR, cy - hubR, hubR * 2, hubR * 2, ShapeTypeEnum.Ellipse, 0);
    }
    const orbitR = Math.max(hubR + 28, Math.min(w * 0.36, h * 0.35));
    const satR = Math.max(18, Math.min(36, orbitR * 0.38));
    satellites.forEach((sid, idx) => {
      const ang = -Math.PI / 2 + (idx * Math.PI * 2) / Math.max(1, satellites.length);
      const sx = cx + orbitR * Math.cos(ang);
      const sy = cy + orbitR * Math.sin(ang);
      if (hubId) {
        pushConnectorShape([hubId, sid], cx + hubR * Math.cos(ang), cy + hubR * Math.sin(ang), sx - satR * Math.cos(ang), sy - satR * Math.sin(ang));
      }
      pushNodeShape(sid, sx - satR * 1.25, sy - satR, satR * 2.5, satR * 2, ShapeTypeEnum.Ellipse, idx + 1);
    });
  } else if (lowerUrn.includes('target')) {
    // Nested concentric target rings + side labels
    const allIds: string[] = [];
    orderedRoots.forEach((rid) => {
      allIds.push(rid);
      collectSubtreeFlat(rid).forEach((s) => allIds.push(s.id));
    });
    const n = Math.max(1, allIds.length);
    const maxR = Math.max(30, Math.min(w * 0.28, (h - 20) / 2));
    const cx = Math.max(maxR + 14, w * 0.32);
    const cy = h / 2;
    allIds.forEach((nid, idx) => {
      const r = maxR * ((n - idx) / n);
      pushNodeShape(nid, cx - r, cy - r, r * 2, r * 2, ShapeTypeEnum.Ellipse, idx, 0.88);
      const labelY = 12 + (idx * (h - 24)) / n;
      pushConnectorShape([nid], cx + r * 0.7, cy - r * 0.3, w * 0.62, labelY + 12);
    });
  } else if (lowerUrn.includes('gear')) {
    // Interlocking gears
    const allIds: string[] = [];
    orderedRoots.forEach((rid) => {
      allIds.push(rid);
      collectSubtreeFlat(rid).forEach((s) => allIds.push(s.id));
    });
    const n = Math.max(1, allIds.length);
    const gearD = Math.max(44, Math.min((w - 24) / n, h * 0.56));
    const startX = (w - gearD * n) / 2;
    allIds.forEach((nid, idx) => {
      const gx = startX + idx * gearD;
      const gy = idx % 2 === 0 ? h * 0.16 : h * 0.32;
      pushNodeShape(nid, gx, gy, gearD * 0.94, gearD * 0.94, ShapeTypeEnum.Gear6, idx);
    });
  } else if (internalLayout === 'cycle') {
    // Circular cycle (`cycle1`, `blockCycle`, `textCycle`)
    const cx = w / 2;
    const cy = h / 2;
    const ringR = Math.max(32, Math.min(w, h) * 0.32);
    const nodeW = Math.max(48, Math.min(110, ringR * 0.92));
    const nodeH = Math.max(32, Math.min(58, ringR * 0.62));
    const shapeType = lowerUrn.includes('block') ? ShapeTypeEnum.RoundRect : ShapeTypeEnum.Ellipse;
    const centers: Array<{ x: number; y: number; id: string }> = [];
    orderedRoots.forEach((rid, idx) => {
      const ang = -Math.PI / 2 + (idx * Math.PI * 2) / Math.max(1, orderedRoots.length);
      const nx = cx + ringR * Math.cos(ang);
      const ny = cy + ringR * Math.sin(ang);
      centers.push({ x: nx, y: ny, id: rid });
      pushNodeShape(rid, nx - nodeW / 2, ny - nodeH / 2, nodeW, nodeH, shapeType, idx);
      const subs = collectSubtreeFlat(rid);
      subs.forEach((sub, sIdx) => {
        const subR = ringR + nodeH * 0.72 + sIdx * 22;
        const sx = cx + subR * Math.cos(ang);
        const sy = cy + subR * Math.sin(ang);
        pushNodeShape(sub.id, sx - nodeW * 0.42, sy - 11, nodeW * 0.84, 22, ShapeTypeEnum.RoundRect, idx);
      });
    });
    if (centers.length > 1) {
      for (let i = 0; i < centers.length; i++) {
        const a = centers[i];
        const b = centers[(i + 1) % centers.length];
        pushConnectorShape([a.id, b.id], a.x, a.y, b.x, b.y, ShapeTypeEnum.CurvedConnector3);
      }
    }
  } else if (internalLayout === 'matrix') {
    // Matrix quadrants (`matrix1`, `gridMatrix`, `cycleMatrix`)
    const n = Math.max(1, orderedRoots.length);
    const cols = Math.max(2, Math.ceil(Math.sqrt(n)));
    const rows = Math.max(1, Math.ceil(n / cols));
    const pad = 12;
    const gap = 14;
    const cellW = Math.max(54, (w - pad * 2 - gap * (cols - 1)) / cols);
    const cellH = Math.max(36, (h - pad * 2 - gap * (rows - 1)) / rows);
    const qShape = lowerUrn.includes('cycle') ? ShapeTypeEnum.Round2DiagRect : ShapeTypeEnum.RoundRect;
    orderedRoots.forEach((rid, idx) => {
      const r = Math.floor(idx / cols);
      const c = idx % cols;
      const left = pad + c * (cellW + gap);
      const top = pad + r * (cellH + gap);
      const subs = collectSubtreeFlat(rid);
      const mainH = subs.length > 0 ? Math.max(24, cellH * 0.48) : cellH;
      pushNodeShape(rid, left, top, cellW, mainH, qShape, idx);
      subs.forEach((sub, sIdx) => {
        const subH = Math.max(16, (cellH - mainH - 4) / subs.length - 2);
        pushNodeShape(
          sub.id,
          left + Math.min(20, sub.depth * 8),
          top + mainH + 3 + sIdx * (subH + 2),
          Math.max(32, cellW - Math.min(24, sub.depth * 8) - 4),
          subH,
          ShapeTypeEnum.RoundRect,
          idx
        );
      });
    });
  } else if (internalLayout === 'pyramid' || internalLayout === 'funnel') {
    // Pyramid (`pyramid1`, `invertedPyramid`) & Funnel (`funnel1`)
    const inverted = internalLayout === 'funnel' || lowerUrn.includes('inverted');
    const n = Math.max(1, orderedRoots.length);
    const pad = 10;
    const gap = 4;
    const tierH = Math.max(20, (h - pad * 2 - gap * (n - 1)) / n);
    const hasAnySubs = orderedRoots.some((rid) => collectSubtreeFlat(rid).length > 0);
    const maxW = hasAnySubs ? (w - pad * 2) * 0.62 : w - pad * 2;
    const minW = maxW * 0.3;
    const centerAxisX = hasAnySubs ? pad + maxW / 2 : w / 2;

    orderedRoots.forEach((rid, idx) => {
      const frac = n === 1 ? 1 : inverted ? (n - idx) / n : (idx + 1) / n;
      const tierW = minW + (maxW - minW) * frac;
      const left = centerAxisX - tierW / 2;
      const top = pad + idx * (tierH + gap);
      pushNodeShape(
        rid,
        left,
        top,
        tierW,
        tierH,
        inverted ? ShapeTypeEnum.NonIsoscelesTrapezoid : ShapeTypeEnum.Trapezoid,
        idx
      );
      const subs = collectSubtreeFlat(rid);
      subs.forEach((sub, sIdx) => {
        const subW = Math.max(48, w - (centerAxisX + maxW / 2) - 18 - (sub.depth - 1) * 10);
        const subH = Math.max(16, tierH / Math.max(1, subs.length) - 2);
        const subLeft = centerAxisX + maxW / 2 + 10 + (sub.depth - 1) * 10;
        const subTop = top + sIdx * (subH + 2);
        pushConnectorShape([rid, sub.id], left + tierW, top + tierH / 2, subLeft, subTop + subH / 2);
        pushNodeShape(sub.id, subLeft, subTop, subW, subH, ShapeTypeEnum.RoundRect, idx);
      });
    });
  } else if (internalLayout === 'timeline') {
    // Horizontal timeline spine + alternating milestone cards
    const n = Math.max(1, orderedRoots.length);
    const pad = 16;
    const spineY = h / 2;
    pushConnectorShape(orderedRoots, pad, spineY, w - pad, spineY, ShapeTypeEnum.RightArrow, '#475569');
    const slotW = (w - pad * 2) / n;
    const cardW = Math.max(48, Math.min(150, slotW - 10));
    const cardH = Math.max(28, Math.min(56, h * 0.3));

    orderedRoots.forEach((rid, idx) => {
      const cx = pad + (idx + 0.5) * slotW;
      const above = idx % 2 === 0;
      const cardTop = above ? Math.max(6, spineY - cardH - 18) : Math.min(h - cardH - 6, spineY + 18);
      pushConnectorShape([rid], cx, spineY, cx, above ? cardTop + cardH : cardTop);
      pushNodeShape(rid, cx - cardW / 2, cardTop, cardW, cardH, ShapeTypeEnum.RoundRect, idx);
      const subs = collectSubtreeFlat(rid);
      subs.forEach((sub, sIdx) => {
        const subTop = above
          ? Math.min(h - 22, spineY + 10 + sIdx * 20)
          : Math.max(4, spineY - 26 - sIdx * 20);
        pushNodeShape(
          sub.id,
          cx - cardW * 0.45 + (sub.depth - 1) * 6,
          subTop,
          cardW * 0.9,
          18,
          ShapeTypeEnum.RoundRect,
          idx
        );
      });
    });
  } else if (internalLayout === 'list') {
    // List family (`vList2`, `hList1`, `bList2`, `pList1`, `pictureAccentList`)
    const isHorizontalList = lowerUrn.includes('hlist') || lowerUrn.includes('blist');
    if (isHorizontalList) {
      const n = Math.max(1, orderedRoots.length);
      const pad = 10;
      const gap = 12;
      const colW = Math.max(48, (w - pad * 2 - gap * (n - 1)) / n);
      orderedRoots.forEach((rid, idx) => {
        const left = pad + idx * (colW + gap);
        const subs = collectSubtreeFlat(rid);
        const headerH = subs.length > 0 ? Math.max(28, Math.min(48, (h - 24) * 0.34)) : Math.max(36, h - 24);
        pushNodeShape(rid, left, 10, colW, headerH, ShapeTypeEnum.RoundRect, idx);
        subs.forEach((sub, sIdx) => {
          const availSubH = Math.max(24, h - headerH - 22);
          const subH = Math.max(18, availSubH / subs.length - 4);
          const indent = Math.min(20, (sub.depth - 1) * 8);
          pushNodeShape(
            sub.id,
            left + indent,
            14 + headerH + sIdx * (subH + 4),
            Math.max(32, colW - indent),
            subH,
            ShapeTypeEnum.RoundRect,
            idx
          );
        });
      });
    } else {
      // Vertical indented multi-level list (`vList2`, `pList1`, `pictureAccentList`)
      const flatRows: Array<{ id: string; depth: number; rootIdx: number }> = [];
      orderedRoots.forEach((rid, rIdx) => {
        flatRows.push({ id: rid, depth: 0, rootIdx: rIdx });
        collectSubtreeFlat(rid).forEach((s) => flatRows.push({ id: s.id, depth: s.depth, rootIdx: rIdx }));
      });
      const total = Math.max(1, flatRows.length);
      const pad = 10;
      const gap = 6;
      const rowH = Math.max(18, (h - pad * 2 - gap * (total - 1)) / total);
      const rowShape = lowerUrn.includes('plist') ? ShapeTypeEnum.Parallelogram : ShapeTypeEnum.RoundRect;
      flatRows.forEach((row, idx) => {
        const indent = Math.min(w * 0.35, row.depth * 22);
        const top = pad + idx * (rowH + gap);
        pushNodeShape(row.id, pad + indent, top, Math.max(48, w - pad * 2 - indent), rowH, rowShape, row.rootIdx);
      });
    }
  } else {
    // Process family (`process1`, `default` chevron, `accentProcess`, `stepDownProcess`, `alternatingFlow`, `continuousBlockProcess`)
    const n = Math.max(1, orderedRoots.length);
    const pad = 10;
    const gap = 16;
    const itemW = Math.max(48, (w - pad * 2 - gap * (n - 1)) / n);
    const isChevron = lowerUrn.includes('default') || lowerUrn.includes('chevron') || lowerUrn.includes('continuous');
    const isStepDown = lowerUrn.includes('stepdown');
    const isAlternating = lowerUrn.includes('alternating');
    const nodeShapeType = isChevron ? ShapeTypeEnum.Chevron : ShapeTypeEnum.RoundRect;

    const stepCenters: Array<{ x: number; y: number; right: number; left: number; id: string }> = [];
    orderedRoots.forEach((rid, idx) => {
      const subs = collectSubtreeFlat(rid);
      const left = pad + idx * (itemW + gap);
      let mainH = subs.length > 0 ? Math.max(30, (h - 24) * 0.45) : Math.max(36, h - 24);
      let top = 12;
      if (isStepDown && n > 1) {
        mainH = Math.max(28, Math.min(64, (h - 24) * 0.45));
        top = 10 + (idx * Math.max(0, h - mainH - 20)) / (n - 1);
      } else if (isAlternating && n > 1) {
        mainH = Math.max(28, Math.min(68, (h - 28) * 0.44));
        top = idx % 2 === 0 ? 10 : Math.max(12, h - mainH - 12);
      }
      pushNodeShape(rid, left, top, itemW, mainH, nodeShapeType, idx);
      stepCenters.push({ x: left + itemW / 2, y: top + mainH / 2, right: left + itemW, left, id: rid });

      subs.forEach((sub, sIdx) => {
        const subAvail = Math.max(20, h - (top + mainH) - 12);
        const subH = Math.max(16, subAvail / subs.length - 3);
        const indent = Math.min(18, (sub.depth - 1) * 8);
        const subTop = top + mainH + 4 + sIdx * (subH + 3);
        pushConnectorShape([rid, sub.id], left + 10, top + mainH, left + 10 + indent, subTop + subH / 2);
        pushNodeShape(sub.id, left + indent, subTop, Math.max(32, itemW - indent), subH, ShapeTypeEnum.RoundRect, idx);
      });
    });

    for (let i = 0; i < stepCenters.length - 1; i++) {
      const a = stepCenters[i];
      const b = stepCenters[i + 1];
      pushConnectorShape([a.id, b.id], a.right + 2, a.y, b.left - 2, b.y, ShapeTypeEnum.RightArrow);
    }
  }

  next.presentationShapeOrder = shapeOrder;
  next.presentationShapes = shapes;
  return next;
}

export function createInitialSmartArtData(
  layoutIdOrUrn: string,
  width = 704,
  height = 200,
  labels: string[] = ['Step 1', 'Step 2', 'Step 3']
): ISmartArtData {
  const { category } = resolveSmartArtCategoryAndLayout(layoutIdOrUrn);
  const nodes: Record<string, ISmartArtDataNode> = {};
  const rootNodeIds: string[] = [];
  labels.forEach((label, idx) => {
    const nodeId = `sa-node-${idx + 1}-${generateRandomId(4)}`;
    rootNodeIds.push(nodeId);
    nodes[nodeId] = {
      id: nodeId,
      childIds: [],
      role: SmartArtNodeRoleEnum.Content,
      text: {
        isRichText: false,
        isHorizontal: true,
        text: label,
      },
      fontSizeMode: SmartArtTextFontSizeModeEnum.Auto,
    };
  });

  return rebuildSmartArtPresentationShapes(
    {
      version: 1,
      viewport: { width, height },
      layout: {
        id: layoutIdOrUrn || 'urn:microsoft.com/office/officeart/2005/8/layout/process1',
        category,
        editCapabilities: {
          maxDepth: 5,
          supportsAddAfter: true,
          supportsAssistant: category === SmartArtCategoryEnum.Hierarchy,
        },
      },
      style: {},
      direction: SmartArtDirectionEnum.LeftToRight,
      rootNodeIds,
      nodes,
      presentationShapeOrder: [],
      presentationShapes: {},
    },
    width,
    height
  );
}

export function smartArtDataToItems(data: ISmartArtData): ISlideSmartArtItem[] {
  const buildItem = (nodeId: string): ISlideSmartArtItem | null => {
    const node = data.nodes[nodeId];
    if (!node) return null;
    const rawText = node.text?.text ?? documentDataToPlainText(node.text?.dataModel?.doc) ?? '';
    const lines = rawText.split('\n');
    const children = (node.childIds ?? [])
      .map((cid) => buildItem(cid))
      .filter((c): c is ISlideSmartArtItem => Boolean(c));
    return {
      id: node.id,
      title: lines[0] ?? '',
      ...(lines.length > 1 ? { subtitle: lines.slice(1).join(' ') } : {}),
      ...(children.length > 0 ? { children } : {}),
    };
  };

  const items = data.rootNodeIds
    .map((rid) => buildItem(rid))
    .filter((i): i is ISlideSmartArtItem => Boolean(i));
  return items;
}

export function smartArtItemsToData(
  el: Pick<ISlideSmartArtElement, 'layout' | 'items' | 'width' | 'height'> & {
    layoutId?: string;
    smartArtData?: ISmartArtData;
    direction?: SmartArtDirectionEnum;
    rebuildFromItems?: boolean;
  }
): ISmartArtData {
  if (el.smartArtData && !el.rebuildFromItems) {
    return Tools.deepClone(el.smartArtData);
  }
  const layoutId =
    el.layoutId ||
    el.smartArtData?.layout?.id ||
    getDefaultSmartArtUrnForLayout(el.layout);
  const { category } = resolveSmartArtCategoryAndLayout(layoutId);
  const direction =
    el.direction ?? el.smartArtData?.direction ?? SmartArtDirectionEnum.LeftToRight;
  const nodes: Record<string, ISmartArtDataNode> = {};
  const rootNodeIds: string[] = [];

  const addItem = (item: ISlideSmartArtItem, parentId?: string) => {
    const id = item.id || `sa-node-${generateRandomId(4)}`;
    const childIds: string[] = [];
    for (const child of item.children ?? []) {
      const cid = addItem(child, id);
      childIds.push(cid);
    }
    nodes[id] = {
      id,
      ...(parentId ? { parentId } : {}),
      childIds,
      role: SmartArtNodeRoleEnum.Content,
      text: {
        isRichText: false,
        isHorizontal: true,
        text: item.subtitle ? `${item.title}\n${item.subtitle}` : item.title,
      },
      fontSizeMode: SmartArtTextFontSizeModeEnum.Auto,
    };
    return id;
  };

  for (const item of el.items ?? []) {
    rootNodeIds.push(addItem(item));
  }

  return rebuildSmartArtPresentationShapes(
    {
      version: 1,
      viewport: { width: el.width || 720, height: el.height || 240 },
      layout: {
        id: layoutId,
        category,
        editCapabilities: {
          maxDepth: 5,
          supportsAddAfter: true,
          supportsAssistant: category === SmartArtCategoryEnum.Hierarchy,
        },
      },
      style: el.smartArtData?.style ? Tools.deepClone(el.smartArtData.style) : {},
      direction,
      rootNodeIds,
      nodes,
      presentationShapeOrder: [],
      presentationShapes: {},
    },
    el.width || 720,
    el.height || 240
  );
}

// ============================================================================
// 9. Bidirectional `ISlideData` <-> `ISlideUnitData` Normalizer
// ============================================================================

export function mapChartBitsOrStringToSlideChartType(raw: unknown): SlideChartType {
  if (typeof raw === 'number') {
    if (raw & ChartTypeBits.Bar) return 'bar';
    if (raw & ChartTypeBits.Line) return 'line';
    if (raw & ChartTypeBits.Pie) return 'pie';
    if (raw & ChartTypeBits.Donut) return 'doughnut';
    if (raw & ChartTypeBits.Area) return 'area';
    if (raw & ChartTypeBits.Radar) return 'radar';
    if (raw & ChartTypeBits.Scatter) return 'scatter';
    if (raw & ChartTypeBits.Combination) return 'combo';
    if (raw & ChartTypeBits.Funnel) return 'funnel';
    if (raw & ChartTypeBits.Bubble) return 'bubble';
    if (raw & ChartTypeBits.Waterfall) return 'waterfall';
    if (raw & ChartTypeBits.Treemap) return 'treemap';
    if (raw & ChartTypeBits.Sunburst) return 'sunburst';
    if (raw & ChartTypeBits.Histogram) return 'histogram';
    if (raw & ChartTypeBits.Boxplot) return 'boxplot';
    if (raw & ChartTypeBits.Sankey) return 'sankey';
    if (raw & ChartTypeBits.Heatmap) return 'heatmap';
    if (raw & ChartTypeBits.Gauge) return 'gauge';
    if (raw & ChartTypeBits.Candlestick) return 'candlestick';
    return 'column';
  }
  const s = String(raw ?? 'column');
  const lower = s.toLowerCase();
  if (lower === 'donut' || lower === 'doughnut') return 'doughnut';
  if (lower === 'combination' || lower === 'combo') return 'combo';
  if (lower.startsWith('columnstacked') || lower.startsWith('columnpercent')) return 'columnStacked';
  if (lower === 'column3d') return 'column3d';
  if (lower.startsWith('barstacked') || lower.startsWith('barpercent')) return 'barStacked';
  if (lower === 'bar3d') return 'bar3d';
  if (lower === 'pie3d') return 'pie3d';
  if (lower.startsWith('line')) return 'line';
  if (lower.startsWith('area')) return 'area';
  const directSet = new Set<string>([
    'column',
    'bar',
    'pie',
    'scatter',
    'bubble',
    'radar',
    'funnel',
    'waterfall',
    'treemap',
    'sunburst',
    'histogram',
    'boxplot',
    'sankey',
    'heatmap',
    'gauge',
    'candlestick',
  ]);
  if (directSet.has(s)) return s as SlideChartType;
  return 'column';
}

export function mapSlidePageSizeToInternal(pageSize: Partial<ISlidePageSize>, fallback?: ISlideSize): ISlideSize {
  let widthPt = pageSize.width ?? fallback?.widthPt ?? 960;
  let heightPt = pageSize.height ?? fallback?.heightPt ?? 540;
  let preset: SlideSizePreset = 'custom';

  if (pageSize.preset === SlidePageSizePresetEnum.Standard4By3) {
    preset = '4:3';
    if (pageSize.width === undefined) widthPt = 960;
    if (pageSize.height === undefined) heightPt = 720;
  } else if (pageSize.preset === SlidePageSizePresetEnum.WideScreen16By9) {
    preset = '16:9';
    if (pageSize.width === undefined) widthPt = 960;
    if (pageSize.height === undefined) heightPt = 540;
  } else if (pageSize.preset === SlidePageSizePresetEnum.WideScreen16By10) {
    preset = 'custom';
    if (pageSize.width === undefined) widthPt = 960;
    if (pageSize.height === undefined) heightPt = 600;
  } else if (Math.abs(widthPt / Math.max(1, heightPt) - 16 / 9) < 0.02) {
    preset = widthPt === 960 && heightPt === 540 ? '16:9' : 'custom';
  } else if (Math.abs(widthPt / Math.max(1, heightPt) - 4 / 3) < 0.02) {
    preset = widthPt === 960 && heightPt === 720 ? '4:3' : 'custom';
  }

  return { preset, widthPt, heightPt };
}

export function mapInternalSizeToPageSize(size: ISlideSize): ISlidePageSize {
  let preset = SlidePageSizePresetEnum.Custom;
  if (size.preset === '16:9' || Math.abs(size.widthPt / Math.max(1, size.heightPt) - 16 / 9) < 0.02) {
    preset = SlidePageSizePresetEnum.WideScreen16By9;
  } else if (size.preset === '4:3' || Math.abs(size.widthPt / Math.max(1, size.heightPt) - 4 / 3) < 0.02) {
    preset = SlidePageSizePresetEnum.Standard4By3;
  } else if (Math.abs(size.widthPt / Math.max(1, size.heightPt) - 16 / 10) < 0.02) {
    preset = SlidePageSizePresetEnum.WideScreen16By10;
  }
  return {
    width: size.widthPt,
    height: size.heightPt,
    preset,
  };
}

export function mapPresetToInternalShape(rawShapeType?: ShapeTypeEnum | string): SlideShapeKind {
  return mapShapeTypeEnumToInternalKind(rawShapeType ? String(rawShapeType) : undefined);
}

export function mapInternalShapeToPreset(kind?: SlideShapeKind | string): ShapeTypeEnum {
  if (!kind) return ShapeTypeEnum.Rect;
  const map: Record<string, ShapeTypeEnum> = {
    rect: ShapeTypeEnum.Rect,
    roundRect: ShapeTypeEnum.RoundRect,
    ellipse: ShapeTypeEnum.Ellipse,
    triangle: ShapeTypeEnum.Triangle,
    diamond: ShapeTypeEnum.Diamond,
    parallelogram: ShapeTypeEnum.Parallelogram,
    pentagon: ShapeTypeEnum.Pentagon,
    hexagon: ShapeTypeEnum.Hexagon,
    octagon: ShapeTypeEnum.Octagon,
    star5: ShapeTypeEnum.Star5,
    star: ShapeTypeEnum.Star5,
    rightArrow: ShapeTypeEnum.RightArrow,
    arrowRight: ShapeTypeEnum.RightArrow,
    leftArrow: ShapeTypeEnum.LeftArrow,
    chevron: ShapeTypeEnum.Chevron,
    callout: ShapeTypeEnum.WedgeRectCallout,
    cloud: ShapeTypeEnum.Cloud,
    plus: ShapeTypeEnum.Plus,
    custom: ShapeTypeEnum.CustomShape,
  };
  return map[kind] ?? ShapeTypeEnum.Rect;
}

function mapShapeTypeEnumToInternalKind(rawShapeType?: string): SlideShapeKind {
  if (!rawShapeType) return 'rect';
  const map: Record<string, SlideShapeKind> = {
    rect: 'rect',
    roundRect: 'roundRect',
    round1Rect: 'roundRect',
    round2SameRect: 'roundRect',
    ellipse: 'ellipse',
    triangle: 'triangle',
    rtTriangle: 'triangle',
    diamond: 'diamond',
    parallelogram: 'parallelogram',
    pentagon: 'pentagon',
    homePlate: 'pentagon',
    hexagon: 'hexagon',
    octagon: 'octagon',
    star5: 'star5',
    star4: 'star',
    star6: 'star',
    star8: 'star',
    rightArrow: 'rightArrow',
    arrowRight: 'arrowRight',
    leftArrow: 'leftArrow',
    chevron: 'chevron',
    callout: 'callout',
    wedgeRectCallout: 'callout',
    wedgeRoundRectCallout: 'callout',
    cloud: 'cloud',
    cloudCallout: 'cloud',
    plus: 'plus',
    mathPlus: 'plus',
    custom: 'custom',
  };
  return map[rawShapeType] ?? 'rect';
}

export function normalizeBackgroundInput(bg?: ISlideBackgroundData): ISlideBackground | undefined {
  if (!bg) return undefined;
  const raw = bg as unknown as Record<string, unknown>;
  if (raw.type === 'none') {
    return { type: 'solid', color: 'transparent', ...(raw as object) } as ISlideBackground;
  }
  if (raw.type === 'gradient') {
    const stops = Array.isArray(raw.stops) ? (raw.stops as ISlideGradientStop[]) : undefined;
    return {
      ...(Tools.deepClone(raw) as object),
      type: 'gradient',
      gradientFrom: (raw.gradientFrom as string | undefined) ?? stops?.[0]?.color ?? '#1d4ed8',
      gradientTo:
        (raw.gradientTo as string | undefined) ??
        stops?.[stops.length - 1]?.color ??
        '#ffffff',
      gradientAngleDeg:
        (raw.gradientAngleDeg as number | undefined) ?? (raw.angle as number | undefined) ?? 135,
    };
  }
  if (raw.type === 'image') {
    return {
      ...(Tools.deepClone(raw) as object),
      type: 'image',
      imageSrc: (raw.imageSrc as string | undefined) ?? (raw.source as string | undefined) ?? '',
    };
  }
  if (raw.type === 'pattern') {
    return {
      ...(Tools.deepClone(raw) as object),
      type: 'solid',
      color: (raw.foregroundColor as string | undefined) ?? '#e2e8f0',
    } as ISlideBackground;
  }
  return Tools.deepClone(bg) as ISlideBackground;
}

export function parseSlidePluginResources(resources?: ISlideResourceEntry[]): {
  charts: Record<string, IChartResourceSnapshot>;
  dataSources: Record<string, { id: string; name?: string; values?: unknown[][] }>;
  tables: Record<string, ISlideTableSnapshot>;
} {
  const out = {
    charts: {} as Record<string, IChartResourceSnapshot>,
    dataSources: {} as Record<string, { id: string; name?: string; values?: unknown[][] }>,
    tables: {} as Record<string, ISlideTableSnapshot>,
  };
  if (!Array.isArray(resources)) return out;
  for (const entry of resources) {
    if (!entry?.data) continue;
    try {
      const parsed = JSON.parse(entry.data);
      if (entry.name === 'SLIDE_CHART_PLUGIN' && parsed && typeof parsed === 'object') {
        if (parsed.charts) Object.assign(out.charts, parsed.charts);
        if (parsed.dataSources) Object.assign(out.dataSources, parsed.dataSources);
      } else if (entry.name === 'SLIDE_TABLE_PLUGIN' && parsed && typeof parsed === 'object') {
        if (parsed.tables) Object.assign(out.tables, parsed.tables);
      }
    } catch {
      // Ignore malformed external plugin payloads
    }
  }
  return out;
}

export function normalizeProSlideElement(
  rawEl: Record<string, unknown>,
  parsedResources: ReturnType<typeof parseSlidePluginResources>
): ISlideElement {
  const cloned = Tools.deepClone(rawEl) as Record<string, unknown>;
  const tf = (cloned.transform ?? {}) as ISlideDrawingTransform;
  const x = typeof cloned.x === 'number' ? cloned.x : (tf.left ?? 0);
  const y = typeof cloned.y === 'number' ? cloned.y : (tf.top ?? 0);
  const width = typeof cloned.width === 'number' ? cloned.width : (tf.width ?? 200);
  const height = typeof cloned.height === 'number' ? cloned.height : (tf.height ?? 100);
  const rotation = typeof cloned.rotation === 'number' ? cloned.rotation : (tf.rotation ?? 0);

  cloned.x = x;
  cloned.y = y;
  cloned.width = width;
  cloned.height = height;
  if (rotation !== undefined) cloned.rotation = rotation;
  if (cloned.visible === false) cloned.hidden = true;
  if (cloned.selectable === false) cloned.locked = true;
  if (cloned.description && cloned.altText === undefined) {
    cloned.altText = String(cloned.description);
  }

  const rawType = String(cloned.type ?? 'shape');

  // SmartArt composite shape or diagram element
  const shapeData = cloned.shapeData as (IBasicShapeData & { smartArt?: ISmartArtData }) | undefined;
  if (rawType === 'diagram' || (rawType === 'shape' && shapeData?.shapeType === ShapeTypeEnum.SmartArt && shapeData.smartArt)) {
    const rawSa = shapeData?.smartArt ?? createInitialSmartArtData('urn:microsoft.com/office/officeart/2005/8/layout/process1', width, height);
    const saData = rebuildSmartArtPresentationShapes(rawSa, width, height);
    const { internalLayout } = resolveSmartArtCategoryAndLayout(saData.layout.id);
    return {
      ...(cloned as object),
      id: String(cloned.id || `el-${generateRandomId(6)}`),
      type: 'smartArt',
      x,
      y,
      width,
      height,
      rotation,
      layout: internalLayout,
      smartArtType: internalLayout,
      layoutId: saData.layout.id,
      items: smartArtDataToItems(saData),
      smartArtData: saData,
      presentationShapes: saData.presentationShapes,
      presentationShapeOrder: saData.presentationShapeOrder,
    } as unknown as ISlideSmartArtElement;
  }

  // Pro Shape element (`shapeData`)
  if (rawType === 'shape' && shapeData && cloned.fillColor === undefined) {
    const fill = shapeData.fill;
    let fillColor = 'transparent';
    let gradientFrom: string | undefined;
    let gradientTo: string | undefined;
    if (fill) {
      if (fill.fillType === ShapeFillEnum.NoFill) {
        fillColor = 'none';
      } else if (fill.fillType === ShapeFillEnum.GradientFill && fill.gradientStops?.length) {
        fillColor = fill.gradientStops[0].color || '#2563eb';
        gradientFrom = fill.gradientStops[0].color;
        gradientTo = fill.gradientStops[fill.gradientStops.length - 1].color;
      } else if (fill.color) {
        fillColor = fill.color;
      }
    }
    const stroke = shapeData.stroke;
    const noLine = stroke?.lineStrokeType === ShapeLineTypeEnum.NoLine || stroke?.width === 0;
    const strokeColor = noLine ? 'none' : (stroke?.color ?? 'none');
    const strokeWidth = noLine ? 0 : (stroke?.width ?? 1);
    const st = shapeData.shapeText;
    const plainText = st?.text ?? documentDataToPlainText(st?.dataModel?.doc) ?? (cloned.text as string | undefined);

    return {
      ...(cloned as object),
      id: String(cloned.id || `el-${generateRandomId(6)}`),
      type: 'shape',
      shapeType: mapShapeTypeEnumToInternalKind(String(shapeData.shapeType ?? cloned.shapeType ?? 'rect')),
      x,
      y,
      width,
      height,
      rotation,
      fillColor,
      ...(gradientFrom ? { gradientFrom } : {}),
      ...(gradientTo ? { gradientTo } : {}),
      strokeColor,
      strokeWidth,
      ...(plainText !== undefined ? { text: plainText } : {}),
      textColor: st?.color ?? '#0f172a',
      fontSize: st?.fontSize ?? 14,
      fontWeight: st?.bold ? 'bold' : 'normal',
      textAlign: shapeData.isTextBox ? 'left' : 'center',
      shapeData,
    } as unknown as ISlideShapeElement;
  }

  // Pro Chart element (`chartId` referencing `SLIDE_CHART_PLUGIN` resource)
  if (rawType === 'chart' && cloned.chartId && !Array.isArray(cloned.categories)) {
    const cid = String(cloned.chartId);
    const resChart = parsedResources.charts[cid];
    const ds = resChart ? parsedResources.dataSources[resChart.dataSourceId] : undefined;
    const values = ds?.values ?? [];
    const headerRow = Array.isArray(values[0]) ? values[0] : [];
    const dataRows = values.slice(1).filter(Array.isArray);
    const catIndexes = resChart?.context?.chartContext?.categoryIndexes ?? [0];
    const serIndexes =
      resChart?.context?.chartContext?.seriesIndexes ??
      Array.from({ length: Math.max(0, headerRow.length - 1) }, (_, idx) => idx + 1);
    const categories = dataRows.map((row) =>
      catIndexes.map((ci) => String(row[ci] ?? '')).join(' / ')
    );
    const palette = resChart?.style?.palette;
    const series = serIndexes.map((si, sPos) => ({
      name: String(headerRow[si] ?? `Series ${sPos + 1}`),
      values: dataRows.map((row) => Number(row[si] ?? 0)),
      ...(palette?.[sPos] ? { color: palette[sPos] } : {}),
    }));
    const rawTitle = resChart?.title;
    const titleStr =
      typeof rawTitle === 'string'
        ? rawTitle
        : typeof rawTitle === 'object' && rawTitle
          ? rawTitle.text
          : (cloned.title as string | undefined) ?? ds?.name ?? '';

    return {
      ...(cloned as object),
      id: String(cloned.id || `el-${generateRandomId(6)}`),
      type: 'chart',
      x,
      y,
      width,
      height,
      rotation,
      chartType: mapChartBitsOrStringToSlideChartType(resChart?.chartType ?? cloned.chartType),
      title: titleStr,
      categories: categories.length > 0 ? categories : ['Q1', 'Q2', 'Q3'],
      series: series.length > 0 ? series : [{ name: 'Series 1', values: [10, 20, 30] }],
      ...(palette ? { colors: [...palette] } : {}),
      showLegend: resChart?.legend?.visible ?? true,
      showGrid: true,
    } as unknown as ISlideChartElement;
  }

  // Pro Table element (`tableId` referencing `SLIDE_TABLE_PLUGIN` resource)
  if (rawType === 'table' && cloned.tableId && !Array.isArray(cloned.cells)) {
    const tid = String(cloned.tableId);
    const resTbl = parsedResources.tables[tid];
    const rows = resTbl?.rows ?? 2;
    const cols = resTbl?.columns ?? 2;
    return {
      ...(cloned as object),
      id: String(cloned.id || `el-${generateRandomId(6)}`),
      type: 'table',
      x,
      y,
      width,
      height,
      rotation,
      rows,
      cols,
      colWidths: resTbl?.colWidths ?? Array.from({ length: cols }, () => Math.round(width / cols)),
      rowHeights: resTbl?.rowHeights ?? Array.from({ length: rows }, () => Math.round(height / rows)),
      cells:
        resTbl?.cells ??
        Array.from({ length: rows }, () => Array.from({ length: cols }, () => ({ text: '' }))),
    } as unknown as ISlideTableElement;
  }

  // Pro Image / OLE / Media / Placeholder normalization
  if ((rawType === 'image' || rawType === 'ole') && cloned.src === undefined && typeof cloned.source === 'string') {
    return {
      ...(cloned as object),
      id: String(cloned.id || `el-${generateRandomId(6)}`),
      type: 'image',
      x,
      y,
      width,
      height,
      rotation,
      src: cloned.source,
    } as unknown as ISlideElement;
  }

  if (rawType === 'media') {
    const mediaType = cloned.mediaType === SlideMediaTypeEnum.Audio ? 'audio' : 'video';
    return {
      ...(cloned as object),
      id: String(cloned.id || `el-${generateRandomId(6)}`),
      type: mediaType,
      x,
      y,
      width,
      height,
      rotation,
      src: String(cloned.src ?? cloned.source ?? ''),
    } as unknown as ISlideElement;
  }

  if (rawType === 'placeholder') {
    return {
      ...(cloned as object),
      id: String(cloned.id || `el-${generateRandomId(6)}`),
      type: 'text',
      x,
      y,
      width,
      height,
      rotation,
      text: String(cloned.text ?? (cloned.placeholder as ISlidePlaceholderData | undefined)?.defaultText ?? ''),
    } as unknown as ISlideElement;
  }

  if (rawType === 'text' && cloned.text === undefined && cloned.textData) {
    cloned.text = documentDataToPlainText(cloned.textData as IDocumentData);
  }

  return cloned as unknown as ISlideElement;
}

export function normalizeProSlidePage(
  rawPage: Record<string, unknown>,
  defaultLayoutId: string,
  parsedResources: ReturnType<typeof parseSlidePluginResources>,
  transitionLookup?: {
    transitionRecords?: Record<string, ISlideTransition>;
    slideTransitionRefs?: Record<string, string>;
  }
): ISlidePage {
  const cloned = Tools.deepClone(rawPage) as Record<string, unknown>;
  const id = String(cloned.id || `slide-${generateRandomId(6)}`);
  const resolvedTitle = String(cloned.title ?? cloned.name ?? 'Slide');
  const rawElements = (cloned.elements ?? {}) as Record<string, Record<string, unknown>>;
  const normalizedElements: Record<string, ISlideElement> = {};
  for (const [eid, el] of Object.entries(rawElements)) {
    if (!el) continue;
    normalizedElements[eid] = normalizeProSlideElement({ ...el, id: el.id ?? eid }, parsedResources);
  }
  const elementOrder = Array.isArray(cloned.elementOrder)
    ? (cloned.elementOrder as string[]).filter((eid) => Boolean(normalizedElements[eid]))
    : Object.keys(normalizedElements);

  let animations: ISlidePage['animations'] = [];
  if (Array.isArray(cloned.animations)) {
    const first = cloned.animations[0] as Record<string, unknown> | undefined;
    if (first && Array.isArray(first.effects)) {
      // ISlideAnimationSequence[]
      for (const seq of cloned.animations as ISlideAnimationSequence[]) {
        for (const eff of seq.effects ?? []) {
          animations.push({
            id: eff.id || `anim-${generateRandomId(6)}`,
            elementId: eff.targetElementId,
            category: 'entrance',
            effect: (eff.effectType as ISlidePage['animations'][number]['effect']) || 'fadeIn',
            trigger:
              eff.trigger === 'afterPrev'
                ? 'afterPrevious'
                : eff.trigger === 'withPrev'
                  ? 'withPrevious'
                  : 'onClick',
            durationMs: eff.duration ?? 500,
            delayMs: eff.delay ?? 0,
          });
        }
      }
    } else {
      animations = Tools.deepClone(cloned.animations) as ISlidePage['animations'];
    }
  }

  const refTransitionId = transitionLookup?.slideTransitionRefs?.[id];
  const rawTransition =
    (cloned.transition as (ISlideTransition & { duration?: number; advanceAfterTime?: number }) | undefined) ??
    (refTransitionId ? transitionLookup?.transitionRecords?.[refTransitionId] : undefined);
  let transition: ISlideTransition | undefined;
  if (rawTransition) {
    const rt = rawTransition as ISlideTransition & { duration?: number; advanceAfterTime?: number };
    transition = {
      ...Tools.deepClone(rt),
      durationMs: rt.durationMs ?? rt.duration,
      ...(rt.advanceAfterMs !== undefined || rt.advanceAfterTime !== undefined
        ? { advanceAfterMs: rt.advanceAfterMs ?? rt.advanceAfterTime }
        : {}),
    };
  }

  const hidden =
    typeof cloned.hidden === 'boolean'
      ? cloned.hidden
      : typeof cloned.skipped === 'boolean'
        ? cloned.skipped
        : cloned.visible === false
          ? true
          : undefined;

  return {
    ...(cloned as object),
    id,
    pageType: PageTypeEnum.Slide,
    title: resolvedTitle,
    name: String(cloned.name ?? resolvedTitle),
    layoutId: String(cloned.layoutId ?? cloned.layoutPageId ?? defaultLayoutId),
    ...(hidden !== undefined ? { hidden } : {}),
    ...(cloned.background ? { background: normalizeBackgroundInput(cloned.background as ISlideBackgroundData) } : {}),
    ...(transition ? { transition } : {}),
    animations,
    elementOrder,
    elements: normalizedElements,
  } as ISlidePage;
}

export function applyTextStyleToTableCell(cell: ISlideTableCell, style: ITextStyle): ISlideTableCell {
  const next = { ...cell };
  if (style.fs !== undefined) next.fontSize = style.fs;
  if (style.bl !== undefined) next.bold = style.bl === BooleanNumber.TRUE || Boolean(style.bl);
  if (style.it !== undefined) next.italic = style.it === BooleanNumber.TRUE || Boolean(style.it);
  if (style.ff !== undefined) (next as Record<string, unknown>).fontFamily = style.ff;
  if (style.cl?.rgb) next.color = style.cl.rgb;
  return next;
}

export function snapshotToProSlideData(snapshot: ISlideUnitData): ISlideData {
  const cloned = Tools.deepClone(snapshot);
  const defaultPageSize = cloned.defaultPageSize ?? mapInternalSizeToPageSize(cloned.slideSize);
  const slides: Record<string, ISlidePage> = {};
  const tableSnapshots: Record<string, Record<string, ISlideTableSnapshot>> = {};
  const chartsList: IChartResourceSnapshot[] = [];
  const dataSourcesList: Array<{ id: string; name: string; values: Array<Array<string | number>> }> = [];

  for (const [sid, rawSlide] of Object.entries(cloned.slides ?? {})) {
    if (!rawSlide) continue;
    const pageClone = Tools.deepClone(rawSlide);
    pageClone.pageType = PageTypeEnum.Slide;
    pageClone.name = pageClone.name ?? pageClone.title;
    for (const el of Object.values(pageClone.elements ?? {})) {
      if (!el) continue;
      el.transform = {
        left: el.x,
        top: el.y,
        width: el.width,
        height: el.height,
        rotation: el.rotation ?? 0,
      };
      if (el.type === 'table') {
        const tableId = el.tableId || `tbl-${el.id}`;
        el.tableId = tableId;
        tableSnapshots[sid] = tableSnapshots[sid] ?? {};
        tableSnapshots[sid][tableId] = {
          id: tableId,
          name: el.name,
          rows: el.rows,
          columns: el.cols,
          colWidths: [...el.colWidths],
          rowHeights: [...el.rowHeights],
          cells: el.cells.map((row) =>
            row.map((c) => ({
              text: c.text ?? '',
              rowSpan: c.rowSpan ?? 1,
              colSpan: c.colSpan ?? 1,
              mergedInto: c.mergedInto,
              style: c.style ?? {
                ...(c.bg ? { fill: { type: SlideTableFillTypeEnum.Solid, color: c.bg } } : {}),
                ...(c.color || c.fontSize || c.bold || c.italic
                  ? {
                      textStyle: {
                        ...(c.fontSize ? { fs: c.fontSize } : {}),
                        ...(c.bold ? { bl: BooleanNumber.TRUE } : {}),
                        ...(c.italic ? { it: BooleanNumber.TRUE } : {}),
                        ...(c.color ? { cl: { rgb: c.color } } : {}),
                      },
                    }
                  : {}),
              },
            }))
          ),
          styleId: el.styleId ?? 'univerPrimaryHeaderBandedRows',
          options: el.options ?? el.tableOptions ?? { firstRow: el.headerRow !== false, bandRow: true },
          frozenTheme: el.frozenTheme,
        };
      } else if (el.type === 'chart') {
        const chartId = el.chartId || `chart-${el.id}`;
        const dsId = `ds-${chartId}`;
        const cats = el.categories?.length ? el.categories : ['Q1', 'Q2', 'Q3', 'Q4'];
        const ser = el.series?.length ? el.series : [{ name: 'Series 1', values: [10, 20, 30, 40] }];
        const values: Array<Array<string | number>> = [
          ['Category', ...ser.map((s) => s.name)],
          ...cats.map((cat, rIdx) => [cat, ...ser.map((s) => Number(s.values[rIdx] ?? 0))]),
        ];
        dataSourcesList.push({ id: dsId, name: el.title || chartId, values });
        chartsList.push({
          id: chartId,
          dataSourceId: dsId,
          chartType: el.chartType,
          title: el.title ? { text: el.title, visible: true } : undefined,
          legend: { visible: el.showLegend !== false, position: el.legendPosition ?? 'bottom' },
          style: el.colors ? { palette: [...el.colors] } : undefined,
        });
      }
    }
    slides[sid] = pageClone;
  }

  const masterPageOrder = cloned.masterPageOrder ?? cloned.masters.map((m) => m.id);
  const masterPages: Record<string, ISlideMasterPage> = cloned.masterPages
    ? Tools.deepClone(cloned.masterPages)
    : Object.fromEntries(
        cloned.masters.map((m) => [
          m.id,
          {
            id: m.id,
            pageType: PageTypeEnum.Master,
            name: m.name,
            background: m.background,
            elementOrder: (m.masterElements ?? []).map((e) => e.id),
            elements: Object.fromEntries((m.masterElements ?? []).map((e) => [e.id, e as unknown as Record<string, unknown>])),
          } satisfies ISlideMasterPage,
        ])
      );

  const layoutPageOrder = cloned.layoutPageOrder ?? cloned.layouts.map((l) => l.id);
  const layoutPages: Record<string, ISlideLayoutPage> = cloned.layoutPages
    ? Tools.deepClone(cloned.layoutPages)
    : Object.fromEntries(
        cloned.layouts.map((l) => [
          l.id,
          {
            id: l.id,
            pageType: PageTypeEnum.Layout,
            layoutType: (l.type as unknown as SlidePageLayoutTypeEnum) ?? SlidePageLayoutTypeEnum.TitleAndBody,
            masterPageId: l.masterId,
            name: l.name,
            background: l.background,
            elementOrder: (l.layoutElements ?? []).map((e) => e.id),
            elements: Object.fromEntries((l.layoutElements ?? []).map((e) => [e.id, e as unknown as Record<string, unknown>])),
          } satisfies ISlideLayoutPage,
        ])
      );

  const resources: ISlideResourceEntry[] = [...(cloned.resources ?? []).filter((r) => r.name !== 'SLIDE_TABLE_PLUGIN' && r.name !== 'SLIDE_CHART_PLUGIN')];
  if (Object.keys(tableSnapshots).length > 0) {
    resources.push({
      name: 'SLIDE_TABLE_PLUGIN',
      data: JSON.stringify(tableSnapshots),
    });
  }
  if (chartsList.length > 0) {
    resources.push({
      name: 'SLIDE_CHART_PLUGIN',
      data: JSON.stringify({ charts: chartsList, dataSources: dataSourcesList }),
    });
  }

  return {
    ...cloned,
    defaultPageSize,
    slides,
    masterPageOrder,
    masterPages,
    layoutPageOrder,
    layoutPages,
    ...(resources.length > 0 ? { resources } : {}),
  };
}


