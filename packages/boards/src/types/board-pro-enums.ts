import { ImageSourceType } from '@univerjs/core';

export enum BoardBackgroundType {
  None = 'none',
  Solid = 'solid',
  Gradient = 'gradient',
  Image = 'image',
  Pattern = 'pattern',
}

export const BoardConnectorLabelAnchor = {
  Start: 'start',
  Center: 'center',
  End: 'end',
  Path: 'path',
  Auto: 'auto',
} as const;
export type BoardConnectorLabelAnchor =
  (typeof BoardConnectorLabelAnchor)[keyof typeof BoardConnectorLabelAnchor];

export const BoardConnectorLabelOffsetSpace = {
  Path: 'path',
  Canvas: 'canvas',
} as const;
export type BoardConnectorLabelOffsetSpace =
  (typeof BoardConnectorLabelOffsetSpace)[keyof typeof BoardConnectorLabelOffsetSpace];

export const BoardConnectorLabelOrientation = {
  Horizontal: 'horizontal',
  FollowPath: 'followPath',
  Auto: 'auto',
} as const;
export type BoardConnectorLabelOrientation =
  (typeof BoardConnectorLabelOrientation)[keyof typeof BoardConnectorLabelOrientation];

export const BoardConnectorLabelSide = {
  Left: 'left',
  OnPath: 'onPath',
  Right: 'right',
} as const;
export type BoardConnectorLabelSide =
  (typeof BoardConnectorLabelSide)[keyof typeof BoardConnectorLabelSide];

export const BoardConnectorLabelSizing = {
  AutoSize: 'autoSize',
  FixedWidth: 'fixedWidth',
  FixedSize: 'fixedSize',
} as const;
export type BoardConnectorLabelSizing =
  (typeof BoardConnectorLabelSizing)[keyof typeof BoardConnectorLabelSizing];

export const BoardConnectorRouting = {
  Straight: 'straight',
  Orthogonal: 'orthogonal',
  Curve: 'curve',
  FreePolyline: 'freePolyline',
} as const;
export type BoardConnectorRouting =
  (typeof BoardConnectorRouting)[keyof typeof BoardConnectorRouting];

export const BoardConnectorRoutingMode = {
  Auto: 'auto',
  Manual: 'manual',
  Mixed: 'mixed',
} as const;
export type BoardConnectorRoutingMode =
  (typeof BoardConnectorRoutingMode)[keyof typeof BoardConnectorRoutingMode];

export enum BoardConnectorSite {
  Top = 0,
  Right = 1,
  Bottom = 2,
  Left = 3,
}

export const BoardContainerKind = {
  Generic: 'generic',
  Swimlane: 'swimlane',
  UMLPackage: 'uml-package',
  SystemBoundary: 'system-boundary',
} as const;
export type BoardContainerKind =
  (typeof BoardContainerKind)[keyof typeof BoardContainerKind];

export const BoardCustomShapeType = {
  Actor: 'actor',
  Boundary: 'boundary',
  Control: 'control',
  Entity: 'entity',
  Collection: 'collection',
  DataStorage1: 'data_storage_1',
  DataStorage2: 'data_storage_2',
  DataStorage3: 'data_storage_3',
  Component: 'component',
  ComponentBox: 'component_box',
  ProvidedInterface: 'provided_interface',
  AssemblyConnector: 'assembly_connector',
  RequiredInterface: 'required_interface',
  InitialState: 'initial_state',
  FinalState: 'final_state',
  StateBar: 'state_bar',
} as const;
export type BoardCustomShapeType =
  (typeof BoardCustomShapeType)[keyof typeof BoardCustomShapeType];

export const BoardElementOrderPlacement = {
  Front: 'front',
  Forward: 'forward',
  Backward: 'backward',
  Back: 'back',
} as const;
export type BoardElementOrderPlacement =
  (typeof BoardElementOrderPlacement)[keyof typeof BoardElementOrderPlacement];

export const BoardElementType = {
  Placeholder: 'placeholder',
  Text: 'text',
  Shape: 'shape',
  Image: 'image',
  Chart: 'chart',
  Table: 'table',
  Diagram: 'diagram',
  Media: 'media',
  Group: 'group',
  Connector: 'connector',
  Container: 'container',
  Frame: 'frame',
  Swimlane: 'swimlane',
  Sticky: 'sticky',
  Ink: 'ink',
  Mindmap: 'mindmap',
  EntityCard: 'entityCard',
  Latex: 'latex',
} as const;
export type BoardElementType = (typeof BoardElementType)[keyof typeof BoardElementType];

export const BoardERDCardinality = {
  One: 'one',
  ZeroOrOne: 'zeroOrOne',
  OneOrMany: 'oneOrMany',
  ZeroOrMany: 'zeroOrMany',
} as const;
export type BoardERDCardinality =
  (typeof BoardERDCardinality)[keyof typeof BoardERDCardinality];

export const BoardERDRelationType = {
  Identifying: 'identifying',
  NonIdentifying: 'nonIdentifying',
} as const;
export type BoardERDRelationType =
  (typeof BoardERDRelationType)[keyof typeof BoardERDRelationType];

export const BoardFacadeElementAlignment = {
  Left: 'left',
  Center: 'center',
  Right: 'right',
  Top: 'top',
  Middle: 'middle',
  Bottom: 'bottom',
} as const;
export type BoardFacadeElementAlignment =
  (typeof BoardFacadeElementAlignment)[keyof typeof BoardFacadeElementAlignment];

export const BoardFacadeElementDistribution = {
  Horizontal: 'horizontal',
  Vertical: 'vertical',
} as const;
export type BoardFacadeElementDistribution =
  (typeof BoardFacadeElementDistribution)[keyof typeof BoardFacadeElementDistribution];

export const BoardFacadeLayeredConnectionMode = {
  Complete: 'complete',
  Pairwise: 'pairwise',
  Fan: 'fan',
} as const;
export type BoardFacadeLayeredConnectionMode =
  (typeof BoardFacadeLayeredConnectionMode)[keyof typeof BoardFacadeLayeredConnectionMode];

export const BoardFacadeLayeredLayoutAlignment = {
  Start: 'start',
  Center: 'center',
  End: 'end',
} as const;
export type BoardFacadeLayeredLayoutAlignment =
  (typeof BoardFacadeLayeredLayoutAlignment)[keyof typeof BoardFacadeLayeredLayoutAlignment];

export const BoardFacadeLayeredLayoutDirection = {
  Vertical: 'vertical',
  Horizontal: 'horizontal',
} as const;
export type BoardFacadeLayeredLayoutDirection =
  (typeof BoardFacadeLayeredLayoutDirection)[keyof typeof BoardFacadeLayeredLayoutDirection];

export const BoardFacadeNextAvailableBoundsPlacement = {
  Right: 'right',
  Below: 'below',
} as const;
export type BoardFacadeNextAvailableBoundsPlacement =
  (typeof BoardFacadeNextAvailableBoundsPlacement)[keyof typeof BoardFacadeNextAvailableBoundsPlacement];

export const BoardInkHandleKind = {
  Anchor: 'anchor',
  In: 'in',
  Out: 'out',
} as const;
export type BoardInkHandleKind =
  (typeof BoardInkHandleKind)[keyof typeof BoardInkHandleKind];

export const BoardInkPointType = {
  Corner: 'corner',
  Smooth: 'smooth',
  Symmetric: 'symmetric',
  Free: 'free',
} as const;
export type BoardInkPointType =
  (typeof BoardInkPointType)[keyof typeof BoardInkPointType];

export const BoardInkTool = {
  Pen: 'pen',
  Brush: 'brush',
  Highlighter: 'highlighter',
} as const;
export type BoardInkTool = (typeof BoardInkTool)[keyof typeof BoardInkTool];

export const BoardSequenceMessageType = {
  Synchronous: 'synchronous',
  Asynchronous: 'asynchronous',
  Reply: 'reply',
  Create: 'create',
  Destroy: 'destroy',
  Self: 'self',
} as const;
export type BoardSequenceMessageType =
  (typeof BoardSequenceMessageType)[keyof typeof BoardSequenceMessageType];

export const BoardSequenceShapeType = {
  ActorLifeline: 'sequence_actor_lifeline',
  BoundaryLifeline: 'sequence_boundary_lifeline',
  ControlLifeline: 'sequence_control_lifeline',
  EntityLifeline: 'sequence_entity_lifeline',
  CollectionLifeline: 'sequence_collection_lifeline',
  ObjectLifeline: 'sequence_object_lifeline',
  MagneticDiskLifeline: 'sequence_magnetic_disk_lifeline',
  DirectAccessStorageLifeline: 'sequence_direct_access_storage_lifeline',
  ActivationBar: 'sequence_activation_bar',
} as const;
export type BoardSequenceShapeType =
  (typeof BoardSequenceShapeType)[keyof typeof BoardSequenceShapeType];

export const BoardSwimlaneOrientation = {
  Horizontal: 'horizontal',
  Vertical: 'vertical',
} as const;
export type BoardSwimlaneOrientation =
  (typeof BoardSwimlaneOrientation)[keyof typeof BoardSwimlaneOrientation];

export enum BoardToolType {
  Select = 'select',
  Drag = 'drag',
  Shape = 'shape',
  Text = 'text',
  Sticky = 'sticky',
  Line = 'line',
  Container = 'container',
  Swimlane = 'swimlane',
  Table = 'table',
  Chart = 'chart',
  Pen = 'pen',
  MindMap = 'mindMap',
  Resources = 'resources',
  Image = 'image',
  Import = 'import',
}

export const BoardUMLClassRelationType = {
  Association: 'association',
  DirectedAssociation: 'directedAssociation',
  Aggregation: 'aggregation',
  Composition: 'composition',
  Generalization: 'generalization',
  Realization: 'realization',
  Dependency: 'dependency',
} as const;
export type BoardUMLClassRelationType =
  (typeof BoardUMLClassRelationType)[keyof typeof BoardUMLClassRelationType];

export const BoardMindMapBranchLineType = {
  RoundedOrthogonal: 'rounded-orthogonal',
  Curve: 'curve',
  Orthogonal: 'orthogonal',
} as const;
export type BoardMindMapBranchLineType =
  (typeof BoardMindMapBranchLineType)[keyof typeof BoardMindMapBranchLineType];

export const BoardMindMapNodeSide = {
  Left: 'left',
  Right: 'right',
  Top: 'top',
  Bottom: 'bottom',
} as const;
export type BoardMindMapNodeSide =
  (typeof BoardMindMapNodeSide)[keyof typeof BoardMindMapNodeSide];

export const BoardMindMapStructureKind = {
  MindMapHorizontal: 'mindmap-horizontal',
  MindMapVertical: 'mindmap-vertical',
  TreeRight: 'tree-right',
  TreeLeft: 'tree-left',
  TreeAlternate: 'tree-alternate',
  TimelineHorizontal: 'timeline-horizontal',
  TimelineVertical: 'timeline-vertical',
} as const;
export type BoardMindMapStructureKind =
  (typeof BoardMindMapStructureKind)[keyof typeof BoardMindMapStructureKind];

export enum BoardTableBorderDashEnum {
  Solid = 'solid',
  Dash = 'dash',
  Dot = 'dot',
  DashDot = 'dashDot',
  None = 'none',
}

export enum BoardTableBorderPresetEnum {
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

export enum BoardTableDiagramPreset {
  UMLClass = 'uml-class',
  UMLInterface = 'uml-interface',
  UMLSequenceFragment = 'uml-sequence-fragment',
  UMLSequenceAlternativeFragment = 'uml-sequence-alt-fragment',
  ERDEntity = 'erd-entity',
  ERDKeyField = 'erd-key-field',
  ERDFieldType = 'erd-field-type',
  ERDFull = 'erd-full',
}

export enum BoardTableFillTypeEnum {
  None = 'none',
  Solid = 'solid',
  Gradient = 'gradient',
  Picture = 'picture',
}

export enum BoardTableGradientFillTypeEnum {
  Linear = 'linear',
  Radial = 'radial',
  Angular = 'angular',
  Diamond = 'diamond',
}

export enum BoardTablePictureFillModeEnum {
  Stretch = 'stretch',
  Tile = 'tile',
}

export enum BoardTableTextDirectionEnum {
  Horizontal = 'horizontal',
  Vertical = 'vertical',
  Vertical270 = 'vertical270',
  WordArtVertical = 'wordArtVertical',
}

export enum BoardTableVerticalAlignEnum {
  Top = 'top',
  Middle = 'middle',
  Bottom = 'bottom',
}

export enum BoardInteractionMode {
  Editing = 'editing',
  Viewing = 'viewing',
}

export enum BoardPageSizePreset {
  Standard4By3 = 'standard4By3',
  WideScreen16By9 = 'wideScreen16By9',
  WideScreen16By10 = 'wideScreen16By10',
  Custom = 'custom',
}

export enum BoardPageType {
  Page = 'page',
  Master = 'master',
  Layout = 'layout',
  HandoutMaster = 'handoutMaster',
  NotesMaster = 'notesMaster',
}

export enum BoardTransitionDirection {
  Left = 'left',
  Right = 'right',
  Up = 'up',
  Down = 'down',
}

export enum BoardTransitionSpeed {
  Slow = 'slow',
  Medium = 'medium',
  Fast = 'fast',
}

export enum BoardTransitionType {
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

export enum ShapeImageFillModeEnum {
  Stretch = 1,
  Tile = 2,
}

export const ShapeImageSourceTypeEnum = {
  URL: ImageSourceType.URL,
  UUID: ImageSourceType.UUID,
  BASE64: ImageSourceType.BASE64,
} as const;
export type ShapeImageSourceTypeEnum = ImageSourceType;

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
  BracePair = 'bracePair',
  BracketPair = 'bracketPair',
  ChartPlus = 'chartPlus',
  ChartStar = 'chartStar',
  ChartX = 'chartX',
  Cloud = 'cloud',
  FlowChartOfflineStorage = 'flowChartOfflineStorage',
  LineInv = 'lineInv',
  NonIsoscelesTrapezoid = 'nonIsoscelesTrapezoid',
  PlaqueTabs = 'plaqueTabs',
  SquareTabs = 'squareTabs',
  Star4 = 'star4',
  UpDownArrowCallout = 'upDownArrowCallout',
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

export function getBoardElementPermissionObjectId(pageId: string, elementId: string): string {
  return `boardElement:${pageId}:${elementId}`;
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

export enum FormulaShapeResultStatus {
  EMPTY = 'EMPTY',
  PENDING = 'PENDING',
  SUCCESS = 'SUCCESS',
  ERROR = 'ERROR',
}
