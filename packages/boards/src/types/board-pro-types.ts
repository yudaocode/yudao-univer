import type {
  HorizontalAlign,
  IDocumentData,
  ImageSourceType,
  ITextStyle,
  VerticalAlign,
} from '@univerjs/core';
import type {
  BoardBackgroundType,
  BoardConnectorLabelAnchor,
  BoardConnectorLabelOffsetSpace,
  BoardConnectorLabelOrientation,
  BoardConnectorLabelSide,
  BoardConnectorLabelSizing,
  BoardConnectorRouting,
  BoardConnectorRoutingMode,
  BoardConnectorSite,
  BoardContainerKind,
  BoardCustomShapeType,
  BoardElementOrderPlacement,
  BoardElementType,
  BoardERDCardinality,
  BoardERDRelationType,
  BoardFacadeElementAlignment,
  BoardFacadeElementDistribution,
  BoardFacadeLayeredConnectionMode,
  BoardFacadeLayeredLayoutAlignment,
  BoardFacadeLayeredLayoutDirection,
  BoardFacadeNextAvailableBoundsPlacement,
  BoardInkHandleKind,
  BoardInkPointType,
  BoardInkTool,
  BoardInteractionMode,
  BoardMindMapBranchLineType,
  BoardMindMapNodeSide,
  BoardMindMapStructureKind,
  BoardPageSizePreset,
  BoardPageType,
  BoardSequenceMessageType,
  BoardSequenceShapeType,
  BoardSwimlaneOrientation,
  BoardTableBorderDashEnum,
  BoardTableBorderPresetEnum,
  BoardTableDiagramPreset,
  BoardTableFillTypeEnum,
  BoardTableGradientFillTypeEnum,
  BoardTablePictureFillModeEnum,
  BoardTableTextDirectionEnum,
  BoardTableVerticalAlignEnum,
  BoardTransitionDirection,
  BoardTransitionSpeed,
  BoardTransitionType,
  BoardUMLClassRelationType,
  ChartTypeString,
  ShapeArrowSizeEnum,
  ShapeArrowTypeEnum,
  ShapeFillEnum,
  ShapeGradientTypeEnum,
  ShapeImageFillModeEnum,
  ShapeLineCapEnum,
  ShapeLineDashEnum,
  ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeTextAutoFitType,
  ShapeTextDirection,
  ShapeTextWrapType,
  ShapeTypeEnum,
} from './board-pro-enums';

export type BoardCustomData = Record<string, unknown> | null;

export type BoardBackgroundImageFit = 'cover' | 'contain' | 'stretch';
export type BoardContainerTitlePosition = 'top' | 'inside';
export type BoardContainerMembershipAwareness = 'interactive' | 'structural';
export type BoardElementManagedBy = 'presentationBackground';
export type BoardElementRole = 'backgroundGraphic';
export type BoardMediaType = 'audio' | 'video';

export interface IBoardElementTransform {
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

export interface IBoardTextStyle {
  color?: string;
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  horizontalAlign?: HorizontalAlign;
  verticalAlign?: VerticalAlign;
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
  sketchType?: number;
}

export interface IShapeTextRectPadding {
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
}

export interface IShapeTextPayload {
  isRichText?: boolean;
  isHorizontal?: boolean;
  text?: string;
  textData?: IDocumentData;
  fontFamily?: string;
  fontSize?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  horizontalAlign?: HorizontalAlign;
  verticalAlign?: VerticalAlign;
  textDirection?: ShapeTextDirection;
  wrapType?: ShapeTextWrapType;
  autoFitType?: ShapeTextAutoFitType;
  textStyle?: ITextStyle;
}

export interface IBasicShapeData {
  shapeType?: ShapeTypeEnum | BoardCustomShapeType | BoardSequenceShapeType | string;
  isTextBox?: boolean;
  fill?: {
    color?: string;
    fillType?: ShapeFillEnum;
    opacity?: number;
    gradientType?: ShapeGradientTypeEnum;
    gradientAngle?: number;
    gradientPath?: 'circle' | 'rect' | 'shape';
    gradientStops?: Array<{
      position: number;
      color: string;
      opacity?: number;
    }>;
    fillImageSource?: string;
    fillImageSourceType?: ImageSourceType;
    imageFillMode?: ShapeImageFillModeEnum;
    imageOpacity?: number;
    imageRotateWithShape?: boolean;
  };
  stroke?: IShapeLineStyle;
  adjustValues?: Record<string, number>;
  isCustom?: boolean;
  shapeText?: IShapeTextPayload;
  shapeTextBlockAlignment?: HorizontalAlign;
  textAutoFit?: 'shape';
  textRectPadding?: IShapeTextRectPadding;
  textRectIncludesPresetInset?: boolean;
}

export interface IBoardShapeFormulaBinding {
  formula: string;
  externalReferences?: Array<Record<string, unknown>>;
  numberFormat?: {
    pattern: string;
  };
  animationEnabled?: boolean;
  lastValue?: {
    value?: string | number | boolean | null;
    formatted?: string;
  };
}

export interface IBoardShapePath {
  path?: string;
  w?: number;
  h?: number;
  width?: number;
  height?: number;
  fill?: string | boolean;
  stroke?: boolean;
  fillColor?: string;
  strokeWidth?: number;
  strokeOpacity?: number;
  strokeDashArray?: number[];
  commands?: Array<Record<string, unknown>>;
}

export interface IBoardShapeGeometry {
  pathLst?: IBoardShapePath[];
  paths?: IBoardShapePath[];
  strokeReferenceSize?: { width: number; height: number };
  [key: string]: unknown;
}

export interface IBoardShapeData extends IBasicShapeData {
  customGeometry?: IBoardShapeGeometry;
  geometry?: IBoardShapeGeometry;
  formulaBinding?: IBoardShapeFormulaBinding;
  compartmentText?: boolean;
  strokeReferenceSize?: { width: number; height: number };
}

export interface IBoardContainerPadding {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export interface IBoardContainerBehavior {
  acceptsChildren: boolean;
  acceptsContainer: boolean;
  allowNested: boolean;
  autoCapture: boolean;
  autoResize: boolean;
  membershipLocked: boolean;
  membershipAwareness?: BoardContainerMembershipAwareness;
  layoutOccupancy?: 'body' | 'frame';
  clipChildren: boolean;
}

export interface IBoardContainerCapturePolicy {
  enabled: boolean;
  captureMode: 'strict';
  expelMode: 'hysteresis';
  expelHysteresis: number;
  allowCaptureFromSiblingContainer: boolean;
  allowCaptureFromAncestorContainer: boolean;
  allowCaptureContainer: boolean;
  allowCaptureLockedObjects?: boolean;
  modifierToDisable?: 'Alt';
  modifierToForce?: 'Shift';
}

export interface IBoardSwimlaneLane {
  id: string;
  title: string;
  order: number;
  size: number;
  minSize?: number;
  locked?: boolean;
  collapsed?: boolean;
  color?: string;
  titleStyle?: IBoardTextStyle;
}

export interface IBoardSwimlaneData {
  orientation: BoardSwimlaneOrientation | 'horizontal' | 'vertical';
  lanes: IBoardSwimlaneLane[];
  headerPosition?: 'left' | 'top';
  headerSize?: number;
  laneGap?: number;
  collapsedLaneSize?: number;
}

export interface IBoardContainerData {
  kind: BoardContainerKind;
  title?: string;
  titleVisible?: boolean;
  titlePosition?: BoardContainerTitlePosition;
  titleOffsetX?: number;
  headerSize?: number;
  headerFillColor?: string;
  collapsed?: boolean;
  expandedHeight?: number;
  padding: IBoardContainerPadding;
  shapeData: IBoardShapeData;
  behavior: IBoardContainerBehavior;
  capturePolicy: IBoardContainerCapturePolicy;
  style?: {
    titleStyle?: IBoardTextStyle;
    headerFillColor?: string;
  };
  swimlane?: IBoardSwimlaneData;
  custom?: BoardCustomData;
}

export interface IBoardConnectorPoint {
  x: number;
  y: number;
}

export interface IBoardConnectorFreeEndpoint extends IBoardConnectorPoint {
  kind: 'free';
}

export interface IBoardConnectorShapeSiteEndpoint {
  kind: 'shapeSite';
  shapeId: string;
  connectionSiteId: BoardConnectorSite | number;
  connectionPosition?: number;
  connectionPositionMode?: 'auto' | 'fixed';
  fallbackPoint?: IBoardConnectorPoint;
}

export interface IBoardConnectorShapeBoundaryEndpoint {
  kind: 'shapeBoundary';
  shapeId: string;
  outlineIndex: number;
  segmentIndex: number;
  segmentT: number;
  boundaryRatio?: number;
  localUV?: { u: number; v: number };
  fallbackPoint?: IBoardConnectorPoint;
}

export interface IBoardConnectorLifelineEndpoint {
  kind: 'lifeline';
  shapeId: string;
  offsetY: number;
  fallbackPoint?: IBoardConnectorPoint;
}

export type IBoardProConnectorEndpoint =
  | IBoardConnectorFreeEndpoint
  | IBoardConnectorShapeSiteEndpoint
  | IBoardConnectorShapeBoundaryEndpoint
  | IBoardConnectorLifelineEndpoint;

export type BoardConnectorMarkerType =
  | 'none'
  | 'composite'
  | 'openArrow'
  | 'filledArrow'
  | 'openTriangle'
  | 'filledTriangle'
  | 'openDiamond'
  | 'filledDiamond'
  | 'openCircle'
  | 'filledCircle'
  | 'bar'
  | 'doubleBar'
  | 'crowFoot'
  | 'cross'
  | 'plus'
  | 'arrow'
  | 'triangle'
  | 'diamond'
  | 'crowsFootOne'
  | 'crowsFootMany';

export type BoardConnectorMarkerSize = 'sm' | 'md' | 'lg' | number;

export interface IBoardConnectorMarkerSpec {
  type: BoardConnectorMarkerType;
  size?: BoardConnectorMarkerSize;
  offset?: number;
  inheritStroke?: boolean;
  inheritFill?: boolean;
  parts?: Exclude<BoardConnectorMarkerType, 'none' | 'composite'>[];
}

export type BoardConnectorAnimationMode =
  | 'dash'
  | 'particle'
  | 'pulse'
  | 'gradient'
  | 'particles'
  | 'arrows';

export interface IBoardConnectorAnimation {
  mode: BoardConnectorAnimationMode;
  direction?: 'forward' | 'reverse';
  speed?: number;
}

export interface IBoardConnectorStyle {
  stroke?: string;
  color?: string;
  strokeWidth?: number;
  width?: number;
  opacity?: number;
  dash?: number[];
  startMarker?: IBoardConnectorMarkerSpec;
  endMarker?: IBoardConnectorMarkerSpec;
  cornerStyle?: 'miter' | 'rounded';
  lineJump?: 'none' | 'arc' | 'gap';
  animation?: IBoardConnectorAnimation;
}

export interface IBoardConnectorWaypoint extends IBoardConnectorPoint {
  id: string;
  kind: 'manual' | 'auto';
  locked?: boolean;
}

export interface IBoardConnectorSharedRailData {
  start: IBoardConnectorPoint;
  end: IBoardConnectorPoint;
  ownerId: string;
  connectorIds: string[];
}

export interface IBoardConnectorOrthogonalData {
  settled?: true;
  sharedRail?: IBoardConnectorSharedRailData;
  routePoints?: IBoardConnectorWaypoint[];
}

export interface IBoardConnectorCurveAnchor extends IBoardConnectorPoint {
  id: string;
  kind: 'manual' | 'auto';
  endpoint?: IBoardProConnectorEndpoint;
  locked?: boolean;
}

export interface IBoardConnectorCurveControl extends IBoardConnectorPoint {
  id: string;
  segmentIndex: number;
  kind: 'manual' | 'auto';
  locked?: boolean;
}

export interface IBoardConnectorCurveData {
  anchors?: IBoardConnectorCurveAnchor[];
  controls?: IBoardConnectorCurveControl[];
  tension?: number;
}

export type IBoardConnectorLabelLayout =
  | { mode: typeof BoardConnectorLabelSizing.AutoSize; width?: never; height?: never }
  | { mode: typeof BoardConnectorLabelSizing.FixedWidth; width: number; height?: never }
  | { mode: typeof BoardConnectorLabelSizing.FixedSize; width: number; height: number };

export type IBoardConnectorLabelOffset =
  | {
      space: typeof BoardConnectorLabelOffsetSpace.Path;
      along: number;
      normal: number;
      x?: never;
      y?: never;
    }
  | {
      space: typeof BoardConnectorLabelOffsetSpace.Canvas;
      x: number;
      y: number;
      along?: never;
      normal?: never;
    };

export interface IBoardConnectorLabelPlacement {
  mode?: 'auto' | 'fixed';
  anchor?: BoardConnectorLabelAnchor;
  pathRatio?: number;
  side?: BoardConnectorLabelSide;
  distance?: number;
  alongOffset?: number;
  orientation?: BoardConnectorLabelOrientation;
  offset?: IBoardConnectorLabelOffset;
}

export interface IBoardConnectorLabelStyle {
  fill?: {
    color?: string;
    opacity?: number;
  };
  stroke?: {
    color?: string;
    dashType?: ShapeLineDashEnum;
    lineStrokeType?: ShapeLineTypeEnum;
    opacity?: number;
    width?: number;
  };
  textStyle?: IBoardTextStyle;
  interruptLine?: boolean;
  maskFrame?: boolean;
  lineGap?: number;
}

export interface IBoardConnectorLabel {
  id: string;
  layout?: IBoardConnectorLabelLayout;
  content?: string | IDocumentData;
  placement?: IBoardConnectorLabelPlacement;
  style?: IBoardConnectorLabelStyle;
}

export interface IBoardConnectorData {
  start: IBoardProConnectorEndpoint;
  end: IBoardProConnectorEndpoint;
  routing: BoardConnectorRouting;
  routingMode: BoardConnectorRoutingMode;
  waypoints?: IBoardConnectorWaypoint[];
  orthogonalData?: IBoardConnectorOrthogonalData;
  curveData?: IBoardConnectorCurveData;
  style?: IBoardConnectorStyle;
  labels?: IBoardConnectorLabel[];
  meta?: {
    pptCompat?: unknown;
    relationKind?: string;
    [key: string]: unknown;
  };
}

export interface IBoardEmptyBackground {
  type: BoardBackgroundType.None;
}

export interface IBoardSolidBackground {
  type: BoardBackgroundType.Solid;
  color: string;
  alpha?: number;
}

export interface IBoardGradientStop {
  color: string;
  position: number;
  alpha?: number;
}

export interface IBoardGradientBackground {
  type: BoardBackgroundType.Gradient;
  angle?: number;
  stops: IBoardGradientStop[];
}

export interface IBoardImageBackground {
  type: BoardBackgroundType.Image;
  source: string;
  imageSourceType?: ImageSourceType;
  fit?: BoardBackgroundImageFit;
}

export interface IBoardPatternBackground {
  type: BoardBackgroundType.Pattern;
  pattern: string;
  foregroundColor?: string;
  backgroundColor?: string;
}

export type IBoardBackgroundData =
  | IBoardEmptyBackground
  | IBoardSolidBackground
  | IBoardGradientBackground
  | IBoardImageBackground
  | IBoardPatternBackground;

export interface IBoardPageSize {
  width: number;
  height: number;
  preset?: BoardPageSizePreset;
}

export interface IBoardFmtScheme {
  name?: string;
  fillStyleLst: Array<NonNullable<IBasicShapeData['fill']>>;
  lnStyleLst: IShapeLineStyle[];
  effectStyleLst: Array<Record<string, unknown>>;
  bgFillStyleLst: Array<NonNullable<IBasicShapeData['fill']>>;
}

export interface IBoardThemeData {
  id?: string;
  name?: string;
  colorScheme?: Record<string, string>;
  fontScheme?: {
    heading?: string;
    body?: string;
  };
  fmtScheme?: IBoardFmtScheme;
  custom?: BoardCustomData;
}

export interface IBoardTransitionSound {
  name?: string;
  source?: string;
  loopUntilNext?: boolean;
}

export interface IBoardTransitionData {
  type: BoardTransitionType;
  duration?: number;
  direction?: BoardTransitionDirection;
  advanceOnClick?: boolean;
  advanceAfterTime?: number;
  speed?: BoardTransitionSpeed;
  sound?: IBoardTransitionSound;
  loopSoundUntilNext?: boolean;
  effectOptions?: Record<string, unknown>;
  extension?: Record<string, unknown>;
}

export interface IBoardHeaderFooterSlot {
  enabled?: boolean;
  text?: string;
}

export interface IBoardHeaderFooterDateTimeSlot extends IBoardHeaderFooterSlot {
  mode?: 'auto' | 'fixed';
  format?: string;
}

export interface IBoardHeaderFooterData {
  header?: IBoardHeaderFooterSlot;
  footer?: IBoardHeaderFooterSlot;
  dateTime?: IBoardHeaderFooterDateTimeSlot;
  slideNumber?: IBoardHeaderFooterSlot;
}

export interface IBoardPlaceholderData {
  id: string;
  type: string;
  index?: number;
  transform?: IBoardElementTransform;
  defaultText?: string;
  custom?: BoardCustomData;
}

export interface IBoardPlaceholderStyle {
  fill?: IBasicShapeData['fill'];
  stroke?: IShapeLineStyle;
}

export interface IBoardRect {
  left: number;
  top: number;
  width: number;
  height: number;
  right?: number;
  bottom?: number;
}

export interface IBoardPoint {
  x: number;
  y: number;
}

export interface IBoardInkBezierHandle {
  kind: BoardInkHandleKind;
  x: number;
  y: number;
}

export interface IBoardInkStrokePoint {
  x: number;
  y: number;
  pressure?: number;
  pointType?: BoardInkPointType;
  inHandle?: IBoardInkBezierHandle;
  outHandle?: IBoardInkBezierHandle;
}

export interface IBoardInkFacadeInsertOptions {
  id?: string;
  parentId?: string;
  laneId?: string;
  tool?: BoardInkTool;
  color?: string;
  stroke?: string;
  width?: number;
  strokeWidth?: number;
  opacity?: number;
  closed?: boolean;
  points: Array<{
    x: number;
    y: number;
    pressure?: number;
    pointType?: BoardInkPointType;
    inHandle?: { x: number; y: number };
    outHandle?: { x: number; y: number };
  }>;
  name?: string;
  custom?: BoardCustomData;
}

export interface IBoardElementDescriptor {
  id: string;
  type: BoardElementType;
  name?: string;
  parentId?: string;
  laneId?: string;
  zIndex: number;
  visible: boolean;
  locked: boolean;
  selectable: boolean;
  bounds: IBoardRect;
  center: IBoardPoint;
  rotation: number;
  text?: string;
  containerKind?: BoardContainerKind;
}

export interface IBoardElementGeometry {
  id: string;
  type: BoardElementType;
  bounds: IBoardRect;
  localBounds: IBoardRect;
  center: IBoardPoint;
  rotation: number;
  parentId?: string;
  laneId?: string;
  connectionSites: Array<{
    siteId: BoardConnectorSite;
    x: number;
    y: number;
  }>;
}

export interface IBoardElementLayoutInfo {
  id: string;
  type: BoardElementType;
  bounds: IBoardRect;
  localTransform: Required<Pick<IBoardElementTransform, 'left' | 'top' | 'width' | 'height' | 'rotation'>>;
  parentId?: string;
  laneId?: string;
  zIndex: number;
}

export interface IBoardLayoutIssue {
  kind: 'overlap' | 'outOfContainer' | 'crossingConnector' | 'unbalancedSpacing';
  elementIds: string[];
  severity: 'info' | 'warning' | 'error';
  message: string;
}

export interface IBoardLayoutAnalysis {
  elementCount: number;
  boundingRect: IBoardRect | null;
  overlaps: Array<{ firstId: string; secondId: string; area: number }>;
  outOfContainerIds: string[];
  issues: IBoardLayoutIssue[];
  rendered?: boolean;
  connectorPaths?: Array<{
    id: string;
    points: IBoardPoint[];
    bounds: IBoardRect;
    labelBounds?: IBoardRect[];
  }>;
}

export interface IBoardViewportPoint {
  x: number;
  y: number;
}

export interface IBoardElementFindResult {
  id: string;
  elementId: string;
  pageId: string;
  type: BoardElementType;
  text: string;
  matchedText: string;
  matchIndex: number;
  name?: string;
  bounds: IBoardRect;
  element: unknown;
}

export interface IBoardScreenshotOptions {
  bounds?: {
    left?: number;
    top?: number;
    x?: number;
    y?: number;
    width: number;
    height: number;
  };
  elementIds?: readonly string[];
  frameId?: string;
  padding?: number;
  scale?: number;
  backgroundColor?: string;
  includeBackground?: boolean;
  includeGrid?: boolean;
}

export interface IBoardScreenshotResult {
  dataUrl: string;
  width: number;
  height: number;
  bounds: {
    left: number;
    top: number;
    width: number;
    height: number;
    right: number;
    bottom: number;
  };
}

export interface IBoardRenderedLayoutInspectionOptions {
  elementIds?: readonly string[];
  includeConnectors?: boolean;
  includeLabels?: boolean;
  [key: string]: unknown;
}

export interface IBoardLayoutPlanAction {
  elementId: string;
  from: IBoardRect;
  to: IBoardRect;
}

export interface IBoardLayoutPlan {
  strategy: 'grid' | 'circle' | 'layers' | 'tidy';
  actions: IBoardLayoutPlanAction[];
  boundingRect: IBoardRect | null;
}

export interface IBoardFacadeAddElementsOptions {
  placement?: BoardElementOrderPlacement;
  select?: boolean;
}

export interface IBoardFacadeFindElementsOptions {
  elementType?: BoardElementType | BoardElementType[];
  type?: BoardElementType | BoardElementType[];
  parentId?: string | null;
  laneId?: string;
  name?: string | RegExp;
  text?: string | RegExp;
  includeHidden?: boolean;
  includeLocked?: boolean;
  predicate?: (element: unknown) => boolean;
}

export interface IBoardTableCellStyle {
  fill?: {
    type?: BoardTableFillTypeEnum;
    color?: string;
    gradientType?: BoardTableGradientFillTypeEnum;
    pictureSource?: string;
    pictureFillMode?: BoardTablePictureFillModeEnum;
  };
  textColor?: string;
  fontSize?: number;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  horizontalAlign?: HorizontalAlign | 'left' | 'center' | 'right';
  verticalAlign?: BoardTableVerticalAlignEnum;
  textDirection?: BoardTableTextDirectionEnum;
  borders?: Partial<
    Record<
      'top' | 'right' | 'bottom' | 'left',
      {
        color?: string;
        width?: number;
        dash?: BoardTableBorderDashEnum;
      }
    >
  >;
  padding?: IShapeTextRectPadding;
}

export interface IBoardTableCellData {
  text: string;
  richText?: IDocumentData;
  style?: IBoardTableCellStyle;
  rowSpan?: number;
  colSpan?: number;
  mergedInto?: { row: number; col: number };
}

export interface IBoardTableData {
  id: string;
  preset?: BoardTableDiagramPreset;
  rowHeights: number[];
  columnWidths: number[];
  cells: IBoardTableCellData[][];
  borderPreset?: BoardTableBorderPresetEnum;
  borderStyle?: {
    color?: string;
    width?: number;
    dash?: BoardTableBorderDashEnum;
  };
}

export interface IBoardChartDataPayload {
  id: string;
  chartType: ChartTypeString | string;
  title?: string;
  subtitle?: string;
  categories: string[];
  series: Array<{
    name: string;
    values: number[];
    color?: string;
  }>;
  legendPosition?: 'top' | 'bottom' | 'left' | 'right' | 'none';
  showDataLabels?: boolean;
}

export interface IBoardMindMapMetadata {
  id: string;
  rootId: string;
  structureKind: BoardMindMapStructureKind;
  branchLineType: BoardMindMapBranchLineType;
  horizontalGap?: number;
  verticalGap?: number;
}

export interface IBoardSettings {
  snapToGrid?: boolean;
  gridVisible?: boolean;
  gridSize?: number;
  gridStyle?: 'dots' | 'lines' | 'none';
  darkCanvas?: boolean;
  minimapVisible?: boolean;
  rulerVisible?: boolean;
  interactionMode?: BoardInteractionMode;
  objectListPanelOpen?: boolean;
  autoCaptureContainers?: boolean;
}

export type {
  BoardElementOrderPlacement,
  BoardERDCardinality,
  BoardERDRelationType,
  BoardFacadeElementAlignment,
  BoardFacadeElementDistribution,
  BoardFacadeLayeredConnectionMode,
  BoardFacadeLayeredLayoutAlignment,
  BoardFacadeLayeredLayoutDirection,
  BoardFacadeNextAvailableBoundsPlacement,
  BoardSequenceMessageType,
  BoardUMLClassRelationType,
};
