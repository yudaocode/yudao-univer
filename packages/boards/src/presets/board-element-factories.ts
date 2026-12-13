import type {
  HorizontalAlign,
  IDocumentData,
  ITextStyle,
  VerticalAlign,
} from '@univerjs/core';
import { BooleanNumber, generateRandomId } from '@univerjs/core';
import type {
  BoardConnectorMarker,
  BoardPortSide,
  BoardRouteType,
  BoardShapeType,
  IBoardConnectorElement,
  IBoardConnectorEndpoint,
  IBoardContainerElement,
  IBoardElement,
  IBoardPage,
  IBoardShapeElement,
  IBoardUnitData,
} from '../types/board-data';
import {
  BoardBackgroundType,
  BoardConnectorLabelAnchor,
  BoardConnectorLabelOrientation,
  BoardConnectorLabelSide,
  BoardConnectorLabelSizing,
  BoardConnectorRouting,
  BoardConnectorRoutingMode,
  BoardConnectorSite,
  BoardContainerKind,
  BoardPageSizePreset,
  BoardPageType,
  BoardSwimlaneOrientation,
  ShapeFillEnum,
  ShapeLineDashEnum,
  ShapeLineTypeEnum,
  ShapeTextWrapType,
  ShapeTypeEnum,
} from '../types/board-pro-enums';
import type {
  BoardConnectorMarkerType,
  BoardCustomData,
  IBoardConnectorData,
  IBoardConnectorLabel,
  IBoardConnectorMarkerSpec,
  IBoardConnectorStyle,
  IBoardConnectorWaypoint,
  IBoardContainerBehavior,
  IBoardContainerCapturePolicy,
  IBoardContainerData,
  IBoardContainerPadding,
  IBoardElementTransform,
  IBoardProConnectorEndpoint,
  IBoardShapeData,
  IBoardSwimlaneLane,
  IBoardTextStyle,
  IShapeTextRectPadding,
} from '../types/board-pro-types';

export interface ICreateBoardContainerElementOptions {
  id?: string;
  parentId?: string;
  laneId?: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rotation?: number;
  kind?: BoardContainerKind;
  title?: string;
  titleVisible?: boolean;
  titlePosition?: 'top' | 'inside';
  headerSize?: number;
  padding?: Partial<IBoardContainerPadding>;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  dashed?: boolean;
  autoResize?: boolean;
  membershipLocked?: boolean;
  clipChildren?: boolean;
  name?: string;
  locked?: boolean;
  visible?: boolean;
  custom?: BoardCustomData;
}

export interface ICreateBoardSwimlaneLaneInput {
  id?: string;
  title: string;
  size?: number;
  order?: number;
  minSize?: number;
  locked?: boolean;
  collapsed?: boolean;
  color?: string;
  titleStyle?: IBoardTextStyle;
}

export interface ICreateBoardSwimlaneElementOptions extends ICreateBoardContainerElementOptions {
  orientation?: BoardSwimlaneOrientation | 'horizontal' | 'vertical';
  lanes?: ICreateBoardSwimlaneLaneInput[];
  laneGap?: number;
  collapsedLaneSize?: number;
  headerPosition?: 'left' | 'top';
}

export interface ICreateBoardStickyElementOptions {
  id?: string;
  parentId?: string;
  laneId?: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rotation?: number;
  text?: string;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  textColor?: string;
  fontSize?: number;
  fontFamily?: string;
  padding?: IShapeTextRectPadding;
  name?: string;
  locked?: boolean;
  visible?: boolean;
  custom?: BoardCustomData;
}

export interface ICreateBoardTextBoxShapeElementOptions {
  id?: string;
  parentId?: string;
  laneId?: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  rotation?: number;
  text?: string;
  textData?: IDocumentData;
  shapeType?: ShapeTypeEnum | BoardShapeType;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  horizontalAlign?: HorizontalAlign;
  verticalAlign?: VerticalAlign;
  textStyle?: ITextStyle;
  textWrap?: ShapeTextWrapType;
  padding?: IShapeTextRectPadding;
  isTextBox?: boolean;
  name?: string;
  locked?: boolean;
  visible?: boolean;
  custom?: BoardCustomData;
}

export interface ICreateBoardConnectorElementOptions {
  id?: string;
  parentId?: string;
  laneId?: string;
  start: IBoardProConnectorEndpoint;
  end: IBoardProConnectorEndpoint;
  routing?: BoardConnectorRouting;
  routingMode?: BoardConnectorRoutingMode;
  waypoints?: Array<{ id?: string; x: number; y: number; kind?: 'manual' | 'auto'; locked?: boolean }>;
  style?: IBoardConnectorStyle;
  label?: Partial<IBoardConnectorLabel> & { content?: string | IDocumentData };
  labels?: Array<Partial<IBoardConnectorLabel> & { content?: string | IDocumentData }>;
  name?: string;
  locked?: boolean;
  visible?: boolean;
  custom?: BoardCustomData;
}

export type ICreatedBoardShapeElement = IBoardShapeElement & {
  transform: IBoardElementTransform;
  shapeData: IBoardShapeData;
};

export type ICreatedBoardConnectorElement = IBoardConnectorElement & {
  transform: IBoardElementTransform;
  connectorData: IBoardConnectorData;
};

export function createDefaultContainerBehavior(
  overrides?: Partial<IBoardContainerBehavior>
): IBoardContainerBehavior {
  return {
    acceptsChildren: true,
    acceptsContainer: true,
    allowNested: true,
    autoCapture: true,
    autoResize: false,
    membershipLocked: false,
    membershipAwareness: 'interactive',
    layoutOccupancy: 'body',
    clipChildren: false,
    ...overrides,
  };
}

export function createDefaultContainerCapturePolicy(
  overrides?: Partial<IBoardContainerCapturePolicy>
): IBoardContainerCapturePolicy {
  return {
    enabled: true,
    captureMode: 'strict',
    expelMode: 'hysteresis',
    expelHysteresis: 24,
    allowCaptureFromSiblingContainer: true,
    allowCaptureFromAncestorContainer: true,
    allowCaptureContainer: true,
    allowCaptureLockedObjects: false,
    modifierToDisable: 'Alt',
    modifierToForce: 'Shift',
    ...overrides,
  };
}

export function createBoardContainerElement(
  options: ICreateBoardContainerElementOptions = {}
): IBoardContainerElement {
  const id = options.id || `container-${generateRandomId(6)}`;
  const left = options.left ?? 80;
  const top = options.top ?? 80;
  const width = options.width ?? 640;
  const height = options.height ?? 360;
  const rotation = options.rotation ?? 0;
  const fillColor = options.fillColor ?? '#FFFFFF';
  const strokeColor = options.strokeColor ?? '#CBD5E1';
  const strokeWidth = options.strokeWidth ?? 1;
  const title = options.title ?? 'Container';
  const headerSize = options.headerSize ?? 36;

  const containerData: IBoardContainerData = {
    kind: options.kind ?? BoardContainerKind.Generic,
    title,
    titleVisible: options.titleVisible ?? true,
    titlePosition: options.titlePosition ?? 'inside',
    headerSize,
    padding: {
      top: options.padding?.top ?? 16,
      right: options.padding?.right ?? 16,
      bottom: options.padding?.bottom ?? 16,
      left: options.padding?.left ?? 16,
    },
    shapeData: {
      shapeType: ShapeTypeEnum.RoundRect,
      fill: {
        fillType: ShapeFillEnum.SolidFill,
        color: fillColor,
      },
      stroke: {
        lineStrokeType: ShapeLineTypeEnum.SolidLine,
        color: strokeColor,
        width: strokeWidth,
        ...(options.dashed ? { dashType: ShapeLineDashEnum.Dash } : {}),
      },
    },
    behavior: createDefaultContainerBehavior({
      ...(options.autoResize !== undefined ? { autoResize: options.autoResize } : {}),
      ...(options.membershipLocked !== undefined
        ? { membershipLocked: options.membershipLocked }
        : {}),
      ...(options.clipChildren !== undefined ? { clipChildren: options.clipChildren } : {}),
    }),
    capturePolicy: createDefaultContainerCapturePolicy(),
    ...(options.custom !== undefined ? { custom: options.custom } : {}),
  };

  return {
    id,
    type: 'container',
    x: left,
    y: top,
    width,
    height,
    rotation,
    transform: {
      left,
      top,
      width,
      height,
      rotation,
    },
    ...(options.parentId ? { parentId: options.parentId } : {}),
    ...(options.laneId ? { laneId: options.laneId } : {}),
    ...(options.name ? { name: options.name } : {}),
    ...(options.locked !== undefined ? { locked: options.locked } : {}),
    ...(options.visible !== undefined ? { visible: options.visible, hidden: !options.visible } : {}),
    ...(options.custom !== undefined ? { custom: options.custom } : {}),
    title,
    backgroundColor: fillColor,
    borderColor: strokeColor,
    containerData,
  };
}

export function createBoardSwimlaneElement(
  options: ICreateBoardSwimlaneElementOptions = {}
): IBoardContainerElement {
  const id = options.id || `swimlane-${generateRandomId(6)}`;
  const orientation = options.orientation ?? BoardSwimlaneOrientation.Vertical;
  const headerSize = options.headerSize ?? 40;
  const rawLanes =
    options.lanes && options.lanes.length > 0
      ? options.lanes
      : [
          { id: `lane-${generateRandomId(4)}`, title: 'Lane 1', size: 240 },
          { id: `lane-${generateRandomId(4)}`, title: 'Lane 2', size: 240 },
        ];

  const lanes: IBoardSwimlaneLane[] = rawLanes.map((lane, index) => ({
    id: lane.id || `lane-${index + 1}`,
    title: lane.title,
    order: typeof lane.order === 'number' ? lane.order : index,
    size: typeof lane.size === 'number' ? lane.size : 240,
    ...(typeof lane.minSize === 'number' ? { minSize: lane.minSize } : { minSize: 80 }),
    ...(lane.locked !== undefined ? { locked: lane.locked } : {}),
    ...(lane.collapsed !== undefined ? { collapsed: lane.collapsed } : {}),
    ...(lane.color ? { color: lane.color } : {}),
    ...(lane.titleStyle ? { titleStyle: { ...lane.titleStyle } } : {}),
  }));

  lanes.sort((a, b) => a.order - b.order);
  const totalLaneSpan = lanes.reduce(
    (sum, lane) => sum + (lane.collapsed ? options.collapsedLaneSize ?? 36 : lane.size),
    0
  );

  const defaultWidth = orientation === 'vertical' ? Math.max(360, totalLaneSpan) : 720;
  const defaultHeight =
    orientation === 'horizontal' ? Math.max(200, headerSize + totalLaneSpan) : 360;

  const baseContainer = createBoardContainerElement({
    ...options,
    id,
    kind: BoardContainerKind.Swimlane,
    width: options.width ?? defaultWidth,
    height: options.height ?? defaultHeight,
    title: options.title ?? 'Swimlanes',
    headerSize,
  });

  baseContainer.containerData.swimlane = {
    orientation,
    lanes,
    headerPosition: options.headerPosition ?? (orientation === 'vertical' ? 'top' : 'left'),
    headerSize,
    ...(typeof options.laneGap === 'number' ? { laneGap: options.laneGap } : { laneGap: 0 }),
    ...(typeof options.collapsedLaneSize === 'number'
      ? { collapsedLaneSize: options.collapsedLaneSize }
      : { collapsedLaneSize: 36 }),
  };

  return baseContainer;
}

export function createBoardStickyElement(
  options: ICreateBoardStickyElementOptions = {}
): ICreatedBoardShapeElement {
  const id = options.id || `sticky-${generateRandomId(6)}`;
  const left = options.left ?? 120;
  const top = options.top ?? 120;
  const width = options.width ?? 200;
  const height = options.height ?? 140;
  const rotation = options.rotation ?? 0;
  const fillColor = options.fillColor ?? '#FEF3C7';
  const strokeColor = options.strokeColor ?? '#CBD5E1';
  const strokeWidth = options.strokeWidth ?? 1;
  const text = options.text ?? '';
  const textColor = options.textColor ?? '#334155';
  const fontSize = options.fontSize ?? 13;

  const shapeData: IBoardShapeData = {
    shapeType: ShapeTypeEnum.Rect,
    fill: {
      fillType: ShapeFillEnum.SolidFill,
      color: fillColor,
    },
    stroke: {
      lineStrokeType: ShapeLineTypeEnum.SolidLine,
      color: strokeColor,
      width: strokeWidth,
    },
    shapeText: {
      isRichText: false,
      isHorizontal: true,
      text,
      fontFamily: options.fontFamily ?? 'Arial',
      fontSize,
      color: textColor,
    },
    textRectPadding: options.padding ?? { left: 14, right: 14, top: 16, bottom: 12 },
  };

  return {
    id,
    type: 'shape',
    shapeType: ShapeTypeEnum.Rect,
    text,
    fill: fillColor,
    stroke: strokeColor,
    strokeWidth,
    textColor,
    fontSize,
    x: left,
    y: top,
    width,
    height,
    rotation,
    transform: {
      left,
      top,
      width,
      height,
      rotation,
    },
    shapeData,
    ...(options.parentId ? { parentId: options.parentId } : {}),
    ...(options.laneId ? { laneId: options.laneId } : {}),
    ...(options.name ? { name: options.name } : {}),
    ...(options.locked !== undefined ? { locked: options.locked } : {}),
    ...(options.visible !== undefined ? { visible: options.visible, hidden: !options.visible } : {}),
    custom: {
      sticky: true,
      ...(options.custom ?? {}),
    },
  };
}

export function createBoardTextBoxShapeElement(
  options: ICreateBoardTextBoxShapeElementOptions = {}
): ICreatedBoardShapeElement {
  const id = options.id || `shape-${generateRandomId(6)}`;
  const left = options.left ?? 120;
  const top = options.top ?? 120;
  const width = options.width ?? 180;
  const height = options.height ?? 72;
  const rotation = options.rotation ?? 0;
  const shapeType = options.shapeType ?? ShapeTypeEnum.Rect;
  const fillColor = options.fillColor ?? 'transparent';
  const strokeColor = options.strokeColor ?? 'transparent';
  const strokeWidth = options.strokeWidth ?? 0;
  const text = options.text ?? '';
  const ts = options.textStyle;
  const textColor = ts?.cl?.rgb ?? '#0F172A';
  const fontSize = typeof ts?.fs === 'number' ? ts.fs : 14;
  const bold = ts?.bl === BooleanNumber.TRUE;
  const italic = ts?.it === BooleanNumber.TRUE;

  const shapeData: IBoardShapeData = {
    shapeType,
    isTextBox: options.isTextBox ?? true,
    fill:
      fillColor === 'transparent'
        ? { fillType: ShapeFillEnum.NoFill }
        : { fillType: ShapeFillEnum.SolidFill, color: fillColor },
    stroke:
      strokeWidth <= 0 || strokeColor === 'transparent'
        ? { lineStrokeType: ShapeLineTypeEnum.NoLine, width: 0 }
        : { lineStrokeType: ShapeLineTypeEnum.SolidLine, color: strokeColor, width: strokeWidth },
    shapeText: {
      isRichText: Boolean(options.textData),
      isHorizontal: true,
      text,
      ...(options.textData ? { textData: options.textData } : {}),
      fontFamily: ts?.ff ?? 'Inter',
      fontSize,
      color: textColor,
      bold,
      italic,
      ...(options.horizontalAlign !== undefined
        ? { horizontalAlign: options.horizontalAlign }
        : {}),
      ...(options.verticalAlign !== undefined ? { verticalAlign: options.verticalAlign } : {}),
      ...(options.textWrap !== undefined ? { wrapType: options.textWrap } : {}),
      ...(ts ? { textStyle: { ...ts } } : {}),
    },
    textRectPadding: options.padding ?? { left: 8, right: 8, top: 8, bottom: 8 },
  };

  return {
    id,
    type: 'shape',
    shapeType,
    text,
    fill: fillColor === 'transparent' ? '#FFFFFF' : fillColor,
    stroke: strokeColor === 'transparent' ? '#CBD5E1' : strokeColor,
    strokeWidth,
    textColor,
    fontSize,
    x: left,
    y: top,
    width,
    height,
    rotation,
    transform: {
      left,
      top,
      width,
      height,
      rotation,
    },
    shapeData,
    ...(options.parentId ? { parentId: options.parentId } : {}),
    ...(options.laneId ? { laneId: options.laneId } : {}),
    ...(options.name ? { name: options.name } : {}),
    ...(options.locked !== undefined ? { locked: options.locked } : {}),
    ...(options.visible !== undefined ? { visible: options.visible, hidden: !options.visible } : {}),
    ...(options.custom !== undefined ? { custom: options.custom } : {}),
  };
}

export function siteToLegacyPort(siteId?: number): BoardPortSide {
  switch (siteId) {
    case BoardConnectorSite.Top:
      return 'top';
    case BoardConnectorSite.Right:
      return 'right';
    case BoardConnectorSite.Bottom:
      return 'bottom';
    case BoardConnectorSite.Left:
      return 'left';
    default:
      return 'center';
  }
}

export function legacyPortToSite(port?: BoardPortSide): BoardConnectorSite {
  switch (port) {
    case 'top':
      return BoardConnectorSite.Top;
    case 'right':
      return BoardConnectorSite.Right;
    case 'bottom':
      return BoardConnectorSite.Bottom;
    case 'left':
      return BoardConnectorSite.Left;
    default:
      return BoardConnectorSite.Right;
  }
}

export function proEndpointToLegacyEndpoint(
  endpoint: IBoardProConnectorEndpoint
): IBoardConnectorEndpoint {
  if (endpoint.kind === 'free') {
    return { x: endpoint.x, y: endpoint.y };
  }
  if (endpoint.kind === 'shapeSite') {
    return {
      elementId: endpoint.shapeId,
      port: siteToLegacyPort(endpoint.connectionSiteId),
      ...(endpoint.fallbackPoint
        ? { x: endpoint.fallbackPoint.x, y: endpoint.fallbackPoint.y }
        : {}),
    };
  }
  if (endpoint.kind === 'lifeline') {
    return {
      elementId: endpoint.shapeId,
      port: 'center',
      ...(endpoint.fallbackPoint
        ? { x: endpoint.fallbackPoint.x, y: endpoint.fallbackPoint.y }
        : {}),
    };
  }
  return {
    elementId: endpoint.shapeId,
    port: 'center',
    ...(endpoint.fallbackPoint ? { x: endpoint.fallbackPoint.x, y: endpoint.fallbackPoint.y } : {}),
  };
}

export function legacyEndpointToProEndpoint(
  endpoint?: IBoardConnectorEndpoint
): IBoardProConnectorEndpoint {
  if (endpoint?.elementId) {
    return {
      kind: 'shapeSite',
      shapeId: endpoint.elementId,
      connectionSiteId: legacyPortToSite(endpoint.port),
      ...(typeof endpoint.x === 'number' && typeof endpoint.y === 'number'
        ? { fallbackPoint: { x: endpoint.x, y: endpoint.y } }
        : {}),
    };
  }
  return {
    kind: 'free',
    x: endpoint?.x ?? 0,
    y: endpoint?.y ?? 0,
  };
}

export function markerSpecToLegacyMarker(
  spec?: IBoardConnectorMarkerSpec | BoardConnectorMarkerType
): BoardConnectorMarker {
  const rawType = typeof spec === 'string' ? spec : spec?.type;
  if (!rawType || rawType === 'none') return 'none';
  if (rawType === 'filledArrow' || rawType === 'openArrow' || rawType === 'arrow') {
    return rawType;
  }
  if (rawType === 'filledTriangle' || rawType === 'openTriangle' || rawType === 'triangle') {
    return rawType;
  }
  if (rawType === 'filledDiamond') return 'filledDiamond';
  if (rawType === 'openDiamond' || rawType === 'diamond') return 'diamond';
  if (rawType === 'crowFoot' || rawType === 'crowsFootMany') return 'crowsFootMany';
  if (rawType === 'bar' || rawType === 'doubleBar' || rawType === 'crowsFootOne') {
    return 'crowsFootOne';
  }
  return rawType;
}

export function extractConnectorLabelText(content?: string | IDocumentData): string {
  if (typeof content === 'string') return content;
  if (content && typeof content === 'object' && typeof content.body?.dataStream === 'string') {
    return content.body.dataStream.replace(/\r\n/g, '').trim();
  }
  return '';
}

export function normalizeConnectorLabel(
  raw: Partial<IBoardConnectorLabel> & { content?: string | IDocumentData },
  index = 0,
  connectorId = 'connector'
): IBoardConnectorLabel {
  return {
    id: raw.id || `${connectorId}-label-${index}`,
    layout: raw.layout ?? { mode: BoardConnectorLabelSizing.AutoSize },
    content: raw.content ?? '',
    placement: raw.placement ?? {
      mode: 'auto',
      anchor: BoardConnectorLabelAnchor.Center,
      pathRatio: 0.5,
      side: BoardConnectorLabelSide.OnPath,
      orientation: BoardConnectorLabelOrientation.Horizontal,
    },
    ...(raw.style ? { style: { ...raw.style } } : {}),
  };
}

export function createBoardConnectorElement(
  options: ICreateBoardConnectorElementOptions
): ICreatedBoardConnectorElement {
  const id = options.id || `connector-${generateRandomId(6)}`;
  const routing = options.routing ?? BoardConnectorRouting.Orthogonal;
  const routingMode = options.routingMode ?? BoardConnectorRoutingMode.Auto;
  const strokeColor = options.style?.stroke ?? options.style?.color ?? '#64748B';
  const strokeWidth = options.style?.strokeWidth ?? options.style?.width ?? 1.8;
  const dashed = Boolean(options.style?.dash && options.style.dash.length > 0);

  const normalizedLabels: IBoardConnectorLabel[] = [];
  if (Array.isArray(options.labels)) {
    options.labels.forEach((lbl, idx) => {
      normalizedLabels.push(normalizeConnectorLabel(lbl, idx, id));
    });
  } else if (options.label) {
    normalizedLabels.push(normalizeConnectorLabel(options.label, 0, id));
  }

  const waypoints: IBoardConnectorWaypoint[] | undefined = options.waypoints?.map((wp, idx) => ({
    id: wp.id || `${id}-wp-${idx}`,
    x: wp.x,
    y: wp.y,
    kind: wp.kind ?? 'manual',
    ...(wp.locked !== undefined ? { locked: wp.locked } : {}),
  }));

  const normalizedStyle: IBoardConnectorStyle = {
    stroke: strokeColor,
    strokeWidth,
    ...(options.style?.opacity !== undefined ? { opacity: options.style.opacity } : {}),
    ...(options.style?.dash ? { dash: [...options.style.dash] } : {}),
    ...(options.style?.startMarker
      ? { startMarker: { ...options.style.startMarker } }
      : {}),
    ...(options.style?.endMarker
      ? { endMarker: { ...options.style.endMarker } }
      : { endMarker: { type: 'filledArrow' } }),
    ...(options.style?.cornerStyle ? { cornerStyle: options.style.cornerStyle } : {}),
    ...(options.style?.lineJump ? { lineJump: options.style.lineJump } : {}),
    ...(options.style?.animation ? { animation: { ...options.style.animation } } : {}),
  };

  const connectorData: IBoardConnectorData = {
    start: { ...options.start },
    end: { ...options.end },
    routing,
    routingMode,
    ...(waypoints && waypoints.length > 0 ? { waypoints } : {}),
    style: normalizedStyle,
    ...(normalizedLabels.length > 0 ? { labels: normalizedLabels } : {}),
  };

  const legacyFrom = proEndpointToLegacyEndpoint(options.start);
  const legacyTo = proEndpointToLegacyEndpoint(options.end);
  const x1 = legacyFrom.x ?? 0;
  const y1 = legacyFrom.y ?? 0;
  const x2 = legacyTo.x ?? x1 + 120;
  const y2 = legacyTo.y ?? y1 + 40;
  const left = Math.min(x1, x2);
  const top = Math.min(y1, y2);
  const width = Math.max(24, Math.abs(x2 - x1));
  const height = Math.max(24, Math.abs(y2 - y1));

  const routeType: BoardRouteType =
    routing === 'curve'
      ? 'curved'
      : routing === 'straight'
        ? 'straight'
        : routing === 'freePolyline'
          ? 'freePolyline'
          : 'orthogonal';

  const firstLabelText =
    normalizedLabels.length > 0 ? extractConnectorLabelText(normalizedLabels[0].content) : undefined;

  return {
    id,
    type: 'connector',
    routeType,
    from: legacyFrom,
    to: legacyTo,
    ...(waypoints && waypoints.length > 0
      ? { waypoints: waypoints.map((wp) => ({ x: wp.x, y: wp.y })) }
      : {}),
    ...(firstLabelText ? { label: firstLabelText } : {}),
    stroke: strokeColor,
    strokeWidth,
    dashed,
    startMarker: markerSpecToLegacyMarker(normalizedStyle.startMarker),
    endMarker: markerSpecToLegacyMarker(normalizedStyle.endMarker),
    x: left,
    y: top,
    width,
    height,
    rotation: 0,
    transform: {
      left,
      top,
      width,
      height,
      rotation: 0,
    },
    connectorData,
    ...(options.parentId ? { parentId: options.parentId } : {}),
    ...(options.laneId ? { laneId: options.laneId } : {}),
    ...(options.name ? { name: options.name } : {}),
    ...(options.locked !== undefined ? { locked: options.locked } : {}),
    ...(options.visible !== undefined ? { visible: options.visible, hidden: !options.visible } : {}),
    ...(options.custom !== undefined ? { custom: options.custom } : {}),
  };
}

export function isContainerLikeElement(el?: IBoardElement | null): boolean {
  if (!el) return false;
  return (
    el.type === 'container' ||
    el.type === 'frame' ||
    el.type === 'swimlane' ||
    el.type === 'group'
  );
}

export function isSpatialParentLink(
  el: IBoardElement,
  elements: Record<string, IBoardElement>
): boolean {
  if (!el.parentId || el.type === 'mindmap') return false;
  const parent = elements[el.parentId];
  return isContainerLikeElement(parent);
}

export function resolveElementWorldPosition(
  el: IBoardElement,
  elements: Record<string, IBoardElement>,
  visited: Set<string> = new Set()
): { x: number; y: number } {
  if (!isSpatialParentLink(el, elements) || !el.parentId || visited.has(el.id)) {
    const baseX = typeof el.x === 'number' ? el.x : (el.transform?.left ?? 0);
    const baseY = typeof el.y === 'number' ? el.y : (el.transform?.top ?? 0);
    return { x: baseX, y: baseY };
  }
  const parent = elements[el.parentId];
  if (!parent) {
    return { x: el.x, y: el.y };
  }
  const nextVisited = new Set(visited);
  nextVisited.add(el.id);
  const parentWorld = resolveElementWorldPosition(parent, elements, nextVisited);
  const localLeft = typeof el.transform?.left === 'number' ? el.transform.left : el.x;
  const localTop = typeof el.transform?.top === 'number' ? el.transform.top : el.y;
  return {
    x: parentWorld.x + localLeft,
    y: parentWorld.y + localTop,
  };
}

export function normalizeBoardSearchText(raw: string): string {
  return String(raw ?? '')
    .replace(/\s+/g, ' ')
    .trim();
}

function collectContainerDescendantIdsInMap(
  containerId: string,
  elements: Record<string, IBoardElement>
): string[] {
  const result: string[] = [];
  const visited = new Set<string>([containerId]);
  const walk = (pid: string): void => {
    for (const el of Object.values(elements)) {
      if (el && el.parentId === pid && isSpatialParentLink(el, elements) && !visited.has(el.id)) {
        visited.add(el.id);
        result.push(el.id);
        if (isContainerLikeElement(el)) {
          walk(el.id);
        }
      }
    }
  };
  walk(containerId);
  return result;
}

export function resolveContainerAtPoint(
  snapshotOrElements: Pick<IBoardUnitData, 'elements' | 'elementOrder'> | Record<string, IBoardElement>,
  point: { x: number; y: number },
  options?: {
    excludeIds?: readonly string[];
    elementOrder?: readonly string[];
    onlySpatialContainers?: boolean;
  }
): IBoardElement | null {
  const isSnap =
    'elements' in snapshotOrElements &&
    typeof snapshotOrElements.elements === 'object' &&
    snapshotOrElements.elements !== null &&
    !('type' in snapshotOrElements);
  const elements = isSnap
    ? (snapshotOrElements as Pick<IBoardUnitData, 'elements' | 'elementOrder'>).elements
    : (snapshotOrElements as Record<string, IBoardElement>);
  const order =
    options?.elementOrder ??
    (isSnap
      ? (snapshotOrElements as Pick<IBoardUnitData, 'elements' | 'elementOrder'>).elementOrder
      : undefined) ??
    Object.keys(elements);

  const ordered: IBoardElement[] = [];
  const seen = new Set<string>();
  for (const id of order) {
    const el = elements[id];
    if (el && !seen.has(id)) {
      seen.add(id);
      ordered.push(el);
    }
  }
  for (const [id, el] of Object.entries(elements)) {
    if (el && !seen.has(id)) {
      seen.add(id);
      ordered.push(el);
    }
  }

  const exclude = new Set(options?.excludeIds ?? []);
  for (let i = ordered.length - 1; i >= 0; i -= 1) {
    const el = ordered[i];
    if (!isContainerLikeElement(el) || el.hidden || exclude.has(el.id)) continue;
    if (options?.onlySpatialContainers && el.type !== 'container' && el.type !== 'swimlane') {
      continue;
    }
    if (
      el.type === 'container' &&
      (el.containerData?.collapsed ||
        el.containerData?.behavior?.acceptsChildren === false ||
        el.containerData?.behavior?.membershipLocked ||
        el.containerData?.capturePolicy?.enabled === false)
    ) {
      continue;
    }
    const world = resolveElementWorldPosition(el, elements);
    if (
      point.x >= world.x &&
      point.x <= world.x + el.width &&
      point.y >= world.y &&
      point.y <= world.y + el.height
    ) {
      return el;
    }
  }
  return null;
}

export function resolveDropTargetAtPoint(
  snapshotOrElements: Pick<IBoardUnitData, 'elements' | 'elementOrder'> | Record<string, IBoardElement>,
  point: { x: number; y: number },
  options?: {
    draggedElementIds?: readonly string[];
    elementOrder?: readonly string[];
    onlySpatialContainers?: boolean;
  }
): { containerId: string; laneId?: string } | null {
  const isSnap =
    'elements' in snapshotOrElements &&
    typeof snapshotOrElements.elements === 'object' &&
    snapshotOrElements.elements !== null &&
    !('type' in snapshotOrElements);
  const elements = isSnap
    ? (snapshotOrElements as Pick<IBoardUnitData, 'elements' | 'elementOrder'>).elements
    : (snapshotOrElements as Record<string, IBoardElement>);

  const exclude = new Set<string>();
  for (const did of options?.draggedElementIds ?? []) {
    exclude.add(did);
    for (const desc of collectContainerDescendantIdsInMap(did, elements)) {
      exclude.add(desc);
    }
  }

  const container = resolveContainerAtPoint(snapshotOrElements, point, {
    excludeIds: Array.from(exclude),
    elementOrder: options?.elementOrder,
    onlySpatialContainers: options?.onlySpatialContainers,
  });
  if (!container) return null;

  const containerWorld = resolveElementWorldPosition(container, elements);

  if (
    container.type === 'container' &&
    container.containerData?.kind === BoardContainerKind.Swimlane &&
    container.containerData.swimlane
  ) {
    const sw = container.containerData.swimlane;
    const headerH = sw.headerSize ?? container.containerData.headerSize ?? 40;
    const collapsedSize = sw.collapsedLaneSize ?? 36;
    const lanes = [...sw.lanes].sort((a, b) => a.order - b.order);
    const totalSpan = Math.max(
      1,
      lanes.reduce((s, l) => s + (l.collapsed ? collapsedSize : l.size), 0)
    );
    if (sw.orientation === 'vertical') {
      let cursorX = containerWorld.x;
      for (const lane of lanes) {
        const w = ((lane.collapsed ? collapsedSize : lane.size) / totalSpan) * container.width;
        if (point.x >= cursorX && point.x <= cursorX + w) {
          return { containerId: container.id, laneId: lane.id };
        }
        cursorX += w;
      }
    } else {
      const bodyH = Math.max(1, container.height - headerH);
      let cursorY = containerWorld.y + headerH;
      for (const lane of lanes) {
        const h = ((lane.collapsed ? collapsedSize : lane.size) / totalSpan) * bodyH;
        if (point.y >= cursorY && point.y <= cursorY + h) {
          return { containerId: container.id, laneId: lane.id };
        }
        cursorY += h;
      }
    }
  }

  return { containerId: container.id };
}

export function extractElementPlainText(el: IBoardElement): string {
  switch (el.type) {
    case 'shape':
      return el.shapeData?.shapeText?.text ?? el.text ?? '';
    case 'sticky':
      return el.shapeData?.shapeText?.text ?? el.text ?? '';
    case 'text':
      if (typeof el.text === 'string' && el.text.length > 0) return el.text;
      if (el.textData?.body?.dataStream) {
        return el.textData.body.dataStream.replace(/\r\n/g, '').trim();
      }
      return '';
    case 'container':
      return el.containerData?.title ?? el.title ?? '';
    case 'frame':
    case 'swimlane':
      return el.title ?? '';
    case 'mindmap':
      return el.text ?? '';
    case 'entityCard':
      return el.title ?? '';
    case 'table':
      return [
        el.title ?? '',
        ...(el.headers ?? []),
        ...(el.rows ?? []).flatMap((r) => r),
      ]
        .filter(Boolean)
        .join(' ');
    case 'chart':
      return el.title ?? '';
    case 'connector':
      if (el.connectorData?.labels?.length) {
        return el.connectorData.labels
          .map((l) => extractConnectorLabelText(l.content))
          .filter(Boolean)
          .join(' ');
      }
      return el.label ?? '';
    case 'latex':
      return el.latex ?? '';
    case 'placeholder':
      return el.text ?? el.placeholder?.defaultText ?? '';
    default:
      return el.name ?? '';
  }
}

export function syncElementInternalPayloads(el: IBoardElement): void {
  if (el.visible !== undefined && el.hidden === undefined) {
    el.hidden = !el.visible;
  } else if (el.hidden !== undefined && el.visible === undefined) {
    el.visible = !el.hidden;
  }

  if (el.type === 'shape') {
    const sd = el.shapeData;
    if (sd) {
      if (sd.shapeType) {
        el.shapeType = sd.shapeType;
      }
      if (sd.fill) {
        if (sd.fill.fillType === ShapeFillEnum.NoFill) {
          el.fill = 'transparent';
        } else if (sd.fill.color) {
          el.fill = sd.fill.color;
        }
      }
      if (sd.stroke) {
        if (sd.stroke.lineStrokeType === ShapeLineTypeEnum.NoLine) {
          el.strokeWidth = 0;
        } else {
          if (sd.stroke.color) el.stroke = sd.stroke.color;
          if (typeof sd.stroke.width === 'number') el.strokeWidth = sd.stroke.width;
          if (sd.stroke.dashType && sd.stroke.dashType !== ShapeLineDashEnum.Solid) {
            el.dashed = true;
          }
        }
      }
      if (sd.shapeText) {
        if (typeof sd.shapeText.text === 'string') {
          el.text = sd.shapeText.text;
        } else if (sd.shapeText.textData?.body?.dataStream) {
          el.text = sd.shapeText.textData.body.dataStream.replace(/\r\n/g, '').trim();
        }
        if (sd.shapeText.color) {
          el.textColor = sd.shapeText.color;
        }
        if (typeof sd.shapeText.fontSize === 'number') {
          el.fontSize = sd.shapeText.fontSize;
        }
      }
    } else {
      el.shapeData = {
        shapeType: el.shapeType,
        fill:
          el.fill === 'transparent'
            ? { fillType: ShapeFillEnum.NoFill }
            : { fillType: ShapeFillEnum.SolidFill, color: el.fill },
        stroke:
          el.strokeWidth <= 0
            ? { lineStrokeType: ShapeLineTypeEnum.NoLine, width: 0 }
            : {
                lineStrokeType: ShapeLineTypeEnum.SolidLine,
                color: el.stroke,
                width: el.strokeWidth,
                ...(el.dashed
                  ? { dashType: ShapeLineDashEnum.Dash }
                  : { dashType: ShapeLineDashEnum.Solid }),
              },
        shapeText: {
          isRichText: false,
          isHorizontal: true,
          text: el.text,
          color: el.textColor,
          fontSize: el.fontSize ?? 13,
        },
      };
    }
  } else if (el.type === 'container') {
    const cd = el.containerData;
    if (cd) {
      el.title = cd.title ?? el.title ?? 'Container';
      if (cd.shapeData?.fill?.color) {
        el.backgroundColor = cd.shapeData.fill.color;
      }
      if (cd.shapeData?.stroke?.color) {
        el.borderColor = cd.shapeData.stroke.color;
      }
    }
  } else if (el.type === 'swimlane') {
    el.lanes = (el.lanes ?? []).map((lane, idx) => ({
      ...lane,
      order: typeof lane.order === 'number' ? lane.order : idx,
      size: typeof lane.size === 'number' ? lane.size : 140,
    }));
  } else if (el.type === 'connector') {
    if (el.connectorData) {
      const cd = el.connectorData;
      el.from = proEndpointToLegacyEndpoint(cd.start);
      el.to = proEndpointToLegacyEndpoint(cd.end);
      el.routeType =
        cd.routing === 'curve'
          ? 'curved'
          : cd.routing === 'straight'
            ? 'straight'
            : cd.routing === 'freePolyline'
              ? 'freePolyline'
              : 'orthogonal';
      if (cd.style?.stroke || cd.style?.color) {
        el.stroke = cd.style.stroke ?? cd.style.color ?? el.stroke;
      }
      if (typeof cd.style?.strokeWidth === 'number' || typeof cd.style?.width === 'number') {
        el.strokeWidth = cd.style.strokeWidth ?? cd.style.width ?? el.strokeWidth;
      }
      if (cd.style?.dash) {
        el.dashed = cd.style.dash.length > 0;
      }
      if (cd.style?.startMarker) {
        el.startMarker = markerSpecToLegacyMarker(cd.style.startMarker);
      }
      if (cd.style?.endMarker) {
        el.endMarker = markerSpecToLegacyMarker(cd.style.endMarker);
      }
      if (cd.waypoints && cd.waypoints.length > 0) {
        el.waypoints = cd.waypoints.map((wp) => ({ x: wp.x, y: wp.y }));
      }
      if (cd.labels && cd.labels.length > 0) {
        el.label = extractConnectorLabelText(cd.labels[0].content);
      } else {
        delete el.label;
      }
    } else {
      el.connectorData = {
        start: legacyEndpointToProEndpoint(el.from),
        end: legacyEndpointToProEndpoint(el.to),
        routing:
          el.routeType === 'curved' || el.routeType === 'curve'
            ? BoardConnectorRouting.Curve
            : el.routeType === 'straight'
              ? BoardConnectorRouting.Straight
              : el.routeType === 'freePolyline'
                ? BoardConnectorRouting.FreePolyline
                : BoardConnectorRouting.Orthogonal,
        routingMode: BoardConnectorRoutingMode.Auto,
        ...(el.waypoints && el.waypoints.length > 0
          ? {
              waypoints: el.waypoints.map((wp, idx) => ({
                id: `${el.id}-wp-${idx}`,
                x: wp.x,
                y: wp.y,
                kind: 'manual' as const,
              })),
            }
          : {}),
        style: {
          stroke: el.stroke,
          strokeWidth: el.strokeWidth,
          ...(el.dashed ? { dash: [6, 4] } : {}),
          ...(el.startMarker && el.startMarker !== 'none'
            ? { startMarker: { type: el.startMarker } }
            : {}),
          ...(el.endMarker && el.endMarker !== 'none'
            ? { endMarker: { type: el.endMarker } }
            : {}),
        },
        ...(el.label
          ? {
              labels: [normalizeConnectorLabel({ content: el.label }, 0, el.id)],
            }
          : {}),
      };
    }
  } else if (el.type === 'image') {
    if (el.source && !el.src) {
      el.src = el.source;
    } else if (el.src && !el.source) {
      el.source = el.src;
    }
  }
}

/**
 * Synchronizes `transform` (local when `parentId` points to a container, world otherwise),
 * world `x, y, width, height, rotation`, internal Pro payloads, and `pages[activePageId]`
 * across the entire board snapshot.
 */
export function syncBoardSnapshotHierarchy(
  snapshot: IBoardUnitData,
  options?: { preferWorldIds?: Set<string> }
): IBoardUnitData {
  const elements = snapshot.elements;
  const preferWorldIds = options?.preferWorldIds;

  // Ensure every element has normalized internal payloads and baseline transform/dimensions
  for (const el of Object.values(elements)) {
    if (!el) continue;
    syncElementInternalPayloads(el);
    const tf = el.transform;
    const width =
      typeof tf?.width === 'number' && !preferWorldIds?.has(el.id)
        ? tf.width
        : typeof el.width === 'number'
          ? el.width
          : tf?.width ?? 120;
    const height =
      typeof tf?.height === 'number' && !preferWorldIds?.has(el.id)
        ? tf.height
        : typeof el.height === 'number'
          ? el.height
          : tf?.height ?? 80;
    const rotation =
      typeof tf?.rotation === 'number' && !preferWorldIds?.has(el.id)
        ? tf.rotation
        : typeof el.rotation === 'number'
          ? el.rotation
          : tf?.rotation ?? 0;

    el.width = width;
    el.height = height;
    el.rotation = rotation;
    if (!el.transform) {
      el.transform = {
        left: el.x,
        top: el.y,
        width,
        height,
        rotation,
      };
    } else {
      el.transform.width = width;
      el.transform.height = height;
      el.transform.rotation = rotation;
    }
  }

  // Resolve world coordinates recursively from parent -> child
  const resolved = new Set<string>();
  const visiting = new Set<string>();

  const resolveElementCoords = (id: string): void => {
    if (resolved.has(id) || visiting.has(id)) return;
    const el = elements[id];
    if (!el) return;
    visiting.add(id);

    if (isSpatialParentLink(el, elements)) {
      const parentId = el.parentId!;
      resolveElementCoords(parentId);
      const parent = elements[parentId];
      if (parent) {
        if (preferWorldIds?.has(id)) {
          const localLeft = el.x - parent.x;
          const localTop = el.y - parent.y;
          el.transform = {
            ...el.transform,
            left: localLeft,
            top: localTop,
            width: el.width,
            height: el.height,
            rotation: el.rotation ?? 0,
          };
        } else {
          const localLeft =
            typeof el.transform?.left === 'number' ? el.transform.left : el.x - parent.x;
          const localTop =
            typeof el.transform?.top === 'number' ? el.transform.top : el.y - parent.y;
          el.transform = {
            ...el.transform,
            left: localLeft,
            top: localTop,
            width: el.width,
            height: el.height,
            rotation: el.rotation ?? 0,
          };
          el.x = parent.x + localLeft;
          el.y = parent.y + localTop;
        }
      }
    } else {
      if (preferWorldIds?.has(id) || typeof el.transform?.left !== 'number') {
        el.transform = {
          ...el.transform,
          left: el.x,
          top: el.y,
          width: el.width,
          height: el.height,
          rotation: el.rotation ?? 0,
        };
      } else {
        el.x = el.transform.left!;
        el.y = typeof el.transform.top === 'number' ? el.transform.top : el.y;
        el.transform = {
          ...el.transform,
          left: el.x,
          top: el.y,
          width: el.width,
          height: el.height,
          rotation: el.rotation ?? 0,
        };
      }
    }

    visiting.delete(id);
    resolved.add(id);
  };

  for (const id of Object.keys(elements)) {
    resolveElementCoords(id);
  }

  // Sync connectors' bounding boxes to their endpoint world coords when bound
  for (const el of Object.values(elements)) {
    if (!el || el.type !== 'connector') continue;
    const fromEl = el.from?.elementId ? elements[el.from.elementId] : undefined;
    const toEl = el.to?.elementId ? elements[el.to.elementId] : undefined;
    if (fromEl || toEl) {
      const x1 = fromEl ? fromEl.x + fromEl.width / 2 : el.from?.x ?? el.x;
      const y1 = fromEl ? fromEl.y + fromEl.height / 2 : el.from?.y ?? el.y;
      const x2 = toEl ? toEl.x + toEl.width / 2 : el.to?.x ?? el.x + el.width;
      const y2 = toEl ? toEl.y + toEl.height / 2 : el.to?.y ?? el.y + el.height;
      el.x = Math.min(x1, x2);
      el.y = Math.min(y1, y2);
      el.width = Math.max(12, Math.abs(x2 - x1));
      el.height = Math.max(12, Math.abs(y2 - y1));
      el.transform = {
        ...el.transform,
        left: el.x,
        top: el.y,
        width: el.width,
        height: el.height,
        rotation: 0,
      };
    }
  }

  // Synchronize Pro IBoardData multi-page envelope (`pages`, `pageOrder`, `activePageId`, `defaultPageSize`, `appVersion`)
  if (!snapshot.appVersion) {
    snapshot.appVersion = '1.6.3';
  }
  if (!snapshot.defaultPageSize) {
    snapshot.defaultPageSize = {
      width: 1920,
      height: 1080,
      preset: BoardPageSizePreset.WideScreen16By9,
    };
  }
  const activePageId =
    snapshot.activePageId ||
    snapshot.pageOrder?.[0] ||
    `${snapshot.id || 'board'}-page-1`;
  snapshot.activePageId = activePageId;
  if (!snapshot.pageOrder || snapshot.pageOrder.length === 0) {
    snapshot.pageOrder = [activePageId];
  } else if (!snapshot.pageOrder.includes(activePageId)) {
    snapshot.pageOrder = [activePageId, ...snapshot.pageOrder];
  }
  if (!snapshot.pages) {
    snapshot.pages = {};
  }
  const existingPage: Partial<IBoardPage> | undefined = snapshot.pages[activePageId];
  const effectiveBackground =
    snapshot.background ??
    existingPage?.background ??
    (snapshot.backgroundColor
      ? {
          type: BoardBackgroundType.Solid,
          color: snapshot.backgroundColor,
        }
      : { type: BoardBackgroundType.None });
  snapshot.background = effectiveBackground;

  snapshot.pages[activePageId] = {
    id: activePageId,
    pageType: existingPage?.pageType ?? BoardPageType.Page,
    name: existingPage?.name ?? snapshot.name ?? 'Page 1',
    pageSize: existingPage?.pageSize ?? { ...snapshot.defaultPageSize },
    background: effectiveBackground,
    elementOrder: [...snapshot.elementOrder],
    elements: { ...snapshot.elements },
    visible: existingPage?.visible ?? true,
    ...(existingPage?.themeId ? { themeId: existingPage.themeId } : {}),
    ...(existingPage?.custom !== undefined ? { custom: existingPage.custom } : {}),
  };

  return snapshot;
}
