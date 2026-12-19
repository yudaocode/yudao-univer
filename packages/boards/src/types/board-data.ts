import type { IDocumentData, ImageSourceType } from '@univerjs/core';
import { generateRandomId } from '@univerjs/core';
import {
  BoardBackgroundType,
  BoardContainerKind,
  type BoardCustomShapeType,
  BoardElementType,
  type BoardInkTool,
  BoardPageSizePreset,
  BoardPageType,
  type BoardSequenceShapeType,
  ShapeFillEnum,
  ShapeLineTypeEnum,
  ShapeTypeEnum,
} from './board-pro-enums';
import type {
  IInkBrushModel,
  IInkPenModel,
} from '../utils/ink-bezier-engine';
import type {
  BoardConnectorMarkerType,
  BoardCustomData,
  BoardElementManagedBy,
  BoardElementRole,
  BoardMediaType,
  IBoardBackgroundData,
  IBoardChartDataPayload,
  IBoardConnectorData,
  IBoardContainerData,
  IBoardElementTransform,
  IBoardHeaderFooterData,
  IBoardInkStrokePoint,
  IBoardMindMapMetadata,
  IBoardPageSize,
  IBoardPlaceholderData,
  IBoardPlaceholderStyle,
  IBoardSettings,
  IBoardShapeData,
  IBoardTableData,
  IBoardTextStyle,
  IBoardThemeData,
  IBoardTransitionData,
  IShapeLineStyle,
} from './board-pro-types';

export { BoardElementType };

export type BoardGridStyle = 'dots' | 'lines' | 'none';

export interface IBoardViewport {
  panX: number;
  panY: number;
  zoom: number;
}

export type BoardStickyColor =
  | 'yellow'
  | 'pink'
  | 'blue'
  | 'green'
  | 'purple'
  | 'orange'
  | 'mint'
  | 'gray';

export interface IBoardStickyColorSpec {
  fill: string;
  border: string;
  text: string;
  badgeFill: string;
}

export const BOARD_STICKY_PALETTE: Record<BoardStickyColor, IBoardStickyColorSpec> = {
  yellow: { fill: '#FEF3C7', border: '#F59E0B', text: '#451A03', badgeFill: '#FDE68A' },
  pink: { fill: '#FCE7F3', border: '#EC4899', text: '#500724', badgeFill: '#FBCFE8' },
  blue: { fill: '#DBEAFE', border: '#3B82F6', text: '#1E3A8A', badgeFill: '#BFDBFE' },
  green: { fill: '#DCFCE7', border: '#22C55E', text: '#14532D', badgeFill: '#BBF7D0' },
  purple: { fill: '#F3E8FF', border: '#A855F7', text: '#3B0764', badgeFill: '#E9D5FF' },
  orange: { fill: '#FFEDD5', border: '#F97316', text: '#431407', badgeFill: '#FED7AA' },
  mint: { fill: '#CCFBF1', border: '#14B8A6', text: '#134E4A', badgeFill: '#99F6E4' },
  gray: { fill: '#F1F5F9', border: '#64748B', text: '#1E293B', badgeFill: '#E2E8F0' },
};

export function resolveStickyPalette(color?: string): IBoardStickyColorSpec {
  if (color && color in BOARD_STICKY_PALETTE) {
    return BOARD_STICKY_PALETTE[color as BoardStickyColor];
  }
  if (color && color.startsWith('#')) {
    return {
      fill: color,
      border: '#64748B',
      text: '#1E293B',
      badgeFill: 'rgba(15, 23, 42, 0.08)',
    };
  }
  return BOARD_STICKY_PALETTE.yellow;
}

export type BoardShapeType =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'diamond'
  | 'parallelogram'
  | 'cylinder'
  | 'hexagon'
  | 'cloud'
  | 'document'
  | 'actor'
  | 'callout'
  | ShapeTypeEnum
  | BoardCustomShapeType
  | BoardSequenceShapeType
  | (string & {});

export type BoardRouteType = 'straight' | 'orthogonal' | 'curved' | 'curve' | 'freePolyline';

export type BoardPortSide = 'top' | 'right' | 'bottom' | 'left' | 'center';

export type BoardConnectorMarker =
  | 'none'
  | 'arrow'
  | 'diamond'
  | 'filledDiamond'
  | 'triangle'
  | 'crowsFootOne'
  | 'crowsFootMany'
  | BoardConnectorMarkerType;

export type BoardMindmapDirection = 'right' | 'left' | 'both';

export type BoardEntityCardKind = 'erd' | 'uml' | 'kanbanCard';

export type BoardChartType =
  | 'bar'
  | 'column'
  | 'stackedBar'
  | 'line'
  | 'area'
  | 'pie'
  | 'doughnut'
  | 'donut'
  | 'radar'
  | 'scatter'
  | 'bubble'
  | 'funnel'
  | 'waterfall'
  | 'treemap'
  | 'gauge'
  | 'heatmap'
  | 'sankey'
  | (string & {});

export const BOARD_CHART_TYPES: readonly BoardChartType[] = [
  'bar',
  'column',
  'stackedBar',
  'line',
  'area',
  'pie',
  'doughnut',
  'radar',
  'scatter',
  'bubble',
  'funnel',
  'waterfall',
  'treemap',
  'gauge',
  'heatmap',
  'sankey',
] as const;

export interface IBoardElementBase {
  id: string;
  type: BoardElementType;
  x: number;
  y: number;
  width: number;
  height: number;
  transform?: IBoardElementTransform;
  parentId?: string;
  laneId?: string;
  role?: BoardElementRole;
  managedBy?: BoardElementManagedBy;
  name?: string;
  description?: string;
  visible?: boolean;
  selectable?: boolean;
  rotation?: number;
  locked?: boolean;
  hidden?: boolean;
  frameId?: string;
  opacity?: number;
  metadata?: Record<string, unknown>;
  custom?: BoardCustomData;
}

export interface IBoardContainerElement extends IBoardElementBase {
  type: 'container';
  transform: IBoardElementTransform;
  containerData: IBoardContainerData;
  title?: string;
  backgroundColor?: string;
  borderColor?: string;
}

export interface IBoardGroupElement extends IBoardElementBase {
  type: 'group';
  children: string[];
}

export interface IBoardPlaceholderElement extends IBoardElementBase {
  type: 'placeholder';
  placeholder: IBoardPlaceholderData;
  text?: string;
  style?: IBoardPlaceholderStyle;
}

export interface IBoardMediaElement extends IBoardElementBase {
  type: 'media';
  mediaType: BoardMediaType;
  source: string;
  poster?: string;
}

export interface IBoardDiagramElement extends IBoardElementBase {
  type: 'diagram';
  diagramType?: string;
  data?: Record<string, unknown>;
}

export interface IBoardBreakoutGroup {
  groupName: string;
  assigneeNames: string[];
  durationSeconds?: number;
  lockedToAssignees?: boolean;
}

export interface IBoardFrameElement extends IBoardElementBase {
  type: 'frame';
  title: string;
  backgroundColor?: string;
  borderColor?: string;
  locked?: boolean;
  breakoutGroup?: IBoardBreakoutGroup;
  presenterNotes?: string;
  concealed?: boolean;
}

export interface IBoardSwimlaneItem {
  id: string;
  title: string;
  size: number;
  order?: number;
  minSize?: number;
  locked?: boolean;
  collapsed?: boolean;
  color?: string;
  titleStyle?: IBoardTextStyle;
}

export interface IBoardSwimlaneElement extends IBoardElementBase {
  type: 'swimlane';
  title: string;
  orientation: 'horizontal' | 'vertical';
  lanes: IBoardSwimlaneItem[];
  backgroundColor?: string;
  borderColor?: string;
  headerSize?: number;
  containerData?: IBoardContainerData;
}

export interface IBoardStickyElement extends IBoardElementBase {
  type: 'sticky';
  text: string;
  color: BoardStickyColor | string;
  author?: string;
  authorId?: string;
  votes: string[];
  tags?: string[];
  shapeData?: IBoardShapeData;
}

export interface IBoardShapeElement extends IBoardElementBase {
  type: 'shape';
  shapeType: BoardShapeType;
  text: string;
  fill: string;
  stroke: string;
  strokeWidth: number;
  textColor: string;
  rotation?: number;
  dashed?: boolean;
  fontSize?: number;
  shapeData?: IBoardShapeData;
  textResizeReferenceSize?: { width: number; height: number };
}

export interface IBoardTextElement extends IBoardElementBase {
  type: 'text';
  text: string;
  fontSize: number;
  fontWeight: 'normal' | 'bold' | number;
  color: string;
  align: 'left' | 'center' | 'right';
  textStyle?: IBoardTextStyle;
  textData?: IDocumentData;
}

export interface IBoardConnectorEndpoint {
  elementId?: string;
  port?: BoardPortSide;
  x?: number;
  y?: number;
}

export interface IBoardConnectorElement extends IBoardElementBase {
  type: 'connector';
  routeType: BoardRouteType;
  from?: IBoardConnectorEndpoint;
  to?: IBoardConnectorEndpoint;
  waypoints?: Array<{ x: number; y: number }>;
  label?: string;
  stroke: string;
  strokeWidth: number;
  dashed?: boolean;
  startMarker?: BoardConnectorMarker;
  endMarker?: BoardConnectorMarker;
  connectorData?: IBoardConnectorData;
}

export interface IBoardInkPoint {
  x: number;
  y: number;
  pressure?: number;
}

export interface IBoardInkElement extends IBoardElementBase {
  type: 'ink';
  points: IBoardInkPoint[];
  stroke: string;
  strokeWidth: number;
  opacity: number;
  tool?: BoardInkTool;
  closed?: boolean;
  strokePoints?: IBoardInkStrokePoint[];
  penModel?: IInkPenModel;
  brushModel?: IInkBrushModel;
  pathData?: string;
}

export interface IBoardMindmapElement extends IBoardElementBase {
  type: 'mindmap';
  text: string;
  parentId?: string;
  collapsed?: boolean;
  branchColor?: string;
  direction?: BoardMindmapDirection;
  fill?: string;
  textColor?: string;
}

export interface IBoardEntityField {
  name: string;
  type: string;
  pk?: boolean;
  fk?: boolean;
  visibility?: '+' | '-' | '#';
}

export interface IBoardEntityCardElement extends IBoardElementBase {
  type: 'entityCard';
  cardKind: BoardEntityCardKind;
  title: string;
  stereotype?: string;
  fields: IBoardEntityField[];
  methods?: string[];
  headerColor?: string;
  assignee?: string;
  statusTag?: string;
}

export interface IBoardTableElement extends IBoardElementBase {
  type: 'table';
  tableId?: string;
  title?: string;
  headers: string[];
  rows: string[][];
  headerFill?: string;
  borderColor?: string;
  tableData?: IBoardTableData;
  placeholder?: IBoardPlaceholderData;
}

export interface IBoardChartSeries {
  name: string;
  values: number[];
  color?: string;
}

export interface IBoardChartElement extends IBoardElementBase {
  type: 'chart';
  chartId?: string;
  chartType: BoardChartType;
  title: string;
  subtitle?: string;
  categories: string[];
  series: IBoardChartSeries[];
  chartData?: IBoardChartDataPayload;
  chartConfig?: Record<string, unknown>;
  placeholder?: IBoardPlaceholderData;
  stroke?: IShapeLineStyle;
}

export interface IBoardImageElement extends IBoardElementBase {
  type: 'image';
  src: string;
  source?: string;
  imageSourceType?: ImageSourceType;
  caption?: string;
  fit?: 'contain' | 'cover';
  resourceUri?: string;
  crop?: {
    left?: number;
    top?: number;
    right?: number;
    bottom?: number;
  };
  prstGeom?: ShapeTypeEnum;
  adjustValues?: Record<string, number>;
}

export interface IBoardLatexElement extends IBoardElementBase {
  type: 'latex';
  latex: string;
  displayMode?: boolean;
  fontSize?: number;
  color?: string;
  backgroundColor?: string;
  borderColor?: string;
}

export type IBoardElement =
  | IBoardContainerElement
  | IBoardGroupElement
  | IBoardPlaceholderElement
  | IBoardMediaElement
  | IBoardDiagramElement
  | IBoardFrameElement
  | IBoardSwimlaneElement
  | IBoardStickyElement
  | IBoardShapeElement
  | IBoardTextElement
  | IBoardConnectorElement
  | IBoardInkElement
  | IBoardMindmapElement
  | IBoardEntityCardElement
  | IBoardTableElement
  | IBoardChartElement
  | IBoardImageElement
  | IBoardLatexElement;

export type IBoardPageElement = IBoardElement;

export interface IBoardPage {
  id: string;
  pageType: BoardPageType;
  name: string;
  themeId?: string;
  pageSize?: IBoardPageSize;
  background?: IBoardBackgroundData;
  headerFooter?: IBoardHeaderFooterData;
  showMasterSp?: boolean;
  elementOrder: string[];
  elements: Record<string, IBoardPageElement>;
  visible?: boolean;
  custom?: BoardCustomData;
}

export interface IBoardCommentReply {
  id: string;
  author: string;
  text: string;
  createdAt: number;
}

export interface IBoardCommentPin {
  id: string;
  x: number;
  y: number;
  author: string;
  text: string;
  createdAt: number;
  resolved?: boolean;
  elementId?: string;
  replies?: IBoardCommentReply[];
}

export interface IBoardBrainstormConfig {
  active: boolean;
  hideAuthorNames?: boolean;
  revealed?: boolean;
  facilitatorId?: string;
}

export interface IBoardVotingSession {
  id: string;
  title: string;
  active: boolean;
  maxVotesPerUser: number;
  allowMultiplePerSticky?: boolean;
  targetFrameId?: string;
  votesByUser: Record<string, string[]>;
  startedAt: string;
  endedAt?: string;
}

export interface IBoardVotingLeaderboardEntry {
  rank: number;
  elementId: string;
  text: string;
  voteCount: number;
  frameTitle: string;
  color: BoardStickyColor | string;
  author?: string;
}

export interface IBoardPermissionConfig {
  readOnly?: boolean;
  lockedElementIds?: string[];
  frameEditors?: Record<string, string[]>;
  points?: Record<string, boolean>;
  objectPermissions?: Record<string, { editable: boolean }>;
}

export interface IBoardResourceEntry {
  id?: string;
  name: string;
  data: string;
}

export interface IBoardUnitData {
  id: string;
  name: string;
  rev: number;
  appVersion?: string;
  locale?: string;
  defaultPageSize?: IBoardPageSize;
  pageOrder?: string[];
  pages?: Record<string, IBoardPage>;
  activePageId?: string;
  slideOrder?: string[];
  slides?: Record<string, IBoardPage>;
  masterPageOrder?: string[];
  masterPages?: Record<string, IBoardPage>;
  layoutPageOrder?: string[];
  layoutPages?: Record<string, IBoardPage>;
  handoutMasterPageOrder?: string[];
  handoutMasterPages?: Record<string, IBoardPage>;
  notesMasterPageOrder?: string[];
  notesMasterPages?: Record<string, IBoardPage>;
  activeSlideId?: string;
  transitionRecords?: Record<string, IBoardTransitionData>;
  slideTransitionRefs?: Record<string, string>;
  theme?: IBoardThemeData;
  themes?: Record<string, IBoardThemeData>;
  zoomRatio?: number;
  resources?: IBoardResourceEntry[];
  custom?: BoardCustomData;
  background?: IBoardBackgroundData;
  mindMaps?: Record<string, IBoardMindMapMetadata>;
  settings?: IBoardSettings;
  viewport: IBoardViewport;
  gridStyle: BoardGridStyle;
  backgroundColor: string;
  snapToGrid?: boolean;
  elementOrder: string[];
  elements: Record<string, IBoardElement>;
  frameOrder: string[];
  comments: IBoardCommentPin[];
  brainstorm?: IBoardBrainstormConfig;
  votingSession?: IBoardVotingSession;
  permissions?: IBoardPermissionConfig;
}

export type IBoardData = IBoardUnitData;

export function isStickyMaskedForViewer(
  sticky: Pick<IBoardStickyElement, 'authorId'>,
  brainstorm?: IBoardBrainstormConfig | null,
  viewerUserId?: string | null
): boolean {
  if (!brainstorm?.active || brainstorm.revealed) {
    return false;
  }
  if (sticky.authorId && sticky.authorId !== viewerUserId) {
    return true;
  }
  return false;
}

function findContainingFrame(
  el: IBoardElement,
  snapshot: IBoardUnitData
): IBoardFrameElement | undefined {
  if (el.frameId) {
    const direct = snapshot.elements[el.frameId];
    if (direct && direct.type === 'frame') {
      return direct;
    }
  }
  let cursorParentId = el.parentId;
  const seenParents = new Set<string>([el.id]);
  while (cursorParentId && !seenParents.has(cursorParentId)) {
    seenParents.add(cursorParentId);
    const parentEl = snapshot.elements[cursorParentId];
    if (!parentEl) break;
    if (parentEl.type === 'frame') {
      return parentEl;
    }
    cursorParentId = parentEl.parentId;
  }
  const cx = el.x + el.width / 2;
  const cy = el.y + el.height / 2;
  const frameIds = snapshot.frameOrder.length
    ? snapshot.frameOrder
    : Object.keys(snapshot.elements).filter((id) => snapshot.elements[id]?.type === 'frame');
  for (const fid of frameIds) {
    const frame = snapshot.elements[fid];
    if (
      frame &&
      frame.type === 'frame' &&
      cx >= frame.x &&
      cx <= frame.x + frame.width &&
      cy >= frame.y &&
      cy <= frame.y + frame.height
    ) {
      return frame;
    }
  }
  return undefined;
}

export function isElementConcealedByFrame(
  el: IBoardElement,
  snapshot: IBoardUnitData,
  visited: Set<string> = new Set()
): boolean {
  if (el.type === 'frame') {
    return false;
  }
  if (visited.has(el.id)) {
    return false;
  }
  const nextVisited = new Set(visited);
  nextVisited.add(el.id);

  const containing = findContainingFrame(el, snapshot);
  if (containing?.concealed) {
    return true;
  }

  if (el.type === 'ink' && el.points.length > 0) {
    const avgX = el.points.reduce((sum, p) => sum + p.x, 0) / el.points.length;
    const avgY = el.points.reduce((sum, p) => sum + p.y, 0) / el.points.length;
    const frameIds = snapshot.frameOrder.length
      ? snapshot.frameOrder
      : Object.keys(snapshot.elements).filter((id) => snapshot.elements[id]?.type === 'frame');
    for (const fid of frameIds) {
      const frame = snapshot.elements[fid];
      if (
        frame &&
        frame.type === 'frame' &&
        frame.concealed &&
        avgX >= frame.x &&
        avgX <= frame.x + frame.width &&
        avgY >= frame.y &&
        avgY <= frame.y + frame.height
      ) {
        return true;
      }
    }
  }

  if (el.type === 'connector') {
    const fromEl = el.from?.elementId ? snapshot.elements[el.from.elementId] : undefined;
    if (fromEl && fromEl.type !== 'frame' && isElementConcealedByFrame(fromEl, snapshot, nextVisited)) {
      return true;
    }
    const toEl = el.to?.elementId ? snapshot.elements[el.to.elementId] : undefined;
    if (toEl && toEl.type !== 'frame' && isElementConcealedByFrame(toEl, snapshot, nextVisited)) {
      return true;
    }
  }

  if (el.type === 'mindmap' && el.parentId) {
    const parent = snapshot.elements[el.parentId];
    if (parent && parent.type === 'mindmap' && isElementConcealedByFrame(parent, snapshot, nextVisited)) {
      return true;
    }
  }

  return false;
}

export function computeBoardVotingLeaderboard(
  snapshot: IBoardUnitData,
  options?: { targetFrameId?: string }
): IBoardVotingLeaderboardEntry[] {
  const orderIds = snapshot.elementOrder.length
    ? [...snapshot.elementOrder]
    : Object.keys(snapshot.elements);
  const seen = new Set<string>(orderIds);
  for (const key of Object.keys(snapshot.elements)) {
    if (!seen.has(key)) {
      orderIds.push(key);
      seen.add(key);
    }
  }

  const effectiveFrameId = options?.targetFrameId ?? snapshot.votingSession?.targetFrameId;
  const sessionTally = new Map<string, number>();
  if (snapshot.votingSession) {
    for (const votedIds of Object.values(snapshot.votingSession.votesByUser)) {
      for (const sid of votedIds) {
        sessionTally.set(sid, (sessionTally.get(sid) ?? 0) + 1);
      }
    }
  }

  const candidates: Array<{
    sticky: IBoardStickyElement;
    voteCount: number;
    frameTitle: string;
    orderIndex: number;
  }> = [];

  orderIds.forEach((id, orderIndex) => {
    const el = snapshot.elements[id];
    if (!el || el.type !== 'sticky' || el.hidden) return;
    const frame = findContainingFrame(el, snapshot);
    if (effectiveFrameId && snapshot.elements[effectiveFrameId]?.type === 'frame') {
      if (frame?.id !== effectiveFrameId) return;
    }
    const voteCount = snapshot.votingSession
      ? (sessionTally.get(el.id) ?? 0)
      : el.votes.length;
    candidates.push({
      sticky: el,
      voteCount,
      frameTitle: frame?.title ?? '',
      orderIndex,
    });
  });

  candidates.sort((a, b) => {
    if (b.voteCount !== a.voteCount) return b.voteCount - a.voteCount;
    return a.orderIndex - b.orderIndex;
  });

  return candidates.map((item, idx) => ({
    rank: idx + 1,
    elementId: item.sticky.id,
    text: item.sticky.text,
    voteCount: item.voteCount,
    frameTitle: item.frameTitle,
    color: item.sticky.color,
    ...(item.sticky.author ? { author: item.sticky.author } : {}),
  }));
}

export const MINDMAP_BRANCH_PALETTE = [
  '#2563EB',
  '#7C3AED',
  '#059669',
  '#EA580C',
  '#DB2777',
  '#0891B2',
];

export function createDefaultBoardElement(
  type: BoardElementType,
  partial?: Partial<IBoardElement> & Record<string, unknown>
): IBoardElement {
  const id = (typeof partial?.id === 'string' && partial.id) || `${type}-${generateRandomId(6)}`;
  const rawTransform = partial?.transform as IBoardElementTransform | undefined;
  const x =
    typeof partial?.x === 'number'
      ? partial.x
      : typeof rawTransform?.left === 'number'
        ? rawTransform.left
        : 120;
  const y =
    typeof partial?.y === 'number'
      ? partial.y
      : typeof rawTransform?.top === 'number'
        ? rawTransform.top
        : 120;
  const baseCommon = {
    ...(partial?.transform !== undefined ? { transform: { ...rawTransform } } : {}),
    ...(typeof partial?.parentId === 'string' ? { parentId: partial.parentId } : {}),
    ...(typeof partial?.laneId === 'string' ? { laneId: partial.laneId } : {}),
    ...(typeof partial?.name === 'string' ? { name: partial.name } : {}),
    ...(typeof partial?.description === 'string' ? { description: partial.description } : {}),
    ...(partial?.visible !== undefined ? { visible: Boolean(partial.visible) } : {}),
    ...(partial?.selectable !== undefined ? { selectable: Boolean(partial.selectable) } : {}),
    ...(partial?.rotation !== undefined ? { rotation: partial.rotation } : {}),
    ...(partial?.locked !== undefined ? { locked: partial.locked } : {}),
    ...(partial?.hidden !== undefined ? { hidden: partial.hidden } : {}),
    ...(partial?.frameId !== undefined ? { frameId: partial.frameId } : {}),
    ...(partial?.opacity !== undefined ? { opacity: partial.opacity } : {}),
    ...(partial?.metadata !== undefined ? { metadata: { ...partial.metadata } } : {}),
    ...(partial?.custom !== undefined
      ? { custom: partial.custom ? { ...partial.custom } : null }
      : {}),
  };

  switch (type) {
    case 'container': {
      const width =
        typeof partial?.width === 'number'
          ? partial.width
          : typeof rawTransform?.width === 'number'
            ? rawTransform.width
            : 640;
      const height =
        typeof partial?.height === 'number'
          ? partial.height
          : typeof rawTransform?.height === 'number'
            ? rawTransform.height
            : 360;
      const containerEl = partial as Partial<IBoardContainerElement>;
      const existingData = containerEl?.containerData;
      const fillColor =
        existingData?.shapeData?.fill?.color ??
        (partial?.backgroundColor as string) ??
        '#FFFFFF';
      const strokeColor =
        existingData?.shapeData?.stroke?.color ??
        (partial?.borderColor as string) ??
        '#CBD5E1';
      const title = existingData?.title ?? (partial?.title as string) ?? 'Container';
      return {
        id,
        type: 'container',
        x,
        y,
        width,
        height,
        transform: {
          left: typeof rawTransform?.left === 'number' ? rawTransform.left : x,
          top: typeof rawTransform?.top === 'number' ? rawTransform.top : y,
          width,
          height,
          rotation: rawTransform?.rotation ?? partial?.rotation ?? 0,
        },
        title,
        backgroundColor: fillColor,
        borderColor: strokeColor,
        containerData: existingData ?? {
          kind: BoardContainerKind.Generic,
          title,
          titleVisible: true,
          titlePosition: 'inside',
          headerSize: 36,
          padding: { top: 16, right: 16, bottom: 16, left: 16 },
          shapeData: {
            shapeType: ShapeTypeEnum.RoundRect,
            fill: { fillType: ShapeFillEnum.SolidFill, color: fillColor },
            stroke: { lineStrokeType: ShapeLineTypeEnum.SolidLine, color: strokeColor, width: 1 },
          },
          behavior: {
            acceptsChildren: true,
            acceptsContainer: true,
            allowNested: true,
            autoCapture: true,
            autoResize: false,
            membershipLocked: false,
            clipChildren: false,
          },
          capturePolicy: {
            enabled: true,
            captureMode: 'strict',
            expelMode: 'hysteresis',
            expelHysteresis: 24,
            allowCaptureFromSiblingContainer: true,
            allowCaptureFromAncestorContainer: true,
            allowCaptureContainer: true,
          },
        },
        ...baseCommon,
      };
    }
    case 'group':
      return {
        id,
        type: 'group',
        children: Array.isArray((partial as Partial<IBoardGroupElement>)?.children)
          ? [...((partial as Partial<IBoardGroupElement>).children as string[])]
          : [],
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 240,
        height: typeof partial?.height === 'number' ? partial.height : 160,
        ...baseCommon,
      };
    case 'placeholder':
      return {
        id,
        type: 'placeholder',
        placeholder: ((partial as Partial<IBoardPlaceholderElement>)?.placeholder as IBoardPlaceholderData) ?? {
          id: `${id}-ph`,
          type: 'body',
        },
        ...(typeof (partial as Partial<IBoardPlaceholderElement>)?.text === 'string'
          ? { text: (partial as Partial<IBoardPlaceholderElement>).text }
          : {}),
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 240,
        height: typeof partial?.height === 'number' ? partial.height : 120,
        ...baseCommon,
      };
    case 'media':
      return {
        id,
        type: 'media',
        mediaType: ((partial as Partial<IBoardMediaElement>)?.mediaType as BoardMediaType) ?? 'video',
        source: ((partial as Partial<IBoardMediaElement>)?.source as string) ?? '',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 320,
        height: typeof partial?.height === 'number' ? partial.height : 180,
        ...baseCommon,
      };
    case 'diagram':
      return {
        id,
        type: 'diagram',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 320,
        height: typeof partial?.height === 'number' ? partial.height : 200,
        ...baseCommon,
      };
    case 'frame': {
      const rawBreakout = partial?.breakoutGroup as IBoardBreakoutGroup | undefined;
      return {
        id,
        type: 'frame',
        title: (partial?.title as string) ?? '新建画框',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 720,
        height: typeof partial?.height === 'number' ? partial.height : 480,
        backgroundColor: (partial?.backgroundColor as string) ?? '#FFFFFF',
        borderColor: (partial?.borderColor as string) ?? '#CBD5E1',
        ...(typeof partial?.presenterNotes === 'string'
          ? { presenterNotes: partial.presenterNotes }
          : {}),
        ...(partial?.concealed !== undefined ? { concealed: Boolean(partial.concealed) } : {}),
        ...(rawBreakout
          ? {
              breakoutGroup: {
                groupName: rawBreakout.groupName,
                assigneeNames: Array.isArray(rawBreakout.assigneeNames)
                  ? [...rawBreakout.assigneeNames]
                  : [],
                ...(rawBreakout.durationSeconds !== undefined
                  ? { durationSeconds: rawBreakout.durationSeconds }
                  : {}),
                ...(rawBreakout.lockedToAssignees !== undefined
                  ? { lockedToAssignees: Boolean(rawBreakout.lockedToAssignees) }
                  : {}),
              },
            }
          : {}),
        ...baseCommon,
      };
    }
    case 'swimlane':
      return {
        id,
        type: 'swimlane',
        title: (partial?.title as string) ?? '跨职能业务流程泳道',
        orientation: (partial?.orientation as 'horizontal' | 'vertical') ?? 'horizontal',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 760,
        height: typeof partial?.height === 'number' ? partial.height : 420,
        lanes: Array.isArray(partial?.lanes)
          ? (partial.lanes as IBoardSwimlaneItem[])
          : [
              { id: `lane-${generateRandomId(4)}`, title: '产品与客户端', size: 140, color: '#EFF6FF' },
              { id: `lane-${generateRandomId(4)}`, title: '核心业务服务', size: 140, color: '#F5F3FF' },
              { id: `lane-${generateRandomId(4)}`, title: '数据与基础设施', size: 140, color: '#ECFDF5' },
            ],
        backgroundColor: (partial?.backgroundColor as string) ?? '#FFFFFF',
        borderColor: (partial?.borderColor as string) ?? '#94A3B8',
        headerSize: typeof partial?.headerSize === 'number' ? partial.headerSize : 40,
        ...baseCommon,
      };
    case 'sticky':
      return {
        id,
        type: 'sticky',
        text: (partial?.text as string) ?? '双击输入便签想法...',
        color: (partial?.color as BoardStickyColor) ?? 'yellow',
        author: (partial?.author as string) ?? '协作成员',
        ...(typeof partial?.authorId === 'string' && partial.authorId
          ? { authorId: partial.authorId }
          : {}),
        votes: Array.isArray(partial?.votes) ? [...(partial.votes as string[])] : [],
        tags: Array.isArray(partial?.tags) ? [...(partial.tags as string[])] : [],
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 180,
        height: typeof partial?.height === 'number' ? partial.height : 160,
        ...baseCommon,
      };
    case 'shape':
      return {
        id,
        type: 'shape',
        shapeType: (partial?.shapeType as BoardShapeType) ?? 'roundRect',
        text: (partial?.text as string) ?? '流程节点',
        fill: (partial?.fill as string) ?? '#EFF6FF',
        stroke: (partial?.stroke as string) ?? '#2563EB',
        strokeWidth: typeof partial?.strokeWidth === 'number' ? partial.strokeWidth : 2,
        textColor: (partial?.textColor as string) ?? '#1E293B',
        ...(partial?.dashed !== undefined ? { dashed: Boolean(partial.dashed) } : {}),
        ...(typeof partial?.fontSize === 'number' ? { fontSize: partial.fontSize } : {}),
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 160,
        height: typeof partial?.height === 'number' ? partial.height : 64,
        ...baseCommon,
      };
    case 'text':
      return {
        id,
        type: 'text',
        text: (partial?.text as string) ?? '自由画布标题文本',
        fontSize: typeof partial?.fontSize === 'number' ? partial.fontSize : 18,
        fontWeight: (partial?.fontWeight as 'normal' | 'bold' | number) ?? 'bold',
        color: (partial?.color as string) ?? '#0F172A',
        align: (partial?.align as 'left' | 'center' | 'right') ?? 'left',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 240,
        height: typeof partial?.height === 'number' ? partial.height : 40,
        ...baseCommon,
      };
    case 'connector': {
      const from = (partial?.from as IBoardConnectorEndpoint | undefined) ?? { x, y };
      const to = (partial?.to as IBoardConnectorEndpoint | undefined) ?? { x: x + 180, y: y + 80 };
      return {
        id,
        type: 'connector',
        routeType: (partial?.routeType as BoardRouteType) ?? 'orthogonal',
        from: { ...from },
        to: { ...to },
        ...(Array.isArray(partial?.waypoints)
          ? { waypoints: (partial.waypoints as Array<{ x: number; y: number }>).map((p) => ({ ...p })) }
          : {}),
        ...(typeof partial?.label === 'string' ? { label: partial.label } : {}),
        stroke: (partial?.stroke as string) ?? '#475569',
        strokeWidth: typeof partial?.strokeWidth === 'number' ? partial.strokeWidth : 2,
        dashed: Boolean(partial?.dashed),
        startMarker: (partial?.startMarker as BoardConnectorMarker) ?? 'none',
        endMarker: (partial?.endMarker as BoardConnectorMarker) ?? 'arrow',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 180,
        height: typeof partial?.height === 'number' ? partial.height : 80,
        ...baseCommon,
      };
    }
    case 'ink': {
      const pts = Array.isArray(partial?.points)
        ? (partial.points as IBoardInkPoint[]).map((p) => ({ ...p }))
        : [
            { x, y },
            { x: x + 60, y: y - 16 },
            { x: x + 120, y: y + 8 },
          ];
      return {
        id,
        type: 'ink',
        points: pts,
        stroke: (partial?.stroke as string) ?? '#2563EB',
        strokeWidth: typeof partial?.strokeWidth === 'number' ? partial.strokeWidth : 3,
        opacity: typeof partial?.opacity === 'number' ? partial.opacity : 1,
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 120,
        height: typeof partial?.height === 'number' ? partial.height : 32,
        ...baseCommon,
      };
    }
    case 'mindmap':
      return {
        id,
        type: 'mindmap',
        text: (partial?.text as string) ?? '核心主题',
        ...(typeof partial?.parentId === 'string' ? { parentId: partial.parentId } : {}),
        collapsed: Boolean(partial?.collapsed),
        branchColor: (partial?.branchColor as string) ?? '#2563EB',
        direction: (partial?.direction as BoardMindmapDirection) ?? 'both',
        fill: (partial?.fill as string) ?? (partial?.parentId ? '#FFFFFF' : '#2563EB'),
        textColor: (partial?.textColor as string) ?? (partial?.parentId ? '#0F172A' : '#FFFFFF'),
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : partial?.parentId ? 156 : 180,
        height: typeof partial?.height === 'number' ? partial.height : partial?.parentId ? 44 : 52,
        ...baseCommon,
      };
    case 'entityCard': {
      const cardKind = (partial?.cardKind as BoardEntityCardKind) ?? 'erd';
      return {
        id,
        type: 'entityCard',
        cardKind,
        title: (partial?.title as string) ?? (cardKind === 'uml' ? 'OrderService' : cardKind === 'kanbanCard' ? '网关限流改造' : 'ORDER_RECORD'),
        ...(typeof partial?.stereotype === 'string' ? { stereotype: partial.stereotype } : {}),
        fields: Array.isArray(partial?.fields)
          ? (partial.fields as IBoardEntityField[]).map((f) => ({ ...f }))
          : cardKind === 'uml'
            ? [
                { name: 'orderRepo', type: 'OrderRepository', visibility: '-' },
                { name: 'timeoutMs', type: 'number', visibility: '+' },
              ]
            : [
                { name: 'id', type: 'bigint', pk: true },
                { name: 'customer_id', type: 'bigint', fk: true },
                { name: 'total_amount', type: 'decimal(12,2)' },
                { name: 'status', type: 'varchar(32)' },
              ],
        ...(Array.isArray(partial?.methods)
          ? { methods: [...(partial.methods as string[])] }
          : cardKind === 'uml'
            ? ['+createOrder(dto): Order', '+cancelOrder(id): boolean']
            : []),
        headerColor:
          (partial?.headerColor as string) ??
          (cardKind === 'uml' ? '#7C3AED' : cardKind === 'kanbanCard' ? '#059669' : '#1D4ED8'),
        ...(typeof partial?.assignee === 'string' ? { assignee: partial.assignee } : {}),
        ...(typeof partial?.statusTag === 'string' ? { statusTag: partial.statusTag } : {}),
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 230,
        height: typeof partial?.height === 'number' ? partial.height : 176,
        ...baseCommon,
      };
    }
    case 'table':
      return {
        id,
        type: 'table',
        title: (partial?.title as string) ?? '服务指标矩阵',
        headers: Array.isArray(partial?.headers)
          ? [...(partial.headers as string[])]
          : ['模块名称', '目标延迟', '可用性 SLA', '负责人'],
        rows: Array.isArray(partial?.rows)
          ? (partial.rows as string[][]).map((r) => [...r])
          : [
              ['API 网关', 'P99 < 25ms', '99.99%', '架构组'],
              ['订单中心', 'P99 < 60ms', '99.95%', '交易组'],
              ['支付网关', 'P99 < 80ms', '99.99%', '账务组'],
            ],
        headerFill: (partial?.headerFill as string) ?? '#EFF6FF',
        borderColor: (partial?.borderColor as string) ?? '#CBD5E1',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 380,
        height: typeof partial?.height === 'number' ? partial.height : 168,
        ...baseCommon,
      };
    case 'chart':
      return {
        id,
        type: 'chart',
        chartType: (partial?.chartType as BoardChartType) ?? 'bar',
        title: (partial?.title as string) ?? '双周迭代吞吐量趋势',
        categories: Array.isArray(partial?.categories)
          ? [...(partial.categories as string[])]
          : ['S1', 'S2', 'S3', 'S4'],
        series: Array.isArray(partial?.series)
          ? (partial.series as IBoardChartSeries[]).map((s) => ({ ...s, values: [...s.values] }))
          : [
              { name: '计划点数', values: [32, 36, 40, 44], color: '#93C5FD' },
              { name: '完成点数', values: [30, 38, 42, 46], color: '#2563EB' },
            ],
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 320,
        height: typeof partial?.height === 'number' ? partial.height : 210,
        ...baseCommon,
      };
    case 'latex':
      return {
        id,
        type: 'latex',
        latex:
          typeof partial?.latex === 'string' && partial.latex.trim().length > 0
            ? partial.latex
            : '\\frac{-b \\pm \\sqrt{b^{2} - 4ac}}{2a}',
        displayMode: partial?.displayMode !== undefined ? Boolean(partial.displayMode) : true,
        fontSize: typeof partial?.fontSize === 'number' ? partial.fontSize : 18,
        color: (partial?.color as string) ?? '#0F172A',
        backgroundColor: (partial?.backgroundColor as string) ?? '#FFFFFF',
        borderColor: (partial?.borderColor as string) ?? '#CBD5E1',
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 240,
        height: typeof partial?.height === 'number' ? partial.height : 84,
        ...baseCommon,
      };
    case 'image':
    default:
      return {
        id,
        type: 'image',
        src:
          (partial?.src as string) ??
          'data:image/svg+xml;utf8,<svg xmlns="http://www.w3.org/2000/svg" width="240" height="160" viewBox="0 0 240 160"><rect width="240" height="160" rx="12" fill="%23EFF6FF"/><circle cx="72" cy="58" r="18" fill="%2393C5FD"/><path d="M24 136 L88 84 L138 120 L176 92 L216 136 Z" fill="%233B82F6"/></svg>',
        caption: (partial?.caption as string) ?? '参考示意图',
        fit: (partial?.fit as 'contain' | 'cover') ?? 'contain',
        ...(typeof partial?.resourceUri === 'string' && partial.resourceUri
          ? { resourceUri: partial.resourceUri }
          : {}),
        x,
        y,
        width: typeof partial?.width === 'number' ? partial.width : 240,
        height: typeof partial?.height === 'number' ? partial.height : 160,
        ...baseCommon,
      };
  }
}

export function resolveElementGoverningFrameId(
  el: IBoardElement,
  snapshot: IBoardUnitData
): string | undefined {
  if (el.type === 'frame') {
    return el.id;
  }
  return findContainingFrame(el, snapshot)?.id;
}

export function canUserEditBoardElement(
  snapshot: IBoardUnitData,
  elementOrId: string | IBoardElement,
  userId = 'user-local'
): boolean {
  const perms = snapshot.permissions;
  if (perms?.readOnly) {
    return false;
  }
  const el = typeof elementOrId === 'string' ? snapshot.elements[elementOrId] : elementOrId;
  if (!el) {
    return true;
  }
  if (el.locked) {
    return false;
  }
  if (perms?.lockedElementIds?.includes(el.id)) {
    return false;
  }
  if (perms?.frameEditors) {
    const frameId = resolveElementGoverningFrameId(el, snapshot);
    if (frameId && Object.prototype.hasOwnProperty.call(perms.frameEditors, frameId)) {
      const allowedEditors = perms.frameEditors[frameId];
      if (Array.isArray(allowedEditors) && !allowedEditors.includes(userId)) {
        return false;
      }
    }
  }
  const defaultPageId = `${snapshot.id || 'board'}-page-1`;
  void BoardBackgroundType;
  void BoardPageType;
  void BoardPageSizePreset;
  void defaultPageId;
  return true;
}
