import {
  createIdentifier,
  Disposable,
  generateRandomId,
  type Dependency,
  type IDisposable,
  Inject,
  Injector,
  Optional,
  Plugin,
  toDisposable,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import {
  ShapeFillEnum,
  ShapeLineCapEnum,
  ShapeLineJoinEnum,
  ShapeLineTypeEnum,
  ShapeTypeEnum,
} from '../types/board-pro-enums';
import type { IBoardShapeData } from '../types/board-pro-types';

// ============================================================================
// 1. Public Types (Vector Ink & Ink UI 1.6.3 Parity)
// ============================================================================

export type InkToolType = 'pen' | 'brush' | 'highlighter' | 'eraser';

export interface IInkPoint {
  x: number;
  y: number;
}

export interface IInkRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface IInkStyle {
  color?: string;
  width?: number;
  opacity?: number;
  fillColor?: string;
}

export type InkPenPointType = 'corner' | 'smooth' | 'symmetric' | 'free';

export type InkPenHandleKind = 'anchor' | 'in' | 'out';

export interface IInkAnchorPoint extends IInkPoint {
  id: string;
  in?: IInkPoint;
  out?: IInkPoint;
  /** Alias for `in` tangent handle point in world/model coordinates. */
  inHandle?: IInkPoint;
  /** Alias for `out` tangent handle point in world/model coordinates. */
  outHandle?: IInkPoint;
  pointType: InkPenPointType;
}

export interface IInkPenModel {
  kind: 'pen';
  closed: boolean;
  anchors: IInkAnchorPoint[];
  style?: IInkStyle;
  color?: string;
  width?: number;
  opacity?: number;
}

export interface IInkBrushSamplePoint extends IInkPoint {
  pressure?: number;
  t?: number;
}

export interface IInkBrushModel {
  kind: 'brush' | 'highlighter';
  points: IInkBrushSamplePoint[];
  color: string;
  width: number;
  opacity: number;
  closed?: boolean;
  style?: IInkStyle;
}

export type IInkSourceModel = IInkPenModel | IInkBrushModel;

export interface IInkPenHandleRef {
  kind: InkPenHandleKind;
  anchorId: string;
  anchorIndex?: number;
}

export interface IInkPenHandleHit extends IInkPenHandleRef {
  handle: IInkPenHandleRef;
  point: IInkPoint;
  distance: number;
}

export interface IInkPenPathHit {
  segmentIndex: number;
  t: number;
  point: IInkPoint;
  distance: number;
}

export interface IBuildInkCustomShapePayloadParams {
  model: IInkSourceModel;
  style?: IInkStyle;
  tool?: Exclude<InkToolType, 'eraser'>;
  sourceModel?: IInkSourceModel;
}

export interface IInkCustomShapePayload {
  /** Normalized SVG path (`M ... C ...` / `L ...` / `Z`) local to `bounds.left` / `bounds.top`. */
  path: string;
  /** Accurate geometric bounding box of the ink model. */
  bounds: IInkRect;
  /** Resolved stroke/fill style. */
  style: IInkStyle;
  /** Detached copy of the ink model. */
  inkModel: IInkSourceModel;
  /** Shape transform (`left`, `top`, `width`, `height`, `rotation`). */
  transform: IInkRect & {
    rotation: number;
  };
  /** Custom shape geometry and stroke/fill payload. */
  shapeData: IBoardShapeData;
  /** Persisted ink metadata envelope. */
  ink: {
    version: 1;
    tool: Exclude<InkToolType, 'eraser'>;
    sourceModel: IInkSourceModel;
    editModel?: IInkPenModel;
    normalizedBounds: IInkRect;
  };
}

// ============================================================================
// 2. Internal Pure Geometry & Cubic Bézier Helpers
// ============================================================================

const EPSILON = 1e-9;

function getInHandle(anchor: IInkAnchorPoint): IInkPoint | undefined {
  return anchor.in ?? anchor.inHandle;
}

function getOutHandle(anchor: IInkAnchorPoint): IInkPoint | undefined {
  return anchor.out ?? anchor.outHandle;
}

function makeAnchor(params: {
  id: string;
  x: number;
  y: number;
  pointType: InkPenPointType;
  inPt?: IInkPoint;
  outPt?: IInkPoint;
}): IInkAnchorPoint {
  const anchor: IInkAnchorPoint = {
    id: params.id,
    x: params.x,
    y: params.y,
    pointType: params.pointType,
  };
  if (params.inPt) {
    const pt = { x: params.inPt.x, y: params.inPt.y };
    anchor.in = pt;
    anchor.inHandle = { x: pt.x, y: pt.y };
  }
  if (params.outPt) {
    const pt = { x: params.outPt.x, y: params.outPt.y };
    anchor.out = pt;
    anchor.outHandle = { x: pt.x, y: pt.y };
  }
  return anchor;
}

function cloneAnchorNormalized(anchor: IInkAnchorPoint, fallbackIndex: number): IInkAnchorPoint {
  return makeAnchor({
    id: anchor.id || `ink_anchor_${fallbackIndex}`,
    x: anchor.x,
    y: anchor.y,
    pointType: anchor.pointType ?? 'corner',
    inPt: getInHandle(anchor),
    outPt: getOutHandle(anchor),
  });
}

function clonePenModel(model: IInkPenModel): IInkPenModel {
  return {
    ...Tools.deepClone(model),
    kind: 'pen',
    closed: Boolean(model.closed),
    anchors: (model.anchors ?? []).map((a, idx) => cloneAnchorNormalized(a, idx)),
  };
}

function lerpPoint(a: IInkPoint, b: IInkPoint, t: number): IInkPoint {
  return {
    x: a.x + (b.x - a.x) * t,
    y: a.y + (b.y - a.y) * t,
  };
}

function distPoints(a: IInkPoint, b: IInkPoint): number {
  return Math.hypot(b.x - a.x, b.y - a.y);
}

function evalCubic1D(p0: number, p1: number, p2: number, p3: number, t: number): number {
  const mt = 1 - t;
  return (
    mt * mt * mt * p0 +
    3 * mt * mt * t * p1 +
    3 * mt * t * t * p2 +
    t * t * t * p3
  );
}

function evalCubicPoint(
  p0: IInkPoint,
  p1: IInkPoint,
  p2: IInkPoint,
  p3: IInkPoint,
  t: number
): IInkPoint {
  return {
    x: evalCubic1D(p0.x, p1.x, p2.x, p3.x, t),
    y: evalCubic1D(p0.y, p1.y, p2.y, p3.y, t),
  };
}

function solveCubicDerivativeExtrema1D(
  p0: number,
  p1: number,
  p2: number,
  p3: number
): number[] {
  // B'(t) / 3 = a t^2 + b t + c
  const a = -p0 + 3 * p1 - 3 * p2 + p3;
  const b = 2 * (p0 - 2 * p1 + p2);
  const c = p1 - p0;
  const roots: number[] = [];

  if (Math.abs(a) < 1e-12) {
    if (Math.abs(b) > 1e-12) {
      const t = -c / b;
      if (t > 0 && t < 1) roots.push(t);
    }
    return roots;
  }

  const disc = b * b - 4 * a * c;
  if (disc < 0) return roots;
  const sqrtDisc = Math.sqrt(Math.max(0, disc));
  const t1 = (-b - sqrtDisc) / (2 * a);
  const t2 = (-b + sqrtDisc) / (2 * a);
  if (t1 > 0 && t1 < 1) roots.push(t1);
  if (t2 > 0 && t2 < 1 && Math.abs(t2 - t1) > 1e-12) roots.push(t2);
  return roots;
}

function getPenSegmentCount(model: IInkPenModel): number {
  const n = model.anchors.length;
  if (n < 2) return 0;
  return model.closed ? n : n - 1;
}

function getPenSegmentControlPoints(
  model: IInkPenModel,
  segmentIndex: number
): {
  aIdx: number;
  bIdx: number;
  p0: IInkPoint;
  p1: IInkPoint;
  p2: IInkPoint;
  p3: IInkPoint;
  isCurve: boolean;
} {
  const n = model.anchors.length;
  const aIdx = segmentIndex;
  const bIdx = (segmentIndex + 1) % n;
  const a = model.anchors[aIdx];
  const b = model.anchors[bIdx];
  const outA = getOutHandle(a);
  const inB = getInHandle(b);
  const p0 = { x: a.x, y: a.y };
  const p3 = { x: b.x, y: b.y };
  const p1 = outA ? { x: outA.x, y: outA.y } : p0;
  const p2 = inB ? { x: inB.x, y: inB.y } : p3;
  const isCurve = Boolean(
    (outA && distPoints(outA, p0) > 1e-6) || (inB && distPoints(inB, p3) > 1e-6)
  );
  return { aIdx, bIdx, p0, p1, p2, p3, isCurve };
}

function resolveAnchorIndex(
  model: IInkPenModel,
  anchorIndexOrId: number | string | undefined,
  fallbackId?: string
): number {
  if (typeof anchorIndexOrId === 'number' && Number.isInteger(anchorIndexOrId)) {
    if (anchorIndexOrId >= 0 && anchorIndexOrId < model.anchors.length) {
      return anchorIndexOrId;
    }
  }
  const targetId =
    typeof anchorIndexOrId === 'string' ? anchorIndexOrId : fallbackId;
  if (targetId) {
    return model.anchors.findIndex((a) => a.id === targetId);
  }
  return -1;
}

function perpendicularDistanceToSegment(
  pt: IInkPoint,
  lineStart: IInkPoint,
  lineEnd: IInkPoint
): number {
  const dx = lineEnd.x - lineStart.x;
  const dy = lineEnd.y - lineStart.y;
  const lenSq = dx * dx + dy * dy;
  if (lenSq <= EPSILON) {
    return distPoints(pt, lineStart);
  }
  const t = Math.max(
    0,
    Math.min(1, ((pt.x - lineStart.x) * dx + (pt.y - lineStart.y) * dy) / lenSq)
  );
  const proj = { x: lineStart.x + t * dx, y: lineStart.y + t * dy };
  return distPoints(pt, proj);
}

function simplifyPolylineRDP(points: IInkPoint[], tolerance: number): IInkPoint[] {
  if (points.length <= 2) return points.map((p) => ({ x: p.x, y: p.y }));
  let maxDist = -1;
  let splitIdx = -1;
  const first = points[0];
  const last = points[points.length - 1];

  for (let i = 1; i < points.length - 1; i++) {
    const d = perpendicularDistanceToSegment(points[i], first, last);
    if (d > maxDist) {
      maxDist = d;
      splitIdx = i;
    }
  }

  if (maxDist > tolerance && splitIdx > 0) {
    const left = simplifyPolylineRDP(points.slice(0, splitIdx + 1), tolerance);
    const right = simplifyPolylineRDP(points.slice(splitIdx), tolerance);
    return [...left.slice(0, -1), ...right];
  }

  return [
    { x: first.x, y: first.y },
    { x: last.x, y: last.y },
  ];
}

function formatSvgCoord(value: number): string {
  const rounded = Math.round(value * 1000) / 1000;
  return Object.is(rounded, -0) ? '0' : String(rounded);
}

// ============================================================================
// 3. Public Path, Bounds & Custom Shape Payload Builders
// ============================================================================

/**
 * Computes accurate geometric bounding box for brush sample points or cubic Bézier pen segments
 * using analytical cubic derivative extrema (`B'(t) = 0`).
 */
export function getInkModelBounds(model: IInkSourceModel): IInkRect {
  if (model.kind !== 'pen') {
    const pts = model.points ?? [];
    if (pts.length === 0) {
      return { left: 0, top: 0, width: 0, height: 0 };
    }
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;
    for (const p of pts) {
      if (p.x < minX) minX = p.x;
      if (p.y < minY) minY = p.y;
      if (p.x > maxX) maxX = p.x;
      if (p.y > maxY) maxY = p.y;
    }
    return {
      left: minX,
      top: minY,
      width: Math.max(0, maxX - minX),
      height: Math.max(0, maxY - minY),
    };
  }

  const anchors = model.anchors ?? [];
  if (anchors.length === 0) {
    return { left: 0, top: 0, width: 0, height: 0 };
  }
  if (anchors.length === 1) {
    return { left: anchors[0].x, top: anchors[0].y, width: 0, height: 0 };
  }

  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;

  const includePt = (x: number, y: number) => {
    if (x < minX) minX = x;
    if (y < minY) minY = y;
    if (x > maxX) maxX = x;
    if (y > maxY) maxY = y;
  };

  const segCount = getPenSegmentCount(model);
  for (let s = 0; s < segCount; s++) {
    const { p0, p1, p2, p3, isCurve } = getPenSegmentControlPoints(model, s);
    includePt(p0.x, p0.y);
    includePt(p3.x, p3.y);
    if (!isCurve) continue;

    for (const tx of solveCubicDerivativeExtrema1D(p0.x, p1.x, p2.x, p3.x)) {
      const vx = evalCubic1D(p0.x, p1.x, p2.x, p3.x, tx);
      if (vx < minX) minX = vx;
      if (vx > maxX) maxX = vx;
    }
    for (const ty of solveCubicDerivativeExtrema1D(p0.y, p1.y, p2.y, p3.y)) {
      const vy = evalCubic1D(p0.y, p1.y, p2.y, p3.y, ty);
      if (vy < minY) minY = vy;
      if (vy > maxY) maxY = vy;
    }
  }

  return {
    left: minX,
    top: minY,
    width: Math.max(0, maxX - minX),
    height: Math.max(0, maxY - minY),
  };
}

export function buildPenSvgPath(
  model: IInkPenModel,
  offset: IInkPoint = { x: 0, y: 0 }
): string {
  const anchors = model.anchors ?? [];
  if (anchors.length === 0) return '';
  const ox = offset.x;
  const oy = offset.y;

  if (anchors.length === 1) {
    const x0 = formatSvgCoord(anchors[0].x - ox);
    const y0 = formatSvgCoord(anchors[0].y - oy);
    return `M ${x0} ${y0}`;
  }

  const parts: string[] = [
    `M ${formatSvgCoord(anchors[0].x - ox)} ${formatSvgCoord(anchors[0].y - oy)}`,
  ];

  const segCount = getPenSegmentCount(model);
  for (let s = 0; s < segCount; s++) {
    const { p1, p2, p3, isCurve } = getPenSegmentControlPoints(model, s);
    if (!isCurve) {
      parts.push(`L ${formatSvgCoord(p3.x - ox)} ${formatSvgCoord(p3.y - oy)}`);
    } else {
      parts.push(
        `C ${formatSvgCoord(p1.x - ox)} ${formatSvgCoord(p1.y - oy)} ${formatSvgCoord(p2.x - ox)} ${formatSvgCoord(p2.y - oy)} ${formatSvgCoord(p3.x - ox)} ${formatSvgCoord(p3.y - oy)}`
      );
    }
  }

  if (model.closed) {
    parts.push('Z');
  }

  return parts.join(' ');
}

export function buildBrushSvgPath(
  model: IInkBrushModel,
  offset: IInkPoint = { x: 0, y: 0 }
): string {
  const pts = model.points ?? [];
  if (pts.length === 0) return '';
  const ox = offset.x;
  const oy = offset.y;
  const parts = pts.map(
    (p, idx) =>
      `${idx === 0 ? 'M' : 'L'} ${formatSvgCoord(p.x - ox)} ${formatSvgCoord(p.y - oy)}`
  );
  if (model.closed && pts.length >= 3) {
    parts.push('Z');
  }
  return parts.join(' ');
}

export function buildInkSvgPath(
  model: IInkSourceModel,
  offset: IInkPoint = { x: 0, y: 0 }
): string {
  if (model.kind === 'pen') {
    return buildPenSvgPath(model, offset);
  }
  return buildBrushSvgPath(model, offset);
}

export function buildInkCustomShapePayload(
  model: IInkSourceModel,
  style?: IInkStyle
): IInkCustomShapePayload;
export function buildInkCustomShapePayload(
  params: IBuildInkCustomShapePayloadParams
): IInkCustomShapePayload;
export function buildInkCustomShapePayload(
  modelOrParams: IInkSourceModel | IBuildInkCustomShapePayloadParams,
  explicitStyle?: IInkStyle
): IInkCustomShapePayload {
  const isSourceModel = 'kind' in modelOrParams;
  const model: IInkSourceModel = isSourceModel ? modelOrParams : modelOrParams.model;
  const sourceModel: IInkSourceModel = isSourceModel
    ? modelOrParams
    : (modelOrParams.sourceModel ?? modelOrParams.model);
  const inputStyle = isSourceModel ? explicitStyle : modelOrParams.style;

  const resolvedStyle: IInkStyle = {
    color:
      inputStyle?.color ??
      model.style?.color ??
      model.color ??
      '#2563EB',
    width:
      inputStyle?.width ??
      model.style?.width ??
      model.width ??
      3,
    opacity:
      inputStyle?.opacity ??
      model.style?.opacity ??
      model.opacity ??
      (model.kind === 'highlighter' ? 0.38 : 1),
    ...(inputStyle?.fillColor || model.style?.fillColor
      ? { fillColor: inputStyle?.fillColor ?? model.style?.fillColor }
      : {}),
  };

  const tool: Exclude<InkToolType, 'eraser'> =
    !isSourceModel && modelOrParams.tool
      ? modelOrParams.tool
      : model.kind === 'pen'
        ? 'pen'
        : model.kind;

  const bounds = getInkModelBounds(model);
  const normalizedBounds: IInkRect = {
    left: bounds.left,
    top: bounds.top,
    width: Math.max(1, bounds.width),
    height: Math.max(1, bounds.height),
  };

  const path = buildInkSvgPath(model, { x: bounds.left, y: bounds.top });
  const clonedModel =
    model.kind === 'pen' ? clonePenModel(model) : Tools.deepClone(model);
  const clonedSource =
    sourceModel.kind === 'pen'
      ? clonePenModel(sourceModel)
      : Tools.deepClone(sourceModel);

  const shapePathEntry = {
    path,
    w: normalizedBounds.width,
    h: normalizedBounds.height,
    width: normalizedBounds.width,
    height: normalizedBounds.height,
    stroke: true,
    fill: Boolean(resolvedStyle.fillColor),
    ...(resolvedStyle.fillColor ? { fillColor: resolvedStyle.fillColor } : {}),
    strokeWidth: resolvedStyle.width,
    strokeOpacity: resolvedStyle.opacity,
  };

  const shapeData: IBoardShapeData = {
    shapeType: ShapeTypeEnum.None,
    isCustom: true,
    customGeometry: {
      pathLst: [shapePathEntry],
      paths: [shapePathEntry],
    },
    geometry: {
      pathLst: [shapePathEntry],
      paths: [shapePathEntry],
    },
    stroke: {
      lineStrokeType: ShapeLineTypeEnum.SolidLine,
      color: resolvedStyle.color,
      width: resolvedStyle.width,
      opacity: resolvedStyle.opacity,
      capType: ShapeLineCapEnum.Round,
      lineJoinType: ShapeLineJoinEnum.Round,
    },
    fill: resolvedStyle.fillColor
      ? {
          fillType: ShapeFillEnum.SolidFill,
          color: resolvedStyle.fillColor,
          opacity: resolvedStyle.opacity,
        }
      : {
          fillType: ShapeFillEnum.NoFill,
        },
  };

  return {
    path,
    bounds,
    style: resolvedStyle,
    inkModel: clonedModel,
    transform: {
      ...normalizedBounds,
      rotation: 0,
    },
    shapeData,
    ink: {
      version: 1,
      tool,
      sourceModel: clonedSource,
      ...(clonedModel.kind === 'pen' ? { editModel: clonedModel } : {}),
      normalizedBounds,
    },
  };
}

// ============================================================================
// 4. Brush -> Smooth Cubic Bézier Pen Conversion & Anchor Editing Operations
// ============================================================================

export function convertBrushModelToPenModel(
  brush: IInkBrushModel,
  toleranceOrOptions?:
    | number
    | {
        tolerance?: number;
        createId?: (index: number) => string;
      }
): IInkPenModel {
  const tolerance =
    typeof toleranceOrOptions === 'number'
      ? toleranceOrOptions
      : (toleranceOrOptions?.tolerance ?? 2.5);
  const createId =
    typeof toleranceOrOptions === 'object' && toleranceOrOptions?.createId
      ? toleranceOrOptions.createId
      : (index: number) => `ink_anchor_${index}_${generateRandomId(4)}`;

  const rawPoints = brush.points ?? [];
  const deduped: IInkPoint[] = [];
  for (const pt of rawPoints) {
    const prev = deduped[deduped.length - 1];
    if (!prev || distPoints(prev, pt) > 1e-5) {
      deduped.push({ x: pt.x, y: pt.y });
    }
  }

  const baseStyle: IInkStyle = {
    color: brush.color,
    width: brush.width,
    opacity: brush.opacity,
    ...(brush.style ?? {}),
  };

  if (deduped.length === 0) {
    return {
      kind: 'pen',
      closed: false,
      anchors: [],
      color: brush.color,
      width: brush.width,
      opacity: brush.opacity,
      style: baseStyle,
    };
  }

  if (deduped.length === 1) {
    return {
      kind: 'pen',
      closed: false,
      anchors: [
        makeAnchor({
          id: createId(0),
          x: deduped[0].x,
          y: deduped[0].y,
          pointType: 'corner',
        }),
      ],
      color: brush.color,
      width: brush.width,
      opacity: brush.opacity,
      style: baseStyle,
    };
  }

  let totalPathLen = 0;
  for (let i = 1; i < deduped.length; i++) {
    totalPathLen += distPoints(deduped[i - 1], deduped[i]);
  }

  const closeThreshold = Math.max(tolerance, (brush.width || 2) * 1.25);
  const autoClosed =
    Boolean(brush.closed) ||
    (deduped.length >= 4 &&
      totalPathLen > closeThreshold * 4 &&
      distPoints(deduped[0], deduped[deduped.length - 1]) <= closeThreshold);

  let working = deduped;
  if (autoClosed && working.length > 2 && distPoints(working[0], working[working.length - 1]) <= closeThreshold) {
    working = working.slice(0, -1);
  }

  const effTol = Math.max(0.25, tolerance);
  let simplified: IInkPoint[];

  if (autoClosed && working.length >= 3) {
    // Split closed loop at point farthest from working[0] so both halves simplify cleanly
    let farthestIdx = 1;
    let farthestDist = -1;
    for (let i = 1; i < working.length; i++) {
      const d = distPoints(working[0], working[i]);
      if (d > farthestDist) {
        farthestDist = d;
        farthestIdx = i;
      }
    }
    const halfA = simplifyPolylineRDP(working.slice(0, farthestIdx + 1), effTol);
    const halfB = simplifyPolylineRDP([...working.slice(farthestIdx), working[0]], effTol);
    simplified = [...halfA.slice(0, -1), ...halfB.slice(0, -1)];
    if (simplified.length < 3) {
      simplified = working.slice(0, Math.min(working.length, 3));
    }
  } else {
    simplified = simplifyPolylineRDP(working, effTol);
  }

  const m = simplified.length;
  const closed = autoClosed && m >= 3;

  if (m === 2 && !closed) {
    const p0 = simplified[0];
    const p1 = simplified[1];
    const dx = (p1.x - p0.x) / 3;
    const dy = (p1.y - p0.y) / 3;
    return {
      kind: 'pen',
      closed: false,
      anchors: [
        makeAnchor({
          id: createId(0),
          x: p0.x,
          y: p0.y,
          pointType: 'smooth',
          outPt: { x: p0.x + dx, y: p0.y + dy },
        }),
        makeAnchor({
          id: createId(1),
          x: p1.x,
          y: p1.y,
          pointType: 'smooth',
          inPt: { x: p1.x - dx, y: p1.y - dy },
        }),
      ],
      color: brush.color,
      width: brush.width,
      opacity: brush.opacity,
      style: baseStyle,
    };
  }

  // Fit Catmull-Rom colinear tangents on interior / closed anchors
  const anchors: IInkAnchorPoint[] = [];
  for (let i = 0; i < m; i++) {
    const curr = simplified[i];
    const hasPrev = closed || i > 0;
    const hasNext = closed || i < m - 1;
    const prev = hasPrev ? simplified[(i - 1 + m) % m] : null;
    const next = hasNext ? simplified[(i + 1) % m] : null;

    if (prev && next) {
      const vInX = curr.x - prev.x;
      const vInY = curr.y - prev.y;
      const vOutX = next.x - curr.x;
      const vOutY = next.y - curr.y;
      const dIn = Math.hypot(vInX, vInY);
      const dOut = Math.hypot(vOutX, vOutY);

      if (dIn <= EPSILON || dOut <= EPSILON) {
        anchors.push(
          makeAnchor({
            id: createId(i),
            x: curr.x,
            y: curr.y,
            pointType: 'corner',
          })
        );
        continue;
      }

      // Check sharp turn angle (cos(theta) < -0.5 => > 120 deg turn => keep sharp corner)
      const cosTurn = (vInX * vOutX + vInY * vOutY) / (dIn * dOut);
      if (cosTurn < -0.5) {
        anchors.push(
          makeAnchor({
            id: createId(i),
            x: curr.x,
            y: curr.y,
            pointType: 'corner',
          })
        );
        continue;
      }

      const tx = next.x - prev.x;
      const ty = next.y - prev.y;
      const tLen = Math.hypot(tx, ty);
      const ux = tLen > EPSILON ? tx / tLen : vOutX / dOut;
      const uy = tLen > EPSILON ? ty / tLen : vOutY / dOut;
      const handleInLen = dIn / 3;
      const handleOutLen = dOut / 3;

      anchors.push(
        makeAnchor({
          id: createId(i),
          x: curr.x,
          y: curr.y,
          pointType: 'smooth',
          inPt: { x: curr.x - ux * handleInLen, y: curr.y - uy * handleInLen },
          outPt: { x: curr.x + ux * handleOutLen, y: curr.y + uy * handleOutLen },
        })
      );
    } else if (next) {
      // Open path start anchor
      const dx = (next.x - curr.x) / 3;
      const dy = (next.y - curr.y) / 3;
      anchors.push(
        makeAnchor({
          id: createId(i),
          x: curr.x,
          y: curr.y,
          pointType: 'smooth',
          outPt: { x: curr.x + dx, y: curr.y + dy },
        })
      );
    } else if (prev) {
      // Open path end anchor
      const dx = (curr.x - prev.x) / 3;
      const dy = (curr.y - prev.y) / 3;
      anchors.push(
        makeAnchor({
          id: createId(i),
          x: curr.x,
          y: curr.y,
          pointType: 'smooth',
          inPt: { x: curr.x - dx, y: curr.y - dy },
        })
      );
    } else {
      anchors.push(
        makeAnchor({
          id: createId(i),
          x: curr.x,
          y: curr.y,
          pointType: 'corner',
        })
      );
    }
  }

  return {
    kind: 'pen',
    closed,
    anchors,
    color: brush.color,
    width: brush.width,
    opacity: brush.opacity,
    style: baseStyle,
  };
}

export function isInkPenHandleVisible(
  model: IInkPenModel,
  anchorIndex: number,
  kind: InkPenHandleKind
): boolean;
export function isInkPenHandleVisible(
  model: IInkPenModel,
  handle: IInkPenHandleRef | { kind: InkPenHandleKind; anchorId?: string; anchorIndex?: number },
  selectedAnchorIndex?: number | null
): boolean;
export function isInkPenHandleVisible(
  model: IInkPenModel,
  anchorIndexOrHandle:
    | number
    | IInkPenHandleRef
    | { kind: InkPenHandleKind; anchorId?: string; anchorIndex?: number },
  kindOrSelectedAnchorIndex?: InkPenHandleKind | number | null
): boolean {
  const n = model.anchors.length;
  if (n === 0) return false;

  let idx: number;
  let kind: InkPenHandleKind;
  let selectedAnchorIndex: number | null | undefined;

  if (typeof anchorIndexOrHandle === 'number') {
    idx = anchorIndexOrHandle;
    kind = (kindOrSelectedAnchorIndex as InkPenHandleKind) ?? 'anchor';
  } else {
    idx = resolveAnchorIndex(
      model,
      anchorIndexOrHandle.anchorIndex,
      anchorIndexOrHandle.anchorId
    );
    kind = anchorIndexOrHandle.kind;
    selectedAnchorIndex =
      typeof kindOrSelectedAnchorIndex === 'number' || kindOrSelectedAnchorIndex === null
        ? kindOrSelectedAnchorIndex
        : undefined;
  }

  if (idx < 0 || idx >= n) return false;
  if (kind === 'anchor') return true;

  if (
    selectedAnchorIndex !== undefined &&
    selectedAnchorIndex !== null &&
    idx !== selectedAnchorIndex
  ) {
    return false;
  }

  const anchor = model.anchors[idx];
  if (kind === 'in') {
    if (!model.closed && idx === 0) return false;
    const h = getInHandle(anchor);
    return Boolean(h && distPoints(h, anchor) > 1e-6);
  }

  if (!model.closed && idx === n - 1) return false;
  const h = getOutHandle(anchor);
  return Boolean(h && distPoints(h, anchor) > 1e-6);
}

export function findClosestInkPenHandle(
  model: IInkPenModel,
  point: IInkPoint,
  hitRadius: number = 10
): IInkPenHandleHit | null {
  let best: IInkPenHandleHit | null = null;

  for (let i = 0; i < model.anchors.length; i++) {
    const anchor = model.anchors[i];
    const candidates: Array<{ kind: InkPenHandleKind; pt: IInkPoint }> = [];

    const inH = getInHandle(anchor);
    if (inH && (model.closed || i > 0) && distPoints(inH, anchor) > 1e-6) {
      candidates.push({ kind: 'in', pt: inH });
    }
    const outH = getOutHandle(anchor);
    if (
      outH &&
      (model.closed || i < model.anchors.length - 1) &&
      distPoints(outH, anchor) > 1e-6
    ) {
      candidates.push({ kind: 'out', pt: outH });
    }
    candidates.push({ kind: 'anchor', pt: { x: anchor.x, y: anchor.y } });

    for (const cand of candidates) {
      const d = distPoints(cand.pt, point);
      if (d <= hitRadius && (!best || d < best.distance - 1e-9)) {
        const ref: IInkPenHandleRef = {
          kind: cand.kind,
          anchorId: anchor.id,
          anchorIndex: i,
        };
        best = {
          ...ref,
          handle: ref,
          point: { x: cand.pt.x, y: cand.pt.y },
          distance: d,
        };
      }
    }
  }

  return best;
}

export function findClosestInkPenSegment(
  model: IInkPenModel,
  point: IInkPoint,
  hitDistance: number = 10
): IInkPenPathHit | null {
  const segCount = getPenSegmentCount(model);
  if (segCount === 0) return null;

  const SAMPLES = 64;
  const MIN_T = 1e-4;
  const MAX_T = 1 - 1e-4;
  let bestHit: IInkPenPathHit | null = null;

  for (let s = 0; s < segCount; s++) {
    const { p0, p1, p2, p3, isCurve } = getPenSegmentControlPoints(model, s);

    if (!isCurve) {
      const dx = p3.x - p0.x;
      const dy = p3.y - p0.y;
      const lenSq = dx * dx + dy * dy;
      const rawT =
        lenSq > EPSILON
          ? ((point.x - p0.x) * dx + (point.y - p0.y) * dy) / lenSq
          : 0.5;
      const clampedT = Math.max(MIN_T, Math.min(MAX_T, rawT));
      const proj = lerpPoint(p0, p3, clampedT);
      const d = distPoints(proj, point);
      if (d <= hitDistance && (!bestHit || d < bestHit.distance)) {
        bestHit = {
          segmentIndex: s,
          t: clampedT,
          point: proj,
          distance: d,
        };
      }
      continue;
    }

    let bestSegT = 0.5;
    let bestSegDistSq = Infinity;
    for (let k = 1; k < SAMPLES; k++) {
      const t = k / SAMPLES;
      const pt = evalCubicPoint(p0, p1, p2, p3, t);
      const dx = pt.x - point.x;
      const dy = pt.y - point.y;
      const dSq = dx * dx + dy * dy;
      if (dSq < bestSegDistSq) {
        bestSegDistSq = dSq;
        bestSegT = t;
      }
    }

    // Golden-section / ternary refinement around bestSegT
    let lo = Math.max(MIN_T, bestSegT - 1 / SAMPLES);
    let hi = Math.min(MAX_T, bestSegT + 1 / SAMPLES);
    for (let iter = 0; iter < 18; iter++) {
      const m1 = lo + (hi - lo) / 3;
      const m2 = hi - (hi - lo) / 3;
      const pt1 = evalCubicPoint(p0, p1, p2, p3, m1);
      const pt2 = evalCubicPoint(p0, p1, p2, p3, m2);
      const d1 = (pt1.x - point.x) ** 2 + (pt1.y - point.y) ** 2;
      const d2 = (pt2.x - point.x) ** 2 + (pt2.y - point.y) ** 2;
      if (d1 < d2) {
        hi = m2;
      } else {
        lo = m1;
      }
    }

    const finalT = Math.max(MIN_T, Math.min(MAX_T, (lo + hi) / 2));
    const closestPt = evalCubicPoint(p0, p1, p2, p3, finalT);
    const dist = distPoints(closestPt, point);

    if (dist <= hitDistance && (!bestHit || dist < bestHit.distance)) {
      bestHit = {
        segmentIndex: s,
        t: finalT,
        point: closestPt,
        distance: dist,
      };
    }
  }

  return bestHit;
}

/**
 * Inserts a new anchor onto `segmentIndex` at parameter `t` using exact **de Casteljau**
 * cubic Bézier subdivision so the curve's visual geometry is 100% unchanged.
 */
export function insertInkPenAnchorAt(
  model: IInkPenModel,
  hit: { segmentIndex: number; t: number },
  createId?: () => string
): IInkPenModel {
  const next = clonePenModel(model);
  const segCount = getPenSegmentCount(next);
  if (hit.segmentIndex < 0 || hit.segmentIndex >= segCount) {
    return next;
  }

  const t = Math.max(1e-5, Math.min(1 - 1e-5, hit.t));
  const newId = createId ? createId() : `ink_anchor_${generateRandomId(6)}`;
  const { aIdx, bIdx, p0, p1, p2, p3, isCurve } = getPenSegmentControlPoints(
    next,
    hit.segmentIndex
  );

  if (!isCurve) {
    const mid = lerpPoint(p0, p3, t);
    const inserted = makeAnchor({
      id: newId,
      x: mid.x,
      y: mid.y,
      pointType: 'corner',
    });
    next.anchors.splice(aIdx + 1, 0, inserted);
    return next;
  }

  // Exact de Casteljau subdivision of (p0, p1, p2, p3) at parameter t
  const q0 = lerpPoint(p0, p1, t);
  const q1 = lerpPoint(p1, p2, t);
  const q2 = lerpPoint(p2, p3, t);

  const r0 = lerpPoint(q0, q1, t);
  const r1 = lerpPoint(q1, q2, t);

  const s = lerpPoint(r0, r1, t);

  const prevA = next.anchors[aIdx];
  next.anchors[aIdx] = makeAnchor({
    id: prevA.id,
    x: prevA.x,
    y: prevA.y,
    pointType: prevA.pointType === 'symmetric' ? 'smooth' : prevA.pointType,
    inPt: getInHandle(prevA),
    outPt: q0,
  });

  const prevB = next.anchors[bIdx];
  next.anchors[bIdx] = makeAnchor({
    id: prevB.id,
    x: prevB.x,
    y: prevB.y,
    pointType: prevB.pointType === 'symmetric' ? 'smooth' : prevB.pointType,
    inPt: q2,
    outPt: getOutHandle(prevB),
  });

  const inserted = makeAnchor({
    id: newId,
    x: s.x,
    y: s.y,
    pointType: Math.abs(t - 0.5) < 1e-6 && distPoints(r0, s) === distPoints(s, r1)
      ? 'symmetric'
      : 'smooth',
    inPt: r0,
    outPt: r1,
  });

  next.anchors.splice(aIdx + 1, 0, inserted);
  return next;
}

export function moveInkPenAnchorPoint(
  model: IInkPenModel,
  handle:
    | IInkPenHandleRef
    | { kind: InkPenHandleKind; anchorId?: string; anchorIndex?: number },
  nextPoint: IInkPoint
): IInkPenModel {
  const next = clonePenModel(model);
  const idx = resolveAnchorIndex(next, handle.anchorIndex, handle.anchorId);
  if (idx < 0 || idx >= next.anchors.length) return next;

  const anchor = next.anchors[idx];
  const inH = getInHandle(anchor);
  const outH = getOutHandle(anchor);

  if (handle.kind === 'anchor') {
    const dx = nextPoint.x - anchor.x;
    const dy = nextPoint.y - anchor.y;
    next.anchors[idx] = makeAnchor({
      id: anchor.id,
      x: nextPoint.x,
      y: nextPoint.y,
      pointType: anchor.pointType,
      inPt: inH ? { x: inH.x + dx, y: inH.y + dy } : undefined,
      outPt: outH ? { x: outH.x + dx, y: outH.y + dy } : undefined,
    });
    return next;
  }

  const vx = nextPoint.x - anchor.x;
  const vy = nextPoint.y - anchor.y;
  const movedLen = Math.hypot(vx, vy);

  let nextIn = inH ? { x: inH.x, y: inH.y } : undefined;
  let nextOut = outH ? { x: outH.x, y: outH.y } : undefined;

  if (handle.kind === 'in') {
    nextIn = { x: nextPoint.x, y: nextPoint.y };
    if (anchor.pointType === 'symmetric') {
      if (nextOut || next.closed || idx < next.anchors.length - 1) {
        nextOut = { x: anchor.x - vx, y: anchor.y - vy };
      }
    } else if (anchor.pointType === 'smooth' && nextOut && movedLen > EPSILON) {
      const oppLen = distPoints(nextOut, anchor);
      nextOut = {
        x: anchor.x - (vx / movedLen) * oppLen,
        y: anchor.y - (vy / movedLen) * oppLen,
      };
    }
  } else {
    nextOut = { x: nextPoint.x, y: nextPoint.y };
    if (anchor.pointType === 'symmetric') {
      if (nextIn || next.closed || idx > 0) {
        nextIn = { x: anchor.x - vx, y: anchor.y - vy };
      }
    } else if (anchor.pointType === 'smooth' && nextIn && movedLen > EPSILON) {
      const oppLen = distPoints(nextIn, anchor);
      nextIn = {
        x: anchor.x - (vx / movedLen) * oppLen,
        y: anchor.y - (vy / movedLen) * oppLen,
      };
    }
  }

  next.anchors[idx] = makeAnchor({
    id: anchor.id,
    x: anchor.x,
    y: anchor.y,
    pointType: anchor.pointType,
    inPt: nextIn,
    outPt: nextOut,
  });

  return next;
}

export function setInkPenAnchorPointType(
  model: IInkPenModel,
  anchorIndexOrId: number | string,
  pointType: InkPenPointType
): IInkPenModel {
  const next = clonePenModel(model);
  const n = next.anchors.length;
  const idx = resolveAnchorIndex(next, anchorIndexOrId);
  if (idx < 0 || idx >= n) return next;

  const anchor = next.anchors[idx];
  const curIn = getInHandle(anchor);
  const curOut = getOutHandle(anchor);

  if (pointType === 'corner' || pointType === 'free') {
    next.anchors[idx] = makeAnchor({
      id: anchor.id,
      x: anchor.x,
      y: anchor.y,
      pointType,
      inPt: curIn,
      outPt: curOut,
    });
    return next;
  }

  const hasPrev = next.closed || idx > 0;
  const hasNext = next.closed || idx < n - 1;
  const prevAnchor = hasPrev ? next.anchors[(idx - 1 + n) % n] : null;
  const nextAnchor = hasNext ? next.anchors[(idx + 1) % n] : null;

  // Determine outgoing unit tangent direction u
  let dirX = 0;
  let dirY = 0;
  if (curOut && distPoints(curOut, anchor) > EPSILON && curIn && distPoints(curIn, anchor) > EPSILON) {
    dirX = (curOut.x - anchor.x) - (curIn.x - anchor.x);
    dirY = (curOut.y - anchor.y) - (curIn.y - anchor.y);
  } else if (curOut && distPoints(curOut, anchor) > EPSILON) {
    dirX = curOut.x - anchor.x;
    dirY = curOut.y - anchor.y;
  } else if (curIn && distPoints(curIn, anchor) > EPSILON) {
    dirX = anchor.x - curIn.x;
    dirY = anchor.y - curIn.y;
  }

  if (Math.hypot(dirX, dirY) <= EPSILON) {
    if (prevAnchor && nextAnchor) {
      dirX = nextAnchor.x - prevAnchor.x;
      dirY = nextAnchor.y - prevAnchor.y;
    } else if (nextAnchor) {
      dirX = nextAnchor.x - anchor.x;
      dirY = nextAnchor.y - anchor.y;
    } else if (prevAnchor) {
      dirX = anchor.x - prevAnchor.x;
      dirY = anchor.y - prevAnchor.y;
    } else {
      dirX = 1;
      dirY = 0;
    }
  }

  const dirLen = Math.hypot(dirX, dirY) || 1;
  const ux = dirX / dirLen;
  const uy = dirY / dirLen;

  const fallbackInLen = prevAnchor ? Math.max(8, distPoints(anchor, prevAnchor) / 3) : 24;
  const fallbackOutLen = nextAnchor ? Math.max(8, distPoints(nextAnchor, anchor) / 3) : 24;

  const rawInLen = curIn && distPoints(curIn, anchor) > EPSILON
    ? distPoints(curIn, anchor)
    : fallbackInLen;
  const rawOutLen = curOut && distPoints(curOut, anchor) > EPSILON
    ? distPoints(curOut, anchor)
    : fallbackOutLen;

  if (pointType === 'symmetric') {
    const symLen =
      hasPrev && hasNext
        ? (rawInLen + rawOutLen) / 2
        : hasPrev
          ? rawInLen
          : rawOutLen;
    next.anchors[idx] = makeAnchor({
      id: anchor.id,
      x: anchor.x,
      y: anchor.y,
      pointType: 'symmetric',
      inPt: hasPrev ? { x: anchor.x - ux * symLen, y: anchor.y - uy * symLen } : undefined,
      outPt: hasNext ? { x: anchor.x + ux * symLen, y: anchor.y + uy * symLen } : undefined,
    });
    return next;
  }

  // 'smooth': colinear opposite handles preserving individual lengths
  next.anchors[idx] = makeAnchor({
    id: anchor.id,
    x: anchor.x,
    y: anchor.y,
    pointType: 'smooth',
    inPt: hasPrev ? { x: anchor.x - ux * rawInLen, y: anchor.y - uy * rawInLen } : undefined,
    outPt: hasNext ? { x: anchor.x + ux * rawOutLen, y: anchor.y + uy * rawOutLen } : undefined,
  });
  return next;
}

export function cycleInkPenAnchorPointType(
  model: IInkPenModel,
  anchorIndexOrId: number | string
): IInkPenModel {
  const idx = resolveAnchorIndex(model, anchorIndexOrId);
  if (idx < 0 || idx >= model.anchors.length) return clonePenModel(model);
  const current = model.anchors[idx].pointType;
  const nextType: InkPenPointType =
    current === 'corner'
      ? 'smooth'
      : current === 'smooth'
        ? 'symmetric'
        : 'corner';
  return setInkPenAnchorPointType(model, idx, nextType);
}

export function deleteInkPenAnchor(
  model: IInkPenModel,
  anchorIndexOrId: number | string
): IInkPenModel {
  const next = clonePenModel(model);
  const idx = resolveAnchorIndex(next, anchorIndexOrId);
  if (idx < 0 || idx >= next.anchors.length) return next;
  next.anchors.splice(idx, 1);
  if (next.anchors.length < 3) {
    next.closed = false;
  }
  if (!next.closed && next.anchors.length > 0) {
    const first = next.anchors[0];
    next.anchors[0] = makeAnchor({
      id: first.id,
      x: first.x,
      y: first.y,
      pointType: first.pointType,
      outPt: getOutHandle(first),
    });
    const lastIdx = next.anchors.length - 1;
    const last = next.anchors[lastIdx];
    next.anchors[lastIdx] = makeAnchor({
      id: last.id,
      x: last.x,
      y: last.y,
      pointType: last.pointType,
      inPt: getInHandle(last),
    });
  }
  return next;
}

export function getInkPenPreviewModel(
  model: IInkPenModel,
  hoverPoint?: IInkPoint | null
): IInkPenModel {
  const next = clonePenModel(model);
  if (!hoverPoint || next.closed) return next;
  next.anchors.push(
    makeAnchor({
      id: '__ink_preview_anchor__',
      x: hoverPoint.x,
      y: hoverPoint.y,
      pointType: 'corner',
    })
  );
  return next;
}

// ============================================================================
// 5. Ink Host Adapter, UI State Services & Plugins (Vector Ink + Ink UI)
// ============================================================================

export interface IBeginInkModeParams {
  unitId: string;
  subUnitId: string;
  tool?: Exclude<InkToolType, 'eraser'> | InkToolType;
}

export interface ICreateInkCustomShapeParams {
  unitId: string;
  subUnitId: string;
  payload: IInkCustomShapePayload;
}

export interface IInkHostAdapter {
  beginInkMode(params: IBeginInkModeParams): boolean;
  createCustomShape?: (params: ICreateInkCustomShapeParams) => boolean | Promise<boolean>;
}

export interface IInkHostAdapterService {
  registerAdapter(adapter: IInkHostAdapter): IDisposable;
  beginInkMode(params: IBeginInkModeParams): boolean;
  createCustomShape(params: ICreateInkCustomShapeParams): Promise<boolean>;
}

export const IInkHostAdapterService = createIdentifier<IInkHostAdapterService>(
  'univer.ink.host-adapter.service'
);

export class InkHostAdapterService extends Disposable implements IInkHostAdapterService {
  private readonly _adapters = new Set<IInkHostAdapter>();

  registerAdapter(adapter: IInkHostAdapter): IDisposable {
    this._adapters.add(adapter);
    return toDisposable(() => {
      this._adapters.delete(adapter);
    });
  }

  beginInkMode(params: IBeginInkModeParams): boolean {
    for (const adapter of this._adapters) {
      if (adapter.beginInkMode(params)) {
        return true;
      }
    }
    return false;
  }

  async createCustomShape(params: ICreateInkCustomShapeParams): Promise<boolean> {
    for (const adapter of this._adapters) {
      if (adapter.createCustomShape) {
        const res = await adapter.createCustomShape(params);
        if (res) return true;
      }
    }
    return false;
  }
}

export const UNIVER_INK_PLUGIN_NAME = 'UNIVER_INK_PLUGIN';

export class UniverInkPlugin extends Plugin {
  static override pluginName = UNIVER_INK_PLUGIN_NAME;
  static override type = UniverInstanceType.UNIVER_UNKNOWN;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected readonly _injector: Injector
  ) {
    super();
  }

  override onStarting(): void {
    const deps: Dependency[] = [[IInkHostAdapterService, { useClass: InkHostAdapterService }]];
    for (const dep of deps) {
      if (!this._injector.has(dep[0])) {
        this._injector.add(dep);
      }
    }
  }
}

export interface IInkUISession {
  unitId: string;
  subUnitId: string;
}

export interface IInkUIState {
  active: boolean;
  toolbarVisible: boolean;
  tool: InkToolType;
  color: string;
  width: number;
  opacity: number;
  session: IInkUISession | null;
}

export interface IInkUIStateService {
  readonly state$: Observable<IInkUIState>;
  getState(): IInkUIState;
  beginInkMode(params: IBeginInkModeParams): void;
  cancelInkMode(): void;
  selectTool(tool: InkToolType): void;
  setWidth(width: number): void;
  setColor(color: string): void;
  setOpacity(opacity: number): void;
}

export const IInkUIStateService = createIdentifier<IInkUIStateService>(
  'univer.ink-ui.state.service'
);

export class InkUIStateService extends Disposable implements IInkUIStateService {
  private readonly _state$ = new BehaviorSubject<IInkUIState>({
    active: false,
    toolbarVisible: false,
    tool: 'brush',
    color: '#2563EB',
    width: 3,
    opacity: 1,
    session: null,
  });

  readonly state$: Observable<IInkUIState> = this._state$.asObservable();

  override dispose(): void {
    this._state$.complete();
    super.dispose();
  }

  getState(): IInkUIState {
    return {
      ...this._state$.getValue(),
      session: this._state$.getValue().session
        ? { ...this._state$.getValue().session! }
        : null,
    };
  }

  beginInkMode(params: IBeginInkModeParams): void {
    const tool = params.tool ?? this._state$.getValue().tool ?? 'brush';
    this._state$.next({
      ...this._state$.getValue(),
      active: true,
      toolbarVisible: true,
      tool,
      opacity: tool === 'highlighter' ? 0.38 : 1,
      session: {
        unitId: params.unitId,
        subUnitId: params.subUnitId,
      },
    });
  }

  cancelInkMode(): void {
    this._state$.next({
      ...this._state$.getValue(),
      active: false,
      toolbarVisible: false,
      session: null,
    });
  }

  selectTool(tool: InkToolType): void {
    const cur = this._state$.getValue();
    this._state$.next({
      ...cur,
      tool,
      opacity: tool === 'highlighter' ? 0.38 : cur.opacity === 0.38 ? 1 : cur.opacity,
    });
  }

  setWidth(width: number): void {
    this._state$.next({
      ...this._state$.getValue(),
      width: Math.max(1, width),
    });
  }

  setColor(color: string): void {
    this._state$.next({
      ...this._state$.getValue(),
      color,
    });
  }

  setOpacity(opacity: number): void {
    this._state$.next({
      ...this._state$.getValue(),
      opacity: Math.max(0.05, Math.min(1, opacity)),
    });
  }
}

export interface IInkOutsideInteractionService {
  isInteractionIgnored(): boolean;
}

export const IInkOutsideInteractionService = createIdentifier<IInkOutsideInteractionService>(
  'univer.ink-ui.outside-interaction.service'
);

export class InkOutsideInteractionService
  extends Disposable
  implements IInkOutsideInteractionService
{
  constructor(@Optional(IInkUIStateService) private readonly _stateService?: IInkUIStateService) {
    super();
  }

  isInteractionIgnored(): boolean {
    return Boolean(this._stateService?.getState().active);
  }
}

export class InkUIService {
  constructor(
    @IInkUIStateService private readonly _stateService: IInkUIStateService,
    @Optional(IInkHostAdapterService)
    private readonly _hostAdapterService?: IInkHostAdapterService
  ) {}

  beginInkMode(params: IBeginInkModeParams): boolean {
    if (this._hostAdapterService) {
      this._hostAdapterService.beginInkMode(params);
    }
    this._stateService.beginInkMode(params);
    return true;
  }

  cancelInkMode(): void {
    this._stateService.cancelInkMode();
  }
}

export const UNIVER_INK_UI_PLUGIN_NAME = 'UNIVER_INK_UI_PLUGIN';

export class UniverInkUIPlugin extends Plugin {
  static override pluginName = UNIVER_INK_UI_PLUGIN_NAME;
  static override type = UniverInstanceType.UNIVER_UNKNOWN;

  constructor(
    _config: unknown = undefined,
    @Inject(Injector) protected readonly _injector: Injector
  ) {
    super();
  }

  override onStarting(): void {
    const deps: Dependency[] = [
      [IInkHostAdapterService, { useClass: InkHostAdapterService }],
      [IInkUIStateService, { useClass: InkUIStateService }],
      [IInkOutsideInteractionService, { useClass: InkOutsideInteractionService }],
      [InkUIService],
    ];
    for (const dep of deps) {
      if (!this._injector.has(dep[0])) {
        this._injector.add(dep);
      }
    }
  }
}
