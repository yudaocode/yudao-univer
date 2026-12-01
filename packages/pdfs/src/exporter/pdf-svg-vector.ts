import {
  clip,
   cmyk,
  endPath,
  type PDFPage,
  popGraphicsState,
  pushGraphicsState,
  rectangle,
  rgb,
} from 'pdf-lib';
import type { PdfColorSpaceType } from '../types/pdf-data';
import {
  CIRCLE_MARK_BEZIER_KAPPA,
  type IParsedPdfColor,
  parsePdfColorWithAlpha,
  rgbToCmyk,
} from '../utils/pdf-schema-enhancements';

export type SvgMat2D = [number, number, number, number, number, number];

export interface IImageFitPlacement {
  drawX: number;
  drawY: number;
  drawWidth: number;
  drawHeight: number;
  clipX: number;
  clipY: number;
  clipWidth: number;
  clipHeight: number;
  needsClip: boolean;
}

export function parseObjectPositionRatios(objectPosition?: string): { ax: number; ayTop: number } {
  if (!objectPosition || !objectPosition.trim()) {
    return { ax: 0.5, ayTop: 0.5 };
  }
  const normalized = objectPosition.trim().toLowerCase().replace(/-/g, ' ');
  const tokens = normalized.split(/\s+/).filter(Boolean);

  let ax = 0.5;
  let ayTop = 0.5;
  let assignedX = false;
  let assignedY = false;

  for (const tok of tokens) {
    if (tok === 'left') {
      ax = 0;
      assignedX = true;
    } else if (tok === 'right') {
      ax = 1;
      assignedX = true;
    } else if (tok === 'top') {
      ayTop = 0;
      assignedY = true;
    } else if (tok === 'bottom') {
      ayTop = 1;
      assignedY = true;
    } else if (tok === 'center') {
      // Defaults remain 0.5 unless overridden by another token
    } else if (tok.endsWith('%')) {
      const pct = Math.max(0, Math.min(1, (parseFloat(tok) || 0) / 100));
      if (!assignedX) {
        ax = pct;
        assignedX = true;
      } else if (!assignedY) {
        ayTop = pct;
        assignedY = true;
      }
    }
  }

  return { ax, ayTop };
}

/**
 * Computes exact PDF bottom-left `(drawX, drawY, drawWidth, drawHeight)` and clip requirement
 * for `IMAGE` `fit` (`'contain' | 'cover' | 'fill'`) + 9-way `objectPosition`.
 */
export function computeImageFitPlacement(
  box: { x: number; y: number; width: number; height: number },
  intrinsicWidth: number,
  intrinsicHeight: number,
  fit: 'contain' | 'cover' | 'fill' = 'contain',
  objectPosition?: string
): IImageFitPlacement {
  const round2 = (v: number) => Math.round(v * 100) / 100;
  const clipX = round2(box.x);
  const clipY = round2(box.y);
  const clipWidth = round2(box.width);
  const clipHeight = round2(box.height);

  if (fit === 'fill' || intrinsicWidth <= 0 || intrinsicHeight <= 0 || box.width <= 0 || box.height <= 0) {
    return {
      drawX: clipX,
      drawY: clipY,
      drawWidth: clipWidth,
      drawHeight: clipHeight,
      clipX,
      clipY,
      clipWidth,
      clipHeight,
      needsClip: false,
    };
  }

  const { ax, ayTop } = parseObjectPositionRatios(objectPosition);
  const scale =
    fit === 'cover'
      ? Math.max(box.width / intrinsicWidth, box.height / intrinsicHeight)
      : Math.min(box.width / intrinsicWidth, box.height / intrinsicHeight);

  const drawWidth = round2(intrinsicWidth * scale);
  const drawHeight = round2(intrinsicHeight * scale);
  const drawX = round2(box.x + (box.width - drawWidth) * ax);
  // In PDF bottom-left Y-up coordinates, `top` (ayTop = 0) aligns top edge `drawY + drawHeight = box.y + box.height`
  const drawY = round2(box.y + (box.height - drawHeight) * (1 - ayTop));

  return {
    drawX,
    drawY,
    drawWidth,
    drawHeight,
    clipX,
    clipY,
    clipWidth,
    clipHeight,
    needsClip: fit === 'cover',
  };
}

/**
 * Computes a PDF center-pivot transformation matrix `[a, b, c, d, e, f]` around `(x + width/2, y + height/2)`
 * for clockwise `angleDeg` rotation and optional `flipX` / `flipY` mirroring.
 * Returns `null` when the transform is identity.
 */
export function computeElementCenterTransformMatrix(
  box: { x: number; y: number; width: number; height: number },
  angleDeg = 0,
  flipX = false,
  flipY = false
): SvgMat2D | null {
  const normAngle = (((angleDeg || 0) % 360) + 360) % 360;
  const hasRotation = normAngle > 1e-4 && Math.abs(normAngle - 360) > 1e-4;
  if (!hasRotation && !flipX && !flipY) {
    return null;
  }

  const cx = box.x + box.width / 2;
  const cy = box.y + box.height / 2;
  const rad = (-normAngle * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const sx = flipX ? -1 : 1;
  const sy = flipY ? -1 : 1;

  const r6 = (v: number) => {
    const rounded = Math.round(v * 1000000) / 1000000;
    return Object.is(rounded, -0) ? 0 : rounded;
  };

  const a = r6(sx * cos);
  const b = r6(sx * sin);
  const c = r6(-sy * sin);
  const d = r6(sy * cos);
  const e = r6(cx - a * cx - c * cy);
  const f = r6(cy - b * cx - d * cy);

  return [a, b, c, d, e, f];
}

export function toPdfLibColor(
  parsed: Pick<IParsedPdfColor, 'r' | 'g' | 'b'> & Partial<IParsedPdfColor>,
  colorType?: PdfColorSpaceType
) {
  if (colorType === 'cmyk' || parsed.sourceSpace === 'cmyk') {
    if (
      typeof parsed.c === 'number' &&
      typeof parsed.m === 'number' &&
      typeof parsed.y === 'number' &&
      typeof parsed.k === 'number'
    ) {
      return cmyk(parsed.c, parsed.m, parsed.y, parsed.k);
    }
    const conv = rgbToCmyk(parsed.r, parsed.g, parsed.b);
    return cmyk(conv.c, conv.m, conv.y, conv.k);
  }
  return rgb(parsed.r, parsed.g, parsed.b);
}

// ============================================================================
// Clean-Room Vector `<svg>` Parser & Normalizer
// ============================================================================

function multiplySvgMat(m1: SvgMat2D, m2: SvgMat2D): SvgMat2D {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function applySvgPoint(m: SvgMat2D, x: number, y: number): [number, number] {
  const rx = Math.round((m[0] * x + m[2] * y + m[4]) * 1000) / 1000;
  const ry = Math.round((m[1] * x + m[3] * y + m[5]) * 1000) / 1000;
  return [Object.is(rx, -0) ? 0 : rx, Object.is(ry, -0) ? 0 : ry];
}

export function parseSvgTransformAttr(raw?: string): SvgMat2D {
  let acc: SvgMat2D = [1, 0, 0, 1, 0, 0];
  if (!raw || !raw.trim()) return acc;

  const fnRe = /(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^)]*)\)/gi;
  let match: RegExpExecArray | null;
  while ((match = fnRe.exec(raw)) !== null) {
    const fn = match[1].toLowerCase();
    const args = match[2]
      .trim()
      .split(/[\s,]+/)
      .filter(Boolean)
      .map(Number)
      .filter((n) => Number.isFinite(n));

    let cur: SvgMat2D = [1, 0, 0, 1, 0, 0];
    if (fn === 'matrix' && args.length >= 6) {
      cur = [args[0], args[1], args[2], args[3], args[4], args[5]];
    } else if (fn === 'translate' && args.length >= 1) {
      cur = [1, 0, 0, 1, args[0], args[1] ?? 0];
    } else if (fn === 'scale' && args.length >= 1) {
      const sx = args[0];
      const sy = args[1] !== undefined ? args[1] : sx;
      cur = [sx, 0, 0, sy, 0, 0];
    } else if (fn === 'rotate' && args.length >= 1) {
      const rad = (args[0] * Math.PI) / 180;
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      if (args.length >= 3) {
        const cx = args[1];
        const cy = args[2];
        cur = multiplySvgMat(
          [1, 0, 0, 1, cx, cy],
          multiplySvgMat([cos, sin, -sin, cos, 0, 0], [1, 0, 0, 1, -cx, -cy])
        );
      } else {
        cur = [cos, sin, -sin, cos, 0, 0];
      }
    } else if (fn === 'skewx' && args.length >= 1) {
      cur = [1, 0, Math.tan((args[0] * Math.PI) / 180), 1, 0, 0];
    } else if (fn === 'skewy' && args.length >= 1) {
      cur = [1, Math.tan((args[0] * Math.PI) / 180), 0, 1, 0, 0];
    }
    acc = multiplySvgMat(acc, cur);
  }

  return acc;
}

interface ISvgStyleState {
  fill?: string;
  stroke?: string;
  strokeWidth: number;
  opacity: number;
  fillOpacity: number;
  strokeOpacity: number;
  dashArray?: number[];
}

export interface IParsedSvgVectorDrawOp {
  tag: string;
  pathData: string;
  fill?: IParsedPdfColor | null;
  stroke?: IParsedPdfColor | null;
  strokeWidthPt: number;
  fillOpacity: number;
  strokeOpacity: number;
  dashArray?: number[];
}

function parseXmlAttributes(attrStr: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRe = /([a-zA-Z_:][-a-zA-Z0-9_.:]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let m: RegExpExecArray | null;
  while ((m = attrRe.exec(attrStr)) !== null) {
    attrs[m[1]] = m[2] !== undefined ? m[2] : (m[3] ?? '');
  }
  if (attrs.style) {
    for (const decl of attrs.style.split(';')) {
      const colonIdx = decl.indexOf(':');
      if (colonIdx > 0) {
        const k = decl.slice(0, colonIdx).trim();
        const v = decl.slice(colonIdx + 1).trim();
        if (k && v) {
          attrs[k] = v;
        }
      }
    }
  }
  return attrs;
}

function parseSvgNumber(raw: string | undefined, fallback = 0, refSpan = 100): number {
  if (raw === undefined || raw === '') return fallback;
  const trimmed = raw.trim();
  if (trimmed.endsWith('%')) {
    return ((parseFloat(trimmed) || 0) / 100) * refSpan;
  }
  const v = parseFloat(trimmed);
  return Number.isFinite(v) ? v : fallback;
}

function mergeSvgStyle(parent: ISvgStyleState, attrs: Record<string, string>, isLineTag = false): ISvgStyleState {
  const next: ISvgStyleState = {
    fill: attrs.fill !== undefined ? attrs.fill : (isLineTag ? 'none' : parent.fill),
    stroke: attrs.stroke !== undefined ? attrs.stroke : parent.stroke,
    strokeWidth:
      attrs['stroke-width'] !== undefined
        ? Math.max(0, parseSvgNumber(attrs['stroke-width'], parent.strokeWidth))
        : parent.strokeWidth,
    opacity:
      attrs.opacity !== undefined
        ? parent.opacity * Math.max(0, Math.min(1, parseSvgNumber(attrs.opacity, 1)))
        : parent.opacity,
    fillOpacity:
      attrs['fill-opacity'] !== undefined
        ? parent.fillOpacity * Math.max(0, Math.min(1, parseSvgNumber(attrs['fill-opacity'], 1)))
        : parent.fillOpacity,
    strokeOpacity:
      attrs['stroke-opacity'] !== undefined
        ? parent.strokeOpacity * Math.max(0, Math.min(1, parseSvgNumber(attrs['stroke-opacity'], 1)))
        : parent.strokeOpacity,
    dashArray: parent.dashArray,
  };

  if (attrs['stroke-dasharray'] !== undefined) {
    const rawDash = attrs['stroke-dasharray'].trim();
    if (!rawDash || rawDash === 'none') {
      next.dashArray = undefined;
    } else {
      const nums = rawDash
        .split(/[\s,]+/)
        .map(Number)
        .filter((n) => Number.isFinite(n) && n > 0);
      next.dashArray = nums.length > 0 ? nums : undefined;
    }
  }
  return next;
}

function arcToCubicBeziers(
  x1: number,
  y1: number,
  rxIn: number,
  ryIn: number,
  xAxisRotDeg: number,
  largeArcFlag: number,
  sweepFlag: number,
  x2: number,
  y2: number
): Array<[number, number, number, number, number, number]> {
  if ((Math.abs(x1 - x2) < 1e-6 && Math.abs(y1 - y2) < 1e-6) || rxIn === 0 || ryIn === 0) {
    return [[x1, y1, x2, y2, x2, y2]];
  }
  let rx = Math.abs(rxIn);
  let ry = Math.abs(ryIn);
  const phi = (xAxisRotDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);

  const dx2 = (x1 - x2) / 2;
  const dy2 = (y1 - y2) / 2;
  const x1p = cosPhi * dx2 + sinPhi * dy2;
  const y1p = -sinPhi * dx2 + cosPhi * dy2;

  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
  if (lambda > 1) {
    const s = Math.sqrt(lambda);
    rx *= s;
    ry *= s;
  }

  const rxSq = rx * rx;
  const rySq = ry * ry;
  const x1pSq = x1p * x1p;
  const y1pSq = y1p * y1p;

  const num = Math.max(0, rxSq * rySq - rxSq * y1pSq - rySq * x1pSq);
  const den = rxSq * y1pSq + rySq * x1pSq;
  const radSign = largeArcFlag === sweepFlag ? -1 : 1;
  const coef = den > 0 ? radSign * Math.sqrt(num / den) : 0;

  const cxp = (coef * (rx * y1p)) / ry;
  const cyp = (coef * -(ry * x1p)) / rx;

  const cx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) / 2;

  const vecAngle = (ux: number, uy: number, vx: number, vy: number) => {
    const dot = ux * vx + uy * vy;
    const len = Math.hypot(ux, uy) * Math.hypot(vx, vy);
    const cosA = len > 0 ? Math.max(-1, Math.min(1, dot / len)) : 1;
    const sign = ux * vy - uy * vx < 0 ? -1 : 1;
    return sign * Math.acos(cosA);
  };

  const theta1 = vecAngle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
  let dTheta = vecAngle((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
  if (!sweepFlag && dTheta > 0) dTheta -= 2 * Math.PI;
  else if (sweepFlag && dTheta < 0) dTheta += 2 * Math.PI;

  const segs = Math.max(1, Math.ceil(Math.abs(dTheta) / (Math.PI / 2)));
  const delta = dTheta / segs;
  const alpha = (4 / 3) * Math.tan(delta / 4);
  const out: Array<[number, number, number, number, number, number]> = [];

  for (let i = 0; i < segs; i++) {
    const tA = theta1 + i * delta;
    const tB = tA + delta;
    const cosA = Math.cos(tA);
    const sinA = Math.sin(tA);
    const cosB = Math.cos(tB);
    const sinB = Math.sin(tB);

    const p1x = cosA - alpha * sinA;
    const p1y = sinA + alpha * cosA;
    const p2x = cosB + alpha * sinB;
    const p2y = sinB - alpha * cosB;
    const p3x = cosB;
    const p3y = sinB;

    const mapEll = (ex: number, ey: number): [number, number] => [
      cosPhi * rx * ex - sinPhi * ry * ey + cx,
      sinPhi * rx * ex + cosPhi * ry * ey + cy,
    ];

    const [c1x, c1y] = mapEll(p1x, p1y);
    const [c2x, c2y] = mapEll(p2x, p2y);
    const [ex, ey] = mapEll(p3x, p3y);
    out.push([c1x, c1y, c2x, c2y, ex, ey]);
  }
  return out;
}

function normalizeAndTransformSvgPath(d: string, mat: SvgMat2D): string {
  const tokenRe = /([MmLlHhVvCcSsQqTtAaZz])|([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)/g;
  const tokens: Array<{ cmd?: string; num?: number }> = [];
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(d)) !== null) {
    if (m[1]) tokens.push({ cmd: m[1] });
    else if (m[2] !== undefined) tokens.push({ num: parseFloat(m[2]) });
  }

  const out: string[] = [];
  let idx = 0;
  let cmd = '';
  let curX = 0;
  let curY = 0;
  let startX = 0;
  let startY = 0;
  let prevCubicCtrlX = 0;
  let prevCubicCtrlY = 0;
  let prevQuadCtrlX = 0;
  let prevQuadCtrlY = 0;
  let prevCmd = '';

  const hasNum = () => idx < tokens.length && tokens[idx].num !== undefined;
  const nextNum = () => tokens[idx++].num ?? 0;

  while (idx < tokens.length) {
    if (tokens[idx].cmd) {
      cmd = tokens[idx++].cmd!;
    } else if (!cmd) {
      idx++;
      continue;
    }

    if (cmd === 'Z' || cmd === 'z') {
      out.push('Z');
      curX = startX;
      curY = startY;
      prevCmd = cmd;
      cmd = '';
      continue;
    }

    const isRel = cmd === cmd.toLowerCase();
    const upper = cmd.toUpperCase();

    if (upper === 'M') {
      if (!hasNum()) break;
      const x = (isRel ? curX : 0) + nextNum();
      const y = (isRel ? curY : 0) + nextNum();
      curX = x;
      curY = y;
      startX = x;
      startY = y;
      const [tx, ty] = applySvgPoint(mat, curX, curY);
      out.push(`M ${tx},${ty}`);
      prevCmd = cmd;
      // Subsequent coordinate pairs after M/m are implicit L/l
      cmd = isRel ? 'l' : 'L';
    } else if (upper === 'L') {
      if (!hasNum()) break;
      curX = (isRel ? curX : 0) + nextNum();
      curY = (isRel ? curY : 0) + nextNum();
      const [tx, ty] = applySvgPoint(mat, curX, curY);
      out.push(`L ${tx},${ty}`);
      prevCmd = cmd;
    } else if (upper === 'H') {
      if (!hasNum()) break;
      curX = (isRel ? curX : 0) + nextNum();
      const [tx, ty] = applySvgPoint(mat, curX, curY);
      out.push(`L ${tx},${ty}`);
      prevCmd = cmd;
    } else if (upper === 'V') {
      if (!hasNum()) break;
      curY = (isRel ? curY : 0) + nextNum();
      const [tx, ty] = applySvgPoint(mat, curX, curY);
      out.push(`L ${tx},${ty}`);
      prevCmd = cmd;
    } else if (upper === 'C') {
      if (!hasNum()) break;
      const x1 = (isRel ? curX : 0) + nextNum();
      const y1 = (isRel ? curY : 0) + nextNum();
      const x2 = (isRel ? curX : 0) + nextNum();
      const y2 = (isRel ? curY : 0) + nextNum();
      const x = (isRel ? curX : 0) + nextNum();
      const y = (isRel ? curY : 0) + nextNum();
      prevCubicCtrlX = x2;
      prevCubicCtrlY = y2;
      curX = x;
      curY = y;
      const [tx1, ty1] = applySvgPoint(mat, x1, y1);
      const [tx2, ty2] = applySvgPoint(mat, x2, y2);
      const [tx, ty] = applySvgPoint(mat, x, y);
      out.push(`C ${tx1},${ty1} ${tx2},${ty2} ${tx},${ty}`);
      prevCmd = cmd;
    } else if (upper === 'S') {
      if (!hasNum()) break;
      const prevUp = prevCmd.toUpperCase();
      const x1 = prevUp === 'C' || prevUp === 'S' ? 2 * curX - prevCubicCtrlX : curX;
      const y1 = prevUp === 'C' || prevUp === 'S' ? 2 * curY - prevCubicCtrlY : curY;
      const x2 = (isRel ? curX : 0) + nextNum();
      const y2 = (isRel ? curY : 0) + nextNum();
      const x = (isRel ? curX : 0) + nextNum();
      const y = (isRel ? curY : 0) + nextNum();
      prevCubicCtrlX = x2;
      prevCubicCtrlY = y2;
      curX = x;
      curY = y;
      const [tx1, ty1] = applySvgPoint(mat, x1, y1);
      const [tx2, ty2] = applySvgPoint(mat, x2, y2);
      const [tx, ty] = applySvgPoint(mat, x, y);
      out.push(`C ${tx1},${ty1} ${tx2},${ty2} ${tx},${ty}`);
      prevCmd = cmd;
    } else if (upper === 'Q') {
      if (!hasNum()) break;
      const qx = (isRel ? curX : 0) + nextNum();
      const qy = (isRel ? curY : 0) + nextNum();
      const x = (isRel ? curX : 0) + nextNum();
      const y = (isRel ? curY : 0) + nextNum();
      const c1x = curX + (2 / 3) * (qx - curX);
      const c1y = curY + (2 / 3) * (qy - curY);
      const c2x = x + (2 / 3) * (qx - x);
      const c2y = y + (2 / 3) * (qy - y);
      prevQuadCtrlX = qx;
      prevQuadCtrlY = qy;
      curX = x;
      curY = y;
      const [tx1, ty1] = applySvgPoint(mat, c1x, c1y);
      const [tx2, ty2] = applySvgPoint(mat, c2x, c2y);
      const [tx, ty] = applySvgPoint(mat, x, y);
      out.push(`C ${tx1},${ty1} ${tx2},${ty2} ${tx},${ty}`);
      prevCmd = cmd;
    } else if (upper === 'T') {
      if (!hasNum()) break;
      const prevUp = prevCmd.toUpperCase();
      const qx = prevUp === 'Q' || prevUp === 'T' ? 2 * curX - prevQuadCtrlX : curX;
      const qy = prevUp === 'Q' || prevUp === 'T' ? 2 * curY - prevQuadCtrlY : curY;
      const x = (isRel ? curX : 0) + nextNum();
      const y = (isRel ? curY : 0) + nextNum();
      const c1x = curX + (2 / 3) * (qx - curX);
      const c1y = curY + (2 / 3) * (qy - curY);
      const c2x = x + (2 / 3) * (qx - x);
      const c2y = y + (2 / 3) * (qy - y);
      prevQuadCtrlX = qx;
      prevQuadCtrlY = qy;
      curX = x;
      curY = y;
      const [tx1, ty1] = applySvgPoint(mat, c1x, c1y);
      const [tx2, ty2] = applySvgPoint(mat, c2x, c2y);
      const [tx, ty] = applySvgPoint(mat, x, y);
      out.push(`C ${tx1},${ty1} ${tx2},${ty2} ${tx},${ty}`);
      prevCmd = cmd;
    } else if (upper === 'A') {
      if (!hasNum()) break;
      const rx = nextNum();
      const ry = nextNum();
      const rot = nextNum();
      const largeArc = nextNum() ? 1 : 0;
      const sweep = nextNum() ? 1 : 0;
      const x = (isRel ? curX : 0) + nextNum();
      const y = (isRel ? curY : 0) + nextNum();
      const cubics = arcToCubicBeziers(curX, curY, rx, ry, rot, largeArc, sweep, x, y);
      for (const [c1x, c1y, c2x, c2y, ex, ey] of cubics) {
        const [tx1, ty1] = applySvgPoint(mat, c1x, c1y);
        const [tx2, ty2] = applySvgPoint(mat, c2x, c2y);
        const [tx, ty] = applySvgPoint(mat, ex, ey);
        out.push(`C ${tx1},${ty1} ${tx2},${ty2} ${tx},${ty}`);
      }
      curX = x;
      curY = y;
      prevCmd = cmd;
    } else {
      idx++;
    }
  }

  return out.join(' ');
}

function buildEllipseRawPath(cx: number, cy: number, rx: number, ry: number): string {
  const ox = rx * CIRCLE_MARK_BEZIER_KAPPA;
  const oy = ry * CIRCLE_MARK_BEZIER_KAPPA;
  return [
    `M ${cx + rx},${cy}`,
    `C ${cx + rx},${cy + oy} ${cx + ox},${cy + ry} ${cx},${cy + ry}`,
    `C ${cx - ox},${cy + ry} ${cx - rx},${cy + oy} ${cx - rx},${cy}`,
    `C ${cx - rx},${cy - oy} ${cx - ox},${cy - ry} ${cx},${cy - ry}`,
    `C ${cx + ox},${cy - ry} ${cx + rx},${cy - oy} ${cx + rx},${cy}`,
    'Z',
  ].join(' ');
}

function buildRectRawPath(x: number, y: number, w: number, h: number, rxIn = 0, ryIn = 0): string {
  const rx = Math.min(w / 2, Math.max(0, rxIn || ryIn));
  const ry = Math.min(h / 2, Math.max(0, ryIn || rxIn));
  if (rx <= 0 || ry <= 0) {
    return `M ${x},${y} L ${x + w},${y} L ${x + w},${y + h} L ${x},${y + h} Z`;
  }
  const ox = rx * CIRCLE_MARK_BEZIER_KAPPA;
  const oy = ry * CIRCLE_MARK_BEZIER_KAPPA;
  return [
    `M ${x + rx},${y}`,
    `L ${x + w - rx},${y}`,
    `C ${x + w - rx + ox},${y} ${x + w},${y + ry - oy} ${x + w},${y + ry}`,
    `L ${x + w},${y + h - ry}`,
    `C ${x + w},${y + h - ry + oy} ${x + w - rx + ox},${y + h} ${x + w - rx},${y + h}`,
    `L ${x + rx},${y + h}`,
    `C ${x + rx - ox},${y + h} ${x},${y + h - ry + oy} ${x},${y + h - ry}`,
    `L ${x},${y + ry}`,
    `C ${x},${y + ry - oy} ${x + rx - ox},${y} ${x + rx},${y}`,
    'Z',
  ].join(' ');
}

function parsePointsList(pointsStr: string): Array<[number, number]> {
  const nums = pointsStr
    .trim()
    .split(/[\s,]+/)
    .filter(Boolean)
    .map(Number)
    .filter((n) => Number.isFinite(n));
  const pts: Array<[number, number]> = [];
  for (let i = 0; i + 1 < nums.length; i += 2) {
    pts.push([nums[i], nums[i + 1]]);
  }
  return pts;
}

const SKIPPED_SVG_CONTAINERS = new Set(['defs', 'clippath', 'mask', 'pattern', 'marker', 'symbol', 'style', 'script', 'title', 'desc', 'metadata']);

/**
 * Parses an `<svg>` XML string into transformed vector path drawing operations scaled into `(boxWidthPt, boxHeightPt)`.
 */
export function parseSvgToVectorCommands(
  svgXml: string,
  boxWidthPt: number,
  boxHeightPt: number,
  baseOpacity = 1
): IParsedSvgVectorDrawOp[] {
  if (!svgXml || !svgXml.trim() || boxWidthPt <= 0 || boxHeightPt <= 0) {
    return [];
  }

  const cleaned = svgXml
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<\?[\s\S]*?\?>/g, '')
    .replace(/<!DOCTYPE[^>]*>/gi, '');

  const svgTagMatch = /<svg\b([^>]*)>/i.exec(cleaned);
  const rootAttrs = svgTagMatch ? parseXmlAttributes(svgTagMatch[1]) : {};

  let minX = 0;
  let minY = 0;
  let vbW = parseSvgNumber(rootAttrs.width, boxWidthPt, boxWidthPt) || boxWidthPt;
  let vbH = parseSvgNumber(rootAttrs.height, boxHeightPt, boxHeightPt) || boxHeightPt;

  if (rootAttrs.viewBox) {
    const vbNums = rootAttrs.viewBox
      .trim()
      .split(/[\s,]+/)
      .map(Number)
      .filter((n) => Number.isFinite(n));
    if (vbNums.length >= 4 && vbNums[2] > 0 && vbNums[3] > 0) {
      minX = vbNums[0];
      minY = vbNums[1];
      vbW = vbNums[2];
      vbH = vbNums[3];
    }
  }

  const par = (rootAttrs.preserveAspectRatio || 'xMidYMid meet').trim().toLowerCase();
  let baseMat: SvgMat2D;
  if (par === 'none') {
    const sx = boxWidthPt / vbW;
    const sy = boxHeightPt / vbH;
    baseMat = [sx, 0, 0, sy, -minX * sx, -minY * sy];
  } else {
    const isSlice = par.includes('slice');
    const s = isSlice ? Math.max(boxWidthPt / vbW, boxHeightPt / vbH) : Math.min(boxWidthPt / vbW, boxHeightPt / vbH);
    const ox = par.includes('xmin') ? 0 : par.includes('xmax') ? boxWidthPt - vbW * s : (boxWidthPt - vbW * s) / 2;
    const oy = par.includes('ymin') ? 0 : par.includes('ymax') ? boxHeightPt - vbH * s : (boxHeightPt - vbH * s) / 2;
    baseMat = [s, 0, 0, s, ox - minX * s, oy - minY * s];
  }

  const rootStyle = mergeSvgStyle(
    {
      fill: '#000000',
      stroke: 'none',
      strokeWidth: 1,
      opacity: Math.max(0, Math.min(1, baseOpacity)),
      fillOpacity: 1,
      strokeOpacity: 1,
    },
    rootAttrs
  );

  const stack: Array<{ tag: string; mat: SvgMat2D; style: ISvgStyleState; skip: boolean }> = [
    {
      tag: 'root',
      mat: multiplySvgMat(baseMat, parseSvgTransformAttr(rootAttrs.transform)),
      style: rootStyle,
      skip: false,
    },
  ];

  const ops: IParsedSvgVectorDrawOp[] = [];
  const tagRe = /<\/?([a-zA-Z_:][-a-zA-Z0-9_.:]*)([^>]*?)(\/?)>/g;
  let tm: RegExpExecArray | null;

  while ((tm = tagRe.exec(cleaned)) !== null) {
    const fullMatch = tm[0];
    const rawTag = tm[1].toLowerCase().replace(/^.*:/, '');
    const attrBody = tm[2] ?? '';
    const selfClosing = tm[3] === '/' || fullMatch.endsWith('/>');
    const isClosing = fullMatch.startsWith('</');

    if (rawTag === 'svg') continue;

    if (isClosing) {
      if (stack.length > 1) {
        stack.pop();
      }
      continue;
    }

    const parent = stack[stack.length - 1];
    const attrs = parseXmlAttributes(attrBody);
    const skipHere = parent.skip || SKIPPED_SVG_CONTAINERS.has(rawTag) || attrs.display === 'none' || attrs.visibility === 'hidden';
    const curMat = attrs.transform ? multiplySvgMat(parent.mat, parseSvgTransformAttr(attrs.transform)) : parent.mat;
    const isLineTag = rawTag === 'line';
    const curStyle = mergeSvgStyle(parent.style, attrs, isLineTag);

    if (!skipHere) {
      let rawPath = '';
      if (rawTag === 'path' && attrs.d) {
        rawPath = attrs.d;
      } else if (rawTag === 'rect') {
        const w = parseSvgNumber(attrs.width, 0, vbW);
        const h = parseSvgNumber(attrs.height, 0, vbH);
        if (w > 0 && h > 0) {
          const x = parseSvgNumber(attrs.x, 0, vbW);
          const y = parseSvgNumber(attrs.y, 0, vbH);
          const rx = parseSvgNumber(attrs.rx, 0, vbW);
          const ry = parseSvgNumber(attrs.ry, 0, vbH);
          rawPath = buildRectRawPath(x, y, w, h, rx, ry);
        }
      } else if (rawTag === 'circle') {
        const r = parseSvgNumber(attrs.r, 0, Math.min(vbW, vbH));
        if (r > 0) {
          const cx = parseSvgNumber(attrs.cx, 0, vbW);
          const cy = parseSvgNumber(attrs.cy, 0, vbH);
          rawPath = buildEllipseRawPath(cx, cy, r, r);
        }
      } else if (rawTag === 'ellipse') {
        const rx = parseSvgNumber(attrs.rx, 0, vbW);
        const ry = parseSvgNumber(attrs.ry, 0, vbH);
        if (rx > 0 && ry > 0) {
          const cx = parseSvgNumber(attrs.cx, 0, vbW);
          const cy = parseSvgNumber(attrs.cy, 0, vbH);
          rawPath = buildEllipseRawPath(cx, cy, rx, ry);
        }
      } else if (rawTag === 'line') {
        const x1 = parseSvgNumber(attrs.x1, 0, vbW);
        const y1 = parseSvgNumber(attrs.y1, 0, vbH);
        const x2 = parseSvgNumber(attrs.x2, 0, vbW);
        const y2 = parseSvgNumber(attrs.y2, 0, vbH);
        rawPath = `M ${x1},${y1} L ${x2},${y2}`;
      } else if ((rawTag === 'polyline' || rawTag === 'polygon') && attrs.points) {
        const pts = parsePointsList(attrs.points);
        if (pts.length >= 2) {
          rawPath =
            pts.map(([px, py], i) => `${i === 0 ? 'M' : 'L'} ${px},${py}`).join(' ') +
            (rawTag === 'polygon' ? ' Z' : '');
        }
      }

      if (rawPath) {
        const transformedPath = normalizeAndTransformSvgPath(rawPath, curMat);
        if (transformedPath) {
          const fillParsed = isLineTag ? null : parsePdfColorWithAlpha(curStyle.fill);
          const strokeParsed = parsePdfColorWithAlpha(curStyle.stroke);
          const scaleFactor = (Math.hypot(curMat[0], curMat[1]) + Math.hypot(curMat[2], curMat[3])) / 2 || 1;
          const swPt = strokeParsed && curStyle.strokeWidth > 0 ? Math.max(0.2, curStyle.strokeWidth * scaleFactor) : 0;

          if (fillParsed || (strokeParsed && swPt > 0)) {
            ops.push({
              tag: rawTag,
              pathData: transformedPath,
              fill: fillParsed,
              stroke: strokeParsed && swPt > 0 ? strokeParsed : null,
              strokeWidthPt: Math.round(swPt * 1000) / 1000,
              fillOpacity: fillParsed
                ? Math.round(curStyle.opacity * curStyle.fillOpacity * fillParsed.a * 1000) / 1000
                : 0,
              strokeOpacity: strokeParsed
                ? Math.round(curStyle.opacity * curStyle.strokeOpacity * strokeParsed.a * 1000) / 1000
                : 0,
              dashArray: curStyle.dashArray ? curStyle.dashArray.map((d) => Math.round(d * scaleFactor * 100) / 100) : undefined,
            });
          }
        }
      }
    }

    if (!selfClosing) {
      stack.push({ tag: rawTag, mat: curMat, style: curStyle, skip: skipHere });
    }
  }

  return ops;
}

/**
 * Renders a Clean-Room vector `<svg>` element onto a `pdf-lib` `PDFPage` using `drawSvgPath` and clip operators.
 */
export function drawVectorSvgOnPdfPage(
  pdfPage: PDFPage,
  pageHeight: number,
  left: number,
  top: number,
  width: number,
  height: number,
  svgXml: string,
  opacity = 1,
  colorType?: PdfColorSpaceType
): number {
  const ops = parseSvgToVectorCommands(svgXml, width, height, opacity);
  if (ops.length === 0) return 0;

  const pdfY = pageHeight - top - height;
  pdfPage.pushOperators(pushGraphicsState(), rectangle(left, pdfY, width, height), clip(), endPath());
  try {
    for (const op of ops) {
      pdfPage.drawSvgPath(op.pathData, {
        x: left,
        y: pageHeight - top,
        color: op.fill ? toPdfLibColor(op.fill, colorType) : undefined,
        borderColor: op.stroke ? toPdfLibColor(op.stroke, colorType) : undefined,
        borderWidth: op.stroke ? op.strokeWidthPt : undefined,
        opacity: op.fill ? op.fillOpacity : undefined,
        borderOpacity: op.stroke ? op.strokeOpacity : undefined,
        borderDashArray: op.dashArray,
      });
    }
  } finally {
    pdfPage.pushOperators(popGraphicsState());
  }

  return ops.length;
}
