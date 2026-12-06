import { generateRandomId } from '@univerjs/core';
import type {
  ISlideElement,
  ISlideShapeElement,
  ISlideTheme,
  SlideShapeBooleanMode,
  SlideShapeKind,
} from '../types/slide-data';
import { getShapePolygonPoints } from './slide-vector-renderers';

export interface IPoint2D {
  x: number;
  y: number;
}

export interface IBooleanRegionResult {
  outer: IPoint2D[];
  holes: IPoint2D[][];
  rings: IPoint2D[][];
  bounds: { x: number; y: number; width: number; height: number };
}

const EPS = 1e-4;
const AREA_EPS = 0.05;

export function polygonSignedArea(ring: IPoint2D[]): number {
  let sum = 0;
  const n = ring.length;
  for (let i = 0; i < n; i++) {
    const a = ring[i];
    const b = ring[(i + 1) % n];
    sum += a.x * b.y - b.x * a.y;
  }
  return sum / 2;
}

export function polygonAreaAbs(ring: IPoint2D[]): number {
  return Math.abs(polygonSignedArea(ring));
}

function ensurePositiveRing(ring: IPoint2D[]): IPoint2D[] {
  if (ring.length < 3) return ring;
  return polygonSignedArea(ring) >= 0 ? [...ring] : [...ring].reverse();
}

function ensureNegativeRing(ring: IPoint2D[]): IPoint2D[] {
  if (ring.length < 3) return ring;
  return polygonSignedArea(ring) <= 0 ? [...ring] : [...ring].reverse();
}

function rotatePoint(p: IPoint2D, cx: number, cy: number, deg: number): IPoint2D {
  if (!deg || Math.abs(deg % 360) < 1e-6) return p;
  const rad = (deg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const dx = p.x - cx;
  const dy = p.y - cy;
  return {
    x: cx + dx * cos - dy * sin,
    y: cy + dx * sin + dy * cos,
  };
}

function parseSvgPathToPolygons(pathD: string): IPoint2D[][] {
  const rings: IPoint2D[][] = [];
  let current: IPoint2D[] = [];
  let curX = 0;
  let curY = 0;
  let startX = 0;
  let startY = 0;

  const tokens = pathD.match(/[a-zA-Z]|-?\d*\.?\d+(?:e[-+]?\d+)?/g) ?? [];
  let idx = 0;
  let cmd = '';

  const nextNum = (): number => Number(tokens[idx++] ?? 0);
  const hasNum = (): boolean => idx < tokens.length && !/^[a-zA-Z]$/.test(tokens[idx]);

  const flushRing = () => {
    if (current.length >= 3) {
      const first = current[0];
      const last = current[current.length - 1];
      if (Math.hypot(first.x - last.x, first.y - last.y) < 1e-3) {
        current.pop();
      }
      if (current.length >= 3) rings.push(current);
    }
    current = [];
  };

  while (idx < tokens.length) {
    if (/^[a-zA-Z]$/.test(tokens[idx])) {
      cmd = tokens[idx++];
    }
    switch (cmd) {
      case 'M': {
        flushRing();
        curX = nextNum();
        curY = nextNum();
        startX = curX;
        startY = curY;
        current.push({ x: curX, y: curY });
        cmd = 'L';
        break;
      }
      case 'm': {
        flushRing();
        curX += nextNum();
        curY += nextNum();
        startX = curX;
        startY = curY;
        current.push({ x: curX, y: curY });
        cmd = 'l';
        break;
      }
      case 'L': {
        while (hasNum()) {
          curX = nextNum();
          curY = nextNum();
          current.push({ x: curX, y: curY });
        }
        break;
      }
      case 'l': {
        while (hasNum()) {
          curX += nextNum();
          curY += nextNum();
          current.push({ x: curX, y: curY });
        }
        break;
      }
      case 'H': {
        while (hasNum()) {
          curX = nextNum();
          current.push({ x: curX, y: curY });
        }
        break;
      }
      case 'h': {
        while (hasNum()) {
          curX += nextNum();
          current.push({ x: curX, y: curY });
        }
        break;
      }
      case 'V': {
        while (hasNum()) {
          curY = nextNum();
          current.push({ x: curX, y: curY });
        }
        break;
      }
      case 'v': {
        while (hasNum()) {
          curY += nextNum();
          current.push({ x: curX, y: curY });
        }
        break;
      }
      case 'Q': {
        while (hasNum()) {
          const x1 = nextNum();
          const y1 = nextNum();
          const x2 = nextNum();
          const y2 = nextNum();
          const steps = 8;
          for (let s = 1; s <= steps; s++) {
            const t = s / steps;
            const mt = 1 - t;
            current.push({
              x: mt * mt * curX + 2 * mt * t * x1 + t * t * x2,
              y: mt * mt * curY + 2 * mt * t * y1 + t * t * y2,
            });
          }
          curX = x2;
          curY = y2;
        }
        break;
      }
      case 'C': {
        while (hasNum()) {
          const x1 = nextNum();
          const y1 = nextNum();
          const x2 = nextNum();
          const y2 = nextNum();
          const x3 = nextNum();
          const y3 = nextNum();
          const steps = 10;
          for (let s = 1; s <= steps; s++) {
            const t = s / steps;
            const mt = 1 - t;
            current.push({
              x:
                mt * mt * mt * curX +
                3 * mt * mt * t * x1 +
                3 * mt * t * t * x2 +
                t * t * t * x3,
              y:
                mt * mt * mt * curY +
                3 * mt * mt * t * y1 +
                3 * mt * t * t * y2 +
                t * t * t * y3,
            });
          }
          curX = x3;
          curY = y3;
        }
        break;
      }
      case 'Z':
      case 'z': {
        curX = startX;
        curY = startY;
        flushRing();
        break;
      }
      default: {
        // Skip unsupported parameters safely
        if (hasNum()) nextNum();
        else idx++;
        break;
      }
    }
  }
  flushRing();
  return rings;
}

function getLocalShapeRings(
  shapeType: SlideShapeKind,
  width: number,
  height: number,
  cornerRadius = 8,
  customPolygons?: IPoint2D[][],
  customPath?: string
): IPoint2D[][] {
  const w = Math.max(1, width);
  const h = Math.max(1, height);

  if (customPolygons && customPolygons.length > 0) {
    return customPolygons.map((ring) =>
      ring.map((p) => ({ x: p.x * w, y: p.y * h }))
    );
  }

  if (shapeType === 'custom' && customPath) {
    const parsed = parseSvgPathToPolygons(customPath);
    if (parsed.length > 0) return parsed;
  }

  if (shapeType === 'rect') {
    return [
      [
        { x: 0, y: 0 },
        { x: w, y: 0 },
        { x: w, y: h },
        { x: 0, y: h },
      ],
    ];
  }

  if (shapeType === 'roundRect') {
    const r = Math.max(0, Math.min(cornerRadius, w / 2, h / 2));
    if (r < 0.5) {
      return [
        [
          { x: 0, y: 0 },
          { x: w, y: 0 },
          { x: w, y: h },
          { x: 0, y: h },
        ],
      ];
    }
    const pts: IPoint2D[] = [];
    const segs = 6;
    const corners = [
      { cx: w - r, cy: r, startA: -Math.PI / 2, endA: 0 },
      { cx: w - r, cy: h - r, startA: 0, endA: Math.PI / 2 },
      { cx: r, cy: h - r, startA: Math.PI / 2, endA: Math.PI },
      { cx: r, cy: r, startA: Math.PI, endA: (3 * Math.PI) / 2 },
    ];
    for (const c of corners) {
      for (let i = 0; i <= segs; i++) {
        const a = c.startA + ((c.endA - c.startA) * i) / segs;
        pts.push({ x: c.cx + r * Math.cos(a), y: c.cy + r * Math.sin(a) });
      }
    }
    return [pts];
  }

  if (shapeType === 'ellipse') {
    const rx = w / 2;
    const ry = h / 2;
    const segs = 48;
    const pts: IPoint2D[] = [];
    for (let i = 0; i < segs; i++) {
      const a = (i * 2 * Math.PI) / segs;
      pts.push({ x: rx + rx * Math.cos(a), y: ry + ry * Math.sin(a) });
    }
    return [pts];
  }

  if (shapeType === 'cloud') {
    const cloudPath = [
      `M ${w * 0.25} ${h * 0.78}`,
      `C ${w * 0.08} ${h * 0.78} ${w * 0.04} ${h * 0.52} ${w * 0.18} ${h * 0.42}`,
      `C ${w * 0.16} ${h * 0.2} ${w * 0.38} ${h * 0.12} ${w * 0.5} ${h * 0.24}`,
      `C ${w * 0.62} ${h * 0.08} ${w * 0.86} ${h * 0.18} ${w * 0.84} ${h * 0.4}`,
      `C ${w * 0.97} ${h * 0.48} ${w * 0.94} ${h * 0.78} ${w * 0.76} ${h * 0.78}`,
      'Z',
    ].join(' ');
    return parseSvgPathToPolygons(cloudPath);
  }

  return [getShapePolygonPoints(shapeType, w, h)];
}

/**
 * Converts a slide `shape` or `svg` element into world-space polygon rings (accounting for `x`, `y`, `width`, `height`, and `rotation`).
 */
export function shapeElementToPolygons(el: ISlideElement): IPoint2D[][] {
  const cx = el.x + el.width / 2;
  const cy = el.y + el.height / 2;
  const rot = el.rotation ?? 0;

  if (el.type === 'shape') {
    const localRings = getLocalShapeRings(
      el.shapeType,
      el.width,
      el.height,
      el.cornerRadius ?? 8,
      el.customPolygons,
      el.customPath
    );
    return localRings.map((ring) =>
      ring.map((p) => rotatePoint({ x: el.x + p.x, y: el.y + p.y }, cx, cy, rot))
    );
  }

  if (el.type === 'svg' && el.svgContent) {
    const pathMatches = Array.from(el.svgContent.matchAll(/\bd="([^"]+)"/g));
    if (pathMatches.length > 0) {
      const vbMatch = /viewBox="([^"]+)"/.exec(el.svgContent);
      const vbNums = vbMatch ? vbMatch[1].trim().split(/[\s,]+/).map(Number) : [0, 0, el.width, el.height];
      const vbX = vbNums[0] || 0;
      const vbY = vbNums[1] || 0;
      const vbW = vbNums[2] || el.width || 1;
      const vbH = vbNums[3] || el.height || 1;
      const sx = el.width / vbW;
      const sy = el.height / vbH;
      const rings: IPoint2D[][] = [];
      for (const m of pathMatches) {
        for (const r of parseSvgPathToPolygons(m[1])) {
          rings.push(
            r.map((p) =>
              rotatePoint(
                { x: el.x + (p.x - vbX) * sx, y: el.y + (p.y - vbY) * sy },
                cx,
                cy,
                rot
              )
            )
          );
        }
      }
      if (rings.length > 0) return rings;
    }
  }

  if (el.type === 'text' && el.text && el.text.trim().length > 0) {
    const fs = Math.max(8, el.fontSize ?? 20);
    const lines = el.text.split(/\r?\n/);
    const lineH = fs * (el.lineHeight ?? 1.25);
    const totalH = lines.length * lineH;
    const startY =
      el.verticalAlign === 'middle'
        ? el.y + Math.max(2, (el.height - totalH) / 2)
        : el.verticalAlign === 'bottom'
          ? el.y + Math.max(2, el.height - totalH - 4)
          : el.y + 4;
    const glyphRings: IPoint2D[][] = [];
    lines.forEach((line, lineIdx) => {
      const chars = Array.from(line);
      const charAdvance = fs * 0.62;
      const lineW = chars.length * charAdvance;
      let cursorX =
        el.align === 'center'
          ? el.x + (el.width - lineW) / 2
          : el.align === 'right'
            ? el.x + el.width - lineW - 4
            : el.x + 4;
      const glyphTop = startY + lineIdx * lineH + fs * 0.12;
      const glyphH = fs * 0.78;
      for (const ch of chars) {
        if (ch.trim().length > 0) {
          const gw = Math.max(2, charAdvance * 0.8);
          glyphRings.push(
            [
              { x: cursorX, y: glyphTop },
              { x: cursorX + gw, y: glyphTop },
              { x: cursorX + gw, y: glyphTop + glyphH },
              { x: cursorX, y: glyphTop + glyphH },
            ].map((p) => rotatePoint(p, cx, cy, rot))
          );
        }
        cursorX += charAdvance;
      }
    });
    if (glyphRings.length > 0) return glyphRings;
  }

  // Fallback rectangle for generic box
  return [
    [
      { x: el.x, y: el.y },
      { x: el.x + el.width, y: el.y },
      { x: el.x + el.width, y: el.y + el.height },
      { x: el.x, y: el.y + el.height },
    ].map((p) => rotatePoint(p, cx, cy, rot)),
  ];
}

function pointOnSegment(p: IPoint2D, a: IPoint2D, b: IPoint2D, eps = 1e-4): boolean {
  const minX = Math.min(a.x, b.x) - eps;
  const maxX = Math.max(a.x, b.x) + eps;
  const minY = Math.min(a.y, b.y) - eps;
  const maxY = Math.max(a.y, b.y) + eps;
  if (p.x < minX || p.x > maxX || p.y < minY || p.y > maxY) return false;
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  const len = Math.hypot(dx, dy);
  if (len < eps) return Math.hypot(p.x - a.x, p.y - a.y) <= eps;
  const cross = Math.abs((p.x - a.x) * dy - (p.y - a.y) * dx) / len;
  return cross <= eps;
}

export function pointInRingEvenOdd(p: IPoint2D, ring: IPoint2D[]): boolean {
  let inside = false;
  const n = ring.length;
  for (let i = 0, j = n - 1; i < n; j = i++) {
    const xi = ring[i].x;
    const yi = ring[i].y;
    const xj = ring[j].x;
    const yj = ring[j].y;
    if (pointOnSegment(p, ring[i], ring[j], 1e-5)) {
      return true;
    }
    const intersect =
      yi > p.y !== yj > p.y &&
      p.x < ((xj - xi) * (p.y - yi)) / (yj - yi) + xi;
    if (intersect) inside = !inside;
  }
  return inside;
}

function pointInCompoundShape(p: IPoint2D, rings: IPoint2D[][]): boolean {
  let parity = false;
  for (const ring of rings) {
    if (ring.length < 3) continue;
    // Ray-cast parity across all rings of the compound shape
    for (let i = 0, j = ring.length - 1; i < ring.length; j = i++) {
      const xi = ring[i].x;
      const yi = ring[i].y;
      const xj = ring[j].x;
      const yj = ring[j].y;
      const intersect =
        yi > p.y !== yj > p.y &&
        p.x < ((xj - xi) * (p.y - yi)) / (yj - yi) + xi;
      if (intersect) parity = !parity;
    }
  }
  return parity;
}

interface ISegment2D {
  a: IPoint2D;
  b: IPoint2D;
}

function intersectSegmentsParams(s1: ISegment2D, s2: ISegment2D): number[] {
  const rX = s1.b.x - s1.a.x;
  const rY = s1.b.y - s1.a.y;
  const sX = s2.b.x - s2.a.x;
  const sY = s2.b.y - s2.a.y;
  const qpX = s2.a.x - s1.a.x;
  const qpY = s2.a.y - s1.a.y;

  const rCrossS = rX * sY - rY * sX;
  const qpCrossR = qpX * rY - qpY * rX;
  const rLenSq = rX * rX + rY * rY;
  if (rLenSq < 1e-9) return [];

  const params: number[] = [];

  if (Math.abs(rCrossS) < 1e-7) {
    // Parallel or collinear: project s2 endpoints onto s1 if collinear
    const dist = Math.abs(qpCrossR) / Math.sqrt(rLenSq);
    if (dist <= EPS) {
      const t0 = (qpX * rX + qpY * rY) / rLenSq;
      const t1 = ((s2.b.x - s1.a.x) * rX + (s2.b.y - s1.a.y) * rY) / rLenSq;
      if (t0 > 1e-6 && t0 < 1 - 1e-6) params.push(t0);
      if (t1 > 1e-6 && t1 < 1 - 1e-6) params.push(t1);
    }
    return params;
  }

  const t = (qpX * sY - qpY * sX) / rCrossS;
  const u = qpCrossR / rCrossS;
  if (t >= -1e-6 && t <= 1 + 1e-6 && u >= -1e-6 && u <= 1 + 1e-6) {
    const clampedT = Math.max(0, Math.min(1, t));
    if (clampedT > 1e-6 && clampedT < 1 - 1e-6) {
      params.push(clampedT);
    }
  }

  // Also check if s2.a or s2.b touches interior of s1 within EPS (T-junction robustness)
  for (const pt of [s2.a, s2.b]) {
    if (pointOnSegment(pt, s1.a, s1.b, EPS)) {
      const projT = ((pt.x - s1.a.x) * rX + (pt.y - s1.a.y) * rY) / rLenSq;
      if (projT > 1e-5 && projT < 1 - 1e-5) {
        params.push(projT);
      }
    }
  }

  return params;
}

function findInteriorSamplePoint(outer: IPoint2D[], holes: IPoint2D[][]): IPoint2D {
  const isStrictlyValid = (cand: IPoint2D): boolean => {
    // Must not lie on boundary
    for (let i = 0; i < outer.length; i++) {
      if (pointOnSegment(cand, outer[i], outer[(i + 1) % outer.length], 1e-3)) return false;
    }
    if (!pointInRingEvenOdd(cand, outer)) return false;
    for (const h of holes) {
      for (let i = 0; i < h.length; i++) {
        if (pointOnSegment(cand, h[i], h[(i + 1) % h.length], 1e-3)) return false;
      }
      if (pointInRingEvenOdd(cand, h)) return false;
    }
    return true;
  };

  // Try horizontal scanline midpoints across multiple Y levels of the face
  const ys = [
    ...outer.map((p) => p.y),
    ...holes.flatMap((h) => h.map((p) => p.y)),
  ].sort((a, b) => a - b);

  const uniqueYs: number[] = [];
  for (const y of ys) {
    if (uniqueYs.length === 0 || y - uniqueYs[uniqueYs.length - 1] > 1e-3) {
      uniqueYs.push(y);
    }
  }

  const allRings = [outer, ...holes];
  for (let k = 0; k < uniqueYs.length - 1; k++) {
    const testY = (uniqueYs[k] + uniqueYs[k + 1]) / 2;
    const xHits: number[] = [];
    for (const ring of allRings) {
      for (let i = 0; i < ring.length; i++) {
        const a = ring[i];
        const b = ring[(i + 1) % ring.length];
        if ((a.y <= testY && b.y > testY) || (b.y <= testY && a.y > testY)) {
          const x = a.x + ((testY - a.y) * (b.x - a.x)) / (b.y - a.y);
          xHits.push(x);
        }
      }
    }
    xHits.sort((a, b) => a - b);
    for (let m = 0; m + 1 < xHits.length; m += 2) {
      if (xHits[m + 1] - xHits[m] > 1e-2) {
        const cand = { x: (xHits[m] + xHits[m + 1]) / 2, y: testY };
        if (isStrictlyValid(cand)) return cand;
      }
    }
  }

  // Fallback centroid
  const cx = outer.reduce((s, p) => s + p.x, 0) / outer.length;
  const cy = outer.reduce((s, p) => s + p.y, 0) / outer.length;
  return { x: cx, y: cy };
}

function simplifyCollinearRing(ring: IPoint2D[]): IPoint2D[] {
  if (ring.length <= 3) return ring;
  const cleaned: IPoint2D[] = [];
  for (const p of ring) {
    if (cleaned.length === 0 || Math.hypot(p.x - cleaned[cleaned.length - 1].x, p.y - cleaned[cleaned.length - 1].y) > 1e-3) {
      cleaned.push(p);
    }
  }
  if (cleaned.length > 1 && Math.hypot(cleaned[0].x - cleaned[cleaned.length - 1].x, cleaned[0].y - cleaned[cleaned.length - 1].y) <= 1e-3) {
    cleaned.pop();
  }
  if (cleaned.length <= 3) return cleaned;

  const out: IPoint2D[] = [];
  const n = cleaned.length;
  for (let i = 0; i < n; i++) {
    const prev = cleaned[(i - 1 + n) % n];
    const cur = cleaned[i];
    const next = cleaned[(i + 1) % n];
    const ux = cur.x - prev.x;
    const uy = cur.y - prev.y;
    const vx = next.x - cur.x;
    const vy = next.y - cur.y;
    const cross = Math.abs(ux * vy - uy * vx);
    const dot = ux * vx + uy * vy;
    const lenProd = Math.hypot(ux, uy) * Math.hypot(vx, vy);
    if (lenProd > 1e-6 && cross / lenProd < 1e-4 && dot > 0) {
      continue;
    }
    out.push(cur);
  }
  return out.length >= 3 ? out : cleaned;
}

function computeRingsBounds(rings: IPoint2D[][]): { x: number; y: number; width: number; height: number } {
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const r of rings) {
    for (const p of r) {
      if (p.x < minX) minX = p.x;
      if (p.y < minY) minY = p.y;
      if (p.x > maxX) maxX = p.x;
      if (p.y > maxY) maxY = p.y;
    }
  }
  if (!Number.isFinite(minX)) return { x: 0, y: 0, width: 1, height: 1 };
  return {
    x: minX,
    y: minY,
    width: Math.max(1, maxX - minX),
    height: Math.max(1, maxY - minY),
  };
}

/**
 * Pure-TS clean-room 2D Planar Arrangement Boolean Clipper supporting
 * `'union'`, `'intersect'`, `'subtract'`, and `'fragment'` across arbitrary convex/concave polygons and holes.
 */
export function computePolygonBoolean(
  inputShapes: IPoint2D[][][],
  mode: SlideShapeBooleanMode
): IBooleanRegionResult[] {
  if (inputShapes.length === 0) return [];

  // 1. Collect raw segments from all input rings
  const rawSegments: ISegment2D[] = [];
  for (const shapeRings of inputShapes) {
    for (const ring of shapeRings) {
      if (ring.length < 3) continue;
      for (let i = 0; i < ring.length; i++) {
        const a = ring[i];
        const b = ring[(i + 1) % ring.length];
        if (Math.hypot(b.x - a.x, b.y - a.y) > EPS) {
          rawSegments.push({ a, b });
        }
      }
    }
  }
  if (rawSegments.length === 0) return [];

  // 2. Subdivide segments at all pairwise intersections & T-junctions
  const splitParams: number[][] = rawSegments.map(() => [0, 1]);
  for (let i = 0; i < rawSegments.length; i++) {
    for (let j = i + 1; j < rawSegments.length; j++) {
      const ti = intersectSegmentsParams(rawSegments[i], rawSegments[j]);
      for (const t of ti) splitParams[i].push(t);
      const tj = intersectSegmentsParams(rawSegments[j], rawSegments[i]);
      for (const t of tj) splitParams[j].push(t);
    }
  }

  // 3. Snap vertices within EPS and deduplicate undirected sub-segments
  const vertices: IPoint2D[] = [];
  const getOrAddVertex = (pt: IPoint2D): number => {
    for (let i = 0; i < vertices.length; i++) {
      if (Math.hypot(vertices[i].x - pt.x, vertices[i].y - pt.y) <= EPS * 2) {
        return i;
      }
    }
    vertices.push({ x: pt.x, y: pt.y });
    return vertices.length - 1;
  };

  const undirectedSet = new Set<string>();
  const undirectedPairs: Array<[number, number]> = [];

  for (let i = 0; i < rawSegments.length; i++) {
    const seg = rawSegments[i];
    const ts = splitParams[i].sort((a, b) => a - b);
    const uniqTs: number[] = [];
    for (const t of ts) {
      if (uniqTs.length === 0 || t - uniqTs[uniqTs.length - 1] > 1e-6) {
        uniqTs.push(t);
      }
    }
    for (let k = 0; k < uniqTs.length - 1; k++) {
      const t0 = uniqTs[k];
      const t1 = uniqTs[k + 1];
      const p0 = { x: seg.a.x + (seg.b.x - seg.a.x) * t0, y: seg.a.y + (seg.b.y - seg.a.y) * t0 };
      const p1 = { x: seg.a.x + (seg.b.x - seg.a.x) * t1, y: seg.a.y + (seg.b.y - seg.a.y) * t1 };
      const u = getOrAddVertex(p0);
      const v = getOrAddVertex(p1);
      if (u === v) continue;
      const lo = Math.min(u, v);
      const hi = Math.max(u, v);
      const key = `${lo}:${hi}`;
      if (!undirectedSet.has(key)) {
        undirectedSet.add(key);
        undirectedPairs.push([lo, hi]);
      }
    }
  }

  // Prune degree-1 dangling filaments iteratively
  const adjCount = new Int32Array(vertices.length);
  const activeEdge = new Uint8Array(undirectedPairs.length).fill(1);
  for (const [u, v] of undirectedPairs) {
    adjCount[u]++;
    adjCount[v]++;
  }
  let pruned = true;
  while (pruned) {
    pruned = false;
    for (let i = 0; i < undirectedPairs.length; i++) {
      if (!activeEdge[i]) continue;
      const [u, v] = undirectedPairs[i];
      if (adjCount[u] <= 1 || adjCount[v] <= 1) {
        activeEdge[i] = 0;
        adjCount[u]--;
        adjCount[v]--;
        pruned = true;
      }
    }
  }

  // 4. Build directed half-edges & angular ordering at each vertex
  interface IHalfEdge {
    id: number;
    from: number;
    to: number;
    twin: number;
    angle: number;
    next: number;
    visited: boolean;
  }

  const halfEdges: IHalfEdge[] = [];
  const outgoingByVertex: number[][] = Array.from({ length: vertices.length }, () => []);

  for (let i = 0; i < undirectedPairs.length; i++) {
    if (!activeEdge[i]) continue;
    const [u, v] = undirectedPairs[i];
    const idFwd = halfEdges.length;
    const idRev = idFwd + 1;
    const angFwd = Math.atan2(vertices[v].y - vertices[u].y, vertices[v].x - vertices[u].x);
    const angRev = Math.atan2(vertices[u].y - vertices[v].y, vertices[u].x - vertices[v].x);
    halfEdges.push({
      id: idFwd,
      from: u,
      to: v,
      twin: idRev,
      angle: angFwd,
      next: -1,
      visited: false,
    });
    halfEdges.push({
      id: idRev,
      from: v,
      to: u,
      twin: idFwd,
      angle: angRev,
      next: -1,
      visited: false,
    });
    outgoingByVertex[u].push(idFwd);
    outgoingByVertex[v].push(idRev);
  }

  for (let v = 0; v < vertices.length; v++) {
    outgoingByVertex[v].sort((e1, e2) => halfEdges[e1].angle - halfEdges[e2].angle);
  }

  for (const he of halfEdges) {
    const outs = outgoingByVertex[he.to];
    const deg = outs.length;
    if (deg === 0) continue;
    const twinIdx = outs.indexOf(he.twin);
    he.next = outs[(twinIdx - 1 + deg) % deg];
  }

  // 5. Trace elementary cycles into bounded faces (signedArea > 0) and outer component shells (signedArea < 0)
  interface IBoundedFace {
    id: number;
    outerHalfEdges: number[];
    holeHalfEdgesList: number[][];
    outerPoints: IPoint2D[];
    holePointsList: IPoint2D[][];
    area: number;
  }

  const boundedFaces: IBoundedFace[] = [];
  const negativeShells: Array<{ halfEdges: number[]; points: IPoint2D[]; absArea: number }> = [];

  for (const he of halfEdges) {
    if (he.visited || he.next < 0) continue;
    const cycleHe: number[] = [];
    let cur = he.id;
    let guard = 0;
    while (!halfEdges[cur].visited && guard <= halfEdges.length) {
      halfEdges[cur].visited = true;
      cycleHe.push(cur);
      cur = halfEdges[cur].next;
      guard++;
      if (cur < 0) break;
    }
    if (cur !== he.id || cycleHe.length < 3) continue;

    const pts = cycleHe.map((eid) => vertices[halfEdges[eid].from]);
    const sArea = polygonSignedArea(pts);
    if (sArea > AREA_EPS) {
      boundedFaces.push({
        id: boundedFaces.length,
        outerHalfEdges: cycleHe,
        holeHalfEdgesList: [],
        outerPoints: pts,
        holePointsList: [],
        area: sArea,
      });
    } else if (sArea < -AREA_EPS) {
      negativeShells.push({
        halfEdges: cycleHe,
        points: pts,
        absArea: -sArea,
      });
    }
  }

  // Attach disconnected inner negative shells as holes to their smallest containing bounded face
  for (const shell of negativeShells) {
    const testPt = shell.points[0];
    let bestFace: IBoundedFace | null = null;
    for (const face of boundedFaces) {
      if (face.area <= shell.absArea + AREA_EPS) continue;
      const onOuter = face.outerHalfEdges.some((eid) =>
        shell.halfEdges.some((sid) => halfEdges[sid].twin === eid || sid === eid)
      );
      if (onOuter) continue;
      if (pointInRingEvenOdd(testPt, face.outerPoints)) {
        if (!bestFace || face.area < bestFace.area) {
          bestFace = face;
        }
      }
    }
    if (bestFace) {
      bestFace.holeHalfEdgesList.push(shell.halfEdges);
      bestFace.holePointsList.push(shell.points);
    }
  }

  // 6. Classify each bounded face against the input shapes
  const keptFaces: IBoundedFace[] = [];
  for (const face of boundedFaces) {
    const sample = findInteriorSamplePoint(face.outerPoints, face.holePointsList);
    const membership = inputShapes.map((shapeRings) => pointInCompoundShape(sample, shapeRings));

    let keep = false;
    if (mode === 'union' || mode === 'fragment') {
      keep = membership.some(Boolean);
    } else if (mode === 'combine') {
      keep = membership.filter(Boolean).length % 2 === 1;
    } else if (mode === 'intersect') {
      keep = membership.every(Boolean);
    } else if (mode === 'subtract') {
      keep = Boolean(membership[0]) && !membership.slice(1).some(Boolean);
    }

    if (keep) {
      keptFaces.push(face);
    }
  }

  if (keptFaces.length === 0) return [];

  // For `'fragment'`, each elementary face is its own separate piece!
  if (mode === 'fragment') {
    return keptFaces.map((face) => {
      const outer = simplifyCollinearRing(ensurePositiveRing(face.outerPoints));
      const holes = face.holePointsList.map((hp) => simplifyCollinearRing(ensureNegativeRing(hp)));
      const rings = [outer, ...holes];
      return {
        outer,
        holes,
        rings,
        bounds: computeRingsBounds(rings),
      };
    });
  }

  // 7. For `union` / `intersect` / `subtract`: cancel shared twin half-edges among kept faces
  const activeBoundaryHe = new Set<number>();
  for (const face of keptFaces) {
    for (const eid of face.outerHalfEdges) activeBoundaryHe.add(eid);
    for (const hList of face.holeHalfEdgesList) {
      for (const eid of hList) activeBoundaryHe.add(eid);
    }
  }

  const remainingHe: number[] = [];
  for (const eid of activeBoundaryHe) {
    const twin = halfEdges[eid].twin;
    if (!activeBoundaryHe.has(twin)) {
      remainingHe.push(eid);
    }
  }

  // Stitch remaining boundary half-edges into closed loops
  const outMap = new Map<number, number[]>();
  for (const eid of remainingHe) {
    const u = halfEdges[eid].from;
    const arr = outMap.get(u) ?? [];
    arr.push(eid);
    outMap.set(u, arr);
  }
  for (const arr of outMap.values()) {
    arr.sort((a, b) => halfEdges[a].angle - halfEdges[b].angle);
  }

  const usedBoundaryHe = new Set<number>();
  const outerLoops: IPoint2D[][] = [];
  const holeLoops: IPoint2D[][] = [];

  for (const startEid of remainingHe) {
    if (usedBoundaryHe.has(startEid)) continue;
    const loopPts: IPoint2D[] = [];
    let curEid = startEid;
    let guard = 0;

    while (!usedBoundaryHe.has(curEid) && guard <= remainingHe.length) {
      usedBoundaryHe.add(curEid);
      const he = halfEdges[curEid];
      loopPts.push(vertices[he.from]);
      const candidates = (outMap.get(he.to) ?? []).filter((c) => !usedBoundaryHe.has(c) || c === startEid);
      if (candidates.length === 0) break;

      let nextEid = candidates[0];
      if (candidates.length > 1) {
        // Choose minimal interior turn relative to twin direction
        const twinAng = halfEdges[he.twin].angle;
        let bestDelta = -Infinity;
        for (const cand of candidates) {
          let delta = halfEdges[cand].angle - twinAng;
          while (delta <= -Math.PI) delta += 2 * Math.PI;
          while (delta > Math.PI) delta -= 2 * Math.PI;
          if (delta < 0 && delta > bestDelta) {
            bestDelta = delta;
            nextEid = cand;
          }
        }
      }
      curEid = nextEid;
      guard++;
      if (curEid === startEid) break;
    }

    const simplified = simplifyCollinearRing(loopPts);
    if (simplified.length < 3) continue;
    const sArea = polygonSignedArea(simplified);
    if (sArea > AREA_EPS) {
      outerLoops.push(simplified);
    } else if (sArea < -AREA_EPS) {
      holeLoops.push(simplified);
    }
  }

  if (outerLoops.length === 0) return [];

  const regions: IBooleanRegionResult[] = outerLoops.map((outer) => ({
    outer,
    holes: [],
    rings: [outer],
    bounds: { x: 0, y: 0, width: 1, height: 1 },
  }));

  for (const hole of holeLoops) {
    const pt = hole[0];
    let bestRegion: IBooleanRegionResult | null = null;
    let bestArea = Infinity;
    for (const reg of regions) {
      const a = polygonAreaAbs(reg.outer);
      if (pointInRingEvenOdd(pt, reg.outer) && a < bestArea) {
        bestArea = a;
        bestRegion = reg;
      }
    }
    if (bestRegion) {
      bestRegion.holes.push(hole);
      bestRegion.rings.push(hole);
    }
  }

  for (const reg of regions) {
    reg.bounds = computeRingsBounds(reg.rings);
  }

  return regions;
}

export function formatRingsToLocalSvgPath(
  rings: IPoint2D[][],
  originX: number,
  originY: number
): string {
  return rings
    .map((ring) =>
      ring
        .map(
          (p, idx) =>
            `${idx === 0 ? 'M' : 'L'} ${(p.x - originX).toFixed(2)} ${(p.y - originY).toFixed(2)}`
        )
        .concat('Z')
        .join(' ')
    )
    .join(' ');
}

/**
 * Executes a 2D Shape Merge boolean operation (`'union' | 'intersect' | 'subtract' | 'fragment'`)
 * on 2+ slide shape/SVG elements and returns the resulting custom-path `ISlideShapeElement`(s).
 */
export function mergeSlideShapes(
  elements: ISlideElement[],
  mode: SlideShapeBooleanMode,
  theme?: ISlideTheme
): ISlideShapeElement[] {
  if (elements.length < 2) return [];
  const inputPolygons = elements.map((el) => shapeElementToPolygons(el));
  const regions = computePolygonBoolean(inputPolygons, mode);
  if (regions.length === 0) return [];

  const primary = elements.find((e): e is ISlideShapeElement => e.type === 'shape');
  const fillColor = primary?.fillColor ?? theme?.colors.accent1 ?? '#2563eb';
  const strokeColor = primary?.strokeColor ?? theme?.colors.primary ?? '#1d4ed8';
  const strokeWidth = primary?.strokeWidth ?? 1.5;

  const modeLabelMap: Record<SlideShapeBooleanMode, string> = {
    union: '联合形状',
    combine: '组合形状',
    intersect: '相交形状',
    subtract: '剪除形状',
    fragment: '拆分片段',
  };

  if (mode !== 'fragment' && regions.length > 1) {
    // Combine disjoint islands of union/subtract into one multi-contour custom shape
    const allRings = regions.flatMap((r) => r.rings);
    const bounds = computeRingsBounds(allRings);
    const customPolygons = allRings.map((ring) =>
      ring.map((p) => ({
        x: Number(((p.x - bounds.x) / bounds.width).toFixed(5)),
        y: Number(((p.y - bounds.y) / bounds.height).toFixed(5)),
      }))
    );
    return [
      {
        id: `el-${generateRandomId(6)}`,
        type: 'shape',
        name: modeLabelMap[mode],
        shapeType: 'custom',
        x: Number(bounds.x.toFixed(2)),
        y: Number(bounds.y.toFixed(2)),
        width: Number(bounds.width.toFixed(2)),
        height: Number(bounds.height.toFixed(2)),
        rotation: 0,
        opacity: primary?.opacity ?? 1,
        fillColor,
        ...(primary?.gradientFrom ? { gradientFrom: primary.gradientFrom } : {}),
        ...(primary?.gradientTo ? { gradientTo: primary.gradientTo } : {}),
        strokeColor,
        strokeWidth,
        strokeDash: primary?.strokeDash ?? 'solid',
        customPath: formatRingsToLocalSvgPath(allRings, bounds.x, bounds.y),
        customPolygons,
      },
    ];
  }

  return regions.map((reg, idx) => {
    const b = reg.bounds;
    const customPolygons = reg.rings.map((ring) =>
      ring.map((p) => ({
        x: Number(((p.x - b.x) / b.width).toFixed(5)),
        y: Number(((p.y - b.y) / b.height).toFixed(5)),
      }))
    );
    return {
      id: `el-${generateRandomId(6)}`,
      type: 'shape',
      name: mode === 'fragment' ? `${modeLabelMap.fragment} ${idx + 1}` : modeLabelMap[mode],
      shapeType: 'custom',
      x: Number(b.x.toFixed(2)),
      y: Number(b.y.toFixed(2)),
      width: Number(b.width.toFixed(2)),
      height: Number(b.height.toFixed(2)),
      rotation: 0,
      opacity: primary?.opacity ?? 1,
      fillColor,
      ...(primary?.gradientFrom ? { gradientFrom: primary.gradientFrom } : {}),
      ...(primary?.gradientTo ? { gradientTo: primary.gradientTo } : {}),
      strokeColor,
      strokeWidth,
      strokeDash: primary?.strokeDash ?? 'solid',
      customPath: formatRingsToLocalSvgPath(reg.rings, b.x, b.y),
      customPolygons,
    };
  });
}
