import { siteToLegacyPort } from '../presets/board-element-factories';
import type {
  BoardPortSide,
  IBoardConnectorElement,
  IBoardConnectorEndpoint,
  IBoardElement,
} from '../types/board-data';

export interface IBoardPoint {
  x: number;
  y: number;
}

export interface IBoardRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface IBoardConnectorComputedPath {
  points: IBoardPoint[];
  svgPath: string;
  labelPosition: IBoardPoint;
  startPort: BoardPortSide;
  endPort: BoardPortSide;
  startAngleRad: number;
  endAngleRad: number;
  bounds: IBoardRect;
}

const PORT_STUB_DISTANCE = 24;

export function getElementPortPoint(element: IBoardElement, port: BoardPortSide): IBoardPoint {
  const cx = element.x + element.width / 2;
  const cy = element.y + element.height / 2;
  switch (port) {
    case 'top':
      return { x: cx, y: element.y };
    case 'right':
      return { x: element.x + element.width, y: cy };
    case 'bottom':
      return { x: cx, y: element.y + element.height };
    case 'left':
      return { x: element.x, y: cy };
    case 'center':
    default:
      return { x: cx, y: cy };
  }
}

export function resolveAutoPortPair(
  fromEl: IBoardElement | undefined,
  toEl: IBoardElement | undefined,
  fallbackFrom: IBoardPoint,
  fallbackTo: IBoardPoint,
  explicitFromPort?: BoardPortSide,
  explicitToPort?: BoardPortSide
): { fromPort: BoardPortSide; toPort: BoardPortSide } {
  const fromCenter = fromEl
    ? { x: fromEl.x + fromEl.width / 2, y: fromEl.y + fromEl.height / 2 }
    : fallbackFrom;
  const toCenter = toEl
    ? { x: toEl.x + toEl.width / 2, y: toEl.y + toEl.height / 2 }
    : fallbackTo;

  const dx = toCenter.x - fromCenter.x;
  const dy = toCenter.y - fromCenter.y;

  let autoFrom: BoardPortSide = 'right';
  let autoTo: BoardPortSide = 'left';

  if (Math.abs(dx) >= Math.abs(dy)) {
    if (dx >= 0) {
      autoFrom = 'right';
      autoTo = 'left';
    } else {
      autoFrom = 'left';
      autoTo = 'right';
    }
  } else if (dy >= 0) {
    autoFrom = 'bottom';
    autoTo = 'top';
  } else {
    autoFrom = 'top';
    autoTo = 'bottom';
  }

  return {
    fromPort: explicitFromPort && explicitFromPort !== 'center' ? explicitFromPort : autoFrom,
    toPort: explicitToPort && explicitToPort !== 'center' ? explicitToPort : autoTo,
  };
}

function getPortNormal(port: BoardPortSide): IBoardPoint {
  switch (port) {
    case 'top':
      return { x: 0, y: -1 };
    case 'right':
      return { x: 1, y: 0 };
    case 'bottom':
      return { x: 0, y: 1 };
    case 'left':
      return { x: -1, y: 0 };
    case 'center':
    default:
      return { x: 1, y: 0 };
  }
}

function resolveEndpointPosition(
  ep: IBoardConnectorEndpoint | undefined,
  element: IBoardElement | undefined,
  resolvedPort: BoardPortSide,
  fallback: IBoardPoint
): IBoardPoint {
  if (element) {
    if (!ep?.port && typeof ep?.x === 'number' && typeof ep?.y === 'number') {
      return { x: ep.x, y: ep.y };
    }
    return getElementPortPoint(element, resolvedPort);
  }
  if (ep && typeof ep.x === 'number' && typeof ep.y === 'number') {
    return { x: ep.x, y: ep.y };
  }
  return fallback;
}

function simplifyOrthogonalPoints(raw: IBoardPoint[]): IBoardPoint[] {
  if (raw.length <= 2) return raw;
  const deduped: IBoardPoint[] = [raw[0]];
  for (let i = 1; i < raw.length; i += 1) {
    const prev = deduped[deduped.length - 1];
    const curr = raw[i];
    if (Math.hypot(curr.x - prev.x, curr.y - prev.y) > 0.25) {
      deduped.push(curr);
    }
  }
  if (deduped.length <= 2) return deduped;

  const simplified: IBoardPoint[] = [deduped[0]];
  for (let i = 1; i < deduped.length - 1; i += 1) {
    const a = simplified[simplified.length - 1];
    const b = deduped[i];
    const c = deduped[i + 1];
    const sameX = Math.abs(a.x - b.x) < 0.5 && Math.abs(b.x - c.x) < 0.5;
    const sameY = Math.abs(a.y - b.y) < 0.5 && Math.abs(b.y - c.y) < 0.5;
    if (!sameX && !sameY) {
      simplified.push(b);
    }
  }
  simplified.push(deduped[deduped.length - 1]);
  return simplified;
}

function routeManhattanBetweenStubs(
  start: IBoardPoint,
  startStub: IBoardPoint,
  endStub: IBoardPoint,
  end: IBoardPoint,
  startPort: BoardPortSide,
  endPort: BoardPortSide,
  fromBox?: IBoardRect,
  toBox?: IBoardRect
): IBoardPoint[] {
  const isStartHorizontal = startPort === 'left' || startPort === 'right';
  const isEndHorizontal = endPort === 'left' || endPort === 'right';

  const middle: IBoardPoint[] = [];

  if (isStartHorizontal && isEndHorizontal) {
    const startGoingRight = startPort === 'right';
    const endFacingLeft = endPort === 'left';
    const naturalForward =
      (startGoingRight && endFacingLeft && endStub.x >= startStub.x - 1) ||
      (!startGoingRight && !endFacingLeft && endStub.x <= startStub.x + 1);

    if (naturalForward || startPort === endPort) {
      const midX =
        startPort === endPort
          ? startPort === 'right'
            ? Math.max(startStub.x, endStub.x)
            : Math.min(startStub.x, endStub.x)
          : (startStub.x + endStub.x) / 2;
      middle.push({ x: midX, y: startStub.y }, { x: midX, y: endStub.y });
    } else {
      // Detour vertically around source & target boxes so line never cuts through nodes
      const topClear = Math.min(
        fromBox ? fromBox.y - PORT_STUB_DISTANCE : startStub.y - 40,
        toBox ? toBox.y - PORT_STUB_DISTANCE : endStub.y - 40
      );
      const bottomClear = Math.max(
        fromBox ? fromBox.y + fromBox.height + PORT_STUB_DISTANCE : startStub.y + 40,
        toBox ? toBox.y + toBox.height + PORT_STUB_DISTANCE : endStub.y + 40
      );
      const avgY = (startStub.y + endStub.y) / 2;
      const detourY =
        Math.abs(avgY - topClear) <= Math.abs(bottomClear - avgY) ? topClear : bottomClear;
      middle.push({ x: startStub.x, y: detourY }, { x: endStub.x, y: detourY });
    }
  } else if (!isStartHorizontal && !isEndHorizontal) {
    const startGoingDown = startPort === 'bottom';
    const endFacingTop = endPort === 'top';
    const naturalForward =
      (startGoingDown && endFacingTop && endStub.y >= startStub.y - 1) ||
      (!startGoingDown && !endFacingTop && endStub.y <= startStub.y + 1);

    if (naturalForward || startPort === endPort) {
      const midY =
        startPort === endPort
          ? startPort === 'bottom'
            ? Math.max(startStub.y, endStub.y)
            : Math.min(startStub.y, endStub.y)
          : (startStub.y + endStub.y) / 2;
      middle.push({ x: startStub.x, y: midY }, { x: endStub.x, y: midY });
    } else {
      const leftClear = Math.min(
        fromBox ? fromBox.x - PORT_STUB_DISTANCE : startStub.x - 40,
        toBox ? toBox.x - PORT_STUB_DISTANCE : endStub.x - 40
      );
      const rightClear = Math.max(
        fromBox ? fromBox.x + fromBox.width + PORT_STUB_DISTANCE : startStub.x + 40,
        toBox ? toBox.x + toBox.width + PORT_STUB_DISTANCE : endStub.x + 40
      );
      const avgX = (startStub.x + endStub.x) / 2;
      const detourX =
        Math.abs(avgX - leftClear) <= Math.abs(rightClear - avgX) ? leftClear : rightClear;
      middle.push({ x: detourX, y: startStub.y }, { x: detourX, y: endStub.y });
    }
  } else if (isStartHorizontal && !isEndHorizontal) {
    // L-turn or Z-turn
    const canSingleCorner =
      ((startPort === 'right' && endStub.x >= startStub.x - 1) ||
        (startPort === 'left' && endStub.x <= startStub.x + 1)) &&
      ((endPort === 'top' && startStub.y <= endStub.y + 1) ||
        (endPort === 'bottom' && startStub.y >= endStub.y - 1));
    if (canSingleCorner) {
      middle.push({ x: endStub.x, y: startStub.y });
    } else {
      middle.push(
        { x: startStub.x, y: endStub.y }
      );
    }
  } else {
    // Start vertical, End horizontal
    const canSingleCorner =
      ((startPort === 'bottom' && endStub.y >= startStub.y - 1) ||
        (startPort === 'top' && endStub.y <= startStub.y + 1)) &&
      ((endPort === 'left' && startStub.x <= endStub.x + 1) ||
        (endPort === 'right' && startStub.x >= endStub.x - 1));
    if (canSingleCorner) {
      middle.push({ x: startStub.x, y: endStub.y });
    } else {
      middle.push({ x: endStub.x, y: startStub.y });
    }
  }

  return simplifyOrthogonalPoints([start, startStub, ...middle, endStub, end]);
}

function orthogonalizeWaypoints(points: IBoardPoint[]): IBoardPoint[] {
  if (points.length <= 1) return points;
  const result: IBoardPoint[] = [points[0]];
  for (let i = 1; i < points.length; i += 1) {
    const prev = result[result.length - 1];
    const next = points[i];
    if (Math.abs(prev.x - next.x) > 0.5 && Math.abs(prev.y - next.y) > 0.5) {
      if (Math.abs(next.x - prev.x) >= Math.abs(next.y - prev.y)) {
        result.push({ x: next.x, y: prev.y });
      } else {
        result.push({ x: prev.x, y: next.y });
      }
    }
    result.push(next);
  }
  return simplifyOrthogonalPoints(result);
}

function computePolylineMidpoint(points: IBoardPoint[]): IBoardPoint {
  if (points.length === 0) return { x: 0, y: 0 };
  if (points.length === 1) return { ...points[0] };

  let totalLen = 0;
  const segLens: number[] = [];
  for (let i = 0; i < points.length - 1; i += 1) {
    const len = Math.hypot(points[i + 1].x - points[i].x, points[i + 1].y - points[i].y);
    segLens.push(len);
    totalLen += len;
  }
  if (totalLen < 1e-6) return { ...points[0] };

  const half = totalLen / 2;
  let acc = 0;
  for (let i = 0; i < segLens.length; i += 1) {
    if (acc + segLens[i] >= half && segLens[i] > 1e-6) {
      const t = (half - acc) / segLens[i];
      return {
        x: points[i].x + (points[i + 1].x - points[i].x) * t,
        y: points[i].y + (points[i + 1].y - points[i].y) * t,
      };
    }
    acc += segLens[i];
  }
  return { ...points[points.length - 1] };
}

function computeBounds(points: IBoardPoint[]): IBoardRect {
  if (points.length === 0) {
    return { x: 0, y: 0, width: 1, height: 1 };
  }
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const p of points) {
    if (p.x < minX) minX = p.x;
    if (p.y < minY) minY = p.y;
    if (p.x > maxX) maxX = p.x;
    if (p.y > maxY) maxY = p.y;
  }
  return {
    x: minX,
    y: minY,
    width: Math.max(1, maxX - minX),
    height: Math.max(1, maxY - minY),
  };
}

function fmt(n: number): string {
  return Number(n.toFixed(2)).toString();
}

/**
 * Pure-TS Board Smart Connector Router supporting `'straight'`, `'orthogonal'` (Manhattan),
 * and `'curved'` (smooth cubic Bezier) routes between element ports or free coordinates.
 */
export function computeBoardConnectorPath(
  connector: IBoardConnectorElement,
  elements: Record<string, IBoardElement> | IBoardElement[]
): IBoardConnectorComputedPath {
  const elementMap: Record<string, IBoardElement> = Array.isArray(elements)
    ? Object.fromEntries(elements.map((el) => [el.id, el]))
    : elements;

  const cd = connector.connectorData;
  const startFromId =
    cd?.start && cd.start.kind !== 'free' ? cd.start.shapeId : connector.from?.elementId;
  const endToId =
    cd?.end && cd.end.kind !== 'free' ? cd.end.shapeId : connector.to?.elementId;

  const fromEl = startFromId ? elementMap[startFromId] : undefined;
  const toEl = endToId ? elementMap[endToId] : undefined;

  const explicitFromPort: BoardPortSide | undefined =
    cd?.start?.kind === 'shapeSite'
      ? siteToLegacyPort(cd.start.connectionSiteId)
      : connector.from?.port;
  const explicitToPort: BoardPortSide | undefined =
    cd?.end?.kind === 'shapeSite'
      ? siteToLegacyPort(cd.end.connectionSiteId)
      : connector.to?.port;

  const fallbackStart: IBoardPoint =
    cd?.start?.kind === 'free'
      ? { x: cd.start.x, y: cd.start.y }
      : {
          x: connector.from?.x ?? connector.x,
          y: connector.from?.y ?? connector.y,
        };
  const fallbackEnd: IBoardPoint =
    cd?.end?.kind === 'free'
      ? { x: cd.end.x, y: cd.end.y }
      : {
          x: connector.to?.x ?? connector.x + connector.width,
          y: connector.to?.y ?? connector.y + connector.height,
        };

  const { fromPort, toPort } = resolveAutoPortPair(
    fromEl,
    toEl,
    fallbackStart,
    fallbackEnd,
    explicitFromPort,
    explicitToPort
  );

  const start: IBoardPoint =
    cd?.start?.kind === 'lifeline' && fromEl
      ? { x: fromEl.x + fromEl.width / 2, y: fromEl.y + cd.start.offsetY }
      : resolveEndpointPosition(connector.from, fromEl, fromPort, fallbackStart);
  const end: IBoardPoint =
    cd?.end?.kind === 'lifeline' && toEl
      ? { x: toEl.x + toEl.width / 2, y: toEl.y + cd.end.offsetY }
      : resolveEndpointPosition(connector.to, toEl, toPort, fallbackEnd);

  const waypoints = (
    cd?.waypoints && cd.waypoints.length > 0 ? cd.waypoints : (connector.waypoints ?? [])
  ).map((p) => ({ x: p.x, y: p.y }));

  const effectiveRouteType =
    cd?.routing === 'curve'
      ? 'curved'
      : cd?.routing === 'straight' || cd?.routing === 'freePolyline'
        ? 'straight'
        : connector.routeType === 'curve'
          ? 'curved'
          : connector.routeType === 'freePolyline'
            ? 'straight'
            : connector.routeType;

  if (effectiveRouteType === 'straight') {
    const pts = [start, ...waypoints, end];
    const svgPath = pts
      .map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${fmt(p.x)} ${fmt(p.y)}`)
      .join(' ');
    const startAngleRad =
      pts.length >= 2 ? Math.atan2(pts[1].y - pts[0].y, pts[1].x - pts[0].x) : 0;
    const endAngleRad =
      pts.length >= 2
        ? Math.atan2(
            pts[pts.length - 1].y - pts[pts.length - 2].y,
            pts[pts.length - 1].x - pts[pts.length - 2].x
          )
        : 0;
    return {
      points: pts,
      svgPath,
      labelPosition: computePolylineMidpoint(pts),
      startPort: fromPort,
      endPort: toPort,
      startAngleRad,
      endAngleRad,
      bounds: computeBounds(pts),
    };
  }

  if (effectiveRouteType === 'curved') {
    if (waypoints.length > 0) {
      const pts = [start, ...waypoints, end];
      let d = `M ${fmt(pts[0].x)} ${fmt(pts[0].y)}`;
      for (let i = 0; i < pts.length - 1; i += 1) {
        const p0 = pts[i];
        const p1 = pts[i + 1];
        const mx = (p0.x + p1.x) / 2;
        d += ` C ${fmt(mx)} ${fmt(p0.y)}, ${fmt(mx)} ${fmt(p1.y)}, ${fmt(p1.x)} ${fmt(p1.y)}`;
      }
      return {
        points: pts,
        svgPath: d,
        labelPosition: computePolylineMidpoint(pts),
        startPort: fromPort,
        endPort: toPort,
        startAngleRad: Math.atan2(pts[1].y - pts[0].y, pts[1].x - pts[0].x),
        endAngleRad: Math.atan2(
          pts[pts.length - 1].y - pts[pts.length - 2].y,
          pts[pts.length - 1].x - pts[pts.length - 2].x
        ),
        bounds: computeBounds(pts),
      };
    }

    const nStart = getPortNormal(fromPort);
    const nEnd = getPortNormal(toPort);
    const dist = Math.hypot(end.x - start.x, end.y - start.y);
    const offset = Math.max(40, Math.min(180, dist * 0.45));
    const c1: IBoardPoint = { x: start.x + nStart.x * offset, y: start.y + nStart.y * offset };
    const c2: IBoardPoint = { x: end.x + nEnd.x * offset, y: end.y + nEnd.y * offset };

    // Cubic bezier midpoint at t = 0.5
    const mid: IBoardPoint = {
      x: 0.125 * start.x + 0.375 * c1.x + 0.375 * c2.x + 0.125 * end.x,
      y: 0.125 * start.y + 0.375 * c1.y + 0.375 * c2.y + 0.125 * end.y,
    };

    const svgPath = `M ${fmt(start.x)} ${fmt(start.y)} C ${fmt(c1.x)} ${fmt(c1.y)}, ${fmt(c2.x)} ${fmt(c2.y)}, ${fmt(end.x)} ${fmt(end.y)}`;
    return {
      points: [start, mid, end],
      svgPath,
      labelPosition: mid,
      startPort: fromPort,
      endPort: toPort,
      startAngleRad: Math.atan2(c1.y - start.y, c1.x - start.x),
      endAngleRad: Math.atan2(end.y - c2.y, end.x - c2.x),
      bounds: computeBounds([start, c1, c2, end]),
    };
  }

  // Orthogonal Manhattan router
  let orthoPoints: IBoardPoint[];
  if (waypoints.length > 0) {
    orthoPoints = orthogonalizeWaypoints([start, ...waypoints, end]);
  } else {
    const nStart = getPortNormal(fromPort);
    const nEnd = getPortNormal(toPort);
    const stubDist = Math.min(
      PORT_STUB_DISTANCE,
      Math.max(12, Math.hypot(end.x - start.x, end.y - start.y) * 0.35)
    );
    const startStub: IBoardPoint = fromEl
      ? { x: start.x + nStart.x * stubDist, y: start.y + nStart.y * stubDist }
      : { ...start };
    const endStub: IBoardPoint = toEl
      ? { x: end.x + nEnd.x * stubDist, y: end.y + nEnd.y * stubDist }
      : { ...end };

    orthoPoints = routeManhattanBetweenStubs(
      start,
      startStub,
      endStub,
      end,
      fromPort,
      toPort,
      fromEl,
      toEl
    );
  }

  const svgPath = orthoPoints
    .map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${fmt(p.x)} ${fmt(p.y)}`)
    .join(' ');
  const startAngleRad =
    orthoPoints.length >= 2
      ? Math.atan2(orthoPoints[1].y - orthoPoints[0].y, orthoPoints[1].x - orthoPoints[0].x)
      : 0;
  const endAngleRad =
    orthoPoints.length >= 2
      ? Math.atan2(
          orthoPoints[orthoPoints.length - 1].y - orthoPoints[orthoPoints.length - 2].y,
          orthoPoints[orthoPoints.length - 1].x - orthoPoints[orthoPoints.length - 2].x
        )
      : 0;

  return {
    points: orthoPoints,
    svgPath,
    labelPosition: computePolylineMidpoint(orthoPoints),
    startPort: fromPort,
    endPort: toPort,
    startAngleRad,
    endAngleRad,
    bounds: computeBounds(orthoPoints),
  };
}
