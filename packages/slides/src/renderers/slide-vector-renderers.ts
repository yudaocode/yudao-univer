import { Tools } from '@univerjs/core';
import {
  documentDataToPlainText,
  type ISlideChartElement,
  type ISlideConnectorElement,
  type ISlideElement,
  type ISlideGroupElement,
  type ISlideLayout,
  type ISlideMediaElement,
  type ISlidePage,
  type ISlideSmartArtElement,
  type ISlideSmartArtItem,
  type ISlideTheme,
  type ISlideUnitData,
  type ISmartArtPresentationShape,
  mapPresetToInternalShape,
  rebuildSmartArtPresentationShapes,
  ShapeTypeEnum,
  SLIDE_THEME_PRESETS,
  type SlideShapeKind,
  type SlideTextWarpPreset,
  SmartArtPresentationShapeRoleEnum,
  smartArtItemsToData,
} from '../types/slide-data';

export function escapeSvgXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function svgToDataUri(svg: string): string {
  const bytes = new TextEncoder().encode(svg);
  let binary = '';
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  const base64 =
    typeof btoa === 'function'
      ? btoa(binary)
      : Buffer.from(bytes).toString('base64');
  return `data:image/svg+xml;base64,${base64}`;
}

export function resolveChartPalette(chartColors?: string[], theme?: ISlideTheme): string[] {
  if (chartColors && chartColors.length > 0) return chartColors;
  const c = (theme ?? SLIDE_THEME_PRESETS[0]).colors;
  return [c.accent1, c.accent2, c.accent3, c.accent4, c.accent5, c.accent6, c.primary];
}

export function getShapePolygonPoints(
  shapeType: SlideShapeKind,
  w: number,
  h: number
): Array<{ x: number; y: number }> {
  const cx = w / 2;
  const cy = h / 2;

  switch (shapeType) {
    case 'triangle':
      return [
        { x: cx, y: 0 },
        { x: w, y: h },
        { x: 0, y: h },
      ];
    case 'diamond':
      return [
        { x: cx, y: 0 },
        { x: w, y: cy },
        { x: cx, y: h },
        { x: 0, y: cy },
      ];
    case 'parallelogram': {
      const skew = Math.min(w * 0.2, h * 0.5);
      return [
        { x: skew, y: 0 },
        { x: w, y: 0 },
        { x: w - skew, y: h },
        { x: 0, y: h },
      ];
    }
    case 'pentagon':
    case 'hexagon':
    case 'octagon': {
      const sides = shapeType === 'pentagon' ? 5 : shapeType === 'hexagon' ? 6 : 8;
      const offsetAngle = shapeType === 'octagon' ? Math.PI / 8 : -Math.PI / 2;
      const pts: Array<{ x: number; y: number }> = [];
      for (let i = 0; i < sides; i++) {
        const angle = offsetAngle + (i * 2 * Math.PI) / sides;
        pts.push({
          x: cx + cx * Math.cos(angle),
          y: cy + cy * Math.sin(angle),
        });
      }
      return pts;
    }
    case 'star':
    case 'star5': {
      const pts: Array<{ x: number; y: number }> = [];
      for (let i = 0; i < 10; i++) {
        const r = i % 2 === 0 ? 1 : 0.4;
        const angle = -Math.PI / 2 + (i * Math.PI) / 5;
        pts.push({
          x: cx + cx * r * Math.cos(angle),
          y: cy + cy * r * Math.sin(angle),
        });
      }
      return pts;
    }
    case 'arrowRight':
    case 'rightArrow': {
      const headW = Math.min(w * 0.36, h * 0.75);
      const shaftTop = h * 0.26;
      const shaftBottom = h * 0.74;
      return [
        { x: 0, y: shaftTop },
        { x: w - headW, y: shaftTop },
        { x: w - headW, y: 0 },
        { x: w, y: cy },
        { x: w - headW, y: h },
        { x: w - headW, y: shaftBottom },
        { x: 0, y: shaftBottom },
      ];
    }
    case 'leftArrow': {
      const headW = Math.min(w * 0.36, h * 0.75);
      const shaftTop = h * 0.26;
      const shaftBottom = h * 0.74;
      return [
        { x: w, y: shaftTop },
        { x: headW, y: shaftTop },
        { x: headW, y: 0 },
        { x: 0, y: cy },
        { x: headW, y: h },
        { x: headW, y: shaftBottom },
        { x: w, y: shaftBottom },
      ];
    }
    case 'chevron': {
      const notch = Math.min(w * 0.22, h * 0.45);
      return [
        { x: 0, y: 0 },
        { x: w - notch, y: 0 },
        { x: w, y: cy },
        { x: w - notch, y: h },
        { x: 0, y: h },
        { x: notch, y: cy },
      ];
    }
    case 'callout': {
      const bodyH = h * 0.78;
      return [
        { x: 0, y: 0 },
        { x: w, y: 0 },
        { x: w, y: bodyH },
        { x: w * 0.42, y: bodyH },
        { x: w * 0.24, y: h },
        { x: w * 0.26, y: bodyH },
        { x: 0, y: bodyH },
      ];
    }
    case 'plus': {
      const armX1 = w * 0.34;
      const armX2 = w * 0.66;
      const armY1 = h * 0.34;
      const armY2 = h * 0.66;
      return [
        { x: armX1, y: 0 },
        { x: armX2, y: 0 },
        { x: armX2, y: armY1 },
        { x: w, y: armY1 },
        { x: w, y: armY2 },
        { x: armX2, y: armY2 },
        { x: armX2, y: h },
        { x: armX1, y: h },
        { x: armX1, y: armY2 },
        { x: 0, y: armY2 },
        { x: 0, y: armY1 },
        { x: armX1, y: armY1 },
      ];
    }
    default:
      return [
        { x: 0, y: 0 },
        { x: w, y: 0 },
        { x: w, y: h },
        { x: 0, y: h },
      ];
  }
}

export function getShapeSvgPath(
  shapeType: SlideShapeKind,
  width: number,
  height: number,
  cornerRadius = 8,
  customPath?: string,
  customPolygons?: Array<Array<{ x: number; y: number }>>
): string {
  const w = Math.max(1, width);
  const h = Math.max(1, height);

  if (customPolygons && customPolygons.length > 0) {
    return customPolygons
      .map((ring) =>
        ring
          .map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${(p.x * w).toFixed(2)} ${(p.y * h).toFixed(2)}`)
          .concat('Z')
          .join(' ')
      )
      .join(' ');
  }
  if (shapeType === 'custom' && customPath) {
    return customPath;
  }

  if (shapeType === 'rect') {
    return `M 0 0 H ${w} V ${h} H 0 Z`;
  }
  if (shapeType === 'roundRect') {
    const r = Math.max(0, Math.min(cornerRadius, w / 2, h / 2));
    return `M ${r} 0 H ${w - r} Q ${w} 0 ${w} ${r} V ${h - r} Q ${w} ${h} ${w - r} ${h} H ${r} Q 0 ${h} 0 ${h - r} V ${r} Q 0 0 ${r} 0 Z`;
  }
  if (shapeType === 'ellipse') {
    const rx = w / 2;
    const ry = h / 2;
    return `M ${rx} 0 A ${rx} ${ry} 0 1 1 ${rx} ${h} A ${rx} ${ry} 0 1 1 ${rx} 0 Z`;
  }
  if (shapeType === 'cloud') {
    return [
      `M ${w * 0.25} ${h * 0.78}`,
      `C ${w * 0.08} ${h * 0.78} ${w * 0.04} ${h * 0.52} ${w * 0.18} ${h * 0.42}`,
      `C ${w * 0.16} ${h * 0.2} ${w * 0.38} ${h * 0.12} ${w * 0.5} ${h * 0.24}`,
      `C ${w * 0.62} ${h * 0.08} ${w * 0.86} ${h * 0.18} ${w * 0.84} ${h * 0.4}`,
      `C ${w * 0.97} ${h * 0.48} ${w * 0.94} ${h * 0.78} ${w * 0.76} ${h * 0.78}`,
      'Z',
    ].join(' ');
  }

  const pts = getShapePolygonPoints(shapeType, w, h);
  return pts
    .map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x.toFixed(2)} ${p.y.toFixed(2)}`)
    .concat('Z')
    .join(' ');
}

export function getPresetClipSvgPath(
  prstGeom: string | undefined,
  width: number,
  height: number,
  adjustValues?: Record<string, number>
): string | null {
  if (!prstGeom || prstGeom === 'rect' || prstGeom === 'none') {
    return null;
  }
  const w = Math.max(1, width);
  const h = Math.max(1, height);
  const adj = adjustValues?.adj;
  const cornerRadius =
    adj !== undefined
      ? Math.max(0, Math.round((adj / 50000) * (Math.min(w, h) / 2)))
      : Math.min(18, Math.min(w, h) * 0.16);
  if (prstGeom === ShapeTypeEnum.Trapezoid || prstGeom === 'trapezoid') {
    const inset = w * 0.18;
    return `M ${inset.toFixed(2)} 0 L ${(w - inset).toFixed(2)} 0 L ${w.toFixed(2)} ${h.toFixed(2)} L 0 ${h.toFixed(2)} Z`;
  }
  if (prstGeom === ShapeTypeEnum.NonIsoscelesTrapezoid || prstGeom === 'nonIsoscelesTrapezoid') {
    const inset = w * 0.18;
    return `M 0 0 L ${w.toFixed(2)} 0 L ${(w - inset).toFixed(2)} ${h.toFixed(2)} L ${inset.toFixed(2)} ${h.toFixed(2)} Z`;
  }
  const mapped = mapPresetToInternalShape(prstGeom);
  return getShapeSvgPath(mapped, w, h, cornerRadius);
}

export function getTextWarpSvgPath(
  preset: SlideTextWarpPreset | undefined,
  width: number,
  height: number
): string | null {
  if (!preset || preset === 'none') return null;
  const w = Math.max(16, width);
  const h = Math.max(16, height);
  const pad = Math.min(12, w * 0.06);

  switch (preset) {
    case 'archUp':
      return `M ${pad.toFixed(1)} ${(h * 0.78).toFixed(1)} Q ${(w / 2).toFixed(1)} ${(h * 0.12).toFixed(1)} ${(w - pad).toFixed(1)} ${(h * 0.78).toFixed(1)}`;
    case 'archDown':
      return `M ${pad.toFixed(1)} ${(h * 0.26).toFixed(1)} Q ${(w / 2).toFixed(1)} ${(h * 0.9).toFixed(1)} ${(w - pad).toFixed(1)} ${(h * 0.26).toFixed(1)}`;
    case 'wave':
      return `M ${pad.toFixed(1)} ${(h * 0.54).toFixed(1)} C ${(w * 0.34).toFixed(1)} ${(h * 0.14).toFixed(1)}, ${(w * 0.66).toFixed(1)} ${(h * 0.94).toFixed(1)}, ${(w - pad).toFixed(1)} ${(h * 0.54).toFixed(1)}`;
    case 'inflate':
      return `M ${pad.toFixed(1)} ${(h * 0.62).toFixed(1)} Q ${(w / 2).toFixed(1)} ${(h * 0.28).toFixed(1)} ${(w - pad).toFixed(1)} ${(h * 0.62).toFixed(1)}`;
    case 'slantUp':
      return `M ${pad.toFixed(1)} ${(h * 0.78).toFixed(1)} L ${(w - pad).toFixed(1)} ${(h * 0.28).toFixed(1)}`;
    default:
      return null;
  }
}

export function scaleSlideElementRecursive(
  el: ISlideElement,
  sx: number,
  sy: number,
  offsetX = 0,
  offsetY = 0
): ISlideElement {
  const next = Tools.deepClone(el);
  next.x = Number((offsetX + next.x * sx).toFixed(2));
  next.y = Number((offsetY + next.y * sy).toFixed(2));
  next.width = Math.max(1, Number((next.width * sx).toFixed(2)));
  next.height = Math.max(1, Number((next.height * sy).toFixed(2)));

  if (next.type === 'connector') {
    if (next.startX !== undefined) next.startX = Number((offsetX + next.startX * sx).toFixed(2));
    if (next.startY !== undefined) next.startY = Number((offsetY + next.startY * sy).toFixed(2));
    if (next.endX !== undefined) next.endX = Number((offsetX + next.endX * sx).toFixed(2));
    if (next.endY !== undefined) next.endY = Number((offsetY + next.endY * sy).toFixed(2));
  } else if (next.type === 'table') {
    next.colWidths = next.colWidths.map((cw) => Number((cw * sx).toFixed(2)));
    next.rowHeights = next.rowHeights.map((rh) => Number((rh * sy).toFixed(2)));
  } else if (next.type === 'shape' && next.shapeType === 'custom' && next.customPolygons) {
    next.customPath = getShapeSvgPath(
      'custom',
      next.width,
      next.height,
      next.cornerRadius,
      next.customPath,
      next.customPolygons
    );
  } else if (next.type === 'group') {
    const baseW = next.childExtentWidth || el.width || 1;
    const baseH = next.childExtentHeight || el.height || 1;
    const gSx = next.width / Math.max(1, baseW);
    const gSy = next.height / Math.max(1, baseH);
    next.children = next.children.map((ch) => scaleSlideElementRecursive(ch, gSx, gSy, 0, 0));
    next.childExtentWidth = next.width;
    next.childExtentHeight = next.height;
  }

  return next;
}

/**
 * Resolves a group element's children into slide world coordinates with proportional scaling
 * when `group.width` or `group.height` has changed relative to `childExtentWidth` / `childExtentHeight`.
 */
export function resolveGroupChildrenInWorld(
  group: ISlideGroupElement,
  options?: { applyGroupTransform?: boolean }
): ISlideElement[] {
  const baseW = group.childExtentWidth && group.childExtentWidth > 0 ? group.childExtentWidth : group.width || 1;
  const baseH = group.childExtentHeight && group.childExtentHeight > 0 ? group.childExtentHeight : group.height || 1;
  const sx = Math.max(1, group.width) / Math.max(1, baseW);
  const sy = Math.max(1, group.height) / Math.max(1, baseH);
  const offsetX = options?.applyGroupTransform === false ? 0 : group.x;
  const offsetY = options?.applyGroupTransform === false ? 0 : group.y;

  return (group.children ?? []).map((child) => {
    const scaled = scaleSlideElementRecursive(child, sx, sy, offsetX, offsetY);
    if (options?.applyGroupTransform !== false) {
      if (group.rotation) {
        scaled.rotation = ((scaled.rotation ?? 0) + group.rotation) % 360;
      }
      if (group.opacity !== undefined && group.opacity < 1) {
        scaled.opacity = Number(((scaled.opacity ?? 1) * group.opacity).toFixed(4));
      }
    }
    return scaled;
  });
}

export interface IResolvedConnectorGeometry {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  midX: number;
  midY: number;
  pathD: string;
  endAngleRad: number;
  startAngleRad: number;
}

export function resolveConnectorEndpoints(
  connector: ISlideConnectorElement,
  elementsMap?: Record<string, ISlideElement>
): IResolvedConnectorGeometry {
  let x1 = connector.startX ?? connector.x;
  let y1 = connector.startY ?? connector.y;
  let x2 = connector.endX ?? connector.x + connector.width;
  let y2 = connector.endY ?? connector.y + connector.height;

  const fromEl = connector.fromElementId && elementsMap ? elementsMap[connector.fromElementId] : undefined;
  const toEl = connector.toElementId && elementsMap ? elementsMap[connector.toElementId] : undefined;

  if (fromEl && toEl) {
    const fcx = fromEl.x + fromEl.width / 2;
    const fcy = fromEl.y + fromEl.height / 2;
    const tcx = toEl.x + toEl.width / 2;
    const tcy = toEl.y + toEl.height / 2;
    const dx = tcx - fcx;
    const dy = tcy - fcy;
    if (Math.abs(dx) >= Math.abs(dy)) {
      if (dx >= 0) {
        x1 = fromEl.x + fromEl.width;
        y1 = fcy;
        x2 = toEl.x;
        y2 = tcy;
      } else {
        x1 = fromEl.x;
        y1 = fcy;
        x2 = toEl.x + toEl.width;
        y2 = tcy;
      }
    } else if (dy >= 0) {
      x1 = fcx;
      y1 = fromEl.y + fromEl.height;
      x2 = tcx;
      y2 = toEl.y;
    } else {
      x1 = fcx;
      y1 = fromEl.y;
      x2 = tcx;
      y2 = toEl.y + toEl.height;
    }
  } else if (fromEl) {
    x1 = fromEl.x + fromEl.width;
    y1 = fromEl.y + fromEl.height / 2;
  } else if (toEl) {
    x2 = toEl.x;
    y2 = toEl.y + toEl.height / 2;
  }

  const midX = (x1 + x2) / 2;
  const midY = (y1 + y2) / 2;
  let pathD: string;
  let endAngleRad = Math.atan2(y2 - y1, x2 - x1);
  let startAngleRad = Math.atan2(y1 - y2, x1 - x2);

  if (connector.connectorType === 'elbow') {
    pathD = `M ${x1.toFixed(1)} ${y1.toFixed(1)} L ${midX.toFixed(1)} ${y1.toFixed(1)} L ${midX.toFixed(1)} ${y2.toFixed(1)} L ${x2.toFixed(1)} ${y2.toFixed(1)}`;
    endAngleRad = x2 >= midX ? 0 : Math.PI;
    startAngleRad = x1 <= midX ? Math.PI : 0;
  } else if (connector.connectorType === 'curved') {
    pathD = `M ${x1.toFixed(1)} ${y1.toFixed(1)} C ${midX.toFixed(1)} ${y1.toFixed(1)}, ${midX.toFixed(1)} ${y2.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;
    endAngleRad = x2 >= midX ? 0 : Math.PI;
    startAngleRad = x1 <= midX ? Math.PI : 0;
  } else {
    pathD = `M ${x1.toFixed(1)} ${y1.toFixed(1)} L ${x2.toFixed(1)} ${y2.toFixed(1)}`;
  }

  return { x1, y1, x2, y2, midX, midY, pathD, endAngleRad, startAngleRad };
}

function formatChartNumber(n: number): string {
  if (!Number.isFinite(n)) return '0';
  if (Math.abs(n) >= 1_000_000) return `${(n / 1_000_000).toFixed(1)}M`;
  if (Math.abs(n) >= 10_000) return `${(n / 1_000).toFixed(1)}K`;
  return Number.isInteger(n) ? String(n) : n.toFixed(1);
}

/**
 * Pure-TS crisp vector SVG renderer for Slide Charts (all 25 extended chart types including
 * `column`, `columnStacked`, `column3d`, `bar`, `barStacked`, `bar3d`, `line`, `area`, `pie`, `pie3d`,
 * `doughnut`, `scatter`, `bubble`, `radar`, `combo`, `funnel`, `waterfall`, `treemap`, `sunburst`,
 * `histogram`, `boxplot`, `sankey`, `heatmap`, `gauge`, and `candlestick`).
 */
export function renderSlideChartToSvg(chart: ISlideChartElement, theme?: ISlideTheme): string {
  const w = Math.max(160, Math.round(chart.width || 420));
  const h = Math.max(120, Math.round(chart.height || 260));
  const palette = resolveChartPalette(chart.colors, theme);
  const textColor = theme?.colors.text ?? '#0f172a';
  const mutedColor = '#64748b';
  const gridColor = 'rgba(148, 163, 184, 0.28)';
  const fontFamily = theme?.minorFont ?? 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif';

  const categories =
    Array.isArray(chart.categories) && chart.categories.length > 0
      ? chart.categories
      : ['Q1', 'Q2', 'Q3', 'Q4'];
  const series =
    Array.isArray(chart.series) && chart.series.length > 0
      ? chart.series.map((s) => ({
          ...s,
          values: Array.isArray(s.values)
            ? s.values
            : Array.isArray((s as unknown as { data?: number[] }).data)
              ? (s as unknown as { data: number[] }).data
              : [],
        }))
      : [{ name: 'Series 1', values: categories.map((_, idx) => (idx + 1) * 25) }];

  const chartType = chart.chartType;
  const titleHeight = chart.title ? 28 : 8;
  const hideSeriesLegendTypes = new Set([
    'pie',
    'pie3d',
    'doughnut',
    'funnel',
    'treemap',
    'sunburst',
    'gauge',
    'sankey',
    'heatmap',
  ]);
  const showLegend = chart.showLegend !== false;
  const legendHeight = showLegend && !hideSeriesLegendTypes.has(chartType) ? 26 : 6;
  const parts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" data-chart-type="${escapeSvgXml(chartType)}" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${escapeSvgXml(fontFamily)}">`,
    `<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="8" fill="#ffffff" fill-opacity="0.94" stroke="rgba(148,163,184,0.35)" stroke-width="1"/>`,
  ];

  if (chart.title) {
    parts.push(
      `<text x="${(w / 2).toFixed(1)}" y="21" text-anchor="middle" font-size="13" font-weight="700" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(chart.title)}</text>`
    );
  }

  if (chartType === 'pie' || chartType === 'doughnut' || chartType === 'pie3d') {
    const vals = categories.map((_, idx) => Math.max(0, Number(series[0]?.values[idx] ?? 0)));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = showLegend ? w * 0.4 : w * 0.5;
    const cy = titleHeight + (h - titleHeight - 10) / 2;
    const outerR = Math.max(24, Math.min(w * (showLegend ? 0.32 : 0.4), (h - titleHeight - 20) / 2));
    const rx = outerR;
    const ry = chartType === 'pie3d' ? outerR * 0.65 : outerR;
    const depth3d = chartType === 'pie3d' ? Math.max(8, outerR * 0.18) : 0;
    const innerR = chartType === 'doughnut' ? outerR * 0.54 : 0;

    if (chartType === 'pie3d') {
      parts.push(
        `<ellipse cx="${cx.toFixed(1)}" cy="${(cy + depth3d).toFixed(1)}" rx="${rx.toFixed(1)}" ry="${ry.toFixed(1)}" fill="rgba(15,23,42,0.22)"/>`
      );
    }

    let startAngle = -Math.PI / 2;
    vals.forEach((v, idx) => {
      const sliceAngle = (v / total) * Math.PI * 2;
      const endAngle = startAngle + sliceAngle;
      const color = palette[idx % palette.length];

      if (sliceAngle >= Math.PI * 2 - 0.0001) {
        parts.push(`<ellipse cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" rx="${rx.toFixed(1)}" ry="${ry.toFixed(1)}" fill="${escapeSvgXml(color)}"/>`);
        if (innerR > 0) {
          parts.push(`<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${innerR.toFixed(1)}" fill="#ffffff"/>`);
        }
      } else if (sliceAngle > 0.0001) {
        const x1 = cx + rx * Math.cos(startAngle);
        const y1 = cy + ry * Math.sin(startAngle);
        const x2 = cx + rx * Math.cos(endAngle);
        const y2 = cy + ry * Math.sin(endAngle);
        const largeArc = sliceAngle > Math.PI ? 1 : 0;

        if (chartType === 'pie3d' && (Math.sin(startAngle) > 0 || Math.sin(endAngle) > 0 || sliceAngle > Math.PI)) {
          parts.push(
            `<path d="M ${x1.toFixed(2)} ${y1.toFixed(2)} L ${x1.toFixed(2)} ${(y1 + depth3d).toFixed(2)} A ${rx.toFixed(2)} ${ry.toFixed(2)} 0 ${largeArc} 1 ${x2.toFixed(2)} ${(y2 + depth3d).toFixed(2)} L ${x2.toFixed(2)} ${y2.toFixed(2)} Z" fill="${escapeSvgXml(color)}" fill-opacity="0.72"/>`
          );
        }

        if (innerR > 0) {
          const ix1 = cx + innerR * Math.cos(endAngle);
          const iy1 = cy + innerR * Math.sin(endAngle);
          const ix2 = cx + innerR * Math.cos(startAngle);
          const iy2 = cy + innerR * Math.sin(startAngle);
          parts.push(
            `<path d="M ${x1.toFixed(2)} ${y1.toFixed(2)} A ${rx.toFixed(2)} ${ry.toFixed(2)} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} L ${ix1.toFixed(2)} ${iy1.toFixed(2)} A ${innerR.toFixed(2)} ${innerR.toFixed(2)} 0 ${largeArc} 0 ${ix2.toFixed(2)} ${iy2.toFixed(2)} Z" fill="${escapeSvgXml(color)}" stroke="#ffffff" stroke-width="1.5"/>`
          );
        } else {
          parts.push(
            `<path d="M ${cx.toFixed(2)} ${cy.toFixed(2)} L ${x1.toFixed(2)} ${y1.toFixed(2)} A ${rx.toFixed(2)} ${ry.toFixed(2)} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} Z" fill="${escapeSvgXml(color)}" stroke="#ffffff" stroke-width="1.5"/>`
          );
        }

        const midAngle = startAngle + sliceAngle / 2;
        const labelRx = innerR > 0 ? (rx + innerR) / 2 : rx * 0.65;
        const labelRy = innerR > 0 ? (ry + innerR) / 2 : ry * 0.65;
        const pct = Math.round((v / total) * 100);
        if (pct >= 7) {
          const lx = cx + labelRx * Math.cos(midAngle);
          const ly = cy + labelRy * Math.sin(midAngle);
          parts.push(
            `<text x="${lx.toFixed(1)}" y="${(ly + 3.5).toFixed(1)}" text-anchor="middle" font-size="10" font-weight="600" fill="#ffffff">${pct}%</text>`
          );
        }
      }
      startAngle = endAngle;
    });

    if (chartType === 'doughnut') {
      parts.push(
        `<text x="${cx.toFixed(1)}" y="${(cy + 4).toFixed(1)}" text-anchor="middle" font-size="12" font-weight="700" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(formatChartNumber(total))}</text>`
      );
    }

    if (showLegend) {
      const lx = w * 0.72;
      const startY = Math.max(titleHeight + 12, cy - categories.length * 10);
      categories.slice(0, 8).forEach((cat, idx) => {
        const ly = startY + idx * 20;
        const color = palette[idx % palette.length];
        parts.push(
          `<rect x="${lx.toFixed(1)}" y="${(ly - 8).toFixed(1)}" width="10" height="10" rx="2" fill="${escapeSvgXml(color)}"/>`,
          `<text x="${(lx + 15).toFixed(1)}" y="${ly.toFixed(1)}" font-size="10.5" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(cat)}</text>`
        );
      });
    }
  } else if (chartType === 'sunburst') {
    const cx = w / 2;
    const cy = titleHeight + (h - titleHeight - 8) / 2;
    const maxR = Math.max(30, Math.min(w * 0.4, (h - titleHeight - 18) / 2));
    const r0 = maxR * 0.24;
    const r1 = maxR * 0.62;
    const r2 = maxR;
    const innerVals = categories.map((_, i) => Math.max(1, Number(series[0]?.values[i] ?? 10)));
    const total = innerVals.reduce((a, b) => a + b, 0) || 1;
    let aStart = -Math.PI / 2;

    innerVals.forEach((v, idx) => {
      const sweep = (v / total) * Math.PI * 2;
      const aEnd = aStart + sweep;
      const color = palette[idx % palette.length];
      const large = sweep > Math.PI ? 1 : 0;
      const x1 = cx + r1 * Math.cos(aStart);
      const y1 = cy + r1 * Math.sin(aStart);
      const x2 = cx + r1 * Math.cos(aEnd);
      const y2 = cy + r1 * Math.sin(aEnd);
      const ix1 = cx + r0 * Math.cos(aEnd);
      const iy1 = cy + r0 * Math.sin(aEnd);
      const ix2 = cx + r0 * Math.cos(aStart);
      const iy2 = cy + r0 * Math.sin(aStart);
      parts.push(
        `<path d="M ${x1.toFixed(2)} ${y1.toFixed(2)} A ${r1.toFixed(2)} ${r1.toFixed(2)} 0 ${large} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} L ${ix1.toFixed(2)} ${iy1.toFixed(2)} A ${r0.toFixed(2)} ${r0.toFixed(2)} 0 ${large} 0 ${ix2.toFixed(2)} ${iy2.toFixed(2)} Z" fill="${escapeSvgXml(color)}" stroke="#ffffff" stroke-width="1.5"/>`
      );
      // Subdivide outer ring into 2 sub-arcs
      for (let sub = 0; sub < 2; sub++) {
        const sa1 = aStart + (sweep * sub) / 2;
        const sa2 = aStart + (sweep * (sub + 1)) / 2;
        const subLarge = sa2 - sa1 > Math.PI ? 1 : 0;
        const ox1 = cx + r2 * Math.cos(sa1);
        const oy1 = cy + r2 * Math.sin(sa1);
        const ox2 = cx + r2 * Math.cos(sa2);
        const oy2 = cy + r2 * Math.sin(sa2);
        const mx1 = cx + (r1 + 2) * Math.cos(sa2);
        const my1 = cy + (r1 + 2) * Math.sin(sa2);
        const mx2 = cx + (r1 + 2) * Math.cos(sa1);
        const my2 = cy + (r1 + 2) * Math.sin(sa1);
        parts.push(
          `<path d="M ${ox1.toFixed(2)} ${oy1.toFixed(2)} A ${r2.toFixed(2)} ${r2.toFixed(2)} 0 ${subLarge} 1 ${ox2.toFixed(2)} ${oy2.toFixed(2)} L ${mx1.toFixed(2)} ${my1.toFixed(2)} A ${(r1 + 2).toFixed(2)} ${(r1 + 2).toFixed(2)} 0 ${subLarge} 0 ${mx2.toFixed(2)} ${my2.toFixed(2)} Z" fill="${escapeSvgXml(color)}" fill-opacity="${sub === 0 ? '0.82' : '0.58'}" stroke="#ffffff" stroke-width="1.2"/>`
        );
      }
      aStart = aEnd;
    });
  } else if (chartType === 'radar') {
    const cx = w / 2;
    const cy = titleHeight + (h - titleHeight - legendHeight) / 2 + 4;
    const radius = Math.max(24, Math.min(w * 0.34, (h - titleHeight - legendHeight - 28) / 2));
    const count = Math.max(3, categories.length);
    let maxVal = 0;
    for (const s of series) {
      for (const v of s.values) {
        if (Number(v) > maxVal) maxVal = Number(v);
      }
    }
    if (maxVal <= 0) maxVal = 100;

    for (let ring = 1; ring <= 4; ring++) {
      const r = (radius * ring) / 4;
      const ringPts: string[] = [];
      for (let i = 0; i < count; i++) {
        const angle = -Math.PI / 2 + (i * Math.PI * 2) / count;
        ringPts.push(`${(cx + r * Math.cos(angle)).toFixed(1)},${(cy + r * Math.sin(angle)).toFixed(1)}`);
      }
      parts.push(`<polygon points="${ringPts.join(' ')}" fill="none" stroke="${gridColor}" stroke-width="1"/>`);
    }

    for (let i = 0; i < count; i++) {
      const angle = -Math.PI / 2 + (i * Math.PI * 2) / count;
      const ax = cx + radius * Math.cos(angle);
      const ay = cy + radius * Math.sin(angle);
      parts.push(`<line x1="${cx.toFixed(1)}" y1="${cy.toFixed(1)}" x2="${ax.toFixed(1)}" y2="${ay.toFixed(1)}" stroke="${gridColor}" stroke-width="1"/>`);
      const lx = cx + (radius + 14) * Math.cos(angle);
      const ly = cy + (radius + 14) * Math.sin(angle);
      parts.push(
        `<text x="${lx.toFixed(1)}" y="${(ly + 3).toFixed(1)}" text-anchor="middle" font-size="10" fill="${mutedColor}">${escapeSvgXml(categories[i] ?? `D${i + 1}`)}</text>`
      );
    }

    series.forEach((s, sIdx) => {
      const color = s.color || palette[sIdx % palette.length];
      const polyPts: string[] = [];
      for (let i = 0; i < count; i++) {
        const val = Math.max(0, Number(s.values[i] ?? 0));
        const r = (val / maxVal) * radius;
        const angle = -Math.PI / 2 + (i * Math.PI * 2) / count;
        polyPts.push(`${(cx + r * Math.cos(angle)).toFixed(1)},${(cy + r * Math.sin(angle)).toFixed(1)}`);
      }
      parts.push(
        `<polygon points="${polyPts.join(' ')}" fill="${escapeSvgXml(color)}" fill-opacity="0.22" stroke="${escapeSvgXml(color)}" stroke-width="2"/>`
      );
    });
  } else if (chartType === 'bar' || chartType === 'barStacked' || chartType === 'bar3d') {
    const padLeft = 72;
    const padRight = 24;
    const plotTop = titleHeight + 10;
    const plotBottom = h - legendHeight - 18;
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(40, plotBottom - plotTop);

    let maxVal = 0;
    if (chartType === 'barStacked') {
      categories.forEach((_, cIdx) => {
        const sum = series.reduce((acc, s) => acc + Math.max(0, Number(s.values[cIdx] ?? 0)), 0);
        if (sum > maxVal) maxVal = sum;
      });
    } else {
      for (const s of series) {
        for (const v of s.values) {
          if (Number(v) > maxVal) maxVal = Number(v);
        }
      }
    }
    maxVal = maxVal > 0 ? maxVal * 1.12 : 100;

    for (let t = 0; t <= 4; t++) {
      const gx = padLeft + (plotW * t) / 4;
      const tickVal = (maxVal * t) / 4;
      parts.push(
        `<line x1="${gx.toFixed(1)}" y1="${plotTop}" x2="${gx.toFixed(1)}" y2="${plotBottom}" stroke="${gridColor}" stroke-width="1"/>`,
        `<text x="${gx.toFixed(1)}" y="${plotBottom + 13}" text-anchor="middle" font-size="9.5" fill="${mutedColor}">${escapeSvgXml(formatChartNumber(tickVal))}</text>`
      );
    }

    const catSlotH = plotH / categories.length;
    const barGroupH = catSlotH * 0.72;
    const singleBarH =
      chartType === 'barStacked'
        ? Math.max(8, barGroupH * 0.78)
        : Math.max(4, barGroupH / series.length - 2);

    categories.forEach((cat, cIdx) => {
      const groupTop = plotTop + cIdx * catSlotH + (catSlotH - barGroupH) / 2;
      parts.push(
        `<text x="${padLeft - 8}" y="${(plotTop + cIdx * catSlotH + catSlotH / 2 + 3.5).toFixed(1)}" text-anchor="end" font-size="10" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(cat)}</text>`
      );
      let accX = padLeft;
      series.forEach((s, sIdx) => {
        const val = Math.max(0, Number(s.values[cIdx] ?? 0));
        const bw = Math.max(1, (val / maxVal) * plotW);
        const bx = chartType === 'barStacked' ? accX : padLeft;
        const by =
          chartType === 'barStacked'
            ? plotTop + cIdx * catSlotH + (catSlotH - singleBarH) / 2
            : groupTop + sIdx * (singleBarH + 2);
        const color = s.color || palette[sIdx % palette.length];
        parts.push(
          `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${bw.toFixed(1)}" height="${singleBarH.toFixed(1)}" rx="${chartType === 'barStacked' ? 0 : 3}" fill="${escapeSvgXml(color)}"/>`
        );
        if (chartType === 'bar3d') {
          const dx = 6;
          const dy = -4;
          parts.push(
            `<polygon points="${bx.toFixed(1)},${by.toFixed(1)} ${(bx + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + bw + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + bw).toFixed(1)},${by.toFixed(1)}" fill="${escapeSvgXml(color)}" fill-opacity="0.72"/>`,
            `<polygon points="${(bx + bw).toFixed(1)},${by.toFixed(1)} ${(bx + bw + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + bw + dx).toFixed(1)},${(by + singleBarH + dy).toFixed(1)} ${(bx + bw).toFixed(1)},${(by + singleBarH).toFixed(1)}" fill="${escapeSvgXml(color)}" fill-opacity="0.55"/>`
          );
        }
        accX += bw;
      });
    });
  } else if (chartType === 'funnel') {
    const vals = categories.map((_, idx) => Math.max(1, Number(series[0]?.values[idx] ?? (categories.length - idx) * 20)));
    const maxV = Math.max(...vals, 1);
    const availH = h - titleHeight - 16;
    const stageGap = 4;
    const stageH = Math.max(18, (availH - stageGap * (vals.length - 1)) / Math.max(1, vals.length));
    const maxStageW = w * 0.76;

    vals.forEach((v, idx) => {
      const nextV = vals[idx + 1] ?? v * 0.65;
      const topW = Math.max(36, (v / maxV) * maxStageW);
      const botW = Math.max(28, (nextV / maxV) * maxStageW);
      const y1 = titleHeight + 6 + idx * (stageH + stageGap);
      const y2 = y1 + stageH;
      const x1L = (w - topW) / 2;
      const x1R = x1L + topW;
      const x2L = (w - botW) / 2;
      const x2R = x2L + botW;
      const color = palette[idx % palette.length];
      parts.push(
        `<polygon points="${x1L.toFixed(1)},${y1.toFixed(1)} ${x1R.toFixed(1)},${y1.toFixed(1)} ${x2R.toFixed(1)},${y2.toFixed(1)} ${x2L.toFixed(1)},${y2.toFixed(1)}" fill="${escapeSvgXml(color)}"/>`,
        `<text x="${(w / 2).toFixed(1)}" y="${(y1 + stageH / 2 + 4).toFixed(1)}" text-anchor="middle" font-size="10.5" font-weight="600" fill="#ffffff">${escapeSvgXml(`${categories[idx] ?? ''}: ${formatChartNumber(v)}`)}</text>`
      );
    });
  } else if (chartType === 'waterfall') {
    const padLeft = 46;
    const padRight = 18;
    const plotTop = titleHeight + 12;
    const plotBottom = h - 26;
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(40, plotBottom - plotTop);
    const rawVals = categories.map((_, i) => Number(series[0]?.values[i] ?? 0));
    let running = 0;
    const bars: Array<{ from: number; to: number; val: number }> = rawVals.map((v) => {
      const from = running;
      running += v;
      return { from, to: running, val: v };
    });
    const minV = Math.min(0, ...bars.map((b) => Math.min(b.from, b.to)));
    const maxV = Math.max(1, ...bars.map((b) => Math.max(b.from, b.to))) * 1.12;
    const span = Math.max(1, maxV - minV);
    const mapY = (val: number) => plotBottom - ((val - minV) / span) * plotH;
    const slotW = plotW / Math.max(1, categories.length);
    const bw = Math.max(8, slotW * 0.58);

    bars.forEach((b, idx) => {
      const x = padLeft + idx * slotW + (slotW - bw) / 2;
      const yTop = mapY(Math.max(b.from, b.to));
      const yBot = mapY(Math.min(b.from, b.to));
      const bh = Math.max(2, yBot - yTop);
      const col = b.val >= 0 ? '#10b981' : '#ef4444';
      parts.push(
        `<rect x="${x.toFixed(1)}" y="${yTop.toFixed(1)}" width="${bw.toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="${col}"/>`,
        `<text x="${(x + bw / 2).toFixed(1)}" y="${plotBottom + 14}" text-anchor="middle" font-size="9.5" fill="${mutedColor}">${escapeSvgXml(categories[idx] ?? '')}</text>`
      );
      if (idx < bars.length - 1) {
        const nextX = padLeft + (idx + 1) * slotW + (slotW - bw) / 2;
        const connY = mapY(b.to);
        parts.push(
          `<line x1="${(x + bw).toFixed(1)}" y1="${connY.toFixed(1)}" x2="${nextX.toFixed(1)}" y2="${connY.toFixed(1)}" stroke="#94a3b8" stroke-width="1" stroke-dasharray="3 2"/>`
        );
      }
    });
  } else if (chartType === 'treemap') {
    const pad = 12;
    let rx = pad;
    let ry = titleHeight + 6;
    let rw = w - pad * 2;
    let rh = h - ry - pad;
    const items = categories.map((cat, i) => ({
      cat,
      val: Math.max(1, Number(series[0]?.values[i] ?? (i + 1) * 15)),
      color: palette[i % palette.length],
    }));
    let remTotal = items.reduce((a, b) => a + b.val, 0) || 1;
    items.forEach((item, idx) => {
      const ratio = idx === items.length - 1 ? 1 : item.val / Math.max(1, remTotal);
      const splitHoriz = rw >= rh;
      const tw = splitHoriz ? rw * ratio : rw;
      const th = splitHoriz ? rh : rh * ratio;
      parts.push(
        `<rect x="${rx.toFixed(1)}" y="${ry.toFixed(1)}" width="${Math.max(2, tw - 2).toFixed(1)}" height="${Math.max(2, th - 2).toFixed(1)}" rx="4" fill="${escapeSvgXml(item.color)}"/>`,
        `<text x="${(rx + 8).toFixed(1)}" y="${(ry + 17).toFixed(1)}" font-size="10.5" font-weight="700" fill="#ffffff">${escapeSvgXml(item.cat)}</text>`,
        `<text x="${(rx + 8).toFixed(1)}" y="${(ry + 31).toFixed(1)}" font-size="9.5" fill="rgba(255,255,255,0.88)">${escapeSvgXml(formatChartNumber(item.val))}</text>`
      );
      if (splitHoriz) {
        rx += tw;
        rw -= tw;
      } else {
        ry += th;
        rh -= th;
      }
      remTotal -= item.val;
    });
  } else if (chartType === 'gauge') {
    const rawVal = Number(series[0]?.values[0] ?? 72);
    const pct = Math.max(0, Math.min(100, rawVal));
    const cx = w / 2;
    const cy = titleHeight + (h - titleHeight) * 0.72;
    const r = Math.max(36, Math.min(w * 0.36, (h - titleHeight) * 0.62));
    const strokeW = Math.max(12, r * 0.22);
    const endAngle = Math.PI + (pct / 100) * Math.PI;
    const xStart = cx - r;
    const yStart = cy;
    const xEnd = cx + r * Math.cos(endAngle);
    const yEnd = cy + r * Math.sin(endAngle);
    const needleX = cx + r * 0.74 * Math.cos(endAngle);
    const needleY = cy + r * 0.74 * Math.sin(endAngle);
    const accent = series[0]?.color || palette[0];
    parts.push(
      `<path d="M ${xStart.toFixed(1)} ${yStart.toFixed(1)} A ${r.toFixed(1)} ${r.toFixed(1)} 0 0 1 ${(cx + r).toFixed(1)} ${cy.toFixed(1)}" fill="none" stroke="#e2e8f0" stroke-width="${strokeW.toFixed(1)}" stroke-linecap="round"/>`,
      `<path d="M ${xStart.toFixed(1)} ${yStart.toFixed(1)} A ${r.toFixed(1)} ${r.toFixed(1)} 0 0 1 ${xEnd.toFixed(1)} ${yEnd.toFixed(1)}" fill="none" stroke="${escapeSvgXml(accent)}" stroke-width="${strokeW.toFixed(1)}" stroke-linecap="round"/>`,
      `<line x1="${cx.toFixed(1)}" y1="${cy.toFixed(1)}" x2="${needleX.toFixed(1)}" y2="${needleY.toFixed(1)}" stroke="${escapeSvgXml(textColor)}" stroke-width="2.5" stroke-linecap="round"/>`,
      `<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="5" fill="${escapeSvgXml(textColor)}"/>`,
      `<text x="${cx.toFixed(1)}" y="${(cy + 20).toFixed(1)}" text-anchor="middle" font-size="14" font-weight="700" fill="${escapeSvgXml(textColor)}">${pct.toFixed(0)}%</text>`
    );
  } else if (chartType === 'heatmap') {
    const padLeft = 64;
    const padRight = 16;
    const plotTop = titleHeight + 8;
    const plotBottom = h - 24;
    const rows = Math.max(1, series.length);
    const cols = Math.max(1, categories.length);
    const cellW = Math.max(16, (w - padLeft - padRight) / cols);
    const cellH = Math.max(16, (plotBottom - plotTop) / rows);
    let maxVal = 1;
    series.forEach((s) => s.values.forEach((v) => { if (Number(v) > maxVal) maxVal = Number(v); }));
    const baseColor = palette[0];

    categories.forEach((cat, cIdx) => {
      parts.push(
        `<text x="${(padLeft + cIdx * cellW + cellW / 2).toFixed(1)}" y="${plotBottom + 14}" text-anchor="middle" font-size="9.5" fill="${mutedColor}">${escapeSvgXml(cat)}</text>`
      );
    });
    series.forEach((s, rIdx) => {
      const y = plotTop + rIdx * cellH;
      parts.push(
        `<text x="${padLeft - 6}" y="${(y + cellH / 2 + 3.5).toFixed(1)}" text-anchor="end" font-size="9.5" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(s.name)}</text>`
      );
      categories.forEach((_, cIdx) => {
        const val = Math.max(0, Number(s.values[cIdx] ?? 0));
        const alpha = (0.16 + 0.84 * (val / maxVal)).toFixed(2);
        const x = padLeft + cIdx * cellW;
        parts.push(
          `<rect x="${(x + 1).toFixed(1)}" y="${(y + 1).toFixed(1)}" width="${Math.max(2, cellW - 2).toFixed(1)}" height="${Math.max(2, cellH - 2).toFixed(1)}" rx="3" fill="${escapeSvgXml(baseColor)}" fill-opacity="${alpha}"/>`,
          `<text x="${(x + cellW / 2).toFixed(1)}" y="${(y + cellH / 2 + 3.5).toFixed(1)}" text-anchor="middle" font-size="9.5" font-weight="600" fill="${Number(alpha) > 0.55 ? '#ffffff' : escapeSvgXml(textColor)}">${escapeSvgXml(formatChartNumber(val))}</text>`
        );
      });
    });
  } else if (chartType === 'sankey') {
    const leftX = 24;
    const rightX = w - 38;
    const nodeW = 14;
    const plotTop = titleHeight + 10;
    const plotH = Math.max(40, h - plotTop - 16);
    const nLeft = Math.max(2, categories.length);
    const nRight = Math.max(2, series.length);
    const leftGap = 8;
    const rightGap = 8;
    const leftNodeH = Math.max(14, (plotH - leftGap * (nLeft - 1)) / nLeft);
    const rightNodeH = Math.max(14, (plotH - rightGap * (nRight - 1)) / nRight);

    categories.forEach((cat, i) => {
      const ly = plotTop + i * (leftNodeH + leftGap);
      const col = palette[i % palette.length];
      const targetIdx = i % nRight;
      const ry = plotTop + targetIdx * (rightNodeH + rightGap);
      const midX = (leftX + nodeW + rightX) / 2;
      const strokeW = Math.max(4, Math.min(leftNodeH, rightNodeH) * 0.55);
      parts.push(
        `<path d="M ${leftX + nodeW} ${(ly + leftNodeH / 2).toFixed(1)} C ${midX.toFixed(1)} ${(ly + leftNodeH / 2).toFixed(1)}, ${midX.toFixed(1)} ${(ry + rightNodeH / 2).toFixed(1)}, ${rightX} ${(ry + rightNodeH / 2).toFixed(1)}" fill="none" stroke="${escapeSvgXml(col)}" stroke-opacity="0.35" stroke-width="${strokeW.toFixed(1)}"/>`,
        `<rect x="${leftX}" y="${ly.toFixed(1)}" width="${nodeW}" height="${leftNodeH.toFixed(1)}" rx="3" fill="${escapeSvgXml(col)}"/>`,
        `<text x="${leftX + nodeW + 6}" y="${(ly + leftNodeH / 2 + 3.5).toFixed(1)}" font-size="9.5" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(cat)}</text>`
      );
    });
    for (let r = 0; r < nRight; r++) {
      const ry = plotTop + r * (rightNodeH + rightGap);
      const col = palette[(r + 2) % palette.length];
      parts.push(
        `<rect x="${rightX}" y="${ry.toFixed(1)}" width="${nodeW}" height="${rightNodeH.toFixed(1)}" rx="3" fill="${escapeSvgXml(col)}"/>`
      );
    }
  } else if (chartType === 'boxplot' || chartType === 'candlestick') {
    const padLeft = 46;
    const padRight = 18;
    const plotTop = titleHeight + 12;
    const plotBottom = h - legendHeight - 22;
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(40, plotBottom - plotTop);
    let maxVal = 0;
    series.forEach((s) => s.values.forEach((v) => { if (Number(v) > maxVal) maxVal = Number(v); }));
    maxVal = maxVal > 0 ? maxVal * 1.25 : 100;
    const slotW = plotW / Math.max(1, categories.length);
    const boxW = Math.max(10, Math.min(28, slotW * 0.44));
    const mapY = (v: number) => plotBottom - (Math.max(0, v) / maxVal) * plotH;

    categories.forEach((cat, cIdx) => {
      const cx = padLeft + cIdx * slotW + slotW / 2;
      const baseV = Number(series[0]?.values[cIdx] ?? 50);
      const secondV = Number(series[1]?.values[cIdx] ?? baseV * 0.82);
      const low = Math.min(baseV, secondV) * 0.72;
      const high = Math.max(baseV, secondV) * 1.18;
      const open = secondV;
      const close = baseV;
      const q1 = Math.min(open, close);
      const q3 = Math.max(open, close);
      const med = (q1 + q3) / 2;
      const yLow = mapY(low);
      const yHigh = mapY(high);
      const yQ3 = mapY(q3);
      const yQ1 = mapY(q1);
      const col =
        chartType === 'candlestick'
          ? close >= open
            ? '#10b981'
            : '#ef4444'
          : palette[cIdx % palette.length];

      parts.push(
        `<line x1="${cx.toFixed(1)}" y1="${yHigh.toFixed(1)}" x2="${cx.toFixed(1)}" y2="${yLow.toFixed(1)}" stroke="${escapeSvgXml(col)}" stroke-width="1.6"/>`,
        `<rect x="${(cx - boxW / 2).toFixed(1)}" y="${yQ3.toFixed(1)}" width="${boxW.toFixed(1)}" height="${Math.max(4, yQ1 - yQ3).toFixed(1)}" rx="2" fill="${escapeSvgXml(col)}" fill-opacity="${chartType === 'boxplot' ? '0.28' : '0.88'}" stroke="${escapeSvgXml(col)}" stroke-width="1.6"/>`,
        `<text x="${cx.toFixed(1)}" y="${plotBottom + 14}" text-anchor="middle" font-size="9.5" fill="${mutedColor}">${escapeSvgXml(cat)}</text>`
      );
      if (chartType === 'boxplot') {
        const yMed = mapY(med);
        parts.push(
          `<line x1="${(cx - boxW / 2).toFixed(1)}" y1="${yMed.toFixed(1)}" x2="${(cx + boxW / 2).toFixed(1)}" y2="${yMed.toFixed(1)}" stroke="${escapeSvgXml(col)}" stroke-width="2"/>`
        );
      }
    });
  } else {
    // column, columnStacked, column3d, histogram, line, area, scatter, bubble, combo
    const padLeft = 46;
    const padRight = 18;
    const plotTop = titleHeight + 12;
    const plotBottom = h - legendHeight - 22;
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(40, plotBottom - plotTop);

    let maxVal = 0;
    if (chartType === 'columnStacked') {
      categories.forEach((_, cIdx) => {
        const sum = series.reduce((acc, s) => acc + Math.max(0, Number(s.values[cIdx] ?? 0)), 0);
        if (sum > maxVal) maxVal = sum;
      });
    } else {
      for (const s of series) {
        for (const v of s.values) {
          if (Number(v) > maxVal) maxVal = Number(v);
        }
      }
    }
    maxVal = maxVal > 0 ? maxVal * 1.15 : 100;

    if (chart.showGrid !== false) {
      for (let t = 0; t <= 4; t++) {
        const gy = plotBottom - (plotH * t) / 4;
        const tickVal = (maxVal * t) / 4;
        parts.push(
          `<line x1="${padLeft}" y1="${gy.toFixed(1)}" x2="${padLeft + plotW}" y2="${gy.toFixed(1)}" stroke="${gridColor}" stroke-width="1"/>`,
          `<text x="${padLeft - 6}" y="${(gy + 3).toFixed(1)}" text-anchor="end" font-size="9.5" fill="${mutedColor}">${escapeSvgXml(formatChartNumber(tickVal))}</text>`
        );
      }
    }

    const catCount = Math.max(1, categories.length);
    const slotW = plotW / catCount;

    categories.forEach((cat, cIdx) => {
      const cx = padLeft + cIdx * slotW + slotW / 2;
      parts.push(
        `<text x="${cx.toFixed(1)}" y="${plotBottom + 14}" text-anchor="middle" font-size="10" fill="${mutedColor}">${escapeSvgXml(cat)}</text>`
      );
    });

    if (chartType === 'columnStacked') {
      const barW = Math.max(8, slotW * 0.56);
      categories.forEach((_, cIdx) => {
        const bx = padLeft + cIdx * slotW + (slotW - barW) / 2;
        let curBottom = plotBottom;
        series.forEach((s, idx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          const bh = (val / maxVal) * plotH;
          const by = curBottom - bh;
          const color = s.color || palette[idx % palette.length];
          parts.push(
            `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(1, bh).toFixed(1)}" fill="${escapeSvgXml(color)}"/>`
          );
          curBottom = by;
        });
      });
    } else if (chartType === 'histogram') {
      const barW = Math.max(6, slotW - 1.5);
      const color = series[0]?.color || palette[0];
      categories.forEach((_, cIdx) => {
        const val = Math.max(0, Number(series[0]?.values[cIdx] ?? 0));
        const bh = (val / maxVal) * plotH;
        const bx = padLeft + cIdx * slotW + 0.75;
        const by = plotBottom - bh;
        parts.push(
          `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(1, bh).toFixed(1)}" fill="${escapeSvgXml(color)}" fill-opacity="0.78" stroke="#ffffff" stroke-width="1"/>`
        );
      });
    } else {
      const columnSeries =
        chartType === 'column' || chartType === 'column3d'
          ? series.map((s, idx) => ({ s, idx }))
          : chartType === 'combo'
            ? series
                .map((s, idx) => ({ s, idx }))
                .filter((item) => (item.s.seriesType ?? (item.idx === series.length - 1 && series.length > 1 ? 'line' : 'column')) === 'column')
            : [];

      const lineSeries =
        chartType === 'line' || chartType === 'area' || chartType === 'scatter' || chartType === 'bubble'
          ? series.map((s, idx) => ({ s, idx }))
          : chartType === 'combo'
            ? series
                .map((s, idx) => ({ s, idx }))
                .filter((item) => (item.s.seriesType ?? (item.idx === series.length - 1 && series.length > 1 ? 'line' : 'column')) === 'line')
            : [];

      if (columnSeries.length > 0) {
        const groupW = slotW * 0.68;
        const barW = Math.max(4, groupW / columnSeries.length - 3);
        categories.forEach((_, cIdx) => {
          const groupLeft = padLeft + cIdx * slotW + (slotW - groupW) / 2;
          columnSeries.forEach(({ s, idx }, subIdx) => {
            const val = Math.max(0, Number(s.values[cIdx] ?? 0));
            const bh = (val / maxVal) * plotH;
            const bx = groupLeft + subIdx * (barW + 3);
            const by = plotBottom - bh;
            const color = s.color || palette[idx % palette.length];
            parts.push(
              `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(1, bh).toFixed(1)}" rx="${chartType === 'column3d' ? 0 : 3}" fill="${escapeSvgXml(color)}"/>`
            );
            if (chartType === 'column3d') {
              const dx = 6;
              const dy = -5;
              parts.push(
                `<polygon points="${bx.toFixed(1)},${by.toFixed(1)} ${(bx + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + barW + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + barW).toFixed(1)},${by.toFixed(1)}" fill="${escapeSvgXml(color)}" fill-opacity="0.72"/>`,
                `<polygon points="${(bx + barW).toFixed(1)},${by.toFixed(1)} ${(bx + barW + dx).toFixed(1)},${(by + dy).toFixed(1)} ${(bx + barW + dx).toFixed(1)},${(plotBottom + dy).toFixed(1)} ${(bx + barW).toFixed(1)},${plotBottom.toFixed(1)}" fill="${escapeSvgXml(color)}" fill-opacity="0.54"/>`
              );
            }
            if (chart.showValues) {
              parts.push(
                `<text x="${(bx + barW / 2).toFixed(1)}" y="${(by - (chartType === 'column3d' ? 8 : 4)).toFixed(1)}" text-anchor="middle" font-size="9" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(formatChartNumber(val))}</text>`
              );
            }
          });
        });
      }

      if (lineSeries.length > 0) {
        lineSeries.forEach(({ s, idx }) => {
          const color = s.color || palette[idx % palette.length];
          const pts = categories.map((_, cIdx) => {
            const val = Math.max(0, Number(s.values[cIdx] ?? 0));
            const px = padLeft + cIdx * slotW + slotW / 2;
            const py = plotBottom - (val / maxVal) * plotH;
            return { px, py, val };
          });

          if (chartType === 'area' && pts.length > 0) {
            const areaPath = [
              `M ${pts[0].px.toFixed(1)} ${plotBottom}`,
              ...pts.map((p) => `L ${p.px.toFixed(1)} ${p.py.toFixed(1)}`),
              `L ${pts[pts.length - 1].px.toFixed(1)} ${plotBottom}`,
              'Z',
            ].join(' ');
            parts.push(`<path d="${areaPath}" fill="${escapeSvgXml(color)}" fill-opacity="0.22"/>`);
          }

          if (chartType !== 'scatter' && chartType !== 'bubble' && pts.length > 1) {
            const linePath = pts
              .map((p, pIdx) => `${pIdx === 0 ? 'M' : 'L'} ${p.px.toFixed(1)} ${p.py.toFixed(1)}`)
              .join(' ');
            parts.push(
              `<path d="${linePath}" fill="none" stroke="${escapeSvgXml(color)}" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>`
            );
          }

          pts.forEach((p, cIdx) => {
            if (chartType === 'bubble') {
              const sizeVal = Math.max(1, Number(series[1]?.values[cIdx] ?? p.val));
              const bubbleR = Math.max(6, Math.min(22, 5 + (sizeVal / maxVal) * 18));
              parts.push(
                `<circle cx="${p.px.toFixed(1)}" cy="${p.py.toFixed(1)}" r="${bubbleR.toFixed(1)}" fill="${escapeSvgXml(color)}" fill-opacity="0.38" stroke="${escapeSvgXml(color)}" stroke-width="1.8"/>`
              );
            } else {
              parts.push(
                `<circle cx="${p.px.toFixed(1)}" cy="${p.py.toFixed(1)}" r="${chartType === 'scatter' ? 4.5 : 3.5}" fill="#ffffff" stroke="${escapeSvgXml(color)}" stroke-width="2"/>`
              );
            }
          });
        });
      }
    }
  }

  if (showLegend && !hideSeriesLegendTypes.has(chartType)) {
    const itemWidth = Math.min(110, (w - 24) / Math.max(1, series.length));
    const startX = (w - itemWidth * series.length) / 2;
    const ly = h - 9;
    series.forEach((s, idx) => {
      const color = s.color || palette[idx % palette.length];
      const ix = startX + idx * itemWidth;
      parts.push(
        `<rect x="${ix.toFixed(1)}" y="${ly - 8}" width="9" height="9" rx="2" fill="${escapeSvgXml(color)}"/>`,
        `<text x="${(ix + 13).toFixed(1)}" y="${ly}" font-size="10" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(s.name)}</text>`
      );
    });
  }

  parts.push('</svg>');
  return parts.join('');
}

export function renderSlideChartToSvgDataUri(chart: ISlideChartElement, theme?: ISlideTheme): string {
  return svgToDataUri(renderSlideChartToSvg(chart, theme));
}

function buildGearPolygonPoints(
  left: number,
  top: number,
  sw: number,
  sh: number,
  teeth = 8
): Array<{ x: number; y: number }> {
  const cx = left + sw / 2;
  const cy = top + sh / 2;
  const rxOuter = sw / 2;
  const ryOuter = sh / 2;
  const rxInner = rxOuter * 0.76;
  const ryInner = ryOuter * 0.76;
  const pts: Array<{ x: number; y: number }> = [];
  const totalSteps = teeth * 2;
  for (let i = 0; i < totalSteps; i++) {
    const ang = -Math.PI / 2 + (i * Math.PI * 2) / totalSteps;
    const rx = i % 2 === 0 ? rxOuter : rxInner;
    const ry = i % 2 === 0 ? ryOuter : ryInner;
    pts.push({ x: cx + rx * Math.cos(ang), y: cy + ry * Math.sin(ang) });
  }
  return pts;
}

/**
 * Pure-TS crisp vector SVG renderer for Slide SmartArt (all 28+ OfficeArt URN layouts & recursive multi-level trees).
 */
export function renderSlideSmartArtToSvg(smartArt: ISlideSmartArtElement, theme?: ISlideTheme): string {
  const w = Math.max(180, Math.round(smartArt.width || 480));
  const h = Math.max(120, Math.round(smartArt.height || 240));
  const fullPalette = resolveChartPalette(
    smartArt.accentColor ? [smartArt.accentColor, ...resolveChartPalette(undefined, theme)] : undefined,
    theme
  );
  const fontFamily = theme?.minorFont ?? 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif';
  const textColor = theme?.colors.text ?? '#0f172a';
  const items: ISlideSmartArtItem[] =
    smartArt.items && smartArt.items.length > 0
      ? smartArt.items
      : [
          { id: 'sa-1', title: '阶段一', subtitle: '目标定义' },
          { id: 'sa-2', title: '阶段二', subtitle: '方案执行' },
          { id: 'sa-3', title: '阶段三', subtitle: '复盘增长' },
        ];

  const topOffset = smartArt.title ? 28 : 4;
  const bodyH = Math.max(60, h - topOffset - 4);
  const parts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${escapeSvgXml(fontFamily)}">`,
  ];

  if (smartArt.title) {
    parts.push(
      `<text x="${(w / 2).toFixed(1)}" y="20" text-anchor="middle" font-size="13" font-weight="700" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(smartArt.title)}</text>`
    );
  }

  // Resolve or compute `presentationShapes` for accurate OfficeArt URN & multi-level tree geometry
  let presShapes: Record<string, ISmartArtPresentationShape> | undefined =
    smartArt.presentationShapes && Object.keys(smartArt.presentationShapes).length > 0
      ? smartArt.presentationShapes
      : smartArt.smartArtData?.presentationShapes &&
          Object.keys(smartArt.smartArtData.presentationShapes).length > 0
        ? smartArt.smartArtData.presentationShapes
        : undefined;
  let presOrder: string[] =
    smartArt.presentationShapeOrder && smartArt.presentationShapeOrder.length > 0
      ? smartArt.presentationShapeOrder
      : smartArt.smartArtData?.presentationShapeOrder ?? [];
  let vpW = smartArt.smartArtData?.viewport?.width || w;
  let vpH = smartArt.smartArtData?.viewport?.height || bodyH;

  if (!presShapes) {
    const computed = smartArt.smartArtData
      ? rebuildSmartArtPresentationShapes(smartArt.smartArtData, w, bodyH, fullPalette)
      : smartArtItemsToData({
          layout: smartArt.layout ?? smartArt.smartArtType ?? 'process',
          layoutId: smartArt.layoutId,
          items,
          width: w,
          height: bodyH,
          rebuildFromItems: true,
        });
    presShapes = computed.presentationShapes;
    presOrder = computed.presentationShapeOrder;
    vpW = computed.viewport?.width || w;
    vpH = computed.viewport?.height || bodyH;
  }

  const order = presOrder.length > 0 ? presOrder : Object.keys(presShapes);
  const sx = w / Math.max(1, vpW);
  const sy = bodyH / Math.max(1, vpH);

  // Pass 1: Connectors & decorations
  for (const sid of order) {
    const ps = presShapes[sid];
    if (!ps || ps.role === SmartArtPresentationShapeRoleEnum.Node) continue;
    const tf = ps.transform;
    const x1 = (tf.flipX ? tf.left + tf.width : tf.left) * sx;
    const y1 = topOffset + (tf.flipY ? tf.top + tf.height : tf.top) * sy;
    const x2 = (tf.flipX ? tf.left : tf.left + tf.width) * sx;
    const y2 = topOffset + (tf.flipY ? tf.top : tf.top + tf.height) * sy;
    const strokeCol = ps.shapeData.stroke?.color || '#64748b';
    const strokeW = ps.shapeData.stroke?.width ?? 1.6;
    const st = String(ps.shapeData.shapeType || '');

    if (st === ShapeTypeEnum.BentConnector3) {
      if (Math.abs(y2 - y1) >= Math.abs(x2 - x1)) {
        const midY = (y1 + y2) / 2;
        parts.push(
          `<path d="M ${x1.toFixed(1)} ${y1.toFixed(1)} V ${midY.toFixed(1)} H ${x2.toFixed(1)} V ${y2.toFixed(1)}" fill="none" stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
        );
      } else {
        const midX = (x1 + x2) / 2;
        parts.push(
          `<path d="M ${x1.toFixed(1)} ${y1.toFixed(1)} H ${midX.toFixed(1)} V ${y2.toFixed(1)} H ${x2.toFixed(1)}" fill="none" stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
        );
      }
    } else if (st === ShapeTypeEnum.RightArrow) {
      const cy = (y1 + y2) / 2;
      parts.push(
        `<path d="M ${x1.toFixed(1)} ${cy.toFixed(1)} H ${x2.toFixed(1)} M ${(x2 - 4).toFixed(1)} ${(cy - 4).toFixed(1)} L ${x2.toFixed(1)} ${cy.toFixed(1)} L ${(x2 - 4).toFixed(1)} ${(cy + 4).toFixed(1)}" fill="none" stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}" stroke-linecap="round" stroke-linejoin="round"/>`
      );
    } else if (st === ShapeTypeEnum.CurvedConnector3) {
      const mx = (x1 + x2) / 2;
      const my = (y1 + y2) / 2;
      parts.push(
        `<path d="M ${x1.toFixed(1)} ${y1.toFixed(1)} Q ${mx.toFixed(1)} ${my.toFixed(1)} ${x2.toFixed(1)} ${y2.toFixed(1)}" fill="none" stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}" stroke-dasharray="4 3"/>`
      );
    } else {
      parts.push(
        `<line x1="${x1.toFixed(1)}" y1="${y1.toFixed(1)}" x2="${x2.toFixed(1)}" y2="${y2.toFixed(1)}" stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    }
  }

  // Pass 2: Node shapes & recursive labels
  let nodeIdx = 0;
  for (const sid of order) {
    const ps = presShapes[sid];
    if (!ps || ps.role !== SmartArtPresentationShapeRoleEnum.Node) continue;
    const left = ps.transform.left * sx;
    const top = topOffset + ps.transform.top * sy;
    const sw = Math.max(16, ps.transform.width * sx);
    const sh = Math.max(14, ps.transform.height * sy);
    const fillCol =
      ps.shapeData.fill?.color ||
      smartArt.accentColor ||
      fullPalette[nodeIdx % fullPalette.length];
    const fillOp =
      ps.shapeData.fill?.opacity !== undefined && ps.shapeData.fill.opacity < 1
        ? ` fill-opacity="${ps.shapeData.fill.opacity}"`
        : '';
    const strokeCol = ps.shapeData.stroke?.color || '#ffffff';
    const strokeW = ps.shapeData.stroke?.width ?? 1.2;
    const st = String(ps.shapeData.shapeType || ShapeTypeEnum.RoundRect);
    nodeIdx += 1;

    if (st === ShapeTypeEnum.Ellipse) {
      parts.push(
        `<ellipse cx="${(left + sw / 2).toFixed(1)}" cy="${(top + sh / 2).toFixed(1)}" rx="${(sw / 2).toFixed(1)}" ry="${(sh / 2).toFixed(1)}" fill="${escapeSvgXml(fillCol)}"${fillOp} stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    } else if (st === ShapeTypeEnum.Chevron) {
      const notch = Math.min(sw * 0.2, sh * 0.42);
      const cy = top + sh / 2;
      const pts = [
        `${left.toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw - notch).toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw).toFixed(1)},${cy.toFixed(1)}`,
        `${(left + sw - notch).toFixed(1)},${(top + sh).toFixed(1)}`,
        `${left.toFixed(1)},${(top + sh).toFixed(1)}`,
        `${(left + notch).toFixed(1)},${cy.toFixed(1)}`,
      ].join(' ');
      parts.push(
        `<polygon points="${pts}" fill="${escapeSvgXml(fillCol)}"${fillOp} stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    } else if (st === ShapeTypeEnum.Trapezoid) {
      const inset = Math.min(sw * 0.16, 28);
      const pts = [
        `${(left + inset).toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw - inset).toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw).toFixed(1)},${(top + sh).toFixed(1)}`,
        `${left.toFixed(1)},${(top + sh).toFixed(1)}`,
      ].join(' ');
      parts.push(
        `<polygon points="${pts}" fill="${escapeSvgXml(fillCol)}"${fillOp} stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    } else if (st === ShapeTypeEnum.NonIsoscelesTrapezoid) {
      const inset = Math.min(sw * 0.16, 28);
      const pts = [
        `${left.toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw).toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw - inset).toFixed(1)},${(top + sh).toFixed(1)}`,
        `${(left + inset).toFixed(1)},${(top + sh).toFixed(1)}`,
      ].join(' ');
      parts.push(
        `<polygon points="${pts}" fill="${escapeSvgXml(fillCol)}"${fillOp} stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    } else if (st === ShapeTypeEnum.Parallelogram) {
      const skew = Math.min(sw * 0.1, sh * 0.35);
      const pts = [
        `${(left + skew).toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw).toFixed(1)},${top.toFixed(1)}`,
        `${(left + sw - skew).toFixed(1)},${(top + sh).toFixed(1)}`,
        `${left.toFixed(1)},${(top + sh).toFixed(1)}`,
      ].join(' ');
      parts.push(
        `<polygon points="${pts}" fill="${escapeSvgXml(fillCol)}"${fillOp} stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    } else if (st === ShapeTypeEnum.Gear6) {
      const gPts = buildGearPolygonPoints(left, top, sw, sh)
        .map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`)
        .join(' ');
      parts.push(
        `<polygon points="${gPts}" fill="${escapeSvgXml(fillCol)}"${fillOp} stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    } else {
      const rx = st === ShapeTypeEnum.Round2DiagRect ? 14 : Math.min(8, sh * 0.25);
      parts.push(
        `<rect x="${left.toFixed(1)}" y="${top.toFixed(1)}" width="${sw.toFixed(1)}" height="${sh.toFixed(1)}" rx="${rx.toFixed(1)}" fill="${escapeSvgXml(fillCol)}"${fillOp} stroke="${escapeSvgXml(strokeCol)}" stroke-width="${strokeW}"/>`
      );
    }

    const rawText =
      ps.shapeData.shapeText?.text ??
      documentDataToPlainText(ps.shapeData.shapeText?.dataModel?.doc) ??
      '';
    if (rawText) {
      const lines = rawText.split('\n').filter((l) => l.length > 0);
      const titleLine = lines[0] ?? '';
      const subLine = lines.length > 1 ? lines.slice(1).join(' ') : '';
      const cx = left + sw / 2;
      const cy = top + sh / 2;
      const titleFs = sh < 24 ? 9.5 : 11.5;
      parts.push(
        `<text x="${cx.toFixed(1)}" y="${(cy + (subLine && sh >= 30 ? -2 : 4)).toFixed(1)}" text-anchor="middle" font-size="${titleFs}" font-weight="700" fill="#ffffff">${escapeSvgXml(titleLine)}</text>`
      );
      if (subLine && sh >= 30) {
        parts.push(
          `<text x="${cx.toFixed(1)}" y="${(cy + 12).toFixed(1)}" text-anchor="middle" font-size="9.5" fill="rgba(255,255,255,0.9)">${escapeSvgXml(subLine)}</text>`
        );
      }
    }
  }

  parts.push('</svg>');
  return parts.join('');
}

export function renderSlideSmartArtToSvgDataUri(
  smartArt: ISlideSmartArtElement,
  theme?: ISlideTheme
): string {
  return svgToDataUri(renderSlideSmartArtToSvg(smartArt, theme));
}

/**
 * Pure-TS crisp vector SVG renderer for Slide Audio / Video media elements (used in thumbnails, SVG, and PPTX previews).
 */
export function renderSlideMediaToSvg(media: ISlideMediaElement, theme?: ISlideTheme): string {
  const w = Math.max(80, Math.round(media.width || (media.type === 'video' ? 420 : 320)));
  const h = Math.max(40, Math.round(media.height || (media.type === 'video' ? 240 : 64)));
  const accent = theme?.colors.accent1 ?? '#2563eb';
  const fontFamily = theme?.minorFont ?? 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif';
  const label = media.name || (media.type === 'video' ? '视频媒体' : '音频媒体');

  if (media.type === 'video') {
    const cx = w / 2;
    const cy = h / 2;
    const btnR = Math.max(14, Math.min(26, Math.min(w, h) * 0.16));
    const triPts = `${(cx - btnR * 0.32).toFixed(1)},${(cy - btnR * 0.44).toFixed(1)} ${(cx - btnR * 0.32).toFixed(1)},${(cy + btnR * 0.44).toFixed(1)} ${(cx + btnR * 0.48).toFixed(1)},${cy.toFixed(1)}`;
    const posterImg = media.poster
      ? `<image href="${escapeSvgXml(media.poster)}" x="0" y="0" width="${w}" height="${h}" preserveAspectRatio="xMidYMid slice" opacity="0.72"/>`
      : '';
    return [
      `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${escapeSvgXml(fontFamily)}">`,
      `<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="8" fill="#0f172a" stroke="#334155" stroke-width="1"/>`,
      posterImg,
      `<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${btnR.toFixed(1)}" fill="${escapeSvgXml(accent)}" fill-opacity="0.92"/>`,
      `<polygon points="${triPts}" fill="#ffffff"/>`,
      `<rect x="0" y="${Math.max(0, h - 28)}" width="${w}" height="28" fill="rgba(15,23,42,0.78)"/>`,
      `<text x="12" y="${h - 10}" font-size="11" font-weight="600" fill="#e2e8f0">${escapeSvgXml(label)}</text>`,
      `<text x="${w - 12}" y="${h - 10}" text-anchor="end" font-size="9.5" font-weight="700" fill="#38bdf8">VIDEO</text>`,
      `</svg>`,
    ].join('');
  }

  // Audio bar
  const cy = h / 2;
  const r = Math.max(11, Math.min(18, h * 0.3));
  const cx = 14 + r;
  const triPts = `${(cx - r * 0.28).toFixed(1)},${(cy - r * 0.42).toFixed(1)} ${(cx - r * 0.28).toFixed(1)},${(cy + r * 0.42).toFixed(1)} ${(cx + r * 0.46).toFixed(1)},${cy.toFixed(1)}`;
  const trackX = cx + r + 12;
  const trackW = Math.max(24, w - trackX - 54);
  return [
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${escapeSvgXml(fontFamily)}">`,
    `<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="10" fill="#1e293b" stroke="#475569" stroke-width="1"/>`,
    `<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${r.toFixed(1)}" fill="${escapeSvgXml(accent)}"/>`,
    `<polygon points="${triPts}" fill="#ffffff"/>`,
    `<text x="${trackX.toFixed(1)}" y="${(cy - 4).toFixed(1)}" font-size="11" font-weight="600" fill="#f8fafc">${escapeSvgXml(label)}</text>`,
    `<rect x="${trackX.toFixed(1)}" y="${(cy + 4).toFixed(1)}" width="${trackW.toFixed(1)}" height="4" rx="2" fill="#475569"/>`,
    `<rect x="${trackX.toFixed(1)}" y="${(cy + 4).toFixed(1)}" width="${(trackW * 0.38).toFixed(1)}" height="4" rx="2" fill="#38bdf8"/>`,
    `<text x="${w - 12}" y="${(cy + 4).toFixed(1)}" text-anchor="end" font-size="9.5" font-weight="700" fill="#94a3b8">AUDIO</text>`,
    `</svg>`,
  ].join('');
}

export function renderSlideMediaToSvgDataUri(
  media: ISlideMediaElement,
  theme?: ISlideTheme
): string {
  return svgToDataUri(renderSlideMediaToSvg(media, theme));
}

function appendSlideElementToSvg(
  el: ISlideElement,
  elementsMap: Record<string, ISlideElement>,
  theme: ISlideTheme,
  defs: string[],
  body: string[],
  idPrefix = ''
): void {
  if (!el || el.hidden) return;
  const opacityAttr = el.opacity !== undefined && el.opacity < 1 ? ` opacity="${el.opacity}"` : '';
  const rotCx = el.x + el.width / 2;
  const rotCy = el.y + el.height / 2;
  const rotTransform = el.rotation ? ` transform="rotate(${el.rotation} ${rotCx} ${rotCy})"` : '';
  const safeId = escapeSvgXml(`${idPrefix}${el.id}`);

  if (el.type === 'group') {
    const worldChildren = resolveGroupChildrenInWorld(el, { applyGroupTransform: false });
    const childMap: Record<string, ISlideElement> = {};
    for (const ch of worldChildren) {
      childMap[ch.id] = ch;
    }
    body.push(
      `<g data-element-type="group" transform="translate(${el.x} ${el.y})${el.rotation ? ` rotate(${el.rotation} ${el.width / 2} ${el.height / 2})` : ''}"${opacityAttr}>`
    );
    for (const ch of worldChildren) {
      appendSlideElementToSvg(ch, childMap, theme, defs, body, `${safeId}-`);
    }
    body.push(`</g>`);
    return;
  }

  if (el.type === 'shape') {
    const pathD = getShapeSvgPath(
      el.shapeType,
      el.width,
      el.height,
      el.cornerRadius ?? 8,
      el.customPath,
      el.customPolygons
    );
    let fillAttr = escapeSvgXml(el.fillColor || theme.colors.accent1);
    if (el.gradientFrom && el.gradientTo) {
      const gid = `grad-${safeId}`;
      defs.push(
        `<linearGradient id="${gid}" x1="0%" y1="0%" x2="100%" y2="100%"><stop offset="0%" stop-color="${escapeSvgXml(el.gradientFrom)}"/><stop offset="100%" stop-color="${escapeSvgXml(el.gradientTo)}"/></linearGradient>`
      );
      fillAttr = `url(#${gid})`;
    }
    const dash =
      el.strokeDash === 'dashed'
        ? ' stroke-dasharray="6 4"'
        : el.strokeDash === 'dotted'
          ? ' stroke-dasharray="2 3"'
          : '';
    const fillRule = el.shapeType === 'custom' ? ' fill-rule="evenodd"' : '';
    const warpPath = el.text ? getTextWarpSvgPath(el.textWarp, el.width, el.height) : null;
    let shapeTextSvg = '';
    if (el.text) {
      if (warpPath) {
        const warpId = `warp-shape-${safeId}`;
        defs.push(`<path id="${warpId}" d="${warpPath}"/>`);
        shapeTextSvg = `<text font-size="${el.fontSize ?? 14}" font-weight="${el.fontWeight ?? 'normal'}" fill="${escapeSvgXml(el.textColor || '#ffffff')}"><textPath href="#${warpId}" startOffset="50%" text-anchor="middle">${escapeSvgXml(el.text.replace(/\n/g, ' '))}</textPath></text>`;
      } else {
        shapeTextSvg = `<text x="${el.width / 2}" y="${el.height / 2 + (el.fontSize ?? 14) * 0.35}" text-anchor="middle" font-size="${el.fontSize ?? 14}" font-weight="${el.fontWeight ?? 'normal'}" fill="${escapeSvgXml(el.textColor || '#ffffff')}">${escapeSvgXml(el.text)}</text>`;
      }
    }
    body.push(
      `<g transform="translate(${el.x} ${el.y})${el.rotation ? ` rotate(${el.rotation} ${el.width / 2} ${el.height / 2})` : ''}"${opacityAttr}>`,
      `<path d="${pathD}" fill="${fillAttr}"${fillRule} stroke="${escapeSvgXml(el.strokeColor || 'none')}" stroke-width="${el.strokeWidth ?? 1}"${dash}/>`,
      shapeTextSvg,
      `</g>`
    );
  } else if (el.type === 'connector') {
    const geom = resolveConnectorEndpoints(el, elementsMap);
    const markerId = `arrow-${safeId}`;
    if (el.endArrow || el.startArrow) {
      defs.push(
        `<marker id="${markerId}" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto"><path d="M0,0 L8,4 L0,8 Z" fill="${escapeSvgXml(el.strokeColor)}"/></marker>`
      );
    }
    body.push(
      `<path d="${geom.pathD}" fill="none" stroke="${escapeSvgXml(el.strokeColor)}" stroke-width="${el.strokeWidth || 2}"${el.endArrow ? ` marker-end="url(#${markerId})"` : ''}${opacityAttr}/>`
    );
    if (el.label) {
      body.push(
        `<text x="${geom.midX.toFixed(1)}" y="${(geom.midY - 6).toFixed(1)}" text-anchor="middle" font-size="11" fill="${escapeSvgXml(el.labelColor || el.strokeColor)}"${opacityAttr}>${escapeSvgXml(el.label)}</text>`
      );
    }
  } else if (el.type === 'text') {
    const fs = el.fontSize ?? 18;
    const fw = el.fontWeight ?? 'normal';
    let fillAttr = escapeSvgXml(el.color || theme.colors.text);
    if (el.wordArt?.enabled) {
      const wid = `wordart-${safeId}`;
      defs.push(
        `<linearGradient id="${wid}" x1="0%" y1="0%" x2="100%" y2="0%"><stop offset="0%" stop-color="${escapeSvgXml(el.wordArt.gradientFrom)}"/><stop offset="100%" stop-color="${escapeSvgXml(el.wordArt.gradientTo)}"/></linearGradient>`
      );
      fillAttr = `url(#${wid})`;
    }
    const warpPath = getTextWarpSvgPath(el.textWarp, el.width, el.height);
    if (warpPath && el.text) {
      const warpId = `warp-text-${safeId}`;
      defs.push(`<path id="${warpId}" d="${warpPath}"/>`);
      body.push(`<g transform="translate(${el.x} ${el.y})${el.rotation ? ` rotate(${el.rotation} ${el.width / 2} ${el.height / 2})` : ''}"${opacityAttr}>`);
      if (el.fillColor) {
        body.push(
          `<rect x="0" y="0" width="${el.width}" height="${el.height}" rx="${el.borderRadius ?? 4}" fill="${escapeSvgXml(el.fillColor)}" stroke="${escapeSvgXml(el.strokeColor || 'none')}" stroke-width="${el.strokeWidth ?? 0}"/>`
        );
      }
      body.push(
        `<text font-size="${fs}" font-weight="${fw}"${el.italic ? ' font-style="italic"' : ''} fill="${fillAttr}"><textPath href="#${warpId}" startOffset="50%" text-anchor="middle">${escapeSvgXml(el.text.replace(/\n/g, ' '))}</textPath></text>`,
        `</g>`
      );
    } else {
      const lines = (el.text || '').split('\n');
      const anchor = el.align === 'center' ? 'middle' : el.align === 'right' ? 'end' : 'start';
      const tx = el.align === 'center' ? el.x + el.width / 2 : el.align === 'right' ? el.x + el.width - 8 : el.x + 8;
      body.push(`<g${rotTransform}${opacityAttr}>`);
      if (el.fillColor) {
        body.push(
          `<rect x="${el.x}" y="${el.y}" width="${el.width}" height="${el.height}" rx="${el.borderRadius ?? 4}" fill="${escapeSvgXml(el.fillColor)}" stroke="${escapeSvgXml(el.strokeColor || 'none')}" stroke-width="${el.strokeWidth ?? 0}"/>`
        );
      }
      lines.forEach((line, lIdx) => {
        const prefix = el.bullet ? (el.bullet === 'number' ? `${lIdx + 1}. ` : '• ') : '';
        const ty = el.y + fs + 6 + lIdx * fs * (el.lineHeight ?? 1.35);
        body.push(
          `<text x="${tx}" y="${ty.toFixed(1)}" text-anchor="${anchor}" font-size="${fs}" font-weight="${fw}"${el.italic ? ' font-style="italic"' : ''} fill="${fillAttr}">${escapeSvgXml(prefix + line)}</text>`
        );
      });
      body.push(`</g>`);
    }
  } else if (el.type === 'chart') {
    const inner = renderSlideChartToSvg({ ...el, width: el.width, height: el.height }, theme)
      .replace(/^<svg[^>]*>/, '')
      .replace(/<\/svg>$/, '');
    body.push(`<g transform="translate(${el.x} ${el.y})"${opacityAttr}>${inner}</g>`);
  } else if (el.type === 'smartArt') {
    const inner = renderSlideSmartArtToSvg({ ...el, width: el.width, height: el.height }, theme)
      .replace(/^<svg[^>]*>/, '')
      .replace(/<\/svg>$/, '');
    body.push(`<g transform="translate(${el.x} ${el.y})"${opacityAttr}>${inner}</g>`);
  } else if (el.type === 'table') {
    body.push(`<g transform="translate(${el.x} ${el.y})"${opacityAttr}>`);
    let curY = 0;
    for (let r = 0; r < el.rows; r++) {
      const rh = el.rowHeights[r] ?? el.height / Math.max(1, el.rows);
      let curX = 0;
      for (let c = 0; c < el.cols; c++) {
        const cw = el.colWidths[c] ?? el.width / Math.max(1, el.cols);
        const cell = el.cells[r]?.[c];
        if (!cell?.mergedInto) {
          const rSpan = Math.max(1, cell?.rowSpan ?? 1);
          const cSpan = Math.max(1, cell?.colSpan ?? 1);
          let spanW = 0;
          for (let sc = c; sc < Math.min(el.cols, c + cSpan); sc++) {
            spanW += el.colWidths[sc] ?? el.width / Math.max(1, el.cols);
          }
          let spanH = 0;
          for (let sr = r; sr < Math.min(el.rows, r + rSpan); sr++) {
            spanH += el.rowHeights[sr] ?? el.height / Math.max(1, el.rows);
          }
          const isHeader = el.headerRow !== false && r === 0;
          const bgFill =
            cell?.bg ||
            (isHeader
              ? el.headerBg || theme.colors.primary
              : r % 2 === 1
                ? el.zebraBg || '#f8fafc'
                : '#ffffff');
          const fgFill = cell?.color || (isHeader ? el.headerColor || '#ffffff' : theme.colors.text);
          body.push(
            `<rect x="${curX.toFixed(1)}" y="${curY.toFixed(1)}" width="${spanW.toFixed(1)}" height="${spanH.toFixed(1)}" fill="${escapeSvgXml(bgFill)}" stroke="${escapeSvgXml(el.borderColor || '#cbd5e1')}" stroke-width="0.8"/>`,
            `<text x="${(curX + 8).toFixed(1)}" y="${(curY + spanH / 2 + 4).toFixed(1)}" font-size="${cell?.fontSize ?? 11}" font-weight="${cell?.bold || isHeader ? '700' : '400'}" fill="${escapeSvgXml(fgFill)}">${escapeSvgXml(cell?.text ?? '')}</text>`
          );
        }
        curX += cw;
      }
      curY += rh;
    }
    body.push(`</g>`);
  } else if (el.type === 'image' || el.type === 'svg') {
    if (el.src) {
      const clipGeom = String(el.prstGeom ?? el.shapeData?.shapeType ?? '');
      const clipPathD = getPresetClipSvgPath(
        clipGeom,
        el.width,
        el.height,
        el.adjustValues ?? el.shapeData?.adjustValues
      );
      const preserve =
        el.fit === 'cover' ? 'xMidYMid slice' : el.fit === 'fill' ? 'none' : 'xMidYMid meet';
      if (clipPathD) {
        const clipId = `img-clip-${safeId}`;
        defs.push(`<clipPath id="${clipId}"><path d="${clipPathD}"/></clipPath>`);
        const strokeColor = el.shapeData?.stroke?.color;
        const strokeWidth = el.shapeData?.stroke?.width ?? 0;
        body.push(
          `<g transform="translate(${el.x} ${el.y})${el.rotation ? ` rotate(${el.rotation} ${el.width / 2} ${el.height / 2})` : ''}"${opacityAttr}>`,
          `<image href="${escapeSvgXml(el.src)}" x="0" y="0" width="${el.width}" height="${el.height}" preserveAspectRatio="${preserve}" clip-path="url(#${clipId})"/>`,
          strokeColor && strokeWidth > 0
            ? `<path d="${clipPathD}" fill="none" stroke="${escapeSvgXml(strokeColor)}" stroke-width="${strokeWidth}"/>`
            : '',
          `</g>`
        );
      } else {
        body.push(
          `<image href="${escapeSvgXml(el.src)}" x="${el.x}" y="${el.y}" width="${el.width}" height="${el.height}" preserveAspectRatio="${preserve}"${rotTransform}${opacityAttr}/>`
        );
      }
    }
  } else if (el.type === 'codeBlock') {
    const dark = el.codeTheme !== 'light';
    body.push(
      `<g transform="translate(${el.x} ${el.y})"${opacityAttr}>`,
      `<rect x="0" y="0" width="${el.width}" height="${el.height}" rx="8" fill="${dark ? '#0f172a' : '#f8fafc'}" stroke="#334155" stroke-width="1"/>`,
      `<text x="12" y="20" font-size="10" font-weight="700" fill="#38bdf8">${escapeSvgXml(el.language.toUpperCase())}</text>`
    );
    el.code
      .split('\n')
      .slice(0, 12)
      .forEach((ln, idx) => {
        body.push(
          `<text x="12" y="${38 + idx * 15}" font-family="Menlo, Monaco, Consolas, monospace" font-size="${el.fontSize ?? 11}" fill="${dark ? '#e2e8f0' : '#1e293b'}">${escapeSvgXml(ln)}</text>`
        );
      });
    body.push(`</g>`);
  } else if (el.type === 'sheetEmbed') {
    body.push(
      `<g transform="translate(${el.x} ${el.y})"${opacityAttr}>`,
      `<rect x="0" y="0" width="${el.width}" height="${el.height}" rx="6" fill="#ffffff" stroke="#10b981" stroke-width="1.2"/>`,
      `<rect x="0" y="0" width="${el.width}" height="24" rx="6" fill="${escapeSvgXml(el.accentColor || '#059669')}"/>`,
      `<text x="10" y="16" font-size="11" font-weight="700" fill="#ffffff">${escapeSvgXml(el.title || '电子表格数据快照')}</text>`,
      `</g>`
    );
  } else if (el.type === 'video' || el.type === 'audio') {
    const inner = renderSlideMediaToSvg({ ...el, width: el.width, height: el.height }, theme)
      .replace(/^<svg[^>]*>/, '')
      .replace(/<\/svg>$/, '');
    body.push(`<g transform="translate(${el.x} ${el.y})"${rotTransform}${opacityAttr}>${inner}</g>`);
  }
}

/**
 * Renders a complete `ISlidePage` to standalone vector SVG markup (used for thumbnails, SSR, image export, and previews).
 */
export function renderSlidePageToSvg(
  page: ISlidePage,
  unitData: Pick<ISlideUnitData, 'slideSize' | 'theme' | 'masters'> & { layouts?: ISlideLayout[] },
  slideNumber?: number
): string {
  const w = unitData.slideSize.widthPt || 960;
  const h = unitData.slideSize.heightPt || 540;
  const theme = unitData.theme ?? SLIDE_THEME_PRESETS[0];
  const matchedLayout = unitData.layouts?.find((l) => l.id === page.layoutId);
  const master =
    (matchedLayout
      ? unitData.masters.find((m) => m.id === matchedLayout.masterId)
      : undefined) ?? unitData.masters[0];

  const bg =
    page.background ??
    matchedLayout?.background ??
    master?.background ?? { type: 'solid', color: theme.colors.background };

  const defs: string[] = [];
  const body: string[] = [];

  if (bg.type === 'gradient' && bg.gradientFrom && bg.gradientTo) {
    defs.push(
      `<linearGradient id="slide-bg-grad-${escapeSvgXml(page.id)}" x1="0%" y1="0%" x2="100%" y2="100%">`,
      `<stop offset="0%" stop-color="${escapeSvgXml(bg.gradientFrom)}"/>`,
      `<stop offset="100%" stop-color="${escapeSvgXml(bg.gradientTo)}"/>`,
      `</linearGradient>`
    );
    body.push(`<rect x="0" y="0" width="${w}" height="${h}" fill="url(#slide-bg-grad-${escapeSvgXml(page.id)})"/>`);
  } else {
    body.push(`<rect x="0" y="0" width="${w}" height="${h}" fill="${escapeSvgXml(bg.color || theme.colors.background || '#ffffff')}"/>`);
    if (bg.type === 'image' && bg.imageSrc) {
      body.push(
        `<image href="${escapeSvgXml(bg.imageSrc)}" x="0" y="0" width="${w}" height="${h}" preserveAspectRatio="xMidYMid slice" opacity="${bg.imageOpacity ?? 1}"/>`
      );
    }
  }

  const showMaster = page.showMasterSp !== false;

  if (showMaster && master?.backgroundGraphics && master.backgroundGraphics.length > 0) {
    for (const graphic of master.backgroundGraphics) {
      if (!graphic?.source) continue;
      const preserve =
        graphic.fit === 'cover'
          ? 'xMidYMid slice'
          : graphic.fit === 'stretch'
            ? 'none'
            : 'xMidYMid meet';
      body.push(
        `<image href="${escapeSvgXml(graphic.source)}" x="${graphic.x ?? 0}" y="${graphic.y ?? 0}" width="${graphic.width ?? w}" height="${graphic.height ?? h}" preserveAspectRatio="${preserve}" opacity="${graphic.opacity ?? 1}"/>`
      );
    }
  }

  if (showMaster && master?.accentBar) {
    body.push(`<rect x="0" y="0" width="${w}" height="4" fill="${escapeSvgXml(theme.colors.primary)}"/>`);
  }

  // Cascade Master elements behind slide elements
  if (showMaster && master?.masterElements && master.masterElements.length > 0) {
    const masterMap: Record<string, ISlideElement> = {};
    for (const mEl of master.masterElements) {
      if (mEl) masterMap[mEl.id] = mEl;
    }
    for (const mEl of master.masterElements) {
      appendSlideElementToSvg(mEl, masterMap, theme, defs, body, 'master-');
    }
  }

  // Cascade optional Layout decorative elements behind slide elements
  if (matchedLayout?.layoutElements && matchedLayout.layoutElements.length > 0) {
    const layoutMap: Record<string, ISlideElement> = {};
    for (const lEl of matchedLayout.layoutElements) {
      if (lEl) layoutMap[lEl.id] = lEl;
    }
    for (const lEl of matchedLayout.layoutElements) {
      appendSlideElementToSvg(lEl, layoutMap, theme, defs, body, 'layout-');
    }
  }

  // Render slide elements in Z-order
  for (const elId of page.elementOrder) {
    const el = page.elements[elId];
    if (!el || el.hidden) continue;
    appendSlideElementToSvg(el, page.elements, theme, defs, body);
  }

  if (master?.footerText) {
    body.push(
      `<text x="22" y="${h - 14}" font-size="10" fill="#64748b">${escapeSvgXml(master.footerText)}</text>`
    );
  }

  if (page.showSlideNumber !== false && typeof slideNumber === 'number') {
    body.push(
      `<text x="${w - 22}" y="${h - 14}" text-anchor="end" font-size="10" fill="#64748b">${slideNumber}</text>`
    );
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${escapeSvgXml(theme.minorFont)}">${defs.length ? `<defs>${defs.join('')}</defs>` : ''}${body.join('')}</svg>`;
}
