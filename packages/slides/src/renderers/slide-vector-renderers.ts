import {
  type ISlideChartElement,
  type ISlideConnectorElement,
  type ISlideElement,
  type ISlideLayout,
  type ISlideMediaElement,
  type ISlidePage,
  type ISlideSmartArtElement,
  type ISlideSmartArtItem,
  type ISlideTheme,
  type ISlideUnitData,
  SLIDE_THEME_PRESETS,
  type SlideShapeKind,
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
  cornerRadius = 8
): string {
  const w = Math.max(1, width);
  const h = Math.max(1, height);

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
 * Pure-TS crisp vector SVG renderer for Slide Charts (`bar`, `column`, `line`, `pie`, `doughnut`, `area`, `radar`, `scatter`, `combo`).
 */
export function renderSlideChartToSvg(chart: ISlideChartElement, theme?: ISlideTheme): string {
  const w = Math.max(160, Math.round(chart.width || 420));
  const h = Math.max(120, Math.round(chart.height || 260));
  const palette = resolveChartPalette(chart.colors, theme);
  const textColor = theme?.colors.text ?? '#0f172a';
  const mutedColor = '#64748b';
  const gridColor = 'rgba(148, 163, 184, 0.28)';
  const fontFamily = theme?.minorFont ?? 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif';

  const categories = chart.categories.length > 0 ? chart.categories : ['Q1', 'Q2', 'Q3', 'Q4'];
  const series =
    chart.series.length > 0
      ? chart.series
      : [{ name: 'Series 1', values: categories.map((_, idx) => (idx + 1) * 25) }];

  const titleHeight = chart.title ? 28 : 8;
  const showLegend = chart.showLegend !== false;
  const legendHeight = showLegend ? 26 : 6;
  const parts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${escapeSvgXml(fontFamily)}">`,
    `<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" rx="8" fill="#ffffff" fill-opacity="0.94" stroke="rgba(148,163,184,0.35)" stroke-width="1"/>`,
  ];

  if (chart.title) {
    parts.push(
      `<text x="${(w / 2).toFixed(1)}" y="21" text-anchor="middle" font-size="13" font-weight="700" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(chart.title)}</text>`
    );
  }

  const chartType = chart.chartType;

  if (chartType === 'pie' || chartType === 'doughnut') {
    const vals = categories.map((_, idx) => Math.max(0, Number(series[0]?.values[idx] ?? 0)));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = showLegend ? w * 0.4 : w * 0.5;
    const cy = titleHeight + (h - titleHeight - 10) / 2;
    const outerR = Math.max(24, Math.min(w * (showLegend ? 0.32 : 0.4), (h - titleHeight - 20) / 2));
    const innerR = chartType === 'doughnut' ? outerR * 0.54 : 0;

    let startAngle = -Math.PI / 2;
    vals.forEach((v, idx) => {
      const sliceAngle = (v / total) * Math.PI * 2;
      const endAngle = startAngle + sliceAngle;
      const color = palette[idx % palette.length];

      if (sliceAngle >= Math.PI * 2 - 0.0001) {
        parts.push(`<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${outerR.toFixed(1)}" fill="${escapeSvgXml(color)}"/>`);
        if (innerR > 0) {
          parts.push(`<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${innerR.toFixed(1)}" fill="#ffffff"/>`);
        }
      } else if (sliceAngle > 0.0001) {
        const x1 = cx + outerR * Math.cos(startAngle);
        const y1 = cy + outerR * Math.sin(startAngle);
        const x2 = cx + outerR * Math.cos(endAngle);
        const y2 = cy + outerR * Math.sin(endAngle);
        const largeArc = sliceAngle > Math.PI ? 1 : 0;

        if (innerR > 0) {
          const ix1 = cx + innerR * Math.cos(endAngle);
          const iy1 = cy + innerR * Math.sin(endAngle);
          const ix2 = cx + innerR * Math.cos(startAngle);
          const iy2 = cy + innerR * Math.sin(startAngle);
          parts.push(
            `<path d="M ${x1.toFixed(2)} ${y1.toFixed(2)} A ${outerR.toFixed(2)} ${outerR.toFixed(2)} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} L ${ix1.toFixed(2)} ${iy1.toFixed(2)} A ${innerR.toFixed(2)} ${innerR.toFixed(2)} 0 ${largeArc} 0 ${ix2.toFixed(2)} ${iy2.toFixed(2)} Z" fill="${escapeSvgXml(color)}" stroke="#ffffff" stroke-width="1.5"/>`
          );
        } else {
          parts.push(
            `<path d="M ${cx.toFixed(2)} ${cy.toFixed(2)} L ${x1.toFixed(2)} ${y1.toFixed(2)} A ${outerR.toFixed(2)} ${outerR.toFixed(2)} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} Z" fill="${escapeSvgXml(color)}" stroke="#ffffff" stroke-width="1.5"/>`
          );
        }

        const midAngle = startAngle + sliceAngle / 2;
        const labelR = innerR > 0 ? (outerR + innerR) / 2 : outerR * 0.65;
        const pct = Math.round((v / total) * 100);
        if (pct >= 7) {
          const lx = cx + labelR * Math.cos(midAngle);
          const ly = cy + labelR * Math.sin(midAngle);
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
  } else if (chartType === 'bar') {
    const padLeft = 72;
    const padRight = 24;
    const plotTop = titleHeight + 10;
    const plotBottom = h - legendHeight - 18;
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(40, plotBottom - plotTop);

    let maxVal = 0;
    for (const s of series) {
      for (const v of s.values) {
        if (Number(v) > maxVal) maxVal = Number(v);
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
    const singleBarH = Math.max(4, barGroupH / series.length - 2);

    categories.forEach((cat, cIdx) => {
      const groupTop = plotTop + cIdx * catSlotH + (catSlotH - barGroupH) / 2;
      parts.push(
        `<text x="${padLeft - 8}" y="${(plotTop + cIdx * catSlotH + catSlotH / 2 + 3.5).toFixed(1)}" text-anchor="end" font-size="10" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(cat)}</text>`
      );
      series.forEach((s, sIdx) => {
        const val = Math.max(0, Number(s.values[cIdx] ?? 0));
        const bw = (val / maxVal) * plotW;
        const by = groupTop + sIdx * (singleBarH + 2);
        const color = s.color || palette[sIdx % palette.length];
        parts.push(
          `<rect x="${padLeft}" y="${by.toFixed(1)}" width="${Math.max(1, bw).toFixed(1)}" height="${singleBarH.toFixed(1)}" rx="3" fill="${escapeSvgXml(color)}"/>`
        );
      });
    });
  } else {
    // column, line, area, scatter, combo
    const padLeft = 46;
    const padRight = 18;
    const plotTop = titleHeight + 12;
    const plotBottom = h - legendHeight - 22;
    const plotW = Math.max(40, w - padLeft - padRight);
    const plotH = Math.max(40, plotBottom - plotTop);

    let maxVal = 0;
    for (const s of series) {
      for (const v of s.values) {
        if (Number(v) > maxVal) maxVal = Number(v);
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

    const columnSeries =
      chartType === 'column'
        ? series.map((s, idx) => ({ s, idx }))
        : chartType === 'combo'
          ? series
              .map((s, idx) => ({ s, idx }))
              .filter((item) => (item.s.seriesType ?? (item.idx === series.length - 1 && series.length > 1 ? 'line' : 'column')) === 'column')
          : [];

    const lineSeries =
      chartType === 'line' || chartType === 'area' || chartType === 'scatter'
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
            `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(1, bh).toFixed(1)}" rx="3" fill="${escapeSvgXml(color)}"/>`
          );
          if (chart.showValues) {
            parts.push(
              `<text x="${(bx + barW / 2).toFixed(1)}" y="${(by - 4).toFixed(1)}" text-anchor="middle" font-size="9" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(formatChartNumber(val))}</text>`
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

        if (chartType !== 'scatter' && pts.length > 1) {
          const linePath = pts
            .map((p, pIdx) => `${pIdx === 0 ? 'M' : 'L'} ${p.px.toFixed(1)} ${p.py.toFixed(1)}`)
            .join(' ');
          parts.push(
            `<path d="${linePath}" fill="none" stroke="${escapeSvgXml(color)}" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>`
          );
        }

        pts.forEach((p) => {
          parts.push(
            `<circle cx="${p.px.toFixed(1)}" cy="${p.py.toFixed(1)}" r="${chartType === 'scatter' ? 4.5 : 3.5}" fill="#ffffff" stroke="${escapeSvgXml(color)}" stroke-width="2"/>`
          );
        });
      });
    }
  }

  if (showLegend && chartType !== 'pie' && chartType !== 'doughnut') {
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

/**
 * Pure-TS crisp vector SVG renderer for Slide SmartArt (`process`, `cycle`, `hierarchy`, `list`, `pyramid`).
 */
export function renderSlideSmartArtToSvg(smartArt: ISlideSmartArtElement, theme?: ISlideTheme): string {
  const w = Math.max(180, Math.round(smartArt.width || 480));
  const h = Math.max(120, Math.round(smartArt.height || 240));
  const palette = resolveChartPalette(smartArt.accentColor ? [smartArt.accentColor] : undefined, theme);
  const fullPalette = resolveChartPalette(undefined, theme);
  const fontFamily = theme?.minorFont ?? 'PingFang SC, Microsoft YaHei, Inter, Arial, sans-serif';
  const textColor = theme?.colors.text ?? '#0f172a';
  const items: ISlideSmartArtItem[] =
    smartArt.items.length > 0
      ? smartArt.items
      : [
          { id: 'sa-1', title: '阶段一', subtitle: '目标定义' },
          { id: 'sa-2', title: '阶段二', subtitle: '方案执行' },
          { id: 'sa-3', title: '阶段三', subtitle: '复盘增长' },
        ];

  const topOffset = smartArt.title ? 28 : 8;
  const parts: string[] = [
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${escapeSvgXml(fontFamily)}">`,
  ];

  if (smartArt.title) {
    parts.push(
      `<text x="${(w / 2).toFixed(1)}" y="20" text-anchor="middle" font-size="13" font-weight="700" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(smartArt.title)}</text>`
    );
  }

  const layout = smartArt.layout;

  if (layout === 'process') {
    const n = items.length;
    const gap = 18;
    const cardW = Math.max(64, (w - 24 - gap * (n - 1)) / n);
    const cardH = Math.min(120, h - topOffset - 24);
    const cy = topOffset + (h - topOffset) / 2;

    items.forEach((item, idx) => {
      const x = 12 + idx * (cardW + gap);
      const y = cy - cardH / 2;
      const color = item.color || smartArt.accentColor || fullPalette[idx % fullPalette.length];
      parts.push(
        `<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${cardW.toFixed(1)}" height="${cardH.toFixed(1)}" rx="10" fill="${escapeSvgXml(color)}"/>`,
        `<circle cx="${(x + 20).toFixed(1)}" cy="${(y + 20).toFixed(1)}" r="10" fill="rgba(255,255,255,0.22)"/>`,
        `<text x="${(x + 20).toFixed(1)}" y="${(y + 24).toFixed(1)}" text-anchor="middle" font-size="10" font-weight="700" fill="#ffffff">${idx + 1}</text>`,
        `<text x="${(x + cardW / 2).toFixed(1)}" y="${(cy + (item.subtitle ? -2 : 4)).toFixed(1)}" text-anchor="middle" font-size="12" font-weight="700" fill="#ffffff">${escapeSvgXml(item.title)}</text>`
      );
      if (item.subtitle) {
        parts.push(
          `<text x="${(x + cardW / 2).toFixed(1)}" y="${(cy + 16).toFixed(1)}" text-anchor="middle" font-size="10" fill="rgba(255,255,255,0.88)">${escapeSvgXml(item.subtitle)}</text>`
        );
      }
      if (idx < n - 1) {
        const ax1 = x + cardW + 3;
        const ax2 = x + cardW + gap - 3;
        parts.push(
          `<path d="M ${ax1.toFixed(1)} ${cy.toFixed(1)} H ${ax2.toFixed(1)} M ${(ax2 - 4).toFixed(1)} ${(cy - 4).toFixed(1)} L ${ax2.toFixed(1)} ${cy.toFixed(1)} L ${(ax2 - 4).toFixed(1)} ${(cy + 4).toFixed(1)}" stroke="#64748b" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" fill="none"/>`
        );
      }
    });
  } else if (layout === 'cycle') {
    const cx = w / 2;
    const cy = topOffset + (h - topOffset) / 2;
    const ringR = Math.max(36, Math.min(w, h - topOffset) * 0.32);
    const nodeR = Math.max(22, Math.min(42, ringR * 0.42));
    parts.push(
      `<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${ringR.toFixed(1)}" fill="none" stroke="rgba(148,163,184,0.45)" stroke-width="2" stroke-dasharray="5 4"/>`
    );
    items.forEach((item, idx) => {
      const angle = -Math.PI / 2 + (idx * Math.PI * 2) / items.length;
      const nx = cx + ringR * Math.cos(angle);
      const ny = cy + ringR * Math.sin(angle);
      const color = item.color || smartArt.accentColor || fullPalette[idx % fullPalette.length];
      parts.push(
        `<circle cx="${nx.toFixed(1)}" cy="${ny.toFixed(1)}" r="${nodeR.toFixed(1)}" fill="${escapeSvgXml(color)}" stroke="#ffffff" stroke-width="2"/>`,
        `<text x="${nx.toFixed(1)}" y="${(ny + (item.subtitle ? -2 : 4)).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" fill="#ffffff">${escapeSvgXml(item.title)}</text>`
      );
      if (item.subtitle) {
        parts.push(
          `<text x="${nx.toFixed(1)}" y="${(ny + 12).toFixed(1)}" text-anchor="middle" font-size="9" fill="rgba(255,255,255,0.9)">${escapeSvgXml(item.subtitle)}</text>`
        );
      }
    });
  } else if (layout === 'hierarchy') {
    const root = items[0];
    const children =
      root.children && root.children.length > 0 ? root.children : items.slice(1);
    const rootW = Math.min(180, w * 0.42);
    const rootH = 46;
    const rootX = (w - rootW) / 2;
    const rootY = topOffset + 8;
    const rootColor = root.color || smartArt.accentColor || palette[0];

    parts.push(
      `<rect x="${rootX.toFixed(1)}" y="${rootY.toFixed(1)}" width="${rootW.toFixed(1)}" height="${rootH}" rx="8" fill="${escapeSvgXml(rootColor)}"/>`,
      `<text x="${(w / 2).toFixed(1)}" y="${rootY + (root.subtitle ? 20 : 27)}" text-anchor="middle" font-size="12" font-weight="700" fill="#ffffff">${escapeSvgXml(root.title)}</text>`
    );
    if (root.subtitle) {
      parts.push(
        `<text x="${(w / 2).toFixed(1)}" y="${rootY + 35}" text-anchor="middle" font-size="9.5" fill="rgba(255,255,255,0.88)">${escapeSvgXml(root.subtitle)}</text>`
      );
    }

    if (children.length > 0) {
      const childGap = 12;
      const childW = Math.max(64, (w - 24 - childGap * (children.length - 1)) / children.length);
      const childH = 48;
      const childY = Math.min(h - childH - 10, rootY + rootH + 40);
      const busY = (rootY + rootH + childY) / 2;

      parts.push(
        `<line x1="${(w / 2).toFixed(1)}" y1="${rootY + rootH}" x2="${(w / 2).toFixed(1)}" y2="${busY.toFixed(1)}" stroke="#94a3b8" stroke-width="1.8"/>`
      );
      const firstCx = 12 + childW / 2;
      const lastCx = 12 + (children.length - 1) * (childW + childGap) + childW / 2;
      if (children.length > 1) {
        parts.push(
          `<line x1="${firstCx.toFixed(1)}" y1="${busY.toFixed(1)}" x2="${lastCx.toFixed(1)}" y2="${busY.toFixed(1)}" stroke="#94a3b8" stroke-width="1.8"/>`
        );
      }

      children.forEach((child, idx) => {
        const cx = 12 + idx * (childW + childGap);
        const midX = cx + childW / 2;
        const cColor = child.color || fullPalette[(idx + 1) % fullPalette.length];
        parts.push(
          `<line x1="${midX.toFixed(1)}" y1="${busY.toFixed(1)}" x2="${midX.toFixed(1)}" y2="${childY.toFixed(1)}" stroke="#94a3b8" stroke-width="1.8"/>`,
          `<rect x="${cx.toFixed(1)}" y="${childY.toFixed(1)}" width="${childW.toFixed(1)}" height="${childH}" rx="8" fill="${escapeSvgXml(cColor)}"/>`,
          `<text x="${midX.toFixed(1)}" y="${(childY + (child.subtitle ? 20 : 28)).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" fill="#ffffff">${escapeSvgXml(child.title)}</text>`
        );
        if (child.subtitle) {
          parts.push(
            `<text x="${midX.toFixed(1)}" y="${(childY + 35).toFixed(1)}" text-anchor="middle" font-size="9.5" fill="rgba(255,255,255,0.88)">${escapeSvgXml(child.subtitle)}</text>`
          );
        }
      });
    }
  } else if (layout === 'pyramid') {
    const n = items.length;
    const availH = h - topOffset - 16;
    const tierH = Math.max(22, (availH - (n - 1) * 4) / n);
    const maxW = w - 32;
    const minTopW = maxW * 0.24;

    items.forEach((item, idx) => {
      const y1 = topOffset + 6 + idx * (tierH + 4);
      const y2 = y1 + tierH;
      const topW = minTopW + ((maxW - minTopW) * idx) / n;
      const botW = minTopW + ((maxW - minTopW) * (idx + 1)) / n;
      const xTop1 = (w - topW) / 2;
      const xTop2 = xTop1 + topW;
      const xBot1 = (w - botW) / 2;
      const xBot2 = xBot1 + botW;
      const color = item.color || smartArt.accentColor || fullPalette[idx % fullPalette.length];
      parts.push(
        `<polygon points="${xTop1.toFixed(1)},${y1.toFixed(1)} ${xTop2.toFixed(1)},${y1.toFixed(1)} ${xBot2.toFixed(1)},${y2.toFixed(1)} ${xBot1.toFixed(1)},${y2.toFixed(1)}" fill="${escapeSvgXml(color)}"/>`,
        `<text x="${(w / 2).toFixed(1)}" y="${(y1 + tierH / 2 + 4).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" fill="#ffffff">${escapeSvgXml(item.subtitle ? `${item.title} · ${item.subtitle}` : item.title)}</text>`
      );
    });
  } else {
    // list layout
    const n = items.length;
    const availH = h - topOffset - 16;
    const rowGap = 8;
    const rowH = Math.max(28, (availH - rowGap * (n - 1)) / n);
    items.forEach((item, idx) => {
      const y = topOffset + 6 + idx * (rowH + rowGap);
      const color = item.color || smartArt.accentColor || fullPalette[idx % fullPalette.length];
      parts.push(
        `<rect x="14" y="${y.toFixed(1)}" width="${w - 28}" height="${rowH.toFixed(1)}" rx="8" fill="#f8fafc" stroke="rgba(148,163,184,0.35)" stroke-width="1"/>`,
        `<rect x="14" y="${y.toFixed(1)}" width="34" height="${rowH.toFixed(1)}" rx="8" fill="${escapeSvgXml(color)}"/>`,
        `<text x="31" y="${(y + rowH / 2 + 4).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="700" fill="#ffffff">${idx + 1}</text>`,
        `<text x="60" y="${(y + rowH / 2 + (item.subtitle ? -2 : 4)).toFixed(1)}" font-size="12" font-weight="700" fill="${escapeSvgXml(textColor)}">${escapeSvgXml(item.title)}</text>`
      );
      if (item.subtitle) {
        parts.push(
          `<text x="60" y="${(y + rowH / 2 + 13).toFixed(1)}" font-size="10" fill="#64748b">${escapeSvgXml(item.subtitle)}</text>`
        );
      }
    });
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

  if (el.type === 'shape') {
    const pathD = getShapeSvgPath(el.shapeType, el.width, el.height, el.cornerRadius ?? 8);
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
    body.push(
      `<g transform="translate(${el.x} ${el.y})${el.rotation ? ` rotate(${el.rotation} ${el.width / 2} ${el.height / 2})` : ''}"${opacityAttr}>`,
      `<path d="${pathD}" fill="${fillAttr}" stroke="${escapeSvgXml(el.strokeColor || 'none')}" stroke-width="${el.strokeWidth ?? 1}"${dash}/>`,
      el.text
        ? `<text x="${el.width / 2}" y="${el.height / 2 + (el.fontSize ?? 14) * 0.35}" text-anchor="middle" font-size="${el.fontSize ?? 14}" font-weight="${el.fontWeight ?? 'normal'}" fill="${escapeSvgXml(el.textColor || '#ffffff')}">${escapeSvgXml(el.text)}</text>`
        : '',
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
            `<rect x="${curX.toFixed(1)}" y="${curY.toFixed(1)}" width="${cw.toFixed(1)}" height="${rh.toFixed(1)}" fill="${escapeSvgXml(bgFill)}" stroke="${escapeSvgXml(el.borderColor || '#cbd5e1')}" stroke-width="0.8"/>`,
            `<text x="${(curX + 8).toFixed(1)}" y="${(curY + rh / 2 + 4).toFixed(1)}" font-size="${cell?.fontSize ?? 11}" font-weight="${cell?.bold || isHeader ? '700' : '400'}" fill="${escapeSvgXml(fgFill)}">${escapeSvgXml(cell?.text ?? '')}</text>`
          );
        }
        curX += cw;
      }
      curY += rh;
    }
    body.push(`</g>`);
  } else if (el.type === 'image' || el.type === 'svg') {
    if (el.src) {
      body.push(
        `<image href="${escapeSvgXml(el.src)}" x="${el.x}" y="${el.y}" width="${el.width}" height="${el.height}" preserveAspectRatio="${el.fit === 'cover' ? 'xMidYMid slice' : el.fit === 'fill' ? 'none' : 'xMidYMid meet'}"${opacityAttr}/>`
      );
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

  if (master?.accentBar) {
    body.push(`<rect x="0" y="0" width="${w}" height="4" fill="${escapeSvgXml(theme.colors.primary)}"/>`);
  }

  // Cascade Master elements behind slide elements
  if (master?.masterElements && master.masterElements.length > 0) {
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
