import type {
  DocEmbeddedShapeKind,
  IDocEmbeddedChart,
  IDocEmbeddedShape,
} from '../types/doc-sdt';
import { encodeUtf8Base64DataUri } from './doc-medical-and-blocks';

export const UNIVER_DOC_CHART_PALETTE: readonly string[] = [
  '#2C53F1',
  '#466AF7',
  '#7690FA',
  '#64748B',
  '#31363F',
  '#7D8698',
];

function escapeSvg(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function fmt(n: number): string {
  return (Math.round(n * 100) / 100).toFixed(2).replace(/\.?0+$/, '');
}

function polarToCartesian(cx: number, cy: number, r: number, angleRad: number): { x: number; y: number } {
  return {
    x: cx + r * Math.cos(angleRad),
    y: cy + r * Math.sin(angleRad),
  };
}

function buildPieSlicePath(
  cx: number,
  cy: number,
  outerR: number,
  innerR: number,
  startAngle: number,
  endAngle: number
): string {
  const sweep = endAngle - startAngle;
  if (sweep >= Math.PI * 2 - 1e-4) {
    // Full 360-degree slice: split into two 180-degree arcs
    const mid = startAngle + Math.PI;
    return (
      buildPieSlicePath(cx, cy, outerR, innerR, startAngle, mid) +
      ' ' +
      buildPieSlicePath(cx, cy, outerR, innerR, mid, endAngle)
    );
  }
  const largeArc = sweep > Math.PI ? 1 : 0;
  const p1 = polarToCartesian(cx, cy, outerR, startAngle);
  const p2 = polarToCartesian(cx, cy, outerR, endAngle);

  if (innerR <= 0) {
    return `M ${fmt(cx)} ${fmt(cy)} L ${fmt(p1.x)} ${fmt(p1.y)} A ${fmt(outerR)} ${fmt(outerR)} 0 ${largeArc} 1 ${fmt(p2.x)} ${fmt(p2.y)} Z`;
  }

  const p3 = polarToCartesian(cx, cy, innerR, endAngle);
  const p4 = polarToCartesian(cx, cy, innerR, startAngle);
  return `M ${fmt(p1.x)} ${fmt(p1.y)} A ${fmt(outerR)} ${fmt(outerR)} 0 ${largeArc} 1 ${fmt(p2.x)} ${fmt(p2.y)} L ${fmt(p3.x)} ${fmt(p3.y)} A ${fmt(innerR)} ${fmt(innerR)} 0 ${largeArc} 0 ${fmt(p4.x)} ${fmt(p4.y)} Z`;
}

/**
 * Renders a crisp Univer-themed SVG chart (`bar`, `column`, `horizontalBar`, `line`, `area`, `pie`, `doughnut`, `scatter`, `radar`).
 */
export function renderDocChartSvg(spec: IDocEmbeddedChart): string {
  const widthPt = Math.max(180, spec.width ?? 360);
  const heightPt = Math.max(130, spec.height ?? 220);
  const svgW = Math.round(widthPt * 1.25);
  const svgH = Math.round(heightPt * 1.25);
  const fontAttr = `font-family="'PingFang SC','Microsoft YaHei',Arial,sans-serif"`;

  const categories = spec.categories?.length ? spec.categories : ['类别 1'];
  const seriesList = spec.series?.length
    ? spec.series
    : [{ name: '数据系列', values: categories.map(() => 0) }];

  const titleXml = spec.title
    ? `<text x="16" y="24" font-size="13" font-weight="700" fill="#1B1C1F" ${fontAttr}>${escapeSvg(spec.title)}</text>`
    : '';

  // Legend items along top-right or bottom
  const legendItems =
    spec.chartType === 'pie' || spec.chartType === 'doughnut'
      ? categories.map((cat, idx) => ({
          label: cat,
          color:
            seriesList[0]?.color && categories.length === 1
              ? seriesList[0].color
              : UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length],
        }))
      : seriesList.map((s, idx) => ({
          label: s.name || `系列 ${idx + 1}`,
          color: s.color || UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length],
        }));

  const legendXml = legendItems
    .slice(0, 6)
    .map((it, idx) => {
      const lx = svgW - 16 - (Math.min(legendItems.length, 6) - idx) * 76;
      const safeLx = Math.max(16 + idx * 72, lx);
      return `<g transform="translate(${fmt(safeLx)}, 14)"><rect x="0" y="0" width="9" height="9" rx="2" fill="${escapeSvg(it.color)}"/><text x="13" y="8.5" font-size="10" fill="#4E5565" ${fontAttr}>${escapeSvg(it.label.slice(0, 8))}</text></g>`;
    })
    .join('');

  const bodyParts: string[] = [];

  if (spec.chartType === 'pie' || spec.chartType === 'doughnut') {
    const vals = categories.map((_, idx) => Math.max(0, Number(seriesList[0]?.values?.[idx] ?? 0)));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = svgW * 0.42;
    const cy = 36 + (svgH - 48) / 2;
    const outerR = Math.max(32, Math.min(svgW * 0.28, (svgH - 64) * 0.44));
    const innerR = spec.chartType === 'doughnut' ? outerR * 0.56 : 0;

    let curAngle = -Math.PI / 2;
    vals.forEach((v, idx) => {
      const ratio = v / total;
      const sweep = ratio * Math.PI * 2;
      const endAngle = curAngle + Math.max(0.001, sweep);
      const color = UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length];
      const d = buildPieSlicePath(cx, cy, outerR, innerR, curAngle, endAngle);
      bodyParts.push(
        `<path d="${d}" fill="${escapeSvg(color)}" stroke="#FFFFFF" stroke-width="1.5" data-slice-index="${idx}"/>`
      );
      curAngle = endAngle;
    });

    if (spec.chartType === 'doughnut') {
      bodyParts.push(
        `<text x="${fmt(cx)}" y="${fmt(cy + 4)}" text-anchor="middle" font-size="12" font-weight="700" fill="#1B1C1F" ${fontAttr}>${fmt(vals.reduce((a, b) => a + b, 0))}</text>`
      );
    }

    // Right-side data breakdown list
    const listX = cx + outerR + 24;
    categories.slice(0, 6).forEach((cat, idx) => {
      const ly = 56 + idx * 22;
      const pct = Math.round(((vals[idx] ?? 0) / total) * 100);
      const col = UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length];
      bodyParts.push(
        `<rect x="${fmt(listX)}" y="${fmt(ly - 8)}" width="8" height="8" rx="2" fill="${escapeSvg(col)}"/>` +
          `<text x="${fmt(listX + 13)}" y="${fmt(ly)}" font-size="10.5" fill="#31363F" ${fontAttr}>${escapeSvg(cat)}: ${fmt(vals[idx] ?? 0)} (${pct}%)</text>`
      );
    });
  } else if (spec.chartType === 'horizontalBar') {
    const plotLeft = 78;
    const plotRight = svgW - 28;
    const plotTop = 42;
    const plotBottom = svgH - 26;
    const plotW = Math.max(60, plotRight - plotLeft);
    const plotH = Math.max(50, plotBottom - plotTop);

    const allVals = seriesList.flatMap((s) => s.values.map((v) => Number(v) || 0));
    const maxVal = Math.max(1, ...allVals);

    // Vertical grid lines
    for (let t = 0; t <= 4; t++) {
      const gx = plotLeft + (plotW * t) / 4;
      const tickVal = Math.round((maxVal * t) / 4);
      bodyParts.push(
        `<line x1="${fmt(gx)}" y1="${fmt(plotTop)}" x2="${fmt(gx)}" y2="${fmt(plotBottom)}" stroke="#EEEFF1" stroke-width="1"/>` +
          `<text x="${fmt(gx)}" y="${fmt(plotBottom + 15)}" text-anchor="middle" font-size="9.5" fill="#7D8698" ${fontAttr}>${tickVal}</text>`
      );
    }

    const catSlotH = plotH / categories.length;
    const barGroupH = catSlotH * 0.7;
    const singleBarH = Math.max(5, barGroupH / seriesList.length - 2);

    categories.forEach((cat, cIdx) => {
      const groupTop = plotTop + cIdx * catSlotH + (catSlotH - barGroupH) / 2;
      bodyParts.push(
        `<text x="${fmt(plotLeft - 8)}" y="${fmt(plotTop + (cIdx + 0.5) * catSlotH + 3.5)}" text-anchor="end" font-size="10" fill="#4E5565" ${fontAttr}>${escapeSvg(cat.slice(0, 8))}</text>`
      );
      seriesList.forEach((s, sIdx) => {
        const val = Math.max(0, Number(s.values[cIdx] ?? 0));
        const bw = (val / maxVal) * plotW;
        const by = groupTop + sIdx * (singleBarH + 2);
        const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
        bodyParts.push(
          `<rect x="${fmt(plotLeft)}" y="${fmt(by)}" width="${fmt(Math.max(1, bw))}" height="${fmt(singleBarH)}" rx="2" fill="${escapeSvg(col)}"/>`
        );
      });
    });

    bodyParts.push(
      `<line x1="${fmt(plotLeft)}" y1="${fmt(plotTop)}" x2="${fmt(plotLeft)}" y2="${fmt(plotBottom)}" stroke="#E3E5EA" stroke-width="1.2"/>`
    );
  } else if (spec.chartType === 'radar') {
    const cx = svgW * 0.5;
    const cy = 38 + (svgH - 54) / 2;
    const maxR = Math.max(36, Math.min(svgW * 0.34, (svgH - 72) * 0.44));
    const axisCount = Math.max(3, categories.length);
    const paddedCats =
      categories.length >= 3
        ? categories
        : [...categories, ...Array.from({ length: 3 - categories.length }, (_, k) => `维度 ${categories.length + k + 1}`)];
    const allVals = seriesList.flatMap((s) => s.values.map((v) => Math.max(0, Number(v) || 0)));
    const maxVal = Math.max(1, ...allVals);

    // Concentric web rings
    for (let ring = 1; ring <= 3; ring++) {
      const r = (maxR * ring) / 3;
      const ringPts = paddedCats
        .map((_, idx) => {
          const ang = -Math.PI / 2 + (idx * Math.PI * 2) / axisCount;
          const pt = polarToCartesian(cx, cy, r, ang);
          return `${fmt(pt.x)},${fmt(pt.y)}`;
        })
        .join(' ');
      bodyParts.push(
        `<polygon points="${ringPts}" fill="none" stroke="#E3E5EA" stroke-width="1"/>`
      );
    }

    // Radial spokes & perimeter labels
    paddedCats.forEach((cat, idx) => {
      const ang = -Math.PI / 2 + (idx * Math.PI * 2) / axisCount;
      const outer = polarToCartesian(cx, cy, maxR, ang);
      const lbl = polarToCartesian(cx, cy, maxR + 14, ang);
      bodyParts.push(
        `<line x1="${fmt(cx)}" y1="${fmt(cy)}" x2="${fmt(outer.x)}" y2="${fmt(outer.y)}" stroke="#EEEFF1" stroke-width="1"/>` +
          `<text x="${fmt(lbl.x)}" y="${fmt(lbl.y + 3.5)}" text-anchor="middle" font-size="9.5" fill="#4E5565" ${fontAttr}>${escapeSvg(cat.slice(0, 8))}</text>`
      );
    });

    // Series polygons
    seriesList.forEach((s, sIdx) => {
      const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
      const vertices = paddedCats.map((_, idx) => {
        const val = Math.max(0, Number(s.values[idx] ?? 0));
        const r = (val / maxVal) * maxR;
        const ang = -Math.PI / 2 + (idx * Math.PI * 2) / axisCount;
        return polarToCartesian(cx, cy, r, ang);
      });
      const polyPts = vertices.map((v) => `${fmt(v.x)},${fmt(v.y)}`).join(' ');
      bodyParts.push(
        `<polygon points="${polyPts}" fill="${escapeSvg(col)}" fill-opacity="0.18" stroke="${escapeSvg(col)}" stroke-width="2" stroke-linejoin="round"/>`
      );
      for (const v of vertices) {
        bodyParts.push(
          `<circle cx="${fmt(v.x)}" cy="${fmt(v.y)}" r="3" fill="#FFFFFF" stroke="${escapeSvg(col)}" stroke-width="1.8"/>`
        );
      }
    });
  } else {
    // `'bar'` | `'column'` | `'line'` | `'area'` | `'scatter'`
    const plotLeft = 48;
    const plotRight = svgW - 20;
    const plotTop = 44;
    const plotBottom = svgH - 30;
    const plotW = Math.max(80, plotRight - plotLeft);
    const plotH = Math.max(60, plotBottom - plotTop);

    const allVals = seriesList.flatMap((s) => s.values.map((v) => Number(v) || 0));
    const maxVal = Math.max(1, ...allVals) * 1.08;

    // Horizontal gridlines & Y ticks
    for (let t = 0; t <= 4; t++) {
      const gy = plotBottom - (plotH * t) / 4;
      const tickVal = Math.round(((maxVal / 1.08) * t) / 4);
      bodyParts.push(
        `<line x1="${fmt(plotLeft)}" y1="${fmt(gy)}" x2="${fmt(plotRight)}" y2="${fmt(gy)}" stroke="${t === 0 ? '#E3E5EA' : '#EEEFF1'}" stroke-width="1"/>` +
          `<text x="${fmt(plotLeft - 6)}" y="${fmt(gy + 3.5)}" text-anchor="end" font-size="9.5" fill="#7D8698" ${fontAttr}>${tickVal}</text>`
      );
    }

    const catSlotW = plotW / categories.length;
    categories.forEach((cat, cIdx) => {
      const cx = plotLeft + (cIdx + 0.5) * catSlotW;
      bodyParts.push(
        `<text x="${fmt(cx)}" y="${fmt(plotBottom + 16)}" text-anchor="middle" font-size="10" fill="#4E5565" ${fontAttr}>${escapeSvg(cat.slice(0, 10))}</text>`
      );
    });

    if (spec.chartType === 'bar' || spec.chartType === 'column') {
      const groupW = catSlotW * 0.64;
      const barW = Math.max(6, groupW / seriesList.length - 3);
      categories.forEach((_, cIdx) => {
        const groupStart = plotLeft + cIdx * catSlotW + (catSlotW - groupW) / 2;
        seriesList.forEach((s, sIdx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          const bh = (val / maxVal) * plotH;
          const bx = groupStart + sIdx * (barW + 3);
          const by = plotBottom - bh;
          const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
          bodyParts.push(
            `<rect x="${fmt(bx)}" y="${fmt(by)}" width="${fmt(barW)}" height="${fmt(Math.max(1, bh))}" rx="2" fill="${escapeSvg(col)}"/>`
          );
        });
      });
    } else if (spec.chartType === 'scatter') {
      seriesList.forEach((s, sIdx) => {
        const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
        categories.forEach((_, cIdx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          const px = plotLeft + (cIdx + 0.5) * catSlotW;
          const py = plotBottom - (val / maxVal) * plotH;
          bodyParts.push(
            `<circle cx="${fmt(px)}" cy="${fmt(py)}" r="4.5" fill="${escapeSvg(col)}" fill-opacity="0.82" stroke="#FFFFFF" stroke-width="1.5"/>`
          );
        });
      });
    } else {
      // `'line'` or `'area'`
      seriesList.forEach((s, sIdx) => {
        const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
        const pts = categories.map((_, cIdx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          return {
            x: plotLeft + (cIdx + 0.5) * catSlotW,
            y: plotBottom - (val / maxVal) * plotH,
          };
        });
        if (pts.length === 0) return;

        if (spec.chartType === 'area') {
          const areaD =
            `M ${fmt(pts[0].x)} ${fmt(plotBottom)} ` +
            pts.map((p) => `L ${fmt(p.x)} ${fmt(p.y)}`).join(' ') +
            ` L ${fmt(pts[pts.length - 1].x)} ${fmt(plotBottom)} Z`;
          bodyParts.push(
            `<path d="${areaD}" fill="${escapeSvg(col)}" fill-opacity="0.16" stroke="none"/>`
          );
        }

        const lineD = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${fmt(p.x)} ${fmt(p.y)}`).join(' ');
        bodyParts.push(
          `<path d="${lineD}" fill="none" stroke="${escapeSvg(col)}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`
        );
        for (const p of pts) {
          bodyParts.push(
            `<circle cx="${fmt(p.x)}" cy="${fmt(p.y)}" r="3.2" fill="#FFFFFF" stroke="${escapeSvg(col)}" stroke-width="2"/>`
          );
        }
      });
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}" data-block-kind="doc-chart" data-chart-type="${escapeSvg(spec.chartType)}">
  <rect x="0.5" y="0.5" width="${svgW - 1}" height="${svgH - 1}" rx="6" fill="#FFFFFF" stroke="#E3E5EA" stroke-width="1"/>
  ${titleXml}
  ${legendXml}
  ${bodyParts.join('\n  ')}
</svg>`;
}

export function renderDocChartToSvgDataUri(spec: IDocEmbeddedChart): {
  svg: string;
  dataUri: string;
  widthPt: number;
  heightPt: number;
} {
  const widthPt = Math.max(180, spec.width ?? 360);
  const heightPt = Math.max(130, spec.height ?? 220);
  const svg = renderDocChartSvg(spec);
  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt,
    heightPt,
  };
}

/**
 * Renders a crisp Univer-themed SVG shape (`rect`, `roundRect`, `ellipse`, `diamond`, `arrow`).
 */
export function renderDocShapeSvg(spec: IDocEmbeddedShape): string {
  const shapeKind: DocEmbeddedShapeKind = spec.shapeType ?? spec.kind ?? 'roundRect';
  const widthPt = Math.max(40, spec.width ?? 128);
  const heightPt = Math.max(24, spec.height ?? 48);
  const svgW = Math.round(widthPt * 1.25);
  const svgH = Math.round(heightPt * 1.25);
  const fill = spec.fillColor || '#F3F5FF';
  const stroke = spec.strokeColor || '#2C53F1';
  const textCol = spec.textColor || '#1B1C1F';
  const label = (spec.text ?? '').trim();

  let geomXml = '';
  if (shapeKind === 'rect') {
    geomXml = `<rect x="2" y="2" width="${svgW - 4}" height="${svgH - 4}" fill="${escapeSvg(fill)}" stroke="${escapeSvg(stroke)}" stroke-width="1.6"/>`;
  } else if (shapeKind === 'roundRect') {
    geomXml = `<rect x="2" y="2" width="${svgW - 4}" height="${svgH - 4}" rx="8" fill="${escapeSvg(fill)}" stroke="${escapeSvg(stroke)}" stroke-width="1.6"/>`;
  } else if (shapeKind === 'ellipse') {
    geomXml = `<ellipse cx="${fmt(svgW / 2)}" cy="${fmt(svgH / 2)}" rx="${fmt(svgW / 2 - 2)}" ry="${fmt(svgH / 2 - 2)}" fill="${escapeSvg(fill)}" stroke="${escapeSvg(stroke)}" stroke-width="1.6"/>`;
  } else if (shapeKind === 'diamond') {
    const pts = `${fmt(svgW / 2)},2 ${svgW - 2},${fmt(svgH / 2)} ${fmt(svgW / 2)},${svgH - 2} 2,${fmt(svgH / 2)}`;
    geomXml = `<polygon points="${pts}" fill="${escapeSvg(fill)}" stroke="${escapeSvg(stroke)}" stroke-width="1.6"/>`;
  } else {
    // `'arrow'`
    const shaftTop = svgH * 0.28;
    const shaftBottom = svgH * 0.72;
    const headStartX = svgW * 0.68;
    const pts = `2,${fmt(shaftTop)} ${fmt(headStartX)},${fmt(shaftTop)} ${fmt(headStartX)},4 ${svgW - 2},${fmt(svgH / 2)} ${fmt(headStartX)},${svgH - 4} ${fmt(headStartX)},${fmt(shaftBottom)} 2,${fmt(shaftBottom)}`;
    geomXml = `<polygon points="${pts}" fill="${escapeSvg(fill)}" stroke="${escapeSvg(stroke)}" stroke-width="1.6" stroke-linejoin="round"/>`;
  }

  const labelXml = label
    ? `<text x="${fmt(shapeKind === 'arrow' ? svgW * 0.42 : svgW / 2)}" y="${fmt(svgH / 2 + 4)}" text-anchor="middle" font-family="'PingFang SC','Microsoft YaHei',Arial,sans-serif" font-size="11.5" font-weight="600" fill="${escapeSvg(textCol)}">${escapeSvg(label)}</text>`
    : '';

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW}" height="${svgH}" viewBox="0 0 ${svgW} ${svgH}" data-block-kind="doc-shape" data-shape-type="${escapeSvg(shapeKind)}">
  ${geomXml}
  ${labelXml}
</svg>`;
}

export function renderDocShapeToSvgDataUri(spec: IDocEmbeddedShape): {
  svg: string;
  dataUri: string;
  widthPt: number;
  heightPt: number;
} {
  const widthPt = Math.max(40, spec.width ?? 128);
  const heightPt = Math.max(24, spec.height ?? 48);
  const svg = renderDocShapeSvg(spec);
  return {
    svg,
    dataUri: encodeUtf8Base64DataUri('image/svg+xml', svg),
    widthPt,
    heightPt,
  };
}
