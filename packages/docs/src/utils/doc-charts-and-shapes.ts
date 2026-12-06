import type {
  DocEmbeddedChartType,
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

export const DOC_SUPPORTED_CHART_TYPES: readonly DocEmbeddedChartType[] = [
  'column',
  'bar',
  'horizontalBar',
  'stackedColumn',
  'stackedBar',
  'line',
  'area',
  'stackedArea',
  'combo',
  'pie',
  'doughnut',
  'rose',
  'scatter',
  'bubble',
  'radar',
  'funnel',
  'waterfall',
  'treemap',
  'sunburst',
  'histogram',
  'boxplot',
  'pareto',
  'candlestick',
  'sankey',
  'heatmap',
  'gauge',
];

function escapeSvg(raw: string): string {
  return String(raw ?? '')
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

function interpolateBlueHeatColor(ratio: number): string {
  const t = Math.max(0, Math.min(1, ratio));
  // Smooth interpolation from `#EEF2FF` (238,242,255) -> `#2C53F1` (44,83,241)
  const r = Math.round(238 + (44 - 238) * t);
  const g = Math.round(242 + (83 - 242) * t);
  const b = Math.round(255 + (241 - 255) * t);
  return `rgb(${r},${g},${b})`;
}

/**
 * Renders a crisp Univer-themed SVG chart supporting 26 chart types (`column`, `bar`, `horizontalBar`,
 * `stackedColumn`, `stackedBar`, `line`, `area`, `stackedArea`, `combo`, `pie`, `doughnut`, `rose`,
 * `scatter`, `bubble`, `radar`, `funnel`, `waterfall`, `treemap`, `sunburst`, `histogram`, `boxplot`,
 * `pareto`, `candlestick`, `sankey`, `heatmap`, `gauge`).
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

  const isCategoryColoredChart =
    spec.chartType === 'pie' ||
    spec.chartType === 'doughnut' ||
    spec.chartType === 'rose' ||
    spec.chartType === 'funnel' ||
    spec.chartType === 'treemap' ||
    spec.chartType === 'sunburst';

  const legendItems = isCategoryColoredChart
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

  const legendXml =
    spec.chartType === 'gauge'
      ? ''
      : legendItems
          .slice(0, 6)
          .map((it, idx) => {
            const lx = svgW - 16 - (Math.min(legendItems.length, 6) - idx) * 76;
            const safeLx = Math.max(16 + idx * 72, lx);
            return `<g transform="translate(${fmt(safeLx)}, 14)"><rect x="0" y="0" width="9" height="9" rx="2" fill="${escapeSvg(it.color)}"/><text x="13" y="8.5" font-size="10" fill="#4E5565" ${fontAttr}>${escapeSvg(it.label.slice(0, 8))}</text></g>`;
          })
          .join('');

  const bodyParts: string[] = [];

  if (spec.chartType === 'pie' || spec.chartType === 'doughnut' || spec.chartType === 'rose') {
    const vals = categories.map((_, idx) => Math.max(0, Number(seriesList[0]?.values?.[idx] ?? 0)));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const maxV = Math.max(1, ...vals);
    const cx = svgW * 0.42;
    const cy = 36 + (svgH - 48) / 2;
    const outerR = Math.max(32, Math.min(svgW * 0.28, (svgH - 64) * 0.44));
    const innerR = spec.chartType === 'doughnut' ? outerR * 0.56 : spec.chartType === 'rose' ? outerR * 0.18 : 0;

    let curAngle = -Math.PI / 2;
    vals.forEach((v, idx) => {
      const sweep =
        spec.chartType === 'rose'
          ? (Math.PI * 2) / Math.max(1, vals.length)
          : (v / total) * Math.PI * 2;
      const sliceR =
        spec.chartType === 'rose'
          ? innerR + ((v / maxV) * (outerR - innerR) * 0.85 + (outerR - innerR) * 0.15)
          : outerR;
      const endAngle = curAngle + Math.max(0.001, sweep);
      const color = UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length];
      const d = buildPieSlicePath(cx, cy, sliceR, innerR, curAngle, endAngle);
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
  } else if (spec.chartType === 'sunburst') {
    const cx = svgW * 0.44;
    const cy = 38 + (svgH - 48) / 2;
    const maxR = Math.max(38, Math.min(svgW * 0.3, (svgH - 60) * 0.45));
    const innerR0 = maxR * 0.24;
    const midR = maxR * 0.62;

    const ring1Vals = categories.map((_, idx) => Math.max(1, Number(seriesList[0]?.values?.[idx] ?? 1)));
    const ring1Total = ring1Vals.reduce((a, b) => a + b, 0) || 1;
    let angleCursor = -Math.PI / 2;

    ring1Vals.forEach((v, idx) => {
      const sweep = (v / ring1Total) * Math.PI * 2;
      const endAngle = angleCursor + Math.max(0.01, sweep);
      const col = UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length];
      bodyParts.push(
        `<path d="${buildPieSlicePath(cx, cy, midR, innerR0, angleCursor, endAngle)}" fill="${escapeSvg(col)}" stroke="#FFFFFF" stroke-width="1.5" data-sunburst-ring="1"/>`
      );
      // Sub-divide outer ring across secondary series or split halves
      const subValues =
        seriesList.length > 1
          ? seriesList.slice(1).map((s) => Math.max(1, Number(s.values?.[idx] ?? v / 2)))
          : [v * 0.6, v * 0.4];
      const subSum = subValues.reduce((a, b) => a + b, 0) || 1;
      let subAng = angleCursor;
      subValues.forEach((sv, sIdx) => {
        const subSweep = (sv / subSum) * sweep;
        const subEnd = subAng + Math.max(0.005, subSweep);
        bodyParts.push(
          `<path d="${buildPieSlicePath(cx, cy, maxR, midR + 2, subAng, subEnd)}" fill="${escapeSvg(col)}" fill-opacity="${fmt(0.78 - sIdx * 0.2)}" stroke="#FFFFFF" stroke-width="1.2" data-sunburst-ring="2"/>`
        );
        subAng = subEnd;
      });
      angleCursor = endAngle;
    });
  } else if (spec.chartType === 'funnel') {
    const plotLeft = 48;
    const plotRight = svgW - 96;
    const plotTop = 44;
    const plotBottom = svgH - 20;
    const maxW = Math.max(80, plotRight - plotLeft);
    const centerX = plotLeft + maxW / 2;
    const vals = categories.map((_, idx) => Math.max(0, Number(seriesList[0]?.values?.[idx] ?? 0)));
    const maxVal = Math.max(1, ...vals);
    const stageCount = Math.max(1, categories.length);
    const stageGap = 4;
    const stageH = Math.max(16, (plotBottom - plotTop - stageGap * (stageCount - 1)) / stageCount);

    vals.forEach((v, idx) => {
      const nextV = idx + 1 < vals.length ? vals[idx + 1] : v * 0.72;
      const topW = Math.max(28, (v / maxVal) * maxW);
      const botW = Math.max(22, (nextV / maxVal) * maxW);
      const y1 = plotTop + idx * (stageH + stageGap);
      const y2 = y1 + stageH;
      const col = UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length];
      const pts = `${fmt(centerX - topW / 2)},${fmt(y1)} ${fmt(centerX + topW / 2)},${fmt(y1)} ${fmt(centerX + botW / 2)},${fmt(y2)} ${fmt(centerX - botW / 2)},${fmt(y2)}`;
      bodyParts.push(
        `<polygon points="${pts}" fill="${escapeSvg(col)}" fill-opacity="${fmt(0.95 - idx * 0.08)}" stroke="#FFFFFF" stroke-width="1.2" data-funnel-stage="${idx}"/>` +
          `<text x="${fmt(plotRight + 10)}" y="${fmt((y1 + y2) / 2 + 3.5)}" font-size="10" fill="#31363F" ${fontAttr}>${escapeSvg(categories[idx].slice(0, 8))}: ${fmt(v)}</text>`
      );
    });
  } else if (spec.chartType === 'treemap') {
    const plotLeft = 20;
    const plotTop = 42;
    const plotW = Math.max(100, svgW - 40);
    const plotH = Math.max(70, svgH - 58);
    const items = categories.map((cat, idx) => ({
      cat,
      val: Math.max(1, Number(seriesList[0]?.values?.[idx] ?? 1)),
      color: UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length],
    }));
    let rx = plotLeft;
    let ry = plotTop;
    let rw = plotW;
    let rh = plotH;
    let remTotal = items.reduce((acc, it) => acc + it.val, 0) || 1;

    items.forEach((it, idx) => {
      const isLast = idx === items.length - 1;
      const ratio = remTotal > 0 ? it.val / remTotal : 1;
      let tx = rx;
      let ty = ry;
      let tw = rw;
      let th = rh;
      if (!isLast) {
        if (rw >= rh) {
          tw = Math.max(18, rw * ratio);
          rx += tw;
          rw = Math.max(12, rw - tw);
        } else {
          th = Math.max(18, rh * ratio);
          ry += th;
          rh = Math.max(12, rh - th);
        }
      }
      remTotal -= it.val;
      bodyParts.push(
        `<rect x="${fmt(tx + 1.5)}" y="${fmt(ty + 1.5)}" width="${fmt(Math.max(4, tw - 3))}" height="${fmt(Math.max(4, th - 3))}" rx="4" fill="${escapeSvg(it.color)}" data-treemap-tile="${idx}"/>`
      );
      if (tw > 36 && th > 22) {
        bodyParts.push(
          `<text x="${fmt(tx + 8)}" y="${fmt(ty + 17)}" font-size="10.5" font-weight="600" fill="#FFFFFF" ${fontAttr}>${escapeSvg(it.cat.slice(0, 8))}</text>` +
            (th > 36
              ? `<text x="${fmt(tx + 8)}" y="${fmt(ty + 31)}" font-size="9.5" fill="#E9EDFF" ${fontAttr}>${fmt(it.val)}</text>`
              : '')
        );
      }
    });
  } else if (spec.chartType === 'waterfall') {
    const plotLeft = 48;
    const plotRight = svgW - 20;
    const plotTop = 44;
    const plotBottom = svgH - 30;
    const plotW = Math.max(80, plotRight - plotLeft);
    const plotH = Math.max(60, plotBottom - plotTop);

    const deltas = categories.map((_, idx) => Number(seriesList[0]?.values?.[idx] ?? 0) || 0);
    let running = 0;
    const bars = deltas.map((d) => {
      const start = running;
      const end = running + d;
      running = end;
      return { delta: d, start, end };
    });
    const minVal = Math.min(0, ...bars.flatMap((b) => [b.start, b.end]));
    const maxVal = Math.max(1, ...bars.flatMap((b) => [b.start, b.end])) * 1.1;
    const span = Math.max(1, maxVal - minVal);
    const toY = (v: number) => plotBottom - ((v - minVal) / span) * plotH;

    const zeroY = toY(0);
    bodyParts.push(
      `<line x1="${fmt(plotLeft)}" y1="${fmt(zeroY)}" x2="${fmt(plotRight)}" y2="${fmt(zeroY)}" stroke="#CBD5E1" stroke-width="1"/>`
    );

    const slotW = plotW / Math.max(1, categories.length);
    const barW = Math.max(10, slotW * 0.56);

    bars.forEach((b, idx) => {
      const bx = plotLeft + idx * slotW + (slotW - barW) / 2;
      const yTop = toY(Math.max(b.start, b.end));
      const yBot = toY(Math.min(b.start, b.end));
      const bh = Math.max(2, yBot - yTop);
      const col = b.delta >= 0 ? '#2C53F1' : '#DC2626';
      bodyParts.push(
        `<rect x="${fmt(bx)}" y="${fmt(yTop)}" width="${fmt(barW)}" height="${fmt(bh)}" rx="2" fill="${col}" data-waterfall-bar="${idx}"/>` +
          `<text x="${fmt(bx + barW / 2)}" y="${fmt(plotBottom + 16)}" text-anchor="middle" font-size="9.5" fill="#4E5565" ${fontAttr}>${escapeSvg(categories[idx].slice(0, 8))}</text>`
      );
      if (idx + 1 < bars.length) {
        const nextBx = plotLeft + (idx + 1) * slotW + (slotW - barW) / 2;
        const connY = toY(b.end);
        bodyParts.push(
          `<line x1="${fmt(bx + barW)}" y1="${fmt(connY)}" x2="${fmt(nextBx)}" y2="${fmt(connY)}" stroke="#94A3B8" stroke-dasharray="3,2" stroke-width="1"/>`
        );
      }
    });
  } else if (spec.chartType === 'sankey') {
    const leftX = 32;
    const rightX = svgW - 110;
    const nodeW = 14;
    const plotTop = 44;
    const plotH = Math.max(70, svgH - 64);

    const srcCount = Math.max(1, categories.length);
    const dstNames =
      seriesList.length > 1
        ? seriesList.map((s, idx) => s.name || `目标 ${idx + 1}`)
        : ['汇总流向 A', '汇总流向 B'];
    const dstCount = Math.max(1, dstNames.length);

    const srcTotals = categories.map((_, cIdx) =>
      Math.max(
        1,
        seriesList.reduce((acc, s) => acc + Math.max(0, Number(s.values?.[cIdx] ?? 0)), 0)
      )
    );
    const dstTotals = dstNames.map((_, dIdx) => {
      if (seriesList.length > 1) {
        return Math.max(
          1,
          (seriesList[dIdx]?.values ?? []).reduce((acc, v) => acc + Math.max(0, Number(v) || 0), 0)
        );
      }
      const sumAll = srcTotals.reduce((a, b) => a + b, 0);
      return Math.max(1, dIdx === 0 ? sumAll * 0.6 : sumAll * 0.4);
    });

    const srcGap = 8;
    const dstGap = 10;
    const srcAvailH = Math.max(30, plotH - srcGap * (srcCount - 1));
    const dstAvailH = Math.max(30, plotH - dstGap * (dstCount - 1));
    const sumSrc = srcTotals.reduce((a, b) => a + b, 0) || 1;
    const sumDst = dstTotals.reduce((a, b) => a + b, 0) || 1;

    let sy = plotTop;
    const srcBoxes = srcTotals.map((tot, idx) => {
      const h = Math.max(10, (tot / sumSrc) * srcAvailH);
      const box = { y: sy, h, nextOff: 0, color: UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length] };
      sy += h + srcGap;
      return box;
    });

    let dy = plotTop;
    const dstBoxes = dstTotals.map((tot, idx) => {
      const h = Math.max(12, (tot / sumDst) * dstAvailH);
      const box = { y: dy, h, nextOff: 0, color: UNIVER_DOC_CHART_PALETTE[(idx + 2) % UNIVER_DOC_CHART_PALETTE.length] };
      dy += h + dstGap;
      return box;
    });

    // Bezier ribbons
    categories.forEach((_, cIdx) => {
      const sb = srcBoxes[cIdx];
      dstNames.forEach((__, dIdx) => {
        const db = dstBoxes[dIdx];
        const rawFlow =
          seriesList.length > 1
            ? Math.max(0, Number(seriesList[dIdx]?.values?.[cIdx] ?? 0))
            : srcTotals[cIdx] * (dIdx === 0 ? 0.6 : 0.4);
        if (rawFlow <= 0) return;
        const h1 = Math.max(2, (rawFlow / srcTotals[cIdx]) * sb.h);
        const h2 = Math.max(2, (rawFlow / dstTotals[dIdx]) * db.h);
        const y1Top = sb.y + sb.nextOff;
        const y2Top = db.y + db.nextOff;
        sb.nextOff += h1;
        db.nextOff += h2;
        const x1 = leftX + nodeW;
        const x2 = rightX;
        const midX = (x1 + x2) / 2;
        const dPath =
          `M ${fmt(x1)} ${fmt(y1Top)} ` +
          `C ${fmt(midX)} ${fmt(y1Top)}, ${fmt(midX)} ${fmt(y2Top)}, ${fmt(x2)} ${fmt(y2Top)} ` +
          `L ${fmt(x2)} ${fmt(y2Top + h2)} ` +
          `C ${fmt(midX)} ${fmt(y2Top + h2)}, ${fmt(midX)} ${fmt(y1Top + h1)}, ${fmt(x1)} ${fmt(y1Top + h1)} Z`;
        bodyParts.push(
          `<path d="${dPath}" fill="${escapeSvg(sb.color)}" fill-opacity="0.24" stroke="none" data-sankey-link="${cIdx}-${dIdx}"/>`
        );
      });
    });

    srcBoxes.forEach((sb, idx) => {
      bodyParts.push(
        `<rect x="${leftX}" y="${fmt(sb.y)}" width="${nodeW}" height="${fmt(sb.h)}" rx="3" fill="${escapeSvg(sb.color)}"/>` +
          `<text x="${leftX + nodeW + 6}" y="${fmt(sb.y + sb.h / 2 + 3.5)}" font-size="9.5" fill="#1B1C1F" ${fontAttr}>${escapeSvg(categories[idx].slice(0, 8))}</text>`
      );
    });
    dstBoxes.forEach((db, idx) => {
      bodyParts.push(
        `<rect x="${rightX}" y="${fmt(db.y)}" width="${nodeW}" height="${fmt(db.h)}" rx="3" fill="${escapeSvg(db.color)}"/>` +
          `<text x="${rightX + nodeW + 6}" y="${fmt(db.y + db.h / 2 + 3.5)}" font-size="9.5" fill="#1B1C1F" ${fontAttr}>${escapeSvg(dstNames[idx].slice(0, 8))}</text>`
      );
    });
  } else if (spec.chartType === 'heatmap') {
    const plotLeft = 68;
    const plotRight = svgW - 20;
    const plotTop = 44;
    const plotBottom = svgH - 30;
    const cols = Math.max(1, categories.length);
    const rows = Math.max(1, seriesList.length);
    const cellW = Math.max(20, (plotRight - plotLeft) / cols);
    const cellH = Math.max(18, (plotBottom - plotTop) / rows);

    const allVals = seriesList.flatMap((s) => categories.map((_, cIdx) => Number(s.values?.[cIdx] ?? 0) || 0));
    const minV = Math.min(...allVals);
    const maxV = Math.max(minV + 1, ...allVals);

    categories.forEach((cat, cIdx) => {
      bodyParts.push(
        `<text x="${fmt(plotLeft + (cIdx + 0.5) * cellW)}" y="${fmt(plotBottom + 16)}" text-anchor="middle" font-size="9.5" fill="#4E5565" ${fontAttr}>${escapeSvg(cat.slice(0, 8))}</text>`
      );
    });

    seriesList.forEach((s, rIdx) => {
      const ry = plotTop + rIdx * cellH;
      bodyParts.push(
        `<text x="${fmt(plotLeft - 8)}" y="${fmt(ry + cellH / 2 + 3.5)}" text-anchor="end" font-size="9.5" fill="#4E5565" ${fontAttr}>${escapeSvg((s.name || `行 ${rIdx + 1}`).slice(0, 7))}</text>`
      );
      categories.forEach((_, cIdx) => {
        const val = Number(s.values?.[cIdx] ?? 0) || 0;
        const ratio = (val - minV) / (maxV - minV);
        const bg = interpolateBlueHeatColor(ratio);
        const textFill = ratio > 0.55 ? '#FFFFFF' : '#1B1C1F';
        const cx = plotLeft + cIdx * cellW;
        bodyParts.push(
          `<rect x="${fmt(cx + 1)}" y="${fmt(ry + 1)}" width="${fmt(Math.max(4, cellW - 2))}" height="${fmt(Math.max(4, cellH - 2))}" rx="3" fill="${bg}" data-heatmap-cell="${rIdx}-${cIdx}"/>` +
            `<text x="${fmt(cx + cellW / 2)}" y="${fmt(ry + cellH / 2 + 3.5)}" text-anchor="middle" font-size="9.5" font-weight="600" fill="${textFill}" ${fontAttr}>${fmt(val)}</text>`
        );
      });
    });
  } else if (spec.chartType === 'gauge') {
    const rawVal = Number(seriesList[0]?.values?.[0] ?? 75) || 0;
    const maxTarget = Number(seriesList[0]?.values?.[1] ?? 100) || 100;
    const ratio = Math.max(0, Math.min(1, rawVal / Math.max(1, maxTarget)));
    const cx = svgW * 0.5;
    const cy = svgH * 0.72;
    const outerR = Math.max(48, Math.min(svgW * 0.34, svgH * 0.48));
    const innerR = outerR * 0.74;

    const trackPath = buildPieSlicePath(cx, cy, outerR, innerR, -Math.PI, 0);
    const valEndAngle = -Math.PI + Math.max(0.01, ratio * Math.PI);
    const valPath = buildPieSlicePath(cx, cy, outerR, innerR, -Math.PI, valEndAngle);
    const needleTip = polarToCartesian(cx, cy, innerR - 6, valEndAngle);
    const col = seriesList[0]?.color || '#2C53F1';

    bodyParts.push(
      `<path d="${trackPath}" fill="#EEEFF1" data-gauge-track="true"/>` +
        `<path d="${valPath}" fill="${escapeSvg(col)}" data-gauge-arc="true"/>` +
        `<line x1="${fmt(cx)}" y1="${fmt(cy)}" x2="${fmt(needleTip.x)}" y2="${fmt(needleTip.y)}" stroke="#1B1C1F" stroke-width="2.4" stroke-linecap="round"/>` +
        `<circle cx="${fmt(cx)}" cy="${fmt(cy)}" r="5" fill="#1B1C1F"/>` +
        `<text x="${fmt(cx)}" y="${fmt(cy + 24)}" text-anchor="middle" font-size="16" font-weight="700" fill="#1B1C1F" ${fontAttr}>${fmt(rawVal)} (${Math.round(ratio * 100)}%)</text>`
    );
  } else if (spec.chartType === 'boxplot') {
    const plotLeft = 48;
    const plotRight = svgW - 20;
    const plotTop = 44;
    const plotBottom = svgH - 30;
    const plotW = Math.max(80, plotRight - plotLeft);
    const plotH = Math.max(60, plotBottom - plotTop);

    // Derive 5-number summary `[min, q1, median, q3, max]` per category across series (or around primary value)
    const stats = categories.map((_, cIdx) => {
      const colNums = seriesList
        .map((s) => Number(s.values?.[cIdx] ?? NaN))
        .filter((n) => Number.isFinite(n))
        .sort((a, b) => a - b);
      if (colNums.length >= 5) {
        return {
          min: colNums[0],
          q1: colNums[Math.floor(colNums.length * 0.25)],
          med: colNums[Math.floor(colNums.length * 0.5)],
          q3: colNums[Math.floor(colNums.length * 0.75)],
          max: colNums[colNums.length - 1],
        };
      }
      const center = colNums[0] ?? 50;
      const spread = Math.max(4, Math.abs(center) * 0.25);
      return {
        min: Math.max(0, center - spread * 1.5),
        q1: Math.max(0, center - spread * 0.7),
        med: center,
        q3: center + spread * 0.7,
        max: center + spread * 1.5,
      };
    });

    const maxV = Math.max(1, ...stats.map((st) => st.max)) * 1.08;
    const toY = (v: number) => plotBottom - (v / maxV) * plotH;
    const slotW = plotW / Math.max(1, categories.length);
    const boxW = Math.max(12, Math.min(36, slotW * 0.48));

    stats.forEach((st, idx) => {
      const cx = plotLeft + (idx + 0.5) * slotW;
      const bx = cx - boxW / 2;
      const yMin = toY(st.min);
      const yQ1 = toY(st.q1);
      const yMed = toY(st.med);
      const yQ3 = toY(st.q3);
      const yMax = toY(st.max);
      const col = UNIVER_DOC_CHART_PALETTE[idx % UNIVER_DOC_CHART_PALETTE.length];

      bodyParts.push(
        `<line x1="${fmt(cx)}" y1="${fmt(yMax)}" x2="${fmt(cx)}" y2="${fmt(yMin)}" stroke="${escapeSvg(col)}" stroke-width="1.5"/>` +
          `<line x1="${fmt(cx - boxW * 0.3)}" y1="${fmt(yMax)}" x2="${fmt(cx + boxW * 0.3)}" y2="${fmt(yMax)}" stroke="${escapeSvg(col)}" stroke-width="1.5"/>` +
          `<line x1="${fmt(cx - boxW * 0.3)}" y1="${fmt(yMin)}" x2="${fmt(cx + boxW * 0.3)}" y2="${fmt(yMin)}" stroke="${escapeSvg(col)}" stroke-width="1.5"/>` +
          `<rect x="${fmt(bx)}" y="${fmt(yQ3)}" width="${fmt(boxW)}" height="${fmt(Math.max(3, yQ1 - yQ3))}" rx="2" fill="#F3F5FF" stroke="${escapeSvg(col)}" stroke-width="1.6" data-boxplot-box="${idx}"/>` +
          `<line x1="${fmt(bx)}" y1="${fmt(yMed)}" x2="${fmt(bx + boxW)}" y2="${fmt(yMed)}" stroke="${escapeSvg(col)}" stroke-width="2.2"/>` +
          `<text x="${fmt(cx)}" y="${fmt(plotBottom + 16)}" text-anchor="middle" font-size="9.5" fill="#4E5565" ${fontAttr}>${escapeSvg(categories[idx].slice(0, 8))}</text>`
      );
    });
  } else if (spec.chartType === 'candlestick') {
    const plotLeft = 48;
    const plotRight = svgW - 20;
    const plotTop = 44;
    const plotBottom = svgH - 30;
    const plotW = Math.max(80, plotRight - plotLeft);
    const plotH = Math.max(60, plotBottom - plotTop);

    // Support 4-series `[Open, High, Low, Close]` OR synthetic OHLC from single series
    const candles = categories.map((_, cIdx) => {
      if (seriesList.length >= 4) {
        const open = Number(seriesList[0]?.values?.[cIdx] ?? 100);
        const high = Number(seriesList[1]?.values?.[cIdx] ?? open * 1.1);
        const low = Number(seriesList[2]?.values?.[cIdx] ?? open * 0.9);
        const close = Number(seriesList[3]?.values?.[cIdx] ?? open);
        return {
          open,
          high: Math.max(high, open, close),
          low: Math.min(low, open, close),
          close,
        };
      }
      const prevClose = cIdx > 0 ? Number(seriesList[0]?.values?.[cIdx - 1] ?? 100) : Number(seriesList[0]?.values?.[0] ?? 100) * 0.94;
      const close = Number(seriesList[0]?.values?.[cIdx] ?? 100);
      const high = Math.max(prevClose, close) * 1.08;
      const low = Math.min(prevClose, close) * 0.92;
      return { open: prevClose, high, low, close };
    });

    const minV = Math.min(...candles.map((c) => c.low)) * 0.95;
    const maxV = Math.max(minV + 1, ...candles.map((c) => c.high)) * 1.05;
    const toY = (v: number) => plotBottom - ((v - minV) / (maxV - minV)) * plotH;
    const slotW = plotW / Math.max(1, categories.length);
    const bodyW = Math.max(8, Math.min(28, slotW * 0.5));

    candles.forEach((c, idx) => {
      const cx = plotLeft + (idx + 0.5) * slotW;
      const bullish = c.close >= c.open;
      const col = bullish ? '#059669' : '#DC2626';
      const yHigh = toY(c.high);
      const yLow = toY(c.low);
      const yTop = toY(Math.max(c.open, c.close));
      const yBot = toY(Math.min(c.open, c.close));
      bodyParts.push(
        `<line x1="${fmt(cx)}" y1="${fmt(yHigh)}" x2="${fmt(cx)}" y2="${fmt(yLow)}" stroke="${col}" stroke-width="1.5"/>` +
          `<rect x="${fmt(cx - bodyW / 2)}" y="${fmt(yTop)}" width="${fmt(bodyW)}" height="${fmt(Math.max(2.5, yBot - yTop))}" rx="1.5" fill="${col}" data-candlestick="${idx}"/>` +
          `<text x="${fmt(cx)}" y="${fmt(plotBottom + 16)}" text-anchor="middle" font-size="9.5" fill="#4E5565" ${fontAttr}>${escapeSvg(categories[idx].slice(0, 8))}</text>`
      );
    });
  } else if (spec.chartType === 'horizontalBar' || spec.chartType === 'stackedBar') {
    const plotLeft = 78;
    const plotRight = svgW - 28;
    const plotTop = 42;
    const plotBottom = svgH - 26;
    const plotW = Math.max(60, plotRight - plotLeft);
    const plotH = Math.max(50, plotBottom - plotTop);

    const isStacked = spec.chartType === 'stackedBar';
    const maxVal = isStacked
      ? Math.max(
          1,
          ...categories.map((_, cIdx) =>
            seriesList.reduce((acc, s) => acc + Math.max(0, Number(s.values[cIdx] ?? 0)), 0)
          )
        )
      : Math.max(1, ...seriesList.flatMap((s) => s.values.map((v) => Number(v) || 0)));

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
    const singleBarH = isStacked
      ? Math.max(8, barGroupH * 0.8)
      : Math.max(5, barGroupH / seriesList.length - 2);

    categories.forEach((cat, cIdx) => {
      const groupTop = plotTop + cIdx * catSlotH + (catSlotH - barGroupH) / 2;
      bodyParts.push(
        `<text x="${fmt(plotLeft - 8)}" y="${fmt(plotTop + (cIdx + 0.5) * catSlotH + 3.5)}" text-anchor="end" font-size="10" fill="#4E5565" ${fontAttr}>${escapeSvg(cat.slice(0, 8))}</text>`
      );
      let xCursor = plotLeft;
      seriesList.forEach((s, sIdx) => {
        const val = Math.max(0, Number(s.values[cIdx] ?? 0));
        const bw = (val / maxVal) * plotW;
        const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
        if (isStacked) {
          bodyParts.push(
            `<rect x="${fmt(xCursor)}" y="${fmt(groupTop)}" width="${fmt(Math.max(1, bw))}" height="${fmt(singleBarH)}" fill="${escapeSvg(col)}"/>`
          );
          xCursor += bw;
        } else {
          const by = groupTop + sIdx * (singleBarH + 2);
          bodyParts.push(
            `<rect x="${fmt(plotLeft)}" y="${fmt(by)}" width="${fmt(Math.max(1, bw))}" height="${fmt(singleBarH)}" rx="2" fill="${escapeSvg(col)}"/>`
          );
        }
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
        : [
            ...categories,
            ...Array.from({ length: 3 - categories.length }, (_, k) => `维度 ${categories.length + k + 1}`),
          ];
    const allVals = seriesList.flatMap((s) => s.values.map((v) => Math.max(0, Number(v) || 0)));
    const maxVal = Math.max(1, ...allVals);

    for (let ring = 1; ring <= 3; ring++) {
      const r = (maxR * ring) / 3;
      const ringPts = paddedCats
        .map((_, idx) => {
          const ang = -Math.PI / 2 + (idx * Math.PI * 2) / axisCount;
          const pt = polarToCartesian(cx, cy, r, ang);
          return `${fmt(pt.x)},${fmt(pt.y)}`;
        })
        .join(' ');
      bodyParts.push(`<polygon points="${ringPts}" fill="none" stroke="#E3E5EA" stroke-width="1"/>`);
    }

    paddedCats.forEach((cat, idx) => {
      const ang = -Math.PI / 2 + (idx * Math.PI * 2) / axisCount;
      const outer = polarToCartesian(cx, cy, maxR, ang);
      const lbl = polarToCartesian(cx, cy, maxR + 14, ang);
      bodyParts.push(
        `<line x1="${fmt(cx)}" y1="${fmt(cy)}" x2="${fmt(outer.x)}" y2="${fmt(outer.y)}" stroke="#EEEFF1" stroke-width="1"/>` +
          `<text x="${fmt(lbl.x)}" y="${fmt(lbl.y + 3.5)}" text-anchor="middle" font-size="9.5" fill="#4E5565" ${fontAttr}>${escapeSvg(cat.slice(0, 8))}</text>`
      );
    });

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
    // Cartesian X/Y charts: `column`, `bar`, `stackedColumn`, `histogram`, `pareto`, `combo`, `scatter`, `bubble`, `line`, `area`, `stackedArea`
    const plotLeft = 48;
    const plotRight = spec.chartType === 'pareto' ? svgW - 38 : svgW - 20;
    const plotTop = 44;
    const plotBottom = svgH - 30;
    const plotW = Math.max(80, plotRight - plotLeft);
    const plotH = Math.max(60, plotBottom - plotTop);

    const isStacked = spec.chartType === 'stackedColumn' || spec.chartType === 'stackedArea';
    const rawMax = isStacked
      ? Math.max(
          1,
          ...categories.map((_, cIdx) =>
            seriesList.reduce((acc, s) => acc + Math.max(0, Number(s.values[cIdx] ?? 0)), 0)
          )
        )
      : Math.max(1, ...seriesList.flatMap((s) => s.values.map((v) => Number(v) || 0)));
    const maxVal = rawMax * 1.08;

    for (let t = 0; t <= 4; t++) {
      const gy = plotBottom - (plotH * t) / 4;
      const tickVal = Math.round((rawMax * t) / 4);
      bodyParts.push(
        `<line x1="${fmt(plotLeft)}" y1="${fmt(gy)}" x2="${fmt(plotRight)}" y2="${fmt(gy)}" stroke="${t === 0 ? '#E3E5EA' : '#EEEFF1'}" stroke-width="1"/>` +
          `<text x="${fmt(plotLeft - 6)}" y="${fmt(gy + 3.5)}" text-anchor="end" font-size="9.5" fill="#7D8698" ${fontAttr}>${tickVal}</text>`
      );
    }

    // Prepare sorted categories if Pareto
    const paretoOrder =
      spec.chartType === 'pareto'
        ? categories
            .map((cat, idx) => ({ cat, val: Math.max(0, Number(seriesList[0]?.values?.[idx] ?? 0)) }))
            .sort((a, b) => b.val - a.val)
        : null;

    const effCats = paretoOrder ? paretoOrder.map((p) => p.cat) : categories;
    const catSlotW = plotW / Math.max(1, effCats.length);
    effCats.forEach((cat, cIdx) => {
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
    } else if (spec.chartType === 'stackedColumn') {
      const barW = Math.max(10, catSlotW * 0.54);
      categories.forEach((_, cIdx) => {
        const bx = plotLeft + cIdx * catSlotW + (catSlotW - barW) / 2;
        let yCursor = plotBottom;
        seriesList.forEach((s, sIdx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          const bh = (val / maxVal) * plotH;
          yCursor -= bh;
          const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
          bodyParts.push(
            `<rect x="${fmt(bx)}" y="${fmt(yCursor)}" width="${fmt(barW)}" height="${fmt(Math.max(1, bh))}" fill="${escapeSvg(col)}"/>`
          );
        });
      });
    } else if (spec.chartType === 'histogram') {
      const col = seriesList[0]?.color || UNIVER_DOC_CHART_PALETTE[0];
      const barW = Math.max(8, catSlotW - 1.5);
      const pts: Array<{ x: number; y: number }> = [];
      categories.forEach((_, cIdx) => {
        const val = Math.max(0, Number(seriesList[0]?.values?.[cIdx] ?? 0));
        const bh = (val / maxVal) * plotH;
        const bx = plotLeft + cIdx * catSlotW + 0.75;
        const by = plotBottom - bh;
        pts.push({ x: plotLeft + (cIdx + 0.5) * catSlotW, y: by });
        bodyParts.push(
          `<rect x="${fmt(bx)}" y="${fmt(by)}" width="${fmt(barW)}" height="${fmt(Math.max(1, bh))}" fill="${escapeSvg(col)}" fill-opacity="0.78" stroke="#FFFFFF" stroke-width="1" data-histogram-bin="${cIdx}"/>`
        );
      });
      if (pts.length >= 2) {
        const dCurve = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${fmt(p.x)} ${fmt(p.y)}`).join(' ');
        bodyParts.push(
          `<path d="${dCurve}" fill="none" stroke="#1B1C1F" stroke-width="1.6" stroke-dasharray="4,2"/>`
        );
      }
    } else if (spec.chartType === 'pareto' && paretoOrder) {
      const barW = Math.max(10, catSlotW * 0.56);
      const sumTotal = paretoOrder.reduce((acc, p) => acc + p.val, 0) || 1;
      let cum = 0;
      const linePts: Array<{ x: number; y: number }> = [];
      paretoOrder.forEach((p, idx) => {
        const bh = (p.val / maxVal) * plotH;
        const bx = plotLeft + idx * catSlotW + (catSlotW - barW) / 2;
        const by = plotBottom - bh;
        cum += p.val;
        const cumPct = cum / sumTotal;
        linePts.push({
          x: plotLeft + (idx + 0.5) * catSlotW,
          y: plotBottom - cumPct * plotH,
        });
        bodyParts.push(
          `<rect x="${fmt(bx)}" y="${fmt(by)}" width="${fmt(barW)}" height="${fmt(Math.max(1, bh))}" rx="2" fill="#2C53F1" data-pareto-bar="${idx}"/>`
        );
      });
      if (linePts.length > 0) {
        const dLine = linePts.map((pt, i) => `${i === 0 ? 'M' : 'L'} ${fmt(pt.x)} ${fmt(pt.y)}`).join(' ');
        bodyParts.push(
          `<path d="${dLine}" fill="none" stroke="#D97706" stroke-width="2.2" data-pareto-curve="true"/>` +
            `<text x="${fmt(plotRight + 4)}" y="${fmt(plotTop + 4)}" font-size="9" fill="#D97706" ${fontAttr}>100%</text>`
        );
        for (const pt of linePts) {
          bodyParts.push(
            `<circle cx="${fmt(pt.x)}" cy="${fmt(pt.y)}" r="3" fill="#FFFFFF" stroke="#D97706" stroke-width="1.8"/>`
          );
        }
      }
    } else if (spec.chartType === 'combo') {
      const barW = Math.max(10, catSlotW * 0.52);
      const barSeries = seriesList[0];
      const barCol = barSeries?.color || UNIVER_DOC_CHART_PALETTE[0];
      categories.forEach((_, cIdx) => {
        const val = Math.max(0, Number(barSeries?.values?.[cIdx] ?? 0));
        const bh = (val / maxVal) * plotH;
        const bx = plotLeft + cIdx * catSlotW + (catSlotW - barW) / 2;
        bodyParts.push(
          `<rect x="${fmt(bx)}" y="${fmt(plotBottom - bh)}" width="${fmt(barW)}" height="${fmt(Math.max(1, bh))}" rx="2" fill="${escapeSvg(barCol)}"/>`
        );
      });
      const overlayList = seriesList.length > 1 ? seriesList.slice(1) : [barSeries];
      overlayList.forEach((s, oIdx) => {
        const lCol = s.color || UNIVER_DOC_CHART_PALETTE[(oIdx + 1) % UNIVER_DOC_CHART_PALETTE.length];
        const pts = categories.map((_, cIdx) => ({
          x: plotLeft + (cIdx + 0.5) * catSlotW,
          y: plotBottom - (Math.max(0, Number(s?.values?.[cIdx] ?? 0)) / maxVal) * plotH,
        }));
        if (pts.length > 0) {
          const lineD = pts.map((p, i) => `${i === 0 ? 'M' : 'L'} ${fmt(p.x)} ${fmt(p.y)}`).join(' ');
          bodyParts.push(
            `<path d="${lineD}" fill="none" stroke="${escapeSvg(lCol)}" stroke-width="2.2" data-combo-line="${oIdx}"/>`
          );
          for (const p of pts) {
            bodyParts.push(
              `<circle cx="${fmt(p.x)}" cy="${fmt(p.y)}" r="3.4" fill="#FFFFFF" stroke="${escapeSvg(lCol)}" stroke-width="2"/>`
            );
          }
        }
      });
    } else if (spec.chartType === 'scatter' || spec.chartType === 'bubble') {
      const isBubble = spec.chartType === 'bubble';
      const sizeSeries = isBubble && seriesList.length > 1 ? seriesList[1] : seriesList[0];
      const maxSizeVal = Math.max(1, ...(sizeSeries?.values ?? [1]).map((v) => Math.abs(Number(v) || 1)));
      const iterSeries = isBubble && seriesList.length > 1 ? [seriesList[0]] : seriesList;

      iterSeries.forEach((s, sIdx) => {
        const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
        categories.forEach((_, cIdx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          const px = plotLeft + (cIdx + 0.5) * catSlotW;
          const py = plotBottom - (val / maxVal) * plotH;
          const radius = isBubble
            ? 5 + (Math.abs(Number(sizeSeries?.values?.[cIdx] ?? val)) / maxSizeVal) * 14
            : 4.5;
          bodyParts.push(
            `<circle cx="${fmt(px)}" cy="${fmt(py)}" r="${fmt(radius)}" fill="${escapeSvg(col)}" fill-opacity="${isBubble ? '0.52' : '0.82'}" stroke="${isBubble ? escapeSvg(col) : '#FFFFFF'}" stroke-width="1.5" data-point-index="${cIdx}"/>`
          );
        });
      });
    } else {
      // `'line'`, `'area'`, `'stackedArea'`
      const cumulativeY = new Array<number>(categories.length).fill(0);
      seriesList.forEach((s, sIdx) => {
        const col = s.color || UNIVER_DOC_CHART_PALETTE[sIdx % UNIVER_DOC_CHART_PALETTE.length];
        const basePts = categories.map((_, cIdx) => ({
          x: plotLeft + (cIdx + 0.5) * catSlotW,
          y: plotBottom - (cumulativeY[cIdx] / maxVal) * plotH,
        }));
        const pts = categories.map((_, cIdx) => {
          const val = Math.max(0, Number(s.values[cIdx] ?? 0));
          const nextCum = spec.chartType === 'stackedArea' ? cumulativeY[cIdx] + val : val;
          if (spec.chartType === 'stackedArea') cumulativeY[cIdx] = nextCum;
          return {
            x: plotLeft + (cIdx + 0.5) * catSlotW,
            y: plotBottom - (nextCum / maxVal) * plotH,
          };
        });
        if (pts.length === 0) return;

        if (spec.chartType === 'area' || spec.chartType === 'stackedArea') {
          const lowerEdge =
            spec.chartType === 'stackedArea'
              ? [...basePts].reverse().map((p) => `L ${fmt(p.x)} ${fmt(p.y)}`).join(' ')
              : `L ${fmt(pts[pts.length - 1].x)} ${fmt(plotBottom)} L ${fmt(pts[0].x)} ${fmt(plotBottom)}`;
          const areaD =
            `M ${fmt(pts[0].x)} ${fmt(pts[0].y)} ` +
            pts.slice(1).map((p) => `L ${fmt(p.x)} ${fmt(p.y)}`).join(' ') +
            ` ${lowerEdge} Z`;
          bodyParts.push(
            `<path d="${areaD}" fill="${escapeSvg(col)}" fill-opacity="${spec.chartType === 'stackedArea' ? '0.28' : '0.16'}" stroke="none"/>`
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
