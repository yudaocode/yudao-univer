import {
  type ICellData,
  ICommandService,
  IUniverInstanceService,
  type Nullable,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { IRenderManagerService } from '@univerjs/engine-render';
import { SetRangeValuesMutation, SetWorksheetActiveOperation } from '@univerjs/sheets';
import { SheetScrollManagerService, SheetSkeletonManagerService } from '@univerjs/sheets-ui';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddOrUpdateSheetShapeCommand,
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  AddSheetOutlineGroupCommand,
  ApplySheetSlicerSelectionCommand,
  ApplySheetTimelineFilterCommand,
  BindSheetCellDatasetCommand,
  cellCoordsToA1,
  colIndexToLetter,
  evaluateWorksheetConditionalVisuals,
  ExpandSheetOutlineToLevelCommand,
  extractSlicerMemberItems,
  extractTimelineBuckets,
  getCellYudaoMeta,
  hasCellPlaceholder,
  type IConditionalFormatEvalResult,
  type ISheetCellYudaoMeta,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  ISheetIoService,
  type ISheetOutlineGroup,
  type ISheetPivotConfig,
  type ISheetPrintConfig,
  type ISheetResolvedChartData,
  type ISheetSlicerConfig,
  type ISheetSlicerItem,
  ISheetTemplateService,
  type ISheetTimelineBucket,
  type ISheetTimelineConfig,
  parseA1Range,
  RemoveSheetShapeCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
  renderConditionalIconSvg,
  renderIndustrialBarcodeDataUri,
  renderQrCodeDataUri,
  renderSheetChartSvg,
  renderSheetRichCellHtml,
  resolveSelectionMasterCell,
  resolveShapeDisplayText,
  resolveSheetChartData,
  resolveWorksheetPrintConfig,
  type SheetSlicerSelectionMode,
  type SheetTimelineGranularity,
  ToggleSheetOutlineCollapseCommand,
  UpdateSheetShapeCommand,
} from '@yudaocode/univer-sheets';
import React, { useEffect, useMemo, useRef, useState } from 'react';
import { useSheetsUILocale } from '../../locale/use-sheets-ui-locale';
import { ISheetsUIFeatureService } from '../../services/sheets-ui-feature.service';

interface IOverlayCellBox {
  key: string;
  row: number;
  col: number;
  left: number;
  top: number;
  width: number;
  height: number;
  rawValue: unknown;
  meta: ISheetCellYudaoMeta;
  condVisual?: IConditionalFormatEvalResult;
}

const QrCellImage: React.FC<{
  text: string;
  size: number;
  errorLevel?: ISheetCellYudaoMeta['qrErrorLevel'];
  color?: string;
  bgColor?: string;
  logoDataUrl?: string;
  logoSizeRatio?: number;
}> = ({ text, size, errorLevel = 'M', color, bgColor, logoDataUrl, logoSizeRatio }) => {
  const src = useMemo(
    () =>
      renderQrCodeDataUri(text || 'EMPTY', {
        size: Math.max(48, Math.round(size * 2)),
        errorLevel,
        color: color || '#1B1C1F',
        bgColor: bgColor || '#FFFFFF',
        margin: 1,
        logoDataUrl,
        logoSizeRatio,
      }),
    [text, size, errorLevel, color, bgColor, logoDataUrl, logoSizeRatio]
  );
  return (
    <img
      src={src}
      alt={text}
      style={{ width: size, height: size, objectFit: 'contain', display: 'block' }}
    />
  );
};

const BarcodeCellSvg: React.FC<{
  text: string;
  height: number;
  format?: ISheetCellYudaoMeta['barcodeFormat'];
  showText?: boolean;
  color?: string;
  bgColor?: string;
}> = ({ text, height, format = 'CODE128', showText, color, bgColor }) => {
  const uri = useMemo(
    () =>
      renderIndustrialBarcodeDataUri(text || '00', format, {
        height: Math.max(16, Math.round(height - 4)),
        showText: showText ?? false,
        color: color || '#1B1C1F',
        bgColor: bgColor || 'transparent',
      }),
    [text, height, format, showText, color, bgColor]
  );
  return (
    <img
      src={uri}
      alt={text}
      style={{
        maxWidth: '94%',
        maxHeight: '90%',
        objectFit: 'contain',
        display: 'block',
      }}
    />
  );
};

interface IChartItemClickPayload {
  category: string;
  value: number;
  seriesName: string;
  index: number;
}

const UNIVER_CHART_PALETTE = [
  '#2C53F1',
  '#466AF7',
  '#7690FA',
  '#A5B6FC',
  '#64748B',
  '#94A3B8',
];

const LEGACY_INLINE_CHART_TYPES = new Set<string>([
  'bar',
  'stackedBar',
  'horizontalBar',
  'line',
  'area',
  'dualAxis',
  'pie',
  'doughnut',
  'rose',
  'funnel',
  'radar',
  'gauge',
  'histogram',
  'boxplot',
  'pareto',
  'treemap',
  'sankey',
  'heatmap',
]);

const BuiltinSvgChart: React.FC<{
  chart: ISheetFloatingChart;
  data: ISheetResolvedChartData;
  onSelectItem?: (item: IChartItemClickPayload) => void;
}> = ({ chart, data, onSelectItem }) => {
  const palette = chart.palette ?? UNIVER_CHART_PALETTE;
  const primaryColor = chart.palette?.[0] ?? '#2C53F1';
  const activePrimaryColor = '#143EE3';
  const secondarySeriesColor = chart.palette?.[1] ?? '#64748B';
  const primarySeries = data.series[0];
  const vals = primarySeries?.values ?? [];
  const primaryName = primarySeries?.name ?? '系列1';
  const cats = data.categories;
  const maxVal = Math.max(1, ...vals.map((v) => Math.abs(v)));
  const cType = chart.chartType;

  const fireSelect = (index: number, value: number, seriesName = primaryName) => {
    onSelectItem?.({
      category: cats[index] ?? `项${index + 1}`,
      value,
      seriesName,
      index,
    });
  };

  const hasWave2Config =
    (Boolean(chart.trendline) && chart.trendline !== 'none') ||
    Boolean(
      chart.errorBars &&
        (Array.isArray(chart.errorBars)
          ? chart.errorBars.length > 0
          : Boolean(chart.errorBars.type))
    ) ||
    Boolean(chart.secondarySeriesIndices && chart.secondarySeriesIndices.length > 0) ||
    Boolean(chart.comboLineSeriesIndices && chart.comboLineSeriesIndices.length > 0) ||
    Boolean(chart.showDataLabels) ||
    cType === 'combo' ||
    cType === 'bubble' ||
    cType === 'scatter' ||
    cType === 'radar' ||
    (chart.valueAxisScale ?? chart.yAxisScale) === 'log' ||
    Boolean(chart.multiLevelCategories ?? chart.multiLevelCategoryAxis) ||
    Boolean(chart.threeD) ||
    chart.radarShape === 'circle' ||
    chart.radarFill !== undefined ||
    Boolean(chart.smooth) ||
    cType === 'lineSmooth' ||
    cType === 'lineStackedSmooth' ||
    cType === 'linePercentStackedSmooth' ||
    chart.showLegend !== undefined ||
    Boolean(chart.legendPosition) ||
    Boolean(chart.seriesOrientation) ||
    Boolean(chart.series && chart.series.length > 0);

  if (!LEGACY_INLINE_CHART_TYPES.has(cType) || hasWave2Config) {
    const svgHtml = renderSheetChartSvg(chart, data).replace(
      '<svg ',
      '<svg style="width:100%;height:100%;display:block;" '
    );
    return (
      <div
        style={{ width: '100%', height: '100%', cursor: 'pointer' }}
        onClick={(e) => {
          const target = e.target as Element | null;
          const catNode = target?.closest?.('[data-category]');
          const idxNode = target?.closest?.('[data-series-index]');
          const catAttr = catNode?.getAttribute('data-category');
          const rawIdx = Number(idxNode?.getAttribute('data-series-index') ?? 0);
          const safeIdx = Number.isFinite(rawIdx) && rawIdx >= 0 ? rawIdx : 0;
          const catIdx =
            catAttr && cats.indexOf(catAttr) >= 0
              ? cats.indexOf(catAttr)
              : Math.min(safeIdx, Math.max(0, (cats.length || vals.length) - 1));
          const v = vals[catIdx] ?? vals[0] ?? 0;
          fireSelect(catIdx, v, primaryName);
        }}
        dangerouslySetInnerHTML={{ __html: svgHtml }}
      />
    );
  }

  if (cType === 'pie' || cType === 'doughnut' || cType === 'rose') {
    const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    let accAngle = -Math.PI / 2;
    const cx = 75;
    const cy = 68;
    const maxR = 48;
    const count = Math.max(1, vals.length);
    const slices = vals.map((v, i) => {
      const posV = Math.max(0, v);
      const start = cType === 'rose' ? -Math.PI / 2 + (i / count) * Math.PI * 2 : accAngle;
      const sweep = cType === 'rose' ? (1 / count) * Math.PI * 2 : (posV / total) * Math.PI * 2;
      const end = start + sweep;
      accAngle = end;
      const r = cType === 'rose' ? 12 + (posV / maxVal) * (maxR - 12) : maxR;
      const x1 = cx + r * Math.cos(start);
      const y1 = cy + r * Math.sin(start);
      const x2 = cx + r * Math.cos(end);
      const y2 = cy + r * Math.sin(end);
      const largeArc = sweep > Math.PI ? 1 : 0;
      const d =
        sweep >= Math.PI * 1.998
          ? `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
          : `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r.toFixed(1)} ${r.toFixed(1)} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
      return (
        <path
          key={i}
          d={d}
          fill={palette[i % palette.length]}
          stroke="#FFFFFF"
          strokeWidth={1.2}
          style={{ cursor: 'pointer' }}
          onClick={() => fireSelect(i, v)}
        />
      );
    });

    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        {slices}
        {cType === 'doughnut' && <circle cx={cx} cy={cy} r={24} fill="#FFFFFF" />}
        {cats.slice(0, 5).map((c, i) => (
          <g
            key={i}
            transform={`translate(142, ${22 + i * 22})`}
            style={{ cursor: 'pointer' }}
            onClick={() => fireSelect(i, vals[i] ?? 0)}
          >
            <rect width={10} height={10} rx={2} fill={palette[i % palette.length]} />
            <text x={15} y={9} fontSize={10} fill="#31363F">
              {c.slice(0, 8)} ({vals[i] ?? 0})
            </text>
          </g>
        ))}
      </svg>
    );
  }

  if (cType === 'gauge') {
    const first = vals[0] ?? 0;
    const sum = vals.reduce((a, b) => a + b, 0);
    const pct = Math.min(1, Math.max(0, sum > 0 ? first / sum : 0.72));
    const endAngle = Math.PI + pct * Math.PI;
    const x2 = 130 + 54 * Math.cos(endAngle);
    const y2 = 104 + 54 * Math.sin(endAngle);
    const nx = 130 + 40 * Math.cos(endAngle);
    const ny = 104 + 40 * Math.sin(endAngle);
    return (
      <svg
        viewBox="0 0 260 136"
        style={{ width: '100%', height: '100%', display: 'block', cursor: 'pointer' }}
        onClick={() => fireSelect(0, first)}
      >
        <path d="M 76 104 A 54 54 0 0 1 184 104" fill="none" stroke="#EEEFF1" strokeWidth={14} strokeLinecap="round" />
        <path
          d={`M 76 104 A 54 54 0 0 1 ${x2.toFixed(1)} ${y2.toFixed(1)}`}
          fill="none"
          stroke={primaryColor}
          strokeWidth={14}
          strokeLinecap="round"
        />
        <line x1={130} y1={104} x2={nx} y2={ny} stroke="#1B1C1F" strokeWidth={2} />
        <circle cx={130} cy={104} r={3.5} fill="#1B1C1F" />
        <text x={130} y={92} textAnchor="middle" fontSize={16} fontWeight={700} fill="#1B1C1F">
          {Math.round(pct * 100)}%
        </text>
        <text x={130} y={120} textAnchor="middle" fontSize={10} fill="#7D8698">
          总计: {Math.round(sum * 100) / 100}
        </text>
      </svg>
    );
  }

  if (cType === 'funnel') {
    const count = Math.max(1, vals.length);
    const stageH = Math.min(24, 108 / count);
    const centerX = 108;
    const maxHalfW = 76;
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        {vals.map((v, i) => {
          const curRatio = Math.max(0.14, Math.max(0, v) / maxVal);
          const nextVal = i + 1 < vals.length ? vals[i + 1] : v * 0.65;
          const nextRatio = Math.max(0.1, Math.max(0, nextVal) / maxVal);
          const topY = 12 + i * (stageH + 2);
          const botY = topY + stageH;
          const w1 = curRatio * maxHalfW;
          const w2 = nextRatio * maxHalfW;
          const pts = `${(centerX - w1).toFixed(1)},${topY.toFixed(1)} ${(centerX + w1).toFixed(1)},${topY.toFixed(1)} ${(centerX + w2).toFixed(1)},${botY.toFixed(1)} ${(centerX - w2).toFixed(1)},${botY.toFixed(1)}`;
          return (
            <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(i, v)}>
              <polygon points={pts} fill={palette[i % palette.length]} />
              <text x={192} y={topY + stageH * 0.68} fontSize={9} fill="#31363F">
                {(cats[i] ?? '').slice(0, 6)}: {Math.round(v * 10) / 10}
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (cType === 'horizontalBar') {
    const count = Math.max(1, vals.length);
    const slotH = Math.min(24, 108 / count);
    const barH = Math.max(6, slotH * 0.62);
    const ox = 58;
    const plotW = 172;
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <line x1={ox} y1={10} x2={ox} y2={124} stroke="#E3E5EA" />
        {vals.map((v, i) => {
          const bw = Math.max(2, (Math.max(0, v) / maxVal) * plotW);
          const by = 14 + i * slotH + (slotH - barH) / 2;
          const isSelected =
            chart.activeFilterCategory !== undefined && chart.activeFilterCategory === cats[i];
          return (
            <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(i, v)}>
              <text x={ox - 4} y={by + barH * 0.78} textAnchor="end" fontSize={9} fill="#4E5565">
                {(cats[i] ?? '').slice(0, 6)}
              </text>
              <rect
                x={ox}
                y={by}
                width={bw}
                height={barH}
                rx={2}
                fill={isSelected ? activePrimaryColor : primaryColor}
              />
              <text x={ox + bw + 4} y={by + barH * 0.78} fontSize={8.5} fill="#31363F">
                {Math.round(v * 10) / 10}
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (cType === 'line' || cType === 'area') {
    const plotW = 216;
    const plotH = 88;
    const ox = 30;
    const oy = 16;
    const pts = vals.map((v, i) => {
      const x = vals.length <= 1 ? ox + plotW / 2 : ox + (i / (vals.length - 1)) * plotW;
      const y = oy + plotH - (Math.max(0, v) / maxVal) * plotH;
      return { x, y, v };
    });
    const poly = pts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
    const areaPath =
      pts.length > 0
        ? `M ${pts[0].x.toFixed(1)} ${oy + plotH} L ${pts.map((p) => `${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' L ')} L ${pts[pts.length - 1].x.toFixed(1)} ${oy + plotH} Z`
        : '';

    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#E3E5EA" />
        {cType === 'area' && areaPath && <path d={areaPath} fill="rgba(44, 83, 241, 0.12)" />}
        {poly && <polyline fill="none" stroke={primaryColor} strokeWidth={2} points={poly} />}
        {pts.map((p, i) => (
          <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(i, p.v)}>
            <circle cx={p.x} cy={p.y} r={3.2} fill={primaryColor} />
            <text x={p.x} y={oy + plotH + 14} textAnchor="middle" fontSize={9} fill="#7D8698">
              {(cats[i] ?? '').slice(0, 5)}
            </text>
          </g>
        ))}
      </svg>
    );
  }

  if (cType === 'stackedBar') {
    const plotW = 220;
    const plotH = 88;
    const ox = 26;
    const oy = 18;
    const count = Math.max(1, cats.length || vals.length);
    const slotW = plotW / count;
    const barW = Math.min(28, Math.max(8, slotW * 0.56));
    const totalsPerCat = Array.from({ length: count }, (_, i) =>
      data.series.reduce((s, ser) => s + Math.max(0, ser.values[i] ?? 0), 0)
    );
    const maxStack = Math.max(1, ...totalsPerCat);
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#E3E5EA" />
        {Array.from({ length: count }, (_, i) => {
          let curBottom = oy + plotH;
          const bx = ox + i * slotW + (slotW - barW) / 2;
          return (
            <g key={i}>
              {data.series.map((ser, sIdx) => {
                const sv = Math.max(0, ser.values[i] ?? 0);
                const sh = (sv / maxStack) * plotH;
                curBottom -= sh;
                return (
                  <rect
                    key={sIdx}
                    x={bx}
                    y={curBottom}
                    width={barW}
                    height={Math.max(1, sh)}
                    fill={palette[sIdx % palette.length]}
                    style={{ cursor: 'pointer' }}
                    onClick={() => fireSelect(i, sv, ser.name)}
                  />
                );
              })}
              <text x={bx + barW / 2} y={oy + plotH + 14} textAnchor="middle" fontSize={9} fill="#7D8698">
                {(cats[i] ?? '').slice(0, 5)}
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (cType === 'dualAxis') {
    const plotW = 212;
    const plotH = 88;
    const ox = 24;
    const oy = 18;
    const count = Math.max(1, vals.length);
    const slotW = plotW / count;
    const barW = Math.min(24, Math.max(8, slotW * 0.5));
    const secSeries = data.series[1] ?? primarySeries;
    const secVals = secSeries?.values ?? vals;
    const maxSec = Math.max(1, ...secVals.map((v) => Math.abs(v)));
    const linePts = secVals
      .map((v, i) => `${(ox + i * slotW + slotW / 2).toFixed(1)},${(oy + plotH - (Math.max(0, v) / maxSec) * plotH).toFixed(1)}`)
      .join(' ');

    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#E3E5EA" />
        {vals.map((v, i) => {
          const bh = Math.max(2, (Math.max(0, v) / maxVal) * plotH);
          const bx = ox + i * slotW + (slotW - barW) / 2;
          const by = oy + plotH - bh;
          return (
            <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(i, v)}>
              <rect x={bx} y={by} width={barW} height={bh} rx={2} fill={primaryColor} />
              <text x={bx + barW / 2} y={oy + plotH + 14} textAnchor="middle" fontSize={9} fill="#7D8698">
                {(cats[i] ?? '').slice(0, 5)}
              </text>
            </g>
          );
        })}
        {linePts && <polyline fill="none" stroke={secondarySeriesColor} strokeWidth={1.8} points={linePts} />}
        {secVals.map((v, i) => {
          const lx = ox + i * slotW + slotW / 2;
          const ly = oy + plotH - (Math.max(0, v) / maxSec) * plotH;
          return (
            <circle
              key={i}
              cx={lx}
              cy={ly}
              r={3}
              fill={secondarySeriesColor}
              style={{ cursor: 'pointer' }}
              onClick={() => fireSelect(i, v, secSeries?.name)}
            />
          );
        })}
      </svg>
    );
  }

  if (cType === 'histogram') {
    const plotW = 216;
    const plotH = 88;
    const ox = 26;
    const oy = 18;
    const rawNums = vals.length > 0 ? vals : [0];
    const minN = Math.min(...rawNums);
    const maxN = Math.max(...rawNums);
    const binCount = Math.max(3, Math.min(7, Math.ceil(Math.sqrt(rawNums.length)) || 3));
    const span = maxN - minN || 1;
    const step = span / binCount;
    const counts = new Array<number>(binCount).fill(0);
    for (const v of rawNums) {
      let idx = Math.floor((v - minN) / step);
      if (idx >= binCount) idx = binCount - 1;
      if (idx < 0) idx = 0;
      counts[idx]++;
    }
    const maxFreq = Math.max(1, ...counts);
    const bw = plotW / binCount;
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#E3E5EA" />
        {counts.map((freq, i) => {
          const bh = Math.max(2, (freq / maxFreq) * plotH);
          const bx = ox + i * bw;
          const by = oy + plotH - bh;
          const lowLbl = Math.round((minN + i * step) * 10) / 10;
          const highLbl = Math.round((minN + (i + 1) * step) * 10) / 10;
          return (
            <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(i, freq)}>
              <rect
                x={bx}
                y={by}
                width={Math.max(2, bw - 1)}
                height={bh}
                fill={primaryColor}
                stroke="#FFFFFF"
                strokeWidth={1}
              />
              <text x={bx + bw / 2} y={Math.max(11, by - 3)} textAnchor="middle" fontSize={8} fill="#31363F">
                {freq}
              </text>
              <text x={bx + bw / 2} y={oy + plotH + 13} textAnchor="middle" fontSize={7.5} fill="#7D8698">
                {lowLbl}-{highLbl}
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (cType === 'boxplot') {
    const plotW = 212;
    const plotH = 88;
    const ox = 28;
    const oy = 16;
    const seriesList = data.series.length > 0 ? data.series : [{ name: '样本', values: [0] }];
    const allNums = seriesList.flatMap((s) => (s.values.length > 0 ? s.values : [0]));
    const gMin = Math.min(...allNums);
    const gMax = Math.max(...allNums);
    const gSpan = gMax - gMin || 1;
    const toY = (v: number) => oy + plotH - ((v - gMin) / gSpan) * plotH;
    const quantile = (sorted: number[], q: number) => {
      if (sorted.length === 0) return 0;
      const pos = (sorted.length - 1) * q;
      const base = Math.floor(pos);
      const rest = pos - base;
      const next = sorted[base + 1] ?? sorted[base];
      return sorted[base] + rest * (next - sorted[base]);
    };
    const slotW = plotW / seriesList.length;
    const boxW = Math.min(34, Math.max(12, slotW * 0.45));
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#E3E5EA" />
        {seriesList.map((ser, idx) => {
          const sorted = [...(ser.values.length > 0 ? ser.values : [0])].sort((a, b) => a - b);
          const sMin = sorted[0];
          const q1 = quantile(sorted, 0.25);
          const med = quantile(sorted, 0.5);
          const q3 = quantile(sorted, 0.75);
          const sMax = sorted[sorted.length - 1];
          const cx = ox + idx * slotW + slotW / 2;
          const yMin = toY(sMin);
          const yQ1 = toY(q1);
          const yMed = toY(med);
          const yQ3 = toY(q3);
          const yMax = toY(sMax);
          const boxTop = Math.min(yQ1, yQ3);
          const boxH = Math.max(2, Math.abs(yQ1 - yQ3));
          return (
            <g key={idx} style={{ cursor: 'pointer' }} onClick={() => fireSelect(idx, med, ser.name)}>
              <line x1={cx} y1={yMax} x2={cx} y2={yMin} stroke="#4E5565" strokeWidth={1.2} />
              <line x1={cx - boxW * 0.35} y1={yMax} x2={cx + boxW * 0.35} y2={yMax} stroke="#4E5565" strokeWidth={1.2} />
              <line x1={cx - boxW * 0.35} y1={yMin} x2={cx + boxW * 0.35} y2={yMin} stroke="#4E5565" strokeWidth={1.2} />
              <rect
                x={cx - boxW / 2}
                y={boxTop}
                width={boxW}
                height={boxH}
                rx={2}
                fill="#F3F5FF"
                stroke="#2C53F1"
                strokeWidth={1.4}
              />
              <line x1={cx - boxW / 2} y1={yMed} x2={cx + boxW / 2} y2={yMed} stroke="#1B1C1F" strokeWidth={2} />
              <text x={cx} y={oy + plotH + 14} textAnchor="middle" fontSize={8.5} fill="#4E5565">
                {ser.name.slice(0, 6)}
              </text>
            </g>
          );
        })}
      </svg>
    );
  }

  if (cType === 'pareto') {
    const plotW = 204;
    const plotH = 86;
    const ox = 24;
    const oy = 18;
    const items = vals
      .map((v, i) => ({ cat: cats[i] ?? `项${i + 1}`, val: Math.max(0, v), origIdx: i }))
      .sort((a, b) => b.val - a.val);
    const safeItems = items.length > 0 ? items : [{ cat: '项1', val: 1, origIdx: 0 }];
    const total = safeItems.reduce((acc, it) => acc + it.val, 0) || 1;
    const pMax = Math.max(1, safeItems[0].val);
    const slotW = plotW / safeItems.length;
    const barW = Math.min(26, Math.max(8, slotW * 0.56));
    let cum = 0;
    const pts = safeItems.map((it, i) => {
      cum += it.val;
      const pct = cum / total;
      const lx = ox + i * slotW + slotW / 2;
      const ly = oy + plotH - pct * plotH;
      return { ...it, i, pct, lx, ly };
    });
    const polyPts = pts.map((p) => `${p.lx.toFixed(1)},${p.ly.toFixed(1)}`).join(' ');
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#E3E5EA" />
        <line x1={ox} y1={oy + plotH * 0.2} x2={ox + plotW} y2={oy + plotH * 0.2} stroke="#D2DAFA" strokeDasharray="3 2" />
        {pts.map((p) => {
          const bh = Math.max(2, (p.val / pMax) * plotH);
          const bx = ox + p.i * slotW + (slotW - barW) / 2;
          const by = oy + plotH - bh;
          return (
            <g key={p.i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(p.origIdx, p.val)}>
              <rect x={bx} y={by} width={barW} height={bh} rx={2} fill={primaryColor} />
              <text x={p.lx} y={oy + plotH + 14} textAnchor="middle" fontSize={8} fill="#7D8698">
                {p.cat.slice(0, 5)}
              </text>
            </g>
          );
        })}
        {polyPts && <polyline fill="none" stroke="#31363F" strokeWidth={1.8} points={polyPts} />}
        {pts.map((p) => (
          <g key={`d_${p.i}`}>
            <circle cx={p.lx} cy={p.ly} r={2.8} fill="#31363F" />
            <text x={p.lx} y={Math.max(10, p.ly - 4)} textAnchor="middle" fontSize={7.5} fill="#31363F">
              {Math.round(p.pct * 100)}%
            </text>
          </g>
        ))}
      </svg>
    );
  }

  if (cType === 'treemap') {
    const slatePalette = ['#2C53F1', '#4E5565', '#7D8698', '#31363F', '#D2DAFA'];
    const items = vals
      .map((v, i) => ({ cat: cats[i] ?? `项${i + 1}`, val: Math.max(0.01, v), idx: i }))
      .sort((a, b) => b.val - a.val);
    const safeItems = items.length > 0 ? items : [{ cat: '项1', val: 1, idx: 0 }];
    const rects: Array<{ x: number; y: number; w: number; h: number; cat: string; val: number; idx: number }> = [];
    const layoutSlice = (
      list: typeof safeItems,
      x: number,
      y: number,
      w: number,
      h: number,
      horizontal: boolean
    ) => {
      if (list.length === 0) return;
      if (list.length === 1) {
        rects.push({ x, y, w, h, ...list[0] });
        return;
      }
      const sum = list.reduce((s, it) => s + it.val, 0) || 1;
      let halfAcc = 0;
      let splitIdx = 1;
      for (let i = 0; i < list.length - 1; i++) {
        halfAcc += list[i].val;
        splitIdx = i + 1;
        if (halfAcc >= sum * 0.5) break;
      }
      const leftList = list.slice(0, splitIdx);
      const rightList = list.slice(splitIdx);
      const ratio = leftList.reduce((s, it) => s + it.val, 0) / sum;
      if (horizontal) {
        const w1 = w * ratio;
        layoutSlice(leftList, x, y, w1, h, false);
        layoutSlice(rightList, x + w1, y, w - w1, h, false);
      } else {
        const h1 = h * ratio;
        layoutSlice(leftList, x, y, w, h1, true);
        layoutSlice(rightList, x, y + h1, w, h - h1, true);
      }
    };
    layoutSlice(safeItems, 10, 8, 240, 118, true);
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        {rects.map((r, i) => {
          const fill = slatePalette[i % slatePalette.length];
          const isLightTile = fill === '#D2DAFA';
          return (
            <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(r.idx, vals[r.idx] ?? r.val)}>
              <rect
                x={r.x}
                y={r.y}
                width={Math.max(2, r.w - 1.5)}
                height={Math.max(2, r.h - 1.5)}
                rx={3}
                fill={fill}
                stroke="#FFFFFF"
                strokeWidth={1.2}
              />
              {r.w > 28 && r.h > 18 && (
                <text
                  x={r.x + 5}
                  y={r.y + 13}
                  fontSize={8.5}
                  fontWeight={600}
                  fill={isLightTile ? '#1B1C1F' : '#FFFFFF'}
                >
                  {r.cat.slice(0, 6)}
                </text>
              )}
              {r.w > 34 && r.h > 30 && (
                <text x={r.x + 5} y={r.y + 24} fontSize={8} fill={isLightTile ? '#31363F' : '#F3F5FF'}>
                  {Math.round(vals[r.idx] ?? r.val)}
                </text>
              )}
            </g>
          );
        })}
      </svg>
    );
  }

  if (cType === 'sankey') {
    const items = vals.map((v, i) => ({
      cat: cats[i] ?? `源${i + 1}`,
      val: Math.max(1, Math.abs(v)),
      idx: i,
    }));
    const safeItems = items.length > 0 ? items : [{ cat: '源1', val: 10, idx: 0 }];
    const total = safeItems.reduce((s, it) => s + it.val, 0) || 1;
    const availH = 104;
    const leftX = 38;
    const rightX = 206;
    const nodeW = 12;
    let curLeftY = 14;
    let curRightY = 18;
    const totalBandH = Math.max(20, availH - (safeItems.length - 1) * 4);
    const rendered = safeItems.map((it) => {
      const h = Math.max(6, (it.val / total) * totalBandH);
      const ly = curLeftY;
      const ry = curRightY;
      curLeftY += h + 4;
      curRightY += h;
      return { ...it, h, ly, ry };
    });
    const rightNodeH = Math.max(16, curRightY - 18);
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        {rendered.map((it) => {
          const x1 = leftX + nodeW;
          const y1 = it.ly + it.h / 2;
          const x2 = rightX;
          const y2 = it.ry + it.h / 2;
          const cx1 = x1 + (x2 - x1) * 0.45;
          const cx2 = x1 + (x2 - x1) * 0.55;
          return (
            <g key={it.idx} style={{ cursor: 'pointer' }} onClick={() => fireSelect(it.idx, vals[it.idx] ?? it.val)}>
              <path
                d={`M ${x1} ${y1.toFixed(1)} C ${cx1.toFixed(1)} ${y1.toFixed(1)}, ${cx2.toFixed(1)} ${y2.toFixed(1)}, ${x2} ${y2.toFixed(1)}`}
                fill="none"
                stroke="#D2DAFA"
                strokeWidth={Math.max(2, it.h - 1)}
              />
              <rect x={leftX} y={it.ly} width={nodeW} height={it.h} rx={2} fill="#2C53F1" />
              <text x={leftX - 4} y={it.ly + it.h / 2 + 3} textAnchor="end" fontSize={8} fill="#31363F">
                {it.cat.slice(0, 5)}
              </text>
            </g>
          );
        })}
        <rect x={rightX} y={18} width={nodeW} height={rightNodeH} rx={2} fill="#4E5565" />
        <text x={rightX + nodeW + 4} y={18 + rightNodeH / 2 + 3} fontSize={8.5} fontWeight={600} fill="#1B1C1F">
          {primaryName.slice(0, 5)}
        </text>
      </svg>
    );
  }

  if (cType === 'heatmap') {
    const heatRamp = ['#F3F5FF', '#D2DAFA', '#7D8698', '#4E5565', '#2C53F1'];
    const seriesList = data.series.length > 0 ? data.series : [{ name: '系列1', values: [0] }];
    const rowCount = seriesList.length;
    const colCount = Math.max(1, cats.length || vals.length);
    const allV = seriesList.flatMap((s) => s.values);
    const minH = allV.length > 0 ? Math.min(...allV) : 0;
    const maxH = allV.length > 0 ? Math.max(...allV) : 1;
    const spanH = maxH - minH || 1;
    const ox = 46;
    const oy = 14;
    const cellW = Math.min(44, 196 / colCount);
    const cellH = Math.min(28, 92 / rowCount);
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        {seriesList.map((ser, rIdx) => {
          const y = oy + rIdx * cellH;
          return (
            <g key={rIdx}>
              <text x={ox - 4} y={y + cellH / 2 + 3} textAnchor="end" fontSize={8} fill="#4E5565">
                {ser.name.slice(0, 5)}
              </text>
              {Array.from({ length: colCount }, (_, cIdx) => {
                const v = ser.values[cIdx] ?? 0;
                const norm = Math.min(1, Math.max(0, (v - minH) / spanH));
                const rampIdx = Math.min(heatRamp.length - 1, Math.floor(norm * heatRamp.length));
                const fill = heatRamp[rampIdx];
                const textFill = rampIdx >= 2 ? '#FFFFFF' : '#1B1C1F';
                const x = ox + cIdx * cellW;
                return (
                  <g
                    key={cIdx}
                    style={{ cursor: 'pointer' }}
                    onClick={() => fireSelect(cIdx, v, ser.name)}
                  >
                    <rect
                      x={x}
                      y={y}
                      width={Math.max(4, cellW - 2)}
                      height={Math.max(4, cellH - 2)}
                      rx={2}
                      fill={fill}
                    />
                    <text
                      x={x + (cellW - 2) / 2}
                      y={y + (cellH - 2) / 2 + 3}
                      textAnchor="middle"
                      fontSize={8}
                      fill={textFill}
                    >
                      {Math.round(v * 10) / 10}
                    </text>
                  </g>
                );
              })}
            </g>
          );
        })}
        {Array.from({ length: colCount }, (_, cIdx) => (
          <text
            key={cIdx}
            x={ox + cIdx * cellW + (cellW - 2) / 2}
            y={oy + rowCount * cellH + 12}
            textAnchor="middle"
            fontSize={8}
            fill="#7D8698"
          >
            {(cats[cIdx] ?? `C${cIdx + 1}`).slice(0, 5)}
          </text>
        ))}
      </svg>
    );
  }

  // Default Bar
  const plotW = 220;
  const plotH = 88;
  const ox = 26;
  const oy = 18;
  const count = Math.max(1, vals.length);
  const slotW = plotW / count;
  const barW = Math.min(28, Math.max(8, slotW * 0.56));

  return (
    <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
      <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#E3E5EA" />
      {vals.map((v, i) => {
        const bh = Math.max(2, (Math.max(0, v) / maxVal) * plotH);
        const bx = ox + i * slotW + (slotW - barW) / 2;
        const by = oy + plotH - bh;
        const isSelected =
          chart.activeFilterCategory !== undefined && chart.activeFilterCategory === cats[i];
        return (
          <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(i, v)}>
            <rect
              x={bx}
              y={by}
              width={barW}
              height={bh}
              rx={2}
              fill={isSelected ? activePrimaryColor : primaryColor}
            />
            <text x={bx + barW / 2} y={Math.max(11, by - 3)} textAnchor="middle" fontSize={8.5} fill="#31363F">
              {Math.round(v * 10) / 10}
            </text>
            <text x={bx + barW / 2} y={oy + plotH + 14} textAnchor="middle" fontSize={9} fill="#7D8698">
              {(cats[i] ?? '').slice(0, 5)}
            </text>
          </g>
        );
      })}
    </svg>
  );
};

interface IPivotChartFieldBadgeItem {
  id: string;
  area: 'row' | 'column' | 'value' | 'filter';
  label: string;
}

function resolveOverlayPivotConfigForChart(
  chart: ISheetFloatingChart,
  pivots: ISheetPivotConfig[] | undefined,
  pivotSources: Record<string, { sourceSheetId: string; config: ISheetPivotConfig }> | undefined
): ISheetPivotConfig | undefined {
  if (!chart.pivotId) return undefined;
  const spec = (chart.proSpec as Record<string, any> | undefined) ?? {};
  const targetPid = (spec.pivotTableId as string | undefined) || chart.pivotId;
  const fromList = (pivots ?? []).find(
    (p) => p.id === targetPid || p.id === chart.pivotId || p.targetSheetId === targetPid
  );
  if (fromList) return fromList;
  const fromSource = pivotSources?.[targetPid] ?? pivotSources?.[chart.pivotId];
  if (fromSource) {
    return {
      ...fromSource.config,
      id: fromSource.config.id || targetPid,
      sourceSheetId: fromSource.config.sourceSheetId || fromSource.sourceSheetId,
      targetSheetId: fromSource.config.targetSheetId || targetPid,
    };
  }
  return undefined;
}

function extractPivotChartFieldBadges(
  workbook: Workbook,
  fallbackSheetId: string,
  pivCfg: ISheetPivotConfig | undefined
): IPivotChartFieldBadgeItem[] {
  if (!pivCfg) return [];
  const rawRange = (pivCfg.sourceRange || 'A1:G10').trim();
  const bangIdx = rawRange.indexOf('!');
  const sheetName = bangIdx >= 0 ? rawRange.slice(0, bangIdx).replace(/^'|'$/g, '') : undefined;
  const rangePart = bangIdx >= 0 ? rawRange.slice(bangIdx + 1) : rawRange;
  const srcSheet =
    (pivCfg.sourceSheetId ? workbook.getSheetBySheetId(pivCfg.sourceSheetId) : null) ??
    (sheetName ? workbook.getSheetBySheetName(sheetName) : null) ??
    workbook.getSheetBySheetId(fallbackSheetId) ??
    workbook.getActiveSheet();
  const parsed = parseA1Range(rangePart);
  const headerRow = parsed?.startRow ?? 0;
  const cellData = srcSheet?.getConfig().cellData ?? {};
  const renames =
    ((pivCfg.proFieldSettings as Record<string, any> | undefined)?.__renames as
      | Record<string, string>
      | undefined) ?? {};

  const resolveFieldLabel = (rawSpec: string | number): { id: string; label: string } => {
    const id = typeof rawSpec === 'number' ? `src_field_${rawSpec}` : String(rawSpec);
    if (renames[id]) return { id, label: renames[id] };
    const m = /^src_field_(\d+)$/i.exec(id);
    const colIdx =
      typeof rawSpec === 'number'
        ? rawSpec
        : m
          ? Number.parseInt(m[1], 10)
          : undefined;
    if (colIdx !== undefined) {
      const hdr = cellData[headerRow]?.[colIdx]?.v;
      if (hdr !== undefined && hdr !== null && String(hdr).trim() !== '') {
        return { id, label: String(hdr).trim() };
      }
      return { id, label: colIndexToLetter(colIdx) };
    }
    return { id, label: id };
  };

  const badges: IPivotChartFieldBadgeItem[] = [];
  const rows =
    pivCfg.rowFields && pivCfg.rowFields.length > 0
      ? pivCfg.rowFields
      : (pivCfg.rowDimCols ?? []);
  for (const rf of rows) {
    const resolved = resolveFieldLabel(rf);
    badges.push({ id: resolved.id, area: 'row', label: resolved.label });
  }
  const cols =
    pivCfg.columnFields && pivCfg.columnFields.length > 0
      ? pivCfg.columnFields
      : (pivCfg.colDimCols ?? []);
  for (const cf of cols) {
    const resolved = resolveFieldLabel(cf);
    badges.push({ id: resolved.id, area: 'column', label: resolved.label });
  }
  const vals =
    pivCfg.valueFields && pivCfg.valueFields.length > 0
      ? pivCfg.valueFields
      : pivCfg.valueCol !== undefined
        ? [{ colIndex: pivCfg.valueCol, field: pivCfg.valueCol, aggFunc: pivCfg.aggFunc ?? 'SUM' }]
        : [];
  vals.forEach((vf, idx) => {
    const base = vf.field ?? vf.colIndex ?? idx;
    const resolved = resolveFieldLabel(base);
    badges.push({
      id: typeof base === 'number' ? `val_field_${base}` : `val_${base}`,
      area: 'value',
      label: vf.name || `${vf.aggFunc ?? 'SUM'}(${resolved.label})`,
    });
  });
  for (const ff of pivCfg.filterFields ?? []) {
    const raw = typeof ff === 'object' && ff ? (ff.field ?? ff.colIndex ?? '') : ff;
    const resolved = resolveFieldLabel(raw);
    badges.push({ id: resolved.id, area: 'filter', label: resolved.label });
  }
  return badges;
}

function computeOverlayPivotResolvedData(
  workbook: Workbook,
  fallbackSheetId: string,
  pivCfg: ISheetPivotConfig
): ISheetResolvedChartData {
  const rawRange = (pivCfg.sourceRange || 'A1:G10').trim();
  const bangIdx = rawRange.indexOf('!');
  const sheetName = bangIdx >= 0 ? rawRange.slice(0, bangIdx).replace(/^'|'$/g, '') : undefined;
  const rangePart = bangIdx >= 0 ? rawRange.slice(bangIdx + 1) : rawRange;
  const srcSheet =
    (pivCfg.sourceSheetId ? workbook.getSheetBySheetId(pivCfg.sourceSheetId) : null) ??
    (sheetName ? workbook.getSheetBySheetName(sheetName) : null) ??
    workbook.getSheetBySheetId(fallbackSheetId) ??
    workbook.getActiveSheet();
  const parsed = parseA1Range(rangePart);
  if (!srcSheet || !parsed) {
    return { categories: [], series: [] };
  }
  const srcCells = srcSheet.getConfig().cellData ?? {};
  const resolveColIdx = (spec: string | number | undefined): number => {
    if (typeof spec === 'number') return spec;
    if (typeof spec === 'string') {
      const m = /^src_field_(\d+)$/i.exec(spec);
      if (m) return Number.parseInt(m[1], 10);
      for (let c = parsed.startColumn; c <= parsed.endColumn; c++) {
        const hdr = String(srcCells[parsed.startRow]?.[c]?.v ?? '').trim();
        if (hdr.toLowerCase() === spec.toLowerCase()) return c;
      }
    }
    return parsed.startColumn;
  };
  const rawRows =
    pivCfg.rowFields && pivCfg.rowFields.length > 0
      ? pivCfg.rowFields
      : (pivCfg.rowDimCols ?? []);
  const rawVals =
    pivCfg.valueFields && pivCfg.valueFields.length > 0
      ? pivCfg.valueFields
      : pivCfg.valueCol !== undefined
        ? [{ colIndex: pivCfg.valueCol, field: pivCfg.valueCol, aggFunc: pivCfg.aggFunc ?? 'SUM' }]
        : [];
  if (rawRows.length === 0 && rawVals.length === 0) {
    return { categories: [], series: [] };
  }
  const rowSpecs = rawRows.map((rf) => {
    const colIdx = resolveColIdx(rf);
    const token = typeof rf === 'number' ? `src_field_${rf}` : String(rf);
    return { raw: String(rf), token, colIdx };
  });
  const hc = ((pivCfg.proOptions as Record<string, any> | undefined)?.hierarchyCollapse ?? {}) as {
    collapsedFields?: Record<string, boolean>;
    collapsedItems?: Record<string, Record<string, boolean>>;
    categoryLevelFieldId?: string;
  };
  const collapsedFields = hc.collapsedFields ?? {};
  const collapsedItems = hc.collapsedItems ?? {};
  let maxDepth = Math.max(0, rowSpecs.length - 1);
  if (hc.categoryLevelFieldId) {
    const idx = rowSpecs.findIndex(
      (r) => r.token === hc.categoryLevelFieldId || r.raw === hc.categoryLevelFieldId
    );
    if (idx >= 0) maxDepth = idx;
  }

  const valColIdx = rawVals.length > 0 ? resolveColIdx(rawVals[0].colIndex ?? rawVals[0].field) : parsed.startColumn;
  const valHeader =
    rawVals[0]?.name ||
    String(srcCells[parsed.startRow]?.[valColIdx]?.v ?? '').trim() ||
    'Values';

  const categories: string[] = [];
  const sums = new Map<string, number>();
  for (let r = parsed.startRow + 1; r <= parsed.endRow; r++) {
    let catKey = 'Total';
    if (rowSpecs.length > 0) {
      const parts: string[] = [];
      for (let lvl = 0; lvl <= maxDepth && lvl < rowSpecs.length; lvl++) {
        const rs = rowSpecs[lvl];
        const vStr = String(srcCells[r]?.[rs.colIdx]?.v ?? '(blank)');
        parts.push(vStr);
        if (
          collapsedFields[rs.token] ||
          collapsedFields[rs.raw] ||
          collapsedItems[rs.token]?.[vStr] ||
          collapsedItems[rs.raw]?.[vStr]
        ) {
          break;
        }
      }
      catKey = parts.join(' / ');
    }
    if (!sums.has(catKey)) {
      categories.push(catKey);
      sums.set(catKey, 0);
    }
    const num = rawVals.length > 0 ? Number(srcCells[r]?.[valColIdx]?.v ?? 0) : 1;
    sums.set(catKey, (sums.get(catKey) ?? 0) + (Number.isFinite(num) ? num : 0));
  }

  return {
    categories,
    series: [
      {
        name: valHeader,
        values: categories.map((c) => sums.get(c) ?? 0),
      },
    ],
  };
}

const FloatingChartCard: React.FC<{
  chart: ISheetFloatingChart;
  data: ISheetResolvedChartData;
  pivotFieldBadges?: IPivotChartFieldBadgeItem[];
  onExpandHierarchy?: () => void;
  onCollapseHierarchy?: () => void;
  onMove: (left: number, top: number) => void;
  onRemove: () => void;
  onClearFilter: () => void;
  onSelectSeriesItem?: (item: IChartItemClickPayload) => void;
  customRenderer?: ISheetIoAdapterRenderFn;
}> = ({
  chart,
  data,
  pivotFieldBadges,
  onExpandHierarchy,
  onCollapseHierarchy,
  onMove,
  onRemove,
  onClearFilter,
  onSelectSeriesItem,
  customRenderer,
}) => {
  const hostRef = useRef<HTMLDivElement | null>(null);
  const isPivotChart = Boolean(chart.pivotId);
  const rawControls =
    ((chart.proSpec as Record<string, any> | undefined)?.controls as
      | Record<string, any>
      | undefined) ??
    ((chart as unknown as { controls?: Record<string, any> }).controls ?? undefined);
  const showFieldButtons = isPivotChart
    ? Boolean(rawControls?.fieldButtonsVisible ?? rawControls?.showFieldButtons ?? true)
    : false;
  const showExpandCollapseButtons = isPivotChart
    ? Boolean(
        rawControls?.expandCollapseButtonsVisible ??
          rawControls?.showExpandCollapseButtons ??
          true
      )
    : false;

  useEffect(() => {
    if (!customRenderer || !hostRef.current) return;
    const dispose = customRenderer(hostRef.current, chart, data);
    return () => {
      if (typeof dispose === 'function') dispose();
    };
  }, [customRenderer, chart, data]);

  const handleDragStart = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startY = e.clientY;
    const origL = chart.left;
    const origT = chart.top;

    const onMouseMove = (ev: MouseEvent) => {
      onMove(Math.max(8, origL + (ev.clientX - startX)), Math.max(8, origT + (ev.clientY - startY)));
    };
    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };
    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  return (
    <div
      data-testid="yudao-floating-chart-card"
      data-chart-id={chart.id}
      data-pivot-chart={isPivotChart ? 'true' : 'false'}
      style={{
        position: 'absolute',
        left: chart.left,
        top: chart.top,
        width: chart.width,
        height: chart.height,
        background: '#FFFFFF',
        border: '1px solid #E3E5EA',
        borderRadius: 8,
        boxShadow: '0 4px 16px rgba(27, 28, 31, 0.08)',
        display: 'flex',
        flexDirection: 'column',
        pointerEvents: 'auto',
        overflow: 'hidden',
        zIndex: 25,
      }}
    >
      <div
        onMouseDown={handleDragStart}
        style={{
          padding: '6px 10px',
          background: '#F9FAFB',
          borderBottom: '1px solid #E3E5EA',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          cursor: 'move',
          fontSize: 11.5,
          fontWeight: 600,
          color: '#1B1C1F',
        }}
      >
        <span>
          {chart.title}{' '}
          <code style={{ fontSize: 10, color: '#7D8698', fontWeight: 400 }}>({chart.valueRange})</code>
        </span>
        <span style={{ display: 'inline-flex', gap: 6, alignItems: 'center' }}>
          {chart.activeFilterCategory && (
            <button
              type="button"
              onClick={onClearFilter}
              style={{
                border: '1px solid #D2DAFA',
                background: '#F3F5FF',
                color: '#2C53F1',
                fontSize: 10,
                borderRadius: 4,
                padding: '1px 5px',
                cursor: 'pointer',
              }}
            >
              筛选:{chart.activeFilterCategory} ×
            </button>
          )}
          <button
            type="button"
            onClick={onRemove}
            title="移除浮动图表"
            style={{
              border: 'none',
              background: 'transparent',
              color: '#7D8698',
              cursor: 'pointer',
              fontSize: 13,
              lineHeight: 1,
            }}
          >
            ×
          </button>
        </span>
      </div>
      {isPivotChart && (showFieldButtons || showExpandCollapseButtons) && (
        <div
          data-testid="yudao-pivot-chart-controls-bar"
          style={{
            padding: '4px 8px',
            background: '#F8FAFC',
            borderBottom: '1px solid #EEF1F5',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            gap: 6,
            flexWrap: 'wrap',
          }}
        >
          {showFieldButtons && (
            <div
              data-testid="yudao-pivot-chart-field-badges"
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                flexWrap: 'wrap',
                gap: 4,
              }}
            >
              {(pivotFieldBadges && pivotFieldBadges.length > 0
                ? pivotFieldBadges
                : [{ id: 'default_fields', area: 'row' as const, label: 'Pivot Fields' }]
              ).map((badge) => (
                <span
                  key={`${badge.area}_${badge.id}`}
                  data-testid={`yudao-pivot-field-badge-${badge.id}`}
                  data-field-area={badge.area}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 3,
                    padding: '1px 6px',
                    borderRadius: 4,
                    border: '1px solid #D2DAFA',
                    background: badge.area === 'value' ? '#EEF2FF' : '#FFFFFF',
                    color: '#31363F',
                    fontSize: 9.5,
                    fontWeight: 500,
                    lineHeight: 1.4,
                  }}
                >
                  <strong style={{ color: '#2C53F1', fontWeight: 600 }}>
                    {badge.area === 'row'
                      ? 'R'
                      : badge.area === 'column'
                        ? 'C'
                        : badge.area === 'value'
                          ? 'V'
                          : 'F'}
                  </strong>
                  <span>{badge.label}</span>
                </span>
              ))}
            </div>
          )}
          {showExpandCollapseButtons && (
            <div
              data-testid="yudao-pivot-chart-expand-collapse"
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 3,
                marginLeft: 'auto',
              }}
            >
              <button
                type="button"
                data-testid="yudao-pivot-chart-expand-btn"
                title="Expand category hierarchy"
                onClick={(e) => {
                  e.stopPropagation();
                  onExpandHierarchy?.();
                }}
                style={{
                  width: 18,
                  height: 18,
                  borderRadius: 4,
                  border: '1px solid #D2DAFA',
                  background: '#FFFFFF',
                  color: '#2C53F1',
                  fontSize: 11,
                  fontWeight: 700,
                  lineHeight: 1,
                  padding: 0,
                  cursor: 'pointer',
                }}
              >
                +
              </button>
              <button
                type="button"
                data-testid="yudao-pivot-chart-collapse-btn"
                title="Collapse category hierarchy"
                onClick={(e) => {
                  e.stopPropagation();
                  onCollapseHierarchy?.();
                }}
                style={{
                  width: 18,
                  height: 18,
                  borderRadius: 4,
                  border: '1px solid #D2DAFA',
                  background: '#FFFFFF',
                  color: '#2C53F1',
                  fontSize: 11,
                  fontWeight: 700,
                  lineHeight: 1,
                  padding: 0,
                  cursor: 'pointer',
                }}
              >
                -
              </button>
            </div>
          )}
        </div>
      )}
      <div ref={hostRef} style={{ flex: 1, minHeight: 0, padding: '4px 6px' }}>
        {!customRenderer && (
          <BuiltinSvgChart chart={chart} data={data} onSelectItem={onSelectSeriesItem} />
        )}
      </div>
    </div>
  );
};

type ISheetIoAdapterRenderFn = NonNullable<
  ReturnType<ISheetIoService['getAdapter']>['renderChart']
>;

const ClearFilterSvgIcon: React.FC<{ active?: boolean }> = ({ active }) => (
  <svg
    width="12"
    height="12"
    viewBox="0 0 16 16"
    fill="none"
    stroke={active ? '#2C53F1' : '#7D8698'}
    strokeWidth="1.5"
    strokeLinecap="round"
    strokeLinejoin="round"
    style={{ display: 'block' }}
  >
    <path d="M2 3h12L9.5 8.2v4.3L6.5 14V8.2L2 3z" />
    <path d="M11.5 10.5l3 3M14.5 10.5l-3 3" />
  </svg>
);

const CloseCardSvgIcon: React.FC = () => (
  <svg
    width="11"
    height="11"
    viewBox="0 0 14 14"
    fill="none"
    stroke="currentColor"
    strokeWidth="1.6"
    strokeLinecap="round"
    style={{ display: 'block' }}
  >
    <path d="M3 3l8 8M11 3l-8 8" />
  </svg>
);

const FloatingSlicerCard: React.FC<{
  slicer: ISheetSlicerConfig;
  allItems: ISheetSlicerItem[];
  totalCount: number;
  searchPlaceholder: string;
  clearFilterTitle: string;
  emptyHint: string;
  onMove: (left: number, top: number) => void;
  onRemove: () => void;
  onChangeSelection: (selectedValues?: string[], mode?: SheetSlicerSelectionMode) => void;
}> = ({
  slicer,
  allItems,
  totalCount,
  searchPlaceholder,
  clearFilterTitle,
  emptyHint,
  onMove,
  onRemove,
  onChangeSelection,
}) => {
  const [searchText, setSearchText] = useState('');
  const selectedSet = new Set(slicer.selectedValues ?? []);
  const hasActiveFilter = selectedSet.size > 0;
  const selectionMode: SheetSlicerSelectionMode =
    slicer.selectionMode === 'exclude' ? 'exclude' : 'include';
  const showSearch = totalCount > 6;

  const visibleItems = useMemo(() => {
    const q = searchText.trim().toLowerCase();
    if (!q) return allItems;
    return allItems.filter((it) => it.value.toLowerCase().includes(q));
  }, [allItems, searchText]);

  const handleDragStart = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startY = e.clientY;
    const origL = slicer.left;
    const origT = slicer.top;
    const onMouseMove = (ev: MouseEvent) => {
      onMove(
        Math.max(8, origL + (ev.clientX - startX)),
        Math.max(8, origT + (ev.clientY - startY))
      );
    };
    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };
    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const toggleMember = (val: string) => {
    const next = new Set(selectedSet);
    if (next.has(val)) {
      next.delete(val);
    } else {
      next.add(val);
    }
    onChangeSelection(next.size > 0 ? Array.from(next) : undefined, selectionMode);
  };

  const colCount = Math.max(1, Math.min(4, Math.floor(slicer.columns ?? 1)));

  return (
    <div
      data-testid="yudao-floating-slicer-card"
      data-slicer-id={slicer.id}
      style={{
        position: 'absolute',
        left: slicer.left,
        top: slicer.top,
        width: slicer.width,
        height: slicer.height,
        background: '#FFFFFF',
        border: '1px solid #E3E5EA',
        borderRadius: 8,
        boxShadow: '0 4px 16px rgba(27, 28, 31, 0.08)',
        display: 'flex',
        flexDirection: 'column',
        pointerEvents: 'auto',
        overflow: 'hidden',
        zIndex: 26,
      }}
    >
      <div
        onMouseDown={handleDragStart}
        style={{
          padding: '6px 10px',
          background: '#F9FAFB',
          borderBottom: '1px solid #E3E5EA',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          cursor: 'move',
          fontSize: 11.5,
          fontWeight: 600,
          color: '#1B1C1F',
        }}
      >
        <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
          {slicer.title}
        </span>
        <span
          onMouseDown={(e) => e.stopPropagation()}
          style={{ display: 'inline-flex', gap: 5, alignItems: 'center' }}
        >
          <button
            type="button"
            data-testid="yudao-slicer-clear-btn"
            title={clearFilterTitle}
            disabled={!hasActiveFilter}
            onClick={() => onChangeSelection(undefined, 'include')}
            style={{
              border: '1px solid #D2DAFA',
              background: hasActiveFilter ? '#F3F5FF' : '#FFFFFF',
              color: hasActiveFilter ? '#2C53F1' : '#7D8698',
              borderRadius: 4,
              padding: '2px 5px',
              display: 'inline-flex',
              alignItems: 'center',
              justifyContent: 'center',
              cursor: hasActiveFilter ? 'pointer' : 'default',
            }}
          >
            <ClearFilterSvgIcon active={hasActiveFilter} />
          </button>
          <button
            type="button"
            data-testid="yudao-slicer-remove-btn"
            onClick={onRemove}
            title="Remove Slicer"
            style={{
              border: 'none',
              background: 'transparent',
              color: '#7D8698',
              cursor: 'pointer',
              padding: 2,
              display: 'inline-flex',
              alignItems: 'center',
            }}
          >
            <CloseCardSvgIcon />
          </button>
        </span>
      </div>
      {showSearch && (
        <div style={{ padding: '5px 8px 0 8px' }}>
          <input
            type="text"
            data-testid="yudao-slicer-search-input"
            value={searchText}
            placeholder={searchPlaceholder}
            onChange={(e) => setSearchText(e.target.value)}
            style={{
              width: '100%',
              boxSizing: 'border-box',
              fontSize: 11,
              padding: '3px 7px',
              borderRadius: 5,
              border: '1px solid #E3E5EA',
              background: '#F9FAFB',
              color: '#1B1C1F',
            }}
          />
        </div>
      )}
      <div
        style={{
          flex: 1,
          minHeight: 0,
          padding: 8,
          overflowY: 'auto',
          display: colCount > 1 ? 'grid' : 'flex',
          gridTemplateColumns: colCount > 1 ? `repeat(${colCount}, minmax(0, 1fr))` : undefined,
          flexWrap: colCount > 1 ? undefined : 'wrap',
          alignContent: 'flex-start',
          gap: 5,
        }}
      >
        {visibleItems.length === 0 ? (
          <span style={{ fontSize: 11, color: '#7D8698' }}>{emptyHint}</span>
        ) : (
          visibleItems.map((item) => {
            const isListed = selectedSet.has(item.value);
            const active = hasActiveFilter ? item.selected : false;
            return (
              <button
                key={item.value}
                type="button"
                data-testid={`yudao-slicer-item-${item.value}`}
                data-selected={item.selected ? 'true' : 'false'}
                aria-pressed={isListed}
                onClick={() => toggleMember(item.value)}
                style={{
                  border: `1px solid ${active || isListed ? '#2C53F1' : '#E3E5EA'}`,
                  background: active
                    ? '#F3F5FF'
                    : selectionMode === 'exclude' && isListed
                      ? '#FEF2F2'
                      : '#F9FAFB',
                  color: active
                    ? '#2C53F1'
                    : selectionMode === 'exclude' && isListed
                      ? '#DC2626'
                      : '#31363F',
                  fontWeight: active || isListed ? 600 : 400,
                  fontSize: 11,
                  borderRadius: 5,
                  padding: '3px 8px',
                  cursor: 'pointer',
                  display: 'inline-flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  gap: 4,
                }}
              >
                <span>{item.value}</span>
                <span style={{ fontSize: 9.5, opacity: 0.72 }}>({item.count})</span>
              </button>
            );
          })
        )}
      </div>
    </div>
  );
};

const TIMELINE_GRANULARITY_SWITCH_ITEMS: ReadonlyArray<{
  level: SheetTimelineGranularity;
  code: 'YEAR' | 'QUARTER' | 'MONTH' | 'DAY';
}> = [
  { level: 'year', code: 'YEAR' },
  { level: 'quarter', code: 'QUARTER' },
  { level: 'month', code: 'MONTH' },
  { level: 'day', code: 'DAY' },
];

const FloatingTimelineCard: React.FC<{
  timeline: ISheetTimelineConfig;
  buckets: ISheetTimelineBucket[];
  clearFilterTitle: string;
  emptyBucketsHint: string;
  granularityLabels: Record<'YEAR' | 'QUARTER' | 'MONTH' | 'DAY', string>;
  onMove: (left: number, top: number) => void;
  onRemove: () => void;
  onUpdateGranularity: (granularity: SheetTimelineGranularity) => void;
  onApplyFilter: (startDate?: string, endDate?: string) => void;
}> = ({
  timeline,
  buckets,
  clearFilterTitle,
  emptyBucketsHint,
  granularityLabels,
  onMove,
  onRemove,
  onUpdateGranularity,
  onApplyFilter,
}) => {
  const hasActiveRange = Boolean(timeline.startDate || timeline.endDate);

  const handleDragStart = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startY = e.clientY;
    const origL = timeline.left;
    const origT = timeline.top;
    const onMouseMove = (ev: MouseEvent) => {
      onMove(
        Math.max(8, origL + (ev.clientX - startX)),
        Math.max(8, origT + (ev.clientY - startY))
      );
    };
    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };
    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const handleBucketClick = (bucket: ISheetTimelineBucket, shiftKey: boolean) => {
    if (shiftKey && timeline.startDate) {
      const curEnd = timeline.endDate || timeline.startDate;
      const nextStart = bucket.startIso < timeline.startDate ? bucket.startIso : timeline.startDate;
      const nextEnd = bucket.endIso > curEnd ? bucket.endIso : curEnd;
      onApplyFilter(nextStart, nextEnd);
      return;
    }
    if (timeline.startDate === bucket.startIso && timeline.endDate === bucket.endIso) {
      onApplyFilter(undefined, undefined);
      return;
    }
    onApplyFilter(bucket.startIso, bucket.endIso);
  };

  const placeholderHint =
    timeline.granularity === 'year'
      ? '2026'
      : timeline.granularity === 'quarter'
        ? '2026-Q1'
        : timeline.granularity === 'month'
          ? '2026-01'
          : '2026-01-01';

  return (
    <div
      data-testid="yudao-floating-timeline-card"
      data-timeline-id={timeline.id}
      style={{
        position: 'absolute',
        left: timeline.left,
        top: timeline.top,
        width: timeline.width,
        height: Math.max(96, timeline.height),
        background: '#FFFFFF',
        border: '1px solid #E3E5EA',
        borderRadius: 8,
        boxShadow: '0 4px 16px rgba(27, 28, 31, 0.08)',
        display: 'flex',
        flexDirection: 'column',
        pointerEvents: 'auto',
        overflow: 'hidden',
        zIndex: 26,
      }}
    >
      <div
        onMouseDown={handleDragStart}
        style={{
          padding: '5px 8px',
          background: '#F9FAFB',
          borderBottom: '1px solid #E3E5EA',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 4,
          cursor: 'move',
          fontSize: 11.5,
          fontWeight: 600,
          color: '#1B1C1F',
        }}
      >
        <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
          {timeline.title}
        </span>
        <span
          onMouseDown={(e) => e.stopPropagation()}
          style={{ display: 'inline-flex', gap: 4, alignItems: 'center', flexShrink: 0 }}
        >
          <span
            data-testid="yudao-timeline-granularity-switcher"
            style={{
              display: 'inline-flex',
              borderRadius: 4,
              border: '1px solid #E3E5EA',
              overflow: 'hidden',
              background: '#FFFFFF',
            }}
          >
            {TIMELINE_GRANULARITY_SWITCH_ITEMS.map(({ level, code }) => {
              const isCurrent = timeline.granularity === level;
              return (
                <button
                  key={code}
                  type="button"
                  data-testid={`yudao-timeline-granularity-${code}`}
                  aria-pressed={isCurrent}
                  onClick={() => onUpdateGranularity(level)}
                  style={{
                    border: 'none',
                    background: isCurrent ? '#2C53F1' : 'transparent',
                    color: isCurrent ? '#FFFFFF' : '#4E5565',
                    fontSize: 9.5,
                    fontWeight: isCurrent ? 700 : 500,
                    padding: '2px 5px',
                    cursor: 'pointer',
                    lineHeight: 1.2,
                  }}
                >
                  {granularityLabels[code]}
                </button>
              );
            })}
          </span>
          <button
            type="button"
            data-testid="yudao-timeline-clear-btn"
            title={clearFilterTitle}
            disabled={!hasActiveRange}
            onClick={() => onApplyFilter(undefined, undefined)}
            style={{
              border: '1px solid #D2DAFA',
              background: hasActiveRange ? '#F3F5FF' : '#FFFFFF',
              color: hasActiveRange ? '#2C53F1' : '#7D8698',
              borderRadius: 4,
              padding: '2px 5px',
              display: 'inline-flex',
              alignItems: 'center',
              justifyContent: 'center',
              cursor: hasActiveRange ? 'pointer' : 'default',
            }}
          >
            <ClearFilterSvgIcon active={hasActiveRange} />
          </button>
          <button
            type="button"
            data-testid="yudao-timeline-remove-btn"
            onClick={onRemove}
            title="Remove Timeline"
            style={{
              border: 'none',
              background: 'transparent',
              color: '#7D8698',
              cursor: 'pointer',
              padding: 2,
              display: 'inline-flex',
              alignItems: 'center',
            }}
          >
            <CloseCardSvgIcon />
          </button>
        </span>
      </div>
      <div
        data-testid="yudao-timeline-buckets"
        style={{
          flex: 1,
          minHeight: 0,
          padding: '6px 8px',
          overflowX: 'auto',
          overflowY: 'auto',
          display: 'flex',
          flexWrap: 'wrap',
          alignContent: 'flex-start',
          gap: 4,
        }}
      >
        {buckets.length > 0 ? (
          buckets.map((bucket) => (
            <button
              key={bucket.key}
              type="button"
              data-testid={`yudao-timeline-bucket-${bucket.key}`}
              data-active={bucket.active ? 'true' : 'false'}
              onClick={(e) => handleBucketClick(bucket, e.shiftKey)}
              style={{
                border: `1px solid ${bucket.active ? '#2C53F1' : '#E3E5EA'}`,
                background: bucket.active ? '#F3F5FF' : '#F9FAFB',
                color: bucket.active ? '#2C53F1' : '#31363F',
                fontWeight: bucket.active ? 600 : 400,
                fontSize: 10.5,
                borderRadius: 4,
                padding: '2px 6px',
                cursor: 'pointer',
                whiteSpace: 'nowrap',
              }}
            >
              {bucket.label}
            </button>
          ))
        ) : (
          <div
            style={{
              width: '100%',
              display: 'grid',
              gridTemplateColumns: '1fr auto 1fr',
              gap: 6,
              alignItems: 'center',
            }}
          >
            <input
              type={timeline.granularity === 'day' ? 'date' : 'text'}
              data-testid="yudao-timeline-start-input"
              value={timeline.startDate ?? ''}
              placeholder={placeholderHint}
              onChange={(e) => onApplyFilter(e.target.value || undefined, timeline.endDate)}
              style={{
                width: '100%',
                boxSizing: 'border-box',
                fontSize: 10.5,
                padding: '3px 5px',
                borderRadius: 4,
                border: '1px solid #E3E5EA',
              }}
            />
            <span style={{ fontSize: 10, color: '#7D8698' }}>{emptyBucketsHint}</span>
            <input
              type={timeline.granularity === 'day' ? 'date' : 'text'}
              data-testid="yudao-timeline-end-input"
              value={timeline.endDate ?? ''}
              placeholder={placeholderHint}
              onChange={(e) => onApplyFilter(timeline.startDate, e.target.value || undefined)}
              style={{
                width: '100%',
                boxSizing: 'border-box',
                fontSize: 10.5,
                padding: '3px 5px',
                borderRadius: 4,
                border: '1px solid #E3E5EA',
              }}
            />
          </div>
        )}
      </div>
    </div>
  );
};

type ShapeResizeDir = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

function getShapeAnchorMidpoints(sh: ISheetFloatingShape): Array<{ x: number; y: number }> {
  const cx = sh.left + sh.width / 2;
  const cy = sh.top + sh.height / 2;
  return [
    { x: cx, y: sh.top },
    { x: sh.left + sh.width, y: cy },
    { x: cx, y: sh.top + sh.height },
    { x: sh.left, y: cy },
  ];
}

function findNearestAnchorMidpoint(
  px: number,
  py: number,
  candidates: ISheetFloatingShape[],
  excludeId: string,
  threshold = 22
): { shapeId: string; x: number; y: number } | null {
  let best: { shapeId: string; x: number; y: number; dist: number } | null = null;
  for (const cand of candidates) {
    if (cand.id === excludeId || cand.shapeType === 'line' || cand.shapeType === 'connector') {
      continue;
    }
    for (const pt of getShapeAnchorMidpoints(cand)) {
      const d = Math.hypot(pt.x - px, pt.y - py);
      if (d <= threshold && (!best || d < best.dist)) {
        best = { shapeId: cand.id, x: pt.x, y: pt.y, dist: d };
      }
    }
  }
  return best ? { shapeId: best.shapeId, x: best.x, y: best.y } : null;
}

const FloatingShapeCard: React.FC<{
  shape: ISheetFloatingShape;
  rawShape: ISheetFloatingShape;
  allShapes: ISheetFloatingShape[];
  scrollX: number;
  scrollY: number;
  selected: boolean;
  displayText: string;
  onSelect: () => void;
  onUpdate: (nextShape: ISheetFloatingShape) => void;
  onRemove: () => void;
}> = ({
  shape,
  rawShape,
  allShapes,
  scrollX,
  scrollY,
  selected,
  displayText,
  onSelect,
  onUpdate,
  onRemove,
}) => {
  const fill = shape.fillColor || '#F3F5FF';
  const stroke = shape.strokeColor || '#2C53F1';
  const textColor = shape.textColor || '#1B1C1F';
  const isConnector = shape.shapeType === 'line' || shape.shapeType === 'connector';

  // Resolve snapped endpoints when connected to source/target shapes
  const resolvedBox = useMemo(() => {
    if (!isConnector || (!rawShape.startShapeId && !rawShape.endShapeId)) {
      return { left: shape.left, top: shape.top, width: shape.width, height: shape.height };
    }
    let x1 = rawShape.left;
    let y1 = rawShape.top;
    let x2 = rawShape.left + rawShape.width;
    let y2 = rawShape.top + rawShape.height;

    if (rawShape.startShapeId) {
      const startTarget = allShapes.find((s) => s.id === rawShape.startShapeId);
      if (startTarget) {
        const mids = getShapeAnchorMidpoints(startTarget);
        mids.sort((a, b) => Math.hypot(a.x - x2, a.y - y2) - Math.hypot(b.x - x2, b.y - y2));
        x1 = mids[0].x;
        y1 = mids[0].y;
      }
    }
    if (rawShape.endShapeId) {
      const endTarget = allShapes.find((s) => s.id === rawShape.endShapeId);
      if (endTarget) {
        const mids = getShapeAnchorMidpoints(endTarget);
        mids.sort((a, b) => Math.hypot(a.x - x1, a.y - y1) - Math.hypot(b.x - x1, b.y - y1));
        x2 = mids[0].x;
        y2 = mids[0].y;
      }
    }
    const minX = Math.min(x1, x2) - scrollX;
    const minY = Math.min(y1, y2) - scrollY;
    return {
      left: minX,
      top: minY,
      width: Math.max(12, Math.abs(x2 - x1)),
      height: Math.max(12, Math.abs(y2 - y1)),
    };
  }, [isConnector, rawShape, allShapes, shape.left, shape.top, shape.width, shape.height, scrollX, scrollY]);

  const handleDragStart = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    onSelect();
    const startX = e.clientX;
    const startY = e.clientY;
    const origL = rawShape.left;
    const origT = rawShape.top;
    const onMouseMove = (ev: MouseEvent) => {
      const nextL = Math.max(4, origL + (ev.clientX - startX));
      const nextT = Math.max(4, origT + (ev.clientY - startY));
      if (isConnector) {
        const snapStart = findNearestAnchorMidpoint(nextL, nextT, allShapes, rawShape.id);
        const snapEnd = findNearestAnchorMidpoint(
          nextL + rawShape.width,
          nextT + rawShape.height,
          allShapes,
          rawShape.id
        );
        onUpdate({
          ...rawShape,
          left: snapStart ? snapStart.x : nextL,
          top: snapStart ? snapStart.y : nextT,
          startShapeId: snapStart?.shapeId,
          endShapeId: snapEnd?.shapeId,
        });
      } else {
        onUpdate({ ...rawShape, left: nextL, top: nextT });
      }
    };
    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };
    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const handleResizeStart = (dir: ShapeResizeDir) => (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    onSelect();
    const startX = e.clientX;
    const startY = e.clientY;
    const origL = rawShape.left;
    const origT = rawShape.top;
    const origW = rawShape.width;
    const origH = rawShape.height;

    const onMouseMove = (ev: MouseEvent) => {
      const dx = ev.clientX - startX;
      const dy = ev.clientY - startY;
      let nextL = origL;
      let nextT = origT;
      let nextW = origW;
      let nextH = origH;

      if (dir.includes('e')) nextW = Math.max(20, origW + dx);
      if (dir.includes('s')) nextH = Math.max(16, origH + dy);
      if (dir.includes('w')) {
        const proposedW = Math.max(20, origW - dx);
        nextL = origL + (origW - proposedW);
        nextW = proposedW;
      }
      if (dir.includes('n')) {
        const proposedH = Math.max(16, origH - dy);
        nextT = origT + (origH - proposedH);
        nextH = proposedH;
      }

      if (isConnector) {
        const snapStart = dir.includes('w') || dir.includes('n')
          ? findNearestAnchorMidpoint(nextL, nextT, allShapes, rawShape.id)
          : null;
        const snapEnd = dir.includes('e') || dir.includes('s')
          ? findNearestAnchorMidpoint(nextL + nextW, nextT + nextH, allShapes, rawShape.id)
          : null;
        if (snapStart) {
          nextW = Math.max(12, nextL + nextW - snapStart.x);
          nextH = Math.max(12, nextT + nextH - snapStart.y);
          nextL = snapStart.x;
          nextT = snapStart.y;
        }
        if (snapEnd) {
          nextW = Math.max(12, snapEnd.x - nextL);
          nextH = Math.max(12, snapEnd.y - nextT);
        }
        onUpdate({
          ...rawShape,
          left: Math.round(nextL),
          top: Math.round(nextT),
          width: Math.round(nextW),
          height: Math.round(nextH),
          ...(dir.includes('w') || dir.includes('n')
            ? { startShapeId: snapStart?.shapeId }
            : {}),
          ...(dir.includes('e') || dir.includes('s') ? { endShapeId: snapEnd?.shapeId } : {}),
        });
      } else {
        onUpdate({
          ...rawShape,
          left: Math.round(nextL),
          top: Math.round(nextT),
          width: Math.round(nextW),
          height: Math.round(nextH),
        });
      }
    };
    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };
    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const handleRotateStart = (e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    onSelect();
    const boxEl = (e.currentTarget as HTMLElement).parentElement;
    if (!boxEl) return;
    const rect = boxEl.getBoundingClientRect();
    const cx = rect.left + rect.width / 2;
    const cy = rect.top + rect.height / 2;
    const onMouseMove = (ev: MouseEvent) => {
      const rad = Math.atan2(ev.clientY - cy, ev.clientX - cx);
      let deg = Math.round(((rad * 180) / Math.PI + 90 + 360) % 360);
      if (ev.shiftKey) deg = Math.round(deg / 15) * 15;
      onUpdate({ ...rawShape, rotation: deg });
    };
    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };
    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const renderShapeGeometry = () => {
    const markerId = `yudao-arrow-${shape.id}`;
    switch (shape.shapeType) {
      case 'line':
      case 'connector':
        return (
          <>
            {(shape.arrowEnd || shape.shapeType === 'connector') && (
              <defs>
                <marker
                  id={markerId}
                  viewBox="0 0 10 10"
                  refX="8"
                  refY="5"
                  markerWidth="6"
                  markerHeight="6"
                  orient="auto-start-reverse"
                >
                  <path d="M 0 0 L 10 5 L 0 10 z" fill={stroke} />
                </marker>
              </defs>
            )}
            <line
              x1={4}
              y1={4}
              x2={96}
              y2={96}
              stroke={stroke}
              strokeWidth={shape.strokeWidth || 2.2}
              markerEnd={
                shape.arrowEnd || shape.shapeType === 'connector' ? `url(#${markerId})` : undefined
              }
            />
          </>
        );
      case 'roundRect':
        return <rect x={2} y={2} width={96} height={96} rx={14} fill={fill} stroke={stroke} strokeWidth={2} />;
      case 'ellipse':
        return <ellipse cx={50} cy={50} rx={48} ry={46} fill={fill} stroke={stroke} strokeWidth={2} />;
      case 'diamond':
        return <polygon points="50,3 97,50 50,97 3,50" fill={fill} stroke={stroke} strokeWidth={2} />;
      case 'arrow':
      case 'rightArrow':
        return (
          <polygon
            points="3,28 66,28 66,8 97,50 66,92 66,72 3,72"
            fill={fill}
            stroke={stroke}
            strokeWidth={2}
          />
        );
      case 'callout':
      case 'wedgeRoundRectCallout':
        return (
          <polygon
            points="4,4 96,4 96,74 42,74 22,96 26,74 4,74"
            fill={fill}
            stroke={stroke}
            strokeWidth={2}
          />
        );
      case 'rect':
      default:
        return <rect x={2} y={2} width={96} height={96} rx={3} fill={fill} stroke={stroke} strokeWidth={2} />;
    }
  };

  const handles: Array<{ dir: ShapeResizeDir; style: React.CSSProperties; cursor: string }> = [
    { dir: 'nw', style: { left: -4, top: -4 }, cursor: 'nwse-resize' },
    { dir: 'n', style: { left: 'calc(50% - 4px)', top: -4 }, cursor: 'ns-resize' },
    { dir: 'ne', style: { right: -4, top: -4 }, cursor: 'nesw-resize' },
    { dir: 'e', style: { right: -4, top: 'calc(50% - 4px)' }, cursor: 'ew-resize' },
    { dir: 'se', style: { right: -4, bottom: -4 }, cursor: 'nwse-resize' },
    { dir: 's', style: { left: 'calc(50% - 4px)', bottom: -4 }, cursor: 'ns-resize' },
    { dir: 'sw', style: { left: -4, bottom: -4 }, cursor: 'nesw-resize' },
    { dir: 'w', style: { left: -4, top: 'calc(50% - 4px)' }, cursor: 'ew-resize' },
  ];

  return (
    <div
      onMouseDown={handleDragStart}
      style={{
        position: 'absolute',
        left: resolvedBox.left,
        top: resolvedBox.top,
        width: resolvedBox.width,
        height: resolvedBox.height,
        transform: rawShape.rotation ? `rotate(${rawShape.rotation}deg)` : undefined,
        transformOrigin: 'center center',
        outline: selected ? '1.5px dashed #2C53F1' : undefined,
        pointerEvents: 'auto',
        cursor: 'move',
        zIndex: selected ? 28 : 24,
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
      }}
    >
      <svg
        viewBox="0 0 100 100"
        preserveAspectRatio="none"
        style={{ position: 'absolute', inset: 0, width: '100%', height: '100%', overflow: 'visible' }}
      >
        {renderShapeGeometry()}
      </svg>
      {!isConnector && (
        <span
          style={{
            position: 'relative',
            padding: '4px 8px',
            color: textColor,
            fontSize: rawShape.fontSize || 12,
            fontWeight: 600,
            textAlign: 'center',
            lineHeight: 1.3,
            wordBreak: 'break-word',
            pointerEvents: 'none',
          }}
        >
          {displayText}
        </span>
      )}
      {selected && (
        <>
          <div
            onMouseDown={handleRotateStart}
            title={`拖拽旋转图形 (${rawShape.rotation ?? 0}°)`}
            style={{
              position: 'absolute',
              left: 'calc(50% - 5px)',
              top: -20,
              width: 10,
              height: 10,
              borderRadius: '50%',
              background: '#FFFFFF',
              border: '2px solid #2C53F1',
              cursor: 'grab',
            }}
          />
          {handles.map((h) => (
            <div
              key={h.dir}
              onMouseDown={handleResizeStart(h.dir)}
              style={{
                position: 'absolute',
                width: 8,
                height: 8,
                borderRadius: 2,
                background: '#FFFFFF',
                border: '1.5px solid #2C53F1',
                cursor: h.cursor,
                ...h.style,
              }}
            />
          ))}
        </>
      )}
      <button
        type="button"
        onMouseDown={(e) => e.stopPropagation()}
        onClick={(e) => {
          e.stopPropagation();
          onRemove();
        }}
        title="移除浮动图形"
        style={{
          position: 'absolute',
          top: 2,
          right: 2,
          width: 16,
          height: 16,
          borderRadius: 4,
          border: '1px solid #E3E5EA',
          background: '#FFFFFF',
          color: '#7D8698',
          fontSize: 11,
          lineHeight: 1,
          padding: 0,
          cursor: 'pointer',
        }}
      >
        ×
      </button>
    </div>
  );
};

export const SheetRichOverlayHost: React.FC = () => {
  const { t } = useSheetsUILocale();
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const renderManagerService = useDependency(IRenderManagerService);
  const templateService = useDependency(ISheetTemplateService);
  const ioService = useDependency(ISheetIoService);
  const featureService = useDependency(ISheetsUIFeatureService);

  const features = useObservable(featureService.features$, featureService.getFeatures());
  const metaVersion = useObservable(templateService.metadataChange$, '');
  const ioAdapter = useObservable(ioService.adapter$, ioService.getAdapter());

  const workbook = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<Workbook>(UniverInstanceType.UNIVER_SHEET),
    instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET),
    false,
    [instanceService]
  );

  const [tick, setTick] = useState(0);
  const [drillToast, setDrillToast] = useState<string | null>(null);
  const [selectedShapeId, setSelectedShapeId] = useState<string | null>(null);
  const [pageBreakPreviewMode, setPageBreakPreviewMode] = useState(false);

  useEffect(() => {
    if (!workbook) return;
    const disp = commandService.onCommandExecuted((info) => {
      if (
        info.id === SetRangeValuesMutation.id ||
        info.id === SetWorksheetActiveOperation.id ||
        info.id.startsWith('yudao-sheets') ||
        info.id.includes('scroll') ||
        info.id.includes('zoom') ||
        info.id.includes('resize')
      ) {
        setTick((v) => v + 1);
      }
    });

    const unitId = workbook.getUnitId();
    const renderUnit = renderManagerService.getRenderUnitById(unitId);
    const renderSubs: Array<{ unsubscribe(): void }> = [];
    const bump = () => setTick((v) => v + 1);
    // Re-layout on scroll, skeleton and canvas size changes (engine ResizeObserver after first DOM layout)
    const watchRenderUnit = (unit: typeof renderUnit) => {
      if (!unit) return;
      try {
        renderSubs.push(unit.with(SheetScrollManagerService).validViewportScrollInfo$.subscribe(bump));
        renderSubs.push(unit.with(SheetSkeletonManagerService).currentSkeleton$.subscribe(bump));
      } catch {
        // Sheet render services not registered on this unit
      }
      renderSubs.push(unit.engine.onTransformChange$.subscribeEvent(bump));
      bump();
    };
    if (renderUnit) {
      watchRenderUnit(renderUnit);
    } else {
      // Render unit is created after this overlay mounts on a fresh page
      const createdSub = renderManagerService.created$.subscribe((unit) => {
        if (unit.unitId !== unitId) return;
        createdSub.unsubscribe();
        watchRenderUnit(renderManagerService.getRenderUnitById(unitId));
      });
      renderSubs.push(createdSub);
    }

    const onResize = () => setTick((v) => v + 1);
    window.addEventListener('resize', onResize);
    const initTimer = setTimeout(() => setTick((v) => v + 1), 180);

    // HTML5 Drag-and-Drop Dataset Field Binding onto Worksheet Canvas
    const canvasEl = renderUnit?.engine?.getCanvasElement?.();
    const onDragOver = (e: DragEvent) => {
      if (!features.datasetBinding) return;
      const types = Array.from(e.dataTransfer?.types ?? []);
      if (types.includes('application/x-yudao-sheet-field')) {
        e.preventDefault();
        if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
      }
    };
    const onDrop = (e: DragEvent) => {
      if (!features.datasetBinding) return;
      const expr = e.dataTransfer?.getData('application/x-yudao-sheet-field')?.trim();
      if (!expr || !canvasEl || !renderUnit?.scene) return;
      e.preventDefault();
      try {
        const skel = renderUnit.with(SheetSkeletonManagerService).getCurrentSkeleton();
        const activeSheet = workbook.getActiveSheet();
        if (!skel || !activeSheet) return;
        const rect = canvasEl.getBoundingClientRect();
        const { scaleX, scaleY } = renderUnit.scene.getAncestorScale();
        const mainVp = renderUnit.scene.getViewport('viewMain');
        const vpScroll = mainVp ? renderUnit.scene.getViewportScrollXY(mainVp) : { x: 0, y: 0 };
        const rowHeaderW = skel.rowHeaderWidth ?? 46;
        const colHeaderH = skel.columnHeaderHeight ?? 24;
        const localX = (e.clientX - rect.left) / (scaleX || 1);
        const localY = (e.clientY - rect.top) / (scaleY || 1);
        if (localX < rowHeaderW || localY < colHeaderH) return;
        const sheetX = localX + vpScroll.x;
        const sheetY = localY + vpScroll.y;

        const maxR = Math.max(0, activeSheet.getRowCount() - 1);
        let rLo = 0;
        let rHi = maxR;
        let hitRow = 0;
        while (rLo <= rHi) {
          const mid = (rLo + rHi) >>> 1;
          const coord = skel.getCellWithCoordByIndex(mid, 0);
          if (sheetY < coord.startY) {
            rHi = mid - 1;
          } else if (sheetY > coord.endY) {
            rLo = mid + 1;
          } else {
            hitRow = mid;
            break;
          }
          hitRow = Math.max(0, Math.min(maxR, rLo));
        }

        const maxC = Math.max(0, activeSheet.getColumnCount() - 1);
        let cLo = 0;
        let cHi = maxC;
        let hitCol = 0;
        while (cLo <= cHi) {
          const mid = (cLo + cHi) >>> 1;
          const coord = skel.getCellWithCoordByIndex(0, mid);
          if (sheetX < coord.startX) {
            cHi = mid - 1;
          } else if (sheetX > coord.endX) {
            cLo = mid + 1;
          } else {
            hitCol = mid;
            break;
          }
          hitCol = Math.max(0, Math.min(maxC, cLo));
        }

        const master = resolveSelectionMasterCell(
          { row: hitRow, col: hitCol },
          activeSheet.getMergeData()
        );
        commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
          unitId,
          subUnitId: activeSheet.getSheetId(),
          row: master.row,
          col: master.col,
          expression: expr,
        });
      } catch {
        // Ignore if skeleton not ready
      }
    };
    canvasEl?.addEventListener('dragover', onDragOver);
    canvasEl?.addEventListener('drop', onDrop);

    return () => {
      disp.dispose();
      renderSubs.forEach((sub) => sub.unsubscribe());
      window.removeEventListener('resize', onResize);
      canvasEl?.removeEventListener('dragover', onDragOver);
      canvasEl?.removeEventListener('drop', onDrop);
      clearTimeout(initTimer);
    };
  }, [workbook, commandService, renderManagerService, features.datasetBinding]);

  const overlayState = useMemo(() => {
    void tick;
    void metaVersion;
    if (!workbook || !features.datasetBinding) return null;

    const unitId = workbook.getUnitId();
    const sheet = workbook.getActiveSheet();
    if (!sheet) return null;

    const renderUnit = renderManagerService.getRenderUnitById(unitId);
    const canvasEl = renderUnit?.engine?.getCanvasElement?.();
    if (!renderUnit || !canvasEl) return null;

    let skeleton: ReturnType<SheetSkeletonManagerService['getCurrentSkeleton']> = null;
    let scrollX = 0;
    let scrollY = 0;
    try {
      const skelMgr = renderUnit.with(SheetSkeletonManagerService);
      skeleton = skelMgr.getCurrentSkeleton();
    } catch {
      return null;
    }

    if (!skeleton || !renderUnit.scene) return null;
    const canvasRect = canvasEl.getBoundingClientRect();
    if (canvasRect.width <= 0 || canvasRect.height <= 0) return null;

    const { scaleX, scaleY } = renderUnit.scene.getAncestorScale();
    const mainVp = renderUnit.scene.getViewport('viewMain');
    const vpScrollXY = mainVp
      ? renderUnit.scene.getViewportScrollXY(mainVp)
      : { x: 0, y: 0 };
    scrollX = vpScrollXY.x * scaleX;
    scrollY = vpScrollXY.y * scaleY;

    const rowHeaderW = skeleton.rowHeaderWidth ?? 46;
    const colHeaderH = skeleton.columnHeaderHeight ?? 24;

    const sheetCfg = sheet.getConfig();
    const cells = sheetCfg.cellData ?? {};
    const boxes: IOverlayCellBox[] = [];
    const metadata = templateService.getTemplateMetadata(unitId);
    const activeSheetId = sheet.getSheetId();
    const wbSnapshot = workbook.save();
    const wbSnapWithMeta = { ...wbSnapshot, __templateMetadata: metadata } as any;
    const condVisuals = evaluateWorksheetConditionalVisuals(
      wbSnapWithMeta,
      activeSheetId,
      cells
    );

    const candidateCellKeys = new Set<string>(condVisuals.keys());
    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj || sheetCfg.rowData?.[r]?.hd === 1) continue;
      for (const ck of Object.keys(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(ck);
        if (!Number.isNaN(c)) candidateCellKeys.add(`${r}_${c}`);
      }
    }

    for (const cellKey of candidateCellKeys) {
      const sep = cellKey.indexOf('_');
      const r = Number(cellKey.slice(0, sep));
      const c = Number(cellKey.slice(sep + 1));
      if (Number.isNaN(r) || Number.isNaN(c) || sheetCfg.rowData?.[r]?.hd === 1) continue;
      const cell = cells[r]?.[c] as Nullable<ICellData>;
      const meta = getCellYudaoMeta(cell) ?? {};
      const cfVis = condVisuals.get(cellKey);
      const hasRichValue =
        cell?.v != null && String(cell.v).trim() !== '' && !hasCellPlaceholder(cell.v);

      const hasVisual =
        Boolean(meta.diagonal) ||
        Boolean(meta.sparkline) ||
        Boolean(meta.drillDown) ||
        Boolean(cfVis?.dataBar) ||
        Boolean(cfVis?.icon) ||
        Boolean(cfVis?.style?.bg) ||
        (Boolean(meta.renderType) &&
          (meta.renderType === 'qrcode' ||
            meta.renderType === 'barcode' ||
            meta.renderType === 'image' ||
            meta.renderType === 'progress' ||
            meta.renderType === 'rate' ||
            meta.renderType === 'tag') &&
          hasRichValue);

      if (!hasVisual) continue;

      const coord = skeleton.getCellWithCoordByIndex(r, c);
      if (coord.isMerged && !coord.isMergedMainCell) continue;

      const rawStartX = coord.isMergedMainCell ? coord.mergeInfo.startX : coord.startX;
      const rawEndX = coord.isMergedMainCell ? coord.mergeInfo.endX : coord.endX;
      const rawStartY = coord.isMergedMainCell ? coord.mergeInfo.startY : coord.startY;
      const rawEndY = coord.isMergedMainCell ? coord.mergeInfo.endY : coord.endY;

      const left = (rawStartX - rowHeaderW - vpScrollXY.x) * scaleX;
      const top = (rawStartY - colHeaderH - vpScrollXY.y) * scaleY;
      const width = (rawEndX - rawStartX) * scaleX;
      const height = (rawEndY - rawStartY) * scaleY;

      if (left + width < 0 || top + height < 0) continue;
      if (left > canvasRect.width || top > canvasRect.height) continue;

      boxes.push({
        key: cellKey,
        row: r,
        col: c,
        left,
        top,
        width,
        height,
        rawValue: cell?.v,
        meta,
        condVisual: cfVis,
      });
    }

    const charts = (metadata.charts ?? []).filter(
      (ch) => !ch.sheetId || ch.sheetId === activeSheetId
    );
    const slicers = (metadata.slicers ?? []).filter(
      (sl) => !sl.sheetId || sl.sheetId === activeSheetId
    );
    const timelines = (metadata.timelines ?? []).filter(
      (tl) => !tl.sheetId || tl.sheetId === activeSheetId
    );
    const shapes = (metadata.shapes ?? []).filter(
      (sh) => !sh.sheetId || sh.sheetId === activeSheetId
    );
    const outlines = (metadata.outlines ?? []).filter((o) => o.sheetId === activeSheetId);

    const outlinePills: Array<{
      outline: ISheetOutlineGroup;
      left: number;
      top: number;
      spanSize: number;
    }> = [];
    let maxRowOutlineLevel = 0;
    let maxColOutlineLevel = 0;
    for (const o of outlines) {
      if (o.dimension === 'row') {
        if (o.level > maxRowOutlineLevel) maxRowOutlineLevel = o.level;
        const startCoord = skeleton.getCellWithCoordByIndex(Math.max(0, o.startIndex), 0);
        const endCoord = skeleton.getCellWithCoordByIndex(Math.max(0, o.endIndex), 0);
        const top = (startCoord.startY - colHeaderH - vpScrollXY.y) * scaleY;
        const bottom = (endCoord.endY - colHeaderH - vpScrollXY.y) * scaleY;
        const left = Math.max(2, (o.level - 1) * 18 + 2);
        if (bottom >= -16 && top <= canvasRect.height) {
          outlinePills.push({
            outline: o,
            left,
            top: Math.max(2, top + 2),
            spanSize: Math.max(16, bottom - top),
          });
        }
      } else {
        if (o.level > maxColOutlineLevel) maxColOutlineLevel = o.level;
        const startCoord = skeleton.getCellWithCoordByIndex(0, Math.max(0, o.startIndex));
        const endCoord = skeleton.getCellWithCoordByIndex(0, Math.max(0, o.endIndex));
        const left = (startCoord.startX - rowHeaderW - vpScrollXY.x) * scaleX;
        const right = (endCoord.endX - rowHeaderW - vpScrollXY.x) * scaleX;
        const top = Math.max(2, (o.level - 1) * 18 + 2);
        if (right >= -16 && left <= canvasRect.width) {
          outlinePills.push({
            outline: o,
            left: Math.max(2, left + 2),
            top,
            spanSize: Math.max(16, right - left),
          });
        }
      }
    }

    const effectiveSheetPrintCfg = resolveWorksheetPrintConfig(wbSnapWithMeta, activeSheetId, {
      printConfig: metadata.printConfig,
    });
    const printOrientation =
      effectiveSheetPrintCfg.paperOrientation ??
      effectiveSheetPrintCfg.orientation ??
      metadata.printConfig?.paperOrientation ??
      'A4_LANDSCAPE';
    const showPageBreakLines =
      features.printTemplate &&
      (pageBreakPreviewMode || effectiveSheetPrintCfg.showPageBreakLines !== false);
    const isPortrait =
      printOrientation === 'A4_PORTRAIT' || printOrientation === 'portrait';
    const pageWidthPx = isPortrait
      ? 680
      : printOrientation === 'A3_LANDSCAPE'
        ? 1360
        : printOrientation === 'INVOICE_240_140' || printOrientation === 'INVOICE_240_93'
          ? 820
          : 980;
    const pageHeightPx = isPortrait ? 960 : 680;
    const pageBreakX = (pageWidthPx - vpScrollXY.x) * scaleX;

    // Compute manual & automatic row/column page break lines in viewport pixels
    const manualRowBreaks = Array.isArray(effectiveSheetPrintCfg.rowBreaks)
      ? effectiveSheetPrintCfg.rowBreaks.filter((n) => Number.isFinite(n) && n >= 1)
      : [];
    const manualColBreaks = Array.isArray(effectiveSheetPrintCfg.colBreaks)
      ? effectiveSheetPrintCfg.colBreaks.filter((n) => Number.isFinite(n) && n >= 1)
      : [];

    const rowBreakLines: Array<{ y: number; breakId: number; manual: boolean }> = [];
    for (const brkId of manualRowBreaks) {
      const c = skeleton.getCellWithCoordByIndex(Math.max(0, brkId - 1), 0);
      const y = (c.endY - colHeaderH - vpScrollXY.y) * scaleY;
      rowBreakLines.push({ y, breakId: brkId, manual: true });
    }
    if (pageBreakPreviewMode) {
      for (let p = 1; p <= 4; p++) {
        const autoY = (p * pageHeightPx - vpScrollXY.y) * scaleY;
        if (!rowBreakLines.some((l) => Math.abs(l.y - autoY) < 24)) {
          const estRow = Math.max(1, Math.round((p * pageHeightPx) / 24));
          rowBreakLines.push({ y: autoY, breakId: estRow, manual: false });
        }
      }
    }

    const colBreakLines: Array<{ x: number; breakId: number; manual: boolean }> = [];
    for (const brkId of manualColBreaks) {
      const c = skeleton.getCellWithCoordByIndex(0, Math.max(0, brkId - 1));
      const x = (c.endX - rowHeaderW - vpScrollXY.x) * scaleX;
      colBreakLines.push({ x, breakId: brkId, manual: true });
    }
    if (!colBreakLines.some((l) => Math.abs(l.x - pageBreakX) < 24)) {
      const estCol = Math.max(1, Math.round(pageWidthPx / 88));
      colBreakLines.push({ x: pageBreakX, breakId: estCol, manual: false });
    }

    return {
      unitId,
      sheetId: activeSheetId,
      sheetCfg,
      metadata,
      effectiveSheetPrintCfg,
      skeleton,
      scaleX,
      scaleY,
      vpScrollXY,
      rowHeaderW,
      colHeaderH,
      workbookSnapshot: workbook.save(),
      viewportBox: {
        left: canvasRect.left + rowHeaderW * scaleX,
        top: canvasRect.top + colHeaderH * scaleY,
        width: Math.max(0, canvasRect.width - rowHeaderW * scaleX),
        height: Math.max(0, canvasRect.height - colHeaderH * scaleY),
      },
      scrollX,
      scrollY,
      boxes,
      charts,
      slicers,
      timelines,
      shapes,
      outlinePills,
      maxRowOutlineLevel,
      maxColOutlineLevel,
      rowBreakLines: rowBreakLines.sort((a, b) => a.y - b.y),
      colBreakLines: colBreakLines.sort((a, b) => a.x - b.x),
      overlayBackgroundUrl:
        effectiveSheetPrintCfg.overlayBackgroundUrl ||
        effectiveSheetPrintCfg.backgroundImageUrl ||
        metadata.printConfig?.overlayBackgroundUrl ||
        metadata.printConfig?.backgroundImageUrl ||
        '',
      showPageBreakLines,
      pageBreakX,
      printOrientation,
    };
  }, [
    workbook,
    features.datasetBinding,
    features.printTemplate,
    pageBreakPreviewMode,
    tick,
    metaVersion,
    renderManagerService,
    templateService,
  ]);

  if (!overlayState) return null;

  const {
    viewportBox,
    boxes,
    charts,
    slicers,
    timelines,
    shapes,
    outlinePills,
    sheetCfg,
    unitId,
    sheetId,
    overlayBackgroundUrl,
  } = overlayState;

  const renderSparklineNode = (box: IOverlayCellBox) => {
    const spark = box.meta.sparkline!;
    const rawRange = spark.dataRange.includes('!')
      ? spark.dataRange.slice(spark.dataRange.lastIndexOf('!') + 1)
      : spark.dataRange;
    const rng = parseA1Range(rawRange);
    if (!rng) return null;
    const vals: number[] = [];
    for (let r = rng.startRow; r <= rng.endRow; r++) {
      for (let c = rng.startColumn; c <= rng.endColumn; c++) {
        const n = Number(sheetCfg.cellData?.[r]?.[c]?.v ?? 0);
        vals.push(Number.isFinite(n) ? n : 0);
      }
    }
    if (vals.length === 0) return null;
    const color = spark.colorSeries || spark.color || '#2C53F1';
    const negColor = spark.colorNegative || spark.negativeColor || '#7D8698';
    const mrkColor = spark.colorMarkers || spark.markerColor || '#1B1C1F';
    const highVal = Math.max(...vals);
    const lowVal = Math.min(...vals);
    const highIdx = vals.indexOf(highVal);
    const lowIdx = vals.indexOf(lowVal);
    const min = Math.min(0, lowVal);
    const max = Math.max(1, highVal);
    const span = max - min || 1;
    const isWinLoss = spark.type === 'winLoss' || spark.type === 'winloss';

    const isHighlighted = (idx: number) =>
      Boolean(spark.markers) ||
      (spark.showHighPoint && idx === highIdx) ||
      (spark.showLowPoint && idx === lowIdx) ||
      (spark.showFirstPoint && idx === 0) ||
      (spark.showLastPoint && idx === vals.length - 1);

    if (spark.type === 'bar' || spark.type === 'column' || isWinLoss) {
      const bw = Math.max(4, Math.floor(82 / vals.length) - 2);
      return (
        <svg viewBox="0 0 96 24" style={{ width: '92%', height: '78%' }}>
          {isWinLoss && <line x1={4} y1={12} x2={92} y2={12} stroke="#E3E5EA" strokeWidth={0.8} />}
          {vals.map((v, i) => {
            const x = 6 + i * (bw + 2);
            const marker = isHighlighted(i);
            const barFill = marker ? '#1B1C1F' : v >= 0 ? color : negColor;
            if (isWinLoss) {
              if (v === 0) return null;
              return (
                <rect
                  key={i}
                  x={x}
                  y={v > 0 ? 3.5 : 13}
                  width={bw}
                  height={7.5}
                  rx={1}
                  fill={barFill}
                />
              );
            }
            const h = Math.max(2, Math.round((Math.abs(v) / span) * 18));
            return (
              <rect
                key={i}
                x={x}
                y={v >= 0 ? 20 - h : 12}
                width={bw}
                height={h}
                rx={1}
                fill={barFill}
              />
            );
          })}
        </svg>
      );
    }

    const coords = vals.map((v, i) => {
      const x = vals.length === 1 ? 48 : 6 + (i / (vals.length - 1)) * 84;
      const y = 20 - ((v - min) / span) * 16;
      return { x, y, v, i };
    });
    const pts = coords.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
    return (
      <svg viewBox="0 0 96 24" style={{ width: '92%', height: '78%' }}>
        {spark.displayXAxis && (
          <line
            x1={4}
            y1={20 - ((0 - min) / span) * 16}
            x2={92}
            y2={20 - ((0 - min) / span) * 16}
            stroke="#CBD5E1"
            strokeWidth={0.8}
          />
        )}
        <polyline fill="none" stroke={color} strokeWidth={1.6} points={pts} />
        {coords.map((p) => {
          const marker = isHighlighted(p.i);
          if (!marker && !(p.v < 0 && (spark.negativeColor || spark.colorNegative))) return null;
          return (
            <circle
              key={p.i}
              cx={p.x}
              cy={p.y}
              r={2.3}
              fill={p.v < 0 && (spark.negativeColor || spark.colorNegative) ? negColor : mrkColor}
            />
          );
        })}
      </svg>
    );
  };

  return (
    <div
      style={{
        position: 'fixed',
        left: viewportBox.left,
        top: viewportBox.top,
        width: viewportBox.width,
        height: viewportBox.height,
        overflow: 'hidden',
        pointerEvents: 'none',
        zIndex: 12,
      }}
    >
      {/* Physical Pre-Printed Form Reference Scan Overlay */}
      {overlayBackgroundUrl && (
        <img
          src={overlayBackgroundUrl}
          alt="套打校准参考底图"
          style={{
            position: 'absolute',
            left: -overlayState.scrollX,
            top: -overlayState.scrollY,
            maxWidth: 960,
            opacity: 0.28,
            pointerEvents: 'none',
          }}
        />
      )}

      {/* Interactive Page Break Preview Mode Toggle + Draggable Manual/Auto Row & Column Break Lines */}
      {features.printTemplate && (
        <button
          type="button"
          onClick={() => setPageBreakPreviewMode((v) => !v)}
          style={{
            position: 'absolute',
            top: 6,
            right: 10,
            background: pageBreakPreviewMode ? '#2C53F1' : 'rgba(255,255,255,0.92)',
            color: pageBreakPreviewMode ? '#FFFFFF' : '#4E5565',
            border: `1px solid ${pageBreakPreviewMode ? '#2C53F1' : '#D2DAFA'}`,
            borderRadius: 999,
            fontSize: 10.5,
            fontWeight: 600,
            padding: '2px 8px',
            cursor: 'pointer',
            pointerEvents: 'auto',
            zIndex: 30,
          }}
        >
          {pageBreakPreviewMode ? '退出分页预览' : '分页预览'}
        </button>
      )}

      {overlayState.showPageBreakLines && (
        <>
          {overlayState.colBreakLines.map((cb, cbIdx) => {
            if (cb.x <= 12 || cb.x >= viewportBox.width) return null;
            const handleColBreakDrag = (e: React.MouseEvent) => {
              e.preventDefault();
              e.stopPropagation();
              const onUp = (upEv: MouseEvent) => {
                window.removeEventListener('mouseup', onUp);
                const localX =
                  (upEv.clientX - viewportBox.left) / (overlayState.scaleX || 1) +
                  overlayState.rowHeaderW +
                  overlayState.vpScrollXY.x;
                let targetCol = 1;
                for (let c = 0; c < 120; c++) {
                  const coord = overlayState.skeleton.getCellWithCoordByIndex(0, c);
                  if (localX <= coord.endX) {
                    targetCol = c + 1;
                    break;
                  }
                }
                const prevList = Array.isArray(overlayState.effectiveSheetPrintCfg.colBreaks)
                  ? overlayState.effectiveSheetPrintCfg.colBreaks.filter((x) => x !== cb.breakId)
                  : [];
                const nextCols = Array.from(new Set([...prevList, targetCol])).sort((a, b) => a - b);
                const prevPrint: Partial<ISheetPrintConfig> = overlayState.metadata.printConfig ?? {};
                templateService.patchPrintConfig(unitId, {
                  colBreaks: nextCols,
                  bySheetId: {
                    ...(prevPrint.bySheetId ?? {}),
                    [sheetId]: {
                      ...(prevPrint.bySheetId?.[sheetId] ?? {}),
                      colBreaks: nextCols,
                    },
                  },
                });
              };
              window.addEventListener('mouseup', onUp);
            };
            return (
              <div
                key={`cb-${cbIdx}-${cb.breakId}`}
                onMouseDown={handleColBreakDrag}
                title="拖拽调整纵向分页符位置"
                style={{
                  position: 'absolute',
                  left: cb.x,
                  top: 0,
                  bottom: 0,
                  width: 5,
                  borderLeft: cb.manual ? '2px solid #1D4ED8' : '1.5px dashed #3B82F6',
                  cursor: 'col-resize',
                  pointerEvents: pageBreakPreviewMode || cb.manual ? 'auto' : 'none',
                  zIndex: 9,
                }}
              >
                {cbIdx === 0 && (
                  <span
                    style={{
                      position: 'absolute',
                      top: 30,
                      right: 6,
                      background: '#F3F5FF',
                      color: '#2C53F1',
                      border: '1px solid #D2DAFA',
                      borderRadius: 4,
                      fontSize: 9.5,
                      fontWeight: 600,
                      padding: '1px 5px',
                      whiteSpace: 'nowrap',
                      pointerEvents: 'none',
                    }}
                  >
                    {t('yudaoSheets.overlay.pageBreakBadge')}
                  </span>
                )}
              </div>
            );
          })}

          {overlayState.rowBreakLines.map((rb, rbIdx) => {
            if (rb.y <= 12 || rb.y >= viewportBox.height) return null;
            const handleRowBreakDrag = (e: React.MouseEvent) => {
              e.preventDefault();
              e.stopPropagation();
              const onUp = (upEv: MouseEvent) => {
                window.removeEventListener('mouseup', onUp);
                const localY =
                  (upEv.clientY - viewportBox.top) / (overlayState.scaleY || 1) +
                  overlayState.colHeaderH +
                  overlayState.vpScrollXY.y;
                let targetRow = 1;
                for (let r = 0; r < 500; r++) {
                  const coord = overlayState.skeleton.getCellWithCoordByIndex(r, 0);
                  if (localY <= coord.endY) {
                    targetRow = r + 1;
                    break;
                  }
                }
                const prevList = Array.isArray(overlayState.effectiveSheetPrintCfg.rowBreaks)
                  ? overlayState.effectiveSheetPrintCfg.rowBreaks.filter((x) => x !== rb.breakId)
                  : [];
                const nextRows = Array.from(new Set([...prevList, targetRow])).sort((a, b) => a - b);
                const prevPrint: Partial<ISheetPrintConfig> = overlayState.metadata.printConfig ?? {};
                templateService.patchPrintConfig(unitId, {
                  rowBreaks: nextRows,
                  bySheetId: {
                    ...(prevPrint.bySheetId ?? {}),
                    [sheetId]: {
                      ...(prevPrint.bySheetId?.[sheetId] ?? {}),
                      rowBreaks: nextRows,
                    },
                  },
                });
              };
              window.addEventListener('mouseup', onUp);
            };
            return (
              <div
                key={`rb-${rbIdx}-${rb.breakId}`}
                onMouseDown={handleRowBreakDrag}
                title="拖拽调整横向分页符位置"
                style={{
                  position: 'absolute',
                  left: 0,
                  right: 0,
                  top: rb.y,
                  height: 5,
                  borderTop: rb.manual ? '2px solid #1D4ED8' : '1.5px dashed #3B82F6',
                  cursor: 'row-resize',
                  pointerEvents: 'auto',
                  zIndex: 9,
                }}
              />
            );
          })}

          {pageBreakPreviewMode &&
            (() => {
              const yStops = [0, ...overlayState.rowBreakLines.map((r) => r.y).filter((y) => y > 0)];
              const xStops = [0, ...overlayState.colBreakLines.map((c) => c.x).filter((x) => x > 0)];
              const marks: React.ReactNode[] = [];
              let pageSeq = 1;
              for (let rIdx = 0; rIdx < Math.min(3, yStops.length); rIdx++) {
                const y0 = yStops[rIdx];
                const y1 = yStops[rIdx + 1] ?? viewportBox.height;
                for (let cIdx = 0; cIdx < Math.min(2, xStops.length); cIdx++) {
                  const x0 = xStops[cIdx];
                  const x1 = xStops[cIdx + 1] ?? viewportBox.width;
                  const cx = (x0 + Math.min(x1, viewportBox.width)) / 2;
                  const cy = (y0 + Math.min(y1, viewportBox.height)) / 2;
                  const pNum = pageSeq++;
                  if (cx > 40 && cy > 30 && cx < viewportBox.width && cy < viewportBox.height) {
                    marks.push(
                      <div
                        key={`wm-${pNum}`}
                        style={{
                          position: 'absolute',
                          left: cx,
                          top: cy,
                          transform: 'translate(-50%, -50%)',
                          fontSize: 28,
                          fontWeight: 800,
                          color: 'rgba(37, 99, 235, 0.16)',
                          letterSpacing: 2,
                          pointerEvents: 'none',
                          userSelect: 'none',
                          zIndex: 7,
                        }}
                      >
                        第 {pNum} 页
                      </div>
                    );
                  }
                }
              }
              return marks;
            })()}
        </>
      )}

      {/* Drill-down Feedback Toast */}
      {drillToast && (
        <div
          style={{
            position: 'absolute',
            top: 8,
            right: 14,
            background: '#1B1C1F',
            color: '#FFFFFF',
            fontSize: 12,
            padding: '6px 12px',
            borderRadius: 6,
            boxShadow: '0 4px 16px rgba(27, 28, 31, 0.16)',
            pointerEvents: 'auto',
            zIndex: 40,
          }}
        >
          {drillToast}
        </div>
      )}

      {/* Rich Cell Visuals (Diagonal, Sparkline, QR+Logo, Barcode, Image, Progress/Rate/Tag, Conditional DataBar/ColorScale/IconSet, DrillDown) */}
      {boxes.map((box) => {
        const diag = box.meta.diagonal;
        const diagParts = diag ? diag.text.split('|').map((s) => s.trim()) : [];
        const cfVis = box.condVisual;
        const isRichRenderer =
          box.meta.renderType === 'qrcode' ||
          box.meta.renderType === 'barcode' ||
          box.meta.renderType === 'image' ||
          box.meta.renderType === 'progress' ||
          box.meta.renderType === 'rate' ||
          box.meta.renderType === 'tag';
        const hasOpaqueMedia = isRichRenderer || Boolean(cfVis?.hideValue);
        const overlayBg = hasOpaqueMedia
          ? cfVis?.style?.bg || '#FFFFFF'
          : cfVis?.style?.bg
            ? `${cfVis.style.bg}42`
            : undefined;
        return (
          <div
            key={box.key}
            style={{
              position: 'absolute',
              left: hasOpaqueMedia ? box.left + 1 : box.left,
              top: hasOpaqueMedia ? box.top + 1 : box.top,
              width: hasOpaqueMedia ? Math.max(4, box.width - 2) : box.width,
              height: hasOpaqueMedia ? Math.max(4, box.height - 2) : box.height,
              background: overlayBg,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              overflow: 'hidden',
              pointerEvents: 'none',
            }}
          >
            {cfVis?.dataBar && !isRichRenderer && !diag && !box.meta.sparkline && (
              <div
                style={{
                  position: 'absolute',
                  left: 1,
                  top: 2,
                  bottom: 2,
                  width: `${Math.max(0, Math.min(100, Math.round(cfVis.dataBar.percent * 1000) / 10))}%`,
                  background: cfVis.dataBar.color,
                  opacity: 0.26,
                  borderRadius: 2,
                  pointerEvents: 'none',
                }}
              />
            )}

            {cfVis?.icon && !isRichRenderer && !diag && !box.meta.sparkline && (
              <span
                style={{
                  position: 'absolute',
                  left: cfVis.hideValue ? '50%' : 4,
                  transform: cfVis.hideValue ? 'translateX(-50%)' : undefined,
                  display: 'inline-flex',
                  alignItems: 'center',
                  pointerEvents: 'none',
                }}
                dangerouslySetInnerHTML={{ __html: renderConditionalIconSvg(cfVis.icon, 13) }}
              />
            )}

            {diag && (
              <div style={{ position: 'relative', width: '100%', height: '100%' }}>
                <svg
                  viewBox="0 0 100 100"
                  preserveAspectRatio="none"
                  style={{ position: 'absolute', inset: 0, width: '100%', height: '100%' }}
                >
                  {diag.type === 'double' || diagParts.length >= 3 ? (
                    <>
                      <line x1="0" y1="0" x2="100" y2="55" stroke="#7D8698" strokeWidth="1.2" />
                      <line x1="0" y1="0" x2="55" y2="100" stroke="#7D8698" strokeWidth="1.2" />
                    </>
                  ) : (
                    <line x1="0" y1="0" x2="100" y2="100" stroke="#7D8698" strokeWidth="1.2" />
                  )}
                </svg>
                {diag.type === 'double' || diagParts.length >= 3 ? (
                  <>
                    <span style={{ position: 'absolute', top: 2, right: 4, fontSize: 10.5, fontWeight: 600, color: '#1B1C1F' }}>
                      {diagParts[2] ?? ''}
                    </span>
                    <span style={{ position: 'absolute', bottom: 2, right: 4, fontSize: 10, fontWeight: 600, color: '#31363F' }}>
                      {diagParts[1] ?? ''}
                    </span>
                    <span style={{ position: 'absolute', bottom: 2, left: 4, fontSize: 10.5, fontWeight: 600, color: '#1B1C1F' }}>
                      {diagParts[0] ?? ''}
                    </span>
                  </>
                ) : (
                  <>
                    <span style={{ position: 'absolute', top: 2, right: 5, fontSize: 11, fontWeight: 600, color: '#1B1C1F' }}>
                      {diagParts[1] ?? ''}
                    </span>
                    <span style={{ position: 'absolute', bottom: 2, left: 5, fontSize: 11, fontWeight: 600, color: '#1B1C1F' }}>
                      {diagParts[0] ?? ''}
                    </span>
                  </>
                )}
              </div>
            )}

            {!diag && box.meta.sparkline && renderSparklineNode(box)}

            {!diag && !box.meta.sparkline && box.meta.renderType === 'qrcode' && (
              <QrCellImage
                text={String(box.rawValue ?? '')}
                size={Math.max(18, Math.min(box.width - 4, box.height - 4))}
                errorLevel={box.meta.qrErrorLevel}
                color={box.meta.barcodeColor}
                bgColor={box.meta.barcodeBgColor}
                logoDataUrl={box.meta.qrLogoDataUrl}
                logoSizeRatio={box.meta.qrLogoSizeRatio}
              />
            )}

            {!diag && !box.meta.sparkline && box.meta.renderType === 'barcode' && (
              <BarcodeCellSvg
                text={String(box.rawValue ?? '')}
                height={box.height}
                format={box.meta.barcodeFormat}
                showText={box.meta.showBarcodeText}
                color={box.meta.barcodeColor}
                bgColor={box.meta.barcodeBgColor}
              />
            )}

            {!diag && !box.meta.sparkline && box.meta.renderType === 'image' && (
              <img
                src={String(box.rawValue ?? '')}
                alt="cell"
                style={{ maxWidth: '94%', maxHeight: '92%', objectFit: 'contain' }}
              />
            )}

            {!diag &&
              !box.meta.sparkline &&
              (box.meta.renderType === 'progress' ||
                box.meta.renderType === 'rate' ||
                box.meta.renderType === 'tag') && (
                <div
                  style={{
                    width: '100%',
                    height: '100%',
                    padding: '0 4px',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: box.meta.renderType === 'progress' ? 'flex-start' : 'center',
                  }}
                  dangerouslySetInnerHTML={{
                    __html: renderSheetRichCellHtml(box.meta.renderType, box.rawValue, box.meta),
                  }}
                />
              )}

            {box.meta.drillDown && (
              <button
                type="button"
                title={`点击钻取联动 (${box.meta.drillDown.mode}: ${box.meta.drillDown.target})`}
                onClick={(e) => {
                  e.stopPropagation();
                  const dd = box.meta.drillDown!;
                  const rowObj = (sheetCfg.cellData?.[box.row] ?? {}) as Record<string, Nullable<ICellData>>;
                  const rowValues: Record<string, unknown> = {};
                  for (const [ck, cVal] of Object.entries(rowObj)) {
                    rowValues[colIndexToLetter(Number(ck))] = cVal?.v;
                  }

                  if (dd.mode === 'chart') {
                    const targetChart =
                      charts.find((ch) => ch.id === dd.target || ch.title === dd.target) ?? charts[0];
                    if (targetChart) {
                      templateService.addOrUpdateChart(unitId, {
                        ...targetChart,
                        activeFilterCategory: String(box.rawValue ?? ''),
                      });
                      setDrillToast(`已联动筛选页内图表【${targetChart.title}】：${String(box.rawValue ?? '')}`);
                      setTimeout(() => setDrillToast(null), 2600);
                      return;
                    }
                  }

                  ioService.triggerDrillDown({
                    unitId,
                    sheetId,
                    row: box.row,
                    col: box.col,
                    cellRef: cellCoordsToA1(box.row, box.col),
                    cellValue: box.rawValue,
                    config: dd,
                    rowValues,
                  });
                  setDrillToast(
                    `已触发报表钻取 [${dd.mode}] -> ${dd.target}（参数值：${String(box.rawValue ?? '')}）`
                  );
                  setTimeout(() => setDrillToast(null), 2800);
                }}
                style={{
                  position: 'absolute',
                  right: 2,
                  top: 2,
                  border: '1px solid #D2DAFA',
                  background: '#F3F5FF',
                  color: '#2C53F1',
                  borderRadius: 4,
                  fontSize: 10,
                  lineHeight: 1,
                  padding: '2px 4px',
                  cursor: 'pointer',
                  pointerEvents: 'auto',
                  fontWeight: 600,
                }}
              >
                ↗
              </button>
            )}
          </div>
        );
      })}

      {/* Floating Interactive Charts Layer */}
      {charts.map((ch) => {
        const linkedPivotCfg = ch.pivotId
          ? resolveOverlayPivotConfigForChart(
              ch,
              overlayState.metadata.pivots,
              overlayState.metadata.pivotSources
            )
          : undefined;
        const pivotFieldBadges =
          ch.pivotId && workbook
            ? extractPivotChartFieldBadges(workbook, sheetId, linkedPivotCfg)
            : undefined;
        const applyOverlayHierarchyCollapse = (collapsed: boolean) => {
          if (!workbook || !linkedPivotCfg) return;
          const rows =
            linkedPivotCfg.rowFields && linkedPivotCfg.rowFields.length > 0
              ? linkedPivotCfg.rowFields
              : (linkedPivotCfg.rowDimCols ?? []);
          if (rows.length === 0) return;
          const firstToken =
            typeof rows[0] === 'number' ? `src_field_${rows[0]}` : String(rows[0]);
          const nextPivotCfg: ISheetPivotConfig = {
            ...linkedPivotCfg,
            proOptions: {
              ...(linkedPivotCfg.proOptions ?? {}),
              hierarchyCollapse: collapsed
                ? {
                    collapsedFields: { [firstToken]: true },
                    collapsedItems: {},
                    ...(rows.length > 1 ? { categoryLevelFieldId: firstToken } : {}),
                  }
                : {
                    collapsedFields: {},
                    collapsedItems: {},
                  },
            },
          };
          const prevMeta = templateService.getTemplateMetadata(unitId);
          const nextPivots = [...(prevMeta.pivots ?? [])];
          const pIdx = nextPivots.findIndex(
            (p) => p.id === nextPivotCfg.id || p.targetSheetId === nextPivotCfg.id
          );
          if (pIdx >= 0) nextPivots[pIdx] = nextPivotCfg;
          else nextPivots.push(nextPivotCfg);
          templateService.setTemplateMetadata(unitId, {
            ...prevMeta,
            pivots: nextPivots,
          });
          const resolvedData = computeOverlayPivotResolvedData(workbook, sheetId, nextPivotCfg);
          const siblingCharts = templateService.getCharts(unitId).filter((c) => {
            const cSpec = (c.proSpec as Record<string, any> | undefined) ?? {};
            return (
              c.id === ch.id ||
              (nextPivotCfg.id &&
                (c.pivotId === nextPivotCfg.id || cSpec.pivotTableId === nextPivotCfg.id))
            );
          });
          for (const targetCh of siblingCharts) {
            templateService.addOrUpdateChart(unitId, {
              ...targetCh,
              proSpec: {
                ...((targetCh.proSpec as Record<string, any> | undefined) ?? {}),
                pivotResolvedData: resolvedData,
              },
            });
          }
        };
        return (
          <FloatingChartCard
            key={ch.id}
            chart={{
              ...ch,
              left: ch.left - overlayState.scrollX,
              top: ch.top - overlayState.scrollY,
            }}
            data={resolveSheetChartData(sheetCfg, ch, overlayState.workbookSnapshot)}
            pivotFieldBadges={pivotFieldBadges}
            onExpandHierarchy={() => applyOverlayHierarchyCollapse(false)}
            onCollapseHierarchy={() => applyOverlayHierarchyCollapse(true)}
            customRenderer={ioAdapter.renderChart}
            onMove={(nextVisL, nextVisT) => {
              templateService.addOrUpdateChart(unitId, {
                ...ch,
                left: nextVisL + overlayState.scrollX,
                top: nextVisT + overlayState.scrollY,
              });
            }}
            onRemove={() => templateService.removeChart(unitId, ch.id)}
            onClearFilter={() =>
              templateService.addOrUpdateChart(unitId, {
                ...ch,
                activeFilterCategory: undefined,
              })
            }
            onSelectSeriesItem={(item) => {
              const nextFilter =
                ch.activeFilterCategory === item.category ? undefined : item.category;
              // Apply in-page filter linkage to sibling charts on the same sheet (or target chart)
              const siblingCharts = charts.filter((other) => other.id !== ch.id);
              if (siblingCharts.length > 0) {
                for (const sib of siblingCharts) {
                  templateService.addOrUpdateChart(unitId, {
                    ...sib,
                    activeFilterCategory: nextFilter,
                  });
                }
              } else {
                templateService.addOrUpdateChart(unitId, {
                  ...ch,
                  activeFilterCategory: nextFilter,
                });
              }

              ioService.triggerDrillDown({
                unitId,
                sheetId,
                row: item.index,
                col: 0,
                cellRef: ch.categoryRange,
                cellValue: item.category,
                config: ch.drillDown ?? {
                  mode: 'chart',
                  target: ch.id,
                  paramName: 'category',
                },
                rowValues: {
                  category: item.category,
                  seriesName: item.seriesName,
                  value: item.value,
                },
              });
              setDrillToast(
                nextFilter
                  ? `图表联动筛选：${item.category}（${item.seriesName}: ${item.value}）`
                  : `已取消图表筛选`
              );
              setTimeout(() => setDrillToast(null), 2600);
            }}
          />
        );
      })}

      {/* Compact Row & Column Outline Gutter Bar (Level Quick-Jump Buttons + Span Brackets + +/- Badges) */}
      {(overlayState.maxRowOutlineLevel > 0 || overlayState.maxColOutlineLevel > 0) && (
        <div
          style={{
            position: 'absolute',
            left: 4,
            top: 4,
            display: 'flex',
            alignItems: 'center',
            gap: 3,
            padding: '2px 5px',
            borderRadius: 5,
            background: 'rgba(249, 250, 251, 0.95)',
            border: '1px solid #D2DAFA',
            pointerEvents: 'auto',
            zIndex: 23,
          }}
        >
          {overlayState.maxRowOutlineLevel > 0 && (
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 2 }}>
              <span style={{ fontSize: 9.5, color: '#4E5565', fontWeight: 600 }}>行级</span>
              {Array.from({ length: overlayState.maxRowOutlineLevel + 1 }, (_, i) => i + 1).map(
                (lvl) => (
                  <button
                    key={`rlvl-${lvl}`}
                    type="button"
                    title={`展开行大纲至第 ${lvl} 级`}
                    onClick={(e) => {
                      e.stopPropagation();
                      commandService.syncExecuteCommand(ExpandSheetOutlineToLevelCommand.id, {
                        unitId,
                        sheetId,
                        dimension: 'row',
                        maxVisibleLevel: lvl,
                      });
                    }}
                    style={{
                      width: 15,
                      height: 15,
                      borderRadius: 3,
                      border: '1px solid #CBD5E1',
                      background: '#FFFFFF',
                      color: '#1B1C1F',
                      fontSize: 9.5,
                      fontWeight: 700,
                      padding: 0,
                      cursor: 'pointer',
                    }}
                  >
                    {lvl}
                  </button>
                )
              )}
            </span>
          )}
          {overlayState.maxColOutlineLevel > 0 && (
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 2, marginLeft: 4 }}>
              <span style={{ fontSize: 9.5, color: '#4E5565', fontWeight: 600 }}>列级</span>
              {Array.from({ length: overlayState.maxColOutlineLevel + 1 }, (_, i) => i + 1).map(
                (lvl) => (
                  <button
                    key={`clvl-${lvl}`}
                    type="button"
                    title={`展开列大纲至第 ${lvl} 级`}
                    onClick={(e) => {
                      e.stopPropagation();
                      commandService.syncExecuteCommand(ExpandSheetOutlineToLevelCommand.id, {
                        unitId,
                        sheetId,
                        dimension: 'column',
                        maxVisibleLevel: lvl,
                      });
                    }}
                    style={{
                      width: 15,
                      height: 15,
                      borderRadius: 3,
                      border: '1px solid #CBD5E1',
                      background: '#FFFFFF',
                      color: '#1B1C1F',
                      fontSize: 9.5,
                      fontWeight: 700,
                      padding: 0,
                      cursor: 'pointer',
                    }}
                  >
                    {lvl}
                  </button>
                )
              )}
            </span>
          )}
          <button
            type="button"
            title="新增行分组 (AddSheetOutlineGroupCommand)"
            onClick={(e) => {
              e.stopPropagation();
              commandService.syncExecuteCommand(AddSheetOutlineGroupCommand.id, {
                unitId,
                sheetId,
                dimension: 'row',
                startIndex: 1,
                endIndex: 3,
              });
            }}
            style={{
              height: 15,
              borderRadius: 3,
              border: '1px solid #D2DAFA',
              background: '#F3F5FF',
              color: '#2C53F1',
              fontSize: 9.5,
              fontWeight: 600,
              padding: '0 4px',
              cursor: 'pointer',
            }}
          >
            +组
          </button>
        </div>
      )}

      {/* Row & Column Outline Span Brackets + +/- Toggle Pills */}
      {outlinePills.map(({ outline, left, top, spanSize }) => (
        <React.Fragment key={outline.id}>
          {!outline.collapsed && spanSize > 20 && (
            <div
              style={{
                position: 'absolute',
                left: outline.dimension === 'row' ? left + 7 : left + 16,
                top: outline.dimension === 'row' ? top + 28 : top + 7,
                width: outline.dimension === 'row' ? 4 : Math.max(4, spanSize - 18),
                height: outline.dimension === 'row' ? Math.max(4, spanSize - 18) : 4,
                borderLeft: outline.dimension === 'row' ? '2px solid #93C5FD' : undefined,
                borderBottom: outline.dimension === 'row' ? '2px solid #93C5FD' : undefined,
                borderTop: outline.dimension === 'column' ? '2px solid #93C5FD' : undefined,
                borderRight: outline.dimension === 'column' ? '2px solid #93C5FD' : undefined,
                pointerEvents: 'none',
                zIndex: 21,
              }}
            />
          )}
          <button
            type="button"
            title={`${outline.dimension === 'row' ? '行' : '列'}分级组合 L${outline.level} (${outline.startIndex + 1}-${outline.endIndex + 1})`}
            onClick={(e) => {
              e.stopPropagation();
              commandService.syncExecuteCommand(ToggleSheetOutlineCollapseCommand.id, {
                unitId,
                outlineId: outline.id,
              });
            }}
            style={{
              position: 'absolute',
              left,
              top: outline.dimension === 'row' ? top + 24 : top,
              width: 16,
              height: 16,
              borderRadius: 4,
              border: '1px solid #D2DAFA',
              background: outline.collapsed ? '#F3F5FF' : '#FFFFFF',
              color: '#2C53F1',
              fontSize: 11,
              fontWeight: 700,
              lineHeight: 1,
              padding: 0,
              cursor: 'pointer',
              pointerEvents: 'auto',
              zIndex: 22,
            }}
          >
            {outline.collapsed ? '+' : '-'}
          </button>
        </React.Fragment>
      ))}

      {/* Formula-Backed Floating Shapes Layer (Selection + 8-Way Resize + Rotation + Connector Snapping) */}
      {shapes.map((sh) => (
        <FloatingShapeCard
          key={sh.id}
          rawShape={sh}
          allShapes={shapes}
          scrollX={overlayState.scrollX}
          scrollY={overlayState.scrollY}
          selected={selectedShapeId === sh.id}
          shape={{
            ...sh,
            left: sh.left - overlayState.scrollX,
            top: sh.top - overlayState.scrollY,
          }}
          displayText={resolveShapeDisplayText(sheetCfg, sh)}
          onSelect={() => setSelectedShapeId(sh.id)}
          onUpdate={(nextShape) => {
            commandService.syncExecuteCommand(UpdateSheetShapeCommand.id, {
              unitId,
              shape: nextShape,
            });
          }}
          onRemove={() => {
            if (selectedShapeId === sh.id) setSelectedShapeId(null);
            commandService.syncExecuteCommand(RemoveSheetShapeCommand.id, {
              unitId,
              shapeId: sh.id,
            });
          }}
        />
      ))}

      {/* Interactive Slicer Cards Layer */}
      {slicers.map((sl) => {
        const itemsRes = extractSlicerMemberItems(sheetCfg, sl);
        return (
          <FloatingSlicerCard
            key={sl.id}
            slicer={{
              ...sl,
              left: sl.left - overlayState.scrollX,
              top: sl.top - overlayState.scrollY,
            }}
            allItems={itemsRes.items}
            totalCount={itemsRes.total}
            searchPlaceholder={t('yudaoSheets.overlay.slicerSearchPlaceholder')}
            clearFilterTitle={t('yudaoSheets.overlay.slicerClearFilterTitle')}
            emptyHint={t('yudaoSheets.overlay.slicerEmptyHint')}
            onMove={(nextVisL, nextVisT) => {
              commandService.syncExecuteCommand(AddOrUpdateSheetSlicerCommand.id, {
                unitId,
                slicer: {
                  ...sl,
                  left: nextVisL + overlayState.scrollX,
                  top: nextVisT + overlayState.scrollY,
                },
              });
            }}
            onRemove={() => {
              commandService.syncExecuteCommand(RemoveSheetSlicerCommand.id, {
                unitId,
                slicerId: sl.id,
              });
            }}
            onChangeSelection={(selectedValues, selectionMode) => {
              commandService.syncExecuteCommand(ApplySheetSlicerSelectionCommand.id, {
                unitId,
                slicerId: sl.id,
                selectedValues,
                selectionMode,
              });
            }}
          />
        );
      })}

      {/* Interactive Date Timeline Cards Layer */}
      {timelines.map((tl) => (
        <FloatingTimelineCard
          key={tl.id}
          timeline={{
            ...tl,
            left: tl.left - overlayState.scrollX,
            top: tl.top - overlayState.scrollY,
          }}
          buckets={extractTimelineBuckets(sheetCfg, tl)}
          clearFilterTitle={t('yudaoSheets.overlay.timelineClearFilterTitle')}
          emptyBucketsHint={t('yudaoSheets.overlay.timelineEmptyBucketsHint')}
          granularityLabels={{
            YEAR: t('yudaoSheets.overlay.granularityYear'),
            QUARTER: t('yudaoSheets.overlay.granularityQuarter'),
            MONTH: t('yudaoSheets.overlay.granularityMonth'),
            DAY: t('yudaoSheets.overlay.granularityDay'),
          }}
          onMove={(nextVisL, nextVisT) => {
            commandService.syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
              unitId,
              timeline: {
                ...tl,
                left: nextVisL + overlayState.scrollX,
                top: nextVisT + overlayState.scrollY,
              },
            });
          }}
          onRemove={() => {
            commandService.syncExecuteCommand(RemoveSheetTimelineCommand.id, {
              unitId,
              timelineId: tl.id,
            });
          }}
          onUpdateGranularity={(granularity) => {
            commandService.syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
              unitId,
              timeline: {
                ...tl,
                granularity,
              },
            });
          }}
          onApplyFilter={(startDate, endDate) => {
            commandService.syncExecuteCommand(ApplySheetTimelineFilterCommand.id, {
              unitId,
              timelineId: tl.id,
              startDate,
              endDate,
            });
          }}
        />
      ))}
    </div>
  );
};
