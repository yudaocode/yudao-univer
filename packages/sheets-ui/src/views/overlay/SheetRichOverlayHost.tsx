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
  cellCoordsToA1,
  colIndexToLetter,
  getCellYudaoMeta,
  hasCellPlaceholder,
  type ISheetCellYudaoMeta,
  type ISheetFloatingChart,
  ISheetIoService,
  type ISheetResolvedChartData,
  ISheetTemplateService,
  parseA1Range,
  renderIndustrialBarcodeDataUri,
  resolveSheetChartData,
} from '@yudao/univer-sheets';
import JsBarcode from 'jsbarcode';
import QRCode from 'qrcode';
import React, { useEffect, useMemo, useRef, useState } from 'react';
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
}

const QrCellImage: React.FC<{ text: string; size: number }> = ({ text, size }) => {
  const [src, setSrc] = useState('');
  useEffect(() => {
    let cancelled = false;
    QRCode.toDataURL(text || 'EMPTY', { margin: 0, width: Math.max(48, Math.round(size * 2)) })
      .then((url) => {
        if (!cancelled) setSrc(url);
      })
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, [text, size]);

  if (!src) return null;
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
}> = ({ text, height, format = 'CODE128' }) => {
  const svgRef = useRef<SVGSVGElement | null>(null);
  const is2dOrGs1 = format === 'GS1_128' || format === 'DATAMATRIX' || format === 'PDF417';

  useEffect(() => {
    if (is2dOrGs1 || !svgRef.current || !text) return;
    const draw = (fmt: string) => {
      JsBarcode(svgRef.current!, text, {
        format: fmt,
        displayValue: false,
        margin: 0,
        width: 1.3,
        height: Math.max(16, height - 6),
        background: 'transparent',
        lineColor: '#1B1C1F',
      });
    };
    try {
      draw(format);
    } catch {
      try {
        draw('CODE128');
      } catch {
        // Ignore invalid barcode characters
      }
    }
  }, [text, height, format, is2dOrGs1]);

  if (is2dOrGs1) {
    const uri = renderIndustrialBarcodeDataUri(text || '00', format, {
      height: Math.max(16, Math.round(height - 4)),
    });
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
  }

  return <svg ref={svgRef} style={{ maxWidth: '94%', maxHeight: '90%', display: 'block' }} />;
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

  if (cType === 'radar') {
    const count = Math.max(3, vals.length);
    const cx = 130;
    const cy = 70;
    const rMax = 46;
    const dataPoly = Array.from({ length: count }, (_, i) => {
      const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
      const rad = (Math.max(0, vals[i] ?? 0) / maxVal) * rMax;
      return `${(cx + rad * Math.cos(ang)).toFixed(1)},${(cy + rad * Math.sin(ang)).toFixed(1)}`;
    }).join(' ');

    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        {[0.35, 0.7, 1].map((ratio, rIdx) => {
          const ringPts = Array.from({ length: count }, (_, i) => {
            const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
            return `${(cx + rMax * ratio * Math.cos(ang)).toFixed(1)},${(cy + rMax * ratio * Math.sin(ang)).toFixed(1)}`;
          }).join(' ');
          return <polygon key={rIdx} points={ringPts} fill="none" stroke="#E3E5EA" strokeWidth={0.8} />;
        })}
        <polygon points={dataPoly} fill="rgba(44, 83, 241, 0.14)" stroke={primaryColor} strokeWidth={1.8} />
        {Array.from({ length: count }, (_, i) => {
          const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
          const v = vals[i] ?? 0;
          const rad = (Math.max(0, v) / maxVal) * rMax;
          const px = cx + rad * Math.cos(ang);
          const py = cy + rad * Math.sin(ang);
          const lx = cx + (rMax + 14) * Math.cos(ang);
          const ly = cy + (rMax + 11) * Math.sin(ang);
          return (
            <g key={i} style={{ cursor: 'pointer' }} onClick={() => fireSelect(i, v)}>
              <circle cx={px} cy={py} r={2.8} fill={primaryColor} />
              <text x={lx} y={ly} textAnchor="middle" fontSize={8.5} fill="#4E5565">
                {(cats[i] ?? `维${i + 1}`).slice(0, 5)}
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

const FloatingChartCard: React.FC<{
  chart: ISheetFloatingChart;
  data: ISheetResolvedChartData;
  onMove: (left: number, top: number) => void;
  onRemove: () => void;
  onClearFilter: () => void;
  onSelectSeriesItem?: (item: IChartItemClickPayload) => void;
  customRenderer?: ISheetIoAdapterRenderFn;
}> = ({ chart, data, onMove, onRemove, onClearFilter, onSelectSeriesItem, customRenderer }) => {
  const hostRef = useRef<HTMLDivElement | null>(null);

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

export const SheetRichOverlayHost: React.FC = () => {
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
    let scrollSub: { unsubscribe(): void } | undefined;
    let skelSub: { unsubscribe(): void } | undefined;
    try {
      const scrollMgr = renderUnit?.with(SheetScrollManagerService);
      scrollSub = scrollMgr?.validViewportScrollInfo$.subscribe(() => setTick((v) => v + 1));
      const skelMgr = renderUnit?.with(SheetSkeletonManagerService);
      skelSub = skelMgr?.currentSkeleton$.subscribe(() => setTick((v) => v + 1));
    } catch {
      // Render unit may initialize asynchronously
    }

    const onResize = () => setTick((v) => v + 1);
    window.addEventListener('resize', onResize);
    const initTimer = setTimeout(() => setTick((v) => v + 1), 180);

    return () => {
      disp.dispose();
      scrollSub?.unsubscribe();
      skelSub?.unsubscribe();
      window.removeEventListener('resize', onResize);
      clearTimeout(initTimer);
    };
  }, [workbook, commandService, renderManagerService]);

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

    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj || sheetCfg.rowData?.[r]?.hd === 1) continue;
      for (const [ck, rawCell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(ck);
        const cell = rawCell as Nullable<ICellData>;
        if (Number.isNaN(c) || !cell) continue;
        const meta = getCellYudaoMeta(cell);
        if (!meta) continue;

        const hasVisual =
          Boolean(meta.diagonal) ||
          Boolean(meta.sparkline) ||
          Boolean(meta.drillDown) ||
          (meta.renderType &&
            (meta.renderType === 'qrcode' || meta.renderType === 'barcode' || meta.renderType === 'image') &&
            cell.v != null &&
            String(cell.v).trim() !== '' &&
            !hasCellPlaceholder(cell.v));

        if (!hasVisual) continue;

        // Default `header = true` includes `rowHeaderW` / `colHeaderH` in `startX` / `startY`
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
          key: `${r}_${c}`,
          row: r,
          col: c,
          left,
          top,
          width,
          height,
          rawValue: cell.v,
          meta,
        });
      }
    }

    const metadata = templateService.getTemplateMetadata(unitId);
    const activeSheetId = sheet.getSheetId();
    const charts = (metadata.charts ?? []).filter(
      (ch) => !ch.sheetId || ch.sheetId === activeSheetId
    );

    const printOrientation = metadata.printConfig?.paperOrientation ?? 'A4_LANDSCAPE';
    const showPageBreakLines =
      features.printTemplate && metadata.printConfig?.showPageBreakLines !== false;
    const pageWidthPx =
      printOrientation === 'A4_PORTRAIT'
        ? 680
        : printOrientation === 'A3_LANDSCAPE'
          ? 1360
          : printOrientation === 'INVOICE_240_140' || printOrientation === 'INVOICE_240_93'
            ? 820
            : 980;
    const pageBreakX = (pageWidthPx - vpScrollXY.x) * scaleX;

    return {
      unitId,
      sheetId: activeSheetId,
      sheetCfg,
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
      overlayBackgroundUrl: metadata.printConfig?.overlayBackgroundUrl ?? '',
      showPageBreakLines,
      pageBreakX,
      printOrientation,
    };
  }, [
    workbook,
    features.datasetBinding,
    features.printTemplate,
    tick,
    metaVersion,
    renderManagerService,
    templateService,
  ]);

  if (!overlayState) return null;

  const { viewportBox, boxes, charts, sheetCfg, unitId, sheetId, overlayBackgroundUrl } = overlayState;

  const renderSparklineNode = (box: IOverlayCellBox) => {
    const spark = box.meta.sparkline!;
    const rng = parseA1Range(spark.dataRange);
    if (!rng) return null;
    const vals: number[] = [];
    for (let r = rng.startRow; r <= rng.endRow; r++) {
      for (let c = rng.startColumn; c <= rng.endColumn; c++) {
        const n = Number(sheetCfg.cellData?.[r]?.[c]?.v ?? 0);
        vals.push(Number.isFinite(n) ? n : 0);
      }
    }
    if (vals.length === 0) return null;
    const color = spark.color || '#2C53F1';
    const negColor = spark.negativeColor || '#94A3B8';
    const min = Math.min(0, ...vals);
    const max = Math.max(1, ...vals);
    const span = max - min || 1;

    if (spark.type === 'bar' || spark.type === 'winloss') {
      const bw = Math.max(4, Math.floor(82 / vals.length) - 2);
      return (
        <svg viewBox="0 0 96 24" style={{ width: '92%', height: '78%' }}>
          {vals.map((v, i) => {
            const x = 6 + i * (bw + 2);
            if (spark.type === 'winloss') {
              return (
                <rect
                  key={i}
                  x={x}
                  y={v >= 0 ? 4 : 13}
                  width={bw}
                  height={8}
                  rx={1}
                  fill={v >= 0 ? color : negColor}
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
                fill={v >= 0 ? color : negColor}
              />
            );
          })}
        </svg>
      );
    }

    const pts = vals
      .map((v, i) => {
        const x = vals.length === 1 ? 48 : 6 + (i / (vals.length - 1)) * 84;
        const y = 20 - ((v - min) / span) * 16;
        return `${x.toFixed(1)},${y.toFixed(1)}`;
      })
      .join(' ');
    return (
      <svg viewBox="0 0 96 24" style={{ width: '92%', height: '78%' }}>
        <polyline fill="none" stroke={color} strokeWidth={1.6} points={pts} />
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

      {/* Real-time Print Page-Break Dashed Guide Line (FineReport print helper parity) */}
      {overlayState.showPageBreakLines &&
        overlayState.pageBreakX > 20 &&
        overlayState.pageBreakX < viewportBox.width && (
          <div
            style={{
              position: 'absolute',
              left: overlayState.pageBreakX,
              top: 0,
              bottom: 0,
              borderLeft: '1px dashed #94A3B8',
              pointerEvents: 'none',
              zIndex: 8,
            }}
          >
            <span
              style={{
                position: 'absolute',
                top: 4,
                right: 4,
                background: '#F9FAFB',
                color: '#4E5565',
                border: '1px solid #E3E5EA',
                borderRadius: 4,
                fontSize: 9.5,
                fontWeight: 500,
                padding: '1px 5px',
                whiteSpace: 'nowrap',
              }}
            >
              打印分页边界
            </span>
          </div>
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

      {/* Rich Cell Visuals (Diagonal Headers, QRCode, Barcode, Image, Sparkline, DrillDown) */}
      {boxes.map((box) => {
        const diag = box.meta.diagonal;
        const diagParts = diag ? diag.text.split('|').map((s) => s.trim()) : [];
        const hasOpaqueMedia =
          box.meta.renderType === 'qrcode' ||
          box.meta.renderType === 'barcode' ||
          box.meta.renderType === 'image';
        return (
          <div
            key={box.key}
            style={{
              position: 'absolute',
              left: hasOpaqueMedia ? box.left + 1 : box.left,
              top: hasOpaqueMedia ? box.top + 1 : box.top,
              width: hasOpaqueMedia ? Math.max(4, box.width - 2) : box.width,
              height: hasOpaqueMedia ? Math.max(4, box.height - 2) : box.height,
              background: hasOpaqueMedia ? '#FFFFFF' : undefined,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              overflow: 'hidden',
              pointerEvents: 'none',
            }}
          >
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
              />
            )}

            {!diag && !box.meta.sparkline && box.meta.renderType === 'barcode' && (
              <BarcodeCellSvg
                text={String(box.rawValue ?? '')}
                height={box.height}
                format={box.meta.barcodeFormat}
              />
            )}

            {!diag && !box.meta.sparkline && box.meta.renderType === 'image' && (
              <img
                src={String(box.rawValue ?? '')}
                alt="cell"
                style={{ maxWidth: '94%', maxHeight: '92%', objectFit: 'contain' }}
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
      {charts.map((ch) => (
        <FloatingChartCard
          key={ch.id}
          chart={{
            ...ch,
            left: ch.left - overlayState.scrollX,
            top: ch.top - overlayState.scrollY,
          }}
          data={resolveSheetChartData(sheetCfg, ch)}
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
      ))}
    </div>
  );
};
