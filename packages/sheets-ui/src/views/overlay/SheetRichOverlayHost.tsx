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
        lineColor: '#0f172a',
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

const BuiltinSvgChart: React.FC<{
  chart: ISheetFloatingChart;
  data: ISheetResolvedChartData;
}> = ({ chart, data }) => {
  const palette = chart.palette ?? ['#2563eb', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899', '#06b6d4'];
  const vals = data.series[0]?.values ?? [];
  const cats = data.categories;
  const maxVal = Math.max(1, ...vals.map((v) => Math.abs(v)));

  if (chart.chartType === 'pie' || chart.chartType === 'doughnut') {
    const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    let accAngle = -Math.PI / 2;
    const cx = 75;
    const cy = 68;
    const r = 48;
    const slices = vals.map((v, i) => {
      const ratio = Math.max(0, v) / total;
      const start = accAngle;
      const end = accAngle + ratio * Math.PI * 2;
      accAngle = end;
      const x1 = cx + r * Math.cos(start);
      const y1 = cy + r * Math.sin(start);
      const x2 = cx + r * Math.cos(end);
      const y2 = cy + r * Math.sin(end);
      const largeArc = ratio > 0.5 ? 1 : 0;
      const d =
        ratio >= 0.999
          ? `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
          : `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
      return <path key={i} d={d} fill={palette[i % palette.length]} stroke="#fff" strokeWidth={1.2} />;
    });

    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        {slices}
        {chart.chartType === 'doughnut' && <circle cx={cx} cy={cy} r={24} fill="#ffffff" />}
        {cats.slice(0, 5).map((c, i) => (
          <g key={i} transform={`translate(142, ${22 + i * 22})`}>
            <rect width={10} height={10} rx={2} fill={palette[i % palette.length]} />
            <text x={15} y={9} fontSize={10} fill="#334155">
              {c.slice(0, 8)} ({vals[i] ?? 0})
            </text>
          </g>
        ))}
      </svg>
    );
  }

  if (chart.chartType === 'gauge') {
    const first = vals[0] ?? 0;
    const sum = vals.reduce((a, b) => a + b, 0);
    const pct = Math.min(1, Math.max(0, sum > 0 ? first / sum : 0.72));
    const endAngle = Math.PI + pct * Math.PI;
    const x2 = 130 + 54 * Math.cos(endAngle);
    const y2 = 104 + 54 * Math.sin(endAngle);
    return (
      <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
        <path d="M 76 104 A 54 54 0 0 1 184 104" fill="none" stroke="#e2e8f0" strokeWidth={14} strokeLinecap="round" />
        <path
          d={`M 76 104 A 54 54 0 0 1 ${x2.toFixed(1)} ${y2.toFixed(1)}`}
          fill="none"
          stroke="#2563eb"
          strokeWidth={14}
          strokeLinecap="round"
        />
        <text x={130} y={98} textAnchor="middle" fontSize={18} fontWeight={800} fill="#0f172a">
          {Math.round(pct * 100)}%
        </text>
        <text x={130} y={120} textAnchor="middle" fontSize={10} fill="#64748b">
          总计: {Math.round(sum * 100) / 100}
        </text>
      </svg>
    );
  }

  if (chart.chartType === 'line' || chart.chartType === 'area') {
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
        <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#cbd5e1" />
        {chart.chartType === 'area' && areaPath && <path d={areaPath} fill="rgba(37,99,235,0.16)" />}
        {poly && <polyline fill="none" stroke="#2563eb" strokeWidth={2.2} points={poly} />}
        {pts.map((p, i) => (
          <g key={i}>
            <circle cx={p.x} cy={p.y} r={3.2} fill="#2563eb" />
            <text x={p.x} y={oy + plotH + 14} textAnchor="middle" fontSize={9} fill="#64748b">
              {(cats[i] ?? '').slice(0, 5)}
            </text>
          </g>
        ))}
      </svg>
    );
  }

  // Default Bar / StackedBar / DualAxis / Funnel
  const plotW = 220;
  const plotH = 88;
  const ox = 26;
  const oy = 18;
  const count = Math.max(1, vals.length);
  const slotW = plotW / count;
  const barW = Math.min(28, Math.max(8, slotW * 0.56));

  return (
    <svg viewBox="0 0 260 136" style={{ width: '100%', height: '100%', display: 'block' }}>
      <line x1={ox} y1={oy + plotH} x2={ox + plotW} y2={oy + plotH} stroke="#cbd5e1" />
      {vals.map((v, i) => {
        const bh = Math.max(2, (Math.max(0, v) / maxVal) * plotH);
        const bx = ox + i * slotW + (slotW - barW) / 2;
        const by = oy + plotH - bh;
        return (
          <g key={i}>
            <rect x={bx} y={by} width={barW} height={bh} rx={3} fill={palette[i % palette.length]} />
            <text x={bx + barW / 2} y={Math.max(11, by - 3)} textAnchor="middle" fontSize={8.5} fill="#334155">
              {Math.round(v * 10) / 10}
            </text>
            <text x={bx + barW / 2} y={oy + plotH + 14} textAnchor="middle" fontSize={9} fill="#64748b">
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
  customRenderer?: ISheetIoAdapterRenderFn;
}> = ({ chart, data, onMove, onRemove, onClearFilter, customRenderer }) => {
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
        background: 'rgba(255,255,255,0.97)',
        border: '1px solid #93c5fd',
        borderRadius: 10,
        boxShadow: '0 8px 24px rgba(15,23,42,0.14)',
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
          padding: '5px 10px',
          background: 'linear-gradient(90deg, #eff6ff, #f8fafc)',
          borderBottom: '1px solid #e2e8f0',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          cursor: 'move',
          fontSize: 11.5,
          fontWeight: 700,
          color: '#1e3a8a',
        }}
      >
        <span>
          📊 {chart.title}{' '}
          <code style={{ fontSize: 10, color: '#64748b', fontWeight: 500 }}>({chart.valueRange})</code>
        </span>
        <span style={{ display: 'inline-flex', gap: 6, alignItems: 'center' }}>
          {chart.activeFilterCategory && (
            <button
              type="button"
              onClick={onClearFilter}
              style={{
                border: '1px solid #93c5fd',
                background: '#dbeafe',
                color: '#1d4ed8',
                fontSize: 10,
                borderRadius: 4,
                padding: '1px 5px',
                cursor: 'pointer',
              }}
            >
              筛选:{chart.activeFilterCategory} ✕
            </button>
          )}
          <button
            type="button"
            onClick={onRemove}
            title="移除浮动图表"
            style={{
              border: 'none',
              background: 'transparent',
              color: '#64748b',
              cursor: 'pointer',
              fontSize: 12,
              lineHeight: 1,
            }}
          >
            ✕
          </button>
        </span>
      </div>
      <div ref={hostRef} style={{ flex: 1, minHeight: 0, padding: '4px 6px' }}>
        {!customRenderer && <BuiltinSvgChart chart={chart} data={data} />}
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
    const color = spark.color || '#2563eb';
    const negColor = spark.negativeColor || '#ef4444';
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
        <polyline fill="none" stroke={color} strokeWidth={2} points={pts} />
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
              borderLeft: '1.5px dashed #10b981',
              pointerEvents: 'none',
              zIndex: 8,
            }}
          >
            <span
              style={{
                position: 'absolute',
                top: 4,
                right: 4,
                background: 'rgba(16,185,129,0.14)',
                color: '#047857',
                border: '1px solid rgba(16,185,129,0.4)',
                borderRadius: 4,
                fontSize: 9.5,
                fontWeight: 700,
                padding: '1px 5px',
                whiteSpace: 'nowrap',
              }}
            >
              ✂ 打印分页边界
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
            background: '#0f172a',
            color: '#fff',
            fontSize: 12,
            padding: '6px 12px',
            borderRadius: 8,
            boxShadow: '0 6px 18px rgba(0,0,0,0.2)',
            pointerEvents: 'auto',
            zIndex: 40,
          }}
        >
          🔗 {drillToast}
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
              background: hasOpaqueMedia ? '#ffffff' : undefined,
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
                      <line x1="0" y1="0" x2="100" y2="55" stroke="#64748b" strokeWidth="1.4" />
                      <line x1="0" y1="0" x2="55" y2="100" stroke="#64748b" strokeWidth="1.4" />
                    </>
                  ) : (
                    <line x1="0" y1="0" x2="100" y2="100" stroke="#64748b" strokeWidth="1.4" />
                  )}
                </svg>
                {diag.type === 'double' || diagParts.length >= 3 ? (
                  <>
                    <span style={{ position: 'absolute', top: 2, right: 4, fontSize: 10.5, fontWeight: 600, color: '#1e293b' }}>
                      {diagParts[2] ?? ''}
                    </span>
                    <span style={{ position: 'absolute', bottom: 2, right: 4, fontSize: 10, fontWeight: 600, color: '#334155' }}>
                      {diagParts[1] ?? ''}
                    </span>
                    <span style={{ position: 'absolute', bottom: 2, left: 4, fontSize: 10.5, fontWeight: 600, color: '#1e293b' }}>
                      {diagParts[0] ?? ''}
                    </span>
                  </>
                ) : (
                  <>
                    <span style={{ position: 'absolute', top: 2, right: 5, fontSize: 11, fontWeight: 600, color: '#1e293b' }}>
                      {diagParts[1] ?? ''}
                    </span>
                    <span style={{ position: 'absolute', bottom: 2, left: 5, fontSize: 11, fontWeight: 600, color: '#1e293b' }}>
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
                  border: '1px solid #7dd3fc',
                  background: 'rgba(224,242,254,0.92)',
                  color: '#0369a1',
                  borderRadius: 4,
                  fontSize: 10,
                  lineHeight: 1,
                  padding: '2px 4px',
                  cursor: 'pointer',
                  pointerEvents: 'auto',
                  fontWeight: 700,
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
        />
      ))}
    </div>
  );
};
