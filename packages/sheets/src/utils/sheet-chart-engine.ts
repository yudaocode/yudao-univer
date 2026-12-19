import type { ICellData, IObjectMatrixPrimitiveType, IRange, IWorkbookData, IWorksheetData } from '@univerjs/core';
import type {
  ISheetCategoryAxisGroup,
  ISheetChartErrorBarConfig,
  ISheetChartErrorBarsShorthand,
  ISheetChartThreeDConfig,
  ISheetChartTrendlineObject,
  ISheetFloatingChart,
  ISheetResolvedChartData,
  SheetChartLegendPosition,
  SheetChartLegendPositionInput,
  SheetChartTrendlineType,
  SheetFloatingChartType,
} from '../types/sheet-report';
import { encodeRgbPixelsToPngBytes } from './sheet-barcode-encoder';

export interface ISheetChartSvgRenderOptions {
  width?: number;
  height?: number;
}

export interface ISheetChartTypeGroup {
  category: string;
  label: string;
  options: Array<{ value: SheetFloatingChartType; label: string }>;
}

export const SHEET_CHART_TYPE_GROUPS: readonly ISheetChartTypeGroup[] = [
  {
    category: 'columnBar',
    label: '柱形与条形图 (12)',
    options: [
      { value: 'column', label: '簇状柱形图 (Column)' },
      { value: 'columnStacked', label: '堆积柱形图 (ColumnStacked)' },
      { value: 'columnPercentStacked', label: '百分比堆积柱形图 (ColumnPercentStacked)' },
      { value: 'column3d', label: '三维簇状柱形图 (Column3D)' },
      { value: 'columnStacked3d', label: '三维堆积柱形图 (ColumnStacked3D)' },
      { value: 'columnPercentStacked3d', label: '三维百分比堆积柱形图 (ColumnPercentStacked3D)' },
      { value: 'bar', label: '簇状条形图 (Bar)' },
      { value: 'barStacked', label: '堆积条形图 (BarStacked)' },
      { value: 'barPercentStacked', label: '百分比堆积条形图 (BarPercentStacked)' },
      { value: 'bar3d', label: '三维簇状条形图 (Bar3D)' },
      { value: 'barStacked3d', label: '三维堆积条形图 (BarStacked3D)' },
      { value: 'barPercentStacked3d', label: '三维百分比堆积条形图 (BarPercentStacked3D)' },
    ],
  },
  {
    category: 'lineArea',
    label: '折线与面积图 (13)',
    options: [
      { value: 'line', label: '折线图 (Line)' },
      { value: 'lineStacked', label: '堆积折线图 (LineStacked)' },
      { value: 'linePercentStacked', label: '百分比堆积折线图 (LinePercentStacked)' },
      { value: 'lineSmooth', label: '平滑折线图 (LineSmooth)' },
      { value: 'lineStackedSmooth', label: '平滑堆积折线图 (LineStackedSmooth)' },
      { value: 'linePercentStackedSmooth', label: '平滑百分比堆积折线图 (LinePercentStackedSmooth)' },
      { value: 'line3d', label: '三维折线图 (Line3D)' },
      { value: 'area', label: '面积图 (Area)' },
      { value: 'areaStacked', label: '堆积面积图 (AreaStacked)' },
      { value: 'areaPercentStacked', label: '百分比堆积面积图 (AreaPercentStacked)' },
      { value: 'area3d', label: '三维面积图 (Area3D)' },
      { value: 'areaStacked3d', label: '三维堆积面积图 (AreaStacked3D)' },
      { value: 'areaPercentStacked3d', label: '三维百分比堆积面积图 (AreaPercentStacked3D)' },
    ],
  },
  {
    category: 'pieDonut',
    label: '饼图与圆环图 (5)',
    options: [
      { value: 'pie', label: '标准饼图 (Pie)' },
      { value: 'doughnut', label: '圆环图 (Doughnut)' },
      { value: 'pieOfPie', label: '复合饼图 (PieOfPie)' },
      { value: 'barOfPie', label: '复合条饼图 (BarOfPie)' },
      { value: 'pie3d', label: '三维饼图 (Pie3D)' },
    ],
  },
  {
    category: 'xyRadarCombo',
    label: '散点、气泡、雷达与组合 (4)',
    options: [
      { value: 'scatter', label: '散点图 (Scatter)' },
      { value: 'bubble', label: '气泡图 (Bubble)' },
      { value: 'radar', label: '雷达图 (Radar)' },
      { value: 'combo', label: '双轴组合图 (Combo)' },
    ],
  },
  {
    category: 'statistical',
    label: '统计与金融分析图 (4)',
    options: [
      { value: 'histogram', label: '直方分布图 (Histogram)' },
      { value: 'boxplot', label: '箱线图 (Boxplot)' },
      { value: 'pareto', label: '帕累托图 (Pareto)' },
      { value: 'candlestick', label: 'K线蜡烛图 (Candlestick)' },
    ],
  },
  {
    category: 'hierarchicalFlow',
    label: '层级与流转图 (4)',
    options: [
      { value: 'treemap', label: '矩形树图 (Treemap)' },
      { value: 'sunburst', label: '旭日图 (Sunburst)' },
      { value: 'funnel', label: '漏斗图 (Funnel)' },
      { value: 'waterfall', label: '瀑布增减图 (Waterfall)' },
    ],
  },
  {
    category: 'relational',
    label: '关系网络与弦图 (3)',
    options: [
      { value: 'relation', label: '关系网络图 (Relation)' },
      { value: 'sankey', label: '桑基流向图 (Sankey)' },
      { value: 'chord', label: '和弦关系图 (Chord)' },
    ],
  },
  {
    category: 'matrixKpi',
    label: '热力、词云与仪表盘 (3)',
    options: [
      { value: 'heatmap', label: '矩阵热力图 (Heatmap)' },
      { value: 'wordcloud', label: '权重词云图 (WordCloud)' },
      { value: 'gauge', label: '指针仪表盘 (Gauge)' },
    ],
  },
];

export const ALL_45_SHEET_CHART_TYPES: readonly SheetFloatingChartType[] =
  SHEET_CHART_TYPE_GROUPS.flatMap((g) =>
    g.options.map((o) => o.value).filter((v) => !v.endsWith('Smooth'))
  );

export const ALL_SHEET_CHART_TYPES: readonly SheetFloatingChartType[] =
  SHEET_CHART_TYPE_GROUPS.flatMap((g) => g.options.map((o) => o.value));

const GLOBAL_CHART_THEMES_KEY = '__YUDAO_SHEETS_CHART_THEMES__';

function getGlobalChartThemeRegistry(): Map<string, Record<string, unknown>> {
  const g = globalThis as Record<string, unknown>;
  if (!(g[GLOBAL_CHART_THEMES_KEY] instanceof Map)) {
    g[GLOBAL_CHART_THEMES_KEY] = new Map<string, Record<string, unknown>>([
      ['default', { color: ['#2C53F1', '#4E5565', '#7D8698', '#31363F', '#D2DAFA', '#1B1C1F'] }],
      ['univer1', { color: ['#2563EB', '#06B6D4', '#FB7185', '#FACC15', '#8B5CF6', '#38BDF8'] }],
      ['univer2', { color: ['#1D4ED8', '#F43F5E', '#0891B2', '#EAB308', '#16A34A', '#EA580C'] }],
      ['univer3', { color: ['#60A5FA', '#22D3EE', '#FDA4AF', '#FDBA74', '#C4B5FD', '#86EFAC'] }],
      ['univer4', { color: ['#3B82F6', '#FB7185', '#A78BFA', '#F472B6', '#93C5FD', '#FDBA74'] }],
      ['univer5', { color: ['#93C5FD', '#67E8F9', '#DDD6FE', '#FBCFE8', '#FED7AA', '#BBF7D0'] }],
      ['univer6', { color: ['#2563EB', '#E11D48', '#CA8A04', '#0891B2', '#EA580C', '#7C3AED'] }],
      ['univerGradient1', { color: ['#1E3A8A', '#1D4ED8', '#2563EB', '#3B82F6', '#60A5FA', '#93C5FD'] }],
      ['univerGradient2', { color: ['#4C1D95', '#6D28D9', '#7C3AED', '#8B5CF6', '#A78BFA', '#C4B5FD'] }],
      ['univerGradient3', { color: ['#881337', '#BE123C', '#E11D48', '#F43F5E', '#FB7185', '#FDA4AF'] }],
      ['univerGradient4', { color: ['#0C4A6E', '#0369A1', '#0284C7', '#0EA5E9', '#38BDF8', '#7DD3FC'] }],
      ['univerGradient5', { color: ['#701A75', '#A21CAF', '#C026D3', '#D946EF', '#E879F9', '#F0ABFC'] }],
      ['univerGradient6', { color: ['#134E4A', '#0F766E', '#0D9488', '#14B8A6', '#2DD4BF', '#5EEAD4'] }],
    ]);
  }
  return g[GLOBAL_CHART_THEMES_KEY] as Map<string, Record<string, unknown>>;
}

const REGISTERED_CHART_THEMES = getGlobalChartThemeRegistry();

export function registerChartTheme(name: string, theme: Record<string, unknown>): void {
  if (!name || typeof name !== 'string') return;
  REGISTERED_CHART_THEMES.set(name.trim(), theme ?? {});
}

export function getRegisteredChartTheme(name: string | undefined): Record<string, unknown> | undefined {
  if (!name) return undefined;
  const trimmed = name.trim();
  if (REGISTERED_CHART_THEMES.has(trimmed)) return REGISTERED_CHART_THEMES.get(trimmed);
  const lower = trimmed.toLowerCase();
  for (const [k, v] of REGISTERED_CHART_THEMES.entries()) {
    if (k.toLowerCase() === lower) return v;
  }
  return undefined;
}

const CHART_TYPE_NORMALIZATION_MAP: Record<string, SheetFloatingChartType> = {
  // Donut / Combination / WordCloud canonical aliases
  donut: 'doughnut',
  doughnut: 'doughnut',
  combination: 'combo',
  combo: 'combo',
  wordcloud: 'wordcloud',
  wordCloud: 'wordcloud',
  // 3D variants
  column3d: 'column3d',
  column3D: 'column3d',
  columnstacked3d: 'columnStacked3d',
  columnStacked3D: 'columnStacked3d',
  columnStacked3d: 'columnStacked3d',
  columnpercentstacked3d: 'columnPercentStacked3d',
  columnPercentStacked3D: 'columnPercentStacked3d',
  columnPercentStacked3d: 'columnPercentStacked3d',
  bar3d: 'bar3d',
  bar3D: 'bar3d',
  barstacked3d: 'barStacked3d',
  barStacked3D: 'barStacked3d',
  barStacked3d: 'barStacked3d',
  barpercentstacked3d: 'barPercentStacked3d',
  barPercentStacked3D: 'barPercentStacked3d',
  barPercentStacked3d: 'barPercentStacked3d',
  line3d: 'line3d',
  line3D: 'line3d',
  area3d: 'area3d',
  area3D: 'area3d',
  areastacked3d: 'areaStacked3d',
  areaStacked3D: 'areaStacked3d',
  areaStacked3d: 'areaStacked3d',
  areapercentstacked3d: 'areaPercentStacked3d',
  areaPercentStacked3D: 'areaPercentStacked3d',
  areaPercentStacked3d: 'areaPercentStacked3d',
  pie3d: 'pie3d',
  pie3D: 'pie3d',
  // 2D standard types
  column: 'column',
  columnstacked: 'columnStacked',
  columnStacked: 'columnStacked',
  columnpercentstacked: 'columnPercentStacked',
  columnPercentStacked: 'columnPercentStacked',
  bar: 'bar',
  barstacked: 'barStacked',
  barStacked: 'barStacked',
  barpercentstacked: 'barPercentStacked',
  barPercentStacked: 'barPercentStacked',
  line: 'line',
  linestacked: 'lineStacked',
  lineStacked: 'lineStacked',
  linepercentstacked: 'linePercentStacked',
  linePercentStacked: 'linePercentStacked',
  linesmooth: 'lineSmooth',
  lineSmooth: 'lineSmooth',
  linestackedsmooth: 'lineStackedSmooth',
  lineStackedSmooth: 'lineStackedSmooth',
  linepercentstackedsmooth: 'linePercentStackedSmooth',
  linePercentStackedSmooth: 'linePercentStackedSmooth',
  area: 'area',
  areastacked: 'areaStacked',
  areaStacked: 'areaStacked',
  areapercentstacked: 'areaPercentStacked',
  areaPercentStacked: 'areaPercentStacked',
  pie: 'pie',
  pieofpie: 'pieOfPie',
  pieOfPie: 'pieOfPie',
  barofpie: 'barOfPie',
  barOfPie: 'barOfPie',
  scatter: 'scatter',
  bubble: 'bubble',
  radar: 'radar',
  histogram: 'histogram',
  boxplot: 'boxplot',
  pareto: 'pareto',
  candlestick: 'candlestick',
  treemap: 'treemap',
  sunburst: 'sunburst',
  funnel: 'funnel',
  waterfall: 'waterfall',
  relation: 'relation',
  sankey: 'sankey',
  chord: 'chord',
  heatmap: 'heatmap',
  gauge: 'gauge',
  stackedbar: 'stackedBar',
  stackedBar: 'stackedBar',
  horizontalbar: 'horizontalBar',
  horizontalBar: 'horizontalBar',
  dualaxis: 'dualAxis',
  dualAxis: 'dualAxis',
  rose: 'rose',
};

/**
 * Normalizes official Univer `ChartTypeString` values (such as `'donut'`, `'combination'`,
 * `'wordCloud'`, `'Column3D'`, `'column3D'`, `'Bar3D'`, `'Line3D'`, `'Area3D'`, `'Pie3D'`, etc.)
 * into canonical `SheetFloatingChartType` identifiers used by the SVG and OOXML engines.
 */
export function normalizeChartTypeString(rawType: string | undefined): SheetFloatingChartType {
  if (!rawType || typeof rawType !== 'string') return 'column';
  const trimmed = rawType.trim();
  if (!trimmed) return 'column';
  const direct = CHART_TYPE_NORMALIZATION_MAP[trimmed];
  if (direct) return direct;
  const camel = trimmed.charAt(0).toLowerCase() + trimmed.slice(1);
  const byCamel = CHART_TYPE_NORMALIZATION_MAP[camel];
  if (byCamel) return byCamel;
  const lower = trimmed.toLowerCase();
  return CHART_TYPE_NORMALIZATION_MAP[lower] ?? 'column';
}

const DEFAULT_NEUTRAL_BLUE_PALETTE = [
  '#2C53F1',
  '#4E5565',
  '#7D8698',
  '#31363F',
  '#D2DAFA',
  '#1B1C1F',
];

function escapeSvg(text: string): string {
  return String(text ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getCellPrimitive(cell: ICellData | null | undefined): unknown {
  if (!cell) return undefined;
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  const ds = cell.p?.body?.dataStream;
  if (typeof ds === 'string') {
    return ds.replace(/\r\n/g, '').replace(/\r$/g, '').replace(/\r/g, '\n');
  }
  return undefined;
}

function getMergedOrDirectCellPrimitive(
  sheet: Partial<IWorksheetData> | undefined,
  row: number,
  col: number
): unknown {
  const direct = getCellPrimitive(sheet?.cellData?.[row]?.[col]);
  if (direct !== undefined && direct !== '') return direct;
  const hitMerge = sheet?.mergeData?.find(
    (m) => row >= m.startRow && row <= m.endRow && col >= m.startColumn && col <= m.endColumn
  );
  if (hitMerge) {
    return getCellPrimitive(sheet?.cellData?.[hitMerge.startRow]?.[hitMerge.startColumn]);
  }
  return direct;
}

function parseChartRange(
  rangeStr: string | undefined,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): { sheetQualifier?: string; range: IRange } {
  if (rangeStr) {
    let clean = rangeStr.trim();
    while (clean.startsWith('(') && clean.endsWith(')')) {
      clean = clean.slice(1, -1).trim();
    }
    let sheetQualifier: string | undefined;
    const sqMatch = clean.match(/^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/);
    if (sqMatch) {
      sheetQualifier =
        sqMatch[1] !== undefined ? sqMatch[1].replace(/''/g, "'") : sqMatch[2];
      clean = sqMatch[3];
    }
    const m = clean.match(/^\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/);
    if (m) {
      const toCol = (s: string) =>
        s
          .toUpperCase()
          .split('')
          .reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
      const c1 = toCol(m[1]);
      const r1 = Math.max(0, Number(m[2]) - 1);
      const c2 = m[3] ? toCol(m[3]) : c1;
      const r2 = m[4] ? Math.max(0, Number(m[4]) - 1) : r1;
      return {
        sheetQualifier,
        range: {
          startRow: Math.min(r1, r2),
          endRow: Math.max(r1, r2),
          startColumn: Math.min(c1, c2),
          endColumn: Math.max(c1, c2),
        },
      };
    }
  }

  const rowNums = Object.keys(cellData)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  if (rowNums.length === 0) {
    return { range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } };
  }
  const minR = rowNums[0];
  const maxR = rowNums[rowNums.length - 1];
  let maxC = 0;
  for (let r = minR; r <= maxR; r++) {
    for (const ck of Object.keys(cellData[r] ?? {}).map(Number)) {
      if (!Number.isNaN(ck)) maxC = Math.max(maxC, ck);
    }
  }
  return { range: { startRow: minR, endRow: maxR, startColumn: 0, endColumn: maxC } };
}

function findSheetByIdOrName(
  workbookData: Partial<IWorkbookData> | undefined,
  idOrName: string | undefined
): Partial<IWorksheetData> | undefined {
  if (!workbookData?.sheets || !idOrName) return undefined;
  if (workbookData.sheets[idOrName]) return workbookData.sheets[idOrName];
  for (const sh of Object.values(workbookData.sheets)) {
    if (sh?.name === idOrName || sh?.id === idOrName) return sh;
  }
  return undefined;
}

/**
 * Resolves `ISheetFloatingChart` data ranges against worksheet cells, honoring:
 * - `sourceSheetId` or `'Sheet1'!A2:A10` cross-sheet references (for Chart Sheets),
 * - explicit `chart.series`, `seriesOrientation === 'rows'`, `hasSeriesHeader === false`,
 * - rich-text cells (`cell.p.body.dataStream`),
 * - `plotVisibleOnly` (`true` default skips `hd === 1` rows/cols; `false` includes hidden rows/cols),
 * - `categoryFields` & `multiLevelCategoryAxis` hierarchical category labels,
 * - `activeFilterCategory` linkage filtering.
 */
export function resolveSheetChartData(
  sheet: Partial<IWorksheetData> | undefined,
  chart: ISheetFloatingChart,
  workbookData?: Partial<IWorkbookData>
): ISheetResolvedChartData {
  const pivotResolved = (
    chart.proSpec as
      | {
          pivotResolvedData?: {
            categories?: string[];
            series?: Array<{ name: string; values: number[] }>;
          };
        }
      | undefined
  )?.pivotResolvedData;
  if (
    pivotResolved &&
    Array.isArray(pivotResolved.categories) &&
    pivotResolved.categories.length > 0 &&
    Array.isArray(pivotResolved.series) &&
    pivotResolved.series.length > 0
  ) {
    let cats = [...pivotResolved.categories];
    let sers = pivotResolved.series.map((s) => ({
      name: s.name,
      values: [...s.values],
    }));
    if (chart.activeFilterCategory !== undefined) {
      const keepIdx = cats
        .map((c, idx) => (c === chart.activeFilterCategory ? idx : -1))
        .filter((idx) => idx >= 0);
      if (keepIdx.length > 0) {
        cats = keepIdx.map((idx) => cats[idx]);
        sers = sers.map((s) => ({
          name: s.name,
          values: keepIdx.map((idx) => s.values[idx] ?? 0),
        }));
      }
    }
    return { categories: cats, series: sers };
  }

  const baseSheet =
    (chart.sourceSheetId ? findSheetByIdOrName(workbookData, chart.sourceSheetId) : undefined) ??
    sheet;
  const baseCells = baseSheet?.cellData ?? {};
  const plotVisibleOnly = chart.plotVisibleOnly !== false;

  const series: Array<{ name: string; values: number[] }> = [];
  if (Array.isArray(chart.series) && chart.series.length > 0) {
    chart.series.forEach((serCfg, sIdx) => {
      const sVal = parseChartRange(serCfg.valueRange, baseCells);
      const sSheet =
        (sVal.sheetQualifier ? findSheetByIdOrName(workbookData, sVal.sheetQualifier) : undefined) ??
        baseSheet;
      const sCells = sSheet?.cellData ?? {};
      const rRng = sVal.range;
      const isRowSeries =
        (rRng.startRow === rRng.endRow && rRng.endColumn > rRng.startColumn) ||
        (rRng.startRow === rRng.endRow &&
          rRng.startColumn === rRng.endColumn &&
          chart.seriesOrientation === 'rows');

      const values: number[] = [];
      if (isRowSeries) {
        for (let c = rRng.startColumn; c <= rRng.endColumn; c++) {
          if (plotVisibleOnly && sSheet?.columnData?.[c]?.hd === 1) continue;
          const raw = Number(getCellPrimitive(sCells[rRng.startRow]?.[c]) ?? 0);
          values.push(Number.isFinite(raw) ? raw : 0);
        }
      } else {
        for (let r = rRng.startRow; r <= rRng.endRow; r++) {
          if (plotVisibleOnly && sSheet?.rowData?.[r]?.hd === 1) continue;
          const raw = Number(getCellPrimitive(sCells[r]?.[rRng.startColumn]) ?? 0);
          values.push(Number.isFinite(raw) ? raw : 0);
        }
      }

      let name: string;
      if (typeof serCfg.nameRef === 'string' && serCfg.nameRef.trim() !== '') {
        const txParsed = parseChartRange(serCfg.nameRef, sCells);
        const txSheet =
          (txParsed.sheetQualifier
            ? findSheetByIdOrName(workbookData, txParsed.sheetQualifier)
            : undefined) ?? sSheet;
        const txVal = getMergedOrDirectCellPrimitive(
          txSheet,
          txParsed.range.startRow,
          txParsed.range.startColumn
        );
        name =
          txVal != null && String(txVal) !== ''
            ? String(txVal)
            : serCfg.name || `系列${sIdx + 1}`;
      } else if (serCfg.name !== undefined && serCfg.name !== '') {
        name = serCfg.name;
      } else if (
        serCfg.nameRef === null ||
        serCfg.nameRef === '' ||
        chart.hasSeriesHeader === false
      ) {
        name = `系列${sIdx + 1}`;
      } else if (isRowSeries) {
        const hVal =
          rRng.startColumn > 0
            ? getCellPrimitive(sCells[rRng.startRow]?.[rRng.startColumn - 1])
            : undefined;
        name = hVal != null && String(hVal) !== '' ? String(hVal) : `系列${sIdx + 1}`;
      } else {
        const hVal =
          rRng.startRow > 0
            ? getCellPrimitive(sCells[rRng.startRow - 1]?.[rRng.startColumn])
            : undefined;
        name = hVal != null && String(hVal) !== '' ? String(hVal) : `系列${sIdx + 1}`;
      }

      series.push({ name, values });
    });
  } else if (
    chart.dataRange &&
    Array.isArray(chart.valueFields) &&
    chart.valueFields.length > 0
  ) {
    const parsedData = parseChartRange(chart.dataRange, baseCells);
    const dSheet =
      (parsedData.sheetQualifier
        ? findSheetByIdOrName(workbookData, parsedData.sheetQualifier)
        : undefined) ?? baseSheet;
    const dCells = dSheet?.cellData ?? {};
    const dRng = parsedData.range;
    const hasHdr = chart.hasSeriesHeader !== false && dRng.endRow > dRng.startRow;
    const startR = hasHdr ? dRng.startRow + 1 : dRng.startRow;
    for (const vfOffset of chart.valueFields) {
      if (chart.seriesOrientation === 'rows') {
        const targetR = dRng.startRow + vfOffset;
        if (targetR < dRng.startRow || targetR > dRng.endRow) continue;
        if (plotVisibleOnly && dSheet?.rowData?.[targetR]?.hd === 1) continue;
        const hasColHdr = chart.hasSeriesHeader !== false && dRng.endColumn > dRng.startColumn;
        const startC = hasColHdr ? dRng.startColumn + 1 : dRng.startColumn;
        const hdr = hasColHdr ? getCellPrimitive(dCells[targetR]?.[dRng.startColumn]) : undefined;
        const name = hdr != null && String(hdr) !== '' ? String(hdr) : `系列${series.length + 1}`;
        const values: number[] = [];
        for (let c = startC; c <= dRng.endColumn; c++) {
          if (plotVisibleOnly && dSheet?.columnData?.[c]?.hd === 1) continue;
          const raw = Number(getCellPrimitive(dCells[targetR]?.[c]) ?? 0);
          values.push(Number.isFinite(raw) ? raw : 0);
        }
        series.push({ name, values });
      } else {
        const targetC = dRng.startColumn + vfOffset;
        if (targetC < dRng.startColumn || targetC > dRng.endColumn) continue;
        if (plotVisibleOnly && dSheet?.columnData?.[targetC]?.hd === 1) continue;
        const hdr = hasHdr ? getCellPrimitive(dCells[dRng.startRow]?.[targetC]) : undefined;
        const name = hdr != null && String(hdr) !== '' ? String(hdr) : `系列${series.length + 1}`;
        const values: number[] = [];
        for (let r = startR; r <= dRng.endRow; r++) {
          if (plotVisibleOnly && dSheet?.rowData?.[r]?.hd === 1) continue;
          const raw = Number(getCellPrimitive(dCells[r]?.[targetC]) ?? 0);
          values.push(Number.isFinite(raw) ? raw : 0);
        }
        series.push({ name, values });
      }
    }
  } else {
    const parsedVal = parseChartRange(chart.valueRange, baseCells);
    const valSheet =
      (parsedVal.sheetQualifier
        ? findSheetByIdOrName(workbookData, parsedVal.sheetQualifier)
        : undefined) ?? baseSheet;
    const valCells = valSheet?.cellData ?? {};
    const valRng = parsedVal.range;

    if (chart.seriesOrientation === 'rows') {
      for (let r = valRng.startRow; r <= valRng.endRow; r++) {
        if (plotVisibleOnly && valSheet?.rowData?.[r]?.hd === 1) continue;
        const headerMaybe =
          chart.hasSeriesHeader !== false && valRng.startColumn > 0
            ? getCellPrimitive(valCells[r]?.[valRng.startColumn - 1])
            : undefined;
        const name =
          headerMaybe != null && String(headerMaybe) !== ''
            ? String(headerMaybe)
            : `系列${r - valRng.startRow + 1}`;
        const values: number[] = [];
        for (let c = valRng.startColumn; c <= valRng.endColumn; c++) {
          if (plotVisibleOnly && valSheet?.columnData?.[c]?.hd === 1) continue;
          const raw = Number(getCellPrimitive(valCells[r]?.[c]) ?? 0);
          values.push(Number.isFinite(raw) ? raw : 0);
        }
        series.push({ name, values });
      }
    } else {
      for (let c = valRng.startColumn; c <= valRng.endColumn; c++) {
        const headerMaybe =
          chart.hasSeriesHeader !== false && valRng.startRow > 0
            ? getCellPrimitive(valCells[valRng.startRow - 1]?.[c])
            : undefined;
        const name =
          headerMaybe != null && String(headerMaybe) !== ''
            ? String(headerMaybe)
            : `系列${c - valRng.startColumn + 1}`;
        const values: number[] = [];
        for (let r = valRng.startRow; r <= valRng.endRow; r++) {
          if (plotVisibleOnly && valSheet?.rowData?.[r]?.hd === 1) continue;
          const raw = Number(getCellPrimitive(valCells[r]?.[c]) ?? 0);
          values.push(Number.isFinite(raw) ? raw : 0);
        }
        series.push({ name, values });
      }
    }
  }

  const effectiveCatRangeStr =
    chart.categoryRange && chart.categoryRange.trim() !== ''
      ? chart.categoryRange
      : chart.series?.find((s) => s.categoryRange && s.categoryRange.trim() !== '')?.categoryRange ??
        chart.categoryRange;

  const isMultiLvl = Boolean(chart.multiLevelCategories ?? chart.multiLevelCategoryAxis);
  let hasMultiColOrRowCat = false;
  const categories: string[] = [];
  if (
    effectiveCatRangeStr === '' &&
    !(Array.isArray(chart.categoryFields) && chart.categoryFields.length > 0)
  ) {
    const maxLen = Math.max(0, ...series.map((s) => s.values.length));
    for (let i = 0; i < maxLen; i++) {
      categories.push(String(i + 1));
    }
  } else {
    const parsedCat = parseChartRange(effectiveCatRangeStr, baseCells);
    const catSheet =
      (parsedCat.sheetQualifier
        ? findSheetByIdOrName(workbookData, parsedCat.sheetQualifier)
        : undefined) ?? baseSheet;
    const catCells = catSheet?.cellData ?? {};
    const catRng = parsedCat.range;

    const isHorizontalCat =
      !(Array.isArray(chart.categoryFields) && chart.categoryFields.length > 0) &&
      (chart.seriesOrientation === 'rows' ||
        (catRng.startRow === catRng.endRow &&
          catRng.endColumn > catRng.startColumn &&
          !isMultiLvl));

    if (isHorizontalCat) {
      const catRowSpan = catRng.endRow - catRng.startRow + 1;
      const useHorizontalMultiLvl =
        catRowSpan > 1 &&
        (isMultiLvl ||
          (chart.multiLevelCategories !== false && chart.multiLevelCategoryAxis !== false));
      if (useHorizontalMultiLvl) hasMultiColOrRowCat = true;
      const carryRowVal = new Map<number, string>();
      for (let c = catRng.startColumn; c <= catRng.endColumn; c++) {
        if (plotVisibleOnly && catSheet?.columnData?.[c]?.hd === 1) continue;
        if (useHorizontalMultiLvl) {
          const parts: string[] = [];
          for (let r = catRng.startRow; r <= catRng.endRow; r++) {
            const raw = getMergedOrDirectCellPrimitive(catSheet, r, c);
            const txt = raw == null ? '' : String(raw).trim();
            if (txt !== '') {
              carryRowVal.set(r, txt);
              parts.push(txt);
            } else if (r < catRng.endRow && carryRowVal.has(r)) {
              parts.push(carryRowVal.get(r)!);
            }
          }
          categories.push(parts.join(' / ') || `项${c - catRng.startColumn + 1}`);
        } else {
          const v = getMergedOrDirectCellPrimitive(catSheet, catRng.startRow, c);
          categories.push(v == null || v === '' ? `项${c - catRng.startColumn + 1}` : String(v));
        }
      }
    } else {
      const catColSpan = catRng.endColumn - catRng.startColumn + 1;
      const useVerticalMultiLvl =
        catColSpan > 1 &&
        (isMultiLvl ||
          (chart.multiLevelCategories !== false && chart.multiLevelCategoryAxis !== false));
      if (useVerticalMultiLvl) hasMultiColOrRowCat = true;
      const carryColVal = new Map<number, string>();

      for (let r = catRng.startRow; r <= catRng.endRow; r++) {
        if (plotVisibleOnly && catSheet?.rowData?.[r]?.hd === 1) continue;
        if (Array.isArray(chart.categoryFields) && chart.categoryFields.length > 0) {
          const parts = chart.categoryFields.map((colIdx, fIdx) => {
            const raw = getMergedOrDirectCellPrimitive(catSheet, r, colIdx);
            const txt = raw == null ? '' : String(raw).trim();
            if (txt !== '') {
              carryColVal.set(colIdx, txt);
              return txt;
            }
            if (isMultiLvl && fIdx < chart.categoryFields!.length - 1 && carryColVal.has(colIdx)) {
              return carryColVal.get(colIdx)!;
            }
            return '';
          });
          const joined = parts.filter(Boolean).join(isMultiLvl ? ' / ' : '-');
          categories.push(joined || `项${r - catRng.startRow + 1}`);
        } else if (useVerticalMultiLvl) {
          const parts: string[] = [];
          for (let c = catRng.startColumn; c <= catRng.endColumn; c++) {
            const raw = getMergedOrDirectCellPrimitive(catSheet, r, c);
            const txt = raw == null ? '' : String(raw).trim();
            if (txt !== '') {
              carryColVal.set(c, txt);
              parts.push(txt);
            } else if (c < catRng.endColumn && carryColVal.has(c)) {
              parts.push(carryColVal.get(c)!);
            }
          }
          categories.push(parts.join(' / ') || `项${r - catRng.startRow + 1}`);
        } else {
          const v = getMergedOrDirectCellPrimitive(catSheet, r, catRng.startColumn);
          categories.push(v == null ? `项${r - catRng.startRow + 1}` : String(v));
        }
      }
    }
  }

  if (chart.activeFilterCategory) {
    const idx = categories.indexOf(chart.activeFilterCategory);
    if (idx >= 0) {
      const singleCats = [categories[idx]];
      const singleGroups = buildHierarchicalCategoryGroups(singleCats);
      return {
        categories: singleCats,
        series: series.map((s) => ({ name: s.name, values: [s.values[idx] ?? 0] })),
        ...(singleGroups.length > 0 && singleCats[0].includes(' / ')
          ? { categoryGroups: singleGroups }
          : {}),
      };
    }
  }

  const hasHierarchicalSlash = categories.some((c) => c.includes(' / '));
  const categoryGroups =
    isMultiLvl || hasMultiColOrRowCat || hasHierarchicalSlash
      ? buildHierarchicalCategoryGroups(categories)
      : undefined;

  return {
    categories,
    series,
    ...(categoryGroups && categoryGroups.length > 0 ? { categoryGroups } : {}),
  };
}

export function buildHierarchicalCategoryGroups(
  categories: ReadonlyArray<string>
): ISheetCategoryAxisGroup[] {
  const groups: ISheetCategoryAxisGroup[] = [];
  categories.forEach((rawCat, idx) => {
    const str = String(rawCat ?? '');
    const parts = str.split(' / ').map((s) => s.trim());
    const parent = parts.length >= 2 ? parts.slice(0, -1).join(' / ') : str.trim();
    const leaf = parts.length >= 2 ? parts[parts.length - 1] : str.trim();
    const prev = groups[groups.length - 1];
    if (prev && prev.label === parent && prev.endIndex === idx - 1) {
      prev.endIndex = idx;
      prev.children.push(leaf);
    } else {
      groups.push({
        label: parent,
        startIndex: idx,
        endIndex: idx,
        children: [leaf],
      });
    }
  });
  return groups;
}

interface IValueAxisTick {
  value: number;
  exp: number;
  ratio: number;
  label: string;
}

interface IValueAxisScale {
  isLog: boolean;
  logBase: number;
  minDomain: number;
  maxDomain: number;
  ticks: IValueAxisTick[];
  /** Returns normalized `[0..1]` ratio, or `null` when logarithmic scale skips `<= 0` values */
  toRatio: (val: number) => number | null;
}

function formatLogPowerTick(base: number, exp: number, value: number): string {
  if (exp >= -2 && exp <= 4 && Number.isFinite(value)) {
    return String(Math.round(value * 10000) / 10000);
  }
  return `${base}^${exp}`;
}

function buildValueAxisScale(allValues: number[], chart: ISheetFloatingChart): IValueAxisScale {
  const isLog = (chart.valueAxisScale ?? chart.yAxisScale) === 'log';
  const logBase = Math.min(1000, Math.max(2, Number(chart.valueAxisLogBase ?? chart.logBase) || 10));
  if (isLog) {
    const logFn = (v: number) => Math.log(v) / Math.log(logBase);
    const posVals = allValues.filter((v) => Number.isFinite(v) && v > 0);
    if (posVals.length === 0) {
      return {
        isLog: true,
        logBase,
        minDomain: 1,
        maxDomain: logBase,
        ticks: [
          { value: 1, exp: 0, ratio: 0, label: '1' },
          { value: logBase, exp: 1, ratio: 1, label: String(logBase) },
        ],
        toRatio: (v) => (v > 0 ? 0.5 : null),
      };
    }
    const minPos = Math.min(...posVals);
    const maxPos = Math.max(...posVals);
    const minLog = Math.floor(logFn(minPos));
    const maxLog = Math.max(minLog + 1, Math.ceil(logFn(maxPos)));
    const spanLog = maxLog - minLog;
    const expStep = Math.max(1, Math.ceil(spanLog / 4));
    const ticks: IValueAxisTick[] = [];
    for (let k = minLog; k <= maxLog; k += expStep) {
      const val = logBase ** k;
      ticks.push({
        value: val,
        exp: k,
        ratio: (k - minLog) / spanLog,
        label: formatLogPowerTick(logBase, k, val),
      });
    }
    if (ticks[ticks.length - 1]?.exp !== maxLog) {
      const topVal = logBase ** maxLog;
      ticks.push({
        value: topVal,
        exp: maxLog,
        ratio: 1,
        label: formatLogPowerTick(logBase, maxLog, topVal),
      });
    }
    return {
      isLog: true,
      logBase,
      minDomain: logBase ** minLog,
      maxDomain: logBase ** maxLog,
      ticks,
      toRatio: (v: number) => {
        if (!Number.isFinite(v) || v <= 0) return null;
        return Math.min(1, Math.max(0, (logFn(v) - minLog) / (maxLog - minLog)));
      },
    };
  }

  const maxAbs = Math.max(1, ...allValues.map((v) => (Number.isFinite(v) ? Math.abs(v) : 0)));
  return {
    isLog: false,
    logBase: 10,
    minDomain: 0,
    maxDomain: maxAbs,
    ticks: [],
    toRatio: (v: number) => {
      if (!Number.isFinite(v)) return 0;
      return Math.min(1, Math.max(0, Math.max(0, v) / maxAbs));
    },
  };
}

function renderLogAxisTicksSvg(
  scale: IValueAxisScale,
  ox: number,
  oy: number,
  plotW: number,
  plotH: number,
  horizontal = false
): string {
  if (!scale.isLog || scale.ticks.length === 0) return '';
  if (horizontal) {
    const els = scale.ticks
      .map((t) => {
        const tx = ox + t.ratio * plotW;
        return `<line x1="${tx.toFixed(1)}" y1="${oy}" x2="${tx.toFixed(1)}" y2="${(oy + plotH).toFixed(1)}" stroke="#EEF2FF" stroke-width="0.8" stroke-dasharray="2 2"/><text data-log-exp="${t.exp}" x="${tx.toFixed(1)}" y="${(oy + plotH + 10).toFixed(1)}" text-anchor="middle" font-size="7" fill="#7D8698">${escapeSvg(t.label)}</text>`;
      })
      .join('');
    return `<g data-log-ticks="true" data-log-base="${scale.logBase}">${els}</g>`;
  }
  const els = scale.ticks
    .map((t) => {
      const ty = oy + plotH - t.ratio * plotH;
      return `<line x1="${ox}" y1="${ty.toFixed(1)}" x2="${(ox + plotW).toFixed(1)}" y2="${ty.toFixed(1)}" stroke="#EEF2FF" stroke-width="0.8" stroke-dasharray="2 2"/><text data-log-exp="${t.exp}" x="${Math.max(2, ox - 3).toFixed(1)}" y="${(ty + 2.5).toFixed(1)}" text-anchor="end" font-size="7" fill="#7D8698">${escapeSvg(t.label)}</text>`;
    })
    .join('');
  return `<g data-log-ticks="true" data-log-base="${scale.logBase}">${els}</g>`;
}

function resolveActiveMultiLevelGroups(
  chart: ISheetFloatingChart,
  data: ISheetResolvedChartData,
  cats: ReadonlyArray<string>
): ISheetCategoryAxisGroup[] | null {
  const explicitFlag = Boolean(chart.multiLevelCategories ?? chart.multiLevelCategoryAxis);
  const hasHierarchicalSlash = cats.some((c) => c.includes(' / '));
  if (!explicitFlag && !hasHierarchicalSlash && !(data.categoryGroups && data.categoryGroups.length > 0)) {
    return null;
  }
  const groups =
    data.categoryGroups && data.categoryGroups.length > 0
      ? data.categoryGroups
      : buildHierarchicalCategoryGroups(cats);
  return groups.length > 0 ? groups : null;
}

function renderVerticalMultiLevelBracketsSvg(
  groups: ReadonlyArray<ISheetCategoryAxisGroup>,
  count: number,
  ox: number,
  baseY: number,
  plotW: number,
  mode: 'slot' | 'point'
): string {
  const slotW = plotW / Math.max(1, count);
  const bTop = baseY + 13;
  const bBot = baseY + 18;
  const parts = groups
    .map((g) => {
      const sIdx = Math.max(0, Math.min(count - 1, g.startIndex));
      const eIdx = Math.max(sIdx, Math.min(count - 1, g.endIndex));
      const x1 =
        mode === 'slot'
          ? ox + sIdx * slotW + 2
          : count <= 1
            ? ox + plotW * 0.25
            : ox + (sIdx / (count - 1)) * plotW - Math.min(12, plotW / (count * 2));
      const x2 =
        mode === 'slot'
          ? ox + (eIdx + 1) * slotW - 2
          : count <= 1
            ? ox + plotW * 0.75
            : ox + (eIdx / (count - 1)) * plotW + Math.min(12, plotW / (count * 2));
      const midX = (x1 + x2) / 2;
      return `<path data-category-bracket="${escapeSvg(g.label)}" d="M ${x1.toFixed(1)} ${bTop.toFixed(1)} L ${x1.toFixed(1)} ${bBot.toFixed(1)} L ${x2.toFixed(1)} ${bBot.toFixed(1)} L ${x2.toFixed(1)} ${bTop.toFixed(1)}" fill="none" stroke="#94A3B8" stroke-width="1"/><text data-parent-category="${escapeSvg(g.label)}" x="${midX.toFixed(1)}" y="${(bBot + 8).toFixed(1)}" text-anchor="middle" font-size="7.5" font-weight="600" fill="#4E5565">${escapeSvg(g.label.slice(0, 8))}</text>`;
    })
    .join('');
  return `<g data-multi-level-axis="true">${parts}</g>`;
}

function renderHorizontalMultiLevelBracketsSvg(
  groups: ReadonlyArray<ISheetCategoryAxisGroup>,
  count: number,
  ox: number,
  oy: number,
  plotH: number
): string {
  const slotH = plotH / Math.max(1, count);
  const bRight = Math.max(16, ox - 28);
  const bLeft = Math.max(12, bRight - 4);
  const parts = groups
    .map((g) => {
      const sIdx = Math.max(0, Math.min(count - 1, g.startIndex));
      const eIdx = Math.max(sIdx, Math.min(count - 1, g.endIndex));
      const y1 = oy + sIdx * slotH + 2;
      const y2 = oy + (eIdx + 1) * slotH - 2;
      const midY = (y1 + y2) / 2 + 2.5;
      return `<path data-category-bracket="${escapeSvg(g.label)}" d="M ${bRight.toFixed(1)} ${y1.toFixed(1)} L ${bLeft.toFixed(1)} ${y1.toFixed(1)} L ${bLeft.toFixed(1)} ${y2.toFixed(1)} L ${bRight.toFixed(1)} ${y2.toFixed(1)}" fill="none" stroke="#94A3B8" stroke-width="1"/><text data-parent-category="${escapeSvg(g.label)}" x="${Math.max(1, bLeft - 2).toFixed(1)}" y="${midY.toFixed(1)}" text-anchor="end" font-size="7" font-weight="600" fill="#4E5565">${escapeSvg(g.label.slice(0, 5))}</text>`;
    })
    .join('');
  return `<g data-multi-level-axis="true">${parts}</g>`;
}

function computeThreeDOffset(threeD?: ISheetChartThreeDConfig): { dx: number; dy: number } {
  const rotY = ((threeD?.rotY ?? 28) * Math.PI) / 180;
  const rotX = ((threeD?.rotX ?? 22) * Math.PI) / 180;
  const depth = Math.min(16, Math.max(4, (threeD?.gapDepth ?? 100) * 0.08));
  return {
    dx: Math.round(Math.cos(rotY) * depth * 10) / 10,
    dy: -Math.round(Math.sin(rotX) * depth * 10) / 10,
  };
}

function shadeHex(hex: string, delta: number): string {
  const clean = hex.replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return hex;
  const clamp = (n: number) => Math.max(0, Math.min(255, Math.round(n)));
  const r = clamp(parseInt(clean.slice(0, 2), 16) + delta);
  const g = clamp(parseInt(clean.slice(2, 4), 16) + delta);
  const b = clamp(parseInt(clean.slice(4, 6), 16) + delta);
  return `#${[r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('')}`;
}

function solveLinearSystem(matrix: number[][], rhs: number[]): number[] {
  const m = rhs.length;
  const aug = matrix.map((row, i) => [...row, rhs[i]]);
  for (let col = 0; col < m; col++) {
    let maxRow = col;
    for (let r = col + 1; r < m; r++) {
      if (Math.abs(aug[r][col]) > Math.abs(aug[maxRow][col])) maxRow = r;
    }
    if (maxRow !== col) {
      const tmp = aug[col];
      aug[col] = aug[maxRow];
      aug[maxRow] = tmp;
    }
    const pivot = aug[col][col];
    if (Math.abs(pivot) < 1e-12) continue;
    for (let c = col; c <= m; c++) aug[col][c] /= pivot;
    for (let r = 0; r < m; r++) {
      if (r === col) continue;
      const factor = aug[r][col];
      for (let c = col; c <= m; c++) aug[r][c] -= factor * aug[col][c];
    }
  }
  return aug.map((row) => (Number.isFinite(row[m]) ? row[m] : 0));
}

function computeTrendlinePoints(
  points: Array<{ x: number; y: number; rawVal: number }>,
  rawTrend: SheetChartTrendlineType | ISheetChartTrendlineObject | undefined,
  valToY: (val: number) => number | null
): Array<{ x: number; y: number }> {
  if (!rawTrend || rawTrend === 'none' || points.length < 2) return [];
  const spec: ISheetChartTrendlineObject =
    typeof rawTrend === 'string' ? { type: rawTrend } : rawTrend;
  const trendType = spec.type;

  if (trendType === 'movingAverage' || trendType === 'movingAvg') {
    const windowSize = Math.min(Math.max(2, Number(spec.period) || 2), points.length);
    const out: Array<{ x: number; y: number }> = [];
    for (let i = windowSize - 1; i < points.length; i++) {
      let sum = 0;
      for (let k = i - windowSize + 1; k <= i; k++) sum += points[k].rawVal;
      const avg = sum / windowSize;
      const py = valToY(avg);
      if (py !== null) out.push({ x: points[i].x, y: py });
    }
    return out;
  }

  if (trendType === 'polynomial') {
    const deg = Math.min(Math.max(2, Math.round(Number(spec.order) || 2)), 6, points.length - 1);
    const m = deg + 1;
    const mat = Array.from({ length: m }, () => new Array<number>(m).fill(0));
    const rhs = new Array<number>(m).fill(0);
    points.forEach((p, idx) => {
      for (let j = 0; j < m; j++) {
        rhs[j] += p.rawVal * idx ** j;
        for (let k = 0; k < m; k++) {
          mat[j][k] += idx ** (j + k);
        }
      }
    });
    const coeffs = solveLinearSystem(mat, rhs);
    const steps = Math.max(points.length, 16);
    const xStart = points[0].x;
    const xEnd = points[points.length - 1].x;
    const out: Array<{ x: number; y: number }> = [];
    for (let s = 0; s < steps; s++) {
      const t = s / (steps - 1);
      const idxPos = t * (points.length - 1);
      let pred = 0;
      for (let k = 0; k < coeffs.length; k++) pred += coeffs[k] * idxPos ** k;
      const py = valToY(pred);
      if (py !== null) {
        out.push({ x: xStart + t * (xEnd - xStart), y: py });
      }
    }
    return out;
  }

  if (trendType === 'exponential') {
    const posPts = points.filter((p) => p.rawVal > 0);
    if (posPts.length < 2) return [];
    const n = posPts.length;
    let sumX = 0;
    let sumLnY = 0;
    let sumXLnY = 0;
    let sumX2 = 0;
    posPts.forEach((p, idx) => {
      const lny = Math.log(p.rawVal);
      sumX += idx;
      sumLnY += lny;
      sumXLnY += idx * lny;
      sumX2 += idx * idx;
    });
    const denom = n * sumX2 - sumX * sumX;
    const b = denom !== 0 ? (n * sumXLnY - sumX * sumLnY) / denom : 0;
    const lnA = (sumLnY - b * sumX) / n;
    const a = Math.exp(lnA);
    const out: Array<{ x: number; y: number }> = [];
    posPts.forEach((p, idx) => {
      const pred = a * Math.exp(b * idx);
      const py = valToY(pred);
      if (py !== null) out.push({ x: p.x, y: py });
    });
    return out;
  }

  // Linear least-squares regression
  const n = points.length;
  let sumX = 0;
  let sumY = 0;
  let sumXY = 0;
  let sumX2 = 0;
  points.forEach((p, idx) => {
    sumX += idx;
    sumY += p.rawVal;
    sumXY += idx * p.rawVal;
    sumX2 += idx * idx;
  });
  const denom = n * sumX2 - sumX * sumX;
  const slope = denom !== 0 ? (n * sumXY - sumX * sumY) / denom : 0;
  const intercept = (sumY - slope * sumX) / n;
  const out: Array<{ x: number; y: number }> = [];
  points.forEach((p, idx) => {
    const pred = intercept + slope * idx;
    const py = valToY(pred);
    if (py !== null) out.push({ x: p.x, y: py });
  });
  return out;
}

function renderTrendlineSvg(
  points: Array<{ x: number; y: number; rawVal: number }>,
  rawTrend: SheetChartTrendlineType | ISheetChartTrendlineObject | undefined,
  valToY: (val: number) => number | null
): string {
  if (!rawTrend || rawTrend === 'none') return '';
  const trendName = typeof rawTrend === 'string' ? rawTrend : rawTrend.type;
  const tPts = computeTrendlinePoints(points, rawTrend, valToY);
  if (tPts.length < 2) return '';
  const poly = tPts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
  return `<polyline data-trendline="${trendName}" fill="none" stroke="#1B1C1F" stroke-width="1.5" stroke-dasharray="4 3" points="${poly}"/>`;
}

function computeSeriesStdev(values: number[]): number {
  if (values.length <= 1) return 0;
  const mean = values.reduce((a, b) => a + b, 0) / values.length;
  const variance = values.reduce((acc, v) => acc + (v - mean) ** 2, 0) / (values.length - 1);
  return Math.sqrt(variance);
}

function renderErrorBarsSvg(
  rawErrorBars: ISheetChartErrorBarConfig[] | ISheetChartErrorBarsShorthand | undefined,
  seriesCoords: Array<Array<{ x: number; y: number; rawVal: number }>>,
  seriesValues: number[][],
  valToY: (val: number) => number | null,
  horizontal = false,
  valToX?: (val: number) => number | null
): string {
  if (!rawErrorBars) return '';
  const errorBars: ISheetChartErrorBarConfig[] = Array.isArray(rawErrorBars)
    ? rawErrorBars
    : seriesCoords.map((_, idx) => ({
        seriesIndex: idx,
        direction: rawErrorBars.direction,
        type: rawErrorBars.barType ?? 'both',
        valueType: rawErrorBars.type,
        value: rawErrorBars.value,
      }));
  if (errorBars.length === 0) return '';
  const parts: string[] = [];

  for (const cfg of errorBars) {
    const sIdx = cfg.seriesIndex ?? 0;
    const coords = seriesCoords[sIdx];
    const vals = seriesValues[sIdx];
    if (!coords || !vals || coords.length === 0) continue;
    const isStdev = cfg.valueType === 'stdev' || cfg.valueType === 'stdDev';
    const isFixed = cfg.valueType === 'fixed' || cfg.valueType === 'fixedVal';
    const stdev = isStdev ? computeSeriesStdev(vals) * (cfg.value ?? 1) : 0;
    const dir = cfg.direction ?? (horizontal ? 'x' : 'y');
    const barType = cfg.type ?? 'both';

    for (const pt of coords) {
      const delta = isFixed
        ? Math.abs(cfg.value ?? 5)
        : isStdev
          ? stdev
          : Math.abs(pt.rawVal) * ((cfg.value ?? 10) / 100);
      const highVal = barType === 'minus' ? pt.rawVal : pt.rawVal + delta;
      const lowVal = barType === 'plus' ? pt.rawVal : pt.rawVal - delta;

      if (dir === 'x' && valToX) {
        const xHigh = valToX(highVal) ?? pt.x + 6;
        const xLow = valToX(Math.max(0.0001, lowVal)) ?? pt.x - 6;
        parts.push(
          `<line x1="${xLow.toFixed(1)}" y1="${pt.y.toFixed(1)}" x2="${xHigh.toFixed(1)}" y2="${pt.y.toFixed(1)}" stroke="#1B1C1F" stroke-width="1.1"/><line x1="${xLow.toFixed(1)}" y1="${(pt.y - 3).toFixed(1)}" x2="${xLow.toFixed(1)}" y2="${(pt.y + 3).toFixed(1)}" stroke="#1B1C1F" stroke-width="1.1"/><line x1="${xHigh.toFixed(1)}" y1="${(pt.y - 3).toFixed(1)}" x2="${xHigh.toFixed(1)}" y2="${(pt.y + 3).toFixed(1)}" stroke="#1B1C1F" stroke-width="1.1"/>`
        );
      } else {
        const yHigh = valToY(highVal) ?? Math.max(6, pt.y - 6);
        const yLow = valToY(Math.max(0.0001, lowVal)) ?? Math.min(126, pt.y + 6);
        parts.push(
          `<line x1="${pt.x.toFixed(1)}" y1="${yHigh.toFixed(1)}" x2="${pt.x.toFixed(1)}" y2="${yLow.toFixed(1)}" stroke="#1B1C1F" stroke-width="1.1"/><line x1="${(pt.x - 3).toFixed(1)}" y1="${yHigh.toFixed(1)}" x2="${(pt.x + 3).toFixed(1)}" y2="${yHigh.toFixed(1)}" stroke="#1B1C1F" stroke-width="1.1"/><line x1="${(pt.x - 3).toFixed(1)}" y1="${yLow.toFixed(1)}" x2="${(pt.x + 3).toFixed(1)}" y2="${yLow.toFixed(1)}" stroke="#1B1C1F" stroke-width="1.1"/>`
        );
      }
    }
  }

  if (parts.length === 0) return '';
  return `<g data-error-bars="true">${parts.join('')}</g>`;
}

function buildSmoothCubicPath(pts: ReadonlyArray<{ x: number; y: number }>): string {
  if (pts.length === 0) return '';
  if (pts.length === 1) return `M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`;
  const segs: string[] = [`M ${pts[0].x.toFixed(1)} ${pts[0].y.toFixed(1)}`];
  for (let i = 0; i < pts.length - 1; i++) {
    const p0 = pts[Math.max(0, i - 1)];
    const p1 = pts[i];
    const p2 = pts[i + 1];
    const p3 = pts[Math.min(pts.length - 1, i + 2)];
    const cp1x = p1.x + (p2.x - p0.x) / 6;
    const cp1y = p1.y + (p2.y - p0.y) / 6;
    const cp2x = p2.x - (p3.x - p1.x) / 6;
    const cp2y = p2.y - (p3.y - p1.y) / 6;
    segs.push(
      `C ${cp1x.toFixed(1)} ${cp1y.toFixed(1)}, ${cp2x.toFixed(1)} ${cp2y.toFixed(1)}, ${p2.x.toFixed(1)} ${p2.y.toFixed(1)}`
    );
  }
  return segs.join(' ');
}

function resolveSeriesStrokeOrFillColor(
  chart: ISheetFloatingChart,
  palette: readonly string[],
  sIdx: number
): string {
  const explicit = chart.series?.[sIdx]?.color;
  if (explicit && explicit.trim() !== '') {
    const trimmed = explicit.trim();
    return trimmed.startsWith('#') ? trimmed : `#${trimmed}`;
  }
  return palette[sIdx % palette.length];
}

function renderChartLegendGroupSvg(
  chart: ISheetFloatingChart,
  items: ReadonlyArray<{ label: string; color: string }>
): {
  svg: string;
  insets: { left: number; right: number; top: number; bottom: number };
} {
  if (chart.showLegend === false || chart.legendPosition === 'none' || items.length === 0) {
    return { svg: '', insets: { left: 0, right: 0, top: 0, bottom: 0 } };
  }
  const rawPos: SheetChartLegendPositionInput = chart.legendPosition ?? 'right';
  const pos =
    rawPos === 'b'
      ? 'bottom'
      : rawPos === 't'
        ? 'top'
        : rawPos === 'l'
          ? 'left'
          : rawPos === 'r'
            ? 'right'
            : rawPos;
  const overlay = Boolean(chart.legendOverlay);
  const visible = items.slice(0, 5);

  if (pos === 'top' || pos === 'bottom') {
    const y = pos === 'top' ? 4 : 124;
    const slotW = Math.min(64, Math.max(36, 232 / visible.length));
    const startX = Math.max(12, 130 - (visible.length * slotW) / 2);
    const nodes = visible
      .map(
        (it, i) =>
          `<g transform="translate(${(startX + i * slotW).toFixed(1)}, ${y})"><rect width="8" height="8" rx="1.5" fill="${it.color}"/><text x="11" y="7.5" font-size="8" fill="#31363F">${escapeSvg(it.label.slice(0, 6))}</text></g>`
      )
      .join('');
    return {
      svg: `<g data-legend="${pos}">${nodes}</g>`,
      insets: {
        left: 0,
        right: 0,
        top: !overlay && pos === 'top' ? 10 : 0,
        bottom: !overlay && pos === 'bottom' ? 10 : 0,
      },
    };
  }

  const x = pos === 'left' ? 6 : pos === 'topRight' ? 196 : 198;
  const baseY = pos === 'topRight' ? 8 : 20;
  const rowStep = pos === 'topRight' ? 14 : 17;
  const nodes = visible
    .map(
      (it, i) =>
        `<g transform="translate(${x}, ${baseY + i * rowStep})"><rect width="8" height="8" rx="1.5" fill="${it.color}"/><text x="12" y="7.5" font-size="8" fill="#31363F">${escapeSvg(it.label.slice(0, 7))}</text></g>`
    )
    .join('');

  return {
    svg: `<g data-legend="${pos}">${nodes}</g>`,
    insets: {
      left: !overlay && pos === 'left' ? 44 : 0,
      right: !overlay && (pos === 'right' || pos === 'topRight') ? 54 : 0,
      top: 0,
      bottom: 0,
    },
  };
}

function renderExtruded3dRect(
  x: number,
  y: number,
  w: number,
  h: number,
  dx: number,
  dy: number,
  fill: string,
  extraAttrs = ''
): string {
  const topFill = shadeHex(fill, 28);
  const sideFill = shadeHex(fill, -26);
  const topPts = `${x.toFixed(1)},${y.toFixed(1)} ${(x + dx).toFixed(1)},${(y + dy).toFixed(1)} ${(x + w + dx).toFixed(1)},${(y + dy).toFixed(1)} ${(x + w).toFixed(1)},${y.toFixed(1)}`;
  const sidePts = `${(x + w).toFixed(1)},${y.toFixed(1)} ${(x + w + dx).toFixed(1)},${(y + dy).toFixed(1)} ${(x + w + dx).toFixed(1)},${(y + h + dy).toFixed(1)} ${(x + w).toFixed(1)},${(y + h).toFixed(1)}`;
  return `<g ${extraAttrs} data-3d-prism="true"><rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${w.toFixed(1)}" height="${h.toFixed(1)}" fill="${fill}"/><polygon points="${topPts}" fill="${topFill}"/><polygon points="${sidePts}" fill="${sideFill}"/></g>`;
}

/**
 * Pure-TS vector SVG chart engine supporting all 45 enterprise spreadsheet chart types
 * across 8 categories (plus backward-compatible aliases), isometric 3D extruded faces,
 * linear/exponential/moving-average trendlines, error bar whiskers, and logarithmic axes.
 */
export function renderSheetChartSvg(
  chart: ISheetFloatingChart,
  data: ISheetResolvedChartData,
  options?: ISheetChartSvgRenderOptions
): string {
  const themeObj = getRegisteredChartTheme(chart.theme);
  const rawThemePalette = themeObj?.color ?? themeObj?.colors ?? themeObj?.palette;
  const themeColors = Array.isArray(rawThemePalette)
    ? (rawThemePalette as string[]).filter((c) => typeof c === 'string')
    : undefined;
  const palette =
    chart.palette && chart.palette.length > 0
      ? chart.palette
      : themeColors && themeColors.length > 0
        ? themeColors
        : DEFAULT_NEUTRAL_BLUE_PALETTE;
  const seriesList =
    data.series.length > 0 ? data.series : [{ name: '系列1', values: [0] }];
  const primaryVals = seriesList[0]?.values ?? [0];
  const cats =
    data.categories.length > 0
      ? data.categories
      : primaryVals.map((_, idx) => `项${idx + 1}`);
  const cType = normalizeChartTypeString(chart.chartType);
  const isLogAxis = (chart.valueAxisScale ?? chart.yAxisScale) === 'log';
  const resolvedLogBase = Math.min(
    1000,
    Math.max(2, Number(chart.valueAxisLogBase ?? chart.logBase) || 10)
  );
  const scaleMetaAttrs = isLogAxis
    ? ` data-y-scale="log" data-value-axis-scale="log" data-log-base="${resolvedLogBase}"`
    : '';
  const mlGroups = resolveActiveMultiLevelGroups(chart, data, cats);
  const multiLevelAttr = mlGroups ? ' data-multi-level-categories="true"' : '';
  const threeDAttrs =
    cType.endsWith('3d') || chart.threeD ? ' data-3d="true"' : '';
  const subtitleAttr = chart.subtitle ? ` data-subtitle="${escapeSvg(chart.subtitle)}"` : '';
  const themeAttr = chart.theme ? ` data-theme="${escapeSvg(chart.theme)}"` : '';
  const widthAttr =
    options?.width !== undefined && Number.isFinite(options.width) && options.width > 0
      ? ` width="${Math.max(1, Math.round(options.width))}"`
      : '';
  const heightAttr =
    options?.height !== undefined && Number.isFinite(options.height) && options.height > 0
      ? ` height="${Math.max(1, Math.round(options.height))}"`
      : '';
  const svgOpen = `<svg data-chart-type="${escapeSvg(cType)}"${scaleMetaAttrs}${multiLevelAttr}${threeDAttrs}${subtitleAttr}${themeAttr}${widthAttr}${heightAttr} viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg">`;

  // 1. PIE, DOUGHNUT, ROSE, PIE-OF-PIE, BAR-OF-PIE, PIE-3D
  if (
    cType === 'pie' ||
    cType === 'doughnut' ||
    cType === 'rose' ||
    cType === 'pieOfPie' ||
    cType === 'barOfPie' ||
    cType === 'pie3d'
  ) {
    const posVals = primaryVals.map((v) => Math.max(0, v));
    const total = posVals.reduce((a, b) => a + b, 0) || 1;
    const maxVal = Math.max(1, ...posVals);

    if (cType === 'pieOfPie' || cType === 'barOfPie') {
      const splitStart = Math.max(1, Math.floor(posVals.length * 0.5));
      const mainItems = posVals.slice(0, splitStart);
      const subItems = posVals.slice(splitStart);
      const otherSum = subItems.reduce((a, b) => a + b, 0);
      const pieItems = [...mainItems, otherSum];
      const pieTotal = pieItems.reduce((a, b) => a + b, 0) || 1;
      const cx1 = 66;
      const cy1 = 68;
      const r1 = 42;
      let ang = -Math.PI / 4;

      const mainSlices = pieItems
        .map((v, i) => {
          const sweep = (v / pieTotal) * Math.PI * 2;
          const end = ang + sweep;
          const x1 = cx1 + r1 * Math.cos(ang);
          const y1 = cy1 + r1 * Math.sin(ang);
          const x2 = cx1 + r1 * Math.cos(end);
          const y2 = cy1 + r1 * Math.sin(end);
          const large = sweep > Math.PI ? 1 : 0;
          const d =
            sweep >= Math.PI * 1.998
              ? `M ${cx1} ${cy1 - r1} A ${r1} ${r1} 0 1 1 ${cx1 - 0.01} ${cy1 - r1} Z`
              : `M ${cx1} ${cy1} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r1} ${r1} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
          ang = end;
          const fill =
            i === pieItems.length - 1 ? '#D2DAFA' : palette[i % palette.length];
          return `<path data-series-index="${i}" data-category="${escapeSvg(cats[i] ?? '其他')}" d="${d}" fill="${fill}" stroke="#FFFFFF" stroke-width="1.2"/>`;
        })
        .join('');

      if (cType === 'pieOfPie') {
        const cx2 = 194;
        const cy2 = 68;
        const r2 = 28;
        const subTotal = otherSum || 1;
        let sAng = -Math.PI / 2;
        const safeSub = subItems.length > 0 ? subItems : [1];
        const subSlices = safeSub
          .map((v, j) => {
            const sweep = (v / subTotal) * Math.PI * 2;
            const end = sAng + sweep;
            const x1 = cx2 + r2 * Math.cos(sAng);
            const y1 = cy2 + r2 * Math.sin(sAng);
            const x2 = cx2 + r2 * Math.cos(end);
            const y2 = cy2 + r2 * Math.sin(end);
            const large = sweep > Math.PI ? 1 : 0;
            const d =
              sweep >= Math.PI * 1.998
                ? `M ${cx2} ${cy2 - r2} A ${r2} ${r2} 0 1 1 ${cx2 - 0.01} ${cy2 - r2} Z`
                : `M ${cx2} ${cy2} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r2} ${r2} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
            sAng = end;
            return `<path data-sub-slice="${j}" d="${d}" fill="${palette[(splitStart + j) % palette.length]}" stroke="#FFFFFF" stroke-width="1"/>`;
          })
          .join('');
        const connectors = `<line data-connector="top" x1="${cx1 + r1 * 0.7}" y1="${cy1 - r1 * 0.65}" x2="${cx2}" y2="${cy2 - r2}" stroke="#7D8698" stroke-width="1" stroke-dasharray="3 2"/><line data-connector="bottom" x1="${cx1 + r1 * 0.7}" y1="${cy1 + r1 * 0.65}" x2="${cx2}" y2="${cy2 + r2}" stroke="#7D8698" stroke-width="1" stroke-dasharray="3 2"/>`;
        return `${svgOpen}${connectors}${mainSlices}${subSlices}</svg>`;
      }

      // barOfPie
      const bx = 178;
      const by = 32;
      const bw = 34;
      const bh = 72;
      const safeSub = subItems.length > 0 ? subItems : [1];
      const subTotal = safeSub.reduce((a, b) => a + b, 0) || 1;
      let curY = by;
      const subRects = safeSub
        .map((v, j) => {
          const sh = Math.max(4, (v / subTotal) * bh);
          const rect = `<rect data-sub-bar="${j}" x="${bx}" y="${curY.toFixed(1)}" width="${bw}" height="${sh.toFixed(1)}" fill="${palette[(splitStart + j) % palette.length]}" stroke="#FFFFFF" stroke-width="1"/>`;
          curY += sh;
          return rect;
        })
        .join('');
      const connectors = `<line data-connector="top" x1="${cx1 + r1 * 0.7}" y1="${cy1 - r1 * 0.65}" x2="${bx}" y2="${by}" stroke="#7D8698" stroke-width="1" stroke-dasharray="3 2"/><line data-connector="bottom" x1="${cx1 + r1 * 0.7}" y1="${cy1 + r1 * 0.65}" x2="${bx}" y2="${by + bh}" stroke="#7D8698" stroke-width="1" stroke-dasharray="3 2"/>`;
      return `${svgOpen}${connectors}${mainSlices}${subRects}</svg>`;
    }

    if (cType === 'pie3d') {
      const showLeg = chart.showLegend !== false;
      const legPos: SheetChartLegendPositionInput = chart.legendPosition ?? 'right';
      const cx =
        !showLeg || legPos === 'top' || legPos === 't' || legPos === 'bottom' || legPos === 'b'
          ? 130
          : legPos === 'left' || legPos === 'l'
            ? 168
            : 86;
      const cy =
        (legPos === 'top' || legPos === 't') && showLeg
          ? 68
          : (legPos === 'bottom' || legPos === 'b') && showLeg
            ? 56
            : 62;
      const rx = 52;
      const ry = 30;
      const depth = 14;
      let acc = -Math.PI / 2;
      const rimWall = `<path d="M ${cx - rx} ${cy} L ${cx - rx} ${cy + depth} A ${rx} ${ry} 0 0 0 ${cx + rx} ${cy + depth} L ${cx + rx} ${cy} A ${rx} ${ry} 0 0 1 ${cx - rx} ${cy} Z" fill="#31363F"/>`;
      const slices = posVals
        .map((v, i) => {
          const sweep = (v / total) * Math.PI * 2;
          const end = acc + sweep;
          const x1 = cx + rx * Math.cos(acc);
          const y1 = cy + ry * Math.sin(acc);
          const x2 = cx + rx * Math.cos(end);
          const y2 = cy + ry * Math.sin(end);
          const large = sweep > Math.PI ? 1 : 0;
          const d =
            sweep >= Math.PI * 1.998
              ? `M ${cx} ${cy - ry} A ${rx} ${ry} 0 1 1 ${cx - 0.01} ${cy - ry} Z`
              : `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${rx} ${ry} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
          acc = end;
          return `<path data-series-index="${i}" data-category="${escapeSvg(cats[i] ?? '')}" d="${d}" fill="${palette[i % palette.length]}" stroke="#FFFFFF" stroke-width="1"/>`;
        })
        .join('');
      const { svg: legend } = renderChartLegendGroupSvg(
        chart,
        cats.map((c, i) => ({ label: c, color: palette[i % palette.length] }))
      );
      return `${svgOpen}${rimWall}${slices}${legend}</svg>`;
    }

    let accAngle = -Math.PI / 2;
    const showPieLeg = chart.showLegend !== false && chart.legendPosition !== 'none';
    const pieLegPos: SheetChartLegendPositionInput = chart.legendPosition ?? 'right';
    const isPieTop = pieLegPos === 'top' || pieLegPos === 't';
    const isPieBot = pieLegPos === 'bottom' || pieLegPos === 'b';
    const isPieLeft = pieLegPos === 'left' || pieLegPos === 'l';
    const cx = !showPieLeg || isPieTop || isPieBot ? 130 : isPieLeft ? 172 : 75;
    const cy = showPieLeg && isPieTop ? 76 : showPieLeg && isPieBot ? 60 : 68;
    const maxR = showPieLeg && (isPieTop || isPieBot) ? 42 : 48;
    const count = Math.max(1, posVals.length);
    const slices = posVals
      .map((v, i) => {
        const start = cType === 'rose' ? -Math.PI / 2 + (i / count) * Math.PI * 2 : accAngle;
        const sweep = cType === 'rose' ? (1 / count) * Math.PI * 2 : (v / total) * Math.PI * 2;
        const end = start + sweep;
        accAngle = end;
        const r = cType === 'rose' ? 12 + (v / maxVal) * (maxR - 12) : maxR;
        const x1 = cx + r * Math.cos(start);
        const y1 = cy + r * Math.sin(start);
        const x2 = cx + r * Math.cos(end);
        const y2 = cy + r * Math.sin(end);
        const largeArc = sweep > Math.PI ? 1 : 0;
        const d =
          sweep >= Math.PI * 1.998
            ? `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
            : `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r.toFixed(1)} ${r.toFixed(1)} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
        return `<path data-series-index="${i}" data-category="${escapeSvg(cats[i] ?? '')}" d="${d}" fill="${palette[i % palette.length]}" stroke="#FFFFFF" stroke-width="1.2"/>`;
      })
      .join('');
    const { svg: legend } = renderChartLegendGroupSvg(
      chart,
      cats.map((c, i) => ({
        label: `${c.slice(0, 6)} (${primaryVals[i] ?? 0})`,
        color: palette[i % palette.length],
      }))
    );
    const innerHole =
      cType === 'doughnut'
        ? `<circle cx="${cx}" cy="${cy}" r="${Math.round(maxR * 0.5)}" fill="#FFFFFF"/>`
        : '';
    return `${svgOpen}${slices}${innerHole}${legend}</svg>`;
  }

  // 2. GAUGE
  if (cType === 'gauge') {
    const first = primaryVals[0] ?? 0;
    const sum = primaryVals.reduce((a, b) => a + b, 0);
    const pct = Math.min(1, Math.max(0, sum > 0 ? first / sum : 0.72));
    const endAngle = Math.PI + pct * Math.PI;
    const x2 = 130 + 54 * Math.cos(endAngle);
    const y2 = 104 + 54 * Math.sin(endAngle);
    const nx = 130 + 40 * Math.cos(endAngle);
    const ny = 104 + 40 * Math.sin(endAngle);
    return `${svgOpen}<path d="M 76 104 A 54 54 0 0 1 184 104" fill="none" stroke="#EEEFF1" stroke-width="14" stroke-linecap="round"/><path data-series-index="0" d="M 76 104 A 54 54 0 0 1 ${x2.toFixed(1)} ${y2.toFixed(1)}" fill="none" stroke="#2C53F1" stroke-width="14" stroke-linecap="round"/><line x1="130" y1="104" x2="${nx.toFixed(1)}" y2="${ny.toFixed(1)}" stroke="#1B1C1F" stroke-width="2"/><circle cx="130" cy="104" r="3.5" fill="#1B1C1F"/><text x="130" y="94" text-anchor="middle" font-size="16" font-weight="700" fill="#1B1C1F">${Math.round(pct * 100)}%</text><text x="130" y="122" text-anchor="middle" font-size="10" fill="#7D8698">总计: ${Math.round(sum * 100) / 100}</text></svg>`;
  }

  // 3. FUNNEL
  if (cType === 'funnel') {
    const count = Math.max(1, primaryVals.length);
    const maxVal = Math.max(1, ...primaryVals.map((v) => Math.abs(v)));
    const stageH = Math.min(24, 108 / count);
    const centerX = 110;
    const maxHalfW = 78;
    const stages = primaryVals
      .map((v, i) => {
        const curRatio = Math.max(0.14, Math.max(0, v) / maxVal);
        const nextVal = i + 1 < primaryVals.length ? primaryVals[i + 1] : v * 0.65;
        const nextRatio = Math.max(0.1, Math.max(0, nextVal) / maxVal);
        const topY = 12 + i * (stageH + 2);
        const botY = topY + stageH;
        const w1 = curRatio * maxHalfW;
        const w2 = nextRatio * maxHalfW;
        const pts = `${(centerX - w1).toFixed(1)},${topY.toFixed(1)} ${(centerX + w1).toFixed(1)},${topY.toFixed(1)} ${(centerX + w2).toFixed(1)},${botY.toFixed(1)} ${(centerX - w2).toFixed(1)},${botY.toFixed(1)}`;
        return `<g data-series-index="${i}" data-category="${escapeSvg(cats[i] ?? '')}"><polygon points="${pts}" fill="${palette[i % palette.length]}"/><text x="196" y="${(topY + stageH * 0.68).toFixed(1)}" font-size="9" fill="#31363F">${escapeSvg((cats[i] ?? '').slice(0, 6))}: ${v}</text></g>`;
      })
      .join('');
    return `${svgOpen}${stages}</svg>`;
  }

  // 4. WATERFALL
  if (cType === 'waterfall') {
    const plotW = 212;
    const plotH = 86;
    const ox = 28;
    const oy = 18;
    const vals = primaryVals.length > 0 ? primaryVals : [0];
    let running = 0;
    const steps = vals.map((v, i) => {
      const start = running;
      running += v;
      return { cat: cats[i] ?? `步${i + 1}`, delta: v, start, end: running, isTotal: false };
    });
    steps.push({ cat: '合计', delta: running, start: 0, end: running, isTotal: true });
    const allBounds = steps.flatMap((s) => [s.start, s.end, 0]);
    const minB = Math.min(...allBounds);
    const maxB = Math.max(...allBounds);
    const span = maxB - minB || 1;
    const toY = (v: number) => oy + plotH - ((v - minB) / span) * plotH;
    const slotW = plotW / steps.length;
    const barW = Math.min(24, Math.max(8, slotW * 0.58));

    const bars = steps
      .map((st, i) => {
        const bx = ox + i * slotW + (slotW - barW) / 2;
        const y1 = toY(st.start);
        const y2 = toY(st.end);
        const top = Math.min(y1, y2);
        const h = Math.max(2, Math.abs(y2 - y1));
        const fill = st.isTotal ? '#1B1C1F' : st.delta >= 0 ? '#2C53F1' : '#7D8698';
        const conn =
          i < steps.length - 1
            ? `<line x1="${(bx + barW).toFixed(1)}" y1="${y2.toFixed(1)}" x2="${(ox + (i + 1) * slotW + (slotW - barW) / 2).toFixed(1)}" y2="${y2.toFixed(1)}" stroke="#7D8698" stroke-width="0.9" stroke-dasharray="2 2"/>`
            : '';
        return `<g data-series-index="${i}" data-category="${escapeSvg(st.cat)}"><rect x="${bx.toFixed(1)}" y="${top.toFixed(1)}" width="${barW.toFixed(1)}" height="${h.toFixed(1)}" rx="2" fill="${fill}"/><text x="${(bx + barW / 2).toFixed(1)}" y="${oy + plotH + 13}" text-anchor="middle" font-size="8" fill="#4E5565">${escapeSvg(st.cat.slice(0, 4))}</text>${conn}</g>`;
      })
      .join('');
    return `${svgOpen}<line x1="${ox}" y1="${toY(0).toFixed(1)}" x2="${ox + plotW}" y2="${toY(0).toFixed(1)}" stroke="#E3E5EA"/>${bars}</svg>`;
  }

  // 5. SUNBURST
  if (cType === 'sunburst') {
    const cx = 130;
    const cy = 68;
    const rInner1 = 16;
    const rOuter1 = 36;
    const rInner2 = 38;
    const rOuter2 = 56;
    const posVals = primaryVals.map((v) => Math.max(0.1, Math.abs(v)));
    const total = posVals.reduce((a, b) => a + b, 0) || 1;
    const secVals = seriesList[1]?.values ?? posVals.map((v) => v * 0.6);

    const arcSector = (rIn: number, rOut: number, a0: number, a1: number): string => {
      const sweep = Math.min(Math.PI * 1.995, Math.max(0.02, a1 - a0));
      const end = a0 + sweep;
      const large = sweep > Math.PI ? 1 : 0;
      const x0o = cx + rOut * Math.cos(a0);
      const y0o = cy + rOut * Math.sin(a0);
      const x1o = cx + rOut * Math.cos(end);
      const y1o = cy + rOut * Math.sin(end);
      const x1i = cx + rIn * Math.cos(end);
      const y1i = cy + rIn * Math.sin(end);
      const x0i = cx + rIn * Math.cos(a0);
      const y0i = cy + rIn * Math.sin(a0);
      return `M ${x0o.toFixed(1)} ${y0o.toFixed(1)} A ${rOut} ${rOut} 0 ${large} 1 ${x1o.toFixed(1)} ${y1o.toFixed(1)} L ${x1i.toFixed(1)} ${y1i.toFixed(1)} A ${rIn} ${rIn} 0 ${large} 0 ${x0i.toFixed(1)} ${y0i.toFixed(1)} Z`;
    };

    let curAng = -Math.PI / 2;
    const rings: string[] = [];
    posVals.forEach((v, i) => {
      const sweep = (v / total) * Math.PI * 2;
      const a0 = curAng;
      const a1 = curAng + sweep;
      curAng = a1;
      const baseColor = palette[i % palette.length];
      rings.push(
        `<path data-series-index="${i}" data-ring="1" data-category="${escapeSvg(cats[i] ?? '')}" d="${arcSector(rInner1, rOuter1, a0, a1)}" fill="${baseColor}" stroke="#FFFFFF" stroke-width="1"/>`
      );
      const mid = a0 + sweep * (Math.max(0.2, Math.min(0.8, (Math.abs(secVals[i] ?? v) / (v + Math.abs(secVals[i] ?? v))) || 0.5)));
      rings.push(
        `<path data-ring="2" d="${arcSector(rInner2, rOuter2, a0, mid)}" fill="${shadeHex(baseColor, 20)}" stroke="#FFFFFF" stroke-width="1"/>`
      );
      rings.push(
        `<path data-ring="2" d="${arcSector(rInner2, rOuter2, mid, a1)}" fill="${shadeHex(baseColor, 44)}" stroke="#FFFFFF" stroke-width="1"/>`
      );
    });
    return `${svgOpen}${rings.join('')}</svg>`;
  }

  // 6. RADAR (supports polygon/circle grid & radarFill)
  if (cType === 'radar') {
    const count = Math.max(3, primaryVals.length);
    const maxVal = Math.max(1, ...primaryVals.map((v) => Math.abs(v)));
    const cx = 130;
    const cy = 70;
    const rMax = 48;
    const isCircleGrid = chart.radarShape === 'circle';
    const rings = [0.35, 0.7, 1]
      .map((ratio) => {
        if (isCircleGrid) {
          return `<circle data-radar-grid="circle" cx="${cx}" cy="${cy}" r="${(rMax * ratio).toFixed(1)}" fill="none" stroke="#E3E5EA" stroke-width="0.9"/>`;
        }
        const rPts = Array.from({ length: count }, (_, i) => {
          const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
          return `${(cx + rMax * ratio * Math.cos(ang)).toFixed(1)},${(cy + rMax * ratio * Math.sin(ang)).toFixed(1)}`;
        }).join(' ');
        return `<polygon points="${rPts}" fill="none" stroke="#E3E5EA" stroke-width="0.9"/>`;
      })
      .join('');
    const seriesPolys = seriesList
      .map((ser, sIdx) => {
        const sColor = palette[sIdx % palette.length];
        const pts = Array.from({ length: count }, (_, i) => {
          const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
          const v = Math.max(0, ser.values[i] ?? 0);
          const rad = (v / maxVal) * rMax;
          return `${(cx + rad * Math.cos(ang)).toFixed(1)},${(cy + rad * Math.sin(ang)).toFixed(1)}`;
        }).join(' ');
        const fillAttr = chart.radarFill === false ? 'none' : 'rgba(44,83,241,0.18)';
        return `<polygon data-series-index="${sIdx}" points="${pts}" fill="${fillAttr}" stroke="${sColor}" stroke-width="1.8"/>`;
      })
      .join('');
    const labels = Array.from({ length: count }, (_, i) => {
      const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
      const lx = cx + (rMax + 14) * Math.cos(ang);
      const ly = cy + (rMax + 12) * Math.sin(ang);
      return `<text x="${lx.toFixed(1)}" y="${ly.toFixed(1)}" text-anchor="middle" font-size="8.5" fill="#4E5565">${escapeSvg((cats[i] ?? `维${i + 1}`).slice(0, 5))}</text>`;
    }).join('');
    return `${svgOpen}${rings}${seriesPolys}${labels}</svg>`;
  }

  // 7. SCATTER & BUBBLE
  if (cType === 'scatter' || cType === 'bubble') {
    const plotW = 208;
    const plotH = 88;
    const ox = 32;
    const oy = 16;
    const xVals =
      seriesList.length >= 2
        ? seriesList[0].values
        : primaryVals.map((_, idx) => idx + 1);
    const yVals = seriesList.length >= 2 ? seriesList[1].values : primaryVals;
    const sizeVals =
      cType === 'bubble'
        ? (seriesList[2]?.values ?? primaryVals.map((v) => Math.abs(v) + 1))
        : [];
    const minX = Math.min(0, ...xVals);
    const maxX = Math.max(1, ...xVals);
    const spanX = maxX - minX || 1;
    const yScale = buildValueAxisScale(yVals, chart);
    const maxSize = Math.max(1, ...sizeVals.map((v) => Math.abs(v)));

    const plotted: Array<{ x: number; y: number; rawVal: number }> = [];
    const circles = yVals
      .map((yv, i) => {
        const yRatio = yScale.toRatio(yv);
        if (yRatio === null) return '';
        const xv = xVals[i] ?? i + 1;
        const cx = ox + ((xv - minX) / spanX) * plotW;
        const cy = oy + plotH - yRatio * plotH;
        plotted.push({ x: cx, y: cy, rawVal: yv });
        const r =
          cType === 'bubble'
            ? 4 + (Math.abs(sizeVals[i] ?? 1) / maxSize) * 11
            : 3.6;
        return `<circle data-series-index="${i}" data-category="${escapeSvg(cats[i] ?? '')}" cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="${r.toFixed(1)}" fill="${cType === 'bubble' ? 'rgba(44,83,241,0.52)' : '#2C53F1'}" stroke="#2C53F1" stroke-width="1.2"/>`;
      })
      .join('');
    const valToY = (v: number) => {
      const r = yScale.toRatio(v);
      return r === null ? null : oy + plotH - r * plotH;
    };
    const trendSvg = renderTrendlineSvg(plotted, chart.trendline, valToY);
    const errSvg = renderErrorBarsSvg(chart.errorBars, [plotted], [yVals], valToY);
    const logTicksSvg = renderLogAxisTicksSvg(yScale, ox, oy, plotW, plotH, false);
    return `${svgOpen}${logTicksSvg}<line x1="${ox}" y1="${oy}" x2="${ox}" y2="${oy + plotH}" stroke="#E3E5EA"/><line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/>${circles}${errSvg}${trendSvg}</svg>`;
  }

  // 8. STATISTICAL: HISTOGRAM, BOXPLOT, PARETO, CANDLESTICK
  if (cType === 'histogram') {
    const plotW = 216;
    const plotH = 88;
    const ox = 26;
    const oy = 18;
    const rawNums = primaryVals.length > 0 ? primaryVals : [0];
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
    const bars = counts
      .map((freq, i) => {
        const bh = Math.max(2, (freq / maxFreq) * plotH);
        const bx = ox + i * bw;
        const by = oy + plotH - bh;
        const lowLbl = Math.round((minN + i * step) * 10) / 10;
        const highLbl = Math.round((minN + (i + 1) * step) * 10) / 10;
        return `<g data-series-index="${i}" data-bin-index="${i}"><rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${Math.max(2, bw - 1).toFixed(1)}" height="${bh.toFixed(1)}" fill="#2C53F1" stroke="#FFFFFF" stroke-width="1"/><text x="${(bx + bw / 2).toFixed(1)}" y="${Math.max(11, by - 3).toFixed(1)}" text-anchor="middle" font-size="8" fill="#31363F">${freq}</text><text x="${(bx + bw / 2).toFixed(1)}" y="${oy + plotH + 13}" text-anchor="middle" font-size="7.5" fill="#7D8698">${lowLbl}-${highLbl}</text></g>`;
      })
      .join('');
    return `${svgOpen}<line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/>${bars}</svg>`;
  }

  if (cType === 'boxplot') {
    const plotW = 212;
    const plotH = 88;
    const ox = 28;
    const oy = 16;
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
    const boxes = seriesList
      .map((ser, idx) => {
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
        return `<g data-series-index="${idx}"><line x1="${cx.toFixed(1)}" y1="${yMax.toFixed(1)}" x2="${cx.toFixed(1)}" y2="${yMin.toFixed(1)}" stroke="#4E5565" stroke-width="1.2"/><line x1="${(cx - boxW * 0.35).toFixed(1)}" y1="${yMax.toFixed(1)}" x2="${(cx + boxW * 0.35).toFixed(1)}" y2="${yMax.toFixed(1)}" stroke="#4E5565" stroke-width="1.2"/><line x1="${(cx - boxW * 0.35).toFixed(1)}" y1="${yMin.toFixed(1)}" x2="${(cx + boxW * 0.35).toFixed(1)}" y2="${yMin.toFixed(1)}" stroke="#4E5565" stroke-width="1.2"/><rect x="${(cx - boxW / 2).toFixed(1)}" y="${boxTop.toFixed(1)}" width="${boxW.toFixed(1)}" height="${boxH.toFixed(1)}" rx="2" fill="#F3F5FF" stroke="#2C53F1" stroke-width="1.4"/><line x1="${(cx - boxW / 2).toFixed(1)}" y1="${yMed.toFixed(1)}" x2="${(cx + boxW / 2).toFixed(1)}" y2="${yMed.toFixed(1)}" stroke="#1B1C1F" stroke-width="2"/><text x="${cx.toFixed(1)}" y="${oy + plotH + 14}" text-anchor="middle" font-size="8.5" fill="#4E5565">${escapeSvg(ser.name.slice(0, 6))}</text></g>`;
      })
      .join('');
    return `${svgOpen}<line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/>${boxes}</svg>`;
  }

  if (cType === 'pareto') {
    const plotW = 204;
    const plotH = 86;
    const ox = 24;
    const oy = 18;
    const items = primaryVals
      .map((v, i) => ({ cat: cats[i] ?? `项${i + 1}`, val: Math.max(0, v) }))
      .sort((a, b) => b.val - a.val);
    const safeItems = items.length > 0 ? items : [{ cat: '项1', val: 1 }];
    const total = safeItems.reduce((acc, it) => acc + it.val, 0) || 1;
    const pMax = Math.max(1, safeItems[0].val);
    const slotW = plotW / safeItems.length;
    const barW = Math.min(26, Math.max(8, slotW * 0.56));
    let cum = 0;
    const lineCoords: Array<{ x: number; y: number; pct: number }> = [];
    const bars = safeItems
      .map((it, i) => {
        cum += it.val;
        const pct = cum / total;
        const bh = Math.max(2, (it.val / pMax) * plotH);
        const bx = ox + i * slotW + (slotW - barW) / 2;
        const by = oy + plotH - bh;
        const lx = ox + i * slotW + slotW / 2;
        const ly = oy + plotH - pct * plotH;
        lineCoords.push({ x: lx, y: ly, pct });
        return `<g data-series-index="${i}" data-category="${escapeSvg(it.cat)}"><rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="#2C53F1"/><text x="${lx.toFixed(1)}" y="${oy + plotH + 14}" text-anchor="middle" font-size="8" fill="#7D8698">${escapeSvg(it.cat.slice(0, 5))}</text></g>`;
      })
      .join('');
    const polyPts = lineCoords.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
    const dots = lineCoords
      .map(
        (p) =>
          `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="2.8" fill="#31363F"/><text x="${p.x.toFixed(1)}" y="${Math.max(10, p.y - 4).toFixed(1)}" text-anchor="middle" font-size="7.5" fill="#31363F">${Math.round(p.pct * 100)}%</text>`
      )
      .join('');
    const y80 = (oy + plotH * 0.2).toFixed(1);
    return `${svgOpen}<line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/><line x1="${ox}" y1="${y80}" x2="${ox + plotW}" y2="${y80}" stroke="#D2DAFA" stroke-dasharray="3 2"/>${bars}${polyPts ? `<polyline fill="none" stroke="#31363F" stroke-width="1.8" points="${polyPts}"/>` : ''}${dots}</svg>`;
  }

  if (cType === 'candlestick') {
    const plotW = 212;
    const plotH = 88;
    const ox = 28;
    const oy = 16;
    const count = Math.max(1, primaryVals.length);
    const ohlc = Array.from({ length: count }, (_, i) => {
      const base = primaryVals[i] ?? 100;
      const open = seriesList[0]?.values[i] ?? base * 0.96;
      const high =
        seriesList[1]?.values[i] ??
        Math.max(open, seriesList[3]?.values[i] ?? base * 1.04) * 1.06;
      const low =
        seriesList[2]?.values[i] ??
        Math.min(open, seriesList[3]?.values[i] ?? base * 1.04) * 0.94;
      const close = seriesList[3]?.values[i] ?? (i % 2 === 0 ? base * 1.05 : base * 0.93);
      return {
        open,
        high: Math.max(open, close, high),
        low: Math.min(open, close, low),
        close,
      };
    });
    const allPrices = ohlc.flatMap((c) => [c.high, c.low]);
    const minP = Math.min(...allPrices);
    const maxP = Math.max(...allPrices);
    const spanP = maxP - minP || 1;
    const toY = (p: number) => oy + plotH - ((p - minP) / spanP) * plotH;
    const slotW = plotW / count;
    const bodyW = Math.min(20, Math.max(6, slotW * 0.5));
    const candles = ohlc
      .map((c, i) => {
        const cx = ox + i * slotW + slotW / 2;
        const yHigh = toY(c.high);
        const yLow = toY(c.low);
        const yOpen = toY(c.open);
        const yClose = toY(c.close);
        const bullish = c.close >= c.open;
        const top = Math.min(yOpen, yClose);
        const bh = Math.max(2.5, Math.abs(yClose - yOpen));
        const fill = bullish ? '#2C53F1' : '#4E5565';
        return `<g data-series-index="${i}" data-candle="${bullish ? 'up' : 'down'}" data-category="${escapeSvg(cats[i] ?? '')}"><line x1="${cx.toFixed(1)}" y1="${yHigh.toFixed(1)}" x2="${cx.toFixed(1)}" y2="${yLow.toFixed(1)}" stroke="${fill}" stroke-width="1.3"/><rect x="${(cx - bodyW / 2).toFixed(1)}" y="${top.toFixed(1)}" width="${bodyW.toFixed(1)}" height="${bh.toFixed(1)}" fill="${bullish ? '#F3F5FF' : fill}" stroke="${fill}" stroke-width="1.3"/><text x="${cx.toFixed(1)}" y="${oy + plotH + 13}" text-anchor="middle" font-size="8" fill="#7D8698">${escapeSvg((cats[i] ?? '').slice(0, 4))}</text></g>`;
      })
      .join('');
    return `${svgOpen}<line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/>${candles}</svg>`;
  }

  // 9. TREEMAP
  if (cType === 'treemap') {
    const items = primaryVals
      .map((v, i) => ({ cat: cats[i] ?? `项${i + 1}`, val: Math.max(0.01, Math.abs(v)), idx: i }))
      .sort((a, b) => b.val - a.val);
    const safeItems = items.length > 0 ? items : [{ cat: '项1', val: 1, idx: 0 }];
    const rects: Array<{
      x: number;
      y: number;
      w: number;
      h: number;
      cat: string;
      val: number;
      idx: number;
    }> = [];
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
    const tiles = rects
      .map((r, i) => {
        const fill = palette[i % palette.length];
        const light = fill.toUpperCase() === '#D2DAFA';
        const showLabel = r.w > 28 && r.h > 18;
        return `<g data-series-index="${r.idx}" data-category="${escapeSvg(r.cat)}"><rect x="${r.x.toFixed(1)}" y="${r.y.toFixed(1)}" width="${Math.max(2, r.w - 1.5).toFixed(1)}" height="${Math.max(2, r.h - 1.5).toFixed(1)}" rx="3" fill="${fill}" stroke="#FFFFFF" stroke-width="1.2"/>${showLabel ? `<text x="${(r.x + 5).toFixed(1)}" y="${(r.y + 13).toFixed(1)}" font-size="8.5" font-weight="600" fill="${light ? '#1B1C1F' : '#FFFFFF'}">${escapeSvg(r.cat.slice(0, 6))}</text>` : ''}</g>`;
      })
      .join('');
    return `${svgOpen}${tiles}</svg>`;
  }

  // 10. RELATIONAL: SANKEY, RELATION, CHORD
  if (cType === 'sankey') {
    const items = primaryVals.map((v, i) => ({
      cat: cats[i] ?? `源${i + 1}`,
      val: Math.max(1, Math.abs(v)),
    }));
    const safeItems = items.length > 0 ? items : [{ cat: '源1', val: 10 }];
    const total = safeItems.reduce((s, it) => s + it.val, 0) || 1;
    const availH = 104;
    const leftX = 36;
    const rightX = 208;
    const nodeW = 12;
    const targetName = seriesList[0]?.name || '汇总目标';
    let curLeftY = 14;
    let curRightY = 18;
    const totalBandH = Math.max(20, availH - (safeItems.length - 1) * 4);
    const linksAndNodes = safeItems
      .map((it, i) => {
        const h = Math.max(6, (it.val / total) * totalBandH);
        const ly = curLeftY;
        const ry = curRightY;
        curLeftY += h + 4;
        curRightY += h;
        const x1 = leftX + nodeW;
        const y1 = ly + h / 2;
        const x2 = rightX;
        const y2 = ry + h / 2;
        const cx1 = x1 + (x2 - x1) * 0.45;
        const cx2 = x1 + (x2 - x1) * 0.55;
        return `<g data-series-index="${i}" data-category="${escapeSvg(it.cat)}"><path d="M ${x1} ${y1.toFixed(1)} C ${cx1.toFixed(1)} ${y1.toFixed(1)}, ${cx2.toFixed(1)} ${y2.toFixed(1)}, ${x2} ${y2.toFixed(1)}" fill="none" stroke="rgba(44,83,241,0.26)" stroke-width="${Math.max(2, h - 1).toFixed(1)}"/><rect x="${leftX}" y="${ly.toFixed(1)}" width="${nodeW}" height="${h.toFixed(1)}" rx="2" fill="#2C53F1"/><text x="${leftX - 4}" y="${(ly + h / 2 + 3).toFixed(1)}" text-anchor="end" font-size="8" fill="#31363F">${escapeSvg(it.cat.slice(0, 5))}</text></g>`;
      })
      .join('');
    const rightNodeH = Math.max(16, curRightY - 18);
    return `${svgOpen}${linksAndNodes}<rect x="${rightX}" y="18" width="${nodeW}" height="${rightNodeH.toFixed(1)}" rx="2" fill="#4E5565"/><text x="${rightX + nodeW + 4}" y="${(18 + rightNodeH / 2 + 3).toFixed(1)}" font-size="8.5" font-weight="600" fill="#1B1C1F">${escapeSvg(targetName.slice(0, 5))}</text></svg>`;
  }

  if (cType === 'relation') {
    const cx = 130;
    const cy = 68;
    const orbitR = 44;
    const count = Math.max(2, primaryVals.length);
    const maxV = Math.max(1, ...primaryVals.map((v) => Math.abs(v)));
    const nodes = Array.from({ length: count }, (_, i) => {
      const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
      const v = Math.abs(primaryVals[i] ?? 1);
      return {
        i,
        x: cx + orbitR * Math.cos(ang),
        y: cy + orbitR * Math.sin(ang),
        r: 6 + (v / maxV) * 8,
        cat: cats[i] ?? `节点${i + 1}`,
      };
    });
    const edges: string[] = [];
    for (let i = 0; i < nodes.length; i++) {
      const next = nodes[(i + 1) % nodes.length];
      edges.push(
        `<line data-edge="${i}" x1="${nodes[i].x.toFixed(1)}" y1="${nodes[i].y.toFixed(1)}" x2="${next.x.toFixed(1)}" y2="${next.y.toFixed(1)}" stroke="#D2DAFA" stroke-width="1.4"/>`
      );
      edges.push(
        `<line x1="${cx}" y1="${cy}" x2="${nodes[i].x.toFixed(1)}" y2="${nodes[i].y.toFixed(1)}" stroke="#E3E5EA" stroke-width="1"/>`
      );
    }
    const centerNode = `<circle cx="${cx}" cy="${cy}" r="9" fill="#1B1C1F"/>`;
    const nodeEls = nodes
      .map(
        (n) =>
          `<g data-series-index="${n.i}" data-category="${escapeSvg(n.cat)}"><circle cx="${n.x.toFixed(1)}" cy="${n.y.toFixed(1)}" r="${n.r.toFixed(1)}" fill="${palette[n.i % palette.length]}" stroke="#FFFFFF" stroke-width="1.4"/><text x="${n.x.toFixed(1)}" y="${(n.y + n.r + 9).toFixed(1)}" text-anchor="middle" font-size="8" fill="#31363F">${escapeSvg(n.cat.slice(0, 5))}</text></g>`
      )
      .join('');
    return `${svgOpen}${edges.join('')}${centerNode}${nodeEls}</svg>`;
  }

  if (cType === 'chord') {
    const cx = 130;
    const cy = 68;
    const r = 50;
    const count = Math.max(3, primaryVals.length);
    const vals = Array.from({ length: count }, (_, i) => Math.max(1, Math.abs(primaryVals[i] ?? 1)));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const gap = 0.06;
    let cur = -Math.PI / 2;
    const arcs: Array<{ i: number; mid: number; path: string }> = [];
    vals.forEach((v, i) => {
      const sweep = Math.max(0.08, (v / total) * (Math.PI * 2 - gap * count));
      const end = cur + sweep;
      const mid = (cur + end) / 2;
      const x1 = cx + r * Math.cos(cur);
      const y1 = cy + r * Math.sin(cur);
      const x2 = cx + r * Math.cos(end);
      const y2 = cy + r * Math.sin(end);
      const large = sweep > Math.PI ? 1 : 0;
      arcs.push({
        i,
        mid,
        path: `<path data-series-index="${i}" data-category="${escapeSvg(cats[i] ?? '')}" d="M ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r} ${r} 0 ${large} 1 ${x2.toFixed(1)} ${y2.toFixed(1)}" fill="none" stroke="${palette[i % palette.length]}" stroke-width="7" stroke-linecap="butt"/>`,
      });
      cur = end + gap;
    });
    const ribbons = arcs
      .map((a, idx) => {
        const b = arcs[(idx + 1) % arcs.length];
        const x1 = cx + (r - 4) * Math.cos(a.mid);
        const y1 = cy + (r - 4) * Math.sin(a.mid);
        const x2 = cx + (r - 4) * Math.cos(b.mid);
        const y2 = cy + (r - 4) * Math.sin(b.mid);
        return `<path data-ribbon="${idx}" d="M ${x1.toFixed(1)} ${y1.toFixed(1)} Q ${cx} ${cy} ${x2.toFixed(1)} ${y2.toFixed(1)}" fill="none" stroke="rgba(44,83,241,0.32)" stroke-width="3.5"/>`;
      })
      .join('');
    return `${svgOpen}${ribbons}${arcs.map((a) => a.path).join('')}</svg>`;
  }

  // 11. HEATMAP & WORDCLOUD
  if (cType === 'heatmap') {
    const heatRamp = ['#F3F5FF', '#D2DAFA', '#7D8698', '#4E5565', '#2C53F1'];
    const rowCount = seriesList.length;
    const colCount = Math.max(1, cats.length || primaryVals.length);
    const allV = seriesList.flatMap((s) => s.values);
    const minH = allV.length > 0 ? Math.min(...allV) : 0;
    const maxH = allV.length > 0 ? Math.max(...allV) : 1;
    const spanH = maxH - minH || 1;
    const ox = 46;
    const oy = 14;
    const cellW = Math.min(44, 196 / colCount);
    const cellH = Math.min(28, 92 / rowCount);
    const cellsSvg = seriesList
      .map((ser, rIdx) => {
        const y = oy + rIdx * cellH;
        const rowCells = Array.from({ length: colCount }, (_, cIdx) => {
          const v = ser.values[cIdx] ?? 0;
          const norm = Math.min(1, Math.max(0, (v - minH) / spanH));
          const rampIdx = Math.min(heatRamp.length - 1, Math.floor(norm * heatRamp.length));
          const fill = heatRamp[rampIdx];
          const textFill = rampIdx >= 2 ? '#FFFFFF' : '#1B1C1F';
          const x = ox + cIdx * cellW;
          return `<g data-series-index="${rIdx === 0 ? cIdx : rIdx}" data-row="${rIdx}" data-col="${cIdx}"><rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${Math.max(4, cellW - 2).toFixed(1)}" height="${Math.max(4, cellH - 2).toFixed(1)}" rx="2" fill="${fill}"/><text x="${(x + (cellW - 2) / 2).toFixed(1)}" y="${(y + (cellH - 2) / 2 + 3).toFixed(1)}" text-anchor="middle" font-size="8" fill="${textFill}">${Math.round(v * 10) / 10}</text></g>`;
        }).join('');
        return `<g><text x="${ox - 4}" y="${(y + cellH / 2 + 3).toFixed(1)}" text-anchor="end" font-size="8" fill="#4E5565">${escapeSvg(ser.name.slice(0, 5))}</text>${rowCells}</g>`;
      })
      .join('');
    const colLabels = Array.from({ length: colCount }, (_, cIdx) => {
      const lx = ox + cIdx * cellW + (cellW - 2) / 2;
      return `<text x="${lx.toFixed(1)}" y="${(oy + rowCount * cellH + 12).toFixed(1)}" text-anchor="middle" font-size="8" fill="#7D8698">${escapeSvg((cats[cIdx] ?? `C${cIdx + 1}`).slice(0, 5))}</text>`;
    }).join('');
    return `${svgOpen}${cellsSvg}${colLabels}</svg>`;
  }

  if (cType === 'wordcloud') {
    const items = primaryVals
      .map((v, i) => ({ word: cats[i] || `词${i + 1}`, val: Math.abs(v), idx: i }))
      .sort((a, b) => b.val - a.val);
    const safe = items.length > 0 ? items : [{ word: '核心指标', val: 10, idx: 0 }];
    const minW = Math.min(...safe.map((s) => s.val));
    const maxW = Math.max(...safe.map((s) => s.val));
    const spanW = maxW - minW || 1;
    const words = safe.slice(0, 12).map((it, rank) => {
      const norm = (it.val - minW) / spanW;
      const fs = Math.round(10 + norm * 13);
      const angle = rank * 2.39996;
      const rad = rank === 0 ? 0 : 16 + Math.sqrt(rank) * 24;
      const x = Math.max(36, Math.min(224, 130 + Math.cos(angle) * rad * 1.45));
      const y = Math.max(24, Math.min(118, 70 + Math.sin(angle) * rad * 0.78));
      const fill = rank === 0 ? '#2C53F1' : palette[rank % palette.length];
      return `<text data-series-index="${it.idx}" data-category="${escapeSvg(it.word)}" x="${x.toFixed(1)}" y="${y.toFixed(1)}" text-anchor="middle" font-size="${fs}" font-weight="${norm > 0.55 ? 700 : 500}" fill="${fill === '#D2DAFA' ? '#4E5565' : fill}">${escapeSvg(it.word.slice(0, 8))}</text>`;
    });
    return `${svgOpen}${words.join('')}</svg>`;
  }

  // 12. COMBO / DUAL-AXIS
  if (cType === 'combo' || cType === 'dualAxis') {
    const plotW = 188;
    const plotH = 88;
    const ox = 26;
    const oy = 18;
    const count = Math.max(1, primaryVals.length);
    const slotW = plotW / count;
    const barW = Math.min(24, Math.max(8, slotW * 0.5));
    const lineIdx =
      chart.comboLineSeriesIndices?.[0] ??
      chart.secondarySeriesIndices?.[0] ??
      (seriesList.length >= 2 ? seriesList.length - 1 : 0);
    const barIdx = lineIdx === 0 && seriesList.length >= 2 ? 1 : 0;
    const barVals = seriesList[barIdx]?.values ?? primaryVals;
    const secondaryVals = seriesList[lineIdx]?.values ?? primaryVals;
    const yScale1 = buildValueAxisScale(barVals, chart);
    const maxSec = Math.max(1, ...secondaryVals.map((v) => Math.abs(v)));
    const barColor = resolveSeriesStrokeOrFillColor(chart, palette, barIdx);
    const lineColor =
      seriesList.length >= 2
        ? resolveSeriesStrokeOrFillColor(chart, palette, lineIdx)
        : '#EA580C';
    const barCoords: Array<{ x: number; y: number; rawVal: number }> = [];
    const bars = barVals
      .map((v, i) => {
        const ratio = yScale1.toRatio(v);
        if (ratio === null) return '';
        const bh = Math.max(2, ratio * plotH);
        const bx = ox + i * slotW + (slotW - barW) / 2;
        const by = oy + plotH - bh;
        barCoords.push({ x: bx + barW / 2, y: by, rawVal: v });
        return `<rect data-series-index="${i}" data-category="${escapeSvg(cats[i] ?? '')}" x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="${barColor}"/>`;
      })
      .join('');
    const linePts = secondaryVals
      .map((v, i) => {
        const lx = ox + i * slotW + slotW / 2;
        const ly = oy + plotH - (Math.max(0, v) / maxSec) * plotH;
        return `${lx.toFixed(1)},${ly.toFixed(1)}`;
      })
      .join(' ');
    const lineDots = secondaryVals
      .map((v, i) => {
        const lx = ox + i * slotW + slotW / 2;
        const ly = oy + plotH - (Math.max(0, v) / maxSec) * plotH;
        return `<circle cx="${lx.toFixed(1)}" cy="${ly.toFixed(1)}" r="3" fill="${lineColor}"/>`;
      })
      .join('');
    const rightAxX = ox + plotW;
    const rightAxisSvg = `<g data-secondary-axis="right"><line x1="${rightAxX}" y1="${oy}" x2="${rightAxX}" y2="${oy + plotH}" stroke="${lineColor}" stroke-width="1"/><text x="${rightAxX + 4}" y="${oy + 6}" font-size="7.5" fill="${lineColor}">${Math.round(maxSec * 10) / 10}</text><text x="${rightAxX + 4}" y="${oy + plotH / 2 + 3}" font-size="7.5" fill="${lineColor}">${Math.round((maxSec / 2) * 10) / 10}</text><text x="${rightAxX + 4}" y="${oy + plotH}" font-size="7.5" fill="${lineColor}">0</text></g>`;
    const valToY = (v: number) => {
      const r = yScale1.toRatio(v);
      return r === null ? null : oy + plotH - r * plotH;
    };
    const trendSvg = renderTrendlineSvg(barCoords, chart.trendline, valToY);
    const errSvg = renderErrorBarsSvg(chart.errorBars, [barCoords], [barVals], valToY);
    const logTicksSvg = renderLogAxisTicksSvg(yScale1, ox, oy, plotW, plotH, false);
    return `${svgOpen}${logTicksSvg}<line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/>${bars}${linePts ? `<polyline fill="none" stroke="${lineColor}" stroke-width="2" points="${linePts}"/>` : ''}${lineDots}${rightAxisSvg}${errSvg}${trendSvg}</svg>`;
  }

  // 13. LINE & AREA FAMILY (13 types: line, lineStacked, linePercentStacked, lineSmooth, lineStackedSmooth, linePercentStackedSmooth, line3d, area, areaStacked, areaPercentStacked, area3d, areaStacked3d, areaPercentStacked3d)
  if (cType.startsWith('line') || cType.startsWith('area')) {
    const isArea = cType.startsWith('area');
    const isStacked = cType.includes('Stacked');
    const isPercent = cType.includes('Percent');
    const is3d = cType.endsWith('3d');
    const isSmoothChartType =
      cType === 'lineSmooth' ||
      cType === 'lineStackedSmooth' ||
      cType === 'linePercentStackedSmooth';
    const { dx, dy } = is3d ? computeThreeDOffset(chart.threeD) : { dx: 0, dy: 0 };

    const legendItems = seriesList.map((ser, sIdx) => ({
      label: ser.name,
      color: resolveSeriesStrokeOrFillColor(chart, palette, sIdx),
    }));
    const { svg: legendSvg, insets } = renderChartLegendGroupSvg(chart, legendItems);

    const ox = 28 + insets.left;
    const oy = 16 + insets.top;
    const plotW = Math.max(80, 212 - insets.left - insets.right);
    const plotH = Math.max(48, 86 - insets.top - insets.bottom);
    const count = Math.max(1, cats.length || primaryVals.length);

    const catTotals = Array.from({ length: count }, (_, i) =>
      seriesList.reduce((acc, s) => acc + Math.max(0, s.values[i] ?? 0), 0)
    );
    const allScaledVals = isPercent
      ? [0, 100]
      : isStacked
        ? catTotals
        : seriesList.flatMap((s) => s.values);
    const yScale = buildValueAxisScale(allScaledVals, chart);
    const valToY = (v: number) => {
      const r = yScale.toRatio(v);
      return r === null ? null : oy + plotH - r * plotH;
    };

    const prevTopVals = new Array<number>(count).fill(0);
    const allSeriesCoords: Array<Array<{ x: number; y: number; rawVal: number }>> = [];
    const layers: string[] = [];

    seriesList.forEach((ser, sIdx) => {
      const color = resolveSeriesStrokeOrFillColor(chart, palette, sIdx);
      const serSmooth =
        !isArea && Boolean(chart.series?.[sIdx]?.smooth ?? chart.smooth ?? isSmoothChartType);
      const showMarker = chart.series?.[sIdx]?.showMarker !== false;
      const coords: Array<{ x: number; y: number; baseY: number; rawVal: number }> = [];
      for (let i = 0; i < count; i++) {
        const raw = ser.values[i] ?? 0;
        if (!isStacked && yScale.isLog && raw <= 0) continue;
        const x = count <= 1 ? ox + plotW / 2 : ox + (i / (count - 1)) * plotW;
        let topVal = raw;
        let botVal = 0;
        if (isPercent) {
          const tot = catTotals[i] || 1;
          botVal = prevTopVals[i];
          topVal = botVal + (Math.max(0, raw) / tot) * 100;
          prevTopVals[i] = topVal;
        } else if (isStacked) {
          botVal = prevTopVals[i];
          topVal = botVal + Math.max(0, raw);
          prevTopVals[i] = topVal;
        }
        const py = valToY(topVal);
        if (py === null) continue;
        const baseY = isStacked ? (valToY(botVal) ?? oy + plotH) : oy + plotH;
        coords.push({ x, y: py, baseY, rawVal: raw });
      }
      allSeriesCoords.push(coords);
      if (coords.length === 0) return;

      if (isArea && coords.length >= 1) {
        const topEdge = coords.map((p) => `${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' L ');
        const botEdge = [...coords]
          .reverse()
          .map((p) => `${p.x.toFixed(1)} ${p.baseY.toFixed(1)}`)
          .join(' L ');
        layers.push(
          `<path d="M ${topEdge} L ${botEdge} Z" fill="${is3d ? color : 'rgba(44,83,241,0.18)'}" fill-opacity="${is3d ? '0.78' : '1'}"/>`
        );
        if (is3d && coords.length >= 2) {
          const ribbonPts = [
            ...coords.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`),
            ...[...coords]
              .reverse()
              .map((p) => `${(p.x + dx).toFixed(1)},${(p.y + dy).toFixed(1)}`),
          ].join(' ');
          layers.push(`<polygon data-3d-ribbon="true" points="${ribbonPts}" fill="${shadeHex(color, 26)}"/>`);
        }
      } else if (is3d && coords.length >= 2) {
        const ribbonPts = [
          ...coords.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`),
          ...[...coords]
            .reverse()
            .map((p) => `${(p.x + dx).toFixed(1)},${(p.y + dy).toFixed(1)}`),
        ].join(' ');
        layers.push(`<polygon data-3d-ribbon="true" points="${ribbonPts}" fill="${color}" fill-opacity="0.85"/>`);
      }

      if (serSmooth) {
        const dPath = buildSmoothCubicPath(coords);
        layers.push(
          `<path data-smooth="true" data-series-index="${sIdx}" fill="none" stroke="${color}" stroke-width="2" d="${dPath}"/>`
        );
      } else {
        const poly = coords.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
        layers.push(
          `<polyline data-series-index="${sIdx}" fill="none" stroke="${color}" stroke-width="2" points="${poly}"/>`
        );
      }

      if (showMarker) {
        coords.forEach((p, idx) => {
          layers.push(
            `<circle data-series-index="${sIdx === 0 ? idx : sIdx}" data-category="${escapeSvg(cats[idx] ?? '')}" cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="2.8" fill="${color}"/>`
          );
        });
      }
    });

    const xLabels = cats
      .slice(0, count)
      .map((c, i) => {
        const x = count <= 1 ? ox + plotW / 2 : ox + (i / (count - 1)) * plotW;
        const leaf = mlGroups && c.includes(' / ') ? c.split(' / ').pop()!.trim() : c;
        return `<text x="${x.toFixed(1)}" y="${oy + plotH + (mlGroups ? 10 : 13)}" text-anchor="middle" font-size="${mlGroups ? '7.5' : '8.5'}" fill="#7D8698">${escapeSvg(leaf.slice(0, 5))}</text>`;
      })
      .join('');
    const mlSvg = mlGroups
      ? renderVerticalMultiLevelBracketsSvg(mlGroups, count, ox, oy + plotH, plotW, 'point')
      : '';
    const logTicksSvg = renderLogAxisTicksSvg(yScale, ox, oy, plotW, plotH, false);
    const trendSvg = renderTrendlineSvg(allSeriesCoords[0] ?? [], chart.trendline, valToY);
    const errSvg = renderErrorBarsSvg(
      chart.errorBars,
      allSeriesCoords,
      seriesList.map((s) => s.values),
      valToY
    );
    return `${svgOpen}${logTicksSvg}<line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/>${layers.join('')}${xLabels}${mlSvg}${errSvg}${trendSvg}${legendSvg}</svg>`;
  }

  // 14. HORIZONTAL BAR FAMILY (`bar`, `horizontalBar`, `barStacked`, `barPercentStacked`, `bar3d`, `barStacked3d`, `barPercentStacked3d`)
  const isHorizontalFamily =
    cType === 'bar' ||
    cType === 'horizontalBar' ||
    cType === 'barStacked' ||
    cType === 'barPercentStacked' ||
    cType === 'bar3d' ||
    cType === 'barStacked3d' ||
    cType === 'barPercentStacked3d';

  if (isHorizontalFamily) {
    const isStacked = cType.includes('Stacked');
    const isPercent = cType.includes('Percent');
    const is3d = cType.endsWith('3d');
    const { dx, dy } = is3d ? computeThreeDOffset(chart.threeD) : { dx: 0, dy: 0 };
    const count = Math.max(1, cats.length || primaryVals.length);
    const legendItems = seriesList.map((ser, sIdx) => ({
      label: ser.name,
      color: resolveSeriesStrokeOrFillColor(chart, palette, sIdx),
    }));
    const { svg: legendSvg, insets } = renderChartLegendGroupSvg(chart, legendItems);
    const ox = 52 + insets.left;
    const oy = 14 + insets.top;
    const plotW = Math.max(72, 178 - insets.left - insets.right);
    const plotH = Math.max(48, 104 - insets.top - insets.bottom);
    const slotH = plotH / count;
    const catTotals = Array.from({ length: count }, (_, i) =>
      seriesList.reduce((acc, s) => acc + Math.max(0, s.values[i] ?? 0), 0)
    );
    const xScale = buildValueAxisScale(
      isPercent ? [0, 100] : isStacked ? catTotals : seriesList.flatMap((s) => s.values),
      chart
    );
    const valToX = (v: number) => {
      const r = xScale.toRatio(v);
      return r === null ? null : ox + r * plotW;
    };

    const seriesCoords: Array<Array<{ x: number; y: number; rawVal: number }>> = seriesList.map(
      () => []
    );
    const groups: string[] = [];

    for (let i = 0; i < count; i++) {
      const rawCat = cats[i] ?? '';
      const leafCat =
        mlGroups && rawCat.includes(' / ') ? rawCat.split(' / ').pop()!.trim() : rawCat;
      const catLbl = `<text x="${ox - 4}" y="${(oy + i * slotH + slotH * 0.62).toFixed(1)}" text-anchor="end" font-size="${mlGroups ? '7.5' : '8.5'}" fill="#4E5565">${escapeSvg(leafCat.slice(0, 6))}</text>`;
      if (isStacked) {
        const barH = Math.min(20, Math.max(6, slotH * 0.62));
        const by = oy + i * slotH + (slotH - barH) / 2;
        let curX = ox;
        const segs = seriesList
          .map((ser, sIdx) => {
            const raw = Math.max(0, ser.values[i] ?? 0);
            const scaled = isPercent ? (raw / (catTotals[i] || 1)) * 100 : raw;
            const ratio = xScale.toRatio(scaled) ?? 0;
            const bw = Math.max(1.5, ratio * plotW);
            const bx = curX;
            curX += bw;
            seriesCoords[sIdx].push({ x: bx + bw, y: by + barH / 2, rawVal: raw });
            const fill = resolveSeriesStrokeOrFillColor(chart, palette, sIdx);
            return is3d
              ? renderExtruded3dRect(
                  bx,
                  by,
                  bw,
                  barH,
                  dx,
                  dy,
                  fill,
                  `data-series-index="${sIdx === 0 ? i : sIdx}"`
                )
              : `<rect data-series-index="${sIdx === 0 ? i : sIdx}" x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${bw.toFixed(1)}" height="${barH.toFixed(1)}" fill="${fill}"/>`;
          })
          .join('');
        groups.push(`<g data-category="${escapeSvg(cats[i] ?? '')}">${catLbl}${segs}</g>`);
      } else {
        const sCount = seriesList.length;
        const groupH = Math.min(22, Math.max(6, slotH * 0.72));
        const subH = Math.max(4, groupH / sCount);
        const startY = oy + i * slotH + (slotH - groupH) / 2;
        const bars = seriesList
          .map((ser, sIdx) => {
            const raw = ser.values[i] ?? 0;
            const ratio = xScale.toRatio(raw);
            if (ratio === null) return '';
            const bw = Math.max(2, ratio * plotW);
            const by = startY + sIdx * subH;
            seriesCoords[sIdx].push({ x: ox + bw, y: by + subH / 2, rawVal: raw });
            const fill =
              sCount > 1 || chart.series?.[sIdx]?.color
                ? resolveSeriesStrokeOrFillColor(chart, palette, sIdx)
                : palette[i % palette.length];
            return is3d
              ? renderExtruded3dRect(
                  ox,
                  by,
                  bw,
                  Math.max(3, subH - 1),
                  dx,
                  dy,
                  fill,
                  `data-series-index="${sIdx === 0 ? i : sIdx}"`
                )
              : `<rect data-series-index="${sIdx === 0 ? i : sIdx}" x="${ox}" y="${by.toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.max(3, subH - 1).toFixed(1)}" rx="2" fill="${fill}"/>`;
          })
          .join('');
        groups.push(`<g data-category="${escapeSvg(cats[i] ?? '')}">${catLbl}${bars}</g>`);
      }
    }

    const errSvg = renderErrorBarsSvg(
      chart.errorBars,
      seriesCoords,
      seriesList.map((s) => s.values),
      () => null,
      true,
      valToX
    );
    const mlSvg = mlGroups
      ? renderHorizontalMultiLevelBracketsSvg(mlGroups, count, ox, oy, plotH)
      : '';
    const logTicksSvg = renderLogAxisTicksSvg(xScale, ox, oy, plotW, plotH, true);
    return `${svgOpen}${logTicksSvg}<line x1="${ox}" y1="${oy - 2}" x2="${ox}" y2="${oy + plotH + 2}" stroke="#E3E5EA"/>${groups.join('')}${mlSvg}${errSvg}${legendSvg}</svg>`;
  }

  // 15. VERTICAL COLUMN FAMILY (`column`, `columnStacked`, `columnPercentStacked`, `column3d`, `columnStacked3d`, `columnPercentStacked3d`, `bar`, `stackedBar`)
  const isStacked =
    cType === 'stackedBar' || cType.includes('Stacked');
  const isPercent = cType.includes('Percent');
  const is3d = cType.endsWith('3d') || Boolean(chart.threeD);
  const { dx, dy } = is3d ? computeThreeDOffset(chart.threeD) : { dx: 0, dy: 0 };

  const colLegendItems = seriesList.map((ser, sIdx) => ({
    label: ser.name,
    color: resolveSeriesStrokeOrFillColor(chart, palette, sIdx),
  }));
  const { svg: colLegendSvg, insets: colInsets } = renderChartLegendGroupSvg(chart, colLegendItems);

  const ox = 26 + colInsets.left;
  const oy = 18 + colInsets.top;
  const plotW = Math.max(80, 214 - colInsets.left - colInsets.right);
  const plotH = Math.max(44, (mlGroups ? 76 : 86) - colInsets.top - colInsets.bottom);
  const count = Math.max(1, cats.length || primaryVals.length);
  const slotW = plotW / count;
  const catTotals = Array.from({ length: count }, (_, i) =>
    seriesList.reduce((acc, s) => acc + Math.max(0, s.values[i] ?? 0), 0)
  );
  const yScale = buildValueAxisScale(
    isPercent ? [0, 100] : isStacked ? catTotals : seriesList.flatMap((s) => s.values),
    chart
  );
  const valToY = (v: number) => {
    const r = yScale.toRatio(v);
    return r === null ? null : oy + plotH - r * plotH;
  };

  const seriesCoords: Array<Array<{ x: number; y: number; rawVal: number }>> = seriesList.map(
    () => []
  );
  const colGroups: string[] = [];

  for (let i = 0; i < count; i++) {
    const rawCat = cats[i] ?? '';
    const leafCat =
      mlGroups && rawCat.includes(' / ') ? rawCat.split(' / ').pop()!.trim() : rawCat;
    const xLbl = `<text x="${(ox + i * slotW + slotW / 2).toFixed(1)}" y="${oy + plotH + (mlGroups ? 10 : 14)}" text-anchor="middle" font-size="${mlGroups ? '7.5' : '8.5'}" fill="#7D8698">${escapeSvg(leafCat.slice(0, 6))}</text>`;
    if (isStacked) {
      const barW = Math.min(28, Math.max(8, slotW * 0.56));
      const bx = ox + i * slotW + (slotW - barW) / 2;
      let curBottom = oy + plotH;
      const segs = seriesList
        .map((ser, sIdx) => {
          const raw = Math.max(0, ser.values[i] ?? 0);
          const scaled = isPercent ? (raw / (catTotals[i] || 1)) * 100 : raw;
          const ratio = yScale.toRatio(scaled) ?? 0;
          const bh = Math.max(1.5, ratio * plotH);
          curBottom -= bh;
          seriesCoords[sIdx].push({ x: bx + barW / 2, y: curBottom, rawVal: raw });
          const fill = resolveSeriesStrokeOrFillColor(chart, palette, sIdx);
          return is3d
            ? renderExtruded3dRect(
                bx,
                curBottom,
                barW,
                bh,
                dx,
                dy,
                fill,
                `data-series-index="${sIdx === 0 ? i : sIdx}"`
              )
            : `<rect data-series-index="${sIdx === 0 ? i : sIdx}" x="${bx.toFixed(1)}" y="${curBottom.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" fill="${fill}"/>`;
        })
        .join('');
      colGroups.push(`<g data-category="${escapeSvg(cats[i] ?? '')}">${segs}${xLbl}</g>`);
    } else {
      const sCount = seriesList.length;
      const groupW = Math.min(34, Math.max(8, slotW * 0.68));
      const subW = Math.max(4, groupW / sCount);
      const startX = ox + i * slotW + (slotW - groupW) / 2;
      const cols = seriesList
        .map((ser, sIdx) => {
          const raw = ser.values[i] ?? 0;
          const ratio = yScale.toRatio(raw);
          if (ratio === null) return '';
          const bh = Math.max(2, ratio * plotH);
          const bx = startX + sIdx * subW;
          const by = oy + plotH - bh;
          seriesCoords[sIdx].push({ x: bx + subW / 2, y: by, rawVal: raw });
          const fill =
            sCount > 1 || chart.series?.[sIdx]?.color
              ? resolveSeriesStrokeOrFillColor(chart, palette, sIdx)
              : palette[i % palette.length];
          return is3d
            ? renderExtruded3dRect(
                bx,
                by,
                Math.max(3, subW - 1),
                bh,
                dx,
                dy,
                fill,
                `data-series-index="${sIdx === 0 ? i : sIdx}"`
              )
            : `<rect data-series-index="${sIdx === 0 ? i : sIdx}" x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${Math.max(3, subW - 1).toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="${fill}"/>`;
        })
        .join('');
      colGroups.push(`<g data-category="${escapeSvg(cats[i] ?? '')}">${cols}${xLbl}</g>`);
    }
  }

  const mlSvg = mlGroups
    ? renderVerticalMultiLevelBracketsSvg(mlGroups, count, ox, oy + plotH, plotW, 'slot')
    : '';
  const logTicksSvg = renderLogAxisTicksSvg(yScale, ox, oy, plotW, plotH, false);
  const trendSvg = renderTrendlineSvg(seriesCoords[0] ?? [], chart.trendline, valToY);
  const errSvg = renderErrorBarsSvg(
    chart.errorBars,
    seriesCoords,
    seriesList.map((s) => s.values),
    valToY
  );
  return `${svgOpen}${logTicksSvg}<line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#E3E5EA"/>${colGroups.join('')}${mlSvg}${errSvg}${trendSvg}${colLegendSvg}</svg>`;
}

/**
 * Builds worksheet data for a dedicated Chart Sheet tab (`isChartSheet: true`).
 */
export function buildChartSheetWorksheetData(
  chartSheetId: string,
  sheetName: string,
  chart: ISheetFloatingChart
): Partial<IWorksheetData> {
  return {
    id: chartSheetId,
    name: sheetName,
    rowCount: 32,
    columnCount: 16,
    custom: {
      isChartSheet: true,
      chartId: chart.id,
      sourceSheetId: chart.sourceSheetId ?? chart.sheetId ?? '',
      chartConfig: {
        ...chart,
        isChartSheet: true,
        sheetId: chartSheetId,
        sourceSheetId: chart.sourceSheetId ?? chart.sheetId ?? '',
      },
    },
    cellData: {
      0: {
        0: {
          v: chart.title || sheetName,
        },
      },
    },
  };
}

export const buildFloatingChartSvg = renderSheetChartSvg;

function parseChartHexRgb(hex: string): [number, number, number] {
  const clean = String(hex ?? '')
    .trim()
    .replace(/^#/, '');
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return [
      parseInt(clean[0] + clean[0], 16),
      parseInt(clean[1] + clean[1], 16),
      parseInt(clean[2] + clean[2], 16),
    ];
  }
  if (/^[0-9a-fA-F]{6,8}$/.test(clean)) {
    const rgb6 = clean.slice(-6);
    return [
      parseInt(rgb6.slice(0, 2), 16),
      parseInt(rgb6.slice(2, 4), 16),
      parseInt(rgb6.slice(4, 6), 16),
    ];
  }
  return [44, 83, 241];
}

function uint8ToBase64Clean(bytes: Uint8Array): string {
  let binary = '';
  const chunk = 0x8000;
  for (let offset = 0; offset < bytes.length; offset += chunk) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + chunk));
  }
  return btoa(binary);
}

/**
 * Pure-TS headless PNG rasterizer for floating & Chart-Sheet charts.
 * Produces a valid RFC-2083 PNG byte buffer with exact `\x89PNG\r\n\x1a\n` header
 * and big-endian `IHDR` `(width, height)` dimensions without `node:*` or native canvas dependencies.
 */
export function renderSheetChartPngBytes(
  chart: ISheetFloatingChart,
  data: ISheetResolvedChartData,
  width = 480,
  height = 288
): Uint8Array {
  const w = Math.max(1, Math.min(4096, Math.round(Number(width) || chart.width || 480)));
  const h = Math.max(1, Math.min(4096, Math.round(Number(height) || chart.height || 288)));
  const rgb = new Uint8Array(w * h * 3);
  rgb.fill(255);

  const setPx = (x: number, y: number, r: number, g: number, b: number) => {
    const ix = Math.round(x);
    const iy = Math.round(y);
    if (ix < 0 || ix >= w || iy < 0 || iy >= h) return;
    const off = (iy * w + ix) * 3;
    rgb[off] = r;
    rgb[off + 1] = g;
    rgb[off + 2] = b;
  };

  const fillRect = (
    x0: number,
    y0: number,
    rw: number,
    rh: number,
    color: [number, number, number]
  ) => {
    const sx = Math.max(0, Math.floor(x0));
    const sy = Math.max(0, Math.floor(y0));
    const ex = Math.min(w - 1, Math.floor(x0 + rw - 1));
    const ey = Math.min(h - 1, Math.floor(y0 + rh - 1));
    for (let py = sy; py <= ey; py++) {
      let off = (py * w + sx) * 3;
      for (let px = sx; px <= ex; px++) {
        rgb[off] = color[0];
        rgb[off + 1] = color[1];
        rgb[off + 2] = color[2];
        off += 3;
      }
    }
  };

  const drawLine = (
    x0: number,
    y0: number,
    x1: number,
    y1: number,
    color: [number, number, number],
    thickness = 1
  ) => {
    const steps = Math.max(1, Math.ceil(Math.hypot(x1 - x0, y1 - y0)));
    const half = Math.max(0, Math.floor((thickness - 1) / 2));
    for (let s = 0; s <= steps; s++) {
      const t = s / steps;
      const cx = x0 + (x1 - x0) * t;
      const cy = y0 + (y1 - y0) * t;
      for (let dy = -half; dy <= half; dy++) {
        for (let dx = -half; dx <= half; dx++) {
          setPx(cx + dx, cy + dy, color[0], color[1], color[2]);
        }
      }
    }
  };

  // Frame border
  if (w >= 4 && h >= 4) {
    const borderCol: [number, number, number] = [227, 229, 234];
    drawLine(0, 0, w - 1, 0, borderCol);
    drawLine(0, h - 1, w - 1, h - 1, borderCol);
    drawLine(0, 0, 0, h - 1, borderCol);
    drawLine(w - 1, 0, w - 1, h - 1, borderCol);
  }

  const themeObj = getRegisteredChartTheme(chart.theme);
  const rawThemePalette = themeObj?.color ?? themeObj?.colors ?? themeObj?.palette;
  const themeColors = Array.isArray(rawThemePalette)
    ? (rawThemePalette as string[]).filter((c) => typeof c === 'string')
    : undefined;
  const palette =
    chart.palette && chart.palette.length > 0
      ? chart.palette
      : themeColors && themeColors.length > 0
        ? themeColors
        : DEFAULT_NEUTRAL_BLUE_PALETTE;

  const seriesList =
    data.series.length > 0 ? data.series : [{ name: 'Series 1', values: [10, 20, 15] }];
  const cType = normalizeChartTypeString(chart.chartType);

  const padX = Math.max(4, Math.round(w * 0.1));
  const padTop = Math.max(4, Math.round(h * 0.14));
  const padBot = Math.max(4, Math.round(h * 0.16));
  const plotW = Math.max(1, w - padX * 2);
  const plotH = Math.max(1, h - padTop - padBot);

  if (
    cType === 'pie' ||
    cType === 'doughnut' ||
    cType === 'rose' ||
    cType === 'pieOfPie' ||
    cType === 'barOfPie' ||
    cType === 'pie3d'
  ) {
    const vals = (seriesList[0]?.values ?? [1]).map((v) => Math.max(0, Number(v) || 0));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = w / 2;
    const cy = h / 2;
    const outerR = Math.max(2, Math.min(plotW, plotH) * 0.45);
    const innerR = cType === 'doughnut' ? outerR * 0.52 : 0;
    const cumAngles: number[] = [];
    let acc = 0;
    for (const v of vals) {
      acc += (v / total) * Math.PI * 2;
      cumAngles.push(acc);
    }
    const minY = Math.max(0, Math.floor(cy - outerR));
    const maxY = Math.min(h - 1, Math.ceil(cy + outerR));
    const minX = Math.max(0, Math.floor(cx - outerR));
    const maxX = Math.min(w - 1, Math.ceil(cx + outerR));
    for (let py = minY; py <= maxY; py++) {
      for (let px = minX; px <= maxX; px++) {
        const dx = px - cx;
        const dy = py - cy;
        const dist = Math.hypot(dx, dy);
        if (dist > outerR || dist < innerR) continue;
        let ang = Math.atan2(dy, dx) + Math.PI / 2;
        if (ang < 0) ang += Math.PI * 2;
        let sliceIdx = cumAngles.findIndex((a) => ang <= a);
        if (sliceIdx < 0) sliceIdx = Math.max(0, vals.length - 1);
        const col = parseChartHexRgb(palette[sliceIdx % palette.length]);
        setPx(px, py, col[0], col[1], col[2]);
      }
    }
    return encodeRgbPixelsToPngBytes(w, h, rgb);
  }

  // Gridlines & baseline for cartesian charts
  const gridCol: [number, number, number] = [241, 245, 249];
  for (let g = 0; g <= 4; g++) {
    const gy = padTop + (plotH * g) / 4;
    drawLine(padX, gy, padX + plotW, gy, g === 4 ? [203, 213, 225] : gridCol);
  }

  const allVals = seriesList.flatMap((s) => s.values.map((v) => Math.max(0, Number(v) || 0)));
  const maxVal = Math.max(1, ...allVals);
  const count = Math.max(1, ...seriesList.map((s) => s.values.length));

  if (cType.startsWith('line') || cType.startsWith('area') || cType === 'scatter') {
    seriesList.forEach((ser, sIdx) => {
      const col = parseChartHexRgb(resolveSeriesStrokeOrFillColor(chart, palette, sIdx));
      const pts: Array<{ x: number; y: number }> = [];
      for (let i = 0; i < ser.values.length; i++) {
        const val = Math.max(0, Number(ser.values[i]) || 0);
        const px =
          ser.values.length <= 1
            ? padX + plotW / 2
            : padX + (i / (ser.values.length - 1)) * plotW;
        const py = padTop + plotH - (val / maxVal) * plotH;
        pts.push({ x: px, y: py });
      }
      for (let i = 0; i < pts.length - 1; i++) {
        if (cType !== 'scatter') {
          drawLine(pts[i].x, pts[i].y, pts[i + 1].x, pts[i + 1].y, col, 2);
        }
      }
      for (const pt of pts) {
        fillRect(pt.x - 2, pt.y - 2, 5, 5, col);
      }
    });
    return encodeRgbPixelsToPngBytes(w, h, rgb);
  }

  if (cType.startsWith('bar')) {
    const slotH = plotH / count;
    const sCount = Math.max(1, seriesList.length);
    for (let i = 0; i < count; i++) {
      const groupH = Math.max(2, slotH * 0.68);
      const subH = Math.max(1, groupH / sCount);
      const startY = padTop + i * slotH + (slotH - groupH) / 2;
      seriesList.forEach((ser, sIdx) => {
        const val = Math.max(0, Number(ser.values[i]) || 0);
        const bw = Math.max(1, (val / maxVal) * plotW);
        const col = parseChartHexRgb(
          sCount > 1
            ? resolveSeriesStrokeOrFillColor(chart, palette, sIdx)
            : palette[i % palette.length]
        );
        fillRect(padX, startY + sIdx * subH, bw, Math.max(1, subH - 1), col);
      });
    }
    return encodeRgbPixelsToPngBytes(w, h, rgb);
  }

  // Column / Waterfall / Combo / Default cartesian bars
  const slotW = plotW / count;
  const sCount = Math.max(1, seriesList.length);
  for (let i = 0; i < count; i++) {
    const groupW = Math.max(2, slotW * 0.68);
    const subW = Math.max(1, groupW / sCount);
    const startX = padX + i * slotW + (slotW - groupW) / 2;
    seriesList.forEach((ser, sIdx) => {
      const val = Math.max(0, Number(ser.values[i]) || 0);
      const bh = Math.max(1, (val / maxVal) * plotH);
      const col = parseChartHexRgb(
        sCount > 1
          ? resolveSeriesStrokeOrFillColor(chart, palette, sIdx)
          : palette[i % palette.length]
      );
      fillRect(startX + sIdx * subW, padTop + plotH - bh, Math.max(1, subW - 1), bh, col);
    });
  }

  return encodeRgbPixelsToPngBytes(w, h, rgb);
}

/**
 * Exports a floating or Chart-Sheet chart to standalone vector SVG markup.
 */
export function exportWorkbookChartSvg(
  workbookData: Partial<IWorkbookData>,
  charts: ISheetFloatingChart[],
  sheetId: string,
  chartId?: string,
  options?: ISheetChartSvgRenderOptions
): string {
  const targetChart =
    (chartId ? charts.find((c) => c.id === chartId) : undefined) ??
    charts.find((c) => c.sheetId === sheetId || c.id === sheetId);
  if (!targetChart) return '';
  const sourceId = targetChart.sourceSheetId || targetChart.sheetId || sheetId;
  const srcSheet = findSheetByIdOrName(workbookData, sourceId);
  const resolved = resolveSheetChartData(srcSheet, targetChart, workbookData);
  return renderSheetChartSvg(targetChart, resolved, options);
}

/**
 * Exports a floating or Chart-Sheet chart to a valid `data:image/png;base64,...` URI
 * at the requested `(width, height)` dimensions.
 */
export function exportWorkbookChartPngDataUrl(
  workbookData: Partial<IWorkbookData>,
  charts: ISheetFloatingChart[],
  sheetId: string,
  chartId?: string,
  options?: ISheetChartSvgRenderOptions
): string {
  const targetChart =
    (chartId ? charts.find((c) => c.id === chartId) : undefined) ??
    charts.find((c) => c.sheetId === sheetId || c.id === sheetId);
  const fallbackChart: ISheetFloatingChart = targetChart ?? {
    id: chartId || 'chart_fallback',
    sheetId,
    title: '',
    chartType: 'column',
    categoryRange: '',
    valueRange: '',
    left: 0,
    top: 0,
    width: options?.width ?? 480,
    height: options?.height ?? 288,
  };
  const sourceId = fallbackChart.sourceSheetId || fallbackChart.sheetId || sheetId;
  const srcSheet = findSheetByIdOrName(workbookData, sourceId);
  const resolved = targetChart
    ? resolveSheetChartData(srcSheet, targetChart, workbookData)
    : { categories: [], series: [] };
  const targetW = options?.width ?? fallbackChart.width ?? 480;
  const targetH = options?.height ?? fallbackChart.height ?? 288;
  const pngBytes = renderSheetChartPngBytes(fallbackChart, resolved, targetW, targetH);
  return `data:image/png;base64,${uint8ToBase64Clean(pngBytes)}`;
}
