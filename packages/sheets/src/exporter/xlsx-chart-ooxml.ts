import type { ICellData, IRange, IWorkbookData, IWorksheetData } from '@univerjs/core';
import type {
  ISheetChartSeries,
  ISheetFloatingChart,
  SheetChartLegendPosition,
  SheetFloatingChartType,
} from '../types/sheet-report';
import { colIndexToLetter, parseA1Range } from '../utils/sheet-dataset-engine';

/**
 * Native OOXML chart (`xl/charts/chartN.xml`) mapping for the common chart families that
 * `ISheetFloatingChart` can represent losslessly: column / bar / line (standard & smooth,
 * clustered / stacked / percent stacked) / area (standard / stacked / percent stacked),
 * pie and doughnut, with column- or row-oriented series, explicit `ISheetChartSeries[]`
 * (non-contiguous, cross-sheet, custom header `nameRef` or literal `name`, per-series color,
 * smooth curve, marker visibility), and legend visibility/position.
 * Anything else returns `null` and stays reported as `UNSUPPORTED_CHART`.
 */

const EMU_PER_PIXEL = 9525;
const DEFAULT_COLUMN_WIDTH = 88;
const DEFAULT_ROW_HEIGHT = 24;
const MAX_COLUMN_INDEX = 16383;
const MAX_ROW_INDEX = 1048575;
const NS = '(?:[\\w-]+:)?';

const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const DRAWING_MAIN_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Office 2007-2010 default accent colors. Written explicitly into every series / data point so
 * consumers that do not resolve theme-based automatic fills (e.g. LibreOffice Calc) still render
 * visible bars, lines, areas and slices.
 */
const DEFAULT_SERIES_COLORS = ['4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646'];

function defaultSeriesColor(index: number): string {
  return DEFAULT_SERIES_COLORS[index % DEFAULT_SERIES_COLORS.length];
}

function normalizeRgbHex6(raw: string | undefined): string | null {
  if (!raw) return null;
  const clean = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return clean.toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return clean
      .split('')
      .map((ch) => ch + ch)
      .join('')
      .toUpperCase();
  }
  if (/^[0-9a-fA-F]{8}$/.test(clean)) return clean.slice(-6).toUpperCase();
  return null;
}

function solidFillXml(rgb: string): string {
  return `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
}

export const XLSX_CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const XLSX_CHART_REL_TYPE = `${REL_NS}/chart`;

type NativeGrouping = 'clustered' | 'stacked' | 'percentStacked' | 'standard';

interface INativeChartSpec {
  group: 'barChart' | 'lineChart' | 'areaChart' | 'pieChart' | 'doughnutChart';
  barDir?: 'col' | 'bar';
  grouping?: NativeGrouping;
  defaultSmooth?: boolean;
}

const NATIVE_CHART_SPECS: Partial<Record<SheetFloatingChartType, INativeChartSpec>> = {
  column: { group: 'barChart', barDir: 'col', grouping: 'clustered' },
  columnStacked: { group: 'barChart', barDir: 'col', grouping: 'stacked' },
  columnPercentStacked: { group: 'barChart', barDir: 'col', grouping: 'percentStacked' },
  bar: { group: 'barChart', barDir: 'bar', grouping: 'clustered' },
  barStacked: { group: 'barChart', barDir: 'bar', grouping: 'stacked' },
  barPercentStacked: { group: 'barChart', barDir: 'bar', grouping: 'percentStacked' },
  line: { group: 'lineChart', grouping: 'standard' },
  lineStacked: { group: 'lineChart', grouping: 'stacked' },
  linePercentStacked: { group: 'lineChart', grouping: 'percentStacked' },
  lineSmooth: { group: 'lineChart', grouping: 'standard', defaultSmooth: true },
  lineStackedSmooth: { group: 'lineChart', grouping: 'stacked', defaultSmooth: true },
  linePercentStackedSmooth: { group: 'lineChart', grouping: 'percentStacked', defaultSmooth: true },
  area: { group: 'areaChart', grouping: 'standard' },
  areaStacked: { group: 'areaChart', grouping: 'stacked' },
  areaPercentStacked: { group: 'areaChart', grouping: 'percentStacked' },
  pie: { group: 'pieChart' },
  doughnut: { group: 'doughnutChart' },
};

const LEGEND_POS_TO_OOXML: Record<SheetChartLegendPosition, string> = {
  right: 'r',
  top: 't',
  bottom: 'b',
  left: 'l',
  topRight: 'tr',
};

const OOXML_TO_LEGEND_POS: Record<string, SheetChartLegendPosition> = {
  r: 'right',
  t: 'top',
  b: 'bottom',
  l: 'left',
  tr: 'topRight',
};

export function isXlsxNativeChartType(chartType: SheetFloatingChartType | undefined): boolean {
  return Boolean(chartType && NATIVE_CHART_SPECS[chartType]);
}

function isOneDimensionalRange(range: IRange): boolean {
  return range.startColumn === range.endColumn || range.startRow === range.endRow;
}

/** Whether a template chart is written as a native XLSX chart by the browser exporter */
export function isXlsxNativeExportableChart(chart: Partial<ISheetFloatingChart> | undefined): boolean {
  if (!chart || chart.isChartSheet || !isXlsxNativeChartType(chart.chartType)) {
    return false;
  }
  if (Array.isArray(chart.series) && chart.series.length > 0) {
    for (const s of chart.series) {
      const val = parseQualifiedRangeRef(s?.valueRange);
      if (!val || !isOneDimensionalRange(val.range)) return false;
      const rawCat = s.categoryRange !== undefined ? s.categoryRange : chart.categoryRange;
      if (rawCat && rawCat.trim() !== '' && !parseQualifiedRangeRef(rawCat)) return false;
      if (typeof s.nameRef === 'string' && s.nameRef.trim() !== '' && !parseQualifiedRangeRef(s.nameRef)) {
        return false;
      }
    }
    return true;
  }
  if (chart.valueRange !== undefined && !parseQualifiedRangeRef(chart.valueRange)) {
    return false;
  }
  if (chart.categoryRange && chart.categoryRange.trim() !== '' && !parseQualifiedRangeRef(chart.categoryRange)) {
    return false;
  }
  return true;
}

function escapeXml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function unescapeXml(str: string): string {
  return str
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

function tagBlock(xml: string | undefined, name: string): string | undefined {
  if (!xml) return undefined;
  return xml.match(new RegExp(`<${NS}${name}\\b[^>]*>([\\s\\S]*?)</${NS}${name}>`))?.[1];
}

function tagVal(xml: string | undefined, name: string): string | undefined {
  if (!xml) return undefined;
  return xml.match(new RegExp(`<${NS}${name}\\b[^>]*\\bval="([^"]*)"`))?.[1];
}

/**
 * Parses an OOXML `CT_Boolean` element (`<c:smooth/>` without `@val` defaults to `true`;
 * `val="1"|"true"` -> `true`; `val="0"|"false"` -> `false`; absent tag -> `undefined`).
 */
function parseOoxmlBoolTag(xml: string | undefined, name: string): boolean | undefined {
  if (!xml) return undefined;
  const m = xml.match(new RegExp(`<${NS}${name}\\b([^>]*)(?:/>|>[\\s\\S]*?</${NS}${name}>)`));
  if (!m) return undefined;
  const valMatch = m[1].match(/\bval="([^"]*)"/);
  if (!valMatch) return true;
  const v = valMatch[1].trim().toLowerCase();
  if (v === '0' || v === 'false') return false;
  if (v === '1' || v === 'true') return true;
  return Boolean(v);
}

function refFormula(block: string | undefined): string | undefined {
  const f = block?.match(new RegExp(`<${NS}f>([\\s\\S]*?)</${NS}f>`))?.[1];
  return f ? unescapeXml(f).trim() : undefined;
}

export interface IQualifiedRange {
  sheetName?: string;
  range: IRange;
}

function stripOuterParens(raw: string): string {
  let trimmed = raw.trim();
  while (trimmed.startsWith('(') && trimmed.endsWith(')')) {
    let depth = 0;
    let inQuotes = false;
    let wrapsAll = true;
    for (let i = 0; i < trimmed.length; i++) {
      const ch = trimmed[i];
      if (ch === "'") {
        inQuotes = !inQuotes;
      } else if (!inQuotes) {
        if (ch === '(') depth++;
        else if (ch === ')') {
          depth--;
          if (depth === 0 && i < trimmed.length - 1) {
            wrapsAll = false;
            break;
          }
        }
      }
    }
    if (!wrapsAll || depth !== 0) break;
    trimmed = trimmed.slice(1, -1).trim();
  }
  return trimmed;
}

/** Parses `'Sheet 1'!$A$2:$A$9`, `('Sheet 1'!$A$2:$A$9)`, `Sheet1!B2` or `B2:C9` (single area only) */
export function parseQualifiedRangeRef(ref: string | undefined): IQualifiedRange | null {
  if (!ref) return null;
  const trimmed = stripOuterParens(ref);
  if (!trimmed) return null;
  const m = trimmed.match(/^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/);
  const sheetName = m ? (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]) : undefined;
  const range = parseA1Range(m ? m[3] : trimmed);
  return range ? { sheetName, range } : null;
}

export function formatQualifiedRangeRef(sheetName: string | undefined, range: IRange): string {
  const start = `$${colIndexToLetter(range.startColumn)}$${range.startRow + 1}`;
  const end = `$${colIndexToLetter(range.endColumn)}$${range.endRow + 1}`;
  const a1 = start === end ? start : `${start}:${end}`;
  return sheetName ? `'${sheetName.replace(/'/g, "''")}'!${a1}` : a1;
}

export interface IXlsxChartPartInfo {
  chartType: SheetFloatingChartType;
  title: string;
  categoryRange: string;
  valueRange: string;
  palette?: string[];
  smooth?: boolean;
  showLegend?: boolean;
  legendPosition?: SheetChartLegendPosition;
  legendOverlay?: boolean;
  seriesOrientation?: 'columns' | 'rows';
  hasSeriesHeader?: boolean;
  series?: ISheetChartSeries[];
  plotVisibleOnly?: boolean;
  yAxisScale?: 'log';
  logBase?: number;
}

function resolveChartType(group: string, groupXmlWithoutSer: string): SheetFloatingChartType | null {
  if (group === 'pieChart') return 'pie';
  if (group === 'doughnutChart') return 'doughnut';
  const grouping =
    tagVal(groupXmlWithoutSer, 'grouping') ?? (group === 'barChart' ? 'clustered' : 'standard');
  const suffix =
    grouping === 'stacked'
      ? 'Stacked'
      : grouping === 'percentStacked'
        ? 'PercentStacked'
        : grouping === 'clustered' || grouping === 'standard'
          ? ''
          : null;
  if (suffix === null) return null;
  if (group === 'barChart') {
    const base = tagVal(groupXmlWithoutSer, 'barDir') === 'bar' ? 'bar' : 'column';
    return `${base}${suffix}` as SheetFloatingChartType;
  }
  if (group === 'lineChart') return `line${suffix}` as SheetFloatingChartType;
  if (group === 'areaChart') return `area${suffix}` as SheetFloatingChartType;
  return null;
}

type ParsedSeriesTx =
  | { kind: 'none' }
  | { kind: 'ref'; parsed: IQualifiedRange; ref: string }
  | { kind: 'literal'; text: string };

interface IParsedOoxmlSeries {
  order: number;
  val: IQualifiedRange;
  valRef: string;
  cat: IQualifiedRange | null;
  catRef: string;
  tx: ParsedSeriesTx;
  color?: string;
  rawSmooth?: boolean;
  showMarker?: boolean;
  dPtColors?: string[];
}

/**
 * Maps one native chart part into the neutral `ISheetFloatingChart` shape.
 * Returns `null` (caller keeps `UNSUPPORTED_CHART`) for combo/secondary-axis plots, 3D or other
 * unsupported families, 2D series `<c:val>` ranges, or multi-area union references.
 */
export function parseXlsxChartPart(chartXml: string): IXlsxChartPartInfo | null {
  const chartBody = tagBlock(chartXml, 'chart');
  const plotArea = tagBlock(chartBody, 'plotArea');
  if (!chartBody || !plotArea) return null;

  const groups = Array.from(plotArea.matchAll(new RegExp(`<${NS}(\\w+Chart)\\b`, 'g'))).map((m) => m[1]);
  if (groups.length !== 1) return null;
  const group = groups[0];
  const groupXml = tagBlock(plotArea, group);
  if (!groupXml) return null;

  const groupXmlWithoutSer = groupXml.replace(
    new RegExp(`<${NS}ser\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}ser>)`, 'g'),
    ''
  );
  const chartType = resolveChartType(group, groupXmlWithoutSer);
  if (!chartType) return null;

  const groupSmooth = group === 'lineChart' ? parseOoxmlBoolTag(groupXmlWithoutSer, 'smooth') : undefined;
  const groupMarker = group === 'lineChart' ? parseOoxmlBoolTag(groupXmlWithoutSer, 'marker') : undefined;

  const parsedSeries: IParsedOoxmlSeries[] = [];
  let serXmlIdx = 0;
  for (const serMatch of groupXml.matchAll(new RegExp(`<${NS}ser\\b[^>]*>([\\s\\S]*?)</${NS}ser>`, 'g'))) {
    const ser = serMatch[1];
    const orderRaw = Number(tagVal(ser, 'order'));
    const order = Number.isFinite(orderRaw) ? orderRaw : serXmlIdx;
    serXmlIdx++;

    const valBlock = tagBlock(ser, 'val');
    const val = parseQualifiedRangeRef(refFormula(valBlock));
    if (!val || !isOneDimensionalRange(val.range)) return null;
    const valRef = formatQualifiedRangeRef(val.sheetName, val.range);

    const catBlock = tagBlock(ser, 'cat');
    let cat: IQualifiedRange | null = null;
    let catRef = '';
    if (catBlock) {
      const catFormula = refFormula(catBlock);
      if (catFormula !== undefined) {
        cat = parseQualifiedRangeRef(catFormula);
        if (!cat) return null;
        catRef = formatQualifiedRangeRef(cat.sheetName, cat.range);
      }
    }

    const dPtColors: string[] = [];
    if (group === 'pieChart' || group === 'doughnutChart') {
      for (const dPtMatch of ser.matchAll(new RegExp(`<${NS}dPt\\b[^>]*>([\\s\\S]*?)</${NS}dPt>`, 'g'))) {
        const dPtSpPr = tagBlock(dPtMatch[1], 'spPr');
        const hex = dPtSpPr?.match(new RegExp(`<${NS}srgbClr\\b[^>]*\\bval="([0-9A-Fa-f]{6})"`))?.[1];
        if (hex) dPtColors.push(`#${hex.toUpperCase()}`);
      }
    }

    const serDirectXml = ser.replace(
      new RegExp(
        `<${NS}(?:dPt|dLbls|trendline|errBars)\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}(?:dPt|dLbls|trendline|errBars)>)`,
        'g'
      ),
      ''
    );

    const txBlock = tagBlock(serDirectXml, 'tx');
    let tx: ParsedSeriesTx = { kind: 'none' };
    if (txBlock) {
      const txFormula = refFormula(txBlock);
      if (txFormula !== undefined) {
        const txParsed = parseQualifiedRangeRef(txFormula);
        if (!txParsed) return null;
        tx = {
          kind: 'ref',
          parsed: txParsed,
          ref: formatQualifiedRangeRef(txParsed.sheetName ?? val.sheetName, txParsed.range),
        };
      } else {
        const richRuns = Array.from(
          txBlock.matchAll(new RegExp(`<${NS}t>([\\s\\S]*?)</${NS}t>`, 'g'))
        ).map((m) => unescapeXml(m[1]));
        const vBody = tagBlock(txBlock, 'v');
        const literal =
          richRuns.length > 0 ? richRuns.join('') : vBody !== undefined ? unescapeXml(vBody) : '';
        if (literal !== '') {
          tx = { kind: 'literal', text: literal };
        }
      }
    }

    const serSpPr = tagBlock(serDirectXml, 'spPr');
    const srgbMatch = serSpPr?.match(new RegExp(`<${NS}srgbClr\\b[^>]*\\bval="([0-9A-Fa-f]{6})"`))?.[1];
    const color = srgbMatch ? `#${srgbMatch.toUpperCase()}` : undefined;

    const rawSmooth = group === 'lineChart' ? parseOoxmlBoolTag(serDirectXml, 'smooth') : undefined;

    let showMarker: boolean | undefined;
    if (group === 'lineChart') {
      const markerBlock = tagBlock(serDirectXml, 'marker');
      const symbolVal = tagVal(markerBlock, 'symbol');
      if (symbolVal === 'none') {
        showMarker = false;
      } else if (symbolVal) {
        showMarker = true;
      } else if (groupMarker === false) {
        showMarker = false;
      }
    }

    parsedSeries.push({
      order,
      val,
      valRef,
      cat,
      catRef,
      tx,
      color,
      rawSmooth,
      showMarker,
      ...(dPtColors.length > 0 ? { dPtColors } : {}),
    });
  }

  if (parsedSeries.length === 0) return null;
  parsedSeries.sort((a, b) => a.order - b.order);

  // Determine orientation & contiguous rectangle eligibility
  const first = parsedSeries[0];
  const firstSheet = first.val.sheetName;
  const sameSheetAndCat = parsedSeries.every(
    (s) => s.val.sheetName === firstSheet && s.catRef === first.catRef
  );

  const isSingle1x1 =
    parsedSeries.length === 1 &&
    first.val.range.startRow === first.val.range.endRow &&
    first.val.range.startColumn === first.val.range.endColumn;

  const preferRowForSingle1x1 =
    isSingle1x1 &&
    ((first.tx.kind === 'ref' &&
      first.tx.parsed.range.startRow === first.val.range.startRow &&
      first.tx.parsed.range.startColumn === first.val.range.startColumn - 1) ||
      (first.tx.kind !== 'ref' &&
        first.cat !== null &&
        first.cat.range.startRow === first.cat.range.endRow &&
        first.cat.range.endColumn > first.cat.range.startColumn));

  const isContiguousCols =
    !preferRowForSingle1x1 &&
    sameSheetAndCat &&
    parsedSeries.every(
      (s, i) =>
        s.val.range.startColumn === s.val.range.endColumn &&
        s.val.range.startRow === first.val.range.startRow &&
        s.val.range.endRow === first.val.range.endRow &&
        (i === 0 || s.val.range.startColumn === parsedSeries[i - 1].val.range.startColumn + 1)
    );

  const isContiguousRows =
    !isContiguousCols &&
    sameSheetAndCat &&
    parsedSeries.every(
      (s, i) =>
        s.val.range.startRow === s.val.range.endRow &&
        s.val.range.startColumn === first.val.range.startColumn &&
        s.val.range.endColumn === first.val.range.endColumn &&
        (i === 0 || s.val.range.startRow === parsedSeries[i - 1].val.range.startRow + 1)
    );

  const inferredOrientation: 'columns' | 'rows' =
    isContiguousRows ||
    parsedSeries.every(
      (s) => s.val.range.startRow === s.val.range.endRow && s.val.range.endColumn > s.val.range.startColumn
    )
      ? 'rows'
      : 'columns';

  const matchesAdjacentHeader = (s: IParsedOoxmlSeries, orient: 'columns' | 'rows'): boolean => {
    const expRow = orient === 'rows' ? s.val.range.startRow : s.val.range.startRow - 1;
    const expCol = orient === 'rows' ? s.val.range.startColumn - 1 : s.val.range.startColumn;
    if (expRow < 0 || expCol < 0) {
      return s.tx.kind === 'none';
    }
    if (s.tx.kind !== 'ref') return false;
    return (
      (s.tx.parsed.sheetName ?? s.val.sheetName) === s.val.sheetName &&
      s.tx.parsed.range.startRow === expRow &&
      s.tx.parsed.range.endRow === expRow &&
      s.tx.parsed.range.startColumn === expCol &&
      s.tx.parsed.range.endColumn === expCol
    );
  };

  const allStandardHeader =
    (isContiguousCols || isContiguousRows) &&
    parsedSeries.every((s) => matchesAdjacentHeader(s, inferredOrientation));
  const allNoHeader = parsedSeries.every((s) => s.tx.kind === 'none');

  // Smoothness evaluation for `<c:lineChart>`
  const effSmoothFlags =
    group === 'lineChart'
      ? parsedSeries.map((s) => (s.rawSmooth !== undefined ? s.rawSmooth : Boolean(groupSmooth)))
      : [];
  const allSmooth = group === 'lineChart' && effSmoothFlags.length > 0 && effSmoothFlags.every(Boolean);
  const anySmooth = group === 'lineChart' && effSmoothFlags.some(Boolean);
  const hasMixedSmooth = anySmooth && !allSmooth;

  const anyMarkerHidden = parsedSeries.some((s) => s.showMarker === false);

  // Palette / custom color detection
  let palette: string[] | undefined;
  if (group === 'pieChart' || group === 'doughnutChart') {
    const sliceColors = first.dPtColors;
    if (
      sliceColors &&
      sliceColors.some((c, i) => c.slice(1).toUpperCase() !== defaultSeriesColor(i))
    ) {
      palette = sliceColors;
    }
  } else {
    const anyCustomSeriesColor = parsedSeries.some(
      (s, i) => s.color !== undefined && s.color.slice(1).toUpperCase() !== defaultSeriesColor(i)
    );
    if (anyCustomSeriesColor) {
      palette = parsedSeries.map((s, i) => s.color ?? `#${defaultSeriesColor(i)}`);
    }
  }

  const needsExplicitSeries =
    !(isContiguousCols || isContiguousRows) ||
    !(allStandardHeader || allNoHeader) ||
    hasMixedSmooth ||
    anyMarkerHidden;

  const categoryRange = first.catRef;
  let valueRange: string;
  if (isContiguousCols) {
    valueRange = formatQualifiedRangeRef(firstSheet, {
      startRow: first.val.range.startRow,
      endRow: first.val.range.endRow,
      startColumn: first.val.range.startColumn,
      endColumn: parsedSeries[parsedSeries.length - 1].val.range.endColumn,
    });
  } else if (isContiguousRows) {
    valueRange = formatQualifiedRangeRef(firstSheet, {
      startRow: first.val.range.startRow,
      endRow: parsedSeries[parsedSeries.length - 1].val.range.endRow,
      startColumn: first.val.range.startColumn,
      endColumn: first.val.range.endColumn,
    });
  } else if (parsedSeries.every((s) => s.val.sheetName === firstSheet)) {
    valueRange = formatQualifiedRangeRef(firstSheet, {
      startRow: Math.min(...parsedSeries.map((s) => s.val.range.startRow)),
      endRow: Math.max(...parsedSeries.map((s) => s.val.range.endRow)),
      startColumn: Math.min(...parsedSeries.map((s) => s.val.range.startColumn)),
      endColumn: Math.max(...parsedSeries.map((s) => s.val.range.endColumn)),
    });
  } else {
    valueRange = first.valRef;
  }

  const series: ISheetChartSeries[] | undefined = needsExplicitSeries
    ? parsedSeries.map((s, i) => {
        const item: ISheetChartSeries = {
          valueRange: s.valRef,
        };
        if (s.catRef !== categoryRange) {
          item.categoryRange = s.catRef;
        }
        if (s.tx.kind === 'literal') {
          item.name = s.tx.text;
        } else if (s.tx.kind === 'ref') {
          item.nameRef = s.tx.ref;
        } else {
          item.nameRef = null;
        }
        if (s.color) {
          item.color = s.color;
        }
        if (hasMixedSmooth) {
          item.smooth = effSmoothFlags[i];
        }
        if (s.showMarker === false) {
          item.showMarker = false;
        }
        return item;
      })
    : undefined;

  // Chart title lives in `<c:chart>` before `<c:plotArea>` (axis titles are ignored)
  const plotAreaPos = chartBody.search(new RegExp(`<${NS}plotArea\\b`));
  const head = plotAreaPos >= 0 ? chartBody.slice(0, plotAreaPos) : '';
  const titleXml = tagBlock(head, 'title');
  let title = '';
  if (titleXml) {
    const runs = Array.from(titleXml.matchAll(new RegExp(`<${NS}t>([\\s\\S]*?)</${NS}t>`, 'g'))).map((m) =>
      unescapeXml(m[1])
    );
    title = runs.length > 0 ? runs.join('') : unescapeXml(tagBlock(titleXml, 'v') ?? '');
  }

  // Legend lives in `<c:chart>` outside `<c:plotArea>`
  const chartBodyWithoutPlotArea = chartBody.replace(
    new RegExp(`<${NS}plotArea\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${NS}plotArea>)`, 'g'),
    ''
  );
  const legendXml = tagBlock(chartBodyWithoutPlotArea, 'legend');
  const selfClosingLegend =
    legendXml === undefined && new RegExp(`<${NS}legend\\b[^>]*/>`).test(chartBodyWithoutPlotArea);
  let showLegend = false;
  let legendPosition: SheetChartLegendPosition | undefined;
  let legendOverlay: boolean | undefined;
  if (legendXml !== undefined) {
    const isDeleted = parseOoxmlBoolTag(legendXml, 'delete') === true;
    if (!isDeleted) {
      showLegend = true;
      const posCode = tagVal(legendXml, 'legendPos') ?? 'r';
      legendPosition = OOXML_TO_LEGEND_POS[posCode] ?? 'right';
      if (parseOoxmlBoolTag(legendXml, 'overlay') === true) {
        legendOverlay = true;
      }
    }
  } else if (selfClosingLegend) {
    showLegend = true;
    legendPosition = 'right';
  }

  const plotVisOnly = parseOoxmlBoolTag(chartBodyWithoutPlotArea, 'plotVisOnly');
  const logBase = Number(tagVal(tagBlock(plotArea, 'valAx'), 'logBase'));

  return {
    chartType,
    title,
    categoryRange,
    valueRange,
    ...(palette ? { palette } : {}),
    ...(allSmooth ? { smooth: true } : {}),
    showLegend,
    ...(showLegend && legendPosition ? { legendPosition } : {}),
    ...(showLegend && legendOverlay ? { legendOverlay: true } : {}),
    ...(inferredOrientation === 'rows' ? { seriesOrientation: 'rows' as const } : {}),
    ...(!needsExplicitSeries && allNoHeader ? { hasSeriesHeader: false } : {}),
    ...(series ? { series } : {}),
    ...(plotVisOnly === false ? { plotVisibleOnly: false } : {}),
    ...(Number.isFinite(logBase) && logBase >= 2 ? { yAxisScale: 'log' as const, logBase } : {}),
  };
}

type SheetGeometry = Pick<Partial<IWorksheetData>, 'columnData' | 'rowData' | 'defaultColumnWidth' | 'defaultRowHeight'>;

function columnPx(sheet: SheetGeometry, c: number): number {
  const col = sheet.columnData?.[c];
  if (col?.hd === 1) return 0;
  return col?.w ?? sheet.defaultColumnWidth ?? DEFAULT_COLUMN_WIDTH;
}

function rowPx(sheet: SheetGeometry, r: number): number {
  const row = sheet.rowData?.[r];
  if (row?.hd === 1) return 0;
  return row?.h ?? sheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT;
}

export interface IXlsxAnchorCell {
  col: number;
  colOffEmu: number;
  row: number;
  rowOffEmu: number;
}

/** Reads `<xdr:from>` / `<xdr:to>` keeping raw EMU offsets */
export function readXlsxAnchorCell(anchorBody: string, tag: 'from' | 'to'): IXlsxAnchorCell | undefined {
  const sub = tagBlock(anchorBody, tag);
  if (!sub) return undefined;
  const num = (name: string) => Number(sub.match(new RegExp(`<${NS}${name}>(-?\\d+)</${NS}${name}>`))?.[1] ?? 0);
  return { col: num('col'), colOffEmu: num('colOff'), row: num('row'), rowOffEmu: num('rowOff') };
}

/** Converts a cell anchor into sheet content pixels (the overlay coordinate space of `ISheetFloatingChart`) */
export function anchorCellToSheetPx(sheet: SheetGeometry, cell: IXlsxAnchorCell): { x: number; y: number } {
  let x = 0;
  for (let c = 0; c < cell.col; c++) x += columnPx(sheet, c);
  let y = 0;
  for (let r = 0; r < cell.row; r++) y += rowPx(sheet, r);
  return { x: x + cell.colOffEmu / EMU_PER_PIXEL, y: y + cell.rowOffEmu / EMU_PER_PIXEL };
}

/** Inverse of `anchorCellToSheetPx` using the same column/row metrics */
export function sheetPxToAnchorCell(sheet: SheetGeometry, x: number, y: number): IXlsxAnchorCell {
  let col = 0;
  let accX = 0;
  while (col < MAX_COLUMN_INDEX && accX + columnPx(sheet, col) <= x) {
    accX += columnPx(sheet, col);
    col++;
  }
  let row = 0;
  let accY = 0;
  while (row < MAX_ROW_INDEX && accY + rowPx(sheet, row) <= y) {
    accY += rowPx(sheet, row);
    row++;
  }
  return {
    col,
    colOffEmu: Math.max(0, Math.round((x - accX) * EMU_PER_PIXEL)),
    row,
    rowOffEmu: Math.max(0, Math.round((y - accY) * EMU_PER_PIXEL)),
  };
}

function anchorCellXml(tag: 'from' | 'to', cell: IXlsxAnchorCell): string {
  return `<xdr:${tag}><xdr:col>${cell.col}</xdr:col><xdr:colOff>${cell.colOffEmu}</xdr:colOff><xdr:row>${cell.row}</xdr:row><xdr:rowOff>${cell.rowOffEmu}</xdr:rowOff></xdr:${tag}>`;
}

/** Builds the `<xdr:oneCellAnchor>` / `<xdr:twoCellAnchor>` graphic frame that hosts a chart part */
export function buildXlsxChartAnchorXml(
  chart: ISheetFloatingChart,
  sheet: SheetGeometry,
  frameId: number,
  relId: string
): string {
  const left = Math.max(0, Number(chart.left) || 0);
  const top = Math.max(0, Number(chart.top) || 0);
  const width = Math.max(1, Number(chart.width) || 480);
  const height = Math.max(1, Number(chart.height) || 288);
  const from = sheetPxToAnchorCell(sheet, left, top);
  const frameXml = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${frameId}" name="${escapeXml(chart.title || `Chart ${frameId}`)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${CHART_NS}"><c:chart xmlns:c="${CHART_NS}" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  if (chart.anchorType === 'twoCell') {
    const to = sheetPxToAnchorCell(sheet, left + width, top + height);
    return `<xdr:twoCellAnchor>${anchorCellXml('from', from)}${anchorCellXml('to', to)}${frameXml}<xdr:clientData/></xdr:twoCellAnchor>`;
  }
  return `<xdr:oneCellAnchor>${anchorCellXml('from', from)}<xdr:ext cx="${Math.round(width * EMU_PER_PIXEL)}" cy="${Math.round(height * EMU_PER_PIXEL)}"/>${frameXml}<xdr:clientData/></xdr:oneCellAnchor>`;
}

function findSheet(
  workbook: Partial<IWorkbookData>,
  idOrName: string | undefined
): Partial<IWorksheetData> | undefined {
  if (!idOrName) return undefined;
  const sheets = workbook.sheets ?? {};
  if (sheets[idOrName]) return sheets[idOrName];
  return Object.values(sheets).find((sh) => sh?.name === idOrName || sh?.id === idOrName);
}

function extractCellValue(cell: ICellData | null | undefined): unknown {
  if (!cell) return undefined;
  if (cell.v !== undefined && cell.v !== null) return cell.v;
  const ds = cell.p?.body?.dataStream;
  if (typeof ds === 'string') {
    return ds.replace(/\r\n/g, '').replace(/\r$/g, '').replace(/\r/g, '\n');
  }
  return undefined;
}

function cellsInRange(sheet: Partial<IWorksheetData> | undefined, range: IRange): Array<unknown> {
  const out: unknown[] = [];
  for (let r = range.startRow; r <= range.endRow; r++) {
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      out.push(extractCellValue(sheet?.cellData?.[r]?.[c]));
    }
  }
  return out;
}

function cacheXml(kind: 'num' | 'str', values: unknown[]): string {
  const pts = values
    .map((v, idx) =>
      v === undefined || v === null || v === '' || (kind === 'num' && !Number.isFinite(Number(v)))
        ? ''
        : `<c:pt idx="${idx}"><c:v>${escapeXml(String(kind === 'num' ? Number(v) : v))}</c:v></c:pt>`
    )
    .join('');
  return kind === 'num'
    ? `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${pts}</c:numCache>`
    : `<c:strCache><c:ptCount val="${values.length}"/>${pts}</c:strCache>`;
}

function buildCategoryXml(
  rawCatRange: string | undefined,
  baseSheet: Partial<IWorksheetData> | undefined,
  workbook: Partial<IWorkbookData>
): string | null {
  if (!rawCatRange || rawCatRange.trim() === '') return '';
  const cat = parseQualifiedRangeRef(rawCatRange);
  if (!cat) return null;
  const catSheet = findSheet(workbook, cat.sheetName) ?? baseSheet;
  const catName = catSheet?.name ?? cat.sheetName;
  const catValues = cellsInRange(catSheet, cat.range);
  const catIsNumeric = catValues.length > 0 && catValues.every((v) => typeof v === 'number');
  const catKind = catIsNumeric ? 'num' : 'str';
  return `<c:cat><c:${catKind}Ref><c:f>${escapeXml(formatQualifiedRangeRef(catName, cat.range))}</c:f>${cacheXml(catKind, catValues)}</c:${catKind}Ref></c:cat>`;
}

function buildImplicitHeaderTxXml(
  valSheet: Partial<IWorksheetData> | undefined,
  valName: string | undefined,
  sliceRange: IRange,
  isRowOriented: boolean
): string {
  const hRow = isRowOriented ? sliceRange.startRow : sliceRange.startRow - 1;
  const hCol = isRowOriented ? sliceRange.startColumn - 1 : sliceRange.startColumn;
  if (hRow < 0 || hCol < 0) return '';
  const header = extractCellValue(valSheet?.cellData?.[hRow]?.[hCol]);
  if (header === undefined || header === null || header === '') return '';
  return `<c:tx><c:strRef><c:f>${escapeXml(
    formatQualifiedRangeRef(valName, { startRow: hRow, endRow: hRow, startColumn: hCol, endColumn: hCol })
  )}</c:f>${cacheXml('str', [header])}</c:strRef></c:tx>`;
}

/**
 * Builds `xl/charts/chartN.xml` for a native-exportable `ISheetFloatingChart`.
 * Honors `chart.series`, `seriesOrientation: 'rows'`, `hasSeriesHeader: false`,
 * `smooth` / `lineSmooth*`, `showLegend` / `legendPosition` / `legendOverlay`,
 * custom series colors / palette, and rich-text cell values.
 */
export function buildXlsxChartPartXml(
  chart: ISheetFloatingChart,
  ownerSheet: Partial<IWorksheetData>,
  workbook: Partial<IWorkbookData>
): string | null {
  const spec = NATIVE_CHART_SPECS[chart.chartType];
  if (!spec) return null;

  const baseSheet = findSheet(workbook, chart.sourceSheetId) ?? ownerSheet;
  const seriesXml: string[] = [];
  const serSmoothFlags: boolean[] = [];
  const serMarkerFlags: Array<boolean | undefined> = [];

  const appendSeriesXml = (
    idx: number,
    txXml: string,
    catXml: string,
    valSheetName: string | undefined,
    sliceRange: IRange,
    valValues: unknown[],
    serCfg?: ISheetChartSeries
  ) => {
    const valXml = `<c:val><c:numRef><c:f>${escapeXml(
      formatQualifiedRangeRef(valSheetName, sliceRange)
    )}</c:f>${cacheXml('num', valValues)}</c:numRef></c:val>`;
    const color =
      normalizeRgbHex6(serCfg?.color) ??
      normalizeRgbHex6(chart.palette?.[idx]) ??
      defaultSeriesColor(idx);
    const serSmooth = Boolean(serCfg?.smooth ?? chart.smooth ?? spec.defaultSmooth);
    serSmoothFlags.push(serSmooth);
    serMarkerFlags.push(serCfg?.showMarker);

    // Schema order: tx, spPr, (marker | invertIfNegative), dPt*, ..., cat, val, smooth.
    let styleXml = '';
    if (spec.group === 'barChart') {
      styleXml = `<c:spPr>${solidFillXml(color)}</c:spPr><c:invertIfNegative val="0"/>`;
    } else if (spec.group === 'lineChart') {
      const markerXml = serCfg?.showMarker === false ? '<c:marker><c:symbol val="none"/></c:marker>' : '';
      styleXml = `<c:spPr><a:ln w="28575" cap="rnd">${solidFillXml(color)}<a:round/></a:ln></c:spPr>${markerXml}`;
    } else if (spec.group === 'areaChart') {
      styleXml = `<c:spPr>${solidFillXml(color)}</c:spPr>`;
    } else {
      // Pie / doughnut: one color per slice, white separators; no series-level fill.
      styleXml = valValues
        .map((_, p) => {
          const sliceColor =
            normalizeRgbHex6(chart.palette?.[p]) ??
            (p === 0 ? normalizeRgbHex6(serCfg?.color) : null) ??
            defaultSeriesColor(p);
          return `<c:dPt><c:idx val="${p}"/><c:bubble3D val="0"/><c:spPr>${solidFillXml(sliceColor)}<a:ln w="12700">${solidFillXml('FFFFFF')}</a:ln></c:spPr></c:dPt>`;
        })
        .join('');
    }
    const lineExtra = spec.group === 'lineChart' ? `<c:smooth val="${serSmooth ? 1 : 0}"/>` : '';
    seriesXml.push(
      `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${txXml}${styleXml}${catXml}${valXml}${lineExtra}</c:ser>`
    );
  };

  if (Array.isArray(chart.series) && chart.series.length > 0) {
    for (let idx = 0; idx < chart.series.length; idx++) {
      const serCfg = chart.series[idx];
      const valParsed = parseQualifiedRangeRef(serCfg.valueRange);
      if (!valParsed || !isOneDimensionalRange(valParsed.range)) return null;
      const valSheet = findSheet(workbook, valParsed.sheetName) ?? baseSheet;
      const valName = valSheet?.name ?? valParsed.sheetName;
      const valValues = cellsInRange(valSheet, valParsed.range);

      const rawCat = serCfg.categoryRange !== undefined ? serCfg.categoryRange : chart.categoryRange;
      const catXml = buildCategoryXml(rawCat, baseSheet, workbook);
      if (catXml === null) return null;

      let txXml = '';
      if (typeof serCfg.nameRef === 'string' && serCfg.nameRef.trim() !== '') {
        const txParsed = parseQualifiedRangeRef(serCfg.nameRef);
        if (!txParsed) return null;
        const txSheet = findSheet(workbook, txParsed.sheetName) ?? valSheet;
        const txSheetName = txSheet?.name ?? txParsed.sheetName;
        const txVals = cellsInRange(txSheet, txParsed.range);
        const cached =
          txVals[0] !== undefined && txVals[0] !== null && txVals[0] !== ''
            ? [txVals[0]]
            : serCfg.name
              ? [serCfg.name]
              : txVals;
        txXml = `<c:tx><c:strRef><c:f>${escapeXml(
          formatQualifiedRangeRef(txSheetName, txParsed.range)
        )}</c:f>${cacheXml('str', cached)}</c:strRef></c:tx>`;
      } else if (serCfg.name !== undefined && serCfg.name !== '') {
        txXml = `<c:tx><c:v>${escapeXml(serCfg.name)}</c:v></c:tx>`;
      } else if (serCfg.nameRef !== null && serCfg.nameRef !== '' && chart.hasSeriesHeader !== false) {
        const isRow =
          (valParsed.range.startRow === valParsed.range.endRow &&
            valParsed.range.endColumn > valParsed.range.startColumn) ||
          (valParsed.range.startRow === valParsed.range.endRow &&
            valParsed.range.startColumn === valParsed.range.endColumn &&
            chart.seriesOrientation === 'rows');
        txXml = buildImplicitHeaderTxXml(valSheet, valName, valParsed.range, isRow);
      }

      appendSeriesXml(idx, txXml, catXml, valName, valParsed.range, valValues, serCfg);
    }
  } else {
    const val = parseQualifiedRangeRef(chart.valueRange);
    if (!val) return null;
    const sharedCatXml = buildCategoryXml(chart.categoryRange, baseSheet, workbook);
    if (sharedCatXml === null) return null;

    const valSheet = findSheet(workbook, val.sheetName) ?? baseSheet;
    const valName = valSheet?.name ?? val.sheetName;
    const isRows = chart.seriesOrientation === 'rows';

    if (isRows) {
      for (let r = val.range.startRow; r <= val.range.endRow; r++) {
        const idx = r - val.range.startRow;
        const rowRange: IRange = {
          startRow: r,
          endRow: r,
          startColumn: val.range.startColumn,
          endColumn: val.range.endColumn,
        };
        const txXml =
          chart.hasSeriesHeader === false
            ? ''
            : buildImplicitHeaderTxXml(valSheet, valName, rowRange, true);
        const rowValues = cellsInRange(valSheet, rowRange);
        appendSeriesXml(idx, txXml, sharedCatXml, valName, rowRange, rowValues);
      }
    } else {
      for (let c = val.range.startColumn; c <= val.range.endColumn; c++) {
        const idx = c - val.range.startColumn;
        const colRange: IRange = {
          startRow: val.range.startRow,
          endRow: val.range.endRow,
          startColumn: c,
          endColumn: c,
        };
        const txXml =
          chart.hasSeriesHeader === false
            ? ''
            : buildImplicitHeaderTxXml(valSheet, valName, colRange, false);
        const colValues = cellsInRange(valSheet, colRange);
        appendSeriesXml(idx, txXml, sharedCatXml, valName, colRange, colValues);
      }
    }
  }

  const catAxId = 500000001;
  const valAxId = 500000002;
  const isPie = spec.group === 'pieChart' || spec.group === 'doughnutChart';
  let groupXml: string;
  if (spec.group === 'barChart') {
    const stacked = spec.grouping === 'stacked' || spec.grouping === 'percentStacked';
    groupXml = `<c:barChart><c:barDir val="${spec.barDir}"/><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}<c:gapWidth val="150"/>${stacked ? '<c:overlap val="100"/>' : ''}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:barChart>`;
  } else if (spec.group === 'lineChart') {
    const allSmooth = serSmoothFlags.length > 0 && serSmoothFlags.every(Boolean);
    const anyMarkerShown = serMarkerFlags.some((m) => m !== false);
    groupXml = `<c:lineChart><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}<c:marker val="${anyMarkerShown ? 1 : 0}"/><c:smooth val="${allSmooth ? 1 : 0}"/><c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:lineChart>`;
  } else if (spec.group === 'areaChart') {
    groupXml = `<c:areaChart><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:areaChart>`;
  } else {
    groupXml = `<c:${spec.group}><c:varyColors val="1"/>${seriesXml.join('')}<c:firstSliceAng val="0"/>${spec.group === 'doughnutChart' ? '<c:holeSize val="50"/>' : ''}</c:${spec.group}>`;
  }

  const horizontal = spec.barDir === 'bar';
  const logBase = chart.yAxisScale === 'log' ? Math.min(1000, Math.max(2, Number(chart.logBase) || 10)) : undefined;
  const axesXml = isPie
    ? ''
    : `<c:catAx><c:axId val="${catAxId}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'l' : 'b'}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${valAxId}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
      `<c:valAx><c:axId val="${valAxId}"/><c:scaling>${logBase ? `<c:logBase val="${logBase}"/>` : ''}<c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'b' : 'l'}"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${catAxId}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;

  const titleXml = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXml(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : '';

  const legendXml =
    chart.showLegend === false
      ? ''
      : `<c:legend><c:legendPos val="${LEGEND_POS_TO_OOXML[chart.legendPosition ?? 'right'] ?? 'r'}"/><c:overlay val="${chart.legendOverlay ? 1 : 0}"/></c:legend>`;

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${DRAWING_MAIN_NS}" xmlns:r="${REL_NS}"><c:roundedCorners val="0"/><c:chart>${titleXml}<c:plotArea><c:layout/>${groupXml}${axesXml}</c:plotArea>${legendXml}<c:plotVisOnly val="${chart.plotVisibleOnly === false ? 0 : 1}"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}
