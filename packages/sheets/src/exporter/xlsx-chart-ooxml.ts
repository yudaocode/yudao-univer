import type { IRange, IWorkbookData, IWorksheetData } from '@univerjs/core';
import type { ISheetFloatingChart, SheetFloatingChartType } from '../types/sheet-report';
import { colIndexToLetter, parseA1Range } from '../utils/sheet-dataset-engine';

/**
 * Native OOXML chart (`xl/charts/chartN.xml`) mapping for the common chart families that
 * `ISheetFloatingChart` can represent losslessly enough: column / bar / line (clustered, stacked,
 * percent stacked), pie and doughnut, with column-oriented series sharing one category range.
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
 * visible bars, lines and slices.
 */
const DEFAULT_SERIES_COLORS = ['4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646'];

function defaultSeriesColor(index: number): string {
  return DEFAULT_SERIES_COLORS[index % DEFAULT_SERIES_COLORS.length];
}

function solidFillXml(rgb: string): string {
  return `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
}

export const XLSX_CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const XLSX_CHART_REL_TYPE = `${REL_NS}/chart`;

type NativeGrouping = 'clustered' | 'stacked' | 'percentStacked' | 'standard';

interface INativeChartSpec {
  group: 'barChart' | 'lineChart' | 'pieChart' | 'doughnutChart';
  barDir?: 'col' | 'bar';
  grouping?: NativeGrouping;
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
  pie: { group: 'pieChart' },
  doughnut: { group: 'doughnutChart' },
};

export function isXlsxNativeChartType(chartType: SheetFloatingChartType | undefined): boolean {
  return Boolean(chartType && NATIVE_CHART_SPECS[chartType]);
}

/** Whether a template chart is written as a native XLSX chart by the browser exporter */
export function isXlsxNativeExportableChart(chart: Partial<ISheetFloatingChart> | undefined): boolean {
  return Boolean(chart && !chart.isChartSheet && isXlsxNativeChartType(chart.chartType));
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

function refFormula(block: string | undefined): string | undefined {
  const f = block?.match(new RegExp(`<${NS}f>([\\s\\S]*?)</${NS}f>`))?.[1];
  return f ? unescapeXml(f).trim() : undefined;
}

interface IQualifiedRange {
  sheetName?: string;
  range: IRange;
}

/** Parses `'Sheet 1'!$A$2:$A$9`, `Sheet1!B2` or `B2:C9` (single area only) */
export function parseQualifiedRangeRef(ref: string | undefined): IQualifiedRange | null {
  if (!ref) return null;
  const trimmed = ref.trim();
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
  yAxisScale?: 'log';
  logBase?: number;
}

function resolveChartType(group: string, groupXml: string): SheetFloatingChartType | null {
  if (group === 'pieChart') return 'pie';
  if (group === 'doughnutChart') return 'doughnut';
  const grouping = tagVal(groupXml, 'grouping') ?? (group === 'barChart' ? 'clustered' : 'standard');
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
    const base = tagVal(groupXml, 'barDir') === 'bar' ? 'bar' : 'column';
    return `${base}${suffix}` as SheetFloatingChartType;
  }
  if (group === 'lineChart') return `line${suffix}` as SheetFloatingChartType;
  return null;
}

/**
 * Maps one native chart part into the neutral `ISheetFloatingChart` shape.
 * Returns `null` (caller keeps `UNSUPPORTED_CHART`) for combo/secondary-axis plots, 3D or other
 * families, row-oriented or non-contiguous series, multi-area references and custom series names.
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
  const chartType = resolveChartType(group, groupXml);
  if (!chartType) return null;

  let sheetName: string | undefined;
  let rows: { startRow: number; endRow: number } | undefined;
  let categoryRange: string | undefined;
  const columns: number[] = [];
  for (const serMatch of groupXml.matchAll(new RegExp(`<${NS}ser\\b[^>]*>([\\s\\S]*?)</${NS}ser>`, 'g'))) {
    const ser = serMatch[1];
    const val = parseQualifiedRangeRef(refFormula(tagBlock(ser, 'val')));
    const cat = parseQualifiedRangeRef(refFormula(tagBlock(ser, 'cat')));
    if (!val || !cat || val.range.startColumn !== val.range.endColumn) return null;
    if (columns.length === 0) {
      sheetName = val.sheetName;
      rows = { startRow: val.range.startRow, endRow: val.range.endRow };
      categoryRange = formatQualifiedRangeRef(cat.sheetName, cat.range);
    } else if (
      val.sheetName !== sheetName ||
      val.range.startRow !== rows!.startRow ||
      val.range.endRow !== rows!.endRow ||
      val.range.startColumn !== columns[columns.length - 1] + 1 ||
      formatQualifiedRangeRef(cat.sheetName, cat.range) !== categoryRange
    ) {
      return null;
    }
    // The neutral model names a series after the cell directly above its values
    const txRef = refFormula(tagBlock(ser, 'tx'));
    if (txRef) {
      const tx = parseQualifiedRangeRef(txRef);
      if (
        !tx ||
        (tx.sheetName ?? sheetName) !== sheetName ||
        tx.range.startRow !== val.range.startRow - 1 ||
        tx.range.endRow !== tx.range.startRow ||
        tx.range.startColumn !== val.range.startColumn ||
        tx.range.endColumn !== tx.range.startColumn
      ) {
        return null;
      }
    }
    columns.push(val.range.startColumn);
  }
  if (columns.length === 0 || !rows || !categoryRange) return null;

  const valueRange = formatQualifiedRangeRef(sheetName, {
    startRow: rows.startRow,
    endRow: rows.endRow,
    startColumn: columns[0],
    endColumn: columns[columns.length - 1],
  });

  // Chart title lives in `<c:chart>` before `<c:plotArea>` (axis titles are ignored)
  const head = chartBody.slice(0, chartBody.search(new RegExp(`<${NS}plotArea\\b`)));
  const titleXml = tagBlock(head, 'title');
  let title = '';
  if (titleXml) {
    const runs = Array.from(titleXml.matchAll(new RegExp(`<${NS}t>([\\s\\S]*?)</${NS}t>`, 'g'))).map((m) =>
      unescapeXml(m[1])
    );
    title = runs.length > 0 ? runs.join('') : unescapeXml(tagBlock(titleXml, 'v') ?? '');
  }

  const logBase = Number(tagVal(tagBlock(plotArea, 'valAx'), 'logBase'));
  return {
    chartType,
    title,
    categoryRange,
    valueRange,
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

function cellsInRange(sheet: Partial<IWorksheetData> | undefined, range: IRange): Array<unknown> {
  const out: unknown[] = [];
  for (let r = range.startRow; r <= range.endRow; r++) {
    for (let c = range.startColumn; c <= range.endColumn; c++) {
      out.push(sheet?.cellData?.[r]?.[c]?.v);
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

/**
 * Builds `xl/charts/chartN.xml` for a native-exportable `ISheetFloatingChart`.
 * Series follow the resolver contract: one series per value column, named by the cell above.
 */
export function buildXlsxChartPartXml(
  chart: ISheetFloatingChart,
  ownerSheet: Partial<IWorksheetData>,
  workbook: Partial<IWorkbookData>
): string | null {
  const spec = NATIVE_CHART_SPECS[chart.chartType];
  const cat = parseQualifiedRangeRef(chart.categoryRange);
  const val = parseQualifiedRangeRef(chart.valueRange);
  if (!spec || !cat || !val) return null;

  const baseSheet = findSheet(workbook, chart.sourceSheetId) ?? ownerSheet;
  const catSheet = findSheet(workbook, cat.sheetName) ?? baseSheet;
  const valSheet = findSheet(workbook, val.sheetName) ?? baseSheet;
  const catName = catSheet?.name;
  const valName = valSheet?.name;

  const catValues = cellsInRange(catSheet, cat.range);
  const catIsNumeric = catValues.length > 0 && catValues.every((v) => typeof v === 'number');
  const catKind = catIsNumeric ? 'num' : 'str';
  const catXml = `<c:cat><c:${catKind}Ref><c:f>${escapeXml(formatQualifiedRangeRef(catName, cat.range))}</c:f>${cacheXml(catKind, catValues)}</c:${catKind}Ref></c:cat>`;

  const seriesXml: string[] = [];
  for (let c = val.range.startColumn; c <= val.range.endColumn; c++) {
    const idx = c - val.range.startColumn;
    const colRange = { startRow: val.range.startRow, endRow: val.range.endRow, startColumn: c, endColumn: c };
    const headerRow = val.range.startRow - 1;
    const header = headerRow >= 0 ? valSheet?.cellData?.[headerRow]?.[c]?.v : undefined;
    const txXml =
      header !== undefined && header !== null && header !== ''
        ? `<c:tx><c:strRef><c:f>${escapeXml(
            formatQualifiedRangeRef(valName, { startRow: headerRow, endRow: headerRow, startColumn: c, endColumn: c })
          )}</c:f>${cacheXml('str', [header])}</c:strRef></c:tx>`
        : '';
    const colValues = cellsInRange(valSheet, colRange);
    const valXml = `<c:val><c:numRef><c:f>${escapeXml(formatQualifiedRangeRef(valName, colRange))}</c:f>${cacheXml('num', colValues)}</c:numRef></c:val>`;
    const color = defaultSeriesColor(idx);
    // Schema order: tx, spPr, (invertIfNegative | explosion), dPt*, ..., cat, val, smooth.
    let styleXml = '';
    if (spec.group === 'barChart') {
      styleXml = `<c:spPr>${solidFillXml(color)}</c:spPr><c:invertIfNegative val="0"/>`;
    } else if (spec.group === 'lineChart') {
      styleXml = `<c:spPr><a:ln w="28575" cap="rnd">${solidFillXml(color)}<a:round/></a:ln></c:spPr>`;
    } else {
      // Pie / doughnut: one color per slice, white separators; no series-level fill.
      styleXml = colValues
        .map(
          (_, p) =>
            `<c:dPt><c:idx val="${p}"/><c:bubble3D val="0"/><c:spPr>${solidFillXml(defaultSeriesColor(p))}<a:ln w="12700">${solidFillXml('FFFFFF')}</a:ln></c:spPr></c:dPt>`
        )
        .join('');
    }
    const lineExtra = spec.group === 'lineChart' ? '<c:smooth val="0"/>' : '';
    seriesXml.push(
      `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${txXml}${styleXml}${catXml}${valXml}${lineExtra}</c:ser>`
    );
  }

  const catAxId = 500000001;
  const valAxId = 500000002;
  const isPie = spec.group === 'pieChart' || spec.group === 'doughnutChart';
  let groupXml: string;
  if (spec.group === 'barChart') {
    const stacked = spec.grouping === 'stacked' || spec.grouping === 'percentStacked';
    groupXml = `<c:barChart><c:barDir val="${spec.barDir}"/><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}<c:gapWidth val="150"/>${stacked ? '<c:overlap val="100"/>' : ''}<c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:barChart>`;
  } else if (spec.group === 'lineChart') {
    groupXml = `<c:lineChart><c:grouping val="${spec.grouping}"/><c:varyColors val="0"/>${seriesXml.join('')}<c:marker val="1"/><c:axId val="${catAxId}"/><c:axId val="${valAxId}"/></c:lineChart>`;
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

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${CHART_NS}" xmlns:a="${DRAWING_MAIN_NS}" xmlns:r="${REL_NS}"><c:roundedCorners val="0"/><c:chart>${titleXml}<c:plotArea><c:layout/>${groupXml}${axesXml}</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="${chart.plotVisibleOnly === false ? 0 : 1}"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}
