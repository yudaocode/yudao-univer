import {
  BooleanNumber,
  CellValueType,
  generateRandomId,
  type ICellData,
  type ICommandService,
  type IDisposable,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type IWorkbookData,
  type IWorksheetData,
  LocaleType,
  type Nullable,
  Tools,
  type Workbook,
} from '@univerjs/core';
import { SetRangeValuesCommand, SetRangeValuesMutation } from '@univerjs/sheets';
import { ISheetTemplateService } from '../services/sheet-template.service';
import type {
  ISheetCellDiffItem,
  ISheetCsvExportOptions,
  ISheetCsvImportOptions,
  ISheetFloatingShape,
  ISheetOutlineGroup,
  ISheetRowStructureDiff,
  ISheetSlicerConfig,
  ISheetSlicerItem,
  ISheetSlicerItemsResult,
  ISheetTimelineBucket,
  ISheetTimelineConfig,
  ISheetWorkbookDiffResult,
  SheetTimelineGranularity,
  SheetTimelineGranularityInput,
} from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  evaluateBasicSheetFormulas,
  parseA1Range,
  shiftDownstreamFormulaAfterExpansion,
} from './sheet-dataset-engine';

export interface IParsedSheetDate {
  year: number;
  month: number;
  day: number;
  quarter: number;
  epochDay: number;
}

function makeParsedDate(year: number, month: number, day: number): IParsedSheetDate | null {
  if (!Number.isFinite(year) || !Number.isFinite(month) || !Number.isFinite(day)) return null;
  if (year < 1900 || year > 2200 || month < 1 || month > 12 || day < 1 || day > 31) return null;
  const maxDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  const clampedDay = Math.min(day, maxDay);
  const utcMs = Date.UTC(year, month - 1, clampedDay);
  return {
    year,
    month,
    day: clampedDay,
    quarter: Math.ceil(month / 3),
    epochDay: Math.floor(utcMs / 86_400_000),
  };
}

/**
 * Parses ISO (`2026-11-15`, `2026/11/15`, `2026-11`, `2026-Q4`), Chinese (`2026年11月15日`),
 * or Excel serial date values into normalized calendar components.
 */
export function parseFlexibleSheetDate(
  raw: unknown,
  usePeriodEnd = false
): IParsedSheetDate | null {
  if (raw == null) return null;
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    if (raw > 20000 && raw < 80000) {
      const utcMs = Date.UTC(1899, 11, 30) + Math.round(raw) * 86_400_000;
      const d = new Date(utcMs);
      return makeParsedDate(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
    }
    if (raw >= 1900 && raw <= 2200 && Number.isInteger(raw)) {
      return usePeriodEnd ? makeParsedDate(raw, 12, 31) : makeParsedDate(raw, 1, 1);
    }
    return null;
  }

  const str = String(raw).trim();
  if (!str) return null;

  // Quarter strings: `2026-Q4`, `2026Q4`, `2026年第4季度`
  const qMatch = str.match(/^(\d{4})\s*(?:[-/]?\s*[Qq]|年第?)\s*([1-4])(?:季度)?$/);
  if (qMatch) {
    const year = Number(qMatch[1]);
    const q = Number(qMatch[2]);
    const startMonth = (q - 1) * 3 + 1;
    const endMonth = q * 3;
    return usePeriodEnd
      ? makeParsedDate(year, endMonth, 31)
      : makeParsedDate(year, startMonth, 1);
  }

  // Year only: `2026` or `2026年`
  const yMatch = str.match(/^(\d{4})年?$/);
  if (yMatch) {
    const year = Number(yMatch[1]);
    return usePeriodEnd ? makeParsedDate(year, 12, 31) : makeParsedDate(year, 1, 1);
  }

  // Year + Month: `2026-11`, `2026/11`, `2026年11月`
  const ymMatch = str.match(/^(\d{4})\s*(?:[-/.]|年)\s*(\d{1,2})月?$/);
  if (ymMatch) {
    const year = Number(ymMatch[1]);
    const month = Number(ymMatch[2]);
    return usePeriodEnd ? makeParsedDate(year, month, 31) : makeParsedDate(year, month, 1);
  }

  // Full date (with optional time): `2026-11-15`, `2026/11/15`, `2026年11月15日`, `2026-11-15T...`
  const ymdMatch = str.match(
    /^(\d{4})\s*(?:[-/.]|年)\s*(\d{1,2})\s*(?:[-/.]|月)\s*(\d{1,2})(?:日)?(?:[T\s].*)?$/
  );
  if (ymdMatch) {
    return makeParsedDate(Number(ymdMatch[1]), Number(ymdMatch[2]), Number(ymdMatch[3]));
  }

  return null;
}

export function normalizeTimelineGranularity(
  granularity?: SheetTimelineGranularityInput | string
): SheetTimelineGranularity {
  const lower = String(granularity ?? 'month').trim().toLowerCase();
  if (lower === 'year' || lower === 'quarter' || lower === 'month' || lower === 'day') {
    return lower;
  }
  return 'month';
}

function toGranularityScalar(
  d: IParsedSheetDate,
  granularity: SheetTimelineGranularityInput
): number {
  switch (normalizeTimelineGranularity(granularity)) {
    case 'year':
      return d.year;
    case 'quarter':
      return d.year * 4 + d.quarter;
    case 'month':
      return d.year * 12 + d.month;
    case 'day':
    default:
      return d.epochDay;
  }
}

function resolveSheetCellRawValue(
  sheet: Partial<IWorksheetData>,
  row: number,
  col: number
): unknown {
  const direct = sheet.cellData?.[row]?.[col]?.v;
  if (direct !== undefined && direct !== null && String(direct) !== '') {
    return direct;
  }
  const merges = sheet.mergeData ?? [];
  const hit = merges.find(
    (m) => row >= m.startRow && row <= m.endRow && col >= m.startColumn && col <= m.endColumn
  );
  if (hit) {
    return sheet.cellData?.[hit.startRow]?.[hit.startColumn]?.v ?? direct;
  }
  return direct;
}

function resolveSourceDataRange(
  sourceRange: string,
  cellData: IObjectMatrixPrimitiveType<ICellData> | undefined
): IRange | null {
  const parsed = parseA1Range(sourceRange);
  if (parsed) return parsed;
  if (!cellData) return null;
  const rows = Object.keys(cellData)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  if (rows.length === 0) return null;
  let maxC = 0;
  for (const r of rows) {
    for (const ck of Object.keys(cellData[r] ?? {}).map(Number)) {
      if (!Number.isNaN(ck) && ck > maxC) maxC = ck;
    }
  }
  return {
    startRow: rows[0],
    endRow: rows[rows.length - 1],
    startColumn: 0,
    endColumn: maxC,
  };
}

/**
 * Extracts distinct non-empty member strings from `columnIndex` within `slicer.sourceRange`
 * (assuming the first row of `sourceRange` is the header row).
 */
export function extractSlicerMembers(
  sheet: Partial<IWorksheetData> | undefined,
  slicer: Pick<ISheetSlicerConfig, 'sourceRange' | 'columnIndex'>
): string[] {
  if (!sheet?.cellData) return [];
  const rng = resolveSourceDataRange(slicer.sourceRange, sheet.cellData);
  if (!rng) return [];
  const seen = new Set<string>();
  const members: string[] = [];
  for (let r = rng.startRow + 1; r <= rng.endRow; r++) {
    const raw = resolveSheetCellRawValue(sheet, r, slicer.columnIndex);
    const val = raw == null ? '' : String(raw).trim();
    if (val && !seen.has(val)) {
      seen.add(val);
      members.push(val);
    }
  }
  return members;
}

/**
 * Extracts paginated distinct slicer member items `{ value, selected, count }[]` + `total`,
 * honoring `selectionMode` (`'include' | 'exclude'`) and optional case-insensitive `search`.
 */
export function extractSlicerMemberItems(
  sheet: Partial<IWorksheetData> | undefined,
  slicer: Pick<
    ISheetSlicerConfig,
    'sourceRange' | 'columnIndex' | 'selectedValues' | 'selectionMode'
  >,
  options?: { start?: number; count?: number; search?: string }
): ISheetSlicerItemsResult {
  const counts = new Map<string, number>();
  const order: string[] = [];
  if (sheet?.cellData) {
    const rng = resolveSourceDataRange(slicer.sourceRange, sheet.cellData);
    if (rng) {
      for (let r = rng.startRow + 1; r <= rng.endRow; r++) {
        const raw = resolveSheetCellRawValue(sheet, r, slicer.columnIndex);
        const val = raw == null ? '' : String(raw).trim();
        if (!val) continue;
        if (!counts.has(val)) {
          counts.set(val, 1);
          order.push(val);
        } else {
          counts.set(val, (counts.get(val) ?? 0) + 1);
        }
      }
    }
  }

  const selList = Array.isArray(slicer.selectedValues) ? slicer.selectedValues : [];
  const selSet = new Set(selList.map((v) => String(v).trim()));
  const mode = slicer.selectionMode === 'exclude' ? 'exclude' : 'include';
  const hasFilter = selSet.size > 0;

  let allItems: ISheetSlicerItem[] = order.map((val) => ({
    value: val,
    count: counts.get(val) ?? 0,
    selected: !hasFilter ? true : mode === 'exclude' ? !selSet.has(val) : selSet.has(val),
  }));

  const searchTerm = options?.search?.trim().toLowerCase() ?? '';
  if (searchTerm) {
    allItems = allItems.filter((it) => it.value.toLowerCase().includes(searchTerm));
  }

  const total = allItems.length;
  const start = Math.max(0, Math.floor(options?.start ?? 0));
  const slice =
    options?.count !== undefined
      ? allItems.slice(start, start + Math.max(0, Math.floor(options.count)))
      : allItems.slice(start);

  return {
    items: slice,
    total,
    start,
    count: slice.length,
  };
}

/**
 * Computes chronological period buckets `{ key, label, startIso, endIso, active, recordCount }[]`
 * for a Date Timeline at its active granularity (`YEAR` / `QUARTER` / `MONTH` / `DAY`).
 */
export function extractTimelineBuckets(
  sheet: Partial<IWorksheetData> | undefined,
  timeline: Pick<
    ISheetTimelineConfig,
    'sourceRange' | 'dateColumnIndex' | 'granularity' | 'startDate' | 'endDate'
  >
): ISheetTimelineBucket[] {
  if (!sheet?.cellData) return [];
  const rng = resolveSourceDataRange(timeline.sourceRange, sheet.cellData);
  if (!rng) return [];

  const gran = normalizeTimelineGranularity(timeline.granularity);
  const pad2 = (n: number) => String(n).padStart(2, '0');
  const bucketMap = new Map<
    number,
    {
      scalar: number;
      key: string;
      label: string;
      startIso: string;
      endIso: string;
      recordCount: number;
    }
  >();

  for (let r = rng.startRow + 1; r <= rng.endRow; r++) {
    const raw = resolveSheetCellRawValue(sheet, r, timeline.dateColumnIndex);
    const parsed = parseFlexibleSheetDate(raw, false);
    if (!parsed) continue;
    const scalar = toGranularityScalar(parsed, gran);
    const existing = bucketMap.get(scalar);
    if (existing) {
      existing.recordCount++;
      continue;
    }
    let key: string;
    let label: string;
    let startIso: string;
    let endIso: string;
    if (gran === 'year') {
      key = `${parsed.year}`;
      label = `${parsed.year}`;
      startIso = `${parsed.year}-01-01`;
      endIso = `${parsed.year}-12-31`;
    } else if (gran === 'quarter') {
      const startM = (parsed.quarter - 1) * 3 + 1;
      const endM = parsed.quarter * 3;
      const lastDay = new Date(Date.UTC(parsed.year, endM, 0)).getUTCDate();
      key = `${parsed.year}-Q${parsed.quarter}`;
      label = `${parsed.year}-Q${parsed.quarter}`;
      startIso = `${parsed.year}-${pad2(startM)}-01`;
      endIso = `${parsed.year}-${pad2(endM)}-${pad2(lastDay)}`;
    } else if (gran === 'month') {
      const lastDay = new Date(Date.UTC(parsed.year, parsed.month, 0)).getUTCDate();
      key = `${parsed.year}-${pad2(parsed.month)}`;
      label = `${parsed.year}-${pad2(parsed.month)}`;
      startIso = `${parsed.year}-${pad2(parsed.month)}-01`;
      endIso = `${parsed.year}-${pad2(parsed.month)}-${pad2(lastDay)}`;
    } else {
      const iso = `${parsed.year}-${pad2(parsed.month)}-${pad2(parsed.day)}`;
      key = iso;
      label = iso;
      startIso = iso;
      endIso = iso;
    }
    bucketMap.set(scalar, { scalar, key, label, startIso, endIso, recordCount: 1 });
  }

  const startParsed = timeline.startDate?.trim()
    ? parseFlexibleSheetDate(timeline.startDate, false)
    : null;
  const endParsed = timeline.endDate?.trim()
    ? parseFlexibleSheetDate(timeline.endDate, true)
    : null;
  const minScalar = startParsed ? toGranularityScalar(startParsed, gran) : null;
  const maxScalar = endParsed ? toGranularityScalar(endParsed, gran) : null;
  const hasFilter = minScalar !== null || maxScalar !== null;

  return Array.from(bucketMap.values())
    .sort((a, b) => a.scalar - b.scalar)
    .map((b) => ({
      key: b.key,
      label: b.label,
      startIso: b.startIso,
      endIso: b.endIso,
      active: !hasFilter
        ? true
        : (minScalar === null || b.scalar >= minScalar) &&
          (maxScalar === null || b.scalar <= maxScalar),
      recordCount: b.recordCount,
    }));
}

/**
 * Recomputes hierarchical nesting levels (`1..8`) across all Row/Column `ISheetOutlineGroup` definitions
 * based on range containment depth.
 */
export function recomputeOutlineLevels(outlines: ISheetOutlineGroup[]): ISheetOutlineGroup[] {
  const cloned = outlines.map((o) => ({
    ...o,
    startIndex: Math.min(o.startIndex, o.endIndex),
    endIndex: Math.max(o.startIndex, o.endIndex),
  }));

  const byBucket = new Map<string, ISheetOutlineGroup[]>();
  for (const item of cloned) {
    const key = `${item.sheetId}::${item.dimension}`;
    let list = byBucket.get(key);
    if (!list) {
      list = [];
      byBucket.set(key, list);
    }
    list.push(item);
  }

  for (const list of byBucket.values()) {
    const sorted = [...list].sort((a, b) => {
      const spanDiff = b.endIndex - b.startIndex - (a.endIndex - a.startIndex);
      if (spanDiff !== 0) return spanDiff;
      return a.startIndex - b.startIndex;
    });
    for (let i = 0; i < sorted.length; i++) {
      const cur = sorted[i];
      let enclosing = 0;
      for (let j = 0; j < i; j++) {
        const outer = sorted[j];
        if (outer.startIndex <= cur.startIndex && outer.endIndex >= cur.endIndex) {
          enclosing++;
        }
      }
      cur.level = Math.min(8, Math.max(1, 1 + enclosing));
    }
  }

  return cloned;
}

export interface ISheetVisibilityComputeInput {
  sheetId: string;
  sheet: Partial<IWorksheetData>;
  slicers: ISheetSlicerConfig[];
  timelines: ISheetTimelineConfig[];
  outlines: ISheetOutlineGroup[];
  prevSlicers?: ISheetSlicerConfig[];
  prevTimelines?: ISheetTimelineConfig[];
  prevOutlines?: ISheetOutlineGroup[];
}

/**
 * Evaluates active Slicers + Date Timelines (AND intersection across data rows) combined with
 * collapsed Row & Column Outline groups, returning normalized `rowHiddenMap` and `colHiddenMap`
 * (`index -> 0 | 1`) for all managed indices on `sheetId`.
 */
export function computeWorksheetVisibilityMaps(input: ISheetVisibilityComputeInput): {
  rowHiddenMap: Record<number, number>;
  colHiddenMap: Record<number, number>;
} {
  const {
    sheetId,
    sheet,
    slicers,
    timelines,
    outlines,
    prevSlicers = [],
    prevTimelines = [],
    prevOutlines = [],
  } = input;

  const sheetSlicers = slicers.filter((s) => s.sheetId === sheetId);
  const sheetTimelines = timelines.filter((t) => t.sheetId === sheetId);
  const sheetRowOutlines = outlines.filter((o) => o.sheetId === sheetId && o.dimension === 'row');
  const sheetColOutlines = outlines.filter((o) => o.sheetId === sheetId && o.dimension === 'column');

  const managedRows = new Set<number>();
  const collectFilterRows = (rangeStr: string) => {
    const rng = resolveSourceDataRange(rangeStr, sheet.cellData);
    if (!rng) return;
    for (let r = rng.startRow + 1; r <= rng.endRow; r++) {
      managedRows.add(r);
    }
  };

  for (const s of [...prevSlicers.filter((x) => x.sheetId === sheetId), ...sheetSlicers]) {
    collectFilterRows(s.sourceRange);
  }
  for (const t of [...prevTimelines.filter((x) => x.sheetId === sheetId), ...sheetTimelines]) {
    collectFilterRows(t.sourceRange);
  }
  for (const o of [
    ...prevOutlines.filter((x) => x.sheetId === sheetId && x.dimension === 'row'),
    ...sheetRowOutlines,
  ]) {
    for (let r = Math.min(o.startIndex, o.endIndex); r <= Math.max(o.startIndex, o.endIndex); r++) {
      managedRows.add(r);
    }
  }

  const parsedSlicers = sheetSlicers
    .filter((s) => Array.isArray(s.selectedValues) && s.selectedValues.length > 0)
    .map((s) => ({
      slicer: s,
      mode: s.selectionMode === 'exclude' ? ('exclude' as const) : ('include' as const),
      rng: resolveSourceDataRange(s.sourceRange, sheet.cellData),
      allowed: new Set(s.selectedValues!.map((v) => String(v).trim())),
    }))
    .filter((x) => x.rng !== null);

  const parsedTimelines = sheetTimelines
    .filter((t) => Boolean(t.startDate?.trim() || t.endDate?.trim()))
    .map((t) => {
      const rng = resolveSourceDataRange(t.sourceRange, sheet.cellData);
      const startParsed = t.startDate?.trim() ? parseFlexibleSheetDate(t.startDate, false) : null;
      const endParsed = t.endDate?.trim() ? parseFlexibleSheetDate(t.endDate, true) : null;
      return {
        timeline: t,
        rng,
        minScalar: startParsed ? toGranularityScalar(startParsed, t.granularity) : null,
        maxScalar: endParsed ? toGranularityScalar(endParsed, t.granularity) : null,
      };
    })
    .filter((x) => x.rng !== null && (x.minScalar !== null || x.maxScalar !== null));

  const rowHiddenMap: Record<number, number> = {};
  for (const r of managedRows) {
    let hidden = false;

    // 1. Active Slicers (AND intersection, honoring 'include' vs 'exclude')
    for (const ps of parsedSlicers) {
      const rng = ps.rng!;
      if (r >= rng.startRow + 1 && r <= rng.endRow) {
        const raw = resolveSheetCellRawValue(sheet, r, ps.slicer.columnIndex);
        const cellStr = raw == null ? '' : String(raw).trim();
        const isHiddenBySlicer =
          ps.mode === 'exclude' ? ps.allowed.has(cellStr) : !ps.allowed.has(cellStr);
        if (isHiddenBySlicer) {
          hidden = true;
          break;
        }
      }
    }

    // 2. Active Date Timelines (AND intersection)
    if (!hidden) {
      for (const pt of parsedTimelines) {
        const rng = pt.rng!;
        if (r >= rng.startRow + 1 && r <= rng.endRow) {
          const raw = resolveSheetCellRawValue(sheet, r, pt.timeline.dateColumnIndex);
          const cellDate = parseFlexibleSheetDate(raw, false);
          if (!cellDate) {
            hidden = true;
            break;
          }
          const scalar = toGranularityScalar(cellDate, pt.timeline.granularity);
          if (pt.minScalar !== null && scalar < pt.minScalar) {
            hidden = true;
            break;
          }
          if (pt.maxScalar !== null && scalar > pt.maxScalar) {
            hidden = true;
            break;
          }
        }
      }
    }

    // 3. Collapsed Row Outlines
    if (!hidden) {
      for (const o of sheetRowOutlines) {
        if (o.collapsed && r >= o.startIndex && r <= o.endIndex) {
          hidden = true;
          break;
        }
      }
    }

    rowHiddenMap[r] = hidden ? BooleanNumber.TRUE : BooleanNumber.FALSE;
  }

  const managedCols = new Set<number>();
  for (const o of [
    ...prevOutlines.filter((x) => x.sheetId === sheetId && x.dimension === 'column'),
    ...sheetColOutlines,
  ]) {
    for (let c = Math.min(o.startIndex, o.endIndex); c <= Math.max(o.startIndex, o.endIndex); c++) {
      managedCols.add(c);
    }
  }

  const colHiddenMap: Record<number, number> = {};
  for (const c of managedCols) {
    const isCollapsed = sheetColOutlines.some(
      (o) => Boolean(o.collapsed) && c >= o.startIndex && c <= o.endIndex
    );
    colHiddenMap[c] = isCollapsed ? BooleanNumber.TRUE : BooleanNumber.FALSE;
  }

  return { rowHiddenMap, colHiddenMap };
}

/**
 * Evaluates display text for a formula-backed `ISheetFloatingShape`.
 * When `shape.formula` is set (e.g. `'=F10'` or `'=SUM(F6:F9)'`), evaluates live against `sheet`.
 */
function formatShapeNumericPattern(val: unknown, pattern: string | undefined): string {
  if (val == null || val === '') return '';
  if (!pattern || !pattern.trim()) return String(val);
  const num = typeof val === 'number' ? val : Number(val);
  if (typeof val === 'string' && val.trim() === '') return '';
  if (!Number.isFinite(num)) return String(val);

  const pat = pattern.trim();
  const isPercent = pat.includes('%');
  const scaled = isPercent ? num * 100 : num;
  const decMatch = pat.match(/\.(0+|#+)/);
  const decimals = decMatch ? (decMatch[1].match(/0/g)?.length ?? decMatch[1].length) : 0;
  const useGrouping = pat.includes(',');
  const absFixed = Math.abs(scaled).toFixed(decimals);
  const [intPart, fracPart] = absFixed.split('.');
  const formattedInt = useGrouping
    ? intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
    : intPart;
  const core = fracPart !== undefined ? `${formattedInt}.${fracPart}` : formattedInt;
  const prefixMatch = pat.match(/^([^0#.,%-]+)/);
  const prefix = prefixMatch ? prefixMatch[1].replace(/"/g, '') : '';
  const sign = scaled < 0 ? '-' : '';
  return `${sign}${prefix}${core}${isPercent ? '%' : ''}`;
}

export function resolveShapeDisplayText(
  sheet: Partial<IWorksheetData> | undefined,
  shape: ISheetFloatingShape
): string {
  const fb = (
    shape.shapeData as
      | { formulaBinding?: { formula?: string; numberFormat?: { pattern?: string } } }
      | undefined
  )?.formulaBinding;
  const rawFormula = (shape.formula ?? fb?.formula)?.trim();
  const numPattern = fb?.numberFormat?.pattern;
  if (!rawFormula) {
    return shape.text ?? '';
  }

  const normalizedFormula = rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;
  const exprBody = normalizedFormula.slice(1).trim();

  if (!sheet?.cellData) {
    return shape.text ?? '';
  }

  // Clone cellData shallowly by row so formula evaluation never mutates caller's snapshot
  const scratchCells: IObjectMatrixPrimitiveType<ICellData> = {};
  let maxRow = 0;
  for (const [rk, rowObj] of Object.entries(sheet.cellData)) {
    const r = Number(rk);
    if (Number.isNaN(r) || !rowObj) continue;
    if (r > maxRow) maxRow = r;
    scratchCells[r] = {};
    for (const [ck, cell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
      const c = Number(ck);
      if (!Number.isNaN(c) && cell) {
        scratchCells[r][c] = { ...cell };
      }
    }
  }

  // Handle direct single-cell reference (e.g. `=F10` or `=Sheet1!B2`) preserving string or evaluated formula values
  const strippedRef = exprBody.includes('!') ? exprBody.split('!').pop()!.trim() : exprBody;
  const directCoords = a1ToCellCoords(strippedRef);
  if (directCoords) {
    evaluateBasicSheetFormulas(scratchCells, undefined, sheet.mergeData);
    const targetCell = scratchCells[directCoords.row]?.[directCoords.col];
    const resolvedVal =
      targetCell?.v !== undefined && targetCell?.v !== null && String(targetCell.v) !== ''
        ? targetCell.v
        : resolveSheetCellRawValue({ ...sheet, cellData: scratchCells }, directCoords.row, directCoords.col);
    const textVal = formatShapeNumericPattern(resolvedVal, numPattern);
    if (shape.text && shape.text.includes('{value}')) {
      return shape.text.replace(/\{value\}/g, textVal);
    }
    return textVal;
  }

  const probeRow = maxRow + 10;
  scratchCells[probeRow] = {
    0: { f: normalizedFormula, v: 0, t: CellValueType.NUMBER },
  };
  evaluateBasicSheetFormulas(scratchCells, undefined, sheet.mergeData);
  const computed = scratchCells[probeRow]?.[0]?.v;
  const outStr = formatShapeNumericPattern(computed, numPattern);
  if (shape.text && shape.text.includes('{value}')) {
    return shape.text.replace(/\{value\}/g, outStr);
  }
  return outStr;
}

/**
 * Deduplicates rows inside `rangeA1`, keeping the first occurrence of each composite key
 * across `keyColOffsets` (0-based offsets relative to `range.startColumn`, defaulting to all columns in range).
 */
export function deduplicateWorksheetRows(
  sheet: Partial<IWorksheetData>,
  rangeA1: string,
  keyColOffsets?: number[],
  hasHeader = false
): { nextSheet: Partial<IWorksheetData>; removedCount: number } {
  const rng = parseA1Range(rangeA1);
  if (!rng || !sheet.cellData) {
    return { nextSheet: sheet, removedCount: 0 };
  }

  const dataStartRow = hasHeader ? rng.startRow + 1 : rng.startRow;
  if (dataStartRow > rng.endRow) {
    return { nextSheet: sheet, removedCount: 0 };
  }

  const allRangeCols: number[] = [];
  for (let c = rng.startColumn; c <= rng.endColumn; c++) {
    allRangeCols.push(c);
  }
  const keyCols =
    keyColOffsets && keyColOffsets.length > 0
      ? keyColOffsets
          .map((off) => rng.startColumn + off)
          .filter((c) => c >= rng.startColumn && c <= rng.endColumn)
      : allRangeCols;

  const effectiveKeyCols = keyCols.length > 0 ? keyCols : allRangeCols;

  const seenKeys = new Set<string>();
  const keptRows: Array<Record<number, Nullable<ICellData>>> = [];
  let removedCount = 0;

  for (let r = dataStartRow; r <= rng.endRow; r++) {
    const rowSlice: Record<number, Nullable<ICellData>> = {};
    let hasAnyValue = false;
    for (const c of allRangeCols) {
      const cell = sheet.cellData[r]?.[c];
      if (cell && ((cell.v !== undefined && cell.v !== null && String(cell.v) !== '') || cell.f)) {
        hasAnyValue = true;
      }
      rowSlice[c] = cell ? Tools.deepClone(cell) : null;
    }

    if (!hasAnyValue) {
      continue;
    }

    const compositeKey = effectiveKeyCols
      .map((c) => {
        const cell = sheet.cellData?.[r]?.[c];
        return cell?.v == null ? '' : String(cell.v);
      })
      .join('\u0000');

    if (seenKeys.has(compositeKey)) {
      removedCount++;
    } else {
      seenKeys.add(compositeKey);
      keptRows.push(rowSlice);
    }
  }

  if (removedCount === 0) {
    return { nextSheet: sheet, removedCount: 0 };
  }

  const nextSheet = Tools.deepClone(sheet);
  nextSheet.cellData = nextSheet.cellData ?? {};

  for (let r = dataStartRow; r <= rng.endRow; r++) {
    const keptIdx = r - dataStartRow;
    nextSheet.cellData[r] = nextSheet.cellData[r] ?? {};
    if (keptIdx < keptRows.length) {
      for (const c of allRangeCols) {
        const nextCell = keptRows[keptIdx][c];
        if (nextCell) {
          nextSheet.cellData[r][c] = nextCell;
        } else {
          delete nextSheet.cellData[r][c];
        }
      }
    } else {
      for (const c of allRangeCols) {
        delete nextSheet.cellData[r][c];
      }
    }
  }

  return { nextSheet, removedCount };
}

/**
 * Splits delimited text in the leftmost column of `rangeA1` across adjacent columns to the right.
 * Returns the number of rows split.
 */
export function splitWorksheetTextToColumns(
  sheet: Partial<IWorksheetData>,
  rangeA1: string,
  delimiter: string
): { nextSheet: Partial<IWorksheetData>; splitCount: number } {
  const rng = parseA1Range(rangeA1);
  if (!rng || !delimiter || !sheet.cellData) {
    return { nextSheet: sheet, splitCount: 0 };
  }

  const nextSheet = Tools.deepClone(sheet);
  nextSheet.cellData = nextSheet.cellData ?? {};
  const srcCol = rng.startColumn;
  let splitCount = 0;
  let maxWrittenCol = nextSheet.columnCount ?? 20;

  for (let r = rng.startRow; r <= rng.endRow; r++) {
    const srcCell = nextSheet.cellData[r]?.[srcCol];
    if (!srcCell || srcCell.v == null || String(srcCell.v) === '') continue;
    const rawStr = String(srcCell.v);
    const parts = rawStr.split(delimiter);
    if (parts.length <= 1 && !rawStr.includes(delimiter)) continue;

    nextSheet.cellData[r] = nextSheet.cellData[r] ?? {};
    parts.forEach((part, idx) => {
      const targetCol = srcCol + idx;
      if (targetCol + 1 > maxWrittenCol) maxWrittenCol = targetCol + 1;
      const baseStyle = idx === 0 ? srcCell.s : nextSheet.cellData?.[r]?.[targetCol]?.s ?? srcCell.s;
      const trimmed = part.trim();
      const isPureNum =
        trimmed !== '' &&
        !/^0\d+/.test(trimmed) &&
        /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(trimmed) &&
        Number.isFinite(Number(trimmed));
      nextSheet.cellData![r][targetCol] = {
        v: isPureNum ? Number(trimmed) : part,
        t: isPureNum ? CellValueType.NUMBER : CellValueType.STRING,
        ...(baseStyle ? { s: baseStyle } : {}),
      };
    });
    splitCount++;
  }

  if (splitCount === 0) {
    return { nextSheet: sheet, splitCount: 0 };
  }
  nextSheet.columnCount = maxWrittenCol;
  return { nextSheet, splitCount };
}

/**
 * Trims leading/trailing whitespace (including full-width ideographic spaces) and collapses repeated
 * inline spaces/tabs across all string cells in `rangeA1`. Returns modified cell count.
 */
export function trimWorksheetRangeWhitespace(
  sheet: Partial<IWorksheetData>,
  rangeA1: string
): { nextSheet: Partial<IWorksheetData>; trimmedCount: number } {
  const rng = parseA1Range(rangeA1);
  if (!rng || !sheet.cellData) {
    return { nextSheet: sheet, trimmedCount: 0 };
  }

  const nextSheet = Tools.deepClone(sheet);
  nextSheet.cellData = nextSheet.cellData ?? {};
  let trimmedCount = 0;

  for (let r = rng.startRow; r <= rng.endRow; r++) {
    const rowObj = nextSheet.cellData[r];
    if (!rowObj) continue;
    for (let c = rng.startColumn; c <= rng.endColumn; c++) {
      const cell = rowObj[c];
      if (!cell || typeof cell.v !== 'string') continue;
      const cleaned = cell.v
        .replace(/^[\s\u3000]+|[\s\u3000]+$/g, '')
        .replace(/[ \t\u00A0]+/g, ' ');
      if (cleaned !== cell.v) {
        rowObj[c] = {
          ...cell,
          v: cleaned,
        };
        trimmedCount++;
      }
    }
  }

  if (trimmedCount === 0) {
    return { nextSheet: sheet, trimmedCount: 0 };
  }
  return { nextSheet, trimmedCount };
}

export interface ISheetFacadeWorkbookLike {
  getId?: () => string;
  getUnitId?: () => string;
  save: () => IWorkbookData;
  getWorkbook?: () => Workbook;
}

/** Structural workbook facade type accepted by `bindWorkbookToHtml` and `exportSheetToCsv` */
export type FWorkbook = ISheetFacadeWorkbookLike;

function unwrapWorkbookSnapshot(
  workbookOrSnapshot: Partial<IWorkbookData> | ISheetFacadeWorkbookLike
): Partial<IWorkbookData> {
  if (workbookOrSnapshot && typeof (workbookOrSnapshot as ISheetFacadeWorkbookLike).save === 'function') {
    return (workbookOrSnapshot as ISheetFacadeWorkbookLike).save();
  }
  return workbookOrSnapshot as Partial<IWorkbookData>;
}

/**
 * RFC 4180 compliant CSV/TSV exporter supporting quoted delimiters, double-quotes, and embedded newlines.
 */
export function exportSheetToCsv(
  workbook: Partial<IWorkbookData> | ISheetFacadeWorkbookLike,
  options?: ISheetCsvExportOptions
): string {
  const snapshot = unwrapWorkbookSnapshot(workbook);
  const delimiter = options?.delimiter ?? ',';
  const targetSheetId =
    options?.sheetId ??
    snapshot.sheetOrder?.[0] ??
    Object.keys(snapshot.sheets ?? {})[0];
  const sheet = targetSheetId ? snapshot.sheets?.[targetSheetId] : undefined;
  const cells = sheet?.cellData ?? {};

  const rowNums = Object.keys(cells)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  if (rowNums.length === 0) return '';

  const maxR = rowNums[rowNums.length - 1];
  let maxC = 0;
  for (const r of rowNums) {
    for (const ck of Object.keys(cells[r] ?? {}).map(Number)) {
      if (!Number.isNaN(ck) && ck > maxC) maxC = ck;
    }
  }

  const lines: string[] = [];
  for (let r = 0; r <= maxR; r++) {
    const cols: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const raw = cells[r]?.[c]?.v;
      const str = raw == null ? '' : String(raw);
      const needsQuote =
        str.includes(delimiter) ||
        str.includes('"') ||
        str.includes('\n') ||
        str.includes('\r');
      cols.push(needsQuote ? `"${str.replace(/"/g, '""')}"` : str);
    }
    lines.push(cols.join(delimiter));
  }
  return lines.join('\r\n');
}

/**
 * RFC 4180 compliant CSV/TSV state-machine parser hydrating a complete `IWorkbookData` snapshot.
 */
export function importCsvToWorkbook(
  csvText: string,
  options?: ISheetCsvImportOptions
): IWorkbookData {
  const delimiter = options?.delimiter ?? ',';
  const sheetName = options?.sheetName || 'Sheet1';
  const cleanText = csvText.startsWith('\uFEFF') ? csvText.slice(1) : csvText;

  const rows: string[][] = [];
  let curRow: string[] = [];
  let curField = '';
  let inQuotes = false;

  for (let i = 0; i < cleanText.length; i++) {
    const ch = cleanText[i];
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < cleanText.length && cleanText[i + 1] === '"') {
          curField += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        curField += ch;
      }
    } else if (ch === '"' && curField.length === 0) {
      inQuotes = true;
    } else if (ch === delimiter) {
      curRow.push(curField);
      curField = '';
    } else if (ch === '\r') {
      if (i + 1 < cleanText.length && cleanText[i + 1] === '\n') {
        i++;
      }
      curRow.push(curField);
      rows.push(curRow);
      curRow = [];
      curField = '';
    } else if (ch === '\n') {
      curRow.push(curField);
      rows.push(curRow);
      curRow = [];
      curField = '';
    } else {
      curField += ch;
    }
  }

  if (inQuotes || curField.length > 0 || curRow.length > 0) {
    curRow.push(curField);
    rows.push(curRow);
  }

  const cellData: IObjectMatrixPrimitiveType<ICellData> = {};
  let maxCols = 0;

  rows.forEach((cols, r) => {
    if (cols.length > maxCols) maxCols = cols.length;
    cellData[r] = {};
    cols.forEach((rawToken, c) => {
      if (rawToken === '') return;
      const trimmed = rawToken.trim();
      if (trimmed.startsWith('=') && trimmed.length > 1) {
        cellData[r][c] = {
          f: trimmed,
          v: 0,
          t: CellValueType.NUMBER,
        };
      } else if (
        trimmed !== '' &&
        !/^0\d+/.test(trimmed) &&
        /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(trimmed) &&
        Number.isFinite(Number(trimmed))
      ) {
        cellData[r][c] = {
          v: Number(trimmed),
          t: CellValueType.NUMBER,
        };
      } else {
        cellData[r][c] = {
          v: rawToken,
          t: CellValueType.STRING,
        };
      }
    });
  });

  evaluateBasicSheetFormulas(cellData);

  return {
    id: `wb-csv-${generateRandomId(6)}`,
    name: sheetName,
    appVersion: '1.6.204',
    locale: LocaleType.ZH_CN,
    styles: {},
    sheetOrder: ['sheet1'],
    sheets: {
      sheet1: {
        id: 'sheet1',
        name: sheetName,
        rowCount: Math.max(50, rows.length + 10),
        columnCount: Math.max(20, maxCols + 4),
        cellData,
      },
    },
  };
}

function buildRowSignature(rowObj: Record<number, Nullable<ICellData>> | undefined): string {
  if (!rowObj) return '';
  const cols = Object.keys(rowObj)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  const parts: string[] = [];
  for (const c of cols) {
    const cell = rowObj[c];
    if (!cell) continue;
    const v = cell.v == null ? '' : String(cell.v);
    const f = cell.f ? String(cell.f).trim() : '';
    if (v !== '' || f !== '') {
      parts.push(`${c}:${v}:${f}`);
    }
  }
  return parts.join('|');
}

function detectSheetRowStructureChanges(
  sheetId: string,
  sheetName: string,
  baseCells: IObjectMatrixPrimitiveType<ICellData>,
  targetCells: IObjectMatrixPrimitiveType<ICellData>
): ISheetRowStructureDiff[] {
  const baseRows = Object.keys(baseCells)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  const targetRows = Object.keys(targetCells)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);

  const maxBaseR = baseRows.length > 0 ? baseRows[baseRows.length - 1] : -1;
  const maxTargetR = targetRows.length > 0 ? targetRows[targetRows.length - 1] : -1;

  const baseSeq: Array<{ row: number; sig: string }> = [];
  for (let r = 0; r <= maxBaseR; r++) {
    const sig = buildRowSignature(baseCells[r]);
    if (sig) baseSeq.push({ row: r, sig });
  }

  const targetSeq: Array<{ row: number; sig: string }> = [];
  for (let r = 0; r <= maxTargetR; r++) {
    const sig = buildRowSignature(targetCells[r]);
    if (sig) targetSeq.push({ row: r, sig });
  }

  const m = baseSeq.length;
  const n = targetSeq.length;
  if (m === 0 && n === 0) return [];
  if (m > 600 || n > 600) {
    if (n > m) {
      return [{ sheetId, sheetName, type: 'inserted', rowIndex: maxBaseR + 1, count: n - m }];
    }
    if (m > n) {
      return [{ sheetId, sheetName, type: 'deleted', rowIndex: maxTargetR + 1, count: m - n }];
    }
    return [];
  }

  // LCS dynamic programming table on populated row signatures
  const dp: number[][] = Array.from({ length: m + 1 }, () => new Array<number>(n + 1).fill(0));
  for (let i = m - 1; i >= 0; i--) {
    for (let j = n - 1; j >= 0; j--) {
      if (baseSeq[i].sig === targetSeq[j].sig) {
        dp[i][j] = 1 + dp[i + 1][j + 1];
      } else {
        dp[i][j] = Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }
  }

  const anchors: Array<{ bi: number; tj: number }> = [{ bi: -1, tj: -1 }];
  let i = 0;
  let j = 0;
  while (i < m && j < n) {
    if (baseSeq[i].sig === targetSeq[j].sig) {
      anchors.push({ bi: i, tj: j });
      i++;
      j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) {
      i++;
    } else {
      j++;
    }
  }
  anchors.push({ bi: m, tj: n });

  const out: ISheetRowStructureDiff[] = [];
  for (let k = 0; k < anchors.length - 1; k++) {
    const prev = anchors[k];
    const next = anchors[k + 1];
    const baseGap = next.bi - prev.bi - 1;
    const targetGap = next.tj - prev.tj - 1;
    if (targetGap > baseGap) {
      const extraCount = targetGap - baseGap;
      const startTargetIdx = prev.tj + 1 + baseGap;
      out.push({
        sheetId,
        sheetName,
        type: 'inserted',
        rowIndex: targetSeq[startTargetIdx]?.row ?? 0,
        count: extraCount,
      });
    } else if (baseGap > targetGap) {
      const delCount = baseGap - targetGap;
      const startBaseIdx = prev.bi + 1 + targetGap;
      out.push({
        sheetId,
        sheetName,
        type: 'deleted',
        rowIndex: baseSeq[startBaseIdx]?.row ?? 0,
        count: delCount,
      });
    }
  }

  return out;
}

function isCellPopulated(cell: Nullable<ICellData>): boolean {
  if (!cell) return false;
  const hasVal = cell.v !== undefined && cell.v !== null && String(cell.v) !== '';
  const hasFormula = Boolean(cell.f && String(cell.f).trim() !== '');
  return hasVal || hasFormula;
}

/**
 * Structured Workbook Snapshot Comparison:
 * Detects added/removed worksheets, inserted/deleted row structures, and cell-level
 * `added` (`#16A34A`), `removed` (`#DC2626`), and `modified` (`#2C53F1`) value & formula diffs.
 */
export function compareWorkbooks(
  base: Partial<IWorkbookData>,
  target: Partial<IWorkbookData>
): ISheetWorkbookDiffResult {
  const baseSheets = base.sheets ?? {};
  const targetSheets = target.sheets ?? {};
  const baseOrder = base.sheetOrder?.length ? base.sheetOrder : Object.keys(baseSheets);
  const targetOrder = target.sheetOrder?.length ? target.sheetOrder : Object.keys(targetSheets);

  const baseIdSet = new Set(baseOrder.filter((id) => Boolean(baseSheets[id])));
  const targetIdSet = new Set(targetOrder.filter((id) => Boolean(targetSheets[id])));

  const addedSheets = [...targetIdSet].filter((id) => !baseIdSet.has(id));
  const removedSheets = [...baseIdSet].filter((id) => !targetIdSet.has(id));
  const commonSheets = [...targetIdSet].filter((id) => baseIdSet.has(id));

  const rowChanges: ISheetRowStructureDiff[] = [];
  const cellChanges: ISheetCellDiffItem[] = [];

  for (const sheetId of commonSheets) {
    const bSheet = baseSheets[sheetId] ?? {};
    const tSheet = targetSheets[sheetId] ?? {};
    const sheetName = tSheet.name || bSheet.name || sheetId;
    const bCells = bSheet.cellData ?? {};
    const tCells = tSheet.cellData ?? {};

    rowChanges.push(...detectSheetRowStructureChanges(sheetId, sheetName, bCells, tCells));

    const allRows = new Set<number>([
      ...Object.keys(bCells).map(Number),
      ...Object.keys(tCells).map(Number),
    ]);
    const sortedRows = [...allRows].filter((n) => !Number.isNaN(n)).sort((a, b) => a - b);

    for (const r of sortedRows) {
      const allCols = new Set<number>([
        ...Object.keys(bCells[r] ?? {}).map(Number),
        ...Object.keys(tCells[r] ?? {}).map(Number),
      ]);
      const sortedCols = [...allCols].filter((n) => !Number.isNaN(n)).sort((a, b) => a - b);

      for (const c of sortedCols) {
        const bCell = bCells[r]?.[c];
        const tCell = tCells[r]?.[c];
        const bHas = isCellPopulated(bCell);
        const tHas = isCellPopulated(tCell);

        if (!bHas && !tHas) continue;

        const cellRef = cellCoordsToA1(r, c);
        const bFormula = bCell?.f ? String(bCell.f).trim() : undefined;
        const tFormula = tCell?.f ? String(tCell.f).trim() : undefined;

        if (!bHas && tHas) {
          cellChanges.push({
            sheetId,
            sheetName,
            row: r,
            col: c,
            cellRef,
            changeType: 'added',
            color: '#16A34A',
            afterValue: tCell?.v,
            ...(tFormula ? { afterFormula: tFormula } : {}),
          });
        } else if (bHas && !tHas) {
          cellChanges.push({
            sheetId,
            sheetName,
            row: r,
            col: c,
            cellRef,
            changeType: 'removed',
            color: '#DC2626',
            beforeValue: bCell?.v,
            ...(bFormula ? { beforeFormula: bFormula } : {}),
          });
        } else {
          const sameVal =
            bCell?.v === tCell?.v ||
            ((bCell?.v == null || bCell?.v === '') && (tCell?.v == null || tCell?.v === ''));
          const sameFormula = (bFormula ?? '') === (tFormula ?? '');
          if (!sameVal || !sameFormula) {
            cellChanges.push({
              sheetId,
              sheetName,
              row: r,
              col: c,
              cellRef,
              changeType: 'modified',
              color: '#2C53F1',
              beforeValue: bCell?.v,
              afterValue: tCell?.v,
              ...(bFormula ? { beforeFormula: bFormula } : {}),
              ...(tFormula ? { afterFormula: tFormula } : {}),
            });
          }
        }
      }
    }
  }

  const insertedRowsCount = rowChanges
    .filter((r) => r.type === 'inserted')
    .reduce((acc, r) => acc + r.count, 0);
  const deletedRowsCount = rowChanges
    .filter((r) => r.type === 'deleted')
    .reduce((acc, r) => acc + r.count, 0);
  const addedCellsCount = cellChanges.filter((c) => c.changeType === 'added').length;
  const removedCellsCount = cellChanges.filter((c) => c.changeType === 'removed').length;
  const modifiedCellsCount = cellChanges.filter((c) => c.changeType === 'modified').length;
  const totalChanges =
    addedSheets.length +
    removedSheets.length +
    rowChanges.length +
    cellChanges.length;

  return {
    hasChanges: totalChanges > 0,
    addedSheets,
    removedSheets,
    rowChanges,
    cellChanges,
    summary: {
      addedSheetsCount: addedSheets.length,
      removedSheetsCount: removedSheets.length,
      insertedRowsCount,
      deletedRowsCount,
      addedCellsCount,
      removedCellsCount,
      modifiedCellsCount,
      totalChanges,
    },
  };
}

export interface IParsedHtmlBindingSpec {
  unitId?: string;
  unitQualifier?: string;
  sheetQualifier?: string;
  range: string;
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
  row: number;
  col: number;
  isRange: boolean;
}

export interface IHtmlBoundCellState {
  value: unknown;
  formula: string | null;
  displayValue: string;
  row: number;
  col: number;
  sheetId: string;
  cellRef: string;
}

export interface IHtmlBoundRangeState {
  values: unknown[][];
  formulas: Array<Array<string | null>>;
  displayValues: string[][];
  rows: number;
  cols: number;
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
  sheetId: string;
  range: string;
}

export interface IHtmlInsertRowsInput {
  sheetId?: string;
  rowIndex: number;
  startCol?: number;
  values: unknown[][];
}

export interface IHtmlWorkbookBindingHandle extends IDisposable {
  flush(): Promise<void>;
  prepareToLeave(): Promise<void>;
  resume(): void;
  isPaused(): boolean;
  getCellState(spec: string): IHtmlBoundCellState;
  getRangeState(spec: string): IHtmlBoundRangeState;
  setCellValue(spec: string, value: unknown): void;
  insertRowsWithValues(
    specOrSheetOrInput: string | IHtmlInsertRowsInput,
    rowIndexOrValues?: number | unknown[][],
    rowsValues?: unknown[][],
    startCol0Based?: number
  ): void;
  subscribeCellById(
    elementIdOrSpec: string,
    callback: (state: IHtmlBoundCellState) => void
  ): IDisposable;
  subscribeRangeById(
    elementIdOrSpec: string,
    callback: (state: IHtmlBoundRangeState) => void
  ): IDisposable;
}

const STRICT_A1_CELL_RE = /^\$?[A-Za-z]{1,3}\$?[1-9]\d*$/;
const STRICT_A1_RANGE_RE = /^\$?[A-Za-z]{1,3}\$?[1-9]\d*(?::\$?[A-Za-z]{1,3}\$?[1-9]\d*)?$/;

function unquoteSheetQualifier(raw: string): string {
  const t = raw.trim();
  if (t.startsWith("'") && t.endsWith("'") && t.length >= 2) {
    return t.slice(1, -1).replace(/''/g, "'");
  }
  return t;
}

function makeParsedHtmlBindingSpec(
  rangeStr: string,
  sheetQualifier?: string,
  unitId?: string
): IParsedHtmlBindingSpec | null {
  const cleanRange = rangeStr.trim();
  if (!STRICT_A1_RANGE_RE.test(cleanRange)) return null;
  const parsed = parseA1Range(cleanRange);
  if (!parsed) return null;
  const hasColon = cleanRange.includes(':');
  return {
    ...(unitId ? { unitId, unitQualifier: unitId } : {}),
    ...(sheetQualifier ? { sheetQualifier } : {}),
    range: cleanRange.replace(/\$/g, '').toUpperCase(),
    startRow: parsed.startRow,
    endRow: parsed.endRow,
    startColumn: parsed.startColumn,
    endColumn: parsed.endColumn,
    row: parsed.startRow,
    col: parsed.startColumn,
    isRange:
      hasColon || parsed.endRow > parsed.startRow || parsed.endColumn > parsed.startColumn,
  };
}

/**
 * Parses declarative HTML cell/range binding specifications:
 * - `"B2"` / `"A1:C5"`
 * - `"Sheet1!B2"` / `"Sheet1!A1:C5"` / `"unitId:Sheet1!A1:C5"`
 * - `"sheetId:B2"` / `"sheetId:A1:C5"` / `"unitId:sheetId:A1:C5"` / `"unitId:sheetId:B2"`
 * Detects the trailing `A1[:C5]` range BEFORE splitting `unitId:sheetId` on `:`!
 */
export function parseHtmlBindingSpec(
  spec: string,
  knownSheets?: ReadonlySet<string>,
  preferRangeWhenTwoA1Parts = false
): IParsedHtmlBindingSpec | null {
  const trimmed = String(spec ?? '').trim();
  if (!trimmed) return null;

  // 1. Explicit `!` sheet qualifier (`Sheet1!A1:C5` or `unitId:Sheet1!A1:C5`)
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx > 0) {
    const rawPrefix = trimmed.slice(0, bangIdx).trim();
    const rangePart = trimmed.slice(bangIdx + 1).trim();
    const colonInPrefix = rawPrefix.indexOf(':');
    if (colonInPrefix > 0 && !rawPrefix.startsWith("'")) {
      const unitPart = rawPrefix.slice(0, colonInPrefix).trim();
      const sheetPart = unquoteSheetQualifier(rawPrefix.slice(colonInPrefix + 1));
      return makeParsedHtmlBindingSpec(rangePart, sheetPart || undefined, unitPart || undefined);
    }
    const sheetPart = unquoteSheetQualifier(rawPrefix);
    return makeParsedHtmlBindingSpec(rangePart, sheetPart || undefined);
  }

  // 2. No colon -> single A1 cell (`"B2"`)
  if (!trimmed.includes(':')) {
    return makeParsedHtmlBindingSpec(trimmed);
  }

  const parts = trimmed.split(':').map((s) => s.trim());
  if (parts.some((p) => p === '')) return null;

  // 3. 4+ parts (`unitId:sheetId:A1:C5`): trailing 2 parts form `A1:C5`
  if (parts.length >= 4) {
    const tailRange = `${parts[parts.length - 2]}:${parts[parts.length - 1]}`;
    if (STRICT_A1_CELL_RE.test(parts[parts.length - 2]) && STRICT_A1_CELL_RE.test(parts[parts.length - 1])) {
      const unitPart = parts[0];
      const sheetPart = unquoteSheetQualifier(parts.slice(1, parts.length - 2).join(':'));
      return makeParsedHtmlBindingSpec(tailRange, sheetPart || undefined, unitPart || undefined);
    }
    return null;
  }

  // 4. 3 parts: either `sheetId:A1:C5` OR `unitId:sheetId:A1`
  if (parts.length === 3) {
    const [p0, p1, p2] = parts;
    if (!STRICT_A1_CELL_RE.test(p2)) return null;
    const p1IsStrictA1 = STRICT_A1_CELL_RE.test(p1);
    const p1IsKnownSheet = Boolean(knownSheets?.has(p1));
    if (p1IsStrictA1 && !p1IsKnownSheet) {
      return makeParsedHtmlBindingSpec(`${p1}:${p2}`, unquoteSheetQualifier(p0));
    }
    return makeParsedHtmlBindingSpec(p2, unquoteSheetQualifier(p1), p0);
  }

  // 5. 2 parts: either `A1:C5` (range) OR `sheetId:A1` (single cell on `sheetId`)
  const [left, right] = parts;
  if (!STRICT_A1_CELL_RE.test(right)) return null;
  const leftIsStrictA1 = STRICT_A1_CELL_RE.test(left);
  if (!leftIsStrictA1) {
    return makeParsedHtmlBindingSpec(right, unquoteSheetQualifier(left));
  }
  if (knownSheets?.has(left) && !preferRangeWhenTwoA1Parts) {
    return makeParsedHtmlBindingSpec(right, unquoteSheetQualifier(left));
  }
  return makeParsedHtmlBindingSpec(`${left}:${right}`);
}

export const parseHtmlCellBindingSpec = parseHtmlBindingSpec;

function escapeHtmlText(raw: string): string {
  return raw
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getAttrValue(el: any, attrName: string, datasetKey: string): string | null {
  if (typeof el?.getAttribute === 'function') {
    const val = el.getAttribute(attrName);
    if (val != null && String(val).trim() !== '') return String(val);
  }
  if (el?.dataset && typeof el.dataset[datasetKey] === 'string' && el.dataset[datasetKey].trim() !== '') {
    return el.dataset[datasetKey];
  }
  return null;
}

function collectBoundHtmlElements(
  root: any,
  attrName: string,
  datasetKey: string,
  knownSheets?: ReadonlySet<string>,
  preferRange = false
): Array<{ el: any; spec: IParsedHtmlBindingSpec }> {
  const found: any[] = [];
  const seen = new Set<any>();

  const maybeAdd = (node: any) => {
    if (!node || seen.has(node)) return;
    if (getAttrValue(node, attrName, datasetKey)) {
      seen.add(node);
      found.push(node);
    }
  };

  maybeAdd(root);

  if (typeof root?.querySelectorAll === 'function') {
    const nodeList = root.querySelectorAll(`[${attrName}]`);
    if (nodeList) {
      for (const item of Array.from(nodeList)) {
        maybeAdd(item);
      }
    }
  } else {
    const walk = (node: any) => {
      if (!node) return;
      maybeAdd(node);
      const kids = node.children ?? node.childNodes;
      if (Array.isArray(kids) || (kids && typeof kids.length === 'number')) {
        for (let i = 0; i < kids.length; i++) {
          walk(kids[i]);
        }
      }
    };
    walk(root);
  }

  const bindings: Array<{ el: any; spec: IParsedHtmlBindingSpec }> = [];
  for (const el of found) {
    const rawSpec = getAttrValue(el, attrName, datasetKey);
    if (!rawSpec) continue;
    const parsed = parseHtmlBindingSpec(rawSpec, knownSheets, preferRange);
    if (parsed) {
      bindings.push({ el, spec: parsed });
    }
  }
  return bindings;
}

function findElementByIdInSubtree(root: any, targetId: string): any | null {
  if (!root || !targetId) return null;
  const readId = (node: any): string | null => {
    if (typeof node?.id === 'string' && node.id) return node.id;
    if (typeof node?.getAttribute === 'function') return node.getAttribute('id');
    return null;
  };
  if (readId(root) === targetId) return root;
  if (typeof root?.querySelector === 'function') {
    try {
      const hit = root.querySelector(`#${targetId}`);
      if (hit) return hit;
    } catch {
      // Fallback to tree walk
    }
  }
  const walk = (node: any): any | null => {
    if (!node) return null;
    if (readId(node) === targetId) return node;
    if (typeof node?.querySelectorAll === 'function' && !node.children) {
      const allWithId = node.querySelectorAll('[id]');
      if (allWithId) {
        for (const item of Array.from(allWithId)) {
          if (readId(item) === targetId) return item;
        }
      }
    }
    const kids = node.children ?? node.childNodes;
    if (Array.isArray(kids) || (kids && typeof kids.length === 'number')) {
      for (let i = 0; i < kids.length; i++) {
        const found = walk(kids[i]);
        if (found) return found;
      }
    }
    return null;
  };
  return walk(root);
}

/**
 * Declarative HTML Two-Way & 2D Range Binding:
 * - `[data-univer-cell-text="Sheet1!A1"]` for live cell text rendering
 * - `[data-univer-cell-model="Sheet1!A1"]` on `<input>/<select>/<textarea>` for two-way live sync
 * - `[data-univer-range-text="Sheet1!A1:C5"]` for 2D `<table>` (`<tbody><tr><td>`) or TSV rendering
 * - `[data-univer-range-subscribe="Sheet1!A1:C5"]` for reactive 2D range event/callback notifications
 */
export function bindWorkbookToHtml(
  workbook: FWorkbook,
  root: HTMLElement
): IHtmlWorkbookBindingHandle {
  const anyWb = workbook as Record<string, any>;
  const coreWorkbook: Workbook | undefined =
    typeof anyWb.getWorkbook === 'function'
      ? anyWb.getWorkbook()
      : anyWb._workbook
        ? (anyWb._workbook as Workbook)
        : typeof anyWb.getActiveSheet === 'function' && typeof anyWb.getSheetBySheetId === 'function'
          ? (anyWb as unknown as Workbook)
          : undefined;

  const commandService: ICommandService | undefined =
    typeof anyWb.getCommandService === 'function'
      ? anyWb.getCommandService()
      : anyWb._commandService;

  const injector =
    typeof anyWb.getInjector === 'function' ? anyWb.getInjector() : anyWb._injector;

  let templateService: ISheetTemplateService | undefined;
  try {
    templateService = injector?.get?.(ISheetTemplateService);
  } catch {
    templateService = undefined;
  }

  const unitId =
    workbook.getId?.() ??
    workbook.getUnitId?.() ??
    coreWorkbook?.getUnitId?.() ??
    workbook.save().id;

  const getKnownSheetQualifiers = (): Set<string> => {
    const set = new Set<string>();
    const snap = workbook.save();
    for (const [sid, sh] of Object.entries(snap.sheets ?? {})) {
      if (sid) set.add(sid);
      if (sh?.name) set.add(sh.name);
    }
    return set;
  };

  const resolveWorksheet = (sheetQualifier?: string) => {
    if (!coreWorkbook) return undefined;
    if (!sheetQualifier) return coreWorkbook.getActiveSheet();
    return (
      coreWorkbook.getSheetBySheetId(sheetQualifier) ??
      coreWorkbook.getSheetBySheetName(sheetQualifier) ??
      undefined
    );
  };

  const resolveSheetConfigAndId = (
    sheetQualifier: string | undefined,
    evaluatedSheets: Set<string>
  ): { sheetId: string; sheetCfg: Partial<IWorksheetData> | undefined } => {
    const sheet = resolveWorksheet(sheetQualifier);
    if (sheet) {
      const cfg = sheet.getConfig();
      const sid = sheet.getSheetId();
      if (!evaluatedSheets.has(sid)) {
        evaluateLiveSheetCells(cfg);
        evaluatedSheets.add(sid);
      }
      return { sheetId: sid, sheetCfg: cfg };
    }
    const snap = workbook.save();
    const sid =
      sheetQualifier && snap.sheets?.[sheetQualifier]
        ? sheetQualifier
        : Object.entries(snap.sheets ?? {}).find(([, s]) => s?.name === sheetQualifier)?.[0] ??
          snap.sheetOrder?.[0] ??
          Object.keys(snap.sheets ?? {})[0] ??
          '';
    const sheetSnap = sid ? snap.sheets?.[sid] : undefined;
    if (sheetSnap && sid && !evaluatedSheets.has(sid)) {
      evaluateLiveSheetCells(sheetSnap);
      evaluatedSheets.add(sid);
    }
    return { sheetId: sid, sheetCfg: sheetSnap };
  };

  const evaluateLiveSheetCells = (sheetCfg: Partial<IWorksheetData>) => {
    if (!sheetCfg.cellData) return;
    let hasFormula = false;
    for (const rowObj of Object.values(sheetCfg.cellData)) {
      if (!rowObj) continue;
      for (const c of Object.values(rowObj as Record<string, Nullable<ICellData>>)) {
        if (c?.f && String(c.f).startsWith('=')) {
          hasFormula = true;
          break;
        }
      }
      if (hasFormula) break;
    }
    if (hasFormula) {
      const activeDataset = templateService?.getActiveDataset(unitId);
      evaluateBasicSheetFormulas(sheetCfg.cellData, activeDataset, sheetCfg.mergeData);
    }
  };

  const buildCellStateFromSpec = (
    spec: IParsedHtmlBindingSpec,
    evaluatedSheets: Set<string>
  ): IHtmlBoundCellState => {
    const { sheetId, sheetCfg } = resolveSheetConfigAndId(spec.sheetQualifier, evaluatedSheets);
    const rawVal = sheetCfg ? resolveSheetCellRawValue(sheetCfg, spec.row, spec.col) : undefined;
    const rawCell = sheetCfg?.cellData?.[spec.row]?.[spec.col];
    const formula =
      rawCell?.f && String(rawCell.f).trim() !== '' ? String(rawCell.f) : null;
    const displayValue = rawVal == null ? '' : String(rawVal);
    return {
      value: rawVal ?? null,
      formula,
      displayValue,
      row: spec.row,
      col: spec.col,
      sheetId,
      cellRef: cellCoordsToA1(spec.row, spec.col),
    };
  };

  const buildRangeStateFromSpec = (
    spec: IParsedHtmlBindingSpec,
    evaluatedSheets: Set<string>
  ): IHtmlBoundRangeState => {
    const { sheetId, sheetCfg } = resolveSheetConfigAndId(spec.sheetQualifier, evaluatedSheets);
    const rows = Math.max(0, spec.endRow - spec.startRow + 1);
    const cols = Math.max(0, spec.endColumn - spec.startColumn + 1);
    const values: unknown[][] = [];
    const formulas: Array<Array<string | null>> = [];
    const displayValues: string[][] = [];

    for (let r = spec.startRow; r <= spec.endRow; r++) {
      const vRow: unknown[] = [];
      const fRow: Array<string | null> = [];
      const dRow: string[] = [];
      for (let c = spec.startColumn; c <= spec.endColumn; c++) {
        const rawVal = sheetCfg ? resolveSheetCellRawValue(sheetCfg, r, c) : undefined;
        const rawCell = sheetCfg?.cellData?.[r]?.[c];
        const f = rawCell?.f && String(rawCell.f).trim() !== '' ? String(rawCell.f) : null;
        vRow.push(rawVal ?? null);
        fRow.push(f);
        dRow.push(rawVal == null ? '' : String(rawVal));
      }
      values.push(vRow);
      formulas.push(fRow);
      displayValues.push(dRow);
    }

    return {
      values,
      formulas,
      displayValues,
      rows,
      cols,
      startRow: spec.startRow,
      endRow: spec.endRow,
      startColumn: spec.startColumn,
      endColumn: spec.endColumn,
      sheetId,
      range: `${cellCoordsToA1(spec.startRow, spec.startColumn)}:${cellCoordsToA1(spec.endRow, spec.endColumn)}`,
    };
  };

  const buildTypedCellPatch = (rawValue: unknown): ICellData => {
    if (typeof rawValue === 'boolean') {
      return { v: rawValue ? 1 : 0, t: CellValueType.BOOLEAN, f: null };
    }
    if (typeof rawValue === 'number' && Number.isFinite(rawValue)) {
      return { v: rawValue, t: CellValueType.NUMBER, f: null };
    }
    const str = rawValue == null ? '' : String(rawValue);
    const trimmed = str.trim();
    if (trimmed.startsWith('=') && trimmed.length > 1) {
      return { f: trimmed, v: 0, t: CellValueType.NUMBER };
    }
    if (
      trimmed !== '' &&
      !/^0\d+/.test(trimmed) &&
      /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(trimmed) &&
      Number.isFinite(Number(trimmed))
    ) {
      return { v: Number(trimmed), t: CellValueType.NUMBER, f: null };
    }
    return { v: str, t: CellValueType.STRING, f: null };
  };

  const renderRangeIntoElement = (el: any, rangeState: IHtmlBoundRangeState) => {
    const tag = String(el?.tagName ?? el?.nodeName ?? '').toUpperCase();
    if (tag === 'TABLE') {
      const trHtml = rangeState.displayValues
        .map(
          (rowVals) =>
            `<tr>${rowVals.map((cellTxt) => `<td>${escapeHtmlText(cellTxt)}</td>`).join('')}</tr>`
        )
        .join('');
      const tbodyHtml = `<tbody>${trHtml}</tbody>`;
      if (el.innerHTML !== tbodyHtml) {
        el.innerHTML = tbodyHtml;
      }
      // Also populate lightweight mock children when running in non-DOM test harnesses
      if (!el.ownerDocument && Array.isArray(el.children)) {
        const mockTbody: any = {
          tagName: 'TBODY',
          textContent: rangeState.displayValues.map((r) => r.join('\t')).join('\n'),
          children: rangeState.displayValues.map((rowVals) => ({
            tagName: 'TR',
            textContent: rowVals.join('\t'),
            children: rowVals.map((cellTxt) => ({
              tagName: 'TD',
              textContent: cellTxt,
              children: [],
            })),
          })),
        };
        el.children.length = 0;
        el.children.push(mockTbody);
      }
    } else {
      const tsv = rangeState.displayValues.map((rowVals) => rowVals.join('\t')).join('\n');
      if (el.textContent !== tsv) {
        el.textContent = tsv;
      }
      if (tag === 'TEXTAREA' || tag === 'INPUT') {
        el.value = tsv;
      }
    }
  };

  const dispatchRangeSubscribeOnElement = (el: any, payload: IHtmlBoundRangeState) => {
    el.__lastUniverRangeState = payload;
    if (typeof el.onUniverRangeChange === 'function') {
      el.onUniverRangeChange(payload);
    }
    if (typeof el.dispatchEvent === 'function') {
      try {
        if (typeof CustomEvent === 'function' && el.ownerDocument) {
          el.dispatchEvent(new CustomEvent('univer:range-change', { detail: payload }));
        } else {
          // Support lightweight mock elements whose `dispatchEvent` accepts event name or object
          el.dispatchEvent(
            typeof CustomEvent === 'function' && typeof EventTarget !== 'undefined' && el instanceof EventTarget
              ? new CustomEvent('univer:range-change', { detail: payload })
              : ('univer:range-change' as any)
          );
        }
      } catch {
        try {
          el.dispatchEvent('univer:range-change');
        } catch {
          // ignore
        }
      }
    }
  };

  let isSyncing = false;
  let disposed = false;
  let paused = false;
  const dirtyModelInputs = new Map<any, { spec: IParsedHtmlBindingSpec; value: unknown }>();
  const prevDomRangeSubscribeSig = new WeakMap<object, string>();

  const cellSubscribers = new Set<{
    spec: IParsedHtmlBindingSpec;
    lastSig: string;
    cb: (state: IHtmlBoundCellState) => void;
  }>();
  const rangeSubscribers = new Set<{
    spec: IParsedHtmlBindingSpec;
    lastSig: string;
    cb: (state: IHtmlBoundRangeState) => void;
  }>();

  const notifyProgrammaticSubscribers = (evaluatedSheets: Set<string>) => {
    for (const sub of cellSubscribers) {
      const st = buildCellStateFromSpec(sub.spec, evaluatedSheets);
      const sig = JSON.stringify([st.value, st.formula, st.displayValue]);
      if (sig !== sub.lastSig) {
        sub.lastSig = sig;
        sub.cb(st);
      }
    }
    for (const sub of rangeSubscribers) {
      const st = buildRangeStateFromSpec(sub.spec, evaluatedSheets);
      const sig = JSON.stringify([st.values, st.formulas, st.displayValues]);
      if (sig !== sub.lastSig) {
        sub.lastSig = sig;
        sub.cb(st);
      }
    }
  };

  const syncWorkbookToDom = (activeSourceEl?: any, forceEvenIfPaused = false) => {
    if (disposed || isSyncing || (paused && !forceEvenIfPaused)) return;
    isSyncing = true;
    try {
      const knownSheets = getKnownSheetQualifiers();
      const evaluatedSheets = new Set<string>();
      const textBindings = collectBoundHtmlElements(
        root,
        'data-univer-cell-text',
        'univerCellText',
        knownSheets,
        false
      );
      const modelBindings = collectBoundHtmlElements(
        root,
        'data-univer-cell-model',
        'univerCellModel',
        knownSheets,
        false
      );
      const rangeTextBindings = collectBoundHtmlElements(
        root,
        'data-univer-range-text',
        'univerRangeText',
        knownSheets,
        true
      );
      const rangeSubBindings = collectBoundHtmlElements(
        root,
        'data-univer-range-subscribe',
        'univerRangeSubscribe',
        knownSheets,
        true
      );

      for (const { el, spec } of textBindings) {
        const display = buildCellStateFromSpec(spec, evaluatedSheets).displayValue;
        if (el.textContent !== display) {
          el.textContent = display;
        }
      }

      for (const { el, spec } of modelBindings) {
        if (el === activeSourceEl) continue;
        const display = buildCellStateFromSpec(spec, evaluatedSheets).displayValue;
        if (String(el.type ?? '').toLowerCase() === 'checkbox') {
          el.checked = display === 'true' || display === '1' || display === 'TRUE';
        } else if (el.value !== display) {
          el.value = display;
        }
      }

      for (const { el, spec } of rangeTextBindings) {
        const rangeState = buildRangeStateFromSpec(spec, evaluatedSheets);
        renderRangeIntoElement(el, rangeState);
      }

      for (const { el, spec } of rangeSubBindings) {
        const rangeState = buildRangeStateFromSpec(spec, evaluatedSheets);
        const sig = JSON.stringify([
          rangeState.values,
          rangeState.formulas,
          rangeState.displayValues,
        ]);
        if (el && typeof el === 'object' && prevDomRangeSubscribeSig.get(el) !== sig) {
          prevDomRangeSubscribeSig.set(el, sig);
          dispatchRangeSubscribeOnElement(el, rangeState);
        }
      }

      notifyProgrammaticSubscribers(evaluatedSheets);
    } finally {
      isSyncing = false;
    }
  };

  const applyCellPatchToWorkbook = (
    spec: IParsedHtmlBindingSpec,
    rawDomValue: unknown,
    sourceEl?: any,
    forceEvenIfPaused = false
  ) => {
    if (disposed || isSyncing) return;
    if (paused && !forceEvenIfPaused) {
      if (sourceEl) dirtyModelInputs.set(sourceEl, { spec, value: rawDomValue });
      return;
    }
    const sheet = resolveWorksheet(spec.sheetQualifier);
    const cellPatch = buildTypedCellPatch(rawDomValue);

    isSyncing = true;
    try {
      if (sheet) {
        const subUnitId = sheet.getSheetId();
        if (commandService?.hasCommand?.(SetRangeValuesCommand.id)) {
          commandService.syncExecuteCommand(SetRangeValuesCommand.id, {
            unitId,
            subUnitId,
            range: {
              startRow: spec.row,
              endRow: spec.row,
              startColumn: spec.col,
              endColumn: spec.col,
            },
            value: cellPatch,
          });
        } else if (commandService?.hasCommand?.(SetRangeValuesMutation.id)) {
          commandService.syncExecuteCommand(SetRangeValuesMutation.id, {
            unitId,
            subUnitId,
            cellValue: {
              [spec.row]: {
                [spec.col]: cellPatch,
              },
            },
          });
        } else {
          const cfg = sheet.getConfig();
          cfg.cellData = cfg.cellData ?? {};
          cfg.cellData[spec.row] = cfg.cellData[spec.row] ?? {};
          cfg.cellData[spec.row][spec.col] = {
            ...(cfg.cellData[spec.row][spec.col] ?? {}),
            ...cellPatch,
          };
        }
        evaluateLiveSheetCells(sheet.getConfig());
      }
    } finally {
      isSyncing = false;
    }

    syncWorkbookToDom(sourceEl, forceEvenIfPaused);
  };

  const domCleanupFns: Array<() => void> = [];
  const initialKnownSheets = getKnownSheetQualifiers();
  const modelBindings = collectBoundHtmlElements(
    root,
    'data-univer-cell-model',
    'univerCellModel',
    initialKnownSheets,
    false
  );

  for (const { el, spec } of modelBindings) {
    const handler = () => {
      const nextVal =
        String(el.type ?? '').toLowerCase() === 'checkbox' ? Boolean(el.checked) : el.value;
      applyCellPatchToWorkbook(spec, nextVal, el);
    };
    if (typeof el.addEventListener === 'function') {
      el.addEventListener('input', handler);
      el.addEventListener('change', handler);
      domCleanupFns.push(() => {
        el.removeEventListener?.('input', handler);
        el.removeEventListener?.('change', handler);
      });
    }
  }

  let cmdSub: IDisposable | undefined;
  if (commandService?.onCommandExecuted) {
    cmdSub = commandService.onCommandExecuted(() => {
      if (!isSyncing && !disposed && !paused) {
        syncWorkbookToDom();
      }
    });
  }

  let metaSub: { unsubscribe(): void } | undefined;
  if (templateService?.metadataChange$) {
    metaSub = templateService.metadataChange$.subscribe(() => {
      if (!isSyncing && !disposed && !paused) {
        syncWorkbookToDom();
      }
    });
  }

  // Initial hydration from workbook -> HTML
  syncWorkbookToDom();

  const resolveElementOrDirectSpec = (
    elementIdOrSpec: string,
    preferRange: boolean
  ): IParsedHtmlBindingSpec | null => {
    const known = getKnownSheetQualifiers();
    const targetEl = findElementByIdInSubtree(root, elementIdOrSpec);
    if (targetEl) {
      const rawAttr = preferRange
        ? (getAttrValue(targetEl, 'data-univer-range-subscribe', 'univerRangeSubscribe') ??
          getAttrValue(targetEl, 'data-univer-range-text', 'univerRangeText'))
        : (getAttrValue(targetEl, 'data-univer-cell-subscribe', 'univerCellSubscribe') ??
          getAttrValue(targetEl, 'data-univer-cell-text', 'univerCellText') ??
          getAttrValue(targetEl, 'data-univer-cell-model', 'univerCellModel'));
      if (rawAttr) {
        return parseHtmlBindingSpec(rawAttr, known, preferRange);
      }
    }
    return parseHtmlBindingSpec(elementIdOrSpec, known, preferRange);
  };

  const flush = async (): Promise<void> => {
    if (disposed) return;
    if (dirtyModelInputs.size > 0) {
      const pending = Array.from(dirtyModelInputs.entries());
      dirtyModelInputs.clear();
      for (const [el, item] of pending) {
        applyCellPatchToWorkbook(item.spec, item.value, el, true);
      }
    }
    syncWorkbookToDom(undefined, true);
  };

  return {
    dispose: () => {
      if (disposed) return;
      disposed = true;
      dirtyModelInputs.clear();
      cellSubscribers.clear();
      rangeSubscribers.clear();
      for (const fn of domCleanupFns) {
        fn();
      }
      cmdSub?.dispose();
      metaSub?.unsubscribe();
    },
    flush,
    prepareToLeave: async (): Promise<void> => {
      await flush();
      paused = true;
    },
    resume: (): void => {
      if (disposed) return;
      paused = false;
      void flush();
    },
    isPaused: (): boolean => paused,
    getCellState: (specStr: string): IHtmlBoundCellState => {
      const parsed = parseHtmlBindingSpec(specStr, getKnownSheetQualifiers(), false);
      if (!parsed) {
        throw new Error(`Invalid cell binding spec: "${specStr}"`);
      }
      return buildCellStateFromSpec(parsed, new Set());
    },
    getRangeState: (specStr: string): IHtmlBoundRangeState => {
      const parsed = parseHtmlBindingSpec(specStr, getKnownSheetQualifiers(), true);
      if (!parsed) {
        throw new Error(`Invalid range binding spec: "${specStr}"`);
      }
      return buildRangeStateFromSpec(parsed, new Set());
    },
    setCellValue: (specStr: string, value: unknown): void => {
      const parsed = parseHtmlBindingSpec(specStr, getKnownSheetQualifiers(), false);
      if (!parsed) {
        throw new Error(`Invalid cell binding spec: "${specStr}"`);
      }
      applyCellPatchToWorkbook(parsed, value, undefined, true);
    },
    insertRowsWithValues: (
      specOrSheetOrInput: string | IHtmlInsertRowsInput,
      rowIndexOrValues?: number | unknown[][],
      rowsValuesArg?: unknown[][],
      startCol0Based = 0
    ): void => {
      if (disposed) return;
      let sheetQual: string | undefined;
      let insertAtRow = 0;
      let startCol = startCol0Based;
      let matrix: unknown[][] = [];

      if (typeof specOrSheetOrInput === 'object' && specOrSheetOrInput !== null) {
        sheetQual = specOrSheetOrInput.sheetId;
        insertAtRow = Math.max(0, Math.floor(specOrSheetOrInput.rowIndex));
        startCol = Math.max(0, Math.floor(specOrSheetOrInput.startCol ?? 0));
        matrix = specOrSheetOrInput.values ?? [];
      } else if (Array.isArray(rowIndexOrValues)) {
        const parsed = parseHtmlBindingSpec(specOrSheetOrInput, getKnownSheetQualifiers(), true);
        if (!parsed) {
          throw new Error(`Invalid target spec for insertRowsWithValues: "${specOrSheetOrInput}"`);
        }
        sheetQual = parsed.sheetQualifier;
        insertAtRow = parsed.startRow;
        startCol = parsed.startColumn;
        matrix = rowIndexOrValues;
      } else {
        const parsedMaybeCell = parseHtmlBindingSpec(
          specOrSheetOrInput,
          getKnownSheetQualifiers(),
          false
        );
        if (parsedMaybeCell && rowIndexOrValues === undefined) {
          sheetQual = parsedMaybeCell.sheetQualifier;
          insertAtRow = parsedMaybeCell.startRow;
          startCol = parsedMaybeCell.startColumn;
          matrix = rowsValuesArg ?? [];
        } else {
          sheetQual = specOrSheetOrInput || undefined;
          insertAtRow = Math.max(0, Math.floor(Number(rowIndexOrValues ?? 0)));
          matrix = rowsValuesArg ?? [];
        }
      }

      if (!Array.isArray(matrix) || matrix.length === 0) return;
      const sheet = resolveWorksheet(sheetQual);
      if (!sheet) return;
      const cfg = sheet.getConfig();
      const subUnitId = sheet.getSheetId();
      const rowDelta = matrix.length;

      isSyncing = true;
      try {
        const srcCells = cfg.cellData ?? {};
        const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
        const existingRowNums = Object.keys(srcCells)
          .map(Number)
          .filter((n) => !Number.isNaN(n))
          .sort((a, b) => a - b);

        // Shift rows `>= insertAtRow` down by `rowDelta` & widen aggregate formulas referencing `insertAtRow`
        const anchor1Based = Math.max(1, insertAtRow);
        for (const rk of existingRowNums) {
          if (rk < insertAtRow) {
            const rowClone: Record<number, ICellData> = {};
            for (const [ck, cVal] of Object.entries(srcCells[rk] ?? {})) {
              const cNum = Number(ck);
              if (Number.isNaN(cNum) || !cVal) continue;
              const cloned = Tools.deepClone(cVal);
              if (cloned.f && insertAtRow > 0) {
                cloned.f = shiftDownstreamFormulaAfterExpansion(cloned.f, anchor1Based, rowDelta);
              }
              rowClone[cNum] = cloned;
            }
            nextCells[rk] = rowClone;
          } else {
            const shiftedR = rk + rowDelta;
            const rowClone: Record<number, ICellData> = {};
            for (const [ck, cVal] of Object.entries(srcCells[rk] ?? {})) {
              const cNum = Number(ck);
              if (Number.isNaN(cNum) || !cVal) continue;
              const cloned = Tools.deepClone(cVal);
              if (cloned.f) {
                cloned.f = shiftDownstreamFormulaAfterExpansion(
                  cloned.f,
                  insertAtRow > 0 ? anchor1Based : 1,
                  rowDelta
                );
              }
              rowClone[cNum] = cloned;
            }
            nextCells[shiftedR] = rowClone;
          }
        }

        // Write newly inserted rows
        matrix.forEach((rowVals, rOffset) => {
          const dstR = insertAtRow + rOffset;
          nextCells[dstR] = nextCells[dstR] ?? {};
          rowVals.forEach((val, cOffset) => {
            nextCells[dstR][startCol + cOffset] = buildTypedCellPatch(val);
          });
        });

        cfg.cellData = nextCells;
        cfg.rowCount = Math.max(cfg.rowCount ?? 50, insertAtRow + rowDelta + 15);
        if (commandService?.hasCommand?.(SetRangeValuesMutation.id)) {
          commandService.syncExecuteCommand(SetRangeValuesMutation.id, {
            unitId,
            subUnitId,
            cellValue: nextCells,
          });
        }
        evaluateLiveSheetCells(cfg);
      } finally {
        isSyncing = false;
      }

      syncWorkbookToDom(undefined, true);
    },
    subscribeCellById: (
      elementIdOrSpec: string,
      callback: (state: IHtmlBoundCellState) => void
    ): IDisposable => {
      const spec = resolveElementOrDirectSpec(elementIdOrSpec, false);
      if (!spec) {
        throw new Error(`Cannot resolve cell binding for "${elementIdOrSpec}"`);
      }
      const initial = buildCellStateFromSpec(spec, new Set());
      const entry = {
        spec,
        lastSig: JSON.stringify([initial.value, initial.formula, initial.displayValue]),
        cb: callback,
      };
      cellSubscribers.add(entry);
      callback(initial);
      return {
        dispose: () => {
          cellSubscribers.delete(entry);
        },
      };
    },
    subscribeRangeById: (
      elementIdOrSpec: string,
      callback: (state: IHtmlBoundRangeState) => void
    ): IDisposable => {
      const spec = resolveElementOrDirectSpec(elementIdOrSpec, true);
      if (!spec) {
        throw new Error(`Cannot resolve range binding for "${elementIdOrSpec}"`);
      }
      const initial = buildRangeStateFromSpec(spec, new Set());
      const entry = {
        spec,
        lastSig: JSON.stringify([initial.values, initial.formulas, initial.displayValues]),
        cb: callback,
      };
      rangeSubscribers.add(entry);
      callback(initial);
      return {
        dispose: () => {
          rangeSubscribers.delete(entry);
        },
      };
    },
  };
}
