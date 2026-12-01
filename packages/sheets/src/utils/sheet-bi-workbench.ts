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
  ISheetTimelineConfig,
  ISheetWorkbookDiffResult,
  SheetTimelineGranularity,
} from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  evaluateBasicSheetFormulas,
  parseA1Range,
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

function toGranularityScalar(d: IParsedSheetDate, granularity: SheetTimelineGranularity): number {
  switch (granularity) {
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

    // 1. Active Slicers (AND intersection)
    for (const ps of parsedSlicers) {
      const rng = ps.rng!;
      if (r >= rng.startRow + 1 && r <= rng.endRow) {
        const raw = resolveSheetCellRawValue(sheet, r, ps.slicer.columnIndex);
        const cellStr = raw == null ? '' : String(raw).trim();
        if (!ps.allowed.has(cellStr)) {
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
export function resolveShapeDisplayText(
  sheet: Partial<IWorksheetData> | undefined,
  shape: ISheetFloatingShape
): string {
  const rawFormula = shape.formula?.trim();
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
    const textVal = resolvedVal == null ? '' : String(resolvedVal);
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
  const outStr = computed == null ? '' : String(computed);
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

interface IParsedHtmlCellSpec {
  sheetQualifier?: string;
  row: number;
  col: number;
}

function parseHtmlCellBindingSpec(spec: string): IParsedHtmlCellSpec | null {
  const trimmed = spec.trim();
  if (!trimmed) return null;
  const sepIdx = trimmed.indexOf(':') >= 0 ? trimmed.indexOf(':') : trimmed.indexOf('!');
  if (sepIdx > 0) {
    const sheetQual = trimmed.slice(0, sepIdx).trim();
    const a1Part = trimmed.slice(sepIdx + 1).trim();
    const coords = a1ToCellCoords(a1Part);
    if (!coords) return null;
    return { sheetQualifier: sheetQual, ...coords };
  }
  const coords = a1ToCellCoords(trimmed);
  return coords ? { ...coords } : null;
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
  datasetKey: string
): Array<{ el: any; spec: IParsedHtmlCellSpec }> {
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

  const bindings: Array<{ el: any; spec: IParsedHtmlCellSpec }> = [];
  for (const el of found) {
    const rawSpec = getAttrValue(el, attrName, datasetKey);
    if (!rawSpec) continue;
    const parsed = parseHtmlCellBindingSpec(rawSpec);
    if (parsed) {
      bindings.push({ el, spec: parsed });
    }
  }
  return bindings;
}

/**
 * Declarative HTML Two-Way Binding:
 * Binds `[data-univer-cell-text="sheetId:A1"]` (or `"A1"`) for live text rendering and
 * `[data-univer-cell-model="sheetId:A1"]` on `<input>/<select>/<textarea>` for two-way live sync
 * with worksheet cells and formulas.
 */
export function bindWorkbookToHtml(
  workbook: FWorkbook,
  root: HTMLElement
): IDisposable {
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

  const resolveWorksheet = (sheetQualifier?: string) => {
    if (!coreWorkbook) return undefined;
    if (!sheetQualifier) return coreWorkbook.getActiveSheet();
    return (
      coreWorkbook.getSheetBySheetId(sheetQualifier) ??
      coreWorkbook.getSheetBySheetName(sheetQualifier) ??
      undefined
    );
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

  const readBoundCellString = (spec: IParsedHtmlCellSpec, evaluatedSheets: Set<string>): string => {
    const sheet = resolveWorksheet(spec.sheetQualifier);
    if (sheet) {
      const cfg = sheet.getConfig();
      const sid = sheet.getSheetId();
      if (!evaluatedSheets.has(sid)) {
        evaluateLiveSheetCells(cfg);
        evaluatedSheets.add(sid);
      }
      const val = resolveSheetCellRawValue(cfg, spec.row, spec.col);
      return val == null ? '' : String(val);
    }

    const snap = workbook.save();
    const sid =
      spec.sheetQualifier && snap.sheets?.[spec.sheetQualifier]
        ? spec.sheetQualifier
        : Object.entries(snap.sheets ?? {}).find(([, s]) => s?.name === spec.sheetQualifier)?.[0] ??
          snap.sheetOrder?.[0] ??
          Object.keys(snap.sheets ?? {})[0];
    const sheetSnap = sid ? snap.sheets?.[sid] : undefined;
    if (!sheetSnap) return '';
    if (sid && !evaluatedSheets.has(sid)) {
      evaluateLiveSheetCells(sheetSnap);
      evaluatedSheets.add(sid);
    }
    const val = resolveSheetCellRawValue(sheetSnap, spec.row, spec.col);
    return val == null ? '' : String(val);
  };

  let isSyncing = false;
  let disposed = false;

  const syncWorkbookToDom = (activeSourceEl?: any) => {
    if (disposed || isSyncing) return;
    isSyncing = true;
    try {
      const evaluatedSheets = new Set<string>();
      const textBindings = collectBoundHtmlElements(
        root,
        'data-univer-cell-text',
        'univerCellText'
      );
      const modelBindings = collectBoundHtmlElements(
        root,
        'data-univer-cell-model',
        'univerCellModel'
      );

      for (const { el, spec } of textBindings) {
        const display = readBoundCellString(spec, evaluatedSheets);
        if (el.textContent !== display) {
          el.textContent = display;
        }
      }

      for (const { el, spec } of modelBindings) {
        if (el === activeSourceEl) continue;
        const display = readBoundCellString(spec, evaluatedSheets);
        if (String(el.type ?? '').toLowerCase() === 'checkbox') {
          el.checked = display === 'true' || display === '1' || display === 'TRUE';
        } else if (el.value !== display) {
          el.value = display;
        }
      }
    } finally {
      isSyncing = false;
    }
  };

  const writeDomValueToWorkbook = (spec: IParsedHtmlCellSpec, rawDomValue: unknown, sourceEl: any) => {
    if (disposed || isSyncing) return;
    const sheet = resolveWorksheet(spec.sheetQualifier);
    if (!sheet) return;
    const subUnitId = sheet.getSheetId();

    const str = rawDomValue == null ? '' : String(rawDomValue);
    const trimmed = str.trim();
    let cellPatch: ICellData;

    if (typeof rawDomValue === 'boolean') {
      cellPatch = { v: rawDomValue ? 1 : 0, t: CellValueType.BOOLEAN, f: null };
    } else if (trimmed.startsWith('=') && trimmed.length > 1) {
      cellPatch = { f: trimmed, v: 0, t: CellValueType.NUMBER };
    } else if (
      trimmed !== '' &&
      !/^0\d+/.test(trimmed) &&
      /^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(trimmed) &&
      Number.isFinite(Number(trimmed))
    ) {
      cellPatch = { v: Number(trimmed), t: CellValueType.NUMBER, f: null };
    } else {
      cellPatch = { v: str, t: CellValueType.STRING, f: null };
    }

    isSyncing = true;
    try {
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
    } finally {
      isSyncing = false;
    }

    syncWorkbookToDom(sourceEl);
  };

  const domCleanupFns: Array<() => void> = [];
  const modelBindings = collectBoundHtmlElements(
    root,
    'data-univer-cell-model',
    'univerCellModel'
  );

  for (const { el, spec } of modelBindings) {
    const handler = () => {
      const nextVal =
        String(el.type ?? '').toLowerCase() === 'checkbox' ? Boolean(el.checked) : el.value;
      writeDomValueToWorkbook(spec, nextVal, el);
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
      if (!isSyncing && !disposed) {
        syncWorkbookToDom();
      }
    });
  }

  let metaSub: { unsubscribe(): void } | undefined;
  if (templateService?.metadataChange$) {
    metaSub = templateService.metadataChange$.subscribe(() => {
      if (!isSyncing && !disposed) {
        syncWorkbookToDom();
      }
    });
  }

  // Initial hydration from workbook -> HTML
  syncWorkbookToDom();

  return {
    dispose: () => {
      if (disposed) return;
      disposed = true;
      for (const fn of domCleanupFns) {
        fn();
      }
      cmdSub?.dispose();
      metaSub?.unsubscribe();
    },
  };
}
