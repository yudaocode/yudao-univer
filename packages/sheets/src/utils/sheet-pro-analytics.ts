import {
  BooleanNumber,
  CellValueType,
  type ICellData,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
  Tools,
} from '@univerjs/core';
import type { ISheetIoAdapter, ISheetIoService } from '../services/sheet-io.service';
import type {
  ISheetCellYudaoMeta,
  ISheetFillSubmitPayload,
  ISheetFillValidationError,
  ISheetFillValidationResult,
  ISheetFloatingChart,
  ISheetPivotConfig,
  ISheetReportPackage,
  ISheetTemplateMetadata,
  SheetPivotAggFunc,
  SheetPivotValueShowAs,
  SheetValidatorPreset,
} from '../types/sheet-report';
import { parseFlexibleSheetDate } from './sheet-bi-workbench';
export { renderSheetChartSvg, resolveSheetChartData } from './sheet-chart-engine';
import { evaluateSafeArithmetic } from './sheet-dataset-engine';

/**
 * Guard helper returning `false` when workbook structure protection (`workbookStructureLocked`) is active,
 * preventing sheet insertion, deletion, renaming, or reordering.
 */
export function canMutateWorkbookStructure(
  source?: { workbookStructureLocked?: boolean } | null
): boolean {
  return source?.workbookStructureLocked !== true;
}

export function evaluatePivotCalculatedFormula(
  rawFormula: string,
  fieldSums: Map<string, number>
): number {
  let expr = String(rawFormula ?? '')
    .trim()
    .replace(/^=/, '');
  if (!expr) return 0;

  // Replace bracketed or single-quoted field names first: `[profit]` or `'毛利'`
  expr = expr.replace(/\[([^\]]+)\]|'([^']+)'/g, (_m, b1: string | undefined, b2: string | undefined) => {
    const key = (b1 ?? b2 ?? '').trim().toLowerCase();
    return `(${fieldSums.get(key) ?? 0})`;
  });

  // Replace bare field identifiers (sorted longest-first)
  const keys = Array.from(fieldSums.keys())
    .filter(Boolean)
    .sort((a, b) => b.length - a.length);
  for (const key of keys) {
    const escaped = key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`(?<![A-Za-z0-9_\\u4e00-\\u9fa5])${escaped}(?![A-Za-z0-9_\\u4e00-\\u9fa5])`, 'gi');
    expr = expr.replace(re, `(${fieldSums.get(key) ?? 0})`);
  }

  const val = evaluateSafeArithmetic(expr);
  return val !== null && Number.isFinite(val) ? roundStat(val) : 0;
}

const CN_DIGITS = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];
const CN_RADICES = ['', '拾', '佰', '仟'];
const CN_BIG_RADICES = ['', '万', '亿', '兆'];
const CN_DEC_UNITS = ['角', '分'];

const CN_UNIT_MULTIPLIERS: Record<string, number> = {
  f: 0.01,
  分: 0.01,
  j: 0.1,
  角: 0.1,
  yuan: 1,
  元: 1,
  s: 10,
  拾: 10,
  十: 10,
  b: 100,
  佰: 100,
  百: 100,
  q: 1e3,
  仟: 1e3,
  千: 1e3,
  w: 1e4,
  万: 1e4,
  sw: 1e5,
  拾万: 1e5,
  十万: 1e5,
  bw: 1e6,
  佰万: 1e6,
  百万: 1e6,
  qw: 1e7,
  仟万: 1e7,
  千万: 1e7,
  y: 1e8,
  亿: 1e8,
  sy: 1e9,
  拾亿: 1e9,
  十亿: 1e9,
  by: 1e10,
  佰亿: 1e10,
  百亿: 1e10,
  qy: 1e11,
  仟亿: 1e11,
  千亿: 1e11,
  wy: 1e12,
  万亿: 1e12,
  z: 1e12,
  兆: 1e12,
};

/**
 * Clean-room financial Chinese RMB uppercase converter (`CNMONEY` / `RMB`).
 * Supports optional `unitCode` (`s/b/q/w/sw/bw/qw/y/sy/by/qy/wy/j/f`) scaling!
 * Example: `formatCnMoney(12345.67)` -> `'壹万贰仟叁佰肆拾伍元陆角柒分'`
 * Example: `formatCnMoney(12.5, 'w')` -> `'壹拾贰万伍仟元整'`
 */
export function formatCnMoney(rawAmount: number | string, unitCode?: unknown): string {
  const baseNum =
    typeof rawAmount === 'number'
      ? rawAmount
      : Number(String(rawAmount ?? '').replace(/,/g, '').trim());
  if (!Number.isFinite(baseNum)) return String(rawAmount ?? '');

  let scale = 1;
  if (unitCode !== undefined && unitCode !== null && String(unitCode).trim() !== '') {
    const codeKey = String(unitCode).trim().toLowerCase();
    const mapped = CN_UNIT_MULTIPLIERS[codeKey] ?? CN_UNIT_MULTIPLIERS[String(unitCode).trim()];
    if (mapped !== undefined) {
      scale = mapped;
    } else {
      const numericScale = Number(codeKey);
      if (Number.isFinite(numericScale) && numericScale > 0) {
        scale = numericScale;
      }
    }
  }
  const num = baseNum * scale;
  if (Math.abs(num) < 0.0001) return '零元整';

  const prefix = num < 0 ? '负' : '';
  const absVal = Math.round(Math.abs(num) * 100);
  const integerStr = String(Math.floor(absVal / 100));
  const decVal = absVal % 100;

  let out = '';
  if (Number(integerStr) > 0) {
    let zeroCount = 0;
    const len = integerStr.length;
    for (let i = 0; i < len; i++) {
      const p = len - i - 1;
      const d = Number(integerStr[i]);
      const quotient = Math.floor(p / 4);
      const modulus = p % 4;
      if (d === 0) {
        zeroCount++;
      } else {
        if (zeroCount > 0) {
          out += CN_DIGITS[0];
        }
        zeroCount = 0;
        out += CN_DIGITS[d] + CN_RADICES[modulus];
      }
      if (modulus === 0 && zeroCount < 4) {
        out += CN_BIG_RADICES[quotient];
        zeroCount = 0;
      }
    }
    out += '元';
  }

  if (decVal === 0) {
    out += '整';
  } else {
    const jiao = Math.floor(decVal / 10);
    const fen = decVal % 10;
    if (jiao > 0) {
      out += CN_DIGITS[jiao] + CN_DEC_UNITS[0];
    } else if (Number(integerStr) > 0 && fen > 0) {
      out += CN_DIGITS[0];
    }
    if (fen > 0) {
      out += CN_DIGITS[fen] + CN_DEC_UNITS[1];
    }
  }

  return prefix + out;
}

/**
 * Extracts normalized `ISheetCellYudaoMeta` from `cell.custom`, honoring both
 * `cell.custom.yudaoMeta` and flat top-level `cell.custom` fields (`expand`, `group`, `hideIf`, `auto`).
 */
export function getCellYudaoMeta(cell: Nullable<ICellData>): ISheetCellYudaoMeta | null {
  const custom = cell?.custom as Record<string, unknown> | undefined;
  if (!custom) return null;
  const nested = (custom.yudaoMeta as ISheetCellYudaoMeta | undefined) ?? {};
  const merged: ISheetCellYudaoMeta = { ...nested };

  if (!merged.expand && (custom.expand === 'v' || custom.expand === 'h' || custom.expand === 'none')) {
    merged.expand = custom.expand;
  }
  if (merged.auto === undefined && custom.auto !== undefined) {
    merged.auto = custom.auto === true || custom.auto === '1' || custom.auto === 1;
  }
  if (merged.group === undefined && custom.group !== undefined) {
    merged.group = custom.group === true || custom.group === '1' || custom.group === 1;
  }
  if (!merged.hideIf && typeof custom.hideIf === 'string') {
    merged.hideIf = custom.hideIf;
  }
  if (!merged.leftParentCell && typeof custom.leftParentCell === 'string') {
    merged.leftParentCell = custom.leftParentCell;
  }
  if (!merged.topParentCell && typeof custom.topParentCell === 'string') {
    merged.topParentCell = custom.topParentCell;
  }
  if (!merged.zoneId && typeof custom.zoneId === 'string') {
    merged.zoneId = custom.zoneId;
  }
  if (merged.independentZone === undefined && typeof custom.independentZone === 'boolean') {
    merged.independentZone = custom.independentZone;
  }
  if (
    !merged.zoneMode &&
    (custom.zoneMode === 'shared' || custom.zoneMode === 'independent')
  ) {
    merged.zoneMode = custom.zoneMode;
  }
  if (merged.fillConfig && !merged.fillConfig.fieldKey && merged.fillConfig.field) {
    merged.fillConfig = {
      ...merged.fillConfig,
      fieldKey: merged.fillConfig.field,
    };
  }
  return Object.keys(merged).length > 0 ? merged : null;
}

type NormalizedPivotAgg =
  | 'SUM'
  | 'COUNT'
  | 'COUNTA'
  | 'AVG'
  | 'MAX'
  | 'MIN'
  | 'PRODUCT'
  | 'STDEV'
  | 'STDEVP'
  | 'VAR'
  | 'VARP';

function normalizePivotAggFunc(fn: SheetPivotAggFunc): NormalizedPivotAgg {
  const upper = String(fn || 'SUM').trim().toUpperCase();
  switch (upper) {
    case 'COUNT':
    case 'COUNTA':
    case 'AVG':
    case 'MAX':
    case 'MIN':
    case 'PRODUCT':
    case 'STDEV':
    case 'STDEVP':
    case 'VAR':
    case 'VARP':
      return upper;
    case 'SUM':
    default:
      return 'SUM';
  }
}

function roundStat(val: number): number {
  return Math.round(val * 10000) / 10000;
}

function aggregateNumbers(vals: number[], rawFn: SheetPivotAggFunc): number {
  const fn = normalizePivotAggFunc(rawFn);
  if (vals.length === 0) return 0;
  switch (fn) {
    case 'COUNT':
    case 'COUNTA':
      return vals.length;
    case 'SUM':
      return roundStat(vals.reduce((a, b) => a + b, 0));
    case 'AVG':
      return roundStat(vals.reduce((a, b) => a + b, 0) / vals.length);
    case 'MAX':
      return Math.max(...vals);
    case 'MIN':
      return Math.min(...vals);
    case 'PRODUCT':
      return roundStat(vals.reduce((a, b) => a * b, 1));
    case 'VAR': {
      if (vals.length <= 1) return 0;
      const mean = vals.reduce((a, b) => a + b, 0) / vals.length;
      const sq = vals.reduce((acc, x) => acc + (x - mean) ** 2, 0);
      return roundStat(sq / (vals.length - 1));
    }
    case 'VARP': {
      const mean = vals.reduce((a, b) => a + b, 0) / vals.length;
      const sq = vals.reduce((acc, x) => acc + (x - mean) ** 2, 0);
      return roundStat(sq / vals.length);
    }
    case 'STDEV': {
      if (vals.length <= 1) return 0;
      const mean = vals.reduce((a, b) => a + b, 0) / vals.length;
      const sq = vals.reduce((acc, x) => acc + (x - mean) ** 2, 0);
      return roundStat(Math.sqrt(sq / (vals.length - 1)));
    }
    case 'STDEVP': {
      const mean = vals.reduce((a, b) => a + b, 0) / vals.length;
      const sq = vals.reduce((acc, x) => acc + (x - mean) ** 2, 0);
      return roundStat(Math.sqrt(sq / vals.length));
    }
  }
}

function formatPivotRowDimLabel(
  rawStr: string,
  dimIdx: number,
  config: ISheetPivotConfig
): string {
  if (dimIdx !== 0 || !rawStr) return rawStr;

  if (config.dateGroupBy) {
    const parsed = parseFlexibleSheetDate(rawStr, false);
    if (parsed) {
      switch (config.dateGroupBy) {
        case 'year':
          return `${parsed.year}年`;
        case 'quarter':
          return `${parsed.year}-Q${parsed.quarter}`;
        case 'month':
          return `${parsed.year}-${String(parsed.month).padStart(2, '0')}`;
      }
    }
  }

  if (config.numberGroup && config.numberGroup.step > 0) {
    const { start, end, step } = config.numberGroup;
    const cleanNum = Number(rawStr.replace(/,/g, ''));
    if (Number.isFinite(cleanNum)) {
      if (cleanNum < start) return `<${start}`;
      if (cleanNum > end) return `>${end}`;
      const maxBuckets = Math.max(1, Math.ceil((end - start) / step));
      let idx = Math.floor((cleanNum - start) / step);
      if (idx >= maxBuckets) idx = maxBuckets - 1;
      const low = roundStat(start + idx * step);
      const high = roundStat(low + step);
      return `${low}-${high}`;
    }
  }

  return rawStr;
}

function parseSimpleRange(
  rangeStr: string | undefined,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): IRange {
  if (rangeStr) {
    let clean = rangeStr.trim();
    const bangIdx = clean.lastIndexOf('!');
    if (bangIdx >= 0) {
      clean = clean.slice(bangIdx + 1).trim();
    }
    const m = clean.match(/^\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)$/);
    if (m) {
      const toCol = (s: string) =>
        s
          .toUpperCase()
          .split('')
          .reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
      const c1 = toCol(m[1]);
      const r1 = Math.max(0, Number(m[2]) - 1);
      const c2 = toCol(m[3]);
      const r2 = Math.max(0, Number(m[4]) - 1);
      return {
        startRow: Math.min(r1, r2),
        endRow: Math.max(r1, r2),
        startColumn: Math.min(c1, c2),
        endColumn: Math.max(c1, c2),
      };
    }
  }

  const rowNums = Object.keys(cellData)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  if (rowNums.length === 0) {
    return { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 };
  }
  let minR = rowNums[0];
  const maxR = rowNums[rowNums.length - 1];
  const countPopulatedCols = (r: number) =>
    Object.values(cellData[r] ?? {}).filter((c) => {
      if (!c) return false;
      if (c.v != null && String(c.v).trim() !== '') return true;
      return Boolean(getCellYudaoMeta(c)?.diagonal?.text);
    }).length;

  // Prefer dense tabular header row (>= 5 columns) over key-value document metadata rows
  let foundDenseHeader = false;
  for (const r of rowNums) {
    if (countPopulatedCols(r) >= 5) {
      minR = r;
      foundDenseHeader = true;
      break;
    }
  }
  if (!foundDenseHeader) {
    for (const r of rowNums) {
      if (countPopulatedCols(r) >= 2) {
        minR = r;
        break;
      }
    }
  }
  let maxC = 0;
  for (let r = minR; r <= maxR; r++) {
    for (const ck of Object.keys(cellData[r] ?? {}).map(Number)) {
      if (!Number.isNaN(ck)) maxC = Math.max(maxC, ck);
    }
  }
  return { startRow: minR, endRow: maxR, startColumn: 0, endColumn: maxC };
}

/**
 * Clean-room 2D Pivot Table generator for enterprise BI analytics.
 * Builds a complete formatted `IWorksheetData` with Row Dimensions × Column Dimensions × Aggregated Measure
 * plus Row Totals, Column Subtotals, and Grand Total.
 */
export function buildPivotTableSheetData(
  sourceSheet: Partial<IWorksheetData>,
  config: ISheetPivotConfig,
  sheetId = 'sheet-pivot'
): Partial<IWorksheetData> {
  const srcCells = sourceSheet.cellData ?? {};
  const merges = sourceSheet.mergeData ?? [];
  const rng = parseSimpleRange(config.sourceRange, srcCells);
  const headerRow = rng.startRow;
  const showAs = config.valueShowAs ?? 'normal';
  const rOff = Math.max(0, config.targetRow ?? 0);
  const cOff = Math.max(0, config.targetCol ?? 0);

  const resolveCell = (r: number, c: number): Nullable<ICellData> => {
    const direct = srcCells[r]?.[c];
    if (direct?.v != null && String(direct.v).trim() !== '') return direct;
    const hitMerge = merges.find(
      (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
    );
    if (hitMerge) {
      return srcCells[hitMerge.startRow]?.[hitMerge.startColumn] ?? direct;
    }
    return direct;
  };

  const getHeader = (col: number) => {
    const hCell = srcCells[headerRow]?.[col];
    const diagText = getCellYudaoMeta(hCell)?.diagonal?.text;
    if (diagText) {
      const firstPart = diagText.split('|')[0]?.trim();
      if (firstPart) return firstPart;
    }
    const raw = hCell?.v;
    return raw != null && String(raw).trim() !== '' ? String(raw) : `列${col + 1}`;
  };

  const resolveFieldColIndex = (fieldOrIdx: string | number | undefined): number | null => {
    if (typeof fieldOrIdx === 'number' && Number.isFinite(fieldOrIdx) && fieldOrIdx >= 0) {
      return fieldOrIdx;
    }
    if (typeof fieldOrIdx === 'string') {
      const trimmed = fieldOrIdx.trim();
      if (/^\d+$/.test(trimmed)) return Number(trimmed);
      for (let c = rng.startColumn; c <= rng.endColumn; c++) {
        if (getHeader(c).trim().toLowerCase() === trimmed.toLowerCase()) return c;
      }
      if (/^[A-Za-z]{1,3}$/.test(trimmed)) {
        const colIdx =
          trimmed
            .toUpperCase()
            .split('')
            .reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
        if (colIdx >= rng.startColumn && colIdx <= rng.endColumn) return colIdx;
      }
    }
    return null;
  };

  const resolvedRowFields = (config.rowFields ?? [])
    .map(resolveFieldColIndex)
    .filter((n): n is number => n !== null);
  const resolvedColFields = (config.columnFields ?? [])
    .map(resolveFieldColIndex)
    .filter((n): n is number => n !== null);

  const rowDimCols =
    config.rowDimCols && config.rowDimCols.length > 0
      ? config.rowDimCols
      : resolvedRowFields.length > 0
        ? resolvedRowFields
        : [rng.startColumn];
  const colDimCols =
    config.colDimCols && config.colDimCols.length > 0 ? config.colDimCols : resolvedColFields;

  type NormalizedPivotShowAs =
    | 'normal'
    | 'percentOfGrandTotal'
    | 'percentOfRow'
    | 'percentOfColumn'
    | 'runningTotal'
    | 'rankAsc'
    | 'rankDesc'
    | 'diffFromPrev';

  const normalizeShowAs = (raw: SheetPivotValueShowAs | undefined): NormalizedPivotShowAs => {
    switch (raw) {
      case 'percentOfGrandTotal':
        return 'percentOfGrandTotal';
      case 'percentOfRow':
      case 'percentOfRowTotal':
        return 'percentOfRow';
      case 'percentOfColumn':
      case 'percentOfColumnTotal':
        return 'percentOfColumn';
      case 'runningTotal':
        return 'runningTotal';
      case 'rankAsc':
        return 'rankAsc';
      case 'rankDesc':
        return 'rankDesc';
      case 'diffFromPrev':
        return 'diffFromPrev';
      case 'normal':
      default:
        return 'normal';
    }
  };

  const isPercentShowAs = (mode: NormalizedPivotShowAs): boolean =>
    mode === 'percentOfGrandTotal' || mode === 'percentOfRow' || mode === 'percentOfColumn';

  const usedSpecLabels = new Set<string>();
  const valueSpecs: Array<{
    colIndex: number;
    aggFn: NormalizedPivotAgg;
    label: string;
    showAs: NormalizedPivotShowAs;
  }> =
    config.valueFields && config.valueFields.length > 0
      ? config.valueFields.map((vf, idx) => {
          const ci =
            resolveFieldColIndex(vf.colIndex ?? vf.field) ??
            config.valueCol ??
            rng.endColumn;
          const af = normalizePivotAggFunc(vf.aggFunc);
          const vfShowAs = normalizeShowAs(vf.showValuesAs ?? vf.valueShowAs ?? config.valueShowAs);
          let lbl = vf.name?.trim() || `${getHeader(ci)} (${af})`;
          if (usedSpecLabels.has(lbl)) {
            const suffix = vf.showValuesAs ?? vf.valueShowAs ?? `${idx + 1}`;
            lbl = `${lbl} [${suffix}]`;
          }
          usedSpecLabels.add(lbl);
          return { colIndex: ci, aggFn: af, label: lbl, showAs: vfShowAs };
        })
      : [
          (() => {
            const ci = config.valueCol ?? rng.endColumn;
            const af = normalizePivotAggFunc(config.aggFunc ?? 'SUM');
            const lbl = `${getHeader(ci)} (${af})`;
            usedSpecLabels.add(lbl);
            return {
              colIndex: ci,
              aggFn: af,
              label: lbl,
              showAs: normalizeShowAs(config.valueShowAs),
            };
          })(),
        ];

  const primaryShowAs = valueSpecs[0].showAs;
  const aggFn = valueSpecs[0].aggFn;
  const multiValMode = valueSpecs.length > 1;
  const filterSpecs = (config.filterFields ?? [])
    .map((ff) => ({
      colIndex: resolveFieldColIndex(ff.colIndex ?? ff.field),
      allowed: ff.selectedValues ? new Set(ff.selectedValues.map((s) => String(s).trim())) : null,
    }))
    .filter((f): f is { colIndex: number; allowed: Set<string> | null } => f.colIndex !== null);

  const showTotals = config.showSubtotals !== false;

  const rowKeyOrder: string[] = [];
  const rowKeyLabels = new Map<string, string[]>();
  const colKeyOrder: string[] = [];
  const colKeyAggMap = new Map<string, NormalizedPivotAgg>();
  const colKeySpecIdxMap = new Map<string, number>();
  const colKeyBaseItemMap = new Map<string, string>();
  const buckets = new Map<string, number[]>();
  const bucketSourceRows = new Map<string, number[]>();
  const calcFields = config.calculatedFields ?? [];
  const calcItems = config.calculatedItems ?? [];
  const groupFieldSums = new Map<string, Map<string, number>>();
  const grandFieldSums = new Map<string, number>();

  const colFieldKeys: Array<{ col: number; keys: string[] }> = [];
  if (calcFields.length > 0) {
    for (let c = rng.startColumn; c <= rng.endColumn; c++) {
      const hKey = getHeader(c).trim().toLowerCase();
      colFieldKeys.push({
        col: c,
        keys: Array.from(new Set([hKey, `col_${c}`, colIdxToA1Letter(c).toLowerCase()])),
      });
    }
  }

  for (let r = headerRow + 1; r <= rng.endRow; r++) {
    if (sourceSheet.rowData?.[r]?.hd === 1) continue;
    const rowObj = srcCells[r];
    if (!rowObj) continue;

    // Apply 4-quadrant filterFields (`<pageFields>`)
    let filteredOut = false;
    for (const fs of filterSpecs) {
      if (fs.allowed && fs.allowed.size > 0) {
        const cellText = String(resolveCell(r, fs.colIndex)?.v ?? '').trim();
        if (!fs.allowed.has(cellText)) {
          filteredOut = true;
          break;
        }
      }
    }
    if (filteredOut) continue;

    // Skip summary/total rows containing aggregate or CNMONEY formulas
    const hasSummaryFormula = Object.values(rowObj).some((cell) => {
      const f = String(cell?.f ?? '').toUpperCase();
      return f.includes('SUM(') || f.includes('AVERAGE(') || f.includes('CNMONEY(');
    });
    if (hasSummaryFormula) continue;

    const rawRowLabels = rowDimCols.map((c) => String(resolveCell(r, c)?.v ?? '').trim());
    if (rawRowLabels.every((v) => v === '' || v.startsWith('${') || v.startsWith('#{'))) continue;

    let anyMeasureMatched = false;
    for (let vsIdx = 0; vsIdx < valueSpecs.length; vsIdx++) {
      const vs = valueSpecs[vsIdx];
      const valCell = rowObj[vs.colIndex];
      const rawVal = valCell?.v;
      const rawStr = rawVal == null ? '' : String(rawVal).trim();
      const numVal = rawStr === '' ? Number.NaN : Number(rawStr.replace(/,/g, ''));

      if (vs.aggFn === 'COUNTA' || vs.aggFn === 'COUNT') {
        if (vs.aggFn === 'COUNTA' && rawStr === '') continue;
        if (vs.aggFn === 'COUNT' && (rawStr === '' || !Number.isFinite(numVal))) continue;
      } else if (rawStr === '' || !Number.isFinite(numVal)) {
        continue;
      }

      if (!anyMeasureMatched) {
        anyMeasureMatched = true;
        const rowLabels = rawRowLabels.map((lbl, idx) => formatPivotRowDimLabel(lbl, idx, config));
        const rKeyInit = rowLabels.join(' / ');
        if (!rowKeyLabels.has(rKeyInit)) {
          rowKeyOrder.push(rKeyInit);
          rowKeyLabels.set(rKeyInit, rowLabels);
        }
      }

      const rowLabels = rawRowLabels.map((lbl, idx) => formatPivotRowDimLabel(lbl, idx, config));
      const rKey = rowLabels.join(' / ');
      const baseColDimLabel =
        colDimCols.length > 0
          ? colDimCols
              .map((c) => String(resolveCell(r, c)?.v ?? '未分类').trim() || '未分类')
              .join(' / ')
          : '';
      const cKey =
        colDimCols.length > 0
          ? multiValMode
            ? `${baseColDimLabel} · ${vs.label}`
            : baseColDimLabel
          : vs.label;

      if (!colKeyOrder.includes(cKey)) {
        colKeyOrder.push(cKey);
        colKeyAggMap.set(cKey, vs.aggFn);
        colKeySpecIdxMap.set(cKey, vsIdx);
        colKeyBaseItemMap.set(cKey, baseColDimLabel || vs.label);
      }

      const bucketId = `${rKey}__||__${cKey}`;
      if (!buckets.has(bucketId)) buckets.set(bucketId, []);
      if (!bucketSourceRows.has(bucketId)) bucketSourceRows.set(bucketId, []);

      if (vs.aggFn === 'COUNTA' || vs.aggFn === 'COUNT') {
        buckets.get(bucketId)!.push(1);
      } else {
        buckets.get(bucketId)!.push(numVal);
      }
      bucketSourceRows.get(bucketId)!.push(r);
    }

    if (anyMeasureMatched && calcFields.length > 0) {
      const rKey = rawRowLabels
        .map((lbl, idx) => formatPivotRowDimLabel(lbl, idx, config))
        .join(' / ');
      let gMap = groupFieldSums.get(rKey);
      if (!gMap) {
        gMap = new Map<string, number>();
        groupFieldSums.set(rKey, gMap);
      }
      for (const { col, keys } of colFieldKeys) {
        const rawCellVal = rowObj[col]?.v;
        const parsedNum =
          rawCellVal == null || String(rawCellVal).trim() === ''
            ? Number.NaN
            : Number(String(rawCellVal).replace(/,/g, '').trim());
        if (Number.isFinite(parsedNum)) {
          for (const k of keys) {
            gMap.set(k, (gMap.get(k) ?? 0) + parsedNum);
            grandFieldSums.set(k, (grandFieldSums.get(k) ?? 0) + parsedNum);
          }
        }
      }
    }
  }

  if (colKeyOrder.length === 0) {
    valueSpecs.forEach((vs, vsIdx) => {
      colKeyOrder.push(vs.label);
      colKeyAggMap.set(vs.label, vs.aggFn);
      colKeySpecIdxMap.set(vs.label, vsIdx);
      colKeyBaseItemMap.set(vs.label, vs.label);
    });
  }

  // Pre-compute raw aggregated matrix + source row provenance before injecting Calculated Items
  const baseRowCount = rowKeyOrder.length;
  const baseColCount = colKeyOrder.length;
  const rawMatrix: number[][] = Array.from({ length: baseRowCount }, () =>
    new Array<number>(baseColCount).fill(0)
  );
  const cellSourceRows: number[][][] = Array.from({ length: baseRowCount }, () =>
    Array.from({ length: baseColCount }, () => [])
  );
  const rawRowTotals: number[] = new Array<number>(baseRowCount).fill(0);
  const rowSourceRows: number[][] = Array.from({ length: baseRowCount }, () => []);
  const vsRowTotals: number[][] = valueSpecs.map(() => new Array<number>(baseRowCount).fill(0));
  const vsGrandVals: number[][] = valueSpecs.map(() => []);
  const colAllValues = new Map<string, number[]>();
  const colAllSourceRows = new Map<string, number[]>();
  const grandAllValues: number[] = [];
  const grandAllSourceRows: number[] = [];

  rowKeyOrder.forEach((rKey, rIdx) => {
    const rowVals: number[] = [];
    const perSpecRowVals: number[][] = valueSpecs.map(() => []);
    const rSrcRows: number[] = [];
    colKeyOrder.forEach((cKey, j) => {
      const colAgg = colKeyAggMap.get(cKey) ?? aggFn;
      const vsIdx = colKeySpecIdxMap.get(cKey) ?? 0;
      const bId = `${rKey}__||__${cKey}`;
      const vals = buckets.get(bId) ?? [];
      const sRows = bucketSourceRows.get(bId) ?? [];
      rawMatrix[rIdx][j] = vals.length > 0 ? aggregateNumbers(vals, colAgg) : 0;
      cellSourceRows[rIdx][j] = sRows;
      rowVals.push(...vals);
      perSpecRowVals[vsIdx].push(...vals);
      rSrcRows.push(...sRows);

      if (!colAllValues.has(cKey)) colAllValues.set(cKey, []);
      if (!colAllSourceRows.has(cKey)) colAllSourceRows.set(cKey, []);
      colAllValues.get(cKey)!.push(...vals);
      colAllSourceRows.get(cKey)!.push(...sRows);

      grandAllValues.push(...vals);
      vsGrandVals[vsIdx].push(...vals);
      grandAllSourceRows.push(...sRows);
    });
    rawRowTotals[rIdx] = rowVals.length > 0 ? aggregateNumbers(rowVals, aggFn) : 0;
    valueSpecs.forEach((vs, vsIdx) => {
      const sv = perSpecRowVals[vsIdx];
      vsRowTotals[vsIdx][rIdx] = sv.length > 0 ? aggregateNumbers(sv, vs.aggFn) : 0;
    });
    rowSourceRows[rIdx] = Array.from(new Set(rSrcRows));
  });

  const rawColTotals: number[] = colKeyOrder.map((cKey) => {
    const colAgg = colKeyAggMap.get(cKey) ?? aggFn;
    const vals = colAllValues.get(cKey) ?? [];
    return vals.length > 0 ? aggregateNumbers(vals, colAgg) : 0;
  });
  const vsGrandTotals: number[] = valueSpecs.map((vs, vsIdx) => {
    const gv = vsGrandVals[vsIdx];
    return gv.length > 0 ? aggregateNumbers(gv, vs.aggFn) : 0;
  });
  const rawGrandTotal = grandAllValues.length > 0 ? aggregateNumbers(grandAllValues, aggFn) : 0;

  // Materialize Calculated Items (`config.calculatedItems`) on Column or Row Dimensions
  const calculatedRowIndices = new Set<number>();
  for (const ci of calcItems) {
    const itemName = ci.itemName?.trim();
    const formula = ci.formula?.trim();
    if (!itemName || !formula) continue;
    const ciColIdx = resolveFieldColIndex(ci.fieldColumn);
    if (ciColIdx === null) continue;

    if (colDimCols.includes(ciColIdx)) {
      const colPos = colDimCols.indexOf(ciColIdx);
      valueSpecs.forEach((vs, vsIdx) => {
        const newColKey = multiValMode ? `${itemName} · ${vs.label}` : itemName;
        if (colKeyOrder.includes(newColKey)) return;
        const specColIndices: Array<{ colIdx: number; itemKey: string }> = [];
        colKeyOrder.forEach((existingKey, existingJ) => {
          if ((colKeySpecIdxMap.get(existingKey) ?? 0) !== vsIdx) return;
          const baseLbl = colKeyBaseItemMap.get(existingKey) ?? existingKey;
          const parts = baseLbl.split(' / ');
          const targetPart = (parts[colPos] ?? baseLbl).trim().toLowerCase();
          if (targetPart) specColIndices.push({ colIdx: existingJ, itemKey: targetPart });
        });

        colKeyOrder.push(newColKey);
        colKeyAggMap.set(newColKey, vs.aggFn);
        colKeySpecIdxMap.set(newColKey, vsIdx);
        colKeyBaseItemMap.set(newColKey, itemName);

        for (let rIdx = 0; rIdx < rowKeyOrder.length; rIdx++) {
          const itemMap = new Map<string, number>();
          for (const { colIdx, itemKey } of specColIndices) {
            itemMap.set(itemKey, (itemMap.get(itemKey) ?? 0) + rawMatrix[rIdx][colIdx]);
          }
          rawMatrix[rIdx].push(evaluatePivotCalculatedFormula(formula, itemMap));
          cellSourceRows[rIdx].push([]);
        }
        const colTotMap = new Map<string, number>();
        for (const { colIdx, itemKey } of specColIndices) {
          colTotMap.set(itemKey, (colTotMap.get(itemKey) ?? 0) + rawColTotals[colIdx]);
        }
        rawColTotals.push(evaluatePivotCalculatedFormula(formula, colTotMap));
      });
    } else if (rowDimCols.includes(ciColIdx)) {
      const rowPos = rowDimCols.indexOf(ciColIdx);
      const existingRowCount = rowKeyOrder.length;
      if (rowDimCols.length === 1 || rowPos === 0) {
        if (!rowKeyLabels.has(itemName)) {
          const itemRows: Array<{ rIdx: number; itemKey: string }> = [];
          for (let rIdx = 0; rIdx < existingRowCount; rIdx++) {
            const lbls = rowKeyLabels.get(rowKeyOrder[rIdx]) ?? [rowKeyOrder[rIdx]];
            const k = (lbls[0] ?? rowKeyOrder[rIdx]).trim().toLowerCase();
            if (k) itemRows.push({ rIdx, itemKey: k });
          }
          const newRowVals: number[] = [];
          for (let j = 0; j < colKeyOrder.length; j++) {
            const itemMap = new Map<string, number>();
            for (const { rIdx, itemKey } of itemRows) {
              itemMap.set(itemKey, (itemMap.get(itemKey) ?? 0) + rawMatrix[rIdx][j]);
            }
            newRowVals.push(evaluatePivotCalculatedFormula(formula, itemMap));
          }
          const totMap = new Map<string, number>();
          for (const { rIdx, itemKey } of itemRows) {
            totMap.set(itemKey, (totMap.get(itemKey) ?? 0) + rawRowTotals[rIdx]);
          }
          const newRowIdx = rowKeyOrder.length;
          const paddedLabels = rowDimCols.map((_, idx) => (idx === 0 ? itemName : ''));
          rowKeyOrder.push(itemName);
          rowKeyLabels.set(itemName, paddedLabels);
          calculatedRowIndices.add(newRowIdx);
          rawMatrix.push(newRowVals);
          cellSourceRows.push(colKeyOrder.map(() => []));
          rawRowTotals.push(evaluatePivotCalculatedFormula(formula, totMap));
          valueSpecs.forEach((_vs, vsIdx) => {
            const vsMap = new Map<string, number>();
            for (const { rIdx, itemKey } of itemRows) {
              vsMap.set(itemKey, (vsMap.get(itemKey) ?? 0) + vsRowTotals[vsIdx][rIdx]);
            }
            vsRowTotals[vsIdx].push(evaluatePivotCalculatedFormula(formula, vsMap));
          });
          rowSourceRows.push([]);
        }
      } else {
        // Multi-level row dimension: evaluate calculated item within each distinct parent prefix
        const prefixes = new Map<string, { prefixLabels: string[]; rows: Array<{ rIdx: number; itemKey: string }> }>();
        for (let rIdx = 0; rIdx < existingRowCount; rIdx++) {
          const lbls = rowKeyLabels.get(rowKeyOrder[rIdx]) ?? [rowKeyOrder[rIdx]];
          const prefixLabels = lbls.slice(0, rowPos);
          const pKey = prefixLabels.join(' / ');
          const itemKey = (lbls[rowPos] ?? '').trim().toLowerCase();
          if (!prefixes.has(pKey)) {
            prefixes.set(pKey, { prefixLabels, rows: [] });
          }
          if (itemKey) prefixes.get(pKey)!.rows.push({ rIdx, itemKey });
        }
        for (const { prefixLabels, rows: pRows } of prefixes.values()) {
          const fullLabels = rowDimCols.map((_, idx) =>
            idx < rowPos ? (prefixLabels[idx] ?? '') : idx === rowPos ? itemName : ''
          );
          const fullKey = fullLabels.filter(Boolean).join(' / ');
          if (rowKeyLabels.has(fullKey)) continue;
          const newRowVals = colKeyOrder.map((_ck, j) => {
            const itemMap = new Map<string, number>();
            for (const { rIdx, itemKey } of pRows) {
              itemMap.set(itemKey, (itemMap.get(itemKey) ?? 0) + rawMatrix[rIdx][j]);
            }
            return evaluatePivotCalculatedFormula(formula, itemMap);
          });
          const totMap = new Map<string, number>();
          for (const { rIdx, itemKey } of pRows) {
            totMap.set(itemKey, (totMap.get(itemKey) ?? 0) + rawRowTotals[rIdx]);
          }
          const newRowIdx = rowKeyOrder.length;
          rowKeyOrder.push(fullKey);
          rowKeyLabels.set(fullKey, fullLabels);
          calculatedRowIndices.add(newRowIdx);
          rawMatrix.push(newRowVals);
          cellSourceRows.push(colKeyOrder.map(() => []));
          rawRowTotals.push(evaluatePivotCalculatedFormula(formula, totMap));
          valueSpecs.forEach((_vs, vsIdx) => {
            const vsMap = new Map<string, number>();
            for (const { rIdx, itemKey } of pRows) {
              vsMap.set(itemKey, (vsMap.get(itemKey) ?? 0) + vsRowTotals[vsIdx][rIdx]);
            }
            vsRowTotals[vsIdx].push(evaluatePivotCalculatedFormula(formula, vsMap));
          });
          rowSourceRows.push([]);
        }
      }
    }
  }

  const titleStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 13,
    cl: { rgb: '#1b1c1f' },
    bg: { rgb: '#ffffff' },
  };
  const headStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 10,
    cl: { rgb: '#1b1c1f' },
    bg: { rgb: '#f9fafb' },
    ht: 2,
    bd: {
      t: { s: 1, cl: { rgb: '#e3e5ea' } },
      b: { s: 1, cl: { rgb: '#e3e5ea' } },
      l: { s: 1, cl: { rgb: '#e3e5ea' } },
      r: { s: 1, cl: { rgb: '#e3e5ea' } },
    },
  };
  const bodyTextStyle: IStyleData = {
    fs: 10,
    cl: { rgb: '#31363f' },
    bd: {
      t: { s: 1, cl: { rgb: '#e3e5ea' } },
      b: { s: 1, cl: { rgb: '#e3e5ea' } },
      l: { s: 1, cl: { rgb: '#e3e5ea' } },
      r: { s: 1, cl: { rgb: '#e3e5ea' } },
    },
  };
  const plainBodyNumStyle: IStyleData = {
    ...bodyTextStyle,
    ht: 3,
  };
  const pctBodyNumStyle: IStyleData = {
    ...plainBodyNumStyle,
    n: { pattern: '0.00%' },
  };
  const bodyNumStyle: IStyleData = isPercentShowAs(primaryShowAs)
    ? pctBodyNumStyle
    : plainBodyNumStyle;
  const plainTotalStyle: IStyleData = {
    ...plainBodyNumStyle,
    bl: BooleanNumber.TRUE,
    bg: { rgb: '#f3f5ff' },
    cl: { rgb: '#2c53f1' },
  };
  const pctTotalStyle: IStyleData = {
    ...pctBodyNumStyle,
    bl: BooleanNumber.TRUE,
    bg: { rgb: '#f3f5ff' },
    cl: { rgb: '#2c53f1' },
  };
  const totalStyle: IStyleData = isPercentShowAs(primaryShowAs) ? pctTotalStyle : plainTotalStyle;

  const outCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const rowTotalColIdx = showTotals ? rowDimCols.length + colKeyOrder.length : -1;
  const calcColStartIdx = rowDimCols.length + colKeyOrder.length + (showTotals ? 1 : 0);
  const totalCols = calcColStartIdx + calcFields.length;

  // Row 0 (+ rOff): Pivot Title Banner
  outCells[rOff] = {
    [cOff]: {
      v:
        config.name ||
        `数据透视表 — 按【${rowDimCols.map(getHeader).join('/')}】汇总【${valueSpecs.map((v) => v.label).join('、')}】`,
      t: CellValueType.STRING,
      s: titleStyle,
    },
  };

  // Row 1 (+ rOff): Column Headers
  outCells[rOff + 1] = {};
  rowDimCols.forEach((colIdx, i) => {
    outCells[rOff + 1][cOff + i] = { v: getHeader(colIdx), t: CellValueType.STRING, s: headStyle };
  });
  colKeyOrder.forEach((cKey, j) => {
    outCells[rOff + 1][cOff + rowDimCols.length + j] = {
      v: cKey,
      t: CellValueType.STRING,
      s: headStyle,
    };
  });
  if (showTotals && rowTotalColIdx >= 0) {
    outCells[rOff + 1][cOff + rowTotalColIdx] = {
      v: '行总计',
      t: CellValueType.STRING,
      s: headStyle,
    };
  }
  calcFields.forEach((cf, k) => {
    outCells[rOff + 1][cOff + calcColStartIdx + k] = {
      v: cf.name,
      t: CellValueType.STRING,
      s: headStyle,
    };
  });

  const R = rowKeyOrder.length;
  const C = colKeyOrder.length;

  // Compute per-column `showValuesAs` / `valueShowAs` transformed values
  const displayMatrix: number[][] = Array.from({ length: R }, () => new Array<number>(C).fill(0));
  const displayRowTotals: number[] = new Array<number>(R).fill(0);
  const displayColTotals: number[] = new Array<number>(C).fill(0);
  let displayGrandTotal = rawGrandTotal;
  const nonCalcRowIndices = Array.from({ length: R }, (_, idx) => idx).filter(
    (idx) => !calculatedRowIndices.has(idx)
  );

  for (let j = 0; j < C; j++) {
    const cKey = colKeyOrder[j];
    const vsIdx = colKeySpecIdxMap.get(cKey) ?? 0;
    const colShowAs = valueSpecs[vsIdx]?.showAs ?? primaryShowAs;
    const gTot = vsGrandTotals[vsIdx] ?? rawGrandTotal;
    const cTot = rawColTotals[j];

    if (colShowAs === 'percentOfGrandTotal') {
      for (let rIdx = 0; rIdx < R; rIdx++) {
        displayMatrix[rIdx][j] = gTot !== 0 ? roundStat(rawMatrix[rIdx][j] / gTot) : 0;
      }
      displayColTotals[j] = gTot !== 0 ? roundStat(cTot / gTot) : 0;
    } else if (colShowAs === 'percentOfRow') {
      for (let rIdx = 0; rIdx < R; rIdx++) {
        const rTot = vsRowTotals[vsIdx]?.[rIdx] ?? rawRowTotals[rIdx];
        displayMatrix[rIdx][j] = rTot !== 0 ? roundStat(rawMatrix[rIdx][j] / rTot) : 0;
      }
      displayColTotals[j] = gTot !== 0 ? roundStat(cTot / gTot) : 0;
    } else if (colShowAs === 'percentOfColumn') {
      for (let rIdx = 0; rIdx < R; rIdx++) {
        displayMatrix[rIdx][j] = cTot !== 0 ? roundStat(rawMatrix[rIdx][j] / cTot) : 0;
      }
      displayColTotals[j] = cTot !== 0 ? 1 : 0;
    } else if (colShowAs === 'runningTotal') {
      let acc = 0;
      for (let rIdx = 0; rIdx < R; rIdx++) {
        if (calculatedRowIndices.has(rIdx)) {
          displayMatrix[rIdx][j] = rawMatrix[rIdx][j];
        } else {
          acc = roundStat(acc + rawMatrix[rIdx][j]);
          displayMatrix[rIdx][j] = acc;
        }
      }
      displayColTotals[j] = acc;
    } else if (colShowAs === 'rankDesc') {
      const refSlice = nonCalcRowIndices.map((idx) => rawMatrix[idx][j]);
      for (let rIdx = 0; rIdx < R; rIdx++) {
        const cur = rawMatrix[rIdx][j];
        displayMatrix[rIdx][j] = 1 + refSlice.filter((v) => v > cur).length;
      }
      displayColTotals[j] = cTot;
    } else if (colShowAs === 'rankAsc') {
      const refSlice = nonCalcRowIndices.map((idx) => rawMatrix[idx][j]);
      for (let rIdx = 0; rIdx < R; rIdx++) {
        const cur = rawMatrix[rIdx][j];
        displayMatrix[rIdx][j] = 1 + refSlice.filter((v) => v < cur).length;
      }
      displayColTotals[j] = cTot;
    } else if (colShowAs === 'diffFromPrev') {
      let prevVal: number | null = null;
      for (let rIdx = 0; rIdx < R; rIdx++) {
        if (calculatedRowIndices.has(rIdx)) {
          displayMatrix[rIdx][j] = rawMatrix[rIdx][j];
        } else if (prevVal === null) {
          displayMatrix[rIdx][j] = 0;
          prevVal = rawMatrix[rIdx][j];
        } else {
          displayMatrix[rIdx][j] = roundStat(rawMatrix[rIdx][j] - prevVal);
          prevVal = rawMatrix[rIdx][j];
        }
      }
      displayColTotals[j] = cTot;
    } else {
      for (let rIdx = 0; rIdx < R; rIdx++) {
        displayMatrix[rIdx][j] = rawMatrix[rIdx][j];
      }
      displayColTotals[j] = cTot;
    }
  }

  // Row Totals & Grand Total display transformation using primary `showAs`
  if (primaryShowAs === 'percentOfGrandTotal' || primaryShowAs === 'percentOfColumn') {
    for (let rIdx = 0; rIdx < R; rIdx++) {
      displayRowTotals[rIdx] =
        rawGrandTotal !== 0 ? roundStat(rawRowTotals[rIdx] / rawGrandTotal) : 0;
    }
    displayGrandTotal = rawGrandTotal !== 0 ? 1 : 0;
  } else if (primaryShowAs === 'percentOfRow') {
    for (let rIdx = 0; rIdx < R; rIdx++) {
      displayRowTotals[rIdx] = rawRowTotals[rIdx] !== 0 ? 1 : 0;
    }
    displayGrandTotal = rawGrandTotal !== 0 ? 1 : 0;
  } else if (primaryShowAs === 'runningTotal') {
    let rowAcc = 0;
    for (let rIdx = 0; rIdx < R; rIdx++) {
      if (calculatedRowIndices.has(rIdx)) {
        displayRowTotals[rIdx] = rawRowTotals[rIdx];
      } else {
        rowAcc = roundStat(rowAcc + rawRowTotals[rIdx]);
        displayRowTotals[rIdx] = rowAcc;
      }
    }
    displayGrandTotal = rowAcc;
  } else if (primaryShowAs === 'rankDesc') {
    const refTotals = nonCalcRowIndices.map((idx) => rawRowTotals[idx]);
    for (let rIdx = 0; rIdx < R; rIdx++) {
      const cur = rawRowTotals[rIdx];
      displayRowTotals[rIdx] = 1 + refTotals.filter((v) => v > cur).length;
    }
    displayGrandTotal = rawGrandTotal;
  } else if (primaryShowAs === 'rankAsc') {
    const refTotals = nonCalcRowIndices.map((idx) => rawRowTotals[idx]);
    for (let rIdx = 0; rIdx < R; rIdx++) {
      const cur = rawRowTotals[rIdx];
      displayRowTotals[rIdx] = 1 + refTotals.filter((v) => v < cur).length;
    }
    displayGrandTotal = rawGrandTotal;
  } else if (primaryShowAs === 'diffFromPrev') {
    let prevRowTot: number | null = null;
    for (let rIdx = 0; rIdx < R; rIdx++) {
      if (calculatedRowIndices.has(rIdx)) {
        displayRowTotals[rIdx] = rawRowTotals[rIdx];
      } else if (prevRowTot === null) {
        displayRowTotals[rIdx] = 0;
        prevRowTot = rawRowTotals[rIdx];
      } else {
        displayRowTotals[rIdx] = roundStat(rawRowTotals[rIdx] - prevRowTot);
        prevRowTot = rawRowTotals[rIdx];
      }
    }
    displayGrandTotal = rawGrandTotal;
  } else {
    for (let rIdx = 0; rIdx < R; rIdx++) {
      displayRowTotals[rIdx] = rawRowTotals[rIdx];
    }
    displayGrandTotal = rawGrandTotal;
  }

  // Write Body Rows
  rowKeyOrder.forEach((rKey, rIdx) => {
    const targetR = rOff + 2 + rIdx;
    outCells[targetR] = {};
    const labels = rowKeyLabels.get(rKey) ?? [rKey];
    labels.forEach((lbl, i) => {
      outCells[targetR][cOff + i] = { v: lbl, t: CellValueType.STRING, s: bodyTextStyle };
    });

    colKeyOrder.forEach((cKey, j) => {
      const vsIdx = colKeySpecIdxMap.get(cKey) ?? 0;
      const colShowAs = valueSpecs[vsIdx]?.showAs ?? primaryShowAs;
      outCells[targetR][cOff + rowDimCols.length + j] = {
        v: displayMatrix[rIdx][j],
        t: CellValueType.NUMBER,
        s: isPercentShowAs(colShowAs) ? pctBodyNumStyle : plainBodyNumStyle,
        custom: { yudaoPivotSourceRows: cellSourceRows[rIdx][j] },
      };
    });

    if (showTotals && rowTotalColIdx >= 0) {
      outCells[targetR][cOff + rowTotalColIdx] = {
        v: displayRowTotals[rIdx],
        t: CellValueType.NUMBER,
        s: totalStyle,
        custom: { yudaoPivotSourceRows: rowSourceRows[rIdx] },
      };
    }

    if (calcFields.length > 0) {
      const gSums = groupFieldSums.get(rKey) ?? new Map<string, number>();
      calcFields.forEach((cf, k) => {
        const calcVal = evaluatePivotCalculatedFormula(cf.formula, gSums);
        outCells[targetR][cOff + calcColStartIdx + k] = {
          v: calcVal,
          t: CellValueType.NUMBER,
          s: plainBodyNumStyle,
          custom: {
            yudaoPivotSourceRows: rowSourceRows[rIdx],
            yudaoPivotCalculatedField: cf.name,
          },
        };
      });
    }
  });

  // Bottom Grand Total Row
  if (showTotals) {
    const sumRow = rOff + 2 + rowKeyOrder.length;
    outCells[sumRow] = {};
    outCells[sumRow][cOff] = { v: '列总计', t: CellValueType.STRING, s: { ...plainTotalStyle, ht: 1 } };
    for (let i = 1; i < rowDimCols.length; i++) {
      outCells[sumRow][cOff + i] = { v: '', t: CellValueType.STRING, s: plainTotalStyle };
    }
    colKeyOrder.forEach((cKey, j) => {
      const vsIdx = colKeySpecIdxMap.get(cKey) ?? 0;
      const colShowAs = valueSpecs[vsIdx]?.showAs ?? primaryShowAs;
      outCells[sumRow][cOff + rowDimCols.length + j] = {
        v: displayColTotals[j],
        t: CellValueType.NUMBER,
        s: isPercentShowAs(colShowAs) ? pctTotalStyle : plainTotalStyle,
        custom: { yudaoPivotSourceRows: colAllSourceRows.get(cKey) ?? [] },
      };
    });
    if (rowTotalColIdx >= 0) {
      outCells[sumRow][cOff + rowTotalColIdx] = {
        v: displayGrandTotal,
        t: CellValueType.NUMBER,
        s: totalStyle,
        custom: { yudaoPivotSourceRows: grandAllSourceRows },
      };
    }
    calcFields.forEach((cf, k) => {
      const grandCalcVal = evaluatePivotCalculatedFormula(cf.formula, grandFieldSums);
      outCells[sumRow][cOff + calcColStartIdx + k] = {
        v: grandCalcVal,
        t: CellValueType.NUMBER,
        s: totalStyle,
        custom: {
          yudaoPivotSourceRows: grandAllSourceRows,
          yudaoPivotCalculatedField: cf.name,
        },
      };
    });
  }

  const columnData: Record<number, { w: number }> = {};
  for (let c = 0; c < totalCols; c++) {
    columnData[cOff + c] = { w: c < rowDimCols.length ? 140 : 120 };
  }

  return {
    id: sheetId,
    name: config.targetSheetName || '数据透视表',
    cellData: outCells,
    columnData,
    mergeData:
      totalCols > 1
        ? [{ startRow: rOff, endRow: rOff, startColumn: cOff, endColumn: cOff + totalCols - 1 }]
        : [],
    rowCount: Math.max(40, rOff + rowKeyOrder.length + 12),
    columnCount: Math.max(16, cOff + totalCols + 4),
  };
}

/**
 * Builds a drill-down detail worksheet containing the source header row plus exact source rows
 * that contributed to `(row, col)` on `pivotSheet`. Returns `null` when `(row, col)` has no source rows.
 */
export function buildPivotDrillDownSheetData(
  sourceSheet: Partial<IWorksheetData>,
  pivotSheet: Partial<IWorksheetData>,
  config: ISheetPivotConfig,
  row: number,
  col: number,
  detailSheetId: string,
  detailSheetName = '透视钻取明细'
): Partial<IWorksheetData> | null {
  const srcCells = sourceSheet.cellData ?? {};
  const merges = sourceSheet.mergeData ?? [];
  const rng = parseSimpleRange(config.sourceRange, srcCells);

  let targetCell = pivotSheet.cellData?.[row]?.[col];
  let sourceRowIndices = (targetCell?.custom as Record<string, unknown> | undefined)
    ?.yudaoPivotSourceRows as number[] | undefined;

  if (!Array.isArray(sourceRowIndices)) {
    const rebuilt = buildPivotTableSheetData(sourceSheet, config, pivotSheet.id || 'sheet-pivot');
    targetCell = rebuilt.cellData?.[row]?.[col];
    sourceRowIndices = (targetCell?.custom as Record<string, unknown> | undefined)
      ?.yudaoPivotSourceRows as number[] | undefined;
  }

  if (!Array.isArray(sourceRowIndices) || sourceRowIndices.length === 0) {
    return null;
  }

  const resolveSrcCell = (r: number, c: number): Nullable<ICellData> => {
    const direct = srcCells[r]?.[c];
    if (direct?.v != null && String(direct.v).trim() !== '') return direct;
    const hitMerge = merges.find(
      (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
    );
    if (hitMerge) {
      return srcCells[hitMerge.startRow]?.[hitMerge.startColumn] ?? direct;
    }
    return direct;
  };

  const headStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 10,
    cl: { rgb: '#1b1c1f' },
    bg: { rgb: '#f9fafb' },
    bd: {
      t: { s: 1, cl: { rgb: '#e3e5ea' } },
      b: { s: 1, cl: { rgb: '#e3e5ea' } },
      l: { s: 1, cl: { rgb: '#e3e5ea' } },
      r: { s: 1, cl: { rgb: '#e3e5ea' } },
    },
  };
  const bodyStyle: IStyleData = {
    fs: 10,
    cl: { rgb: '#31363f' },
    bd: {
      t: { s: 1, cl: { rgb: '#e3e5ea' } },
      b: { s: 1, cl: { rgb: '#e3e5ea' } },
      l: { s: 1, cl: { rgb: '#e3e5ea' } },
      r: { s: 1, cl: { rgb: '#e3e5ea' } },
    },
  };

  const detailCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const colSpan = rng.endColumn - rng.startColumn + 1;

  // Row 0: Header Row
  detailCells[0] = {};
  for (let c = rng.startColumn; c <= rng.endColumn; c++) {
    const outCol = c - rng.startColumn;
    const hCell = srcCells[rng.startRow]?.[c];
    const diagText = getCellYudaoMeta(hCell)?.diagonal?.text;
    const headerVal = diagText
      ? diagText.split('|')[0]?.trim() || `列${outCol + 1}`
      : hCell?.v != null && String(hCell.v).trim() !== ''
        ? hCell.v
        : `列${outCol + 1}`;
    detailCells[0][outCol] = {
      v: headerVal,
      t: CellValueType.STRING,
      s: headStyle,
    };
  }

  // Rows 1..N: Matching Source Detail Rows
  sourceRowIndices.forEach((srcRow, idx) => {
    const outRow = idx + 1;
    detailCells[outRow] = {};
    for (let c = rng.startColumn; c <= rng.endColumn; c++) {
      const outCol = c - rng.startColumn;
      const cell = resolveSrcCell(srcRow, c);
      if (!cell || cell.v === undefined || cell.v === null) {
        detailCells[outRow][outCol] = { v: '', t: CellValueType.STRING, s: bodyStyle };
      } else {
        detailCells[outRow][outCol] = {
          v: cell.v,
          t: typeof cell.v === 'number' ? CellValueType.NUMBER : (cell.t ?? CellValueType.STRING),
          s: bodyStyle,
        };
      }
    }
  });

  const columnData: Record<number, { w: number }> = {};
  for (let c = 0; c < colSpan; c++) {
    columnData[c] = { w: 128 };
  }

  return {
    id: detailSheetId,
    name: detailSheetName,
    cellData: detailCells,
    columnData,
    rowCount: Math.max(40, sourceRowIndices.length + 10),
    columnCount: Math.max(16, colSpan + 4),
  };
}

const ID_CARD_WEIGHTS = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
const ID_CARD_CHECKSUM_CHARS = ['1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2'];

function isValidChineseIdCard18(value: string): boolean {
  if (!/^[1-9]\d{5}(18|19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\d{3}[\dXx]$/.test(value)) {
    return false;
  }
  const year = Number(value.slice(6, 10));
  const month = Number(value.slice(10, 12));
  const day = Number(value.slice(12, 14));
  const dateObj = new Date(year, month - 1, day);
  if (
    dateObj.getFullYear() !== year ||
    dateObj.getMonth() + 1 !== month ||
    dateObj.getDate() !== day
  ) {
    return false;
  }
  let sum = 0;
  for (let i = 0; i < 17; i++) {
    sum += Number(value[i]) * ID_CARD_WEIGHTS[i];
  }
  return ID_CARD_CHECKSUM_CHARS[sum % 11] === value[17].toUpperCase();
}

export function validateValueWithPreset(
  preset: SheetValidatorPreset,
  rawStr: string
): { valid: boolean; label: string } {
  switch (preset) {
    case 'idCard':
      return { valid: isValidChineseIdCard18(rawStr), label: '18位身份证号码（含校验位）' };
    case 'mobile':
      return { valid: /^1[3-9]\d{9}$/.test(rawStr), label: '11位中国大陆手机号码' };
    case 'creditCode':
      return {
        valid: /^[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}$/.test(rawStr),
        label: '18位统一社会信用代码',
      };
    case 'plateNumber':
      return {
        valid: /^[京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼使领][A-HJ-NP-Z][A-HJ-NP-Z0-9]{4,5}[A-HJ-NP-Z0-9挂学警港澳使领]$/.test(
          rawStr
        ),
        label: '中国机动车车牌号',
      };
    case 'email':
      return {
        valid: /^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$/.test(rawStr),
        label: '电子邮箱地址',
      };
    case 'postalCode':
      return { valid: /^\d{6}$/.test(rawStr), label: '6位邮政编码' };
  }
}

/**
 * Validates all cells configured with `fillConfig` (`editable: true`) across a workbook,
 * supporting all 18 fill widget types, built-in Chinese enterprise `validatorPreset` rules,
 * custom regexes, numeric bounds, and in-sheet uniqueness checks.
 */
export function validateSheetFillForm(workbook: IWorkbookData): ISheetFillValidationResult {
  const errors: ISheetFillValidationError[] = [];
  const toColLetter = (col: number) => {
    let n = col + 1;
    let s = '';
    while (n > 0) {
      s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets ?? {})) {
    const sheet = workbook.sheets?.[sheetId];
    if (!sheet?.cellData) continue;
    const seenUniqueByField = new Map<string, Map<string, string>>();

    for (const [rk, rowObj] of Object.entries(sheet.cellData)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, rawCell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(ck);
        const cell = rawCell as Nullable<ICellData>;
        if (Number.isNaN(c) || !cell) continue;
        const meta = getCellYudaoMeta(cell);
        const fc = meta?.fillConfig;
        if (!fc?.editable) continue;

        const fieldKey = fc.fieldKey || fc.field || `col_${c}`;
        const rawStr = cell.v == null ? '' : String(cell.v).trim();
        const cellRef = `${toColLetter(c)}${r + 1}`;

        if (fc.required && rawStr === '') {
          errors.push({
            sheetId,
            cellRef,
            row: r,
            col: c,
            fieldKey,
            message: `单元格 ${cellRef}（${fieldKey}）为必填项`,
          });
          continue;
        }
        if (rawStr === '') continue;

        if (fc.widget === 'number' || fc.widget === 'money') {
          const num = Number(rawStr.replace(/,/g, ''));
          if (!Number.isFinite(num)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）必须为有效数值`,
            });
          } else {
            if (typeof fc.min === 'number' && num < fc.min) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）不能小于 ${fc.min}`,
              });
            }
            if (typeof fc.max === 'number' && num > fc.max) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）不能大于 ${fc.max}`,
              });
            }
          }
        } else if (fc.widget === 'time') {
          if (!/^([01]?\d|2[0-3]):[0-5]\d(:[0-5]\d)?$/.test(rawStr)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）必须为有效时间格式（HH:mm）`,
            });
          }
        } else if (fc.widget === 'color') {
          if (!/^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$|^rgba?\(/i.test(rawStr)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）必须为有效颜色值（如 #2563EB）`,
            });
          }
        }

        if (fc.options && fc.options.length > 0) {
          if (fc.widget === 'checkboxGroup') {
            const parts = rawStr
              .split(/[,，;；|]+/)
              .map((s) => s.trim())
              .filter(Boolean);
            if (parts.some((p) => !fc.options!.includes(p))) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）包含不在允许枚举内的多选项`,
              });
            }
          } else if (!fc.options.includes(rawStr)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）值不在允许枚举内`,
            });
          }
        }

        if (fc.validatorPreset) {
          const presetRes = validateValueWithPreset(fc.validatorPreset, rawStr);
          if (!presetRes.valid) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）不符合${presetRes.label}规范`,
            });
          }
        }

        if (fc.regex) {
          try {
            const re = new RegExp(fc.regex);
            if (!re.test(rawStr)) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）格式校验未通过`,
              });
            }
          } catch {
            // Ignore malformed user regex
          }
        }

        if (fc.unique || fc.checkUnique) {
          let fieldMap = seenUniqueByField.get(fieldKey);
          if (!fieldMap) {
            fieldMap = new Map<string, string>();
            seenUniqueByField.set(fieldKey, fieldMap);
          }
          const prevRef = fieldMap.get(rawStr);
          if (prevRef) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）与 ${prevRef} 值重复`,
            });
          } else {
            fieldMap.set(rawStr, cellRef);
          }
        }
      }
    }
  }

  return { valid: errors.length === 0, errors };
}

/**
 * Asynchronous fill form validator combining synchronous `validateSheetFillForm` rules
 * with backend/host `onCheckUnique` uniqueness verification.
 */
export async function validateSheetFillFormAsync(
  workbook: IWorkbookData,
  ioServiceOrAdapter?:
    | Pick<ISheetIoService, 'getAdapter' | 'checkCellUnique'>
    | ISheetIoAdapter
): Promise<ISheetFillValidationResult> {
  const syncResult = validateSheetFillForm(workbook);
  const errors: ISheetFillValidationError[] = [...syncResult.errors];

  const checkFn:
    | ((params: {
        unitId: string;
        sheetId: string;
        cellRef: string;
        fieldKey: string;
        value: unknown;
      }) => Promise<{ unique: boolean; message?: string }>)
    | undefined = (() => {
    if (!ioServiceOrAdapter) return undefined;
    if ('checkCellUnique' in ioServiceOrAdapter && typeof ioServiceOrAdapter.checkCellUnique === 'function') {
      const adapter = ioServiceOrAdapter.getAdapter?.();
      if (adapter && !adapter.onCheckUnique) return undefined;
      return (p) => ioServiceOrAdapter.checkCellUnique(p);
    }
    if ('onCheckUnique' in ioServiceOrAdapter && typeof ioServiceOrAdapter.onCheckUnique === 'function') {
      return (p) => ioServiceOrAdapter.onCheckUnique!(p);
    }
    return undefined;
  })();

  if (!checkFn) {
    return { valid: errors.length === 0, errors };
  }

  const toColLetter = (col: number) => {
    let n = col + 1;
    let s = '';
    while (n > 0) {
      s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };

  // Check if any cell explicitly opted into `unique` / `checkUnique`
  let hasExplicitUniqueCells = false;
  for (const sheet of Object.values(workbook.sheets ?? {})) {
    for (const rowObj of Object.values(sheet?.cellData ?? {})) {
      for (const cell of Object.values((rowObj ?? {}) as Record<string, Nullable<ICellData>>)) {
        const fc = getCellYudaoMeta(cell)?.fillConfig;
        if (fc?.editable && (fc.unique || fc.checkUnique)) {
          hasExplicitUniqueCells = true;
          break;
        }
      }
      if (hasExplicitUniqueCells) break;
    }
    if (hasExplicitUniqueCells) break;
  }

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets ?? {})) {
    const sheet = workbook.sheets?.[sheetId];
    if (!sheet?.cellData) continue;
    for (const [rk, rowObj] of Object.entries(sheet.cellData)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, rawCell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(ck);
        const cell = rawCell as Nullable<ICellData>;
        if (Number.isNaN(c) || !cell) continue;
        const fc = getCellYudaoMeta(cell)?.fillConfig;
        if (!fc?.editable) continue;
        if (hasExplicitUniqueCells && !fc.unique && !fc.checkUnique) continue;

        const rawStr = cell.v == null ? '' : String(cell.v).trim();
        if (rawStr === '') continue;

        const fieldKey = fc.fieldKey || fc.field || `col_${c}`;
        const cellRef = `${toColLetter(c)}${r + 1}`;
        const uniqueRes = await checkFn({
          unitId: workbook.id,
          sheetId,
          cellRef,
          fieldKey,
          value: cell.v,
        });
        if (!uniqueRes.unique) {
          errors.push({
            sheetId,
            cellRef,
            row: r,
            col: c,
            fieldKey,
            message:
              uniqueRes.message || `单元格 ${cellRef}（${fieldKey}）未通过唯一性校验（值已存在）`,
          });
        }
      }
    }
  }

  return { valid: errors.length === 0, errors };
}

/**
 * Extracts structured scalar fields & multi-row table records from all `fillConfig` cells in `workbook`.
 */
export function extractSheetFillValues(workbook: IWorkbookData): ISheetFillSubmitPayload {
  const fields: Record<string, unknown> = {};
  const rowsByIndex = new Map<number, Record<string, unknown>>();

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets ?? {})) {
    const sheet = workbook.sheets?.[sheetId];
    if (!sheet?.cellData) continue;

    // Count how many rows share the same `fieldKey` to distinguish scalar fields vs detail rows
    const fieldOccurrences = new Map<string, number>();
    for (const rowObj of Object.values(sheet.cellData)) {
      if (!rowObj) continue;
      for (const rawCell of Object.values(rowObj as Record<string, Nullable<ICellData>>)) {
        const fc = getCellYudaoMeta(rawCell)?.fillConfig;
        if (fc?.editable && fc.fieldKey) {
          fieldOccurrences.set(fc.fieldKey, (fieldOccurrences.get(fc.fieldKey) ?? 0) + 1);
        }
      }
    }

    for (const [rk, rowObj] of Object.entries(sheet.cellData)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const rawCell of Object.values(rowObj as Record<string, Nullable<ICellData>>)) {
        const cell = rawCell as Nullable<ICellData>;
        const fc = getCellYudaoMeta(cell)?.fillConfig;
        if (!fc?.editable || !fc.fieldKey) continue;
        const val = cell?.v ?? null;
        if ((fieldOccurrences.get(fc.fieldKey) ?? 0) > 1) {
          if (!rowsByIndex.has(r)) rowsByIndex.set(r, { _rowIndex: r + 1 });
          rowsByIndex.get(r)![fc.fieldKey] = val;
        } else {
          fields[fc.fieldKey] = val;
        }
      }
    }
  }

  const rows = Array.from(rowsByIndex.entries())
    .sort((a, b) => a[0] - b[0])
    .map(([, obj]) => obj);

  return {
    unitId: workbook.id,
    fields,
    rows,
  };
}


function colIdxToA1Letter(idx: number): string {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/**
 * Builds a Pivot-driven floating chart descriptor bound directly to a generated Pivot Sheet
 * Pivot-linked floating chart builder.
 */
export function buildPivotLinkedChart(
  pivotSheet: Partial<IWorksheetData>,
  config: ISheetPivotConfig,
  pivotSheetId: string
): ISheetFloatingChart | null {
  const rOff = Math.max(0, config.targetRow ?? 0);
  const cOff = Math.max(0, config.targetCol ?? 0);
  const cells = pivotSheet.cellData ?? {};
  const rowNums = Object.keys(cells)
    .map(Number)
    .filter((n) => !Number.isNaN(n) && n >= rOff + 1)
    .sort((a, b) => a - b);
  if (rowNums.length === 0) return null;

  const showTotals = config.showSubtotals !== false;
  const firstDataRow = rowNums.includes(rOff + 2) ? rOff + 2 : rOff + 1;
  const lastDataRow =
    showTotals && rowNums.length > 1 ? rowNums[rowNums.length - 2] : rowNums[rowNums.length - 1];
  const headerRowObj = cells[firstDataRow - 1] ?? cells[rOff] ?? {};
  const maxCol = Math.max(
    cOff + 1,
    ...Object.keys(headerRowObj)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
  );
  const targetValCol = maxCol;
  const catColLetter = colIdxToA1Letter(cOff);
  const valColLetter = colIdxToA1Letter(targetValCol);
  const startOneBased = firstDataRow + 1;
  const endOneBased = Math.max(startOneBased, lastDataRow + 1);

  return {
    id: `pivot_chart_${config.id || pivotSheetId}`,
    sheetId: pivotSheetId,
    sourceSheetId: pivotSheetId,
    ...(config.id ? { pivotId: config.id } : {}),
    title: `${pivotSheet.name || '数据透视表'} · 联动透视图`,
    chartType: config.pivotChartType ?? 'bar',
    categoryRange: `${catColLetter}${startOneBased}:${catColLetter}${endOneBased}`,
    valueRange: `${valColLetter}${startOneBased}:${valColLetter}${endOneBased}`,
    left: Math.min(580, (maxCol + 1) * 115 + 24),
    top: 32,
    width: 340,
    height: 210,
  };
}


/**
 * Exports a portable full-report migration bundle JSON (`.yudao-sheet.json`) containing
 * `version`, `workbook` snapshot, `metadata`, `loopBlocks`, `charts`, `printConfig`, and `protection`.
 */
export function exportSheetReportPackage(
  workbookSnapshot: IWorkbookData,
  metadata?: ISheetTemplateMetadata
): string {
  const clonedWb = Tools.deepClone(workbookSnapshot);
  const clonedMeta = Tools.deepClone(metadata ?? {});
  const loopBlocks = clonedMeta.loopBlocks ?? [];
  const charts = clonedMeta.charts ?? [];
  const printConfig = clonedMeta.printConfig;
  const protection = clonedMeta.protection;

  const pkg: ISheetReportPackage = {
    format: 'yudao-sheet-package',
    version: '1.6.203',
    exportedAt: new Date().toISOString(),
    workbook: clonedWb,
    metadata: {
      ...clonedMeta,
      loopBlocks,
      charts,
      ...(printConfig ? { printConfig } : {}),
      ...(protection ? { protection } : {}),
    },
    loopBlocks,
    charts,
    ...(printConfig ? { printConfig } : {}),
    ...(protection ? { protection } : {}),
  };

  return JSON.stringify(pkg, null, 2);
}

/**
 * Parses and validates a `.yudao-sheet.json` migration bundle (or raw `IWorkbookData` JSON),
 * hydrating normalized `workbook`, `metadata`, `loopBlocks`, `charts`, `printConfig`, and `protection`.
 */
export function importSheetReportPackage(
  jsonInput: string | Record<string, unknown>
): ISheetReportPackage {
  let parsed: Record<string, any>;
  if (typeof jsonInput === 'string') {
    try {
      parsed = JSON.parse(jsonInput);
    } catch (err: any) {
      throw new Error(`报表迁移包 JSON 解析失败: ${err?.message || String(err)}`);
    }
  } else if (jsonInput && typeof jsonInput === 'object') {
    parsed = Tools.deepClone(jsonInput);
  } else {
    throw new Error('无效的报表迁移包内容');
  }

  if (!parsed || typeof parsed !== 'object') {
    throw new Error('无效的报表迁移包结构');
  }

  // Support both full `yudao-sheet-package` envelope and bare `IWorkbookData` snapshot
  const isEnvelope = Boolean(parsed.workbook && typeof parsed.workbook === 'object');
  const workbook = (isEnvelope ? parsed.workbook : parsed) as IWorkbookData;
  if (!workbook.sheets || typeof workbook.sheets !== 'object') {
    throw new Error('报表迁移包缺少有效的工作簿 sheets 数据');
  }

  const rawMeta = (isEnvelope && parsed.metadata && typeof parsed.metadata === 'object'
    ? parsed.metadata
    : {}) as ISheetTemplateMetadata;

  const loopBlocks = Array.isArray(parsed.loopBlocks)
    ? parsed.loopBlocks
    : Array.isArray(rawMeta.loopBlocks)
      ? rawMeta.loopBlocks
      : [];
  const charts = Array.isArray(parsed.charts)
    ? parsed.charts
    : Array.isArray(rawMeta.charts)
      ? rawMeta.charts
      : [];
  const printConfig = (parsed.printConfig ?? rawMeta.printConfig) as
    | ISheetReportPackage['printConfig']
    | undefined;
  const protection = (parsed.protection ?? rawMeta.protection) as
    | ISheetReportPackage['protection']
    | undefined;

  const normalizedMetadata: ISheetTemplateMetadata = {
    ...rawMeta,
    loopBlocks,
    charts,
    ...(printConfig ? { printConfig } : {}),
    ...(protection ? { protection } : {}),
  };

  return {
    format: 'yudao-sheet-package',
    version: typeof parsed.version === 'string' ? parsed.version : '1.6.203',
    exportedAt: typeof parsed.exportedAt === 'string' ? parsed.exportedAt : new Date().toISOString(),
    workbook,
    metadata: normalizedMetadata,
    loopBlocks,
    charts,
    ...(printConfig ? { printConfig } : {}),
    ...(protection ? { protection } : {}),
  };
}
