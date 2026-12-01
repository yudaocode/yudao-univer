import {
  type ICellData,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
  Tools,
} from '@univerjs/core';
import type {
  ISheetConditionalRule,
  ISheetConditionalStyle,
  ISheetFilterCriterion,
  ISheetFilterView,
  ISheetStructuredTable,
} from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  colIndexToLetter,
  evaluateSafeArithmetic,
  letterToColIndex,
  parseA1Range,
  splitFormulaTopArgs,
} from './sheet-dataset-engine';

export interface IConditionalFormatEvalResult extends ISheetConditionalStyle {
  matched: boolean;
  matchedRuleIds: string[];
  stoppedByRuleId?: string;
  style: ISheetConditionalStyle;
}

function parseMultiSqref(sqref: string): IRange[] {
  const out: IRange[] = [];
  for (const part of String(sqref ?? '')
    .trim()
    .split(/[\s,]+/)) {
    if (!part) continue;
    const clean = part.includes('!') ? part.slice(part.indexOf('!') + 1) : part;
    const parsed = parseA1Range(clean);
    if (parsed) out.push(parsed);
  }
  return out;
}

function normalizeColorHex(raw?: Nullable<string>): string {
  if (!raw) return '';
  const clean = String(raw).trim().replace(/^#/, '').toLowerCase();
  if (/^[0-9a-f]{3}$/.test(clean)) {
    return `#${clean
      .split('')
      .map((ch) => ch + ch)
      .join('')}`;
  }
  if (/^[0-9a-f]{8}$/.test(clean)) {
    return `#${clean.slice(-6)}`;
  }
  if (/^[0-9a-f]{6}$/.test(clean)) {
    return `#${clean}`;
  }
  return clean ? `#${clean}` : '';
}

export function resolveCellColorHex(
  cell: Nullable<ICellData>,
  mode: 'bg' | 'fg',
  stylesMap?: Record<string, Nullable<IStyleData>>
): string {
  if (!cell?.s) return '';
  const st = typeof cell.s === 'string' ? stylesMap?.[cell.s] : cell.s;
  if (!st) return '';
  const rawRgb = mode === 'bg' ? st.bg?.rgb : st.cl?.rgb;
  return normalizeColorHex(rawRgb);
}

function shiftConditionalFormulaForCell(
  rawFormula: string,
  anchorRange: IRange,
  targetRow: number,
  targetCol: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): string {
  const dRow = targetRow - anchorRange.startRow;
  const dCol = targetCol - anchorRange.startColumn;
  if (dRow === 0 && dCol === 0) return rawFormula;

  return rawFormula.replace(
    /(\$?)([A-Za-z]+)(\$?)(\d+)(?!\s*\()/g,
    (full, colDollar: string, colStr: string, rowDollar: string, rowStr: string) => {
      const upper = colStr.toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') return full;
      const origCol = letterToColIndex(colStr);
      const origRow = Math.max(0, Number(rowStr) - 1);
      const nextRow = rowDollar === '$' ? origRow : Math.max(0, origRow + dRow);

      let nextCol = origCol;
      if (colDollar !== '$' && dCol !== 0) {
        const shiftedCol = Math.max(0, origCol + dCol);
        if (
          anchorRange.startColumn === anchorRange.endColumn ||
          origCol === anchorRange.startColumn ||
          cellData[nextRow]?.[shiftedCol] !== undefined
        ) {
          nextCol = shiftedCol;
        }
      }
      return `${colDollar}${colIndexToLetter(nextCol)}${rowDollar}${nextRow + 1}`;
    }
  );
}

function resolveSimpleTokenValue(
  rawToken: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): string | number | boolean {
  const t = rawToken.trim();
  if (!t) return '';
  if ((t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
    return t.slice(1, -1);
  }
  if (/^true$/i.test(t)) return true;
  if (/^false$/i.test(t)) return false;

  const isBlankMatch = t.match(/^ISBLANK\(\s*(\$?[A-Za-z]+\$?\d+)\s*\)$/i);
  if (isBlankMatch) {
    const coords = a1ToCellCoords(isBlankMatch[1]);
    const val = coords ? cellData[coords.row]?.[coords.col]?.v : undefined;
    return val === undefined || val === null || String(val) === '';
  }

  const modMatch = t.match(/^MOD\(\s*([^,]+)\s*,\s*([^)]+)\s*\)$/i);
  if (modMatch) {
    const a = Number(resolveSimpleTokenValue(modMatch[1], cellData));
    const b = Number(resolveSimpleTokenValue(modMatch[2], cellData));
    if (Number.isFinite(a) && Number.isFinite(b) && b !== 0) {
      return ((a % b) + b) % b;
    }
  }

  const coords = a1ToCellCoords(t);
  if (coords) {
    const raw = cellData[coords.row]?.[coords.col]?.v;
    if (raw === undefined || raw === null) return '';
    if (typeof raw === 'number' || typeof raw === 'boolean') return raw;
    const asNum = Number(raw);
    if (String(raw).trim() !== '' && Number.isFinite(asNum)) return asNum;
    return String(raw);
  }

  const directNum = Number(t);
  if (Number.isFinite(directNum)) return directNum;

  const substituted = t.replace(/\$?([A-Za-z]+)\$?(\d+)/g, (_m, cStr, rStr) => {
    const c = a1ToCellCoords(`${cStr}${rStr}`);
    const v = c ? Number(cellData[c.row]?.[c.col]?.v ?? 0) : 0;
    return String(Number.isFinite(v) ? v : 0);
  });
  const arith = evaluateSafeArithmetic(substituted);
  if (arith !== null) return arith;
  return t;
}

function evaluateConditionalExpression(
  rawExpr: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): boolean {
  const expr = rawExpr.trim().replace(/^=/, '').trim();
  if (!expr) return false;

  const andMatch = expr.match(/^AND\(\s*([\s\S]*)\s*\)$/i);
  if (andMatch) {
    const args = splitFormulaTopArgs(andMatch[1]);
    return args.length > 0 && args.every((a) => evaluateConditionalExpression(a, cellData));
  }
  const orMatch = expr.match(/^OR\(\s*([\s\S]*)\s*\)$/i);
  if (orMatch) {
    const args = splitFormulaTopArgs(orMatch[1]);
    return args.some((a) => evaluateConditionalExpression(a, cellData));
  }
  const notMatch = expr.match(/^NOT\(\s*([\s\S]*)\s*\)$/i);
  if (notMatch) {
    return !evaluateConditionalExpression(notMatch[1], cellData);
  }

  const ops = ['>=', '<=', '<>', '!=', '==', '=', '>', '<'] as const;
  let depth = 0;
  let quote: string | null = null;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (quote) {
      if (ch === quote && expr[i - 1] !== '\\') quote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      continue;
    }
    if (ch === '(') {
      depth++;
      continue;
    }
    if (ch === ')') {
      depth = Math.max(0, depth - 1);
      continue;
    }
    if (depth === 0) {
      for (const op of ops) {
        if (expr.startsWith(op, i)) {
          const lv = resolveSimpleTokenValue(expr.slice(0, i), cellData);
          const rv = resolveSimpleTokenValue(expr.slice(i + op.length), cellData);
          const ln = Number(lv);
          const rn = Number(rv);
          const bothNum =
            String(lv).trim() !== '' &&
            String(rv).trim() !== '' &&
            typeof lv !== 'boolean' &&
            typeof rv !== 'boolean' &&
            Number.isFinite(ln) &&
            Number.isFinite(rn);
          if (op === '=' || op === '==') {
            return bothNum ? ln === rn : String(lv) === String(rv);
          }
          if (op === '<>' || op === '!=') {
            return bothNum ? ln !== rn : String(lv) !== String(rv);
          }
          if (bothNum) {
            if (op === '>=') return ln >= rn;
            if (op === '<=') return ln <= rn;
            if (op === '>') return ln > rn;
            if (op === '<') return ln < rn;
          } else {
            const ls = String(lv);
            const rs = String(rv);
            if (op === '>=') return ls >= rs;
            if (op === '<=') return ls <= rs;
            if (op === '>') return ls > rs;
            if (op === '<') return ls < rs;
          }
        }
      }
    }
  }

  const single = resolveSimpleTokenValue(expr, cellData);
  if (typeof single === 'boolean') return single;
  if (typeof single === 'number') return single !== 0 && !Number.isNaN(single);
  const s = String(single).trim().toLowerCase();
  return s !== '' && s !== '0' && s !== 'false';
}

function matchesConditionalRuleAtCell(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  rule: ISheetConditionalRule,
  anchorRange: IRange,
  row: number,
  col: number
): boolean {
  const cell = cellData[row]?.[col];
  const rawVal = cell?.v;
  const strVal = rawVal === undefined || rawVal === null ? '' : String(rawVal);
  const numVal = strVal.trim() === '' ? Number.NaN : Number(strVal);

  if (rule.ruleType === 'containsText') {
    const needle = String(rule.value ?? rule.formula ?? '')
      .replace(/^"|"$/g, '')
      .trim();
    return needle !== '' && strVal.toLowerCase().includes(needle.toLowerCase());
  }

  if (rule.ruleType === 'expression') {
    const rawF = String(rule.formula ?? rule.value ?? '');
    if (!rawF) return false;
    const shifted = shiftConditionalFormulaForCell(rawF, anchorRange, row, col, cellData);
    return evaluateConditionalExpression(shifted, cellData);
  }

  // `cellIs`
  const op = rule.operator ?? 'greaterThan';
  if (op === 'between' || op === 'notBetween') {
    const pair = Array.isArray(rule.value) ? rule.value : [rule.value ?? 0, rule.formula ?? 0];
    const low = Number(resolveSimpleTokenValue(String(pair[0] ?? 0), cellData));
    const high = Number(resolveSimpleTokenValue(String(pair[1] ?? 0), cellData));
    if (!Number.isFinite(numVal) || !Number.isFinite(low) || !Number.isFinite(high)) return false;
    const lo = Math.min(low, high);
    const hi = Math.max(low, high);
    const inside = numVal >= lo && numVal <= hi;
    return op === 'between' ? inside : !inside;
  }

  const rawTarget = Array.isArray(rule.value)
    ? rule.value[0]
    : (rule.value ?? rule.formula ?? '');
  const resolvedTarget = resolveSimpleTokenValue(String(rawTarget).replace(/^=/, ''), cellData);
  const targetNum = Number(resolvedTarget);
  const bothNum =
    strVal.trim() !== '' &&
    String(resolvedTarget).trim() !== '' &&
    Number.isFinite(numVal) &&
    Number.isFinite(targetNum);

  switch (op) {
    case 'greaterThan':
    case '>':
      return bothNum ? numVal > targetNum : strVal > String(resolvedTarget);
    case 'greaterThanOrEqual':
    case '>=':
      return bothNum ? numVal >= targetNum : strVal >= String(resolvedTarget);
    case 'lessThan':
    case '<':
      return bothNum ? numVal < targetNum : strVal < String(resolvedTarget);
    case 'lessThanOrEqual':
    case '<=':
      return bothNum ? numVal <= targetNum : strVal <= String(resolvedTarget);
    case 'equal':
    case '==':
      return bothNum ? numVal === targetNum : strVal === String(resolvedTarget);
    case 'notEqual':
    case '!=':
      return bothNum ? numVal !== targetNum : strVal !== String(resolvedTarget);
    case 'containsText':
      return strVal.toLowerCase().includes(String(resolvedTarget).toLowerCase());
    default:
      return false;
  }
}

/**
 * Evaluates a priority-ordered chain of conditional format rules at `(row, col)`.
 * Sorts rules ascending by `priority` (`1` = highest priority), merges non-conflicting style attributes
 * without allowing lower-priority rules to clobber higher-priority attributes, and halts immediately
 * when a matching rule specifies `stopIfTrue: true`.
 */
export function evaluateConditionalFormatChain(
  sheetData: Partial<IWorksheetData> | IObjectMatrixPrimitiveType<ICellData>,
  rules: ISheetConditionalRule[],
  row: number,
  col: number
): IConditionalFormatEvalResult {
  const cellData: IObjectMatrixPrimitiveType<ICellData> =
    sheetData && 'cellData' in sheetData && sheetData.cellData
      ? (sheetData.cellData as IObjectMatrixPrimitiveType<ICellData>)
      : (sheetData as IObjectMatrixPrimitiveType<ICellData>);

  const applicable = rules
    .map((rule, idx) => {
      const ranges = parseMultiSqref(rule.range);
      const hitRange = ranges.find(
        (r) =>
          row >= r.startRow &&
          row <= r.endRow &&
          col >= r.startColumn &&
          col <= r.endColumn
      );
      return hitRange ? { rule, idx, hitRange } : null;
    })
    .filter((x): x is { rule: ISheetConditionalRule; idx: number; hitRange: IRange } => x !== null)
    .sort((a, b) => a.rule.priority - b.rule.priority || a.idx - b.idx);

  const mergedStyle: ISheetConditionalStyle = {};
  const matchedRuleIds: string[] = [];
  let stoppedByRuleId: string | undefined;

  for (const { rule, hitRange } of applicable) {
    if (!matchesConditionalRuleAtCell(cellData, rule, hitRange, row, col)) {
      continue;
    }
    matchedRuleIds.push(rule.id);
    if (mergedStyle.bg === undefined && rule.style.bg !== undefined) {
      mergedStyle.bg = rule.style.bg;
    }
    if (mergedStyle.fg === undefined && rule.style.fg !== undefined) {
      mergedStyle.fg = rule.style.fg;
    }
    if (mergedStyle.bold === undefined && rule.style.bold !== undefined) {
      mergedStyle.bold = rule.style.bold;
    }
    if (mergedStyle.italic === undefined && rule.style.italic !== undefined) {
      mergedStyle.italic = rule.style.italic;
    }
    if (rule.stopIfTrue) {
      stoppedByRuleId = rule.id;
      break;
    }
  }

  return {
    matched: matchedRuleIds.length > 0,
    matchedRuleIds,
    ...(stoppedByRuleId ? { stoppedByRuleId } : {}),
    style: { ...mergedStyle },
    ...mergedStyle,
  };
}

export interface IFilterViewEvalResult {
  visibleRows: number[];
  hiddenRows: number[];
  sortedVisibleRows: number[];
}

function matchesFilterCriterion(
  cell: Nullable<ICellData>,
  criterion: ISheetFilterCriterion | Array<string | number>,
  stylesMap?: Record<string, Nullable<IStyleData>>
): boolean {
  const raw = cell?.v;
  const strVal = raw === undefined || raw === null ? '' : String(raw).trim();
  const numVal = strVal === '' ? Number.NaN : Number(strVal);

  if (Array.isArray(criterion)) {
    const allowed = new Set(criterion.map((v) => String(v).trim()));
    return allowed.has(strVal);
  }

  if (criterion.values && criterion.values.length > 0) {
    const allowed = new Set(criterion.values.map((v) => String(v).trim()));
    if (!allowed.has(strVal)) return false;
  }

  if (criterion.targetColor) {
    const mode = criterion.colorMode ?? 'bg';
    const actualHex = resolveCellColorHex(cell, mode, stylesMap);
    if (actualHex !== normalizeColorHex(criterion.targetColor)) return false;
  }

  const effThreshold = criterion.threshold !== undefined ? criterion.threshold : criterion.value;
  if (criterion.operator && effThreshold !== undefined) {
    const thStr = String(effThreshold).trim();
    const thNum = Number(thStr);
    const bothNum = strVal !== '' && thStr !== '' && Number.isFinite(numVal) && Number.isFinite(thNum);
    switch (criterion.operator) {
      case '>':
      case 'gt':
      case 'greaterThan':
        if (!(bothNum ? numVal > thNum : strVal > thStr)) return false;
        break;
      case '>=':
      case 'gte':
      case 'greaterThanOrEqual':
        if (!(bothNum ? numVal >= thNum : strVal >= thStr)) return false;
        break;
      case '<':
      case 'lt':
      case 'lessThan':
        if (!(bothNum ? numVal < thNum : strVal < thStr)) return false;
        break;
      case '<=':
      case 'lte':
      case 'lessThanOrEqual':
        if (!(bothNum ? numVal <= thNum : strVal <= thStr)) return false;
        break;
      case '==':
      case 'eq':
      case 'equal':
        if (!(bothNum ? numVal === thNum : strVal === thStr)) return false;
        break;
      case '!=':
      case 'neq':
      case 'notEqual':
        if (!(bothNum ? numVal !== thNum : strVal !== thStr)) return false;
        break;
      case 'contains':
        if (!strVal.toLowerCase().includes(thStr.toLowerCase())) return false;
        break;
      case 'notContains':
        if (strVal.toLowerCase().includes(thStr.toLowerCase())) return false;
        break;
    }
  }

  return true;
}

/**
 * Evaluates a collaborator's independent `ISheetFilterView` against `sheetData` WITHOUT mutating
 * shared worksheet cells or `rowData` visibility flags.
 */
export function evaluateFilterViewVisibleRows(
  sheetData: Partial<IWorksheetData>,
  filterView: ISheetFilterView,
  stylesMap?: Record<string, Nullable<IStyleData>>
): IFilterViewEvalResult {
  const cells = sheetData.cellData ?? {};
  const rng = parseA1Range(filterView.range) ?? {
    startRow: 0,
    endRow: Math.max(0, ...Object.keys(cells).map(Number).filter((n) => !Number.isNaN(n))),
    startColumn: 0,
    endColumn: 0,
  };
  const dataStartRow = rng.endRow > rng.startRow ? rng.startRow + 1 : rng.startRow;
  const visibleRows: number[] = [];
  const hiddenRows: number[] = [];

  for (let r = dataStartRow; r <= rng.endRow; r++) {
    let pass = true;
    for (const [colKey, crit] of Object.entries(filterView.criteriaByCol ?? {})) {
      const colIdx = Number(colKey);
      if (Number.isNaN(colIdx) || !crit) continue;
      if (!matchesFilterCriterion(cells[r]?.[colIdx], crit, stylesMap)) {
        pass = false;
        break;
      }
    }
    if (pass) visibleRows.push(r);
    else hiddenRows.push(r);
  }

  const sortedVisibleRows = [...visibleRows];
  if (filterView.sortSpec) {
    const { colIndex, order, ascending } = filterView.sortSpec;
    const sign = order === 'desc' || ascending === false ? -1 : 1;
    sortedVisibleRows.sort((ra, rb) => {
      const va = cells[ra]?.[colIndex]?.v;
      const vb = cells[rb]?.[colIndex]?.v;
      const sa = va == null ? '' : String(va);
      const sb = vb == null ? '' : String(vb);
      const na = Number(sa);
      const nb = Number(sb);
      if (sa !== '' && sb !== '' && Number.isFinite(na) && Number.isFinite(nb)) {
        return (na - nb) * sign || ra - rb;
      }
      return sa.localeCompare(sb, 'zh-CN') * sign || ra - rb;
    });
  }

  return { visibleRows, hiddenRows, sortedVisibleRows };
}

function resolveDataStartRowForRange(
  cells: IObjectMatrixPrimitiveType<ICellData>,
  rng: IRange,
  colIndex: number,
  mode: 'bg' | 'fg',
  targetHex: string,
  stylesMap?: Record<string, Nullable<IStyleData>>,
  hasHeader?: boolean
): number {
  if (typeof hasHeader === 'boolean') {
    return hasHeader && rng.endRow > rng.startRow ? rng.startRow + 1 : rng.startRow;
  }
  if (rng.startRow > 0 || rng.endRow <= rng.startRow) {
    return rng.startRow;
  }
  const firstRowMatchesColor =
    resolveCellColorHex(cells[rng.startRow]?.[colIndex], mode, stylesMap) === targetHex;
  if (firstRowMatchesColor) return rng.startRow;

  const firstRowVals = Object.values(cells[rng.startRow] ?? {});
  const secondRowVals = Object.values(cells[rng.startRow + 1] ?? {});
  const firstAllStrings =
    firstRowVals.length > 0 &&
    firstRowVals.every((c) => c?.v == null || typeof c.v === 'string');
  const secondHasNumbers = secondRowVals.some((c) => typeof c?.v === 'number');
  if (firstAllStrings && (secondHasNumbers || rng.endRow - rng.startRow >= 2)) {
    return rng.startRow + 1;
  }
  return rng.startRow;
}

/**
 * Builds a sorted copy of `sheetData` moving rows in `rangeA1` whose `colIndex` cell matches
 * `targetColor` (`mode: 'bg' | 'fg'`) to the top while preserving relative row order.
 */
export function buildSortedWorksheetByColor(
  sheetData: Partial<IWorksheetData>,
  rangeA1: string,
  colIndex: number,
  mode: 'bg' | 'fg',
  targetColor: string,
  options?: {
    hasHeader?: boolean;
    stylesMap?: Record<string, Nullable<IStyleData>>;
  }
): { nextSheet: Partial<IWorksheetData>; movedCount: number } {
  const rng = parseA1Range(rangeA1);
  if (!rng) return { nextSheet: Tools.deepClone(sheetData), movedCount: 0 };
  const cells = sheetData.cellData ?? {};
  const targetHex = normalizeColorHex(targetColor);
  const dataStart = resolveDataStartRowForRange(
    cells,
    rng,
    colIndex,
    mode,
    targetHex,
    options?.stylesMap,
    options?.hasHeader
  );

  const matchingRows: number[] = [];
  const otherRows: number[] = [];
  for (let r = dataStart; r <= rng.endRow; r++) {
    const cellHex = resolveCellColorHex(cells[r]?.[colIndex], mode, options?.stylesMap);
    if (targetHex && cellHex === targetHex) {
      matchingRows.push(r);
    } else {
      otherRows.push(r);
    }
  }

  const nextOrder = [...matchingRows, ...otherRows];
  const nextSheet = Tools.deepClone(sheetData);
  nextSheet.cellData = nextSheet.cellData ?? {};

  nextOrder.forEach((srcRow, idx) => {
    const dstRow = dataStart + idx;
    nextSheet.cellData![dstRow] = nextSheet.cellData![dstRow] ?? {};
    for (let c = rng.startColumn; c <= rng.endColumn; c++) {
      const srcCell = cells[srcRow]?.[c];
      if (srcCell) {
        nextSheet.cellData![dstRow][c] = Tools.deepClone(srcCell);
      } else {
        delete nextSheet.cellData![dstRow][c];
      }
    }
  });

  return { nextSheet, movedCount: matchingRows.length };
}

/**
 * Computes `rowHiddenMap` (`hd: 0 | 1`) filtering rows in `rangeA1` by cell background or font color.
 */
export function computeColorFilteredRowHiddenMap(
  sheetData: Partial<IWorksheetData>,
  rangeA1: string,
  colIndex: number,
  mode: 'bg' | 'fg',
  targetColor: string,
  options?: {
    hasHeader?: boolean;
    stylesMap?: Record<string, Nullable<IStyleData>>;
  }
): { rowHiddenMap: Record<number, number>; visibleCount: number } {
  const rng = parseA1Range(rangeA1);
  if (!rng) return { rowHiddenMap: {}, visibleCount: 0 };
  const cells = sheetData.cellData ?? {};
  const targetHex = normalizeColorHex(targetColor);
  const dataStart = resolveDataStartRowForRange(
    cells,
    rng,
    colIndex,
    mode,
    targetHex,
    options?.stylesMap,
    options?.hasHeader
  );

  const rowHiddenMap: Record<number, number> = {};
  let visibleCount = 0;
  for (let r = dataStart; r <= rng.endRow; r++) {
    const cellHex = resolveCellColorHex(cells[r]?.[colIndex], mode, options?.stylesMap);
    const keep = Boolean(targetHex && cellHex === targetHex);
    rowHiddenMap[r] = keep ? 0 : 1;
    if (keep) visibleCount++;
  }
  return { rowHiddenMap, visibleCount };
}

function formatSheetQualifier(sheetNameOrId: string): string {
  if (!sheetNameOrId) return '';
  return /[^A-Za-z0-9_\u4e00-\u9fa5]/.test(sheetNameOrId)
    ? `'${sheetNameOrId.replace(/'/g, "''")}'!`
    : `${sheetNameOrId}!`;
}

/**
 * Resolves Excel Structured Table references (`TableName[Column]`, `TableName[@Column]`,
 * `TableName[#Headers]`, `TableName[#Totals]`, `TableName[#All]`, `TableName[#Data]`,
 * and `TableName[[#Totals],[Column]]`) into concrete sheet-qualified A1 ranges!
 */
export function resolveStructuredTableFormula(
  formula: string,
  tables: ISheetStructuredTable[],
  currentRow = 1,
  workbookData?: Partial<IWorkbookData>
): string {
  if (!formula || !Array.isArray(tables) || tables.length === 0) return formula;

  let resolved = formula;
  for (const tbl of tables) {
    if (!tbl?.name) continue;
    const rng = parseA1Range(tbl.range);
    if (!rng) continue;

    const sheetTitle =
      workbookData?.sheets?.[tbl.sheetId]?.name || tbl.sheetId;
    const prefix = formatSheetQualifier(sheetTitle);
    const headerRow = rng.startRow;
    const totalsRow = rng.endRow;
    const dataStartRow = tbl.hasHeader ? Math.min(rng.endRow, rng.startRow + 1) : rng.startRow;
    const dataEndRow = tbl.hasTotalsRow
      ? Math.max(dataStartRow, rng.endRow - 1)
      : rng.endRow;

    const findColIdx = (colName: string): number => {
      const trimmed = colName.trim();
      const idx = tbl.columns.findIndex(
        (c) => c.trim().toLowerCase() === trimmed.toLowerCase()
      );
      return idx >= 0 ? rng.startColumn + idx : -1;
    };

    const escapedTbl = tbl.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

    // 1. Nested specifier + column: `TableName[[#Headers],[Revenue]]` / `TableName[[#Totals],[Revenue]]` / `TableName[[#This Row],[Revenue]]`
    const nestedRegex = new RegExp(
      `\\b${escapedTbl}\\[\\s*\\[\\s*(#[A-Za-z ]+)\\s*\\]\\s*,\\s*\\[\\s*([^\\]]+)\\s*\\]\\s*\\]`,
      'gi'
    );
    resolved = resolved.replace(nestedRegex, (full, specRaw: string, colRaw: string) => {
      const cIdx = findColIdx(colRaw);
      if (cIdx < 0) return full;
      const spec = specRaw.trim().toLowerCase();
      if (spec === '#headers') {
        return `${prefix}${cellCoordsToA1(headerRow, cIdx)}`;
      }
      if (spec === '#totals') {
        return `${prefix}${cellCoordsToA1(totalsRow, cIdx)}`;
      }
      if (spec === '#this row') {
        const effRow = Math.min(dataEndRow, Math.max(dataStartRow, currentRow));
        return `${prefix}${cellCoordsToA1(effRow, cIdx)}`;
      }
      if (spec === '#all') {
        return `${prefix}${cellCoordsToA1(rng.startRow, cIdx)}:${cellCoordsToA1(rng.endRow, cIdx)}`;
      }
      return `${prefix}${cellCoordsToA1(dataStartRow, cIdx)}:${cellCoordsToA1(dataEndRow, cIdx)}`;
    });

    // 2. Single bracket specifier or column: `TableName[#All]`, `TableName[#Headers]`, `TableName[#Totals]`, `TableName[@Column]`, `TableName[Column]`
    const singleBracketRegex = new RegExp(`\\b${escapedTbl}\\[([^\\[\\]]+)\\]`, 'gi');
    resolved = resolved.replace(singleBracketRegex, (full, innerRaw: string) => {
      const inner = innerRaw.trim();
      const lower = inner.toLowerCase();

      if (lower === '#all') {
        return `${prefix}${cellCoordsToA1(rng.startRow, rng.startColumn)}:${cellCoordsToA1(rng.endRow, rng.endColumn)}`;
      }
      if (lower === '#headers') {
        return `${prefix}${cellCoordsToA1(headerRow, rng.startColumn)}:${cellCoordsToA1(headerRow, rng.endColumn)}`;
      }
      if (lower === '#totals') {
        return `${prefix}${cellCoordsToA1(totalsRow, rng.startColumn)}:${cellCoordsToA1(totalsRow, rng.endColumn)}`;
      }
      if (lower === '#data') {
        return `${prefix}${cellCoordsToA1(dataStartRow, rng.startColumn)}:${cellCoordsToA1(dataEndRow, rng.endColumn)}`;
      }
      if (inner.startsWith('@')) {
        const colName = inner.slice(1).trim();
        const cIdx = findColIdx(colName);
        if (cIdx < 0) return full;
        const effRow = Math.min(dataEndRow, Math.max(dataStartRow, currentRow));
        return `${prefix}${cellCoordsToA1(effRow, cIdx)}`;
      }

      const cIdx = findColIdx(inner);
      if (cIdx < 0) return full;
      return `${prefix}${cellCoordsToA1(dataStartRow, cIdx)}:${cellCoordsToA1(dataEndRow, cIdx)}`;
    });
  }

  return resolved;
}

const GLOBAL_STRUCTURED_TABLES = new Map<string, ISheetStructuredTable>();

export function registerStructuredTable(
  table: ISheetStructuredTable,
  registry?: ISheetStructuredTable[]
): ISheetStructuredTable[] {
  const cloned = Tools.deepClone(table);
  GLOBAL_STRUCTURED_TABLES.set(cloned.id || cloned.name, cloned);
  if (registry) {
    const idx = registry.findIndex(
      (t) => t.id === cloned.id || t.name.toLowerCase() === cloned.name.toLowerCase()
    );
    if (idx >= 0) registry[idx] = cloned;
    else registry.push(cloned);
    return registry;
  }
  return Array.from(GLOBAL_STRUCTURED_TABLES.values());
}

export function getStructuredTables(
  sheetId?: string,
  registry?: ISheetStructuredTable[]
): ISheetStructuredTable[] {
  const all = registry ? [...registry] : Array.from(GLOBAL_STRUCTURED_TABLES.values());
  return sheetId ? all.filter((t) => t.sheetId === sheetId) : all;
}

export function sortRangeByColor(
  target:
    | Partial<IWorksheetData>
    | {
        sortRangeByColor: (
          sheetId: string,
          range: string,
          colIndex: number,
          mode: 'bg' | 'fg',
          targetColor: string
        ) => boolean;
      },
  sheetIdOrRange: string,
  rangeOrColIndex: string | number,
  colIndexOrMode: number | 'bg' | 'fg',
  modeOrColor: 'bg' | 'fg' | string,
  maybeColor?: string
): Partial<IWorksheetData> | boolean {
  if (
    target &&
    typeof (target as { sortRangeByColor?: unknown }).sortRangeByColor === 'function' &&
    typeof rangeOrColIndex === 'string' &&
    typeof colIndexOrMode === 'number' &&
    maybeColor !== undefined
  ) {
    return (
      target as {
        sortRangeByColor: (
          sid: string,
          rng: string,
          col: number,
          m: 'bg' | 'fg',
          clr: string
        ) => boolean;
      }
    ).sortRangeByColor(
      sheetIdOrRange,
      rangeOrColIndex,
      colIndexOrMode,
      modeOrColor as 'bg' | 'fg',
      maybeColor
    );
  }
  const { nextSheet } = buildSortedWorksheetByColor(
    target as Partial<IWorksheetData>,
    sheetIdOrRange,
    rangeOrColIndex as number,
    colIndexOrMode as 'bg' | 'fg',
    modeOrColor as string
  );
  return nextSheet;
}

export function filterRowsByColor(
  target:
    | Partial<IWorksheetData>
    | {
        filterRowsByColor: (
          sheetId: string,
          range: string,
          colIndex: number,
          mode: 'bg' | 'fg',
          targetColor: string
        ) => boolean;
      },
  sheetIdOrRange: string,
  rangeOrColIndex: string | number,
  colIndexOrMode: number | 'bg' | 'fg',
  modeOrColor: 'bg' | 'fg' | string,
  maybeColor?: string
): Partial<IWorksheetData> | boolean {
  if (
    target &&
    typeof (target as { filterRowsByColor?: unknown }).filterRowsByColor === 'function' &&
    typeof rangeOrColIndex === 'string' &&
    typeof colIndexOrMode === 'number' &&
    maybeColor !== undefined
  ) {
    return (
      target as {
        filterRowsByColor: (
          sid: string,
          rng: string,
          col: number,
          m: 'bg' | 'fg',
          clr: string
        ) => boolean;
      }
    ).filterRowsByColor(
      sheetIdOrRange,
      rangeOrColIndex,
      colIndexOrMode,
      modeOrColor as 'bg' | 'fg',
      maybeColor
    );
  }
  const sheet = Tools.deepClone(target as Partial<IWorksheetData>);
  const { rowHiddenMap } = computeColorFilteredRowHiddenMap(
    sheet,
    sheetIdOrRange,
    rangeOrColIndex as number,
    colIndexOrMode as 'bg' | 'fg',
    modeOrColor as string
  );
  sheet.rowData = sheet.rowData ?? {};
  for (const [rk, hdVal] of Object.entries(rowHiddenMap)) {
    const r = Number(rk);
    sheet.rowData[r] = { ...(sheet.rowData[r] ?? {}), hd: hdVal ? 1 : 0 };
  }
  return sheet;
}
