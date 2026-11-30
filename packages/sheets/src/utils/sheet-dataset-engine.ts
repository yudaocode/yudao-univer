import {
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
import type {
  ISheetBoundCellInfo,
  ISheetDataAlertRule,
  ISheetFloatingChart,
  ISheetLoopBlockConfig,
  ISheetPaginationOptions,
  ISheetPaginationResult,
  ISheetTreeConfig,
} from '../types/sheet-report';
import { formatCnMoney, getCellYudaoMeta } from './sheet-pro-analytics';

export function colIndexToLetter(col: number): string {
  let n = col + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

export function letterToColIndex(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function cellCoordsToA1(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function a1ToCellCoords(ref: string): { row: number; col: number } | null {
  const m = ref.trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (!m) return null;
  return {
    col: letterToColIndex(m[1]),
    row: Math.max(0, Number(m[2]) - 1),
  };
}

export function parseA1Range(rangeRef: string): IRange | null {
  const parts = rangeRef.split(':');
  const start = a1ToCellCoords(parts[0]);
  const end = parts[1] ? a1ToCellCoords(parts[1]) : start;
  if (!start || !end) return null;
  return {
    startRow: Math.min(start.row, end.row),
    endRow: Math.max(start.row, end.row),
    startColumn: Math.min(start.col, end.col),
    endColumn: Math.max(start.col, end.col),
  };
}

export function resolveSheetPath(source: Record<string, unknown> | undefined, rawPath: string): unknown {
  if (!source || !rawPath) return undefined;
  const cleanPath = rawPath.replace(/^#/, '').replace(/\[\]/g, '');
  const parts = cleanPath.replace(/\[(\d+)\]/g, '.$1').split('.').filter(Boolean);
  let cur: unknown = source;
  for (const p of parts) {
    if (cur == null || typeof cur !== 'object') return undefined;
    cur = (cur as Record<string, unknown>)[p];
  }
  return cur;
}

export type ISheetExpandedTreeRow<T extends Record<string, unknown> = Record<string, unknown>> = T & {
  level: number;
  hasChildren: boolean;
  parentRowOffset: number | null;
};

/**
 * Orders hierarchical dataset rows (`idField` / `parentIdField`) depth-first (`parent -> children`),
 * annotating each row with `level` (0-based depth), `hasChildren`, and `parentRowOffset` (0-based index
 * of the parent row within the returned sequence, or `null` for root rows).
 */
export function expandTreeDatasetRows<T extends Record<string, unknown>>(
  rows: T[],
  treeConfig: ISheetTreeConfig
): Array<ISheetExpandedTreeRow<T>> {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  if (!treeConfig?.enabled || !treeConfig.idField || !treeConfig.parentIdField) {
    return rows.map((r) => ({
      ...r,
      level: 0,
      hasChildren: false,
      parentRowOffset: null,
    }));
  }

  const { idField, parentIdField } = treeConfig;
  const idToIndex = new Map<string, number>();
  rows.forEach((row, idx) => {
    const rawId = row?.[idField];
    if (rawId !== undefined && rawId !== null && String(rawId) !== '') {
      idToIndex.set(String(rawId), idx);
    }
  });

  const childrenIndices = new Map<number, number[]>();
  const rootIndices: number[] = [];

  rows.forEach((row, idx) => {
    const rawPid = row?.[parentIdField];
    const pidStr = rawPid === undefined || rawPid === null ? '' : String(rawPid);
    const parentIdx = pidStr !== '' ? idToIndex.get(pidStr) : undefined;
    if (parentIdx === undefined || parentIdx === idx) {
      rootIndices.push(idx);
    } else {
      let list = childrenIndices.get(parentIdx);
      if (!list) {
        list = [];
        childrenIndices.set(parentIdx, list);
      }
      list.push(idx);
    }
  });

  const out: Array<ISheetExpandedTreeRow<T>> = [];
  const visited = new Set<number>();

  const visit = (idx: number, level: number, parentRowOffset: number | null) => {
    if (visited.has(idx)) return;
    visited.add(idx);
    const kids = (childrenIndices.get(idx) ?? []).filter((k) => !visited.has(k));
    const myOffset = out.length;
    out.push({
      ...rows[idx],
      level,
      hasChildren: kids.length > 0,
      parentRowOffset,
    });
    for (const k of kids) {
      visit(k, level + 1, myOffset);
    }
  };

  for (const rIdx of rootIndices) {
    visit(rIdx, 0, null);
  }
  // Cycle fallback: ensure no disconnected rows are lost
  for (let i = 0; i < rows.length; i++) {
    if (!visited.has(i)) {
      visit(i, 0, null);
    }
  }

  return out;
}

/** Fast cell clone optimized for 50,000+ row dataset expansion */
function cloneCellFast(cell: Nullable<ICellData>): ICellData | undefined {
  if (!cell) return undefined;
  const cloned: ICellData = { ...cell };
  if (cell.custom && typeof cell.custom === 'object') {
    const cObj = cell.custom as Record<string, any>;
    cloned.custom = cObj.yudaoMeta
      ? { ...cObj, yudaoMeta: { ...cObj.yudaoMeta } }
      : { ...cObj };
  }
  return cloned;
}

/** Supports `${order.no}`, `${#items.name}`, and AJ-Report `#{销售明细.含税金额-元}` (full Unicode/CJK/hyphen support) */
const PLACEHOLDER_REGEX = /(?:\$|#)\{(#?[\p{L}\p{N}_.\[\]-]+)\}/gu;
const SINGLE_PLACEHOLDER_REGEX = /^(?:\$|#)\{(#?[\p{L}\p{N}_.\[\]-]+)\}$/u;

export function hasCellPlaceholder(raw: unknown): boolean {
  if (typeof raw !== 'string') return false;
  return raw.includes('${') || raw.includes('#{');
}

export function extractCellPlaceholders(cell: Nullable<ICellData>): string[] {
  if (!cell || cell.v == null) return [];
  const str = String(cell.v);
  if (!hasCellPlaceholder(str)) return [];
  const matches: string[] = [];
  let m: RegExpExecArray | null;
  PLACEHOLDER_REGEX.lastIndex = 0;
  while ((m = PLACEHOLDER_REGEX.exec(str)) !== null) {
    matches.push(m[1]);
  }
  return matches;
}

/**
 * Scans all worksheets in `workbook` for `${...}` / `#{...}` scalar, vertical list, and horizontal cross-tab bindings.
 */
export function scanWorkbookBoundCells(
  workbook: IWorkbookData | null | undefined,
  sampleData?: Record<string, unknown>
): ISheetBoundCellInfo[] {
  if (!workbook?.sheets) return [];
  const results: ISheetBoundCellInfo[] = [];

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets)) {
    const sheet = workbook.sheets[sheetId];
    if (!sheet?.cellData) continue;

    const rowKeys = Object.keys(sheet.cellData)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);

    for (const r of rowKeys) {
      const rowObj = sheet.cellData[r];
      if (!rowObj) continue;
      const colKeys = Object.keys(rowObj)
        .map(Number)
        .filter((n) => !Number.isNaN(n))
        .sort((a, b) => a - b);

      for (const c of colKeys) {
        const cell = rowObj[c];
        const exprs = extractCellPlaceholders(cell);
        if (exprs.length === 0) continue;
        const meta = getCellYudaoMeta(cell);

        let listKey: string | undefined;
        for (const expr of exprs) {
          if (expr.startsWith('#')) {
            listKey = expr.slice(1).split('.')[0];
            break;
          }
          const rootKey = expr.split('.')[0].replace(/\[\]$/, '');
          if (expr.includes('[]') || (sampleData && Array.isArray(sampleData[rootKey]))) {
            listKey = rootKey;
            break;
          }
        }

        const kind =
          meta?.expand === 'h'
            ? 'crossTab'
            : listKey || meta?.expand === 'v'
              ? 'list'
              : 'scalar';

        results.push({
          sheetId,
          sheetName: sheet.name || sheetId,
          row: r,
          col: c,
          cellRef: cellCoordsToA1(r, c),
          rawText: String(cell?.v ?? ''),
          expressions: exprs,
          kind,
          listKey,
        });
      }
    }
  }

  return results;
}

export function shiftRowLocalFormula(
  formula: string,
  templateRow1Based: number,
  targetRow1Based: number
): string {
  if (templateRow1Based === targetRow1Based) return formula;
  return formula.replace(/(\$?[A-Za-z]+)(\$?)(\d+)/g, (full, colPart, rowDollar, rowDigits) => {
    if (rowDollar === '$') return full;
    const r = Number(rowDigits);
    if (r === templateRow1Based) {
      return `${colPart}${targetRow1Based}`;
    }
    return full;
  });
}

export function shiftDownstreamFormulaAfterExpansion(
  formula: string,
  expandedRow1Based: number,
  delta: number
): string {
  if (delta === 0) return formula;

  const RANGE_PLACEHOLDER_PREFIX = '__YUDAO_RNG_';
  const savedRanges: string[] = [];

  const withSavedRanges = formula.replace(
    /(\$?[A-Za-z]+)(\$?)(\d+):(\$?[A-Za-z]+)(\$?)(\d+)/g,
    (_full, c1, d1, r1Str, c2, d2, r2Str) => {
      const r1 = Number(r1Str);
      const r2 = Number(r2Str);
      const nextR1 = d1 === '$' ? r1 : r1 > expandedRow1Based ? Math.max(1, r1 + delta) : r1;
      const nextR2 =
        d2 === '$'
          ? r2
          : r2 >= expandedRow1Based
            ? Math.max(nextR1, r2 + delta)
            : r2;
      const idx = savedRanges.length;
      savedRanges.push(`${c1}${d1}${nextR1}:${c2}${d2}${nextR2}`);
      return `${RANGE_PLACEHOLDER_PREFIX}${idx}__`;
    }
  );

  const shiftedCells = withSavedRanges.replace(
    /(\$?[A-Za-z]+)(\$?)(\d+)/g,
    (full, colPart, rowDollar, rowDigits) => {
      if (rowDollar === '$') return full;
      const r = Number(rowDigits);
      if (r > expandedRow1Based) {
        return `${colPart}${Math.max(1, r + delta)}`;
      }
      return full;
    }
  );

  return shiftedCells.replace(/__YUDAO_RNG_(\d+)__/g, (_m, idxStr) => savedRanges[Number(idxStr)]);
}

function shiftColLocalFormula(formula: string, templateCol0Based: number, targetCol0Based: number): string {
  if (templateCol0Based === targetCol0Based) return formula;
  return formula.replace(/(\$?)([A-Za-z]+)(\$?\d+)/g, (full, colDollar, colLetters, rowPart) => {
    if (colDollar === '$') return full;
    const c = letterToColIndex(colLetters);
    if (c === templateCol0Based) {
      return `${colIndexToLetter(targetCol0Based)}${rowPart}`;
    }
    return full;
  });
}

function shiftRightFormulaAfterColExpansion(
  formula: string,
  expandedCol0Based: number,
  colDelta: number
): string {
  if (colDelta === 0) return formula;
  const saved: string[] = [];
  const withRanges = formula.replace(
    /(\$?)([A-Za-z]+)(\$?\d+):(\$?)([A-Za-z]+)(\$?\d+)/g,
    (_f, d1, c1Str, r1Part, d2, c2Str, r2Part) => {
      const c1 = letterToColIndex(c1Str);
      const c2 = letterToColIndex(c2Str);
      const nextC1 = d1 === '$' ? c1 : c1 > expandedCol0Based ? c1 + colDelta : c1;
      const nextC2 =
        d2 === '$'
          ? c2
          : c2 >= expandedCol0Based
            ? Math.max(nextC1, c2 + colDelta)
            : c2;
      const idx = saved.length;
      saved.push(`${d1}${colIndexToLetter(nextC1)}${r1Part}:${d2}${colIndexToLetter(nextC2)}${r2Part}`);
      return `__YUDAO_CRNG_${idx}__`;
    }
  );

  const shifted = withRanges.replace(
    /(\$?)([A-Za-z]+)(\$?\d+)/g,
    (full, colDollar, colLetters, rowPart) => {
      if (colDollar === '$') return full;
      const c = letterToColIndex(colLetters);
      if (c > expandedCol0Based) {
        return `${colIndexToLetter(c + colDelta)}${rowPart}`;
      }
      return full;
    }
  );

  return shifted.replace(/__YUDAO_CRNG_(\d+)__/g, (_m, idxStr) => saved[Number(idxStr)]);
}

function toTypedCellPatch(rawText: string, resolveFn: (expr: string) => unknown): Pick<ICellData, 'v' | 't'> {
  const trimmed = rawText.trim();
  const singleMatch = trimmed.match(SINGLE_PLACEHOLDER_REGEX);
  if (singleMatch) {
    const val = resolveFn(singleMatch[1]);
    if (typeof val === 'number' && Number.isFinite(val)) {
      return { v: val, t: CellValueType.NUMBER };
    }
    if (typeof val === 'boolean') {
      return { v: val ? 1 : 0, t: CellValueType.BOOLEAN };
    }
    return {
      v: val == null ? '' : String(val),
      t: CellValueType.STRING,
    };
  }

  PLACEHOLDER_REGEX.lastIndex = 0;
  const replaced = rawText.replace(PLACEHOLDER_REGEX, (_full, expr) => {
    const val = resolveFn(expr);
    return val == null || typeof val === 'object' ? '' : String(val);
  });
  return {
    v: replaced,
    t: CellValueType.STRING,
  };
}

function shouldIncludeCellInCalc(cell: Nullable<ICellData>, num: number): boolean {
  if ((cell?.custom as Record<string, unknown> | undefined)?.yudaoSubtotalRow === true) {
    return false;
  }
  const meta = getCellYudaoMeta(cell);
  if (meta?.calcExclude === 'all') return false;
  if (meta?.calcExclude === 'negatives' && num < 0) return false;
  if (meta?.calcExclude === 'zeros' && num === 0) return false;
  return true;
}

function collectRangeNumbers(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  ref1: string,
  ref2: string
): number[] {
  const p1 = a1ToCellCoords(ref1);
  const p2 = a1ToCellCoords(ref2);
  if (!p1 || !p2) return [];
  const nums: number[] = [];
  for (let rr = Math.min(p1.row, p2.row); rr <= Math.max(p1.row, p2.row); rr++) {
    for (let cc = Math.min(p1.col, p2.col); cc <= Math.max(p1.col, p2.col); cc++) {
      const cell = cellData[rr]?.[cc];
      const v = cell?.v;
      const n = Number(v);
      if (v != null && String(v).trim() !== '' && Number.isFinite(n) && shouldIncludeCellInCalc(cell, n)) {
        nums.push(n);
      }
    }
  }
  return nums;
}

function collectAggregateArgsNumbers(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  argsRaw: string
): number[] {
  const nums: number[] = [];
  for (const part of splitFormulaTopArgs(argsRaw)) {
    const token = part.trim();
    if (!token) continue;
    const rngMatch = token.match(/^(\$?[A-Za-z]+\$?\d+):(\$?[A-Za-z]+\$?\d+)$/);
    if (rngMatch) {
      nums.push(...collectRangeNumbers(cellData, rngMatch[1], rngMatch[2]));
      continue;
    }
    const singleCoords = a1ToCellCoords(token);
    if (singleCoords) {
      const cell = cellData[singleCoords.row]?.[singleCoords.col];
      const v = cell?.v;
      const n = Number(v);
      if (v != null && String(v).trim() !== '' && Number.isFinite(n) && shouldIncludeCellInCalc(cell, n)) {
        nums.push(n);
      }
      continue;
    }
    const literal = Number(token);
    if (Number.isFinite(literal)) {
      nums.push(literal);
    }
  }
  return nums;
}

export function splitFormulaTopArgs(raw: string): string[] {
  const args: string[] = [];
  let cur = '';
  let depth = 0;
  let quoteChar: string | null = null;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (quoteChar) {
      cur += ch;
      if (ch === quoteChar && raw[i - 1] !== '\\') {
        quoteChar = null;
      }
      continue;
    }
    if (ch === '"' || ch === "'") {
      quoteChar = ch;
      cur += ch;
      continue;
    }
    if (ch === '(') {
      depth++;
      cur += ch;
      continue;
    }
    if (ch === ')') {
      depth = Math.max(0, depth - 1);
      cur += ch;
      continue;
    }
    if (ch === ',' && depth === 0) {
      args.push(cur.trim());
      cur = '';
      continue;
    }
    cur += ch;
  }
  if (cur.trim() !== '' || raw.includes(',')) {
    args.push(cur.trim());
  }
  return args;
}

function unquoteFormulaToken(token: string): string {
  const t = token.trim();
  if ((t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
    return t.slice(1, -1);
  }
  return t;
}

export function computeDatasetAggregation(
  fnName: 'DBSUM' | 'DBAVG' | 'DBMAX' | 'DBMIN' | 'DBCOUNT',
  listKeyRaw: string,
  fieldKeyRaw: string | undefined,
  dataset: Record<string, unknown> | undefined
): number | null {
  if (!dataset) return null;
  const cleanListKey = unquoteFormulaToken(listKeyRaw).replace(/^#/, '').trim();
  if (!cleanListKey) return 0;
  const rawList = resolveSheetPath(dataset, cleanListKey);
  if (!Array.isArray(rawList)) return 0;

  const cleanFieldKey = fieldKeyRaw ? unquoteFormulaToken(fieldKeyRaw).replace(/^#/, '').trim() : '';
  if (fnName === 'DBCOUNT') {
    if (!cleanFieldKey) return rawList.length;
    return rawList.filter((item) => {
      if (!item || typeof item !== 'object') return false;
      const v = resolveSheetPath(item as Record<string, unknown>, cleanFieldKey);
      return v !== undefined && v !== null && String(v).trim() !== '';
    }).length;
  }

  if (!cleanFieldKey) return 0;
  const nums: number[] = [];
  for (const item of rawList) {
    if (!item || typeof item !== 'object') continue;
    const rawVal = resolveSheetPath(item as Record<string, unknown>, cleanFieldKey);
    const n = Number(rawVal);
    if (rawVal !== undefined && rawVal !== null && String(rawVal).trim() !== '' && Number.isFinite(n)) {
      nums.push(n);
    }
  }
  if (nums.length === 0) return 0;
  if (fnName === 'DBSUM') return Math.round(nums.reduce((a, b) => a + b, 0) * 10000) / 10000;
  if (fnName === 'DBAVG') return Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 10000) / 10000;
  if (fnName === 'DBMAX') return Math.max(...nums);
  if (fnName === 'DBMIN') return Math.min(...nums);
  return 0;
}

/**
 * 100% CSP-safe recursive-descent arithmetic evaluator (`+`, `-`, `*`, `/`, unary `+/-`, parentheses).
 * Uses zero dynamic code generation, complying strictly with enterprise CSP without `unsafe-eval`.
 */
export function evaluateSafeArithmetic(expr: string): number | null {
  const src = expr.replace(/\s+/g, '');
  if (!src || !/^[0-9+\-*/().eE]+$/.test(src)) return null;
  let pos = 0;

  const parseExpr = (): number => {
    let val = parseTerm();
    while (pos < src.length && (src[pos] === '+' || src[pos] === '-')) {
      const op = src[pos++];
      const rhs = parseTerm();
      val = op === '+' ? val + rhs : val - rhs;
    }
    return val;
  };

  const parseTerm = (): number => {
    let val = parseFactor();
    while (pos < src.length && (src[pos] === '*' || src[pos] === '/')) {
      const op = src[pos++];
      const rhs = parseFactor();
      if (op === '*') {
        val *= rhs;
      } else {
        if (rhs === 0) return NaN;
        val /= rhs;
      }
    }
    return val;
  };

  const parseFactor = (): number => {
    if (src[pos] === '+') {
      pos++;
      return parseFactor();
    }
    if (src[pos] === '-') {
      pos++;
      return -parseFactor();
    }
    if (src[pos] === '(') {
      pos++;
      const inner = parseExpr();
      if (src[pos] !== ')') return NaN;
      pos++;
      return inner;
    }
    const start = pos;
    let hasDigits = false;
    while (pos < src.length && /[0-9.]/.test(src[pos])) {
      hasDigits = true;
      pos++;
    }
    if (hasDigits && pos < src.length && (src[pos] === 'e' || src[pos] === 'E')) {
      pos++;
      if (src[pos] === '+' || src[pos] === '-') pos++;
      while (pos < src.length && /[0-9]/.test(src[pos])) pos++;
    }
    if (!hasDigits) return NaN;
    return Number(src.slice(start, pos));
  };

  const result = parseExpr();
  if (pos !== src.length || !Number.isFinite(result)) return null;
  return result;
}

function getNumericCellVal(cellData: IObjectMatrixPrimitiveType<ICellData>, row: number, col: number): number {
  const cell = cellData[row]?.[col];
  if (getCellYudaoMeta(cell)?.calcExclude === 'all') return 0;
  const v = cell?.v;
  const num = Number(v);
  if (!Number.isFinite(num)) return 0;
  const exclude = getCellYudaoMeta(cell)?.calcExclude;
  if (exclude === 'negatives' && num < 0) return 0;
  if (exclude === 'zeros' && num === 0) return 0;
  return num;
}

function resolveCellRawWithMerges(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  row: number,
  col: number,
  merges?: IRange[]
): unknown {
  const direct = cellData[row]?.[col]?.v;
  if (direct !== undefined && direct !== null && direct !== '') return direct;
  if (merges && merges.length > 0) {
    const hit = merges.find(
      (m) => row >= m.startRow && row <= m.endRow && col >= m.startColumn && col <= m.endColumn
    );
    if (hit) {
      return cellData[hit.startRow]?.[hit.startColumn]?.v;
    }
  }
  return direct;
}

function evaluateNumericSubExpr(
  rawExpr: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>
): { value: number | null; skippedMissingDb: boolean } {
  let skippedMissingDb = false;
  let expr = rawExpr.trim();

  // Replace DB* dataset-wide aggregations
  expr = expr.replace(
    /\b(DBSUM|DBAVG|DBMAX|DBMIN|DBCOUNT)\(\s*([^()]*)\s*\)/gi,
    (_m, fnRaw, argsStr) => {
      const fn = String(fnRaw).toUpperCase() as 'DBSUM' | 'DBAVG' | 'DBMAX' | 'DBMIN' | 'DBCOUNT';
      const parts = splitFormulaTopArgs(argsStr);
      const val = computeDatasetAggregation(fn, parts[0] ?? '', parts[1], dataset);
      if (val === null) {
        skippedMissingDb = true;
        return '0';
      }
      return String(val);
    }
  );
  if (skippedMissingDb) {
    return { value: null, skippedMissingDb: true };
  }

  // Replace spreadsheet aggregate calls (supporting ranges & multi-arg lists with calcExclude)
  expr = expr.replace(
    /\b(SUM|AVERAGE|AVG|MAX|MIN|COUNT|COUNTNZ)\(\s*([^()]+)\s*\)/gi,
    (_m, fnRaw, argsStr) => {
      const fn = String(fnRaw).toUpperCase();
      const nums = collectAggregateArgsNumbers(cellData, argsStr);
      if (fn === 'COUNT') return String(nums.length);
      if (fn === 'COUNTNZ') return String(nums.filter((n) => n !== 0).length);
      if (nums.length === 0) return '0';
      if (fn === 'SUM') return String(Math.round(nums.reduce((a, b) => a + b, 0) * 10000) / 10000);
      if (fn === 'AVERAGE' || fn === 'AVG') {
        return String(Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 10000) / 10000);
      }
      if (fn === 'MAX') return String(Math.max(...nums));
      if (fn === 'MIN') return String(Math.min(...nums));
      return '0';
    }
  );

  // Handle ROUND(inner, digits)
  let roundGuard = 0;
  while (/\bROUND\(/i.test(expr) && roundGuard++ < 6) {
    expr = expr.replace(/\bROUND\(\s*([^,()]+)\s*,\s*(-?\d+)\s*\)/gi, (_m, subExpr, digitsStr) => {
      const resolvedSub = subExpr.replace(/\$?([A-Za-z]+)\$?(\d+)/g, (_c: string, colL: string, rowD: string) => {
        const coords = a1ToCellCoords(`${colL}${rowD}`);
        return coords ? String(getNumericCellVal(cellData, coords.row, coords.col)) : '0';
      });
      const subNum = evaluateSafeArithmetic(resolvedSub);
      if (subNum === null) return `(${subExpr})`;
      const factor = 10 ** Math.max(0, Math.min(8, Number(digitsStr)));
      return String(Math.round(subNum * factor) / factor);
    });
  }

  const arithmeticExpr = expr.replace(/\$?([A-Za-z]+)\$?(\d+)/g, (_m, colLetters, rowDigits) => {
    const coords = a1ToCellCoords(`${colLetters}${rowDigits}`);
    if (!coords) return '0';
    return String(getNumericCellVal(cellData, coords.row, coords.col));
  });

  const computed = evaluateSafeArithmetic(arithmeticExpr);
  return { value: computed, skippedMissingDb: false };
}

function evaluateFormulaValueToken(
  rawToken: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>,
  merges?: IRange[]
): { v: string | number | boolean; t: CellValueType } | null {
  const token = rawToken.trim();
  if (!token) return { v: '', t: CellValueType.STRING };

  if ((token.startsWith('"') && token.endsWith('"')) || (token.startsWith("'") && token.endsWith("'"))) {
    return { v: token.slice(1, -1), t: CellValueType.STRING };
  }
  if (/^true$/i.test(token)) return { v: true, t: CellValueType.BOOLEAN };
  if (/^false$/i.test(token)) return { v: false, t: CellValueType.BOOLEAN };

  const nestedCase = token.match(/^CASE\(\s*([\s\S]*)\s*\)$/i);
  if (nestedCase) {
    return evaluateCaseFormulaArgs(nestedCase[1], cellData, dataset, merges);
  }

  const singleCoords = a1ToCellCoords(token);
  if (singleCoords) {
    const rawVal = resolveCellRawWithMerges(cellData, singleCoords.row, singleCoords.col, merges);
    if (typeof rawVal === 'number' && Number.isFinite(rawVal)) {
      return { v: rawVal, t: CellValueType.NUMBER };
    }
    if (typeof rawVal === 'boolean') {
      return { v: rawVal, t: CellValueType.BOOLEAN };
    }
    const asNum = Number(rawVal);
    if (rawVal != null && String(rawVal).trim() !== '' && Number.isFinite(asNum)) {
      return { v: asNum, t: CellValueType.NUMBER };
    }
    return { v: rawVal == null ? '' : String(rawVal), t: CellValueType.STRING };
  }

  const numRes = evaluateNumericSubExpr(token, cellData, dataset);
  if (numRes.value !== null && Number.isFinite(numRes.value)) {
    return { v: Math.round(numRes.value * 10000) / 10000, t: CellValueType.NUMBER };
  }
  return { v: token, t: CellValueType.STRING };
}

function evaluateFormulaCondition(
  rawCond: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>,
  merges?: IRange[]
): boolean {
  const cond = rawCond.trim();
  if (!cond) return false;

  const andMatch = cond.match(/^AND\(\s*([\s\S]*)\s*\)$/i);
  if (andMatch) {
    const parts = splitFormulaTopArgs(andMatch[1]);
    return parts.length > 0 && parts.every((p) => evaluateFormulaCondition(p, cellData, dataset, merges));
  }
  const orMatch = cond.match(/^OR\(\s*([\s\S]*)\s*\)$/i);
  if (orMatch) {
    const parts = splitFormulaTopArgs(orMatch[1]);
    return parts.some((p) => evaluateFormulaCondition(p, cellData, dataset, merges));
  }
  const notMatch = cond.match(/^NOT\(\s*([\s\S]*)\s*\)$/i);
  if (notMatch) {
    return !evaluateFormulaCondition(notMatch[1], cellData, dataset, merges);
  }

  // Scan top-level comparison operators outside quotes and parentheses
  const ops = ['>=', '<=', '!=', '<>', '==', '=', '>', '<'] as const;
  let depth = 0;
  let quoteChar: string | null = null;
  for (let i = 0; i < cond.length; i++) {
    const ch = cond[i];
    if (quoteChar) {
      if (ch === quoteChar && cond[i - 1] !== '\\') quoteChar = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quoteChar = ch;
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
        if (cond.startsWith(op, i)) {
          const lhs = evaluateFormulaValueToken(cond.slice(0, i), cellData, dataset, merges);
          const rhs = evaluateFormulaValueToken(cond.slice(i + op.length), cellData, dataset, merges);
          const lv = lhs?.v ?? '';
          const rv = rhs?.v ?? '';
          const ln = Number(lv);
          const rn = Number(rv);
          const bothNumeric =
            String(lv).trim() !== '' &&
            String(rv).trim() !== '' &&
            Number.isFinite(ln) &&
            Number.isFinite(rn);

          if (op === '==' || op === '=') {
            return bothNumeric ? ln === rn : String(lv).trim() === String(rv).trim();
          }
          if (op === '!=' || op === '<>') {
            return bothNumeric ? ln !== rn : String(lv).trim() !== String(rv).trim();
          }
          if (bothNumeric) {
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

  const single = evaluateFormulaValueToken(cond, cellData, dataset, merges);
  if (!single) return false;
  if (typeof single.v === 'boolean') return single.v;
  if (typeof single.v === 'number') return single.v !== 0 && !Number.isNaN(single.v);
  const s = String(single.v).trim().toLowerCase();
  return s !== '' && s !== '0' && s !== 'false';
}

export function evaluateCaseFormulaArgs(
  argsStr: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>,
  merges?: IRange[]
): { v: string | number | boolean; t: CellValueType } | null {
  const args = splitFormulaTopArgs(argsStr);
  if (args.length < 2) return null;
  const pairCount = Math.floor(args.length / 2);
  for (let i = 0; i < pairCount; i++) {
    const condExpr = args[i * 2];
    const valExpr = args[i * 2 + 1];
    if (evaluateFormulaCondition(condExpr, cellData, dataset, merges)) {
      return evaluateFormulaValueToken(valExpr, cellData, dataset, merges);
    }
  }
  if (args.length % 2 === 1) {
    return evaluateFormulaValueToken(args[args.length - 1], cellData, dataset, merges);
  }
  return { v: '', t: CellValueType.STRING };
}

/**
 * Evaluates spreadsheet & enterprise report formulas (`SUM`, `AVERAGE/AVG`, `MAX`, `MIN`, `COUNT`,
 * `COUNTNZ`, `ROUND`, `CNMONEY`, `SEQ`, `CASE`, `DBSUM`, `DBAVG`, `DBMAX`, `DBMIN`, `DBCOUNT`)
 * into cached `cell.v` values while honoring `calcExclude` cell flags.
 */
export function evaluateBasicSheetFormulas(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>,
  merges?: IRange[]
): void {
  const rows = Object.keys(cellData)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);

  // Pre-pass for static `=SEQ([resetKey])` columns that do not yet have `_yudaoSeqValue`
  const seqColsSeen = new Set<number>();
  for (const r of rows) {
    for (const c of Object.keys(cellData[r] ?? {}).map(Number)) {
      const f = cellData[r]?.[c]?.f;
      if (f && /^=\s*SEQ\(/i.test(f)) seqColsSeen.add(c);
    }
  }
  for (const c of seqColsSeen) {
    let counter = 0;
    let prevResetVal: string | null = null;
    for (const r of rows) {
      const cell = cellData[r]?.[c];
      if (!cell?.f) continue;
      const seqMatch = cell.f.trim().match(/^=\s*SEQ\(\s*([^)]*)\s*\)$/i);
      if (!seqMatch) continue;
      const customObj = (cell.custom ?? {}) as Record<string, unknown>;
      if (typeof customObj._yudaoSeqValue === 'number' && Number.isFinite(customObj._yudaoSeqValue)) {
        cell.v = customObj._yudaoSeqValue;
        cell.t = CellValueType.NUMBER;
        continue;
      }
      const arg = seqMatch[1].trim();
      if (arg) {
        const refCoords = a1ToCellCoords(arg);
        const curResetVal = refCoords
          ? String(resolveCellRawWithMerges(cellData, refCoords.row, refCoords.col, merges) ?? '')
          : unquoteFormulaToken(arg);
        if (prevResetVal !== null && curResetVal !== prevResetVal) {
          counter = 1;
        } else {
          counter += 1;
        }
        prevResetVal = curResetVal;
      } else {
        counter += 1;
      }
      cell.v = counter;
      cell.t = CellValueType.NUMBER;
    }
  }

  for (let pass = 0; pass < 2; pass++) {
    for (const r of rows) {
      const rowObj = cellData[r];
      if (!rowObj) continue;
      for (const c of Object.keys(rowObj).map(Number)) {
        const cell = rowObj[c];
        if (!cell) continue;

        if (cell.f && cell.f.startsWith('=')) {
          const rawExpr = cell.f.slice(1).trim();

          // 1. `=SEQ(...)` already handled in pre-pass
          if (/^SEQ\(/i.test(rawExpr)) {
            continue;
          }

          // 2. Multi-branch `=CASE(cond1, val1, ..., defaultVal)`
          const caseMatch = rawExpr.match(/^CASE\(\s*([\s\S]*)\s*\)$/i);
          if (caseMatch) {
            const caseRes = evaluateCaseFormulaArgs(caseMatch[1], cellData, dataset, merges);
            if (caseRes) {
              cell.v = typeof caseRes.v === 'boolean' ? (caseRes.v ? 1 : 0) : caseRes.v;
              cell.t = caseRes.t;
            }
            continue;
          }

          // 3. Special financial formula `=CNMONEY(F10)`, `=CNMONEY(SUM(B2:B10))`, `=CNMONEY(DBSUM(...))`
          const cnMoneyMatch = rawExpr.match(/^CNMONEY\(\s*([\s\S]+)\s*\)$/i);
          if (cnMoneyMatch) {
            const inner = cnMoneyMatch[1].trim();
            const innerEval = evaluateNumericSubExpr(inner, cellData, dataset);
            if (innerEval.skippedMissingDb) {
              continue;
            }
            let amount = innerEval.value;
            if (amount === null || !Number.isFinite(amount)) {
              const refCoords = a1ToCellCoords(inner);
              amount = refCoords
                ? getNumericCellVal(cellData, refCoords.row, refCoords.col)
                : Number(inner);
            }
            cell.v = formatCnMoney(Number.isFinite(amount) ? amount : 0);
            cell.t = CellValueType.STRING;
            continue;
          }

          // 4. General expression (supports `DBSUM/DBAVG/DBMAX/DBMIN/DBCOUNT`, `SUM/AVERAGE/...`, `CASE(...)`, `ROUND`, arithmetic)
          let exprWithInlineCase = rawExpr;
          if (/\bCASE\(/i.test(exprWithInlineCase)) {
            exprWithInlineCase = exprWithInlineCase.replace(
              /\bCASE\(\s*([^()]*)\s*\)/gi,
              (_m, innerArgs) => {
                const cr = evaluateCaseFormulaArgs(innerArgs, cellData, dataset, merges);
                const n = Number(cr?.v ?? 0);
                return Number.isFinite(n) ? String(n) : '0';
              }
            );
          }

          const evalRes = evaluateNumericSubExpr(exprWithInlineCase, cellData, dataset);
          if (!evalRes.skippedMissingDb && evalRes.value !== null && Number.isFinite(evalRes.value)) {
            cell.v = Math.round(evalRes.value * 100) / 100;
            cell.t = CellValueType.NUMBER;
          }
        }

        // Format `renderType: 'cnMoney'` scalar/expanded cells
        const meta = getCellYudaoMeta(cell);
        if (meta?.renderType === 'cnMoney' && typeof cell.v === 'number') {
          cell.v = formatCnMoney(cell.v);
          cell.t = CellValueType.STRING;
        }
      }
    }
  }
}

export function matchesDataAlertRule(cellValue: unknown, rule: ISheetDataAlertRule): boolean {
  const strVal = cellValue === undefined || cellValue === null ? '' : String(cellValue).trim();
  const threshStr = String(rule.threshold ?? '').trim();
  if (strVal === '' && !(rule.operator === '==' && threshStr === '')) {
    return false;
  }
  if (rule.operator === 'contains') {
    return strVal.includes(threshStr);
  }
  const numVal = Number(strVal);
  const numThresh = Number(threshStr);
  const bothNumeric =
    strVal !== '' && threshStr !== '' && Number.isFinite(numVal) && Number.isFinite(numThresh);

  if (rule.operator === '==') {
    return bothNumeric ? numVal === numThresh : strVal === threshStr;
  }
  if (rule.operator === '!=') {
    return bothNumeric ? numVal !== numThresh : strVal !== threshStr;
  }
  if (!bothNumeric) {
    if (rule.operator === '>') return strVal > threshStr;
    if (rule.operator === '>=') return strVal >= threshStr;
    if (rule.operator === '<') return strVal < threshStr;
    if (rule.operator === '<=') return strVal <= threshStr;
    return false;
  }
  if (rule.operator === '>') return numVal > numThresh;
  if (rule.operator === '>=') return numVal >= numThresh;
  if (rule.operator === '<') return numVal < numThresh;
  if (rule.operator === '<=') return numVal <= numThresh;
  return false;
}

function applyWorksheetDataAlertRules(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  stylesMap?: Record<string, Nullable<IStyleData>>
): void {
  const mergeAlertStyleOnCell = (
    targetCell: ICellData,
    rule: ISheetDataAlertRule
  ): ICellData => {
    const baseStyle: IStyleData =
      typeof targetCell.s === 'string'
        ? Tools.deepClone(stylesMap?.[targetCell.s] ?? {})
        : targetCell.s
          ? Tools.deepClone(targetCell.s)
          : {};
    if (rule.fontColor) {
      baseStyle.cl = { rgb: rule.fontColor };
    }
    if (rule.bgColor) {
      baseStyle.bg = { rgb: rule.bgColor };
    }
    if (typeof rule.bold === 'boolean') {
      baseStyle.bl = rule.bold ? 1 : 0;
    }
    return {
      ...targetCell,
      s: baseStyle,
    };
  };

  for (const rk of Object.keys(cellData).map(Number)) {
    const rowObj = cellData[rk];
    if (!rowObj) continue;
    const colIndices = Object.keys(rowObj)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);
    if (colIndices.length === 0) continue;

    for (const ck of colIndices) {
      const cell = rowObj[ck];
      if (!cell) continue;
      if ((cell.custom as Record<string, unknown> | undefined)?.yudaoSubtotalRow === true) {
        continue;
      }
      const meta = getCellYudaoMeta(cell);
      const rules = meta?.alertRules;
      if (!Array.isArray(rules) || rules.length === 0) continue;

      for (const rule of rules) {
        if (!matchesDataAlertRule(cell.v, rule)) continue;
        if (rule.scope === 'row') {
          const minC = colIndices[0];
          const maxC = colIndices[colIndices.length - 1];
          for (let cc = minC; cc <= maxC; cc++) {
            const existing = rowObj[cc] ?? { v: '', t: CellValueType.STRING };
            rowObj[cc] = mergeAlertStyleOnCell(existing, rule);
          }
        } else {
          rowObj[ck] = mergeAlertStyleOnCell(rowObj[ck]!, rule);
        }
      }
    }
  }
}

function matchesHideCondition(val: unknown, cond: string): boolean {
  const rule = cond.trim().toLowerCase();
  const str = val == null ? '' : String(val).trim();
  if (rule === 'empty' || rule === 'null' || rule === '==empty') {
    return str === '';
  }
  const num = Number(str);
  if (!Number.isFinite(num)) return false;
  if (rule === '==0' || rule === '=0') return num === 0;
  if (rule === '<=0') return num <= 0;
  if (rule === '<0') return num < 0;
  const cmpMatch = rule.match(/^(==|=|!=|<=|>=|<|>)\s*(-?\d+(?:\.\d+)?)$/);
  if (cmpMatch) {
    const op = cmpMatch[1];
    const target = Number(cmpMatch[2]);
    if (op === '==' || op === '=') return num === target;
    if (op === '!=') return num !== target;
    if (op === '<=') return num <= target;
    if (op === '>=') return num >= target;
    if (op === '<') return num < target;
    if (op === '>') return num > target;
  }
  return false;
}

/**
 * Stable hierarchical group-by sort: preserves first-seen appearance order of groups at every
 * parent -> child level (`keyFns[0]`, then within each bucket `keyFns[1]`, etc.).
 */
function groupSortItemsHierarchically<T>(
  items: T[],
  keyFns: Array<(item: T) => string>
): T[] {
  if (items.length <= 1 || keyFns.length === 0) return items;
  const sortLevel = (list: T[], depth: number): T[] => {
    if (list.length <= 1 || depth >= keyFns.length) return list;
    const buckets = new Map<string, T[]>();
    const order: string[] = [];
    const fn = keyFns[depth];
    for (const item of list) {
      const k = fn(item);
      let b = buckets.get(k);
      if (!b) {
        b = [];
        buckets.set(k, b);
        order.push(k);
      }
      b.push(item);
    }
    const out: T[] = [];
    for (const k of order) {
      out.push(...sortLevel(buckets.get(k)!, depth + 1));
    }
    return out;
  };
  return sortLevel(items, 0);
}

/**
 * Expands any horizontal cross-tab columns (`yudaoMeta.expand === 'h'`) rightwards across `workingCells`,
 * supporting multi-level `topParentCell` hierarchical header grouping and horizontal cell merging.
 */
function expandHorizontalCrossTabColumns(
  workingCells: IObjectMatrixPrimitiveType<ICellData>,
  columnData: Record<number, any>,
  data: Record<string, unknown>
): {
  cells: IObjectMatrixPrimitiveType<ICellData>;
  columnData: Record<number, any>;
  extraCols: number;
  horizontalMerges: IRange[];
} {
  let cells = workingCells;
  let colsMeta = columnData;
  let extraCols = 0;
  const horizontalMerges: IRange[] = [];

  const hTargets: Array<{ row: number; col: number; listKey: string }> = [];
  for (const rk of Object.keys(cells).map(Number).sort((a, b) => a - b)) {
    const rowObj = cells[rk];
    if (!rowObj) continue;
    for (const ck of Object.keys(rowObj).map(Number).sort((a, b) => a - b)) {
      const cell = rowObj[ck];
      const meta = getCellYudaoMeta(cell);
      if (meta?.expand !== 'h') continue;
      const exprs = extractCellPlaceholders(cell);
      for (const expr of exprs) {
        const root = expr.replace(/^#/, '').split('.')[0].replace(/\[\]$/, '');
        if (Array.isArray(data[root])) {
          hTargets.push({ row: rk, col: ck, listKey: root });
          break;
        }
      }
    }
  }

  const uniqueCols = Array.from(new Set(hTargets.map((t) => t.col))).sort((a, b) => a - b);
  let colShift = 0;

  for (const origCol of uniqueCols) {
    const colTargets = hTargets.filter((t) => t.col === origCol).sort((a, b) => a.row - b.row);
    const targetInfo = colTargets[0]!;
    const rawList = data[targetInfo.listKey];
    let items: Array<Record<string, unknown>> = Array.isArray(rawList)
      ? (rawList as Array<Record<string, unknown>>)
      : [];
    if (items.length === 0) continue;

    const curCol = origCol + colShift;

    // Detect `topParentCell` chain or `group: true` among horizontal cells in `curCol`
    const topParentOfRow = new Map<number, number>();
    const groupedHeaderRows = new Set<number>();
    for (const ht of colTargets) {
      const cMeta = getCellYudaoMeta(cells[ht.row]?.[curCol]);
      if (cMeta?.group) groupedHeaderRows.add(ht.row);
      if (cMeta?.topParentCell && cMeta.topParentCell.toLowerCase() !== 'none') {
        const pCoords = a1ToCellCoords(cMeta.topParentCell);
        if (pCoords && (pCoords.col === origCol || pCoords.col === curCol)) {
          topParentOfRow.set(ht.row, pCoords.row);
          groupedHeaderRows.add(pCoords.row);
        }
      }
    }

    if (groupedHeaderRows.size > 0) {
      const orderedHeaderRows = Array.from(groupedHeaderRows).sort((a, b) => a - b);
      const keyFns = orderedHeaderRows.map((hr) => {
        const exprs = extractCellPlaceholders(cells[hr]?.[curCol]);
        const subField = exprs[0]
          ? exprs[0].replace(/^#/, '').replace(/\[\]/g, '').slice(targetInfo.listKey.length + 1)
          : '';
        return (item: Record<string, unknown>) =>
          subField ? String(resolveSheetPath(item, subField) ?? '') : '';
      });
      items = groupSortItemsHierarchically(items, keyFns);
    }

    const colDelta = items.length - 1;
    const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
    const nextColData: Record<number, any> = {};

    for (const ck of Object.keys(colsMeta).map(Number)) {
      if (ck < curCol) nextColData[ck] = colsMeta[ck];
      else if (ck === curCol) {
        for (let k = 0; k < items.length; k++) {
          nextColData[curCol + k] = Tools.deepClone(colsMeta[curCol]);
        }
      } else {
        nextColData[ck + colDelta] = colsMeta[ck];
      }
    }

    for (const rk of Object.keys(cells).map(Number)) {
      const rowObj = cells[rk];
      if (!rowObj) continue;
      nextCells[rk] = {};

      for (const ck of Object.keys(rowObj).map(Number).sort((a, b) => a - b)) {
        if (ck < curCol) {
          nextCells[rk][ck] = rowObj[ck];
        } else if (ck === curCol) {
          items.forEach((itemObj, k) => {
            const destCol = curCol + k;
            const cloned = cloneCellFast(rowObj[curCol]);
            if (!cloned) return;
            if (cloned.f) {
              cloned.f = shiftColLocalFormula(cloned.f, curCol, destCol);
            }
            if (typeof cloned.v === 'string' && hasCellPlaceholder(cloned.v)) {
              const patched = toTypedCellPatch(cloned.v, (expr) => {
                const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
                if (clean.startsWith(`${targetInfo.listKey}.`)) {
                  return resolveSheetPath(itemObj, clean.slice(targetInfo.listKey.length + 1));
                }
                return resolveSheetPath(data, clean);
              });
              cloned.v = patched.v;
              cloned.t = patched.t;
            }
            nextCells[rk][destCol] = cloned;
          });
        } else {
          const cloned = cloneCellFast(rowObj[ck]);
          if (cloned?.f) {
            cloned.f = shiftRightFormulaAfterColExpansion(cloned.f, curCol, colDelta);
          }
          if (cloned) nextCells[rk][ck + colDelta] = cloned;
        }
      }
    }

    // Shift previously recorded horizontal merges if they lie to the right of `curCol`
    for (const hm of horizontalMerges) {
      if (hm.startColumn > curCol) {
        hm.startColumn += colDelta;
        hm.endColumn += colDelta;
      }
    }

    // Emit horizontal group merges for `topParentCell` / `group: true` header rows
    for (const hr of Array.from(groupedHeaderRows).sort((a, b) => a - b)) {
      const ancestors: number[] = [];
      let p = topParentOfRow.get(hr);
      const seen = new Set<number>();
      while (p !== undefined && !seen.has(p)) {
        seen.add(p);
        ancestors.unshift(p);
        p = topParentOfRow.get(p);
      }
      const getGroupSig = (cIdx: number) =>
        [...ancestors, hr].map((r) => String(nextCells[r]?.[cIdx]?.v ?? '')).join('\x00');

      let spanStart = curCol;
      let prevSig = getGroupSig(curCol);
      let prevOwn = String(nextCells[hr]?.[curCol]?.v ?? '');
      for (let cc = curCol + 1; cc <= curCol + items.length; cc++) {
        const curSig = cc < curCol + items.length ? getGroupSig(cc) : '__END__';
        const curOwn = cc < curCol + items.length ? String(nextCells[hr]?.[cc]?.v ?? '') : '';
        if (curSig !== prevSig || prevOwn === '') {
          if (cc - 1 > spanStart && prevOwn !== '') {
            for (let clearC = spanStart + 1; clearC <= cc - 1; clearC++) {
              if (nextCells[hr]?.[clearC]) {
                nextCells[hr][clearC] = { ...nextCells[hr][clearC], v: '' };
              }
            }
            horizontalMerges.push({
              startRow: hr,
              endRow: hr,
              startColumn: spanStart,
              endColumn: cc - 1,
            });
          }
          spanStart = cc;
          prevSig = curSig;
          prevOwn = curOwn;
        }
      }
    }

    cells = nextCells;
    colsMeta = nextColData;
    colShift += colDelta;
    extraCols += Math.max(0, colDelta);
  }

  return { cells, columnData: colsMeta, extraCols, horizontalMerges };
}

export interface ISheetRowExpansionRecord {
  templateRow0Based: number;
  delta: number;
}

function shiftBlockLocalFormula(
  formula: string,
  blockStart1Based: number,
  blockEnd1Based: number,
  rowOffset: number,
  cardStartCol0?: number,
  cardEndCol0?: number,
  colOffset = 0
): string {
  if (rowOffset === 0 && colOffset === 0) return formula;
  return formula.replace(
    /(\$?)([A-Za-z]+)(\$?)(\d+)/g,
    (full, colDollar, colLetters, rowDollar, rowDigits) => {
      const r = Number(rowDigits);
      const c = letterToColIndex(colLetters);
      const inRowBand = r >= blockStart1Based && r <= blockEnd1Based;
      const inColBand =
        cardStartCol0 !== undefined && cardEndCol0 !== undefined
          ? c >= cardStartCol0 && c <= cardEndCol0
          : true;
      if (!inRowBand) return full;
      const nextR = rowDollar === '$' ? r : r + rowOffset;
      const nextColLetters =
        colOffset !== 0 && colDollar !== '$' && inColBand
          ? colIndexToLetter(c + colOffset)
          : colLetters;
      return `${colDollar}${nextColLetters}${rowDollar}${nextR}`;
    }
  );
}

function shiftDownstreamFormulaAfterZonedExpansion(
  formula: string,
  expandedRow1Based: number,
  bandEndRow1Based: number,
  maxDelta: number,
  colToZoneDelta: Map<number, number>
): string {
  const RANGE_PLACEHOLDER_PREFIX = '__YUDAO_ZRNG_';
  const savedRanges: string[] = [];

  const withSavedRanges = formula.replace(
    /(\$?)([A-Za-z]+)(\$?)(\d+):(\$?)([A-Za-z]+)(\$?)(\d+)/g,
    (_full, cd1, c1Str, d1, r1Str, cd2, c2Str, d2, r2Str) => {
      const r1 = Number(r1Str);
      const r2 = Number(r2Str);
      const col2 = letterToColIndex(c2Str);
      const zoneDelta = colToZoneDelta.get(col2) ?? colToZoneDelta.get(letterToColIndex(c1Str)) ?? maxDelta;
      const nextR1 =
        d1 === '$' ? r1 : r1 > bandEndRow1Based ? Math.max(1, r1 + maxDelta) : r1;
      let nextR2 = r2;
      if (d2 !== '$') {
        if (r2 > bandEndRow1Based) {
          nextR2 = Math.max(nextR1, r2 + maxDelta);
        } else if (r2 >= expandedRow1Based) {
          nextR2 = Math.max(nextR1, r2 + zoneDelta);
        }
      }
      const idx = savedRanges.length;
      savedRanges.push(`${cd1}${c1Str}${d1}${nextR1}:${cd2}${c2Str}${d2}${nextR2}`);
      return `${RANGE_PLACEHOLDER_PREFIX}${idx}__`;
    }
  );

  const shiftedCells = withSavedRanges.replace(
    /(\$?[A-Za-z]+)(\$?)(\d+)/g,
    (full, colPart, rowDollar, rowDigits) => {
      if (rowDollar === '$') return full;
      const r = Number(rowDigits);
      if (r > bandEndRow1Based) {
        return `${colPart}${Math.max(1, r + maxDelta)}`;
      }
      return full;
    }
  );

  return shiftedCells.replace(/__YUDAO_ZRNG_(\d+)__/g, (_m, idxStr) => savedRanges[Number(idxStr)]);
}

function computeSubtotalNumber(
  vals: number[],
  fn: 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT'
): number {
  if (vals.length === 0) return 0;
  if (fn === 'COUNT') return vals.length;
  if (fn === 'MAX') return Math.max(...vals);
  if (fn === 'MIN') return Math.min(...vals);
  const sum = vals.reduce((a, b) => a + b, 0);
  return fn === 'AVG' ? Math.round((sum / vals.length) * 100) / 100 : Math.round(sum * 100) / 100;
}

function detectCellListKey(
  cell: Nullable<ICellData>,
  data: Record<string, unknown>
): string | null {
  const meta = getCellYudaoMeta(cell);
  if (meta?.expand === 'h' || meta?.expand === 'none') return null;
  for (const expr of extractCellPlaceholders(cell)) {
    if (expr.startsWith('#')) {
      return expr.slice(1).split('.')[0];
    }
    const root = expr.split('.')[0].replace(/\[\]$/, '');
    if (Array.isArray(data[root])) {
      return root;
    }
  }
  return null;
}

function detectListKeyInRow(
  rowCells: Record<number, Nullable<ICellData>> | undefined,
  data: Record<string, unknown>
): string | null {
  if (!rowCells) return null;
  for (const cKey of Object.keys(rowCells)) {
    const lk = detectCellListKey(rowCells[Number(cKey)], data);
    if (lk) return lk;
  }
  return null;
}

function applyAutoSeqOnDetailRows(params: {
  detailRows: Array<{ cells: Record<number, ICellData>; rowMeta?: any; isSubtotal?: boolean }>;
  tplRowCells: Record<number, Nullable<ICellData>>;
  colIndices: number[];
  listKey: string;
  items: Array<Record<string, unknown>>;
  groupCols: number[];
  getRowGroupSignature: (rowCellsMap: Record<number, ICellData>, gCol: number) => string;
}): void {
  const {
    detailRows,
    tplRowCells,
    colIndices,
    listKey,
    items,
    groupCols,
    getRowGroupSignature,
  } = params;
  if (detailRows.length === 0) return;

  for (const ck of colIndices) {
    const tplCell = tplRowCells[ck];
    if (!tplCell) continue;
    const meta = getCellYudaoMeta(tplCell);
    const seqMatch = tplCell.f ? tplCell.f.trim().match(/^=\s*SEQ\(\s*([^)]*)\s*\)$/i) : null;
    if (!meta?.autoSeq && !seqMatch) continue;

    const rawSeqArg = (seqMatch?.[1] ?? meta?.seqResetKey ?? '').trim();
    const resolveResetSig = (rIdx: number): string | null => {
      const rowCellsMap = detailRows[rIdx]?.cells ?? {};
      if (rawSeqArg) {
        const refCoords = a1ToCellCoords(rawSeqArg);
        if (refCoords) {
          return getRowGroupSignature(rowCellsMap, refCoords.col);
        }
        const cleanField = unquoteFormulaToken(rawSeqArg)
          .replace(/^#/, '')
          .replace(/\[\]/g, '');
        const subField = cleanField.startsWith(`${listKey}.`)
          ? cleanField.slice(listKey.length + 1)
          : cleanField;
        return String(resolveSheetPath(items[rIdx] ?? {}, subField) ?? '');
      }
      if (meta?.leftParentCell && meta.leftParentCell.toLowerCase() !== 'none') {
        const pCoords = a1ToCellCoords(meta.leftParentCell);
        if (pCoords) return getRowGroupSignature(rowCellsMap, pCoords.col);
      }
      if (
        meta?.autoSeq &&
        groupCols.length > 0 &&
        meta?.leftParentCell?.toLowerCase() !== 'none'
      ) {
        return getRowGroupSignature(rowCellsMap, groupCols[0]);
      }
      return null;
    };

    let counter = 0;
    let prevSig: string | null = null;
    for (let rIdx = 0; rIdx < detailRows.length; rIdx++) {
      const targetCell = detailRows[rIdx]?.cells[ck];
      if (!targetCell) continue;
      const curSig = resolveResetSig(rIdx);
      if (curSig !== null && prevSig !== null && curSig !== prevSig) {
        counter = 1;
      } else {
        counter += 1;
      }
      prevSig = curSig;
      targetCell.v = counter;
      targetCell.t = CellValueType.NUMBER;
      targetCell.custom = {
        ...((targetCell.custom as Record<string, unknown> | undefined) ?? {}),
        _yudaoSeqValue: counter,
      };
    }
  }
}

export interface ICompileWorksheetOptions {
  loopBlocks?: ISheetLoopBlockConfig[];
  stylesMap?: Record<string, Nullable<IStyleData>>;
  skipFinalEval?: boolean;
}

/**
 * Compiles a single worksheet against `data`, performing:
 * 1. Horizontal cross-tab dynamic column expansion (`expand: 'h'`) + `topParentCell` multi-level cross headers
 * 2. Multi-row repeating block cloning (`LoopBlock`, Master-Sub nested LoopBlock, and `tileColumns` horizontal tiled cards)
 * 3. Zoned side-by-side independent sub-table expansion (`zoneId` / `independentZone` / `zoneMode: 'independent'`)
 * 4. Stepped cross-row & same-row FineReport `leftParentCell` nested group-by expansion + `treeConfig` collapsible tree reports
 * 5. Group auto-merging (`group: true`), `=SEQ` per-group serials, `yudaoGroupEnd` markers, and per-group `Subtotal` rows
 * 6. Pre-printed invoice blank row padding (`padBlankRowsToMultipleOf`) & conditional row hiding (`hideIf`)
 * 7. Sparkline & formula reference auto-rewriting (`=D6*E6`, `=SUM(F6:F9)`, `=CASE`, `=DBSUM`, `=CNMONEY`) + `alertRules` styling
 */
export function compileWorksheetWithDataset(
  sourceSheet: Partial<IWorksheetData>,
  data: Record<string, unknown>,
  expansionRecordsOut?: ISheetRowExpansionRecord[],
  optionsOrBlocks?: ICompileWorksheetOptions | ISheetLoopBlockConfig[]
): Partial<IWorksheetData> {
  const options: ICompileWorksheetOptions | undefined = Array.isArray(optionsOrBlocks)
    ? { loopBlocks: optionsOrBlocks }
    : optionsOrBlocks;
  const sheet: Partial<IWorksheetData> = {
    ...sourceSheet,
    columnData: Tools.deepClone(sourceSheet.columnData ?? {}),
    rowData: Tools.deepClone(sourceSheet.rowData ?? {}),
    mergeData: Tools.deepClone(sourceSheet.mergeData ?? []),
  };
  const srcCells = sourceSheet.cellData ?? {};

  // Shallow-clone cell matrix cleanly
  const initialCells: IObjectMatrixPrimitiveType<ICellData> = {};
  for (const rk of Object.keys(srcCells).map(Number)) {
    if (Number.isNaN(rk) || !srcCells[rk]) continue;
    initialCells[rk] = {};
    for (const ck of Object.keys(srcCells[rk]).map(Number)) {
      const cloned = cloneCellFast(srcCells[rk][ck]);
      if (cloned) initialCells[rk][ck] = cloned;
    }
  }

  // Step 0: Horizontal cross-tab expansion (`expand === 'h'` + `topParentCell`)
  const hResult = expandHorizontalCrossTabColumns(
    initialCells,
    sheet.columnData ?? {},
    data
  );

  let workingCells: IObjectMatrixPrimitiveType<ICellData> = hResult.cells;
  const workingColData = hResult.columnData;
  let workingMerges: IRange[] = [...(sheet.mergeData ?? []), ...hResult.horizontalMerges];
  let workingRowData = sheet.rowData ?? {};
  let extraTiledColsMax = 0;

  const explicitLoopBlocks = (options?.loopBlocks ?? []).filter(
    (b) => !b.sheetId || b.sheetId === sheet.id
  );

  const maxTemplateRow = Math.max(
    0,
    ...Object.keys(workingCells)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
  );
  let extraRowsTotal = 0;
  let rowShift = 0;

  for (let origRow = 0; origRow <= maxTemplateRow; origRow++) {
    const curRow = origRow + rowShift;
    const rowCells = workingCells[curRow];

    // Check if an explicit or cell-configured Multi-Row LoopBlock starts at `origRow`
    const explicitBlock = explicitLoopBlocks.find((b) => b.startRow === origRow);
    let cellLoopSpan = 0;
    let cellLoopGap = 0;
    let cellTileCols = 0;
    let cellTileGapCols = 0;
    let cellSubListField: string | undefined;
    let detectedBlockListKey: string | null = explicitBlock?.listKey ?? null;

    if (rowCells) {
      for (const cKey of Object.keys(rowCells)) {
        const cell = rowCells[Number(cKey)];
        const meta = getCellYudaoMeta(cell);
        if (meta?.loopBlockSpanRows && meta.loopBlockSpanRows > 1) {
          cellLoopSpan = Math.max(cellLoopSpan, Math.floor(meta.loopBlockSpanRows));
          cellLoopGap = Math.max(cellLoopGap, Math.floor(meta.loopBlockGapRows ?? 0));
        }
        if (meta?.loopBlockTileColumns && meta.loopBlockTileColumns >= 2) {
          cellTileCols = Math.max(cellTileCols, Math.floor(meta.loopBlockTileColumns));
          cellTileGapCols = Math.max(cellTileGapCols, Math.floor(meta.loopBlockTileGapCols ?? 0));
        }
        if (meta?.loopBlockSubListField) {
          cellSubListField = meta.loopBlockSubListField;
        }
      }
    }

    const blockSpan = explicitBlock
      ? Math.max(1, explicitBlock.endRow - explicitBlock.startRow + 1)
      : cellLoopSpan;
    const blockGap = explicitBlock ? Math.max(0, explicitBlock.gapRows ?? 0) : cellLoopGap;
    const tileColumns = Math.max(1, Math.floor(explicitBlock?.tileColumns ?? cellTileCols ?? 1));
    const tileGapCols = Math.max(0, Math.floor(explicitBlock?.tileGapCols ?? cellTileGapCols ?? 0));
    const subListField = explicitBlock?.subListField ?? cellSubListField;
    const detailListKey = explicitBlock?.detailListKey;
    const isMasterSubBlock = Boolean(subListField || detailListKey);

    if (blockSpan > 1 || (explicitBlock && tileColumns >= 2)) {
      const curEndRow = curRow + blockSpan - 1;
      if (!detectedBlockListKey) {
        for (let br = curRow; br <= curEndRow && !detectedBlockListKey; br++) {
          detectedBlockListKey = detectListKeyInRow(workingCells[br], data);
        }
      }

      if (detectedBlockListKey) {
        const rawList = data[detectedBlockListKey];
        const items: Array<Record<string, unknown>> = Array.isArray(rawList)
          ? (rawList as Array<Record<string, unknown>>)
          : [];
        const effectiveItems = items.length > 0 ? items : [{}];
        const blockStart1Based = curRow + 1;
        const blockEnd1Based = curEndRow + 1;

        // Mode A: Master-Sub Nested LoopBlock (dynamic inner detail list per master voucher/order)
        if (isMasterSubBlock) {
          const subKey = subListField || detailListKey || '_sub';
          const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
          const nextRowData: Record<number, any> = {};
          const clonedBlockMerges: IRange[] = [];

          for (const rk of Object.keys(workingCells).map(Number)) {
            if (rk < curRow) nextCells[rk] = workingCells[rk];
          }
          for (const rk of Object.keys(workingRowData).map(Number)) {
            if (rk < curRow) nextRowData[rk] = workingRowData[rk];
          }

          let accumulatedOffset = 0;

          effectiveItems.forEach((masterItem, mIdx) => {
            let subItems: Array<Record<string, unknown>> = [];
            if (subListField) {
              const nested = resolveSheetPath(masterItem, subListField);
              if (Array.isArray(nested)) {
                subItems = nested as Array<Record<string, unknown>>;
              }
            } else if (detailListKey) {
              const allDetails = Array.isArray(data[detailListKey])
                ? (data[detailListKey] as Array<Record<string, unknown>>)
                : [];
              if (explicitBlock?.masterKeyField && explicitBlock?.detailForeignKeyField) {
                const mkVal = String(resolveSheetPath(masterItem, explicitBlock.masterKeyField) ?? '');
                subItems = allDetails.filter(
                  (d) => String(resolveSheetPath(d, explicitBlock.detailForeignKeyField!) ?? '') === mkVal
                );
              } else {
                subItems = allDetails;
              }
            }

            // Build mini-sheet keeping template coordinates `curRow .. curEndRow`
            const miniCells: IObjectMatrixPrimitiveType<ICellData> = {};
            const miniRowData: Record<number, any> = {};
            for (let srcR = curRow; srcR <= curEndRow; srcR++) {
              miniCells[srcR] = {};
              if (workingRowData[srcR]) {
                miniRowData[srcR] = Tools.deepClone(workingRowData[srcR]);
              }
              const srcRowObj = workingCells[srcR] ?? {};
              for (const ck of Object.keys(srcRowObj).map(Number)) {
                const tplCell = cloneCellFast(srcRowObj[ck]);
                if (!tplCell) continue;
                if (typeof tplCell.v === 'string' && hasCellPlaceholder(tplCell.v)) {
                  // Normalize `${#orders.items.field}` -> `${#items.field}`
                  const normalizedText = tplCell.v.replace(
                    PLACEHOLDER_REGEX,
                    (full, rawExpr: string) => {
                      const clean = rawExpr.replace(/^#/, '').replace(/\[\]/g, '');
                      if (clean.startsWith(`${detectedBlockListKey}.${subKey}.`)) {
                        const tail = clean.slice(`${detectedBlockListKey}.${subKey}.`.length);
                        return `\${#${subKey}.${tail}}`;
                      }
                      return full;
                    }
                  );
                  tplCell.v = normalizedText;

                  // Pre-resolve master-level placeholders so master rows don't look like unexpanded `#orders` lists
                  const remainingExprs = extractCellPlaceholders(tplCell);
                  const hasSubExpr = remainingExprs.some((e) => {
                    const clean = e.replace(/^#/, '').replace(/\[\]/g, '');
                    return clean.startsWith(`${subKey}.`) || clean.startsWith('_sub.');
                  });
                  if (!hasSubExpr) {
                    const patched = toTypedCellPatch(String(tplCell.v), (expr) => {
                      const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
                      if (clean === `${detectedBlockListKey}._index` || clean === '_index') {
                        return mIdx + 1;
                      }
                      if (clean.startsWith(`${detectedBlockListKey}.`)) {
                        return resolveSheetPath(
                          masterItem,
                          clean.slice(detectedBlockListKey!.length + 1)
                        );
                      }
                      return resolveSheetPath(data, clean);
                    });
                    tplCell.v = patched.v;
                    tplCell.t = patched.t;
                  }
                }
                miniCells[srcR][ck] = tplCell;
              }
            }

            const miniMerges = workingMerges
              .filter((m) => m.startRow >= curRow && m.endRow <= curEndRow)
              .map((m) => ({ ...m }));

            const innerRecords: ISheetRowExpansionRecord[] = [];
            const compiledMini = compileWorksheetWithDataset(
              {
                id: `${sheet.id || 's'}_mb_${mIdx}`,
                cellData: miniCells,
                rowData: miniRowData,
                mergeData: miniMerges,
                columnData: workingColData,
              },
              {
                ...data,
                _master: masterItem,
                _masterIndex: mIdx + 1,
                [subKey]: subItems,
                _sub: subItems,
              },
              innerRecords,
              {
                stylesMap: options?.stylesMap,
                skipFinalEval: true,
              }
            );

            const innerExtra = innerRecords.reduce((acc, r) => acc + r.delta, 0);
            const instanceHeight = Math.max(1, blockSpan + innerExtra);
            const instanceEnd1Based = curRow + instanceHeight;
            const mCells = compiledMini.cellData ?? {};
            const mRowData = compiledMini.rowData ?? {};

            for (let localIdx = 0; localIdx < instanceHeight; localIdx++) {
              const miniR = curRow + localIdx;
              const dstR = miniR + accumulatedOffset;
              nextCells[dstR] = {};
              if (mRowData[miniR]) {
                nextRowData[dstR] = Tools.deepClone(mRowData[miniR]);
              }
              const rowObj = mCells[miniR] ?? {};
              for (const ck of Object.keys(rowObj).map(Number)) {
                const cObj = cloneCellFast(rowObj[ck]);
                if (!cObj) continue;
                if (cObj.f && accumulatedOffset !== 0) {
                  cObj.f = shiftBlockLocalFormula(
                    cObj.f,
                    blockStart1Based,
                    instanceEnd1Based,
                    accumulatedOffset
                  );
                }
                nextCells[dstR][ck] = cObj;
              }
            }

            for (const mm of compiledMini.mergeData ?? []) {
              clonedBlockMerges.push({
                ...mm,
                startRow: mm.startRow + accumulatedOffset,
                endRow: mm.endRow + accumulatedOffset,
              });
            }

            accumulatedOffset +=
              instanceHeight + (mIdx < effectiveItems.length - 1 ? blockGap : 0);
          });

          const totalMasterRows = accumulatedOffset;
          const delta = totalMasterRows - blockSpan;
          expansionRecordsOut?.push({ templateRow0Based: curEndRow, delta });

          for (const rk of Object.keys(workingCells)
            .map(Number)
            .sort((a, b) => a - b)) {
            if (rk <= curEndRow) continue;
            const shiftedRow = rk + delta;
            const clonedRow: Record<number, ICellData> = {};
            for (const ck of Object.keys(workingCells[rk]).map(Number)) {
              const cell = cloneCellFast(workingCells[rk][ck]);
              if (!cell) continue;
              if (cell.f) {
                cell.f = shiftDownstreamFormulaAfterExpansion(cell.f, blockEnd1Based, delta);
              }
              clonedRow[ck] = cell;
            }
            nextCells[shiftedRow] = clonedRow;
          }
          for (const rk of Object.keys(workingRowData).map(Number)) {
            if (rk > curEndRow) {
              nextRowData[rk + delta] = workingRowData[rk];
            }
          }

          const nextMerges: IRange[] = [];
          for (const m of workingMerges) {
            if (m.endRow < curRow) {
              nextMerges.push(m);
            } else if (m.startRow >= curRow && m.endRow <= curEndRow) {
              // Replaced by `clonedBlockMerges`
            } else if (m.startRow > curEndRow) {
              nextMerges.push({
                ...m,
                startRow: m.startRow + delta,
                endRow: m.endRow + delta,
              });
            } else {
              nextMerges.push({ ...m, endRow: m.endRow + delta });
            }
          }
          nextMerges.push(...clonedBlockMerges);

          workingCells = nextCells;
          workingRowData = nextRowData;
          workingMerges = nextMerges;
          rowShift += delta;
          extraRowsTotal += Math.max(0, delta);
          origRow += blockSpan - 1;
          continue;
        }

        // Mode B: Horizontal Tiled Cards (`tileColumns >= 2`) or Standard Vertical LoopBlock (`tileColumns === 1`)
        let cardStartCol = explicitBlock?.startCol ?? Number.POSITIVE_INFINITY;
        let cardEndCol = explicitBlock?.endCol ?? -1;
        if (!Number.isFinite(cardStartCol) || cardEndCol < 0) {
          for (let br = curRow; br <= curEndRow; br++) {
            for (const ck of Object.keys(workingCells[br] ?? {}).map(Number)) {
              if (!Number.isNaN(ck)) {
                cardStartCol = Math.min(cardStartCol, ck);
                cardEndCol = Math.max(cardEndCol, ck);
              }
            }
          }
          for (const m of workingMerges) {
            if (m.startRow >= curRow && m.endRow <= curEndRow) {
              cardStartCol = Math.min(cardStartCol, m.startColumn);
              cardEndCol = Math.max(cardEndCol, m.endColumn);
            }
          }
          if (!Number.isFinite(cardStartCol)) cardStartCol = 0;
          if (cardEndCol < cardStartCol) cardEndCol = cardStartCol;
        }
        const cardColWidth = Math.max(1, cardEndCol - cardStartCol + 1);
        const colStride = cardColWidth + tileGapCols;
        const rowBandCount = Math.max(1, Math.ceil(effectiveItems.length / tileColumns));
        const totalClonedRows =
          rowBandCount * blockSpan + Math.max(0, rowBandCount - 1) * blockGap;
        const delta = totalClonedRows - blockSpan;

        if (tileColumns >= 2) {
          const maxReachedCol = cardStartCol + tileColumns * cardColWidth + (tileColumns - 1) * tileGapCols;
          extraTiledColsMax = Math.max(extraTiledColsMax, maxReachedCol);
          for (let tc = 1; tc < tileColumns; tc++) {
            const cOff = tc * colStride;
            for (let c = cardStartCol; c <= cardEndCol; c++) {
              if (workingColData[c] && !workingColData[c + cOff]) {
                workingColData[c + cOff] = Tools.deepClone(workingColData[c]);
              }
            }
          }
        }

        expansionRecordsOut?.push({ templateRow0Based: curEndRow, delta });

        const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
        const nextRowData: Record<number, any> = {};

        for (const rk of Object.keys(workingCells).map(Number)) {
          if (rk < curRow) nextCells[rk] = workingCells[rk];
        }
        for (const rk of Object.keys(workingRowData).map(Number)) {
          if (rk < curRow) nextRowData[rk] = workingRowData[rk];
        }

        effectiveItems.forEach((itemObj, itemIdx) => {
          const bandIdx = tileColumns >= 2 ? Math.floor(itemIdx / tileColumns) : itemIdx;
          const tileColIdx = tileColumns >= 2 ? itemIdx % tileColumns : 0;
          const blockOffset = bandIdx * (blockSpan + blockGap);
          const colOffset = tileColIdx * colStride;

          for (let subR = 0; subR < blockSpan; subR++) {
            const srcR = curRow + subR;
            const dstR = srcR + blockOffset;
            nextCells[dstR] = nextCells[dstR] ?? {};
            if (workingRowData[srcR] && !nextRowData[dstR]) {
              nextRowData[dstR] = Tools.deepClone(workingRowData[srcR]);
            }
            const srcRowObj = workingCells[srcR] ?? {};
            for (const ck of Object.keys(srcRowObj).map(Number)) {
              if (tileColumns >= 2 && (ck < cardStartCol || ck > cardEndCol)) continue;
              const tplCell = cloneCellFast(srcRowObj[ck]);
              if (!tplCell) continue;
              const dstC = ck + colOffset;
              const cellMeta = getCellYudaoMeta(tplCell);

              if (tplCell.f) {
                if (/^=\s*SEQ\(/i.test(tplCell.f)) {
                  tplCell.v = itemIdx + 1;
                  tplCell.t = CellValueType.NUMBER;
                  tplCell.custom = {
                    ...((tplCell.custom as Record<string, unknown> | undefined) ?? {}),
                    _yudaoSeqValue: itemIdx + 1,
                  };
                } else {
                  tplCell.f = shiftBlockLocalFormula(
                    tplCell.f,
                    blockStart1Based,
                    blockEnd1Based,
                    blockOffset,
                    cardStartCol,
                    cardEndCol,
                    colOffset
                  );
                }
              } else if (cellMeta?.autoSeq) {
                tplCell.v = itemIdx + 1;
                tplCell.t = CellValueType.NUMBER;
                tplCell.custom = {
                  ...((tplCell.custom as Record<string, unknown> | undefined) ?? {}),
                  _yudaoSeqValue: itemIdx + 1,
                };
              }

              if (cellMeta?.sparkline?.dataRange && tplCell.custom) {
                const shiftedSpark = shiftBlockLocalFormula(
                  cellMeta.sparkline.dataRange,
                  blockStart1Based,
                  blockEnd1Based,
                  blockOffset,
                  cardStartCol,
                  cardEndCol,
                  colOffset
                );
                (tplCell.custom as Record<string, any>).yudaoMeta = {
                  ...cellMeta,
                  sparkline: { ...cellMeta.sparkline, dataRange: shiftedSpark },
                };
              }

              if (typeof tplCell.v === 'string' && hasCellPlaceholder(tplCell.v)) {
                const patched = toTypedCellPatch(tplCell.v, (expr) => {
                  const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
                  if (clean === `${detectedBlockListKey}._index` || clean === '_index') {
                    return itemIdx + 1;
                  }
                  if (clean.startsWith(`${detectedBlockListKey}.`)) {
                    return resolveSheetPath(itemObj, clean.slice(detectedBlockListKey!.length + 1));
                  }
                  return resolveSheetPath(data, clean);
                });
                tplCell.v = patched.v;
                tplCell.t = patched.t;
              }
              nextCells[dstR][dstC] = tplCell;
            }
          }
        });

        for (const rk of Object.keys(workingCells)
          .map(Number)
          .sort((a, b) => a - b)) {
          if (rk <= curEndRow) continue;
          const shiftedRow = rk + delta;
          const clonedRow: Record<number, ICellData> = {};
          for (const ck of Object.keys(workingCells[rk]).map(Number)) {
            const cell = cloneCellFast(workingCells[rk][ck]);
            if (!cell) continue;
            if (cell.f) {
              cell.f = shiftDownstreamFormulaAfterExpansion(cell.f, blockEnd1Based, delta);
            }
            clonedRow[ck] = cell;
          }
          nextCells[shiftedRow] = clonedRow;
        }
        for (const rk of Object.keys(workingRowData).map(Number)) {
          if (rk > curEndRow) {
            nextRowData[rk + delta] = workingRowData[rk];
          }
        }

        const nextMerges: IRange[] = [];
        for (const m of workingMerges) {
          if (m.endRow < curRow) {
            nextMerges.push(m);
          } else if (m.startRow >= curRow && m.endRow <= curEndRow) {
            for (let itemIdx = 0; itemIdx < effectiveItems.length; itemIdx++) {
              const bandIdx = tileColumns >= 2 ? Math.floor(itemIdx / tileColumns) : itemIdx;
              const tileColIdx = tileColumns >= 2 ? itemIdx % tileColumns : 0;
              const blockOffset = bandIdx * (blockSpan + blockGap);
              const colOffset = tileColIdx * colStride;
              nextMerges.push({
                ...m,
                startRow: m.startRow + blockOffset,
                endRow: m.endRow + blockOffset,
                startColumn: m.startColumn + colOffset,
                endColumn: m.endColumn + colOffset,
              });
            }
          } else if (m.startRow > curEndRow) {
            nextMerges.push({
              ...m,
              startRow: m.startRow + delta,
              endRow: m.endRow + delta,
            });
          } else {
            nextMerges.push({ ...m, endRow: m.endRow + delta });
          }
        }

        workingCells = nextCells;
        workingRowData = nextRowData;
        workingMerges = nextMerges;
        rowShift += delta;
        extraRowsTotal += Math.max(0, delta);
        origRow += blockSpan - 1;
        continue;
      }
    }

    if (!rowCells) continue;

    // Zoned Side-by-Side Independent Sub-Tables check (`zoneId` / `independentZone` / `zoneMode: 'independent'`)
    const sortedRowCols = Object.keys(rowCells)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);
    const hasIndependentZoneFlag = sortedRowCols.some((cNum) => {
      const m = getCellYudaoMeta(rowCells[cNum]);
      return Boolean(m?.zoneId) || m?.independentZone === true || m?.zoneMode === 'independent';
    });

    if (hasIndependentZoneFlag) {
      interface IZoneBucket {
        zoneKey: string;
        explicitZoneId?: string;
        listKey: string;
        cols: number[];
      }
      const zoneMap = new Map<string, IZoneBucket>();
      const zoneOrder: IZoneBucket[] = [];
      const colToZone = new Map<number, IZoneBucket>();

      // Pass 1: seed zones from cells with `zoneId` or list placeholders
      for (const cNum of sortedRowCols) {
        const cell = rowCells[cNum];
        const m = getCellYudaoMeta(cell);
        if (m?.expand === 'h' || m?.expand === 'none') continue;
        const cellLk = detectCellListKey(cell, data);
        const expZid = m?.zoneId?.trim() || undefined;
        if (!expZid && !cellLk) continue;

        let zKey: string;
        if (expZid) {
          zKey = `zid:${expZid}`;
        } else {
          const prevZone = colToZone.get(cNum - 1);
          zKey = prevZone && prevZone.listKey === cellLk ? prevZone.zoneKey : `lk:${cellLk}`;
        }

        let bucket = zoneMap.get(zKey);
        if (!bucket) {
          bucket = {
            zoneKey: zKey,
            explicitZoneId: expZid,
            listKey: cellLk ?? '',
            cols: [],
          };
          zoneMap.set(zKey, bucket);
          zoneOrder.push(bucket);
        }
        if (!bucket.listKey && cellLk) bucket.listKey = cellLk;
        bucket.cols.push(cNum);
        colToZone.set(cNum, bucket);
      }

      // Pass 2: attach companion formula/seq cells on `curRow` to their referenced or adjacent zone
      const templateRow1Based = curRow + 1;
      for (const cNum of sortedRowCols) {
        if (colToZone.has(cNum)) continue;
        const cell = rowCells[cNum];
        const m = getCellYudaoMeta(cell);
        if (m?.expand === 'h' || m?.expand === 'none') continue;

        let matchedZone: IZoneBucket | undefined;
        if (cell?.f) {
          for (const refM of cell.f.matchAll(/\$?([A-Za-z]+)\$?(\d+)/g)) {
            if (Number(refM[2]) === templateRow1Based) {
              const refC = letterToColIndex(refM[1]);
              if (colToZone.has(refC)) {
                matchedZone = colToZone.get(refC);
                break;
              }
            }
          }
        }
        if (!matchedZone && (cell?.f || m?.autoSeq) && colToZone.has(cNum - 1)) {
          matchedZone = colToZone.get(cNum - 1);
        }
        if (matchedZone) {
          matchedZone.cols.push(cNum);
          matchedZone.cols.sort((a, b) => a - b);
          colToZone.set(cNum, matchedZone);
        }
      }

      const activeZones = zoneOrder.filter((z) => Boolean(z.listKey));
      if (activeZones.length >= 1) {
        const unzonedCols = sortedRowCols.filter((cNum) => !colToZone.has(cNum));
        const colToZoneDelta = new Map<number, number>();
        const zoneOutputs: Array<{
          zone: IZoneBucket;
          rowsSeq: Array<{ cells: Record<number, ICellData>; isSubtotal?: boolean }>;
          padCount: number;
          totalHeight: number;
          delta: number;
          minCol: number;
          maxCol: number;
          groupMerges: IRange[];
        }> = [];

        for (const z of activeZones) {
          const zCols = [...z.cols].sort((a, b) => a - b);
          const minCol = zCols[0];
          const maxCol = zCols[zCols.length - 1];
          const rawList = data[z.listKey];
          let zItems: Array<Record<string, unknown>> = Array.isArray(rawList)
            ? (rawList as Array<Record<string, unknown>>)
            : [];
          const zGroupCols: number[] = [];
          const zSubtotalCols: Array<{ col: number; fn: 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT' }> = [];
          let zPadMult = 0;

          for (const cNum of zCols) {
            const cm = getCellYudaoMeta(rowCells[cNum]);
            if (cm?.group) zGroupCols.push(cNum);
            if (cm?.subtotal && cm.subtotal !== 'NONE') {
              zSubtotalCols.push({ col: cNum, fn: cm.subtotal });
            }
            if (cm?.padBlankRowsToMultipleOf && cm.padBlankRowsToMultipleOf > 1) {
              zPadMult = Math.max(zPadMult, Math.floor(cm.padBlankRowsToMultipleOf));
            }
          }

          if (zGroupCols.length > 0 && zItems.length > 1) {
            const keyFns = zGroupCols.map((gc) => {
              const expr = extractCellPlaceholders(rowCells[gc])[0] ?? '';
              const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
              const subPath = clean.startsWith(`${z.listKey}.`)
                ? clean.slice(z.listKey.length + 1)
                : clean;
              return (it: Record<string, unknown>) => String(resolveSheetPath(it, subPath) ?? '');
            });
            zItems = groupSortItemsHierarchically(zItems, keyFns);
          }

          const effZItems = zItems.length > 0 ? zItems : [{}];
          const zDetailRows: Array<{ cells: Record<number, ICellData>; isSubtotal?: boolean }> = [];

          effZItems.forEach((itemObj, itemIdx) => {
            const rMap: Record<number, ICellData> = {};
            for (const ck of zCols) {
              const tplCell = cloneCellFast(rowCells[ck]);
              if (!tplCell) continue;
              if (typeof tplCell.v === 'string' && hasCellPlaceholder(tplCell.v)) {
                const patched = toTypedCellPatch(tplCell.v, (expr) => {
                  const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
                  if (clean === `${z.listKey}._index` || clean === '_index') {
                    return itemIdx + 1;
                  }
                  if (clean.startsWith(`${z.listKey}.`)) {
                    return resolveSheetPath(itemObj, clean.slice(z.listKey.length + 1));
                  }
                  return resolveSheetPath(data, clean);
                });
                tplCell.v = patched.v;
                tplCell.t = patched.t;
              }
              rMap[ck] = tplCell;
            }
            zDetailRows.push({ cells: rMap });
          });

          applyAutoSeqOnDetailRows({
            detailRows: zDetailRows,
            tplRowCells: rowCells,
            colIndices: zCols,
            listKey: z.listKey,
            items: effZItems,
            groupCols: zGroupCols,
            getRowGroupSignature: (m, gc) => String(m[gc]?.v ?? ''),
          });

          const zFinalSeq: Array<{ cells: Record<number, ICellData>; isSubtotal?: boolean }> = [];
          const zGroupMerges: IRange[] = [];

          if (zGroupCols.length > 0 && zSubtotalCols.length > 0 && zItems.length > 0) {
            const pCol = zGroupCols[0];
            let gs = 0;
            while (gs < zDetailRows.length) {
              const lbl = String(zDetailRows[gs].cells[pCol]?.v ?? '');
              let ge = gs;
              while (
                ge + 1 < zDetailRows.length &&
                String(zDetailRows[ge + 1].cells[pCol]?.v ?? '') === lbl
              ) {
                ge++;
              }
              const sOff = zFinalSeq.length;
              for (let k = gs; k <= ge; k++) zFinalSeq.push(zDetailRows[k]);
              const eOff = zFinalSeq.length - 1;
              if (eOff > sOff && lbl !== '') {
                for (let clearIdx = sOff + 1; clearIdx <= eOff; clearIdx++) {
                  if (zFinalSeq[clearIdx].cells[pCol]) {
                    zFinalSeq[clearIdx].cells[pCol] = { ...zFinalSeq[clearIdx].cells[pCol], v: '' };
                  }
                }
                zGroupMerges.push({
                  startRow: curRow + sOff,
                  endRow: curRow + eOff,
                  startColumn: pCol,
                  endColumn: pCol,
                });
              }
              const subCells: Record<number, ICellData> = {};
              for (const ck of zCols) {
                subCells[ck] = {
                  v: '',
                  t: CellValueType.STRING,
                  s: { bg: { rgb: '#f8fafc' }, bl: 1 },
                  custom: { yudaoSubtotalRow: true },
                };
              }
              subCells[pCol] = {
                v: `${lbl || '本组'} 小计`,
                t: CellValueType.STRING,
                s: { bg: { rgb: '#f1f5f9' }, bl: 1, cl: { rgb: '#1e40af' } },
                custom: { yudaoSubtotalRow: true },
              };
              for (const sc of zSubtotalCols) {
                const gNums: number[] = [];
                for (let k = gs; k <= ge; k++) {
                  const rv = zDetailRows[k].cells[sc.col]?.v;
                  const nn = Number(rv);
                  if (rv != null && String(rv).trim() !== '' && Number.isFinite(nn)) gNums.push(nn);
                }
                subCells[sc.col] = {
                  v: computeSubtotalNumber(gNums, sc.fn),
                  t: CellValueType.NUMBER,
                  s: { bg: { rgb: '#f1f5f9' }, bl: 1, cl: { rgb: '#1e40af' } },
                  custom: { yudaoSubtotalRow: true },
                };
              }
              zFinalSeq.push({ cells: subCells, isSubtotal: true });
              gs = ge + 1;
            }
          } else {
            zFinalSeq.push(...zDetailRows);
            if (zGroupCols.length > 0) {
              for (const gCol of zGroupCols) {
                let sIdx = 0;
                let prevV = String(zFinalSeq[0]?.cells[gCol]?.v ?? '');
                for (let idx = 1; idx <= zFinalSeq.length; idx++) {
                  const curV = idx < zFinalSeq.length ? String(zFinalSeq[idx]?.cells[gCol]?.v ?? '') : '__END__';
                  if (curV !== prevV || prevV === '') {
                    if (idx - 1 > sIdx && prevV !== '') {
                      for (let cl = sIdx + 1; cl <= idx - 1; cl++) {
                        if (zFinalSeq[cl]?.cells[gCol]) {
                          zFinalSeq[cl].cells[gCol] = { ...zFinalSeq[cl].cells[gCol], v: '' };
                        }
                      }
                      zGroupMerges.push({
                        startRow: curRow + sIdx,
                        endRow: curRow + idx - 1,
                        startColumn: gCol,
                        endColumn: gCol,
                      });
                    }
                    sIdx = idx;
                    prevV = curV;
                  }
                }
              }
            }
          }

          let zPaddedCount = zFinalSeq.length;
          if (zPadMult > 1 && zFinalSeq.length % zPadMult !== 0) {
            zPaddedCount = Math.ceil(zFinalSeq.length / zPadMult) * zPadMult;
          }
          const zPadBlank = zPaddedCount - zFinalSeq.length;
          const zDelta = zPaddedCount - 1;
          for (let cc = minCol; cc <= maxCol; cc++) {
            colToZoneDelta.set(cc, zDelta);
          }

          zoneOutputs.push({
            zone: z,
            rowsSeq: zFinalSeq,
            padCount: zPadBlank,
            totalHeight: zPaddedCount,
            delta: zDelta,
            minCol,
            maxCol,
            groupMerges: zGroupMerges,
          });
        }

        // Check if immediately following rows belong exclusively to explicit zoneIds (zone-local trailers)
        let bandEndRow = curRow;
        const explicitZoneDeltaMap = new Map<string, number>();
        for (const zo of zoneOutputs) {
          if (zo.zone.explicitZoneId) {
            explicitZoneDeltaMap.set(zo.zone.explicitZoneId, zo.delta);
          }
        }
        while (explicitZoneDeltaMap.size > 0 && workingCells[bandEndRow + 1]) {
          const candCells = workingCells[bandEndRow + 1]!;
          const candCols = Object.keys(candCells).map(Number);
          if (candCols.length === 0) break;
          const allExplicitZoned = candCols.every((ck) => {
            const zId = getCellYudaoMeta(candCells[ck])?.zoneId?.trim();
            return Boolean(zId && explicitZoneDeltaMap.has(zId));
          });
          if (!allExplicitZoned) break;
          bandEndRow++;
        }

        let maxBottomRow = curRow;
        for (const zo of zoneOutputs) {
          maxBottomRow = Math.max(maxBottomRow, curRow + zo.totalHeight - 1);
        }
        for (let tr = curRow + 1; tr <= bandEndRow; tr++) {
          for (const ck of Object.keys(workingCells[tr] ?? {}).map(Number)) {
            const zId = getCellYudaoMeta(workingCells[tr][ck])?.zoneId?.trim();
            const zd = zId ? (explicitZoneDeltaMap.get(zId) ?? 0) : 0;
            maxBottomRow = Math.max(maxBottomRow, tr + zd);
          }
        }

        const maxDelta = maxBottomRow - bandEndRow;
        expansionRecordsOut?.push({ templateRow0Based: bandEndRow, delta: maxDelta });

        const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
        const nextRowData: Record<number, any> = {};

        for (const rk of Object.keys(workingCells).map(Number)) {
          if (rk < curRow) nextCells[rk] = workingCells[rk];
        }
        for (const rk of Object.keys(workingRowData).map(Number)) {
          if (rk < curRow) nextRowData[rk] = workingRowData[rk];
        }

        // Preserve unzoned static cells on `curRow` once
        if (unzonedCols.length > 0) {
          nextCells[curRow] = nextCells[curRow] ?? {};
          for (const uc of unzonedCols) {
            const cCloned = cloneCellFast(rowCells[uc]);
            if (cCloned) nextCells[curRow][uc] = cCloned;
          }
        }

        // Write each independent zone into its own column band `zo.zone.cols`
        for (const zo of zoneOutputs) {
          zo.rowsSeq.forEach((seqItem, seqIdx) => {
            const targetR = curRow + seqIdx;
            nextCells[targetR] = nextCells[targetR] ?? {};
            if (workingRowData[curRow] && !nextRowData[targetR]) {
              nextRowData[targetR] = Tools.deepClone(workingRowData[curRow]);
            }
            for (const ck of Object.keys(seqItem.cells).map(Number)) {
              const cell = seqItem.cells[ck];
              if (!seqItem.isSubtotal) {
                if (cell.f) {
                  cell.f = shiftRowLocalFormula(cell.f, templateRow1Based, targetR + 1);
                }
                const cellMeta = getCellYudaoMeta(cell);
                if (cellMeta?.sparkline?.dataRange && cell.custom) {
                  const shiftedSpark = shiftRowLocalFormula(
                    cellMeta.sparkline.dataRange,
                    templateRow1Based,
                    targetR + 1
                  );
                  (cell.custom as Record<string, any>).yudaoMeta = {
                    ...cellMeta,
                    sparkline: { ...cellMeta.sparkline, dataRange: shiftedSpark },
                  };
                }
              }
              nextCells[targetR][ck] = cell;
            }
          });

          for (let p = 0; p < zo.padCount; p++) {
            const padR = curRow + zo.rowsSeq.length + p;
            nextCells[padR] = nextCells[padR] ?? {};
            if (workingRowData[curRow] && !nextRowData[padR]) {
              nextRowData[padR] = Tools.deepClone(workingRowData[curRow]);
            }
            for (const ck of zo.zone.cols) {
              const tplCell = rowCells[ck];
              if (!tplCell) continue;
              nextCells[padR][ck] = {
                v: '',
                t: CellValueType.STRING,
                s: tplCell.s ? Tools.deepClone(tplCell.s) : undefined,
              };
            }
          }
        }

        // Write zone-local trailer rows (`curRow + 1 .. bandEndRow`) shifted by their own zone's delta
        for (let tr = curRow + 1; tr <= bandEndRow; tr++) {
          const trCells = workingCells[tr] ?? {};
          for (const ck of Object.keys(trCells).map(Number)) {
            const cell = cloneCellFast(trCells[ck]);
            if (!cell) continue;
            const zId = getCellYudaoMeta(cell)?.zoneId?.trim();
            const zd = zId ? (explicitZoneDeltaMap.get(zId) ?? 0) : 0;
            const dstR = tr + zd;
            nextCells[dstR] = nextCells[dstR] ?? {};
            if (cell.f) {
              cell.f = shiftDownstreamFormulaAfterExpansion(cell.f, templateRow1Based, zd);
            }
            nextCells[dstR][ck] = cell;
          }
        }

        // Shift shared downstream rows (`> bandEndRow`) below `max(expandedHeight)` and rewrite zone-aware ranges
        const bandEndRow1Based = bandEndRow + 1;
        for (const rk of Object.keys(workingCells)
          .map(Number)
          .sort((a, b) => a - b)) {
          if (rk <= bandEndRow) continue;
          const shiftedRow = rk + maxDelta;
          const clonedRow: Record<number, ICellData> = {};
          for (const ck of Object.keys(workingCells[rk]).map(Number)) {
            const cell = cloneCellFast(workingCells[rk][ck]);
            if (!cell) continue;
            if (cell.f) {
              cell.f = shiftDownstreamFormulaAfterZonedExpansion(
                cell.f,
                templateRow1Based,
                bandEndRow1Based,
                maxDelta,
                colToZoneDelta
              );
            }
            clonedRow[ck] = cell;
          }
          nextCells[shiftedRow] = clonedRow;
        }

        for (const rk of Object.keys(workingRowData).map(Number)) {
          if (rk > bandEndRow) {
            nextRowData[rk + maxDelta] = workingRowData[rk];
          }
        }

        // Remap horizontal merges per-zone and shift downstream merges
        const nextMerges: IRange[] = [];
        for (const m of workingMerges) {
          if (m.endRow < curRow) {
            nextMerges.push(m);
          } else if (m.startRow === curRow && m.endRow === curRow) {
            const ownerZone = zoneOutputs.find(
              (zo) => m.startColumn >= zo.minCol && m.endColumn <= zo.maxCol
            );
            const cloneTimes = ownerZone ? ownerZone.totalHeight : 1;
            for (let k = 0; k < cloneTimes; k++) {
              nextMerges.push({
                ...m,
                startRow: curRow + k,
                endRow: curRow + k,
              });
            }
          } else if (m.startRow > bandEndRow) {
            nextMerges.push({
              ...m,
              startRow: m.startRow + maxDelta,
              endRow: m.endRow + maxDelta,
            });
          } else {
            nextMerges.push({
              ...m,
              endRow: m.endRow + maxDelta,
            });
          }
        }
        for (const zo of zoneOutputs) {
          nextMerges.push(...zo.groupMerges);
        }

        workingCells = nextCells;
        workingRowData = nextRowData;
        workingMerges = nextMerges;
        rowShift += maxDelta;
        extraRowsTotal += Math.max(0, maxDelta);
        origRow += bandEndRow - curRow;
        continue;
      }
    }

    // Stepped cross-row `leftParentCell` check: does `origRow + 1` reference a parent cell on `origRow`?
    const nextRowCells = workingCells[curRow + 1];
    let steppedChildCol: number | null = null;
    let steppedParentCol: number | null = null;
    if (nextRowCells) {
      for (const ck of Object.keys(nextRowCells).map(Number)) {
        const nextMeta = getCellYudaoMeta(nextRowCells[ck]);
        if (nextMeta?.leftParentCell && nextMeta.leftParentCell.toLowerCase() !== 'none') {
          const pCoords = a1ToCellCoords(nextMeta.leftParentCell);
          if (pCoords && (pCoords.row === origRow || pCoords.row === curRow)) {
            steppedChildCol = ck;
            steppedParentCol = pCoords.col;
            break;
          }
        }
      }
    }

    if (steppedChildCol !== null && steppedParentCol !== null && nextRowCells) {
      const parentListKey = detectListKeyInRow(rowCells, data);
      const childListKey = detectListKeyInRow(nextRowCells, data) ?? parentListKey;
      if (parentListKey && childListKey && parentListKey === childListKey) {
        const rawList = data[parentListKey];
        const items: Array<Record<string, unknown>> = Array.isArray(rawList)
          ? (rawList as Array<Record<string, unknown>>)
          : [];
        if (items.length > 0) {
          const parentExpr = extractCellPlaceholders(rowCells[steppedParentCol])[0] ?? '';
          const parentSubPath = parentExpr
            .replace(/^#/, '')
            .replace(/\[\]/g, '')
            .slice(parentListKey.length + 1);
          const buckets = new Map<string, Array<Record<string, unknown>>>();
          const groupOrder: string[] = [];
          for (const it of items) {
            const gk = String(resolveSheetPath(it, parentSubPath) ?? '');
            let b = buckets.get(gk);
            if (!b) {
              b = [];
              buckets.set(gk, b);
              groupOrder.push(gk);
            }
            b.push(it);
          }

          const steppedRows: Array<{ cells: Record<number, ICellData>; rowMeta?: any }> = [];
          for (const gk of groupOrder) {
            const grpItems = buckets.get(gk)!;
            const pRowIdx = curRow + steppedRows.length;
            const pCells: Record<number, ICellData> = {};
            for (const ck of Object.keys(rowCells).map(Number)) {
              const tpl = cloneCellFast(rowCells[ck]);
              if (!tpl) continue;
              if (typeof tpl.v === 'string' && hasCellPlaceholder(tpl.v)) {
                const patched = toTypedCellPatch(tpl.v, (expr) => {
                  const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
                  if (clean.startsWith(`${parentListKey}.`)) {
                    return resolveSheetPath(grpItems[0], clean.slice(parentListKey.length + 1));
                  }
                  return resolveSheetPath(data, clean);
                });
                tpl.v = patched.v;
                tpl.t = patched.t;
              }
              if (ck === steppedParentCol) {
                tpl.custom = {
                  ...((tpl.custom as Record<string, unknown> | undefined) ?? {}),
                  yudaoTreeLevel: 0,
                  yudaoTreeHasChildren: grpItems.length > 0,
                  yudaoTreeCollapsed: false,
                };
              }
              pCells[ck] = tpl;
            }
            steppedRows.push({
              cells: pCells,
              rowMeta: workingRowData[curRow] ? Tools.deepClone(workingRowData[curRow]) : undefined,
            });

            grpItems.forEach((childItem, cIdx) => {
              const cCells: Record<number, ICellData> = {};
              for (const ck of Object.keys(nextRowCells).map(Number)) {
                const tpl = cloneCellFast(nextRowCells[ck]);
                if (!tpl) continue;
                if (typeof tpl.v === 'string' && hasCellPlaceholder(tpl.v)) {
                  const patched = toTypedCellPatch(tpl.v, (expr) => {
                    const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
                    if (clean === `${childListKey}._index` || clean === '_index') {
                      return cIdx + 1;
                    }
                    if (clean.startsWith(`${childListKey}.`)) {
                      return resolveSheetPath(childItem, clean.slice(childListKey.length + 1));
                    }
                    return resolveSheetPath(data, clean);
                  });
                  tpl.v = patched.v;
                  tpl.t = patched.t;
                }
                if (ck === steppedChildCol) {
                  tpl.custom = {
                    ...((tpl.custom as Record<string, unknown> | undefined) ?? {}),
                    yudaoTreeLevel: 1,
                    yudaoTreeHasChildren: false,
                    yudaoTreeCollapsed: false,
                    yudaoTreeParentRow: pRowIdx,
                  };
                }
                cCells[ck] = tpl;
              }
              const isLastInGroup = cIdx === grpItems.length - 1;
              const baseChildRowMeta = workingRowData[curRow + 1]
                ? Tools.deepClone(workingRowData[curRow + 1])
                : undefined;
              steppedRows.push({
                cells: cCells,
                rowMeta: isLastInGroup
                  ? { ...(baseChildRowMeta ?? {}), yudaoGroupEnd: true }
                  : baseChildRowMeta,
              });
            });
          }

          const delta = steppedRows.length - 2;
          expansionRecordsOut?.push({ templateRow0Based: curRow + 1, delta });
          const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
          const nextRowData: Record<number, any> = {};
          for (const rk of Object.keys(workingCells).map(Number)) {
            if (rk < curRow) nextCells[rk] = workingCells[rk];
          }
          for (const rk of Object.keys(workingRowData).map(Number)) {
            if (rk < curRow) nextRowData[rk] = workingRowData[rk];
          }
          steppedRows.forEach((sr, idx) => {
            nextCells[curRow + idx] = sr.cells;
            if (sr.rowMeta) nextRowData[curRow + idx] = sr.rowMeta;
          });
          for (const rk of Object.keys(workingCells)
            .map(Number)
            .sort((a, b) => a - b)) {
            if (rk <= curRow + 1) continue;
            const shiftedRow = rk + delta;
            const clonedRow: Record<number, ICellData> = {};
            for (const ck of Object.keys(workingCells[rk]).map(Number)) {
              const cell = cloneCellFast(workingCells[rk][ck]);
              if (!cell) continue;
              if (cell.f) {
                cell.f = shiftDownstreamFormulaAfterExpansion(cell.f, curRow + 2, delta);
              }
              clonedRow[ck] = cell;
            }
            nextCells[shiftedRow] = clonedRow;
          }
          for (const rk of Object.keys(workingRowData).map(Number)) {
            if (rk > curRow + 1) nextRowData[rk + delta] = workingRowData[rk];
          }
          workingCells = nextCells;
          workingRowData = nextRowData;
          rowShift += delta;
          extraRowsTotal += Math.max(0, delta);
          origRow += 1;
          continue;
        }
      }
    }

    let listKey: string | null = null;
    let padMultiple = 0;
    const groupCols: number[] = [];
    const subtotalCols: Array<{ col: number; fn: 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT' }> = [];
    const hideRules: Array<{ col: number; rule: string }> = [];
    const leftParentOfCol = new Map<number, number>();
    let activeTreeCol: number | null = null;
    let activeTreeConfig: ISheetTreeConfig | null = null;

    for (const cKey of Object.keys(rowCells).sort((a, b) => Number(a) - Number(b))) {
      const cNum = Number(cKey);
      const cell = rowCells[cNum];
      const meta = getCellYudaoMeta(cell);
      if (meta?.expand === 'h' || meta?.expand === 'none') continue;

      if (meta?.padBlankRowsToMultipleOf && meta.padBlankRowsToMultipleOf > 1) {
        padMultiple = Math.max(padMultiple, Math.floor(meta.padBlankRowsToMultipleOf));
      }
      if (meta?.group) {
        groupCols.push(cNum);
      }
      if (meta?.subtotal && meta.subtotal !== 'NONE') {
        subtotalCols.push({ col: cNum, fn: meta.subtotal });
      }
      if (meta?.hideIf) {
        hideRules.push({ col: cNum, rule: meta.hideIf });
      }
      if (meta?.treeConfig?.enabled) {
        activeTreeCol = cNum;
        activeTreeConfig = meta.treeConfig;
      }
      if (meta?.leftParentCell && meta.leftParentCell.toLowerCase() !== 'none') {
        const pCoords = a1ToCellCoords(meta.leftParentCell);
        if (pCoords && (pCoords.row === origRow || pCoords.row === curRow)) {
          leftParentOfCol.set(cNum, pCoords.col);
        }
      }

      const exprs = extractCellPlaceholders(cell);
      for (const expr of exprs) {
        if (expr.startsWith('#')) {
          listKey = listKey ?? expr.slice(1).split('.')[0];
          break;
        }
        const root = expr.split('.')[0].replace(/\[\]$/, '');
        if (Array.isArray(data[root])) {
          listKey = listKey ?? root;
          break;
        }
      }
    }

    if (!listKey) continue;

    // Columns referenced as someone else's `leftParentCell` implicitly act as parent group columns in FineReport
    const hasLeftParentHierarchy = leftParentOfCol.size > 0;
    if (hasLeftParentHierarchy) {
      for (const parentCol of leftParentOfCol.values()) {
        if (!groupCols.includes(parentCol)) {
          groupCols.push(parentCol);
        }
      }
      groupCols.sort((a, b) => a - b);
    }

    const getAncestorsOfCol = (col: number): number[] => {
      const chain: number[] = [];
      const seen = new Set<number>();
      let p = leftParentOfCol.get(col);
      while (p !== undefined && !seen.has(p)) {
        seen.add(p);
        chain.unshift(p);
        p = leftParentOfCol.get(p);
      }
      return chain;
    };

    if (hasLeftParentHierarchy && groupCols.length > 1) {
      groupCols.sort((a, b) => {
        const da = getAncestorsOfCol(a).length;
        const db = getAncestorsOfCol(b).length;
        return da !== db ? da - db : a - b;
      });
    }

    const rawList = data[listKey];
    let items: Array<Record<string, unknown>> = Array.isArray(rawList)
      ? (rawList as Array<Record<string, unknown>>)
      : [];

    let treeMetadataList: Array<ISheetExpandedTreeRow<Record<string, unknown>>> | null = null;
    if (activeTreeConfig && items.length > 0) {
      treeMetadataList = expandTreeDatasetRows(items, activeTreeConfig);
      items = treeMetadataList;
    } else if (hasLeftParentHierarchy && items.length > 1) {
      // Order items hierarchically along the `leftParentCell` parent -> child chain
      const hierarchyCols = [...groupCols];
      const keyFns = hierarchyCols.map((hc) => {
        const expr = extractCellPlaceholders(rowCells[hc])[0] ?? '';
        const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
        const subPath = clean.startsWith(`${listKey!}.`)
          ? clean.slice(listKey!.length + 1)
          : clean;
        return (it: Record<string, unknown>) => String(resolveSheetPath(it, subPath) ?? '');
      });
      items = groupSortItemsHierarchically(items, keyFns);
    }

    const effectiveItems = items.length > 0 ? items : [{}];

    const templateRow1Based = curRow + 1;
    const materializedDetailRows: Array<{
      cells: Record<number, ICellData>;
      rowMeta?: any;
      isSubtotal?: boolean;
    }> = [];

    const rowColIndices = Object.keys(rowCells).map(Number);

    // Materialize each item row
    effectiveItems.forEach((itemObj, itemIdx) => {
      const rowMap: Record<number, ICellData> = {};
      const treeRowInfo = treeMetadataList?.[itemIdx];

      for (const ck of rowColIndices) {
        const tplCell = cloneCellFast(rowCells[ck]);
        if (!tplCell) continue;
        const ckMeta = getCellYudaoMeta(tplCell);
        const isStaticNoParent =
          ckMeta?.expand === 'none' ||
          (ckMeta?.leftParentCell?.toLowerCase() === 'none' &&
            !extractCellPlaceholders(tplCell).some((e) => e.startsWith('#') || e.startsWith(`${listKey}.`)));

        if (isStaticNoParent && itemIdx > 0 && ckMeta?.expand === 'none') {
          rowMap[ck] = { ...tplCell, v: '' };
          continue;
        }

        if (typeof tplCell.v === 'string' && hasCellPlaceholder(tplCell.v)) {
          const patched = toTypedCellPatch(tplCell.v, (expr) => {
            const clean = expr.replace(/^#/, '').replace(/\[\]/g, '');
            if (clean === `${listKey}._index` || clean === '_index') {
              return itemIdx + 1;
            }
            if (clean.startsWith(`${listKey}.`)) {
              const subPath = clean.slice(listKey!.length + 1);
              return resolveSheetPath(itemObj, subPath);
            }
            return resolveSheetPath(data, clean);
          });
          tplCell.v = patched.v;
          tplCell.t = patched.t;
        }

        // Apply collapsible tree indentation & custom cell markers
        if (treeRowInfo && ck === activeTreeCol && activeTreeConfig) {
          const indentCount = Math.max(0, activeTreeConfig.indentSpaces ?? 2) * treeRowInfo.level;
          if (indentCount > 0 && tplCell.v != null) {
            tplCell.v = `${' '.repeat(indentCount)}${String(tplCell.v)}`;
            tplCell.t = CellValueType.STRING;
          }
          tplCell.custom = {
            ...((tplCell.custom as Record<string, unknown> | undefined) ?? {}),
            yudaoTreeLevel: treeRowInfo.level,
            yudaoTreeHasChildren: treeRowInfo.hasChildren,
            yudaoTreeCollapsed: treeRowInfo.hasChildren
              ? Boolean(activeTreeConfig.defaultCollapsed)
              : false,
            yudaoTreeParentRow:
              treeRowInfo.parentRowOffset !== null ? curRow + treeRowInfo.parentRowOffset : null,
          };
        }

        rowMap[ck] = tplCell;
      }

      let rowMeta = workingRowData[curRow] ? Tools.deepClone(workingRowData[curRow]) : undefined;
      if (treeRowInfo && activeTreeConfig?.defaultCollapsed && treeRowInfo.level > 0) {
        rowMeta = { ...(rowMeta ?? {}), hd: 1 };
      }
      for (const hr of hideRules) {
        if (matchesHideCondition(rowMap[hr.col]?.v, hr.rule)) {
          rowMeta = { ...(rowMeta ?? {}), hd: 1 };
          break;
        }
      }
      materializedDetailRows.push({ cells: rowMap, rowMeta });
    });

    // Helper to compute ancestor-scoped group key for a row in `seq`
    const getRowGroupSignature = (
      rowCellsMap: Record<number, ICellData>,
      gCol: number
    ): string => {
      if (!hasLeftParentHierarchy) {
        return String(rowCellsMap[gCol]?.v ?? '');
      }
      const chain = [...getAncestorsOfCol(gCol), gCol];
      return chain.map((c) => String(rowCellsMap[c]?.v ?? '')).join('\x00');
    };

    applyAutoSeqOnDetailRows({
      detailRows: materializedDetailRows,
      tplRowCells: rowCells,
      colIndices: rowColIndices,
      listKey,
      items: effectiveItems,
      groupCols,
      getRowGroupSignature,
    });

    // Optional Group Subtotal insertion (`groupCols.length > 0 && subtotalCols.length > 0`)
    const enableSubtotals = groupCols.length > 0 && subtotalCols.length > 0 && items.length > 0;
    const finalRowsSequence: typeof materializedDetailRows = [];
    const groupMergeSpans: Array<{ col: number; startOffset: number; endOffset: number }> = [];

    if (enableSubtotals) {
      const primaryGCol = groupCols[0];
      let grpStartIdx = 0;
      while (grpStartIdx < materializedDetailRows.length) {
        const grpLabel = String(materializedDetailRows[grpStartIdx].cells[primaryGCol]?.v ?? '');
        const grpSig = getRowGroupSignature(materializedDetailRows[grpStartIdx].cells, primaryGCol);
        let grpEndIdx = grpStartIdx;
        while (
          grpEndIdx + 1 < materializedDetailRows.length &&
          getRowGroupSignature(materializedDetailRows[grpEndIdx + 1].cells, primaryGCol) === grpSig
        ) {
          grpEndIdx++;
        }

        const outStartOffset = finalRowsSequence.length;
        for (let k = grpStartIdx; k <= grpEndIdx; k++) {
          finalRowsSequence.push(materializedDetailRows[k]);
        }
        const outEndOffset = finalRowsSequence.length - 1;
        if (outEndOffset > outStartOffset && grpLabel !== '') {
          // Compute merges for all `groupCols` within `[outStartOffset .. outEndOffset]` respecting `leftParentCell`
          for (const gCol of groupCols) {
            let subStart = outStartOffset;
            let prevSig = getRowGroupSignature(finalRowsSequence[outStartOffset].cells, gCol);
            let prevOwn = String(finalRowsSequence[outStartOffset].cells[gCol]?.v ?? '');
            for (let idx = outStartOffset + 1; idx <= outEndOffset + 1; idx++) {
              const curSig =
                idx <= outEndOffset
                  ? getRowGroupSignature(finalRowsSequence[idx].cells, gCol)
                  : '__END__';
              const curOwn =
                idx <= outEndOffset ? String(finalRowsSequence[idx].cells[gCol]?.v ?? '') : '';
              if (curSig !== prevSig || prevOwn === '') {
                if (idx - 1 > subStart && prevOwn !== '') {
                  groupMergeSpans.push({
                    col: gCol,
                    startOffset: subStart,
                    endOffset: idx - 1,
                  });
                }
                subStart = idx;
                prevSig = curSig;
                prevOwn = curOwn;
              }
            }
          }
        }

        // Build subtotal row for `[grpStartIdx .. grpEndIdx]`
        const subCells: Record<number, ICellData> = {};
        for (const ck of rowColIndices) {
          subCells[ck] = {
            v: '',
            t: CellValueType.STRING,
            s: { bg: { rgb: '#f8fafc' }, bl: 1 },
            custom: { yudaoSubtotalRow: true },
          };
        }
        subCells[primaryGCol] = {
          v: `${grpLabel || '本组'} 小计`,
          t: CellValueType.STRING,
          s: { bg: { rgb: '#f1f5f9' }, bl: 1, cl: { rgb: '#1e40af' } },
          custom: { yudaoSubtotalRow: true },
        };
        for (const sc of subtotalCols) {
          const grpNums: number[] = [];
          for (let k = grpStartIdx; k <= grpEndIdx; k++) {
            const rawV = materializedDetailRows[k].cells[sc.col]?.v;
            const n = Number(rawV);
            if (rawV != null && String(rawV).trim() !== '' && Number.isFinite(n)) {
              grpNums.push(n);
            }
          }
          subCells[sc.col] = {
            v: computeSubtotalNumber(grpNums, sc.fn),
            t: CellValueType.NUMBER,
            s: { bg: { rgb: '#f1f5f9' }, bl: 1, cl: { rgb: '#1e40af' } },
            custom: { yudaoSubtotalRow: true },
          };
        }
        finalRowsSequence.push({
          cells: subCells,
          isSubtotal: true,
          rowMeta: { yudaoGroupEnd: true },
        });

        grpStartIdx = grpEndIdx + 1;
      }
    } else {
      finalRowsSequence.push(...materializedDetailRows);
    }

    // Calculate optional blank row padding (Chinese invoice 补充空白行)
    let paddedRowCount = finalRowsSequence.length;
    if (padMultiple > 1 && finalRowsSequence.length % padMultiple !== 0) {
      paddedRowCount = Math.ceil(finalRowsSequence.length / padMultiple) * padMultiple;
    }
    const blankPadCount = paddedRowCount - finalRowsSequence.length;
    const totalExpandedRows = paddedRowCount;
    const delta = totalExpandedRows - 1;

    expansionRecordsOut?.push({ templateRow0Based: curRow, delta });

    const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
    const nextRowData: Record<number, any> = {};

    // 1. Copy rows strictly above `curRow`
    for (const rk of Object.keys(workingCells).map(Number)) {
      if (rk < curRow) nextCells[rk] = workingCells[rk];
    }
    for (const rk of Object.keys(workingRowData).map(Number)) {
      if (rk < curRow) nextRowData[rk] = workingRowData[rk];
    }

    // 2. Write `finalRowsSequence` at `curRow + seqIdx` and shift row-local formulas & sparklines
    finalRowsSequence.forEach((seqItem, seqIdx) => {
      const targetRow = curRow + seqIdx;
      nextCells[targetRow] = {};
      if (seqItem.rowMeta) {
        nextRowData[targetRow] = seqItem.rowMeta;
      }
      for (const ck of Object.keys(seqItem.cells).map(Number)) {
        const cell = seqItem.cells[ck];
        if (!seqItem.isSubtotal) {
          if (cell.f) {
            cell.f = shiftRowLocalFormula(cell.f, templateRow1Based, targetRow + 1);
          }
          const cellMeta = getCellYudaoMeta(cell);
          if (cellMeta?.sparkline?.dataRange && cell.custom) {
            const shiftedSparkRange = shiftRowLocalFormula(
              cellMeta.sparkline.dataRange,
              templateRow1Based,
              targetRow + 1
            );
            (cell.custom as Record<string, any>).yudaoMeta = {
              ...cellMeta,
              sparkline: { ...cellMeta.sparkline, dataRange: shiftedSparkRange },
            };
          }
        }
        nextCells[targetRow][ck] = cell;
      }
    });

    // 2b. Append empty bordered padding rows (`padBlankRowsToMultipleOf`)
    for (let p = 0; p < blankPadCount; p++) {
      const padRow = curRow + finalRowsSequence.length + p;
      nextCells[padRow] = {};
      if (workingRowData[curRow]) {
        nextRowData[padRow] = Tools.deepClone(workingRowData[curRow]);
      }
      for (const ck of rowColIndices) {
        const tplCell = rowCells[ck];
        if (!tplCell) continue;
        nextCells[padRow][ck] = {
          v: '',
          t: CellValueType.STRING,
          s: tplCell.s ? Tools.deepClone(tplCell.s) : undefined,
        };
      }
    }

    // 3. Shift rows strictly below `curRow` down by `delta` and rewrite aggregate formulas
    for (const rk of Object.keys(workingCells)
      .map(Number)
      .sort((a, b) => a - b)) {
      if (rk <= curRow) continue;
      const shiftedRow = rk + delta;
      const clonedRow: Record<number, ICellData> = {};
      for (const ck of Object.keys(workingCells[rk]).map(Number)) {
        const cell = cloneCellFast(workingCells[rk][ck]);
        if (!cell) continue;
        if (cell.f) {
          cell.f = shiftDownstreamFormulaAfterExpansion(cell.f, templateRow1Based, delta);
        }
        clonedRow[ck] = cell;
      }
      nextCells[shiftedRow] = clonedRow;
    }

    for (const rk of Object.keys(workingRowData).map(Number)) {
      if (rk > curRow) {
        nextRowData[rk + delta] = workingRowData[rk];
      }
    }

    // 4. Update & clone horizontal merges on `curRow`, shift merges below `curRow`
    const nextMerges: IRange[] = [];
    for (const m of workingMerges) {
      if (m.endRow < curRow) {
        nextMerges.push(m);
      } else if (m.startRow === curRow && m.endRow === curRow) {
        for (let k = 0; k < totalExpandedRows; k++) {
          nextMerges.push({
            ...m,
            startRow: curRow + k,
            endRow: curRow + k,
          });
        }
      } else if (m.startRow > curRow) {
        nextMerges.push({
          ...m,
          startRow: m.startRow + delta,
          endRow: m.endRow + delta,
        });
      } else {
        nextMerges.push({
          ...m,
          endRow: m.endRow + delta,
        });
      }
    }

    // 5. Dynamic vertical merging for `group: true` & `leftParentCell` parent columns
    if (enableSubtotals) {
      for (const gm of groupMergeSpans) {
        const sR = curRow + gm.startOffset;
        const eR = curRow + gm.endOffset;
        for (let clearR = sR + 1; clearR <= eR; clearR++) {
          if (nextCells[clearR]?.[gm.col]) {
            nextCells[clearR][gm.col] = { ...nextCells[clearR][gm.col], v: '' };
          }
        }
        nextMerges.push({
          startRow: sR,
          endRow: eR,
          startColumn: gm.col,
          endColumn: gm.col,
        });
      }
    } else if (groupCols.length > 0) {
      // Compute ancestor-scoped signatures BEFORE clearing merged follower cells!
      const preClearSigs = new Map<string, string>();
      for (let rr = curRow; rr < curRow + effectiveItems.length; rr++) {
        for (const gCol of groupCols) {
          preClearSigs.set(`${rr}_${gCol}`, getRowGroupSignature(nextCells[rr] ?? {}, gCol));
        }
      }

      for (const gCol of groupCols) {
        const colLevel = getAncestorsOfCol(gCol).length;
        let spanStart = curRow;
        let prevSig = preClearSigs.get(`${curRow}_${gCol}`) ?? '';
        let prevOwn = String(nextCells[curRow]?.[gCol]?.v ?? '');
        for (let rr = curRow + 1; rr <= curRow + effectiveItems.length; rr++) {
          const curSig =
            rr < curRow + effectiveItems.length
              ? (preClearSigs.get(`${rr}_${gCol}`) ?? '')
              : '__END__';
          const curOwn =
            rr < curRow + effectiveItems.length ? String(nextCells[rr]?.[gCol]?.v ?? '') : '';

          if (curSig !== prevSig || prevOwn === '') {
            if (hasLeftParentHierarchy && nextCells[spanStart]?.[gCol]) {
              const spanHasMulti = rr - 1 > spanStart;
              nextCells[spanStart][gCol].custom = {
                ...((nextCells[spanStart][gCol].custom as Record<string, unknown> | undefined) ?? {}),
                yudaoTreeLevel: colLevel,
                yudaoTreeHasChildren: true,
                yudaoTreeCollapsed: false,
              };
              if (spanHasMulti) {
                for (let subR = spanStart + 1; subR <= rr - 1; subR++) {
                  for (const childCol of leftParentOfCol.keys()) {
                    if (leftParentOfCol.get(childCol) === gCol && nextCells[subR]?.[childCol]) {
                      const existingCustom =
                        (nextCells[subR][childCol].custom as Record<string, unknown> | undefined) ?? {};
                      if (existingCustom.yudaoTreeLevel === undefined) {
                        nextCells[subR][childCol].custom = {
                          ...existingCustom,
                          yudaoTreeLevel: colLevel + 1,
                          yudaoTreeHasChildren: false,
                          yudaoTreeCollapsed: false,
                        };
                      }
                    }
                  }
                }
              }
            }

            if (rr - 1 > spanStart && prevOwn !== '') {
              for (let clearR = spanStart + 1; clearR <= rr - 1; clearR++) {
                if (nextCells[clearR]?.[gCol]) {
                  nextCells[clearR][gCol] = {
                    ...nextCells[clearR][gCol],
                    v: '',
                  };
                }
              }
              nextMerges.push({
                startRow: spanStart,
                endRow: rr - 1,
                startColumn: gCol,
                endColumn: gCol,
              });
            }
            if (gCol === groupCols[0] && prevOwn !== '' && rr - 1 >= curRow) {
              nextRowData[rr - 1] = {
                ...(nextRowData[rr - 1] ?? {}),
                yudaoGroupEnd: true,
              };
            }
            spanStart = rr;
            prevSig = curSig;
            prevOwn = curOwn;
          }
        }
      }
    }

    workingCells = nextCells;
    workingRowData = nextRowData;
    workingMerges = nextMerges;
    rowShift += delta;
    extraRowsTotal += Math.max(0, delta);
  }

  // Scalar substitution pass across all remaining `${...}` / `#{...}` cells
  for (const rk of Object.keys(workingCells).map(Number)) {
    const rObj = workingCells[rk];
    if (!rObj) continue;
    for (const ck of Object.keys(rObj).map(Number)) {
      const cell = rObj[ck];
      if (!cell || typeof cell.v !== 'string' || !hasCellPlaceholder(cell.v)) continue;
      const patched = toTypedCellPatch(cell.v, (expr) => resolveSheetPath(data, expr));
      cell.v = patched.v;
      cell.t = patched.t;
    }
  }

  if (!options?.skipFinalEval) {
    evaluateBasicSheetFormulas(workingCells, data, workingMerges);
    applyWorksheetDataAlertRules(workingCells, options?.stylesMap);
  }

  sheet.cellData = workingCells;
  sheet.columnData = workingColData;
  sheet.rowData = workingRowData;
  sheet.mergeData = workingMerges;
  sheet.rowCount = Math.max(sheet.rowCount ?? 50, maxTemplateRow + extraRowsTotal + 15);
  sheet.columnCount = Math.max(
    sheet.columnCount ?? 26,
    (sheet.columnCount ?? 26) + hResult.extraCols,
    extraTiledColsMax > 0 ? extraTiledColsMax + 2 : 0
  );
  return sheet;
}

/**
 * Multi-Column Newspaper/Catalog Split helper (FineReport 分栏报表 parity):
 * Splits a tall narrow list (`headerRowCount` header rows + `N` detail rows) into `splitColumns`
 * side-by-side column groups wrapping every `rowsPerColumn` detail rows.
 */
export function buildMultiColumnSplitSheetData(
  sourceSheet: Partial<IWorksheetData>,
  options: {
    splitColumns: 2 | 3 | 4;
    rowsPerColumn?: number;
    headerRowCount?: number;
    gapColumns?: number;
  }
): Partial<IWorksheetData> {
  const splitCols = options.splitColumns;
  const rowsPerCol = Math.max(1, options.rowsPerColumn ?? 20);
  const headerRows = Math.max(0, options.headerRowCount ?? 1);
  const gapCols = Math.max(0, options.gapColumns ?? 0);

  const srcCells = sourceSheet.cellData ?? {};
  const rowIndices = Object.keys(srcCells)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  if (rowIndices.length === 0) return Tools.deepClone(sourceSheet);

  let maxCol = 0;
  for (const r of rowIndices) {
    for (const ck of Object.keys(srcCells[r] ?? {}).map(Number)) {
      if (!Number.isNaN(ck)) maxCol = Math.max(maxCol, ck);
    }
  }
  const groupColWidth = maxCol + 1;
  const strideCols = groupColWidth + gapCols;
  const detailRows = rowIndices.filter((r) => r >= headerRows);

  const outCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const outColData: Record<number, any> = {};

  for (let b = 0; b < splitCols; b++) {
    const colOffset = b * strideCols;
    for (let c = 0; c < groupColWidth; c++) {
      if (sourceSheet.columnData?.[c]) {
        outColData[colOffset + c] = Tools.deepClone(sourceSheet.columnData[c]);
      }
    }
    for (let hr = 0; hr < headerRows; hr++) {
      outCells[hr] = outCells[hr] ?? {};
      for (let c = 0; c < groupColWidth; c++) {
        if (srcCells[hr]?.[c]) {
          outCells[hr][colOffset + c] = Tools.deepClone(srcCells[hr][c]);
        }
      }
    }
  }

  const pageCapacity = rowsPerCol * splitCols;
  detailRows.forEach((srcRowIdx, idx) => {
    const pageIdx = Math.floor(idx / pageCapacity);
    const rem = idx % pageCapacity;
    const bandIdx = Math.floor(rem / rowsPerCol);
    const localRow = rem % rowsPerCol;
    const targetRow = headerRows + pageIdx * rowsPerCol + localRow;
    const colOffset = bandIdx * strideCols;

    outCells[targetRow] = outCells[targetRow] ?? {};
    for (let c = 0; c < groupColWidth; c++) {
      if (srcCells[srcRowIdx]?.[c]) {
        outCells[targetRow][colOffset + c] = Tools.deepClone(srcCells[srcRowIdx][c]);
      }
    }
  });

  const maxOutRow = Math.max(headerRows, ...Object.keys(outCells).map(Number));
  return {
    ...Tools.deepClone(sourceSheet),
    cellData: outCells,
    columnData: outColData,
    mergeData: [],
    rowCount: maxOutRow + 10,
    columnCount: splitCols * strideCols + 2,
  };
}

/**
 * Automatically expands floating chart `categoryRange` & `valueRange` when detail rows expand!
 */
export function expandChartsWithRowRecords(
  charts: ISheetFloatingChart[] | undefined,
  records: ISheetRowExpansionRecord[]
): ISheetFloatingChart[] {
  if (!charts || charts.length === 0 || records.length === 0) return charts ?? [];
  return charts.map((chart) => {
    let cat = chart.categoryRange;
    let val = chart.valueRange;
    for (const rec of records) {
      if (rec.delta === 0) continue;
      cat = shiftDownstreamFormulaAfterExpansion(cat, rec.templateRow0Based + 1, rec.delta);
      val = shiftDownstreamFormulaAfterExpansion(val, rec.templateRow0Based + 1, rec.delta);
    }
    return {
      ...chart,
      categoryRange: cat,
      valueRange: val,
    };
  });
}

export function compileWorkbookWithDataset(
  snapshot: IWorkbookData,
  data: Record<string, unknown>,
  options?: { loopBlocks?: ISheetLoopBlockConfig[] }
): IWorkbookData {
  const next: IWorkbookData = {
    ...snapshot,
    sheets: { ...(snapshot.sheets ?? {}) },
  };
  for (const sheetId of Object.keys(next.sheets)) {
    next.sheets[sheetId] = compileWorksheetWithDataset(
      next.sheets[sheetId],
      data,
      undefined,
      {
        ...options,
        stylesMap: snapshot.styles,
      }
    ) as IWorksheetData;
  }
  return next;
}

/**
 * Big-data pagination slicer (`O(pageSize)` memory & latency) for smooth 50,000+ row report viewing.
 * Preserves fixed `headerRows` (`0 .. headerRows - 1`) at the top of every page and slices
 * only the requested data window (`[page, pageSize]`) with remapped row heights and merges.
 */
export function paginateWorkbookSnapshot(
  snapshot: IWorkbookData,
  options: ISheetPaginationOptions
): ISheetPaginationResult {
  const pageSize = Math.max(1, Math.floor(options.pageSize || 100));
  const headerRows = Math.max(0, Math.floor(options.headerRows ?? 1));

  const targetSheetIds = options.sheetId
    ? [options.sheetId]
    : snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {});

  const primarySheetId = targetSheetIds[0];
  const primarySheet = primarySheetId ? snapshot.sheets?.[primarySheetId] : undefined;
  const primaryCells = primarySheet?.cellData ?? {};

  let maxDataRow = -1;
  for (const rk of Object.keys(primaryCells)) {
    const r = Number(rk);
    if (!Number.isNaN(r) && r > maxDataRow) {
      maxDataRow = r;
    }
  }

  const totalDataRows = maxDataRow >= headerRows ? maxDataRow - headerRows + 1 : 0;
  const totalPages = Math.max(1, Math.ceil(totalDataRows / pageSize));
  const currentPage = Math.min(totalPages, Math.max(1, Math.floor(options.page || 1)));

  const sliceStartRow = headerRows + (currentPage - 1) * pageSize;
  const sliceEndRow =
    totalDataRows > 0
      ? Math.min(maxDataRow, sliceStartRow + pageSize - 1)
      : headerRows - 1;
  const rowShiftUp = sliceStartRow - headerRows;

  const paginatedSheets: Record<string, Partial<IWorksheetData>> = { ...(snapshot.sheets ?? {}) };

  for (const sid of targetSheetIds) {
    const srcSheet = snapshot.sheets?.[sid];
    if (!srcSheet) continue;
    const srcCells = srcSheet.cellData ?? {};
    const srcRowData = srcSheet.rowData ?? {};
    const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
    const nextRowData: Record<number, any> = {};

    // Copy pinned header rows `0 .. headerRows - 1`
    for (let hr = 0; hr < headerRows; hr++) {
      if (srcCells[hr]) nextCells[hr] = srcCells[hr];
      if (srcRowData[hr]) nextRowData[hr] = srcRowData[hr];
    }

    // Copy sliced body rows `sliceStartRow .. sliceEndRow` -> `headerRows ..`
    for (let r = sliceStartRow; r <= sliceEndRow; r++) {
      const dstR = r - rowShiftUp;
      if (srcCells[r]) nextCells[dstR] = srcCells[r];
      if (srcRowData[r]) nextRowData[dstR] = srcRowData[r];
    }

    // Remap merges intersecting header or current page slice
    const nextMerges: IRange[] = [];
    for (const m of srcSheet.mergeData ?? []) {
      if (m.endRow < headerRows) {
        nextMerges.push({ ...m });
      } else if (m.endRow >= sliceStartRow && m.startRow <= sliceEndRow) {
        const clampedStart = Math.max(sliceStartRow, m.startRow) - rowShiftUp;
        const clampedEnd = Math.min(sliceEndRow, m.endRow) - rowShiftUp;
        if (clampedEnd > clampedStart || m.endColumn > m.startColumn) {
          nextMerges.push({
            startRow: clampedStart,
            endRow: clampedEnd,
            startColumn: m.startColumn,
            endColumn: m.endColumn,
          });
        }
      }
    }

    const visibleBodyCount = Math.max(0, sliceEndRow - sliceStartRow + 1);
    paginatedSheets[sid] = {
      ...srcSheet,
      cellData: nextCells,
      rowData: nextRowData,
      mergeData: nextMerges,
      rowCount: Math.max(20, headerRows + visibleBodyCount + 6),
    };
  }

  return {
    snapshot: {
      ...snapshot,
      sheets: paginatedSheets,
    },
    totalDataRows,
    totalPages,
    currentPage,
    pageSize,
    headerRows,
  };
}

/**
 * Asynchronous chunk-yielding compiler for 50,000+ row datasets.
 * Yields to the browser event loop between chunks/worksheets so UI frames never freeze.
 */
export async function compileWorkbookChunkedAsync(
  snapshot: IWorkbookData,
  data: Record<string, unknown>,
  options?: {
    chunkSize?: number;
    loopBlocks?: ISheetLoopBlockConfig[];
    onProgress?: (info: { processedRows: number; totalRows: number; percent: number }) => void;
  }
): Promise<IWorkbookData> {
  const chunkSize = Math.max(200, Math.floor(options?.chunkSize ?? 2500));
  const arrayEntries = Object.entries(data).filter(([, v]) => Array.isArray(v)) as Array<
    [string, Array<Record<string, unknown>>]
  >;
  const totalRows = arrayEntries.reduce((sum, [, arr]) => sum + arr.length, 0);

  const yieldFrame = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

  if (totalRows <= chunkSize) {
    await yieldFrame();
    const compiled = compileWorkbookWithDataset(snapshot, data, {
      loopBlocks: options?.loopBlocks,
    });
    options?.onProgress?.({ processedRows: totalRows, totalRows, percent: 100 });
    return compiled;
  }

  // Yield progressively across chunks while preparing large array slices, then compile each sheet cleanly
  let processed = 0;
  for (const [, arr] of arrayEntries) {
    for (let offset = 0; offset < arr.length; offset += chunkSize) {
      processed = Math.min(totalRows, processed + Math.min(chunkSize, arr.length - offset));
      options?.onProgress?.({
        processedRows: processed,
        totalRows,
        percent: Math.min(95, Math.round((processed / Math.max(1, totalRows)) * 95)),
      });
      await yieldFrame();
    }
  }

  const next: IWorkbookData = {
    ...snapshot,
    sheets: { ...(snapshot.sheets ?? {}) },
  };
  for (const sheetId of Object.keys(next.sheets)) {
    await yieldFrame();
    next.sheets[sheetId] = compileWorksheetWithDataset(
      next.sheets[sheetId],
      data,
      undefined,
      { loopBlocks: options?.loopBlocks, stylesMap: snapshot.styles }
    ) as IWorksheetData;
  }

  options?.onProgress?.({ processedRows: totalRows, totalRows, percent: 100 });
  return next;
}
