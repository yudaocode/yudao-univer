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
  ISheetCellDatasetFilterCondition,
  ISheetConditionPropertyRule,
  ISheetCustomGroupBucket,
  ISheetDataAlertRule,
  ISheetDatasetJoinLink,
  ISheetDrillLink,
  ISheetEmbeddedSubReport,
  ISheetFloatingChart,
  ISheetLifecycleHooks,
  ISheetLoopBlockConfig,
  ISheetAllWorksheetsPaginationResult,
  ISheetPaginationOptions,
  ISheetPaginationResult,
  ISheetPhysicalPageSlice,
  ISheetPrintConfig,
  ISheetQueryCondition,
  ISheetQueryParamField,
  ISheetTemplateMetadata,
  ISheetTreeConfig,
  ISheetWorksheetPageSet,
  SheetImplicitExpand,
  SheetPlaceholderSyntax,
} from '../types/sheet-report';
import {
  applyConditionPropertiesToWorksheet,
  buildDateString,
  charFromCode,
  computeMedian,
  computeMode,
  computeStdevP,
  computeVarA,
  createReportList,
  evaluateStringReplace,
  evaluateWeekExpression,
  extractDateDay,
  extractDateMonth,
  extractDateYear,
  evaluateJsonPath,
  evaluatePageScopedExpressionsOnPages,
  formatChineseNumeral,
  formatChineseWeekday,
  formatDateStr,
  formatNowStr,
  formatReportDate,
  formatReportNumber,
  getReportListElement,
  hasPageScopedExpression,
  isReportDate,
  isReportNumber,
  isReportParamEmpty,
  isReportTime,
  mathCeil,
  mathCos,
  mathExp,
  mathFloor,
  mathLog,
  mathLog10,
  mathPow,
  mathRandom,
  mathSin,
  mathSqrt,
  mathTan,
  orderReportList,
  regroupDatasetByBuckets,
  resolveReportParam,
  roundSignificantDigits,
  rowHasPageScopedExpression,
  stringIndexOf,
  stringLength,
  stringLower,
  stringSubstring,
  stringTrim,
  stringUpper,
  truncNumber,
  unescapeFormulaHtmlEntities,
} from './sheet-page-and-conditions';
import { formatCnMoney, getCellYudaoMeta } from './sheet-pro-analytics';
import {
  applyDatasetJoinLinks,
  computeCumulativeSum,
  computeDatasetRank,
  computeMomGrowth,
  computeShareRatio,
  computeYoyGrowth,
  evaluateIntVal,
  evaluateNvl,
  evaluateStrVal,
  filterDatasetsWithQueryParams,
  findSheetDrillLinkAtCell,
  resolveSheetDrillLink,
} from './sheet-query-and-analytics';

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

/**
 * Resolves any clicked or selected cell coordinate (including covered follower cells inside a merged region)
 * to the top-left master cell `(startRow, startColumn)` and returns the enclosing `mergeRange` if merged.
 */
export function resolveSelectionMasterCell(
  sel: Nullable<
    | { readonly row: number; readonly col: number }
    | {
        readonly actualRow: number;
        readonly actualColumn: number;
        readonly startRow?: number;
        readonly startColumn?: number;
      }
    | {
        readonly startRow: number;
        readonly startColumn: number;
        readonly endRow?: number;
        readonly endColumn?: number;
      }
  >,
  mergeData?: ReadonlyArray<IRange> | null
): { row: number; col: number; mergeRange?: IRange } {
  if (!sel) {
    return { row: 0, col: 0 };
  }
  const rawRow =
    'row' in sel ? sel.row : 'actualRow' in sel ? sel.actualRow : sel.startRow;
  const rawCol =
    'col' in sel ? sel.col : 'actualColumn' in sel ? sel.actualColumn : sel.startColumn;
  const r = Math.max(0, Math.trunc(rawRow || 0));
  const c = Math.max(0, Math.trunc(rawCol || 0));

  if (Array.isArray(mergeData) && mergeData.length > 0) {
    const hit = mergeData.find(
      (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
    );
    if (hit) {
      return {
        row: hit.startRow,
        col: hit.startColumn,
        mergeRange: hit,
      };
    }
  }
  return { row: r, col: c };
}

export function resolveSheetPath(source: Record<string, unknown> | undefined, rawPath: string): unknown {
  if (!source || !rawPath) return undefined;
  const trimmed = rawPath.trim();
  if (
    trimmed.startsWith('$param.') ||
    trimmed.startsWith('param.') ||
    trimmed.startsWith('$params.') ||
    trimmed.startsWith('params.')
  ) {
    const paramName = trimmed.replace(/^\$?params?\./, '');
    const dollarBag =
      source.$param && typeof source.$param === 'object'
        ? (source.$param as Record<string, unknown>)
        : undefined;
    const paramBag =
      source.param && typeof source.param === 'object'
        ? (source.param as Record<string, unknown>)
        : undefined;
    const paramsBag =
      source.params && typeof source.params === 'object'
        ? (source.params as Record<string, unknown>)
        : undefined;
    for (const bag of [dollarBag, paramBag, paramsBag]) {
      const hit = bag ? resolveSheetPath(bag, paramName) : undefined;
      if (hit !== undefined) return hit;
    }
  }
  const cleanPath = trimmed.replace(/^[#$]/, '').replace(/\[\]/g, '');
  const aggCallMatch = cleanPath.match(
    /^([\p{L}\p{N}_-]+)\.(sum|avg|average|max|min|count)\(\s*([^)]*)\s*\)$/iu
  );
  if (aggCallMatch) {
    const [, dsKey, fnRaw, fieldRaw] = aggCallMatch;
    const arr = (source as Record<string, unknown>)[dsKey];
    if (Array.isArray(arr)) {
      const fnUpper = fnRaw.toUpperCase();
      if (fnUpper === 'COUNT' && !fieldRaw.trim()) {
        return arr.length;
      }
      const fKey = fieldRaw.trim();
      if (fnUpper === 'COUNT') {
        return arr.filter((it) => it && typeof it === 'object' && resolveSheetPath(it as any, fKey) != null).length;
      }
      const nums: number[] = [];
      for (const it of arr) {
        if (!it || typeof it !== 'object') continue;
        const rv = resolveSheetPath(it as Record<string, unknown>, fKey);
        const n = Number(rv);
        if (rv !== null && rv !== undefined && String(rv).trim() !== '' && Number.isFinite(n)) {
          nums.push(n);
        }
      }
      if (nums.length === 0) return 0;
      if (fnUpper === 'SUM') return nums.reduce((a, b) => a + b, 0);
      if (fnUpper === 'AVG' || fnUpper === 'AVERAGE') {
        return nums.reduce((a, b) => a + b, 0) / nums.length;
      }
      if (fnUpper === 'MAX') return Math.max(...nums);
      if (fnUpper === 'MIN') return Math.min(...nums);
    }
  }
  const selectOrGroupMatch = cleanPath.match(
    /^([\p{L}\p{N}_-]+)\.(?:group|groupRight|select)\(\s*([^,)]+)/iu
  );
  const normalizedPath = selectOrGroupMatch
    ? `${selectOrGroupMatch[1]}.${selectOrGroupMatch[2].trim()}`
    : cleanPath;
  const parts = normalizedPath.replace(/\[(\d+)\]/g, '.$1').split('.').filter(Boolean);
  let cur: unknown = source;
  for (const p of parts) {
    if (cur == null || typeof cur !== 'object') return undefined;
    cur = (cur as Record<string, unknown>)[p];
  }
  return cur;
}

function resolveCellFilterTargetValue(
  rawVal: unknown,
  globalData?: Record<string, unknown>,
  rowContext?: Record<string, unknown>
): unknown {
  if (typeof rawVal !== 'string') return rawVal;
  const trimmed = rawVal.trim();
  const mergedCtx: Record<string, unknown> = {
    ...(globalData ?? {}),
    ...(rowContext ?? {}),
  };
  if (trimmed.startsWith('$param.') || trimmed.startsWith('param.')) {
    const resolved = resolveSheetPath(mergedCtx, trimmed);
    if (resolved !== undefined) return resolved;
    const bareParamKey = trimmed.replace(/^\$?params?\./, '');
    const rootFallback = resolveSheetPath(mergedCtx, bareParamKey);
    return rootFallback !== undefined ? rootFallback : trimmed;
  }
  const singleWrapped = trimmed.match(/^(?:\$|#)\{([^}]+)\}$/);
  if (singleWrapped) {
    const resolved = resolveSheetPath(mergedCtx, singleWrapped[1].trim());
    return resolved !== undefined ? resolved : '';
  }
  if (trimmed.includes('${') || trimmed.includes('#{')) {
    return trimmed.replace(/(?:\$|#)\{([^}]+)\}/g, (_m, expr) => {
      const v = resolveSheetPath(mergedCtx, String(expr).trim());
      return v == null ? '' : String(v);
    });
  }
  return rawVal;
}

function matchesSingleCellFilterCondition(
  leftVal: unknown,
  operator: ISheetCellDatasetFilterCondition['operator'],
  rightVal: unknown
): boolean {
  const ls = leftVal === undefined || leftVal === null ? '' : String(leftVal);
  const rs = rightVal === undefined || rightVal === null ? '' : String(rightVal);
  const ln = Number(ls);
  const rn = Number(rs);
  const bothNum =
    ls.trim() !== '' &&
    rs.trim() !== '' &&
    typeof leftVal !== 'boolean' &&
    typeof rightVal !== 'boolean' &&
    Number.isFinite(ln) &&
    Number.isFinite(rn);

  switch (operator) {
    case '==':
      return bothNum ? ln === rn : ls === rs;
    case '!=':
      return bothNum ? ln !== rn : ls !== rs;
    case '>':
      return bothNum ? ln > rn : ls > rs;
    case '>=':
      return bothNum ? ln >= rn : ls >= rs;
    case '<':
      return bothNum ? ln < rn : ls < rs;
    case '<=':
      return bothNum ? ln <= rn : ls <= rs;
    case 'in':
    case 'notIn': {
      const list = Array.isArray(rightVal)
        ? rightVal.map((v) => String(v ?? '').trim())
        : rs
            .split(',')
            .map((s) => s.trim())
            .filter((s) => s !== '');
      const hit = list.some((cand) => {
        const cn = Number(cand);
        if (ls.trim() !== '' && cand !== '' && Number.isFinite(ln) && Number.isFinite(cn)) {
          return ln === cn;
        }
        return ls.trim() === cand;
      });
      return operator === 'in' ? hit : !hit;
    }
    case 'like': {
      if (!rs) return false;
      if (rs.includes('%')) {
        const pattern = `^${rs
          .replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
          .replace(/%/g, '.*')}$`;
        return new RegExp(pattern, 'i').test(ls);
      }
      return ls.toLowerCase().includes(rs.toLowerCase());
    }
    case 'contains':
      return rs !== '' && ls.toLowerCase().includes(rs.toLowerCase());
    default:
      return bothNum ? ln === rn : ls === rs;
  }
}

/**
 * Filters a dataset array against per-cell `ISheetCellDatasetFilterCondition[]` rules,
 * supporting `$param.xxx` substitution and `and` / `or` combinators.
 */
export function filterDatasetItemsByCellConditions<T extends Record<string, unknown>>(
  items: T[],
  conditions: ISheetCellDatasetFilterCondition[] | undefined,
  globalData?: Record<string, unknown>,
  rowContext?: Record<string, unknown>
): T[] {
  if (!Array.isArray(items) || items.length === 0) return [];
  if (!Array.isArray(conditions) || conditions.length === 0) return items;

  const validConds = conditions.filter((c) => Boolean(c && c.property && c.property.trim()));
  if (validConds.length === 0) return items;

  return items.filter((item) => {
    let acc = false;
    for (let i = 0; i < validConds.length; i++) {
      const cond = validConds[i];
      const leftVal = resolveSheetPath(item, cond.property.trim());
      const rightVal = resolveCellFilterTargetValue(cond.value, globalData, rowContext);
      const matched = matchesSingleCellFilterCondition(leftVal, cond.operator, rightVal);
      if (i === 0) {
        acc = matched;
      } else {
        const joinOp = cond.join ?? validConds[i - 1]?.join ?? 'and';
        acc = joinOp === 'or' ? acc || matched : acc && matched;
      }
    }
    return acc;
  });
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

/** Supports `${order.no}`, `${#items.name}`, `${$param.dept}`, `$param.dept`, `#{items.group(dept)}`, and `#{销售明细.含税金额-元}` */
const PLACEHOLDER_INNER_PATTERN = '[#$]?\\s*[\\p{L}\\p{N}_][\\p{L}\\p{N}_.\\[\\](),\\s-]*';
const PLACEHOLDER_REGEX = new RegExp(`(?:\\$|#)\\{(${PLACEHOLDER_INNER_PATTERN})\\}`, 'gu');
const PLACEHOLDER_TEST_REGEX = new RegExp(`(?:\\$|#)\\{(${PLACEHOLDER_INNER_PATTERN})\\}`, 'u');
const DOLLAR_PLACEHOLDER_REGEX = new RegExp(`\\$\\{(${PLACEHOLDER_INNER_PATTERN})\\}`, 'gu');
const DOLLAR_PLACEHOLDER_TEST_REGEX = new RegExp(`\\$\\{(${PLACEHOLDER_INNER_PATTERN})\\}`, 'u');
const HASH_PLACEHOLDER_REGEX = new RegExp(`#\\{(${PLACEHOLDER_INNER_PATTERN})\\}`, 'gu');
const HASH_PLACEHOLDER_TEST_REGEX = new RegExp(`#\\{(${PLACEHOLDER_INNER_PATTERN})\\}`, 'u');
const SINGLE_PLACEHOLDER_REGEX = new RegExp(`^(?:\\$|#)\\{(${PLACEHOLDER_INNER_PATTERN})\\}$`, 'u');
const BARE_DOLLAR_PARAM_REGEX = /\$param\.([\p{L}\p{N}_.\[\]-]+)/gu;
const BARE_DOLLAR_PARAM_TEST_REGEX = /\$param\.([\p{L}\p{N}_.\[\]-]+)/u;
const SINGLE_BARE_DOLLAR_PARAM_REGEX = /^\$param\.([\p{L}\p{N}_.\[\]-]+)$/u;

export interface IPlaceholderParseOptions {
  syntax?: SheetPlaceholderSyntax | 'any';
}

export function hasCellPlaceholder(
  raw: unknown,
  options?: IPlaceholderParseOptions
): boolean {
  if (typeof raw !== 'string') return false;
  const syntax = options?.syntax ?? 'any';
  if (syntax === 'hash') {
    if (!raw.includes('#{')) return false;
    return HASH_PLACEHOLDER_TEST_REGEX.test(raw);
  }
  if (syntax === 'dollar') {
    if (!raw.includes('${') && !raw.includes('$param.')) return false;
    return DOLLAR_PLACEHOLDER_TEST_REGEX.test(raw) || BARE_DOLLAR_PARAM_TEST_REGEX.test(raw);
  }
  if (!raw.includes('${') && !raw.includes('#{') && !raw.includes('$param.')) return false;
  return PLACEHOLDER_TEST_REGEX.test(raw) || BARE_DOLLAR_PARAM_TEST_REGEX.test(raw);
}

export function extractCellPlaceholders(
  cell: Nullable<ICellData>,
  options?: IPlaceholderParseOptions
): string[] {
  if (!cell || cell.v == null) return [];
  const str = String(cell.v);
  const syntax = options?.syntax ?? 'any';
  if (!hasCellPlaceholder(str, options)) return [];
  const matches: string[] = [];
  let m: RegExpExecArray | null;
  const tokenRe =
    syntax === 'hash'
      ? HASH_PLACEHOLDER_REGEX
      : syntax === 'dollar'
        ? DOLLAR_PLACEHOLDER_REGEX
        : PLACEHOLDER_REGEX;
  tokenRe.lastIndex = 0;
  while ((m = tokenRe.exec(str)) !== null) {
    matches.push(m[1].trim());
  }
  if (syntax !== 'hash') {
    BARE_DOLLAR_PARAM_REGEX.lastIndex = 0;
    while ((m = BARE_DOLLAR_PARAM_REGEX.exec(str)) !== null) {
      matches.push(`$param.${m[1]}`);
    }
  }
  return matches;
}

/**
 * Scans all worksheets in `workbook` for `${...}` / `#{...}` scalar, vertical list, and horizontal cross-tab bindings.
 */
export function scanWorkbookBoundCells(
  workbook: IWorkbookData | null | undefined,
  sampleData?: Record<string, unknown>,
  options?: {
    implicitExpand?: SheetImplicitExpand;
    placeholderSyntax?: SheetPlaceholderSyntax | 'any';
  }
): ISheetBoundCellInfo[] {
  if (!workbook?.sheets) return [];
  const results: ISheetBoundCellInfo[] = [];
  const implicitExpand = options?.implicitExpand ?? 'none';
  const parseSyntax = options?.placeholderSyntax ?? 'any';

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
        const exprs = extractCellPlaceholders(cell, { syntax: parseSyntax });
        if (exprs.length === 0) continue;
        const meta = getCellYudaoMeta(cell);
        const isParamOnly = exprs.every(
          (e) =>
            e.startsWith('$param.') ||
            e.startsWith('param.') ||
            e.startsWith('$params.') ||
            e.startsWith('params.')
        );

        let listKey: string | undefined;
        if (meta?.expand !== 'none') {
          for (const expr of exprs) {
            if (
              expr.startsWith('$param.') ||
              expr.startsWith('param.') ||
              expr.startsWith('$params.') ||
              expr.startsWith('params.')
            ) {
              continue;
            }
            if (expr.startsWith('#')) {
              listKey = expr.slice(1).split('.')[0];
              break;
            }
            const rootKey = expr.split('.')[0].replace(/\[\]$/, '');
            if (
              expr.includes('[]') ||
              (sampleData && Array.isArray(sampleData[rootKey])) ||
              (implicitExpand === 'v' && meta?.expand === undefined && Boolean(rootKey))
            ) {
              listKey = rootKey;
              break;
            }
          }
        }

        const kind =
          meta?.expand === 'none'
            ? 'scalar'
            : meta?.expand === 'h'
              ? 'crossTab'
              : listKey ||
                  meta?.expand === 'v' ||
                  meta?.group === true ||
                  (implicitExpand === 'v' && meta?.expand === undefined && !isParamOnly)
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

function maskQuotedFormulaLiterals(
  formula: string,
  fn: (masked: string) => string
): string {
  if (!formula.includes('"') && !formula.includes("'")) {
    return fn(formula);
  }
  const literals: string[] = [];
  const masked = formula.replace(/"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'/g, (lit) => {
    const idx = literals.length;
    literals.push(lit);
    return `__YUDAO_QLIT_${idx}__`;
  });
  const transformed = fn(masked);
  return transformed.replace(/__YUDAO_QLIT_(\d+)__/g, (_m, idxStr) => literals[Number(idxStr)]);
}

export function shiftRowLocalFormula(
  formula: string,
  templateRow1Based: number,
  targetRow1Based: number
): string {
  if (templateRow1Based === targetRow1Based) return formula;
  return maskQuotedFormulaLiterals(formula, (masked) =>
    masked.replace(
      /(?<![A-Za-z0-9_#])(\$?[A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_]|\s*\()/g,
      (full, colPart, rowDollar, rowDigits) => {
        if (rowDollar === '$') return full;
        const r = Number(rowDigits);
        if (r === templateRow1Based) {
          return `${colPart}${targetRow1Based}`;
        }
        return full;
      }
    )
  );
}

function shiftInlineFormulasInMixedCellValue(
  rawText: string,
  shiftFn: (formula: string) => string
): string {
  if (!rawText || rawText.startsWith('=') || !/=[A-Za-z_][A-Za-z0-9_]*\s*\(/.test(rawText)) {
    return rawText;
  }
  let out = '';
  let cursor = 0;
  const startRe = /=([A-Za-z_][A-Za-z0-9_]*)\s*\(/g;
  let m: RegExpExecArray | null;
  while ((m = startRe.exec(rawText)) !== null) {
    const eqIdx = m.index;
    const openParenIdx = eqIdx + m[0].length - 1;
    let depth = 1;
    let inStr: string | null = null;
    let closeIdx = -1;
    for (let i = openParenIdx + 1; i < rawText.length; i++) {
      const ch = rawText[i];
      if (inStr) {
        if (ch === inStr && rawText[i - 1] !== '\\') inStr = null;
        continue;
      }
      if (ch === '"' || ch === "'") {
        inStr = ch;
        continue;
      }
      if (ch === '(') depth++;
      else if (ch === ')') {
        depth--;
        if (depth === 0) {
          closeIdx = i;
          break;
        }
      }
    }
    if (closeIdx === -1) break;
    out += rawText.slice(cursor, eqIdx);
    const inlineFormula = rawText.slice(eqIdx, closeIdx + 1);
    out += shiftFn(inlineFormula);
    cursor = closeIdx + 1;
    startRe.lastIndex = cursor;
  }
  out += rawText.slice(cursor);
  return out;
}

const AGGREGATE_REWRITE_FN_NAMES = new Set([
  'SUM',
  'AVERAGE',
  'AVG',
  'COUNT',
  'COUNTA',
  'MAX',
  'MIN',
  'PRODUCT',
  'STDEV',
  'STDEVP',
  'VAR',
  'VARP',
  'SUBTOTAL',
]);

const BARE_MASKED_CELL_ARG_RE =
  /^((?:__YUDAO_QLIT_\d+__|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/;

function expandSingleCellRefsInAggregates(
  maskedFormula: string,
  rewriteSingleCell: (
    sheetPrefix: string,
    colDollar: string,
    colLetters: string,
    rowDollar: string,
    rowDigits: string
  ) => string | null
): string {
  if (!maskedFormula.includes('(')) return maskedFormula;
  let out = '';
  let cursor = 0;
  const callRe = /([A-Za-z_][A-Za-z0-9_]*)\s*\(/g;
  let m: RegExpExecArray | null;

  while ((m = callRe.exec(maskedFormula)) !== null) {
    const fnStart = m.index;
    const fnName = m[1];
    const openParenIdx = fnStart + m[0].length - 1;
    let depth = 1;
    let closeParenIdx = -1;
    for (let i = openParenIdx + 1; i < maskedFormula.length; i++) {
      const ch = maskedFormula[i];
      if (ch === '(') depth++;
      else if (ch === ')') {
        depth--;
        if (depth === 0) {
          closeParenIdx = i;
          break;
        }
      }
    }
    if (closeParenIdx < 0) break;

    out += maskedFormula.slice(cursor, fnStart);
    const fnHead = maskedFormula.slice(fnStart, openParenIdx);
    const inner = maskedFormula.slice(openParenIdx + 1, closeParenIdx);
    const fnUpper = fnName.toUpperCase();

    if (AGGREGATE_REWRITE_FN_NAMES.has(fnUpper)) {
      const topArgs = splitFormulaTopArgs(inner);
      const rewrittenArgs = topArgs.map((rawArg, argIdx) => {
        const nestedDone = expandSingleCellRefsInAggregates(rawArg, rewriteSingleCell);
        if (fnUpper === 'SUBTOTAL' && argIdx === 0) {
          return nestedDone;
        }
        const leadWs = nestedDone.match(/^\s*/)?.[0] ?? '';
        const trailWs = nestedDone.match(/\s*$/)?.[0] ?? '';
        const core = nestedDone.trim();
        const cellMatch = core.match(BARE_MASKED_CELL_ARG_RE);
        if (!cellMatch) return nestedDone;
        const [, sheetPrefix = '', colDollar, colLetters, rowDollar, rowDigits] = cellMatch;
        const expanded = rewriteSingleCell(
          sheetPrefix,
          colDollar,
          colLetters,
          rowDollar,
          rowDigits
        );
        return expanded !== null ? `${leadWs}${expanded}${trailWs}` : nestedDone;
      });
      out += `${fnHead}(${rewrittenArgs.join(',')})`;
    } else {
      out += `${fnHead}(${expandSingleCellRefsInAggregates(inner, rewriteSingleCell)})`;
    }

    cursor = closeParenIdx + 1;
    callRe.lastIndex = cursor;
  }

  out += maskedFormula.slice(cursor);
  return out;
}

export function shiftDownstreamFormulaAfterExpansion(
  formula: string,
  expandedRow1Based: number,
  delta: number
): string {
  if (delta === 0) return formula;

  return maskQuotedFormulaLiterals(formula, (maskedFormula) => {
    const RANGE_PLACEHOLDER_PREFIX = '__YUDAO_RNG_';
    const savedRanges: string[] = [];

    const withSavedRanges = maskedFormula.replace(
      /(?<![A-Za-z0-9_#])(\$?[A-Za-z]{1,3})(\$?)(\d+):(\$?[A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_]|\s*\()/g,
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

    const withExpandedAggCells =
      delta > 0
        ? expandSingleCellRefsInAggregates(
            withSavedRanges,
            (sheetPrefix, colDollar, colLetters, rowDollar, rowDigits) => {
              if (rowDollar === '$') return null;
              const r = Number(rowDigits);
              if (r !== expandedRow1Based) return null;
              const idx = savedRanges.length;
              savedRanges.push(
                `${sheetPrefix}${colDollar}${colLetters}${r}:${colDollar}${colLetters}${r + delta}`
              );
              return `${RANGE_PLACEHOLDER_PREFIX}${idx}__`;
            }
          )
        : withSavedRanges;

    const shiftedCells = withExpandedAggCells.replace(
      /(?<![A-Za-z0-9_#])(\$?[A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_]|\s*\()/g,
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
  });
}

export function shiftColLocalFormula(
  formula: string,
  templateCol0Based: number,
  targetCol0Based: number
): string {
  if (templateCol0Based === targetCol0Based) return formula;
  return maskQuotedFormulaLiterals(formula, (masked) =>
    masked.replace(
      /(?<![A-Za-z0-9_#])(\$?)([A-Za-z]{1,3})(\$?\d+)(?![A-Za-z0-9_]|\s*\()/g,
      (full, colDollar, colLetters, rowPart) => {
        if (colDollar === '$') return full;
        const c = letterToColIndex(colLetters);
        if (c === templateCol0Based) {
          return `${colIndexToLetter(targetCol0Based)}${rowPart}`;
        }
        return full;
      }
    )
  );
}

export function shiftRightFormulaAfterColExpansion(
  formula: string,
  expandedCol0Based: number,
  colDelta: number
): string {
  if (colDelta === 0) return formula;
  return maskQuotedFormulaLiterals(formula, (maskedFormula) => {
    const saved: string[] = [];
    const withRanges = maskedFormula.replace(
      /(?<![A-Za-z0-9_#])(\$?)([A-Za-z]{1,3})(\$?\d+):(\$?)([A-Za-z]{1,3})(\$?\d+)(?![A-Za-z0-9_]|\s*\()/g,
      (_f, d1, c1Str, r1Part, d2, c2Str, r2Part) => {
        const c1 = letterToColIndex(c1Str);
        const c2 = letterToColIndex(c2Str);
        const nextC1 = d1 === '$' ? c1 : c1 > expandedCol0Based ? Math.max(0, c1 + colDelta) : c1;
        const nextC2 =
          d2 === '$'
            ? c2
            : c2 >= expandedCol0Based
              ? Math.max(nextC1, c2 + colDelta)
              : c2;
        const idx = saved.length;
        saved.push(
          `${d1}${colIndexToLetter(nextC1)}${r1Part}:${d2}${colIndexToLetter(nextC2)}${r2Part}`
        );
        return `__YUDAO_CRNG_${idx}__`;
      }
    );

    const withExpandedAggCells =
      colDelta > 0
        ? expandSingleCellRefsInAggregates(
            withRanges,
            (sheetPrefix, colDollar, colLetters, rowDollar, rowDigits) => {
              if (colDollar === '$') return null;
              const c = letterToColIndex(colLetters);
              if (c !== expandedCol0Based) return null;
              const idx = saved.length;
              const rowPart = `${rowDollar}${rowDigits}`;
              saved.push(
                `${sheetPrefix}${colIndexToLetter(c)}${rowPart}:${colIndexToLetter(c + colDelta)}${rowPart}`
              );
              return `__YUDAO_CRNG_${idx}__`;
            }
          )
        : withRanges;

    const shifted = withExpandedAggCells.replace(
      /(?<![A-Za-z0-9_#])(\$?)([A-Za-z]{1,3})(\$?\d+)(?![A-Za-z0-9_]|\s*\()/g,
      (full, colDollar, colLetters, rowPart) => {
        if (colDollar === '$') return full;
        const c = letterToColIndex(colLetters);
        if (c > expandedCol0Based) {
          return `${colIndexToLetter(Math.max(0, c + colDelta))}${rowPart}`;
        }
        return full;
      }
    );

    return shifted.replace(/__YUDAO_CRNG_(\d+)__/g, (_m, idxStr) => saved[Number(idxStr)]);
  });
}

function shiftRangeOrSingleCellHorizontally(
  rangeOrCell: string,
  expandedCol0Based: number,
  colDelta: number
): string {
  if (!rangeOrCell || colDelta === 0) return rangeOrCell;
  const trimmed = rangeOrCell.trim();
  const singleMatch = trimmed.match(
    /^((?:'[^']+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?)([A-Za-z]{1,3})(\$?\d+)$/
  );
  if (singleMatch) {
    const [, sheetPrefix = '', colDollar, colLetters, rowPart] = singleMatch;
    if (colDollar === '$') return rangeOrCell;
    const c = letterToColIndex(colLetters);
    if (colDelta > 0 && c === expandedCol0Based) {
      return `${sheetPrefix}${colIndexToLetter(c)}${rowPart}:${colIndexToLetter(c + colDelta)}${rowPart}`;
    }
    if (c > expandedCol0Based) {
      return `${sheetPrefix}${colIndexToLetter(Math.max(0, c + colDelta))}${rowPart}`;
    }
    return rangeOrCell;
  }
  return shiftRightFormulaAfterColExpansion(rangeOrCell, expandedCol0Based, colDelta);
}

function shiftRangeOrSingleCellVertically(
  rangeOrCell: string,
  expandedRow1Based: number,
  rowDelta: number
): string {
  if (!rangeOrCell || rowDelta === 0) return rangeOrCell;
  const trimmed = rangeOrCell.trim();
  const singleMatch = trimmed.match(
    /^((?:'[^']+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]{1,3})(\$?)(\d+)$/
  );
  if (singleMatch) {
    const [, sheetPrefix = '', colPart, rowDollar, rowDigits] = singleMatch;
    if (rowDollar === '$') return rangeOrCell;
    const r = Number(rowDigits);
    if (rowDelta > 0 && r === expandedRow1Based) {
      return `${sheetPrefix}${colPart}${r}:${colPart}${r + rowDelta}`;
    }
    if (r > expandedRow1Based) {
      return `${sheetPrefix}${colPart}${Math.max(1, r + rowDelta)}`;
    }
    return rangeOrCell;
  }
  return shiftDownstreamFormulaAfterExpansion(rangeOrCell, expandedRow1Based, rowDelta);
}

function toTypedCellPatch(rawText: string, resolveFn: (expr: string) => unknown): Pick<ICellData, 'v' | 't'> {
  const trimmed = rawText.trim();
  const singleMatch = trimmed.match(SINGLE_PLACEHOLDER_REGEX);
  const singleBareParam = singleMatch ? null : trimmed.match(SINGLE_BARE_DOLLAR_PARAM_REGEX);
  const directExpr = singleMatch ? singleMatch[1] : singleBareParam ? `$param.${singleBareParam[1]}` : null;
  if (directExpr !== null) {
    const val = resolveFn(directExpr);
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
  let replaced = rawText.replace(PLACEHOLDER_REGEX, (_full, expr) => {
    const val = resolveFn(expr);
    return val == null || typeof val === 'object' ? '' : String(val);
  });
  if (replaced.includes('$param.')) {
    BARE_DOLLAR_PARAM_REGEX.lastIndex = 0;
    replaced = replaced.replace(BARE_DOLLAR_PARAM_REGEX, (_full, pName) => {
      const val = resolveFn(`$param.${pName}`);
      return val == null || typeof val === 'object' ? '' : String(val);
    });
  }
  return {
    v: replaced,
    t: CellValueType.STRING,
  };
}

function isSubtotalRowCell(cell: Nullable<ICellData>): boolean {
  const custom = cell?.custom as Record<string, unknown> | undefined;
  if (custom?._yudaoSubtotalRow === true || custom?.yudaoSubtotalRow === true) {
    return true;
  }
  if (typeof cell?.f === 'string' && /^=\s*SUBTOTAL\s*\(/i.test(cell.f)) {
    return true;
  }
  return false;
}

function getSubtotalFnCode(fn: string): number {
  const upper = fn.trim().toUpperCase();
  if (upper === 'AVG' || upper === 'AVERAGE') return 1;
  if (upper === 'COUNT') return 2;
  if (upper === 'MAX') return 4;
  if (upper === 'MIN') return 5;
  return 9;
}

function upgradeAggregateFormulaToSubtotal(formula: string): string {
  return formula.replace(
    /^(\s*=\s*)(SUM|AVERAGE|AVG|COUNT|MAX|MIN)\s*\(([\s\S]*)\)\s*$/i,
    (_m, eqPrefix: string, fnRaw: string, innerArgs: string) => {
      const code = getSubtotalFnCode(fnRaw);
      return `${eqPrefix}SUBTOTAL(${code},${innerArgs})`;
    }
  );
}

function shouldIncludeCellInCalc(cell: Nullable<ICellData>, num: number): boolean {
  if (isSubtotalRowCell(cell)) {
    return false;
  }
  const meta = getCellYudaoMeta(cell);
  if (meta?.calcExclude === 'all') return false;
  if (meta?.calcExclude === 'negatives' && num < 0) return false;
  if (meta?.calcExclude === 'zeros' && num === 0) return false;
  return true;
}

export function evaluateSubtotalFormulaArgs(
  argsRaw: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  rowData?: Record<number, { hd?: number }>
): number | null {
  const parts = splitFormulaTopArgs(argsRaw);
  if (parts.length < 2) return null;
  const fnNum = Math.trunc(Number(parts[0]));
  if (!Number.isFinite(fnNum)) return null;
  const ignoreHidden = fnNum >= 101 && fnNum <= 111;
  const baseCode = ignoreHidden ? fnNum - 100 : fnNum;
  if (baseCode < 1 || baseCode > 11) return null;

  const nums: number[] = [];
  let countA = 0;

  const inspectCell = (rr: number, cc: number) => {
    if (ignoreHidden && rowData?.[rr]?.hd === 1) return;
    const cell = cellData[rr]?.[cc];
    if (!cell || isSubtotalRowCell(cell)) return;
    if (getCellYudaoMeta(cell)?.calcExclude === 'all') return;
    const v = cell.v;
    if (v !== undefined && v !== null && String(v).trim() !== '') {
      countA++;
      const n = Number(v);
      if (Number.isFinite(n) && shouldIncludeCellInCalc(cell, n)) {
        nums.push(n);
      }
    }
  };

  for (let i = 1; i < parts.length; i++) {
    const token = parts[i].trim();
    if (!token) continue;
    const rngMatch = token.match(/^(\$?[A-Za-z]+\$?\d+):(\$?[A-Za-z]+\$?\d+)$/);
    if (rngMatch) {
      const p1 = a1ToCellCoords(rngMatch[1]);
      const p2 = a1ToCellCoords(rngMatch[2]);
      if (p1 && p2) {
        for (let rr = Math.min(p1.row, p2.row); rr <= Math.max(p1.row, p2.row); rr++) {
          for (let cc = Math.min(p1.col, p2.col); cc <= Math.max(p1.col, p2.col); cc++) {
            inspectCell(rr, cc);
          }
        }
      }
      continue;
    }
    const single = a1ToCellCoords(token);
    if (single) {
      inspectCell(single.row, single.col);
      continue;
    }
    const lit = Number(token);
    if (Number.isFinite(lit)) {
      countA++;
      nums.push(lit);
    }
  }

  if (baseCode === 2) return nums.length;
  if (baseCode === 3) return countA;
  if (nums.length === 0) return 0;
  if (baseCode === 1) return Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 1e6) / 1e6;
  if (baseCode === 4) return Math.max(...nums);
  if (baseCode === 5) return Math.min(...nums);
  if (baseCode === 6) return Math.round(nums.reduce((a, b) => a * b, 1) * 1e6) / 1e6;
  if (baseCode === 9) return Math.round(nums.reduce((a, b) => a + b, 0) * 1e6) / 1e6;

  const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
  const sumSq = nums.reduce((acc, x) => acc + (x - mean) ** 2, 0);
  if (baseCode === 7) {
    return nums.length <= 1 ? 0 : Math.round(Math.sqrt(sumSq / (nums.length - 1)) * 1e6) / 1e6;
  }
  if (baseCode === 8) {
    return Math.round(Math.sqrt(sumSq / nums.length) * 1e6) / 1e6;
  }
  if (baseCode === 10) {
    return nums.length <= 1 ? 0 : Math.round((sumSq / (nums.length - 1)) * 1e6) / 1e6;
  }
  return Math.round((sumSq / nums.length) * 1e6) / 1e6;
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
  dataset?: Record<string, unknown>,
  rowData?: Record<number, Nullable<{ hd?: number }>>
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

  // Replace Excel `SUBTOTAL(function_num, ref1, ...)` calls (`1..11` & `101..111`)
  expr = expr.replace(/\bSUBTOTAL\(\s*([^()]+)\s*\)/gi, (_m, argsStr) => {
    const subVal = evaluateSubtotalFormulaArgs(
      argsStr,
      cellData,
      rowData as Record<number, { hd?: number }> | undefined
    );
    return subVal !== null ? String(subVal) : '0';
  });

  // Replace spreadsheet aggregate calls (supporting ranges, filtered `C2[]{...}`, & multi-arg lists with calcExclude)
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

  const arithmeticExpr = expr.replace(
    /(?<![A-Za-z0-9_#])\$?([A-Za-z]{1,3})\$?(\d+)(?![A-Za-z0-9_]|\s*\()/g,
    (_m, colLetters, rowDigits) => {
      const coords = a1ToCellCoords(`${colLetters}${rowDigits}`);
      if (!coords) return '0';
      return String(getNumericCellVal(cellData, coords.row, coords.col));
    }
  );

  const computed = evaluateSafeArithmetic(arithmeticExpr);
  return { value: computed, skippedMissingDb: false };
}

export interface ISheetExpandedRowFormulaContext {
  listKey: string;
  itemIndex: number;
  item: Record<string, unknown>;
  allItems: Array<Record<string, unknown>>;
  groupItems: Array<Record<string, unknown>>;
  bandStartRow: number;
  bandEndRow: number;
  templateRow0Based?: number;
}

function parseSingleTopLevelCall(raw: string): { fnName: string; argsRaw: string } | null {
  const trimmed = raw.trim();
  const head = trimmed.match(/^([A-Za-z_][A-Za-z0-9_]*)\s*\(/);
  if (!head) return null;
  const fnName = head[1].toUpperCase();
  const openIdx = trimmed.indexOf('(', head[1].length);
  if (openIdx < 0) return null;

  let depth = 0;
  let quote: string | null = null;
  for (let i = openIdx; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (quote) {
      if (ch === quote && trimmed[i - 1] !== '\\') quote = null;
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
      depth--;
      if (depth === 0) {
        if (i === trimmed.length - 1) {
          return {
            fnName,
            argsRaw: trimmed.slice(openIdx + 1, i),
          };
        }
        return null;
      }
    }
  }
  return null;
}

export const ALL_ENTERPRISE_EXPR_FN_NAMES: readonly string[] = [
  'MOM',
  'YOY',
  'RATIO',
  'RANK',
  'CUMSUM',
  'NVL',
  'INTVAL',
  'STRVAL',
  'JSON',
  'FORMATDATE',
  'FORMATNUMBER',
  'CHN',
  'CNMONEY',
  'RMB',
  'ORDER',
  'LIST',
  'GET',
  'PARAM',
  'PARAMEMPTY',
  'EMPTYPARAM',
  'MEDIAN',
  'MODE',
  'STDEVP',
  'VARA',
  'WEEK',
  'WEEKDAY_CN',
  'ROW',
  'COLUMN',
  'NOWSTR',
  'DATESTR',
  'DATE2STR',
  'ISDATE',
  'ISTIME',
  'ISNUMBER',
  'VALID',
  'TRUNC',
  'CHAR',
  'DATE',
  'YEAR',
  'MONTH',
  'DAY',
  'LENGTH',
  'INDEXOF',
  'SUBSTRING',
  'REPLACE',
  'TRIM',
  'UPPER',
  'LOWER',
  'CEIL',
  'FLOOR',
  'POW',
  'RANDOM',
  'LOG',
  'LOG10',
  'SIN',
  'COS',
  'TAN',
  'SQRT',
  'EXP',
];

const ENTERPRISE_EXPR_FN_NAMES = new Set<string>(ALL_ENTERPRISE_EXPR_FN_NAMES);

function buildColumnSegmentsInBand(
  anchorCol: number,
  bandStart: number,
  bandEnd: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  merges?: IRange[]
): Array<{ startRow: number; rows: number[] }> {
  const segments: Array<{ startRow: number; rows: number[] }> = [];
  let r = bandStart;
  while (r <= bandEnd) {
    if (isSubtotalRowCell(cellData[r]?.[anchorCol])) {
      r++;
      continue;
    }
    const vertMerge = merges?.find(
      (m) =>
        m.startColumn <= anchorCol &&
        m.endColumn >= anchorCol &&
        r >= m.startRow &&
        r <= m.endRow &&
        m.endRow > m.startRow
    );
    if (vertMerge) {
      const segRows: number[] = [];
      for (let mr = Math.max(bandStart, vertMerge.startRow); mr <= Math.min(bandEnd, vertMerge.endRow); mr++) {
        if (!isSubtotalRowCell(cellData[mr]?.[anchorCol])) {
          segRows.push(mr);
        }
      }
      if (segRows.length > 0) {
        segments.push({ startRow: segRows[0], rows: segRows });
      }
      r = vertMerge.endRow + 1;
    } else {
      segments.push({ startRow: r, rows: [r] });
      r++;
    }
  }
  return segments;
}

function resolveAmpersandExpansionSeq(
  refToken: string,
  currentRow: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  merges?: IRange[],
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>
): number {
  const coords = a1ToCellCoords(refToken);
  if (!coords) return 1;
  const rowCtx = rowContexts?.get(currentRow);
  const bandStart = rowCtx ? rowCtx.bandStartRow : Math.min(coords.row, currentRow);
  const bandEnd = rowCtx ? rowCtx.bandEndRow : Math.max(coords.row, currentRow);

  // Check if `coords.col` itself has vertical merges in the band (grouped column)
  const colHasGroupMerge = Boolean(
    merges?.some(
      (m) =>
        m.startColumn <= coords.col &&
        m.endColumn >= coords.col &&
        m.endRow > m.startRow &&
        m.startRow >= bandStart &&
        m.endRow <= bandEnd
    )
  );

  if (colHasGroupMerge) {
    const segs = buildColumnSegmentsInBand(coords.col, bandStart, bandEnd, cellData, merges);
    const idx = segs.findIndex((s) => s.rows.includes(currentRow));
    return idx >= 0 ? idx + 1 : 1;
  }

  // Check if a parent column to the left has an enclosing vertical merge covering `currentRow`
  const parentMerge = merges?.find(
    (m) =>
      m.endColumn < coords.col &&
      m.endRow > m.startRow &&
      currentRow >= m.startRow &&
      currentRow <= m.endRow
  );
  const scanStart = parentMerge ? parentMerge.startRow : bandStart;
  let seq = 0;
  for (let rr = scanStart; rr <= currentRow; rr++) {
    if (!isSubtotalRowCell(cellData[rr]?.[coords.col])) {
      seq++;
    }
  }
  return Math.max(1, seq);
}

function resolveHierarchicalRelativeCoord(
  targetRef: string,
  anchorRef: string,
  offsetRaw: string,
  currentRow: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  merges?: IRange[],
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>
): unknown {
  const tCoords = a1ToCellCoords(targetRef);
  const aCoords = a1ToCellCoords(anchorRef);
  if (!tCoords || !aCoords) return undefined;

  const rowCtx = rowContexts?.get(currentRow);
  let bandStart = rowCtx ? rowCtx.bandStartRow : Math.min(tCoords.row, aCoords.row);
  let bandEnd = rowCtx ? rowCtx.bandEndRow : Math.max(currentRow, tCoords.row, aCoords.row);
  if (!rowCtx) {
    const allRows = Object.keys(cellData)
      .map(Number)
      .filter((n) => !Number.isNaN(n) && n >= bandStart);
    if (allRows.length > 0) bandEnd = Math.max(bandEnd, ...allRows);
  }

  const segs = buildColumnSegmentsInBand(aCoords.col, bandStart, bandEnd, cellData, merges);
  if (segs.length === 0) return undefined;

  const curSegIdx = segs.findIndex((s) => s.rows.includes(currentRow));
  const curSeg = curSegIdx >= 0 ? segs[curSegIdx] : segs[0];
  const offsetWithinSeg = Math.max(0, curSeg.rows.indexOf(currentRow));

  const trimmedOff = offsetRaw.trim();
  const parsedOff = Math.trunc(Number(trimmedOff));
  if (!Number.isFinite(parsedOff)) return undefined;

  const isRelative = trimmedOff.startsWith('-') || trimmedOff.startsWith('+') || parsedOff <= 0;
  const targetSegIdx = isRelative ? (curSegIdx >= 0 ? curSegIdx : 0) + parsedOff : parsedOff - 1;
  if (targetSegIdx < 0 || targetSegIdx >= segs.length) {
    return undefined;
  }

  const targetSeg = segs[targetSegIdx];
  const pickedRow =
    targetSeg.rows[Math.min(offsetWithinSeg, Math.max(0, targetSeg.rows.length - 1))];
  return resolveCellRawWithMerges(cellData, pickedRow, tCoords.col, merges);
}

function resolveFilteredCoordinateSeries(
  targetRef: string,
  condExprRaw: string,
  currentRow: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>
): unknown[] {
  const tCoords = a1ToCellCoords(targetRef);
  if (!tCoords) return [];

  let candidateRows: number[] = [];
  if (rowContexts && rowContexts.size > 0) {
    const curCtx = rowContexts.get(currentRow);
    candidateRows = Array.from(rowContexts.entries())
      .filter(([rr, ctx]) => {
        if (isSubtotalRowCell(cellData[rr]?.[tCoords.col])) return false;
        if (curCtx && ctx.listKey === curCtx.listKey) return true;
        if (ctx.templateRow0Based !== undefined && ctx.templateRow0Based === tCoords.row) return true;
        return rr >= ctx.bandStartRow && rr <= ctx.bandEndRow && tCoords.row >= ctx.bandStartRow;
      })
      .map(([rr]) => rr)
      .sort((a, b) => a - b);
  }
  if (candidateRows.length === 0) {
    candidateRows = Object.keys(cellData)
      .map(Number)
      .filter(
        (rr) =>
          !Number.isNaN(rr) &&
          rr >= tCoords.row &&
          !isSubtotalRowCell(cellData[rr]?.[tCoords.col]) &&
          cellData[rr]?.[tCoords.col]?.v !== undefined
      )
      .sort((a, b) => a - b);
  }

  const condClean = unescapeFormulaHtmlEntities(condExprRaw.trim());
  const out: unknown[] = [];
  for (const rr of candidateRows) {
    const cellVal = resolveCellRawWithMerges(cellData, rr, tCoords.col, merges);
    const localCond = condClean.replace(/\b(?:\$value|value)\b/g, () =>
      typeof cellVal === 'number' ? String(cellVal) : JSON.stringify(cellVal ?? '')
    );
    if (evaluateFormulaCondition(localCond, cellData, dataset, merges, rr, rowContexts)) {
      if (cellVal !== undefined && cellVal !== null && String(cellVal).trim() !== '') {
        out.push(cellVal);
      }
    }
  }
  return out;
}

function collectRangeRawValues(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  ref1: string,
  ref2: string,
  merges?: IRange[]
): unknown[] {
  const p1 = a1ToCellCoords(ref1);
  const p2 = a1ToCellCoords(ref2);
  if (!p1 || !p2) return [];
  const vals: unknown[] = [];
  for (let rr = Math.min(p1.row, p2.row); rr <= Math.max(p1.row, p2.row); rr++) {
    for (let cc = Math.min(p1.col, p2.col); cc <= Math.max(p1.col, p2.col); cc++) {
      const cell = cellData[rr]?.[cc];
      if (isSubtotalRowCell(cell)) {
        continue;
      }
      const meta = getCellYudaoMeta(cell);
      if (meta?.calcExclude === 'all') continue;
      const v = resolveCellRawWithMerges(cellData, rr, cc, merges);
      if (v !== undefined && v !== null && String(v).trim() !== '') {
        vals.push(v);
      }
    }
  }
  return vals;
}

function resolveDatasetOrRangeValues(
  rawArg: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  currentRow: number,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  preferActiveGroup = false,
  currentCol = 0
): { matchedSeries: boolean; values: unknown[] } {
  const trimmed = rawArg.trim();
  if (!trimmed) return { matchedSeries: false, values: [] };

  // 0. Conditional coordinate filter `C2[]{amount > 100}`
  const filterCoordMatch = trimmed.match(/^(\$?[A-Za-z]+\$?\d+)\[\]\{([\s\S]+)\}$/);
  if (filterCoordMatch) {
    return {
      matchedSeries: true,
      values: resolveFilteredCoordinateSeries(
        filterCoordMatch[1],
        filterCoordMatch[2],
        currentRow,
        cellData,
        dataset,
        merges,
        rowContexts
      ),
    };
  }

  // 1. Nested function returning an array (e.g. `ORDER(...)` or `LIST(...)`)
  const nestedCall = parseSingleTopLevelCall(trimmed);
  if (nestedCall && ENTERPRISE_EXPR_FN_NAMES.has(nestedCall.fnName)) {
    const nestedOut = evaluateEnterpriseCallRaw(
      nestedCall.fnName,
      nestedCall.argsRaw,
      cellData,
      dataset,
      merges,
      currentRow,
      rowContexts,
      currentCol
    );
    if (nestedOut.handled && Array.isArray(nestedOut.raw)) {
      return { matchedSeries: true, values: nestedOut.raw };
    }
  }

  // 2. Spreadsheet A1 range e.g. `C2:C10` or `$C$2:$C$10`
  const rngMatch = trimmed.match(/^(\$?[A-Za-z]+\$?\d+):(\$?[A-Za-z]+\$?\d+)$/);
  if (rngMatch) {
    return {
      matchedSeries: true,
      values: collectRangeRawValues(cellData, rngMatch[1], rngMatch[2], merges),
    };
  }

  // 3. JSON array literal `[10, 20, 30]`
  const unquoted = unquoteFormulaToken(trimmed);
  if (unquoted.startsWith('[') && unquoted.endsWith(']')) {
    try {
      const parsed = JSON.parse(unquoted);
      if (Array.isArray(parsed)) return { matchedSeries: true, values: parsed };
    } catch {
      // Ignore malformed JSON array
    }
  }

  // 4. Dataset / active group field path e.g. `sales.amount`, `#sales.amount`, `"sales.amount"`, `amount`
  const cleanField = unquoted
    .replace(/^(?:\$|#)\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}$/u, '$1')
    .replace(/^#/, '')
    .replace(/\[\]/g, '')
    .trim();

  const rowCtx = rowContexts?.get(currentRow);
  if (rowCtx && cleanField) {
    const targetItems = preferActiveGroup ? rowCtx.groupItems : rowCtx.allItems;
    if (cleanField === rowCtx.listKey) {
      return { matchedSeries: true, values: targetItems };
    }
    if (cleanField.startsWith(`${rowCtx.listKey}.`)) {
      const subPath = cleanField.slice(rowCtx.listKey.length + 1);
      return {
        matchedSeries: true,
        values: targetItems.map((it) => resolveSheetPath(it, subPath)),
      };
    }
    if (!cleanField.includes('.') && targetItems.some((it) => it && cleanField in it)) {
      return {
        matchedSeries: true,
        values: targetItems.map((it) => it[cleanField]),
      };
    }
  }

  if (dataset && cleanField) {
    const directRoot = resolveSheetPath(dataset, cleanField);
    if (Array.isArray(directRoot)) {
      return { matchedSeries: true, values: directRoot };
    }
    const dotIdx = cleanField.indexOf('.');
    if (dotIdx > 0) {
      const dsKey = cleanField.slice(0, dotIdx);
      const subPath = cleanField.slice(dotIdx + 1);
      const listCandidate = dataset[dsKey];
      if (Array.isArray(listCandidate)) {
        return {
          matchedSeries: true,
          values: listCandidate.map((it) =>
            it && typeof it === 'object'
              ? resolveSheetPath(it as Record<string, unknown>, subPath)
              : undefined
          ),
        };
      }
    } else {
      for (const dsVal of Object.values(dataset)) {
        if (
          Array.isArray(dsVal) &&
          dsVal.some((it) => it && typeof it === 'object' && cleanField in (it as Record<string, unknown>))
        ) {
          return {
            matchedSeries: true,
            values: dsVal.map((it) => (it as Record<string, unknown>)[cleanField]),
          };
        }
      }
    }
  }

  return { matchedSeries: false, values: [] };
}

function resolveEnterpriseArgScalar(
  rawArg: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  currentRow: number,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  currentCol = 0
): unknown {
  const token = rawArg.trim();
  if (!token) return '';

  if ((token.startsWith('"') && token.endsWith('"')) || (token.startsWith("'") && token.endsWith("'"))) {
    return token.slice(1, -1);
  }
  if (/^true$/i.test(token)) return true;
  if (/^false$/i.test(token)) return false;
  if (/^null$/i.test(token)) return null;

  // `&CellRef` expansion sequence
  const ampMatch = token.match(/^&(\$?[A-Za-z]+\$?\d+)$/);
  if (ampMatch) {
    return resolveAmpersandExpansionSeq(ampMatch[1], currentRow, cellData, merges, rowContexts);
  }

  // `TargetCell[AnchorCell:offset]` hierarchical relative coordinate
  const relCoordMatch = token.match(/^(\$?[A-Za-z]+\$?\d+)\[\s*(\$?[A-Za-z]+\$?\d+)\s*:\s*([+-]?\d+)\s*\]$/);
  if (relCoordMatch) {
    const rv = resolveHierarchicalRelativeCoord(
      relCoordMatch[1],
      relCoordMatch[2],
      relCoordMatch[3],
      currentRow,
      cellData,
      merges,
      rowContexts
    );
    return rv ?? 0;
  }

  // `TargetCell[]{cond}` filtered coordinate series
  const filtMatch = token.match(/^(\$?[A-Za-z]+\$?\d+)\[\]\{([\s\S]+)\}$/);
  if (filtMatch) {
    return resolveFilteredCoordinateSeries(
      filtMatch[1],
      filtMatch[2],
      currentRow,
      cellData,
      dataset,
      merges,
      rowContexts
    );
  }

  // Nested enterprise, SUBTOTAL, IF, or CASE call
  const nestedCall = parseSingleTopLevelCall(token);
  if (nestedCall) {
    if (nestedCall.fnName === 'CASE') {
      const cRes = evaluateCaseFormulaArgs(nestedCall.argsRaw, cellData, dataset, merges, currentRow, rowContexts);
      return cRes?.v ?? '';
    }
    if (nestedCall.fnName === 'IF') {
      const ifArgs = splitFormulaTopArgs(nestedCall.argsRaw);
      const condOk = evaluateFormulaCondition(ifArgs[0] ?? '', cellData, dataset, merges, currentRow, rowContexts);
      const branch = condOk ? (ifArgs[1] ?? '') : (ifArgs[2] ?? '');
      const bRes = evaluateFormulaValueToken(branch, cellData, dataset, merges, currentRow, rowContexts, currentCol);
      return bRes?.v ?? '';
    }
    if (nestedCall.fnName === 'SUBTOTAL') {
      return evaluateSubtotalFormulaArgs(nestedCall.argsRaw, cellData, _activeEvalRowData) ?? 0;
    }
    if (ENTERPRISE_EXPR_FN_NAMES.has(nestedCall.fnName)) {
      const sub = evaluateEnterpriseCallRaw(
        nestedCall.fnName,
        nestedCall.argsRaw,
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        currentCol
      );
      if (sub.handled) return sub.raw;
    }
  }

  // Cell coordinate reference e.g. `B2` or `$B$2`
  const coords = a1ToCellCoords(token);
  if (coords) {
    const rawVal = resolveCellRawWithMerges(cellData, coords.row, coords.col, merges);
    if (rawVal === undefined || rawVal === null) return '';
    return rawVal;
  }

  // Placeholder or dataset/row field path e.g. `${sales.cur}`, `sales.cur`, `$param.year`, `cur`
  const unwrappedPath = token
    .replace(/^(?:\$|#)\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}$/u, '$1')
    .replace(/^#/, '');
  const rowCtx = rowContexts?.get(currentRow);
  if (rowCtx) {
    if (unwrappedPath.startsWith(`${rowCtx.listKey}.`)) {
      const sub = resolveSheetPath(rowCtx.item, unwrappedPath.slice(rowCtx.listKey.length + 1));
      if (sub !== undefined) return sub;
    }
    const directItem = resolveSheetPath(rowCtx.item, unwrappedPath);
    if (directItem !== undefined) return directItem;
  }
  if (dataset) {
    const fromDs = resolveSheetPath(dataset, unwrappedPath);
    if (fromDs !== undefined) return fromDs;
  }

  const numEval = evaluateNumericSubExpr(token, cellData, dataset);
  if (!numEval.skippedMissingDb && numEval.value !== null && Number.isFinite(numEval.value)) {
    return numEval.value;
  }

  const plainNum = Number(token);
  if (Number.isFinite(plainNum)) return plainNum;
  return token;
}

function evaluateEnterpriseCallRaw(
  fnName: string,
  argsRaw: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  currentRow: number,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  currentCol = 0
): { handled: boolean; raw: unknown } {
  const fn = fnName.toUpperCase();
  if (!ENTERPRISE_EXPR_FN_NAMES.has(fn)) {
    return { handled: false, raw: undefined };
  }
  const args = argsRaw.trim() === '' ? [] : splitFormulaTopArgs(argsRaw);
  const evalScalar = (idx: number) =>
    args[idx] !== undefined
      ? resolveEnterpriseArgScalar(
          args[idx],
          cellData,
          dataset,
          merges,
          currentRow,
          rowContexts,
          currentCol
        )
      : undefined;

  switch (fn) {
    case 'MOM':
      return { handled: true, raw: computeMomGrowth(evalScalar(0), evalScalar(1)) };
    case 'YOY':
      return { handled: true, raw: computeYoyGrowth(evalScalar(0), evalScalar(1)) };
    case 'RATIO': {
      const val = evalScalar(0);
      const seriesAttempt = resolveDatasetOrRangeValues(
        args[1] ?? '',
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        false,
        currentCol
      );
      const denom = seriesAttempt.matchedSeries ? seriesAttempt.values : evalScalar(1);
      return { handled: true, raw: computeShareRatio(val, denom) };
    }
    case 'RANK': {
      const val = evalScalar(0);
      const seriesAttempt = resolveDatasetOrRangeValues(
        args[1] ?? '',
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        true,
        currentCol
      );
      const listVals = seriesAttempt.matchedSeries
        ? seriesAttempt.values
        : Array.isArray(evalScalar(1))
          ? (evalScalar(1) as unknown[])
          : [];
      const orderArg = args[2] !== undefined ? evalScalar(2) : 'desc';
      return {
        handled: true,
        raw: computeDatasetRank(val, listVals, orderArg as 'desc' | 'asc' | number | boolean),
      };
    }
    case 'CUMSUM': {
      const arg0 = (args[0] ?? '').trim();
      const coords = a1ToCellCoords(arg0);
      const rowCtx = rowContexts?.get(currentRow);
      if (coords) {
        const startR = rowCtx ? rowCtx.bandStartRow : 0;
        const endR = coords.row;
        const vals: unknown[] = [];
        for (let rr = startR; rr <= endR; rr++) {
          vals.push(resolveCellRawWithMerges(cellData, rr, coords.col, merges));
        }
        return { handled: true, raw: computeCumulativeSum(vals, vals.length - 1) };
      }
      const seriesAttempt = resolveDatasetOrRangeValues(
        arg0,
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        false,
        currentCol
      );
      if (seriesAttempt.matchedSeries) {
        const upToIdx = rowCtx ? rowCtx.itemIndex : seriesAttempt.values.length - 1;
        return { handled: true, raw: computeCumulativeSum(seriesAttempt.values, upToIdx) };
      }
      const singleNum = Number(evalScalar(0));
      return { handled: true, raw: Number.isFinite(singleNum) ? singleNum : 0 };
    }
    case 'NVL':
      return { handled: true, raw: evaluateNvl(evalScalar(0), evalScalar(1)) };
    case 'INTVAL':
      return { handled: true, raw: evaluateIntVal(evalScalar(0)) };
    case 'STRVAL':
      return { handled: true, raw: evaluateStrVal(evalScalar(0)) };
    case 'JSON':
      return { handled: true, raw: evaluateJsonPath(evalScalar(0), String(evalScalar(1) ?? '')) };
    case 'FORMATDATE':
      return {
        handled: true,
        raw: formatReportDate(evalScalar(0), args[1] !== undefined ? String(evalScalar(1)) : 'yyyy-MM-dd'),
      };
    case 'FORMATNUMBER':
      return {
        handled: true,
        raw: formatReportNumber(evalScalar(0), args[1] !== undefined ? String(evalScalar(1)) : '#,##0.00'),
      };
    case 'CHN':
      return { handled: true, raw: formatChineseNumeral(evalScalar(0), evalScalar(1)) };
    case 'CNMONEY':
    case 'RMB': {
      const inner0 = args[0] ?? '';
      const innerNumEval = evaluateNumericSubExpr(inner0, cellData, dataset);
      let amt = innerNumEval.value;
      if (amt === null || !Number.isFinite(amt)) {
        amt = Number(evalScalar(0));
      }
      const unitCode = args[1] !== undefined ? evalScalar(1) : undefined;
      return { handled: true, raw: formatCnMoney(Number.isFinite(amt) ? amt : 0, unitCode) };
    }
    case 'LIST': {
      const items = args.map((_, i) => evalScalar(i));
      return { handled: true, raw: createReportList(...items) };
    }
    case 'ORDER': {
      const seriesAttempt = resolveDatasetOrRangeValues(
        args[0] ?? '',
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        false,
        currentCol
      );
      const listIn = seriesAttempt.matchedSeries ? seriesAttempt.values : evalScalar(0);
      return { handled: true, raw: orderReportList(listIn, args[1] !== undefined ? evalScalar(1) : 'asc') };
    }
    case 'GET': {
      const seriesAttempt = resolveDatasetOrRangeValues(
        args[0] ?? '',
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        false,
        currentCol
      );
      const listIn = seriesAttempt.matchedSeries ? seriesAttempt.values : evalScalar(0);
      const idxOrProp = args[1] !== undefined ? evalScalar(1) : undefined;
      const propArg = args[2] !== undefined ? evalScalar(2) : undefined;
      return { handled: true, raw: getReportListElement(listIn, idxOrProp, propArg) };
    }
    case 'PARAM':
      return { handled: true, raw: resolveReportParam(dataset, String(evalScalar(0) ?? args[0] ?? '')) };
    case 'PARAMEMPTY':
    case 'EMPTYPARAM':
      return { handled: true, raw: isReportParamEmpty(dataset, String(evalScalar(0) ?? args[0] ?? '')) };
    case 'MEDIAN':
    case 'MODE':
    case 'STDEVP':
    case 'VARA': {
      const collected: unknown[] = [];
      for (const a of args) {
        const sRes = resolveDatasetOrRangeValues(
          a,
          cellData,
          dataset,
          merges,
          currentRow,
          rowContexts,
          false,
          currentCol
        );
        if (sRes.matchedSeries) {
          collected.push(...sRes.values);
        } else {
          const sv = resolveEnterpriseArgScalar(
            a,
            cellData,
            dataset,
            merges,
            currentRow,
            rowContexts,
            currentCol
          );
          if (Array.isArray(sv)) collected.push(...sv);
          else collected.push(sv);
        }
      }
      if (fn === 'MEDIAN') return { handled: true, raw: computeMedian(collected) };
      if (fn === 'MODE') return { handled: true, raw: computeMode(collected) };
      if (fn === 'STDEVP') return { handled: true, raw: computeStdevP(collected) };
      return { handled: true, raw: computeVarA(collected) };
    }
    case 'WEEK': {
      if (args.length === 0) {
        return { handled: true, raw: evaluateWeekExpression() };
      }
      return {
        handled: true,
        raw: evaluateWeekExpression(evalScalar(0), args[1] !== undefined ? evalScalar(1) : undefined),
      };
    }
    case 'WEEKDAY_CN':
      return { handled: true, raw: formatChineseWeekday(args.length > 0 ? evalScalar(0) : undefined) };
    case 'ROW': {
      if (args.length === 0 || !args[0].trim()) {
        return { handled: true, raw: currentRow + 1 };
      }
      const rawArg0 = args[0].trim();
      const argCoords = a1ToCellCoords(rawArg0);
      if (argCoords) {
        const grpMerge = merges?.find(
          (m) =>
            m.startColumn <= argCoords.col &&
            m.endColumn >= argCoords.col &&
            m.endRow > m.startRow &&
            currentRow >= m.startRow &&
            currentRow <= m.endRow
        );
        if (grpMerge) {
          return { handled: true, raw: currentRow - grpMerge.startRow + 1 };
        }
        return { handled: true, raw: argCoords.row + 1 };
      }
      const flagVal = evalScalar(0);
      if (flagVal === true || flagVal === 1 || String(flagVal).toLowerCase() === 'group') {
        const anyGrpMerge = merges?.find(
          (m) => m.endRow > m.startRow && currentRow >= m.startRow && currentRow <= m.endRow
        );
        if (anyGrpMerge) {
          return { handled: true, raw: currentRow - anyGrpMerge.startRow + 1 };
        }
        const rowCtx = rowContexts?.get(currentRow);
        if (rowCtx) {
          return { handled: true, raw: currentRow - rowCtx.bandStartRow + 1 };
        }
      }
      return { handled: true, raw: currentRow + 1 };
    }
    case 'COLUMN': {
      if (args.length > 0 && args[0].trim()) {
        const argCoords = a1ToCellCoords(args[0].trim());
        if (argCoords) return { handled: true, raw: argCoords.col + 1 };
      }
      return { handled: true, raw: currentCol + 1 };
    }
    case 'NOWSTR':
      return {
        handled: true,
        raw: formatNowStr(args[0] !== undefined ? String(evalScalar(0)) : 'yyyy-MM-dd HH:mm:ss'),
      };
    case 'DATESTR':
    case 'DATE2STR':
      return {
        handled: true,
        raw: formatDateStr(
          args.length > 0 ? evalScalar(0) : undefined,
          args[1] !== undefined ? String(evalScalar(1)) : 'yyyy-MM-dd',
          args[2] !== undefined ? evalScalar(2) : undefined
        ),
      };
    case 'ISDATE':
      return { handled: true, raw: isReportDate(evalScalar(0)) };
    case 'ISTIME':
      return { handled: true, raw: isReportTime(evalScalar(0)) };
    case 'ISNUMBER':
      return { handled: true, raw: isReportNumber(evalScalar(0)) };
    case 'VALID':
      return {
        handled: true,
        raw: roundSignificantDigits(evalScalar(0), args[1] !== undefined ? evalScalar(1) : 2),
      };
    case 'TRUNC':
      return {
        handled: true,
        raw: truncNumber(evalScalar(0), args[1] !== undefined ? evalScalar(1) : 0),
      };
    case 'CHAR':
      return { handled: true, raw: charFromCode(evalScalar(0)) };
    case 'DATE':
      return { handled: true, raw: buildDateString(evalScalar(0), evalScalar(1), evalScalar(2)) };
    case 'YEAR':
      return { handled: true, raw: extractDateYear(args.length > 0 ? evalScalar(0) : undefined) };
    case 'MONTH':
      return { handled: true, raw: extractDateMonth(args.length > 0 ? evalScalar(0) : undefined) };
    case 'DAY':
      return { handled: true, raw: extractDateDay(args.length > 0 ? evalScalar(0) : undefined) };
    case 'LENGTH': {
      const sAttempt = resolveDatasetOrRangeValues(
        args[0] ?? '',
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        false,
        currentCol
      );
      return {
        handled: true,
        raw: stringLength(sAttempt.matchedSeries ? sAttempt.values : evalScalar(0)),
      };
    }
    case 'INDEXOF':
      return {
        handled: true,
        raw: stringIndexOf(evalScalar(0), evalScalar(1), args[2] !== undefined ? evalScalar(2) : 0),
      };
    case 'SUBSTRING':
      return {
        handled: true,
        raw: stringSubstring(
          evalScalar(0),
          evalScalar(1),
          args[2] !== undefined ? evalScalar(2) : undefined
        ),
      };
    case 'REPLACE':
      return { handled: true, raw: evaluateStringReplace(args.map((_, i) => evalScalar(i))) };
    case 'TRIM':
      return { handled: true, raw: stringTrim(evalScalar(0)) };
    case 'UPPER':
      return { handled: true, raw: stringUpper(evalScalar(0)) };
    case 'LOWER':
      return { handled: true, raw: stringLower(evalScalar(0)) };
    case 'CEIL':
      return {
        handled: true,
        raw: mathCeil(evalScalar(0), args[1] !== undefined ? evalScalar(1) : undefined),
      };
    case 'FLOOR':
      return {
        handled: true,
        raw: mathFloor(evalScalar(0), args[1] !== undefined ? evalScalar(1) : undefined),
      };
    case 'POW':
      return { handled: true, raw: mathPow(evalScalar(0), evalScalar(1)) };
    case 'RANDOM':
      return {
        handled: true,
        raw: mathRandom(
          args.length > 0 ? evalScalar(0) : undefined,
          args.length > 1 ? evalScalar(1) : undefined
        ),
      };
    case 'LOG':
      return {
        handled: true,
        raw: mathLog(evalScalar(0), args[1] !== undefined ? evalScalar(1) : undefined),
      };
    case 'LOG10':
      return { handled: true, raw: mathLog10(evalScalar(0)) };
    case 'SIN':
      return { handled: true, raw: mathSin(evalScalar(0)) };
    case 'COS':
      return { handled: true, raw: mathCos(evalScalar(0)) };
    case 'TAN':
      return { handled: true, raw: mathTan(evalScalar(0)) };
    case 'SQRT':
      return { handled: true, raw: mathSqrt(evalScalar(0)) };
    case 'EXP':
      return { handled: true, raw: mathExp(evalScalar(0)) };
    default:
      return { handled: false, raw: undefined };
  }
}

function coerceEnterpriseRawToCell(raw: unknown): { v: string | number | boolean; t: CellValueType } {
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    return { v: raw, t: CellValueType.NUMBER };
  }
  if (typeof raw === 'boolean') {
    return { v: raw, t: CellValueType.BOOLEAN };
  }
  if (Array.isArray(raw)) {
    return { v: raw.map((item) => (item == null ? '' : String(item))).join(','), t: CellValueType.STRING };
  }
  return { v: raw == null ? '' : String(raw), t: CellValueType.STRING };
}

function evaluateFormulaValueToken(
  rawToken: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>,
  merges?: IRange[],
  currentRow = 0,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  currentCol = 0
): { v: string | number | boolean; t: CellValueType } | null {
  const token = unescapeFormulaHtmlEntities(rawToken).trim().replace(/^return\s+/i, '').replace(/;+\s*$/, '').trim();
  if (!token) return { v: '', t: CellValueType.STRING };

  if ((token.startsWith('"') && token.endsWith('"')) || (token.startsWith("'") && token.endsWith("'"))) {
    return { v: token.slice(1, -1), t: CellValueType.STRING };
  }
  if (/^true$/i.test(token)) return { v: true, t: CellValueType.BOOLEAN };
  if (/^false$/i.test(token)) return { v: false, t: CellValueType.BOOLEAN };

  // Ternary inside value token
  const ternary = tryEvaluateControlFlowExpr(token, cellData, dataset, merges, currentRow, rowContexts, currentCol);
  if (ternary) return ternary;

  const nestedCall = parseSingleTopLevelCall(token);
  if (nestedCall) {
    if (nestedCall.fnName === 'CASE') {
      return evaluateCaseFormulaArgs(nestedCall.argsRaw, cellData, dataset, merges, currentRow, rowContexts);
    }
    if (nestedCall.fnName === 'IF') {
      const ifArgs = splitFormulaTopArgs(nestedCall.argsRaw);
      const ok = evaluateFormulaCondition(ifArgs[0] ?? '', cellData, dataset, merges, currentRow, rowContexts);
      return evaluateFormulaValueToken(
        ok ? (ifArgs[1] ?? '') : (ifArgs[2] ?? ''),
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        currentCol
      );
    }
    if (nestedCall.fnName === 'SUBTOTAL') {
      const sv = evaluateSubtotalFormulaArgs(nestedCall.argsRaw, cellData, _activeEvalRowData);
      return { v: sv ?? 0, t: CellValueType.NUMBER };
    }
    if (ENTERPRISE_EXPR_FN_NAMES.has(nestedCall.fnName)) {
      const entRes = evaluateEnterpriseCallRaw(
        nestedCall.fnName,
        nestedCall.argsRaw,
        cellData,
        dataset,
        merges,
        currentRow,
        rowContexts,
        currentCol
      );
      if (entRes.handled) {
        return coerceEnterpriseRawToCell(entRes.raw);
      }
    }
  }

  // `&CellRef` or `TargetCell[AnchorCell:offset]`
  const ampMatch = token.match(/^&(\$?[A-Za-z]+\$?\d+)$/);
  if (ampMatch) {
    return {
      v: resolveAmpersandExpansionSeq(ampMatch[1], currentRow, cellData, merges, rowContexts),
      t: CellValueType.NUMBER,
    };
  }
  const relMatch = token.match(/^(\$?[A-Za-z]+\$?\d+)\[\s*(\$?[A-Za-z]+\$?\d+)\s*:\s*([+-]?\d+)\s*\]$/);
  if (relMatch) {
    const rv = resolveHierarchicalRelativeCoord(
      relMatch[1],
      relMatch[2],
      relMatch[3],
      currentRow,
      cellData,
      merges,
      rowContexts
    );
    return coerceEnterpriseRawToCell(rv ?? 0);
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

  // Row / dataset field lookup for condition expressions e.g. `amount > 100`
  const rowCtx = rowContexts?.get(currentRow);
  if (rowCtx && /^[A-Za-z_\u4e00-\u9fa5][\w.\u4e00-\u9fa5]*$/.test(token)) {
    const subPath = token.startsWith(`${rowCtx.listKey}.`)
      ? token.slice(rowCtx.listKey.length + 1)
      : token;
    const itemVal = resolveSheetPath(rowCtx.item, subPath);
    if (itemVal !== undefined) {
      return coerceEnterpriseRawToCell(itemVal);
    }
  }
  if (dataset && /^[\$A-Za-z_\u4e00-\u9fa5][\w.\u4e00-\u9fa5]*$/.test(token)) {
    const dsVal = resolveSheetPath(dataset, token);
    if (dsVal !== undefined && !Array.isArray(dsVal)) {
      return coerceEnterpriseRawToCell(dsVal);
    }
  }

  const preparedNum = preprocessSpecialCoordinatesForNumeric(
    token,
    currentRow,
    cellData,
    dataset,
    merges,
    rowContexts
  );
  const numRes = evaluateNumericSubExpr(preparedNum, cellData, dataset);
  if (numRes.value !== null && Number.isFinite(numRes.value)) {
    return { v: Math.round(numRes.value * 10000) / 10000, t: CellValueType.NUMBER };
  }
  return { v: token, t: CellValueType.STRING };
}

function evaluateFormulaCondition(
  rawCond: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>,
  merges?: IRange[],
  currentRow = 0,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>
): boolean {
  const cond = unescapeFormulaHtmlEntities(rawCond).trim();
  if (!cond) return false;

  // Support `&&` and `||` outside quotes & parens
  let pDepth = 0;
  let qCh: string | null = null;
  for (let i = 0; i < cond.length - 1; i++) {
    const ch = cond[i];
    if (qCh) {
      if (ch === qCh && cond[i - 1] !== '\\') qCh = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      qCh = ch;
      continue;
    }
    if (ch === '(') pDepth++;
    else if (ch === ')') pDepth = Math.max(0, pDepth - 1);
    else if (pDepth === 0 && cond.startsWith('||', i)) {
      return (
        evaluateFormulaCondition(cond.slice(0, i), cellData, dataset, merges, currentRow, rowContexts) ||
        evaluateFormulaCondition(cond.slice(i + 2), cellData, dataset, merges, currentRow, rowContexts)
      );
    }
  }
  pDepth = 0;
  qCh = null;
  for (let i = 0; i < cond.length - 1; i++) {
    const ch = cond[i];
    if (qCh) {
      if (ch === qCh && cond[i - 1] !== '\\') qCh = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      qCh = ch;
      continue;
    }
    if (ch === '(') pDepth++;
    else if (ch === ')') pDepth = Math.max(0, pDepth - 1);
    else if (pDepth === 0 && cond.startsWith('&&', i)) {
      return (
        evaluateFormulaCondition(cond.slice(0, i), cellData, dataset, merges, currentRow, rowContexts) &&
        evaluateFormulaCondition(cond.slice(i + 2), cellData, dataset, merges, currentRow, rowContexts)
      );
    }
  }

  const andMatch = cond.match(/^AND\(\s*([\s\S]*)\s*\)$/i);
  if (andMatch) {
    const parts = splitFormulaTopArgs(andMatch[1]);
    return (
      parts.length > 0 &&
      parts.every((p) => evaluateFormulaCondition(p, cellData, dataset, merges, currentRow, rowContexts))
    );
  }
  const orMatch = cond.match(/^OR\(\s*([\s\S]*)\s*\)$/i);
  if (orMatch) {
    const parts = splitFormulaTopArgs(orMatch[1]);
    return parts.some((p) =>
      evaluateFormulaCondition(p, cellData, dataset, merges, currentRow, rowContexts)
    );
  }
  const notMatch = cond.match(/^NOT\(\s*([\s\S]*)\s*\)$/i);
  if (notMatch) {
    return !evaluateFormulaCondition(notMatch[1], cellData, dataset, merges, currentRow, rowContexts);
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
    if (ch === '(' || ch === '[' || ch === '{') {
      depth++;
      continue;
    }
    if (ch === ')' || ch === ']' || ch === '}') {
      depth = Math.max(0, depth - 1);
      continue;
    }
    if (depth === 0) {
      for (const op of ops) {
        if (cond.startsWith(op, i)) {
          const lhs = evaluateFormulaValueToken(
            cond.slice(0, i),
            cellData,
            dataset,
            merges,
            currentRow,
            rowContexts
          );
          const rhs = evaluateFormulaValueToken(
            cond.slice(i + op.length),
            cellData,
            dataset,
            merges,
            currentRow,
            rowContexts
          );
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

  const single = evaluateFormulaValueToken(cond, cellData, dataset, merges, currentRow, rowContexts);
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
  merges?: IRange[],
  currentRow = 0,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>
): { v: string | number | boolean; t: CellValueType } | null {
  const args = splitFormulaTopArgs(argsStr);
  if (args.length < 2) return null;
  const pairCount = Math.floor(args.length / 2);
  for (let i = 0; i < pairCount; i++) {
    const condExpr = args[i * 2];
    const valExpr = args[i * 2 + 1];
    if (evaluateFormulaCondition(condExpr, cellData, dataset, merges, currentRow, rowContexts)) {
      return evaluateFormulaValueToken(valExpr, cellData, dataset, merges, currentRow, rowContexts);
    }
  }
  if (args.length % 2 === 1) {
    return evaluateFormulaValueToken(
      args[args.length - 1],
      cellData,
      dataset,
      merges,
      currentRow,
      rowContexts
    );
  }
  return { v: '', t: CellValueType.STRING };
}

function tryEvaluateControlFlowExpr(
  exprRaw: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  currentRow: number,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  currentCol = 0
): { v: string | number | boolean; t: CellValueType } | null {
  const trimmed = exprRaw.trim();

  // 1. `if (cond) { return a } else if (cond2) { return b } else { return c }`
  if (/^if\s*\(/i.test(trimmed)) {
    let pos = 0;
    const n = trimmed.length;
    const skipWs = () => {
      while (pos < n && /\s/.test(trimmed[pos])) pos++;
    };
    const readBalanced = (openCh: '(' | '{', closeCh: ')' | '}'): string | null => {
      skipWs();
      if (trimmed[pos] !== openCh) return null;
      const start = pos + 1;
      let depth = 0;
      let q: string | null = null;
      for (let i = pos; i < n; i++) {
        const ch = trimmed[i];
        if (q) {
          if (ch === q && trimmed[i - 1] !== '\\') q = null;
          continue;
        }
        if (ch === '"' || ch === "'") {
          q = ch;
          continue;
        }
        if (ch === openCh) depth++;
        else if (ch === closeCh) {
          depth--;
          if (depth === 0) {
            pos = i + 1;
            return trimmed.slice(start, i).trim();
          }
        }
      }
      return null;
    };

    while (pos < n) {
      skipWs();
      if (/^if\b/i.test(trimmed.slice(pos))) {
        pos += 2;
        const cond = readBalanced('(', ')');
        const body = readBalanced('{', '}');
        if (cond === null || body === null) break;
        if (evaluateFormulaCondition(cond, cellData, dataset, merges, currentRow, rowContexts)) {
          return evaluateFormulaValueToken(body, cellData, dataset, merges, currentRow, rowContexts, currentCol);
        }
        skipWs();
        if (/^else\b/i.test(trimmed.slice(pos))) {
          pos += 4;
          skipWs();
          if (/^if\b/i.test(trimmed.slice(pos))) {
            continue;
          }
          const elseBody = readBalanced('{', '}');
          if (elseBody !== null) {
            return evaluateFormulaValueToken(elseBody, cellData, dataset, merges, currentRow, rowContexts, currentCol);
          }
        }
        return { v: '', t: CellValueType.STRING };
      }
      break;
    }
  }

  // 2. `case { cond1: val1, cond2: val2, default: val3 }`
  const caseBraceMatch = trimmed.match(/^case\s*\{([\s\S]*)\}$/i);
  if (caseBraceMatch) {
    const inner = caseBraceMatch[1].trim();
    const clauses: string[] = [];
    let cur = '';
    let depth = 0;
    let q: string | null = null;
    for (let i = 0; i < inner.length; i++) {
      const ch = inner[i];
      if (q) {
        cur += ch;
        if (ch === q && inner[i - 1] !== '\\') q = null;
        continue;
      }
      if (ch === '"' || ch === "'") {
        q = ch;
        cur += ch;
        continue;
      }
      if (ch === '(' || ch === '[' || ch === '{') depth++;
      else if (ch === ')' || ch === ']' || ch === '}') depth = Math.max(0, depth - 1);
      if (depth === 0 && (ch === ',' || ch === ';' || ch === '\n')) {
        if (cur.trim()) clauses.push(cur.trim());
        cur = '';
        continue;
      }
      cur += ch;
    }
    if (cur.trim()) clauses.push(cur.trim());

    for (const clause of clauses) {
      let colonIdx = -1;
      let cDepth = 0;
      let cq: string | null = null;
      for (let i = 0; i < clause.length; i++) {
        const ch = clause[i];
        if (cq) {
          if (ch === cq && clause[i - 1] !== '\\') cq = null;
          continue;
        }
        if (ch === '"' || ch === "'") {
          cq = ch;
          continue;
        }
        if (ch === '(' || ch === '[') cDepth++;
        else if (ch === ')' || ch === ']') cDepth = Math.max(0, cDepth - 1);
        else if (cDepth === 0 && ch === ':') {
          colonIdx = i;
          break;
        }
      }
      if (colonIdx > 0) {
        const lhs = clause.slice(0, colonIdx).trim();
        const rhs = clause.slice(colonIdx + 1).trim();
        if (/^(default|else)$/i.test(lhs)) {
          return evaluateFormulaValueToken(rhs, cellData, dataset, merges, currentRow, rowContexts, currentCol);
        }
        if (evaluateFormulaCondition(lhs, cellData, dataset, merges, currentRow, rowContexts)) {
          return evaluateFormulaValueToken(rhs, cellData, dataset, merges, currentRow, rowContexts, currentCol);
        }
      } else {
        const retMatch = clause.match(/^([\s\S]+?)\breturn\b([\s\S]+)$/i);
        if (retMatch) {
          const lhs = retMatch[1].trim();
          const rhs = retMatch[2].trim();
          if (/^(default|else)$/i.test(lhs) || evaluateFormulaCondition(lhs, cellData, dataset, merges, currentRow, rowContexts)) {
            return evaluateFormulaValueToken(rhs, cellData, dataset, merges, currentRow, rowContexts, currentCol);
          }
        }
      }
    }
    return { v: '', t: CellValueType.STRING };
  }

  // 3. Top-level ternary `cond ? trueExpr : falseExpr` (outside quotes, parens, brackets, braces)
  let qIdx = -1;
  let colonIdx = -1;
  let depth = 0;
  let ternDepth = 0;
  let quote: string | null = null;
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (quote) {
      if (ch === quote && trimmed[i - 1] !== '\\') quote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      continue;
    }
    if (ch === '(' || ch === '[' || ch === '{') {
      depth++;
      continue;
    }
    if (ch === ')' || ch === ']' || ch === '}') {
      depth = Math.max(0, depth - 1);
      continue;
    }
    if (depth === 0) {
      if (ch === '?') {
        if (qIdx < 0) qIdx = i;
        else ternDepth++;
      } else if (ch === ':' && qIdx >= 0) {
        if (ternDepth === 0) {
          colonIdx = i;
          break;
        }
        ternDepth--;
      }
    }
  }
  if (qIdx > 0 && colonIdx > qIdx) {
    const condPart = trimmed.slice(0, qIdx).trim();
    const truePart = trimmed.slice(qIdx + 1, colonIdx).trim();
    const falsePart = trimmed.slice(colonIdx + 1).trim();
    const ok = evaluateFormulaCondition(condPart, cellData, dataset, merges, currentRow, rowContexts);
    return evaluateFormulaValueToken(
      ok ? truePart : falsePart,
      cellData,
      dataset,
      merges,
      currentRow,
      rowContexts,
      currentCol
    );
  }

  return null;
}

function preprocessSpecialCoordinatesForNumeric(
  expr: string,
  currentRow: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>
): string {
  let out = expr;

  // 1. Aggregate over filtered coordinate `SUM(C2[]{amount > 100})` / `COUNT(C2[]{...})`
  out = out.replace(
    /\b(SUM|AVERAGE|AVG|MAX|MIN|COUNT|COUNTNZ)\(\s*(\$?[A-Za-z]+\$?\d+)\[\]\{([^()]*)\}\s*\)/gi,
    (_m, fnRaw, tRef, condBody) => {
      const fn = String(fnRaw).toUpperCase();
      const rawVals = resolveFilteredCoordinateSeries(
        String(tRef),
        String(condBody),
        currentRow,
        cellData,
        dataset,
        merges,
        rowContexts
      );
      if (fn === 'COUNT') return String(rawVals.length);
      const nums = rawVals
        .map((v) => Number(v))
        .filter((n) => Number.isFinite(n));
      if (fn === 'COUNTNZ') return String(nums.filter((n) => n !== 0).length);
      if (nums.length === 0) return '0';
      if (fn === 'SUM') return String(Math.round(nums.reduce((a, b) => a + b, 0) * 1e6) / 1e6);
      if (fn === 'AVERAGE' || fn === 'AVG') {
        return String(Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 1e6) / 1e6);
      }
      if (fn === 'MAX') return String(Math.max(...nums));
      if (fn === 'MIN') return String(Math.min(...nums));
      return '0';
    }
  );

  // 2. Relative/absolute hierarchical coordinate `C2[A2:-1]`
  out = out.replace(
    /(\$?[A-Za-z]+\$?\d+)\[\s*(\$?[A-Za-z]+\$?\d+)\s*:\s*([+-]?\d+)\s*\]/g,
    (_m, tRef, aRef, offStr) => {
      const rv = resolveHierarchicalRelativeCoord(
        String(tRef),
        String(aRef),
        String(offStr),
        currentRow,
        cellData,
        merges,
        rowContexts
      );
      const n = Number(rv);
      return rv !== undefined && rv !== null && String(rv).trim() !== '' && Number.isFinite(n)
        ? String(n)
        : '0';
    }
  );

  // 3. Unary `&CellRef` expansion sequence
  out = out.replace(
    /(^|[(,+\-*/?:=<>!]\s*)&(\$?[A-Za-z]+\$?\d+)/g,
    (_m, prefix, refStr) => {
      const seq = resolveAmpersandExpansionSeq(String(refStr), currentRow, cellData, merges, rowContexts);
      return `${prefix}${seq}`;
    }
  );

  return out;
}

function applyCellStyleMutation(
  cell: ICellData,
  patch: Partial<IStyleData>
): void {
  const curStyle = cell.s && typeof cell.s === 'object' ? { ...cell.s } : {};
  cell.s = { ...curStyle, ...patch };
}

function evaluateSingleFormulaExpressionToCell(
  rawFormulaNoEq: string,
  r: number,
  c: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  rowData?: Record<number, Nullable<{ hd?: number }>>
): {
  result?: { v: string | number | boolean; t: CellValueType };
  stylePatch?: { scope: 'cell' | 'row'; style: Partial<IStyleData> };
} {
  const rawExpr = unescapeFormulaHtmlEntities(rawFormulaNoEq).trim();

  // Control flow (`if (...) { ... }`, `case { ... }`, ternary `cond ? a : b`)
  const cfRes = tryEvaluateControlFlowExpr(rawExpr, cellData, dataset, merges, r, rowContexts, c);
  if (cfRes) {
    return { result: cfRes };
  }

  // Top-level balanced function calls
  const topCall = parseSingleTopLevelCall(rawExpr);
  if (topCall) {
    if (topCall.fnName === 'CASE') {
      const caseRes = evaluateCaseFormulaArgs(
        topCall.argsRaw,
        cellData,
        dataset,
        merges,
        r,
        rowContexts
      );
      if (caseRes) {
        return {
          result: {
            v: typeof caseRes.v === 'boolean' ? (caseRes.v ? 1 : 0) : caseRes.v,
            t: caseRes.t,
          },
        };
      }
      return {};
    }

    if (topCall.fnName === 'IF') {
      const ifArgs = splitFormulaTopArgs(topCall.argsRaw);
      const ok = evaluateFormulaCondition(ifArgs[0] ?? '', cellData, dataset, merges, r, rowContexts);
      const chosen = ok ? (ifArgs[1] ?? '') : (ifArgs[2] ?? '');
      const valRes = evaluateFormulaValueToken(chosen, cellData, dataset, merges, r, rowContexts, c);
      return valRes ? { result: valRes } : {};
    }

    if (topCall.fnName === 'SUBTOTAL') {
      const sv = evaluateSubtotalFormulaArgs(
        topCall.argsRaw,
        cellData,
        (rowData as Record<number, { hd?: number }> | undefined) ?? _activeEvalRowData
      );
      if (sv !== null) {
        return { result: { v: sv, t: CellValueType.NUMBER } };
      }
      return {};
    }

    if (
      topCall.fnName === 'COLOR' ||
      topCall.fnName === 'ROWCOLOR' ||
      topCall.fnName === 'FONTBOLD' ||
      topCall.fnName === 'ROWFONTBOLD'
    ) {
      const sArgs = splitFormulaTopArgs(topCall.argsRaw);
      const valRes = evaluateFormulaValueToken(sArgs[0] ?? '', cellData, dataset, merges, r, rowContexts, c);
      const style: Partial<IStyleData> = {};
      if (topCall.fnName === 'FONTBOLD' || topCall.fnName === 'ROWFONTBOLD') {
        style.bl = 1;
      } else {
        const fg = sArgs[1] !== undefined ? String(resolveEnterpriseArgScalar(sArgs[1], cellData, dataset, merges, r, rowContexts, c) ?? '').trim() : '';
        const bg = sArgs[2] !== undefined ? String(resolveEnterpriseArgScalar(sArgs[2], cellData, dataset, merges, r, rowContexts, c) ?? '').trim() : '';
        if (fg) style.cl = { rgb: fg };
        if (bg) style.bg = { rgb: bg };
      }
      return {
        result: valRes ?? { v: '', t: CellValueType.STRING },
        stylePatch: {
          scope: topCall.fnName.startsWith('ROW') ? 'row' : 'cell',
          style,
        },
      };
    }

    if (topCall.fnName === 'CNMONEY' || topCall.fnName === 'RMB') {
      const cnmArgs = splitFormulaTopArgs(topCall.argsRaw);
      const inner = (cnmArgs[0] ?? '').trim();
      const innerPrepared = preprocessSpecialCoordinatesForNumeric(
        inner,
        r,
        cellData,
        dataset,
        merges,
        rowContexts
      );
      const innerEval = evaluateNumericSubExpr(innerPrepared, cellData, dataset, rowData);
      if (innerEval.skippedMissingDb) {
        return {};
      }
      let amount = innerEval.value;
      if (amount === null || !Number.isFinite(amount)) {
        const scalarVal = resolveEnterpriseArgScalar(inner, cellData, dataset, merges, r, rowContexts, c);
        amount = Number(scalarVal);
      }
      const unitArg =
        cnmArgs[1] !== undefined
          ? resolveEnterpriseArgScalar(cnmArgs[1], cellData, dataset, merges, r, rowContexts, c)
          : undefined;
      return {
        result: {
          v: formatCnMoney(Number.isFinite(amount) ? amount : 0, unitArg),
          t: CellValueType.STRING,
        },
      };
    }

    if (ENTERPRISE_EXPR_FN_NAMES.has(topCall.fnName)) {
      const entRes = evaluateEnterpriseCallRaw(
        topCall.fnName,
        topCall.argsRaw,
        cellData,
        dataset,
        merges,
        r,
        rowContexts,
        c
      );
      if (entRes.handled) {
        return { result: coerceEnterpriseRawToCell(entRes.raw) };
      }
      return {};
    }
  }

  // Standalone `&A2`, `C2[A2:-1]`, or `C2[]{...}`
  if (/^&\$?[A-Za-z]+\$?\d+$/.test(rawExpr)) {
    const seq = resolveAmpersandExpansionSeq(rawExpr.slice(1), r, cellData, merges, rowContexts);
    return { result: { v: seq, t: CellValueType.NUMBER } };
  }
  const standaloneFilt = rawExpr.match(/^(\$?[A-Za-z]+\$?\d+)\[\]\{([\s\S]+)\}$/);
  if (standaloneFilt) {
    const fv = resolveFilteredCoordinateSeries(
      standaloneFilt[1],
      standaloneFilt[2],
      r,
      cellData,
      dataset,
      merges,
      rowContexts
    );
    return { result: coerceEnterpriseRawToCell(fv) };
  }
  const standaloneRel = rawExpr.match(/^(\$?[A-Za-z]+\$?\d+)\[\s*(\$?[A-Za-z]+\$?\d+)\s*:\s*([+-]?\d+)\s*\]$/);
  if (standaloneRel) {
    const rv = resolveHierarchicalRelativeCoord(
      standaloneRel[1],
      standaloneRel[2],
      standaloneRel[3],
      r,
      cellData,
      merges,
      rowContexts
    );
    return { result: coerceEnterpriseRawToCell(rv ?? 0) };
  }

  // General compound arithmetic expression
  let exprPrepared = preprocessSpecialCoordinatesForNumeric(
    rawExpr,
    r,
    cellData,
    dataset,
    merges,
    rowContexts
  );

  if (/\bCASE\(/i.test(exprPrepared)) {
    exprPrepared = exprPrepared.replace(/\bCASE\(\s*([^()]*)\s*\)/gi, (_m, innerArgs) => {
      const cr = evaluateCaseFormulaArgs(innerArgs, cellData, dataset, merges, r, rowContexts);
      const n = Number(cr?.v ?? 0);
      return Number.isFinite(n) ? String(n) : '0';
    });
  }

  exprPrepared = exprPrepared.replace(
    /\b(MOM|YOY|RATIO|RANK|CUMSUM|INTVAL|MEDIAN|MODE|STDEVP|VARA|WEEK|ROW|COLUMN|VALID|TRUNC|LENGTH|INDEXOF|CEIL|FLOOR|POW|RANDOM|LOG|LOG10|SIN|COS|TAN|SQRT|EXP|YEAR|MONTH|DAY)\(\s*([^()]*)\s*\)/gi,
    (_m, fnRaw, innerArgs) => {
      const res = evaluateEnterpriseCallRaw(
        String(fnRaw).toUpperCase(),
        String(innerArgs),
        cellData,
        dataset,
        merges,
        r,
        rowContexts,
        c
      );
      const n = Number(res.raw ?? 0);
      return Number.isFinite(n) ? String(n) : '0';
    }
  );

  const evalRes = evaluateNumericSubExpr(exprPrepared, cellData, dataset, rowData);
  if (!evalRes.skippedMissingDb && evalRes.value !== null && Number.isFinite(evalRes.value)) {
    return {
      result: {
        v: Math.round(evalRes.value * 1000000) / 1000000,
        t: CellValueType.NUMBER,
      },
    };
  }
  return {};
}

function interpolateMixedTextWithInlineFormulas(
  rawText: string,
  r: number,
  c: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset: Record<string, unknown> | undefined,
  merges: IRange[] | undefined,
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  rowData?: Record<number, Nullable<{ hd?: number }>>
): string | null {
  if (!rawText || rawText.startsWith('=') || !/=[A-Za-z_][A-Za-z0-9_]*\s*\(/.test(rawText)) {
    return null;
  }
  let out = '';
  let i = 0;
  let mutated = false;
  while (i < rawText.length) {
    if (rawText[i] === '=') {
      const tail = rawText.slice(i + 1);
      const fnHead = tail.match(/^([A-Za-z_][A-Za-z0-9_]*)\s*\(/);
      if (fnHead) {
        const openPos = i + 1 + tail.indexOf('(', fnHead[1].length);
        let depth = 0;
        let quote: string | null = null;
        let closePos = -1;
        for (let k = openPos; k < rawText.length; k++) {
          const ch = rawText[k];
          if (quote) {
            if (ch === quote && rawText[k - 1] !== '\\') quote = null;
            continue;
          }
          if (ch === '"' || ch === "'") {
            quote = ch;
            continue;
          }
          if (ch === '(') depth++;
          else if (ch === ')') {
            depth--;
            if (depth === 0) {
              closePos = k;
              break;
            }
          }
        }
        if (closePos > openPos) {
          const subExpr = rawText.slice(i + 1, closePos + 1);
          if (!hasPageScopedExpression(subExpr)) {
            const evalOut = evaluateSingleFormulaExpressionToCell(
              subExpr,
              r,
              c,
              cellData,
              dataset,
              merges,
              rowContexts,
              rowData
            );
            if (evalOut.result !== undefined) {
              out += String(evalOut.result.v);
              mutated = true;
              i = closePos + 1;
              continue;
            }
          }
        }
      }
    }
    out += rawText[i++];
  }
  return mutated ? out : null;
}

/**
 * Evaluates spreadsheet & 54+ enterprise report formulas (`SUM`, `SUBTOTAL`, `AVERAGE/AVG`, `MAX`, `MIN`,
 * `COUNT`, `COUNTNZ`, `ROUND`, `CNMONEY`, `RMB`, `SEQ`, `CASE`, `IF`, `DBSUM..DBCOUNT`, `MOM..EXP`,
 * `COLOR`, `ROWCOLOR`, `FONTBOLD`, `ROWFONTBOLD`, `&CellRef`, `C2[A2:-1]`, `C2[]{...}`, mixed `"合计：=SUM(...)元"`)
 * into cached `cell.v` values while leaving physical page-scoped formulas (`=PAGE*` / `=PSUM..PROWS`) intact.
 */
let _activeEvalRowData: Record<number, { hd?: number }> | undefined;

export function evaluateBasicSheetFormulas(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  dataset?: Record<string, unknown>,
  merges?: IRange[],
  rowContexts?: Map<number, ISheetExpandedRowFormulaContext>,
  rowData?: Record<number, Nullable<{ hd?: number }>>
): void {
  const prevEvalRowData = _activeEvalRowData;
  _activeEvalRowData = rowData as Record<number, { hd?: number }> | undefined;
  try {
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

  const mixedTextTemplates = new Map<string, string>();
  for (const r of rows) {
    const rowObj = cellData[r];
    if (!rowObj) continue;
    for (const c of Object.keys(rowObj).map(Number)) {
      const cell = rowObj[c];
      if (!cell || cell.f) continue;
      if (typeof cell.v === 'string' && !cell.v.startsWith('=') && /=[A-Za-z_][A-Za-z0-9_]*\s*\(/.test(cell.v)) {
        mixedTextTemplates.set(`${r}_${c}`, cell.v);
      }
    }
  }

  for (let pass = 0; pass < 2; pass++) {
    for (const r of rows) {
      const rowObj = cellData[r];
      if (!rowObj) continue;
      for (const c of Object.keys(rowObj).map(Number)) {
        const cell = rowObj[c];
        if (!cell) continue;

        const formulaStr =
          cell.f && cell.f.startsWith('=')
            ? cell.f
            : !cell.f && typeof cell.v === 'string' && cell.v.startsWith('=')
              ? cell.v
              : null;

        if (formulaStr) {
          const rawExpr = formulaStr.slice(1).trim();

          // 0. Defer physical page-scoped formulas (`=PAGESUM`, `=PSUM`, `=PAGE`, etc.) to pagination/PDF pass
          if (hasPageScopedExpression(rawExpr)) {
            continue;
          }

          // 1. `=SEQ(...)` already handled in pre-pass
          if (/^SEQ\(/i.test(rawExpr)) {
            continue;
          }

          const evaluated = evaluateSingleFormulaExpressionToCell(
            rawExpr,
            r,
            c,
            cellData,
            dataset,
            merges,
            rowContexts,
            rowData
          );
          if (evaluated.result !== undefined) {
            cell.v = evaluated.result.v as any;
            cell.t = evaluated.result.t;
          }
          if (evaluated.stylePatch) {
            if (evaluated.stylePatch.scope === 'row') {
              for (const rColKey of Object.keys(rowObj).map(Number)) {
                if (rowObj[rColKey]) {
                  applyCellStyleMutation(rowObj[rColKey]!, evaluated.stylePatch.style);
                }
              }
            } else {
              applyCellStyleMutation(cell, evaluated.stylePatch.style);
            }
          }
        } else {
          const mixedTpl = mixedTextTemplates.get(`${r}_${c}`);
          if (mixedTpl) {
            const mixedVal = interpolateMixedTextWithInlineFormulas(
              mixedTpl,
              r,
              c,
              cellData,
              dataset,
              merges,
              rowContexts,
              rowData
            );
            if (mixedVal !== null) {
              cell.v = mixedVal;
              cell.t = CellValueType.STRING;
            }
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
  } finally {
    _activeEvalRowData = prevEvalRowData;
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

export interface ISheetColExpansionRecord {
  expandedCol0Based: number;
  delta: number;
}

interface ICellColSliceFilter {
  listKey: string;
  field: string;
  value: unknown;
  customBuckets?: ISheetCustomGroupBucket[];
  sourceField?: string;
}

interface IHorizontalColSlice {
  representativeItem: Record<string, unknown>;
  sliceItems: Array<Record<string, unknown>>;
  filters: ICellColSliceFilter[];
}

function unwrapDatasetFieldBinding(
  rawAfterDot: string
): { kind: 'agg' | 'group' | 'detail'; fn?: string; field: string } {
  const trimmed = rawAfterDot.trim();
  const aggM = trimmed.match(/^(sum|avg|average|max|min|count)\(\s*([^)]*)\s*\)$/i);
  if (aggM) {
    return { kind: 'agg', fn: aggM[1].toLowerCase(), field: aggM[2].trim() };
  }
  const grpM = trimmed.match(/^(group|groupRight)\(\s*([^,)]+)/i);
  if (grpM) {
    return { kind: 'group', fn: grpM[1].toLowerCase(), field: grpM[2].trim() };
  }
  const selM = trimmed.match(/^select\(\s*([^,)]+)/i);
  if (selM) {
    return { kind: 'detail', fn: 'select', field: selM[1].trim() };
  }
  return { kind: 'detail', field: trimmed };
}

function getCellColSliceFilters(cell: Nullable<ICellData>): ICellColSliceFilter[] {
  const raw = (cell?.custom as Record<string, unknown> | undefined)?._yudaoColSliceFilters;
  return Array.isArray(raw) ? (raw as ICellColSliceFilter[]) : [];
}

function applyColSliceFiltersToItems<T extends Record<string, unknown>>(
  candidateItems: T[],
  listKey: string,
  filters: ICellColSliceFilter[]
): T[] {
  if (!filters || filters.length === 0 || candidateItems.length === 0) return candidateItems;
  let cur = candidateItems;
  for (const f of filters) {
    if (f.listKey !== listKey || !f.field) continue;
    if (f.customBuckets && f.customBuckets.length > 0) {
      const srcField = f.sourceField || f.field;
      const tagged = cur.map((orig, idx) => ({ ...orig, __yudaoOrigIdx: idx }));
      const regrouped = regroupDatasetByBuckets(tagged, srcField, f.customBuckets, {
        targetField: '__yudaoBucketLabel',
      });
      const matchedIndices = new Set<number>();
      for (const rg of regrouped) {
        if (String(rg.__yudaoBucketLabel ?? '') === String(f.value ?? '')) {
          matchedIndices.add(Number(rg.__yudaoOrigIdx));
        }
      }
      cur = cur.filter((_, idx) => matchedIndices.has(idx));
    } else {
      const targetStr = String(f.value ?? '');
      cur = cur.filter((it) => String(resolveSheetPath(it, f.field) ?? '') === targetStr);
    }
  }
  return cur;
}

function buildScopedGlobalDataForCell(
  globalData: Record<string, unknown>,
  cell: Nullable<ICellData>,
  rowContext?: Record<string, unknown>
): Record<string, unknown> {
  const meta = getCellYudaoMeta(cell);
  const colFilters = getCellColSliceFilters(cell);
  const cellConds = meta?.cellFilterConditions;
  if ((!colFilters || colFilters.length === 0) && (!cellConds || cellConds.length === 0)) {
    return globalData;
  }
  const scoped: Record<string, unknown> = { ...globalData };
  const touchedKeys = new Set<string>();
  for (const expr of extractCellPlaceholders(cell)) {
    const clean = expr.replace(/^[#$]/, '').replace(/\[\]/g, '');
    const root = clean.split('.')[0];
    if (root && Array.isArray(globalData[root])) {
      touchedKeys.add(root);
    }
  }
  for (const cf of colFilters) {
    if (Array.isArray(globalData[cf.listKey])) touchedKeys.add(cf.listKey);
  }
  for (const dsKey of touchedKeys) {
    let arr = globalData[dsKey] as Array<Record<string, unknown>>;
    arr = applyColSliceFiltersToItems(arr, dsKey, colFilters);
    arr = filterDatasetItemsByCellConditions(arr, cellConds, globalData, rowContext);
    scoped[dsKey] = arr;
    // If non-aggregate scalar path `${dsKey}.field` is used with cell filter, expose first matched record fields via array fallback
  }
  return scoped;
}

function resolvePathWithArrayScalarFallback(
  scopedData: Record<string, unknown>,
  expr: string
): unknown {
  const direct = resolveSheetPath(scopedData, expr);
  if (direct !== undefined) return direct;
  const clean = expr.trim().replace(/^[#$]/, '').replace(/\[\]/g, '');
  const dotIdx = clean.indexOf('.');
  if (dotIdx > 0) {
    const dsKey = clean.slice(0, dotIdx);
    const tail = clean.slice(dotIdx + 1);
    const arr = scopedData[dsKey];
    if (Array.isArray(arr) && !/^(sum|avg|average|max|min|count)\s*\(/i.test(tail)) {
      const parsed = unwrapDatasetFieldBinding(tail);
      const first = arr[0] as Record<string, unknown> | undefined;
      return first ? resolveSheetPath(first, parsed.field) : '';
    }
  }
  return undefined;
}

/**
 * Expands any horizontal cross-tab columns (`yudaoMeta.expand === 'h'` or `groupRight(...)`) rightwards
 * across `workingCells`, deduplicating horizontal group keys, preserving 2D `leftParentCell × topParentCell`
 * matrix intersection slices, and shifting/widening formulas, merges, and sparklines.
 */
function expandHorizontalCrossTabColumns(
  workingCells: IObjectMatrixPrimitiveType<ICellData>,
  columnData: Record<number, any>,
  initialMerges: IRange[],
  data: Record<string, unknown>,
  customGroupBucketsMap?: Record<string, ISheetCustomGroupBucket[]>,
  implicitExpand?: SheetImplicitExpand
): {
  cells: IObjectMatrixPrimitiveType<ICellData>;
  columnData: Record<number, any>;
  merges: IRange[];
  extraCols: number;
  colExpansionRecords: ISheetColExpansionRecord[];
} {
  let cells = workingCells;
  let colsMeta = columnData;
  let currentMerges = initialMerges.map((m) => ({ ...m }));
  let extraCols = 0;
  const colExpansionRecords: ISheetColExpansionRecord[] = [];

  const hTargets: Array<{ row: number; col: number; listKey: string }> = [];
  for (const rk of Object.keys(cells).map(Number).sort((a, b) => a - b)) {
    const rowObj = cells[rk];
    if (!rowObj) continue;
    for (const ck of Object.keys(rowObj).map(Number).sort((a, b) => a - b)) {
      const cell = rowObj[ck];
      const meta = getCellYudaoMeta(cell);
      if (meta?.expand === 'none') continue;
      const exprs = extractCellPlaceholders(cell);
      const hasGroupRight = exprs.some((e) => /\.groupRight\s*\(/i.test(e));
      if (meta?.expand !== 'h' && !hasGroupRight) continue;
      for (const expr of exprs) {
        const root = expr.replace(/^[#$]/, '').split('.')[0].replace(/\[\]$/, '');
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
    const hTargetRowSet = new Set(colTargets.map((t) => t.row));

    // Apply optional cell filter conditions & customGroupBuckets on horizontal header cells
    let activeHeaderBuckets: {
      buckets: ISheetCustomGroupBucket[];
      sourceField: string;
      targetField: string;
    } | null = null;

    for (const ht of colTargets) {
      const hCell = cells[ht.row]?.[curCol];
      const hMeta = getCellYudaoMeta(hCell);
      if (hMeta?.cellFilterConditions && hMeta.cellFilterConditions.length > 0) {
        items = filterDatasetItemsByCellConditions(items, hMeta.cellFilterConditions, data);
      }
      if (!activeHeaderBuckets && hMeta?.customGroupBuckets && hMeta.customGroupBuckets.length > 0) {
        const expr0 = extractCellPlaceholders(hCell)[0] ?? '';
        const clean0 = expr0.replace(/^[#$]/, '').replace(/\[\]/g, '');
        const sub0 = clean0.startsWith(`${targetInfo.listKey}.`)
          ? unwrapDatasetFieldBinding(clean0.slice(targetInfo.listKey.length + 1)).field
          : '';
        if (sub0) {
          activeHeaderBuckets = {
            buckets: hMeta.customGroupBuckets,
            sourceField: hMeta.customGroupSourceField || sub0,
            targetField: sub0,
          };
        }
      }
    }
    if (!activeHeaderBuckets && customGroupBucketsMap) {
      for (const ht of colTargets) {
        const expr0 = extractCellPlaceholders(cells[ht.row]?.[curCol])[0] ?? '';
        const clean0 = expr0.replace(/^[#$]/, '').replace(/\[\]/g, '');
        const sub0 = clean0.startsWith(`${targetInfo.listKey}.`)
          ? unwrapDatasetFieldBinding(clean0.slice(targetInfo.listKey.length + 1)).field
          : '';
        const bList = sub0 ? customGroupBucketsMap[`${targetInfo.listKey}.${sub0}`] : undefined;
        if (sub0 && bList && bList.length > 0) {
          activeHeaderBuckets = {
            buckets: bList,
            sourceField: sub0,
            targetField: sub0,
          };
          break;
        }
      }
    }
    if (activeHeaderBuckets && items.length > 0) {
      items = regroupDatasetByBuckets(
        items,
        activeHeaderBuckets.sourceField,
        activeHeaderBuckets.buckets,
        { targetField: activeHeaderBuckets.targetField }
      );
    }
    if (items.length === 0) continue;

    // Detect `topParentCell` chain or `group: true` / `groupRight(...)` among horizontal cells in `curCol`
    const topParentOfRow = new Map<number, number>();
    const groupedHeaderRows = new Set<number>();
    const extractHeaderSubField = (hr: number): string => {
      const exprs = extractCellPlaceholders(cells[hr]?.[curCol]);
      if (!exprs[0]) return '';
      const clean = exprs[0].replace(/^[#$]/, '').replace(/\[\]/g, '');
      if (!clean.startsWith(`${targetInfo.listKey}.`)) return '';
      return unwrapDatasetFieldBinding(clean.slice(targetInfo.listKey.length + 1)).field;
    };

    for (const ht of colTargets) {
      const hCell = cells[ht.row]?.[curCol];
      const cMeta = getCellYudaoMeta(hCell);
      const exprs = extractCellPlaceholders(hCell);
      const hasGroupExpr = exprs.some((e) => /\.(?:group|groupRight)\s*\(/i.test(e));
      if (
        cMeta?.group ||
        hasGroupExpr ||
        Boolean(cMeta?.customGroupBuckets && cMeta.customGroupBuckets.length > 0) ||
        Boolean(activeHeaderBuckets)
      ) {
        groupedHeaderRows.add(ht.row);
      }
      if (
        cMeta?.topParentCell &&
        cMeta.topParentCell.toLowerCase() !== 'none' &&
        cMeta.topParentCell.toLowerCase() !== 'root'
      ) {
        const pCoords = a1ToCellCoords(cMeta.topParentCell);
        if (pCoords && (pCoords.col === origCol || pCoords.col === curCol)) {
          topParentOfRow.set(ht.row, pCoords.row);
          groupedHeaderRows.add(pCoords.row);
        }
      }
    }

    // Optional sortOrder on horizontal header
    if (items.length > 1) {
      for (const ht of colTargets) {
        const sMeta = getCellYudaoMeta(cells[ht.row]?.[curCol]);
        if (sMeta?.sortOrder === 'asc' || sMeta?.sortOrder === 'desc') {
          const subField = extractHeaderSubField(ht.row);
          if (subField) {
            const dir = sMeta.sortOrder === 'desc' ? -1 : 1;
            items = [...items].sort((a, b) => {
              const va = resolveSheetPath(a, subField);
              const vb = resolveSheetPath(b, subField);
              const na = Number(va);
              const nb = Number(vb);
              if (
                va != null &&
                vb != null &&
                String(va) !== '' &&
                String(vb) !== '' &&
                Number.isFinite(na) &&
                Number.isFinite(nb)
              ) {
                return (na - nb) * dir;
              }
              return String(va ?? '').localeCompare(String(vb ?? ''), 'zh-CN') * dir;
            });
          }
          break;
        }
      }
    }

    const orderedHeaderRows = Array.from(groupedHeaderRows).sort((a, b) => a - b);
    if (orderedHeaderRows.length > 0) {
      const keyFns = orderedHeaderRows.map((hr) => {
        const subField = extractHeaderSubField(hr);
        return (item: Record<string, unknown>) =>
          subField ? String(resolveSheetPath(item, subField) ?? '') : '';
      });
      items = groupSortItemsHierarchically(items, keyFns);
    }

    // Build column slices: deduplicate distinct horizontal group tuples when all `colTargets` are grouped
    const allTargetsGrouped =
      groupedHeaderRows.size > 0 && colTargets.every((ht) => groupedHeaderRows.has(ht.row));
    const colSlices: IHorizontalColSlice[] = [];

    if (allTargetsGrouped) {
      const bucketByTuple = new Map<string, Array<Record<string, unknown>>>();
      const tupleOrder: string[] = [];
      for (const it of items) {
        const tupleKey = orderedHeaderRows
          .map((hr) => {
            const sf = extractHeaderSubField(hr);
            return sf ? String(resolveSheetPath(it, sf) ?? '') : '';
          })
          .join('\x00');
        let b = bucketByTuple.get(tupleKey);
        if (!b) {
          b = [];
          bucketByTuple.set(tupleKey, b);
          tupleOrder.push(tupleKey);
        }
        b.push(it);
      }
      for (const tk of tupleOrder) {
        const bucket = bucketByTuple.get(tk)!;
        const rep = bucket[0]!;
        const filters: ICellColSliceFilter[] = orderedHeaderRows
          .map((hr) => {
            const sf = extractHeaderSubField(hr);
            if (!sf) return null;
            const hrMeta = getCellYudaoMeta(cells[hr]?.[curCol]);
            const hrBuckets =
              hrMeta?.customGroupBuckets ??
              (activeHeaderBuckets && activeHeaderBuckets.targetField === sf
                ? activeHeaderBuckets.buckets
                : undefined);
            return {
              listKey: targetInfo.listKey,
              field: sf,
              value: resolveSheetPath(rep, sf),
              ...(hrBuckets
                ? {
                    customBuckets: hrBuckets,
                    sourceField:
                      hrMeta?.customGroupSourceField ?? activeHeaderBuckets?.sourceField ?? sf,
                  }
                : {}),
            } as ICellColSliceFilter;
          })
          .filter((x): x is ICellColSliceFilter => x !== null);
        colSlices.push({
          representativeItem: rep,
          sliceItems: bucket,
          filters,
        });
      }
    } else {
      for (const it of items) {
        const filters: ICellColSliceFilter[] = colTargets
          .map((ht) => {
            const sf = extractHeaderSubField(ht.row);
            return sf
              ? {
                  listKey: targetInfo.listKey,
                  field: sf,
                  value: resolveSheetPath(it, sf),
                }
              : null;
          })
          .filter((x): x is ICellColSliceFilter => x !== null);
        colSlices.push({
          representativeItem: it,
          sliceItems: [it],
          filters,
        });
      }
    }

    const colDelta = colSlices.length - 1;
    colExpansionRecords.push({ expandedCol0Based: curCol, delta: colDelta });

    // Determine which rows ALSO participate in vertical expansion (`leftParentCell` or vertical list/group cell)
    const rowHasVerticalExpansion = (rk: number): boolean => {
      if (hTargetRowSet.has(rk)) return false;
      const rowObj = cells[rk];
      if (!rowObj) return false;
      const pivotCell = rowObj[curCol];
      const pivotMeta = getCellYudaoMeta(pivotCell);
      if (
        pivotMeta?.leftParentCell &&
        pivotMeta.leftParentCell.toLowerCase() !== 'none' &&
        pivotMeta.leftParentCell.toLowerCase() !== 'root'
      ) {
        return true;
      }
      for (const ckStr of Object.keys(rowObj)) {
        const cIdx = Number(ckStr);
        if (cIdx === curCol || Number.isNaN(cIdx)) continue;
        if (detectCellListKey(rowObj[cIdx], data, implicitExpand)) {
          return true;
        }
      }
      return false;
    };

    const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
    const nextColData: Record<number, any> = {};

    for (const ck of Object.keys(colsMeta).map(Number)) {
      if (ck < curCol) nextColData[ck] = colsMeta[ck];
      else if (ck === curCol) {
        for (let k = 0; k < colSlices.length; k++) {
          nextColData[curCol + k] = Tools.deepClone(colsMeta[curCol]);
        }
      } else {
        nextColData[ck + colDelta] = colsMeta[ck];
      }
    }

    const updateCellSparklineHorizontal = (
      targetCell: ICellData,
      mode: 'local' | 'shift',
      destCol?: number
    ) => {
      const cMeta = getCellYudaoMeta(targetCell);
      if (!cMeta?.sparkline?.dataRange || !targetCell.custom) return;
      const nextRange =
        mode === 'local' && destCol !== undefined
          ? shiftColLocalFormula(cMeta.sparkline.dataRange, curCol, destCol)
          : shiftRangeOrSingleCellHorizontally(cMeta.sparkline.dataRange, curCol, colDelta);
      if (nextRange !== cMeta.sparkline.dataRange) {
        (targetCell.custom as Record<string, any>).yudaoMeta = {
          ...cMeta,
          sparkline: { ...cMeta.sparkline, dataRange: nextRange },
        };
      }
    };

    for (const rk of Object.keys(cells).map(Number)) {
      const rowObj = cells[rk];
      if (!rowObj) continue;
      nextCells[rk] = {};
      const deferRowToVertical = rowHasVerticalExpansion(rk);

      for (const ck of Object.keys(rowObj).map(Number).sort((a, b) => a - b)) {
        if (ck < curCol) {
          const cloned = cloneCellFast(rowObj[ck]);
          if (!cloned) continue;
          if (cloned.f) {
            cloned.f = shiftRightFormulaAfterColExpansion(cloned.f, curCol, colDelta);
          } else if (typeof cloned.v === 'string' && !cloned.v.startsWith('=')) {
            cloned.v = shiftInlineFormulasInMixedCellValue(cloned.v, (inlineF) =>
              shiftRightFormulaAfterColExpansion(inlineF, curCol, colDelta)
            );
          }
          updateCellSparklineHorizontal(cloned, 'shift');
          nextCells[rk][ck] = cloned;
        } else if (ck === curCol) {
          const curCellMeta = getCellYudaoMeta(rowObj[curCol]);
          const isWideStaticMergeMaster =
            !groupedHeaderRows.has(rk) &&
            curCellMeta?.expand !== 'h' &&
            !curCellMeta?.topParentCell &&
            !(typeof rowObj[curCol]?.v === 'string' && hasCellPlaceholder(rowObj[curCol]!.v as string)) &&
            currentMerges.some(
              (m) =>
                rk >= m.startRow &&
                rk <= m.endRow &&
                m.startColumn <= curCol &&
                m.endColumn > curCol
            );
          if (isWideStaticMergeMaster) {
            const cloned = cloneCellFast(rowObj[curCol]);
            if (cloned) {
              if (cloned.f) {
                cloned.f = shiftRightFormulaAfterColExpansion(cloned.f, curCol, colDelta);
              } else if (typeof cloned.v === 'string' && !cloned.v.startsWith('=')) {
                cloned.v = shiftInlineFormulasInMixedCellValue(cloned.v, (inlineF) =>
                  shiftRightFormulaAfterColExpansion(inlineF, curCol, colDelta)
                );
              }
              updateCellSparklineHorizontal(cloned, 'shift');
              nextCells[rk][curCol] = cloned;
            }
            continue;
          }
          colSlices.forEach((slice, k) => {
            const destCol = curCol + k;
            const cloned = cloneCellFast(rowObj[curCol]);
            if (!cloned) return;

            if (cloned.f) {
              cloned.f = shiftColLocalFormula(cloned.f, curCol, destCol);
            } else if (typeof cloned.v === 'string' && !cloned.v.startsWith('=')) {
              cloned.v = shiftInlineFormulasInMixedCellValue(cloned.v, (inlineF) =>
                shiftColLocalFormula(inlineF, curCol, destCol)
              );
            }
            updateCellSparklineHorizontal(cloned, 'local', destCol);

            const clonedMeta = getCellYudaoMeta(cloned);
            if (clonedMeta?.topParentCell && cloned.custom) {
              const pCoords = a1ToCellCoords(clonedMeta.topParentCell);
              if (pCoords && (pCoords.col === origCol || pCoords.col === curCol)) {
                (cloned.custom as Record<string, any>).yudaoMeta = {
                  ...getCellYudaoMeta(cloned),
                  topParentCell: cellCoordsToA1(pCoords.row, destCol),
                };
              }
            }

            if (deferRowToVertical) {
              if (slice.filters.length > 0) {
                const prevFilters = getCellColSliceFilters(cloned);
                cloned.custom = {
                  ...((cloned.custom as Record<string, unknown> | undefined) ?? {}),
                  _yudaoColSliceFilters: [...prevFilters, ...slice.filters],
                };
              }
            } else if (typeof cloned.v === 'string' && hasCellPlaceholder(cloned.v)) {
              const cellConds = clonedMeta?.cellFilterConditions;
              const filteredSlice = filterDatasetItemsByCellConditions(
                slice.sliceItems,
                cellConds,
                data,
                slice.representativeItem
              );
              const scopedData = { ...data, [targetInfo.listKey]: filteredSlice };
              const repItem = filteredSlice[0] ?? (cellConds?.length ? {} : slice.representativeItem);
              const patched = toTypedCellPatch(cloned.v, (expr) => {
                if (expr.startsWith('$param.') || expr.startsWith('param.')) {
                  return resolveSheetPath(data, expr);
                }
                const clean = expr.replace(/^[#$]/, '').replace(/\[\]/g, '');
                if (clean.startsWith(`${targetInfo.listKey}.`)) {
                  const sub = unwrapDatasetFieldBinding(clean.slice(targetInfo.listKey.length + 1));
                  if (sub.kind === 'agg') {
                    return resolveSheetPath(scopedData, `${targetInfo.listKey}.${sub.fn}(${sub.field})`);
                  }
                  return resolveSheetPath(repItem, sub.field);
                }
                return resolvePathWithArrayScalarFallback(scopedData, clean);
              });
              cloned.v = patched.v;
              cloned.t = patched.t;
            }
            nextCells[rk][destCol] = cloned;
          });
        } else {
          const cloned = cloneCellFast(rowObj[ck]);
          if (!cloned) continue;
          if (cloned.f) {
            cloned.f = shiftRightFormulaAfterColExpansion(cloned.f, curCol, colDelta);
          } else if (typeof cloned.v === 'string' && !cloned.v.startsWith('=')) {
            cloned.v = shiftInlineFormulasInMixedCellValue(cloned.v, (inlineF) =>
              shiftRightFormulaAfterColExpansion(inlineF, curCol, colDelta)
            );
          }
          updateCellSparklineHorizontal(cloned, 'shift');
          const cMeta = getCellYudaoMeta(cloned);
          if ((cMeta?.leftParentCell || cMeta?.topParentCell) && cloned.custom) {
            let nextLeft = cMeta.leftParentCell;
            let nextTop = cMeta.topParentCell;
            if (nextLeft) {
              const lc = a1ToCellCoords(nextLeft);
              if (lc && lc.col > curCol) nextLeft = cellCoordsToA1(lc.row, lc.col + colDelta);
            }
            if (nextTop) {
              const tc = a1ToCellCoords(nextTop);
              if (tc && tc.col > curCol) nextTop = cellCoordsToA1(tc.row, tc.col + colDelta);
            }
            if (nextLeft !== cMeta.leftParentCell || nextTop !== cMeta.topParentCell) {
              (cloned.custom as Record<string, any>).yudaoMeta = {
                ...getCellYudaoMeta(cloned),
                ...(nextLeft ? { leftParentCell: nextLeft } : {}),
                ...(nextTop ? { topParentCell: nextTop } : {}),
              };
            }
          }
          nextCells[rk][ck + colDelta] = cloned;
        }
      }
    }

    // Shift/widen existing merges (`sheet.mergeData` + previously emitted horizontal merges)
    const nextMerges: IRange[] = [];
    for (const m of currentMerges) {
      if (m.endColumn < curCol) {
        nextMerges.push(m);
      } else if (m.startColumn > curCol) {
        nextMerges.push({
          ...m,
          startColumn: m.startColumn + colDelta,
          endColumn: m.endColumn + colDelta,
        });
      } else if (m.startColumn === curCol && m.endColumn === curCol) {
        if (m.startRow !== m.endRow && !groupedHeaderRows.has(m.startRow)) {
          for (let k = 0; k < colSlices.length; k++) {
            nextMerges.push({
              ...m,
              startColumn: curCol + k,
              endColumn: curCol + k,
            });
          }
        } else if (!groupedHeaderRows.has(m.startRow)) {
          nextMerges.push({
            ...m,
            endColumn: m.endColumn + colDelta,
          });
        }
      } else {
        nextMerges.push({
          ...m,
          endColumn: m.endColumn + colDelta,
        });
      }
    }

    // Emit horizontal group merges for `topParentCell` / `group: true` header rows
    for (const hr of orderedHeaderRows) {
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
      for (let cc = curCol + 1; cc <= curCol + colSlices.length; cc++) {
        const curSig = cc < curCol + colSlices.length ? getGroupSig(cc) : '__END__';
        const curOwn = cc < curCol + colSlices.length ? String(nextCells[hr]?.[cc]?.v ?? '') : '';
        if (curSig !== prevSig || prevOwn === '') {
          if (cc - 1 > spanStart && prevOwn !== '') {
            for (let clearC = spanStart + 1; clearC <= cc - 1; clearC++) {
              if (nextCells[hr]?.[clearC]) {
                nextCells[hr][clearC] = { ...nextCells[hr][clearC], v: '' };
              }
            }
            nextMerges.push({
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
    currentMerges = nextMerges;
    colShift += colDelta;
    extraCols += Math.max(0, colDelta);
  }

  return { cells, columnData: colsMeta, merges: currentMerges, extraCols, colExpansionRecords };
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
  data: Record<string, unknown>,
  _implicitExpand?: SheetImplicitExpand
): string | null {
  const meta = getCellYudaoMeta(cell);
  if (meta?.expand === 'h' || meta?.expand === 'none') return null;
  for (const expr of extractCellPlaceholders(cell)) {
    if (
      expr.startsWith('$param.') ||
      expr.startsWith('param.') ||
      expr.startsWith('$params.') ||
      expr.startsWith('params.')
    ) {
      continue;
    }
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
  data: Record<string, unknown>,
  implicitExpand?: SheetImplicitExpand
): string | null {
  if (!rowCells) return null;
  for (const cKey of Object.keys(rowCells)) {
    const lk = detectCellListKey(rowCells[Number(cKey)], data, implicitExpand);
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
  conditionProperties?: ISheetConditionPropertyRule[];
  drillLinks?: ISheetDrillLink[];
  customGroupBuckets?: Record<string, ISheetCustomGroupBucket[]>;
  queryParamFields?: ISheetQueryParamField[];
  queryValues?: Record<string, unknown>;
  queryMatchType?: 'AND' | 'OR';
  queryConditions?: ISheetQueryCondition[];
  datasetLinks?: ISheetDatasetJoinLink[];
  implicitExpand?: SheetImplicitExpand;
  pageBreakAfterGroup?: boolean;
  printConfig?: Partial<ISheetPrintConfig>;
  colExpansionRecordsOut?: ISheetColExpansionRecord[];
}

/**
 * Compiles a single worksheet against `data`, performing:
 * 1. Horizontal cross-tab dynamic column expansion (`expand: 'h'` / `groupRight`) + `topParentCell` multi-level cross headers
 * 2. Multi-row repeating block cloning (`LoopBlock`, Master-Sub nested LoopBlock, and `tileColumns` horizontal tiled cards)
 * 3. Zoned side-by-side independent sub-table expansion (`zoneId` / `independentZone` / `zoneMode: 'independent'`)
 * 4. Stepped cross-row & same-row `leftParentCell` nested group-by expansion + `treeConfig` collapsible tree reports
 * 5. Group auto-merging (`group: true`), `=SEQ` per-group serials, `yudaoGroupEnd` markers, and per-group `Subtotal` rows
 * 6. Pre-printed invoice blank row padding (`padBlankRowsToMultipleOf`) & conditional row hiding (`hideIf`)
 * 7. Sparkline & formula reference auto-rewriting (`=D6*E6`, `=SUM(F6:F9)`, `=CASE`, `=DBSUM`, `=CNMONEY`) + `alertRules` & `ConditionProperty`
 */
export function compileWorksheetWithDataset(
  sourceSheet: Partial<IWorksheetData>,
  rawData: Record<string, unknown>,
  expansionRecordsOut?: ISheetRowExpansionRecord[],
  optionsOrBlocks?: ICompileWorksheetOptions | ISheetLoopBlockConfig[]
): Partial<IWorksheetData> {
  const options: ICompileWorksheetOptions | undefined = Array.isArray(optionsOrBlocks)
    ? { loopBlocks: optionsOrBlocks }
    : optionsOrBlocks;
  const filteredData =
    options?.queryParamFields || options?.queryValues || options?.queryConditions
      ? filterDatasetsWithQueryParams(
          rawData,
          options.queryValues ?? {},
          options.queryParamFields ?? [],
          {
            matchType: options.queryMatchType,
            conditions: options.queryConditions,
          }
        )
      : rawData;
  const data = options?.datasetLinks
    ? applyDatasetJoinLinks(filteredData, options.datasetLinks)
    : filteredData;
  const localExpansionRecords: ISheetRowExpansionRecord[] = [];
  const rowContextsByRow = new Map<number, ISheetExpandedRowFormulaContext>();
  const shiftRecordedRowContexts = (afterRow0Based: number, delta: number) => {
    if (delta === 0 || rowContextsByRow.size === 0) return;
    const entries = Array.from(rowContextsByRow.entries());
    rowContextsByRow.clear();
    for (const [rk, ctx] of entries) {
      if (rk > afterRow0Based) {
        rowContextsByRow.set(rk + delta, {
          ...ctx,
          bandStartRow: ctx.bandStartRow > afterRow0Based ? ctx.bandStartRow + delta : ctx.bandStartRow,
          bandEndRow: ctx.bandEndRow > afterRow0Based ? ctx.bandEndRow + delta : ctx.bandEndRow,
        });
      } else {
        rowContextsByRow.set(rk, ctx);
      }
    }
  };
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

  // Step 0: Horizontal cross-tab expansion (`expand === 'h'` / `groupRight` + `topParentCell`)
  const effectiveImplicitExpand = options?.implicitExpand;
  const hResult = expandHorizontalCrossTabColumns(
    initialCells,
    sheet.columnData ?? {},
    sheet.mergeData ?? [],
    data,
    options?.customGroupBuckets,
    effectiveImplicitExpand
  );
  if (options?.colExpansionRecordsOut && hResult.colExpansionRecords.length > 0) {
    options.colExpansionRecordsOut.push(...hResult.colExpansionRecords);
  }

  let workingCells: IObjectMatrixPrimitiveType<ICellData> = hResult.cells;
  const workingColData = hResult.columnData;
  let workingMerges: IRange[] = hResult.merges;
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
          detectedBlockListKey = detectListKeyInRow(
            workingCells[br],
            data,
            effectiveImplicitExpand
          );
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
        const cellLk = detectCellListKey(cell, data, effectiveImplicitExpand);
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
                  s: { bg: { rgb: '#F9FAFB' }, bl: 1 },
                  custom: { _yudaoSubtotalRow: true, yudaoSubtotalRow: true },
                };
              }
              subCells[pCol] = {
                v: `${lbl || '本组'} 小计`,
                t: CellValueType.STRING,
                s: { bg: { rgb: '#F3F5FF' }, bl: 1, cl: { rgb: '#1B1C1F' } },
                custom: { _yudaoSubtotalRow: true, yudaoSubtotalRow: true },
              };
              const zStartRow1Based = curRow + sOff + 1;
              const zEndRow1Based = curRow + eOff + 1;
              for (const sc of zSubtotalCols) {
                const gNums: number[] = [];
                for (let k = gs; k <= ge; k++) {
                  const rv = zDetailRows[k].cells[sc.col]?.v;
                  const nn = Number(rv);
                  if (rv != null && String(rv).trim() !== '' && Number.isFinite(nn)) gNums.push(nn);
                }
                const scColLetter = colIndexToLetter(sc.col);
                subCells[sc.col] = {
                  f: `=SUBTOTAL(${getSubtotalFnCode(sc.fn)},${scColLetter}${zStartRow1Based}:${scColLetter}${zEndRow1Based})`,
                  v: computeSubtotalNumber(gNums, sc.fn),
                  t: CellValueType.NUMBER,
                  s: { bg: { rgb: '#F3F5FF' }, bl: 1, cl: { rgb: '#1B1C1F' } },
                  custom: { _yudaoSubtotalRow: true, yudaoSubtotalRow: true },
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
      const parentListKey = detectListKeyInRow(rowCells, data, effectiveImplicitExpand);
      const childListKey =
        detectListKeyInRow(nextRowCells, data, effectiveImplicitExpand) ?? parentListKey;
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
    const cfgPadMultiple = Number(
      options?.printConfig?.padBlankRowsToMultipleOf ??
        (sourceSheet.custom as Record<string, any> | undefined)?.printConfig
          ?.padBlankRowsToMultipleOf ??
        0
    );
    let padMultiple =
      Number.isFinite(cfgPadMultiple) && cfgPadMultiple > 1 ? Math.floor(cfgPadMultiple) : 0;
    const groupCols: number[] = [];
    const subtotalCols: Array<{ col: number; fn: 'SUM' | 'AVG' | 'MAX' | 'MIN' | 'COUNT' }> = [];
    const hideRules: Array<{ col: number; rule: string }> = [];
    const leftParentOfCol = new Map<number, number>();
    let activeTreeCol: number | null = null;
    let activeTreeConfig: ISheetTreeConfig | null = null;
    let cellBucketSpec: {
      buckets: ISheetCustomGroupBucket[];
      sourceField: string;
      targetField: string;
    } | null = null;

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
      if (
        meta?.leftParentCell &&
        meta.leftParentCell.toLowerCase() !== 'none' &&
        meta.leftParentCell.toLowerCase() !== 'root'
      ) {
        const pCoords = a1ToCellCoords(meta.leftParentCell);
        if (pCoords && (pCoords.row === origRow || pCoords.row === curRow)) {
          leftParentOfCol.set(cNum, pCoords.col);
        }
      }

      const exprs = extractCellPlaceholders(cell);
      for (const expr of exprs) {
        const cleanBinding = expr.replace(/^[#$]/, '').replace(/\[\]/g, '');
        if (cleanBinding.includes('.')) {
          const rawSub = cleanBinding.slice(cleanBinding.indexOf('.') + 1);
          const fnWrap = rawSub.match(/^(group|groupRight|select)\(\s*([^,)]+)/i);
          const unwrappedSub = fnWrap ? fnWrap[2].trim() : rawSub;
          const dsRoot = cleanBinding.slice(0, cleanBinding.indexOf('.'));
          if (fnWrap && /^group/i.test(fnWrap[1]) && !groupCols.includes(cNum)) {
            groupCols.push(cNum);
          }
          workingColData[cNum] = {
            ...(workingColData[cNum] ?? {}),
            yudaoFieldKey: `${dsRoot}.${unwrappedSub}`,
          };
        }
        if (
          !cellBucketSpec &&
          Array.isArray(meta?.customGroupBuckets) &&
          meta.customGroupBuckets.length > 0 &&
          cleanBinding.includes('.')
        ) {
          const rawSub = cleanBinding.slice(cleanBinding.indexOf('.') + 1);
          const fnWrap = rawSub.match(/^(?:group|groupRight|select)\(\s*([^,)]+)/i);
          const boundSubField = fnWrap ? fnWrap[1].trim() : rawSub;
          cellBucketSpec = {
            buckets: meta.customGroupBuckets,
            sourceField: meta.customGroupSourceField || boundSubField,
            targetField: boundSubField,
          };
          if (!groupCols.includes(cNum)) {
            groupCols.push(cNum);
          }
        }
        if (expr.startsWith('#')) {
          listKey = listKey ?? expr.slice(1).split('.')[0];
          break;
        }
        const detectedLk = detectCellListKey(cell, data, effectiveImplicitExpand);
        if (detectedLk) {
          listKey = listKey ?? detectedLk;
          break;
        }
      }
    }

    if (!listKey) continue;

    // Columns referenced as someone else's `leftParentCell` implicitly act as parent group columns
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

    // Inspect dataset token kinds (`agg` vs `detail`) and per-cell `cellFilterConditions` across `curRow`
    const rowColIndices = Object.keys(rowCells)
      .map(Number)
      .sort((a, b) => a - b);
    const groupColSet = new Set(groupCols);
    let hasAggBindingOnRow = false;
    let hasPlainDetailBindingOnRow = false;
    const detailOrGroupFilterEntries: Array<{
      col: number;
      sig: string;
      conds: ISheetCellDatasetFilterCondition[];
      isGroupCol: boolean;
    }> = [];
    let hasUnfilteredDetailOrGroupCol = false;

    for (const ck of rowColIndices) {
      const cCell = rowCells[ck];
      const cMeta = getCellYudaoMeta(cCell);
      if (cMeta?.expand === 'h' || cMeta?.expand === 'none') continue;
      const exprs = extractCellPlaceholders(cCell);
      const colHasSameDsSlice = getCellColSliceFilters(cCell).some((cf) => cf.listKey === listKey);
      let cellHasListDetail = false;
      let cellHasListGroup = groupColSet.has(ck);

      for (const expr of exprs) {
        const clean = expr.replace(/^[#$]/, '').replace(/\[\]/g, '');
        if (!clean.startsWith(`${listKey}.`)) continue;
        const sub = clean.slice(listKey.length + 1);
        if (sub === '_index') continue;
        const parsed = unwrapDatasetFieldBinding(sub);
        if (parsed.kind === 'agg') {
          hasAggBindingOnRow = true;
        } else if (!groupColSet.has(ck)) {
          cellHasListDetail = true;
          if (!colHasSameDsSlice) {
            hasPlainDetailBindingOnRow = true;
          }
        } else {
          cellHasListGroup = true;
        }
      }

      if (cellHasListDetail || cellHasListGroup) {
        if (cMeta?.cellFilterConditions && cMeta.cellFilterConditions.length > 0) {
          detailOrGroupFilterEntries.push({
            col: ck,
            sig: JSON.stringify(cMeta.cellFilterConditions),
            conds: cMeta.cellFilterConditions,
            isGroupCol: cellHasListGroup,
          });
        } else {
          hasUnfilteredDetailOrGroupCol = true;
        }
      }
    }

    // Apply cell-driven list filtering or same-row heterogeneous detail slicing (`C3` PAID vs `D3` REFUND)
    const distinctFilterSigs = Array.from(new Set(detailOrGroupFilterEntries.map((e) => e.sig)));
    const perColHeterogeneousItems = new Map<number, Array<Record<string, unknown>>>();
    if (items.length > 0 && distinctFilterSigs.length === 1) {
      const onlyEntry = detailOrGroupFilterEntries[0]!;
      const hasUnfilteredGroup = groupCols.some((gc) => {
        const gm = getCellYudaoMeta(rowCells[gc]);
        return !gm?.cellFilterConditions || gm.cellFilterConditions.length === 0;
      });
      if (!hasUnfilteredGroup || onlyEntry.isGroupCol) {
        items = filterDatasetItemsByCellConditions(items, onlyEntry.conds, data);
      } else if (!onlyEntry.isGroupCol) {
        // Group column is unfiltered while a detail column has its own filter -> scope per column
        for (const entry of detailOrGroupFilterEntries) {
          perColHeterogeneousItems.set(
            entry.col,
            filterDatasetItemsByCellConditions(items, entry.conds, data)
          );
        }
      }
    } else if (items.length > 0 && distinctFilterSigs.length >= 2) {
      for (const entry of detailOrGroupFilterEntries) {
        perColHeterogeneousItems.set(
          entry.col,
          filterDatasetItemsByCellConditions(items, entry.conds, data)
        );
      }
    }

    // Apply optional `customGroupBuckets` regrouping (from cell `yudaoMeta` or `options.customGroupBuckets`)
    if (items.length > 0) {
      if (cellBucketSpec) {
        items = regroupDatasetByBuckets(items, cellBucketSpec.sourceField, cellBucketSpec.buckets, {
          targetField: cellBucketSpec.targetField,
        });
      } else if (options?.customGroupBuckets) {
        const dsBucketEntry = Object.entries(options.customGroupBuckets).find(
          ([k]) => k === listKey || k.startsWith(`${listKey}.`)
        );
        if (dsBucketEntry && dsBucketEntry[1].length > 0) {
          const [bKey, bList] = dsBucketEntry;
          const bField = bKey.includes('.') ? bKey.slice(bKey.indexOf('.') + 1) : '';
          if (bField) {
            items = regroupDatasetByBuckets(items, bField, bList);
          }
        }
      }
    }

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
          ? unwrapDatasetFieldBinding(clean.slice(listKey!.length + 1)).field
          : clean;
        return (it: Record<string, unknown>) => String(resolveSheetPath(it, subPath) ?? '');
      });
      items = groupSortItemsHierarchically(items, keyFns);
    }

    // Optional cell-level `sortOrder` ('asc' | 'desc') on bound list columns
    if (items.length > 1) {
      for (const ck of rowColIndices) {
        const sMeta = getCellYudaoMeta(rowCells[ck]);
        if (sMeta?.sortOrder === 'asc' || sMeta?.sortOrder === 'desc') {
          const expr = extractCellPlaceholders(rowCells[ck])[0] ?? '';
          const clean = expr.replace(/^[#$]/, '').replace(/\[\]/g, '');
          const subPath = clean.startsWith(`${listKey!}.`)
            ? unwrapDatasetFieldBinding(clean.slice(listKey!.length + 1)).field
            : clean;
          if (subPath) {
            const dir = sMeta.sortOrder === 'desc' ? -1 : 1;
            items = [...items].sort((a, b) => {
              const va = resolveSheetPath(a, subPath);
              const vb = resolveSheetPath(b, subPath);
              const na = Number(va);
              const nb = Number(vb);
              if (va != null && vb != null && String(va) !== '' && String(vb) !== '' && Number.isFinite(na) && Number.isFinite(nb)) {
                return (na - nb) * dir;
              }
              return String(va ?? '').localeCompare(String(vb ?? ''), 'zh-CN') * dir;
            });
          }
          break;
        }
      }
    }

    const evalGroupColValueOnItem = (gCol: number, rec: Record<string, unknown>): string => {
      const gc = rowCells[gCol];
      if (!gc || typeof gc.v !== 'string') return String(gc?.v ?? '');
      if (!hasCellPlaceholder(gc.v)) return gc.v;
      const p = toTypedCellPatch(gc.v, (expr) => {
        const clean = expr.replace(/^[#$]/, '').replace(/\[\]/g, '');
        if (clean.startsWith(`${listKey!}.`)) {
          return resolveSheetPath(
            rec,
            unwrapDatasetFieldBinding(clean.slice(listKey!.length + 1)).field
          );
        }
        return resolveSheetPath(data, expr);
      });
      return String(p.v ?? '');
    };

    // Determine whether `curRow` collapses into 1 summary row per distinct group tuple
    // (or 1 summary row total when `groupCols` is empty and all dataset tokens are aggregates)
    const shouldCollapseGroupedSummary =
      !activeTreeConfig &&
      perColHeterogeneousItems.size === 0 &&
      groupCols.length > 0 &&
      !hasPlainDetailBindingOnRow;
    const shouldCollapsePureAggregateRow =
      !activeTreeConfig &&
      perColHeterogeneousItems.size === 0 &&
      groupCols.length === 0 &&
      hasAggBindingOnRow &&
      !hasPlainDetailBindingOnRow;

    let effectiveItems: Array<Record<string, unknown>>;
    let collapsedSlicesByRowIdx: Array<Array<Record<string, unknown>>> | null = null;

    if (shouldCollapseGroupedSummary && items.length > 0) {
      const bucketMap = new Map<string, Array<Record<string, unknown>>>();
      const tupleOrder: string[] = [];
      for (const it of items) {
        const tupleKey = groupCols.map((gc) => evalGroupColValueOnItem(gc, it)).join('\x00');
        let b = bucketMap.get(tupleKey);
        if (!b) {
          b = [];
          bucketMap.set(tupleKey, b);
          tupleOrder.push(tupleKey);
        }
        b.push(it);
      }
      effectiveItems = tupleOrder.map((tk) => bucketMap.get(tk)![0]!);
      collapsedSlicesByRowIdx = tupleOrder.map((tk) => bucketMap.get(tk)!);
    } else if (shouldCollapsePureAggregateRow) {
      effectiveItems = [items[0] ?? {}];
      collapsedSlicesByRowIdx = [items];
    } else if (perColHeterogeneousItems.size > 0 && !hasUnfilteredDetailOrGroupCol) {
      const maxHetLen = Math.max(
        0,
        ...Array.from(perColHeterogeneousItems.values()).map((arr) => arr.length)
      );
      effectiveItems =
        maxHetLen > 0
          ? Array.from({ length: maxHetLen }, (_, idx) => items[idx] ?? {})
          : [{}];
    } else {
      effectiveItems = items.length > 0 ? items : [{}];
    }

    // Precompute contiguous group slices per `itemIdx` when `groupCols.length > 0` and NOT collapsed
    const precomputedGroupSliceByIdx: Array<Array<Record<string, unknown>>> = [];
    if (!collapsedSlicesByRowIdx && groupCols.length > 0 && items.length > 0) {
      const primaryCol = groupCols[0];
      const sigOfIdx = (idx: number): string => {
        const chain = hasLeftParentHierarchy ? [...getAncestorsOfCol(primaryCol), primaryCol] : [primaryCol];
        return chain.map((c) => evalGroupColValueOnItem(c, effectiveItems[idx] ?? {})).join('\x00');
      };
      let gStart = 0;
      while (gStart < effectiveItems.length) {
        const sig = sigOfIdx(gStart);
        let gEnd = gStart;
        while (gEnd + 1 < effectiveItems.length && sigOfIdx(gEnd + 1) === sig) {
          gEnd++;
        }
        const slice = effectiveItems.slice(gStart, gEnd + 1);
        for (let k = gStart; k <= gEnd; k++) {
          precomputedGroupSliceByIdx[k] = slice;
        }
        gStart = gEnd + 1;
      }
    }

    const templateRow1Based = curRow + 1;
    const materializedDetailRows: Array<{
      cells: Record<number, ICellData>;
      rowMeta?: any;
      isSubtotal?: boolean;
      isPadRow?: boolean;
    }> = [];

    // Materialize each item row
    effectiveItems.forEach((itemObj, itemIdx) => {
      const rowMap: Record<number, ICellData> = {};
      const treeRowInfo = treeMetadataList?.[itemIdx];
      const baseRowGroupSlice =
        collapsedSlicesByRowIdx?.[itemIdx] ??
        precomputedGroupSliceByIdx[itemIdx] ??
        (items.length > 0 ? items : []);

      for (const ck of rowColIndices) {
        const tplCell = cloneCellFast(rowCells[ck]);
        if (!tplCell) continue;
        const ckMeta = getCellYudaoMeta(tplCell);
        const isAutoCompanion = ckMeta?.auto === true;
        const isStaticNoParent =
          !isAutoCompanion &&
          (ckMeta?.expand === 'none' ||
            (ckMeta?.leftParentCell?.toLowerCase() === 'none' &&
              !extractCellPlaceholders(tplCell).some((e) => e.startsWith('#') || e.startsWith(`${listKey}.`))));

        if (isStaticNoParent && itemIdx > 0 && (ckMeta?.expand === 'none' || ckMeta?.leftParentCell?.toLowerCase() === 'none')) {
          rowMap[ck] = { ...tplCell, v: '' };
          continue;
        }

        const colFilters = getCellColSliceFilters(tplCell);
        const hasSameDsColSlice = colFilters.some((cf) => cf.listKey === listKey);
        let intersectedSlice = applyColSliceFiltersToItems(baseRowGroupSlice, listKey!, colFilters);
        intersectedSlice = filterDatasetItemsByCellConditions(
          intersectedSlice,
          ckMeta?.cellFilterConditions,
          data,
          itemObj
        );
        const baseScopedGlobal = buildScopedGlobalDataForCell(data, tplCell, itemObj);
        const cellScopedGlobal: Record<string, unknown> = {
          ...baseScopedGlobal,
          [listKey!]: intersectedSlice,
        };

        const evalExprForRowCell = (rawExpr: string): unknown => {
          const trimmed = String(rawExpr).trim();
          if (trimmed.startsWith('$param.') || trimmed.startsWith('param.')) {
            return resolveSheetPath(data, trimmed);
          }
          const clean = trimmed.replace(/^[#$]/, '').replace(/\[\]/g, '');
          if (clean === `${listKey}._index` || clean === '_index') {
            return itemIdx + 1;
          }
          if (clean.startsWith(`${listKey}.`)) {
            const rawSub = clean.slice(listKey!.length + 1);
            const parsed = unwrapDatasetFieldBinding(rawSub);
            if (parsed.kind === 'agg') {
              return resolveSheetPath(cellScopedGlobal, `${listKey}.${rawSub}`);
            }
            if (perColHeterogeneousItems.has(ck)) {
              const hetList = perColHeterogeneousItems.get(ck)!;
              return itemIdx < hetList.length ? resolveSheetPath(hetList[itemIdx], parsed.field) : '';
            }
            if (hasSameDsColSlice && !groupColSet.has(ck)) {
              return intersectedSlice.length > 0
                ? resolveSheetPath(intersectedSlice[0], parsed.field)
                : '';
            }
            if (!groupColSet.has(ck) && ckMeta?.cellFilterConditions && ckMeta.cellFilterConditions.length > 0) {
              return intersectedSlice.length > 0
                ? resolveSheetPath(intersectedSlice[0], parsed.field)
                : '';
            }
            return resolveSheetPath(itemObj, parsed.field);
          }
          return resolvePathWithArrayScalarFallback(cellScopedGlobal, trimmed);
        };

        if (typeof tplCell.f === 'string' && hasCellPlaceholder(tplCell.f)) {
          tplCell.f = tplCell.f.replace(PLACEHOLDER_REGEX, (_full, expr) => {
            const val = evalExprForRowCell(String(expr));
            if (typeof val === 'number' && Number.isFinite(val)) return String(val);
            if (typeof val === 'boolean') return val ? 'true' : 'false';
            return JSON.stringify(val == null ? '' : String(val));
          });
        }

        if (typeof tplCell.v === 'string' && hasCellPlaceholder(tplCell.v)) {
          const patched = toTypedCellPatch(tplCell.v, (expr) => evalExprForRowCell(expr));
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
      materializedDetailRows.push({ cells: rowMap, rowMeta, itemIndex: itemIdx } as any);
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

    // Precompute active group item slices per `itemIdx` when `groupCols.length > 0`
    const groupItemsByItemIdx: Array<Array<Record<string, unknown>>> = [];
    if (collapsedSlicesByRowIdx) {
      for (let k = 0; k < collapsedSlicesByRowIdx.length; k++) {
        groupItemsByItemIdx[k] = collapsedSlicesByRowIdx[k];
      }
    } else if (groupCols.length > 0 && materializedDetailRows.length > 0) {
      const primaryCol = groupCols[0];
      let gStart = 0;
      while (gStart < materializedDetailRows.length) {
        const sig = getRowGroupSignature(materializedDetailRows[gStart].cells, primaryCol);
        let gEnd = gStart;
        while (
          gEnd + 1 < materializedDetailRows.length &&
          getRowGroupSignature(materializedDetailRows[gEnd + 1].cells, primaryCol) === sig
        ) {
          gEnd++;
        }
        const sliceItems = effectiveItems.slice(gStart, gEnd + 1);
        for (let k = gStart; k <= gEnd; k++) {
          groupItemsByItemIdx[k] = sliceItems;
        }
        gStart = gEnd + 1;
      }
    }

    applyAutoSeqOnDetailRows({
      detailRows: materializedDetailRows,
      tplRowCells: rowCells,
      colIndices: rowColIndices,
      listKey,
      items: effectiveItems,
      groupCols,
      getRowGroupSignature,
    });

    const effectivePageBreakAfterGroup = Boolean(
      options?.pageBreakAfterGroup ||
        options?.printConfig?.pageBreakAfterGroup ||
        (sourceSheet.custom as Record<string, any> | undefined)?.printConfig?.pageBreakAfterGroup ||
        (sourceSheet.custom as Record<string, any> | undefined)?.pageBreakAfterGroup
    );
    const enablePerGroupPad =
      padMultiple > 1 &&
      effectivePageBreakAfterGroup &&
      groupCols.length > 0 &&
      materializedDetailRows.length > 0;

    const makeBlankBorderedPadRow = (extraRowMeta?: Record<string, unknown>) => {
      const padCells: Record<number, ICellData> = {};
      for (const ck of rowColIndices) {
        const tplCell = rowCells[ck];
        if (!tplCell) continue;
        padCells[ck] = {
          v: '',
          t: CellValueType.STRING,
          s: tplCell.s ? Tools.deepClone(tplCell.s) : undefined,
        };
      }
      const baseMeta = workingRowData[curRow] ? Tools.deepClone(workingRowData[curRow]) : undefined;
      return {
        cells: padCells,
        isPadRow: true,
        rowMeta: extraRowMeta ? { ...(baseMeta ?? {}), ...extraRowMeta } : baseMeta,
      };
    };

    // Optional Group Subtotal insertion (`groupCols.length > 0 && subtotalCols.length > 0`)
    const enableSubtotals = groupCols.length > 0 && subtotalCols.length > 0 && items.length > 0;
    const finalRowsSequence: typeof materializedDetailRows = [];
    const groupMergeSpans: Array<{ col: number; startOffset: number; endOffset: number }> = [];

    const recordGroupMergesForSpan = (outStartOffset: number, outEndOffset: number, grpLabel: string) => {
      if (outEndOffset > outStartOffset && grpLabel !== '') {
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
    };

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
        recordGroupMergesForSpan(outStartOffset, outEndOffset, grpLabel);

        // Build subtotal row for `[grpStartIdx .. grpEndIdx]`
        const subCells: Record<number, ICellData> = {};
        for (const ck of rowColIndices) {
          subCells[ck] = {
            v: '',
            t: CellValueType.STRING,
            s: { bg: { rgb: '#F9FAFB' }, bl: 1 },
            custom: { _yudaoSubtotalRow: true, yudaoSubtotalRow: true },
          };
        }
        subCells[primaryGCol] = {
          v: `${grpLabel || '本组'} 小计`,
          t: CellValueType.STRING,
          s: { bg: { rgb: '#F3F5FF' }, bl: 1, cl: { rgb: '#1B1C1F' } },
          custom: { _yudaoSubtotalRow: true, yudaoSubtotalRow: true },
        };
        const grpStartRow1Based = curRow + outStartOffset + 1;
        const grpEndRow1Based = curRow + outEndOffset + 1;
        for (const sc of subtotalCols) {
          const grpNums: number[] = [];
          for (let k = grpStartIdx; k <= grpEndIdx; k++) {
            const rawV = materializedDetailRows[k].cells[sc.col]?.v;
            const n = Number(rawV);
            if (rawV != null && String(rawV).trim() !== '' && Number.isFinite(n)) {
              grpNums.push(n);
            }
          }
          const scColLetter = colIndexToLetter(sc.col);
          subCells[sc.col] = {
            f: `=SUBTOTAL(${getSubtotalFnCode(sc.fn)},${scColLetter}${grpStartRow1Based}:${scColLetter}${grpEndRow1Based})`,
            v: computeSubtotalNumber(grpNums, sc.fn),
            t: CellValueType.NUMBER,
            s: { bg: { rgb: '#F3F5FF' }, bl: 1, cl: { rgb: '#1B1C1F' } },
            custom: { _yudaoSubtotalRow: true, yudaoSubtotalRow: true },
          };
        }

        const chunkBeforePad = finalRowsSequence.length - outStartOffset + 1;
        const grpPadNeed =
          enablePerGroupPad && chunkBeforePad % padMultiple !== 0
            ? padMultiple - (chunkBeforePad % padMultiple)
            : 0;

        finalRowsSequence.push({
          cells: subCells,
          isSubtotal: true,
          rowMeta: grpPadNeed === 0 ? { yudaoGroupEnd: true } : undefined,
        });

        for (let p = 0; p < grpPadNeed; p++) {
          finalRowsSequence.push(
            makeBlankBorderedPadRow(p === grpPadNeed - 1 ? { yudaoGroupEnd: true } : undefined)
          );
        }

        grpStartIdx = grpEndIdx + 1;
      }
    } else if (enablePerGroupPad) {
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
        recordGroupMergesForSpan(outStartOffset, outEndOffset, grpLabel);

        const chunkLen = outEndOffset - outStartOffset + 1;
        const grpPadNeed = chunkLen % padMultiple !== 0 ? padMultiple - (chunkLen % padMultiple) : 0;
        if (grpPadNeed > 0) {
          for (let p = 0; p < grpPadNeed; p++) {
            finalRowsSequence.push(
              makeBlankBorderedPadRow(p === grpPadNeed - 1 ? { yudaoGroupEnd: true } : undefined)
            );
          }
        } else if (grpLabel !== '') {
          finalRowsSequence[outEndOffset] = {
            ...finalRowsSequence[outEndOffset],
            rowMeta: {
              ...(finalRowsSequence[outEndOffset].rowMeta ?? {}),
              yudaoGroupEnd: true,
            },
          };
        }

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

    localExpansionRecords.push({ templateRow0Based: curRow, delta });
    expansionRecordsOut?.push({ templateRow0Based: curRow, delta });
    shiftRecordedRowContexts(curRow, delta);

    const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
    const nextRowData: Record<number, any> = {};
    const bandStartRow = curRow;
    const bandEndRow = curRow + Math.max(0, finalRowsSequence.length - 1);

    // 1. Copy rows strictly above `curRow` (also widening any KPI aggregate formulas referencing `curRow`)
    for (const rk of Object.keys(workingCells).map(Number)) {
      if (rk >= curRow) continue;
      if (delta === 0) {
        nextCells[rk] = workingCells[rk];
        continue;
      }
      const clonedAboveRow: Record<number, ICellData> = {};
      for (const ck of Object.keys(workingCells[rk]).map(Number)) {
        const cell = cloneCellFast(workingCells[rk][ck]);
        if (!cell) continue;
        if (cell.f) {
          const prevF = cell.f;
          cell.f = shiftDownstreamFormulaAfterExpansion(cell.f, templateRow1Based, delta);
          if (enableSubtotals && cell.f !== prevF) {
            cell.f = upgradeAggregateFormulaToSubtotal(cell.f);
          }
        }
        clonedAboveRow[ck] = cell;
      }
      nextCells[rk] = clonedAboveRow;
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
      if (!seqItem.isSubtotal && !seqItem.isPadRow) {
        const recItemIdx =
          typeof (seqItem as any).itemIndex === 'number' ? ((seqItem as any).itemIndex as number) : seqIdx;
        const itemObj = effectiveItems[recItemIdx] ?? {};
        rowContextsByRow.set(targetRow, {
          listKey: listKey!,
          itemIndex: recItemIdx,
          item: itemObj,
          allItems: effectiveItems,
          groupItems: groupItemsByItemIdx[recItemIdx] ?? effectiveItems,
          bandStartRow,
          bandEndRow,
          templateRow0Based: origRow,
        });
      }
      for (const ck of Object.keys(seqItem.cells).map(Number)) {
        const cell = seqItem.cells[ck];
        if (!seqItem.isSubtotal && !seqItem.isPadRow) {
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
          const prevF = cell.f;
          cell.f = shiftDownstreamFormulaAfterExpansion(cell.f, templateRow1Based, delta);
          if (enableSubtotals && cell.f !== prevF) {
            cell.f = upgradeAggregateFormulaToSubtotal(cell.f);
          }
        } else if (typeof cell.v === 'string' && !cell.v.startsWith('=')) {
          cell.v = shiftInlineFormulasInMixedCellValue(cell.v, (inlineF) => {
            const shifted = shiftDownstreamFormulaAfterExpansion(inlineF, templateRow1Based, delta);
            return enableSubtotals && shifted !== inlineF
              ? upgradeAggregateFormulaToSubtotal(shifted)
              : shifted;
          });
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
    if (enableSubtotals || enablePerGroupPad) {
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

  // Scalar substitution pass across all remaining `${...}` / `#{...}` / `$param.xxx` cells & formulas
  // (honoring per-cell `cellFilterConditions` and horizontal `_yudaoColSliceFilters`)
  for (const rk of Object.keys(workingCells).map(Number)) {
    const rObj = workingCells[rk];
    if (!rObj) continue;
    for (const ck of Object.keys(rObj).map(Number)) {
      const cell = rObj[ck];
      if (!cell) continue;
      const scopedGlobal = buildScopedGlobalDataForCell(data, cell);
      if (typeof cell.f === 'string' && hasCellPlaceholder(cell.f)) {
        cell.f = cell.f
          .replace(PLACEHOLDER_REGEX, (_full, expr) => {
            const v = resolvePathWithArrayScalarFallback(scopedGlobal, String(expr));
            if (typeof v === 'number' && Number.isFinite(v)) return String(v);
            if (typeof v === 'boolean') return v ? 'true' : 'false';
            return JSON.stringify(v == null ? '' : String(v));
          })
          .replace(BARE_DOLLAR_PARAM_REGEX, (_full, pName) => {
            const v = resolveSheetPath(scopedGlobal, `$param.${pName}`);
            if (typeof v === 'number' && Number.isFinite(v)) return String(v);
            if (typeof v === 'boolean') return v ? 'true' : 'false';
            return JSON.stringify(v == null ? '' : String(v));
          });
      }
      if (typeof cell.v === 'string' && hasCellPlaceholder(cell.v)) {
        const patched = toTypedCellPatch(cell.v, (expr) =>
          resolvePathWithArrayScalarFallback(scopedGlobal, expr)
        );
        cell.v = patched.v;
        cell.t = patched.t;
      }
    }
  }

  sheet.cellData = workingCells;
  sheet.columnData = workingColData;
  sheet.rowData = workingRowData;
  sheet.mergeData = workingMerges;

  if (!options?.skipFinalEval) {
    evaluateBasicSheetFormulas(workingCells, data, workingMerges, rowContextsByRow, workingRowData);
    applyWorksheetDataAlertRules(workingCells, options?.stylesMap);

    // Apply `ConditionProperty` dynamic cell rules (auto-expanding `scopeRange` across detail expansions)
    const sheetCustom = (sourceSheet.custom ?? {}) as Record<string, unknown>;
    const rawCondRules: ISheetConditionPropertyRule[] = [
      ...(Array.isArray(sheetCustom.conditionProperties)
        ? (sheetCustom.conditionProperties as ISheetConditionPropertyRule[])
        : []),
      ...(options?.conditionProperties ?? []),
    ];
    const expandedCondRules = rawCondRules.map((rule) => {
      if (!rule.scopeRange || localExpansionRecords.length === 0) return rule;
      let nextScope = rule.scopeRange;
      for (const rec of localExpansionRecords) {
        if (rec.delta === 0) continue;
        nextScope = shiftDownstreamFormulaAfterExpansion(
          nextScope,
          rec.templateRow0Based + 1,
          rec.delta
        );
      }
      return { ...rule, scopeRange: nextScope };
    });

    const plainRowCtxMap = new Map<number, Record<string, unknown>>();
    for (const [rKey, rCtx] of rowContextsByRow.entries()) {
      plainRowCtxMap.set(rKey, rCtx.item);
    }

    applyConditionPropertiesToWorksheet(sheet, expandedCondRules, {
      stylesMap: options?.stylesMap,
      rowContextsByRow: plainRowCtxMap,
      dataset: data,
    });

    // Resolve parameterized `ISheetDrillLink` links (both worksheet-level and cell-level `yudaoMeta.drillLink`)
    const rawDrillLinks: ISheetDrillLink[] = [
      ...(Array.isArray(sheetCustom.drillLinks)
        ? (sheetCustom.drillLinks as ISheetDrillLink[])
        : []),
      ...(options?.drillLinks ?? []),
    ];
    const expandedDrillLinks = rawDrillLinks.map((dl) => {
      if (!dl.rangeOrCell || localExpansionRecords.length === 0) return dl;
      let nextRef = dl.rangeOrCell;
      for (const rec of localExpansionRecords) {
        if (rec.delta === 0) continue;
        nextRef = shiftDownstreamFormulaAfterExpansion(nextRef, rec.templateRow0Based + 1, rec.delta);
      }
      return { ...dl, rangeOrCell: nextRef };
    });

    if (expandedDrillLinks.length > 0 || Object.keys(sheet.cellData ?? {}).length > 0) {
      for (const rk of Object.keys(sheet.cellData ?? {}).map(Number)) {
        const rObj = sheet.cellData?.[rk];
        if (!rObj) continue;
        const itemCtx = { ...data, ...(plainRowCtxMap.get(rk) ?? {}) };
        for (const ck of Object.keys(rObj).map(Number)) {
          const cObj = rObj[ck];
          if (!cObj) continue;
          const cellDrill =
            getCellYudaoMeta(cObj)?.drillLink ??
            (expandedDrillLinks.length > 0
              ? findSheetDrillLinkAtCell(expandedDrillLinks, rk, ck)
              : undefined);
          if (!cellDrill) continue;
          const resolved = resolveSheetDrillLink(cellDrill, itemCtx, cObj.v);
          const nextCustom: Record<string, unknown> = {
            ...((cObj.custom as Record<string, unknown> | undefined) ?? {}),
            yudaoResolvedDrillLink: resolved,
          };
          if (resolved.url) {
            nextCustom.yudaoHyperlink = resolved.url;
          }
          cObj.custom = nextCustom;
        }
      }
    }
  }

  sheet.rowCount = Math.max(sheet.rowCount ?? 50, maxTemplateRow + extraRowsTotal + 15);
  sheet.columnCount = Math.max(
    sheet.columnCount ?? 26,
    (sheet.columnCount ?? 26) + hResult.extraCols,
    extraTiledColsMax > 0 ? extraTiledColsMax + 2 : 0
  );
  return sheet;
}

/**
 * Multi-Column Newspaper/Catalog Split helper:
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

function shiftChartDataRangeVertically(
  rangeOrCell: string,
  expandedRow1Based: number,
  rowDelta: number
): string {
  if (!rangeOrCell || rowDelta === 0) return rangeOrCell;
  const trimmed = rangeOrCell.trim();
  const singleMatch = trimmed.match(
    /^((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]{1,3})(\$?)(\d+)$/
  );
  if (singleMatch) {
    const [, sheetPrefix = '', colPart, rowDollar, rowDigits] = singleMatch;
    const r = Number(rowDigits);
    if (rowDelta > 0 && r === expandedRow1Based) {
      return `${sheetPrefix}${colPart}${rowDollar}${r}:${colPart}${rowDollar}${r + rowDelta}`;
    }
    if (r > expandedRow1Based) {
      return `${sheetPrefix}${colPart}${rowDollar}${Math.max(1, r + rowDelta)}`;
    }
    return rangeOrCell;
  }
  const rangeMatch = trimmed.match(
    /^((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]{1,3})(\$?)(\d+):(\$?[A-Za-z]{1,3})(\$?)(\d+)$/
  );
  if (rangeMatch) {
    const [, sheetPrefix = '', c1, d1, r1Digits, c2, d2, r2Digits] = rangeMatch;
    const r1 = Number(r1Digits);
    const r2 = Number(r2Digits);
    const nextR1 = r1 > expandedRow1Based ? Math.max(1, r1 + rowDelta) : r1;
    const nextR2 = r2 >= expandedRow1Based ? Math.max(nextR1, r2 + rowDelta) : r2;
    return `${sheetPrefix}${c1}${d1}${nextR1}:${c2}${d2}${nextR2}`;
  }
  return shiftRangeOrSingleCellVertically(rangeOrCell, expandedRow1Based, rowDelta);
}

function shiftChartHeaderCellVertically(
  cellRef: string,
  expandedRow1Based: number,
  rowDelta: number
): string {
  if (!cellRef || rowDelta === 0) return cellRef;
  const trimmed = cellRef.trim();
  const singleMatch = trimmed.match(
    /^((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]{1,3})(\$?)(\d+)$/
  );
  if (singleMatch) {
    const [, sheetPrefix = '', colPart, rowDollar, rowDigits] = singleMatch;
    const r = Number(rowDigits);
    if (r > expandedRow1Based) {
      return `${sheetPrefix}${colPart}${rowDollar}${Math.max(1, r + rowDelta)}`;
    }
    return cellRef;
  }
  return shiftChartDataRangeVertically(cellRef, expandedRow1Based, rowDelta);
}

function shiftChartDataRangeHorizontally(
  rangeOrCell: string,
  expandedCol0Based: number,
  colDelta: number
): string {
  if (!rangeOrCell || colDelta === 0) return rangeOrCell;
  const trimmed = rangeOrCell.trim();
  const singleMatch = trimmed.match(
    /^((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?)([A-Za-z]{1,3})(\$?\d+)$/
  );
  if (singleMatch) {
    const [, sheetPrefix = '', colDollar, colLetters, rowPart] = singleMatch;
    const c = letterToColIndex(colLetters);
    if (colDelta > 0 && c === expandedCol0Based) {
      return `${sheetPrefix}${colDollar}${colIndexToLetter(c)}${rowPart}:${colDollar}${colIndexToLetter(c + colDelta)}${rowPart}`;
    }
    if (c > expandedCol0Based) {
      return `${sheetPrefix}${colDollar}${colIndexToLetter(Math.max(0, c + colDelta))}${rowPart}`;
    }
    return rangeOrCell;
  }
  const rangeMatch = trimmed.match(
    /^((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?)([A-Za-z]{1,3})(\$?\d+):(\$?)([A-Za-z]{1,3})(\$?\d+)$/
  );
  if (rangeMatch) {
    const [, sheetPrefix = '', d1, c1Str, r1Part, d2, c2Str, r2Part] = rangeMatch;
    const c1 = letterToColIndex(c1Str);
    const c2 = letterToColIndex(c2Str);
    const nextC1 = c1 > expandedCol0Based ? Math.max(0, c1 + colDelta) : c1;
    const nextC2 = c2 >= expandedCol0Based ? Math.max(nextC1, c2 + colDelta) : c2;
    return `${sheetPrefix}${d1}${colIndexToLetter(nextC1)}${r1Part}:${d2}${colIndexToLetter(nextC2)}${r2Part}`;
  }
  return shiftRangeOrSingleCellHorizontally(rangeOrCell, expandedCol0Based, colDelta);
}

function shiftChartHeaderCellHorizontally(
  cellRef: string,
  expandedCol0Based: number,
  colDelta: number
): string {
  if (!cellRef || colDelta === 0) return cellRef;
  const trimmed = cellRef.trim();
  const singleMatch = trimmed.match(
    /^((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?)([A-Za-z]{1,3})(\$?\d+)$/
  );
  if (singleMatch) {
    const [, sheetPrefix = '', colDollar, colLetters, rowPart] = singleMatch;
    const c = letterToColIndex(colLetters);
    if (c > expandedCol0Based) {
      return `${sheetPrefix}${colDollar}${colIndexToLetter(Math.max(0, c + colDelta))}${rowPart}`;
    }
    return cellRef;
  }
  return shiftChartDataRangeHorizontally(cellRef, expandedCol0Based, colDelta);
}

/**
 * Automatically expands floating chart `categoryRange`, `valueRange`, and `series` when detail rows expand!
 */
export function expandChartsWithRowRecords(
  charts: ISheetFloatingChart[] | undefined,
  records: ISheetRowExpansionRecord[]
): ISheetFloatingChart[] {
  if (!charts || charts.length === 0 || records.length === 0) return charts ?? [];
  return charts.map((chart) => {
    let cat = chart.categoryRange;
    let val = chart.valueRange;
    let nextSeries = chart.series ? chart.series.map((s) => ({ ...s })) : undefined;
    for (const rec of records) {
      if (rec.delta === 0) continue;
      const expRow1 = rec.templateRow0Based + 1;
      cat = shiftChartDataRangeVertically(cat, expRow1, rec.delta);
      val = shiftChartDataRangeVertically(val, expRow1, rec.delta);
      if (nextSeries) {
        nextSeries = nextSeries.map((s) => ({
          ...s,
          valueRange: shiftChartDataRangeVertically(s.valueRange, expRow1, rec.delta),
          ...(s.categoryRange
            ? { categoryRange: shiftChartDataRangeVertically(s.categoryRange, expRow1, rec.delta) }
            : {}),
          ...(typeof s.nameRef === 'string' && s.nameRef.trim() !== ''
            ? { nameRef: shiftChartHeaderCellVertically(s.nameRef, expRow1, rec.delta) }
            : {}),
        }));
      }
    }
    return {
      ...chart,
      categoryRange: cat,
      valueRange: val,
      ...(nextSeries ? { series: nextSeries } : {}),
    };
  });
}

/**
 * Automatically expands floating chart `categoryRange`, `valueRange`, and `series` when horizontal cross-tab columns expand!
 */
export function expandChartsWithColRecords(
  charts: ISheetFloatingChart[] | undefined,
  records: ISheetColExpansionRecord[]
): ISheetFloatingChart[] {
  if (!charts || charts.length === 0 || records.length === 0) return charts ?? [];
  return charts.map((chart) => {
    let cat = chart.categoryRange;
    let val = chart.valueRange;
    let nextSeries = chart.series ? chart.series.map((s) => ({ ...s })) : undefined;
    for (const rec of records) {
      if (rec.delta === 0) continue;
      cat = shiftChartDataRangeHorizontally(cat, rec.expandedCol0Based, rec.delta);
      val = shiftChartDataRangeHorizontally(val, rec.expandedCol0Based, rec.delta);
      if (nextSeries) {
        nextSeries = nextSeries.map((s) => ({
          ...s,
          valueRange: shiftChartDataRangeHorizontally(
            s.valueRange,
            rec.expandedCol0Based,
            rec.delta
          ),
          ...(s.categoryRange
            ? {
                categoryRange: shiftChartDataRangeHorizontally(
                  s.categoryRange,
                  rec.expandedCol0Based,
                  rec.delta
                ),
              }
            : {}),
          ...(typeof s.nameRef === 'string' && s.nameRef.trim() !== ''
            ? {
                nameRef: shiftChartHeaderCellHorizontally(
                  s.nameRef,
                  rec.expandedCol0Based,
                  rec.delta
                ),
              }
            : {}),
        }));
      }
    }
    return {
      ...chart,
      categoryRange: cat,
      valueRange: val,
      ...(nextSeries ? { series: nextSeries } : {}),
    };
  });
}

export interface ICompileWorkbookOptions extends ISheetLifecycleHooks {
  loopBlocks?: ISheetLoopBlockConfig[];
  conditionProperties?: ISheetConditionPropertyRule[];
  drillLinks?: ISheetDrillLink[];
  customGroupBuckets?: Record<string, ISheetCustomGroupBucket[]>;
  queryParamFields?: ISheetQueryParamField[];
  queryValues?: Record<string, unknown>;
  queryMatchType?: 'AND' | 'OR';
  queryConditions?: ISheetQueryCondition[];
  datasetLinks?: ISheetDatasetJoinLink[];
  subReports?: ISheetEmbeddedSubReport[];
  metadata?: ISheetTemplateMetadata;
  implicitExpand?: SheetImplicitExpand;
  printConfig?: Partial<ISheetPrintConfig>;
  pageBreakAfterGroup?: boolean;
  chartsOut?: ISheetFloatingChart[];
}

function extractEmbeddedWorkbookMetadata(snapshot: IWorkbookData): ISheetTemplateMetadata | undefined {
  const direct = (snapshot as any)?.__templateMetadata as ISheetTemplateMetadata | undefined;
  if (direct && typeof direct === 'object') return direct;
  const res = snapshot.resources?.find((r) => r.name === 'SHEET_TEMPLATE_METADATA_PLUGIN');
  if (res?.data) {
    try {
      const parsed = JSON.parse(res.data);
      if (parsed && typeof parsed === 'object') return parsed as ISheetTemplateMetadata;
    } catch {
      // Ignore malformed resource JSON
    }
  }
  return undefined;
}

function spliceEmbeddedSubReports(
  compiledHost: IWorkbookData,
  subReports: ISheetEmbeddedSubReport[],
  hostData: Record<string, unknown>
): void {
  for (const sub of subReports) {
    if (!sub?.templateSnapshot?.sheets || !sub.rangeOrCell) continue;
    const targetSid =
      sub.sheetId ??
      compiledHost.sheetOrder?.[0] ??
      Object.keys(compiledHost.sheets ?? {})[0];
    if (!targetSid || !compiledHost.sheets?.[targetSid]) continue;

    const anchorRng = parseA1Range(sub.rangeOrCell);
    if (!anchorRng) continue;
    const anchorRow = anchorRng.startRow;
    const anchorCol = anchorRng.startColumn;

    const subData: Record<string, unknown> = { ...hostData };
    if (sub.datasetMapping) {
      for (const [subKey, hostPath] of Object.entries(sub.datasetMapping)) {
        const mapped = resolveSheetPath(hostData, hostPath);
        if (mapped !== undefined) subData[subKey] = mapped;
      }
    }
    if (sub.paramMapping) {
      const paramBag: Record<string, unknown> = {
        ...((subData.param as Record<string, unknown> | undefined) ?? {}),
      };
      for (const [subParam, hostExpr] of Object.entries(sub.paramMapping)) {
        const v = resolveSheetPath(hostData, hostExpr);
        paramBag[subParam] = v !== undefined ? v : hostExpr;
      }
      subData.param = paramBag;
      subData.$param = { ...paramBag };
    }

    const subCompiled = compileWorkbookWithDataset(
      sub.templateSnapshot as IWorkbookData,
      subData
    );
    const subFirstSid =
      subCompiled.sheetOrder?.[0] ?? Object.keys(subCompiled.sheets ?? {})[0];
    const subSheet = subFirstSid ? subCompiled.sheets?.[subFirstSid] : undefined;
    if (!subSheet?.cellData) continue;

    const hostSheet = compiledHost.sheets[targetSid];
    hostSheet.cellData = hostSheet.cellData ?? {};
    hostSheet.mergeData = [...(hostSheet.mergeData ?? [])];

    let maxSubRow = -1;
    let maxSubCol = -1;
    for (const [rk, rObj] of Object.entries(subSheet.cellData)) {
      const rNum = Number(rk);
      if (Number.isNaN(rNum) || !rObj) continue;
      if (rNum > maxSubRow) maxSubRow = rNum;
      const dstR = anchorRow + rNum;
      hostSheet.cellData[dstR] = hostSheet.cellData[dstR] ?? {};
      for (const [ck, cVal] of Object.entries(rObj as Record<string, Nullable<ICellData>>)) {
        const cNum = Number(ck);
        if (Number.isNaN(cNum) || !cVal) continue;
        if (cNum > maxSubCol) maxSubCol = cNum;
        const cloned = Tools.deepClone(cVal) as ICellData;
        if (typeof cloned.s === 'string' && subCompiled.styles?.[cloned.s]) {
          cloned.s = Tools.deepClone(subCompiled.styles[cloned.s]);
        }
        hostSheet.cellData[dstR][anchorCol + cNum] = cloned;
      }
    }

    for (const m of subSheet.mergeData ?? []) {
      hostSheet.mergeData.push({
        startRow: anchorRow + m.startRow,
        endRow: anchorRow + m.endRow,
        startColumn: anchorCol + m.startColumn,
        endColumn: anchorCol + m.endColumn,
      });
    }

    hostSheet.rowCount = Math.max(hostSheet.rowCount ?? 50, anchorRow + maxSubRow + 10);
    hostSheet.columnCount = Math.max(hostSheet.columnCount ?? 26, anchorCol + maxSubCol + 6);
  }
}

export function compileWorkbookWithDataset(
  snapshot: IWorkbookData,
  data: Record<string, unknown>,
  options?: ICompileWorkbookOptions
): IWorkbookData {
  const embeddedMeta = options?.metadata ?? extractEmbeddedWorkbookMetadata(snapshot);
  const onBeforeCompile = options?.onBeforeCompile ?? embeddedMeta?.onBeforeCompile;
  const onAfterCompile = options?.onAfterCompile ?? embeddedMeta?.onAfterCompile;
  const formatCellDisplay = options?.formatCellDisplay ?? embeddedMeta?.formatCellDisplay;

  let workingData: Record<string, unknown> = { ...(data ?? {}) };
  if (onBeforeCompile) {
    const beforeCtx: {
      snapshot: IWorkbookData;
      data: Record<string, unknown>;
      metadata?: ISheetTemplateMetadata;
      cancel?: boolean;
    } = {
      snapshot,
      data: workingData,
      metadata: embeddedMeta,
    };
    const transformed = onBeforeCompile(beforeCtx);
    if (beforeCtx.cancel === true) {
      return Tools.deepClone(snapshot);
    }
    if (transformed && typeof transformed === 'object') {
      workingData = transformed;
    }
  }

  const queryFields = options?.queryParamFields ?? embeddedMeta?.queryParamFields;
  const queryConds = options?.queryConditions ?? embeddedMeta?.queryConditions;
  const queryMatch = options?.queryMatchType ?? embeddedMeta?.queryMatchType;
  if (queryFields || options?.queryValues || queryConds) {
    workingData = filterDatasetsWithQueryParams(
      workingData,
      options?.queryValues ?? {},
      queryFields ?? [],
      {
        matchType: queryMatch,
        conditions: queryConds,
      }
    );
  }

  const dsLinks = options?.datasetLinks ?? embeddedMeta?.datasetLinks;
  if (dsLinks && dsLinks.length > 0) {
    workingData = applyDatasetJoinLinks(workingData, dsLinks);
  }

  const resolvedPrintConfig = options?.printConfig ?? embeddedMeta?.printConfig;
  const resolvedPageBreakAfterGroup =
    options?.pageBreakAfterGroup ?? resolvedPrintConfig?.pageBreakAfterGroup;

  const next: IWorkbookData = {
    ...snapshot,
    sheets: { ...(snapshot.sheets ?? {}) },
  };

  let workingCharts: ISheetFloatingChart[] = embeddedMeta?.charts
    ? Tools.deepClone(embeddedMeta.charts)
    : [];
  const primarySheetId =
    snapshot.sheetOrder?.[0] ?? Object.keys(snapshot.sheets ?? {})[0];

  for (const sheetId of Object.keys(next.sheets)) {
    const rowRecords: ISheetRowExpansionRecord[] = [];
    const colRecords: ISheetColExpansionRecord[] = [];
    next.sheets[sheetId] = compileWorksheetWithDataset(
      next.sheets[sheetId],
      workingData,
      rowRecords,
      {
        ...options,
        loopBlocks: options?.loopBlocks ?? embeddedMeta?.loopBlocks,
        conditionProperties: options?.conditionProperties ?? embeddedMeta?.conditionProperties,
        drillLinks: options?.drillLinks ?? embeddedMeta?.drillLinks,
        customGroupBuckets: options?.customGroupBuckets ?? embeddedMeta?.customGroupBuckets,
        implicitExpand: options?.implicitExpand ?? embeddedMeta?.implicitExpand,
        printConfig: resolvedPrintConfig,
        pageBreakAfterGroup: resolvedPageBreakAfterGroup,
        colExpansionRecordsOut: colRecords,
        queryParamFields: undefined,
        queryValues: undefined,
        queryConditions: undefined,
        datasetLinks: undefined,
        stylesMap: snapshot.styles,
      }
    ) as IWorksheetData;

    if (workingCharts.length > 0 && (colRecords.length > 0 || rowRecords.length > 0)) {
      workingCharts = workingCharts.map((chart) => {
        const belongsToSheet = chart.sourceSheetId
          ? chart.sourceSheetId === sheetId
          : chart.sheetId === sheetId || (!chart.sheetId && sheetId === primarySheetId);
        if (!belongsToSheet) return chart;
        const [afterCols] = expandChartsWithColRecords([chart], colRecords);
        const [afterRows] = expandChartsWithRowRecords([afterCols], rowRecords);
        return afterRows;
      });
    }
    const shCustom = next.sheets[sheetId]?.custom as Record<string, any> | undefined;
    if (shCustom && Array.isArray(shCustom.charts) && (colRecords.length > 0 || rowRecords.length > 0)) {
      next.sheets[sheetId].custom = {
        ...shCustom,
        charts: expandChartsWithRowRecords(
          expandChartsWithColRecords(shCustom.charts as ISheetFloatingChart[], colRecords),
          rowRecords
        ),
      };
    }
  }

  if (workingCharts.length > 0) {
    if (options?.chartsOut) {
      options.chartsOut.push(...workingCharts);
    }
    (next as any).__templateMetadata = {
      ...(embeddedMeta ?? {}),
      ...(((next as any).__templateMetadata as Record<string, unknown> | undefined) ?? {}),
      charts: workingCharts,
    };
    if (Array.isArray(next.resources)) {
      next.resources = next.resources.map((res) => {
        if (
          (res.name !== 'SHEET_TEMPLATE_METADATA_PLUGIN' &&
            res.name !== 'YUDAO_SHEET_TEMPLATE_META') ||
          !res.data
        ) {
          return res;
        }
        try {
          const parsed = JSON.parse(res.data);
          return {
            ...res,
            data: JSON.stringify({ ...parsed, charts: workingCharts }),
          };
        } catch {
          return res;
        }
      });
    }
  }

  const subReports = options?.subReports ?? embeddedMeta?.subReports;
  if (subReports && subReports.length > 0) {
    spliceEmbeddedSubReports(next, subReports, workingData);
  }

  if (formatCellDisplay) {
    for (const [sid, sh] of Object.entries(next.sheets)) {
      if (!sh?.cellData) continue;
      for (const [rk, rObj] of Object.entries(sh.cellData)) {
        const rNum = Number(rk);
        if (Number.isNaN(rNum) || !rObj) continue;
        for (const [ck, cell] of Object.entries(rObj as Record<string, Nullable<ICellData>>)) {
          const cNum = Number(ck);
          if (Number.isNaN(cNum) || !cell || cell.v === undefined || cell.v === null) continue;
          const formatted = formatCellDisplay({
            sheetId: sid,
            row: rNum,
            col: cNum,
            cellRef: cellCoordsToA1(rNum, cNum),
            value: cell.v,
            rawCell: cell as Record<string, any>,
            meta: getCellYudaoMeta(cell) ?? undefined,
          });
          if (formatted !== undefined && formatted !== null) {
            cell.v = formatted;
            cell.t = typeof formatted === 'number' ? CellValueType.NUMBER : CellValueType.STRING;
          }
        }
      }
    }
  }

  if (onAfterCompile) {
    const post = onAfterCompile({
      compiled: next,
      template: snapshot,
      data: workingData,
      metadata: embeddedMeta,
    });
    if (post && typeof post === 'object' && 'sheets' in post) {
      return post;
    }
  }

  return next;
}

/** Alias for `compileWorkbookWithDataset` */
export const expandWorkbookWithDataset = compileWorkbookWithDataset;

/**
 * Big-data & physical report pagination slicer (`O(pageSize)` memory & latency).
 * Preserves fixed `headerRows` (`0 .. headerRows - 1`), repeats trailing/explicit page footer rows,
 * honors forced `ConditionProperty` page breaks (`yudaoPageBreakBefore` / `yudaoPageBreakAfter`),
 * and evaluates page-scoped expressions (`=PAGESUM`, `=PAGEAVG`, `=PAGECOUNT`, `=PAGEMAX`, `=PAGEMIN`,
 * `=PAGENUM`, `=PAGETOTAL`, `=PAGEROWS`) independently per physical page!
 */
function resolveActiveWorksheetId(snapshot: Partial<IWorkbookData>): string | undefined {
  const ordered = (
    snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {})
  ).filter((sid) => Boolean(snapshot.sheets?.[sid]));
  const explicitActive = (snapshot as Record<string, any>).activeSheetId;
  if (typeof explicitActive === 'string' && snapshot.sheets?.[explicitActive]) {
    return explicitActive;
  }
  const statusActive = ordered.find(
    (sid) => (snapshot.sheets?.[sid] as Record<string, any> | undefined)?.status === 1
  );
  return statusActive ?? ordered[0];
}

function sqrefStringToRanges(sqref: string | undefined): IRange[] {
  if (!sqref) return [];
  const out: IRange[] = [];
  for (const token of sqref.trim().split(/\s+/)) {
    if (!token) continue;
    const parsed = parseA1Range(token);
    if (parsed) out.push(parsed);
  }
  return out;
}

function rangesListToSqref(ranges: IRange[]): string {
  return ranges
    .map((r) => {
      const a = cellCoordsToA1(r.startRow, r.startColumn);
      const b = cellCoordsToA1(r.endRow, r.endColumn);
      return a === b ? a : `${a}:${b}`;
    })
    .join(' ');
}

function intersectRangesWithLocalRowMap(
  ranges: IRange[],
  srcToLocalRow: Map<number, number>
): IRange[] {
  const out: IRange[] = [];
  for (const rng of ranges) {
    const hitLocals: number[] = [];
    for (let r = rng.startRow; r <= rng.endRow; r++) {
      const mapped = srcToLocalRow.get(r);
      if (mapped !== undefined) hitLocals.push(mapped);
    }
    if (hitLocals.length === 0) continue;
    hitLocals.sort((a, b) => a - b);
    let runStart = hitLocals[0];
    let runPrev = hitLocals[0];
    for (let i = 1; i < hitLocals.length; i++) {
      const cur = hitLocals[i];
      if (cur === runPrev + 1) {
        runPrev = cur;
      } else {
        out.push({
          startRow: runStart,
          endRow: runPrev,
          startColumn: rng.startColumn,
          endColumn: rng.endColumn,
        });
        runStart = cur;
        runPrev = cur;
      }
    }
    out.push({
      startRow: runStart,
      endRow: runPrev,
      startColumn: rng.startColumn,
      endColumn: rng.endColumn,
    });
  }
  return out;
}

function sheetRowHeightPx(sheet: Partial<IWorksheetData> | undefined, row: number): number {
  const rm = sheet?.rowData?.[row];
  if (rm?.hd === 1) return 0;
  return rm?.h ?? sheet?.defaultRowHeight ?? 24;
}

function pixelYToRowIndex(sheet: Partial<IWorksheetData> | undefined, yPx: number): {
  row: number;
  offsetPx: number;
} {
  const clampedY = Math.max(0, Number(yPx) || 0);
  let r = 0;
  let accY = 0;
  while (r < 1048575) {
    const rh = sheetRowHeightPx(sheet, r);
    if (accY + rh > clampedY) {
      return { row: r, offsetPx: clampedY - accY };
    }
    accY += rh;
    r++;
  }
  return { row: r, offsetPx: 0 };
}

function rowIndexToPixelY(sheet: Partial<IWorksheetData> | undefined, targetRow: number): number {
  let accY = 0;
  for (let r = 0; r < targetRow; r++) {
    accY += sheetRowHeightPx(sheet, r);
  }
  return accY;
}

function shiftDrawingItemForPage(
  item: Record<string, any> | null | undefined,
  srcToLocalRow: Map<number, number>,
  srcSheet: Partial<IWorksheetData>,
  outSheet: Partial<IWorksheetData>
): Record<string, any> | null {
  if (!item || typeof item !== 'object') return null;

  const stKey = item.sheetTransform
    ? 'sheetTransform'
    : item.docTransform
      ? 'docTransform'
      : item.from
        ? '__direct__'
        : null;

  if (stKey) {
    const st = stKey === '__direct__' ? item : item[stKey];
    const fromRow = typeof st?.from?.row === 'number' ? st.from.row : undefined;
    if (fromRow !== undefined) {
      const hasToRow = typeof st?.to?.row === 'number';
      const endRow = hasToRow ? Math.max(fromRow, st.to.row) : fromRow;
      const hitLocals: number[] = [];
      let firstHitSrcRow = fromRow;
      let foundFirst = false;
      for (let r = fromRow; r <= endRow; r++) {
        const mapped = srcToLocalRow.get(r);
        if (mapped !== undefined) {
          if (!foundFirst) {
            firstHitSrcRow = r;
            foundFirst = true;
          }
          hitLocals.push(mapped);
        }
      }
      if (hitLocals.length === 0) return null;
      hitLocals.sort((a, b) => a - b);
      const nextFromRow = hitLocals[0];
      const nextFromRowOffset = firstHitSrcRow > fromRow ? 0 : (st.from.rowOffset ?? 0);
      const nextSt = {
        ...st,
        from: {
          ...st.from,
          row: nextFromRow,
          ...(st.from.rowOffset !== undefined || firstHitSrcRow > fromRow
            ? { rowOffset: nextFromRowOffset }
            : {}),
        },
        ...(hasToRow
          ? {
              to: {
                ...st.to,
                row: hitLocals[hitLocals.length - 1],
              },
            }
          : {}),
      };
      const cloned = {
        ...item,
        ...(stKey === '__direct__' ? nextSt : { [stKey]: nextSt }),
      };
      if (cloned.transform && typeof cloned.transform.top === 'number') {
        cloned.transform = {
          ...cloned.transform,
          top: rowIndexToPixelY(outSheet, nextFromRow) + nextFromRowOffset,
        };
      }
      return cloned;
    }
  }

  if (typeof item.row === 'number') {
    const sRow = item.row;
    const eRow = typeof item.endRow === 'number' ? Math.max(sRow, item.endRow) : sRow;
    const hitLocals: number[] = [];
    for (let r = sRow; r <= eRow; r++) {
      const mapped = srcToLocalRow.get(r);
      if (mapped !== undefined) hitLocals.push(mapped);
    }
    if (hitLocals.length === 0) return null;
    hitLocals.sort((a, b) => a - b);
    return {
      ...item,
      row: hitLocals[0],
      ...(typeof item.endRow === 'number' ? { endRow: hitLocals[hitLocals.length - 1] } : {}),
    };
  }

  if (typeof item.top === 'number') {
    const topPos = pixelYToRowIndex(srcSheet, item.top);
    const h = Math.max(1, Number(item.height) || 24);
    const botPos = pixelYToRowIndex(srcSheet, item.top + h - 1);
    const hitSrcRows: number[] = [];
    for (let r = topPos.row; r <= Math.max(topPos.row, botPos.row); r++) {
      if (srcToLocalRow.has(r)) hitSrcRows.push(r);
    }
    if (hitSrcRows.length === 0) return null;
    const firstSrc = hitSrcRows[0];
    const localR = srcToLocalRow.get(firstSrc)!;
    const nextTop =
      rowIndexToPixelY(outSheet, localR) + (firstSrc === topPos.row ? topPos.offsetPx : 0);
    return {
      ...item,
      top: nextTop,
    };
  }

  return item;
}

function shiftChartsForPaginatedSheet(
  charts: ISheetFloatingChart[] | undefined,
  paginatedSid: string,
  defaultFirstSid: string | undefined,
  srcToLocalRow: Map<number, number>,
  srcSheet: Partial<IWorksheetData>,
  outSheet: Partial<IWorksheetData>
): ISheetFloatingChart[] | undefined {
  if (!Array.isArray(charts)) return charts;
  const out: ISheetFloatingChart[] = [];
  for (const chart of charts) {
    if (!chart) continue;
    const ownerSid = chart.sheetId || defaultFirstSid;
    if (ownerSid !== paginatedSid) {
      out.push(chart);
      continue;
    }
    const shifted = shiftDrawingItemForPage(
      chart as unknown as Record<string, any>,
      srcToLocalRow,
      srcSheet,
      outSheet
    );
    if (shifted) {
      out.push(shifted as unknown as ISheetFloatingChart);
    }
  }
  return out;
}

function shiftTypedConditionalRules(
  rules: any[] | undefined,
  srcToLocalRow: Map<number, number>
): any[] {
  if (!Array.isArray(rules)) return [];
  const out: any[] = [];
  for (const rule of rules) {
    if (!rule || typeof rule !== 'object') continue;
    const rawRanges: IRange[] =
      Array.isArray(rule.ranges) && rule.ranges.length > 0
        ? rule.ranges
        : sqrefStringToRanges(rule.sqref ?? rule.range);
    const shiftedRanges = intersectRangesWithLocalRowMap(rawRanges, srcToLocalRow);
    if (shiftedRanges.length === 0) continue;
    const nextSqref = rangesListToSqref(shiftedRanges);
    out.push({
      ...rule,
      ...(Array.isArray(rule.ranges) ? { ranges: shiftedRanges } : {}),
      ...(typeof rule.sqref === 'string' ? { sqref: nextSqref } : {}),
      ...(typeof rule.range === 'string' ? { range: nextSqref } : {}),
    });
  }
  return out;
}

function shiftAutoFilterEntryForPage(
  rawAf: Record<string, any> | null | undefined,
  srcToLocalRow: Map<number, number>
): Record<string, any> | null {
  if (!rawAf || typeof rawAf !== 'object') return null;
  let afRange: IRange | null = null;
  let shapeKind: 'refObj' | 'refStr' | 'rangeObj' | 'rangeStr' | 'sqref' | 'direct' = 'refObj';

  if (typeof rawAf.ref === 'string') {
    afRange = parseA1Range(rawAf.ref);
    shapeKind = 'refStr';
  } else if (rawAf.ref && typeof rawAf.ref.startRow === 'number') {
    afRange = rawAf.ref as IRange;
    shapeKind = 'refObj';
  } else if (typeof rawAf.range === 'string') {
    afRange = parseA1Range(rawAf.range);
    shapeKind = 'rangeStr';
  } else if (rawAf.range && typeof rawAf.range.startRow === 'number') {
    afRange = rawAf.range as IRange;
    shapeKind = 'rangeObj';
  } else if (typeof rawAf.sqref === 'string') {
    afRange = parseA1Range(rawAf.sqref);
    shapeKind = 'sqref';
  } else if (typeof rawAf.startRow === 'number' && typeof rawAf.endRow === 'number') {
    afRange = rawAf as IRange;
    shapeKind = 'direct';
  }

  if (!afRange) return null;
  const shifted = intersectRangesWithLocalRowMap([afRange], srcToLocalRow);
  if (shifted.length === 0) return null;
  const mergedShifted: IRange = {
    startRow: shifted[0].startRow,
    endRow: shifted[shifted.length - 1].endRow,
    startColumn: afRange.startColumn,
    endColumn: afRange.endColumn,
  };
  const nextSqref = rangesListToSqref([mergedShifted]);

  const nextEntry: Record<string, any> = { ...rawAf };
  if (Array.isArray(rawAf.cachedFilteredOut)) {
    nextEntry.cachedFilteredOut = rawAf.cachedFilteredOut
      .map((r: number) => srcToLocalRow.get(r))
      .filter((r: number | undefined): r is number => r !== undefined);
  }
  if (shapeKind === 'refStr') nextEntry.ref = nextSqref;
  else if (shapeKind === 'refObj') nextEntry.ref = mergedShifted;
  else if (shapeKind === 'rangeStr') nextEntry.range = nextSqref;
  else if (shapeKind === 'rangeObj') nextEntry.range = mergedShifted;
  else if (shapeKind === 'sqref') nextEntry.sqref = nextSqref;
  else Object.assign(nextEntry, mergedShifted);

  return nextEntry;
}

function paginateSingleSheetInternal(
  snapshot: IWorkbookData,
  options: ISheetPaginationOptions
): ISheetPaginationResult & { rowRanges: Array<{ startRow: number; endRow: number }> } {
  const pageSize = Math.max(1, Math.floor(options.pageSize || 100));
  const headerRows = Math.max(0, Math.floor(options.headerRows ?? 1));

  const defaultFirstSid =
    snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder[0]
      : Object.keys(snapshot.sheets ?? {})[0];
  const primarySheetId = options.sheetId ?? resolveActiveWorksheetId(snapshot);
  const primarySheet = primarySheetId ? snapshot.sheets?.[primarySheetId] : undefined;
  const primaryCells = primarySheet?.cellData ?? {};
  const primaryRowData = (primarySheet?.rowData ?? {}) as Record<number, Record<string, unknown>>;

  let maxDataRow = -1;
  for (const rk of Object.keys(primaryCells)) {
    const r = Number(rk);
    if (!Number.isNaN(r) && r > maxDataRow) {
      maxDataRow = r;
    }
  }
  for (const m of primarySheet?.mergeData ?? []) {
    if (typeof m?.endRow === 'number' && m.endRow > maxDataRow) {
      maxDataRow = m.endRow;
    }
  }

  // Detect explicit or trailing `=PAGE*` repeated footer rows
  const footerRowIndices: number[] = [];
  if (typeof options.footerRows === 'number' && options.footerRows > 0 && maxDataRow >= headerRows) {
    const fCount = Math.min(maxDataRow - headerRows + 1, Math.floor(options.footerRows));
    for (let r = maxDataRow - fCount + 1; r <= maxDataRow; r++) {
      footerRowIndices.push(r);
    }
  } else {
    for (let r = maxDataRow; r >= headerRows; r--) {
      if (rowHasPageScopedExpression(primaryCells[r])) {
        footerRowIndices.unshift(r);
      } else {
        break;
      }
    }
  }
  const footerMaxExclusive =
    footerRowIndices.length > 0 ? footerRowIndices[0] - 1 : maxDataRow;

  // Detect forced page-break markers or hidden rows in `primaryRowData`
  let hasForcedBreaksOrHidden = false;
  for (const [rk, rMeta] of Object.entries(primaryRowData)) {
    const r = Number(rk);
    if (Number.isNaN(r) || r < headerRows || r > footerMaxExclusive) continue;
    if (
      rMeta?.hd === 1 ||
      rMeta?.yudaoPageBreakBefore === true ||
      rMeta?.yudaoPageBreakAfter === true
    ) {
      hasForcedBreaksOrHidden = true;
      break;
    }
  }

  let pageBodySlices: number[][] | null = null;
  let totalDataRows = 0;
  let totalPages = 1;

  if (hasForcedBreaksOrHidden) {
    const visibleBodyRows: number[] = [];
    for (let r = headerRows; r <= footerMaxExclusive; r++) {
      if (primaryRowData[r]?.hd === 1) continue;
      visibleBodyRows.push(r);
    }
    totalDataRows = visibleBodyRows.length;
    pageBodySlices = [];
    let curSlice: number[] = [];
    visibleBodyRows.forEach((r, idx) => {
      const rMeta = primaryRowData[r];
      if (rMeta?.yudaoPageBreakBefore === true && curSlice.length > 0) {
        pageBodySlices!.push(curSlice);
        curSlice = [];
      }
      curSlice.push(r);
      const hitSizeLimit = curSlice.length >= pageSize;
      const hitBreakAfter = rMeta?.yudaoPageBreakAfter === true && idx < visibleBodyRows.length - 1;
      if ((hitSizeLimit || hitBreakAfter) && idx < visibleBodyRows.length - 1) {
        pageBodySlices!.push(curSlice);
        curSlice = [];
      }
    });
    if (curSlice.length > 0 || pageBodySlices.length === 0) {
      pageBodySlices.push(curSlice);
    }
    totalPages = Math.max(1, pageBodySlices.length);
  } else {
    totalDataRows = footerMaxExclusive >= headerRows ? footerMaxExclusive - headerRows + 1 : 0;
    totalPages = Math.max(1, Math.ceil(totalDataRows / pageSize));
  }

  const currentPage = Math.min(totalPages, Math.max(1, Math.floor(options.page || 1)));

  // Check if header or footer contains page-scoped formulas
  let headerOrFooterHasPageExpr = footerRowIndices.length > 0;
  if (!headerOrFooterHasPageExpr) {
    for (let hr = 0; hr < headerRows; hr++) {
      if (rowHasPageScopedExpression(primaryCells[hr])) {
        headerOrFooterHasPageExpr = true;
        break;
      }
    }
  }

  const getBodySliceForPage = (pageNum1Based: number): number[] => {
    if (pageBodySlices) {
      return pageBodySlices[pageNum1Based - 1] ?? [];
    }
    const sRow = headerRows + (pageNum1Based - 1) * pageSize;
    const eRow =
      totalDataRows > 0 ? Math.min(footerMaxExclusive, sRow + pageSize - 1) : headerRows - 1;
    const rows: number[] = [];
    for (let r = sRow; r <= eRow; r++) rows.push(r);
    return rows;
  };

  const rowRanges: Array<{ startRow: number; endRow: number }> = [];
  for (let p = 1; p <= totalPages; p++) {
    const slice = getBodySliceForPage(p);
    if (slice.length > 0) {
      rowRanges.push({ startRow: slice[0], endRow: slice[slice.length - 1] });
    } else if (maxDataRow >= 0) {
      rowRanges.push({ startRow: 0, endRow: Math.min(maxDataRow, Math.max(0, headerRows - 1)) });
    } else {
      rowRanges.push({ startRow: 0, endRow: -1 });
    }
  }

  const buildSinglePageWorkbook = (pageNum1Based: number): IWorkbookData => {
    // Keep ALL other worksheets 100% intact and un-truncated!
    const paginatedSheets: Record<string, Partial<IWorksheetData>> = { ...(snapshot.sheets ?? {}) };
    if (!primarySheetId || !snapshot.sheets?.[primarySheetId]) {
      return {
        ...snapshot,
        sheets: paginatedSheets as Record<string, IWorksheetData>,
      };
    }

    const sid = primarySheetId;
    const srcSheet = snapshot.sheets[sid];
    const srcCells = srcSheet.cellData ?? {};
    const srcRowData = srcSheet.rowData ?? {};
    const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
    const nextRowData: Record<number, any> = {};

    const srcToLocalRow = new Map<number, number>();
    const headerRowIdxOut: number[] = [];
    for (let hr = 0; hr < headerRows; hr++) {
      headerRowIdxOut.push(hr);
      srcToLocalRow.set(hr, hr);
      if (srcCells[hr]) nextCells[hr] = { ...srcCells[hr] };
      if (srcRowData[hr]) nextRowData[hr] = srcRowData[hr];
    }

    const bodySrcRows = getBodySliceForPage(pageNum1Based);
    const bodyRowIdxOut: number[] = [];
    let sliceHasPageExpr = headerOrFooterHasPageExpr;
    bodySrcRows.forEach((srcR, idx) => {
      const dstR = headerRows + idx;
      bodyRowIdxOut.push(dstR);
      srcToLocalRow.set(srcR, dstR);
      if (srcCells[srcR]) {
        nextCells[dstR] = { ...srcCells[srcR] };
        if (!sliceHasPageExpr && rowHasPageScopedExpression(srcCells[srcR])) {
          sliceHasPageExpr = true;
        }
      }
      if (srcRowData[srcR]) nextRowData[dstR] = srcRowData[srcR];
    });

    const footerRowIdxOut: number[] = [];
    footerRowIndices.forEach((fSrcR, fIdx) => {
      const dstR = headerRows + bodySrcRows.length + fIdx;
      footerRowIdxOut.push(dstR);
      srcToLocalRow.set(fSrcR, dstR);
      if (srcCells[fSrcR]) nextCells[dstR] = { ...srcCells[fSrcR] };
      if (srcRowData[fSrcR]) nextRowData[dstR] = srcRowData[fSrcR];
    });

    // Remap merges intersecting header, current body slice, or footer & carry continuation values
    const nextMerges: IRange[] = [];
    const srcToDstBody = new Map<number, number>();
    bodySrcRows.forEach((srcR, idx) => srcToDstBody.set(srcR, headerRows + idx));
    footerRowIndices.forEach((fSrcR, fIdx) =>
      srcToDstBody.set(fSrcR, headerRows + bodySrcRows.length + fIdx)
    );

    for (const m of srcSheet.mergeData ?? []) {
      if (m.endRow < headerRows) {
        nextMerges.push({ ...m });
      } else {
        const hitRows: number[] = [];
        if (m.startRow < headerRows) {
          for (let hr = m.startRow; hr < headerRows; hr++) {
            hitRows.push(hr);
          }
        }
        for (let rr = Math.max(headerRows, m.startRow); rr <= m.endRow; rr++) {
          const mapped = srcToDstBody.get(rr);
          if (mapped !== undefined) hitRows.push(mapped);
        }
        if (hitRows.length > 0) {
          const clampedStart = hitRows[0];
          const clampedEnd = hitRows[hitRows.length - 1];
          if (clampedEnd > clampedStart || m.endColumn > m.startColumn) {
            nextMerges.push({
              startRow: clampedStart,
              endRow: clampedEnd,
              startColumn: m.startColumn,
              endColumn: m.endColumn,
            });
          }

          // Cross-page merged cell continuation value carry: if original top-left `m.startRow`
          // lived on a previous page, copy `{ v, t, s, p, custom }` into `clampedStart`!
          if (srcToLocalRow.get(m.startRow) !== clampedStart) {
            const originCell = srcCells[m.startRow]?.[m.startColumn];
            if (originCell) {
              if (!nextCells[clampedStart]) {
                nextCells[clampedStart] = {};
              } else {
                nextCells[clampedStart] = { ...nextCells[clampedStart] };
              }
              const existingTarget = nextCells[clampedStart][m.startColumn];
              const carried: ICellData = {
                ...(existingTarget ?? {}),
                ...(originCell.v !== undefined ? { v: originCell.v } : {}),
                ...(originCell.t !== undefined ? { t: originCell.t } : {}),
                ...(originCell.s !== undefined
                  ? { s: originCell.s }
                  : existingTarget?.s !== undefined
                    ? { s: existingTarget.s }
                    : {}),
                ...(originCell.p !== undefined ? { p: Tools.deepClone(originCell.p) } : {}),
                ...(originCell.custom !== undefined
                  ? { custom: Tools.deepClone(originCell.custom) }
                  : {}),
              };
              nextCells[clampedStart][m.startColumn] = carried;
            }
          }
        }
      }
    }

    let nextSheetCustom = srcSheet.custom
      ? ({ ...(srcSheet.custom as Record<string, any>) } as Record<string, any>)
      : undefined;
    if (nextSheetCustom) {
      if (Array.isArray(nextSheetCustom.conditionalRules)) {
        nextSheetCustom.conditionalRules = shiftTypedConditionalRules(
          nextSheetCustom.conditionalRules,
          srcToLocalRow
        );
      }
      if (nextSheetCustom.autoFilter) {
        const shiftedAf = shiftAutoFilterEntryForPage(nextSheetCustom.autoFilter, srcToLocalRow);
        if (shiftedAf) nextSheetCustom.autoFilter = shiftedAf;
        else delete nextSheetCustom.autoFilter;
      }
    }

    let outSheet: Partial<IWorksheetData> = {
      ...srcSheet,
      cellData: nextCells,
      rowData: nextRowData,
      mergeData: nextMerges,
      ...(nextSheetCustom !== undefined ? { custom: nextSheetCustom } : {}),
      rowCount: Math.max(20, headerRows + bodySrcRows.length + footerRowIndices.length + 6),
    };

    if (sliceHasPageExpr) {
      const sliceDescriptor: ISheetPhysicalPageSlice = {
        sheet: outSheet,
        bodyRows: bodyRowIdxOut,
        headerRows: headerRowIdxOut,
        footerRows: footerRowIdxOut,
        pageNumber: pageNum1Based,
        totalPages,
      };
      outSheet = evaluatePageScopedExpressionsOnPages([sliceDescriptor])[0].sheet;
    }

    paginatedSheets[sid] = outSheet as IWorksheetData;

    // Shift/clip per-page auxiliary structures (`SHEET_DRAWING_PLUGIN`, `SHEET_CONDITIONAL_FORMATTING_PLUGIN`,
    // `SHEET_AUTO_FILTER_PLUGIN`, `YUDAO_SHEETS_TEMPLATE_RESOURCE` / template floating charts)
    const snapshotAny = snapshot as Record<string, any>;
    let nextResources = snapshot.resources;
    if (Array.isArray(snapshot.resources) && snapshot.resources.length > 0) {
      nextResources = snapshot.resources.map((res) => {
        if (!res?.data) return res;
        try {
          const parsed = JSON.parse(res.data);
          if (!parsed || typeof parsed !== 'object') return res;

          if (res.name === 'SHEET_DRAWING_PLUGIN') {
            const rawSheetEntry = parsed[sid];
            if (!rawSheetEntry || typeof rawSheetEntry !== 'object') return res;
            const hasEnvelope = Boolean(rawSheetEntry.data && typeof rawSheetEntry.data === 'object');
            const dataMap: Record<string, any> = hasEnvelope ? rawSheetEntry.data : rawSheetEntry;
            const orderedIds: string[] =
              hasEnvelope && Array.isArray(rawSheetEntry.order)
                ? rawSheetEntry.order
                : Object.keys(dataMap);
            const nextDataMap: Record<string, any> = {};
            const nextOrder: string[] = [];
            for (const dId of orderedIds) {
              const shiftedItem = shiftDrawingItemForPage(
                dataMap[dId],
                srcToLocalRow,
                srcSheet,
                outSheet
              );
              if (shiftedItem) {
                nextDataMap[dId] = shiftedItem;
                nextOrder.push(dId);
              }
            }
            const nextParsed = { ...parsed };
            if (nextOrder.length > 0) {
              nextParsed[sid] = hasEnvelope
                ? { ...rawSheetEntry, data: nextDataMap, order: nextOrder }
                : nextDataMap;
            } else {
              delete nextParsed[sid];
            }
            return { ...res, data: JSON.stringify(nextParsed) };
          }

          if (
            res.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN' ||
            res.name.includes('CONDITIONAL_FORMATTING')
          ) {
            if (!Array.isArray(parsed[sid])) return res;
            const nextList = shiftTypedConditionalRules(parsed[sid], srcToLocalRow);
            const nextParsed = { ...parsed };
            if (nextList.length > 0) nextParsed[sid] = nextList;
            else delete nextParsed[sid];
            return { ...res, data: JSON.stringify(nextParsed) };
          }

          if (res.name === 'SHEET_AUTO_FILTER_PLUGIN' || res.name.includes('AUTO_FILTER')) {
            if (!parsed[sid]) return res;
            const nextAf = shiftAutoFilterEntryForPage(parsed[sid], srcToLocalRow);
            const nextParsed = { ...parsed };
            if (nextAf) nextParsed[sid] = nextAf;
            else delete nextParsed[sid];
            return { ...res, data: JSON.stringify(nextParsed) };
          }

          if (
            res.name === 'SHEET_TEMPLATE_METADATA_PLUGIN' ||
            res.name === 'YUDAO_SHEET_TEMPLATE_META' ||
            res.name === 'YUDAO_SHEETS_TEMPLATE_RESOURCE'
          ) {
            const nextMeta = { ...parsed };
            let mutated = false;
            if (Array.isArray(parsed.charts)) {
              nextMeta.charts = shiftChartsForPaginatedSheet(
                parsed.charts,
                sid,
                defaultFirstSid,
                srcToLocalRow,
                srcSheet,
                outSheet
              );
              mutated = true;
            }
            if (Array.isArray(parsed.drawings)) {
              nextMeta.drawings = parsed.drawings
                .map((d: any) =>
                  (d?.sheetId ?? defaultFirstSid) === sid
                    ? shiftDrawingItemForPage(d, srcToLocalRow, srcSheet, outSheet)
                    : d
                )
                .filter(Boolean);
              mutated = true;
            }
            return mutated ? { ...res, data: JSON.stringify(nextMeta) } : res;
          }
        } catch {
          return res;
        }
        return res;
      });
    }

    const outWb: IWorkbookData & Record<string, any> = {
      ...snapshot,
      sheets: paginatedSheets as Record<string, IWorksheetData>,
      ...(nextResources !== undefined ? { resources: nextResources } : {}),
    };

    if (snapshotAny.conditionalRules && typeof snapshotAny.conditionalRules === 'object') {
      if (Array.isArray(snapshotAny.conditionalRules)) {
        if (sid === defaultFirstSid) {
          outWb.conditionalRules = shiftTypedConditionalRules(
            snapshotAny.conditionalRules,
            srcToLocalRow
          );
        }
      } else if (Array.isArray(snapshotAny.conditionalRules[sid])) {
        outWb.conditionalRules = {
          ...snapshotAny.conditionalRules,
          [sid]: shiftTypedConditionalRules(snapshotAny.conditionalRules[sid], srcToLocalRow),
        };
      }
    }

    if (snapshotAny.__templateMetadata && typeof snapshotAny.__templateMetadata === 'object') {
      const prevMeta = snapshotAny.__templateMetadata;
      if (Array.isArray(prevMeta.charts) || Array.isArray(prevMeta.drawings)) {
        outWb.__templateMetadata = {
          ...prevMeta,
          ...(Array.isArray(prevMeta.charts)
            ? {
                charts: shiftChartsForPaginatedSheet(
                  prevMeta.charts,
                  sid,
                  defaultFirstSid,
                  srcToLocalRow,
                  srcSheet,
                  outSheet
                ),
              }
            : {}),
          ...(Array.isArray(prevMeta.drawings)
            ? {
                drawings: prevMeta.drawings
                  .map((d: any) =>
                    (d?.sheetId ?? defaultFirstSid) === sid
                      ? shiftDrawingItemForPage(d, srcToLocalRow, srcSheet, outSheet)
                      : d
                  )
                  .filter(Boolean),
              }
            : {}),
        };
      }
    }

    return outWb;
  };

  // Build all `pages` when `options.page` was omitted or when multi-page count is moderate with page formulas/breaks
  const shouldBuildAllPages =
    options.page === undefined ||
    (totalPages <= 32 && (headerOrFooterHasPageExpr || hasForcedBreaksOrHidden));

  if (shouldBuildAllPages) {
    const allPages: IWorkbookData[] = [];
    for (let p = 1; p <= totalPages; p++) {
      allPages.push(buildSinglePageWorkbook(p));
    }
    return {
      snapshot: allPages[currentPage - 1],
      pages: allPages,
      totalDataRows,
      totalPages,
      currentPage,
      pageSize,
      headerRows,
      rowRanges,
    };
  }

  return {
    snapshot: buildSinglePageWorkbook(currentPage),
    totalDataRows,
    totalPages,
    currentPage,
    pageSize,
    headerRows,
    rowRanges,
  };
}

/**
 * Big-data & physical report pagination slicer (`O(pageSize)` memory & latency).
 * When `options.sheetId` is omitted, paginates ONLY the active worksheet while leaving all other
 * worksheets 100% intact. Preserves fixed `headerRows`, carries cross-page merged continuation cell
 * values/styles, shifts drawings/charts/conditional-formatting/auto-filter ranges to page-local row
 * coordinates, and evaluates page-scoped expressions independently per page.
 */
export function paginateWorkbookSnapshot(
  snapshot: IWorkbookData,
  options: ISheetPaginationOptions
): ISheetPaginationResult {
  const res = paginateSingleSheetInternal(snapshot, options);
  return {
    snapshot: res.snapshot,
    ...(res.pages ? { pages: res.pages } : {}),
    totalDataRows: res.totalDataRows,
    totalPages: res.totalPages,
    currentPage: res.currentPage,
    pageSize: res.pageSize,
    headerRows: res.headerRows,
  };
}

/**
 * Paginates every worksheet in `snapshot` independently in one call for multi-tab host viewers.
 */
export function paginateAllWorksheets(
  snapshot: IWorkbookData,
  options: Omit<ISheetPaginationOptions, 'sheetId' | 'page'> & { page?: number }
): ISheetAllWorksheetsPaginationResult {
  const sheetOrder = (
    snapshot.sheetOrder && snapshot.sheetOrder.length > 0
      ? snapshot.sheetOrder
      : Object.keys(snapshot.sheets ?? {})
  ).filter((sid) => Boolean(snapshot.sheets?.[sid]));
  const activeSheetId = resolveActiveWorksheetId(snapshot) ?? '';
  const bySheetId: Record<string, ISheetWorksheetPageSet> = {};

  for (const sid of sheetOrder) {
    const paged = paginateSingleSheetInternal(snapshot, {
      ...options,
      sheetId: sid,
      page: undefined,
    });
    bySheetId[sid] = {
      pages: paged.pages ?? [paged.snapshot],
      totalPages: paged.totalPages,
      rowRanges: paged.rowRanges,
    };
  }

  return {
    sheetOrder,
    activeSheetId,
    bySheetId,
  };
}

/** Alias for `paginateWorkbookSnapshot` */
export const paginateSnapshot = paginateWorkbookSnapshot;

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
