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
  ISheetConditionItem,
  ISheetConditionPropertyRule,
  ISheetCustomGroupBucket,
  ISheetPhysicalPageSlice,
  SheetConditionOperator,
} from '../types/sheet-report';
import { getCellYudaoMeta } from './sheet-pro-analytics';
import { resolveSheetDrillLink } from './sheet-query-and-analytics';

// ============================================================================
// 1. Page-Scoped Expression Engine (`PAGESUM`, `PAGEAVG`, `PAGECOUNT`,
//    `PAGEMAX`, `PAGEMIN`, `PAGENUM`, `PAGETOTAL`, `PAGEROWS`)
// ============================================================================

const PAGE_FUNC_NAMES_PATTERN =
  'PAGESUM|PAGEAVG|PAGECOUNT|PAGEMAX|PAGEMIN|PAGENUM|PAGETOTAL|PAGEROWS|PSUM|PAVG|PCOUNT|PMAX|PMIN|PAGES|PAGE|PROWS';

const PAGE_FUNC_DETECT_REGEX = new RegExp(`\\b(?:${PAGE_FUNC_NAMES_PATTERN})\\s*\\(`, 'i');

function canonicalizePageFuncName(rawName: string): string {
  const upper = rawName.trim().toUpperCase();
  switch (upper) {
    case 'PSUM':
      return 'PAGESUM';
    case 'PAVG':
      return 'PAGEAVG';
    case 'PCOUNT':
      return 'PAGECOUNT';
    case 'PMAX':
      return 'PAGEMAX';
    case 'PMIN':
      return 'PAGEMIN';
    case 'PAGE':
      return 'PAGENUM';
    case 'PAGES':
      return 'PAGETOTAL';
    case 'PROWS':
      return 'PAGEROWS';
    default:
      return upper;
  }
}

export function hasPageScopedExpression(rawFormulaOrText: unknown): boolean {
  if (typeof rawFormulaOrText !== 'string') return false;
  return PAGE_FUNC_DETECT_REGEX.test(rawFormulaOrText);
}

export function rowHasPageScopedExpression(
  rowCells: Record<number, Nullable<ICellData>> | undefined
): boolean {
  if (!rowCells) return false;
  for (const cell of Object.values(rowCells)) {
    if (cell?.f && hasPageScopedExpression(cell.f)) return true;
    if (typeof cell?.v === 'string' && cell.v.startsWith('=') && hasPageScopedExpression(cell.v)) {
      return true;
    }
  }
  return false;
}

function letterToColIdx(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function unquoteArg(raw: string): string {
  const t = raw.trim();
  if ((t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
    return t.slice(1, -1).trim();
  }
  return t;
}

function resolvePageColumnIndex(
  rawArg: string,
  sheet: Partial<IWorksheetData>,
  headerRows: number[]
): number | null {
  const token = unquoteArg(rawArg).replace(/^#/, '').trim();
  if (!token) return null;

  // 1. Cell or range ref like `C2` or `C2:C50` or `$C$2:$C$50`
  const rangeOrCellMatch = token.match(/^\$?([A-Za-z]+)\$?\d+(?::\$?[A-Za-z]+\$?\d+)?$/);
  if (rangeOrCellMatch) {
    return letterToColIdx(rangeOrCellMatch[1]);
  }

  const cells = sheet.cellData ?? {};
  let maxCol = 0;
  for (const rObj of Object.values(cells)) {
    if (!rObj) continue;
    for (const ck of Object.keys(rObj).map(Number)) {
      if (!Number.isNaN(ck) && ck > maxCol) maxCol = ck;
    }
  }

  // 2. Match explicit `yudaoFieldKey` metadata stamped on `columnData` during dataset expansion
  const colData = (sheet.columnData ?? {}) as Record<number, Record<string, unknown>>;
  for (const [ck, cMeta] of Object.entries(colData)) {
    const colNum = Number(ck);
    if (Number.isNaN(colNum) || !cMeta) continue;
    const fk = typeof cMeta.yudaoFieldKey === 'string' ? cMeta.yudaoFieldKey : '';
    if (fk && (fk === token || fk.endsWith(`.${token}`))) {
      return colNum;
    }
  }

  // 3. Match header cell text if `token` matches a header label
  for (const hr of headerRows) {
    const hRow = cells[hr];
    if (!hRow) continue;
    for (const [ck, hCell] of Object.entries(hRow)) {
      const colNum = Number(ck);
      if (!Number.isNaN(colNum) && String(hCell?.v ?? '').trim() === token) {
        return colNum;
      }
    }
  }

  // 4. Column letter like `C` or `$C`
  const colLetterMatch = token.match(/^\$?([A-Za-z]{1,3})$/);
  if (colLetterMatch) {
    const candidateIdx = letterToColIdx(colLetterMatch[1]);
    if (candidateIdx >= 0 && candidateIdx <= Math.max(25, maxCol)) {
      return candidateIdx;
    }
  }

  return null;
}

function evalSafeArithLocal(expr: string): number | null {
  const src = expr.replace(/\s+/g, '');
  if (!src || !/^[0-9+\-*/().eE]+$/.test(src)) return null;
  let pos = 0;
  const parseExpr = (): number => {
    let v = parseTerm();
    while (pos < src.length && (src[pos] === '+' || src[pos] === '-')) {
      const op = src[pos++];
      const rhs = parseTerm();
      v = op === '+' ? v + rhs : v - rhs;
    }
    return v;
  };
  const parseTerm = (): number => {
    let v = parseFactor();
    while (pos < src.length && (src[pos] === '*' || src[pos] === '/')) {
      const op = src[pos++];
      const rhs = parseFactor();
      if (op === '*') v *= rhs;
      else {
        if (rhs === 0) return Number.NaN;
        v /= rhs;
      }
    }
    return v;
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
      if (src[pos] !== ')') return Number.NaN;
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
    if (!hasDigits) return Number.NaN;
    return Number(src.slice(start, pos));
  };
  const out = parseExpr();
  return pos === src.length && Number.isFinite(out) ? out : null;
}

function isCellSubtotalRow(cell: Nullable<ICellData>): boolean {
  const custom = cell?.custom as Record<string, unknown> | undefined;
  return custom?._yudaoSubtotalRow === true || custom?.yudaoSubtotalRow === true;
}

function computePageFunctionScalar(
  rawFnName: string,
  argRaw: string,
  sheet: Partial<IWorksheetData>,
  bodyRows: number[],
  headerRows: number[],
  pageNumber: number,
  totalPages: number
): number {
  const fnUpper = canonicalizePageFuncName(rawFnName);
  if (fnUpper === 'PAGENUM') return pageNumber;
  if (fnUpper === 'PAGETOTAL') return totalPages;
  if (fnUpper === 'PAGEROWS') return bodyRows.length;

  const trimmedArg = argRaw.trim();
  if (fnUpper === 'PAGECOUNT' && !trimmedArg) {
    return bodyRows.length;
  }

  const colIdx = resolvePageColumnIndex(trimmedArg, sheet, headerRows);
  if (colIdx === null) return 0;

  const cells = sheet.cellData ?? {};
  if (fnUpper === 'PAGECOUNT') {
    let count = 0;
    for (const r of bodyRows) {
      const cell = cells[r]?.[colIdx];
      if (isCellSubtotalRow(cell)) {
        continue;
      }
      const v = cell?.v;
      if (v !== undefined && v !== null && String(v).trim() !== '') {
        count++;
      }
    }
    return count;
  }

  const nums: number[] = [];
  for (const r of bodyRows) {
    const cell = cells[r]?.[colIdx];
    if (isCellSubtotalRow(cell)) {
      continue;
    }
    const meta = getCellYudaoMeta(cell);
    if (meta?.calcExclude === 'all') continue;
    const v = cell?.v;
    const n = Number(v);
    if (v !== undefined && v !== null && String(v).trim() !== '' && Number.isFinite(n)) {
      if (meta?.calcExclude === 'negatives' && n < 0) continue;
      if (meta?.calcExclude === 'zeros' && n === 0) continue;
      nums.push(n);
    }
  }

  if (nums.length === 0) return 0;
  if (fnUpper === 'PAGESUM') {
    return Math.round(nums.reduce((a, b) => a + b, 0) * 1e6) / 1e6;
  }
  if (fnUpper === 'PAGEAVG') {
    return Math.round((nums.reduce((a, b) => a + b, 0) / nums.length) * 1e6) / 1e6;
  }
  if (fnUpper === 'PAGEMAX') {
    return Math.max(...nums);
  }
  if (fnUpper === 'PAGEMIN') {
    return Math.min(...nums);
  }
  return 0;
}

const SINGLE_PAGE_CALL_REGEX = new RegExp(`^(${PAGE_FUNC_NAMES_PATTERN})\\(\\s*([^()]*)\\s*\\)$`, 'i');
const INLINE_PAGE_CALL_REGEX = new RegExp(`\\b(${PAGE_FUNC_NAMES_PATTERN})\\(\\s*([^()]*)\\s*\\)`, 'gi');

function evaluatePageFormulaOnCell(
  formulaRaw: string,
  sheet: Partial<IWorksheetData>,
  bodyRows: number[],
  headerRows: number[],
  pageNumber: number,
  totalPages: number
): { v: string | number; t: CellValueType } | null {
  const expr = formulaRaw.replace(/^=\s*/, '').trim();
  if (!hasPageScopedExpression(expr)) return null;

  // Direct single page function call e.g. `=PAGESUM(C)`, `=PSUM(C)`, `=PAGE()`
  const singleCall = expr.match(SINGLE_PAGE_CALL_REGEX);
  if (singleCall) {
    const val = computePageFunctionScalar(
      singleCall[1],
      singleCall[2],
      sheet,
      bodyRows,
      headerRows,
      pageNumber,
      totalPages
    );
    return { v: val, t: CellValueType.NUMBER };
  }

  // Replace inline page-scoped calls inside compound string `&` or arithmetic/ROUND formulas
  const replaced = expr.replace(
    INLINE_PAGE_CALL_REGEX,
    (_m, fnName, argStr) =>
      String(
        computePageFunctionScalar(
          String(fnName),
          String(argStr),
          sheet,
          bodyRows,
          headerRows,
          pageNumber,
          totalPages
        )
      )
  );

  // Check `&` string concatenation e.g. `="第 " & PAGENUM() & " / " & PAGETOTAL() & " 页"`
  if (replaced.includes('&')) {
    const parts: string[] = [];
    let cur = '';
    let quote: string | null = null;
    for (let i = 0; i < replaced.length; i++) {
      const ch = replaced[i];
      if (quote) {
        if (ch === quote && replaced[i - 1] !== '\\') quote = null;
        else cur += ch;
        continue;
      }
      if (ch === '"' || ch === "'") {
        quote = ch;
        continue;
      }
      if (ch === '&') {
        parts.push(cur.trim());
        cur = '';
        continue;
      }
      cur += ch;
    }
    parts.push(cur.trim());
    // Re-parse preserving literal spaces inside quotes
    const concatSegments: string[] = [];
    let seg = '';
    let q: string | null = null;
    const rawTokens: string[] = [];
    for (let i = 0; i < replaced.length; i++) {
      const ch = replaced[i];
      if (q) {
        seg += ch;
        if (ch === q && replaced[i - 1] !== '\\') q = null;
        continue;
      }
      if (ch === '"' || ch === "'") {
        q = ch;
        seg += ch;
        continue;
      }
      if (ch === '&') {
        rawTokens.push(seg.trim());
        seg = '';
        continue;
      }
      seg += ch;
    }
    rawTokens.push(seg.trim());
    for (const tk of rawTokens) {
      if ((tk.startsWith('"') && tk.endsWith('"')) || (tk.startsWith("'") && tk.endsWith("'"))) {
        concatSegments.push(tk.slice(1, -1));
      } else {
        const arith = evalSafeArithLocal(tk);
        concatSegments.push(arith !== null ? String(arith) : tk);
      }
    }
    return { v: concatSegments.join(''), t: CellValueType.STRING };
  }

  // Handle ROUND(inner, digits)
  let arithCandidate = replaced;
  let guard = 0;
  while (/\bROUND\(/i.test(arithCandidate) && guard++ < 5) {
    arithCandidate = arithCandidate.replace(
      /\bROUND\(\s*([^,()]+)\s*,\s*(-?\d+)\s*\)/gi,
      (_m, inner, dStr) => {
        const sub = evalSafeArithLocal(inner);
        if (sub === null) return `(${inner})`;
        const factor = 10 ** Math.max(0, Math.min(8, Number(dStr)));
        return String(Math.round(sub * factor) / factor);
      }
    );
  }

  const numOut = evalSafeArithLocal(arithCandidate);
  if (numOut !== null) {
    return { v: Math.round(numOut * 1e6) / 1e6, t: CellValueType.NUMBER };
  }

  return { v: replaced, t: CellValueType.STRING };
}

export interface IEvaluatePageScopedOptions {
  headerRows?: number;
  footerRows?: number;
  sheetId?: string;
}

function evaluateSingleWorksheetPageSlice(
  srcSheet: Partial<IWorksheetData>,
  pageNumber: number,
  totalPages: number,
  explicitBodyRows?: number[],
  explicitHeaderRows?: number[],
  explicitFooterRows?: number[],
  options?: IEvaluatePageScopedOptions
): Partial<IWorksheetData> {
  const srcCells = srcSheet.cellData ?? {};
  const clonedCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const allRowNums = Object.keys(srcCells)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);

  for (const r of allRowNums) {
    const rObj = srcCells[r];
    if (!rObj) continue;
    clonedCells[r] = {};
    for (const ck of Object.keys(rObj).map(Number)) {
      if (!Number.isNaN(ck) && rObj[ck]) {
        clonedCells[r][ck] = { ...rObj[ck] };
      }
    }
  }

  const sheetCopy: Partial<IWorksheetData> = {
    ...srcSheet,
    cellData: clonedCells,
  };

  let headerRowList: number[];
  if (explicitHeaderRows) {
    headerRowList = explicitHeaderRows;
  } else {
    const hCount = Math.max(0, Math.floor(options?.headerRows ?? 1));
    headerRowList = [];
    for (let r = 0; r < hCount; r++) {
      if (srcSheet.rowData?.[r]?.hd === 1) continue;
      headerRowList.push(r);
    }
  }

  let footerRowSet: Set<number>;
  if (explicitFooterRows) {
    footerRowSet = new Set(explicitFooterRows);
  } else {
    footerRowSet = new Set<number>();
    const fCount = Math.max(0, Math.floor(options?.footerRows ?? 0));
    const visibleNonHeader = allRowNums.filter(
      (r) => !headerRowList.includes(r) && srcSheet.rowData?.[r]?.hd !== 1
    );
    if (fCount > 0 && visibleNonHeader.length >= fCount) {
      for (const fr of visibleNonHeader.slice(-fCount)) {
        footerRowSet.add(fr);
      }
    } else {
      for (let i = visibleNonHeader.length - 1; i >= 0; i--) {
        const r = visibleNonHeader[i];
        if (rowHasPageScopedExpression(clonedCells[r])) {
          footerRowSet.add(r);
        } else {
          break;
        }
      }
    }
  }

  const headerSet = new Set(headerRowList);
  const bodyRows =
    explicitBodyRows ??
    allRowNums.filter((r) => {
      if (srcSheet.rowData?.[r]?.hd === 1) return false;
      if (headerSet.has(r) || footerRowSet.has(r)) return false;
      if (rowHasPageScopedExpression(clonedCells[r])) return false;
      return true;
    });

  const rowsToInspect = explicitBodyRows
    ? Array.from(new Set([...headerRowList, ...explicitBodyRows, ...Array.from(footerRowSet)]))
    : allRowNums;

  for (const r of rowsToInspect) {
    const rObj = clonedCells[r];
    if (!rObj) continue;
    for (const ck of Object.keys(rObj).map(Number)) {
      const cell = rObj[ck];
      if (!cell) continue;
      const formulaSource =
        cell.f && hasPageScopedExpression(cell.f)
          ? cell.f
          : typeof cell.v === 'string' && cell.v.startsWith('=') && hasPageScopedExpression(cell.v)
            ? cell.v
            : null;
      if (!formulaSource) continue;

      const evaluated = evaluatePageFormulaOnCell(
        formulaSource,
        sheetCopy,
        bodyRows,
        headerRowList,
        pageNumber,
        totalPages
      );
      if (evaluated) {
        cell.v = evaluated.v;
        cell.t = evaluated.t;
      }
    }
  }

  return sheetCopy;
}

function isWorkbookDataPage(item: unknown): item is IWorkbookData {
  return Boolean(item && typeof item === 'object' && 'sheets' in (item as Record<string, unknown>));
}

function isPhysicalPageSlice(item: unknown): item is ISheetPhysicalPageSlice {
  return Boolean(item && typeof item === 'object' && 'sheet' in (item as Record<string, unknown>));
}

/**
 * Evaluates page-scoped report expressions (`=PAGESUM`, `=PAGEAVG`, `=PAGECOUNT`, `=PAGEMAX`,
 * `=PAGEMIN`, `=PAGENUM`, `=PAGETOTAL`, `=PAGEROWS`) independently on every physical printed page.
 */
export function evaluatePageScopedExpressionsOnPages(
  pages: IWorkbookData[],
  options?: IEvaluatePageScopedOptions
): IWorkbookData[];
export function evaluatePageScopedExpressionsOnPages(
  pages: Array<Partial<IWorksheetData>>,
  options?: IEvaluatePageScopedOptions
): Array<Partial<IWorksheetData>>;
export function evaluatePageScopedExpressionsOnPages(
  pages: ISheetPhysicalPageSlice[],
  options?: IEvaluatePageScopedOptions
): ISheetPhysicalPageSlice[];
export function evaluatePageScopedExpressionsOnPages(
  pages: Array<IWorkbookData | Partial<IWorksheetData> | ISheetPhysicalPageSlice>,
  options?: IEvaluatePageScopedOptions
): Array<IWorkbookData | Partial<IWorksheetData> | ISheetPhysicalPageSlice> {
  if (!Array.isArray(pages) || pages.length === 0) return [];
  const totalPages = pages.length;

  return pages.map((entry, idx) => {
    const pageNum = idx + 1;
    if (isPhysicalPageSlice(entry)) {
      const pNum = entry.pageNumber ?? pageNum;
      const pTot = entry.totalPages ?? totalPages;
      const nextSheet = evaluateSingleWorksheetPageSlice(
        entry.sheet,
        pNum,
        pTot,
        entry.bodyRows,
        entry.headerRows,
        entry.footerRows,
        options
      );
      return {
        ...entry,
        pageNumber: pNum,
        totalPages: pTot,
        sheet: nextSheet,
      };
    }

    if (isWorkbookDataPage(entry)) {
      const targetSids = options?.sheetId
        ? [options.sheetId]
        : entry.sheetOrder && entry.sheetOrder.length > 0
          ? entry.sheetOrder
          : Object.keys(entry.sheets ?? {});
      const nextSheets: Record<string, Partial<IWorksheetData>> = { ...(entry.sheets ?? {}) };
      for (const sid of targetSids) {
        if (!nextSheets[sid]) continue;
        nextSheets[sid] = evaluateSingleWorksheetPageSlice(
          nextSheets[sid],
          pageNum,
          totalPages,
          undefined,
          undefined,
          undefined,
          options
        );
      }
      return {
        ...entry,
        sheets: nextSheets,
      };
    }

    return evaluateSingleWorksheetPageSlice(
      entry,
      pageNum,
      totalPages,
      undefined,
      undefined,
      undefined,
      options
    );
  });
}

// ============================================================================
// 2. JSON, Formatting, Chinese Numeral, Collection, Param & Statistical Functions
// ============================================================================

/**
 * `=JSON(input, dotPath)` — parses JSON string (if string) or traverses nested object/array path
 * such as `customer.address.city` or `items.0.sku`.
 */
export function evaluateJsonPath(input: unknown, dotPath: string): unknown {
  if (input === undefined || input === null || input === '') return '';
  let rootObj: unknown = input;
  if (typeof input === 'string') {
    const trimmed = input.trim();
    if (!trimmed) return '';
    try {
      rootObj = JSON.parse(trimmed);
    } catch {
      return '';
    }
  }
  const cleanPath = unquoteArg(dotPath)
    .replace(/^\$\.?/, '')
    .replace(/\[(\d+)\]/g, '.$1')
    .trim();
  if (!cleanPath) {
    return typeof rootObj === 'object' && rootObj !== null ? JSON.stringify(rootObj) : rootObj;
  }
  const segments = cleanPath.split('.').filter(Boolean);
  let cur: unknown = rootObj;
  for (const seg of segments) {
    if (cur === null || cur === undefined || typeof cur !== 'object') {
      return '';
    }
    if (Array.isArray(cur)) {
      const idx = Number(seg);
      cur = Number.isInteger(idx) ? cur[idx] : undefined;
    } else {
      cur = (cur as Record<string, unknown>)[seg];
    }
  }
  if (cur === undefined || cur === null) return '';
  if (typeof cur === 'object') return JSON.stringify(cur);
  return cur;
}

interface IParsedDateParts {
  year: number;
  month: number;
  day: number;
  hours: number;
  minutes: number;
  seconds: number;
}

function parseDateParts(raw: unknown): IParsedDateParts | null {
  if (raw === undefined || raw === null || raw === '') return null;
  if (raw instanceof Date) {
    if (Number.isNaN(raw.getTime())) return null;
    return {
      year: raw.getFullYear(),
      month: raw.getMonth() + 1,
      day: raw.getDate(),
      hours: raw.getHours(),
      minutes: raw.getMinutes(),
      seconds: raw.getSeconds(),
    };
  }
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    // Excel serial date range (approx years 1954..2119)
    if (raw >= 20000 && raw <= 80000) {
      const utcMs = Math.round((raw - 25569) * 86400 * 1000);
      const d = new Date(utcMs);
      return {
        year: d.getUTCFullYear(),
        month: d.getUTCMonth() + 1,
        day: d.getUTCDate(),
        hours: d.getUTCHours(),
        minutes: d.getUTCMinutes(),
        seconds: d.getUTCSeconds(),
      };
    }
    const ms = raw >= 1e9 && raw < 1e11 ? raw * 1000 : raw;
    const d = new Date(ms);
    if (Number.isNaN(d.getTime())) return null;
    return {
      year: d.getFullYear(),
      month: d.getMonth() + 1,
      day: d.getDate(),
      hours: d.getHours(),
      minutes: d.getMinutes(),
      seconds: d.getSeconds(),
    };
  }

  const str = String(raw).trim();
  if (!str) return null;

  // Deterministic component parse to avoid local timezone day-shift on ISO dates
  const isoMatch = str.match(
    /^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/
  );
  if (isoMatch) {
    return {
      year: Number(isoMatch[1]),
      month: Number(isoMatch[2]),
      day: Number(isoMatch[3]),
      hours: isoMatch[4] !== undefined ? Number(isoMatch[4]) : 0,
      minutes: isoMatch[5] !== undefined ? Number(isoMatch[5]) : 0,
      seconds: isoMatch[6] !== undefined ? Number(isoMatch[6]) : 0,
    };
  }

  const timeOnlyMatch = str.match(/^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/);
  if (timeOnlyMatch) {
    return {
      year: 1970,
      month: 1,
      day: 1,
      hours: Number(timeOnlyMatch[1]),
      minutes: Number(timeOnlyMatch[2]),
      seconds: timeOnlyMatch[3] !== undefined ? Number(timeOnlyMatch[3]) : 0,
    };
  }

  if (/^\d{10,13}$/.test(str)) {
    return parseDateParts(Number(str));
  }

  const fallback = new Date(str);
  if (Number.isNaN(fallback.getTime())) return null;
  return {
    year: fallback.getFullYear(),
    month: fallback.getMonth() + 1,
    day: fallback.getDate(),
    hours: fallback.getHours(),
    minutes: fallback.getMinutes(),
    seconds: fallback.getSeconds(),
  };
}

/**
 * `=FORMATDATE(value, pattern)` — formats date/datetime values using patterns such as
 * `yyyy-MM-dd`, `yyyy/MM/dd`, `yyyy年MM月dd日`, `yyyy-MM-dd HH:mm:ss`, `HH:mm`.
 */
export function formatReportDate(value: unknown, pattern = 'yyyy-MM-dd'): string {
  const parts = parseDateParts(value);
  if (!parts) return '';
  const pat = unquoteArg(pattern) || 'yyyy-MM-dd';
  const pad2 = (n: number) => String(n).padStart(2, '0');
  return pat.replace(/yyyy|yy|MM|M|dd|d|HH|H|mm|m|ss|s/g, (token) => {
    switch (token) {
      case 'yyyy':
        return String(parts.year).padStart(4, '0');
      case 'yy':
        return String(parts.year).slice(-2);
      case 'MM':
        return pad2(parts.month);
      case 'M':
        return String(parts.month);
      case 'dd':
        return pad2(parts.day);
      case 'd':
        return String(parts.day);
      case 'HH':
        return pad2(parts.hours);
      case 'H':
        return String(parts.hours);
      case 'mm':
        return pad2(parts.minutes);
      case 'm':
        return String(parts.minutes);
      case 'ss':
        return pad2(parts.seconds);
      case 's':
        return String(parts.seconds);
      default:
        return token;
    }
  });
}

/**
 * `=FORMATNUMBER(value, pattern)` — formats numbers using patterns such as
 * `#,##0.00`, `#,##0`, `0.00%`, `0.0%`, `¥#,##0.00`.
 */
export function formatReportNumber(value: unknown, pattern = '#,##0.00'): string {
  if (value === undefined || value === null || String(value).trim() === '') return '';
  const rawNum = Number(value);
  if (!Number.isFinite(rawNum)) return String(value);

  const pat = unquoteArg(pattern) || '#,##0.00';
  const isPercent = pat.includes('%');
  const scaled = isPercent ? rawNum * 100 : rawNum;

  const coreMatch = pat.match(/^([^0#,.%-]*)([0#,.]+?)([^0#,.%]*)(%?)$/);
  const prefix = coreMatch ? coreMatch[1] : '';
  const numSpec = coreMatch ? coreMatch[2] : pat;
  const suffix = coreMatch ? `${coreMatch[3]}${coreMatch[4]}` : isPercent ? '%' : '';

  const useGrouping = numSpec.includes(',');
  const dotIdx = numSpec.indexOf('.');
  const fracSpec = dotIdx >= 0 ? numSpec.slice(dotIdx + 1) : '';
  const minDecimals = (fracSpec.match(/0/g) ?? []).length;
  const maxDecimals = fracSpec.length;

  const isNeg = scaled < 0;
  const absVal = Math.abs(scaled);
  const factor = 10 ** maxDecimals;
  const rounded = Math.round((absVal + Number.EPSILON) * factor) / factor;

  let fixedStr = rounded.toFixed(maxDecimals);
  if (maxDecimals > minDecimals && fixedStr.includes('.')) {
    while (fixedStr.length - fixedStr.indexOf('.') - 1 > minDecimals && fixedStr.endsWith('0')) {
      fixedStr = fixedStr.slice(0, -1);
    }
    if (fixedStr.endsWith('.')) {
      fixedStr = fixedStr.slice(0, -1);
    }
  }

  const [intPartRaw, decPart] = fixedStr.split('.');
  const intPart = useGrouping
    ? intPartRaw.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
    : intPartRaw;

  const signStr = isNeg && rounded > 0 ? '-' : '';
  const formattedDigits = decPart !== undefined && decPart !== '' ? `${intPart}.${decPart}` : intPart;
  return `${signStr}${prefix}${formattedDigits}${suffix}`;
}

const CHN_DIGITS = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
const CHN_SMALL_UNITS = ['', '十', '百', '千'];
const CHN_UPPER_DIGITS = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];
const CHN_UPPER_SMALL_UNITS = ['', '拾', '佰', '仟'];
const CHN_SECTION_UNITS = ['', '万', '亿', '兆'];

function convertFourDigitSectionToChn(section: number, useUpper = false): string {
  const digits = useUpper ? CHN_UPPER_DIGITS : CHN_DIGITS;
  const units = useUpper ? CHN_UPPER_SMALL_UNITS : CHN_SMALL_UNITS;
  let out = '';
  let zeroPending = false;
  for (let pos = 3; pos >= 0; pos--) {
    const divisor = 10 ** pos;
    const digit = Math.floor(section / divisor) % 10;
    if (digit === 0) {
      if (out !== '') zeroPending = true;
    } else {
      if (zeroPending) {
        out += '零';
        zeroPending = false;
      }
      out += digits[digit] + units[pos];
    }
  }
  return out;
}

/**
 * `=CHN(num, [upper])` — converts numbers to Chinese numerals (`upper = false` -> `'一百二十三'`,
 * `upper = true` -> `'壹佰贰拾叁'`, distinct from currency-suffixed `=CNMONEY` / `=RMB`).
 */
export function formatChineseNumeral(numInput: unknown, upper?: unknown): string {
  if (numInput === undefined || numInput === null || String(numInput).trim() === '') return '';
  const num = Number(numInput);
  if (!Number.isFinite(num)) return String(numInput);
  if (num === 0) return '零';

  const useUpper =
    upper === true ||
    upper === 1 ||
    upper === '1' ||
    (typeof upper === 'string' && /^(true|upper|uppercase|大写)$/i.test(unquoteArg(upper)));
  const digits = useUpper ? CHN_UPPER_DIGITS : CHN_DIGITS;

  const isNeg = num < 0;
  const absStr = String(Math.abs(num));
  const [intStr, fracStr] = absStr.split('.');
  let intVal = Math.floor(Number(intStr));

  let intChn = '';
  if (intVal === 0) {
    intChn = '零';
  } else {
    const sections: number[] = [];
    while (intVal > 0) {
      sections.push(intVal % 10000);
      intVal = Math.floor(intVal / 10000);
    }
    let needZeroAcrossSection = false;
    for (let i = sections.length - 1; i >= 0; i--) {
      const sec = sections[i];
      if (sec === 0) {
        if (intChn !== '') needZeroAcrossSection = true;
        continue;
      }
      if (needZeroAcrossSection || (intChn !== '' && sec < 1000)) {
        intChn += '零';
      }
      intChn += convertFourDigitSectionToChn(sec, useUpper) + CHN_SECTION_UNITS[i];
      needZeroAcrossSection = false;
    }
    if (!useUpper && intChn.startsWith('一十')) {
      intChn = intChn.slice(1);
    }
  }

  let fracChn = '';
  if (fracStr) {
    fracChn = `点${fracStr
      .split('')
      .map((d) => digits[Number(d)] ?? '')
      .join('')}`;
  }

  return `${isNeg ? '负' : ''}${intChn}${fracChn}`;
}

export function normalizeReportList(raw: unknown): unknown[] {
  if (Array.isArray(raw)) return [...raw];
  if (raw === undefined || raw === null || raw === '') return [];
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!trimmed) return [];
    if (trimmed.startsWith('[') && trimmed.endsWith(']')) {
      try {
        const parsed = JSON.parse(trimmed);
        if (Array.isArray(parsed)) return parsed;
      } catch {
        // Fallback to comma split below
      }
    }
    return trimmed.split(',').map((item) => {
      const s = unquoteArg(item);
      const n = Number(s);
      return s !== '' && Number.isFinite(n) ? n : s;
    });
  }
  return [raw];
}

/**
 * `=ORDER(list, dir)` — sorts a collection in `'asc'` (default) or `'desc'` order.
 */
export function orderReportList(listInput: unknown, dir: unknown = 'asc'): unknown[] {
  const arr = normalizeReportList(listInput);
  if (arr.length <= 1) return arr;
  const dirStr = unquoteArg(String(dir ?? 'asc')).toLowerCase();
  const isDesc = dirStr === 'desc' || dirStr === '-1' || dirStr === '0' || dir === false;

  const nonEmpty = arr.filter((v) => v !== undefined && v !== null && String(v).trim() !== '');
  const allNumeric =
    nonEmpty.length > 0 && nonEmpty.every((v) => Number.isFinite(Number(v)));

  return [...arr].sort((a, b) => {
    let cmp = 0;
    if (allNumeric) {
      const na = Number(a);
      const nb = Number(b);
      cmp = na === nb ? 0 : na < nb ? -1 : 1;
    } else {
      cmp = String(a ?? '').localeCompare(String(b ?? ''), 'zh-CN');
    }
    return isDesc ? -cmp : cmp;
  });
}

export function createReportList(...items: unknown[]): unknown[] {
  return items;
}

/**
 * `=GET(list, [index], [prop])` — 1/2/3-argument collection & property accessor:
 * - 1-arg `GET(list)`: returns 0th element of `list`
 * - 2-arg `GET(list, indexOrProp)`: numeric `index` (0-based, negative from end) OR property path on object/first item
 * - 3-arg `GET(list, index, prop)`: gets element at `index` and extracts nested `prop`
 */
export function getReportListElement(
  listInput: unknown,
  indexInput?: unknown,
  propInput?: unknown
): unknown {
  const arr = normalizeReportList(listInput);
  if (arr.length === 0) return '';

  let targetElem: unknown;
  if (indexInput === undefined || indexInput === null || String(indexInput).trim() === '') {
    targetElem = arr[0];
  } else {
    const rawIdxStr = unquoteArg(String(indexInput));
    const parsedNum = Number(rawIdxStr);
    if (rawIdxStr !== '' && Number.isFinite(parsedNum) && Number.isInteger(parsedNum)) {
      const effectiveIdx = parsedNum < 0 ? arr.length + parsedNum : parsedNum;
      if (effectiveIdx < 0 || effectiveIdx >= arr.length) return '';
      targetElem = arr[effectiveIdx];
    } else if (propInput === undefined) {
      // 2-arg property extraction e.g. `GET(objOrList, 'name')`
      const firstObj = arr[0];
      if (firstObj && typeof firstObj === 'object') {
        const val = resolvePathInContext(firstObj as Record<string, unknown>, rawIdxStr);
        return val === undefined || val === null ? '' : val;
      }
      return '';
    } else {
      targetElem = arr[0];
    }
  }

  if (propInput !== undefined && propInput !== null && String(propInput).trim() !== '') {
    const propKey = unquoteArg(String(propInput));
    if (targetElem && typeof targetElem === 'object') {
      const val = resolvePathInContext(targetElem as Record<string, unknown>, propKey);
      return val === undefined || val === null ? '' : val;
    }
    if (typeof targetElem === 'string') {
      try {
        const parsed = JSON.parse(targetElem);
        if (parsed && typeof parsed === 'object') {
          const val = resolvePathInContext(parsed as Record<string, unknown>, propKey);
          return val === undefined || val === null ? '' : val;
        }
      } catch {
        // Ignore non-JSON string
      }
    }
    return '';
  }

  return targetElem ?? '';
}

export function resolveReportParam(
  dataset: Record<string, unknown> | undefined,
  paramName: string
): unknown {
  if (!dataset) return '';
  const cleanName = unquoteArg(paramName).replace(/^\$?param\./, '').trim();
  if (!cleanName) return '';
  const dollarBag =
    dataset.$param && typeof dataset.$param === 'object'
      ? (dataset.$param as Record<string, unknown>)
      : undefined;
  const paramBag =
    dataset.param && typeof dataset.param === 'object'
      ? (dataset.param as Record<string, unknown>)
      : undefined;
  const val = dollarBag?.[cleanName] ?? paramBag?.[cleanName] ?? dataset[cleanName];
  return val === undefined || val === null ? '' : val;
}

export function isReportParamEmpty(
  dataset: Record<string, unknown> | undefined,
  paramName: string
): boolean {
  if (!dataset) return true;
  const cleanName = unquoteArg(paramName).replace(/^\$?param\./, '').trim();
  if (!cleanName) return true;
  const dollarBag =
    dataset.$param && typeof dataset.$param === 'object'
      ? (dataset.$param as Record<string, unknown>)
      : undefined;
  const paramBag =
    dataset.param && typeof dataset.param === 'object'
      ? (dataset.param as Record<string, unknown>)
      : undefined;
  const val = dollarBag?.[cleanName] ?? paramBag?.[cleanName] ?? dataset[cleanName];
  if (val === undefined || val === null) return true;
  if (Array.isArray(val)) return val.length === 0;
  return String(val).trim() === '';
}

function toFiniteNumbers(values: unknown[]): number[] {
  const nums: number[] = [];
  for (const item of values) {
    if (Array.isArray(item)) {
      nums.push(...toFiniteNumbers(item));
      continue;
    }
    if (item === undefined || item === null || String(item).trim() === '') continue;
    const n = Number(item);
    if (Number.isFinite(n)) nums.push(n);
  }
  return nums;
}

export function computeMedian(values: unknown[]): number {
  const nums = toFiniteNumbers(values).sort((a, b) => a - b);
  if (nums.length === 0) return 0;
  const mid = Math.floor(nums.length / 2);
  const raw = nums.length % 2 === 1 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
  return Math.round(raw * 1e6) / 1e6;
}

export function computeMode(values: unknown[]): number {
  const nums = toFiniteNumbers(values);
  if (nums.length === 0) return 0;
  const counts = new Map<number, number>();
  let bestVal = nums[0];
  let bestCount = 0;
  for (const n of nums) {
    const next = (counts.get(n) ?? 0) + 1;
    counts.set(n, next);
    if (next > bestCount) {
      bestCount = next;
      bestVal = n;
    }
  }
  return bestVal;
}

/**
 * Population standard deviation (`sqrt(sum((x - mean)^2) / N)`).
 */
export function computeStdevP(values: unknown[]): number {
  const nums = toFiniteNumbers(values);
  if (nums.length === 0) return 0;
  const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
  const variance = nums.reduce((acc, x) => acc + (x - mean) ** 2, 0) / nums.length;
  return Math.round(Math.sqrt(variance) * 1e6) / 1e6;
}

/**
 * Sample variance (`VARA`) including booleans (`true` -> `1`, `false` -> `0`) and text (`0`),
 * dividing by `N - 1`.
 */
export function computeVarA(values: unknown[]): number {
  const coerced: number[] = [];
  const collect = (items: unknown[]) => {
    for (const v of items) {
      if (Array.isArray(v)) {
        collect(v);
        continue;
      }
      if (v === undefined || v === null || v === '') continue;
      if (typeof v === 'boolean') {
        coerced.push(v ? 1 : 0);
        continue;
      }
      if (typeof v === 'number') {
        if (Number.isFinite(v)) coerced.push(v);
        continue;
      }
      const str = String(v).trim();
      if (!str) continue;
      if (/^true$/i.test(str)) {
        coerced.push(1);
      } else if (/^false$/i.test(str)) {
        coerced.push(0);
      } else {
        const n = Number(str);
        coerced.push(Number.isFinite(n) ? n : 0);
      }
    }
  };
  collect(values);
  if (coerced.length <= 1) return 0;
  const mean = coerced.reduce((a, b) => a + b, 0) / coerced.length;
  const sampleVar = coerced.reduce((acc, x) => acc + (x - mean) ** 2, 0) / (coerced.length - 1);
  return Math.round(sampleVar * 1e6) / 1e6;
}

/**
 * `=WEEK(date)` — returns 1-based week of year (`1..53`, Monday-start by default).
 */
export function computeWeekOfYear(dateVal: unknown, returnType = 2): number {
  const parts = parseDateParts(dateVal);
  if (!parts) return 0;
  const targetUtc = Date.UTC(parts.year, parts.month - 1, parts.day);
  const jan1Utc = Date.UTC(parts.year, 0, 1);
  const dayOfYear0 = Math.floor((targetUtc - jan1Utc) / 86400000);
  const jan1SundayDow = new Date(jan1Utc).getUTCDay(); // 0=Sun..6=Sat

  if (returnType === 1) {
    return Math.floor((dayOfYear0 + jan1SundayDow) / 7) + 1;
  }
  const jan1MondayDow = (jan1SundayDow + 6) % 7; // 0=Mon..6=Sun
  return Math.floor((dayOfYear0 + jan1MondayDow) / 7) + 1;
}

const CN_WEEKDAY_NAMES = ['星期日', '星期一', '星期二', '星期三', '星期四', '星期五', '星期六'];

export function formatChineseWeekday(dateVal?: unknown): string {
  const parts =
    dateVal === undefined || dateVal === null || String(dateVal).trim() === ''
      ? parseDateParts(new Date())
      : parseDateParts(dateVal);
  if (!parts) return '';
  const dow = new Date(Date.UTC(parts.year, parts.month - 1, parts.day)).getUTCDay();
  return CN_WEEKDAY_NAMES[dow] ?? '';
}

/**
 * Unified `=WEEK([date], [mode])`:
 * - 0-arg `WEEK()`: returns Chinese weekday of current date (`"星期一".."星期日"`)
 * - 2-arg `WEEK(date, "cn" | "weekday" | 0)`: returns Chinese weekday (`"星期一".."星期日"`)
 * - 1-arg `WEEK(date)` or numeric mode (`1 | 2`): returns 1-based week of year (`1..53`)
 */
export function evaluateWeekExpression(dateVal?: unknown, mode?: unknown): string | number {
  if (dateVal === undefined || dateVal === null || String(dateVal).trim() === '') {
    return formatChineseWeekday(new Date());
  }
  if (mode !== undefined && mode !== null && String(mode).trim() !== '') {
    const mStr = unquoteArg(String(mode)).toLowerCase();
    if (mStr === 'cn' || mStr === 'zh' || mStr === 'weekday' || mStr === '0' || mode === 0 || mode === true) {
      return formatChineseWeekday(dateVal);
    }
    return computeWeekOfYear(dateVal, Number(mStr) || 2);
  }
  return computeWeekOfYear(dateVal, 2);
}

export function formatNowStr(pattern = 'yyyy-MM-dd HH:mm:ss'): string {
  return formatReportDate(new Date(), pattern || 'yyyy-MM-dd HH:mm:ss');
}

export function formatDateStr(
  dateVal?: unknown,
  pattern = 'yyyy-MM-dd',
  offset?: unknown
): string {
  const baseParts =
    dateVal === undefined || dateVal === null || String(dateVal).trim() === ''
      ? parseDateParts(new Date())
      : parseDateParts(dateVal);
  if (!baseParts) return '';

  const d = new Date(
    baseParts.year,
    baseParts.month - 1,
    baseParts.day,
    baseParts.hours,
    baseParts.minutes,
    baseParts.seconds
  );

  if (offset !== undefined && offset !== null && String(offset).trim() !== '') {
    const offRaw = unquoteArg(String(offset));
    const unitMatch = offRaw.match(/^([+-]?\d+)\s*([yMdHms]?)$/);
    if (unitMatch) {
      const delta = Number(unitMatch[1]);
      const unit = unitMatch[2] || 'd';
      if (unit === 'y') d.setFullYear(d.getFullYear() + delta);
      else if (unit === 'M') d.setMonth(d.getMonth() + delta);
      else if (unit === 'H') d.setHours(d.getHours() + delta);
      else if (unit === 'm') d.setMinutes(d.getMinutes() + delta);
      else if (unit === 's') d.setSeconds(d.getSeconds() + delta);
      else d.setDate(d.getDate() + delta);
    }
  }

  return formatReportDate(d, pattern || 'yyyy-MM-dd');
}

export function isReportDate(val: unknown): boolean {
  if (val instanceof Date) return !Number.isNaN(val.getTime());
  if (typeof val !== 'string') return false;
  const s = val.trim();
  if (!s) return false;
  if (!/^\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?(?:[T\s]\d{1,2}:\d{1,2}(?::\d{1,2})?)?$/.test(s)) {
    return false;
  }
  const parts = parseDateParts(s);
  if (!parts) return false;
  const check = new Date(Date.UTC(parts.year, parts.month - 1, parts.day));
  return (
    check.getUTCFullYear() === parts.year &&
    check.getUTCMonth() + 1 === parts.month &&
    check.getUTCDate() === parts.day
  );
}

export function isReportTime(val: unknown): boolean {
  if (val instanceof Date) return !Number.isNaN(val.getTime());
  if (typeof val !== 'string') return false;
  const s = val.trim();
  return /^(?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(s) ||
    /^\d{4}[-/]\d{1,2}[-/]\d{1,2}[T\s](?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(s);
}

export function isReportNumber(val: unknown): boolean {
  if (typeof val === 'number') return Number.isFinite(val);
  if (typeof val === 'string') {
    const t = val.trim();
    return t !== '' && Number.isFinite(Number(t));
  }
  return false;
}

export function roundSignificantDigits(val: unknown, sigDigits: unknown = 2): number {
  const n = Number(val);
  if (!Number.isFinite(n) || n === 0) return 0;
  const sig = Math.max(1, Math.min(15, Math.trunc(Number(sigDigits) || 2)));
  return Number(n.toPrecision(sig));
}

export function truncNumber(val: unknown, digits: unknown = 0): number {
  const n = Number(val);
  if (!Number.isFinite(n)) return 0;
  const d = Math.trunc(Number(digits) || 0);
  if (d === 0) return Math.trunc(n);
  const factor = 10 ** d;
  return Math.trunc(n * factor) / factor;
}

export function charFromCode(code: unknown): string {
  const c = Math.trunc(Number(code));
  if (!Number.isFinite(c) || c < 0 || c > 0x10ffff) return '';
  return String.fromCodePoint(c);
}

export function buildDateString(year: unknown, month: unknown, day: unknown): string {
  const y = Math.trunc(Number(year));
  const m = Math.trunc(Number(month));
  const d = Math.trunc(Number(day));
  if (!Number.isFinite(y) || !Number.isFinite(m) || !Number.isFinite(d)) return '';
  const dt = new Date(Date.UTC(y, m - 1, d));
  const pad2 = (n: number) => String(n).padStart(2, '0');
  return `${String(dt.getUTCFullYear()).padStart(4, '0')}-${pad2(dt.getUTCMonth() + 1)}-${pad2(dt.getUTCDate())}`;
}

export function extractDateYear(val?: unknown): number {
  const p =
    val === undefined || val === null || String(val).trim() === ''
      ? parseDateParts(new Date())
      : parseDateParts(val);
  return p ? p.year : 0;
}

export function extractDateMonth(val?: unknown): number {
  const p =
    val === undefined || val === null || String(val).trim() === ''
      ? parseDateParts(new Date())
      : parseDateParts(val);
  return p ? p.month : 0;
}

export function extractDateDay(val?: unknown): number {
  const p =
    val === undefined || val === null || String(val).trim() === ''
      ? parseDateParts(new Date())
      : parseDateParts(val);
  return p ? p.day : 0;
}

export function stringLength(val: unknown): number {
  if (Array.isArray(val)) return val.length;
  if (val === undefined || val === null) return 0;
  return Array.from(String(val)).length;
}

export function stringIndexOf(str: unknown, search: unknown, fromIndex: unknown = 0): number {
  const s = String(str ?? '');
  const sub = String(search ?? '');
  const from = Math.max(0, Math.trunc(Number(fromIndex) || 0));
  return s.indexOf(sub, from);
}

export function stringSubstring(str: unknown, start: unknown, end?: unknown): string {
  const s = String(str ?? '');
  const st = Math.max(0, Math.trunc(Number(start) || 0));
  if (end === undefined || end === null || String(end).trim() === '') {
    return s.substring(st);
  }
  return s.substring(st, Math.max(st, Math.trunc(Number(end) || 0)));
}

/**
 * Supports both 3-arg report string replacement `REPLACE(text, searchStr, newStr)`
 * AND 4-arg Excel positional replacement `REPLACE(old_text, start_num, num_chars, new_text)`.
 */
export function evaluateStringReplace(args: unknown[]): string {
  if (args.length >= 4) {
    const oldText = String(args[0] ?? '');
    const start1 = Math.max(1, Math.trunc(Number(args[1]) || 1));
    const numChars = Math.max(0, Math.trunc(Number(args[2]) || 0));
    const newText = String(args[3] ?? '');
    return oldText.slice(0, start1 - 1) + newText + oldText.slice(start1 - 1 + numChars);
  }
  const src = String(args[0] ?? '');
  const target = String(args[1] ?? '');
  const repl = String(args[2] ?? '');
  if (target === '') return src;
  return src.split(target).join(repl);
}

export function stringTrim(val: unknown): string {
  return String(val ?? '').trim();
}

export function stringUpper(val: unknown): string {
  return String(val ?? '').toUpperCase();
}

export function stringLower(val: unknown): string {
  return String(val ?? '').toLowerCase();
}

export function mathCeil(val: unknown, significance?: unknown): number {
  const n = Number(val);
  if (!Number.isFinite(n)) return 0;
  if (significance !== undefined && significance !== null && String(significance).trim() !== '') {
    const sig = Number(significance);
    if (Number.isFinite(sig) && sig !== 0) {
      return Math.round(Math.ceil(n / sig) * sig * 1e8) / 1e8;
    }
  }
  return Math.ceil(n);
}

export function mathFloor(val: unknown, significance?: unknown): number {
  const n = Number(val);
  if (!Number.isFinite(n)) return 0;
  if (significance !== undefined && significance !== null && String(significance).trim() !== '') {
    const sig = Number(significance);
    if (Number.isFinite(sig) && sig !== 0) {
      return Math.round(Math.floor(n / sig) * sig * 1e8) / 1e8;
    }
  }
  return Math.floor(n);
}

export function mathPow(base: unknown, exp: unknown): number {
  const r = Math.pow(Number(base), Number(exp));
  return Number.isFinite(r) ? Math.round(r * 1e8) / 1e8 : 0;
}

export function mathRandom(min?: unknown, max?: unknown): number {
  if (min === undefined && max === undefined) {
    return Math.random();
  }
  if (max === undefined) {
    const hi = Number(min);
    return Number.isFinite(hi) ? Math.random() * hi : Math.random();
  }
  const lo = Number(min);
  const hi = Number(max);
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) return Math.random();
  return lo + Math.random() * (hi - lo);
}

export function mathLog(val: unknown, base?: unknown): number {
  const n = Number(val);
  if (!Number.isFinite(n) || n <= 0) return 0;
  if (base !== undefined && base !== null && String(base).trim() !== '') {
    const b = Number(base);
    if (Number.isFinite(b) && b > 0 && b !== 1) {
      return Math.round((Math.log(n) / Math.log(b)) * 1e8) / 1e8;
    }
  }
  return Math.round(Math.log(n) * 1e8) / 1e8;
}

export function mathLog10(val: unknown): number {
  const n = Number(val);
  if (!Number.isFinite(n) || n <= 0) return 0;
  return Math.round(Math.log10(n) * 1e8) / 1e8;
}

export function mathSin(val: unknown): number {
  const n = Number(val);
  return Number.isFinite(n) ? Math.round(Math.sin(n) * 1e8) / 1e8 : 0;
}

export function mathCos(val: unknown): number {
  const n = Number(val);
  return Number.isFinite(n) ? Math.round(Math.cos(n) * 1e8) / 1e8 : 0;
}

export function mathTan(val: unknown): number {
  const n = Number(val);
  return Number.isFinite(n) ? Math.round(Math.tan(n) * 1e8) / 1e8 : 0;
}

export function mathSqrt(val: unknown): number {
  const n = Number(val);
  return Number.isFinite(n) && n >= 0 ? Math.round(Math.sqrt(n) * 1e8) / 1e8 : 0;
}

export function mathExp(val: unknown): number {
  const n = Number(val);
  if (!Number.isFinite(n)) return 0;
  const r = Math.exp(n);
  return Number.isFinite(r) ? Math.round(r * 1e8) / 1e8 : 0;
}

/**
 * Unescapes XML/HTML operator entities (`&lt;`, `&gt;`, `&le;`, `&ge;`, `&ne;`, `&amp;`, `&quot;`, `&apos;`)
 * in formula and condition expressions before parsing.
 */
export function unescapeFormulaHtmlEntities(expr: string): string {
  if (!expr || !expr.includes('&')) return expr;
  return expr
    .replace(/&le;/gi, '<=')
    .replace(/&ge;/gi, '>=')
    .replace(/&ne;/gi, '!=')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&apos;/gi, "'")
    .replace(/&amp;/gi, '&');
}

// ============================================================================
// 3. Dynamic `ConditionProperty` Cell Engine & Custom Bucket Regrouping
// ============================================================================

function resolvePathInContext(ctx: Record<string, unknown> | undefined, rawPath: string): unknown {
  if (!ctx || !rawPath) return undefined;
  const clean = rawPath.replace(/^[#$]/, '').replace(/\[\]/g, '').trim();
  if (!clean) return undefined;
  if (clean in ctx) return ctx[clean];
  const parts = clean.replace(/\[(\d+)\]/g, '.$1').split('.').filter(Boolean);
  let cur: unknown = ctx;
  for (const p of parts) {
    if (cur == null || typeof cur !== 'object') break;
    cur = (cur as Record<string, unknown>)[p];
  }
  if (cur !== undefined) return cur;
  // Also try stripping dataset prefix `sales.amount` -> `amount` on item context
  const dotIdx = clean.indexOf('.');
  if (dotIdx > 0) {
    const tail = clean.slice(dotIdx + 1);
    if (tail in ctx) return ctx[tail];
  }
  return undefined;
}

export function matchesConditionOperator(
  leftVal: unknown,
  op: SheetConditionOperator,
  rightVal: unknown
): boolean {
  const leftStr = leftVal === undefined || leftVal === null ? '' : String(leftVal).trim();

  if (op === 'in' || op === 'notIn') {
    const list = Array.isArray(rightVal)
      ? rightVal
      : String(rightVal ?? '')
          .split(',')
          .map((s) => unquoteArg(s))
          .filter((s) => s !== '');
    const hit = list.some((item) => matchesConditionOperator(leftVal, 'eq', item));
    return op === 'in' ? hit : !hit;
  }

  if (op === 'like') {
    const patRaw = String(rightVal ?? '');
    if (!patRaw) return true;
    if (patRaw.includes('%') || patRaw.includes('_')) {
      const escaped = patRaw
        .replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
        .replace(/%/g, '.*')
        .replace(/_/g, '.');
      return new RegExp(`^${escaped}$`, 'i').test(leftStr);
    }
    return leftStr.toLowerCase().includes(patRaw.toLowerCase());
  }

  const rightStr = rightVal === undefined || rightVal === null ? '' : String(rightVal).trim();
  const leftNum = Number(leftStr);
  const rightNum = Number(rightStr);
  const bothNumeric =
    leftStr !== '' &&
    rightStr !== '' &&
    Number.isFinite(leftNum) &&
    Number.isFinite(rightNum);

  if (op === 'eq') {
    return bothNumeric ? leftNum === rightNum : leftStr === rightStr;
  }
  if (op === 'neq') {
    return bothNumeric ? leftNum !== rightNum : leftStr !== rightStr;
  }
  if (leftStr === '' || rightStr === '') return false;
  if (bothNumeric) {
    if (op === 'gt') return leftNum > rightNum;
    if (op === 'gte') return leftNum >= rightNum;
    if (op === 'lt') return leftNum < rightNum;
    if (op === 'lte') return leftNum <= rightNum;
  } else {
    if (op === 'gt') return leftStr > rightStr;
    if (op === 'gte') return leftStr >= rightStr;
    if (op === 'lt') return leftStr < rightStr;
    if (op === 'lte') return leftStr <= rightStr;
  }
  return false;
}

function resolveConditionLeftValue(
  cond: ISheetConditionItem,
  rawCellVal: unknown,
  row: number,
  sheet: Partial<IWorksheetData>,
  rowContext?: Record<string, unknown>
): unknown {
  const mode = cond.left ?? (cond.expr ? 'field' : 'current');
  if (mode === 'current' || !cond.expr) {
    return rawCellVal;
  }

  const expr = cond.expr.trim();
  if (expr === '${value}' || expr === 'value' || expr === '$value') {
    return rawCellVal;
  }

  if (mode === 'field') {
    const fromCtx = resolvePathInContext(rowContext, expr);
    if (fromCtx !== undefined) return fromCtx;
    // Check column letter e.g. `'C'` or cell ref `'C2'` on current row
    const colOnly = expr.match(/^\$?([A-Za-z]{1,3})(?:\$?\d+)?$/);
    if (colOnly) {
      const cIdx = letterToColIdx(colOnly[1]);
      const cellV = sheet.cellData?.[row]?.[cIdx]?.v;
      if (cellV !== undefined) return cellV;
    }
    return undefined;
  }

  // `mode === 'expr'`
  let resolvedExpr = expr.replace(/(?:\$|#)\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}/gu, (_m, token) => {
    if (token === 'value') return String(rawCellVal ?? '');
    const v = resolvePathInContext(rowContext, token);
    return v == null ? '' : String(v);
  });
  resolvedExpr = resolvedExpr.replace(/\$?([A-Za-z]{1,3})\$?(\d+)/g, (_m, colL) => {
    const cIdx = letterToColIdx(colL);
    const v = sheet.cellData?.[row]?.[cIdx]?.v;
    return v == null || String(v).trim() === '' ? '0' : String(v);
  });
  const numVal = evalSafeArithLocal(resolvedExpr);
  if (numVal !== null) return numVal;
  const fromCtxFallback = resolvePathInContext(rowContext, expr);
  return fromCtxFallback !== undefined ? fromCtxFallback : resolvedExpr;
}

export function evaluateConditionItems(
  conditions: ISheetConditionItem[],
  rawCellVal: unknown,
  row: number,
  sheet: Partial<IWorksheetData>,
  rowContext?: Record<string, unknown>
): boolean {
  if (!Array.isArray(conditions) || conditions.length === 0) return true;
  let acc = false;
  for (let i = 0; i < conditions.length; i++) {
    const cond = conditions[i];
    const leftVal = resolveConditionLeftValue(cond, rawCellVal, row, sheet, rowContext);
    const matched = matchesConditionOperator(leftVal, cond.op, cond.right);
    if (i === 0) {
      acc = matched;
    } else {
      const joinOp = cond.join ?? conditions[i - 1]?.join ?? 'and';
      acc = joinOp === 'or' ? acc || matched : acc && matched;
    }
  }
  return acc;
}

/**
 * Formats `rule.newValue`, supporting:
 * 1. Literal strings e.g. `'已审核'`
 * 2. Template placeholders e.g. `'[${value}]'` or `'${dept}-${value}'`
 * 3. String concatenation expressions e.g. `'[' + ${value} + ']'`
 */
export function formatConditionNewValue(
  newValueExpr: string,
  rawCellVal: unknown,
  rowContext?: Record<string, unknown>
): string {
  const trimmed = newValueExpr.trim();
  const resolveToken = (tokenRaw: string): string => {
    const tk = tokenRaw.trim();
    if ((tk.startsWith("'") && tk.endsWith("'")) || (tk.startsWith('"') && tk.endsWith('"'))) {
      return tk.slice(1, -1);
    }
    if (tk === '${value}' || tk === '#{value}' || tk === '{value}' || tk === 'value' || tk === '$value') {
      return rawCellVal == null ? '' : String(rawCellVal);
    }
    const wrapped = tk.match(/^(?:\$|#)?\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}$/u);
    if (wrapped) {
      if (wrapped[1] === 'value') return rawCellVal == null ? '' : String(rawCellVal);
      const fromCtx = resolvePathInContext(rowContext, wrapped[1]);
      return fromCtx == null ? '' : String(fromCtx);
    }
    const directCtx = resolvePathInContext(rowContext, tk);
    if (directCtx !== undefined && directCtx !== null) return String(directCtx);
    return tk;
  };

  // Detect concatenation expression like `'[' + ${value} + ']'`
  if (trimmed.includes('+') && (/['"]/.test(trimmed) || trimmed.includes('${'))) {
    const parts: string[] = [];
    let cur = '';
    let quote: string | null = null;
    for (let i = 0; i < trimmed.length; i++) {
      const ch = trimmed[i];
      if (quote) {
        cur += ch;
        if (ch === quote && trimmed[i - 1] !== '\\') quote = null;
        continue;
      }
      if (ch === "'" || ch === '"') {
        quote = ch;
        cur += ch;
        continue;
      }
      if (ch === '+') {
        parts.push(cur.trim());
        cur = '';
        continue;
      }
      cur += ch;
    }
    parts.push(cur.trim());
    if (parts.length > 1) {
      return parts.map(resolveToken).join('');
    }
  }

  if (
    (trimmed.startsWith("'") && trimmed.endsWith("'")) ||
    (trimmed.startsWith('"') && trimmed.endsWith('"'))
  ) {
    return trimmed.slice(1, -1);
  }

  if (trimmed.includes('${') || trimmed.includes('#{') || trimmed.includes('{value}')) {
    return trimmed
      .replace(/\{value\}/g, () => (rawCellVal == null ? '' : String(rawCellVal)))
      .replace(/(?:\$|#)\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}/gu, (_m, inner) => {
        if (inner === 'value') return rawCellVal == null ? '' : String(rawCellVal);
        const fromCtx = resolvePathInContext(rowContext, inner);
        return fromCtx == null ? '' : String(fromCtx);
      });
  }

  return newValueExpr;
}

function parseConditionScopeRange(scopeRange: string | undefined, maxR: number, maxC: number): IRange {
  if (!scopeRange || !scopeRange.trim()) {
    return { startRow: 0, endRow: Math.max(0, maxR), startColumn: 0, endColumn: Math.max(0, maxC) };
  }
  const clean = scopeRange.includes('!') ? scopeRange.split('!').pop()! : scopeRange;
  const parts = clean.split(':');
  const parseRef = (ref: string) => {
    const m = ref.trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
    if (!m) return null;
    return {
      col: letterToColIdx(m[1]),
      row: Math.max(0, Number(m[2]) - 1),
    };
  };
  const p1 = parseRef(parts[0]);
  const p2 = parts[1] ? parseRef(parts[1]) : p1;
  if (p1 && p2) {
    return {
      startRow: Math.min(p1.row, p2.row),
      endRow: Math.max(p1.row, p2.row),
      startColumn: Math.min(p1.col, p2.col),
      endColumn: Math.max(p1.col, p2.col),
    };
  }
  // Whole-column range like `B:B` or `C`
  const colOnly = clean.trim().match(/^\$?([A-Za-z]+)(?::\$?([A-Za-z]+))?$/);
  if (colOnly) {
    const c1 = letterToColIdx(colOnly[1]);
    const c2 = colOnly[2] ? letterToColIdx(colOnly[2]) : c1;
    return {
      startRow: 0,
      endRow: Math.max(0, maxR),
      startColumn: Math.min(c1, c2),
      endColumn: Math.max(c1, c2),
    };
  }
  return { startRow: 0, endRow: Math.max(0, maxR), startColumn: 0, endColumn: Math.max(0, maxC) };
}

export interface IApplyConditionPropertiesOptions {
  stylesMap?: Record<string, Nullable<IStyleData>>;
  rowContextsByRow?: Map<number, Record<string, unknown>>;
  dataset?: Record<string, unknown>;
}

function applySingleMatchedConditionRule(params: {
  sheet: Partial<IWorksheetData>;
  row: number;
  col: number;
  rule: ISheetConditionPropertyRule;
  rawCellVal: unknown;
  rowContext?: Record<string, unknown>;
  stylesMap?: Record<string, Nullable<IStyleData>>;
  triggerPageBreak: boolean;
}): void {
  const { sheet, row, col, rule, rawCellVal, rowContext, stylesMap, triggerPageBreak } = params;
  sheet.cellData = sheet.cellData ?? {};
  sheet.cellData[row] = sheet.cellData[row] ?? {};
  const existingCell: ICellData = sheet.cellData[row][col]
    ? { ...sheet.cellData[row][col] }
    : { v: '', t: CellValueType.STRING };

  const nextCustom: Record<string, unknown> = {
    ...((existingCell.custom as Record<string, unknown> | undefined) ?? {}),
  };

  if (rule.newValue !== undefined) {
    if (nextCustom._yudaoRawValue === undefined) {
      nextCustom._yudaoRawValue = rawCellVal;
    }
    const remapped = formatConditionNewValue(rule.newValue, rawCellVal, rowContext);
    existingCell.v = remapped;
    existingCell.t = CellValueType.STRING;
  }

  if (rule.cellStyle) {
    const cs = rule.cellStyle;
    const baseStyle: IStyleData =
      typeof existingCell.s === 'string'
        ? Tools.deepClone(stylesMap?.[existingCell.s] ?? {})
        : existingCell.s
          ? Tools.deepClone(existingCell.s)
          : {};
    if (cs.fg) baseStyle.cl = { rgb: cs.fg };
    if (cs.bg) baseStyle.bg = { rgb: cs.bg };
    if (typeof cs.fontSize === 'number') baseStyle.fs = cs.fontSize;
    if (typeof cs.bold === 'boolean') baseStyle.bl = cs.bold ? 1 : 0;
    if (typeof cs.italic === 'boolean') baseStyle.it = cs.italic ? 1 : 0;
    if (cs.align) {
      baseStyle.ht = cs.align === 'center' ? 2 : cs.align === 'right' ? 3 : 1;
    }
    if (cs.numfmt) {
      baseStyle.n = { pattern: cs.numfmt };
    }
    existingCell.s = baseStyle;
  }

  if (rule.linkUrl) {
    const resolvedLink = resolveSheetDrillLink(
      {
        id: rule.id,
        rangeOrCell: '',
        linkType: 'url',
        url: rule.linkUrl,
        params: rule.linkParameters ?? [],
      },
      rowContext ?? {},
      rawCellVal
    );
    const href = resolvedLink.url ?? rule.linkUrl;
    nextCustom.yudaoHyperlink = href;
    nextCustom.hyperlink = {
      url: href,
      params: resolvedLink.resolvedParams,
    };
    const prevMeta = getCellYudaoMeta(existingCell) ?? {};
    nextCustom.yudaoMeta = {
      ...prevMeta,
      drillDown: {
        mode: 'url',
        target: href,
      },
    };
  }

  if (Object.keys(nextCustom).length > 0) {
    existingCell.custom = nextCustom;
  }
  sheet.cellData[row][col] = existingCell;

  if (typeof rule.rowHeight === 'number') {
    sheet.rowData = sheet.rowData ?? {};
    if (rule.rowHeight <= 0) {
      sheet.rowData[row] = { ...(sheet.rowData[row] ?? {}), hd: 1, h: 0 };
    } else {
      sheet.rowData[row] = { ...(sheet.rowData[row] ?? {}), h: rule.rowHeight, hd: 0 };
    }
  }

  if (typeof rule.colWidth === 'number') {
    sheet.columnData = sheet.columnData ?? {};
    if (rule.colWidth <= 0) {
      sheet.columnData[col] = { ...(sheet.columnData[col] ?? {}), hd: 1, w: 0 };
    } else {
      sheet.columnData[col] = { ...(sheet.columnData[col] ?? {}), w: rule.colWidth, hd: 0 };
    }
  }

  if (rule.paging && triggerPageBreak) {
    sheet.rowData = sheet.rowData ?? {};
    const prevRowMeta = (sheet.rowData[row] ?? {}) as Record<string, unknown>;
    if (rule.paging.position === 'before') {
      sheet.rowData[row] = {
        ...prevRowMeta,
        yudaoPageBreakBefore: true,
        yudaoPageBreak: 'before',
      } as any;
    } else {
      sheet.rowData[row] = {
        ...prevRowMeta,
        yudaoPageBreakAfter: true,
        yudaoPageBreak: 'after',
      } as any;
    }
  }
}

/**
 * Evaluates and applies worksheet-level and cell-level `ISheetConditionPropertyRule` rules:
 * - `newValue` text remapping (preserving `_yudaoRawValue`)
 * - `rowHeight === 0` row hiding (`hd = 1`) / custom row height & `colWidth === 0` column hiding
 * - `cellStyle` (`cl`, `bg`, `fs`, `bl`, `it`, `ht`, `n.pattern`)
 * - `linkUrl` + `linkParameters` parameterized hyperlink attachment
 * - `paging` (`before` / `after` + optional `lineCount`) forced page-break markers
 */
export function applyConditionPropertiesToWorksheet(
  sheet: Partial<IWorksheetData>,
  rules: ISheetConditionPropertyRule[] = [],
  options?: IApplyConditionPropertiesOptions
): Partial<IWorksheetData> {
  const cells = sheet.cellData ?? {};
  let maxR = -1;
  let maxC = -1;
  for (const rk of Object.keys(cells).map(Number)) {
    if (Number.isNaN(rk)) continue;
    if (rk > maxR) maxR = rk;
    for (const ck of Object.keys(cells[rk] ?? {}).map(Number)) {
      if (!Number.isNaN(ck) && ck > maxC) maxC = ck;
    }
  }
  if (maxR < 0 && rules.length === 0) return sheet;

  const buildRowContext = (r: number): Record<string, unknown> => {
    const explicit = options?.rowContextsByRow?.get(r);
    const merged: Record<string, unknown> = {
      ...(options?.dataset ?? {}),
      ...(explicit ?? {}),
    };
    const rObj = cells[r];
    if (rObj && sheet.columnData) {
      for (const [ck, cMeta] of Object.entries(sheet.columnData as Record<number, any>)) {
        const cNum = Number(ck);
        const fk = cMeta?.yudaoFieldKey;
        if (typeof fk === 'string' && fk && rObj[cNum]?.v !== undefined) {
          merged[fk] = rObj[cNum]!.v;
          const shortKey = fk.split('.').pop();
          if (shortKey && !(shortKey in merged)) {
            merged[shortKey] = rObj[cNum]!.v;
          }
        }
      }
    }
    return merged;
  };

  // 1. Apply cell-level `yudaoMeta.conditionProperties`
  const cellRuleRowMatchCounts = new Map<string, number>();
  for (let r = 0; r <= maxR; r++) {
    const rObj = cells[r];
    if (!rObj) continue;
    for (const ck of Object.keys(rObj).map(Number).sort((a, b) => a - b)) {
      const cell = rObj[ck];
      const cellRules = getCellYudaoMeta(cell)?.conditionProperties;
      if (!Array.isArray(cellRules) || cellRules.length === 0) continue;
      const rowCtx = buildRowContext(r);
      for (const rule of cellRules) {
        const customObj = (cell?.custom ?? {}) as Record<string, unknown>;
        const rawVal = customObj._yudaoRawValue !== undefined ? customObj._yudaoRawValue : cell?.v;
        if (evaluateConditionItems(rule.conditions, rawVal, r, sheet, rowCtx)) {
          const countKey = `${rule.id}_${ck}`;
          const nextCount = (cellRuleRowMatchCounts.get(countKey) ?? 0) + 1;
          cellRuleRowMatchCounts.set(countKey, nextCount);
          const triggerBreak =
            !rule.paging?.lineCount || rule.paging.lineCount <= 0
              ? true
              : nextCount % rule.paging.lineCount === 0;
          applySingleMatchedConditionRule({
            sheet,
            row: r,
            col: ck,
            rule,
            rawCellVal: rawVal,
            rowContext: rowCtx,
            stylesMap: options?.stylesMap,
            triggerPageBreak: triggerBreak,
          });
        }
      }
    }
  }

  // 2. Apply worksheet-level `rules`
  for (const rule of rules) {
    const rng = parseConditionScopeRange(rule.scopeRange, maxR, maxC);
    let matchedRowCounter = 0;
    for (let r = rng.startRow; r <= rng.endRow; r++) {
      const rowCtx = buildRowContext(r);
      let rowMatchedAtLeastOnce = false;
      const matchedColsInRow: Array<{ col: number; rawVal: unknown }> = [];
      for (let c = rng.startColumn; c <= rng.endColumn; c++) {
        const cell = sheet.cellData?.[r]?.[c];
        if (!cell && !rule.scopeRange) continue;
        const customObj = (cell?.custom ?? {}) as Record<string, unknown>;
        const rawVal = customObj._yudaoRawValue !== undefined ? customObj._yudaoRawValue : cell?.v;
        if (evaluateConditionItems(rule.conditions, rawVal, r, sheet, rowCtx)) {
          rowMatchedAtLeastOnce = true;
          matchedColsInRow.push({ col: c, rawVal });
        }
      }
      if (!rowMatchedAtLeastOnce) continue;
      matchedRowCounter++;
      const triggerBreak =
        !rule.paging?.lineCount || rule.paging.lineCount <= 0
          ? true
          : matchedRowCounter % rule.paging.lineCount === 0;
      matchedColsInRow.forEach(({ col, rawVal }, idx) => {
        applySingleMatchedConditionRule({
          sheet,
          row: r,
          col,
          rule,
          rawCellVal: rawVal,
          rowContext: rowCtx,
          stylesMap: options?.stylesMap,
          triggerPageBreak: idx === 0 && triggerBreak,
        });
      });
    }
  }

  return sheet;
}

export interface IRegroupDatasetByBucketsOptions {
  field: string;
  buckets: ISheetCustomGroupBucket[];
  /** Output field name storing the resolved bucket label (defaults to `field`) */
  targetField?: string;
  /** Fallback bucket label for unmatched records (defaults to `'其他'`) */
  fallbackLabel?: string;
}

function matchesSingleBucket(
  rawVal: unknown,
  bucket: ISheetCustomGroupBucket,
  allBuckets: ISheetCustomGroupBucket[],
  rowObj: Record<string, unknown>
): boolean {
  if (bucket.isDefault) return false;

  if (Array.isArray(bucket.conditions) && bucket.conditions.length > 0) {
    let acc = false;
    bucket.conditions.forEach((c, idx) => {
      const leftV =
        c.left === 'field' && c.expr ? resolvePathInContext(rowObj, c.expr) : rawVal;
      const ok = matchesConditionOperator(leftV, c.op, c.right);
      if (idx === 0) acc = ok;
      else {
        const joinOp = c.join ?? bucket.conditions![idx - 1]?.join ?? 'and';
        acc = joinOp === 'or' ? acc || ok : acc && ok;
      }
    });
    return acc;
  }

  if (Array.isArray(bucket.values) && bucket.values.length > 0) {
    return bucket.values.some((v) => matchesConditionOperator(rawVal, 'eq', v));
  }

  if (bucket.op) {
    return matchesConditionOperator(rawVal, bucket.op, bucket.value);
  }

  if (bucket.min !== undefined || bucket.max !== undefined) {
    const n = Number(rawVal);
    if (rawVal === undefined || rawVal === null || String(rawVal).trim() === '' || !Number.isFinite(n)) {
      return false;
    }
    if (bucket.min !== undefined) {
      const minInc = bucket.minInclusive ?? true;
      if (minInc ? n < bucket.min : n <= bucket.min) return false;
    }
    if (bucket.max !== undefined) {
      // Auto-detect half-open `[min, max)` when another bucket starts at `min === bucket.max`
      const anotherStartsAtMax = allBuckets.some((b) => b !== bucket && b.min === bucket.max);
      const maxInc = bucket.maxInclusive ?? !anotherStartsAtMax;
      if (maxInc ? n > bucket.max : n >= bucket.max) return false;
    }
    return true;
  }

  return false;
}

/**
 * Buckets dataset records into ordered custom categories (e.g. `< 1000` -> `'小额'`,
 * `1000..10000` -> `'中额'`, `>= 10000` -> `'大额'`) and returns rows ordered by bucket sequence.
 */
export function regroupDatasetByBuckets<T extends Record<string, unknown>>(
  rows: T[],
  field: string,
  buckets: ISheetCustomGroupBucket[],
  options?: { targetField?: string; fallbackLabel?: string }
): Array<T & Record<string, unknown>>;
export function regroupDatasetByBuckets<T extends Record<string, unknown>>(
  rows: T[],
  options: IRegroupDatasetByBucketsOptions
): Array<T & Record<string, unknown>>;
export function regroupDatasetByBuckets<T extends Record<string, unknown>>(
  rows: T[],
  fieldOrOptions: string | IRegroupDatasetByBucketsOptions,
  bucketsArg?: ISheetCustomGroupBucket[],
  extraOptions?: { targetField?: string; fallbackLabel?: string }
): Array<T & Record<string, unknown>> {
  if (!Array.isArray(rows) || rows.length === 0) return [];
  const cfg: IRegroupDatasetByBucketsOptions =
    typeof fieldOrOptions === 'string'
      ? {
          field: fieldOrOptions,
          buckets: bucketsArg ?? [],
          targetField: extraOptions?.targetField,
          fallbackLabel: extraOptions?.fallbackLabel,
        }
      : fieldOrOptions;

  const { field, buckets } = cfg;
  if (!field || !Array.isArray(buckets) || buckets.length === 0) {
    return rows.map((r) => ({ ...r }));
  }

  const targetField = cfg.targetField || field;
  const explicitDefaultBucket = buckets.find((b) => b.isDefault);
  const fallbackLabel = explicitDefaultBucket?.label ?? cfg.fallbackLabel ?? '其他';

  const groupedByBucket = new Map<string, Array<T & Record<string, unknown>>>();
  const bucketOrder: string[] = [];
  for (const b of buckets) {
    if (!groupedByBucket.has(b.label)) {
      groupedByBucket.set(b.label, []);
      bucketOrder.push(b.label);
    }
  }
  if (!groupedByBucket.has(fallbackLabel)) {
    groupedByBucket.set(fallbackLabel, []);
    bucketOrder.push(fallbackLabel);
  }

  for (const row of rows) {
    const rawVal = resolvePathInContext(row, field);
    let matchedLabel = fallbackLabel;
    for (const b of buckets) {
      if (matchesSingleBucket(rawVal, b, buckets, row)) {
        matchedLabel = b.label;
        break;
      }
    }
    const cloned: T & Record<string, unknown> = {
      ...row,
      ...(targetField === field ? { [`_raw_${field}`]: rawVal } : {}),
      [targetField]: matchedLabel,
    };
    groupedByBucket.get(matchedLabel)!.push(cloned);
  }

  const out: Array<T & Record<string, unknown>> = [];
  for (const label of bucketOrder) {
    const items = groupedByBucket.get(label);
    if (items && items.length > 0) {
      out.push(...items);
    }
  }
  return out;
}

export interface IPrintHeaderFooterSlotsInput {
  left?: string | null;
  center?: string | null;
  right?: string | null;
  combined?: string | null;
}

export interface IPrintHeaderFooterMacroContext {
  pageNumber?: number;
  totalPages?: number;
  date?: Date | string;
  workbookName?: string;
  sheetName?: string;
}

export interface IResolvedPrintHeaderFooterSlots {
  left: string;
  center: string;
  right: string;
  hasContent: boolean;
  hasAny: boolean;
}

const AMP_SENTINEL = '\x00YUDAO_AMP\x00';

/**
 * Splits an OOXML header/footer format string containing `&L` / `&C` / `&R` section markers
 * into `{ left, center, right }` while preserving `&&` escaped ampersands and macro tokens (`&P`, `&N`, etc.).
 */
export function parseOoxmlHeaderFooterSlots(raw: string): {
  left: string;
  center: string;
  right: string;
} {
  if (!raw) return { left: '', center: '', right: '' };
  const masked = raw.replace(/&&/g, AMP_SENTINEL);
  if (!/&[LCRlcr]/.test(masked)) {
    return {
      left: '',
      center: masked.replaceAll(AMP_SENTINEL, '&&'),
      right: '',
    };
  }

  const out = { left: '', center: '', right: '' };
  let activeSlot: 'left' | 'center' | 'right' = 'center';
  let cursor = 0;
  const re = /&([LCRlcr])/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(masked)) !== null) {
    const chunk = masked.slice(cursor, m.index);
    if (chunk) out[activeSlot] += chunk;
    const code = m[1].toUpperCase();
    activeSlot = code === 'L' ? 'left' : code === 'R' ? 'right' : 'center';
    cursor = m.index + m[0].length;
  }
  if (cursor < masked.length) {
    out[activeSlot] += masked.slice(cursor);
  }
  return {
    left: out.left.replaceAll(AMP_SENTINEL, '&&'),
    center: out.center.replaceAll(AMP_SENTINEL, '&&'),
    right: out.right.replaceAll(AMP_SENTINEL, '&&'),
  };
}

/**
 * Serializes 3-slot `{ left, center, right }` into an ECMA-376 `<oddHeader>` / `<oddFooter>` string,
 * normalizing `#[PAGE]` -> `&P` and `#[PAGES]` -> `&N`.
 */
export function buildOoxmlHeaderFooterString(slots: {
  left?: string | null;
  center?: string | null;
  right?: string | null;
}): string {
  const normSlot = (s?: string | null): string => {
    if (!s) return '';
    return s
      .replace(/#\[PAGE\]/gi, '&P')
      .replace(/#\[PAGES\]/gi, '&N');
  };
  const l = normSlot(slots.left);
  const c = normSlot(slots.center);
  const r = normSlot(slots.right);
  if (!l && !c && !r) return '';
  return `${l ? `&L${l}` : ''}${c ? `&C${c}` : ''}${r ? `&R${r}` : ''}`;
}

function formatMacroDateParts(rawDate?: Date | string): { dateStr: string; timeStr: string } {
  if (typeof rawDate === 'string' && rawDate.trim() !== '') {
    const trimmed = rawDate.trim();
    const parts = trimmed.split(/[T\s]+/);
    if (parts.length >= 2) {
      return { dateStr: parts[0], timeStr: parts[1].replace(/\.\d+Z?$/, '') };
    }
    const parsed = new Date(trimmed);
    if (!Number.isNaN(parsed.getTime())) {
      return formatMacroDateParts(parsed);
    }
    return { dateStr: trimmed, timeStr: '00:00:00' };
  }
  const d = rawDate instanceof Date && !Number.isNaN(rawDate.getTime()) ? rawDate : new Date();
  const pad2 = (n: number) => String(n).padStart(2, '0');
  const dateStr = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  const timeStr = `${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}`;
  return { dateStr, timeStr };
}

/**
 * Resolves 3-slot (`left` / `center` / `right`) print header/footer strings and expands
 * standard spreadsheet & report macros:
 * - `&P` / `#[PAGE]` -> current 1-based page number
 * - `&N` / `#[PAGES]` -> total page count
 * - `&D` -> current date (`YYYY-MM-DD`)
 * - `&T` -> current time (`HH:mm:ss`)
 * - `&F` -> workbook name
 * - `&A` -> worksheet tab name
 * - `&&` -> literal `&`
 * - `&L` / `&C` / `&R` -> left / center / right slot section markers
 */
export function formatPrintHeaderFooterSlots(
  input: string | IPrintHeaderFooterSlotsInput | undefined,
  context?: IPrintHeaderFooterMacroContext
): IResolvedPrintHeaderFooterSlots {
  if (!input) {
    return { left: '', center: '', right: '', hasContent: false, hasAny: false };
  }

  let rawLeft = '';
  let rawCenter = '';
  let rawRight = '';

  if (typeof input === 'string') {
    const split = parseOoxmlHeaderFooterSlots(input);
    rawLeft = split.left;
    rawCenter = split.center;
    rawRight = split.right;
  } else {
    if (input.combined) {
      const split = parseOoxmlHeaderFooterSlots(input.combined);
      rawLeft = split.left;
      rawCenter = split.center;
      rawRight = split.right;
    }
    if (input.left !== undefined) rawLeft = input.left ?? '';
    if (input.center !== undefined) rawCenter = input.center ?? '';
    if (input.right !== undefined) rawRight = input.right ?? '';

    // Also split if any individual slot (e.g. `center: headerTitle`) embedded `&L/&C/&R`
    for (const slotVal of [rawLeft, rawCenter, rawRight]) {
      const maskedCheck = slotVal.replace(/&&/g, AMP_SENTINEL);
      if (/&[LCRlcr]/.test(maskedCheck)) {
        const parsed = parseOoxmlHeaderFooterSlots(slotVal);
        if (slotVal === rawCenter && !input.left && !input.right) {
          rawLeft = parsed.left;
          rawCenter = parsed.center;
          rawRight = parsed.right;
        }
        break;
      }
    }
  }

  const pageStr = String(context?.pageNumber ?? 1);
  const totalStr = String(context?.totalPages ?? 1);
  const { dateStr, timeStr } = formatMacroDateParts(context?.date);
  const wbName = context?.workbookName ?? 'Workbook';
  const shName = context?.sheetName ?? 'Sheet1';

  const expandText = (src: string): string => {
    if (!src) return '';
    return src
      .replace(/&&/g, AMP_SENTINEL)
      .replace(/&"[^"]*"/g, '')
      .replace(/&[LCRlcr]/g, '')
      .replace(/#\[PAGES\]/gi, totalStr)
      .replace(/#\[PAGE\]/gi, pageStr)
      .replace(/&[Pp]/g, pageStr)
      .replace(/&[Nn]/g, totalStr)
      .replace(/&[Dd]/g, dateStr)
      .replace(/&[Tt]/g, timeStr)
      .replace(/&[Ff]/g, wbName)
      .replace(/&[Aa]/g, shName)
      .replaceAll(AMP_SENTINEL, '&');
  };

  const left = expandText(rawLeft);
  const center = expandText(rawCenter);
  const right = expandText(rawRight);
  const hasContent = Boolean(left || center || right);
  return {
    left,
    center,
    right,
    hasContent,
    hasAny: hasContent,
  };
}
