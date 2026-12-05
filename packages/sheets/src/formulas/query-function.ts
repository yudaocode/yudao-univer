import type { Nullable } from '@univerjs/core';
import {
  ArrayValueObject,
  BaseFunction,
  type BaseValueObject,
  BooleanValueObject,
  ErrorType,
  ErrorValueObject,
  NumberValueObject,
  StringValueObject,
} from '@univerjs/engine-formula';
import { letterToColIndex } from '../utils/sheet-dataset-engine';

type QueryAggType = 'SUM' | 'AVG' | 'COUNT' | 'MIN' | 'MAX';

interface IQueryColExpr {
  kind: 'col';
  colIndex: number;
  rawKey: string;
}

interface IQueryAggExpr {
  kind: 'agg';
  agg: QueryAggType;
  colIndex: number;
  rawKey: string;
}

type QuerySelectItem = { kind: 'star' } | IQueryColExpr | IQueryAggExpr;

type QueryLiteralValue = string | number | boolean | null;

type QueryWhereOperand =
  | { kind: 'col'; colIndex: number }
  | { kind: 'lit'; value: QueryLiteralValue };

type QueryWhereNode =
  | { kind: 'and'; left: QueryWhereNode; right: QueryWhereNode }
  | { kind: 'or'; left: QueryWhereNode; right: QueryWhereNode }
  | { kind: 'not'; child: QueryWhereNode }
  | { kind: 'nullCheck'; operand: QueryWhereOperand; isNot: boolean }
  | {
      kind: 'cmp';
      op: '=' | '!=' | '<' | '<=' | '>' | '>=' | 'CONTAINS' | 'STARTS_WITH' | 'ENDS_WITH';
      left: QueryWhereOperand;
      right: QueryWhereOperand;
    };

interface IParsedSheetQuery {
  select: QuerySelectItem[];
  where?: QueryWhereNode;
  groupBy: number[];
  pivot: number[];
  orderBy: Array<{ expr: IQueryColExpr | IQueryAggExpr; direction: 'ASC' | 'DESC' }>;
  limit?: number;
  offset?: number;
  labels: Map<string, string>;
}

interface IQueryToken {
  type: 'ident' | 'string' | 'number' | 'op' | 'comma' | 'lparen' | 'rparen' | 'star';
  value: string;
  upper: string;
}

function tokenizeQuery(input: string): IQueryToken[] {
  const tokens: IQueryToken[] = [];
  let i = 0;
  const n = input.length;

  while (i < n) {
    const ch = input[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'comma', value: ',', upper: ',' });
      i++;
      continue;
    }
    if (ch === '(') {
      tokens.push({ type: 'lparen', value: '(', upper: '(' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'rparen', value: ')', upper: ')' });
      i++;
      continue;
    }
    if (ch === '*') {
      tokens.push({ type: 'star', value: '*', upper: '*' });
      i++;
      continue;
    }
    if (ch === "'" || ch === '"') {
      const quote = ch;
      i++;
      let buf = '';
      while (i < n) {
        if (input[i] === '\\' && i + 1 < n) {
          buf += input[i + 1];
          i += 2;
          continue;
        }
        if (input[i] === quote) {
          if (i + 1 < n && input[i + 1] === quote) {
            buf += quote;
            i += 2;
            continue;
          }
          i++;
          break;
        }
        buf += input[i++];
      }
      tokens.push({ type: 'string', value: buf, upper: buf.toUpperCase() });
      continue;
    }
    if (ch === '`') {
      i++;
      let buf = '';
      while (i < n && input[i] !== '`') {
        buf += input[i++];
      }
      if (i < n && input[i] === '`') i++;
      tokens.push({ type: 'ident', value: buf, upper: buf.toUpperCase() });
      continue;
    }
    if (
      (ch === '-' && i + 1 < n && /\d/.test(input[i + 1])) ||
      /\d/.test(ch)
    ) {
      let numStr = ch;
      i++;
      while (i < n && /[\d.]/.test(input[i])) {
        numStr += input[i++];
      }
      tokens.push({ type: 'number', value: numStr, upper: numStr });
      continue;
    }
    const twoChar = input.slice(i, i + 2);
    if (twoChar === '<=' || twoChar === '>=' || twoChar === '!=' || twoChar === '<>' || twoChar === '==') {
      tokens.push({ type: 'op', value: twoChar, upper: twoChar });
      i += 2;
      continue;
    }
    if (ch === '=' || ch === '<' || ch === '>') {
      tokens.push({ type: 'op', value: ch, upper: ch });
      i++;
      continue;
    }
    if (/[A-Za-z_\u4e00-\u9fa5]/.test(ch)) {
      let id = ch;
      i++;
      while (i < n && /[A-Za-z0-9_\u4e00-\u9fa5]/.test(input[i])) {
        id += input[i++];
      }
      tokens.push({ type: 'ident', value: id, upper: id.toUpperCase() });
      continue;
    }
    i++;
  }

  return tokens;
}

const CLAUSE_STARTERS = new Set([
  'SELECT',
  'WHERE',
  'GROUP',
  'PIVOT',
  'ORDER',
  'LIMIT',
  'OFFSET',
  'LABEL',
]);

const AGG_NAMES = new Set<QueryAggType>(['SUM', 'AVG', 'COUNT', 'MIN', 'MAX']);

function resolveColIdentifier(rawIdent: string): number {
  const trimmed = rawIdent.trim();
  const colNumMatch = trimmed.match(/^col(\d+)$/i);
  if (colNumMatch) {
    const idx = Number(colNumMatch[1]) - 1;
    if (idx >= 0) return idx;
  }
  if (/^[A-Za-z]{1,3}$/.test(trimmed)) {
    return letterToColIndex(trimmed.toUpperCase());
  }
  throw new Error(`Invalid column identifier in QUERY: "${rawIdent}"`);
}

function makeColKey(colIndex: number): string {
  return `COL:${colIndex}`;
}

function makeAggKey(agg: QueryAggType, colIndex: number): string {
  return `AGG:${agg}:${colIndex}`;
}

function parseSheetQuery(queryText: string): IParsedSheetQuery {
  const tokens = tokenizeQuery(queryText);
  let pos = 0;

  const peek = (offset = 0): IQueryToken | undefined => tokens[pos + offset];
  const consume = (): IQueryToken => tokens[pos++];
  const matchIdent = (word: string): boolean => {
    const t = peek();
    if (t && t.type === 'ident' && t.upper === word) {
      pos++;
      return true;
    }
    return false;
  };

  const isAtClauseEnd = (): boolean => {
    const t = peek();
    if (!t) return true;
    if (t.type !== 'ident') return false;
    if (t.upper === 'GROUP' || t.upper === 'ORDER') {
      return peek(1)?.upper === 'BY';
    }
    return CLAUSE_STARTERS.has(t.upper);
  };

  const parseColOrAggExpr = (): IQueryColExpr | IQueryAggExpr => {
    const t = peek();
    if (!t || t.type !== 'ident') {
      throw new Error(`Expected column or aggregation in QUERY near "${t?.value ?? 'EOF'}"`);
    }
    if (AGG_NAMES.has(t.upper as QueryAggType) && peek(1)?.type === 'lparen') {
      const agg = consume().upper as QueryAggType;
      consume(); // (
      const argTok = consume();
      const colIndex =
        argTok?.type === 'star' ? 0 : resolveColIdentifier(argTok?.value ?? '');
      if (peek()?.type === 'rparen') consume();
      return {
        kind: 'agg',
        agg,
        colIndex,
        rawKey: makeAggKey(agg, colIndex),
      };
    }
    const idTok = consume();
    const colIndex = resolveColIdentifier(idTok.value);
    return {
      kind: 'col',
      colIndex,
      rawKey: makeColKey(colIndex),
    };
  };

  // 1. SELECT (optional — defaults to `*`)
  const select: QuerySelectItem[] = [];
  if (matchIdent('SELECT')) {
    if (peek()?.type === 'star') {
      consume();
      select.push({ kind: 'star' });
    } else {
      while (!isAtClauseEnd()) {
        select.push(parseColOrAggExpr());
        if (peek()?.type === 'comma') {
          consume();
        } else {
          break;
        }
      }
    }
  } else {
    select.push({ kind: 'star' });
  }

  // 2. WHERE
  const parseWhereOperand = (): QueryWhereOperand => {
    const t = peek();
    if (!t) throw new Error('Unexpected end of WHERE clause in QUERY');
    if (t.type === 'string') {
      consume();
      return { kind: 'lit', value: t.value };
    }
    if (t.type === 'number') {
      consume();
      return { kind: 'lit', value: Number(t.value) };
    }
    if (t.type === 'ident') {
      if (t.upper === 'TRUE') {
        consume();
        return { kind: 'lit', value: true };
      }
      if (t.upper === 'FALSE') {
        consume();
        return { kind: 'lit', value: false };
      }
      if (t.upper === 'NULL') {
        consume();
        return { kind: 'lit', value: null };
      }
      consume();
      return { kind: 'col', colIndex: resolveColIdentifier(t.value) };
    }
    throw new Error(`Unexpected token "${t.value}" in WHERE clause`);
  };

  const parseWherePrimary = (): QueryWhereNode => {
    if (matchIdent('NOT')) {
      return { kind: 'not', child: parseWherePrimary() };
    }
    if (peek()?.type === 'lparen') {
      consume();
      const inner = parseWhereOr();
      if (peek()?.type === 'rparen') consume();
      return inner;
    }

    const left = parseWhereOperand();
    if (matchIdent('IS')) {
      const isNot = matchIdent('NOT');
      matchIdent('NULL');
      return { kind: 'nullCheck', operand: left, isNot };
    }
    if (matchIdent('CONTAINS')) {
      const right = parseWhereOperand();
      return { kind: 'cmp', op: 'CONTAINS', left, right };
    }
    if (matchIdent('STARTS')) {
      matchIdent('WITH');
      const right = parseWhereOperand();
      return { kind: 'cmp', op: 'STARTS_WITH', left, right };
    }
    if (matchIdent('ENDS')) {
      matchIdent('WITH');
      const right = parseWhereOperand();
      return { kind: 'cmp', op: 'ENDS_WITH', left, right };
    }

    const opTok = peek();
    if (opTok?.type === 'op') {
      consume();
      const normalizedOp =
        opTok.value === '=='
          ? '='
          : opTok.value === '<>'
            ? '!='
            : (opTok.value as '=' | '!=' | '<' | '<=' | '>' | '>=');
      const right = parseWhereOperand();
      return { kind: 'cmp', op: normalizedOp, left, right };
    }

    return { kind: 'nullCheck', operand: left, isNot: true };
  };

  const parseWhereAnd = (): QueryWhereNode => {
    let node = parseWherePrimary();
    while (!isAtClauseEnd() && matchIdent('AND')) {
      node = { kind: 'and', left: node, right: parseWherePrimary() };
    }
    return node;
  };

  const parseWhereOr = (): QueryWhereNode => {
    let node = parseWhereAnd();
    while (!isAtClauseEnd() && matchIdent('OR')) {
      node = { kind: 'or', left: node, right: parseWhereAnd() };
    }
    return node;
  };

  let where: QueryWhereNode | undefined;
  if (matchIdent('WHERE')) {
    where = parseWhereOr();
  }

  // Remaining clauses (`GROUP BY`, `PIVOT`, `ORDER BY`, `LIMIT`, `OFFSET`, `LABEL`)
  const groupBy: number[] = [];
  const pivot: number[] = [];
  const orderBy: Array<{ expr: IQueryColExpr | IQueryAggExpr; direction: 'ASC' | 'DESC' }> = [];
  let limit: number | undefined;
  let offset: number | undefined;
  const labels = new Map<string, string>();

  while (pos < tokens.length) {
    if (peek()?.upper === 'GROUP' && peek(1)?.upper === 'BY') {
      pos += 2;
      while (!isAtClauseEnd()) {
        const tok = consume();
        groupBy.push(resolveColIdentifier(tok.value));
        if (peek()?.type === 'comma') consume();
        else break;
      }
      continue;
    }

    if (matchIdent('PIVOT')) {
      while (!isAtClauseEnd()) {
        const tok = consume();
        pivot.push(resolveColIdentifier(tok.value));
        if (peek()?.type === 'comma') consume();
        else break;
      }
      continue;
    }

    if (peek()?.upper === 'ORDER' && peek(1)?.upper === 'BY') {
      pos += 2;
      while (!isAtClauseEnd()) {
        const expr = parseColOrAggExpr();
        let direction: 'ASC' | 'DESC' = 'ASC';
        if (matchIdent('DESC')) direction = 'DESC';
        else matchIdent('ASC');
        orderBy.push({ expr, direction });
        if (peek()?.type === 'comma') consume();
        else break;
      }
      continue;
    }

    if (matchIdent('LIMIT')) {
      const numTok = consume();
      const val = Number(numTok?.value);
      if (Number.isFinite(val) && val >= 0) limit = Math.floor(val);
      continue;
    }

    if (matchIdent('OFFSET')) {
      const numTok = consume();
      const val = Number(numTok?.value);
      if (Number.isFinite(val) && val >= 0) offset = Math.floor(val);
      continue;
    }

    if (matchIdent('LABEL')) {
      while (!isAtClauseEnd()) {
        const expr = parseColOrAggExpr();
        const lblTok = consume();
        labels.set(expr.rawKey, lblTok ? String(lblTok.value) : '');
        if (peek()?.type === 'comma') consume();
        else break;
      }
      continue;
    }

    // Advance past unrecognized trailing token to prevent infinite loop
    pos++;
  }

  return { select, where, groupBy, pivot, orderBy, limit, offset, labels };
}

function isBlankValue(v: unknown): boolean {
  return v === null || v === undefined || v === '';
}

function toNumericOrNull(v: unknown): number | null {
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v === 'string') {
    const trimmed = v.trim();
    if (trimmed === '') return null;
    const n = Number(trimmed);
    return Number.isFinite(n) ? n : null;
  }
  return null;
}

function compareValues(a: unknown, b: unknown): number {
  const aBlank = isBlankValue(a);
  const bBlank = isBlankValue(b);
  if (aBlank && bBlank) return 0;
  if (aBlank) return -1;
  if (bBlank) return 1;

  const na = toNumericOrNull(a);
  const nb = toNumericOrNull(b);
  if (na !== null && nb !== null) {
    return na === nb ? 0 : na < nb ? -1 : 1;
  }
  if (typeof a === 'boolean' && typeof b === 'boolean') {
    return a === b ? 0 : a ? 1 : -1;
  }
  return String(a).localeCompare(String(b));
}

function evaluateWhere(node: QueryWhereNode | undefined, row: unknown[]): boolean {
  if (!node) return true;
  const resolveOp = (op: QueryWhereOperand): unknown =>
    op.kind === 'col' ? row[op.colIndex] : op.value;

  switch (node.kind) {
    case 'and':
      return evaluateWhere(node.left, row) && evaluateWhere(node.right, row);
    case 'or':
      return evaluateWhere(node.left, row) || evaluateWhere(node.right, row);
    case 'not':
      return !evaluateWhere(node.child, row);
    case 'nullCheck': {
      const val = resolveOp(node.operand);
      const isNull = isBlankValue(val);
      return node.isNot ? !isNull : isNull;
    }
    case 'cmp': {
      const lv = resolveOp(node.left);
      const rv = resolveOp(node.right);
      if (node.op === 'CONTAINS') {
        if (isBlankValue(lv)) return false;
        return String(lv).includes(String(rv ?? ''));
      }
      if (node.op === 'STARTS_WITH') {
        if (isBlankValue(lv)) return false;
        return String(lv).startsWith(String(rv ?? ''));
      }
      if (node.op === 'ENDS_WITH') {
        if (isBlankValue(lv)) return false;
        return String(lv).endsWith(String(rv ?? ''));
      }
      if (node.op === '=') {
        if (isBlankValue(lv) && isBlankValue(rv)) return true;
        if (isBlankValue(lv) || isBlankValue(rv)) return false;
        return compareValues(lv, rv) === 0;
      }
      if (node.op === '!=') {
        if (isBlankValue(lv) && isBlankValue(rv)) return false;
        if (isBlankValue(lv) || isBlankValue(rv)) return true;
        return compareValues(lv, rv) !== 0;
      }
      if (isBlankValue(lv) || isBlankValue(rv)) return false;
      const cmp = compareValues(lv, rv);
      if (node.op === '<') return cmp < 0;
      if (node.op === '<=') return cmp <= 0;
      if (node.op === '>') return cmp > 0;
      if (node.op === '>=') return cmp >= 0;
      return false;
    }
  }
}

function computeAggregate(agg: QueryAggType, rows: unknown[][], colIndex: number): unknown {
  if (agg === 'COUNT') {
    let cnt = 0;
    for (const r of rows) {
      if (!isBlankValue(r[colIndex])) cnt++;
    }
    return cnt;
  }

  const nums: number[] = [];
  const allNonBlank: unknown[] = [];
  for (const r of rows) {
    const v = r[colIndex];
    if (isBlankValue(v)) continue;
    allNonBlank.push(v);
    const n = toNumericOrNull(v);
    if (n !== null) nums.push(n);
  }

  if (agg === 'SUM') {
    const sum = nums.reduce((a, b) => a + b, 0);
    return Math.round(sum * 1e10) / 1e10;
  }
  if (agg === 'AVG') {
    if (nums.length === 0) return 0;
    const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
    return Math.round(avg * 1e10) / 1e10;
  }
  if (agg === 'MIN') {
    if (nums.length > 0) return Math.min(...nums);
    if (allNonBlank.length > 0) {
      return [...allNonBlank].sort(compareValues)[0];
    }
    return null;
  }
  if (agg === 'MAX') {
    if (nums.length > 0) return Math.max(...nums);
    if (allNonBlank.length > 0) {
      return [...allNonBlank].sort(compareValues)[allNonBlank.length - 1];
    }
    return null;
  }
  return null;
}

function inferHeaderRowCount(data2d: unknown[][], explicitHeaders?: number): number {
  if (typeof explicitHeaders === 'number' && Number.isFinite(explicitHeaders) && explicitHeaders >= 0) {
    return Math.min(data2d.length, Math.floor(explicitHeaders));
  }
  if (data2d.length < 2) return 0;
  const firstRow = data2d[0] ?? [];
  const secondRow = data2d[1] ?? [];
  const firstAllStrings =
    firstRow.some((v) => !isBlankValue(v)) &&
    firstRow.every((v) => isBlankValue(v) || (typeof v === 'string' && toNumericOrNull(v) === null));
  const secondHasTypedData = secondRow.some(
    (v) => typeof v === 'number' || typeof v === 'boolean' || toNumericOrNull(v) !== null
  );
  return firstAllStrings && secondHasTypedData ? 1 : 0;
}

/**
 * Executes a SQL-like spreadsheet `QUERY(data2d, queryText, [headers])` against a 2D array.
 * Supports `SELECT`, `SUM/AVG/COUNT/MIN/MAX`, `WHERE` (`=`, `!=`, `<>`, `<`, `<=`, `>`, `>=`,
 * `CONTAINS`, `STARTS WITH`, `ENDS WITH`, `IS NULL`, `IS NOT NULL`, `AND`, `OR`, `NOT`),
 * `GROUP BY`, `PIVOT`, `ORDER BY [ASC|DESC]`, `LIMIT`, `OFFSET`, and `LABEL`,
 * using either column letters (`A, B, C...`) or 1-based `Col1, Col2...`.
 */
export function executeSheetQuery(
  data2d: unknown[][],
  queryText = 'SELECT *',
  headers?: number
): unknown[][] {
  if (!Array.isArray(data2d) || data2d.length === 0) return [];
  const colCount = Math.max(0, ...data2d.map((r) => (Array.isArray(r) ? r.length : 0)));
  if (colCount === 0) return [];

  const normalizedRows: unknown[][] = data2d.map((r) =>
    Array.from({ length: colCount }, (_, c) => (Array.isArray(r) ? (r[c] ?? null) : null))
  );

  const headerRowCount = inferHeaderRowCount(normalizedRows, headers);
  const headerSlice = normalizedRows.slice(0, headerRowCount);
  const bodySlice = normalizedRows.slice(headerRowCount);

  const baseHeaders: string[] = Array.from({ length: colCount }, (_, c) => {
    if (headerRowCount === 0) return '';
    return headerSlice
      .map((hr) => (isBlankValue(hr[c]) ? '' : String(hr[c]).trim()))
      .filter(Boolean)
      .join(' ');
  });

  const trimmedQuery = String(queryText ?? '').trim();
  const ast = trimmedQuery ? parseSheetQuery(trimmedQuery) : parseSheetQuery('SELECT *');

  // Expand `SELECT *`
  const expandedSelect: Array<IQueryColExpr | IQueryAggExpr> = [];
  for (const item of ast.select) {
    if (item.kind === 'star') {
      for (let c = 0; c < colCount; c++) {
        expandedSelect.push({ kind: 'col', colIndex: c, rawKey: makeColKey(c) });
      }
    } else {
      expandedSelect.push(item);
    }
  }

  const filteredRows = bodySlice.filter((row) => evaluateWhere(ast.where, row));

  const hasAggInSelect = expandedSelect.some((s) => s.kind === 'agg');
  const isGroupedMode = hasAggInSelect || ast.groupBy.length > 0 || ast.pivot.length > 0;

  const defaultHeaderForExpr = (expr: IQueryColExpr | IQueryAggExpr): string => {
    if (ast.labels.has(expr.rawKey)) {
      return ast.labels.get(expr.rawKey)!;
    }
    if (expr.kind === 'col') {
      return baseHeaders[expr.colIndex] ?? '';
    }
    const aggPrefix = expr.agg.toLowerCase();
    const baseName = baseHeaders[expr.colIndex];
    return baseName ? `${aggPrefix} ${baseName}` : `${aggPrefix}`;
  };

  if (!isGroupedMode) {
    const sortedRows = [...filteredRows];
    if (ast.orderBy.length > 0) {
      sortedRows.sort((ra, rb) => {
        for (const ob of ast.orderBy) {
          const cIdx = ob.expr.colIndex;
          const cmp = compareValues(ra[cIdx], rb[cIdx]);
          if (cmp !== 0) return ob.direction === 'DESC' ? -cmp : cmp;
        }
        return 0;
      });
    }

    const startIdx = ast.offset ?? 0;
    const endIdx = ast.limit !== undefined ? startIdx + ast.limit : undefined;
    const pagedRows = sortedRows.slice(startIdx, endIdx);

    const projectedBody = pagedRows.map((row) =>
      expandedSelect.map((sel) => row[sel.colIndex] ?? null)
    );

    const emitHeader = headerRowCount > 0 || ast.labels.size > 0;
    if (!emitHeader) return projectedBody;

    const headerOut = expandedSelect.map((sel) => defaultHeaderForExpr(sel));
    return [headerOut, ...projectedBody];
  }

  // Grouped / Aggregated / Pivoted execution
  interface IGroupBucket {
    key: string;
    repRow: unknown[];
    rows: unknown[][];
  }

  const groupMap = new Map<string, IGroupBucket>();
  if (filteredRows.length === 0 && ast.groupBy.length === 0 && ast.pivot.length === 0) {
    // Un-grouped grand aggregate over 0 rows still yields 1 summary row (e.g. COUNT = 0, SUM = 0)
    groupMap.set('__ALL__', {
      key: '__ALL__',
      repRow: new Array<unknown>(colCount).fill(null),
      rows: [],
    });
  } else {
    for (const row of filteredRows) {
      const gKey =
        ast.groupBy.length > 0
          ? ast.groupBy.map((c) => `${typeof row[c]}:${String(row[c] ?? '')}`).join('||')
          : '__ALL__';
      let bucket = groupMap.get(gKey);
      if (!bucket) {
        bucket = { key: gKey, repRow: row, rows: [] };
        groupMap.set(gKey, bucket);
      }
      bucket.rows.push(row);
    }
  }

  const groups = Array.from(groupMap.values());

  // Evaluate ORDER BY keys per group before LIMIT / OFFSET
  const evalExprOnGroup = (
    bucket: IGroupBucket,
    expr: IQueryColExpr | IQueryAggExpr
  ): unknown => {
    if (expr.kind === 'col') {
      return bucket.repRow[expr.colIndex] ?? null;
    }
    return computeAggregate(expr.agg, bucket.rows, expr.colIndex);
  };

  if (ast.orderBy.length > 0) {
    groups.sort((ga, gb) => {
      for (const ob of ast.orderBy) {
        const va = evalExprOnGroup(ga, ob.expr);
        const vb = evalExprOnGroup(gb, ob.expr);
        const cmp = compareValues(va, vb);
        if (cmp !== 0) return ob.direction === 'DESC' ? -cmp : cmp;
      }
      return 0;
    });
  }

  const startIdx = ast.offset ?? 0;
  const endIdx = ast.limit !== undefined ? startIdx + ast.limit : undefined;
  const pagedGroups = groups.slice(startIdx, endIdx);

  if (ast.pivot.length > 0) {
    // Distinct sorted pivot keys across filtered rows
    const pivotKeyMap = new Map<string, unknown[]>();
    for (const row of filteredRows) {
      const pVals = ast.pivot.map((c) => row[c] ?? null);
      const pKey = pVals.map((v) => String(v ?? '')).join(' / ');
      if (!pivotKeyMap.has(pKey)) {
        pivotKeyMap.set(pKey, pVals);
      }
    }
    const sortedPivotEntries = Array.from(pivotKeyMap.entries()).sort((a, b) => {
      for (let i = 0; i < a[1].length; i++) {
        const c = compareValues(a[1][i], b[1][i]);
        if (c !== 0) return c;
      }
      return 0;
    });

    const dimSelects = expandedSelect.filter((s): s is IQueryColExpr => s.kind === 'col');
    const aggSelects = expandedSelect.filter((s): s is IQueryAggExpr => s.kind === 'agg');

    const headerOut: string[] = [
      ...dimSelects.map((d) => defaultHeaderForExpr(d)),
      ...sortedPivotEntries.flatMap(([pLabel]) =>
        aggSelects.map((ag) => {
          const customLbl = ast.labels.get(ag.rawKey);
          if (aggSelects.length === 1 && !customLbl) return pLabel;
          return `${pLabel} ${customLbl ?? defaultHeaderForExpr(ag)}`.trim();
        })
      ),
    ];

    const outBody = pagedGroups.map((bucket) => {
      const dimVals = dimSelects.map((d) => bucket.repRow[d.colIndex] ?? null);
      const pivVals = sortedPivotEntries.flatMap(([pKey]) => {
        const matchingRows = bucket.rows.filter((r) => {
          const rk = ast.pivot.map((c) => String(r[c] ?? '')).join(' / ');
          return rk === pKey;
        });
        return aggSelects.map((ag) =>
          matchingRows.length > 0 ? computeAggregate(ag.agg, matchingRows, ag.colIndex) : 0
        );
      });
      return [...dimVals, ...pivVals];
    });

    return [headerOut, ...outBody];
  }

  const outBody = pagedGroups.map((bucket) =>
    expandedSelect.map((sel) => evalExprOnGroup(bucket, sel))
  );

  const shouldEmitHeader =
    headerRowCount > 0 ||
    ast.labels.size > 0 ||
    expandedSelect.some((s) => s.kind === 'agg');
  if (!shouldEmitHeader) {
    return outBody;
  }

  const headerOut = expandedSelect.map((sel) => defaultHeaderForExpr(sel));
  return [headerOut, ...outBody];
}

function unwrapScalarVariant(variant?: BaseValueObject): BaseValueObject | undefined {
  if (!variant) return undefined;
  return variant.isArray?.() ? (variant as ArrayValueObject).getFirstCell?.() : variant;
}

function extractVariant2D(variant?: BaseValueObject): unknown[][] {
  if (!variant) return [];
  if (variant.isArray?.()) {
    const arrObj = variant as ArrayValueObject;
    const rawGrid = arrObj.getArrayValue?.();
    if (Array.isArray(rawGrid)) {
      return rawGrid.map((row) =>
        (row ?? []).map((cell: Nullable<BaseValueObject>) =>
          !cell || cell.isNull?.() ? null : cell.getValue?.()
        )
      );
    }
  }
  return [[variant.isNull?.() ? null : variant.getValue?.()]];
}

function toPrimitiveCell(v: unknown): number | string | boolean | null {
  if (v === null || v === undefined) return null;
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  if (typeof v === 'boolean') return v;
  return String(v);
}

/**
 * Univer `@univerjs/engine-formula` custom function `=QUERY(range, queryText, [headers])`.
 * Returns a 2D `ArrayValueObject` dynamic spill matrix (or scalar value when 1×1).
 */
export class QueryFormulaFunction extends BaseFunction {
  override minParams = 1;
  override maxParams = 3;

  override calculate(
    rangeVariant: BaseValueObject,
    queryVariant?: BaseValueObject,
    headersVariant?: BaseValueObject
  ): BaseValueObject {
    try {
      if (rangeVariant?.isError?.()) return rangeVariant;
      const data2d = extractVariant2D(rangeVariant);
      const queryText = queryVariant
        ? String(unwrapScalarVariant(queryVariant)?.getValue?.() ?? 'SELECT *')
        : 'SELECT *';
      let headersArg: number | undefined;
      if (headersVariant !== undefined) {
        const rawH = Number(unwrapScalarVariant(headersVariant)?.getValue?.());
        if (Number.isFinite(rawH) && rawH >= 0) {
          headersArg = rawH;
        }
      }

      const res = executeSheetQuery(data2d, queryText, headersArg);
      if (res.length === 0 || (res[0]?.length ?? 0) === 0) {
        return StringValueObject.create('');
      }
      if (res.length === 1 && res[0].length === 1) {
        const single = toPrimitiveCell(res[0][0]);
        if (typeof single === 'number') return NumberValueObject.create(single);
        if (typeof single === 'boolean') return BooleanValueObject.create(single);
        return StringValueObject.create(single ?? '');
      }
      const normalizedGrid: Array<Array<number | string | boolean | null>> = res.map((row) =>
        row.map(toPrimitiveCell)
      );
      return ArrayValueObject.createByArray(normalizedGrid);
    } catch {
      return ErrorValueObject.create(ErrorType.VALUE);
    }
  }
}
