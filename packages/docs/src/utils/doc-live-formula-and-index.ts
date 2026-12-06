import {
  CustomRangeType,
  DataStreamTreeTokenType,
  generateRandomId,
  type IDocumentBody,
  type IDocumentData,
  Tools,
} from '@univerjs/core';
import type {
  DocExternalSheetData,
  DocExternalUnitsMap,
  DocInlineFormulaFormat,
  IDocFormulaExternalContext,
  IDocIndexEntry,
  IDocInlineFormula,
  IDocInsertLiveFormulaOptions,
  IDocMarkIndexEntrySpec,
  IDocTableSummary,
  IDocTermIndexBlock,
  IDocTermIndexOptions,
} from '../types/doc-sdt';
import {
  formatIsoDateByPattern,
  getLocalTodayIso,
  listDocSdtControls,
  listDocTables,
  numberToChineseUpperMoney,
  readDocTemplateMetadataFromSnapshot,
  resolvePathValue,
  spliceDocumentBodySpan,
  writeDocTemplateMetadataToSnapshot,
} from './doc-sdt-utils';
import {
  clampSafeInsertOffset,
  estimateDocOffsetPageNumber,
  listDocBookmarks,
  spliceMultiParagraphBodySpan,
} from './doc-v204-enhancements';

// ============================================================================
// 1. Cell / Range Coordinate Helpers & Coercion
// ============================================================================

export function parseA1CellCoord(cellRef: string): { row: number; col: number } | null {
  const m = cellRef.trim().match(/^\$?([A-Za-z]{1,3})\$?(\d+)$/);
  if (!m) return null;
  const letters = m[1].toUpperCase();
  const rowNum = Number(m[2]);
  if (!Number.isFinite(rowNum) || rowNum < 1) return null;

  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return { row: rowNum - 1, col: col - 1 };
}

export function formatA1CellCoord(row: number, col: number): string {
  let n = col + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return `${letters}${row + 1}`;
}

export function coerceDocScalarNumber(raw: unknown): number | null {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  if (typeof raw === 'boolean') {
    return raw ? 1 : 0;
  }
  if (raw == null) return null;
  const str = String(raw)
    .replace(/[\r\n\u0000-\u001F\u200B\u2060]/g, '')
    .replace(/[¥￥$,，\s]/g, '')
    .trim();
  if (!str) return null;
  if (str.endsWith('%')) {
    const pct = Number(str.slice(0, -1));
    return Number.isFinite(pct) ? pct / 100 : null;
  }
  const num = Number(str);
  return Number.isFinite(num) ? num : null;
}

function unwrapCellValue(cell: unknown): unknown {
  if (cell && typeof cell === 'object' && !Array.isArray(cell)) {
    const rec = cell as Record<string, unknown>;
    if ('v' in rec && rec.v !== undefined) return rec.v;
    if ('value' in rec && rec.value !== undefined) return rec.value;
    if ('raw' in rec && rec.raw !== undefined) return rec.raw;
  }
  return cell;
}

function normalizeExternalContext(
  rawContext?: IDocFormulaExternalContext | Record<string, unknown>
): {
  externalUnits: DocExternalUnitsMap;
  variables: Record<string, unknown>;
} {
  if (!rawContext || typeof rawContext !== 'object') {
    return { externalUnits: {}, variables: {} };
  }
  const explicitExt =
    rawContext.externalUnits && typeof rawContext.externalUnits === 'object'
      ? (rawContext.externalUnits as DocExternalUnitsMap)
      : {};
  const explicitVars =
    rawContext.variables && typeof rawContext.variables === 'object'
      ? (rawContext.variables as Record<string, unknown>)
      : {};

  const mergedExt: DocExternalUnitsMap = { ...explicitExt };
  const mergedVars: Record<string, unknown> = { ...explicitVars };

  for (const [k, v] of Object.entries(rawContext)) {
    if (k === 'externalUnits' || k === 'variables') continue;
    mergedVars[k] = v;
    if (v && typeof v === 'object' && !(k in mergedExt)) {
      mergedExt[k] = v as Record<string, DocExternalSheetData> | unknown[][];
    }
  }

  return { externalUnits: mergedExt, variables: mergedVars };
}

function readCellFromExternalSheet(
  sheetData: DocExternalSheetData | undefined,
  row: number,
  col: number
): unknown {
  if (!sheetData) return undefined;
  if (Array.isArray(sheetData)) {
    const r = sheetData[row];
    return Array.isArray(r) ? unwrapCellValue(r[col]) : undefined;
  }
  const a1 = formatA1CellCoord(row, col);
  if (a1 in sheetData) return unwrapCellValue(sheetData[a1]);
  const lowerA1 = a1.toLowerCase();
  for (const [k, v] of Object.entries(sheetData)) {
    if (k.toUpperCase() === a1 || k.toLowerCase() === lowerA1) {
      return unwrapCellValue(v);
    }
  }
  // Univer ICellData matrix style: `{ [row]: { [col]: { v: ... } | scalar } }`
  const rowObj = sheetData[String(row)] ?? (sheetData as Record<number, unknown>)[row];
  if (rowObj && typeof rowObj === 'object') {
    if (Array.isArray(rowObj)) {
      return unwrapCellValue(rowObj[col]);
    }
    const cellEntry =
      (rowObj as Record<string, unknown>)[String(col)] ??
      (rowObj as Record<number, unknown>)[col];
    return unwrapCellValue(cellEntry);
  }
  return undefined;
}

function resolveTargetExternalSheet(
  externalUnits: DocExternalUnitsMap,
  unitId: string | undefined,
  sheetName: string
): DocExternalSheetData | undefined {
  if (unitId) {
    const compoundKey = `[${unitId}]${sheetName}`;
    if (compoundKey in externalUnits) {
      return externalUnits[compoundKey] as DocExternalSheetData;
    }
    const unitEntry =
      externalUnits[unitId] ??
      Object.entries(externalUnits).find(([k]) => k.toLowerCase() === unitId.toLowerCase())?.[1];
    if (!unitEntry) return undefined;
    if (Array.isArray(unitEntry)) {
      return unitEntry;
    }
    return (
      unitEntry[sheetName] ??
      Object.entries(unitEntry).find(([k]) => k.toLowerCase() === sheetName.toLowerCase())?.[1]
    );
  }

  const direct =
    externalUnits[sheetName] ??
    Object.entries(externalUnits).find(([k]) => k.toLowerCase() === sheetName.toLowerCase())?.[1];
  if (!direct) return undefined;
  if (Array.isArray(direct)) return direct;
  // Check if `direct` itself is an A1 cell map (e.g. `{ C5: 100 }`)
  const keys = Object.keys(direct);
  if (keys.some((k) => /^[A-Za-z]{1,3}\d+$/.test(k) || /^\d+$/.test(k))) {
    return direct as unknown as DocExternalSheetData;
  }
  const firstSheet = Object.values(direct)[0];
  return firstSheet;
}

function resolveDocTableByQualifier(
  snapshot: IDocumentData,
  tables: IDocTableSummary[],
  qualifier: string
): IDocTableSummary | undefined {
  const clean = qualifier.trim().replace(/^['"]|['"]$/g, '').trim();
  if (!clean || tables.length === 0) return undefined;

  // 1) Exact match by `tableId` or `tableSource` title/name
  const byId = tables.find((t) => t.tableId.toLowerCase() === clean.toLowerCase());
  if (byId) return byId;

  for (const t of tables) {
    const src = snapshot.tableSource?.[t.tableId] as Record<string, unknown> | undefined;
    const tblTitle = String(src?.title ?? src?.name ?? '').trim();
    if (tblTitle && tblTitle.toLowerCase() === clean.toLowerCase()) {
      return t;
    }
  }

  // 2) `Table0`, `Table1`, `表0`, `表1` index pattern
  const idxMatch = clean.match(/^(?:table|tbl|表)\s*(\d+)$/i);
  if (idxMatch) {
    const idx = Number(idxMatch[1]);
    if (idx >= 0 && idx < tables.length) {
      return tables[idx];
    }
    // Single-table 1-based convenience fallback (`Table1` when document has exactly 1 table)
    if (idx === 1 && tables.length === 1) {
      return tables[0];
    }
  }

  return undefined;
}

function resolveQualifiedCellOrRange(
  snapshot: IDocumentData,
  tables: IDocTableSummary[],
  externalUnits: DocExternalUnitsMap,
  rawQualifier: string,
  startCellStr: string,
  endCellStr?: string
): unknown {
  const c1 = parseA1CellCoord(startCellStr);
  const c2 = endCellStr ? parseA1CellCoord(endCellStr) : c1;
  if (!c1 || !c2) return 0;

  const rMin = Math.min(c1.row, c2.row);
  const rMax = Math.max(c1.row, c2.row);
  const cMin = Math.min(c1.col, c2.col);
  const cMax = Math.max(c1.col, c2.col);
  const isRange = Boolean(endCellStr);

  const unquoted = rawQualifier.trim().replace(/^['"]|['"]$/g, '').trim();

  // Check `[UnitName]SheetName` cross-unit workbook syntax first
  const extMatch = unquoted.match(/^\[([^\]]+)\](.+)$/);
  if (extMatch) {
    const unitName = extMatch[1].trim();
    const sheetName = extMatch[2].trim();
    const sheetData = resolveTargetExternalSheet(externalUnits, unitName, sheetName);
    if (!isRange) {
      const val = readCellFromExternalSheet(sheetData, rMin, cMin);
      const num = coerceDocScalarNumber(val);
      return num !== null ? num : (val ?? 0);
    }
    const vals: unknown[] = [];
    for (let r = rMin; r <= rMax; r++) {
      for (let c = cMin; c <= cMax; c++) {
        const v = readCellFromExternalSheet(sheetData, r, c);
        if (v !== undefined && v !== null && v !== '') {
          vals.push(v);
        }
      }
    }
    return vals;
  }

  // Document table lookup (`Table0!B2:B4`, `Table1!D4`, etc.)
  const docTable = resolveDocTableByQualifier(snapshot, tables, unquoted);
  if (docTable) {
    if (!isRange) {
      const rawCell = docTable.rows[rMin]?.cellTexts?.[cMin] ?? '';
      const num = coerceDocScalarNumber(rawCell);
      return num !== null ? num : rawCell;
    }
    const vals: unknown[] = [];
    for (let r = rMin; r <= rMax; r++) {
      for (let c = cMin; c <= cMax; c++) {
        const rawCell = docTable.rows[r]?.cellTexts?.[c];
        if (rawCell !== undefined && rawCell.trim() !== '') {
          const num = coerceDocScalarNumber(rawCell);
          vals.push(num !== null ? num : rawCell);
        }
      }
    }
    return vals;
  }

  // Fallback: unbracketed sheet reference in `externalUnits`
  const extSheet = resolveTargetExternalSheet(externalUnits, undefined, unquoted);
  if (extSheet) {
    if (!isRange) {
      const val = readCellFromExternalSheet(extSheet, rMin, cMin);
      const num = coerceDocScalarNumber(val);
      return num !== null ? num : (val ?? 0);
    }
    const vals: unknown[] = [];
    for (let r = rMin; r <= rMax; r++) {
      for (let c = cMin; c <= cMax; c++) {
        const v = readCellFromExternalSheet(extSheet, r, c);
        if (v !== undefined && v !== null && v !== '') {
          vals.push(v);
        }
      }
    }
    return vals;
  }

  return isRange ? [] : 0;
}

export function buildLiveFormulaScopeVariables(
  snapshot: IDocumentData,
  extraVars?: Record<string, unknown>
): Record<string, unknown> {
  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  const scope: Record<string, unknown> = {
    ...(meta.customProperties ? Tools.deepClone(meta.customProperties) : {}),
    ...(meta.macros ? Tools.deepClone(meta.macros) : {}),
    ...(meta.sampleData ? Tools.deepClone(meta.sampleData) : {}),
  };

  const assignPath = (path: string, val: unknown) => {
    scope[path] = val;
    if (!path.includes('.')) return;
    const parts = path.split('.').filter(Boolean);
    let cur: Record<string, unknown> = scope;
    for (let i = 0; i < parts.length - 1; i++) {
      const k = parts[i];
      if (cur[k] == null || typeof cur[k] !== 'object') {
        cur[k] = {};
      }
      cur = cur[k] as Record<string, unknown>;
    }
    cur[parts[parts.length - 1]] = val;
  };

  // 1) SDT controls (`tag`, `alias`, `bindingPath`, `id`)
  for (const ctrl of listDocSdtControls(snapshot)) {
    const rawVal = ctrl.showingPlaceholder ? 0 : ctrl.value;
    const numVal = typeof rawVal === 'string' ? coerceDocScalarNumber(rawVal) : null;
    const effectiveVal = numVal !== null ? numVal : rawVal;
    if (ctrl.tag) scope[ctrl.tag] = effectiveVal;
    if (ctrl.alias && scope[ctrl.alias] === undefined) scope[ctrl.alias] = effectiveVal;
    if (ctrl.bindingPath) assignPath(ctrl.bindingPath, effectiveVal);
    scope[ctrl.id] = effectiveVal;
  }

  // 2) Named document bookmarks (`=ContractAmount * TaxRate`)
  const stream = snapshot.body?.dataStream ?? '';
  for (const bm of listDocBookmarks(snapshot)) {
    if (!bm.name || bm.name.startsWith('_Ref')) continue;
    const rawSlice = stream
      .slice(bm.startOffset, Math.max(bm.startOffset, bm.endOffset))
      .replace(/[\r\n\u0000-\u001F\u200B\u2060]/g, '')
      .trim();
    if (!rawSlice) continue;
    const numVal = coerceDocScalarNumber(rawSlice);
    scope[bm.name] = numVal !== null ? numVal : rawSlice;
  }

  // 3) Explicit caller variables take highest precedence
  if (extraVars) {
    for (const [k, v] of Object.entries(extraVars)) {
      assignPath(k, v);
    }
  }

  return scope;
}

// ============================================================================
// 2. CSP-Safe Recursive-Descent Live Formula Tokenizer, Parser & Evaluator
// ============================================================================

type FormulaToken =
  | { kind: 'number'; value: number }
  | { kind: 'string'; value: string }
  | { kind: 'ident'; name: string }
  | {
      kind: 'qualifiedRef';
      qualifier: string;
      startCell: string;
      endCell?: string;
    }
  | { kind: 'op'; op: string }
  | { kind: 'lparen' }
  | { kind: 'rparen' }
  | { kind: 'comma' };

function tokenizeLiveFormula(expr: string): FormulaToken[] {
  const tokens: FormulaToken[] = [];
  let i = 0;
  const n = expr.length;

  while (i < n) {
    const ch = expr[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    // Quoted cross-unit / table reference (`'[Budget]Sheet1'!C5` or `'Sales'!B2:B6`) OR string literal
    if (ch === "'" || ch === '"') {
      const quote = ch;
      let j = i + 1;
      let content = '';
      while (j < n) {
        if (expr[j] === quote) {
          if (expr[j + 1] === quote) {
            content += quote;
            j += 2;
            continue;
          }
          break;
        }
        content += expr[j++];
      }
      j = Math.min(n, j + 1);

      if (expr[j] === '!') {
        j++;
        const refMatch = expr
          .slice(j)
          .match(/^(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/);
        if (refMatch) {
          tokens.push({
            kind: 'qualifiedRef',
            qualifier: content,
            startCell: refMatch[1],
            ...(refMatch[2] ? { endCell: refMatch[2] } : {}),
          });
          j += refMatch[0].length;
          i = j;
          continue;
        }
      }

      tokens.push({ kind: 'string', value: content });
      i = j;
      continue;
    }

    // Unquoted `[Unit]Sheet!A1:B2` reference
    if (ch === '[') {
      const m = expr
        .slice(i)
        .match(/^(\[[^\]]+\][^!\s()+\-*/,]+)!(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/);
      if (m) {
        tokens.push({
          kind: 'qualifiedRef',
          qualifier: m[1],
          startCell: m[2],
          ...(m[3] ? { endCell: m[3] } : {}),
        });
        i += m[0].length;
        continue;
      }
    }

    // Numeric literal
    if (/\d/.test(ch) || (ch === '.' && /\d/.test(expr[i + 1] ?? ''))) {
      const numMatch = expr.slice(i).match(/^(?:\d+\.?\d*|\.\d+)/);
      if (numMatch) {
        let val = Number(numMatch[0]);
        i += numMatch[0].length;
        if (expr[i] === '%') {
          val /= 100;
          i++;
        }
        tokens.push({ kind: 'number', value: val });
        continue;
      }
    }

    if (ch === '(') {
      tokens.push({ kind: 'lparen' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ kind: 'rparen' });
      i++;
      continue;
    }
    if (ch === ',' || ch === ';') {
      tokens.push({ kind: 'comma' });
      i++;
      continue;
    }

    // Multi-char & single-char operators
    const twoChar = expr.slice(i, i + 2);
    if (
      twoChar === '>=' ||
      twoChar === '<=' ||
      twoChar === '==' ||
      twoChar === '!=' ||
      twoChar === '<>' ||
      twoChar === '&&' ||
      twoChar === '||'
    ) {
      tokens.push({ kind: 'op', op: twoChar });
      i += 2;
      continue;
    }
    if ('+-*/^=<>%&'.includes(ch)) {
      tokens.push({ kind: 'op', op: ch });
      i++;
      continue;
    }

    // Unquoted `Table1!B2:B10` or identifier (`ContractAmount`, `order.price`, `SUM`)
    const qualMatch = expr
      .slice(i)
      .match(/^([A-Za-z_\u4e00-\u9fa5][A-Za-z0-9_\u4e00-\u9fa5.]*)!(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?/);
    if (qualMatch) {
      tokens.push({
        kind: 'qualifiedRef',
        qualifier: qualMatch[1],
        startCell: qualMatch[2],
        ...(qualMatch[3] ? { endCell: qualMatch[3] } : {}),
      });
      i += qualMatch[0].length;
      continue;
    }

    const idMatch = expr.slice(i).match(/^[A-Za-z_\u4e00-\u9fa5][A-Za-z0-9_\u4e00-\u9fa5.]*/);
    if (idMatch) {
      tokens.push({ kind: 'ident', name: idMatch[0] });
      i += idMatch[0].length;
      continue;
    }

    i++;
  }

  return tokens;
}

type FormulaAstNode =
  | { type: 'literal'; value: number | string | boolean }
  | { type: 'ident'; name: string }
  | { type: 'qualifiedRef'; qualifier: string; startCell: string; endCell?: string }
  | { type: 'unary'; op: string; expr: FormulaAstNode }
  | { type: 'binary'; op: string; left: FormulaAstNode; right: FormulaAstNode }
  | { type: 'call'; name: string; args: FormulaAstNode[] };

class LiveFormulaParser {
  private pos = 0;

  constructor(private readonly tokens: FormulaToken[]) {}

  private peek(): FormulaToken | undefined {
    return this.tokens[this.pos];
  }

  private consume(): FormulaToken | undefined {
    return this.tokens[this.pos++];
  }

  parseExpression(): FormulaAstNode {
    return this.parseLogicalOr();
  }

  private parseLogicalOr(): FormulaAstNode {
    let left = this.parseLogicalAnd();
    while (this.peek()?.kind === 'op' && (this.peek() as { op: string }).op === '||') {
      const op = (this.consume() as { op: string }).op;
      const right = this.parseLogicalAnd();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseLogicalAnd(): FormulaAstNode {
    let left = this.parseComparison();
    while (this.peek()?.kind === 'op' && (this.peek() as { op: string }).op === '&&') {
      const op = (this.consume() as { op: string }).op;
      const right = this.parseComparison();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseComparison(): FormulaAstNode {
    let left = this.parseConcat();
    while (
      this.peek()?.kind === 'op' &&
      ['=', '==', '!=', '<>', '<', '<=', '>', '>='].includes((this.peek() as { op: string }).op)
    ) {
      const op = (this.consume() as { op: string }).op;
      const right = this.parseConcat();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseConcat(): FormulaAstNode {
    let left = this.parseAdditive();
    while (this.peek()?.kind === 'op' && (this.peek() as { op: string }).op === '&') {
      this.consume();
      const right = this.parseAdditive();
      left = { type: 'binary', op: '&', left, right };
    }
    return left;
  }

  private parseAdditive(): FormulaAstNode {
    let left = this.parseMultiplicative();
    while (
      this.peek()?.kind === 'op' &&
      ((this.peek() as { op: string }).op === '+' || (this.peek() as { op: string }).op === '-')
    ) {
      const op = (this.consume() as { op: string }).op;
      const right = this.parseMultiplicative();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parseMultiplicative(): FormulaAstNode {
    let left = this.parsePower();
    while (
      this.peek()?.kind === 'op' &&
      ((this.peek() as { op: string }).op === '*' || (this.peek() as { op: string }).op === '/')
    ) {
      const op = (this.consume() as { op: string }).op;
      const right = this.parsePower();
      left = { type: 'binary', op, left, right };
    }
    return left;
  }

  private parsePower(): FormulaAstNode {
    let left = this.parseUnary();
    if (this.peek()?.kind === 'op' && (this.peek() as { op: string }).op === '^') {
      this.consume();
      const right = this.parsePower();
      left = { type: 'binary', op: '^', left, right };
    }
    return left;
  }

  private parseUnary(): FormulaAstNode {
    const tok = this.peek();
    if (tok?.kind === 'op' && (tok.op === '-' || tok.op === '+')) {
      this.consume();
      return { type: 'unary', op: tok.op, expr: this.parseUnary() };
    }
    return this.parsePostfix();
  }

  private parsePostfix(): FormulaAstNode {
    let node = this.parsePrimary();
    while (this.peek()?.kind === 'op' && (this.peek() as { op: string }).op === '%') {
      this.consume();
      node = { type: 'binary', op: '/', left: node, right: { type: 'literal', value: 100 } };
    }
    return node;
  }

  private parsePrimary(): FormulaAstNode {
    const tok = this.peek();
    if (!tok) {
      return { type: 'literal', value: 0 };
    }

    if (tok.kind === 'number') {
      this.consume();
      return { type: 'literal', value: tok.value };
    }

    if (tok.kind === 'string') {
      this.consume();
      return { type: 'literal', value: tok.value };
    }

    if (tok.kind === 'qualifiedRef') {
      this.consume();
      return {
        type: 'qualifiedRef',
        qualifier: tok.qualifier,
        startCell: tok.startCell,
        ...(tok.endCell ? { endCell: tok.endCell } : {}),
      };
    }

    if (tok.kind === 'lparen') {
      this.consume();
      const inner = this.parseExpression();
      if (this.peek()?.kind === 'rparen') {
        this.consume();
      }
      return inner;
    }

    if (tok.kind === 'ident') {
      this.consume();
      const upper = tok.name.toUpperCase();
      if (this.peek()?.kind === 'lparen') {
        this.consume();
        const args: FormulaAstNode[] = [];
        if (this.peek()?.kind !== 'rparen') {
          args.push(this.parseExpression());
          while (this.peek()?.kind === 'comma') {
            this.consume();
            args.push(this.parseExpression());
          }
        }
        if (this.peek()?.kind === 'rparen') {
          this.consume();
        }
        return { type: 'call', name: upper, args };
      }
      if (upper === 'TRUE') return { type: 'literal', value: true };
      if (upper === 'FALSE') return { type: 'literal', value: false };
      return { type: 'ident', name: tok.name };
    }

    this.consume();
    return { type: 'literal', value: 0 };
  }
}

function flattenFormulaValues(items: unknown[]): unknown[] {
  const flat: unknown[] = [];
  for (const it of items) {
    if (Array.isArray(it)) {
      flat.push(...flattenFormulaValues(it));
    } else {
      flat.push(it);
    }
  }
  return flat;
}

function toFormulaBool(val: unknown): boolean {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val !== 0 && !Number.isNaN(val);
  if (val == null) return false;
  const s = String(val).trim().toLowerCase();
  if (!s || s === 'false' || s === '0') return false;
  return true;
}

export function formatExcelTextPattern(val: unknown, pattern: string): string {
  const fmt = String(pattern ?? '').trim();
  if (!fmt) return String(val ?? '');

  // Date format patterns (`YYYY-MM-DD`, `YYYY年MM月DD日`, etc.)
  if (/[Yy]{2,4}|[Mm]{2}.*[Dd]{2}|年|月/.test(fmt) && !/[#0]/.test(fmt)) {
    const strVal = String(val ?? '').trim();
    if (/^\d{4}-\d{1,2}-\d{1,2}/.test(strVal)) {
      return formatIsoDateByPattern(strVal, fmt);
    }
  }

  const num = coerceDocScalarNumber(val);
  if (num === null) return String(val ?? '');

  const isPercent = fmt.includes('%');
  const scaled = isPercent ? num * 100 : num;

  const prefixMatch = fmt.match(/^([^#0.,+-]*)/);
  const suffixMatch = fmt.match(/([^#0.,%]*)$/);
  const prefix = prefixMatch ? prefixMatch[1] : '';
  const suffix = (isPercent ? '%' : '') + (suffixMatch ? suffixMatch[1] : '');

  const decMatch = fmt.match(/\.([0#]+)/);
  const decimals = decMatch ? decMatch[1].length : 0;
  const useGrouping = /#,##/.test(fmt);

  const absFixed = Math.abs(scaled).toFixed(decimals);
  const [intPart, fracPart] = absFixed.split('.');
  const formattedInt = useGrouping
    ? intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
    : intPart;
  const sign = scaled < 0 ? '-' : '';
  return `${sign}${prefix}${formattedInt}${fracPart !== undefined ? `.${fracPart}` : ''}${suffix}`;
}

function roundCleanNumber(val: number): number {
  if (!Number.isFinite(val)) return 0;
  const rounded8 = Math.round((val + Number.EPSILON) * 1e8) / 1e8;
  return Number(rounded8.toFixed(8));
}

export function evaluateLiveDocFormula(
  snapshot: IDocumentData,
  expression: string,
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>
): {
  rawValue: number | string | boolean | null;
  evaluatedString: string | null;
} {
  const cleanExpr = String(expression ?? '').trim().replace(/^=/, '').trim();
  if (!cleanExpr) {
    return { rawValue: 0, evaluatedString: '0' };
  }

  const { externalUnits, variables } = normalizeExternalContext(externalContext);
  const scope = buildLiveFormulaScopeVariables(snapshot, variables);
  const tables = listDocTables(snapshot);
  const tokens = tokenizeLiveFormula(cleanExpr);
  if (tokens.length === 0) {
    return { rawValue: 0, evaluatedString: '0' };
  }

  const ast = new LiveFormulaParser(tokens).parseExpression();

  const evalNode = (node: FormulaAstNode): unknown => {
    switch (node.type) {
      case 'literal':
        return node.value;

      case 'ident': {
        if (node.name in scope) return scope[node.name];
        const pathVal = resolvePathValue(scope, node.name);
        if (pathVal !== undefined) return pathVal;
        return 0;
      }

      case 'qualifiedRef':
        return resolveQualifiedCellOrRange(
          snapshot,
          tables,
          externalUnits,
          node.qualifier,
          node.startCell,
          node.endCell
        );

      case 'unary': {
        const v = coerceDocScalarNumber(evalNode(node.expr)) ?? 0;
        return node.op === '-' ? -v : v;
      }

      case 'binary': {
        if (node.op === '&&') {
          return toFormulaBool(evalNode(node.left)) && toFormulaBool(evalNode(node.right));
        }
        if (node.op === '||') {
          return toFormulaBool(evalNode(node.left)) || toFormulaBool(evalNode(node.right));
        }
        const lRaw = evalNode(node.left);
        const rRaw = evalNode(node.right);

        if (node.op === '&') {
          return `${lRaw ?? ''}${rRaw ?? ''}`;
        }

        if (['=', '==', '!=', '<>', '<', '<=', '>', '>='].includes(node.op)) {
          const lNum = coerceDocScalarNumber(lRaw);
          const rNum = coerceDocScalarNumber(rRaw);
          if (lNum !== null && rNum !== null) {
            if (node.op === '=' || node.op === '==') return Math.abs(lNum - rNum) < 1e-9;
            if (node.op === '!=' || node.op === '<>') return Math.abs(lNum - rNum) >= 1e-9;
            if (node.op === '<') return lNum < rNum;
            if (node.op === '<=') return lNum <= rNum;
            if (node.op === '>') return lNum > rNum;
            return lNum >= rNum;
          }
          const ls = String(lRaw ?? '').trim();
          const rs = String(rRaw ?? '').trim();
          if (node.op === '=' || node.op === '==') return ls === rs;
          if (node.op === '!=' || node.op === '<>') return ls !== rs;
          return node.op === '<'
            ? ls < rs
            : node.op === '<='
              ? ls <= rs
              : node.op === '>'
                ? ls > rs
                : ls >= rs;
        }

        const lVal = coerceDocScalarNumber(lRaw) ?? 0;
        const rVal = coerceDocScalarNumber(rRaw) ?? 0;
        if (node.op === '+') return roundCleanNumber(lVal + rVal);
        if (node.op === '-') return roundCleanNumber(lVal - rVal);
        if (node.op === '*') return roundCleanNumber(lVal * rVal);
        if (node.op === '/') return rVal === 0 ? 0 : roundCleanNumber(lVal / rVal);
        if (node.op === '^') return roundCleanNumber(Math.pow(lVal, rVal));
        return 0;
      }

      case 'call': {
        const fn = node.name;
        if (fn === 'IF') {
          const cond = toFormulaBool(node.args[0] ? evalNode(node.args[0]) : false);
          if (cond) {
            return node.args[1] ? evalNode(node.args[1]) : 1;
          }
          return node.args[2] ? evalNode(node.args[2]) : 0;
        }
        if (fn === 'TODAY') {
          return getLocalTodayIso();
        }
        if (fn === 'AND') {
          const vals = flattenFormulaValues(node.args.map(evalNode));
          return vals.length > 0 && vals.every(toFormulaBool);
        }
        if (fn === 'OR') {
          const vals = flattenFormulaValues(node.args.map(evalNode));
          return vals.some(toFormulaBool);
        }
        if (fn === 'NOT') {
          return !toFormulaBool(node.args[0] ? evalNode(node.args[0]) : false);
        }

        const evaluatedArgs = node.args.map(evalNode);
        const flatArgs = flattenFormulaValues(evaluatedArgs);
        const numArgs = flatArgs
          .map((item) => coerceDocScalarNumber(item))
          .filter((v): v is number => v !== null);

        if (fn === 'SUM') {
          return roundCleanNumber(numArgs.reduce((acc, v) => acc + v, 0));
        }
        if (fn === 'AVERAGE' || fn === 'AVG') {
          return numArgs.length === 0
            ? 0
            : roundCleanNumber(numArgs.reduce((acc, v) => acc + v, 0) / numArgs.length);
        }
        if (fn === 'MIN') {
          return numArgs.length === 0 ? 0 : Math.min(...numArgs);
        }
        if (fn === 'MAX') {
          return numArgs.length === 0 ? 0 : Math.max(...numArgs);
        }
        if (fn === 'COUNT') {
          return numArgs.length;
        }
        if (fn === 'ABS') {
          return Math.abs(coerceDocScalarNumber(evaluatedArgs[0]) ?? 0);
        }
        if (fn === 'ROUND') {
          const target = coerceDocScalarNumber(evaluatedArgs[0]) ?? 0;
          const digits = Math.trunc(coerceDocScalarNumber(evaluatedArgs[1]) ?? 0);
          const factor = Math.pow(10, digits);
          return Math.round((target + Number.EPSILON) * factor) / factor;
        }
        if (fn === 'CNMONEY') {
          const target = coerceDocScalarNumber(evaluatedArgs[0]) ?? 0;
          return numberToChineseUpperMoney(target);
        }
        if (fn === 'CONCAT' || fn === 'CONCATENATE') {
          return flatArgs.map((x) => (x == null ? '' : String(x))).join('');
        }
        if (fn === 'TEXT') {
          const target = evaluatedArgs[0];
          const pattern = String(evaluatedArgs[1] ?? '');
          return formatExcelTextPattern(target, pattern);
        }
        return 0;
      }
    }
  };

  const result = evalNode(ast);
  if (typeof result === 'number') {
    const cleanNum = roundCleanNumber(result);
    const rounded4 = Math.round((cleanNum + Number.EPSILON) * 10000) / 10000;
    return {
      rawValue: cleanNum,
      evaluatedString: String(Number(rounded4.toFixed(4))),
    };
  }
  if (typeof result === 'boolean') {
    return {
      rawValue: result,
      evaluatedString: result ? 'TRUE' : 'FALSE',
    };
  }
  if (typeof result === 'string') {
    return {
      rawValue: result,
      evaluatedString: result,
    };
  }
  return { rawValue: 0, evaluatedString: '0' };
}

export function formatLiveFormulaDisplay(
  rawValue: number | string | boolean | null,
  evaluatedString: string | null,
  options?: {
    format?: DocInlineFormulaFormat;
    decimals?: number;
    numberFormat?: string;
  }
): string {
  if (options?.numberFormat) {
    return formatExcelTextPattern(rawValue ?? evaluatedString ?? 0, options.numberFormat);
  }
  const str = evaluatedString ?? (rawValue != null ? String(rawValue) : '0');
  const num = typeof rawValue === 'number' ? rawValue : Number(str);
  const isNumeric = Number.isFinite(num) && str.trim() !== '' && typeof rawValue !== 'boolean';

  if (options?.format === 'cnmoney') {
    return isNumeric ? numberToChineseUpperMoney(num) : str;
  }
  if (options?.format === 'currency') {
    if (!isNumeric) return str;
    const d = options.decimals ?? 2;
    return `¥${num.toFixed(d)}`;
  }
  if (options?.format === 'percent') {
    if (!isNumeric) return str;
    const d = options.decimals ?? 2;
    return `${(num * 100).toFixed(d)}%`;
  }
  if (isNumeric && typeof options?.decimals === 'number') {
    return num.toFixed(options.decimals);
  }
  return str;
}

export function insertLiveFormulaIntoSnapshot(
  sourceSnapshot: IDocumentData,
  expression: string,
  options?: IDocInsertLiveFormulaOptions
): { snapshot: IDocumentData; entry: IDocInlineFormula; endOffset: number } {
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const id = options?.id || `lfml_${generateRandomId(6)}`;
  const normalizedFormula = expression.trim().startsWith('=')
    ? expression.trim()
    : `=${expression.trim()}`;

  const mergedContext: IDocFormulaExternalContext = {
    ...(options?.externalContext ?? {}),
    ...(options?.externalUnits ? { externalUnits: options.externalUnits } : {}),
    ...(options?.variables ? { variables: options.variables } : {}),
  };

  const { rawValue, evaluatedString } = evaluateLiveDocFormula(
    nextSnapshot,
    normalizedFormula,
    mergedContext
  );
  const displayText = formatLiveFormulaDisplay(rawValue, evaluatedString, {
    format: options?.format,
    decimals: options?.decimals,
    numberFormat: options?.numberFormat,
  });

  const insertAt = clampSafeInsertOffset(body, options?.offset);
  const nextBody = spliceDocumentBodySpan(body, insertAt, insertAt - 1, displayText, {
    textStyle: {
      cl: { rgb: '#2C53F1' },
      bg: { rgb: '#F3F5FF' },
      bl: 1,
    },
  });

  const entry: IDocInlineFormula = {
    id,
    formula: normalizedFormula,
    ...(options?.format ? { format: options.format } : {}),
    ...(typeof options?.decimals === 'number' ? { decimals: options.decimals } : {}),
    ...(options?.numberFormat ? { numberFormat: options.numberFormat } : {}),
    rawValue,
    value: displayText,
    startIndex: insertAt,
    endIndex: insertAt + Math.max(0, displayText.length - 1),
  };

  if (!nextBody.customRanges) nextBody.customRanges = [];
  nextBody.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: entry.startIndex!,
    endIndex: entry.endIndex!,
    properties: {
      yudaoBlockKind: 'inlineFormula',
      spec: Tools.deepClone(entry),
    },
  });
  nextBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = nextBody;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    inlineFormulas: {
      ...(meta.inlineFormulas ?? {}),
      [id]: entry,
    },
  });

  return {
    snapshot: nextSnapshot,
    entry,
    endOffset: insertAt + displayText.length,
  };
}

export function updateLiveFormulaInSnapshot(
  sourceSnapshot: IDocumentData,
  id: string,
  patch: {
    expression?: string;
    format?: DocInlineFormulaFormat;
    decimals?: number;
    numberFormat?: string;
  },
  externalContext?: IDocFormulaExternalContext | Record<string, unknown>
): { snapshot: IDocumentData; entry: IDocInlineFormula } | null {
  if (!sourceSnapshot.body || !id) return null;
  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const range = (body.customRanges ?? []).find(
    (r) => r.rangeId === id && (r.properties as any)?.yudaoBlockKind === 'inlineFormula'
  );
  if (!range) return null;

  const prevSpec = ((range.properties as any)?.spec ?? { id, formula: '=0' }) as IDocInlineFormula;
  const rawFormula = patch.expression !== undefined ? patch.expression : prevSpec.formula;
  const normalizedFormula = rawFormula.trim().startsWith('=')
    ? rawFormula.trim()
    : `=${rawFormula.trim()}`;

  const nextFormat = patch.format !== undefined ? patch.format : prevSpec.format;
  const nextDecimals = patch.decimals !== undefined ? patch.decimals : prevSpec.decimals;
  const nextNumberFmt =
    patch.numberFormat !== undefined ? patch.numberFormat : prevSpec.numberFormat;

  const { rawValue, evaluatedString } = evaluateLiveDocFormula(
    nextSnapshot,
    normalizedFormula,
    externalContext
  );
  const nextText = formatLiveFormulaDisplay(rawValue, evaluatedString, {
    format: nextFormat,
    decimals: nextDecimals,
    numberFormat: nextNumberFmt,
  });

  const updatedEntry: IDocInlineFormula = {
    ...prevSpec,
    id,
    formula: normalizedFormula,
    ...(nextFormat ? { format: nextFormat } : {}),
    ...(typeof nextDecimals === 'number' ? { decimals: nextDecimals } : {}),
    ...(nextNumberFmt ? { numberFormat: nextNumberFmt } : {}),
    rawValue,
    value: nextText,
    startIndex: range.startIndex,
    endIndex: range.startIndex + Math.max(0, nextText.length - 1),
  };

  nextSnapshot.body = spliceDocumentBodySpan(body, range.startIndex, range.endIndex, nextText, {
    targetRangeId: id,
    updatedRangeProperties: {
      yudaoBlockKind: 'inlineFormula',
      spec: Tools.deepClone(updatedEntry),
    },
    textStyle: {
      cl: { rgb: '#2C53F1' },
      bg: { rgb: '#F3F5FF' },
      bl: 1,
    },
  });

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    inlineFormulas: {
      ...(meta.inlineFormulas ?? {}),
      [id]: updatedEntry,
    },
  });

  return { snapshot: nextSnapshot, entry: updatedEntry };
}

export function removeLiveFormulaFromSnapshot(
  sourceSnapshot: IDocumentData,
  id: string
): IDocumentData | null {
  const body = sourceSnapshot.body;
  if (!body || !id) return null;
  const range = (body.customRanges ?? []).find(
    (r) => r.rangeId === id && (r.properties as any)?.yudaoBlockKind === 'inlineFormula'
  );
  if (!range) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const spliced = spliceDocumentBodySpan(nextSnapshot.body!, range.startIndex, range.endIndex, '');
  spliced.customRanges = (spliced.customRanges ?? []).filter((r) => r.rangeId !== id);
  nextSnapshot.body = spliced;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  const nextFormulas = { ...(meta.inlineFormulas ?? {}) };
  delete nextFormulas[id];
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    inlineFormulas: nextFormulas,
  });

  return nextSnapshot;
}

// ============================================================================
// 3. Term Index (`XE` 索引项标记 & `INDEX` 术语页码索引生成与刷新)
// ============================================================================

const PINYIN_BOUNDARIES: ReadonlyArray<{ letter: string; char: string }> = [
  { letter: 'A', char: '阿' },
  { letter: 'B', char: '八' },
  { letter: 'C', char: '嚓' },
  { letter: 'D', char: '哒' },
  { letter: 'E', char: '妸' },
  { letter: 'F', char: '发' },
  { letter: 'G', char: '旮' },
  { letter: 'H', char: '哈' },
  { letter: 'J', char: '讥' },
  { letter: 'K', char: '咔' },
  { letter: 'L', char: '垃' },
  { letter: 'M', char: '妈' },
  { letter: 'N', char: '拿' },
  { letter: 'O', char: '噢' },
  { letter: 'P', char: '啪' },
  { letter: 'Q', char: '期' },
  { letter: 'R', char: '然' },
  { letter: 'S', char: '撒' },
  { letter: 'T', char: '塌' },
  { letter: 'W', char: '挖' },
  { letter: 'X', char: '昔' },
  { letter: 'Y', char: '压' },
  { letter: 'Z', char: '匝' },
];

const ZH_COLLATOR =
  typeof Intl !== 'undefined' && typeof Intl.Collator === 'function'
    ? new Intl.Collator('zh-CN-u-co-pinyin')
    : null;

export function resolveTermInitialLetter(term: string): string {
  const trimmed = (term ?? '').trim();
  if (!trimmed) return '#';
  const ch = trimmed[0];
  if (/[A-Za-z]/.test(ch)) return ch.toUpperCase();
  if (/\d/.test(ch)) return '#';

  if (/[\u4e00-\u9fa5]/.test(ch) && ZH_COLLATOR) {
    let matched = 'A';
    for (const item of PINYIN_BOUNDARIES) {
      if (ZH_COLLATOR.compare(ch, item.char) >= 0) {
        matched = item.letter;
      } else {
        break;
      }
    }
    return matched;
  }

  return '#';
}

export function buildXeFieldInstrText(spec: {
  term: string;
  subEntry?: string;
  crossRefSee?: string;
  boldPage?: boolean;
  italicPage?: boolean;
}): string {
  const cleanTerm = spec.term.replace(/"/g, '\\"').trim();
  const cleanSub = spec.subEntry?.replace(/"/g, '\\"').trim();
  const entryStr = cleanSub ? `${cleanTerm}:${cleanSub}` : cleanTerm;
  const switches: string[] = [];
  if (spec.crossRefSee?.trim()) {
    switches.push(`\\t "${spec.crossRefSee.replace(/"/g, '\\"').trim()}"`);
  }
  if (spec.boldPage) switches.push('\\b');
  if (spec.italicPage) switches.push('\\i');
  return `XE "${entryStr}"${switches.length ? ` ${switches.join(' ')}` : ''}`;
}

export function parseXeFieldInstrText(instrText: string): {
  term: string;
  subEntry?: string;
  crossRefSee?: string;
  boldPage?: boolean;
  italicPage?: boolean;
} | null {
  const trimmed = (instrText ?? '').trim();
  if (!/^XE\b/i.test(trimmed)) return null;
  const body = trimmed.replace(/^XE\s+/i, '').trim();

  let mainEntry = '';
  let rest = body;
  const quotedMatch = body.match(/^"((?:\\"|[^"])*)"([\s\S]*)$/);
  if (quotedMatch) {
    mainEntry = quotedMatch[1].replace(/\\"/g, '"').trim();
    rest = quotedMatch[2] || '';
  } else {
    const firstTok = body.split(/\s+\\/)[0]?.trim() || '';
    mainEntry = firstTok.replace(/^['"]|['"]$/g, '');
    rest = body.slice(firstTok.length);
  }
  if (!mainEntry) return null;

  const colonIdx = mainEntry.indexOf(':');
  const term = colonIdx >= 0 ? mainEntry.slice(0, colonIdx).trim() : mainEntry;
  const subEntry = colonIdx >= 0 ? mainEntry.slice(colonIdx + 1).trim() || undefined : undefined;

  const crossRefMatch = rest.match(/\\t\s+"((?:\\"|[^"])*)"/i) || rest.match(/\\t\s+(\S+)/i);
  const crossRefSee = crossRefMatch ? crossRefMatch[1].replace(/\\"/g, '"').trim() : undefined;
  const boldPage = /(?:^|\s)\\b(?:\s|$)/i.test(rest);
  const italicPage = /(?:^|\s)\\i(?:\s|$)/i.test(rest);

  return {
    term,
    ...(subEntry ? { subEntry } : {}),
    ...(crossRefSee ? { crossRefSee } : {}),
    ...(boldPage ? { boldPage: true } : {}),
    ...(italicPage ? { italicPage: true } : {}),
  };
}

export function markDocIndexEntryInSnapshot(
  sourceSnapshot: IDocumentData,
  spec: IDocMarkIndexEntrySpec
): { snapshot: IDocumentData; entry: IDocIndexEntry; endOffset: number } | null {
  if (!sourceSnapshot.body || !spec.term?.trim()) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const body = nextSnapshot.body!;
  const id = spec.id || `xe_${generateRandomId(6)}`;
  const instrText = buildXeFieldInstrText(spec);

  const maxOffset = Math.max(0, body.dataStream.length - 2);
  const insertAt =
    typeof spec.offset === 'number'
      ? Math.min(Math.max(0, spec.offset), maxOffset)
      : clampSafeInsertOffset(body, undefined);

  // Zero-width space `\u200B` anchors the hidden Word `XE` field marker without altering visible prose
  const markerChar = '\u200B';
  const spliced = spliceDocumentBodySpan(body, insertAt, insertAt - 1, markerChar);

  const pageNumber = estimateDocOffsetPageNumber(nextSnapshot, insertAt);
  const entry: IDocIndexEntry = {
    id,
    term: spec.term.trim(),
    ...(spec.subEntry?.trim() ? { subEntry: spec.subEntry.trim() } : {}),
    ...(spec.crossRefSee?.trim() ? { crossRefSee: spec.crossRefSee.trim() } : {}),
    ...(spec.boldPage ? { boldPage: true } : {}),
    ...(spec.italicPage ? { italicPage: true } : {}),
    instrText,
    pageNumber,
    startIndex: insertAt,
    endIndex: insertAt,
  };

  if (!spliced.customRanges) spliced.customRanges = [];
  spliced.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: insertAt,
    endIndex: insertAt,
    properties: {
      yudaoBlockKind: 'indexEntry',
      fieldInstr: instrText,
      indexEntry: Tools.deepClone(entry),
    },
  });
  spliced.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = spliced;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    indexEntries: listDocIndexEntries(nextSnapshot),
  });

  return {
    snapshot: nextSnapshot,
    entry: listDocIndexEntries(nextSnapshot).find((e) => e.id === id) ?? entry,
    endOffset: insertAt + 1,
  };
}

export function listDocIndexEntries(
  snapshot: Partial<IDocumentData> | null | undefined
): IDocIndexEntry[] {
  const body = snapshot?.body;
  const out: IDocIndexEntry[] = [];

  for (const r of body?.customRanges ?? []) {
    const props = (r.properties ?? {}) as Record<string, any>;
    if (props.yudaoBlockKind === 'indexEntry') {
      const saved = (props.indexEntry ?? {}) as Partial<IDocIndexEntry>;
      const parsed = props.fieldInstr ? parseXeFieldInstrText(String(props.fieldInstr)) : null;
      const term = saved.term || parsed?.term || '';
      if (!term) continue;
      const instrText =
        String(props.fieldInstr || saved.instrText || '') ||
        buildXeFieldInstrText({
          term,
          subEntry: saved.subEntry ?? parsed?.subEntry,
          crossRefSee: saved.crossRefSee ?? parsed?.crossRefSee,
          boldPage: saved.boldPage ?? parsed?.boldPage,
          italicPage: saved.italicPage ?? parsed?.italicPage,
        });
      out.push({
        id: r.rangeId,
        term,
        ...((saved.subEntry ?? parsed?.subEntry)
          ? { subEntry: saved.subEntry ?? parsed?.subEntry }
          : {}),
        ...((saved.crossRefSee ?? parsed?.crossRefSee)
          ? { crossRefSee: saved.crossRefSee ?? parsed?.crossRefSee }
          : {}),
        ...((saved.boldPage ?? parsed?.boldPage) ? { boldPage: true } : {}),
        ...((saved.italicPage ?? parsed?.italicPage) ? { italicPage: true } : {}),
        instrText,
        pageNumber: snapshot ? estimateDocOffsetPageNumber(snapshot, r.startIndex) : 1,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    } else if (typeof props.fieldInstr === 'string' && /^XE\b/i.test(props.fieldInstr.trim())) {
      const parsed = parseXeFieldInstrText(props.fieldInstr);
      if (!parsed) continue;
      out.push({
        id: r.rangeId,
        term: parsed.term,
        ...(parsed.subEntry ? { subEntry: parsed.subEntry } : {}),
        ...(parsed.crossRefSee ? { crossRefSee: parsed.crossRefSee } : {}),
        ...(parsed.boldPage ? { boldPage: true } : {}),
        ...(parsed.italicPage ? { italicPage: true } : {}),
        instrText: props.fieldInstr.trim(),
        pageNumber: snapshot ? estimateDocOffsetPageNumber(snapshot, r.startIndex) : 1,
        startIndex: r.startIndex,
        endIndex: r.endIndex,
      });
    }
  }

  if (out.length > 0) {
    return out.sort((a, b) => a.startIndex - b.startIndex);
  }

  const meta = readDocTemplateMetadataFromSnapshot(snapshot);
  if (body?.customRanges) return [];
  return Tools.deepClone(meta.indexEntries ?? []);
}

function formatCrossRefSeeLabel(raw: string): string {
  const clean = raw.trim();
  if (/^(?:另见|参见|见|See\b|See also\b)/i.test(clean)) {
    return clean;
  }
  return `另见 ${clean}`;
}

export function buildTermIndexLines(
  snapshot: Partial<IDocumentData>,
  options?: {
    title?: string;
    columns?: 1 | 2;
    groupByInitial?: boolean;
  }
): string[] {
  const headerTitle = options?.title?.trim() || '术语索引';
  const groupByInitial = options?.groupByInitial !== false;
  const entries = listDocIndexEntries(snapshot);

  const lines: string[] = [headerTitle];
  if (entries.length === 0) {
    lines.push('（暂无索引项）');
    return lines;
  }

  interface ITermBucket {
    term: string;
    initial: string;
    pages: Set<number>;
    boldPages: Set<number>;
    crossRefs: Set<string>;
    subEntries: Map<string, Set<number>>;
  }

  const buckets = new Map<string, ITermBucket>();
  for (const e of entries) {
    const key = e.term;
    let b = buckets.get(key);
    if (!b) {
      b = {
        term: e.term,
        initial: resolveTermInitialLetter(e.term),
        pages: new Set<number>(),
        boldPages: new Set<number>(),
        crossRefs: new Set<string>(),
        subEntries: new Map<string, Set<number>>(),
      };
      buckets.set(key, b);
    }
    if (e.crossRefSee) {
      b.crossRefs.add(formatCrossRefSeeLabel(e.crossRefSee));
    } else if (e.subEntry) {
      let subSet = b.subEntries.get(e.subEntry);
      if (!subSet) {
        subSet = new Set<number>();
        b.subEntries.set(e.subEntry, subSet);
      }
      subSet.add(e.pageNumber);
    } else {
      b.pages.add(e.pageNumber);
      if (e.boldPage) b.boldPages.add(e.pageNumber);
    }
  }

  const compareTerms = (a: string, b: string) =>
    ZH_COLLATOR ? ZH_COLLATOR.compare(a, b) : a.localeCompare(b, 'zh-CN');

  const sortedBuckets = Array.from(buckets.values()).sort((a, b) => {
    if (a.initial !== b.initial) {
      if (a.initial === '#') return 1;
      if (b.initial === '#') return -1;
      return a.initial.localeCompare(b.initial);
    }
    return compareTerms(a.term, b.term);
  });

  let currentInitial = '';
  const itemLines: string[] = [];

  for (const b of sortedBuckets) {
    if (groupByInitial && b.initial !== currentInitial) {
      currentInitial = b.initial;
      itemLines.push(`— ${currentInitial} —`);
    }

    const sortedPages = Array.from(b.pages).sort((x, y) => x - y);
    const crossList = Array.from(b.crossRefs);

    if (sortedPages.length > 0 && crossList.length > 0) {
      itemLines.push(`${b.term} ... ${sortedPages.join(', ')}（${crossList.join('；')}）`);
    } else if (sortedPages.length > 0) {
      itemLines.push(`${b.term} ... ${sortedPages.join(', ')}`);
    } else if (crossList.length > 0) {
      itemLines.push(`${b.term} ... ${crossList.join('；')}`);
    } else {
      itemLines.push(b.term);
    }

    const sortedSubs = Array.from(b.subEntries.entries()).sort(([sa], [sb]) =>
      compareTerms(sa, sb)
    );
    for (const [subName, subPages] of sortedSubs) {
      const sp = Array.from(subPages).sort((x, y) => x - y);
      itemLines.push(`  ${subName} ... ${sp.join(', ')}`);
    }
  }

  if (options?.columns === 2 && itemLines.length >= 2) {
    // Pair items cleanly or keep crisp multi-line index structure with 2-column metadata
    lines.push(...itemLines);
  } else {
    lines.push(...itemLines);
  }

  return lines;
}

function applyTermIndexTitleRun(body: IDocumentBody, blockStart: number, titleLen: number): void {
  const titleEnd = blockStart + titleLen;
  if (titleEnd <= blockStart) return;
  body.textRuns = [
    ...(body.textRuns ?? []).filter((r) => r.ed <= blockStart || r.st >= titleEnd),
    { st: blockStart, ed: titleEnd, ts: { bl: 1, fs: 13, cl: { rgb: '#1B1C1F' } } },
  ].sort((a, b) => a.st - b.st || a.ed - b.ed);
}

export function insertTermIndexIntoSnapshot(
  sourceSnapshot: IDocumentData,
  options?: IDocTermIndexOptions
): { snapshot: IDocumentData; indexBlock: IDocTermIndexBlock; endOffset: number } | null {
  if (!sourceSnapshot.body) return null;

  const nextSnapshot = Tools.deepClone(sourceSnapshot);
  const columns: 1 | 2 = options?.columns === 2 ? 2 : 1;
  const groupByInitial = options?.groupByInitial !== false;
  const title = options?.title?.trim() || '术语索引';
  const instrText = `INDEX \\c "${columns}"${groupByInitial ? ' \\h "A"' : ''}`;

  const lines = buildTermIndexLines(nextSnapshot, { title, columns, groupByInitial });
  const indexStream = lines.join(DataStreamTreeTokenType.PARAGRAPH);
  const body = nextSnapshot.body!;

  const existingRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'termIndex'
  );

  if (existingRange && options?.offset === undefined) {
    const id = existingRange.rangeId;
    const blockStart = existingRange.startIndex;
    const blockEndInclusive = blockStart + Math.max(0, indexStream.length - 1);
    const indexBlock: IDocTermIndexBlock = {
      id,
      title,
      columns,
      groupByInitial,
      instrText,
      lines,
      startIndex: blockStart,
      endIndex: blockEndInclusive,
    };

    const updatedBody = spliceMultiParagraphBodySpan(
      body,
      existingRange.startIndex,
      existingRange.endIndex,
      indexStream,
      {
        targetRangeId: id,
        updatedRangeProperties: {
          yudaoBlockKind: 'termIndex',
          fieldInstr: instrText,
          termIndex: Tools.deepClone(indexBlock),
        },
        textStyle: { fs: 10, cl: { rgb: '#31363F' } },
      }
    );
    applyTermIndexTitleRun(updatedBody, blockStart, lines[0].length);
    nextSnapshot.body = updatedBody;

    const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
    writeDocTemplateMetadataToSnapshot(nextSnapshot, {
      ...meta,
      indexEntries: listDocIndexEntries(nextSnapshot),
      termIndexConfig: indexBlock,
    });

    return {
      snapshot: nextSnapshot,
      indexBlock,
      endOffset: blockStart + indexStream.length,
    };
  }

  const insertAt = clampSafeInsertOffset(body, options?.offset);
  const sortedParas = [...(body.paragraphs ?? [])].sort((a, b) => a.startIndex - b.startIndex);
  const hostIdx = sortedParas.findIndex((p) => p.startIndex >= insertAt);
  const hostStart = hostIdx > 0 ? sortedParas[hostIdx - 1].startIndex + 1 : 0;
  const needsLeadingBreak = insertAt > hostStart;

  const fullChunk =
    (needsLeadingBreak ? DataStreamTreeTokenType.PARAGRAPH : '') +
    indexStream +
    DataStreamTreeTokenType.PARAGRAPH;

  const updatedBody = spliceMultiParagraphBodySpan(body, insertAt, insertAt - 1, fullChunk, {
    textStyle: { fs: 10, cl: { rgb: '#31363F' } },
  });

  const blockStart = needsLeadingBreak ? insertAt + 1 : insertAt;
  const blockEndInclusive = blockStart + Math.max(0, indexStream.length - 1);
  applyTermIndexTitleRun(updatedBody, blockStart, lines[0].length);

  const id = `idx_${generateRandomId(6)}`;
  const indexBlock: IDocTermIndexBlock = {
    id,
    title,
    columns,
    groupByInitial,
    instrText,
    lines,
    startIndex: blockStart,
    endIndex: blockEndInclusive,
  };

  if (!updatedBody.customRanges) updatedBody.customRanges = [];
  updatedBody.customRanges.push({
    rangeId: id,
    rangeType: CustomRangeType.CUSTOM,
    startIndex: blockStart,
    endIndex: blockEndInclusive,
    properties: {
      yudaoBlockKind: 'termIndex',
      fieldInstr: instrText,
      termIndex: Tools.deepClone(indexBlock),
    },
  });
  updatedBody.customRanges.sort((a, b) => a.startIndex - b.startIndex || a.endIndex - b.endIndex);
  nextSnapshot.body = updatedBody;

  const meta = readDocTemplateMetadataFromSnapshot(nextSnapshot);
  writeDocTemplateMetadataToSnapshot(nextSnapshot, {
    ...meta,
    indexEntries: listDocIndexEntries(nextSnapshot),
    termIndexConfig: indexBlock,
  });

  return {
    snapshot: nextSnapshot,
    indexBlock,
    endOffset: Math.min(Math.max(0, updatedBody.dataStream.length - 2), blockEndInclusive + 2),
  };
}

export function refreshTermIndexInSnapshot(
  sourceSnapshot: IDocumentData
): { snapshot: IDocumentData; indexBlock: IDocTermIndexBlock } | null {
  const body = sourceSnapshot.body;
  if (!body) return null;

  const existingRange = (body.customRanges ?? []).find(
    (r) => (r.properties as any)?.yudaoBlockKind === 'termIndex'
  );
  if (!existingRange) return null;

  const savedCfg = ((existingRange.properties as any)?.termIndex ?? {}) as Partial<IDocTermIndexBlock>;
  const refreshed = insertTermIndexIntoSnapshot(sourceSnapshot, {
    title: savedCfg.title || '术语索引',
    columns: savedCfg.columns === 2 ? 2 : 1,
    groupByInitial: savedCfg.groupByInitial !== false,
  });
  if (!refreshed) return null;

  return {
    snapshot: refreshed.snapshot,
    indexBlock: refreshed.indexBlock,
  };
}
