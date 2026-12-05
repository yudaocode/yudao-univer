import {
  CellValueType,
  type ICellData,
  type IObjectMatrixPrimitiveType,
  type IWorkbookData,
  type IWorksheetData,
  Tools,
} from '@univerjs/core';
import type {
  ISheetAuditingCellNode,
  ISheetDefinedName,
  ISheetGoalSeekOptions,
  ISheetGoalSeekResult,
  ISheetNamedFunction,
  ISheetSpillRange,
  ISheetWatchItem,
  ISheetWatchSnapshotItem,
  ISheetWhatIfScenario,
} from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  evaluateBasicSheetFormulas,
  evaluateSafeArithmetic,
  parseA1Range,
  splitFormulaTopArgs,
} from './sheet-dataset-engine';

export type ExternalSheetValuesInput =
  | Record<string, unknown>
  | IObjectMatrixPrimitiveType<ICellData>
  | unknown[][];

export type ExternalWorkbookCacheMap = Record<string, Record<string, Record<string, unknown>>>;

const GLOBAL_EXTERNAL_WORKBOOK_CACHE: ExternalWorkbookCacheMap = {};
const GLOBAL_NAMED_FUNCTIONS = new Map<string, ISheetNamedFunction>();

export function registerNamedFunction(
  fn: ISheetNamedFunction,
  registry?: ISheetNamedFunction[]
): ISheetNamedFunction[] {
  const normalized: ISheetNamedFunction = {
    name: fn.name.trim().toUpperCase(),
    params: fn.params.map((p) => p.trim()),
    bodyExpr: fn.bodyExpr.trim().replace(/^=/, ''),
    ...(fn.description ? { description: fn.description } : {}),
  };
  GLOBAL_NAMED_FUNCTIONS.set(normalized.name, normalized);
  if (registry) {
    const idx = registry.findIndex((item) => item.name.toUpperCase() === normalized.name);
    if (idx >= 0) registry[idx] = normalized;
    else registry.push(normalized);
    return registry;
  }
  return Array.from(GLOBAL_NAMED_FUNCTIONS.values());
}

export function getNamedFunctions(registry?: ISheetNamedFunction[]): ISheetNamedFunction[] {
  if (registry) return [...registry];
  return Array.from(GLOBAL_NAMED_FUNCTIONS.values());
}

function substituteLambdaParams(
  bodyExpr: string,
  params: string[],
  args: string[]
): string {
  // Mask quoted string literals so parameter names inside strings are never replaced
  const strings: string[] = [];
  let masked = bodyExpr.replace(/"(?:[^"\\]|\\.)*"|'(?:[^'\\]|\\.)*'/g, (lit) => {
    const idx = strings.length;
    strings.push(lit);
    return `__STR_LIT_${idx}__`;
  });

  // Sort parameter names longest-first to avoid prefix collisions, and replace in single pass via map
  const paramMap = new Map<string, string>();
  params.forEach((p, idx) => {
    const rawArg = (args[idx] ?? '0').trim();
    const isAtomic =
      /^[+-]?\d+(?:\.\d+)?$/.test(rawArg) ||
      /^(?:'[^']+'!|[A-Za-z0-9_]+!)?\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?$/.test(rawArg) ||
      /^[A-Za-z_][A-Za-z0-9_]*\([^()]*\)$/.test(rawArg);
    paramMap.set(p.toLowerCase(), isAtomic ? rawArg : `(${rawArg})`);
  });

  if (params.length > 0) {
    const escapedParams = [...params]
      .sort((a, b) => b.length - a.length)
      .map((p) => p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
    const paramRegex = new RegExp(`\\b(${escapedParams.join('|')})\\b`, 'gi');
    masked = masked.replace(paramRegex, (match) => paramMap.get(match.toLowerCase()) ?? match);
  }

  return masked.replace(/__STR_LIT_(\d+)__/g, (_m, idxStr) => strings[Number(idxStr)]);
}

function replaceSinglePassCalls(
  expr: string,
  fnLookup: Map<string, ISheetNamedFunction>
): { next: string; changed: boolean } {
  let changed = false;
  let out = '';
  let i = 0;

  while (i < expr.length) {
    const ch = expr[i];
    if (ch === '"' || ch === "'") {
      const quote = ch;
      out += ch;
      i++;
      while (i < expr.length) {
        out += expr[i];
        if (expr[i] === quote && expr[i - 1] !== '\\') {
          i++;
          break;
        }
        i++;
      }
      continue;
    }

    // Inline `LAMBDA(p1, p2, body)(arg1, arg2)` invocation
    const rest = expr.slice(i);
    const lambdaHead = rest.match(/^LAMBDA\s*\(/i);
    if (lambdaHead && (i === 0 || !/[A-Za-z0-9_.]/.test(expr[i - 1]))) {
      const openParen1 = i + lambdaHead[0].length - 1;
      const closeParen1 = findMatchingCloseParen(expr, openParen1);
      if (closeParen1 > openParen1) {
        let after = closeParen1 + 1;
        while (after < expr.length && /\s/.test(expr[after])) after++;
        if (expr[after] === '(') {
          const closeParen2 = findMatchingCloseParen(expr, after);
          if (closeParen2 > after) {
            const lambdaParts = splitFormulaTopArgs(expr.slice(openParen1 + 1, closeParen1));
            const callArgs = splitFormulaTopArgs(expr.slice(after + 1, closeParen2));
            if (lambdaParts.length >= 2) {
              const lParams = lambdaParts.slice(0, -1).map((s) => s.trim());
              const lBody = lambdaParts[lambdaParts.length - 1];
              out += `(${substituteLambdaParams(lBody, lParams, callArgs)})`;
              changed = true;
              i = closeParen2 + 1;
              continue;
            }
          }
        }
      }
    }

    const idMatch = rest.match(/^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/);
    if (idMatch && (i === 0 || !/[A-Za-z0-9_.]/.test(expr[i - 1]))) {
      const fnName = idMatch[1].toUpperCase();
      const def = fnLookup.get(fnName);
      if (def) {
        const openIdx = i + idMatch[0].length - 1;
        const closeIdx = findMatchingCloseParen(expr, openIdx);
        if (closeIdx > openIdx) {
          const rawArgs = splitFormulaTopArgs(expr.slice(openIdx + 1, closeIdx));
          const substituted = substituteLambdaParams(def.bodyExpr, def.params, rawArgs);
          out += `(${substituted})`;
          changed = true;
          i = closeIdx + 1;
          continue;
        }
      }
    }

    out += ch;
    i++;
  }

  return { next: out, changed };
}

function findMatchingCloseParen(str: string, openIdx: number): number {
  let depth = 0;
  let quote: string | null = null;
  for (let i = openIdx; i < str.length; i++) {
    const ch = str[i];
    if (quote) {
      if (ch === quote && str[i - 1] !== '\\') quote = null;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      continue;
    }
    if (ch === '(') depth++;
    else if (ch === ')') {
      depth--;
      if (depth === 0) return i;
    }
  }
  return -1;
}

/**
 * Recursively expands named `LAMBDA` functions (and inline `LAMBDA(...)(...)` calls) inside `formula`.
 * Example: `MY_MARGIN(params: ['rev', 'cost'], bodyExpr: '(rev - cost) / rev')`
 * expands `=MY_MARGIN(B2, C2)` -> `=((B2 - C2) / B2)`.
 */
export function expandNamedFunctionsInFormula(
  formula: string,
  namedFunctions?: ISheetNamedFunction[]
): string {
  if (!formula) return formula;
  const hasLeadingEq = formula.trim().startsWith('=');
  let body = hasLeadingEq ? formula.trim().slice(1).trim() : formula.trim();

  const fnLookup = new Map<string, ISheetNamedFunction>();
  for (const fn of namedFunctions ?? getNamedFunctions()) {
    fnLookup.set(fn.name.trim().toUpperCase(), fn);
  }

  for (let guard = 0; guard < 16; guard++) {
    const { next, changed } = replaceSinglePassCalls(body, fnLookup);
    body = next;
    if (!changed) break;
  }

  return hasLeadingEq ? `=${body}` : body;
}

/**
 * Expands registered Named `LAMBDA` functions across all formula cells on `sheetData` and evaluates results.
 */
export function applyNamedFunctionsToSheet(
  sheetData: Partial<IWorksheetData>,
  namedFunctions?: ISheetNamedFunction[]
): Partial<IWorksheetData> {
  const nextSheet = Tools.deepClone(sheetData);
  const cells = nextSheet.cellData ?? {};
  const fns = namedFunctions ?? getNamedFunctions();

  for (const rowObj of Object.values(cells)) {
    if (!rowObj) continue;
    for (const cell of Object.values(rowObj as Record<string, ICellData>)) {
      if (!cell?.f) continue;
      const expanded = expandNamedFunctionsInFormula(cell.f, fns);
      if (expanded !== cell.f) {
        cell.custom = {
          ...((cell.custom as Record<string, unknown> | undefined) ?? {}),
          yudaoNamedFormula: cell.f,
        };
        cell.f = expanded;
      }
    }
  }

  evaluateBasicSheetFormulas(cells, undefined, nextSheet.mergeData);
  return nextSheet;
}

/**
 * Expands dynamic array spill references (`A2#`, `$A$2#`, `Sheet1!A2#`) into concrete spilled A1 ranges.
 */
export function resolveSpillReferenceFormula(
  formula: string,
  spillRanges: Record<string, string> | ISheetSpillRange[],
  currentSheetId?: string
): string {
  if (!formula) return formula;

  const lookup = new Map<string, string>();
  if (Array.isArray(spillRanges)) {
    for (const item of spillRanges) {
      const cleanOrigin = item.originRef.replace(/\$/g, '').toUpperCase();
      lookup.set(cleanOrigin, item.spilledRange);
      if (item.sheetId) {
        lookup.set(`${item.sheetId.toUpperCase()}!${cleanOrigin}`, item.spilledRange);
      }
    }
  } else if (spillRanges && typeof spillRanges === 'object') {
    for (const [k, v] of Object.entries(spillRanges)) {
      lookup.set(k.replace(/\$/g, '').replace(/^'|'$/g, '').toUpperCase(), v);
    }
  }

  return formula.replace(
    /((?:'[^']+'!|[A-Za-z0-9_\u4e00-\u9fa5]+!))?(\$?[A-Za-z]+\$?\d+)#/g,
    (full, sheetPart: string | undefined, cellRef: string) => {
      const cleanCell = cellRef.replace(/\$/g, '').toUpperCase();
      if (sheetPart) {
        const cleanSheet = sheetPart.slice(0, -1).replace(/^'|'$/g, '').toUpperCase();
        const qualifiedHit = lookup.get(`${cleanSheet}!${cleanCell}`) ?? lookup.get(cleanCell);
        if (!qualifiedHit) return full;
        return qualifiedHit.includes('!') ? qualifiedHit : `${sheetPart}${qualifiedHit}`;
      }
      if (currentSheetId) {
        const hit = lookup.get(`${currentSheetId.toUpperCase()}!${cleanCell}`) ?? lookup.get(cleanCell);
        if (hit) return hit;
      }
      return lookup.get(cleanCell) ?? full;
    }
  );
}

export interface ISpillBlockerReport {
  hasCollision: boolean;
  blocked: boolean;
  errorCode?: '#SPILL!';
  spilledRange: string;
  blockers: Array<{ row: number; col: number; cellRef: string; value: unknown }>;
}

/**
 * Detects `#SPILL!` collisions when non-empty cells obstruct a dynamic array output region
 * (excluding the top-left origin formula cell itself).
 */
export function checkSpillBlockers(
  sheetData: Partial<IWorksheetData> | IObjectMatrixPrimitiveType<ICellData>,
  originOrSpillRange: string,
  rowCount?: number,
  colCount?: number
): ISpillBlockerReport {
  const cells: IObjectMatrixPrimitiveType<ICellData> =
    sheetData && 'cellData' in sheetData && sheetData.cellData
      ? (sheetData.cellData as IObjectMatrixPrimitiveType<ICellData>)
      : (sheetData as IObjectMatrixPrimitiveType<ICellData>);

  let startRow = 0;
  let endRow = 0;
  let startColumn = 0;
  let endColumn = 0;

  if (typeof rowCount === 'number' && typeof colCount === 'number') {
    const origin = a1ToCellCoords(originOrSpillRange);
    if (origin) {
      startRow = origin.row;
      startColumn = origin.col;
      endRow = origin.row + Math.max(1, rowCount) - 1;
      endColumn = origin.col + Math.max(1, colCount) - 1;
    }
  } else {
    const rng = parseA1Range(originOrSpillRange);
    if (rng) {
      startRow = rng.startRow;
      endRow = rng.endRow;
      startColumn = rng.startColumn;
      endColumn = rng.endColumn;
    }
  }

  const blockers: Array<{ row: number; col: number; cellRef: string; value: unknown }> = [];
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startColumn; c <= endColumn; c++) {
      if (r === startRow && c === startColumn) continue;
      const cell = cells[r]?.[c];
      const hasVal = cell?.v !== undefined && cell?.v !== null && String(cell.v) !== '';
      const hasFormula = Boolean(cell?.f);
      if (hasVal || hasFormula) {
        blockers.push({
          row: r,
          col: c,
          cellRef: cellCoordsToA1(r, c),
          value: cell?.v ?? cell?.f,
        });
      }
    }
  }

  const spilledRange = `${cellCoordsToA1(startRow, startColumn)}:${cellCoordsToA1(endRow, endColumn)}`;
  const blocked = blockers.length > 0;
  return {
    hasCollision: blocked,
    blocked,
    ...(blocked ? { errorCode: '#SPILL!' } : {}),
    spilledRange,
    blockers,
  };
}

function resolveSheetIdByNameOrId(
  workbookData: Partial<IWorkbookData>,
  rawSheetQualifier: string | undefined,
  fallbackSheetId: string
): { sheetId: string; sheetName: string } {
  const sheets = workbookData.sheets ?? {};
  if (!rawSheetQualifier) {
    return {
      sheetId: fallbackSheetId,
      sheetName: sheets[fallbackSheetId]?.name || fallbackSheetId,
    };
  }
  const clean = rawSheetQualifier.replace(/^'|'$/g, '').trim();
  if (sheets[clean]) {
    return { sheetId: clean, sheetName: sheets[clean]?.name || clean };
  }
  for (const [sid, sh] of Object.entries(sheets)) {
    if (sh?.name === clean || sh?.id === clean) {
      return { sheetId: sid, sheetName: sh?.name || sid };
    }
  }
  return { sheetId: clean, sheetName: clean };
}

interface ICellCoordKey {
  sheetId: string;
  sheetName: string;
  row: number;
  col: number;
}

function extractDirectFormulaRefs(
  workbookData: Partial<IWorkbookData>,
  ownerSheetId: string,
  rawFormula: string | undefined
): ICellCoordKey[] {
  if (!rawFormula || !rawFormula.trim().startsWith('=')) return [];

  // Strip string literals and external `[Workbook.xlsx]` references before scanning local/cross-sheet refs
  const cleaned = rawFormula
    .replace(/"(?:[^"\\]|\\.)*"/g, '""')
    .replace(/'?[^'!]*\[[^\]]+\][^']*'?!\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?/g, '0')
    .replace(/'?[^'!]*\[[^\]]+\][^']*'?!\s*[A-Za-z]+\([^)]*\)/g, '0');

  const results: ICellCoordKey[] = [];
  const seen = new Set<string>();
  const addCoord = (sheetId: string, sheetName: string, row: number, col: number) => {
    const k = `${sheetId}:${row}:${col}`;
    if (!seen.has(k)) {
      seen.add(k);
      results.push({ sheetId, sheetName, row, col });
    }
  };

  // Match optional sheet qualifier + range or single cell (not followed by `(`)
  const refRegex =
    /(?:('(?:[^']|'')+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]+\$?\d+)(?::(\$?[A-Za-z]+\$?\d+))?(?!\s*\()/g;

  for (const m of cleaned.matchAll(refRegex)) {
    const sheetQual = m[1];
    const ref1 = m[2];
    const ref2 = m[3];
    const upper = ref1.replace(/\$/g, '').toUpperCase();
    if (upper === 'TRUE' || upper === 'FALSE') continue;

    const { sheetId, sheetName } = resolveSheetIdByNameOrId(workbookData, sheetQual, ownerSheetId);
    if (ref2) {
      const rng = parseA1Range(`${ref1}:${ref2}`);
      if (!rng) continue;
      for (let r = rng.startRow; r <= rng.endRow; r++) {
        for (let c = rng.startColumn; c <= rng.endColumn; c++) {
          addCoord(sheetId, sheetName, r, c);
        }
      }
    } else {
      const c1 = a1ToCellCoords(ref1);
      if (c1) addCoord(sheetId, sheetName, c1.row, c1.col);
    }
  }

  return results;
}

/**
 * Traces direct (`depth === 1`) and transitive (`depth >= 2`) precedent cells referenced by the formula
 * at `(sheetId, row, col)` across all sheets in `workbookData`.
 */
export function traceFormulaPrecedents(
  workbookData: Partial<IWorkbookData>,
  sheetId: string,
  row: number,
  col: number
): ISheetAuditingCellNode[] {
  const startKey = `${sheetId}:${row}:${col}`;
  const visited = new Set<string>([startKey]);
  const queue: Array<{ sheetId: string; row: number; col: number; depth: number }> = [
    { sheetId, row, col, depth: 0 },
  ];
  const out: ISheetAuditingCellNode[] = [];

  while (queue.length > 0) {
    const cur = queue.shift()!;
    const cell = workbookData.sheets?.[cur.sheetId]?.cellData?.[cur.row]?.[cur.col];
    const refs = extractDirectFormulaRefs(workbookData, cur.sheetId, cell?.f ?? undefined);
    for (const ref of refs) {
      const key = `${ref.sheetId}:${ref.row}:${ref.col}`;
      if (visited.has(key)) continue;
      visited.add(key);
      const targetCell = workbookData.sheets?.[ref.sheetId]?.cellData?.[ref.row]?.[ref.col];
      const a1 = cellCoordsToA1(ref.row, ref.col);
      const nextDepth = cur.depth + 1;
      out.push({
        sheetId: ref.sheetId,
        sheetName: ref.sheetName,
        row: ref.row,
        col: ref.col,
        cellRef: a1,
        qualifiedRef: `${ref.sheetName}!${a1}`,
        depth: nextDepth,
        ...(targetCell?.f ? { formula: targetCell.f } : {}),
        value: targetCell?.v,
      });
      if (targetCell?.f) {
        queue.push({ sheetId: ref.sheetId, row: ref.row, col: ref.col, depth: nextDepth });
      }
    }
  }

  return out;
}

/**
 * Traces direct (`depth === 1`) and transitive (`depth >= 2`) dependent formula cells across all sheets
 * that depend on `(sheetId, row, col)`.
 */
export function traceFormulaDependents(
  workbookData: Partial<IWorkbookData>,
  sheetId: string,
  row: number,
  col: number
): ISheetAuditingCellNode[] {
  const reverseGraph = new Map<string, ICellCoordKey[]>();
  const sheets = workbookData.sheets ?? {};

  for (const [sid, sh] of Object.entries(sheets)) {
    const sName = sh?.name || sid;
    const cells = sh?.cellData ?? {};
    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj as Record<string, ICellData>)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell?.f) continue;
        const precedents = extractDirectFormulaRefs(workbookData, sid, cell.f);
        for (const p of precedents) {
          const pKey = `${p.sheetId}:${p.row}:${p.col}`;
          let deps = reverseGraph.get(pKey);
          if (!deps) {
            deps = [];
            reverseGraph.set(pKey, deps);
          }
          deps.push({ sheetId: sid, sheetName: sName, row: r, col: c });
        }
      }
    }
  }

  const startKey = `${sheetId}:${row}:${col}`;
  const visited = new Set<string>([startKey]);
  const queue: Array<{ key: string; depth: number }> = [{ key: startKey, depth: 0 }];
  const out: ISheetAuditingCellNode[] = [];

  while (queue.length > 0) {
    const cur = queue.shift()!;
    const directDeps = reverseGraph.get(cur.key) ?? [];
    for (const dep of directDeps) {
      const depKey = `${dep.sheetId}:${dep.row}:${dep.col}`;
      if (visited.has(depKey)) continue;
      visited.add(depKey);
      const depCell = sheets[dep.sheetId]?.cellData?.[dep.row]?.[dep.col];
      const a1 = cellCoordsToA1(dep.row, dep.col);
      const nextDepth = cur.depth + 1;
      out.push({
        sheetId: dep.sheetId,
        sheetName: dep.sheetName,
        row: dep.row,
        col: dep.col,
        cellRef: a1,
        qualifiedRef: `${dep.sheetName}!${a1}`,
        depth: nextDepth,
        ...(depCell?.f ? { formula: depCell.f } : {}),
        value: depCell?.v,
      });
      queue.push({ key: depKey, depth: nextDepth });
    }
  }

  return out;
}

function getNumericFromWorkbook(
  workbookData: Partial<IWorkbookData>,
  sheetId: string,
  row: number,
  col: number
): number {
  const raw = workbookData.sheets?.[sheetId]?.cellData?.[row]?.[col]?.v;
  const n = Number(raw ?? 0);
  return Number.isFinite(n) ? n : 0;
}

function collectCrossSheetRangeNums(
  workbookData: Partial<IWorkbookData>,
  defaultSheetId: string,
  argsStr: string
): number[] {
  const nums: number[] = [];
  for (const part of splitFormulaTopArgs(argsStr)) {
    const tok = part.trim();
    if (!tok) continue;
    const m = tok.match(
      /^(?:('(?:[^']|'')+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]+\$?\d+)(?::(\$?[A-Za-z]+\$?\d+))?$/
    );
    if (m) {
      const { sheetId } = resolveSheetIdByNameOrId(workbookData, m[1], defaultSheetId);
      if (m[3]) {
        const rng = parseA1Range(`${m[2]}:${m[3]}`);
        if (rng) {
          for (let r = rng.startRow; r <= rng.endRow; r++) {
            for (let c = rng.startColumn; c <= rng.endColumn; c++) {
              const cell = workbookData.sheets?.[sheetId]?.cellData?.[r]?.[c];
              const n = Number(cell?.v);
              if (cell?.v != null && String(cell.v).trim() !== '' && Number.isFinite(n)) {
                nums.push(n);
              }
            }
          }
        }
      } else {
        const coords = a1ToCellCoords(m[2]);
        if (coords) {
          const cell = workbookData.sheets?.[sheetId]?.cellData?.[coords.row]?.[coords.col];
          const n = Number(cell?.v);
          if (cell?.v != null && String(cell.v).trim() !== '' && Number.isFinite(n)) {
            nums.push(n);
          }
        }
      }
      continue;
    }
    const lit = Number(tok);
    if (Number.isFinite(lit)) nums.push(lit);
  }
  return nums;
}

function applyDefinedNamesToExpr(expr: string, definedNames?: ISheetDefinedName[]): string {
  if (!definedNames || definedNames.length === 0) return expr;
  let next = expr;
  const sorted = [...definedNames].sort((a, b) => b.name.length - a.name.length);
  for (const dn of sorted) {
    if (!dn.name || !dn.refersTo) continue;
    const target = dn.refersTo.replace(/^=/, '').trim();
    const esc = dn.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    next = next.replace(new RegExp(`\\b${esc}\\b`, 'g'), target);
  }
  return next;
}

export function evaluateWorkbookFormulas(
  workbookData: Partial<IWorkbookData>,
  options?: {
    namedFunctions?: ISheetNamedFunction[];
    definedNames?: ISheetDefinedName[];
    externalCache?: ExternalWorkbookCacheMap;
  }
): void {
  const sheets = workbookData.sheets ?? {};
  const definedNames =
    options?.definedNames ??
    ((workbookData as Record<string, any>).definedNames as ISheetDefinedName[] | undefined);
  const namedFns = options?.namedFunctions ?? getNamedFunctions();
  const extCache = options?.externalCache ?? GLOBAL_EXTERNAL_WORKBOOK_CACHE;

  for (let pass = 0; pass < 4; pass++) {
    for (const [sid, sh] of Object.entries(sheets)) {
      if (!sh?.cellData) continue;
      const extSaved = new Map<ICellData, { v: ICellData['v']; t: ICellData['t'] }>();
      for (const rowObj of Object.values(sh.cellData)) {
        if (!rowObj) continue;
        for (const cell of Object.values(rowObj as Record<string, ICellData>)) {
          if (!cell?.f || !cell.f.trim().startsWith('=')) continue;
          let formulaToEval = cell.f;
          if (formulaToEval.includes('[')) {
            const extRes = resolveExternalWorkbookFormula(formulaToEval, extCache);
            if (extRes.directValue !== undefined) {
              cell.v = extRes.directValue as string | number;
              cell.t = typeof extRes.directValue === 'number' ? CellValueType.NUMBER : CellValueType.STRING;
              extSaved.set(cell, { v: cell.v, t: cell.t });
              continue;
            }
            formulaToEval = extRes.resolvedFormula;
          }
          const val = evaluateSingleFormulaNumericOrText(
            workbookData,
            sid,
            formulaToEval,
            namedFns,
            definedNames
          );
          if (val !== null) {
            cell.v = val;
            cell.t = typeof val === 'number' ? CellValueType.NUMBER : CellValueType.STRING;
            if (cell.f.includes('[') || typeof val === 'number') {
              extSaved.set(cell, { v: cell.v, t: cell.t });
            }
          }
        }
      }
      evaluateBasicSheetFormulas(sh.cellData, undefined, sh.mergeData);
      for (const [cell, saved] of extSaved.entries()) {
        if (
          cell.f?.includes('[') ||
          (typeof saved.v === 'number' &&
            typeof cell.v === 'string' &&
            /[A-Za-z_]\s*\(/.test(cell.v))
        ) {
          cell.v = saved.v;
          cell.t = saved.t;
        }
      }
    }
  }
}

function evaluateSingleFormulaNumericOrText(
  workbookData: Partial<IWorkbookData>,
  ownerSheetId: string,
  rawFormula: string,
  namedFns?: ISheetNamedFunction[],
  definedNames?: ISheetDefinedName[]
): number | string | null {
  let expr = expandNamedFunctionsInFormula(rawFormula, namedFns).replace(/^=/, '').trim();
  expr = applyDefinedNamesToExpr(expr, definedNames);

  // Evaluate aggregate calls (`SUM`, `AVERAGE`, `AVG`, `MIN`, `MAX`, `COUNT`)
  let aggGuard = 0;
  while (/\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(/i.test(expr) && aggGuard++ < 8) {
    expr = expr.replace(
      /\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(([^()]*)\)/gi,
      (_m, fnRaw: string, argsStr: string) => {
        const fn = fnRaw.toUpperCase();
        const nums = collectCrossSheetRangeNums(workbookData, ownerSheetId, argsStr);
        if (fn === 'COUNT') return String(nums.length);
        if (nums.length === 0) return '0';
        if (fn === 'SUM') return String(nums.reduce((a, b) => a + b, 0));
        if (fn === 'AVERAGE' || fn === 'AVG') {
          return String(nums.reduce((a, b) => a + b, 0) / nums.length);
        }
        if (fn === 'MAX') return String(Math.max(...nums));
        if (fn === 'MIN') return String(Math.min(...nums));
        return '0';
      }
    );
  }

  // Top-level IF(cond, trueExpr, falseExpr) support for nested formulas
  const topIfMatch = expr.match(/^IF\s*\(([\s\S]*)\)$/i);
  if (topIfMatch && findMatchingCloseParen(expr, expr.indexOf('(')) === expr.length - 1) {
    const ifParts = splitFormulaTopArgs(topIfMatch[1]);
    if (ifParts.length >= 2) {
      const condRaw = ifParts[0].trim();
      const cmpMatch = condRaw.match(/^([\s\S]+?)\s*(>=|<=|<>|!=|==|=|>|<)\s*([\s\S]+)$/);
      if (cmpMatch) {
        const lv = Number(
          evaluateSingleFormulaNumericOrText(workbookData, ownerSheetId, `=${cmpMatch[1]}`, namedFns, definedNames)
        );
        const rv = Number(
          evaluateSingleFormulaNumericOrText(workbookData, ownerSheetId, `=${cmpMatch[3]}`, namedFns, definedNames)
        );
        const op = cmpMatch[2];
        if (Number.isFinite(lv) && Number.isFinite(rv)) {
          const ok =
            op === '>'
              ? lv > rv
              : op === '>='
                ? lv >= rv
                : op === '<'
                  ? lv < rv
                  : op === '<='
                    ? lv <= rv
                    : op === '=' || op === '=='
                      ? lv === rv
                      : lv !== rv;
          const chosen = (ok ? ifParts[1] : (ifParts[2] ?? '0')).trim();
          if (
            (chosen.startsWith('"') && chosen.endsWith('"')) ||
            (chosen.startsWith("'") && chosen.endsWith("'"))
          ) {
            return chosen.slice(1, -1);
          }
          return evaluateSingleFormulaNumericOrText(
            workbookData,
            ownerSheetId,
            `=${chosen}`,
            namedFns,
            definedNames
          );
        }
      }
    }
  }

  // Evaluate math functions (`ABS`, `SQRT`, `EXP`, `LN`, `POWER`, `ROUND`) supporting nested parens in args
  let mathGuard = 0;
  while (/\b(ABS|SQRT|EXP|LN|POWER|ROUND)\s*\(/i.test(expr) && mathGuard++ < 8) {
    const fnMatch = /\b(ABS|SQRT|EXP|LN|POWER|ROUND)\s*\(/i.exec(expr);
    if (!fnMatch) break;
    const openParen = expr.indexOf('(', fnMatch.index);
    const closeParen = openParen >= 0 ? findMatchingCloseParen(expr, openParen) : -1;
    if (closeParen < 0) break;
    const fn = fnMatch[1].toUpperCase();
    const argsStr = expr.slice(openParen + 1, closeParen);
    const parts = splitFormulaTopArgs(argsStr).map((p) =>
      evaluateSingleFormulaNumericOrText(workbookData, ownerSheetId, `=${p}`, namedFns, definedNames)
    );
    const a = Number(parts[0]);
    if (!Number.isFinite(a)) break;
    let rep = '';
    if (fn === 'ABS') rep = String(Math.abs(a));
    else if (fn === 'SQRT') rep = String(a >= 0 ? Math.sqrt(a) : 0);
    else if (fn === 'EXP') rep = String(Math.exp(a));
    else if (fn === 'LN') rep = String(a > 0 ? Math.log(a) : 0);
    else if (fn === 'POWER') {
      const b = Number(parts[1] ?? 1);
      rep = String(a ** (Number.isFinite(b) ? b : 1));
    } else if (fn === 'ROUND') {
      const digits = Math.max(0, Math.min(8, Number(parts[1] ?? 0)));
      const factor = 10 ** digits;
      rep = String(Math.round(a * factor) / factor);
    } else {
      break;
    }
    expr = expr.slice(0, fnMatch.index) + rep + expr.slice(closeParen + 1);
  }

  // Replace cross-sheet & local scalar cell references
  const withRefs = expr.replace(
    /(?:('(?:[^']|'')+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]+\$?\d+)(?!\s*\()/g,
    (full, sheetQual: string | undefined, cellRef: string) => {
      const upper = cellRef.replace(/\$/g, '').toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') return full;
      const { sheetId } = resolveSheetIdByNameOrId(workbookData, sheetQual, ownerSheetId);
      const coords = a1ToCellCoords(cellRef);
      if (!coords) return '0';
      return String(getNumericFromWorkbook(workbookData, sheetId, coords.row, coords.col));
    }
  );

  // Support `^` exponentiation before arithmetic evaluation
  let withPow = withRefs;
  let powGuard = 0;
  while (withPow.includes('^') && powGuard++ < 6) {
    withPow = withPow.replace(
      /(-?\d+(?:\.\d+)?)\s*\^\s*(-?\d+(?:\.\d+)?)/,
      (_m, baseStr, expStr) => String(Number(baseStr) ** Number(expStr))
    );
  }

  const num = evaluateSafeArithmetic(withPow);
  if (num !== null && Number.isFinite(num)) {
    return Math.round(num * 1e8) / 1e8;
  }
  return null;
}

/**
 * Produces an ordered step-by-step formula evaluation trace from raw formula -> expanded named functions
 * -> resolved functions -> substituted cell references -> reduced sub-expressions -> final value!
 */
export function evaluateFormulaSteps(
  workbookData: Partial<IWorkbookData>,
  sheetId: string,
  row: number,
  col: number,
  options?: {
    namedFunctions?: ISheetNamedFunction[];
    definedNames?: ISheetDefinedName[];
  }
): string[] {
  const working = Tools.deepClone(workbookData);
  evaluateWorkbookFormulas(working, options);

  const cell = working.sheets?.[sheetId]?.cellData?.[row]?.[col];
  if (!cell?.f) {
    return [String(cell?.v ?? '')];
  }

  const steps: string[] = [];
  const pushStep = (s: string) => {
    if (steps[steps.length - 1] !== s) steps.push(s);
  };

  const rawFormula = cell.f.trim();
  pushStep(rawFormula);

  const expandedLambda = expandNamedFunctionsInFormula(rawFormula, options?.namedFunctions);
  pushStep(expandedLambda);

  const definedNames =
    options?.definedNames ??
    ((working as Record<string, any>).definedNames as ISheetDefinedName[] | undefined);
  let cur = applyDefinedNamesToExpr(expandedLambda.replace(/^=/, '').trim(), definedNames);
  pushStep(`=${cur}`);

  // Step: Reduce aggregate functions (`SUM`, `AVERAGE`, etc.)
  const afterAgg = cur.replace(
    /\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(([^()]*)\)/gi,
    (_m, fnRaw: string, argsStr: string) => {
      const fn = fnRaw.toUpperCase();
      const nums = collectCrossSheetRangeNums(working, sheetId, argsStr);
      if (fn === 'COUNT') return String(nums.length);
      if (nums.length === 0) return '0';
      if (fn === 'SUM') return String(nums.reduce((a, b) => a + b, 0));
      if (fn === 'AVERAGE' || fn === 'AVG') {
        return String(nums.reduce((a, b) => a + b, 0) / nums.length);
      }
      if (fn === 'MAX') return String(Math.max(...nums));
      if (fn === 'MIN') return String(Math.min(...nums));
      return '0';
    }
  );
  if (afterAgg !== cur) {
    cur = afterAgg;
    pushStep(`=${cur}`);
  }

  // Step: Substitute scalar cell references with concrete values
  const afterRefs = cur.replace(
    /(?:('(?:[^']|'')+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]+\$?\d+)(?!\s*\()/g,
    (full, sheetQual: string | undefined, cellRef: string) => {
      const upper = cellRef.replace(/\$/g, '').toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') return full;
      const { sheetId: targetSid } = resolveSheetIdByNameOrId(working, sheetQual, sheetId);
      const coords = a1ToCellCoords(cellRef);
      if (!coords) return '0';
      return String(getNumericFromWorkbook(working, targetSid, coords.row, coords.col));
    }
  );
  if (afterRefs !== cur) {
    cur = afterRefs;
    pushStep(`=${cur}`);
  }

  // Step: Iteratively reduce inner arithmetic parentheses & math/conditional sub-expressions (`ROUND`, `ABS`, `SQRT`, `POWER`, `IF`)
  let stepGuard = 0;
  while (stepGuard++ < 16) {
    // First reduce any pure arithmetic parentheses `(120+180)` -> `300` not immediately preceded by a function identifier
    const nextParen = cur.replace(/(?<![A-Za-z0-9_])\(([^()]+)\)/, (full, inner: string) => {
      const subVal = evaluateSafeArithmetic(inner);
      return subVal !== null ? String(Math.round(subVal * 1e6) / 1e6) : full;
    });
    if (nextParen !== cur) {
      cur = nextParen;
      pushStep(`=${cur}`);
      continue;
    }

    const nextFn = cur.replace(
      /\b(ROUND|ABS|SQRT|EXP|LN|POWER|IF)\s*\(([^()]*)\)/i,
      (full, fnRaw: string, argsStr: string) => {
        const fn = fnRaw.toUpperCase();
        const parts = splitFormulaTopArgs(argsStr).map((p) => p.trim());
        if (fn === 'IF' && parts.length >= 2) {
          const condMatch = parts[0].match(
            /^(-?\d+(?:\.\d+)?)\s*(>=|<=|<>|!=|==|=|>|<)\s*(-?\d+(?:\.\d+)?)$/
          );
          let condBool: boolean | null = null;
          if (condMatch) {
            const lv = Number(condMatch[1]);
            const op = condMatch[2];
            const rv = Number(condMatch[3]);
            condBool =
              op === '>'
                ? lv > rv
                : op === '>='
                  ? lv >= rv
                  : op === '<'
                    ? lv < rv
                    : op === '<='
                      ? lv <= rv
                      : op === '=' || op === '=='
                        ? lv === rv
                        : lv !== rv;
          } else {
            const numCond = evaluateSafeArithmetic(parts[0]);
            if (numCond !== null) condBool = numCond !== 0;
          }
          if (condBool !== null) {
            return condBool ? parts[1] : (parts[2] ?? '0');
          }
          return full;
        }
        const a = evaluateSafeArithmetic(parts[0] ?? '');
        if (a === null) return full;
        if (fn === 'ABS') return String(Math.abs(a));
        if (fn === 'SQRT') return String(a >= 0 ? Math.round(Math.sqrt(a) * 1e6) / 1e6 : 0);
        if (fn === 'EXP') return String(Math.round(Math.exp(a) * 1e6) / 1e6);
        if (fn === 'LN') return String(a > 0 ? Math.round(Math.log(a) * 1e6) / 1e6 : 0);
        if (fn === 'POWER') {
          const b = evaluateSafeArithmetic(parts[1] ?? '1') ?? 1;
          return String(Math.round(a ** b * 1e6) / 1e6);
        }
        if (fn === 'ROUND') {
          const digits = Math.max(
            0,
            Math.min(8, Math.round(evaluateSafeArithmetic(parts[1] ?? '0') ?? 0))
          );
          const factor = 10 ** digits;
          return String(Math.round(a * factor) / factor);
        }
        return full;
      }
    );
    if (nextFn !== cur) {
      cur = nextFn;
      pushStep(`=${cur}`);
      continue;
    }
    break;
  }

  const reducedNum = evaluateSafeArithmetic(cur);
  const finalVal =
    reducedNum !== null && Number.isFinite(reducedNum)
      ? Math.round(reducedNum * 1e8) / 1e8
      : cell.v;
  if (finalVal !== null && finalVal !== undefined) {
    pushStep(String(finalVal));
  }

  return steps;
}

/**
 * Evaluates live Watch Window entries across multiple worksheets.
 */
export function buildWatchWindowSnapshot(
  workbookData: Partial<IWorkbookData>,
  watchItems: ISheetWatchItem[]
): ISheetWatchSnapshotItem[] {
  const working = Tools.deepClone(workbookData);
  evaluateWorkbookFormulas(working);

  return watchItems.map((item) => {
    const sh = working.sheets?.[item.sheetId];
    const cell = sh?.cellData?.[item.row]?.[item.col];
    return {
      id: item.id,
      sheetId: item.sheetId,
      sheetName: sh?.name || item.sheetId,
      cellRef: item.cellRef || cellCoordsToA1(item.row, item.col),
      formula: cell?.f ?? '',
      value: cell?.v ?? null,
    };
  });
}

function normalizeExternalSheetValues(input: ExternalSheetValuesInput): Record<string, unknown> {
  if (Array.isArray(input)) {
    const out: Record<string, unknown> = {};
    input.forEach((rowArr, r) => {
      if (!Array.isArray(rowArr)) return;
      rowArr.forEach((val, c) => {
        out[cellCoordsToA1(r, c)] = val;
      });
    });
    return out;
  }

  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(input ?? {})) {
    if (/^\$?[A-Za-z]+\$?\d+$/.test(k)) {
      out[k.replace(/\$/g, '').toUpperCase()] =
        v && typeof v === 'object' && 'v' in (v as Record<string, unknown>)
          ? (v as ICellData).v
          : v;
    } else if (!Number.isNaN(Number(k)) && v && typeof v === 'object') {
      const r = Number(k);
      for (const [ck, cell] of Object.entries(v as Record<string, any>)) {
        const c = Number(ck);
        if (!Number.isNaN(c)) {
          out[cellCoordsToA1(r, c)] =
            cell && typeof cell === 'object' && 'v' in cell ? cell.v : cell;
        }
      }
    }
  }
  return out;
}

export function setExternalWorkbookCache(
  bookName: string,
  sheetValuesMap: Record<string, ExternalSheetValuesInput>,
  targetCache: ExternalWorkbookCacheMap = GLOBAL_EXTERNAL_WORKBOOK_CACHE
): ExternalWorkbookCacheMap {
  const cleanBook = bookName.trim();
  const normalizedSheets: Record<string, Record<string, unknown>> = {};
  for (const [sheetName, rawSheet] of Object.entries(sheetValuesMap ?? {})) {
    normalizedSheets[sheetName.trim()] = normalizeExternalSheetValues(rawSheet);
  }
  targetCache[cleanBook] = normalizedSheets;
  return targetCache;
}

export function getExternalWorkbookCache(): ExternalWorkbookCacheMap {
  return GLOBAL_EXTERNAL_WORKBOOK_CACHE;
}

function lookupExternalCellValue(
  cache: ExternalWorkbookCacheMap,
  bookName: string,
  sheetName: string,
  cellRef: string
): unknown {
  const book =
    cache[bookName] ??
    Object.entries(cache).find(([k]) => k.toLowerCase() === bookName.toLowerCase())?.[1];
  if (!book) return undefined;
  const sheet =
    book[sheetName] ??
    Object.entries(book).find(([k]) => k.toLowerCase() === sheetName.toLowerCase())?.[1];
  if (!sheet) return undefined;
  const cleanRef = cellRef.replace(/\$/g, '').toUpperCase();
  return sheet[cleanRef];
}

function collectExternalRangeNumbers(
  cache: ExternalWorkbookCacheMap,
  bookName: string,
  sheetName: string,
  rangeRef: string
): number[] {
  const rng = parseA1Range(rangeRef);
  if (!rng) {
    const single = Number(lookupExternalCellValue(cache, bookName, sheetName, rangeRef));
    return Number.isFinite(single) ? [single] : [];
  }
  const nums: number[] = [];
  for (let r = rng.startRow; r <= rng.endRow; r++) {
    for (let c = rng.startColumn; c <= rng.endColumn; c++) {
      const v = lookupExternalCellValue(cache, bookName, sheetName, cellCoordsToA1(r, c));
      const n = Number(v);
      if (v !== undefined && v !== null && String(v).trim() !== '' && Number.isFinite(n)) {
        nums.push(n);
      }
    }
  }
  return nums;
}

/**
 * Resolves external workbook link syntax (`='[Budget2026.xlsx]Sheet1'!C5`,
 * `='C:\Data\[Budget2026.xlsx]Sheet1'!SUM(C2:C5)`, or `=SUM('[Budget2026.xlsx]Sheet1'!C2:C5)`)
 * against `cache`.
 */
export function resolveExternalWorkbookFormula(
  formula: string,
  cache: ExternalWorkbookCacheMap = GLOBAL_EXTERNAL_WORKBOOK_CACHE
): { resolvedFormula: string; directValue?: unknown } {
  if (!formula || !formula.includes('[')) return { resolvedFormula: formula };

  let expr = formula.trim();

  // Pattern A: `'path\[Book.xlsx]Sheet'!AGG(C2:C5)`
  expr = expr.replace(
    /'?(?:[^'!\[]*?)?\[([^\]]+)\]([^'!]+)'?!\s*(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(\s*(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)\s*\)/gi,
    (_m, book: string, sheet: string, fnRaw: string, rangeStr: string) => {
      const nums = collectExternalRangeNumbers(cache, book.trim(), sheet.trim(), rangeStr);
      const fn = fnRaw.toUpperCase();
      if (fn === 'COUNT') return String(nums.length);
      if (nums.length === 0) return '0';
      if (fn === 'SUM') return String(nums.reduce((a, b) => a + b, 0));
      if (fn === 'AVERAGE' || fn === 'AVG') return String(nums.reduce((a, b) => a + b, 0) / nums.length);
      if (fn === 'MAX') return String(Math.max(...nums));
      if (fn === 'MIN') return String(Math.min(...nums));
      return '0';
    }
  );

  // Pattern B: `AGG('path\[Book.xlsx]Sheet'!C2:C5)`
  expr = expr.replace(
    /\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(\s*'?(?:[^'!\[]*?)?\[([^\]]+)\]([^'!]+)'?!(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)\s*\)/gi,
    (_m, fnRaw: string, book: string, sheet: string, rangeStr: string) => {
      const nums = collectExternalRangeNumbers(cache, book.trim(), sheet.trim(), rangeStr);
      const fn = fnRaw.toUpperCase();
      if (fn === 'COUNT') return String(nums.length);
      if (nums.length === 0) return '0';
      if (fn === 'SUM') return String(nums.reduce((a, b) => a + b, 0));
      if (fn === 'AVERAGE' || fn === 'AVG') return String(nums.reduce((a, b) => a + b, 0) / nums.length);
      if (fn === 'MAX') return String(Math.max(...nums));
      if (fn === 'MIN') return String(Math.min(...nums));
      return '0';
    }
  );

  // Exact single-cell external link (preserves non-numeric strings too!)
  const singleMatch = expr.match(
    /^=\s*'?(?:[^'!\[]*?)?\[([^\]]+)\]([^'!]+)'?!(\$?[A-Za-z]+\$?\d+)\s*$/
  );
  if (singleMatch) {
    const val = lookupExternalCellValue(
      cache,
      singleMatch[1].trim(),
      singleMatch[2].trim(),
      singleMatch[3]
    );
    if (val !== undefined) {
      return {
        resolvedFormula: typeof val === 'number' ? `=${val}` : `="${String(val).replace(/"/g, '""')}"`,
        directValue: val,
      };
    }
  }

  // Pattern C: inline scalar external references inside arithmetic formulas
  expr = expr.replace(
    /'?(?:[^'!\[]*?)?\[([^\]]+)\]([^'!]+)'?!(\$?[A-Za-z]+\$?\d+)/g,
    (full, book: string, sheet: string, cellRef: string) => {
      const val = lookupExternalCellValue(cache, book.trim(), sheet.trim(), cellRef);
      if (val === undefined) return full;
      const num = Number(val);
      return Number.isFinite(num) ? String(num) : `"${String(val).replace(/"/g, '""')}"`;
    }
  );

  return { resolvedFormula: expr };
}

/**
 * Resolves cached external workbook links (`[Book.xlsx]Sheet!Ref`) across all worksheets in `workbookData`.
 */
export function resolveExternalWorkbookLinks(
  workbookData: IWorkbookData,
  cache: ExternalWorkbookCacheMap = GLOBAL_EXTERNAL_WORKBOOK_CACHE
): IWorkbookData {
  const nextWb = Tools.deepClone(workbookData);
  for (const [sid, sh] of Object.entries(nextWb.sheets ?? {})) {
    if (!sh?.cellData) continue;
    for (const rowObj of Object.values(sh.cellData)) {
      if (!rowObj) continue;
      for (const cell of Object.values(rowObj as Record<string, ICellData>)) {
        if (!cell?.f || !cell.f.includes('[')) continue;
        const { resolvedFormula, directValue } = resolveExternalWorkbookFormula(cell.f, cache);
        cell.custom = {
          ...((cell.custom as Record<string, unknown> | undefined) ?? {}),
          yudaoExternalFormula: cell.f,
        };
        if (directValue !== undefined) {
          cell.v = directValue as string | number;
          cell.t = typeof directValue === 'number' ? CellValueType.NUMBER : CellValueType.STRING;
        } else {
          const evaluated = evaluateSingleFormulaNumericOrText(nextWb, sid, resolvedFormula);
          if (evaluated !== null) {
            cell.v = evaluated;
            cell.t = typeof evaluated === 'number' ? CellValueType.NUMBER : CellValueType.STRING;
          }
        }
      }
    }
  }
  evaluateWorkbookFormulas(nextWb, { externalCache: cache });
  return nextWb;
}

function parseQualifiedCellRef(
  rawRef: string,
  defaultSheetId: string,
  workbookData: Partial<IWorkbookData>
): { sheetId: string; row: number; col: number } | null {
  const bangIdx = rawRef.indexOf('!');
  let sheetId = defaultSheetId;
  let cellPart = rawRef.trim();
  if (bangIdx > 0) {
    sheetId = resolveSheetIdByNameOrId(workbookData, rawRef.slice(0, bangIdx), defaultSheetId).sheetId;
    cellPart = rawRef.slice(bangIdx + 1);
  }
  const coords = a1ToCellCoords(cellPart);
  if (!coords) return null;
  return { sheetId, row: coords.row, col: coords.col };
}

/**
 * Pure numerical Goal Seek solver (Secant method + bracketed Bisection fallback).
 * Solves for `variableCell` numeric input so `targetCell` formula reaches `targetValue`.
 */
export function goalSeekWorkbookData(
  workbookData: IWorkbookData,
  options: ISheetGoalSeekOptions
): { nextWorkbook: IWorkbookData; result: ISheetGoalSeekResult } {
  const working = Tools.deepClone(workbookData);
  const defaultSid =
    options.sheetId ?? working.sheetOrder?.[0] ?? Object.keys(working.sheets ?? {})[0] ?? 'sheet-1';
  const targetLoc = parseQualifiedCellRef(options.targetCell, defaultSid, working);
  const varLoc = parseQualifiedCellRef(options.variableCell, defaultSid, working);

  if (!targetLoc || !varLoc) {
    return {
      nextWorkbook: working,
      result: {
        converged: false,
        solution: Number.NaN,
        achievedValue: Number.NaN,
        error: Number.POSITIVE_INFINITY,
        iterations: 0,
      },
    };
  }

  const maxIter = Math.max(8, options.maxIterations ?? 100);
  const tol = Math.max(1e-10, options.tolerance ?? 1e-6);

  const evalAt = (x: number): number => {
    const sh = working.sheets[varLoc.sheetId];
    if (!sh) return Number.NaN;
    sh.cellData = sh.cellData ?? {};
    sh.cellData[varLoc.row] = sh.cellData[varLoc.row] ?? {};
    sh.cellData[varLoc.row][varLoc.col] = {
      ...(sh.cellData[varLoc.row][varLoc.col] ?? {}),
      v: x,
      t: CellValueType.NUMBER,
    };
    evaluateWorkbookFormulas(working);
    const out = Number(working.sheets[targetLoc.sheetId]?.cellData?.[targetLoc.row]?.[targetLoc.col]?.v);
    return Number.isFinite(out) ? out : Number.NaN;
  };

  const initialRaw = Number(
    working.sheets[varLoc.sheetId]?.cellData?.[varLoc.row]?.[varLoc.col]?.v ?? 0
  );
  let x0 = Number.isFinite(initialRaw) ? initialRaw : 0;
  let y0 = evalAt(x0) - options.targetValue;
  let iterations = 1;

  if (Math.abs(y0) <= tol) {
    return {
      nextWorkbook: working,
      result: {
        converged: true,
        solution: x0,
        achievedValue: y0 + options.targetValue,
        error: Math.abs(y0),
        iterations,
      },
    };
  }

  let x1 = x0 === 0 ? 1 : x0 * 1.05;
  let y1 = evalAt(x1) - options.targetValue;
  iterations++;

  // Phase 1: Secant iterations
  for (let it = 0; it < maxIter && Math.abs(y1) > tol; it++) {
    const denom = y1 - y0;
    if (!Number.isFinite(denom) || Math.abs(denom) < 1e-13) break;
    const xNext = x1 - (y1 * (x1 - x0)) / denom;
    if (!Number.isFinite(xNext) || Math.abs(xNext) > 1e12) break;
    x0 = x1;
    y0 = y1;
    x1 = xNext;
    y1 = evalAt(x1) - options.targetValue;
    iterations++;
  }

  // Phase 2: Bracketed Bisection fallback if Secant did not converge
  if (!Number.isFinite(y1) || Math.abs(y1) > tol) {
    const brackets: Array<[number, number]> = [
      [-10, 10],
      [-100, 100],
      [-10000, 10000],
      [-1000000, 1000000],
    ];
    for (const [loInit, hiInit] of brackets) {
      let lo = loInit;
      let hi = hiInit;
      let fLo = evalAt(lo) - options.targetValue;
      let fHi = evalAt(hi) - options.targetValue;
      iterations += 2;
      if (Number.isFinite(fLo) && Number.isFinite(fHi) && fLo * fHi <= 0) {
        for (let b = 0; b < maxIter; b++) {
          const mid = (lo + hi) / 2;
          const fMid = evalAt(mid) - options.targetValue;
          iterations++;
          x1 = mid;
          y1 = fMid;
          if (!Number.isFinite(fMid) || Math.abs(fMid) <= tol || Math.abs(hi - lo) <= tol * 0.1) {
            break;
          }
          if (fLo * fMid <= 0) {
            hi = mid;
            fHi = fMid;
          } else {
            lo = mid;
            fLo = fMid;
          }
        }
        break;
      }
    }
  }

  const roundedSolution = Math.round(x1 * 1e6) / 1e6;
  const finalAchieved = evalAt(roundedSolution);
  const finalErr = Math.abs(finalAchieved - options.targetValue);

  return {
    nextWorkbook: working,
    result: {
      converged: Number.isFinite(finalErr) && finalErr <= Math.max(tol * 10, 1e-4),
      solution: roundedSolution,
      achievedValue: finalAchieved,
      error: finalErr,
      iterations,
    },
  };
}

/**
 * Solves Goal Seek on either an `FEnterpriseWorkbook` instance (with full Undo/Redo support)
 * or a plain `IWorkbookData` snapshot!
 */
export function goalSeek(
  workbookOrSnapshot:
    | IWorkbookData
    | {
        save: () => IWorkbookData;
        goalSeek?: (opts: ISheetGoalSeekOptions) => ISheetGoalSeekResult;
      },
  options: ISheetGoalSeekOptions
): ISheetGoalSeekResult {
  if (
    workbookOrSnapshot &&
    typeof (workbookOrSnapshot as { goalSeek?: unknown }).goalSeek === 'function'
  ) {
    return (workbookOrSnapshot as { goalSeek: (o: ISheetGoalSeekOptions) => ISheetGoalSeekResult }).goalSeek(
      options
    );
  }
  const snap =
    typeof (workbookOrSnapshot as { save?: () => IWorkbookData }).save === 'function'
      ? (workbookOrSnapshot as { save: () => IWorkbookData }).save()
      : (workbookOrSnapshot as IWorkbookData);
  const { nextWorkbook, result } = goalSeekWorkbookData(snap, options);
  if (snap && snap.sheets) {
    snap.sheets = nextWorkbook.sheets;
  }
  return result;
}

export interface IWhatIfDataTableOptions {
  sheetId?: string;
  /** Result formula cell reference, e.g. `'B6'` */
  resultCell: string;
  /** 1-var or 2-var row variable cell reference, e.g. `'B2'` */
  rowInputCell?: string;
  rowInputValues?: number[];
  /** 1-var or 2-var column variable cell reference, e.g. `'B3'` */
  colInputCell?: string;
  colInputValues?: number[];
}

export interface IWhatIfDataTableResult {
  mode: '1var' | '2var';
  rowInputValues: number[];
  colInputValues: number[];
  /** Computed sensitivity matrix: `[colValIdx][rowValIdx]` for 2-var, or `[0][valIdx]` / `[valIdx][0]` for 1-var */
  values: number[][];
}

/**
 * Computes 1-variable and 2-variable What-If Data Table sensitivity grids without mutating the source workbook.
 */
export function computeWhatIfDataTable(
  workbookData: IWorkbookData,
  options: IWhatIfDataTableOptions
): IWhatIfDataTableResult {
  const baseSnap = Tools.deepClone(workbookData);
  const defaultSid =
    options.sheetId ?? baseSnap.sheetOrder?.[0] ?? Object.keys(baseSnap.sheets ?? {})[0] ?? 'sheet-1';
  const resLoc = parseQualifiedCellRef(options.resultCell, defaultSid, baseSnap);
  const rowVarLoc = options.rowInputCell
    ? parseQualifiedCellRef(options.rowInputCell, defaultSid, baseSnap)
    : null;
  const colVarLoc = options.colInputCell
    ? parseQualifiedCellRef(options.colInputCell, defaultSid, baseSnap)
    : null;

  const rVals = options.rowInputValues ?? [];
  const cVals = options.colInputValues ?? [];

  const evalWithOverrides = (pairs: Array<{ loc: { sheetId: string; row: number; col: number }; val: number }>) => {
    const sim = Tools.deepClone(baseSnap);
    for (const p of pairs) {
      const sh = sim.sheets[p.loc.sheetId];
      if (!sh) continue;
      sh.cellData = sh.cellData ?? {};
      sh.cellData[p.loc.row] = sh.cellData[p.loc.row] ?? {};
      sh.cellData[p.loc.row][p.loc.col] = {
        ...(sh.cellData[p.loc.row][p.loc.col] ?? {}),
        v: p.val,
        t: CellValueType.NUMBER,
      };
    }
    evaluateWorkbookFormulas(sim);
    if (!resLoc) return 0;
    const v = Number(sim.sheets[resLoc.sheetId]?.cellData?.[resLoc.row]?.[resLoc.col]?.v ?? 0);
    return Number.isFinite(v) ? Math.round(v * 10000) / 10000 : 0;
  };

  if (rowVarLoc && colVarLoc && rVals.length > 0 && cVals.length > 0) {
    const matrix: number[][] = cVals.map((cv) =>
      rVals.map((rv) =>
        evalWithOverrides([
          { loc: colVarLoc, val: cv },
          { loc: rowVarLoc, val: rv },
        ])
      )
    );
    return {
      mode: '2var',
      rowInputValues: [...rVals],
      colInputValues: [...cVals],
      values: matrix,
    };
  }

  if (colVarLoc && cVals.length > 0) {
    const colVector = cVals.map((cv) => [evalWithOverrides([{ loc: colVarLoc, val: cv }])]);
    return {
      mode: '1var',
      rowInputValues: [],
      colInputValues: [...cVals],
      values: colVector,
    };
  }

  if (rowVarLoc && rVals.length > 0) {
    const rowVector = [rVals.map((rv) => evalWithOverrides([{ loc: rowVarLoc, val: rv }]))];
    return {
      mode: '1var',
      rowInputValues: [...rVals],
      colInputValues: [],
      values: rowVector,
    };
  }

  return {
    mode: '1var',
    rowInputValues: [],
    colInputValues: [],
    values: [],
  };
}

/**
 * Applies a What-If Scenario (`cells: Record<string, number | string>`) onto `workbookData` and recomputes formulas.
 */
export function applyScenarioToWorkbookData(
  workbookData: IWorkbookData,
  scenario: ISheetWhatIfScenario
): IWorkbookData {
  const nextWb = Tools.deepClone(workbookData);
  const sh = nextWb.sheets?.[scenario.sheetId];
  if (!sh) return nextWb;
  sh.cellData = sh.cellData ?? {};

  for (const [ref, val] of Object.entries(scenario.cells ?? {})) {
    const coords = a1ToCellCoords(ref);
    if (!coords) continue;
    sh.cellData[coords.row] = sh.cellData[coords.row] ?? {};
    sh.cellData[coords.row][coords.col] = {
      ...(sh.cellData[coords.row][coords.col] ?? {}),
      v: val,
      t: typeof val === 'number' ? CellValueType.NUMBER : CellValueType.STRING,
    };
  }

  evaluateWorkbookFormulas(nextWb);
  return nextWb;
}

const GLOBAL_WATCH_ITEMS: ISheetWatchItem[] = [];
const GLOBAL_SCENARIOS: ISheetWhatIfScenario[] = [];

export function addWatchCell(
  sheetId: string,
  row: number,
  col: number,
  list: ISheetWatchItem[] = GLOBAL_WATCH_ITEMS
): ISheetWatchItem {
  const cellRef = cellCoordsToA1(row, col);
  const existing = list.find((w) => w.sheetId === sheetId && w.row === row && w.col === col);
  if (existing) return existing;
  const item: ISheetWatchItem = {
    id: `watch_${sheetId}_${row}_${col}`,
    sheetId,
    row,
    col,
    cellRef,
  };
  list.push(item);
  return item;
}

export function removeWatchCell(
  watchId: string,
  list: ISheetWatchItem[] = GLOBAL_WATCH_ITEMS
): boolean {
  const idx = list.findIndex((w) => w.id === watchId);
  if (idx < 0) return false;
  list.splice(idx, 1);
  return true;
}

export function getWatchWindowSnapshot(
  workbookData: Partial<IWorkbookData>,
  list: ISheetWatchItem[] = GLOBAL_WATCH_ITEMS
): ISheetWatchSnapshotItem[] {
  return buildWatchWindowSnapshot(workbookData, list);
}

export function saveScenario(
  scenario: ISheetWhatIfScenario,
  list: ISheetWhatIfScenario[] = GLOBAL_SCENARIOS
): ISheetWhatIfScenario {
  const cloned = Tools.deepClone(scenario);
  const idx = list.findIndex((s) => s.id === cloned.id);
  if (idx >= 0) list[idx] = cloned;
  else list.push(cloned);
  return cloned;
}

export function getScenarios(
  sheetId?: string,
  list: ISheetWhatIfScenario[] = GLOBAL_SCENARIOS
): ISheetWhatIfScenario[] {
  const all = [...list];
  return sheetId ? all.filter((s) => s.sheetId === sheetId) : all;
}

export function applyScenario(
  workbookData: IWorkbookData,
  scenarioOrId: string | ISheetWhatIfScenario,
  list: ISheetWhatIfScenario[] = GLOBAL_SCENARIOS
): IWorkbookData {
  const sc =
    typeof scenarioOrId === 'string'
      ? list.find((s) => s.id === scenarioOrId || s.name === scenarioOrId)
      : scenarioOrId;
  if (!sc) return Tools.deepClone(workbookData);
  return applyScenarioToWorkbookData(workbookData, sc);
}
