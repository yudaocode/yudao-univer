import type { ICellData, IDocumentData, IWorkbookData, IWorksheetData } from '@univerjs/core';
import { listDocTables } from '@yudao/univer-docs';
import type { IPdfTableElement, IPdfUnitData } from '@yudao/univer-pdfs';
import {
  a1ToCellCoords,
  evaluateBasicSheetFormulas,
  evaluateSafeArithmetic,
  parseA1Range,
  splitFormulaTopArgs,
} from '@yudao/univer-sheets';
import { deepCloneSnapshot, extractDocParagraphs } from './history-compare';
import type { DesignerType } from './types';

export type EmbedSurfaceType = 'doc-block' | 'sheet-float' | 'sheet-tab';

export interface IEmbedRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface ICreateEmbedOptions {
  id?: string;
  hostUnitId: string;
  surface: EmbedSurfaceType;
  targetUnitId: string;
  targetUnitType: DesignerType;
  displayTarget?: string;
  formula?: string;
  rect?: IEmbedRect;
  onUpdate?: (event: IEmbedUpdateEvent) => void;
}

export interface IEmbedResolvedPreview {
  targetUnitId: string;
  targetUnitType: DesignerType;
  displayTarget?: string;
  value?: unknown;
  grid?: unknown[][];
  excerpt?: string;
  elementCount?: number;
}

export interface IEmbedRecord {
  id: string;
  hostUnitId: string;
  surface: EmbedSurfaceType;
  targetUnitId: string;
  targetUnitType: DesignerType;
  displayTarget?: string;
  formula?: string;
  rect?: IEmbedRect;
  refreshCount: number;
  updatedAt: string;
  resolvedPreview: IEmbedResolvedPreview;
}

export interface IEmbedUpdateEvent {
  embedId: string;
  hostUnitId: string;
  targetUnitId: string;
  surface: EmbedSurfaceType;
  refreshCount: number;
  updatedAt: string;
  resolvedPreview: IEmbedResolvedPreview;
}

export interface IRegisteredEmbedUnit {
  unitId: string;
  unitType: DesignerType;
  name?: string;
  revision: number;
  snapshot: unknown;
}

export interface IEmbedRegistry {
  registerUnit(
    unitId: string,
    unitType: DesignerType,
    snapshot: unknown,
    options?: { alias?: string }
  ): IRegisteredEmbedUnit;
  updateUnitSnapshot(unitId: string, nextSnapshot: unknown): IRegisteredEmbedUnit;
  getUnit(unitIdOrName: string): IRegisteredEmbedUnit | undefined;
  listUnits(): IRegisteredEmbedUnit[];
  createEmbed(options: ICreateEmbedOptions): IEmbedRecord;
  getEmbed(embedId: string): IEmbedRecord | undefined;
  listEmbeds(hostUnitId?: string): IEmbedRecord[];
  removeEmbed(embedId: string): boolean;
  subscribeHost(hostUnitId: string, listener: (event: IEmbedUpdateEvent) => void): () => void;
  onEmbedUpdate(listener: (event: IEmbedUpdateEvent) => void): () => void;
  evaluateCrossUnitFormula(expression: string): number | string | boolean;
}

interface IParsedExternalRef {
  unitKey: string;
  subName: string;
  refPart: string;
}

const EXTERNAL_REF_SINGLE_REGEX =
  /^(?:'\[([^\]]+)\]([^']*)'|\[([^\]]+)\]([A-Za-z0-9_\u4e00-\u9fa5.\s-]+))!(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)$/;

const INLINE_EXTERNAL_REF_GLOBAL_REGEX =
  /(?:'\[([^\]]+)\]([^']*)'|\[([^\]]+)\]([A-Za-z0-9_\u4e00-\u9fa5.]+))!(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)/g;

const FORMULA_ERROR_TOKENS = new Set([
  '#REF!',
  '#DIV/0!',
  '#VALUE!',
  '#NAME?',
  '#N/A',
  '#NUM!',
  '#SPILL!',
]);

function parseExternalReferenceToken(raw: string): IParsedExternalRef | null {
  const trimmed = raw.trim();
  const match = EXTERNAL_REF_SINGLE_REGEX.exec(trimmed);
  if (!match) return null;
  const unitKey = (match[1] ?? match[3] ?? '').trim();
  const subName = (match[2] ?? match[4] ?? '').trim();
  const refPart = (match[5] ?? '').replace(/\$/g, '').toUpperCase();
  if (!unitKey || !refPart) return null;
  return { unitKey, subName, refPart };
}

function extractReferencedUnitKeys(exprOrTarget?: string): string[] {
  if (!exprOrTarget) return [];
  const keys = new Set<string>();
  const regex = new RegExp(INLINE_EXTERNAL_REF_GLOBAL_REGEX.source, 'g');
  let m: RegExpExecArray | null;
  while ((m = regex.exec(exprOrTarget)) !== null) {
    const u = (m[1] ?? m[3] ?? '').trim();
    if (u) keys.add(u);
  }
  return Array.from(keys);
}

function inferUnitDisplayName(unitType: DesignerType, snapshot: unknown): string | undefined {
  if (!snapshot || typeof snapshot !== 'object') return undefined;
  if (unitType === 'excel') {
    return (snapshot as Partial<IWorkbookData>).name;
  }
  if (unitType === 'word') {
    return (snapshot as Partial<IDocumentData>).title;
  }
  if (unitType === 'pdf') {
    return (snapshot as Partial<IPdfUnitData>).name;
  }
  return undefined;
}

function findWorksheetInWorkbook(
  workbook: Partial<IWorkbookData>,
  subName: string
): Partial<IWorksheetData> | null {
  const sheets = workbook.sheets ?? {};
  if (!subName) {
    const firstKey = workbook.sheetOrder?.[0] ?? Object.keys(sheets)[0];
    return firstKey ? (sheets[firstKey] ?? null) : null;
  }
  if (sheets[subName]) return sheets[subName];
  for (const [key, sheet] of Object.entries(sheets)) {
    if (sheet?.id === subName || sheet?.name === subName || key === subName) {
      return sheet;
    }
  }
  return null;
}

function ensureEvaluatedSheetCellData(
  sheet: Partial<IWorksheetData>
): Record<number, Record<number, ICellData>> {
  const cloned = deepCloneSnapshot(sheet.cellData ?? {}) as Record<
    number,
    Record<number, ICellData>
  >;
  let hasUncachedFormula = false;
  for (const rowObj of Object.values(cloned)) {
    for (const cell of Object.values(rowObj ?? {})) {
      if (cell?.f && (cell.v === undefined || cell.v === null || cell.v === '')) {
        hasUncachedFormula = true;
        break;
      }
    }
    if (hasUncachedFormula) break;
  }
  if (hasUncachedFormula) {
    evaluateBasicSheetFormulas(cloned, undefined, sheet.mergeData);
  }
  return cloned;
}

export function createEmbedRegistry(): IEmbedRegistry {
  const units = new Map<string, IRegisteredEmbedUnit & { alias?: string }>();
  const embeds = new Map<
    string,
    {
      record: IEmbedRecord;
      inlineListener?: (event: IEmbedUpdateEvent) => void;
    }
  >();
  const hostListeners = new Map<string, Set<(event: IEmbedUpdateEvent) => void>>();
  const globalListeners = new Set<(event: IEmbedUpdateEvent) => void>();
  let nextEmbedSeq = 1;

  function resolveUnitByKey(
    unitIdOrName: string
  ): (IRegisteredEmbedUnit & { alias?: string }) | undefined {
    const direct = units.get(unitIdOrName);
    if (direct) return direct;
    for (const u of units.values()) {
      if (u.alias === unitIdOrName || u.name === unitIdOrName) {
        return u;
      }
    }
    return undefined;
  }

  function resolveExternalRangeValues(
    ref: IParsedExternalRef
  ): { ok: true; values: unknown[][]; flatValues: unknown[] } | { ok: false; error: string } {
    const unit = resolveUnitByKey(ref.unitKey);
    if (!unit) {
      return { ok: false, error: '#REF!' };
    }

    const parsedRange = ref.refPart.includes(':')
      ? parseA1Range(ref.refPart)
      : (() => {
          const single = a1ToCellCoords(ref.refPart);
          return single
            ? {
                startRow: single.row,
                endRow: single.row,
                startColumn: single.col,
                endColumn: single.col,
              }
            : null;
        })();

    if (!parsedRange) {
      return { ok: false, error: '#REF!' };
    }

    if (unit.unitType === 'excel') {
      const wb = unit.snapshot as Partial<IWorkbookData>;
      const sheet = findWorksheetInWorkbook(wb, ref.subName);
      if (!sheet) {
        return { ok: false, error: '#REF!' };
      }
      const cellData = ensureEvaluatedSheetCellData(sheet);
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const rawVal = cellData[r]?.[c]?.v ?? null;
          rowVals.push(rawVal);
          flat.push(rawVal);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    if (unit.unitType === 'word') {
      const doc = unit.snapshot as Partial<IDocumentData>;
      const tables = listDocTables(doc);
      const matched =
        tables.find((t, idx) => t.tableId === ref.subName || `Table${idx + 1}` === ref.subName) ??
        (!ref.subName ? tables[0] : undefined);
      if (!matched) {
        return { ok: false, error: '#REF!' };
      }
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const cellTxt = matched.rows[r]?.cellTexts?.[c] ?? null;
          const num = cellTxt !== null && cellTxt.trim() !== '' ? Number(cellTxt) : NaN;
          const val = Number.isFinite(num) ? num : cellTxt;
          rowVals.push(val);
          flat.push(val);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    if (unit.unitType === 'pdf') {
      const pdf = unit.snapshot as IPdfUnitData;
      let matchedTable: IPdfTableElement | undefined;
      for (const pageEls of Object.values(pdf.editState?.elementsByPage ?? {})) {
        for (const el of Object.values(pageEls ?? {})) {
          if (
            el.type === 'table' &&
            (!ref.subName || el.id === ref.subName || el.name === ref.subName)
          ) {
            matchedTable = el as IPdfTableElement;
            break;
          }
        }
        if (matchedTable) break;
      }
      if (!matchedTable) {
        return { ok: false, error: '#REF!' };
      }
      const rows = matchedTable.rows ?? [];
      const grid: unknown[][] = [];
      const flat: unknown[] = [];
      for (let r = parsedRange.startRow; r <= parsedRange.endRow; r++) {
        const rowVals: unknown[] = [];
        for (let c = parsedRange.startColumn; c <= parsedRange.endColumn; c++) {
          const rawStr = rows[r]?.[c] ?? null;
          const num = rawStr !== null && String(rawStr).trim() !== '' ? Number(rawStr) : NaN;
          const val = Number.isFinite(num) ? num : rawStr;
          rowVals.push(val);
          flat.push(val);
        }
        grid.push(rowVals);
      }
      return { ok: true, values: grid, flatValues: flat };
    }

    return { ok: false, error: '#REF!' };
  }

  function evaluateBodyExpression(body: string): number | string | boolean {
    const trimmed = body.trim();
    if (!trimmed) return '';
    if (FORMULA_ERROR_TOKENS.has(trimmed.toUpperCase())) {
      return trimmed.toUpperCase();
    }

    // Check top-level function call: FN(...)
    const fnMatch = /^([A-Za-z_][A-Za-z0-9_]*)\(([\s\S]*)\)$/.exec(trimmed);
    if (fnMatch) {
      // Verify matching outer parens belong to fnMatch[1]
      const openIdx = trimmed.indexOf('(');
      let depth = 0;
      let wrapsEntire = true;
      for (let i = openIdx; i < trimmed.length; i++) {
        if (trimmed[i] === '(') depth++;
        else if (trimmed[i] === ')') {
          depth--;
          if (depth === 0 && i < trimmed.length - 1) {
            wrapsEntire = false;
            break;
          }
        }
      }

      if (wrapsEntire) {
        const fnName = fnMatch[1].toUpperCase();
        const rawArgs = splitFormulaTopArgs(fnMatch[2]);

        const collectArgItems = (): { error?: string; items: unknown[] } => {
          const items: unknown[] = [];
          for (const arg of rawArgs) {
            const extRef = parseExternalReferenceToken(arg);
            if (extRef) {
              const resolved = resolveExternalRangeValues(extRef);
              if (!resolved.ok) return { error: resolved.error, items: [] };
              for (const v of resolved.flatValues) {
                if (typeof v === 'string' && FORMULA_ERROR_TOKENS.has(v.toUpperCase())) {
                  return { error: v.toUpperCase(), items: [] };
                }
                items.push(v);
              }
            } else {
              const evaluated = evaluateBodyExpression(arg);
              if (
                typeof evaluated === 'string' &&
                FORMULA_ERROR_TOKENS.has(evaluated.toUpperCase())
              ) {
                return { error: evaluated.toUpperCase(), items: [] };
              }
              items.push(evaluated);
            }
          }
          return { items };
        };

        if (
          fnName === 'SUM' ||
          fnName === 'AVG' ||
          fnName === 'AVERAGE' ||
          fnName === 'MIN' ||
          fnName === 'MAX' ||
          fnName === 'COUNT' ||
          fnName === 'COUNTA'
        ) {
          const collected = collectArgItems();
          if (collected.error) return collected.error;

          if (fnName === 'COUNTA') {
            return collected.items.filter((v) => v !== null && v !== undefined && v !== '').length;
          }

          const nums: number[] = [];
          for (const v of collected.items) {
            if (typeof v === 'number' && Number.isFinite(v)) {
              nums.push(v);
            } else if (typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v))) {
              nums.push(Number(v));
            }
          }

          if (fnName === 'COUNT') return nums.length;
          if (fnName === 'SUM') return nums.reduce((acc, n) => acc + n, 0);
          if (fnName === 'AVG' || fnName === 'AVERAGE') {
            if (nums.length === 0) return '#DIV/0!';
            return nums.reduce((acc, n) => acc + n, 0) / nums.length;
          }
          if (fnName === 'MIN') return nums.length === 0 ? 0 : Math.min(...nums);
          if (fnName === 'MAX') return nums.length === 0 ? 0 : Math.max(...nums);
        }

        if (fnName === 'ROUND' && rawArgs.length >= 1) {
          const val = evaluateBodyExpression(rawArgs[0]);
          if (typeof val === 'string' && FORMULA_ERROR_TOKENS.has(val)) return val;
          const digits = rawArgs[1] ? Number(evaluateBodyExpression(rawArgs[1])) : 0;
          const num = Number(val);
          if (!Number.isFinite(num) || !Number.isFinite(digits)) return '#VALUE!';
          const factor = 10 ** digits;
          return Math.round(num * factor) / factor;
        }

        if (fnName === 'ABS' && rawArgs.length === 1) {
          const val = evaluateBodyExpression(rawArgs[0]);
          if (typeof val === 'string' && FORMULA_ERROR_TOKENS.has(val)) return val;
          const num = Number(val);
          return Number.isFinite(num) ? Math.abs(num) : '#VALUE!';
        }
      }
    }

    // Direct single external reference: '[BudgetBook]Sheet1'!C4
    const singleRef = parseExternalReferenceToken(trimmed);
    if (singleRef && !singleRef.refPart.includes(':')) {
      const resolved = resolveExternalRangeValues(singleRef);
      if (!resolved.ok) return resolved.error;
      const val = resolved.flatValues[0];
      if (val === null || val === undefined) return 0;
      if (typeof val === 'number' || typeof val === 'boolean' || typeof val === 'string') {
        return val;
      }
      return String(val);
    }

    // Composite arithmetic containing nested function calls or inline external cell refs
    // 1. Resolve inner FN(...) calls inside arithmetic expressions
    let working = trimmed;
    const innerFnRegex = /([A-Za-z_][A-Za-z0-9_]*)\(([^()]*)\)/;
    let guard = 0;
    while (innerFnRegex.test(working) && guard++ < 32) {
      working = working.replace(innerFnRegex, (full) => {
        const subVal = evaluateBodyExpression(full);
        return String(subVal);
      });
      for (const errToken of FORMULA_ERROR_TOKENS) {
        if (working.includes(errToken)) return errToken;
      }
    }

    // 2. Replace inline external single-cell references
    let refError: string | null = null;
    working = working.replace(
      new RegExp(INLINE_EXTERNAL_REF_GLOBAL_REGEX.source, 'g'),
      (fullMatch) => {
        const parsed = parseExternalReferenceToken(fullMatch);
        if (!parsed) {
          refError = '#REF!';
          return '0';
        }
        const resolved = resolveExternalRangeValues(parsed);
        if (!resolved.ok) {
          refError = resolved.error;
          return '0';
        }
        const first = resolved.flatValues[0];
        if (typeof first === 'string' && FORMULA_ERROR_TOKENS.has(first.toUpperCase())) {
          refError = first.toUpperCase();
          return '0';
        }
        const num = first === null || first === undefined || first === '' ? 0 : Number(first);
        if (!Number.isFinite(num)) {
          refError = '#VALUE!';
          return '0';
        }
        return String(num);
      }
    );

    if (refError) return refError;

    for (const errToken of FORMULA_ERROR_TOKENS) {
      if (working.toUpperCase().includes(errToken)) return errToken;
    }

    if (/\/\s*0(?![.\d])/.test(working)) {
      return '#DIV/0!';
    }

    const arith = evaluateSafeArithmetic(working);
    if (arith !== null) {
      return Number.isFinite(arith) ? arith : '#DIV/0!';
    }

    if (
      (working.startsWith('"') && working.endsWith('"')) ||
      (working.startsWith("'") && working.endsWith("'"))
    ) {
      return working.slice(1, -1);
    }

    const directNum = Number(working);
    if (working !== '' && Number.isFinite(directNum)) {
      return directNum;
    }
    if (working.toUpperCase() === 'TRUE') return true;
    if (working.toUpperCase() === 'FALSE') return false;

    return '#VALUE!';
  }

  function evaluateCrossUnitFormula(expression: string): number | string | boolean {
    const raw = expression.trim();
    const body = raw.startsWith('=') ? raw.slice(1).trim() : raw;
    return evaluateBodyExpression(body);
  }

  function computeEmbedPreview(spec: {
    targetUnitId: string;
    targetUnitType: DesignerType;
    displayTarget?: string;
    formula?: string;
  }): IEmbedResolvedPreview {
    const preview: IEmbedResolvedPreview = {
      targetUnitId: spec.targetUnitId,
      targetUnitType: spec.targetUnitType,
      displayTarget: spec.displayTarget,
    };

    if (spec.formula) {
      preview.value = evaluateCrossUnitFormula(spec.formula);
    } else if (spec.displayTarget?.trim().startsWith('=')) {
      preview.value = evaluateCrossUnitFormula(spec.displayTarget);
    }

    const targetUnit = resolveUnitByKey(spec.targetUnitId);
    if (!targetUnit) {
      return preview;
    }

    if (targetUnit.unitType === 'excel') {
      const wb = targetUnit.snapshot as Partial<IWorkbookData>;
      let subSheet = '';
      let rangePart = 'A1:D5';
      if (spec.displayTarget && !spec.displayTarget.trim().startsWith('=')) {
        if (spec.displayTarget.includes('!')) {
          const [sName, rPart] = spec.displayTarget.split('!');
          subSheet = sName.replace(/^'|'$/g, '');
          rangePart = rPart || 'A1:D5';
        } else if (parseA1Range(spec.displayTarget) || a1ToCellCoords(spec.displayTarget)) {
          rangePart = spec.displayTarget;
        } else {
          subSheet = spec.displayTarget;
        }
      }
      const res = resolveExternalRangeValues({
        unitKey: targetUnit.unitId,
        subName: subSheet,
        refPart: rangePart.replace(/\$/g, '').toUpperCase(),
      });
      if (res.ok) {
        preview.grid = res.values;
        if (preview.value === undefined && res.flatValues.length === 1) {
          preview.value = res.flatValues[0];
        }
      }
    } else if (targetUnit.unitType === 'word') {
      const paras = extractDocParagraphs(targetUnit.snapshot as Partial<IDocumentData>);
      preview.excerpt = paras.join('\n').slice(0, 240);
    } else if (targetUnit.unitType === 'pdf') {
      const pdf = targetUnit.snapshot as IPdfUnitData;
      let count = 0;
      for (const pageMap of Object.values(pdf.editState?.elementsByPage ?? {})) {
        count += Object.keys(pageMap ?? {}).length;
      }
      preview.elementCount = count;
    }

    return preview;
  }

  function notifyEmbedsForTargetUnit(updatedUnit: IRegisteredEmbedUnit & { alias?: string }) {
    const matchKeys = new Set(
      [updatedUnit.unitId, updatedUnit.alias, updatedUnit.name].filter(Boolean) as string[]
    );

    for (const entry of embeds.values()) {
      const rec = entry.record;
      const formulaRefs = [
        ...extractReferencedUnitKeys(rec.formula),
        ...extractReferencedUnitKeys(rec.displayTarget),
      ];
      const dependsOnUpdated =
        matchKeys.has(rec.targetUnitId) || formulaRefs.some((k) => matchKeys.has(k));

      if (!dependsOnUpdated) continue;

      rec.refreshCount += 1;
      rec.updatedAt = new Date().toISOString();
      rec.resolvedPreview = computeEmbedPreview(rec);

      const event: IEmbedUpdateEvent = {
        embedId: rec.id,
        hostUnitId: rec.hostUnitId,
        targetUnitId: rec.targetUnitId,
        surface: rec.surface,
        refreshCount: rec.refreshCount,
        updatedAt: rec.updatedAt,
        resolvedPreview: deepCloneSnapshot(rec.resolvedPreview),
      };

      entry.inlineListener?.(event);
      const hSet = hostListeners.get(rec.hostUnitId);
      if (hSet) {
        for (const fn of hSet) {
          fn(event);
        }
      }
      for (const fn of globalListeners) {
        fn(event);
      }
    }
  }

  return {
    registerUnit(unitId, unitType, snapshot, options) {
      const cloned = deepCloneSnapshot(snapshot);
      const entry: IRegisteredEmbedUnit & { alias?: string } = {
        unitId,
        unitType,
        name: options?.alias ?? inferUnitDisplayName(unitType, cloned),
        alias: options?.alias,
        revision: 1,
        snapshot: cloned,
      };
      units.set(unitId, entry);
      notifyEmbedsForTargetUnit(entry);
      return deepCloneSnapshot(entry);
    },

    updateUnitSnapshot(unitId, nextSnapshot) {
      const existing = resolveUnitByKey(unitId);
      if (!existing) {
        throw new Error(`Unit "${unitId}" is not registered in EmbedRegistry.`);
      }
      existing.snapshot = deepCloneSnapshot(nextSnapshot);
      existing.revision += 1;
      existing.name =
        existing.alias ?? inferUnitDisplayName(existing.unitType, existing.snapshot) ?? existing.name;
      notifyEmbedsForTargetUnit(existing);
      return deepCloneSnapshot(existing);
    },

    getUnit(unitIdOrName) {
      const found = resolveUnitByKey(unitIdOrName);
      return found ? deepCloneSnapshot(found) : undefined;
    },

    listUnits() {
      return Array.from(units.values()).map((u) => deepCloneSnapshot(u));
    },

    createEmbed(options) {
      const id = options.id ?? `embed-${options.hostUnitId}-${nextEmbedSeq++}`;
      const now = new Date().toISOString();
      const record: IEmbedRecord = {
        id,
        hostUnitId: options.hostUnitId,
        surface: options.surface,
        targetUnitId: options.targetUnitId,
        targetUnitType: options.targetUnitType,
        displayTarget: options.displayTarget,
        formula: options.formula,
        rect: options.rect ? { ...options.rect } : undefined,
        refreshCount: 0,
        updatedAt: now,
        resolvedPreview: computeEmbedPreview(options),
      };
      embeds.set(id, {
        record,
        inlineListener: options.onUpdate,
      });
      return deepCloneSnapshot(record);
    },

    getEmbed(embedId) {
      const found = embeds.get(embedId);
      return found ? deepCloneSnapshot(found.record) : undefined;
    },

    listEmbeds(hostUnitId) {
      const all = Array.from(embeds.values()).map((e) => e.record);
      const filtered = hostUnitId ? all.filter((r) => r.hostUnitId === hostUnitId) : all;
      return filtered.map((r) => deepCloneSnapshot(r));
    },

    removeEmbed(embedId) {
      return embeds.delete(embedId);
    },

    subscribeHost(hostUnitId, listener) {
      const set = hostListeners.get(hostUnitId) ?? new Set();
      set.add(listener);
      hostListeners.set(hostUnitId, set);
      return () => {
        set.delete(listener);
        if (set.size === 0) {
          hostListeners.delete(hostUnitId);
        }
      };
    },

    onEmbedUpdate(listener) {
      globalListeners.add(listener);
      return () => {
        globalListeners.delete(listener);
      };
    },

    evaluateCrossUnitFormula,
  };
}
