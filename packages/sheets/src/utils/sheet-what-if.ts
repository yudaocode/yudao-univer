import {
  BorderStyleTypes,
  CellValueType,
  CommandType,
  generateRandomId,
  type IAccessor,
  type ICellData,
  type ICommand,
  ICommandService,
  type IMutation,
  type IMutationInfo,
  type IObjectMatrixPrimitiveType,
  type IRange,
  IResourceManagerService,
  type IStyleData,
  IUndoRedoService,
  IUniverInstanceService,
  type IWorkbookData,
  type IWorksheetData,
  mergeWorksheetSnapshotWithDefault,
  type Nullable,
  sequenceExecute,
  Tools,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import {
  AddMergeUndoMutationFactory,
  AddWorksheetMergeMutation,
  InsertSheetMutation,
  RemoveMergeUndoMutationFactory,
  RemoveSheetMutation,
  RemoveWorksheetMergeMutation,
  SetRangeValuesMutation,
  SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation,
} from '@univerjs/sheets';
import { ISheetTemplateService } from '../services/sheet-template.service';
import {
  type IOneVariableDataTableOptions,
  type IOneVariableDataTableResult,
  type ISheetScenario,
  type ISheetScenarioChangingCell,
  type ISheetWhatIfScenario,
  type ITwoVariableDataTableOptions,
  type ITwoVariableDataTableResult,
  YUDAO_SHEETS_SCENARIOS,
} from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  evaluateBasicSheetFormulas,
  evaluateSafeArithmetic,
  splitFormulaTopArgs,
} from './sheet-dataset-engine';
import { evaluateWorkbookFormulas } from './sheet-formula-auditing';

export {
  type IOneVariableDataTableOptions,
  type IOneVariableDataTableResult,
  type ISheetScenario,
  type ISheetScenarioChangingCell,
  type ITwoVariableDataTableOptions,
  type ITwoVariableDataTableResult,
  YUDAO_SHEETS_SCENARIOS,
};

type SheetLiveWorkbookLike =
  | Workbook
  | {
      save: () => IWorkbookData;
      getUnitId?: () => string;
      getSheetBySheetId?: (sheetId: string) => any;
      getActiveSheet?: () => any;
    };

export type SheetWhatIfWorkbookLike = IWorkbookData | Partial<IWorkbookData> | SheetLiveWorkbookLike;

function isLiveWorkbook(wb: SheetWhatIfWorkbookLike): wb is SheetLiveWorkbookLike {
  return Boolean(wb && typeof (wb as SheetLiveWorkbookLike).save === 'function');
}

function getSnapshotFromWorkbookLike(wb: SheetWhatIfWorkbookLike): IWorkbookData {
  if (isLiveWorkbook(wb)) {
    return Tools.deepClone(wb.save());
  }
  return Tools.deepClone(wb as IWorkbookData);
}

function resolveDefaultSheetId(snap: Partial<IWorkbookData>, explicitSheetId?: string): string {
  if (explicitSheetId) {
    if (snap.sheets?.[explicitSheetId]) return explicitSheetId;
    for (const [sid, sh] of Object.entries(snap.sheets ?? {})) {
      if (sh?.name === explicitSheetId || sh?.id === explicitSheetId) return sid;
    }
  }
  return snap.sheetOrder?.[0] ?? Object.keys(snap.sheets ?? {})[0] ?? 'sheet-1';
}

function resolveSheetAndCoords(
  snap: Partial<IWorkbookData>,
  rawRef: string,
  fallbackSheetId: string
): { sheetId: string; row: number; col: number; cleanA1: string } | null {
  const trimmed = String(rawRef ?? '').trim();
  if (!trimmed) return null;
  let sheetId = fallbackSheetId;
  let cellPart = trimmed;
  const bangIdx = trimmed.lastIndexOf('!');
  if (bangIdx > 0) {
    const qual = trimmed.slice(0, bangIdx).replace(/^'+|'+$/g, '').trim();
    cellPart = trimmed.slice(bangIdx + 1).trim();
    sheetId = resolveDefaultSheetId(snap, qual);
  }
  const coords = a1ToCellCoords(cellPart);
  if (!coords) return null;
  return {
    sheetId,
    row: coords.row,
    col: coords.col,
    cleanA1: cellCoordsToA1(coords.row, coords.col),
  };
}

function toTypedCellData(
  value: number | string | boolean,
  style?: IStyleData
): ICellData {
  if (typeof value === 'number' && Number.isFinite(value)) {
    return {
      v: Math.round(value * 1e8) / 1e8,
      t: CellValueType.NUMBER,
      ...(style ? { s: style } : {}),
    };
  }
  if (typeof value === 'boolean') {
    return {
      v: value ? 1 : 0,
      t: CellValueType.BOOLEAN,
      ...(style ? { s: style } : {}),
    };
  }
  const str = String(value ?? '');
  return {
    v: str,
    t: CellValueType.STRING,
    ...(style ? { s: style } : {}),
  };
}

function readEvaluatedCellScalar(cell: Nullable<ICellData>): number | string | boolean {
  if (!cell || cell.v === undefined || cell.v === null) return 0;
  if (cell.t === CellValueType.BOOLEAN || typeof cell.v === 'boolean') {
    return Boolean(cell.v === true || cell.v === 1 || String(cell.v).toUpperCase() === 'TRUE');
  }
  if (typeof cell.v === 'number' && Number.isFinite(cell.v)) {
    return Math.round(cell.v * 1e6) / 1e6;
  }
  const trimmed = String(cell.v).trim();
  if (trimmed !== '' && !Number.isNaN(Number(trimmed)) && cell.t === CellValueType.NUMBER) {
    return Math.round(Number(trimmed) * 1e6) / 1e6;
  }
  return String(cell.v);
}

/**
 * Evaluates financial `PMT(rate, nper, pv, [fv], [type])` and string/boolean `IF` expressions
 * in addition to `evaluateWorkbookFormulas` + `evaluateBasicSheetFormulas` so multi-step financial
 * sensitivity models recalculate cleanly across all worksheets.
 */
function evaluateExtendedCellFormulasPass(workbookData: Partial<IWorkbookData>): void {
  const sheets = workbookData.sheets ?? {};
  for (const [sid, sh] of Object.entries(sheets)) {
    if (!sh?.cellData) continue;
    for (const rowObj of Object.values(sh.cellData)) {
      if (!rowObj) continue;
      for (const cell of Object.values(rowObj as Record<string, ICellData>)) {
        if (!cell?.f || !cell.f.trim().startsWith('=')) continue;
        const body = cell.f.trim().slice(1).trim();

        // Support financial PMT(rate, nper, pv, [fv], [type])
        if (/\bPMT\s*\(/i.test(body)) {
          const replacedPmt = body.replace(
            /(-?\s*)?\bPMT\s*\(([^()]*)\)/gi,
            (_m, signPrefix: string | undefined, argsStr: string) => {
              const args = splitFormulaTopArgs(argsStr).map((arg) => {
                const sub = resolveScalarFormulaArg(workbookData, sid, arg);
                return Number(sub ?? 0);
              });
              const rate = args[0] ?? 0;
              const nper = args[1] ?? 0;
              const pv = args[2] ?? 0;
              const fv = args[3] ?? 0;
              const payType = args[4] ? 1 : 0;
              let pmt = 0;
              if (nper !== 0) {
                if (Math.abs(rate) < 1e-12) {
                  pmt = -(pv + fv) / nper;
                } else {
                  const factor = (1 + rate) ** nper;
                  pmt = (-rate * (pv * factor + fv)) / ((1 + rate * payType) * (factor - 1));
                }
              }
              const neg = signPrefix && signPrefix.trim() === '-' ? -1 : 1;
              return String(neg * pmt);
            }
          );
          const resolvedRefs = substituteScalarRefsNumeric(workbookData, sid, replacedPmt);
          const val = evaluateSafeArithmetic(resolvedRefs);
          if (val !== null && Number.isFinite(val)) {
            cell.v = Math.round(val * 1e6) / 1e6;
            cell.t = CellValueType.NUMBER;
          }
        }

        // Support string/boolean equality IF(A1="VIP", exprTrue, exprFalse)
        const ifMatch = body.match(/^IF\s*\(([\s\S]*)\)$/i);
        if (ifMatch) {
          const parts = splitFormulaTopArgs(ifMatch[1]);
          if (parts.length >= 2) {
            const condMatch = parts[0]
              .trim()
              .match(/^([\s\S]+?)\s*(>=|<=|<>|!=|==|=|>|<)\s*([\s\S]+)$/);
            if (condMatch) {
              const lv = resolveScalarFormulaArg(workbookData, sid, condMatch[1]);
              const rv = resolveScalarFormulaArg(workbookData, sid, condMatch[3]);
              const op = condMatch[2];
              const lNum = Number(lv);
              const rNum = Number(rv);
              let ok: boolean;
              if (
                typeof lv === 'number' ||
                typeof rv === 'number' ||
                (String(lv).trim() !== '' &&
                  String(rv).trim() !== '' &&
                  Number.isFinite(lNum) &&
                  Number.isFinite(rNum))
              ) {
                ok =
                  op === '>'
                    ? lNum > rNum
                    : op === '>='
                      ? lNum >= rNum
                      : op === '<'
                        ? lNum < rNum
                        : op === '<='
                          ? lNum <= rNum
                          : op === '=' || op === '=='
                            ? lNum === rNum
                            : lNum !== rNum;
              } else {
                const ls = String(lv ?? '');
                const rs = String(rv ?? '');
                ok = op === '=' || op === '==' ? ls === rs : ls !== rs;
              }
              const chosenRaw = (ok ? parts[1] : (parts[2] ?? '0')).trim();
              const chosenVal = resolveScalarFormulaArg(workbookData, sid, chosenRaw);
              if (typeof chosenVal === 'number' && Number.isFinite(chosenVal)) {
                cell.v = Math.round(chosenVal * 1e6) / 1e6;
                cell.t = CellValueType.NUMBER;
              } else if (typeof chosenVal === 'boolean') {
                cell.v = chosenVal ? 1 : 0;
                cell.t = CellValueType.BOOLEAN;
              } else if (chosenVal !== null && chosenVal !== undefined) {
                cell.v = String(chosenVal);
                cell.t = CellValueType.STRING;
              }
            }
          }
        }
      }
    }
  }
}

function substituteScalarRefsNumeric(
  workbookData: Partial<IWorkbookData>,
  ownerSheetId: string,
  expr: string
): string {
  return expr.replace(
    /(?:('(?:[^']|'')+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]+\$?\d+)(?!\s*\()/g,
    (full, sheetQual: string | undefined, cellRef: string) => {
      const upper = cellRef.replace(/\$/g, '').toUpperCase();
      if (upper === 'TRUE') return '1';
      if (upper === 'FALSE') return '0';
      const targetSid = sheetQual
        ? resolveDefaultSheetId(workbookData, sheetQual.replace(/^'+|'+$/g, ''))
        : ownerSheetId;
      const coords = a1ToCellCoords(cellRef);
      if (!coords) return '0';
      const raw = workbookData.sheets?.[targetSid]?.cellData?.[coords.row]?.[coords.col]?.v;
      const n = Number(raw ?? 0);
      return Number.isFinite(n) ? String(n) : '0';
    }
  );
}

function resolveScalarFormulaArg(
  workbookData: Partial<IWorkbookData>,
  ownerSheetId: string,
  rawExpr: string
): number | string | boolean {
  const trimmed = rawExpr.trim();
  if (
    (trimmed.startsWith('"') && trimmed.endsWith('"')) ||
    (trimmed.startsWith("'") && trimmed.endsWith("'"))
  ) {
    return trimmed.slice(1, -1);
  }
  if (/^TRUE$/i.test(trimmed)) return true;
  if (/^FALSE$/i.test(trimmed)) return false;
  const directNum = Number(trimmed);
  if (trimmed !== '' && Number.isFinite(directNum)) return directNum;

  const refOnly = trimmed.match(
    /^(?:('(?:[^']|'')+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Za-z]+\$?\d+)$/
  );
  if (refOnly) {
    const sid = refOnly[1]
      ? resolveDefaultSheetId(workbookData, refOnly[1].replace(/^'+|'+$/g, ''))
      : ownerSheetId;
    const coords = a1ToCellCoords(refOnly[2]);
    if (coords) {
      return readEvaluatedCellScalar(workbookData.sheets?.[sid]?.cellData?.[coords.row]?.[coords.col]);
    }
  }

  const withNums = substituteScalarRefsNumeric(workbookData, ownerSheetId, trimmed);
  const arith = evaluateSafeArithmetic(withNums);
  if (arith !== null && Number.isFinite(arith)) return arith;
  return trimmed;
}

export function recalculateWorkbookForWhatIf(workbookData: Partial<IWorkbookData>): void {
  for (let pass = 0; pass < 3; pass++) {
    evaluateWorkbookFormulas(workbookData);
    evaluateExtendedCellFormulasPass(workbookData);
    for (const sh of Object.values(workbookData.sheets ?? {})) {
      if (sh?.cellData) {
        evaluateBasicSheetFormulas(sh.cellData, undefined, sh.mergeData);
      }
    }
  }
  evaluateWorkbookFormulas(workbookData);
  evaluateExtendedCellFormulasPass(workbookData);
}

function writeCellsToTargetWorkbook(
  target: SheetWhatIfWorkbookLike,
  sheetId: string,
  writtenCells: Record<number, Record<number, ICellData>>
): void {
  if (isLiveWorkbook(target)) {
    const sh = target.getSheetBySheetId?.(sheetId);
    if (sh && typeof sh.getConfig === 'function') {
      const cfg = sh.getConfig();
      cfg.cellData = cfg.cellData ?? {};
      for (const [rk, rowObj] of Object.entries(writtenCells)) {
        const r = Number(rk);
        cfg.cellData[r] = cfg.cellData[r] ?? {};
        for (const [ck, cell] of Object.entries(rowObj)) {
          cfg.cellData[r][Number(ck)] = Tools.deepClone(cell);
        }
      }
    }
    return;
  }
  const snap = target as Partial<IWorkbookData>;
  if (!snap.sheets?.[sheetId]) return;
  snap.sheets[sheetId]!.cellData = snap.sheets[sheetId]!.cellData ?? {};
  for (const [rk, rowObj] of Object.entries(writtenCells)) {
    const r = Number(rk);
    snap.sheets[sheetId]!.cellData![r] = snap.sheets[sheetId]!.cellData![r] ?? {};
    for (const [ck, cell] of Object.entries(rowObj)) {
      snap.sheets[sheetId]!.cellData![r][Number(ck)] = Tools.deepClone(cell);
    }
  }
}

const DATA_TABLE_HEADER_STYLE: IStyleData = {
  bl: 1,
  bg: { rgb: '#EEF2FF' },
  cl: { rgb: '#1E3A8A' },
  bd: {
    t: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
    b: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
    l: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
    r: { s: BorderStyleTypes.THIN, cl: { rgb: '#CBD5E1' } },
  },
};

const DATA_TABLE_INPUT_STYLE: IStyleData = {
  bl: 1,
  bg: { rgb: '#F8FAFC' },
  cl: { rgb: '#334155' },
  bd: {
    t: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
    b: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
    l: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
    r: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
  },
};

const DATA_TABLE_CELL_STYLE: IStyleData = {
  bd: {
    t: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
    b: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
    l: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
    r: { s: BorderStyleTypes.THIN, cl: { rgb: '#E2E8F0' } },
  },
};

/**
 * Evaluates a 1-Variable What-If Data Table:
 * Substitutes each `inputValue` into `inputCellA1`, recalculates dependent workbook formulas,
 * returns the `(inputValues × formulaCellsA1)` sensitivity matrix, and writes the table at
 * `outputTopLeftA1` when provided.
 */
export function evaluateOneVariableDataTable(
  workbook: SheetWhatIfWorkbookLike,
  options: IOneVariableDataTableOptions
): IOneVariableDataTableResult {
  const baseSnap = getSnapshotFromWorkbookLike(workbook);
  const sheetId = resolveDefaultSheetId(baseSnap, options.sheetId);
  recalculateWorkbookForWhatIf(baseSnap);

  const inputLoc = resolveSheetAndCoords(baseSnap, options.inputCellA1, sheetId);
  const formulaLocs = (options.formulaCellsA1 ?? []).map((ref) =>
    resolveSheetAndCoords(baseSnap, ref, sheetId)
  );

  const baselineValues: Array<number | string | boolean> = formulaLocs.map((loc) => {
    if (!loc) return 0;
    return readEvaluatedCellScalar(baseSnap.sheets?.[loc.sheetId]?.cellData?.[loc.row]?.[loc.col]);
  });

  const matrix: Array<Array<number | string | boolean>> = (options.inputValues ?? []).map(
    (inputVal) => {
      const sim = Tools.deepClone(baseSnap);
      if (inputLoc && sim.sheets?.[inputLoc.sheetId]) {
        const sh = sim.sheets[inputLoc.sheetId]!;
        sh.cellData = sh.cellData ?? {};
        sh.cellData[inputLoc.row] = sh.cellData[inputLoc.row] ?? {};
        const prev = sh.cellData[inputLoc.row][inputLoc.col] ?? {};
        const typed = toTypedCellData(inputVal);
        sh.cellData[inputLoc.row][inputLoc.col] = {
          ...prev,
          ...typed,
          f: undefined,
        };
      }
      recalculateWorkbookForWhatIf(sim);
      return formulaLocs.map((loc) => {
        if (!loc) return 0;
        return readEvaluatedCellScalar(sim.sheets?.[loc.sheetId]?.cellData?.[loc.row]?.[loc.col]);
      });
    }
  );

  const outSnap = Tools.deepClone(baseSnap);
  let outputRangeA1: string | undefined;

  if (options.outputTopLeftA1) {
    const outLoc = resolveSheetAndCoords(outSnap, options.outputTopLeftA1, sheetId);
    if (outLoc && outSnap.sheets?.[outLoc.sheetId]) {
      const written: Record<number, Record<number, ICellData>> = {};
      const r0 = outLoc.row;
      const c0 = outLoc.col;
      written[r0] = written[r0] ?? {};
      written[r0][c0] = toTypedCellData(options.inputCellA1, DATA_TABLE_HEADER_STYLE);
      options.formulaCellsA1.forEach((fRef, j) => {
        written[r0][c0 + 1 + j] = toTypedCellData(fRef, DATA_TABLE_HEADER_STYLE);
      });

      options.inputValues.forEach((inVal, i) => {
        const rr = r0 + 1 + i;
        written[rr] = written[rr] ?? {};
        written[rr][c0] = toTypedCellData(inVal, DATA_TABLE_INPUT_STYLE);
        (matrix[i] ?? []).forEach((cellVal, j) => {
          written[rr][c0 + 1 + j] = toTypedCellData(cellVal, DATA_TABLE_CELL_STYLE);
        });
      });

      const endRow = r0 + options.inputValues.length;
      const endCol = c0 + options.formulaCellsA1.length;
      outputRangeA1 = `${cellCoordsToA1(r0, c0)}:${cellCoordsToA1(endRow, endCol)}`;

      writeCellsToTargetWorkbook(outSnap, outLoc.sheetId, written);
      writeCellsToTargetWorkbook(workbook, outLoc.sheetId, written);
    }
  }

  return {
    sheetId,
    inputCellA1: options.inputCellA1,
    inputValues: [...options.inputValues],
    formulaCellsA1: [...options.formulaCellsA1],
    baselineValues,
    matrix,
    values: matrix,
    ...(options.outputTopLeftA1 ? { outputTopLeftA1: options.outputTopLeftA1 } : {}),
    ...(outputRangeA1 ? { outputRangeA1 } : {}),
    workbook: outSnap,
  };
}

/**
 * Evaluates a 2-Variable What-If Data Table `(colValues × rowValues)` for `targetFormulaA1`
 * and writes the 2D cross-sensitivity grid at `outputTopLeftA1` when provided.
 */
export function evaluateTwoVariableDataTable(
  workbook: SheetWhatIfWorkbookLike,
  options: ITwoVariableDataTableOptions
): ITwoVariableDataTableResult {
  const baseSnap = getSnapshotFromWorkbookLike(workbook);
  const sheetId = resolveDefaultSheetId(baseSnap, options.sheetId);
  recalculateWorkbookForWhatIf(baseSnap);

  const rowInputLoc = resolveSheetAndCoords(baseSnap, options.rowInputCellA1, sheetId);
  const colInputLoc = resolveSheetAndCoords(baseSnap, options.colInputCellA1, sheetId);
  const targetLoc = resolveSheetAndCoords(baseSnap, options.targetFormulaA1, sheetId);

  const baselineValue: number | string | boolean = targetLoc
    ? readEvaluatedCellScalar(baseSnap.sheets?.[targetLoc.sheetId]?.cellData?.[targetLoc.row]?.[targetLoc.col])
    : 0;

  const matrix: Array<Array<number | string | boolean>> = (options.colValues ?? []).map(
    (colVal) =>
      (options.rowValues ?? []).map((rowVal) => {
        const sim = Tools.deepClone(baseSnap);
        if (colInputLoc && sim.sheets?.[colInputLoc.sheetId]) {
          const sh = sim.sheets[colInputLoc.sheetId]!;
          sh.cellData = sh.cellData ?? {};
          sh.cellData[colInputLoc.row] = sh.cellData[colInputLoc.row] ?? {};
          sh.cellData[colInputLoc.row][colInputLoc.col] = {
            ...(sh.cellData[colInputLoc.row][colInputLoc.col] ?? {}),
            ...toTypedCellData(colVal),
            f: undefined,
          };
        }
        if (rowInputLoc && sim.sheets?.[rowInputLoc.sheetId]) {
          const sh = sim.sheets[rowInputLoc.sheetId]!;
          sh.cellData = sh.cellData ?? {};
          sh.cellData[rowInputLoc.row] = sh.cellData[rowInputLoc.row] ?? {};
          sh.cellData[rowInputLoc.row][rowInputLoc.col] = {
            ...(sh.cellData[rowInputLoc.row][rowInputLoc.col] ?? {}),
            ...toTypedCellData(rowVal),
            f: undefined,
          };
        }
        recalculateWorkbookForWhatIf(sim);
        if (!targetLoc) return 0;
        return readEvaluatedCellScalar(
          sim.sheets?.[targetLoc.sheetId]?.cellData?.[targetLoc.row]?.[targetLoc.col]
        );
      })
  );

  const outSnap = Tools.deepClone(baseSnap);
  let outputRangeA1: string | undefined;

  if (options.outputTopLeftA1) {
    const outLoc = resolveSheetAndCoords(outSnap, options.outputTopLeftA1, sheetId);
    if (outLoc && outSnap.sheets?.[outLoc.sheetId]) {
      const written: Record<number, Record<number, ICellData>> = {};
      const r0 = outLoc.row;
      const c0 = outLoc.col;
      written[r0] = written[r0] ?? {};
      written[r0][c0] = toTypedCellData(baselineValue, DATA_TABLE_HEADER_STYLE);
      options.rowValues.forEach((rv, cIdx) => {
        written[r0][c0 + 1 + cIdx] = toTypedCellData(rv, DATA_TABLE_HEADER_STYLE);
      });
      options.colValues.forEach((cv, rIdx) => {
        const rr = r0 + 1 + rIdx;
        written[rr] = written[rr] ?? {};
        written[rr][c0] = toTypedCellData(cv, DATA_TABLE_INPUT_STYLE);
        (matrix[rIdx] ?? []).forEach((cellVal, cIdx) => {
          written[rr][c0 + 1 + cIdx] = toTypedCellData(cellVal, DATA_TABLE_CELL_STYLE);
        });
      });

      const endRow = r0 + options.colValues.length;
      const endCol = c0 + options.rowValues.length;
      outputRangeA1 = `${cellCoordsToA1(r0, c0)}:${cellCoordsToA1(endRow, endCol)}`;

      writeCellsToTargetWorkbook(outSnap, outLoc.sheetId, written);
      writeCellsToTargetWorkbook(workbook, outLoc.sheetId, written);
    }
  }

  return {
    sheetId,
    rowInputCellA1: options.rowInputCellA1,
    colInputCellA1: options.colInputCellA1,
    rowValues: [...options.rowValues],
    colValues: [...options.colValues],
    targetFormulaA1: options.targetFormulaA1,
    baselineValue,
    matrix,
    values: matrix,
    ...(options.outputTopLeftA1 ? { outputTopLeftA1: options.outputTopLeftA1 } : {}),
    ...(outputRangeA1 ? { outputRangeA1 } : {}),
    workbook: outSnap,
  };
}

// ============================================================================
// Scenario Manager (`YUDAO_SHEETS_SCENARIOS` Resource & Summary Comparison)
// ============================================================================

export type SheetScenarioInput =
  | (Omit<ISheetScenario, 'id'> & { id?: string; cells?: Record<string, number | string | boolean> })
  | ISheetWhatIfScenario;

export function normalizeSheetScenario(
  input: SheetScenarioInput,
  fallbackSheetId?: string
): ISheetScenario {
  const raw = input as Partial<ISheetScenario> & {
    cells?: Record<string, number | string | boolean>;
  };
  let changingCells: ISheetScenarioChangingCell[] = Array.isArray(raw.changingCells)
    ? raw.changingCells.map((item) => ({
        cellA1: String(item.cellA1).trim(),
        value: item.value,
      }))
    : [];

  if (changingCells.length === 0 && raw.cells && typeof raw.cells === 'object') {
    changingCells = Object.entries(raw.cells).map(([cellA1, value]) => ({
      cellA1: cellA1.trim(),
      value,
    }));
  }

  return {
    id: raw.id?.trim() || `scenario-${generateRandomId(6)}`,
    name: raw.name?.trim() || '未命名方案',
    ...(raw.comment !== undefined ? { comment: raw.comment } : {}),
    ...(raw.author !== undefined ? { author: raw.author } : {}),
    updatedAt: raw.updatedAt || new Date().toISOString(),
    ...(raw.sheetId || fallbackSheetId ? { sheetId: raw.sheetId || fallbackSheetId } : {}),
    changingCells,
    ...(Array.isArray(raw.resultCells) && raw.resultCells.length > 0
      ? { resultCells: raw.resultCells.map((c) => c.trim()).filter(Boolean) }
      : {}),
  };
}

function toLegacyWhatIfScenario(sc: ISheetScenario, fallbackSheetId: string): ISheetWhatIfScenario {
  const cells: Record<string, number | string> = {};
  for (const item of sc.changingCells) {
    cells[item.cellA1] =
      typeof item.value === 'boolean' ? (item.value ? 1 : 0) : item.value;
  }
  return {
    id: sc.id,
    name: sc.name,
    sheetId: sc.sheetId || fallbackSheetId,
    cells,
    ...(sc.comment ? { comment: sc.comment } : {}),
  };
}

export function getWorkbookScenarios(
  workbook: SheetWhatIfWorkbookLike,
  sheetId?: string
): ISheetScenario[] {
  const snap = isLiveWorkbook(workbook) ? workbook.save() : workbook;
  const defaultSid = resolveDefaultSheetId(snap);
  const byId = new Map<string, ISheetScenario>();

  const resEntry = snap.resources?.find((r) => r.name === YUDAO_SHEETS_SCENARIOS);
  if (resEntry?.data) {
    try {
      const parsed = JSON.parse(resEntry.data);
      if (Array.isArray(parsed)) {
        for (const item of parsed) {
          if (item && typeof item === 'object') {
            const norm = normalizeSheetScenario(item, defaultSid);
            byId.set(norm.id, norm);
          }
        }
      }
    } catch {
      // Ignore malformed JSON
    }
  }

  const meta = (snap as Record<string, any>).__templateMetadata;
  for (const list of [meta?.scenarioList, meta?.scenarios]) {
    if (Array.isArray(list)) {
      for (const item of list) {
        if (item && typeof item === 'object') {
          const norm = normalizeSheetScenario(item, defaultSid);
          if (!byId.has(norm.id)) {
            byId.set(norm.id, norm);
          }
        }
      }
    }
  }

  const all = Array.from(byId.values());
  if (!sheetId) return all;
  return all.filter((s) => !s.sheetId || s.sheetId === sheetId);
}

export function setWorkbookScenarios(
  workbook: SheetWhatIfWorkbookLike,
  scenarios: ISheetScenario[]
): ISheetScenario[] {
  const normalized = scenarios.map((s) => normalizeSheetScenario(s));
  const serialized = JSON.stringify(normalized);

  const applyToSnap = (snap: Partial<IWorkbookData>) => {
    const others = (snap.resources ?? []).filter((r) => r.name !== YUDAO_SHEETS_SCENARIOS);
    snap.resources = [
      ...others,
      {
        name: YUDAO_SHEETS_SCENARIOS,
        data: serialized,
      },
    ];
  };

  if (isLiveWorkbook(workbook)) {
    const internalSnap = (workbook as unknown as { _snapshot?: IWorkbookData })._snapshot;
    if (internalSnap) {
      applyToSnap(internalSnap);
    }
  } else {
    applyToSnap(workbook as Partial<IWorkbookData>);
  }

  return normalized;
}

export function saveWorkbookScenario(
  workbook: SheetWhatIfWorkbookLike,
  scenarioInput: SheetScenarioInput
): ISheetScenario {
  const snap = isLiveWorkbook(workbook) ? workbook.save() : workbook;
  const defaultSid = resolveDefaultSheetId(snap);
  const current = getWorkbookScenarios(workbook);
  const normalized = normalizeSheetScenario(scenarioInput, defaultSid);
  const idx = current.findIndex((s) => s.id === normalized.id || s.name === normalized.name);
  if (idx >= 0) {
    normalized.id = scenarioInput.id?.trim() || current[idx].id;
    current[idx] = normalized;
  } else {
    current.push(normalized);
  }
  setWorkbookScenarios(workbook, current);
  return normalized;
}

export function deleteWorkbookScenario(
  workbook: SheetWhatIfWorkbookLike,
  scenarioIdOrName: string
): boolean {
  const current = getWorkbookScenarios(workbook);
  const next = current.filter(
    (s) => s.id !== scenarioIdOrName && s.name !== scenarioIdOrName
  );
  if (next.length === current.length) return false;
  setWorkbookScenarios(workbook, next);
  return true;
}

export function applyWorkbookScenario(
  workbook: SheetWhatIfWorkbookLike,
  scenarioOrId: string | SheetScenarioInput
): IWorkbookData {
  const baseSnap = getSnapshotFromWorkbookLike(workbook);
  const defaultSid = resolveDefaultSheetId(baseSnap);
  let targetScenario: ISheetScenario | undefined;

  if (typeof scenarioOrId === 'string') {
    const list = getWorkbookScenarios(workbook);
    targetScenario = list.find((s) => s.id === scenarioOrId || s.name === scenarioOrId);
  } else if (scenarioOrId && typeof scenarioOrId === 'object') {
    targetScenario = normalizeSheetScenario(scenarioOrId, defaultSid);
  }

  if (!targetScenario) {
    return baseSnap;
  }

  const scDefaultSid = resolveDefaultSheetId(baseSnap, targetScenario.sheetId ?? defaultSid);
  for (const chg of targetScenario.changingCells) {
    const loc = resolveSheetAndCoords(baseSnap, chg.cellA1, scDefaultSid);
    if (!loc || !baseSnap.sheets?.[loc.sheetId]) continue;
    const sh = baseSnap.sheets[loc.sheetId]!;
    sh.cellData = sh.cellData ?? {};
    sh.cellData[loc.row] = sh.cellData[loc.row] ?? {};
    sh.cellData[loc.row][loc.col] = {
      ...(sh.cellData[loc.row][loc.col] ?? {}),
      ...toTypedCellData(chg.value),
      f: undefined,
    };
  }

  recalculateWorkbookForWhatIf(baseSnap);

  if (!isLiveWorkbook(workbook) && (workbook as Partial<IWorkbookData>).sheets) {
    (workbook as IWorkbookData).sheets = Tools.deepClone(baseSnap.sheets);
  }

  return baseSnap;
}

export const SCENARIO_SUMMARY_SHEET_NAME = '方案摘要';

/**
 * Builds (and attaches/updates on `IWorkbookData` snapshots) a dedicated `"方案摘要"` comparison
 * worksheet contrasting Current Baseline vs every saved Scenario across all `changingCells` and
 * computed `resultCells`.
 */
export function buildScenarioSummaryWorksheet(
  workbook: SheetWhatIfWorkbookLike,
  resultCellsA1?: string[],
  options?: {
    scenarios?: ISheetScenario[];
    sheetName?: string;
    sheetId?: string;
  }
): IWorksheetData {
  const baseSnap = getSnapshotFromWorkbookLike(workbook);
  recalculateWorkbookForWhatIf(baseSnap);

  const scenarios =
    options?.scenarios ?? getWorkbookScenarios(workbook);
  const primarySid = resolveDefaultSheetId(baseSnap, options?.sheetId ?? scenarios[0]?.sheetId);
  const summaryTitle = options?.sheetName?.trim() || SCENARIO_SUMMARY_SHEET_NAME;

  // Collect ordered union of changing cells and result cells
  const changingCellRefs: string[] = [];
  const seenChanging = new Set<string>();
  const resultCellRefs: string[] = [];
  const seenResults = new Set<string>();

  const normalizeDisplayRef = (rawRef: string, fallbackSid: string): string => {
    const loc = resolveSheetAndCoords(baseSnap, rawRef, fallbackSid);
    if (!loc) return rawRef.trim().toUpperCase();
    return loc.sheetId === primarySid
      ? loc.cleanA1
      : `${baseSnap.sheets?.[loc.sheetId]?.name || loc.sheetId}!${loc.cleanA1}`;
  };

  for (const sc of scenarios) {
    const scSid = sc.sheetId || primarySid;
    for (const chg of sc.changingCells) {
      const disp = normalizeDisplayRef(chg.cellA1, scSid);
      if (disp && !seenChanging.has(disp)) {
        seenChanging.add(disp);
        changingCellRefs.push(disp);
      }
    }
    for (const rc of sc.resultCells ?? []) {
      const disp = normalizeDisplayRef(rc, scSid);
      if (disp && !seenResults.has(disp)) {
        seenResults.add(disp);
        resultCellRefs.push(disp);
      }
    }
  }

  for (const rc of resultCellsA1 ?? []) {
    const disp = normalizeDisplayRef(rc, primarySid);
    if (disp && !seenResults.has(disp)) {
      seenResults.add(disp);
      resultCellRefs.push(disp);
    }
  }

  // Auto-discover dependent formula cells on primarySid if no resultCells were explicitly specified
  if (resultCellRefs.length === 0 && baseSnap.sheets?.[primarySid]?.cellData) {
    for (const [rk, rowObj] of Object.entries(baseSnap.sheets[primarySid]!.cellData!)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj as Record<string, ICellData>)) {
        const c = Number(ck);
        if (!Number.isNaN(c) && cell?.f && cell.f.trim().startsWith('=')) {
          const ref = cellCoordsToA1(r, c);
          if (!seenResults.has(ref) && !seenChanging.has(ref)) {
            seenResults.add(ref);
            resultCellRefs.push(ref);
          }
        }
      }
    }
  }

  const evaluatedScenarioSnaps = scenarios.map((sc) =>
    applyWorkbookScenario(Tools.deepClone(baseSnap), sc)
  );

  const readRefFromSnap = (snap: Partial<IWorkbookData>, ref: string): number | string | boolean => {
    const loc = resolveSheetAndCoords(snap, ref, primarySid);
    if (!loc) return 0;
    return readEvaluatedCellScalar(snap.sheets?.[loc.sheetId]?.cellData?.[loc.row]?.[loc.col]);
  };

  const readFormulaFromSnap = (snap: Partial<IWorkbookData>, ref: string): string => {
    const loc = resolveSheetAndCoords(snap, ref, primarySid);
    if (!loc) return '';
    return snap.sheets?.[loc.sheetId]?.cellData?.[loc.row]?.[loc.col]?.f ?? '';
  };

  const totalCols = 3 + scenarios.length;
  const titleStyle: IStyleData = {
    bl: 1,
    fs: 13,
    cl: { rgb: '#1E1B4B' },
    bg: { rgb: '#E0E7FF' },
    ht: 2,
    vt: 2,
  };
  const headerStyle: IStyleData = {
    bl: 1,
    cl: { rgb: '#1E3A8A' },
    bg: { rgb: '#EEF2FF' },
    ht: 2,
    vt: 2,
    bd: DATA_TABLE_HEADER_STYLE.bd,
  };
  const sectionStyle: IStyleData = {
    bl: 1,
    cl: { rgb: '#334155' },
    bg: { rgb: '#F1F5F9' },
    bd: DATA_TABLE_CELL_STYLE.bd,
  };
  const refStyle: IStyleData = {
    bl: 1,
    cl: { rgb: '#0F172A' },
    bg: { rgb: '#F8FAFC' },
    bd: DATA_TABLE_CELL_STYLE.bd,
  };

  const cellData: Record<number, Record<number, ICellData>> = {};
  const mergeData: IRange[] = [];

  // Row 0: Title Banner
  cellData[0] = {
    0: { v: '方案摘要对比表 (Scenario Summary)', t: CellValueType.STRING, s: titleStyle },
  };
  if (totalCols > 1) {
    mergeData.push({ startRow: 0, endRow: 0, startColumn: 0, endColumn: totalCols - 1 });
  }

  // Row 1: Column Headers: [指标分组, 单元格 / 公式, 当前基线, ...Scenario Names]
  cellData[1] = {
    0: toTypedCellData('指标分类', headerStyle),
    1: toTypedCellData('单元格引用', headerStyle),
    2: toTypedCellData('当前基线 (Baseline)', headerStyle),
  };
  scenarios.forEach((sc, idx) => {
    cellData[1][3 + idx] = toTypedCellData(sc.name, headerStyle);
  });

  let curRow = 2;

  // Section 1: Changing Cells
  for (const ref of changingCellRefs) {
    cellData[curRow] = {
      0: toTypedCellData('可变单元格', sectionStyle),
      1: toTypedCellData(ref, refStyle),
      2: toTypedCellData(readRefFromSnap(baseSnap, ref), DATA_TABLE_CELL_STYLE),
    };
    evaluatedScenarioSnaps.forEach((scSnap, idx) => {
      cellData[curRow][3 + idx] = toTypedCellData(
        readRefFromSnap(scSnap, ref),
        DATA_TABLE_CELL_STYLE
      );
    });
    curRow++;
  }

  // Section 2: Result Cells
  for (const ref of resultCellRefs) {
    const fText = readFormulaFromSnap(baseSnap, ref);
    const label = fText ? `${ref} (${fText})` : ref;
    cellData[curRow] = {
      0: toTypedCellData('结果单元格', sectionStyle),
      1: toTypedCellData(label, refStyle),
      2: toTypedCellData(readRefFromSnap(baseSnap, ref), DATA_TABLE_CELL_STYLE),
    };
    evaluatedScenarioSnaps.forEach((scSnap, idx) => {
      cellData[curRow][3 + idx] = toTypedCellData(
        readRefFromSnap(scSnap, ref),
        DATA_TABLE_CELL_STYLE
      );
    });
    curRow++;
  }

  // Optional comment row if any scenario has a comment
  if (scenarios.some((s) => Boolean(s.comment))) {
    cellData[curRow] = {
      0: toTypedCellData('备注说明', sectionStyle),
      1: toTypedCellData('-', refStyle),
      2: toTypedCellData('-', DATA_TABLE_CELL_STYLE),
    };
    scenarios.forEach((sc, idx) => {
      cellData[curRow][3 + idx] = toTypedCellData(sc.comment ?? '', DATA_TABLE_CELL_STYLE);
    });
    curRow++;
  }

  // Find existing `"方案摘要"` sheet id if already present
  let existingSummaryId: string | undefined;
  for (const [sid, sh] of Object.entries(baseSnap.sheets ?? {})) {
    if (sh?.name === summaryTitle) {
      existingSummaryId = sid;
      break;
    }
  }
  const summarySheetId = existingSummaryId || `sheet-scenario-summary-${generateRandomId(5)}`;

  const columnData: Record<number, { w: number }> = {
    0: { w: 110 },
    1: { w: 160 },
    2: { w: 140 },
  };
  scenarios.forEach((_, idx) => {
    columnData[3 + idx] = { w: 130 };
  });

  const summaryWorksheet = mergeWorksheetSnapshotWithDefault({
    id: summarySheetId,
    name: summaryTitle,
    cellData,
    columnData,
    rowData: {
      0: { h: 32 },
      1: { h: 28 },
    },
    mergeData,
    rowCount: Math.max(40, curRow + 15),
    columnCount: Math.max(12, totalCols + 4),
  });

  if (!isLiveWorkbook(workbook) && (workbook as Partial<IWorkbookData>).sheets) {
    const targetSnap = workbook as IWorkbookData;
    targetSnap.sheets[summarySheetId] = Tools.deepClone(summaryWorksheet);
    targetSnap.sheetOrder = targetSnap.sheetOrder ?? Object.keys(targetSnap.sheets);
    if (!targetSnap.sheetOrder.includes(summarySheetId)) {
      targetSnap.sheetOrder.push(summarySheetId);
    }
  }

  return summaryWorksheet;
}

// ============================================================================
// Reversible Univer Commands for Scenarios & What-If Data Tables
// ============================================================================

function getTargetWorkbook(accessor: IAccessor, unitId?: string): Workbook | null {
  const instanceService = accessor.get(IUniverInstanceService);
  if (unitId) {
    return instanceService.getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null;
  }
  return instanceService.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET) ?? null;
}

export interface ISyncSheetScenariosMutationParams {
  unitId: string;
  scenarios: ISheetScenario[];
}

export const SyncSheetScenariosMutation: IMutation<ISyncSheetScenariosMutationParams> = {
  id: 'yudao-sheets.mutation.sync-scenarios',
  type: CommandType.MUTATION,
  handler: (accessor, params) => {
    if (!params?.unitId) return false;
    const wb = getTargetWorkbook(accessor, params.unitId);
    const list = (params.scenarios ?? []).map((s) => normalizeSheetScenario(s));
    if (wb) {
      setWorkbookScenarios(wb, list);
    }
    try {
      const tplSvc = accessor.get(ISheetTemplateService);
      const prevMeta = tplSvc.getTemplateMetadata(params.unitId);
      const defaultSid =
        wb?.getActiveSheet()?.getSheetId() ?? wb?.save().sheetOrder?.[0] ?? 'sheet-1';
      tplSvc.setTemplateMetadata(params.unitId, {
        ...prevMeta,
        scenarioList: Tools.deepClone(list),
        scenarios: list.map((sc) => toLegacyWhatIfScenario(sc, defaultSid)),
      });
    } catch {
      // Optional template service
    }
    try {
      const hook = accessor
        .get(IResourceManagerService)
        .getAllResourceHooks()
        .find((h) => (h.pluginName as string) === YUDAO_SHEETS_SCENARIOS);
      hook?.onLoad(params.unitId, Tools.deepClone(list));
    } catch {
      // Optional resource manager
    }
    return true;
  },
};

export function readLiveUnitScenarios(accessor: IAccessor, workbook: Workbook): ISheetScenario[] {
  const unitId = workbook.getUnitId();
  const snapScenarios = getWorkbookScenarios(workbook);
  if (snapScenarios.length > 0) return snapScenarios;
  try {
    const meta = accessor.get(ISheetTemplateService).getTemplateMetadata(unitId);
    const defaultSid =
      workbook.getActiveSheet()?.getSheetId() ?? workbook.save().sheetOrder?.[0] ?? 'sheet-1';
    if (Array.isArray(meta.scenarioList) && meta.scenarioList.length > 0) {
      return meta.scenarioList.map((s) => normalizeSheetScenario(s, defaultSid));
    }
    if (Array.isArray(meta.scenarios) && meta.scenarios.length > 0) {
      return meta.scenarios.map((s) => normalizeSheetScenario(s, defaultSid));
    }
  } catch {
    // Optional template service
  }
  return [];
}

function applyWorksheetCellDiffAtomically(
  accessor: IAccessor,
  workbook: Workbook,
  subUnitId: string,
  nextSheetData: Partial<IWorksheetData>,
  extraRedo?: IMutationInfo[],
  extraUndo?: IMutationInfo[]
): boolean {
  const commandService = accessor.get(ICommandService);
  const undoRedoService = accessor.get(IUndoRedoService);
  const unitId = workbook.getUnitId();
  const worksheet = workbook.getSheetBySheetId(subUnitId);
  if (!worksheet) return false;

  const prevConfig = worksheet.getConfig();
  const prevCells = prevConfig.cellData ?? {};
  const nextCells = nextSheetData.cellData ?? {};

  const mergedMatrix: IObjectMatrixPrimitiveType<Nullable<ICellData>> = {};
  const allRows = new Set<number>([
    ...Object.keys(prevCells).map(Number),
    ...Object.keys(nextCells).map(Number),
  ]);

  for (const r of allRows) {
    if (Number.isNaN(r)) continue;
    mergedMatrix[r] = {};
    const cols = new Set<number>([
      ...Object.keys(prevCells[r] ?? {}).map(Number),
      ...Object.keys(nextCells[r] ?? {}).map(Number),
    ]);
    for (const c of cols) {
      if (Number.isNaN(c)) continue;
      const prevCell = prevCells[r]?.[c];
      const nextCell = nextCells[r]?.[c];
      if (!nextCell) {
        mergedMatrix[r][c] = null;
      } else {
        mergedMatrix[r][c] = {
          ...nextCell,
          s: nextCell.s ?? (prevCell?.s ? null : undefined),
          f: nextCell.f ?? (prevCell?.f ? null : undefined),
          custom: nextCell.custom ?? (prevCell?.custom ? {} : undefined),
        };
      }
    }
  }

  const redoMutations: IMutationInfo[] = [...(extraRedo ?? [])];
  const undoMutations: IMutationInfo[] = [];

  const prevMerges = Tools.deepClone(prevConfig.mergeData ?? []);
  if (prevMerges.length > 0) {
    const rmMergeParams = { unitId, subUnitId, ranges: prevMerges };
    undoMutations.unshift({
      id: AddWorksheetMergeMutation.id,
      params: RemoveMergeUndoMutationFactory(accessor, rmMergeParams),
    });
    redoMutations.push({
      id: RemoveWorksheetMergeMutation.id,
      params: rmMergeParams,
    });
  }

  const setRangeParams = {
    unitId,
    subUnitId,
    cellValue: mergedMatrix,
    isOverrideStyle: true,
  };
  undoMutations.unshift({
    id: SetRangeValuesMutation.id,
    params: SetRangeValuesUndoMutationFactory(accessor, setRangeParams),
  });
  redoMutations.push({
    id: SetRangeValuesMutation.id,
    params: setRangeParams,
  });

  const nextMerges = nextSheetData.mergeData ?? [];
  if (nextMerges.length > 0) {
    const addMergeParams = { unitId, subUnitId, ranges: nextMerges };
    undoMutations.unshift({
      id: RemoveWorksheetMergeMutation.id,
      params: AddMergeUndoMutationFactory(accessor, addMergeParams),
    });
    redoMutations.push({
      id: AddWorksheetMergeMutation.id,
      params: addMergeParams,
    });
  }

  if (extraUndo?.length) {
    undoMutations.push(...extraUndo);
  }

  if (nextSheetData.columnData) {
    prevConfig.columnData = { ...prevConfig.columnData, ...nextSheetData.columnData };
  }
  if (nextSheetData.rowData) {
    prevConfig.rowData = { ...prevConfig.rowData, ...nextSheetData.rowData };
  }

  const res = sequenceExecute(redoMutations, commandService);
  if (res.result) {
    undoRedoService.pushUndoRedo({
      unitID: unitId,
      undoMutations,
      redoMutations,
    });
    try {
      accessor.get(ISheetTemplateService).notifyCanvasRefresh(unitId);
    } catch {
      // Optional template service
    }
    return true;
  }
  return false;
}

export interface ISaveSheetScenarioCommandParams {
  unitId?: string;
  scenario: SheetScenarioInput;
  onSaved?: (scenario: ISheetScenario) => void;
}

export const SaveSheetScenarioCommand: ICommand<ISaveSheetScenarioCommandParams> = {
  id: 'yudao-sheets.command.save-scenario',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.scenario) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;

    const unitId = workbook.getUnitId();
    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const defaultSid =
      workbook.getActiveSheet()?.getSheetId() ?? workbook.save().sheetOrder?.[0] ?? 'sheet-1';

    const prevList = Tools.deepClone(readLiveUnitScenarios(accessor, workbook));
    const normalized = normalizeSheetScenario(params.scenario, defaultSid);
    const nextList = Tools.deepClone(prevList);
    const idx = nextList.findIndex((s) => s.id === normalized.id || s.name === normalized.name);
    if (idx >= 0) {
      normalized.id = params.scenario.id?.trim() || nextList[idx].id;
      nextList[idx] = normalized;
    } else {
      nextList.push(normalized);
    }

    const redoMutations: IMutationInfo[] = [
      { id: SyncSheetScenariosMutation.id, params: { unitId, scenarios: nextList } },
    ];
    const undoMutations: IMutationInfo[] = [
      { id: SyncSheetScenariosMutation.id, params: { unitId, scenarios: prevList } },
    ];

    const ok = commandService.hasCommand(SyncSheetScenariosMutation.id)
      ? sequenceExecute(redoMutations, commandService).result
      : SyncSheetScenariosMutation.handler(accessor, { unitId, scenarios: nextList });

    if (ok) {
      if (commandService.hasCommand(SyncSheetScenariosMutation.id)) {
        undoRedoService.pushUndoRedo({
          unitID: unitId,
          undoMutations,
          redoMutations,
        });
      }
      params.onSaved?.(normalized);
      return true;
    }
    return false;
  },
};

export interface IDeleteSheetScenarioCommandParams {
  unitId?: string;
  scenarioId: string;
}

export const DeleteSheetScenarioCommand: ICommand<IDeleteSheetScenarioCommandParams> = {
  id: 'yudao-sheets.command.delete-scenario',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.scenarioId) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;

    const unitId = workbook.getUnitId();
    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const prevList = Tools.deepClone(readLiveUnitScenarios(accessor, workbook));
    const nextList = prevList.filter(
      (s) => s.id !== params.scenarioId && s.name !== params.scenarioId
    );
    if (nextList.length === prevList.length) return false;

    const redoMutations: IMutationInfo[] = [
      { id: SyncSheetScenariosMutation.id, params: { unitId, scenarios: nextList } },
    ];
    const undoMutations: IMutationInfo[] = [
      { id: SyncSheetScenariosMutation.id, params: { unitId, scenarios: prevList } },
    ];

    const ok = commandService.hasCommand(SyncSheetScenariosMutation.id)
      ? sequenceExecute(redoMutations, commandService).result
      : SyncSheetScenariosMutation.handler(accessor, { unitId, scenarios: nextList });

    if (ok && commandService.hasCommand(SyncSheetScenariosMutation.id)) {
      undoRedoService.pushUndoRedo({
        unitID: unitId,
        undoMutations,
        redoMutations,
      });
    }
    return ok;
  },
};

export type IRunSheetDataTableCommandParams =
  | ({
      unitId?: string;
      mode?: '1var';
      onResult?: (result: IOneVariableDataTableResult) => void;
    } & IOneVariableDataTableOptions)
  | ({
      unitId?: string;
      mode: '2var';
      onResult?: (result: ITwoVariableDataTableResult) => void;
    } & ITwoVariableDataTableOptions);

export const RunSheetDataTableCommand: ICommand<IRunSheetDataTableCommandParams> = {
  id: 'yudao-sheets.command.run-data-table',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params) return false;
    const workbook = getTargetWorkbook(accessor, params.unitId);
    if (!workbook) return false;

    const snap = workbook.save();
    const defaultSid =
      params.sheetId ?? workbook.getActiveSheet()?.getSheetId() ?? snap.sheetOrder?.[0] ?? 'sheet-1';

    if (params.mode === '2var' || 'rowInputCellA1' in params) {
      const twoParams = params as {
        onResult?: (res: ITwoVariableDataTableResult) => void;
      } & ITwoVariableDataTableOptions;
      const res = evaluateTwoVariableDataTable(snap, {
        ...twoParams,
        sheetId: defaultSid,
      });
      twoParams.onResult?.(res);
      if (twoParams.outputTopLeftA1) {
        const outLoc = resolveSheetAndCoords(res.workbook, twoParams.outputTopLeftA1, defaultSid);
        const targetSid = outLoc?.sheetId ?? defaultSid;
        const nextSheet = res.workbook.sheets?.[targetSid];
        if (nextSheet) {
          return applyWorksheetCellDiffAtomically(accessor, workbook, targetSid, nextSheet);
        }
      }
      return true;
    }

    const oneParams = params as {
      onResult?: (res: IOneVariableDataTableResult) => void;
    } & IOneVariableDataTableOptions;
    const res = evaluateOneVariableDataTable(snap, {
      ...oneParams,
      sheetId: defaultSid,
    });
    oneParams.onResult?.(res);
    if (oneParams.outputTopLeftA1) {
      const outLoc = resolveSheetAndCoords(res.workbook, oneParams.outputTopLeftA1, defaultSid);
      const targetSid = outLoc?.sheetId ?? defaultSid;
      const nextSheet = res.workbook.sheets?.[targetSid];
      if (nextSheet) {
        return applyWorksheetCellDiffAtomically(accessor, workbook, targetSid, nextSheet);
      }
    }
    return true;
  },
};

export interface IGenerateScenarioSummaryCommandParams {
  unitId?: string;
  sheetId?: string;
  resultCellsA1?: string[];
  resultCells?: string[];
  summarySheetName?: string;
  activateSummarySheet?: boolean;
}

export const GenerateScenarioSummaryCommand: ICommand<IGenerateScenarioSummaryCommandParams> = {
  id: 'yudao-sheets.command.generate-scenario-summary',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const workbook = getTargetWorkbook(accessor, params?.unitId);
    if (!workbook) return false;

    const unitId = workbook.getUnitId();
    const commandService = accessor.get(ICommandService);
    const undoRedoService = accessor.get(IUndoRedoService);
    const scenarios = readLiveUnitScenarios(accessor, workbook);
    const resultRefs = params?.resultCellsA1 ?? params?.resultCells;
    const summaryName = params?.summarySheetName?.trim() || SCENARIO_SUMMARY_SHEET_NAME;

    const summarySheet = buildScenarioSummaryWorksheet(workbook.save(), resultRefs, {
      scenarios,
      sheetName: summaryName,
      sheetId: params?.sheetId ?? workbook.getActiveSheet()?.getSheetId(),
    });

    const existing = workbook.getSheetBySheetName(summaryName);
    let ok = false;

    if (existing) {
      ok = applyWorksheetCellDiffAtomically(
        accessor,
        workbook,
        existing.getSheetId(),
        summarySheet
      );
    } else {
      const insertIndex = workbook.getSheetSize();
      const redoMutations: IMutationInfo[] = [
        {
          id: InsertSheetMutation.id,
          params: {
            unitId,
            index: insertIndex,
            sheet: Tools.deepClone(summarySheet),
          },
        },
      ];
      const undoMutations: IMutationInfo[] = [
        {
          id: RemoveSheetMutation.id,
          params: {
            unitId,
            subUnitId: summarySheet.id,
          },
        },
      ];
      const res = sequenceExecute(redoMutations, commandService);
      ok = Boolean(res.result);
      if (ok) {
        undoRedoService.pushUndoRedo({
          unitID: unitId,
          undoMutations,
          redoMutations,
        });
      }
    }

    if (ok && params?.activateSummarySheet !== false) {
      const targetSid = existing?.getSheetId() ?? summarySheet.id;
      try {
        commandService.syncExecuteCommand(SetWorksheetActiveOperation.id, {
          unitId,
          subUnitId: targetSid,
        });
      } catch {
        // Optional UI operation in headless tests
      }
    }

    return ok;
  },
};
