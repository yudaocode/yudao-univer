import {
  CellValueType,
  generateRandomId,
  type ICellData,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
  Tools,
} from '@univerjs/core';
import { parseXlsxBytesToWorkbookData } from '../exporter/xlsx-exporter';
import type {
  IImportExcelToFillOptions,
  IImportExcelToFillResult,
  ISheetFillChangeset,
} from '../types/sheet-report';
import {
  evaluateBasicSheetFormulas,
  shiftDownstreamFormulaAfterExpansion,
  shiftRowLocalFormula,
} from './sheet-dataset-engine';
import { getCellYudaoMeta, validateSheetFillForm } from './sheet-pro-analytics';

export interface ISheetFillTrackingData {
  baseline?: Record<string, Record<string, unknown>>;
  deletedRows?: Array<Record<string, unknown>>;
}

function normalizeFillCellVal(val: unknown): unknown {
  if (val === undefined || val === null || val === '') return null;
  return val;
}

function areFillValuesEqual(a: unknown, b: unknown): boolean {
  const na = normalizeFillCellVal(a);
  const nb = normalizeFillCellVal(b);
  if (na === nb) return true;
  if (typeof na === 'number' && typeof nb === 'string' && nb.trim() !== '') {
    return Number(nb) === na;
  }
  if (typeof na === 'string' && typeof nb === 'number' && na.trim() !== '') {
    return Number(na) === nb;
  }
  return false;
}

/**
 * Identifies which rows in `sheet` act as repeating detail fill rows vs scalar single-cell fill fields.
 */
export function detectDetailFillRows(sheet: Partial<IWorksheetData>): {
  detailRows: number[];
  scalarCells: Array<{ row: number; col: number; fieldKey: string }>;
  fillColsOnRow: Map<number, Array<{ col: number; fieldKey: string }>>;
} {
  const cells = sheet.cellData ?? {};
  const fieldRowCount = new Map<string, number>();
  const fillColsOnRow = new Map<number, Array<{ col: number; fieldKey: string }>>();
  const explicitDetailRows = new Set<number>();

  const rowNums = Object.keys(cells)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);

  for (const r of rowNums) {
    const rowObj = cells[r];
    if (!rowObj) continue;
    const cols = Object.keys(rowObj)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
      .sort((a, b) => a - b);

    for (const c of cols) {
      const cell = rowObj[c];
      const custom = cell?.custom as Record<string, unknown> | undefined;
      if (custom?._yudaoRowState === 'original' || custom?._yudaoRowState === 'inserted') {
        explicitDetailRows.add(r);
      }
      const fc = getCellYudaoMeta(cell)?.fillConfig;
      const fieldKey = fc?.fieldKey || fc?.field;
      if (fc?.editable && fieldKey) {
        fieldRowCount.set(fieldKey, (fieldRowCount.get(fieldKey) ?? 0) + 1);
        if (!fillColsOnRow.has(r)) fillColsOnRow.set(r, []);
        fillColsOnRow.get(r)!.push({ col: c, fieldKey });
      }
    }
  }

  const detailRowSet = new Set<number>();
  const scalarCells: Array<{ row: number; col: number; fieldKey: string }> = [];

  for (const [r, list] of fillColsOnRow.entries()) {
    const hasRepeatedField = list.some((item) => (fieldRowCount.get(item.fieldKey) ?? 0) > 1);
    const isTabularDetailRow = explicitDetailRows.has(r) || hasRepeatedField || list.length >= 2;
    if (isTabularDetailRow) {
      detailRowSet.add(r);
    } else {
      for (const item of list) {
        scalarCells.push({ row: r, col: item.col, fieldKey: item.fieldKey });
      }
    }
  }

  return {
    detailRows: Array.from(detailRowSet).sort((a, b) => a - b),
    scalarCells,
    fillColsOnRow,
  };
}

export function getSheetFillTracking(sheet: Partial<IWorksheetData>): ISheetFillTrackingData {
  const custom = (sheet.custom ?? {}) as Record<string, any>;
  return (custom.yudaoFillTracking as ISheetFillTrackingData | undefined) ?? {};
}

export function setSheetFillTracking(
  sheet: Partial<IWorksheetData>,
  tracking: ISheetFillTrackingData
): void {
  const prevCustom = (sheet.custom ?? {}) as Record<string, any>;
  sheet.custom = {
    ...prevCustom,
    yudaoFillTracking: tracking,
  };
}

/**
 * Snapshots baseline values & `_yudaoRowState: 'original'` on existing detail fill rows
 * (idempotent: never overwrites an already-recorded baseline or `'inserted'` row).
 */
export function ensureSheetFillBaseline(sheet: Partial<IWorksheetData>): void {
  const cells = sheet.cellData ?? {};
  const { detailRows, fillColsOnRow } = detectDetailFillRows(sheet);
  if (detailRows.length === 0) return;

  const tracking = Tools.deepClone(getSheetFillTracking(sheet));
  tracking.baseline = tracking.baseline ?? {};
  tracking.deletedRows = tracking.deletedRows ?? [];

  for (const r of detailRows) {
    const rowObj = cells[r];
    if (!rowObj) continue;
    const cols = fillColsOnRow.get(r) ?? [];
    if (cols.length === 0) continue;

    // Determine row state & origin key from first annotated cell on row
    let rowState: 'original' | 'inserted' | undefined;
    let originKey: string | undefined;
    for (const { col } of cols) {
      const cCustom = rowObj[col]?.custom as Record<string, any> | undefined;
      if (cCustom?._yudaoRowState === 'inserted' || cCustom?._yudaoRowState === 'original') {
        rowState = cCustom._yudaoRowState;
      }
      if (typeof cCustom?._yudaoRowOriginKey === 'string' && cCustom._yudaoRowOriginKey) {
        originKey = cCustom._yudaoRowOriginKey;
      }
    }

    if (rowState === 'inserted') continue;
    const finalKey = originKey ?? `orig_r${r}_${generateRandomId(5)}`;
    const record: Record<string, unknown> = {};

    for (const { col, fieldKey } of cols) {
      const cell = rowObj[col];
      if (!cell) continue;
      record[fieldKey] = normalizeFillCellVal(cell.v);
      const prevCustom = (cell.custom ?? {}) as Record<string, any>;
      cell.custom = {
        ...prevCustom,
        _yudaoRowState: 'original',
        _yudaoRowOriginKey: finalKey,
        ...(prevCustom._yudaoOriginalValue === undefined
          ? { _yudaoOriginalValue: normalizeFillCellVal(cell.v) }
          : {}),
      };
    }

    if (!tracking.baseline[finalKey]) {
      tracking.baseline[finalKey] = record;
    }
  }

  setSheetFillTracking(sheet, tracking);
}

export function ensureWorkbookFillBaseline(workbook: IWorkbookData): void {
  for (const sheet of Object.values(workbook.sheets ?? {})) {
    if (sheet) ensureSheetFillBaseline(sheet);
  }
}

/**
 * Computes pure insert/delete detail-row mutations on a `Partial<IWorksheetData>` copy,
 * cloning template fill styles, `yudaoMeta.fillConfig`, and row-relative formulas, and
 * shifting downstream aggregate formulas (`=SUM(...)`).
 */
export function buildInsertedFillWorksheet(
  sourceSheet: Partial<IWorksheetData>,
  options?: { afterRowIndex?: number; initialValues?: Record<string, unknown> }
): { nextSheet: Partial<IWorksheetData>; insertedRowIndex: number } | null {
  const sheet = Tools.deepClone(sourceSheet);
  ensureSheetFillBaseline(sheet);
  const cells = sheet.cellData ?? {};
  const { detailRows, fillColsOnRow } = detectDetailFillRows(sheet);

  // Fallback if sheet has a single 1-column fill row
  let candidateRows = detailRows;
  if (candidateRows.length === 0) {
    candidateRows = Array.from(fillColsOnRow.keys()).sort((a, b) => a - b);
  }
  if (candidateRows.length === 0) return null;

  const afterRow =
    typeof options?.afterRowIndex === 'number'
      ? options.afterRowIndex
      : candidateRows[candidateRows.length - 1];

  const templateRow = fillColsOnRow.has(afterRow)
    ? afterRow
    : candidateRows.reduce((best, r) =>
        Math.abs(r - afterRow) < Math.abs(best - afterRow) ? r : best
      );

  const insertAt = afterRow + 1;
  const originKey = `ins_${generateRandomId(6)}`;
  const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const nextRowData: Record<number, any> = {};

  for (const rk of Object.keys(cells).map(Number)) {
    if (rk < insertAt) {
      nextCells[rk] = cells[rk];
    } else {
      const shiftedRow = rk + 1;
      nextCells[shiftedRow] = {};
      for (const ck of Object.keys(cells[rk] ?? {}).map(Number)) {
        const cloned = Tools.deepClone(cells[rk][ck]);
        if (!cloned) continue;
        if (cloned.f) {
          cloned.f = shiftDownstreamFormulaAfterExpansion(cloned.f, afterRow + 1, 1);
        }
        nextCells[shiftedRow][ck] = cloned;
      }
    }
  }

  for (const rk of Object.keys(sheet.rowData ?? {}).map(Number)) {
    if (rk < insertAt) nextRowData[rk] = sheet.rowData![rk];
    else nextRowData[rk + 1] = sheet.rowData![rk];
  }
  if (sheet.rowData?.[templateRow]) {
    nextRowData[insertAt] = Tools.deepClone(sheet.rowData[templateRow]);
  }

  // Clone template row into `insertAt`
  nextCells[insertAt] = {};
  const tplRowObj = cells[templateRow] ?? {};
  for (const ck of Object.keys(tplRowObj).map(Number)) {
    const tplCell = Tools.deepClone(tplRowObj[ck]);
    if (!tplCell) continue;
    const fc = getCellYudaoMeta(tplCell)?.fillConfig;
    const fieldKey = fc?.fieldKey || fc?.field;

    if (tplCell.f) {
      tplCell.f = shiftRowLocalFormula(tplCell.f, templateRow + 1, insertAt + 1);
      tplCell.v = 0;
    } else if (fc?.editable && fieldKey) {
      const initVal = options?.initialValues?.[fieldKey];
      if (initVal !== undefined && initVal !== null) {
        tplCell.v = initVal as string | number;
        tplCell.t = typeof initVal === 'number' ? CellValueType.NUMBER : CellValueType.STRING;
      } else {
        tplCell.v = '';
        tplCell.t = CellValueType.STRING;
      }
    }

    const prevCustom = (tplCell.custom ?? {}) as Record<string, any>;
    const cleanCustom = { ...prevCustom };
    delete cleanCustom._yudaoOriginalValue;
    cleanCustom._yudaoRowState = 'inserted';
    cleanCustom._yudaoRowOriginKey = originKey;
    tplCell.custom = cleanCustom;

    nextCells[insertAt][ck] = tplCell;
  }

  // Shift merges
  const nextMerges: IRange[] = [];
  for (const m of sheet.mergeData ?? []) {
    if (m.endRow < insertAt) {
      nextMerges.push(m);
    } else if (m.startRow >= insertAt) {
      nextMerges.push({ ...m, startRow: m.startRow + 1, endRow: m.endRow + 1 });
    } else {
      nextMerges.push({ ...m, endRow: m.endRow + 1 });
    }
  }
  // Clone single-row horizontal merges from `templateRow`
  for (const m of sheet.mergeData ?? []) {
    if (m.startRow === templateRow && m.endRow === templateRow) {
      nextMerges.push({ ...m, startRow: insertAt, endRow: insertAt });
    }
  }

  evaluateBasicSheetFormulas(nextCells);

  sheet.cellData = nextCells;
  sheet.rowData = nextRowData;
  sheet.mergeData = nextMerges;
  sheet.rowCount = Math.max(sheet.rowCount ?? 30, (sheet.rowCount ?? 30) + 1);

  return { nextSheet: sheet, insertedRowIndex: insertAt };
}

/**
 * Deletes `rowIndex` from a fill worksheet, recording `'original'` deleted rows in
 * `sheet.custom.yudaoFillTracking.deletedRows`, shifting downstream rows up by 1,
 * and rewriting aggregate formulas cleanly.
 */
export function buildDeletedFillWorksheet(
  sourceSheet: Partial<IWorksheetData>,
  rowIndex: number
): { nextSheet: Partial<IWorksheetData>; nextTracking: ISheetFillTrackingData } | null {
  const sheet = Tools.deepClone(sourceSheet);
  ensureSheetFillBaseline(sheet);
  const cells = sheet.cellData ?? {};
  const targetRowObj = cells[rowIndex];
  if (!targetRowObj) return null;

  const tracking = Tools.deepClone(getSheetFillTracking(sheet));
  tracking.baseline = tracking.baseline ?? {};
  tracking.deletedRows = tracking.deletedRows ?? [];

  let rowState: 'original' | 'inserted' = 'original';
  let originKey: string | undefined;
  const currentRecord: Record<string, unknown> = {};
  let hasFillCell = false;

  for (const ck of Object.keys(targetRowObj).map(Number)) {
    const cell = targetRowObj[ck];
    const custom = cell?.custom as Record<string, any> | undefined;
    if (custom?._yudaoRowState === 'inserted') {
      rowState = 'inserted';
    }
    if (typeof custom?._yudaoRowOriginKey === 'string' && custom._yudaoRowOriginKey) {
      originKey = custom._yudaoRowOriginKey;
    }
    const fc = getCellYudaoMeta(cell)?.fillConfig;
    const fieldKey = fc?.fieldKey || fc?.field;
    if (fc?.editable && fieldKey) {
      hasFillCell = true;
      currentRecord[fieldKey] = normalizeFillCellVal(cell?.v);
    }
  }

  if (hasFillCell && rowState === 'original') {
    const baselineRecord = originKey ? tracking.baseline[originKey] : undefined;
    tracking.deletedRows.push(
      baselineRecord ? { ...baselineRecord } : { ...currentRecord }
    );
  }

  const nextCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const nextRowData: Record<number, any> = {};

  for (const rk of Object.keys(cells)
    .map(Number)
    .sort((a, b) => a - b)) {
    if (rk < rowIndex) {
      nextCells[rk] = cells[rk];
    } else if (rk > rowIndex) {
      const shiftedRow = rk - 1;
      nextCells[shiftedRow] = {};
      for (const ck of Object.keys(cells[rk] ?? {}).map(Number)) {
        const cloned = Tools.deepClone(cells[rk][ck]);
        if (!cloned) continue;
        if (cloned.f) {
          cloned.f = shiftDownstreamFormulaAfterExpansion(cloned.f, rowIndex + 1, -1);
          cloned.f = shiftRowLocalFormula(cloned.f, rk + 1, shiftedRow + 1);
        }
        nextCells[shiftedRow][ck] = cloned;
      }
    }
  }

  for (const rk of Object.keys(sheet.rowData ?? {}).map(Number)) {
    if (rk < rowIndex) nextRowData[rk] = sheet.rowData![rk];
    else if (rk > rowIndex) nextRowData[rk - 1] = sheet.rowData![rk];
  }

  const nextMerges: IRange[] = [];
  for (const m of sheet.mergeData ?? []) {
    if (m.endRow < rowIndex) {
      nextMerges.push(m);
    } else if (m.startRow > rowIndex) {
      nextMerges.push({ ...m, startRow: m.startRow - 1, endRow: m.endRow - 1 });
    } else if (!(m.startRow === rowIndex && m.endRow === rowIndex)) {
      nextMerges.push({
        ...m,
        endRow: Math.max(m.startRow, m.endRow - 1),
      });
    }
  }

  evaluateBasicSheetFormulas(nextCells);

  sheet.cellData = nextCells;
  sheet.rowData = nextRowData;
  sheet.mergeData = nextMerges;
  setSheetFillTracking(sheet, tracking);

  return { nextSheet: sheet, nextTracking: tracking };
}

/**
 * Extracts `{ fields, inserted, updated, deleted, rows }` changeset across all fill sheets in `snapshot`.
 */
export function extractSheetFillChangeset(snapshot: IWorkbookData): ISheetFillChangeset {
  const fields: Record<string, unknown> = {};
  const inserted: Array<Record<string, unknown>> = [];
  const updated: Array<Record<string, unknown>> = [];
  const deleted: Array<Record<string, unknown>> = [];
  const rows: Array<Record<string, unknown>> = [];

  for (const sheetId of snapshot.sheetOrder ?? Object.keys(snapshot.sheets ?? {})) {
    const sheet = snapshot.sheets?.[sheetId];
    if (!sheet?.cellData) continue;

    const { detailRows, scalarCells, fillColsOnRow } = detectDetailFillRows(sheet);
    const tracking = getSheetFillTracking(sheet);

    for (const sc of scalarCells) {
      const cell = sheet.cellData[sc.row]?.[sc.col];
      fields[sc.fieldKey] = normalizeFillCellVal(cell?.v);
    }

    for (const delRec of tracking.deletedRows ?? []) {
      deleted.push({ ...delRec });
    }

    for (const r of detailRows) {
      const rowObj = sheet.cellData[r] ?? {};
      const cols = fillColsOnRow.get(r) ?? [];
      if (cols.length === 0) continue;

      const rec: Record<string, unknown> = {};
      let rowState: 'original' | 'inserted' = 'original';
      let originKey: string | undefined;
      let dirtyByCellMeta = false;
      let hasCellBaseline = false;

      for (const { col, fieldKey } of cols) {
        const cell = rowObj[col];
        const val = normalizeFillCellVal(cell?.v);
        rec[fieldKey] = val;

        const custom = cell?.custom as Record<string, any> | undefined;
        if (custom?._yudaoRowState === 'inserted') {
          rowState = 'inserted';
        }
        if (typeof custom?._yudaoRowOriginKey === 'string' && custom._yudaoRowOriginKey) {
          originKey = custom._yudaoRowOriginKey;
        }
        if (custom && '_yudaoOriginalValue' in custom) {
          hasCellBaseline = true;
          if (!areFillValuesEqual(val, custom._yudaoOriginalValue)) {
            dirtyByCellMeta = true;
          }
        }
      }

      rows.push(rec);

      if (rowState === 'inserted') {
        inserted.push(rec);
      } else {
        const baselineRow = originKey ? tracking.baseline?.[originKey] : undefined;
        let isUpdated = false;
        if (baselineRow) {
          isUpdated = cols.some(
            ({ fieldKey }) => !areFillValuesEqual(rec[fieldKey], baselineRow[fieldKey])
          );
        } else if (hasCellBaseline) {
          isUpdated = dirtyByCellMeta;
        }
        if (isUpdated) {
          updated.push(rec);
        }
      }
    }
  }

  return {
    unitId: snapshot.id,
    fields,
    inserted,
    updated,
    deleted,
    rows,
  };
}

/**
 * Parses uploaded `.xlsx` bytes via `parseXlsxBytesToWorkbookData`, matches uploaded headers
 * (or field names) to `fillConfig` columns on `targetSnapshot`, populates/appends detail rows,
 * and returns `{ snapshot, importedRowCount, validation }`.
 */
export async function importExcelIntoFillWorkbook(
  targetSnapshot: IWorkbookData,
  uploadedXlsxBytes: Uint8Array,
  options?: IImportExcelToFillOptions
): Promise<IImportExcelToFillResult> {
  const nextSnapshot = Tools.deepClone(targetSnapshot);
  ensureWorkbookFillBaseline(nextSnapshot);

  const importedWb = await parseXlsxBytesToWorkbookData(uploadedXlsxBytes, 'FillUpload');
  const uploadSheetId =
    importedWb.sheetOrder?.[0] ?? Object.keys(importedWb.sheets ?? {})[0];
  const uploadSheet = uploadSheetId ? importedWb.sheets?.[uploadSheetId] : undefined;
  const uploadCells = uploadSheet?.cellData ?? {};

  const targetSheetIds = options?.sheetId
    ? [options.sheetId]
    : nextSnapshot.sheetOrder ?? Object.keys(nextSnapshot.sheets ?? {});

  let targetSid: string | undefined;
  for (const sid of targetSheetIds) {
    const sh = nextSnapshot.sheets?.[sid];
    if (!sh) continue;
    const { detailRows, fillColsOnRow } = detectDetailFillRows(sh);
    if (detailRows.length > 0 || fillColsOnRow.size > 0) {
      targetSid = sid;
      break;
    }
  }

  if (!targetSid || !nextSnapshot.sheets[targetSid]) {
    return {
      snapshot: nextSnapshot,
      importedRowCount: 0,
      validation: validateSheetFillForm(nextSnapshot),
    };
  }

  let workingSheet: Partial<IWorksheetData> = nextSnapshot.sheets[targetSid];
  const { detailRows, fillColsOnRow } = detectDetailFillRows(workingSheet);
  const effectiveFillRows =
    detailRows.length > 0 ? detailRows : Array.from(fillColsOnRow.keys()).sort((a, b) => a - b);
  const firstFillRow = effectiveFillRows[0];

  if (firstFillRow === undefined) {
    return {
      snapshot: nextSnapshot,
      importedRowCount: 0,
      validation: validateSheetFillForm(nextSnapshot),
    };
  }

  const tplCols = fillColsOnRow.get(firstFillRow) ?? [];
  // Build case-insensitive header/fieldKey -> `fieldKey` lookup
  const aliasToFieldKey = new Map<string, string>();
  const normKey = (s: string) => s.trim().toLowerCase();

  for (const { col, fieldKey } of tplCols) {
    aliasToFieldKey.set(normKey(fieldKey), fieldKey);
    // Also check target sheet header cell directly above `firstFillRow`
    for (let hr = firstFillRow - 1; hr >= Math.max(0, firstFillRow - 2); hr--) {
      const hdrVal = workingSheet.cellData?.[hr]?.[col]?.v;
      if (hdrVal != null && String(hdrVal).trim() !== '') {
        aliasToFieldKey.set(normKey(String(hdrVal)), fieldKey);
        break;
      }
    }
  }
  if (options?.columnMapping) {
    for (const [hdr, fKey] of Object.entries(options.columnMapping)) {
      aliasToFieldKey.set(normKey(hdr), fKey);
    }
  }

  // Match uploaded header row columns to `fieldKey`
  const headerRowIdx = options?.headerRowIndex ?? 0;
  const uploadedHeaderRow = uploadCells[headerRowIdx] ?? {};
  const uploadedColToField = new Map<number, string>();
  for (const [ck, cell] of Object.entries(uploadedHeaderRow)) {
    const c = Number(ck);
    if (Number.isNaN(c) || cell?.v == null) continue;
    const matched = aliasToFieldKey.get(normKey(String(cell.v)));
    if (matched) {
      uploadedColToField.set(c, matched);
    }
  }

  // Fallback: if no header matched on row 0, map positionally to `tplCols`
  if (uploadedColToField.size === 0 && tplCols.length > 0) {
    tplCols.forEach((tc, idx) => {
      uploadedColToField.set(idx, tc.fieldKey);
    });
  }

  const uploadRowIndices = Object.keys(uploadCells)
    .map(Number)
    .filter((r) => !Number.isNaN(r) && r > headerRowIdx)
    .sort((a, b) => a - b);

  const parsedUploadRecords: Array<Record<string, unknown>> = [];
  for (const ur of uploadRowIndices) {
    const uRowObj = uploadCells[ur] ?? {};
    const rowDataMap: Record<string, unknown> = {};
    let hasNonEmpty = false;
    for (const [uCol, fieldKey] of uploadedColToField.entries()) {
      const rawVal = uRowObj[uCol]?.v;
      if (rawVal !== undefined && rawVal !== null && String(rawVal).trim() !== '') {
        hasNonEmpty = true;
        rowDataMap[fieldKey] = rawVal;
      }
    }
    if (hasNonEmpty) {
      parsedUploadRecords.push(rowDataMap);
    }
  }

  if (parsedUploadRecords.length === 0) {
    return {
      snapshot: nextSnapshot,
      importedRowCount: 0,
      validation: validateSheetFillForm(nextSnapshot),
    };
  }

  // Check if existing fill rows are completely blank (or `mode === 'replace'`)
  const isFillRowBlank = (r: number): boolean => {
    const cols = fillColsOnRow.get(r) ?? tplCols;
    return cols.every(({ col }) => {
      const v = workingSheet.cellData?.[r]?.[col]?.v;
      return v === undefined || v === null || String(v).trim() === '';
    });
  };

  if (options?.mode === 'replace' && effectiveFillRows.length > 1) {
    for (let i = effectiveFillRows.length - 1; i >= 1; i--) {
      const deleted = buildDeletedFillWorksheet(workingSheet, effectiveFillRows[i]);
      if (deleted) workingSheet = deleted.nextSheet;
    }
  }

  let recCursor = 0;
  const refreshed = detectDetailFillRows(workingSheet);
  const currentRows =
    refreshed.detailRows.length > 0
      ? refreshed.detailRows
      : Array.from(refreshed.fillColsOnRow.keys()).sort((a, b) => a - b);

  // Populate blank existing rows first (or overwrite first row when `mode === 'replace'`)
  for (const r of currentRows) {
    if (recCursor >= parsedUploadRecords.length) break;
    const rowWasBlank = isFillRowBlank(r);
    if (options?.mode === 'replace' || rowWasBlank) {
      const rec = parsedUploadRecords[recCursor++];
      const cols = refreshed.fillColsOnRow.get(r) ?? tplCols;
      const newOriginKey = `ins_${generateRandomId(6)}`;
      for (const { col, fieldKey } of cols) {
        const cell = workingSheet.cellData?.[r]?.[col];
        if (!cell || cell.f) continue;
        const val = rec[fieldKey];
        if (val !== undefined) {
          cell.v = val as string | number;
          cell.t = typeof val === 'number' ? CellValueType.NUMBER : CellValueType.STRING;
        } else if (options?.mode === 'replace') {
          cell.v = '';
          cell.t = CellValueType.STRING;
        }
        if (rowWasBlank) {
          const prevCustom = (cell.custom ?? {}) as Record<string, any>;
          const prevKey = prevCustom._yudaoRowOriginKey;
          const tracking = getSheetFillTracking(workingSheet);
          if (prevKey && tracking.baseline?.[prevKey]) {
            delete tracking.baseline[prevKey];
          }
          delete prevCustom._yudaoOriginalValue;
          cell.custom = {
            ...prevCustom,
            _yudaoRowState: 'inserted',
            _yudaoRowOriginKey: newOriginKey,
          };
        }
      }
    }
  }

  // Append remaining uploaded records via `buildInsertedFillWorksheet`
  let lastTargetRow = currentRows[currentRows.length - 1] ?? firstFillRow;
  while (recCursor < parsedUploadRecords.length) {
    const rec = parsedUploadRecords[recCursor++];
    const res = buildInsertedFillWorksheet(workingSheet, {
      afterRowIndex: lastTargetRow,
      initialValues: rec,
    });
    if (!res) break;
    workingSheet = res.nextSheet;
    lastTargetRow = res.insertedRowIndex;
  }

  if (workingSheet.cellData) {
    evaluateBasicSheetFormulas(workingSheet.cellData);
  }

  nextSnapshot.sheets[targetSid] = workingSheet as IWorksheetData;
  const validation = validateSheetFillForm(nextSnapshot);

  return {
    snapshot: nextSnapshot,
    importedRowCount: parsedUploadRecords.length,
    validation,
  };
}

/** Alias for `importExcelIntoFillWorkbook` */
export const importExcelIntoFillSheet = importExcelIntoFillWorkbook;
