import {
  BooleanNumber,
  CellValueType,
  type ICellData,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
} from '@univerjs/core';
import type {
  ISheetCellYudaoMeta,
  ISheetFloatingChart,
  ISheetFillSubmitPayload,
  ISheetFillValidationError,
  ISheetFillValidationResult,
  ISheetPivotConfig,
  ISheetResolvedChartData,
  SheetPivotAggFunc,
} from '../types/sheet-report';

const CN_DIGITS = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];
const CN_RADICES = ['', '拾', '佰', '仟'];
const CN_BIG_RADICES = ['', '万', '亿', '兆'];
const CN_DEC_UNITS = ['角', '分'];

/**
 * Clean-room financial Chinese RMB uppercase converter (`CNMONEY`).
 * Example: `12345.67` -> `'壹万贰仟叁佰肆拾伍元陆角柒分'`
 */
export function formatCnMoney(rawAmount: number | string): string {
  const num = typeof rawAmount === 'number' ? rawAmount : Number(String(rawAmount).replace(/,/g, '').trim());
  if (!Number.isFinite(num)) return String(rawAmount ?? '');
  if (Math.abs(num) < 0.0001) return '零元整';

  const prefix = num < 0 ? '负' : '';
  const absVal = Math.round(Math.abs(num) * 100);
  const integerStr = String(Math.floor(absVal / 100));
  const decVal = absVal % 100;

  let out = '';
  if (Number(integerStr) > 0) {
    let zeroCount = 0;
    const len = integerStr.length;
    for (let i = 0; i < len; i++) {
      const p = len - i - 1;
      const d = Number(integerStr[i]);
      const quotient = Math.floor(p / 4);
      const modulus = p % 4;
      if (d === 0) {
        zeroCount++;
      } else {
        if (zeroCount > 0) {
          out += CN_DIGITS[0];
        }
        zeroCount = 0;
        out += CN_DIGITS[d] + CN_RADICES[modulus];
      }
      if (modulus === 0 && zeroCount < 4) {
        out += CN_BIG_RADICES[quotient];
        zeroCount = 0;
      }
    }
    out += '元';
  }

  if (decVal === 0) {
    out += '整';
  } else {
    const jiao = Math.floor(decVal / 10);
    const fen = decVal % 10;
    if (jiao > 0) {
      out += CN_DIGITS[jiao] + CN_DEC_UNITS[0];
    } else if (Number(integerStr) > 0 && fen > 0) {
      out += CN_DIGITS[0];
    }
    if (fen > 0) {
      out += CN_DIGITS[fen] + CN_DEC_UNITS[1];
    }
  }

  return prefix + out;
}

/**
 * Extracts normalized `ISheetCellYudaoMeta` from `cell.custom`, honoring both
 * `cell.custom.yudaoMeta` and legacy top-level `ajreport` fields (`expand`, `group`, `hideIf`).
 */
export function getCellYudaoMeta(cell: Nullable<ICellData>): ISheetCellYudaoMeta | null {
  const custom = cell?.custom as Record<string, unknown> | undefined;
  if (!custom) return null;
  const nested = (custom.yudaoMeta as ISheetCellYudaoMeta | undefined) ?? {};
  const merged: ISheetCellYudaoMeta = { ...nested };

  if (!merged.expand && (custom.expand === 'v' || custom.expand === 'h' || custom.expand === 'none')) {
    merged.expand = custom.expand;
  }
  if (merged.group === undefined && custom.group !== undefined) {
    merged.group = custom.group === true || custom.group === '1' || custom.group === 1;
  }
  if (!merged.hideIf && typeof custom.hideIf === 'string') {
    merged.hideIf = custom.hideIf;
  }
  if (!merged.leftParentCell && typeof custom.leftParentCell === 'string') {
    merged.leftParentCell = custom.leftParentCell;
  }
  if (!merged.topParentCell && typeof custom.topParentCell === 'string') {
    merged.topParentCell = custom.topParentCell;
  }
  if (merged.fillConfig && !merged.fillConfig.fieldKey && merged.fillConfig.field) {
    merged.fillConfig = {
      ...merged.fillConfig,
      fieldKey: merged.fillConfig.field,
    };
  }
  return Object.keys(merged).length > 0 ? merged : null;
}

function aggregateNumbers(vals: number[], fn: SheetPivotAggFunc): number {
  if (vals.length === 0) return 0;
  switch (fn) {
    case 'COUNT':
      return vals.length;
    case 'SUM':
      return Math.round(vals.reduce((a, b) => a + b, 0) * 100) / 100;
    case 'AVG':
      return Math.round((vals.reduce((a, b) => a + b, 0) / vals.length) * 100) / 100;
    case 'MAX':
      return Math.max(...vals);
    case 'MIN':
      return Math.min(...vals);
  }
}

function parseSimpleRange(
  rangeStr: string | undefined,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): IRange {
  if (rangeStr) {
    const m = rangeStr.trim().match(/^\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)$/);
    if (m) {
      const toCol = (s: string) =>
        s
          .toUpperCase()
          .split('')
          .reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
      const c1 = toCol(m[1]);
      const r1 = Math.max(0, Number(m[2]) - 1);
      const c2 = toCol(m[3]);
      const r2 = Math.max(0, Number(m[4]) - 1);
      return {
        startRow: Math.min(r1, r2),
        endRow: Math.max(r1, r2),
        startColumn: Math.min(c1, c2),
        endColumn: Math.max(c1, c2),
      };
    }
  }

  const rowNums = Object.keys(cellData)
    .map(Number)
    .filter((n) => !Number.isNaN(n))
    .sort((a, b) => a - b);
  if (rowNums.length === 0) {
    return { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 };
  }
  let minR = rowNums[0];
  const maxR = rowNums[rowNums.length - 1];
  const countPopulatedCols = (r: number) =>
    Object.values(cellData[r] ?? {}).filter((c) => {
      if (!c) return false;
      if (c.v != null && String(c.v).trim() !== '') return true;
      return Boolean(getCellYudaoMeta(c)?.diagonal?.text);
    }).length;

  // Prefer dense tabular header row (>= 5 columns) over key-value document metadata rows
  let foundDenseHeader = false;
  for (const r of rowNums) {
    if (countPopulatedCols(r) >= 5) {
      minR = r;
      foundDenseHeader = true;
      break;
    }
  }
  if (!foundDenseHeader) {
    for (const r of rowNums) {
      if (countPopulatedCols(r) >= 2) {
        minR = r;
        break;
      }
    }
  }
  let maxC = 0;
  for (let r = minR; r <= maxR; r++) {
    for (const ck of Object.keys(cellData[r] ?? {}).map(Number)) {
      if (!Number.isNaN(ck)) maxC = Math.max(maxC, ck);
    }
  }
  return { startRow: minR, endRow: maxR, startColumn: 0, endColumn: maxC };
}

/**
 * Clean-room 2D Pivot Table generator for enterprise BI analytics.
 * Builds a complete formatted `IWorksheetData` with Row Dimensions × Column Dimensions × Aggregated Measure
 * plus Row Totals, Column Subtotals, and Grand Total.
 */
export function buildPivotTableSheetData(
  sourceSheet: Partial<IWorksheetData>,
  config: ISheetPivotConfig,
  sheetId = 'sheet-pivot'
): Partial<IWorksheetData> {
  const srcCells = sourceSheet.cellData ?? {};
  const merges = sourceSheet.mergeData ?? [];
  const rng = parseSimpleRange(config.sourceRange, srcCells);
  const headerRow = rng.startRow;

  const resolveCell = (r: number, c: number): Nullable<ICellData> => {
    const direct = srcCells[r]?.[c];
    if (direct?.v != null && String(direct.v).trim() !== '') return direct;
    const hitMerge = merges.find(
      (m) => r >= m.startRow && r <= m.endRow && c >= m.startColumn && c <= m.endColumn
    );
    if (hitMerge) {
      return srcCells[hitMerge.startRow]?.[hitMerge.startColumn] ?? direct;
    }
    return direct;
  };

  const getHeader = (col: number) => {
    const hCell = srcCells[headerRow]?.[col];
    const diagText = getCellYudaoMeta(hCell)?.diagonal?.text;
    if (diagText) {
      const firstPart = diagText.split('|')[0]?.trim();
      if (firstPart) return firstPart;
    }
    const raw = hCell?.v;
    return raw != null && String(raw).trim() !== '' ? String(raw) : `列${col + 1}`;
  };

  const rowDimCols = config.rowDimCols.length > 0 ? config.rowDimCols : [rng.startColumn];
  const colDimCols = config.colDimCols;
  const valCol = config.valueCol;
  const showTotals = config.showSubtotals !== false;

  const rowKeyOrder: string[] = [];
  const rowKeyLabels = new Map<string, string[]>();
  const colKeyOrder: string[] = [];
  const buckets = new Map<string, number[]>();

  for (let r = headerRow + 1; r <= rng.endRow; r++) {
    const rowObj = srcCells[r];
    if (!rowObj) continue;

    // Skip summary/total rows containing aggregate or CNMONEY formulas, or horizontally merged label banners
    const hasSummaryFormula = Object.values(rowObj).some((cell) => {
      const f = String(cell?.f ?? '').toUpperCase();
      return f.includes('SUM(') || f.includes('AVERAGE(') || f.includes('CNMONEY(');
    });
    if (hasSummaryFormula) continue;

    const valCell = rowObj[valCol];
    const rawVal = valCell?.v;
    const numVal = Number(rawVal);
    if (config.aggFunc !== 'COUNT' && (rawVal == null || String(rawVal).trim() === '' || !Number.isFinite(numVal))) {
      continue;
    }

    const rowLabels = rowDimCols.map((c) => String(resolveCell(r, c)?.v ?? '').trim());
    if (rowLabels.every((v) => v === '' || v.startsWith('${') || v.startsWith('#{'))) continue;

    const rKey = rowLabels.join(' / ');
    if (!rowKeyLabels.has(rKey)) {
      rowKeyOrder.push(rKey);
      rowKeyLabels.set(rKey, rowLabels);
    }

    const cKey =
      colDimCols.length > 0
        ? colDimCols.map((c) => String(resolveCell(r, c)?.v ?? '未分类').trim() || '未分类').join(' / ')
        : `${getHeader(valCol)} (${config.aggFunc})`;

    if (!colKeyOrder.includes(cKey)) {
      colKeyOrder.push(cKey);
    }

    const bucketId = `${rKey}__||__${cKey}`;
    if (!buckets.has(bucketId)) buckets.set(bucketId, []);
    if (config.aggFunc === 'COUNT') {
      if (rawVal != null && String(rawVal).trim() !== '') buckets.get(bucketId)!.push(1);
    } else if (Number.isFinite(numVal)) {
      buckets.get(bucketId)!.push(numVal);
    }
  }

  if (colKeyOrder.length === 0) {
    colKeyOrder.push(`${getHeader(valCol)} (${config.aggFunc})`);
  }

  const titleStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 13,
    cl: { rgb: '#1e3a8a' },
    bg: { rgb: '#eff6ff' },
  };
  const headStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 10,
    cl: { rgb: '#ffffff' },
    bg: { rgb: '#2563eb' },
    ht: 2,
    bd: {
      t: { s: 1, cl: { rgb: '#1d4ed8' } },
      b: { s: 1, cl: { rgb: '#1d4ed8' } },
      l: { s: 1, cl: { rgb: '#1d4ed8' } },
      r: { s: 1, cl: { rgb: '#1d4ed8' } },
    },
  };
  const bodyTextStyle: IStyleData = {
    fs: 10,
    bd: {
      t: { s: 1, cl: { rgb: '#cbd5e1' } },
      b: { s: 1, cl: { rgb: '#cbd5e1' } },
      l: { s: 1, cl: { rgb: '#cbd5e1' } },
      r: { s: 1, cl: { rgb: '#cbd5e1' } },
    },
  };
  const bodyNumStyle: IStyleData = {
    ...bodyTextStyle,
    ht: 3,
  };
  const totalStyle: IStyleData = {
    ...bodyNumStyle,
    bl: BooleanNumber.TRUE,
    bg: { rgb: '#f1f5f9' },
    cl: { rgb: '#0f172a' },
  };

  const outCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const totalCols = rowDimCols.length + colKeyOrder.length + (showTotals ? 1 : 0);

  // Row 0: Pivot Title Banner
  outCells[0] = {
    0: {
      v: `📊 数据透视表 — 按【${rowDimCols.map(getHeader).join('/')}】汇总【${getHeader(valCol)} (${config.aggFunc})】`,
      t: CellValueType.STRING,
      s: titleStyle,
    },
  };

  // Row 1: Column Headers
  outCells[1] = {};
  rowDimCols.forEach((colIdx, i) => {
    outCells[1][i] = { v: getHeader(colIdx), t: CellValueType.STRING, s: headStyle };
  });
  colKeyOrder.forEach((cKey, j) => {
    outCells[1][rowDimCols.length + j] = { v: cKey, t: CellValueType.STRING, s: headStyle };
  });
  if (showTotals) {
    outCells[1][totalCols - 1] = { v: '行总计', t: CellValueType.STRING, s: headStyle };
  }

  // Body Rows
  const colAllValues = new Map<string, number[]>();
  const grandAllValues: number[] = [];

  rowKeyOrder.forEach((rKey, rIdx) => {
    const targetR = 2 + rIdx;
    outCells[targetR] = {};
    const labels = rowKeyLabels.get(rKey) ?? [rKey];
    labels.forEach((lbl, i) => {
      outCells[targetR][i] = { v: lbl, t: CellValueType.STRING, s: bodyTextStyle };
    });

    const rowVals: number[] = [];
    colKeyOrder.forEach((cKey, j) => {
      const vals = buckets.get(`${rKey}__||__${cKey}`) ?? [];
      const agg = vals.length > 0 ? aggregateNumbers(vals, config.aggFunc) : 0;
      outCells[targetR][rowDimCols.length + j] = {
        v: agg,
        t: CellValueType.NUMBER,
        s: bodyNumStyle,
      };
      rowVals.push(...vals);
      if (!colAllValues.has(cKey)) colAllValues.set(cKey, []);
      colAllValues.get(cKey)!.push(...vals);
      grandAllValues.push(...vals);
    });

    if (showTotals) {
      outCells[targetR][totalCols - 1] = {
        v: aggregateNumbers(rowVals, config.aggFunc),
        t: CellValueType.NUMBER,
        s: totalStyle,
      };
    }
  });

  // Bottom Grand Total Row
  if (showTotals) {
    const sumRow = 2 + rowKeyOrder.length;
    outCells[sumRow] = {};
    outCells[sumRow][0] = { v: '列总计', t: CellValueType.STRING, s: { ...totalStyle, ht: 1 } };
    for (let i = 1; i < rowDimCols.length; i++) {
      outCells[sumRow][i] = { v: '', t: CellValueType.STRING, s: totalStyle };
    }
    colKeyOrder.forEach((cKey, j) => {
      const vals = colAllValues.get(cKey) ?? [];
      outCells[sumRow][rowDimCols.length + j] = {
        v: aggregateNumbers(vals, config.aggFunc),
        t: CellValueType.NUMBER,
        s: totalStyle,
      };
    });
    outCells[sumRow][totalCols - 1] = {
      v: aggregateNumbers(grandAllValues, config.aggFunc),
      t: CellValueType.NUMBER,
      s: totalStyle,
    };
  }

  const columnData: Record<number, { w: number }> = {};
  for (let c = 0; c < totalCols; c++) {
    columnData[c] = { w: c < rowDimCols.length ? 140 : 120 };
  }

  return {
    id: sheetId,
    name: config.targetSheetName || '数据透视表',
    cellData: outCells,
    columnData,
    mergeData:
      totalCols > 1
        ? [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: totalCols - 1 }]
        : [],
    rowCount: Math.max(40, rowKeyOrder.length + 12),
    columnCount: Math.max(16, totalCols + 4),
  };
}

/**
 * Validates all cells configured with `fillConfig` (`editable: true`) across a workbook.
 */
export function validateSheetFillForm(workbook: IWorkbookData): ISheetFillValidationResult {
  const errors: ISheetFillValidationError[] = [];
  const toColLetter = (col: number) => {
    let n = col + 1;
    let s = '';
    while (n > 0) {
      s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets ?? {})) {
    const sheet = workbook.sheets?.[sheetId];
    if (!sheet?.cellData) continue;
    for (const [rk, rowObj] of Object.entries(sheet.cellData)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, rawCell] of Object.entries(rowObj as Record<string, Nullable<ICellData>>)) {
        const c = Number(ck);
        const cell = rawCell as Nullable<ICellData>;
        if (Number.isNaN(c) || !cell) continue;
        const meta = getCellYudaoMeta(cell);
        const fc = meta?.fillConfig;
        if (!fc?.editable) continue;

        const rawStr = cell.v == null ? '' : String(cell.v).trim();
        const cellRef = `${toColLetter(c)}${r + 1}`;

        if (fc.required && rawStr === '') {
          errors.push({
            sheetId,
            cellRef,
            row: r,
            col: c,
            fieldKey: fc.fieldKey,
            message: `单元格 ${cellRef}（${fc.fieldKey}）为必填项`,
          });
          continue;
        }
        if (rawStr === '') continue;

        if (fc.widget === 'number' || fc.widget === 'money') {
          const num = Number(rawStr);
          if (!Number.isFinite(num)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey: fc.fieldKey,
              message: `单元格 ${cellRef}（${fc.fieldKey}）必须为有效数值`,
            });
          } else {
            if (typeof fc.min === 'number' && num < fc.min) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey: fc.fieldKey,
                message: `单元格 ${cellRef}（${fc.fieldKey}）不能小于 ${fc.min}`,
              });
            }
            if (typeof fc.max === 'number' && num > fc.max) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey: fc.fieldKey,
                message: `单元格 ${cellRef}（${fc.fieldKey}）不能大于 ${fc.max}`,
              });
            }
          }
        }

        if (fc.options && fc.options.length > 0 && !fc.options.includes(rawStr)) {
          errors.push({
            sheetId,
            cellRef,
            row: r,
            col: c,
            fieldKey: fc.fieldKey,
            message: `单元格 ${cellRef}（${fc.fieldKey}）值不在允许枚举内`,
          });
        }

        if (fc.regex) {
          try {
            const re = new RegExp(fc.regex);
            if (!re.test(rawStr)) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey: fc.fieldKey,
                message: `单元格 ${cellRef}（${fc.fieldKey}）格式校验未通过`,
              });
            }
          } catch {
            // Ignore malformed user regex
          }
        }
      }
    }
  }

  return { valid: errors.length === 0, errors };
}

/**
 * Extracts structured scalar fields & multi-row table records from all `fillConfig` cells in `workbook`.
 */
export function extractSheetFillValues(workbook: IWorkbookData): ISheetFillSubmitPayload {
  const fields: Record<string, unknown> = {};
  const rowsByIndex = new Map<number, Record<string, unknown>>();

  for (const sheetId of workbook.sheetOrder ?? Object.keys(workbook.sheets ?? {})) {
    const sheet = workbook.sheets?.[sheetId];
    if (!sheet?.cellData) continue;

    // Count how many rows share the same `fieldKey` to distinguish scalar fields vs detail rows
    const fieldOccurrences = new Map<string, number>();
    for (const rowObj of Object.values(sheet.cellData)) {
      if (!rowObj) continue;
      for (const rawCell of Object.values(rowObj as Record<string, Nullable<ICellData>>)) {
        const fc = getCellYudaoMeta(rawCell)?.fillConfig;
        if (fc?.editable && fc.fieldKey) {
          fieldOccurrences.set(fc.fieldKey, (fieldOccurrences.get(fc.fieldKey) ?? 0) + 1);
        }
      }
    }

    for (const [rk, rowObj] of Object.entries(sheet.cellData)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const rawCell of Object.values(rowObj as Record<string, Nullable<ICellData>>)) {
        const cell = rawCell as Nullable<ICellData>;
        const fc = getCellYudaoMeta(cell)?.fillConfig;
        if (!fc?.editable || !fc.fieldKey) continue;
        const val = cell?.v ?? null;
        if ((fieldOccurrences.get(fc.fieldKey) ?? 0) > 1) {
          if (!rowsByIndex.has(r)) rowsByIndex.set(r, { _rowIndex: r + 1 });
          rowsByIndex.get(r)![fc.fieldKey] = val;
        } else {
          fields[fc.fieldKey] = val;
        }
      }
    }
  }

  const rows = Array.from(rowsByIndex.entries())
    .sort((a, b) => a[0] - b[0])
    .map(([, obj]) => obj);

  return {
    unitId: workbook.id,
    fields,
    rows,
  };
}

/**
 * Resolves `ISheetFloatingChart` ranges (`categoryRange` & `valueRange`) against `sheet.cellData`.
 */
export function resolveSheetChartData(
  sheet: Partial<IWorksheetData> | undefined,
  chart: ISheetFloatingChart
): ISheetResolvedChartData {
  const cells = sheet?.cellData ?? {};
  const catRng = parseSimpleRange(chart.categoryRange, cells);
  const valRng = parseSimpleRange(chart.valueRange, cells);

  const categories: string[] = [];
  for (let r = catRng.startRow; r <= catRng.endRow; r++) {
    const v = cells[r]?.[catRng.startColumn]?.v;
    categories.push(v == null ? `项${r - catRng.startRow + 1}` : String(v));
  }

  const series: Array<{ name: string; values: number[] }> = [];
  for (let c = valRng.startColumn; c <= valRng.endColumn; c++) {
    const headerMaybe =
      valRng.startRow > 0 ? cells[valRng.startRow - 1]?.[c]?.v : undefined;
    const name = headerMaybe != null ? String(headerMaybe) : `系列${c - valRng.startColumn + 1}`;
    const values: number[] = [];
    for (let r = valRng.startRow; r <= valRng.endRow; r++) {
      const raw = Number(cells[r]?.[c]?.v ?? 0);
      values.push(Number.isFinite(raw) ? raw : 0);
    }
    series.push({ name, values });
  }

  if (chart.activeFilterCategory) {
    const idx = categories.indexOf(chart.activeFilterCategory);
    if (idx >= 0) {
      return {
        categories: [categories[idx]],
        series: series.map((s) => ({ name: s.name, values: [s.values[idx] ?? 0] })),
      };
    }
  }

  return { categories, series };
}

function colIdxToA1Letter(idx: number): string {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/**
 * Builds a Pivot-driven floating chart descriptor bound directly to a generated Pivot Sheet
 * Pivot-linked floating chart builder.
 */
export function buildPivotLinkedChart(
  pivotSheet: Partial<IWorksheetData>,
  config: ISheetPivotConfig,
  pivotSheetId: string
): ISheetFloatingChart | null {
  const cells = pivotSheet.cellData ?? {};
  const rowNums = Object.keys(cells)
    .map(Number)
    .filter((n) => !Number.isNaN(n) && n >= 1)
    .sort((a, b) => a - b);
  if (rowNums.length === 0) return null;

  const showTotals = config.showSubtotals !== false;
  const lastDataRow =
    showTotals && rowNums.length > 1 ? rowNums[rowNums.length - 2] : rowNums[rowNums.length - 1];
  const maxCol = Math.max(
    1,
    ...Object.keys(cells[0] ?? {})
      .map(Number)
      .filter((n) => !Number.isNaN(n))
  );
  const targetValCol = maxCol;
  const valColLetter = colIdxToA1Letter(targetValCol);

  return {
    id: `pivot_chart_${pivotSheetId}`,
    sheetId: pivotSheetId,
    title: `${pivotSheet.name || '数据透视表'} · 联动透视图`,
    chartType: config.pivotChartType ?? 'bar',
    categoryRange: `A2:A${lastDataRow + 1}`,
    valueRange: `${valColLetter}2:${valColLetter}${lastDataRow + 1}`,
    left: Math.min(580, (maxCol + 1) * 115 + 24),
    top: 32,
    width: 340,
    height: 210,
  };
}
