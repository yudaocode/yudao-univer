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
  Tools,
} from '@univerjs/core';
import type { ISheetIoAdapter, ISheetIoService } from '../services/sheet-io.service';
import type {
  ISheetCellYudaoMeta,
  ISheetFillSubmitPayload,
  ISheetFillValidationError,
  ISheetFillValidationResult,
  ISheetFloatingChart,
  ISheetPivotConfig,
  ISheetReportPackage,
  ISheetResolvedChartData,
  ISheetTemplateMetadata,
  SheetPivotAggFunc,
  SheetValidatorPreset,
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
  if (!merged.zoneId && typeof custom.zoneId === 'string') {
    merged.zoneId = custom.zoneId;
  }
  if (merged.independentZone === undefined && typeof custom.independentZone === 'boolean') {
    merged.independentZone = custom.independentZone;
  }
  if (
    !merged.zoneMode &&
    (custom.zoneMode === 'shared' || custom.zoneMode === 'independent')
  ) {
    merged.zoneMode = custom.zoneMode;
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
    cl: { rgb: '#1b1c1f' },
    bg: { rgb: '#ffffff' },
  };
  const headStyle: IStyleData = {
    bl: BooleanNumber.TRUE,
    fs: 10,
    cl: { rgb: '#1b1c1f' },
    bg: { rgb: '#f9fafb' },
    ht: 2,
    bd: {
      t: { s: 1, cl: { rgb: '#e3e5ea' } },
      b: { s: 1, cl: { rgb: '#e3e5ea' } },
      l: { s: 1, cl: { rgb: '#e3e5ea' } },
      r: { s: 1, cl: { rgb: '#e3e5ea' } },
    },
  };
  const bodyTextStyle: IStyleData = {
    fs: 10,
    cl: { rgb: '#31363f' },
    bd: {
      t: { s: 1, cl: { rgb: '#e3e5ea' } },
      b: { s: 1, cl: { rgb: '#e3e5ea' } },
      l: { s: 1, cl: { rgb: '#e3e5ea' } },
      r: { s: 1, cl: { rgb: '#e3e5ea' } },
    },
  };
  const bodyNumStyle: IStyleData = {
    ...bodyTextStyle,
    ht: 3,
  };
  const totalStyle: IStyleData = {
    ...bodyNumStyle,
    bl: BooleanNumber.TRUE,
    bg: { rgb: '#f3f5ff' },
    cl: { rgb: '#2c53f1' },
  };

  const outCells: IObjectMatrixPrimitiveType<ICellData> = {};
  const totalCols = rowDimCols.length + colKeyOrder.length + (showTotals ? 1 : 0);

  // Row 0: Pivot Title Banner
  outCells[0] = {
    0: {
      v: `数据透视表 — 按【${rowDimCols.map(getHeader).join('/')}】汇总【${getHeader(valCol)} (${config.aggFunc})】`,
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

const ID_CARD_WEIGHTS = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2];
const ID_CARD_CHECKSUM_CHARS = ['1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2'];

function isValidChineseIdCard18(value: string): boolean {
  if (!/^[1-9]\d{5}(18|19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\d{3}[\dXx]$/.test(value)) {
    return false;
  }
  const year = Number(value.slice(6, 10));
  const month = Number(value.slice(10, 12));
  const day = Number(value.slice(12, 14));
  const dateObj = new Date(year, month - 1, day);
  if (
    dateObj.getFullYear() !== year ||
    dateObj.getMonth() + 1 !== month ||
    dateObj.getDate() !== day
  ) {
    return false;
  }
  let sum = 0;
  for (let i = 0; i < 17; i++) {
    sum += Number(value[i]) * ID_CARD_WEIGHTS[i];
  }
  return ID_CARD_CHECKSUM_CHARS[sum % 11] === value[17].toUpperCase();
}

export function validateValueWithPreset(
  preset: SheetValidatorPreset,
  rawStr: string
): { valid: boolean; label: string } {
  switch (preset) {
    case 'idCard':
      return { valid: isValidChineseIdCard18(rawStr), label: '18位身份证号码（含校验位）' };
    case 'mobile':
      return { valid: /^1[3-9]\d{9}$/.test(rawStr), label: '11位中国大陆手机号码' };
    case 'creditCode':
      return {
        valid: /^[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}$/.test(rawStr),
        label: '18位统一社会信用代码',
      };
    case 'plateNumber':
      return {
        valid: /^[京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼使领][A-HJ-NP-Z][A-HJ-NP-Z0-9]{4,5}[A-HJ-NP-Z0-9挂学警港澳使领]$/.test(
          rawStr
        ),
        label: '中国机动车车牌号',
      };
    case 'email':
      return {
        valid: /^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$/.test(rawStr),
        label: '电子邮箱地址',
      };
    case 'postalCode':
      return { valid: /^\d{6}$/.test(rawStr), label: '6位邮政编码' };
  }
}

/**
 * Validates all cells configured with `fillConfig` (`editable: true`) across a workbook,
 * supporting all 18 fill widget types, built-in Chinese enterprise `validatorPreset` rules,
 * custom regexes, numeric bounds, and in-sheet uniqueness checks.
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
    const seenUniqueByField = new Map<string, Map<string, string>>();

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

        const fieldKey = fc.fieldKey || fc.field || `col_${c}`;
        const rawStr = cell.v == null ? '' : String(cell.v).trim();
        const cellRef = `${toColLetter(c)}${r + 1}`;

        if (fc.required && rawStr === '') {
          errors.push({
            sheetId,
            cellRef,
            row: r,
            col: c,
            fieldKey,
            message: `单元格 ${cellRef}（${fieldKey}）为必填项`,
          });
          continue;
        }
        if (rawStr === '') continue;

        if (fc.widget === 'number' || fc.widget === 'money') {
          const num = Number(rawStr.replace(/,/g, ''));
          if (!Number.isFinite(num)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）必须为有效数值`,
            });
          } else {
            if (typeof fc.min === 'number' && num < fc.min) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）不能小于 ${fc.min}`,
              });
            }
            if (typeof fc.max === 'number' && num > fc.max) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）不能大于 ${fc.max}`,
              });
            }
          }
        } else if (fc.widget === 'time') {
          if (!/^([01]?\d|2[0-3]):[0-5]\d(:[0-5]\d)?$/.test(rawStr)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）必须为有效时间格式（HH:mm）`,
            });
          }
        } else if (fc.widget === 'color') {
          if (!/^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$|^rgba?\(/i.test(rawStr)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）必须为有效颜色值（如 #2563EB）`,
            });
          }
        }

        if (fc.options && fc.options.length > 0) {
          if (fc.widget === 'checkboxGroup') {
            const parts = rawStr
              .split(/[,，;；|]+/)
              .map((s) => s.trim())
              .filter(Boolean);
            if (parts.some((p) => !fc.options!.includes(p))) {
              errors.push({
                sheetId,
                cellRef,
                row: r,
                col: c,
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）包含不在允许枚举内的多选项`,
              });
            }
          } else if (!fc.options.includes(rawStr)) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）值不在允许枚举内`,
            });
          }
        }

        if (fc.validatorPreset) {
          const presetRes = validateValueWithPreset(fc.validatorPreset, rawStr);
          if (!presetRes.valid) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）不符合${presetRes.label}规范`,
            });
          }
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
                fieldKey,
                message: `单元格 ${cellRef}（${fieldKey}）格式校验未通过`,
              });
            }
          } catch {
            // Ignore malformed user regex
          }
        }

        if (fc.unique || fc.checkUnique) {
          let fieldMap = seenUniqueByField.get(fieldKey);
          if (!fieldMap) {
            fieldMap = new Map<string, string>();
            seenUniqueByField.set(fieldKey, fieldMap);
          }
          const prevRef = fieldMap.get(rawStr);
          if (prevRef) {
            errors.push({
              sheetId,
              cellRef,
              row: r,
              col: c,
              fieldKey,
              message: `单元格 ${cellRef}（${fieldKey}）与 ${prevRef} 值重复`,
            });
          } else {
            fieldMap.set(rawStr, cellRef);
          }
        }
      }
    }
  }

  return { valid: errors.length === 0, errors };
}

/**
 * Asynchronous fill form validator combining synchronous `validateSheetFillForm` rules
 * with backend/host `onCheckUnique` uniqueness verification.
 */
export async function validateSheetFillFormAsync(
  workbook: IWorkbookData,
  ioServiceOrAdapter?:
    | Pick<ISheetIoService, 'getAdapter' | 'checkCellUnique'>
    | ISheetIoAdapter
): Promise<ISheetFillValidationResult> {
  const syncResult = validateSheetFillForm(workbook);
  const errors: ISheetFillValidationError[] = [...syncResult.errors];

  const checkFn:
    | ((params: {
        unitId: string;
        sheetId: string;
        cellRef: string;
        fieldKey: string;
        value: unknown;
      }) => Promise<{ unique: boolean; message?: string }>)
    | undefined = (() => {
    if (!ioServiceOrAdapter) return undefined;
    if ('checkCellUnique' in ioServiceOrAdapter && typeof ioServiceOrAdapter.checkCellUnique === 'function') {
      const adapter = ioServiceOrAdapter.getAdapter?.();
      if (adapter && !adapter.onCheckUnique) return undefined;
      return (p) => ioServiceOrAdapter.checkCellUnique(p);
    }
    if ('onCheckUnique' in ioServiceOrAdapter && typeof ioServiceOrAdapter.onCheckUnique === 'function') {
      return (p) => ioServiceOrAdapter.onCheckUnique!(p);
    }
    return undefined;
  })();

  if (!checkFn) {
    return { valid: errors.length === 0, errors };
  }

  const toColLetter = (col: number) => {
    let n = col + 1;
    let s = '';
    while (n > 0) {
      s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };

  // Check if any cell explicitly opted into `unique` / `checkUnique`
  let hasExplicitUniqueCells = false;
  for (const sheet of Object.values(workbook.sheets ?? {})) {
    for (const rowObj of Object.values(sheet?.cellData ?? {})) {
      for (const cell of Object.values((rowObj ?? {}) as Record<string, Nullable<ICellData>>)) {
        const fc = getCellYudaoMeta(cell)?.fillConfig;
        if (fc?.editable && (fc.unique || fc.checkUnique)) {
          hasExplicitUniqueCells = true;
          break;
        }
      }
      if (hasExplicitUniqueCells) break;
    }
    if (hasExplicitUniqueCells) break;
  }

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
        const fc = getCellYudaoMeta(cell)?.fillConfig;
        if (!fc?.editable) continue;
        if (hasExplicitUniqueCells && !fc.unique && !fc.checkUnique) continue;

        const rawStr = cell.v == null ? '' : String(cell.v).trim();
        if (rawStr === '') continue;

        const fieldKey = fc.fieldKey || fc.field || `col_${c}`;
        const cellRef = `${toColLetter(c)}${r + 1}`;
        const uniqueRes = await checkFn({
          unitId: workbook.id,
          sheetId,
          cellRef,
          fieldKey,
          value: cell.v,
        });
        if (!uniqueRes.unique) {
          errors.push({
            sheetId,
            cellRef,
            row: r,
            col: c,
            fieldKey,
            message:
              uniqueRes.message || `单元格 ${cellRef}（${fieldKey}）未通过唯一性校验（值已存在）`,
          });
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
  const firstDataRow = rowNums.includes(2) ? 2 : 1;
  const lastDataRow =
    showTotals && rowNums.length > 1 ? rowNums[rowNums.length - 2] : rowNums[rowNums.length - 1];
  const headerRowObj = cells[firstDataRow - 1] ?? cells[0] ?? {};
  const maxCol = Math.max(
    1,
    ...Object.keys(headerRowObj)
      .map(Number)
      .filter((n) => !Number.isNaN(n))
  );
  const targetValCol = maxCol;
  const valColLetter = colIdxToA1Letter(targetValCol);
  const startOneBased = firstDataRow + 1;
  const endOneBased = Math.max(startOneBased, lastDataRow + 1);

  return {
    id: `pivot_chart_${pivotSheetId}`,
    sheetId: pivotSheetId,
    title: `${pivotSheet.name || '数据透视表'} · 联动透视图`,
    chartType: config.pivotChartType ?? 'bar',
    categoryRange: `A${startOneBased}:A${endOneBased}`,
    valueRange: `${valColLetter}${startOneBased}:${valColLetter}${endOneBased}`,
    left: Math.min(580, (maxCol + 1) * 115 + 24),
    top: 32,
    width: 340,
    height: 210,
  };
}

function escapeSvgText(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Pure-TS vector SVG renderer supporting all 12 enterprise BI chart types:
 * `bar`, `stackedBar`, `horizontalBar`, `line`, `area`, `dualAxis`, `pie`, `doughnut`, `rose`, `funnel`, `radar`, `gauge`.
 */
export function renderSheetChartSvg(
  chart: ISheetFloatingChart,
  data: ISheetResolvedChartData
): string {
  const palette = chart.palette ?? [
    '#2563eb',
    '#10b981',
    '#f59e0b',
    '#8b5cf6',
    '#ec4899',
    '#06b6d4',
  ];
  const primaryVals = data.series[0]?.values ?? [];
  const cats = data.categories;
  const maxVal = Math.max(1, ...primaryVals.map((v) => Math.abs(v)));
  const cType = chart.chartType;

  if (cType === 'pie' || cType === 'doughnut' || cType === 'rose') {
    const total = primaryVals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
    let accAngle = -Math.PI / 2;
    const cx = 75;
    const cy = 68;
    const maxR = 48;
    const count = Math.max(1, primaryVals.length);

    const slices = primaryVals
      .map((v, i) => {
        const posV = Math.max(0, v);
        const start = cType === 'rose' ? -Math.PI / 2 + (i / count) * Math.PI * 2 : accAngle;
        const sweep = cType === 'rose' ? (1 / count) * Math.PI * 2 : (posV / total) * Math.PI * 2;
        const end = start + sweep;
        accAngle = end;
        const r = cType === 'rose' ? 12 + (posV / maxVal) * (maxR - 12) : maxR;
        const x1 = cx + r * Math.cos(start);
        const y1 = cy + r * Math.sin(start);
        const x2 = cx + r * Math.cos(end);
        const y2 = cy + r * Math.sin(end);
        const largeArc = sweep > Math.PI ? 1 : 0;
        const d =
          sweep >= Math.PI * 1.998
            ? `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
            : `M ${cx} ${cy} L ${x1.toFixed(1)} ${y1.toFixed(1)} A ${r.toFixed(1)} ${r.toFixed(1)} 0 ${largeArc} 1 ${x2.toFixed(1)} ${y2.toFixed(1)} Z`;
        return `<path data-series-index="${i}" data-category="${escapeSvgText(cats[i] ?? '')}" d="${d}" fill="${palette[i % palette.length]}" stroke="#ffffff" stroke-width="1.2"/>`;
      })
      .join('');

    const legend = cats
      .slice(0, 5)
      .map(
        (c, i) =>
          `<g transform="translate(142, ${20 + i * 22})"><rect width="10" height="10" rx="2" fill="${palette[i % palette.length]}"/><text x="15" y="9" font-size="9.5" fill="#334155">${escapeSvgText(c.slice(0, 8))} (${primaryVals[i] ?? 0})</text></g>`
      )
      .join('');

    const innerHole =
      cType === 'doughnut' ? `<circle cx="${cx}" cy="${cy}" r="24" fill="#ffffff"/>` : '';

    return `<svg data-chart-type="${cType}" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg">${slices}${innerHole}${legend}</svg>`;
  }

  if (cType === 'gauge') {
    const first = primaryVals[0] ?? 0;
    const sum = primaryVals.reduce((a, b) => a + b, 0);
    const pct = Math.min(1, Math.max(0, sum > 0 ? first / sum : 0.72));
    const endAngle = Math.PI + pct * Math.PI;
    const x2 = 130 + 54 * Math.cos(endAngle);
    const y2 = 104 + 54 * Math.sin(endAngle);
    const nx = 130 + 40 * Math.cos(endAngle);
    const ny = 104 + 40 * Math.sin(endAngle);
    return `<svg data-chart-type="gauge" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg"><path d="M 76 104 A 54 54 0 0 1 184 104" fill="none" stroke="#e2e8f0" stroke-width="14" stroke-linecap="round"/><path data-series-index="0" d="M 76 104 A 54 54 0 0 1 ${x2.toFixed(1)} ${y2.toFixed(1)}" fill="none" stroke="#2563eb" stroke-width="14" stroke-linecap="round"/><line x1="130" y1="104" x2="${nx.toFixed(1)}" y2="${ny.toFixed(1)}" stroke="#0f172a" stroke-width="2"/><circle cx="130" cy="104" r="3.5" fill="#0f172a"/><text x="130" y="94" text-anchor="middle" font-size="16" font-weight="800" fill="#0f172a">${Math.round(pct * 100)}%</text><text x="130" y="122" text-anchor="middle" font-size="10" fill="#64748b">总计: ${Math.round(sum * 100) / 100}</text></svg>`;
  }

  if (cType === 'funnel') {
    const count = Math.max(1, primaryVals.length);
    const stageH = Math.min(24, 108 / count);
    const centerX = 110;
    const maxHalfW = 78;
    const stages = primaryVals
      .map((v, i) => {
        const curRatio = Math.max(0.14, Math.max(0, v) / maxVal);
        const nextVal = i + 1 < primaryVals.length ? primaryVals[i + 1] : v * 0.65;
        const nextRatio = Math.max(0.1, Math.max(0, nextVal) / maxVal);
        const topY = 12 + i * (stageH + 2);
        const botY = topY + stageH;
        const w1 = curRatio * maxHalfW;
        const w2 = nextRatio * maxHalfW;
        const pts = `${(centerX - w1).toFixed(1)},${topY.toFixed(1)} ${(centerX + w1).toFixed(1)},${topY.toFixed(1)} ${(centerX + w2).toFixed(1)},${botY.toFixed(1)} ${(centerX - w2).toFixed(1)},${botY.toFixed(1)}`;
        return `<g data-series-index="${i}" data-category="${escapeSvgText(cats[i] ?? '')}"><polygon points="${pts}" fill="${palette[i % palette.length]}"/><text x="196" y="${(topY + stageH * 0.68).toFixed(1)}" font-size="9" fill="#334155">${escapeSvgText((cats[i] ?? '').slice(0, 6))}: ${v}</text></g>`;
      })
      .join('');
    return `<svg data-chart-type="funnel" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg">${stages}</svg>`;
  }

  if (cType === 'radar') {
    const count = Math.max(3, primaryVals.length);
    const cx = 130;
    const cy = 70;
    const rMax = 48;
    const rings = [0.35, 0.7, 1]
      .map((ratio) => {
        const rPts = Array.from({ length: count }, (_, i) => {
          const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
          return `${(cx + rMax * ratio * Math.cos(ang)).toFixed(1)},${(cy + rMax * ratio * Math.sin(ang)).toFixed(1)}`;
        }).join(' ');
        return `<polygon points="${rPts}" fill="none" stroke="#cbd5e1" stroke-width="0.8"/>`;
      })
      .join('');
    const dataPts = Array.from({ length: count }, (_, i) => {
      const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
      const v = Math.max(0, primaryVals[i] ?? 0);
      const rad = (v / maxVal) * rMax;
      return `${(cx + rad * Math.cos(ang)).toFixed(1)},${(cy + rad * Math.sin(ang)).toFixed(1)}`;
    }).join(' ');
    const labels = Array.from({ length: count }, (_, i) => {
      const ang = -Math.PI / 2 + (i / count) * Math.PI * 2;
      const lx = cx + (rMax + 14) * Math.cos(ang);
      const ly = cy + (rMax + 12) * Math.sin(ang);
      return `<text x="${lx.toFixed(1)}" y="${ly.toFixed(1)}" text-anchor="middle" font-size="8.5" fill="#475569">${escapeSvgText((cats[i] ?? `维${i + 1}`).slice(0, 5))}</text>`;
    }).join('');
    return `<svg data-chart-type="radar" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg">${rings}<polygon data-series-index="0" points="${dataPts}" fill="rgba(37,99,235,0.22)" stroke="#2563eb" stroke-width="2"/>${labels}</svg>`;
  }

  if (cType === 'horizontalBar') {
    const count = Math.max(1, primaryVals.length);
    const slotH = Math.min(24, 108 / count);
    const barH = Math.max(6, slotH * 0.62);
    const ox = 58;
    const plotW = 176;
    const bars = primaryVals
      .map((v, i) => {
        const bw = Math.max(2, (Math.max(0, v) / maxVal) * plotW);
        const by = 14 + i * slotH + (slotH - barH) / 2;
        return `<g data-series-index="${i}" data-category="${escapeSvgText(cats[i] ?? '')}"><text x="${ox - 4}" y="${(by + barH * 0.78).toFixed(1)}" text-anchor="end" font-size="9" fill="#475569">${escapeSvgText((cats[i] ?? '').slice(0, 6))}</text><rect x="${ox}" y="${by.toFixed(1)}" width="${bw.toFixed(1)}" height="${barH.toFixed(1)}" rx="2" fill="${palette[i % palette.length]}"/><text x="${(ox + bw + 4).toFixed(1)}" y="${(by + barH * 0.78).toFixed(1)}" font-size="8.5" fill="#334155">${Math.round(v * 10) / 10}</text></g>`;
      })
      .join('');
    return `<svg data-chart-type="horizontalBar" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg"><line x1="${ox}" y1="10" x2="${ox}" y2="124" stroke="#cbd5e1"/>${bars}</svg>`;
  }

  if (cType === 'line' || cType === 'area') {
    const plotW = 216;
    const plotH = 88;
    const ox = 30;
    const oy = 16;
    const pts = primaryVals.map((v, i) => {
      const x =
        primaryVals.length <= 1 ? ox + plotW / 2 : ox + (i / (primaryVals.length - 1)) * plotW;
      const y = oy + plotH - (Math.max(0, v) / maxVal) * plotH;
      return { x, y, v };
    });
    const poly = pts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
    const areaPath =
      cType === 'area' && pts.length > 0
        ? `<path d="M ${pts[0].x.toFixed(1)} ${oy + plotH} L ${pts.map((p) => `${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' L ')} L ${pts[pts.length - 1].x.toFixed(1)} ${oy + plotH} Z" fill="rgba(37,99,235,0.16)"/>`
        : '';
    const dots = pts
      .map(
        (p, i) =>
          `<g data-series-index="${i}" data-category="${escapeSvgText(cats[i] ?? '')}"><circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3.2" fill="#2563eb"/><text x="${p.x.toFixed(1)}" y="${oy + plotH + 14}" text-anchor="middle" font-size="9" fill="#64748b">${escapeSvgText((cats[i] ?? '').slice(0, 5))}</text></g>`
      )
      .join('');
    return `<svg data-chart-type="${cType}" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg"><line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#cbd5e1"/>${areaPath}${poly ? `<polyline fill="none" stroke="#2563eb" stroke-width="2.2" points="${poly}"/>` : ''}${dots}</svg>`;
  }

  if (cType === 'stackedBar') {
    const plotW = 220;
    const plotH = 88;
    const ox = 26;
    const oy = 18;
    const count = Math.max(1, cats.length || primaryVals.length);
    const slotW = plotW / count;
    const barW = Math.min(28, Math.max(8, slotW * 0.56));
    const totalsPerCat = Array.from({ length: count }, (_, i) =>
      data.series.reduce((s, ser) => s + Math.max(0, ser.values[i] ?? 0), 0)
    );
    const maxStack = Math.max(1, ...totalsPerCat);
    const stacks = Array.from({ length: count }, (_, i) => {
      let curBottom = oy + plotH;
      const bx = ox + i * slotW + (slotW - barW) / 2;
      const rects = data.series
        .map((ser, sIdx) => {
          const val = Math.max(0, ser.values[i] ?? 0);
          const h = (val / maxStack) * plotH;
          curBottom -= h;
          return `<rect data-series-index="${i}" x="${bx.toFixed(1)}" y="${curBottom.toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(1, h).toFixed(1)}" fill="${palette[sIdx % palette.length]}"/>`;
        })
        .join('');
      return `<g data-category="${escapeSvgText(cats[i] ?? '')}">${rects}<text x="${(bx + barW / 2).toFixed(1)}" y="${oy + plotH + 14}" text-anchor="middle" font-size="9" fill="#64748b">${escapeSvgText((cats[i] ?? '').slice(0, 5))}</text></g>`;
    }).join('');
    return `<svg data-chart-type="stackedBar" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg"><line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#cbd5e1"/>${stacks}</svg>`;
  }

  if (cType === 'dualAxis') {
    const plotW = 212;
    const plotH = 88;
    const ox = 24;
    const oy = 18;
    const count = Math.max(1, primaryVals.length);
    const slotW = plotW / count;
    const barW = Math.min(24, Math.max(8, slotW * 0.5));
    const secondaryVals = data.series[1]?.values ?? primaryVals;
    const maxSec = Math.max(1, ...secondaryVals.map((v) => Math.abs(v)));
    const bars = primaryVals
      .map((v, i) => {
        const bh = Math.max(2, (Math.max(0, v) / maxVal) * plotH);
        const bx = ox + i * slotW + (slotW - barW) / 2;
        const by = oy + plotH - bh;
        return `<rect data-series-index="${i}" data-category="${escapeSvgText(cats[i] ?? '')}" x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="2" fill="${palette[0]}"/>`;
      })
      .join('');
    const linePts = secondaryVals
      .map((v, i) => {
        const lx = ox + i * slotW + slotW / 2;
        const ly = oy + plotH - (Math.max(0, v) / maxSec) * plotH;
        return `${lx.toFixed(1)},${ly.toFixed(1)}`;
      })
      .join(' ');
    const lineDots = secondaryVals
      .map((v, i) => {
        const lx = ox + i * slotW + slotW / 2;
        const ly = oy + plotH - (Math.max(0, v) / maxSec) * plotH;
        return `<circle cx="${lx.toFixed(1)}" cy="${ly.toFixed(1)}" r="3" fill="#f59e0b"/>`;
      })
      .join('');
    return `<svg data-chart-type="dualAxis" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg"><line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#cbd5e1"/>${bars}${linePts ? `<polyline fill="none" stroke="#f59e0b" stroke-width="2" points="${linePts}"/>` : ''}${lineDots}</svg>`;
  }

  // Default `'bar'`
  const plotW = 220;
  const plotH = 88;
  const ox = 26;
  const oy = 18;
  const count = Math.max(1, primaryVals.length);
  const slotW = plotW / count;
  const barW = Math.min(28, Math.max(8, slotW * 0.56));
  const bars = primaryVals
    .map((v, i) => {
      const bh = Math.max(2, (Math.max(0, v) / maxVal) * plotH);
      const bx = ox + i * slotW + (slotW - barW) / 2;
      const by = oy + plotH - bh;
      return `<g data-series-index="${i}" data-category="${escapeSvgText(cats[i] ?? '')}"><rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${palette[i % palette.length]}"/><text x="${(bx + barW / 2).toFixed(1)}" y="${Math.max(11, by - 3).toFixed(1)}" text-anchor="middle" font-size="8.5" fill="#334155">${Math.round(v * 10) / 10}</text><text x="${(bx + barW / 2).toFixed(1)}" y="${oy + plotH + 14}" text-anchor="middle" font-size="9" fill="#64748b">${escapeSvgText((cats[i] ?? '').slice(0, 5))}</text></g>`;
    })
    .join('');

  return `<svg data-chart-type="bar" viewBox="0 0 260 136" xmlns="http://www.w3.org/2000/svg"><line x1="${ox}" y1="${oy + plotH}" x2="${ox + plotW}" y2="${oy + plotH}" stroke="#cbd5e1"/>${bars}</svg>`;
}

/**
 * Exports a portable full-report migration bundle JSON (`.yudao-sheet.json`) containing
 * `version`, `workbook` snapshot, `metadata`, `loopBlocks`, `charts`, `printConfig`, and `protection`.
 */
export function exportSheetReportPackage(
  workbookSnapshot: IWorkbookData,
  metadata?: ISheetTemplateMetadata
): string {
  const clonedWb = Tools.deepClone(workbookSnapshot);
  const clonedMeta = Tools.deepClone(metadata ?? {});
  const loopBlocks = clonedMeta.loopBlocks ?? [];
  const charts = clonedMeta.charts ?? [];
  const printConfig = clonedMeta.printConfig;
  const protection = clonedMeta.protection;

  const pkg: ISheetReportPackage = {
    format: 'yudao-sheet-package',
    version: '1.6.203',
    exportedAt: new Date().toISOString(),
    workbook: clonedWb,
    metadata: {
      ...clonedMeta,
      loopBlocks,
      charts,
      ...(printConfig ? { printConfig } : {}),
      ...(protection ? { protection } : {}),
    },
    loopBlocks,
    charts,
    ...(printConfig ? { printConfig } : {}),
    ...(protection ? { protection } : {}),
  };

  return JSON.stringify(pkg, null, 2);
}

/**
 * Parses and validates a `.yudao-sheet.json` migration bundle (or raw `IWorkbookData` JSON),
 * hydrating normalized `workbook`, `metadata`, `loopBlocks`, `charts`, `printConfig`, and `protection`.
 */
export function importSheetReportPackage(
  jsonInput: string | Record<string, unknown>
): ISheetReportPackage {
  let parsed: Record<string, any>;
  if (typeof jsonInput === 'string') {
    try {
      parsed = JSON.parse(jsonInput);
    } catch (err: any) {
      throw new Error(`报表迁移包 JSON 解析失败: ${err?.message || String(err)}`);
    }
  } else if (jsonInput && typeof jsonInput === 'object') {
    parsed = Tools.deepClone(jsonInput);
  } else {
    throw new Error('无效的报表迁移包内容');
  }

  if (!parsed || typeof parsed !== 'object') {
    throw new Error('无效的报表迁移包结构');
  }

  // Support both full `yudao-sheet-package` envelope and bare `IWorkbookData` snapshot
  const isEnvelope = Boolean(parsed.workbook && typeof parsed.workbook === 'object');
  const workbook = (isEnvelope ? parsed.workbook : parsed) as IWorkbookData;
  if (!workbook.sheets || typeof workbook.sheets !== 'object') {
    throw new Error('报表迁移包缺少有效的工作簿 sheets 数据');
  }

  const rawMeta = (isEnvelope && parsed.metadata && typeof parsed.metadata === 'object'
    ? parsed.metadata
    : {}) as ISheetTemplateMetadata;

  const loopBlocks = Array.isArray(parsed.loopBlocks)
    ? parsed.loopBlocks
    : Array.isArray(rawMeta.loopBlocks)
      ? rawMeta.loopBlocks
      : [];
  const charts = Array.isArray(parsed.charts)
    ? parsed.charts
    : Array.isArray(rawMeta.charts)
      ? rawMeta.charts
      : [];
  const printConfig = (parsed.printConfig ?? rawMeta.printConfig) as
    | ISheetReportPackage['printConfig']
    | undefined;
  const protection = (parsed.protection ?? rawMeta.protection) as
    | ISheetReportPackage['protection']
    | undefined;

  const normalizedMetadata: ISheetTemplateMetadata = {
    ...rawMeta,
    loopBlocks,
    charts,
    ...(printConfig ? { printConfig } : {}),
    ...(protection ? { protection } : {}),
  };

  return {
    format: 'yudao-sheet-package',
    version: typeof parsed.version === 'string' ? parsed.version : '1.6.203',
    exportedAt: typeof parsed.exportedAt === 'string' ? parsed.exportedAt : new Date().toISOString(),
    workbook,
    metadata: normalizedMetadata,
    loopBlocks,
    charts,
    ...(printConfig ? { printConfig } : {}),
    ...(protection ? { protection } : {}),
  };
}
