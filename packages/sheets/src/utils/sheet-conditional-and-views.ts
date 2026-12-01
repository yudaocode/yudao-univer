import {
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
  ISheetConditionalColorScaleConfig,
  ISheetConditionalDataBarConfig,
  ISheetConditionalIconSetConfig,
  ISheetConditionalRule,
  ISheetConditionalStyle,
  ISheetConditionalValueStop,
  ISheetFilterCriterion,
  ISheetFilterView,
  ISheetStructuredTable,
  ISheetTemplateMetadata,
  SheetConditionalIconSetType,
} from '../types/sheet-report';
import {
  a1ToCellCoords,
  cellCoordsToA1,
  colIndexToLetter,
  evaluateSafeArithmetic,
  letterToColIndex,
  parseA1Range,
  splitFormulaTopArgs,
} from './sheet-dataset-engine';

export type SheetEvaluatedIconShape =
  | 'arrowUp'
  | 'arrowRight'
  | 'arrowDown'
  | 'arrowUpRight'
  | 'arrowDownRight'
  | 'circleGreen'
  | 'circleYellow'
  | 'circleRed'
  | 'symbolCheck'
  | 'symbolExclam'
  | 'symbolCross'
  | 'quarter0'
  | 'quarter1'
  | 'quarter2'
  | 'quarter3'
  | 'quarter4';

export interface ISheetEvaluatedDataBar {
  ratio: number;
  percent: number;
  color: string;
  isNegative?: boolean;
  showValue: boolean;
}

export interface ISheetEvaluatedIcon {
  iconSet: SheetConditionalIconSetType;
  iconIndex: number;
  iconCount: number;
  shape: SheetEvaluatedIconShape;
  color: string;
  showValue: boolean;
}

export interface IConditionalFormatEvalResult extends ISheetConditionalStyle {
  matched: boolean;
  matchedRuleIds: string[];
  stoppedByRuleId?: string;
  style: ISheetConditionalStyle;
  dataBar?: ISheetEvaluatedDataBar;
  colorScaleBg?: string;
  icon?: ISheetEvaluatedIcon;
  hideValue?: boolean;
}

export type ISheetEvaluatedCellConditionalVisual = IConditionalFormatEvalResult;

function parseMultiSqref(sqref: string): IRange[] {
  const out: IRange[] = [];
  for (const part of String(sqref ?? '')
    .trim()
    .split(/[\s,]+/)) {
    if (!part) continue;
    const clean = part.includes('!') ? part.slice(part.indexOf('!') + 1) : part;
    const parsed = parseA1Range(clean);
    if (parsed) out.push(parsed);
  }
  return out;
}

function normalizeColorHex(raw?: Nullable<string>): string {
  if (!raw) return '';
  const clean = String(raw).trim().replace(/^#/, '').toLowerCase();
  if (/^[0-9a-f]{3}$/.test(clean)) {
    return `#${clean
      .split('')
      .map((ch) => ch + ch)
      .join('')}`;
  }
  if (/^[0-9a-f]{8}$/.test(clean)) {
    return `#${clean.slice(-6)}`;
  }
  if (/^[0-9a-f]{6}$/.test(clean)) {
    return `#${clean}`;
  }
  return clean ? `#${clean}` : '';
}

export function resolveCellColorHex(
  cell: Nullable<ICellData>,
  mode: 'bg' | 'fg',
  stylesMap?: Record<string, Nullable<IStyleData>>
): string {
  if (!cell?.s) return '';
  const st = typeof cell.s === 'string' ? stylesMap?.[cell.s] : cell.s;
  if (!st) return '';
  const rawRgb = mode === 'bg' ? st.bg?.rgb : st.cl?.rgb;
  return normalizeColorHex(rawRgb);
}

function shiftConditionalFormulaForCell(
  rawFormula: string,
  anchorRange: IRange,
  targetRow: number,
  targetCol: number,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): string {
  const dRow = targetRow - anchorRange.startRow;
  const dCol = targetCol - anchorRange.startColumn;
  if (dRow === 0 && dCol === 0) return rawFormula;

  return rawFormula.replace(
    /(\$?)([A-Za-z]+)(\$?)(\d+)(?!\s*\()/g,
    (full, colDollar: string, colStr: string, rowDollar: string, rowStr: string) => {
      const upper = colStr.toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') return full;
      const origCol = letterToColIndex(colStr);
      const origRow = Math.max(0, Number(rowStr) - 1);
      const nextRow = rowDollar === '$' ? origRow : Math.max(0, origRow + dRow);

      let nextCol = origCol;
      if (colDollar !== '$' && dCol !== 0) {
        const shiftedCol = Math.max(0, origCol + dCol);
        if (
          anchorRange.startColumn === anchorRange.endColumn ||
          origCol === anchorRange.startColumn ||
          cellData[nextRow]?.[shiftedCol] !== undefined
        ) {
          nextCol = shiftedCol;
        }
      }
      return `${colDollar}${colIndexToLetter(nextCol)}${rowDollar}${nextRow + 1}`;
    }
  );
}

function resolveSimpleTokenValue(
  rawToken: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): string | number | boolean {
  const t = rawToken.trim();
  if (!t) return '';
  if ((t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
    return t.slice(1, -1);
  }
  if (/^true$/i.test(t)) return true;
  if (/^false$/i.test(t)) return false;

  const isBlankMatch = t.match(/^ISBLANK\(\s*(\$?[A-Za-z]+\$?\d+)\s*\)$/i);
  if (isBlankMatch) {
    const coords = a1ToCellCoords(isBlankMatch[1]);
    const val = coords ? cellData[coords.row]?.[coords.col]?.v : undefined;
    return val === undefined || val === null || String(val) === '';
  }

  const modMatch = t.match(/^MOD\(\s*([^,]+)\s*,\s*([^)]+)\s*\)$/i);
  if (modMatch) {
    const a = Number(resolveSimpleTokenValue(modMatch[1], cellData));
    const b = Number(resolveSimpleTokenValue(modMatch[2], cellData));
    if (Number.isFinite(a) && Number.isFinite(b) && b !== 0) {
      return ((a % b) + b) % b;
    }
  }

  const coords = a1ToCellCoords(t);
  if (coords) {
    const raw = cellData[coords.row]?.[coords.col]?.v;
    if (raw === undefined || raw === null) return '';
    if (typeof raw === 'number' || typeof raw === 'boolean') return raw;
    const asNum = Number(raw);
    if (String(raw).trim() !== '' && Number.isFinite(asNum)) return asNum;
    return String(raw);
  }

  const directNum = Number(t);
  if (Number.isFinite(directNum)) return directNum;

  const substituted = t.replace(/\$?([A-Za-z]+)\$?(\d+)/g, (_m, cStr, rStr) => {
    const c = a1ToCellCoords(`${cStr}${rStr}`);
    const v = c ? Number(cellData[c.row]?.[c.col]?.v ?? 0) : 0;
    return String(Number.isFinite(v) ? v : 0);
  });
  const arith = evaluateSafeArithmetic(substituted);
  if (arith !== null) return arith;
  return t;
}

function evaluateConditionalExpression(
  rawExpr: string,
  cellData: IObjectMatrixPrimitiveType<ICellData>
): boolean {
  const expr = rawExpr.trim().replace(/^=/, '').trim();
  if (!expr) return false;

  const andMatch = expr.match(/^AND\(\s*([\s\S]*)\s*\)$/i);
  if (andMatch) {
    const args = splitFormulaTopArgs(andMatch[1]);
    return args.length > 0 && args.every((a) => evaluateConditionalExpression(a, cellData));
  }
  const orMatch = expr.match(/^OR\(\s*([\s\S]*)\s*\)$/i);
  if (orMatch) {
    const args = splitFormulaTopArgs(orMatch[1]);
    return args.some((a) => evaluateConditionalExpression(a, cellData));
  }
  const notMatch = expr.match(/^NOT\(\s*([\s\S]*)\s*\)$/i);
  if (notMatch) {
    return !evaluateConditionalExpression(notMatch[1], cellData);
  }

  const ops = ['>=', '<=', '<>', '!=', '==', '=', '>', '<'] as const;
  let depth = 0;
  let quote: string | null = null;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (quote) {
      if (ch === quote && expr[i - 1] !== '\\') quote = null;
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
      depth = Math.max(0, depth - 1);
      continue;
    }
    if (depth === 0) {
      for (const op of ops) {
        if (expr.startsWith(op, i)) {
          const lv = resolveSimpleTokenValue(expr.slice(0, i), cellData);
          const rv = resolveSimpleTokenValue(expr.slice(i + op.length), cellData);
          const ln = Number(lv);
          const rn = Number(rv);
          const bothNum =
            String(lv).trim() !== '' &&
            String(rv).trim() !== '' &&
            typeof lv !== 'boolean' &&
            typeof rv !== 'boolean' &&
            Number.isFinite(ln) &&
            Number.isFinite(rn);
          if (op === '=' || op === '==') {
            return bothNum ? ln === rn : String(lv) === String(rv);
          }
          if (op === '<>' || op === '!=') {
            return bothNum ? ln !== rn : String(lv) !== String(rv);
          }
          if (bothNum) {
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

  const single = resolveSimpleTokenValue(expr, cellData);
  if (typeof single === 'boolean') return single;
  if (typeof single === 'number') return single !== 0 && !Number.isNaN(single);
  const s = String(single).trim().toLowerCase();
  return s !== '' && s !== '0' && s !== 'false';
}

function matchesConditionalRuleAtCell(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  rule: ISheetConditionalRule,
  anchorRange: IRange,
  row: number,
  col: number
): boolean {
  const cell = cellData[row]?.[col];
  const rawVal = cell?.v;
  const strVal = rawVal === undefined || rawVal === null ? '' : String(rawVal);
  const numVal = strVal.trim() === '' ? Number.NaN : Number(strVal);

  if (rule.ruleType === 'containsText') {
    const needle = String(rule.value ?? rule.formula ?? '')
      .replace(/^"|"$/g, '')
      .trim();
    return needle !== '' && strVal.toLowerCase().includes(needle.toLowerCase());
  }

  if (rule.ruleType === 'expression') {
    const rawF = String(rule.formula ?? rule.value ?? '');
    if (!rawF) return false;
    const shifted = shiftConditionalFormulaForCell(rawF, anchorRange, row, col, cellData);
    return evaluateConditionalExpression(shifted, cellData);
  }

  // `cellIs`
  const op = rule.operator ?? 'greaterThan';
  if (op === 'between' || op === 'notBetween') {
    const pair = Array.isArray(rule.value) ? rule.value : [rule.value ?? 0, rule.formula ?? 0];
    const low = Number(resolveSimpleTokenValue(String(pair[0] ?? 0), cellData));
    const high = Number(resolveSimpleTokenValue(String(pair[1] ?? 0), cellData));
    if (!Number.isFinite(numVal) || !Number.isFinite(low) || !Number.isFinite(high)) return false;
    const lo = Math.min(low, high);
    const hi = Math.max(low, high);
    const inside = numVal >= lo && numVal <= hi;
    return op === 'between' ? inside : !inside;
  }

  const rawTarget = Array.isArray(rule.value)
    ? rule.value[0]
    : (rule.value ?? rule.formula ?? '');
  const resolvedTarget = resolveSimpleTokenValue(String(rawTarget).replace(/^=/, ''), cellData);
  const targetNum = Number(resolvedTarget);
  const bothNum =
    strVal.trim() !== '' &&
    String(resolvedTarget).trim() !== '' &&
    Number.isFinite(numVal) &&
    Number.isFinite(targetNum);

  switch (op) {
    case 'greaterThan':
    case '>':
      return bothNum ? numVal > targetNum : strVal > String(resolvedTarget);
    case 'greaterThanOrEqual':
    case '>=':
      return bothNum ? numVal >= targetNum : strVal >= String(resolvedTarget);
    case 'lessThan':
    case '<':
      return bothNum ? numVal < targetNum : strVal < String(resolvedTarget);
    case 'lessThanOrEqual':
    case '<=':
      return bothNum ? numVal <= targetNum : strVal <= String(resolvedTarget);
    case 'equal':
    case '==':
      return bothNum ? numVal === targetNum : strVal === String(resolvedTarget);
    case 'notEqual':
    case '!=':
      return bothNum ? numVal !== targetNum : strVal !== String(resolvedTarget);
    case 'containsText':
      return strVal.toLowerCase().includes(String(resolvedTarget).toLowerCase());
    default:
      return false;
  }
}

function parseRgbTriplet(hex?: string): [number, number, number] {
  const norm = normalizeColorHex(hex);
  if (norm.length === 7) {
    return [
      parseInt(norm.slice(1, 3), 16) || 0,
      parseInt(norm.slice(3, 5), 16) || 0,
      parseInt(norm.slice(5, 7), 16) || 0,
    ];
  }
  return [52, 211, 153];
}

function interpolateRgbHex(c1: string, c2: string, tRaw: number): string {
  const t = Math.max(0, Math.min(1, Number.isFinite(tRaw) ? tRaw : 0));
  const [r1, g1, b1] = parseRgbTriplet(c1);
  const [r2, g2, b2] = parseRgbTriplet(c2);
  const r = Math.round(r1 + (r2 - r1) * t);
  const g = Math.round(g1 + (g2 - g1) * t);
  const b = Math.round(b1 + (b2 - b1) * t);
  return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`;
}

function collectRangeFiniteNumbers(
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  ranges: IRange[]
): number[] {
  const nums: number[] = [];
  for (const rng of ranges) {
    for (let r = rng.startRow; r <= rng.endRow; r++) {
      const rowObj = cellData[r];
      if (!rowObj) continue;
      for (let c = rng.startColumn; c <= rng.endColumn; c++) {
        const raw = rowObj[c]?.v;
        if (raw === undefined || raw === null || String(raw).trim() === '') continue;
        if (typeof raw === 'boolean') continue;
        const n = Number(raw);
        if (Number.isFinite(n)) nums.push(n);
      }
    }
  }
  return nums.sort((a, b) => a - b);
}

function resolveCfvoNumericStop(
  stop: { type?: string; value?: number | string } | undefined,
  sortedNums: number[],
  cellData: IObjectMatrixPrimitiveType<ICellData>,
  fallbackType: 'min' | 'max' = 'min'
): number {
  const minVal = sortedNums.length > 0 ? sortedNums[0] : 0;
  const maxVal = sortedNums.length > 0 ? sortedNums[sortedNums.length - 1] : 100;
  const t = (stop?.type ?? fallbackType).toLowerCase();
  if (t === 'min') return minVal;
  if (t === 'max') return maxVal;
  if (t === 'num' || t === 'number') {
    const n = Number(stop?.value ?? 0);
    return Number.isFinite(n) ? n : 0;
  }
  if (t === 'percent') {
    const pct = Math.max(0, Math.min(100, Number(stop?.value ?? 50)));
    return minVal + (maxVal - minVal) * (pct / 100);
  }
  if (t === 'percentile') {
    if (sortedNums.length === 0) return 0;
    const q = Math.max(0, Math.min(1, Number(stop?.value ?? 50) / 100));
    const pos = (sortedNums.length - 1) * q;
    const base = Math.floor(pos);
    const rest = pos - base;
    const next = sortedNums[base + 1] ?? sortedNums[base];
    return sortedNums[base] + rest * (next - sortedNums[base]);
  }
  if (t === 'formula') {
    const expr = String(stop?.value ?? '0').replace(/^=/, '');
    const v = Number(resolveSimpleTokenValue(expr, cellData));
    return Number.isFinite(v) ? v : 0;
  }
  return fallbackType === 'max' ? maxVal : minVal;
}

function resolveIconShapeAndColor(
  iconSet: SheetConditionalIconSetType,
  iconIndex: number
): { shape: SheetEvaluatedIconShape; color: string } {
  switch (iconSet) {
    case '3TrafficLights1': {
      const table: Array<{ shape: SheetEvaluatedIconShape; color: string }> = [
        { shape: 'circleRed', color: '#DC2626' },
        { shape: 'circleYellow', color: '#D97706' },
        { shape: 'circleGreen', color: '#16A34A' },
      ];
      return table[Math.max(0, Math.min(2, iconIndex))];
    }
    case '3Symbols': {
      const table: Array<{ shape: SheetEvaluatedIconShape; color: string }> = [
        { shape: 'symbolCross', color: '#DC2626' },
        { shape: 'symbolExclam', color: '#D97706' },
        { shape: 'symbolCheck', color: '#16A34A' },
      ];
      return table[Math.max(0, Math.min(2, iconIndex))];
    }
    case '4Arrows': {
      const table: Array<{ shape: SheetEvaluatedIconShape; color: string }> = [
        { shape: 'arrowDown', color: '#DC2626' },
        { shape: 'arrowDownRight', color: '#D97706' },
        { shape: 'arrowUpRight', color: '#D97706' },
        { shape: 'arrowUp', color: '#16A34A' },
      ];
      return table[Math.max(0, Math.min(3, iconIndex))];
    }
    case '5Quarters': {
      const table: Array<{ shape: SheetEvaluatedIconShape; color: string }> = [
        { shape: 'quarter0', color: '#7D8698' },
        { shape: 'quarter1', color: '#4E5565' },
        { shape: 'quarter2', color: '#2C53F1' },
        { shape: 'quarter3', color: '#2C53F1' },
        { shape: 'quarter4', color: '#1B1C1F' },
      ];
      return table[Math.max(0, Math.min(4, iconIndex))];
    }
    case '3Arrows':
    default: {
      const table: Array<{ shape: SheetEvaluatedIconShape; color: string }> = [
        { shape: 'arrowDown', color: '#DC2626' },
        { shape: 'arrowRight', color: '#D97706' },
        { shape: 'arrowUp', color: '#16A34A' },
      ];
      return table[Math.max(0, Math.min(2, iconIndex))];
    }
  }
}

function evaluateDataBarAtCell(
  numVal: number,
  cfg: ISheetConditionalDataBarConfig | undefined,
  sortedNums: number[],
  cellData: IObjectMatrixPrimitiveType<ICellData>
): ISheetEvaluatedDataBar {
  const lo = resolveCfvoNumericStop(cfg?.min, sortedNums, cellData, 'min');
  const hi = resolveCfvoNumericStop(cfg?.max, sortedNums, cellData, 'max');
  const ratio =
    hi <= lo
      ? numVal >= hi
        ? 1
        : 0
      : Math.max(0, Math.min(1, (numVal - lo) / (hi - lo)));
  const isNegative = numVal < 0;
  const color =
    isNegative && cfg?.negativeColor
      ? cfg.negativeColor
      : cfg?.positiveColor || cfg?.color || '#2C53F1';
  const roundedRatio = Math.round(ratio * 10000) / 10000;
  return {
    ratio: roundedRatio,
    percent: roundedRatio,
    color,
    ...(isNegative ? { isNegative: true } : {}),
    showValue: cfg?.showValue !== false,
  };
}

function evaluateColorScaleAtCell(
  numVal: number,
  cfg: ISheetConditionalColorScaleConfig | undefined,
  sortedNums: number[],
  cellData: IObjectMatrixPrimitiveType<ICellData>
): string {
  const shorthandStops: Array<{
    type?: 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula';
    value?: number | string;
    color: string;
  }> = [];
  if (cfg?.minColor || cfg?.maxColor || cfg?.midColor) {
    shorthandStops.push({
      type: cfg.min !== undefined ? 'num' : 'min',
      ...(cfg.min !== undefined ? { value: cfg.min } : {}),
      color: cfg.minColor ?? '#F87171',
    });
    if (cfg.midColor) {
      shorthandStops.push({
        type: cfg.mid !== undefined ? 'num' : 'percentile',
        value: cfg.mid ?? 50,
        color: cfg.midColor,
      });
    }
    shorthandStops.push({
      type: cfg.max !== undefined ? 'num' : 'max',
      ...(cfg.max !== undefined ? { value: cfg.max } : {}),
      color: cfg.maxColor ?? '#34D399',
    });
  }

  const rawStops =
    cfg?.stops && cfg.stops.length >= 2
      ? cfg.stops
      : shorthandStops.length >= 2
        ? shorthandStops
        : [
            { type: 'min' as const, color: '#F87171' },
            { type: 'max' as const, color: '#34D399' },
          ];

  if (rawStops.length >= 3) {
    const t0 = resolveCfvoNumericStop(rawStops[0], sortedNums, cellData, 'min');
    const t1 = resolveCfvoNumericStop(
      rawStops[1].type ? rawStops[1] : { ...rawStops[1], type: 'percentile', value: 50 },
      sortedNums,
      cellData,
      'min'
    );
    const t2 = resolveCfvoNumericStop(rawStops[2], sortedNums, cellData, 'max');
    if (numVal <= t0) return normalizeColorHex(rawStops[0].color) || '#F87171';
    if (numVal >= t2) return normalizeColorHex(rawStops[2].color) || '#34D399';
    if (numVal <= t1) {
      const ratio = t1 <= t0 ? 0 : (numVal - t0) / (t1 - t0);
      return interpolateRgbHex(rawStops[0].color, rawStops[1].color, ratio);
    }
    const ratio = t2 <= t1 ? 1 : (numVal - t1) / (t2 - t1);
    return interpolateRgbHex(rawStops[1].color, rawStops[2].color, ratio);
  }

  const lo = resolveCfvoNumericStop(rawStops[0], sortedNums, cellData, 'min');
  const hi = resolveCfvoNumericStop(rawStops[1], sortedNums, cellData, 'max');
  const ratio = hi <= lo ? (numVal >= hi ? 1 : 0) : (numVal - lo) / (hi - lo);
  return interpolateRgbHex(rawStops[0].color, rawStops[1].color, ratio);
}

function normalizeIconSetName(raw?: string): SheetConditionalIconSetType {
  const s = (raw ?? '3Arrows').trim();
  if (
    s === '3Arrows' ||
    s === '3TrafficLights1' ||
    s === '3Symbols' ||
    s === '4Arrows' ||
    s === '5Quarters'
  ) {
    return s;
  }
  if (/traffic/i.test(s)) return '3TrafficLights1';
  if (/symbol/i.test(s)) return '3Symbols';
  if (/^4/.test(s)) return '4Arrows';
  if (/^5|quarter/i.test(s)) return '5Quarters';
  return '3Arrows';
}

function evaluateIconSetAtCell(
  numVal: number,
  cfg: ISheetConditionalIconSetConfig | undefined,
  sortedNums: number[],
  cellData: IObjectMatrixPrimitiveType<ICellData>
): ISheetEvaluatedIcon {
  const iconSet = normalizeIconSetName(cfg?.iconSet);
  const count = iconSet.startsWith('5') ? 5 : iconSet.startsWith('4') ? 4 : 3;
  const defaultStops: ISheetConditionalValueStop[] = Array.from({ length: count }, (_, idx) => ({
    type: 'percent',
    value: idx === 0 ? 0 : Math.round((idx * 100) / count),
    gte: true,
  }));
  const thresholdStops: ISheetConditionalValueStop[] | undefined =
    cfg?.thresholds && cfg.thresholds.length >= count - 1
      ? Array.from({ length: count }, (_, idx) => ({
          type: 'num',
          value: idx === 0 ? 0 : cfg.thresholds![idx - 1],
          gte: true,
        }))
      : undefined;
  const rawStops =
    cfg?.stops && cfg.stops.length >= count
      ? cfg.stops.slice(0, count)
      : (thresholdStops ?? defaultStops);

  let bucket = 0;
  for (let k = 1; k < count; k++) {
    const st = rawStops[k];
    const th = resolveCfvoNumericStop(st, sortedNums, cellData, 'min');
    const pass = st?.gte === false ? numVal > th : numVal >= th;
    if (pass) bucket = k;
  }

  const iconIndex = cfg?.reverse ? count - 1 - bucket : bucket;
  const { shape, color } = resolveIconShapeAndColor(iconSet, iconIndex);
  return {
    iconSet,
    iconIndex,
    iconCount: count,
    shape,
    color,
    showValue: cfg?.showValue !== false,
  };
}

/**
 * Pure vector SVG icon renderer for conditional formatting `iconSet` (zero Unicode Dingbats/emojis).
 */
export function renderConditionalIconSvg(icon: ISheetEvaluatedIcon, sizePx = 12): string {
  const c = icon.color || '#2C53F1';
  const sz = Math.max(8, sizePx);
  let body = '';
  switch (icon.shape) {
    case 'arrowUp':
      body = `<polygon points="8,2 14,8 10.5,8 10.5,14 5.5,14 5.5,8 2,8" fill="${c}"/>`;
      break;
    case 'arrowDown':
      body = `<polygon points="8,14 14,8 10.5,8 10.5,2 5.5,2 5.5,8 2,8" fill="${c}"/>`;
      break;
    case 'arrowRight':
      body = `<polygon points="14,8 8,2 8,5.5 2,5.5 2,10.5 8,10.5 8,14" fill="${c}"/>`;
      break;
    case 'arrowUpRight':
      body = `<polygon points="13,3 5,3 7.8,5.8 3,10.6 5.4,13 10.2,8.2 13,11" fill="${c}"/>`;
      break;
    case 'arrowDownRight':
      body = `<polygon points="13,13 13,5 10.2,7.8 5.4,3 3,5.4 7.8,10.2 5,13" fill="${c}"/>`;
      break;
    case 'circleGreen':
    case 'circleYellow':
    case 'circleRed':
      body = `<circle cx="8" cy="8" r="5.5" fill="${c}"/>`;
      break;
    case 'symbolCheck':
      body = `<circle cx="8" cy="8" r="6" fill="${c}"/><polyline points="4.8,8.2 7.1,10.5 11.4,5.6" fill="none" stroke="#FFFFFF" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>`;
      break;
    case 'symbolExclam':
      body = `<polygon points="8,2 14.5,13.5 1.5,13.5" fill="${c}"/><line x1="8" y1="6" x2="8" y2="9.8" stroke="#FFFFFF" stroke-width="1.6" stroke-linecap="round"/><circle cx="8" cy="11.8" r="0.9" fill="#FFFFFF"/>`;
      break;
    case 'symbolCross':
      body = `<circle cx="8" cy="8" r="6" fill="${c}"/><line x1="5.4" y1="5.4" x2="10.6" y2="10.6" stroke="#FFFFFF" stroke-width="1.8" stroke-linecap="round"/><line x1="10.6" y1="5.4" x2="5.4" y2="10.6" stroke="#FFFFFF" stroke-width="1.8" stroke-linecap="round"/>`;
      break;
    case 'quarter0':
      body = `<circle cx="8" cy="8" r="5.5" fill="#FFFFFF" stroke="${c}" stroke-width="1.4"/>`;
      break;
    case 'quarter1':
      body = `<circle cx="8" cy="8" r="5.5" fill="#FFFFFF" stroke="${c}" stroke-width="1.4"/><path d="M8,8 L8,2.5 A5.5,5.5 0 0,1 13.5,8 Z" fill="${c}"/>`;
      break;
    case 'quarter2':
      body = `<circle cx="8" cy="8" r="5.5" fill="#FFFFFF" stroke="${c}" stroke-width="1.4"/><path d="M8,2.5 A5.5,5.5 0 0,1 8,13.5 Z" fill="${c}"/>`;
      break;
    case 'quarter3':
      body = `<circle cx="8" cy="8" r="5.5" fill="#FFFFFF" stroke="${c}" stroke-width="1.4"/><path d="M8,8 L8,2.5 A5.5,5.5 0 1,1 2.5,8 Z" fill="${c}"/>`;
      break;
    case 'quarter4':
      body = `<circle cx="8" cy="8" r="5.5" fill="${c}" stroke="${c}" stroke-width="1.4"/>`;
      break;
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" data-cf-icon="${icon.iconSet}:${icon.iconIndex}" viewBox="0 0 16 16" width="${sz}" height="${sz}" style="display:inline-block;vertical-align:middle;flex-shrink:0;">${body}</svg>`;
}

function convertRawPluginCfItemToRule(item: any, idx: number): ISheetConditionalRule | null {
  if (!item || typeof item !== 'object') return null;
  if ('ruleType' in item && typeof item.range === 'string') {
    return item as ISheetConditionalRule;
  }
  const sqref =
    typeof item.sqref === 'string' && item.sqref.trim()
      ? item.sqref.trim()
      : Array.isArray(item.ranges)
        ? item.ranges
            .map(
              (r: IRange) =>
                `${cellCoordsToA1(r.startRow, r.startColumn)}:${cellCoordsToA1(r.endRow, r.endColumn)}`
            )
            .join(' ')
        : '';
  if (!sqref) return null;

  const rCfg = item.rule ?? item;
  const rawType = String(rCfg.type ?? 'cellIs');
  const id = String(item.cfId ?? item.id ?? `cf_plugin_${idx + 1}`);
  const priority = Number.isFinite(Number(item.priority)) ? Number(item.priority) : idx + 1;
  const stopIfTrue = Boolean(item.stopIfTrue);
  const rawStyle = (rCfg.style ?? item.style) as Partial<IStyleData> | undefined;
  const style: ISheetConditionalStyle = {
    ...(rawStyle?.bg?.rgb ? { bg: rawStyle.bg.rgb } : {}),
    ...(rawStyle?.cl?.rgb ? { fg: rawStyle.cl.rgb } : {}),
    ...(rawStyle?.bl === 1 ? { bold: true } : {}),
    ...(rawStyle?.it === 1 ? { italic: true } : {}),
  };

  if (rawType === 'dataBar') {
    const dbCfg = rCfg.config ?? rCfg;
    return {
      id,
      range: sqref,
      priority,
      ...(stopIfTrue ? { stopIfTrue: true } : {}),
      ruleType: 'dataBar',
      dataBar: {
        min: dbCfg?.min ?? { type: 'min' },
        max: dbCfg?.max ?? { type: 'max' },
        color: dbCfg?.positiveColor ?? dbCfg?.color ?? '#2C53F1',
        positiveColor: dbCfg?.positiveColor ?? dbCfg?.color ?? '#2C53F1',
        negativeColor: dbCfg?.negativeColor,
        showValue: dbCfg?.isShowValue !== false && dbCfg?.showValue !== false,
      },
      style,
    };
  }

  if (rawType === 'colorScale') {
    const rawStops: any[] = Array.isArray(rCfg.config)
      ? rCfg.config
      : Array.isArray(rCfg.stops)
        ? rCfg.stops
        : [
            { value: { type: 'min' }, color: '#F87171' },
            { value: { type: 'max' }, color: '#34D399' },
          ];
    return {
      id,
      range: sqref,
      priority,
      ...(stopIfTrue ? { stopIfTrue: true } : {}),
      ruleType: 'colorScale',
      colorScale: {
        stops: rawStops.map((s) => ({
          type: (s?.value?.type ?? s?.type ?? 'min') as any,
          value: s?.value?.value ?? s?.val ?? s?.value,
          color: s?.color ?? '#34D399',
        })),
      },
      style,
    };
  }

  if (rawType === 'iconSet') {
    const icCfg = rCfg.config ?? rCfg;
    const rawStops: any[] = Array.isArray(icCfg?.config)
      ? icCfg.config
      : Array.isArray(icCfg?.stops)
        ? icCfg.stops
        : [];
    return {
      id,
      range: sqref,
      priority,
      ...(stopIfTrue ? { stopIfTrue: true } : {}),
      ruleType: 'iconSet',
      iconSet: {
        iconSet: normalizeIconSetName(icCfg?.iconType ?? icCfg?.iconSet),
        reverse: Boolean(icCfg?.reverse || icCfg?.isReverse),
        showValue: icCfg?.isShowValue !== false && icCfg?.showValue !== false,
        ...(rawStops.length > 0
          ? {
              stops: rawStops.map((s) => ({
                type: (s?.value?.type ?? s?.type ?? 'percent') as any,
                value: s?.value?.value ?? s?.val ?? s?.value ?? 0,
                gte: s?.operator ? String(s.operator).includes('Equal') || s.operator === '>=' : s?.gte !== false,
              })),
            }
          : {}),
      },
      style,
    };
  }

  if (
    rawType === 'containsText' ||
    (rawType === 'highlightCell' && (rCfg.subType === 'text' || rCfg.operator === 'containsText'))
  ) {
    return {
      id,
      range: sqref,
      priority,
      ...(stopIfTrue ? { stopIfTrue: true } : {}),
      ruleType: 'containsText',
      operator: 'containsText',
      value: rCfg.text ?? rCfg.value ?? '',
      formula: rCfg.formula,
      style,
    };
  }

  if (rawType === 'expression' || (rawType === 'highlightCell' && rCfg.subType === 'formula')) {
    return {
      id,
      range: sqref,
      priority,
      ...(stopIfTrue ? { stopIfTrue: true } : {}),
      ruleType: 'expression',
      formula: String(rCfg.formula ?? rCfg.formula1 ?? rCfg.value ?? ''),
      style,
    };
  }

  return {
    id,
    range: sqref,
    priority,
    ...(stopIfTrue ? { stopIfTrue: true } : {}),
    ruleType: 'cellIs',
    operator: rCfg.operator ?? 'greaterThan',
    value: rCfg.value ?? rCfg.formula1,
    formula: rCfg.formula,
    style,
  };
}

/**
 * Extracts and deduplicates all `ISheetConditionalRule` definitions for a worksheet from
 * `metadata.conditionalRules`, `workbookSnapshot.conditionalRules`, and Univer's
 * `SHEET_CONDITIONAL_FORMATTING_PLUGIN` snapshot resource.
 */
export function extractSheetConditionalRules(options: {
  sheetId?: string;
  sheetData?: Partial<IWorksheetData>;
  workbookSnapshot?: Partial<IWorkbookData>;
  metadata?: ISheetTemplateMetadata;
  rules?: ISheetConditionalRule[];
}): ISheetConditionalRule[] {
  const sid =
    options.sheetId ??
    options.sheetData?.id ??
    options.workbookSnapshot?.sheetOrder?.[0] ??
    Object.keys(options.workbookSnapshot?.sheets ?? {})[0] ??
    '';

  const collected: ISheetConditionalRule[] = [];
  const seenIds = new Set<string>();
  const pushRule = (r: ISheetConditionalRule | null | undefined) => {
    if (!r || !r.range) return;
    if (r.id && seenIds.has(r.id)) return;
    if (r.id) seenIds.add(r.id);
    collected.push(r);
  };

  for (const r of options.rules ?? []) pushRule(r);

  if (sid && options.metadata?.conditionalRules?.[sid]) {
    for (const r of options.metadata.conditionalRules[sid]) pushRule(r);
  }

  const snapAny = options.workbookSnapshot as Record<string, any> | undefined;
  if (sid && snapAny?.conditionalRules?.[sid]) {
    for (const item of snapAny.conditionalRules[sid]) {
      pushRule(convertRawPluginCfItemToRule(item, collected.length));
    }
  }
  if (sid && snapAny?.__templateMetadata?.conditionalRules?.[sid]) {
    for (const item of snapAny.__templateMetadata.conditionalRules[sid]) {
      pushRule(convertRawPluginCfItemToRule(item, collected.length));
    }
  }

  for (const res of options.workbookSnapshot?.resources ?? []) {
    if (!res?.data) continue;
    if (
      res.name === 'SHEET_TEMPLATE_METADATA_PLUGIN' ||
      res.name === 'YUDAO_SHEET_TEMPLATE_META' ||
      res.name.includes('TEMPLATE_META')
    ) {
      try {
        const parsedMeta = JSON.parse(res.data) as ISheetTemplateMetadata;
        if (sid && parsedMeta?.conditionalRules?.[sid]) {
          for (const r of parsedMeta.conditionalRules[sid]) pushRule(r);
        }
      } catch {
        // Ignore malformed JSON
      }
    } else if (
      res.name === 'SHEET_CONDITIONAL_FORMATTING_PLUGIN' ||
      res.name.includes('CONDITIONAL_FORMATTING')
    ) {
      try {
        const parsedCf = JSON.parse(res.data) as Record<string, any[]>;
        const list = sid ? parsedCf?.[sid] : Object.values(parsedCf ?? {})[0];
        if (Array.isArray(list)) {
          list.forEach((item, idx) => pushRule(convertRawPluginCfItemToRule(item, idx)));
        }
      } catch {
        // Ignore malformed JSON
      }
    }
  }

  return collected;
}

/**
 * Evaluates a priority-ordered chain of conditional format rules at `(row, col)`.
 * Supports `cellIs`, `containsText`, `expression`, `dataBar`, 2/3-stop `colorScale` RGB interpolation,
 * and `iconSet` (`3Arrows | 3TrafficLights1 | 3Symbols | 4Arrows | 5Quarters`, `reverse`, `showValue`).
 */
export function evaluateConditionalFormatChain(
  sheetData: Partial<IWorksheetData> | IObjectMatrixPrimitiveType<ICellData>,
  rules: ISheetConditionalRule[],
  row: number,
  col: number,
  precomputedRangeNums?: Map<string, number[]>
): IConditionalFormatEvalResult {
  const cellData: IObjectMatrixPrimitiveType<ICellData> =
    sheetData && 'cellData' in sheetData && sheetData.cellData
      ? (sheetData.cellData as IObjectMatrixPrimitiveType<ICellData>)
      : (sheetData as IObjectMatrixPrimitiveType<ICellData>);

  const applicable = rules
    .map((rule, idx) => {
      const ranges = parseMultiSqref(rule.range);
      const hitRange = ranges.find(
        (r) =>
          row >= r.startRow &&
          row <= r.endRow &&
          col >= r.startColumn &&
          col <= r.endColumn
      );
      return hitRange ? { rule, idx, hitRange, ranges } : null;
    })
    .filter(
      (
        x
      ): x is { rule: ISheetConditionalRule; idx: number; hitRange: IRange; ranges: IRange[] } =>
        x !== null
    )
    .sort((a, b) => a.rule.priority - b.rule.priority || a.idx - b.idx);

  const mergedStyle: ISheetConditionalStyle = {};
  const matchedRuleIds: string[] = [];
  let stoppedByRuleId: string | undefined;
  let dataBar: ISheetEvaluatedDataBar | undefined;
  let colorScaleBg: string | undefined;
  let icon: ISheetEvaluatedIcon | undefined;

  const rawCellVal = cellData[row]?.[col]?.v;
  const isNumCell =
    rawCellVal !== undefined &&
    rawCellVal !== null &&
    typeof rawCellVal !== 'boolean' &&
    String(rawCellVal).trim() !== '' &&
    Number.isFinite(Number(rawCellVal));
  const numVal = isNumCell ? Number(rawCellVal) : Number.NaN;

  const getRangeNums = (rule: ISheetConditionalRule, ranges: IRange[]): number[] => {
    const key = rule.id || rule.range;
    const cached = precomputedRangeNums?.get(key);
    if (cached) return cached;
    const computed = collectRangeFiniteNumbers(cellData, ranges);
    precomputedRangeNums?.set(key, computed);
    return computed;
  };

  for (const { rule, hitRange, ranges } of applicable) {
    if (rule.ruleType === 'dataBar') {
      if (!isNumCell) continue;
      matchedRuleIds.push(rule.id);
      if (!dataBar) {
        dataBar = evaluateDataBarAtCell(numVal, rule.dataBar, getRangeNums(rule, ranges), cellData);
      }
      if (rule.stopIfTrue) {
        stoppedByRuleId = rule.id;
        break;
      }
      continue;
    }

    if (rule.ruleType === 'colorScale') {
      if (!isNumCell) continue;
      matchedRuleIds.push(rule.id);
      const bgHex = evaluateColorScaleAtCell(
        numVal,
        rule.colorScale,
        getRangeNums(rule, ranges),
        cellData
      );
      if (!colorScaleBg) colorScaleBg = bgHex;
      if (mergedStyle.bg === undefined) mergedStyle.bg = bgHex;
      if (rule.stopIfTrue) {
        stoppedByRuleId = rule.id;
        break;
      }
      continue;
    }

    if (rule.ruleType === 'iconSet') {
      if (!isNumCell) continue;
      matchedRuleIds.push(rule.id);
      if (!icon) {
        icon = evaluateIconSetAtCell(numVal, rule.iconSet, getRangeNums(rule, ranges), cellData);
      }
      if (rule.stopIfTrue) {
        stoppedByRuleId = rule.id;
        break;
      }
      continue;
    }

    if (!matchesConditionalRuleAtCell(cellData, rule, hitRange, row, col)) {
      continue;
    }
    matchedRuleIds.push(rule.id);
    if (mergedStyle.bg === undefined && rule.style?.bg !== undefined) {
      mergedStyle.bg = rule.style.bg;
    }
    if (mergedStyle.fg === undefined && rule.style?.fg !== undefined) {
      mergedStyle.fg = rule.style.fg;
    }
    if (mergedStyle.bold === undefined && rule.style?.bold !== undefined) {
      mergedStyle.bold = rule.style.bold;
    }
    if (mergedStyle.italic === undefined && rule.style?.italic !== undefined) {
      mergedStyle.italic = rule.style.italic;
    }
    if (rule.stopIfTrue) {
      stoppedByRuleId = rule.id;
      break;
    }
  }

  const hideValue = Boolean(
    dataBar?.showValue === false || icon?.showValue === false
  );

  return {
    matched: matchedRuleIds.length > 0,
    matchedRuleIds,
    ...(stoppedByRuleId ? { stoppedByRuleId } : {}),
    ...(dataBar ? { dataBar } : {}),
    ...(colorScaleBg ? { colorScaleBg } : {}),
    ...(icon ? { icon } : {}),
    ...(hideValue ? { hideValue: true } : {}),
    style: { ...mergedStyle },
    ...mergedStyle,
  };
}

export interface IEvaluateConditionalVisualsOptions {
  sheetId?: string;
  workbookSnapshot?: Partial<IWorkbookData>;
  metadata?: ISheetTemplateMetadata;
  rules?: ISheetConditionalRule[];
}

/**
 * Evaluates all conditional formatting rules (`metadata.conditionalRules` + `SHEET_CONDITIONAL_FORMATTING_PLUGIN`)
 * across a worksheet, returning a map keyed by `"${row}_${col}"` for live overlay, HTML print, and vector PDF rendering.
 */
export function evaluateWorksheetConditionalVisuals(
  sheetData: Partial<IWorksheetData>,
  options?: IEvaluateConditionalVisualsOptions
): Map<string, ISheetEvaluatedCellConditionalVisual>;
export function evaluateWorksheetConditionalVisuals(
  workbookSnapshot: Partial<IWorkbookData>,
  sheetId: string,
  cellDataOverride?: IObjectMatrixPrimitiveType<ICellData>,
  metadata?: ISheetTemplateMetadata
): Map<string, ISheetEvaluatedCellConditionalVisual>;
export function evaluateWorksheetConditionalVisuals(
  sheetOrWorkbook: Partial<IWorksheetData> | Partial<IWorkbookData>,
  optionsOrSheetId?: IEvaluateConditionalVisualsOptions | string,
  cellDataOverride?: IObjectMatrixPrimitiveType<ICellData>,
  metadataOverride?: ISheetTemplateMetadata
): Map<string, ISheetEvaluatedCellConditionalVisual> {
  let sheetData: Partial<IWorksheetData>;
  let options: IEvaluateConditionalVisualsOptions | undefined;

  if (typeof optionsOrSheetId === 'string') {
    const wbSnap = sheetOrWorkbook as Partial<IWorkbookData>;
    const rawSheet = wbSnap?.sheets?.[optionsOrSheetId] ?? {};
    sheetData = cellDataOverride ? { ...rawSheet, cellData: cellDataOverride } : rawSheet;
    options = {
      sheetId: optionsOrSheetId,
      workbookSnapshot: wbSnap,
      metadata: metadataOverride,
    };
  } else {
    sheetData = sheetOrWorkbook as Partial<IWorksheetData>;
    options = optionsOrSheetId;
  }

  const out = new Map<string, ISheetEvaluatedCellConditionalVisual>();
  const rules = extractSheetConditionalRules({
    sheetId: options?.sheetId ?? sheetData.id,
    sheetData,
    workbookSnapshot: options?.workbookSnapshot,
    metadata: options?.metadata,
    rules: options?.rules,
  });
  if (rules.length === 0) return out;

  const cellData = sheetData.cellData ?? {};
  const rangeNumsCache = new Map<string, number[]>();
  const candidateCoords = new Set<string>();

  for (const r of rules) {
    const ranges = parseMultiSqref(r.range);
    rangeNumsCache.set(r.id || r.range, collectRangeFiniteNumbers(cellData, ranges));
    for (const rng of ranges) {
      const capEndRow = Math.min(rng.endRow, rng.startRow + 2000);
      const capEndCol = Math.min(rng.endColumn, rng.startColumn + 200);
      for (let rr = rng.startRow; rr <= capEndRow; rr++) {
        for (let cc = rng.startColumn; cc <= capEndCol; cc++) {
          if (cellData[rr]?.[cc] !== undefined) {
            candidateCoords.add(`${rr}_${cc}`);
          }
        }
      }
    }
  }

  for (const key of candidateCoords) {
    const sep = key.indexOf('_');
    const rr = Number(key.slice(0, sep));
    const cc = Number(key.slice(sep + 1));
    const res = evaluateConditionalFormatChain(cellData, rules, rr, cc, rangeNumsCache);
    if (res.matched) {
      out.set(key, res);
    }
  }
  return out;
}

export interface IFilterViewEvalResult {
  visibleRows: number[];
  hiddenRows: number[];
  sortedVisibleRows: number[];
}

function matchesFilterCriterion(
  cell: Nullable<ICellData>,
  criterion: ISheetFilterCriterion | Array<string | number>,
  stylesMap?: Record<string, Nullable<IStyleData>>
): boolean {
  const raw = cell?.v;
  const strVal = raw === undefined || raw === null ? '' : String(raw).trim();
  const numVal = strVal === '' ? Number.NaN : Number(strVal);

  if (Array.isArray(criterion)) {
    const allowed = new Set(criterion.map((v) => String(v).trim()));
    return allowed.has(strVal);
  }

  if (criterion.values && criterion.values.length > 0) {
    const allowed = new Set(criterion.values.map((v) => String(v).trim()));
    if (!allowed.has(strVal)) return false;
  }

  if (criterion.targetColor) {
    const mode = criterion.colorMode ?? 'bg';
    const actualHex = resolveCellColorHex(cell, mode, stylesMap);
    if (actualHex !== normalizeColorHex(criterion.targetColor)) return false;
  }

  const effThreshold = criterion.threshold !== undefined ? criterion.threshold : criterion.value;
  if (criterion.operator && effThreshold !== undefined) {
    const thStr = String(effThreshold).trim();
    const thNum = Number(thStr);
    const bothNum = strVal !== '' && thStr !== '' && Number.isFinite(numVal) && Number.isFinite(thNum);
    switch (criterion.operator) {
      case '>':
      case 'gt':
      case 'greaterThan':
        if (!(bothNum ? numVal > thNum : strVal > thStr)) return false;
        break;
      case '>=':
      case 'gte':
      case 'greaterThanOrEqual':
        if (!(bothNum ? numVal >= thNum : strVal >= thStr)) return false;
        break;
      case '<':
      case 'lt':
      case 'lessThan':
        if (!(bothNum ? numVal < thNum : strVal < thStr)) return false;
        break;
      case '<=':
      case 'lte':
      case 'lessThanOrEqual':
        if (!(bothNum ? numVal <= thNum : strVal <= thStr)) return false;
        break;
      case '==':
      case 'eq':
      case 'equal':
        if (!(bothNum ? numVal === thNum : strVal === thStr)) return false;
        break;
      case '!=':
      case 'neq':
      case 'notEqual':
        if (!(bothNum ? numVal !== thNum : strVal !== thStr)) return false;
        break;
      case 'contains':
        if (!strVal.toLowerCase().includes(thStr.toLowerCase())) return false;
        break;
      case 'notContains':
        if (strVal.toLowerCase().includes(thStr.toLowerCase())) return false;
        break;
    }
  }

  return true;
}

/**
 * Evaluates a collaborator's independent `ISheetFilterView` against `sheetData` WITHOUT mutating
 * shared worksheet cells or `rowData` visibility flags.
 */
export function evaluateFilterViewVisibleRows(
  sheetData: Partial<IWorksheetData>,
  filterView: ISheetFilterView,
  stylesMap?: Record<string, Nullable<IStyleData>>
): IFilterViewEvalResult {
  const cells = sheetData.cellData ?? {};
  const rng = parseA1Range(filterView.range) ?? {
    startRow: 0,
    endRow: Math.max(0, ...Object.keys(cells).map(Number).filter((n) => !Number.isNaN(n))),
    startColumn: 0,
    endColumn: 0,
  };
  const dataStartRow = rng.endRow > rng.startRow ? rng.startRow + 1 : rng.startRow;
  const visibleRows: number[] = [];
  const hiddenRows: number[] = [];

  for (let r = dataStartRow; r <= rng.endRow; r++) {
    let pass = true;
    for (const [colKey, crit] of Object.entries(filterView.criteriaByCol ?? {})) {
      const colIdx = Number(colKey);
      if (Number.isNaN(colIdx) || !crit) continue;
      if (!matchesFilterCriterion(cells[r]?.[colIdx], crit, stylesMap)) {
        pass = false;
        break;
      }
    }
    if (pass) visibleRows.push(r);
    else hiddenRows.push(r);
  }

  const sortedVisibleRows = [...visibleRows];
  if (filterView.sortSpec) {
    const { colIndex, order, ascending } = filterView.sortSpec;
    const sign = order === 'desc' || ascending === false ? -1 : 1;
    sortedVisibleRows.sort((ra, rb) => {
      const va = cells[ra]?.[colIndex]?.v;
      const vb = cells[rb]?.[colIndex]?.v;
      const sa = va == null ? '' : String(va);
      const sb = vb == null ? '' : String(vb);
      const na = Number(sa);
      const nb = Number(sb);
      if (sa !== '' && sb !== '' && Number.isFinite(na) && Number.isFinite(nb)) {
        return (na - nb) * sign || ra - rb;
      }
      return sa.localeCompare(sb, 'zh-CN') * sign || ra - rb;
    });
  }

  return { visibleRows, hiddenRows, sortedVisibleRows };
}

function resolveDataStartRowForRange(
  cells: IObjectMatrixPrimitiveType<ICellData>,
  rng: IRange,
  colIndex: number,
  mode: 'bg' | 'fg',
  targetHex: string,
  stylesMap?: Record<string, Nullable<IStyleData>>,
  hasHeader?: boolean
): number {
  if (typeof hasHeader === 'boolean') {
    return hasHeader && rng.endRow > rng.startRow ? rng.startRow + 1 : rng.startRow;
  }
  if (rng.startRow > 0 || rng.endRow <= rng.startRow) {
    return rng.startRow;
  }
  const firstRowMatchesColor =
    resolveCellColorHex(cells[rng.startRow]?.[colIndex], mode, stylesMap) === targetHex;
  if (firstRowMatchesColor) return rng.startRow;

  const firstRowVals = Object.values(cells[rng.startRow] ?? {});
  const secondRowVals = Object.values(cells[rng.startRow + 1] ?? {});
  const firstAllStrings =
    firstRowVals.length > 0 &&
    firstRowVals.every((c) => c?.v == null || typeof c.v === 'string');
  const secondHasNumbers = secondRowVals.some((c) => typeof c?.v === 'number');
  if (firstAllStrings && (secondHasNumbers || rng.endRow - rng.startRow >= 2)) {
    return rng.startRow + 1;
  }
  return rng.startRow;
}

/**
 * Builds a sorted copy of `sheetData` moving rows in `rangeA1` whose `colIndex` cell matches
 * `targetColor` (`mode: 'bg' | 'fg'`) to the top while preserving relative row order.
 */
export function buildSortedWorksheetByColor(
  sheetData: Partial<IWorksheetData>,
  rangeA1: string,
  colIndex: number,
  mode: 'bg' | 'fg',
  targetColor: string,
  options?: {
    hasHeader?: boolean;
    stylesMap?: Record<string, Nullable<IStyleData>>;
  }
): { nextSheet: Partial<IWorksheetData>; movedCount: number } {
  const rng = parseA1Range(rangeA1);
  if (!rng) return { nextSheet: Tools.deepClone(sheetData), movedCount: 0 };
  const cells = sheetData.cellData ?? {};
  const targetHex = normalizeColorHex(targetColor);
  const dataStart = resolveDataStartRowForRange(
    cells,
    rng,
    colIndex,
    mode,
    targetHex,
    options?.stylesMap,
    options?.hasHeader
  );

  const matchingRows: number[] = [];
  const otherRows: number[] = [];
  for (let r = dataStart; r <= rng.endRow; r++) {
    const cellHex = resolveCellColorHex(cells[r]?.[colIndex], mode, options?.stylesMap);
    if (targetHex && cellHex === targetHex) {
      matchingRows.push(r);
    } else {
      otherRows.push(r);
    }
  }

  const nextOrder = [...matchingRows, ...otherRows];
  const nextSheet = Tools.deepClone(sheetData);
  nextSheet.cellData = nextSheet.cellData ?? {};

  nextOrder.forEach((srcRow, idx) => {
    const dstRow = dataStart + idx;
    nextSheet.cellData![dstRow] = nextSheet.cellData![dstRow] ?? {};
    for (let c = rng.startColumn; c <= rng.endColumn; c++) {
      const srcCell = cells[srcRow]?.[c];
      if (srcCell) {
        nextSheet.cellData![dstRow][c] = Tools.deepClone(srcCell);
      } else {
        delete nextSheet.cellData![dstRow][c];
      }
    }
  });

  return { nextSheet, movedCount: matchingRows.length };
}

/**
 * Computes `rowHiddenMap` (`hd: 0 | 1`) filtering rows in `rangeA1` by cell background or font color.
 */
export function computeColorFilteredRowHiddenMap(
  sheetData: Partial<IWorksheetData>,
  rangeA1: string,
  colIndex: number,
  mode: 'bg' | 'fg',
  targetColor: string,
  options?: {
    hasHeader?: boolean;
    stylesMap?: Record<string, Nullable<IStyleData>>;
  }
): { rowHiddenMap: Record<number, number>; visibleCount: number } {
  const rng = parseA1Range(rangeA1);
  if (!rng) return { rowHiddenMap: {}, visibleCount: 0 };
  const cells = sheetData.cellData ?? {};
  const targetHex = normalizeColorHex(targetColor);
  const dataStart = resolveDataStartRowForRange(
    cells,
    rng,
    colIndex,
    mode,
    targetHex,
    options?.stylesMap,
    options?.hasHeader
  );

  const rowHiddenMap: Record<number, number> = {};
  let visibleCount = 0;
  for (let r = dataStart; r <= rng.endRow; r++) {
    const cellHex = resolveCellColorHex(cells[r]?.[colIndex], mode, options?.stylesMap);
    const keep = Boolean(targetHex && cellHex === targetHex);
    rowHiddenMap[r] = keep ? 0 : 1;
    if (keep) visibleCount++;
  }
  return { rowHiddenMap, visibleCount };
}

function formatSheetQualifier(sheetNameOrId: string): string {
  if (!sheetNameOrId) return '';
  return /[^A-Za-z0-9_\u4e00-\u9fa5]/.test(sheetNameOrId)
    ? `'${sheetNameOrId.replace(/'/g, "''")}'!`
    : `${sheetNameOrId}!`;
}

/**
 * Resolves Excel Structured Table references (`TableName[Column]`, `TableName[@Column]`,
 * `TableName[#Headers]`, `TableName[#Totals]`, `TableName[#All]`, `TableName[#Data]`,
 * and `TableName[[#Totals],[Column]]`) into concrete sheet-qualified A1 ranges!
 */
export function resolveStructuredTableFormula(
  formula: string,
  tables: ISheetStructuredTable[],
  currentRow = 1,
  workbookData?: Partial<IWorkbookData>
): string {
  if (!formula || !Array.isArray(tables) || tables.length === 0) return formula;

  let resolved = formula;
  for (const tbl of tables) {
    if (!tbl?.name) continue;
    const rng = parseA1Range(tbl.range);
    if (!rng) continue;

    const sheetTitle =
      workbookData?.sheets?.[tbl.sheetId]?.name || tbl.sheetId;
    const prefix = formatSheetQualifier(sheetTitle);
    const headerRow = rng.startRow;
    const totalsRow = rng.endRow;
    const dataStartRow = tbl.hasHeader ? Math.min(rng.endRow, rng.startRow + 1) : rng.startRow;
    const dataEndRow = tbl.hasTotalsRow
      ? Math.max(dataStartRow, rng.endRow - 1)
      : rng.endRow;

    const findColIdx = (colName: string): number => {
      const trimmed = colName.trim();
      const idx = tbl.columns.findIndex(
        (c) => c.trim().toLowerCase() === trimmed.toLowerCase()
      );
      return idx >= 0 ? rng.startColumn + idx : -1;
    };

    const escapedTbl = tbl.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

    // 1. Nested specifier + column: `TableName[[#Headers],[Revenue]]` / `TableName[[#Totals],[Revenue]]` / `TableName[[#This Row],[Revenue]]`
    const nestedRegex = new RegExp(
      `\\b${escapedTbl}\\[\\s*\\[\\s*(#[A-Za-z ]+)\\s*\\]\\s*,\\s*\\[\\s*([^\\]]+)\\s*\\]\\s*\\]`,
      'gi'
    );
    resolved = resolved.replace(nestedRegex, (full, specRaw: string, colRaw: string) => {
      const cIdx = findColIdx(colRaw);
      if (cIdx < 0) return full;
      const spec = specRaw.trim().toLowerCase();
      if (spec === '#headers') {
        return `${prefix}${cellCoordsToA1(headerRow, cIdx)}`;
      }
      if (spec === '#totals') {
        return `${prefix}${cellCoordsToA1(totalsRow, cIdx)}`;
      }
      if (spec === '#this row') {
        const effRow = Math.min(dataEndRow, Math.max(dataStartRow, currentRow));
        return `${prefix}${cellCoordsToA1(effRow, cIdx)}`;
      }
      if (spec === '#all') {
        return `${prefix}${cellCoordsToA1(rng.startRow, cIdx)}:${cellCoordsToA1(rng.endRow, cIdx)}`;
      }
      return `${prefix}${cellCoordsToA1(dataStartRow, cIdx)}:${cellCoordsToA1(dataEndRow, cIdx)}`;
    });

    // 2. Single bracket specifier or column: `TableName[#All]`, `TableName[#Headers]`, `TableName[#Totals]`, `TableName[@Column]`, `TableName[Column]`
    const singleBracketRegex = new RegExp(`\\b${escapedTbl}\\[([^\\[\\]]+)\\]`, 'gi');
    resolved = resolved.replace(singleBracketRegex, (full, innerRaw: string) => {
      const inner = innerRaw.trim();
      const lower = inner.toLowerCase();

      if (lower === '#all') {
        return `${prefix}${cellCoordsToA1(rng.startRow, rng.startColumn)}:${cellCoordsToA1(rng.endRow, rng.endColumn)}`;
      }
      if (lower === '#headers') {
        return `${prefix}${cellCoordsToA1(headerRow, rng.startColumn)}:${cellCoordsToA1(headerRow, rng.endColumn)}`;
      }
      if (lower === '#totals') {
        return `${prefix}${cellCoordsToA1(totalsRow, rng.startColumn)}:${cellCoordsToA1(totalsRow, rng.endColumn)}`;
      }
      if (lower === '#data') {
        return `${prefix}${cellCoordsToA1(dataStartRow, rng.startColumn)}:${cellCoordsToA1(dataEndRow, rng.endColumn)}`;
      }
      if (inner.startsWith('@')) {
        const colName = inner.slice(1).trim();
        const cIdx = findColIdx(colName);
        if (cIdx < 0) return full;
        const effRow = Math.min(dataEndRow, Math.max(dataStartRow, currentRow));
        return `${prefix}${cellCoordsToA1(effRow, cIdx)}`;
      }

      const cIdx = findColIdx(inner);
      if (cIdx < 0) return full;
      return `${prefix}${cellCoordsToA1(dataStartRow, cIdx)}:${cellCoordsToA1(dataEndRow, cIdx)}`;
    });
  }

  return resolved;
}

const GLOBAL_STRUCTURED_TABLES = new Map<string, ISheetStructuredTable>();

export function registerStructuredTable(
  table: ISheetStructuredTable,
  registry?: ISheetStructuredTable[]
): ISheetStructuredTable[] {
  const cloned = Tools.deepClone(table);
  GLOBAL_STRUCTURED_TABLES.set(cloned.id || cloned.name, cloned);
  if (registry) {
    const idx = registry.findIndex(
      (t) => t.id === cloned.id || t.name.toLowerCase() === cloned.name.toLowerCase()
    );
    if (idx >= 0) registry[idx] = cloned;
    else registry.push(cloned);
    return registry;
  }
  return Array.from(GLOBAL_STRUCTURED_TABLES.values());
}

export function getStructuredTables(
  sheetId?: string,
  registry?: ISheetStructuredTable[]
): ISheetStructuredTable[] {
  const all = registry ? [...registry] : Array.from(GLOBAL_STRUCTURED_TABLES.values());
  return sheetId ? all.filter((t) => t.sheetId === sheetId) : all;
}

export function sortRangeByColor(
  target:
    | Partial<IWorksheetData>
    | {
        sortRangeByColor: (
          sheetId: string,
          range: string,
          colIndex: number,
          mode: 'bg' | 'fg',
          targetColor: string
        ) => boolean;
      },
  sheetIdOrRange: string,
  rangeOrColIndex: string | number,
  colIndexOrMode: number | 'bg' | 'fg',
  modeOrColor: 'bg' | 'fg' | string,
  maybeColor?: string
): Partial<IWorksheetData> | boolean {
  if (
    target &&
    typeof (target as { sortRangeByColor?: unknown }).sortRangeByColor === 'function' &&
    typeof rangeOrColIndex === 'string' &&
    typeof colIndexOrMode === 'number' &&
    maybeColor !== undefined
  ) {
    return (
      target as {
        sortRangeByColor: (
          sid: string,
          rng: string,
          col: number,
          m: 'bg' | 'fg',
          clr: string
        ) => boolean;
      }
    ).sortRangeByColor(
      sheetIdOrRange,
      rangeOrColIndex,
      colIndexOrMode,
      modeOrColor as 'bg' | 'fg',
      maybeColor
    );
  }
  const { nextSheet } = buildSortedWorksheetByColor(
    target as Partial<IWorksheetData>,
    sheetIdOrRange,
    rangeOrColIndex as number,
    colIndexOrMode as 'bg' | 'fg',
    modeOrColor as string
  );
  return nextSheet;
}

export function filterRowsByColor(
  target:
    | Partial<IWorksheetData>
    | {
        filterRowsByColor: (
          sheetId: string,
          range: string,
          colIndex: number,
          mode: 'bg' | 'fg',
          targetColor: string
        ) => boolean;
      },
  sheetIdOrRange: string,
  rangeOrColIndex: string | number,
  colIndexOrMode: number | 'bg' | 'fg',
  modeOrColor: 'bg' | 'fg' | string,
  maybeColor?: string
): Partial<IWorksheetData> | boolean {
  if (
    target &&
    typeof (target as { filterRowsByColor?: unknown }).filterRowsByColor === 'function' &&
    typeof rangeOrColIndex === 'string' &&
    typeof colIndexOrMode === 'number' &&
    maybeColor !== undefined
  ) {
    return (
      target as {
        filterRowsByColor: (
          sid: string,
          rng: string,
          col: number,
          m: 'bg' | 'fg',
          clr: string
        ) => boolean;
      }
    ).filterRowsByColor(
      sheetIdOrRange,
      rangeOrColIndex,
      colIndexOrMode,
      modeOrColor as 'bg' | 'fg',
      maybeColor
    );
  }
  const sheet = Tools.deepClone(target as Partial<IWorksheetData>);
  const { rowHiddenMap } = computeColorFilteredRowHiddenMap(
    sheet,
    sheetIdOrRange,
    rangeOrColIndex as number,
    colIndexOrMode as 'bg' | 'fg',
    modeOrColor as string
  );
  sheet.rowData = sheet.rowData ?? {};
  for (const [rk, hdVal] of Object.entries(rowHiddenMap)) {
    const r = Number(rk);
    sheet.rowData[r] = { ...(sheet.rowData[r] ?? {}), hd: hdVal ? 1 : 0 };
  }
  return sheet;
}
