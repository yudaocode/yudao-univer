import {
  type IBorderStyleData,
  type ICellData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
} from '@univerjs/core';
import type {
  ISheetDrillLink,
  ISheetQueryParamField,
  ISheetResolvedDrillLink,
  SheetQuerySearchMode,
} from '../types/sheet-report';
import { formatCnMoney, getCellYudaoMeta } from './sheet-pro-analytics';

function resolveNestedValue(source: Record<string, unknown> | undefined, rawPath: string): unknown {
  if (!source || !rawPath) return undefined;
  const clean = rawPath.replace(/^[#$]/, '').replace(/\[\]/g, '').trim();
  if (!clean) return undefined;
  if (clean in source) return source[clean];
  const parts = clean.replace(/\[(\d+)\]/g, '.$1').split('.').filter(Boolean);
  let cur: unknown = source;
  for (const part of parts) {
    if (cur == null || typeof cur !== 'object') return undefined;
    cur = (cur as Record<string, unknown>)[part];
  }
  return cur;
}

function parseComparableNumberOrDate(raw: unknown): { kind: 'number' | 'date' | 'string'; num: number; str: string } {
  const str = raw == null ? '' : String(raw).trim();
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    return { kind: 'number', num: raw, str };
  }
  if (str !== '' && /^-?\d+(?:\.\d+)?$/.test(str)) {
    const n = Number(str);
    if (Number.isFinite(n)) {
      return { kind: 'number', num: n, str };
    }
  }
  if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(str)) {
    const normalized = str.replace(/\//g, '-').replace(' ', 'T');
    const ts = Date.parse(normalized);
    if (!Number.isNaN(ts)) {
      return { kind: 'date', num: ts, str };
    }
  }
  return { kind: 'string', num: Number.NaN, str };
}

function compareScalarValues(leftRaw: unknown, rightRaw: unknown): number | null {
  if (leftRaw === undefined || leftRaw === null || String(leftRaw).trim() === '') return null;
  if (rightRaw === undefined || rightRaw === null || String(rightRaw).trim() === '') return null;
  const l = parseComparableNumberOrDate(leftRaw);
  const r = parseComparableNumberOrDate(rightRaw);
  if (l.kind === 'number' && r.kind === 'number') {
    return l.num === r.num ? 0 : l.num < r.num ? -1 : 1;
  }
  if (l.kind === 'date' && r.kind === 'date') {
    return l.num === r.num ? 0 : l.num < r.num ? -1 : 1;
  }
  return l.str === r.str ? 0 : l.str < r.str ? -1 : 1;
}

function isEmptyQueryVal(val: unknown): boolean {
  if (val === undefined || val === null || val === '') return true;
  if (Array.isArray(val)) {
    return val.length === 0 || val.every((item) => item === undefined || item === null || item === '');
  }
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if ('start' in obj || 'end' in obj || 'min' in obj || 'max' in obj) {
      const low = obj.start ?? obj.min;
      const high = obj.end ?? obj.max;
      return (low == null || low === '') && (high == null || high === '');
    }
  }
  return false;
}

function parseRangeBounds(val: unknown): { low?: unknown; high?: unknown } {
  if (Array.isArray(val)) {
    return { low: val[0], high: val[1] };
  }
  if (val && typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    return {
      low: obj.start ?? obj.min,
      high: obj.end ?? obj.max,
    };
  }
  if (typeof val === 'string') {
    const sep = val.includes('~') ? '~' : val.includes(',') ? ',' : null;
    if (sep) {
      const [a, b] = val.split(sep).map((s) => s.trim());
      return { low: a || undefined, high: b || undefined };
    }
  }
  return { low: val, high: val };
}

function matchesQueryFieldCondition(
  itemVal: unknown,
  filterVal: unknown,
  mode: SheetQuerySearchMode
): boolean {
  switch (mode) {
    case 'exact': {
      const target =
        Array.isArray(filterVal) && filterVal.length > 0
          ? filterVal[filterVal.length - 1]
          : filterVal;
      const cmp = compareScalarValues(itemVal, target);
      if (cmp !== null) return cmp === 0;
      return String(itemVal ?? '').trim() === String(target ?? '').trim();
    }
    case 'fuzzy': {
      const hay = String(itemVal ?? '').toLowerCase();
      const needle = String(filterVal ?? '').trim().toLowerCase();
      if (!needle) return true;
      return hay.includes(needle);
    }
    case 'gt': {
      const cmp = compareScalarValues(itemVal, filterVal);
      return cmp !== null && cmp > 0;
    }
    case 'gte': {
      const cmp = compareScalarValues(itemVal, filterVal);
      return cmp !== null && cmp >= 0;
    }
    case 'lt': {
      const cmp = compareScalarValues(itemVal, filterVal);
      return cmp !== null && cmp < 0;
    }
    case 'lte': {
      const cmp = compareScalarValues(itemVal, filterVal);
      return cmp !== null && cmp <= 0;
    }
    case 'range': {
      const { low, high } = parseRangeBounds(filterVal);
      if (low !== undefined && low !== null && String(low).trim() !== '') {
        const cmpLow = compareScalarValues(itemVal, low);
        if (cmpLow === null || cmpLow < 0) return false;
      }
      if (high !== undefined && high !== null && String(high).trim() !== '') {
        let effectiveHigh: unknown = high;
        if (
          typeof high === 'string' &&
          /^\d{4}[-/]\d{1,2}[-/]\d{1,2}$/.test(high.trim()) &&
          typeof itemVal === 'string' &&
          itemVal.trim().length > 10
        ) {
          effectiveHigh = `${high.trim()}T23:59:59.999`;
        }
        const cmpHigh = compareScalarValues(itemVal, effectiveHigh);
        if (cmpHigh === null || cmpHigh > 0) return false;
      }
      return true;
    }
    case 'in': {
      const list = Array.isArray(filterVal)
        ? filterVal
        : String(filterVal ?? '')
            .split(',')
            .map((s) => s.trim())
            .filter(Boolean);
      if (list.length === 0) return true;
      return list.some((candidate) => {
        const cmp = compareScalarValues(itemVal, candidate);
        return cmp !== null
          ? cmp === 0
          : String(itemVal ?? '').trim() === String(candidate ?? '').trim();
      });
    }
    default:
      return true;
  }
}

/**
 * Filters dataset arrays according to declarative `ISheetQueryParamField` definitions
 * (`exact`, `fuzzy`, `gt`, `gte`, `lt`, `lte`, `range`, `in`) and injects resolved
 * scalar parameter maps under both `param` (`${param.xxx}`) and `$param` (`$param.xxx`).
 */
export function filterDatasetsWithQueryParams(
  datasets: Record<string, unknown>,
  queryValues: Record<string, unknown> = {},
  paramFields: ISheetQueryParamField[] = []
): Record<string, unknown> {
  const out: Record<string, unknown> = { ...(datasets ?? {}) };

  const existingParam =
    out.param && typeof out.param === 'object' && !Array.isArray(out.param)
      ? (out.param as Record<string, unknown>)
      : {};
  const existingDollarParam =
    out.$param && typeof out.$param === 'object' && !Array.isArray(out.$param)
      ? (out.$param as Record<string, unknown>)
      : {};

  const resolvedParams: Record<string, unknown> = {
    ...existingParam,
    ...existingDollarParam,
    ...queryValues,
  };

  for (const field of paramFields) {
    const explicit = queryValues[field.name];
    if (explicit !== undefined) {
      resolvedParams[field.name] = explicit;
    } else if (resolvedParams[field.name] === undefined && field.defaultValue !== undefined) {
      resolvedParams[field.name] = field.defaultValue;
    }
  }

  // Clone arrays so filtering never mutates caller's source arrays
  const clonedArrays = new Map<string, Array<Record<string, unknown>>>();
  for (const [k, v] of Object.entries(out)) {
    if (Array.isArray(v)) {
      clonedArrays.set(
        k,
        v.map((row) => (row && typeof row === 'object' ? { ...(row as Record<string, unknown>) } : row))
      );
    }
  }

  for (const field of paramFields) {
    const val = resolvedParams[field.name];
    if (isEmptyQueryVal(val)) continue;

    const targetField = field.targetField || field.name;
    const mode: SheetQuerySearchMode =
      field.searchMode ??
      (field.widget === 'dateRange'
        ? 'range'
        : field.widget === 'multiSelect'
          ? 'in'
          : 'exact');

    const candidateKeys = field.datasetCode
      ? clonedArrays.has(field.datasetCode)
        ? [field.datasetCode]
        : []
      : Array.from(clonedArrays.keys()).filter((dsKey) => {
          const arr = clonedArrays.get(dsKey) ?? [];
          return arr.some(
            (row) =>
              row &&
              typeof row === 'object' &&
              resolveNestedValue(row as Record<string, unknown>, targetField) !== undefined
          );
        });

    for (const dsKey of candidateKeys) {
      const curArr = clonedArrays.get(dsKey) ?? [];
      const filtered = curArr.filter((row) => {
        if (!row || typeof row !== 'object') return false;
        const itemVal = resolveNestedValue(row as Record<string, unknown>, targetField);
        return matchesQueryFieldCondition(itemVal, val, mode);
      });
      clonedArrays.set(dsKey, filtered);
    }
  }

  for (const [dsKey, arr] of clonedArrays.entries()) {
    out[dsKey] = arr;
  }

  out.param = { ...resolvedParams };
  out.$param = { ...resolvedParams };
  return out;
}

/**
 * Period-over-period growth `(current - previous) / Math.abs(previous)` (returns `0` when `previous === 0`).
 */
export function computeMomGrowth(current: unknown, previous: unknown): number {
  const cur = Number(current);
  const prev = Number(previous);
  if (!Number.isFinite(cur) || !Number.isFinite(prev) || prev === 0) return 0;
  return Math.round(((cur - prev) / Math.abs(prev)) * 1e6) / 1e6;
}

/**
 * Year-over-year growth `(current - priorYear) / Math.abs(priorYear)` (returns `0` when `priorYear === 0`).
 */
export function computeYoyGrowth(current: unknown, priorYear: unknown): number {
  const cur = Number(current);
  const prior = Number(priorYear);
  if (!Number.isFinite(cur) || !Number.isFinite(prior) || prior === 0) return 0;
  return Math.round(((cur - prior) / Math.abs(prior)) * 1e6) / 1e6;
}

/**
 * Share ratio `value / sum(datasetValues)` or `value / total` (returns `0` when denominator is `0`).
 */
export function computeShareRatio(value: unknown, datasetOrTotal: unknown): number {
  const v = Number(value);
  if (!Number.isFinite(v)) return 0;
  let total = 0;
  if (Array.isArray(datasetOrTotal)) {
    for (const item of datasetOrTotal) {
      const n = Number(item);
      if (item !== null && item !== undefined && String(item).trim() !== '' && Number.isFinite(n)) {
        total += n;
      }
    }
  } else {
    const t = Number(datasetOrTotal);
    total = Number.isFinite(t) ? t : 0;
  }
  if (total === 0) return 0;
  return Math.round((v / total) * 1e6) / 1e6;
}

/**
 * 1-based competition rank (`'desc'` default or `'asc'`) within active group/dataset values.
 */
export function computeDatasetRank(
  value: unknown,
  values: unknown[],
  order: 'desc' | 'asc' | number | boolean = 'desc'
): number {
  const target = Number(value);
  if (!Number.isFinite(target)) return 0;
  const nums: number[] = [];
  for (const item of values) {
    const n = Number(item);
    if (item !== null && item !== undefined && String(item).trim() !== '' && Number.isFinite(n)) {
      nums.push(n);
    }
  }
  if (nums.length === 0) return 1;
  const isAsc =
    order === 'asc' ||
    order === 1 ||
    order === true ||
    (typeof order === 'string' && order.trim().toLowerCase() === 'asc');
  let betterCount = 0;
  for (const n of nums) {
    if (isAsc ? n < target : n > target) {
      betterCount++;
    }
  }
  return betterCount + 1;
}

/**
 * Running cumulative sum up to `upToIndex` (0-based inclusive).
 */
export function computeCumulativeSum(values: unknown[], upToIndex: number): number {
  if (!Array.isArray(values) || values.length === 0 || upToIndex < 0) return 0;
  const end = Math.min(values.length - 1, Math.floor(upToIndex));
  let sum = 0;
  for (let i = 0; i <= end; i++) {
    const raw = values[i];
    const n = Number(raw);
    if (raw !== null && raw !== undefined && String(raw).trim() !== '' && Number.isFinite(n)) {
      sum += n;
    }
  }
  return Math.round(sum * 1e6) / 1e6;
}

export function evaluateNvl(val: unknown, fallback: unknown): unknown {
  if (val === undefined || val === null || val === '') {
    return fallback ?? '';
  }
  return val;
}

export function evaluateIntVal(val: unknown): number {
  if (val === undefined || val === null || String(val).trim() === '') return 0;
  const n = Number(val);
  if (Number.isFinite(n)) return Math.trunc(n);
  const parsed = Number.parseInt(String(val).trim(), 10);
  return Number.isFinite(parsed) ? parsed : 0;
}

export function evaluateStrVal(val: unknown): string {
  if (val === undefined || val === null) return '';
  return String(val);
}

function letterToColIdxLocal(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function parseA1RangeLocal(rangeOrCell: string): IRange | null {
  const clean = rangeOrCell.includes('!') ? rangeOrCell.split('!').pop()! : rangeOrCell;
  const parts = clean.split(':');
  const parsePt = (ref: string) => {
    const m = ref.trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
    if (!m) return null;
    return {
      col: letterToColIdxLocal(m[1]),
      row: Math.max(0, Number(m[2]) - 1),
    };
  };
  const s = parsePt(parts[0]);
  const e = parts[1] ? parsePt(parts[1]) : s;
  if (!s || !e) return null;
  return {
    startRow: Math.min(s.row, e.row),
    endRow: Math.max(s.row, e.row),
    startColumn: Math.min(s.col, e.col),
    endColumn: Math.max(s.col, e.col),
  };
}

export function findSheetDrillLinkAtCell(
  links: ISheetDrillLink[] | undefined,
  row: number,
  col: number
): ISheetDrillLink | undefined {
  if (!Array.isArray(links) || links.length === 0) return undefined;
  for (const link of links) {
    const rng = parseA1RangeLocal(link.rangeOrCell);
    if (
      rng &&
      row >= rng.startRow &&
      row <= rng.endRow &&
      col >= rng.startColumn &&
      col <= rng.endColumn
    ) {
      return link;
    }
  }
  return undefined;
}

function resolveDrillValueExpr(
  rawExpr: string,
  rowContext: Record<string, unknown> | undefined,
  cellValue: unknown
): string {
  const trimmed = rawExpr.trim();
  if (!trimmed) return '';
  if (
    (trimmed.startsWith("'") && trimmed.endsWith("'")) ||
    (trimmed.startsWith('"') && trimmed.endsWith('"'))
  ) {
    return trimmed.slice(1, -1);
  }

  if (
    trimmed === '${value}' ||
    trimmed === '#{value}' ||
    trimmed === '{value}' ||
    trimmed === '$value'
  ) {
    return cellValue == null ? '' : String(cellValue);
  }

  const singleWrapped = trimmed.match(/^(?:\$|#)?\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}$/u);
  const candidatePath = singleWrapped ? singleWrapped[1] : trimmed;

  if (candidatePath.startsWith('$param.')) {
    const paramName = candidatePath.slice('$param.'.length);
    const pVal =
      resolveNestedValue(
        (rowContext?.$param as Record<string, unknown> | undefined) ??
          (rowContext?.param as Record<string, unknown> | undefined),
        paramName
      ) ?? resolveNestedValue(rowContext, candidatePath);
    return pVal == null ? '' : String(pVal);
  }

  if (rowContext) {
    const direct = resolveNestedValue(rowContext, candidatePath);
    if (direct !== undefined && direct !== null) {
      return String(direct);
    }
    const cleanNoHash = candidatePath.replace(/^#/, '');
    const dotIdx = cleanNoHash.indexOf('.');
    if (dotIdx > 0) {
      const tailField = cleanNoHash.slice(dotIdx + 1);
      const fromRowTail = resolveNestedValue(rowContext, tailField);
      if (fromRowTail !== undefined && fromRowTail !== null) {
        return String(fromRowTail);
      }
    }
  }

  if (candidatePath === 'value') {
    return cellValue == null ? '' : String(cellValue);
  }

  // Mixed template interpolation e.g. `SO-${id}`
  if (trimmed.includes('${') || trimmed.includes('#{')) {
    return trimmed.replace(/(?:\$|#)\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}/gu, (_m, inner) =>
      resolveDrillValueExpr(`\${${inner}}`, rowContext, cellValue)
    );
  }

  return singleWrapped ? '' : trimmed;
}

/**
 * Resolves a parameterized `ISheetDrillLink` against `rowContext` and `cellValue`,
 * producing either an encoded query-string URL (`linkType === 'url'`) or a structured
 * worksheet filter payload (`linkType === 'sheet'`).
 */
export function resolveSheetDrillLink(
  link: ISheetDrillLink,
  rowContext: Record<string, unknown> = {},
  cellValue?: unknown
): ISheetResolvedDrillLink {
  const resolvedParams: Record<string, string> = {};
  for (const p of link.params ?? []) {
    if (!p.name) continue;
    resolvedParams[p.name] = resolveDrillValueExpr(p.valueExpr ?? '', rowContext, cellValue);
  }

  const targetWindow = link.targetWindow ?? '_blank';
  if (link.linkType === 'sheet') {
    const targetSheetId = link.targetSheetId ?? '';
    const qs = Object.entries(resolvedParams)
      .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`)
      .join('&');
    return {
      id: link.id,
      linkType: 'sheet',
      targetWindow,
      resolvedParams,
      targetSheetId,
      url: `#sheet=${encodeURIComponent(targetSheetId)}${qs ? `&${qs}` : ''}`,
      sheetFilterPayload: {
        targetSheetId,
        filters: resolvedParams,
      },
    };
  }

  let baseUrl = link.url ?? '';
  const consumedInPath = new Set<string>();
  baseUrl = baseUrl.replace(/\$?\{([\p{L}\p{N}_-]+)\}/gu, (full, key) => {
    if (key === 'value') {
      return encodeURIComponent(cellValue == null ? '' : String(cellValue));
    }
    if (key in resolvedParams) {
      consumedInPath.add(key);
      return encodeURIComponent(resolvedParams[key]);
    }
    const ctxVal = resolveNestedValue(rowContext, key);
    if (ctxVal !== undefined && ctxVal !== null) {
      return encodeURIComponent(String(ctxVal));
    }
    return full;
  });

  const queryEntries = Object.entries(resolvedParams).filter(([k]) => !consumedInPath.has(k));
  const queryString = queryEntries
    .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`)
    .join('&');

  const finalUrl = queryString
    ? `${baseUrl}${baseUrl.includes('?') ? '&' : '?'}${queryString}`
    : baseUrl;

  return {
    id: link.id,
    linkType: 'url',
    targetWindow,
    resolvedParams,
    url: finalUrl,
  };
}

// ============================================================================
// Pure-TS Zero-Node-Dep OpenXML Word (.docx) Exporter + Store PKZIP Helpers
// ============================================================================

const DOCX_CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function docxCrc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = DOCX_CRC32_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function packDocxStoreZip(files: Array<{ name: string; content: string | Uint8Array }>): Uint8Array {
  const encoder = new TextEncoder();
  const entries = files.map((f) => {
    const nameBytes = encoder.encode(f.name);
    const dataBytes = typeof f.content === 'string' ? encoder.encode(f.content) : f.content;
    return {
      nameBytes,
      dataBytes,
      crc: docxCrc32(dataBytes),
      offset: 0,
    };
  });

  let localTotal = 0;
  for (const e of entries) {
    e.offset = localTotal;
    localTotal += 30 + e.nameBytes.length + e.dataBytes.length;
  }

  let centralTotal = 0;
  for (const e of entries) {
    centralTotal += 46 + e.nameBytes.length;
  }

  const out = new Uint8Array(localTotal + centralTotal + 22);
  const view = new DataView(out.buffer);
  let pos = 0;

  for (const e of entries) {
    view.setUint32(pos, 0x04034b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 0x0800, true);
    view.setUint16(pos + 8, 0, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0x5821, true);
    view.setUint32(pos + 14, e.crc, true);
    view.setUint32(pos + 18, e.dataBytes.length, true);
    view.setUint32(pos + 22, e.dataBytes.length, true);
    view.setUint16(pos + 26, e.nameBytes.length, true);
    view.setUint16(pos + 28, 0, true);
    pos += 30;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
    out.set(e.dataBytes, pos);
    pos += e.dataBytes.length;
  }

  const cdStart = pos;
  for (const e of entries) {
    view.setUint32(pos, 0x02014b50, true);
    view.setUint16(pos + 4, 20, true);
    view.setUint16(pos + 6, 20, true);
    view.setUint16(pos + 8, 0x0800, true);
    view.setUint16(pos + 10, 0, true);
    view.setUint16(pos + 12, 0, true);
    view.setUint16(pos + 14, 0x5821, true);
    view.setUint32(pos + 16, e.crc, true);
    view.setUint32(pos + 20, e.dataBytes.length, true);
    view.setUint32(pos + 24, e.dataBytes.length, true);
    view.setUint16(pos + 28, e.nameBytes.length, true);
    view.setUint16(pos + 30, 0, true);
    view.setUint16(pos + 32, 0, true);
    view.setUint16(pos + 34, 0, true);
    view.setUint16(pos + 36, 0, true);
    view.setUint32(pos + 38, 0, true);
    view.setUint32(pos + 42, e.offset, true);
    pos += 46;
    out.set(e.nameBytes, pos);
    pos += e.nameBytes.length;
  }

  view.setUint32(pos, 0x06054b50, true);
  view.setUint16(pos + 4, 0, true);
  view.setUint16(pos + 6, 0, true);
  view.setUint16(pos + 8, entries.length, true);
  view.setUint16(pos + 10, entries.length, true);
  view.setUint32(pos + 12, centralTotal, true);
  view.setUint32(pos + 16, cdStart, true);
  view.setUint16(pos + 20, 0, true);
  return out;
}

/**
 * Extracts UTF-8 text files stored inside a store-method PKZIP archive (e.g. `.docx`).
 */
export function extractStoreZipEntries(zipBytes: Uint8Array): Record<string, string> {
  const out: Record<string, string> = {};
  if (!zipBytes || zipBytes.byteLength < 30) return out;
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder();
  let pos = 0;
  while (pos + 30 <= zipBytes.byteLength) {
    const sig = view.getUint32(pos, true);
    if (sig !== 0x04034b50) break;
    const compMethod = view.getUint16(pos + 8, true);
    const compSize = view.getUint32(pos + 18, true);
    const nameLen = view.getUint16(pos + 26, true);
    const extraLen = view.getUint16(pos + 28, true);
    const nameStart = pos + 30;
    const dataStart = nameStart + nameLen + extraLen;
    if (dataStart + compSize > zipBytes.byteLength) break;
    const name = decoder.decode(zipBytes.subarray(nameStart, nameStart + nameLen));
    if (compMethod === 0) {
      out[name] = decoder.decode(zipBytes.subarray(dataStart, dataStart + compSize));
    }
    pos = dataStart + compSize;
  }
  return out;
}

function escapeOpenXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function normalizeHex6(raw?: Nullable<string>): string | null {
  if (!raw) return null;
  const clean = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return clean.toUpperCase();
  if (/^[0-9a-fA-F]{8}$/.test(clean)) return clean.slice(2, 8).toUpperCase();
  if (/^[0-9a-fA-F]{3}$/.test(clean)) {
    return `${clean[0]}${clean[0]}${clean[1]}${clean[1]}${clean[2]}${clean[2]}`.toUpperCase();
  }
  return null;
}

function resolveDocxCellStyle(
  cell: Nullable<ICellData>,
  stylesMap: Record<string, Nullable<IStyleData>>
): Nullable<IStyleData> {
  if (!cell?.s) return null;
  if (typeof cell.s === 'string') return stylesMap[cell.s] ?? null;
  return cell.s;
}

function buildDocxBorderEdgeXml(
  tagName: 'top' | 'bottom' | 'left' | 'right',
  edge: Nullable<IBorderStyleData>
): string {
  if (!edge || edge.s === 0) {
    return `<w:${tagName} w:val="single" w:sz="4" w:space="0" w:color="E3E5EA"/>`;
  }
  const color = normalizeHex6(edge.cl?.rgb) ?? '4E5565';
  const sz = edge.s && edge.s >= 8 ? 12 : edge.s && edge.s >= 2 ? 6 : 4;
  const val = edge.s === 7 ? 'double' : edge.s === 2 || edge.s === 3 ? 'dashed' : 'single';
  return `<w:${tagName} w:val="${val}" w:sz="${sz}" w:space="0" w:color="${color}"/>`;
}

/**
 * Pure-TS zero-Node-dep OpenXML `.docx` generator converting a worksheet grid into a Word table:
 * - Preserves horizontal & vertical merges via `<w:gridSpan>` and `<w:vMerge>`
 * - Preserves cell fill `<w:shd>`, borders `<w:tcBorders>`, text color, bold, italic, font size, alignment
 * - Generates proportional `<w:tblGrid>` `<w:gridCol>` widths in twips (`dxa`)
 */
export function exportSheetToDocxBytes(
  workbookData: IWorkbookData,
  sheetId?: string
): Uint8Array {
  const targetSid =
    sheetId ??
    workbookData.sheetOrder?.[0] ??
    Object.keys(workbookData.sheets ?? {})[0] ??
    '';
  const sheet: Partial<IWorksheetData> = workbookData.sheets?.[targetSid] ?? {};
  const cells = sheet.cellData ?? {};
  const merges = sheet.mergeData ?? [];
  const stylesMap = workbookData.styles ?? {};

  let maxR = -1;
  let maxC = -1;
  for (const rk of Object.keys(cells).map(Number)) {
    if (Number.isNaN(rk)) continue;
    const rObj = cells[rk] ?? {};
    for (const ck of Object.keys(rObj).map(Number)) {
      if (Number.isNaN(ck)) continue;
      const cell = rObj[ck];
      if (
        cell &&
        ((cell.v !== undefined && cell.v !== null && String(cell.v) !== '') ||
          cell.f ||
          cell.s ||
          getCellYudaoMeta(cell))
      ) {
        if (rk > maxR) maxR = rk;
        if (ck > maxC) maxC = ck;
      }
    }
  }
  for (const m of merges) {
    if (m.endRow > maxR) maxR = m.endRow;
    if (m.endColumn > maxC) maxC = m.endColumn;
  }

  if (maxR < 0) maxR = 0;
  if (maxC < 0) maxC = 0;

  const visibleRows: number[] = [];
  for (let r = 0; r <= maxR; r++) {
    if (sheet.rowData?.[r]?.hd === 1) continue;
    visibleRows.push(r);
  }
  const visibleCols: number[] = [];
  for (let c = 0; c <= maxC; c++) {
    if (sheet.columnData?.[c]?.hd === 1) continue;
    visibleCols.push(c);
  }
  if (visibleCols.length === 0) visibleCols.push(0);

  // Landscape A4 when wide (>6 cols or raw px > 680), otherwise Portrait A4
  const rawColPx = visibleCols.map((c) => Math.max(36, sheet.columnData?.[c]?.w ?? 100));
  const totalRawPx = rawColPx.reduce((a, b) => a + b, 0) || 600;
  const isLandscape = visibleCols.length > 6 || totalRawPx > 680;
  const pageWTwips = isLandscape ? 16838 : 11906;
  const pageHTwips = isLandscape ? 11906 : 16838;
  const marginTwips = 720; // 0.5 inch margins
  const usableTwips = pageWTwips - marginTwips * 2;

  // Proportional <w:tblGrid> column widths in twips (1 px = 15 twips, scaled to fit usable page width)
  const rawColTwips = rawColPx.map((px) => Math.round(px * 15));
  const rawSumTwips = rawColTwips.reduce((a, b) => a + b, 0) || usableTwips;
  const scale = rawSumTwips > usableTwips ? usableTwips / rawSumTwips : 1;
  const colTwipsByVisIdx = rawColTwips.map((tw) => Math.max(360, Math.round(tw * scale)));
  const totalTableTwips = colTwipsByVisIdx.reduce((a, b) => a + b, 0);

  const visColPosMap = new Map<number, number>();
  visibleCols.forEach((colNum, idx) => visColPosMap.set(colNum, idx));

  // Build merge lookup across visible rows & columns
  interface IDocxMergeCellState {
    colSpan: number;
    vMerge?: 'restart' | 'continue';
    masterRow: number;
    masterCol: number;
  }
  const mergeStateMap = new Map<string, IDocxMergeCellState>();
  const skipCellSet = new Set<string>();

  for (const m of merges) {
    const visRowsInM = visibleRows.filter((r) => r >= m.startRow && r <= m.endRow);
    const visColsInM = visibleCols.filter((c) => c >= m.startColumn && c <= m.endColumn);
    if (visRowsInM.length === 0 || visColsInM.length === 0) continue;

    const firstVisR = visRowsInM[0];
    const firstVisC = visColsInM[0];
    const colSpan = visColsInM.length;
    const isVertMerge = visRowsInM.length > 1;

    visRowsInM.forEach((rr, rIdx) => {
      mergeStateMap.set(`${rr}_${firstVisC}`, {
        colSpan,
        vMerge: isVertMerge ? (rIdx === 0 ? 'restart' : 'continue') : undefined,
        masterRow: m.startRow,
        masterCol: m.startColumn,
      });
      for (let cIdx = 1; cIdx < visColsInM.length; cIdx++) {
        skipCellSet.add(`${rr}_${visColsInM[cIdx]}`);
      }
    });
  }

  const hyperlinkRels: Array<{ id: string; url: string }> = [];
  const registerHyperlinkRel = (url: string): string => {
    const existing = hyperlinkRels.find((h) => h.url === url);
    if (existing) return existing.id;
    const id = `rIdLink${hyperlinkRels.length + 1}`;
    hyperlinkRels.push({ id, url });
    return id;
  };

  const tblGridXml = `<w:tblGrid>${colTwipsByVisIdx.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  const trXmlList: string[] = [];

  for (const r of visibleRows) {
    const rowHeightPx = sheet.rowData?.[r]?.h ?? 24;
    const rowTwips = Math.max(240, Math.round(rowHeightPx * 15));
    const tcXmlList: string[] = [];

    for (let vcIdx = 0; vcIdx < visibleCols.length; vcIdx++) {
      const c = visibleCols[vcIdx];
      const cellKey = `${r}_${c}`;
      if (skipCellSet.has(cellKey)) continue;

      const mState = mergeStateMap.get(cellKey);
      const colSpan = mState?.colSpan ?? 1;
      let spanWidthTwips = 0;
      for (let k = 0; k < colSpan && vcIdx + k < colTwipsByVisIdx.length; k++) {
        spanWidthTwips += colTwipsByVisIdx[vcIdx + k];
      }

      const styleSrcCell = mState
        ? (cells[r]?.[c] ?? cells[mState.masterRow]?.[mState.masterCol])
        : cells[r]?.[c];
      const contentCell =
        mState && mState.vMerge === 'continue'
          ? null
          : mState
            ? (cells[mState.masterRow]?.[mState.masterCol] ?? cells[r]?.[c])
            : cells[r]?.[c];

      const st = resolveDocxCellStyle(styleSrcCell, stylesMap);
      const meta = getCellYudaoMeta(contentCell ?? styleSrcCell);

      const tcPrParts: string[] = [`<w:tcW w:w="${spanWidthTwips}" w:type="dxa"/>`];
      if (colSpan > 1) {
        tcPrParts.push(`<w:gridSpan w:val="${colSpan}"/>`);
      }
      if (mState?.vMerge === 'restart') {
        tcPrParts.push('<w:vMerge w:val="restart"/>');
      } else if (mState?.vMerge === 'continue') {
        tcPrParts.push('<w:vMerge w:val="continue"/>');
      }

      const tcBordersXml = `<w:tcBorders>${[
        buildDocxBorderEdgeXml('top', st?.bd?.t),
        buildDocxBorderEdgeXml('left', st?.bd?.l),
        buildDocxBorderEdgeXml('bottom', st?.bd?.b),
        buildDocxBorderEdgeXml('right', st?.bd?.r),
      ].join('')}</w:tcBorders>`;
      tcPrParts.push(tcBordersXml);

      const bgHex = normalizeHex6(st?.bg?.rgb);
      if (bgHex) {
        tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bgHex}"/>`);
      }
      tcPrParts.push('<w:vAlign w:val="center"/>');

      let jcVal: 'left' | 'center' | 'right' = 'left';
      if (st?.ht === 2) {
        jcVal = 'center';
      } else if (st?.ht === 3 || (st?.ht === undefined && typeof contentCell?.v === 'number')) {
        jcVal = 'right';
      }

      let displayText = '';
      if (contentCell) {
        if (meta?.diagonal) {
          displayText = meta.diagonal.text.replace(/\|/g, ' / ');
        } else if (meta?.renderType === 'cnMoney' && contentCell.v != null && String(contentCell.v) !== '') {
          displayText = formatCnMoney(contentCell.v as number | string);
        } else if (contentCell.v !== undefined && contentCell.v !== null) {
          displayText = String(contentCell.v);
        }
      }

      const rPrParts: string[] = [
        '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>',
      ];
      if (st?.bl === 1) rPrParts.push('<w:b/>');
      if (st?.it === 1) rPrParts.push('<w:i/>');
      const fgHex = normalizeHex6(st?.cl?.rgb);
      if (fgHex) rPrParts.push(`<w:color w:val="${fgHex}"/>`);
      const fontSizePt = st?.fs && st.fs > 0 ? st.fs : 10;
      const halfPt = Math.max(12, Math.round(fontSizePt * 2));
      rPrParts.push(`<w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/>`);

      const customObj = (contentCell?.custom ?? {}) as Record<string, any>;
      const cellLinkUrl =
        typeof customObj.yudaoHyperlink === 'string'
          ? customObj.yudaoHyperlink
          : typeof customObj.hyperlink?.url === 'string'
            ? customObj.hyperlink.url
            : meta?.drillDown?.mode === 'url'
              ? meta.drillDown.target
              : undefined;

      if (cellLinkUrl && !fgHex) {
        rPrParts.push('<w:color w:val="2C53F1"/><w:u w:val="single"/>');
      }

      const runXml = displayText
        ? `<w:r><w:rPr>${rPrParts.join('')}</w:rPr><w:t xml:space="preserve">${escapeOpenXml(displayText)}</w:t></w:r>`
        : '';

      const innerPContent =
        cellLinkUrl && runXml
          ? `<w:hyperlink r:id="${registerHyperlinkRel(cellLinkUrl)}">${runXml}</w:hyperlink>`
          : runXml;

      const pXml = `<w:p><w:pPr><w:jc w:val="${jcVal}"/><w:spacing w:before="20" w:after="20"/></w:pPr>${innerPContent}</w:p>`;
      tcXmlList.push(`<w:tc><w:tcPr>${tcPrParts.join('')}</w:tcPr>${pXml}</w:tc>`);
    }

    trXmlList.push(
      `<w:tr><w:trPr><w:trHeight w:val="${rowTwips}" w:hRule="atLeast"/></w:trPr>${tcXmlList.join('')}</w:tr>`
    );
  }

  const titleText = sheet.name || workbookData.name || '';
  const titleParaXml = titleText
    ? `<w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/><w:b/><w:color w:val="1B1C1F"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>${escapeOpenXml(titleText)}</w:t></w:r></w:p>`
    : '';

  const tblXml = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${totalTableTwips}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr>${tblGridXml}${trXmlList.join('')}</w:tbl>`;

  const sectPrXml = `<w:sectPr><w:pgSz w:w="${pageWTwips}" w:h="${pageHTwips}"${isLandscape ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${marginTwips}" w:right="${marginTwips}" w:bottom="${marginTwips}" w:left="${marginTwips}" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>${titleParaXml}${tblXml}<w:p/>${sectPrXml}</w:body>
</w:document>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>
        <w:sz w:val="20"/>
        <w:szCs w:val="20"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="table" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
  </w:style>
</w:styles>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
${hyperlinkRels
  .map(
    (h) =>
      `  <Relationship Id="${h.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeOpenXml(h.url)}" TargetMode="External"/>`
  )
  .join('\n')}
</Relationships>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  return packDocxStoreZip([
    { name: '[Content_Types].xml', content: contentTypesXml },
    { name: '_rels/.rels', content: rootRelsXml },
    { name: 'word/document.xml', content: documentXml },
    { name: 'word/styles.xml', content: stylesXml },
    { name: 'word/_rels/document.xml.rels', content: docRelsXml },
  ]);
}

// ============================================================================
// Smart Mock Dataset Generator for Instant Template Preview
// ============================================================================

const MOCK_DEPTS = ['华东事业部', '华南研发部', '华北运营部', '西南交付部', '供应链中心'];
const MOCK_CATEGORIES = ['核心软件', '智能硬件', '数据服务', '云端订阅', '运维支持'];
const MOCK_NAMES = ['企业级分析平台', '分布式数据网关', '智能财务套件', '供应链协同终端', '云原生监控引擎'];
const MOCK_REGIONS = ['上海', '深圳', '北京', '杭州', '成都'];
const MOCK_CUSTOMERS = ['远航科技集团', '星辰制造股份', '华信数科有限', '启明能源实业', '博瑞精密工业'];
const MOCK_USERS = ['张明远', '李思涵', '王嘉诚', '赵清雅', '陈浩然'];
const MOCK_STATUSES = ['已审核', '执行中', '已完成', '待复核', '已归档'];

function synthesizeTypedSampleValue(fieldPath: string, rowIdx: number): unknown {
  const leaf = (fieldPath.split('.').pop() || fieldPath).trim();
  const lower = leaf.toLowerCase();

  if (leaf === '_index') {
    return rowIdx + 1;
  }

  // 1. Ratios / Rates / Percentages -> decimals (0 < x < 1)
  if (
    /(rate|ratio|percent|pct|margin|yoy|mom|discount|growth|share|completion|率|占比|比例|折扣)/.test(
      lower
    )
  ) {
    const samples = [0.125, 0.184, 0.256, 0.318, 0.425];
    return samples[rowIdx % samples.length];
  }

  // 2. Dates & Timestamps -> ISO 8601 dates
  if (/(date|time|day|createdat|updatedat|birthday|deadline|period|日期|时间)/.test(lower)) {
    const dayStr = String(((rowIdx * 3) % 27) + 1).padStart(2, '0');
    const monthStr = String((rowIdx % 6) + 1).padStart(2, '0');
    if (/(time|createdat|updatedat|时间)/.test(lower) && !lower.endsWith('date')) {
      const hourStr = String(9 + (rowIdx % 9)).padStart(2, '0');
      return `2026-${monthStr}-${dayStr}T${hourStr}:30:00`;
    }
    return `2026-${monthStr}-${dayStr}`;
  }

  // 3. Monetary amounts / Prices / Totals / Quantities -> realistic numbers
  if (
    /(amount|price|total|sum|cost|profit|revenue|salary|fee|money|balance|budget|tax|金额|单价|合计|总额|成本|利润|收入|税额)/.test(
      lower
    )
  ) {
    return Math.round((1280 + rowIdx * 965.5) * 100) / 100;
  }
  if (/(qty|quantity|count|num|stock|age|score|rank|数量|库存|销量|人数|得分)/.test(lower)) {
    return 15 + rowIdx * 12;
  }

  // 4. Identifiers / Codes / SKUs
  if (/(^id$|code|no$|sn$|sku|orderno|编号|单号|编码|工号)/.test(lower)) {
    return `NO-2026${String(rowIdx + 1).padStart(3, '0')}`;
  }

  // 5. Business string categories (dept, category, region, customer, user, status, name)
  if (/(dept|department|org|team|部门|事业部|科室)/.test(lower)) {
    return MOCK_DEPTS[rowIdx % MOCK_DEPTS.length];
  }
  if (/(category|type|kind|group|brand|品类|类别|分类|品牌)/.test(lower)) {
    return MOCK_CATEGORIES[rowIdx % MOCK_CATEGORIES.length];
  }
  if (/(region|city|province|area|address|地区|城市|省份|区域)/.test(lower)) {
    return MOCK_REGIONS[rowIdx % MOCK_REGIONS.length];
  }
  if (/(customer|client|supplier|vendor|company|客户|供应商|单位|企业)/.test(lower)) {
    return MOCK_CUSTOMERS[rowIdx % MOCK_CUSTOMERS.length];
  }
  if (/(user|owner|author|manager|emp|staff|salesman|负责人|姓名|员工|经办人|制单人)/.test(lower)) {
    return MOCK_USERS[rowIdx % MOCK_USERS.length];
  }
  if (/(status|state|stage|状态|阶段)/.test(lower)) {
    return MOCK_STATUSES[rowIdx % MOCK_STATUSES.length];
  }

  return MOCK_NAMES[rowIdx % MOCK_NAMES.length];
}

function assignNestedPath(target: Record<string, unknown>, dotPath: string, value: unknown): void {
  const parts = dotPath.split('.').filter(Boolean);
  if (parts.length === 0) return;
  let cur: Record<string, unknown> = target;
  for (let i = 0; i < parts.length - 1; i++) {
    const key = parts[i];
    if (!cur[key] || typeof cur[key] !== 'object' || Array.isArray(cur[key])) {
      cur[key] = {};
    }
    cur = cur[key] as Record<string, unknown>;
  }
  cur[parts[parts.length - 1]] = value;
}

/**
 * Scans `${ds.field}`, `${#ds.field}`, `#{ds.field}`, and `#{#ds.field}` placeholders across
 * all worksheets in `workbookData` and synthesizes realistic typed mock datasets for instant preview.
 */
export function generateMockDatasetForTemplate(
  workbookData: IWorkbookData,
  rowCount = 5
): Record<string, unknown> {
  const count = Math.max(1, Math.floor(rowCount || 5));
  const placeholderRegex = /(?:\$|#)\{([#$]?[\p{L}\p{N}_.\[\]-]+)\}/gu;

  const dsFieldsMap = new Map<string, Set<string>>();
  const dsHasExpandable = new Map<string, boolean>();
  const dsHasNonStatic = new Map<string, boolean>();
  const topScalars = new Set<string>();
  const paramFields = new Set<string>();

  for (const sid of workbookData.sheetOrder ?? Object.keys(workbookData.sheets ?? {})) {
    const sheet = workbookData.sheets?.[sid];
    if (!sheet?.cellData) continue;

    for (const rowObj of Object.values(sheet.cellData)) {
      if (!rowObj) continue;
      for (const cell of Object.values(rowObj as Record<string, Nullable<ICellData>>)) {
        if (!cell) continue;
        const meta = getCellYudaoMeta(cell);
        const textsToScan: string[] = [];
        if (typeof cell.v === 'string') textsToScan.push(cell.v);
        if (typeof cell.f === 'string') textsToScan.push(cell.f);

        for (const text of textsToScan) {
          placeholderRegex.lastIndex = 0;
          let m: RegExpExecArray | null;
          while ((m = placeholderRegex.exec(text)) !== null) {
            const rawToken = m[1].trim();
            if (!rawToken) continue;

            if (rawToken.startsWith('$param.') || rawToken.startsWith('param.')) {
              const pName = rawToken.replace(/^\$?param\./, '');
              if (pName) paramFields.add(pName);
              continue;
            }

            const isExplicitList = rawToken.startsWith('#') || rawToken.includes('[]');
            const clean = rawToken.replace(/^#/, '').replace(/\[\]/g, '');
            const dotIdx = clean.indexOf('.');
            if (dotIdx <= 0) {
              topScalars.add(clean);
              continue;
            }

            const dsCode = clean.slice(0, dotIdx);
            const fieldPath = clean.slice(dotIdx + 1);
            if (!fieldPath) continue;

            if (!dsFieldsMap.has(dsCode)) {
              dsFieldsMap.set(dsCode, new Set());
            }
            dsFieldsMap.get(dsCode)!.add(fieldPath);

            if (isExplicitList || meta?.expand === 'v' || meta?.expand === 'h') {
              dsHasExpandable.set(dsCode, true);
            }
            if (meta?.expand !== 'none') {
              dsHasNonStatic.set(dsCode, true);
            }
          }
        }
      }
    }
  }

  const out: Record<string, unknown> = {};

  for (const scalarKey of topScalars) {
    out[scalarKey] = synthesizeTypedSampleValue(scalarKey, 0);
  }

  if (paramFields.size > 0) {
    const pObj: Record<string, unknown> = {};
    for (const pKey of paramFields) {
      pObj[pKey] = synthesizeTypedSampleValue(pKey, 0);
    }
    out.param = pObj;
    out.$param = { ...pObj };
  }

  for (const [dsCode, fieldsSet] of dsFieldsMap.entries()) {
    const shouldBeArray = Boolean(dsHasExpandable.get(dsCode) || dsHasNonStatic.get(dsCode));
    if (shouldBeArray) {
      const rows: Array<Record<string, unknown>> = [];
      for (let i = 0; i < count; i++) {
        const rowObj: Record<string, unknown> = {};
        for (const fieldPath of fieldsSet) {
          assignNestedPath(rowObj, fieldPath, synthesizeTypedSampleValue(fieldPath, i));
        }
        rows.push(rowObj);
      }
      out[dsCode] = rows;
    } else {
      const scalarObj: Record<string, unknown> = {};
      for (const fieldPath of fieldsSet) {
        assignNestedPath(scalarObj, fieldPath, synthesizeTypedSampleValue(fieldPath, 0));
      }
      out[dsCode] = scalarObj;
    }
  }

  return out;
}
