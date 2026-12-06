import { getBaseFormulaTableName } from '@univerjs/core';
import type {
  BaseCellValue,
  BaseRollupFunction,
  IBaseAttachment,
  IBaseField,
  IBaseFieldConfig,
  IBaseFormulaExternalReference,
  IBaseHyperlinkValue,
  IBasePerson,
  IBaseRecord,
  IBaseTable,
  IBaseUnitData,
} from '../types/base-data';

export interface IResolvedLinkedRecordItem {
  id: string;
  title: string;
  record: IBaseRecord;
}

export type ExternalBaseUnitResolver = (unitId: string) => IBaseUnitData | undefined;

let externalUnitResolver: ExternalBaseUnitResolver | undefined;

export function setExternalBaseUnitResolver(resolver: ExternalBaseUnitResolver | undefined): void {
  externalUnitResolver = resolver;
}

export function getRecordCells(record: IBaseRecord): Record<string, BaseCellValue> {
  if (record.cells) return record.cells;
  if (record.values) {
    record.cells = record.values;
    return record.cells;
  }
  record.cells = {};
  return record.cells;
}

export function getLinkTargetTableId(field: IBaseField): string | undefined {
  const target = field.config?.targetTableId ?? field.config?.linkedTableId;
  return typeof target === 'string' && target.trim() ? target.trim() : undefined;
}

export function isRelationalLinkField(field: IBaseField): boolean {
  if (field.type === 'recordLink') return true;
  if (field.type === 'link' && Boolean(getLinkTargetTableId(field))) return true;
  return false;
}

export function isAllowMultipleLink(field: IBaseField): boolean {
  if (field.config?.multiple !== undefined) {
    return Boolean(field.config.multiple);
  }
  if (field.config?.allowMultiple !== undefined) {
    return Boolean(field.config.allowMultiple);
  }
  return true;
}

export function extractHyperlinkValue(
  raw: BaseCellValue
): { text: string; url: string } | null {
  if (!raw) return null;
  if (typeof raw === 'object' && !Array.isArray(raw) && 'url' in raw) {
    const h = raw as IBaseHyperlinkValue;
    const url = typeof h.url === 'string' ? h.url.trim() : '';
    const text = typeof h.text === 'string' && h.text.trim() ? h.text.trim() : url;
    if (!url && !text) return null;
    return { text: text || url, url: url || text };
  }
  if (typeof raw === 'string' && raw.trim()) {
    const trimmed = raw.trim();
    return { text: trimmed, url: trimmed };
  }
  return null;
}

export function parseBaseDateToUtcMs(val: unknown): number | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return null;
    // Excel 1900 serial date range (1 .. ~2,958,465 for year 9999)
    if (val >= 1 && val < 3_000_000) {
      return Math.round((val - 25569) * 86400000);
    }
    return val;
  }
  if (typeof val === 'string') {
    const trimmed = val.trim();
    if (!trimmed) return null;
    // Numeric string representation of epoch ms or Excel serial
    if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
      const asNum = Number(trimmed);
      if (Number.isFinite(asNum)) {
        return parseBaseDateToUtcMs(asNum);
      }
    }
    // Explicit YYYY-MM-DD or YYYY/MM/DD without timezone suffix -> deterministic UTC
    const m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/.exec(
      trimmed
    );
    if (m) {
      const year = Number(m[1]);
      const month = Number(m[2]) - 1;
      const day = Number(m[3]);
      const hour = m[4] ? Number(m[4]) : 0;
      const minute = m[5] ? Number(m[5]) : 0;
      const second = m[6] ? Number(m[6]) : 0;
      return Date.UTC(year, month, day, hour, minute, second);
    }
    const parsed = Date.parse(trimmed);
    return Number.isNaN(parsed) ? null : parsed;
  }
  return null;
}

export function toBaseIsoDate(val: unknown): string {
  const ms = parseBaseDateToUtcMs(val);
  if (ms === null) return '';
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return '';
  return d.toISOString().slice(0, 10);
}

export function formatBaseDateValue(val: unknown, config?: IBaseFieldConfig): string {
  if (val === null || val === undefined || val === '') return '';
  const pattern = config?.pattern ?? config?.dateFormat;
  if (typeof val === 'string' && !pattern && !config?.includeTime) {
    return val;
  }
  const ms = parseBaseDateToUtcMs(val);
  if (ms === null) return String(val);
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return String(val);

  const yyyy = String(d.getUTCFullYear()).padStart(4, '0');
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const useSlash = Boolean(pattern && pattern.includes('/'));
  const datePart = useSlash ? `${yyyy}/${mm}/${dd}` : `${yyyy}-${mm}-${dd}`;

  const wantsTime =
    Boolean(config?.includeTime) || Boolean(pattern && /h|H|m.*s|HH:mm/i.test(pattern));
  if (!wantsTime) {
    return datePart;
  }

  const rawHours = d.getUTCHours();
  const mins = String(d.getUTCMinutes()).padStart(2, '0');
  if (config?.hourCycle === 'h12') {
    const suffix = rawHours >= 12 ? 'PM' : 'AM';
    const h12 = rawHours % 12 || 12;
    return `${datePart} ${h12}:${mins} ${suffix}`;
  }
  return `${datePart} ${String(rawHours).padStart(2, '0')}:${mins}`;
}

export function resolveTableFormulaName(table: IBaseTable, unitData?: IBaseUnitData): string {
  if (table.formulaName && table.formulaName.trim()) {
    return table.formulaName.trim();
  }
  if (unitData) {
    return getBaseFormulaTableName(
      { id: table.id, name: table.name, formulaName: table.formulaName },
      {
        tables: Object.fromEntries(
          Object.entries(unitData.tables).map(([tid, t]) => [
            tid,
            { id: t.id, name: t.name, formulaName: t.formulaName },
          ])
        ),
      }
    );
  }
  return (table.name || table.id).replace(/[^A-Za-z0-9_\u4e00-\u9fa5]/g, '_') || 'Table';
}

export function normalizeLinkIds(raw: BaseCellValue): string[] {
  if (!raw) return [];
  if (Array.isArray(raw)) {
    const out: string[] = [];
    for (const item of raw) {
      if (typeof item === 'string' && item.trim()) {
        out.push(item.trim());
      } else if (item && typeof item === 'object' && 'id' in item && typeof item.id === 'string') {
        out.push(item.id);
      }
    }
    return Array.from(new Set(out));
  }
  if (typeof raw === 'string') {
    return raw
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);
  }
  return [];
}

export function toNumericValue(val: unknown): number | null {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : null;
  }
  if (typeof val === 'boolean') {
    return val ? 1 : 0;
  }
  if (typeof val === 'string') {
    const cleaned = val.replace(/[¥$€,\s%]/g, '').trim();
    if (!cleaned) return null;
    const parsed = Number(cleaned);
    return Number.isFinite(parsed) ? parsed : null;
  }
  if (Array.isArray(val)) {
    if (val.length === 0) return null;
    if (val.length === 1) return toNumericValue(val[0]);
    let sum = 0;
    let hasNum = false;
    for (const item of val) {
      const n = toNumericValue(item);
      if (n !== null) {
        sum += n;
        hasNum = true;
      }
    }
    return hasNum ? sum : null;
  }
  return null;
}

export function roundToPrecision(num: number, precision?: number): number {
  if (!Number.isFinite(num)) return 0;
  if (precision === undefined || precision < 0) {
    return Math.round(num * 10000) / 10000;
  }
  const factor = 10 ** precision;
  return Math.round(num * factor) / factor;
}

export function isCellValueEmpty(val: BaseCellValue): boolean {
  if (val === null || val === undefined || val === '') return true;
  if (Array.isArray(val)) return val.length === 0;
  if (typeof val === 'boolean') return false;
  if (typeof val === 'object' && 'url' in val) {
    const h = val as IBaseHyperlinkValue;
    return !h.url && !h.text;
  }
  return false;
}

export function resolveLinkedRecordItems(
  unitData: IBaseUnitData,
  record: IBaseRecord,
  linkField: IBaseField,
  visited: Set<string> = new Set()
): IResolvedLinkedRecordItem[] {
  const targetTableId = getLinkTargetTableId(linkField);
  if (!targetTableId) return [];
  const targetTable = unitData.tables[targetTableId];
  if (!targetTable) return [];

  const cells = getRecordCells(record);
  const ids = normalizeLinkIds(cells[linkField.id]);
  const displayFieldId = linkField.config?.displayFieldId;
  const displayField =
    (displayFieldId ? targetTable.fields[displayFieldId] : undefined) ??
    targetTable.fields[targetTable.primaryFieldId] ??
    Object.values(targetTable.fields)[0];

  const items: IResolvedLinkedRecordItem[] = [];
  for (const recId of ids) {
    const targetRec = targetTable.records[recId];
    if (!targetRec) continue;
    let title = recId;
    if (displayField) {
      const pVal = resolveBaseCellValue(unitData, targetTableId, targetRec, displayField, visited);
      title = formatBaseCellValue(unitData, targetTableId, displayField, pVal) || recId;
    }
    items.push({ id: recId, title, record: targetRec });
  }
  return items;
}

export function resolveBaseCellValue(
  unitData: IBaseUnitData,
  tableId: string,
  record: IBaseRecord,
  field: IBaseField,
  visited: Set<string> = new Set()
): BaseCellValue {
  const cells = getRecordCells(record);
  const table = unitData.tables[tableId];
  if (!table) return cells[field.id];

  const visitKey = `${tableId}:${record.id}:${field.id}`;
  if (visited.has(visitKey)) {
    return null;
  }

  switch (field.type) {
    case 'autoNumber':
    case 'numbering': {
      if (typeof record.autoNumber === 'number') return record.autoNumber;
      const idx = table.recordOrder.indexOf(record.id);
      return idx >= 0 ? idx + 1 : 1;
    }
    case 'recordId':
      return record.id;
    case 'createdTime':
      return (
        record.createdTime ||
        (typeof record.createdAt === 'number'
          ? new Date(record.createdAt).toISOString().replace('T', ' ').slice(0, 19)
          : '')
      );
    case 'createdAt': {
      if (typeof record.createdAt === 'number') return record.createdAt;
      const parsed = parseBaseDateToUtcMs(record.createdTime);
      return parsed ?? record.createdTime;
    }
    case 'lastModifiedTime':
      return (
        record.lastModifiedTime ||
        (typeof record.updatedAt === 'number'
          ? new Date(record.updatedAt).toISOString().replace('T', ' ').slice(0, 19)
          : '')
      );
    case 'updatedAt': {
      if (typeof record.updatedAt === 'number') return record.updatedAt;
      const parsed = parseBaseDateToUtcMs(record.lastModifiedTime);
      return parsed ?? record.lastModifiedTime;
    }
    case 'createdBy':
      return record.createdBy ?? '系统管理员';
    case 'lastModifiedBy':
      return record.lastModifiedBy ?? record.updatedBy ?? record.createdBy ?? '系统管理员';
    case 'updatedBy':
      return record.updatedBy ?? record.lastModifiedBy ?? record.createdBy ?? null;
    case 'checkbox':
      return Boolean(cells[field.id]);
    case 'recordLink': {
      const raw = cells[field.id];
      if (isAllowMultipleLink(field)) {
        return normalizeLinkIds(raw);
      }
      const ids = normalizeLinkIds(raw);
      return ids[0] ?? null;
    }
    case 'link': {
      if (isRelationalLinkField(field)) {
        return normalizeLinkIds(cells[field.id]);
      }
      return cells[field.id];
    }
    case 'count': {
      const linkFieldId = field.config?.linkFieldId;
      if (!linkFieldId) return 0;
      const linkField = table.fields[linkFieldId];
      if (!linkField) return 0;
      const nextVisited = new Set(visited);
      nextVisited.add(visitKey);
      return resolveLinkedRecordItems(unitData, record, linkField, nextVisited).length;
    }
    case 'lookup': {
      const linkFieldId = field.config?.linkFieldId;
      const lookupFieldId = field.config?.lookupFieldId;
      if (!linkFieldId || !lookupFieldId) return [];
      const linkField = table.fields[linkFieldId];
      const targetTableId = linkField ? getLinkTargetTableId(linkField) : undefined;
      if (!linkField || !targetTableId) return [];
      const targetTable = unitData.tables[targetTableId];
      if (!targetTable) return [];
      const targetField = targetTable.fields[lookupFieldId];
      if (!targetField) return [];

      const nextVisited = new Set(visited);
      nextVisited.add(visitKey);
      const linkedItems = resolveLinkedRecordItems(unitData, record, linkField, nextVisited);
      const collected: string[] = [];
      for (const item of linkedItems) {
        const rawTargetVal = resolveBaseCellValue(
          unitData,
          targetTableId,
          item.record,
          targetField,
          nextVisited
        );
        if (isCellValueEmpty(rawTargetVal)) continue;
        if (Array.isArray(rawTargetVal)) {
          for (const sub of rawTargetVal) {
            if (typeof sub === 'string') {
              collected.push(sub);
            } else if (sub && typeof sub === 'object' && 'name' in sub) {
              collected.push(String(sub.name));
            }
          }
        } else {
          collected.push(formatBaseCellValue(unitData, targetTableId, targetField, rawTargetVal));
        }
      }
      return collected;
    }
    case 'rollup': {
      const linkFieldId = field.config?.linkFieldId;
      const lookupFieldId = field.config?.lookupFieldId;
      const fn: BaseRollupFunction = field.config?.rollupFunction ?? 'sum';
      if (!linkFieldId) return fn === 'values' ? '' : 0;
      const linkField = table.fields[linkFieldId];
      const targetTableId = linkField ? getLinkTargetTableId(linkField) : undefined;
      if (!linkField || !targetTableId) return fn === 'values' ? '' : 0;
      const targetTable = unitData.tables[targetTableId];
      if (!targetTable) return fn === 'values' ? '' : 0;

      const nextVisited = new Set(visited);
      nextVisited.add(visitKey);
      const linkedItems = resolveLinkedRecordItems(unitData, record, linkField, nextVisited);
      if (fn === 'count') {
        return linkedItems.length;
      }

      const targetField = lookupFieldId ? targetTable.fields[lookupFieldId] : undefined;
      if (!targetField) {
        return fn === 'values' ? linkedItems.map((i) => i.title).join(', ') : linkedItems.length;
      }

      const rawVals: BaseCellValue[] = linkedItems.map((item) =>
        resolveBaseCellValue(unitData, targetTableId, item.record, targetField, nextVisited)
      );
      const nonEmptyVals = rawVals.filter((v) => !isCellValueEmpty(v));

      if (fn === 'countValues') {
        return nonEmptyVals.length;
      }
      if (fn === 'values') {
        const formatted = nonEmptyVals
          .map((v) => formatBaseCellValue(unitData, targetTableId, targetField, v))
          .filter(Boolean);
        return Array.from(new Set(formatted)).join(', ');
      }

      const nums = nonEmptyVals
        .map((v) => toNumericValue(v))
        .filter((n): n is number => n !== null);

      if (nums.length === 0) {
        if ((fn === 'min' || fn === 'max') && nonEmptyVals.length > 0) {
          const strs = nonEmptyVals
            .map((v) => formatBaseCellValue(unitData, targetTableId, targetField, v))
            .sort();
          return fn === 'min' ? strs[0] : strs[strs.length - 1];
        }
        return 0;
      }

      const precision = field.config?.decimalPlaces ?? field.config?.precision;
      switch (fn) {
        case 'sum':
          return roundToPrecision(
            nums.reduce((acc, n) => acc + n, 0),
            precision
          );
        case 'avg':
          return roundToPrecision(
            nums.reduce((acc, n) => acc + n, 0) / nums.length,
            precision ?? 2
          );
        case 'min':
          return roundToPrecision(Math.min(...nums), precision);
        case 'max':
          return roundToPrecision(Math.max(...nums), precision);
        default:
          return 0;
      }
    }
    case 'formula': {
      const expr = field.config?.formula?.trim();
      if (!expr) return '';
      const nextVisited = new Set(visited);
      nextVisited.add(visitKey);
      const extRefs =
        field.config?.externalReferences ??
        unitData.externalReferences?.[field.id] ??
        unitData.externalReferences?.['*'];
      const rawResult = evaluateBaseFormula(
        expr,
        record,
        table,
        unitData,
        nextVisited,
        undefined,
        extRefs
      );
      const precision = field.config?.decimalPlaces ?? field.config?.precision;
      if (typeof rawResult === 'number') {
        return roundToPrecision(rawResult, precision);
      }
      if (typeof rawResult === 'boolean' || typeof rawResult === 'string') {
        return rawResult;
      }
      if (rawResult === null || rawResult === undefined) {
        return '';
      }
      return String(rawResult);
    }
    default:
      return cells[field.id];
  }
}

export function formatDurationSeconds(secondsOrStr: BaseCellValue, format: string = 'h:mm'): string {
  if (typeof secondsOrStr === 'string') {
    if (secondsOrStr.includes(':')) return secondsOrStr;
    const n = Number(secondsOrStr);
    if (!Number.isFinite(n)) return secondsOrStr;
    secondsOrStr = n;
  }
  if (typeof secondsOrStr !== 'number' || !Number.isFinite(secondsOrStr)) return '';
  const totalSec = Math.max(0, Math.round(secondsOrStr));
  const hours = Math.floor(totalSec / 3600);
  const minutes = Math.floor((totalSec % 3600) / 60);
  const secs = totalSec % 60;
  if (format === 'h:mm:ss') {
    return `${hours}:${String(minutes).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
  }
  if (format === 'd:h:mm') {
    const days = Math.floor(hours / 24);
    const remHours = hours % 24;
    return `${days}d ${remHours}:${String(minutes).padStart(2, '0')}`;
  }
  return `${hours}:${String(minutes).padStart(2, '0')}`;
}

export function formatBaseCellValue(
  unitData: IBaseUnitData,
  tableId: string,
  field: IBaseField,
  value: BaseCellValue
): string {
  if (value === null || value === undefined || value === '') return '';
  const table = unitData.tables[tableId];

  switch (field.type) {
    case 'currency': {
      const num = toNumericValue(value);
      if (num === null) return String(value);
      const sym = field.config?.currencySymbol ?? '¥';
      const prec = field.config?.decimalPlaces ?? field.config?.precision ?? 2;
      return `${sym}${num.toLocaleString('en-US', {
        minimumFractionDigits: prec,
        maximumFractionDigits: prec,
      })}`;
    }
    case 'percent':
    case 'progress': {
      const num = toNumericValue(value);
      if (num === null) return String(value);
      const prec = field.config?.decimalPlaces ?? field.config?.precision ?? 0;
      return `${num.toFixed(prec)}%`;
    }
    case 'number':
    case 'rollup': {
      if (typeof value === 'number') {
        const prec = field.config?.decimalPlaces ?? field.config?.precision;
        return prec !== undefined ? value.toFixed(prec) : String(roundToPrecision(value));
      }
      return Array.isArray(value) ? value.join(', ') : String(value);
    }
    case 'date':
    case 'createdAt':
    case 'updatedAt': {
      const includeTime =
        field.type === 'createdAt' || field.type === 'updatedAt'
          ? (field.config?.includeTime ?? true)
          : field.config?.includeTime;
      return formatBaseDateValue(value, {
        ...field.config,
        ...(includeTime !== undefined ? { includeTime } : {}),
      });
    }
    case 'checkbox':
      return value ? 'true' : 'false';
    case 'duration':
      return formatDurationSeconds(value, field.config?.durationFormat);
    case 'singleSelect': {
      const strVal = String(value);
      const opt = field.config?.options?.find((o) => o.id === strVal || o.name === strVal);
      return opt ? opt.name : strVal;
    }
    case 'multiSelect': {
      const arr = Array.isArray(value)
        ? value.map(String)
        : String(value)
            .split(',')
            .map((s) => s.trim())
            .filter(Boolean);
      return arr
        .map((v) => field.config?.options?.find((o) => o.id === v || o.name === v)?.name ?? v)
        .join(', ');
    }
    case 'person':
    case 'group': {
      if (Array.isArray(value)) {
        return (value as Array<IBasePerson | string>)
          .map((p) => (typeof p === 'string' ? p : p.name))
          .filter(Boolean)
          .join(', ');
      }
      if (value && typeof value === 'object' && 'name' in value) {
        return String((value as { name: unknown }).name);
      }
      return String(value);
    }
    case 'attachment': {
      if (Array.isArray(value)) {
        return (value as Array<IBaseAttachment | string>)
          .map((a) => (typeof a === 'string' ? a : a.name))
          .filter(Boolean)
          .join(', ');
      }
      return String(value);
    }
    case 'recordLink':
    case 'link': {
      if (!isRelationalLinkField(field)) {
        const linkObj = extractHyperlinkValue(value);
        return linkObj ? linkObj.text || linkObj.url : String(value);
      }
      const ids = normalizeLinkIds(value);
      const targetTableId = getLinkTargetTableId(field);
      const targetTable = targetTableId ? unitData.tables[targetTableId] : undefined;
      if (!targetTable) return ids.join(', ');
      const displayFieldId = field.config?.displayFieldId;
      const displayField =
        (displayFieldId ? targetTable.fields[displayFieldId] : undefined) ??
        targetTable.fields[targetTable.primaryFieldId] ??
        Object.values(targetTable.fields)[0];
      return ids
        .map((id) => {
          const rec = targetTable.records[id];
          if (!rec || !displayField) return id;
          const v = getRecordCells(rec)[displayField.id];
          return v !== undefined && v !== null && v !== '' ? String(v) : id;
        })
        .join(', ');
    }
    case 'lookup': {
      if (Array.isArray(value)) {
        return value.map(String).join(', ');
      }
      return String(value);
    }
    case 'button':
      return field.config?.buttonLabel || String(value || '执行操作');
    default: {
      if (value && typeof value === 'object' && !Array.isArray(value)) {
        if ('url' in value) {
          const h = value as IBaseHyperlinkValue;
          return h.text || h.url || '';
        }
        if ('name' in value) {
          return String((value as { name: unknown }).name);
        }
      }
      if (Array.isArray(value)) {
        return value
          .map((item) =>
            item && typeof item === 'object' && 'name' in item ? String(item.name) : String(item)
          )
          .join(', ');
      }
      void table;
      return String(value);
    }
  }
}

// ============================================================================
// Pure-TS Formula Tokenizer, Parser & Evaluator (with Structured References)
// ============================================================================

type FormulaTokenType =
  | 'NUMBER'
  | 'STRING'
  | 'FIELD'
  | 'STRUCT_REF'
  | 'IDENT'
  | 'OP'
  | 'LPAREN'
  | 'RPAREN'
  | 'COMMA'
  | 'EOF';

interface IFormulaToken {
  type: FormulaTokenType;
  value: string;
  qualifier?: string;
  tableName?: string;
  scope?: 'row' | 'column';
  fieldName?: string;
}

function unescapeStructuredRefPart(raw: string): string {
  let out = '';
  for (let i = 0; i < raw.length; i++) {
    if (raw[i] === "'" && i + 1 < raw.length && ['[', ']', "'", '#', '@'].includes(raw[i + 1])) {
      out += raw[i + 1];
      i++;
    } else {
      out += raw[i];
    }
  }
  return out.trim();
}

function readBalancedBracket(
  str: string,
  startIdx: number
): { content: string; nextIndex: number } | null {
  if (str[startIdx] !== '[') return null;
  let i = startIdx + 1;
  let depth = 1;
  let buf = '';
  const len = str.length;

  while (i < len && depth > 0) {
    const c = str[i];
    if (c === "'" && i + 1 < len && ['[', ']', "'", '#', '@'].includes(str[i + 1])) {
      buf += c + str[i + 1];
      i += 2;
      continue;
    }
    if (c === '[') {
      depth++;
      buf += c;
      i++;
      continue;
    }
    if (c === ']') {
      depth--;
      if (depth === 0) {
        return { content: buf, nextIndex: i + 1 };
      }
      buf += c;
      i++;
      continue;
    }
    buf += c;
    i++;
  }
  return null;
}

function parseStructuredBracketContent(
  content: string
): { scope: 'row' | 'column'; fieldName: string } | null {
  const trimmed = content.trim();
  if (!trimmed) return null;

  // Case 1: [[#This Row],[Field]] or [[#Data],[Field]] or [[#All],[Field]]
  if (trimmed.startsWith('[')) {
    const firstPart = readBalancedBracket(trimmed, 0);
    if (!firstPart) return null;
    let restIdx = firstPart.nextIndex;
    while (restIdx < trimmed.length && /[\s,]/.test(trimmed[restIdx])) {
      restIdx++;
    }
    if (restIdx < trimmed.length && trimmed[restIdx] === '[') {
      const secondPart = readBalancedBracket(trimmed, restIdx);
      if (secondPart) {
        const specLower = unescapeStructuredRefPart(firstPart.content).toLowerCase();
        const colName = unescapeStructuredRefPart(secondPart.content);
        if (specLower === '#this row' || specLower === '@') {
          return { scope: 'row', fieldName: colName };
        }
        return { scope: 'column', fieldName: colName };
      }
    }
    return { scope: 'column', fieldName: unescapeStructuredRefPart(firstPart.content) };
  }

  // Case 2: [@[Field]] or [@Field]
  if (trimmed.startsWith('@')) {
    const afterAt = trimmed.slice(1).trim();
    if (afterAt.startsWith('[')) {
      const inner = readBalancedBracket(afterAt, 0);
      if (inner) {
        return { scope: 'row', fieldName: unescapeStructuredRefPart(inner.content) };
      }
    }
    return { scope: 'row', fieldName: unescapeStructuredRefPart(afterAt) };
  }

  // Case 3: [Field] -> full column reference
  return { scope: 'column', fieldName: unescapeStructuredRefPart(trimmed) };
}

function tokenizeFormula(input: string): IFormulaToken[] {
  const tokens: IFormulaToken[] = [];
  let i = 0;
  const len = input.length;

  while (i < len) {
    const ch = input[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }

    // Field reference: {字段名}
    if (ch === '{') {
      i++;
      let name = '';
      while (i < len && input[i] !== '}') {
        if (input[i] === '\\' && i + 1 < len) {
          i++;
        }
        name += input[i];
        i++;
      }
      if (i < len && input[i] === '}') i++;
      tokens.push({ type: 'FIELD', value: name.trim() });
      continue;
    }

    // Bracketed expression: either [Qualifier]!Table[Field] or implicit [@[Field]] / [[#This Row],[Field]] / [Field]
    if (ch === '[') {
      const firstBracket = readBalancedBracket(input, i);
      if (firstBracket) {
        if (firstBracket.nextIndex < len && input[firstBracket.nextIndex] === '!') {
          const qualifier = unescapeStructuredRefPart(firstBracket.content);
          let cursor = firstBracket.nextIndex + 1;
          let tableName = '';
          if (cursor < len && input[cursor] === "'") {
            cursor++;
            while (cursor < len) {
              if (input[cursor] === "'" && cursor + 1 < len && input[cursor + 1] === "'") {
                tableName += "'";
                cursor += 2;
                continue;
              }
              if (input[cursor] === "'") {
                cursor++;
                break;
              }
              tableName += input[cursor++];
            }
          } else {
            while (cursor < len && /[A-Za-z0-9_.\u4e00-\u9fa5]/.test(input[cursor])) {
              tableName += input[cursor++];
            }
          }
          if (cursor < len && input[cursor] === '[') {
            const specBracket = readBalancedBracket(input, cursor);
            if (specBracket) {
              const parsedSpec = parseStructuredBracketContent(specBracket.content);
              if (parsedSpec) {
                tokens.push({
                  type: 'STRUCT_REF',
                  value: input.slice(i, specBracket.nextIndex),
                  qualifier,
                  tableName: tableName.trim(),
                  scope: parsedSpec.scope,
                  fieldName: parsedSpec.fieldName,
                });
                i = specBracket.nextIndex;
                continue;
              }
            }
          }
        } else {
          const parsedImplicit = parseStructuredBracketContent(firstBracket.content);
          if (parsedImplicit) {
            tokens.push({
              type: 'STRUCT_REF',
              value: input.slice(i, firstBracket.nextIndex),
              tableName: '',
              scope: parsedImplicit.scope,
              fieldName: parsedImplicit.fieldName,
            });
            i = firstBracket.nextIndex;
            continue;
          }
        }
      }
    }

    // Quoted string literal: "..." or '...'
    if (ch === '"' || ch === "'") {
      const quote = ch;
      i++;
      let str = '';
      while (i < len && input[i] !== quote) {
        if (input[i] === '\\' && i + 1 < len) {
          i++;
          const esc = input[i];
          str += esc === 'n' ? '\n' : esc === 't' ? '\t' : esc;
        } else if (quote === "'" && input[i] === "'" && i + 1 < len && input[i + 1] === "'") {
          str += "'";
          i++;
        } else {
          str += input[i];
        }
        i++;
      }
      if (i < len && input[i] === quote) i++;
      tokens.push({ type: 'STRING', value: str });
      continue;
    }

    // Number literal
    if (/[0-9]/.test(ch) || (ch === '.' && i + 1 < len && /[0-9]/.test(input[i + 1]))) {
      let numStr = '';
      while (i < len && /[0-9.]/.test(input[i])) {
        numStr += input[i];
        i++;
      }
      tokens.push({ type: 'NUMBER', value: numStr });
      continue;
    }

    // Parentheses & Comma
    if (ch === '(') {
      tokens.push({ type: 'LPAREN', value: '(' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'RPAREN', value: ')' });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'COMMA', value: ',' });
      i++;
      continue;
    }

    // Two-char operators
    const two = input.slice(i, i + 2);
    if (
      two === '>=' ||
      two === '<=' ||
      two === '!=' ||
      two === '<>' ||
      two === '==' ||
      two === '&&' ||
      two === '||'
    ) {
      tokens.push({ type: 'OP', value: two });
      i += 2;
      continue;
    }

    // Single-char operators
    if ('+-*/%&=><!'.includes(ch)) {
      tokens.push({ type: 'OP', value: ch });
      i++;
      continue;
    }

    // Identifier (function name, bare field, keyword, or TableName[StructuredRef])
    if (/[A-Za-z_\u4e00-\u9fa5]/.test(ch)) {
      let ident = '';
      while (i < len && /[A-Za-z0-9_.\u4e00-\u9fa5]/.test(input[i])) {
        ident += input[i];
        i++;
      }
      if (i < len && input[i] === '[') {
        const bracket = readBalancedBracket(input, i);
        if (bracket) {
          const parsedSpec = parseStructuredBracketContent(bracket.content);
          if (parsedSpec) {
            tokens.push({
              type: 'STRUCT_REF',
              value: `${ident}[${bracket.content}]`,
              tableName: ident,
              scope: parsedSpec.scope,
              fieldName: parsedSpec.fieldName,
            });
            i = bracket.nextIndex;
            continue;
          }
        }
      }
      tokens.push({ type: 'IDENT', value: ident });
      continue;
    }

    // Skip unrecognized char gracefully
    i++;
  }

  tokens.push({ type: 'EOF', value: '' });
  return tokens;
}

type FormulaRuntimeVal = string | number | boolean | FormulaRuntimeVal[] | null;

function isTruthyFormulaVal(v: FormulaRuntimeVal): boolean {
  if (Array.isArray(v)) return v.length > 0;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0 && !Number.isNaN(v);
  if (typeof v === 'string') return v.length > 0 && v.toLowerCase() !== 'false';
  return false;
}

function toFormulaString(v: FormulaRuntimeVal): string {
  if (v === null || v === undefined) return '';
  if (Array.isArray(v)) return v.map(toFormulaString).join(', ');
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function toFormulaNumber(v: FormulaRuntimeVal): number {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (Array.isArray(v)) {
    return v.reduce<number>((sum, item) => sum + toFormulaNumber(item), 0);
  }
  const n = toNumericValue(v);
  return n ?? 0;
}

function flattenNumbers(args: FormulaRuntimeVal[]): number[] {
  const res: number[] = [];
  for (const arg of args) {
    if (Array.isArray(arg)) {
      res.push(...flattenNumbers(arg));
    } else {
      const n = toNumericValue(arg);
      if (n !== null) {
        res.push(n);
      }
    }
  }
  return res;
}

function parseIsoDateSafe(val: FormulaRuntimeVal): Date | null {
  if (typeof val === 'number') {
    const ms = parseBaseDateToUtcMs(val);
    return ms !== null ? new Date(ms) : null;
  }
  const s = toFormulaString(val).trim();
  if (!s) return null;
  const ms = parseBaseDateToUtcMs(s);
  if (ms !== null) return new Date(ms);
  const d = new Date(s);
  return Number.isNaN(d.getTime()) ? null : d;
}

function matchesAggregateCriterion(item: FormulaRuntimeVal, criterion: FormulaRuntimeVal): boolean {
  if (typeof criterion === 'boolean') {
    return isTruthyFormulaVal(item) === criterion;
  }
  if (typeof criterion === 'number') {
    const n = toNumericValue(item);
    return n !== null && Math.abs(n - criterion) < 1e-9;
  }
  const critStr = toFormulaString(criterion).trim();
  const opMatch = /^(>=|<=|!=|<>|>|<|=)\s*(.*)$/.exec(critStr);
  if (opMatch) {
    const [, op, rhs] = opMatch;
    const lhsNum = toNumericValue(item);
    const rhsNum = toNumericValue(rhs);
    if (lhsNum !== null && rhsNum !== null) {
      if (op === '>') return lhsNum > rhsNum;
      if (op === '>=') return lhsNum >= rhsNum;
      if (op === '<') return lhsNum < rhsNum;
      if (op === '<=') return lhsNum <= rhsNum;
      if (op === '!=' || op === '<>') return Math.abs(lhsNum - rhsNum) >= 1e-9;
      return Math.abs(lhsNum - rhsNum) < 1e-9;
    }
    const lhsStr = toFormulaString(item).trim().toLowerCase();
    const rhsLower = rhs.trim().toLowerCase();
    if (op === '>') return lhsStr > rhsLower;
    if (op === '>=') return lhsStr >= rhsLower;
    if (op === '<') return lhsStr < rhsLower;
    if (op === '<=') return lhsStr <= rhsLower;
    if (op === '!=' || op === '<>') return lhsStr !== rhsLower;
    return lhsStr === rhsLower;
  }

  const targetLower = critStr.toLowerCase();
  if (Array.isArray(item)) {
    return item.some((sub) => toFormulaString(sub).trim().toLowerCase() === targetLower);
  }
  const itemNum = toNumericValue(item);
  const critNum = toNumericValue(critStr);
  if (itemNum !== null && critNum !== null && typeof item !== 'boolean') {
    return Math.abs(itemNum - critNum) < 1e-9;
  }
  return toFormulaString(item).trim().toLowerCase() === targetLower;
}

function lookupFormulaVariable(
  variables: Record<string, string | number | boolean | null> | undefined,
  refName: string
): { found: boolean; value: FormulaRuntimeVal } {
  if (!variables) return { found: false, value: '' };
  if (Object.prototype.hasOwnProperty.call(variables, refName)) {
    return { found: true, value: variables[refName] ?? '' };
  }
  if (refName.startsWith('$')) {
    const stripped = refName.slice(1);
    if (Object.prototype.hasOwnProperty.call(variables, stripped)) {
      return { found: true, value: variables[stripped] ?? '' };
    }
  }
  if (refName.startsWith('transform.')) {
    const stripped = refName.slice('transform.'.length);
    if (Object.prototype.hasOwnProperty.call(variables, stripped)) {
      return { found: true, value: variables[stripped] ?? '' };
    }
  }
  return { found: false, value: '' };
}

function findTargetUnitAndTable(
  currentTable: IBaseTable,
  currentUnit: IBaseUnitData,
  tok: IFormulaToken,
  externalReferences?: IBaseFormulaExternalReference[]
): { targetUnit: IBaseUnitData; targetTable: IBaseTable | undefined } {
  let targetUnit = currentUnit;
  if (tok.qualifier) {
    const qLower = tok.qualifier.toLowerCase();
    const binding = externalReferences?.find((ref) => ref.qualifier.toLowerCase() === qLower);
    if (binding && externalUnitResolver) {
      const ext = externalUnitResolver(binding.sourceUnitId);
      if (ext) {
        targetUnit = ext;
      }
    }
  }

  const rawTableName = tok.tableName?.trim() ?? '';
  if (!rawTableName) {
    return { targetUnit, targetTable: currentTable };
  }

  const lower = rawTableName.toLowerCase();
  const matched = Object.values(targetUnit.tables).find((t) => {
    const fName = resolveTableFormulaName(t, targetUnit);
    return (
      fName === rawTableName ||
      fName.toLowerCase() === lower ||
      t.formulaName?.toLowerCase() === lower ||
      t.name === rawTableName ||
      t.name.toLowerCase() === lower ||
      t.id === rawTableName
    );
  });

  return { targetUnit, targetTable: matched };
}

function findFieldInTable(table: IBaseTable, fieldNameOrId: string): IBaseField | undefined {
  const exactByName = Object.values(table.fields).find((f) => f.name === fieldNameOrId);
  if (exactByName) return exactByName;
  if (table.fields[fieldNameOrId]) return table.fields[fieldNameOrId];
  const lower = fieldNameOrId.toLowerCase();
  return Object.values(table.fields).find((f) => f.name.toLowerCase() === lower);
}

function cellRawToFormulaRuntimeVal(
  unitData: IBaseUnitData,
  table: IBaseTable,
  record: IBaseRecord,
  field: IBaseField,
  visited?: Set<string>
): FormulaRuntimeVal {
  const raw = resolveBaseCellValue(unitData, table.id, record, field, visited);
  if (raw === null || raw === undefined) return '';
  if (field.type === 'singleSelect') {
    return formatBaseCellValue(unitData, table.id, field, raw);
  }
  if (typeof raw === 'object' && !Array.isArray(raw) && 'url' in raw) {
    const h = raw as IBaseHyperlinkValue;
    return h.text || h.url || '';
  }
  if (Array.isArray(raw)) {
    return raw.map((item) =>
      item && typeof item === 'object' && 'name' in item ? String(item.name) : String(item)
    );
  }
  return raw as FormulaRuntimeVal;
}

export function evaluateBaseFormula(
  expression: string,
  record: IBaseRecord,
  table: IBaseTable,
  unitData: IBaseUnitData,
  visited: Set<string> = new Set(),
  variables?: Record<string, string | number | boolean | null>,
  externalReferences?: IBaseFormulaExternalReference[]
): string | number | boolean | null {
  const cleanedExpr = expression.trim().replace(/^=/, '').trim();
  if (!cleanedExpr) return '';

  try {
    const tokens = tokenizeFormula(cleanedExpr);
    let pos = 0;

    const peek = (): IFormulaToken => tokens[pos] ?? { type: 'EOF', value: '' };
    const consume = (): IFormulaToken => tokens[pos++] ?? { type: 'EOF', value: '' };

    const resolveFieldRef = (refName: string): FormulaRuntimeVal => {
      const varHit = lookupFormulaVariable(variables, refName);
      if (varHit.found) {
        return varHit.value;
      }
      const matchedField = findFieldInTable(table, refName);
      if (!matchedField) return '';
      return cellRawToFormulaRuntimeVal(unitData, table, record, matchedField, visited);
    };

    const resolveStructuredRef = (tok: IFormulaToken): FormulaRuntimeVal => {
      const { targetUnit, targetTable } = findTargetUnitAndTable(
        table,
        unitData,
        tok,
        externalReferences
      );
      if (!targetTable || !tok.fieldName) return tok.scope === 'column' ? [] : '';
      const matchedField = findFieldInTable(targetTable, tok.fieldName);
      if (!matchedField) return tok.scope === 'column' ? [] : '';

      if (tok.scope === 'row') {
        const rowRec =
          targetTable.id === table.id ? record : targetTable.records[record.id];
        if (!rowRec) return '';
        return cellRawToFormulaRuntimeVal(targetUnit, targetTable, rowRec, matchedField, visited);
      }

      const orderedRecs = targetTable.recordOrder
        .map((rid) => targetTable.records[rid])
        .filter((r): r is IBaseRecord => Boolean(r));
      return orderedRecs.map((rec) =>
        cellRawToFormulaRuntimeVal(targetUnit, targetTable, rec, matchedField, visited)
      );
    };

    const parseExpression = (): FormulaRuntimeVal => parseOr();

    const parseOr = (): FormulaRuntimeVal => {
      let left = parseAnd();
      while (peek().type === 'OP' && peek().value === '||') {
        consume();
        const right = parseAnd();
        left = isTruthyFormulaVal(left) || isTruthyFormulaVal(right);
      }
      return left;
    };

    const parseAnd = (): FormulaRuntimeVal => {
      let left = parseEquality();
      while (peek().type === 'OP' && peek().value === '&&') {
        consume();
        const right = parseEquality();
        left = isTruthyFormulaVal(left) && isTruthyFormulaVal(right);
      }
      return left;
    };

    const parseEquality = (): FormulaRuntimeVal => {
      let left = parseComparison();
      while (
        peek().type === 'OP' &&
        (peek().value === '=' ||
          peek().value === '==' ||
          peek().value === '!=' ||
          peek().value === '<>')
      ) {
        const op = consume().value;
        const right = parseComparison();
        const leftNum = typeof left === 'number' ? left : toNumericValue(left);
        const rightNum = typeof right === 'number' ? right : toNumericValue(right);
        let eq: boolean;
        if (
          leftNum !== null &&
          rightNum !== null &&
          typeof left !== 'boolean' &&
          typeof right !== 'boolean'
        ) {
          eq = Math.abs(leftNum - rightNum) < 1e-9;
        } else {
          eq = toFormulaString(left) === toFormulaString(right);
        }
        left = op === '!=' || op === '<>' ? !eq : eq;
      }
      return left;
    };

    const parseComparison = (): FormulaRuntimeVal => {
      let left = parseConcat();
      while (
        peek().type === 'OP' &&
        (peek().value === '>' ||
          peek().value === '>=' ||
          peek().value === '<' ||
          peek().value === '<=')
      ) {
        const op = consume().value;
        const right = parseConcat();
        const lNum = toNumericValue(left);
        const rNum = toNumericValue(right);
        if (lNum !== null && rNum !== null) {
          if (op === '>') left = lNum > rNum;
          else if (op === '>=') left = lNum >= rNum;
          else if (op === '<') left = lNum < rNum;
          else left = lNum <= rNum;
        } else {
          const lStr = toFormulaString(left);
          const rStr = toFormulaString(right);
          if (op === '>') left = lStr > rStr;
          else if (op === '>=') left = lStr >= rStr;
          else if (op === '<') left = lStr < rStr;
          else left = lStr <= rStr;
        }
      }
      return left;
    };

    const parseConcat = (): FormulaRuntimeVal => {
      let left = parseAdditive();
      while (peek().type === 'OP' && peek().value === '&') {
        consume();
        const right = parseAdditive();
        left = toFormulaString(left) + toFormulaString(right);
      }
      return left;
    };

    const parseAdditive = (): FormulaRuntimeVal => {
      let left = parseMultiplicative();
      while (peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const right = parseMultiplicative();
        if (op === '+') {
          const lEmptyOrNum = left === '' || left === null || toNumericValue(left) !== null;
          const rEmptyOrNum = right === '' || right === null || toNumericValue(right) !== null;
          if (
            (typeof left === 'string' && left !== '' && toNumericValue(left) === null) ||
            (typeof right === 'string' && right !== '' && toNumericValue(right) === null) ||
            !lEmptyOrNum ||
            !rEmptyOrNum
          ) {
            left = toFormulaString(left) + toFormulaString(right);
          } else {
            left = toFormulaNumber(left) + toFormulaNumber(right);
          }
        } else {
          left = toFormulaNumber(left) - toFormulaNumber(right);
        }
      }
      return left;
    };

    const parseMultiplicative = (): FormulaRuntimeVal => {
      let left = parseUnary();
      while (
        peek().type === 'OP' &&
        (peek().value === '*' || peek().value === '/' || peek().value === '%')
      ) {
        const op = consume().value;
        const right = parseUnary();
        const lNum = toFormulaNumber(left);
        const rNum = toFormulaNumber(right);
        if (op === '*') {
          left = lNum * rNum;
        } else if (op === '/') {
          left = rNum === 0 ? 0 : lNum / rNum;
        } else {
          left = rNum === 0 ? 0 : lNum % rNum;
        }
      }
      return left;
    };

    const parseUnary = (): FormulaRuntimeVal => {
      if (peek().type === 'OP') {
        if (peek().value === '-') {
          consume();
          return -toFormulaNumber(parseUnary());
        }
        if (peek().value === '+') {
          consume();
          return toFormulaNumber(parseUnary());
        }
        if (peek().value === '!') {
          consume();
          return !isTruthyFormulaVal(parseUnary());
        }
      }
      return parsePrimary();
    };

    const callBuiltinFunction = (
      fnName: string,
      args: (() => FormulaRuntimeVal)[]
    ): FormulaRuntimeVal => {
      const upper = fnName.toUpperCase();
      switch (upper) {
        case 'IF': {
          if (args.length === 0) return '';
          const cond = isTruthyFormulaVal(args[0]());
          if (cond) return args[1] ? args[1]() : true;
          return args[2] ? args[2]() : '';
        }
        case 'IFERROR': {
          if (args.length === 0) return '';
          const primary = args[0]();
          if (typeof primary === 'string' && primary.startsWith('#')) {
            return args[1] ? args[1]() : '';
          }
          return primary;
        }
        case 'IFS': {
          for (let idx = 0; idx + 1 < args.length; idx += 2) {
            if (isTruthyFormulaVal(args[idx]())) {
              return args[idx + 1]();
            }
          }
          return args.length % 2 === 1 ? args[args.length - 1]() : '';
        }
        case 'SWITCH': {
          if (args.length === 0) return '';
          const target = toFormulaString(args[0]());
          let idx = 1;
          while (idx + 1 < args.length) {
            if (toFormulaString(args[idx]()) === target) {
              return args[idx + 1]();
            }
            idx += 2;
          }
          return idx < args.length ? args[idx]() : '';
        }
        case 'AND': {
          for (const a of args) {
            if (!isTruthyFormulaVal(a())) return false;
          }
          return true;
        }
        case 'OR': {
          for (const a of args) {
            if (isTruthyFormulaVal(a())) return true;
          }
          return false;
        }
        case 'NOT':
          return args[0] ? !isTruthyFormulaVal(args[0]()) : true;
        case 'SUM': {
          const vals = flattenNumbers(args.map((a) => a()));
          return roundToPrecision(
            vals.reduce((s, n) => s + n, 0),
            4
          );
        }
        case 'AVG':
        case 'AVERAGE': {
          const vals = flattenNumbers(args.map((a) => a()));
          return vals.length
            ? roundToPrecision(vals.reduce((s, n) => s + n, 0) / vals.length, 4)
            : 0;
        }
        case 'MIN': {
          const vals = flattenNumbers(args.map((a) => a()));
          return vals.length ? Math.min(...vals) : 0;
        }
        case 'MAX': {
          const vals = flattenNumbers(args.map((a) => a()));
          return vals.length ? Math.max(...vals) : 0;
        }
        case 'COUNT':
        case 'COUNTA': {
          if (args.length === 0) return 1;
          let count = 0;
          for (const a of args) {
            const v = a();
            if (Array.isArray(v)) {
              count += v.filter((sub) => sub !== null && sub !== '' && sub !== undefined).length;
            } else if (v !== null && v !== '') {
              count += 1;
            }
          }
          return count;
        }
        case 'COUNTIF': {
          if (args.length < 2) return 0;
          const rawRange = args[0]();
          const rangeArr = Array.isArray(rawRange) ? rawRange : [rawRange];
          const criterion = args[1]();
          return rangeArr.filter((v) => matchesAggregateCriterion(v, criterion)).length;
        }
        case 'SUMIF': {
          if (args.length < 2) return 0;
          const rawRange = args[0]();
          const rangeArr = Array.isArray(rawRange) ? rawRange : [rawRange];
          const criterion = args[1]();
          const rawSumRange = args[2] ? args[2]() : rawRange;
          const sumArr = Array.isArray(rawSumRange) ? rawSumRange : [rawSumRange];
          let sum = 0;
          rangeArr.forEach((v, idx) => {
            if (matchesAggregateCriterion(v, criterion)) {
              sum += toFormulaNumber(sumArr[idx] ?? 0);
            }
          });
          return roundToPrecision(sum, 4);
        }
        case 'AVERAGEIF':
        case 'AVGIF': {
          if (args.length < 2) return 0;
          const rawRange = args[0]();
          const rangeArr = Array.isArray(rawRange) ? rawRange : [rawRange];
          const criterion = args[1]();
          const rawAvgRange = args[2] ? args[2]() : rawRange;
          const avgArr = Array.isArray(rawAvgRange) ? rawAvgRange : [rawAvgRange];
          let sum = 0;
          let matched = 0;
          rangeArr.forEach((v, idx) => {
            if (matchesAggregateCriterion(v, criterion)) {
              sum += toFormulaNumber(avgArr[idx] ?? 0);
              matched += 1;
            }
          });
          return matched > 0 ? roundToPrecision(sum / matched, 4) : 0;
        }
        case 'ROUND': {
          const n = args[0] ? toFormulaNumber(args[0]()) : 0;
          const digits = args[1] ? Math.round(toFormulaNumber(args[1]())) : 0;
          return roundToPrecision(n, Math.max(0, digits));
        }
        case 'FLOOR':
        case 'INT':
          return args[0] ? Math.floor(toFormulaNumber(args[0]())) : 0;
        case 'CEIL':
        case 'CEILING':
          return args[0] ? Math.ceil(toFormulaNumber(args[0]())) : 0;
        case 'ABS':
          return args[0] ? Math.abs(toFormulaNumber(args[0]())) : 0;
        case 'MOD': {
          const n = args[0] ? toFormulaNumber(args[0]()) : 0;
          const d = args[1] ? toFormulaNumber(args[1]()) : 1;
          return d === 0 ? 0 : n % d;
        }
        case 'POWER': {
          const base = args[0] ? toFormulaNumber(args[0]()) : 0;
          const exp = args[1] ? toFormulaNumber(args[1]()) : 1;
          return roundToPrecision(base ** exp, 6);
        }
        case 'SQRT': {
          const n = args[0] ? toFormulaNumber(args[0]()) : 0;
          return n < 0 ? 0 : roundToPrecision(Math.sqrt(n), 6);
        }
        case 'VALUE':
          return args[0] ? toFormulaNumber(args[0]()) : 0;
        case 'CONCAT':
        case 'CONCATENATE':
          return args.map((a) => toFormulaString(a())).join('');
        case 'LEN': {
          const v = args[0] ? args[0]() : '';
          if (Array.isArray(v)) return v.length;
          return toFormulaString(v).length;
        }
        case 'UPPER':
          return args[0] ? toFormulaString(args[0]()).toUpperCase() : '';
        case 'LOWER':
          return args[0] ? toFormulaString(args[0]()).toLowerCase() : '';
        case 'TRIM':
          return args[0] ? toFormulaString(args[0]()).trim() : '';
        case 'LEFT': {
          const s = args[0] ? toFormulaString(args[0]()) : '';
          const count = args[1] ? Math.max(0, Math.floor(toFormulaNumber(args[1]()))) : 1;
          return s.slice(0, count);
        }
        case 'RIGHT': {
          const s = args[0] ? toFormulaString(args[0]()) : '';
          const count = args[1] ? Math.max(0, Math.floor(toFormulaNumber(args[1]()))) : 1;
          return count === 0 ? '' : s.slice(-count);
        }
        case 'MID': {
          const s = args[0] ? toFormulaString(args[0]()) : '';
          const start1Based = args[1] ? Math.max(1, Math.floor(toFormulaNumber(args[1]()))) : 1;
          const count = args[2] ? Math.max(0, Math.floor(toFormulaNumber(args[2]()))) : 0;
          return s.slice(start1Based - 1, start1Based - 1 + count);
        }
        case 'REPLACE':
        case 'SUBSTITUTE': {
          const s = args[0] ? toFormulaString(args[0]()) : '';
          const search = args[1] ? toFormulaString(args[1]()) : '';
          const repl = args[2] ? toFormulaString(args[2]()) : '';
          return search ? s.split(search).join(repl) : s;
        }
        case 'TODAY':
          return new Date().toISOString().slice(0, 10);
        case 'NOW':
          return new Date().toISOString().slice(0, 16).replace('T', ' ');
        case 'YEAR': {
          const d = args[0] ? parseIsoDateSafe(args[0]()) : null;
          return d ? d.getUTCFullYear() : 0;
        }
        case 'MONTH': {
          const d = args[0] ? parseIsoDateSafe(args[0]()) : null;
          return d ? d.getUTCMonth() + 1 : 0;
        }
        case 'DAY': {
          const d = args[0] ? parseIsoDateSafe(args[0]()) : null;
          return d ? d.getUTCDate() : 0;
        }
        case 'DAYS': {
          const endD = args[0] ? parseIsoDateSafe(args[0]()) : null;
          const startD = args[1] ? parseIsoDateSafe(args[1]()) : null;
          if (!endD || !startD) return 0;
          return Math.round((endD.getTime() - startD.getTime()) / 86400000);
        }
        case 'ISBLANK':
        case 'ISEMPTY': {
          if (!args[0]) return true;
          const v = args[0]();
          if (v === null || v === '') return true;
          if (Array.isArray(v)) return v.length === 0;
          return false;
        }
        case 'COALESCE': {
          for (const a of args) {
            const v = a();
            if (v !== null && v !== '' && !(Array.isArray(v) && v.length === 0)) {
              return v;
            }
          }
          return '';
        }
        default:
          return '';
      }
    };

    const parsePrimary = (): FormulaRuntimeVal => {
      const tok = peek();
      if (tok.type === 'NUMBER') {
        consume();
        return Number(tok.value);
      }
      if (tok.type === 'STRING') {
        consume();
        return tok.value;
      }
      if (tok.type === 'FIELD') {
        consume();
        return resolveFieldRef(tok.value);
      }
      if (tok.type === 'STRUCT_REF') {
        consume();
        return resolveStructuredRef(tok);
      }
      if (tok.type === 'LPAREN') {
        consume();
        const inner = parseExpression();
        if (peek().type === 'RPAREN') consume();
        return inner;
      }
      if (tok.type === 'IDENT') {
        consume();
        const upper = tok.value.toUpperCase();
        if (peek().type === 'LPAREN') {
          consume(); // '('
          const argEvaluators: (() => FormulaRuntimeVal)[] = [];
          if (peek().type !== 'RPAREN' && peek().type !== 'EOF') {
            while (true) {
              const startPos = pos;
              let depth = 0;
              while (pos < tokens.length) {
                const t = tokens[pos];
                if (t.type === 'EOF') break;
                if (t.type === 'LPAREN') depth++;
                else if (t.type === 'RPAREN') {
                  if (depth === 0) break;
                  depth--;
                } else if (t.type === 'COMMA' && depth === 0) {
                  break;
                }
                pos++;
              }
              argEvaluators.push(() => {
                const savedPos = pos;
                pos = startPos;
                const val = parseExpression();
                pos = savedPos;
                return val;
              });
              if (peek().type === 'COMMA') {
                consume();
                continue;
              }
              break;
            }
          }
          if (peek().type === 'RPAREN') consume();
          return callBuiltinFunction(upper, argEvaluators);
        }
        if (upper === 'TRUE') return true;
        if (upper === 'FALSE') return false;
        return resolveFieldRef(tok.value);
      }
      consume();
      return '';
    };

    const finalVal = parseExpression();
    if (Array.isArray(finalVal)) {
      return finalVal.map(toFormulaString).join(', ');
    }
    return finalVal;
  } catch {
    return '#ERROR';
  }
}

/**
 * Evaluates a Base table-level aggregate formula expression (e.g. `SUM({立项预算})`,
 * `=SUM(Orders[Revenue])`, `COUNTIF({任务状态}, "已完成")`, `SUMIF({任务状态}, "已完成", {预估工时})`)
 * across an arbitrary list of records in a table.
 */
export function evaluateBaseAggregateFormula(
  expression: string,
  records: IBaseRecord[],
  table: IBaseTable,
  unitData: IBaseUnitData,
  variables?: Record<string, string | number | boolean | null>,
  externalReferences?: IBaseFormulaExternalReference[]
): string | number | boolean | null {
  const cleaned = expression.trim().replace(/^=/, '').trim();
  if (!cleaned) return 0;

  try {
    const tokens = tokenizeFormula(cleaned);
    let pos = 0;

    const peek = (): IFormulaToken => tokens[pos] ?? { type: 'EOF', value: '' };
    const consume = (): IFormulaToken => tokens[pos++] ?? { type: 'EOF', value: '' };

    const resolveColumnOrVar = (refName: string): FormulaRuntimeVal => {
      const varHit = lookupFormulaVariable(variables, refName);
      if (varHit.found) {
        return varHit.value;
      }
      const matchedField = findFieldInTable(table, refName);
      if (!matchedField) return [];
      return records.map((rec) => cellRawToFormulaRuntimeVal(unitData, table, rec, matchedField));
    };

    const resolveAggStructuredRef = (tok: IFormulaToken): FormulaRuntimeVal => {
      const { targetUnit, targetTable } = findTargetUnitAndTable(
        table,
        unitData,
        tok,
        externalReferences
      );
      if (!targetTable || !tok.fieldName) return [];
      const matchedField = findFieldInTable(targetTable, tok.fieldName);
      if (!matchedField) return [];

      const targetRecords =
        targetTable.id === table.id && targetUnit.id === unitData.id
          ? records
          : targetTable.recordOrder
              .map((rid) => targetTable.records[rid])
              .filter((r): r is IBaseRecord => Boolean(r));

      return targetRecords.map((rec) =>
        cellRawToFormulaRuntimeVal(targetUnit, targetTable, rec, matchedField)
      );
    };

    const parseExpression = (): FormulaRuntimeVal => parseOr();

    const parseOr = (): FormulaRuntimeVal => {
      let left = parseAnd();
      while (peek().type === 'OP' && peek().value === '||') {
        consume();
        const right = parseAnd();
        left = isTruthyFormulaVal(left) || isTruthyFormulaVal(right);
      }
      return left;
    };

    const parseAnd = (): FormulaRuntimeVal => {
      let left = parseEquality();
      while (peek().type === 'OP' && peek().value === '&&') {
        consume();
        const right = parseEquality();
        left = isTruthyFormulaVal(left) && isTruthyFormulaVal(right);
      }
      return left;
    };

    const parseEquality = (): FormulaRuntimeVal => {
      let left = parseComparison();
      while (
        peek().type === 'OP' &&
        (peek().value === '=' ||
          peek().value === '==' ||
          peek().value === '!=' ||
          peek().value === '<>')
      ) {
        const op = consume().value;
        const right = parseComparison();
        const lNum = typeof left === 'number' ? left : toNumericValue(left);
        const rNum = typeof right === 'number' ? right : toNumericValue(right);
        const eq =
          lNum !== null && rNum !== null && typeof left !== 'boolean' && typeof right !== 'boolean'
            ? Math.abs(lNum - rNum) < 1e-9
            : toFormulaString(left) === toFormulaString(right);
        left = op === '!=' || op === '<>' ? !eq : eq;
      }
      return left;
    };

    const parseComparison = (): FormulaRuntimeVal => {
      let left = parseConcat();
      while (
        peek().type === 'OP' &&
        (peek().value === '>' ||
          peek().value === '>=' ||
          peek().value === '<' ||
          peek().value === '<=')
      ) {
        const op = consume().value;
        const right = parseConcat();
        const lNum = toNumericValue(left);
        const rNum = toNumericValue(right);
        if (lNum !== null && rNum !== null) {
          if (op === '>') left = lNum > rNum;
          else if (op === '>=') left = lNum >= rNum;
          else if (op === '<') left = lNum < rNum;
          else left = lNum <= rNum;
        } else {
          const lStr = toFormulaString(left);
          const rStr = toFormulaString(right);
          if (op === '>') left = lStr > rStr;
          else if (op === '>=') left = lStr >= rStr;
          else if (op === '<') left = lStr < rStr;
          else left = lStr <= rStr;
        }
      }
      return left;
    };

    const parseConcat = (): FormulaRuntimeVal => {
      let left = parseAdditive();
      while (peek().type === 'OP' && peek().value === '&') {
        consume();
        const right = parseAdditive();
        left = toFormulaString(left) + toFormulaString(right);
      }
      return left;
    };

    const parseAdditive = (): FormulaRuntimeVal => {
      let left = parseMultiplicative();
      while (peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
        const op = consume().value;
        const right = parseMultiplicative();
        if (op === '+') {
          if (
            (typeof left === 'string' && left !== '' && toNumericValue(left) === null) ||
            (typeof right === 'string' && right !== '' && toNumericValue(right) === null)
          ) {
            left = toFormulaString(left) + toFormulaString(right);
          } else {
            left = toFormulaNumber(left) + toFormulaNumber(right);
          }
        } else {
          left = toFormulaNumber(left) - toFormulaNumber(right);
        }
      }
      return left;
    };

    const parseMultiplicative = (): FormulaRuntimeVal => {
      let left = parseUnary();
      while (
        peek().type === 'OP' &&
        (peek().value === '*' || peek().value === '/' || peek().value === '%')
      ) {
        const op = consume().value;
        const right = parseUnary();
        const lNum = toFormulaNumber(left);
        const rNum = toFormulaNumber(right);
        if (op === '*') left = lNum * rNum;
        else if (op === '/') left = rNum === 0 ? 0 : lNum / rNum;
        else left = rNum === 0 ? 0 : lNum % rNum;
      }
      return left;
    };

    const parseUnary = (): FormulaRuntimeVal => {
      if (peek().type === 'OP') {
        if (peek().value === '-') {
          consume();
          return -toFormulaNumber(parseUnary());
        }
        if (peek().value === '+') {
          consume();
          return toFormulaNumber(parseUnary());
        }
        if (peek().value === '!') {
          consume();
          return !isTruthyFormulaVal(parseUnary());
        }
      }
      return parsePrimary();
    };

    const callAggFunction = (
      fnName: string,
      args: (() => FormulaRuntimeVal)[]
    ): FormulaRuntimeVal => {
      switch (fnName) {
        case 'IF': {
          if (args.length === 0) return '';
          return isTruthyFormulaVal(args[0]())
            ? args[1]
              ? args[1]()
              : true
            : args[2]
              ? args[2]()
              : '';
        }
        case 'AND': {
          for (const a of args) if (!isTruthyFormulaVal(a())) return false;
          return true;
        }
        case 'OR': {
          for (const a of args) if (isTruthyFormulaVal(a())) return true;
          return false;
        }
        case 'NOT':
          return args[0] ? !isTruthyFormulaVal(args[0]()) : true;
        case 'SUM': {
          const vals = flattenNumbers(args.map((a) => a()));
          return roundToPrecision(
            vals.reduce((s, n) => s + n, 0),
            4
          );
        }
        case 'AVG':
        case 'AVERAGE': {
          const vals = flattenNumbers(args.map((a) => a()));
          return vals.length
            ? roundToPrecision(vals.reduce((s, n) => s + n, 0) / vals.length, 4)
            : 0;
        }
        case 'MIN': {
          const vals = flattenNumbers(args.map((a) => a()));
          return vals.length ? Math.min(...vals) : 0;
        }
        case 'MAX': {
          const vals = flattenNumbers(args.map((a) => a()));
          return vals.length ? Math.max(...vals) : 0;
        }
        case 'COUNT':
        case 'COUNTA': {
          if (args.length === 0) return records.length;
          let count = 0;
          for (const a of args) {
            const v = a();
            if (Array.isArray(v)) {
              count += v.filter(
                (sub) =>
                  sub !== null &&
                  sub !== '' &&
                  sub !== undefined &&
                  !(Array.isArray(sub) && sub.length === 0)
              ).length;
            } else if (v !== null && v !== '') {
              count += 1;
            }
          }
          return count;
        }
        case 'COUNTIF': {
          if (args.length < 2) return 0;
          const rawRange = args[0]();
          const rangeArr = Array.isArray(rawRange) ? rawRange : [rawRange];
          const criterion = args[1]();
          return rangeArr.filter((v) => matchesAggregateCriterion(v, criterion)).length;
        }
        case 'SUMIF': {
          if (args.length < 2) return 0;
          const rawRange = args[0]();
          const rangeArr = Array.isArray(rawRange) ? rawRange : [rawRange];
          const criterion = args[1]();
          const rawSumRange = args[2] ? args[2]() : rawRange;
          const sumArr = Array.isArray(rawSumRange) ? rawSumRange : [rawSumRange];
          let sum = 0;
          rangeArr.forEach((v, idx) => {
            if (matchesAggregateCriterion(v, criterion)) {
              sum += toFormulaNumber(sumArr[idx] ?? 0);
            }
          });
          return roundToPrecision(sum, 4);
        }
        case 'AVERAGEIF':
        case 'AVGIF': {
          if (args.length < 2) return 0;
          const rawRange = args[0]();
          const rangeArr = Array.isArray(rawRange) ? rawRange : [rawRange];
          const criterion = args[1]();
          const rawAvgRange = args[2] ? args[2]() : rawRange;
          const avgArr = Array.isArray(rawAvgRange) ? rawAvgRange : [rawAvgRange];
          let sum = 0;
          let matched = 0;
          rangeArr.forEach((v, idx) => {
            if (matchesAggregateCriterion(v, criterion)) {
              sum += toFormulaNumber(avgArr[idx] ?? 0);
              matched += 1;
            }
          });
          return matched > 0 ? roundToPrecision(sum / matched, 4) : 0;
        }
        case 'ROUND': {
          const n = args[0] ? toFormulaNumber(args[0]()) : 0;
          const digits = args[1] ? Math.round(toFormulaNumber(args[1]())) : 0;
          return roundToPrecision(n, Math.max(0, digits));
        }
        case 'FLOOR':
          return args[0] ? Math.floor(toFormulaNumber(args[0]())) : 0;
        case 'CEIL':
        case 'CEILING':
          return args[0] ? Math.ceil(toFormulaNumber(args[0]())) : 0;
        case 'ABS':
          return args[0] ? Math.abs(toFormulaNumber(args[0]())) : 0;
        case 'CONCAT':
        case 'CONCATENATE':
          return args.map((a) => toFormulaString(a())).join('');
        default:
          return '';
      }
    };

    const parsePrimary = (): FormulaRuntimeVal => {
      const tok = peek();
      if (tok.type === 'NUMBER') {
        consume();
        return Number(tok.value);
      }
      if (tok.type === 'STRING') {
        consume();
        return tok.value;
      }
      if (tok.type === 'FIELD') {
        consume();
        return resolveColumnOrVar(tok.value);
      }
      if (tok.type === 'STRUCT_REF') {
        consume();
        return resolveAggStructuredRef(tok);
      }
      if (tok.type === 'LPAREN') {
        consume();
        const inner = parseExpression();
        if (peek().type === 'RPAREN') consume();
        return inner;
      }
      if (tok.type === 'IDENT') {
        consume();
        const upper = tok.value.toUpperCase();
        if (peek().type === 'LPAREN') {
          consume();
          const argEvaluators: (() => FormulaRuntimeVal)[] = [];
          if (peek().type !== 'RPAREN' && peek().type !== 'EOF') {
            while (true) {
              const startPos = pos;
              let depth = 0;
              while (pos < tokens.length) {
                const t = tokens[pos];
                if (t.type === 'EOF') break;
                if (t.type === 'LPAREN') depth++;
                else if (t.type === 'RPAREN') {
                  if (depth === 0) break;
                  depth--;
                } else if (t.type === 'COMMA' && depth === 0) {
                  break;
                }
                pos++;
              }
              argEvaluators.push(() => {
                const savedPos = pos;
                pos = startPos;
                const val = parseExpression();
                pos = savedPos;
                return val;
              });
              if (peek().type === 'COMMA') {
                consume();
                continue;
              }
              break;
            }
          }
          if (peek().type === 'RPAREN') consume();
          return callAggFunction(upper, argEvaluators);
        }
        if (upper === 'TRUE') return true;
        if (upper === 'FALSE') return false;
        return resolveColumnOrVar(tok.value);
      }
      consume();
      return '';
    };

    const finalVal = parseExpression();
    if (Array.isArray(finalVal)) {
      const nums = flattenNumbers(finalVal);
      if (nums.length > 0) {
        return roundToPrecision(
          nums.reduce((s, n) => s + n, 0),
          4
        );
      }
      return finalVal.map(toFormulaString).join(', ');
    }
    return finalVal;
  } catch {
    return '#ERROR';
  }
}
