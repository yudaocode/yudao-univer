import { generateRandomId } from '@univerjs/core';
import {
  extractHyperlinkValue,
  isRelationalLinkField,
  roundToPrecision,
  toNumericValue,
} from '../engine/base-formula-engine';
import { queryBaseTableView } from '../engine/base-query-engine';
import {
  BASE_SELECT_PALETTE,
  type BaseCellValue,
  type BaseFieldType,
  type IBaseField,
  type IBaseHyperlinkValue,
  type IBaseRecord,
  type IBaseSelectOption,
  type IBaseTable,
  type IBaseUnitData,
} from '../types/base-data';

export interface IParsedPeopleCellToken {
  kind: 'person' | 'group';
  value: { id: string; name: string } | Array<{ id: string; name: string }>;
}

export function serializeHyperlinkCellToken(raw: BaseCellValue): string {
  const hl = extractHyperlinkValue(raw);
  if (!hl || !hl.url) return '';
  if (hl.text && hl.text !== hl.url) {
    return `[${hl.text}](${hl.url})`;
  }
  return hl.url;
}

export function parseHyperlinkCellToken(raw: string): IBaseHyperlinkValue | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;

  const excelFormulaMatch =
    /^=HYPERLINK\(\s*"((?:[^"]|"")+)"(?:\s*[,;]\s*"((?:[^"]|"")*)")?\s*\)$/i.exec(trimmed);
  if (excelFormulaMatch) {
    const url = excelFormulaMatch[1].replace(/""/g, '"').trim();
    const text =
      excelFormulaMatch[2] !== undefined
        ? excelFormulaMatch[2].replace(/""/g, '"').trim()
        : undefined;
    if (!url) return null;
    return text && text !== url ? { text, url } : { url };
  }

  const markdownMatch = /^\[([\s\S]+)\]\(((?:https?:\/\/|mailto:)[^\s)]+)\)$/i.exec(trimmed);
  if (markdownMatch) {
    const text = markdownMatch[1].trim();
    const url = markdownMatch[2].trim();
    if (!url) return null;
    return text && text !== url ? { text, url } : { url };
  }

  if (/^(?:https?:\/\/|mailto:)\S+$/i.test(trimmed)) {
    return { url: trimmed };
  }

  return null;
}

export function serializeProgressCellToken(raw: BaseCellValue, field?: IBaseField): string {
  const num = toNumericValue(raw);
  if (num === null) return '';
  const isUnitFractionScale =
    (field?.config?.end !== undefined && field.config.end <= 1) ||
    (field?.config?.end === undefined && num > 0 && num < 1);
  const pct = isUnitFractionScale ? roundToPrecision(num * 100, 4) : roundToPrecision(num, 4);
  return `${pct}%`;
}

export function parseProgressCellToken(raw: string): number | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  if (/^-?\d+(?:\.\d+)?%$/.test(trimmed)) {
    const n = Number(trimmed.slice(0, -1));
    return Number.isFinite(n) ? roundToPrecision(n, 4) : null;
  }
  if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) {
    const n = Number(trimmed);
    if (!Number.isFinite(n)) return null;
    if (n > 0 && n < 1) {
      return roundToPrecision(n * 100, 4);
    }
    return roundToPrecision(n, 4);
  }
  return null;
}

export function serializePeopleCellToken(
  raw: BaseCellValue,
  kind: 'person' | 'group'
): string {
  if (raw === null || raw === undefined || raw === '') return '';

  if (Array.isArray(raw)) {
    if (raw.length === 0) return '';
    const tokens = raw
      .map((item) => {
        if (typeof item === 'string') {
          const s = item.trim();
          return s ? `${s} <${kind}:${s}>` : '';
        }
        if (item && typeof item === 'object') {
          const obj = item as { id?: unknown; name?: unknown };
          const id =
            obj.id !== undefined && obj.id !== null && String(obj.id).trim()
              ? String(obj.id).trim()
              : String(obj.name ?? '').trim();
          const name =
            obj.name !== undefined && obj.name !== null && String(obj.name).trim()
              ? String(obj.name).trim()
              : id;
          if (!id && !name) return '';
          return `${name} <${kind}:${id || name}>`;
        }
        return '';
      })
      .filter(Boolean);
    return tokens.join('; ');
  }

  if (typeof raw === 'object') {
    const obj = raw as { id?: unknown; name?: unknown };
    const id =
      obj.id !== undefined && obj.id !== null && String(obj.id).trim()
        ? String(obj.id).trim()
        : String(obj.name ?? '').trim();
    const name =
      obj.name !== undefined && obj.name !== null && String(obj.name).trim()
        ? String(obj.name).trim()
        : id;
    if (!id && !name) return '';
    return `${name} (${kind}:${id || name})`;
  }

  if (typeof raw === 'string' && raw.trim()) {
    const s = raw.trim();
    return `${s} (${kind}:${s})`;
  }

  return '';
}

export function parsePeopleCellToken(
  raw: string,
  fallbackKind?: 'person' | 'group'
): IParsedPeopleCellToken | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;

  if (
    (trimmed.startsWith('{') && trimmed.endsWith('}')) ||
    (trimmed.startsWith('[') && trimmed.endsWith(']'))
  ) {
    try {
      const parsed = JSON.parse(trimmed) as unknown;
      if (Array.isArray(parsed)) {
        const list = parsed
          .filter((item): item is Record<string, unknown> => Boolean(item && typeof item === 'object'))
          .map((item) => {
            const id = String(item.id ?? item.name ?? '').trim();
            const name = String(item.name ?? item.id ?? '').trim();
            return { id: id || name, name: name || id };
          })
          .filter((item) => Boolean(item.id || item.name));
        if (list.length > 0) {
          return { kind: fallbackKind ?? 'person', value: list };
        }
      } else if (parsed && typeof parsed === 'object') {
        const obj = parsed as Record<string, unknown>;
        if ('id' in obj || 'name' in obj) {
          const id = String(obj.id ?? obj.name ?? '').trim();
          const name = String(obj.name ?? obj.id ?? '').trim();
          if (id || name) {
            return {
              kind: fallbackKind ?? 'person',
              value: { id: id || name, name: name || id },
            };
          }
        }
      }
    } catch {
      // Fall through to token syntax
    }
  }

  const singleTypedMatch = /^(.+?)\s*\((person|group):([^)]+)\)$/.exec(trimmed);
  if (singleTypedMatch) {
    return {
      kind: singleTypedMatch[2] as 'person' | 'group',
      value: {
        id: singleTypedMatch[3].trim(),
        name: singleTypedMatch[1].trim(),
      },
    };
  }

  const rawSegments = trimmed
    .split(';')
    .map((s) => s.trim())
    .filter(Boolean);
  if (rawSegments.length > 0) {
    const parsedItems: Array<{ kind: 'person' | 'group'; id: string; name: string }> = [];
    let allMatched = true;
    for (const seg of rawSegments) {
      const m = /^(.+?)\s*<(person|group):([^>]+)>$/.exec(seg);
      if (!m) {
        allMatched = false;
        break;
      }
      parsedItems.push({
        kind: m[2] as 'person' | 'group',
        name: m[1].trim(),
        id: m[3].trim(),
      });
    }
    if (allMatched && parsedItems.length > 0) {
      return {
        kind: parsedItems[0].kind,
        value: parsedItems.map(({ id, name }) => ({ id, name })),
      };
    }
  }

  if (fallbackKind) {
    const singleUntypedMatch = /^(.+?)\s*\(([^)]+)\)$/.exec(trimmed);
    if (singleUntypedMatch && !trimmed.includes(';') && !trimmed.includes(',')) {
      return {
        kind: fallbackKind,
        value: {
          id: singleUntypedMatch[2].trim(),
          name: singleUntypedMatch[1].trim(),
        },
      };
    }

    const parts = trimmed
      .split(/[;,]/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (parts.length > 0) {
      const items = parts.map((part) => {
        const angleMatch = /^(.+?)\s*<([^>]+)>$/.exec(part);
        if (angleMatch) {
          return { id: angleMatch[2].trim(), name: angleMatch[1].trim() };
        }
        return { id: part, name: part };
      });
      return {
        kind: fallbackKind,
        value: items.length === 1 ? items[0] : items,
      };
    }
  }

  return null;
}

export function parseDelimitedText(text: string, delimiter: ',' | '\t' = ','): string[][] {
  const clean = text.startsWith('\uFEFF') ? text.slice(1) : text;
  if (!clean.trim()) return [];

  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  let i = 0;
  const len = clean.length;

  while (i < len) {
    const ch = clean[i];
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < len && clean[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }

    if (ch === '"' && field.length === 0) {
      inQuotes = true;
      i++;
      continue;
    }
    if (ch === delimiter) {
      row.push(field);
      field = '';
      i++;
      continue;
    }
    if (ch === '\r') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      if (i + 1 < len && clean[i + 1] === '\n') {
        i += 2;
      } else {
        i++;
      }
      continue;
    }
    if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i++;
      continue;
    }
    field += ch;
    i++;
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  return rows;
}

export function serializeDelimitedText(
  rows: ReadonlyArray<ReadonlyArray<string>>,
  delimiter: ',' | '\t' = ','
): string {
  return rows
    .map((cols) =>
      cols
        .map((val) => {
          const s = val ?? '';
          if (
            s.includes(delimiter) ||
            s.includes('"') ||
            s.includes('\n') ||
            s.includes('\r')
          ) {
            return `"${s.replace(/"/g, '""')}"`;
          }
          return s;
        })
        .join(delimiter)
    )
    .join('\r\n');
}

export function inferFieldFromColumnSamples(
  rawSamples: ReadonlyArray<string>
): { type: BaseFieldType; options?: IBaseSelectOption[] } {
  const nonEmpty = rawSamples.map((s) => s.trim()).filter(Boolean);
  if (nonEmpty.length === 0) {
    return { type: 'text' };
  }

  const boolTokens = new Set(['true', 'false', '是', '否']);
  if (nonEmpty.every((v) => boolTokens.has(v.toLowerCase()))) {
    return { type: 'checkbox' };
  }

  if (
    nonEmpty.every(
      (v) =>
        /^-?\d+(?:\.\d+)?$/.test(v) &&
        !(v.length > 1 && v.startsWith('0') && !v.startsWith('0.'))
    )
  ) {
    return { type: 'number' };
  }

  if (nonEmpty.every((v) => /^-?\d+(?:\.\d+)?%$/.test(v))) {
    return { type: 'progress' };
  }

  if (
    nonEmpty.every(
      (v) =>
        /^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[T\s]\d{1,2}:\d{2}(?::\d{2})?)?$/.test(v) &&
        !Number.isNaN(Date.parse(v.replace(/\//g, '-')))
    )
  ) {
    return { type: 'date' };
  }

  const parsedPeople = nonEmpty.map((v) => parsePeopleCellToken(v));
  if (parsedPeople.every((p): p is IParsedPeopleCellToken => p !== null)) {
    const allGroup = parsedPeople.every((p) => p.kind === 'group');
    return { type: allGroup ? 'group' : 'person' };
  }

  if (nonEmpty.every((v) => parseHyperlinkCellToken(v) !== null)) {
    return { type: 'url' };
  }

  if (nonEmpty.every((v) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v))) {
    return { type: 'email' };
  }

  // Infer singleSelect when categorical values repeat across records
  const uniqueVals = Array.from(new Set(nonEmpty));
  if (
    nonEmpty.length >= 2 &&
    uniqueVals.length >= 1 &&
    uniqueVals.length <= 8 &&
    uniqueVals.length < nonEmpty.length &&
    uniqueVals.every((u) => u.length <= 24)
  ) {
    return {
      type: 'singleSelect',
      options: uniqueVals.map((name, idx) => ({
        id: `opt_${idx + 1}`,
        name,
        color: BASE_SELECT_PALETTE[idx % BASE_SELECT_PALETTE.length],
      })),
    };
  }

  return { type: 'text' };
}

export function coerceImportedCellValue(raw: string, type: BaseFieldType): BaseCellValue {
  const trimmed = raw.trim();
  if (type === 'checkbox') {
    const low = trimmed.toLowerCase();
    return low === 'true' || low === '1' || low === '是';
  }
  if (!trimmed) return '';
  if (type === 'progress') {
    const parsedPct = parseProgressCellToken(trimmed);
    return parsedPct !== null ? parsedPct : trimmed;
  }
  if (type === 'number' || type === 'currency' || type === 'percent' || type === 'rating') {
    const cleaned = type === 'percent' && trimmed.endsWith('%') ? trimmed.slice(0, -1).trim() : trimmed;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : trimmed;
  }
  if (type === 'date') {
    return trimmed.replace(/\//g, '-');
  }
  if (type === 'url' || type === 'link') {
    const hl = parseHyperlinkCellToken(trimmed);
    if (hl) {
      return hl.text && hl.text !== hl.url ? { text: hl.text, url: hl.url } : hl.url;
    }
    return trimmed;
  }
  if (type === 'person' || type === 'group') {
    const parsed = parsePeopleCellToken(trimmed, type);
    if (parsed) {
      return parsed.value;
    }
    return [{ id: trimmed, name: trimmed }];
  }
  return raw;
}

export interface IExportBaseCsvOptions {
  delimiter?: ',' | '\t';
  viewId?: string;
  includeBom?: boolean;
}

export function exportBaseTableToCsv(
  unitData: IBaseUnitData,
  tableId?: string,
  options?: IExportBaseCsvOptions
): string {
  const delimiter = options?.delimiter ?? ',';
  const query = queryBaseTableView(unitData, tableId, options?.viewId);
  const fields = query.visibleFields;

  const matrix: string[][] = [fields.map((f) => f.name)];
  for (const row of query.rows) {
    matrix.push(
      fields.map((field) => {
        const val = row.values[field.id];
        if (field.type === 'checkbox') return val ? 'true' : 'false';
        if (field.type === 'progress') {
          return serializeProgressCellToken(val, field);
        }
        if (field.type === 'person' || field.type === 'group') {
          return serializePeopleCellToken(val, field.type);
        }
        if (field.type === 'url' || (field.type === 'link' && !isRelationalLinkField(field))) {
          return serializeHyperlinkCellToken(val);
        }
        if (val && typeof val === 'object' && !Array.isArray(val) && 'url' in val) {
          return serializeHyperlinkCellToken(val);
        }
        if (typeof val === 'number') return String(val);
        return row.displayValues[field.id] ?? '';
      })
    );
  }

  const body = serializeDelimitedText(matrix, delimiter);
  return options?.includeBom ? `\uFEFF${body}` : body;
}

export interface IImportCsvToTableOptions {
  tableId?: string;
  tableName?: string;
  delimiter?: ',' | '\t';
}

export interface IBuildBaseTableFromGridOptions {
  tableId?: string;
  tableName?: string;
  hyperlinksByCoord?: ReadonlyMap<string, IBaseHyperlinkValue>;
}

export function buildBaseTableFromGridRows(
  gridRows: string[][],
  options?: IBuildBaseTableFromGridOptions
): IBaseTable {
  const tableId = options?.tableId || `tbl_${generateRandomId(6)}`;
  const tableName = options?.tableName?.trim() || '导入数据表';

  const headerRow = gridRows[0] ?? ['标题'];
  const indexedDataRows: Array<{ origRowIdx: number; row: string[] }> = [];
  for (let r = 1; r < gridRows.length; r++) {
    const row = gridRows[r];
    if (row && row.some((c) => c.trim() !== '')) {
      indexedDataRows.push({ origRowIdx: r, row });
    }
  }
  const colCount = Math.max(
    1,
    headerRow.length,
    ...indexedDataRows.map(({ row }) => row.length)
  );

  const fields: Record<string, IBaseField> = {};
  const fieldOrder: string[] = [];
  const usedNames = new Set<string>();

  for (let c = 0; c < colCount; c++) {
    const baseName = (headerRow[c] ?? '').trim() || `字段 ${c + 1}`;
    let uniqueName = baseName;
    let suffix = 2;
    while (usedNames.has(uniqueName)) {
      uniqueName = `${baseName}_${suffix++}`;
    }
    usedNames.add(uniqueName);

    const samples = indexedDataRows.map(({ row }) => row[c] ?? '');
    const colHasHyperlink =
      options?.hyperlinksByCoord &&
      indexedDataRows.some(({ origRowIdx }) => options.hyperlinksByCoord!.has(`${origRowIdx}:${c}`));

    const inferred =
      c === 0
        ? { type: 'text' as BaseFieldType }
        : colHasHyperlink
          ? { type: 'url' as BaseFieldType }
          : inferFieldFromColumnSamples(samples);
    const fid = `fld_${c + 1}_${generateRandomId(4)}`;

    fields[fid] = {
      id: fid,
      name: uniqueName,
      type: inferred.type,
      isPrimary: c === 0,
      width: c === 0 ? 210 : 145,
      ...(inferred.options ? { config: { options: inferred.options } } : {}),
    };
    fieldOrder.push(fid);
  }

  const now = new Date().toISOString().replace('T', ' ').slice(0, 19);
  const records: Record<string, IBaseRecord> = {};
  const recordOrder: string[] = [];

  indexedDataRows.forEach(({ origRowIdx, row: rowVals }, idx) => {
    const rid = `rec_${idx + 1}_${generateRandomId(4)}`;
    const cells: Record<string, BaseCellValue> = {};
    fieldOrder.forEach((fid, colIdx) => {
      const f = fields[fid];
      const explicitHl = options?.hyperlinksByCoord?.get(`${origRowIdx}:${colIdx}`);
      if (explicitHl && explicitHl.url) {
        cells[fid] =
          explicitHl.text && explicitHl.text !== explicitHl.url
            ? { text: explicitHl.text, url: explicitHl.url }
            : explicitHl.url;
      } else {
        cells[fid] = coerceImportedCellValue(rowVals[colIdx] ?? '', f.type);
      }
    });
    records[rid] = {
      id: rid,
      autoNumber: idx + 1,
      createdTime: now,
      lastModifiedTime: now,
      createdBy: '文件导入',
      lastModifiedBy: '文件导入',
      cells,
    };
    recordOrder.push(rid);
  });

  const gridViewId = `vw_grid_${generateRandomId(4)}`;
  const views: IBaseTable['views'] = {
    [gridViewId]: { id: gridViewId, name: '表格视图', type: 'grid' },
  };
  const viewOrder = [gridViewId];

  const selectField = Object.values(fields).find((f) => f.type === 'singleSelect');
  if (selectField) {
    const kanbanViewId = `vw_kanban_${generateRandomId(4)}`;
    views[kanbanViewId] = {
      id: kanbanViewId,
      name: '看板视图',
      type: 'kanban',
      kanbanGroupFieldId: selectField.id,
    };
    viewOrder.push(kanbanViewId);
  }

  return {
    id: tableId,
    name: tableName,
    primaryFieldId: fieldOrder[0],
    fieldOrder,
    fields,
    recordOrder,
    records,
    viewOrder,
    views,
    activeViewId: gridViewId,
    nextAutoNumber: recordOrder.length + 1,
  };
}

export function importCsvToBaseTable(
  csvText: string,
  options?: IImportCsvToTableOptions
): IBaseTable {
  const delimiter =
    options?.delimiter ??
    (csvText.includes('\t') && !csvText.includes(',') ? '\t' : ',');
  const rows = parseDelimitedText(csvText, delimiter);
  return buildBaseTableFromGridRows(rows, {
    tableId: options?.tableId,
    tableName: options?.tableName,
  });
}
