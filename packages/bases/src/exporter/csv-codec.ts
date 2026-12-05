import { generateRandomId } from '@univerjs/core';
import { queryBaseTableView } from '../engine/base-query-engine';
import {
  BASE_SELECT_PALETTE,
  type BaseCellValue,
  type BaseFieldType,
  type IBaseField,
  type IBaseRecord,
  type IBaseSelectOption,
  type IBaseTable,
  type IBaseUnitData,
} from '../types/base-data';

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

  if (
    nonEmpty.every(
      (v) =>
        /^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[T\s]\d{1,2}:\d{2}(?::\d{2})?)?$/.test(v) &&
        !Number.isNaN(Date.parse(v.replace(/\//g, '-')))
    )
  ) {
    return { type: 'date' };
  }

  if (nonEmpty.every((v) => /^https?:\/\/\S+$/i.test(v))) {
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
  if (type === 'number' || type === 'currency' || type === 'percent' || type === 'rating') {
    const n = Number(trimmed);
    return Number.isFinite(n) ? n : trimmed;
  }
  if (type === 'date') {
    return trimmed.replace(/\//g, '-');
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

export function buildBaseTableFromGridRows(
  gridRows: string[][],
  options?: { tableId?: string; tableName?: string }
): IBaseTable {
  const tableId = options?.tableId || `tbl_${generateRandomId(6)}`;
  const tableName = options?.tableName?.trim() || '导入数据表';

  const headerRow = gridRows[0] ?? ['标题'];
  const dataRows = gridRows.slice(1).filter((r) => r.some((c) => c.trim() !== ''));
  const colCount = Math.max(
    1,
    headerRow.length,
    ...dataRows.map((r) => r.length)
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

    const samples = dataRows.map((r) => r[c] ?? '');
    const inferred = c === 0 ? { type: 'text' as BaseFieldType } : inferFieldFromColumnSamples(samples);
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

  dataRows.forEach((rowVals, idx) => {
    const rid = `rec_${idx + 1}_${generateRandomId(4)}`;
    const cells: Record<string, BaseCellValue> = {};
    fieldOrder.forEach((fid, colIdx) => {
      const f = fields[fid];
      cells[fid] = coerceImportedCellValue(rowVals[colIdx] ?? '', f.type);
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
