import type {
  BaseCellValue,
  BaseFilterConjunction,
  BaseSummaryType,
  IBaseColorRule,
  IBaseDashboardWidget,
  IBaseField,
  IBaseFilterRule,
  IBaseGroupRule,
  IBaseRecord,
  IBaseSortRule,
  IBaseTable,
  IBaseUnitData,
  IBaseView,
} from '../types/base-data';
import {
  formatBaseCellValue,
  isCellValueEmpty,
  normalizeLinkIds,
  resolveBaseCellValue,
  roundToPrecision,
  toNumericValue,
} from './base-formula-engine';

export interface IBaseEvaluatedRow {
  recordId: string;
  rowIndex: number;
  record: IBaseRecord;
  values: Record<string, BaseCellValue>;
  displayValues: Record<string, string>;
  rowColor?: string;
}

export interface IBaseGroupNode {
  key: string;
  fieldId: string;
  fieldName: string;
  value: string;
  label: string;
  color?: string;
  depth: number;
  count: number;
  collapsed: boolean;
  rows: IBaseEvaluatedRow[];
  children: IBaseGroupNode[];
  summaryByField: Record<string, number | string | null>;
}

export interface IBaseViewQueryOverrides {
  filters?: IBaseFilterRule[];
  filterConjunction?: BaseFilterConjunction;
  sorts?: IBaseSortRule[];
  groups?: IBaseGroupRule[];
  colorRules?: IBaseColorRule[];
  searchQuery?: string;
  summaryConfig?: Record<string, BaseSummaryType>;
}

export interface IBaseViewQueryResult {
  table: IBaseTable;
  view: IBaseView;
  visibleFields: IBaseField[];
  allFields: IBaseField[];
  rows: IBaseEvaluatedRow[];
  groups: IBaseGroupNode[];
  summaryByField: Record<string, number | string | null>;
  rowColors: Record<string, string>;
  totalRecordCount: number;
  filteredRecordCount: number;
}

export interface IBaseDashboardSeriesItem {
  key: string;
  label: string;
  value: number;
  count: number;
  color: string;
  percent: number;
}

export interface IBaseDashboardWidgetResult {
  widgetId: string;
  title: string;
  type: IBaseDashboardWidget['type'];
  totalValue: number;
  formattedTotal: string;
  recordCount: number;
  series: IBaseDashboardSeriesItem[];
}

export interface IBaseGanttTaskItem {
  recordId: string;
  title: string;
  rowIndex: number;
  startDate: string;
  endDate: string;
  startMs: number;
  endMs: number;
  startOffsetDays: number;
  durationDays: number;
  isMilestone: boolean;
  progress: number;
  color: string;
  predecessorIds: string[];
  row: IBaseEvaluatedRow;
}

export interface IBaseGanttDependencyEdge {
  id: string;
  fromRecordId: string;
  toRecordId: string;
  fromRowIndex: number;
  toRowIndex: number;
  fromEndOffsetDays: number;
  toStartOffsetDays: number;
}

export interface IBaseGanttLayoutResult {
  tasks: IBaseGanttTaskItem[];
  dependencies: IBaseGanttDependencyEdge[];
  rangeStartDate: string;
  rangeEndDate: string;
  rangeStartMs: number;
  totalDays: number;
}

const CHART_PALETTE = [
  '#2563eb',
  '#059669',
  '#d97706',
  '#7c3aed',
  '#db2777',
  '#0891b2',
  '#4f46e5',
  '#dc2626',
];

function parseDateComparable(val: unknown): number | null {
  if (typeof val !== 'string' || !val.trim()) return null;
  if (!/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(val.trim())) return null;
  const ts = Date.parse(val.trim().replace(/\//g, '-'));
  return Number.isNaN(ts) ? null : ts;
}

export function matchesBaseFilterRule(
  rule: IBaseFilterRule,
  field: IBaseField | undefined,
  rawVal: BaseCellValue,
  displayVal: string
): boolean {
  if (!field) return true;
  const { operator, value: filterVal } = rule;

  const empty =
    field.type === 'checkbox'
      ? !rawVal
      : isCellValueEmpty(rawVal) && displayVal.trim() === '';

  if (operator === 'isEmpty') return empty;
  if (operator === 'isNotEmpty') return !empty;

  const targetStr = filterVal === null || filterVal === undefined ? '' : String(filterVal).trim();
  const targetLower = targetStr.toLowerCase();
  const dispLower = displayVal.toLowerCase();

  if (field.type === 'checkbox') {
    const boolVal = Boolean(rawVal);
    const targetBool =
      typeof filterVal === 'boolean'
        ? filterVal
        : targetLower === 'true' || targetLower === '1' || targetLower === '已勾选' || targetLower === '是';
    return operator === 'isNot' ? boolVal !== targetBool : boolVal === targetBool;
  }

  if (operator === 'contains') {
    if (!targetLower) return true;
    if (Array.isArray(rawVal)) {
      const hit = rawVal.some((item) => {
        const s = item && typeof item === 'object' && 'name' in item ? String(item.name) : String(item);
        return s.toLowerCase().includes(targetLower);
      });
      if (hit) return true;
    }
    return dispLower.includes(targetLower);
  }

  if (operator === 'notContains') {
    if (!targetLower) return true;
    return !matchesBaseFilterRule({ ...rule, operator: 'contains' }, field, rawVal, displayVal);
  }

  // Numeric & Date comparisons
  const cellNum =
    field.type === 'date' || field.type === 'createdTime' || field.type === 'lastModifiedTime'
      ? parseDateComparable(rawVal ?? displayVal)
      : toNumericValue(rawVal);
  const filterNum =
    field.type === 'date' || field.type === 'createdTime' || field.type === 'lastModifiedTime'
      ? parseDateComparable(filterVal)
      : toNumericValue(filterVal);

  if (operator === 'gt' || operator === 'gte' || operator === 'lt' || operator === 'lte') {
    if (cellNum !== null && filterNum !== null) {
      if (operator === 'gt') return cellNum > filterNum;
      if (operator === 'gte') return cellNum >= filterNum;
      if (operator === 'lt') return cellNum < filterNum;
      return cellNum <= filterNum;
    }
    if (operator === 'gt') return displayVal > targetStr;
    if (operator === 'gte') return displayVal >= targetStr;
    if (operator === 'lt') return displayVal < targetStr;
    return displayVal <= targetStr;
  }

  // 'is' / 'isNot'
  let isMatch = false;
  if (cellNum !== null && filterNum !== null && field.type !== 'singleSelect' && field.type !== 'text' && field.type !== 'phone') {
    isMatch = Math.abs(cellNum - filterNum) < 1e-9;
  } else if (field.type === 'singleSelect') {
    const rawStr = rawVal === null || rawVal === undefined ? '' : String(rawVal);
    isMatch =
      rawStr === targetStr ||
      dispLower === targetLower;
  } else if (Array.isArray(rawVal)) {
    isMatch =
      dispLower === targetLower ||
      rawVal.some((item) => {
        const s = item && typeof item === 'object' && 'name' in item ? String(item.name) : String(item);
        const id = item && typeof item === 'object' && 'id' in item ? String(item.id) : '';
        return s.toLowerCase() === targetLower || id === targetStr;
      });
  } else {
    const rawStr = rawVal === null || rawVal === undefined ? '' : String(rawVal);
    isMatch = rawStr.toLowerCase() === targetLower || dispLower === targetLower;
  }

  return operator === 'isNot' ? !isMatch : isMatch;
}

function compareEvaluatedRows(
  a: IBaseEvaluatedRow,
  b: IBaseEvaluatedRow,
  sorts: IBaseSortRule[],
  table: IBaseTable
): number {
  for (const sort of sorts) {
    const field = table.fields[sort.fieldId];
    if (!field) continue;
    const mult = sort.direction === 'desc' ? -1 : 1;
    const va = a.values[field.id];
    const vb = b.values[field.id];
    const emptyA = isCellValueEmpty(va);
    const emptyB = isCellValueEmpty(vb);
    if (emptyA && emptyB) continue;
    if (emptyA) return 1; // Always push empty values to end
    if (emptyB) return -1;

    if (field.type === 'singleSelect' && field.config?.options?.length) {
      const opts = field.config.options;
      const idxA = opts.findIndex((o) => o.id === va || o.name === va || o.name === a.displayValues[field.id]);
      const idxB = opts.findIndex((o) => o.id === vb || o.name === vb || o.name === b.displayValues[field.id]);
      if (idxA !== idxB && idxA >= 0 && idxB >= 0) {
        return (idxA - idxB) * mult;
      }
    }

    if (field.type === 'date' || field.type === 'createdTime' || field.type === 'lastModifiedTime') {
      const da = parseDateComparable(va ?? a.displayValues[field.id]);
      const db = parseDateComparable(vb ?? b.displayValues[field.id]);
      if (da !== null && db !== null && da !== db) {
        return (da - db) * mult;
      }
    }

    const na = toNumericValue(va);
    const nb = toNumericValue(vb);
    if (na !== null && nb !== null && typeof va !== 'string') {
      if (Math.abs(na - nb) > 1e-9) {
        return (na - nb) * mult;
      }
      continue;
    }
    if (
      (field.type === 'number' ||
        field.type === 'currency' ||
        field.type === 'percent' ||
        field.type === 'rating' ||
        field.type === 'duration' ||
        field.type === 'autoNumber' ||
        field.type === 'count' ||
        field.type === 'rollup' ||
        field.type === 'formula') &&
      na !== null &&
      nb !== null
    ) {
      if (Math.abs(na - nb) > 1e-9) {
        return (na - nb) * mult;
      }
      continue;
    }

    const sa = a.displayValues[field.id] ?? '';
    const sb = b.displayValues[field.id] ?? '';
    const cmp = sa.localeCompare(sb, 'zh-CN');
    if (cmp !== 0) return cmp * mult;
  }
  return a.rowIndex - b.rowIndex;
}

export function computeFieldSummary(
  rows: IBaseEvaluatedRow[],
  field: IBaseField,
  summaryType: BaseSummaryType
): number | string | null {
  if (summaryType === 'none') return null;
  const total = rows.length;
  if (summaryType === 'count') return total;

  let filledCount = 0;
  const nums: number[] = [];
  for (const row of rows) {
    const v = row.values[field.id];
    const filled = field.type === 'checkbox' ? Boolean(v) : !isCellValueEmpty(v);
    if (filled) filledCount++;
    const n = toNumericValue(v);
    if (n !== null && !isCellValueEmpty(v)) {
      nums.push(n);
    }
  }

  switch (summaryType) {
    case 'empty':
      return total - filledCount;
    case 'filled':
      return filledCount;
    case 'percentFilled':
      return total === 0 ? '0%' : `${roundToPrecision((filledCount / total) * 100, 1)}%`;
    case 'sum':
      return roundToPrecision(
        nums.reduce((acc, n) => acc + n, 0),
        field.config?.precision ?? 2
      );
    case 'avg':
      return nums.length === 0
        ? 0
        : roundToPrecision(
            nums.reduce((acc, n) => acc + n, 0) / nums.length,
            field.config?.precision ?? 2
          );
    case 'min':
      return nums.length === 0 ? null : roundToPrecision(Math.min(...nums), field.config?.precision);
    case 'max':
      return nums.length === 0 ? null : roundToPrecision(Math.max(...nums), field.config?.precision);
    default:
      return null;
  }
}

function computeSummariesMap(
  rows: IBaseEvaluatedRow[],
  fields: IBaseField[],
  summaryConfig?: Record<string, BaseSummaryType>
): Record<string, number | string | null> {
  const out: Record<string, number | string | null> = {};
  for (const field of fields) {
    const defaultMode: BaseSummaryType =
      field.isPrimary
        ? 'count'
        : field.type === 'currency' || field.type === 'number' || field.type === 'rollup' || field.type === 'count'
          ? 'sum'
          : field.type === 'percent' || field.type === 'rating'
            ? 'avg'
            : 'none';
    const mode = summaryConfig?.[field.id] ?? defaultMode;
    out[field.id] = computeFieldSummary(rows, field, mode);
  }
  return out;
}

function buildGroupTree(
  rows: IBaseEvaluatedRow[],
  groupRules: IBaseGroupRule[],
  depth: number,
  table: IBaseTable,
  visibleFields: IBaseField[],
  summaryConfig: Record<string, BaseSummaryType> | undefined,
  parentKey: string
): IBaseGroupNode[] {
  if (depth >= groupRules.length) return [];
  const rule = groupRules[depth];
  const field = table.fields[rule.fieldId];
  if (!field) {
    return buildGroupTree(rows, groupRules, depth + 1, table, visibleFields, summaryConfig, parentKey);
  }

  const buckets = new Map<string, { label: string; color?: string; rows: IBaseEvaluatedRow[] }>();

  for (const row of rows) {
    const rawVal = row.values[field.id];
    const dispVal = row.displayValues[field.id] || '未分组';
    let keyVal = dispVal;
    let color: string | undefined;

    if (field.type === 'singleSelect') {
      const opt = field.config?.options?.find((o) => o.id === rawVal || o.name === rawVal || o.name === dispVal);
      if (opt) {
        keyVal = opt.name;
        color = opt.color;
      }
    } else if (field.type === 'checkbox') {
      keyVal = rawVal ? '已勾选' : '未勾选';
    }

    const bucket = buckets.get(keyVal);
    if (bucket) {
      bucket.rows.push(row);
    } else {
      buckets.set(keyVal, { label: keyVal, color, rows: [row] });
    }
  }

  const entries = Array.from(buckets.entries());
  const dir = rule.direction === 'desc' ? -1 : 1;

  entries.sort(([ka], [kb]) => {
    if (ka === '未分组') return 1;
    if (kb === '未分组') return -1;
    if (field.type === 'singleSelect' && field.config?.options?.length) {
      const ia = field.config.options.findIndex((o) => o.name === ka || o.id === ka);
      const ib = field.config.options.findIndex((o) => o.name === kb || o.id === kb);
      if (ia >= 0 && ib >= 0 && ia !== ib) return (ia - ib) * dir;
    }
    return ka.localeCompare(kb, 'zh-CN') * dir;
  });

  const collapsedSet = new Set(rule.collapsedValues ?? []);
  return entries.map(([valKey, bucket]) => {
    const fullKey = parentKey ? `${parentKey}::${field.id}:${valKey}` : `${field.id}:${valKey}`;
    const children =
      depth + 1 < groupRules.length
        ? buildGroupTree(
            bucket.rows,
            groupRules,
            depth + 1,
            table,
            visibleFields,
            summaryConfig,
            fullKey
          )
        : [];
    return {
      key: fullKey,
      fieldId: field.id,
      fieldName: field.name,
      value: valKey,
      label: bucket.label,
      color: bucket.color,
      depth,
      count: bucket.rows.length,
      collapsed: collapsedSet.has(valKey),
      rows: bucket.rows,
      children,
      summaryByField: computeSummariesMap(bucket.rows, visibleFields, summaryConfig),
    };
  });
}

export function queryBaseTableView(
  unitData: IBaseUnitData,
  tableId?: string,
  viewId?: string,
  overrides?: IBaseViewQueryOverrides
): IBaseViewQueryResult {
  const resolvedTableId = tableId || unitData.activeTableId || unitData.tableOrder[0];
  const table = unitData.tables[resolvedTableId];
  if (!table) {
    throw new Error(`[UniverBases] Table "${resolvedTableId}" does not exist.`);
  }

  const resolvedViewId = viewId || table.activeViewId || table.viewOrder[0];
  const view: IBaseView =
    table.views[resolvedViewId] ??
    table.views[table.viewOrder[0]] ?? {
      id: 'default-grid',
      name: '表格视图',
      type: 'grid',
    };

  const allFields: IBaseField[] = table.fieldOrder
    .map((fid) => table.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));

  const hiddenSet = new Set(view.hiddenFieldIds ?? []);
  const visibleFields = allFields.filter((f) => !f.hidden && !hiddenSet.has(f.id));

  const filters = overrides?.filters ?? view.filters ?? [];
  const conjunction: BaseFilterConjunction =
    overrides?.filterConjunction ?? view.filterConjunction ?? 'and';
  const sorts = overrides?.sorts ?? view.sorts ?? [];
  const groups = overrides?.groups ?? view.groups ?? [];
  const colorRules = overrides?.colorRules ?? view.colorRules ?? [];
  const searchQuery = (overrides?.searchQuery ?? view.searchQuery ?? '').trim().toLowerCase();
  const summaryConfig = overrides?.summaryConfig ?? view.summaryConfig;

  const totalRecordCount = table.recordOrder.length;
  const evaluatedRows: IBaseEvaluatedRow[] = [];
  const rowColors: Record<string, string> = {};

  table.recordOrder.forEach((recId, idx) => {
    const record = table.records[recId];
    if (!record) return;

    const values: Record<string, BaseCellValue> = {};
    const displayValues: Record<string, string> = {};
    for (const field of allFields) {
      const val = resolveBaseCellValue(unitData, table.id, record, field);
      values[field.id] = val;
      displayValues[field.id] = formatBaseCellValue(unitData, table.id, field, val);
    }

    // 1. Filter rules
    if (filters.length > 0) {
      const outcomes = filters.map((rule) =>
        matchesBaseFilterRule(
          rule,
          table.fields[rule.fieldId],
          values[rule.fieldId],
          displayValues[rule.fieldId] ?? ''
        )
      );
      const passed =
        conjunction === 'or' ? outcomes.some(Boolean) : outcomes.every(Boolean);
      if (!passed) return;
    }

    // 2. Full-text search
    if (searchQuery) {
      const hit = allFields.some((f) =>
        (displayValues[f.id] ?? '').toLowerCase().includes(searchQuery)
      );
      if (!hit) return;
    }

    // 3. Conditional row coloring
    let matchedColor: string | undefined;
    for (const colorRule of colorRules) {
      const cField = table.fields[colorRule.fieldId];
      if (
        cField &&
        matchesBaseFilterRule(
          {
            id: colorRule.id,
            fieldId: colorRule.fieldId,
            operator: colorRule.operator,
            value: colorRule.value,
          },
          cField,
          values[colorRule.fieldId],
          displayValues[colorRule.fieldId] ?? ''
        )
      ) {
        matchedColor = colorRule.color;
        break;
      }
    }
    if (matchedColor) {
      rowColors[record.id] = matchedColor;
    }

    evaluatedRows.push({
      recordId: record.id,
      rowIndex: idx,
      record,
      values,
      displayValues,
      rowColor: matchedColor,
    });
  });

  // 4. Multi-column sorting
  if (sorts.length > 0) {
    evaluatedRows.sort((a, b) => compareEvaluatedRows(a, b, sorts, table));
  }

  // 5. Hierarchical grouping
  const groupTree =
    groups.length > 0
      ? buildGroupTree(evaluatedRows, groups, 0, table, visibleFields, summaryConfig, '')
      : [];

  // 6. Column summary aggregations
  const summaryByField = computeSummariesMap(evaluatedRows, visibleFields, summaryConfig);

  return {
    table,
    view,
    visibleFields,
    allFields,
    rows: evaluatedRows,
    groups: groupTree,
    summaryByField,
    rowColors,
    totalRecordCount,
    filteredRecordCount: evaluatedRows.length,
  };
}

export function computeBaseDashboardWidget(
  unitData: IBaseUnitData,
  widget: IBaseDashboardWidget
): IBaseDashboardWidgetResult {
  const table = unitData.tables[widget.tableId] ?? unitData.tables[unitData.activeTableId];
  if (!table) {
    return {
      widgetId: widget.id,
      title: widget.title,
      type: widget.type,
      totalValue: 0,
      formattedTotal: '0',
      recordCount: 0,
      series: [],
    };
  }

  const query = queryBaseTableView(unitData, table.id);
  const groupField = widget.groupByFieldId ? table.fields[widget.groupByFieldId] : undefined;
  const valueField = widget.valueFieldId ? table.fields[widget.valueFieldId] : undefined;

  const aggregateNums = (nums: number[], count: number): number => {
    switch (widget.aggregation) {
      case 'count':
        return count;
      case 'sum':
        return roundToPrecision(
          nums.reduce((a, b) => a + b, 0),
          2
        );
      case 'avg':
        return nums.length
          ? roundToPrecision(nums.reduce((a, b) => a + b, 0) / nums.length, 2)
          : 0;
      case 'min':
        return nums.length ? roundToPrecision(Math.min(...nums), 2) : 0;
      case 'max':
        return nums.length ? roundToPrecision(Math.max(...nums), 2) : 0;
      default:
        return count;
    }
  };

  const allNums: number[] = [];
  for (const row of query.rows) {
    if (valueField) {
      const n = toNumericValue(row.values[valueField.id]);
      if (n !== null) allNums.push(n);
    }
  }
  const overallValue = aggregateNums(allNums, query.rows.length);

  const buckets = new Map<string, { label: string; color?: string; count: number; nums: number[] }>();
  if (groupField) {
    for (const row of query.rows) {
      const rawVal = row.values[groupField.id];
      const disp = row.displayValues[groupField.id] || '未分类';
      let keys: Array<{ key: string; label: string; color?: string }> = [];

      if (groupField.type === 'multiSelect' && Array.isArray(rawVal) && rawVal.length > 0) {
        keys = rawVal.map((v) => {
          const opt = groupField.config?.options?.find((o) => o.id === v || o.name === v);
          return { key: opt?.name ?? String(v), label: opt?.name ?? String(v), color: opt?.color };
        });
      } else if (groupField.type === 'singleSelect') {
        const opt = groupField.config?.options?.find(
          (o) => o.id === rawVal || o.name === rawVal || o.name === disp
        );
        keys = [{ key: opt?.name ?? disp, label: opt?.name ?? disp, color: opt?.color }];
      } else {
        keys = [{ key: disp, label: disp }];
      }

      const numVal = valueField ? toNumericValue(row.values[valueField.id]) : null;
      for (const item of keys) {
        const existing = buckets.get(item.key);
        if (existing) {
          existing.count += 1;
          if (numVal !== null) existing.nums.push(numVal);
        } else {
          buckets.set(item.key, {
            label: item.label,
            color: item.color,
            count: 1,
            nums: numVal !== null ? [numVal] : [],
          });
        }
      }
    }
  } else {
    buckets.set(table.name, {
      label: table.name,
      color: widget.color ?? CHART_PALETTE[0],
      count: query.rows.length,
      nums: allNums,
    });
  }

  const rawSeries = Array.from(buckets.entries()).map(([key, b], idx) => {
    const val = aggregateNums(b.nums, b.count);
    return {
      key,
      label: b.label,
      value: val,
      count: b.count,
      color: b.color ?? widget.color ?? CHART_PALETTE[idx % CHART_PALETTE.length],
      percent: 0,
    };
  });

  const seriesSum = rawSeries.reduce((acc, s) => acc + Math.max(0, s.value), 0);
  const series: IBaseDashboardSeriesItem[] = rawSeries.map((s) => ({
    ...s,
    percent: seriesSum > 0 ? roundToPrecision((Math.max(0, s.value) / seriesSum) * 100, 1) : 0,
  }));

  let formattedTotal = String(overallValue);
  if (widget.aggregation !== 'count' && valueField) {
    formattedTotal = formatBaseCellValue(unitData, table.id, valueField, overallValue);
  } else if (overallValue >= 1000) {
    formattedTotal = overallValue.toLocaleString('en-US');
  }

  return {
    widgetId: widget.id,
    title: widget.title,
    type: widget.type,
    totalValue: overallValue,
    formattedTotal,
    recordCount: query.rows.length,
    series,
  };
}

export function computeBaseGanttTasks(
  unitData: IBaseUnitData,
  tableId?: string,
  viewId?: string
): IBaseGanttLayoutResult {
  const query = queryBaseTableView(unitData, tableId, viewId);
  const { table, view, rows } = query;

  const dateFields = query.allFields.filter((f) => f.type === 'date');
  const startFieldId = view.ganttStartDateFieldId ?? dateFields[0]?.id;
  const endFieldId = view.ganttEndDateFieldId ?? dateFields[1]?.id ?? startFieldId;
  const progressFieldId =
    view.ganttProgressFieldId ??
    query.allFields.find((f) => f.type === 'percent' || f.name.includes('进度'))?.id;
  const depFieldId =
    view.ganttDependencyFieldId ??
    query.allFields.find(
      (f) => f.type === 'link' && f.config?.linkedTableId === table.id
    )?.id;
  const statusField = query.allFields.find((f) => f.type === 'singleSelect');
  const primaryField = table.fields[table.primaryFieldId] ?? query.allFields[0];

  const DAY_MS = 86400000;
  const parseDayUtc = (str: string): number | null => {
    const m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/.exec(str.trim());
    if (!m) return null;
    return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  };
  const formatDayUtc = (ms: number): string => new Date(ms).toISOString().slice(0, 10);

  const todayMs = parseDayUtc(new Date().toISOString().slice(0, 10)) ?? Date.UTC(2026, 0, 1);

  interface IRawTask {
    row: IBaseEvaluatedRow;
    title: string;
    startMs: number;
    endMs: number;
    startDate: string;
    endDate: string;
    isMilestone: boolean;
    progress: number;
    color: string;
    predecessorIds: string[];
  }

  const rawTasks: IRawTask[] = rows.map((row, idx) => {
    const sRaw = startFieldId ? String(row.values[startFieldId] ?? '') : '';
    const eRaw = endFieldId ? String(row.values[endFieldId] ?? '') : '';
    const parsedStart = parseDayUtc(sRaw);
    const parsedEnd = parseDayUtc(eRaw);

    const startMs = parsedStart ?? parsedEnd ?? todayMs + idx * 2 * DAY_MS;
    const rawEndMs = parsedEnd ?? parsedStart ?? startMs + 3 * DAY_MS;
    const endMs = Math.max(startMs, rawEndMs);

    const isMilestone = Boolean(
      (parsedStart !== null && parsedEnd !== null && parsedStart === parsedEnd) ||
      (sRaw && eRaw && sRaw.slice(0, 10) === eRaw.slice(0, 10))
    );

    const rawProg = progressFieldId ? toNumericValue(row.values[progressFieldId]) : null;
    const progress = rawProg !== null ? Math.max(0, Math.min(100, rawProg)) : 0;

    let color = row.rowColor ? '#2563eb' : CHART_PALETTE[idx % CHART_PALETTE.length];
    if (statusField) {
      const sVal = row.values[statusField.id];
      const opt = statusField.config?.options?.find(
        (o) => o.id === sVal || o.name === sVal || o.name === row.displayValues[statusField.id]
      );
      if (opt?.color) color = opt.color;
    }

    const predecessorIds = depFieldId ? normalizeLinkIds(row.values[depFieldId]) : [];
    const title =
      (primaryField ? row.displayValues[primaryField.id] : '') || row.recordId;

    return {
      row,
      title,
      startMs,
      endMs,
      startDate: formatDayUtc(startMs),
      endDate: formatDayUtc(endMs),
      isMilestone,
      progress,
      color,
      predecessorIds,
    };
  });

  let minMs = rawTasks.length ? Math.min(...rawTasks.map((t) => t.startMs)) : todayMs;
  let maxMs = rawTasks.length ? Math.max(...rawTasks.map((t) => t.endMs)) : todayMs + 14 * DAY_MS;
  minMs -= 2 * DAY_MS;
  maxMs += 4 * DAY_MS;
  const totalDays = Math.max(14, Math.round((maxMs - minMs) / DAY_MS) + 1);

  const tasks: IBaseGanttTaskItem[] = rawTasks.map((t, rowIndex) => {
    const startOffsetDays = Math.round((t.startMs - minMs) / DAY_MS);
    const durationDays = t.isMilestone
      ? 1
      : Math.max(1, Math.round((t.endMs - t.startMs) / DAY_MS) + 1);
    return {
      recordId: t.row.recordId,
      title: t.title,
      rowIndex,
      startDate: t.startDate,
      endDate: t.endDate,
      startMs: t.startMs,
      endMs: t.endMs,
      startOffsetDays,
      durationDays,
      isMilestone: t.isMilestone,
      progress: t.progress,
      color: t.color,
      predecessorIds: t.predecessorIds,
      row: t.row,
    };
  });

  const taskById = new Map(tasks.map((t) => [t.recordId, t]));
  const dependencies: IBaseGanttDependencyEdge[] = [];
  for (const succ of tasks) {
    for (const predId of succ.predecessorIds) {
      const pred = taskById.get(predId);
      if (!pred || pred.recordId === succ.recordId) continue;
      dependencies.push({
        id: `${pred.recordId}->${succ.recordId}`,
        fromRecordId: pred.recordId,
        toRecordId: succ.recordId,
        fromRowIndex: pred.rowIndex,
        toRowIndex: succ.rowIndex,
        fromEndOffsetDays: pred.startOffsetDays + (pred.isMilestone ? 0.5 : pred.durationDays),
        toStartOffsetDays: succ.startOffsetDays,
      });
    }
  }

  return {
    tasks,
    dependencies,
    rangeStartDate: formatDayUtc(minMs),
    rangeEndDate: formatDayUtc(minMs + (totalDays - 1) * DAY_MS),
    rangeStartMs: minMs,
    totalDays,
  };
}
