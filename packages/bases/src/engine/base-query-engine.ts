import type {
  BaseCellValue,
  BaseConditionalDateMode,
  BaseFilterConjunction,
  BaseSummaryType,
  IBaseColorRule,
  IBaseConditionalColorRule,
  IBaseDashboard,
  IBaseDashboardWidget,
  IBaseDashboardWidgetLayout,
  IBaseDetailLayout,
  IBaseField,
  IBaseFilterRule,
  IBaseFormConfig,
  IBaseFormFieldItem,
  IBaseGanttViewConfig,
  IBaseGroupRule,
  IBasePivotViewConfig,
  IBaseRecord,
  ISortConfig,
  IBaseTable,
  IBaseUnitData,
  IBaseView,
} from '../types/base-data';
import {
  evaluateBaseAggregateFormula,
  formatBaseCellValue,
  getLinkTargetTableId,
  isCellValueEmpty,
  isRelationalLinkField,
  normalizeLinkIds,
  parseBaseDateToUtcMs,
  resolveBaseCellValue,
  roundToPrecision,
  toNumericValue,
} from './base-formula-engine';
import {
  computeBasePivotView,
  type IBasePivotComputedResult,
} from './base-pivot-engine';

export * from './base-pivot-engine';

export interface IBaseEvaluatedRow {
  recordId: string;
  rowIndex: number;
  record: IBaseRecord;
  values: Record<string, BaseCellValue>;
  displayValues: Record<string, string>;
  rowColor?: string;
  cellColors?: Record<string, string>;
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
  sorts?: ISortConfig[];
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
  cellColors?: Record<string, Record<string, string>>;
  columnColors?: Record<string, string>;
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

export interface IBaseDashboardScatterPoint {
  recordId: string;
  label: string;
  x: number;
  y: number;
  color: string;
}

export interface IBaseDashboardFilterOption {
  value: string;
  label: string;
  count: number;
  color?: string;
}

export interface IBaseDashboardWidgetResult {
  widgetId: string;
  title: string;
  type: IBaseDashboardWidget['type'];
  layout: IBaseDashboardWidgetLayout;
  totalValue: number;
  formattedTotal: string;
  recordCount: number;
  series: IBaseDashboardSeriesItem[];
  scatterPoints?: IBaseDashboardScatterPoint[];
  pivotResult?: IBasePivotComputedResult;
  chartSvg?: string;
  filterOptions?: IBaseDashboardFilterOption[];
  selectedFilterValue?: string;
  markdownContent?: string;
  renderedHtml?: string;
  imageUrl?: string;
  objectFit?: 'contain' | 'cover';
  formulaExpression?: string;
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
  planStartDate?: string;
  planEndDate?: string;
  planStartMs?: number;
  planEndMs?: number;
  planStartOffsetDays?: number;
  planDurationDays?: number;
  startVarianceDays?: number;
  endVarianceDays?: number;
  planColor?: string;
  remainingColor?: string;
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

function isDateLikeField(field: IBaseField): boolean {
  return (
    field.type === 'date' ||
    field.type === 'createdTime' ||
    field.type === 'createdAt' ||
    field.type === 'lastModifiedTime' ||
    field.type === 'updatedAt'
  );
}

function parseDateComparable(val: unknown): number | null {
  return parseBaseDateToUtcMs(val);
}

function matchesDateMode(cellMs: number | null, dateMode: BaseConditionalDateMode, nowMs: number = Date.now()): boolean {
  if (cellMs === null) return false;
  const DAY_MS = 86400000;
  const nowDate = new Date(nowMs);
  const todayStart = Date.UTC(nowDate.getUTCFullYear(), nowDate.getUTCMonth(), nowDate.getUTCDate());
  const cellDate = new Date(cellMs);
  const cellDay = Date.UTC(cellDate.getUTCFullYear(), cellDate.getUTCMonth(), cellDate.getUTCDate());

  switch (dateMode) {
    case 'today':
      return cellDay === todayStart;
    case 'tomorrow':
      return cellDay === todayStart + DAY_MS;
    case 'yesterday':
      return cellDay === todayStart - DAY_MS;
    case 'thisWeek': {
      const dow = (nowDate.getUTCDay() + 6) % 7; // Monday = 0
      const weekStart = todayStart - dow * DAY_MS;
      return cellDay >= weekStart && cellDay < weekStart + 7 * DAY_MS;
    }
    case 'lastWeek': {
      const dow = (nowDate.getUTCDay() + 6) % 7;
      const thisWeekStart = todayStart - dow * DAY_MS;
      return cellDay >= thisWeekStart - 7 * DAY_MS && cellDay < thisWeekStart;
    }
    case 'thisMonth':
      return (
        cellDate.getUTCFullYear() === nowDate.getUTCFullYear() &&
        cellDate.getUTCMonth() === nowDate.getUTCMonth()
      );
    case 'lastMonth': {
      const y = nowDate.getUTCMonth() === 0 ? nowDate.getUTCFullYear() - 1 : nowDate.getUTCFullYear();
      const m = nowDate.getUTCMonth() === 0 ? 11 : nowDate.getUTCMonth() - 1;
      return cellDate.getUTCFullYear() === y && cellDate.getUTCMonth() === m;
    }
    case 'past7':
      return cellDay >= todayStart - 7 * DAY_MS && cellDay <= todayStart;
    case 'next7':
      return cellDay >= todayStart && cellDay <= todayStart + 7 * DAY_MS;
    case 'past30':
      return cellDay >= todayStart - 30 * DAY_MS && cellDay <= todayStart;
    case 'next30':
      return cellDay >= todayStart && cellDay <= todayStart + 30 * DAY_MS;
    default:
      return false;
  }
}

export function matchesBaseFilterRule(
  rule: IBaseFilterRule,
  field: IBaseField | undefined,
  rawVal: BaseCellValue,
  displayVal: string
): boolean {
  if (!field) return true;
  const operator = rule.operator;
  const filterVal = rule.operand !== undefined ? rule.operand : rule.value;

  const empty =
    field.type === 'checkbox'
      ? !rawVal
      : isCellValueEmpty(rawVal) && displayVal.trim() === '';

  if (operator === 'isEmpty') return empty;
  if (operator === 'isNotEmpty') return !empty;

  const condDateMode = (rule as IBaseConditionalColorRule).dateMode;
  if (condDateMode && condDateMode !== 'exact' && isDateLikeField(field)) {
    const cellMs = parseDateComparable(rawVal ?? displayVal);
    const inRange = matchesDateMode(cellMs, condDateMode);
    return operator === 'isNot' ? !inRange : inRange;
  }

  const targetStr = filterVal === null || filterVal === undefined ? '' : String(filterVal).trim();
  const targetLower = targetStr.toLowerCase();
  const dispLower = displayVal.toLowerCase();

  if (field.type === 'checkbox') {
    const boolVal = Boolean(rawVal);
    const targetBool =
      typeof filterVal === 'boolean'
        ? filterVal
        : targetLower === 'true' || targetLower === '1' || targetLower === '已勾选' || targetLower === '是';
    return operator === 'isNot' ? !boolVal === targetBool : boolVal === targetBool;
  }

  if (operator === 'contains') {
    if (!targetLower) return true;
    if (Array.isArray(rawVal)) {
      const hit = rawVal.some((item) => {
        const s = item && typeof item === 'object' && 'name' in item ? String(item.name) : String(item);
        const id = item && typeof item === 'object' && 'id' in item ? String(item.id) : '';
        return s.toLowerCase().includes(targetLower) || id.toLowerCase().includes(targetLower);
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
  const dateLike = isDateLikeField(field);
  const cellNum = dateLike ? parseDateComparable(rawVal ?? displayVal) : toNumericValue(rawVal);
  const filterNum = dateLike ? parseDateComparable(filterVal) : toNumericValue(filterVal);

  const isGt = operator === 'gt' || operator === 'greaterThan' || operator === 'after';
  const isGte = operator === 'gte' || operator === 'greaterThanOrEqual';
  const isLt = operator === 'lt' || operator === 'lessThan' || operator === 'before';
  const isLte = operator === 'lte' || operator === 'lessThanOrEqual';

  if (isGt || isGte || isLt || isLte) {
    if (cellNum !== null && filterNum !== null) {
      if (isGt) return cellNum > filterNum;
      if (isGte) return cellNum >= filterNum;
      if (isLt) return cellNum < filterNum;
      return cellNum <= filterNum;
    }
    if (isGt) return displayVal > targetStr;
    if (isGte) return displayVal >= targetStr;
    if (isLt) return displayVal < targetStr;
    return displayVal <= targetStr;
  }

  // 'is' / 'equals' / 'isNot'
  let isMatch = false;
  if (
    cellNum !== null &&
    filterNum !== null &&
    field.type !== 'singleSelect' &&
    field.type !== 'text' &&
    field.type !== 'phone'
  ) {
    if (dateLike) {
      // Compare UTC calendar day if targetStr is YYYY-MM-DD, otherwise exact ms
      if (typeof filterVal === 'string' && /^\d{4}[-/]\d{1,2}[-/]\d{1,2}$/.test(filterVal.trim())) {
        const d1 = new Date(cellNum);
        const d2 = new Date(filterNum);
        isMatch =
          d1.getUTCFullYear() === d2.getUTCFullYear() &&
          d1.getUTCMonth() === d2.getUTCMonth() &&
          d1.getUTCDate() === d2.getUTCDate();
      } else {
        isMatch = Math.abs(cellNum - filterNum) < 1e-9;
      }
    } else {
      isMatch = Math.abs(cellNum - filterNum) < 1e-9;
    }
  } else if (field.type === 'singleSelect') {
    const rawStr = rawVal === null || rawVal === undefined ? '' : String(rawVal);
    const matchedOpt = field.config?.options?.find(
      (o) => o.id === rawVal || o.name === rawVal || o.name.toLowerCase() === dispLower
    );
    isMatch =
      rawStr === targetStr ||
      rawStr.toLowerCase() === targetLower ||
      dispLower === targetLower ||
      Boolean(
        matchedOpt &&
          (matchedOpt.id === targetStr ||
            matchedOpt.id?.toLowerCase() === targetLower ||
            matchedOpt.name.toLowerCase() === targetLower)
      );
  } else if (Array.isArray(rawVal)) {
    isMatch =
      dispLower === targetLower ||
      rawVal.some((item) => {
        const s = item && typeof item === 'object' && 'name' in item ? String(item.name) : String(item);
        const id = item && typeof item === 'object' && 'id' in item ? String(item.id) : '';
        return s.toLowerCase() === targetLower || id === targetStr;
      });
  } else if (rawVal && typeof rawVal === 'object' && 'url' in rawVal) {
    const linkObj = rawVal as { text?: string; url: string };
    isMatch =
      linkObj.url.toLowerCase() === targetLower ||
      (linkObj.text ?? '').toLowerCase() === targetLower ||
      dispLower === targetLower;
  } else {
    const rawStr = rawVal === null || rawVal === undefined ? '' : String(rawVal);
    isMatch = rawStr.toLowerCase() === targetLower || dispLower === targetLower;
  }

  return operator === 'isNot' ? !isMatch : isMatch;
}

function compareEvaluatedRows(
  a: IBaseEvaluatedRow,
  b: IBaseEvaluatedRow,
  sorts: ISortConfig[],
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

    if (isDateLikeField(field)) {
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
        field.type === 'progress' ||
        field.type === 'rating' ||
        field.type === 'duration' ||
        field.type === 'autoNumber' ||
        field.type === 'numbering' ||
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
          : field.type === 'percent' || field.type === 'progress' || field.type === 'rating'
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

  const orderedFieldIds =
    view.fieldOrder && view.fieldOrder.length > 0
      ? [
          ...view.fieldOrder.filter((fid) => Boolean(table.fields[fid])),
          ...table.fieldOrder.filter((fid) => Boolean(table.fields[fid]) && !view.fieldOrder!.includes(fid)),
        ]
      : table.fieldOrder;

  const allFields: IBaseField[] = orderedFieldIds
    .map((fid) => table.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));

  const hiddenSet = new Set(view.hiddenFieldIds ?? []);
  const visibleFields = allFields.filter((f) => {
    if (f.hidden || hiddenSet.has(f.id)) return false;
    const setting = view.fieldSettings?.[f.id];
    if (setting && (setting.hidden === true || setting.visible === false)) return false;
    return true;
  });

  const snapshotFilterConditions: IBaseFilterRule[] | undefined = view.filter?.conditions
    ? view.filter.conditions.map((c, idx) => ({
        id: c.id ?? `flt_${idx}`,
        fieldId: c.fieldId,
        operator: c.operator,
        value: c.operand !== undefined ? c.operand : c.value,
        operand: c.operand,
      }))
    : undefined;

  const filters = overrides?.filters ?? snapshotFilterConditions ?? view.filters ?? [];
  const conjunction: BaseFilterConjunction =
    overrides?.filterConjunction ?? view.filter?.conjunction ?? view.filterConjunction ?? 'and';
  const sorts = overrides?.sorts ?? view.sort ?? view.sorts ?? [];
  const groups = overrides?.groups ?? view.group ?? view.groups ?? [];
  const viewCondColorRules =
    view.config?.conditionalColoring?.rules ??
    (view.config as { conditionalColorRules?: IBaseConditionalColorRule[] } | undefined)
      ?.conditionalColorRules;
  const colorRules: IBaseConditionalColorRule[] =
    overrides?.colorRules ?? viewCondColorRules ?? view.colorRules ?? [];
  const searchQuery = (overrides?.searchQuery ?? view.searchQuery ?? '').trim().toLowerCase();
  const summaryConfig = overrides?.summaryConfig ?? view.summaryConfig;

  const totalRecordCount = table.recordOrder.length;
  const evaluatedRows: IBaseEvaluatedRow[] = [];
  const rowColors: Record<string, string> = {};
  const cellColors: Record<string, Record<string, string>> = {};
  const columnColors: Record<string, string> = {};

  for (const colorRule of colorRules) {
    if (colorRule.enabled === false) continue;
    if (colorRule.target === 'column' && !columnColors[colorRule.fieldId]) {
      columnColors[colorRule.fieldId] = colorRule.color;
    }
  }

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

    // 3. Conditional row / cell / column coloring
    let matchedColor: string | undefined;
    const rowCellColors: Record<string, string> = {};
    for (const colorRule of colorRules) {
      if (colorRule.enabled === false) continue;
      if (colorRule.target === 'column') continue;
      const cField = table.fields[colorRule.fieldId];
      if (
        cField &&
        matchesBaseFilterRule(
          {
            id: colorRule.id,
            fieldId: colorRule.fieldId,
            operator: colorRule.operator,
            value: colorRule.operand !== undefined ? colorRule.operand : colorRule.value,
            operand: colorRule.operand,
            ...(colorRule.dateMode ? { dateMode: colorRule.dateMode } : {}),
          } as IBaseFilterRule,
          cField,
          values[colorRule.fieldId],
          displayValues[colorRule.fieldId] ?? ''
        )
      ) {
        if (colorRule.target === 'cell') {
          if (!rowCellColors[colorRule.fieldId]) {
            rowCellColors[colorRule.fieldId] = colorRule.color;
          }
        } else if (!matchedColor) {
          matchedColor = colorRule.color;
        }
      }
    }
    if (matchedColor) {
      rowColors[record.id] = matchedColor;
    }
    if (Object.keys(rowCellColors).length > 0) {
      cellColors[record.id] = rowCellColors;
    }

    evaluatedRows.push({
      recordId: record.id,
      rowIndex: idx,
      record,
      values,
      displayValues,
      rowColor: matchedColor,
      ...(Object.keys(rowCellColors).length > 0 ? { cellColors: rowCellColors } : {}),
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
    cellColors,
    columnColors,
    totalRecordCount,
    filteredRecordCount: evaluatedRows.length,
  };
}

export function normalizeBaseDashboardWidgetLayout(
  widget: IBaseDashboardWidget,
  index: number = 0
): IBaseDashboardWidgetLayout {
  if (widget.layout) {
    const colSpan = Math.max(1, Math.min(12, Math.round(widget.layout.columnSpan || 6)));
    const col = Math.max(0, Math.min(12 - colSpan, Math.round(widget.layout.column || 0)));
    const row = Math.max(0, Math.round(widget.layout.row || 0));
    const rowSpan = Math.max(1, Math.round(widget.layout.rowSpan || 4));
    return {
      column: col,
      row,
      columnSpan: colSpan,
      rowSpan,
    };
  }

  if (widget.type === 'tableFilter') {
    const span = widget.widthSpan === 1 ? 6 : 12;
    return {
      column: 0,
      row: index * 2,
      columnSpan: span,
      rowSpan: 2,
    };
  }

  const colSpan = widget.widthSpan === 2 ? 12 : 6;
  const col = colSpan === 12 ? 0 : (index % 2) * 6;
  const row = Math.floor(index / 2) * 4;
  const rowSpan = widget.type === 'kpi' || widget.type === 'formulaShape' ? 3 : 4;

  return {
    column: col,
    row,
    columnSpan: colSpan,
    rowSpan,
  };
}

function escapeHtmlSafe(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function renderBaseMarkdownToHtml(markdown: string): string {
  const lines = (markdown || '').split(/\r?\n/);
  const htmlParts: string[] = [];
  let inList = false;

  const formatInline = (raw: string): string => {
    let s = escapeHtmlSafe(raw);
    s = s.replace(/`([^`]+)`/g, '<code>$1</code>');
    s = s.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
    s = s.replace(/\*([^*]+)\*/g, '<em>$1</em>');
    s = s.replace(
      /\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g,
      '<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>'
    );
    return s;
  };

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();
    if (!trimmed) {
      if (inList) {
        htmlParts.push('</ul>');
        inList = false;
      }
      continue;
    }

    if (trimmed.startsWith('- ') || trimmed.startsWith('* ')) {
      if (!inList) {
        htmlParts.push('<ul>');
        inList = true;
      }
      htmlParts.push(`<li>${formatInline(trimmed.slice(2))}</li>`);
      continue;
    }

    if (inList) {
      htmlParts.push('</ul>');
      inList = false;
    }

    if (trimmed.startsWith('### ')) {
      htmlParts.push(`<h3>${formatInline(trimmed.slice(4))}</h3>`);
    } else if (trimmed.startsWith('## ')) {
      htmlParts.push(`<h2>${formatInline(trimmed.slice(3))}</h2>`);
    } else if (trimmed.startsWith('# ')) {
      htmlParts.push(`<h1>${formatInline(trimmed.slice(2))}</h1>`);
    } else {
      htmlParts.push(`<p>${formatInline(trimmed)}</p>`);
    }
  }

  if (inList) {
    htmlParts.push('</ul>');
  }

  return htmlParts.join('');
}

function resolveDashboardFilterRulesForTable(
  unitData: IBaseUnitData,
  targetTable: IBaseTable,
  filterWidgets: IBaseDashboardWidget[]
): { rules: IBaseFilterRule[]; allowedRecordIdSets: Array<Set<string>> } {
  const rules: IBaseFilterRule[] = [];
  const allowedRecordIdSets: Array<Set<string>> = [];

  for (const fw of filterWidgets) {
    if (fw.type !== 'tableFilter') continue;
    const selectedVal = (fw.selectedFilterValue ?? '').trim();
    if (!selectedVal || selectedVal === '__ALL__') continue;

    const srcTable =
      (fw.tableId ? unitData.tables[fw.tableId] : undefined) ??
      unitData.tables[unitData.activeTableId] ??
      targetTable;
    if (!srcTable) continue;

    const srcField =
      (fw.filterFieldId ? srcTable.fields[fw.filterFieldId] : undefined) ??
      Object.values(srcTable.fields).find((f) => f.type === 'singleSelect') ??
      srcTable.fields[srcTable.primaryFieldId] ??
      Object.values(srcTable.fields)[0];
    if (!srcField) continue;

    const op = fw.filterOperator === 'contains' ? 'contains' : 'is';

    if (srcTable.id === targetTable.id) {
      rules.push({
        id: `dash_flt_${fw.id}`,
        fieldId: srcField.id,
        operator: op,
        value: selectedVal,
      });
      continue;
    }

    // Cross-table matching: 1) lookup field pointing to srcField, 2) same field name, 3) link field to srcTable
    const lookupMatch = Object.values(targetTable.fields).find(
      (f) =>
        f.type === 'lookup' &&
        f.config?.lookupFieldId === srcField.id &&
        f.config?.linkFieldId &&
        targetTable.fields[f.config.linkFieldId]?.config?.linkedTableId === srcTable.id
    );
    if (lookupMatch) {
      rules.push({
        id: `dash_flt_${fw.id}`,
        fieldId: lookupMatch.id,
        operator: op === 'is' ? 'contains' : op,
        value: selectedVal,
      });
      continue;
    }

    const sameNameField = Object.values(targetTable.fields).find(
      (f) => f.name === srcField.name
    );
    if (sameNameField) {
      rules.push({
        id: `dash_flt_${fw.id}`,
        fieldId: sameNameField.id,
        operator: op,
        value: selectedVal,
      });
      continue;
    }

    const linkToSrcField = Object.values(targetTable.fields).find(
      (f) => isRelationalLinkField(f) && getLinkTargetTableId(f) === srcTable.id
    );
    if (linkToSrcField) {
      const matchingSrcQuery = queryBaseTableView(unitData, srcTable.id, undefined, {
        filters: [
          {
            id: `dash_src_${fw.id}`,
            fieldId: srcField.id,
            operator: op,
            value: selectedVal,
          },
        ],
      });
      const matchedSrcIds = new Set(matchingSrcQuery.rows.map((r) => r.recordId));
      const allowedTargetIds = new Set<string>();
      for (const recId of targetTable.recordOrder) {
        const rec = targetTable.records[recId];
        if (!rec) continue;
        const linkedIds = normalizeLinkIds(rec.cells[linkToSrcField.id]);
        if (linkedIds.some((id) => matchedSrcIds.has(id))) {
          allowedTargetIds.add(recId);
        }
      }
      allowedRecordIdSets.push(allowedTargetIds);
    }
  }

  return { rules, allowedRecordIdSets };
}

export interface IComputeBaseDashboardWidgetOptions {
  dashboard?: IBaseDashboard;
  activeFilters?: IBaseDashboardWidget[];
  widgetIndex?: number;
}

export function computeBaseDashboardWidget(
  unitData: IBaseUnitData,
  widget: IBaseDashboardWidget,
  options?: IComputeBaseDashboardWidgetOptions
): IBaseDashboardWidgetResult {
  const layout = normalizeBaseDashboardWidgetLayout(widget, options?.widgetIndex ?? 0);

  if (widget.type === 'text') {
    const docStream = widget.document?.body?.dataStream;
    const cleanedStream = docStream ? docStream.replace(/\r\n?$/g, '') : undefined;
    const md = widget.markdownContent ?? cleanedStream ?? widget.subtitle ?? '';
    return {
      widgetId: widget.id,
      title: widget.title ?? '',
      type: 'text',
      layout,
      totalValue: 0,
      formattedTotal: '',
      recordCount: 0,
      series: [],
      markdownContent: md,
      renderedHtml: renderBaseMarkdownToHtml(md),
    };
  }

  if (widget.type === 'image') {
    return {
      widgetId: widget.id,
      title: widget.title ?? '',
      type: 'image',
      layout,
      totalValue: 0,
      formattedTotal: '',
      recordCount: 0,
      series: [],
      imageUrl: widget.imageUrl ?? widget.source ?? '',
      objectFit: widget.objectFit ?? 'contain',
    };
  }

  const table =
    (widget.tableId ? unitData.tables[widget.tableId] : undefined) ??
    unitData.tables[unitData.activeTableId] ??
    unitData.tables[unitData.tableOrder[0]];

  if (!table) {
    return {
      widgetId: widget.id,
      title: widget.title ?? '',
      type: widget.type,
      layout,
      totalValue: 0,
      formattedTotal: '0',
      recordCount: 0,
      series: [],
    };
  }

  // Resolve sibling global tableFilter widgets on the containing dashboard
  const owningDash =
    options?.dashboard ??
    (unitData.dashboards ?? []).find((d) => d.widgets.some((w) => w.id === widget.id));
  const siblingFilters: IBaseDashboardWidget[] =
    options?.activeFilters ??
    (owningDash
      ? owningDash.widgets.filter((w) => w.type === 'tableFilter' && w.id !== widget.id)
      : []);

  if (widget.type === 'tableFilter') {
    const firstCond = widget.filter?.conditions?.[0];
    const resolvedFilterFieldId = widget.filterFieldId ?? firstCond?.fieldId;
    const filterField =
      (resolvedFilterFieldId ? table.fields[resolvedFilterFieldId] : undefined) ??
      Object.values(table.fields).find((f) => f.type === 'singleSelect') ??
      table.fields[table.primaryFieldId] ??
      Object.values(table.fields)[0];

    const baseQuery = queryBaseTableView(unitData, table.id);
    const optionCounts = new Map<string, { label: string; count: number; color?: string }>();
    if (filterField) {
      if (filterField.type === 'singleSelect' && filterField.config?.options?.length) {
        for (const opt of filterField.config.options) {
          optionCounts.set(opt.name, { label: opt.name, count: 0, color: opt.color });
        }
      }
      for (const row of baseQuery.rows) {
        const disp = (row.displayValues[filterField.id] ?? '').trim();
        if (!disp) continue;
        const existing = optionCounts.get(disp);
        if (existing) {
          existing.count += 1;
        } else {
          optionCounts.set(disp, { label: disp, count: 1 });
        }
      }
    }

    const filterOptions: IBaseDashboardFilterOption[] = Array.from(optionCounts.entries()).map(
      ([value, info]) => ({
        value,
        label: info.label,
        count: info.count,
        color: info.color,
      })
    );

    const selected = (widget.selectedFilterValue ?? '').trim();
    const matchedRows =
      selected && filterField
        ? queryBaseTableView(unitData, table.id, undefined, {
            filters: [
              {
                id: `self_${widget.id}`,
                fieldId: filterField.id,
                operator: widget.filterOperator === 'contains' ? 'contains' : 'is',
                value: selected,
              },
            ],
          }).rows
        : baseQuery.rows;

    return {
      widgetId: widget.id,
      title: widget.title ?? '',
      type: 'tableFilter',
      layout,
      totalValue: matchedRows.length,
      formattedTotal: String(matchedRows.length),
      recordCount: matchedRows.length,
      series: filterOptions.map((opt, idx) => ({
        key: opt.value,
        label: opt.label,
        value: opt.count,
        count: opt.count,
        color: opt.color ?? CHART_PALETTE[idx % CHART_PALETTE.length],
        percent:
          baseQuery.rows.length > 0
            ? roundToPrecision((opt.count / baseQuery.rows.length) * 100, 1)
            : 0,
      })),
      filterOptions,
      selectedFilterValue: selected,
    };
  }

  const { rules: globalFilterRules, allowedRecordIdSets } = resolveDashboardFilterRulesForTable(
    unitData,
    table,
    siblingFilters
  );

  // Merge active view filters? Note: previously computeBaseDashboardWidget queried queryBaseTableView(unitData, table.id)
  // Using overrides with globalFilterRules when present preserves 100% existing behavior when no tableFilter is active!
  const baseTableQuery =
    globalFilterRules.length > 0
      ? queryBaseTableView(unitData, table.id, undefined, {
          filterConjunction: 'and',
          filters: globalFilterRules,
        })
      : queryBaseTableView(unitData, table.id);

  const filteredRows =
    allowedRecordIdSets.length > 0
      ? baseTableQuery.rows.filter((r) =>
          allowedRecordIdSets.every((set) => set.has(r.recordId))
        )
      : baseTableQuery.rows;

  // PivotChart widget
  if (widget.type === 'pivotChart') {
    const scopedUnit =
      allowedRecordIdSets.length > 0
        ? {
            ...unitData,
            tables: {
              ...unitData.tables,
              [table.id]: {
                ...table,
                recordOrder: filteredRows.map((r) => r.recordId),
              },
            },
          }
        : unitData;

    const linkedPivotView = widget.pivotViewId ? table.views[widget.pivotViewId] : undefined;
    const resolvedPivotConfig =
      widget.pivotConfig ??
      (linkedPivotView?.config as IBasePivotViewConfig | undefined) ??
      linkedPivotView?.pivotConfig;

    const pivotResult = computeBasePivotView(scopedUnit, table.id, widget.pivotViewId, {
      pivotConfig: resolvedPivotConfig,
      queryOverrides:
        globalFilterRules.length > 0
          ? { filterConjunction: 'and', filters: globalFilterRules }
          : undefined,
    });

    const rowSum = pivotResult.rowTotals.reduce(
      (acc, rt) => acc + Math.max(0, rt.primaryValue),
      0
    );
    const pivotSeries: IBaseDashboardSeriesItem[] = pivotResult.rowHeaders.map((rh, idx) => {
      const val = pivotResult.rowTotals[idx]?.primaryValue ?? 0;
      return {
        key: rh.key,
        label: rh.label,
        value: val,
        count: rh.recordCount,
        color: CHART_PALETTE[idx % CHART_PALETTE.length],
        percent: rowSum > 0 ? roundToPrecision((Math.max(0, val) / rowSum) * 100, 1) : 0,
      };
    });

    return {
      widgetId: widget.id,
      title: widget.title ?? '',
      type: 'pivotChart',
      layout,
      totalValue: pivotResult.grandTotal.primaryValue,
      formattedTotal: pivotResult.grandTotal.formattedPrimaryValue,
      recordCount: pivotResult.totalRecordCount,
      series: pivotSeries,
      pivotResult,
      chartSvg: pivotResult.chartSvg,
    };
  }

  // FormulaShape widget (evaluates Base table aggregate formula like SUM({立项预算}) or COUNTIF({任务状态}, "已完成"))
  if (widget.type === 'formulaShape') {
    const expr = widget.formulaExpression?.trim() || widget.shapeData?.formula?.trim() || 'COUNT()';
    const rawEval = evaluateBaseAggregateFormula(
      expr,
      filteredRows.map((r) => r.record),
      table,
      unitData
    );
    const numVal = toNumericValue(rawEval) ?? 0;
    let formatted = '';
    if (typeof rawEval === 'number') {
      const refFieldMatch = /\{([^}]+)\}/.exec(expr);
      const refField = refFieldMatch
        ? Object.values(table.fields).find(
            (f) => f.name === refFieldMatch[1].trim() || f.id === refFieldMatch[1].trim()
          )
        : undefined;
      const isCountFn = /^\s*=?\s*COUNT/i.test(expr);
      if (refField && !isCountFn && refField.type === 'currency') {
        formatted = formatBaseCellValue(unitData, table.id, refField, rawEval);
      } else if (Math.abs(rawEval) >= 1000) {
        formatted = roundToPrecision(rawEval, 2).toLocaleString('en-US');
      } else {
        formatted = String(roundToPrecision(rawEval, 2));
      }
    } else {
      formatted = String(rawEval ?? '0');
    }

    return {
      widgetId: widget.id,
      title: widget.title ?? '',
      type: 'formulaShape',
      layout,
      totalValue: numVal,
      formattedTotal: formatted,
      recordCount: filteredRows.length,
      series: [
        {
          key: table.id,
          label: table.name,
          value: numVal,
          count: filteredRows.length,
          color: widget.color ?? CHART_PALETTE[0],
          percent: 100,
        },
      ],
      formulaExpression: expr,
    };
  }

  // Scatter widget
  if (widget.type === 'scatter') {
    const numericFields = baseTableQuery.allFields.filter(
      (f) =>
        f.type === 'number' ||
        f.type === 'currency' ||
        f.type === 'percent' ||
        f.type === 'progress' ||
        f.type === 'rating' ||
        f.type === 'rollup' ||
        f.type === 'count' ||
        f.type === 'formula'
    );
    const xField =
      (widget.xFieldId ? table.fields[widget.xFieldId] : undefined) ??
      (widget.groupByFieldId ? table.fields[widget.groupByFieldId] : undefined) ??
      numericFields[0];
    const yField =
      (widget.valueFieldId ? table.fields[widget.valueFieldId] : undefined) ??
      numericFields[1] ??
      numericFields[0];
    const primaryField = table.fields[table.primaryFieldId] ?? baseTableQuery.allFields[0];

    const scatterPoints: IBaseDashboardScatterPoint[] = filteredRows.map((row, idx) => {
      const x = xField ? toNumericValue(row.values[xField.id]) ?? idx + 1 : idx + 1;
      const y = yField ? toNumericValue(row.values[yField.id]) ?? 0 : 0;
      const label =
        (primaryField ? row.displayValues[primaryField.id] : '') || row.recordId;
      return {
        recordId: row.recordId,
        label,
        x,
        y,
        color: widget.color ?? CHART_PALETTE[idx % CHART_PALETTE.length],
      };
    });

    const totalY = roundToPrecision(
      scatterPoints.reduce((acc, p) => acc + p.y, 0),
      2
    );

    return {
      widgetId: widget.id,
      title: widget.title ?? '',
      type: 'scatter',
      layout,
      totalValue: totalY,
      formattedTotal: totalY.toLocaleString('en-US'),
      recordCount: filteredRows.length,
      series: scatterPoints.map((pt) => ({
        key: pt.recordId,
        label: pt.label,
        value: pt.y,
        count: 1,
        color: pt.color,
        percent: totalY > 0 ? roundToPrecision((Math.max(0, pt.y) / totalY) * 100, 1) : 0,
      })),
      scatterPoints,
    };
  }

  const groupField = widget.groupByFieldId ? table.fields[widget.groupByFieldId] : undefined;
  const valueField = widget.valueFieldId ? table.fields[widget.valueFieldId] : undefined;
  const aggregation = widget.aggregation ?? 'count';

  const aggregateNums = (nums: number[], count: number): number => {
    switch (aggregation) {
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
  for (const row of filteredRows) {
    if (valueField) {
      const n = toNumericValue(row.values[valueField.id]);
      if (n !== null) allNums.push(n);
    }
  }
  const overallValue = aggregateNums(allNums, filteredRows.length);

  const buckets = new Map<string, { label: string; color?: string; count: number; nums: number[] }>();
  if (groupField) {
    for (const row of filteredRows) {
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
      count: filteredRows.length,
      nums: allNums,
    });
  }

  let rawSeries = Array.from(buckets.entries()).map(([key, b], idx) => {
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

  if (widget.type === 'funnel') {
    rawSeries = [...rawSeries].sort((a, b) => b.value - a.value);
  }

  const seriesSum = rawSeries.reduce((acc, s) => acc + Math.max(0, s.value), 0);
  const series: IBaseDashboardSeriesItem[] = rawSeries.map((s) => ({
    ...s,
    percent: seriesSum > 0 ? roundToPrecision((Math.max(0, s.value) / seriesSum) * 100, 1) : 0,
  }));

  let formattedTotal = String(overallValue);
  if (aggregation !== 'count' && valueField) {
    formattedTotal = formatBaseCellValue(unitData, table.id, valueField, overallValue);
  } else if (overallValue >= 1000) {
    formattedTotal = overallValue.toLocaleString('en-US');
  }

  return {
    widgetId: widget.id,
    title: widget.title ?? '',
    type: widget.type,
    layout,
    totalValue: overallValue,
    formattedTotal,
    recordCount: filteredRows.length,
    series,
  };
}

export function computeBaseDashboard(
  unitData: IBaseUnitData,
  dashboardOrId?: IBaseDashboard | string
): IBaseDashboardWidgetResult[] {
  const dashboard: IBaseDashboard | undefined =
    typeof dashboardOrId === 'string'
      ? (unitData.dashboards ?? []).find((d) => d.id === dashboardOrId)
      : dashboardOrId ??
        (unitData.activeDashboardId
          ? (unitData.dashboards ?? []).find((d) => d.id === unitData.activeDashboardId)
          : undefined) ??
        unitData.dashboards?.[0];

  if (!dashboard) return [];
  return dashboard.widgets.map((w, idx) =>
    computeBaseDashboardWidget(unitData, w, {
      dashboard,
      widgetIndex: idx,
    })
  );
}

export function computeBaseGanttTasks(
  unitData: IBaseUnitData,
  tableId?: string,
  viewId?: string
): IBaseGanttLayoutResult {
  const query = queryBaseTableView(unitData, tableId, viewId);
  const { table, view, rows } = query;

  const ganttCfg = (view.config ?? {}) as Partial<IBaseGanttViewConfig>;
  const dateFields = query.allFields.filter((f) => f.type === 'date');
  const startFieldId = ganttCfg.startDateFieldId ?? view.ganttStartDateFieldId ?? dateFields[0]?.id;
  const endFieldId =
    ganttCfg.endDateFieldId ?? view.ganttEndDateFieldId ?? dateFields[1]?.id ?? startFieldId;
  const progressFieldId =
    ganttCfg.progressFieldId ??
    view.ganttProgressFieldId ??
    query.allFields.find(
      (f) => f.type === 'progress' || f.type === 'percent' || f.name.includes('进度')
    )?.id;
  const depFieldId =
    ganttCfg.dependencyFieldId ??
    view.ganttDependencyFieldId ??
    query.allFields.find(
      (f) => isRelationalLinkField(f) && getLinkTargetTableId(f) === table.id
    )?.id;
  const showPlanComparison = Boolean(ganttCfg.showPlanComparison);
  const planStartFieldId = ganttCfg.planStartDateFieldId;
  const planEndFieldId = ganttCfg.planEndDateFieldId ?? planStartFieldId;
  const statusField = query.allFields.find((f) => f.type === 'singleSelect');
  const primaryField =
    (ganttCfg.titleFieldId ? table.fields[ganttCfg.titleFieldId] : undefined) ??
    table.fields[table.primaryFieldId] ??
    query.allFields[0];

  const DAY_MS = 86400000;
  const parseDayUtc = (raw: unknown): number | null => {
    const ms = parseBaseDateToUtcMs(raw);
    if (ms === null) return null;
    const d = new Date(ms);
    return Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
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
    planStartMs?: number;
    planEndMs?: number;
  }

  const rawTasks: IRawTask[] = rows.map((row, idx) => {
    const sVal = startFieldId ? row.values[startFieldId] : undefined;
    const eVal = endFieldId ? row.values[endFieldId] : undefined;
    const parsedStart = parseDayUtc(sVal);
    const parsedEnd = parseDayUtc(eVal);

    const startMs = parsedStart ?? parsedEnd ?? todayMs + idx * 2 * DAY_MS;
    const rawEndMs = parsedEnd ?? parsedStart ?? startMs + 3 * DAY_MS;
    const endMs = Math.max(startMs, rawEndMs);

    const isMilestone = Boolean(parsedStart !== null && parsedEnd !== null && parsedStart === parsedEnd);

    const rawProg = progressFieldId ? toNumericValue(row.values[progressFieldId]) : null;
    const progress = rawProg !== null ? Math.max(0, Math.min(100, rawProg)) : 0;

    let color =
      (ganttCfg.displayColor?.type === 'custom' ? ganttCfg.displayColor.color : undefined) ??
      (row.rowColor ? '#2563eb' : CHART_PALETTE[idx % CHART_PALETTE.length]);
    const colorField =
      (ganttCfg.displayColor?.type === 'selectField'
        ? table.fields[ganttCfg.displayColor.fieldId]
        : undefined) ?? statusField;
    if (colorField) {
      const sRawVal = row.values[colorField.id];
      const opt = colorField.config?.options?.find(
        (o) => o.id === sRawVal || o.name === sRawVal || o.name === row.displayValues[colorField.id]
      );
      if (opt?.color) color = opt.color;
    }

    const predecessorIds = depFieldId ? normalizeLinkIds(row.values[depFieldId]) : [];
    const title =
      (primaryField ? row.displayValues[primaryField.id] : '') || row.recordId;

    let planStartMs: number | undefined;
    let planEndMs: number | undefined;
    if (showPlanComparison && (planStartFieldId || planEndFieldId)) {
      const ps = planStartFieldId ? parseDayUtc(row.values[planStartFieldId]) : null;
      const pe = planEndFieldId ? parseDayUtc(row.values[planEndFieldId]) : null;
      if (ps !== null || pe !== null) {
        planStartMs = ps ?? pe!;
        planEndMs = Math.max(planStartMs, pe ?? ps!);
      }
    }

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
      planStartMs,
      planEndMs,
    };
  });

  const allStarts = rawTasks.flatMap((t) =>
    t.planStartMs !== undefined ? [t.startMs, t.planStartMs] : [t.startMs]
  );
  const allEnds = rawTasks.flatMap((t) =>
    t.planEndMs !== undefined ? [t.endMs, t.planEndMs] : [t.endMs]
  );

  let minMs = allStarts.length ? Math.min(...allStarts) : todayMs;
  let maxMs = allEnds.length ? Math.max(...allEnds) : todayMs + 14 * DAY_MS;
  minMs -= 2 * DAY_MS;
  maxMs += 4 * DAY_MS;
  const totalDays = Math.max(14, Math.round((maxMs - minMs) / DAY_MS) + 1);

  const tasks: IBaseGanttTaskItem[] = rawTasks.map((t, rowIndex) => {
    const startOffsetDays = Math.round((t.startMs - minMs) / DAY_MS);
    const durationDays = t.isMilestone
      ? 1
      : Math.max(1, Math.round((t.endMs - t.startMs) / DAY_MS) + 1);
    const planFields =
      t.planStartMs !== undefined && t.planEndMs !== undefined
        ? {
            planStartDate: formatDayUtc(t.planStartMs),
            planEndDate: formatDayUtc(t.planEndMs),
            planStartMs: t.planStartMs,
            planEndMs: t.planEndMs,
            planStartOffsetDays: Math.round((t.planStartMs - minMs) / DAY_MS),
            planDurationDays: Math.max(1, Math.round((t.planEndMs - t.planStartMs) / DAY_MS) + 1),
            startVarianceDays: Math.round((t.startMs - t.planStartMs) / DAY_MS),
            endVarianceDays: Math.round((t.endMs - t.planEndMs) / DAY_MS),
            planColor: ganttCfg.planColor ?? '#94a3b8',
            remainingColor: ganttCfg.remainingColor ?? '#bfdbfe',
          }
        : {};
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
      ...planFields,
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

// ============================================================================
// Hierarchical List / Tree View Query Builder (with Cycle Protection)
// ============================================================================

export interface IBaseHierarchicalListNode {
  recordId: string;
  parentId: string | null;
  depth: number;
  title: string;
  row: IBaseEvaluatedRow;
  collapsed: boolean;
  cycleDetected: boolean;
  children: IBaseHierarchicalListNode[];
  descendantCount: number;
}

export interface IBaseHierarchicalListResult {
  table: IBaseTable;
  view: IBaseView;
  parentField: IBaseField | null;
  roots: IBaseHierarchicalListNode[];
  flattenedVisibleNodes: IBaseHierarchicalListNode[];
  totalNodeCount: number;
  maxDepth: number;
}

export function computeBaseHierarchicalList(
  unitData: IBaseUnitData,
  tableId?: string,
  viewId?: string,
  options?: {
    parentFieldId?: string;
    collapsedRecordIds?: string[];
    overrides?: IBaseViewQueryOverrides;
  }
): IBaseHierarchicalListResult {
  const query = queryBaseTableView(unitData, tableId, viewId, options?.overrides);
  const { table, view, rows, allFields } = query;

  const selfLinkFields = allFields.filter(
    (f) => isRelationalLinkField(f) && getLinkTargetTableId(f) === table.id
  );
  const explicitParentId = options?.parentFieldId ?? view.listParentFieldId ?? table.hierarchyFieldId;
  const preferredSelfLink =
    (explicitParentId ? selfLinkFields.find((f) => f.id === explicitParentId) : undefined) ??
    selfLinkFields.find(
      (f) =>
        f.name.includes('父') ||
        f.name.includes('上级') ||
        f.name.toLowerCase().includes('parent')
    ) ??
    selfLinkFields[0] ??
    null;

  const primaryField = table.fields[table.primaryFieldId] ?? allFields[0];
  const collapsedSet = new Set(
    options?.collapsedRecordIds ?? view.listCollapsedRecordIds ?? []
  );

  const rowById = new Map<string, IBaseEvaluatedRow>();
  for (const row of rows) {
    rowById.set(row.recordId, row);
  }

  const resolvedParentMap = new Map<string, string | null>();
  const cycleFlags = new Map<string, boolean>();

  for (const row of rows) {
    if (!preferredSelfLink) {
      resolvedParentMap.set(row.recordId, null);
      cycleFlags.set(row.recordId, false);
      continue;
    }

    const rawLinks = normalizeLinkIds(row.values[preferredSelfLink.id]);
    const selfRef = rawLinks.includes(row.recordId);
    const candParentId =
      rawLinks.find((id) => id !== row.recordId && rowById.has(id)) ?? null;

    if (!candParentId) {
      resolvedParentMap.set(row.recordId, null);
      cycleFlags.set(row.recordId, selfRef);
      continue;
    }

    // Walk ancestor chain across already-resolved parent edges to break cycles
    const visited = new Set<string>([row.recordId]);
    let cur: string | null = candParentId;
    let hasCycle = false;
    while (cur) {
      if (visited.has(cur)) {
        hasCycle = true;
        break;
      }
      visited.add(cur);
      cur = resolvedParentMap.get(cur) ?? null;
    }

    if (hasCycle) {
      resolvedParentMap.set(row.recordId, null);
      cycleFlags.set(row.recordId, true);
    } else {
      resolvedParentMap.set(row.recordId, candParentId);
      cycleFlags.set(row.recordId, selfRef);
    }
  }

  const nodeById = new Map<string, IBaseHierarchicalListNode>();
  for (const row of rows) {
    const title =
      (primaryField ? row.displayValues[primaryField.id] : '') || row.recordId;
    nodeById.set(row.recordId, {
      recordId: row.recordId,
      parentId: resolvedParentMap.get(row.recordId) ?? null,
      depth: 0,
      title,
      row,
      collapsed: collapsedSet.has(row.recordId),
      cycleDetected: Boolean(cycleFlags.get(row.recordId)),
      children: [],
      descendantCount: 0,
    });
  }

  const roots: IBaseHierarchicalListNode[] = [];
  for (const row of rows) {
    const node = nodeById.get(row.recordId)!;
    if (node.parentId && nodeById.has(node.parentId)) {
      nodeById.get(node.parentId)!.children.push(node);
    } else {
      node.parentId = null;
      roots.push(node);
    }
  }

  let maxDepth = 0;
  const flattenedVisibleNodes: IBaseHierarchicalListNode[] = [];

  const finalizeTree = (
    node: IBaseHierarchicalListNode,
    depth: number,
    ancestorCollapsed: boolean,
    guard: Set<string>
  ): number => {
    if (guard.has(node.recordId)) return 0;
    guard.add(node.recordId);
    node.depth = depth;
    if (depth > maxDepth) maxDepth = depth;
    if (!ancestorCollapsed) {
      flattenedVisibleNodes.push(node);
    }
    let desc = 0;
    const hideKids = ancestorCollapsed || node.collapsed;
    for (const child of node.children) {
      desc += 1 + finalizeTree(child, depth + 1, hideKids, guard);
    }
    node.descendantCount = desc;
    return desc;
  };

  const guard = new Set<string>();
  for (const root of roots) {
    finalizeTree(root, 0, false, guard);
  }

  return {
    table,
    view,
    parentField: preferredSelfLink,
    roots,
    flattenedVisibleNodes,
    totalNodeCount: nodeById.size,
    maxDepth,
  };
}

// ============================================================================
// Form Conditional Field Visibility & Custom Record Detail Layout Helpers
// ============================================================================

export function isFormFieldVisible(
  item: IBaseFormFieldItem,
  values: Record<string, BaseCellValue>,
  table: IBaseTable,
  unitData: IBaseUnitData,
  formConfig?: IBaseFormConfig
): boolean {
  if (!item.visible) return false;
  const extraRule = formConfig?.fieldRules?.[item.fieldId];
  const rules = item.visibleWhen ?? extraRule?.visibleWhen ?? [];
  if (rules.length === 0) return true;

  const conjunction: BaseFilterConjunction =
    item.visibleWhenConjunction ?? extraRule?.visibleWhenConjunction ?? 'and';

  const draftRecord: IBaseRecord = {
    id: '__form_draft__',
    createdTime: '',
    lastModifiedTime: '',
    cells: values,
  };

  const outcomes = rules.map((rule) => {
    const refField = table.fields[rule.fieldId];
    if (!refField) return true;
    const rawVal = resolveBaseCellValue(unitData, table.id, draftRecord, refField);
    const dispVal = formatBaseCellValue(unitData, table.id, refField, rawVal);
    return matchesBaseFilterRule(rule, refField, rawVal, dispVal);
  });

  return conjunction === 'or' ? outcomes.some(Boolean) : outcomes.every(Boolean);
}

export function isFormFieldRequired(
  item: IBaseFormFieldItem,
  values: Record<string, BaseCellValue>,
  table: IBaseTable,
  unitData: IBaseUnitData,
  formConfig?: IBaseFormConfig
): boolean {
  if (!isFormFieldVisible(item, values, table, unitData, formConfig)) {
    return false;
  }
  const extraRule = formConfig?.fieldRules?.[item.fieldId];
  const condReq = Boolean(item.conditionalRequired ?? extraRule?.conditionalRequired);
  return Boolean(item.required || condReq);
}

export interface IResolvedDetailSection {
  id: string;
  title: string;
  collapsed: boolean;
  fields: IBaseField[];
}

export interface IResolvedDetailLayout {
  columns: 1 | 2;
  sections: IResolvedDetailSection[];
}

export function resolveBaseDetailLayout(
  table: IBaseTable,
  view?: IBaseView,
  explicitLayout?: IBaseDetailLayout
): IResolvedDetailLayout {
  const layout = explicitLayout ?? view?.detailLayout ?? table.detailLayout;
  const columns: 1 | 2 = layout?.columns === 2 ? 2 : 1;
  const orderedFields = table.fieldOrder
    .map((fid) => table.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));

  if (!layout?.sections || layout.sections.length === 0) {
    return {
      columns,
      sections: [
        {
          id: 'sec_default',
          title: '核心字段信息',
          collapsed: false,
          fields: orderedFields,
        },
      ],
    };
  }

  const assigned = new Set<string>();
  const sections: IResolvedDetailSection[] = layout.sections.map((sec) => {
    const secFields: IBaseField[] = [];
    for (const fid of sec.fieldIds) {
      const f = table.fields[fid];
      if (f && !assigned.has(f.id)) {
        assigned.add(f.id);
        secFields.push(f);
      }
    }
    return {
      id: sec.id,
      title: sec.title || '未命名分组',
      collapsed: Boolean(sec.collapsed),
      fields: secFields,
    };
  });

  const remaining = orderedFields.filter((f) => !assigned.has(f.id));
  if (remaining.length > 0) {
    sections.push({
      id: 'sec_remaining',
      title: '其他字段',
      collapsed: false,
      fields: remaining,
    });
  }

  return { columns, sections };
}
