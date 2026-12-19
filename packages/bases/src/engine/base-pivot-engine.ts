import type {
  BasePivotAggregation,
  BasePivotChartType,
  BasePivotDisplayMode,
  BasePivotShowValuesAs,
  IBaseField,
  IBasePivotChartConfig,
  IBasePivotValueSpec,
  IBasePivotViewConfig,
  IBaseTable,
  IBaseUnitData,
  IBaseView,
} from '../types/base-data';
import { formatBaseCellValue, roundToPrecision, toNumericValue } from './base-formula-engine';
import {
  type IBaseEvaluatedRow,
  type IBaseViewQueryOverrides,
  queryBaseTableView,
} from './base-query-engine';

const PIVOT_CHART_PALETTE = [
  '#2563eb',
  '#059669',
  '#d97706',
  '#7c3aed',
  '#db2777',
  '#0891b2',
  '#4f46e5',
  '#dc2626',
];

export interface IBasePivotDimensionHeader {
  key: string;
  labels: string[];
  label: string;
  depth: number;
  recordCount: number;
}

export interface IBasePivotCellValue {
  specIndex: number;
  fieldId?: string;
  label: string;
  aggregation: BasePivotAggregation;
  showValuesAs: BasePivotShowValuesAs;
  rawValue: number;
  displayValue: number;
  formattedValue: string;
}

export interface IBasePivotMatrixCell {
  rowKey: string;
  colKey: string;
  recordIds: string[];
  recordCount: number;
  values: IBasePivotCellValue[];
  primaryValue: number;
  primaryRawValue: number;
  formattedPrimaryValue: string;
}

export interface IBasePivotSubtotalNode {
  key: string;
  fieldId: string;
  fieldName: string;
  value: string;
  label: string;
  depth: number;
  recordIds: string[];
  recordCount: number;
  totalsByOtherAxisKey: Record<string, IBasePivotCellValue[]>;
  subtotalValues: IBasePivotCellValue[];
  children: IBasePivotSubtotalNode[];
}

export interface IBasePivotViewDataView {
  dataView: number[][];
  rowHeaders: IBasePivotDimensionHeader[];
  columnHeaders: IBasePivotDimensionHeader[];
}

export interface IBasePivotComputedResult {
  tableId: string;
  viewId: string;
  config: IBasePivotViewConfig;
  rowFields: IBaseField[];
  columnFields: IBaseField[];
  valueSpecs: IBasePivotValueSpec[];
  rowHeaders: IBasePivotDimensionHeader[];
  columnHeaders: IBasePivotDimensionHeader[];
  rowHierarchy: IBasePivotSubtotalNode[];
  columnHierarchy: IBasePivotSubtotalNode[];
  matrix: IBasePivotMatrixCell[][];
  cellsByKey: Record<string, IBasePivotMatrixCell>;
  rowTotals: IBasePivotMatrixCell[];
  columnTotals: IBasePivotMatrixCell[];
  grandTotal: IBasePivotMatrixCell;
  totalRecordCount: number;
  chartSvg: string;
  view: IBasePivotViewDataView;
}

export type IBasePivotCalculationResult = IBasePivotComputedResult;

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function buildDefaultPivotConfig(table: IBaseTable): IBasePivotViewConfig {
  const allFields = table.fieldOrder
    .map((fid) => table.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));

  const categoryFields = allFields.filter(
    (f) => f.type === 'singleSelect' || f.type === 'person' || f.type === 'multiSelect'
  );
  const numericFields = allFields.filter(
    (f) =>
      f.type === 'number' ||
      f.type === 'currency' ||
      f.type === 'rollup' ||
      f.type === 'count' ||
      f.type === 'formula' ||
      f.type === 'percent' ||
      f.type === 'progress'
  );

  const firstRow = categoryFields[0]?.id ?? table.primaryFieldId ?? allFields[0]?.id;
  const firstCol = categoryFields[1]?.id;
  const firstNum = numericFields[0];

  return {
    rowFieldIds: firstRow ? [firstRow] : [],
    columnFieldIds: firstCol && firstCol !== firstRow ? [firstCol] : [],
    valueSpecs: [
      firstNum
        ? {
            fieldId: firstNum.id,
            aggregation: 'sum',
            label: `${firstNum.name} (求和)`,
            showValuesAs: 'normal',
          }
        : {
            aggregation: 'count',
            label: '记录计数',
            showValuesAs: 'normal',
          },
    ],
    displayMode: 'chart-and-table',
    chartType: 'column',
    showGrandTotals: true,
    chart: { type: 'column' },
  };
}

function coercePivotChartType(
  raw: unknown,
  fallback: BasePivotChartType = 'column'
): BasePivotChartType {
  if (
    raw === 'column' ||
    raw === 'bar' ||
    raw === 'line' ||
    raw === 'pie' ||
    raw === 'doughnut' ||
    raw === 'funnel'
  ) {
    return raw;
  }
  if (raw === 'donut') return 'doughnut';
  return fallback;
}

export function normalizeBasePivotConfig(
  table: IBaseTable,
  partial?: Partial<IBasePivotViewConfig>
): IBasePivotViewConfig {
  const defaults = buildDefaultPivotConfig(table);
  if (!partial) return defaults;

  const nestedPivot =
    partial.pivot && typeof partial.pivot === 'object'
      ? (partial.pivot as Partial<IBasePivotViewConfig> & {
          fields?: { rows?: string[]; columns?: string[]; values?: IBasePivotValueSpec[] };
        })
      : undefined;

  const candidateRows = Array.isArray(partial.rowFieldIds)
    ? partial.rowFieldIds
    : Array.isArray(nestedPivot?.rowFieldIds)
      ? nestedPivot.rowFieldIds
      : Array.isArray(nestedPivot?.fields?.rows)
        ? nestedPivot.fields.rows
        : undefined;

  const candidateCols = Array.isArray(partial.columnFieldIds)
    ? partial.columnFieldIds
    : Array.isArray(nestedPivot?.columnFieldIds)
      ? nestedPivot.columnFieldIds
      : Array.isArray(nestedPivot?.fields?.columns)
        ? nestedPivot.fields.columns
        : undefined;

  const candidateSpecs =
    Array.isArray(partial.valueSpecs) && partial.valueSpecs.length > 0
      ? partial.valueSpecs
      : Array.isArray(nestedPivot?.valueSpecs) && nestedPivot.valueSpecs.length > 0
        ? nestedPivot.valueSpecs
        : Array.isArray(nestedPivot?.fields?.values) && nestedPivot.fields.values.length > 0
          ? nestedPivot.fields.values
          : undefined;

  const rowFieldIds = candidateRows
    ? candidateRows.filter((id) => Boolean(table.fields[id]))
    : defaults.rowFieldIds;
  const columnFieldIds = candidateCols
    ? candidateCols.filter((id) => Boolean(table.fields[id]))
    : defaults.columnFieldIds;

  const rawSpecs = candidateSpecs ?? defaults.valueSpecs;

  const valueSpecs: IBasePivotValueSpec[] = rawSpecs.map((spec) => {
    const field = spec.fieldId ? table.fields[spec.fieldId] : undefined;
    const agg: BasePivotAggregation = spec.aggregation ?? 'count';
    const aggLabels: Record<BasePivotAggregation, string> = {
      count: '计数',
      sum: '求和',
      avg: '均值',
      min: '最小值',
      max: '最大值',
    };
    const defaultLabel =
      agg === 'count' && !field
        ? '记录计数'
        : `${field?.name ?? '记录'} (${aggLabels[agg]})`;
    return {
      fieldId: field?.id ?? spec.fieldId,
      aggregation: agg,
      label: spec.label?.trim() || defaultLabel,
      showValuesAs: spec.showValuesAs ?? 'normal',
    };
  });

  const rawMode = partial.displayMode ?? nestedPivot?.displayMode;
  const displayMode: BasePivotDisplayMode =
    rawMode === 'table' || rawMode === 'chart' || rawMode === 'chart-and-table'
      ? rawMode
      : defaults.displayMode;

  const chartType: BasePivotChartType = coercePivotChartType(
    partial.chartType ?? partial.chart?.type ?? nestedPivot?.chartType,
    defaults.chartType ?? 'column'
  );

  const chart: IBasePivotChartConfig = {
    type: chartType,
    ...(nestedPivot?.chart && typeof nestedPivot.chart === 'object' ? nestedPivot.chart : {}),
    ...(partial.chart && typeof partial.chart === 'object' ? partial.chart : {}),
  };
  if (partial.chartType && (!partial.chart || partial.chart.type === undefined)) {
    chart.type = chartType;
  }

  return {
    rowFieldIds,
    columnFieldIds,
    valueSpecs,
    displayMode,
    chartType,
    showGrandTotals: partial.showGrandTotals ?? nestedPivot?.showGrandTotals ?? true,
    chart,
    ...(partial.pivot ? { pivot: partial.pivot } : {}),
  };
}

function getRowBucketLabel(row: IBaseEvaluatedRow, field: IBaseField): string {
  const disp = (row.displayValues[field.id] ?? '').trim();
  if (!disp) return '未填写';
  if (field.type === 'checkbox') {
    return row.values[field.id] ? '已勾选' : '未勾选';
  }
  return disp;
}

function compareDimensionLabel(field: IBaseField | undefined, a: string, b: string): number {
  if (a === b) return 0;
  if (a === '未填写') return 1;
  if (b === '未填写') return -1;
  if (field?.type === 'singleSelect' && field.config?.options?.length) {
    const ia = field.config.options.findIndex((o) => o.name === a || o.id === a);
    const ib = field.config.options.findIndex((o) => o.name === b || o.id === b);
    if (ia >= 0 && ib >= 0 && ia !== ib) return ia - ib;
  }
  return a.localeCompare(b, 'zh-CN');
}

function compareDimensionTuples(fields: IBaseField[], a: string[], b: string[]): number {
  const len = Math.min(a.length, b.length);
  for (let i = 0; i < len; i++) {
    const cmp = compareDimensionLabel(fields[i], a[i], b[i]);
    if (cmp !== 0) return cmp;
  }
  return a.length - b.length;
}

function evaluateSpecRawValue(
  rows: IBaseEvaluatedRow[],
  spec: IBasePivotValueSpec,
  table: IBaseTable
): number {
  if (spec.aggregation === 'count') {
    return rows.length;
  }
  const field = spec.fieldId ? table.fields[spec.fieldId] : undefined;
  if (!field) return rows.length;

  const nums: number[] = [];
  for (const row of rows) {
    const n = toNumericValue(row.values[field.id]);
    if (n !== null) nums.push(n);
  }
  if (nums.length === 0) return 0;

  const prec = field.config?.precision ?? 2;
  switch (spec.aggregation) {
    case 'sum':
      return roundToPrecision(
        nums.reduce((acc, v) => acc + v, 0),
        prec
      );
    case 'avg':
      return roundToPrecision(
        nums.reduce((acc, v) => acc + v, 0) / nums.length,
        prec
      );
    case 'min':
      return roundToPrecision(Math.min(...nums), prec);
    case 'max':
      return roundToPrecision(Math.max(...nums), prec);
    default:
      return rows.length;
  }
}

function buildCellValues(
  unit: IBaseUnitData,
  table: IBaseTable,
  specs: IBasePivotValueSpec[],
  rawValues: number[],
  rowRawTotals: number[],
  colRawTotals: number[],
  grandRawTotals: number[]
): IBasePivotCellValue[] {
  return specs.map((spec, idx) => {
    const rawVal = rawValues[idx] ?? 0;
    const mode: BasePivotShowValuesAs = spec.showValuesAs ?? 'normal';
    const field = spec.fieldId ? table.fields[spec.fieldId] : undefined;

    if (mode === 'normal') {
      let formatted = rawVal.toLocaleString('en-US');
      if (spec.aggregation !== 'count' && field) {
        formatted = formatBaseCellValue(unit, table.id, field, rawVal);
      }
      return {
        specIndex: idx,
        fieldId: spec.fieldId,
        label: spec.label ?? '',
        aggregation: spec.aggregation,
        showValuesAs: mode,
        rawValue: rawVal,
        displayValue: rawVal,
        formattedValue: formatted,
      };
    }

    const denom =
      mode === 'percentOfRowTotal'
        ? rowRawTotals[idx] ?? 0
        : mode === 'percentOfColumnTotal'
          ? colRawTotals[idx] ?? 0
          : grandRawTotals[idx] ?? 0;

    const pct = denom !== 0 ? roundToPrecision((rawVal / denom) * 100, 2) : 0;
    const formattedPct = `${roundToPrecision(pct, 1)}%`;

    return {
      specIndex: idx,
      fieldId: spec.fieldId,
      label: spec.label ?? '',
      aggregation: spec.aggregation,
      showValuesAs: mode,
      rawValue: rawVal,
      displayValue: pct,
      formattedValue: formattedPct,
    };
  });
}

function toMatrixCell(
  rowKey: string,
  colKey: string,
  rows: IBaseEvaluatedRow[],
  values: IBasePivotCellValue[]
): IBasePivotMatrixCell {
  const first = values[0];
  return {
    rowKey,
    colKey,
    recordIds: rows.map((r) => r.recordId),
    recordCount: rows.length,
    values,
    primaryValue: first?.displayValue ?? 0,
    primaryRawValue: first?.rawValue ?? 0,
    formattedPrimaryValue: first?.formattedValue ?? '0',
  };
}

function buildSubtotalHierarchy(params: {
  unit: IBaseUnitData;
  table: IBaseTable;
  axisFields: IBaseField[];
  otherAxisHeaders: IBasePivotDimensionHeader[];
  otherAxisBucketRows: Map<string, IBaseEvaluatedRow[]>;
  rows: IBaseEvaluatedRow[];
  axisTupleByRecordId: Map<string, string[]>;
  otherAxisKeyByRecordId: Map<string, string>;
  specs: IBasePivotValueSpec[];
  grandRawTotals: number[];
  isRowAxis: boolean;
  depth: number;
  parentPrefix: string;
}): IBasePivotSubtotalNode[] {
  const {
    unit,
    table,
    axisFields,
    otherAxisHeaders,
    otherAxisBucketRows,
    rows,
    axisTupleByRecordId,
    otherAxisKeyByRecordId,
    specs,
    grandRawTotals,
    isRowAxis,
    depth,
    parentPrefix,
  } = params;

  if (depth >= axisFields.length) return [];
  const field = axisFields[depth];

  const grouped = new Map<string, IBaseEvaluatedRow[]>();
  for (const row of rows) {
    const tuple = axisTupleByRecordId.get(row.recordId) ?? [];
    const val = tuple[depth] ?? '未填写';
    const arr = grouped.get(val);
    if (arr) arr.push(row);
    else grouped.set(val, [row]);
  }

  const sortedValues = Array.from(grouped.keys()).sort((a, b) =>
    compareDimensionLabel(field, a, b)
  );

  return sortedValues.map((val) => {
    const subRows = grouped.get(val) ?? [];
    const key = parentPrefix ? `${parentPrefix}::${val}` : val;
    const subRaw = specs.map((spec) => evaluateSpecRawValue(subRows, spec, table));

    const totalsByOtherAxisKey: Record<string, IBasePivotCellValue[]> = {};
    for (const otherHeader of otherAxisHeaders) {
      const cellSubRows = subRows.filter(
        (r) => otherAxisKeyByRecordId.get(r.recordId) === otherHeader.key
      );
      const cellRaw = specs.map((spec) => evaluateSpecRawValue(cellSubRows, spec, table));
      const otherAllRows = otherAxisBucketRows.get(otherHeader.key) ?? [];
      const otherRaw = specs.map((spec) => evaluateSpecRawValue(otherAllRows, spec, table));

      totalsByOtherAxisKey[otherHeader.key] = buildCellValues(
        unit,
        table,
        specs,
        cellRaw,
        isRowAxis ? subRaw : otherRaw,
        isRowAxis ? otherRaw : subRaw,
        grandRawTotals
      );
    }

    const subtotalValues = buildCellValues(
      unit,
      table,
      specs,
      subRaw,
      isRowAxis ? subRaw : grandRawTotals,
      isRowAxis ? grandRawTotals : subRaw,
      grandRawTotals
    );

    const children =
      depth + 1 < axisFields.length
        ? buildSubtotalHierarchy({
            ...params,
            rows: subRows,
            depth: depth + 1,
            parentPrefix: key,
          })
        : [];

    return {
      key,
      fieldId: field.id,
      fieldName: field.name,
      value: val,
      label: `${field.name}: ${val}`,
      depth,
      recordIds: subRows.map((r) => r.recordId),
      recordCount: subRows.length,
      totalsByOtherAxisKey,
      subtotalValues,
      children,
    };
  });
}

function polarToCartesian(cx: number, cy: number, r: number, angleDeg: number) {
  const rad = ((angleDeg - 90) * Math.PI) / 180;
  return {
    x: cx + r * Math.cos(rad),
    y: cy + r * Math.sin(rad),
  };
}

function describeArcSlice(
  cx: number,
  cy: number,
  r: number,
  startAngle: number,
  endAngle: number
): string {
  const clampedEnd = endAngle - startAngle >= 359.9 ? startAngle + 359.89 : endAngle;
  const start = polarToCartesian(cx, cy, r, clampedEnd);
  const end = polarToCartesian(cx, cy, r, startAngle);
  const largeArc = clampedEnd - startAngle <= 180 ? '0' : '1';
  return `M ${cx} ${cy} L ${start.x.toFixed(2)} ${start.y.toFixed(2)} A ${r} ${r} 0 ${largeArc} 0 ${end.x.toFixed(2)} ${end.y.toFixed(2)} Z`;
}

export function renderBasePivotChartSvg(
  result: IBasePivotComputedResult,
  chartType?: BasePivotChartType,
  options?: { width?: number; height?: number }
): string {
  const resolvedType: BasePivotChartType = chartType ?? result.config.chartType ?? 'column';
  const width = options?.width ?? 560;
  const height = options?.height ?? 240;

  const rowHeaders = result.rowHeaders.slice(0, 10);
  const colHeaders = result.columnHeaders.slice(0, 6);
  const hasMultiCols = colHeaders.length > 1;

  if (rowHeaders.length === 0) {
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="univer-bases-pivot-svg"><text x="${width / 2}" y="${height / 2}" text-anchor="middle" font-size="12" fill="#94a3b8">暂无透视图表数据</text></svg>`;
  }

  // Pie / Doughnut / Funnel operate on row totals (1D summary across primary row dimension)
  if (resolvedType === 'pie' || resolvedType === 'doughnut') {
    const doughnut = resolvedType === 'doughnut';
    const items = rowHeaders.map((rh, idx) => ({
      label: rh.label,
      value: Math.max(0, result.rowTotals[idx]?.primaryValue ?? 0),
      formatted: result.rowTotals[idx]?.formattedPrimaryValue ?? '0',
      color: PIVOT_CHART_PALETTE[idx % PIVOT_CHART_PALETTE.length],
    }));
    const sum = items.reduce((acc, i) => acc + i.value, 0);
    const cx = 135;
    const cy = height / 2;
    const r = Math.min(82, height * 0.36);

    let cursor = 0;
    const slices: string[] = [];
    if (sum <= 0) {
      slices.push(`<circle cx="${cx}" cy="${cy}" r="${r}" fill="#f1f5f9" />`);
    } else {
      for (const item of items) {
        if (item.value <= 0) continue;
        const sweep = (item.value / sum) * 360;
        const d = describeArcSlice(cx, cy, r, cursor, cursor + sweep);
        cursor += sweep;
        slices.push(
          `<path d="${d}" fill="${item.color}" stroke="#ffffff" stroke-width="1.5" />`
        );
      }
    }

    if (doughnut) {
      slices.push(`<circle cx="${cx}" cy="${cy}" r="${(r * 0.56).toFixed(1)}" fill="#ffffff" />`);
      slices.push(
        `<text x="${cx}" y="${(cy - 2).toFixed(1)}" text-anchor="middle" font-size="13" font-weight="700" fill="#0f172a">${escapeXml(result.grandTotal.formattedPrimaryValue)}</text>`
      );
      slices.push(
        `<text x="${cx}" y="${(cy + 14).toFixed(1)}" text-anchor="middle" font-size="10" fill="#64748b">总计</text>`
      );
    }

    const legendItems = items.slice(0, 7).map((item, idx) => {
      const ly = 32 + idx * 26;
      const pct = sum > 0 ? roundToPrecision((item.value / sum) * 100, 1) : 0;
      return `<g transform="translate(260, ${ly})">
        <rect x="0" y="-8" width="10" height="10" rx="2" fill="${item.color}" />
        <text x="16" y="0" font-size="11" fill="#334155">${escapeXml(item.label.slice(0, 14))}</text>
        <text x="${width - 280}" y="0" text-anchor="end" font-size="11" font-weight="600" fill="#0f172a">${escapeXml(item.formatted)} (${pct}%)</text>
      </g>`;
    });

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="univer-bases-pivot-svg" data-chart-type="${resolvedType}">${slices.join('')}${legendItems.join('')}</svg>`;
  }

  if (resolvedType === 'funnel') {
    const items = rowHeaders
      .map((rh, idx) => ({
        label: rh.label,
        value: Math.max(0, result.rowTotals[idx]?.primaryValue ?? 0),
        formatted: result.rowTotals[idx]?.formattedPrimaryValue ?? '0',
        color: PIVOT_CHART_PALETTE[idx % PIVOT_CHART_PALETTE.length],
      }))
      .sort((a, b) => b.value - a.value);

    const maxVal = Math.max(1, ...items.map((i) => i.value));
    const topPad = 20;
    const usableH = height - 40;
    const stageH = Math.max(22, usableH / Math.max(1, items.length));
    const centerX = width * 0.42;
    const maxHalfW = width * 0.32;

    const polys = items.map((item, idx) => {
      const nextVal = items[idx + 1]?.value ?? item.value * 0.7;
      const topHalf = Math.max(24, (item.value / maxVal) * maxHalfW);
      const botHalf = Math.max(18, (nextVal / maxVal) * maxHalfW);
      const y1 = topPad + idx * stageH;
      const y2 = y1 + stageH - 3;
      const pts = `${(centerX - topHalf).toFixed(1)},${y1.toFixed(1)} ${(centerX + topHalf).toFixed(1)},${y1.toFixed(1)} ${(centerX + botHalf).toFixed(1)},${y2.toFixed(1)} ${(centerX - botHalf).toFixed(1)},${y2.toFixed(1)}`;
      return `<g>
        <polygon points="${pts}" fill="${item.color}" opacity="0.9" />
        <text x="${centerX.toFixed(1)}" y="${((y1 + y2) / 2 + 4).toFixed(1)}" text-anchor="middle" font-size="11" font-weight="600" fill="#ffffff">${escapeXml(item.formatted)}</text>
        <text x="${(centerX + maxHalfW + 16).toFixed(1)}" y="${((y1 + y2) / 2 + 4).toFixed(1)}" font-size="11" fill="#334155">${escapeXml(item.label.slice(0, 14))}</text>
      </g>`;
    });

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="univer-bases-pivot-svg" data-chart-type="funnel">${polys.join('')}</svg>`;
  }

  if (resolvedType === 'bar') {
    const items = rowHeaders.map((rh, idx) => ({
      label: rh.label,
      value: Math.max(0, result.rowTotals[idx]?.primaryValue ?? 0),
      formatted: result.rowTotals[idx]?.formattedPrimaryValue ?? '0',
      color: PIVOT_CHART_PALETTE[idx % PIVOT_CHART_PALETTE.length],
    }));
    const maxVal = Math.max(1, ...items.map((i) => i.value));
    const leftPad = 120;
    const rightPad = 76;
    const topPad = 18;
    const rowSlot = (height - 32) / Math.max(1, items.length);
    const barH = Math.min(22, Math.max(10, rowSlot * 0.62));
    const maxBarW = width - leftPad - rightPad;

    const bars = items.map((item, idx) => {
      const y = topPad + idx * rowSlot + (rowSlot - barH) / 2;
      const bw = Math.max(4, (item.value / maxVal) * maxBarW);
      return `<g>
        <text x="${leftPad - 8}" y="${(y + barH * 0.74).toFixed(1)}" text-anchor="end" font-size="11" fill="#475569">${escapeXml(item.label.slice(0, 10))}</text>
        <rect x="${leftPad}" y="${y.toFixed(1)}" width="${bw.toFixed(1)}" height="${barH.toFixed(1)}" rx="4" fill="${item.color}" />
        <text x="${(leftPad + bw + 6).toFixed(1)}" y="${(y + barH * 0.74).toFixed(1)}" font-size="10.5" font-weight="600" fill="#0f172a">${escapeXml(item.formatted)}</text>
      </g>`;
    });

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="univer-bases-pivot-svg" data-chart-type="bar">
      <line x1="${leftPad}" y1="12" x2="${leftPad}" y2="${height - 16}" stroke="#cbd5e1" stroke-width="1" />
      ${bars.join('')}
    </svg>`;
  }

  // Column & Line charts (support multi-series when columnHeaders.length > 1)
  const leftPad = 42;
  const rightPad = 20;
  const topPad = hasMultiCols ? 34 : 22;
  const bottomY = height - 34;
  const plotW = width - leftPad - rightPad;
  const plotH = bottomY - topPad;

  const allVals: number[] = [];
  rowHeaders.forEach((_, rIdx) => {
    colHeaders.forEach((__, cIdx) => {
      allVals.push(Math.max(0, result.matrix[rIdx]?.[cIdx]?.primaryValue ?? 0));
    });
  });
  const maxVal = Math.max(1, ...allVals);

  const legendSvg = hasMultiCols
    ? colHeaders
        .map((ch, cIdx) => {
          const lx = leftPad + cIdx * 92;
          const color = PIVOT_CHART_PALETTE[cIdx % PIVOT_CHART_PALETTE.length];
          return `<g transform="translate(${lx}, 16)">
            <rect x="0" y="-8" width="9" height="9" rx="2" fill="${color}" />
            <text x="13" y="0" font-size="10.5" fill="#475569">${escapeXml(ch.label.slice(0, 8))}</text>
          </g>`;
        })
        .join('')
    : '';

  if (resolvedType === 'line') {
    const seriesPaths = colHeaders.map((ch, cIdx) => {
      const color = PIVOT_CHART_PALETTE[cIdx % PIVOT_CHART_PALETTE.length];
      const pts = rowHeaders.map((_, rIdx) => {
        const val = Math.max(0, result.matrix[rIdx]?.[cIdx]?.primaryValue ?? 0);
        const x =
          rowHeaders.length <= 1
            ? leftPad + plotW / 2
            : leftPad + 20 + (rIdx / (rowHeaders.length - 1)) * (plotW - 40);
        const y = bottomY - (val / maxVal) * plotH;
        const formatted = result.matrix[rIdx]?.[cIdx]?.formattedPrimaryValue ?? '0';
        return { x, y, formatted };
      });
      const d = pts
        .map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`)
        .join(' ');
      const circles = pts
        .map(
          (p) =>
            `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="3.8" fill="#ffffff" stroke="${color}" stroke-width="2" />` +
            (!hasMultiCols
              ? `<text x="${p.x.toFixed(1)}" y="${(p.y - 7).toFixed(1)}" text-anchor="middle" font-size="10" fill="#334155">${escapeXml(p.formatted)}</text>`
              : '')
        )
        .join('');
      return `<g data-series="${escapeXml(ch.key)}"><path d="${d}" fill="none" stroke="${color}" stroke-width="2.2" stroke-linecap="round" />${circles}</g>`;
    });

    const xLabels = rowHeaders
      .map((rh, rIdx) => {
        const x =
          rowHeaders.length <= 1
            ? leftPad + plotW / 2
            : leftPad + 20 + (rIdx / (rowHeaders.length - 1)) * (plotW - 40);
        return `<text x="${x.toFixed(1)}" y="${bottomY + 18}" text-anchor="middle" font-size="10.5" fill="#64748b">${escapeXml(rh.label.slice(0, 8))}</text>`;
      })
      .join('');

    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="univer-bases-pivot-svg" data-chart-type="line">
      ${legendSvg}
      <line x1="${leftPad}" y1="${bottomY}" x2="${width - rightPad}" y2="${bottomY}" stroke="#cbd5e1" stroke-width="1" />
      ${seriesPaths.join('')}
      ${xLabels}
    </svg>`;
  }

  // Default: 'column'
  const groupSlot = plotW / Math.max(1, rowHeaders.length);
  const innerW = Math.min(groupSlot * 0.74, colHeaders.length * 28);
  const singleBarW = Math.max(8, Math.min(32, innerW / Math.max(1, colHeaders.length) - 2));

  const groupsSvg = rowHeaders
    .map((rh, rIdx) => {
      const groupCenterX = leftPad + rIdx * groupSlot + groupSlot / 2;
      const totalBarsW = colHeaders.length * singleBarW + (colHeaders.length - 1) * 3;
      const startX = groupCenterX - totalBarsW / 2;

      const bars = colHeaders
        .map((_, cIdx) => {
          const cell = result.matrix[rIdx]?.[cIdx];
          const val = Math.max(0, cell?.primaryValue ?? 0);
          const bh = Math.max(3, (val / maxVal) * plotH);
          const bx = startX + cIdx * (singleBarW + 3);
          const by = bottomY - bh;
          const color = hasMultiCols
            ? PIVOT_CHART_PALETTE[cIdx % PIVOT_CHART_PALETTE.length]
            : PIVOT_CHART_PALETTE[rIdx % PIVOT_CHART_PALETTE.length];
          return `<g>
            <rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${singleBarW.toFixed(1)}" height="${bh.toFixed(1)}" rx="3" fill="${color}" />
            ${
              !hasMultiCols || colHeaders.length <= 2
                ? `<text x="${(bx + singleBarW / 2).toFixed(1)}" y="${(by - 5).toFixed(1)}" text-anchor="middle" font-size="9.5" fill="#334155">${escapeXml(cell?.formattedPrimaryValue ?? '0')}</text>`
                : ''
            }
          </g>`;
        })
        .join('');

      return `<g>
        ${bars}
        <text x="${groupCenterX.toFixed(1)}" y="${bottomY + 18}" text-anchor="middle" font-size="10.5" fill="#64748b">${escapeXml(rh.label.slice(0, 8))}</text>
      </g>`;
    })
    .join('');

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${width} ${height}" class="univer-bases-pivot-svg" data-chart-type="column">
    ${legendSvg}
    <line x1="${leftPad}" y1="${bottomY}" x2="${width - rightPad}" y2="${bottomY}" stroke="#cbd5e1" stroke-width="1" />
    ${groupsSvg}
  </svg>`;
}

export function computeBasePivotView(
  unit: IBaseUnitData,
  tableOrId?: IBaseTable | string,
  viewOrId?: IBaseView | string,
  overrides?: {
    pivotConfig?: Partial<IBasePivotViewConfig>;
    queryOverrides?: IBaseViewQueryOverrides;
  }
): IBasePivotComputedResult {
  const resolvedTable: IBaseTable | undefined =
    typeof tableOrId === 'string'
      ? unit.tables[tableOrId]
      : tableOrId ?? unit.tables[unit.activeTableId] ?? unit.tables[unit.tableOrder[0]];

  if (!resolvedTable) {
    throw new Error('[UniverBases] Unable to resolve table for computeBasePivotView().');
  }

  const resolvedView: IBaseView =
    typeof viewOrId === 'string'
      ? resolvedTable.views[viewOrId] ?? {
          id: viewOrId,
          name: '透视视图',
          type: 'pivot',
        }
      : viewOrId ??
        resolvedTable.views[resolvedTable.activeViewId] ??
        resolvedTable.views[resolvedTable.viewOrder[0]] ?? {
          id: 'default-pivot',
          name: '透视视图',
          type: 'pivot',
        };

  const mergedQueryOverrides: IBaseViewQueryOverrides = {
    filters: overrides?.queryOverrides?.filters ?? resolvedView.filters,
    filterConjunction:
      overrides?.queryOverrides?.filterConjunction ?? resolvedView.filterConjunction,
    sorts: overrides?.queryOverrides?.sorts ?? resolvedView.sorts,
    searchQuery: overrides?.queryOverrides?.searchQuery ?? resolvedView.searchQuery,
    colorRules: overrides?.queryOverrides?.colorRules ?? resolvedView.colorRules,
  };

  const query = queryBaseTableView(
    unit,
    resolvedTable.id,
    resolvedTable.views[resolvedView.id] ? resolvedView.id : undefined,
    mergedQueryOverrides
  );

  const config = normalizeBasePivotConfig(resolvedTable, {
    ...((resolvedView.config as Partial<IBasePivotViewConfig> | undefined) ?? {}),
    ...(resolvedView.pivotConfig ?? {}),
    ...(overrides?.pivotConfig ?? {}),
  });

  const rowFields = config.rowFieldIds
    .map((fid) => resolvedTable.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));
  const columnFields = config.columnFieldIds
    .map((fid) => resolvedTable.fields[fid])
    .filter((f): f is IBaseField => Boolean(f));
  const specs = config.valueSpecs;

  const rowTupleByRec = new Map<string, string[]>();
  const colTupleByRec = new Map<string, string[]>();
  const rowKeyByRec = new Map<string, string>();
  const colKeyByRec = new Map<string, string>();

  const rowBuckets = new Map<string, { labels: string[]; rows: IBaseEvaluatedRow[] }>();
  const colBuckets = new Map<string, { labels: string[]; rows: IBaseEvaluatedRow[] }>();
  const cellBuckets = new Map<string, IBaseEvaluatedRow[]>();

  if (query.rows.length === 0) {
    if (rowFields.length === 0) {
      rowBuckets.set('__all_rows__', { labels: ['全部记录'], rows: [] });
    }
    if (columnFields.length === 0) {
      colBuckets.set('__all_cols__', { labels: ['汇总'], rows: [] });
    }
  }

  for (const row of query.rows) {
    const rLabels =
      rowFields.length > 0
        ? rowFields.map((f) => getRowBucketLabel(row, f))
        : ['全部记录'];
    const cLabels =
      columnFields.length > 0
        ? columnFields.map((f) => getRowBucketLabel(row, f))
        : ['汇总'];

    const rKey = rowFields.length > 0 ? rLabels.join(' / ') : '__all_rows__';
    const cKey = columnFields.length > 0 ? cLabels.join(' / ') : '__all_cols__';

    rowTupleByRec.set(row.recordId, rLabels);
    colTupleByRec.set(row.recordId, cLabels);
    rowKeyByRec.set(row.recordId, rKey);
    colKeyByRec.set(row.recordId, cKey);

    const rb = rowBuckets.get(rKey);
    if (rb) rb.rows.push(row);
    else rowBuckets.set(rKey, { labels: rLabels, rows: [row] });

    const cb = colBuckets.get(cKey);
    if (cb) cb.rows.push(row);
    else colBuckets.set(cKey, { labels: cLabels, rows: [row] });

    const cellKey = `${rKey}::${cKey}`;
    const cellArr = cellBuckets.get(cellKey);
    if (cellArr) cellArr.push(row);
    else cellBuckets.set(cellKey, [row]);
  }

  if (colBuckets.size === 0) {
    colBuckets.set('__all_cols__', { labels: ['汇总'], rows: [] });
  }

  const rowHeaders: IBasePivotDimensionHeader[] = Array.from(rowBuckets.entries())
    .sort(([, a], [, b]) => compareDimensionTuples(rowFields, a.labels, b.labels))
    .map(([key, bucket]) => ({
      key,
      labels: bucket.labels,
      label: bucket.labels.join(' / '),
      depth: Math.max(0, bucket.labels.length - 1),
      recordCount: bucket.rows.length,
    }));

  const columnHeaders: IBasePivotDimensionHeader[] = Array.from(colBuckets.entries())
    .sort(([, a], [, b]) => compareDimensionTuples(columnFields, a.labels, b.labels))
    .map(([key, bucket]) => ({
      key,
      labels: bucket.labels,
      label: bucket.labels.join(' / '),
      depth: Math.max(0, bucket.labels.length - 1),
      recordCount: bucket.rows.length,
    }));

  const grandRawTotals = specs.map((spec) =>
    evaluateSpecRawValue(query.rows, spec, resolvedTable)
  );
  const rowRawTotalsList = rowHeaders.map((rh) => {
    const rRows = rowBuckets.get(rh.key)?.rows ?? [];
    return specs.map((spec) => evaluateSpecRawValue(rRows, spec, resolvedTable));
  });
  const colRawTotalsList = columnHeaders.map((ch) => {
    const cRows = colBuckets.get(ch.key)?.rows ?? [];
    return specs.map((spec) => evaluateSpecRawValue(cRows, spec, resolvedTable));
  });

  const cellsByKey: Record<string, IBasePivotMatrixCell> = {};
  const matrix: IBasePivotMatrixCell[][] = rowHeaders.map((rh, rIdx) => {
    return columnHeaders.map((ch, cIdx) => {
      const lookupKey = `${rh.key}::${ch.key}`;
      const cellRows = cellBuckets.get(lookupKey) ?? [];
      const cellRaw = specs.map((spec) =>
        evaluateSpecRawValue(cellRows, spec, resolvedTable)
      );
      const cellValues = buildCellValues(
        unit,
        resolvedTable,
        specs,
        cellRaw,
        rowRawTotalsList[rIdx],
        colRawTotalsList[cIdx],
        grandRawTotals
      );
      const cell = toMatrixCell(rh.key, ch.key, cellRows, cellValues);
      cellsByKey[lookupKey] = cell;
      return cell;
    });
  });

  const rowTotals: IBasePivotMatrixCell[] = rowHeaders.map((rh, rIdx) => {
    const rRows = rowBuckets.get(rh.key)?.rows ?? [];
    const values = buildCellValues(
      unit,
      resolvedTable,
      specs,
      rowRawTotalsList[rIdx],
      rowRawTotalsList[rIdx],
      grandRawTotals,
      grandRawTotals
    );
    return toMatrixCell(rh.key, '__grand_col__', rRows, values);
  });

  const columnTotals: IBasePivotMatrixCell[] = columnHeaders.map((ch, cIdx) => {
    const cRows = colBuckets.get(ch.key)?.rows ?? [];
    const values = buildCellValues(
      unit,
      resolvedTable,
      specs,
      colRawTotalsList[cIdx],
      grandRawTotals,
      colRawTotalsList[cIdx],
      grandRawTotals
    );
    return toMatrixCell('__grand_row__', ch.key, cRows, values);
  });

  const grandTotalValues = buildCellValues(
    unit,
    resolvedTable,
    specs,
    grandRawTotals,
    grandRawTotals,
    grandRawTotals,
    grandRawTotals
  );
  const grandTotal = toMatrixCell(
    '__grand_row__',
    '__grand_col__',
    query.rows,
    grandTotalValues
  );

  const rowRowsOnly = new Map<string, IBaseEvaluatedRow[]>();
  rowBuckets.forEach((v, k) => rowRowsOnly.set(k, v.rows));
  const colRowsOnly = new Map<string, IBaseEvaluatedRow[]>();
  colBuckets.forEach((v, k) => colRowsOnly.set(k, v.rows));

  const rowHierarchy =
    rowFields.length > 0
      ? buildSubtotalHierarchy({
          unit,
          table: resolvedTable,
          axisFields: rowFields,
          otherAxisHeaders: columnHeaders,
          otherAxisBucketRows: colRowsOnly,
          rows: query.rows,
          axisTupleByRecordId: rowTupleByRec,
          otherAxisKeyByRecordId: colKeyByRec,
          specs,
          grandRawTotals,
          isRowAxis: true,
          depth: 0,
          parentPrefix: '',
        })
      : [];

  const columnHierarchy =
    columnFields.length > 0
      ? buildSubtotalHierarchy({
          unit,
          table: resolvedTable,
          axisFields: columnFields,
          otherAxisHeaders: rowHeaders,
          otherAxisBucketRows: rowRowsOnly,
          rows: query.rows,
          axisTupleByRecordId: colTupleByRec,
          otherAxisKeyByRecordId: rowKeyByRec,
          specs,
          grandRawTotals,
          isRowAxis: false,
          depth: 0,
          parentPrefix: '',
        })
      : [];

  const partialResult: IBasePivotComputedResult = {
    tableId: resolvedTable.id,
    viewId: resolvedView.id,
    config,
    rowFields,
    columnFields,
    valueSpecs: specs,
    rowHeaders,
    columnHeaders,
    rowHierarchy,
    columnHierarchy,
    matrix,
    cellsByKey,
    rowTotals,
    columnTotals,
    grandTotal,
    totalRecordCount: query.filteredRecordCount,
    chartSvg: '',
    view: {
      dataView: matrix.map((row) => row.map((cell) => cell.primaryValue)),
      rowHeaders,
      columnHeaders,
    },
  };

  partialResult.chartSvg = renderBasePivotChartSvg(partialResult, config.chartType);
  return partialResult;
}
