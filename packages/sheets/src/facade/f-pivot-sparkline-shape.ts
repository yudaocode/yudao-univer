import {
  generateRandomId,
  type Injector,
  type IRange,
  type IWorkbookData,
  Tools,
  type Workbook,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import {
  a1ToCellCoords,
  ApplyImportedSheetDataCommand,
  buildPivotLinkedChart,
  cellCoordsToA1,
  type ChartTypeString,
  colIndexToLetter,
  DrillDownSheetPivotCellCommand,
  evaluatePivotCalculatedFormula,
  GenerateSheetPivotCommand,
  getCellYudaoMeta,
  type ISheetFloatingChart,
  type ISheetPivotConfig,
  type ISheetPivotValueField,
  type ISheetResolvedChartData,
  type ISheetSparklineConfig,
  ISheetTemplateService,
  normalizeChartTypeString,
  parseA1Range,
  parseFlexibleSheetDate,
  PivotChartSourceKind,
  PivotDateGroupingMode,
  PivotDateGroupFieldDateTypeEnum,
  type PivotDataFieldSortOperatorEnum,
  type PivotExcelDateGroupUnit,
  type PivotFilterOperatorEnum,
  PivotLayoutTypeEnum,
  PivotShowAsTypeEnum,
  type PivotSubtotalTypeEnum,
  PivotTableChangeTypeEnum,
  PivotTableFiledAreaEnum,
  PivotTableValuePositionEnum,
  RefreshSheetPivotCommand,
  type SheetFloatingChartType,
  SparklineTypeEnum,
  unionPivotViewRange,
  UpdateSheetChartCommand,
  UpdateSheetSparklineGroupCommand,
  YUDAO_SHEETS_CHARTS,
  YUDAO_SHEETS_PIVOTS,
  YUDAO_SHEETS_SPARKLINES,
} from '@yudaocode/univer-sheets';
import {
  type ChartAnchorSpec,
  resolveAnchorToPositionPx,
  type SheetChartSourceInput,
} from './f-chart-builders';
import { fireSheetsProEvent } from './f-enum-event';
import { CustomDataFieldManager } from './f-generic-pivot';
import {
  collectWorkbookShapesWithResourceFallback,
  FConnectorShape,
  FShape,
  FShapeText,
  FSheetShape,
  instantiateProSheetShape,
  type ISheetShapeInsertInput,
  normalizeShapeCreateInput,
} from './f-shapes-pro';
import {
  FChart,
  FSheetSlicerBuilder,
  FSheetTimelineBuilder,
  type IFSheetFacadeHost,
} from './f-slicer-timeline-chart';

export {
  collectWorkbookShapesWithResourceFallback,
  FConnectorShape,
  FShape,
  FShapeText,
  FSheetShape,
  instantiateProSheetShape,
  type ISheetShapeInsertInput,
  normalizeShapeCreateInput,
};

export type SparklineGroupType = 'line' | 'column' | 'winloss' | 'pie';

export interface ISheetPivotSourceFieldInfo {
  id: string;
  index: number;
  name: string;
  displayName: string;
  dataType: 'string' | 'number' | 'date' | 'boolean';
  isOriginalField: boolean;
}

export interface IPivotChartControls {
  fieldButtonsVisible?: boolean;
  expandCollapseButtonsVisible?: boolean;
  showFieldButtons?: boolean;
  showExpandCollapseButtons?: boolean;
  showLegendFieldButtons?: boolean;
  showAxisFieldButtons?: boolean;
  showValueFieldButtons?: boolean;
  showReportFilterFieldButtons?: boolean;
}

export interface IPivotChartPivotTableReference {
  pivotTableId: string;
  subUnitId: string;
}

export interface IPivotChartFieldSettingOptions {
  displayName?: string;
  sourceName?: string;
  numberFormat?: string;
  format?: string;
  subtotalType?: PivotSubtotalTypeEnum | string;
  showDataAs?: {
    type: PivotShowAsTypeEnum | string;
    baseFieldId?: string;
    baseItem?: string;
  };
  sort?: {
    type: PivotDataFieldSortOperatorEnum | string;
    sortDataFieldId?: string;
  };
  [key: string]: unknown;
}

export interface ISheetPivotChartInfo extends ISheetFloatingChart {
  type: ChartTypeString | SheetFloatingChartType | string;
  sourceKind: PivotChartSourceKind;
  pivotTableId?: string;
  pivotTableSubUnitId?: string;
  controls?: IPivotChartControls;
  config: Record<string, any>;
}

function normalizePivotChartControls(
  base: IPivotChartControls,
  patch?: Partial<IPivotChartControls>
): Required<
  Pick<
    IPivotChartControls,
    | 'fieldButtonsVisible'
    | 'expandCollapseButtonsVisible'
    | 'showFieldButtons'
    | 'showExpandCollapseButtons'
    | 'showLegendFieldButtons'
    | 'showAxisFieldButtons'
    | 'showValueFieldButtons'
    | 'showReportFilterFieldButtons'
  >
> {
  const merged: IPivotChartControls = { ...base, ...(patch ? Tools.deepClone(patch) : {}) };
  let fieldVisible =
    merged.fieldButtonsVisible ?? merged.showFieldButtons ?? true;
  if (patch) {
    if (patch.fieldButtonsVisible !== undefined) {
      fieldVisible = Boolean(patch.fieldButtonsVisible);
    } else if (patch.showFieldButtons !== undefined) {
      fieldVisible = Boolean(patch.showFieldButtons);
    }
  }
  let expandVisible =
    merged.expandCollapseButtonsVisible ?? merged.showExpandCollapseButtons ?? true;
  if (patch) {
    if (patch.expandCollapseButtonsVisible !== undefined) {
      expandVisible = Boolean(patch.expandCollapseButtonsVisible);
    } else if (patch.showExpandCollapseButtons !== undefined) {
      expandVisible = Boolean(patch.showExpandCollapseButtons);
    }
  }
  return {
    fieldButtonsVisible: Boolean(fieldVisible),
    expandCollapseButtonsVisible: Boolean(expandVisible),
    showFieldButtons: Boolean(fieldVisible),
    showExpandCollapseButtons: Boolean(expandVisible),
    showLegendFieldButtons: merged.showLegendFieldButtons ?? true,
    showAxisFieldButtons: merged.showAxisFieldButtons ?? true,
    showValueFieldButtons: merged.showValueFieldButtons ?? true,
    showReportFilterFieldButtons: merged.showReportFilterFieldButtons ?? true,
  };
}

function markFBasePropsNonEnumerable(instance: object): void {
  for (const k of ['_disposed', '_collection']) {
    if (Object.prototype.hasOwnProperty.call(instance, k)) {
      Object.defineProperty(instance, k, {
        value: (instance as Record<string, unknown>)[k],
        enumerable: false,
        writable: true,
        configurable: true,
      });
    }
  }
}

function hasReadonlyPrototypeMember(instance: object, key: string): boolean {
  let proto = Object.getPrototypeOf(instance);
  while (proto && proto !== Object.prototype) {
    const desc = Object.getOwnPropertyDescriptor(proto, key);
    if (desc) {
      if ((desc.get && !desc.set) || typeof desc.value === 'function') {
        return true;
      }
      return false;
    }
    proto = Object.getPrototypeOf(proto);
  }
  return false;
}

function syncOwnProps<T extends object>(instance: Record<string, any>, nextCfg: T): void {
  const cloned = Tools.deepClone(nextCfg) as Record<string, any>;
  Object.defineProperty(instance, '_rawConfigSnapshot', {
    value: Tools.deepClone(nextCfg),
    enumerable: false,
    writable: true,
    configurable: true,
  });
  for (const key of Object.keys(instance)) {
    if (key.startsWith('_')) {
      continue;
    }
    if (!(key in cloned)) {
      delete instance[key];
    }
  }
  for (const [key, val] of Object.entries(cloned)) {
    if (key.startsWith('_') || hasReadonlyPrototypeMember(instance, key)) {
      continue;
    }
    instance[key] = val;
  }
}

function resolveWorksheetOnWorkbook(workbook: Workbook, idOrName?: string) {
  if (idOrName) {
    const direct = workbook.getSheetBySheetId(idOrName) ?? workbook.getSheetBySheetName(idOrName);
    if (direct) return direct;
  }
  return workbook.getActiveSheet() ?? workbook.getSheets()[0] ?? null;
}

function readRawWorkbookResources(workbook: Workbook): Array<{ name: string; data: string }> {
  const internalSnap = (workbook as unknown as { _snapshot?: IWorkbookData })._snapshot;
  return internalSnap?.resources ?? workbook.save().resources ?? [];
}

function formatIRangeToA1(range: IRange): string {
  const s = cellCoordsToA1(range.startRow, range.startColumn);
  const e = cellCoordsToA1(range.endRow, range.endColumn);
  return s === e ? s : `${s}:${e}`;
}

function normalizeSparklineGroupType(
  rawType: ISheetSparklineConfig['type'] | SparklineTypeEnum | string | undefined
): SparklineGroupType {
  const s = String(rawType ?? 'line').trim();
  if (
    s === 'column' ||
    s === 'bar' ||
    s === SparklineTypeEnum.BAR_CHART ||
    s.toUpperCase() === 'BAR_CHART'
  ) {
    return 'column';
  }
  if (
    s === 'winloss' ||
    s === 'winLoss' ||
    s === SparklineTypeEnum.WIN_LOSS_CHART ||
    s.toUpperCase() === 'WIN_LOSS_CHART'
  ) {
    return 'winloss';
  }
  if (s === 'pie' || s === SparklineTypeEnum.PIE_CHART || s.toUpperCase() === 'PIE_CHART') {
    return 'pie';
  }
  return 'line';
}

function isLikelyDateCellValue(val: unknown): boolean {
  if (typeof val === 'string') {
    const t = val.trim();
    if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(t)) return true;
    const parsed = Date.parse(t);
    return !Number.isNaN(parsed) && /\d{4}/.test(t);
  }
  if (typeof val === 'number' && val >= 25000 && val <= 80000) {
    return true;
  }
  return false;
}

export function collectWorkbookPivotConfigs(
  host: IFSheetFacadeHost,
  subUnitId?: string
): ISheetPivotConfig[] {
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const unitId = host.getId();
  const meta = tplSvc.getTemplateMetadata(unitId);
  const collected: ISheetPivotConfig[] = [];
  const seenIds = new Set<string>();

  const pushPivot = (raw: ISheetPivotConfig | undefined, fallbackId?: string) => {
    if (!raw) return;
    const pid = raw.id || fallbackId || raw.targetSheetId || `pivot_${collected.length + 1}`;
    if (seenIds.has(pid)) return;
    seenIds.add(pid);
    collected.push({ ...Tools.deepClone(raw), id: pid });
  };

  for (const piv of tplSvc.getPivots(unitId)) {
    pushPivot(piv);
  }
  for (const [pivSheetId, prov] of Object.entries(meta.pivotSources ?? {})) {
    pushPivot(
      {
        ...prov.config,
        sourceSheetId: prov.config.sourceSheetId || prov.sourceSheetId,
        targetSheetId: prov.config.targetSheetId || pivSheetId,
      },
      prov.config.id || pivSheetId
    );
  }

  if (collected.length === 0) {
    const pivRes = readRawWorkbookResources(host.getWorkbook()).find(
      (r) => r.name === YUDAO_SHEETS_PIVOTS
    );
    if (pivRes?.data) {
      try {
        const parsed = JSON.parse(pivRes.data);
        const list: ISheetPivotConfig[] = Array.isArray(parsed)
          ? parsed
          : Object.values(parsed ?? {}).flatMap((v) => (Array.isArray(v) ? v : []));
        for (const p of list) {
          pushPivot(p);
        }
      } catch {
        // Ignore malformed JSON
      }
    }
  }

  if (!subUnitId) return collected;
  return collected.filter(
    (p) =>
      p.targetSheetId === subUnitId ||
      p.sourceSheetId === subUnitId ||
      p.id === subUnitId
  );
}

export function collectWorkbookChartsWithResourceFallback(
  host: IFSheetFacadeHost
): ISheetFloatingChart[] {
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const meta = tplSvc.getTemplateMetadata(host.getId());
  if (meta.charts !== undefined) return meta.charts;
  const chartRes = readRawWorkbookResources(host.getWorkbook()).find(
    (r) => r.name === YUDAO_SHEETS_CHARTS
  );
  if (chartRes?.data) {
    try {
      const parsed = JSON.parse(chartRes.data);
      if (Array.isArray(parsed)) return parsed as ISheetFloatingChart[];
    } catch {
      // Ignore malformed JSON
    }
  }
  return [];
}

function formatGroupedPivotFieldValue(
  rawVal: unknown,
  groupCfg?: Record<string, any>
): string {
  const rawStr =
    rawVal === undefined || rawVal === null || rawVal === '' ? '(blank)' : String(rawVal);
  if (!groupCfg) return rawStr;

  if (Array.isArray(groupCfg.manualGroups) && groupCfg.manualGroups.length > 0) {
    for (const mg of groupCfg.manualGroups) {
      if (Array.isArray(mg?.items) && mg.items.some((it: unknown) => String(it) === rawStr)) {
        return String(mg.name ?? rawStr);
      }
    }
  }

  if (groupCfg.numberGroup) {
    const num = Number(rawVal);
    const ng = groupCfg.numberGroup as { start: number; end: number; by?: number; interval?: number };
    const step = Number(ng.by ?? ng.interval ?? 0);
    if (Number.isFinite(num) && Number.isFinite(step) && step > 0) {
      if (num < ng.start) return `<${ng.start}`;
      if (num > ng.end) return `>${ng.end}`;
      const bucketIdx = Math.floor((num - ng.start) / step);
      const low = ng.start + bucketIdx * step;
      const high = Math.min(ng.end, low + step);
      return `${low}-${high}`;
    }
  }

  const dateTypes: string[] = Array.isArray(groupCfg.dateTypes)
    ? groupCfg.dateTypes.map(String)
    : Array.isArray(groupCfg.excelUnits)
      ? groupCfg.excelUnits.map(String)
      : [];
  if (dateTypes.length > 0) {
    const parsedDate = parseFlexibleSheetDate(rawVal);
    if (parsedDate) {
      const primary = dateTypes[0].toLowerCase();
      if (primary === 'yearmonthdate' || primary === 'day' || primary === 'date') {
        return `${parsedDate.year}-${String(parsedDate.month).padStart(2, '0')}-${String(parsedDate.day).padStart(2, '0')}`;
      }
      if (primary === 'yearquarter' || primary.includes('quarter')) {
        const q = Math.floor((parsedDate.month - 1) / 3) + 1;
        return `${parsedDate.year}-Q${q}`;
      }
      if (primary === 'yearmonth' || primary === 'month') {
        return `${parsedDate.year}-${String(parsedDate.month).padStart(2, '0')}`;
      }
      if (primary === 'monthdate') {
        return `${String(parsedDate.month).padStart(2, '0')}-${String(parsedDate.day).padStart(2, '0')}`;
      }
      if (primary.includes('year')) {
        return String(parsedDate.year);
      }
    }
  }

  return rawStr;
}

export function computePivotHierarchyChartData(
  wb: Workbook,
  cfg: ISheetPivotConfig,
  fields: ISheetPivotSourceFieldInfo[]
): ISheetResolvedChartData {
  const rawRange = (cfg.sourceRange || 'A1:G10').trim();
  const bangIdx = rawRange.indexOf('!');
  const sheetName = bangIdx >= 0 ? rawRange.slice(0, bangIdx).replace(/^'|'$/g, '') : undefined;
  const rangePart = bangIdx >= 0 ? rawRange.slice(bangIdx + 1) : rawRange;
  const sourceSheet = resolveWorksheetOnWorkbook(wb, cfg.sourceSheetId ?? sheetName);
  const parsed = parseA1Range(rangePart);
  if (!sourceSheet || !parsed) {
    return { categories: [], series: [] };
  }

  const srcCells = sourceSheet.getConfig().cellData ?? {};
  const resolveColIdx = (spec: string | number | undefined): number => {
    if (typeof spec === 'number') return spec;
    if (typeof spec === 'string') {
      const m = /^src_field_(\d+)$/i.exec(spec);
      if (m) return Number.parseInt(m[1], 10);
      const vm = /^val_src_field_(\d+)$/i.exec(spec) ?? /^val_field_(\d+)$/i.exec(spec);
      if (vm) return Number.parseInt(vm[1], 10);
      const byName = fields.find(
        (f) => f.id === spec || f.name.toLowerCase() === spec.toLowerCase()
      );
      if (byName) return byName.index + parsed.startColumn;
    }
    return parsed.startColumn;
  };
  const normalizeToken = (spec: string | number): string => {
    if (typeof spec === 'number') return `src_field_${spec}`;
    const byName = fields.find(
      (f) => f.id === spec || f.name.toLowerCase() === spec.toLowerCase()
    );
    return byName ? byName.id : String(spec);
  };

  const rawRows =
    cfg.rowFields && cfg.rowFields.length > 0
      ? cfg.rowFields
      : cfg.rowDimCols && cfg.rowDimCols.length > 0
        ? cfg.rowDimCols
        : [];
  const rawCols =
    cfg.columnFields && cfg.columnFields.length > 0
      ? cfg.columnFields
      : cfg.colDimCols && cfg.colDimCols.length > 0
        ? cfg.colDimCols
        : [];
  const rawVals: ISheetPivotValueField[] =
    cfg.valueFields && cfg.valueFields.length > 0
      ? cfg.valueFields
      : cfg.valueCol !== undefined || cfg.aggFunc !== undefined
        ? [
            {
              ...(cfg.valueCol !== undefined ? { colIndex: cfg.valueCol, field: cfg.valueCol } : {}),
              aggFunc: cfg.aggFunc ?? 'SUM',
            },
          ]
        : [];

  if (rawRows.length === 0 && rawCols.length === 0 && rawVals.length === 0) {
    return { categories: [], series: [] };
  }

  const rowSpecs = rawRows.map((rf) => ({
    raw: String(rf),
    token: normalizeToken(rf),
    colIdx: resolveColIdx(rf),
  }));
  const colSpecs = rawCols.map((cf) => ({
    raw: String(cf),
    token: normalizeToken(cf),
    colIdx: resolveColIdx(cf),
  }));

  const hierarchyCollapse = ((cfg.proOptions as Record<string, any>)?.hierarchyCollapse ??
    {}) as {
    collapsedFields?: Record<string, boolean>;
    collapsedItems?: Record<string, Record<string, boolean>>;
    categoryLevelFieldId?: string;
  };
  const collapsedFields = hierarchyCollapse.collapsedFields ?? {};
  const collapsedItems = hierarchyCollapse.collapsedItems ?? {};

  let maxRowDepth = Math.max(0, rowSpecs.length - 1);
  if (hierarchyCollapse.categoryLevelFieldId && rowSpecs.length > 0) {
    const targetToken = normalizeToken(hierarchyCollapse.categoryLevelFieldId);
    const hitIdx = rowSpecs.findIndex(
      (rs) => rs.token === targetToken || rs.raw === hierarchyCollapse.categoryLevelFieldId
    );
    if (hitIdx >= 0) {
      maxRowDepth = hitIdx;
    }
  }

  const groupConfigs = (cfg.proGroupConfigs ?? {}) as Record<string, any>;
  const proFilters = (cfg.proFilters ?? {}) as Record<string, any>;
  const proFieldSettings = (cfg.proFieldSettings ?? {}) as Record<string, any>;

  const effectiveVals =
    rawVals.length > 0
      ? rawVals.map((vf, idx) => {
          const base = vf.field ?? vf.colIndex ?? idx;
          const valId = typeof base === 'number' ? `val_field_${base}` : `val_${base}`;
          const colIdx = resolveColIdx(vf.colIndex ?? vf.field);
          const fMeta = fields.find((f) => f.index + parsed.startColumn === colIdx);
          const settingOverride = proFieldSettings[valId] ?? proFieldSettings[String(base)] ?? {};
          const agg = String(
            settingOverride.subtotalType ?? vf.aggFunc ?? 'SUM'
          ).toUpperCase();
          const label =
            settingOverride.displayName ??
            vf.name ??
            fMeta?.displayName ??
            `Values ${idx + 1}`;
          return { valId, baseKey: String(base), colIdx, agg, label };
        })
      : [
          {
            valId: 'val_count',
            baseKey: 'count',
            colIdx: parsed.startColumn,
            agg: 'COUNT',
            label: 'Count',
          },
        ];

  interface ICellAggBucket {
    sum: number;
    count: number;
    min: number;
    max: number;
  }

  const categoryOrder: string[] = [];
  const categorySet = new Set<string>();
  const seriesOrder: string[] = [];
  const seriesSet = new Set<string>();
  const buckets = new Map<string, ICellAggBucket>();

  const rowPassesManualFilters = (r: number): boolean => {
    for (const [fKey, fEntry] of Object.entries(proFilters)) {
      if (fEntry?.manualFilter && !fEntry.manualFilter.isAll) {
        const expected = new Set<string>((fEntry.manualFilter.expected ?? []).map(String));
        const fCol = resolveColIdx(fKey);
        const fToken = normalizeToken(fKey);
        const cellLabel = formatGroupedPivotFieldValue(
          srcCells[r]?.[fCol]?.v,
          groupConfigs[fToken] ?? groupConfigs[fKey]
        );
        if (!expected.has(cellLabel)) {
          return false;
        }
      }
    }
    return true;
  };

  for (let r = parsed.startRow + 1; r <= parsed.endRow; r++) {
    if (!rowPassesManualFilters(r)) continue;

    let categoryKey = 'Total';
    if (rowSpecs.length > 0) {
      const parts: string[] = [];
      for (let lvl = 0; lvl <= maxRowDepth && lvl < rowSpecs.length; lvl++) {
        const rs = rowSpecs[lvl];
        const gCfg = groupConfigs[rs.token] ?? groupConfigs[rs.raw];
        const valStr = formatGroupedPivotFieldValue(srcCells[r]?.[rs.colIdx]?.v, gCfg);
        parts.push(valStr);
        const isFieldCollapsed = Boolean(
          collapsedFields[rs.token] || collapsedFields[rs.raw]
        );
        const itemMap = collapsedItems[rs.token] ?? collapsedItems[rs.raw];
        const isItemCollapsed = Boolean(itemMap?.[valStr]);
        if (isFieldCollapsed || isItemCollapsed) {
          break;
        }
      }
      categoryKey = parts.join(' / ');
    }

    if (!categorySet.has(categoryKey)) {
      categorySet.add(categoryKey);
      categoryOrder.push(categoryKey);
    }

    const colPrefix =
      colSpecs.length > 0
        ? colSpecs
            .map((cs) =>
              formatGroupedPivotFieldValue(
                srcCells[r]?.[cs.colIdx]?.v,
                groupConfigs[cs.token] ?? groupConfigs[cs.raw]
              )
            )
            .join(' / ')
        : '';

    for (const vf of effectiveVals) {
      const seriesName =
        colPrefix && effectiveVals.length > 1
          ? `${colPrefix} - ${vf.label}`
          : colPrefix || vf.label;
      if (!seriesSet.has(seriesName)) {
        seriesSet.add(seriesName);
        seriesOrder.push(seriesName);
      }

      const bKey = `${seriesName}:::${categoryKey}`;
      let b = buckets.get(bKey);
      if (!b) {
        b = {
          sum: 0,
          count: 0,
          min: Number.POSITIVE_INFINITY,
          max: Number.NEGATIVE_INFINITY,
        };
        buckets.set(bKey, b);
      }
      if (vf.agg === 'COUNT' || vf.agg === 'COUNTA') {
        const rawCell = srcCells[r]?.[vf.colIdx]?.v;
        if (rawCell !== undefined && rawCell !== null && rawCell !== '') {
          b.count += 1;
          b.sum += 1;
        }
      } else {
        const num = Number(srcCells[r]?.[vf.colIdx]?.v ?? 0);
        if (Number.isFinite(num)) {
          b.sum += num;
          b.count += 1;
          if (num < b.min) b.min = num;
          if (num > b.max) b.max = num;
        }
      }
    }
  }

  const readBucketVal = (seriesName: string, cat: string, agg: string): number => {
    const b = buckets.get(`${seriesName}:::${cat}`);
    if (!b || b.count === 0) return 0;
    if (agg === 'COUNT' || agg === 'COUNTA') return b.count;
    if (agg === 'AVERAGE' || agg === 'AVG') return Math.round((b.sum / b.count) * 10000) / 10000;
    if (agg === 'MIN') return Number.isFinite(b.min) ? b.min : 0;
    if (agg === 'MAX') return Number.isFinite(b.max) ? b.max : 0;
    return Math.round(b.sum * 10000) / 10000;
  };

  if (rowSpecs.length > 0) {
    const firstRow = rowSpecs[0];
    const sortRule =
      proFieldSettings[firstRow.token]?.sort ?? proFieldSettings[firstRow.raw]?.sort;
    if (sortRule?.type) {
      const dir = String(sortRule.type).toLowerCase().includes('desc') ? -1 : 1;
      categoryOrder.sort((a, b) => a.localeCompare(b) * dir);
    }
  }

  const primaryAgg = effectiveVals[0]?.agg ?? 'SUM';
  const showDataAsMap = (cfg.proShowDataAs ?? {}) as Record<string, any>;
  const primaryShowAs =
    showDataAsMap[effectiveVals[0]?.valId] ?? showDataAsMap[effectiveVals[0]?.baseKey];

  const series = seriesOrder.map((sName, sIdx) => {
    const vf = effectiveVals[Math.min(sIdx, effectiveVals.length - 1)] ?? effectiveVals[0];
    const rawValues = categoryOrder.map((cat) =>
      readBucketVal(sName, cat, vf?.agg ?? primaryAgg)
    );
    if (
      primaryShowAs?.type === PivotShowAsTypeEnum.percentOfGrandTotal ||
      primaryShowAs?.type === 'percentOfGrandTotal'
    ) {
      const grand = rawValues.reduce((acc, v) => acc + v, 0) || 1;
      return {
        name: sName,
        values: rawValues.map((v) => Math.round((v / grand) * 10000) / 100),
      };
    }
    return {
      name: sName,
      values: rawValues,
    };
  });

  return {
    categories: categoryOrder,
    series,
  };
}

export interface ISparklineGroupDescriptor {
  id: string;
  sheetId: string;
  memberLocations: string[];
  configs: ISheetSparklineConfig[];
}

export function collectSheetSparklineGroupDescriptors(
  host: IFSheetFacadeHost,
  subUnitId?: string
): ISparklineGroupDescriptor[] {
  const wb = host.getWorkbook();
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const meta = tplSvc.getTemplateMetadata(host.getId());

  const targetSheets = subUnitId
    ? (() => {
        const sh = wb.getSheetBySheetId(subUnitId) ?? wb.getSheetBySheetName(subUnitId);
        return sh ? [sh] : [];
      })()
    : wb.getSheets();

  let resourceSparkMap: Record<string, ISheetSparklineConfig[]> | undefined;
  if (meta.sparklines === undefined) {
    const resItem = readRawWorkbookResources(wb).find((r) => r.name === YUDAO_SHEETS_SPARKLINES);
    if (resItem?.data) {
      try {
        const parsed = JSON.parse(resItem.data);
        if (Array.isArray(parsed)) {
          resourceSparkMap = {};
          const fallbackSid = wb.getSheets()[0]?.getSheetId() ?? '';
          for (const entry of parsed) {
            const sid = String(entry?.sheetId ?? fallbackSid);
            if (sid) (resourceSparkMap[sid] ??= []).push(entry);
          }
        } else if (parsed && typeof parsed === 'object') {
          resourceSparkMap = parsed as Record<string, ISheetSparklineConfig[]>;
        }
      } catch {
        // Ignore malformed JSON
      }
    }
  }

  const out: ISparklineGroupDescriptor[] = [];

  for (const sheet of targetSheets) {
    const sid = sheet.getSheetId();
    const sname = sheet.getName();
    const sourceMap = meta.sparklines ?? resourceSparkMap ?? {};
    const rawList = sourceMap[sid] ?? (sname ? sourceMap[sname] : undefined) ?? [];

    const sheetConfigs: ISheetSparklineConfig[] = rawList.map((sp) => ({
      ...Tools.deepClone(sp),
      sheetId: sid,
    }));
    const seenLocs = new Set(
      sheetConfigs
        .map((sp) => (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase())
        .filter(Boolean)
    );

    const cells = sheet.getConfig().cellData ?? {};
    for (const [rk, rowObj] of Object.entries(cells)) {
      const r = Number(rk);
      if (Number.isNaN(r) || !rowObj) continue;
      for (const [ck, cell] of Object.entries(rowObj)) {
        const c = Number(ck);
        if (Number.isNaN(c) || !cell) continue;
        const spMeta = getCellYudaoMeta(cell)?.sparkline;
        if (!spMeta?.dataRange) continue;
        const cellRef = (
          spMeta.sqref ||
          spMeta.locationRef ||
          spMeta.location ||
          cellCoordsToA1(r, c)
        ).trim();
        if (!seenLocs.has(cellRef.toUpperCase())) {
          seenLocs.add(cellRef.toUpperCase());
          sheetConfigs.push({
            ...Tools.deepClone(spMeta),
            location: cellRef,
            locationRef: cellRef,
            sqref: cellRef,
            sheetId: sid,
          });
        }
      }
    }

    if (sheetConfigs.length === 0) continue;

    const buckets = new Map<
      string,
      { explicitId?: string; locations: string[]; configs: ISheetSparklineConfig[] }
    >();

    sheetConfigs.forEach((sp, idx) => {
      const loc = (sp.sqref || sp.locationRef || sp.location || `idx_${idx}`).trim();
      const normType = normalizeSparklineGroupType(sp.type);
      const bucketKey = sp.groupId
        ? `id::${sp.groupId}`
        : `auto::${sid}::${normType}::${(sp.colorSeries ?? sp.color ?? '').trim().toUpperCase()}::${(sp.colorNegative ?? sp.negativeColor ?? '').trim().toUpperCase()}::${(sp.colorMarkers ?? sp.markerColor ?? '').trim().toUpperCase()}::${[
            sp.displayXAxis ? 1 : 0,
            sp.markers ? 1 : 0,
            sp.showHighPoint ? 1 : 0,
            sp.showLowPoint ? 1 : 0,
            sp.showFirstPoint ? 1 : 0,
            sp.showLastPoint ? 1 : 0,
          ].join('')}`;

      let bucket = buckets.get(bucketKey);
      if (!bucket) {
        bucket = {
          explicitId: sp.groupId,
          locations: [],
          configs: [],
        };
        buckets.set(bucketKey, bucket);
      }
      bucket.locations.push(loc.toUpperCase());
      bucket.configs.push(sp);
    });

    for (const bucket of buckets.values()) {
      const safeLocToken = bucket.locations.join('_').replace(/[^A-Za-z0-9_]/g, '_');
      const groupId = bucket.explicitId || `spgrp_${sid}_${safeLocToken}`;
      out.push({
        id: groupId,
        sheetId: sid,
        memberLocations: bucket.locations,
        configs: bucket.configs,
      });
    }
  }

  return out;
}

// ============================================================================
// 1. FSheetPivotChart & FSheetPivotChartBuilder
// ============================================================================

export class FSheetPivotChartBuilder {
  private _id?: string;
  private _hostSheetId?: string;
  private _sourceSheetId?: string;
  private _sourceRange?: string;
  private _pivotTableId?: string;
  private _pivotTableSubUnitId?: string;
  private _sourceKind: PivotChartSourceKind = PivotChartSourceKind.Range;
  private _locked = false;
  private _type: string;
  private _title = '';
  private _subtitle?: string;
  private _theme?: string;
  private _palette?: string[];
  private _appearance?: Record<string, any>;
  private _left = 360;
  private _top = 32;
  private _width = 480;
  private _height = 300;
  private _anchorSpec?: ChartAnchorSpec;
  private _hasAbsPos = false;
  private _controls: IPivotChartControls = normalizePivotChartControls({});
  private _spec: Record<string, any> = {};

  constructor(
    type: ChartTypeString | SheetFloatingChartType | string = 'column',
    private readonly _host: IFSheetFacadeHost,
    defaultHostSheetId?: string,
    initialInfo?: Partial<ISheetPivotChartInfo>
  ) {
    this._type = String(type || 'column');
    this._hostSheetId = defaultHostSheetId;
    if (initialInfo) {
      if (initialInfo.id) this._id = initialInfo.id;
      if (initialInfo.sheetId) this._hostSheetId = initialInfo.sheetId;
      if (initialInfo.sourceSheetId) this._sourceSheetId = initialInfo.sourceSheetId;
      if (initialInfo.dataRange) this._sourceRange = initialInfo.dataRange;
      if (initialInfo.pivotTableId || initialInfo.pivotId) {
        const pid = initialInfo.pivotTableId || initialInfo.pivotId;
        if (pid && !pid.startsWith('owned_pivot_')) {
          this._pivotTableId = pid;
          this._pivotTableSubUnitId = initialInfo.pivotTableSubUnitId;
          this._sourceKind = PivotChartSourceKind.PivotTable;
        }
      }
      if (initialInfo.sourceKind !== undefined) {
        this._sourceKind = initialInfo.sourceKind;
      }
      if (initialInfo.title) this._title = initialInfo.title;
      if (initialInfo.subtitle) this._subtitle = initialInfo.subtitle;
      if (initialInfo.theme) this._theme = initialInfo.theme;
      if (initialInfo.palette) this._palette = [...initialInfo.palette];
      if (initialInfo.appearance) this._appearance = Tools.deepClone(initialInfo.appearance);
      if (typeof initialInfo.left === 'number') this._left = initialInfo.left;
      if (typeof initialInfo.top === 'number') this._top = initialInfo.top;
      if (typeof initialInfo.width === 'number') this._width = initialInfo.width;
      if (typeof initialInfo.height === 'number') this._height = initialInfo.height;
      if (initialInfo.controls) {
        this._controls = normalizePivotChartControls(this._controls, initialInfo.controls);
      }
      if (initialInfo.config) this._spec = Tools.deepClone(initialInfo.config);
    }
  }

  _lockSource(): this {
    this._locked = true;
    return this;
  }

  private _assertSourceEditable(methodName: string): void {
    if (this._locked) {
      throw new Error(`Cannot call ${methodName} on a source-locked PivotChart Builder.`);
    }
  }

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setSource(source: SheetChartSourceInput): this {
    this._assertSourceEditable('setSource');
    this._sourceKind = PivotChartSourceKind.Range;
    this._pivotTableId = undefined;
    this._pivotTableSubUnitId = undefined;
    if (typeof source === 'string') {
      const bang = source.indexOf('!');
      if (bang >= 0) {
        const sname = source.slice(0, bang).replace(/^'|'$/g, '');
        const sh = resolveWorksheetOnWorkbook(this._host.getWorkbook(), sname);
        if (sh) this._sourceSheetId = sh.getSheetId();
        this._sourceRange = source.slice(bang + 1);
      } else {
        this._sourceRange = source.trim();
      }
      return this;
    }
    if ('startRow' in (source as any) && 'endRow' in (source as any)) {
      this._sourceRange = formatIRangeToA1(source as IRange);
      return this;
    }
    const obj = source as { sheetId?: string; sheetName?: string; range: string | IRange };
    if (obj.sheetId || obj.sheetName) {
      const sh = resolveWorksheetOnWorkbook(this._host.getWorkbook(), obj.sheetId ?? obj.sheetName);
      if (sh) this._sourceSheetId = sh.getSheetId();
    }
    this._sourceRange =
      typeof obj.range === 'string' ? obj.range.trim() : formatIRangeToA1(obj.range);
    return this;
  }

  setPivotTable(
    pivotTable:
      | {
          getPivotTableId?: () => string;
          getId?: () => string;
          pivotTableId?: string;
          subUnitId?: string;
          getTargetCellInfo?: () => { subUnitId: string };
        }
      | string
  ): this {
    this._assertSourceEditable('setPivotTable');
    const pid =
      typeof pivotTable === 'string'
        ? pivotTable
        : (pivotTable.getPivotTableId?.() ??
          pivotTable.pivotTableId ??
          pivotTable.getId?.() ??
          '');
    this._pivotTableId = pid;
    if (typeof pivotTable === 'object' && pivotTable) {
      this._pivotTableSubUnitId =
        pivotTable.getTargetCellInfo?.()?.subUnitId ?? pivotTable.subUnitId;
    }
    this._sourceKind = PivotChartSourceKind.PivotTable;
    return this;
  }

  setPivotTableReference(ref: { unitId?: string; subUnitId?: string; pivotTableId: string }): this {
    this._assertSourceEditable('setPivotTableReference');
    if (ref.unitId && ref.unitId !== this._host.getId()) {
      throw new Error(`Cross-workbook PivotTable reference is not supported: ${ref.unitId}`);
    }
    this._pivotTableId = ref.pivotTableId;
    if (ref.subUnitId) this._pivotTableSubUnitId = ref.subUnitId;
    this._sourceKind = PivotChartSourceKind.PivotTable;
    return this;
  }

  setTitle(title: string | { text?: string }): this {
    this._title = typeof title === 'string' ? title : (title.text ?? '');
    return this;
  }

  clearTitle(): this {
    this._title = '';
    delete this._spec.title;
    return this;
  }

  setSubtitle(subtitle: string | { text?: string }): this {
    this._subtitle = typeof subtitle === 'string' ? subtitle : subtitle.text;
    return this;
  }

  clearSubtitle(): this {
    this._subtitle = undefined;
    delete this._spec.subtitle;
    return this;
  }

  setTheme(theme: string): this {
    this._theme = theme;
    return this;
  }

  clearTheme(): this {
    this._theme = undefined;
    return this;
  }

  setPalette(colors: readonly string[]): this {
    this._palette = [...colors];
    return this;
  }

  clearPalette(): this {
    this._palette = undefined;
    return this;
  }

  setLegend(val: boolean | string | Record<string, any>): this {
    this._spec.legend = val;
    return this;
  }

  clearLegend(): this {
    delete this._spec.legend;
    return this;
  }

  setAppearance(value: Record<string, any>): this {
    this._appearance = { ...(this._appearance ?? {}), ...Tools.deepClone(value) };
    return this;
  }

  clearAppearance(target?: string): this {
    if (!target) {
      this._appearance = undefined;
    } else if (this._appearance) {
      delete this._appearance[target];
    }
    return this;
  }

  setAutoGradientFill(enabled: boolean): this {
    this._spec.autoGradientFill = Boolean(enabled);
    return this;
  }

  resetAutoGradientFill(): this {
    delete this._spec.autoGradientFill;
    return this;
  }

  setInvalidValueStrategy(strategy: string): this {
    this._spec.invalidValueStrategy = strategy;
    return this;
  }

  resetInvalidValueStrategy(): this {
    delete this._spec.invalidValueStrategy;
    return this;
  }

  setControls(controls: Partial<IPivotChartControls>): this {
    this._controls = normalizePivotChartControls(this._controls, controls);
    return this;
  }

  setFieldButtonsVisible(visible: boolean): this {
    this._controls = normalizePivotChartControls(this._controls, {
      fieldButtonsVisible: Boolean(visible),
      showFieldButtons: Boolean(visible),
    });
    return this;
  }

  setExpandCollapseButtonsVisible(visible: boolean): this {
    this._controls = normalizePivotChartControls(this._controls, {
      expandCollapseButtonsVisible: Boolean(visible),
      showExpandCollapseButtons: Boolean(visible),
    });
    return this;
  }

  setPosition(anchor: ChartAnchorSpec): this;
  setPosition(row: number, column: number, rowOffset?: number, columnOffset?: number): this;
  setPosition(
    anchorOrRow: ChartAnchorSpec | number,
    column?: number,
    rowOffset = 0,
    columnOffset = 0
  ): this {
    this._anchorSpec =
      typeof anchorOrRow === 'number'
        ? {
            row: Math.max(0, Math.floor(anchorOrRow)),
            column: Math.max(0, Math.floor(column ?? 0)),
            rowOffset,
            columnOffset,
          }
        : anchorOrRow;
    this._hasAbsPos = false;
    return this;
  }

  setAbsolutePosition(left: number, top: number): this {
    this._left = left;
    this._top = top;
    this._hasAbsPos = true;
    this._anchorSpec = undefined;
    return this;
  }

  setSize(width: number, height: number): this {
    this._width = width;
    this._height = height;
    return this;
  }

  build(): ISheetPivotChartInfo {
    const wb = this._host.getWorkbook();
    const hostSheet = resolveWorksheetOnWorkbook(wb, this._hostSheetId);
    const resolvedHostSheetId = hostSheet?.getSheetId() || this._hostSheetId || '';
    const sourceSheet = resolveWorksheetOnWorkbook(wb, this._sourceSheetId ?? resolvedHostSheetId);
    const resolvedSourceSheetId = sourceSheet?.getSheetId() || resolvedHostSheetId;

    let left = this._left;
    let top = this._top;
    if (this._anchorSpec && !this._hasAbsPos) {
      const pt = resolveAnchorToPositionPx(wb, resolvedHostSheetId, this._anchorSpec);
      left = pt.left;
      top = pt.top;
    }

    const chartType = normalizeChartTypeString(this._type);
    const id = this._id || `pivot_chart_${generateRandomId(6)}`;
    const pivotId =
      this._sourceKind === PivotChartSourceKind.PivotTable
        ? this._pivotTableId || `pivot_missing_${id}`
        : `owned_pivot_${id}`;

    let resolvedPivotTableSubUnitId = this._pivotTableSubUnitId;
    if (
      this._sourceKind === PivotChartSourceKind.PivotTable &&
      this._pivotTableId &&
      !resolvedPivotTableSubUnitId
    ) {
      const foundPiv = collectWorkbookPivotConfigs(this._host).find(
        (p) => p.id === this._pivotTableId || p.targetSheetId === this._pivotTableId
      );
      if (foundPiv) {
        resolvedPivotTableSubUnitId = foundPiv.targetSheetId || foundPiv.sourceSheetId;
      }
    }

    return {
      id,
      type: this._type,
      chartType,
      proChartType: this._type,
      sheetId: resolvedHostSheetId,
      sourceSheetId: resolvedSourceSheetId,
      pivotId,
      pivotTableId: this._pivotTableId,
      ...(resolvedPivotTableSubUnitId ? { pivotTableSubUnitId: resolvedPivotTableSubUnitId } : {}),
      sourceKind: this._sourceKind,
      ...(this._sourceRange ? { dataRange: this._sourceRange } : {}),
      categoryRange: 'A2:A10',
      valueRange: 'B2:B10',
      title: this._title || 'Pivot Chart',
      ...(this._subtitle ? { subtitle: this._subtitle } : {}),
      ...(this._theme ? { theme: this._theme } : {}),
      ...(this._palette ? { palette: [...this._palette] } : {}),
      ...(this._appearance ? { appearance: Tools.deepClone(this._appearance) } : {}),
      left,
      top,
      width: this._width,
      height: this._height,
      controls: Tools.deepClone(this._controls),
      proSpec: {
        ...Tools.deepClone(this._spec),
        sourceKind: this._sourceKind,
        pivotTableId: this._pivotTableId,
        ...(resolvedPivotTableSubUnitId ? { pivotTableSubUnitId: resolvedPivotTableSubUnitId } : {}),
        ownedPivotId: pivotId,
        controls: Tools.deepClone(this._controls),
      },
      config: Tools.deepClone(this._spec),
    };
  }
}

export interface IFSheetPivotChartSlicerMixin {
  newSlicer(fieldId?: string): FSheetSlicerBuilder;
  newTimeline(fieldId?: string): FSheetTimelineBuilder;
}

export interface FSheetPivotChart extends ISheetFloatingChart, IFSheetPivotChartSlicerMixin {}

export class FSheetPivotChart extends FChart implements IFSheetPivotChartSlicerMixin {
  declare private readonly _fallbackPivotId: string;

  constructor(
    host: IFSheetFacadeHost,
    initialConfig: ISheetFloatingChart,
    facadeMode: 'enterprise' | 'pro' = 'enterprise'
  ) {
    super(host, initialConfig, facadeMode);
    Object.defineProperty(this, '_fallbackPivotId', {
      value: initialConfig.pivotId ?? '',
      enumerable: false,
      configurable: true,
    });
  }

  get unitId(): string {
    return this._host.getId();
  }

  get subUnitId(): string {
    return this._syncFromStore().sheetId || '';
  }

  get pivotChartId(): string {
    return this._chartId;
  }

  protected override _syncFromStore(): ISheetFloatingChart {
    const live = collectWorkbookChartsWithResourceFallback(this._host).find(
      (c) => c.id === this._chartId
    );
    if (live) {
      syncOwnProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {};
    for (const k of Object.keys(this)) {
      if (!k.startsWith('_')) {
        fallback[k] = (this as Record<string, any>)[k];
      }
    }
    return fallback as ISheetFloatingChart;
  }

  getPivotChartId(): string {
    return this._chartId;
  }

  getPivotId(): string {
    return this._syncFromStore().pivotId ?? this._fallbackPivotId;
  }

  getChartType(): SheetFloatingChartType {
    return this._syncFromStore().chartType;
  }

  getSourceKind(): PivotChartSourceKind {
    const cfg = this._syncFromStore();
    const spec = (cfg.proSpec as Record<string, any>) ?? {};
    if (spec.sourceKind === PivotChartSourceKind.Range) {
      return PivotChartSourceKind.Range;
    }
    if (spec.sourceKind === PivotChartSourceKind.PivotTable) {
      return PivotChartSourceKind.PivotTable;
    }
    const pid = this.getPivotId();
    return pid && !pid.startsWith('owned_pivot_')
      ? PivotChartSourceKind.PivotTable
      : PivotChartSourceKind.Range;
  }

  isLinkedToPivotTable(): boolean {
    return this.getSourceKind() === PivotChartSourceKind.PivotTable;
  }

  getPivotTableReference(): IPivotChartPivotTableReference | undefined {
    if (!this.isLinkedToPivotTable()) {
      return undefined;
    }
    const cfg = this._syncFromStore();
    const spec = (cfg.proSpec as Record<string, any>) ?? {};
    const pid = (spec.pivotTableId as string | undefined) || this.getPivotId();
    if (!pid || pid.startsWith('owned_pivot_')) {
      return undefined;
    }
    const livePiv = this.getPivotTable();
    const subUnitId =
      livePiv?.getTargetCellInfo().subUnitId ||
      (spec.pivotTableSubUnitId as string | undefined) ||
      cfg.sourceSheetId ||
      cfg.sheetId ||
      '';
    return {
      pivotTableId: pid,
      subUnitId,
    };
  }

  getPivotTable(): FPivotTable | null {
    if (!this.isLinkedToPivotTable()) {
      return null;
    }
    const pid =
      ((this._syncFromStore().proSpec as Record<string, any>)?.pivotTableId as string | undefined) ||
      this.getPivotId();
    if (!pid || pid.startsWith('owned_pivot_')) return null;
    const found = collectWorkbookPivotConfigs(this._host).find(
      (p) => p.id === pid || p.targetSheetId === pid
    );
    if (!found) return null;
    return new FPivotTable(this._host, found, 'pro');
  }

  getSourceRangeInfo():
    | {
        unitId: string;
        subUnitId: string;
        sheetName: string;
        range: IRange;
      }
    | undefined {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return undefined;
    return piv.getSourceRangeInfo();
  }

  async setSourceRange(
    source:
      | string
      | { unitId?: string; subUnitId?: string; sheetName?: string; range: IRange }
  ): Promise<boolean> {
    if (
      typeof source === 'object' &&
      source !== null &&
      source.unitId &&
      source.unitId !== this.unitId
    ) {
      return false;
    }
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setSourceRange(source);
    if (ok) {
      if (!this.isLinkedToPivotTable()) {
        const nextRangeA1 =
          typeof source === 'string' ? source.trim() : formatIRangeToA1(source.range);
        const nextSubUnitId =
          typeof source === 'object' && source
            ? (source.subUnitId ??
              (source.sheetName
                ? resolveWorksheetOnWorkbook(this._host.getWorkbook(), source.sheetName)?.getSheetId()
                : undefined))
            : undefined;
        this._applyChartPatch({
          dataRange: nextRangeA1,
          ...(nextSubUnitId ? { sourceSheetId: nextSubUnitId } : {}),
        });
      }
      this._syncVisualRangesFromReport(piv);
    }
    return ok;
  }

  private _resolveEffectiveReportPivot(): FPivotTable | null {
    if (this.isLinkedToPivotTable()) {
      return this.getPivotTable();
    }
    const ownedId = this.getPivotId() || `owned_pivot_${this._chartId}`;
    const existing = collectWorkbookPivotConfigs(this._host).find((p) => p.id === ownedId);
    if (existing) {
      return new FPivotTable(this._host, existing, 'pro');
    }
    const cfg = this._syncFromStore();
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const created: ISheetPivotConfig = {
      id: ownedId,
      sourceSheetId: cfg.sourceSheetId || cfg.sheetId,
      sourceRange: cfg.dataRange || 'A1:G20',
      rowFields: [],
      columnFields: [],
      valueFields: [],
      filterFields: [],
    };
    const meta = tplSvc.getTemplateMetadata(this._host.getId());
    tplSvc.setTemplateMetadata(this._host.getId(), {
      ...meta,
      pivots: [...(meta.pivots ?? []), created],
    });
    return new FPivotTable(this._host, created, 'pro');
  }

  _syncVisualRangesFromReport(pivot?: FPivotTable | null): void {
    const effPivot = pivot ?? this._resolveEffectiveReportPivot();
    if (!effPivot) return;
    const cfg = this._syncFromStore();
    const pivCfg = effPivot.getConfig();
    const wb = this._host.getWorkbook();
    const pivotSheetId = pivCfg.targetSheetId || cfg.sourceSheetId || cfg.sheetId || '';
    const pivotSheet = resolveWorksheetOnWorkbook(wb, pivotSheetId);
    const built = buildPivotLinkedChart(
      pivotSheet?.getConfig() ?? {},
      pivCfg,
      pivotSheetId
    );
    const resolvedHierarchyData = computePivotHierarchyChartData(
      wb,
      pivCfg,
      effPivot.getSourceFieldsInfo()
    );
    const nextSpec = Tools.deepClone((cfg.proSpec as Record<string, any>) ?? {});
    nextSpec.pivotResolvedData = resolvedHierarchyData;
    this._applyChartPatch({
      ...(built
        ? {
            categoryRange: built.categoryRange,
            valueRange: built.valueRange,
          }
        : {}),
      proSpec: nextSpec,
    });
    fireSheetsProEvent(this._host.getInjector(), 'PivotChartChanged', {
      unitId: this._host.getId(),
      subUnitId: cfg.sheetId || '',
      pivotChartId: this._chartId,
      pivotChart: this,
    });
  }

  getDataState(): 'ready' | 'empty' | 'sourceMissing' {
    if (this.isLinkedToPivotTable() && !this.getPivotTable()) {
      return 'sourceMissing';
    }
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return 'sourceMissing';
    const hasFields =
      piv.getRowFields().length > 0 ||
      piv.getColumnFields().length > 0 ||
      piv.getValueFields().length > 0;
    return hasFields ? 'ready' : 'empty';
  }

  getControls(): Required<
    Pick<
      IPivotChartControls,
      | 'fieldButtonsVisible'
      | 'expandCollapseButtonsVisible'
      | 'showFieldButtons'
      | 'showExpandCollapseButtons'
      | 'showLegendFieldButtons'
      | 'showAxisFieldButtons'
      | 'showValueFieldButtons'
      | 'showReportFilterFieldButtons'
    >
  > {
    const spec = (this._syncFromStore().proSpec as Record<string, any>) ?? {};
    return normalizePivotChartControls(spec.controls ?? {});
  }

  setControls(controls: Partial<IPivotChartControls>): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    spec.controls = normalizePivotChartControls(spec.controls ?? {}, controls);
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  setFieldButtonsVisible(visible: boolean): this {
    return this.setControls({
      fieldButtonsVisible: Boolean(visible),
      showFieldButtons: Boolean(visible),
    });
  }

  setExpandCollapseButtonsVisible(visible: boolean): this {
    return this.setControls({
      expandCollapseButtonsVisible: Boolean(visible),
      showExpandCollapseButtons: Boolean(visible),
    });
  }

  override setTitle(
    title: string | { text?: string; position?: string; visible?: boolean }
  ): this {
    super.setTitle(title);
    return this;
  }

  override setPosition(
    anchorOrLeft: ChartAnchorSpec | number,
    top?: number,
    width?: number,
    height?: number
  ): this {
    super.setPosition(anchorOrLeft, top, width, height);
    return this;
  }

  override getInfo(): ISheetPivotChartInfo {
    const cfg = this._syncFromStore();
    const spec = (cfg.proSpec as Record<string, any>) ?? {};
    const ref = this.getPivotTableReference();
    return {
      ...Tools.deepClone(cfg),
      type: (cfg.proChartType ?? cfg.chartType) as ChartTypeString,
      sourceKind: this.getSourceKind(),
      ...(ref
        ? {
            pivotTableId: ref.pivotTableId,
            pivotTableSubUnitId: ref.subUnitId,
          }
        : {}),
      controls: this.getControls(),
      config: Tools.deepClone(spec),
    };
  }

  override toBuilder(type?: ChartTypeString | SheetFloatingChartType | string): any {
    const info = this.getInfo();
    const targetType = type !== undefined ? String(type) : info.type;
    return new FSheetPivotChartBuilder(targetType, this._host, info.sheetId, info)._lockSource();
  }

  override async update(info: Partial<ISheetPivotChartInfo>): Promise<this> {
    if (!info || typeof info !== 'object') {
      throw new Error('PivotChart update info is required.');
    }
    const curKind = this.getSourceKind();
    if (info.sourceKind !== undefined && info.sourceKind !== curKind) {
      throw new Error('PivotChart sourceKind is locked and cannot be changed via update().');
    }
    const curRef = this.getPivotTableReference();
    if (
      curKind === PivotChartSourceKind.PivotTable &&
      info.pivotTableId !== undefined &&
      curRef &&
      info.pivotTableId !== curRef.pivotTableId
    ) {
      throw new Error('Linked PivotChart pivotTableId is locked and cannot be changed via update().');
    }

    const cur = this._syncFromStore();
    const curSpec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    const nextSpec: Record<string, any> = {
      ...curSpec,
      ...(info.config ? Tools.deepClone(info.config) : {}),
      ...(info.proSpec ? Tools.deepClone(info.proSpec as Record<string, any>) : {}),
      sourceKind: curKind,
      ...(curRef
        ? {
            pivotTableId: curRef.pivotTableId,
            pivotTableSubUnitId: curRef.subUnitId,
          }
        : {}),
      ownedPivotId: this.getPivotId(),
    };
    if (curSpec.pivotResolvedData && !nextSpec.pivotResolvedData) {
      nextSpec.pivotResolvedData = curSpec.pivotResolvedData;
    }
    if (info.controls) {
      nextSpec.controls = normalizePivotChartControls(curSpec.controls ?? {}, info.controls);
    } else if (!nextSpec.controls) {
      nextSpec.controls = normalizePivotChartControls(curSpec.controls ?? {});
    }

    const nextTypeStr =
      info.type !== undefined
        ? String(info.type)
        : info.proChartType ?? cur.proChartType ?? cur.chartType;

    const patch: Partial<ISheetFloatingChart> = {
      chartType: normalizeChartTypeString(nextTypeStr),
      proChartType: nextTypeStr,
      ...(info.title !== undefined ? { title: info.title } : {}),
      ...('subtitle' in info ? { subtitle: info.subtitle } : {}),
      ...('theme' in info ? { theme: info.theme } : {}),
      ...('palette' in info ? { palette: info.palette ? [...info.palette] : undefined } : {}),
      ...('appearance' in info
        ? { appearance: info.appearance ? Tools.deepClone(info.appearance) : undefined }
        : {}),
      ...(typeof info.left === 'number' ? { left: info.left } : {}),
      ...(typeof info.top === 'number' ? { top: info.top } : {}),
      ...(typeof info.width === 'number' ? { width: info.width } : {}),
      ...(typeof info.height === 'number' ? { height: info.height } : {}),
      proSpec: nextSpec,
    };

    const ok = this._applyChartPatch(patch);
    if (!ok) {
      throw new Error('PivotChart update rejected.');
    }
    fireSheetsProEvent(this._host.getInjector(), 'PivotChartChanged', {
      unitId: this.unitId,
      subUnitId: this.subUnitId,
      pivotChartId: this._chartId,
      pivotChart: this,
    });
    return this;
  }

  getSourceFieldsInfo(): ISheetPivotSourceFieldInfo[] {
    return this._resolveEffectiveReportPivot()?.getSourceFieldsInfo() ?? [];
  }

  getFieldIdsByArea(area: PivotTableFiledAreaEnum): string[] {
    return this._resolveEffectiveReportPivot()?.getFieldIdsByArea(area) ?? [];
  }

  getFieldsConfig(): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getFieldsConfig();
  }

  async setFieldsConfig(config: Record<string, any>): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setFieldsConfig(config);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  getFieldSetting(fieldId: string): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getFieldSetting(fieldId);
  }

  async setFieldSetting(
    fieldId: string,
    setting: IPivotChartFieldSettingOptions
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setFieldSetting(fieldId, setting);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  getOptions(): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getOptions();
  }

  async setOptions(options: Record<string, any>): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setOptions(options);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setDateGroupType(
    fieldId: string,
    dateType: PivotDateGroupFieldDateTypeEnum | PivotDateGroupFieldDateTypeEnum[]
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setDateGroupType(fieldId, dateType);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setCollapse(fieldId: string, collapse: boolean, item?: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setCollapse(fieldId, collapse, item);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setCategoryLevel(fieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setCategoryLevel(fieldId);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  newSlicer(fieldId?: string): FSheetSlicerBuilder {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) {
      throw new Error('PivotChart source is unavailable.');
    }
    const srcInfo = piv.getSourceRangeInfo();
    let matchedName: string | undefined;
    let resolvedFieldId = fieldId;
    if (fieldId !== undefined) {
      const fields = piv.getSourceFieldsInfo();
      const matched = fields.find(
        (f) => f.id === fieldId || f.name.toLowerCase() === String(fieldId).toLowerCase()
      );
      if (!matched) {
        throw new Error(`Invalid original Pivot source field ID for Slicer: ${fieldId}`);
      }
      resolvedFieldId = matched.id;
      matchedName = matched.name;
    }
    const hostSheetId = this.subUnitId || srcInfo.subUnitId;
    const builder = new FSheetSlicerBuilder(this._host, resolvedFieldId, hostSheetId);
    if (this.isLinkedToPivotTable()) {
      builder.setPivotTable(piv);
    } else {
      builder.setPivotChart(this);
    }
    builder.setSourceRange(formatIRangeToA1(srcInfo.range));
    if (matchedName) builder.setFieldName(matchedName);
    if (fieldId !== undefined) builder._lockSource();
    return builder;
  }

  newTimeline(fieldId?: string): FSheetTimelineBuilder {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) {
      throw new Error('PivotChart source is unavailable.');
    }
    const srcInfo = piv.getSourceRangeInfo();
    let matchedName: string | undefined;
    let resolvedFieldId = fieldId;
    if (fieldId !== undefined) {
      const fields = piv.getSourceFieldsInfo();
      const matched = fields.find(
        (f) => f.id === fieldId || f.name.toLowerCase() === String(fieldId).toLowerCase()
      );
      if (!matched || !matched.isOriginalField || matched.dataType !== 'date') {
        throw new Error(
          `Timeline requires a supported original Pivot date source field ID; got: ${fieldId}`
        );
      }
      resolvedFieldId = matched.id;
      matchedName = matched.name;
    }
    const hostSheetId = this.subUnitId || srcInfo.subUnitId;
    const builder = new FSheetTimelineBuilder(this._host, resolvedFieldId, hostSheetId);
    if (this.isLinkedToPivotTable()) {
      builder.setPivotTable(piv);
    } else {
      builder.setPivotChart(this);
    }
    builder.setSourceRange(formatIRangeToA1(srcInfo.range));
    if (matchedName) builder.setDateFieldName(matchedName);
    if (fieldId !== undefined) builder._lockSource();
    return builder;
  }

  async addField(
    dataFieldIdOrIndex: string | number,
    area: PivotTableFiledAreaEnum,
    index = 0
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.addField(dataFieldIdOrIndex, area, index);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async removeField(fieldIds: string | string[]): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.removeField(fieldIds);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async renameField(fieldId: string, name: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.renameField(fieldId, name);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async updateFieldPosition(
    fieldId: string,
    area: PivotTableFiledAreaEnum,
    index: number
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.updateFieldPosition(fieldId, area, index);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async updateValuePosition(
    position: PivotTableValuePositionEnum | number | string,
    index = 0
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.updateValuePosition(position, index);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  getCustomDataFieldManager(): CustomDataFieldManager | undefined {
    return this._resolveEffectiveReportPivot()?.getCustomDataFieldManager();
  }

  async resetFields(area?: PivotTableFiledAreaEnum): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.reset(area);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setShowDataAs(
    valueFieldId: string,
    config: { type: PivotShowAsTypeEnum | string; baseFieldId?: string; baseItem?: string }
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setShowDataAs(valueFieldId, config);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  getShowDataAs(valueFieldId: string): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getShowDataAs(valueFieldId);
  }

  async resetShowDataAs(valueFieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.resetShowDataAs(valueFieldId);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setSubtotalType(
    valueFieldId: string,
    subtotalType: PivotSubtotalTypeEnum | string
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setSubtotalType(valueFieldId, subtotalType);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setLabelSort(
    tableFieldId: string,
    info: { type: PivotDataFieldSortOperatorEnum | string; sortDataFieldId?: string }
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setLabelSort(tableFieldId, info);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async clearLabelSort(tableFieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.clearLabelSort(tableFieldId);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setLabelManualFilter(
    tableFieldId: string,
    expected: string[],
    isAll?: boolean
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setLabelManualFilter(tableFieldId, expected, isAll);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setValueFilter(
    fieldId: string,
    filterInfo?: {
      operator: PivotFilterOperatorEnum | string;
      expected: number | [number, number];
      valueFieldId?: string;
    }
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setValueFilter(fieldId, filterInfo);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  getValueFilter(fieldId: string): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getValueFilter(fieldId);
  }

  getValueFilters(): Array<{ fieldId: string; filter: Record<string, any> }> {
    return this._resolveEffectiveReportPivot()?.getValueFilters() ?? [];
  }

  async clearValueFilter(fieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.clearValueFilter(fieldId);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setDateFilter(fieldId: string, condition?: Record<string, any>): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.setDateFilter(fieldId, condition);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  getDateFilter(fieldId: string): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getDateFilter(fieldId);
  }

  async clearDateFilter(fieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.clearDateFilter(fieldId);
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  override remove(): any {
    const cur = this._syncFromStore();
    const res = super.remove();
    const emit = () => {
      fireSheetsProEvent(this._host.getInjector(), 'PivotChartRemoved', {
        unitId: this._host.getId(),
        subUnitId: cur.sheetId || '',
        pivotChartId: this._chartId,
      });
    };
    if (res instanceof Promise) {
      return res.then((ok) => {
        if (ok) emit();
        return ok;
      });
    }
    if (res) emit();
    return res;
  }
}

export class FSheetPivotChartSlicerMixin extends FSheetPivotChart {}
export { FSheetPivotChart as FPivotChart };

// ============================================================================
// 2. FPivotTable
// ============================================================================

export interface IFPivotTableSlicerMixin {
  newSlicer(fieldId?: string): FSheetSlicerBuilder;
  newTimeline(fieldId?: string): FSheetTimelineBuilder;
}

export interface FPivotTable extends ISheetPivotConfig, IFPivotTableSlicerMixin {}

export class FPivotTable extends FBase implements IFPivotTableSlicerMixin {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _pivotId: string;
  declare private readonly _facadeMode: 'enterprise' | 'pro';
  declare protected readonly _injector: Injector;
  declare private _customDataFieldManager?: CustomDataFieldManager;

  constructor(
    host: IFSheetFacadeHost,
    initialConfig: ISheetPivotConfig,
    facadeMode: 'enterprise' | 'pro' = 'enterprise'
  ) {
    super();
    markFBasePropsNonEnumerable(this);
    const resolvedId =
      initialConfig.id || initialConfig.targetSheetId || `pivot_${generateRandomId(6)}`;
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_injector', {
      value: host.getInjector(),
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_pivotId', {
      value: resolvedId,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_facadeMode', {
      value: facadeMode,
      enumerable: false,
      configurable: true,
    });
    syncOwnProps(this as Record<string, any>, { ...initialConfig, id: resolvedId });
  }

  get unitId(): string {
    return this._host.getId();
  }

  get subUnitId(): string {
    return this.getTargetCellInfo().subUnitId || this._syncFromStore().targetSheetId || '';
  }

  get pivotTableId(): string {
    return this._pivotId;
  }

  private _syncAllLinkedPivotCharts(): void {
    const allCharts = collectWorkbookChartsWithResourceFallback(this._host);
    const matching = allCharts.filter((c) => {
      const spec = (c.proSpec as Record<string, any>) ?? {};
      return (
        c.pivotId === this._pivotId ||
        spec.pivotTableId === this._pivotId ||
        spec.ownedPivotId === this._pivotId
      );
    });
    if (matching.length === 0) return;
    const resolvedHierarchyData = computePivotHierarchyChartData(
      this._host.getWorkbook(),
      this._syncFromStore(),
      this.getSourceFieldsInfo()
    );
    for (const ch of matching) {
      const nextSpec = Tools.deepClone((ch.proSpec as Record<string, any>) ?? {});
      nextSpec.pivotResolvedData = resolvedHierarchyData;
      this._host.getCommandService().syncExecuteCommand(UpdateSheetChartCommand.id, {
        unitId: this._host.getId(),
        chartId: ch.id,
        patch: { proSpec: nextSpec },
      });
    }
  }

  private _syncFromStore(): ISheetPivotConfig {
    const live = collectWorkbookPivotConfigs(this._host).find(
      (p) => p.id === this._pivotId || p.targetSheetId === this._pivotId
    );
    if (live) {
      syncOwnProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {};
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetPivotConfig;
  }

  private _savePivotConfig(
    nextCfg: ISheetPivotConfig,
    rerender = false
  ): boolean {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const meta = tplSvc.getTemplateMetadata(unitId);
    const pivots = [...(meta.pivots ?? [])];
    const idx = pivots.findIndex(
      (p) => p.id === this._pivotId || (p.targetSheetId && p.targetSheetId === this._pivotId)
    );
    const normalized: ISheetPivotConfig = {
      ...Tools.deepClone(nextCfg),
      id: this._pivotId,
    };
    if (idx >= 0) {
      pivots[idx] = normalized;
    } else {
      pivots.push(normalized);
    }
    const nextPivotSources = { ...(meta.pivotSources ?? {}) };
    if (normalized.targetSheetId && nextPivotSources[normalized.targetSheetId]) {
      nextPivotSources[normalized.targetSheetId] = {
        ...nextPivotSources[normalized.targetSheetId],
        sourceSheetId: normalized.sourceSheetId || nextPivotSources[normalized.targetSheetId].sourceSheetId,
        config: normalized,
      };
    }
    tplSvc.setTemplateMetadata(unitId, {
      ...meta,
      pivots,
      pivotSources: nextPivotSources,
    });
    if (rerender && normalized.targetSheetId) {
      this._renderAnchorPivotOnSheet(normalized);
    }
    this._syncFromStore();
    this._syncAllLinkedPivotCharts();
    return true;
  }

  private _renderAnchorPivotOnSheet(cfg: ISheetPivotConfig): void {
    const wb = this._host.getWorkbook();
    const targetSheet = resolveWorksheetOnWorkbook(wb, cfg.targetSheetId);
    if (!targetSheet) return;
    if (cfg.anchorRow === undefined && cfg.anchorCol === undefined) {
      this.refresh();
      return;
    }
    const anchorRow = cfg.anchorRow ?? 0;
    const anchorCol = cfg.anchorCol ?? 0;
    const fields = this.getSourceFieldsInfo();
    const sourceSheet = resolveWorksheetOnWorkbook(wb, cfg.sourceSheetId);
    const rawRange = (cfg.sourceRange || 'A1:G10').split('!').pop() || 'A1:G10';
    const parsed = parseA1Range(rawRange);
    const srcCells = sourceSheet?.getConfig().cellData ?? {};

    const rowFieldList = cfg.rowFields ?? [];
    const valFieldList = cfg.valueFields ?? [];
    const sheetData = Tools.deepClone(targetSheet.getConfig());
    sheetData.cellData = sheetData.cellData ?? {};

    const resolveColIdx = (spec: string | number | undefined): number => {
      if (typeof spec === 'number') return spec;
      if (typeof spec === 'string') {
        const m = /^src_field_(\d+)$/i.exec(spec);
        if (m) return Number.parseInt(m[1], 10);
        const byName = fields.find(
          (f) => f.id === spec || f.name.toLowerCase() === spec.toLowerCase()
        );
        if (byName) return byName.index;
      }
      return parsed?.startColumn ?? 0;
    };

    const rowColIdx = rowFieldList.length > 0 ? resolveColIdx(rowFieldList[0]) : undefined;
    const valColIdx =
      valFieldList.length > 0
        ? resolveColIdx(valFieldList[0].colIndex ?? valFieldList[0].field)
        : undefined;

    const writeCell = (r: number, c: number, v: string | number) => {
      sheetData.cellData[r] = sheetData.cellData[r] ?? {};
      sheetData.cellData[r][c] = { ...(sheetData.cellData[r][c] ?? {}), v };
    };

    const rowHeaderLabel =
      rowColIdx !== undefined
        ? (fields.find((f) => f.index === rowColIdx)?.displayName ?? 'Row Labels')
        : 'Summary';
    const valHeaderLabel =
      valColIdx !== undefined
        ? (valFieldList[0]?.name ??
          fields.find((f) => f.index === valColIdx)?.displayName ??
          'Values')
        : 'Count';
    const calcFields = cfg.calculatedFields ?? [];

    writeCell(anchorRow, anchorCol, rowHeaderLabel);
    writeCell(anchorRow, anchorCol + 1, valHeaderLabel);
    calcFields.forEach((cf, cfIdx) => {
      writeCell(anchorRow, anchorCol + 2 + cfIdx, cf.name);
    });

    const groups = new Map<string, number>();
    const groupColSums = new Map<string, Map<string, number>>();
    const grandColSums = new Map<string, number>();
    const sourceColMeta: Array<{ col: number; keys: string[] }> = [];
    if (parsed && calcFields.length > 0) {
      for (let c = parsed.startColumn; c <= parsed.endColumn; c++) {
        const hdr = String(srcCells[parsed.startRow]?.[c]?.v ?? '').trim().toLowerCase();
        sourceColMeta.push({
          col: c,
          keys: Array.from(
            new Set(
              [hdr, `col_${c}`, `src_field_${c}`, colIndexToLetter(c).toLowerCase()].filter(Boolean)
            )
          ),
        });
      }
    }

    if (parsed) {
      for (let r = parsed.startRow + 1; r <= parsed.endRow; r++) {
        const key =
          rowColIdx !== undefined
            ? String(srcCells[r]?.[rowColIdx]?.v ?? '(blank)')
            : 'Total';
        const rawVal = valColIdx !== undefined ? Number(srcCells[r]?.[valColIdx]?.v ?? 0) : 1;
        const num = Number.isFinite(rawVal) ? rawVal : 0;
        groups.set(key, (groups.get(key) ?? 0) + num);

        if (calcFields.length > 0) {
          let gMap = groupColSums.get(key);
          if (!gMap) {
            gMap = new Map<string, number>();
            groupColSums.set(key, gMap);
          }
          for (const cm of sourceColMeta) {
            const cv = Number(srcCells[r]?.[cm.col]?.v ?? 0);
            if (Number.isFinite(cv)) {
              for (const kName of cm.keys) {
                gMap.set(kName, (gMap.get(kName) ?? 0) + cv);
                grandColSums.set(kName, (grandColSums.get(kName) ?? 0) + cv);
              }
            }
          }
        }
      }
    }
    let offset = 1;
    let grandTotal = 0;
    for (const [k, sum] of groups.entries()) {
      writeCell(anchorRow + offset, anchorCol, k);
      writeCell(anchorRow + offset, anchorCol + 1, sum);
      if (calcFields.length > 0) {
        const gMap = new Map(groupColSums.get(k) ?? []);
        calcFields.forEach((cf, cfIdx) => {
          const calcVal = evaluatePivotCalculatedFormula(cf.formula, gMap);
          gMap.set(cf.name.trim().toLowerCase(), calcVal);
          writeCell(anchorRow + offset, anchorCol + 2 + cfIdx, calcVal);
        });
      }
      grandTotal += sum;
      offset++;
    }
    writeCell(anchorRow + offset, anchorCol, 'Grand Total');
    writeCell(anchorRow + offset, anchorCol + 1, grandTotal);
    if (calcFields.length > 0) {
      const gTotMap = new Map(grandColSums);
      calcFields.forEach((cf, cfIdx) => {
        const grandCalcVal = evaluatePivotCalculatedFormula(cf.formula, gTotMap);
        gTotMap.set(cf.name.trim().toLowerCase(), grandCalcVal);
        writeCell(anchorRow + offset, anchorCol + 2 + cfIdx, grandCalcVal);
      });
    }

    this._host.getCommandService().syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
      unitId: this._host.getId(),
      subUnitId: targetSheet.getSheetId(),
      worksheetData: sheetData,
    });
    fireSheetsProEvent(this._host.getInjector(), 'PivotTableRendered', {
      unitId: this._host.getId(),
      subUnitId: targetSheet.getSheetId(),
      pivotTableId: this._pivotId,
      pivotTable: this,
    });
  }

  getId(): string {
    return this._pivotId;
  }

  getPivotTableId(): string {
    return this._pivotId;
  }

  getConfig(): ISheetPivotConfig {
    return this._syncFromStore();
  }

  getSourceRange(): string {
    return this._syncFromStore().sourceRange ?? '';
  }

  getSourceRangeInfo(): {
    unitId: string;
    subUnitId: string;
    sheetName: string;
    range: IRange;
  } {
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const raw = cfg.sourceRange || 'A1:G10';
    const bang = raw.indexOf('!');
    const sname = bang >= 0 ? raw.slice(0, bang).replace(/^'|'$/g, '') : undefined;
    const rangeStr = bang >= 0 ? raw.slice(bang + 1) : raw;
    const sheet = resolveWorksheetOnWorkbook(wb, cfg.sourceSheetId ?? sname);
    const parsed = parseA1Range(rangeStr) ?? {
      startRow: 0,
      endRow: 9,
      startColumn: 0,
      endColumn: 6,
    };
    return {
      unitId: this._host.getId(),
      subUnitId: sheet?.getSheetId() || cfg.sourceSheetId || '',
      sheetName: sheet?.getName() || sname || 'Sheet1',
      range: parsed,
    };
  }

  getTargetCellInfo(): {
    unitId: string;
    subUnitId: string;
    sheetName: string;
    row: number;
    col: number;
  } {
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const targetSheet = resolveWorksheetOnWorkbook(wb, cfg.targetSheetId ?? this._pivotId);
    let row = cfg.anchorRow ?? 0;
    let col = cfg.anchorCol ?? 0;
    if (cfg.anchorCell) {
      const pt = a1ToCellCoords(cfg.anchorCell);
      if (pt) {
        row = pt.row;
        col = pt.col;
      }
    }
    return {
      unitId: this._host.getId(),
      subUnitId: targetSheet?.getSheetId() || cfg.targetSheetId || '',
      sheetName: targetSheet?.getName() || '',
      row,
      col,
    };
  }

  getPivotTableRangeInfo(): {
    unitId: string;
    subUnitId: string;
    range: IRange;
    rowFieldRange: IRange;
    columnFieldRange: IRange;
    dataRange: IRange;
  } {
    const target = this.getTargetCellInfo();
    const calcCount = (this._syncFromStore().calculatedFields ?? []).length;
    const rowCount = Math.max(3, this.getRowFields().length + 4);
    const colCount = Math.max(
      2,
      this.getColumnFields().length + Math.max(1, this.getValueFields().length) + calcCount + 1
    );
    const rowFieldRange: IRange = {
      startRow: target.row,
      endRow: target.row + rowCount - 1,
      startColumn: target.col,
      endColumn: target.col,
    };
    const columnFieldRange: IRange = {
      startRow: target.row,
      endRow: target.row,
      startColumn: target.col + 1,
      endColumn: target.col + colCount - 1,
    };
    const dataRange: IRange = {
      startRow: target.row + 1,
      endRow: target.row + rowCount - 1,
      startColumn: target.col + 1,
      endColumn: target.col + colCount - 1,
    };
    const union = unionPivotViewRange([rowFieldRange, columnFieldRange, dataRange]) ?? dataRange;
    return {
      unitId: target.unitId,
      subUnitId: target.subUnitId,
      range: union,
      rowFieldRange,
      columnFieldRange,
      dataRange,
    };
  }

  getPivotTableMatrixInfo(): {
    rows: number;
    cols: number;
    cells: Array<Array<{ row: number; col: number; value: unknown }>>;
  } {
    const rangeInfo = this.getPivotTableRangeInfo();
    const wb = this._host.getWorkbook();
    const sheet = resolveWorksheetOnWorkbook(wb, rangeInfo.subUnitId);
    const cellData = sheet?.getConfig().cellData ?? {};
    const cells: Array<Array<{ row: number; col: number; value: unknown }>> = [];
    for (let r = rangeInfo.range.startRow; r <= rangeInfo.range.endRow; r++) {
      const rowArr: Array<{ row: number; col: number; value: unknown }> = [];
      for (let c = rangeInfo.range.startColumn; c <= rangeInfo.range.endColumn; c++) {
        rowArr.push({ row: r, col: c, value: cellData[r]?.[c]?.v ?? null });
      }
      cells.push(rowArr);
    }
    return {
      rows: cells.length,
      cols: cells[0]?.length ?? 0,
      cells,
    };
  }

  getSourceFieldsInfo(): ISheetPivotSourceFieldInfo[] {
    const srcInfo = this.getSourceRangeInfo();
    const wb = this._host.getWorkbook();
    const sheet = resolveWorksheetOnWorkbook(wb, srcInfo.subUnitId);
    const cellData = sheet?.getConfig().cellData ?? {};
    const cfg = this._syncFromStore();
    const customNames = ((cfg.proFieldSettings as Record<string, any>)?.__renames ?? {}) as Record<
      string,
      string
    >;
    const out: ISheetPivotSourceFieldInfo[] = [];
    for (let c = srcInfo.range.startColumn; c <= srcInfo.range.endColumn; c++) {
      const relIdx = c - srcInfo.range.startColumn;
      const rawHeader = cellData[srcInfo.range.startRow]?.[c]?.v;
      const name =
        rawHeader !== undefined && rawHeader !== null && String(rawHeader).trim() !== ''
          ? String(rawHeader).trim()
          : colIndexToLetter(c);
      let inferredType: ISheetPivotSourceFieldInfo['dataType'] = 'string';
      for (
        let r = srcInfo.range.startRow + 1;
        r <= Math.min(srcInfo.range.endRow, srcInfo.range.startRow + 12);
        r++
      ) {
        const sample = cellData[r]?.[c]?.v;
        if (sample === undefined || sample === null || sample === '') continue;
        if (typeof sample === 'boolean') {
          inferredType = 'boolean';
          break;
        }
        if (isLikelyDateCellValue(sample) || /date|日期|time|时间/i.test(name)) {
          inferredType = 'date';
          break;
        }
        if (typeof sample === 'number' || (!Number.isNaN(Number(sample)) && String(sample).trim() !== '')) {
          inferredType = 'number';
          break;
        }
      }
      if (inferredType === 'string' && /date|日期|time|时间/i.test(name)) {
        inferredType = 'date';
      }
      const id = `src_field_${c}`;
      out.push({
        id,
        index: relIdx,
        name,
        displayName: customNames[id] ?? name,
        dataType: inferredType,
        isOriginalField: true,
      });
    }
    return out;
  }

  getRowFields(): Array<string | number> {
    const cfg = this._syncFromStore();
    if (cfg.rowFields && cfg.rowFields.length > 0) {
      return [...cfg.rowFields];
    }
    if (cfg.rowDimCols && cfg.rowDimCols.length > 0) {
      return [...cfg.rowDimCols];
    }
    return [];
  }

  getColumnFields(): Array<string | number> {
    const cfg = this._syncFromStore();
    if (cfg.columnFields && cfg.columnFields.length > 0) {
      return [...cfg.columnFields];
    }
    if (cfg.colDimCols && cfg.colDimCols.length > 0) {
      return [...cfg.colDimCols];
    }
    return [];
  }

  getValueFields(): ISheetPivotValueField[] {
    const cfg = this._syncFromStore();
    if (cfg.valueFields && cfg.valueFields.length > 0) {
      return Tools.deepClone(cfg.valueFields);
    }
    if (cfg.valueCol !== undefined || cfg.aggFunc !== undefined) {
      return [
        {
          ...(cfg.valueCol !== undefined ? { colIndex: cfg.valueCol, field: cfg.valueCol } : {}),
          aggFunc: cfg.aggFunc ?? 'SUM',
          ...(cfg.valueShowAs
            ? { showValuesAs: cfg.valueShowAs, valueShowAs: cfg.valueShowAs }
            : {}),
        },
      ];
    }
    return [];
  }

  getFieldIdsByArea(area: PivotTableFiledAreaEnum): string[] {
    const cfg = this._syncFromStore();
    if (area === PivotTableFiledAreaEnum.Row) {
      return this.getRowFields().map((f) => (typeof f === 'number' ? `src_field_${f}` : String(f)));
    }
    if (area === PivotTableFiledAreaEnum.Column) {
      return this.getColumnFields().map((f) =>
        typeof f === 'number' ? `src_field_${f}` : String(f)
      );
    }
    if (area === PivotTableFiledAreaEnum.Value) {
      return this.getValueFields().map((vf, idx) => {
        const base = vf.field ?? vf.colIndex ?? idx;
        return typeof base === 'number' ? `val_field_${base}` : `val_${base}`;
      });
    }
    if (area === PivotTableFiledAreaEnum.Filter) {
      return (cfg.filterFields ?? []).map((f) => {
        const raw = typeof f === 'object' && f ? (f.field ?? f.colIndex ?? '') : f;
        return typeof raw === 'number' ? `src_field_${raw}` : String(raw);
      });
    }
    return [];
  }

  getFieldsConfig(): Record<string, any> {
    return {
      row: this.getFieldIdsByArea(PivotTableFiledAreaEnum.Row),
      column: this.getFieldIdsByArea(PivotTableFiledAreaEnum.Column),
      value: this.getFieldIdsByArea(PivotTableFiledAreaEnum.Value),
      filter: this.getFieldIdsByArea(PivotTableFiledAreaEnum.Filter),
      settings: Tools.deepClone(this._syncFromStore().proFieldSettings ?? {}),
    };
  }

  async setFieldsConfig(config: Record<string, any>): Promise<boolean> {
    if (!config || typeof config !== 'object') return false;
    const cur = this._syncFromStore();
    let nextValueFields = cur.valueFields;
    const rawVals = config.value ?? config.valueFields;
    if (Array.isArray(rawVals)) {
      nextValueFields = rawVals.map((v: any) => {
        if (typeof v === 'object' && v !== null) {
          return Tools.deepClone(v);
        }
        const token = String(v).replace(/^val_/, '');
        const m = /^(?:src_)?field_(\d+)$/i.exec(token);
        const colIndex = m ? Number.parseInt(m[1], 10) : undefined;
        return {
          field: token.startsWith('field_') ? `src_${token}` : token,
          ...(colIndex !== undefined ? { colIndex } : {}),
          aggFunc: 'SUM',
        };
      });
    }
    const next: ISheetPivotConfig = {
      ...cur,
      ...(Array.isArray(config.row) ? { rowFields: [...config.row] } : {}),
      ...(Array.isArray(config.rowFields) ? { rowFields: [...config.rowFields] } : {}),
      ...(Array.isArray(config.column) ? { columnFields: [...config.column] } : {}),
      ...(Array.isArray(config.columnFields) ? { columnFields: [...config.columnFields] } : {}),
      ...(nextValueFields !== undefined ? { valueFields: nextValueFields } : {}),
      ...(Array.isArray(config.filter)
        ? {
            filterFields: config.filter.map((f: any) =>
              typeof f === 'object' && f ? f : { field: String(f) }
            ),
          }
        : {}),
      ...(Array.isArray(config.filterFields)
        ? {
            filterFields: config.filterFields.map((f: any) =>
              typeof f === 'object' && f ? f : { field: String(f) }
            ),
          }
        : {}),
      ...(config.settings ? { proFieldSettings: Tools.deepClone(config.settings) } : {}),
      ...(config.options
        ? { proOptions: { ...(cur.proOptions ?? {}), ...Tools.deepClone(config.options) } }
        : {}),
    };
    return this._savePivotConfig(next, true);
  }

  getFieldSetting(fieldId: string): Record<string, any> | undefined {
    const cur = this._syncFromStore();
    const settings = (cur.proFieldSettings ?? {}) as Record<string, any>;
    if (settings[fieldId]) {
      return Tools.deepClone(settings[fieldId]);
    }
    const srcFields = this.getSourceFieldsInfo();
    const rowIds = this.getFieldIdsByArea(PivotTableFiledAreaEnum.Row);
    const colIds = this.getFieldIdsByArea(PivotTableFiledAreaEnum.Column);
    const filterIds = this.getFieldIdsByArea(PivotTableFiledAreaEnum.Filter);
    const valIds = this.getFieldIdsByArea(PivotTableFiledAreaEnum.Value);

    if (valIds.includes(fieldId)) {
      const vIdx = valIds.indexOf(fieldId);
      const vf = this.getValueFields()[vIdx];
      const showDataAs = this.getShowDataAs(fieldId);
      return {
        id: fieldId,
        displayName: vf?.name ?? fieldId,
        subtotalType: (vf?.aggFunc ?? 'SUM').toLowerCase(),
        ...(vf?.numberFormat ? { numberFormat: vf.numberFormat } : {}),
        ...(showDataAs ? { showDataAs } : {}),
      };
    }

    if (rowIds.includes(fieldId) || colIds.includes(fieldId) || filterIds.includes(fieldId)) {
      const srcMeta = srcFields.find(
        (f) => f.id === fieldId || f.name.toLowerCase() === fieldId.toLowerCase()
      );
      return {
        id: fieldId,
        sourceName: srcMeta?.name ?? fieldId,
        displayName: settings.__renames?.[fieldId] ?? srcMeta?.displayName ?? fieldId,
      };
    }

    const srcHit = srcFields.find((f) => f.id === fieldId);
    if (srcHit) {
      return {
        id: srcHit.id,
        sourceName: srcHit.name,
        displayName: srcHit.displayName,
      };
    }
    return undefined;
  }

  async setFieldSetting(
    fieldId: string,
    setting: IPivotChartFieldSettingOptions
  ): Promise<boolean> {
    if (!fieldId || !setting || typeof setting !== 'object') return false;
    const cur = this._syncFromStore();
    const settings = Tools.deepClone((cur.proFieldSettings ?? {}) as Record<string, any>);
    settings[fieldId] = { ...(settings[fieldId] ?? {}), ...Tools.deepClone(setting) };
    if (typeof setting.displayName === 'string' && setting.displayName.trim()) {
      settings.__renames = {
        ...(settings.__renames ?? {}),
        [fieldId]: setting.displayName.trim(),
      };
    }

    const nextCfg: ISheetPivotConfig = {
      ...cur,
      proFieldSettings: settings,
    };

    if (setting.showDataAs) {
      const showDataAs = Tools.deepClone((cur.proShowDataAs ?? {}) as Record<string, any>);
      showDataAs[fieldId] = Tools.deepClone(setting.showDataAs);
      nextCfg.proShowDataAs = showDataAs;
    }

    const valIds = this.getFieldIdsByArea(PivotTableFiledAreaEnum.Value);
    const vIdx = valIds.indexOf(fieldId);
    if (vIdx >= 0 && cur.valueFields && cur.valueFields[vIdx]) {
      const nextVfs = Tools.deepClone(cur.valueFields);
      if (typeof setting.displayName === 'string' && setting.displayName.trim()) {
        nextVfs[vIdx].name = setting.displayName.trim();
      }
      if (setting.subtotalType) {
        nextVfs[vIdx].aggFunc = String(setting.subtotalType).toUpperCase() as any;
      }
      const fmt = setting.numberFormat ?? setting.format;
      if (typeof fmt === 'string') {
        nextVfs[vIdx].numberFormat = fmt;
      }
      nextCfg.valueFields = nextVfs;
    }

    const ok = this._savePivotConfig(nextCfg, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldSettingChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId,
      });
    }
    return ok;
  }

  private _resolveFieldToken(dataFieldIdOrIndex: string | number): string {
    const srcFields = this.getSourceFieldsInfo();
    if (typeof dataFieldIdOrIndex === 'number') {
      const hit = srcFields[dataFieldIdOrIndex];
      if (hit) return hit.id;
      const srcRange = this.getSourceRangeInfo().range;
      return `src_field_${srcRange.startColumn + Math.max(0, Math.floor(dataFieldIdOrIndex))}`;
    }
    const trimmed = String(dataFieldIdOrIndex).trim();
    const byIdOrName = srcFields.find(
      (f) => f.id === trimmed || f.name.toLowerCase() === trimmed.toLowerCase()
    );
    return byIdOrName ? byIdOrName.id : trimmed;
  }

  async addField(
    dataFieldIdOrIndex: string | number,
    fieldArea: PivotTableFiledAreaEnum,
    index = 0
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const canceled = fireSheetsProEvent(this._host.getInjector(), 'BeforePivotTableAddField', {
      unitId: this._host.getId(),
      subUnitId: cur.targetSheetId || '',
      pivotTableId: this._pivotId,
      fieldId: String(dataFieldIdOrIndex),
      area: fieldArea,
      index,
    });
    if (canceled) return false;

    const token = this._resolveFieldToken(dataFieldIdOrIndex);
    const next = Tools.deepClone(cur);
    const insertAt = <T>(arr: T[], item: T, idx: number): T[] => {
      const copy = arr.filter((x) => x !== item);
      const pos = Math.max(0, Math.min(copy.length, Math.floor(idx)));
      copy.splice(pos, 0, item);
      return copy;
    };

    if (fieldArea === PivotTableFiledAreaEnum.Row) {
      next.rowFields = insertAt([...this.getRowFields()], token, index);
    } else if (fieldArea === PivotTableFiledAreaEnum.Column) {
      next.columnFields = insertAt([...this.getColumnFields()], token, index);
    } else if (fieldArea === PivotTableFiledAreaEnum.Filter) {
      const existing = [...(next.filterFields ?? [])].filter(
        (f) => String(f.field ?? f.colIndex ?? '') !== token
      );
      const pos = Math.max(0, Math.min(existing.length, Math.floor(index)));
      existing.splice(pos, 0, { field: token });
      next.filterFields = existing;
    } else if (fieldArea === PivotTableFiledAreaEnum.Value) {
      const m = /^src_field_(\d+)$/i.exec(token);
      const colIndex = m ? Number.parseInt(m[1], 10) : undefined;
      const vfList = [...this.getValueFields()];
      const pos = Math.max(0, Math.min(vfList.length, Math.floor(index)));
      vfList.splice(pos, 0, {
        field: token,
        ...(colIndex !== undefined ? { colIndex } : {}),
        aggFunc: 'SUM',
      });
      next.valueFields = vfList;
    } else {
      return false;
    }

    const ok = this._savePivotConfig(next, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableAddedField', {
        unitId: this._host.getId(),
        subUnitId: next.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId: token,
        area: fieldArea,
        index,
      });
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldChanged', {
        unitId: this._host.getId(),
        subUnitId: next.targetSheetId || '',
        pivotTableId: this._pivotId,
        changeType: PivotTableChangeTypeEnum.AddField,
      });
    }
    return ok;
  }

  async removeField(fieldIds: string | string[]): Promise<boolean> {
    const ids = new Set((Array.isArray(fieldIds) ? fieldIds : [fieldIds]).map((x) => String(x)));
    const cur = this._syncFromStore();
    const canceled = fireSheetsProEvent(this._host.getInjector(), 'BeforePivotTableRemoveField', {
      unitId: this._host.getId(),
      subUnitId: cur.targetSheetId || '',
      pivotTableId: this._pivotId,
      fieldIds: [...ids],
    });
    if (canceled) return false;

    const next = Tools.deepClone(cur);
    next.rowFields = this.getRowFields().filter(
      (f) => !ids.has(String(f)) && !ids.has(`src_field_${f}`)
    );
    next.columnFields = this.getColumnFields().filter(
      (f) => !ids.has(String(f)) && !ids.has(`src_field_${f}`)
    );
    next.filterFields = (next.filterFields ?? []).filter((f) => {
      const raw = String(f.field ?? f.colIndex ?? '');
      return !ids.has(raw) && !ids.has(`src_field_${raw}`);
    });
    next.valueFields = this.getValueFields().filter((vf, i) => {
      const base = vf.field ?? vf.colIndex ?? i;
      const vid = typeof base === 'number' ? `val_field_${base}` : `val_${base}`;
      return !ids.has(vid) && !ids.has(String(base));
    });
    const ok = this._savePivotConfig(next, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableRemovedField', {
        unitId: this._host.getId(),
        subUnitId: next.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldIds: [...ids],
      });
    }
    return ok;
  }

  async renameField(fieldId: string, name: string): Promise<boolean> {
    if (!name.trim()) return false;
    const cur = this._syncFromStore();
    const canceled = fireSheetsProEvent(this._host.getInjector(), 'BeforePivotTableRenameField', {
      unitId: this._host.getId(),
      subUnitId: cur.targetSheetId || '',
      pivotTableId: this._pivotId,
      fieldId,
      name,
    });
    if (canceled) return false;

    const settings = Tools.deepClone((cur.proFieldSettings ?? {}) as Record<string, any>);
    settings.__renames = { ...(settings.__renames ?? {}), [fieldId]: name.trim() };
    settings[fieldId] = { ...(settings[fieldId] ?? {}), displayName: name.trim() };
    const ok = this._savePivotConfig({ ...cur, proFieldSettings: settings }, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableRenamedField', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId,
        name: name.trim(),
      });
    }
    return ok;
  }

  async updateFieldPosition(
    fieldId: string,
    area: PivotTableFiledAreaEnum,
    index: number
  ): Promise<boolean> {
    await this.removeField(fieldId);
    const ok = await this.addField(fieldId, area, index);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldMoved', {
        unitId: this._host.getId(),
        subUnitId: this._syncFromStore().targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId,
        area,
        index,
      });
    }
    return ok;
  }

  getCustomDataFieldManager(): CustomDataFieldManager {
    if (!this._customDataFieldManager) {
      const initialCalc = this._syncFromStore().calculatedFields ?? [];
      const mgr = new CustomDataFieldManager(initialCalc, (fields) => {
        const cur = this._syncFromStore();
        this._savePivotConfig(
          {
            ...cur,
            calculatedFields: fields.map((f) => ({
              name: f.name,
              formula: f.formula,
              ...(f.numberFormat ? { numberFormat: f.numberFormat } : {}),
            })),
          },
          true
        );
      });
      Object.defineProperty(this, '_customDataFieldManager', {
        value: mgr,
        enumerable: false,
        writable: true,
        configurable: true,
      });
    }
    return this._customDataFieldManager!;
  }

  async updateValuePosition(
    position: PivotTableValuePositionEnum | number | string,
    index = 0
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const opts = { ...(cur.proOptions ?? {}), valuePosition: position, valuePositionIndex: index };
    const ok = this._savePivotConfig({ ...cur, proOptions: opts }, false);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableValuePositionChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        position,
        index,
      });
    }
    return ok;
  }

  getLayout(): PivotLayoutTypeEnum {
    const cur = this._syncFromStore();
    return (cur.proLayout as PivotLayoutTypeEnum) ?? PivotLayoutTypeEnum.compact;
  }

  async setLayout(layout: PivotLayoutTypeEnum): Promise<boolean> {
    const cur = this._syncFromStore();
    return this._savePivotConfig({ ...cur, proLayout: layout }, true);
  }

  getOptions(): Record<string, any> {
    return Tools.deepClone(this._syncFromStore().proOptions ?? { showGrandTotals: true });
  }

  async setOptions(options: Record<string, any>): Promise<boolean> {
    const cur = this._syncFromStore();
    return this._savePivotConfig(
      {
        ...cur,
        proOptions: { ...(cur.proOptions ?? {}), ...Tools.deepClone(options) },
      },
      true
    );
  }

  async setShowDataAs(
    valueFieldId: string,
    config: { type: PivotShowAsTypeEnum | string; baseFieldId?: string; baseItem?: string }
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const showDataAs = Tools.deepClone((cur.proShowDataAs ?? {}) as Record<string, any>);
    showDataAs[valueFieldId] = Tools.deepClone(config);
    return this._savePivotConfig({ ...cur, proShowDataAs: showDataAs }, true);
  }

  getShowDataAs(valueFieldId: string): Record<string, any> | undefined {
    const map = (this._syncFromStore().proShowDataAs ?? {}) as Record<string, any>;
    return map[valueFieldId] ? Tools.deepClone(map[valueFieldId]) : undefined;
  }

  async resetShowDataAs(valueFieldId: string): Promise<boolean> {
    const cur = this._syncFromStore();
    const showDataAs = Tools.deepClone((cur.proShowDataAs ?? {}) as Record<string, any>);
    delete showDataAs[valueFieldId];
    return this._savePivotConfig({ ...cur, proShowDataAs: showDataAs }, true);
  }

  async setSubtotalType(
    valueFieldId: string,
    subtotalType: PivotSubtotalTypeEnum | string
  ): Promise<boolean> {
    return this.setFieldSetting(valueFieldId, { subtotalType });
  }

  async setLabelSort(
    tableFieldId: string,
    info: { type: PivotDataFieldSortOperatorEnum | string; sortDataFieldId?: string }
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const ok = await this.setFieldSetting(tableFieldId, { sort: Tools.deepClone(info) });
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldSortChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId: tableFieldId,
      });
    }
    return ok;
  }

  async clearLabelSort(tableFieldId: string): Promise<boolean> {
    const cur = this._syncFromStore();
    const settings = Tools.deepClone((cur.proFieldSettings ?? {}) as Record<string, any>);
    if (settings[tableFieldId]) delete settings[tableFieldId].sort;
    return this._savePivotConfig({ ...cur, proFieldSettings: settings }, false);
  }

  async setLabelManualFilter(
    tableFieldId: string,
    expected: string[],
    isAll = false
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const filters = Tools.deepClone((cur.proFilters ?? {}) as Record<string, any>);
    filters[tableFieldId] = {
      ...(filters[tableFieldId] ?? {}),
      manualFilter: { expected: [...expected], isAll },
    };
    const ok = this._savePivotConfig({ ...cur, proFilters: filters }, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldFilterChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId: tableFieldId,
      });
    }
    return ok;
  }

  async setValueFilter(
    fieldId: string,
    filterInfo?: {
      operator: PivotFilterOperatorEnum | string;
      expected: number | [number, number];
      valueFieldId?: string;
    }
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const filters = Tools.deepClone((cur.proFilters ?? {}) as Record<string, any>);
    if (!filterInfo) {
      if (filters[fieldId]) delete filters[fieldId].valueFilter;
    } else {
      filters[fieldId] = {
        ...(filters[fieldId] ?? {}),
        valueFilter: Tools.deepClone(filterInfo),
      };
    }
    const ok = this._savePivotConfig({ ...cur, proFilters: filters }, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldFilterChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId,
      });
    }
    return ok;
  }

  getValueFilter(fieldId: string): Record<string, any> | undefined {
    const filters = (this._syncFromStore().proFilters ?? {}) as Record<string, any>;
    return filters[fieldId]?.valueFilter
      ? Tools.deepClone(filters[fieldId].valueFilter)
      : undefined;
  }

  getValueFilters(): Array<{ fieldId: string; filter: Record<string, any> }> {
    const filters = (this._syncFromStore().proFilters ?? {}) as Record<string, any>;
    const out: Array<{ fieldId: string; filter: Record<string, any> }> = [];
    for (const [fid, entry] of Object.entries(filters)) {
      if (entry?.valueFilter) {
        out.push({ fieldId: fid, filter: Tools.deepClone(entry.valueFilter) });
      }
    }
    return out;
  }

  async clearValueFilter(fieldId: string): Promise<boolean> {
    return this.setValueFilter(fieldId, undefined);
  }

  async setDateFilter(fieldId: string, condition?: Record<string, any>): Promise<boolean> {
    const cur = this._syncFromStore();
    const filters = Tools.deepClone((cur.proFilters ?? {}) as Record<string, any>);
    if (!condition) {
      if (filters[fieldId]) delete filters[fieldId].dateFilter;
    } else {
      filters[fieldId] = {
        ...(filters[fieldId] ?? {}),
        dateFilter: Tools.deepClone(condition),
      };
    }
    return this._savePivotConfig({ ...cur, proFilters: filters }, true);
  }

  getDateFilter(fieldId: string): Record<string, any> | undefined {
    const filters = (this._syncFromStore().proFilters ?? {}) as Record<string, any>;
    return filters[fieldId]?.dateFilter
      ? Tools.deepClone(filters[fieldId].dateFilter)
      : undefined;
  }

  async clearDateFilter(fieldId: string): Promise<boolean> {
    const existing = this.getDateFilter(fieldId);
    if (!existing) return false;
    return this.setDateFilter(fieldId, undefined);
  }

  async setDateGroupingMode(
    fieldIdOrMode: string | PivotDateGroupingMode,
    maybeMode?: PivotDateGroupingMode
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    if (maybeMode === undefined) {
      const opts = { ...(cur.proOptions ?? {}), dateGroupingMode: fieldIdOrMode };
      return this._savePivotConfig({ ...cur, proOptions: opts }, true);
    }
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    groups[fieldIdOrMode] = { ...(groups[fieldIdOrMode] ?? {}), dateGroupingMode: maybeMode };
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  getDateGroupingMode(fieldId?: string): PivotDateGroupingMode {
    const cur = this._syncFromStore();
    if (fieldId) {
      const groups = (cur.proGroupConfigs ?? {}) as Record<string, any>;
      if (groups[fieldId]?.dateGroupingMode) {
        return groups[fieldId].dateGroupingMode;
      }
    }
    return (
      ((cur.proOptions as Record<string, any>)?.dateGroupingMode as PivotDateGroupingMode) ??
      PivotDateGroupingMode.Legacy
    );
  }

  async setDateGroupType(
    fieldId: string,
    dateTypes: PivotDateGroupFieldDateTypeEnum | PivotDateGroupFieldDateTypeEnum[]
  ): Promise<boolean> {
    const normalizedList = Array.isArray(dateTypes) ? [...dateTypes] : [dateTypes];
    const token = this._resolveFieldToken(fieldId);
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    const entry = {
      ...(groups[token] ?? groups[fieldId] ?? {}),
      dateGroupingMode: PivotDateGroupingMode.Legacy,
      dateType: normalizedList[0],
      dateTypes: normalizedList,
    };
    groups[token] = entry;
    if (token !== fieldId) {
      groups[fieldId] = Tools.deepClone(entry);
    }
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  async setExcelDateGroup(
    fieldId: string,
    unitsOrConfig:
      | PivotExcelDateGroupUnit[]
      | {
          units: PivotExcelDateGroupUnit[];
          start?: number;
          end?: number;
        },
    range?: { start?: number; end?: number }
  ): Promise<boolean> {
    const units = Array.isArray(unitsOrConfig) ? unitsOrConfig : unitsOrConfig.units;
    const effectiveRange = Array.isArray(unitsOrConfig)
      ? range
      : unitsOrConfig.start !== undefined || unitsOrConfig.end !== undefined
        ? { start: unitsOrConfig.start, end: unitsOrConfig.end }
        : range;
    const token = this._resolveFieldToken(fieldId);
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    const entry = {
      ...(groups[token] ?? groups[fieldId] ?? {}),
      dateGroupingMode: PivotDateGroupingMode.ExcelLike,
      excelUnits: [...units],
      ...(effectiveRange ? { range: Tools.deepClone(effectiveRange) } : {}),
    };
    groups[token] = entry;
    if (token !== fieldId) groups[fieldId] = Tools.deepClone(entry);
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  async setNumberGroup(
    fieldId: string,
    config: { start: number; end: number; by?: number; interval?: number }
  ): Promise<boolean> {
    const step = Number(config.by ?? config.interval ?? 0);
    if (!Number.isFinite(step) || step <= 0 || config.end < config.start) {
      return false;
    }
    const token = this._resolveFieldToken(fieldId);
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    const normalized = { start: config.start, end: config.end, by: step, interval: step };
    groups[token] = { ...(groups[token] ?? {}), numberGroup: normalized };
    if (token !== fieldId) {
      groups[fieldId] = { ...(groups[fieldId] ?? {}), numberGroup: Tools.deepClone(normalized) };
    }
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  async setManualGroups(
    fieldId: string,
    manualGroups: Array<{ name: string; items: string[] }>
  ): Promise<boolean> {
    const token = this._resolveFieldToken(fieldId);
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    groups[token] = {
      ...(groups[token] ?? {}),
      manualGroups: Tools.deepClone(manualGroups),
    };
    if (token !== fieldId) {
      groups[fieldId] = Tools.deepClone(groups[token]);
    }
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  async setCollapse(fieldId: string, collapse: boolean, item?: string): Promise<boolean> {
    const rowIds = this.getFieldIdsByArea(PivotTableFiledAreaEnum.Row);
    if (rowIds.length === 0) return false;
    const token = this._resolveFieldToken(fieldId);
    const matchedRowToken = rowIds.find((rid) => rid === fieldId || rid === token);
    if (!matchedRowToken) return false;

    const cur = this._syncFromStore();
    const opts = Tools.deepClone((cur.proOptions ?? {}) as Record<string, any>);
    const hc = Tools.deepClone(
      (opts.hierarchyCollapse ?? {}) as {
        collapsedFields?: Record<string, boolean>;
        collapsedItems?: Record<string, Record<string, boolean>>;
        categoryLevelFieldId?: string;
      }
    );
    hc.collapsedFields = hc.collapsedFields ?? {};
    hc.collapsedItems = hc.collapsedItems ?? {};

    if (item !== undefined) {
      hc.collapsedItems[matchedRowToken] = {
        ...(hc.collapsedItems[matchedRowToken] ?? {}),
        [String(item)]: Boolean(collapse),
      };
      if (!collapse && hc.categoryLevelFieldId) {
        const curCatIdx = rowIds.indexOf(hc.categoryLevelFieldId);
        const targetIdx = rowIds.indexOf(matchedRowToken);
        if (curCatIdx >= 0 && curCatIdx <= targetIdx) {
          if (targetIdx + 1 < rowIds.length - 1) {
            hc.categoryLevelFieldId = rowIds[targetIdx + 1];
          } else {
            delete hc.categoryLevelFieldId;
          }
        }
      }
    } else {
      hc.collapsedFields[matchedRowToken] = Boolean(collapse);
      if (!collapse) {
        delete hc.collapsedItems[matchedRowToken];
        if (hc.categoryLevelFieldId) {
          const curCatIdx = rowIds.indexOf(hc.categoryLevelFieldId);
          const targetIdx = rowIds.indexOf(matchedRowToken);
          if (curCatIdx >= 0 && curCatIdx <= targetIdx) {
            if (targetIdx + 1 < rowIds.length - 1) {
              hc.categoryLevelFieldId = rowIds[targetIdx + 1];
            } else {
              delete hc.categoryLevelFieldId;
            }
          }
        }
      }
    }

    opts.hierarchyCollapse = hc;
    const ok = this._savePivotConfig({ ...cur, proOptions: opts }, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldCollapseChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId: matchedRowToken,
        isCollapsed: Boolean(collapse),
        ...(item !== undefined ? { item } : {}),
      });
    }
    return ok;
  }

  async setCategoryLevel(fieldId: string): Promise<boolean> {
    const rowIds = this.getFieldIdsByArea(PivotTableFiledAreaEnum.Row);
    if (rowIds.length === 0) return false;
    const token = this._resolveFieldToken(fieldId);
    const hitIdx = rowIds.findIndex((rid) => rid === fieldId || rid === token);
    if (hitIdx < 0) return false;

    const matchedRowToken = rowIds[hitIdx];
    const cur = this._syncFromStore();
    const opts = Tools.deepClone((cur.proOptions ?? {}) as Record<string, any>);
    const collapsedFields: Record<string, boolean> = {};
    for (let i = 0; i < rowIds.length; i++) {
      if (i < hitIdx) {
        collapsedFields[rowIds[i]] = false;
      } else if (i === hitIdx) {
        collapsedFields[rowIds[i]] = hitIdx < rowIds.length - 1;
      } else {
        collapsedFields[rowIds[i]] = true;
      }
    }
    opts.hierarchyCollapse = {
      collapsedFields,
      collapsedItems: {},
      ...(hitIdx < rowIds.length - 1 ? { categoryLevelFieldId: matchedRowToken } : {}),
    };
    const ok = this._savePivotConfig({ ...cur, proOptions: opts }, true);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldCollapseChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        fieldId: matchedRowToken,
        isCollapsed: hitIdx < rowIds.length - 1,
      });
    }
    return ok;
  }

  async setCellCollapse(row: number, col: number, isCollapsed: boolean): Promise<boolean> {
    const cur = this._syncFromStore();
    const opts = Tools.deepClone((cur.proOptions ?? {}) as Record<string, any>);
    opts.collapsedCells = {
      ...(opts.collapsedCells ?? {}),
      [`${row}_${col}`]: Boolean(isCollapsed),
    };
    const ok = this._savePivotConfig({ ...cur, proOptions: opts }, false);
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableFieldCollapseChanged', {
        unitId: this._host.getId(),
        subUnitId: cur.targetSheetId || '',
        pivotTableId: this._pivotId,
        row,
        col,
        isCollapsed: Boolean(isCollapsed),
      });
    }
    return ok;
  }

  async setSourceRange(
    sourceInfo:
      | string
      | { unitId?: string; subUnitId?: string; sheetName?: string; range: IRange }
  ): Promise<boolean> {
    if (
      typeof sourceInfo === 'object' &&
      sourceInfo !== null &&
      sourceInfo.unitId &&
      sourceInfo.unitId !== this.unitId
    ) {
      return false;
    }
    const cur = this._syncFromStore();
    if (typeof sourceInfo === 'string') {
      const trimmed = sourceInfo.trim();
      const bang = trimmed.indexOf('!');
      if (bang >= 0) {
        const sname = trimmed.slice(0, bang).replace(/^'|'$/g, '');
        const sh = resolveWorksheetOnWorkbook(this._host.getWorkbook(), sname);
        return this._savePivotConfig(
          {
            ...cur,
            ...(sh ? { sourceSheetId: sh.getSheetId() } : {}),
            sourceRange: trimmed.slice(bang + 1),
          },
          true
        );
      }
      return this._savePivotConfig({ ...cur, sourceRange: trimmed }, true);
    }
    const a1 = formatIRangeToA1(sourceInfo.range);
    const resolvedSheetId =
      sourceInfo.subUnitId ??
      (sourceInfo.sheetName
        ? resolveWorksheetOnWorkbook(this._host.getWorkbook(), sourceInfo.sheetName)?.getSheetId()
        : undefined);
    return this._savePivotConfig(
      {
        ...cur,
        ...(resolvedSheetId ? { sourceSheetId: resolvedSheetId } : {}),
        sourceRange: a1,
      },
      true
    );
  }

  async updateSourceRange(
    sourceInfo:
      | string
      | { unitId?: string; subUnitId?: string; sheetName?: string; range: IRange }
  ): Promise<boolean> {
    return this.setSourceRange(sourceInfo);
  }

  async move(subUnitId: string, row: number, col: number): Promise<boolean> {
    if (row < 0 || col < 0) return false;
    const cur = this._syncFromStore();
    const canceled = fireSheetsProEvent(this._host.getInjector(), 'BeforePivotTableMove', {
      unitId: this._host.getId(),
      subUnitId,
      pivotTableId: this._pivotId,
      row,
      col,
    });
    if (canceled) return false;
    const ok = this._savePivotConfig(
      {
        ...cur,
        targetSheetId: subUnitId,
        anchorRow: row,
        anchorCol: col,
        anchorCell: cellCoordsToA1(row, col),
      },
      true
    );
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'PivotTableMoved', {
        unitId: this._host.getId(),
        subUnitId,
        pivotTableId: this._pivotId,
        row,
        col,
      });
    }
    return ok;
  }

  async reset(resetArea?: PivotTableFiledAreaEnum): Promise<boolean> {
    const cur = this._syncFromStore();
    if (resetArea === PivotTableFiledAreaEnum.Row) {
      return this._savePivotConfig({ ...cur, rowFields: [], rowDimCols: [] }, true);
    }
    if (resetArea === PivotTableFiledAreaEnum.Column) {
      return this._savePivotConfig({ ...cur, columnFields: [], colDimCols: [] }, true);
    }
    if (resetArea === PivotTableFiledAreaEnum.Value) {
      const next = Tools.deepClone(cur);
      next.valueFields = [];
      delete next.valueCol;
      delete next.aggFunc;
      next.proShowDataAs = {};
      return this._savePivotConfig(next, true);
    }
    if (resetArea === PivotTableFiledAreaEnum.Filter) {
      return this._savePivotConfig({ ...cur, filterFields: [] }, true);
    }
    const next = Tools.deepClone(cur);
    next.rowFields = [];
    next.rowDimCols = [];
    next.columnFields = [];
    next.colDimCols = [];
    next.valueFields = [];
    delete next.valueCol;
    delete next.aggFunc;
    next.filterFields = [];
    next.proFilters = {};
    next.proShowDataAs = {};
    if (next.proOptions) {
      delete (next.proOptions as Record<string, any>).hierarchyCollapse;
    }
    return this._savePivotConfig(next, true);
  }

  remove(): void {
    const cur = this._syncFromStore();
    const canceled = fireSheetsProEvent(this._host.getInjector(), 'BeforePivotTableRemove', {
      unitId: this._host.getId(),
      subUnitId: cur.targetSheetId || '',
      pivotTableId: this._pivotId,
    });
    if (canceled) return;
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const meta = tplSvc.getTemplateMetadata(unitId);
    const nextPivots = (meta.pivots ?? []).filter(
      (p) => p.id !== this._pivotId && p.targetSheetId !== this._pivotId
    );
    const nextSources = { ...(meta.pivotSources ?? {}) };
    delete nextSources[this._pivotId];
    tplSvc.setTemplateMetadata(unitId, {
      ...meta,
      pivots: nextPivots,
      pivotSources: nextSources,
    });
    fireSheetsProEvent(this._host.getInjector(), 'PivotTableRemoved', {
      unitId,
      subUnitId: cur.targetSheetId || '',
      pivotTableId: this._pivotId,
    });
  }

  refresh(): boolean {
    const cur = this._syncFromStore();
    if (cur.anchorRow !== undefined || cur.anchorCol !== undefined) {
      this._renderAnchorPivotOnSheet(cur);
      return true;
    }
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const hasRegistered = tplSvc
      .getPivots(this._host.getId())
      .some((p) => p.id === this._pivotId);
    const ok = this._host.getCommandService().syncExecuteCommand(RefreshSheetPivotCommand.id, {
      unitId: this._host.getId(),
      pivotId: this._pivotId,
      ...(hasRegistered ? {} : { pivotConfig: cur }),
    });
    this._syncFromStore();
    return ok;
  }

  drillDown(row: number, col: number): any {
    const cfg = this._syncFromStore();
    const pivotSheetId = cfg.targetSheetId || this._pivotId;
    let detailSheetId: string | null = null;
    this._host.getCommandService().syncExecuteCommand(DrillDownSheetPivotCellCommand.id, {
      unitId: this._host.getId(),
      pivotSheetId,
      row,
      col,
      onResult: (newSheetId: string | null) => {
        detailSheetId = newSheetId;
      },
    });
    if (!detailSheetId && this._facadeMode === 'pro') {
      const rangeInfo = this.getPivotTableRangeInfo();
      const inData =
        row >= rangeInfo.dataRange.startRow &&
        row <= rangeInfo.dataRange.endRow &&
        col >= rangeInfo.dataRange.startColumn &&
        col <= rangeInfo.dataRange.endColumn;
      if (inData) {
        const wb = this._host.getWorkbook();
        const newSid = `sheet_drill_${generateRandomId(6)}`;
        const newName = wb.uniqueSheetName(`DrillDown_${wb.getSheetSize() + 1}`);
        wb.addWorksheet(newSid, wb.getSheetSize(), { id: newSid, name: newName });
        detailSheetId = newSid;
      }
    }
    if (this._facadeMode === 'pro') {
      return Promise.resolve(Boolean(detailSheetId));
    }
    return detailSheetId;
  }

  newChart(
    type: ChartTypeString | SheetFloatingChartType | string = 'column'
  ): FSheetPivotChartBuilder {
    const cfg = this._syncFromStore();
    return new FSheetPivotChartBuilder(type, this._host, cfg.targetSheetId)
      .setPivotTable(this)
      ._lockSource();
  }

  newSlicer(fieldId?: string): FSheetSlicerBuilder {
    const cfg = this._syncFromStore();
    const srcInfo = this.getSourceRangeInfo();
    let resolvedFieldId = fieldId;
    let matchedName: string | undefined;
    if (fieldId !== undefined) {
      const fields = this.getSourceFieldsInfo();
      const matched = fields.find(
        (f) => f.id === fieldId || f.name.toLowerCase() === String(fieldId).toLowerCase()
      );
      if (!matched) {
        throw new Error(`Invalid original Pivot source field ID for Slicer: ${fieldId}`);
      }
      resolvedFieldId = matched.id;
      matchedName = matched.name;
    }
    const builder = new FSheetSlicerBuilder(
      this._host,
      resolvedFieldId,
      cfg.targetSheetId || srcInfo.subUnitId
    )
      .setPivotTable(this)
      .setSourceRange(formatIRangeToA1(srcInfo.range));
    if (matchedName) builder.setFieldName(matchedName);
    if (fieldId !== undefined) builder._lockSource();
    return builder;
  }

  newTimeline(fieldId?: string): FSheetTimelineBuilder {
    const cfg = this._syncFromStore();
    const srcInfo = this.getSourceRangeInfo();
    let resolvedFieldId = fieldId;
    let matchedName: string | undefined;
    if (fieldId !== undefined) {
      const fields = this.getSourceFieldsInfo();
      const matched = fields.find(
        (f) => f.id === fieldId || f.name.toLowerCase() === String(fieldId).toLowerCase()
      );
      if (!matched || !matched.isOriginalField || matched.dataType !== 'date') {
        throw new Error(
          `Timeline requires a supported original Pivot date source field ID; got: ${fieldId}`
        );
      }
      resolvedFieldId = matched.id;
      matchedName = matched.name;
    }
    const builder = new FSheetTimelineBuilder(
      this._host,
      resolvedFieldId,
      cfg.targetSheetId || srcInfo.subUnitId
    )
      .setPivotTable(this)
      .setSourceRange(formatIRangeToA1(srcInfo.range));
    if (matchedName) builder.setDateFieldName(matchedName);
    if (fieldId !== undefined) builder._lockSource();
    return builder;
  }

  createLinkedChart(chartType?: SheetFloatingChartType): FSheetPivotChart {
    const cfg = this._syncFromStore();
    const wb = this._host.getWorkbook();
    const pivotSheetId =
      cfg.targetSheetId ||
      wb.getActiveSheet()?.getSheetId() ||
      wb.getSheets()[0]?.getSheetId() ||
      '';
    const pivotSheet = resolveWorksheetOnWorkbook(wb, pivotSheetId);
    const effectiveType: SheetFloatingChartType = chartType ?? cfg.pivotChartType ?? 'column';

    const built = buildPivotLinkedChart(
      pivotSheet?.getConfig() ?? {},
      {
        ...cfg,
        id: this._pivotId,
        pivotChartType: effectiveType,
      },
      pivotSheetId
    );

    const chartConfig: ISheetFloatingChart = built
      ? {
          ...built,
          pivotId: this._pivotId,
          chartType: effectiveType,
        }
      : {
          id: `pivot_chart_${this._pivotId}`,
          sheetId: pivotSheetId,
          sourceSheetId: pivotSheetId,
          pivotId: this._pivotId,
          title: `${cfg.name || pivotSheet?.getName() || 'PivotTable'} Chart`,
          chartType: effectiveType,
          categoryRange: 'A3:A5',
          valueRange: 'B3:B5',
          left: 360,
          top: 32,
          width: 340,
          height: 210,
        };

    this._host.getCommandService().syncExecuteCommand(UpdateSheetChartCommand.id, {
      unitId: this._host.getId(),
      chart: chartConfig,
    });

    const saved =
      collectWorkbookChartsWithResourceFallback(this._host).find((c) => c.id === chartConfig.id) ??
      chartConfig;
    const facade = new FSheetPivotChart(this._host, saved, 'enterprise');
    fireSheetsProEvent(this._host.getInjector(), 'PivotChartAdded', {
      unitId: this._host.getId(),
      subUnitId: saved.sheetId || '',
      pivotChartId: saved.id,
      pivotChart: facade,
    });
    return facade;
  }

  toJSON(): ISheetPivotConfig {
    return this.getConfig();
  }
}

export class FPivotTableSlicerMixin extends FPivotTable {}

// ============================================================================
// 3. FSparkline & FSparklineGroup
// ============================================================================

export class FSparkline {
  constructor(
    private readonly _host: IFSheetFacadeHost,
    private readonly _sheetId: string,
    private _cellA1: string,
    private _config: ISheetSparklineConfig
  ) {}

  getConfig(): ISheetSparklineConfig {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const list = tplSvc.getSparklines(this._host.getId(), this._sheetId);
    const hit = list.find(
      (sp) =>
        (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase() ===
        this._cellA1.toUpperCase()
    );
    if (hit) {
      this._config = Tools.deepClone(hit);
    }
    return Tools.deepClone(this._config);
  }

  getLocation(): string {
    return this._cellA1;
  }

  getDataSource(): string {
    return this.getConfig().dataRange;
  }

  changeDataSource(sourceRange: IRange, targetRange: IRange): FSparkline | undefined {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const list = [...tplSvc.getSparklines(unitId, this._sheetId)];
    const oldLoc = this._cellA1.toUpperCase();
    const newLoc = cellCoordsToA1(targetRange.startRow, targetRange.startColumn).toUpperCase();
    const newDataRange = formatIRangeToA1(sourceRange);

    let updated = false;
    const nextList = list.map((sp) => {
      const loc = (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase();
      if (loc === oldLoc) {
        updated = true;
        const next: ISheetSparklineConfig = {
          ...sp,
          dataRange: newDataRange,
          location: newLoc,
          locationRef: newLoc,
          sqref: newLoc,
        };
        this._config = Tools.deepClone(next);
        return next;
      }
      return sp;
    });
    if (!updated) return undefined;
    this._cellA1 = newLoc;
    tplSvc.setSparklines(unitId, this._sheetId, nextList);
    fireSheetsProEvent(this._host.getInjector(), 'SheetSparklineChanged', {
      unitId,
      subUnitId: this._sheetId,
      groupId: this._config.groupId,
    });
    return this;
  }

  removeSparkline(): void {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const oldLoc = this._cellA1.toUpperCase();
    const nextList = tplSvc
      .getSparklines(unitId, this._sheetId)
      .filter(
        (sp) =>
          (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase() !== oldLoc
      );
    tplSvc.setSparklines(unitId, this._sheetId, nextList);
    fireSheetsProEvent(this._host.getInjector(), 'SheetSparklineChanged', {
      unitId,
      subUnitId: this._sheetId,
      groupId: this._config.groupId,
    });
  }
}

export class FSparklineGroup {
  private readonly _host: IFSheetFacadeHost;
  private readonly _groupId: string;
  private readonly _sheetId: string;
  private _memberLocations: string[];
  private _cachedConfigs: ISheetSparklineConfig[];

  constructor(
    host: IFSheetFacadeHost,
    descriptor: {
      id: string;
      sheetId: string;
      memberLocations: string[];
      configs: ISheetSparklineConfig[];
    }
  ) {
    this._host = host;
    this._groupId = descriptor.id;
    this._sheetId = descriptor.sheetId;
    this._memberLocations = [...descriptor.memberLocations];
    this._cachedConfigs = Tools.deepClone(descriptor.configs);
  }

  private _syncFromStore(): ISheetSparklineConfig[] {
    const groups = collectSheetSparklineGroupDescriptors(this._host, this._sheetId);
    const byId = groups.find((g) => g.id === this._groupId);
    if (byId) {
      this._memberLocations = [...byId.memberLocations];
      this._cachedConfigs = Tools.deepClone(byId.configs);
      return Tools.deepClone(byId.configs);
    }

    const memberSet = new Set(this._memberLocations.map((l) => l.toUpperCase()));
    const matchedConfigs: ISheetSparklineConfig[] = [];
    for (const grp of groups) {
      for (let i = 0; i < grp.configs.length; i++) {
        const sp = grp.configs[i];
        const loc = (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase();
        if (sp.groupId === this._groupId || (!sp.groupId && memberSet.has(loc))) {
          matchedConfigs.push(sp);
        }
      }
    }
    if (matchedConfigs.length > 0) {
      this._cachedConfigs = Tools.deepClone(matchedConfigs);
      return Tools.deepClone(matchedConfigs);
    }
    return Tools.deepClone(this._cachedConfigs);
  }

  getId(): string {
    return this._groupId;
  }

  getSheetId(): string {
    return this._sheetId;
  }

  getType(): SparklineGroupType {
    const cfgs = this._syncFromStore();
    return normalizeSparklineGroupType(cfgs[0]?.type);
  }

  setType(type: SparklineGroupType | SparklineTypeEnum): boolean {
    const normalized = normalizeSparklineGroupType(type);
    const ok = this._host
      .getCommandService()
      .syncExecuteCommand(UpdateSheetSparklineGroupCommand.id, {
        unitId: this._host.getId(),
        sheetId: this._sheetId,
        groupId: this._groupId,
        memberLocations: [...this._memberLocations],
        patch: { type: normalized as any },
      });
    this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'SheetSparklineChanged', {
        unitId: this._host.getId(),
        subUnitId: this._sheetId,
        groupId: this._groupId,
      });
    }
    return ok;
  }

  getFirstSparklineConfig(): ISheetSparklineConfig | undefined {
    return this._syncFromStore()[0];
  }

  getConfigs(): ISheetSparklineConfig[] {
    return this._syncFromStore();
  }

  getColor(): string | undefined {
    const first = this._syncFromStore()[0];
    return first?.color ?? first?.colorSeries;
  }

  setColor(color: string): boolean {
    const ok = this._host
      .getCommandService()
      .syncExecuteCommand(UpdateSheetSparklineGroupCommand.id, {
        unitId: this._host.getId(),
        sheetId: this._sheetId,
        groupId: this._groupId,
        memberLocations: [...this._memberLocations],
        patch: { color, colorSeries: color },
      });
    this._syncFromStore();
    if (ok) {
      fireSheetsProEvent(this._host.getInjector(), 'SheetSparklineChanged', {
        unitId: this._host.getId(),
        subUnitId: this._sheetId,
        groupId: this._groupId,
      });
    }
    return ok;
  }

  setConfig(config: Record<string, any>): FSparklineGroup {
    const patch: Partial<ISheetSparklineConfig> = {};
    if (config.type !== undefined) {
      patch.type = normalizeSparklineGroupType(config.type) as any;
    }
    const resolvedSeriesColor = config.seriesColor ?? config.colorSeries ?? config.color;
    if (typeof resolvedSeriesColor === 'string') {
      patch.color = resolvedSeriesColor;
      patch.colorSeries = resolvedSeriesColor;
    }
    if (typeof config.markers === 'boolean') {
      patch.markers = config.markers;
    }
    if (typeof config.lineWidth === 'number') {
      patch.lineWeight = config.lineWidth;
    }
    if (config.points && typeof config.points === 'object') {
      const pts = config.points;
      if (pts.highPoint) {
        patch.showHighPoint = Boolean(pts.highPoint.visible);
        if (pts.highPoint.color) patch.colorHigh = pts.highPoint.color;
      }
      if (pts.lowPoint) {
        patch.showLowPoint = Boolean(pts.lowPoint.visible);
        if (pts.lowPoint.color) patch.colorLow = pts.lowPoint.color;
      }
      if (pts.firstPoint) {
        patch.showFirstPoint = Boolean(pts.firstPoint.visible);
        if (pts.firstPoint.color) patch.colorFirst = pts.firstPoint.color;
      }
      if (pts.lastPoint) {
        patch.showLastPoint = Boolean(pts.lastPoint.visible);
        if (pts.lastPoint.color) patch.colorLast = pts.lastPoint.color;
      }
      if (pts.negativePoint) {
        if (pts.negativePoint.color) {
          patch.negativeColor = pts.negativePoint.color;
          patch.colorNegative = pts.negativePoint.color;
        }
      }
      if (pts.markersPoint) {
        patch.markers = Boolean(pts.markersPoint.visible);
        if (pts.markersPoint.color) {
          patch.markerColor = pts.markersPoint.color;
          patch.colorMarkers = pts.markersPoint.color;
        }
      }
    }
    if (config.axis && typeof config.axis === 'object') {
      patch.displayXAxis = Boolean(config.axis.visible);
      if (config.axis.color) patch.colorAxis = config.axis.color;
    }
    if (typeof config.containHiddenCells === 'boolean') {
      patch.displayHidden = config.containHiddenCells;
    }

    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const memberSet = new Set(this._memberLocations.map((l) => l.toUpperCase()));
    const curList = tplSvc.getSparklines(unitId, this._sheetId);
    if (curList.length > 0) {
      const nextList = curList.map((sp) => {
        const loc = (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase();
        if (sp.groupId === this._groupId || memberSet.has(loc)) {
          return {
            ...sp,
            ...patch,
            groupId: this._groupId,
            proConfig: { ...(sp.proConfig ?? {}), ...Tools.deepClone(config) },
          };
        }
        return sp;
      });
      tplSvc.setSparklines(unitId, this._sheetId, nextList);
    } else {
      this._host.getCommandService().syncExecuteCommand(UpdateSheetSparklineGroupCommand.id, {
        unitId,
        sheetId: this._sheetId,
        groupId: this._groupId,
        memberLocations: [...this._memberLocations],
        patch,
      });
    }
    this._syncFromStore();
    fireSheetsProEvent(this._host.getInjector(), 'SheetSparklineChanged', {
      unitId,
      subUnitId: this._sheetId,
      groupId: this._groupId,
    });
    return this;
  }

  changeDataSource(sourceRanges: IRange[], targetRanges: IRange[]): FSparklineGroup | undefined {
    if (!sourceRanges.length || !targetRanges.length) return undefined;
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const curList = [...tplSvc.getSparklines(unitId, this._sheetId)];
    const memberSet = new Set(this._memberLocations.map((l) => l.toUpperCase()));
    const groupMembers = curList.filter((sp) => {
      const loc = (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase();
      return sp.groupId === this._groupId || memberSet.has(loc);
    });
    if (groupMembers.length === 0) return undefined;

    const others = curList.filter((sp) => !groupMembers.includes(sp));
    const template = groupMembers[0];
    const newLocations: string[] = [];
    const rebuilt: ISheetSparklineConfig[] = [];
    const count = Math.min(sourceRanges.length, targetRanges.length);
    for (let i = 0; i < count; i++) {
      const srcA1 = formatIRangeToA1(sourceRanges[i]);
      const tr = targetRanges[i];
      for (let r = tr.startRow; r <= tr.endRow; r++) {
        for (let c = tr.startColumn; c <= tr.endColumn; c++) {
          const loc = cellCoordsToA1(r, c).toUpperCase();
          newLocations.push(loc);
          rebuilt.push({
            ...Tools.deepClone(template),
            groupId: this._groupId,
            sheetId: this._sheetId,
            dataRange: srcA1,
            location: loc,
            locationRef: loc,
            sqref: loc,
          });
        }
      }
    }
    this._memberLocations = newLocations;
    tplSvc.setSparklines(unitId, this._sheetId, [...others, ...rebuilt]);
    this._syncFromStore();
    fireSheetsProEvent(this._host.getInjector(), 'SheetSparklineChanged', {
      unitId,
      subUnitId: this._sheetId,
      groupId: this._groupId,
    });
    return this;
  }

  removeSparklineGroup(): void {
    const tplSvc = this._host.getInjector().get(ISheetTemplateService);
    const unitId = this._host.getId();
    const memberSet = new Set(this._memberLocations.map((l) => l.toUpperCase()));
    const nextList = tplSvc.getSparklines(unitId, this._sheetId).filter((sp) => {
      const loc = (sp.sqref || sp.locationRef || sp.location || '').trim().toUpperCase();
      return sp.groupId !== this._groupId && !memberSet.has(loc);
    });
    tplSvc.setSparklines(unitId, this._sheetId, nextList);
    fireSheetsProEvent(this._host.getInjector(), 'SheetSparklineChanged', {
      unitId,
      subUnitId: this._sheetId,
      groupId: this._groupId,
    });
  }

  toJSON(): {
    id: string;
    sheetId: string;
    type: SparklineGroupType;
    configs: ISheetSparklineConfig[];
  } {
    const configs = this.getConfigs();
    return {
      id: this._groupId,
      sheetId: this._sheetId,
      type: normalizeSparklineGroupType(configs[0]?.type),
      configs,
    };
  }
}

export function collectWorkbookSparklineGroups(
  host: IFSheetFacadeHost,
  subUnitId?: string
): FSparklineGroup[] {
  return collectSheetSparklineGroupDescriptors(host, subUnitId).map(
    (desc) => new FSparklineGroup(host, desc)
  );
}
