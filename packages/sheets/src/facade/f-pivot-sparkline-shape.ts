import {
  generateRandomId,
  type IRange,
  type IWorkbookData,
  Tools,
  type Workbook,
} from '@univerjs/core';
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
  type ISheetSparklineConfig,
  ISheetTemplateService,
  normalizeChartTypeString,
  parseA1Range,
  PivotChartSourceKind,
  PivotDateGroupingMode,
  type PivotDateGroupFieldDateTypeEnum,
  type PivotDataFieldSortOperatorEnum,
  type PivotExcelDateGroupUnit,
  type PivotFilterOperatorEnum,
  PivotLayoutTypeEnum,
  type PivotShowAsTypeEnum,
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

export interface ISheetPivotChartInfo extends ISheetFloatingChart {
  type: ChartTypeString | SheetFloatingChartType | string;
  sourceKind: PivotChartSourceKind;
  pivotTableId?: string;
  controls?: {
    showFieldButtons?: boolean;
    showLegendFieldButtons?: boolean;
    showAxisFieldButtons?: boolean;
    showValueFieldButtons?: boolean;
    showReportFilterFieldButtons?: boolean;
  };
  config: Record<string, any>;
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
    if (!(key in cloned)) {
      delete instance[key];
    }
  }
  for (const [key, val] of Object.entries(cloned)) {
    if (hasReadonlyPrototypeMember(instance, key)) {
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
  const live = tplSvc.getCharts(host.getId());
  if (live.length > 0) return live;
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
  private _sourceKind: PivotChartSourceKind = PivotChartSourceKind.Range;
  private _type: string;
  private _title = '';
  private _subtitle?: string;
  private _theme?: string;
  private _palette?: string[];
  private _left = 360;
  private _top = 32;
  private _width = 480;
  private _height = 300;
  private _anchorSpec?: ChartAnchorSpec;
  private _hasAbsPos = false;
  private _controls: NonNullable<ISheetPivotChartInfo['controls']> = {
    showFieldButtons: true,
    showLegendFieldButtons: true,
    showAxisFieldButtons: true,
    showValueFieldButtons: true,
    showReportFilterFieldButtons: true,
  };
  private _spec: Record<string, any> = {};

  constructor(
    type: ChartTypeString | SheetFloatingChartType | string,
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
        this._pivotTableId = initialInfo.pivotTableId || initialInfo.pivotId;
        this._sourceKind = PivotChartSourceKind.PivotTable;
      }
      if (initialInfo.title) this._title = initialInfo.title;
      if (initialInfo.subtitle) this._subtitle = initialInfo.subtitle;
      if (initialInfo.theme) this._theme = initialInfo.theme;
      if (initialInfo.palette) this._palette = [...initialInfo.palette];
      if (typeof initialInfo.left === 'number') this._left = initialInfo.left;
      if (typeof initialInfo.top === 'number') this._top = initialInfo.top;
      if (typeof initialInfo.width === 'number') this._width = initialInfo.width;
      if (typeof initialInfo.height === 'number') this._height = initialInfo.height;
      if (initialInfo.controls) this._controls = { ...this._controls, ...initialInfo.controls };
      if (initialInfo.config) this._spec = Tools.deepClone(initialInfo.config);
    }
  }

  setId(id: string): this {
    this._id = id.trim();
    return this;
  }

  setSource(source: SheetChartSourceInput): this {
    this._sourceKind = PivotChartSourceKind.Range;
    this._pivotTableId = undefined;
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

  setPivotTable(pivotTable: { getPivotTableId?: () => string; getId?: () => string } | string): this {
    const pid =
      typeof pivotTable === 'string'
        ? pivotTable
        : (pivotTable.getPivotTableId?.() ?? pivotTable.getId?.() ?? '');
    this._pivotTableId = pid;
    this._sourceKind = PivotChartSourceKind.PivotTable;
    return this;
  }

  setPivotTableReference(ref: { subUnitId?: string; pivotTableId: string }): this {
    this._pivotTableId = ref.pivotTableId;
    this._sourceKind = PivotChartSourceKind.PivotTable;
    return this;
  }

  setTitle(title: string | { text?: string }): this {
    this._title = typeof title === 'string' ? title : (title.text ?? '');
    return this;
  }

  setSubtitle(subtitle: string | { text?: string }): this {
    this._subtitle = typeof subtitle === 'string' ? subtitle : subtitle.text;
    return this;
  }

  setTheme(theme: string): this {
    this._theme = theme;
    return this;
  }

  setPalette(colors: readonly string[]): this {
    this._palette = [...colors];
    return this;
  }

  setLegend(val: boolean | string | Record<string, any>): this {
    this._spec.legend = val;
    return this;
  }

  setControls(controls: NonNullable<ISheetPivotChartInfo['controls']>): this {
    this._controls = { ...this._controls, ...Tools.deepClone(controls) };
    return this;
  }

  setPosition(anchor: ChartAnchorSpec): this {
    this._anchorSpec = anchor;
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

    return {
      id,
      type: this._type,
      chartType,
      proChartType: this._type,
      sheetId: resolvedHostSheetId,
      sourceSheetId: resolvedSourceSheetId,
      pivotId,
      pivotTableId: this._pivotTableId,
      sourceKind: this._sourceKind,
      ...(this._sourceRange ? { dataRange: this._sourceRange } : {}),
      categoryRange: 'A2:A10',
      valueRange: 'B2:B10',
      title: this._title || 'Pivot Chart',
      ...(this._subtitle ? { subtitle: this._subtitle } : {}),
      ...(this._theme ? { theme: this._theme } : {}),
      ...(this._palette ? { palette: [...this._palette] } : {}),
      left,
      top,
      width: this._width,
      height: this._height,
      controls: Tools.deepClone(this._controls),
      proSpec: {
        ...Tools.deepClone(this._spec),
        sourceKind: this._sourceKind,
        pivotTableId: this._pivotTableId,
        ownedPivotId: pivotId,
        controls: Tools.deepClone(this._controls),
      },
      config: Tools.deepClone(this._spec),
    };
  }
}

export interface FSheetPivotChart extends ISheetFloatingChart {}

export class FSheetPivotChart extends FChart {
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
      fallback[k] = (this as Record<string, any>)[k];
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

  getPivotTable(): FPivotTable | null {
    const pid =
      ((this._syncFromStore().proSpec as Record<string, any>)?.pivotTableId as string | undefined) ||
      this.getPivotId();
    if (!pid) return null;
    const found = collectWorkbookPivotConfigs(this._host).find(
      (p) => p.id === pid || p.targetSheetId === pid
    );
    if (!found) return null;
    return new FPivotTable(this._host, found, 'pro');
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

  private _syncVisualRangesFromReport(pivot: FPivotTable): void {
    const cfg = this._syncFromStore();
    const pivCfg = pivot.getConfig();
    const wb = this._host.getWorkbook();
    const pivotSheetId = pivCfg.targetSheetId || cfg.sourceSheetId || cfg.sheetId || '';
    const pivotSheet = resolveWorksheetOnWorkbook(wb, pivotSheetId);
    const built = buildPivotLinkedChart(
      pivotSheet?.getConfig() ?? {},
      pivCfg,
      pivotSheetId
    );
    if (built) {
      this._applyChartPatch({
        categoryRange: built.categoryRange,
        valueRange: built.valueRange,
      });
    }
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

  getControls(): NonNullable<ISheetPivotChartInfo['controls']> {
    const spec = (this._syncFromStore().proSpec as Record<string, any>) ?? {};
    return Tools.deepClone(
      spec.controls ?? {
        showFieldButtons: true,
        showLegendFieldButtons: true,
        showAxisFieldButtons: true,
        showValueFieldButtons: true,
        showReportFilterFieldButtons: true,
      }
    );
  }

  setControls(controls: NonNullable<ISheetPivotChartInfo['controls']>): this {
    const cur = this._syncFromStore();
    const spec = Tools.deepClone((cur.proSpec as Record<string, any>) ?? {});
    spec.controls = { ...(spec.controls ?? {}), ...Tools.deepClone(controls) };
    this._applyChartPatch({ proSpec: spec });
    return this;
  }

  override getInfo(): ISheetPivotChartInfo {
    const cfg = this._syncFromStore();
    const spec = (cfg.proSpec as Record<string, any>) ?? {};
    return {
      ...Tools.deepClone(cfg),
      type: (cfg.proChartType ?? cfg.chartType) as ChartTypeString,
      sourceKind: this.getSourceKind(),
      ...(spec.pivotTableId ? { pivotTableId: spec.pivotTableId } : {}),
      controls: this.getControls(),
      config: Tools.deepClone(spec),
    };
  }

  override toBuilder(): any {
    const info = this.getInfo();
    return new FSheetPivotChartBuilder(info.type, this._host, info.sheetId, info);
  }

  getSourceFieldsInfo(): ISheetPivotSourceFieldInfo[] {
    return this._resolveEffectiveReportPivot()?.getSourceFieldsInfo() ?? [];
  }

  getFieldIdsByArea(area: PivotTableFiledAreaEnum): string[] {
    return this._resolveEffectiveReportPivot()?.getFieldIdsByArea(area) ?? [];
  }

  getFieldsConfig(): Record<string, any> {
    return this._resolveEffectiveReportPivot()?.getFieldsConfig() ?? {};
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
    return piv.renameField(fieldId, name);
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
    index?: number
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.updateValuePosition(position, index);
  }

  getCustomDataFieldManager(): CustomDataFieldManager | undefined {
    return this._resolveEffectiveReportPivot()?.getCustomDataFieldManager();
  }

  async resetFields(): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    const ok = await piv.reset();
    if (ok) this._syncVisualRangesFromReport(piv);
    return ok;
  }

  async setShowDataAs(
    valueFieldId: string,
    config: { type: PivotShowAsTypeEnum | string; baseFieldId?: string; baseItem?: string }
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.setShowDataAs(valueFieldId, config);
  }

  getShowDataAs(valueFieldId: string): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getShowDataAs(valueFieldId);
  }

  async resetShowDataAs(valueFieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.resetShowDataAs(valueFieldId);
  }

  async setSubtotalType(
    valueFieldId: string,
    subtotalType: PivotSubtotalTypeEnum | string
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.setSubtotalType(valueFieldId, subtotalType);
  }

  async setLabelSort(
    tableFieldId: string,
    info: { type: PivotDataFieldSortOperatorEnum | string; sortDataFieldId?: string }
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.setLabelSort(tableFieldId, info);
  }

  async clearLabelSort(tableFieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.clearLabelSort(tableFieldId);
  }

  async setLabelManualFilter(
    tableFieldId: string,
    expected: string[],
    isAll?: boolean
  ): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.setLabelManualFilter(tableFieldId, expected, isAll);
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
    return piv.setValueFilter(fieldId, filterInfo);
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
    return piv.clearValueFilter(fieldId);
  }

  async setDateFilter(fieldId: string, condition?: Record<string, any>): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.setDateFilter(fieldId, condition);
  }

  getDateFilter(fieldId: string): Record<string, any> | undefined {
    return this._resolveEffectiveReportPivot()?.getDateFilter(fieldId);
  }

  async clearDateFilter(fieldId: string): Promise<boolean> {
    const piv = this._resolveEffectiveReportPivot();
    if (!piv) return false;
    return piv.clearDateFilter(fieldId);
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

// ============================================================================
// 2. FPivotTable
// ============================================================================

export interface FPivotTable extends ISheetPivotConfig {}

export class FPivotTable {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _pivotId: string;
  declare private readonly _facadeMode: 'enterprise' | 'pro';
  declare private _customDataFieldManager?: CustomDataFieldManager;

  constructor(
    host: IFSheetFacadeHost,
    initialConfig: ISheetPivotConfig,
    facadeMode: 'enterprise' | 'pro' = 'enterprise'
  ) {
    const resolvedId =
      initialConfig.id || initialConfig.targetSheetId || `pivot_${generateRandomId(6)}`;
    Object.defineProperty(this, '_host', {
      value: host,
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
    const cur = this._syncFromStore();
    const next: ISheetPivotConfig = {
      ...cur,
      ...(Array.isArray(config.row) ? { rowFields: [...config.row] } : {}),
      ...(Array.isArray(config.column) ? { columnFields: [...config.column] } : {}),
      ...(Array.isArray(config.filter)
        ? {
            filterFields: config.filter.map((f: any) =>
              typeof f === 'object' && f ? f : { field: String(f) }
            ),
          }
        : {}),
      ...(config.settings ? { proFieldSettings: Tools.deepClone(config.settings) } : {}),
    };
    return this._savePivotConfig(next, true);
  }

  getFieldSetting(fieldId: string): Record<string, any> | undefined {
    const settings = (this._syncFromStore().proFieldSettings ?? {}) as Record<string, any>;
    return settings[fieldId] ? Tools.deepClone(settings[fieldId]) : undefined;
  }

  async setFieldSetting(fieldId: string, setting: Record<string, any>): Promise<boolean> {
    const cur = this._syncFromStore();
    const settings = Tools.deepClone((cur.proFieldSettings ?? {}) as Record<string, any>);
    settings[fieldId] = { ...(settings[fieldId] ?? {}), ...Tools.deepClone(setting) };
    const ok = this._savePivotConfig({ ...cur, proFieldSettings: settings }, false);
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

  async setDateGroupingMode(fieldId: string, mode: PivotDateGroupingMode): Promise<boolean> {
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    groups[fieldId] = { ...(groups[fieldId] ?? {}), dateGroupingMode: mode };
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  getDateGroupingMode(fieldId: string): PivotDateGroupingMode {
    const groups = (this._syncFromStore().proGroupConfigs ?? {}) as Record<string, any>;
    return groups[fieldId]?.dateGroupingMode ?? PivotDateGroupingMode.Legacy;
  }

  async setDateGroupType(
    fieldId: string,
    dateTypes: PivotDateGroupFieldDateTypeEnum[]
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    groups[fieldId] = {
      ...(groups[fieldId] ?? {}),
      dateGroupingMode: PivotDateGroupingMode.Legacy,
      dateTypes: [...dateTypes],
    };
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  async setExcelDateGroup(
    fieldId: string,
    units: PivotExcelDateGroupUnit[],
    range?: { start?: number; end?: number }
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    groups[fieldId] = {
      ...(groups[fieldId] ?? {}),
      dateGroupingMode: PivotDateGroupingMode.ExcelLike,
      excelUnits: [...units],
      ...(range ? { range: Tools.deepClone(range) } : {}),
    };
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  async setNumberGroup(
    fieldId: string,
    config: { start: number; end: number; by: number }
  ): Promise<boolean> {
    if (!Number.isFinite(config.by) || config.by <= 0 || config.end < config.start) {
      return false;
    }
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    groups[fieldId] = { ...(groups[fieldId] ?? {}), numberGroup: Tools.deepClone(config) };
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
  }

  async setManualGroups(
    fieldId: string,
    manualGroups: Array<{ name: string; items: string[] }>
  ): Promise<boolean> {
    const cur = this._syncFromStore();
    const groups = Tools.deepClone((cur.proGroupConfigs ?? {}) as Record<string, any>);
    groups[fieldId] = {
      ...(groups[fieldId] ?? {}),
      manualGroups: Tools.deepClone(manualGroups),
    };
    return this._savePivotConfig({ ...cur, proGroupConfigs: groups }, true);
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
    const cur = this._syncFromStore();
    if (typeof sourceInfo === 'string') {
      return this._savePivotConfig({ ...cur, sourceRange: sourceInfo.trim() }, true);
    }
    const a1 = formatIRangeToA1(sourceInfo.range);
    return this._savePivotConfig(
      {
        ...cur,
        ...(sourceInfo.subUnitId ? { sourceSheetId: sourceInfo.subUnitId } : {}),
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

  async reset(): Promise<boolean> {
    const cur = this._syncFromStore();
    return this._savePivotConfig(
      {
        ...cur,
        rowFields: [],
        rowDimCols: [],
        columnFields: [],
        colDimCols: [],
        valueFields: [],
        filterFields: [],
        proFilters: {},
        proShowDataAs: {},
      },
      true
    );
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
    return new FSheetPivotChartBuilder(type, this._host, cfg.targetSheetId).setPivotTable(this);
  }

  newSlicer(fieldId: string): FSheetSlicerBuilder {
    const fields = this.getSourceFieldsInfo();
    const matched = fields.find((f) => f.id === fieldId);
    if (!matched) {
      throw new Error(`Invalid original Pivot source field ID for Slicer: ${fieldId}`);
    }
    const cfg = this._syncFromStore();
    const srcInfo = this.getSourceRangeInfo();
    return new FSheetSlicerBuilder(this._host, fieldId, cfg.targetSheetId || srcInfo.subUnitId)
      .setPivotTable(this)
      .setSourceRange(formatIRangeToA1(srcInfo.range))
      .setFieldName(matched.name);
  }

  newTimeline(fieldId: string): FSheetTimelineBuilder {
    const fields = this.getSourceFieldsInfo();
    const matched = fields.find((f) => f.id === fieldId);
    if (!matched || !matched.isOriginalField || matched.dataType !== 'date') {
      throw new Error(
        `Timeline requires a supported original Pivot date source field ID; got: ${fieldId}`
      );
    }
    const cfg = this._syncFromStore();
    const srcInfo = this.getSourceRangeInfo();
    return new FSheetTimelineBuilder(this._host, fieldId, cfg.targetSheetId || srcInfo.subUnitId)
      .setPivotTable(this)
      .setSourceRange(formatIRangeToA1(srcInfo.range))
      .setDateFieldName(matched.name);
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
