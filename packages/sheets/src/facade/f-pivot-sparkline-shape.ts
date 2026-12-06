import {
  generateRandomId,
  type IWorkbookData,
  Tools,
  type Workbook,
} from '@univerjs/core';
import {
  AddOrUpdateSheetShapeCommand,
  buildPivotLinkedChart,
  cellCoordsToA1,
  DrillDownSheetPivotCellCommand,
  exportWorkbookChartSvg,
  getCellYudaoMeta,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  type ISheetPivotConfig,
  type ISheetPivotValueField,
  type ISheetSparklineConfig,
  ISheetTemplateService,
  RefreshSheetPivotCommand,
  RemoveSheetChartCommand,
  RemoveSheetShapeCommand,
  resolveShapeDisplayText,
  type SheetFloatingChartType,
  type SheetFloatingShapeType,
  UpdateSheetChartCommand,
  UpdateSheetSparklineGroupCommand,
  YUDAO_SHEETS_CHARTS,
  YUDAO_SHEETS_PIVOTS,
  YUDAO_SHEETS_SHAPES,
  YUDAO_SHEETS_SPARKLINES,
} from '@yudaocode/univer-sheets';
import type { IFSheetFacadeHost } from './f-slicer-timeline-chart';

export type SparklineGroupType = 'line' | 'column' | 'winloss';

export type ISheetShapeInsertInput = Partial<ISheetFloatingShape> & {
  shapeType?: SheetFloatingShapeType;
};

function syncOwnProps<T extends object>(instance: Record<string, any>, nextCfg: T): void {
  for (const key of Object.keys(instance)) {
    if (!(key in nextCfg)) {
      delete instance[key];
    }
  }
  Object.assign(instance, Tools.deepClone(nextCfg));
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

function normalizeSparklineGroupType(
  rawType: ISheetSparklineConfig['type'] | undefined
): SparklineGroupType {
  if (rawType === 'column' || rawType === 'bar') return 'column';
  if (rawType === 'winloss' || rawType === 'winLoss') return 'winloss';
  return 'line';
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

export function collectWorkbookShapesWithResourceFallback(
  host: IFSheetFacadeHost,
  subUnitId?: string
): ISheetFloatingShape[] {
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const unitId = host.getId();
  let all = tplSvc.getShapes(unitId);
  if (all.length === 0 && tplSvc.getTemplateMetadata(unitId).shapes === undefined) {
    const shapeRes = readRawWorkbookResources(host.getWorkbook()).find(
      (r) => r.name === YUDAO_SHEETS_SHAPES
    );
    if (shapeRes?.data) {
      try {
        const parsed = JSON.parse(shapeRes.data);
        const list: ISheetFloatingShape[] = Array.isArray(parsed)
          ? parsed
          : Object.values(parsed ?? {}).flatMap((v) => (Array.isArray(v) ? v : []));
        if (list.length > 0) {
          tplSvc.setShapes(unitId, list);
          all = tplSvc.getShapes(unitId);
        }
      } catch {
        // Ignore malformed JSON
      }
    }
  }
  return subUnitId ? all.filter((s) => s.sheetId === subUnitId) : all;
}

interface ISparklineGroupDescriptor {
  id: string;
  sheetId: string;
  memberLocations: string[];
  configs: ISheetSparklineConfig[];
}

function collectSheetSparklineGroupDescriptors(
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
// 1. FSheetPivotChart
// ============================================================================

export interface FSheetPivotChart extends ISheetFloatingChart {}

export class FSheetPivotChart {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _chartId: string;
  declare private readonly _fallbackPivotId: string;

  constructor(host: IFSheetFacadeHost, initialConfig: ISheetFloatingChart) {
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_chartId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_fallbackPivotId', {
      value: initialConfig.pivotId ?? '',
      enumerable: false,
      configurable: true,
    });
    syncOwnProps(this as Record<string, any>, initialConfig);
  }

  private _syncFromStore(): ISheetFloatingChart {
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

  getId(): string {
    return this._chartId;
  }

  getPivotId(): string {
    return this._syncFromStore().pivotId ?? this._fallbackPivotId;
  }

  getConfig(): ISheetFloatingChart {
    return this._syncFromStore();
  }

  getTitle(): string {
    return this._syncFromStore().title;
  }

  setTitle(title: string): boolean {
    return this.update({ title });
  }

  getChartType(): SheetFloatingChartType {
    return this._syncFromStore().chartType;
  }

  setChartType(type: SheetFloatingChartType): boolean {
    return this.update({ chartType: type });
  }

  setPosition(left: number, top: number, width?: number, height?: number): boolean {
    return this.update({
      left,
      top,
      ...(width !== undefined ? { width } : {}),
      ...(height !== undefined ? { height } : {}),
    });
  }

  update(patch: Partial<ISheetFloatingChart>): boolean {
    const ok = this._host.getCommandService().syncExecuteCommand(UpdateSheetChartCommand.id, {
      unitId: this._host.getId(),
      chartId: this._chartId,
      patch,
    });
    this._syncFromStore();
    return ok;
  }

  exportSvg(): string {
    const cfg = this._syncFromStore();
    const allCharts = collectWorkbookChartsWithResourceFallback(this._host);
    const list = allCharts.some((c) => c.id === cfg.id) ? allCharts : [...allCharts, cfg];
    return exportWorkbookChartSvg(
      this._host.getWorkbook().save(),
      list,
      cfg.sheetId || this._host.getWorkbook().getActiveSheet()?.getSheetId() || '',
      cfg.id
    );
  }

  remove(): boolean {
    return this._host.getCommandService().syncExecuteCommand(RemoveSheetChartCommand.id, {
      unitId: this._host.getId(),
      chartId: this._chartId,
    });
  }

  toJSON(): ISheetFloatingChart {
    return this.getConfig();
  }
}

// ============================================================================
// 2. FPivotTable
// ============================================================================

export interface FPivotTable extends ISheetPivotConfig {}

export class FPivotTable {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _pivotId: string;

  constructor(host: IFSheetFacadeHost, initialConfig: ISheetPivotConfig) {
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

  getId(): string {
    return this._pivotId;
  }

  getConfig(): ISheetPivotConfig {
    return this._syncFromStore();
  }

  getSourceRange(): string {
    return this._syncFromStore().sourceRange ?? '';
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

  refresh(): boolean {
    const cur = this._syncFromStore();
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

  drillDown(row: number, col: number): string | null {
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
    return detailSheetId;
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
    return new FSheetPivotChart(this._host, saved);
  }

  toJSON(): ISheetPivotConfig {
    return this.getConfig();
  }
}

// ============================================================================
// 3. FSparklineGroup
// ============================================================================

export class FSparklineGroup {
  private readonly _host: IFSheetFacadeHost;
  private readonly _groupId: string;
  private readonly _sheetId: string;
  private readonly _memberLocations: string[];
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

  setType(type: SparklineGroupType): boolean {
    const normalized = normalizeSparklineGroupType(type);
    const ok = this._host
      .getCommandService()
      .syncExecuteCommand(UpdateSheetSparklineGroupCommand.id, {
        unitId: this._host.getId(),
        sheetId: this._sheetId,
        groupId: this._groupId,
        memberLocations: [...this._memberLocations],
        patch: { type: normalized },
      });
    this._syncFromStore();
    return ok;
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
        patch: { color },
      });
    this._syncFromStore();
    return ok;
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

// ============================================================================
// 4. FSheetShape
// ============================================================================

export interface FSheetShape extends ISheetFloatingShape {}

export class FSheetShape {
  declare private readonly _host: IFSheetFacadeHost;
  declare private readonly _shapeId: string;

  constructor(host: IFSheetFacadeHost, initialConfig: ISheetFloatingShape) {
    Object.defineProperty(this, '_host', {
      value: host,
      enumerable: false,
      configurable: true,
    });
    Object.defineProperty(this, '_shapeId', {
      value: initialConfig.id,
      enumerable: false,
      configurable: true,
    });
    syncOwnProps(this as Record<string, any>, initialConfig);
  }

  private _syncFromStore(): ISheetFloatingShape {
    const live = collectWorkbookShapesWithResourceFallback(this._host).find(
      (s) => s.id === this._shapeId
    );
    if (live) {
      syncOwnProps(this as Record<string, any>, live);
      return Tools.deepClone(live);
    }
    const fallback: Record<string, any> = {};
    for (const k of Object.keys(this)) {
      fallback[k] = (this as Record<string, any>)[k];
    }
    return fallback as ISheetFloatingShape;
  }

  getId(): string {
    return this._shapeId;
  }

  getConfig(): ISheetFloatingShape {
    return this._syncFromStore();
  }

  getShapeType(): SheetFloatingShapeType {
    return this._syncFromStore().shapeType;
  }

  getText(): string {
    return this._syncFromStore().text ?? '';
  }

  setText(text: string): boolean {
    return this.update({ text });
  }

  getFormula(): string | undefined {
    return this._syncFromStore().formula;
  }

  setFormula(formula: string): boolean {
    const trimmed = formula.trim();
    return this.update({ formula: trimmed === '' ? undefined : trimmed });
  }

  getDisplayText(): string {
    const cfg = this._syncFromStore();
    const sheet = resolveWorksheetOnWorkbook(this._host.getWorkbook(), cfg.sheetId);
    if (!sheet) return cfg.text ?? '';
    return resolveShapeDisplayText(sheet.getConfig(), cfg);
  }

  setPosition(left: number, top: number, width?: number, height?: number): boolean {
    return this.update({
      left,
      top,
      ...(width !== undefined ? { width } : {}),
      ...(height !== undefined ? { height } : {}),
    });
  }

  update(patch: Partial<ISheetFloatingShape>): boolean {
    const cur = this._syncFromStore();
    const nextCfg: ISheetFloatingShape = {
      ...cur,
      ...Tools.deepClone(patch),
      id: this._shapeId,
    };
    if ('formula' in patch && !patch.formula) {
      delete nextCfg.formula;
    }
    const ok = this._host.getCommandService().syncExecuteCommand(AddOrUpdateSheetShapeCommand.id, {
      unitId: this._host.getId(),
      shape: nextCfg,
    });
    this._syncFromStore();
    return ok;
  }

  remove(): boolean {
    return this._host.getCommandService().syncExecuteCommand(RemoveSheetShapeCommand.id, {
      unitId: this._host.getId(),
      shapeId: this._shapeId,
    });
  }

  toJSON(): ISheetFloatingShape {
    return this.getConfig();
  }
}
