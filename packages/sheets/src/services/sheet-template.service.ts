import { createIdentifier, Disposable, generateRandomId, type IWorkbookData, Tools } from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import type {
  ISheetAfterCompileEvent,
  ISheetAiCopilotAdapter,
  ISheetBeforeCompileEvent,
  ISheetBeforePrintOpenEvent,
  ISheetConditionPropertyRule,
  ISheetCustomGroupBucket,
  ISheetDrillLink,
  ISheetFloatingChart,
  ISheetFloatingShape,
  ISheetLoopBlockConfig,
  ISheetOutlineGroup,
  ISheetPivotConfig,
  ISheetPivotProvenance,
  ISheetPrintConfig,
  ISheetPrintEvent,
  ISheetPrintRenderConfig,
  ISheetProtectionConfig,
  ISheetQueryParamField,
  ISheetSlicerConfig,
  ISheetSparklineConfig,
  ISheetTemplateMetadata,
  ISheetTimelineConfig,
  ISheetVersionSnapshot,
  SheetCellMetaLayout,
  SheetImplicitExpand,
  SheetPlaceholderSyntax,
} from '../types/sheet-report';
import { parseA1Range } from '../utils/sheet-dataset-engine';

export type { SheetCellMetaLayout, SheetImplicitExpand, SheetPlaceholderSyntax };

export interface ISheetProtectionWarningEvent {
  unitId: string;
  message: string;
  timestamp: number;
}

export interface ISheetPrintDialogState {
  unitId: string;
  open: boolean;
}

export interface ISheetTemplateService {
  readonly metadataChange$: Observable<string>;
  readonly datasetMarkersEnabled$: Observable<boolean>;
  readonly protectionWarning$: Observable<ISheetProtectionWarningEvent | null>;
  readonly beforeCompile$: Observable<ISheetBeforeCompileEvent>;
  readonly afterCompile$: Observable<ISheetAfterCompileEvent>;
  readonly beforePrintOpen$: Observable<ISheetBeforePrintOpenEvent>;
  readonly printConfirmed$: Observable<ISheetPrintEvent>;
  readonly printCanceled$: Observable<ISheetPrintEvent>;
  readonly printDialogState$: Observable<ISheetPrintDialogState | null>;

  getTemplateMetadata(unitId: string): ISheetTemplateMetadata;
  setTemplateMetadata(unitId: string, metadata: ISheetTemplateMetadata): void;
  patchPrintConfig(unitId: string, patch: Partial<ISheetPrintConfig>): void;
  getPrintRenderConfig(unitId: string): ISheetPrintRenderConfig;
  updatePrintRenderConfig(
    unitId: string,
    patch: Partial<ISheetPrintRenderConfig>
  ): ISheetPrintRenderConfig;

  openPrintDialog(unitId: string, configPatch?: Partial<ISheetPrintConfig>): boolean;
  closePrintDialog(unitId: string, emitCanceled?: boolean): void;
  confirmPrint(unitId: string, configPatch?: Partial<ISheetPrintConfig>): void;
  isPrintDialogOpen(unitId: string): boolean;

  emitBeforeCompile(event: ISheetBeforeCompileEvent): ISheetBeforeCompileEvent;
  emitAfterCompile(event: ISheetAfterCompileEvent): void;
  emitBeforePrintOpen(event: ISheetBeforePrintOpenEvent): ISheetBeforePrintOpenEvent;
  emitPrintConfirmed(event: ISheetPrintEvent): void;
  emitPrintCanceled(event: ISheetPrintEvent): void;

  getSheetProtection(unitId: string): ISheetProtectionConfig | undefined;
  setSheetProtection(unitId: string, config: ISheetProtectionConfig | undefined): void;
  isCellEditable(
    unitId: string,
    row: number,
    col: number,
    subUnitId?: string,
    sheetName?: string
  ): boolean;
  notifyProtectionBlocked(unitId: string, message?: string): void;

  getAiCopilotAdapter(): ISheetAiCopilotAdapter | undefined;
  setAiCopilotAdapter(adapter: ISheetAiCopilotAdapter | undefined): void;

  getCharts(unitId: string): ISheetFloatingChart[];
  addOrUpdateChart(unitId: string, chart: ISheetFloatingChart): void;
  removeChart(unitId: string, chartId: string): void;
  setCharts(unitId: string, charts: ISheetFloatingChart[]): void;

  getLoopBlocks(unitId: string): ISheetLoopBlockConfig[];
  addOrUpdateLoopBlock(unitId: string, block: ISheetLoopBlockConfig): void;
  removeLoopBlock(unitId: string, blockId: string): void;

  getSlicers(unitId: string, sheetId?: string): ISheetSlicerConfig[];
  getSlicerById(unitId: string, slicerId: string): ISheetSlicerConfig | undefined;
  setSlicers(unitId: string, slicers: ISheetSlicerConfig[]): void;
  addOrUpdateSlicer(unitId: string, slicer: ISheetSlicerConfig): void;
  removeSlicer(unitId: string, slicerId: string): void;

  getTimelines(unitId: string, sheetId?: string): ISheetTimelineConfig[];
  getTimelineById(unitId: string, timelineId: string): ISheetTimelineConfig | undefined;
  setTimelines(unitId: string, timelines: ISheetTimelineConfig[]): void;
  addOrUpdateTimeline(unitId: string, timeline: ISheetTimelineConfig): void;
  removeTimeline(unitId: string, timelineId: string): void;

  getOutlines(unitId: string, sheetId?: string): ISheetOutlineGroup[];
  setOutlines(unitId: string, outlines: ISheetOutlineGroup[]): void;

  getShapes(unitId: string, sheetId?: string): ISheetFloatingShape[];
  setShapes(unitId: string, shapes: ISheetFloatingShape[]): void;
  addOrUpdateShape(unitId: string, shape: ISheetFloatingShape): void;
  removeShape(unitId: string, shapeId: string): void;

  getSparklines(unitId: string, sheetId?: string): ISheetSparklineConfig[];
  setSparklines(unitId: string, sheetId: string, sparklines: ISheetSparklineConfig[]): void;

  getPivotSource(unitId: string, pivotSheetId: string): ISheetPivotProvenance | undefined;
  setPivotSource(unitId: string, pivotSheetId: string, provenance: ISheetPivotProvenance): void;
  getPivots(unitId: string, sheetId?: string): ISheetPivotConfig[];
  setPivots(unitId: string, pivots: ISheetPivotConfig[]): void;
  addOrUpdatePivot(unitId: string, pivot: ISheetPivotConfig): void;
  removePivot(unitId: string, pivotId: string): void;

  getActiveDataset(unitId: string): Record<string, unknown> | undefined;
  setActiveDataset(unitId: string, data: Record<string, unknown> | undefined): void;

  getQueryParamFields(unitId: string): ISheetQueryParamField[];
  setQueryParamFields(unitId: string, fields: ISheetQueryParamField[]): void;

  getDrillLinks(unitId: string): ISheetDrillLink[];
  setDrillLinks(unitId: string, links: ISheetDrillLink[]): void;

  getConditionProperties(unitId: string): ISheetConditionPropertyRule[];
  setConditionProperties(unitId: string, rules: ISheetConditionPropertyRule[]): void;

  getCustomGroupBuckets(unitId: string): Record<string, ISheetCustomGroupBucket[]>;
  setCustomGroupBuckets(
    unitId: string,
    bucketsByKey: Record<string, ISheetCustomGroupBucket[]>
  ): void;

  saveVersionSnapshot(
    unitId: string,
    snapshot: IWorkbookData,
    label?: string,
    author?: string
  ): ISheetVersionSnapshot;
  listVersionSnapshots(unitId: string): ISheetVersionSnapshot[];
  getVersionSnapshot(unitId: string, versionId: string): ISheetVersionSnapshot | undefined;
  deleteVersionSnapshot(unitId: string, versionId: string): void;

  getDatasetMarkersEnabled(): boolean;
  setDatasetMarkersEnabled(enabled: boolean): void;

  getCellMetaLayout(unitId?: string): SheetCellMetaLayout;
  setCellMetaLayout(layout: SheetCellMetaLayout): void;

  getPlaceholderSyntax(unitId?: string): SheetPlaceholderSyntax;
  setPlaceholderSyntax(syntax: SheetPlaceholderSyntax): void;

  getImplicitExpand(unitId?: string): SheetImplicitExpand;
  setImplicitExpand(mode: SheetImplicitExpand): void;

  notifyCanvasRefresh(unitId?: string): void;
}

export const ISheetTemplateService = createIdentifier<ISheetTemplateService>(
  'yudao.univer-sheets.template.service'
);

export class SheetTemplateService extends Disposable implements ISheetTemplateService {
  private readonly _metadataChange$ = new BehaviorSubject<string>('');
  private readonly _datasetMarkersEnabled$ = new BehaviorSubject<boolean>(false);
  private readonly _protectionWarning$ = new BehaviorSubject<ISheetProtectionWarningEvent | null>(null);
  private readonly _beforeCompile$ = new Subject<ISheetBeforeCompileEvent>();
  private readonly _afterCompile$ = new Subject<ISheetAfterCompileEvent>();
  private readonly _beforePrintOpen$ = new Subject<ISheetBeforePrintOpenEvent>();
  private readonly _printConfirmed$ = new Subject<ISheetPrintEvent>();
  private readonly _printCanceled$ = new Subject<ISheetPrintEvent>();
  private readonly _printDialogState$ = new BehaviorSubject<ISheetPrintDialogState | null>(null);
  private readonly _metadataByUnit = new Map<string, ISheetTemplateMetadata>();
  private readonly _versionsByUnit = new Map<string, ISheetVersionSnapshot[]>();
  private readonly _datasetByUnit = new Map<string, Record<string, unknown>>();
  private readonly _printRenderConfigByUnit = new Map<string, ISheetPrintRenderConfig>();
  private readonly _printDialogOpenByUnit = new Map<string, boolean>();
  private _cellMetaLayout: SheetCellMetaLayout = 'nested';
  private _placeholderSyntax: SheetPlaceholderSyntax = 'dollar';
  private _implicitExpand: SheetImplicitExpand = 'none';
  private _aiCopilotAdapter?: ISheetAiCopilotAdapter;

  readonly metadataChange$ = this._metadataChange$.asObservable();
  readonly datasetMarkersEnabled$ = this._datasetMarkersEnabled$.asObservable();
  readonly protectionWarning$ = this._protectionWarning$.asObservable();
  readonly beforeCompile$ = this._beforeCompile$.asObservable();
  readonly afterCompile$ = this._afterCompile$.asObservable();
  readonly beforePrintOpen$ = this._beforePrintOpen$.asObservable();
  readonly printConfirmed$ = this._printConfirmed$.asObservable();
  readonly printCanceled$ = this._printCanceled$.asObservable();
  readonly printDialogState$ = this._printDialogState$.asObservable();

  constructor() {
    super();
    this.disposeWithMe({
      dispose: () => {
        this._metadataChange$.complete();
        this._datasetMarkersEnabled$.complete();
        this._protectionWarning$.complete();
        this._beforeCompile$.complete();
        this._afterCompile$.complete();
        this._beforePrintOpen$.complete();
        this._printConfirmed$.complete();
        this._printCanceled$.complete();
        this._printDialogState$.complete();
      },
    });
  }

  getTemplateMetadata(unitId: string): ISheetTemplateMetadata {
    return this._metadataByUnit.get(unitId) ?? {};
  }

  setTemplateMetadata(unitId: string, metadata: ISheetTemplateMetadata): void {
    this._metadataByUnit.set(unitId, metadata);
    this._metadataChange$.next(`${unitId}:${Date.now()}`);
  }

  patchPrintConfig(unitId: string, patch: Partial<ISheetPrintConfig>): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      printConfig: {
        ...(prev.printConfig ?? {}),
        ...patch,
      },
    });
  }

  getPrintRenderConfig(unitId: string): ISheetPrintRenderConfig {
    const stored = this._printRenderConfigByUnit.get(unitId) ?? {};
    const pCfg = this.getTemplateMetadata(unitId).printConfig ?? {};
    return {
      ...(pCfg.showGridlines !== undefined ? { showGridlines: pCfg.showGridlines } : {}),
      ...(pCfg.showPageBreakLines !== undefined
        ? { showPageBreakLines: pCfg.showPageBreakLines }
        : {}),
      ...(pCfg.watermarkText !== undefined ? { watermarkText: pCfg.watermarkText } : {}),
      ...(pCfg.watermarkImageUrl !== undefined
        ? { watermarkImageUrl: pCfg.watermarkImageUrl }
        : {}),
      ...(pCfg.headerLeft !== undefined ? { headerLeft: pCfg.headerLeft } : {}),
      ...(pCfg.headerCenter !== undefined ? { headerCenter: pCfg.headerCenter } : {}),
      ...(pCfg.headerRight !== undefined ? { headerRight: pCfg.headerRight } : {}),
      ...(pCfg.footerLeft !== undefined ? { footerLeft: pCfg.footerLeft } : {}),
      ...(pCfg.footerCenter !== undefined ? { footerCenter: pCfg.footerCenter } : {}),
      ...(pCfg.footerRight !== undefined ? { footerRight: pCfg.footerRight } : {}),
      ...(pCfg.excludeBackgroundOnPrint !== undefined
        ? { excludeBackgroundOnPrint: pCfg.excludeBackgroundOnPrint }
        : {}),
      ...stored,
    };
  }

  updatePrintRenderConfig(
    unitId: string,
    patch: Partial<ISheetPrintRenderConfig>
  ): ISheetPrintRenderConfig {
    const nextRenderCfg: ISheetPrintRenderConfig = {
      ...this.getPrintRenderConfig(unitId),
      ...patch,
    };
    this._printRenderConfigByUnit.set(unitId, nextRenderCfg);

    const syncPrintPatch: Partial<ISheetPrintConfig> = {};
    if (patch.showGridlines !== undefined) syncPrintPatch.showGridlines = patch.showGridlines;
    if (patch.showPageBreakLines !== undefined) {
      syncPrintPatch.showPageBreakLines = patch.showPageBreakLines;
    }
    if (patch.watermarkText !== undefined) syncPrintPatch.watermarkText = patch.watermarkText;
    if (patch.watermarkImageUrl !== undefined) {
      syncPrintPatch.watermarkImageUrl = patch.watermarkImageUrl;
    }
    if (patch.headerLeft !== undefined) syncPrintPatch.headerLeft = patch.headerLeft;
    if (patch.headerCenter !== undefined) syncPrintPatch.headerCenter = patch.headerCenter;
    if (patch.headerRight !== undefined) syncPrintPatch.headerRight = patch.headerRight;
    if (patch.footerLeft !== undefined) syncPrintPatch.footerLeft = patch.footerLeft;
    if (patch.footerCenter !== undefined) syncPrintPatch.footerCenter = patch.footerCenter;
    if (patch.footerRight !== undefined) syncPrintPatch.footerRight = patch.footerRight;
    if (patch.excludeBackgroundOnPrint !== undefined) {
      syncPrintPatch.excludeBackgroundOnPrint = patch.excludeBackgroundOnPrint;
    }
    if (Object.keys(syncPrintPatch).length > 0) {
      this.patchPrintConfig(unitId, syncPrintPatch);
    } else {
      this._metadataChange$.next(`${unitId}:printRender:${Date.now()}`);
    }
    return nextRenderCfg;
  }

  openPrintDialog(unitId: string, configPatch?: Partial<ISheetPrintConfig>): boolean {
    if (configPatch && Object.keys(configPatch).length > 0) {
      this.patchPrintConfig(unitId, configPatch);
    }
    const event: ISheetBeforePrintOpenEvent = {
      unitId,
      printConfig: { ...(this.getTemplateMetadata(unitId).printConfig ?? {}) },
      cancel: false,
    };
    this.emitBeforePrintOpen(event);
    if (event.cancel === true) {
      return false;
    }
    this._printDialogOpenByUnit.set(unitId, true);
    this._printDialogState$.next({ unitId, open: true });
    return true;
  }

  closePrintDialog(unitId: string, emitCanceled = true): void {
    const wasOpen = this._printDialogOpenByUnit.get(unitId) === true;
    this._printDialogOpenByUnit.set(unitId, false);
    this._printDialogState$.next({ unitId, open: false });
    if (emitCanceled) {
      this.emitPrintCanceled({
        unitId,
        printConfig: { ...(this.getTemplateMetadata(unitId).printConfig ?? {}) },
        renderConfig: this.getPrintRenderConfig(unitId),
        timestamp: Date.now(),
      });
    } else if (wasOpen) {
      this._metadataChange$.next(`${unitId}:printClose:${Date.now()}`);
    }
  }

  confirmPrint(unitId: string, configPatch?: Partial<ISheetPrintConfig>): void {
    if (configPatch && Object.keys(configPatch).length > 0) {
      this.patchPrintConfig(unitId, configPatch);
    }
    this._printDialogOpenByUnit.set(unitId, false);
    this._printDialogState$.next({ unitId, open: false });
    this.emitPrintConfirmed({
      unitId,
      printConfig: { ...(this.getTemplateMetadata(unitId).printConfig ?? {}) },
      renderConfig: this.getPrintRenderConfig(unitId),
      timestamp: Date.now(),
    });
  }

  isPrintDialogOpen(unitId: string): boolean {
    return this._printDialogOpenByUnit.get(unitId) === true;
  }

  emitBeforeCompile(event: ISheetBeforeCompileEvent): ISheetBeforeCompileEvent {
    this._beforeCompile$.next(event);
    return event;
  }

  emitAfterCompile(event: ISheetAfterCompileEvent): void {
    this._afterCompile$.next(event);
  }

  emitBeforePrintOpen(event: ISheetBeforePrintOpenEvent): ISheetBeforePrintOpenEvent {
    this._beforePrintOpen$.next(event);
    return event;
  }

  emitPrintConfirmed(event: ISheetPrintEvent): void {
    this._printConfirmed$.next(event);
  }

  emitPrintCanceled(event: ISheetPrintEvent): void {
    this._printCanceled$.next(event);
  }

  getSheetProtection(unitId: string): ISheetProtectionConfig | undefined {
    return this.getTemplateMetadata(unitId).protection;
  }

  setSheetProtection(unitId: string, config: ISheetProtectionConfig | undefined): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      protection: config,
    });
  }

  isCellEditable(
    unitId: string,
    row: number,
    col: number,
    subUnitId?: string,
    sheetName?: string
  ): boolean {
    const prot = this.getSheetProtection(unitId);
    if (!prot || !prot.enabled) return true;

    const rawList = prot.editableRanges ?? [];
    if (rawList.length === 0) {
      return false;
    }

    for (const rawEntry of rawList) {
      const tokens = String(rawEntry ?? '')
        .split(/[,;\s]+/)
        .map((s) => s.trim())
        .filter(Boolean);

      for (const token of tokens) {
        let rangePart = token;
        const bangIdx = token.indexOf('!');
        if (bangIdx > 0) {
          const sheetQual = token.slice(0, bangIdx).replace(/^'|'$/g, '');
          rangePart = token.slice(bangIdx + 1);
          if (
            (subUnitId || sheetName) &&
            sheetQual !== subUnitId &&
            sheetQual !== sheetName
          ) {
            continue;
          }
        }
        const rng = parseA1Range(rangePart);
        if (
          rng &&
          row >= rng.startRow &&
          row <= rng.endRow &&
          col >= rng.startColumn &&
          col <= rng.endColumn
        ) {
          return true;
        }
      }
    }

    return false;
  }

  notifyProtectionBlocked(unitId: string, message?: string): void {
    const prot = this.getSheetProtection(unitId);
    const finalMsg =
      message ||
      prot?.message ||
      '当前区域受工作表锁定保护，仅允许在可编辑区域内修改内容';
    this._protectionWarning$.next({
      unitId,
      message: finalMsg,
      timestamp: Date.now(),
    });
  }

  getAiCopilotAdapter(): ISheetAiCopilotAdapter | undefined {
    return this._aiCopilotAdapter;
  }

  setAiCopilotAdapter(adapter: ISheetAiCopilotAdapter | undefined): void {
    this._aiCopilotAdapter = adapter;
  }

  getCharts(unitId: string): ISheetFloatingChart[] {
    return this.getTemplateMetadata(unitId).charts ?? [];
  }

  setCharts(unitId: string, charts: ISheetFloatingChart[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      charts,
    });
  }

  addOrUpdateChart(unitId: string, chart: ISheetFloatingChart): void {
    const cur = [...this.getCharts(unitId)];
    const idx = cur.findIndex((c) => c.id === chart.id);
    if (idx >= 0) cur[idx] = chart;
    else cur.push(chart);
    this.setCharts(unitId, cur);
  }

  removeChart(unitId: string, chartId: string): void {
    this.setCharts(
      unitId,
      this.getCharts(unitId).filter((c) => c.id !== chartId)
    );
  }

  getLoopBlocks(unitId: string): ISheetLoopBlockConfig[] {
    return this.getTemplateMetadata(unitId).loopBlocks ?? [];
  }

  addOrUpdateLoopBlock(unitId: string, block: ISheetLoopBlockConfig): void {
    const prev = this.getTemplateMetadata(unitId);
    const cur = [...(prev.loopBlocks ?? [])];
    const idx = cur.findIndex((b) => b.id === block.id);
    if (idx >= 0) cur[idx] = block;
    else cur.push(block);
    this.setTemplateMetadata(unitId, { ...prev, loopBlocks: cur });
  }

  removeLoopBlock(unitId: string, blockId: string): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      loopBlocks: (prev.loopBlocks ?? []).filter((b) => b.id !== blockId),
    });
  }

  getSlicers(unitId: string, sheetId?: string): ISheetSlicerConfig[] {
    const all = this.getTemplateMetadata(unitId).slicers ?? [];
    return sheetId ? all.filter((s) => s.sheetId === sheetId) : all;
  }

  getSlicerById(unitId: string, slicerId: string): ISheetSlicerConfig | undefined {
    return (this.getTemplateMetadata(unitId).slicers ?? []).find((s) => s.id === slicerId);
  }

  setSlicers(unitId: string, slicers: ISheetSlicerConfig[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, { ...prev, slicers });
  }

  addOrUpdateSlicer(unitId: string, slicer: ISheetSlicerConfig): void {
    const cur = [...this.getSlicers(unitId)];
    const idx = cur.findIndex((s) => s.id === slicer.id);
    if (idx >= 0) cur[idx] = slicer;
    else cur.push(slicer);
    this.setSlicers(unitId, cur);
  }

  removeSlicer(unitId: string, slicerId: string): void {
    this.setSlicers(
      unitId,
      this.getSlicers(unitId).filter((s) => s.id !== slicerId)
    );
  }

  getTimelines(unitId: string, sheetId?: string): ISheetTimelineConfig[] {
    const all = this.getTemplateMetadata(unitId).timelines ?? [];
    return sheetId ? all.filter((t) => t.sheetId === sheetId) : all;
  }

  getTimelineById(unitId: string, timelineId: string): ISheetTimelineConfig | undefined {
    return (this.getTemplateMetadata(unitId).timelines ?? []).find((t) => t.id === timelineId);
  }

  setTimelines(unitId: string, timelines: ISheetTimelineConfig[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, { ...prev, timelines });
  }

  addOrUpdateTimeline(unitId: string, timeline: ISheetTimelineConfig): void {
    const cur = [...this.getTimelines(unitId)];
    const idx = cur.findIndex((t) => t.id === timeline.id);
    if (idx >= 0) cur[idx] = timeline;
    else cur.push(timeline);
    this.setTimelines(unitId, cur);
  }

  removeTimeline(unitId: string, timelineId: string): void {
    this.setTimelines(
      unitId,
      this.getTimelines(unitId).filter((t) => t.id !== timelineId)
    );
  }

  getOutlines(unitId: string, sheetId?: string): ISheetOutlineGroup[] {
    const all = this.getTemplateMetadata(unitId).outlines ?? [];
    return sheetId ? all.filter((o) => o.sheetId === sheetId) : all;
  }

  setOutlines(unitId: string, outlines: ISheetOutlineGroup[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, { ...prev, outlines });
  }

  getShapes(unitId: string, sheetId?: string): ISheetFloatingShape[] {
    const all = this.getTemplateMetadata(unitId).shapes ?? [];
    return sheetId ? all.filter((s) => s.sheetId === sheetId) : all;
  }

  setShapes(unitId: string, shapes: ISheetFloatingShape[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, { ...prev, shapes });
  }

  addOrUpdateShape(unitId: string, shape: ISheetFloatingShape): void {
    const cur = [...this.getShapes(unitId)];
    const idx = cur.findIndex((s) => s.id === shape.id);
    if (idx >= 0) cur[idx] = shape;
    else cur.push(shape);
    this.setShapes(unitId, cur);
  }

  removeShape(unitId: string, shapeId: string): void {
    this.setShapes(
      unitId,
      this.getShapes(unitId).filter((s) => s.id !== shapeId)
    );
  }

  getSparklines(unitId: string, sheetId?: string): ISheetSparklineConfig[] {
    const map = this.getTemplateMetadata(unitId).sparklines ?? {};
    if (sheetId) {
      return Tools.deepClone(map[sheetId] ?? []);
    }
    return Object.values(map).flatMap((arr) => (Array.isArray(arr) ? Tools.deepClone(arr) : []));
  }

  setSparklines(unitId: string, sheetId: string, sparklines: ISheetSparklineConfig[]): void {
    const prev = this.getTemplateMetadata(unitId);
    const nextMap = { ...(prev.sparklines ?? {}), [sheetId]: Tools.deepClone(sparklines) };
    this.setTemplateMetadata(unitId, { ...prev, sparklines: nextMap });
  }

  getPivotSource(unitId: string, pivotSheetId: string): ISheetPivotProvenance | undefined {
    return this.getTemplateMetadata(unitId).pivotSources?.[pivotSheetId];
  }

  setPivotSource(unitId: string, pivotSheetId: string, provenance: ISheetPivotProvenance): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      pivotSources: {
        ...(prev.pivotSources ?? {}),
        [pivotSheetId]: Tools.deepClone(provenance),
      },
    });
  }

  getPivots(unitId: string, sheetId?: string): ISheetPivotConfig[] {
    const all = this.getTemplateMetadata(unitId).pivots ?? [];
    return sheetId
      ? all.filter((p) => p.targetSheetId === sheetId || (!p.targetSheetId && p.sourceSheetId === sheetId))
      : all;
  }

  setPivots(unitId: string, pivots: ISheetPivotConfig[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      pivots: Tools.deepClone(pivots),
    });
  }

  addOrUpdatePivot(unitId: string, pivot: ISheetPivotConfig): void {
    const cur = [...this.getPivots(unitId)];
    const pid = pivot.id || `pivot_${generateRandomId(6)}`;
    const nextItem: ISheetPivotConfig = { ...Tools.deepClone(pivot), id: pid };
    const idx = cur.findIndex((p) => p.id === pid);
    if (idx >= 0) cur[idx] = nextItem;
    else cur.push(nextItem);
    this.setPivots(unitId, cur);
  }

  removePivot(unitId: string, pivotId: string): void {
    this.setPivots(
      unitId,
      this.getPivots(unitId).filter((p) => p.id !== pivotId)
    );
  }

  getActiveDataset(unitId: string): Record<string, unknown> | undefined {
    return this._datasetByUnit.get(unitId) ?? this.getTemplateMetadata(unitId).sampleData;
  }

  setActiveDataset(unitId: string, data: Record<string, unknown> | undefined): void {
    if (data) {
      this._datasetByUnit.set(unitId, data);
    } else {
      this._datasetByUnit.delete(unitId);
    }
  }

  getQueryParamFields(unitId: string): ISheetQueryParamField[] {
    return this.getTemplateMetadata(unitId).queryParamFields ?? [];
  }

  setQueryParamFields(unitId: string, fields: ISheetQueryParamField[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      queryParamFields: Tools.deepClone(fields),
    });
  }

  getDrillLinks(unitId: string): ISheetDrillLink[] {
    return this.getTemplateMetadata(unitId).drillLinks ?? [];
  }

  setDrillLinks(unitId: string, links: ISheetDrillLink[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      drillLinks: Tools.deepClone(links),
    });
  }

  getConditionProperties(unitId: string): ISheetConditionPropertyRule[] {
    return this.getTemplateMetadata(unitId).conditionProperties ?? [];
  }

  setConditionProperties(unitId: string, rules: ISheetConditionPropertyRule[]): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      conditionProperties: Tools.deepClone(rules),
    });
  }

  getCustomGroupBuckets(unitId: string): Record<string, ISheetCustomGroupBucket[]> {
    return this.getTemplateMetadata(unitId).customGroupBuckets ?? {};
  }

  setCustomGroupBuckets(
    unitId: string,
    bucketsByKey: Record<string, ISheetCustomGroupBucket[]>
  ): void {
    const prev = this.getTemplateMetadata(unitId);
    this.setTemplateMetadata(unitId, {
      ...prev,
      customGroupBuckets: Tools.deepClone(bucketsByKey),
    });
  }

  saveVersionSnapshot(
    unitId: string,
    snapshot: IWorkbookData,
    label?: string,
    author = '当前设计员'
  ): ISheetVersionSnapshot {
    const list = [...(this._versionsByUnit.get(unitId) ?? [])];
    const sheetCount = Object.keys(snapshot.sheets ?? {}).length;
    let nonEmptyCells = 0;
    for (const sh of Object.values(snapshot.sheets ?? {})) {
      for (const rowObj of Object.values(sh?.cellData ?? {})) {
        for (const cell of Object.values((rowObj ?? {}) as Record<string, any>)) {
          if (cell?.v != null && String(cell.v) !== '') nonEmptyCells++;
        }
      }
    }
    const entry: ISheetVersionSnapshot = {
      id: `ver_${generateRandomId(6)}`,
      unitId,
      label: label?.trim() || `里程碑 V${list.length + 1}`,
      author,
      createdAt: new Date().toISOString(),
      summary: `${sheetCount} 张工作表 · ${nonEmptyCells} 个非空单元格`,
      snapshot: Tools.deepClone(snapshot),
    };
    list.unshift(entry);
    this._versionsByUnit.set(unitId, list.slice(0, 30));
    this._metadataChange$.next(`${unitId}:ver:${Date.now()}`);
    return entry;
  }

  listVersionSnapshots(unitId: string): ISheetVersionSnapshot[] {
    return this._versionsByUnit.get(unitId) ?? [];
  }

  getVersionSnapshot(unitId: string, versionId: string): ISheetVersionSnapshot | undefined {
    return (this._versionsByUnit.get(unitId) ?? []).find((v) => v.id === versionId);
  }

  deleteVersionSnapshot(unitId: string, versionId: string): void {
    const next = (this._versionsByUnit.get(unitId) ?? []).filter((v) => v.id !== versionId);
    this._versionsByUnit.set(unitId, next);
    this._metadataChange$.next(`${unitId}:ver:${Date.now()}`);
  }

  getDatasetMarkersEnabled(): boolean {
    return this._datasetMarkersEnabled$.getValue();
  }

  setDatasetMarkersEnabled(enabled: boolean): void {
    if (this._datasetMarkersEnabled$.getValue() !== enabled) {
      this._datasetMarkersEnabled$.next(enabled);
    }
  }

  getCellMetaLayout(unitId?: string): SheetCellMetaLayout {
    const unitLayout = unitId ? this.getTemplateMetadata(unitId).cellMetaLayout : undefined;
    return unitLayout === 'flat' || unitLayout === 'nested' ? unitLayout : this._cellMetaLayout;
  }

  setCellMetaLayout(layout: SheetCellMetaLayout): void {
    const next: SheetCellMetaLayout = layout === 'flat' ? 'flat' : 'nested';
    if (this._cellMetaLayout !== next) {
      this._cellMetaLayout = next;
      this.notifyCanvasRefresh();
    }
  }

  getPlaceholderSyntax(unitId?: string): SheetPlaceholderSyntax {
    const unitSyntax = unitId ? this.getTemplateMetadata(unitId).placeholderSyntax : undefined;
    return unitSyntax === 'hash' || unitSyntax === 'dollar'
      ? unitSyntax
      : this._placeholderSyntax;
  }

  setPlaceholderSyntax(syntax: SheetPlaceholderSyntax): void {
    const next: SheetPlaceholderSyntax = syntax === 'hash' ? 'hash' : 'dollar';
    if (this._placeholderSyntax !== next) {
      this._placeholderSyntax = next;
      this.notifyCanvasRefresh();
    }
  }

  getImplicitExpand(unitId?: string): SheetImplicitExpand {
    const unitExpand = unitId ? this.getTemplateMetadata(unitId).implicitExpand : undefined;
    return unitExpand === 'v' || unitExpand === 'none' ? unitExpand : this._implicitExpand;
  }

  setImplicitExpand(mode: SheetImplicitExpand): void {
    const next: SheetImplicitExpand = mode === 'v' ? 'v' : 'none';
    if (this._implicitExpand !== next) {
      this._implicitExpand = next;
      this.notifyCanvasRefresh();
    }
  }

  notifyCanvasRefresh(unitId = 'active'): void {
    this._metadataChange$.next(`${unitId}:${Date.now()}`);
  }
}
