import {
  generateRandomId,
  ICommandService,
  type IDisposable,
  Inject,
  Injector,
  type IWorkbookData,
  Tools,
  type Workbook,
} from '@univerjs/core';
import {
  AddOrUpdateSheetShapeCommand,
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplyImportedSheetDataCommand,
  ApplyImportedWorkbookDataCommand,
  applyNamedFunctionsToSheet,
  ApplySheetConditionPropertiesCommand,
  ApplySheetFilterViewCommand,
  ApplySheetQueryParamsAndFillCommand,
  ApplySheetScenarioCommand,
  ApplySheetSlicerSelectionCommand,
  ApplySheetTimelineFilterCommand,
  BindSheetCellDatasetCommand,
  bindWorkbookToHtml,
  buildWatchWindowSnapshot,
  cellCoordsToA1,
  compareWorkbooks,
  computeWhatIfDataTable,
  DeduplicateSheetRowsCommand,
  DeleteSheetFillRowCommand,
  DrillDownSheetPivotCellCommand,
  evaluateConditionalFormatChain,
  evaluateFilterViewVisibleRows,
  evaluateFormulaSteps,
  expandNamedFunctionsInFormula,
  ExpandSheetOutlineToLevelCommand,
  exportSheetReportPackage,
  exportWorkbookChartSvg,
  exportWorkbookToLegacyXlsBytes,
  exportWorkbookToXmlReportTemplate,
  exportXlsbBytes,
  type ExternalSheetValuesInput,
  extractSheetFillChangeset,
  extractSheetFillValues,
  FillSheetDatasetCommand,
  FilterSheetRowsByColorCommand,
  GenerateSheetPivotCommand,
  generateMockDatasetForTemplate,
  generateSheetFormulaByPrompt,
  generateSheetReportByPrompt,
  GoalSeekSheetCommand,
  GroupSheetOutlineCommand,
  type IConditionalFormatEvalResult,
  type IFilterViewEvalResult,
  type IHtmlWorkbookBindingHandle,
  type IImportExcelToFillOptions,
  type IImportExcelToFillResult,
  importExcelIntoFillWorkbook,
  importLegacyXlsToWorkbook,
  importSheetReportPackage,
  importXlsbBytes,
  importXmlReportTemplateToWorkbook,
  InsertChartSheetCommand,
  InsertSheetFillRowCommand,
  type ISheetAfterCompileEvent,
  type ISheetAuditingCellNode,
  type ISheetBeforeCompileEvent,
  type ISheetBeforePrintOpenEvent,
  type ISheetBoundCellInfo,
  type ISheetCellNote,
  type ISheetCellYudaoMeta,
  type ISheetConditionalRule,
  type ISheetConditionPropertyRule,
  type ISheetCustomGroupBucket,
  type ISheetDefinedName,
  type ISheetDictOption,
  type ISheetDrillDownEvent,
  type ISheetDrillLink,
  type ISheetFillChangeset,
  type ISheetFillSubmitPayload,
  type ISheetFillSubmittedEvent,
  type ISheetFillValidationResult,
  type ISheetFilterView,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  type ISheetGoalSeekOptions,
  type ISheetGoalSeekResult,
  type ISheetImportOutcomeReport,
  type ISheetIoCapabilities,
  ISheetIoService,
  type ISheetLoopBlockConfig,
  type ISheetNamedFunction,
  type ISheetOutlineGroup,
  type ISheetPaginationOptions,
  type ISheetPaginationResult,
  type ISheetPivotConfig,
  type ISheetPrintConfig,
  type ISheetPrintEvent,
  type ISheetPrintRenderConfig,
  type ISheetProtectionConfig,
  type ISheetQueryParamField,
  type ISheetReportPackage,
  type ISheetResolvedDrillLink,
  type ISheetSlicerConfig,
  type ISheetStructuredTable,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  type ISheetTimelineConfig,
  type ISheetVersionSnapshot,
  type ISheetWatchItem,
  type ISheetWatchSnapshotItem,
  type ISheetWhatIfScenario,
  type ISheetWorkbookDiffResult,
  type IWhatIfDataTableOptions,
  type IWhatIfDataTableResult,
  type IXmlReportImportResult,
  paginateWorkbookSnapshot,
  registerNamedFunction,
  RemoveSheetFilterViewCommand,
  RemoveSheetShapeCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
  resolveExternalWorkbookLinks,
  resolveSheetDrillLink,
  resolveStructuredTableFormula,
  RestoreSheetVersionCommand,
  SaveSheetFilterViewCommand,
  SaveSheetVersionCommand,
  scanWorkbookBoundCells,
  setExternalWorkbookCache,
  SetSheetCellMetaCommand,
  SetSheetCellNoteCommand,
  SetSheetConditionPropertiesCommand,
  SetSheetQueryParamFieldsCommand,
  SetWorkbookStructureLockCommand,
  type SheetIoTarget,
  SortSheetRangeByColorCommand,
  SplitSheetTextToColumnsCommand,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetOutlineCommand,
  ToggleSheetTreeNodeCommand,
  traceFormulaDependents,
  traceFormulaPrecedents,
  TrimSheetRangeWhitespaceCommand,
  UngroupSheetOutlineCommand,
  validateSheetFillForm,
  validateSheetFillFormAsync,
  YUDAO_SHEETS_FILTER_VIEWS,
  YUDAO_SHEETS_NAMED_FUNCTIONS,
  YUDAO_SHEETS_SLICERS,
  YUDAO_SHEETS_SPARKLINES,
  YUDAO_SHEETS_TIMELINES,
} from '@yudaocode/univer-sheets';

import {
  collectWorkbookFilterViewsWithResourceFallback,
} from './f-filter-view-pro';
import {
  type CustomDataFieldManager,
  resolveCustomDataFieldManager,
} from './f-generic-pivot';
import {
  collectWorkbookChartsWithResourceFallback,
  collectWorkbookPivotConfigs,
  collectWorkbookShapesWithResourceFallback,
  collectWorkbookSparklineGroups,
  FPivotTable,
  FSheetPivotChart,
  FSheetShape,
  FSparklineGroup,
  type ISheetShapeInsertInput,
} from './f-pivot-sparkline-shape';
import {
  FChart,
  FChartBuilder,
  FSheetSlicer,
  FSheetSlicerBuilder,
  FSheetTimeline,
  FSheetTimelineBuilder,
} from './f-slicer-timeline-chart';

export class FEnterpriseWorkbook {
  constructor(
    private readonly _workbook: Workbook,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService
  ) {}

  getId(): string {
    return this._workbook.getUnitId();
  }

  getName(): string {
    return this._workbook.name;
  }

  getWorkbook(): Workbook {
    return this._workbook;
  }

  getInjector(): Injector {
    return this._injector;
  }

  getCommandService(): ICommandService {
    return this._commandService;
  }

  asEnterpriseWorkbook(): FEnterpriseWorkbook {
    return this;
  }

  private _syncMetadataResources(): void {
    const internalSnap = (this._workbook as unknown as { _snapshot?: IWorkbookData })._snapshot;
    if (!internalSnap) return;
    const meta = this.getTemplateMetadata();
    const managed = new Set<string>([
      YUDAO_SHEETS_SLICERS,
      YUDAO_SHEETS_TIMELINES,
      YUDAO_SHEETS_NAMED_FUNCTIONS,
      YUDAO_SHEETS_FILTER_VIEWS,
    ]);
    if (meta.sparklines !== undefined) {
      managed.add(YUDAO_SHEETS_SPARKLINES);
    }
    const others = (internalSnap.resources ?? []).filter((r) => !managed.has(r.name));
    const next = [...others];
    if (meta.slicers && meta.slicers.length > 0) {
      next.push({ name: YUDAO_SHEETS_SLICERS, data: JSON.stringify(meta.slicers) });
    }
    if (meta.timelines && meta.timelines.length > 0) {
      next.push({ name: YUDAO_SHEETS_TIMELINES, data: JSON.stringify(meta.timelines) });
    }
    if (meta.namedFunctions && meta.namedFunctions.length > 0) {
      next.push({ name: YUDAO_SHEETS_NAMED_FUNCTIONS, data: JSON.stringify(meta.namedFunctions) });
    }
    if (meta.filterViews && meta.filterViews.length > 0) {
      const activeMap = meta.activeFilterViewBySheet ?? {};
      const enrichedViews = meta.filterViews.map((fv) => ({
        ...fv,
        ...(activeMap[fv.sheetId] !== undefined
          ? { isActive: activeMap[fv.sheetId] === fv.id }
          : fv.isActive !== undefined
            ? { isActive: Boolean(fv.isActive) }
            : {}),
      }));
      next.push({ name: YUDAO_SHEETS_FILTER_VIEWS, data: JSON.stringify(enrichedViews) });
    }
    if (meta.sparklines && Object.keys(meta.sparklines).length > 0) {
      next.push({ name: YUDAO_SHEETS_SPARKLINES, data: JSON.stringify(meta.sparklines) });
    }
    internalSnap.resources = next;
    const snapWithInlineMeta = internalSnap as unknown as Record<string, any>;
    if (snapWithInlineMeta.__templateMetadata && typeof snapWithInlineMeta.__templateMetadata === 'object') {
      snapWithInlineMeta.__templateMetadata = {
        ...snapWithInlineMeta.__templateMetadata,
        filterViews: Tools.deepClone(meta.filterViews ?? []),
        activeFilterViewBySheet: Tools.deepClone(meta.activeFilterViewBySheet ?? {}),
      };
    }
  }

  save(): IWorkbookData {
    this._syncMetadataResources();
    return this._workbook.save();
  }

  setTemplateMetadata(metadata: ISheetTemplateMetadata): void {
    this._injector.get(ISheetTemplateService).setTemplateMetadata(this.getId(), metadata);
    this._syncMetadataResources();
  }

  getTemplateMetadata(): ISheetTemplateMetadata {
    return this._injector.get(ISheetTemplateService).getTemplateMetadata(this.getId());
  }

  setSheetProtection(config: ISheetProtectionConfig | undefined): void {
    this._injector.get(ISheetTemplateService).setSheetProtection(this.getId(), config);
  }

  getSheetProtection(): ISheetProtectionConfig | undefined {
    return this._injector.get(ISheetTemplateService).getSheetProtection(this.getId());
  }

  isCellEditable(row: number, col: number, subUnitId?: string): boolean {
    const targetSheet = subUnitId
      ? this._workbook.getSheetBySheetId(subUnitId)
      : this._workbook.getActiveSheet();
    return this._injector
      .get(ISheetTemplateService)
      .isCellEditable(this.getId(), row, col, targetSheet?.getSheetId(), targetSheet?.getName());
  }

  paginateSnapshot(options: ISheetPaginationOptions): ISheetPaginationResult {
    return paginateWorkbookSnapshot(this.save(), options);
  }

  getBoundCells(): ISheetBoundCellInfo[] {
    const meta = this.getTemplateMetadata();
    const implicitExpand = this._injector.get(ISheetTemplateService).getImplicitExpand(this.getId());
    return scanWorkbookBoundCells(this.save(), meta.sampleData, { implicitExpand });
  }

  bindCellDataset(expression: string, row?: number, col?: number, subUnitId?: string): boolean {
    return this._commandService.syncExecuteCommand(BindSheetCellDatasetCommand.id, {
      unitId: this.getId(),
      subUnitId,
      row,
      col,
      expression,
    });
  }

  setCellMeta(meta: Partial<ISheetCellYudaoMeta> | null, row?: number, col?: number, subUnitId?: string): boolean {
    return this._commandService.syncExecuteCommand(SetSheetCellMetaCommand.id, {
      unitId: this.getId(),
      subUnitId,
      row,
      col,
      meta,
    });
  }

  fillDataset(data: Record<string, unknown>, subUnitId?: string): boolean {
    return this._commandService.syncExecuteCommand(FillSheetDatasetCommand.id, {
      unitId: this.getId(),
      subUnitId,
      data,
    });
  }

  generatePivotTable(
    pivotConfig: ISheetPivotConfig,
    sourceSubUnitId?: string,
    customDataFieldManager?: CustomDataFieldManager | unknown
  ): boolean {
    const existing = pivotConfig.id
      ? collectWorkbookPivotConfigs(this).find((p) => p.id === pivotConfig.id)
      : undefined;
    const managerInput =
      customDataFieldManager ?? (pivotConfig as Record<string, any>).customDataFieldManager;
    const managerCalcFields = managerInput
      ? resolveCustomDataFieldManager(managerInput).toCalculatedFields()
      : [];
    const mergedCalcMap = new Map<string, NonNullable<ISheetPivotConfig['calculatedFields']>[number]>();
    for (const cf of [
      ...(existing?.calculatedFields ?? []),
      ...(pivotConfig.calculatedFields ?? []),
      ...managerCalcFields,
    ]) {
      if (cf?.name && cf.formula !== undefined) {
        mergedCalcMap.set(cf.name.trim().toLowerCase(), cf);
      }
    }
    const effectiveConfig: ISheetPivotConfig = {
      ...pivotConfig,
      ...(mergedCalcMap.size > 0
        ? { calculatedFields: Array.from(mergedCalcMap.values()) }
        : {}),
    };
    return this._commandService.syncExecuteCommand(GenerateSheetPivotCommand.id, {
      unitId: this.getId(),
      sourceSubUnitId,
      pivotConfig: effectiveConfig,
    });
  }

  getPivotTables(subUnitId?: string): FPivotTable[] {
    return collectWorkbookPivotConfigs(this, subUnitId).map((cfg) => new FPivotTable(this, cfg));
  }

  getPivotTableById(id: string): FPivotTable | undefined {
    const cfg = collectWorkbookPivotConfigs(this).find(
      (p) => p.id === id || p.targetSheetId === id
    );
    return cfg ? new FPivotTable(this, cfg) : undefined;
  }

  getPivotCharts(subUnitId?: string): FSheetPivotChart[] {
    const pivotCharts = collectWorkbookChartsWithResourceFallback(this).filter((c) =>
      Boolean(c.pivotId)
    );
    const filtered = subUnitId
      ? pivotCharts.filter(
          (c) =>
            c.sheetId === subUnitId || c.sourceSheetId === subUnitId || c.pivotId === subUnitId
        )
      : pivotCharts;
    return filtered.map((cfg) => new FSheetPivotChart(this, cfg));
  }

  drillDownPivotCell(pivotSheetId: string, row: number, col: number): string | null {
    let detailId: string | null = null;
    this._commandService.syncExecuteCommand(DrillDownSheetPivotCellCommand.id, {
      unitId: this.getId(),
      pivotSheetId,
      row,
      col,
      onResult: (newSheetId: string | null) => {
        detailId = newSheetId;
      },
    });
    return detailId;
  }

  newSlicer(): FSheetSlicerBuilder {
    return new FSheetSlicerBuilder(this);
  }

  addOrUpdateSlicer(slicer: ISheetSlicerConfig): boolean {
    return this._commandService.syncExecuteCommand(AddOrUpdateSheetSlicerCommand.id, {
      unitId: this.getId(),
      slicer,
    });
  }

  removeSlicer(slicerId: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveSheetSlicerCommand.id, {
      unitId: this.getId(),
      slicerId,
    });
  }

  getSlicers(subUnitId?: string): FSheetSlicer[] {
    return this._injector
      .get(ISheetTemplateService)
      .getSlicers(this.getId(), subUnitId)
      .map((cfg) => new FSheetSlicer(this, cfg));
  }

  getSlicerById(slicerId: string): FSheetSlicer | undefined {
    const cfg = this._injector.get(ISheetTemplateService).getSlicerById(this.getId(), slicerId);
    return cfg ? new FSheetSlicer(this, cfg) : undefined;
  }

  applySlicerSelection(
    slicerId: string,
    selectedValues?: string[],
    selectionMode?: 'include' | 'exclude'
  ): boolean {
    return this._commandService.syncExecuteCommand(ApplySheetSlicerSelectionCommand.id, {
      unitId: this.getId(),
      slicerId,
      selectedValues,
      selectionMode,
    });
  }

  newTimeline(): FSheetTimelineBuilder {
    return new FSheetTimelineBuilder(this);
  }

  addOrUpdateTimeline(timeline: ISheetTimelineConfig): boolean {
    return this._commandService.syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
      unitId: this.getId(),
      timeline,
    });
  }

  removeTimeline(timelineId: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveSheetTimelineCommand.id, {
      unitId: this.getId(),
      timelineId,
    });
  }

  getTimelines(subUnitId?: string): FSheetTimeline[] {
    return this._injector
      .get(ISheetTemplateService)
      .getTimelines(this.getId(), subUnitId)
      .map((cfg) => new FSheetTimeline(this, cfg));
  }

  getTimelineById(timelineId: string): FSheetTimeline | undefined {
    const cfg = this._injector.get(ISheetTemplateService).getTimelineById(this.getId(), timelineId);
    return cfg ? new FSheetTimeline(this, cfg) : undefined;
  }

  applyTimelineFilter(timelineId: string, startDate?: string, endDate?: string): boolean {
    return this._commandService.syncExecuteCommand(ApplySheetTimelineFilterCommand.id, {
      unitId: this.getId(),
      timelineId,
      startDate,
      endDate,
    });
  }

  groupRows(startRow: number, endRow: number, sheetId?: string): string {
    const outlineId = `outline_${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(GroupSheetOutlineCommand.id, {
      unitId: this.getId(),
      sheetId,
      outlineId,
      dimension: 'row',
      startIndex: startRow,
      endIndex: endRow,
    });
    return outlineId;
  }

  groupColumns(startCol: number, endCol: number, sheetId?: string): string {
    const outlineId = `outline_${generateRandomId(6)}`;
    this._commandService.syncExecuteCommand(GroupSheetOutlineCommand.id, {
      unitId: this.getId(),
      sheetId,
      outlineId,
      dimension: 'column',
      startIndex: startCol,
      endIndex: endCol,
    });
    return outlineId;
  }

  ungroupOutline(outlineId: string): boolean {
    return this._commandService.syncExecuteCommand(UngroupSheetOutlineCommand.id, {
      unitId: this.getId(),
      outlineId,
    });
  }

  toggleOutlineGroup(outlineId: string, collapsed?: boolean): boolean {
    return this._commandService.syncExecuteCommand(ToggleSheetOutlineCommand.id, {
      unitId: this.getId(),
      outlineId,
      collapsed,
    });
  }

  expandOutlineToLevel(
    dimension: 'row' | 'column',
    maxVisibleLevel: number,
    sheetId?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(ExpandSheetOutlineToLevelCommand.id, {
      unitId: this.getId(),
      sheetId,
      dimension,
      maxVisibleLevel,
    });
  }

  getOutlines(sheetId?: string): ISheetOutlineGroup[] {
    return this._injector.get(ISheetTemplateService).getOutlines(this.getId(), sheetId);
  }

  addOrUpdateShape(shape: ISheetFloatingShape): boolean {
    return this._commandService.syncExecuteCommand(AddOrUpdateSheetShapeCommand.id, {
      unitId: this.getId(),
      shape,
    });
  }

  insertShape(shapeConfig: ISheetShapeInsertInput): FSheetShape {
    const id = shapeConfig.id?.trim() || `shape_${generateRandomId(6)}`;
    const sheetId =
      shapeConfig.sheetId ||
      this._workbook.getActiveSheet()?.getSheetId() ||
      this._workbook.getSheets()[0]?.getSheetId() ||
      '';
    const normalized: ISheetFloatingShape = {
      ...Tools.deepClone(shapeConfig),
      id,
      sheetId,
      shapeType: (shapeConfig.shapeType ?? 'rect') as ISheetFloatingShape['shapeType'],
      left: shapeConfig.left ?? 120,
      top: shapeConfig.top ?? 60,
      width: shapeConfig.width ?? 160,
      height: shapeConfig.height ?? 64,
    };
    this._commandService.syncExecuteCommand(AddOrUpdateSheetShapeCommand.id, {
      unitId: this.getId(),
      shape: normalized,
    });
    const saved =
      collectWorkbookShapesWithResourceFallback(this).find((s) => s.id === id) ?? normalized;
    return new FSheetShape(this, saved);
  }

  removeShape(shapeId: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveSheetShapeCommand.id, {
      unitId: this.getId(),
      shapeId,
    });
  }

  getShapes(subUnitId?: string): FSheetShape[] {
    return collectWorkbookShapesWithResourceFallback(this, subUnitId).map(
      (cfg) => new FSheetShape(this, cfg)
    );
  }

  getShapeById(id: string): FSheetShape | undefined {
    const cfg = collectWorkbookShapesWithResourceFallback(this).find((s) => s.id === id);
    return cfg ? new FSheetShape(this, cfg) : undefined;
  }

  getSparklineGroups(subUnitId?: string): FSparklineGroup[] {
    return collectWorkbookSparklineGroups(this, subUnitId);
  }

  deduplicateRows(
    rangeA1: string,
    keyColOffsets?: number[],
    hasHeader?: boolean,
    sheetId?: string
  ): number {
    let removed = 0;
    this._commandService.syncExecuteCommand(DeduplicateSheetRowsCommand.id, {
      unitId: this.getId(),
      sheetId,
      rangeA1,
      keyColOffsets,
      hasHeader,
      onResult: (n: number) => {
        removed = n;
      },
    });
    return removed;
  }

  splitTextToColumns(rangeA1: string, delimiter: string, sheetId?: string): number {
    let splitCount = 0;
    this._commandService.syncExecuteCommand(SplitSheetTextToColumnsCommand.id, {
      unitId: this.getId(),
      sheetId,
      rangeA1,
      delimiter,
      onResult: (n: number) => {
        splitCount = n;
      },
    });
    return splitCount;
  }

  trimRangeWhitespace(rangeA1: string, sheetId?: string): number {
    let trimmed = 0;
    this._commandService.syncExecuteCommand(TrimSheetRangeWhitespaceCommand.id, {
      unitId: this.getId(),
      sheetId,
      rangeA1,
      onResult: (n: number) => {
        trimmed = n;
      },
    });
    return trimmed;
  }

  compareWith(
    other: Partial<IWorkbookData> | FEnterpriseWorkbook | { save(): IWorkbookData }
  ): ISheetWorkbookDiffResult {
    const otherSnap =
      other && typeof (other as { save?: () => IWorkbookData }).save === 'function'
        ? (other as { save(): IWorkbookData }).save()
        : (other as Partial<IWorkbookData>);
    return compareWorkbooks(this.save(), otherSnap);
  }

  bindToHtml(root: HTMLElement): IHtmlWorkbookBindingHandle {
    return bindWorkbookToHtml(this, root);
  }

  openPrintDialog(configPatch?: Partial<ISheetPrintConfig>): boolean {
    return this._injector.get(ISheetTemplateService).openPrintDialog(this.getId(), configPatch);
  }

  closePrintDialog(): void {
    this._injector.get(ISheetTemplateService).closePrintDialog(this.getId(), true);
  }

  updatePrintConfig(patch: Partial<ISheetPrintConfig>): Partial<ISheetPrintConfig> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    tplSvc.patchPrintConfig(this.getId(), patch);
    return tplSvc.getTemplateMetadata(this.getId()).printConfig ?? {};
  }

  updatePrintRenderConfig(patch: Partial<ISheetPrintRenderConfig>): ISheetPrintRenderConfig {
    return this._injector
      .get(ISheetTemplateService)
      .updatePrintRenderConfig(this.getId(), patch);
  }

  async print(
    configPatch?: Partial<ISheetPrintConfig>,
    data?: Record<string, unknown>
  ): Promise<string> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const ioSvc = this._injector.get(ISheetIoService);
    if (!tplSvc.isPrintDialogOpen(this.getId())) {
      const allowed = tplSvc.openPrintDialog(this.getId(), configPatch);
      if (!allowed) {
        return '';
      }
    } else if (configPatch && Object.keys(configPatch).length > 0) {
      tplSvc.patchPrintConfig(this.getId(), configPatch);
    }
    const effectivePrintCfg = tplSvc.getTemplateMetadata(this.getId()).printConfig;
    const effectiveData = data ?? tplSvc.getActiveDataset(this.getId());
    const html = await this.exportPrintHtml(effectiveData, effectivePrintCfg);
    tplSvc.confirmPrint(this.getId());
    ioSvc.notifyAfterPrint(this.getId());
    return html;
  }

  onBeforeSheetCompile(callback: (event: ISheetBeforeCompileEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).beforeCompile$.subscribe((evt) => {
      if (!evt.unitId || evt.unitId === this.getId()) {
        callback(evt);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onAfterSheetCompile(callback: (event: ISheetAfterCompileEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).afterCompile$.subscribe((evt) => {
      if (!evt.unitId || evt.unitId === this.getId()) {
        callback(evt);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onSheetDrillDown(callback: (event: ISheetDrillDownEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetIoService).drillDown$.subscribe((evt) => {
      if (!evt.unitId || evt.unitId === this.getId()) {
        callback(evt);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onSheetFillSubmitted(callback: (event: ISheetFillSubmittedEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetIoService).fillSubmitted$.subscribe((evt) => {
      if (!evt.unitId || evt.unitId === this.getId()) {
        callback(evt);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onBeforeSheetPrintOpen(callback: (event: ISheetBeforePrintOpenEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).beforePrintOpen$.subscribe((evt) => {
      if (!evt.unitId || evt.unitId === this.getId()) {
        callback(evt);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onSheetPrintConfirmed(callback: (event: ISheetPrintEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).printConfirmed$.subscribe((evt) => {
      if (!evt.unitId || evt.unitId === this.getId()) {
        callback(evt);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onSheetPrintCanceled(callback: (event: ISheetPrintEvent) => void): IDisposable {
    const sub = this._injector.get(ISheetTemplateService).printCanceled$.subscribe((evt) => {
      if (!evt.unitId || evt.unitId === this.getId()) {
        callback(evt);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  toggleGroupCollapse(collapsed: boolean, subUnitId?: string): boolean {
    return this._commandService.syncExecuteCommand(ToggleSheetGroupCollapseCommand.id, {
      unitId: this.getId(),
      subUnitId,
      collapsed,
    });
  }

  toggleTreeNode(rowIndex: number, sheetId?: string, collapsed?: boolean): boolean {
    return this._commandService.syncExecuteCommand(ToggleSheetTreeNodeCommand.id, {
      unitId: this.getId(),
      sheetId,
      rowIndex,
      collapsed,
    });
  }

  insertFillRow(afterRowIndex?: number, sheetId?: string): boolean {
    return this._commandService.syncExecuteCommand(InsertSheetFillRowCommand.id, {
      unitId: this.getId(),
      sheetId,
      afterRowIndex,
    });
  }

  deleteFillRow(rowIndex?: number, sheetId?: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteSheetFillRowCommand.id, {
      unitId: this.getId(),
      sheetId,
      rowIndex,
    });
  }

  getFillChangeset(): ISheetFillChangeset {
    return extractSheetFillChangeset(this.save());
  }

  async importExcelToFill(
    bytes: Uint8Array,
    options?: IImportExcelToFillOptions
  ): Promise<IImportExcelToFillResult> {
    const res = await importExcelIntoFillWorkbook(this.save(), bytes, options);
    const targetSheetId =
      options?.sheetId ??
      this._workbook.getActiveSheet()?.getSheetId() ??
      res.snapshot.sheetOrder?.[0];
    const nextSheet = targetSheetId ? res.snapshot.sheets?.[targetSheetId] : undefined;
    if (nextSheet && targetSheetId) {
      this._commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
        unitId: this.getId(),
        subUnitId: targetSheetId,
        worksheetData: nextSheet,
      });
    }
    return {
      ...res,
      snapshot: this.save(),
    };
  }

  async generateAiFormula(prompt: string): Promise<string> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const adapter = tplSvc.getAiCopilotAdapter();
    if (adapter?.generateFormula) {
      return adapter.generateFormula(prompt, {
        unitId: this.getId(),
        sheetId: this._workbook.getActiveSheet()?.getSheetId(),
        datasets: this.getTemplateMetadata().datasets,
        snapshot: this.save(),
      });
    }
    return generateSheetFormulaByPrompt(prompt);
  }

  async generateAiTemplate(
    prompt: string,
    applyToWorkbook = false
  ): Promise<Partial<IWorkbookData>> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const datasets = this.getTemplateMetadata().datasets;
    const adapter = tplSvc.getAiCopilotAdapter();
    const generated = adapter?.generateTemplate
      ? await adapter.generateTemplate(prompt, {
          unitId: this.getId(),
          sheetId: this._workbook.getActiveSheet()?.getSheetId(),
          datasets,
          snapshot: this.save(),
        })
      : generateSheetReportByPrompt(prompt, datasets);

    if (applyToWorkbook) {
      this._commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
        unitId: this.getId(),
        workbookData: generated,
      });
    }
    return generated;
  }

  newChart(): FChartBuilder {
    return new FChartBuilder(this);
  }

  getCharts(subUnitId?: string): FChart[] {
    const all = this._injector.get(ISheetTemplateService).getCharts(this.getId());
    const filtered = subUnitId ? all.filter((c) => c.sheetId === subUnitId) : all;
    return filtered.map((cfg) => new FChart(this, cfg));
  }

  getChartById(chartId: string): FChart | undefined {
    const cfg = this._injector
      .get(ISheetTemplateService)
      .getCharts(this.getId())
      .find((c) => c.id === chartId);
    return cfg ? new FChart(this, cfg) : undefined;
  }

  addOrUpdateChart(chart: ISheetFloatingChart): void {
    this._injector.get(ISheetTemplateService).addOrUpdateChart(this.getId(), chart);
  }

  removeChart(chartId: string): void {
    this._injector.get(ISheetTemplateService).removeChart(this.getId(), chartId);
  }

  getLoopBlocks(): ISheetLoopBlockConfig[] {
    return this._injector.get(ISheetTemplateService).getLoopBlocks(this.getId());
  }

  addOrUpdateLoopBlock(block: ISheetLoopBlockConfig): void {
    this._injector.get(ISheetTemplateService).addOrUpdateLoopBlock(this.getId(), block);
  }

  removeLoopBlock(blockId: string): void {
    this._injector.get(ISheetTemplateService).removeLoopBlock(this.getId(), blockId);
  }

  saveVersion(label?: string, author?: string): ISheetVersionSnapshot {
    this._commandService.syncExecuteCommand(SaveSheetVersionCommand.id, {
      unitId: this.getId(),
      label,
      author,
    });
    return this.getVersions()[0];
  }

  getVersions(): ISheetVersionSnapshot[] {
    return this._injector.get(ISheetTemplateService).listVersionSnapshots(this.getId());
  }

  restoreVersion(versionId: string): boolean {
    return this._commandService.syncExecuteCommand(RestoreSheetVersionCommand.id, {
      unitId: this.getId(),
      versionId,
    });
  }

  async loadDictOptions(dictCode: string): Promise<ISheetDictOption[]> {
    const meta = this.getTemplateMetadata();
    return this._injector.get(ISheetIoService).loadDictOptions(dictCode, meta.dicts);
  }

  validateFillForm(): ISheetFillValidationResult {
    return validateSheetFillForm(this.save());
  }

  async validateFillFormAsync(): Promise<ISheetFillValidationResult> {
    return validateSheetFillFormAsync(this.save(), this._injector.get(ISheetIoService));
  }

  getFillFormValues(): ISheetFillSubmitPayload {
    return extractSheetFillValues(this.save());
  }

  async submitFillForm(): Promise<{
    valid: boolean;
    submitted: boolean;
    blockedByHook?: boolean;
    message?: string;
    result: ISheetFillValidationResult;
  }> {
    const ioSvc = this._injector.get(ISheetIoService);
    const validation = await validateSheetFillFormAsync(this.save(), ioSvc);
    if (!validation.valid) {
      return { valid: false, submitted: false, result: validation };
    }
    const changeset = this.getFillChangeset();
    const beforeCheck = await ioSvc.checkBeforeSubmit(changeset);
    if (!beforeCheck.allow) {
      return {
        valid: true,
        submitted: false,
        blockedByHook: true,
        message: beforeCheck.message,
        result: validation,
      };
    }
    const payload = this.getFillFormValues();
    const submitted = await ioSvc.submitFillData(payload, {
      unitId: this.getId(),
      changeset,
    });
    return { valid: true, submitted, result: validation };
  }

  importWorkbookData(
    workbookData: Partial<IWorkbookData>,
    metadata?: ISheetTemplateMetadata
  ): boolean {
    return this._commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId: this.getId(),
      workbookData,
      metadata,
    });
  }

  exportReportPackage(): string {
    return exportSheetReportPackage(this.save(), this.getTemplateMetadata());
  }

  importReportPackage(json: string | Record<string, unknown>): ISheetReportPackage {
    const pkg = importSheetReportPackage(json);
    const tplSvc = this._injector.get(ISheetTemplateService);
    if (pkg.metadata.sampleData) {
      tplSvc.setActiveDataset(this.getId(), pkg.metadata.sampleData);
    }
    this._commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId: this.getId(),
      workbookData: pkg.workbook,
      metadata: pkg.metadata,
    });
    return pkg;
  }

  exportXmlReportTemplate(): string {
    return exportWorkbookToXmlReportTemplate(this._buildExportSnapshot(), this.getTemplateMetadata());
  }

  importXmlReportTemplate(xml: string, defaultName?: string): IXmlReportImportResult {
    const parsed = importXmlReportTemplateToWorkbook(
      xml,
      defaultName || this.getName() || 'Report Template'
    );
    this._commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId: this.getId(),
      workbookData: parsed.workbookData,
      metadata: parsed.metadata,
    });
    return parsed;
  }

  getIoCapabilities(): ISheetIoCapabilities {
    return this._injector.get(ISheetIoService).getIoCapabilities();
  }

  async importFileWithReport(
    file: File,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<ISheetImportOutcomeReport> {
    const outcome = await this._injector.get(ISheetIoService).importSheetWithReport(file, {
      unitId: this.getId(),
      target: options?.target,
      signal: options?.signal,
    });
    if (options?.signal?.aborted) {
      const err =
        typeof DOMException !== 'undefined'
          ? new DOMException('The operation was aborted.', 'AbortError')
          : Object.assign(new Error('The operation was aborted.'), { name: 'AbortError' });
      throw err;
    }
    const imported = outcome.workbookData as Partial<IWorkbookData> & Record<string, any>;
    const tplSvc = this._injector.get(ISheetTemplateService);
    const prevMeta = tplSvc.getTemplateMetadata(this.getId());
    const xmlMeta = (imported.__templateMetadata ?? {}) as Partial<ISheetTemplateMetadata>;
    const nextMeta: ISheetTemplateMetadata = {
      ...prevMeta,
      ...xmlMeta,
      ...(imported.definedNames ? { definedNames: imported.definedNames } : {}),
      ...(typeof imported.workbookStructureLocked === 'boolean'
        ? { workbookStructureLocked: imported.workbookStructureLocked }
        : {}),
      ...(imported.conditionalRules ? { conditionalRules: imported.conditionalRules } : {}),
      ...(imported.cellNotes ? { cellNotes: imported.cellNotes } : {}),
    };

    this._commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId: this.getId(),
      workbookData: imported,
      metadata: nextMeta,
    });
    return outcome;
  }

  async importFile(
    file: File,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<Partial<IWorkbookData>> {
    const outcome = await this.importFileWithReport(file, options);
    return outcome.workbookData;
  }

  private _buildExportSnapshot(): IWorkbookData {
    const base = this.save() as IWorkbookData & Record<string, any>;
    const meta = this.getTemplateMetadata();
    if (meta.definedNames?.length && !base.definedNames) {
      base.definedNames = meta.definedNames;
    }
    if (meta.workbookStructureLocked && base.workbookStructureLocked === undefined) {
      base.workbookStructureLocked = true;
    }
    if (meta.conditionalRules && !base.conditionalRules) {
      base.conditionalRules = meta.conditionalRules;
    }
    if (meta.cellNotes?.length && !base.cellNotes) {
      base.cellNotes = meta.cellNotes;
    }
    return base;
  }

  async exportXlsx(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<Uint8Array> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    return this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this._buildExportSnapshot(),
      format: 'xlsx',
      data,
      metadata: this.getTemplateMetadata(),
      implicitExpand: tplSvc.getImplicitExpand(this.getId()),
      target: options?.target,
      signal: options?.signal,
    });
  }

  async exportLegacyXls(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    if (!options?.target && !data) {
      return exportWorkbookToLegacyXlsBytes(this._buildExportSnapshot());
    }
    const tplSvc = this._injector.get(ISheetTemplateService);
    return this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this._buildExportSnapshot(),
      format: 'xls',
      data,
      metadata: this.getTemplateMetadata(),
      implicitExpand: tplSvc.getImplicitExpand(this.getId()),
      target: options?.target,
    });
  }

  async importLegacyXls(bytesOrFile: Uint8Array | File): Promise<IWorkbookData> {
    const bytes =
      bytesOrFile instanceof Uint8Array
        ? bytesOrFile
        : new Uint8Array(await bytesOrFile.arrayBuffer());
    const name =
      bytesOrFile instanceof Uint8Array
        ? this.getName() || 'Imported Legacy Workbook'
        : bytesOrFile.name.replace(/\.[^.]+$/, '');
    const imported = importLegacyXlsToWorkbook(bytes, name);
    this._commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId: this.getId(),
      workbookData: imported,
    });
    return imported;
  }

  exportToXlsb(): Uint8Array {
    return exportXlsbBytes(this._buildExportSnapshot());
  }

  importFromXlsb(bytes: Uint8Array, workbookName?: string): IWorkbookData {
    const imported = importXlsbBytes(
      bytes,
      workbookName || this.getName() || 'Imported XLSB Workbook'
    );
    this._commandService.syncExecuteCommand(ApplyImportedWorkbookDataCommand.id, {
      unitId: this.getId(),
      workbookData: imported,
    });
    return imported;
  }

  insertChartSheet(
    chartConfig: Partial<ISheetFloatingChart> & Pick<ISheetFloatingChart, 'chartType'>,
    sheetNameOrOptions?: string | { name?: string }
  ): string | null {
    const resolvedName =
      typeof sheetNameOrOptions === 'string' ? sheetNameOrOptions : sheetNameOrOptions?.name;
    let chartSheetId: string | null = null;
    this._commandService.syncExecuteCommand(InsertChartSheetCommand.id, {
      unitId: this.getId(),
      chart: chartConfig,
      name: resolvedName,
      onResult: (newId: string | null) => {
        chartSheetId = newId;
      },
    });
    return chartSheetId;
  }

  exportChartSvg(sheetId: string, chartId?: string): string {
    return exportWorkbookChartSvg(this.save(), this.getCharts(), sheetId, chartId);
  }

  setConditionalRules(sheetId: string, rules: ISheetConditionalRule[]): void {
    const prev = this.getTemplateMetadata();
    this.setTemplateMetadata({
      ...prev,
      conditionalRules: {
        ...(prev.conditionalRules ?? {}),
        [sheetId]: [...rules],
      },
    });
  }

  getConditionalRules(sheetId: string): ISheetConditionalRule[] {
    return this.getTemplateMetadata().conditionalRules?.[sheetId] ?? [];
  }

  evaluateConditionalFormat(
    sheetId: string,
    row: number,
    col: number
  ): IConditionalFormatEvalResult {
    const sheet = this._workbook.getSheetBySheetId(sheetId) ?? this._workbook.getActiveSheet();
    const rules = this.getConditionalRules(sheet?.getSheetId() ?? sheetId);
    return evaluateConditionalFormatChain(sheet?.getConfig() ?? {}, rules, row, col);
  }

  saveFilterView(view: ISheetFilterView): boolean {
    return this._commandService.syncExecuteCommand(SaveSheetFilterViewCommand.id, {
      unitId: this.getId(),
      view,
    });
  }

  getFilterViews(sheetId?: string): ISheetFilterView[] {
    return collectWorkbookFilterViewsWithResourceFallback(this, sheetId);
  }

  evaluateFilterViewVisibleRows(viewOrId: string | ISheetFilterView): IFilterViewEvalResult {
    const view =
      typeof viewOrId === 'string'
        ? this.getFilterViews().find((v) => v.id === viewOrId)
        : viewOrId;
    if (!view) {
      return { visibleRows: [], hiddenRows: [], sortedVisibleRows: [] };
    }
    const sheet = this._workbook.getSheetBySheetId(view.sheetId) ?? this._workbook.getActiveSheet();
    return evaluateFilterViewVisibleRows(
      sheet?.getConfig() ?? {},
      view,
      this.save().styles
    );
  }

  applyFilterView(viewId: string | null, sheetId?: string): boolean {
    return this._commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
      unitId: this.getId(),
      sheetId,
      viewId,
    });
  }

  removeFilterView(viewId: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveSheetFilterViewCommand.id, {
      unitId: this.getId(),
      viewId,
    });
  }

  sortRangeByColor(
    sheetId: string,
    range: string,
    colIndex: number,
    mode: 'bg' | 'fg',
    targetColor: string
  ): boolean {
    return this._commandService.syncExecuteCommand(SortSheetRangeByColorCommand.id, {
      unitId: this.getId(),
      sheetId,
      range,
      colIndex,
      mode,
      targetColor,
    });
  }

  filterRowsByColor(
    sheetId: string,
    range: string,
    colIndex: number,
    mode: 'bg' | 'fg',
    targetColor: string
  ): boolean {
    return this._commandService.syncExecuteCommand(FilterSheetRowsByColorCommand.id, {
      unitId: this.getId(),
      sheetId,
      range,
      colIndex,
      mode,
      targetColor,
    });
  }

  registerStructuredTable(table: ISheetStructuredTable): void {
    const prev = this.getTemplateMetadata();
    const cur = [...(prev.structuredTables ?? [])];
    const idx = cur.findIndex(
      (t) => t.id === table.id || t.name.toLowerCase() === table.name.toLowerCase()
    );
    if (idx >= 0) cur[idx] = table;
    else cur.push(table);
    this.setTemplateMetadata({ ...prev, structuredTables: cur });
  }

  getStructuredTables(sheetId?: string): ISheetStructuredTable[] {
    const all = this.getTemplateMetadata().structuredTables ?? [];
    return sheetId ? all.filter((t) => t.sheetId === sheetId) : all;
  }

  resolveStructuredTableFormula(formula: string, currentRow = 1): string {
    return resolveStructuredTableFormula(
      formula,
      this.getStructuredTables(),
      currentRow,
      this.save()
    );
  }

  setDefinedNames(definedNames: ISheetDefinedName[]): void {
    const prev = this.getTemplateMetadata();
    this.setTemplateMetadata({
      ...prev,
      definedNames: [...definedNames],
    });
  }

  getDefinedNames(): ISheetDefinedName[] {
    return this.getTemplateMetadata().definedNames ?? [];
  }

  registerNamedFunction(fn: ISheetNamedFunction): void {
    const prev = this.getTemplateMetadata();
    const nextList = registerNamedFunction(fn, [...(prev.namedFunctions ?? [])]);
    this.setTemplateMetadata({
      ...prev,
      namedFunctions: nextList,
    });
  }

  getNamedFunctions(): ISheetNamedFunction[] {
    return this.getTemplateMetadata().namedFunctions ?? [];
  }

  expandNamedFunctions(formula: string): string {
    return expandNamedFunctionsInFormula(formula, this.getNamedFunctions());
  }

  applyNamedFunctions(sheetId?: string): boolean {
    const sheet = sheetId
      ? this._workbook.getSheetBySheetId(sheetId)
      : this._workbook.getActiveSheet();
    if (!sheet) return false;
    const nextSheet = applyNamedFunctionsToSheet(sheet.getConfig(), this.getNamedFunctions());
    return this._commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
      unitId: this.getId(),
      subUnitId: sheet.getSheetId(),
      worksheetData: nextSheet,
    });
  }

  tracePrecedents(row: number, col: number, sheetId?: string): ISheetAuditingCellNode[] {
    const sid =
      sheetId ?? this._workbook.getActiveSheet()?.getSheetId() ?? this.save().sheetOrder?.[0] ?? '';
    return traceFormulaPrecedents(this.save(), sid, row, col);
  }

  traceDependents(row: number, col: number, sheetId?: string): ISheetAuditingCellNode[] {
    const sid =
      sheetId ?? this._workbook.getActiveSheet()?.getSheetId() ?? this.save().sheetOrder?.[0] ?? '';
    return traceFormulaDependents(this.save(), sid, row, col);
  }

  evaluateFormulaSteps(row: number, col: number, sheetId?: string): string[] {
    const sid =
      sheetId ?? this._workbook.getActiveSheet()?.getSheetId() ?? this.save().sheetOrder?.[0] ?? '';
    return evaluateFormulaSteps(this.save(), sid, row, col, {
      namedFunctions: this.getNamedFunctions(),
      definedNames: this.getDefinedNames(),
    });
  }

  addWatchCell(sheetId: string, row: number, col: number): string {
    const prev = this.getTemplateMetadata();
    const cur = [...(prev.watchCells ?? [])];
    const existing = cur.find((w) => w.sheetId === sheetId && w.row === row && w.col === col);
    if (existing) return existing.id;
    const item: ISheetWatchItem = {
      id: `watch_${generateRandomId(6)}`,
      sheetId,
      row,
      col,
      cellRef: cellCoordsToA1(row, col),
    };
    cur.push(item);
    this.setTemplateMetadata({ ...prev, watchCells: cur });
    return item.id;
  }

  removeWatchCell(watchId: string): boolean {
    const prev = this.getTemplateMetadata();
    const cur = prev.watchCells ?? [];
    if (!cur.some((w) => w.id === watchId)) return false;
    this.setTemplateMetadata({
      ...prev,
      watchCells: cur.filter((w) => w.id !== watchId),
    });
    return true;
  }

  getWatchWindowSnapshot(): ISheetWatchSnapshotItem[] {
    return buildWatchWindowSnapshot(this.save(), this.getTemplateMetadata().watchCells ?? []);
  }

  setExternalWorkbookCache(
    bookName: string,
    sheetValuesMap: Record<string, ExternalSheetValuesInput>
  ): void {
    const prev = this.getTemplateMetadata();
    const nextCache = { ...(prev.externalWorkbookCache ?? {}) };
    setExternalWorkbookCache(bookName, sheetValuesMap, nextCache);
    setExternalWorkbookCache(bookName, sheetValuesMap);
    this.setTemplateMetadata({
      ...prev,
      externalWorkbookCache: nextCache,
    });
  }

  resolveExternalLinks(): boolean {
    const cache = this.getTemplateMetadata().externalWorkbookCache;
    const resolvedWb = resolveExternalWorkbookLinks(this.save(), cache);
    for (const sid of resolvedWb.sheetOrder ?? Object.keys(resolvedWb.sheets ?? {})) {
      const sh = resolvedWb.sheets?.[sid];
      if (sh) {
        this._commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
          unitId: this.getId(),
          subUnitId: sid,
          worksheetData: sh,
        });
      }
    }
    return true;
  }

  goalSeek(options: ISheetGoalSeekOptions): ISheetGoalSeekResult {
    let out: ISheetGoalSeekResult = {
      converged: false,
      solution: Number.NaN,
      achievedValue: Number.NaN,
      error: Number.POSITIVE_INFINITY,
      iterations: 0,
    };
    this._commandService.syncExecuteCommand(GoalSeekSheetCommand.id, {
      unitId: this.getId(),
      ...options,
      onResult: (res: ISheetGoalSeekResult) => {
        out = res;
      },
    });
    return out;
  }

  computeWhatIfDataTable(options: IWhatIfDataTableOptions): IWhatIfDataTableResult {
    return computeWhatIfDataTable(this.save(), options);
  }

  saveScenario(scenario: ISheetWhatIfScenario): ISheetWhatIfScenario {
    const prev = this.getTemplateMetadata();
    const cur = [...(prev.scenarios ?? [])];
    const idx = cur.findIndex((s) => s.id === scenario.id);
    if (idx >= 0) cur[idx] = scenario;
    else cur.push(scenario);
    this.setTemplateMetadata({ ...prev, scenarios: cur });
    return scenario;
  }

  applyScenario(scenarioId: string): boolean {
    return this._commandService.syncExecuteCommand(ApplySheetScenarioCommand.id, {
      unitId: this.getId(),
      scenarioId,
    });
  }

  getScenarios(sheetId?: string): ISheetWhatIfScenario[] {
    const all = this.getTemplateMetadata().scenarios ?? [];
    return sheetId ? all.filter((s) => s.sheetId === sheetId) : all;
  }

  setWorkbookStructureLocked(locked: boolean): boolean {
    return this._commandService.syncExecuteCommand(SetWorkbookStructureLockCommand.id, {
      unitId: this.getId(),
      locked,
    });
  }

  isWorkbookStructureLocked(): boolean {
    return Boolean(this.getTemplateMetadata().workbookStructureLocked);
  }

  setCellNote(sheetId: string, row: number, col: number, noteText: string | null): boolean {
    return this._commandService.syncExecuteCommand(SetSheetCellNoteCommand.id, {
      unitId: this.getId(),
      sheetId,
      row,
      col,
      noteText,
    });
  }

  getCellNote(sheetId: string, row: number, col: number): string | undefined {
    const hit = (this.getTemplateMetadata().cellNotes ?? []).find(
      (n) => n.sheetId === sheetId && n.row === row && n.col === col
    );
    if (hit) return hit.text;
    const rawNote = (
      this._workbook.getSheetBySheetId(sheetId)?.getCellRaw(row, col)?.custom as
        | Record<string, any>
        | undefined
    )?.yudaoNote;
    return typeof rawNote === 'string' ? rawNote : undefined;
  }

  getCellNotes(sheetId?: string): ISheetCellNote[] {
    const all = this.getTemplateMetadata().cellNotes ?? [];
    return sheetId ? all.filter((n) => n.sheetId === sheetId) : all;
  }

  async exportCsv(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<string> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const bytes = await this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'csv',
      data,
      metadata: this.getTemplateMetadata(),
      implicitExpand: tplSvc.getImplicitExpand(this.getId()),
      target: options?.target,
    });
    return new TextDecoder().decode(bytes);
  }

  async exportPrintHtml(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<string> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const bytes = await this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'html',
      data,
      printConfig,
      metadata: this.getTemplateMetadata(),
      implicitExpand: tplSvc.getImplicitExpand(this.getId()),
      target: options?.target,
    });
    return new TextDecoder().decode(bytes);
  }

  async exportPdf(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    return this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'pdf',
      data,
      printConfig,
      metadata: this.getTemplateMetadata(),
      implicitExpand: tplSvc.getImplicitExpand(this.getId()),
      target: options?.target,
    });
  }

  async exportSheetDocx(
    data?: Record<string, unknown>,
    sheetId?: string,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    return this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'docx',
      sheetId,
      data,
      metadata: this.getTemplateMetadata(),
      implicitExpand: tplSvc.getImplicitExpand(this.getId()),
      target: options?.target,
    });
  }

  async exportDocx(
    data?: Record<string, unknown>,
    sheetId?: string,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    return this.exportSheetDocx(data, sheetId, options);
  }

  setQueryParamFields(fields: ISheetQueryParamField[]): boolean {
    return this._commandService.syncExecuteCommand(SetSheetQueryParamFieldsCommand.id, {
      unitId: this.getId(),
      fields,
    });
  }

  getQueryParamFields(): ISheetQueryParamField[] {
    return this._injector.get(ISheetTemplateService).getQueryParamFields(this.getId());
  }

  applyQueryParamsAndFill(
    datasets: Record<string, unknown>,
    queryValues?: Record<string, unknown>,
    subUnitId?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(ApplySheetQueryParamsAndFillCommand.id, {
      unitId: this.getId(),
      subUnitId,
      datasets,
      queryValues,
    });
  }

  setDrillLinks(links: ISheetDrillLink[]): void {
    this._injector.get(ISheetTemplateService).setDrillLinks(this.getId(), links);
  }

  getDrillLinks(): ISheetDrillLink[] {
    return this._injector.get(ISheetTemplateService).getDrillLinks(this.getId());
  }

  resolveDrillLink(
    linkOrId: string | ISheetDrillLink,
    rowContext: Record<string, unknown> = {},
    cellValue?: unknown
  ): ISheetResolvedDrillLink | undefined {
    const link =
      typeof linkOrId === 'string'
        ? this.getDrillLinks().find((l) => l.id === linkOrId)
        : linkOrId;
    if (!link) return undefined;
    return resolveSheetDrillLink(link, rowContext, cellValue);
  }

  generateMockDataset(rowCount = 5): Record<string, unknown> {
    return generateMockDatasetForTemplate(this.save(), rowCount);
  }

  setConditionProperties(rules: ISheetConditionPropertyRule[]): boolean {
    return this._commandService.syncExecuteCommand(SetSheetConditionPropertiesCommand.id, {
      unitId: this.getId(),
      rules,
    });
  }

  getConditionProperties(): ISheetConditionPropertyRule[] {
    return this._injector.get(ISheetTemplateService).getConditionProperties(this.getId());
  }

  applyConditionProperties(rules?: ISheetConditionPropertyRule[], sheetId?: string): boolean {
    return this._commandService.syncExecuteCommand(ApplySheetConditionPropertiesCommand.id, {
      unitId: this.getId(),
      sheetId,
      rules,
    });
  }

  setCustomGroupBuckets(bucketsByKey: Record<string, ISheetCustomGroupBucket[]>): void {
    this._injector.get(ISheetTemplateService).setCustomGroupBuckets(this.getId(), bucketsByKey);
  }

  getCustomGroupBuckets(): Record<string, ISheetCustomGroupBucket[]> {
    return this._injector.get(ISheetTemplateService).getCustomGroupBuckets(this.getId());
  }

  async saveToHost(): Promise<boolean> {
    return this._injector.get(ISheetIoService).saveToHost({
      unitId: this.getId(),
      snapshot: this.save(),
    });
  }
}

export { FEnterpriseWorkbook as FWorkbookSheetsExtMixin };
