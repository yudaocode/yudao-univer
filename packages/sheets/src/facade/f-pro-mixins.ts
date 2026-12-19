import {
  generateRandomId,
  type ICommandService,
  type Injector,
  type IRange,
  IUniverInstanceService,
  type IWorkbookData,
  SheetTypes,
  Tools,
  UniverInstanceType,
  type Workbook,
} from '@univerjs/core';
import { FFormula } from '@univerjs/engine-formula/facade';
import { FRange, FWorkbook, FWorksheet } from '@univerjs/sheets/facade';
import {
  a1ToCellCoords,
  AddOrUpdateSheetShapeCommand,
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplySheetFilterViewCommand,
  buildProFormulaReference,
  BUILT_IN_SLICER_STYLE_NAMES,
  BUILT_IN_TIMELINE_STYLE_NAMES,
  cellCoordsToA1,
  ChartTypeString,
  colIndexToLetter,
  DimensionOutlineAxis,
  GroupSheetOutlineCommand,
  type IBuildFormulaReferenceOptions,
  type IConditionalFormatEvalResult,
  type IDimensionOutline,
  type IFilterViewEvalResult,
  type IImportExcelToFillOptions,
  type IImportExcelToFillResult,
  InsertChartSheetCommand,
  type IRangeScreenshotOptions,
  type IRemoveHostExternalReferenceParams,
  type ISheetAuditingCellNode,
  type ISheetBoundCellInfo,
  type ISheetCellNote,
  type ISheetCellYudaoMeta,
  type ISheetConditionalRule,
  type ISheetConditionPropertyRule,
  type ISheetCustomGroupBucket,
  type ISheetDrillLink,
  type ISheetFillChangeset,
  type ISheetFillSubmitPayload,
  type ISheetFillValidationResult,
  type ISheetFilterView,
  type ISheetFloatingChart,
  type ISheetGoalSeekOptions,
  type ISheetGoalSeekResult,
  type ISheetImportOutcomeReport,
  type ISheetIoCapabilities,
  ISheetIoService,
  type ISheetLoopBlockConfig,
  type ISheetNamedFunction,
  type ISheetPaginationOptions,
  type ISheetPaginationResult,
  type ISheetPivotConfig,
  type ISheetPrintConfig,
  type ISheetPrintRenderConfig,
  type ISheetProtectionConfig,
  type ISheetQueryParamField,
  type ISheetReportPackage,
  type ISheetResolvedDrillLink,
  type ISheetSparklineConfig,
  type ISheetStructuredTable,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  type ISheetsOutlineErrorService as _ISheetsOutlineErrorServiceType,
  ISheetsOutlineErrorService,
  type ISheetVersionSnapshot,
  type ISheetWatchSnapshotItem,
  type ISheetWhatIfScenario,
  type ISheetWorkbookDiffResult,
  type IUpsertHostExternalReferenceParams,
  type IWhatIfDataTableOptions,
  type IWhatIfDataTableResult,
  type IXmlReportImportResult,
  moveFormulaRefOffset,
  parseA1Range,
  PositionTypeEnum,
  removeHostExternalReference,
  RemoveSheetFilterViewCommand,
  renderRangeScreenshotDataUrl,
  SaveSheetFilterViewCommand,
  type SheetFloatingChartType,
  type SheetIoTarget,
  SparklineTypeEnum,
  ToggleSheetOutlineCommand,
  UngroupSheetOutlineCommand,
  UpdateSheetChartCommand,
  upsertHostExternalReference,
  validateDimensionOutlineAdd,
  validateDimensionOutlineClear,
} from '@yudaocode/univer-sheets';
import {
  createTypedChartBuilder,
  type FChartBuilderBase,
  type ISheetChartInfo,
} from './f-chart-builders';
import { fireSheetsProEvent } from './f-enum-event';
import {
  collectWorkbookFilterViewsWithResourceFallback,
  FSheetFilterView,
  type ICreateSheetFilterViewOptions,
  normalizeFilterViewRangeA1,
  resolveSheetActiveFilterViewId,
} from './f-filter-view-pro';
import { FEnterpriseWorkbook } from './f-sheet-ext';
import {
  collectSheetSparklineGroupDescriptors,
  collectWorkbookChartsWithResourceFallback,
  collectWorkbookPivotConfigs,
  collectWorkbookShapesWithResourceFallback,
  type FConnectorShape,
  FPivotTable,
  FSheetPivotChart,
  FSheetPivotChartBuilder,
  type FSheetShape,
  FSparkline,
  FSparklineGroup,
  instantiateProSheetShape,
  type ISheetPivotChartInfo,
  type ISheetShapeInsertInput,
  normalizeShapeCreateInput,
} from './f-pivot-sparkline-shape';
import {
  FSheetChart,
  FSheetSlicer,
  FSheetSlicerBuilder,
  FSheetTimeline,
  FSheetTimelineBuilder,
  type IFSheetFacadeHost,
  type ISheetSlicerInfo,
  type ISheetTimelineInfo,
} from './f-slicer-timeline-chart';

export interface IInsertChartSheetOptions {
  name?: string;
  index?: number;
}

export interface IPivotSourceRangeInput {
  unitId?: string;
  subUnitId: string;
  sheetName?: string;
  range: IRange;
}

export interface IPivotAnchorCellInfo {
  unitId?: string;
  subUnitId?: string;
  sheetName?: string;
  row: number;
  col: number;
}

export function createFacadeHostFromWorkbook(
  workbook: Workbook,
  injector: Injector,
  commandService: ICommandService
): IFSheetFacadeHost {
  return {
    getId: () => workbook.getUnitId(),
    getWorkbook: () => workbook,
    getInjector: () => injector,
    getCommandService: () => commandService,
  };
}

function formatIRangeA1(range: IRange): string {
  const s = cellCoordsToA1(range.startRow, range.startColumn);
  const e = cellCoordsToA1(range.endRow, range.endColumn);
  return s === e ? s : `${s}:${e}`;
}

function isControlNameUnique(
  host: IFSheetFacadeHost,
  candidateName: string | undefined,
  excludeId?: string
): boolean {
  if (!candidateName) return true;
  const trimmed = candidateName.trim().toLowerCase();
  if (!trimmed) return false;
  const tplSvc = host.getInjector().get(ISheetTemplateService);
  const unitId = host.getId();
  for (const s of tplSvc.getSlicers(unitId)) {
    if (s.id === excludeId) continue;
    if ((s.name ?? s.title ?? '').trim().toLowerCase() === trimmed) return false;
  }
  for (const t of tplSvc.getTimelines(unitId)) {
    if (t.id === excludeId) continue;
    if ((t.name ?? t.title ?? '').trim().toLowerCase() === trimmed) return false;
  }
  return true;
}

// ============================================================================
// 1. FWorkbook Pro Mixin (16 methods)
// ============================================================================

export interface IFWorkbookProMixin {
  insertChartSheet(
    info: ISheetChartInfo | (Partial<ISheetFloatingChart> & { chartType?: SheetFloatingChartType }),
    options?: IInsertChartSheetOptions | string
  ): Promise<FWorksheet>;
  addPivotTable(
    sourceInfo: IPivotSourceRangeInput,
    positionType: PositionTypeEnum | string | number,
    anchorCellInfo: IPivotAnchorCellInfo
  ): Promise<FPivotTable | undefined>;
  getPivotTableByCell(
    unitId: string,
    subUnitId: string,
    row: number,
    col: number
  ): FPivotTable | undefined;
  getPivotTableById(pivotTableId: string): FPivotTable | undefined;
  getPivotChartById(pivotChartId: string): FSheetPivotChart | null;
  getSlicerById(viewId: string): FSheetSlicer | null;
  getSlicerStyleNames(): string[];
  getTimelineById(viewId: string): FSheetTimeline | null;
  getTimelineStyleNames(): string[];
  openPrintDialog(config?: Partial<ISheetPrintConfig>): Promise<boolean>;
  closePrintDialog(): void;
  print(): void;
  saveScreenshotToClipboard(): Promise<boolean>;
  updatePrintConfig(config: Partial<ISheetPrintConfig>): FWorkbook;
  updatePrintRenderConfig(config: Partial<ISheetPrintRenderConfig>): FWorkbook;
  getPreprocessRanges(responseDataMode?: string): Record<string, Array<Record<string, any>>>;

  // Enterprise Workbook bridge & non-conflicting convenience methods
  asEnterpriseWorkbook(): FEnterpriseWorkbook;
  setTemplateMetadata(metadata: ISheetTemplateMetadata): void;
  getTemplateMetadata(): ISheetTemplateMetadata;
  setSheetProtection(config: ISheetProtectionConfig | undefined): void;
  getSheetProtection(): ISheetProtectionConfig | undefined;
  isCellEditable(row: number, col: number, subUnitId?: string): boolean;
  paginateSnapshot(options: ISheetPaginationOptions): ISheetPaginationResult;
  getBoundCells(): ISheetBoundCellInfo[];
  bindCellDataset(expression: string, row?: number, col?: number, subUnitId?: string): boolean;
  setCellMeta(
    meta: Partial<ISheetCellYudaoMeta> | null,
    row?: number,
    col?: number,
    subUnitId?: string
  ): boolean;
  fillDataset(data: Record<string, unknown>, subUnitId?: string): boolean;
  deduplicateRows(
    rangeA1: string,
    keyColOffsets?: number[],
    hasHeader?: boolean,
    sheetId?: string
  ): number;
  splitTextToColumns(rangeA1: string, delimiter: string, sheetId?: string): number;
  trimRangeWhitespace(rangeA1: string, sheetId?: string): number;
  compareWith(
    other: Partial<IWorkbookData> | FEnterpriseWorkbook | { save(): IWorkbookData }
  ): ISheetWorkbookDiffResult;
  saveFilterView(view: ISheetFilterView): boolean;
  getFilterViews(sheetId?: string): ISheetFilterView[];
  evaluateFilterViewVisibleRows(viewOrId: string | ISheetFilterView): IFilterViewEvalResult;
  applyFilterView(viewId: string | null, sheetId?: string): boolean;
  removeFilterView(viewId: string): boolean;
  sortRangeByColor(
    sheetId: string,
    range: string,
    colIndex: number,
    mode: 'bg' | 'fg',
    targetColor: string
  ): boolean;
  filterRowsByColor(
    sheetId: string,
    range: string,
    colIndex: number,
    mode: 'bg' | 'fg',
    targetColor: string
  ): boolean;
  setConditionalRules(sheetId: string, rules: ISheetConditionalRule[]): void;
  getConditionalRules(sheetId: string): ISheetConditionalRule[];
  evaluateConditionalFormat(
    sheetId: string,
    row: number,
    col: number
  ): IConditionalFormatEvalResult;
  registerStructuredTable(table: ISheetStructuredTable): void;
  getStructuredTables(sheetId?: string): ISheetStructuredTable[];
  resolveStructuredTableFormula(formula: string, currentRow?: number): string;
  registerNamedFunction(fn: ISheetNamedFunction): void;
  getNamedFunctions(): ISheetNamedFunction[];
  expandNamedFunctions(formula: string): string;
  applyNamedFunctions(sheetId?: string): boolean;
  tracePrecedents(row: number, col: number, sheetId?: string): ISheetAuditingCellNode[];
  traceDependents(row: number, col: number, sheetId?: string): ISheetAuditingCellNode[];
  evaluateFormulaSteps(row: number, col: number, sheetId?: string): string[];
  addWatchCell(sheetId: string, row: number, col: number): string;
  removeWatchCell(watchId: string): boolean;
  getWatchWindowSnapshot(): ISheetWatchSnapshotItem[];
  goalSeek(options: ISheetGoalSeekOptions): ISheetGoalSeekResult;
  computeWhatIfDataTable(options: IWhatIfDataTableOptions): IWhatIfDataTableResult;
  saveScenario(scenario: ISheetWhatIfScenario): ISheetWhatIfScenario;
  applyScenario(scenarioId: string): boolean;
  getScenarios(sheetId?: string): ISheetWhatIfScenario[];
  setWorkbookStructureLocked(locked: boolean): boolean;
  isWorkbookStructureLocked(): boolean;
  setCellNote(sheetId: string, row: number, col: number, noteText: string | null): boolean;
  getCellNote(sheetId: string, row: number, col: number): string | undefined;
  getCellNotes(sheetId?: string): ISheetCellNote[];
  exportXlsx(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<Uint8Array>;
  exportLegacyXls(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array>;
  importLegacyXls(bytesOrFile: Uint8Array | File): Promise<IWorkbookData>;
  exportToXlsb(): Uint8Array;
  importFromXlsb(bytes: Uint8Array, workbookName?: string): IWorkbookData;
  exportCsv(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<string>;
  exportPrintHtml(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<string>;
  exportPdf(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array>;
  exportDocx(
    data?: Record<string, unknown>,
    sheetId?: string,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array>;
  exportSheetDocx(
    data?: Record<string, unknown>,
    sheetId?: string,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array>;
  importFile(
    file: File,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<Partial<IWorkbookData>>;
  importFileWithReport(
    file: File,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<ISheetImportOutcomeReport>;
  importWorkbookData(
    workbookData: Partial<IWorkbookData>,
    metadata?: ISheetTemplateMetadata
  ): boolean;
  exportReportPackage(): string;
  importReportPackage(json: string | Record<string, unknown>): ISheetReportPackage;
  exportXmlReportTemplate(): string;
  importXmlReportTemplate(xml: string, defaultName?: string): IXmlReportImportResult;
  getIoCapabilities(): ISheetIoCapabilities;
  getLoopBlocks(): ISheetLoopBlockConfig[];
  addOrUpdateLoopBlock(block: ISheetLoopBlockConfig): void;
  removeLoopBlock(blockId: string): void;
  saveVersion(label?: string, author?: string): ISheetVersionSnapshot;
  getVersions(): ISheetVersionSnapshot[];
  restoreVersion(versionId: string): boolean;
  validateFillForm(): ISheetFillValidationResult;
  validateFillFormAsync(): Promise<ISheetFillValidationResult>;
  getFillFormValues(): ISheetFillSubmitPayload;
  submitFillForm(): Promise<{
    valid: boolean;
    submitted: boolean;
    blockedByHook?: boolean;
    message?: string;
    result: ISheetFillValidationResult;
  }>;
  getFillChangeset(): ISheetFillChangeset;
  insertFillRow(afterRowIndex?: number, sheetId?: string): boolean;
  deleteFillRow(rowIndex?: number, sheetId?: string): boolean;
  importExcelToFill(
    bytes: Uint8Array,
    options?: IImportExcelToFillOptions
  ): Promise<IImportExcelToFillResult>;
  toggleGroupCollapse(collapsed: boolean, subUnitId?: string): boolean;
  toggleTreeNode(rowIndex: number, sheetId?: string, collapsed?: boolean): boolean;
  setQueryParamFields(fields: ISheetQueryParamField[]): boolean;
  getQueryParamFields(): ISheetQueryParamField[];
  applyQueryParamsAndFill(
    datasets: Record<string, unknown>,
    queryValues?: Record<string, unknown>,
    subUnitId?: string
  ): boolean;
  setDrillLinks(links: ISheetDrillLink[]): void;
  getDrillLinks(): ISheetDrillLink[];
  resolveDrillLink(
    linkOrId: string | ISheetDrillLink,
    rowContext?: Record<string, unknown>,
    cellValue?: unknown
  ): ISheetResolvedDrillLink | undefined;
  generateMockDataset(rowCount?: number): Record<string, unknown>;
  setConditionProperties(rules: ISheetConditionPropertyRule[]): boolean;
  getConditionProperties(): ISheetConditionPropertyRule[];
  applyConditionProperties(rules?: ISheetConditionPropertyRule[], sheetId?: string): boolean;
  setCustomGroupBuckets(bucketsByKey: Record<string, ISheetCustomGroupBucket[]>): void;
  getCustomGroupBuckets(): Record<string, ISheetCustomGroupBucket[]>;
  saveToHost(): Promise<boolean>;
}

export class FWorkbookProMixin extends FWorkbook implements IFWorkbookProMixin {
  private _getProHost(): IFSheetFacadeHost {
    return createFacadeHostFromWorkbook(this._workbook, this._injector, this._commandService);
  }

  override async insertChartSheet(
    info: ISheetChartInfo | (Partial<ISheetFloatingChart> & { chartType?: SheetFloatingChartType }),
    options?: IInsertChartSheetOptions | string
  ): Promise<FWorksheet> {
    const resolvedName = typeof options === 'string' ? options : options?.name;
    const targetIndex = typeof options === 'object' ? options?.index : undefined;

    if (resolvedName !== undefined && !resolvedName.trim()) {
      throw new Error('Chart Sheet name must not be empty.');
    }
    if (
      targetIndex !== undefined &&
      (!Number.isInteger(targetIndex) ||
        targetIndex < 0 ||
        targetIndex > this._workbook.getSheets().length)
    ) {
      throw new Error(`Invalid Chart Sheet tab index: ${targetIndex}`);
    }

    const chartPayload: Partial<ISheetFloatingChart> & Pick<ISheetFloatingChart, 'chartType'> = {
      ...Tools.deepClone(info),
      chartType:
        info.chartType ??
        (((info as ISheetChartInfo).type as SheetFloatingChartType | undefined) || 'column'),
      isChartSheet: true,
      isPrimaryChart: true,
      sourceSheetId:
        info.sourceSheetId ||
        info.sheetId ||
        this._workbook.getActiveSheet()?.getSheetId() ||
        this._workbook.getSheets()[0]?.getSheetId(),
    };

    let createdSheetId: string | null = null;
    this._commandService.syncExecuteCommand(InsertChartSheetCommand.id, {
      unitId: this._workbook.getUnitId(),
      chart: chartPayload,
      name: resolvedName,
      onResult: (newId: string | null) => {
        createdSheetId = newId;
      },
    });

    if (!createdSheetId) {
      throw new Error('Failed to create Chart Sheet.');
    }

    if (targetIndex !== undefined) {
      const snap = (this._workbook as unknown as { _snapshot?: IWorkbookData })._snapshot;
      if (snap?.sheetOrder) {
        const order = snap.sheetOrder.filter((id) => id !== createdSheetId);
        const clamped = Math.max(0, Math.min(order.length, targetIndex));
        order.splice(clamped, 0, createdSheetId);
        snap.sheetOrder = order;
      }
    }

    const fChartSheet =
      this.getSheetBySheetId(createdSheetId) ??
      (resolvedName ? this.getSheetByName(resolvedName) : null);
    if (!fChartSheet) {
      throw new Error(`Created Chart Sheet could not be resolved: ${createdSheetId}`);
    }
    return fChartSheet;
  }

  override async addPivotTable(
    sourceInfo: IPivotSourceRangeInput,
    positionType: PositionTypeEnum | string | number,
    anchorCellInfo: IPivotAnchorCellInfo
  ): Promise<FPivotTable | undefined> {
    if (!sourceInfo?.range || !sourceInfo.subUnitId) {
      return undefined;
    }
    const sourceSheet = this._workbook.getSheetBySheetId(sourceInfo.subUnitId);
    if (!sourceSheet) return undefined;

    const isNewSheet =
      positionType === PositionTypeEnum.New ||
      positionType === 'new' ||
      positionType === 1;

    let targetSheetId = anchorCellInfo?.subUnitId || sourceInfo.subUnitId;
    let anchorRow = Math.max(0, Math.floor(anchorCellInfo?.row ?? 0));
    let anchorCol = Math.max(0, Math.floor(anchorCellInfo?.col ?? 0));

    const canceled = fireSheetsProEvent(this._injector, 'BeforePivotTableAdd', {
      unitId: this._workbook.getUnitId(),
      subUnitId: targetSheetId,
      positionType: String(positionType),
    });
    if (canceled) return undefined;

    if (isNewSheet) {
      const created = this.insertSheet(
        this._workbook.uniqueSheetName(`PivotTable_${this._workbook.getSheetSize() + 1}`)
      );
      targetSheetId = created.getSheetId();
      anchorRow = 0;
      anchorCol = 0;
    } else if (!this._workbook.getSheetBySheetId(targetSheetId)) {
      return undefined;
    }

    const pivotId = `pivot_${generateRandomId(6)}`;
    const pivotConfig: ISheetPivotConfig = {
      id: pivotId,
      name: `PivotTable_${pivotId.slice(-4)}`,
      sourceSheetId: sourceInfo.subUnitId,
      sourceRange: formatIRangeA1(sourceInfo.range),
      targetSheetId,
      anchorRow,
      anchorCol,
      anchorCell: cellCoordsToA1(anchorRow, anchorCol),
      rowFields: [],
      columnFields: [],
      valueFields: [],
      filterFields: [],
    };

    const tplSvc = this._injector.get(ISheetTemplateService);
    const unitId = this._workbook.getUnitId();
    const meta = tplSvc.getTemplateMetadata(unitId);
    tplSvc.setTemplateMetadata(unitId, {
      ...meta,
      pivots: [...(meta.pivots ?? []), pivotConfig],
    });

    const host = this._getProHost();
    const facade = new FPivotTable(host, pivotConfig, 'pro');
    facade.refresh();

    fireSheetsProEvent(this._injector, 'PivotTableAdded', {
      unitId,
      subUnitId: targetSheetId,
      pivotTableId: pivotId,
      pivotTable: facade,
    });
    return facade;
  }

  override getPivotTableByCell(
    unitId: string,
    subUnitId: string,
    row: number,
    col: number
  ): FPivotTable | undefined {
    if (unitId && unitId !== this._workbook.getUnitId()) {
      return undefined;
    }
    const targetSheet = this.getSheetBySheetId(subUnitId);
    if (!targetSheet) return undefined;
    return targetSheet.getPivotTableByCell(row, col);
  }

  override getPivotTableById(pivotTableId: string): FPivotTable | undefined {
    const host = this._getProHost();
    const hit = collectWorkbookPivotConfigs(host).find(
      (p) => p.id === pivotTableId || p.targetSheetId === pivotTableId
    );
    return hit ? new FPivotTable(host, hit, 'pro') : undefined;
  }

  override getPivotChartById(pivotChartId: string): FSheetPivotChart | null {
    const host = this._getProHost();
    const hit = collectWorkbookChartsWithResourceFallback(host).find(
      (c) => Boolean(c.pivotId) && c.id === pivotChartId
    );
    return hit ? new FSheetPivotChart(host, hit, 'pro') : null;
  }

  override getSlicerById(viewId: string): FSheetSlicer | null {
    const cfg = this._injector
      .get(ISheetTemplateService)
      .getSlicerById(this._workbook.getUnitId(), viewId);
    if (!cfg || !cfg.sheetId) return null;
    return new FSheetSlicer(this._getProHost(), cfg, 'pro');
  }

  override getSlicerStyleNames(): string[] {
    const meta = this._injector
      .get(ISheetTemplateService)
      .getTemplateMetadata(this._workbook.getUnitId()) as Record<string, any>;
    const custom: string[] = Array.isArray(meta.customSlicerStyles) ? meta.customSlicerStyles : [];
    return Array.from(new Set([...BUILT_IN_SLICER_STYLE_NAMES, ...custom]));
  }

  override getTimelineById(viewId: string): FSheetTimeline | null {
    const cfg = this._injector
      .get(ISheetTemplateService)
      .getTimelineById(this._workbook.getUnitId(), viewId);
    if (!cfg || !cfg.sheetId) return null;
    return new FSheetTimeline(this._getProHost(), cfg, 'pro');
  }

  override getTimelineStyleNames(): string[] {
    const meta = this._injector
      .get(ISheetTemplateService)
      .getTemplateMetadata(this._workbook.getUnitId()) as Record<string, any>;
    const custom: string[] = Array.isArray(meta.customTimelineStyles)
      ? meta.customTimelineStyles
      : [];
    return Array.from(new Set([...BUILT_IN_TIMELINE_STYLE_NAMES, ...custom]));
  }

  override async openPrintDialog(config?: Partial<ISheetPrintConfig>): Promise<boolean> {
    const unitId = this._workbook.getUnitId();
    const canceled = fireSheetsProEvent(this._injector, 'BeforeSheetPrintOpen', {
      unitId,
      workbook: this,
    });
    if (canceled) return false;
    const ok = this._injector.get(ISheetTemplateService).openPrintDialog(unitId, config);
    if (ok) {
      fireSheetsProEvent(this._injector, 'SheetPrintOpen', {
        unitId,
        workbook: this,
      });
    }
    return ok;
  }

  override closePrintDialog(): void {
    const unitId = this._workbook.getUnitId();
    const canceled = fireSheetsProEvent(this._injector, 'BeforeSheetPrintCanceled', {
      unitId,
      workbook: this,
    });
    if (canceled) return;
    this._injector.get(ISheetTemplateService).closePrintDialog(unitId, true);
    fireSheetsProEvent(this._injector, 'SheetPrintCanceled', {
      unitId,
      workbook: this,
    });
  }

  override updatePrintConfig(config: Partial<ISheetPrintConfig>): FWorkbook {
    this._injector.get(ISheetTemplateService).patchPrintConfig(this._workbook.getUnitId(), config);
    return this;
  }

  override updatePrintRenderConfig(config: Partial<ISheetPrintRenderConfig>): FWorkbook {
    this._injector
      .get(ISheetTemplateService)
      .updatePrintRenderConfig(this._workbook.getUnitId(), config);
    return this;
  }

  override print(): void {
    const unitId = this._workbook.getUnitId();
    const tplSvc = this._injector.get(ISheetTemplateService);
    const ioSvc = this._injector.get(ISheetIoService);
    if (!tplSvc.isPrintDialogOpen(unitId)) {
      const allowed = tplSvc.openPrintDialog(unitId);
      if (!allowed) return;
    }
    const canceled = fireSheetsProEvent(this._injector, 'BeforeSheetPrintConfirm', {
      unitId,
      workbook: this,
    });
    if (canceled) return;
    tplSvc.confirmPrint(unitId);
    ioSvc.notifyAfterPrint(unitId);
    fireSheetsProEvent(this._injector, 'SheetPrintConfirmed', {
      unitId,
      workbook: this,
    });
  }

  override async saveScreenshotToClipboard(): Promise<boolean> {
    const activeSheet = this.getActiveSheet();
    if (!activeSheet) return false;
    const range = activeSheet.getActiveRange() ?? activeSheet.getDataRange();
    const dataUrl = range.getScreenshot();
    if (!dataUrl) return false;

    const nav = typeof navigator !== 'undefined' ? navigator : undefined;
    if (!nav?.clipboard) return false;
    try {
      if (typeof nav.clipboard.writeText === 'function') {
        await nav.clipboard.writeText(dataUrl);
        return true;
      }
      return false;
    } catch {
      return false;
    }
  }

  override getPreprocessRanges(
    _responseDataMode?: string
  ): Record<string, Array<Record<string, any>>> {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const meta = tplSvc.getTemplateMetadata(this._workbook.getUnitId());
    const out: Record<string, Array<Record<string, any>>> = {};

    for (const sheet of this._workbook.getSheets()) {
      const sid = sheet.getSheetId();
      const entries: Array<Record<string, any>> = [];
      const tables = (meta.structuredTables ?? []).filter((t) => t.sheetId === sid);
      for (const tbl of tables) {
        const parsed = parseA1Range(tbl.range);
        if (parsed) {
          entries.push({
            id: tbl.id,
            name: tbl.name,
            subUnitId: sid,
            range: parsed,
          });
        }
      }
      if (entries.length === 0) {
        const cellData = sheet.getConfig().cellData ?? {};
        const rows = Object.keys(cellData)
          .map(Number)
          .filter((n) => !Number.isNaN(n))
          .sort((a, b) => a - b);
        if (rows.length > 0) {
          let minCol = Number.POSITIVE_INFINITY;
          let maxCol = 0;
          for (const r of rows) {
            for (const ck of Object.keys(cellData[r] ?? {}).map(Number)) {
              if (!Number.isNaN(ck)) {
                minCol = Math.min(minCol, ck);
                maxCol = Math.max(maxCol, ck);
              }
            }
          }
          if (Number.isFinite(minCol)) {
            entries.push({
              id: `preprocess_${sid}_0`,
              name: sheet.getName(),
              subUnitId: sid,
              range: {
                startRow: rows[0],
                endRow: rows[rows.length - 1],
                startColumn: minCol,
                endColumn: maxCol,
              },
            });
          }
        }
      }
      out[sid] = entries;
    }

    return out;
  }

  override asEnterpriseWorkbook(): FEnterpriseWorkbook {
    return new FEnterpriseWorkbook(this._workbook, this._injector, this._commandService);
  }

  override setTemplateMetadata(metadata: ISheetTemplateMetadata): void {
    this.asEnterpriseWorkbook().setTemplateMetadata(metadata);
  }

  override getTemplateMetadata(): ISheetTemplateMetadata {
    return this.asEnterpriseWorkbook().getTemplateMetadata();
  }

  override setSheetProtection(config: ISheetProtectionConfig | undefined): void {
    this.asEnterpriseWorkbook().setSheetProtection(config);
  }

  override getSheetProtection(): ISheetProtectionConfig | undefined {
    return this.asEnterpriseWorkbook().getSheetProtection();
  }

  override isCellEditable(row: number, col: number, subUnitId?: string): boolean {
    return this.asEnterpriseWorkbook().isCellEditable(row, col, subUnitId);
  }

  override paginateSnapshot(options: ISheetPaginationOptions): ISheetPaginationResult {
    return this.asEnterpriseWorkbook().paginateSnapshot(options);
  }

  override getBoundCells(): ISheetBoundCellInfo[] {
    return this.asEnterpriseWorkbook().getBoundCells();
  }

  override bindCellDataset(
    expression: string,
    row?: number,
    col?: number,
    subUnitId?: string
  ): boolean {
    return this.asEnterpriseWorkbook().bindCellDataset(expression, row, col, subUnitId);
  }

  override setCellMeta(
    meta: Partial<ISheetCellYudaoMeta> | null,
    row?: number,
    col?: number,
    subUnitId?: string
  ): boolean {
    return this.asEnterpriseWorkbook().setCellMeta(meta, row, col, subUnitId);
  }

  override fillDataset(data: Record<string, unknown>, subUnitId?: string): boolean {
    return this.asEnterpriseWorkbook().fillDataset(data, subUnitId);
  }

  override deduplicateRows(
    rangeA1: string,
    keyColOffsets?: number[],
    hasHeader?: boolean,
    sheetId?: string
  ): number {
    return this.asEnterpriseWorkbook().deduplicateRows(rangeA1, keyColOffsets, hasHeader, sheetId);
  }

  override splitTextToColumns(rangeA1: string, delimiter: string, sheetId?: string): number {
    return this.asEnterpriseWorkbook().splitTextToColumns(rangeA1, delimiter, sheetId);
  }

  override trimRangeWhitespace(rangeA1: string, sheetId?: string): number {
    return this.asEnterpriseWorkbook().trimRangeWhitespace(rangeA1, sheetId);
  }

  override compareWith(
    other: Partial<IWorkbookData> | FEnterpriseWorkbook | { save(): IWorkbookData }
  ): ISheetWorkbookDiffResult {
    return this.asEnterpriseWorkbook().compareWith(other);
  }

  override saveFilterView(view: ISheetFilterView): boolean {
    return this.asEnterpriseWorkbook().saveFilterView(view);
  }

  override getFilterViews(sheetId?: string): ISheetFilterView[] {
    return this.asEnterpriseWorkbook().getFilterViews(sheetId);
  }

  override evaluateFilterViewVisibleRows(
    viewOrId: string | ISheetFilterView
  ): IFilterViewEvalResult {
    return this.asEnterpriseWorkbook().evaluateFilterViewVisibleRows(viewOrId);
  }

  override applyFilterView(viewId: string | null, sheetId?: string): boolean {
    return this.asEnterpriseWorkbook().applyFilterView(viewId, sheetId);
  }

  override removeFilterView(viewId: string): boolean {
    return this.asEnterpriseWorkbook().removeFilterView(viewId);
  }

  override sortRangeByColor(
    sheetId: string,
    range: string,
    colIndex: number,
    mode: 'bg' | 'fg',
    targetColor: string
  ): boolean {
    return this.asEnterpriseWorkbook().sortRangeByColor(sheetId, range, colIndex, mode, targetColor);
  }

  override filterRowsByColor(
    sheetId: string,
    range: string,
    colIndex: number,
    mode: 'bg' | 'fg',
    targetColor: string
  ): boolean {
    return this.asEnterpriseWorkbook().filterRowsByColor(
      sheetId,
      range,
      colIndex,
      mode,
      targetColor
    );
  }

  override setConditionalRules(sheetId: string, rules: ISheetConditionalRule[]): void {
    this.asEnterpriseWorkbook().setConditionalRules(sheetId, rules);
  }

  override getConditionalRules(sheetId: string): ISheetConditionalRule[] {
    return this.asEnterpriseWorkbook().getConditionalRules(sheetId);
  }

  override evaluateConditionalFormat(
    sheetId: string,
    row: number,
    col: number
  ): IConditionalFormatEvalResult {
    return this.asEnterpriseWorkbook().evaluateConditionalFormat(sheetId, row, col);
  }

  override registerStructuredTable(table: ISheetStructuredTable): void {
    this.asEnterpriseWorkbook().registerStructuredTable(table);
  }

  override getStructuredTables(sheetId?: string): ISheetStructuredTable[] {
    return this.asEnterpriseWorkbook().getStructuredTables(sheetId);
  }

  override resolveStructuredTableFormula(formula: string, currentRow?: number): string {
    return this.asEnterpriseWorkbook().resolveStructuredTableFormula(formula, currentRow);
  }

  override registerNamedFunction(fn: ISheetNamedFunction): void {
    this.asEnterpriseWorkbook().registerNamedFunction(fn);
  }

  override getNamedFunctions(): ISheetNamedFunction[] {
    return this.asEnterpriseWorkbook().getNamedFunctions();
  }

  override expandNamedFunctions(formula: string): string {
    return this.asEnterpriseWorkbook().expandNamedFunctions(formula);
  }

  override applyNamedFunctions(sheetId?: string): boolean {
    return this.asEnterpriseWorkbook().applyNamedFunctions(sheetId);
  }

  override tracePrecedents(row: number, col: number, sheetId?: string): ISheetAuditingCellNode[] {
    return this.asEnterpriseWorkbook().tracePrecedents(row, col, sheetId);
  }

  override traceDependents(row: number, col: number, sheetId?: string): ISheetAuditingCellNode[] {
    return this.asEnterpriseWorkbook().traceDependents(row, col, sheetId);
  }

  override evaluateFormulaSteps(row: number, col: number, sheetId?: string): string[] {
    return this.asEnterpriseWorkbook().evaluateFormulaSteps(row, col, sheetId);
  }

  override addWatchCell(sheetId: string, row: number, col: number): string {
    return this.asEnterpriseWorkbook().addWatchCell(sheetId, row, col);
  }

  override removeWatchCell(watchId: string): boolean {
    return this.asEnterpriseWorkbook().removeWatchCell(watchId);
  }

  override getWatchWindowSnapshot(): ISheetWatchSnapshotItem[] {
    return this.asEnterpriseWorkbook().getWatchWindowSnapshot();
  }

  override goalSeek(options: ISheetGoalSeekOptions): ISheetGoalSeekResult {
    return this.asEnterpriseWorkbook().goalSeek(options);
  }

  override computeWhatIfDataTable(options: IWhatIfDataTableOptions): IWhatIfDataTableResult {
    return this.asEnterpriseWorkbook().computeWhatIfDataTable(options);
  }

  override saveScenario(scenario: ISheetWhatIfScenario): ISheetWhatIfScenario {
    return this.asEnterpriseWorkbook().saveScenario(scenario);
  }

  override applyScenario(scenarioId: string): boolean {
    return this.asEnterpriseWorkbook().applyScenario(scenarioId);
  }

  override getScenarios(sheetId?: string): ISheetWhatIfScenario[] {
    return this.asEnterpriseWorkbook().getScenarios(sheetId);
  }

  override setWorkbookStructureLocked(locked: boolean): boolean {
    return this.asEnterpriseWorkbook().setWorkbookStructureLocked(locked);
  }

  override isWorkbookStructureLocked(): boolean {
    return this.asEnterpriseWorkbook().isWorkbookStructureLocked();
  }

  override setCellNote(
    sheetId: string,
    row: number,
    col: number,
    noteText: string | null
  ): boolean {
    return this.asEnterpriseWorkbook().setCellNote(sheetId, row, col, noteText);
  }

  override getCellNote(sheetId: string, row: number, col: number): string | undefined {
    return this.asEnterpriseWorkbook().getCellNote(sheetId, row, col);
  }

  override getCellNotes(sheetId?: string): ISheetCellNote[] {
    return this.asEnterpriseWorkbook().getCellNotes(sheetId);
  }

  override exportXlsx(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<Uint8Array> {
    return this.asEnterpriseWorkbook().exportXlsx(data, options);
  }

  override exportLegacyXls(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    return this.asEnterpriseWorkbook().exportLegacyXls(data, options);
  }

  override importLegacyXls(bytesOrFile: Uint8Array | File): Promise<IWorkbookData> {
    return this.asEnterpriseWorkbook().importLegacyXls(bytesOrFile);
  }

  override exportToXlsb(): Uint8Array {
    return this.asEnterpriseWorkbook().exportToXlsb();
  }

  override importFromXlsb(bytes: Uint8Array, workbookName?: string): IWorkbookData {
    return this.asEnterpriseWorkbook().importFromXlsb(bytes, workbookName);
  }

  override exportCsv(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<string> {
    return this.asEnterpriseWorkbook().exportCsv(data, options);
  }

  override exportPrintHtml(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<string> {
    return this.asEnterpriseWorkbook().exportPrintHtml(data, printConfig, options);
  }

  override exportPdf(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    return this.asEnterpriseWorkbook().exportPdf(data, printConfig, options);
  }

  override exportDocx(
    data?: Record<string, unknown>,
    sheetId?: string,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    return this.asEnterpriseWorkbook().exportDocx(data, sheetId, options);
  }

  override exportSheetDocx(
    data?: Record<string, unknown>,
    sheetId?: string,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    return this.asEnterpriseWorkbook().exportSheetDocx(data, sheetId, options);
  }

  override importFile(
    file: File,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<Partial<IWorkbookData>> {
    return this.asEnterpriseWorkbook().importFile(file, options);
  }

  override importFileWithReport(
    file: File,
    options?: { target?: SheetIoTarget; signal?: AbortSignal }
  ): Promise<ISheetImportOutcomeReport> {
    return this.asEnterpriseWorkbook().importFileWithReport(file, options);
  }

  override importWorkbookData(
    workbookData: Partial<IWorkbookData>,
    metadata?: ISheetTemplateMetadata
  ): boolean {
    return this.asEnterpriseWorkbook().importWorkbookData(workbookData, metadata);
  }

  override exportReportPackage(): string {
    return this.asEnterpriseWorkbook().exportReportPackage();
  }

  override importReportPackage(json: string | Record<string, unknown>): ISheetReportPackage {
    return this.asEnterpriseWorkbook().importReportPackage(json);
  }

  override exportXmlReportTemplate(): string {
    return this.asEnterpriseWorkbook().exportXmlReportTemplate();
  }

  override importXmlReportTemplate(xml: string, defaultName?: string): IXmlReportImportResult {
    return this.asEnterpriseWorkbook().importXmlReportTemplate(xml, defaultName);
  }

  override getIoCapabilities(): ISheetIoCapabilities {
    return this.asEnterpriseWorkbook().getIoCapabilities();
  }

  override getLoopBlocks(): ISheetLoopBlockConfig[] {
    return this.asEnterpriseWorkbook().getLoopBlocks();
  }

  override addOrUpdateLoopBlock(block: ISheetLoopBlockConfig): void {
    this.asEnterpriseWorkbook().addOrUpdateLoopBlock(block);
  }

  override removeLoopBlock(blockId: string): void {
    this.asEnterpriseWorkbook().removeLoopBlock(blockId);
  }

  override saveVersion(label?: string, author?: string): ISheetVersionSnapshot {
    return this.asEnterpriseWorkbook().saveVersion(label, author);
  }

  override getVersions(): ISheetVersionSnapshot[] {
    return this.asEnterpriseWorkbook().getVersions();
  }

  override restoreVersion(versionId: string): boolean {
    return this.asEnterpriseWorkbook().restoreVersion(versionId);
  }

  override validateFillForm(): ISheetFillValidationResult {
    return this.asEnterpriseWorkbook().validateFillForm();
  }

  override validateFillFormAsync(): Promise<ISheetFillValidationResult> {
    return this.asEnterpriseWorkbook().validateFillFormAsync();
  }

  override getFillFormValues(): ISheetFillSubmitPayload {
    return this.asEnterpriseWorkbook().getFillFormValues();
  }

  override submitFillForm(): Promise<{
    valid: boolean;
    submitted: boolean;
    blockedByHook?: boolean;
    message?: string;
    result: ISheetFillValidationResult;
  }> {
    return this.asEnterpriseWorkbook().submitFillForm();
  }

  override getFillChangeset(): ISheetFillChangeset {
    return this.asEnterpriseWorkbook().getFillChangeset();
  }

  override insertFillRow(afterRowIndex?: number, sheetId?: string): boolean {
    return this.asEnterpriseWorkbook().insertFillRow(afterRowIndex, sheetId);
  }

  override deleteFillRow(rowIndex?: number, sheetId?: string): boolean {
    return this.asEnterpriseWorkbook().deleteFillRow(rowIndex, sheetId);
  }

  override importExcelToFill(
    bytes: Uint8Array,
    options?: IImportExcelToFillOptions
  ): Promise<IImportExcelToFillResult> {
    return this.asEnterpriseWorkbook().importExcelToFill(bytes, options);
  }

  override toggleGroupCollapse(collapsed: boolean, subUnitId?: string): boolean {
    return this.asEnterpriseWorkbook().toggleGroupCollapse(collapsed, subUnitId);
  }

  override toggleTreeNode(rowIndex: number, sheetId?: string, collapsed?: boolean): boolean {
    return this.asEnterpriseWorkbook().toggleTreeNode(rowIndex, sheetId, collapsed);
  }

  override setQueryParamFields(fields: ISheetQueryParamField[]): boolean {
    return this.asEnterpriseWorkbook().setQueryParamFields(fields);
  }

  override getQueryParamFields(): ISheetQueryParamField[] {
    return this.asEnterpriseWorkbook().getQueryParamFields();
  }

  override applyQueryParamsAndFill(
    datasets: Record<string, unknown>,
    queryValues?: Record<string, unknown>,
    subUnitId?: string
  ): boolean {
    return this.asEnterpriseWorkbook().applyQueryParamsAndFill(datasets, queryValues, subUnitId);
  }

  override setDrillLinks(links: ISheetDrillLink[]): void {
    this.asEnterpriseWorkbook().setDrillLinks(links);
  }

  override getDrillLinks(): ISheetDrillLink[] {
    return this.asEnterpriseWorkbook().getDrillLinks();
  }

  override resolveDrillLink(
    linkOrId: string | ISheetDrillLink,
    rowContext?: Record<string, unknown>,
    cellValue?: unknown
  ): ISheetResolvedDrillLink | undefined {
    return this.asEnterpriseWorkbook().resolveDrillLink(linkOrId, rowContext, cellValue);
  }

  override generateMockDataset(rowCount?: number): Record<string, unknown> {
    return this.asEnterpriseWorkbook().generateMockDataset(rowCount);
  }

  override setConditionProperties(rules: ISheetConditionPropertyRule[]): boolean {
    return this.asEnterpriseWorkbook().setConditionProperties(rules);
  }

  override getConditionProperties(): ISheetConditionPropertyRule[] {
    return this.asEnterpriseWorkbook().getConditionProperties();
  }

  override applyConditionProperties(
    rules?: ISheetConditionPropertyRule[],
    sheetId?: string
  ): boolean {
    return this.asEnterpriseWorkbook().applyConditionProperties(rules, sheetId);
  }

  override setCustomGroupBuckets(bucketsByKey: Record<string, ISheetCustomGroupBucket[]>): void {
    this.asEnterpriseWorkbook().setCustomGroupBuckets(bucketsByKey);
  }

  override getCustomGroupBuckets(): Record<string, ISheetCustomGroupBucket[]> {
    return this.asEnterpriseWorkbook().getCustomGroupBuckets();
  }

  override saveToHost(): Promise<boolean> {
    return this.asEnterpriseWorkbook().saveToHost();
  }
}

FWorkbook.extend(FWorkbookProMixin);

// ============================================================================
// 2. FWorksheet Pro Mixin (34 methods)
// ============================================================================

export interface IFWorksheetProMixin {
  // Charts (6)
  newChart(type?: ChartTypeString | SheetFloatingChartType | string): FChartBuilderBase & Record<string, any>;
  insertChart(info: ISheetChartInfo | Partial<ISheetFloatingChart>): Promise<FSheetChart>;
  getChart(chartId: string): FSheetChart | null;
  getCharts(): FSheetChart[];
  getPrimaryChart(): FSheetChart | null;
  getSheetType(): SheetTypes;

  // Outlines (6)
  addRowOutline(startRow: number, numRows: number): FWorksheet;
  addColumnOutline(startColumn: number, numColumns: number): FWorksheet;
  getDimensionOutlines(axis?: DimensionOutlineAxis): IDimensionOutline[];
  setDimensionOutlineCollapsed(outlineId: string, collapsed: boolean): FWorksheet;
  removeDimensionOutline(outlineId: string): FWorksheet;
  clearDimensionOutlines(axis: DimensionOutlineAxis, start: number, end: number): FWorksheet;

  // Pivot & PivotChart (5)
  getPivotTableByCell(row: number, col: number): FPivotTable | undefined;
  newPivotChart(type?: ChartTypeString | SheetFloatingChartType | string): FSheetPivotChartBuilder;
  insertPivotChart(info: ISheetPivotChartInfo): Promise<FSheetPivotChart>;
  getPivotChart(pivotChartId: string): FSheetPivotChart | null;
  getPivotCharts(): FSheetPivotChart[];

  // Shapes (3)
  insertShape(input: ISheetShapeInsertInput): FSheetShape | FConnectorShape | null;
  getShape(shapeId: string): FSheetShape | FConnectorShape | null;
  getShapes(): Array<FSheetShape | FConnectorShape>;

  // Slicers & Timelines (8)
  newSlicer(fieldId?: string): FSheetSlicerBuilder;
  insertSlicer(info: ISheetSlicerInfo | Partial<ISheetSlicerInfo>): Promise<FSheetSlicer>;
  getSlicer(viewId: string): FSheetSlicer | null;
  getSlicers(): FSheetSlicer[];
  newTimeline(fieldId?: string): FSheetTimelineBuilder;
  insertTimeline(info: ISheetTimelineInfo | Partial<ISheetTimelineInfo>): Promise<FSheetTimeline>;
  getTimeline(viewId: string): FSheetTimeline | null;
  getTimelines(): FSheetTimeline[];

  // Sparklines (6)
  addSparkline(
    sourceRanges: IRange[],
    targetRanges: IRange[],
    type?: SparklineTypeEnum | string
  ): FSparklineGroup | undefined;
  composeSparkline(ranges: IRange[]): void;
  unComposeSparkline(ranges: IRange[]): void;
  getAllSubSparkline(): Map<string, FSparklineGroup> | undefined;
  getSparklineByCell(row: number, col: number): FSparkline | undefined;
  getSparklineGroupByCell(row: number, col: number): FSparklineGroup | undefined;

  // Independent Filter Views (6)
  createFilterView(options: ICreateSheetFilterViewOptions): FSheetFilterView;
  getFilterView(viewId: string): FSheetFilterView | null;
  getFilterViews(): FSheetFilterView[];
  getActiveFilterView(): FSheetFilterView | null;
  setActiveFilterView(viewId: string | null): boolean;
  deleteFilterView(viewId: string): boolean;
}

export class FWorksheetProMixin extends FWorksheet implements IFWorksheetProMixin {
  private _getProHost(): IFSheetFacadeHost {
    return createFacadeHostFromWorkbook(this._workbook, this._injector, this._commandService);
  }

  private _emitOutlineError(
    axis: DimensionOutlineAxis,
    reason: any,
    message: string
  ): void {
    try {
      if (this._injector.has(ISheetsOutlineErrorService)) {
        this._injector.get(ISheetsOutlineErrorService).emitError({
          unitId: this._workbook.getUnitId(),
          subUnitId: this.getSheetId(),
          axis,
          reason,
          message,
        });
      }
    } catch {
      // Ignore if error service not bound
    }
  }

  // --- Charts ---

  override newChart(
    type: ChartTypeString | SheetFloatingChartType | string = ChartTypeString.Column
  ): FChartBuilderBase & Record<string, any> {
    return createTypedChartBuilder(
      String(type || ChartTypeString.Column),
      this._getProHost(),
      this.getSheetId()
    );
  }

  override async insertChart(
    info: ISheetChartInfo | Partial<ISheetFloatingChart>
  ): Promise<FSheetChart> {
    const host = this._getProHost();
    const sheetId = this.getSheetId();
    const isChartSheet = this.getSheetType() === SheetTypes.CHART;
    const cfg: ISheetFloatingChart = {
      ...Tools.deepClone(info as ISheetFloatingChart),
      id: info.id || `chart_${generateRandomId(6)}`,
      sheetId,
      sourceSheetId: info.sourceSheetId || sheetId,
      chartType:
        info.chartType ??
        (((info as ISheetChartInfo).type as SheetFloatingChartType | undefined) || 'column'),
      title: info.title ?? '',
      categoryRange: info.categoryRange ?? '',
      valueRange: info.valueRange ?? '',
      left: info.left ?? 240,
      top: info.top ?? 24,
      width: info.width ?? 480,
      height: info.height ?? 288,
      ...(isChartSheet ? { isChartSheet: true, isPrimaryChart: false } : {}),
    };

    this._commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
      unitId: this._workbook.getUnitId(),
      chart: cfg,
    });
    const saved =
      collectWorkbookChartsWithResourceFallback(host).find((c) => c.id === cfg.id) ?? cfg;
    const facade = new FSheetChart(host, saved);
    fireSheetsProEvent(this._injector, 'ChartAdded', {
      unitId: this._workbook.getUnitId(),
      subUnitId: sheetId,
      chartId: saved.id,
      chart: facade,
    });
    return facade;
  }

  override getChart(chartId: string): FSheetChart | null {
    const host = this._getProHost();
    const sid = this.getSheetId();
    const hit = collectWorkbookChartsWithResourceFallback(host).find(
      (c) => !c.pivotId && c.sheetId === sid && c.id === chartId
    );
    return hit ? new FSheetChart(host, hit) : null;
  }

  override getCharts(): FSheetChart[] {
    const host = this._getProHost();
    const sid = this.getSheetId();
    return collectWorkbookChartsWithResourceFallback(host)
      .filter((c) => !c.pivotId && c.sheetId === sid)
      .map((c) => new FSheetChart(host, c));
  }

  override getPrimaryChart(): FSheetChart | null {
    if (this.getSheetType() !== SheetTypes.CHART) {
      return null;
    }
    const host = this._getProHost();
    const sid = this.getSheetId();
    const charts = collectWorkbookChartsWithResourceFallback(host).filter(
      (c) => !c.pivotId && c.sheetId === sid
    );
    const primary =
      charts.find((c) => c.isPrimaryChart === true) ??
      charts.find((c) => c.isChartSheet && c.isPrimaryChart !== false);
    return primary ? new FSheetChart(host, primary) : null;
  }

  override getSheetType(): SheetTypes {
    const rawType = (this._worksheet.getConfig() as { type?: SheetTypes }).type;
    if (rawType === SheetTypes.CHART) {
      return SheetTypes.CHART;
    }
    const tplSvc = this._injector.get(ISheetTemplateService);
    const hasChartSheetFlag = tplSvc
      .getCharts(this._workbook.getUnitId())
      .some((c) => c.sheetId === this.getSheetId() && c.isChartSheet);
    return hasChartSheetFlag ? SheetTypes.CHART : SheetTypes.GRID;
  }

  // --- Outlines ---

  override addRowOutline(startRow: number, numRows: number): FWorksheet {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const unitId = this._workbook.getUnitId();
    const sheetId = this.getSheetId();
    const existing = tplSvc.getOutlines(unitId, sheetId);
    const check = validateDimensionOutlineAdd({
      existing,
      sheetId,
      axis: DimensionOutlineAxis.ROW,
      start: startRow,
      count: numRows,
      maxBound: this.getMaxRows(),
    });
    if (!check.ok) {
      this._emitOutlineError(DimensionOutlineAxis.ROW, check.reason, check.message);
      return this;
    }
    this._commandService.syncExecuteCommand(GroupSheetOutlineCommand.id, {
      unitId,
      sheetId,
      outlineId: `outline_${generateRandomId(6)}`,
      dimension: 'row',
      startIndex: check.start,
      endIndex: check.end,
    });
    return this;
  }

  override addColumnOutline(startColumn: number, numColumns: number): FWorksheet {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const unitId = this._workbook.getUnitId();
    const sheetId = this.getSheetId();
    const existing = tplSvc.getOutlines(unitId, sheetId);
    const check = validateDimensionOutlineAdd({
      existing,
      sheetId,
      axis: DimensionOutlineAxis.COLUMN,
      start: startColumn,
      count: numColumns,
      maxBound: this.getMaxColumns(),
    });
    if (!check.ok) {
      this._emitOutlineError(DimensionOutlineAxis.COLUMN, check.reason, check.message);
      return this;
    }
    this._commandService.syncExecuteCommand(GroupSheetOutlineCommand.id, {
      unitId,
      sheetId,
      outlineId: `outline_${generateRandomId(6)}`,
      dimension: 'column',
      startIndex: check.start,
      endIndex: check.end,
    });
    return this;
  }

  override getDimensionOutlines(axis?: DimensionOutlineAxis): IDimensionOutline[] {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const unitId = this._workbook.getUnitId();
    const subUnitId = this.getSheetId();
    const raw = tplSvc.getOutlines(unitId, subUnitId);
    const filtered = axis ? raw.filter((o) => o.dimension === axis) : raw;
    return filtered.map((o) => ({
      id: o.id,
      unitId,
      subUnitId,
      axis:
        o.dimension === 'column' ? DimensionOutlineAxis.COLUMN : DimensionOutlineAxis.ROW,
      start: o.startIndex,
      end: o.endIndex,
      level: o.level,
      collapsed: Boolean(o.collapsed),
    }));
  }

  override setDimensionOutlineCollapsed(outlineId: string, collapsed: boolean): FWorksheet {
    const exists = this.getDimensionOutlines().some((o) => o.id === outlineId);
    if (!exists) return this;
    this._commandService.syncExecuteCommand(ToggleSheetOutlineCommand.id, {
      unitId: this._workbook.getUnitId(),
      outlineId,
      collapsed: Boolean(collapsed),
    });
    return this;
  }

  override removeDimensionOutline(outlineId: string): FWorksheet {
    const exists = this.getDimensionOutlines().some((o) => o.id === outlineId);
    if (!exists) return this;
    this._commandService.syncExecuteCommand(UngroupSheetOutlineCommand.id, {
      unitId: this._workbook.getUnitId(),
      outlineId,
    });
    return this;
  }

  override clearDimensionOutlines(
    axis: DimensionOutlineAxis,
    start: number,
    end: number
  ): FWorksheet {
    const tplSvc = this._injector.get(ISheetTemplateService);
    const unitId = this._workbook.getUnitId();
    const sheetId = this.getSheetId();
    const existing = tplSvc.getOutlines(unitId, sheetId);
    const maxBound = axis === DimensionOutlineAxis.COLUMN ? this.getMaxColumns() : this.getMaxRows();
    const check = validateDimensionOutlineClear({
      existing,
      sheetId,
      axis,
      start,
      end,
      maxBound,
    });
    if (!check.ok) {
      this._emitOutlineError(axis, check.reason, check.message);
      return this;
    }
    for (const oid of check.removeIds) {
      this._commandService.syncExecuteCommand(UngroupSheetOutlineCommand.id, {
        unitId,
        outlineId: oid,
      });
    }
    return this;
  }

  // --- Pivot & PivotChart ---

  override getPivotTableByCell(row: number, col: number): FPivotTable | undefined {
    const host = this._getProHost();
    const sid = this.getSheetId();
    const pivots = collectWorkbookPivotConfigs(host, sid).filter(
      (p) => p.targetSheetId === sid || p.id === sid
    );
    for (const cfg of pivots) {
      const facade = new FPivotTable(host, cfg, 'pro');
      const rInfo = facade.getPivotTableRangeInfo().range;
      if (
        row >= rInfo.startRow &&
        row <= rInfo.endRow &&
        col >= rInfo.startColumn &&
        col <= rInfo.endColumn
      ) {
        return facade;
      }
    }
    return undefined;
  }

  override newPivotChart(
    type: ChartTypeString | SheetFloatingChartType | string = ChartTypeString.Column
  ): FSheetPivotChartBuilder {
    return new FSheetPivotChartBuilder(
      type || ChartTypeString.Column,
      this._getProHost(),
      this.getSheetId()
    );
  }

  override async insertPivotChart(info: ISheetPivotChartInfo): Promise<FSheetPivotChart> {
    if (!info || (!info.dataRange && !info.pivotTableId && !info.pivotId)) {
      throw new Error('Invalid PivotChart source.');
    }
    const host = this._getProHost();
    const sheetId = this.getSheetId();
    const chartCfg: ISheetFloatingChart = {
      ...Tools.deepClone(info),
      id: info.id || `pivot_chart_${generateRandomId(6)}`,
      sheetId,
      sourceSheetId: info.sourceSheetId || sheetId,
      pivotId: info.pivotId || info.pivotTableId || `owned_pivot_${generateRandomId(6)}`,
    };
    this._commandService.syncExecuteCommand(UpdateSheetChartCommand.id, {
      unitId: this._workbook.getUnitId(),
      chart: chartCfg,
    });
    const saved =
      collectWorkbookChartsWithResourceFallback(host).find((c) => c.id === chartCfg.id) ??
      chartCfg;
    const facade = new FSheetPivotChart(host, saved, 'pro');
    if (facade.getDataState() === 'ready') {
      facade._syncVisualRangesFromReport();
    }
    fireSheetsProEvent(this._injector, 'PivotChartAdded', {
      unitId: this._workbook.getUnitId(),
      subUnitId: sheetId,
      pivotChartId: saved.id,
      pivotChart: facade,
    });
    return facade;
  }

  override getPivotChart(pivotChartId: string): FSheetPivotChart | null {
    const host = this._getProHost();
    const sid = this.getSheetId();
    const hit = collectWorkbookChartsWithResourceFallback(host).find(
      (c) => Boolean(c.pivotId) && c.sheetId === sid && c.id === pivotChartId
    );
    return hit ? new FSheetPivotChart(host, hit, 'pro') : null;
  }

  override getPivotCharts(): FSheetPivotChart[] {
    const host = this._getProHost();
    const sid = this.getSheetId();
    return collectWorkbookChartsWithResourceFallback(host)
      .filter((c) => Boolean(c.pivotId) && c.sheetId === sid)
      .map((c) => new FSheetPivotChart(host, c, 'pro'));
  }

  // --- Shapes ---

  override insertShape(
    input: ISheetShapeInsertInput
  ): FSheetShape | FConnectorShape | null {
    if (!input || typeof input !== 'object') return null;
    const host = this._getProHost();
    const normalized = normalizeShapeCreateInput(input, this.getSheetId());
    normalized.sheetId = this.getSheetId();
    const ok = this._commandService.syncExecuteCommand(AddOrUpdateSheetShapeCommand.id, {
      unitId: this._workbook.getUnitId(),
      shape: normalized,
    });
    if (!ok) return null;
    const saved =
      collectWorkbookShapesWithResourceFallback(host, this.getSheetId()).find(
        (s) => s.id === normalized.id
      ) ?? normalized;
    return instantiateProSheetShape(host, saved);
  }

  override getShape(shapeId: string): FSheetShape | FConnectorShape | null {
    const host = this._getProHost();
    const hit = collectWorkbookShapesWithResourceFallback(host, this.getSheetId()).find(
      (s) => s.id === shapeId
    );
    return hit ? instantiateProSheetShape(host, hit) : null;
  }

  override getShapes(): Array<FSheetShape | FConnectorShape> {
    const host = this._getProHost();
    return collectWorkbookShapesWithResourceFallback(host, this.getSheetId()).map((s) =>
      instantiateProSheetShape(host, s)
    );
  }

  // --- Slicers & Timelines ---

  override newSlicer(fieldId?: string): FSheetSlicerBuilder {
    const normalized =
      fieldId !== undefined && String(fieldId).trim() !== '' ? String(fieldId) : undefined;
    return new FSheetSlicerBuilder(this._getProHost(), normalized, this.getSheetId());
  }

  override async insertSlicer(
    info: ISheetSlicerInfo | Partial<ISheetSlicerInfo>
  ): Promise<FSheetSlicer> {
    const host = this._getProHost();
    if (!info) {
      throw new Error('Slicer info is required.');
    }
    if (info.name !== undefined && (!info.name.trim() || !isControlNameUnique(host, info.name, info.id))) {
      throw new Error(`Invalid or duplicate Slicer name: ${info.name}`);
    }
    if (info.caption !== undefined && (!info.caption.trim() || info.caption.length > 32767)) {
      throw new Error('Invalid Slicer caption.');
    }
    const styleName = info.styleName ?? info.settings?.style;
    if (styleName && !this._fWorkbook.getSlicerStyleNames().includes(styleName)) {
      throw new Error(`Unknown Slicer style: ${styleName}`);
    }

    const id = info.id || `slicer_${generateRandomId(6)}`;
    const sheetId = this.getSheetId();
    const cfg = {
      ...Tools.deepClone(info),
      id,
      sheetId,
      title: info.caption || info.title || 'Slicer',
      sourceRange: info.sourceRange || 'A1:Z100',
      columnIndex: info.columnIndex ?? 0,
      left: info.left ?? 520,
      top: info.top ?? 240,
      width: info.width ?? 220,
      height: info.height ?? 280,
      ...(styleName ? { styleName } : {}),
    };
    const ok = this._commandService.syncExecuteCommand(AddOrUpdateSheetSlicerCommand.id, {
      unitId: this._workbook.getUnitId(),
      slicer: cfg,
    });
    if (!ok) {
      throw new Error('Insert Slicer command was rejected.');
    }
    const saved =
      this._injector.get(ISheetTemplateService).getSlicerById(this._workbook.getUnitId(), id) ??
      cfg;
    const facade = new FSheetSlicer(host, saved, 'pro');
    fireSheetsProEvent(this._injector, 'SlicerAdded', {
      unitId: this._workbook.getUnitId(),
      subUnitId: sheetId,
      viewId: id,
      slicer: facade,
    });
    return facade;
  }

  override getSlicer(viewId: string): FSheetSlicer | null {
    const cfg = this._injector
      .get(ISheetTemplateService)
      .getSlicerById(this._workbook.getUnitId(), viewId);
    if (!cfg || cfg.sheetId !== this.getSheetId()) return null;
    return new FSheetSlicer(this._getProHost(), cfg, 'pro');
  }

  override getSlicers(): FSheetSlicer[] {
    const host = this._getProHost();
    return this._injector
      .get(ISheetTemplateService)
      .getSlicers(this._workbook.getUnitId(), this.getSheetId())
      .map((cfg) => new FSheetSlicer(host, cfg, 'pro'));
  }

  override newTimeline(fieldId?: string): FSheetTimelineBuilder {
    const normalized =
      fieldId !== undefined && String(fieldId).trim() !== '' ? String(fieldId) : undefined;
    if (normalized && /^col_/i.test(normalized.trim())) {
      throw new Error('Table columns cannot be used as Timeline sources.');
    }
    return new FSheetTimelineBuilder(this._getProHost(), normalized, this.getSheetId());
  }

  override async insertTimeline(
    info: ISheetTimelineInfo | Partial<ISheetTimelineInfo>
  ): Promise<FSheetTimeline> {
    const host = this._getProHost();
    if (!info || (info as Record<string, any>).tableId) {
      throw new Error('Invalid Timeline source: Table sources are not supported.');
    }
    if (info.name !== undefined && (!info.name.trim() || !isControlNameUnique(host, info.name, info.id))) {
      throw new Error(`Invalid or duplicate Timeline name: ${info.name}`);
    }
    if (info.caption !== undefined && (!info.caption.trim() || info.caption.length > 32767)) {
      throw new Error('Invalid Timeline caption.');
    }
    const styleName = info.styleName ?? info.settings?.style;
    if (styleName && !this._fWorkbook.getTimelineStyleNames().includes(styleName)) {
      throw new Error(`Unknown Timeline style: ${styleName}`);
    }

    const id = info.id || `timeline_${generateRandomId(6)}`;
    const sheetId = this.getSheetId();
    const cfg = {
      ...Tools.deepClone(info),
      id,
      sheetId,
      title: info.caption || info.title || 'Timeline',
      sourceRange: info.sourceRange || 'A1:Z100',
      dateColumnIndex: info.dateColumnIndex ?? 0,
      granularity: info.granularity ?? 'month',
      left: info.left ?? 520,
      top: info.top ?? 400,
      width: info.width ?? 420,
      height: info.height ?? 140,
      ...(styleName ? { styleName } : {}),
    };
    const ok = this._commandService.syncExecuteCommand(AddOrUpdateSheetTimelineCommand.id, {
      unitId: this._workbook.getUnitId(),
      timeline: cfg,
    });
    if (!ok) {
      throw new Error('Insert Timeline command was rejected.');
    }
    const saved =
      this._injector.get(ISheetTemplateService).getTimelineById(this._workbook.getUnitId(), id) ??
      cfg;
    const facade = new FSheetTimeline(host, saved, 'pro');
    fireSheetsProEvent(this._injector, 'TimelineAdded', {
      unitId: this._workbook.getUnitId(),
      subUnitId: sheetId,
      viewId: id,
      timeline: facade,
    });
    return facade;
  }

  override getTimeline(viewId: string): FSheetTimeline | null {
    const cfg = this._injector
      .get(ISheetTemplateService)
      .getTimelineById(this._workbook.getUnitId(), viewId);
    if (!cfg || cfg.sheetId !== this.getSheetId()) return null;
    return new FSheetTimeline(this._getProHost(), cfg, 'pro');
  }

  override getTimelines(): FSheetTimeline[] {
    const host = this._getProHost();
    return this._injector
      .get(ISheetTemplateService)
      .getTimelines(this._workbook.getUnitId(), this.getSheetId())
      .map((cfg) => new FSheetTimeline(host, cfg, 'pro'));
  }

  // --- Sparklines ---

  override addSparkline(
    sourceRanges: IRange[],
    targetRanges: IRange[],
    type: SparklineTypeEnum | string = SparklineTypeEnum.LINE_CHART
  ): FSparklineGroup | undefined {
    if (!Array.isArray(sourceRanges) || !Array.isArray(targetRanges)) return undefined;
    if (sourceRanges.length === 0 || targetRanges.length === 0) return undefined;

    const mappedType: ISheetSparklineConfig['type'] =
      type === SparklineTypeEnum.BAR_CHART || type === 'column' || type === 'bar'
        ? 'column'
        : type === SparklineTypeEnum.WIN_LOSS_CHART || type === 'winloss' || type === 'winLoss'
          ? 'winloss'
          : type === SparklineTypeEnum.PIE_CHART || type === 'pie'
            ? 'pie'
            : 'line';

    const groupId = `spgrp_${generateRandomId(6)}`;
    const sheetId = this.getSheetId();
    const unitId = this._workbook.getUnitId();
    const tplSvc = this._injector.get(ISheetTemplateService);
    const existing = [...tplSvc.getSparklines(unitId, sheetId)];
    const createdConfigs: ISheetSparklineConfig[] = [];
    const createdLocations: string[] = [];

    const pairCount = Math.max(sourceRanges.length, targetRanges.length);
    for (let i = 0; i < pairCount; i++) {
      const srcRange = sourceRanges[Math.min(i, sourceRanges.length - 1)];
      const tgtRange = targetRanges[Math.min(i, targetRanges.length - 1)];
      if (!srcRange || !tgtRange) continue;
      const srcRows = tgtRange.endRow - tgtRange.startRow + 1;
      const srcCols = tgtRange.endColumn - tgtRange.startColumn + 1;

      for (let rOff = 0; rOff < srcRows; rOff++) {
        for (let cOff = 0; cOff < srcCols; cOff++) {
          const cellRow = tgtRange.startRow + rOff;
          const cellCol = tgtRange.startColumn + cOff;
          const loc = cellCoordsToA1(cellRow, cellCol).toUpperCase();

          let dataRangeA1 = formatIRangeA1(srcRange);
          if (srcRows > 1 && srcRange.endRow - srcRange.startRow + 1 === srcRows) {
            const rowSlice = srcRange.startRow + rOff;
            dataRangeA1 = `${colIndexToLetter(srcRange.startColumn)}${rowSlice + 1}:${colIndexToLetter(srcRange.endColumn)}${rowSlice + 1}`;
          }

          const sp: ISheetSparklineConfig = {
            groupId,
            sheetId,
            location: loc,
            locationRef: loc,
            sqref: loc,
            dataRange: dataRangeA1,
            type: mappedType,
          };
          const replaceIdx = existing.findIndex(
            (e) => (e.sqref || e.locationRef || e.location || '').trim().toUpperCase() === loc
          );
          if (replaceIdx >= 0) existing.splice(replaceIdx, 1);
          createdConfigs.push(sp);
          createdLocations.push(loc);
        }
      }
    }

    if (createdConfigs.length === 0) return undefined;
    tplSvc.setSparklines(unitId, sheetId, [...existing, ...createdConfigs]);

    const host = this._getProHost();
    const group = new FSparklineGroup(host, {
      id: groupId,
      sheetId,
      memberLocations: createdLocations,
      configs: createdConfigs,
    });
    fireSheetsProEvent(this._injector, 'SheetSparklineChanged', {
      unitId,
      subUnitId: sheetId,
      groupId,
    });
    return group;
  }

  override composeSparkline(ranges: IRange[]): void {
    if (!Array.isArray(ranges) || ranges.length === 0) return;
    const tplSvc = this._injector.get(ISheetTemplateService);
    const unitId = this._workbook.getUnitId();
    const sheetId = this.getSheetId();
    const list = tplSvc.getSparklines(unitId, sheetId);
    if (list.length === 0) return;

    const inRanges = (loc: string): boolean => {
      const pt = a1ToCellCoords(loc);
      if (!pt) return false;
      return ranges.some(
        (r) =>
          pt.row >= r.startRow &&
          pt.row <= r.endRow &&
          pt.col >= r.startColumn &&
          pt.col <= r.endColumn
      );
    };

    const newGroupId = `spgrp_${generateRandomId(6)}`;
    let touched = false;
    const nextList = list.map((sp) => {
      const loc = (sp.sqref || sp.locationRef || sp.location || '').trim();
      if (inRanges(loc)) {
        touched = true;
        return { ...sp, groupId: newGroupId };
      }
      return sp;
    });
    if (touched) {
      tplSvc.setSparklines(unitId, sheetId, nextList);
      fireSheetsProEvent(this._injector, 'SheetSparklineChanged', {
        unitId,
        subUnitId: sheetId,
        groupId: newGroupId,
      });
    }
  }

  override unComposeSparkline(ranges: IRange[]): void {
    if (!Array.isArray(ranges) || ranges.length === 0) return;
    const tplSvc = this._injector.get(ISheetTemplateService);
    const unitId = this._workbook.getUnitId();
    const sheetId = this.getSheetId();
    const list = tplSvc.getSparklines(unitId, sheetId);
    if (list.length === 0) return;

    const inRanges = (loc: string): boolean => {
      const pt = a1ToCellCoords(loc);
      if (!pt) return false;
      return ranges.some(
        (r) =>
          pt.row >= r.startRow &&
          pt.row <= r.endRow &&
          pt.col >= r.startColumn &&
          pt.col <= r.endColumn
      );
    };

    let touched = false;
    const nextList = list.map((sp) => {
      const loc = (sp.sqref || sp.locationRef || sp.location || '').trim();
      if (inRanges(loc)) {
        touched = true;
        return { ...sp, groupId: `spgrp_${generateRandomId(6)}` };
      }
      return sp;
    });
    if (touched) {
      tplSvc.setSparklines(unitId, sheetId, nextList);
      fireSheetsProEvent(this._injector, 'SheetSparklineChanged', {
        unitId,
        subUnitId: sheetId,
      });
    }
  }

  override getAllSubSparkline(): Map<string, FSparklineGroup> | undefined {
    const host = this._getProHost();
    const descriptors = collectSheetSparklineGroupDescriptors(host, this.getSheetId());
    const map = new Map<string, FSparklineGroup>();
    for (const desc of descriptors) {
      map.set(desc.id, new FSparklineGroup(host, desc));
    }
    return map;
  }

  override getSparklineByCell(row: number, col: number): FSparkline | undefined {
    const targetA1 = cellCoordsToA1(row, col).toUpperCase();
    const host = this._getProHost();
    const descriptors = collectSheetSparklineGroupDescriptors(host, this.getSheetId());
    for (const desc of descriptors) {
      const sp = desc.configs.find(
        (c) => (c.sqref || c.locationRef || c.location || '').trim().toUpperCase() === targetA1
      );
      if (sp) {
        return new FSparkline(host, this.getSheetId(), targetA1, sp);
      }
    }
    return undefined;
  }

  override getSparklineGroupByCell(row: number, col: number): FSparklineGroup | undefined {
    const targetA1 = cellCoordsToA1(row, col).toUpperCase();
    const host = this._getProHost();
    const descriptors = collectSheetSparklineGroupDescriptors(host, this.getSheetId());
    const hit = descriptors.find((d) =>
      d.memberLocations.some((loc) => loc.toUpperCase() === targetA1)
    );
    return hit ? new FSparklineGroup(host, hit) : undefined;
  }

  // --- Independent Filter Views ---

  private _computeDefaultFilterViewRangeA1(): string {
    const activeSelection = this.getActiveRange();
    if (activeSelection) {
      const selRange = activeSelection.getRange();
      if (selRange.endRow > selRange.startRow || selRange.endColumn > selRange.startColumn) {
        return normalizeFilterViewRangeA1(selRange);
      }
    }
    const cellData = this._worksheet.getConfig().cellData ?? {};
    const rows = Object.keys(cellData)
      .map(Number)
      .filter((n) => Number.isFinite(n))
      .sort((a, b) => a - b);
    if (rows.length > 0) {
      let minCol = Number.POSITIVE_INFINITY;
      let maxCol = 0;
      for (const r of rows) {
        for (const cKey of Object.keys(cellData[r] ?? {})) {
          const c = Number(cKey);
          if (Number.isFinite(c)) {
            minCol = Math.min(minCol, c);
            maxCol = Math.max(maxCol, c);
          }
        }
      }
      if (Number.isFinite(minCol)) {
        return normalizeFilterViewRangeA1({
          startRow: rows[0],
          endRow: rows[rows.length - 1],
          startColumn: minCol,
          endColumn: maxCol,
        });
      }
    }
    return 'A1:D20';
  }

  override createFilterView(options: ICreateSheetFilterViewOptions): FSheetFilterView {
    const rawName = String(options?.name ?? '').trim();
    if (!rawName) {
      throw new Error('Filter view name is required.');
    }
    const host = this._getProHost();
    const sheetId = this.getSheetId();
    const viewId = options.id?.trim() || `fv_${generateRandomId(8)}`;
    const rangeA1 = options.range
      ? normalizeFilterViewRangeA1(options.range)
      : this._computeDefaultFilterViewRangeA1();

    const viewModel: ISheetFilterView = {
      id: viewId,
      name: rawName,
      sheetId,
      range: rangeA1,
      criteriaByCol: options.criteriaByCol ? Tools.deepClone(options.criteriaByCol) : {},
      ...(options.sortSpec ? { sortSpec: Tools.deepClone(options.sortSpec) } : {}),
      ...(options.createdBy ? { createdBy: options.createdBy } : {}),
      isActive: Boolean(options.activate),
    };

    this._commandService.syncExecuteCommand(SaveSheetFilterViewCommand.id, {
      unitId: this._workbook.getUnitId(),
      view: viewModel,
    });

    if (options.activate) {
      this._commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
        unitId: this._workbook.getUnitId(),
        sheetId,
        viewId,
      });
    }

    const saved =
      collectWorkbookFilterViewsWithResourceFallback(host, sheetId).find((v) => v.id === viewId) ??
      viewModel;
    return new FSheetFilterView(host, saved);
  }

  override getFilterView(viewId: string): FSheetFilterView | null {
    if (!viewId) return null;
    const host = this._getProHost();
    const hit = collectWorkbookFilterViewsWithResourceFallback(host, this.getSheetId()).find(
      (v) => v.id === viewId
    );
    return hit ? new FSheetFilterView(host, hit) : null;
  }

  override getFilterViews(): FSheetFilterView[] {
    const host = this._getProHost();
    return collectWorkbookFilterViewsWithResourceFallback(host, this.getSheetId()).map(
      (v) => new FSheetFilterView(host, v)
    );
  }

  override getActiveFilterView(): FSheetFilterView | null {
    const host = this._getProHost();
    const sheetId = this.getSheetId();
    const activeId = resolveSheetActiveFilterViewId(host, sheetId);
    if (!activeId) return null;
    return this.getFilterView(activeId);
  }

  override setActiveFilterView(viewId: string | null): boolean {
    const host = this._getProHost();
    const sheetId = this.getSheetId();
    if (viewId !== null) {
      const target = collectWorkbookFilterViewsWithResourceFallback(host, sheetId).find(
        (v) => v.id === viewId
      );
      if (!target) return false;
    } else {
      ensureFilterViewsHydratedOnService_safe(host);
    }
    return this._commandService.syncExecuteCommand(ApplySheetFilterViewCommand.id, {
      unitId: this._workbook.getUnitId(),
      sheetId,
      viewId,
    });
  }

  override deleteFilterView(viewId: string): boolean {
    if (!viewId) return false;
    const host = this._getProHost();
    const hit = collectWorkbookFilterViewsWithResourceFallback(host, this.getSheetId()).find(
      (v) => v.id === viewId
    );
    if (!hit) return false;
    return this._commandService.syncExecuteCommand(RemoveSheetFilterViewCommand.id, {
      unitId: this._workbook.getUnitId(),
      viewId,
    });
  }
}

function ensureFilterViewsHydratedOnService_safe(host: IFSheetFacadeHost): void {
  collectWorkbookFilterViewsWithResourceFallback(host);
}

FWorksheet.extend(FWorksheetProMixin);

// ============================================================================
// 3. FRange Pro Mixin (getScreenshot)
// ============================================================================

export interface IFRangeProMixin {
  getScreenshot(options?: IRangeScreenshotOptions): string | false;
}

export class FRangeProMixin extends FRange implements IFRangeProMixin {
  override getScreenshot(options?: IRangeScreenshotOptions): string | false {
    const snap = this._workbook.save();
    const sheetData = this._worksheet.getConfig();
    return renderRangeScreenshotDataUrl(
      sheetData,
      this._range,
      snap.styles as Record<string, any> | undefined,
      options
    );
  }
}

FRange.extend(FRangeProMixin);

// ============================================================================
// 4. FFormula Pro Mixin (Cross-Workbook External References)
// ============================================================================

export interface IFFormulaProMixin {
  buildReference(options: IBuildFormulaReferenceOptions): string;
  upsertExternalReference(options: IUpsertHostExternalReferenceParams): boolean;
  removeExternalReference(options: IRemoveHostExternalReferenceParams): boolean;
  moveFormulaRefOffset(
    formulaString: string,
    refOffsetX: number,
    refOffsetY: number,
    ignoreAbsolute?: boolean
  ): string;
}

export class FFormulaProMixin extends FFormula implements IFFormulaProMixin {
  private _findWorkbookSnapshot(unitId?: string): IWorkbookData | undefined {
    if (!unitId) return undefined;
    try {
      if (this._injector.has(IUniverInstanceService)) {
        const wb = this._injector
          .get(IUniverInstanceService)
          .getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET);
        return (wb as unknown as { _snapshot?: IWorkbookData } | null)?._snapshot;
      }
    } catch {
      // Ignore if unavailable
    }
    return undefined;
  }

  override buildReference(options: IBuildFormulaReferenceOptions): string {
    return buildProFormulaReference(options, this._findWorkbookSnapshot(options?.hostUnitId));
  }

  override upsertExternalReference(options: IUpsertHostExternalReferenceParams): boolean {
    return upsertHostExternalReference(options, this._findWorkbookSnapshot(options?.unitId));
  }

  override removeExternalReference(options: IRemoveHostExternalReferenceParams): boolean {
    return removeHostExternalReference(options, this._findWorkbookSnapshot(options?.unitId));
  }

  override moveFormulaRefOffset(
    formulaString: string,
    refOffsetX: number,
    refOffsetY: number,
    ignoreAbsolute = false
  ): string {
    return moveFormulaRefOffset(formulaString, refOffsetX, refOffsetY, ignoreAbsolute);
  }
}

FFormula.extend(FFormulaProMixin);

declare module '@univerjs/sheets/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FWorkbook extends IFWorkbookProMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface FWorksheet extends IFWorksheetProMixin {}
  // eslint-disable-next-line ts/naming-convention
  interface FRange extends IFRangeProMixin {}
}

declare module '@univerjs/engine-formula/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FFormula extends IFFormulaProMixin {}
}
