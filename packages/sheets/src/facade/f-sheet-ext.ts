import {
  generateRandomId,
  ICommandService,
  type IDisposable,
  Inject,
  Injector,
  type IWorkbookData,
  type Workbook,
} from '@univerjs/core';
import {
  AddOrUpdateSheetShapeCommand,
  AddOrUpdateSheetSlicerCommand,
  AddOrUpdateSheetTimelineCommand,
  ApplyImportedSheetDataCommand,
  ApplySheetSlicerSelectionCommand,
  ApplySheetTimelineFilterCommand,
  BindSheetCellDatasetCommand,
  bindWorkbookToHtml,
  compareWorkbooks,
  DeduplicateSheetRowsCommand,
  DeleteSheetFillRowCommand,
  DrillDownSheetPivotCellCommand,
  ExpandSheetOutlineToLevelCommand,
  exportSheetReportPackage,
  extractSheetFillChangeset,
  extractSheetFillValues,
  FillSheetDatasetCommand,
  GenerateSheetPivotCommand,
  generateSheetFormulaByPrompt,
  generateSheetReportByPrompt,
  GroupSheetOutlineCommand,
  type IImportExcelToFillOptions,
  type IImportExcelToFillResult,
  importExcelIntoFillWorkbook,
  importSheetReportPackage,
  InsertSheetFillRowCommand,
  type ISheetBoundCellInfo,
  type ISheetCellYudaoMeta,
  type ISheetDictOption,
  type ISheetFillChangeset,
  type ISheetFillSubmitPayload,
  type ISheetFillValidationResult,
  type ISheetFloatingChart,
  type ISheetFloatingShape,
  type ISheetImportOutcomeReport,
  type ISheetIoCapabilities,
  ISheetIoService,
  type ISheetLoopBlockConfig,
  type ISheetOutlineGroup,
  type ISheetPaginationOptions,
  type ISheetPaginationResult,
  type ISheetPivotConfig,
  type ISheetPrintConfig,
  type ISheetProtectionConfig,
  type ISheetReportPackage,
  type ISheetSlicerConfig,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  type ISheetTimelineConfig,
  type ISheetVersionSnapshot,
  type ISheetWorkbookDiffResult,
  paginateWorkbookSnapshot,
  RemoveSheetShapeCommand,
  RemoveSheetSlicerCommand,
  RemoveSheetTimelineCommand,
  RestoreSheetVersionCommand,
  SaveSheetVersionCommand,
  scanWorkbookBoundCells,
  SetSheetCellMetaCommand,
  type SheetIoTarget,
  SplitSheetTextToColumnsCommand,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetOutlineCommand,
  ToggleSheetTreeNodeCommand,
  TrimSheetRangeWhitespaceCommand,
  UngroupSheetOutlineCommand,
  validateSheetFillForm,
  validateSheetFillFormAsync,
} from '@yudao/univer-sheets';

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

  save(): IWorkbookData {
    return this._workbook.save();
  }

  setTemplateMetadata(metadata: ISheetTemplateMetadata): void {
    this._injector.get(ISheetTemplateService).setTemplateMetadata(this.getId(), metadata);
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
    return scanWorkbookBoundCells(this.save(), meta.sampleData);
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

  generatePivotTable(pivotConfig: ISheetPivotConfig, sourceSubUnitId?: string): boolean {
    return this._commandService.syncExecuteCommand(GenerateSheetPivotCommand.id, {
      unitId: this.getId(),
      sourceSubUnitId,
      pivotConfig,
    });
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

  getSlicers(sheetId?: string): ISheetSlicerConfig[] {
    return this._injector.get(ISheetTemplateService).getSlicers(this.getId(), sheetId);
  }

  applySlicerSelection(slicerId: string, selectedValues?: string[]): boolean {
    return this._commandService.syncExecuteCommand(ApplySheetSlicerSelectionCommand.id, {
      unitId: this.getId(),
      slicerId,
      selectedValues,
    });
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

  getTimelines(sheetId?: string): ISheetTimelineConfig[] {
    return this._injector.get(ISheetTemplateService).getTimelines(this.getId(), sheetId);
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

  removeShape(shapeId: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveSheetShapeCommand.id, {
      unitId: this.getId(),
      shapeId,
    });
  }

  getShapes(sheetId?: string): ISheetFloatingShape[] {
    return this._injector.get(ISheetTemplateService).getShapes(this.getId(), sheetId);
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

  compareWith(other: Partial<IWorkbookData> | FEnterpriseWorkbook): ISheetWorkbookDiffResult {
    const otherSnap =
      other && typeof (other as FEnterpriseWorkbook).save === 'function'
        ? (other as FEnterpriseWorkbook).save()
        : (other as Partial<IWorkbookData>);
    return compareWorkbooks(this.save(), otherSnap);
  }

  bindToHtml(root: HTMLElement): IDisposable {
    return bindWorkbookToHtml(this, root);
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
      const firstId = generated.sheetOrder?.[0] ?? Object.keys(generated.sheets ?? {})[0];
      const firstSheet = firstId ? generated.sheets?.[firstId] : undefined;
      if (firstSheet) {
        this._commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
          unitId: this.getId(),
          worksheetData: firstSheet,
          styles: generated.styles,
        });
      }
    }
    return generated;
  }

  getCharts(): ISheetFloatingChart[] {
    return this._injector.get(ISheetTemplateService).getCharts(this.getId());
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
    const submitted = await ioSvc.submitFillData(payload);
    return { valid: true, submitted, result: validation };
  }

  exportReportPackage(): string {
    return exportSheetReportPackage(this.save(), this.getTemplateMetadata());
  }

  importReportPackage(json: string | Record<string, unknown>): ISheetReportPackage {
    const pkg = importSheetReportPackage(json);
    const tplSvc = this._injector.get(ISheetTemplateService);
    tplSvc.setTemplateMetadata(this.getId(), pkg.metadata);
    if (pkg.metadata.sampleData) {
      tplSvc.setActiveDataset(this.getId(), pkg.metadata.sampleData);
    }

    const firstSheetId =
      pkg.workbook.sheetOrder?.[0] ?? Object.keys(pkg.workbook.sheets ?? {})[0];
    const firstSheet = firstSheetId ? pkg.workbook.sheets?.[firstSheetId] : undefined;
    const activeSubUnitId = this._workbook.getActiveSheet()?.getSheetId();
    if (firstSheet && activeSubUnitId) {
      this._commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
        unitId: this.getId(),
        subUnitId: activeSubUnitId,
        worksheetData: firstSheet,
        styles: pkg.workbook.styles,
      });
    }
    return pkg;
  }

  getIoCapabilities(): ISheetIoCapabilities {
    return this._injector.get(ISheetIoService).getIoCapabilities();
  }

  async importFileWithReport(
    file: File,
    options?: { target?: SheetIoTarget }
  ): Promise<ISheetImportOutcomeReport> {
    const outcome = await this._injector.get(ISheetIoService).importSheetWithReport(file, {
      unitId: this.getId(),
      target: options?.target,
    });
    const imported = outcome.workbookData;
    const firstSheetId = imported.sheetOrder?.[0] ?? Object.keys(imported.sheets ?? {})[0];
    const firstSheet = firstSheetId ? imported.sheets?.[firstSheetId] : undefined;
    if (firstSheet) {
      this._commandService.syncExecuteCommand(ApplyImportedSheetDataCommand.id, {
        unitId: this.getId(),
        worksheetData: firstSheet,
        styles: imported.styles,
      });
    }
    return outcome;
  }

  async importFile(
    file: File,
    options?: { target?: SheetIoTarget }
  ): Promise<Partial<IWorkbookData>> {
    const outcome = await this.importFileWithReport(file, options);
    return outcome.workbookData;
  }

  async exportXlsx(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    return this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'xlsx',
      data,
      target: options?.target,
    });
  }

  async exportCsv(
    data?: Record<string, unknown>,
    options?: { target?: SheetIoTarget }
  ): Promise<string> {
    const bytes = await this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'csv',
      data,
      target: options?.target,
    });
    return new TextDecoder().decode(bytes);
  }

  async exportPrintHtml(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<string> {
    const bytes = await this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'html',
      data,
      printConfig,
      target: options?.target,
    });
    return new TextDecoder().decode(bytes);
  }

  async exportPdf(
    data?: Record<string, unknown>,
    printConfig?: Partial<ISheetPrintConfig>,
    options?: { target?: SheetIoTarget }
  ): Promise<Uint8Array> {
    return this._injector.get(ISheetIoService).exportSheet({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'pdf',
      data,
      printConfig,
      target: options?.target,
    });
  }

  async saveToHost(): Promise<boolean> {
    return this._injector.get(ISheetIoService).saveToHost({
      unitId: this.getId(),
      snapshot: this.save(),
    });
  }
}

export { FEnterpriseWorkbook as FWorkbookSheetsExtMixin };
