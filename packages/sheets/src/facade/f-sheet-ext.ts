import { ICommandService, Inject, Injector, type IWorkbookData, type Workbook } from '@univerjs/core';
import {
  ApplyImportedSheetDataCommand,
  BindSheetCellDatasetCommand,
  DeleteSheetFillRowCommand,
  extractSheetFillChangeset,
  extractSheetFillValues,
  FillSheetDatasetCommand,
  GenerateSheetPivotCommand,
  generateSheetFormulaByPrompt,
  generateSheetReportByPrompt,
  type IImportExcelToFillOptions,
  type IImportExcelToFillResult,
  importExcelIntoFillWorkbook,
  InsertSheetFillRowCommand,
  type ISheetBoundCellInfo,
  type ISheetCellYudaoMeta,
  type ISheetDictOption,
  type ISheetFillChangeset,
  type ISheetFillSubmitPayload,
  type ISheetFillValidationResult,
  type ISheetFloatingChart,
  type ISheetImportOutcomeReport,
  type ISheetIoCapabilities,
  ISheetIoService,
  type ISheetLoopBlockConfig,
  type ISheetPaginationOptions,
  type ISheetPaginationResult,
  type ISheetPivotConfig,
  type ISheetPrintConfig,
  type ISheetProtectionConfig,
  type ISheetTemplateMetadata,
  ISheetTemplateService,
  type ISheetVersionSnapshot,
  paginateWorkbookSnapshot,
  RestoreSheetVersionCommand,
  SaveSheetVersionCommand,
  scanWorkbookBoundCells,
  SetSheetCellMetaCommand,
  type SheetIoTarget,
  ToggleSheetGroupCollapseCommand,
  ToggleSheetTreeNodeCommand,
  validateSheetFillForm,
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

  getFillFormValues(): ISheetFillSubmitPayload {
    return extractSheetFillValues(this.save());
  }

  async submitFillForm(): Promise<{ valid: boolean; submitted: boolean; result: ISheetFillValidationResult }> {
    const validation = this.validateFillForm();
    if (!validation.valid) {
      return { valid: false, submitted: false, result: validation };
    }
    const payload = this.getFillFormValues();
    const submitted = await this._injector.get(ISheetIoService).submitFillData(payload);
    return { valid: true, submitted, result: validation };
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
