import { type DocumentDataModel, ICommandService, type IDocumentData, Inject, Injector } from '@univerjs/core';
import {
  DeleteDocSdtCommand,
  diffDocSnapshots,
  type DocIoTarget,
  type DocWorkMode,
  EvaluateDocTableFormulasCommand,
  exportBatchDocPdfBytes,
  exportBatchDocxFiles,
  exportDocHtmlString,
  extractDocCatalog,
  extractDocFormValues,
  FillDocDatasetCommand,
  getDocumentStats,
  type IDocAiRiskFinding,
  IDocAiCopilotService,
  type IDocBarcodeBlockSpec,
  type IDocBatchDocxFileItem,
  type IDocCatalogItem,
  type IDocCodeBlockSpec,
  type IDocDocumentStats,
  type IDocFormValidationResult,
  type IDocHtmlPrintOptions,
  type IDocImportOutcomeReport,
  type IDocIoCapabilities,
  IDocIoService,
  type IDocMedicalFormulaSpec,
  type IDocPdfExportOptions,
  type IDocResolvedSdtControl,
  type IDocSdtControlSpec,
  IDocSdtService,
  type IDocSnapshotDiffResult,
  type IDocTableRowLoopConfig,
  type IDocTableSummary,
  type IDocTemplateMetadata,
  type IDocTrackRevision,
  type IDocVersionSnapshot,
  InsertDocCodeBlockCommand,
  InsertDocMedicalFormulaCommand,
  InsertDocQrOrBarcodeBlockCommand,
  InsertDocSdtCommand,
  listDocSdtControls,
  listDocTables,
  RecordDocRevisionCommand,
  ReplaceDocUnitSnapshotCommand,
  ResolveDocRevisionCommand,
  RestoreDocVersionCommand,
  SaveDocVersionCommand,
  SetDocActiveRoleCommand,
  SetDocModeCommand,
  SetDocTableRowLoopCommand,
  SetDocTrackChangesCommand,
  UpdateDocSdtPropertiesCommand,
  UpdateDocSdtValueCommand,
  validateDocForm,
} from '@yudao/univer-docs';

export class FEnterpriseDoc {
  constructor(
    private readonly _docModel: DocumentDataModel,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService
  ) {}

  getId(): string {
    return this._docModel.getUnitId();
  }

  getTitle(): string {
    return this._docModel.getSnapshot().title || '';
  }

  save(): IDocumentData {
    return this._docModel.getSnapshot();
  }

  getMode(): DocWorkMode {
    return this._injector.get(IDocSdtService).getDocMode(this.getId());
  }

  setMode(mode: DocWorkMode): boolean {
    return this._commandService.syncExecuteCommand(SetDocModeCommand.id, {
      unitId: this.getId(),
      mode,
    });
  }

  setTemplateMetadata(metadata: IDocTemplateMetadata): void {
    this._injector.get(IDocSdtService).setTemplateMetadata(this.getId(), metadata);
  }

  getTemplateMetadata(): IDocTemplateMetadata {
    return this._injector.get(IDocSdtService).getTemplateMetadata(this.getId());
  }

  getTables(): IDocTableSummary[] {
    return listDocTables(this.save());
  }

  setTableRowLoop(
    tableId: string,
    rowIndex: number,
    config: Omit<IDocTableRowLoopConfig, 'tableId' | 'rowIndex'> | null
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocTableRowLoopCommand.id, {
      unitId: this.getId(),
      tableId,
      rowIndex,
      config,
    });
  }

  insertSdtControl(
    spec: Partial<IDocSdtControlSpec> & { alias: string },
    initialValue?: string | boolean,
    offset?: number
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
      unitId: this.getId(),
      offset,
      spec,
      initialValue,
    });
  }

  updateSdtValue(controlId: string, value: string | boolean, force = false): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
      unitId: this.getId(),
      controlId,
      value,
      force,
    });
  }

  updateSdtProperties(controlId: string, patch: Partial<IDocSdtControlSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
      unitId: this.getId(),
      controlId,
      patch,
    });
  }

  deleteSdtControl(controlId: string, keepText = false): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocSdtCommand.id, {
      unitId: this.getId(),
      controlId,
      keepText,
    });
  }

  getSdtControls(): IDocResolvedSdtControl[] {
    return listDocSdtControls(this.save());
  }

  getFormValues(): Record<string, string | boolean> {
    return extractDocFormValues(this.save());
  }

  validateForm(): IDocFormValidationResult {
    return validateDocForm(this.save());
  }

  fillDataset(data: Record<string, unknown>): boolean {
    return this._commandService.syncExecuteCommand(FillDocDatasetCommand.id, {
      unitId: this.getId(),
      data,
    });
  }

  // ---- Contract Track Changes (`修订留痕`) ----

  setTrackChanges(enabled: boolean, author?: string): boolean {
    return this._commandService.syncExecuteCommand(SetDocTrackChangesCommand.id, {
      unitId: this.getId(),
      enabled,
      author,
    });
  }

  insertTrackedText(text: string, index?: number, author?: string): boolean {
    return this._commandService.syncExecuteCommand(RecordDocRevisionCommand.id, {
      unitId: this.getId(),
      type: 'insert',
      text,
      index,
      author,
    });
  }

  markTrackedDeletion(startIndex: number, endIndex: number, author?: string): boolean {
    const stream = this.save().body?.dataStream ?? '';
    const text = stream.slice(startIndex, endIndex).replace(/[\r\n\u0000-\u001F]/g, '');
    return this._commandService.syncExecuteCommand(RecordDocRevisionCommand.id, {
      unitId: this.getId(),
      type: 'delete',
      text,
      index: startIndex,
      endIndex,
      author,
    });
  }

  acceptRevision(revisionId: string): boolean {
    return this._commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
      unitId: this.getId(),
      revisionId,
      action: 'accept',
    });
  }

  rejectRevision(revisionId: string): boolean {
    return this._commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
      unitId: this.getId(),
      revisionId,
      action: 'reject',
    });
  }

  acceptAllRevisions(): boolean {
    return this._commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
      unitId: this.getId(),
      action: 'accept',
      all: true,
    });
  }

  rejectAllRevisions(): boolean {
    return this._commandService.syncExecuteCommand(ResolveDocRevisionCommand.id, {
      unitId: this.getId(),
      action: 'reject',
      all: true,
    });
  }

  getRevisions(): IDocTrackRevision[] {
    return this.getTemplateMetadata().revisions ?? [];
  }

  // ---- AI Contract Risk Auditor & Clause Drafter ----

  async auditContractRisks(): Promise<IDocAiRiskFinding[]> {
    return this._injector.get(IDocAiCopilotService).auditContract(this.getId(), this.save());
  }

  async draftClauseByAi(prompt: string): Promise<string> {
    return this._injector.get(IDocAiCopilotService).draftClause(this.getId(), this.save(), prompt);
  }

  // ---- IO & Export ----

  getIoCapabilities(): IDocIoCapabilities {
    return this._injector.get(IDocIoService).getIoCapabilities();
  }

  async importDocFileWithReport(
    file: File,
    options?: { target?: DocIoTarget }
  ): Promise<IDocImportOutcomeReport> {
    const outcome = await this._injector.get(IDocIoService).importDocWithReport(file, {
      unitId: this.getId(),
      target: options?.target,
    });
    if (outcome.documentData.body) {
      this._commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId: this.getId(),
        snapshot: outcome.documentData,
      });
    }
    return outcome;
  }

  async importDocFile(
    file: File,
    options?: { target?: DocIoTarget }
  ): Promise<Partial<IDocumentData>> {
    const outcome = await this.importDocFileWithReport(file, options);
    return outcome.documentData;
  }

  async exportDocx(
    data?: Record<string, unknown>,
    options?: { target?: DocIoTarget }
  ): Promise<Uint8Array> {
    return this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'docx',
      data,
      target: options?.target,
    });
  }

  async exportPdf(
    pdfOptions?: IDocPdfExportOptions,
    options?: { target?: DocIoTarget; data?: Record<string, unknown> }
  ): Promise<Uint8Array> {
    return this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'pdf',
      data: options?.data ?? pdfOptions?.data,
      pdfOptions,
      target: options?.target,
    });
  }

  getCatalog(): IDocCatalogItem[] {
    return extractDocCatalog(this.save());
  }

  evaluateTableFormulas(): boolean {
    return this._commandService.syncExecuteCommand(EvaluateDocTableFormulasCommand.id, {
      unitId: this.getId(),
    });
  }

  saveVersion(label?: string): IDocVersionSnapshot | null {
    return this._injector.get(IDocSdtService).saveVersionSnapshot(this.getId(), label);
  }

  getVersions(): IDocVersionSnapshot[] {
    return this._injector.get(IDocSdtService).listVersionSnapshots(this.getId());
  }

  restoreVersion(versionId: string): boolean {
    return this._commandService.syncExecuteCommand(RestoreDocVersionCommand.id, {
      unitId: this.getId(),
      versionId,
    });
  }

  async exportHtml(
    data?: Record<string, unknown>,
    printOptions?: IDocHtmlPrintOptions,
    options?: { target?: DocIoTarget }
  ): Promise<string> {
    if (printOptions && options?.target !== 'server') {
      return exportDocHtmlString(this.save(), data, printOptions);
    }
    const bytes = await this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'html',
      data,
      target: options?.target,
    });
    return new TextDecoder().decode(bytes);
  }

  async saveToHost(): Promise<boolean> {
    return this._injector.get(IDocIoService).saveToHost({
      unitId: this.getId(),
      snapshot: this.save(),
    });
  }

  // ---- v1.6.203 Medical Formulas, Code/Barcode Blocks, Co-Signing Roles, Stats, Diff & Batch Mail-Merge ----

  insertMedicalFormula(spec: IDocMedicalFormulaSpec, offset?: number, blockId?: string): boolean {
    return this._commandService.syncExecuteCommand(InsertDocMedicalFormulaCommand.id, {
      unitId: this.getId(),
      offset,
      blockId,
      spec,
    });
  }

  insertCodeBlock(
    codeOrSpec: string | IDocCodeBlockSpec,
    language?: string,
    offset?: number
  ): boolean {
    const code = typeof codeOrSpec === 'string' ? codeOrSpec : codeOrSpec.code;
    const resolvedLang = typeof codeOrSpec === 'string' ? language : codeOrSpec.language ?? language;
    const id = typeof codeOrSpec === 'string' ? undefined : codeOrSpec.id;
    return this._commandService.syncExecuteCommand(InsertDocCodeBlockCommand.id, {
      unitId: this.getId(),
      id,
      code,
      language: resolvedLang,
      offset,
    });
  }

  insertBarcodeOrQrBlock(spec: IDocBarcodeBlockSpec, offset?: number, blockId?: string): boolean {
    return this._commandService.syncExecuteCommand(InsertDocQrOrBarcodeBlockCommand.id, {
      unitId: this.getId(),
      offset,
      blockId,
      spec,
    });
  }

  setActiveRole(role?: string): boolean {
    return this._commandService.syncExecuteCommand(SetDocActiveRoleCommand.id, {
      unitId: this.getId(),
      role,
    });
  }

  getActiveRole(): string | undefined {
    return this._injector.get(IDocSdtService).getActiveRole(this.getId());
  }

  getStats(): IDocDocumentStats {
    return getDocumentStats(this.save());
  }

  diffWith(other: Partial<IDocumentData> | FEnterpriseDoc): IDocSnapshotDiffResult {
    const targetSnapshot = other instanceof FEnterpriseDoc ? other.save() : other;
    return diffDocSnapshots(this.save(), targetSnapshot);
  }

  async exportBatchPdf(
    records: Array<Record<string, unknown>>,
    pdfOptions?: Omit<IDocPdfExportOptions, 'data'>
  ): Promise<Uint8Array> {
    return exportBatchDocPdfBytes(this.save(), records, pdfOptions);
  }

  async exportBatchDocx(
    records: Array<Record<string, unknown>>,
    fileNamePattern?: string
  ): Promise<IDocBatchDocxFileItem[]> {
    return exportBatchDocxFiles(this.save(), records, fileNamePattern);
  }
}

export { FEnterpriseDoc as FDocumentExtMixin };
