import {
  type DocumentDataModel,
  generateRandomId,
  ICommandService,
  type IDocumentData,
  Inject,
  Injector,
} from '@univerjs/core';
import {
  convertDocTableToText,
  ConvertTextToDocTableCommand,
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
  type IDocBookmark,
  type IDocCalloutBlock,
  type IDocCatalogItem,
  type IDocCodeBlockSpec,
  type IDocDocumentStats,
  type IDocEmbeddedChart,
  type IDocEmbeddedShape,
  type IDocFormValidationResult,
  type IDocHtmlPrintOptions,
  type IDocImportOutcomeReport,
  type IDocInlineFormula,
  type IDocInsertBookmarkSpec,
  type IDocInsertCalloutSpec,
  type IDocInsertInlineFormulaSpec,
  type IDocInsertLatexFormulaSpec,
  type IDocInsertQuoteSpec,
  type IDocIoCapabilities,
  IDocIoService,
  type IDocLatexFormulaSpec,
  type IDocMedicalFormulaSpec,
  type IDocPdfExportOptions,
  type IDocQuoteBlock,
  type IDocRepeatingSectionSpec,
  type IDocResolvedSdtControl,
  type IDocSdtControlSpec,
  IDocSdtService,
  type IDocSnapshotDiffResult,
  type IDocTableOfContentsEntry,
  type IDocTableOfContentsSpec,
  type IDocTableRowLoopConfig,
  type IDocTableSummary,
  type IDocTemplateMetadata,
  type IDocTrackRevision,
  type IDocVersionSnapshot,
  InsertDocBookmarkCommand,
  InsertDocCalloutCommand,
  InsertDocChartCommand,
  InsertDocCodeBlockCommand,
  InsertDocInlineFormulaCommand,
  InsertDocLatexFormulaCommand,
  InsertDocMedicalFormulaCommand,
  InsertDocQrOrBarcodeBlockCommand,
  InsertDocQuoteCommand,
  InsertDocRepeatingSectionCommand,
  InsertDocSdtCommand,
  InsertDocShapeCommand,
  InsertDocTableOfContentsCommand,
  listDocBookmarks,
  listDocCallouts,
  listDocInlineFormulas,
  listDocQuotes,
  listDocSdtControls,
  listDocTables,
  listLiveDocCharts,
  listLiveDocShapes,
  listLiveLatexFormulas,
  RecalculateDocInlineFormulasCommand,
  RecordDocRevisionCommand,
  RefreshDocTableOfContentsCommand,
  RemoveDocBookmarkCommand,
  RemoveDocCalloutCommand,
  RemoveDocChartCommand,
  RemoveDocLatexFormulaCommand,
  RemoveDocQuoteCommand,
  RemoveDocShapeCommand,
  ReplaceDocUnitSnapshotCommand,
  ResolveDocRevisionCommand,
  RestoreDocVersionCommand,
  SaveDocVersionCommand,
  SetDocActiveRoleCommand,
  SetDocModeCommand,
  SetDocTableRepeatHeaderCommand,
  SetDocTableRowLoopCommand,
  SetDocTrackChangesCommand,
  SortDocTableCommand,
  UpdateDocCalloutCommand,
  UpdateDocChartCommand,
  UpdateDocLatexFormulaCommand,
  UpdateDocQuoteCommand,
  UpdateDocSdtPropertiesCommand,
  UpdateDocSdtValueCommand,
  UpdateDocShapeCommand,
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

  getDocumentOutline(): IDocCatalogItem[] {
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

  // ---- v1.6.204 Callout & Quote Blocks ----

  insertCallout(spec: IDocInsertCalloutSpec, offset?: number): IDocCalloutBlock | null {
    const id = spec.id || `callout_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocCalloutCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getCallouts().find((c) => c.id === id) ?? null;
  }

  updateCallout(id: string, patch: Partial<IDocInsertCalloutSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocCalloutCommand.id, {
      unitId: this.getId(),
      id,
      patch,
    });
  }

  removeCallout(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocCalloutCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  getCallouts(): IDocCalloutBlock[] {
    return listDocCallouts(this.save());
  }

  insertQuote(spec: IDocInsertQuoteSpec, offset?: number): IDocQuoteBlock | null {
    const id = spec.id || `quote_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocQuoteCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getQuotes().find((q) => q.id === id) ?? null;
  }

  updateQuote(id: string, patch: Partial<IDocInsertQuoteSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocQuoteCommand.id, {
      unitId: this.getId(),
      id,
      patch,
    });
  }

  removeQuote(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocQuoteCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  getQuotes(): IDocQuoteBlock[] {
    return listDocQuotes(this.save());
  }

  // ---- v1.6.204 General-Purpose LaTeX Mathematical Formula Engine ----

  insertLatexFormula(
    spec: IDocInsertLatexFormulaSpec,
    offset?: number
  ): IDocLatexFormulaSpec | null {
    const id = spec.id || `latex_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocLatexFormulaCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getLatexFormulas().find((f) => f.id === id) ?? null;
  }

  updateLatexFormula(id: string, latexOrPatch: string | Partial<IDocLatexFormulaSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocLatexFormulaCommand.id, {
      unitId: this.getId(),
      id,
      ...(typeof latexOrPatch === 'string' ? { latex: latexOrPatch } : { patch: latexOrPatch }),
    });
  }

  removeLatexFormula(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocLatexFormulaCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  getLatexFormulas(): IDocLatexFormulaSpec[] {
    return listLiveLatexFormulas(this.save());
  }

  findLatexFormulaByText(substr: string): IDocLatexFormulaSpec | undefined {
    const needle = (substr ?? '').trim();
    if (!needle) return undefined;
    return this.getLatexFormulas().find((f) => f.latex.includes(needle) || f.id === needle);
  }

  // ---- v1.6.204 Inline Document Data Formulas + Embedded Charts + Shapes ----

  insertInlineFormula(
    spec: IDocInsertInlineFormulaSpec,
    offset?: number,
    extraVars?: Record<string, unknown>
  ): IDocInlineFormula | null {
    const id = spec.id || `ifml_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocInlineFormulaCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
      extraVars,
    });
    if (!ok) return null;
    return this.getInlineFormulas().find((f) => f.id === id) ?? null;
  }

  recalculateInlineFormulas(extraVars?: Record<string, unknown>): boolean {
    return this._commandService.syncExecuteCommand(RecalculateDocInlineFormulasCommand.id, {
      unitId: this.getId(),
      extraVars,
    });
  }

  getInlineFormulas(): IDocInlineFormula[] {
    return listDocInlineFormulas(this.save());
  }

  insertDocChart(
    spec: IDocEmbeddedChart,
    offset?: number
  ): (IDocEmbeddedChart & { id: string }) | null {
    const id = spec.id || `chart_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocChartCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getDocCharts().find((c) => c.id === id) ?? null;
  }

  updateDocChart(id: string, patch: Partial<IDocEmbeddedChart>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocChartCommand.id, {
      unitId: this.getId(),
      id,
      patch,
    });
  }

  removeDocChart(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocChartCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  getDocCharts(): Array<IDocEmbeddedChart & { id: string }> {
    return listLiveDocCharts(this.save());
  }

  insertDocShape(
    spec: IDocEmbeddedShape,
    offset?: number
  ): (IDocEmbeddedShape & { id: string }) | null {
    const id = spec.id || `shape_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocShapeCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getDocShapes().find((s) => s.id === id) ?? null;
  }

  updateDocShape(id: string, patch: Partial<IDocEmbeddedShape>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocShapeCommand.id, {
      unitId: this.getId(),
      id,
      patch,
    });
  }

  removeDocShape(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocShapeCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  getDocShapes(): Array<IDocEmbeddedShape & { id: string }> {
    return listLiveDocShapes(this.save());
  }

  // ---- v1.6.204 Enhanced Document Tables (Sort, Repeat Header, Text/Table Conversion) ----

  sortTableByColumn(
    tableIndex: number,
    columnIndex: number,
    direction: 'asc' | 'desc' = 'asc',
    headerRowCount = 1
  ): boolean {
    return this._commandService.syncExecuteCommand(SortDocTableCommand.id, {
      unitId: this.getId(),
      tableIndex,
      columnIndex,
      direction,
      headerRowCount,
    });
  }

  setTableRepeatHeader(tableIndex: number, headerRowCount: number): boolean {
    return this._commandService.syncExecuteCommand(SetDocTableRepeatHeaderCommand.id, {
      unitId: this.getId(),
      tableIndex,
      headerRowCount,
    });
  }

  convertTextToTable(text: string, delimiter?: string, offset?: number): boolean {
    return this._commandService.syncExecuteCommand(ConvertTextToDocTableCommand.id, {
      unitId: this.getId(),
      text,
      delimiter,
      offset,
    });
  }

  convertTableToText(tableIndex: number, delimiter = '\t'): string {
    return convertDocTableToText(this.save(), tableIndex, delimiter);
  }

  // ---- v1.6.204 Repeating Section SDT, Bookmarks & Table of Contents ----

  insertRepeatingSection(
    spec: IDocRepeatingSectionSpec,
    offset?: number
  ): IDocResolvedSdtControl | null {
    const id = spec.id || `rep_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocRepeatingSectionCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getSdtControls().find((c) => c.id === id) ?? null;
  }

  insertBookmark(spec: IDocInsertBookmarkSpec): IDocBookmark | null {
    const id = spec.id || `bm_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocBookmarkCommand.id, {
      unitId: this.getId(),
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getBookmarks().find((b) => b.id === id || b.name === spec.name) ?? null;
  }

  getBookmarks(): IDocBookmark[] {
    return listDocBookmarks(this.save());
  }

  removeBookmark(nameOrId: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocBookmarkCommand.id, {
      unitId: this.getId(),
      nameOrId,
    });
  }

  insertTableOfContents(
    spec?: IDocTableOfContentsSpec,
    offset?: number
  ): IDocTableOfContentsEntry | null {
    const ok = this._commandService.syncExecuteCommand(InsertDocTableOfContentsCommand.id, {
      unitId: this.getId(),
      offset,
      spec,
    });
    if (!ok) return null;
    return this.getTemplateMetadata().tocConfig ?? null;
  }

  refreshTableOfContents(): boolean {
    return this._commandService.syncExecuteCommand(RefreshDocTableOfContentsCommand.id, {
      unitId: this.getId(),
    });
  }
}

export { FEnterpriseDoc as FDocumentExtMixin };
