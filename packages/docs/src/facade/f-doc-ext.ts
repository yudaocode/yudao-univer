import {
  type DocumentDataModel,
  generateRandomId,
  ICommandService,
  type IDisposable,
  type IDocumentData,
  Inject,
  Injector,
} from '@univerjs/core';
import { DocSelectionManagerService } from '@univerjs/docs';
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
  type IDocTemplateSummary,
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
  listDocCodeBlocks,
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
  checkDocumentSpellingAndTerms,
  ClearDocSignatureCommand,
  DeleteDocTableColumnCommand,
  DeleteDocTableRowCommand,
  type DocCaptionCategory,
  type DocCustomGlossaryInput,
  type DocFieldType,
  type DocHorizontalDividerStyle,
  type DocMailMergeBatchFormat,
  type DocSectionBreakKind,
  FindAndReplaceDocTextCommand,
  getCollapsedHeadingsFromSnapshot,
  getColumnGroupConfigFromSnapshot,
  getDocImageTransformFromSnapshot,
  getDocPageBorderAndGutterFromSnapshot,
  getDocPrintConfigFromSnapshot,
  getDocSignatureFromSnapshot,
  getDocumentStatistics,
  getParagraphBorderAndShading,
  getParagraphPagination,
  getParagraphTabStops,
  type IDocBuildingBlockEntry,
  type IDocBuildingBlockSpec,
  type IDocCaptionEntry,
  type IDocCitationSource,
  type IDocCollapsedHeadingEntry,
  type IDocColumnGroupConfig,
  type IDocColumnGroupOptions,
  type IDocFieldContext,
  type IDocFieldEntry,
  type IDocFindReplaceOptions,
  type IDocImageTransformSpec,
  type IDocMailMergeBatchResultItem,
  type IDocPageBorderAndGutterConfig,
  type IDocParagraphBorderShadingSpec,
  type IDocParagraphPaginationSpec,
  type IDocPrintConfig,
  type IDocReadabilityStatistics,
  type IDocSignatureSealInput,
  type IDocSignatureSealMetadata,
  type IDocSignatureVerificationResult,
  type IDocSmartArtSpec,
  type IDocTabStop,
  type IDocTermDiagnostic,
  importLegacyDocBytes,
  importOdtBytes,
  InsertDocBibliographyCommand,
  InsertDocBuildingBlockCommand,
  InsertDocCaptionCommand,
  InsertDocCitationCommand,
  InsertDocColumnGroupCommand,
  InsertDocCrossReferenceCommand,
  InsertDocFieldCommand,
  InsertDocPageBreakCommand,
  InsertDocSectionBreakCommand,
  InsertDocSmartArtCommand,
  InsertDocTableColumnCommand,
  InsertDocTableRowCommand,
  InsertHorizontalDividerCommand,
  listDocCaptions,
  listDocCitations,
  listDocFields,
  listLiveSmartArts,
  MergeDocTableCellsCommand,
  RemoveDocSmartArtCommand,
  runMailMergeBatchOnSnapshot,
  SetDocPageBorderAndGutterCommand,
  SetDocPrintConfigCommand,
  SetParagraphBorderAndShadingCommand,
  SetParagraphPaginationCommand,
  SetParagraphTabStopsCommand,
  SignDocSnapshotCommand,
  SplitDocTableCellCommand,
  ToggleHeadingCollapseCommand,
  UpdateAllDocFieldsCommand,
  UpdateDocImageTransformCommand,
  UpdateDocSmartArtCommand,
  verifyDocSnapshotSignature,
  AddDocCascadeRuleCommand,
  AddDocGraffitiStrokeCommand,
  ApplyDocMacrosCommand,
  ClearDocGraffitiStrokesCommand,
  DeleteDocAreaCommand,
  type DocMacroResolver,
  type DocSeparatorDashStyle,
  EvaluateDocCascadeRulesCommand,
  evaluateDocCascadeRules,
  getDocAreaBadgeFromSnapshot,
  getDocAreasFromSnapshot,
  getDocAreaValueFromSnapshot,
  getDocCascadeRulesFromSnapshot,
  getDocEmbedBlocksFromSnapshot,
  getDocGraffitiStrokesFromSnapshot,
  getDocLabelBadgesFromSnapshot,
  getDocMainBadgeFromSnapshot,
  getStyledSeparatorsFromSnapshot,
  type IDocAddGraffitiStrokeSpec,
  type IDocAreaRegion,
  type IDocAreaValueResult,
  type IDocCascadeEvaluationResult,
  type IDocCascadeRule,
  type IDocCornerBadge,
  type IDocEmbedBlock,
  type IDocGraffitiStroke,
  type IDocInsertAreaSpec,
  type IDocInsertEmbedBlockSpec,
  type IDocInsertLabelBadgeSpec,
  type IDocLabelBadge,
  type IDocStyledSeparatorEntry,
  InsertDocAreaCommand,
  InsertDocEmbedBlockCommand,
  InsertDocLabelBadgeCommand,
  InsertStyledSeparatorCommand,
  isOffsetReadonlyByArea,
  normalizeMacroName,
  registerDocMacro,
  RemoveDocCascadeRuleCommand,
  RemoveDocEmbedBlockCommand,
  RemoveDocLabelBadgeCommand,
  SetDocAreaBadgeCommand,
  SetDocAreaPropertiesCommand,
  SetDocAreaValueCommand,
  SetDocCascadeRulesCommand,
  SetDocMainBadgeCommand,
  unregisterDocMacro,
  AutoFitDocTableCommand,
  CleanUpDocFormattingCommand,
  CompareDocSnapshotsToTrackCommand,
  DeleteDocColumnGroupCommand,
  DeleteDocNoteCommand,
  type DocListGlyphType,
  type DocNoteType,
  type DocPageOrientation,
  type DocTableAutoFitMode,
  type DocTableBorderPreset,
  type DocTextDirection,
  exportDocToMarkdown,
  getDocCopyPastePolicyFromSnapshot,
  getDocCustomPropertiesFromSnapshot,
  getDocListsFromSnapshot,
  getDocNoteSettingsFromSnapshot,
  getDocTableCellProperties,
  HighlightInvalidDocSdtCommand,
  IDocActionMacroService,
  type IDocCleanUpFormattingOptions,
  type IDocCleanUpFormattingResult,
  type IDocCopyPastePolicy,
  type IDocListInsertSpec,
  type IDocListParagraphInfo,
  type IDocNoteEntry,
  type IDocNoteSettings,
  type IDocRecordedActionMacro,
  type IDocTableCellProperties,
  type IDocVisualComparisonOptions,
  type IDocVisualComparisonResult,
  importMarkdownToDocData,
  InsertDocEndnoteCommand,
  InsertDocFootnoteCommand,
  InsertDocListCommand,
  JumpDocSdtControlCommand,
  listDocNotesFromSnapshot,
  RemoveDocTableOfContentsCommand,
  SetDocCopyPastePolicyCommand,
  SetDocCustomPropertiesCommand,
  SetDocListGlyphTypeCommand,
  SetDocListLevelCommand,
  SetDocNoteSettingsCommand,
  SetDocSectionOrientationCommand,
  SetDocTableBorderPresetCommand,
  SetDocTableCellPropertiesCommand,
  SetDocTextDirectionCommand,
  ToggleDocListCheckboxCommand,
  UpdateDocColumnGroupCommand,
  UpdateDocNoteCommand,
  AddDocCommentCommand,
  CancelDocHyperlinkCommand,
  DeleteDocCommentCommand,
  DeleteDocHyperlinkCommand,
  extractDocCatalogTree,
  getDocTitleEntriesFromSnapshot,
  getDocTitleValueFromSnapshot,
  getReadabilityStatistics,
  type IDocAddCommentSpec,
  type IDocBeforeSaveEvent,
  type IDocCommentReply,
  type IDocCommentThread,
  type IDocContentChangeEvent,
  type IDocContextMenuContext,
  type IDocContextMenuItem,
  type IDocControlChangeEvent,
  type IDocControlValueChangeEvent,
  IDocExtensionRegistryService,
  type IDocHyperlinkEntry,
  type IDocInsertHyperlinkSpec,
  type IDocInsertTitleSpec,
  type IDocModeChangeEvent,
  type IDocReplyCommentSpec,
  type IDocSavedEvent,
  type IDocShortcutItem,
  type IDocTitleEntry,
  type IDocTitleProperties,
  type IDocUpdateHyperlinkSpec,
  importHtmlToDocData,
  InsertDocHyperlinkCommand,
  InsertDocTitleCommand,
  listDocCommentsFromSnapshot,
  listDocHyperlinks,
  ReplyDocCommentCommand,
  ResolveDocCommentCommand,
  SetDocTitlePropertiesCommand,
  summarizeDocTemplate,
  ToggleDocSubscriptCommand,
  ToggleDocSuperscriptCommand,
  UpdateDocHyperlinkCommand,
  type CitationStyle,
  getDocCitationStyleFromSnapshot,
  type IDocAuthorityCitation,
  type IDocFormulaExternalContext,
  type IDocIndexEntry,
  type IDocInsertLiveFormulaOptions,
  type IDocInsertTableOfAuthoritiesOptions,
  type IDocMarkAuthorityCitationOptions,
  type IDocMarkIndexEntrySpec,
  type IDocTermIndexBlock,
  type IDocTermIndexOptions,
  InsertDocLiveFormulaCommand,
  InsertDocTableOfAuthoritiesCommand,
  InsertDocTermIndexCommand,
  listDocAuthorityCitations,
  listDocIndexEntries,
  MarkDocAuthorityCitationCommand,
  MarkDocIndexEntryCommand,
  RecalculateAllDocLiveFormulasCommand,
  RefreshDocCitationsAndBibliographyCommand,
  RefreshDocTermIndexCommand,
  RemoveDocAuthorityCitationCommand,
  SetDocCitationStyleCommand,
  UpdateDocTableOfAuthoritiesCommand,
} from '@yudaocode/univer-docs';
import {
  FDocumentCallout,
  FDocumentChart,
  FDocumentCode,
  FDocumentColumnGroup,
  FDocumentLatex,
  FDocumentObjectPermission,
  FDocumentPermission,
  FDocumentQuote,
  FDocumentTable,
  FDocumentTableCell,
} from './f-doc-blocks';
import {
  FDocumentFormula,
  mergeLiveUniverSheetsIntoExternalContext,
} from './f-doc-formula';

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

  summarizeTemplate(): IDocTemplateSummary {
    return summarizeDocTemplate(this.save());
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
    offset?: number,
    segmentId?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertDocSdtCommand.id, {
      unitId: this.getId(),
      offset,
      segmentId,
      spec,
      initialValue,
    });
  }

  updateSdtValue(
    controlId: string,
    value: string | boolean,
    force = false,
    segmentId?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocSdtValueCommand.id, {
      unitId: this.getId(),
      controlId,
      value,
      force,
      segmentId,
    });
  }

  updateSdtProperties(
    controlId: string,
    patch: Partial<IDocSdtControlSpec>,
    segmentId?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocSdtPropertiesCommand.id, {
      unitId: this.getId(),
      controlId,
      patch,
      segmentId,
    });
  }

  deleteSdtControl(
    controlId: string,
    keepText = false,
    force = false,
    segmentId?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocSdtCommand.id, {
      unitId: this.getId(),
      controlId,
      keepText,
      force,
      segmentId,
    });
  }

  getSdtControls(options?: {
    includeSegments?: boolean;
    segmentId?: string;
  }): IDocResolvedSdtControl[] {
    return listDocSdtControls(this.save(), options);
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
    options?: { target?: DocIoTarget; signal?: AbortSignal; password?: string }
  ): Promise<IDocImportOutcomeReport> {
    const outcome = await this._injector.get(IDocIoService).importDocWithReport(file, {
      unitId: this.getId(),
      target: options?.target,
      signal: options?.signal,
      password: options?.password,
    });
    if (options?.signal?.aborted) {
      const err =
        typeof DOMException !== 'undefined'
          ? new DOMException('The operation was aborted.', 'AbortError')
          : Object.assign(new Error('The operation was aborted.'), { name: 'AbortError' });
      throw err;
    }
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
    options?: { target?: DocIoTarget; signal?: AbortSignal; password?: string }
  ): Promise<Partial<IDocumentData>> {
    const outcome = await this.importDocFileWithReport(file, options);
    return outcome.documentData;
  }

  async exportDocx(
    data?: Record<string, unknown>,
    options?: {
      target?: DocIoTarget;
      signatureImageDataUrl?: string;
      password?: string;
      signal?: AbortSignal;
    }
  ): Promise<Uint8Array> {
    return this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'docx',
      data,
      pdfOptions: options?.signatureImageDataUrl
        ? { signatureImageDataUrl: options.signatureImageDataUrl }
        : undefined,
      password: options?.password,
      target: options?.target,
      signal: options?.signal,
    });
  }

  async exportPdf(
    pdfOptions?: IDocPdfExportOptions,
    options?: { target?: DocIoTarget; data?: Record<string, unknown>; signal?: AbortSignal }
  ): Promise<Uint8Array> {
    return this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'pdf',
      data: options?.data ?? pdfOptions?.data,
      pdfOptions,
      target: options?.target,
      signal: options?.signal,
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

  // ---- v1.6.204 Wave 2: Paragraph Borders/Shading/Divider, Tab Stops, Collapsible Headings & Find/Replace ----

  setParagraphBorderAndShading(
    paragraphIndex: number,
    spec: IDocParagraphBorderShadingSpec
  ): boolean {
    return this._commandService.syncExecuteCommand(SetParagraphBorderAndShadingCommand.id, {
      unitId: this.getId(),
      paragraphIndex,
      spec,
    });
  }

  getParagraphBorderAndShading(paragraphIndex: number): IDocParagraphBorderShadingSpec | undefined {
    return getParagraphBorderAndShading(this.save(), paragraphIndex);
  }

  insertHorizontalDivider(
    style: DocHorizontalDividerStyle = 'single',
    offset?: number
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertHorizontalDividerCommand.id, {
      unitId: this.getId(),
      style,
      offset,
    });
  }

  setParagraphTabStops(paragraphIndex: number, tabStops: IDocTabStop[]): boolean {
    return this._commandService.syncExecuteCommand(SetParagraphTabStopsCommand.id, {
      unitId: this.getId(),
      paragraphIndex,
      tabStops,
    });
  }

  getParagraphTabStops(paragraphIndex: number): IDocTabStop[] {
    return getParagraphTabStops(this.save(), paragraphIndex);
  }

  toggleHeadingCollapse(headingParagraphIndex: number): boolean {
    return this._commandService.syncExecuteCommand(ToggleHeadingCollapseCommand.id, {
      unitId: this.getId(),
      headingParagraphIndex,
    });
  }

  getCollapsedHeadings(): IDocCollapsedHeadingEntry[] {
    return getCollapsedHeadingsFromSnapshot(this.save());
  }

  findAndReplaceDocText(
    query: string,
    replacement: string,
    options?: IDocFindReplaceOptions
  ): number {
    let count = 0;
    this._commandService.syncExecuteCommand(FindAndReplaceDocTextCommand.id, {
      unitId: this.getId(),
      query,
      replacement,
      options,
      onResult: (n: number) => {
        count = n;
      },
    });
    return count;
  }

  findAndReplace(
    query: string,
    replacement: string,
    options?: IDocFindReplaceOptions
  ): number {
    return this.findAndReplaceDocText(query, replacement, options);
  }

  getDocumentStatistics(): IDocReadabilityStatistics {
    return getDocumentStatistics(this.save());
  }

  checkDocumentSpellingAndTerms(customGlossary?: DocCustomGlossaryInput): IDocTermDiagnostic[] {
    return checkDocumentSpellingAndTerms(this.save(), customGlossary);
  }

  // ---- v1.6.204 Wave 2: Breaks, Proportional Column Groups (`2..5`), Pagination & Print Setup ----

  insertPageBreak(offset?: number): boolean {
    return this._commandService.syncExecuteCommand(InsertDocPageBreakCommand.id, {
      unitId: this.getId(),
      offset,
    });
  }

  insertSectionBreak(
    type: DocSectionBreakKind = 'nextPage',
    offset?: number,
    orientation?: DocPageOrientation
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertDocSectionBreakCommand.id, {
      unitId: this.getId(),
      breakType: type,
      offset,
      orientation,
    });
  }

  insertColumnGroup(
    columnCount: 2 | 3 | 4 | 5,
    options?: IDocColumnGroupOptions
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertDocColumnGroupCommand.id, {
      unitId: this.getId(),
      columnCount,
      options,
    });
  }

  getColumnGroupConfig(): IDocColumnGroupConfig | undefined {
    return getColumnGroupConfigFromSnapshot(this.save());
  }

  setParagraphPagination(paragraphIndex: number, spec: IDocParagraphPaginationSpec): boolean {
    return this._commandService.syncExecuteCommand(SetParagraphPaginationCommand.id, {
      unitId: this.getId(),
      paragraphIndex,
      spec,
    });
  }

  getParagraphPagination(paragraphIndex: number): IDocParagraphPaginationSpec {
    return getParagraphPagination(this.save(), paragraphIndex);
  }

  setPrintConfig(config: Partial<IDocPrintConfig>): boolean {
    return this._commandService.syncExecuteCommand(SetDocPrintConfigCommand.id, {
      unitId: this.getId(),
      config,
    });
  }

  getPrintConfig(): IDocPrintConfig {
    return getDocPrintConfigFromSnapshot(this.save());
  }

  setPageBorderAndGutter(config: IDocPageBorderAndGutterConfig): boolean {
    return this._commandService.syncExecuteCommand(SetDocPageBorderAndGutterCommand.id, {
      unitId: this.getId(),
      config,
    });
  }

  getPageBorderAndGutter(): IDocPageBorderAndGutterConfig {
    return getDocPageBorderAndGutterFromSnapshot(this.save());
  }

  signWithDigest(input: IDocSignatureSealInput): IDocSignatureSealMetadata | null {
    const ok = this._commandService.syncExecuteCommand(SignDocSnapshotCommand.id, {
      unitId: this.getId(),
      input,
    });
    if (!ok) return null;
    return getDocSignatureFromSnapshot(this.save()) ?? null;
  }

  verifySignature(): IDocSignatureVerificationResult {
    return verifyDocSnapshotSignature(this.save());
  }

  clearSignature(): boolean {
    return this._commandService.syncExecuteCommand(ClearDocSignatureCommand.id, {
      unitId: this.getId(),
    });
  }

  // ---- v1.6.204 Wave 2: Image Transform, SmartArt Diagrams & Programmatic Table Manipulation ----

  updateDocImageTransform(drawingId: string, spec: IDocImageTransformSpec): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocImageTransformCommand.id, {
      unitId: this.getId(),
      drawingId,
      spec,
    });
  }

  getDocImageTransform(drawingId: string): IDocImageTransformSpec | undefined {
    return getDocImageTransformFromSnapshot(this.save(), drawingId);
  }

  insertSmartArt(
    spec: IDocSmartArtSpec,
    offset?: number
  ): (IDocSmartArtSpec & { id: string }) | null {
    const id = spec.id || `smartart_${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(InsertDocSmartArtCommand.id, {
      unitId: this.getId(),
      offset,
      spec: { ...spec, id },
    });
    if (!ok) return null;
    return this.getSmartArts().find((s) => s.id === id) ?? null;
  }

  updateSmartArt(id: string, patch: Partial<IDocSmartArtSpec>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocSmartArtCommand.id, {
      unitId: this.getId(),
      id,
      patch,
    });
  }

  removeSmartArt(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocSmartArtCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  getSmartArts(): Array<IDocSmartArtSpec & { id: string }> {
    return listLiveSmartArts(this.save());
  }

  insertTableRow(
    tableIndex: number,
    rowIndex: number,
    position: 'above' | 'below' = 'below'
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertDocTableRowCommand.id, {
      unitId: this.getId(),
      tableIndex,
      rowIndex,
      position,
    });
  }

  deleteTableRow(tableIndex: number, rowIndex: number): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocTableRowCommand.id, {
      unitId: this.getId(),
      tableIndex,
      rowIndex,
    });
  }

  insertTableColumn(
    tableIndex: number,
    colIndex: number,
    position: 'left' | 'right' = 'right'
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertDocTableColumnCommand.id, {
      unitId: this.getId(),
      tableIndex,
      colIndex,
      position,
    });
  }

  deleteTableColumn(tableIndex: number, colIndex: number): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocTableColumnCommand.id, {
      unitId: this.getId(),
      tableIndex,
      colIndex,
    });
  }

  mergeTableCells(
    tableIndex: number,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number
  ): boolean {
    return this._commandService.syncExecuteCommand(MergeDocTableCellsCommand.id, {
      unitId: this.getId(),
      tableIndex,
      startRow,
      startCol,
      endRow,
      endCol,
    });
  }

  splitTableCell(tableIndex: number, row: number, col: number): boolean {
    return this._commandService.syncExecuteCommand(SplitDocTableCellCommand.id, {
      unitId: this.getId(),
      tableIndex,
      row,
      col,
    });
  }

  // ---- v1.6.204 Wave 2: Word Dynamic Fields, Captions, Cross-References, Citations, Building Blocks, Mail Merge & Legacy IO ----

  insertDocField(
    fieldType: DocFieldType,
    instructionArgs?: string,
    offset?: number,
    context?: IDocFieldContext
  ): IDocFieldEntry | null {
    let fieldId = '';
    const ok = this._commandService.syncExecuteCommand(InsertDocFieldCommand.id, {
      unitId: this.getId(),
      fieldType,
      instructionArgs,
      offset,
      context,
      fieldIdOut: (id: string) => {
        fieldId = id;
      },
    });
    if (!ok) return null;
    return this.getDocFields().find((f) => f.id === fieldId) ?? null;
  }

  updateAllDocFields(context?: IDocFieldContext): boolean {
    return this._commandService.syncExecuteCommand(UpdateAllDocFieldsCommand.id, {
      unitId: this.getId(),
      context,
    });
  }

  getDocFields(): IDocFieldEntry[] {
    return listDocFields(this.save());
  }

  insertCaption(
    category: DocCaptionCategory,
    title: string,
    offset?: number
  ): IDocCaptionEntry | null {
    let captionId = '';
    const ok = this._commandService.syncExecuteCommand(InsertDocCaptionCommand.id, {
      unitId: this.getId(),
      category,
      title,
      offset,
      captionIdOut: (id: string) => {
        captionId = id;
      },
    });
    if (!ok) return null;
    return this.getCaptions().find((c) => c.id === captionId) ?? null;
  }

  getCaptions(): IDocCaptionEntry[] {
    return listDocCaptions(this.save());
  }

  insertCrossReference(
    targetBookmarkOrCaptionId: string,
    offset?: number
  ): IDocFieldEntry | null {
    let fieldId = '';
    const ok = this._commandService.syncExecuteCommand(InsertDocCrossReferenceCommand.id, {
      unitId: this.getId(),
      targetBookmarkOrCaptionId,
      offset,
      fieldIdOut: (id: string) => {
        fieldId = id;
      },
    });
    if (!ok) return null;
    return this.getDocFields().find((f) => f.id === fieldId) ?? null;
  }

  insertCitation(
    source: IDocCitationSource | IDocCitationSource[],
    offset?: number,
    options?: { style?: CitationStyle; page?: string | number }
  ): boolean {
    return this._commandService.syncExecuteCommand(InsertDocCitationCommand.id, {
      unitId: this.getId(),
      source,
      offset,
      style: options?.style,
      page: options?.page,
    });
  }

  getCitations(): IDocCitationSource[] {
    return listDocCitations(this.save());
  }

  getCitationStyle(): CitationStyle {
    return getDocCitationStyleFromSnapshot(this.save());
  }

  setCitationStyle(style: CitationStyle): boolean {
    return this._commandService.syncExecuteCommand(SetDocCitationStyleCommand.id, {
      unitId: this.getId(),
      style,
    });
  }

  refreshCitationsAndBibliography(style?: CitationStyle): boolean {
    return this._commandService.syncExecuteCommand(
      RefreshDocCitationsAndBibliographyCommand.id,
      {
        unitId: this.getId(),
        style,
      }
    );
  }

  insertBibliography(offset?: number, title?: string, style?: CitationStyle): boolean {
    return this._commandService.syncExecuteCommand(InsertDocBibliographyCommand.id, {
      unitId: this.getId(),
      offset,
      title,
      style,
    });
  }

  saveBuildingBlock(spec: IDocBuildingBlockSpec): IDocBuildingBlockEntry {
    return this._injector.get(IDocSdtService).saveBuildingBlock(this.getId(), spec);
  }

  insertBuildingBlock(blockId: string, offset?: number): boolean {
    return this._commandService.syncExecuteCommand(InsertDocBuildingBlockCommand.id, {
      unitId: this.getId(),
      blockId,
      offset,
    });
  }

  getBuildingBlocks(): IDocBuildingBlockEntry[] {
    return this._injector.get(IDocSdtService).getBuildingBlocks(this.getId());
  }

  removeBuildingBlock(blockId: string): boolean {
    return this._injector.get(IDocSdtService).removeBuildingBlock(this.getId(), blockId);
  }

  async runMailMergeBatch(
    records: Array<Record<string, unknown>>,
    format: DocMailMergeBatchFormat
  ): Promise<IDocMailMergeBatchResultItem[]> {
    const workingSnap = this.save();
    return runMailMergeBatchOnSnapshot(workingSnap, records, format);
  }

  importLegacyDocBytes(bytes: Uint8Array, title?: string): IDocumentData {
    const parsed = importLegacyDocBytes(bytes, title || this.getTitle() || '导入文档');
    if (parsed.body) {
      this._commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId: this.getId(),
        snapshot: parsed,
      });
    }
    return parsed;
  }

  importOdtBytes(bytes: Uint8Array): IDocumentData {
    const parsed = importOdtBytes(bytes, this.getId());
    if (parsed.body) {
      this._commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId: this.getId(),
        snapshot: parsed,
      });
    }
    return parsed;
  }

  async exportRtf(
    data?: Record<string, unknown>,
    options?: { target?: DocIoTarget }
  ): Promise<string> {
    const bytes = await this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'rtf',
      data,
      target: options?.target,
    });
    return new TextDecoder().decode(bytes);
  }

  async exportOdt(
    data?: Record<string, unknown>,
    options?: { target?: DocIoTarget }
  ): Promise<Uint8Array> {
    return this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'odt',
      data,
      target: options?.target,
    });
  }

  // ---- v1.6.204 Batch 3: Named Sub-Regions (`Area`/`Zone`) + Corner & Label Badges ----

  insertDocArea(spec: IDocInsertAreaSpec, offset?: number): IDocAreaRegion | null {
    let created: IDocAreaRegion | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocAreaCommand.id, {
      unitId: this.getId(),
      offset,
      spec,
      onResult: (area: IDocAreaRegion) => {
        created = area;
      },
    });
    if (!ok) return null;
    return created ?? this.getDocAreas().find((a) => a.id === spec.id || a.name === spec.name) ?? null;
  }

  getDocAreas(): IDocAreaRegion[] {
    return getDocAreasFromSnapshot(this.save());
  }

  getDocAreaValue(areaId: string): IDocAreaValueResult | null {
    return getDocAreaValueFromSnapshot(this.save(), areaId);
  }

  setDocAreaValue(areaId: string, newText: string): boolean {
    return this._commandService.syncExecuteCommand(SetDocAreaValueCommand.id, {
      unitId: this.getId(),
      areaId,
      newText,
    });
  }

  setDocAreaProperties(
    areaId: string,
    patch: Partial<Omit<IDocAreaRegion, 'id' | 'startParagraphIndex' | 'endParagraphIndex'>>
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocAreaPropertiesCommand.id, {
      unitId: this.getId(),
      areaId,
      patch,
    });
  }

  deleteDocArea(
    areaId: string,
    options?: { force?: boolean; keepContent?: boolean }
  ): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocAreaCommand.id, {
      unitId: this.getId(),
      areaId,
      force: options?.force,
      keepContent: options?.keepContent,
    });
  }

  isOffsetReadonlyByArea(offset: number, globalMode?: DocWorkMode): boolean {
    return isOffsetReadonlyByArea(this.save(), offset, globalMode ?? this.getMode());
  }

  setDocMainBadge(badge: IDocCornerBadge | null): boolean {
    return this._commandService.syncExecuteCommand(SetDocMainBadgeCommand.id, {
      unitId: this.getId(),
      badge,
    });
  }

  getDocMainBadge(): IDocCornerBadge | null {
    return getDocMainBadgeFromSnapshot(this.save());
  }

  setDocAreaBadge(areaId: string, badge: IDocCornerBadge | null): boolean {
    return this._commandService.syncExecuteCommand(SetDocAreaBadgeCommand.id, {
      unitId: this.getId(),
      areaId,
      badge,
    });
  }

  getDocAreaBadge(areaId: string): IDocCornerBadge | null {
    return getDocAreaBadgeFromSnapshot(this.save(), areaId);
  }

  insertDocLabelBadge(spec: IDocInsertLabelBadgeSpec, offset?: number): IDocLabelBadge | null {
    let created: IDocLabelBadge | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocLabelBadgeCommand.id, {
      unitId: this.getId(),
      offset,
      spec,
      onResult: (b: IDocLabelBadge) => {
        created = b;
      },
    });
    if (!ok) return null;
    return created;
  }

  getDocLabelBadges(): IDocLabelBadge[] {
    return getDocLabelBadgesFromSnapshot(this.save());
  }

  removeDocLabelBadge(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocLabelBadgeCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  // ---- v1.6.204 Batch 3: Declarative Control Cascade Engine ----

  setDocCascadeRules(rules: IDocCascadeRule[]): boolean {
    return this._commandService.syncExecuteCommand(SetDocCascadeRulesCommand.id, {
      unitId: this.getId(),
      rules,
    });
  }

  addDocCascadeRule(rule: IDocCascadeRule): boolean {
    return this._commandService.syncExecuteCommand(AddDocCascadeRuleCommand.id, {
      unitId: this.getId(),
      rule,
    });
  }

  removeDocCascadeRule(ruleId: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocCascadeRuleCommand.id, {
      unitId: this.getId(),
      ruleId,
    });
  }

  getDocCascadeRules(): IDocCascadeRule[] {
    return getDocCascadeRulesFromSnapshot(this.save());
  }

  evaluateDocCascadeRules(extraData?: Record<string, unknown>): IDocCascadeEvaluationResult {
    let out: IDocCascadeEvaluationResult | null = null;
    this._commandService.syncExecuteCommand(EvaluateDocCascadeRulesCommand.id, {
      unitId: this.getId(),
      extraData,
      onResult: (res: IDocCascadeEvaluationResult) => {
        out = res;
      },
    });
    return out ?? evaluateDocCascadeRules(this.save(), extraData);
  }

  // ---- v1.6.204 Batch 3: Styled Separators, Embed Blocks, Macros & Freehand Graffiti ----

  insertStyledSeparator(
    dashStyle: DocSeparatorDashStyle = 'single',
    color?: string,
    widthPt?: number,
    offset?: number
  ): IDocStyledSeparatorEntry | null {
    let created: IDocStyledSeparatorEntry | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertStyledSeparatorCommand.id, {
      unitId: this.getId(),
      dashStyle,
      color,
      widthPt,
      offset,
      onResult: (sep: IDocStyledSeparatorEntry) => {
        created = sep;
      },
    });
    if (!ok) return null;
    return created;
  }

  getStyledSeparators(): IDocStyledSeparatorEntry[] {
    return getStyledSeparatorsFromSnapshot(this.save());
  }

  insertDocEmbedBlock(
    spec: IDocInsertEmbedBlockSpec,
    offset?: number
  ): IDocEmbedBlock | null {
    let created: IDocEmbedBlock | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocEmbedBlockCommand.id, {
      unitId: this.getId(),
      offset,
      spec,
      onResult: (eb: IDocEmbedBlock) => {
        created = eb;
      },
    });
    if (!ok) return null;
    return created;
  }

  getDocEmbedBlocks(): IDocEmbedBlock[] {
    return getDocEmbedBlocksFromSnapshot(this.save());
  }

  removeDocEmbedBlock(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocEmbedBlockCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  registerDocMacro(name: string, resolverOrValue: DocMacroResolver): void {
    const key = normalizeMacroName(name);
    if (!key) return;
    registerDocMacro(key, resolverOrValue, this.getId());
    if (typeof resolverOrValue !== 'function') {
      const prev = this.getTemplateMetadata();
      this.setTemplateMetadata({
        ...prev,
        macros: {
          ...(prev.macros ?? {}),
          [key]: String(resolverOrValue),
        },
      });
    }
  }

  unregisterDocMacro(name: string): boolean {
    const key = normalizeMacroName(name);
    const removedRuntime = unregisterDocMacro(key, this.getId());
    const prev = this.getTemplateMetadata();
    if (prev.macros && Object.prototype.hasOwnProperty.call(prev.macros, key)) {
      const nextMacros = { ...prev.macros };
      delete nextMacros[key];
      this.setTemplateMetadata({
        ...prev,
        macros: nextMacros,
      });
      return true;
    }
    return removedRuntime;
  }

  applyDocMacros(extraMacros?: Record<string, DocMacroResolver>): number {
    let count = 0;
    this._commandService.syncExecuteCommand(ApplyDocMacrosCommand.id, {
      unitId: this.getId(),
      extraMacros,
      onResult: (n: number) => {
        count = n;
      },
    });
    return count;
  }

  addDocGraffitiStroke(spec: IDocAddGraffitiStrokeSpec): IDocGraffitiStroke | null {
    let created: IDocGraffitiStroke | null = null;
    const ok = this._commandService.syncExecuteCommand(AddDocGraffitiStrokeCommand.id, {
      unitId: this.getId(),
      spec,
      onResult: (stroke: IDocGraffitiStroke) => {
        created = stroke;
      },
    });
    if (!ok) return null;
    return created;
  }

  getDocGraffitiStrokes(pageIndex?: number): IDocGraffitiStroke[] {
    return getDocGraffitiStrokesFromSnapshot(this.save(), pageIndex);
  }

  clearDocGraffitiStrokes(pageIndex?: number): boolean {
    return this._commandService.syncExecuteCommand(ClearDocGraffitiStrokesCommand.id, {
      unitId: this.getId(),
      pageIndex,
    });
  }

  // ---- Round 1: Footnotes & Endnotes ----

  insertFootnote(text: string, offset?: number, id?: string): IDocNoteEntry | null {
    let created: IDocNoteEntry | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocFootnoteCommand.id, {
      unitId: this.getId(),
      text,
      offset,
      id,
      onResult: (note: IDocNoteEntry) => {
        created = note;
      },
    });
    if (!ok) return null;
    return created ?? this.getNotes('footnote').slice(-1)[0] ?? null;
  }

  insertEndnote(text: string, offset?: number, id?: string): IDocNoteEntry | null {
    let created: IDocNoteEntry | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocEndnoteCommand.id, {
      unitId: this.getId(),
      text,
      offset,
      id,
      onResult: (note: IDocNoteEntry) => {
        created = note;
      },
    });
    if (!ok) return null;
    return created ?? this.getNotes('endnote').slice(-1)[0] ?? null;
  }

  updateNote(noteId: string, text: string): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocNoteCommand.id, {
      unitId: this.getId(),
      noteId,
      text,
    });
  }

  deleteNote(noteId: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocNoteCommand.id, {
      unitId: this.getId(),
      noteId,
    });
  }

  getNotes(noteType?: DocNoteType): IDocNoteEntry[] {
    return listDocNotesFromSnapshot(this.save(), noteType);
  }

  setNoteSettings(noteType: DocNoteType, settings: Partial<IDocNoteSettings>): boolean {
    return this._commandService.syncExecuteCommand(SetDocNoteSettingsCommand.id, {
      unitId: this.getId(),
      noteType,
      settings,
    });
  }

  getNoteSettings(noteType: DocNoteType): IDocNoteSettings {
    return getDocNoteSettingsFromSnapshot(this.save(), noteType);
  }

  // ---- Round 1: Multi-Level Lists, TOC Remove, Column Update/Delete & Custom Properties ----

  insertDocList(
    spec?: IDocListInsertSpec & {
      offset?: number;
      items?: Array<{ text: string; level?: number; checked?: boolean; glyphType?: DocListGlyphType }>;
    }
  ): { listId: string; affectedParagraphIds: string[] } | null {
    let created: { listId: string; affectedParagraphIds: string[] } | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocListCommand.id, {
      unitId: this.getId(),
      ...(spec ?? {}),
      onResult: (res: { listId: string; affectedParagraphIds: string[] }) => {
        created = res;
      },
    });
    if (!ok) return null;
    return created;
  }

  setDocListGlyphType(
    listIdOrParagraphId: string,
    glyphType: DocListGlyphType,
    level?: number
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocListGlyphTypeCommand.id, {
      unitId: this.getId(),
      listIdOrParagraphId,
      glyphType,
      level,
    });
  }

  setDocListLevel(paragraphIdOrOffset: string | number, nestingLevel: number): boolean {
    return this._commandService.syncExecuteCommand(SetDocListLevelCommand.id, {
      unitId: this.getId(),
      paragraphIdOrOffset,
      nestingLevel,
    });
  }

  toggleDocListCheckbox(paragraphId: string, checked?: boolean): boolean {
    return this._commandService.syncExecuteCommand(ToggleDocListCheckboxCommand.id, {
      unitId: this.getId(),
      paragraphId,
      checked,
    });
  }

  getDocLists(): IDocListParagraphInfo[] {
    return getDocListsFromSnapshot(this.save());
  }

  removeTableOfContents(): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocTableOfContentsCommand.id, {
      unitId: this.getId(),
    });
  }

  updateColumnGroup(patch: Partial<IDocColumnGroupConfig>): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocColumnGroupCommand.id, {
      unitId: this.getId(),
      patch,
    });
  }

  deleteColumnGroup(): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocColumnGroupCommand.id, {
      unitId: this.getId(),
    });
  }

  setCustomProperties(
    customProperties: Record<string, string | number | boolean>,
    company?: string,
    title?: string
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocCustomPropertiesCommand.id, {
      unitId: this.getId(),
      customProperties,
      company,
      title,
    });
  }

  getCustomProperties(): {
    company?: string;
    customProperties: Record<string, string | number | boolean>;
  } {
    return getDocCustomPropertiesFromSnapshot(this.save());
  }

  // ---- Round 1: Bidirectional Markdown (`.md`) ----

  importMarkdown(markdown: string, title?: string): IDocumentData {
    const parsed = importMarkdownToDocData(markdown, title || this.getTitle() || '未命名文档');
    if (parsed.body) {
      this._commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
        unitId: this.getId(),
        snapshot: parsed,
      });
    }
    return parsed;
  }

  async exportMarkdown(
    data?: Record<string, unknown>,
    options?: { target?: DocIoTarget }
  ): Promise<string> {
    if (options?.target !== 'server') {
      return exportDocToMarkdown(this.save(), data);
    }
    const bytes = await this._injector.get(IDocIoService).exportDoc({
      unitId: this.getId(),
      snapshot: this.save(),
      format: 'md',
      data,
      target: options?.target,
    });
    return new TextDecoder().decode(bytes);
  }

  // ---- Round 1: Advanced SDT Validation Highlight & Tab Jump ----

  highlightInvalidControls(clear = false): boolean {
    return this._commandService.syncExecuteCommand(HighlightInvalidDocSdtCommand.id, {
      unitId: this.getId(),
      clear,
    });
  }

  jumpToControl(
    directionOrOptions?: 'next' | 'prev' | { direction?: 'next' | 'prev'; controlId?: string }
  ): boolean {
    const opts =
      typeof directionOrOptions === 'string'
        ? { direction: directionOrOptions }
        : (directionOrOptions ?? {});
    return this._commandService.syncExecuteCommand(JumpDocSdtControlCommand.id, {
      unitId: this.getId(),
      ...opts,
    });
  }

  // ---- Round 1: Bidi/RTL, Copy/Paste Policy, Table Presets/Slash/AutoFit, Orientation, WordTool, Macros & Visual Diff ----

  setTextDirection(
    direction: DocTextDirection,
    target?: {
      paragraphIds?: string[];
      startOffset?: number;
      endOffset?: number;
      tableIndex?: number;
      tableId?: string;
    }
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocTextDirectionCommand.id, {
      unitId: this.getId(),
      direction,
      ...(target ?? {}),
    });
  }

  setCopyPastePolicy(policy: Partial<IDocCopyPastePolicy>): boolean {
    return this._commandService.syncExecuteCommand(SetDocCopyPastePolicyCommand.id, {
      unitId: this.getId(),
      policy,
    });
  }

  getCopyPastePolicy(): IDocCopyPastePolicy {
    return getDocCopyPastePolicyFromSnapshot(this.save());
  }

  setTableBorderPreset(
    tableIndexOrId: number | string,
    preset: DocTableBorderPreset,
    color?: string,
    widthPt?: number
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocTableBorderPresetCommand.id, {
      unitId: this.getId(),
      tableIndexOrId,
      preset,
      color,
      widthPt,
    });
  }

  setTableCellProperties(
    tableIndexOrId: number | string,
    rowIndex: number,
    colIndex: number,
    properties: IDocTableCellProperties
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocTableCellPropertiesCommand.id, {
      unitId: this.getId(),
      tableIndexOrId,
      rowIndex,
      colIndex,
      properties,
    });
  }

  getTableCellProperties(
    tableId: string,
    rowIndex: number,
    colIndex: number
  ): IDocTableCellProperties | undefined {
    return getDocTableCellProperties(this.save(), tableId, rowIndex, colIndex);
  }

  autoFitTable(tableIndexOrId: number | string, mode: DocTableAutoFitMode = 'window'): boolean {
    return this._commandService.syncExecuteCommand(AutoFitDocTableCommand.id, {
      unitId: this.getId(),
      tableIndexOrId,
      mode,
    });
  }

  setSectionOrientation(
    orientation: DocPageOrientation,
    sectionKeyOrOffset?: string | number
  ): boolean {
    return this._commandService.syncExecuteCommand(SetDocSectionOrientationCommand.id, {
      unitId: this.getId(),
      orientation,
      sectionKeyOrOffset,
    });
  }

  cleanUpFormatting(options?: IDocCleanUpFormattingOptions): IDocCleanUpFormattingResult {
    let result: IDocCleanUpFormattingResult = {
      removedBlankParagraphs: 0,
      trimmedParagraphs: 0,
      indentedParagraphs: 0,
      normalizedPunctuationCount: 0,
    };
    this._commandService.syncExecuteCommand(CleanUpDocFormattingCommand.id, {
      unitId: this.getId(),
      options,
      onResult: (res: IDocCleanUpFormattingResult) => {
        result = res;
      },
    });
    return result;
  }

  startMacroRecording(name?: string): void {
    this._injector.get(IDocActionMacroService).startRecording(name);
  }

  stopMacroRecording(name?: string): IDocRecordedActionMacro {
    return this._injector.get(IDocActionMacroService).stopRecording(name);
  }

  async playActionMacro(macroIdOrName: string): Promise<number> {
    return this._injector.get(IDocActionMacroService).playMacro(macroIdOrName);
  }

  getActionMacros(): IDocRecordedActionMacro[] {
    return this._injector.get(IDocActionMacroService).getMacros();
  }

  exportActionMacros(): string {
    return this._injector.get(IDocActionMacroService).exportMacros();
  }

  importActionMacros(jsonOrList: string | IDocRecordedActionMacro[]): number {
    return this._injector.get(IDocActionMacroService).importMacros(jsonOrList);
  }

  compareWithSnapshot(
    baseSnapshot: IDocumentData | FEnterpriseDoc,
    options?: IDocVisualComparisonOptions
  ): IDocVisualComparisonResult | null {
    const base = baseSnapshot instanceof FEnterpriseDoc ? baseSnapshot.save() : baseSnapshot;
    let out: IDocVisualComparisonResult | null = null;
    const ok = this._commandService.syncExecuteCommand(CompareDocSnapshotsToTrackCommand.id, {
      unitId: this.getId(),
      baseSnapshot: base,
      options,
      onResult: (res: IDocVisualComparisonResult) => {
        out = res;
      },
    });
    if (!ok) return null;
    return out;
  }

  // ---- Round 3: Hyperlinks, Comments, Sub/Superscript, Extensibility, Print, Catalog Tree, Title & Events ----

  insertHyperlink(spec: IDocInsertHyperlinkSpec): string | null {
    let insertedId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocHyperlinkCommand.id, {
      unitId: this.getId(),
      spec,
      onInserted: (entry: IDocHyperlinkEntry) => {
        insertedId = entry.id;
      },
    });
    return ok ? insertedId : null;
  }

  updateHyperlink(idOrOffset: string | number, patch: IDocUpdateHyperlinkSpec): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocHyperlinkCommand.id, {
      unitId: this.getId(),
      idOrOffset,
      patch,
    });
  }

  cancelHyperlink(idOrOffset?: string | number): boolean {
    return this._commandService.syncExecuteCommand(CancelDocHyperlinkCommand.id, {
      unitId: this.getId(),
      idOrOffset,
    });
  }

  deleteHyperlink(idOrOffset?: string | number): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocHyperlinkCommand.id, {
      unitId: this.getId(),
      idOrOffset,
    });
  }

  getHyperlinks(): IDocHyperlinkEntry[] {
    return listDocHyperlinks(this.save());
  }

  addComment(
    specOrContent: IDocAddCommentSpec | string,
    author?: string,
    startOffset?: number,
    endOffset?: number
  ): string | null {
    const spec: IDocAddCommentSpec =
      typeof specOrContent === 'string'
        ? { content: specOrContent, author, startOffset, endOffset }
        : specOrContent;
    let addedId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(AddDocCommentCommand.id, {
      unitId: this.getId(),
      spec,
      onAdded: (cmt: IDocCommentThread) => {
        addedId = cmt.id;
      },
    });
    return ok ? addedId : null;
  }

  replyComment(
    commentId: string,
    specOrContent: IDocReplyCommentSpec | string,
    author?: string
  ): string | null {
    const spec: IDocReplyCommentSpec =
      typeof specOrContent === 'string' ? { content: specOrContent, author } : specOrContent;
    let replyId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(ReplyDocCommentCommand.id, {
      unitId: this.getId(),
      commentId,
      spec,
      onReplied: (rep: IDocCommentReply) => {
        replyId = rep.id;
      },
    });
    return ok ? replyId : null;
  }

  resolveComment(commentId: string, resolved = true): boolean {
    return this._commandService.syncExecuteCommand(ResolveDocCommentCommand.id, {
      unitId: this.getId(),
      commentId,
      resolved,
    });
  }

  deleteComment(commentId: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteDocCommentCommand.id, {
      unitId: this.getId(),
      commentId,
    });
  }

  getComments(): IDocCommentThread[] {
    return listDocCommentsFromSnapshot(this.save());
  }

  locateComment(commentId: string): boolean {
    const target = this.getComments().find((c) => c.id === commentId);
    if (!target) return false;
    try {
      const selService = this._injector.get(DocSelectionManagerService);
      const selParam = { unitId: this.getId(), subUnitId: this.getId() };
      const startOffset = target.startIndex;
      const endOffset = target.endIndex + 1;
      selService.replaceDocRanges([{ startOffset, endOffset }], selParam);
      if (selService.getActiveTextRange()?.startOffset !== startOffset) {
        selService.__TEST_ONLY_setCurrentSelection(selParam);
        selService.__TEST_ONLY_add([
          { startOffset, endOffset, collapsed: startOffset === endOffset, isActive: true } as any,
        ]);
      }
    } catch {
      // Headless environment without active canvas selection service
    }
    return true;
  }

  toggleSuperscript(startOffset?: number, endOffset?: number): boolean {
    return this._commandService.syncExecuteCommand(ToggleDocSuperscriptCommand.id, {
      unitId: this.getId(),
      startOffset,
      endOffset,
    });
  }

  toggleSubscript(startOffset?: number, endOffset?: number): boolean {
    return this._commandService.syncExecuteCommand(ToggleDocSubscriptCommand.id, {
      unitId: this.getId(),
      startOffset,
      endOffset,
    });
  }

  importHtml(html: string, title?: string): boolean {
    const parsed = importHtmlToDocData(html, title || this.getTitle() || '未命名文档');
    return this._commandService.syncExecuteCommand(ReplaceDocUnitSnapshotCommand.id, {
      unitId: this.getId(),
      snapshot: parsed,
    });
  }

  registerContextMenuList(items: IDocContextMenuItem[]): IDisposable {
    const reg = this._injector.get(IDocExtensionRegistryService);
    reg.setDocApiResolver((uid) => (uid === this.getId() ? this : null));
    return reg.registerContextMenuList(items);
  }

  registerShortcutList(shortcuts: IDocShortcutItem[]): IDisposable {
    const reg = this._injector.get(IDocExtensionRegistryService);
    reg.setDocApiResolver((uid) => (uid === this.getId() ? this : null));
    return reg.registerShortcutList(shortcuts);
  }

  getContextMenuList(ctx?: IDocContextMenuContext): IDocContextMenuItem[] {
    return this._injector.get(IDocExtensionRegistryService).getContextMenuList(ctx);
  }

  async print(options?: IDocPdfExportOptions): Promise<boolean> {
    const pdfBytes = await this.exportPdf(options);
    if (!pdfBytes || pdfBytes.byteLength < 10) return false;

    if (
      typeof document !== 'undefined' &&
      typeof URL !== 'undefined' &&
      typeof URL.createObjectURL === 'function'
    ) {
      try {
        const ab = pdfBytes.buffer.slice(
          pdfBytes.byteOffset,
          pdfBytes.byteOffset + pdfBytes.byteLength
        ) as ArrayBuffer;
        const blob = new Blob([ab], { type: 'application/pdf' });
        const blobUrl = URL.createObjectURL(blob);
        const iframe = document.createElement('iframe');
        iframe.style.position = 'fixed';
        iframe.style.right = '0';
        iframe.style.bottom = '0';
        iframe.style.width = '0';
        iframe.style.height = '0';
        iframe.style.border = '0';
        iframe.setAttribute('aria-hidden', 'true');
        let printed = false;
        const cleanup = () => {
          setTimeout(() => {
            try {
              iframe.remove();
            } catch {
              // ignore
            }
            try {
              URL.revokeObjectURL(blobUrl);
            } catch {
              // ignore
            }
          }, 1500);
        };
        iframe.onload = () => {
          if (printed) return;
          printed = true;
          try {
            iframe.contentWindow?.focus?.();
            iframe.contentWindow?.print?.();
          } catch {
            // Headless / sandboxed iframe fallback
          }
          cleanup();
        };
        document.body.appendChild(iframe);
        iframe.src = blobUrl;
        // Fallback cleanup if environment never fires iframe onload for PDF blobs (e.g. jsdom)
        setTimeout(() => {
          if (!printed) {
            printed = true;
            try {
              iframe.contentWindow?.print?.();
            } catch {
              // ignore
            }
            cleanup();
          }
        }, 300);
      } catch {
        // Clean headless fallback when Blob URL / iframe APIs are unavailable
      }
    }

    return true;
  }

  getCatalogTree(): IDocCatalogItem[] {
    return extractDocCatalogTree(this.save());
  }

  locateCatalog(idOrParagraphId: string): boolean {
    const target = this.getCatalog().find(
      (c) =>
        c.id === idOrParagraphId ||
        c.paragraphId === idOrParagraphId ||
        c.title === idOrParagraphId
    );
    if (!target) return false;
    try {
      const selService = this._injector.get(DocSelectionManagerService);
      const selParam = { unitId: this.getId(), subUnitId: this.getId() };
      const startOffset = target.startIndex;
      selService.replaceDocRanges([{ startOffset, endOffset: startOffset }], selParam);
      if (selService.getActiveTextRange()?.startOffset !== startOffset) {
        selService.__TEST_ONLY_setCurrentSelection(selParam);
        selService.__TEST_ONLY_add([
          { startOffset, endOffset: startOffset, collapsed: true, isActive: true } as any,
        ]);
      }
    } catch {
      // Headless environment without active canvas selection service
    }
    return true;
  }

  getReadabilityStatistics(): IDocReadabilityStatistics {
    return getReadabilityStatistics(this.save());
  }

  insertTitle(spec: IDocInsertTitleSpec): string | null {
    let insertedId: string | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocTitleCommand.id, {
      unitId: this.getId(),
      spec,
      onInserted: (entry: IDocTitleEntry) => {
        insertedId = entry.id;
      },
    });
    return ok ? insertedId : null;
  }

  setTitleProperties(idOrConceptId: string, patch: Partial<IDocTitleProperties>): boolean {
    return this._commandService.syncExecuteCommand(SetDocTitlePropertiesCommand.id, {
      unitId: this.getId(),
      idOrConceptId,
      patch,
    });
  }

  getTitleValue(conceptId: string): string | null {
    return getDocTitleValueFromSnapshot(this.save(), conceptId);
  }

  getTitles(): IDocTitleEntry[] {
    return getDocTitleEntriesFromSnapshot(this.save());
  }

  onBeforeSave(
    cb: (ev: IDocBeforeSaveEvent) => void | boolean | Promise<void | boolean>
  ): IDisposable {
    return this._injector.get(IDocIoService).onBeforeSave(cb, this.getId());
  }

  onSaved(cb: (ev: IDocSavedEvent) => void): IDisposable {
    return this._injector.get(IDocIoService).onSaved(cb, this.getId());
  }

  onControlChange(cb: (ev: IDocControlChangeEvent) => void): IDisposable {
    const unitId = this.getId();
    const sub = this._injector.get(IDocSdtService).controlChange$.subscribe((ev) => {
      if (!ev.unitId || ev.unitId === unitId) {
        cb(ev);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onControlValueChange(cb: (ev: IDocControlValueChangeEvent) => void): IDisposable {
    const unitId = this.getId();
    const sub = this._injector.get(IDocSdtService).controlValueChange$.subscribe((ev) => {
      if (ev.unitId === unitId) {
        cb(ev);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onModeChange(cb: (ev: IDocModeChangeEvent) => void): IDisposable {
    const unitId = this.getId();
    const sub = this._injector.get(IDocSdtService).modeChange$.subscribe((ev) => {
      if (ev.unitId === unitId) {
        cb(ev);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  onContentChange(cb: (ev: IDocContentChangeEvent) => void): IDisposable {
    const unitId = this.getId();
    const sub = this._injector.get(IDocSdtService).contentChange$.subscribe((ev) => {
      if (ev.unitId === unitId) {
        cb(ev);
      }
    });
    return { dispose: () => sub.unsubscribe() };
  }

  // ---- Wave 1B: First-Class `FDocumentFormula` & Cross-Unit Live Formulas + Term Index (`XE` / `INDEX`) ----

  insertLiveFormula(
    expression: string,
    options?: IDocInsertLiveFormulaOptions
  ): FDocumentFormula | null {
    const id = options?.id || `lfml_${generateRandomId(6)}`;
    const mergedExternalCtx = mergeLiveUniverSheetsIntoExternalContext(this._injector, {
      ...(options?.externalContext ?? {}),
      ...(options?.externalUnits ? { externalUnits: options.externalUnits } : {}),
      ...(options?.variables ? { variables: options.variables } : {}),
    });
    let insertedId = id;
    const ok = this._commandService.syncExecuteCommand(InsertDocLiveFormulaCommand.id, {
      unitId: this.getId(),
      expression,
      options: {
        ...(options ?? {}),
        id,
        externalContext: mergedExternalCtx,
      },
      onInserted: (entry: IDocInlineFormula) => {
        insertedId = entry.id;
      },
    });
    if (!ok) return null;
    return new FDocumentFormula(insertedId, this._docModel, this._injector, this._commandService);
  }

  getLiveFormulas(): FDocumentFormula[] {
    return listDocInlineFormulas(this.save()).map(
      (f) => new FDocumentFormula(f.id, this._docModel, this._injector, this._commandService)
    );
  }

  getLiveFormulaById(id: string): FDocumentFormula | null {
    const hit = listDocInlineFormulas(this.save()).find((f) => f.id === id);
    if (!hit) return null;
    return new FDocumentFormula(hit.id, this._docModel, this._injector, this._commandService);
  }

  recalculateAllLiveFormulas(
    externalContext?: IDocFormulaExternalContext | Record<string, unknown>
  ): boolean {
    const mergedCtx = mergeLiveUniverSheetsIntoExternalContext(this._injector, externalContext);
    return this._commandService.syncExecuteCommand(RecalculateAllDocLiveFormulasCommand.id, {
      unitId: this.getId(),
      externalContext: mergedCtx,
    });
  }

  markIndexEntry(spec: IDocMarkIndexEntrySpec): IDocIndexEntry | null {
    let marked: IDocIndexEntry | null = null;
    const ok = this._commandService.syncExecuteCommand(MarkDocIndexEntryCommand.id, {
      unitId: this.getId(),
      spec,
      onMarked: (entry: IDocIndexEntry) => {
        marked = entry;
      },
    });
    if (!ok) return null;
    return marked ?? this.listIndexEntries().slice(-1)[0] ?? null;
  }

  listIndexEntries(): IDocIndexEntry[] {
    return listDocIndexEntries(this.save());
  }

  insertTermIndex(options?: IDocTermIndexOptions): IDocTermIndexBlock | null {
    let created: IDocTermIndexBlock | null = null;
    const ok = this._commandService.syncExecuteCommand(InsertDocTermIndexCommand.id, {
      unitId: this.getId(),
      options,
      onInserted: (blk: IDocTermIndexBlock) => {
        created = blk;
      },
    });
    if (!ok) return null;
    return created ?? this.getTemplateMetadata().termIndexConfig ?? null;
  }

  refreshTermIndex(): boolean {
    return this._commandService.syncExecuteCommand(RefreshDocTermIndexCommand.id, {
      unitId: this.getId(),
    });
  }

  // ---- Table of Authorities (`TA` / `TOA`) ----

  markAuthorityCitation(options: IDocMarkAuthorityCitationOptions): IDocAuthorityCitation {
    if (!options?.shortCitation?.trim()) {
      throw new Error('shortCitation must not be empty.');
    }
    let marked: IDocAuthorityCitation | null = null;
    const ok = this._commandService.syncExecuteCommand(MarkDocAuthorityCitationCommand.id, {
      unitId: this.getId(),
      options,
      onMarked: (entry: IDocAuthorityCitation) => {
        marked = entry;
      },
    });
    if (!ok) {
      throw new Error('Failed to mark authority citation.');
    }
    return marked ?? this.getAuthorityCitations().slice(-1)[0]!;
  }

  getAuthorityCitations(): IDocAuthorityCitation[] {
    return listDocAuthorityCitations(this.save());
  }

  removeAuthorityCitation(id: string): boolean {
    return this._commandService.syncExecuteCommand(RemoveDocAuthorityCitationCommand.id, {
      unitId: this.getId(),
      id,
    });
  }

  insertTableOfAuthorities(options?: IDocInsertTableOfAuthoritiesOptions): boolean {
    return this._commandService.syncExecuteCommand(InsertDocTableOfAuthoritiesCommand.id, {
      unitId: this.getId(),
      options,
    });
  }

  updateTableOfAuthorities(): boolean {
    return this._commandService.syncExecuteCommand(UpdateDocTableOfAuthoritiesCommand.id, {
      unitId: this.getId(),
    });
  }

  asEnterpriseDoc(): FEnterpriseDoc {
    return this;
  }

  // ---- Structured Block, Table & Permission Facade Entities ----

  getCalloutEntities(): FDocumentCallout[] {
    return listDocCallouts(this.save()).map(
      (c) => new FDocumentCallout(c.id, this._docModel, this._commandService)
    );
  }

  getQuoteEntities(): FDocumentQuote[] {
    return listDocQuotes(this.save()).map(
      (q) => new FDocumentQuote(q.id, this._docModel, this._commandService)
    );
  }

  getCodeBlockEntities(): FDocumentCode[] {
    return listDocCodeBlocks(this.save()).map(
      (cb) => new FDocumentCode(cb.id, this._docModel, this._commandService)
    );
  }

  getChartEntities(): FDocumentChart[] {
    return listLiveDocCharts(this.save()).map(
      (c) => new FDocumentChart(c.id, this._docModel, this._commandService)
    );
  }

  getLatexEntities(): FDocumentLatex[] {
    return listLiveLatexFormulas(this.save()).map(
      (f) => new FDocumentLatex(f.id, this._docModel, this._commandService)
    );
  }

  getColumnGroupEntity(): FDocumentColumnGroup | null {
    const cfg = getColumnGroupConfigFromSnapshot(this.save());
    if (!cfg) return null;
    return new FDocumentColumnGroup(
      `${this.getId()}_column_group`,
      this._docModel,
      this._commandService
    );
  }

  getColumnGroupEntities(): FDocumentColumnGroup[] {
    const entity = this.getColumnGroupEntity();
    return entity ? [entity] : [];
  }

  getTableEntities(): FDocumentTable[] {
    return listDocTables(this.save()).map(
      (t, idx) => new FDocumentTable(t.tableId, idx, this._docModel, this._commandService)
    );
  }

  getPermission(): FDocumentPermission {
    return new FDocumentPermission(this._docModel, this._injector, this._commandService);
  }

  getObjectPermission(objectId: string): FDocumentObjectPermission {
    return new FDocumentObjectPermission(
      objectId,
      this._docModel,
      this._injector,
      this._commandService
    );
  }
}

export {
  FDocumentCallout,
  FDocumentChart,
  FDocumentCode,
  FDocumentColumnGroup,
  FDocumentFormula,
  FDocumentLatex,
  FDocumentObjectPermission,
  FDocumentPermission,
  FDocumentQuote,
  FDocumentTable,
  FDocumentTableCell,
  FEnterpriseDoc as FDocumentExtMixin,
  FEnterpriseDoc as FEnterpriseDocument,
};
