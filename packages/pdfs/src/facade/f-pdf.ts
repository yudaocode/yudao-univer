import { ICommandService, Inject, Injector } from '@univerjs/core';
import {
  AddPdfElementCommand,
  AddPdfPageCommand,
  DeleteSelectedPdfElementsCommand,
  DistributeSelectedPdfElementsCommand,
  exportBatchPdfBytes,
  exportCalibrationGridPdfBytes,
  exportPdfBytes,
  exportSignedPdfWithAuditSeal,
  extractAcroFormValuesFromPdfBytes,
  extractPdfFormValues,
  fillPdfFormValues,
  fromPdfmeTemplate,
  ImportPdfSourceCommand,
  type IPdfAuditSealOptions,
  type IPdfAuditVerificationResult,
  type IPdfDocument,
  type IPdfExportOptions,
  type IPdfImportOutcome,
  type IPdfIoCapabilities,
  IPdfIoService,
  type IPdfmeTemplate,
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPageSize,
  IPdfSelectionService,
  type IPdfSignedAuditResult,
  type IPdfUnitData,
  type IPdfVariableValidationResult,
  type IPdfVersionSnapshot,
  type ISilentPrintOptions,
  type ISilentPrintResult,
  type PdfDistributeDirection,
  type PdfElementType,
  type PdfInteractionMode,
  type PdfIoTarget,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
  RestorePdfVersionCommand,
  SetPdfPageSizeCommand,
  toPdfmeTemplate,
  UpdatePdfElementsCommand,
  validatePdfTemplateVariables,
  verifyPdfAuditSeal,
} from '@yudao/univer-pdfs';

export class FPdf {
  constructor(
    private readonly _pdfModel: PdfUnitModel,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService
  ) {}

  getId(): string {
    return this._pdfModel.getUnitId();
  }

  getName(): string {
    return this._pdfModel.getName();
  }

  setName(name: string): void {
    this._pdfModel.setName(name);
  }

  /**
   * Returns immutable document structure baseline (`pages`, `pageOrder`, `pageSize`).
   */
  getDocument(): IPdfDocument {
    return this._pdfModel.getDocument();
  }

  /**
   * Compiles and returns the complete `IPdfUnitData` snapshot (baseline + durable `editState`).
   */
  save(): IPdfUnitData {
    return this._pdfModel.save();
  }

  /**
   * Triggers the configured `IPdfIoAdapter.onSave` hook to persist the snapshot to a backend host.
   * Returns `true` if a host save hook was executed, or `false` if none was configured.
   */
  async saveToHost(): Promise<boolean> {
    return this._injector.get(IPdfIoService).saveToHost({
      unitId: this.getId(),
      snapshot: this.save(),
    });
  }

  getActivePageId(): string | null {
    return this._injector.get(IPdfSelectionService).getActivePageId();
  }

  setActivePage(pageId: string): void {
    this._injector.get(IPdfSelectionService).setActivePage(pageId);
  }

  setPageSize(pageSize: IPdfPageSize): boolean {
    return this._commandService.syncExecuteCommand(SetPdfPageSizeCommand.id, {
      unitId: this.getId(),
      pageSize,
    });
  }

  addPage(page?: Partial<IPdfPage>): boolean {
    return this._commandService.syncExecuteCommand(AddPdfPageCommand.id, {
      unitId: this.getId(),
      page,
    });
  }

  addElement(elementType: PdfElementType, element?: Partial<IPdfPageElement>, pageId?: string): boolean {
    return this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this.getId(),
      pageId,
      elementType,
      element,
    });
  }

  updateElement(elementId: string, patch: Partial<IPdfPageElement>, pageId?: string): boolean {
    return this._commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
      unitId: this.getId(),
      pageId,
      updates: [{ id: elementId, patch }],
    });
  }

  deleteElements(elementIds: string[], pageId?: string): boolean {
    return this._commandService.syncExecuteCommand(DeleteSelectedPdfElementsCommand.id, {
      unitId: this.getId(),
      pageId,
      elementIds,
    });
  }

  /**
   * Distributes 3+ selected (or explicitly listed) unlocked elements with equal spacing
   * along the `'horizontal'` or `'vertical'` axis (Undo/Redo-safe).
   */
  distributeElements(direction: PdfDistributeDirection, elementIds?: string[], pageId?: string): boolean {
    return this._commandService.syncExecuteCommand(DistributeSelectedPdfElementsCommand.id, {
      unitId: this.getId(),
      pageId,
      direction,
      elementIds,
    });
  }

  /**
   * Generates a `1mm / 5mm / 10mm` millimeter calibration ruler & crosshair test-sheet PDF
   * matching this document's paper size (or an explicit `pageSize` override).
   */
  async exportCalibrationGridPdf(pageSize?: IPdfPageSize): Promise<Uint8Array> {
    return exportCalibrationGridPdfBytes(pageSize ?? this.getDocument().pageSize);
  }

  /**
   * Exports a tamper-evident PDF binary embedded with a deterministic SHA-256 cryptographic audit seal.
   */
  async exportSignedPdf(
    sealOptions: IPdfAuditSealOptions,
    data?: Record<string, unknown>
  ): Promise<IPdfSignedAuditResult> {
    return exportSignedPdfWithAuditSeal(this.save(), data, sealOptions);
  }

  /**
   * Verifies the SHA-256 cryptographic audit seal and page content stream integrity of a signed PDF binary.
   */
  async verifySignedPdf(pdfBytes: Uint8Array): Promise<IPdfAuditVerificationResult> {
    return verifyPdfAuditSeal(pdfBytes);
  }

  /**
   * Validates required template variables across all pages of this PDF document against `data`.
   */
  validateVariables(data?: Record<string, unknown>): IPdfVariableValidationResult {
    return validatePdfTemplateVariables(this.save(), data);
  }

  loadSnapshot(snapshot: IPdfUnitData): boolean {
    return this._commandService.syncExecuteCommand(ReplacePdfSnapshotCommand.id, {
      unitId: this.getId(),
      snapshot,
    });
  }

  getIoCapabilities(): IPdfIoCapabilities {
    return this._injector.get(IPdfIoService).getIoCapabilities();
  }

  async importPdfFile(
    file: File,
    options?: { target?: PdfIoTarget }
  ): Promise<IPdfImportOutcome> {
    const ioService = this._injector.get(IPdfIoService);
    const outcome = await ioService.importPdf(file, {
      unitId: this.getId(),
      snapshot: this.save(),
      target: options?.target,
    });

    if (outcome.mode === 'snapshot') {
      this.loadSnapshot(outcome.snapshot);
    } else {
      this._commandService.syncExecuteCommand(ImportPdfSourceCommand.id, {
        unitId: this.getId(),
        sourceDocumentRef: outcome.sourceDocumentRef,
        pageSizes: outcome.pageSizes,
      });
    }
    return outcome;
  }

  /**
   * Generates standard PDF binary bytes (`Uint8Array`) with optional dynamic dataset data and export options.
   * Supports explicit per-operation `options.target` (`'browser' | 'server' | 'auto'`) without mutating adapter state.
   */
  async exportPdf(
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget } & IPdfExportOptions
  ): Promise<Uint8Array> {
    return this._injector.get(IPdfIoService).exportPdf({
      unitId: this.getId(),
      snapshot: this.save(),
      data,
      options,
      target: options?.target,
    });
  }

  /**
   * Exports standard PDF bytes with interactive `AcroForm` widgets (`PDFTextField`, `PDFCheckBox`,
   * `PDFRadioGroup`, `PDFDropdown`) enabled.
   */
  async exportInteractiveFormPdf(
    data?: Record<string, unknown>,
    options?: Omit<IPdfExportOptions, 'interactiveForm'>
  ): Promise<Uint8Array> {
    return exportPdfBytes(this.save(), data, {
      ...options,
      interactiveForm: true,
    });
  }

  /**
   * Extracts user-filled `AcroForm` field values from an interactive PDF binary and populates them
   * into the current `FPdf` document snapshot (undoable).
   */
  async importAcroFormValues(pdfBytes: Uint8Array): Promise<Record<string, string | boolean>> {
    const values = await extractAcroFormValuesFromPdfBytes(pdfBytes);
    if (Object.keys(values).length > 0) {
      this.fillFormValues(values);
    }
    return values;
  }

  /**
   * Dispatches silent hardware printing via the configured `IPdfIoAdapter.onSilentPrint` bridge
   * (e.g. Lodop / QZ-Tray / Yudao Print Agent). Throws `PdfIoTargetError` if unconfigured.
   */
  async silentPrint(options?: ISilentPrintOptions): Promise<ISilentPrintResult> {
    return this._injector.get(IPdfIoService).silentPrint({
      unitId: this.getId(),
      snapshot: this.save(),
      options,
    });
  }

  /**
   * Generates a millimeter-aligned receipt/waybill/voucher template from a natural-language prompt
   * via `IPdfAiCopilotAdapter` (or built-in smart millimeter layout engine) and applies it to this document.
   */
  async generateTemplateByAi(prompt: string): Promise<IPdfUnitData> {
    const generated = await this._injector.get(IPdfIoService).generateTemplateByAi(prompt);
    const nextSnapshot: IPdfUnitData = {
      ...generated,
      id: this.getId(),
    };
    this.loadSnapshot(nextSnapshot);
    return this.save();
  }

  toPdfmeTemplate(): IPdfmeTemplate {
    return toPdfmeTemplate(this.save());
  }

  loadPdfmeTemplate(template: IPdfmeTemplate): boolean {
    const snapshot = fromPdfmeTemplate(template, { id: this.getId(), name: this.getName() });
    return this.loadSnapshot(snapshot);
  }

  getInteractionMode(): PdfInteractionMode {
    return this._injector.get(IPdfSelectionService).getInteractionMode();
  }

  setInteractionMode(mode: PdfInteractionMode): void {
    this._injector.get(IPdfSelectionService).setInteractionMode(mode);
  }

  getFormValues(): Record<string, string | boolean> {
    return extractPdfFormValues(this.save());
  }

  fillFormValues(values: Record<string, unknown>): boolean {
    const filled = fillPdfFormValues(this.save(), values);
    return this.loadSnapshot(filled);
  }

  async exportBatchPdf(
    records: Array<Record<string, unknown>>,
    options?: IPdfExportOptions
  ): Promise<Uint8Array> {
    return exportBatchPdfBytes(this.save(), records, options);
  }

  saveVersion(label?: string): IPdfVersionSnapshot | null {
    return this._injector.get(IPdfSelectionService).saveVersionSnapshot(this.getId(), label);
  }

  getVersions(): IPdfVersionSnapshot[] {
    return this._injector.get(IPdfSelectionService).listVersionSnapshots(this.getId());
  }

  restoreVersion(versionId: string): boolean {
    return this._commandService.syncExecuteCommand(RestorePdfVersionCommand.id, {
      unitId: this.getId(),
      versionId,
    });
  }
}

export { FPdf as FPdfDocument };
