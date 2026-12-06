import {
  CanceledError,
  generateRandomId,
  ICommandService,
  Inject,
  Injector,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { FBase } from '@univerjs/core/facade';
import { PDFDocument } from 'pdf-lib';
import {
  AddPdfElementCommand,
  AddPdfLayerCommand,
  AddPdfPageCommand,
  applyOcrToUnitPage,
  AssignPdfElementLayerCommand,
  AutoDetectPdfFormFieldsCommand,
  autoFixPdfAccessibilityUnit,
  buildPdfReadingOrderTree,
  comparePdfUnits,
  convertPdfBytesToDocxBytes,
  convertPdfUnitToCsv,
  convertPdfUnitToDocxBytes,
  convertPdfUnitToPptxBytes,
  convertPdfUnitToXlsxBytes,
  createPdfAbortError,
  DeleteSelectedPdfElementsCommand,
  DistributeSelectedPdfElementsCommand,
  exportBatchPdfBytes,
  exportCalibrationGridPdfBytes,
  exportFormDataToFdf,
  exportFormDataToXfdf,
  exportPdfBytes,
  exportPdfToDocxSnapshot,
  exportPdfToWorkbookSnapshot,
  exportSignedPdfWithAuditSeal,
  extractAcroFormValuesFromPdfBytes,
  extractNativeTextSpansFromPdfBytes,
  extractPdfFormValues,
  fillPdfFormValues,
  FindAndReplacePdfTextCommand,
  fromPdfmeTemplate,
  importAcroFormPdfToUnit,
  importFormDataFromFdf,
  importFormDataFromXfdf,
  ImportPdfSourceCommand,
  inspectPdfAccessibility,
  type IPdfAccessibilityReport,
  type IPdfAnnotationElement,
  type IPdfAnnotationReply,
  type IPdfAttachment,
  type IPdfAuditSealOptions,
  type IPdfAuditVerificationResult,
  type IPdfAutoFixAccessibilityOptions,
  type IPdfBatesConfig,
  type IPdfBookmarkItem,
  type IPdfComparisonResult,
  type IPdfCropBox,
  type IPdfDocument,
  type IPdfDocumentData,
  type IPdfDocxDocumentSnapshot,
  type IPdfExportOptions,
  type IPdfFormValidationResult,
  type IPdfHeaderFooterConfig,
  type IPdfImportOutcome,
  type IPdfIoCapabilities,
  IPdfIoService,
  type IPdfLayer,
  type IPdfmeTemplate,
  type IPdfNativeTextSpan,
  type IPdfOcrAdapter,
  type IPdfOcrRecognizedBlock,
  type IPdfOptimizeUnitOptions,
  type IPdfPage,
  type IPdfPageElement,
  type IPdfPageSize,
  type IPdfSanitizeBytesOptions,
  type IPdfSanitizeOptions,
  type IPdfSanitizeReport,
  type IPdfSecurityPermissions,
  IPdfSelectionService,
  type IPdfSignedAuditResult,
  type IPdfSignerInfo,
  type IPdfStructureTagNode,
  type IPdfTextStyle,
  type IPdfToXlsxOptions,
  type IPdfUnitData,
  type IPdfUnitSignatureVerificationResult,
  type IPdfVariableValidationResult,
  type IPdfVersionSnapshot,
  type IPdfWatermarkConfig,
  type IPdfWorkbookSnapshot,
  type ISilentPrintOptions,
  type ISilentPrintResult,
  optimizePdfUnit,
  type PdfAnnotationStatus,
  type PdfDistributeDirection,
  PdfElementType,
  type PdfInteractionMode,
  type PdfIoTarget,
  type PdfPageRotation,
  type PdfUnitModel,
  recalculatePdfFormFields,
  RemovePdfLayerCommand,
  ReorderPdfPagesCommand,
  ReplacePdfNativeTextCommand,
  ReplacePdfSnapshotCommand,
  RestorePdfVersionCommand,
  RotatePdfPageCommand,
  sanitizePdfBytes,
  sanitizePdfUnit,
  SetPdfAttachmentsCommand,
  SetPdfBatesConfigCommand,
  SetPdfBookmarksCommand,
  SetPdfHeaderFooterConfigCommand,
  SetPdfNativeTextSpansCommand,
  SetPdfPageCropBoxCommand,
  SetPdfPageSizeCommand,
  SetPdfWatermarkConfigCommand,
  signPdfUnitWithDigest,
  splitPdfBytes,
  toPdfmeTemplate,
  UpdatePdfElementsCommand,
  UpdatePdfLayerCommand,
  UpdatePdfUnitPropsCommand,
  validatePdfFormFields,
  validatePdfTemplateSchema,
  validatePdfTemplateVariables,
  verifyPdfAuditSeal,
  verifyPdfUnitSignature,
  collectPdfInputContractHints,
  detectCJKInPdfTemplate,
  diagnosePdfFonts,
  importPdfSource,
  mergePdfBytes,
  type IDiagnosePdfFontsOptions,
  type IPdfFieldContractHint,
  type IPdfFontDiagnosisReport,
  type IPdfPortfolioFileEntry,
  type IPdfPortfolioOptions,
  type IPdfPreflightOptions,
  type IPdfPreflightReport,
  type IPdfPrintProductionOptions,
  type IPdfTemplateSchemaValidationResult,
  type ITemplateCjkReport,
  type IValidatePdfTemplateSchemaOptions,
  applyPdfPrintBoxesAndPdfX,
  createPdfPortfolioBytes,
  inspectPdfPreflight,
} from '@yudaocode/univer-pdfs';
import { FPdfPage } from './f-pdf-page';

export interface IFPdfHealthDiagnosisReport {
  healthy: boolean;
  schema: IPdfTemplateSchemaValidationResult;
  fonts: IPdfFontDiagnosisReport;
  variables: IPdfVariableValidationResult;
  cjk: ITemplateCjkReport;
  contractHints: IPdfFieldContractHint[];
}

function bytesToBase64Safe(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function base64OrDataUriToBytesSafe(input: string): { bytes: Uint8Array; dataUri: string } {
  const commaIdx = input.indexOf(',');
  const b64 = (commaIdx >= 0 ? input.slice(commaIdx + 1) : input).trim();
  const dataUri = input.startsWith('data:') ? input : `data:application/pdf;base64,${b64}`;
  if (typeof Buffer !== 'undefined') {
    return { bytes: new Uint8Array(Buffer.from(b64, 'base64')), dataUri };
  }
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return { bytes, dataUri };
}

export class FPdf extends FBase {
  constructor(
    private readonly _pdfModel: PdfUnitModel,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService
  ) {
    super();
  }

  getId(): string {
    return this._pdfModel.getUnitId();
  }

  getModel(): PdfUnitModel {
    return this._pdfModel;
  }

  getName(): string {
    return this._pdfModel.getName();
  }

  setName(name: string): void {
    this._commandService.syncExecuteCommand(UpdatePdfUnitPropsCommand.id, {
      unitId: this.getId(),
      patch: { name },
    });
  }

  /**
   * Returns immutable document structure baseline (`pages`, `pageOrder`, `pageSize`).
   */
  getDocument(): IPdfDocument {
    return this._pdfModel.getDocument();
  }

  /**
   * Returns object-oriented `FPdfPage` facades for every page in `pageOrder`.
   */
  getPages(): FPdfPage[] {
    return this._pdfModel
      .getPageOrder()
      .map((pageId) => new FPdfPage(this._pdfModel, this._commandService, pageId));
  }

  /**
   * Returns the `FPdfPage` facade matching `pageId`, or `null` if not found.
   */
  getPageById(pageId: string): FPdfPage | null {
    if (!this._pdfModel.getPage(pageId)) return null;
    return new FPdfPage(this._pdfModel, this._commandService, pageId);
  }

  /**
   * Returns the `FPdfPage` facade at 0-based `index`, or `null` if out of range.
   */
  getPageByIndex(index: number): FPdfPage | null {
    const order = this._pdfModel.getPageOrder();
    if (index < 0 || index >= order.length) return null;
    return new FPdfPage(this._pdfModel, this._commandService, order[index]);
  }

  /**
   * Inserts a new page at 0-based `index` (or at the end when omitted) via `ICommandService`
   * and returns its `FPdfPage` facade.
   */
  insertPage(index?: number, page?: Partial<IPdfPage>): FPdfPage {
    const currentOrder = this._pdfModel.getPageOrder();
    const targetIndex =
      index === undefined ? currentOrder.length : index;
    if (!Number.isInteger(targetIndex) || targetIndex < 0 || targetIndex > currentOrder.length) {
      throw new RangeError(
        `[UniverPdfs] Page insert index ${String(index)} is out of bounds (0..${currentOrder.length}).`
      );
    }

    let createdPageId = '';
    this._commandService.syncExecuteCommand(AddPdfPageCommand.id, {
      unitId: this.getId(),
      index: targetIndex,
      page,
      onCreated: (created: IPdfPage | string) => {
        createdPageId = typeof created === 'string' ? created : created.id;
      },
    });
    if (!createdPageId) {
      const order = this._pdfModel.getPageOrder();
      createdPageId = order[targetIndex] ?? order[order.length - 1];
    }
    return new FPdfPage(this._pdfModel, this._commandService, createdPageId);
  }

  private _isUnitMounted(): boolean {
    if (this._disposed) return false;
    if (this._injector.has(IUniverInstanceService)) {
      const instanceSvc = this._injector.get(IUniverInstanceService);
      return Boolean(instanceSvc.getUnit(this.getId(), UniverInstanceType.UNIVER_PDF));
    }
    return true;
  }

  /**
   * Appends pages from another `IPdfUnitData` snapshot synchronously (Undo/Redo-safe),
   * returning the newly appended `FPdfPage[]` instances (or `false` if this PDF unit is disposed).
   * Can also be `await`-ed seamlessly.
   */
  appendPdf(source: IPdfUnitData): FPdfPage[];
  /**
   * Appends pages from another PDF binary (`Uint8Array`, `ArrayBuffer`, `Blob`, Base64/Data URI)
   * or another `IPdfUnitData` snapshot onto the end of this document (Undo/Redo-safe),
   * returning the newly appended `FPdfPage[]` instances.
   */
  appendPdf(
    source: Uint8Array | ArrayBuffer | Blob | string | IPdfUnitData,
    options?: { password?: string }
  ): Promise<FPdfPage[]>;
  appendPdf(
    source: Uint8Array | ArrayBuffer | Blob | string | IPdfUnitData,
    options?: { password?: string }
  ): FPdfPage[] | Promise<FPdfPage[]> {
    if (!this._isUnitMounted()) {
      const isSnap =
        Boolean(source) &&
        typeof source === 'object' &&
        !(source instanceof Uint8Array) &&
        !(source instanceof ArrayBuffer) &&
        !(typeof Blob !== 'undefined' && source instanceof Blob) &&
        'document' in source &&
        'editState' in source;
      if (isSnap) {
        return false as unknown as FPdfPage[];
      }
      return Promise.resolve([]);
    }

    const currentSnap = this.save();

    // Case A: Appending another `IPdfUnitData` snapshot
    if (
      source &&
      typeof source === 'object' &&
      !(source instanceof Uint8Array) &&
      !(source instanceof ArrayBuffer) &&
      !(typeof Blob !== 'undefined' && source instanceof Blob) &&
      'document' in source &&
      'editState' in source
    ) {
      const srcSnap = source as IPdfUnitData;
      const bothHaveBinaryBasePdf = Boolean(
        srcSnap.sourceDocumentRef?.dataUri && currentSnap.sourceDocumentRef?.dataUri
      );
      if (bothHaveBinaryBasePdf) {
        return this._appendSnapshotWithBinaryMergeAsync(currentSnap, srcSnap);
      }

      const next = Tools.deepClone(currentSnap);
      const appendedIds: string[] = [];
      if (srcSnap.sourceDocumentRef?.dataUri && !next.sourceDocumentRef?.dataUri) {
        next.sourceDocumentRef = Tools.deepClone(srcSnap.sourceDocumentRef);
      }
      if (srcSnap.resourceBindings) {
        next.resourceBindings = {
          ...(next.resourceBindings ?? {}),
          ...Tools.deepClone(srcSnap.resourceBindings),
        };
      }

      for (const srcPageId of srcSnap.document.pageOrder) {
        const srcMeta = srcSnap.document.pages[srcPageId];
        if (!srcMeta) continue;
        const newPageId = `page-${generateRandomId(6)}`;
        appendedIds.push(newPageId);
        next.document.pages[newPageId] = {
          ...Tools.deepClone(srcMeta),
          id: newPageId,
        };
        next.document.pageOrder.push(newPageId);

        const srcMap = srcSnap.editState.elementsByPage[srcPageId] ?? {};
        const srcOrder = srcSnap.editState.elementOrderByPage[srcPageId] ?? Object.keys(srcMap);
        const clonedMap: Record<string, IPdfPageElement> = {};
        const clonedOrder: string[] = [];
        for (const eid of srcOrder) {
          const el = srcMap[eid];
          if (!el) continue;
          const newElId = `el-${generateRandomId(6)}`;
          clonedMap[newElId] = { ...Tools.deepClone(el), id: newElId };
          clonedOrder.push(newElId);
        }
        next.editState.elementsByPage[newPageId] = clonedMap;
        next.editState.elementOrderByPage[newPageId] = clonedOrder;
      }

      const applied = this.loadSnapshot(next);
      if (!applied) {
        return false as unknown as FPdfPage[];
      }
      return appendedIds.map((pid) => new FPdfPage(this._pdfModel, this._commandService, pid));
    }

    // Case B: Appending a raw PDF binary / Data URI / Blob
    return this._appendBinaryPdfAsync(
      currentSnap,
      source as Uint8Array | ArrayBuffer | Blob | string,
      options
    );
  }

  private async _appendSnapshotWithBinaryMergeAsync(
    currentSnap: IPdfUnitData,
    srcSnap: IPdfUnitData
  ): Promise<FPdfPage[]> {
    const next = Tools.deepClone(currentSnap);
    const appendedIds: string[] = [];
    const curBase = base64OrDataUriToBytesSafe(next.sourceDocumentRef!.dataUri!).bytes;
    const addBase = base64OrDataUriToBytesSafe(srcSnap.sourceDocumentRef!.dataUri!).bytes;
    const curDoc = await PDFDocument.load(curBase, { ignoreEncryption: true });
    const sourceOffset = curDoc.getPageCount();
    const merged = await mergePdfBytes([curBase, addBase]);
    next.sourceDocumentRef = {
      ...next.sourceDocumentRef!,
      dataUri: `data:application/pdf;base64,${bytesToBase64Safe(merged)}`,
    };
    if (srcSnap.resourceBindings) {
      next.resourceBindings = {
        ...(next.resourceBindings ?? {}),
        ...Tools.deepClone(srcSnap.resourceBindings),
      };
    }

    for (const srcPageId of srcSnap.document.pageOrder) {
      const srcMeta = srcSnap.document.pages[srcPageId];
      if (!srcMeta) continue;
      const newPageId = `page-${generateRandomId(6)}`;
      appendedIds.push(newPageId);
      next.document.pages[newPageId] = {
        ...Tools.deepClone(srcMeta),
        id: newPageId,
        ...(srcMeta.sourcePageNumber
          ? { sourcePageNumber: srcMeta.sourcePageNumber + sourceOffset }
          : {}),
      };
      next.document.pageOrder.push(newPageId);

      const srcMap = srcSnap.editState.elementsByPage[srcPageId] ?? {};
      const srcOrder = srcSnap.editState.elementOrderByPage[srcPageId] ?? Object.keys(srcMap);
      const clonedMap: Record<string, IPdfPageElement> = {};
      const clonedOrder: string[] = [];
      for (const eid of srcOrder) {
        const el = srcMap[eid];
        if (!el) continue;
        const newElId = `el-${generateRandomId(6)}`;
        clonedMap[newElId] = { ...Tools.deepClone(el), id: newElId };
        clonedOrder.push(newElId);
      }
      next.editState.elementsByPage[newPageId] = clonedMap;
      next.editState.elementOrderByPage[newPageId] = clonedOrder;
    }

    this.loadSnapshot(next);
    return appendedIds.map((pid) => new FPdfPage(this._pdfModel, this._commandService, pid));
  }

  private async _appendBinaryPdfAsync(
    currentSnap: IPdfUnitData,
    source: Uint8Array | ArrayBuffer | Blob | string,
    options?: { password?: string }
  ): Promise<FPdfPage[]> {
    const imported = await importPdfSource(source, { password: options?.password });
    const next = Tools.deepClone(currentSnap);
    let basePageOffset = 0;

    if (next.sourceDocumentRef?.dataUri) {
      const existingBytes = base64OrDataUriToBytesSafe(next.sourceDocumentRef.dataUri).bytes;
      const existingDoc = await PDFDocument.load(existingBytes, { ignoreEncryption: true });
      basePageOffset = existingDoc.getPageCount();
      const mergedBytes = await mergePdfBytes([existingBytes, imported.bytes]);
      next.sourceDocumentRef = {
        ...next.sourceDocumentRef,
        dataUri: `data:application/pdf;base64,${bytesToBase64Safe(mergedBytes)}`,
      };
    } else {
      // Materialize existing blank pages into a base PDF first so sourcePageNumber indices stay exact
      const curRendered = await exportPdfBytes(currentSnap);
      const curDoc = await PDFDocument.load(curRendered, { ignoreEncryption: true });
      basePageOffset = curDoc.getPageCount();
      const mergedBytes = await mergePdfBytes([curRendered, imported.bytes]);
      next.sourceDocumentRef = {
        ...imported.sourceDocumentRef,
        dataUri: `data:application/pdf;base64,${bytesToBase64Safe(mergedBytes)}`,
      };
    }

    const appendedPageIds = imported.pageSizes.map(() => `page-${generateRandomId(6)}`);
    const extractedNative = await extractNativeTextSpansFromPdfBytes(imported.bytes, appendedPageIds);
    next.editState.nativeTextSpansByPage = {
      ...(next.editState.nativeTextSpansByPage ?? {}),
      ...extractedNative,
    };
    next.metadata = {
      ...(next.metadata ?? {}),
      nativeTextSpansByPage: {
        ...(next.metadata?.nativeTextSpansByPage ?? {}),
        ...extractedNative,
      },
    };

    imported.pageSizes.forEach((sz, idx) => {
      const pid = appendedPageIds[idx];
      next.document.pages[pid] = {
        id: pid,
        title: `Page ${next.document.pageOrder.length + 1}`,
        backgroundColor: '#ffffff',
        sourcePageNumber: basePageOffset + idx + 1,
        pageSize: { ...sz },
      };
      next.document.pageOrder.push(pid);
      next.editState.elementsByPage[pid] = {};
      next.editState.elementOrderByPage[pid] = [];
    });

    this.loadSnapshot(next);
    return appendedPageIds.map((pid) => new FPdfPage(this._pdfModel, this._commandService, pid));
  }

  /**
   * Validates this document's template schema structure, field names, element types, and page bounds.
   */
  validateTemplate(
    options?: IValidatePdfTemplateSchemaOptions
  ): IPdfTemplateSchemaValidationResult {
    return validatePdfTemplateSchema(this.save(), options);
  }

  /**
   * Runs a full template doctor health check (schema validation, font & CJK coverage, required variables, and input contracts).
   */
  diagnoseHealth(
    options?: IDiagnosePdfFontsOptions & { strict?: boolean }
  ): IFPdfHealthDiagnosisReport {
    const snap = this.save();
    const schema = validatePdfTemplateSchema(snap, { strict: options?.strict });
    const fonts = diagnosePdfFonts(snap, options);
    const variables = validatePdfTemplateVariables(snap);
    const cjk = detectCJKInPdfTemplate(snap);
    const contractHints = collectPdfInputContractHints(snap);
    return {
      healthy: schema.valid && fonts.healthy && variables.valid,
      schema,
      fonts,
      variables,
      cjk,
      contractHints,
    };
  }

  private _isFlushingActiveEditor = false;

  private _flushActiveEditingIfNeeded(): void {
    if (this._isFlushingActiveEditor) return;
    this._isFlushingActiveEditor = true;
    try {
      if (this._injector.has(IPdfSelectionService)) {
        this._injector.get(IPdfSelectionService).commitActiveEditing();
      }
    } catch {
      // Optional selection service
    } finally {
      this._isFlushingActiveEditor = false;
    }
  }

  /**
   * Compiles and returns the complete `IPdfUnitData` snapshot (baseline + durable `editState`),
   * committing any active inline element editor first.
   */
  save(): IPdfUnitData {
    this._flushActiveEditingIfNeeded();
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
    options?: { target?: PdfIoTarget; password?: string; signal?: AbortSignal }
  ): Promise<IPdfImportOutcome> {
    if (options?.signal?.aborted) {
      throw createPdfAbortError(options.signal);
    }
    const ioService = this._injector.get(IPdfIoService);
    const outcome = await ioService.importPdf(file, {
      unitId: this.getId(),
      snapshot: this.save(),
      target: options?.target,
      password: options?.password,
      signal: options?.signal,
    });
    if (options?.signal?.aborted) {
      throw createPdfAbortError(options.signal);
    }

    const applied =
      outcome.mode === 'snapshot'
        ? this.loadSnapshot(outcome.snapshot)
        : this._commandService.syncExecuteCommand(ImportPdfSourceCommand.id, {
            unitId: this.getId(),
            sourceDocumentRef: outcome.sourceDocumentRef,
            pageSizes: outcome.pageSizes,
          });
    if (!applied) {
      throw new Error(`[UniverPdfs] Failed to apply imported PDF outcome onto unit "${this.getId()}".`);
    }
    return outcome;
  }

  /**
   * Generates standard PDF binary bytes (`Uint8Array`) with optional dynamic dataset data and export options.
   * Supports explicit per-operation `options.target` (`'browser' | 'server' | 'auto'`) without mutating adapter state.
   */
  async exportPdf(
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget; signal?: AbortSignal } & IPdfExportOptions
  ): Promise<Uint8Array> {
    return this._injector.get(IPdfIoService).exportPdf({
      unitId: this.getId(),
      snapshot: this.save(),
      data,
      options,
      target: options?.target,
      signal: options?.signal,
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
    const snap = this.save();
    const mergedOptions: IPdfExportOptions = {
      ...options,
      interactiveForm: true,
    };
    const ioService = this._injector.get(IPdfIoService);
    const cancelled = ioService.runBeforeExportHooks({
      unitId: this.getId(),
      snapshot: snap,
      data,
      options: mergedOptions,
      cancel: false,
    });
    if (cancelled) {
      throw new CanceledError();
    }
    const bytes = await exportPdfBytes(snap, data, mergedOptions);
    ioService.notifyExported({
      unitId: this.getId(),
      bytes,
      byteLength: bytes.byteLength,
      options: mergedOptions,
    });
    return bytes;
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
    const snap = this.save();
    const ioService = this._injector.get(IPdfIoService);
    const cancelled = ioService.runBeforeExportHooks({
      unitId: this.getId(),
      snapshot: snap,
      options,
      cancel: false,
    });
    if (cancelled) {
      throw new CanceledError();
    }
    const bytes = await exportBatchPdfBytes(snap, records, options);
    ioService.notifyExported({
      unitId: this.getId(),
      bytes,
      byteLength: bytes.byteLength,
      options,
    });
    return bytes;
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

  /**
   * Loads an imported base PDF (`Uint8Array` or Base64 / Data URI string), extracts all native text spans
   * across pages, and stores both the base PDF background and `nativeTextSpansByPage` undoably.
   */
  async loadBasePdfWithNativeText(pdfBytes: Uint8Array | string): Promise<IPdfNativeTextSpan[]> {
    const normalized =
      typeof pdfBytes === 'string'
        ? base64OrDataUriToBytesSafe(pdfBytes)
        : {
            bytes: pdfBytes,
            dataUri: `data:application/pdf;base64,${bytesToBase64Safe(pdfBytes)}`,
          };

    const doc = await PDFDocument.load(normalized.bytes, { ignoreEncryption: true });
    const pages = doc.getPages();
    const pageSizes: IPdfPageSize[] =
      pages.length > 0
        ? pages.map((p) => {
            const { width, height } = p.getSize();
            return { width, height, preset: 'CUSTOM' };
          })
        : [{ ...this.getDocument().pageSize }];

    const existingOrder = this._pdfModel.getPageOrder();
    const targetPageIds = pageSizes.map((_, idx) => existingOrder[idx] || `page-${generateRandomId(6)}`);
    const nativeTextSpansByPage = await extractNativeTextSpansFromPdfBytes(normalized.bytes, targetPageIds);

    this._commandService.syncExecuteCommand(SetPdfNativeTextSpansCommand.id, {
      unitId: this.getId(),
      sourceDocumentRef: {
        id: `src-${generateRandomId(6)}`,
        fileName: 'base-document.pdf',
        mimeType: 'application/pdf',
        dataUri: normalized.dataUri,
        pageCount: pageSizes.length,
      },
      pageSizes,
      targetPageIds,
      nativeTextSpansByPage,
    });

    return this.getNativeTextSpans();
  }

  /**
   * Returns non-suppressed native text spans extracted from the base PDF (filtered by `pageId` when provided).
   */
  getNativeTextSpans(pageId?: string): IPdfNativeTextSpan[] {
    const snap = this.save();
    const spansByPage = snap.metadata?.nativeTextSpansByPage ?? snap.editState.nativeTextSpansByPage ?? {};
    const suppressedSet = new Set(snap.editState.suppressedSourceIds ?? []);

    if (pageId) {
      return (spansByPage[pageId] ?? [])
        .filter((s) => !s.suppressed && !suppressedSet.has(s.id))
        .map((s) => Tools.deepClone(s));
    }

    const all: IPdfNativeTextSpan[] = [];
    for (const pid of snap.document.pageOrder) {
      for (const s of spansByPage[pid] ?? []) {
        if (!s.suppressed && !suppressedSet.has(s.id)) {
          all.push(Tools.deepClone(s));
        }
      }
    }
    return all;
  }

  /**
   * Atomically suppresses a native base-PDF text span, covers its original bounding box,
   * and inserts an editable `TEXT` element at the exact `{ left, top, width, height }`, returning the new element ID.
   */
  replaceNativeText(spanId: string, newText: string, style?: Partial<IPdfTextStyle>): string | null {
    const newElementId = `el-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(ReplacePdfNativeTextCommand.id, {
      unitId: this.getId(),
      spanId,
      newText,
      style,
      newElementId,
    });
    return ok ? newElementId : null;
  }

  /**
   * Searches and replaces text across all `TEXT` elements and (by default) native base-PDF text spans
   * in a single undoable operation, returning the total replacement count.
   */
  findAndReplaceText(
    query: string,
    replacement: string,
    options?: { matchCase?: boolean; includeNativeText?: boolean }
  ): number {
    let replacedCount = 0;
    this._commandService.syncExecuteCommand(FindAndReplacePdfTextCommand.id, {
      unitId: this.getId(),
      query,
      replacement,
      matchCase: options?.matchCase,
      includeNativeText: options?.includeNativeText,
      onResult: (count: number) => {
        replacedCount = count;
      },
    });
    return replacedCount;
  }

  /**
   * Inserts a review annotation (`highlight`, `underline`, `strikeout`, `squiggly`, or `stickyNote`)
   * onto `pageId` (Undo/Redo-safe) and returns its created element ID.
   */
  insertAnnotation(
    pageId: string,
    spec: Partial<Omit<IPdfAnnotationElement, 'type'>> & {
      left?: number;
      top?: number;
      width?: number;
      height?: number;
    }
  ): string | null {
    if (!this._pdfModel.getPage(pageId)) return null;
    const elementId = spec.id || `annot-${generateRandomId(6)}`;
    const isSticky = spec.annotationType === 'stickyNote';
    const transform = spec.transform ?? {
      left: spec.left ?? 72,
      top: spec.top ?? 72,
      width: spec.width ?? (isSticky ? 28 : 160),
      height: spec.height ?? (isSticky ? 28 : 22),
      angle: 0,
    };

    const ok = this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this.getId(),
      pageId,
      elementType: PdfElementType.ANNOTATION,
      element: {
        ...spec,
        id: elementId,
        type: PdfElementType.ANNOTATION,
        transform,
      } as Partial<IPdfPageElement>,
    });
    return ok ? elementId : null;
  }

  /**
   * Appends a threaded reply to an existing review annotation (Undo/Redo-safe).
   */
  addAnnotationReply(
    pageId: string,
    elementId: string,
    reply: { id?: string; author: string; content: string; createdAt?: string }
  ): IPdfAnnotationReply | null {
    const existing = this._pdfModel.getElement(pageId, elementId);
    if (!existing || existing.type !== PdfElementType.ANNOTATION) return null;

    const builtReply: IPdfAnnotationReply = {
      id: reply.id || `reply-${generateRandomId(6)}`,
      author: reply.author || 'Reviewer',
      content: reply.content,
      createdAt: reply.createdAt || new Date().toISOString(),
    };

    const ok = this._commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
      unitId: this.getId(),
      pageId,
      updates: [
        {
          id: elementId,
          patch: {
            replies: [...(existing.replies ?? []), builtReply],
          } as Partial<IPdfPageElement>,
        },
      ],
    });
    return ok ? builtReply : null;
  }

  /**
   * Updates the review workflow status (`open` | `accepted` | `rejected` | `resolved`) of an annotation (Undo/Redo-safe).
   */
  setAnnotationStatus(pageId: string, elementId: string, status: PdfAnnotationStatus): boolean {
    const existing = this._pdfModel.getElement(pageId, elementId);
    if (!existing || existing.type !== PdfElementType.ANNOTATION) return false;
    return this._commandService.syncExecuteCommand(UpdatePdfElementsCommand.id, {
      unitId: this.getId(),
      pageId,
      updates: [
        {
          id: elementId,
          patch: { status } as Partial<IPdfPageElement>,
        },
      ],
    });
  }

  /**
   * Returns all review annotations across `pageId` (or all pages in `pageOrder` when omitted).
   */
  getAnnotations(pageId?: string): IPdfAnnotationElement[] {
    const targetPageIds = pageId ? [pageId] : this._pdfModel.getPageOrder();
    const out: IPdfAnnotationElement[] = [];
    for (const pid of targetPageIds) {
      for (const el of this._pdfModel.getPageElementsOrdered(pid)) {
        if (!el.hidden && el.type === PdfElementType.ANNOTATION) {
          out.push(Tools.deepClone(el));
        }
      }
    }
    return out;
  }

  /**
   * Inserts a permanent redaction blackout box onto `pageId` (Undo/Redo-safe), which draws an opaque
   * redaction cover and strips intersecting `TEXT` / native base-PDF text on PDF export.
   */
  insertRedaction(
    pageId: string,
    rect: { left: number; top: number; width: number; height: number },
    overlayLabel?: string,
    fillColor?: string
  ): string | null {
    if (!this._pdfModel.getPage(pageId)) return null;
    const elementId = `redact-${generateRandomId(6)}`;
    const ok = this._commandService.syncExecuteCommand(AddPdfElementCommand.id, {
      unitId: this.getId(),
      pageId,
      elementType: PdfElementType.REDACTION,
      element: {
        id: elementId,
        type: PdfElementType.REDACTION,
        fillColor: fillColor ?? '#000000',
        overlayLabel: overlayLabel ?? '[CONFIDENTIAL]',
        transform: {
          left: rect.left,
          top: rect.top,
          width: rect.width,
          height: rect.height,
          angle: 0,
        },
      } as Partial<IPdfPageElement>,
    });
    return ok ? elementId : null;
  }

  /**
   * Sets clockwise page rotation (`0 | 90 | 180 | 270`) on `pageId` (Undo/Redo-safe).
   */
  rotatePage(pageId: string, rotation: PdfPageRotation): boolean {
    return this._commandService.syncExecuteCommand(RotatePdfPageCommand.id, {
      unitId: this.getId(),
      pageId,
      rotation,
    });
  }

  /**
   * Reorders document pages according to `newPageOrder` (Undo/Redo-safe).
   */
  reorderPages(newPageOrder: string[]): boolean {
    return this._commandService.syncExecuteCommand(ReorderPdfPagesCommand.id, {
      unitId: this.getId(),
      pageOrder: newPageOrder,
    });
  }

  /**
   * Sets or clears the page `CropBox` (`{ left, top, width, height }` in pt) on `pageId` (Undo/Redo-safe).
   */
  setPageCropBox(pageId: string, cropBox?: IPdfCropBox): boolean {
    return this._commandService.syncExecuteCommand(SetPdfPageCropBoxCommand.id, {
      unitId: this.getId(),
      pageId,
      cropBox,
    });
  }

  /**
   * Exports a 1-based inclusive page range `[startPage..endPage]` of this document as standard PDF bytes.
   */
  async exportPageRangePdfBytes(
    startPage: number,
    endPage: number,
    data?: Record<string, unknown>,
    options?: IPdfExportOptions
  ): Promise<Uint8Array> {
    const fullBytes = await this.exportPdf(data, options);
    const [rangeBytes] = await splitPdfBytes(fullBytes, [{ startPage, endPage }]);
    return rangeBytes;
  }

  /**
   * Configures navigable PDF `/Outlines` bookmarks tree on this document (Undo/Redo-safe).
   */
  setBookmarks(bookmarks: IPdfBookmarkItem[]): boolean {
    return this._commandService.syncExecuteCommand(SetPdfBookmarksCommand.id, {
      unitId: this.getId(),
      bookmarks,
    });
  }

  /**
   * Returns the configured PDF `/Outlines` bookmarks tree.
   */
  getBookmarks(): IPdfBookmarkItem[] {
    const snap = this.save();
    return Tools.deepClone(snap.bookmarks ?? snap.metadata?.bookmarks ?? []);
  }

  /**
   * Configures or clears legal/archive Bates numbering (`metadata.batesConfig`, Undo/Redo-safe).
   */
  setBatesConfig(batesConfig?: IPdfBatesConfig): boolean {
    return this._commandService.syncExecuteCommand(SetPdfBatesConfigCommand.id, {
      unitId: this.getId(),
      batesConfig,
    });
  }

  /**
   * Returns the current Bates numbering configuration, if any.
   */
  getBatesConfig(): IPdfBatesConfig | undefined {
    const cfg = this.save().metadata?.batesConfig;
    return cfg ? Tools.deepClone(cfg) : undefined;
  }

  // =========================================================================
  // Wave 2: Named PDF Layers (`/OCProperties`), Header/Footer & Watermark
  // =========================================================================

  /**
   * Adds a named Optional Content Group (`/OCProperties`) layer (Undo/Redo-safe).
   */
  addLayer(layer: string | (Partial<IPdfLayer> & { name: string })): IPdfLayer | null {
    const spec = typeof layer === 'string' ? { name: layer } : layer;
    let created: IPdfLayer | null = null;
    this._commandService.syncExecuteCommand(AddPdfLayerCommand.id, {
      unitId: this.getId(),
      layer: spec,
      onCreated: (l: IPdfLayer) => {
        created = l;
      },
    });
    return created;
  }

  /**
   * Updates `visible`, `locked`, `printable`, or `name` on an existing PDF layer (Undo/Redo-safe).
   */
  updateLayer(layerId: string, patch: Partial<Omit<IPdfLayer, 'id'>>): boolean {
    return this._commandService.syncExecuteCommand(UpdatePdfLayerCommand.id, {
      unitId: this.getId(),
      layerId,
      patch,
    });
  }

  /**
   * Removes a named PDF layer and unassigns elements referencing it (Undo/Redo-safe).
   */
  removeLayer(layerId: string): boolean {
    return this._commandService.syncExecuteCommand(RemovePdfLayerCommand.id, {
      unitId: this.getId(),
      layerId,
    });
  }

  /**
   * Lists all named PDF Optional Content Group layers on this document.
   */
  getLayers(): IPdfLayer[] {
    return this._pdfModel.getLayers();
  }

  /**
   * Assigns one or more elements to `layerId` (or clears assignment when `layerId` is undefined, Undo/Redo-safe).
   */
  assignElementLayer(elementIdOrIds: string | string[], layerId?: string, pageId?: string): boolean {
    const elementIds = Array.isArray(elementIdOrIds) ? elementIdOrIds : [elementIdOrIds];
    return this._commandService.syncExecuteCommand(AssignPdfElementLayerCommand.id, {
      unitId: this.getId(),
      pageId,
      elementIds,
      layerId,
    });
  }

  setHeaderFooterConfig(headerFooterConfig?: IPdfHeaderFooterConfig): boolean {
    return this._commandService.syncExecuteCommand(SetPdfHeaderFooterConfigCommand.id, {
      unitId: this.getId(),
      headerFooterConfig,
    });
  }

  getHeaderFooterConfig(): IPdfHeaderFooterConfig | undefined {
    const cfg = this.save().metadata?.headerFooterConfig;
    return cfg ? Tools.deepClone(cfg) : undefined;
  }

  setWatermarkConfig(watermarkConfig?: IPdfWatermarkConfig): boolean {
    return this._commandService.syncExecuteCommand(SetPdfWatermarkConfigCommand.id, {
      unitId: this.getId(),
      watermarkConfig,
    });
  }

  getWatermarkConfig(): IPdfWatermarkConfig | undefined {
    const cfg = this.save().metadata?.watermarkConfig;
    return cfg ? Tools.deepClone(cfg) : undefined;
  }

  // =========================================================================
  // Wave 2: Comparison, AcroForm Importer/Auto-Detect, Calculation & XFDF/FDF
  // =========================================================================

  /**
   * Compares this PDF document against another `IPdfDocumentData` snapshot or `FPdf` instance.
   */
  compareWith(other: IPdfDocumentData | FPdf): IPdfComparisonResult {
    const otherSnap = other instanceof FPdf ? other.save() : other;
    return comparePdfUnits(this.save(), otherSnap);
  }

  /**
   * Imports an existing interactive AcroForm PDF binary into this unit as editable form fields + `basePdf` (Undo/Redo-safe).
   */
  async importAcroFormPdf(pdfBytes: Uint8Array, options?: { title?: string }): Promise<IPdfDocumentData> {
    const imported = await importAcroFormPdfToUnit(pdfBytes, {
      unitId: this.getId(),
      title: options?.title ?? this.getName(),
    });
    this.loadSnapshot(imported);
    return this.save();
  }

  /**
   * Auto-detects form fields on `pageIndex` (or across all pages when omitted) from native text labels
   * ending with `:` / `：` or `____` underlines via `AutoDetectPdfFormFieldsCommand` (Undo/Redo-safe).
   */
  autoDetectFormFields(pageIndex?: number): IPdfPageElement[] {
    let detected: IPdfPageElement[] = [];
    this._commandService.syncExecuteCommand(AutoDetectPdfFormFieldsCommand.id, {
      unitId: this.getId(),
      ...(pageIndex !== undefined ? { pageIndex } : { scope: 'all' }),
      onDetected: (els: IPdfPageElement[]) => {
        detected = els;
      },
    });
    return detected;
  }

  /**
   * Evaluates all `calcExpression` formulas across named PDF form fields (Undo/Redo-safe).
   */
  recalculateFormFields(): Record<string, string | boolean> {
    const recalculated = recalculatePdfFormFields(this.save());
    this.loadSnapshot(recalculated);
    return extractPdfFormValues(this.save());
  }

  /**
   * Validates `required` and `validationPattern` constraints across all PDF form fields.
   */
  validateFormFields(): IPdfFormValidationResult {
    return validatePdfFormFields(this.save());
  }

  exportFormDataToXfdf(): string {
    return exportFormDataToXfdf(this.save());
  }

  importFormDataFromXfdf(xfdfXml: string): boolean {
    const next = importFormDataFromXfdf(this.save(), xfdfXml);
    return this.loadSnapshot(next);
  }

  exportFormDataToFdf(): string {
    return exportFormDataToFdf(this.save());
  }

  importFormDataFromFdf(fdfContent: string): boolean {
    const next = importFormDataFromFdf(this.save(), fdfContent);
    return this.loadSnapshot(next);
  }

  // =========================================================================
  // Wave 2: OCR SPI, Word/Sheet Conversion, Sanitization, Attachments & Signing
  // =========================================================================

  registerOcrAdapter(adapter: IPdfOcrAdapter): void {
    this._injector.get(IPdfIoService).setOcrAdapter(adapter);
  }

  /**
   * Runs the registered `IPdfOcrAdapter` on `pageIndex` in either `'searchable'` (`3 Tr` invisible text)
   * or `'editable'` (`PdfElementType.TEXT` boxes) mode with full Undo/Redo support.
   */
  async applyOcrToPage(
    pageIndex: number,
    mode: 'searchable' | 'editable',
    adapter?: IPdfOcrAdapter
  ): Promise<IPdfOcrRecognizedBlock[]> {
    const activeAdapter = adapter ?? this._injector.get(IPdfIoService).getOcrAdapter() ?? undefined;
    const { unit: nextUnit, blocks } = await applyOcrToUnitPage(this.save(), pageIndex, mode, activeAdapter);
    this.loadSnapshot(nextUnit);
    return blocks;
  }

  exportToDocxSnapshot(): IPdfDocxDocumentSnapshot {
    return exportPdfToDocxSnapshot(this.save());
  }

  exportToWorkbookSnapshot(): IPdfWorkbookSnapshot {
    return exportPdfToWorkbookSnapshot(this.save());
  }

  async exportToDocxBytes(): Promise<Uint8Array> {
    return convertPdfBytesToDocxBytes(this.save());
  }

  /**
   * Synchronously converts this PDF unit into an editable `.docx` OpenXML archive (`Uint8Array`).
   */
  toDocxBytes(): Uint8Array {
    return convertPdfUnitToDocxBytes(this.save());
  }

  /**
   * Synchronously converts this PDF unit into an editable `.xlsx` OpenXML workbook archive (`Uint8Array`).
   */
  toXlsxBytes(options?: IPdfToXlsxOptions): Uint8Array {
    return convertPdfUnitToXlsxBytes(this.save(), options);
  }

  /**
   * Synchronously converts this PDF unit into an editable `.pptx` OpenXML presentation archive (`Uint8Array`).
   */
  toPptxBytes(): Uint8Array {
    return convertPdfUnitToPptxBytes(this.save());
  }

  exportToCsv(): string {
    return convertPdfUnitToCsv(this.save());
  }

  sanitize(options?: IPdfSanitizeOptions): IPdfDocumentData {
    const sanitized = sanitizePdfUnit(this.save(), options);
    this.loadSnapshot(sanitized);
    return this.save();
  }

  /**
   * Exports this PDF unit and strips binary-level active content (`/OpenAction`, `/AA`, `/JavaScript`,
   * `/EmbeddedFiles`, `/Launch`) and sensitive `/Info` / `/Metadata` streams.
   */
  async sanitizeBytes(
    options?: IPdfSanitizeBytesOptions
  ): Promise<{ bytes: Uint8Array; report: IPdfSanitizeReport }> {
    const exported = await this.exportPdf();
    return sanitizePdfBytes(exported, options);
  }

  /**
   * Builds the PDF/UA reading-order structure tag tree (`IPdfStructureTagNode[]`) for this document.
   */
  buildReadingOrderTree(): IPdfStructureTagNode[] {
    return buildPdfReadingOrderTree(this.save());
  }

  /**
   * Inspects this document against PDF/UA & WCAG 2.1 AA accessibility checks.
   */
  inspectAccessibility(): IPdfAccessibilityReport {
    return inspectPdfAccessibility(this.save());
  }

  /**
   * Automatically fixes accessibility issues on this document (Undo/Redo-safe) and returns the updated snapshot.
   */
  autoFixAccessibility(options?: IPdfAutoFixAccessibilityOptions): IPdfDocumentData {
    const fixed = autoFixPdfAccessibilityUnit(this.save(), options);
    this.loadSnapshot(fixed);
    return this.save();
  }

  optimize(options?: IPdfOptimizeUnitOptions): IPdfDocumentData {
    const optimized = optimizePdfUnit(this.save(), options);
    this.loadSnapshot(optimized);
    return this.save();
  }

  getAttachments(): IPdfAttachment[] {
    const snap = this.save();
    return Tools.deepClone(snap.attachments ?? snap.metadata?.attachments ?? []);
  }

  setAttachments(attachments: IPdfAttachment[]): boolean {
    return this._commandService.syncExecuteCommand(SetPdfAttachmentsCommand.id, {
      unitId: this.getId(),
      attachments,
    });
  }

  addAttachment(spec: Omit<IPdfAttachment, 'id'> & { id?: string }): IPdfAttachment | null {
    const built: IPdfAttachment = {
      id: spec.id || `att-${generateRandomId(6)}`,
      fileName: spec.fileName,
      mimeType: spec.mimeType || 'application/octet-stream',
      dataBase64: spec.dataBase64,
      ...(spec.description ? { description: spec.description } : {}),
    };
    const next = [...this.getAttachments().filter((a) => a.id !== built.id), built];
    return this.setAttachments(next) ? built : null;
  }

  removeAttachment(attachmentId: string): boolean {
    const cur = this.getAttachments();
    const next = cur.filter((a) => a.id !== attachmentId);
    if (next.length === cur.length) return false;
    return this.setAttachments(next);
  }

  signWithDigest(signerInfo: IPdfSignerInfo): IPdfDocumentData {
    const signed = signPdfUnitWithDigest(this.save(), signerInfo);
    this.loadSnapshot(signed);
    return this.save();
  }

  verifySignature(): IPdfUnitSignatureVerificationResult {
    return verifyPdfUnitSignature(this.save());
  }

  setSecurityPermissions(securityPermissions?: IPdfSecurityPermissions): boolean {
    const next = Tools.deepClone(this.save());
    next.securityPermissions = securityPermissions ? Tools.deepClone(securityPermissions) : undefined;
    next.metadata = {
      ...(next.metadata ?? {}),
      securityPermissions: securityPermissions ? Tools.deepClone(securityPermissions) : undefined,
    };
    return this.loadSnapshot(next);
  }

  setComplianceOptions(opts: { pdfACompliant?: boolean; accessibilityTagged?: boolean }): boolean {
    const next = Tools.deepClone(this.save());
    if (opts.pdfACompliant !== undefined) {
      next.pdfACompliant = opts.pdfACompliant;
      next.metadata = { ...(next.metadata ?? {}), pdfACompliant: opts.pdfACompliant };
    }
    if (opts.accessibilityTagged !== undefined) {
      next.accessibilityTagged = opts.accessibilityTagged;
      next.metadata = { ...(next.metadata ?? {}), accessibilityTagged: opts.accessibilityTagged };
    }
    return this.loadSnapshot(next);
  }

  /**
   * Runs commercial print prepress & PDF/X-1a preflight diagnostics on this document
   * (image DPI, RGB vs CMYK workflow, hairline strokes, bleed safety margin, trim/bleed setup, and CJK font embedding).
   */
  inspectPreflight(options?: IPdfPreflightOptions): IPdfPreflightReport {
    return inspectPdfPreflight(this.save(), options);
  }

  /**
   * Exports this PDF unit as a print-ready PDF/X-1a:2001 binary (`DeviceCMYK` rendering, `/TrimBox`,
   * `/BleedBox`, `/ArtBox`, `/Trapped /False`, `/GTS_PDFXVersion`, `/OutputIntents`, and optional corner trim marks).
   */
  async exportPdfXBytes(
    options?: IPdfPrintProductionOptions & {
      data?: Record<string, unknown>;
      exportOptions?: IPdfExportOptions;
    }
  ): Promise<Uint8Array> {
    const snap = this.save();
    const cmykExportedBytes = await this.exportPdf(options?.data, {
      ...options?.exportOptions,
      colorType: 'cmyk',
      interactiveForm: false,
    });
    const configuredBleedMm =
      options?.bleedMm ??
      (typeof snap.metadata?.bleedMm === 'number' ? Number(snap.metadata.bleedMm) : undefined);
    return applyPdfPrintBoxesAndPdfX(cmykExportedBytes, {
      ...options,
      ...(configuredBleedMm !== undefined ? { bleedMm: configuredBleedMm } : {}),
      title: options?.title ?? snap.name,
    });
  }

  /**
   * Packages this rendered PDF document alongside its embedded attachments and any `additionalEntries`
   * into an ISO 32000-1 PDF Portfolio (`/Collection`) binary.
   */
  async exportPortfolioBytes(
    additionalEntries?: IPdfPortfolioFileEntry[],
    options?: IPdfPortfolioOptions
  ): Promise<Uint8Array> {
    const snap = this.save();
    const selfBytes = await this.exportPdf();
    const mainFileName = `${(snap.name || 'document').replace(/[\\/:*?"<>|]+/g, '_')}.pdf`;
    const attachmentEntries: IPdfPortfolioFileEntry[] = this.getAttachments().map((att) => ({
      name: att.fileName,
      mimeType: att.mimeType,
      description: att.description,
      data: base64OrDataUriToBytesSafe(att.dataBase64).bytes,
    }));
    return createPdfPortfolioBytes(
      [
        {
          name: mainFileName,
          mimeType: 'application/pdf',
          description: snap.name || 'Primary PDF Document',
          data: selfBytes,
        },
        ...attachmentEntries,
        ...(additionalEntries ?? []),
      ],
      {
        title: options?.title ?? `${snap.name || 'Document'} Portfolio`,
        ...options,
      }
    );
  }
}

export { FPdf as FPdfDocument };
