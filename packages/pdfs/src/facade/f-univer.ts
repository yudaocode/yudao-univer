import {
  CanceledError,
  generateRandomId,
  ICommandService,
  type ICreateUnitOptions,
  type Injector,
  Tools,
  toDisposable,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import { skip } from 'rxjs';
import {
  createDefaultPdfUnitData,
  exportPdfBytes,
  extractNativeTextSpansFromPdfBytes,
  extractPdfFormValues,
  importAcroFormPdfToUnit,
  importPdfSource,
  type IPdfAiCopilotAdapter,
  type IPdfExportOptions,
  type IPdfImportSourceOptions,
  type IPdfIoAdapter,
  IPdfIoService,
  type IPdfOcrAdapter,
  type IPdfPageElement,
  IPdfSelectionService,
  type IPdfTableThemePreset,
  type IPdfUnitData,
  type IUpdatePdfElementsCommandParams,
  PDF_TABLE_THEME_PRESETS,
  PdfElementType,
  type PdfIoTarget,
  type PdfUnitModel,
  ReplacePdfSnapshotCommand,
  UpdatePdfElementsCommand,
} from '@yudaocode/univer-pdfs';
import './f-event';
import type {
  IBeforePdfExportEventParams,
  IBeforePdfPrintEventParams,
} from './f-event';
import { FPdf } from './f-pdf';
import type { FPdfPageElement } from './f-pdf-elements';
import type { FPdfPage } from './f-pdf-page';

export interface IImportPdfToSnapshotOptions extends IPdfImportSourceOptions {
  unitId?: string;
  extractNativeText?: boolean;
  importAcroForm?: boolean;
}

export interface IImportPdfToUnitIdOptions extends IImportPdfToSnapshotOptions {
  makeCurrent?: boolean;
}

export interface ISnapshotBlockJson {
  unitId: string;
  type: UniverInstanceType;
  version: number;
  snapshot: IPdfUnitData;
  blocks: Record<string, unknown>;
}

export type ISnapshotBlockJsonResponse =
  | ISnapshotBlockJson
  | { snapshot: IPdfUnitData; blocks?: Record<string, unknown> }
  | IPdfUnitData;

export type PdfAppendSource = File | Blob | Uint8Array | ArrayBuffer | string | IPdfUnitData;

function isBinaryOrSnapshotAppendSource(val: unknown): val is File | Blob | Uint8Array | ArrayBuffer | IPdfUnitData {
  if (!val || typeof val !== 'object') return false;
  if (val instanceof Uint8Array || val instanceof ArrayBuffer) return true;
  if (typeof Blob !== 'undefined' && val instanceof Blob) return true;
  if ('document' in val && 'editState' in val) return true;
  return false;
}

function isFormFieldElement(el: IPdfPageElement): boolean {
  return (
    el.type === PdfElementType.CHECKBOX ||
    el.type === PdfElementType.CIRCLE_MARK ||
    el.type === PdfElementType.DATE_TIME ||
    el.type === PdfElementType.RADIO_GROUP ||
    el.type === PdfElementType.SELECT ||
    el.type === PdfElementType.SIGNATURE ||
    (el.type === PdfElementType.TEXT && Boolean(el.formFieldName || el.fieldKey || el.bindingField))
  );
}

function readElementFormValue(el: IPdfPageElement): unknown {
  if (el.type === PdfElementType.CHECKBOX || el.type === PdfElementType.CIRCLE_MARK) {
    return Boolean(el.checked);
  }
  if (
    el.type === PdfElementType.DATE_TIME ||
    el.type === PdfElementType.RADIO_GROUP ||
    el.type === PdfElementType.SELECT
  ) {
    return el.value ?? '';
  }
  if (el.type === PdfElementType.SIGNATURE) {
    return el.signatureDataUri || el.signerName || '';
  }
  if (el.type === PdfElementType.TEXT) {
    return el.content ?? '';
  }
  return undefined;
}

export interface IFUniverPdfsMixin {
  /**
   * Creates a new `UNIVER_PDF` unit and returns its `FPdf` facade instance.
   */
  createPdf(data?: Partial<IPdfUnitData>, options?: ICreateUnitOptions): FPdf;

  /**
   * Returns the currently active `FPdf` facade instance, or `null` if none is active.
   */
  getActivePdf(): FPdf | null;

  /**
   * Returns the `FPdf` facade instance for the specified `unitId`, or `null` if not found.
   */
  getPdf(unitId: string): FPdf | null;

  /**
   * Configures or replaces the pluggable Import / Export / Save / Silent-Print IO adapter at runtime.
   */
  setPdfIoAdapter(adapter: IPdfIoAdapter): void;

  /**
   * Returns the currently active PDF IO adapter.
   */
  getPdfIoAdapter(): IPdfIoAdapter;

  /**
   * Configures or replaces the AI Copilot adapter for receipt/ticket template generation.
   */
  setPdfAiCopilotAdapter(adapter: IPdfAiCopilotAdapter): void;

  /**
   * Returns the currently active PDF AI Copilot adapter.
   */
  getPdfAiCopilotAdapter(): IPdfAiCopilotAdapter;

  /**
   * Generates a millimeter-aligned PDF template from a natural-language prompt and creates a new `FPdf` unit.
   */
  generateTemplateByAi(prompt: string, options?: ICreateUnitOptions): Promise<FPdf>;

  /**
   * Registers a pluggable OCR page recognition adapter (`IPdfOcrAdapter`).
   */
  registerOcrAdapter(adapter: IPdfOcrAdapter): void;

  /**
   * Imports an existing interactive AcroForm PDF binary into a new `FPdf` unit.
   */
  importAcroFormPdf(
    pdfBytes: Uint8Array,
    options?: { unitId?: string; title?: string },
    createOptions?: ICreateUnitOptions
  ): Promise<FPdf>;

  /**
   * Strictly validates and imports a PDF source (`File | Blob | Uint8Array | ArrayBuffer | string`)
   * into a complete `IPdfUnitData` snapshot without creating a mounted unit.
   */
  importPdfToSnapshotAsync(
    source: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IImportPdfToSnapshotOptions
  ): Promise<IPdfUnitData>;

  /**
   * Strictly validates and imports a PDF source into a new `UNIVER_PDF` unit and returns its `unitId`.
   */
  importPdfToUnitIdAsync(
    source: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IImportPdfToUnitIdOptions
  ): Promise<string>;

  /**
   * Exports an `IPdfUnitData` snapshot directly to PDF bytes (`Uint8Array`) without requiring a mounted unit.
   */
  exportPdfBySnapshotAsync(
    snapshot: IPdfUnitData,
    data?: Record<string, unknown>,
    options?: IPdfExportOptions
  ): Promise<Uint8Array>;

  /**
   * Exports a mounted `UNIVER_PDF` unit identified by `unitId` to PDF bytes (`Uint8Array`).
   */
  exportPdfByUnitIdAsync(
    unitId: string,
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget } & IPdfExportOptions
  ): Promise<Uint8Array>;

  /**
   * Appends another PDF source onto `unitId` (or the active `FPdf` unit when omitted) and returns the appended `FPdfPage[]`.
   */
  appendPdfAsync(
    source: File | Blob | Uint8Array | ArrayBuffer | IPdfUnitData,
    unitId?: string,
    options?: { password?: string }
  ): Promise<FPdfPage[]>;

  /**
   * Appends another PDF source or `IPdfUnitData` snapshot onto `targetUnitIdOrPdf` and returns the appended `FPdfPage[]`.
   */
  appendPdfAsync(
    targetUnitIdOrPdf: string | FPdf,
    source?: PdfAppendSource,
    options?: { password?: string }
  ): Promise<FPdfPage[]>;

  /**
   * Exports `unitIdOrPdf` (or the currently active `FPdf` unit when omitted) to PDF bytes (`Uint8Array`).
   */
  exportPdfAsync(
    unitIdOrPdf?: string | FPdf,
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget } & IPdfExportOptions
  ): Promise<Uint8Array>;

  /**
   * Returns built-in neutral & accent table theme presets for `FPdfTable.setTheme()`.
   */
  getPdfTableThemePresets(): ReadonlyArray<Readonly<IPdfTableThemePreset>>;

  /**
   * Encodes an `IPdfUnitData` snapshot into exchange-compatible `ISnapshotBlockJson`.
   */
  transformPdfDataToSnapshotJsonAsync(pdfData: IPdfUnitData): Promise<ISnapshotBlockJson>;

  /**
   * Decodes exchange-compatible `ISnapshotBlockJsonResponse` back into a normalized `IPdfUnitData` snapshot.
   */
  transformSnapshotJsonToPdfDataAsync(json: ISnapshotBlockJsonResponse): Promise<IPdfUnitData>;
}

export class FUniverPdfsMixin extends FUniver implements IFUniverPdfsMixin {
  private _pdfServiceEventsWired?: boolean;
  private _lastFormValuesByUnit?: Map<string, Record<string, string | boolean>>;

  private _getFormValuesByUnit(): Map<string, Record<string, string | boolean>> {
    if (!this._lastFormValuesByUnit) {
      this._lastFormValuesByUnit = new Map<string, Record<string, string | boolean>>();
    }
    return this._lastFormValuesByUnit;
  }

  private _ensurePdfServiceEventWiring(injector: Injector = this._injector): void {
    if (this._pdfServiceEventsWired) return;
    if (!injector.has(IPdfIoService) || !injector.has(IPdfSelectionService)) return;
    this._pdfServiceEventsWired = true;

    const ioService = injector.get(IPdfIoService);
    const selectionService = injector.get(IPdfSelectionService);

    // `PdfPageChanged` & `PdfElementSelected` via `selectionService.state$`
    const initialState = selectionService.getState();
    let prevPageId = initialState.activePageId;
    let prevSelectedKey = initialState.selectedElementIds.join('\u0000');

    const stateSub = selectionService.state$.pipe(skip(1)).subscribe((state) => {
      const pdf =
        (state.unitId ? this.getPdf(state.unitId) : null) ?? this.getActivePdf();
      if (!pdf) {
        prevPageId = state.activePageId;
        prevSelectedKey = state.selectedElementIds.join('\u0000');
        return;
      }

      if (state.activePageId !== prevPageId) {
        prevPageId = state.activePageId;
        this.fireEvent(this.Event.PdfPageChanged, {
          pdf,
          unitId: pdf.getId(),
          pageId: state.activePageId,
          page: state.activePageId ? pdf.getPageById(state.activePageId) : null,
        });
      }

      const nextSelectedKey = state.selectedElementIds.join('\u0000');
      if (nextSelectedKey !== prevSelectedKey) {
        prevSelectedKey = nextSelectedKey;
        const pageId =
          state.activePageId ?? pdf.getDocument().pageOrder[0] ?? null;
        const page = pageId ? pdf.getPageById(pageId) : null;
        const elements: FPdfPageElement[] = page
          ? state.selectedElementIds
              .map((id: string) => page.getElementById(id))
              .filter((item): item is FPdfPageElement => item !== null)
          : [];
        this.fireEvent(this.Event.PdfElementSelected, {
          pdf,
          unitId: pdf.getId(),
          pageId,
          elementIds: [...state.selectedElementIds],
          elements,
        });
      }
    });
    this.disposeWithMe(toDisposable(() => stateSub.unsubscribe()));

    // `BeforePdfExport`
    const beforeExpDisp = ioService.registerBeforeExportHook((hookParams) => {
      const eventParams: IBeforePdfExportEventParams = {
        pdf: this.getPdf(hookParams.unitId) ?? undefined,
        unitId: hookParams.unitId,
        snapshot: hookParams.snapshot,
        data: hookParams.data,
        options: hookParams.options,
        cancel: false,
      };
      this.fireEvent(this.Event.BeforePdfExport, eventParams);
      if (eventParams.cancel) {
        hookParams.cancel = true;
      }
    });
    this.disposeWithMe(beforeExpDisp);

    // `PdfExported`
    const expSub = ioService.exported$.subscribe((info) => {
      this.fireEvent(this.Event.PdfExported, {
        pdf: this.getPdf(info.unitId) ?? undefined,
        unitId: info.unitId,
        bytes: info.bytes,
        byteLength: info.byteLength,
      });
    });
    this.disposeWithMe(toDisposable(() => expSub.unsubscribe()));

    // `BeforePdfPrint`
    const beforePrintDisp = ioService.registerBeforePrintHook((hookParams) => {
      const eventParams: IBeforePdfPrintEventParams = {
        pdf: this.getPdf(hookParams.unitId) ?? undefined,
        unitId: hookParams.unitId,
        snapshot: hookParams.snapshot,
        mode: hookParams.mode,
        options: hookParams.options,
        cancel: false,
      };
      this.fireEvent(this.Event.BeforePdfPrint, eventParams);
      if (eventParams.cancel) {
        hookParams.cancel = true;
      }
    });
    this.disposeWithMe(beforePrintDisp);
  }

  override _initialize(injector: Injector): void {
    this._ensurePdfServiceEventWiring(injector);

    // `PdfLoaded`
    const addedSub = this._univerInstanceService
      .getTypeOfUnitAdded$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF)
      .subscribe((evtOrModel) => {
        this._ensurePdfServiceEventWiring(injector);
        const model: PdfUnitModel =
          evtOrModel && typeof evtOrModel === 'object' && 'unit' in evtOrModel
            ? (evtOrModel as { unit: PdfUnitModel }).unit
            : (evtOrModel as unknown as PdfUnitModel);
        if (!model || typeof model.getUnitId !== 'function') return;
        const unitId = model.getUnitId();
        this._getFormValuesByUnit().set(unitId, extractPdfFormValues(model.save()));
        const pdf = injector.createInstance(FPdf, model);
        this.fireEvent(this.Event.PdfLoaded, {
          pdf,
          unitId,
        });
      });
    this.disposeWithMe(toDisposable(() => addedSub.unsubscribe()));

    // `PdfDisposed`
    const disposedSub = this._univerInstanceService
      .getTypeOfUnitDisposed$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF)
      .subscribe((evtOrModel) => {
        const model: PdfUnitModel =
          evtOrModel && typeof evtOrModel === 'object' && 'unit' in evtOrModel
            ? (evtOrModel as { unit: PdfUnitModel }).unit
            : (evtOrModel as unknown as PdfUnitModel);
        if (!model || typeof model.getUnitId !== 'function') return;
        const unitId = model.getUnitId();
        this._getFormValuesByUnit().delete(unitId);
        this.fireEvent(this.Event.PdfDisposed, {
          unitId,
        });
      });
    this.disposeWithMe(toDisposable(() => disposedSub.unsubscribe()));

    // `PdfFormFieldChanged`
    const commandService = injector.get(ICommandService);
    this.disposeWithMe(
      commandService.onCommandExecuted((cmdInfo) => {
        if (cmdInfo.id === UpdatePdfElementsCommand.id && cmdInfo.params) {
          const params = cmdInfo.params as IUpdatePdfElementsCommandParams;
          const model = params.unitId
            ? this._univerInstanceService.getUnit<PdfUnitModel>(
                params.unitId,
                UniverInstanceType.UNIVER_PDF
              )
            : this._univerInstanceService.getCurrentUnitOfType<PdfUnitModel>(
                UniverInstanceType.UNIVER_PDF
              );
          if (!model) return;
          const unitId = model.getUnitId();
          const pageId =
            params.pageId ??
            (injector.has(IPdfSelectionService)
              ? injector.get(IPdfSelectionService).getActivePageId()
              : null) ??
            model.getPageOrder()[0];
          if (!pageId) return;

          const elementsMap = model.getElementsByPage(pageId);
          const pdf = injector.createInstance(FPdf, model);
          for (const upd of params.updates ?? []) {
            const el = elementsMap[upd.id];
            if (!el || !isFormFieldElement(el)) continue;
            const p = upd.patch as Record<string, unknown>;
            if (
              !('checked' in p) &&
              !('value' in p) &&
              !('content' in p) &&
              !('signerName' in p) &&
              !('signatureDataUri' in p)
            ) {
              continue;
            }
            const fieldName =
              el.formFieldName || el.fieldKey || el.bindingField || el.name || el.id;
            const value = readElementFormValue(el);
            const prevMap = this._getFormValuesByUnit().get(unitId) ?? {};
            prevMap[fieldName] = typeof value === 'boolean' ? value : String(value ?? '');
            this._getFormValuesByUnit().set(unitId, prevMap);
            this.fireEvent(this.Event.PdfFormFieldChanged, {
              pdf,
              unitId,
              pageId,
              elementId: el.id,
              fieldName,
              value,
            });
          }
        } else if (cmdInfo.id === ReplacePdfSnapshotCommand.id && cmdInfo.params) {
          const params = cmdInfo.params as { unitId?: string; snapshot?: IPdfUnitData };
          const model = params.unitId
            ? this._univerInstanceService.getUnit<PdfUnitModel>(
                params.unitId,
                UniverInstanceType.UNIVER_PDF
              )
            : this._univerInstanceService.getCurrentUnitOfType<PdfUnitModel>(
                UniverInstanceType.UNIVER_PDF
              );
          if (!model) return;
          const unitId = model.getUnitId();
          const prevValues = this._getFormValuesByUnit().get(unitId) ?? {};
          const nextSnap = model.save();
          const nextValues = extractPdfFormValues(nextSnap);
          this._getFormValuesByUnit().set(unitId, nextValues);

          const pdf = injector.createInstance(FPdf, model);
          for (const pid of nextSnap.document.pageOrder) {
            const map = nextSnap.editState.elementsByPage[pid] ?? {};
            for (const el of Object.values(map)) {
              if (!el || el.hidden || !isFormFieldElement(el)) continue;
              const fieldName =
                el.formFieldName || el.fieldKey || el.bindingField || el.name || el.id;
              if (
                Object.prototype.hasOwnProperty.call(nextValues, fieldName) &&
                prevValues[fieldName] !== nextValues[fieldName]
              ) {
                this.fireEvent(this.Event.PdfFormFieldChanged, {
                  pdf,
                  unitId,
                  pageId: pid,
                  elementId: el.id,
                  fieldName,
                  value: nextValues[fieldName],
                });
              }
            }
          }
        }
      })
    );
  }

  override createPdf(data?: Partial<IPdfUnitData>, options?: ICreateUnitOptions): FPdf {
    this._ensurePdfServiceEventWiring();
    const model = this._univerInstanceService.createUnit<Partial<IPdfUnitData>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      data ?? {},
      options
    );
    return this._injector.createInstance(FPdf, model);
  }

  override getActivePdf(): FPdf | null {
    this._ensurePdfServiceEventWiring();
    const model = this._univerInstanceService.getCurrentUnitOfType<PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF
    );
    if (!model) return null;
    return this._injector.createInstance(FPdf, model);
  }

  override getPdf(unitId: string): FPdf | null {
    this._ensurePdfServiceEventWiring();
    const model = this._univerInstanceService.getUnit<PdfUnitModel>(
      unitId,
      UniverInstanceType.UNIVER_PDF
    );
    if (!model) return null;
    return this._injector.createInstance(FPdf, model);
  }

  override setPdfIoAdapter(adapter: IPdfIoAdapter): void {
    this._ensurePdfServiceEventWiring();
    this._injector.get(IPdfIoService).setAdapter(adapter);
  }

  override getPdfIoAdapter(): IPdfIoAdapter {
    this._ensurePdfServiceEventWiring();
    return this._injector.get(IPdfIoService).getAdapter();
  }

  override setPdfAiCopilotAdapter(adapter: IPdfAiCopilotAdapter): void {
    this._ensurePdfServiceEventWiring();
    this._injector.get(IPdfIoService).setAiCopilotAdapter(adapter);
  }

  override getPdfAiCopilotAdapter(): IPdfAiCopilotAdapter {
    this._ensurePdfServiceEventWiring();
    return this._injector.get(IPdfIoService).getAiCopilotAdapter();
  }

  override async generateTemplateByAi(
    prompt: string,
    options?: ICreateUnitOptions
  ): Promise<FPdf> {
    this._ensurePdfServiceEventWiring();
    const snapshot = await this._injector.get(IPdfIoService).generateTemplateByAi(prompt);
    return this.createPdf(snapshot, options);
  }

  override registerOcrAdapter(adapter: IPdfOcrAdapter): void {
    this._ensurePdfServiceEventWiring();
    this._injector.get(IPdfIoService).setOcrAdapter(adapter);
  }

  override async importAcroFormPdf(
    pdfBytes: Uint8Array,
    options?: { unitId?: string; title?: string },
    createOptions?: ICreateUnitOptions
  ): Promise<FPdf> {
    const snapshot = await importAcroFormPdfToUnit(pdfBytes, options);
    return this.createPdf(snapshot, createOptions);
  }

  override async importPdfToSnapshotAsync(
    source: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IImportPdfToSnapshotOptions
  ): Promise<IPdfUnitData> {
    const imported = await importPdfSource(source, options);

    if (options?.importAcroForm) {
      return await importAcroFormPdfToUnit(imported.bytes, {
        unitId: options.unitId,
        title: options.fileName || imported.sourceDocumentRef.fileName,
      });
    }

    const pageOrder = imported.pageSizes.map((_, idx) => `page-${idx + 1}`);
    const pages: IPdfUnitData['document']['pages'] = {};
    const elementsByPage: IPdfUnitData['editState']['elementsByPage'] = {};
    const elementOrderByPage: IPdfUnitData['editState']['elementOrderByPage'] = {};

    imported.pageSizes.forEach((sz, idx) => {
      const pid = pageOrder[idx];
      pages[pid] = {
        id: pid,
        title: `Page ${idx + 1}`,
        backgroundColor: '#ffffff',
        sourcePageNumber: idx + 1,
        pageSize: { ...sz },
      };
      elementsByPage[pid] = {};
      elementOrderByPage[pid] = [];
    });

    const nativeTextSpansByPage =
      options?.extractNativeText !== false
        ? await extractNativeTextSpansFromPdfBytes(imported.bytes, pageOrder)
        : undefined;

    return createDefaultPdfUnitData({
      id: options?.unitId || `pdf-${generateRandomId(6)}`,
      name: (options?.fileName || imported.sourceDocumentRef.fileName || 'Imported PDF').replace(
        /\.pdf$/i,
        ''
      ),
      sourceDocumentRef: imported.sourceDocumentRef,
      document: {
        pageSize: { ...(imported.pageSizes[0] ?? { width: 595.28, height: 841.89 }) },
        pages,
        pageOrder,
      },
      editState: {
        elementsByPage,
        elementOrderByPage,
        ...(nativeTextSpansByPage ? { nativeTextSpansByPage } : {}),
      },
      metadata: nativeTextSpansByPage ? { nativeTextSpansByPage } : {},
    });
  }

  override async importPdfToUnitIdAsync(
    source: File | Blob | Uint8Array | ArrayBuffer | string,
    options?: IImportPdfToUnitIdOptions
  ): Promise<string> {
    const snapshot = await this.importPdfToSnapshotAsync(source, options);
    const pdf = this.createPdf(snapshot, {
      makeCurrent: options?.makeCurrent ?? true,
    });
    return pdf.getId();
  }

  override async exportPdfBySnapshotAsync(
    snapshot: IPdfUnitData,
    data?: Record<string, unknown>,
    options?: IPdfExportOptions
  ): Promise<Uint8Array> {
    this._ensurePdfServiceEventWiring();
    if (this._injector.has(IPdfIoService)) {
      const ioService = this._injector.get(IPdfIoService);
      const cancelled = ioService.runBeforeExportHooks({
        unitId: snapshot.id,
        snapshot,
        data,
        options,
        cancel: false,
      });
      if (cancelled) {
        throw new CanceledError();
      }
      const bytes = await exportPdfBytes(snapshot, data, options);
      ioService.notifyExported({
        unitId: snapshot.id,
        bytes,
        byteLength: bytes.byteLength,
        options,
      });
      return bytes;
    }
    return await exportPdfBytes(snapshot, data, options);
  }

  override async exportPdfByUnitIdAsync(
    unitId: string,
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget } & IPdfExportOptions
  ): Promise<Uint8Array> {
    this._ensurePdfServiceEventWiring();
    const pdf = this.getPdf(unitId);
    if (!pdf) {
      throw new Error(`[UniverPdfs] PDF unit "${unitId}" was not found.`);
    }
    return await pdf.exportPdf(data, options);
  }

  override async appendPdfAsync(
    arg1: string | FPdf | PdfAppendSource,
    arg2?: string | PdfAppendSource,
    options?: { password?: string }
  ): Promise<FPdfPage[]> {
    this._ensurePdfServiceEventWiring();

    // Form 1 (existing positional): `appendPdfAsync(targetUnitIdOrPdf, source, options?)`
    if (arg1 instanceof FPdf) {
      if (arg2 === undefined) {
        throw new Error('[UniverPdfs] appendPdfAsync(pdf, source) requires a PDF source.');
      }
      return await arg1.appendPdf(arg2 as PdfAppendSource, options);
    }

    if (isBinaryOrSnapshotAppendSource(arg1)) {
      // Form 2 (new): `appendPdfAsync(source, unitId?, options?)`
      const targetUnitId = typeof arg2 === 'string' ? arg2 : undefined;
      const target = targetUnitId ? this.getPdf(targetUnitId) : this.getActivePdf();
      if (!target) {
        throw new Error(
          targetUnitId
            ? `[UniverPdfs] Target PDF unit "${targetUnitId}" was not found.`
            : '[UniverPdfs] No active PDF unit found for appendPdfAsync().'
        );
      }
      return await target.appendPdf(arg1, options);
    }

    // `arg1` is a string: could be `targetUnitId` (when `this.getPdf(arg1)` exists and `arg2 !== undefined`)
    // OR `source` DataURI / Base64 string (when `arg2` is omitted or `arg1` is not a mounted unitId)
    if (typeof arg1 === 'string') {
      const asTarget = arg2 !== undefined ? this.getPdf(arg1) : null;
      if (asTarget && arg2 !== undefined) {
        return await asTarget.appendPdf(arg2 as PdfAppendSource, options);
      }
      const targetUnitId = typeof arg2 === 'string' ? arg2 : undefined;
      const target = targetUnitId ? this.getPdf(targetUnitId) : this.getActivePdf();
      if (!target) {
        throw new Error(
          arg2 !== undefined && !targetUnitId
            ? `[UniverPdfs] Target PDF unit "${arg1}" was not found.`
            : `[UniverPdfs] Target PDF unit "${targetUnitId ?? arg1}" was not found.`
        );
      }
      return await target.appendPdf(arg1, options);
    }

    throw new Error('[UniverPdfs] Invalid arguments passed to appendPdfAsync().');
  }

  override async exportPdfAsync(
    unitIdOrPdf?: string | FPdf,
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget } & IPdfExportOptions
  ): Promise<Uint8Array> {
    this._ensurePdfServiceEventWiring();
    const target =
      typeof unitIdOrPdf === 'string'
        ? this.getPdf(unitIdOrPdf)
        : unitIdOrPdf ?? this.getActivePdf();
    if (!target) {
      throw new Error('[UniverPdfs] No active or matching PDF unit found for exportPdfAsync().');
    }
    return await target.exportPdf(data, options);
  }

  override getPdfTableThemePresets(): IPdfTableThemePreset[] {
    return Tools.deepClone([...PDF_TABLE_THEME_PRESETS]);
  }

  override async transformPdfDataToSnapshotJsonAsync(
    pdfData: IPdfUnitData
  ): Promise<ISnapshotBlockJson> {
    const cloned = createDefaultPdfUnitData(Tools.deepClone(pdfData));
    const blocks: Record<string, unknown> = {};
    for (const pid of cloned.document.pageOrder) {
      blocks[`page:${pid}`] = {
        page: Tools.deepClone(cloned.document.pages[pid]),
        elements: Tools.deepClone(cloned.editState.elementsByPage[pid] ?? {}),
        elementOrder: [...(cloned.editState.elementOrderByPage[pid] ?? [])],
      };
    }
    return {
      unitId: cloned.id,
      type: UniverInstanceType.UNIVER_PDF,
      version: cloned.schemaVersion ?? 1,
      snapshot: cloned,
      blocks,
    };
  }

  override async transformSnapshotJsonToPdfDataAsync(
    json: ISnapshotBlockJsonResponse
  ): Promise<IPdfUnitData> {
    if (!json || typeof json !== 'object') {
      throw new Error('[UniverPdfs] Invalid snapshot JSON passed to transformSnapshotJsonToPdfDataAsync().');
    }
    const rawSnapshot =
      'snapshot' in json && json.snapshot && typeof json.snapshot === 'object'
        ? (json.snapshot as Partial<IPdfUnitData>)
        : (json as Partial<IPdfUnitData>);
    return createDefaultPdfUnitData(Tools.deepClone(rawSnapshot));
  }
}

FUniver.extend(FUniverPdfsMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverPdfsMixin {}
}
