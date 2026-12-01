import { generateRandomId, type ICreateUnitOptions, Tools, UniverInstanceType } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  createDefaultPdfUnitData,
  exportPdfBytes,
  extractNativeTextSpansFromPdfBytes,
  importAcroFormPdfToUnit,
  importPdfSource,
  type IPdfAiCopilotAdapter,
  type IPdfExportOptions,
  type IPdfImportSourceOptions,
  type IPdfIoAdapter,
  IPdfIoService,
  type IPdfOcrAdapter,
  type IPdfTableThemePreset,
  type IPdfUnitData,
  PDF_TABLE_THEME_PRESETS,
  type PdfIoTarget,
  type PdfUnitModel,
} from '@yudao/univer-pdfs';
import { FPdf } from './f-pdf';
import type { FPdfPage } from './f-pdf-page';

export interface IImportPdfToSnapshotOptions extends IPdfImportSourceOptions {
  unitId?: string;
  extractNativeText?: boolean;
  importAcroForm?: boolean;
}

export interface IImportPdfToUnitIdOptions extends IImportPdfToSnapshotOptions {
  makeCurrent?: boolean;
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
    options?: ({ target?: PdfIoTarget } & IPdfExportOptions)
  ): Promise<Uint8Array>;

  /**
   * Appends another PDF source or `IPdfUnitData` snapshot onto `targetUnitIdOrPdf` and returns the appended `FPdfPage[]`.
   */
  appendPdfAsync(
    targetUnitIdOrPdf: string | FPdf,
    source: Uint8Array | ArrayBuffer | Blob | string | IPdfUnitData,
    options?: { password?: string }
  ): Promise<FPdfPage[]>;

  /**
   * Exports `unitIdOrPdf` (or the currently active `FPdf` unit when omitted) to PDF bytes (`Uint8Array`).
   */
  exportPdfAsync(
    unitIdOrPdf?: string | FPdf,
    data?: Record<string, unknown>,
    options?: ({ target?: PdfIoTarget } & IPdfExportOptions)
  ): Promise<Uint8Array>;

  /**
   * Returns built-in neutral & accent table theme presets for `FPdfTable.applyThemePreset()`.
   */
  getPdfTableThemePresets(): IPdfTableThemePreset[];
}

export class FUniverPdfsMixin extends FUniver implements IFUniverPdfsMixin {
  override createPdf(data?: Partial<IPdfUnitData>, options?: ICreateUnitOptions): FPdf {
    const model = this._univerInstanceService.createUnit<Partial<IPdfUnitData>, PdfUnitModel>(
      UniverInstanceType.UNIVER_PDF,
      data ?? {},
      options
    );
    return this._injector.createInstance(FPdf, model);
  }

  override getActivePdf(): FPdf | null {
    const model = this._univerInstanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF);
    if (!model) return null;
    return this._injector.createInstance(FPdf, model);
  }

  override getPdf(unitId: string): FPdf | null {
    const model = this._univerInstanceService.getUnit<PdfUnitModel>(unitId, UniverInstanceType.UNIVER_PDF);
    if (!model) return null;
    return this._injector.createInstance(FPdf, model);
  }

  override setPdfIoAdapter(adapter: IPdfIoAdapter): void {
    this._injector.get(IPdfIoService).setAdapter(adapter);
  }

  override getPdfIoAdapter(): IPdfIoAdapter {
    return this._injector.get(IPdfIoService).getAdapter();
  }

  override setPdfAiCopilotAdapter(adapter: IPdfAiCopilotAdapter): void {
    this._injector.get(IPdfIoService).setAiCopilotAdapter(adapter);
  }

  override getPdfAiCopilotAdapter(): IPdfAiCopilotAdapter {
    return this._injector.get(IPdfIoService).getAiCopilotAdapter();
  }

  override async generateTemplateByAi(prompt: string, options?: ICreateUnitOptions): Promise<FPdf> {
    const snapshot = await this._injector.get(IPdfIoService).generateTemplateByAi(prompt);
    return this.createPdf(snapshot, options);
  }

  override registerOcrAdapter(adapter: IPdfOcrAdapter): void {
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
    return await exportPdfBytes(snapshot, data, options);
  }

  override async exportPdfByUnitIdAsync(
    unitId: string,
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget } & IPdfExportOptions
  ): Promise<Uint8Array> {
    const pdf = this.getPdf(unitId);
    if (!pdf) {
      throw new Error(`[UniverPdfs] PDF unit "${unitId}" was not found.`);
    }
    return await pdf.exportPdf(data, options);
  }

  override async appendPdfAsync(
    targetUnitIdOrPdf: string | FPdf,
    source: Uint8Array | ArrayBuffer | Blob | string | IPdfUnitData,
    options?: { password?: string }
  ): Promise<FPdfPage[]> {
    const target =
      typeof targetUnitIdOrPdf === 'string' ? this.getPdf(targetUnitIdOrPdf) : targetUnitIdOrPdf;
    if (!target) {
      throw new Error(`[UniverPdfs] Target PDF unit "${String(targetUnitIdOrPdf)}" was not found.`);
    }
    return await target.appendPdf(source, options);
  }

  override async exportPdfAsync(
    unitIdOrPdf?: string | FPdf,
    data?: Record<string, unknown>,
    options?: { target?: PdfIoTarget } & IPdfExportOptions
  ): Promise<Uint8Array> {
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
}

FUniver.extend(FUniverPdfsMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverPdfsMixin {}
}
