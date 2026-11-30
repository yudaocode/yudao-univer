import { type ICreateUnitOptions, UniverInstanceType } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  type IPdfAiCopilotAdapter,
  type IPdfIoAdapter,
  IPdfIoService,
  type IPdfUnitData,
  type PdfUnitModel,
} from '@yudao/univer-pdfs';
import { FPdf } from './f-pdf';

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
}

FUniver.extend(FUniverPdfsMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverPdfsMixin {}
}
