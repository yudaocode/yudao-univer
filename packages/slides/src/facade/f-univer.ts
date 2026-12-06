import { type ICreateUnitOptions, UniverInstanceType } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  exportPptxBytes,
  exportSlidesToPdfBytes,
  importPptxBytes,
  type IPptxExportOptions,
  type IPptxImportOptions,
  type ISlideIoAdapter,
  ISlideIoService,
  type ISlidePdfExportOptions,
  type ISlideUnitData,
  type SlideUnitModel,
} from '@yudaocode/univer-slides';
import { FSlideDeck } from './f-slide-deck';

export interface IFUniverSlidesMixin {
  /**
   * Creates a new `UNIVER_SLIDE` presentation unit and returns its `FSlideDeck` facade.
   */
  createSlideDeck(data?: Partial<ISlideUnitData>, options?: ICreateUnitOptions): FSlideDeck;

  /**
   * Returns the currently active `FSlideDeck` facade instance, or `null` if none is active.
   */
  getActiveSlideDeck(): FSlideDeck | null;

  /**
   * Alias of `getActiveSlideDeck()` for presentation API compatibility.
   */
  getActivePresentation(): FSlideDeck | null;

  /**
   * Alias of `createSlideDeck()` for presentation API compatibility.
   */
  createPresentation(data?: Partial<ISlideUnitData>, options?: ICreateUnitOptions): FSlideDeck;

  /**
   * Returns the `FSlideDeck` facade instance for `unitId`, or `null` if not found.
   */
  getSlideDeck(unitId: string): FSlideDeck | null;

  /**
   * Alias of `getSlideDeck(unitId)` for presentation API compatibility.
   */
  getPresentation(unitId: string): FSlideDeck | null;

  /**
   * Imports an OpenXML `.pptx` binary (`Uint8Array | ArrayBuffer | Blob`) into a new `FSlideDeck` unit.
   */
  importPptx(
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions,
    createOptions?: ICreateUnitOptions
  ): Promise<FSlideDeck>;

  /**
   * Exports `unitIdOrDeck` (or the active `FSlideDeck` when omitted, or an `ISlideUnitData` snapshot) to `.pptx` bytes.
   */
  exportPptx(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData,
    options?: IPptxExportOptions
  ): Promise<Uint8Array>;

  /**
   * Exports `unitIdOrDeck` (or the active `FSlideDeck` when omitted, or an `ISlideUnitData` snapshot) to vector PDF bytes.
   */
  exportSlidePdf(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData,
    options?: ISlidePdfExportOptions
  ): Promise<Uint8Array>;

  /**
   * Configures or replaces the pluggable Slide IO adapter (`importPptx`, `exportPptx`, `exportPdf`, `onSave`).
   */
  setSlideIoAdapter(adapter: ISlideIoAdapter): void;
}

function isSlideSnapshotObject(val: unknown): val is ISlideUnitData {
  return Boolean(
    val &&
      typeof val === 'object' &&
      !(val instanceof FSlideDeck) &&
      'slideOrder' in val &&
      'slides' in val
  );
}

export class FUniverSlidesMixin extends FUniver implements IFUniverSlidesMixin {
  override createSlideDeck(
    data?: Partial<ISlideUnitData>,
    options?: ICreateUnitOptions
  ): FSlideDeck {
    const model = this._univerInstanceService.createUnit<Partial<ISlideUnitData>, SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE,
      data ?? {},
      options
    );
    return this._injector.createInstance(FSlideDeck, model);
  }

  override getActiveSlideDeck(): FSlideDeck | null {
    const model = this._univerInstanceService.getCurrentUnitOfType<SlideUnitModel>(
      UniverInstanceType.UNIVER_SLIDE
    );
    if (!model) return null;
    return this._injector.createInstance(FSlideDeck, model);
  }

  override getActivePresentation(): FSlideDeck | null {
    return this.getActiveSlideDeck();
  }

  override createPresentation(
    data?: Partial<ISlideUnitData>,
    options?: ICreateUnitOptions
  ): FSlideDeck {
    return this.createSlideDeck(data, options);
  }

  override getSlideDeck(unitId: string): FSlideDeck | null {
    const model = this._univerInstanceService.getUnit<SlideUnitModel>(
      unitId,
      UniverInstanceType.UNIVER_SLIDE
    );
    if (!model) return null;
    return this._injector.createInstance(FSlideDeck, model);
  }

  override getPresentation(unitId: string): FSlideDeck | null {
    return this.getSlideDeck(unitId);
  }

  override async importPptx(
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions,
    createOptions?: ICreateUnitOptions
  ): Promise<FSlideDeck> {
    const snapshot = this._injector.has(ISlideIoService)
      ? await this._injector.get(ISlideIoService).importPptx(source, options)
      : await importPptxBytes(source, options);
    return this.createSlideDeck(snapshot, createOptions);
  }

  override async exportPptx(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData,
    options?: IPptxExportOptions
  ): Promise<Uint8Array> {
    if (isSlideSnapshotObject(unitIdOrDeckOrSnapshot)) {
      return this._injector.has(ISlideIoService)
        ? await this._injector.get(ISlideIoService).exportPptx(unitIdOrDeckOrSnapshot, options)
        : await exportPptxBytes(unitIdOrDeckOrSnapshot, options);
    }
    const target =
      typeof unitIdOrDeckOrSnapshot === 'string'
        ? this.getSlideDeck(unitIdOrDeckOrSnapshot)
        : unitIdOrDeckOrSnapshot ?? this.getActiveSlideDeck();
    if (!target) {
      throw new Error('[UniverSlides] No active or matching Slide deck found for exportPptx().');
    }
    return await target.exportPptx(options);
  }

  override async exportSlidePdf(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData,
    options?: ISlidePdfExportOptions
  ): Promise<Uint8Array> {
    if (isSlideSnapshotObject(unitIdOrDeckOrSnapshot)) {
      return this._injector.has(ISlideIoService)
        ? await this._injector.get(ISlideIoService).exportPdf(unitIdOrDeckOrSnapshot, options)
        : await exportSlidesToPdfBytes(unitIdOrDeckOrSnapshot, options);
    }
    const target =
      typeof unitIdOrDeckOrSnapshot === 'string'
        ? this.getSlideDeck(unitIdOrDeckOrSnapshot)
        : unitIdOrDeckOrSnapshot ?? this.getActiveSlideDeck();
    if (!target) {
      throw new Error('[UniverSlides] No active or matching Slide deck found for exportSlidePdf().');
    }
    return await target.exportPdf(options);
  }

  override setSlideIoAdapter(adapter: ISlideIoAdapter): void {
    this._injector.get(ISlideIoService).setAdapter(adapter);
  }
}

FUniver.extend(FUniverSlidesMixin);

declare module '@univerjs/core/facade' {
  // eslint-disable-next-line ts/naming-convention
  interface FUniver extends IFUniverSlidesMixin {}
}
