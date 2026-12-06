import { ICommandService, type ICreateUnitOptions, UniverInstanceType } from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  buildSlidesPrintHtml,
  createDefaultSlideUnitData,
  exportPptxBytes,
  exportSlidesToPdfBytes,
  importPptxBytes,
  type IPptxExportOptions,
  type IPptxImportOptions,
  type ISlideData,
  type ISlideIoAdapter,
  ISlideIoService,
  type ISlidePdfExportOptions,
  type ISlidePrintOptions,
  type ISlideUnitData,
  type SlideUnitModel,
  snapshotToProSlideData,
} from '@yudaocode/univer-slides';
import { FSlideDeck, type FSlidePage } from './f-slide-deck';

export interface ISlideCommandTargetInfo {
  unitId: string;
  subUnitId: string;
  presentation: FSlideDeck;
  slide: FSlidePage;
}

export interface ISlidesPrintResult {
  pdfBytes: Uint8Array;
  html: string;
  pageCount: number;
}

export interface IFUniverSlidesMixin {
  /**
   * Creates a new `UNIVER_SLIDE` presentation unit and returns its `FSlideDeck` (`FPresentation`) facade.
   */
  createSlideDeck(
    data?: Partial<ISlideData> | Partial<ISlideUnitData>,
    options?: ICreateUnitOptions
  ): FSlideDeck;

  /**
   * Returns the currently active `FSlideDeck` (`FPresentation`) facade instance, or `null` if none is active.
   */
  getActiveSlideDeck(): FSlideDeck | null;

  /**
   * Alias of `getActiveSlideDeck()` for presentation API compatibility.
   */
  getActivePresentation(): FSlideDeck | null;

  /**
   * Alias of `createSlideDeck()` for presentation API compatibility.
   */
  createPresentation(
    data?: Partial<ISlideData> | Partial<ISlideUnitData>,
    options?: ICreateUnitOptions
  ): FSlideDeck;

  /**
   * Returns the `FSlideDeck` (`FPresentation`) facade instance for `unitId`, or `null` if not found.
   */
  getSlideDeck(unitId: string): FSlideDeck | null;

  /**
   * Alias of `getSlideDeck(unitId)` for presentation API compatibility.
   */
  getPresentation(unitId: string): FSlideDeck | null;

  /**
   * Resolves the command target `{ unitId, subUnitId, presentation, slide }` for an action or active slide.
   */
  getSlideCommandTarget(action?: {
    unitId?: string;
    subUnitId?: string;
    slideId?: string;
  }): ISlideCommandTargetInfo | null;

  /**
   * Imports an OpenXML `.pptx` binary (`Uint8Array | ArrayBuffer | Blob`) into a new `FSlideDeck` unit.
   */
  importPptx(
    source: Uint8Array | ArrayBuffer | Blob,
    options?: IPptxImportOptions,
    createOptions?: ICreateUnitOptions
  ): Promise<FSlideDeck>;

  /**
   * Imports a `.pptx` binary and returns its normalized `ISlideData` snapshot without creating a unit.
   */
  importSlideToSnapshotAsync(
    source: File | Blob | Uint8Array | ArrayBuffer,
    options?: IPptxImportOptions
  ): Promise<ISlideData>;

  /**
   * Imports a `.pptx` binary, creates a Slide unit, and returns its `unitId`.
   */
  importSlideToUnitIdAsync(
    source: File | Blob | Uint8Array | ArrayBuffer,
    options?: IPptxImportOptions,
    createOptions?: ICreateUnitOptions
  ): Promise<string>;

  /**
   * Exports `unitIdOrDeck` (or the active `FSlideDeck` when omitted, or an `ISlideUnitData` snapshot) to `.pptx` bytes.
   */
  exportPptx(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData | ISlideData,
    options?: IPptxExportOptions
  ): Promise<Uint8Array>;

  /**
   * Exports a Slide snapshot (`ISlideData | ISlideUnitData`) to a `.pptx` `File` (or `Blob`).
   */
  exportSlideBySnapshotAsync(
    snapshot: ISlideData | ISlideUnitData,
    options?: IPptxExportOptions & { fileName?: string }
  ): Promise<File | Blob>;

  /**
   * Exports a Slide unit by `unitId` (or active presentation) to a `.pptx` `File` (or `Blob`).
   */
  exportSlideByUnitIdAsync(
    unitId?: string,
    options?: IPptxExportOptions & { fileName?: string }
  ): Promise<File | Blob>;

  /**
   * Serializes `ISlideData` into normalized snapshot JSON.
   */
  transformSlideDataToSnapshotJsonAsync(
    slideData: ISlideData | ISlideUnitData
  ): Promise<string>;

  /**
   * Parses snapshot JSON back into a normalized `ISlideData` structure.
   */
  transformSnapshotJsonToSlideDataAsync(
    snapshotJson: string | Record<string, unknown>
  ): Promise<ISlideData>;

  /**
   * Exports `unitIdOrDeck` (or the active `FSlideDeck` when omitted, or an `ISlideUnitData` snapshot) to vector PDF bytes.
   */
  exportSlidePdf(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData | ISlideData,
    options?: ISlidePdfExportOptions
  ): Promise<Uint8Array>;

  /**
   * Opens the Slides Print Dialog (if UI command is registered) or triggers print preparation.
   */
  openSlidesPrintDialog(unitId?: string, options?: ISlidePrintOptions): boolean;

  /**
   * Executes Slides printing (`fullPageSlides`, `handout` 1/2/3/4/6/9-up, or `notesPages`) returning `{ pdfBytes, html, pageCount }`.
   */
  printSlidesAsync(
    options?: ISlidePrintOptions & { unitId?: string }
  ): Promise<ISlidesPrintResult>;

  /**
   * Configures or replaces the pluggable Slide IO adapter (`importPptx`, `exportPptx`, `exportPdf`, `onSave`).
   */
  setSlideIoAdapter(adapter: ISlideIoAdapter): void;
}

function isSlideSnapshotObject(val: unknown): val is ISlideUnitData | ISlideData {
  return Boolean(
    val &&
      typeof val === 'object' &&
      !(val instanceof FSlideDeck) &&
      'slideOrder' in val &&
      'slides' in val
  );
}

function wrapPptxBytesAsFileOrBlob(bytes: Uint8Array, name = 'presentation.pptx'): File | Blob {
  const mime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
  const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  const safeName = name.endsWith('.pptx') ? name : `${name}.pptx`;
  if (typeof File !== 'undefined') {
    return new File([ab], safeName, { type: mime });
  }
  return new Blob([ab], { type: mime });
}

export class FUniverSlidesMixin extends FUniver implements IFUniverSlidesMixin {
  override createSlideDeck(
    data?: Partial<ISlideData> | Partial<ISlideUnitData>,
    options?: ICreateUnitOptions
  ): FSlideDeck {
    const model = this._univerInstanceService.createUnit<
      Partial<ISlideData> | Partial<ISlideUnitData>,
      SlideUnitModel
    >(UniverInstanceType.UNIVER_SLIDE, data ?? {}, options);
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
    data?: Partial<ISlideData> | Partial<ISlideUnitData>,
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

  override getSlideCommandTarget(action?: {
    unitId?: string;
    subUnitId?: string;
    slideId?: string;
  }): ISlideCommandTargetInfo | null {
    const presentation = action?.unitId
      ? this.getSlideDeck(action.unitId)
      : this.getActiveSlideDeck();
    if (!presentation) return null;
    const targetSlideId = action?.subUnitId ?? action?.slideId;
    const slide = targetSlideId
      ? presentation.getSlideById(targetSlideId)
      : presentation.getActiveSlide() ?? presentation.getSlideByIndex(0);
    if (!slide) return null;
    return {
      unitId: presentation.getId(),
      subUnitId: slide.getId(),
      presentation,
      slide,
    };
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

  override async importSlideToSnapshotAsync(
    source: File | Blob | Uint8Array | ArrayBuffer,
    options?: IPptxImportOptions
  ): Promise<ISlideData> {
    const snapshot = this._injector.has(ISlideIoService)
      ? await this._injector.get(ISlideIoService).importPptx(source, options)
      : await importPptxBytes(source, options);
    return snapshotToProSlideData(snapshot);
  }

  override async importSlideToUnitIdAsync(
    source: File | Blob | Uint8Array | ArrayBuffer,
    options?: IPptxImportOptions,
    createOptions?: ICreateUnitOptions
  ): Promise<string> {
    const deck = await this.importPptx(source, options, createOptions);
    return deck.getId();
  }

  override async exportPptx(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData | ISlideData,
    options?: IPptxExportOptions
  ): Promise<Uint8Array> {
    if (isSlideSnapshotObject(unitIdOrDeckOrSnapshot)) {
      const normalized = createDefaultSlideUnitData(unitIdOrDeckOrSnapshot);
      return this._injector.has(ISlideIoService)
        ? await this._injector.get(ISlideIoService).exportPptx(normalized, options)
        : await exportPptxBytes(normalized, options);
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

  override async exportSlideBySnapshotAsync(
    snapshot: ISlideData | ISlideUnitData,
    options?: IPptxExportOptions & { fileName?: string }
  ): Promise<File | Blob> {
    const bytes = await this.exportPptx(snapshot, options);
    const fileName = options?.fileName ?? snapshot.name ?? 'presentation.pptx';
    return wrapPptxBytesAsFileOrBlob(bytes, fileName);
  }

  override async exportSlideByUnitIdAsync(
    unitId?: string,
    options?: IPptxExportOptions & { fileName?: string }
  ): Promise<File | Blob> {
    const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
    if (!deck) {
      throw new Error('[UniverSlides] No matching Slide deck found for exportSlideByUnitIdAsync().');
    }
    const bytes = await deck.exportPptx(options);
    const fileName = options?.fileName ?? deck.getName() ?? 'presentation.pptx';
    return wrapPptxBytesAsFileOrBlob(bytes, fileName);
  }

  override async transformSlideDataToSnapshotJsonAsync(
    slideData: ISlideData | ISlideUnitData
  ): Promise<string> {
    const normalized = createDefaultSlideUnitData(slideData);
    return JSON.stringify(snapshotToProSlideData(normalized));
  }

  override async transformSnapshotJsonToSlideDataAsync(
    snapshotJson: string | Record<string, unknown>
  ): Promise<ISlideData> {
    const parsed =
      typeof snapshotJson === 'string'
        ? (JSON.parse(snapshotJson) as Partial<ISlideData>)
        : (snapshotJson as Partial<ISlideData>);
    const normalized = createDefaultSlideUnitData(parsed);
    return snapshotToProSlideData(normalized);
  }

  override async exportSlidePdf(
    unitIdOrDeckOrSnapshot?: string | FSlideDeck | ISlideUnitData | ISlideData,
    options?: ISlidePdfExportOptions
  ): Promise<Uint8Array> {
    if (isSlideSnapshotObject(unitIdOrDeckOrSnapshot)) {
      const normalized = createDefaultSlideUnitData(unitIdOrDeckOrSnapshot);
      return this._injector.has(ISlideIoService)
        ? await this._injector.get(ISlideIoService).exportPdf(normalized, options)
        : await exportSlidesToPdfBytes(normalized, options);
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

  override openSlidesPrintDialog(unitId?: string, options?: ISlidePrintOptions): boolean {
    const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
    if (!deck) return false;
    const commandService = this._injector.get(ICommandService);
    if (commandService.hasCommand('slides-ui.operation.open-print-dialog')) {
      return Boolean(
        commandService.syncExecuteCommand('slides-ui.operation.open-print-dialog', {
          unitId: deck.getId(),
          options,
        })
      );
    }
    return true;
  }

  override async printSlidesAsync(
    options?: ISlidePrintOptions & { unitId?: string }
  ): Promise<ISlidesPrintResult> {
    const deck = options?.unitId ? this.getSlideDeck(options.unitId) : this.getActiveSlideDeck();
    if (!deck) {
      throw new Error('[UniverSlides] No active or matching Slide deck found for printSlidesAsync().');
    }
    const snapshot = deck.save();
    const html = buildSlidesPrintHtml(snapshot, options);
    const pdfBytes = await exportSlidesToPdfBytes(snapshot, {
      includeHiddenSlides: options?.includeHidden,
      printOptions: options,
    });
    const pageMatches = html.match(/class="print-page\b/g);
    return {
      pdfBytes,
      html,
      pageCount: pageMatches ? pageMatches.length : 1,
    };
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
