import {
  ICommandService,
  type ICreateUnitOptions,
  type Injector,
  UniverInstanceType,
} from '@univerjs/core';
import { FUniver } from '@univerjs/core/facade';
import {
  AddSlideElementCommand,
  AddSlidePageCommand,
  buildSlidesPrintHtml,
  createDefaultSlideUnitData,
  DeleteSlideElementsCommand,
  DeleteSlidePageCommand,
  DuplicateSlidePageCommand,
  exportPptxBytes,
  exportSlidesToPdfBytes,
  FormulaShapeResultStatus,
  importPptxBytes,
  type IPptxExportOptions,
  type IPptxImportOptions,
  type ISlideData,
  type ISlideIoAdapter,
  ISlideIoService,
  type ISlidePdfExportOptions,
  type ISlidePrintOptions,
  type ISlideUnitData,
  ReorderSlidePagesCommand,
  SetActiveSlidePageCommand,
  type SlideUnitModel,
  snapshotToProSlideData,
  UpdateSlideElementsCommand,
} from '@yudaocode/univer-slides';
import { FSlideDeck, type FSlidePage } from './f-slide-deck';
import type { IFormulaShapeResult } from './f-event';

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
  override _initialize(injector: Injector): void {
    const commandService = injector.get(ICommandService);
    const prevFormulaResults = new Map<string, IFormulaShapeResult>();
    this.disposeWithMe(
      commandService.onCommandExecuted((commandInfo) => {
        const params = (commandInfo.params ?? {}) as Record<string, unknown>;
        const unitId =
          typeof params.unitId === 'string'
            ? params.unitId
            : this.getActiveSlideDeck()?.getId() ?? '';

        if (
          commandInfo.id === AddSlidePageCommand.id ||
          commandInfo.id === DuplicateSlidePageCommand.id
        ) {
          const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
          const slide = deck?.getActiveSlide() ?? null;
          if (deck && slide) {
            this.fireEvent(this.Event.SlideCreated, {
              unitId: deck.getId(),
              slideId: slide.getId(),
              presentation: deck,
              slide,
            });
          }
        } else if (commandInfo.id === DeleteSlidePageCommand.id) {
          const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
          const slideId = typeof params.slideId === 'string' ? params.slideId : '';
          if (unitId) {
            this.fireEvent(this.Event.SlideDeleted, {
              unitId,
              slideId,
              presentation: deck,
            });
          }
        } else if (commandInfo.id === ReorderSlidePagesCommand.id) {
          const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
          const slideId = typeof params.slideId === 'string' ? params.slideId : '';
          if (unitId) {
            this.fireEvent(this.Event.SlideMoved, {
              unitId,
              slideId,
              presentation: deck,
              index: typeof params.toIndex === 'number' ? params.toIndex : undefined,
            });
          }
        } else if (commandInfo.id === SetActiveSlidePageCommand.id) {
          const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
          const slideId = typeof params.slideId === 'string' ? params.slideId : '';
          if (deck && slideId) {
            this.fireEvent(this.Event.ActiveSlideChanged, {
              unitId: deck.getId(),
              slideId,
              presentation: deck,
              slide: deck.getSlideById(slideId),
            });
          }
        } else if (commandInfo.id === AddSlideElementCommand.id) {
          const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
          const slideId =
            typeof params.slideId === 'string'
              ? params.slideId
              : deck?.getActiveSlide()?.getId() ?? '';
          const slide = deck && slideId ? deck.getSlideById(slideId) : null;
          const elParam = params.element as { id?: string } | undefined;
          const elements = slide?.getElements() ?? [];
          const addedEl =
            (elParam?.id ? slide?.getElementById(elParam.id) : null) ??
            elements[elements.length - 1] ??
            null;
          if (deck && slide && addedEl) {
            this.fireEvent(this.Event.SlideElementAdded, {
              unitId: deck.getId(),
              slideId: slide.getId(),
              elementIds: [addedEl.getId()],
              presentation: deck,
              slide,
              element: addedEl,
            });
          }
        } else if (commandInfo.id === UpdateSlideElementsCommand.id) {
          const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
          const slideId =
            typeof params.slideId === 'string'
              ? params.slideId
              : deck?.getActiveSlide()?.getId() ?? '';
          const slide = deck && slideId ? deck.getSlideById(slideId) : null;
          const updates = Array.isArray(params.updates)
            ? (params.updates as Array<{ id: string; patch?: Record<string, unknown> }>)
            : [];
          if (deck && slide && updates.length > 0) {
            const ids = updates.map((u) => u.id);
            this.fireEvent(this.Event.SlideElementUpdated, {
              unitId: deck.getId(),
              slideId: slide.getId(),
              elementIds: ids,
              presentation: deck,
              slide,
              element: ids[0] ? slide.getElementById(ids[0]) : null,
            });
            for (const upd of updates) {
              const elData = slide.getData()?.elements?.[upd.id];
              const fb = elData?.shapeData?.formulaBinding;
              if (fb && typeof fb.formula === 'string') {
                const status = !fb.formula.trim()
                  ? FormulaShapeResultStatus.EMPTY
                  : fb.lastValue?.value === undefined
                    ? FormulaShapeResultStatus.PENDING
                    : String(fb.lastValue.formatted ?? '').startsWith('#')
                      ? FormulaShapeResultStatus.ERROR
                      : FormulaShapeResultStatus.SUCCESS;
                const displayText = String(
                  fb.lastValue?.formatted ?? fb.lastValue?.value ?? ''
                );
                const nextResult: IFormulaShapeResult = {
                  status,
                  value: fb.lastValue?.value ?? null,
                  displayText,
                  formatted: fb.lastValue?.formatted,
                };
                const cacheKey = `${deck.getId()}:${slide.getId()}:${upd.id}`;
                const previousResult: IFormulaShapeResult = prevFormulaResults.get(cacheKey) ?? {
                  status: FormulaShapeResultStatus.EMPTY,
                  value: null,
                  displayText: '',
                };
                prevFormulaResults.set(cacheKey, nextResult);
                const liveShape = slide.getShape(upd.id);
                this.fireEvent(this.Event.FormulaShapeResultChanged, {
                  shape: liveShape,
                  shapeRef: {
                    unitId: deck.getId(),
                    subUnitId: slide.getId(),
                    shapeId: upd.id,
                    elementId: upd.id,
                  },
                  result: nextResult,
                  previousResult,
                  unitId: deck.getId(),
                  subUnitId: slide.getId(),
                  pageId: slide.getId(),
                  elementId: upd.id,
                  formula: fb.formula,
                  status,
                  value: fb.lastValue?.value,
                  formatted: fb.lastValue?.formatted,
                });
              }
            }
          }
        } else if (commandInfo.id === DeleteSlideElementsCommand.id) {
          const deck = unitId ? this.getSlideDeck(unitId) : this.getActiveSlideDeck();
          const slideId =
            typeof params.slideId === 'string'
              ? params.slideId
              : deck?.getActiveSlide()?.getId() ?? '';
          const elementIds = Array.isArray(params.elementIds)
            ? (params.elementIds as string[])
            : [];
          if (deck && slideId && elementIds.length > 0) {
            this.fireEvent(this.Event.SlideElementRemoved, {
              unitId: deck.getId(),
              slideId,
              elementIds,
              presentation: deck,
              slide: deck.getSlideById(slideId),
            });
          }
        } else if (
          commandInfo.id === 'slide.operation.presentation.start' ||
          commandInfo.id === 'slides-ui.operation.start-slideshow'
        ) {
          const deck = this.getActiveSlideDeck();
          if (deck) {
            this.fireEvent(this.Event.SlidePresentationStarted, {
              unitId: deck.getId(),
              slideId: deck.getActiveSlide()?.getId(),
              presentation: deck,
            });
          }
        } else if (commandInfo.id === 'slide.operation.presentation.stop') {
          const deck = this.getActiveSlideDeck();
          if (deck) {
            this.fireEvent(this.Event.SlidePresentationEnded, {
              unitId: deck.getId(),
              slideId: deck.getActiveSlide()?.getId(),
              presentation: deck,
            });
          }
        }
      })
    );
  }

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

    const beforeParams = {
      unitId: deck.getId(),
      presentation: deck,
      options,
    };
    this.fireEvent(this.Event.BeforeSlidePrint, beforeParams);
    if ((beforeParams as { cancel?: boolean }).cancel) {
      return false;
    }

    const commandService = this._injector.get(ICommandService);
    for (const cmdId of ['slides-ui.operation.open-print-dialog', 'slide.operation.open-print-dialog']) {
      if (commandService.hasCommand(cmdId)) {
        return Boolean(
          commandService.syncExecuteCommand(cmdId, {
            unitId: deck.getId(),
            options,
          })
        );
      }
    }

    if (typeof window !== 'undefined' && typeof window.print === 'function') {
      try {
        window.print();
        return true;
      } catch {
        return false;
      }
    }

    return false;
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
