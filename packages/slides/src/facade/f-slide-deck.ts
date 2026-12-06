import { ICommandService, Inject, Injector, IUndoRedoService, IUniverInstanceService } from '@univerjs/core';
import {
  AddSlideElementCommand,
  AddSlidePageCommand,
  AddSlideSectionCommand,
  AlignSlideElementsCommand,
  compileSlidesWithDataset,
  countSlideTextMatches,
  DeleteSlideElementsCommand,
  DeleteSlidePageCommand,
  DuplicateSlidePageCommand,
  exportAllSlidesToImages,
  exportSlidePageToDataUrl,
  extractSlideDatasetCodes,
  FindAndReplaceSlideTextCommand,
  type ICompileSlideTemplateOptions,
  type IPptxExportOptions,
  type ISlideAnimation,
  type ISlideDatasetExtractionResult,
  type ISlideElement,
  type ISlideExportedImageItem,
  type ISlideImageExportOptions,
  ISlideIoService,
  type ISlidePage,
  type ISlidePdfExportOptions,
  type ISlideShowSettings,
  type ISlideTheme,
  type ISlideTransition,
  type ISlideUnitData,
  type IUpdateSlideLayoutCommandParams,
  type IUpdateSlideMasterCommandParams,
  ReorderSlidePagesCommand,
  ReplaceSlideSnapshotCommand,
  SetActiveSlidePageCommand,
  SetSlideAnimationsCommand,
  SetSlideSizeCommand,
  type SlideElementAlignMode,
  type SlideElementType,
  type SlideLayoutType,
  type SlideSizePreset,
  type SlideUnitModel,
  UpdateSlideElementsCommand,
  UpdateSlideLayoutCommand,
  UpdateSlideMasterCommand,
  UpdateSlidePagePropsCommand,
  UpdateSlideShowSettingsCommand,
  UpdateSlideThemeCommand,
} from '@yudaocode/univer-slides';

export class FSlidePage {
  constructor(
    private readonly _model: SlideUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _slideId: string
  ) {}

  getId(): string {
    return this._slideId;
  }

  getData(): ISlidePage | undefined {
    return this._model.getSlide(this._slideId);
  }

  getTitle(): string {
    return this._model.getSlide(this._slideId)?.title ?? '';
  }

  setTitle(title: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { title },
      })
    );
  }

  getSpeakerNotes(): string {
    return this._model.getSlide(this._slideId)?.speakerNotes ?? '';
  }

  setSpeakerNotes(speakerNotes: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { speakerNotes },
      })
    );
  }

  isHidden(): boolean {
    return Boolean(this._model.getSlide(this._slideId)?.hidden);
  }

  setHidden(hidden: boolean): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { hidden },
      })
    );
  }

  setTransition(transition: ISlideTransition): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlidePagePropsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        patch: { transition },
      })
    );
  }

  getElements(): ISlideElement[] {
    return this._model.getSlideElementsOrdered(this._slideId);
  }

  addElement(elementType: SlideElementType, element?: Partial<ISlideElement>): ISlideElement | null {
    const ok = this._commandService.syncExecuteCommand(AddSlideElementCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementType,
      element,
    });
    if (!ok) return null;
    const ordered = this._model.getSlideElementsOrdered(this._slideId);
    return ordered[ordered.length - 1] ?? null;
  }

  updateElement(elementId: string, patch: Partial<ISlideElement>): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: elementId, patch }],
      })
    );
  }

  deleteElements(elementIds: string[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        elementIds,
      })
    );
  }

  setAnimations(animations: ISlideAnimation[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(SetSlideAnimationsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        animations,
      })
    );
  }
}

export class FSlideDeck {
  constructor(
    private readonly _slideModel: SlideUnitModel,
    @Inject(Injector) private readonly _injector: Injector,
    @ICommandService private readonly _commandService: ICommandService
  ) {}

  getId(): string {
    return this._slideModel.getUnitId();
  }

  getModel(): SlideUnitModel {
    return this._slideModel;
  }

  getName(): string {
    return this._slideModel.getName();
  }

  setName(name: string): void {
    this._slideModel.setName(name);
  }

  getSnapshot(): ISlideUnitData {
    return this._slideModel.save();
  }

  save(): ISlideUnitData {
    return this._slideModel.save();
  }

  getSlideCount(): number {
    return this._slideModel.getSlideOrder().length;
  }

  getSlides(): FSlidePage[] {
    return this._slideModel
      .getSlideOrder()
      .map((slideId) => new FSlidePage(this._slideModel, this._commandService, slideId));
  }

  getSlideById(slideId: string): FSlidePage | null {
    if (!this._slideModel.getSlide(slideId)) return null;
    return new FSlidePage(this._slideModel, this._commandService, slideId);
  }

  getActiveSlide(): FSlidePage | null {
    const active = this._slideModel.getActiveSlide();
    if (!active) return null;
    return new FSlidePage(this._slideModel, this._commandService, active.id);
  }

  setActiveSlide(slideId: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(SetActiveSlidePageCommand.id, {
        unitId: this.getId(),
        slideId,
      })
    );
  }

  addSlide(options?: {
    layoutId?: string | SlideLayoutType;
    title?: string;
    index?: number;
    sectionId?: string;
  }): FSlidePage | null {
    const ok = this._commandService.syncExecuteCommand(AddSlidePageCommand.id, {
      unitId: this.getId(),
      ...options,
    });
    if (!ok) return null;
    return this.getActiveSlide();
  }

  duplicateSlide(slideId?: string): FSlidePage | null {
    const ok = this._commandService.syncExecuteCommand(DuplicateSlidePageCommand.id, {
      unitId: this.getId(),
      slideId,
    });
    if (!ok) return null;
    return this.getActiveSlide();
  }

  deleteSlide(slideId?: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlidePageCommand.id, {
        unitId: this.getId(),
        slideId,
      })
    );
  }

  reorderSlides(slideOrder: string[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ReorderSlidePagesCommand.id, {
        unitId: this.getId(),
        slideOrder,
      })
    );
  }

  addSection(title: string, slideIds?: string[]): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(AddSlideSectionCommand.id, {
        unitId: this.getId(),
        title,
        slideIds,
      })
    );
  }

  alignElements(mode: SlideElementAlignMode, elementIds: string[], slideId?: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(AlignSlideElementsCommand.id, {
        unitId: this.getId(),
        slideId,
        elementIds,
        mode,
      })
    );
  }

  setTheme(theme: ISlideTheme): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideThemeCommand.id, {
        unitId: this.getId(),
        theme,
      })
    );
  }

  setSlideSize(
    preset: SlideSizePreset,
    customDimensions?: { widthPt: number; heightPt: number; scaleElements?: boolean }
  ): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(SetSlideSizeCommand.id, {
        unitId: this.getId(),
        preset,
        widthPt: customDimensions?.widthPt,
        heightPt: customDimensions?.heightPt,
        scaleElements: customDimensions?.scaleElements,
      })
    );
  }

  findAndReplace(
    findText: string,
    replaceText: string,
    options?: { matchCase?: boolean; slideId?: string }
  ): number {
    const matches = countSlideTextMatches(this._slideModel.save(), findText, options);
    if (matches === 0) return 0;
    this._commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
      unitId: this.getId(),
      findText,
      replaceText,
      matchCase: options?.matchCase,
      slideId: options?.slideId,
    });
    return matches;
  }

  undo(): boolean {
    if (!this._injector.has(IUndoRedoService)) return false;
    this._injector.get(IUniverInstanceService).focusUnit(this.getId());
    const ur = this._injector.get(IUndoRedoService);
    const item = ur.pitchTopUndoElement();
    if (!item) return false;
    ur.popUndoToRedo();
    for (const m of item.undoMutations) {
      this._commandService.syncExecuteCommand(m.id, m.params);
    }
    return true;
  }

  redo(): boolean {
    if (!this._injector.has(IUndoRedoService)) return false;
    this._injector.get(IUniverInstanceService).focusUnit(this.getId());
    const ur = this._injector.get(IUndoRedoService);
    const item = ur.pitchTopRedoElement();
    if (!item) return false;
    ur.popRedoToUndo();
    for (const m of item.redoMutations) {
      this._commandService.syncExecuteCommand(m.id, m.params);
    }
    return true;
  }

  extractDatasetCodes(): ISlideDatasetExtractionResult {
    return extractSlideDatasetCodes(this._slideModel.save());
  }

  compileWithDataset(
    datasets: Record<string, unknown>,
    options?: ICompileSlideTemplateOptions & { applyInPlace?: boolean }
  ): ISlideUnitData {
    const compiled = compileSlidesWithDataset(this._slideModel.save(), datasets, options);
    if (options?.applyInPlace !== false) {
      this._commandService.syncExecuteCommand(ReplaceSlideSnapshotCommand.id, {
        unitId: this.getId(),
        snapshot: compiled,
      });
    }
    return compiled;
  }

  async exportPptx(options?: IPptxExportOptions): Promise<Uint8Array> {
    const io = this._injector.get(ISlideIoService);
    return await io.exportPptx(this._slideModel.save(), options);
  }

  async exportPdf(options?: ISlidePdfExportOptions): Promise<Uint8Array> {
    const io = this._injector.get(ISlideIoService);
    return await io.exportPdf(this._slideModel.save(), options);
  }

  updateMaster(
    patch: IUpdateSlideMasterCommandParams['patch'],
    options?: { masterId?: string; propagateBackgroundToSlides?: boolean }
  ): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideMasterCommand.id, {
        unitId: this.getId(),
        masterId: options?.masterId,
        propagateBackgroundToSlides: options?.propagateBackgroundToSlides,
        patch,
      })
    );
  }

  updateLayout(
    layoutId: string | SlideLayoutType,
    patch: IUpdateSlideLayoutCommandParams['patch'],
    options?: { syncExistingSlides?: boolean }
  ): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideLayoutCommand.id, {
        unitId: this.getId(),
        layoutId,
        syncExistingSlides: options?.syncExistingSlides,
        patch,
      })
    );
  }

  updateSlideShowSettings(patch: Partial<ISlideShowSettings>): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideShowSettingsCommand.id, {
        unitId: this.getId(),
        patch,
      })
    );
  }

  async exportSlideImage(slideId: string, options?: ISlideImageExportOptions): Promise<string> {
    return await exportSlidePageToDataUrl(this._slideModel.save(), slideId, options);
  }

  async exportAllSlideImages(
    options?: ISlideImageExportOptions
  ): Promise<ISlideExportedImageItem[]> {
    return await exportAllSlidesToImages(this._slideModel.save(), options);
  }
}
