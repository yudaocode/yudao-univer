import {
  generateRandomId,
  ICommandService,
  Inject,
  Injector,
  IUndoRedoService,
  IUniverInstanceService,
  Tools,
} from '@univerjs/core';
import {
  AddSlideCommentCommand,
  AddSlideElementCommand,
  AddSlidePageCommand,
  AddSlideSectionCommand,
  AlignSlideElementsCommand,
  canEditSlideObject,
  canEditSlidePage,
  canEditSlidePresentation,
  checkSlideDeckSpellingAndTerms,
  compileSlidesWithDataset,
  countSlideTextMatches,
  DeleteSlideCommentCommand,
  DeleteSlideElementsCommand,
  DeleteSlidePageCommand,
  DuplicateSlidePageCommand,
  exportAllSlidesToImages,
  exportSlidePageToDataUrl,
  extractSlideDatasetCodes,
  FindAndReplaceSlideTextCommand,
  findSlideDeckText,
  getSlideEffectiveReadingOrder,
  GroupSlideElementsCommand,
  type ICompileSlideTemplateOptions,
  inspectSlideDeckAccessibility,
  type IPptxExportOptions,
  type ISlideAccessibilityInspectionResult,
  type ISlideAnimation,
  type ISlideChartElement,
  type ISlideChartSeries,
  type ISlideCommentThread,
  type ISlideDatasetExtractionResult,
  type ISlideDeckPermissionConfig,
  type ISlideElement,
  type ISlideExportedImageItem,
  type ISlideFindMatch,
  type ISlideFindOptions,
  type ISlideGroupElement,
  type ISlideImageExportOptions,
  ISlideIoService,
  type ISlideMediaBookmark,
  type ISlideMediaElement,
  type ISlidePage,
  type ISlidePdfExportOptions,
  type ISlideShapeElement,
  type ISlideShowSettings,
  type ISlideSpellCheckOptions,
  type ISlideSpellCheckResult,
  type ISlideTableCell,
  type ISlideTableElement,
  type ISlideTheme,
  type ISlideTransition,
  type ISlideUnitData,
  type IUpdateSlideLayoutCommandParams,
  type IUpdateSlideMasterCommandParams,
  MergeSlideShapesCommand,
  ReorderSlidePagesCommand,
  ReorderSlideReadingOrderCommand,
  ReplaceSlideSnapshotCommand,
  ReplySlideCommentCommand,
  ResolveSlideCommentCommand,
  SetActiveSlidePageCommand,
  SetSlideAnimationsCommand,
  SetSlidePermissionsCommand,
  SetSlideSizeCommand,
  type SlideChartType,
  type SlideElementAlignMode,
  type SlideElementType,
  type SlideLayoutType,
  type SlideShapeBooleanMode,
  type SlideSizePreset,
  type SlideUnitModel,
  UngroupSlideElementsCommand,
  UpdateSlideElementsCommand,
  UpdateSlideLayoutCommand,
  UpdateSlideMasterCommand,
  UpdateSlidePagePropsCommand,
  UpdateSlideShowSettingsCommand,
  UpdateSlideThemeCommand,
} from '@yudaocode/univer-slides';

export class FGroup {
  constructor(
    private readonly _model: SlideUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _slideId: string,
    private readonly _groupId: string
  ) {}

  getId(): string {
    return this._groupId;
  }

  getSlideId(): string {
    return this._slideId;
  }

  getData(): ISlideGroupElement | undefined {
    const el = this._model.getElement(this._slideId, this._groupId);
    return el && el.type === 'group' ? el : undefined;
  }

  getBounds(): { x: number; y: number; width: number; height: number } {
    const grp = this.getData();
    return {
      x: grp?.x ?? 0,
      y: grp?.y ?? 0,
      width: grp?.width ?? 0,
      height: grp?.height ?? 0,
    };
  }

  getChildren(): ISlideElement[] {
    return this.getData()?.children ?? [];
  }

  setPosition(x: number, y: number): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: this._groupId, patch: { x, y } }],
      })
    );
  }

  moveTo(x: number, y: number): boolean {
    return this.setPosition(x, y);
  }

  resize(width: number, height: number): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: this._groupId, patch: { width, height } }],
      })
    );
  }

  setBounds(bounds: { x?: number; y?: number; width?: number; height?: number }): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: this._groupId, patch: bounds }],
      })
    );
  }

  ungroup(): ISlideElement[] {
    const beforeIds = new Set(this._model.getSlide(this._slideId)?.elementOrder ?? []);
    const ok = this._commandService.syncExecuteCommand(UngroupSlideElementsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      groupId: this._groupId,
    });
    if (!ok) return [];
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el) => !beforeIds.has(el.id));
  }
}

export class FPresentationPermission {
  constructor(
    private readonly _model: SlideUnitModel,
    private readonly _commandService: ICommandService
  ) {}

  getConfig(): ISlideDeckPermissionConfig {
    return this._model.save().permissions ?? {};
  }

  private _patch(patch: Partial<ISlideDeckPermissionConfig>): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(SetSlidePermissionsCommand.id, {
        unitId: this._model.getUnitId(),
        patch,
      })
    );
  }

  isReadOnly(): boolean {
    return Boolean(this.getConfig().readOnly);
  }

  setReadOnly(readOnly: boolean): boolean {
    return this._patch({ readOnly });
  }

  getProtectedSlideIds(): string[] {
    return [...(this.getConfig().protectedSlideIds ?? [])];
  }

  isSlideProtected(slideId: string): boolean {
    return Boolean(this.getConfig().protectedSlideIds?.includes(slideId));
  }

  protectSlide(slideId: string): boolean {
    const cur = new Set(this.getConfig().protectedSlideIds ?? []);
    cur.add(slideId);
    return this._patch({ protectedSlideIds: Array.from(cur) });
  }

  unprotectSlide(slideId: string): boolean {
    const next = (this.getConfig().protectedSlideIds ?? []).filter((id) => id !== slideId);
    return this._patch({ protectedSlideIds: next });
  }

  getAllowedEditors(): string[] {
    return [...(this.getConfig().allowedEditors ?? [])];
  }

  setAllowedEditors(allowedEditors: string[], currentActor?: string): boolean {
    return this._patch({
      allowedEditors: [...allowedEditors],
      ...(currentActor !== undefined ? { currentActor } : {}),
    });
  }

  setCurrentActor(currentActor?: string): boolean {
    return this._patch({ currentActor });
  }

  canEdit(actor?: string): boolean {
    return canEditSlidePresentation(this.getConfig(), actor);
  }

  canEditSlide(slideId: string, actor?: string): boolean {
    return canEditSlidePage(this._model.save(), slideId, actor);
  }
}

export class FSlideObjectPermission {
  constructor(
    private readonly _model: SlideUnitModel,
    private readonly _commandService: ICommandService,
    private readonly _slideId: string,
    private readonly _elementId: string
  ) {}

  getSlideId(): string {
    return this._slideId;
  }

  getElementId(): string {
    return this._elementId;
  }

  isLocked(): boolean {
    const snap = this._model.save();
    if (snap.permissions?.lockedElementIds?.includes(this._elementId)) return true;
    return Boolean(snap.slides[this._slideId]?.elements[this._elementId]?.locked);
  }

  setLocked(locked: boolean): boolean {
    const snap = this._model.save();
    const curSet = new Set(snap.permissions?.lockedElementIds ?? []);
    if (locked) curSet.add(this._elementId);
    else curSet.delete(this._elementId);

    return Boolean(
      this._commandService.syncExecuteCommand(SetSlidePermissionsCommand.id, {
        unitId: this._model.getUnitId(),
        patch: { lockedElementIds: Array.from(curSet) },
      })
    );
  }

  lock(): boolean {
    return this.setLocked(true);
  }

  unlock(): boolean {
    return this.setLocked(false);
  }

  canEdit(actor?: string): boolean {
    return canEditSlideObject(this._model.save(), this._slideId, this._elementId, actor);
  }
}

export class FPageElement {
  constructor(
    protected readonly _model: SlideUnitModel,
    protected readonly _commandService: ICommandService,
    protected readonly _slideId: string,
    protected readonly _elementId: string
  ) {}

  getId(): string {
    return this._elementId;
  }

  getSlideId(): string {
    return this._slideId;
  }

  getData(): ISlideElement | undefined {
    return this._model.getElement(this._slideId, this._elementId);
  }

  getType(): SlideElementType {
    return this.getData()?.type ?? 'shape';
  }

  getBounds(): { x: number; y: number; width: number; height: number } {
    const el = this.getData();
    return {
      x: el?.x ?? 0,
      y: el?.y ?? 0,
      width: el?.width ?? 0,
      height: el?.height ?? 0,
    };
  }

  setBounds(bounds: { x?: number; y?: number; width?: number; height?: number }): boolean {
    const patch: Partial<ISlideElement> = {};
    if (bounds.x !== undefined) patch.x = bounds.x;
    if (bounds.y !== undefined) patch.y = bounds.y;
    if (bounds.width !== undefined) patch.width = bounds.width;
    if (bounds.height !== undefined) patch.height = bounds.height;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: this._elementId, patch }],
      })
    );
  }

  getRotation(): number {
    return this.getData()?.rotation ?? 0;
  }

  setRotation(deg: number): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: this._elementId, patch: { rotation: deg } }],
      })
    );
  }

  getAltText(): string {
    return this.getData()?.altText ?? '';
  }

  isDecorative(): boolean {
    return Boolean(this.getData()?.isDecorative);
  }

  setAltText(alt: string, isDecorative?: boolean): boolean {
    const patch: Partial<ISlideElement> = {
      altText: alt,
      ...(isDecorative !== undefined ? { isDecorative } : {}),
    };
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [{ id: this._elementId, patch }],
      })
    );
  }

  remove(): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        elementIds: [this._elementId],
      })
    );
  }

  getObjectPermission(): FSlideObjectPermission {
    return new FSlideObjectPermission(
      this._model,
      this._commandService,
      this._slideId,
      this._elementId
    );
  }
}

export class FSlideChart extends FPageElement {
  getChartData(): ISlideChartElement | undefined {
    const el = this.getData();
    return el && el.type === 'chart' ? el : undefined;
  }

  getChartType(): SlideChartType {
    return this.getChartData()?.chartType ?? 'column';
  }

  setChartType(type: SlideChartType): boolean {
    if (!this.getChartData()) return false;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: { chartType: type } as Partial<ISlideChartElement>,
          },
        ],
      })
    );
  }

  getTitle(): string {
    return this.getChartData()?.title ?? '';
  }

  setTitle(title: string): boolean {
    if (!this.getChartData()) return false;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: { title } as Partial<ISlideChartElement>,
          },
        ],
      })
    );
  }

  getCategories(): string[] {
    return [...(this.getChartData()?.categories ?? [])];
  }

  getSeries(): ISlideChartSeries[] {
    return Tools.deepClone(this.getChartData()?.series ?? []);
  }

  setSeries(categories: string[], series: ISlideChartSeries[]): boolean {
    if (!this.getChartData()) return false;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: {
              categories: [...categories],
              series: Tools.deepClone(series),
            } as Partial<ISlideChartElement>,
          },
        ],
      })
    );
  }
}

export class FSlideTableCell {
  constructor(
    private readonly _table: FSlideTable,
    private readonly _row: number,
    private readonly _col: number
  ) {}

  getRow(): number {
    return this._row;
  }

  getColumn(): number {
    return this._col;
  }

  getData(): ISlideTableCell | undefined {
    const cell = this._table.getTableData()?.cells?.[this._row]?.[this._col];
    return cell ? Tools.deepClone(cell) : undefined;
  }

  getText(): string {
    return this._table.getTableData()?.cells?.[this._row]?.[this._col]?.text ?? '';
  }

  setText(text: string): boolean {
    return this._table.setCellText(this._row, this._col, text);
  }
}

export class FSlideTable extends FPageElement {
  getTableData(): ISlideTableElement | undefined {
    const el = this.getData();
    return el && el.type === 'table' ? el : undefined;
  }

  getRowCount(): number {
    const tbl = this.getTableData();
    return tbl ? (tbl.rows ?? tbl.cells.length) : 0;
  }

  getColumnCount(): number {
    const tbl = this.getTableData();
    return tbl ? (tbl.cols ?? (tbl.cells[0]?.length ?? 0)) : 0;
  }

  getCell(r: number, c: number): FSlideTableCell {
    return new FSlideTableCell(this, r, c);
  }

  setCellText(r: number, c: number, text: string): boolean {
    const tbl = this.getTableData();
    if (!tbl) return false;
    const rowCount = tbl.rows ?? tbl.cells.length;
    const colCount = tbl.cols ?? (tbl.cells[0]?.length ?? 0);
    if (r < 0 || c < 0 || r >= rowCount || c >= colCount) return false;

    const nextCells = Tools.deepClone(tbl.cells);
    if (!nextCells[r]) {
      nextCells[r] = Array.from({ length: colCount }, () => ({ text: '' }));
    }
    nextCells[r][c] = {
      ...(nextCells[r][c] ?? { text: '' }),
      text,
    };

    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: { cells: nextCells } as Partial<ISlideTableElement>,
          },
        ],
      })
    );
  }
}

export class FSlideMedia extends FPageElement {
  getMediaData(): ISlideMediaElement | undefined {
    const el = this.getData();
    return el && (el.type === 'video' || el.type === 'audio') ? el : undefined;
  }

  getTrim(): { trimStartSec?: number; trimEndSec?: number } {
    const media = this.getMediaData();
    return {
      ...(media?.trimStartSec !== undefined ? { trimStartSec: media.trimStartSec } : {}),
      ...(media?.trimEndSec !== undefined ? { trimEndSec: media.trimEndSec } : {}),
    };
  }

  setTrim(startSec?: number, endSec?: number): boolean {
    if (!this.getMediaData()) return false;
    const normStart = startSec !== undefined ? Math.max(0, startSec) : undefined;
    const normEnd =
      endSec !== undefined ? Math.max(normStart ?? 0, endSec) : undefined;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: {
              trimStartSec: normStart,
              trimEndSec: normEnd,
            } as Partial<ISlideMediaElement>,
          },
        ],
      })
    );
  }

  getFade(): { fadeInMs?: number; fadeOutMs?: number } {
    const media = this.getMediaData();
    return {
      ...(media?.fadeInMs !== undefined ? { fadeInMs: media.fadeInMs } : {}),
      ...(media?.fadeOutMs !== undefined ? { fadeOutMs: media.fadeOutMs } : {}),
    };
  }

  setFade(fadeInMs?: number, fadeOutMs?: number): boolean {
    if (!this.getMediaData()) return false;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: {
              fadeInMs: fadeInMs !== undefined ? Math.max(0, Math.round(fadeInMs)) : undefined,
              fadeOutMs: fadeOutMs !== undefined ? Math.max(0, Math.round(fadeOutMs)) : undefined,
            } as Partial<ISlideMediaElement>,
          },
        ],
      })
    );
  }

  getVolume(): number {
    return this.getMediaData()?.volume ?? 1;
  }

  setVolume(volume: number): boolean {
    if (!this.getMediaData()) return false;
    const clamped = Number.isFinite(volume) ? Math.max(0, Math.min(1, volume)) : 1;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: { volume: clamped } as Partial<ISlideMediaElement>,
          },
        ],
      })
    );
  }

  getBookmarks(): ISlideMediaBookmark[] {
    return Tools.deepClone(this.getMediaData()?.bookmarks ?? []);
  }

  addBookmark(timeSec: number, label: string, id?: string): ISlideMediaBookmark | null {
    const media = this.getMediaData();
    if (!media) return null;
    const bookmark: ISlideMediaBookmark = {
      id: id || `bmk-${generateRandomId(6)}`,
      timeSec: Math.max(0, Number((Number.isFinite(timeSec) ? timeSec : 0).toFixed(3))),
      label: String(label ?? '').trim() || 'Bookmark',
    };
    const nextBookmarks = [...Tools.deepClone(media.bookmarks ?? []), bookmark].sort(
      (a, b) => a.timeSec - b.timeSec
    );
    const ok = this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      updates: [
        {
          id: this._elementId,
          patch: { bookmarks: nextBookmarks } as Partial<ISlideMediaElement>,
        },
      ],
    });
    return ok ? Tools.deepClone(bookmark) : null;
  }

  removeBookmark(bookmarkId: string): boolean {
    const media = this.getMediaData();
    if (!media || !media.bookmarks?.some((b) => b.id === bookmarkId)) return false;
    const nextBookmarks = media.bookmarks.filter((b) => b.id !== bookmarkId);
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: { bookmarks: nextBookmarks } as Partial<ISlideMediaElement>,
          },
        ],
      })
    );
  }

  clearBookmarks(): boolean {
    if (!this.getMediaData()) return false;
    return Boolean(
      this._commandService.syncExecuteCommand(UpdateSlideElementsCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        updates: [
          {
            id: this._elementId,
            patch: { bookmarks: [] } as Partial<ISlideMediaElement>,
          },
        ],
      })
    );
  }
}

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

  private _wrapPageElement(el: ISlideElement): FPageElement {
    if (el.type === 'chart') {
      return new FSlideChart(this._model, this._commandService, this._slideId, el.id);
    }
    if (el.type === 'table') {
      return new FSlideTable(this._model, this._commandService, this._slideId, el.id);
    }
    if (el.type === 'video' || el.type === 'audio') {
      return new FSlideMedia(this._model, this._commandService, this._slideId, el.id);
    }
    return new FPageElement(this._model, this._commandService, this._slideId, el.id);
  }

  getElements(): ISlideElement[] {
    return this._model.getSlideElementsOrdered(this._slideId);
  }

  getPageElements(): FPageElement[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .map((el) => this._wrapPageElement(el));
  }

  getPageElementById(id: string): FPageElement | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el) return null;
    return this._wrapPageElement(el);
  }

  getChartById(id: string): FSlideChart | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el || el.type !== 'chart') return null;
    return new FSlideChart(this._model, this._commandService, this._slideId, id);
  }

  getTableById(id: string): FSlideTable | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el || el.type !== 'table') return null;
    return new FSlideTable(this._model, this._commandService, this._slideId, id);
  }

  getMediaById(id: string): FSlideMedia | null {
    const el = this._model.getElement(this._slideId, id);
    if (!el || (el.type !== 'video' && el.type !== 'audio')) return null;
    return new FSlideMedia(this._model, this._commandService, this._slideId, id);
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

  getAnimations(): ISlideAnimation[] {
    return Tools.deepClone(this._model.getSlide(this._slideId)?.animations ?? []);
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

  groupElements(elementIds: string[], name?: string): FGroup | null {
    const beforeSet = new Set(this._model.getSlide(this._slideId)?.elementOrder ?? []);
    const ok = this._commandService.syncExecuteCommand(GroupSlideElementsCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementIds,
      name,
    });
    if (!ok) return null;
    const created = this._model
      .getSlideElementsOrdered(this._slideId)
      .find((el): el is ISlideGroupElement => el.type === 'group' && !beforeSet.has(el.id));
    if (!created) return null;
    return new FGroup(this._model, this._commandService, this._slideId, created.id);
  }

  ungroupElement(groupId: string): ISlideElement[] {
    const grp = new FGroup(this._model, this._commandService, this._slideId, groupId);
    return grp.ungroup();
  }

  getGroup(groupId: string): FGroup | null {
    const el = this._model.getElement(this._slideId, groupId);
    if (!el || el.type !== 'group') return null;
    return new FGroup(this._model, this._commandService, this._slideId, groupId);
  }

  getGroups(): FGroup[] {
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el): el is ISlideGroupElement => el.type === 'group')
      .map((el) => new FGroup(this._model, this._commandService, this._slideId, el.id));
  }

  mergeShapes(elementIds: string[], mode: SlideShapeBooleanMode): ISlideShapeElement[] {
    const beforeIds = new Set(this._model.getSlide(this._slideId)?.elementOrder ?? []);
    const ok = this._commandService.syncExecuteCommand(MergeSlideShapesCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      elementIds,
      mode,
    });
    if (!ok) return [];
    return this._model
      .getSlideElementsOrdered(this._slideId)
      .filter((el): el is ISlideShapeElement => el.type === 'shape' && !beforeIds.has(el.id));
  }

  getComments(): ISlideCommentThread[] {
    return [...(this._model.getSlide(this._slideId)?.comments ?? [])];
  }

  addComment(options: {
    text: string;
    author?: string;
    x?: number;
    y?: number;
    elementId?: string;
    id?: string;
  }): ISlideCommentThread | null {
    const ok = this._commandService.syncExecuteCommand(AddSlideCommentCommand.id, {
      unitId: this._model.getUnitId(),
      slideId: this._slideId,
      ...options,
    });
    if (!ok) return null;
    const comments = this.getComments();
    return comments[comments.length - 1] ?? null;
  }

  replyComment(commentId: string, text: string, author?: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ReplySlideCommentCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        commentId,
        text,
        author,
      })
    );
  }

  resolveComment(commentId: string, resolved = true): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ResolveSlideCommentCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        commentId,
        resolved,
      })
    );
  }

  deleteComment(commentId: string): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(DeleteSlideCommentCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        commentId,
      })
    );
  }

  getReadingOrder(): string[] {
    const slide = this._model.getSlide(this._slideId);
    return slide ? getSlideEffectiveReadingOrder(slide) : [];
  }

  setReadingOrder(readingOrder: string[], syncElementOrder = true): boolean {
    return Boolean(
      this._commandService.syncExecuteCommand(ReorderSlideReadingOrderCommand.id, {
        unitId: this._model.getUnitId(),
        slideId: this._slideId,
        readingOrder,
        syncElementOrder,
      })
    );
  }

  isProtected(): boolean {
    return Boolean(this._model.save().permissions?.protectedSlideIds?.includes(this._slideId));
  }

  setProtected(protectedState: boolean): boolean {
    const perm = new FPresentationPermission(this._model, this._commandService);
    return protectedState ? perm.protectSlide(this._slideId) : perm.unprotectSlide(this._slideId);
  }

  getObjectPermission(elementId: string): FSlideObjectPermission {
    return new FSlideObjectPermission(
      this._model,
      this._commandService,
      this._slideId,
      elementId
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

  appendSlide(layoutId?: string | SlideLayoutType, title?: string): FSlidePage | null {
    return this.addSlide({ layoutId, title });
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

  groupElements(elementIds: string[], slideId?: string, name?: string): FGroup | null {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    const page = this.getSlideById(targetSlideId);
    return page ? page.groupElements(elementIds, name) : null;
  }

  ungroupElement(groupId: string, slideId?: string): ISlideElement[] {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    const page = this.getSlideById(targetSlideId);
    return page ? page.ungroupElement(groupId) : [];
  }

  mergeShapes(
    elementIds: string[],
    mode: SlideShapeBooleanMode,
    slideId?: string
  ): ISlideShapeElement[] {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    const page = this.getSlideById(targetSlideId);
    return page ? page.mergeShapes(elementIds, mode) : [];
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

  findText(query: string, options?: ISlideFindOptions): ISlideFindMatch[] {
    return findSlideDeckText(this._slideModel.save(), query, options);
  }

  findAndReplace(
    findText: string,
    replaceText: string,
    options?: ISlideFindOptions
  ): number {
    const matches = countSlideTextMatches(this._slideModel.save(), findText, options);
    const titleMatches = options?.slideId
      ? 0
      : this._slideModel
          .getSlidesOrdered()
          .filter((s) => (s.title || '').toLowerCase().includes(findText.toLowerCase())).length;
    if (matches === 0 && titleMatches === 0) return 0;
    const ok = this._commandService.syncExecuteCommand(FindAndReplaceSlideTextCommand.id, {
      unitId: this.getId(),
      findText,
      replaceText,
      ...options,
    });
    return ok ? Math.max(1, matches) : 0;
  }

  replaceText(
    findText: string,
    replaceText: string,
    options?: ISlideFindOptions
  ): number {
    return this.findAndReplace(findText, replaceText, options);
  }

  inspectAccessibility(): ISlideAccessibilityInspectionResult {
    return inspectSlideDeckAccessibility(this._slideModel);
  }

  checkSpellingAndTerms(options?: ISlideSpellCheckOptions): ISlideSpellCheckResult {
    return checkSlideDeckSpellingAndTerms(this._slideModel.save(), options);
  }

  getPermission(): FPresentationPermission {
    return new FPresentationPermission(this._slideModel, this._commandService);
  }

  getObjectPermission(elementId: string, slideId?: string): FSlideObjectPermission {
    const targetSlideId = slideId ?? this._slideModel.getActiveSlideId();
    return new FSlideObjectPermission(
      this._slideModel,
      this._commandService,
      targetSlideId,
      elementId
    );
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

export { FSlideDeck as FPresentation, FSlidePage as FSlide };
