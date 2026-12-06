import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';

export type SlideInspectorTab = 'page' | 'element' | 'animation' | 'comments';
export type SlidePresenterMode = 'presenter' | 'fullscreen';

export interface ISlideSelectionState {
  unitId: string | null;
  activeSlideId: string | null;
  selectedElementIds: string[];
  editingElementId: string | null;
  editingTableCell: { elementId: string; row: number; col: number } | null;
  zoom: number;
  showGrid: boolean;
  snapEnabled: boolean;
  showSpeakerNotes: boolean;
  speakerNotesHeight: number;
  findReplaceOpen: boolean;
  presenterOpen: boolean;
  presenterMode: SlidePresenterMode;
  presenterSlideIndex: number;
  inspectorTab: SlideInspectorTab;
  lastFindReplaceCount: number;
  masterViewOpen: boolean;
  activeMasterId: string | null;
  activeLayoutId: string | null;
  activeCommentId: string | null;
  editorEnabled: boolean;
}

export interface ISlideSelectionService {
  readonly state$: Observable<ISlideSelectionState>;
  getState(): ISlideSelectionState;
  setActiveSlide(unitId: string | null, slideId: string | null): void;
  getActiveSlideId(): string | null;
  selectElements(elementIds: string[]): void;
  getSelectedElementIds(): string[];
  setEditingElement(elementId: string | null): void;
  setEditingTableCell(cell: { elementId: string; row: number; col: number } | null): void;
  setZoom(zoom: number): void;
  setShowGrid(show: boolean): void;
  setSnapEnabled(enabled: boolean): void;
  setShowSpeakerNotes(show: boolean): void;
  setSpeakerNotesHeight(height: number): void;
  setFindReplaceOpen(open: boolean): void;
  setLastFindReplaceCount(count: number): void;
  openPresenter(mode?: SlidePresenterMode, startIndex?: number): void;
  closePresenter(): void;
  setPresenterSlideIndex(index: number): void;
  setInspectorTab(tab: SlideInspectorTab): void;
  setMasterViewOpen(open: boolean, target?: { masterId?: string | null; layoutId?: string | null }): void;
  setActiveMasterTarget(masterId: string | null, layoutId?: string | null): void;
  setActiveCommentId(commentId: string | null): void;
  setEditorEnabled(enabled: boolean): void;
}

export const ISlideSelectionService = createIdentifier<ISlideSelectionService>(
  'yudao.slides.selection-service'
);

export class SlideSelectionService extends Disposable implements ISlideSelectionService {
  private readonly _state$ = new BehaviorSubject<ISlideSelectionState>({
    unitId: null,
    activeSlideId: null,
    selectedElementIds: [],
    editingElementId: null,
    editingTableCell: null,
    zoom: 0.85,
    showGrid: false,
    snapEnabled: true,
    showSpeakerNotes: true,
    speakerNotesHeight: 96,
    findReplaceOpen: false,
    presenterOpen: false,
    presenterMode: 'presenter',
    presenterSlideIndex: 0,
    inspectorTab: 'page',
    lastFindReplaceCount: 0,
    masterViewOpen: false,
    activeMasterId: null,
    activeLayoutId: null,
    activeCommentId: null,
    editorEnabled: true,
  });

  readonly state$: Observable<ISlideSelectionState> = this._state$.asObservable();

  override dispose(): void {
    super.dispose();
    this._state$.complete();
  }

  getState(): ISlideSelectionState {
    return this._state$.getValue();
  }

  private _patch(patch: Partial<ISlideSelectionState>): void {
    this._state$.next({
      ...this._state$.getValue(),
      ...patch,
    });
  }

  setActiveSlide(unitId: string | null, slideId: string | null): void {
    const prev = this.getState();
    const changedSlide = prev.activeSlideId !== slideId || prev.unitId !== unitId;
    this._patch({
      unitId,
      activeSlideId: slideId,
      ...(changedSlide
        ? {
            selectedElementIds: [],
            editingElementId: null,
            editingTableCell: null,
          }
        : {}),
    });
  }

  getActiveSlideId(): string | null {
    return this.getState().activeSlideId;
  }

  selectElements(elementIds: string[]): void {
    const nextTab: SlideInspectorTab =
      elementIds.length > 0 && this.getState().inspectorTab === 'page'
        ? 'element'
        : this.getState().inspectorTab;
    this._patch({
      selectedElementIds: [...elementIds],
      ...(elementIds.length === 0
        ? { editingElementId: null, editingTableCell: null }
        : {}),
      inspectorTab: nextTab,
    });
  }

  getSelectedElementIds(): string[] {
    return this.getState().selectedElementIds;
  }

  setEditingElement(elementId: string | null): void {
    this._patch({ editingElementId: elementId });
  }

  setEditingTableCell(cell: { elementId: string; row: number; col: number } | null): void {
    this._patch({ editingTableCell: cell });
  }

  setZoom(zoom: number): void {
    const clamped = Math.max(0.25, Math.min(2.5, Number.isFinite(zoom) ? zoom : 0.85));
    this._patch({ zoom: Number(clamped.toFixed(2)) });
  }

  setShowGrid(show: boolean): void {
    this._patch({ showGrid: show });
  }

  setSnapEnabled(enabled: boolean): void {
    this._patch({ snapEnabled: enabled });
  }

  setShowSpeakerNotes(show: boolean): void {
    this._patch({ showSpeakerNotes: show });
  }

  setSpeakerNotesHeight(height: number): void {
    const clamped = Math.max(56, Math.min(280, Math.round(height)));
    this._patch({ speakerNotesHeight: clamped });
  }

  setFindReplaceOpen(open: boolean): void {
    this._patch({ findReplaceOpen: open });
  }

  setLastFindReplaceCount(count: number): void {
    this._patch({ lastFindReplaceCount: count });
  }

  openPresenter(mode: SlidePresenterMode = 'presenter', startIndex = 0): void {
    this._patch({
      presenterOpen: true,
      presenterMode: mode,
      presenterSlideIndex: Math.max(0, startIndex),
      editingElementId: null,
      editingTableCell: null,
    });
  }

  closePresenter(): void {
    this._patch({ presenterOpen: false });
  }

  setPresenterSlideIndex(index: number): void {
    this._patch({ presenterSlideIndex: Math.max(0, index) });
  }

  setInspectorTab(tab: SlideInspectorTab): void {
    this._patch({ inspectorTab: tab });
  }

  setMasterViewOpen(
    open: boolean,
    target?: { masterId?: string | null; layoutId?: string | null }
  ): void {
    this._patch({
      masterViewOpen: open,
      selectedElementIds: [],
      editingElementId: null,
      editingTableCell: null,
      ...(target?.masterId !== undefined ? { activeMasterId: target.masterId } : {}),
      ...(target?.layoutId !== undefined ? { activeLayoutId: target.layoutId } : {}),
    });
  }

  setActiveMasterTarget(masterId: string | null, layoutId: string | null = null): void {
    this._patch({
      activeMasterId: masterId,
      activeLayoutId: layoutId,
      selectedElementIds: [],
      editingElementId: null,
      editingTableCell: null,
    });
  }

  setActiveCommentId(commentId: string | null): void {
    this._patch({ activeCommentId: commentId });
  }

  setEditorEnabled(enabled: boolean): void {
    this._patch({
      editorEnabled: Boolean(enabled),
      ...(!enabled ? { editingElementId: null, editingTableCell: null } : {}),
    });
  }
}
