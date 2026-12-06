import {
  createIdentifier,
  Disposable,
  generateRandomId,
  type IDisposable,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import type { PdfUnitModel } from '../models/pdf-unit-model';
import type {
  IPdfPageElement,
  IPdfVersionSnapshot,
  PdfDisplayUnit,
  PdfInteractionMode,
} from '../types/pdf-data';

export interface IPdfViewportRatio {
  top: number;
  left: number;
  width: number;
  height: number;
}

export interface IPdfSearchHighlight {
  pageId: string;
  left: number;
  top: number;
  width: number;
  height: number;
  elementId?: string;
  spanId?: string;
  query?: string;
}

export interface IPdfScrollTarget {
  pageId?: string;
  topPt: number;
  seq: number;
}

export interface IPdfSelectionState {
  unitId: string | null;
  activePageId: string | null;
  selectedElementIds: string[];
  editingElementId: string | null;
}

export interface IPdfSelectionService {
  readonly state$: Observable<IPdfSelectionState>;
  readonly zoom$: Observable<number>;
  readonly displayUnit$: Observable<PdfDisplayUnit>;
  readonly showRuler$: Observable<boolean>;
  readonly showGrid$: Observable<boolean>;
  readonly showCalibrationGrid$: Observable<boolean>;
  readonly showMargins$: Observable<boolean>;
  readonly snapEnabled$: Observable<boolean>;
  readonly interactionMode$: Observable<PdfInteractionMode>;
  readonly inkColor$: Observable<string>;
  readonly viewportRatio$: Observable<IPdfViewportRatio>;
  readonly previewOpen$: Observable<boolean>;
  readonly splitModalOpen$: Observable<boolean>;
  readonly compareModalOpen$: Observable<boolean>;
  readonly findReplaceOpen$: Observable<boolean>;
  readonly searchHighlight$: Observable<IPdfSearchHighlight | null>;
  readonly scrollTarget$: Observable<IPdfScrollTarget | null>;
  readonly clipboard$: Observable<IPdfPageElement[]>;
  readonly versionsChange$: Observable<string>;

  getState(): IPdfSelectionState;
  getActiveUnit(): PdfUnitModel | null;
  getActivePageId(): string | null;
  getSelectedElementIds(): string[];
  getSelectedElements(): IPdfPageElement[];

  setActivePage(pageId: string): void;
  selectElements(elementIds: string[], editingElementId?: string | null): void;
  toggleSelectElement(elementId: string): void;
  clearSelection(): void;
  setEditingElement(elementId: string | null): void;

  getZoom(): number;
  setZoom(zoom: number): void;
  getDisplayUnit(): PdfDisplayUnit;
  setDisplayUnit(unit: PdfDisplayUnit): void;
  getShowRuler(): boolean;
  setShowRuler(visible: boolean): void;
  getShowGrid(): boolean;
  setShowGrid(visible: boolean): void;
  getShowCalibrationGrid(): boolean;
  setShowCalibrationGrid(visible: boolean): void;
  getShowMargins(): boolean;
  setShowMargins(visible: boolean): void;
  getSnapEnabled(): boolean;
  setSnapEnabled(enabled: boolean): void;
  getInteractionMode(): PdfInteractionMode;
  setInteractionMode(mode: PdfInteractionMode): void;
  getInkColor(): string;
  setInkColor(color: string): void;
  setViewportRatio(ratio: IPdfViewportRatio): void;
  setPreviewOpen(open: boolean): void;
  getSplitModalOpen(): boolean;
  setSplitModalOpen(open: boolean): void;
  getCompareModalOpen(): boolean;
  setCompareModalOpen(open: boolean): void;
  getFindReplaceOpen(): boolean;
  setFindReplaceOpen(open: boolean): void;
  getSearchHighlight(): IPdfSearchHighlight | null;
  setSearchHighlight(highlight: IPdfSearchHighlight | null): void;
  requestScrollToTopPt(topPt: number, pageId?: string): void;
  setClipboard(elements: IPdfPageElement[]): void;
  getClipboard(): IPdfPageElement[];
  getPasteStep(): number;
  nextPasteStep(): number;

  registerActiveEditorCommitter(committer: (() => void) | null): IDisposable;
  commitActiveEditing(): boolean;

  saveVersionSnapshot(unitId: string, label?: string): IPdfVersionSnapshot | null;
  listVersionSnapshots(unitId: string): IPdfVersionSnapshot[];
  getVersionSnapshot(unitId: string, versionId: string): IPdfVersionSnapshot | null;
}

export const IPdfSelectionService = createIdentifier<IPdfSelectionService>('yudao.univer-pdfs.selection.service');

export class PdfSelectionService extends Disposable implements IPdfSelectionService {
  private readonly _versionsByUnit = new Map<string, IPdfVersionSnapshot[]>();
  private readonly _versionsChange$ = new BehaviorSubject<string>('');
  readonly versionsChange$ = this._versionsChange$.asObservable();
  private readonly _activeEditorCommitters = new Set<() => void>();
  private _pasteStep = 0;
  private readonly _state$ = new BehaviorSubject<IPdfSelectionState>({
    unitId: null,
    activePageId: null,
    selectedElementIds: [],
    editingElementId: null,
  });
  readonly state$ = this._state$.asObservable();

  private readonly _zoom$ = new BehaviorSubject<number>(1);
  readonly zoom$ = this._zoom$.asObservable();

  private readonly _displayUnit$ = new BehaviorSubject<PdfDisplayUnit>('mm');
  readonly displayUnit$ = this._displayUnit$.asObservable();

  private readonly _showRuler$ = new BehaviorSubject<boolean>(true);
  readonly showRuler$ = this._showRuler$.asObservable();

  private readonly _showGrid$ = new BehaviorSubject<boolean>(false);
  readonly showGrid$ = this._showGrid$.asObservable();

  private readonly _showCalibrationGrid$ = new BehaviorSubject<boolean>(false);
  readonly showCalibrationGrid$ = this._showCalibrationGrid$.asObservable();

  private readonly _showMargins$ = new BehaviorSubject<boolean>(true);
  readonly showMargins$ = this._showMargins$.asObservable();

  private readonly _snapEnabled$ = new BehaviorSubject<boolean>(true);
  readonly snapEnabled$ = this._snapEnabled$.asObservable();

  private readonly _interactionMode$ = new BehaviorSubject<PdfInteractionMode>('select');
  readonly interactionMode$ = this._interactionMode$.asObservable();

  private readonly _inkColor$ = new BehaviorSubject<string>('#ef4444');
  readonly inkColor$ = this._inkColor$.asObservable();

  private readonly _viewportRatio$ = new BehaviorSubject<IPdfViewportRatio>({
    top: 0,
    left: 0,
    width: 1,
    height: 0.72,
  });
  readonly viewportRatio$ = this._viewportRatio$.asObservable();

  private readonly _previewOpen$ = new BehaviorSubject<boolean>(false);
  readonly previewOpen$ = this._previewOpen$.asObservable();

  private readonly _splitModalOpen$ = new BehaviorSubject<boolean>(false);
  readonly splitModalOpen$ = this._splitModalOpen$.asObservable();

  private readonly _compareModalOpen$ = new BehaviorSubject<boolean>(false);
  readonly compareModalOpen$ = this._compareModalOpen$.asObservable();

  private readonly _findReplaceOpen$ = new BehaviorSubject<boolean>(false);
  readonly findReplaceOpen$ = this._findReplaceOpen$.asObservable();

  private readonly _searchHighlight$ = new BehaviorSubject<IPdfSearchHighlight | null>(null);
  readonly searchHighlight$ = this._searchHighlight$.asObservable();

  private _scrollSeq = 0;
  private readonly _scrollTarget$ = new BehaviorSubject<IPdfScrollTarget | null>(null);
  readonly scrollTarget$ = this._scrollTarget$.asObservable();

  private readonly _clipboard$ = new BehaviorSubject<IPdfPageElement[]>([]);
  readonly clipboard$ = this._clipboard$.asObservable();

  constructor(@IUniverInstanceService private readonly _univerInstanceService: IUniverInstanceService) {
    super();

    const sub = this._univerInstanceService
      .getCurrentTypeOfUnit$<PdfUnitModel>(UniverInstanceType.UNIVER_PDF)
      .subscribe((unit) => {
        if (!unit) {
          this._state$.next({
            unitId: null,
            activePageId: null,
            selectedElementIds: [],
            editingElementId: null,
          });
          return;
        }
        const current = this._state$.getValue();
        const pageOrder = unit.getPageOrder();
        const validPageId =
          current.unitId === unit.getUnitId() && current.activePageId && pageOrder.includes(current.activePageId)
            ? current.activePageId
            : (pageOrder[0] ?? null);

        this._state$.next({
          unitId: unit.getUnitId(),
          activePageId: validPageId,
          selectedElementIds: current.unitId === unit.getUnitId() ? current.selectedElementIds : [],
          editingElementId: null,
        });
      });

    this.disposeWithMe({ dispose: () => sub.unsubscribe() });
  }

  override dispose(): void {
    super.dispose();
    this._versionsChange$.complete();
    this._state$.complete();
    this._zoom$.complete();
    this._displayUnit$.complete();
    this._showRuler$.complete();
    this._showGrid$.complete();
    this._showCalibrationGrid$.complete();
    this._showMargins$.complete();
    this._snapEnabled$.complete();
    this._interactionMode$.complete();
    this._inkColor$.complete();
    this._viewportRatio$.complete();
    this._previewOpen$.complete();
    this._splitModalOpen$.complete();
    this._compareModalOpen$.complete();
    this._findReplaceOpen$.complete();
    this._searchHighlight$.complete();
    this._scrollTarget$.complete();
    this._clipboard$.complete();
  }

  getState(): IPdfSelectionState {
    return this._state$.getValue();
  }

  getActiveUnit(): PdfUnitModel | null {
    return this._univerInstanceService.getCurrentUnitOfType<PdfUnitModel>(UniverInstanceType.UNIVER_PDF) ?? null;
  }

  getActivePageId(): string | null {
    const unit = this.getActiveUnit();
    if (!unit) return null;
    const state = this._state$.getValue();
    const order = unit.getPageOrder();
    if (state.activePageId && order.includes(state.activePageId)) {
      return state.activePageId;
    }
    return order[0] ?? null;
  }

  getSelectedElementIds(): string[] {
    return this._state$.getValue().selectedElementIds;
  }

  getSelectedElements(): IPdfPageElement[] {
    const unit = this.getActiveUnit();
    const pageId = this.getActivePageId();
    if (!unit || !pageId) return [];
    const result: IPdfPageElement[] = [];
    for (const id of this._state$.getValue().selectedElementIds) {
      const el = unit.getElement(pageId, id);
      if (el) result.push(el);
    }
    return result;
  }

  setActivePage(pageId: string): void {
    const current = this._state$.getValue();
    if (current.activePageId === pageId) return;
    this._state$.next({
      ...current,
      activePageId: pageId,
      selectedElementIds: [],
      editingElementId: null,
    });
  }

  selectElements(elementIds: string[], editingElementId: string | null = null): void {
    const current = this._state$.getValue();
    this._state$.next({
      ...current,
      selectedElementIds: [...elementIds],
      editingElementId,
    });
  }

  toggleSelectElement(elementId: string): void {
    const current = this._state$.getValue();
    const exists = current.selectedElementIds.includes(elementId);
    const nextIds = exists
      ? current.selectedElementIds.filter((id) => id !== elementId)
      : [...current.selectedElementIds, elementId];
    this._state$.next({
      ...current,
      selectedElementIds: nextIds,
      editingElementId: null,
    });
  }

  clearSelection(): void {
    const current = this._state$.getValue();
    if (current.selectedElementIds.length === 0 && current.editingElementId === null) return;
    this._state$.next({
      ...current,
      selectedElementIds: [],
      editingElementId: null,
    });
  }

  setEditingElement(elementId: string | null): void {
    const current = this._state$.getValue();
    this._state$.next({
      ...current,
      editingElementId: elementId,
    });
  }

  getZoom(): number {
    return this._zoom$.getValue();
  }

  setZoom(zoom: number): void {
    const clamped = Math.min(3, Math.max(0.25, Math.round(zoom * 100) / 100));
    this._zoom$.next(clamped);
  }

  getDisplayUnit(): PdfDisplayUnit {
    return this._displayUnit$.getValue();
  }

  setDisplayUnit(unit: PdfDisplayUnit): void {
    this._displayUnit$.next(unit);
  }

  getShowRuler(): boolean {
    return this._showRuler$.getValue();
  }

  setShowRuler(visible: boolean): void {
    this._showRuler$.next(visible);
  }

  getShowGrid(): boolean {
    return this._showGrid$.getValue();
  }

  setShowGrid(visible: boolean): void {
    this._showGrid$.next(visible);
  }

  getShowCalibrationGrid(): boolean {
    return this._showCalibrationGrid$.getValue();
  }

  setShowCalibrationGrid(visible: boolean): void {
    this._showCalibrationGrid$.next(visible);
  }

  getShowMargins(): boolean {
    return this._showMargins$.getValue();
  }

  setShowMargins(visible: boolean): void {
    this._showMargins$.next(visible);
  }

  getSnapEnabled(): boolean {
    return this._snapEnabled$.getValue();
  }

  setSnapEnabled(enabled: boolean): void {
    this._snapEnabled$.next(enabled);
  }

  getInteractionMode(): PdfInteractionMode {
    return this._interactionMode$.getValue();
  }

  setInteractionMode(mode: PdfInteractionMode): void {
    this._interactionMode$.next(mode);
  }

  getInkColor(): string {
    return this._inkColor$.getValue();
  }

  setInkColor(color: string): void {
    this._inkColor$.next(color);
  }

  setViewportRatio(ratio: IPdfViewportRatio): void {
    this._viewportRatio$.next(ratio);
  }

  setPreviewOpen(open: boolean): void {
    this._previewOpen$.next(open);
  }

  getSplitModalOpen(): boolean {
    return this._splitModalOpen$.getValue();
  }

  setSplitModalOpen(open: boolean): void {
    this._splitModalOpen$.next(open);
  }

  getCompareModalOpen(): boolean {
    return this._compareModalOpen$.getValue();
  }

  setCompareModalOpen(open: boolean): void {
    this._compareModalOpen$.next(open);
  }

  getFindReplaceOpen(): boolean {
    return this._findReplaceOpen$.getValue();
  }

  setFindReplaceOpen(open: boolean): void {
    this._findReplaceOpen$.next(open);
    if (!open) {
      this._searchHighlight$.next(null);
    }
  }

  getSearchHighlight(): IPdfSearchHighlight | null {
    return this._searchHighlight$.getValue();
  }

  setSearchHighlight(highlight: IPdfSearchHighlight | null): void {
    this._searchHighlight$.next(highlight);
  }

  requestScrollToTopPt(topPt: number, pageId?: string): void {
    this._scrollSeq += 1;
    this._scrollTarget$.next({
      pageId,
      topPt: Math.max(0, Number(topPt) || 0),
      seq: this._scrollSeq,
    });
  }

  setClipboard(elements: IPdfPageElement[]): void {
    this._pasteStep = 0;
    this._clipboard$.next(elements);
  }

  getClipboard(): IPdfPageElement[] {
    return this._clipboard$.getValue();
  }

  getPasteStep(): number {
    return this._pasteStep;
  }

  nextPasteStep(): number {
    this._pasteStep += 1;
    return this._pasteStep;
  }

  registerActiveEditorCommitter(committer: (() => void) | null): IDisposable {
    if (!committer) {
      return { dispose: () => {} };
    }
    this._activeEditorCommitters.add(committer);
    return {
      dispose: () => {
        this._activeEditorCommitters.delete(committer);
      },
    };
  }

  commitActiveEditing(): boolean {
    let committed = false;
    const fns = Array.from(this._activeEditorCommitters);
    this._activeEditorCommitters.clear();
    for (const fn of fns) {
      fn();
      committed = true;
    }
    const current = this._state$.getValue();
    if (current.editingElementId !== null) {
      this._state$.next({
        ...current,
        editingElementId: null,
      });
      committed = true;
    }
    return committed;
  }

  saveVersionSnapshot(unitId: string, label?: string): IPdfVersionSnapshot | null {
    const unit = this._univerInstanceService.getUnit<PdfUnitModel>(unitId, UniverInstanceType.UNIVER_PDF);
    if (!unit) return null;
    const snap = Tools.deepClone(unit.save());
    const list = [...(this._versionsByUnit.get(unitId) ?? [])];
    const pageCount = snap.document.pageOrder.length;
    const elCount = Object.values(snap.editState.elementsByPage).reduce(
      (sum, pageMap) => sum + Object.keys(pageMap ?? {}).length,
      0
    );
    const entry: IPdfVersionSnapshot = {
      id: `pdf_ver_${generateRandomId(6)}`,
      unitId,
      label: label?.trim() || `V${list.length + 1} 里程碑快照`,
      createdAt: new Date().toISOString(),
      summary: `${pageCount} 页 · ${elCount} 元素`,
      snapshot: snap,
    };
    list.unshift(entry);
    this._versionsByUnit.set(unitId, list.slice(0, 30));
    this._versionsChange$.next(`${unitId}:${Date.now()}`);
    return entry;
  }

  listVersionSnapshots(unitId: string): IPdfVersionSnapshot[] {
    return this._versionsByUnit.get(unitId) ?? [];
  }

  getVersionSnapshot(unitId: string, versionId: string): IPdfVersionSnapshot | null {
    return (this._versionsByUnit.get(unitId) ?? []).find((v) => v.id === versionId) ?? null;
  }
}
