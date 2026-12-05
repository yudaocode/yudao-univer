import { createIdentifier, Disposable } from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import type { BoardShapeType, BoardStickyColor } from '../types/board-data';

export type BoardActiveTool =
  | 'select'
  | 'hand'
  | 'frame'
  | 'swimlane'
  | 'sticky'
  | 'shape'
  | 'text'
  | 'connector'
  | 'ink'
  | 'mindmap'
  | 'entityCard'
  | 'table'
  | 'chart'
  | 'comment'
  | 'laser';

export interface IBoardPresentationState {
  active: boolean;
  frameIndex: number;
  laserActive: boolean;
}

export interface IBoardWorkshopTimerState {
  durationSec: number;
  remainingSec: number;
  running: boolean;
}

export interface IBoardSelectionService {
  readonly selectedIds$: Observable<string[]>;
  readonly editingElementId$: Observable<string | null>;
  readonly activeTool$: Observable<BoardActiveTool>;
  readonly activeShapeType$: Observable<BoardShapeType>;
  readonly activeStickyColor$: Observable<BoardStickyColor>;
  readonly mermaidModalOpen$: Observable<boolean>;
  readonly presentation$: Observable<IBoardPresentationState>;
  readonly timer$: Observable<IBoardWorkshopTimerState>;

  getSelectedIds(): string[];
  selectElements(ids: string[]): void;
  toggleSelectElement(id: string): void;
  clearSelection(): void;

  getEditingElementId(): string | null;
  setEditingElement(id: string | null): void;

  getActiveTool(): BoardActiveTool;
  setActiveTool(tool: BoardActiveTool): void;

  getActiveShapeType(): BoardShapeType;
  setActiveShapeType(shapeType: BoardShapeType): void;

  getActiveStickyColor(): BoardStickyColor;
  setActiveStickyColor(color: BoardStickyColor): void;

  isMermaidModalOpen(): boolean;
  setMermaidModalOpen(open: boolean): void;

  getPresentationState(): IBoardPresentationState;
  setPresentationState(patch: Partial<IBoardPresentationState>): void;

  getTimerState(): IBoardWorkshopTimerState;
  setTimerState(patch: Partial<IBoardWorkshopTimerState>): void;
}

export const IBoardSelectionService = createIdentifier<IBoardSelectionService>(
  'yudao.boards.selection-service'
);

export class BoardSelectionService extends Disposable implements IBoardSelectionService {
  private readonly _selectedIds$ = new BehaviorSubject<string[]>([]);
  readonly selectedIds$ = this._selectedIds$.asObservable();

  private readonly _editingElementId$ = new BehaviorSubject<string | null>(null);
  readonly editingElementId$ = this._editingElementId$.asObservable();

  private readonly _activeTool$ = new BehaviorSubject<BoardActiveTool>('select');
  readonly activeTool$ = this._activeTool$.asObservable();

  private readonly _activeShapeType$ = new BehaviorSubject<BoardShapeType>('roundRect');
  readonly activeShapeType$ = this._activeShapeType$.asObservable();

  private readonly _activeStickyColor$ = new BehaviorSubject<BoardStickyColor>('yellow');
  readonly activeStickyColor$ = this._activeStickyColor$.asObservable();

  private readonly _mermaidModalOpen$ = new BehaviorSubject<boolean>(false);
  readonly mermaidModalOpen$ = this._mermaidModalOpen$.asObservable();

  private readonly _presentation$ = new BehaviorSubject<IBoardPresentationState>({
    active: false,
    frameIndex: 0,
    laserActive: false,
  });
  readonly presentation$ = this._presentation$.asObservable();

  private readonly _timer$ = new BehaviorSubject<IBoardWorkshopTimerState>({
    durationSec: 300,
    remainingSec: 300,
    running: false,
  });
  readonly timer$ = this._timer$.asObservable();

  override dispose(): void {
    super.dispose();
    this._selectedIds$.complete();
    this._editingElementId$.complete();
    this._activeTool$.complete();
    this._activeShapeType$.complete();
    this._activeStickyColor$.complete();
    this._mermaidModalOpen$.complete();
    this._presentation$.complete();
    this._timer$.complete();
  }

  getSelectedIds(): string[] {
    return [...this._selectedIds$.getValue()];
  }

  selectElements(ids: string[]): void {
    const unique = Array.from(new Set(ids));
    this._selectedIds$.next(unique);
  }

  toggleSelectElement(id: string): void {
    const current = this._selectedIds$.getValue();
    if (current.includes(id)) {
      this._selectedIds$.next(current.filter((item) => item !== id));
    } else {
      this._selectedIds$.next([...current, id]);
    }
  }

  clearSelection(): void {
    if (this._selectedIds$.getValue().length > 0) {
      this._selectedIds$.next([]);
    }
  }

  getEditingElementId(): string | null {
    return this._editingElementId$.getValue();
  }

  setEditingElement(id: string | null): void {
    this._editingElementId$.next(id);
  }

  getActiveTool(): BoardActiveTool {
    return this._activeTool$.getValue();
  }

  setActiveTool(tool: BoardActiveTool): void {
    this._activeTool$.next(tool);
  }

  getActiveShapeType(): BoardShapeType {
    return this._activeShapeType$.getValue();
  }

  setActiveShapeType(shapeType: BoardShapeType): void {
    this._activeShapeType$.next(shapeType);
  }

  getActiveStickyColor(): BoardStickyColor {
    return this._activeStickyColor$.getValue();
  }

  setActiveStickyColor(color: BoardStickyColor): void {
    this._activeStickyColor$.next(color);
  }

  isMermaidModalOpen(): boolean {
    return this._mermaidModalOpen$.getValue();
  }

  setMermaidModalOpen(open: boolean): void {
    this._mermaidModalOpen$.next(open);
  }

  getPresentationState(): IBoardPresentationState {
    return { ...this._presentation$.getValue() };
  }

  setPresentationState(patch: Partial<IBoardPresentationState>): void {
    this._presentation$.next({
      ...this._presentation$.getValue(),
      ...patch,
    });
  }

  getTimerState(): IBoardWorkshopTimerState {
    return { ...this._timer$.getValue() };
  }

  setTimerState(patch: Partial<IBoardWorkshopTimerState>): void {
    this._timer$.next({
      ...this._timer$.getValue(),
      ...patch,
    });
  }
}
