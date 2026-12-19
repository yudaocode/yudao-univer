import {
  createIdentifier,
  Disposable,
  ICommandService,
  IUniverInstanceService,
  Optional,
  UniverInstanceType,
} from '@univerjs/core';
import { BehaviorSubject, type Observable } from 'rxjs';
import type { BoardUnitModel } from '../models/board-unit-model';
import type { BoardShapeType, BoardStickyColor, IBoardViewport } from '../types/board-data';

export type BoardActiveTool =
  | 'select'
  | 'hand'
  | 'frame'
  | 'container'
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
  | 'latex'
  | 'comment'
  | 'laser';

export interface IBoardLaserPoint {
  x: number;
  y: number;
  timestamp?: number;
}

export interface IBoardLaserStroke {
  id: string;
  authorId: string;
  color: string;
  points: IBoardLaserPoint[];
  createdAt: number;
  ttlMs: number;
}

export interface IBoardPushLaserOptions {
  strokeId?: string;
  authorId?: string;
  color?: string;
  ttlMs?: number;
  now?: number;
}

export interface IBoardPresentationState {
  active: boolean;
  frameIndex: number;
  laserActive: boolean;
  presenterId?: string;
}

export interface IBoardPresenterHandoffEvent {
  fromHostId: string;
  nextHostId: string;
  frameIndex: number;
  timestamp: number;
}

export interface IBoardWorkshopTimerState {
  durationSec: number;
  remainingSec: number;
  running: boolean;
}

export interface IBoardCollaboratorPresence {
  userId: string;
  userName: string;
  color: string;
  viewport: IBoardViewport;
  cursor?: { x: number; y: number };
  updatedAt: number;
}

export interface IBoardSpotlightState {
  spotlightHostId: string | null;
  followingUserId: string | null;
}

const SET_VIEWPORT_CMD_ID = 'boards.command.set-viewport';

export interface IBoardSelectionService {
  readonly selectedIds$: Observable<string[]>;
  readonly editingElementId$: Observable<string | null>;
  readonly activeTool$: Observable<BoardActiveTool>;
  readonly activeShapeType$: Observable<BoardShapeType>;
  readonly activeStickyColor$: Observable<BoardStickyColor>;
  readonly mermaidModalOpen$: Observable<boolean>;
  readonly votingModalOpen$: Observable<boolean>;
  readonly docImportModalOpen$: Observable<boolean>;
  readonly resourceModalOpen$: Observable<boolean>;
  readonly printModalOpen$: Observable<boolean>;
  readonly presentation$: Observable<IBoardPresentationState>;
  readonly timer$: Observable<IBoardWorkshopTimerState>;
  readonly currentUserId$: Observable<string>;
  readonly collaborators$: Observable<IBoardCollaboratorPresence[]>;
  readonly spotlight$: Observable<IBoardSpotlightState>;
  readonly presenterHandoff$: Observable<IBoardPresenterHandoffEvent | null>;
  readonly laserStrokes$: Observable<IBoardLaserStroke[]>;
  readonly inkAnchorEditElementId$: Observable<string | null>;
  readonly inkActiveAnchorIndex$: Observable<number | null>;

  getSelectedIds(): string[];
  selectElements(ids: string[]): void;
  toggleSelectElement(id: string): void;
  clearSelection(): void;

  getEditingElementId(): string | null;
  setEditingElement(id: string | null): void;

  getInkAnchorEditElementId(): string | null;
  setInkAnchorEditElementId(id: string | null): void;
  getInkActiveAnchorIndex(): number | null;
  setInkActiveAnchorIndex(index: number | null): void;

  getActiveTool(): BoardActiveTool;
  setActiveTool(tool: BoardActiveTool): void;

  getActiveShapeType(): BoardShapeType;
  setActiveShapeType(shapeType: BoardShapeType): void;

  getActiveStickyColor(): BoardStickyColor;
  setActiveStickyColor(color: BoardStickyColor): void;

  isMermaidModalOpen(): boolean;
  setMermaidModalOpen(open: boolean): void;

  isVotingModalOpen(): boolean;
  setVotingModalOpen(open: boolean): void;

  isDocImportModalOpen(): boolean;
  setDocImportModalOpen(open: boolean): void;

  isResourceModalOpen(): boolean;
  setResourceModalOpen(open: boolean): void;

  isPrintModalOpen(): boolean;
  setPrintModalOpen(open: boolean): void;

  getPresentationState(): IBoardPresentationState;
  setPresentationState(patch: Partial<IBoardPresentationState>): void;

  getTimerState(): IBoardWorkshopTimerState;
  setTimerState(patch: Partial<IBoardWorkshopTimerState>): void;

  getCurrentUserId(): string;
  getCurrentUserName(): string;
  setCurrentUserId(userId: string, userName?: string): void;

  getCollaborators(): IBoardCollaboratorPresence[];
  updateRemoteCollaborator(
    presence: Omit<IBoardCollaboratorPresence, 'updatedAt'> & { updatedAt?: number }
  ): void;
  removeRemoteCollaborator(userId: string): void;

  getSpotlightState(): IBoardSpotlightState;
  setFollowingUser(userId: string | null): void;
  setSpotlightHost(hostUserId: string | null): void;
  handoffPresenterControl(fromHostId: string, nextHostId: string): boolean;
  getLastPresenterHandoff(): IBoardPresenterHandoffEvent | null;
  resolveEffectiveViewport(localViewport: IBoardViewport): IBoardViewport;

  pushLaserPoint(
    point: IBoardLaserPoint,
    options?: IBoardPushLaserOptions
  ): IBoardLaserStroke;
  pushLaserPoint(
    x: number,
    y: number,
    options?: IBoardPushLaserOptions
  ): IBoardLaserStroke;
  pruneExpiredLaserStrokes(now?: number): IBoardLaserStroke[];
  getActiveLaserStrokes(now?: number): IBoardLaserStroke[];
  clearLaserStrokes(): void;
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

  private readonly _votingModalOpen$ = new BehaviorSubject<boolean>(false);
  readonly votingModalOpen$ = this._votingModalOpen$.asObservable();

  private readonly _docImportModalOpen$ = new BehaviorSubject<boolean>(false);
  readonly docImportModalOpen$ = this._docImportModalOpen$.asObservable();

  private readonly _resourceModalOpen$ = new BehaviorSubject<boolean>(false);
  readonly resourceModalOpen$ = this._resourceModalOpen$.asObservable();

  private readonly _printModalOpen$ = new BehaviorSubject<boolean>(false);
  readonly printModalOpen$ = this._printModalOpen$.asObservable();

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

  private readonly _currentUserId$ = new BehaviorSubject<string>('user-local');
  readonly currentUserId$ = this._currentUserId$.asObservable();
  private _currentUserName = '当前成员';

  private readonly _collaborators$ = new BehaviorSubject<IBoardCollaboratorPresence[]>([]);
  readonly collaborators$ = this._collaborators$.asObservable();

  private readonly _spotlight$ = new BehaviorSubject<IBoardSpotlightState>({
    spotlightHostId: null,
    followingUserId: null,
  });
  readonly spotlight$ = this._spotlight$.asObservable();

  private readonly _presenterHandoff$ = new BehaviorSubject<IBoardPresenterHandoffEvent | null>(
    null
  );
  readonly presenterHandoff$ = this._presenterHandoff$.asObservable();

  private readonly _laserStrokes$ = new BehaviorSubject<IBoardLaserStroke[]>([]);
  readonly laserStrokes$ = this._laserStrokes$.asObservable();
  private _laserSeq = 0;

  private readonly _inkAnchorEditElementId$ = new BehaviorSubject<string | null>(null);
  readonly inkAnchorEditElementId$ = this._inkAnchorEditElementId$.asObservable();

  private readonly _inkActiveAnchorIndex$ = new BehaviorSubject<number | null>(null);
  readonly inkActiveAnchorIndex$ = this._inkActiveAnchorIndex$.asObservable();

  constructor(
    @Optional(ICommandService) private readonly _commandService?: ICommandService,
    @Optional(IUniverInstanceService)
    private readonly _univerInstanceService?: IUniverInstanceService
  ) {
    super();
  }

  override dispose(): void {
    super.dispose();
    this._selectedIds$.complete();
    this._editingElementId$.complete();
    this._activeTool$.complete();
    this._activeShapeType$.complete();
    this._activeStickyColor$.complete();
    this._mermaidModalOpen$.complete();
    this._votingModalOpen$.complete();
    this._docImportModalOpen$.complete();
    this._resourceModalOpen$.complete();
    this._printModalOpen$.complete();
    this._presentation$.complete();
    this._timer$.complete();
    this._currentUserId$.complete();
    this._collaborators$.complete();
    this._spotlight$.complete();
    this._presenterHandoff$.complete();
    this._laserStrokes$.complete();
    this._inkAnchorEditElementId$.complete();
    this._inkActiveAnchorIndex$.complete();
  }

  getSelectedIds(): string[] {
    return [...this._selectedIds$.getValue()];
  }

  selectElements(ids: string[]): void {
    const unique = Array.from(new Set(ids));
    this._selectedIds$.next(unique);
    const activeInkId = this._inkAnchorEditElementId$.getValue();
    if (activeInkId && !unique.includes(activeInkId)) {
      this._inkAnchorEditElementId$.next(null);
      this._inkActiveAnchorIndex$.next(null);
    }
  }

  toggleSelectElement(id: string): void {
    const current = this._selectedIds$.getValue();
    const next = current.includes(id)
      ? current.filter((item) => item !== id)
      : [...current, id];
    this._selectedIds$.next(next);
    const activeInkId = this._inkAnchorEditElementId$.getValue();
    if (activeInkId && !next.includes(activeInkId)) {
      this._inkAnchorEditElementId$.next(null);
      this._inkActiveAnchorIndex$.next(null);
    }
  }

  clearSelection(): void {
    if (this._selectedIds$.getValue().length > 0) {
      this._selectedIds$.next([]);
    }
    if (this._inkAnchorEditElementId$.getValue() !== null) {
      this._inkAnchorEditElementId$.next(null);
      this._inkActiveAnchorIndex$.next(null);
    }
  }

  getEditingElementId(): string | null {
    return this._editingElementId$.getValue();
  }

  setEditingElement(id: string | null): void {
    this._editingElementId$.next(id);
  }

  getInkAnchorEditElementId(): string | null {
    return this._inkAnchorEditElementId$.getValue();
  }

  setInkAnchorEditElementId(id: string | null): void {
    this._inkAnchorEditElementId$.next(id);
    if (id === null) {
      this._inkActiveAnchorIndex$.next(null);
    } else if (this._inkActiveAnchorIndex$.getValue() === null) {
      this._inkActiveAnchorIndex$.next(0);
    }
  }

  getInkActiveAnchorIndex(): number | null {
    return this._inkActiveAnchorIndex$.getValue();
  }

  setInkActiveAnchorIndex(index: number | null): void {
    this._inkActiveAnchorIndex$.next(index);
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

  isVotingModalOpen(): boolean {
    return this._votingModalOpen$.getValue();
  }

  setVotingModalOpen(open: boolean): void {
    this._votingModalOpen$.next(open);
  }

  isDocImportModalOpen(): boolean {
    return this._docImportModalOpen$.getValue();
  }

  setDocImportModalOpen(open: boolean): void {
    this._docImportModalOpen$.next(open);
  }

  isResourceModalOpen(): boolean {
    return this._resourceModalOpen$.getValue();
  }

  setResourceModalOpen(open: boolean): void {
    this._resourceModalOpen$.next(open);
  }

  isPrintModalOpen(): boolean {
    return this._printModalOpen$.getValue();
  }

  setPrintModalOpen(open: boolean): void {
    this._printModalOpen$.next(open);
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

  getCurrentUserId(): string {
    return this._currentUserId$.getValue();
  }

  getCurrentUserName(): string {
    return this._currentUserName;
  }

  setCurrentUserId(userId: string, userName?: string): void {
    if (userName) {
      this._currentUserName = userName;
    }
    this._currentUserId$.next(userId);
    this._syncViewportToActiveLeader();
  }

  getCollaborators(): IBoardCollaboratorPresence[] {
    return this._collaborators$.getValue().map((c) => ({
      ...c,
      viewport: { ...c.viewport },
      ...(c.cursor ? { cursor: { ...c.cursor } } : {}),
    }));
  }

  updateRemoteCollaborator(
    presence: Omit<IBoardCollaboratorPresence, 'updatedAt'> & { updatedAt?: number }
  ): void {
    const normalized: IBoardCollaboratorPresence = {
      userId: presence.userId,
      userName: presence.userName,
      color: presence.color,
      viewport: { ...presence.viewport },
      ...(presence.cursor ? { cursor: { ...presence.cursor } } : {}),
      updatedAt: presence.updatedAt ?? Date.now(),
    };

    const current = this._collaborators$.getValue();
    const idx = current.findIndex((item) => item.userId === normalized.userId);
    const next =
      idx >= 0
        ? current.map((item, i) => (i === idx ? normalized : item))
        : [...current, normalized];
    this._collaborators$.next(next);
    this._syncViewportToActiveLeader();
  }

  removeRemoteCollaborator(userId: string): void {
    const current = this._collaborators$.getValue();
    if (current.some((c) => c.userId === userId)) {
      this._collaborators$.next(current.filter((c) => c.userId !== userId));
    }
    const spot = this._spotlight$.getValue();
    if (spot.followingUserId === userId || spot.spotlightHostId === userId) {
      this._spotlight$.next({
        spotlightHostId: spot.spotlightHostId === userId ? null : spot.spotlightHostId,
        followingUserId: spot.followingUserId === userId ? null : spot.followingUserId,
      });
    }
  }

  getSpotlightState(): IBoardSpotlightState {
    return { ...this._spotlight$.getValue() };
  }

  setFollowingUser(userId: string | null): void {
    this._spotlight$.next({
      ...this._spotlight$.getValue(),
      followingUserId: userId,
    });
    this._syncViewportToActiveLeader();
  }

  setSpotlightHost(hostUserId: string | null): void {
    const current = this._spotlight$.getValue();
    this._spotlight$.next({
      spotlightHostId: hostUserId,
      followingUserId: hostUserId ? null : current.followingUserId,
    });
    this._syncViewportToActiveLeader();
  }

  handoffPresenterControl(fromHostId: string, nextHostId: string): boolean {
    const cleanFrom = typeof fromHostId === 'string' ? fromHostId.trim() : '';
    const cleanNext = typeof nextHostId === 'string' ? nextHostId.trim() : '';
    if (!cleanFrom || !cleanNext || cleanFrom === cleanNext) {
      return false;
    }

    const currentSpot = this._spotlight$.getValue();
    const prevPres = this._presentation$.getValue();

    if (currentSpot.spotlightHostId !== null) {
      if (currentSpot.spotlightHostId !== cleanFrom) {
        return false;
      }
    } else {
      const allowedImplicit =
        cleanFrom === this._currentUserId$.getValue() ||
        (prevPres.presenterId !== undefined && prevPres.presenterId === cleanFrom);
      if (!allowedImplicit) {
        return false;
      }
    }

    let handedOffFrameIndex = Math.max(0, Math.floor(prevPres.frameIndex ?? 0));
    if (this._univerInstanceService) {
      const activeUnit = this._univerInstanceService.getCurrentUnitOfType<BoardUnitModel>(
        UniverInstanceType.UNIVER_BOARD
      );
      if (activeUnit) {
        const frameCount = activeUnit.getFramesOrdered().length;
        if (frameCount > 0 && handedOffFrameIndex >= frameCount) {
          handedOffFrameIndex = frameCount - 1;
        }
      }
    }

    this._presentation$.next({
      ...prevPres,
      active: true,
      frameIndex: handedOffFrameIndex,
      presenterId: cleanNext,
    });

    this._spotlight$.next({
      spotlightHostId: cleanNext,
      followingUserId: null,
    });

    this._presenterHandoff$.next({
      fromHostId: cleanFrom,
      nextHostId: cleanNext,
      frameIndex: handedOffFrameIndex,
      timestamp: Date.now(),
    });

    this._syncViewportToActiveLeader();
    return true;
  }

  getLastPresenterHandoff(): IBoardPresenterHandoffEvent | null {
    const last = this._presenterHandoff$.getValue();
    return last ? { ...last } : null;
  }

  resolveEffectiveViewport(localViewport: IBoardViewport): IBoardViewport {
    const leader = this._resolveActiveLeader();
    if (leader) {
      return { ...leader.viewport };
    }
    return { ...localViewport };
  }

  pushLaserPoint(
    pointOrX: IBoardLaserPoint | number,
    optionsOrY?: IBoardPushLaserOptions | number,
    maybeOptions?: IBoardPushLaserOptions
  ): IBoardLaserStroke {
    let pt: IBoardLaserPoint;
    let opts: IBoardPushLaserOptions | undefined;

    if (typeof pointOrX === 'number') {
      pt = { x: pointOrX, y: typeof optionsOrY === 'number' ? optionsOrY : 0 };
      opts = maybeOptions;
    } else {
      pt = { ...pointOrX };
      opts = typeof optionsOrY === 'object' ? optionsOrY : undefined;
    }

    const now = opts?.now ?? pt.timestamp ?? Date.now();
    const authorId = opts?.authorId ?? this._currentUserId$.getValue();
    const color = opts?.color ?? '#EF4444';
    const ttlMs = Math.max(100, opts?.ttlMs ?? 1800);
    const pointEntry: IBoardLaserPoint = { x: pt.x, y: pt.y, timestamp: now };

    const active = this._laserStrokes$
      .getValue()
      .filter((s) => now - s.createdAt < s.ttlMs);

    const matchIdx = active.findIndex((s) => {
      if (opts?.strokeId) return s.id === opts.strokeId;
      return s.authorId === authorId && s.color === color && now - s.createdAt < s.ttlMs;
    });

    if (matchIdx >= 0) {
      const existing = active[matchIdx];
      const updated: IBoardLaserStroke = {
        ...existing,
        points: [...existing.points.slice(-47), pointEntry],
        ttlMs: opts?.ttlMs !== undefined ? ttlMs : existing.ttlMs,
      };
      const next = active.map((item, idx) => (idx === matchIdx ? updated : item));
      this._laserStrokes$.next(next);
      return { ...updated, points: updated.points.map((p) => ({ ...p })) };
    }

    this._laserSeq += 1;
    const stroke: IBoardLaserStroke = {
      id: opts?.strokeId || `laser-${authorId}-${this._laserSeq}`,
      authorId,
      color,
      points: [pointEntry],
      createdAt: now,
      ttlMs,
    };
    this._laserStrokes$.next([...active, stroke]);
    return { ...stroke, points: stroke.points.map((p) => ({ ...p })) };
  }

  pruneExpiredLaserStrokes(now = Date.now()): IBoardLaserStroke[] {
    const current = this._laserStrokes$.getValue();
    const remaining = current.filter((s) => now - s.createdAt < s.ttlMs);
    if (remaining.length !== current.length) {
      this._laserStrokes$.next(remaining);
    }
    return remaining.map((s) => ({
      ...s,
      points: s.points.map((p) => ({ ...p })),
    }));
  }

  getActiveLaserStrokes(now = Date.now()): IBoardLaserStroke[] {
    return this._laserStrokes$
      .getValue()
      .filter((s) => now - s.createdAt < s.ttlMs)
      .map((s) => ({
        ...s,
        points: s.points.map((p) => ({ ...p })),
      }));
  }

  clearLaserStrokes(): void {
    if (this._laserStrokes$.getValue().length > 0) {
      this._laserStrokes$.next([]);
    }
  }

  private _resolveActiveLeader(): IBoardCollaboratorPresence | undefined {
    const { followingUserId, spotlightHostId } = this._spotlight$.getValue();
    const myId = this._currentUserId$.getValue();
    const collaborators = this._collaborators$.getValue();

    if (followingUserId && followingUserId !== myId) {
      const target = collaborators.find((c) => c.userId === followingUserId);
      if (target) return target;
    }

    if (spotlightHostId && spotlightHostId !== myId) {
      const host = collaborators.find((c) => c.userId === spotlightHostId);
      if (host) return host;
    }

    return undefined;
  }

  private _syncViewportToActiveLeader(): void {
    const leader = this._resolveActiveLeader();
    if (!leader || !this._commandService || !this._univerInstanceService) {
      return;
    }
    const activeUnit = this._univerInstanceService.getCurrentUnitOfType<BoardUnitModel>(
      UniverInstanceType.UNIVER_BOARD
    );
    if (!activeUnit) {
      return;
    }
    this._commandService.syncExecuteCommand(SET_VIEWPORT_CMD_ID, {
      unitId: activeUnit.getUnitId(),
      viewport: { ...leader.viewport },
    });
  }
}
