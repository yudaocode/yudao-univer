import { Tools, UnitModel, UniverInstanceType } from '@univerjs/core';
import { BehaviorSubject, type Observable, Subject } from 'rxjs';
import {
  isContainerLikeElement,
  isSpatialParentLink,
  syncBoardSnapshotHierarchy,
} from '../presets/board-element-factories';
import { createDefaultBoardUnitData } from '../presets/board-presets';
import type {
  BoardGridStyle,
  IBoardBrainstormConfig,
  IBoardCommentPin,
  IBoardElement,
  IBoardFrameElement,
  IBoardPage,
  IBoardPermissionConfig,
  IBoardUnitData,
  IBoardViewport,
  IBoardVotingSession,
} from '../types/board-data';
import type {
  IBoardBackgroundData,
  IBoardMindMapMetadata,
  IBoardSettings,
  IBoardThemeData,
} from '../types/board-pro-types';

export interface IBoardUnitPropsPatch {
  name?: string;
  viewport?: Partial<IBoardViewport>;
  gridStyle?: BoardGridStyle;
  backgroundColor?: string;
  background?: IBoardBackgroundData | null;
  theme?: IBoardThemeData | null;
  settings?: Partial<IBoardSettings>;
  mindMaps?: Record<string, IBoardMindMapMetadata>;
  activePageId?: string;
  pages?: Record<string, IBoardPage>;
  pageOrder?: string[];
  snapToGrid?: boolean;
  frameOrder?: string[];
  elementOrder?: string[];
  brainstorm?: IBoardBrainstormConfig | null;
  votingSession?: IBoardVotingSession | null;
  permissions?: IBoardPermissionConfig | null;
}

export class BoardUnitModel extends UnitModel<IBoardUnitData, UniverInstanceType.UNIVER_BOARD> {
  override readonly type = UniverInstanceType.UNIVER_BOARD;

  private _snapshot: IBoardUnitData;
  private readonly _name$: BehaviorSubject<string>;
  override readonly name$: Observable<string>;

  private readonly _snapshotChanged$ = new Subject<IBoardUnitData>();
  readonly snapshotChanged$: Observable<IBoardUnitData> = this._snapshotChanged$.asObservable();

  constructor(snapshot?: Partial<IBoardUnitData>) {
    super();
    this._snapshot = createDefaultBoardUnitData(snapshot);
    this._name$ = new BehaviorSubject<string>(this._snapshot.name);
    this.name$ = this._name$.asObservable();
  }

  override dispose(): void {
    super.dispose();
    this._name$.complete();
    this._snapshotChanged$.complete();
  }

  override getUnitId(): string {
    return this._snapshot.id;
  }

  override setName(name: string): void {
    this._snapshot.name = name;
    this._name$.next(name);
    this.incrementRev();
    this._notifyChange();
  }

  getName(): string {
    return this._snapshot.name;
  }

  override getSnapshot(): IBoardUnitData {
    return this._snapshot;
  }

  save(): IBoardUnitData {
    return Tools.deepClone(this._snapshot);
  }

  override getRev(): number {
    return this._snapshot.rev;
  }

  override incrementRev(): void {
    this._snapshot.rev += 1;
  }

  override setRev(rev: number): void {
    this._snapshot.rev = rev;
  }

  getViewport(): IBoardViewport {
    return { ...this._snapshot.viewport };
  }

  getElement(elementId: string): IBoardElement | undefined {
    return this._snapshot.elements[elementId];
  }

  getElementsMap(): Record<string, IBoardElement> {
    return this._snapshot.elements;
  }

  getElementOrder(): string[] {
    return [...this._snapshot.elementOrder];
  }

  getElementsOrdered(): IBoardElement[] {
    const result: IBoardElement[] = [];
    const seen = new Set<string>();
    for (const id of this._snapshot.elementOrder) {
      const el = this._snapshot.elements[id];
      if (el && !seen.has(id)) {
        seen.add(id);
        result.push(el);
      }
    }
    for (const [id, el] of Object.entries(this._snapshot.elements)) {
      if (!seen.has(id)) {
        seen.add(id);
        result.push(el);
      }
    }
    return result;
  }

  getFramesOrdered(): IBoardFrameElement[] {
    const result: IBoardFrameElement[] = [];
    const seen = new Set<string>();
    for (const fid of this._snapshot.frameOrder) {
      const el = this._snapshot.elements[fid];
      if (el && el.type === 'frame' && !seen.has(fid)) {
        seen.add(fid);
        result.push(el);
      }
    }
    for (const el of this.getElementsOrdered()) {
      if (el.type === 'frame' && !seen.has(el.id)) {
        seen.add(el.id);
        result.push(el);
      }
    }
    return result;
  }

  getElementsInFrame(frameId: string): IBoardElement[] {
    const frame = this._snapshot.elements[frameId];
    if (!frame || !isContainerLikeElement(frame)) return [];
    const descendants = new Set(this.getContainerDescendantIds(frameId));
    return this.getElementsOrdered().filter((el) => {
      if (el.id === frameId || el.type === 'frame') return false;
      if (el.frameId === frameId || descendants.has(el.id)) return true;
      const cx = el.x + el.width / 2;
      const cy = el.y + el.height / 2;
      return (
        cx >= frame.x &&
        cx <= frame.x + frame.width &&
        cy >= frame.y &&
        cy <= frame.y + frame.height
      );
    });
  }

  getContainerChildIds(containerId: string): string[] {
    return this.getElementsOrdered()
      .filter(
        (el) =>
          el.parentId === containerId && isSpatialParentLink(el, this._snapshot.elements)
      )
      .map((el) => el.id);
  }

  getContainerDescendantIds(containerId: string): string[] {
    const result: string[] = [];
    const visited = new Set<string>([containerId]);
    const walk = (pid: string): void => {
      for (const el of this.getElementsOrdered()) {
        if (
          el.parentId === pid &&
          isSpatialParentLink(el, this._snapshot.elements) &&
          !visited.has(el.id)
        ) {
          visited.add(el.id);
          result.push(el.id);
          if (isContainerLikeElement(el)) {
            walk(el.id);
          }
        }
      }
    };
    walk(containerId);
    return result;
  }

  getElementParentChainIds(elementId: string): string[] {
    const chain: string[] = [];
    const visited = new Set<string>([elementId]);
    let curr = this._snapshot.elements[elementId];
    while (curr?.parentId && isSpatialParentLink(curr, this._snapshot.elements)) {
      if (visited.has(curr.parentId)) break;
      visited.add(curr.parentId);
      chain.push(curr.parentId);
      curr = this._snapshot.elements[curr.parentId];
    }
    return chain;
  }

  getComments(): IBoardCommentPin[] {
    return Tools.deepClone(this._snapshot.comments);
  }

  getBrainstormConfig(): IBoardBrainstormConfig | undefined {
    return this._snapshot.brainstorm ? Tools.deepClone(this._snapshot.brainstorm) : undefined;
  }

  getVotingSession(): IBoardVotingSession | undefined {
    return this._snapshot.votingSession ? Tools.deepClone(this._snapshot.votingSession) : undefined;
  }

  getPermissions(): IBoardPermissionConfig | undefined {
    return this._snapshot.permissions ? Tools.deepClone(this._snapshot.permissions) : undefined;
  }

  /** Internal synchronous mutators called exclusively by registered IMutation handlers */
  __applySnapshot(nextSnapshot: IBoardUnitData): void {
    const prevUnitId = this._snapshot.id;
    const normalized = createDefaultBoardUnitData({
      ...Tools.deepClone(nextSnapshot),
      id: prevUnitId,
    });
    const prevName = this._snapshot.name;
    this._snapshot = normalized;
    this.incrementRev();
    if (this._snapshot.name !== prevName) {
      this._name$.next(this._snapshot.name);
    }
    this._notifyChange();
  }

  __addElements(elements: IBoardElement[], insertAtBack = false): void {
    for (const raw of elements) {
      const el = Tools.deepClone(raw);
      this._snapshot.elements[el.id] = el;
      this._snapshot.elementOrder = this._snapshot.elementOrder.filter((id) => id !== el.id);
      if (el.type === 'frame' || insertAtBack) {
        // Place frames behind regular elements while maintaining frame relative order
        const firstNonFrameIdx = this._snapshot.elementOrder.findIndex(
          (id) => this._snapshot.elements[id]?.type !== 'frame'
        );
        if (firstNonFrameIdx === -1) {
          this._snapshot.elementOrder.push(el.id);
        } else {
          this._snapshot.elementOrder.splice(firstNonFrameIdx, 0, el.id);
        }
      } else {
        this._snapshot.elementOrder.push(el.id);
      }

      if (el.type === 'frame' && !this._snapshot.frameOrder.includes(el.id)) {
        this._snapshot.frameOrder.push(el.id);
      }
    }
    syncBoardSnapshotHierarchy(this._snapshot);
    this.incrementRev();
    this._notifyChange();
  }

  __updateElements(updates: Array<{ id: string; element: IBoardElement }>): void {
    const preferWorldIds = new Set<string>();
    for (const item of updates) {
      const prev = this._snapshot.elements[item.id];
      if (prev) {
        const next = Tools.deepClone(item.element);
        if (
          next.transform?.left === prev.transform?.left &&
          next.transform?.top === prev.transform?.top &&
          (next.x !== prev.x || next.y !== prev.y)
        ) {
          preferWorldIds.add(item.id);
        }
        this._snapshot.elements[item.id] = next;
      }
    }
    syncBoardSnapshotHierarchy(this._snapshot, { preferWorldIds });
    this.incrementRev();
    this._notifyChange();
  }

  __removeElements(elementIds: string[]): void {
    const idSet = new Set(elementIds);
    for (const id of elementIds) {
      delete this._snapshot.elements[id];
    }
    this._snapshot.elementOrder = this._snapshot.elementOrder.filter((id) => !idSet.has(id));
    this._snapshot.frameOrder = this._snapshot.frameOrder.filter((id) => !idSet.has(id));
    for (const el of Object.values(this._snapshot.elements)) {
      if (el.frameId && idSet.has(el.frameId)) {
        delete el.frameId;
      }
      if (el.parentId && idSet.has(el.parentId) && el.type !== 'mindmap') {
        delete el.parentId;
        delete el.laneId;
      }
    }
    syncBoardSnapshotHierarchy(this._snapshot, {
      preferWorldIds: new Set(Object.keys(this._snapshot.elements)),
    });
    this.incrementRev();
    this._notifyChange();
  }

  __setViewport(viewport: Partial<IBoardViewport>): void {
    this._snapshot.viewport = {
      panX: viewport.panX ?? this._snapshot.viewport.panX,
      panY: viewport.panY ?? this._snapshot.viewport.panY,
      zoom: Math.max(0.1, Math.min(4, viewport.zoom ?? this._snapshot.viewport.zoom)),
    };
    this._notifyChange();
  }

  __updateBoardProps(patch: IBoardUnitPropsPatch): void {
    if (patch.name !== undefined && patch.name !== this._snapshot.name) {
      this._snapshot.name = patch.name;
      this._name$.next(patch.name);
    }
    if (patch.viewport) {
      this._snapshot.viewport = {
        panX: patch.viewport.panX ?? this._snapshot.viewport.panX,
        panY: patch.viewport.panY ?? this._snapshot.viewport.panY,
        zoom: Math.max(0.1, Math.min(4, patch.viewport.zoom ?? this._snapshot.viewport.zoom)),
      };
    }
    if (patch.gridStyle !== undefined) {
      this._snapshot.gridStyle = patch.gridStyle;
    }
    if (patch.backgroundColor !== undefined) {
      this._snapshot.backgroundColor = patch.backgroundColor;
    }
    if (patch.background !== undefined) {
      if (patch.background === null) {
        delete this._snapshot.background;
      } else {
        this._snapshot.background = Tools.deepClone(patch.background);
      }
    }
    if (patch.theme !== undefined) {
      if (patch.theme === null) {
        delete this._snapshot.theme;
      } else {
        this._snapshot.theme = Tools.deepClone(patch.theme);
      }
    }
    if (patch.settings !== undefined) {
      this._snapshot.settings = {
        ...(this._snapshot.settings ?? {}),
        ...Tools.deepClone(patch.settings),
      };
    }
    if (patch.mindMaps !== undefined) {
      this._snapshot.mindMaps = Tools.deepClone(patch.mindMaps);
    }
    if (patch.activePageId !== undefined) {
      this._snapshot.activePageId = patch.activePageId;
    }
    if (patch.pages !== undefined) {
      this._snapshot.pages = Tools.deepClone(patch.pages);
    }
    if (patch.pageOrder !== undefined) {
      this._snapshot.pageOrder = [...patch.pageOrder];
    }
    if (patch.snapToGrid !== undefined) {
      this._snapshot.snapToGrid = patch.snapToGrid;
    }
    if (patch.frameOrder !== undefined) {
      this._snapshot.frameOrder = [...patch.frameOrder];
    }
    if (patch.elementOrder !== undefined) {
      this._snapshot.elementOrder = [...patch.elementOrder];
    }
    if (patch.brainstorm !== undefined) {
      if (patch.brainstorm === null) {
        delete this._snapshot.brainstorm;
      } else {
        this._snapshot.brainstorm = Tools.deepClone(patch.brainstorm);
      }
    }
    if (patch.votingSession !== undefined) {
      if (patch.votingSession === null) {
        delete this._snapshot.votingSession;
      } else {
        this._snapshot.votingSession = Tools.deepClone(patch.votingSession);
      }
    }
    if (patch.permissions !== undefined) {
      if (patch.permissions === null) {
        delete this._snapshot.permissions;
      } else {
        this._snapshot.permissions = Tools.deepClone(patch.permissions);
      }
    }
    syncBoardSnapshotHierarchy(this._snapshot, {
      preferWorldIds: new Set(Object.keys(this._snapshot.elements)),
    });
    this.incrementRev();
    this._notifyChange();
  }

  __setComments(comments: IBoardCommentPin[]): void {
    this._snapshot.comments = Tools.deepClone(comments);
    this.incrementRev();
    this._notifyChange();
  }

  private _notifyChange(): void {
    this._snapshotChanged$.next(this._snapshot);
  }
}
