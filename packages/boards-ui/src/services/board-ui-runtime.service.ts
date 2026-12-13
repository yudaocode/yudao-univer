import { createIdentifier, Disposable, Tools } from '@univerjs/core';
import {
  BoardInteractionMode,
  computeBoardConnectorPath,
  exportBoardToSvg,
  extractConnectorLabelText,
  extractElementPlainText,
  type IBoardConnectorElement,
  type IBoardElement,
  type IBoardElementFindResult,
  type IBoardPoint,
  type IBoardSettings,
  type IBoardUnitData,
  normalizeBoardSearchText,
  resolveElementWorldPosition,
} from '@yudaocode/univer-boards';
import { BehaviorSubject, type Observable } from 'rxjs';

export interface IBoardUIRuntimeViewport {
  panX: number;
  panY: number;
  zoom: number;
  width: number;
  height: number;
}

export interface IBoardUIMeasuredConnectorInfo {
  id: string;
  points: IBoardPoint[];
  bounds: {
    left: number;
    top: number;
    width: number;
    height: number;
    right: number;
    bottom: number;
  };
  labelBounds: Array<{
    left: number;
    top: number;
    width: number;
    height: number;
    right: number;
    bottom: number;
  }>;
}

export interface IBoardUIUnitRuntimeEntry {
  readonly unitId: string;
  readonly mounted$: Observable<boolean>;
  readonly viewport$: Observable<IBoardUIRuntimeViewport>;
  readonly interactionMode$: Observable<BoardInteractionMode>;
  readonly objectListPanelOpen$: Observable<boolean>;
  readonly settings$: Observable<IBoardSettings>;
  readonly searchQuery$: Observable<string>;

  isMounted(): boolean;
  setMounted(mounted: boolean): void;

  getViewport(): IBoardUIRuntimeViewport;
  setViewport(patch: Partial<IBoardUIRuntimeViewport>): void;

  getInteractionMode(): BoardInteractionMode;
  setInteractionMode(mode: BoardInteractionMode): void;

  getObjectListPanelOpen(): boolean;
  setObjectListPanelOpen(open: boolean): void;

  getSettings(): IBoardSettings;
  setSettings(patch: Partial<IBoardSettings>): void;

  getSearchQuery(): string;
  setSearchQuery(query: string): void;

  setDomRefs(refs: {
    stageElement?: HTMLElement | null;
    vectorSvgElement?: SVGSVGElement | null;
  }): void;
  getDomRefs(): {
    stageElement: HTMLElement | null;
    vectorSvgElement: SVGSVGElement | null;
  };

  setCommitActiveEditHandler(handler: (() => void) | null): void;
  commitActiveEdit(): void;
}

class BoardUIUnitRuntimeEntry implements IBoardUIUnitRuntimeEntry {
  private readonly _mounted$ = new BehaviorSubject<boolean>(false);
  readonly mounted$ = this._mounted$.asObservable();

  private readonly _viewport$ = new BehaviorSubject<IBoardUIRuntimeViewport>({
    panX: 0,
    panY: 0,
    zoom: 1,
    width: 1120,
    height: 700,
  });
  readonly viewport$ = this._viewport$.asObservable();

  private readonly _interactionMode$ = new BehaviorSubject<BoardInteractionMode>(
    BoardInteractionMode.Editing
  );
  readonly interactionMode$ = this._interactionMode$.asObservable();

  private readonly _objectListPanelOpen$ = new BehaviorSubject<boolean>(true);
  readonly objectListPanelOpen$ = this._objectListPanelOpen$.asObservable();

  private readonly _settings$ = new BehaviorSubject<IBoardSettings>({
    snapToGrid: true,
    gridVisible: true,
    gridSize: 24,
    gridStyle: 'dots',
    darkCanvas: false,
    minimapVisible: true,
    rulerVisible: false,
    interactionMode: BoardInteractionMode.Editing,
    objectListPanelOpen: true,
    autoCaptureContainers: true,
  });
  readonly settings$ = this._settings$.asObservable();

  private readonly _searchQuery$ = new BehaviorSubject<string>('');
  readonly searchQuery$ = this._searchQuery$.asObservable();

  private _stageElement: HTMLElement | null = null;
  private _vectorSvgElement: SVGSVGElement | null = null;
  private _commitActiveEditHandler: (() => void) | null = null;

  constructor(readonly unitId: string) {}

  dispose(): void {
    this._stageElement = null;
    this._vectorSvgElement = null;
    this._commitActiveEditHandler = null;
    this._mounted$.complete();
    this._viewport$.complete();
    this._interactionMode$.complete();
    this._objectListPanelOpen$.complete();
    this._settings$.complete();
    this._searchQuery$.complete();
  }

  isMounted(): boolean {
    return this._mounted$.getValue();
  }

  setMounted(mounted: boolean): void {
    if (this._mounted$.getValue() !== mounted) {
      this._mounted$.next(mounted);
    }
  }

  getViewport(): IBoardUIRuntimeViewport {
    return { ...this._viewport$.getValue() };
  }

  setViewport(patch: Partial<IBoardUIRuntimeViewport>): void {
    const curr = this._viewport$.getValue();
    const next: IBoardUIRuntimeViewport = {
      panX: typeof patch.panX === 'number' ? patch.panX : curr.panX,
      panY: typeof patch.panY === 'number' ? patch.panY : curr.panY,
      zoom:
        typeof patch.zoom === 'number'
          ? Math.max(0.1, Math.min(4, patch.zoom))
          : curr.zoom,
      width: typeof patch.width === 'number' && patch.width > 0 ? patch.width : curr.width,
      height: typeof patch.height === 'number' && patch.height > 0 ? patch.height : curr.height,
    };
    if (
      next.panX !== curr.panX ||
      next.panY !== curr.panY ||
      next.zoom !== curr.zoom ||
      next.width !== curr.width ||
      next.height !== curr.height
    ) {
      this._viewport$.next(next);
    }
  }

  getInteractionMode(): BoardInteractionMode {
    return this._interactionMode$.getValue();
  }

  setInteractionMode(mode: BoardInteractionMode): void {
    if (this._interactionMode$.getValue() !== mode) {
      this._interactionMode$.next(mode);
    }
    const currSettings = this._settings$.getValue();
    if (currSettings.interactionMode !== mode) {
      this._settings$.next({ ...currSettings, interactionMode: mode });
    }
  }

  getObjectListPanelOpen(): boolean {
    return this._objectListPanelOpen$.getValue();
  }

  setObjectListPanelOpen(open: boolean): void {
    if (this._objectListPanelOpen$.getValue() !== open) {
      this._objectListPanelOpen$.next(open);
    }
    const currSettings = this._settings$.getValue();
    if (currSettings.objectListPanelOpen !== open) {
      this._settings$.next({ ...currSettings, objectListPanelOpen: open });
    }
  }

  getSettings(): IBoardSettings {
    return {
      ...this._settings$.getValue(),
      interactionMode: this._interactionMode$.getValue(),
      objectListPanelOpen: this._objectListPanelOpen$.getValue(),
    };
  }

  setSettings(patch: Partial<IBoardSettings>): void {
    const curr = this._settings$.getValue();
    const next: IBoardSettings = {
      ...curr,
      ...patch,
    };
    if (patch.gridStyle !== undefined && patch.gridVisible === undefined) {
      next.gridVisible = patch.gridStyle !== 'none';
    } else if (patch.gridVisible !== undefined && patch.gridStyle === undefined) {
      next.gridStyle = patch.gridVisible
        ? curr.gridStyle && curr.gridStyle !== 'none'
          ? curr.gridStyle
          : 'dots'
        : 'none';
    }
    if (patch.interactionMode !== undefined && patch.interactionMode !== this._interactionMode$.getValue()) {
      this._interactionMode$.next(patch.interactionMode);
    }
    if (
      patch.objectListPanelOpen !== undefined &&
      patch.objectListPanelOpen !== this._objectListPanelOpen$.getValue()
    ) {
      this._objectListPanelOpen$.next(patch.objectListPanelOpen);
    }
    this._settings$.next(next);
  }

  getSearchQuery(): string {
    return this._searchQuery$.getValue();
  }

  setSearchQuery(query: string): void {
    if (this._searchQuery$.getValue() !== query) {
      this._searchQuery$.next(query);
    }
  }

  setDomRefs(refs: {
    stageElement?: HTMLElement | null;
    vectorSvgElement?: SVGSVGElement | null;
  }): void {
    if (refs.stageElement !== undefined) {
      this._stageElement = refs.stageElement;
    }
    if (refs.vectorSvgElement !== undefined) {
      this._vectorSvgElement = refs.vectorSvgElement;
    }
  }

  getDomRefs(): {
    stageElement: HTMLElement | null;
    vectorSvgElement: SVGSVGElement | null;
  } {
    return {
      stageElement: this._stageElement,
      vectorSvgElement: this._vectorSvgElement,
    };
  }

  setCommitActiveEditHandler(handler: (() => void) | null): void {
    this._commitActiveEditHandler = handler;
  }

  commitActiveEdit(): void {
    if (this._commitActiveEditHandler) {
      this._commitActiveEditHandler();
    }
  }
}

const GLOBAL_BOARD_UI_RUNTIMES = new Map<string, BoardUIUnitRuntimeEntry>();

export function getOrCreateBoardUIRuntime(unitId: string): IBoardUIUnitRuntimeEntry {
  let entry = GLOBAL_BOARD_UI_RUNTIMES.get(unitId);
  if (!entry) {
    entry = new BoardUIUnitRuntimeEntry(unitId);
    GLOBAL_BOARD_UI_RUNTIMES.set(unitId, entry);
  }
  return entry;
}

export function peekBoardUIRuntime(unitId: string): IBoardUIUnitRuntimeEntry | undefined {
  return GLOBAL_BOARD_UI_RUNTIMES.get(unitId);
}

export function deleteBoardUIRuntime(unitId: string): void {
  const existing = GLOBAL_BOARD_UI_RUNTIMES.get(unitId);
  if (existing) {
    existing.dispose();
    GLOBAL_BOARD_UI_RUNTIMES.delete(unitId);
  }
}

export interface IBoardUIRuntimeRegistry {
  getOrCreate(unitId: string): IBoardUIUnitRuntimeEntry;
  get(unitId: string): IBoardUIUnitRuntimeEntry | undefined;
  remove(unitId: string): void;
  measureRenderedConnectors(
    unitId: string,
    snapshot: IBoardUnitData,
    elementIds?: readonly string[]
  ): IBoardUIMeasuredConnectorInfo[];
  buildRenderedSvgScene(unitId: string, snapshot: IBoardUnitData): string;
}

export const IBoardUIRuntimeRegistry = createIdentifier<IBoardUIRuntimeRegistry>(
  'yudao.boards-ui.runtime-registry'
);

export class BoardUIRuntimeRegistry extends Disposable implements IBoardUIRuntimeRegistry {
  private readonly _ownedIds = new Set<string>();

  override dispose(): void {
    super.dispose();
    for (const id of this._ownedIds) {
      const entry = GLOBAL_BOARD_UI_RUNTIMES.get(id);
      if (entry && !entry.isMounted()) {
        deleteBoardUIRuntime(id);
      }
    }
    this._ownedIds.clear();
  }

  getOrCreate(unitId: string): IBoardUIUnitRuntimeEntry {
    this._ownedIds.add(unitId);
    return getOrCreateBoardUIRuntime(unitId);
  }

  get(unitId: string): IBoardUIUnitRuntimeEntry | undefined {
    return peekBoardUIRuntime(unitId);
  }

  remove(unitId: string): void {
    this._ownedIds.delete(unitId);
    deleteBoardUIRuntime(unitId);
  }

  measureRenderedConnectors(
    unitId: string,
    snapshot: IBoardUnitData,
    elementIds?: readonly string[]
  ): IBoardUIMeasuredConnectorInfo[] {
    return measureBoardConnectorsWithRuntime(unitId, snapshot, elementIds);
  }

  buildRenderedSvgScene(unitId: string, snapshot: IBoardUnitData): string {
    return buildBoardSvgSceneWithRuntime(unitId, snapshot);
  }
}

export function buildBoardElementNormalizedText(el: IBoardElement): string {
  const parts: string[] = [extractElementPlainText(el)];
  if (el.name) {
    parts.push(el.name);
  }
  if (el.type === 'container' && el.containerData?.swimlane?.lanes) {
    for (const lane of el.containerData.swimlane.lanes) {
      if (lane.title) parts.push(lane.title);
    }
  } else if (el.type === 'swimlane' && el.lanes) {
    for (const lane of el.lanes) {
      if (lane.title) parts.push(lane.title);
    }
  } else if (el.type === 'entityCard' && el.fields) {
    for (const f of el.fields) {
      parts.push(f.name, f.type);
    }
  }
  return normalizeBoardSearchText(parts.filter(Boolean).join(' '));
}

export function findBoardElementsByNormalizedText(
  snapshot: IBoardUnitData,
  query: string | RegExp,
  options?: { caseSensitive?: boolean; includeHidden?: boolean }
): IBoardElementFindResult[] {
  if (typeof query === 'string' && normalizeBoardSearchText(query).length === 0) {
    return [];
  }
  const regex =
    query instanceof RegExp
      ? new RegExp(query.source, query.flags.replace(/g/g, ''))
      : new RegExp(
          normalizeBoardSearchText(query).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
          options?.caseSensitive ? '' : 'i'
        );

  const activePageId =
    snapshot.activePageId ?? snapshot.pageOrder?.[0] ?? `${snapshot.id || 'board'}-page-1`;
  const order = snapshot.elementOrder.length
    ? snapshot.elementOrder
    : Object.keys(snapshot.elements);
  const seen = new Set<string>();
  const results: IBoardElementFindResult[] = [];

  const visitId = (id: string) => {
    if (seen.has(id)) return;
    seen.add(id);
    const el = snapshot.elements[id];
    if (!el) return;
    if (!(options?.includeHidden ?? false) && el.hidden) return;
    const normalized = buildBoardElementNormalizedText(el);
    if (!normalized) return;
    const match = regex.exec(normalized);
    if (!match) return;

    let left = el.x;
    let top = el.y;
    let width = el.width;
    let height = el.height;
    if (el.type === 'connector') {
      const routed = computeBoardConnectorPath(el, snapshot.elements);
      left = routed.bounds.x;
      top = routed.bounds.y;
      width = routed.bounds.width;
      height = routed.bounds.height;
    } else {
      const world = resolveElementWorldPosition(el, snapshot.elements);
      left = world.x;
      top = world.y;
    }

    results.push({
      id: el.id,
      elementId: el.id,
      pageId: activePageId,
      type: el.type,
      text: normalized,
      matchedText: match[0],
      matchIndex: match.index,
      ...(el.name ? { name: el.name } : {}),
      bounds: {
        left,
        top,
        width,
        height,
        right: left + width,
        bottom: top + height,
      },
      element: Tools.deepClone(el),
    });
  };

  for (const id of order) visitId(id);
  for (const id of Object.keys(snapshot.elements)) visitId(id);
  return results;
}

export function measureBoardConnectorsWithRuntime(
  unitId: string,
  snapshot: IBoardUnitData,
  elementIds?: readonly string[]
): IBoardUIMeasuredConnectorInfo[] {
  const filterSet = elementIds && elementIds.length > 0 ? new Set(elementIds) : null;
  const runtime = peekBoardUIRuntime(unitId);
  const svgEl = runtime?.getDomRefs().vectorSvgElement ?? null;
  const order = snapshot.elementOrder.length
    ? snapshot.elementOrder
    : Object.keys(snapshot.elements);

  const out: IBoardUIMeasuredConnectorInfo[] = [];
  for (const id of order) {
    if (filterSet && !filterSet.has(id)) continue;
    const el = snapshot.elements[id];
    if (!el || el.hidden || el.type !== 'connector') continue;
    const conn = el as IBoardConnectorElement;
    const routed = computeBoardConnectorPath(conn, snapshot.elements);

    let bounds = {
      left: routed.bounds.x,
      top: routed.bounds.y,
      width: routed.bounds.width,
      height: routed.bounds.height,
      right: routed.bounds.x + routed.bounds.width,
      bottom: routed.bounds.y + routed.bounds.height,
    };

    const labelBounds: IBoardUIMeasuredConnectorInfo['labelBounds'] = [];
    const proLabels = conn.connectorData?.labels;
    const labelText =
      proLabels && proLabels.length > 0
        ? extractConnectorLabelText(proLabels[0].content)
        : conn.label;

    if (svgEl && typeof svgEl.querySelector === 'function') {
      const groupNode = svgEl.querySelector(
        `[data-element-id="${conn.id}"][data-element-type="connector"]`
      ) as SVGGraphicsElement | null;
      if (groupNode && typeof groupNode.getBBox === 'function') {
        try {
          const bbox = groupNode.getBBox();
          if (bbox && bbox.width > 0 && bbox.height > 0) {
            bounds = {
              left: bbox.x,
              top: bbox.y,
              width: bbox.width,
              height: bbox.height,
              right: bbox.x + bbox.width,
              bottom: bbox.y + bbox.height,
            };
          }
          const rectNode = groupNode.querySelector('rect') as SVGGraphicsElement | null;
          if (rectNode && typeof rectNode.getBBox === 'function') {
            const lb = rectNode.getBBox();
            if (lb && lb.width > 0 && lb.height > 0) {
              const lLeft = routed.labelPosition.x + lb.x;
              const lTop = routed.labelPosition.y + lb.y;
              labelBounds.push({
                left: lLeft,
                top: lTop,
                width: lb.width,
                height: lb.height,
                right: lLeft + lb.width,
                bottom: lTop + lb.height,
              });
            }
          }
        } catch {
          // Ignore SVG getBBox errors in synthetic DOM environments
        }
      }
    }

    if (labelBounds.length === 0 && labelText) {
      const lw = Math.max(48, labelText.length * 8 + 16);
      const lh = 22;
      const lLeft = routed.labelPosition.x - lw / 2;
      const lTop = routed.labelPosition.y - lh / 2;
      labelBounds.push({
        left: lLeft,
        top: lTop,
        width: lw,
        height: lh,
        right: lLeft + lw,
        bottom: lTop + lh,
      });
    }

    out.push({
      id: conn.id,
      points: routed.points.map((p) => ({ x: p.x, y: p.y })),
      bounds,
      labelBounds,
    });
  }

  return out;
}

export function buildBoardSvgSceneWithRuntime(
  unitId: string,
  snapshot: IBoardUnitData
): string {
  const runtime = peekBoardUIRuntime(unitId);
  const settings = runtime?.getSettings();
  return exportBoardToSvg(snapshot, {
    includeBackground: true,
    includeGrid: settings?.gridVisible ?? snapshot.gridStyle !== 'none',
    backgroundColorOverride:
      settings?.darkCanvas && (!snapshot.backgroundColor || snapshot.backgroundColor === '#F8FAFC')
        ? '#0F172A'
        : snapshot.backgroundColor,
  });
}
