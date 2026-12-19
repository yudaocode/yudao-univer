import {
  generateRandomId,
  ICommandService,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { useDependency, useObservable } from '@univerjs/ui';
import {
  AddBoardCommentCommand,
  AddBoardElementsCommand,
  AddMindmapChildCommand,
  AddMindmapSiblingCommand,
  type BoardActiveTool,
  BoardInteractionMode,
  type BoardPortSide,
  type BoardShapeType,
  type BoardUnitModel,
  buildPenSvgPath,
  buildShapeSvgPath,
  CastBoardSessionVoteCommand,
  computeBoardBounds,
  computeBoardConnectorPath,
  containsInlineLatexMath,
  convertBrushModelToPenModel,
  createBoardContainerElement,
  createBoardSwimlaneElement,
  DeleteBoardElementsCommand,
  extractConnectorLabelText,
  findClosestInkPenSegment,
  getElementPortPoint,
  getInkModelBounds,
  type IBoardChartElement,
  type IBoardConnectorElement,
  type IBoardContainerElement,
  type IBoardElement,
  type IBoardEntityCardElement,
  type IBoardFrameElement,
  type IBoardInkElement,
  type IBoardInkPoint,
  type IBoardLatexElement,
  type IBoardMindmapElement,
  IBoardSelectionService,
  type IBoardSettings,
  type IBoardShapeElement,
  type IBoardStickyElement,
  type IBoardSwimlaneElement,
  type IBoardTableElement,
  type IBoardUnitData,
  type IInkPenHandleRef,
  type IInkPenModel,
  insertInkPenAnchorAt,
  isInkPenHandleVisible,
  isMindmapNodeCollapsedHidden,
  isSpatialParentLink,
  isStickyMaskedForViewer,
  moveInkPenAnchorPoint,
  renderBoardChartPlotSvg,
  renderBoardLatexSvg,
  renderTextWithInlineLatexSvg,
  resolveBoardResourceDataUri,
  resolveDropTargetAtPoint,
  resolveElementWorldPosition,
  resolveStickyPalette,
  RevealPrivateBrainstormCommand,
  SetBoardViewportCommand,
  StartPrivateBrainstormCommand,
  StopPrivateBrainstormCommand,
  UpdateBoardElementsCommand,
  VoteBoardStickyCommand,
} from '@yudaocode/univer-boards';
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { of } from 'rxjs';
import {
  BoardBreakoutUsersIcon,
  BoardChartTableIcon,
  BoardCommentIcon,
  BoardConnectorIcon,
  BoardContainerIcon,
  BoardDownloadIcon,
  BoardEntityCardIcon,
  BoardEyeOffIcon,
  BoardEyeRevealIcon,
  BoardFitScreenIcon,
  BoardFollowIcon,
  BoardFrameIcon,
  BoardHandIcon,
  BoardInkIcon,
  BoardInspectorIcon,
  BoardLaserIcon,
  BoardLatexIcon,
  BoardMermaidIcon,
  BoardMindmapIcon,
  BoardPlayTourIcon,
  BoardPrintIcon,
  BoardResourceStencilIcon,
  BoardSelectIcon,
  BoardShapeIcon,
  BoardSpotlightIcon,
  BoardStickyIcon,
  BoardSwimlaneIcon,
  BoardTimerIcon,
  BoardTrophyRankIcon,
  BoardVoteThumbIcon,
} from '../../icons/board-icons';
import {
  ExportBoardFileOperation,
  FitBoardToScreenOperation,
  OpenBoardMermaidModalOperation,
  OpenBoardPrintModalOperation,
  OpenBoardResourceModalOperation,
  OpenBoardVotingModalOperation,
  StartBoardPresentationOperation,
  ToggleBoardInspectorOperation,
} from '../../operations/board-ui.operation';
import { getOrCreateBoardUIRuntime } from '../../services/board-ui-runtime.service';

export function computeResizedSwimlaneContainer(
  containerEl: IBoardContainerElement,
  dividerIndex: number,
  deltaWorldPx: number
): IBoardContainerElement | null {
  const cd = containerEl.containerData;
  const sw = cd?.swimlane;
  if (!cd || !sw || sw.lanes.length < 2) return null;

  const sorted = [...sw.lanes].sort((a, b) => a.order - b.order);
  if (dividerIndex < 1 || dividerIndex >= sorted.length) return null;

  const prevLane = sorted[dividerIndex - 1];
  const nextLane = sorted[dividerIndex];
  if (
    prevLane.collapsed ||
    nextLane.collapsed ||
    prevLane.locked ||
    nextLane.locked
  ) {
    return null;
  }

  const headerH = sw.headerSize ?? cd.headerSize ?? 40;
  const collapsedSize = sw.collapsedLaneSize ?? 36;
  const totalSpan = Math.max(
    1,
    sorted.reduce((sum, l) => sum + (l.collapsed ? collapsedSize : l.size), 0)
  );
  const availPx =
    sw.orientation === 'vertical'
      ? Math.max(24, containerEl.width)
      : Math.max(24, containerEl.height - headerH);

  const deltaSpan = deltaWorldPx * (totalSpan / availPx);
  const minPrev = prevLane.minSize ?? 60;
  const minNext = nextLane.minSize ?? 60;
  const pairTotal = prevLane.size + nextLane.size;

  const nextPrevSize = Math.round(
    Math.max(minPrev, Math.min(Math.max(minPrev, pairTotal - minNext), prevLane.size + deltaSpan))
  );
  const nextNextSize = Math.max(minNext, Math.round(pairTotal - nextPrevSize));

  const nextContainer = Tools.deepClone(containerEl);
  nextContainer.containerData.swimlane!.lanes = sorted.map((lane, idx) => {
    if (idx === dividerIndex - 1) return { ...lane, order: idx, size: nextPrevSize };
    if (idx === dividerIndex) return { ...lane, order: idx, size: nextNextSize };
    return { ...lane, order: idx };
  });
  return nextContainer;
}

export function buildDropReparentElementUpdates(
  snapshot: IBoardUnitData,
  movableIds: readonly string[],
  newWorldPositions: Map<string, { x: number; y: number }>,
  options?: { autoCapture?: boolean }
): Array<{
  id: string;
  patch?: Partial<IBoardElement> & Record<string, unknown>;
  element?: IBoardElement;
}> {
  const movedSet = new Set(movableIds);
  const autoCapture = options?.autoCapture !== false;
  const updates: Array<{
    id: string;
    patch?: Partial<IBoardElement> & Record<string, unknown>;
    element?: IBoardElement;
  }> = [];

  for (const id of movableIds) {
    const el = snapshot.elements[id];
    const nextPos = newWorldPositions.get(id);
    if (!el || !nextPos) continue;

    // Descendant moving together with its dragged parent container keeps its parent relationship
    if (el.parentId && movedSet.has(el.parentId) && isSpatialParentLink(el, snapshot.elements)) {
      updates.push({
        id,
        patch: { x: nextPos.x, y: nextPos.y },
      });
      continue;
    }

    if (
      !autoCapture ||
      el.type === 'frame' ||
      el.type === 'connector' ||
      el.type === 'ink' ||
      el.type === 'mindmap'
    ) {
      updates.push({
        id,
        patch: { x: nextPos.x, y: nextPos.y },
      });
      continue;
    }

    const oldParent = el.parentId ? snapshot.elements[el.parentId] : undefined;
    if (
      oldParent &&
      oldParent.type === 'container' &&
      oldParent.containerData?.behavior?.membershipLocked
    ) {
      const parentWorld = resolveElementWorldPosition(oldParent, snapshot.elements);
      const lockedChild = Tools.deepClone(el);
      lockedChild.x = nextPos.x;
      lockedChild.y = nextPos.y;
      lockedChild.transform = {
        ...(lockedChild.transform ?? {}),
        left: nextPos.x - parentWorld.x,
        top: nextPos.y - parentWorld.y,
        width: el.width,
        height: el.height,
        rotation: el.rotation ?? el.transform?.rotation ?? 0,
      };
      updates.push({ id, element: lockedChild });
      continue;
    }

    const dropCenter = {
      x: nextPos.x + el.width / 2,
      y: nextPos.y + el.height / 2,
    };
    const dropTarget = resolveDropTargetAtPoint(snapshot, dropCenter, {
      draggedElementIds: movableIds,
      onlySpatialContainers: true,
    });

    const nextEl = Tools.deepClone(el);
    nextEl.x = nextPos.x;
    nextEl.y = nextPos.y;

    if (dropTarget) {
      const targetParent = snapshot.elements[dropTarget.containerId];
      if (
        targetParent &&
        !(
          el.type === 'container' &&
          targetParent.type === 'container' &&
          targetParent.containerData?.behavior?.acceptsContainer === false
        )
      ) {
        const parentWorld = resolveElementWorldPosition(targetParent, snapshot.elements);
        nextEl.parentId = dropTarget.containerId;
        if (dropTarget.laneId) {
          nextEl.laneId = dropTarget.laneId;
        } else {
          delete nextEl.laneId;
        }
        nextEl.transform = {
          ...(nextEl.transform ?? {}),
          left: nextPos.x - parentWorld.x,
          top: nextPos.y - parentWorld.y,
          width: el.width,
          height: el.height,
          rotation: el.rotation ?? el.transform?.rotation ?? 0,
        };
        updates.push({ id, element: nextEl });
        continue;
      }
    }

    delete nextEl.parentId;
    delete nextEl.laneId;
    nextEl.transform = {
      ...(nextEl.transform ?? {}),
      left: nextPos.x,
      top: nextPos.y,
      width: el.width,
      height: el.height,
      rotation: el.rotation ?? el.transform?.rotation ?? 0,
    };
    updates.push({ id, element: nextEl });
  }

  return updates;
}

type ResizeHandleDir = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

const RESIZE_HANDLES: ResizeHandleDir[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
const PORT_SIDES: BoardPortSide[] = ['top', 'right', 'bottom', 'left'];

const QUICK_SHAPES: Array<{ type: BoardShapeType; label: string }> = [
  { type: 'roundRect', label: '圆角节点' },
  { type: 'rect', label: '矩形模块' },
  { type: 'diamond', label: '条件菱形' },
  { type: 'cylinder', label: '存储数据库' },
  { type: 'hexagon', label: '网关六边形' },
  { type: 'ellipse', label: '起止椭圆' },
  { type: 'parallelogram', label: '输入输出' },
  { type: 'cloud', label: '外部云服务' },
  { type: 'document', label: '单据文档' },
  { type: 'actor', label: '业务角色' },
  { type: 'callout', label: '说明标注' },
];

function resolveCanvasMarkerUrl(marker?: string): string | undefined {
  if (!marker || marker === 'none') return undefined;
  switch (marker) {
    case 'filledArrow':
    case 'arrow':
      return 'url(#canvas-marker-arrow)';
    case 'openArrow':
      return 'url(#canvas-marker-openArrow)';
    case 'filledTriangle':
      return 'url(#canvas-marker-filledTriangle)';
    case 'openTriangle':
    case 'triangle':
      return 'url(#canvas-marker-triangle)';
    case 'openDiamond':
    case 'diamond':
      return 'url(#canvas-marker-diamond)';
    case 'filledDiamond':
      return 'url(#canvas-marker-filledDiamond)';
    case 'bar':
    case 'doubleBar':
    case 'crowsFootOne':
      return 'url(#canvas-marker-crowsFootOne)';
    case 'crowFoot':
    case 'crowsFootMany':
      return 'url(#canvas-marker-crowsFootMany)';
    default:
      return 'url(#canvas-marker-arrow)';
  }
}

function formatCountdown(sec: number): string {
  const safe = Math.max(0, Math.floor(sec));
  const m = String(Math.floor(safe / 60)).padStart(2, '0');
  const s = String(safe % 60).padStart(2, '0');
  return `${m}:${s}`;
}

export const BoardsInfiniteCanvas: React.FC = () => {
  const instanceService = useDependency(IUniverInstanceService);
  const commandService = useDependency(ICommandService);
  const selectionService = useDependency(IBoardSelectionService);

  const unit = useObservable(
    () => instanceService.getCurrentTypeOfUnit$<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    instanceService.getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD),
    false,
    [instanceService]
  );

  const snapshot = useObservable(
    () => (unit ? unit.snapshotChanged$ : of(null)),
    unit ? unit.getSnapshot() : null,
    false,
    [unit]
  );

  const selectedIds = useObservable(
    selectionService.selectedIds$,
    selectionService.getSelectedIds()
  );
  const editingId = useObservable(
    selectionService.editingElementId$,
    selectionService.getEditingElementId()
  );
  const activeTool = useObservable(
    selectionService.activeTool$,
    selectionService.getActiveTool()
  );
  const activeShapeType = useObservable(
    selectionService.activeShapeType$,
    selectionService.getActiveShapeType()
  );
  const activeStickyColor = useObservable(
    selectionService.activeStickyColor$,
    selectionService.getActiveStickyColor()
  );
  const presentation = useObservable(
    selectionService.presentation$,
    selectionService.getPresentationState()
  );
  const timer = useObservable(selectionService.timer$, selectionService.getTimerState());
  const currentUserId = useObservable(
    selectionService.currentUserId$,
    selectionService.getCurrentUserId()
  );
  const collaborators = useObservable(
    selectionService.collaborators$,
    selectionService.getCollaborators()
  );
  const spotlight = useObservable(
    selectionService.spotlight$,
    selectionService.getSpotlightState()
  );
  const laserStrokes = useObservable(
    selectionService.laserStrokes$,
    selectionService.getActiveLaserStrokes()
  );
  const inkAnchorEditId = useObservable(
    selectionService.inkAnchorEditElementId$,
    selectionService.getInkAnchorEditElementId()
  );
  const inkActiveAnchorIndex = useObservable(
    selectionService.inkActiveAnchorIndex$,
    selectionService.getInkActiveAnchorIndex()
  );

  const stageRef = useRef<HTMLDivElement | null>(null);
  const vectorSvgRef = useRef<SVGSVGElement | null>(null);
  const commitEditRef = useRef<(() => void) | null>(null);
  const [spacePressed, setSpacePressed] = useState(false);
  const [hoveredElementId, setHoveredElementId] = useState<string | null>(null);
  const [shapeMenuOpen, setShapeMenuOpen] = useState(false);
  const [widgetMenuOpen, setWidgetMenuOpen] = useState(false);
  const [editingDraft, setEditingDraft] = useState('');

  const runtimeEntry = useMemo(
    () => (unit ? getOrCreateBoardUIRuntime(unit.getUnitId()) : null),
    [unit]
  );
  const runtimeInteractionMode = useObservable(
    () =>
      runtimeEntry
        ? runtimeEntry.interactionMode$
        : of(BoardInteractionMode.Editing),
    runtimeEntry ? runtimeEntry.getInteractionMode() : BoardInteractionMode.Editing,
    false,
    [runtimeEntry]
  );
  const runtimeSettings = useObservable<IBoardSettings | null>(
    () => (runtimeEntry ? runtimeEntry.settings$ : of(null)),
    runtimeEntry ? runtimeEntry.getSettings() : null,
    false,
    [runtimeEntry]
  );

  // Transient interactive gestures
  const [dragDelta, setDragDelta] = useState<{
    ids: Set<string>;
    dx: number;
    dy: number;
  } | null>(null);
  const [resizeDraft, setResizeDraft] = useState<{
    id: string;
    x: number;
    y: number;
    width: number;
    height: number;
  } | null>(null);
  const [laneResizeDraft, setLaneResizeDraft] = useState<IBoardContainerElement | null>(null);
  const [marqueeBox, setMarqueeBox] = useState<{
    x1: number;
    y1: number;
    x2: number;
    y2: number;
  } | null>(null);
  const [connectingDraft, setConnectingDraft] = useState<{
    fromElementId: string;
    fromPort: BoardPortSide;
    startX: number;
    startY: number;
    currX: number;
    currY: number;
  } | null>(null);
  const [inkDraft, setInkDraft] = useState<IBoardInkPoint[] | null>(null);
  const [inkPenDraft, setInkPenDraft] = useState<{
    elementId: string;
    model: IInkPenModel;
  } | null>(null);
  const [laserTrail, setLaserTrail] = useState<Array<{ x: number; y: number; ts: number }>>([]);

  const gestureRef = useRef<
    | { kind: 'pan'; startClientX: number; startClientY: number; origPanX: number; origPanY: number }
    | {
        kind: 'move';
        startBoardX: number;
        startBoardY: number;
        movableIds: string[];
        origPositions: Map<string, { x: number; y: number }>;
      }
    | {
        kind: 'resize';
        id: string;
        dir: ResizeHandleDir;
        startBoardX: number;
        startBoardY: number;
        origRect: { x: number; y: number; width: number; height: number };
      }
    | {
        kind: 'lane-resize';
        origContainer: IBoardContainerElement;
        dividerIndex: number;
        orientation: 'vertical' | 'horizontal';
        startBoardX: number;
        startBoardY: number;
      }
    | { kind: 'marquee'; startBoardX: number; startBoardY: number }
    | {
        kind: 'connect';
        fromElementId: string;
        fromPort: BoardPortSide;
        startX: number;
        startY: number;
      }
    | { kind: 'ink'; points: IBoardInkPoint[] }
    | {
        kind: 'ink-anchor';
        elementId: string;
        origModel: IInkPenModel;
        handleRef: IInkPenHandleRef;
      }
    | null
  >(null);

  const currentSnap = snapshot ?? unit?.getSnapshot() ?? null;
  const effectiveInteractionMode: BoardInteractionMode =
    runtimeEntry?.isMounted()
      ? runtimeInteractionMode
      : (currentSnap?.settings?.interactionMode ?? runtimeInteractionMode);
  const isViewingMode = effectiveInteractionMode === BoardInteractionMode.Viewing;

  // Sync live UI runtime entry lifecycle, DOM refs, and viewport
  useEffect(() => {
    if (!runtimeEntry || !unit) return undefined;
    const initSnap = unit.getSnapshot();
    runtimeEntry.setMounted(true);
    runtimeEntry.setDomRefs({
      stageElement: stageRef.current,
      vectorSvgElement: vectorSvgRef.current,
    });
    if (initSnap.settings) {
      runtimeEntry.setSettings(initSnap.settings);
    }
    return () => {
      runtimeEntry.setCommitActiveEditHandler(null);
      runtimeEntry.setDomRefs({ stageElement: null, vectorSvgElement: null });
      runtimeEntry.setMounted(false);
    };
  }, [runtimeEntry, unit]);

  useEffect(() => {
    if (!runtimeEntry || !currentSnap) return;
    const vp = selectionService.resolveEffectiveViewport(currentSnap.viewport);
    const width = stageRef.current?.clientWidth || 1120;
    const height = stageRef.current?.clientHeight || 700;
    runtimeEntry.setViewport({
      panX: vp.panX,
      panY: vp.panY,
      zoom: vp.zoom,
      width,
      height,
    });
    runtimeEntry.setDomRefs({
      stageElement: stageRef.current,
      vectorSvgElement: vectorSvgRef.current,
    });
  }, [runtimeEntry, currentSnap, selectionService]);

  useEffect(() => {
    if (!runtimeEntry) return;
    runtimeEntry.setCommitActiveEditHandler(() => {
      commitEditRef.current?.();
    });
  }, [runtimeEntry]);

  // Workshop Countdown Timer Tick
  useEffect(() => {
    if (!timer.running) return undefined;
    const handle = setInterval(() => {
      const latest = selectionService.getTimerState();
      if (!latest.running) return;
      if (latest.remainingSec <= 1) {
        selectionService.setTimerState({ remainingSec: 0, running: false });
      } else {
        selectionService.setTimerState({ remainingSec: latest.remainingSec - 1 });
      }
    }, 1000);
    return () => clearInterval(handle);
  }, [timer.running, selectionService]);

  // Laser trail decay
  useEffect(() => {
    if (
      (!presentation.laserActive && activeTool !== 'laser' && laserStrokes.length === 0) &&
      laserTrail.length === 0
    ) {
      return undefined;
    }
    const timerId = setInterval(() => {
      const cutoff = Date.now() - 800;
      setLaserTrail((prev) => prev.filter((pt) => pt.ts >= cutoff));
      selectionService.pruneExpiredLaserStrokes();
    }, 120);
    return () => clearInterval(timerId);
  }, [presentation.laserActive, activeTool, laserTrail.length, laserStrokes.length, selectionService]);

  // Keyboard shortcuts
  useEffect(() => {
    if (typeof window === 'undefined') return undefined;
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable)) {
        return;
      }
      if (e.code === 'Space') {
        setSpacePressed(true);
        return;
      }
      const key = e.key.toLowerCase();
      if (key === 'v') selectionService.setActiveTool('select');
      else if (key === 'h') selectionService.setActiveTool('hand');
      else if (isViewingMode) return;
      else if (key === 'f') selectionService.setActiveTool('frame');
      else if (key === 'g' && !e.metaKey && !e.ctrlKey) selectionService.setActiveTool('container');
      else if (key === 's' && !e.metaKey && !e.ctrlKey) selectionService.setActiveTool('swimlane');
      else if (key === 'n') selectionService.setActiveTool('sticky');
      else if (key === 'l') selectionService.setActiveTool('connector');
      else if (key === 'p') selectionService.setActiveTool('ink');
      else if (key === 'm') selectionService.setActiveTool('mindmap');
      else if (key === 'e') selectionService.setActiveTool('entityCard');
      else if ((e.key === 'Delete' || e.key === 'Backspace') && unit) {
        const ids = selectionService.getSelectedIds();
        if (ids.length > 0) {
          commandService.syncExecuteCommand(DeleteBoardElementsCommand.id, {
            unitId: unit.getUnitId(),
            elementIds: ids,
          });
        }
      }
    };
    const onKeyUp = (e: KeyboardEvent) => {
      if (e.code === 'Space') setSpacePressed(false);
    };
    window.addEventListener('keydown', onKeyDown);
    window.addEventListener('keyup', onKeyUp);
    return () => {
      window.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('keyup', onKeyUp);
    };
  }, [selectionService, commandService, unit, isViewingMode]);

  const screenToBoard = useCallback(
    (clientX: number, clientY: number): { x: number; y: number } => {
      const rect = stageRef.current?.getBoundingClientRect() ?? { left: 0, top: 0 };
      const rawVp = currentSnap?.viewport ?? { panX: 0, panY: 0, zoom: 1 };
      const vp = selectionService.resolveEffectiveViewport(rawVp);
      return {
        x: (clientX - rect.left - vp.panX) / vp.zoom,
        y: (clientY - rect.top - vp.panY) / vp.zoom,
      };
    },
    [currentSnap?.viewport, selectionService]
  );

  const effectiveElementsMap = useMemo(() => {
    if (!currentSnap) return {} as Record<string, IBoardElement>;
    if (!dragDelta && !resizeDraft && !laneResizeDraft) return currentSnap.elements;
    const next: Record<string, IBoardElement> = { ...currentSnap.elements };
    if (dragDelta) {
      for (const id of dragDelta.ids) {
        const orig = next[id];
        if (orig) {
          next[id] = { ...orig, x: orig.x + dragDelta.dx, y: orig.y + dragDelta.dy };
        }
      }
    }
    if (resizeDraft && next[resizeDraft.id]) {
      next[resizeDraft.id] = {
        ...next[resizeDraft.id],
        x: resizeDraft.x,
        y: resizeDraft.y,
        width: resizeDraft.width,
        height: resizeDraft.height,
      };
    }
    if (laneResizeDraft && next[laneResizeDraft.id]) {
      next[laneResizeDraft.id] = laneResizeDraft;
    }
    return next;
  }, [currentSnap, dragDelta, resizeDraft, laneResizeDraft]);

  if (!currentSnap || !unit) {
    return (
      <div className="yudao-boards-canvas-empty" data-testid="boards-canvas-empty">
        正在准备无限协作白板画布...
      </div>
    );
  }

  const unitId = unit.getUnitId();
  const effectiveViewport = selectionService.resolveEffectiveViewport(currentSnap.viewport);
  const { panX, panY, zoom } = effectiveViewport;
  const framesOrdered = unit.getFramesOrdered();
  const brainstorm = currentSnap.brainstorm;
  const votingSession = currentSnap.votingSession;
  const mySessionVotes = votingSession?.votesByUser[currentUserId] ?? [];
  const remainingSessionVotes = votingSession
    ? Math.max(0, votingSession.maxVotesPerUser - mySessionVotes.length)
    : 0;
  const isHostingSpotlight = spotlight.spotlightHostId === currentUserId;

  const orderedElements = (
    currentSnap.elementOrder.length
      ? currentSnap.elementOrder
      : Object.keys(currentSnap.elements)
  )
    .map((id) => effectiveElementsMap[id])
    .filter((el): el is IBoardElement => Boolean(el && !el.hidden));

  const visibleMindmaps = orderedElements.filter(
    (el): el is IBoardMindmapElement =>
      el.type === 'mindmap' && !isMindmapNodeCollapsedHidden(el, effectiveElementsMap)
  );
  const connectors = orderedElements.filter(
    (el): el is IBoardConnectorElement => el.type === 'connector'
  );

  // Minimap geometry calculation
  const worldBounds = computeBoardBounds(currentSnap, undefined, 80);
  const minimapW = 196;
  const minimapH = 128;
  const mmScale = Math.min(
    minimapW / Math.max(1, worldBounds.width),
    minimapH / Math.max(1, worldBounds.height)
  );
  const stageW = stageRef.current?.clientWidth || 1120;
  const stageH = stageRef.current?.clientHeight || 700;
  const viewWorldX = -panX / zoom;
  const viewWorldY = -panY / zoom;
  const viewWorldW = stageW / zoom;
  const viewWorldH = stageH / zoom;

  const commitInlineEdit = () => {
    if (!editingId) return;
    const el = currentSnap.elements[editingId];
    if (el) {
      if (el.type === 'frame' || el.type === 'swimlane' || el.type === 'entityCard' || el.type === 'chart') {
        commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId,
          updates: [{ id: el.id, patch: { title: editingDraft } }],
        });
      } else if (el.type === 'container') {
        const nextCd = {
          ...el.containerData,
          title: editingDraft,
        };
        commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId,
          updates: [{ id: el.id, patch: { title: editingDraft, containerData: nextCd } }],
        });
      } else if (el.type === 'sticky' || el.type === 'shape' || el.type === 'mindmap' || el.type === 'text') {
        commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId,
          updates: [{ id: el.id, patch: { text: editingDraft } }],
        });
      } else if (el.type === 'latex') {
        commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId,
          updates: [{ id: el.id, patch: { latex: editingDraft } }],
        });
      }
    }
    selectionService.setEditingElement(null);
  };
  commitEditRef.current = commitInlineEdit;

  const startInlineEdit = (el: IBoardElement) => {
    if (isViewingMode || el.locked) return;
    if (
      el.type === 'sticky' &&
      isStickyMaskedForViewer(el, currentSnap.brainstorm, currentUserId)
    ) {
      return;
    }
    const initial =
      el.type === 'frame' || el.type === 'swimlane' || el.type === 'entityCard' || el.type === 'chart'
        ? el.title
        : el.type === 'container'
          ? (el.containerData?.title ?? el.title ?? '')
          : el.type === 'sticky' || el.type === 'shape' || el.type === 'mindmap' || el.type === 'text'
          ? el.text
          : el.type === 'latex'
            ? el.latex
            : '';
    setEditingDraft(initial);
    selectionService.setEditingElement(el.id);
  };

  const handleWheel = (e: React.WheelEvent<HTMLDivElement>) => {
    e.preventDefault();
    const rect = stageRef.current?.getBoundingClientRect() ?? { left: 0, top: 0 };
    const cursorX = e.clientX - rect.left;
    const cursorY = e.clientY - rect.top;

    const factor = e.deltaY < 0 ? 1.1 : 0.9;
    const nextZoom = Math.max(0.1, Math.min(4, Number((zoom * factor).toFixed(3))));
    const nextPanX = Math.round(cursorX - ((cursorX - panX) / zoom) * nextZoom);
    const nextPanY = Math.round(cursorY - ((cursorY - panY) / zoom) * nextZoom);

    commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
      unitId,
      viewport: { panX: nextPanX, panY: nextPanY, zoom: nextZoom },
    });
  };

  const handleStagePointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (editingId) {
      commitInlineEdit();
    }
    setShapeMenuOpen(false);
    setWidgetMenuOpen(false);

    const boardPt = screenToBoard(e.clientX, e.clientY);

    if (spacePressed || activeTool === 'hand' || e.button === 1 || isViewingMode) {
      gestureRef.current = {
        kind: 'pan',
        startClientX: e.clientX,
        startClientY: e.clientY,
        origPanX: panX,
        origPanY: panY,
      };
      return;
    }

    if (activeTool === 'container') {
      const containerEl = createBoardContainerElement({
        left: Math.round(boardPt.x - 120),
        top: Math.round(boardPt.y - 60),
        width: 640,
        height: 360,
        title: '分组容器',
      });
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        unitId,
        elements: [containerEl],
        placement: 'back',
      });
      selectionService.setActiveTool('select');
      return;
    }

    if (activeTool === 'swimlane') {
      const swimlaneEl = createBoardSwimlaneElement({
        left: Math.round(boardPt.x - 140),
        top: Math.round(boardPt.y - 60),
        width: 720,
        height: 360,
        title: '跨职能流程泳道',
        orientation: 'vertical',
        headerSize: 40,
        lanes: [
          { id: `lane-${generateRandomId(4)}`, title: '泳道 1', size: 240, color: '#F8FAFC' },
          { id: `lane-${generateRandomId(4)}`, title: '泳道 2', size: 240, color: '#FFFFFF' },
          { id: `lane-${generateRandomId(4)}`, title: '泳道 3', size: 240, color: '#F8FAFC' },
        ],
      });
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        unitId,
        elements: [swimlaneEl],
        placement: 'back',
      });
      selectionService.setActiveTool('select');
      return;
    }

    if (activeTool === 'ink') {
      const startPt: IBoardInkPoint = { x: boardPt.x, y: boardPt.y, pressure: e.pressure || 0.5 };
      gestureRef.current = { kind: 'ink', points: [startPt] };
      setInkDraft([startPt]);
      return;
    }

    if (activeTool === 'comment') {
      commandService.syncExecuteCommand(AddBoardCommentCommand.id, {
        unitId,
        x: boardPt.x,
        y: boardPt.y,
        text: '新增团队评审意见',
      });
      selectionService.setActiveTool('select');
      return;
    }

    if (activeTool === 'laser') {
      selectionService.pushLaserPoint({ x: boardPt.x, y: boardPt.y });
      setLaserTrail((prev) => [...prev.slice(-18), { x: boardPt.x, y: boardPt.y, ts: Date.now() }]);
      return;
    }

    if (
      activeTool === 'frame' ||
      activeTool === 'sticky' ||
      activeTool === 'shape' ||
      activeTool === 'text' ||
      activeTool === 'mindmap' ||
      activeTool === 'entityCard' ||
      activeTool === 'table' ||
      activeTool === 'chart' ||
      activeTool === 'latex'
    ) {
      const extra: Record<string, unknown> = {
        x: Math.round(boardPt.x - 80),
        y: Math.round(boardPt.y - 40),
      };
      if (activeTool === 'shape') extra.shapeType = activeShapeType;
      if (activeTool === 'sticky') {
        extra.color = activeStickyColor;
        extra.authorId = currentUserId;
        extra.author = selectionService.getCurrentUserName();
      }
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        unitId,
        element: {
          type: activeTool,
          ...extra,
        } as Partial<IBoardElement> & { type: typeof activeTool },
      });
      selectionService.setActiveTool('select');
      return;
    }

    if (activeTool === 'connector') {
      const fromId = `conn-free-${generateRandomId(5)}`;
      commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
        unitId,
        element: {
          id: fromId,
          type: 'connector',
          routeType: 'orthogonal',
          from: { x: Math.round(boardPt.x), y: Math.round(boardPt.y) },
          to: { x: Math.round(boardPt.x + 180), y: Math.round(boardPt.y + 60) },
          x: Math.round(boardPt.x),
          y: Math.round(boardPt.y),
          width: 180,
          height: 60,
        },
      });
      selectionService.setActiveTool('select');
      return;
    }

    // Marquee selection on empty canvas
    if (!e.shiftKey) {
      selectionService.clearSelection();
    }
    gestureRef.current = {
      kind: 'marquee',
      startBoardX: boardPt.x,
      startBoardY: boardPt.y,
    };
    setMarqueeBox({
      x1: boardPt.x,
      y1: boardPt.y,
      x2: boardPt.x,
      y2: boardPt.y,
    });
  };

  const handleElementPointerDown = (e: React.PointerEvent, el: IBoardElement) => {
    if (spacePressed || activeTool === 'hand') return;
    e.stopPropagation();

    if (isViewingMode) {
      selectionService.selectElements([el.id]);
      return;
    }

    if (activeTool === 'connector') {
      const startPt = getElementPortPoint(el, 'right');
      gestureRef.current = {
        kind: 'connect',
        fromElementId: el.id,
        fromPort: 'right',
        startX: startPt.x,
        startY: startPt.y,
      };
      setConnectingDraft({
        fromElementId: el.id,
        fromPort: 'right',
        startX: startPt.x,
        startY: startPt.y,
        currX: startPt.x,
        currY: startPt.y,
      });
      return;
    }

    let nextSel = selectedIds;
    if (e.shiftKey) {
      selectionService.toggleSelectElement(el.id);
      nextSel = selectionService.getSelectedIds();
    } else if (!selectedIds.includes(el.id)) {
      selectionService.selectElements([el.id]);
      nextSel = [el.id];
    }

    if (el.locked) return;
    if (el.type === 'ink' && inkAnchorEditId === el.id) return;

    const boardPt = screenToBoard(e.clientX, e.clientY);
    const movableSet = new Set<string>(nextSel);

    // Dragging a container / swimlane / frame moves all nested descendants together!
    for (const id of nextSel) {
      const item = currentSnap.elements[id];
      if (
        item &&
        (item.type === 'frame' ||
          item.type === 'container' ||
          item.type === 'swimlane' ||
          item.type === 'group')
      ) {
        for (const descId of unit.getContainerDescendantIds(item.id)) {
          const desc = currentSnap.elements[descId];
          if (desc && !desc.locked) {
            movableSet.add(desc.id);
          }
        }
        if (item.type === 'frame') {
          for (const child of unit.getElementsInFrame(item.id)) {
            if (!child.locked) {
              movableSet.add(child.id);
            }
          }
        }
      }
    }

    const origPositions = new Map<string, { x: number; y: number }>();
    for (const id of movableSet) {
      const target = currentSnap.elements[id];
      if (target && !target.locked) {
        origPositions.set(id, { x: target.x, y: target.y });
      }
    }

    gestureRef.current = {
      kind: 'move',
      startBoardX: boardPt.x,
      startBoardY: boardPt.y,
      movableIds: Array.from(origPositions.keys()),
      origPositions,
    };
  };

  const handlePortPointerDown = (
    e: React.PointerEvent,
    el: IBoardElement,
    port: BoardPortSide
  ) => {
    e.stopPropagation();
    const pt = getElementPortPoint(el, port);
    gestureRef.current = {
      kind: 'connect',
      fromElementId: el.id,
      fromPort: port,
      startX: pt.x,
      startY: pt.y,
    };
    setConnectingDraft({
      fromElementId: el.id,
      fromPort: port,
      startX: pt.x,
      startY: pt.y,
      currX: pt.x,
      currY: pt.y,
    });
  };

  const handleResizePointerDown = (
    e: React.PointerEvent,
    el: IBoardElement,
    dir: ResizeHandleDir
  ) => {
    e.stopPropagation();
    if (el.locked || isViewingMode) return;
    const boardPt = screenToBoard(e.clientX, e.clientY);
    gestureRef.current = {
      kind: 'resize',
      id: el.id,
      dir,
      startBoardX: boardPt.x,
      startBoardY: boardPt.y,
      origRect: { x: el.x, y: el.y, width: el.width, height: el.height },
    };
  };

  const handleLaneDividerPointerDown = (
    e: React.PointerEvent,
    containerEl: IBoardContainerElement,
    dividerIndex: number
  ) => {
    e.stopPropagation();
    if (containerEl.locked || isViewingMode) return;
    const sw = containerEl.containerData?.swimlane;
    if (!sw) return;
    const boardPt = screenToBoard(e.clientX, e.clientY);
    gestureRef.current = {
      kind: 'lane-resize',
      origContainer: Tools.deepClone(containerEl),
      dividerIndex,
      orientation: sw.orientation === 'horizontal' ? 'horizontal' : 'vertical',
      startBoardX: boardPt.x,
      startBoardY: boardPt.y,
    };
  };

  const handleStagePointerMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const boardPt = screenToBoard(e.clientX, e.clientY);

    if (presentation.laserActive || activeTool === 'laser') {
      selectionService.pushLaserPoint({ x: boardPt.x, y: boardPt.y });
      setLaserTrail((prev) => [...prev.slice(-18), { x: boardPt.x, y: boardPt.y, ts: Date.now() }]);
    }

    const g = gestureRef.current;
    if (!g) return;

    if (g.kind === 'pan') {
      const dx = e.clientX - g.startClientX;
      const dy = e.clientY - g.startClientY;
      commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
        unitId,
        viewport: { panX: g.origPanX + dx, panY: g.origPanY + dy },
      });
    } else if (g.kind === 'move') {
      let dx = boardPt.x - g.startBoardX;
      let dy = boardPt.y - g.startBoardY;
      const snapEnabled =
        runtimeSettings?.snapToGrid ?? currentSnap.snapToGrid ?? true;
      if (snapEnabled) {
        dx = Math.round(dx / 8) * 8;
        dy = Math.round(dy / 8) * 8;
      }
      setDragDelta({ ids: new Set(g.movableIds), dx, dy });
    } else if (g.kind === 'lane-resize') {
      const deltaPx =
        g.orientation === 'vertical'
          ? boardPt.x - g.startBoardX
          : boardPt.y - g.startBoardY;
      const preview = computeResizedSwimlaneContainer(
        g.origContainer,
        g.dividerIndex,
        deltaPx
      );
      if (preview) {
        setLaneResizeDraft(preview);
      }
    } else if (g.kind === 'resize') {
      const dx = boardPt.x - g.startBoardX;
      const dy = boardPt.y - g.startBoardY;
      let { x, y, width, height } = g.origRect;
      if (g.dir.includes('e')) width = Math.max(36, width + dx);
      if (g.dir.includes('s')) height = Math.max(28, height + dy);
      if (g.dir.includes('w')) {
        const nextW = Math.max(36, width - dx);
        x += width - nextW;
        width = nextW;
      }
      if (g.dir.includes('n')) {
        const nextH = Math.max(28, height - dy);
        y += height - nextH;
        height = nextH;
      }
      setResizeDraft({
        id: g.id,
        x: Math.round(x),
        y: Math.round(y),
        width: Math.round(width),
        height: Math.round(height),
      });
    } else if (g.kind === 'marquee') {
      setMarqueeBox({
        x1: g.startBoardX,
        y1: g.startBoardY,
        x2: boardPt.x,
        y2: boardPt.y,
      });
    } else if (g.kind === 'connect') {
      setConnectingDraft((prev) =>
        prev ? { ...prev, currX: boardPt.x, currY: boardPt.y } : null
      );
    } else if (g.kind === 'ink') {
      const pt: IBoardInkPoint = { x: boardPt.x, y: boardPt.y, pressure: e.pressure || 0.5 };
      g.points.push(pt);
      setInkDraft([...g.points]);
    } else if (g.kind === 'ink-anchor') {
      const nextModel = moveInkPenAnchorPoint(g.origModel, g.handleRef, boardPt);
      setInkPenDraft({ elementId: g.elementId, model: nextModel });
    }
  };

  const handleStagePointerUp = (e: React.PointerEvent<HTMLDivElement>) => {
    const g = gestureRef.current;
    gestureRef.current = null;
    if (!g) return;

    const boardPt = screenToBoard(e.clientX, e.clientY);

    if (g.kind === 'move') {
      if (dragDelta && (Math.abs(dragDelta.dx) >= 1 || Math.abs(dragDelta.dy) >= 1)) {
        const newWorldPositions = new Map<string, { x: number; y: number }>();
        for (const id of g.movableIds) {
          const orig = g.origPositions.get(id);
          if (orig) {
            newWorldPositions.set(id, {
              x: Math.round(orig.x + dragDelta.dx),
              y: Math.round(orig.y + dragDelta.dy),
            });
          }
        }
        const autoCapture =
          !e.altKey &&
          (runtimeSettings?.autoCaptureContainers ??
            currentSnap.settings?.autoCaptureContainers ??
            true);
        const updates = buildDropReparentElementUpdates(
          currentSnap,
          g.movableIds,
          newWorldPositions,
          { autoCapture }
        );
        if (updates.length > 0) {
          commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
            unitId,
            updates,
          });
        }
      }
      setDragDelta(null);
    } else if (g.kind === 'lane-resize') {
      const deltaPx =
        g.orientation === 'vertical'
          ? boardPt.x - g.startBoardX
          : boardPt.y - g.startBoardY;
      const finalContainer =
        laneResizeDraft ??
        computeResizedSwimlaneContainer(g.origContainer, g.dividerIndex, deltaPx);
      if (finalContainer && Math.abs(deltaPx) >= 1) {
        commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId,
          updates: [{ id: finalContainer.id, element: finalContainer }],
        });
      }
      setLaneResizeDraft(null);
    } else if (g.kind === 'resize') {
      if (resizeDraft) {
        commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
          unitId,
          updates: [
            {
              id: resizeDraft.id,
              patch: {
                x: resizeDraft.x,
                y: resizeDraft.y,
                width: resizeDraft.width,
                height: resizeDraft.height,
              },
            },
          ],
        });
      }
      setResizeDraft(null);
    } else if (g.kind === 'marquee') {
      if (marqueeBox) {
        const minX = Math.min(marqueeBox.x1, marqueeBox.x2);
        const maxX = Math.max(marqueeBox.x1, marqueeBox.x2);
        const minY = Math.min(marqueeBox.y1, marqueeBox.y2);
        const maxY = Math.max(marqueeBox.y1, marqueeBox.y2);
        if (maxX - minX > 4 || maxY - minY > 4) {
          const hit = orderedElements
            .filter(
              (el) =>
                el.type !== 'frame' &&
                el.x + el.width >= minX &&
                el.x <= maxX &&
                el.y + el.height >= minY &&
                el.y <= maxY
            )
            .map((el) => el.id);
          selectionService.selectElements(hit);
        }
      }
      setMarqueeBox(null);
    } else if (g.kind === 'connect') {
      // Find target element under pointer release
      const targetEl = [...orderedElements]
        .reverse()
        .find(
          (el) =>
            el.id !== g.fromElementId &&
            el.type !== 'connector' &&
            el.type !== 'frame' &&
            el.type !== 'ink' &&
            boardPt.x >= el.x - 14 &&
            boardPt.x <= el.x + el.width + 14 &&
            boardPt.y >= el.y - 14 &&
            boardPt.y <= el.y + el.height + 14
        );

      let toEndpoint: IBoardConnectorElement['to'] = {
        x: Math.round(boardPt.x),
        y: Math.round(boardPt.y),
      };
      if (targetEl) {
        let bestPort: BoardPortSide = 'left';
        let bestDist = Infinity;
        for (const pSide of PORT_SIDES) {
          const pp = getElementPortPoint(targetEl, pSide);
          const d = Math.hypot(pp.x - boardPt.x, pp.y - boardPt.y);
          if (d < bestDist) {
            bestDist = d;
            bestPort = pSide;
          }
        }
        toEndpoint = { elementId: targetEl.id, port: bestPort };
      }

      if (Math.hypot(boardPt.x - g.startX, boardPt.y - g.startY) > 12) {
        commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
          unitId,
          element: {
            type: 'connector',
            routeType: 'orthogonal',
            from: { elementId: g.fromElementId, port: g.fromPort },
            to: toEndpoint,
            stroke: '#2563EB',
            strokeWidth: 2,
            endMarker: 'arrow',
            x: Math.min(g.startX, boardPt.x),
            y: Math.min(g.startY, boardPt.y),
            width: Math.max(20, Math.abs(boardPt.x - g.startX)),
            height: Math.max(20, Math.abs(boardPt.y - g.startY)),
          },
        });
      }
      setConnectingDraft(null);
    } else if (g.kind === 'ink') {
      if (g.points.length >= 2) {
        const xs = g.points.map((p) => p.x);
        const ys = g.points.map((p) => p.y);
        const minX = Math.min(...xs);
        const minY = Math.min(...ys);
        commandService.syncExecuteCommand(AddBoardElementsCommand.id, {
          unitId,
          element: {
            type: 'ink',
            points: g.points.map((p) => ({
              x: Number(p.x.toFixed(1)),
              y: Number(p.y.toFixed(1)),
              pressure: p.pressure,
            })),
            stroke: '#2563EB',
            strokeWidth: 3,
            opacity: 0.95,
            x: Math.round(minX),
            y: Math.round(minY),
            width: Math.max(8, Math.round(Math.max(...xs) - minX)),
            height: Math.max(8, Math.round(Math.max(...ys) - minY)),
          },
          selectAdded: false,
        });
      }
      setInkDraft(null);
    } else if (g.kind === 'ink-anchor') {
      const finalModel =
        inkPenDraft?.elementId === g.elementId
          ? inkPenDraft.model
          : moveInkPenAnchorPoint(g.origModel, g.handleRef, boardPt);
      const bounds = getInkModelBounds(finalModel);
      const pathData = buildPenSvgPath(finalModel, { x: 0, y: 0 });
      const nextW = Math.max(4, Math.round(bounds.width));
      const nextH = Math.max(4, Math.round(bounds.height));
      commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
        unitId,
        updates: [
          {
            id: g.elementId,
            patch: {
              penModel: finalModel,
              pathData,
              closed: finalModel.closed,
              points: finalModel.anchors.map((a) => ({
                x: Number(a.x.toFixed(2)),
                y: Number(a.y.toFixed(2)),
              })),
              x: Math.round(bounds.left),
              y: Math.round(bounds.top),
              width: nextW,
              height: nextH,
              transform: {
                left: bounds.left,
                top: bounds.top,
                width: nextW,
                height: nextH,
                rotation: 0,
              },
            },
          },
        ],
      });
      setInkPenDraft(null);
    }
  };

  const stepPresentationFrame = (delta: number) => {
    if (framesOrdered.length === 0) return;
    const nextIdx =
      (presentation.frameIndex + delta + framesOrdered.length) % framesOrdered.length;
    commandService.syncExecuteCommand(StartBoardPresentationOperation.id, {
      active: true,
      frameIndex: nextIdx,
    });
  };

  const setTimerPreset = (minutes: number) => {
    const sec = minutes * 60;
    selectionService.setTimerState({
      durationSec: sec,
      remainingSec: sec,
      running: false,
    });
  };

  const handleMinimapClick = (e: React.MouseEvent<SVGSVGElement>) => {
    const rect = e.currentTarget.getBoundingClientRect();
    const mx = e.clientX - rect.left;
    const my = e.clientY - rect.top;
    const targetWorldX = worldBounds.x + mx / mmScale;
    const targetWorldY = worldBounds.y + my / mmScale;
    const nextPanX = Math.round(stageW / 2 - targetWorldX * zoom);
    const nextPanY = Math.round(stageH / 2 - targetWorldY * zoom);
    commandService.syncExecuteCommand(SetBoardViewportCommand.id, {
      unitId,
      viewport: { panX: nextPanX, panY: nextPanY },
    });
  };

  const renderShapeNode = (el: IBoardShapeElement) => {
    const { width: w, height: h, fill, stroke, strokeWidth } = el;
    const dash = el.dashed ? '6 4' : undefined;
    if (el.shapeType === 'rect') {
      return (
        <rect
          x={1}
          y={1}
          width={Math.max(2, w - 2)}
          height={Math.max(2, h - 2)}
          rx={4}
          fill={fill}
          stroke={stroke}
          strokeWidth={strokeWidth}
          strokeDasharray={dash}
        />
      );
    }
    if (el.shapeType === 'roundRect') {
      return (
        <rect
          x={1}
          y={1}
          width={Math.max(2, w - 2)}
          height={Math.max(2, h - 2)}
          rx={Math.min(18, h / 2)}
          fill={fill}
          stroke={stroke}
          strokeWidth={strokeWidth}
          strokeDasharray={dash}
        />
      );
    }
    if (el.shapeType === 'ellipse') {
      return (
        <ellipse
          cx={w / 2}
          cy={h / 2}
          rx={Math.max(2, w / 2 - 1)}
          ry={Math.max(2, h / 2 - 1)}
          fill={fill}
          stroke={stroke}
          strokeWidth={strokeWidth}
          strokeDasharray={dash}
        />
      );
    }
    if (el.shapeType === 'cylinder') {
      const ry = Math.min(11, h * 0.18);
      return (
        <>
          <path
            d={`M 1 ${ry} L 1 ${h - ry} A ${w / 2 - 1} ${ry} 0 0 0 ${w - 1} ${h - ry} L ${w - 1} ${ry} Z`}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
            strokeDasharray={dash}
          />
          <ellipse
            cx={w / 2}
            cy={ry}
            rx={Math.max(2, w / 2 - 1)}
            ry={ry}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
            strokeDasharray={dash}
          />
        </>
      );
    }
    if (el.shapeType === 'actor') {
      const cx = w / 2;
      return (
        <>
          <rect
            x={1}
            y={1}
            width={w - 2}
            height={h - 2}
            rx={10}
            fill={fill}
            stroke={stroke}
            strokeWidth={strokeWidth}
          />
          <circle cx={cx} cy={14} r={6.5} fill="none" stroke={stroke} strokeWidth={1.8} />
          <path
            d={`M ${cx} 20.5 L ${cx} 33 M ${cx - 10} 25 L ${cx + 10} 25 M ${cx} 33 L ${cx - 8} 42 M ${cx} 33 L ${cx + 8} 42`}
            stroke={stroke}
            strokeWidth={1.8}
            strokeLinecap="round"
          />
        </>
      );
    }
    const pathD = buildShapeSvgPath(el.shapeType, 1, 1, w - 2, h - 2);
    return (
      <path
        d={pathD}
        fill={fill}
        stroke={stroke}
        strokeWidth={strokeWidth}
        strokeLinejoin="round"
        strokeDasharray={dash}
      />
    );
  };

  const renderInlineChart = (el: IBoardChartElement) => {
    const plotW = Math.max(80, el.width - 40);
    const plotH = Math.max(60, el.height - 58);
    const innerPlotSvg = renderBoardChartPlotSvg(el, 12, 4, plotW, plotH);

    return (
      <div className="yudao-boards-chart-card" data-chart-type={el.chartType}>
        <div className="yudao-boards-chart-title">{el.title}</div>
        <svg
          width={plotW + 24}
          height={plotH + 24}
          viewBox={`0 0 ${plotW + 24} ${plotH + 24}`}
          dangerouslySetInnerHTML={{ __html: innerPlotSvg }}
        />
      </div>
    );
  };

  const renderInlineTable = (el: IBoardTableElement) => (
    <div className="yudao-boards-table-card">
      {el.title && <div className="yudao-boards-table-title">{el.title}</div>}
      <table className="yudao-boards-inline-table">
        <thead>
          <tr style={{ backgroundColor: el.headerFill ?? '#EFF6FF' }}>
            {el.headers.map((h, idx) => (
              <th key={`${h}-${idx}`}>{h}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {el.rows.map((row, rIdx) => (
            <tr key={`r-${rIdx}`}>
              {el.headers.map((_, cIdx) => (
                <td key={`c-${cIdx}`}>{row[cIdx] ?? ''}</td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );

  const effectiveGridVisible =
    runtimeEntry?.isMounted() && runtimeSettings?.gridVisible !== undefined
      ? runtimeSettings.gridVisible
      : (currentSnap.settings?.gridVisible ?? currentSnap.gridStyle !== 'none');
  const effectiveDarkCanvas =
    runtimeEntry?.isMounted() && runtimeSettings?.darkCanvas !== undefined
      ? runtimeSettings.darkCanvas
      : Boolean(currentSnap.settings?.darkCanvas);
  const effectiveMinimapVisible =
    runtimeEntry?.isMounted() && runtimeSettings?.minimapVisible !== undefined
      ? runtimeSettings.minimapVisible
      : (currentSnap.settings?.minimapVisible ?? true);
  const effectiveRulerVisible =
    runtimeEntry?.isMounted() && runtimeSettings?.rulerVisible !== undefined
      ? runtimeSettings.rulerVisible
      : Boolean(currentSnap.settings?.rulerVisible);

  const gridBgClass = !effectiveGridVisible
    ? 'is-grid-none'
    : currentSnap.gridStyle === 'lines'
      ? 'is-grid-lines'
      : currentSnap.gridStyle === 'dots'
        ? 'is-grid-dots'
        : 'is-grid-none';

  const dockItems: Array<{
    tool: BoardActiveTool;
    label: string;
    icon: React.ReactNode;
    onClick?: () => void;
  }> = [
    { tool: 'select', label: '选择 (V)', icon: <BoardSelectIcon /> },
    { tool: 'hand', label: '抓手 (H)', icon: <BoardHandIcon /> },
    { tool: 'frame', label: '画框 (F)', icon: <BoardFrameIcon /> },
    { tool: 'container', label: '分组容器 (G)', icon: <BoardContainerIcon /> },
    { tool: 'swimlane', label: '泳道 (S)', icon: <BoardSwimlaneIcon /> },
    { tool: 'sticky', label: '便签 (N)', icon: <BoardStickyIcon /> },
    {
      tool: 'shape',
      label: '形状',
      icon: <BoardShapeIcon />,
      onClick: () => {
        selectionService.setActiveTool('shape');
        setShapeMenuOpen((v) => !v);
        setWidgetMenuOpen(false);
      },
    },
    { tool: 'connector', label: '智能连线 (L)', icon: <BoardConnectorIcon /> },
    { tool: 'ink', label: '自由画笔 (P)', icon: <BoardInkIcon /> },
    { tool: 'mindmap', label: '思维导图 (M)', icon: <BoardMindmapIcon /> },
    { tool: 'entityCard', label: '实体模型卡 (E)', icon: <BoardEntityCardIcon /> },
    {
      tool: 'chart',
      label: '内嵌图表/表格',
      icon: <BoardChartTableIcon />,
      onClick: () => {
        setWidgetMenuOpen((v) => !v);
        setShapeMenuOpen(false);
      },
    },
    { tool: 'latex', label: '数学公式 (LaTeX)', icon: <BoardLatexIcon /> },
    { tool: 'laser', label: '激光指示笔', icon: <BoardLaserIcon /> },
    { tool: 'comment', label: '评论图钉', icon: <BoardCommentIcon /> },
  ];

  return (
    <div
      ref={stageRef}
      className={`yudao-boards-stage ${gridBgClass} ${
        effectiveDarkCanvas ? 'is-dark-canvas' : ''
      } ${spacePressed || activeTool === 'hand' ? 'is-panning' : ''} ${
        presentation.laserActive || activeTool === 'laser' ? 'is-laser' : ''
      } ${isViewingMode ? 'is-viewing' : ''}`}
      data-testid="boards-infinite-canvas"
      data-interaction-mode={effectiveInteractionMode}
      style={{
        backgroundColor: effectiveDarkCanvas
          ? '#0F172A'
          : currentSnap.backgroundColor || '#F8FAFC',
        backgroundPosition: `${panX}px ${panY}px`,
        backgroundSize: `${Math.max(8, 24 * zoom)}px ${Math.max(8, 24 * zoom)}px`,
      }}
      onWheel={handleWheel}
      onPointerDown={handleStagePointerDown}
      onPointerMove={handleStagePointerMove}
      onPointerUp={handleStagePointerUp}
    >
      {effectiveRulerVisible && (
        <div
          className="yudao-boards-rulers"
          data-testid="boards-canvas-rulers"
          style={{
            position: 'absolute',
            inset: 0,
            pointerEvents: 'none',
            zIndex: 8,
          }}
        >
          <div
            className="yudao-boards-ruler-top"
            style={{
              height: 20,
              borderBottom: '1px solid rgba(148, 163, 184, 0.45)',
              background: effectiveDarkCanvas ? 'rgba(15,23,42,0.88)' : 'rgba(248,250,252,0.9)',
              fontSize: 10,
              color: '#64748B',
              paddingLeft: 24,
              lineHeight: '20px',
            }}
          >
            {Math.round(viewWorldX)}px .. {Math.round(viewWorldX + viewWorldW)}px
          </div>
        </div>
      )}
      {/* Top Collaboration, Frame Presentation Tour, Workshop Timer & Multi-Format Export Bar */}
      <div
        className="yudao-boards-top-bar"
        data-testid="boards-top-bar"
        onPointerDown={(e) => e.stopPropagation()}
      >
        <div className="yudao-boards-tour-group">
          <button
            type="button"
            className={`yudao-boards-top-btn ${presentation.active ? 'is-active' : ''}`}
            data-testid="boards-tour-toggle"
            onClick={() =>
              commandService.syncExecuteCommand(StartBoardPresentationOperation.id, {
                active: !presentation.active,
                frameIndex: 0,
              })
            }
          >
            <BoardPlayTourIcon />
            <span>
              {presentation.active
                ? `画框放映 (${presentation.frameIndex + 1}/${Math.max(1, framesOrdered.length)})`
                : '画框演示放映'}
            </span>
          </button>

          {presentation.active && framesOrdered.length > 0 && (
            <>
              <button
                type="button"
                className="yudao-boards-top-btn"
                onClick={() => stepPresentationFrame(-1)}
              >
                上一帧
              </button>
              <button
                type="button"
                className="yudao-boards-top-btn"
                onClick={() => stepPresentationFrame(1)}
              >
                下一帧
              </button>
            </>
          )}

          <button
            type="button"
            className={`yudao-boards-top-btn ${
              presentation.laserActive || activeTool === 'laser' ? 'is-laser-active' : ''
            }`}
            data-testid="boards-laser-toggle"
            onClick={() => {
              const nextActive = !(presentation.laserActive || activeTool === 'laser');
              selectionService.setPresentationState({ laserActive: nextActive });
              selectionService.setActiveTool(nextActive ? 'laser' : 'select');
            }}
          >
            <BoardLaserIcon />
            <span>激光笔</span>
          </button>
        </div>

        <div className="yudao-boards-workshop-group" data-testid="boards-workshop-controls">
          {!brainstorm?.active ? (
            <button
              type="button"
              className="yudao-boards-top-btn"
              data-testid="boards-brainstorm-start"
              title="开启私密共创：揭晓前仅自己可见本人便签"
              onClick={() =>
                commandService.syncExecuteCommand(StartPrivateBrainstormCommand.id, {
                  unitId,
                  facilitatorId: currentUserId,
                })
              }
            >
              <BoardEyeOffIcon />
              <span>私密共创</span>
            </button>
          ) : !brainstorm.revealed ? (
            <>
              <button
                type="button"
                className="yudao-boards-top-btn is-active"
                data-testid="boards-brainstorm-reveal"
                title="向全员统一揭示所有私密便签"
                onClick={() =>
                  commandService.syncExecuteCommand(RevealPrivateBrainstormCommand.id, {
                    unitId,
                  })
                }
              >
                <BoardEyeRevealIcon />
                <span>统一揭示</span>
              </button>
              <button
                type="button"
                className="yudao-boards-top-btn"
                data-testid="boards-brainstorm-stop"
                onClick={() =>
                  commandService.syncExecuteCommand(StopPrivateBrainstormCommand.id, {
                    unitId,
                  })
                }
              >
                <span>结束</span>
              </button>
            </>
          ) : (
            <button
              type="button"
              className="yudao-boards-top-btn"
              data-testid="boards-brainstorm-stop"
              onClick={() =>
                commandService.syncExecuteCommand(StopPrivateBrainstormCommand.id, {
                  unitId,
                })
              }
            >
              <BoardEyeRevealIcon />
              <span>已揭示·退出</span>
            </button>
          )}

          <button
            type="button"
            className={`yudao-boards-top-btn ${votingSession?.active ? 'is-active' : ''}`}
            data-testid="boards-voting-open"
            onClick={() =>
              commandService.syncExecuteCommand(OpenBoardVotingModalOperation.id, { open: true })
            }
          >
            <BoardTrophyRankIcon />
            <span>
              {votingSession?.active ? `投票·剩${remainingSessionVotes}票` : '限额投票'}
            </span>
          </button>
        </div>

        <div className="yudao-boards-presence-group" data-testid="boards-presence-bar">
          {collaborators.map((collab) => {
            const isFollowing = spotlight.followingUserId === collab.userId;
            return (
              <button
                key={collab.userId}
                type="button"
                className={`yudao-boards-collab-pill ${isFollowing ? 'is-following' : ''}`}
                data-testid={`boards-collab-pill-${collab.userId}`}
                title={`点击跟随 ${collab.userName} 的视角 (Follow)`}
                onClick={() =>
                  selectionService.setFollowingUser(isFollowing ? null : collab.userId)
                }
              >
                <span
                  className="yudao-boards-collab-avatar"
                  style={{ backgroundColor: collab.color || '#2563EB' }}
                >
                  {(collab.userName || collab.userId).slice(0, 1).toUpperCase()}
                </span>
                <span>{collab.userName}</span>
                <BoardFollowIcon />
                <span className="yudao-boards-collab-follow-tag">
                  {isFollowing ? '跟随中' : '跟随视角'}
                </span>
              </button>
            );
          })}

          <button
            type="button"
            className={`yudao-boards-top-btn ${isHostingSpotlight ? 'is-active' : ''}`}
            data-testid="boards-spotlight-me"
            title="广播主讲视角，引导全员聚焦当前画面 (Spotlight)"
            onClick={() =>
              selectionService.setSpotlightHost(isHostingSpotlight ? null : currentUserId)
            }
          >
            <BoardSpotlightIcon />
            <span>{isHostingSpotlight ? '聚焦主讲中' : '全员聚焦我'}</span>
          </button>
        </div>

        <div className="yudao-boards-timer-group" data-testid="boards-workshop-timer">
          <BoardTimerIcon />
          <span className="yudao-boards-timer-clock">{formatCountdown(timer.remainingSec)}</span>
          <button type="button" onClick={() => setTimerPreset(3)}>
            3m
          </button>
          <button type="button" onClick={() => setTimerPreset(5)}>
            5m
          </button>
          <button type="button" onClick={() => setTimerPreset(10)}>
            10m
          </button>
          <button
            type="button"
            className="is-accent"
            onClick={() => selectionService.setTimerState({ running: !timer.running })}
          >
            {timer.running ? '暂停' : '开始'}
          </button>
          <button
            type="button"
            onClick={() =>
              selectionService.setTimerState({
                remainingSec: timer.durationSec,
                running: false,
              })
            }
          >
            重置
          </button>
        </div>

        <div className="yudao-boards-export-group" data-testid="boards-export-bar">
          <BoardDownloadIcon />
          {(['svg', 'png', 'pdf', 'pptx', 'csv'] as const).map((fmt) => (
            <button
              key={fmt}
              type="button"
              className="yudao-boards-export-chip"
              data-testid={`boards-export-${fmt}`}
              onClick={() =>
                void commandService.executeCommand(ExportBoardFileOperation.id, { format: fmt })
              }
            >
              {fmt.toUpperCase()}
            </button>
          ))}
          <button
            type="button"
            className="yudao-boards-top-btn"
            data-testid="boards-open-resources"
            onClick={() =>
              commandService.syncExecuteCommand(OpenBoardResourceModalOperation.id, { open: true })
            }
            title="静态架构模具与整板场景模板库"
          >
            <BoardResourceStencilIcon />
            <span>模具库</span>
          </button>
          <button
            type="button"
            className="yudao-boards-top-btn"
            data-testid="boards-open-print-export"
            onClick={() =>
              commandService.syncExecuteCommand(OpenBoardPrintModalOperation.id, { open: true })
            }
            title="打印与高倍率多格式导出"
          >
            <BoardPrintIcon />
            <span>打印/高清</span>
          </button>
          <button
            type="button"
            className="yudao-boards-top-btn"
            onClick={() => commandService.syncExecuteCommand(ToggleBoardInspectorOperation.id)}
            title="切换右侧属性检查器"
          >
            <BoardInspectorIcon />
          </button>
        </div>
      </div>

      {/* Floating Left Creation Dock */}
      <div
        className="yudao-boards-creation-dock"
        data-testid="boards-creation-dock"
        onPointerDown={(e) => e.stopPropagation()}
      >
        {dockItems.map((item) => {
          const isActive = activeTool === item.tool;
          return (
            <button
              key={item.tool}
              type="button"
              className={`yudao-boards-dock-btn ${isActive ? 'is-active' : ''}`}
              title={item.label}
              data-testid={`boards-dock-${item.tool}`}
              onClick={() => {
                if (item.onClick) {
                  item.onClick();
                } else {
                  selectionService.setActiveTool(item.tool);
                  setShapeMenuOpen(false);
                  setWidgetMenuOpen(false);
                }
              }}
            >
              {item.icon}
              <span className="yudao-boards-dock-label">{item.label}</span>
            </button>
          );
        })}

        <div className="yudao-boards-dock-divider" />

        <button
          type="button"
          className="yudao-boards-dock-btn"
          data-testid="boards-dock-resources"
          title="架构模具与场景模板库"
          onClick={() =>
            commandService.syncExecuteCommand(OpenBoardResourceModalOperation.id, { open: true })
          }
        >
          <BoardResourceStencilIcon />
          <span className="yudao-boards-dock-label">架构模具与场景模板</span>
        </button>

        <button
          type="button"
          className="yudao-boards-dock-btn is-mermaid"
          data-testid="boards-dock-mermaid"
          title="流程图代码互转 (Mermaid)"
          onClick={() =>
            commandService.syncExecuteCommand(OpenBoardMermaidModalOperation.id, { open: true })
          }
        >
          <BoardMermaidIcon />
          <span className="yudao-boards-dock-label">流程图代码互转 (Mermaid)</span>
        </button>

        {shapeMenuOpen && (
          <div className="yudao-boards-dock-popover" data-testid="boards-shape-popover">
            {QUICK_SHAPES.map((s) => (
              <button
                key={s.type}
                type="button"
                className={activeShapeType === s.type ? 'is-selected' : ''}
                onClick={() => {
                  selectionService.setActiveShapeType(s.type);
                  selectionService.setActiveTool('shape');
                  setShapeMenuOpen(false);
                }}
              >
                {s.label}
              </button>
            ))}
          </div>
        )}

        {widgetMenuOpen && (
          <div className="yudao-boards-dock-popover">
            <button
              type="button"
              onClick={() => {
                selectionService.setActiveTool('chart');
                setWidgetMenuOpen(false);
              }}
            >
              插入矢量图表 (Chart)
            </button>
            <button
              type="button"
              onClick={() => {
                selectionService.setActiveTool('table');
                setWidgetMenuOpen(false);
              }}
            >
              插入数据网格表 (Table)
            </button>
          </div>
        )}
      </div>

      {/* Transformed Infinite Canvas World Plane */}
      <div
        className="yudao-boards-world"
        style={{
          transform: `translate(${panX}px, ${panY}px) scale(${zoom})`,
          transformOrigin: '0 0',
        }}
      >
        {/* Vector Layer for Mindmap Branches, Smart Connectors, Ink Strokes & Laser Trail */}
        <svg ref={vectorSvgRef} className="yudao-boards-vector-overlay" overflow="visible">
          <defs>
            <marker
              id="canvas-marker-arrow"
              viewBox="0 0 10 10"
              refX="9"
              refY="5"
              markerWidth="7"
              markerHeight="7"
              orient="auto-start-reverse"
            >
              <path d="M 0 1.5 L 9 5 L 0 8.5 z" fill="context-stroke" />
            </marker>
            <marker
              id="canvas-marker-openArrow"
              viewBox="0 0 10 10"
              refX="9"
              refY="5"
              markerWidth="7"
              markerHeight="7"
              orient="auto-start-reverse"
            >
              <path
                d="M 1 1.5 L 9 5 L 1 8.5"
                fill="none"
                stroke="context-stroke"
                strokeWidth="1.6"
              />
            </marker>
            <marker
              id="canvas-marker-filledTriangle"
              viewBox="0 0 12 12"
              refX="11"
              refY="6"
              markerWidth="9"
              markerHeight="9"
              orient="auto-start-reverse"
            >
              <path d="M 1 1.5 L 11 6 L 1 10.5 z" fill="context-stroke" />
            </marker>
            <marker
              id="canvas-marker-triangle"
              viewBox="0 0 12 12"
              refX="11"
              refY="6"
              markerWidth="9"
              markerHeight="9"
              orient="auto-start-reverse"
            >
              <path
                d="M 1 1.5 L 11 6 L 1 10.5 z"
                fill="#FFFFFF"
                stroke="context-stroke"
                strokeWidth="1.5"
              />
            </marker>
            <marker
              id="canvas-marker-diamond"
              viewBox="0 0 14 10"
              refX="13"
              refY="5"
              markerWidth="10"
              markerHeight="8"
              orient="auto-start-reverse"
            >
              <path
                d="M 1 5 L 7 1 L 13 5 L 7 9 z"
                fill="#FFFFFF"
                stroke="context-stroke"
                strokeWidth="1.5"
              />
            </marker>
            <marker
              id="canvas-marker-filledDiamond"
              viewBox="0 0 14 10"
              refX="13"
              refY="5"
              markerWidth="10"
              markerHeight="8"
              orient="auto-start-reverse"
            >
              <path d="M 1 5 L 7 1 L 13 5 L 7 9 z" fill="context-stroke" />
            </marker>
            <marker
              id="canvas-marker-crowsFootOne"
              viewBox="0 0 12 12"
              refX="10"
              refY="6"
              markerWidth="9"
              markerHeight="9"
              orient="auto-start-reverse"
            >
              <path
                d="M 6 1 L 6 11 M 10 1 L 10 11"
                fill="none"
                stroke="context-stroke"
                strokeWidth="1.6"
              />
            </marker>
            <marker
              id="canvas-marker-crowsFootMany"
              viewBox="0 0 14 12"
              refX="12"
              refY="6"
              markerWidth="10"
              markerHeight="9"
              orient="auto-start-reverse"
            >
              <path
                d="M 2 6 L 12 1 M 2 6 L 12 6 M 2 6 L 12 11 M 2 1 L 2 11"
                fill="none"
                stroke="context-stroke"
                strokeWidth="1.5"
              />
            </marker>
          </defs>

          {/* Mindmap Cubic Bezier Branches */}
          {visibleMindmaps.map((mm) => {
            if (!mm.parentId) return null;
            const parent = effectiveElementsMap[mm.parentId];
            if (!parent || parent.type !== 'mindmap' || parent.collapsed) return null;
            const isLeft = mm.x + mm.width / 2 < parent.x + parent.width / 2;
            const sx = isLeft ? parent.x : parent.x + parent.width;
            const sy = parent.y + parent.height / 2;
            const ex = isLeft ? mm.x + mm.width : mm.x;
            const ey = mm.y + mm.height / 2;
            const mx = (sx + ex) / 2;
            return (
              <path
                key={`mm-branch-${mm.id}`}
                d={`M ${sx} ${sy} C ${mx} ${sy}, ${mx} ${ey}, ${ex} ${ey}`}
                fill="none"
                stroke={mm.branchColor || parent.branchColor || '#2563EB'}
                strokeWidth={2.4}
                strokeLinecap="round"
              />
            );
          })}

          {/* Smart Routed Connectors */}
          {connectors.map((conn) => {
            const routed = computeBoardConnectorPath(conn, effectiveElementsMap);
            const isSelected = selectedIds.includes(conn.id);
            const mStart = resolveCanvasMarkerUrl(conn.startMarker);
            const mEnd = resolveCanvasMarkerUrl(conn.endMarker);
            const proLabels = conn.connectorData?.labels;
            const displayLabel =
              proLabels && proLabels.length > 0
                ? extractConnectorLabelText(proLabels[0].content)
                : conn.label;

            return (
              <g
                key={conn.id}
                data-element-id={conn.id}
                data-element-type="connector"
                className="yudao-boards-connector-group"
                onPointerDown={(e) => {
                  e.stopPropagation();
                  selectionService.selectElements([conn.id]);
                }}
              >
                {/* Wide transparent hit target */}
                <path
                  d={routed.svgPath}
                  fill="none"
                  stroke="transparent"
                  strokeWidth={14}
                  style={{ pointerEvents: 'stroke', cursor: 'pointer' }}
                />
                <path
                  d={routed.svgPath}
                  fill="none"
                  stroke={isSelected ? '#2563EB' : conn.stroke}
                  strokeWidth={isSelected ? conn.strokeWidth + 1 : conn.strokeWidth}
                  strokeDasharray={conn.dashed ? '6 4' : undefined}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                  markerStart={mStart}
                  markerEnd={mEnd}
                />
                {displayLabel && (
                  <g transform={`translate(${routed.labelPosition.x}, ${routed.labelPosition.y})`}>
                    <rect
                      x={-Math.max(24, displayLabel.length * 6 + 8)}
                      y={-11}
                      width={Math.max(48, displayLabel.length * 12 + 16)}
                      height={22}
                      rx={6}
                      fill="#FFFFFF"
                      stroke={isSelected ? '#2563EB' : '#CBD5E1'}
                      strokeWidth={1}
                    />
                    <text
                      x={0}
                      y={4}
                      textAnchor="middle"
                      fontSize={11}
                      fontWeight={600}
                      fill="#334155"
                    >
                      {displayLabel}
                    </text>
                  </g>
                )}
              </g>
            );
          })}

          {/* Freehand & Vector Cubic Bezier Ink Elements */}
          {orderedElements
            .filter((el): el is IBoardInkElement => el.type === 'ink')
            .map((ink) => {
              const livePen =
                inkPenDraft?.elementId === ink.id ? inkPenDraft.model : ink.penModel;
              const hasPen = Boolean(livePen && livePen.anchors.length > 0);
              if (!hasPen && ink.points.length === 0) return null;

              const d = hasPen
                ? inkPenDraft?.elementId === ink.id
                  ? buildPenSvgPath(livePen!, { x: 0, y: 0 })
                  : ink.pathData || buildPenSvgPath(livePen!, { x: 0, y: 0 })
                : ink.points
                    .map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x} ${p.y}`)
                    .join(' ') + (ink.closed && ink.points.length >= 3 ? ' Z' : '');

              const isAnchorEditing = !isViewingMode && inkAnchorEditId === ink.id && hasPen;

              const handleInkDoubleClick = (e: React.MouseEvent<SVGPathElement>) => {
                e.stopPropagation();
                if (isViewingMode || ink.locked) return;
                const boardPt = screenToBoard(e.clientX, e.clientY);
                let basePen = livePen;
                if (!basePen || basePen.anchors.length === 0) {
                  basePen = convertBrushModelToPenModel({
                    kind: ink.tool === 'highlighter' ? 'highlighter' : 'brush',
                    points: ink.points.map((pt, idx) => ({
                      x: pt.x,
                      y: pt.y,
                      pressure: pt.pressure,
                      t: idx,
                    })),
                    color: ink.stroke,
                    width: ink.strokeWidth,
                    opacity: ink.opacity,
                    closed: ink.closed,
                  });
                }

                let nextPen = basePen;
                let nextActiveIdx = 0;
                if (inkAnchorEditId === ink.id || ink.penModel) {
                  const segHit = findClosestInkPenSegment(
                    basePen,
                    boardPt,
                    Math.max(24, ink.strokeWidth + 18)
                  );
                  if (segHit) {
                    nextPen = insertInkPenAnchorAt(basePen, segHit);
                    nextActiveIdx = segHit.segmentIndex + 1;
                  }
                }

                const bounds = getInkModelBounds(nextPen);
                const nextPath = buildPenSvgPath(nextPen, { x: 0, y: 0 });
                const nextW = Math.max(4, Math.round(bounds.width));
                const nextH = Math.max(4, Math.round(bounds.height));
                commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
                  unitId,
                  updates: [
                    {
                      id: ink.id,
                      patch: {
                        penModel: nextPen,
                        pathData: nextPath,
                        closed: nextPen.closed,
                        points: nextPen.anchors.map((a) => ({
                          x: Number(a.x.toFixed(2)),
                          y: Number(a.y.toFixed(2)),
                        })),
                        x: Math.round(bounds.left),
                        y: Math.round(bounds.top),
                        width: nextW,
                        height: nextH,
                        transform: {
                          left: bounds.left,
                          top: bounds.top,
                          width: nextW,
                          height: nextH,
                          rotation: 0,
                        },
                      },
                    },
                  ],
                });
                selectionService.selectElements([ink.id]);
                selectionService.setInkAnchorEditElementId(ink.id);
                selectionService.setInkActiveAnchorIndex(nextActiveIdx);
              };

              return (
                <g key={ink.id} data-ink-group-id={ink.id}>
                  <path
                    data-testid={`board-ink-hit-path-${ink.id}`}
                    d={d}
                    fill="none"
                    stroke="transparent"
                    strokeWidth={Math.max(14, ink.strokeWidth + 10)}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    style={{ pointerEvents: 'stroke', cursor: 'pointer' }}
                    onPointerDown={(e) => handleElementPointerDown(e, ink)}
                    onDoubleClick={handleInkDoubleClick}
                  />
                  <path
                    data-element-id={ink.id}
                    data-testid={`board-ink-path-${ink.id}`}
                    d={d}
                    fill="none"
                    stroke={ink.stroke}
                    strokeWidth={ink.strokeWidth}
                    opacity={ink.opacity}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    style={{ pointerEvents: 'stroke', cursor: 'pointer' }}
                    onPointerDown={(e) => handleElementPointerDown(e, ink)}
                    onDoubleClick={handleInkDoubleClick}
                  />

                  {isAnchorEditing && livePen && (
                    <g data-testid="board-ink-anchor-overlay" data-element-id={ink.id}>
                      {livePen.anchors.map((anchor, aIdx) => {
                        const inPt = anchor.in ?? anchor.inHandle;
                        const outPt = anchor.out ?? anchor.outHandle;
                        const showIn =
                          Boolean(inPt) && isInkPenHandleVisible(livePen, aIdx, 'in');
                        const showOut =
                          Boolean(outPt) && isInkPenHandleVisible(livePen, aIdx, 'out');
                        const isActiveAnchor = (inkActiveAnchorIndex ?? 0) === aIdx;

                        const startHandleDrag = (
                          e: React.PointerEvent,
                          kind: 'anchor' | 'in' | 'out'
                        ) => {
                          e.stopPropagation();
                          if (isViewingMode || ink.locked) return;
                          selectionService.selectElements([ink.id]);
                          selectionService.setInkAnchorEditElementId(ink.id);
                          selectionService.setInkActiveAnchorIndex(aIdx);
                          gestureRef.current = {
                            kind: 'ink-anchor',
                            elementId: ink.id,
                            origModel: Tools.deepClone(livePen),
                            handleRef: {
                              kind,
                              anchorId: anchor.id,
                              anchorIndex: aIdx,
                            },
                          };
                        };

                        return (
                          <g key={anchor.id} data-anchor-id={anchor.id}>
                            {showIn && inPt && (
                              <>
                                <line
                                  data-testid="board-ink-tangent-line"
                                  x1={anchor.x}
                                  y1={anchor.y}
                                  x2={inPt.x}
                                  y2={inPt.y}
                                  stroke="#6366F1"
                                  strokeWidth={1.25}
                                  strokeDasharray="3 2"
                                />
                                <circle
                                  data-testid="board-ink-anchor-handle"
                                  data-handle-kind="in"
                                  data-anchor-id={anchor.id}
                                  data-anchor-index={aIdx}
                                  cx={inPt.x}
                                  cy={inPt.y}
                                  r={4.5}
                                  fill="#FFFFFF"
                                  stroke="#6366F1"
                                  strokeWidth={1.75}
                                  style={{ cursor: 'grab', pointerEvents: 'all' }}
                                  onPointerDown={(e) => startHandleDrag(e, 'in')}
                                />
                              </>
                            )}

                            {showOut && outPt && (
                              <>
                                <line
                                  data-testid="board-ink-tangent-line"
                                  x1={anchor.x}
                                  y1={anchor.y}
                                  x2={outPt.x}
                                  y2={outPt.y}
                                  stroke="#6366F1"
                                  strokeWidth={1.25}
                                  strokeDasharray="3 2"
                                />
                                <circle
                                  data-testid="board-ink-anchor-handle"
                                  data-handle-kind="out"
                                  data-anchor-id={anchor.id}
                                  data-anchor-index={aIdx}
                                  cx={outPt.x}
                                  cy={outPt.y}
                                  r={4.5}
                                  fill="#FFFFFF"
                                  stroke="#6366F1"
                                  strokeWidth={1.75}
                                  style={{ cursor: 'grab', pointerEvents: 'all' }}
                                  onPointerDown={(e) => startHandleDrag(e, 'out')}
                                />
                              </>
                            )}

                            {anchor.pointType === 'corner' ? (
                              <rect
                                data-testid="board-ink-anchor-handle"
                                data-handle-kind="anchor"
                                data-anchor-id={anchor.id}
                                data-anchor-index={aIdx}
                                data-point-type={anchor.pointType}
                                x={anchor.x - 4.5}
                                y={anchor.y - 4.5}
                                width={9}
                                height={9}
                                rx={1.5}
                                fill={isActiveAnchor ? '#2563EB' : '#FFFFFF'}
                                stroke="#2563EB"
                                strokeWidth={1.8}
                                style={{ cursor: 'move', pointerEvents: 'all' }}
                                onPointerDown={(e) => startHandleDrag(e, 'anchor')}
                              />
                            ) : (
                              <circle
                                data-testid="board-ink-anchor-handle"
                                data-handle-kind="anchor"
                                data-anchor-id={anchor.id}
                                data-anchor-index={aIdx}
                                data-point-type={anchor.pointType}
                                cx={anchor.x}
                                cy={anchor.y}
                                r={5}
                                fill={isActiveAnchor ? '#2563EB' : '#FFFFFF'}
                                stroke="#2563EB"
                                strokeWidth={1.8}
                                style={{ cursor: 'move', pointerEvents: 'all' }}
                                onPointerDown={(e) => startHandleDrag(e, 'anchor')}
                              />
                            )}
                          </g>
                        );
                      })}
                    </g>
                  )}
                </g>
              );
            })}

          {/* Live Ink Drawing Preview */}
          {inkDraft && inkDraft.length >= 2 && (
            <path
              d={inkDraft.map((p, idx) => `${idx === 0 ? 'M' : 'L'} ${p.x} ${p.y}`).join(' ')}
              fill="none"
              stroke="#2563EB"
              strokeWidth={3}
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          )}

          {/* Live Smart Connector Drag Preview */}
          {connectingDraft && (
            <line
              x1={connectingDraft.startX}
              y1={connectingDraft.startY}
              x2={connectingDraft.currX}
              y2={connectingDraft.currY}
              stroke="#2563EB"
              strokeWidth={2}
              strokeDasharray="5 4"
              markerEnd="url(#canvas-marker-arrow)"
            />
          )}

          {/* Ephemeral Laser Pointer Strokes */}
          {laserStrokes.map((stroke) => {
            if (stroke.points.length === 0) return null;
            const lastPt = stroke.points[stroke.points.length - 1];
            return (
              <g key={stroke.id} data-testid={`laser-stroke-${stroke.id}`}>
                {stroke.points.length >= 2 && (
                  <polyline
                    points={stroke.points.map((p) => `${p.x},${p.y}`).join(' ')}
                    fill="none"
                    stroke={stroke.color || '#EF4444'}
                    strokeWidth={4}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    opacity={0.86}
                  />
                )}
                <circle
                  cx={lastPt.x}
                  cy={lastPt.y}
                  r={5}
                  fill={stroke.color || '#EF4444'}
                  stroke="#FFFFFF"
                  strokeWidth={1.5}
                />
              </g>
            );
          })}

          {/* Laser Pointer Trail */}
          {laserStrokes.length === 0 && laserTrail.length >= 2 && (
            <polyline
              points={laserTrail.map((p) => `${p.x},${p.y}`).join(' ')}
              fill="none"
              stroke="#EF4444"
              strokeWidth={4}
              strokeLinecap="round"
              strokeLinejoin="round"
              opacity={0.85}
            />
          )}
        </svg>

        {/* DOM Interactive Nodes Layer */}
        {orderedElements.map((el) => {
          if (el.type === 'connector' || el.type === 'ink') return null;
          if (el.type === 'mindmap' && isMindmapNodeCollapsedHidden(el, effectiveElementsMap)) {
            return null;
          }

          const isSelected = selectedIds.includes(el.id);
          const isEditing = editingId === el.id;
          const isHovered = hoveredElementId === el.id;
          const showPorts =
            el.type !== 'frame' &&
            el.type !== 'container' &&
            el.type !== 'swimlane' &&
            (isHovered || isSelected || activeTool === 'connector');

          // Hide child element if any ancestor container or its parent swimlane lane is collapsed
          if (el.parentId) {
            let currChild: IBoardElement | undefined = el;
            const seenAnc = new Set<string>();
            let collapsedHidden = false;
            while (
              currChild?.parentId &&
              isSpatialParentLink(currChild, effectiveElementsMap) &&
              !seenAnc.has(currChild.id)
            ) {
              seenAnc.add(currChild.id);
              const parentContainer: IBoardElement | undefined =
                effectiveElementsMap[currChild.parentId];
              if (!parentContainer) break;
              if (parentContainer.type === 'container') {
                if (parentContainer.containerData?.collapsed) {
                  collapsedHidden = true;
                  break;
                }
                if (currChild.laneId && parentContainer.containerData?.swimlane) {
                  const matchedLane = parentContainer.containerData.swimlane.lanes.find(
                    (l) => l.id === currChild!.laneId
                  );
                  if (matchedLane?.collapsed) {
                    collapsedHidden = true;
                    break;
                  }
                }
              }
              currChild = parentContainer;
            }
            if (collapsedHidden) {
              return null;
            }
          }

          return (
            <div
              key={el.id}
              data-element-id={el.id}
              data-element-type={el.type}
              className={`yudao-boards-element is-${el.type} ${isSelected ? 'is-selected' : ''}`}
              style={{
                left: el.x,
                top: el.y,
                width: el.width,
                height: el.height,
                transform: el.rotation ? `rotate(${el.rotation}deg)` : undefined,
              }}
              onPointerEnter={() => setHoveredElementId(el.id)}
              onPointerLeave={() =>
                setHoveredElementId((curr) => (curr === el.id ? null : curr))
              }
              onPointerDown={(e) => handleElementPointerDown(e, el)}
              onDoubleClick={(e) => {
                e.stopPropagation();
                startInlineEdit(el);
              }}
            >
              {/* 1. FRAME */}
              {el.type === 'frame' && (() => {
                const frameEl = el as IBoardFrameElement;
                return (
                  <div
                    className="yudao-boards-frame-box"
                    style={{
                      backgroundColor: frameEl.backgroundColor ?? '#FFFFFF',
                      borderColor: frameEl.borderColor ?? '#CBD5E1',
                    }}
                  >
                    <div className="yudao-boards-frame-header-pill">
                      {isEditing ? (
                        <input
                          autoFocus
                          value={editingDraft}
                          onChange={(e) => setEditingDraft(e.target.value)}
                          onBlur={commitInlineEdit}
                          onKeyDown={(e) => e.key === 'Enter' && commitInlineEdit()}
                        />
                      ) : (
                        <span>{frameEl.title}</span>
                      )}
                    </div>
                    {frameEl.breakoutGroup && (
                      <div
                        className="yudao-boards-frame-breakout-badge"
                        data-testid={`frame-breakout-${frameEl.id}`}
                      >
                        <BoardBreakoutUsersIcon />
                        <span>{frameEl.breakoutGroup.groupName}</span>
                        {frameEl.breakoutGroup.assigneeNames.length > 0 && (
                          <span className="yudao-boards-breakout-members">
                            ({frameEl.breakoutGroup.assigneeNames.join(', ')})
                          </span>
                        )}
                      </div>
                    )}
                  </div>
                );
              })()}

              {/* 2. SWIMLANE & PRO CONTAINER */}
              {el.type === 'container' && (() => {
                const containerEl = el as IBoardContainerElement;
                const cd = containerEl.containerData;
                const fill = cd?.shapeData?.fill?.color ?? containerEl.backgroundColor ?? '#FFFFFF';
                const stroke = cd?.shapeData?.stroke?.color ?? containerEl.borderColor ?? '#CBD5E1';
                const strokeW = cd?.shapeData?.stroke?.width ?? 1;
                const headerFill =
                  cd?.headerFillColor ?? cd?.style?.headerFillColor;
                const title = cd?.title ?? containerEl.title ?? '';
                const isContainerCollapsed = Boolean(cd?.collapsed);

                if (cd?.kind === 'swimlane' && cd.swimlane) {
                  const sw = cd.swimlane;
                  const headerH = sw.headerSize ?? cd.headerSize ?? 40;
                  const collapsedSize = sw.collapsedLaneSize ?? 36;
                  const sortedLanes = [...sw.lanes].sort((a, b) => a.order - b.order);
                  const totalSpan = Math.max(
                    1,
                    sortedLanes.reduce((s, l) => s + (l.collapsed ? collapsedSize : l.size), 0)
                  );

                  const toggleLaneCollapse = (laneId: string, nextCollapsed: boolean) => {
                    if (isViewingMode) return;
                    const nextContainerData = {
                      ...cd,
                      swimlane: {
                        ...sw,
                        lanes: sw.lanes.map((l) =>
                          l.id === laneId ? { ...l, collapsed: nextCollapsed } : { ...l }
                        ),
                      },
                    };
                    commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
                      unitId,
                      updates: [
                        { id: containerEl.id, patch: { containerData: nextContainerData } },
                      ],
                    });
                  };

                  return (
                    <div
                      className="yudao-boards-swimlane-box"
                      data-container-kind="swimlane"
                      data-container-collapsed={isContainerCollapsed ? 'true' : 'false'}
                      style={{
                        backgroundColor: fill,
                        borderColor: stroke,
                        borderWidth: strokeW,
                      }}
                    >
                      <div
                        className="yudao-boards-swimlane-header"
                        style={{
                          height: headerH,
                          minHeight: headerH,
                          ...(headerFill ? { backgroundColor: headerFill } : {}),
                        }}
                      >
                        {isEditing ? (
                          <input
                            autoFocus
                            value={editingDraft}
                            onChange={(e) => setEditingDraft(e.target.value)}
                            onBlur={commitInlineEdit}
                            onKeyDown={(e) => e.key === 'Enter' && commitInlineEdit()}
                          />
                        ) : (
                          <span>{title}</span>
                        )}
                      </div>
                      {!isContainerCollapsed && (
                        <div
                          className={`yudao-boards-swimlane-lanes is-${sw.orientation}`}
                          style={{
                            display: 'flex',
                            flexDirection: sw.orientation === 'vertical' ? 'row' : 'column',
                            height: Math.max(24, containerEl.height - headerH),
                          }}
                        >
                          {sortedLanes.map((lane, lIdx) => {
                            const spanRatio =
                              (lane.collapsed ? collapsedSize : lane.size) / totalSpan;
                            return (
                              <div
                                key={lane.id}
                                data-lane-id={lane.id}
                                data-lane-collapsed={lane.collapsed ? 'true' : 'false'}
                                className="yudao-boards-swimlane-lane"
                                style={{
                                  position: 'relative',
                                  flex: `${spanRatio} 1 0%`,
                                  backgroundColor: lane.color ?? 'transparent',
                                  borderLeft:
                                    sw.orientation === 'vertical' && lIdx > 0
                                      ? `1px solid ${stroke}`
                                      : undefined,
                                  borderTop:
                                    sw.orientation === 'horizontal' && lIdx > 0
                                      ? `1px solid ${stroke}`
                                      : undefined,
                                }}
                              >
                                {lIdx > 0 && !isViewingMode && !containerEl.locked && (
                                  <div
                                    data-testid={`swimlane-divider-${containerEl.id}-${lIdx}`}
                                    className={`yudao-boards-swimlane-divider is-${sw.orientation}`}
                                    title="拖拽调整相邻泳道尺寸"
                                    style={
                                      sw.orientation === 'vertical'
                                        ? {
                                            position: 'absolute',
                                            top: 0,
                                            bottom: 0,
                                            left: -4,
                                            width: 8,
                                            cursor: 'col-resize',
                                            zIndex: 6,
                                          }
                                        : {
                                            position: 'absolute',
                                            left: 0,
                                            right: 0,
                                            top: -4,
                                            height: 8,
                                            cursor: 'row-resize',
                                            zIndex: 6,
                                          }
                                    }
                                    onPointerDown={(e) =>
                                      handleLaneDividerPointerDown(e, containerEl, lIdx)
                                    }
                                  />
                                )}
                                <div
                                  className="yudao-boards-swimlane-lane-title"
                                  style={{
                                    display: 'flex',
                                    alignItems: 'center',
                                    justifyContent: 'space-between',
                                    gap: 4,
                                  }}
                                >
                                  <span>{lane.title}</span>
                                  <button
                                    type="button"
                                    data-testid={`swimlane-collapse-${containerEl.id}-${lane.id}`}
                                    style={{
                                      border: 'none',
                                      background: 'transparent',
                                      cursor: 'pointer',
                                      fontSize: 11,
                                      color: '#475569',
                                      padding: '0 4px',
                                    }}
                                    onPointerDown={(e) => e.stopPropagation()}
                                    onClick={(e) => {
                                      e.stopPropagation();
                                      toggleLaneCollapse(lane.id, !lane.collapsed);
                                    }}
                                    title={lane.collapsed ? 'Expand lane' : 'Collapse lane'}
                                  >
                                    {lane.collapsed ? '+' : '-'}
                                  </button>
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      )}
                    </div>
                  );
                }

                return (
                  <div
                    className="yudao-boards-frame-box"
                    data-container-kind={cd?.kind ?? 'generic'}
                    data-container-collapsed={isContainerCollapsed ? 'true' : 'false'}
                    style={{
                      backgroundColor: fill,
                      borderColor: stroke,
                      borderWidth: strokeW,
                    }}
                  >
                    {cd?.titleVisible !== false && (
                      <div
                        className="yudao-boards-frame-header-pill"
                        style={headerFill ? { backgroundColor: headerFill } : undefined}
                      >
                        {isEditing ? (
                          <input
                            autoFocus
                            value={editingDraft}
                            onChange={(e) => setEditingDraft(e.target.value)}
                            onBlur={commitInlineEdit}
                            onKeyDown={(e) => e.key === 'Enter' && commitInlineEdit()}
                          />
                        ) : (
                          <span>{title}</span>
                        )}
                      </div>
                    )}
                  </div>
                );
              })()}

              {el.type === 'swimlane' && (
                <div
                  className="yudao-boards-swimlane-box"
                  style={{ borderColor: el.borderColor ?? '#94A3B8' }}
                >
                  <div className="yudao-boards-swimlane-header">{el.title}</div>
                  <div
                    className={`yudao-boards-swimlane-lanes is-${
                      (el as IBoardSwimlaneElement).orientation
                    }`}
                  >
                    {el.lanes.map((lane) => (
                      <div
                        key={lane.id}
                        className="yudao-boards-swimlane-lane"
                        style={{ backgroundColor: lane.color ?? '#F8FAFC' }}
                      >
                        <div className="yudao-boards-swimlane-lane-title">{lane.title}</div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* 3. STICKY NOTE */}
              {el.type === 'sticky' && (() => {
                const sticky = el as IBoardStickyElement;
                const pal = resolveStickyPalette(sticky.color);
                const isMasked = isStickyMaskedForViewer(sticky, brainstorm, currentUserId);
                if (isMasked) {
                  return (
                    <div
                      className="yudao-boards-sticky-card is-masked"
                      data-testid={`sticky-masked-${sticky.id}`}
                      style={{
                        backgroundColor: pal.fill,
                        borderColor: pal.border,
                        color: pal.text,
                      }}
                    >
                      <div className="yudao-boards-sticky-privacy-mask">
                        <div className="yudao-boards-sticky-blur-bars" aria-hidden="true">
                          <span />
                          <span />
                          <span />
                        </div>
                        <div className="yudao-boards-sticky-mask-badge">
                          <BoardEyeOffIcon />
                          <span>思考输入中 · 待揭示</span>
                        </div>
                      </div>
                    </div>
                  );
                }

                const authorLabel = brainstorm?.hideAuthorNames ? '匿名共创' : (sticky.author ?? '');
                return (
                  <div
                    className="yudao-boards-sticky-card"
                    style={{
                      backgroundColor: pal.fill,
                      borderColor: pal.border,
                      color: pal.text,
                    }}
                  >
                    {isEditing ? (
                      <textarea
                        autoFocus
                        className="yudao-boards-inline-editor"
                        value={editingDraft}
                        onChange={(e) => setEditingDraft(e.target.value)}
                        onBlur={commitInlineEdit}
                      />
                    ) : containsInlineLatexMath(sticky.text) ? (
                      <div
                        className="yudao-boards-sticky-text yudao-boards-inline-math-host"
                        dangerouslySetInnerHTML={{
                          __html: renderTextWithInlineLatexSvg(sticky.text, {
                            fontSize: 13,
                            color: pal.text,
                            anchor: 'start',
                          }),
                        }}
                      />
                    ) : (
                      <div className="yudao-boards-sticky-text">{sticky.text}</div>
                    )}
                    <div className="yudao-boards-sticky-footer">
                      <span className="yudao-boards-sticky-author">{authorLabel}</span>
                      <button
                        type="button"
                        className="yudao-boards-vote-btn"
                        data-testid={`sticky-vote-${sticky.id}`}
                        style={{ backgroundColor: pal.badgeFill, borderColor: pal.border }}
                        onPointerDown={(e) => e.stopPropagation()}
                        onClick={(e) => {
                          e.stopPropagation();
                          if (votingSession?.active) {
                            commandService.syncExecuteCommand(CastBoardSessionVoteCommand.id, {
                              unitId,
                              elementId: sticky.id,
                              voterId: currentUserId,
                            });
                          } else {
                            commandService.syncExecuteCommand(VoteBoardStickyCommand.id, {
                              unitId,
                              elementId: sticky.id,
                            });
                          }
                        }}
                      >
                        <BoardVoteThumbIcon />
                        <span>+{sticky.votes.length}</span>
                      </button>
                    </div>
                  </div>
                );
              })()}

              {/* 4. SHAPE */}
              {el.type === 'shape' && (
                <div className="yudao-boards-shape-card">
                  <svg
                    width={el.width}
                    height={el.height}
                    viewBox={`0 0 ${el.width} ${el.height}`}
                    className="yudao-boards-shape-svg"
                  >
                    {renderShapeNode(el)}
                  </svg>
                  {isEditing ? (
                    <textarea
                      autoFocus
                      className="yudao-boards-inline-editor is-centered"
                      value={editingDraft}
                      onChange={(e) => setEditingDraft(e.target.value)}
                      onBlur={commitInlineEdit}
                    />
                  ) : containsInlineLatexMath(el.text) ? (
                    <div
                      className={`yudao-boards-shape-label yudao-boards-inline-math-host ${
                        el.shapeType === 'actor' ? 'is-actor-label' : ''
                      }`}
                      dangerouslySetInnerHTML={{
                        __html: renderTextWithInlineLatexSvg(el.text, {
                          fontSize: el.fontSize ?? 13,
                          color: el.textColor,
                          fontWeight: 600,
                          anchor: 'middle',
                        }),
                      }}
                    />
                  ) : (
                    <div
                      className={`yudao-boards-shape-label ${
                        el.shapeType === 'actor' ? 'is-actor-label' : ''
                      }`}
                      style={{ color: el.textColor, fontSize: el.fontSize ?? 13 }}
                    >
                      {el.text}
                    </div>
                  )}
                </div>
              )}

              {/* 5. TEXT */}
              {el.type === 'text' && (
                <div
                  className="yudao-boards-text-block"
                  style={{
                    fontSize: el.fontSize,
                    fontWeight: el.fontWeight,
                    color: el.color,
                    textAlign: el.align,
                  }}
                >
                  {isEditing ? (
                    <textarea
                      autoFocus
                      className="yudao-boards-inline-editor"
                      value={editingDraft}
                      onChange={(e) => setEditingDraft(e.target.value)}
                      onBlur={commitInlineEdit}
                    />
                  ) : containsInlineLatexMath(el.text) ? (
                    <div
                      className="yudao-boards-inline-math-host"
                      dangerouslySetInnerHTML={{
                        __html: renderTextWithInlineLatexSvg(el.text, {
                          fontSize: el.fontSize,
                          color: el.color,
                          fontWeight: el.fontWeight,
                          anchor:
                            el.align === 'center'
                              ? 'middle'
                              : el.align === 'right'
                                ? 'end'
                                : 'start',
                        }),
                      }}
                    />
                  ) : (
                    el.text
                  )}
                </div>
              )}

              {/* 6. MINDMAP NODE */}
              {el.type === 'mindmap' && (() => {
                const mm = el as IBoardMindmapElement;
                const isRoot = !mm.parentId;
                const hasChildren = Object.values(currentSnap.elements).some(
                  (c) => c.type === 'mindmap' && c.parentId === mm.id
                );
                return (
                  <div
                    className={`yudao-boards-mindmap-pill ${isRoot ? 'is-root' : ''}`}
                    style={{
                      backgroundColor: mm.fill ?? (isRoot ? '#2563EB' : '#FFFFFF'),
                      borderColor: mm.branchColor ?? '#2563EB',
                      color: mm.textColor ?? (isRoot ? '#FFFFFF' : '#0F172A'),
                    }}
                  >
                    {isEditing ? (
                      <textarea
                        autoFocus
                        className="yudao-boards-inline-editor is-centered"
                        value={editingDraft}
                        onChange={(e) => setEditingDraft(e.target.value)}
                        onBlur={commitInlineEdit}
                      />
                    ) : (
                      <span className="yudao-boards-mindmap-text">{mm.text}</span>
                    )}

                    {hasChildren && (
                      <button
                        type="button"
                        className="yudao-boards-mm-collapse-btn"
                        title={mm.collapsed ? '展开子分支' : '折叠子分支'}
                        onPointerDown={(e) => e.stopPropagation()}
                        onClick={(e) => {
                          e.stopPropagation();
                          commandService.syncExecuteCommand(UpdateBoardElementsCommand.id, {
                            unitId,
                            updates: [{ id: mm.id, patch: { collapsed: !mm.collapsed } }],
                          });
                        }}
                      >
                        {mm.collapsed ? '+' : '-'}
                      </button>
                    )}

                    {isSelected && (
                      <div
                        className="yudao-boards-mm-quick-actions"
                        onPointerDown={(e) => e.stopPropagation()}
                      >
                        <button
                          type="button"
                          onClick={() =>
                            commandService.syncExecuteCommand(AddMindmapChildCommand.id, {
                              unitId,
                              parentId: mm.id,
                            })
                          }
                        >
                          + 子节点
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            commandService.syncExecuteCommand(AddMindmapSiblingCommand.id, {
                              unitId,
                              nodeId: mm.id,
                            })
                          }
                        >
                          + 同级
                        </button>
                      </div>
                    )}
                  </div>
                );
              })()}

              {/* 7. ENTITY CARD (ERD / UML / KANBAN) */}
              {el.type === 'entityCard' && (() => {
                const card = el as IBoardEntityCardElement;
                return (
                  <div className="yudao-boards-entity-card">
                    <div
                      className="yudao-boards-entity-header"
                      style={{
                        backgroundColor:
                          card.headerColor ?? (card.cardKind === 'uml' ? '#7C3AED' : '#1D4ED8'),
                      }}
                    >
                      {card.stereotype && (
                        <div className="yudao-boards-entity-stereo">&lt;&lt;{card.stereotype}&gt;&gt;</div>
                      )}
                      <div className="yudao-boards-entity-title">{card.title}</div>
                    </div>
                    <div className="yudao-boards-entity-body">
                      {card.fields.map((f, idx) => (
                        <div key={`${f.name}-${idx}`} className="yudao-boards-entity-row">
                          <span className="yudao-boards-entity-col-name">
                            {f.pk && <b className="is-pk">PK</b>}
                            {f.fk && <b className="is-fk">FK</b>}
                            {f.visibility && <code>{f.visibility}</code>}
                            {f.name}
                          </span>
                          <span className="yudao-boards-entity-col-type">{f.type}</span>
                        </div>
                      ))}
                      {card.methods && card.methods.length > 0 && (
                        <div className="yudao-boards-entity-methods">
                          {card.methods.map((m, mIdx) => (
                            <div key={`${m}-${mIdx}`} className="yudao-boards-entity-method">
                              {m}
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                );
              })()}

              {/* 8. INLINE TABLE, 9. INLINE CHART, 10. IMAGE & 11. LATEX FORMULA */}
              {el.type === 'table' && renderInlineTable(el)}
              {el.type === 'chart' && renderInlineChart(el)}
              {el.type === 'image' && (
                <img
                  src={resolveBoardResourceDataUri(el.src)}
                  alt={el.caption ?? 'board-image'}
                  className="yudao-boards-image-el"
                  style={{ objectFit: el.fit ?? 'contain' }}
                  draggable={false}
                />
              )}
              {el.type === 'latex' && (() => {
                const latexEl = el as IBoardLatexElement;
                const formulaSvg = renderBoardLatexSvg(latexEl.latex, {
                  displayMode: latexEl.displayMode ?? true,
                  fontSize: latexEl.fontSize ?? 18,
                  color: latexEl.color ?? '#0F172A',
                });
                return (
                  <div
                    className="yudao-boards-latex-card"
                    data-testid={`latex-card-${latexEl.id}`}
                    style={{
                      backgroundColor: latexEl.backgroundColor ?? '#FFFFFF',
                      borderColor: latexEl.borderColor ?? '#CBD5E1',
                    }}
                  >
                    {isEditing ? (
                      <textarea
                        autoFocus
                        className="yudao-boards-inline-editor"
                        value={editingDraft}
                        onChange={(e) => setEditingDraft(e.target.value)}
                        onBlur={commitInlineEdit}
                      />
                    ) : (
                      <div
                        className="yudao-boards-latex-svg-wrap"
                        dangerouslySetInnerHTML={{ __html: formulaSvg }}
                      />
                    )}
                  </div>
                );
              })()}

              {/* Smart Connector Port Anchor Dots */}
              {showPorts &&
                PORT_SIDES.map((pSide) => (
                  <span
                    key={pSide}
                    className={`yudao-boards-port-dot is-${pSide}`}
                    title={`拖拽从 ${pSide} 端口创建智能连线`}
                    onPointerDown={(e) => handlePortPointerDown(e, el, pSide)}
                  />
                ))}

              {/* 8-Way Resize Handles */}
              {isSelected &&
                !el.locked &&
                !isViewingMode &&
                RESIZE_HANDLES.map((dir) => (
                  <span
                    key={dir}
                    className={`yudao-boards-resize-handle is-${dir}`}
                    onPointerDown={(e) => handleResizePointerDown(e, el, dir)}
                  />
                ))}
            </div>
          );
        })}

        {/* Collaboration Comment Pins */}
        {currentSnap.comments.map((pin, idx) => (
          <div
            key={pin.id}
            className="yudao-boards-comment-pin"
            style={{ left: pin.x, top: pin.y }}
            title={`${pin.author}: ${pin.text}`}
          >
            <span className="yudao-boards-pin-badge">{idx + 1}</span>
            <div className="yudao-boards-pin-popover">
              <strong>{pin.author}</strong>
              <p>{pin.text}</p>
            </div>
          </div>
        ))}

        {/* Remote Collaborator Live Cursors */}
        {collaborators.map((collab) => {
          if (!collab.cursor || collab.userId === currentUserId) return null;
          return (
            <div
              key={`cursor-${collab.userId}`}
              className="yudao-boards-remote-cursor"
              style={{ left: collab.cursor.x, top: collab.cursor.y }}
            >
              <svg width="14" height="14" viewBox="0 0 14 14" fill="none">
                <path
                  d="M1.5 1.5L12.5 6.2L7.4 7.6L5.8 12.6L1.5 1.5Z"
                  fill={collab.color || '#2563EB'}
                  stroke="#FFFFFF"
                  strokeWidth="1.2"
                />
              </svg>
              <span
                className="yudao-boards-remote-cursor-tag"
                style={{ backgroundColor: collab.color || '#2563EB' }}
              >
                {collab.userName}
              </span>
            </div>
          );
        })}

        {/* Marquee Multi-Select Box */}
        {marqueeBox && (
          <div
            className="yudao-boards-marquee"
            style={{
              left: Math.min(marqueeBox.x1, marqueeBox.x2),
              top: Math.min(marqueeBox.y1, marqueeBox.y2),
              width: Math.abs(marqueeBox.x2 - marqueeBox.x1),
              height: Math.abs(marqueeBox.y2 - marqueeBox.y1),
            }}
          />
        )}
      </div>

      {/* Bottom-Right Minimap (鹰眼小地图) */}
      {effectiveMinimapVisible && (
        <div
          className="yudao-boards-minimap"
          data-testid="boards-minimap"
          onPointerDown={(e) => e.stopPropagation()}
        >
          <div className="yudao-boards-minimap-header">
            <span>鹰眼小地图</span>
            <button
              type="button"
              title="适应屏幕"
              onClick={() => commandService.syncExecuteCommand(FitBoardToScreenOperation.id)}
            >
              <BoardFitScreenIcon />
            </button>
          </div>
          <svg
            width={minimapW}
            height={minimapH}
            viewBox={`0 0 ${minimapW} ${minimapH}`}
            onClick={handleMinimapClick}
          >
            <rect width={minimapW} height={minimapH} rx={6} fill="#F1F5F9" />
            {orderedElements.map((el) => {
              if (el.type === 'connector' || el.type === 'ink') return null;
              const rx = (el.x - worldBounds.x) * mmScale;
              const ry = (el.y - worldBounds.y) * mmScale;
              const rw = Math.max(3, el.width * mmScale);
              const rh = Math.max(2, el.height * mmScale);
              const fill =
                el.type === 'frame'
                  ? '#E2E8F0'
                  : el.type === 'sticky'
                    ? '#FCD34D'
                    : el.type === 'entityCard'
                      ? '#C4B5FD'
                      : el.type === 'mindmap'
                        ? '#6EE7B7'
                        : '#93C5FD';
              return (
                <rect
                  key={`mm-${el.id}`}
                  x={rx}
                  y={ry}
                  width={rw}
                  height={rh}
                  rx={1.5}
                  fill={fill}
                  stroke="#64748B"
                  strokeWidth={0.4}
                />
              );
            })}
            <rect
              x={(viewWorldX - worldBounds.x) * mmScale}
              y={(viewWorldY - worldBounds.y) * mmScale}
              width={Math.max(12, viewWorldW * mmScale)}
              height={Math.max(10, viewWorldH * mmScale)}
              fill="rgba(37, 99, 235, 0.12)"
              stroke="#2563EB"
              strokeWidth={1.4}
              rx={2}
            />
          </svg>
        </div>
      )}
    </div>
  );
};
