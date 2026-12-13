import {
  CommandType,
  generateRandomId,
  type IAccessor,
  type ICommand,
  ICommandService,
  IUndoRedoService,
  IUniverInstanceService,
  Tools,
  UniverInstanceType,
} from '@univerjs/core';
import { getMindmapDescendantIds, layoutBoardMindmap } from '../../engine/mindmap-layout';
import { importDeckOrPdfToBoardFrames } from '../../exporter/board-doc-tiler';
import {
  type FlowchartDirection,
  parseMermaidToBoardElements,
} from '../../mermaid/mermaid-codec';
import type { BoardUnitModel, IBoardUnitPropsPatch } from '../../models/board-unit-model';
import {
  BOARD_SCENE_TEMPLATES,
  type BoardSceneTemplateId,
  createBoardFromTemplate,
  getBoardResourceItem,
  instantiateBoardElementFromResource,
} from '../../presets/board-resources-and-templates';
import { syncBoardSnapshotHierarchy } from '../../presets/board-element-factories';
import { IBoardSelectionService } from '../../services/board-selection.service';
import {
  type BoardElementType,
  canUserEditBoardElement,
  createDefaultBoardElement,
  type IBoardBreakoutGroup,
  type IBoardCommentPin,
  type IBoardElement,
  type IBoardFrameElement,
  type IBoardMindmapElement,
  type IBoardPermissionConfig,
  type IBoardUnitData,
  type IBoardViewport,
  MINDMAP_BRANCH_PALETTE,
} from '../../types/board-data';
import {
  ApplyBoardSnapshotMutation,
  SetBoardViewportMutation,
} from '../mutations/board.mutation';

function resolveBoardUnit(accessor: IAccessor, explicitUnitId?: string): BoardUnitModel | null {
  const instanceService = accessor.get(IUniverInstanceService);
  const resolved = explicitUnitId
    ? instanceService.getUnit<BoardUnitModel>(explicitUnitId, UniverInstanceType.UNIVER_BOARD)
    : instanceService.getCurrentUnitOfType<BoardUnitModel>(UniverInstanceType.UNIVER_BOARD);
  return resolved ?? null;
}

function resolveActorUserId(accessor: IAccessor): string {
  return accessor.has(IBoardSelectionService)
    ? accessor.get(IBoardSelectionService).getCurrentUserId()
    : 'user-local';
}

function commitUndoableSnapshot(
  accessor: IAccessor,
  unit: BoardUnitModel,
  beforeSnapshot: IBoardUnitData,
  afterSnapshot: IBoardUnitData,
  bypassPermissionCheck = false
): boolean {
  const commandService = accessor.get(ICommandService);
  const undoRedoService = accessor.get(IUndoRedoService);
  const unitId = unit.getUnitId();

  const ok = commandService.syncExecuteCommand(ApplyBoardSnapshotMutation.id, {
    unitId,
    snapshot: afterSnapshot,
    ...(bypassPermissionCheck ? { bypassPermissionCheck: true } : {}),
  });

  if (ok) {
    undoRedoService.pushUndoRedo({
      unitID: unitId,
      undoMutations: [
        {
          id: ApplyBoardSnapshotMutation.id,
          params: {
            unitId,
            snapshot: beforeSnapshot,
            ...(bypassPermissionCheck ? { bypassPermissionCheck: true } : {}),
          },
        },
      ],
      redoMutations: [
        {
          id: ApplyBoardSnapshotMutation.id,
          params: {
            unitId,
            snapshot: afterSnapshot,
            ...(bypassPermissionCheck ? { bypassPermissionCheck: true } : {}),
          },
        },
      ],
    });
  }
  return Boolean(ok);
}

// ============================================================================
// 1. AddBoardElementsCommand
// ============================================================================

export interface IAddBoardElementsCommandParams {
  unitId?: string;
  elements?: Array<Partial<IBoardElement> & { type: BoardElementType }>;
  element?: Partial<IBoardElement> & { type: BoardElementType };
  selectAdded?: boolean;
  placement?: 'front' | 'back' | 'forward' | 'backward';
}

export const AddBoardElementsCommand: ICommand<IAddBoardElementsCommandParams> = {
  id: 'boards.command.add-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const rawList = params?.elements ?? (params?.element ? [params.element] : []);
    if (rawList.length === 0) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    if (beforeSnapshot.permissions?.readOnly) {
      return false;
    }

    const createdIds: string[] = [];

    for (const raw of rawList) {
      const full = createDefaultBoardElement(raw.type, raw as Partial<IBoardElement> & Record<string, unknown>);
      // Preserve additional Pro fields passed on raw element objects (e.g. shapeData, connectorData, containerData, tableData, chartData)
      if ('shapeData' in raw && raw.shapeData !== undefined) {
        (full as unknown as Record<string, unknown>).shapeData = Tools.deepClone(raw.shapeData);
      }
      if ('connectorData' in raw && raw.connectorData !== undefined) {
        (full as unknown as Record<string, unknown>).connectorData = Tools.deepClone(raw.connectorData);
      }
      if ('containerData' in raw && raw.containerData !== undefined) {
        (full as unknown as Record<string, unknown>).containerData = Tools.deepClone(raw.containerData);
      }
      if ('tableData' in raw && raw.tableData !== undefined) {
        (full as unknown as Record<string, unknown>).tableData = Tools.deepClone(raw.tableData);
      }
      if ('chartData' in raw && raw.chartData !== undefined) {
        (full as unknown as Record<string, unknown>).chartData = Tools.deepClone(raw.chartData);
      }
      if ('textStyle' in raw && raw.textStyle !== undefined) {
        (full as unknown as Record<string, unknown>).textStyle = Tools.deepClone(raw.textStyle);
      }
      if ('textData' in raw && raw.textData !== undefined) {
        (full as unknown as Record<string, unknown>).textData = Tools.deepClone(raw.textData);
      }
      if ('strokePoints' in raw && raw.strokePoints !== undefined) {
        (full as unknown as Record<string, unknown>).strokePoints = Tools.deepClone(raw.strokePoints);
      }
      if ('tool' in raw && raw.tool !== undefined) {
        (full as unknown as Record<string, unknown>).tool = raw.tool;
      }

      afterSnapshot.elements[full.id] = full;
      afterSnapshot.elementOrder = afterSnapshot.elementOrder.filter((id) => id !== full.id);
      if (full.type === 'frame' || params?.placement === 'back') {
        const firstNonFrame = afterSnapshot.elementOrder.findIndex(
          (id) => afterSnapshot.elements[id]?.type !== 'frame'
        );
        if (firstNonFrame === -1 || params?.placement === 'back') {
          afterSnapshot.elementOrder.unshift(full.id);
        } else {
          afterSnapshot.elementOrder.splice(firstNonFrame, 0, full.id);
        }
        if (full.type === 'frame' && !afterSnapshot.frameOrder.includes(full.id)) {
          afterSnapshot.frameOrder.push(full.id);
        }
      } else {
        afterSnapshot.elementOrder.push(full.id);
      }
      createdIds.push(full.id);
    }

    syncBoardSnapshotHierarchy(afterSnapshot);

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    if (ok && params?.selectAdded !== false && accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).selectElements(createdIds);
    }
    return ok;
  },
};

// ============================================================================
// 2. UpdateBoardElementsCommand
// ============================================================================

export interface IUpdateBoardElementsCommandParams {
  unitId?: string;
  updates: Array<{
    id: string;
    patch?: Partial<IBoardElement> & Record<string, unknown>;
    element?: IBoardElement;
  }>;
}

export const UpdateBoardElementsCommand: ICommand<IUpdateBoardElementsCommandParams> = {
  id: 'boards.command.update-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.updates?.length) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const actorId = resolveActorUserId(accessor);
    const preferWorldIds = new Set<string>();
    let changed = false;

    for (const item of params.updates) {
      const existing = afterSnapshot.elements[item.id];
      if (!existing) continue;
      if (!canUserEditBoardElement(beforeSnapshot, existing, actorId)) {
        continue;
      }
      if (item.element) {
        const nextEl = Tools.deepClone(item.element);
        if (
          nextEl.transform?.left === existing.transform?.left &&
          nextEl.transform?.top === existing.transform?.top &&
          (nextEl.x !== existing.x || nextEl.y !== existing.y)
        ) {
          preferWorldIds.add(item.id);
        }
        afterSnapshot.elements[item.id] = nextEl;
        changed = true;
      } else if (item.patch) {
        const clonedPatch = Tools.deepClone(item.patch);
        if (
          clonedPatch.transform === undefined &&
          (clonedPatch.x !== undefined ||
            clonedPatch.y !== undefined ||
            clonedPatch.width !== undefined ||
            clonedPatch.height !== undefined ||
            clonedPatch.rotation !== undefined)
        ) {
          preferWorldIds.add(item.id);
        }
        const merged = {
          ...existing,
          ...clonedPatch,
          id: existing.id,
          type: existing.type,
        } as IBoardElement;
        if ('parentId' in clonedPatch && (clonedPatch.parentId === undefined || clonedPatch.parentId === null)) {
          delete merged.parentId;
        }
        if ('laneId' in clonedPatch && (clonedPatch.laneId === undefined || clonedPatch.laneId === null)) {
          delete merged.laneId;
        }
        afterSnapshot.elements[item.id] = merged;
        changed = true;
      }
    }

    if (!changed) return false;
    syncBoardSnapshotHierarchy(afterSnapshot, { preferWorldIds });
    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 3. DeleteBoardElementsCommand
// ============================================================================

export interface IDeleteBoardElementsCommandParams {
  unitId?: string;
  elementIds?: string[];
}

export const DeleteBoardElementsCommand: ICommand<IDeleteBoardElementsCommandParams> = {
  id: 'boards.command.delete-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const targetIds =
      params?.elementIds && params.elementIds.length > 0
        ? params.elementIds
        : accessor.has(IBoardSelectionService)
          ? accessor.get(IBoardSelectionService).getSelectedIds()
          : [];
    if (targetIds.length === 0) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    const removeSet = new Set<string>(targetIds);
    // Cascade delete mindmap descendants when a mindmap branch node is deleted
    for (const id of targetIds) {
      const el = afterSnapshot.elements[id];
      if (el && el.type === 'mindmap') {
        for (const descId of getMindmapDescendantIds(afterSnapshot.elements, id)) {
          removeSet.add(descId);
        }
      }
    }

    // Also remove connectors strictly attached to deleted nodes unless explicitly preserved
    for (const el of Object.values(afterSnapshot.elements)) {
      if (el.type === 'connector') {
        const fromDeleted = el.from?.elementId && removeSet.has(el.from.elementId);
        const toDeleted = el.to?.elementId && removeSet.has(el.to.elementId);
        if (fromDeleted || toDeleted) {
          removeSet.add(el.id);
        }
      }
    }

    const actorId = resolveActorUserId(accessor);
    let removedAny = false;
    for (const id of removeSet) {
      const candidate = afterSnapshot.elements[id];
      if (candidate && canUserEditBoardElement(beforeSnapshot, candidate, actorId)) {
        delete afterSnapshot.elements[id];
        removedAny = true;
      }
    }
    if (!removedAny) return false;

    afterSnapshot.elementOrder = afterSnapshot.elementOrder.filter(
      (id) => Boolean(afterSnapshot.elements[id])
    );
    afterSnapshot.frameOrder = afterSnapshot.frameOrder.filter(
      (id) => Boolean(afterSnapshot.elements[id])
    );
    for (const el of Object.values(afterSnapshot.elements)) {
      if (el.frameId && !afterSnapshot.elements[el.frameId]) {
        delete el.frameId;
      }
      if (el.parentId && !afterSnapshot.elements[el.parentId] && el.type !== 'mindmap') {
        delete el.parentId;
        delete el.laneId;
      }
    }
    syncBoardSnapshotHierarchy(afterSnapshot, {
      preferWorldIds: new Set(Object.keys(afterSnapshot.elements)),
    });

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    if (ok && accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).clearSelection();
    }
    return ok;
  },
};

// ============================================================================
// 4. AlignBoardElementsCommand
// ============================================================================

export type BoardAlignmentMode =
  | 'left'
  | 'center'
  | 'right'
  | 'top'
  | 'middle'
  | 'bottom'
  | 'distribute-h'
  | 'distribute-v';

export interface IAlignBoardElementsCommandParams {
  unitId?: string;
  elementIds?: string[];
  alignment?: BoardAlignmentMode;
  mode?: BoardAlignmentMode;
}

export const AlignBoardElementsCommand: ICommand<IAlignBoardElementsCommandParams> = {
  id: 'boards.command.align-elements',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const alignment = params?.alignment ?? params?.mode ?? 'left';
    const ids =
      params?.elementIds && params.elementIds.length > 0
        ? params.elementIds
        : accessor.has(IBoardSelectionService)
          ? accessor.get(IBoardSelectionService).getSelectedIds()
          : [];

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    const targets = ids
      .map((id) => afterSnapshot.elements[id])
      .filter(
        (el): el is IBoardElement =>
          Boolean(el && !el.locked && el.type !== 'connector' && el.type !== 'ink')
      );

    if (targets.length < 2) return false;

    const minX = Math.min(...targets.map((t) => t.x));
    const maxX = Math.max(...targets.map((t) => t.x + t.width));
    const minY = Math.min(...targets.map((t) => t.y));
    const maxY = Math.max(...targets.map((t) => t.y + t.height));
    const midX = (minX + maxX) / 2;
    const midY = (minY + maxY) / 2;

    if (alignment === 'distribute-h') {
      if (targets.length < 3) return false;
      const sorted = [...targets].sort((a, b) => a.x - b.x);
      const totalWidth = sorted.reduce((acc, el) => acc + el.width, 0);
      const gap = (maxX - minX - totalWidth) / (sorted.length - 1);
      let cursor = minX;
      for (const el of sorted) {
        el.x = Math.round(cursor);
        cursor += el.width + gap;
      }
    } else if (alignment === 'distribute-v') {
      if (targets.length < 3) return false;
      const sorted = [...targets].sort((a, b) => a.y - b.y);
      const totalHeight = sorted.reduce((acc, el) => acc + el.height, 0);
      const gap = (maxY - minY - totalHeight) / (sorted.length - 1);
      let cursor = minY;
      for (const el of sorted) {
        el.y = Math.round(cursor);
        cursor += el.height + gap;
      }
    } else {
      for (const el of targets) {
        if (alignment === 'left') el.x = minX;
        else if (alignment === 'center') el.x = Math.round(midX - el.width / 2);
        else if (alignment === 'right') el.x = Math.round(maxX - el.width);
        else if (alignment === 'top') el.y = minY;
        else if (alignment === 'middle') el.y = Math.round(midY - el.height / 2);
        else if (alignment === 'bottom') el.y = Math.round(maxY - el.height);
      }
    }

    syncBoardSnapshotHierarchy(afterSnapshot, {
      preferWorldIds: new Set(targets.map((t) => t.id)),
    });

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 5. GroupBoardElementsInFrameCommand
// ============================================================================

export interface IGroupBoardElementsInFrameCommandParams {
  unitId?: string;
  elementIds?: string[];
  title?: string;
  padding?: number;
  frameId?: string;
}

export const GroupBoardElementsInFrameCommand: ICommand<IGroupBoardElementsInFrameCommandParams> = {
  id: 'boards.command.group-in-frame',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const ids =
      params?.elementIds && params.elementIds.length > 0
        ? params.elementIds
        : accessor.has(IBoardSelectionService)
          ? accessor.get(IBoardSelectionService).getSelectedIds()
          : [];

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    const members = ids
      .map((id) => afterSnapshot.elements[id])
      .filter((el): el is IBoardElement => Boolean(el && el.type !== 'frame'));

    if (members.length === 0) return false;

    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;
    for (const m of members) {
      minX = Math.min(minX, m.x);
      minY = Math.min(minY, m.y);
      maxX = Math.max(maxX, m.x + m.width);
      maxY = Math.max(maxY, m.y + m.height);
    }

    const pad = params?.padding ?? 32;
    const topHeader = 48;
    const frameId = params?.frameId || `frame-${generateRandomId(6)}`;
    const frameIndex = afterSnapshot.frameOrder.length + 1;

    const frame: IBoardFrameElement = {
      id: frameId,
      type: 'frame',
      title: params?.title ?? `分组画框 0${frameIndex}`,
      x: Math.round(minX - pad),
      y: Math.round(minY - topHeader),
      width: Math.round(maxX - minX + pad * 2),
      height: Math.round(maxY - minY + topHeader + pad),
      backgroundColor: '#FFFFFF',
      borderColor: '#93C5FD',
    };

    for (const m of members) {
      m.frameId = frameId;
    }

    afterSnapshot.elements[frameId] = frame;
    const firstNonFrame = afterSnapshot.elementOrder.findIndex(
      (id) => afterSnapshot.elements[id]?.type !== 'frame'
    );
    if (firstNonFrame === -1) {
      afterSnapshot.elementOrder.unshift(frameId);
    } else {
      afterSnapshot.elementOrder.splice(firstNonFrame, 0, frameId);
    }
    afterSnapshot.frameOrder.push(frameId);

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    if (ok && accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).selectElements([frameId]);
    }
    return ok;
  },
};

// ============================================================================
// 6. AddMindmapChildCommand & 7. AddMindmapSiblingCommand & 8. LayoutBoardMindmapCommand
// ============================================================================

function findRootMindmapId(
  nodeId: string,
  elements: Record<string, IBoardElement>
): string {
  let currId = nodeId;
  const visited = new Set<string>([currId]);
  while (currId) {
    const node = elements[currId];
    if (!node || node.type !== 'mindmap' || !node.parentId || visited.has(node.parentId)) {
      return currId;
    }
    visited.add(node.parentId);
    currId = node.parentId;
  }
  return nodeId;
}

export interface IAddMindmapChildCommandParams {
  unitId?: string;
  parentId?: string;
  text?: string;
  id?: string;
}

export const AddMindmapChildCommand: ICommand<IAddMindmapChildCommandParams> = {
  id: 'boards.command.add-mindmap-child',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const selected = accessor.has(IBoardSelectionService)
      ? accessor.get(IBoardSelectionService).getSelectedIds()[0]
      : undefined;
    const parentId = params?.parentId ?? selected;
    if (!parentId) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    const parent = afterSnapshot.elements[parentId];
    if (!parent || parent.type !== 'mindmap') return false;
    parent.collapsed = false;

    const existingChildren = Object.values(afterSnapshot.elements).filter(
      (el): el is IBoardMindmapElement => el.type === 'mindmap' && el.parentId === parentId
    );
    const childId = params?.id || `mindmap-${generateRandomId(6)}`;
    const color =
      !parent.parentId
        ? MINDMAP_BRANCH_PALETTE[existingChildren.length % MINDMAP_BRANCH_PALETTE.length]
        : parent.branchColor || '#2563EB';

    const child: IBoardMindmapElement = {
      id: childId,
      type: 'mindmap',
      text: params?.text ?? `子主题 ${existingChildren.length + 1}`,
      parentId,
      collapsed: false,
      branchColor: color,
      direction: parent.direction === 'left' ? 'left' : 'right',
      fill: '#FFFFFF',
      textColor: '#0F172A',
      x: parent.x + parent.width + 64,
      y: parent.y,
      width: 148,
      height: 42,
      ...(parent.frameId ? { frameId: parent.frameId } : {}),
    };

    afterSnapshot.elements[childId] = child;
    afterSnapshot.elementOrder.push(childId);

    const rootId = findRootMindmapId(parentId, afterSnapshot.elements);
    afterSnapshot.elements = layoutBoardMindmap(afterSnapshot.elements, rootId);

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    if (ok && accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).selectElements([childId]);
    }
    return ok;
  },
};

export interface IAddMindmapSiblingCommandParams {
  unitId?: string;
  nodeId?: string;
  text?: string;
  id?: string;
}

export const AddMindmapSiblingCommand: ICommand<IAddMindmapSiblingCommandParams> = {
  id: 'boards.command.add-mindmap-sibling',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const selected = accessor.has(IBoardSelectionService)
      ? accessor.get(IBoardSelectionService).getSelectedIds()[0]
      : undefined;
    const nodeId = params?.nodeId ?? selected;
    if (!nodeId) return false;

    const node = unit.getElement(nodeId);
    if (!node || node.type !== 'mindmap') return false;

    // If invoked on root node (no parentId), add a top-level child branch under root
    const targetParentId = node.parentId ?? node.id;
    return accessor.get(ICommandService).syncExecuteCommand(AddMindmapChildCommand.id, {
      unitId: unit.getUnitId(),
      parentId: targetParentId,
      text: params?.text ?? '同级主题',
      id: params?.id,
    });
  },
};

export interface ILayoutBoardMindmapCommandParams {
  unitId?: string;
  rootId?: string;
  horizontalGap?: number;
  verticalGap?: number;
}

export const LayoutBoardMindmapCommand: ICommand<ILayoutBoardMindmapCommandParams> = {
  id: 'boards.command.layout-mindmap',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    afterSnapshot.elements = layoutBoardMindmap(afterSnapshot.elements, params?.rootId, {
      horizontalGap: params?.horizontalGap,
      verticalGap: params?.verticalGap,
    });

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 9. VoteBoardStickyCommand
// ============================================================================

export interface IVoteBoardStickyCommandParams {
  unitId?: string;
  elementId: string;
  voterId?: string;
  /** When `true` (default `false` increments or toggles per voterId), toggles voter presence */
  toggle?: boolean;
}

export const VoteBoardStickyCommand: ICommand<IVoteBoardStickyCommandParams> = {
  id: 'boards.command.vote-sticky',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.elementId) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const sticky = afterSnapshot.elements[params.elementId];
    if (!sticky || sticky.type !== 'sticky') return false;

    if (params.voterId) {
      const idx = sticky.votes.indexOf(params.voterId);
      if (idx >= 0 && params.toggle !== false) {
        sticky.votes.splice(idx, 1);
      } else if (idx === -1) {
        sticky.votes.push(params.voterId);
      } else {
        sticky.votes.push(`${params.voterId}#${sticky.votes.length + 1}`);
      }
    } else {
      sticky.votes.push(`vote-${sticky.votes.length + 1}`);
    }

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 10. ImportMermaidToBoardCommand
// ============================================================================

export interface IImportMermaidToBoardCommandParams {
  unitId?: string;
  mermaidCode: string;
  originX?: number;
  originY?: number;
  direction?: FlowchartDirection;
  replaceExisting?: boolean;
}

export const ImportMermaidToBoardCommand: ICommand<IImportMermaidToBoardCommandParams> = {
  id: 'boards.command.import-mermaid',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.mermaidCode?.trim()) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const parsedElements = parseMermaidToBoardElements(params.mermaidCode, {
      originX: params.originX ?? 100,
      originY: params.originY ?? 100,
      direction: params.direction,
    });
    if (parsedElements.length === 0) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    if (params.replaceExisting) {
      afterSnapshot.elements = {};
      afterSnapshot.elementOrder = [];
      afterSnapshot.frameOrder = [];
    }

    const importedIds: string[] = [];
    for (const el of parsedElements) {
      afterSnapshot.elements[el.id] = el;
      if (el.type === 'frame') {
        const firstNonFrame = afterSnapshot.elementOrder.findIndex(
          (id) => afterSnapshot.elements[id]?.type !== 'frame'
        );
        if (firstNonFrame === -1) {
          afterSnapshot.elementOrder.push(el.id);
        } else {
          afterSnapshot.elementOrder.splice(firstNonFrame, 0, el.id);
        }
        if (!afterSnapshot.frameOrder.includes(el.id)) {
          afterSnapshot.frameOrder.push(el.id);
        }
      } else {
        afterSnapshot.elementOrder.push(el.id);
      }
      importedIds.push(el.id);
    }

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    if (ok && accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).selectElements(importedIds);
    }
    return ok;
  },
};

// ============================================================================
// 11. SetBoardViewportCommand
// ============================================================================

export interface ISetBoardViewportCommandParams {
  unitId?: string;
  panX?: number;
  panY?: number;
  zoom?: number;
  viewport?: Partial<IBoardViewport>;
}

export const SetBoardViewportCommand: ICommand<ISetBoardViewportCommandParams> = {
  id: 'boards.command.set-viewport',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const patch: Partial<IBoardViewport> = {
      ...(params?.viewport ?? {}),
      ...(params?.panX !== undefined ? { panX: params.panX } : {}),
      ...(params?.panY !== undefined ? { panY: params.panY } : {}),
      ...(params?.zoom !== undefined ? { zoom: params.zoom } : {}),
    };

    return accessor.get(ICommandService).syncExecuteCommand(SetBoardViewportMutation.id, {
      unitId: unit.getUnitId(),
      viewport: patch,
    });
  },
};

// ============================================================================
// 12. AddBoardCommentCommand
// ============================================================================

export interface IAddBoardCommentCommandParams {
  unitId?: string;
  id?: string;
  x: number;
  y: number;
  text: string;
  author?: string;
  elementId?: string;
}

export const AddBoardCommentCommand: ICommand<IAddBoardCommentCommandParams> = {
  id: 'boards.command.add-comment',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params || typeof params.x !== 'number' || typeof params.y !== 'number') return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    const comment: IBoardCommentPin = {
      id: params.id || `comment-${generateRandomId(6)}`,
      x: Math.round(params.x),
      y: Math.round(params.y),
      author: params.author ?? '协作成员',
      text: params.text || '请确认此处设计方案',
      createdAt: Date.now(),
      ...(params.elementId ? { elementId: params.elementId } : {}),
    };
    afterSnapshot.comments.push(comment);

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 13. ReplaceBoardSnapshotCommand & 14. UpdateBoardPropsCommand
// ============================================================================

export interface IReplaceBoardSnapshotCommandParams {
  unitId?: string;
  snapshot: IBoardUnitData;
}

export const ReplaceBoardSnapshotCommand: ICommand<IReplaceBoardSnapshotCommandParams> = {
  id: 'boards.command.replace-snapshot',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.snapshot) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = Tools.deepClone(params.snapshot);
    afterSnapshot.id = unit.getUnitId();

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

export interface IUpdateBoardPropsCommandParams {
  unitId?: string;
  patch: IBoardUnitPropsPatch;
}

export const UpdateBoardPropsCommand: ICommand<IUpdateBoardPropsCommandParams> = {
  id: 'boards.command.update-props',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.patch) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    if (params.patch.name !== undefined) afterSnapshot.name = params.patch.name;
    if (params.patch.gridStyle !== undefined) afterSnapshot.gridStyle = params.patch.gridStyle;
    if (params.patch.backgroundColor !== undefined) {
      afterSnapshot.backgroundColor = params.patch.backgroundColor;
    }
    if (params.patch.background !== undefined) {
      if (params.patch.background === null) {
        delete afterSnapshot.background;
      } else {
        afterSnapshot.background = Tools.deepClone(params.patch.background);
      }
    }
    if (params.patch.theme !== undefined) {
      if (params.patch.theme === null) {
        delete afterSnapshot.theme;
      } else {
        afterSnapshot.theme = Tools.deepClone(params.patch.theme);
      }
    }
    if (params.patch.settings !== undefined) {
      afterSnapshot.settings = {
        ...(afterSnapshot.settings ?? {}),
        ...Tools.deepClone(params.patch.settings),
      };
    }
    if (params.patch.mindMaps !== undefined) {
      afterSnapshot.mindMaps = Tools.deepClone(params.patch.mindMaps);
    }
    if (params.patch.activePageId !== undefined) {
      afterSnapshot.activePageId = params.patch.activePageId;
    }
    if (params.patch.pages !== undefined) {
      afterSnapshot.pages = Tools.deepClone(params.patch.pages);
    }
    if (params.patch.pageOrder !== undefined) {
      afterSnapshot.pageOrder = [...params.patch.pageOrder];
    }
    if (params.patch.snapToGrid !== undefined) afterSnapshot.snapToGrid = params.patch.snapToGrid;
    if (params.patch.frameOrder !== undefined) {
      afterSnapshot.frameOrder = [...params.patch.frameOrder];
    }
    if (params.patch.elementOrder !== undefined) {
      afterSnapshot.elementOrder = [...params.patch.elementOrder];
    }
    if (params.patch.viewport) {
      afterSnapshot.viewport = {
        ...afterSnapshot.viewport,
        ...params.patch.viewport,
      };
    }
    if (params.patch.brainstorm !== undefined) {
      if (params.patch.brainstorm === null) {
        delete afterSnapshot.brainstorm;
      } else {
        afterSnapshot.brainstorm = Tools.deepClone(params.patch.brainstorm);
      }
    }
    if (params.patch.votingSession !== undefined) {
      if (params.patch.votingSession === null) {
        delete afterSnapshot.votingSession;
      } else {
        afterSnapshot.votingSession = Tools.deepClone(params.patch.votingSession);
      }
    }
    if (params.patch.permissions !== undefined) {
      if (params.patch.permissions === null) {
        delete afterSnapshot.permissions;
      } else {
        afterSnapshot.permissions = Tools.deepClone(params.patch.permissions);
      }
    }

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 15. Private Brainstorming & Facilitator Timed Reveal Commands
// ============================================================================

export interface IStartPrivateBrainstormCommandParams {
  unitId?: string;
  hideAuthorNames?: boolean;
  facilitatorId?: string;
}

export const StartPrivateBrainstormCommand: ICommand<IStartPrivateBrainstormCommandParams> = {
  id: 'boards.command.start-private-brainstorm',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const defaultFacilitator = accessor.has(IBoardSelectionService)
      ? accessor.get(IBoardSelectionService).getCurrentUserId()
      : undefined;
    const facilitatorId = params?.facilitatorId ?? defaultFacilitator;

    afterSnapshot.brainstorm = {
      active: true,
      hideAuthorNames: params?.hideAuthorNames ?? false,
      revealed: false,
      ...(facilitatorId ? { facilitatorId } : {}),
    };

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

export interface IRevealPrivateBrainstormCommandParams {
  unitId?: string;
}

export const RevealPrivateBrainstormCommand: ICommand<IRevealPrivateBrainstormCommandParams> = {
  id: 'boards.command.reveal-private-brainstorm',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    afterSnapshot.brainstorm = {
      ...(afterSnapshot.brainstorm ?? { active: true }),
      revealed: true,
    };

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

export interface IStopPrivateBrainstormCommandParams {
  unitId?: string;
}

export const StopPrivateBrainstormCommand: ICommand<IStopPrivateBrainstormCommandParams> = {
  id: 'boards.command.stop-private-brainstorm',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    afterSnapshot.brainstorm = {
      ...(afterSnapshot.brainstorm ?? {}),
      active: false,
      revealed: true,
    };

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 16. Structured Workshop Voting Session Commands
// ============================================================================

export interface IStartBoardVotingSessionCommandParams {
  unitId?: string;
  id?: string;
  title?: string;
  maxVotesPerUser?: number;
  allowMultiplePerSticky?: boolean;
  targetFrameId?: string;
  startedAt?: string;
  resetExistingStickyVotes?: boolean;
}

export const StartBoardVotingSessionCommand: ICommand<IStartBoardVotingSessionCommandParams> = {
  id: 'boards.command.start-voting-session',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const maxVotesPerUser = Math.max(1, Math.floor(params?.maxVotesPerUser ?? 5));

    if (params?.resetExistingStickyVotes) {
      for (const el of Object.values(afterSnapshot.elements)) {
        if (el.type === 'sticky') {
          el.votes = [];
        }
      }
    }

    afterSnapshot.votingSession = {
      id: params?.id || `voting-${generateRandomId(6)}`,
      title: params?.title?.trim() || '团队方案优先级投票',
      active: true,
      maxVotesPerUser,
      allowMultiplePerSticky: params?.allowMultiplePerSticky ?? true,
      ...(params?.targetFrameId ? { targetFrameId: params.targetFrameId } : {}),
      votesByUser: {},
      startedAt: params?.startedAt ?? new Date().toISOString(),
    };

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

export interface ICastBoardSessionVoteCommandParams {
  unitId?: string;
  elementId: string;
  voterId?: string;
  unvote?: boolean;
}

export const CastBoardSessionVoteCommand: ICommand<ICastBoardSessionVoteCommandParams> = {
  id: 'boards.command.cast-session-vote',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.elementId) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const session = afterSnapshot.votingSession;
    if (!session || !session.active) return false;

    const sticky = afterSnapshot.elements[params.elementId];
    if (!sticky || sticky.type !== 'sticky') return false;

    if (session.targetFrameId) {
      const targetFrame = afterSnapshot.elements[session.targetFrameId];
      if (targetFrame && targetFrame.type === 'frame') {
        const cx = sticky.x + sticky.width / 2;
        const cy = sticky.y + sticky.height / 2;
        const insideFrame =
          sticky.frameId === targetFrame.id ||
          (cx >= targetFrame.x &&
            cx <= targetFrame.x + targetFrame.width &&
            cy >= targetFrame.y &&
            cy <= targetFrame.y + targetFrame.height);
        if (!insideFrame) return false;
      }
    }

    const voterId =
      params.voterId ||
      (accessor.has(IBoardSelectionService)
        ? accessor.get(IBoardSelectionService).getCurrentUserId()
        : 'anonymous');

    const userVotes = session.votesByUser[voterId] ?? (session.votesByUser[voterId] = []);

    if (params.unvote) {
      const lastVoteIdx = userVotes.lastIndexOf(params.elementId);
      if (lastVoteIdx === -1) return false;
      userVotes.splice(lastVoteIdx, 1);

      for (let i = sticky.votes.length - 1; i >= 0; i -= 1) {
        if (sticky.votes[i] === voterId || sticky.votes[i].startsWith(`${voterId}#`)) {
          sticky.votes.splice(i, 1);
          break;
        }
      }
      return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    }

    if (userVotes.length >= session.maxVotesPerUser) {
      return false;
    }
    if (session.allowMultiplePerSticky === false && userVotes.includes(params.elementId)) {
      return false;
    }

    userVotes.push(params.elementId);
    if (!sticky.votes.includes(voterId)) {
      sticky.votes.push(voterId);
    } else {
      const countOnSticky = userVotes.filter((id) => id === params.elementId).length;
      sticky.votes.push(`${voterId}#${countOnSticky}`);
    }

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

export interface IEndBoardVotingSessionCommandParams {
  unitId?: string;
  endedAt?: string;
}

export const EndBoardVotingSessionCommand: ICommand<IEndBoardVotingSessionCommandParams> = {
  id: 'boards.command.end-voting-session',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    if (!afterSnapshot.votingSession) return false;

    afterSnapshot.votingSession = {
      ...afterSnapshot.votingSession,
      active: false,
      endedAt: params?.endedAt ?? new Date().toISOString(),
    };

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 17. ImportDocumentPagesToBoardCommand (PDF / PPTX Multi-Page Auto-Tile)
// ============================================================================

export interface IImportDocumentPagesToBoardCommandParams {
  unitId?: string;
  fileBytes: Uint8Array;
  fileName?: string;
  format?: 'pdf' | 'pptx';
  originX?: number;
  originY?: number;
  columns?: number;
  replaceExisting?: boolean;
}

export const ImportDocumentPagesToBoardCommand: ICommand<
  IImportDocumentPagesToBoardCommandParams,
  Promise<boolean>
> = {
  id: 'boards.command.import-document-pages',
  type: CommandType.COMMAND,
  handler: async (accessor, params) => {
    if (!params?.fileBytes || params.fileBytes.length === 0) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const parsedElements = await importDeckOrPdfToBoardFrames(
      params.fileBytes,
      params.format ?? params.fileName,
      {
        originX: params.originX ?? 80,
        originY: params.originY ?? 80,
        columns: params.columns,
      }
    );
    if (parsedElements.length === 0) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    if (params.replaceExisting) {
      afterSnapshot.elements = {};
      afterSnapshot.elementOrder = [];
      afterSnapshot.frameOrder = [];
    }

    const importedFrameIds: string[] = [];
    for (const el of parsedElements) {
      afterSnapshot.elements[el.id] = el;
      afterSnapshot.elementOrder = afterSnapshot.elementOrder.filter((id) => id !== el.id);
      if (el.type === 'frame') {
        const firstNonFrame = afterSnapshot.elementOrder.findIndex(
          (id) => afterSnapshot.elements[id]?.type !== 'frame'
        );
        if (firstNonFrame === -1) {
          afterSnapshot.elementOrder.push(el.id);
        } else {
          afterSnapshot.elementOrder.splice(firstNonFrame, 0, el.id);
        }
        if (!afterSnapshot.frameOrder.includes(el.id)) {
          afterSnapshot.frameOrder.push(el.id);
        }
        importedFrameIds.push(el.id);
      } else {
        afterSnapshot.elementOrder.push(el.id);
      }
    }

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    if (ok && accessor.has(IBoardSelectionService) && importedFrameIds.length > 0) {
      accessor.get(IBoardSelectionService).selectElements(importedFrameIds);
    }
    return ok;
  },
};

// ============================================================================
// 18. AssignBoardBreakoutFrameCommand
// ============================================================================

export interface IAssignBoardBreakoutFrameCommandParams {
  unitId?: string;
  frameId: string;
  breakoutGroup: IBoardBreakoutGroup | null;
}

export const AssignBoardBreakoutFrameCommand: ICommand<IAssignBoardBreakoutFrameCommandParams> = {
  id: 'boards.command.assign-breakout-frame',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.frameId) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const frame = afterSnapshot.elements[params.frameId];
    if (!frame || frame.type !== 'frame') return false;

    if (params.breakoutGroup === null) {
      delete frame.breakoutGroup;
    } else {
      frame.breakoutGroup = {
        groupName: params.breakoutGroup.groupName.trim() || '研讨分组',
        assigneeNames: Array.isArray(params.breakoutGroup.assigneeNames)
          ? [...params.breakoutGroup.assigneeNames]
          : [],
        ...(params.breakoutGroup.durationSeconds !== undefined
          ? { durationSeconds: params.breakoutGroup.durationSeconds }
          : {}),
        ...(params.breakoutGroup.lockedToAssignees !== undefined
          ? { lockedToAssignees: Boolean(params.breakoutGroup.lockedToAssignees) }
          : {}),
      };
    }

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

// ============================================================================
// 19. SetBoardPermissionCommand
// ============================================================================

export interface ISetBoardPermissionCommandParams {
  unitId?: string;
  permissions: IBoardPermissionConfig | null;
}

export const SetBoardPermissionCommand: ICommand<ISetBoardPermissionCommandParams> = {
  id: 'boards.command.set-permission',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    const unit = resolveBoardUnit(accessor, params?.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();

    if (!params || params.permissions === null) {
      delete afterSnapshot.permissions;
    } else {
      afterSnapshot.permissions = Tools.deepClone(params.permissions);
    }

    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot, true);
  },
};

// ============================================================================
// 20. InsertBoardResourceCommand & 21. ApplyBoardTemplateCommand
// ============================================================================

export interface IInsertBoardResourceCommandParams {
  unitId?: string;
  resourceUri: string;
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  id?: string;
  frameId?: string;
  caption?: string;
}

export const InsertBoardResourceCommand: ICommand<IInsertBoardResourceCommandParams> = {
  id: 'boards.command.insert-resource',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.resourceUri) return false;
    const item = getBoardResourceItem(params.resourceUri);
    if (!item) return false;

    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const el = instantiateBoardElementFromResource(item.uri, {
      x: params.x,
      y: params.y,
      width: params.width,
      height: params.height,
      id: params.id,
      frameId: params.frameId,
      caption: params.caption,
    });

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    afterSnapshot.elements[el.id] = el;
    afterSnapshot.elementOrder = afterSnapshot.elementOrder.filter((id) => id !== el.id);
    afterSnapshot.elementOrder.push(el.id);

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
    if (ok && accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).selectElements([el.id]);
    }
    return ok;
  },
};

export interface IApplyBoardTemplateCommandParams {
  unitId?: string;
  templateId: BoardSceneTemplateId | string;
}

export const ApplyBoardTemplateCommand: ICommand<IApplyBoardTemplateCommandParams> = {
  id: 'boards.command.apply-template',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.templateId) return false;
    const exists = BOARD_SCENE_TEMPLATES.some((t) => t.id === params.templateId);
    if (!exists) return false;

    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const nextSnapshot = createBoardFromTemplate(params.templateId, {
      id: unit.getUnitId(),
    });

    const ok = commitUndoableSnapshot(accessor, unit, beforeSnapshot, nextSnapshot);
    if (ok && accessor.has(IBoardSelectionService)) {
      accessor.get(IBoardSelectionService).clearSelection();
    }
    return ok;
  },
};

// ============================================================================
// 22. SetBoardFrameConcealedCommand & 23. SetBoardFramePresenterNotesCommand
// ============================================================================

export interface ISetBoardFrameConcealedCommandParams {
  unitId?: string;
  frameId: string;
  concealed: boolean;
}

export const SetBoardFrameConcealedCommand: ICommand<ISetBoardFrameConcealedCommandParams> = {
  id: 'boards.command.set-frame-concealed',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.frameId || typeof params.concealed !== 'boolean') return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const frame = afterSnapshot.elements[params.frameId];
    if (!frame || frame.type !== 'frame') return false;

    frame.concealed = params.concealed;
    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};

export interface ISetBoardFramePresenterNotesCommandParams {
  unitId?: string;
  frameId: string;
  presenterNotes: string | null;
}

export const SetBoardFramePresenterNotesCommand: ICommand<ISetBoardFramePresenterNotesCommandParams> = {
  id: 'boards.command.set-frame-presenter-notes',
  type: CommandType.COMMAND,
  handler: (accessor, params) => {
    if (!params?.frameId) return false;
    const unit = resolveBoardUnit(accessor, params.unitId);
    if (!unit) return false;

    const beforeSnapshot = unit.save();
    const afterSnapshot = unit.save();
    const frame = afterSnapshot.elements[params.frameId];
    if (!frame || frame.type !== 'frame') return false;

    if (params.presenterNotes === null) {
      delete frame.presenterNotes;
    } else {
      frame.presenterNotes = String(params.presenterNotes);
    }
    return commitUndoableSnapshot(accessor, unit, beforeSnapshot, afterSnapshot);
  },
};
