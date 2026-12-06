import {
  CommandType,
  type IAccessor,
  type IMutation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import type { BoardUnitModel } from '../../models/board-unit-model';
import { IBoardSelectionService } from '../../services/board-selection.service';
import {
  type IBoardUnitData,
  type IBoardViewport,
  resolveElementGoverningFrameId,
} from '../../types/board-data';

export interface IApplyBoardSnapshotMutationParams {
  unitId: string;
  snapshot: IBoardUnitData;
  bypassPermissionCheck?: boolean;
  actorUserId?: string;
}

export function canApplyBoardSnapshotTransition(
  prev: IBoardUnitData,
  next: IBoardUnitData,
  actorUserId = 'user-local'
): boolean {
  const perms = prev.permissions;
  if (!perms) {
    return true;
  }

  if (perms.readOnly) {
    return false;
  }

  if (perms.lockedElementIds && perms.lockedElementIds.length > 0) {
    for (const lockedId of perms.lockedElementIds) {
      const prevEl = prev.elements[lockedId];
      if (!prevEl) continue;
      const nextEl = next.elements[lockedId];
      if (!nextEl || JSON.stringify(prevEl) !== JSON.stringify(nextEl)) {
        return false;
      }
    }
  }

  if (perms.frameEditors) {
    for (const [frameId, allowedEditors] of Object.entries(perms.frameEditors)) {
      if (!Array.isArray(allowedEditors) || allowedEditors.includes(actorUserId)) {
        continue;
      }

      const prevFrame = prev.elements[frameId];
      const nextFrame = next.elements[frameId];
      if (JSON.stringify(prevFrame) !== JSON.stringify(nextFrame)) {
        return false;
      }

      for (const el of Object.values(prev.elements)) {
        if (resolveElementGoverningFrameId(el, prev) === frameId) {
          const nextEl = next.elements[el.id];
          if (!nextEl || JSON.stringify(el) !== JSON.stringify(nextEl)) {
            return false;
          }
        }
      }

      for (const el of Object.values(next.elements)) {
        if (resolveElementGoverningFrameId(el, next) === frameId) {
          const prevEl = prev.elements[el.id];
          if (!prevEl || JSON.stringify(prevEl) !== JSON.stringify(el)) {
            return false;
          }
        }
      }
    }
  }

  return true;
}

export const ApplyBoardSnapshotMutation: IMutation<IApplyBoardSnapshotMutationParams> = {
  id: 'boards.mutation.apply-snapshot',
  type: CommandType.MUTATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.unitId || !params.snapshot) return false;
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getUnit<BoardUnitModel>(
      params.unitId,
      UniverInstanceType.UNIVER_BOARD
    );
    if (!unit) return false;

    if (!params.bypassPermissionCheck) {
      const actorId =
        params.actorUserId ??
        (accessor.has(IBoardSelectionService)
          ? accessor.get(IBoardSelectionService).getCurrentUserId()
          : 'user-local');
      if (!canApplyBoardSnapshotTransition(unit.getSnapshot(), params.snapshot, actorId)) {
        return false;
      }
    }

    unit.__applySnapshot(params.snapshot);
    return true;
  },
};

export interface ISetBoardViewportMutationParams {
  unitId: string;
  viewport: Partial<IBoardViewport>;
}

export const SetBoardViewportMutation: IMutation<ISetBoardViewportMutationParams> = {
  id: 'boards.mutation.set-viewport',
  type: CommandType.MUTATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.unitId || !params.viewport) return false;
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getUnit<BoardUnitModel>(
      params.unitId,
      UniverInstanceType.UNIVER_BOARD
    );
    if (!unit) return false;
    unit.__setViewport(params.viewport);
    return true;
  },
};
