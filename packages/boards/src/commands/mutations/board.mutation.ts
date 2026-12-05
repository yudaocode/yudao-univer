import {
  CommandType,
  type IAccessor,
  type IMutation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import type { BoardUnitModel } from '../../models/board-unit-model';
import type { IBoardUnitData, IBoardViewport } from '../../types/board-data';

export interface IApplyBoardSnapshotMutationParams {
  unitId: string;
  snapshot: IBoardUnitData;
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
