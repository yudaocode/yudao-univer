import {
  CommandType,
  type IAccessor,
  type IMutation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import type { SlideUnitModel } from '../../models/slide-unit-model';
import { ISlideSelectionService } from '../../services/slide-selection.service';
import type { ISlideUnitData } from '../../types/slide-data';

export interface IApplySlideSnapshotMutationParams {
  unitId: string;
  snapshot: ISlideUnitData;
  preserveUnitId?: boolean;
}

export const ApplySlideSnapshotMutation: IMutation<IApplySlideSnapshotMutationParams> = {
  id: 'slides.mutation.apply-snapshot',
  type: CommandType.MUTATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.unitId || !params.snapshot) return false;
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getUnit<SlideUnitModel>(
      params.unitId,
      UniverInstanceType.UNIVER_SLIDE
    );
    if (!unit) return false;
    unit.__replaceSnapshot(params.snapshot, params.preserveUnitId ?? true);
    if (accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).setActiveSlide(unit.getUnitId(), unit.getActiveSlideId());
    }
    return true;
  },
};

export interface ISetActiveSlideMutationParams {
  unitId: string;
  slideId: string;
}

export const SetActiveSlideMutation: IMutation<ISetActiveSlideMutationParams> = {
  id: 'slides.mutation.set-active-slide',
  type: CommandType.MUTATION,
  handler: (accessor: IAccessor, params) => {
    if (!params?.unitId || !params.slideId) return false;
    const instanceService = accessor.get(IUniverInstanceService);
    const unit = instanceService.getUnit<SlideUnitModel>(
      params.unitId,
      UniverInstanceType.UNIVER_SLIDE
    );
    if (!unit) return false;
    const ok = unit.__setActiveSlideId(params.slideId);
    if (ok && accessor.has(ISlideSelectionService)) {
      accessor.get(ISlideSelectionService).setActiveSlide(unit.getUnitId(), params.slideId);
    }
    return ok;
  },
};
