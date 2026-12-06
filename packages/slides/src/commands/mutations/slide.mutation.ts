import {
  CommandType,
  type IAccessor,
  type IMutation,
  IUniverInstanceService,
  UniverInstanceType,
} from '@univerjs/core';
import type { SlideUnitModel } from '../../models/slide-unit-model';
import { ISlideSelectionService } from '../../services/slide-selection.service';
import type { ISlideDeckPermissionConfig, ISlideUnitData } from '../../types/slide-data';

export function canEditSlidePresentation(
  permissions?: ISlideDeckPermissionConfig,
  actor?: string
): boolean {
  if (!permissions) return true;
  if (permissions.readOnly) return false;
  if (permissions.allowedEditors && permissions.allowedEditors.length > 0) {
    const effectiveActor = actor ?? permissions.currentActor;
    if (!effectiveActor || !permissions.allowedEditors.includes(effectiveActor)) {
      return false;
    }
  }
  return true;
}

export function canEditSlidePage(
  snapshot: ISlideUnitData,
  slideId: string,
  actor?: string
): boolean {
  if (!canEditSlidePresentation(snapshot.permissions, actor)) return false;
  if (snapshot.permissions?.protectedSlideIds?.includes(slideId)) return false;
  return true;
}

export function canEditSlideObject(
  snapshot: ISlideUnitData,
  slideId: string,
  elementId: string,
  actor?: string
): boolean {
  if (!canEditSlidePage(snapshot, slideId, actor)) return false;
  if (snapshot.permissions?.lockedElementIds?.includes(elementId)) return false;
  const el = snapshot.slides[slideId]?.elements[elementId];
  if (el?.locked) return false;
  return true;
}

export interface IApplySlideSnapshotMutationParams {
  unitId: string;
  snapshot: ISlideUnitData;
  preserveUnitId?: boolean;
  bypassPermissionCheck?: boolean;
  actor?: string;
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
    if (!params.bypassPermissionCheck) {
      const current = unit.getSnapshot();
      if (!canEditSlidePresentation(current.permissions, params.actor)) {
        return false;
      }
    }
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
