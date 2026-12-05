import { IUniverInstanceService, UniverInstanceType } from '@univerjs/core';
import { useDependency } from '@univerjs/ui';
import {
  type ISlidePage,
  ISlideSelectionService,
  type ISlideSelectionState,
  type ISlideUnitData,
  type SlideUnitModel,
} from '@yudaocode/univer-slides';
import { useEffect, useState } from 'react';

export interface IActiveSlideUnitContext {
  unit: SlideUnitModel | null;
  snapshot: ISlideUnitData | null;
  selection: ISlideSelectionState;
  activeSlide: ISlidePage | null;
  activeSlideIndex: number;
}

export function useActiveSlideUnit(): IActiveSlideUnitContext {
  const instanceService = useDependency(IUniverInstanceService);
  const selectionService = useDependency(ISlideSelectionService);

  const initialUnit =
    instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE) ?? null;

  const [unit, setUnit] = useState<SlideUnitModel | null>(initialUnit);
  const [, setRevTick] = useState<number>(() => initialUnit?.getRev() ?? 0);
  const [selection, setSelection] = useState<ISlideSelectionState>(() =>
    selectionService.getState()
  );

  useEffect(() => {
    const unitSub = instanceService
      .getCurrentTypeOfUnit$<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE)
      .subscribe((u) => {
        setUnit(u ?? null);
        setRevTick((t) => t + 1);
      });
    const selSub = selectionService.state$.subscribe((s) => setSelection(s));
    return () => {
      unitSub.unsubscribe();
      selSub.unsubscribe();
    };
  }, [instanceService, selectionService]);

  useEffect(() => {
    if (!unit) return;
    const snapSub = unit.snapshotChanged$.subscribe(() => {
      setRevTick((t) => t + 1);
    });
    return () => snapSub.unsubscribe();
  }, [unit]);

  const currentUnit =
    unit ??
    instanceService.getCurrentUnitOfType<SlideUnitModel>(UniverInstanceType.UNIVER_SLIDE) ??
    null;
  const snapshot = currentUnit ? currentUnit.getSnapshot() : null;
  const resolvedSlideId =
    (selection.activeSlideId && snapshot?.slides[selection.activeSlideId]
      ? selection.activeSlideId
      : snapshot?.activeSlideId) ??
    snapshot?.slideOrder[0] ??
    null;
  const activeSlide =
    resolvedSlideId && snapshot ? (snapshot.slides[resolvedSlideId] ?? null) : null;
  const activeSlideIndex =
    resolvedSlideId && snapshot ? Math.max(0, snapshot.slideOrder.indexOf(resolvedSlideId)) : 0;

  return {
    unit: currentUnit,
    snapshot,
    selection,
    activeSlide,
    activeSlideIndex,
  };
}
